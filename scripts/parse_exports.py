#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""批量解析微信公众号后台导出的单篇数据明细，输出统一 CSV / Markdown 汇总表。

支持三种真实导出形态：
  1. 真 BIFF8 二进制 .xls（公众号后台「下载数据明细」实际格式，需 xlrd==2.0.1）
  2. 扩展名 .xls、内容却是 HTML <table> 的文本
  3. UTF-8 / UTF-8-BOM / GB18030 / UTF-16 的 TSV 或 CSV

用法：
  python parse_exports.py <原始导出目录> [--md out.md] [--csv out.csv] [--json out.json] [--recursive]

字段缺失一律留空（Markdown 显示「待补」），绝不推算或编造。
"""

from __future__ import annotations

import argparse
import csv
import html
import json
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

CHANNELS = ["推荐", "公众号消息", "聊天会话", "公众号主页", "搜一搜", "朋友圈", "其他"]
NUM_RE = re.compile(r"-?\d+(?:\.\d+)?")

FIELD_ALIASES = {
    "送达人数": ["送达人数"],
    "阅读人数": ["阅读(人)", "阅读人数", "阅读用户数"],
    "平均停留": ["平均停留时长(秒)", "平均停留时长", "平均停留时间", "平均停留"],
    "完读率": ["完读率", "完成率"],
    "新增关注": ["新增关注（人）", "新增关注(人)", "新增关注", "阅读后关注", "关注人数"],
    "取关": ["取关", "取消关注"],
    "分享人数": ["分享(人)", "分享人数", "分享"],
    "在看": ["在看(人)", "在看"],
    "点赞": ["点赞(人)", "点赞"],
    "收藏人数": ["收藏(人)", "收藏人数", "收藏"],
    "评论数": ["评论（条）", "评论(条)", "评论数", "留言数", "留言", "评论"],
}

OUTPUT_FIELDS = [
    "文章", "送达人数", "阅读人数", "推荐人数", "推荐占比",
    "公众号消息", "聊天会话", "公众号主页", "搜一搜", "朋友圈", "其他渠道",
    "分享人数", "分享率", "收藏人数", "收藏率", "评论数", "在看", "点赞",
    "新增关注", "关注转化率", "完读率", "平均停留",
]
PERCENT_FIELDS = {"推荐占比", "分享率", "收藏率", "关注转化率", "完读率"}


class TableHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows: list[list[str]] = []
        self._row: list[str] | None = None
        self._cell: list[str] | None = None
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t in ("script", "style"):
            self._skip += 1
        elif t == "tr":
            self._row = []
        elif t in ("td", "th") and self._row is not None:
            self._cell = []
        elif t == "br" and self._cell is not None:
            self._cell.append(" ")

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("script", "style"):
            self._skip = max(0, self._skip - 1)
        elif t in ("td", "th") and self._cell is not None:
            self._row.append("".join(self._cell).strip())
            self._cell = None
        elif t == "tr" and self._row is not None:
            if any(c.strip() for c in self._row):
                self.rows.append(self._row)
            self._row = None

    def handle_data(self, data):
        if not self._skip and self._cell is not None:
            self._cell.append(data)


def decode_bytes(raw: bytes) -> str:
    for enc in ("utf-8-sig", "gb18030", "utf-16", "latin-1"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("utf-8", errors="replace")


def clean_cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def extract_rows(path: Path) -> list[list[str]]:
    raw = path.read_bytes()
    if not raw.strip():
        return []
    # 真 BIFF8 / OLE2 复合文档（D0 CF 11 E0）
    if raw[:4] == b"\xd0\xcf\x11\xe0":
        try:
            import xlrd  # type: ignore
        except ImportError as exc:
            raise RuntimeError(
                "检测到真二进制 .xls，需安装 xlrd：python -m pip install xlrd==2.0.1"
            ) from exc
        wb = xlrd.open_workbook(file_contents=raw)
        rows: list[list[str]] = []
        for sh in wb.sheets():
            for r in range(sh.nrows):
                row = [clean_cell(sh.cell_value(r, c)) for c in range(sh.ncols)]
                if any(row):
                    rows.append(row)
        return rows

    text = decode_bytes(raw)
    stripped = text.lstrip().lower()
    if "<table" in stripped or "<html" in stripped or "<!doctype" in stripped:
        parser = TableHTMLParser()
        parser.feed(text)
        if parser.rows:
            return parser.rows
    delimiter = "\t" if text.count("\t") >= text.count(",") else ","
    reader = csv.reader(text.splitlines(), delimiter=delimiter)
    return [[c.strip() for c in row] for row in reader if any(c.strip() for c in row)]


def to_number(value: str) -> float | None:
    if value is None:
        return None
    s = str(value).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s or s in ("-", "--", "—", "待补", "无"):
        return None
    m = NUM_RE.search(s)
    return float(m.group()) if m else None


def is_percent(value: str) -> bool:
    return "%" in str(value or "") or "％" in str(value or "")


def article_name_from_file(path: Path) -> str:
    name = re.sub(r"\.(xls|xlsx|csv|tsv|txt|tmp)$", "", path.name, flags=re.I)
    name = re.sub(r"^\d{4}[-_.]\d{1,2}[-_.]\d{1,2}[-_ ]?", "", name)
    name = re.sub(r"(单篇数据明细|数据详情|文章数据|明细|导出)[-_ ]?", "", name)
    name = re.sub(r"[-_ ]+(xls|csv|\d{8,})$", "", name, flags=re.I)
    return name.strip(" -_（）()") or path.stem


def article_name_from_rows(rows: list[list[str]]) -> str | None:
    """真 xls 第 0 行通常直接写文章标题。"""
    for row in rows[:3]:
        cells = [c.strip() for c in row if c and c.strip()]
        if not cells:
            continue
        title = cells[0]
        if len(title) >= 3 and title not in ("数据概况", "数据指标", "内容标题", "标题"):
            return title
    return None


def parse_file(path: Path) -> dict:
    rows = extract_rows(path)
    title = article_name_from_rows(rows)
    rec = {
        "文章": title or article_name_from_file(path),
        "_源文件": path.name,
        "_行数": len(rows),
        "_channels": {},
        "_raw_pairs": [],
    }
    channels: dict[str, float] = {}
    raw_pairs: list[str] = []

    for row in rows:
        cells = [html.unescape(str(c)).strip() for c in row if c is not None and str(c).strip()]
        if not cells:
            continue

        # 真 xls 的「阅读数据趋势明细」：日期 | 传播渠道 | 阅读人数 | 分享人数
        for i in range(len(cells) - 1):
            ch = cells[i].strip("：: ")
            if ch in CHANNELS:
                num = to_number(cells[i + 1])
                if num is not None:
                    channels[ch] = channels.get(ch, 0.0) + num
                    raw_pairs.append(f"渠道:{ch}={num:g}")

        # 键值行：「指标名 | 数值」，或一行内键后紧跟数字
        for i in range(len(cells) - 1):
            key = cells[i].strip("：: ")
            val = cells[i + 1]
            if not key or len(key) > 30:
                continue
            num = to_number(val)
            if num is None:
                continue
            matched_field = None
            for std, aliases in FIELD_ALIASES.items():
                if any(key == a or (len(a) >= 2 and a in key) for a in aliases):
                    matched_field = std
                    break
            if matched_field and matched_field not in rec:
                if matched_field == "完读率" and not is_percent(val) and num <= 1:
                    num = num * 100  # 后台以 0.634921 形式给出时换算为百分数
                rec[matched_field] = num
                raw_pairs.append(f"{key}={val}")
            # HTML/TSV 形态的渠道行
            for ch in CHANNELS:
                if (key == ch or key == ch + "人数") and ch not in channels:
                    channels[ch] = num
                    raw_pairs.append(f"渠道:{ch}={num:g}")

    rec["_channels"] = {k: v for k, v in channels.items() if k != "其他"} | (
        {"其他": channels["其他"]} if "其他" in channels else {}
    )
    rec["_raw_pairs"] = raw_pairs[:60]
    return rec


def pct(num: float | None, den: float | None) -> float | None:
    if num is None or den is None or den <= 0:
        return None
    return round(num / den * 100, 2)


def fmt(value, percent: bool = False) -> str:
    if value is None or value == "":
        return "待补"
    if isinstance(value, str):
        return value.replace("|", "｜")
    if percent:
        return f"{value:.2f}%"
    return str(int(value)) if float(value).is_integer() else f"{value:.2f}"


def finalize(rec: dict) -> dict:
    ch = rec.get("_channels", {})
    if ch:
        for c in CHANNELS[:-1]:
            rec[c] = ch.get(c)
        rec["其他渠道"] = ch.get("其他")
        if "推荐人数" not in rec and "推荐" in ch:
            rec["推荐人数"] = ch["推荐"]
    if "推荐占比" not in rec and "推荐人数" in rec:
        rec["推荐占比"] = pct(rec["推荐人数"], rec.get("阅读人数"))
    if "分享率" not in rec:
        rec["分享率"] = pct(rec.get("分享人数"), rec.get("阅读人数"))
    if "收藏率" not in rec:
        rec["收藏率"] = pct(rec.get("收藏人数"), rec.get("阅读人数"))
    if "关注转化率" not in rec:
        rec["关注转化率"] = pct(rec.get("新增关注"), rec.get("阅读人数"))
    return rec


def dedupe(records: list[dict]) -> tuple[list[dict], list[str]]:
    by_name: dict[str, dict] = {}
    notes: list[str] = []
    for rec in records:
        key = rec["文章"]
        if key not in by_name:
            by_name[key] = rec
            continue
        old = by_name[key]
        old_score = sum(1 for f in OUTPUT_FIELDS if old.get(f) is not None)
        new_score = sum(1 for f in OUTPUT_FIELDS if rec.get(f) is not None)
        old_read = old.get("阅读人数") or 0
        new_read = rec.get("阅读人数") or 0
        if (new_read, new_score) >= (old_read, old_score):
            by_name[key] = rec
            dropped = old
        else:
            dropped = rec
        notes.append(f"去重：{key}（保留 {by_name[key]['_源文件']}，略过 {dropped['_源文件']}）")
    return list(by_name.values()), notes


def build_markdown(records: list[dict], notes: list[str], src_dir: Path) -> str:
    lines = [
        "# 公众号单篇数据汇总",
        "",
        f"- 来源目录：`{src_dir}`",
        f"- 文件数：{len(records)} 篇（去重后）",
        "- 口径：推荐占比 = 推荐人数 ÷ 阅读人数；分享率/收藏率/关注转化率均以「阅读人数」为分母；完读率取后台原值；渠道人数按趋势明细各渠道汇总。缺失字段标「待补」，不推算。",
        "",
        "## 汇总表",
        "",
        "| " + " | ".join(OUTPUT_FIELDS) + " |",
        "|" + "|".join(["---"] * len(OUTPUT_FIELDS)) + "|",
    ]
    for rec in records:
        vals = [fmt(rec.get(f), percent=(f in PERCENT_FIELDS)) for f in OUTPUT_FIELDS]
        lines.append("| " + " | ".join(vals) + " |")

    if notes:
        lines += ["", "## 去重说明", ""] + [f"- {n}" for n in notes]

    empty_files = [r["_源文件"] for r in records if not r.get("阅读人数") and not r["_raw_pairs"]]
    if empty_files:
        lines += ["", "## ⚠️ 未能识别的文件（需人工核对）", ""] + [f"- `{f}`" for f in empty_files]

    lines += ["", "## 原始字段核对", ""]
    for rec in records:
        lines.append(f"- **{rec['文章']}**（`{rec['_源文件']}`，{rec['_行数']} 行）："
                     + ("；".join(rec["_raw_pairs"]) if rec["_raw_pairs"] else "未提取到键值字段"))
    return "\n".join(lines) + "\n"


def main() -> int:
    ap = argparse.ArgumentParser(description="批量解析微信公众号单篇数据明细导出")
    ap.add_argument("src", type=Path, help="原始导出目录")
    ap.add_argument("--md", type=Path, help="输出 Markdown 汇总表路径")
    ap.add_argument("--csv", type=Path, help="输出 CSV 汇总表路径")
    ap.add_argument("--json", type=Path, help="输出 JSON 明细路径")
    ap.add_argument("--recursive", action="store_true", help="递归扫描子目录")
    args = ap.parse_args()

    if not args.src.is_dir():
        print(f"错误：目录不存在 {args.src}", file=sys.stderr)
        return 2
    pattern = "**/*" if args.recursive else "*"
    files = sorted(
        p for p in args.src.glob(pattern)
        if p.is_file() and p.suffix.lower() in (".xls", ".xlsx", ".csv", ".tsv", ".txt", ".tmp")
        and not p.name.startswith("~$")
    )
    if not files:
        print(f"未找到导出文件：{args.src}", file=sys.stderr)
        return 1

    records = []
    for f in files:
        try:
            records.append(finalize(parse_file(f)))
        except Exception as exc:  # noqa: BLE001
            print(f"警告：解析失败 {f.name}: {exc}", file=sys.stderr)

    records, notes = dedupe(records)
    md = build_markdown(records, notes, args.src)
    for n in notes:
        print(n)
    if args.md:
        args.md.parent.mkdir(parents=True, exist_ok=True)
        args.md.write_text(md, encoding="utf-8")
        print(f"已写出 Markdown：{args.md}")
    if args.csv:
        args.csv.parent.mkdir(parents=True, exist_ok=True)
        with args.csv.open("w", encoding="utf-8-sig", newline="") as fh:
            w = csv.DictWriter(fh, fieldnames=OUTPUT_FIELDS, extrasaction="ignore")
            w.writeheader()
            for rec in records:
                w.writerow({f: ("" if rec.get(f) is None else rec[f]) for f in OUTPUT_FIELDS})
        print(f"已写出 CSV：{args.csv}")
    if args.json:
        args.json.parent.mkdir(parents=True, exist_ok=True)
        args.json.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"已写出 JSON：{args.json}")
    if not any((args.md, args.csv, args.json)):
        print(md)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
