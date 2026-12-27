#!/usr/bin/env python3
"""自动应答 Windows「另存为」对话框，把浏览器下载直接落进指定批次目录。

用法：
  python save_dialog_helper.py --dir "<批次目录>/原始" --timeout 60 --count 10

原理：轮询检测可见的 #32770「另存为」窗口，读取文件名编辑框里的原始文件名，
拼上目标目录后写回编辑框，再触发「保存」按钮。全程不读写 Cookie、不绕过登录验证。
"""
from __future__ import annotations

import argparse
import ctypes
import json
import re
import sys
import time
from ctypes import wintypes
from pathlib import Path

user32 = ctypes.windll.user32

WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
user32.EnumWindows.argtypes = [WNDENUMPROC, wintypes.LPARAM]
user32.EnumWindows.restype = wintypes.BOOL
user32.EnumChildWindows.argtypes = [wintypes.HWND, WNDENUMPROC, wintypes.LPARAM]
user32.EnumChildWindows.restype = wintypes.BOOL
user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetWindowTextW.restype = ctypes.c_int
user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetClassNameW.restype = ctypes.c_int
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
user32.GetWindowThreadProcessId.restype = wintypes.DWORD
user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.IsWindowVisible.restype = wintypes.BOOL
user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.SendMessageW.restype = ctypes.c_ssize_t
user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.PostMessageW.restype = wintypes.BOOL
user32.GetDlgCtrlID.argtypes = [wintypes.HWND]
user32.GetDlgCtrlID.restype = ctypes.c_int

WM_SETTEXT = 0x000C
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
WM_COMMAND = 0x0111
BM_CLICK = 0x00F5
IDOK = 1
IDYES = 6

SAVE_TITLE_HINTS = ("另存为", "Save As", "mp.weixin.qq.com")
CONFIRM_TITLE_HINTS = ("确认另存为", "Confirm Save As", "确认保存", "确认替换")


def text_of(hwnd: int) -> str:
    n = user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.GetWindowTextW(hwnd, buf, n + 1)
    return buf.value


def class_of(hwnd: int) -> str:
    buf = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(hwnd, buf, 256)
    return buf.value


def proc_name(hwnd: int) -> str:
    pid = wintypes.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    try:
        import subprocess
        out = subprocess.check_output(
            ["tasklist", "/FI", f"PID eq {pid.value}", "/NH", "/FO", "CSV"],
            text=True, encoding="gbk", errors="ignore", timeout=3,
        )
        return out.split(",")[0].strip('"')
    except Exception:
        return ""


def list_visible_windows() -> list[tuple[int, str, str]]:
    found: list[tuple[int, str, str]] = []

    def cb(h, _):
        if user32.IsWindowVisible(h):
            t = text_of(h)
            if t:
                found.append((h, class_of(h), t))
        return True

    user32.EnumWindows(WNDENUMPROC(cb), 0)
    return found


def children(hwnd: int) -> list[tuple[int, str, str]]:
    found: list[tuple[int, str, str]] = []

    def cb(h, _):
        found.append((h, class_of(h), text_of(h)))
        return True

    user32.EnumChildWindows(hwnd, WNDENUMPROC(cb), 0)
    return found


def find_save_dialog() -> int | None:
    for h, cls, title in list_visible_windows():
        if cls != "#32770":
            continue
        name = proc_name(h)
        # 只响应 WorkBuddy / 浏览器进程，避免误触其它程序的保存框
        if name and not any(k in name.lower() for k in ("workbuddy", "chrome", "msedge", "electron")):
            continue
        btn_text = [t for _, c, t in children(h) if c == "Button"]
        if any("保存" in t or "&Save" in t for t in btn_text):
            return h
        if any(hint in title for hint in SAVE_TITLE_HINTS):
            return h
    return None


def dismiss_overwrite_confirm() -> bool:
    for h, cls, title in list_visible_windows():
        if cls == "#32770" and any(hint in title for hint in CONFIRM_TITLE_HINTS):
            for ch, ccls, ctext in children(h):
                if ccls == "Button" and ("是" in ctext or "&Yes" in ctext or "Yes" in ctext):
                    user32.SendMessageW(ch, BM_CLICK, 0, 0)
                    return True
            user32.PostMessageW(h, WM_COMMAND, IDYES, 0)
            return True
    return False


def edit_controls(dlg: int) -> list[int]:
    """按优先级返回可能的文件名编辑框句柄。

    Windows 11 Common Item Dialog 的文件名框在 DUIViewWndClassName -> ... -> ComboBox -> Edit；
    地址栏在 ReBarWindow32 -> ComboBoxEx32 -> ComboBox -> Edit，必须排在后头避免误写。
    """
    c = children(dlg)
    priority: list[int] = []
    # 1) DUIViewWndClassName 树下的 ComboBox -> Edit（文件名框）
    for h, cls, _ in c:
        if cls in ("DUIViewWndClassName", "DirectUIHWND"):
            for ch, ccls, _ in children(h):
                if ccls == "ComboBox":
                    for ech, ecls, _ in children(ch):
                        if ecls == "Edit":
                            priority.append(ech)
            for ch, ccls, _ in children(h):
                if ccls == "Edit":
                    priority.append(ch)
    # 2) 其余 Edit（含地址栏），仅作兜底
    for h, cls, _ in c:
        if cls == "Edit" and h not in priority:
            priority.append(h)
    return priority


def save_buttons(dlg: int) -> list[int]:
    btns = []
    for h, cls, txt in children(dlg):
        if cls == "Button" and ("保存" in txt or "&Save" in txt or txt.lower() == "save"):
            btns.append(h)
    return btns


def get_edit_text(hwnd: int) -> str:
    n = user32.SendMessageW(hwnd, WM_GETTEXTLENGTH, 0, 0)
    buf = ctypes.create_unicode_buffer(n + 1)
    user32.SendMessageW(hwnd, WM_GETTEXT, n + 1, ctypes.addressof(buf))
    return buf.value


def set_edit_text(hwnd: int, value: str) -> bool:
    buf = ctypes.create_unicode_buffer(value)
    return bool(user32.SendMessageW(hwnd, WM_SETTEXT, 0, ctypes.addressof(buf)))


def handle_one(dlg: int, target_dir: Path, dry_run: bool = False) -> dict:
    edits = edit_controls(dlg)
    if not edits:
        return {"ok": False, "error": "找不到文件名编辑框", "title": text_of(dlg)}
    # 选取含有扩展名的编辑框，否则取第一个
    edit = next((e for e in edits if re.search(r"\.[a-zA-Z]{2,5}$", get_edit_text(e).strip())), edits[0])
    original = get_edit_text(edit).strip()
    name = Path(original.replace("/", "\\")).name or "导出数据.xls"
    if not re.search(r"\.[a-zA-Z]{2,5}$", name):
        name += ".xls"
    # 清理非法字符
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    # 若同名已存在，避免覆盖确认弹窗：加序号
    out = target_dir / name
    if out.exists():
        stem, suffix = out.stem, out.suffix
        i = 2
        while (target_dir / f"{stem}_{i}{suffix}").exists():
            i += 1
        out = target_dir / f"{stem}_{i}{suffix}"
    if dry_run:
        return {"ok": True, "dry_run": True, "original": original, "target": str(out)}
    set_edit_text(edit, str(out))
    btns = save_buttons(dlg)
    if btns:
        user32.SendMessageW(btns[0], BM_CLICK, 0, 0)
    else:
        user32.PostMessageW(dlg, WM_COMMAND, IDOK, 0)
    return {"ok": True, "original": original, "target": str(out), "clicked": bool(btns)}


def main() -> int:
    ap = argparse.ArgumentParser(description="自动应答 Windows 另存为对话框")
    ap.add_argument("--dir", required=True, help="目标目录（批次 原始/）")
    ap.add_argument("--timeout", type=float, default=60, help="总等待秒数")
    ap.add_argument("--count", type=int, default=1, help="最多处理多少次对话框")
    ap.add_argument("--dry-run", action="store_true", help="只探测不点击")
    args = ap.parse_args()

    target_dir = Path(args.dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    deadline = time.time() + args.timeout
    results = []
    done = set()
    while time.time() < deadline and len(results) < args.count:
        dismiss_overwrite_confirm()
        dlg = find_save_dialog()
        if dlg and dlg not in done:
            res = handle_one(dlg, target_dir, args.dry_run)
            results.append(res)
            done.add(dlg)
            print(json.dumps(res, ensure_ascii=False), flush=True)
            if not args.dry_run:
                # 等待对话框消失
                t2 = time.time() + 8
                while time.time() < t2 and find_save_dialog() == dlg:
                    time.sleep(0.15)
            time.sleep(0.2)
            continue
        if not dlg:
            done.clear()
        time.sleep(0.2)
    if not results:
        print(json.dumps({"ok": False, "error": "timeout", "handled": 0}, ensure_ascii=False), flush=True)
        return 1
    print(json.dumps({"ok": True, "handled": len(results)}, ensure_ascii=False), flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
