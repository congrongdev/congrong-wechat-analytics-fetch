# congrong-wechat-analytics-fetch

把「手动去公众号后台下载 Excel、逐篇截图、再整理成复盘表」变成一句自然语言指令：通过浏览器自动化 + 后台原生导出，批量拉取单篇数据明细并汇总成可直接用于复盘的 Markdown / CSV 表。

> 核心结论：**个人主体订阅号调不了官方 `datacube/*` 统计接口**（统一返回 `48001 api unauthorized`，仅企业主体已认证账号可用）。可靠路径是浏览器自动化 + 后台原生导出；拿到的就是后台权威口径，也不怕页面字段微调。实测中「下载没落盘」的根因是系统「另存为」对话框在等人工点保存，本 Skill 附带自动应答脚本，整批导出零人工点击。

## 安装（WorkBuddy）

1. 点击 **Code → Download ZIP** 下载仓库源码（或下载 Release 中提供的 `congrong-wechat-analytics-fetch.zip`）并解压；
2. 把解压出的 `congrong-wechat-analytics-fetch/` 目录放到：
   - 用户级（所有项目可用）：`C:\Users\<你的用户名>\.workbuddy\skills\congrong-wechat-analytics-fetch\`（macOS/Linux：`~/.workbuddy/skills/congrong-wechat-analytics-fetch/`）
   - 项目级（随仓库共享）：`<项目>/.workbuddy/skills/congrong-wechat-analytics-fetch/`
3. 如需解析后台导出的真二进制 `.xls`，装一次依赖：`python -m pip install xlrd==2.0.1`；
4. 在 WorkBuddy 里直接用自然语言提需求，无需记命令。

其他兼容 `SKILL.md` 约定的 Agent（如 Claude Code / Codex）可直接把仓库目录作为 Skill 使用；`agent_created: true` 为 WorkBuddy 专属字段，其他端会忽略。

## 怎么用

直接说人话即可：

- 「拉一下公众号最近 30 天的数据，汇总成复盘表」
- 「把 11-22 到 11-27 的单篇明细导出并算推荐占比、完读率、关注转化率」
- 「帮我看看这 5 篇文章的阅读来源和新增关注」
- 「把导出的 xls 整理成 Markdown 汇总表」

Agent 会加载本 Skill，按 `SKILL.md` 的 SOP 操作浏览器、自动应答保存框，并调用 `scripts/parse_exports.py` 汇总。

也可以单独跑解析脚本（支持真 BIFF8 `.xls`、伪 `.xls` HTML 表格、TSV、CSV）：

```bash
python scripts/parse_exports.py "<原始导出目录>" --md "汇总/数据汇总.md" --csv "汇总/数据汇总.csv"
python scripts/parse_exports.py examples --md "/tmp/demo.md"   # 用合成样例本地试跑
```

真 `.xls` 需安装 `xlrd==2.0.1`；其余格式零第三方依赖。缺失字段统一输出「待补」，绝不推算。

Windows 上如需单独使用自动应答保存框的工具：

```bash
python scripts/save_dialog_helper.py --dir "<批次目录>/原始" --timeout 600 --count 12
```

它会轮询系统「另存为」对话框，把下载路径改写进指定目录并自动点「保存」；**全程不读写 Cookie、不绕过登录验证**。

## 目录结构

```
congrong-wechat-analytics-fetch/
├── SKILL.md                        # 触发条件、执行 SOP、口径纪律与异常处理
├── references/
│   └── backend_paths.md            # 后台页面路径、字段清单、指标口径与实测坑
├── scripts/
│   ├── parse_exports.py            # 导出表格批量解析与派生指标计算
│   └── save_dialog_helper.py       # Win32 自动应答「另存为」对话框（零第三方依赖）
├── examples/
│   └── sample_export.csv           # 虚构的合成导出样例，用于本地试跑
├── .gitignore
└── LICENSE
```

## 口径纪律（写复盘前必读）

| 纪律 | 说明 |
|---|---|
| 两种阅读口径分开 | 列表「所选时间窗口阅读」≠ 详情页 / xls「发表后 N 天累计阅读」，不可混算 |
| 关注转化率 | 单篇新增关注 ÷ 单篇阅读；与「文章页关注来源占比」（分母是新增关注人数）完全不同 |
| 首日快照 ≠ 明细 | 发表列表的阅读数只作快照，归因一律以单篇明细导出为准 |
| 送达 0 | 多为未开启群发通知，不能直接与已群发文章比较转化 |
| 长图文 vs 贴图 | 贴图只看推荐占比，不计入长图文的承接/关注转化诊断 |
| 小样本 | 阅读 <30 只写「信号」不写「定论」 |
| 不编造 | 后台未显示的字段一律「待补」 |

## 🔴 关于登录与凭据

**本 Skill 不读取、不保存、不复述任何公众号 AppID、AppSecret、`access_token` 或 Cookie。** 首次使用需要本人在浏览器扫码登录，遇到短信/安全验证时 Agent 会停下来交给你处理，不代输密码、不自动绕过。下载落盘由系统保存框自动应答完成，仅改写文件路径并点保存。

## 已知适用环境

- 已实测：Windows + WorkBuddy 内置浏览器（内置浏览器下载会调起 Windows 原生「另存为」对话框，`save_dialog_helper.py` 即为此设计）。
- 其他浏览器若直接下载到默认目录、不弹保存框，则无需 helper；把导出文件放进批次 `原始/` 后直接跑 `parse_exports.py` 即可。

## License

MIT，见 `LICENSE`。欢迎提 Issue 分享新的后台字段格式或导出形态。
