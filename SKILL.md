---
name: docx-format
description: >-
  Safely adjust Microsoft Word (.docx) formatting on Windows — thesis/paper
  format, dot-leader lines (制表位点线引导), tab stops, table borders/width,
  automatic numbering, first-line indent, page margins, headers/footers,
  comments for side-notes, etc. Use when the user asks to 调整论文格式, 改
  Word/文档格式, 点线引导, 制表位, 首行缩进, 页眉页脚, 参考文献格式, or any
  docx formatting task. Enforces a safe workflow: backup first → judge the
  original format mechanism → targeted edit → verify via Word COM PDF export →
  rollback on demand. Never reformat by guessing; read the original format
  before touching it.
---

# docx-format

在 Windows 上**安全地**调整 Word 文档格式。核心信条：**先判断原格式用了哪种 Word 机制，再动手；改前必备份；改后必用 Word 导出验证**。

本技能只提供**通用机制和方法论**，不绑定任何具体文档类型。遇到任何格式任务都套用同一套流程。

## 最高原则：用户习惯优先

本技能里的所有规则——尤其是**命名规范、版本/备份/归档的目录组织方式**——都是**默认参考，不是硬性约束**。

- 如果用户有自己的命名习惯（如用日期、用 `_v1/_v2`、用别的文件夹名）、整理习惯（如统一放一个 `历史版本/` 目录、按日期建子目录），**一律配合用户，不强行套用本技能的默认规则**。
- 本技能默认的 `备份_<文件名>/`、`<主题>N_<文件名>/`、`归档/` 结构，只在用户没有明确偏好时采用。
- 接手任务前，若目录里已存在用户既有的整理痕迹（如已有 `旧版/`、`历史/`、带日期的备份文件），**先沿用用户的既有习惯**，而不是另起一套。
- 拿不准用户的偏好时，用 `ask_user_question` 问一句，而不是默认套模板。

## 工具分工（本机已验证）

| 工具 | 用途 | 何时用 |
|---|---|---|
| **python-docx** (1.2.0) | 样式/字体/行距/表格/制表位/缩进/自动编号 | 主力，按样式精确改，不全局替换 |
| **Word COM** (`Word.Application`) | 页眉页脚/页码/更新目录/查找替换/加批注/导出 PDF | 页面级操作 + **格式验收渲染** |
| **WPS COM** (`KWPS.Application`) | WPS 文档处理 | 处理 .wps 时 |
| LibreOffice (`soffice`) | 格式转换（doc/docx/odt/pdf 互转） | 只做转换，**不做格式验收** |
| pandoc | docx ↔ Markdown 转换 | 只做整篇转换，不做局部格式 |

## 铁律（通用检查清单，每个格式任务都要过一遍）

1. **原文件永不就地覆盖，改前必做版本化**（此规则为默认参考，用户有别的命名/整理习惯时配合用户，见上方"最高原则"）：改前快照进 `备份_<文件名>/` 文件夹，改后成品进 `<主题>N_<文件名>/` 文件夹（N 从 1 自动递增），都在原文件同目录，不写日期。**主题词由 AI 根据任务内容判断**（如"学习记录格式"、"字体调整"、"页边距"），文件名自动取当前文档名，两者合在一起避免多文件多版本撞车。破坏性操作默认写副本、覆盖原件需用户批准。
11. **版本过多或弃版时归档**：当版本文件夹累积过多、或用户明确表示某版不满意且已有更好的新版时，用 `archive` 把弃版移入 `归档/` 文件夹，保持目录只留有效版本。归档判断标准见下。
2. **先识别机制再实现**：任何视觉元素（点、线、对齐、缩进、编号、括号）都要先判断它是哪种 Word 机制产生的，**不要套自己熟悉的做法**。判断依据见 `references/mechanisms.md`。
3. **改后必查换行**：内容变宽/加长后可能被挤到下一行。改完必须验证无意外断行。
4. **旁注不进正文**：占位/说明/强调信息一律用 **Word 批注（Comment）**，正文零污染。批注可"审阅→删除所有批注"一键清掉，导出 PDF 自动消失。
5. **格式验收以 Word COM 导出为准**：LibreOffice 渲染有差异（如制表位点线可能漏渲染）。用 Word COM 导出 PDF 后做坐标/像素级检查。
6. **内容不超页边距**：表格总宽、制表位位置都必须 ≤ 正文可用宽度（页面宽 − 左右边距）。A4 边距 3.17cm → 正文宽 14.65cm = 8306 dxa。
7. **编码安全**（中文文档专用）：不通过 PowerShell 管道传中文（会乱码）；写 UTF-8 脚本文件再跑，前缀 `$env:PYTHONUTF8='1'; python -X utf8 脚本.py`；脚本内 `sys.stdout.reconfigure(encoding="utf-8")`；中文路径用 raw 字符串 `r"D:\中文目录\文件.docx"` 或正斜杠。
8. **中文字体显式设置**：改字体时同时设西文 + 中文（`w:rFonts` 的 `ascii/hAnsi` = Times New Roman，`eastAsia` = 宋体正文/黑体标题）；只设 `font.name` 不改 `eastAsia` 会导致中文显示异常。
9. **保存后校验完整性**：改完保存后用 `ZipFile.testzip()` 校验 docx 无损坏再交付。
10. **最小改动范围**：只改用户点名要改的部分（如只改"学习记录"表格），不顺手改封面/正文/参考文献。

## 交付前检查清单（改完逐项过）

- [ ] 无意外换行/断行
- [ ] 点线/符号类型正确（居中 MIDDLE_DOT vs 偏下 DOTS）
- [ ] 对齐方式正确（左/中/右，贴行尾等）
- [ ] 内容不超页边距
- [ ] 中文与数字之间无异常空格（以 Word 渲染为准）
- [ ] 正文无占位符/解释文字（旁注已进批注）
- [ ] `ZipFile.testzip()` 通过
- [ ] Word COM 导出 PDF 渲染正常（不用 LibreOffice 判断格式）

## 安全工作流（每个任务统一执行）

1. **备份**原文件：`python scripts/docx_format.py backup 文档.docx` → 快照进 `备份/`。
2. **读原格式**：`python scripts/docx_format.py inspect 文档.docx`，读出段落样式、制表位（位置/对齐/引导符）、缩进、表格结构与宽度；有原图就对照原图。
3. **判断机制**：确认目标效果对应哪种 Word 机制（查 `references/mechanisms.md`）。
4. **出方案**：列"改什么→改成什么"清单，破坏性操作先让用户确认。
5. **精确修改**：python-docx 按样式/结构改（组合 `tabstop`/`tablewidth`/`setfont` 等原语），**默认输出到 `<主题>N_<文件名>/` 文件夹，主题词由 AI 判断并通过 `--topic` 传入，N 自动递增，原文件保持不动**；页面级操作走 Word COM。
6. **Word 导出验证**：`python scripts/docx_format.py export "<主题>N_<文件名>/文档.docx"` 导出 PDF，再 `verify` 检查换行/对齐/页边距。
7. **复验 + 交付**：给用户看渲染图，确认后交付；旁注进批注不进正文。最终交付路径指向 `<主题>N_<文件名>/` 里最新一版的成品。

## 归档规则（保持目录干净）

**触发时机**（AI 主动判断，不必等用户说）：
- 同主题版本文件夹累积 ≥ 4 个时，归档最旧的几个，只留最近 1~2 个有效版。
- 用户明确说"这版不行""回到上一版""用第X版"——被否定的版本归档，好版本保留。
- 用户对某版本不满意、且已有更好的下一版时，旧版归档。

**操作**：
```
python scripts/docx_format.py list 文档.docx                       # 先看有哪些版本
python scripts/docx_format.py archive 文档.docx --folders 学习记录格式1_报告A,学习记录格式2_报告A   # 归档弃版
```

**目录最终形态**（多文件互不干扰）：
```
报告A.docx
报告B.docx
├── 备份_报告A\报告A.docx        ← 原始备份，永不归档
├── 备份_报告B\报告B.docx
├── 学习记录格式1_报告A\报告A.docx  ← A 当前有效版本
├── 学习记录格式2_报告A\报告A.docx  ← A 最新
├── 字体调整1_报告B\报告B.docx      ← B 的有效版本
└── 归档\                      ← 弃版集中处
    ├── 学习记录格式1_报告A\     ← 已被更好版本取代
    └── 字体调整1_报告B\         ← 弃用主题
```

归档前先 `list` 向用户确认要归档哪些（尤其是批量归档时），避免误归档用户还想保留的版本。

## 一个完整示例（说明方法，非固定模板）

下面以"给文档里若干表格加'内容……日期……星期'点线引导"为例，展示通用原语如何组合。**换任何其他格式需求，方法不变，只换机制判断和原语参数。**

1. `inspect` 读结构 → 发现是"两列表格（左内容 / 右日期+星期）"，左格内容后要填点线、右格日期和星期之间要填点线且星期贴行尾。
2. 判断机制：
   - 点线垂直居中 → `MIDDLE_DOT` 引导符（不是偏下的 `DOTS`）
   - "星期"贴行尾 → 右格用 `RIGHT` 对齐制表位
   - 表格超宽 → 先 `tablewidth` 收窄到 8306 dxa
3. 执行：
   ```
   python docx_format.py tablewidth 文档.docx --table 1 --width 8306 --ratio 0.625,0.375
   python docx_format.py tabstop 文档.docx --table 1 --cell 0,0 --tabs "9.4cm,left,middledot" --append "\t"
   python docx_format.py tabstop 文档.docx --table 1 --cell 0,1 --tabs "5.4cm,right,middledot"
   # 右格把"日期 + 空格 + 星期"里的空格 run 换成 tab（需小段脚本，见 references）
   ```
4. `export` 导出 PDF + `verify` 检查（无断行、不超页边距、点线居中）。

## COM 的已知坑（Windows 沙箱下）

- COM 需要**完整权限**：`workspace-write` 沙箱下 Word 打不开 Normal.dotm、无法创建交换文件，会弹窗卡死。需 `danger-full-access`。
- **孤儿锁文件** `~$Normal.dotm`：Word 异常退出残留，会锁模板导致下次打不开，可安全删除。
- 用户自己开着的 Word 占用 Normal.dotm 是正常现象，不影响 COM 起新实例。
- COM 操作会弹窗等待（如文档恢复提示）时可能挂起，注意设置 `DisplayAlerts=0` 并避免无人值守时触发弹窗。

## 脚本

- `scripts/docx_format.py` — 通用原语：`backup` / `inspect` / `tabstop` / `tablewidth` / `setfont` / `export` / `verify` / `validate`，可组合应对任意格式任务。
- `references/mechanisms.md` — 格式机制详表（点线引导符、制表位对齐、单位换算、自动编号、渲染差异、编码安全、字体设置），用于"判断原格式用了哪种机制"。

## 交付规范

- 成品正文不得含占位/解释文字；需要保留的说明用批注。
- 产物用文件工具产出，路径用反引号行内代码给出可点击链接；图片用 `vision_present` 内嵌展示。
- 每次改完明确报告：改了什么、备份在哪、验证结果（几/几项通过）。
