# 格式机制详表（docx-format 技能参考）

判断"原图/原文档用了哪种 Word 机制"时查这张表。核心原则：**先识别机制，再选择实现**。本表描述的是通用机制，不绑定任何具体文档。

## 点线引导符（dot leader）

OOXML 制表位引导符 `w:tabs/w:tab/@w:leader`，python-docx 枚举 `WD_TAB_LEADER`：

| 枚举 | 值 | 渲染 | 视觉位置 | 适用 |
|---|---|---|---|---|
| `SPACES` | 0 | 空格 | — | 无引导 |
| `DOTS` | 1 | `.` 句点 | **基线偏下** | 英文目录类，中文不推荐 |
| `DASHES` | 2 | `-` 短横 | 基线 | 少用 |
| `LINES` | 3 | 下划线 | 基线 | 填空线 |
| `HEAVY` | 4 | 粗下划线 | 基线 | 填空线 |
| `MIDDLE_DOT` | 5 | `·` 中间点 | **垂直居中** | 中文正式文档首选 |

**判断方法**：看原图点线的垂直位置。居中 → `MIDDLE_DOT`；贴底 → `DOTS`。这是"符号识别"的典型场景。

## 制表位对齐（tab alignment）

OOXML `w:tabs/w:tab/@w:val`，python-docx 枚举 `WD_TAB_ALIGNMENT`：

| 枚举 | 含义 | 典型场景 |
|---|---|---|
| `LEFT` | 内容从制表位向右排 | 常规定位 |
| `CENTER` | 内容居中对齐制表位 | 居中式标题 |
| `RIGHT` | 内容右对齐到制表位（贴行尾） | 行尾日期/页码/星期 |
| `DECIMAL` | 小数点对齐 | 数字列 |
| `BAR` | 竖线 | 分隔线 |

**判断方法**：看原图内容是否贴右边距/行尾。贴行尾 → `RIGHT` 制表位。这是"格式识别"的典型场景。

## 单位换算

- 制表位位置 EMU：`1 dxa = 635 EMU`；`1 cm = 360000 EMU`；`1 pt = 12700 EMU`
- 单元格内容区宽度 = 格宽 − 左右边距（默认各 120 dxa）
- A4 页面：宽 21cm，左右边距 3.17cm → 正文可用宽 = 14.65cm = 8306 dxa = 415.3pt

## 表格内制表位引导（通用机制）

在表格单元格内，用"制表位 + 引导符"做视觉填充线（如点线、下划线），而非手打符号或另加列。**此机制适用于任何"单元格内容后填充引导线"的需求**，例如"项目名……数值""条目……页码""标签……值"等。

通用做法（`tabstop` 原语）：
1. 给目标单元格段落设置制表位：位置 = 单元格内容区宽度，对齐按需（贴行尾用 `RIGHT`），引导符按需（居中点用 `MIDDLE_DOT`）。
2. 在内容后追加 `\t`（或用 `RIGHT` 制表位把后续内容推到行尾）。

要点：
- 制表位位置 = 单元格宽 − 240 dxa（左右边距各 120）
- 若后续内容要贴行尾：段落对齐设 `LEFT`，用 `RIGHT` 制表位
- 若单元格内容已很长，点线空间不足时，先 `tablewidth` 收窄或缩小字号
- 原文本里"日期 + 空格 + 星期"这类空格分隔，需把空格 run 替换为 `\t`

## 表格宽度约束

- 表格总宽（`w:tblW`）必须 ≤ 正文可用宽（A4 = 8306 dxa）
- 同步改：`tblW`、每个 `w:gridCol`、每个单元格 `w:tcW`
- 多列按比例分配（`tablewidth --ratio`），避免溢出页边距

## 自动编号（"（1）（2）"）

- `numbering.xml` 注册 `abstractNum`：`w:numFmt val="decimal"`、`w:lvlText val="（%1）"`
- 段落加 `w:numPr` → `w:ilvl` + `w:numId`
- `decimal` 渲染"（1）"；`chineseCounting` 渲染"（一）"（别混用，看原图要哪种）

## 强调/旁注信息的存放

需要保留但不进正文的说明 → **Word 批注（Comment）**：
- 正文文本提取完全不含批注内容
- 导出 PDF 自动消失
- "审阅→删除→删除所有批注"一键清空

## 编码安全（中文文档，Windows）

- **不通过 PowerShell 管道/here-string 传中文**（会乱码），写 UTF-8 `.py` 脚本文件再执行。
- 执行前缀：`$env:PYTHONUTF8='1'; python -X utf8 脚本.py`
- 脚本开头：`sys.stdout.reconfigure(encoding="utf-8")`
- 中文路径用 raw 字符串 `r"D:\中文目录\文件.docx"` 或正斜杠 `/`
- 保存 docx 无需担心内部编码（OOXML 本身 UTF-8），要担心的是**脚本文件**和**控制台输出**的编码。

## 中文字体设置（python-docx）

只设 `run.font.name` 不会改中文。必须同时设三个字体槽：

```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_font(run, cn="宋体", en="Times New Roman", size=12, bold=False):
    run.font.name = en
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
    rf.set(qn("w:ascii"), en)     # 西文
    rf.set(qn("w:hAnsi"), en)     # 西文高 ANSI
    rf.set(qn("w:eastAsia"), cn)  # 中文
```

常规搭配：正文宋体 / 标题黑体，西文 Times New Roman 或 Arial。

## 保存后完整性校验

```python
import zipfile
assert zipfile.ZipFile("文档.docx").testzip() is None  # None = 无损坏
```

## Word COM vs LibreOffice 渲染差异

| 场景 | Word COM 导出 | LibreOffice 导出 |
|---|---|---|
| 中间点引导符 MIDDLE_DOT | ✓ 正常居中 | ✓ 正常 |
| 紧贴内容的制表位点线 | ✓ 正常渲染 | ✗ 可能漏渲染（空间不足时） |
| 中文与数字间空格 | 不加空格 | 加空格（如"2026 年"） |

**结论：格式验收一律用 Word COM 导出 PDF；LibreOffice 只做格式转换。**

## COM 沙箱坑（Windows）

- `workspace-write` 沙箱下 Word 打不开 Normal.dotm、无法创建交换文件 → 弹窗卡死。需 `danger-full-access`。
- 孤儿锁文件 `~$Normal.dotm`：Word 异常退出残留，锁定模板。可安全删除。
- 用户开着的 Word 占用 Normal.dotm 是正常的，不影响 COM 起新实例。
- COM 操作遇弹窗（文档恢复提示等）会挂起等待，注意设 `DisplayAlerts=0` 并避免无人值守时触发。
