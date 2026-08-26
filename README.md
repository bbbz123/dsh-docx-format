# dsh-docx-format

一个在 Windows 上**安全地调整 Word 文档格式**的 DSH（DeepSeek Harness）技能。

核心信条：**先判断原格式用了哪种 Word 机制，再动手；改前必备份；改后必用 Word 导出验证**。

## 能做什么

- 论文/报告格式调整（字体、字号、行距、页边距、首行缩进、页眉页脚、参考文献格式等）
- 点线引导（制表位引导符，居中点 `MIDDLE_DOT` vs 偏下句点 `DOTS` 的识别与使用）
- 表格制表位对齐（左/中/右/小数点/竖线）与点线填充
- 表格宽度收窄到正文页边距内
- 自动编号（"（1）（2）"式）
- 中西文字体分别设置（`ascii/hAnsi` + `eastAsia` 三槽）
- Word 批注承载旁注信息（正文零污染）
- 文档完整性校验（`ZipFile.testzip`）

## 安装

将 `SKILL.md`、`references/`、`scripts/` 放到 DSH 技能目录：

```
~/.dsh/skills/docx-format/
├── SKILL.md
├── references/
│   └── mechanisms.md
└── scripts/
    └── docx_format.py
```

## 工具分工（本机环境）

| 工具 | 用途 |
|---|---|
| python-docx | 样式/字体/行距/表格/制表位/缩进/自动编号（主力） |
| Word COM | 页眉页脚/页码/目录/批注/导出 PDF（页面级操作 + 格式验收） |
| WPS COM | 处理 .wps 文档 |
| LibreOffice | 格式转换（不做格式验收，渲染有差异） |
| pandoc | docx ↔ Markdown 整篇转换 |

## 安全流程

1. **备份**原文件 → `备份_<文件名>/`
2. **读原格式**（`inspect`）→ 判断用了哪种 Word 机制
3. **出方案** → 破坏性操作先让用户确认
4. **精确修改** → 输出到 `<主题>N_<文件名>/`（原文件永不就地覆盖）
5. **Word 导出验证** → 检查换行/对齐/页边距
6. **归档**弃版 → `归档/`

## 命令行原语

```powershell
python scripts/docx_format.py backup   文档.docx
python scripts/docx_format.py inspect  文档.docx
python scripts/docx_format.py tabstop  文档.docx --table 1 --cell 0,0 --tabs "9.4cm,left,middledot" --append "\t"
python scripts/docx_format.py tablewidth 文档.docx --table 1 --width 8306 --ratio 0.625,0.375
python scripts/docx_format.py setfont  文档.docx --style Normal --cn 宋体 --en "Times New Roman" --size 12
python scripts/docx_format.py export   文档.docx --out out.pdf
python scripts/docx_format.py verify   out.pdf --nowrap 星期五
python scripts/docx_format.py validate 文档.docx
python scripts/docx_format.py list     文档.docx
python scripts/docx_format.py archive  文档.docx --folders 主题1_文件名
```

## 最高原则：用户习惯优先

本技能里的所有规则——尤其是命名规范、版本/备份/归档的目录组织方式——都是**默认参考，不是硬性约束**。用户有自己的命名和整理习惯时，一律配合用户。

## 依赖

- Python 3.8+，`python-docx`、`pymupdf`、`pywin32`
- Microsoft Word（用于 COM 验收导出）

## License

MIT
