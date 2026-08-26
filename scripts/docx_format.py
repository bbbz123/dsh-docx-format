#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
docx_format.py — Word 文档格式安全调整工具（docx-format 技能配套脚本）

通用原语（可组合，不绑定任何具体文档结构）：

  backup    <docx>
      备份到同目录 "备份_<文件名>/" 文件夹（原名，多次自动加序号 _2/_3，不写日期）

  inspect   <docx>
      读出段落样式/制表位/缩进/表格结构，用于"先判断格式机制"

  tabstop   <docx> --table N --cell R,C
            --tabs "位置1,对齐1,引导1[;位置2,对齐2,引导2]"
            [--append TEXT] [--topic 主题] [--out 路径]
      给指定表格单元格的段落设置制表位（可多个），可选在段落尾追加文本（如 \t）
      位置单位：cm / pt / dxa（如 "9.4cm"、"266pt"、"5191dxa"）
      对齐：left / center / right / decimal / bar
      引导：spaces / dots / dashes / lines / heavy / middledot
      输出：--out 指定路径；默认输出到同目录 "<主题>N_<文件名>/" 文件夹
            （主题由 --topic 指定，AI 判断；文件名自动取当前文档名，避免多文件撞车）

  tablewidth <docx> --table N --width DXA [--ratio A,B,C...] [--topic 主题] [--out 路径]
      设置表格总宽（dxa），可选按比例分配各列宽

  setfont   <docx> --style 样式名 --cn 中文字体 --en 西文字体 [--size N] [--topic 主题] [--out 路径]
      给某段落/字符样式设置中西文字体（同时改 ascii/hAnsi/eastAsia 三个槽）

  export    <docx> [--out OUT.pdf]
      用 Word COM 导出 PDF（格式验收渲染，以 Word 为准）

  verify    <pdf> [--margin-left PT] [--margin-right PT] [--nowrap KEYWORD]
      检查 PDF：内容是否溢出页边距；可选检测某关键词是否被断行拆分

  validate  <docx>
      校验 docx 完整性（ZipFile.testzip）

  list      <docx>
      列出同目录下该文件的所有版本文件夹（<主题>N_<文件名>），供 AI 判断是否该归档

  archive   <docx> --folders 主题1_文件名,主题2_文件名
      把指定的版本文件夹移入同目录 "归档/" 文件夹，保持目录干净。
      用于：版本过多时归档旧版；用户对某版不满意且有更好新版时归档弃版。
      （不传 --folders 时只列出当前版本文件夹，不移动）

用法示例（组合原语，原文件不动，修改进 <主题>N_<文件名>/ 文件夹）：
  python docx_format.py backup "D:\作业\报告A.docx"
  python docx_format.py inspect "D:\作业\报告A.docx"
  python docx_format.py tablewidth "D:\作业\报告A.docx" --table 1 --width 8306 --ratio 0.625,0.375 --topic 学习记录格式
  python docx_format.py tabstop "D:\作业\学习记录格式1_报告A\报告A.docx" --table 1 --cell 0,0 --tabs "9.4cm,left,middledot" --append "\t" --topic 学习记录格式
  python docx_format.py setfont "D:\作业\学习记录格式1_报告A\报告A.docx" --style Normal --cn 宋体 --en "Times New Roman" --size 12 --topic 学习记录格式
  python docx_format.py export "D:\作业\学习记录格式1_报告A\报告A.docx" --out out.pdf
  python docx_format.py verify out.pdf --margin-left 90 --margin-right 505 --nowrap 星期五
  python docx_format.py validate "D:\作业\学习记录格式1_报告A\报告A.docx"
  python docx_format.py list "D:\作业\报告A.docx"
  python docx_format.py archive "D:\作业\报告A.docx" --folders 学习记录格式1_报告A,学习记录格式2_报告A
"""
import sys
import re
import shutil

sys.stdout.reconfigure(encoding="utf-8")

from docx import Document
from docx.shared import Pt, Emu
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# A4 21cm, 边距 3.17cm => 正文宽 14.65cm = 8306 dxa
A4_BODY_DXA = 8306
DXA_TO_EMU = 635

ALIGN_MAP = {
    "left": WD_TAB_ALIGNMENT.LEFT,
    "center": WD_TAB_ALIGNMENT.CENTER,
    "right": WD_TAB_ALIGNMENT.RIGHT,
    "decimal": WD_TAB_ALIGNMENT.DECIMAL,
    "bar": WD_TAB_ALIGNMENT.BAR,
}
LEADER_MAP = {
    "spaces": WD_TAB_LEADER.SPACES,
    "dots": WD_TAB_LEADER.DOTS,
    "dashes": WD_TAB_LEADER.DASHES,
    "lines": WD_TAB_LEADER.LINES,
    "heavy": WD_TAB_LEADER.HEAVY,
    "middledot": WD_TAB_LEADER.MIDDLE_DOT,
}


def parse_len(s):
    """解析 '9.4cm' / '266pt' / '5191dxa' 为 EMU 整数"""
    s = s.strip().lower()
    m = re.match(r"^([\d.]+)\s*(cm|pt|dxa)$", s)
    if not m:
        raise ValueError(f"无法解析长度: {s!r}")
    v = float(m.group(1))
    unit = m.group(2)
    if unit == "cm":
        return int(v * 360000)
    if unit == "pt":
        return int(v * 12700)
    return int(v * DXA_TO_EMU)  # dxa


def parse_tabs(spec):
    """解析 'pos,align,leader;pos,align,leader' 为 [(emu, align, leader), ...]"""
    tabs = []
    for part in spec.split(";"):
        part = part.strip()
        if not part:
            continue
        pos, align, leader = [x.strip().lower() for x in part.split(",")]
        if align not in ALIGN_MAP:
            raise ValueError(f"未知对齐: {align!r}（可用 {list(ALIGN_MAP)}）")
        if leader not in LEADER_MAP:
            raise ValueError(f"未知引导: {leader!r}（可用 {list(LEADER_MAP)}）")
        tabs.append((parse_len(pos), ALIGN_MAP[align], LEADER_MAP[leader]))
    return tabs


def get_body_width_dxa(doc):
    sec = doc.sections[0]
    return int((sec.page_width.emu - sec.left_margin.emu - sec.right_margin.emu) / DXA_TO_EMU)


def _basename_noext(path):
    import os
    return os.path.splitext(os.path.basename(path))[0]


def next_version_folder(dirpath, topic, fname):
    """返回同目录下下一个 '<主题>N_<文件名>' 文件夹名（N 从 1 递增，自动跳过已存在的）。
    topic 为主题词（AI 判断），fname 为文件名（去扩展名），避免多文件多版本撞车。"""
    import os
    n = 0
    pat = re.compile(rf"^{re.escape(topic)}(\d+)_{re.escape(fname)}$")
    for name in os.listdir(dirpath):
        m = pat.match(name)
        if m:
            n = max(n, int(m.group(1)))
    return f"{topic}{n+1}_{fname}"


def resolve_output(path, args):
    """修改类命令的输出路径（原文件永不就地覆盖，除非显式 --out）：
    --out PATH     → 输出到 PATH
    默认           → 输出到同目录下 "<主题>N_<文件名>/" 文件夹
                     （主题由 --topic 指定，AI 判断；N 自动递增）
    """
    import os
    out = getattr(args, "out", None)
    if out:
        return out
    topic = getattr(args, "topic", None) or "修改"
    fname = _basename_noext(path)
    dirpath = os.path.dirname(os.path.abspath(path))
    folder = os.path.join(dirpath, next_version_folder(dirpath, topic, fname))
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, os.path.basename(path))


# ---------------- 子命令 ----------------

def cmd_backup(path, args):
    """备份到同目录 '备份_<文件名>/' 文件夹，原名，多次自动加序号；不写日期。"""
    import os
    fname = _basename_noext(path)
    folder = os.path.join(os.path.dirname(os.path.abspath(path)), f"备份_{fname}")
    os.makedirs(folder, exist_ok=True)
    base = os.path.basename(path)
    name, ext = os.path.splitext(base)
    dst = os.path.join(folder, base)
    i = 2
    while os.path.exists(dst):
        dst = os.path.join(folder, f"{name}_{i}{ext}")
        i += 1
    shutil.copy2(path, dst)
    print(f"备份完成: {dst}")


def cmd_inspect(path, args):
    doc = Document(path)
    print(f"=== 段落（{len(doc.paragraphs)} 段）===")
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        fi = p.paragraph_format.first_line_indent
        tabs = [
            (round(tb.position / 360000, 2), tb.alignment.name, tb.leader.name)
            for tb in p.paragraph_format.tab_stops
        ]
        print(f"[{i}] ({p.style.name}) 缩进={fi} 制表位={tabs} | {t[:40]}")
    print(f"\n=== 表格（{len(doc.tables)} 个）===")
    print(f"正文可用宽 {get_body_width_dxa(doc)} dxa")
    for ti, tb in enumerate(doc.tables):
        if tb.rows:
            first = tb.rows[0].cells[0].text[:20]
            print(f"表{ti}: {len(tb.rows)}行x{len(tb.columns)}列 首格={first}")


def cmd_tabstop(path, args):
    doc = Document(path)
    ti = int(args.table)
    r, c = [int(x) for x in args.cell.split(",")]
    cell = doc.tables[ti].rows[r].cells[c]
    p = cell.paragraphs[0]
    tabs = parse_tabs(args.tabs)
    if not getattr(args, "keep", False):
        p.paragraph_format.tab_stops.clear_all()
    for pos, align, leader in tabs:
        p.paragraph_format.tab_stops.add_tab_stop(Emu(pos), align, leader)
    if getattr(args, "append", None):
        text = args.append.replace("\\t", "\t").replace("\\n", "\n")
        p.add_run(text)
    out = resolve_output(path, args)
    doc.save(out)
    print(f"完成：表{ti} 单元格({r},{c}) 设置 {len(tabs)} 个制表位" + (f"，追加 {getattr(args, 'append', None)!r}" if getattr(args, "append", None) else "") + f" → {out}")


def cmd_tablewidth(path, args):
    doc = Document(path)
    ti = int(args.table)
    width = int(args.width) if getattr(args, "width", None) else A4_BODY_DXA
    tb = doc.tables[ti]
    # 表格总宽
    tblPr = tb._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW"); tblPr.append(tblW)
    tblW.set(qn("w:w"), str(width)); tblW.set(qn("w:type"), "dxa")
    # 列宽
    if getattr(args, "ratio", None):
        ratios = [float(x) for x in args.ratio.split(",")]
        n = len(tb.columns)
        if len(ratios) != n:
            print(f"警告: ratio 数量({len(ratios)}) != 列数({n})，跳过列宽分配")
        else:
            s = sum(ratios)
            widths = [int(width * x / s) for x in ratios]
            widths[-1] += width - sum(widths)
            for i, row in enumerate(tb.rows):
                for j, w in enumerate(widths):
                    if j < len(row.cells):
                        tc = row.cells[j]._tc
                        tcPr = tc.get_or_add_tcPr()
                        tcW = tcPr.find(qn("w:tcW"))
                        if tcW is None:
                            tcW = OxmlElement("w:tcW"); tcPr.append(tcW)
                        tcW.set(qn("w:w"), str(w)); tcW.set(qn("w:type"), "dxa")
    # 网格
    grid = tb._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        cols = grid.findall(qn("w:gridCol"))
        n = len(cols)
        if n > 0 and not getattr(args, "ratio", None):
            each = width // n
            for i, c in enumerate(cols):
                c.set(qn("w:w"), str(each + (width - each * n if i == n - 1 else 0)))
    out = resolve_output(path, args)
    doc.save(out)
    print(f"完成：表{ti} 宽度设为 {width} dxa → {out}")


def cmd_export(path, args):
    out = getattr(args, "out", None) or path.replace(".docx", "_验收.pdf")
    import win32com.client
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        d = word.Documents.Open(path, False, True)
        d.ExportAsFixedFormat(out, 17)  # 17 = wdExportFormatPDF
        d.Close(False)
        print(f"Word 导出成功: {out}")
    finally:
        word.Quit()


def cmd_verify(path, args):
    import fitz
    pdf = fitz.open(path)
    ml = float(getattr(args, "margin_left", None) or 90)
    mr = float(getattr(args, "margin_right", None) or 505.4)
    kw = getattr(args, "nowrap", None)
    print(f"=== 验证 {path}（正文区 {ml}~{mr}pt）===")
    overflow = 0
    for pno in range(len(pdf)):
        page = pdf[pno]
        d = page.get_text("dict")
        for block in d["blocks"]:
            for line in block.get("lines", []):
                x0 = min(s["bbox"][0] for s in line["spans"])
                x1 = max(s["bbox"][2] for s in line["spans"])
                txt = "".join(s["text"] for s in line["spans"])
                if x0 < ml - 0.5 or x1 > mr + 0.5:
                    overflow += 1
                    print(f"  第{pno+1}页 溢出 左={x0:.1f} 右={x1:.1f} | {txt.strip()[:45]}")
    print(f"溢出行: {overflow}")
    if kw:
        full = "".join(pdf[p].get_text() for p in range(len(pdf)))
        broken = f"{kw}\n" in full or (len(kw) > 1 and kw[:-1] in full and kw[-1:] in full and f"{kw[:-1]}\n{kw[-1:]}" in full)
        print(f"关键词 {kw!r} 断行: {'是 ✗' if broken else '否 ✓'}")


def cmd_setfont(path, args):
    doc = Document(path)
    style_name = args.style
    cn = args.cn
    en = getattr(args, "en", None) or "Times New Roman"
    size = float(args.size) if getattr(args, "size", None) else None
    style = doc.styles[style_name]
    style.font.name = en
    if size:
        style.font.size = Pt(size)
    rpr = style.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
    rf.set(qn("w:ascii"), en)
    rf.set(qn("w:hAnsi"), en)
    rf.set(qn("w:eastAsia"), cn)
    out = resolve_output(path, args)
    doc.save(out)
    print(f"完成：样式 {style_name!r} 中文字体={cn} 西文字体={en}" + (f" 字号={size}" if size else "") + f" → {out}")


def cmd_validate(path, args):
    import zipfile
    bad = zipfile.ZipFile(path).testzip()
    if bad is None:
        print(f"✓ {path} 完整性校验通过（无损坏）")
    else:
        print(f"✗ 检测到损坏成员: {bad}")


def _version_folders(dirpath, fname):
    """列出同目录下该文件的所有版本文件夹（<主题>N_<文件名>），按名字排序。"""
    import os
    result = []
    suffix = f"_{fname}"
    for name in os.listdir(dirpath):
        full = os.path.join(dirpath, name)
        if os.path.isdir(full) and name.endswith(suffix) and re.match(r"^.+\d+_", name):
            result.append(name)
    return sorted(result)


def cmd_list(path, args):
    import os
    fname = _basename_noext(path)
    dirpath = os.path.dirname(os.path.abspath(path))
    folders = _version_folders(dirpath, fname)
    print(f"=== {fname} 的版本文件夹（{dirpath}）===")
    if not folders:
        print("（无）")
        return
    for name in folders:
        print(f"  {name}/")


def cmd_archive(path, args):
    """把指定的版本文件夹移入同目录 '归档/' 文件夹，保持目录干净。"""
    import os
    import shutil
    dirpath = os.path.dirname(os.path.abspath(path))
    targets = [x.strip() for x in (getattr(args, "folders", "") or "").split(",") if x.strip()]
    if not targets:
        print("未指定要归档的文件夹，用 --folders 主题1_文件名,主题2_文件名 指定")
        print("当前版本文件夹：")
        for name in _version_folders(dirpath, _basename_noext(path)):
            print(f"  {name}/")
        return
    archive_dir = os.path.join(dirpath, "归档")
    os.makedirs(archive_dir, exist_ok=True)
    for name in targets:
        src = os.path.join(dirpath, name)
        if not os.path.isdir(src):
            print(f"跳过（不存在）: {name}")
            continue
        dst = os.path.join(archive_dir, name)
        i = 2
        while os.path.exists(dst):
            dst = os.path.join(archive_dir, f"{name}_{i}")
            i += 1
        shutil.move(src, dst)
        print(f"已归档: {name}/ → {os.path.relpath(dst, os.path.dirname(dirpath))}")


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return
    cmd = sys.argv[1]
    rest = sys.argv[2:]
    args = type("A", (), {})()
    pos = []
    i = 0
    while i < len(rest):
        a = rest[i]
        if a.startswith("--"):
            key = a[2:].replace("-", "_")
            if i + 1 < len(rest) and not rest[i + 1].startswith("--"):
                setattr(args, key, rest[i + 1]); i += 2
            else:
                setattr(args, key, True); i += 1
        else:
            pos.append(a); i += 1
    if not pos:
        print(__doc__); return
    path = pos[0]
    if cmd == "backup":
        cmd_backup(path, args)
    elif cmd == "inspect":
        cmd_inspect(path, args)
    elif cmd == "tabstop":
        cmd_tabstop(path, args)
    elif cmd == "tablewidth":
        cmd_tablewidth(path, args)
    elif cmd == "setfont":
        cmd_setfont(path, args)
    elif cmd == "list":
        cmd_list(path, args)
    elif cmd == "archive":
        cmd_archive(path, args)
    elif cmd == "export":
        cmd_export(path, args)
    elif cmd == "verify":
        cmd_verify(path, args)
    elif cmd == "validate":
        cmd_validate(path, args)
    else:
        print(f"未知命令: {cmd}"); print(__doc__)


if __name__ == "__main__":
    main()
