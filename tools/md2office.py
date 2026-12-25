#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md2office.py —— 把 AI 输出的 Markdown 文本，一键转成 Word / Excel

用法：
    python md2office.py 文件.md              # 自动：有表格出 Excel，同时出 Word
    python md2office.py 文件.md --docx       # 只出 Word
    python md2office.py 文件.md --xlsx       # 只出 Excel
    python md2office.py --clipboard          # 读剪贴板内容
    python md2office.py 文件.md -o 我的文件   # 指定输出文件名（不含扩展名）
"""

import os
import re
import sys
import argparse
import datetime

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("缺少 python-docx，请先运行：pip install python-docx")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("缺少 openpyxl，请先运行：pip install openpyxl")
    sys.exit(1)


BODY_FONT = "宋体"
HEAD_FONT = "黑体"
CODE_FONT = "Consolas"


# ---------------------------------------------------------------- 解析

def split_row(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def strip_md(s):
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"__(.+?)__", r"\1", s)
    s = re.sub(r"`(.+?)`", r"\1", s)
    s = re.sub(r"\[(.+?)\]\(.+?\)", r"\1", s)
    return s.strip()


SEP_RE = re.compile(r"^\|[\s:\-\|]+\|$")
P_START_RE = re.compile(r"^(#{1,6}\s|[\-\*\+]\s|\d+[\.\)]\s|\||>|```)")


def parse_blocks(text):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks = []
    i, n = 0, len(lines)

    while i < n:
        raw = lines[i]
        s = raw.strip()

        if not s:
            i += 1
            continue

        if s.startswith("```"):
            i += 1
            buf = []
            while i < n and not lines[i].strip().startswith("```"):
                buf.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", "\n".join(buf)))
            continue

        if s.startswith("|") and i + 1 < n and SEP_RE.match(lines[i + 1].strip()):
            header = split_row(s)
            i += 2
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                if not SEP_RE.match(lines[i].strip()):
                    rows.append(split_row(lines[i]))
                i += 1
            blocks.append(("table", [header] + rows))
            continue

        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            blocks.append(("h%d" % len(m.group(1)), m.group(2).strip()))
            i += 1
            continue

        if re.match(r"^(\-{3,}|\*{3,}|_{3,})$", s):
            blocks.append(("hr", ""))
            i += 1
            continue

        if re.match(r"^[\-\*\+]\s+", s):
            items = []
            while i < n and re.match(r"^[\-\*\+]\s+", lines[i].strip()):
                items.append(re.sub(r"^[\-\*\+]\s+", "", lines[i].strip()))
                i += 1
            blocks.append(("ul", items))
            continue

        if re.match(r"^\d+[\.\)]\s+", s):
            items = []
            while i < n and re.match(r"^\d+[\.\)]\s+", lines[i].strip()):
                items.append(re.sub(r"^\d+[\.\)]\s+", "", lines[i].strip()))
                i += 1
            blocks.append(("ol", items))
            continue

        if s.startswith(">"):
            buf = []
            while i < n and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip().lstrip(">").strip())
                i += 1
            blocks.append(("quote", " ".join(x for x in buf if x)))
            continue

        buf = [s]
        i += 1
        while i < n and lines[i].strip() and not P_START_RE.match(lines[i].strip()):
            buf.append(lines[i].strip())
            i += 1
        blocks.append(("p", " ".join(buf)))

    return blocks


# ---------------------------------------------------------------- Word

def set_run_font(run, name, size=None, bold=None, color=None):
    run.font.name = name
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)


def add_rich(paragraph, text, size=11, base_font=BODY_FONT):
    parts = re.split(r"(\*\*[^*]+\*\*|`[^`]+`)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = paragraph.add_run(part[2:-2])
            set_run_font(r, base_font, size, bold=True)
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            r = paragraph.add_run(part[1:-1])
            set_run_font(r, CODE_FONT, size - 0.5)
        else:
            r = paragraph.add_run(part)
            set_run_font(r, base_font, size)


def set_shading(element, color):
    pPr = element.get_or_add_pPr() if hasattr(element, "get_or_add_pPr") else element
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    pPr.append(shd)


def set_cell_shading(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def build_docx(blocks, out_path, title=None):
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)

    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)

    if title:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(12)
        r = p.add_run(title)
        set_run_font(r, HEAD_FONT, 18, bold=True)

    head_sizes = {1: 18, 2: 15, 3: 13, 4: 12, 5: 11.5, 6: 11}

    for block in blocks:
        kind = block[0]

        if kind.startswith("h") and kind[1:].isdigit():
            level = int(kind[1:])
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12 if level <= 2 else 8)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.3
            r = p.add_run(strip_md(block[1]))
            set_run_font(r, HEAD_FONT, head_sizes.get(level, 11), bold=True)

        elif kind == "p":
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.5
            add_rich(p, block[1])

        elif kind in ("ul", "ol"):
            for idx, item in enumerate(block[1], 1):
                p = doc.add_paragraph(style="List Number" if kind == "ol" else "List Bullet")
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.4
                add_rich(p, item)

        elif kind == "quote":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8)
            p.paragraph_format.space_after = Pt(6)
            add_rich(p, block[1], size=10.5)
            pPr = p._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), "F5F5F5")
            pPr.append(shd)

        elif kind == "code":
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.left_indent = Cm(0.4)
            r = p.add_run(block[1])
            set_run_font(r, CODE_FONT, 9)
            pPr = p._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), "F5F5F5")
            pPr.append(shd)

        elif kind == "hr":
            p = doc.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pbdr = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "6")
            bottom.set(qn("w:color"), "BFBFBF")
            pbdr.append(bottom)
            pPr.append(pbdr)

        elif kind == "table":
            rows = [r for r in block[1] if any(c.strip() for c in r)]
            if not rows:
                continue
            cols = max(len(r) for r in rows)
            table = doc.add_table(rows=len(rows), cols=cols)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER

            for ri, row in enumerate(rows):
                for ci in range(cols):
                    cell = table.cell(ri, ci)
                    cell.text = ""
                    para = cell.paragraphs[0]
                    para.paragraph_format.space_after = Pt(2)
                    val = strip_md(row[ci]) if ci < len(row) else ""
                    run = para.add_run(val)
                    set_run_font(run, BODY_FONT, 10, bold=(ri == 0))
                    if ri == 0:
                        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        set_cell_shading(cell, "D9E2F3")

            doc.add_paragraph().paragraph_format.space_after = Pt(2)

    doc.save(out_path)
    return out_path


# ---------------------------------------------------------------- Excel

def disp_width(s):
    w = 0
    for ch in s:
        w += 2 if ord(ch) > 127 else 1
    return w


THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def build_xlsx(tables, out_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    head_fill = PatternFill("solid", fgColor="305496")
    head_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10)

    for ti, rows in enumerate(tables, 1):
        rows = [r for r in rows if any(c.strip() for c in r)]
        if not rows:
            continue
        cols = max(len(r) for r in rows)

        ws = wb.create_sheet(title="表%d" % ti if len(tables) > 1 else "数据")

        for ri, row in enumerate(rows, 1):
            for ci in range(1, cols + 1):
                val = strip_md(row[ci - 1]) if ci - 1 < len(row) else ""
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.border = BORDER
                if ri == 1:
                    cell.font = head_font
                    cell.fill = head_fill
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.font = body_font
                    num = val.replace(",", "")
                    align = "right" if re.fullmatch(r"-?\d+(\.\d+)?", num) else "left"
                    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=False)

        widths = {}
        for row in rows:
            for ci in range(cols):
                v = strip_md(row[ci]) if ci < len(row) else ""
                widths[ci] = max(widths.get(ci, 6), min(disp_width(v) + 3, 55))
        for ci in range(cols):
            ws.column_dimensions[get_column_letter(ci + 1)].width = widths.get(ci, 10)

        ws.row_dimensions[1].height = 26
        ws.freeze_panes = "A2"
        if len(rows) > 1 and cols > 0:
            ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(cols), len(rows))

    if not wb.sheetnames:
        return None

    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------- 主流程

def read_clipboard():
    try:
        import tkinter
        root = tkinter.Tk()
        root.withdraw()
        text = root.clipboard_get()
        root.destroy()
        return text
    except Exception:
        return None


def main():
    parser = argparse.ArgumentParser(description="Markdown 转 Word/Excel")
    parser.add_argument("input", nargs="?", help="输入文件（.md / .txt）")
    parser.add_argument("-o", "--output", help="输出文件名，不含扩展名")
    parser.add_argument("--docx", action="store_true", help="只生成 Word")
    parser.add_argument("--xlsx", action="store_true", help="只生成 Excel")
    parser.add_argument("--format", choices=["docx", "xlsx", "both"], help="指定输出格式（兼容旧用法）")
    parser.add_argument("--clipboard", action="store_true", help="从剪贴板读取")
    parser.add_argument("--title", help="文档标题（可选）")
    args = parser.parse_args()

    text = None
    base = None

    if args.clipboard:
        text = read_clipboard()
        if not text:
            print("剪贴板为空或读取失败。")
            return 1
        base = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "输出", "剪贴板_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
        os.makedirs(os.path.dirname(base), exist_ok=True)
    else:
        if not args.input:
            parser.print_help()
            return 1
        path = args.input.strip().strip('"')
        if not os.path.isfile(path):
            print("找不到文件：%s" % path)
            return 1
        try:
            with open(path, "r", encoding="utf-8") as f:
                text = f.read()
        except UnicodeDecodeError:
            with open(path, "r", encoding="gbk", errors="ignore") as f:
                text = f.read()
        base = os.path.splitext(path)[0]

    if args.output:
        base = args.output if os.path.isabs(args.output) else os.path.join(os.path.dirname(base), args.output)

    blocks = parse_blocks(text)
    tables = [b[1] for b in blocks if b[0] == "table"]

    title = args.title
    if not title:
        for b in blocks:
            if b[0] == "h1":
                title = None
                break

    made = []

    if args.format:
        want_docx = args.format in ("docx", "both")
        want_xlsx = args.format in ("xlsx", "both")
    else:
        want_docx = args.docx or not args.xlsx
        want_xlsx = args.xlsx or not args.docx

    if want_docx:
        p = base + ".docx"
        build_docx(blocks, p, title=None)
        made.append(p)

    if want_xlsx:
        if tables:
            p = base + ".xlsx"
            r = build_xlsx(tables, p)
            if r:
                made.append(r)
        elif args.xlsx:
            print("文本里没有识别到表格，无法生成 Excel。")

    if not made:
        print("没有生成任何文件。")
        return 1

    print("转换完成：")
    for p in made:
        print("  " + p)
    return 0


if __name__ == "__main__":
    sys.exit(main())
