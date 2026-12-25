# -*- coding: utf-8 -*-
"""把速查表 Markdown 转成排版干净的 A4 PDF（中文用系统宋体/黑体，字形完整不乱码）。"""
import os
import re
import sys

from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (BaseDocTemplate, Frame, KeepTogether, LongTable,
                                PageTemplate, Paragraph, Spacer, TableStyle)

# 用真实字体嵌入，避免 CID 字体缺字导致错字/乱码
FONT_DIR = r'C:\Windows\Fonts'
pdfmetrics.registerFont(TTFont('SongTi', os.path.join(FONT_DIR, 'simsun.ttc'), subfontIndex=0))
pdfmetrics.registerFont(TTFont('HeiTi', os.path.join(FONT_DIR, 'simhei.ttf')))
pdfmetrics.registerFontFamily('SongTi', normal='SongTi', bold='HeiTi',
                              italic='SongTi', boldItalic='HeiTi')
FONY = 'SongTi'
FONB = 'HeiTi'

INK = colors.HexColor('#1a1a1a')
ACCENT = colors.HexColor('#1f4e79')
GREY = colors.HexColor('#5a5a5a')
LINE = colors.HexColor('#c9d3dd')
BAND = colors.HexColor('#eef3f8')

S = {
    'h1': ParagraphStyle('h1', fontName=FONB, fontSize=20, leading=26, textColor=ACCENT,
                         spaceAfter=6, spaceBefore=0),
    'sub': ParagraphStyle('sub', fontName=FONY, fontSize=9.5, leading=14, textColor=GREY),
    'h2': ParagraphStyle('h2', fontName=FONB, fontSize=12.6, leading=17, textColor=ACCENT,
                         spaceBefore=7.5, spaceAfter=4, keepWithNext=1),
    'h3': ParagraphStyle('h3', fontName=FONB, fontSize=11, leading=16, textColor=INK,
                         spaceBefore=8, spaceAfter=3, keepWithNext=1),
    'body': ParagraphStyle('body', fontName=FONY, fontSize=9.35, leading=13.7, textColor=INK,
                           alignment=TA_LEFT, spaceAfter=3, wordWrap='CJK'),
    'bullet': ParagraphStyle('bullet', fontName=FONY, fontSize=9.1, leading=13.2, textColor=INK,
                             leftIndent=12, bulletIndent=2, bulletFontName='Helvetica',
                             bulletFontSize=8.5, spaceAfter=1.8, wordWrap='CJK'),
    'th': ParagraphStyle('th', fontName=FONB, fontSize=8.9, leading=12, textColor=ACCENT, wordWrap='CJK'),
    'td': ParagraphStyle('td', fontName=FONY, fontSize=8.7, leading=11.4, textColor=INK, wordWrap='CJK'),
    'tdc': ParagraphStyle('tdc', fontName=FONY, fontSize=9.6, leading=14, textColor=INK),
}


def esc(t):
    t = t.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    t = re.sub(r'\*\*(.+?)\*\*', r'<font color="#1f4e79">\1</font>', t)
    t = re.sub(r'(Unit \d)(?=[A-Za-z])', r'\1 ', t)
    t = re.sub(r'P(\d+)[-\u2013]P(\d+)', r'P\1～P\2', t)
    t = re.sub(r'`(.+?)`', r'\1', t)
    return t


def is_ascii(ch):
    return ord(ch) < 128


def vis_len(t):
    """视觉宽度：中文按 2，英文按 1（估算列宽用）"""
    return sum(1 if is_ascii(c) else 2 for c in t)


def split_row(line):
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|'):
        line = line[:-1]
    return [c.strip() for c in line.split('|')]


def make_table(rows, avail):
    head, body = rows[0], rows[1:]
    ncol = len(head)
    weights = []
    for i in range(ncol):
        w = max([vis_len(head[i])] + [vis_len(r[i]) if i < len(r) else 0 for r in body])
        weights.append(max(4, min(w, 60)))
    total = sum(weights)
    widths = [avail * w / total for w in weights]
    # 单列过窄时给一个下限
    floor = 14 * mm
    for i, w in enumerate(widths):
        if w < floor and ncol <= 6:
            widths[i] = floor
    s = sum(widths)
    widths = [w * avail / s for w in widths]

    data = [[Paragraph(esc(c), S['th']) for c in head]]
    for r in body:
        r = r + [''] * (ncol - len(r))
        data.append([Paragraph(esc(c), S['td']) for c in r])
    t = LongTable(data, colWidths=widths, repeatRows=1, hAlign='LEFT')
    style = [
        ('BACKGROUND', (0, 0), (-1, 0), BAND),
        ('LINEBELOW', (0, 0), (-1, 0), 0.9, ACCENT),
        ('GRID', (0, 1), (-1, -1), 0.35, LINE),
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('TOPPADDING', (0, 0), (-1, -1), 2.4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2.4),
    ]
    for i in range(2, len(data), 2):
        style.append(('BACKGROUND', (0, i), (-1, i), colors.HexColor('#fafbfd')))
    t.setStyle(TableStyle(style))
    return t


def parse(md, avail, prefix=''):
    flow = []
    lines = md.splitlines()
    i = 0
    first_h1 = True
    while i < len(lines):
        raw = lines[i]
        line = raw.strip()
        if not line:
            i += 1
            continue
        if line.startswith('# '):
            txt = line[2:].strip()
            if first_h1:
                flow.append(Paragraph(esc(prefix + txt), S['h1']))
                flow.append(Spacer(1, 1.2 * mm))
                first_h1 = False
            else:
                flow.append(Paragraph(esc(txt), S['h2']))
            i += 1
            continue
        if line.startswith('## '):
            flow.append(Paragraph(esc(line[3:].strip()), S['h2']))
            i += 1
            continue
        if line.startswith('### '):
            flow.append(Paragraph(esc(line[4:].strip()), S['h3']))
            i += 1
            continue
        if line.startswith('|'):
            rows = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                cells = split_row(lines[i])
                if not all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c):
                    rows.append(cells)
                i += 1
            if rows:
                flow.append(Spacer(1, 1.5 * mm))
                flow.append(make_table(rows, avail))
                flow.append(Spacer(1, 2 * mm))
            continue
        if line.startswith('>'):
            buf = []
            while i < len(lines) and lines[i].strip().startswith('>'):
                buf.append(lines[i].strip().lstrip('>').strip())
                i += 1
            flow.append(Paragraph(esc(' '.join(buf)), S['sub']))
            flow.append(Spacer(1, 1.5 * mm))
            continue
        if re.match(r'^([-*+]|\d+\.)\s+', line):
            buf = []
            while i < len(lines) and re.match(r'^([-*+]|\d+\.)\s+', lines[i].strip()):
                item = re.sub(r'^([-*+]|\d+\.)\s+', '', lines[i].strip())
                buf.append('· ' + item if not item[:1].isdigit() else item)
                i += 1
            for b in buf:
                para = Paragraph(esc(b[2:].strip()) if b.startswith('· ') else esc(b),
                                 S['bullet'], bulletText='•' if b.startswith('· ') else None)
                flow.append(para)
            flow.append(Spacer(1, 1 * mm))
            continue
        flow.append(Paragraph(esc(line), S['body']))
        i += 1
    return flow


def build(src, dst, footer, prefix='', author='self-learning-kit'):
    with open(src, 'r', encoding='utf-8') as f:
        md = f.read()
    doc = BaseDocTemplate(dst, pagesize=A4,
                          leftMargin=15 * mm, rightMargin=15 * mm,
                          topMargin=14 * mm, bottomMargin=12 * mm,
                          title=os.path.splitext(os.path.basename(dst))[0],
                          author=author)
    avail = doc.width

    def deco(canvas, doc_):
        canvas.saveState()
        canvas.setFont(FONY, 8)
        canvas.setFillColor(GREY)
        w, h = A4
        canvas.setStrokeColor(LINE)
        canvas.setLineWidth(0.5)
        canvas.line(15 * mm, 11 * mm, w - 15 * mm, 11 * mm)
        canvas.drawString(15 * mm, 7 * mm, footer)
        canvas.drawRightString(w - 15 * mm, 7 * mm, '第 %d 页' % canvas.getPageNumber())
        canvas.restoreState()

    frame = Frame(doc.leftMargin, doc.bottomMargin, doc.width, doc.height, id='n',
                  leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id='main', frames=[frame], onPage=deco)])
    doc.build(parse(md, avail, prefix))


if __name__ == '__main__':
    build(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else '',\
          sys.argv[4] if len(sys.argv) > 4 else '')
    print('OK', sys.argv[2], os.path.getsize(sys.argv[2]), 'bytes')
