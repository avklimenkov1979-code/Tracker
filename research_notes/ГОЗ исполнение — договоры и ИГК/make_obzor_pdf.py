"""Собирает PDF из ОБЗОР_*.md: python3 make_obzor_pdf.py вход.md выход.pdf"""
import re, sys
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.fonts import addMapping

pdfmetrics.registerFont(TTFont('S', '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'))
pdfmetrics.registerFont(TTFont('SB', '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'))
pdfmetrics.registerFont(TTFont('SM', '/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf'))
addMapping('S', 0, 0, 'S'); addMapping('S', 1, 0, 'SB'); addMapping('S', 0, 1, 'S'); addMapping('S', 1, 1, 'SB')

INK = colors.HexColor('#1f2933'); ACC = colors.HexColor('#1d4e89'); MUT = colors.HexColor('#5b6670')
WARN = colors.HexColor('#9a3412'); BG = colors.HexColor('#eef3f9'); WBG = colors.HexColor('#fff4ec')
LINE = colors.HexColor('#b8c4d1')
st = {
    'title': ParagraphStyle('t', fontName='SB', fontSize=16, leading=20, textColor=ACC, spaceAfter=6),
    'h2': ParagraphStyle('h2', fontName='SB', fontSize=12.5, leading=16, textColor=ACC, spaceBefore=10, spaceAfter=5),
    'h3': ParagraphStyle('h3', fontName='SB', fontSize=10.5, leading=13.5, textColor=INK, spaceBefore=6, spaceAfter=3),
    'b': ParagraphStyle('b', fontName='S', fontSize=9.2, leading=12.5, textColor=INK, spaceAfter=3),
    'li': ParagraphStyle('li', fontName='S', fontSize=9.2, leading=12.5, textColor=INK, leftIndent=12, bulletIndent=2, spaceAfter=1.5),
    'li2': ParagraphStyle('li2', fontName='S', fontSize=9.2, leading=12.5, textColor=INK, leftIndent=24, bulletIndent=14, spaceAfter=1.5),
    'td': ParagraphStyle('td', fontName='S', fontSize=8.4, leading=11, textColor=INK),
    'th': ParagraphStyle('th', fontName='SB', fontSize=8.4, leading=11, textColor=ACC),
    'warn': ParagraphStyle('w', fontName='S', fontSize=9, leading=12, textColor=WARN),
}


def inline(s):
    s = s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    s = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', s)
    s = re.sub(r'`(.+?)`', r'<font name="SM">\1</font>', s)
    return s


def table(rows):
    rows = [r for r in rows if not re.match(r'^\|\s*-', r)]
    cells = [[c.strip() for c in r.strip().strip('|').split('|')] for r in rows]
    n = len(cells[0])
    data = [[Paragraph(inline(c), st['th'] if i == 0 else st['td']) for c in r] for i, r in enumerate(cells)]
    w = 180 * mm
    if n == 2:
        cw = [w * 0.28, w * 0.72]
    elif n == 3:
        cw = [w * 0.22, w * 0.43, w * 0.35]
    else:
        cw = [w / n] * n
    t = Table(data, colWidths=cw, repeatRows=1)
    t.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('BACKGROUND', (0, 0), (-1, 0), BG),
                           ('GRID', (0, 0), (-1, -1), 0.4, LINE), ('TOPPADDING', (0, 0), (-1, -1), 3),
                           ('BOTTOMPADDING', (0, 0), (-1, -1), 3)]))
    return [t, Spacer(1, 6)]


def build(src, dst):
    lines = open(src, encoding='utf-8').read().split('\n')
    S, i, title = [], 0, 'Обзор'
    while i < len(lines):
        l = lines[i]
        if l.startswith('# '):
            title = l[2:].strip(); S.append(Paragraph(inline(title), st['title']))
        elif l.startswith('## '):
            S.append(Paragraph(inline(l[3:]), st['h2']))
        elif l.startswith('### '):
            S.append(Paragraph(inline(l[4:]), st['h3']))
        elif l.startswith('|'):
            rows = []
            while i < len(lines) and lines[i].startswith('|'):
                rows.append(lines[i]); i += 1
            S += table(rows); continue
        elif l.startswith('> '):
            box = Table([[Paragraph(inline(l[2:]), st['warn'])]], colWidths=[180 * mm])
            box.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, -1), WBG), ('BOX', (0, 0), (-1, -1), 0.6, WARN),
                                     ('LEFTPADDING', (0, 0), (-1, -1), 6), ('TOPPADDING', (0, 0), (-1, -1), 5),
                                     ('BOTTOMPADDING', (0, 0), (-1, -1), 5)]))
            S += [box, Spacer(1, 6)]
        elif re.match(r'^\s{2,}- ', l):
            S.append(Paragraph(inline(l.strip()[2:]), st['li2'], bulletText='–'))
        elif l.startswith('- '):
            S.append(Paragraph(inline(l[2:]), st['li'], bulletText='•'))
        elif re.match(r'^\d+\. ', l):
            m = re.match(r'^(\d+)\. (.*)', l)
            S.append(Paragraph(inline(m.group(2)), st['li'], bulletText=m.group(1) + '.'))
        elif l.strip() == '---':
            S.append(Spacer(1, 4))
        elif l.strip():
            S.append(Paragraph(inline(l), st['b']))
        i += 1

    def footer(c, d):
        c.saveState(); c.setFont('S', 7.5); c.setFillColor(MUT)
        c.drawString(15 * mm, 10 * mm, title[:95] + ' — обзор от 17.12.2026')
        c.drawRightString(195 * mm, 10 * mm, f'стр. {d.page}'); c.restoreState()

    doc = SimpleDocTemplate(dst, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm,
                            bottomMargin=16 * mm, title=title, author='')
    doc.build(S, onFirstPage=footer, onLaterPages=footer)


if __name__ == '__main__':
    build(sys.argv[1], sys.argv[2])
    print('ok')
