# -*- coding: utf-8 -*-
"""docx 페이지 수 근사 추정 (폰트 메트릭 기반). 정확한 렌더러 부재 시 검증용."""
import sys, math, unicodedata
from docx import Document
from docx.oxml.ns import qn

path = sys.argv[1] if len(sys.argv) > 1 else "assist.docx"
d = Document(path)
sec = d.sections[0]
A4_W_pt = sec.page_width / 12700.0
A4_H_pt = sec.page_height / 12700.0
mL = sec.left_margin / 12700.0
mR = sec.right_margin / 12700.0
mT = sec.top_margin / 12700.0
mB = sec.bottom_margin / 12700.0
colsEl = sec._sectPr.xpath("./w:cols")[0]
ncol = int(colsEl.get(qn("w:num")) or "1")
space = float(colsEl.get(qn("w:space")) or "0") / 20.0  # twips->pt
text_w = A4_W_pt - mL - mR
col_w = (text_w - space * (ncol - 1)) / ncol
col_h = A4_H_pt - mT - mB


def cw(ch, s):
    if ch == ' ':
        return 0.30 * s
    if ord(ch) > 0x1100 and unicodedata.east_asian_width(ch) in ('W', 'F', 'A'):
        return 1.0 * s
    return 0.52 * s


tot = 0.0
for p in d.paragraphs:
    t = p.text
    s = 13.0
    for r in p.runs:
        if r.font.size:
            s = r.font.size.pt
    li = p.paragraph_format.left_indent.pt if p.paragraph_format.left_indent else 0
    eff = col_w - li
    if not t.strip():
        wr = 1
    else:
        w = sum(cw(c, s) for c in t)
        wr = max(1, math.ceil(w / eff))
    sa = p.paragraph_format.space_after.pt if p.paragraph_format.space_after else 0
    sb = p.paragraph_format.space_before.pt if p.paragraph_format.space_before else 0
    tot += wr * s * 1.20 + sa + sb

cols_needed = tot / col_h
pages = cols_needed / ncol
print(f"cols={ncol} col_w={col_w:.0f}pt col_h={col_h:.0f}pt  text_h={tot:.0f}pt")
print(f"cols_needed={cols_needed:.2f}  est_pages={pages:.2f}")
