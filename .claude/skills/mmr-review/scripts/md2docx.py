"""제한 마크다운(BRIEF.md 규칙) → 임원 보고용 docx.
사용: python -I md2docx.py <입력.md> <출력.docx> [머리글 문구]
"""
import re
import sys
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

FONT = "맑은 고딕"
NAVY = RGBColor(0x1F, 0x3A, 0x5F)
GREY = RGBColor(0x59, 0x59, 0x59)


def set_font(run, size=None, bold=None, color=None):
    run.font.name = FONT
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), FONT)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def add_inline(p, text, size=9.5, color=None, bold_all=False):
    for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if part:
            set_font(p.add_run(part), size, bold_all or i % 2 == 1, color)


def shade(cell, fill):
    tcPr = cell._element.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), fill)
    tcPr.append(s)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)


def page_number(par):
    for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
        r = par.add_run(); set_font(r, 8, color=GREY)
        if kind:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
        else:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
        r._r.append(e)


def spacing(p, before=0, after=2, line=1.1):
    pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(before), Pt(after), line


def cells_of(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def add_table(doc, rows):
    head, body = rows[0], [r for r in rows[1:] if not re.fullmatch(r"[\s:\-|]+", "|".join(r))]
    n = len(head)
    t = doc.add_table(rows=1 + len(body), cols=n)
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    size = 8 if n >= 7 else 8.5
    for j, txt in enumerate(head):
        c = t.rows[0].cells[j]; c.text = ""
        p = c.paragraphs[0]; add_inline(p, txt, size, bold_all=True); spacing(p, 0, 0, 1.0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER; shade(c, "D9E1F2")
        p.paragraph_format.keep_with_next = True
    repeat_header(t.rows[0])
    for i, r in enumerate(body, 1):
        r = (r + [""] * n)[:n]
        for j, txt in enumerate(r):
            c = t.rows[i].cells[j]; c.text = ""
            p = c.paragraphs[0]; add_inline(p, txt.replace("<br>", "\n"), size); spacing(p, 0, 0, 1.0)
            if (j > 0 and re.search(r"\d", txt) and re.fullmatch(r"[\s\d.,%()+\-−△▲▼pP]+", txt)
                    and not re.search(r"\d{4}-\d{2}", txt)):
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def build(src, out, header_text):
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin, sec.bottom_margin = Cm(1.7), Cm(1.6)
    st = doc.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(9.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    hp = sec.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_font(hp.add_run(header_text), 8, color=GREY)
    fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER; page_number(fp)

    lines = open(src, encoding="utf-8").read().splitlines()
    i, first_title = 0, True
    while i < len(lines):
        line = lines[i]
        s = line.strip()
        if not s or s.startswith("<!--") or s == "---":
            i += 1; continue
        if s.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(cells_of(lines[i])); i += 1
            add_table(doc, rows)
            nxt = next((l.strip() for l in lines[i:] if l.strip()), "")
            if not nxt.startswith(("주:", "주 :", "※", "출처:")):
                spacing(doc.add_paragraph(), 0, 4)
            continue
        m = re.match(r"(#{1,4})\s+(.*)", s)
        if m:
            lvl, txt = len(m.group(1)), m.group(2)
            p = doc.add_paragraph()
            if lvl == 1:
                if not first_title:
                    p.paragraph_format.page_break_before = True
                first_title = False
                add_inline(p, txt, 17, NAVY, True); spacing(p, 0, 4)
            elif lvl == 2:
                add_inline(p, txt, 13, NAVY, True); spacing(p, 12, 4)
                b = OxmlElement("w:pBdr"); bt = OxmlElement("w:bottom")
                for k, v in (("val", "single"), ("sz", "6"), ("space", "1"), ("color", "1F3A5F")):
                    bt.set(qn("w:" + k), v)
                b.append(bt); p._p.get_or_add_pPr().append(b)
            elif lvl == 3:
                add_inline(p, txt, 11, NAVY, True); spacing(p, 8, 3)
            else:
                add_inline(p, txt, 10, None, True); spacing(p, 6, 2)
            p.paragraph_format.keep_with_next = True
            i += 1; continue
        bm = re.match(r"^(\s*)[-*]\s+(.*)", line)
        if bm:
            depth = min(len(bm.group(1).replace("\t", "  ")) // 2, 2)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5 + 0.6 * depth)
            p.paragraph_format.first_line_indent = Cm(-0.4)
            add_inline(p, ("• " if depth == 0 else "– ") + bm.group(2), 9.5 if depth == 0 else 9)
            spacing(p, 0, 1); i += 1; continue
        p = doc.add_paragraph()
        if s.startswith(("주:", "주 :", "※", "출처:")):
            add_inline(p, s, 8, GREY); spacing(p, 2, 8)
        else:
            add_inline(p, s); spacing(p, 0, 3)
        i += 1
    doc.save(out)


if __name__ == "__main__":
    build(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else "PT PAR MMR 2026년 9월 | 팜사업운영그룹 | 사내 한정")
    print("saved", sys.argv[2])
