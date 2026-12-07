# -*- coding: utf-8 -*-
"""Bao cao de 8: CSDL quan ly thu vien, chuong 1 den 4."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = r"C:\Users\ducmi\Downloads\Bao_cao_Nguyen_Dinh_An_25T600967.docx"


def font(run, size=13, bold=False, italic=False, name="Times New Roman", color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(a), name)


def P(doc, text="", size=13, bold=False, italic=False, align="justify", before=0, after=6,
      first=0, color=None, name="Times New Roman"):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.15
    p.alignment = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
    }[align]
    if first:
        pf.first_line_indent = Cm(first)
    if text:
        font(p.add_run(text), size, bold, italic, name, color)
    return p


def H(doc, text, level):
    size = {1: 15, 2: 13, 3: 13}[level]
    return P(doc, text, size=size, bold=True, align="left", before=12, after=6,
             color=(0x1F, 0x3A, 0x5F))


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def cell(c, text, bold=False, size=11, center=False, color=None, fill=None):
    c.text = ""
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    font(p.add_run(text), size, bold, color=color)
    if fill:
        shade(c, fill)


def table(doc, headers, rows, widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    t.autofit = True
    for i, h in enumerate(headers):
        cell(t.rows[0].cells[i], h, bold=True, size=11, center=True, color=(255, 255, 255), fill="1F3A5F")
    for r, row in enumerate(rows):
        fill = "F4F7FB" if r % 2 else None
        for c, val in enumerate(row):
            cell(t.rows[r + 1].cells[c], val, size=11, center=(c == 0), fill=fill)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    P(doc, "", after=4)
    return t


def code(doc, title, sql):
    P(doc, title, size=12, bold=True, italic=True, align="left", before=6, after=2)
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    c = t.cell(0, 0)
    shade(c, "F7F7F7")
    c.text = ""
    first = True
    for line in sql.strip("\n").split("\n"):
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        font(p.add_run(line if line else " "), 9, name="Consolas")
    P(doc, "", after=6)


def bullet(doc, text):
    p = P(doc, "", align="left", after=2)
    p.paragraph_format.left_indent = Cm(0.75)
    font(p.add_run("•  " + text), 13)


def page_number(paragraph):
    run = paragraph.add_run()
    font(run, 11)

    def fld(kind, instr=None):
        r = paragraph.add_run()
        font(r, 11)
        el = OxmlElement("w:fldChar" if kind != "instr" else "w:instrText")
        if kind == "instr":
            el.set(qn("xml:space"), "preserve")
            el.text = instr
            r._r.append(el)
        else:
            el.set(qn("w:fldCharType"), kind)
            r._r.append(el)

    # rebuild cleanly
    paragraph.clear()
    r1 = paragraph.add_run()
    font(r1, 11)
    b = OxmlElement("w:fldChar")
    b.set(qn("w:fldCharType"), "begin")
    r1._r.append(b)
    r2 = paragraph.add_run()
    font(r2, 11)
    ins = OxmlElement("w:instrText")
    ins.set(qn("xml:space"), "preserve")
    ins.text = " PAGE "
    r2._r.append(ins)
    r3 = paragraph.add_run()
    font(r3, 11)
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    r3._r.append(e)


