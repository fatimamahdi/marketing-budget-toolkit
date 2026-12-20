#!/usr/bin/env python3
"""Convert the guide from Markdown to Word. Usage: md_to_docx.py in.md out.docx

Supports headings, paragraphs, bullet and numbered lists, tables, fenced code
and **bold** / `code` inline. Needs python-docx.
"""
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Cm

BURGUNDY = RGBColor(0x6F, 0x16, 0x32)
DARK = RGBColor(0x3C, 0x0B, 0x1D)
INLINE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*)")


def shade(cell, hex_fill):
    tc = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc.append(shd)


def runs(par, text, size=None, color=None, bold=None):
    for part in INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = par.add_run(part[2:-2]); r.bold = True
        elif part.startswith("`") and part.endswith("`"):
            r = par.add_run(part[1:-1]); r.font.name = "Consolas"
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = par.add_run(part[1:-1]); r.italic = True
        else:
            r = par.add_run(part)
        if size: r.font.size = Pt(size)
        if color is not None: r.font.color.rgb = color
        if bold is not None and not r.bold: r.bold = bold


def table(doc, lines):
    rows = [[c.strip() for c in ln.strip().strip("|").split("|")] for ln in lines]
    rows = [r for i, r in enumerate(rows) if i != 1]
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, text in enumerate(row):
            cell = t.cell(i, j)
            par = cell.paragraphs[0]
            if i == 0:
                shade(cell, "6F1632")
                runs(par, text, size=10, color=RGBColor(0xFF, 0xFF, 0xFF), bold=True)
            else:
                runs(par, text, size=10)
    doc.add_paragraph()


def convert(src, dst):
    doc = Document()
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2.2)
        s.top_margin = s.bottom_margin = Cm(2.2)
    base = doc.styles["Normal"]
    base.font.name = "Arial"
    base.font.size = Pt(11)
    for name, size, color in (("Title", 26, DARK), ("Heading 1", 16, BURGUNDY), ("Heading 2", 13, DARK)):
        st = doc.styles[name]
        st.font.name = "Arial"; st.font.size = Pt(size); st.font.color.rgb = color; st.font.bold = True
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    lines = open(src, encoding="utf-8").read().split("\n")
    i = 0
    while i < len(lines):
        ln = lines[i]
        if ln.startswith("```"):
            i += 1
            block = []
            while i < len(lines) and not lines[i].startswith("```"):
                block.append(lines[i]); i += 1
            par = doc.add_paragraph()
            par.paragraph_format.left_indent = Cm(0.6)
            r = par.add_run("\n".join(block)); r.font.name = "Consolas"; r.font.size = Pt(9.5)
        elif ln.startswith("# "):
            doc.add_paragraph(ln[2:], style="Title")
        elif ln.startswith("## "):
            doc.add_paragraph(ln[3:], style="Heading 1")
        elif ln.startswith("### "):
            doc.add_paragraph(ln[4:], style="Heading 2")
        elif ln.startswith("|"):
            block = []
            while i < len(lines) and lines[i].startswith("|"):
                block.append(lines[i]); i += 1
            table(doc, block)
            continue
        elif re.match(r"^- ", ln):
            runs(doc.add_paragraph(style="List Bullet"), ln[2:])
        elif re.match(r"^\d+\. ", ln):
            runs(doc.add_paragraph(style="List Number"), re.sub(r"^\d+\. ", "", ln))
        elif ln.strip():
            runs(doc.add_paragraph(), ln)
        i += 1
    doc.core_properties.author = "Fatima Mahdi"
    doc.core_properties.title = "How to build next year's marketing forecast and budget"
    doc.save(dst)


if __name__ == "__main__":
    convert(sys.argv[1], sys.argv[2])
    print("wrote", sys.argv[2])
