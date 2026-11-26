#!/usr/bin/env python3
"""
build_docx.py — Render the academic Markdown document to a styled .docx.

Produces a Word document that matches the "Academic Executive" house style
(the reference `Pancreatic Hormones (2).pdf`):

  * Title            19pt Arial Bold, red #C00000, centred, uppercase
  * Section heading  13.6pt Arial Bold, red #C00000, red bottom rule
  * Sub-heading      11.3pt Arial Bold, red #C00000
  * Minor label      10.5pt Arial Bold, blue #2E74B5
  * Body             10.2pt Arial
  * Tables           header row bold red on #F2F2F2, #BFBFBF borders
  * LaTeX math       rendered as Office-native OMML (Word equations)
  * Figures          centred, sized to fit, with bold numbered captions

Usage:
    python3 build_docx.py --md doc.md --out doc.docx
    python3 build_docx.py --md doc.md --out doc.docx --toc
"""

import argparse
import math
import os
import re
import sys
import urllib.parse

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from latex_omml import latex_to_omml  # noqa: E402

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------
RED = RGBColor(0xC0, 0x00, 0x00)        # Header 1: Red
BLUE = RGBColor(0x1F, 0x4E, 0x79)       # Header 2: Blue
SKY_BLUE = RGBColor(0x02, 0x84, 0xC7)   # Header 3: Sky Blue
ORANGE = RGBColor(0xC4, 0x59, 0x11)
BLACK = RGBColor(0x00, 0x00, 0x00)
GREY = RGBColor(0x42, 0x42, 0x44)
SLATE = RGBColor(0x47, 0x55, 0x69)      # Header 4: Slate
TBL_FILL = "F2F2F2"
TBL_BORDER = "BFBFBF"

BODY_PT = 10.2
FONT = "Arial"
MATH_FONT = "Cambria Math"


# ---------------------------------------------------------------------------
# Low-level docx helpers
# ---------------------------------------------------------------------------
def set_cell_bg(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def set_table_borders(table, hex_color=TBL_BORDER, sz=6):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), hex_color)
        borders.append(el)
    tblPr.append(borders)


def set_cell_margins(table, top=60, bottom=60, left=90, right=90):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for name, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{name}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def set_table_widths(table, widths_cm):
    """Fix the table to a total width and give each column an explicit width.

    Word ignores column widths unless `tblLayout` is fixed and every
    `w:gridCol` / `w:tcW` carries the same value, otherwise it re-flows the
    columns to fit the content and squeezes short headers.
    """
    total_dxa = int(sum(widths_cm) * 567)  # 1 cm = 567 twips

    tblPr = table._tbl.tblPr
    # Fixed layout
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    # Total table width
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), str(total_dxa))
    tw.set(qn("w:type"), "dxa")
    tblPr.append(tw)

    # Grid columns
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        table._tbl.remove(grid)
    grid = OxmlElement("w:tblGrid")
    for w in widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w * 567)))
        grid.append(gc)
    table._tbl.insert(list(table._tbl).index(tblPr) + 1, grid)

    # Cell widths
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            if idx < len(widths_cm):
                cell.width = Cm(widths_cm[idx])
                tcPr = cell._tc.get_or_add_tcPr()
                for old in tcPr.findall(qn("w:tcW")):
                    tcPr.remove(old)
                tcw = OxmlElement("w:tcW")
                tcw.set(qn("w:w"), str(int(widths_cm[idx] * 567)))
                tcw.set(qn("w:type"), "dxa")
                tcPr.append(tcw)


def add_bottom_border(paragraph, hex_color="C00000", sz=8):
    pPr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), hex_color)
    borders.append(bottom)
    pPr.append(borders)


def add_page_number_footer(section):
    """Centred page number in the footer."""
    footer = section.footer
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = ""
    run = p.add_run()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run._r.addnext(fld)
    for r in p.runs:
        r.font.name = FONT
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)


# ---------------------------------------------------------------------------
# Inline markdown -> docx runs
# ---------------------------------------------------------------------------
MATH_RE = re.compile(r"\$\$([\s\S]+?)\$\$|\$([^$\n]+?)\$")


def add_runs(paragraph, text, size=BODY_PT, color=BLACK, bold=False, italic=False):
    """Add formatted runs to a paragraph, handling bold/italic/math/images."""
    pos = 0
    for m in MATH_RE.finditer(text):
        if m.start() > pos:
            _add_text_runs(paragraph, text[pos:m.start()], size, color, bold, italic)
        tex = m.group(1) if m.group(1) is not None else m.group(2)
        try:
            omml = latex_to_omml(tex)
            paragraph._p.append(parse_xml_omml(omml))
        except Exception:
            _add_text_runs(paragraph, tex, size, color, bold, italic)
        pos = m.end()
    if pos < len(text):
        _add_text_runs(paragraph, text[pos:], size, color, bold, italic)


def parse_xml_omml(xml_str):
    from docx.oxml import parse_xml
    nsdecls = (
        'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    )
    if "xmlns:m" not in xml_str:
        xml_str = xml_str.replace("<m:oMath", f"<m:oMath {nsdecls}", 1)
    return parse_xml(xml_str)


def _add_text_runs(paragraph, text, size, color, bold, italic):
    """Handle **bold**, *italic*, `code` and plain text."""
    pattern = re.compile(r"(\*\*[^*]+\*\*|__[^_]+__|\*[^*\n]+\*|`[^`]+`)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            _plain(paragraph, text[pos:m.start()], size, color, bold, italic)
        tok = m.group(0)
        if tok.startswith("**") or tok.startswith("__"):
            _plain(paragraph, tok[2:-2], size, color, True, italic)
        elif tok.startswith("*"):
            _plain(paragraph, tok[1:-1], size, color, bold, True)
        else:
            _plain(paragraph, tok[1:-1], size - 0.6, color, bold, italic, mono=True)
        pos = m.end()
    if pos < len(text):
        _plain(paragraph, text[pos:], size, color, bold, italic)


def _plain(paragraph, text, size, color, bold, italic, mono=False):
    if not text:
        return
    r = paragraph.add_run(text)
    r.font.name = "Consolas" if mono else FONT
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.bold = bold
    r.italic = italic
    if mono:
        r.font.highlight_color = None


# ---------------------------------------------------------------------------
# Markdown parsing -> document
# ---------------------------------------------------------------------------
def split_row(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


def is_table_sep(line):
    return bool(re.match(r"^\s*\|?[\s:|-]+\|[\s:|-]*$", line)) and "-" in line


def is_meta_line(line):
    return bool(re.match(r"^\*\*[A-Za-z][^*]{0,40}:\*\*\s*", line.strip()))


def _column_widths(header, rows, ncols, total_cm=16.6, min_cm=2.4):
    """Distribute the table width across columns by content weight.

    Weight = the longest *word* in the column (so long chemical formulas
    don't hog space) blended with the average cell length.  Every column
    keeps at least `min_cm` so headers never collapse.
    """
    weights = []
    for c in range(ncols):
        cells = [header[c]] + [r[c] for r in rows if c < len(r)]
        longest_word = 1
        total = 0
        for cell in cells:
            plain = re.sub(r"[$\\{}^_]", "", cell)
            total += len(plain)
            for word in plain.split():
                longest_word = max(longest_word, len(word))
        avg = total / max(1, len(cells))
        weights.append(min(60, longest_word * 0.6 + avg * 0.4) or 1)

    wsum = sum(weights)
    widths = [max(min_cm, total_cm * w / wsum) for w in weights]

    # Re-normalise so the total still fits the text column.
    scale = total_cm / sum(widths)
    widths = [w * scale for w in widths]
    # Restore the minimum without breaking the total.
    deficit = sum(min_cm - w for w in widths if w < min_cm)
    if deficit > 0:
        donors = [i for i, w in enumerate(widths) if w > min_cm]
        pool = sum(widths[i] - min_cm for i in donors) or 1
        for i in donors:
            widths[i] -= deficit * (widths[i] - min_cm) / pool
    return widths


def build_docx(md_path, out_path, title=None, md_base=None, page_numbers=True):
    md_base = md_base or os.path.dirname(os.path.abspath(md_path))
    with open(md_path) as fh:
        lines = fh.read().split("\n")

    doc = Document()

    # Page setup: A4 with generous margins (matches the reference document).
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(1.9)
    if page_numbers:
        add_page_number_footer(sec)

    # Base style
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(BODY_PT)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.28

    i = 0
    para_buf = []
    first_title = True

    def flush_para():
        nonlocal para_buf
        if not para_buf:
            return
        # Each front-matter metadata line stands alone (never merged).
        if all(is_meta_line(l) for l in para_buf):
            for l in para_buf:
                p = doc.add_paragraph()
                p.alignment = (
                    WD_ALIGN_PARAGRAPH.CENTER if first_title else WD_ALIGN_PARAGRAPH.LEFT
                )
                p.paragraph_format.space_after = Pt(1)
                add_runs(p, l, size=BODY_PT - 0.4)
            para_buf = []
            return
        text = " ".join(para_buf)
        para_buf = []
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_runs(p, text)

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            flush_para()
            i += 1
            continue

        # horizontal rule
        if re.match(r"^\s*(-{3,}|\*{3,}|_{3,})\s*$", line):
            flush_para()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            add_bottom_border(p, "D9D9D9", sz=4)
            i += 1
            continue

        # heading
        h = re.match(r"^(#{1,6})\s+(.*)$", line)
        if h:
            flush_para()
            level = len(h.group(1))
            text = h.group(2).strip()
            p = doc.add_paragraph()
            if level == 1:
                if first_title:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_after = Pt(9)
                    r = p.add_run(text.upper())
                    r.font.name = FONT
                    r.font.size = Pt(19)
                    r.bold = True
                    r.font.color.rgb = RED
                    first_title = False
                else:
                    # Header 1: Red
                    p.paragraph_format.space_before = Pt(18)
                    p.paragraph_format.space_after = Pt(6)
                    p.paragraph_format.keep_with_next = True
                    add_runs(p, text, size=15.5, color=RED, bold=True)
                    add_bottom_border(p, "C00000", sz=8)
            elif level == 2:
                # Header 2: Blue
                p.paragraph_format.space_before = Pt(14)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.keep_with_next = True
                add_runs(p, text, size=13.0, color=BLUE, bold=True)
                add_bottom_border(p, "1F4E79", sz=4)
            elif level == 3:
                # Header 3: Sky Blue
                p.paragraph_format.space_before = Pt(10)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.keep_with_next = True
                add_runs(p, text, size=11.5, color=SKY_BLUE, bold=True)
            else:
                # Header 4: Slate
                p.paragraph_format.space_before = Pt(8)
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.keep_with_next = True
                add_runs(p, text, size=10.5, color=SLATE, bold=True)
            i += 1
            continue

        # display math block
        if stripped.startswith("$$"):
            flush_para()
            first = stripped
            if first.endswith("$$") and len(first) > 4:
                tex = first[2:-2]
                i += 1
            else:
                tex = first[2:]
                i += 1
                while i < len(lines) and not lines[i].strip().endswith("$$"):
                    tex += "\n" + lines[i]
                    i += 1
                i += 1
                tex = re.sub(r"\$\$\s*$", "", tex)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(7)
            try:
                p._p.append(parse_xml_omml(latex_to_omml(tex)))
            except Exception:
                add_runs(p, tex)
            continue

        # table
        if "|" in line and i + 1 < len(lines) and is_table_sep(lines[i + 1]):
            flush_para()
            sep = split_row(lines[i + 1])
            header = split_row(line)
            i += 2
            rows = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(split_row(lines[i]))
                i += 1
            ncols = len(header)
            table = doc.add_table(rows=1, cols=ncols)
            table.style = "Table Grid"
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            set_table_borders(table)
            set_cell_margins(table)
            hdr = table.rows[0].cells
            for c in range(ncols):
                set_cell_bg(hdr[c], TBL_FILL)
                cp = hdr[c].paragraphs[0]
                cp.paragraph_format.space_after = Pt(1)
                add_runs(cp, header[c], size=9.4, color=RED, bold=True)
            for r in rows:
                cells = table.add_row().cells
                for c in range(ncols):
                    cp = cells[c].paragraphs[0]
                    cp.paragraph_format.space_after = Pt(1)
                    add_runs(cp, r[c] if c < len(r) else "", size=9.4)
            set_table_widths(table, _column_widths(header, rows, ncols))
            continue

        # image
        img = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)\s*$", stripped)
        if img:
            flush_para()
            src = img.group(2)
            alt = img.group(1)
            abs_path = os.path.normpath(
                os.path.join(md_base, urllib.parse.unquote(src))
            )
            if os.path.exists(abs_path):
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(5)
                p.paragraph_format.space_after = Pt(3)
                run = p.add_run()
                run.add_picture(abs_path, width=Cm(15.0))
            else:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_runs(p, f"[missing image: {src}]", size=9, color=GREY)
            i += 1
            continue

        # list
        li = re.match(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$", line)
        if li:
            flush_para()
            indent = len(li.group(1)) // 2
            ordered = bool(re.match(r"^\d", li.group(2)))
            style = "List Number" if ordered else "List Bullet"
            try:
                p = doc.add_paragraph(style=style)
            except KeyError:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.7)
                p.paragraph_format.first_line_indent = Cm(-0.35)
            if indent:
                p.paragraph_format.left_indent = Cm(0.7 + 0.6 * indent)
                p.paragraph_format.first_line_indent = Cm(-0.35)
            p.paragraph_format.space_after = Pt(3)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_runs(p, li.group(3))
            i += 1
            continue

        # blockquote
        if stripped.startswith(">"):
            flush_para()
            buf = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip().lstrip(">").strip())
                i += 1
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.7)
            add_runs(p, " ".join(buf), size=BODY_PT - 0.5, color=GREY)
            continue

        para_buf.append(stripped)
        i += 1

    flush_para()

    # Document properties
    doc.core_properties.title = title or "Course Document"
    doc.core_properties.author = "Pepar Academic"

    doc.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--md", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--title", default=None)
    ap.add_argument(
        "--no-page-numbers",
        action="store_true",
        help="Omit page number footer",
    )
    args = ap.parse_args()
    out = build_docx(args.md, args.out, args.title, page_numbers=not args.no_page_numbers)
    print(f"Wrote {out} ({os.path.getsize(out)/1024:.1f} KB)")


if __name__ == "__main__":
    main()
