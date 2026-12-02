"""build_master.py — (re)generate the CV and cover-letter master templates.

Run:  uv run build_master.py [-o exports]

Creates:
  master_cv.docx      A4 portrait. Masthead paragraphs (CVName / CVSummary /
                      CVContact) + one empty 2-column body table (sidebar |
                      main) with a FIXED grid, ready for fill_cv.py to fill.
  master_letter.docx  A4 portrait. Letterhead paragraphs (LetterName /
                      LetterContact) + body styles for fill_letter.py.

Style contract (fill_cv.py relies on these style IDs existing):
  CVName         19pt bold, tight after-spacing       (masthead name)
  CVSummary      9pt body                             (about-me paragraph)
  CVContact      8pt grey, larger after-spacing       (one contact line)
  SectionHeading 10pt bold, 18pt before / 8pt after   (uniform in both columns)
  JobTitle       9.5pt bold, keep-with-next, right tab stop at column width
  JobDate        character style, 8pt grey            (date run on the title line)
  Bullet         9pt, hanging indent, fixed spacing, no manual empty paragraphs
  CVText         9pt plain paragraph (non-bullet main-column lines)
  SidebarText    8.5pt, tighter spacing              (sidebar lines)

Font is 1pt smaller than the first version on purpose: with the original
padding restored, the -1pt keeps the whole CV on one A4 page while the
original spacing keeps the stacked bold sidebar labels readable.
  LetterName / LetterContact / LetterBody  cover letter equivalents

Grid: the handoff suggested sidebar 5000 / main 11000 twips, which is wider
than A4 portrait, so the same 31:69 ratio is scaled to the usable width:
margins 1.5 cm -> 18.0 cm usable -> sidebar 3190 / main 7015 twips.
"""

import argparse
from pathlib import Path

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

GREY = RGBColor(0x59, 0x59, 0x59)
BODY_FONT = "Calibri"

SIDEBAR_TW = 3190
MAIN_TW = 7015
MAIN_WIDTH_CM = MAIN_TW / 567.0          # twips -> cm (1440 tw = 1 in = 2.54 cm)


def _style(doc, sid, name, base="Normal", font=BODY_FONT, size=10, bold=False,
           color=None, before=0, after=4, keep_next=False, line=None):
    from docx.enum.style import WD_STYLE_TYPE
    st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    st.base_style = doc.styles[base]
    st.style_id = sid
    st.quick_style = True
    f = st.font
    f.name, f.size, f.bold = font, Pt(size), bold
    if color is not None:
        f.color.rgb = color
    pf = st.paragraph_format
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.keep_with_next = keep_next
    if line is not None:
        pf.line_spacing = line
    return st


def _page_setup(doc):
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.left_margin = s.right_margin = Cm(1.5)
    s.top_margin, s.bottom_margin = Cm(1.4), Cm(1.4)
    return s


def _fixed_table(doc, rows, cols, widths_tw, border=False):
    """Fixed-layout table (w:tblLayout type='fixed') with an exact tblGrid."""
    t = doc.add_table(rows=rows, cols=cols)
    tbl = t._tbl
    tblPr = tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    # pin the grid: each w:gridCol gets an explicit w:w, and each cell a w:tcW
    grid = tbl.find(qn("w:tblGrid"))
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths_tw):
        gc.set(qn("w:w"), str(w))
    for row in t.rows:
        for cell, w in zip(row.cells, widths_tw):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(w))
            tcW.set(qn("w:type"), "dxa")
    if not border:
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{edge}")
            e.set(qn("w:val"), "none")
            borders.append(e)
        tblPr.append(borders)
    return t


def build_cv_master() -> Document:
    doc = Document()
    _page_setup(doc)
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = BODY_FONT, Pt(9)

    _style(doc, "CVName", "CV Name", size=19, bold=True, after=4)
    _style(doc, "CVSummary", "CV Summary", after=4)
    _style(doc, "CVContact", "CV Contact", size=8, color=GREY, after=14)
    _style(doc, "SectionHeading", "Section Heading", size=10, bold=True,
           before=18, after=8)
    _style(doc, "JobTitle", "Job Title", size=9.5, bold=True, before=6,
           after=2, keep_next=True)
    _style(doc, "Bullet", "CV Bullet", after=2)
    _style(doc, "CVText", "CV Text", after=4)
    _style(doc, "SidebarText", "Sidebar Text", size=8.5, after=3)

    # JobTitle carries the right tab stop the renderer fills dates into.
    # Inside a table cell, tab stops are relative to the cell text area
    # (column width minus left/right cell margins ~0.19 cm each).
    jt = doc.styles["Job Title"]
    jt.paragraph_format.tab_stops.add_tab_stop(
        Cm(MAIN_WIDTH_CM - 0.4), WD_TAB_ALIGNMENT.RIGHT)

    # JobDate is a CHARACTER style (applied to the date run on the title line)
    from docx.enum.style import WD_STYLE_TYPE
    jd = doc.styles.add_style("Job Date", WD_STYLE_TYPE.CHARACTER)
    jd.style_id = "JobDate"
    jd.font.name, jd.font.size, jd.font.bold = BODY_FONT, Pt(8), False
    jd.font.color.rgb = GREY

    # Bullet: hanging indent so wrapped lines align past the literal bullet
    b = doc.styles["CV Bullet"]
    b.paragraph_format.left_indent = Cm(0.42)
    b.paragraph_format.first_line_indent = Cm(-0.42)
    b.paragraph_format.widow_control = True

    # masthead placeholder paragraphs (fill_cv finds them by style)
    doc.add_paragraph("", style="CV Name")
    doc.add_paragraph("", style="CV Summary")
    doc.add_paragraph("", style="CV Contact")

    # body table: sidebar (left, narrow) | main (right, wide), 1 placeholder row
    _fixed_table(doc, rows=1, cols=2, widths_tw=[SIDEBAR_TW, MAIN_TW])
    return doc


def build_letter_master() -> Document:
    doc = Document()
    _page_setup(doc)
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = BODY_FONT, Pt(11)

    _style(doc, "LetterName", "Letter Name", size=14, bold=True, after=2)
    _style(doc, "LetterContact", "Letter Contact", size=9, color=GREY, after=14)
    _style(doc, "LetterBody", "Letter Body", after=10)
    _style(doc, "LetterClosing", "Letter Closing", after=0)

    doc.add_paragraph("", style="Letter Name")
    doc.add_paragraph("", style="Letter Contact")
    return doc


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("-o", "--outdir", default=".",
                    help="output dir for master_cv.docx / master_letter.docx")
    args = ap.parse_args()
    out = Path(args.outdir)
    out.mkdir(parents=True, exist_ok=True)
    build_cv_master().save(out / "master_cv.docx")
    build_letter_master().save(out / "master_letter.docx")
    print(f"built master_cv.docx + master_letter.docx in {out}")


if __name__ == "__main__":
    main()
