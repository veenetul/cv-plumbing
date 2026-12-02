"""links.py — inline markdown-style hyperlinks for the cv-plumbing renderers.

Content can embed links as [label](url). add_runs() splits a text into
plain and link segments and appends real w:hyperlink runs to a paragraph.
Runs inherit the paragraph's style (no blue underline), so the CV keeps its
minimal look while the links are clickable.
"""

import re

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

LINK_RX = re.compile(r"\[([^\]]+)\]\(([^)\s]+)\)")


def segments(text: str):
    """Yield (plain_text | None, label, url) pieces of the text."""
    pos = 0
    for m in LINK_RX.finditer(text):
        if m.start() > pos:
            yield (text[pos:m.start()], None, None)
        yield (None, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        yield (text[pos:], None, None)


def clear_runs(paragraph):
    for r in list(paragraph._p.findall(qn("w:r"))):
        paragraph._p.remove(r)


def _append_hyperlink(paragraph, label: str, url: str, bold=None):
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    if bold:
        b = OxmlElement("w:b")
        rPr.append(b)
    if len(rPr):
        r.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = label
    r.append(t)
    hl.append(r)
    paragraph._p.append(hl)


def add_runs(paragraph, text: str, bold=None):
    """Append text to a paragraph, turning [label](url) into hyperlinks."""
    for plain, label, url in segments(text):
        if plain:
            r = paragraph.add_run(plain)
            if bold is not None:
                r.bold = bold
        else:
            _append_hyperlink(paragraph, label, url, bold=bold)
    return paragraph
