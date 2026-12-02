"""fill_cv.py — render the CV content format into master_cv.docx.

CLI:
    uv run fill_cv.py --content <cv.md> [-o out.docx] [--master master_cv.docx]
                      [--no-lint]

Programmatic (cv_mcp.py calls this):
    from fill_cv import generate
    generate(master=..., content=..., output=..., lint=True) -> dict

content format (line-based; blank lines ignored):

    # Maija Meikäläinen              -> CVName (masthead, first one only)
    about-me paragraph lines     -> CVSummary paragraphs (blank-line separated)
    @contact one line            -> CVContact (extra @contact lines join with ' · ')
    @main                        -> start main (right, wide) column sections
    @sidebar                     -> start sidebar (left, narrow) sections

    ## Section                   -> SectionHeading (in either column)
    ### Company                  -> JobTitle line (bold, keep-with-next)
    #### Role                    -> JobTitle line with the date right-aligned
    16.10.2023 – 29.08.2024       -> date of the last ###/#### (canonical format;
                                    tokens dd.mm.yyyy | mm.yyyy | yyyy, ranges
                                    joined with ' – ')
    - item                       -> Bullet (hanging indent, fixed spacing)
    plain line in main           -> CVText paragraph under the last ###/####
    plain line in sidebar        -> SidebarText; 'Label: x' / 'Label – x' get a
                                    bold label run

A '### Company' without any '#### Role' renders as one bold entry line.
Sections pair by index into rows of the 2-column body table: row i holds
sidebar section i | main section i; the longer side stacks leftovers in its
last row. Page-break rule: JobTitle carries keep-with-next, so an entry never
leaves its title (or the first bullet) orphaned at a page bottom.
"""

import argparse
import copy
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

import cv_style
import links

DATE_TOKEN = r"(?:\d{1,2}\.\d{1,2}\.\d{4}|\d{1,2}\.\d{4}|\d{4})"
DATE_RX = re.compile(rf"^{DATE_TOKEN}(?:\s*[–-]\s*{DATE_TOKEN})?$")

# style NAMES (python-docx resolves by name; the style_id is the wire contract)
S_NAME, S_SUMMARY, S_CONTACT = "CV Name", "CV Summary", "CV Contact"
S_SECTION, S_JOBTITLE = "Section Heading", "Job Title"
S_BULLET, S_TEXT, S_SIDEBAR = "CV Bullet", "CV Text", "Sidebar Text"
C_JOBDATE = "Job Date"          # character style on the date run


class Role:
    def __init__(self, title):
        self.title, self.date, self.bullets, self.texts = title, None, [], []


class Entry:
    def __init__(self, head):
        self.head = head          # company line, or None for single-line entries
        self.roles = []


class Section:
    def __init__(self, title):
        self.title = title
        self.entries = []         # main
        self.items = []           # sidebar: (label or None, text)


def parse(text: str) -> dict:
    cv = {"name": "", "summary": [], "contact": [],
          "main": [], "sidebar": []}
    where = "masthead"            # masthead | main | sidebar
    section = None
    entry, role = None, None
    para_buf, para_open = [], None

    def flush_para():
        nonlocal para_buf, para_open
        if para_buf:
            if para_open == "summary":
                cv["summary"].append(" ".join(para_buf))
            para_buf = []

    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            flush_para()
            continue
        if line.startswith("# "):
            flush_para()
            cv["name"] = line[2:].strip()
        elif line.startswith("@contact "):
            flush_para()
            cv["contact"].append(line[len("@contact "):].strip())
        elif line == "@main" or line == "@sidebar":
            flush_para()
            where = line[1:]
            section, entry, role = None, None, None
        elif line.startswith("## "):
            flush_para()
            section = Section(line[3:].strip())
            cv[where].append(section)
            entry, role = None, None
        elif line.startswith("### "):
            flush_para()
            entry = Entry(line[4:].strip())
            role = Role(None)          # date/bullets may attach to the company line
            entry.roles.append(role)
            if section is not None:
                section.entries.append(entry)
        elif line.startswith("#### "):
            flush_para()
            role = Role(line[5:].strip())
            if entry is not None:
                if entry.roles and entry.roles[0].title is None and not entry.roles[0].bullets:
                    entry.roles[0] = role      # '### Company' + first real role
                else:
                    entry.roles.append(role)
        elif line.startswith("- "):
            flush_para()
            if role is None and section is not None:
                # bullets directly under a '## Section' (no ### entry line)
                entry = Entry(None)
                role = Role(None)
                entry.roles.append(role)
                section.entries.append(entry)
            if role is not None:
                role.bullets.append(line[2:].strip())
        elif DATE_RX.match(line) and where == "main" and role is not None and role.date is None:
            role.date = line
        elif where == "sidebar" and section is not None:
            m = re.match(r"^([^:–]+?)(:|\s–\s)\s*(.*)$", line)
            if m:
                section.items.append((m.group(1).strip(), m.group(2), m.group(3).strip()))
            else:
                section.items.append((None, "", line))
        elif where == "masthead":
            para_buf.append(line)
            para_open = "summary"
        elif where == "main":
            if role is None and section is not None:      # text before any entry
                role = Role(None)
                entry = Entry(None)
                entry.roles.append(role)
                section.entries.append(entry)
            role.texts.append(line)
        else:
            print(f"warning: stray line outside sections: {line!r}", file=sys.stderr)
    flush_para()
    return cv


# ---------- rendering helpers ----------

def _para(container, style, text=None):
    p = container.add_paragraph(style=style)
    if text:
        p.add_run(text)
    return p


def _clone_after(p):
    """New empty paragraph with the same style, right after p."""
    new = copy.deepcopy(p._p)
    for r in new.findall(qn("w:r")):
        new.remove(r)
    p._p.addnext(new)
    return p._parent.paragraphs[[pp._p for pp in p._parent.paragraphs].index(new)]


def _set_masthead(doc, cv):
    by_style = {}
    for p in doc.paragraphs:
        by_style.setdefault(p.style.name, []).append(p)

    def fill(style, lines, joiner=None):
        paras = by_style.get(style) or []
        if not paras:
            raise RuntimeError(f"master_cv.docx has no '{style}' paragraph")
        target = paras[0]
        links.clear_runs(target)
        if joiner:                       # single paragraph, join lines
            links.add_runs(target, joiner.join(lines))
            return target
        first, *rest = (lines if lines else [""])
        links.add_runs(target, first)
        last = target
        for line in rest:                # extra paragraphs of the same style
            last = _clone_after(last)
            links.clear_runs(last)
            links.add_runs(last, line)
        return target

    fill(S_NAME, [cv["name"]])
    fill(S_SUMMARY, cv["summary"])
    fill(S_CONTACT, cv["contact"], joiner=" · ")
    return by_style


def _clear_table(t):
    for tr in list(t._tbl.findall(qn("w:tr"))):
        t._tbl.remove(tr)


def _pin_widths(t, widths_tw):
    for row in t.rows:
        for cell, w in zip(row.cells, widths_tw):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                from docx.oxml import OxmlElement
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(w))
            tcW.set(qn("w:type"), "dxa")


def _render_main_section(cell, sec):
    _para(cell, S_SECTION, sec.title)
    for entry in sec.entries:
        if entry.head and any(r.title for r in entry.roles):
            _para(cell, S_JOBTITLE, entry.head)     # company line above its roles
        for r in entry.roles:
            if r.title is None and entry.head is None:
                # free text/bullets directly under a '## Section'
                for tx in r.texts:
                    _para(cell, S_TEXT, tx)
                for b in r.bullets:
                    _para(cell, S_BULLET, "•\u00A0" + b)
                continue
            p = _para(cell, S_JOBTITLE, r.title or entry.head or "")
            if r.date:
                # nbsp inside the range so the date can never split mid-range
                nb_date = r.date.replace(" ", "\u00A0")
                p.add_run("\t" + nb_date).style = C_JOBDATE
            for b in r.bullets:
                _para(cell, S_BULLET, "•\u00A0" + b)
            for tx in r.texts:
                _para(cell, S_TEXT, tx)


def _render_sidebar_section(cell, sec):
    _para(cell, S_SECTION, sec.title)
    for label, sep, text in sec.items:
        p = _para(cell, S_SIDEBAR)
        if label:
            r = p.add_run(label + (": " if sep.startswith(":") else " – "))
            r.bold = True
            links.add_runs(p, text)
        else:
            links.add_runs(p, text)


def render(cv: dict, master: Path, output: Path):
    doc = Document(str(master))
    _set_masthead(doc, cv)
    if not doc.tables:
        raise RuntimeError("master_cv.docx has no body table")
    t = doc.tables[0]
    widths = [int(gc.get(qn("w:w"))) for gc in
              t._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))]
    if len(widths) != 2:
        raise RuntimeError(f"body table must be 2 columns, got {len(widths)}")
    _clear_table(t)

    main_secs, side_secs = cv["main"], cv["sidebar"]
    nrows = max(len(main_secs), len(side_secs), 1)
    for i in range(nrows):
        row = t.add_row()
        sc, mc = row.cells
        if i < len(side_secs):
            _render_sidebar_section(sc, side_secs[i])
        else:
            sc.paragraphs[0].text = ""
        if i < len(main_secs):
            _render_main_section(mc, main_secs[i])
        else:
            mc.paragraphs[0].text = ""
        for cell in (sc, mc):        # drop the empty paragraph add_row starts
            if len(cell.paragraphs) > 1 and not cell.paragraphs[0].text:
                p = cell.paragraphs[0]._p
                p.getparent().remove(p)
    _pin_widths(t, widths)
    doc.save(str(output))


def generate(master, content, output=None, lint=True, profile=None) -> dict:
    master, content = Path(master), Path(content)
    raw = content.read_text(encoding="utf-8")

    violations = []
    if lint:
        violations = cv_style.lint_cv(raw, profile=profile)
        errors = [v for v in violations if v["severity"] == "error"]
        if errors:
            raise StyleError(cv_style.format_violations(errors))

    cv = parse(raw)
    if not cv["name"]:
        raise RuntimeError("content has no '# Name' masthead line")
    if not cv["main"]:
        raise RuntimeError("content has no '@main' sections")
    if not cv["sidebar"]:
        raise RuntimeError("content has no '@sidebar' sections")

    out = Path(output) if output else master.parent / "cv.docx"
    out.parent.mkdir(parents=True, exist_ok=True)
    render(cv, master, out)
    return {
        "output": str(out),
        "sections_main": len(cv["main"]),
        "sections_sidebar": len(cv["sidebar"]),
        "lint": cv_style.format_violations(violations)
        if violations else "clean",
    }


class StyleError(Exception):
    pass


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--content", required=True)
    ap.add_argument("--master", default=str(Path(__file__).parent / "master_cv.docx"))
    ap.add_argument("-o", "--output")
    ap.add_argument("--no-lint", action="store_true")
    args = ap.parse_args()
    try:
        r = generate(master=args.master, content=args.content,
                     output=args.output, lint=not args.no_lint)
    except (StyleError, RuntimeError) as e:
        sys.exit(str(e))
    print(f"rendered -> {r['output']}")
    print(f"main sections: {r['sections_main']}, sidebar sections: {r['sections_sidebar']}")
    print(r["lint"])


if __name__ == "__main__":
    main()
