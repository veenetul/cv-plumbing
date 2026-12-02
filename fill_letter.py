"""fill_letter.py — render a cover letter into master_letter.docx.

CLI:
    uv run fill_letter.py --content letter.md --company "Yritys Oy" \
        [-o out.docx] [--master master_letter.docx] [--no-lint]

Programmatic:
    from fill_letter import generate
    generate(master=..., content=..., output=..., company="Yritys Oy",
             lint=True) -> dict

content format:

    # Maija Meikäläinen                       -> LetterName (masthead)
    contact line(s) until a blank line    -> LetterContact (joined with ' · ')
    @recipient                            -> recipient address block
    Yritys Oy
    Mannerheimintie 1
    00100 Helsinki
    @date 28.01.2026                       -> letter date
    Hyvä rekrytoiva,                       -> salutation (plain line)
    body paragraphs (blank-line separated) -> LetterBody
    @closing                              -> closing block
    Ystävällisin terveisin,
    Maija Meikäläinen

Company name is required when lint=True: lint_letter checks the company is
mentioned at least twice and flags generic stock phrases.
"""

import argparse
import re
import sys
from pathlib import Path

from docx import Document

import cv_style
import links

S_NAME, S_CONTACT, S_BODY, S_CLOSING = ("Letter Name", "Letter Contact",
                                        "Letter Body", "Letter Closing")


def parse(text: str) -> dict:
    letter = {"name": "", "contact": [], "recipient": [], "date": "",
              "body": [], "closing": []}
    where = "contact"      # contact | recipient | date | body | closing
    buf = []

    def flush():
        nonlocal buf
        if where in ("body", "contact") and buf:
            letter["body" if where == "body" else "contact"].append(" ".join(buf))
        elif where == "recipient" and buf:
            letter["recipient"].extend(buf)
        elif where == "closing" and buf:
            letter["closing"].extend(buf)
        buf = []

    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            flush()
            continue
        if line.startswith("# "):
            letter["name"] = line[2:].strip()
        elif line == "@recipient":
            flush(); where = "recipient"
        elif line == "@date":
            flush(); where = "date"
        elif line == "@closing":
            flush(); where = "closing"
        elif line.startswith("@date "):
            flush(); letter["date"] = line[6:].strip(); where = "body"
        elif where == "date":
            letter["date"] = line; where = "body"
        elif where == "contact":
            buf.append(line)
        elif where == "body":
            buf.append(line)          # blank lines separate paragraphs via flush()
        else:
            buf.append(line)
    flush()

    # contact lines: paragraphs captured as joined paragraphs; re-split by ' · '
    if letter["contact"]:
        letter["contact"] = [" · ".join(letter["contact"])]
    return letter


def render(letter: dict, master: Path, output: Path):
    doc = Document(str(master))
    named = {}
    for p in doc.paragraphs:
        named.setdefault(p.style.name, []).append(p)
    if S_NAME not in named or S_CONTACT not in named:
        raise RuntimeError("master_letter.docx lacks Letter Name/Contact paragraphs")
    named[S_NAME][0].text = ""
    links.clear_runs(named[S_NAME][0])
    links.add_runs(named[S_NAME][0], letter["name"])
    named[S_CONTACT][0].text = ""
    links.clear_runs(named[S_CONTACT][0])
    links.add_runs(named[S_CONTACT][0], " · ".join(x for x in letter["contact"] if x))

    def para(style, text=""):
        p = doc.add_paragraph(style=style)
        if text:
            links.add_runs(p, text)
        return p

    for line in letter["recipient"]:
        para(S_BODY, line)
    if letter["date"]:
        para(S_BODY, letter["date"])
    for block in letter["body"]:
        para(S_BODY, block)
    for line in letter["closing"]:
        para(S_CLOSING, line)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))


class StyleError(Exception):
    pass


def generate(master, content, output=None, company="", lint=True,
             profile=None) -> dict:
    master, content = Path(master), Path(content)
    raw = content.read_text(encoding="utf-8")

    violations = []
    if lint:
        if not company:
            raise RuntimeError("company is required when lint=True "
                               "(the letter must be tailored, not generic)")
        violations = cv_style.lint_letter(raw, company=company, profile=profile)
        errors = [v for v in violations if v["severity"] == "error"]
        if errors:
            raise StyleError(cv_style.format_violations(errors))

    letter = parse(raw)
    if not letter["name"]:
        raise RuntimeError("content has no '# Name' masthead line")

    out = Path(output) if output else master.parent / "letter.docx"
    render(letter, master, out)
    return {"output": str(out), "company": company,
            "lint": cv_style.format_violations(violations)
            if violations else "clean"}


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--content", required=True)
    ap.add_argument("--master", default=str(Path(__file__).parent / "master_letter.docx"))
    ap.add_argument("-o", "--output")
    ap.add_argument("--company", default="")
    ap.add_argument("--no-lint", action="store_true")
    args = ap.parse_args()
    try:
        r = generate(master=args.master, content=args.content,
                     output=args.output, company=args.company,
                     lint=not args.no_lint)
    except (StyleError, RuntimeError) as e:
        sys.exit(str(e))
    print(f"rendered -> {r['output']}")
    print(r["lint"])


if __name__ == "__main__":
    main()
