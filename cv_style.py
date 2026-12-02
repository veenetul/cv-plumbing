"""cv_style.py — CV/cover-letter content linter for the cv-plumbing pipeline.

Written fresh for this pipeline; the rules come from the CV handoff spec:

  single date format   one canonical format: tokens dd.mm.yyyy | mm.yyyy |
                       yyyy, ranges joined with ' – ' (error otherwise,
                       e.g. '10/2023' or '2023-08-29')
  one language/line    Kielitaito items must be 'Name: level' or
                       'Name – level' (error otherwise)
  no levels column     implicit: the content format has no columns; the
                       language rule above enforces the inlined form
  no buzzwords         about-me (masthead) must not contain profile
                       buzzwords (error, per-language lists)
  5-minute-talk        warning: lists the IT-Taidot groups and asks for a
                       self-check that every keyword survives 5 minutes
                       of interview talk
  sidebar height       warning: rough height estimate; if the sidebar column
                       is estimated taller than the main column, the layout
                       will leave a gap or push content to page 2
  em dash              banned (error). En dash is ALLOWED here (dates and
                       'Suomi – äidinkieli' separators are typography,
                       not prose); word-plumbing's stricter prose rule
                       does not apply to a facts-only CV.

lint_letter(company, text) — cover letter gate:
  company count        company name must appear >= 2 times (error)
  generic phrases      stock letter filler flagged (warning)
  em dash              banned (error)

Rules live in style_profile.json (editable) merged over DEFAULT_PROFILE.
"""

import json
import math
import re
from pathlib import Path

EM_DASH = "\u2014"
EN_DASH = "\u2013"

DATE_TOKEN = r"(?:\d{1,2}\.\d{1,2}\.\d{4}|\d{1,2}\.\d{4}|\d{4})"
DATE_RX = re.compile(rf"^{DATE_TOKEN}(?:\s*{EN_DASH}\s*{DATE_TOKEN})?$")
# things that LOOK like dates but are not in the canonical format
DATEY_RX = re.compile(r"\b\d{1,2}[./-]\d{1,2}([./-]\d{2,4})?\b"
                      r"|\b\d{4}-\d{2}-\d{2}\b"
                      r"|\b\d{1,2}/\d{4}\b")

DEFAULT_PROFILE = {
    "buzzwords": {
        "en": ["passionate", "dynamic", "results-driven", "hard-working",
               "team player", "self-starter", "detail-oriented",
               "think outside the box", "go-getter", "seasoned"],
        "fi": ["innokas", "tiimipelaaja", "itseohjautuva", "ahkera",
               "joustava", "monipuolinen osaaja", "tuloshakuinen",
               "pitkälle kehittynyt", "oma-aloitteinen"],
    },
    "letter_generic_phrases": {
        "en": ["i am writing to express", "thank you for considering",
               "i believe i would be a great fit"],
        "fi": ["kirjoitan hakeakseni", "minulla on vahva", "uskon, että",
               "toivoisin mahdollisuutta", "kiitos jo etukäteen",
               "olisi kunnia"],
    },
    "letter_company_min_mentions": 2,
    # rough layout estimate (cm) for the sidebar-height warning
    "main_chars_per_line": 62,
    "sidebar_chars_per_line": 30,
    "line_cm": 0.44,
    "heading_cm": 0.85,
}


def load_profile(path=None) -> dict:
    profile = json.loads(json.dumps(DEFAULT_PROFILE))
    p = Path(path) if path else Path(__file__).parent / "style_profile.json"
    if p.exists():
        profile.update(json.loads(p.read_text(encoding="utf-8")))
    return profile


def _add(violations, rule, severity, line, message):
    violations.append({"rule": rule, "severity": severity,
                       "line": line, "message": message})


def _iter_lines(text):
    for i, line in enumerate(text.splitlines(), 1):
        s = line.strip()
        if s and not s.startswith("<!--"):
            yield i, s


def _split_columns(text):
    """Return (masthead_lines, main_lines, sidebar_lines, where_map)."""
    where = "masthead"
    mast, main, side = [], [], []
    where_map = {}
    for i, line in _iter_lines(text):
        if line == "@main" or line == "@sidebar":
            where = line[1:]
            continue
        where_map[i] = where
        {"masthead": mast, "main": main, "sidebar": side}[where].append((i, line))
    return mast, main, side, where_map


def lint_cv(text: str, profile=None) -> list[dict]:
    profile = profile or load_profile()
    v = []
    mast, main, side, where_map = _split_columns(text)

    # --- universal: em dash banned ---
    for i, line in _iter_lines(text):
        if EM_DASH in line:
            _add(v, "no-em-dash", "error", i,
                 "em dash (—) banned; use ':' or an en dash in ranges")

    # --- canonical date format ---
    for i, line in _iter_lines(text):
        for m in DATEY_RX.finditer(line):
            token = m.group(0)
            # canonical tokens (dd.mm.yyyy / mm.yyyy / bare year) are allowed
            if re.fullmatch(r"\d{1,2}\.\d{1,2}\.\d{4}|\d{1,2}\.\d{4}|\d{4}", token):
                continue
            _add(v, "date-format", "error", i,
                 f"date {token!r} is not in the canonical format "
                 f"(dd.mm.yyyy – dd.mm.yyyy, mm.yyyy or yyyy)")

    # --- buzzwords in the about-me (masthead prose) ---
    summary = " ".join(line for _, line in mast if not line.startswith("#")
                      and not line.startswith("@"))
    for lang, words in profile["buzzwords"].items():
        for w in words:
            if re.search(r"\b" + re.escape(w) + r"\b", summary.lower()):
                _add(v, "about-buzzword", "error", 0,
                     f"buzzword in about-me ({lang}): {w!r} — state the fact "
                     f"instead (what you did/used), not a self-assessment")

    # --- one language per line in Kielitaito ---
    kieli = False
    for i, line in side:
        if line.startswith("## "):
            kieli = line[3:].strip().lower().startswith("kiel")
            continue
        if kieli and not line.startswith(("#", "@")):
            if not re.match(r"^[^:–]+(:|\s" + EN_DASH + r"\s)\s*[^:–]+$", line):
                _add(v, "language-line", "error", i,
                     f"language line must be 'Name: level' or 'Name – level', "
                     f"one language per line: {line!r}")

    # --- 5-minute-talk checklist (informational warning) ---
    for i, line in side:
        if line.lower() in ("## it-taidot", "## it skills"):
            groups = []
            for j, ln in side:
                if j <= i:
                    continue
                if ln.startswith("## "):
                    break
                if ":" in ln:
                    groups.append(ln.split(":")[0].strip())
            _add(v, "five-minute-talk", "warning", i,
                 "self-check before sending: every IT-Taidot keyword must "
                 "pass the 5-minute-talk test (groups: " + "; ".join(groups) + ")")
            break

    # --- sidebar height estimate vs main column ---
    _height_check(v, main, side, profile)
    return v


def _est_cm(lines, chars_per_line, line_cm, heading_cm, profile):
    cm, in_section = 0.0, False
    for _, line in lines:
        if line.startswith("## "):
            cm += heading_cm
            in_section = True
        elif line.startswith("###"):
            cm += heading_cm * 0.6
        else:
            cm += max(1, math.ceil(len(line) / chars_per_line)) * line_cm
    return cm


def _height_check(v, main, side, profile):
    main_cm = _est_cm(main, profile["main_chars_per_line"],
                      profile["line_cm"], profile["heading_cm"], profile)
    side_cm = _est_cm(side, profile["sidebar_chars_per_line"],
                      profile["line_cm"], profile["heading_cm"], profile)
    if side_cm > main_cm:
        _add(v, "sidebar-height", "warning", 0,
             f"estimated sidebar height ~{side_cm:.0f} cm exceeds main column "
             f"~{main_cm:.0f} cm — the body table will leave a visible gap "
             f"or spill to a second page; move a sidebar section to main")


def lint_letter(text: str, company: str = "", profile=None) -> list[dict]:
    profile = profile or load_profile()
    v = []
    for i, line in _iter_lines(text):
        if EM_DASH in line:
            _add(v, "no-em-dash", "error", i,
                 "em dash (—) banned; use a comma, colon or full stop")
    low = text.lower()
    for lang, phrases in profile["letter_generic_phrases"].items():
        for p in phrases:
            if re.search(r"\b" + re.escape(p) + r"\b", low):
                _add(v, "letter-generic-phrase", "warning", 0,
                     f"generic letter phrase ({lang}): {p!r} — say something "
                     f"only you could say about this company")
    if company:
        # Finnish inflects AND gradates company names ("Logistiikka" ->
        # "Logistiikan"), so count a ~70% stem of the name plus any suffix
        stem = company.lower().strip()
        for suffix in (" oy", " oyj", " ab", " ry", " as"):
            if stem.endswith(suffix):
                stem = stem[: -len(suffix)]
                break
        if len(stem) > 8:
            stem = stem[: int(len(stem) * 0.7)]
        n = len(re.findall(re.escape(stem) + r"\w*", low))
        need = profile["letter_company_min_mentions"]
        if n < need:
            _add(v, "letter-company-count", "error", 0,
                 f"company {company!r} appears {n}x, needs >= {need} "
                 f"(mention it in the opening and tie a skill to it later)")
    return v


def format_violations(violations) -> str:
    if not violations:
        return "clean: no style violations"
    out = [f"{len(violations)} style violation(s):"]
    for x in violations:
        out.append(f"  [{x['severity']}] {x['rule']} (line {x['line']}): {x['message']}")
    return "\n".join(out)
