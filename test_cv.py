"""test_cv.py — cv-plumbing verification: linter rules + end-to-end renders.

Run:  uv run test_cv.py

Masters are not committed: the test builds them into a temp dir with
build_master.py, exactly the way a fresh clone would.
"""

import tempfile
from pathlib import Path

import build_master
import cv_style
import fill_cv
import fill_letter

HERE = Path(__file__).parent
PROFILE = None                      # use style_profile.json next to this file

CV_CONTENT = HERE / "examples" / "cv_fi.md"
CV_CONTENT_EN = HERE / "examples" / "cv_en.md"
LETTER = HERE / "examples" / "letter_fi.md"
LETTER_EN = HERE / "examples" / "letter_en.md"

PASS, FAIL = 0, 0


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"  ok: {name}")
    else:
        FAIL += 1
        print(f"  FAIL: {name} {detail}")


def rules_of(violations, rule):
    return [v for v in violations if v["rule"] == rule]


def test_linter():
    print("cv_style.lint_cv / lint_letter")
    good = CV_CONTENT.read_text(encoding="utf-8")
    v = cv_style.lint_cv(good, profile=PROFILE)
    check("canonical content has no errors",
          not [x for x in v if x["severity"] == "error"], cv_style.format_violations(v))
    check("five-minute-talk reminder present",
          len(rules_of(v, "five-minute-talk")) == 1)

    v = cv_style.lint_cv(CV_CONTENT_EN.read_text(encoding="utf-8"),
                         profile=PROFILE)
    check("EN content has no errors",
          not [x for x in v if x["severity"] == "error"], cv_style.format_violations(v))
    check("EN five-minute-talk reminder present",
          len(rules_of(v, "five-minute-talk")) == 1)

    bad = good.replace("06.2022 – 08.2022", "06/2022 - 08/2022")
    v = cv_style.lint_cv(bad, profile=PROFILE)
    check("bad date format flagged", rules_of(v, "date-format"), str(v))

    bad = good.replace("suurin osa kokemuksestani",
                       "Olen innokas ja itseohjautuva. Suurin osa kokemuksestani")
    v = cv_style.lint_cv(bad, profile=PROFILE)
    check("about-me buzzwords flagged", len(rules_of(v, "about-buzzword")) >= 2)

    bad = good.replace("Suomi – äidinkieli", "Suomi ja ruotsi")
    v = cv_style.lint_cv(bad, profile=PROFILE)
    check("language line rule fires", rules_of(v, "language-line"))

    bad = good.replace("Tampere ·", "Tampere —")
    v = cv_style.lint_cv(bad, profile=PROFILE)
    check("em dash banned", rules_of(v, "no-em-dash"))

    letter = LETTER.read_text(encoding="utf-8")
    v = cv_style.lint_letter(letter, company="Revontuli Logistiikka",
                             profile=PROFILE)
    check("example letter clean",
          not [x for x in v if x["severity"] == "error"])
    letter_en = LETTER_EN.read_text(encoding="utf-8")
    v = cv_style.lint_letter(letter_en, company="Northbeam Analytics",
                             profile=PROFILE)
    check("EN example letter clean",
          not [x for x in v if x["severity"] == "error"],
          cv_style.format_violations(v))
    v = cv_style.lint_letter(letter, company="Muumi Oy", profile=PROFILE)
    check("missing company flagged",
          rules_of(v, "letter-company-count"))
    v = cv_style.lint_letter(letter.replace("Revontuli", "Muumi"),
                             company="Muumi Logistiikka", profile=PROFILE)
    check("inflected company mentions count",
          not [x for x in v if x["severity"] == "error"])


def test_end_to_end():
    print("fill_cv / fill_letter end-to-end")
    from docx import Document

    with tempfile.TemporaryDirectory() as td:
        master_cv = Path(td) / "master_cv.docx"
        master_letter = Path(td) / "master_letter.docx"
        build_master.build_cv_master().save(master_cv)
        build_master.build_letter_master().save(master_letter)

        out = Path(td) / "cv.docx"
        r = fill_cv.generate(master=master_cv, content=CV_CONTENT,
                             output=out, lint=True)
        d = Document(str(out))
        mast = {p.style.name: p.text for p in d.paragraphs if p.text.strip()}
        check("masthead name rendered",
              mast.get("CV Name") == "Maija Meikäläinen", str(mast))
        t = d.tables[0]
        parsed = fill_cv.parse(CV_CONTENT.read_text(encoding="utf-8"))
        expected_rows = max(len(parsed["main"]), len(parsed["sidebar"]))
        check("body table rows = max(section pairs)", len(t.rows) == expected_rows,
              f"{len(t.rows)} vs {expected_rows}")
        main0 = "\n".join(p.text for p in t.rows[0].cells[1].paragraphs)
        check("job date on role line",
              "Myyjä\t06.2022\u00A0–\u00A008.2022" in main0)
        side0 = t.rows[0].cells[0]
        langs = [p.text for p in side0.paragraphs if p.style.name == "Sidebar Text"]
        check("language lines rendered", langs == ["Suomi – äidinkieli",
                                                   "Englanti – erinomainen",
                                                   "Ruotsi – tyydyttävä"], str(langs))
        check("bold sidebar label run",
              side0.paragraphs[2].runs[0].bold is True)
        # hyperlinks: masthead name -> LinkedIn, sidebar Linkit -> GitHub
        from docx.oxml.ns import qn
        name_p = next(p for p in d.paragraphs if p.style.name == "CV Name")
        hl = name_p._p.findall(qn("w:hyperlink"))
        rid = hl[0].get(qn("r:id")) if hl else None
        target = str(d.part.rels[rid].target_ref) if rid in d.part.rels else ""
        check("masthead name hyperlinked to LinkedIn",
              len(hl) == 1 and "maija-meikalainen" in target,
              f"hl={len(hl)} target={target!r}")
        links_cell = "\n".join(
            p.text for row in t.rows for p in row.cells[0].paragraphs)
        check("sidebar Linkit present",
              "mmeikalainen" in links_cell and "Maija Meikäläinen" in links_cell)
        check("space after colon in sidebar labels",
              "Web: HTML" in links_cell and "LinkedIn: Maija Meikäläinen" in links_cell)
        ship = "\n".join(p.text for p in t.rows[0].cells[1].paragraphs)
        check("3 roles under one company",
              ship.count("Aurora Retail Oy") == 1 and "Tuntilainen" in ship)

        # lint gate refusal: em dash
        bad = CV_CONTENT.read_text(encoding="utf-8").replace(
            "Suomi – äidinkieli", "Suomi — äidinkieli")
        bad_path = Path(td) / "bad.md"
        bad_path.write_text(bad, encoding="utf-8")
        refused = False
        try:
            fill_cv.generate(master=master_cv, content=bad_path, lint=True)
        except fill_cv.StyleError:
            refused = True
        check("lint gate refuses em dash", refused)

        out2 = Path(td) / "letter.docx"
        r2 = fill_letter.generate(master=master_letter, content=LETTER,
                                  output=out2, company="Revontuli Logistiikka",
                                  lint=True)
        d2 = Document(str(out2))
        body = [p.text for p in d2.paragraphs if p.text.strip()]
        check("letter recipient block first",
              body[2] == "Revontuli Logistiikka Oy", str(body[:5]))
        check("letter closing styled",
              any(p.style.name == "Letter Closing" for p in d2.paragraphs))


def test_update_section():
    print("update_section (via cv_mcp, in-process)")
    import cv_mcp
    with tempfile.TemporaryDirectory() as td:
        p = Path(td) / "cv.md"
        p.write_text(CV_CONTENT.read_text(encoding="utf-8"), encoding="utf-8")
        res = cv_mcp.update_section("Kielitaito", "Suomi – äidinkieli\nEnglanti – erinomainen",
                                    path=str(p))
        txt = p.read_text(encoding="utf-8")
        check("section replaced", "Ruotsi" not in txt and "Englanti – erinomainen" in txt)
        check("other sections intact", "## IT-Taidot" in txt and "Aurora Retail Oy" in txt)
        res = cv_mcp.update_section("Eiossaa", "x", path=str(p))
        check("unknown section reported", "not found" in res)


def test_mcp_server():
    print("cv_mcp tools (in-memory FastMCP client)")
    from fastmcp import Client
    import cv_mcp
    with tempfile.TemporaryDirectory() as td:
        async def run():
            async with Client(cv_mcp.mcp) as c:
                tools = await c.list_tools()
                names = {t.name for t in tools}
                check("5 tools registered",
                      names == {"render_cv", "render_letter", "update_section",
                                "lint_style", "get_cv"}, str(names))
                res = await c.call_tool("lint_style",
                                        {"content_path": str(CV_CONTENT),
                                         "kind": "cv"})
                check("lint_style callable", "clean" in str(res) or "violation" in str(res))
        import asyncio
        asyncio.run(run())


def main():
    test_linter()
    test_end_to_end()
    test_update_section()
    test_mcp_server()
    print(f"\n{PASS} passed, {FAIL} failed")
    raise SystemExit(1 if FAIL else 0)


if __name__ == "__main__":
    main()
