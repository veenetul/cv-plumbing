# cv-plumbing

CV and cover letter generation pipeline: two Word master templates, a
facts-only content format, a style linter, and a FastMCP server.

```text
"render my CV" / "render a cover letter for company X"  →  .docx
```

No template GUI fiddling: you edit one markdown-ish content file, the
pipeline validates it against a style profile and renders a .docx that
looks the same every time. Content and templates stay on your machine;
this repo ships the machinery only, with a fictional example person.

## Map

- `build_master.py` — (re)generates `master_cv.docx` + `master_letter.docx`
  (run once after cloning; the masters are build artifacts, not committed).
- `fill_cv.py` — the CV renderer; CLI:
  `uv run fill_cv.py --content cv.md -o out.docx`
- `fill_letter.py` — the cover-letter renderer; CLI:
  `uv run fill_letter.py --content letter.md --company "Yritys Oy"`
- `cv_style.py` + `style_profile.json` — the linter (see below)
- `cv_mcp.py` — FastMCP server: `render_cv`, `render_letter`,
  `update_section`, `lint_style`, `get_cv`. HTTP mode:
  `CV_MCP_TRANSPORT=streamable-http uv run cv_mcp.py` (127.0.0.1:8004/mcp).
- `examples/` — a fictional example person (`cv_fi.md`, `cv_en.md`,
  `letter_fi.md`, `letter_en.md`) that passes the linter; the tests run
  against it.
- `test_cv.py` — linter unit tests + end-to-end render checks + MCP client
  check. Run after any change: `uv run test_cv.py`

## Quickstart

```powershell
git clone https://github.com/veenetul/cv-plumbing.git
cd cv-plumbing
uv sync
uv run build_master.py      # creates master_cv.docx + master_letter.docx
uv run fill_cv.py --content examples\cv_fi.md -o exports\cv.docx
uv run test_cv.py           # full verification
```

## Content format (CV)

```text
# Name                       <- masthead name (CVName); [label](url) hyperlinks
about-me lines               <- CVSummary paragraphs
@contact a · b · c · d       <- CVContact (one line)
@main
## Section                   <- SectionHeading
### Company                  <- JobTitle line
#### Role                    <- JobTitle line; the date right-aligns into it
16.10.2023 – 29.08.2024      <- canonical date format (also mm.yyyy / yyyy)
- bullet                     <- CV Bullet (hanging indent, fixed spacing)
plain line                   <- CVText paragraph
@sidebar
## Section
Label: keywords              <- SidebarText, label bold
Name – level                 <- language lines, one language per line
```

Sections pair by index into the body table's rows (sidebar | main); the longer
side stacks leftovers in its last row. Layout: masthead paragraphs, then one
fixed-grid 2-column table (sidebar ≈5.6 cm | main ≈12.4 cm on A4). `JobTitle`
carries keep-with-next, so an entry never orphans its title or first bullet
at a page bottom.

Embed real hyperlinks anywhere in content with markdown syntax
`[label](url)` — e.g. the masthead name links to LinkedIn. Runs inherit the
paragraph style (no blue underline), so the minimal look is preserved.

## Content format (cover letter)

```text
# Name                       <- LetterName (masthead)
contact line(s)             <- LetterContact (joined with ' · ')
@recipient
Company Oy
Street address
Postal code city
@date 28.01.2026
body paragraphs             <- LetterBody
@closing
Ystävällisin terveisin,
Name
```

## Linter rules (`cv_style.py`)

- **One date format**: `dd.mm.yyyy`, `mm.yyyy` or `yyyy`; ranges joined
  with `' – '` (en dash). Anything else is an error.
- **One language per line** in Kielitaito: `Name: level` or `Name – level`.
- **No buzzwords in the about-me**: per-language lists in
  `style_profile.json` ("innokas", "passionate", …). State the fact
  instead of a self-assessment.
- **No em dashes** anywhere; en dashes are allowed (ranges, separators).
- **5-minute-talk warning**: lists your IT-Taidot groups and asks for a
  self-check that every keyword survives five minutes of interview talk.
- **Sidebar height warning**: rough estimate; if the sidebar column is
  taller than the main column, the layout will gap or spill to page 2.
- **Cover letters**: the company name must appear at least twice (openings
  that could go to any company get flagged), stock filler phrases are
  warned about.

The renderers run the linter first (`lint=True`) and refuse on errors.

## MCP server

Five tools over stdio (the default) or streamable HTTP:

- `render_cv` — render a .docx CV from content text or a file
- `render_letter` — render a .docx cover letter (company-tailoring gate)
- `update_section` — replace one `## Section` in the CV content file
- `lint_style` — check CV or letter content against the style profile
- `get_cv` — read the CV content file

Env vars: `CV_MASTER_CV`, `CV_MASTER_LETTER`, `CV_CONTENT`, `CV_EXPORTS`
(defaults: `./master_cv.docx`, `./master_letter.docx`,
`examples/cv_fi.md`, `./exports`).

Register in an editor, e.g. VS Code `.vscode/mcp.json`:
`{"servers": {"cv-plumbing": {"type": "stdio", "command": "uv",
"args": ["run", "cv_mcp.py", "--directory", "<repo>"]}}}`.

## Keeping your content private

The example person in `examples/` is fictional. Your real CV content and
letter blocks are yours: keep them outside the repo (or in a private repo)
and point `CV_CONTENT` at them. The pipeline never needs your data to run
its tests.

## License

MIT — see [LICENSE](LICENSE).
