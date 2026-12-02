"""cv-mcp — the cv-plumbing pipeline as MCP tools (FastMCP).

Tools:
  render_cv        render a .docx CV from content text or a content file
  render_letter    render a .docx cover letter (company-tailoring gate)
  update_section    replace one '## Section' in the canonical CV content file
  lint_style        check CV or letter content against the CV style profile
  get_cv            read the canonical CV content file

Run:
  uv run cv_mcp.py                        # stdio (editors/Vibe spawn it)
  CV_MCP_TRANSPORT=streamable-http uv run cv_mcp.py   # 127.0.0.1:8004/mcp

Env:
  CV_MASTER_CV    CV master template   (default ./master_cv.docx)
  CV_MASTER_LETTER letter master       (default ./master_letter.docx)
  CV_CONTENT     canonical CV content  (default <repo>/examples/cv_fi.md)
  CV_EXPORTS     default output dir    (default ./exports)
"""

import os
import tempfile
from pathlib import Path

from fastmcp import FastMCP

import cv_style
import fill_cv
import fill_letter

HERE = Path(__file__).resolve().parent
DEFAULT_MASTER_CV = os.environ.get("CV_MASTER_CV",
                                   str(Path.cwd() / "master_cv.docx"))
DEFAULT_MASTER_LETTER = os.environ.get("CV_MASTER_LETTER",
                                       str(Path.cwd() / "master_letter.docx"))
DEFAULT_CONTENT = os.environ.get("CV_CONTENT",
                                 str(HERE / "examples" / "cv_fi.md"))
DEFAULT_EXPORTS = os.environ.get("CV_EXPORTS", str(Path.cwd() / "exports"))

mcp = FastMCP("cv-plumbing")


def _gate(content: str, kind: str, company: str) -> str | None:
    violations = (cv_style.lint_letter(content, company=company)
                  if kind == "letter" else cv_style.lint_cv(content))
    errors = [v for v in violations if v["severity"] == "error"]
    if errors:
        return ("STYLE LINT FAILED — fix the content and call again; nothing "
                "was generated:\n" + cv_style.format_violations(errors))
    return None


def _content_text(content: str, content_path: str, default_path: str) -> tuple[str, Path]:
    if content_path:
        p = Path(content_path)
        return p.read_text(encoding="utf-8"), p
    if content:
        return content, None
    p = Path(default_path)
    return p.read_text(encoding="utf-8"), p


@mcp.tool()
def lint_style(content: str = "", content_path: str = "",
               kind: str = "cv", company: str = "") -> str:
    """Check CV or cover-letter content against the CV style profile.

    kind='cv': canonical date format, one language per line, no buzzwords in
    the about-me, em-dash ban, 5-minute-talk checklist, sidebar-height
    estimate. kind='letter': company mentioned >= 2x (company argument),
    generic stock phrases, em-dash ban. Returns violations or 'clean'.
    content or content_path is required (content_path falls back to the
    canonical CV content file for kind='cv')."""
    text, _ = _content_text(content, content_path, DEFAULT_CONTENT)
    violations = (cv_style.lint_letter(text, company=company)
                  if kind == "letter" else cv_style.lint_cv(text))
    return cv_style.format_violations(violations)


@mcp.tool()
def render_cv(content: str = "", content_path: str = "",
              output: str = "", master: str = "", lint: bool = True) -> str:
    """Render a 2-column-band CV .docx (masthead + sidebar|main body table).

    content or content_path is required; without either, the canonical CV
    content file is used (CV_CONTENT). Content format: '# Name' masthead,
    about-me lines, '@contact ...', '@main'/'@sidebar' with '## Section',
    '### Company' / '#### Role', date lines ('dd.mm.yyyy – dd.mm.yyyy'),
    '- ' bullets. lint=True (default) style-checks first and refuses on
    errors. Output defaults to CV_EXPORTS/cv.docx.
    """
    text, path = _content_text(content, content_path, DEFAULT_CONTENT)
    if lint:
        fail = _gate(text, "cv", "")
        if fail:
            return fail
    with tempfile.TemporaryDirectory() as td:
        if path is None:
            path = Path(td) / "content.md"
            path.write_text(text, encoding="utf-8")
        out = output or str(Path(DEFAULT_EXPORTS) / "cv.docx")
        r = fill_cv.generate(master=master or DEFAULT_MASTER_CV, content=path,
                             output=out, lint=False)
    return (f"rendered CV -> {r['output']}\n"
            f"main sections: {r['sections_main']}, "
            f"sidebar sections: {r['sections_sidebar']}\n{r['lint']}")


@mcp.tool()
def render_letter(content: str = "", content_path: str = "",
                  company: str = "", output: str = "", master: str = "",
                  lint: bool = True) -> str:
    """Render a cover letter .docx from the master_letter template.

    content or content_path required. Content format: '# Name', contact
    lines, '@recipient' address block, '@date', body paragraphs,
    '@closing'. company is REQUIRED for linting (default on): the letter
    must mention the company at least twice and contain no generic stock
    phrases. Reusable blocks live in cv-plumbing/cover_letters/blocks_*.md.
    """
    if lint and not company:
        return ("company is required when lint=True — a cover letter must be "
                "tailored; pass the target company name")
    text, path = _content_text(content, content_path, DEFAULT_CONTENT)
    if lint:
        fail = _gate(text, "letter", company)
        if fail:
            return fail
    with tempfile.TemporaryDirectory() as td:
        if path is None:
            path = Path(td) / "letter.md"
            path.write_text(text, encoding="utf-8")
        out = output or str(
            Path(DEFAULT_EXPORTS) / f"saatekirje_{company.split()[0].lower() or 'luonnos'}.docx")
        r = fill_letter.generate(master=master or DEFAULT_MASTER_LETTER,
                                 content=path, output=out,
                                 company=company, lint=False)
    return (f"rendered letter -> {r['output']}\n"
            f"company: {company or '(lint off)'}\n{r['lint']}")


@mcp.tool()
def update_section(section: str, new_items: str,
                   path: str = "", lint: bool = True) -> str:
    """Replace the items of one '## Section' in the canonical CV content file.

    new_items: the full replacement block (lines in the same content format,
    WITHOUT the '## ' heading). The section is matched case-insensitively in
    both @main and @sidebar. path defaults to CV_CONTENT. lint=True checks
    the updated file afterwards and reports violations (nothing is reverted).
    """
    p = Path(path) if path else Path(DEFAULT_CONTENT)
    lines = p.read_text(encoding="utf-8").splitlines()
    target = f"## {section}".lower()
    start = next((i for i, ln in enumerate(lines)
                  if ln.strip().lower() == target), None)
    if start is None:
        return f"section not found: {section!r}"
    end = len(lines)
    for j in range(start + 1, len(lines)):
        s = lines[j].strip()
        if s.startswith("## ") or s in ("@main", "@sidebar"):
            end = j
            break
    updated = lines[:start + 1] + new_items.splitlines() + lines[end:]
    p.write_text("\n".join(updated) + "\n", encoding="utf-8")
    msg = f"updated section {section!r} in {p}"
    if lint:
        text = p.read_text(encoding="utf-8")
        v = cv_style.lint_cv(text)
        msg += "\n" + cv_style.format_violations(v)
    return msg


@mcp.tool()
def get_cv(path: str = "") -> str:
    """Read the canonical CV content file (or any content file) as text,
    so an agent can review/edit sections before calling update_section."""
    return (Path(path) if path else Path(DEFAULT_CONTENT)).read_text(
        encoding="utf-8")


def main() -> None:
    transport = os.environ.get("CV_MCP_TRANSPORT", "stdio")
    if transport in ("streamable-http", "http"):
        mcp.settings.host = os.environ.get("FASTMCP_HOST", "127.0.0.1")
        mcp.settings.port = int(os.environ.get("FASTMCP_PORT", "8004"))
        mcp.run(transport="streamable-http")
    else:
        mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
