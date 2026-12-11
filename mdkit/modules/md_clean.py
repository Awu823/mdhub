"""md_clean: strip Google/Word export artifacts from corporate DS markdown.

Removes, by default (all can be disabled to keep the artifact):
  - backslash escapes left by Google Docs export: ``\\_`` ``\\-`` ``\\.``
    ``\\ `` ``\\*`` ``\\```  ->  the bare character
  - pandoc ``{#anchor}`` attributes on heading lines
  - page numbers in TOC entries (``<TAB>page`` for Google list/plain
    entries, trailing `` page`` for ``[N.](#_heading=h.x) Title page``)

Writes files in place (UTF-8, preserving the original line endings).
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from mdkit.common import Reporter, add_output_args, expand_inputs

try:
    from mdkit.modules.md_to_docx import _is_in_md_toc, _strip_heading_anchor, _unescape
    _DEPS_OK = True
except ImportError:  # pragma: no cover - checked lazily in run()
    _DEPS_OK = False

# Google export: page number after a literal tab inside the link text.
_TAB_PAGE = re.compile(r"\t\d+")
# ``[N.](#_heading=h.x) Title page``: trailing page number at end of line.
_TAIL_PAGE = re.compile(r"[ \t]+\d+[ \t]*$")


def clean_line(body: str, *, strip_escapes: bool, strip_anchor: bool, strip_pages: bool) -> str:
    """Clean a single line (no line ending)."""
    if strip_escapes:
        body = _unescape(body)
    if strip_anchor and body.lstrip().startswith("#"):
        body = _strip_heading_anchor(body)
    if strip_pages and _is_in_md_toc(body):
        body = _TAB_PAGE.sub("", body)
        body = _TAIL_PAGE.sub("", body).rstrip()
    return body


def clean_text(text: str, *, strip_escapes: bool, strip_anchor: bool, strip_pages: bool) -> str:
    """Clean the whole document, preserving per-line endings."""
    out = []
    for ln in text.splitlines(keepends=True):
        body = ln.rstrip("\n").rstrip("\r")
        eol = ln[len(body):]
        out.append(clean_line(body, strip_escapes=strip_escapes,
                              strip_anchor=strip_anchor, strip_pages=strip_pages) + eol)
    return "".join(out)


def _changed_lines(before: str, after: str) -> int:
    return sum(1 for a, b in zip(before.splitlines(), after.splitlines()) if a != b)


def add_subparser(sp):
    sp.add_argument("files", nargs="+",
                    help="要清理的 .md 文件或目录（目录会展开其中的 .md）")
    sp.add_argument("--keep-pages", action="store_true",
                    help="保留目录条目页码（默认去掉）")
    sp.add_argument("--keep-anchor", action="store_true",
                    help="保留标题 {#anchor} 属性（默认去掉）")
    sp.add_argument("--keep-escapes", action="store_true",
                    help="保留 \\ 转义（默认去掉）")
    sp.add_argument("--dry-run", action="store_true",
                    help="只报告将改动的行数，不写文件")
    add_output_args(sp)


def run(args) -> int:
    if not _DEPS_OK:
        print("错误：缺少依赖模块 mdkit.modules.md_to_docx。", file=sys.stderr)
        return 1

    root = Path(args._project_root)
    files: list[Path] = []
    for spec in args.files:
        files.extend(expand_inputs(root, spec, exts=(".md",)))

    strip_escapes = not args.keep_escapes
    strip_anchor = not args.keep_anchor
    strip_pages = not args.keep_pages

    rep = Reporter(args.quiet, args.json)
    for f in files:
        if not f.exists():
            rep.fail(f, "找不到文件")
            continue
        try:
            with open(f, "r", encoding="utf-8", newline="") as fh:
                before = fh.read()
        except OSError as exc:
            rep.fail(f, f"读取失败: {exc}")
            continue
        after = clean_text(before, strip_escapes=strip_escapes,
                           strip_anchor=strip_anchor, strip_pages=strip_pages)
        changed = _changed_lines(before, after)
        if not args.dry_run and after != before:
            try:
                with open(f, "w", encoding="utf-8", newline="") as fh:
                    fh.write(after)
            except OSError as exc:
                rep.fail(f, f"写入失败: {exc}")
                continue
        rep.ok(f, changed=changed, dry_run=args.dry_run,
               escapes=not strip_escapes, anchor=not strip_anchor, pages=not strip_pages)
    return rep.finish()
