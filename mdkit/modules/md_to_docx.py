"""md_to_docx: Markdown -> corporate Word .docx.

Source: md2doc/src/md2docx.py (post-processing logic preserved 1:1).
Changes vs. the original:
  * Paths are injected (workdir, template, output) instead of a hardcoded ROOT.
  * Config comes from config/mkit.json + CLI flags (CLI wins).
Everything else (cover filling, body injection, table/heading/list/body
post-processing, style + numbering injection) is unchanged.
"""
from __future__ import annotations

import copy
import io
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from mdkit import common
from mdkit.docx_utils import pstyle_val, set_cell_text, wq

try:
    import docx
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from lxml import etree
    _DEPS_OK = True
except ImportError:  # pragma: no cover - checked lazily in run()
    _DEPS_OK = False

USABLE_WIDTH = 9639
HEADING_NUM_ID = 5

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr',
             'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
             'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct',
             'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents',
             'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
             'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr']
TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd',
              'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark',
              'headers', 'cellIns', 'cellDel', 'cellMerge', 'tcPrChange']
TBLPR_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize',
               'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd',
               'tblBorders', 'shd', 'tblLayout', 'tblCellMar', 'tblLook',
               'tblCaption', 'tblDescription']

EXTRA_STYLES = (
    '<w:style w:type="paragraph" w:styleId="BlockText">'
    '<w:name w:val="Block Text"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:qFormat/>'
    '<w:pPr><w:spacing w:before="100" w:after="100"/>'
    '<w:ind w:firstLine="0" w:left="480" w:right="480"/></w:pPr></w:style>'
    '<w:style w:type="character" w:customStyle="1" w:styleId="VerbatimChar">'
    '<w:name w:val="Verbatim Char"/>'
    '<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>'
    '<w:sz w:val="22"/></w:rPr></w:style>'
)


def add_subparser(sp):
    sp.add_argument("md", nargs="?", help="输入 .md 文件")
    basic = sp.add_argument_group("基础")
    basic.add_argument("-t", "--template", help="企业模板 .docx")
    basic.add_argument("-o", "--output", help="输出 .docx 路径")
    basic.add_argument("--config", help="JSON 配置文件（可覆盖 mkit.json）")
    basic.add_argument("--keep-temp", action="store_true", help="保留中间产物")
    basic.add_argument("--workdir", help="中间产物目录（默认 output/_tmp）")
    cover = sp.add_argument_group("封面/正文定制（多数有自动检测，可选）")
    cover.add_argument("--body-start", type=int, help="正文起始行号（0 基）")
    cover.add_argument("--doc-name", help="封面 Document Name")
    cover.add_argument("--doc-assoc", help="封面 Associated Documents")
    cover.add_argument("--doc-type", help="封面 Document Type 值")
    cover.add_argument("--doc-loc", help="封面 Document Location 值")
    cover.add_argument("--history", help="封面 History 值")
    cover.add_argument("--cover-name", help="Document Name 单元格 T,R,C")
    cover.add_argument("--cover-assoc", help="Associated Docs 单元格 T,R,C")
    cover.add_argument("--cover-type", help="Document Type 单元格 T,R,C")
    cover.add_argument("--cover-loc", help="Document Location 单元格 T,R,C")
    cover.add_argument("--cover-hist", help="History 单元格 T,R,C")
    render = sp.add_argument_group("图表与代码渲染")
    render.add_argument("--mermaid", choices=("auto", "on", "off"), default="auto",
                        help="Mermaid 图：auto(有 node 时自动渲染为 SVG 嵌入) / on(强制) / off(保留代码块)")
    render.add_argument("--syntax-highlighting", default="default",
                        help="代码块语法高亮（pandoc --syntax-highlighting：default/none/idiomatic 或样式名，如 pygments/tango/espresso/zenburn/kate/monochrome/breezedark/haddock）")
    render.add_argument("--toc", choices=("auto", "google", "word", "none"), default="auto",
                       help="目录场景：auto(默认，MD 带目录块→用其静态页码/否则→PAGEREF 域) / "
                            "google(Google Docs 友好：MD 目录块→静态页码，普通 MD→无页码纯超链接，无 PAGEREF 域) / "
                            "word(Word 友好：PAGEREF 域+updateFields，Word 自算页码；普通 MD 亦适用) / "
                            "none(移除模板缓存目录，不生成条目)")
    render.add_argument("--write-pages", choices=("off", "on"), default="off",
                       help="页码回写 MD：off(默认，不修改源 .md) / "
                            "on(估算每个标题页码并回写 MD 的目录块——更新已有或新建 "
                            "**Table of Contents Page** 块，条目为 Google 导出格式 "
                            "[**N. Title<TAB>page**](#anchor)，可被 parse_md_toc_pages 回读；"
                            "下次再跑 docx(默认 auto)时页码为静态文本，Word/Google 均可显示)。"
                            "估算基于页面尺寸/行高，无外部布局引擎，可能与 Word 实际分页有出入。"
                            "注意：on 会修改源 .md 文件。")
    common.add_output_args(sp)


def _cell(triple):
    if triple is None:
        return None
    if isinstance(triple, (list, tuple)):
        return tuple(int(x) for x in triple)
    return tuple(int(x) for x in str(triple).split(","))


def _unescape(s):
    return s.replace("\\_", "_").replace("\\-", "-").replace("\\.", ".") \
            .replace("\\ ", " ").replace("\\*", "*").replace("\\`", "`")


def _is_in_md_toc(ln):
    """True for a markdown TOC entry line.

    Styles handled (all ``[text](#anchor)`` links whose text starts with a
    number, with 0-2 leading ``*`` for bold, optional ``- ``/``* `` list
    marker for unordered-list TOCs):
      - ``- [**N. Title<TAB>page**](#anchor)``  Google Docs export (list)
      - ``[**N. Title<TAB>page**](#anchor)``    Google Docs export (plain)
      - ``[**N. Title page**](#_heading=h.x)``  pandoc
      - ``[N.](#_heading=N) Title``            number+anchor link, title after
    """
    s = ln.strip()
    return bool(re.match(r'^(?:[-*]\s+)?\[\*{0,2}\s*\d', s))


def _strip_heading_anchor(s):
    """Remove pandoc attribute spans like ``{#anchor}`` from heading text."""
    return re.sub(r'\s*\{#[^}]*\}\s*', ' ', s).strip()


def parse_md_toc_pages(lines):
    """Extract ``{title_key: (display, page)}`` from a markdown TOC block.

    TOC entries are ``- [**N. Title<TAB>page**](#anchor)`` unordered-list
    items (optional leading ``- ``/``* `` marker, nested by indentation) — the
    Google Docs export style. The title and the real page number (computed by
    Google Docs) are separated by a literal tab. The title is unescaped; the
    lookup key is the title with its auto-number prefix and any ``{#anchor}``
    residue stripped (so it matches the docx heading ``p.text``, which carries
    no number but may keep a ``{#...}`` span). Returns an empty dict when the
    MD has no such TOC block.
    """
    pages = {}
    for ln in lines:
        m = re.match(r'^\s*(?:[-*]\s+)?\[([^\]]+)\]\(#[^)]+\)\s*$', ln)
        if not m:
            continue
        inner = m.group(1).strip().strip('*').strip()
        parts = inner.split('\t')
        if len(parts) != 2:
            continue
        display = _unescape(parts[0].strip()).strip()
        page = parts[1].strip()
        if not display or not page.isdigit():
            continue
        key = _strip_heading_anchor(
            re.sub(r'^\d+(?:\.\d+)*\.?\s+', '', display))
        if key:
            pages[key] = (display, page)
    return pages


def estimate_page_numbers(doc):
    """Estimate the page number of each heading in ``doc`` by accumulating
    paragraph/table heights against the page content area.

    No external layout engine is available (no Word / LibreOffice), so this is
    a heuristic: each paragraph counts ``ceil(len(text)/CHARS_PER_LINE)``
    lines at ``LINE`` twips each plus its before/after spacing; tables count
    their rows. Page numbers are document-level (the cover counts as page 1),
    matching Google Docs' export.

    Returns ``{title_key: page}`` where ``title_key`` is the heading text with
    its auto-number prefix and any ``{#anchor}`` residue stripped (same key
    used by ``parse_md_toc_pages``).
    """
    LINE = 240          # 12pt single line in twips
    CHARS_PER_LINE = 50  # approx mixed CJK/Latin chars per line in 9639 twips
    body = doc.element.body
    sect = body.find(qn('w:sectPr'))
    H = 13409           # default A4 content height (twips)
    if sect is not None:
        pgsz = sect.find(qn('w:pgSz'))
        pgmar = sect.find(qn('w:pgMar'))
        if pgsz is not None and pgmar is not None:
            h = int(pgsz.get(qn('w:h')) or 16839)
            top = int(pgmar.get(qn('w:top')) or 0)
            bot = int(pgmar.get(qn('w:bottom')) or 0)
            H = h - top - bot

    def para_height(p):
        ppr = p.find(qn('w:pPr'))
        before = after = 0
        if ppr is not None:
            sp = ppr.find(qn('w:spacing'))
            if sp is not None:
                before = int(sp.get(qn('w:before')) or 0)
                after = int(sp.get(qn('w:after')) or 0)
        text = ''.join(t.text or '' for t in p.iter(qn('w:t')))
        lines = max(1, (len(text) + CHARS_PER_LINE - 1) // CHARS_PER_LINE)
        return lines * LINE + before + after

    pages = {}
    page = 1
    used = 0.0
    for child in body.iterchildren():
        if child.tag == qn('w:p'):
            h = para_height(child)
            if used + h > H:
                page += 1
                used = 0
            used += h
            # Heading? Record its page.
            ppr = child.find(qn('w:pPr'))
            if ppr is not None:
                ps = ppr.find(qn('w:pStyle'))
                if ps is not None:
                    sid = ps.get(qn('w:val'), '')
                    m = re.match(r'^Heading(\d+)$', sid)
                    if m:
                        text = ''.join(t.text or '' for t in child.iter(qn('w:t')))
                        key = _strip_heading_anchor(
                            re.sub(r'^\d+(?:\.\d+)*\.?\s+', '', text.strip()))
                        if key:
                            pages[key] = page
        elif child.tag == qn('w:tbl'):
            rows = len(child.findall(qn('w:tr')))
            h = rows * LINE + LINE  # +1 for header spacing
            if used + h > H:
                page += 1
                used = 0
            used += h
    return pages


def _md_heading_lines(lines):
    """Yield ``(index, level, text, anchor)`` for markdown ATX headings
    (``# ...`` .. ``#### ...``) in ``lines``. ``text`` is unescaped and any
    ``{#anchor}`` attribute stripped; ``anchor`` is the explicit attribute or a
    pandoc-style slug derived from the text."""
    for i, ln in enumerate(lines):
        m = re.match(r'^(#{1,4})\s+(.+?)\s*$', ln.strip())
        if not m:
            continue
        level = len(m.group(1))
        body = m.group(2).strip()
        anchor = None
        am = re.search(r'\s*\{#([^}]+)\}\s*$', body)
        if am:
            anchor = am.group(1)
            body = body[:am.start()].strip()
        text = _unescape(body).strip()
        if not text:
            continue
        if anchor is None:
            anchor = re.sub(r'[^\w\u4e00-\u9fff-]+', '-', text.lower()).strip('-')
        yield i, level, text, anchor


_TOC_LABELS = ('table of contents', 'table of contents page')


def _heading_key(text):
    """Lookup key for a heading/title: strip ``**`` bold markers, the
    auto-number prefix and any ``{#anchor}`` residue so it matches
    ``estimate_page_numbers`` keys."""
    text = text.strip().strip('*').strip()
    return _strip_heading_anchor(
        re.sub(r'^\d+(?:\.\d+)*\.?\s+', '', text))


def _is_cover_heading(text):
    """True for a heading that is really a cover label (skip it when building
    the TOC). Includes 'document history' which the template puts as ``##``."""
    s = text.strip().strip('*').strip().lower()
    return s in ('document information', 'document history') + _TOC_LABELS


def write_toc_to_md(md_path, pages):
    """Update (or create) the markdown TOC block with estimated page numbers.

    ``pages`` is ``{title_key: page}`` from ``estimate_page_numbers``. The
    whole TOC block (Google tab-separated, pandoc space-separated, or
    ``[N.](#anchor) Title`` styles) is rebuilt and replaced in place; when the
    MD has no TOC block, a ``**Table of Contents Page**`` block is inserted
    before the first body heading. Section numbers are computed from heading
    levels in document order and prepended when the heading text lacks them
    (mirrors ``_generate_toc_entries``). The new entries use the Google-export
    format (tab-separated) so they round-trip through ``parse_md_toc_pages``.
    Writes back to ``md_path``. Returns True if the file changed.
    """
    with io.open(md_path, 'r', encoding='utf-8') as fh:
        content = fh.read()
    lines = content.splitlines(keepends=True)

    # Collect real body headings that have an estimated page (skip cover
    # labels).
    heads = []
    for i, level, text, anchor in _md_heading_lines(lines):
        if _is_cover_heading(text):
            continue
        page = pages.get(_heading_key(text))
        if page is None:
            continue
        plain = text.strip().strip('*').strip()
        heads.append((level, plain, anchor, page))
    if not heads:
        return False

    # Numbering style: when most body headings already carry a literal number
    # (MatStock / Google export), preserve the MD's own numbering and leave
    # unnumbered headings (e.g. "Index of Important Objects") unnumbered.
    # Otherwise the numbering lives only in the TOC (custom BOM style), so
    # prepend counter-derived section numbers (mirrors _generate_toc_entries).
    numbered = sum(1 for level, plain, _, _ in heads
                   if re.match(r'^\d+(?:\.\d+)*\.?\s', plain))
    add_numbers = numbered * 2 < len(heads)

    # Rebuild the block as an unordered list (Google-export style: tab-separated
    # page), nested by level so it renders as a proper MD list.
    block = ['**Table of Contents Page**\n', '\n']
    counters = [0] * 10
    for level, plain, anchor, page in heads:
        if add_numbers:
            counters[level - 1] += 1
            for j in range(level, 10):
                counters[j] = 0
            prefix = '.'.join(str(counters[j]) for j in range(level))
            if level == 1:
                prefix += '.'
            display = plain if plain.startswith(prefix) else prefix + ' ' + plain
        else:
            display = plain
        indent = '  ' * (level - 1)
        bold = '**' if level == 1 else ''
        block.append('%s- [%s%s\t%s%s](#%s)\n' % (
            indent, bold, display, page, bold, anchor))

    # Locate an existing TOC block: from its label line up to the first ATX
    # heading (consumes TOC entries of any style plus blank lines).
    toc_label = None
    for i, ln in enumerate(lines):
        if ln.strip().strip('*').strip().lower() in _TOC_LABELS:
            toc_label = i
            break
    if toc_label is not None:
        end = toc_label + 1
        while end < len(lines) and not re.match(
                r'^#{1,4}\s', lines[end].strip()):
            end += 1
        lines[toc_label:end] = block
    else:
        # Insert before the first body heading (skip cover labels).
        body_start = None
        for i, ln in enumerate(lines):
            if ln.lstrip().startswith('# ') and not _is_cover_label(ln):
                body_start = i
                break
        if body_start is None:
            body_start = len(lines)
        lines[body_start:body_start] = block

    with io.open(md_path, 'w', encoding='utf-8', newline='') as fh:
        fh.write(''.join(lines))
    return True


def detect_body_start(lines):
    """First body heading: the first '# ' heading whose text is NOT a cover
    label ('# Document Information' / '# Table of Contents' / '# Table of
    Contents Page' start the markdown's own cover block, which the template
    cover already represents). Returns index or None."""
    cover_labels = ('document information', 'table of contents',
                    'table of contents page')
    for i, ln in enumerate(lines):
        if not ln.lstrip().startswith('# '):
            continue
        label = ln.strip().lstrip('#').strip().strip('*').strip().lower()
        if label in cover_labels:
            continue
        return i
    return None


def _is_cover_label(ln):
    """True for a cover-section heading/label, e.g. '# Document Information',
    '**Document Information**' or '**Table of Contents Page**'."""
    s = ln.strip().lstrip('#').strip().strip('*').strip().lower()
    return s in ('document information', 'table of contents',
                 'table of contents page')


def skip_cover_preamble(lines, body_start):
    """Drop the markdown's own cover block before the body.

    The block may start with the document title H1 *above* the cover labels
    (title, 'Document Information', cover tables, 'Table of Contents Page',
    MD TOC entries), so walking backwards from the detected body start is not
    enough. When a cover block is present, scan forward to the first real
    heading after the last cover artefact; that heading is the body start.
    Returns the effective index (== body_start when there is no cover block).
    """
    has_cover = any(_is_cover_label(ln) for ln in lines) \
        or any(_is_in_md_toc(ln) for ln in lines)
    if not has_cover:
        return body_start
    last_cover = -1
    for i, ln in enumerate(lines):
        s = ln.strip()
        if _is_cover_label(ln) or _is_in_md_toc(ln) or s.startswith('|'):
            last_cover = i
        elif s.startswith('# ') and last_cover >= 0:
            return i
    return body_start


def detect_cover_meta(lines):
    doc_name = doc_assoc = doc_type = doc_loc = history = None
    for ln in lines:
        m = re.search(r'\|\s*\*\*Document Name\*\*\s*\|\s*(.*?)\s*\|', ln)
        if m:
            doc_name = _unescape(m.group(1))
        m = re.search(r'\|\s*\*\*Associated Documents\*\*\s*\|\s*(.*?)\s*\|', ln)
        if m:
            doc_assoc = _unescape(m.group(1))
        m = re.search(r'\|\s*\*\*Document Type\*\*\s*\|\s*(.*?)\s*\|', ln)
        if m:
            doc_type = _unescape(m.group(1))
        m = re.search(r'\|\s*\*\*Document Location\*\*\s*\|\s*(.*?)\s*\|', ln)
        if m:
            doc_loc = _unescape(m.group(1))
        m = re.search(r'\|\s*\*\*Changes\*\*\s*\|\s*(.*?)\s*\|', ln)
        if not m:
            m = re.search(r'^\|\s*([0-9][^|]*)\s*\|\s*([^|]+)\s*\|', ln)
        if m and not m.group(1).strip().lower().startswith('version'):
            history = _unescape(m.group(2))
    return doc_name, doc_assoc, doc_type, doc_loc, history


def insert_child(parent, el, order):
    tag = etree.QName(el).localname
    idx = order.index(tag)
    for child in parent:
        ctag = etree.QName(child).localname
        if ctag in order and order.index(ctag) > idx:
            child.addprevious(el)
            return
    parent.append(el)


def insert_ppr(pPr, el):
    insert_child(pPr, el, PPR_ORDER)


def insert_tcpr(tcPr, el):
    insert_child(tcPr, el, TCPR_ORDER)


def insert_tblpr(tblPr, el):
    insert_child(tblPr, el, TBLPR_ORDER)


def char_w(ch):
    if ch.isspace():
        return 0.5
    if ch in 'ilI.,:;|\'"()[]{}`|':
        return 0.5
    if ch in 'MW@%&wm':
        return 1.25
    if ch.isupper() or ch.isdigit():
        return 1.05
    return 0.9


def est_width(text):
    return sum(char_w(c) for c in text)


def distribute(weights, usable, min_w, max_w):
    n = len(weights)
    widths = [usable * w / sum(weights) for w in weights]
    for _ in range(20):
        free = [i for i in range(n) if min_w < widths[i] < max_w]
        clamped = sum(widths[i] for i in range(n) if i not in free)
        target = usable - clamped
        cur = sum(widths[i] for i in free)
        if cur <= 0:
            break
        changed = False
        for i in free:
            new = widths[i] * target / cur
            if new < min_w or new > max_w:
                widths[i] = min(max_w, max(min_w, new))
                changed = True
            else:
                widths[i] = new
        if not changed:
            break
    widths = [int(round(w)) for w in widths]
    widths[-1] += usable - sum(widths)
    return widths


def compute_col_widths(tbl, usable=USABLE_WIDTH, min_w=520, max_w=None):
    ncols = len(tbl.columns)
    max_w = max_w or int(usable * 0.55)
    weights = []
    for ci in range(ncols):
        m = 0
        for row in tbl.rows:
            cells = row.cells
            if ci < len(cells):
                m = max(m, est_width(cells[ci].text.strip()))
        weights.append(m + 12)
    return distribute(weights, usable, min_w, max_w)


def fix_table(tbl):
    tblPr = tbl._tbl.tblPr
    if tblPr is None:
        return
    st = tblPr.find(qn('w:tblStyle'))
    if st is None or st.get(qn('w:val')) != 'Table':
        return

    for b in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(b)
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '4')
        e.set(qn('w:space'), '0'); e.set(qn('w:color'), 'auto')
        borders.append(e)
    insert_tblpr(tblPr, borders)

    for cm in tblPr.findall(qn('w:tblCellMar')):
        tblPr.remove(cm)
    mar = OxmlElement('w:tblCellMar')
    for side, val in (('top', '0'), ('left', '115'), ('bottom', '0'), ('right', '115')):
        s = OxmlElement('w:' + side); s.set(qn('w:w'), val); s.set(qn('w:type'), 'dxa')
        mar.append(s)
    insert_tblpr(tblPr, mar)

    widths = compute_col_widths(tbl)
    grid = tbl._tbl.find(qn('w:tblGrid'))
    for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
        gc.set(qn('w:w'), str(w))
    for tw in tblPr.findall(qn('w:tblW')):
        tblPr.remove(tw)
    tw = OxmlElement('w:tblW'); tw.set(qn('w:type'), 'dxa')
    tw.set(qn('w:w'), str(sum(widths)))
    insert_tblpr(tblPr, tw)
    for tl in tblPr.findall(qn('w:tblLayout')):
        tblPr.remove(tl)
    tl = OxmlElement('w:tblLayout'); tl.set(qn('w:type'), 'fixed')
    insert_tblpr(tblPr, tl)

    if tbl.rows:
        tr0 = tbl.rows[0]._tr
        trPr = tr0.find(qn('w:trPr'))
        if trPr is None:
            trPr = OxmlElement('w:trPr'); tr0.insert(0, trPr)
        if trPr.find(qn('w:tblHeader')) is None:
            trPr.append(OxmlElement('w:tblHeader'))
        for c in tbl.rows[0].cells:
            tcPr = c._tc.find(qn('w:tcPr'))
            if tcPr is None:
                tcPr = OxmlElement('w:tcPr'); c._tc.insert(0, tcPr)
            for sh in tcPr.findall(qn('w:shd')):
                tcPr.remove(sh)
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto')
            shd.set(qn('w:fill'), 'D9D9D9')
            insert_tcpr(tcPr, shd)
            for v in tcPr.findall(qn('w:vAlign')):
                tcPr.remove(v)
            va = OxmlElement('w:vAlign'); va.set(qn('w:val'), 'center')
            insert_tcpr(tcPr, va)
            for p in c.paragraphs:
                pPr = p._p.get_or_add_pPr()
                for j in pPr.findall(qn('w:jc')):
                    pPr.remove(j)
                jc = OxmlElement('w:jc'); jc.set(qn('w:val'), 'center')
                insert_ppr(pPr, jc)


def fix_tables(doc):
    for t in doc.tables:
        fix_table(t)


def build_numfmt(nx_bytes):
    root = etree.fromstring(nx_bytes)
    abstracts = {}
    for ab in root.findall(wq('abstractNum')):
        aid = ab.get(wq('abstractNumId'))
        fmts = {}
        for lvl in ab.findall(wq('lvl')):
            nf = lvl.find(wq('numFmt'))
            fmts[lvl.get(wq('ilvl'))] = nf.get(wq('val')) if nf is not None else None
        abstracts[aid] = fmts
    nummap = {}
    for num in root.findall(wq('num')):
        ref = num.find(wq('abstractNumId'))
        nummap[num.get(wq('numId'))] = ref.get(wq('val')) if ref is not None else None
    return {nid: abstracts.get(aid, {}) for nid, aid in nummap.items()}


def fix_lists(doc, numfmt):
    for p in doc.paragraphs:
        pPr = p._p.find(qn('w:pPr'))
        numPr = pPr.find(qn('w:numPr')) if pPr is not None else None
        if numPr is None:
            continue
        nid_el = numPr.find(qn('w:numId'))
        if nid_el is None:
            continue
        nid = nid_el.get(qn('w:val'))
        if nid is None or not nid.isdigit() or int(nid) < 1000:
            continue
        ilvl_el = numPr.find(qn('w:ilvl'))
        ilvl = ilvl_el.get(qn('w:val')) if ilvl_el is not None else '0'
        fmt = numfmt.get(nid, {}).get(ilvl) or numfmt.get(nid, {}).get('0')
        nid_el.set(qn('w:val'), '4' if fmt == 'bullet' else '1')
        if ilvl_el is None:
            ilvl_el = OxmlElement('w:ilvl')
            numPr.insert(0, ilvl_el)
        ilvl_el.set(qn('w:val'), ilvl)
        sp = pPr.find(qn('w:spacing'))
        if sp is None:
            sp = OxmlElement('w:spacing')
            insert_ppr(pPr, sp)
        sp.set(qn('w:before'), '0'); sp.set(qn('w:after'), '0')
        sp.set(qn('w:line'), '240'); sp.set(qn('w:lineRule'), 'auto')


def _render_mermaid_blocks(text: str, workdir: Path, project_root: Path, quiet: bool = False) -> str:
    """Replace ```mermaid ... ``` blocks with image references.

    Each Mermaid block is rendered to SVG via node/mermaid.mjs. When the system
    has ``rsvg-convert`` (needed by pandoc to embed SVG into docx), the SVG is
    converted to PNG and referenced as an image; otherwise the source block is
    left as-is so conversion never hard-fails, with a hint printed to stderr.
    """
    import re, uuid
    pattern = re.compile(r'```mermaid\n([\s\S]*?)\n```', re.MULTILINE)

    def repl(m):
        src = m.group(1)
        mmd_path = workdir / f"_mermaid_{uuid.uuid4().hex[:8]}.mmd"
        svg_path = mmd_path.with_suffix(".svg")
        mmd_path.write_text(src, encoding="utf-8")
        node = common.which("node")
        if not node or not (project_root / "node" / "mermaid.mjs").exists():
            if not quiet:
                print("警告：不可用 Mermaid 渲染环境，保留代码块", file=sys.stderr)
            return m.group(0)
        try:
            r = common.run_cmd([
                node, str(project_root / "node" / "mermaid.mjs"),
                str(mmd_path), str(svg_path), "--theme", "base", "--width", "6in",
            ], timeout=120)
            if r.returncode != 0 or not svg_path.exists():
                if not quiet:
                    print("警告：Mermaid 渲染失败，保留代码块", file=sys.stderr)
                return m.group(0)
            # pandoc needs rsvg-convert to embed SVG into docx; fall back to PNG.
            rsvg = common.which("rsvg-convert")
            if rsvg:
                png_path = svg_path.with_suffix(".png")
                r = common.run_cmd([rsvg, str(svg_path), "-o", str(png_path)], timeout=60)
                if r.returncode == 0 and png_path.exists():
                    return f"![mermaid]({png_path.name}){{width=6in}}"
                if not quiet:
                    print("警告：rsvg-convert 转 PNG 失败，保留代码块", file=sys.stderr)
            else:
                if not quiet:
                    print("提示：未找到 rsvg-convert，Mermaid 源码将以代码块形式保留（winget 安装 librsvg 可嵌入图片）", file=sys.stderr)
            return m.group(0)
        except Exception as exc:
            if not quiet:
                print(f"警告：Mermaid 渲染异常：{exc}，保留代码块", file=sys.stderr)
            return m.group(0)

    return pattern.sub(repl, text)


def fix_body_indent(doc, left=0, first_line=0, line=240, before=0, after=120):
    paras = doc.paragraphs
    start = None
    for i, p in enumerate(paras):
        if p.style.name == 'Heading 1':
            start = i
            break
    if start is None:
        return
    for p in paras[start:]:
        if pstyle_val(p._p) == 'BlockText':
            continue
        pPr = p._p.find(qn('w:pPr'))
        num = pPr.find(qn('w:numPr')) if pPr is not None else None
        if p.style.name == 'normal' and num is None and p.text.strip():
            pPr = p._p.get_or_add_pPr()
            ind = pPr.find(qn('w:ind'))
            if ind is None:
                ind = OxmlElement('w:ind')
                insert_ppr(pPr, ind)
            ind.set(qn('w:left'), str(left))
            ind.set(qn('w:firstLine'), str(first_line))
            if ind.get(qn('w:hanging')) is not None:
                del ind.attrib[qn('w:hanging')]
            sp = pPr.find(qn('w:spacing'))
            if sp is None:
                sp = OxmlElement('w:spacing')
                insert_ppr(pPr, sp)
            sp.set(qn('w:before'), str(before))
            sp.set(qn('w:after'), str(after))
            sp.set(qn('w:line'), str(line))
            sp.set(qn('w:lineRule'), 'auto')
            jc = pPr.find(qn('w:jc'))
            if jc is None:
                jc = OxmlElement('w:jc')
                insert_ppr(pPr, jc)
            jc.set(qn('w:val'), 'left')


def fix_section_labels(doc, before=180, after=60):
    paras = doc.paragraphs
    start = None
    for i, p in enumerate(paras):
        if p.style.name == 'Heading 1':
            start = i
            break
    if start is None:
        return
    for p in paras[start:]:
        if pstyle_val(p._p) == 'BlockText':
            continue
        pPr = p._p.find(qn('w:pPr'))
        num = pPr.find(qn('w:numPr')) if pPr is not None else None
        if p.style.name != 'normal' or num is not None:
            continue
        runs = [r for r in p.runs if r.text.strip()]
        if not runs or not all(r.bold for r in runs):
            continue
        txt = p.text.strip()
        if not txt or txt.endswith('.'):
            continue
        pPr = p._p.get_or_add_pPr()
        sp = pPr.find(qn('w:spacing'))
        if sp is None:
            sp = OxmlElement('w:spacing')
            insert_ppr(pPr, sp)
        sp.set(qn('w:before'), str(before))
        sp.set(qn('w:after'), str(after))


def add_heading_numbering(doc):
    for lvl, name in ((0, 'Heading 1'), (1, 'Heading 2'), (2, 'Heading 3')):
        style = doc.styles[name]
        pPr = style.element.get_or_add_pPr()
        for np in pPr.findall(qn('w:numPr')):
            pPr.remove(np)
        numPr = OxmlElement('w:numPr')
        ilvl = OxmlElement('w:ilvl'); ilvl.set(qn('w:val'), str(lvl))
        numId = OxmlElement('w:numId'); numId.set(qn('w:val'), str(HEADING_NUM_ID))
        numPr.append(ilvl); numPr.append(numId)
        insert_ppr(pPr, numPr)
        ind = pPr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            insert_ppr(pPr, ind)
        ind.set(qn('w:left'), '210')
        ind.set(qn('w:hanging'), '210')


# ---------------------------------------------------------------------------
# TOC link repair.
#
# The corporate template ships a *cached* TOC field (``TOC \h \u \z ...``):
# each entry is a ``PAGEREF <bookmark> \h`` plus a ``<w:hyperlink
# w:anchor="<bookmark>">`` wrapping the section number, where ``<bookmark>``
# is a ``_heading=h.xxx`` bookmark that lives in the template's *sample* body.
# The merge deletes that sample body and injects pandoc's body instead, so the
# cached TOC entries keep pointing at bookmarks that no longer exist and
# Ctrl+Click stops navigating. We re-point each cached entry (hyperlink anchors
# and PAGEREF targets) at the bookmark of the matching heading in the injected
# body; if the cached TOC cannot be re-pointed (entry count differs from the
# body, i.e. it is a stale snapshot), we ask Word to refresh the field.
# ---------------------------------------------------------------------------

TOC_HEADING_RE = re.compile(r'^Heading\s?[1-9]$')
TOC_ANCHOR_PREFIX = '_heading='


def _norm_toc_text(s):
    return re.sub(r'\s+', ' ', s or '').strip().lower()


def _toc_field_root(body_el):
    """Return the container (w:sdt / w:p) holding the TOC field instruction.

    The template's TOC lives in an ``<w:sdt>`` content control; the first entry
    carries a ``TOC ...`` ``instrText``. Returns None when the document has no
    TOC field.
    """
    for el in body_el.iter():
        if el.tag == qn('w:instrText') and (el.text or '').strip().startswith('TOC'):
            parent = el.getparent()
            while parent is not None and parent.tag != qn('w:sdt'):
                parent = parent.getparent()
            return parent if parent is not None else el.getparent()
    return None


def _short_bm_name(name):
    """Shorten a bookmark name to Word's 20-char PAGEREF/anchor limit.

    Pandoc's auto-identifiers are 40-char hex strings, which Word's PAGEREF
    field rejects (``bookmark too long``). Keep 18 hex chars plus the leading
    underscore -> 19 chars, well within the limit and collision-free here.
    """
    core = name[1:] if name.startswith('_') else name
    return '_' + core[:18]


def _pageref_runs(anchor):
    """Build the run elements for a PAGEREF sub-field (begin + instrText +
    separate + placeholder + end). The placeholder "1" is the cached field
    result; Word replaces it with the actual page number when it refreshes
    the field (on open via ``w:updateFields`` or via F9)."""
    r_pgb = OxmlElement('w:r')
    fc_pgb = OxmlElement('w:fldChar')
    fc_pgb.set(qn('w:fldCharType'), 'begin')
    r_pgb.append(fc_pgb)
    r_pgref = OxmlElement('w:r')
    it_pgref = OxmlElement('w:instrText')
    it_pgref.text = ' PAGEREF %s \\h ' % anchor
    r_pgref.append(it_pgref)
    r_pgs = OxmlElement('w:r')
    fc_pgs = OxmlElement('w:fldChar')
    fc_pgs.set(qn('w:fldCharType'), 'separate')
    r_pgs.append(fc_pgs)
    r_pgval = OxmlElement('w:r')
    t_pgval = OxmlElement('w:t')
    t_pgval.text = '1'
    r_pgval.append(t_pgval)
    r_pge = OxmlElement('w:r')
    fc_pge = OxmlElement('w:fldChar')
    fc_pge.set(qn('w:fldCharType'), 'end')
    r_pge.append(fc_pge)
    return [r_pgb, r_pgref, r_pgs, r_pgval, r_pge]


def _generate_toc_entries(doc, toc_root, with_pageref=True, page_map=None):
    """Replace the template's TOC content control with plain-content entries.

    Word refuses to follow hyperlinks inside a *field result* (content between
    a field's ``separate`` and ``end``), and the template's cached TOC is a
    stale field result. The fix: generate the entries as **plain content**
    (remove the outer TOC field wrapper) so each entry's ``w:hyperlink`` is
    unconditionally clickable. Entry paragraph properties are copied from the
    template's original TOC entries (explicit tab stops) so the layout matches.

    Page numbers: when ``page_map`` (from ``parse_md_toc_pages``) carries a
    real page number for the heading's title, it is written as **static text**
    after the tab (displayed by both Word and Google Docs). Otherwise a
    PAGEREF sub-field is emitted when ``with_pageref`` is true (Word-only,
    refresh with F9).
    """
    # Locate the sdtContent (or the TOC paragraph container).
    sdt_content = None
    if toc_root.tag == qn('w:sdt'):
        sdt_content = toc_root.find(qn('w:sdtContent'))
        if sdt_content is None:
            return
    else:
        sdt_content = toc_root

    # Grab the original template entry paragraph's pPr (with tab stops) before
    # we delete them, so the generated entries keep the same layout.
    orig_ppr = None
    for p in sdt_content.findall(qn('w:p')):
        ppr = p.find(qn('w:pPr'))
        if ppr is not None and ppr.find(qn('w:tabs')) is not None:
            orig_ppr = ppr
            break

    # Collect body headings with their level and bookmark name. When the MD
    # TOC block supplied real page numbers (``page_map``), use its display
    # text (which already carries the correct numbering, including headings
    # like "Index of Important Objects" that have no number) and its page.
    # Otherwise compute the auto-numbering prefix by tracking level counters
    # and rely on PAGEREF / counter-based display.
    entries = []
    counters = [0] * 10
    for p in doc.paragraphs:
        if p.style is None or not TOC_HEADING_RE.match(p.style.name):
            continue
        level = int(re.search(r'(\d+)', p.style.name).group(1))
        text = p.text.strip()
        if not text:
            continue
        bm = next((b.get(qn('w:name')) for b in p._p.iter(qn('w:bookmarkStart'))
                   if (b.get(qn('w:name')) or '').startswith('_')), None)
        if bm and len(bm) > 20:
            bm = _short_bm_name(bm)
        # Look up the MD TOC entry by prefix-stripped, anchor-stripped text.
        key = _strip_heading_anchor(
            re.sub(r'^\d+(?:\.\d+)*\.?\s+', '', text))
        toc_entry = (page_map or {}).get(key)
        if toc_entry is not None:
            display, page = toc_entry
            entries.append((level, display, bm, page))
            continue
        # Fallback: compute the auto-numbering prefix.
        counters[level - 1] += 1
        for i in range(level, 10):
            counters[i] = 0
        prefix = '.'.join(str(counters[i]) for i in range(level))
        if level == 1:
            prefix += '.'
        if text.startswith(prefix):
            display = text
        else:
            display = prefix + ' ' + text
        entries.append((level, display, bm, None))
    if not entries:
        return

    # Shorten the body bookmarkStart names to match the shortened anchors.
    body = doc.element.body
    for bm_el in body.iter(qn('w:bookmarkStart')):
        n = bm_el.get(qn('w:name'))
        if n and len(n) > 20:
            bm_el.set(qn('w:name'), _short_bm_name(n))

    # Build one plain paragraph per entry.
    new_paras = []
    for level, text, anchor, page in entries:
        p = OxmlElement('w:p')
        # Paragraph properties: copy the template's original TOC entry pPr
        # (explicit tab stops) so the layout matches; indent deeper levels.
        if orig_ppr is not None:
            ppr = copy.deepcopy(orig_ppr)
            p.append(ppr)
        else:
            ppr = OxmlElement('w:pPr')
            p.append(ppr)
        if level > 1:
            ind = ppr.find(qn('w:ind'))
            if ind is None:
                ind = OxmlElement('w:ind')
                ppr.append(ind)
            ind.set(qn('w:left'), str((level - 1) * 200))
        # Hyperlink to the heading bookmark (plain content, no field/sdt).
        hl = OxmlElement('w:hyperlink')
        if anchor:
            hl.set(qn('w:anchor'), anchor)
            hl.set(qn('w:history'), '1')
        r_title = OxmlElement('w:r')
        t_el = OxmlElement('w:t')
        t_el.text = text
        t_el.set(qn('xml:space'), 'preserve')
        r_title.append(t_el)
        hl.append(r_title)
        # Trailing tab (right tab stop reserves the page-number column).
        r_tab = OxmlElement('w:r')
        tab = OxmlElement('w:tab')
        r_tab.append(tab)
        hl.append(r_tab)
        p.append(hl)
        # Page number: real page from the MD TOC map is static text (shown by
        # both Word and Google Docs); else a PAGEREF field (Word-only).
        if page is not None:
            r_page = OxmlElement('w:r')
            t_page = OxmlElement('w:t')
            t_page.text = page
            t_page.set(qn('xml:space'), 'preserve')
            r_page.append(t_page)
            p.append(r_page)
        elif with_pageref and anchor:
            for r in _pageref_runs(anchor):
                p.append(r)
        new_paras.append(p)

    # Replace the TOC sdt (or container) with the plain paragraphs in the
    # body, so the entries are not inside a content control or field.
    if toc_root.tag == qn('w:sdt'):
        parent = toc_root.getparent()
        idx = list(parent).index(toc_root)
        parent.remove(toc_root)
        for i, p in enumerate(new_paras):
            parent.insert(idx + i, p)
    else:
        # Not wrapped in an sdt: replace the container's content in place.
        for p in list(sdt_content.findall(qn('w:p'))):
            sdt_content.remove(p)
        for p in new_paras:
            sdt_content.append(p)


def _set_update_fields(doc):
    """Set ``w:updateFields`` in settings.xml so Word refreshes PAGEREF
    fields automatically on open."""
    settings = doc.settings.element
    if settings.find(qn('w:updateFields')) is None:
        el = OxmlElement('w:updateFields')
        el.set(qn('w:val'), 'true')
        settings.insert(0, el)


def fix_toc_links(doc, toc_mode='auto', page_map=None):
    """Generate a working TOC for the injected body headings.

    Called after the body has been merged in. No-op when the template has no
    TOC field.

    ``toc_mode`` selects the target environment:
      - ``'auto'`` (default): MD with a TOC block (Google Docs export) uses its
        real page numbers as static text; otherwise PAGEREF fields +
        ``w:updateFields`` (Word refreshes page numbers on open / F9).
      - ``'google'``: Google Docs friendly. Always static page numbers from the
        MD TOC block (entries without one get no page number). No PAGEREF
        fields — avoids "content not found".
      - ``'word'``: Word friendly. Always PAGEREF fields + ``w:updateFields``
        so Word computes the page numbers itself (Word pagination may differ
        from Google Docs, so the MD's static numbers would be wrong).
      - ``'none'``: remove the cached TOC content control entirely, insert no
        entries. The document has no TOC section. Useful when the user will
        rely on Word's native "Insert > Table of Contents" or Google Docs'
        own dynamic TOC.

    ``page_map`` (optional): ``{title_key: (display, page)}`` from
    ``parse_md_toc_pages`` — real page numbers from the MD TOC block, written
    as static text when the mode uses them.
    """
    toc_root = _toc_field_root(doc.element.body)
    if toc_root is None:
        return

    # Collect body headings to confirm there is something to link to.
    has_heading = False
    for p in doc.paragraphs:
        if p.style is not None and TOC_HEADING_RE.match(p.style.name):
            has_heading = True
            break
    if not has_heading:
        return

    if toc_mode == 'none':
        # Just remove the cached sdt; insert no entries.
        if toc_root.tag == qn('w:sdt'):
            parent = toc_root.getparent()
            parent.remove(toc_root)
        else:
            for p in list(toc_root.findall(qn('w:p'))):
                toc_root.remove(p)
        return

    if toc_mode == 'word':
        # Always PAGEREF + updateFields; ignore the MD's static pages.
        _generate_toc_entries(doc, toc_root, with_pageref=True, page_map=None)
        _set_update_fields(doc)
        return

    if toc_mode == 'google':
        # Always static pages from the MD TOC block; no PAGEREF.
        _generate_toc_entries(doc, toc_root, with_pageref=False, page_map=page_map)
        return

    # auto: MD TOC block present -> static pages (Google-friendly); else
    # PAGEREF + updateFields (Word-friendly).
    if page_map:
        _generate_toc_entries(doc, toc_root, with_pageref=False, page_map=page_map)
    else:
        _generate_toc_entries(doc, toc_root, with_pageref=True, page_map=None)
        _set_update_fields(doc)


def inject_styles(path):
    zin = zipfile.ZipFile(path)
    sx = zin.read('word/styles.xml').decode('utf-8')
    zin.close()
    if '<w:styleId="BlockText"' in sx or '<w:styleId="VerbatimChar"' in sx:
        return
    sx = sx.replace('</w:styles>', EXTRA_STYLES + '</w:styles>')
    tmp = path + '.tmp'
    zin = zipfile.ZipFile(path)
    zout = zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'word/styles.xml':
            data = sx.encode('utf-8')
        zout.writestr(item, data)
    zin.close(); zout.close()
    shutil.move(tmp, path)


def inject_numbering(path):
    abstract = (
        '<w:abstractNum w:abstractNumId="%d">'
        '<w:multiLevelType w:val="hybridMultilevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        '<w:lvlText w:val="%%1."/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="210" w:hanging="210"/></w:pPr></w:lvl>'
        '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        '<w:lvlText w:val="%%1.%%2."/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="210" w:hanging="210"/></w:pPr></w:lvl>'
        '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        '<w:lvlText w:val="%%1.%%2.%%3."/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="210" w:hanging="210"/></w:pPr></w:lvl>'
        '</w:abstractNum>'
    ) % HEADING_NUM_ID
    num = ('<w:num w:numId="%d"><w:abstractNumId w:val="%d"/></w:num>'
           % (HEADING_NUM_ID, HEADING_NUM_ID))
    tmp = path + '.tmp'
    zin = zipfile.ZipFile(path)
    zout = zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'word/numbering.xml':
            s = data.decode('utf-8')
            if '<w:num ' in s:
                s = s.replace('<w:num ', abstract + '<w:num ', 1)
            else:
                s = s.replace('</w:numbering>', abstract + '</w:numbering>')
            s = s.replace('</w:numbering>', num + '</w:numbering>')
            data = s.encode('utf-8')
        zout.writestr(item, data)
    zin.close(); zout.close()
    shutil.move(tmp, path)


def _set_cover(doc, triple, text):
    if not triple:
        return
    ti, ri, ci = triple
    try:
        set_cell_text(doc.tables[ti].rows[ri].cells[ci], text)
    except IndexError:
        print('warning: cover cell %s out of range' % (triple,), file=sys.stderr)


def _resolve_template(project_root, given):
    # candidate locations, in order: explicit path -> root-level templates/
    candidates = []
    if given:
        candidates.append(Path(given))
        candidates.append(project_root / "templates" / given)
        # bare filename (no dir) -> also try default template
        if "/" not in given and "\\" not in given:
            candidates.append(project_root / "templates" / "template.docx")
    else:
        candidates.append(project_root / "templates" / "template.docx")
    for c in candidates:
        if c.exists():
            return c.resolve()
    tried = ", ".join(str(c) for c in candidates) if candidates else "(none)"
    raise SystemExit(f"错误：template not found。已尝试：{tried}")


def build_config(args, project_root, global_cfg):
    cfg = dict(global_cfg.get("docx", {}))
    # defaults
    cfg.setdefault('body_start', None)
    for k in ('doc_name', 'doc_assoc', 'doc_type', 'doc_loc', 'history'):
        cfg.setdefault(k, None)
    cfg.setdefault('cover_name', (0, 0, 1))
    cfg.setdefault('cover_assoc', (0, 3, 1))
    cfg.setdefault('cover_type', (0, 1, 1))
    cfg.setdefault('cover_loc', (0, 2, 1))
    cfg.setdefault('cover_hist', (1, 2, 1))

    # user JSON config (explicit --config) overrides global
    if args.config:
        with open(args.config, encoding='utf-8') as fh:
            data = json.load(fh)
        for k in ('body_start', 'doc_name', 'doc_assoc', 'doc_type', 'doc_loc', 'history', 'template'):
            if k in data:
                cfg[k] = data[k]
        for k in ('cover_name', 'cover_assoc', 'cover_type', 'cover_loc', 'cover_hist'):
            if k in data:
                cfg[k] = _cell(data[k])
        if data.get('md'):
            args.md = data.get('md') or args.md
        if data.get('output'):
            args.output = data.get('output') or args.output

    # CLI wins
    if args.body_start is not None:
        cfg['body_start'] = args.body_start
    if args.doc_name is not None:
        cfg['doc_name'] = args.doc_name
    if args.doc_assoc is not None:
        cfg['doc_assoc'] = args.doc_assoc
    if args.doc_type is not None:
        cfg['doc_type'] = args.doc_type
    if args.doc_loc is not None:
        cfg['doc_loc'] = args.doc_loc
    if args.history is not None:
        cfg['history'] = args.history
    if args.cover_name:
        cfg['cover_name'] = _cell(args.cover_name)
    if args.cover_assoc:
        cfg['cover_assoc'] = _cell(args.cover_assoc)
    if args.cover_type:
        cfg['cover_type'] = _cell(args.cover_type)
    if args.cover_loc:
        cfg['cover_loc'] = _cell(args.cover_loc)
    if args.cover_hist:
        cfg['cover_hist'] = _cell(args.cover_hist)

    if not args.md and 'md' not in cfg:
        raise SystemExit('错误：未提供输入 .md 文件（位置参数或 --config）')
    cfg['md'] = args.md
    cfg['template'] = args.template or cfg.get('template')
    cfg['output'] = args.output or cfg.get('output')
    return cfg


def _template_has_heading1(template: str) -> bool:
    """True if the template docx contains at least one Heading1 paragraph.

    The conversion anchors the body merge point on a Heading1, so a template
    without one must be rejected BEFORE any output is written — otherwise a
    half-finished .docx copy of the template is left behind.
    """
    d = docx.Document(template)
    return any(
        ch.tag == qn('w:p') and pstyle_val(ch) == 'Heading1'
        for ch in d.element.body
    )


def run(args) -> int:
    if not _DEPS_OK:
        print("错误：缺少 python-docx / lxml。请先运行 pip install -r requirements.txt", file=sys.stderr)
        return 1
    try:
        return _run_inner(args)
    except SystemExit:
        raise  # 保留控制流退出（缺模板/正文起始），其报错信息不变
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1


def _run_inner(args) -> int:
    project_root = Path(args._project_root)
    global_cfg = common.load_config(project_root)
    cfg = build_config(args, project_root, global_cfg)

    # resolve input (basename under input/ or given path) BEFORE cover-meta
    # detection so detection reads the file it will actually convert.
    md_path = common.resolve_input(project_root, cfg['md'])
    cfg['md'] = str(md_path)
    # resolve template
    tpl = _resolve_template(project_root, cfg.get('template'))
    cfg['template'] = str(tpl)
    # resolve output
    if cfg.get('output'):
        out = Path(cfg['output'])
        if not out.is_absolute():
            out = project_root / out
        out.parent.mkdir(parents=True, exist_ok=True)
        cfg['output'] = str(out)
    else:
        out_dir = project_root / (global_cfg.get('output_dir') or 'output')
        out_dir.mkdir(parents=True, exist_ok=True)
        cfg['output'] = str(out_dir / (md_path.stem + '.docx'))

    # Auto-detect cover metadata that was not supplied / configured.
    raw_md = open(cfg['md'], encoding='utf-8').read()
    lines = raw_md.splitlines()
    doc_name, doc_assoc, doc_type, doc_loc, history = detect_cover_meta(lines)
    cfg['doc_name'] = cfg.get('doc_name') or doc_name
    cfg['doc_assoc'] = cfg.get('doc_assoc') or doc_assoc
    cfg['doc_type'] = cfg.get('doc_type') or doc_type
    cfg['doc_loc'] = cfg.get('doc_loc') or doc_loc
    cfg['history'] = cfg.get('history') or history

    # workdir for intermediates
    workdir = Path(args.workdir) if args.workdir else (project_root / (global_cfg.get('workdir') or 'output/_tmp'))
    workdir.mkdir(parents=True, exist_ok=True)
    body_md = workdir / '_body.md'
    content = workdir / '_content.docx'

    # 1. prepare body
    lines = raw_md.splitlines(keepends=True)
    body_start = cfg.get('body_start')
    if body_start is None:
        body_start = detect_body_start(lines)
        if body_start is None:
            raise SystemExit('错误：无法自动检测正文起始行；请用 --body-start 指定')
        body_start = skip_cover_preamble(lines, body_start)
    body = lines[body_start:]
    out_lines = []
    for i, ln in enumerate(body):
        if i > 0 and ln.lstrip().startswith('* ') and out_lines[-1].strip() \
                and not out_lines[-1].lstrip().startswith(('* ', '- ')):
            prev = out_lines[-1].strip()
            if not prev.startswith(('#', '|', '>')) and not re.match(r'^\d+[.)]\s', prev):
                out_lines.append('\n')
        out_lines.append(ln)
    body_text = common.transform_admonitions(''.join(out_lines))
    # Mermaid 图：预渲染为 SVG 并改写为 pandoc 图片语法，嵌入 docx。
    quiet = args.quiet or args.json
    if args.mermaid != "off":
        body_text = _render_mermaid_blocks(body_text, workdir, project_root, quiet=quiet)
    body_md.write_text(body_text, encoding='utf-8')
    if not quiet:
        print(f'body start line: {body_start} | body md lines: {len(out_lines)}')

    # 2. pandoc
    pandoc = common.which_pandoc()
    if not pandoc:
        print("错误：未找到 pandoc（winget install pandoc）", file=sys.stderr)
        return 1
    pandoc_cmd = [pandoc, str(body_md), '-f', 'markdown', '-t', 'docx',
                  '--reference-doc=' + cfg['template'], '-o', str(content),
                  '--syntax-highlighting=' + args.syntax_highlighting]
    # 相对图片路径（Mermaid SVG）相对于 workdir 解析。
    try:
        subprocess.run(pandoc_cmd, check=True, cwd=str(workdir))
    except subprocess.CalledProcessError as exc:
        print(f"错误：pandoc 转换失败：{exc}", file=sys.stderr)
        return 1
    if not quiet:
        print(f'pandoc done -> {content}')

    # 3. merge
    out = cfg['output']
    if not _template_has_heading1(cfg['template']):
        print("错误：模板中未找到 Heading1 段落（模板需含至少一个 Heading1；脱敏后的模板请先用 sanitize 重新生成）", file=sys.stderr)
        return 1
    shutil.copyfile(cfg['template'], out)
    inject_styles(out)
    d = docx.Document(out)
    _set_cover(d, cfg['cover_name'], cfg['doc_name'])
    _set_cover(d, cfg['cover_assoc'], cfg['doc_assoc'])
    _set_cover(d, cfg.get('cover_type'), cfg.get('doc_type'))
    _set_cover(d, cfg.get('cover_loc'), cfg.get('doc_loc'))
    _set_cover(d, cfg['cover_hist'], cfg['history'])

    body_el = d.element.body
    sectPr = body_el.find(qn('w:sectPr'))
    start = None
    for i, ch in enumerate(list(body_el)):
        if ch.tag == qn('w:p') and pstyle_val(ch) == 'Heading1':
            start = i
            break
    if start is None:
        print("错误：模板中未找到 Heading1 段落（模板需含至少一个 Heading1；脱敏后的模板请先用 sanitize 重新生成）", file=sys.stderr)
        return 1
    for ch in list(body_el)[start:]:
        if ch is not sectPr:
            body_el.remove(ch)

    z = zipfile.ZipFile(str(content))
    cx = etree.fromstring(z.read('word/document.xml'))
    numfmt = build_numfmt(z.read('word/numbering.xml'))
    z.close()
    for ch in list(cx.find(wq('body'))):
        if ch.tag != wq('sectPr'):
            sectPr.addprevious(copy.deepcopy(ch))

    fix_tables(d)
    fix_lists(d, numfmt)
    fix_body_indent(d)
    fix_section_labels(d)
    add_heading_numbering(d)
    # Real page numbers from the MD TOC block (Google Docs export) are written
    # as static text, so both Word and Google Docs display them.
    toc_pages = parse_md_toc_pages(lines)
    fix_toc_links(d, toc_mode=args.toc, page_map=toc_pages)
    # Estimate each heading's page number and, on request (--write-pages on),
    # write it back to the source markdown's TOC block (update or create).
    if args.write_pages == 'on':
        est = estimate_page_numbers(d)
        if write_toc_to_md(cfg['md'], est) and not quiet:
            print('wrote estimated page numbers ->', cfg['md'])
    d.save(out)
    inject_numbering(out)
    if not quiet:
        print('saved:', out)

    if not args.keep_temp:
        for f in (body_md, content):
            if f.exists():
                f.unlink()
        # 也清理 Mermaid 临时产物（SVG 已被 pandoc 嵌入 docx）。
        for f in workdir.glob("_mermaid_*"):
            try:
                f.unlink()
            except OSError:
                pass
        if not quiet:
            print('cleaned temp files')
    if args.json:
        print(json.dumps({"ok": True, "results": [{"file": str(md_path), "ok": True,
                                                   "output": out}]}, ensure_ascii=False))
    return 0
