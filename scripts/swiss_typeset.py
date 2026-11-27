#!/usr/bin/env python3
"""Swiss / International Typographic Style typesetting for Word articles.

Generalised from a print-magazine reference build: A4, two columns,
masthead rule, one red accent, red quotation bars. Input: any .docx
article written in the author's usual
shape (title, optional date line, 一、… headings, short labels ending in
：, “…” quotations, —— attributions, sign-off date + author at the end).
Output: the same text, verbatim, in the Swiss double-column layout:
white page, black + one red (E2001A), masthead on every page, static
page numbers, whitespace split 2:1 top:bottom on every page, title with
equal whitespace above and below, closing rule below the last page's
number mirrored against the masthead rule.

Usage:
  python3 swiss_typeset.py ARTICLE.docx [MORE.docx ...] [options]
  python3 swiss_typeset.py --dir FOLDER [options]

Options:
  --outdir DIR        output folder (default: beside each input)
  --suffix S          output name suffix (default _瑞士风格双栏版)
  --title-size N      title size in pt (default 40)
  --red-chars "甲,乙"  title characters printed in red (default: none)
  --date YYYY-MM-DD   masthead date override. Default: TODAY — the
                      masthead is a newspaper date line and always
                      carries the production date, updated in real
                      time; the article's own date stays in its
                      sign-off. Use --date only to backdate on purpose.
  --location TEXT     masthead location (default 北京市朝阳区)
  --weather TEXT      masthead weather override, e.g. "晴转多云 · 6～17℃".
                      Default: fetched automatically for the masthead
                      date and location from Open-Meteo (archive, then
                      forecast API). If the fetch fails the weather is
                      left out and a note says so — the calling agent
                      is then expected to look the weather up with its
                      own tools and rerun with --weather (see SKILL.md).
  --no-weather        leave the weather out of the masthead
  --no-tune           skip the LibreOffice measure-and-adjust passes

The tuning passes need `soffice` and `pdftotext` on PATH. Without them
the script builds once from the calibrated defaults and says so.
Text is never edited: paragraphs may split at sentence boundaries
across columns, and concatenating the output in document order gives
the source text exactly (title split into lines, date line moved into
the masthead — the two sanctioned transformations).
"""
import argparse, datetime, json, math, os, re, shutil, subprocess, sys, tempfile
import time, urllib.parse, urllib.request

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = RGBColor(0x11, 0x11, 0x11)
RED = RGBColor(0xE2, 0x00, 0x1A)
HEI = "SimHei"
YAHEI = "Microsoft YaHei"

# ---------------- tool probing ----------------
def find_tool(name):
    p = shutil.which(name)
    if p:
        return p
    if os.name == 'nt' and name == 'soffice':
        for cand in (r'C:\Program Files\LibreOffice\program\soffice.exe',
                     r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
            if os.path.exists(cand):
                return cand
    return None

SOFFICE = find_tool('soffice')
PDFTOTEXT = find_tool('pdftotext')
PDFINFO = find_tool('pdfinfo')

# ---------------- classification ----------------
DATE_LINE_RE = re.compile(r'^(\d{4})[.年/-](\d{1,2})[.月/-](\d{1,2})日?$')
HEADING_RE = re.compile(r'^[一二三四五六七八九十百]+、')
HEADING2_RE = re.compile(r'^第[一二三四五六七八九十\d]+[章节]')
SIGN_DATE_RE = re.compile(r'^\d{4}年\d{1,2}月\d{1,2}日$')
PUNCT_RE = re.compile(r'[，。！？；：、…—]')

SLOGAN = '全世界无产者，联合起来！'

def classify(paras):
    """paras: list of non-empty paragraph texts. Returns (kinds, date_idx).
    kinds maps paragraph index -> kind. Index 0 is the title.
    Quotations are found by quote-depth counting: a paragraph that opens
    with “ and does not close it starts a quotation block that runs
    until the depth returns to zero; a paragraph that opens with “ but
    closes it mid-paragraph, with the author's own text after it, is
    body text. A block never swallows a heading, label or attribution."""
    kinds = {0: 'title'}
    date_idx = None
    n = len(paras)
    depth = 0
    for i in range(1, n):
        t = paras[i]
        shape = None
        if i == 1 and DATE_LINE_RE.match(t.strip()):
            shape = 'dateline'; date_idx = i
        elif HEADING_RE.match(t) or HEADING2_RE.match(t):
            shape = 'heading'
        elif t.startswith('——'):
            shape = 'attrib'
        elif len(t) <= 12 and t.endswith(('：', ':')):
            shape = 'label'
        if shape is not None:
            depth = 0  # a structural paragraph ends any quotation block
            kinds[i] = shape
            continue
        if depth > 0:
            kinds[i] = 'quote'
            depth += t.count('“') - t.count('”')
            continue
        if t[0] == '“':
            net = t.count('“') - t.count('”')
            if net > 0:
                kinds[i] = 'quote'; depth = net; continue
            if net == 0 and t.find('”') == len(t) - 1:
                # entirely quoted — except the slogan, which is body text
                kinds[i] = 'body' if t.strip('“”') == SLOGAN else 'quote'
                continue
            kinds[i] = 'body'; continue
        if t[0] in '「『' and t.endswith(('」', '』')):
            kinds[i] = 'quote'; continue
        kinds[i] = 'body'
    # sign-off: a trailing date line and/or a short name-like last line
    if n >= 2 and SIGN_DATE_RE.match(paras[-1].strip()):
        kinds[n - 1] = 'sign'
    elif n >= 2 and len(paras[-1]) <= 8 and not PUNCT_RE.search(paras[-1]):
        kinds[n - 1] = 'sign'
    if n >= 3 and kinds.get(n - 1) == 'sign' and SIGN_DATE_RE.match(paras[-2].strip()):
        kinds[n - 2] = 'sign'
    return kinds, date_idx

# ---------------- height model (points, calibrated on LibreOffice) ----
COL_BUDGET = 430.0
LINE = 14.7  # 9.5pt * 1.55
QUOTE_LINE = 11.4  # quotation text at line spacing 1.0 (variant 2)

def est_height(kind, text):
    n = len(text)
    if kind == 'heading':
        return math.ceil(n / 16) * 16.3 + 20
    if kind == 'label':
        return 13.3 + 9
    if kind == 'attrib':
        return 11.1 + 8
    if kind == 'sign':
        return 15.0
    if kind == 'quote':
        return math.ceil(n / 20) * QUOTE_LINE + 8 + 16
    return math.ceil(n / 23) * LINE + 5

def split_at_sentence(text, max_chars):
    if len(text) <= max_chars:
        return text, ""
    cut = -1
    for m in re.finditer(r'[。！？；”]', text[:max_chars + 1]):
        cut = m.end()
    if cut <= 0:
        cut = max_chars
    return text[:cut], text[cut:]

# ---------------- packing ----------------
def pack(items, kinds, p1_budget, col_budget=COL_BUDGET):
    """items: [(idx, text)] in reading order. Returns pages =
    [[left_items, right_items], ...]; items may be split into pieces."""
    pages = []
    col = 0
    budget = p1_budget
    cur_cols = [[], []]
    used = 0.0
    queue = list(items)
    guard = 0
    while queue:
        guard += 1
        if guard > 100000:
            raise RuntimeError("packing did not converge")
        idx, text = queue[0]
        kind = kinds[idx]
        h = est_height(kind, text)
        remain = budget - used
        if kind == 'heading' and h > remain and used > 0:
            col += 1
            if col > 1:
                pages.append(cur_cols); cur_cols = [[], []]; col = 0
                budget = col_budget
            used = 0.0
            continue
        if h <= remain:
            cur_cols[col].append((idx, text))
            used += h
            queue.pop(0)
            continue
        if kind not in ('heading', 'label', 'attrib', 'sign'):
            lines_fit = int(remain // (QUOTE_LINE if kind == 'quote' else LINE))
            cpl = 20 if kind == 'quote' else 23
            max_chars = lines_fit * cpl
            if max_chars >= 40:
                head, tail = split_at_sentence(text, max_chars)
                if head and tail:
                    cur_cols[col].append((idx, head))
                    queue[0] = (idx, tail)
                    col += 1
                    if col > 1:
                        pages.append(cur_cols); cur_cols = [[], []]; col = 0
                        budget = col_budget
                    used = 0.0
                    continue
        if kind == 'attrib' and cur_cols[col] and kinds[cur_cols[col][-1][0]] == 'quote' \
                and cur_cols[col][-1][0] == idx - 1:
            # an attribution never separates from its quotation: pull the
            # quotation (or its tail piece) into the next column with it
            prev = cur_cols[col].pop()
            queue.insert(0, prev)
            col += 1
            if col > 1:
                pages.append(cur_cols); cur_cols = [[], []]; col = 0
                budget = col_budget
            used = 0.0
            continue
        col += 1
        if col > 1:
            pages.append(cur_cols); cur_cols = [[], []]; col = 0
            budget = col_budget
        used = 0.0
    pages.append(cur_cols)
    # Note: headings/labels may end a column (the reference build does);
    # only attributions are bound to their quotation, inside the loop.
    return pages

# ---------------- document construction ----------------
def set_font(run, name, size, color=BLACK, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)

def style_para(p, name=YAHEI, size=9.5, color=BLACK, bold=False,
               align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=5, line=1.50,
               left_indent=0):
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before); pf.space_after = Pt(after)
    pf.line_spacing = line
    pf.left_indent = Cm(left_indent)
    return p

def no_borders(tbl):
    tblPr = tbl._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), 'nil'); el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0'); el.set(qn('w:color'), 'auto')
        borders.append(el)
    tblPr.append(borders)

def set_grid(tbl, widths_cm):
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), str(int(sum(widths_cm) * 567))); tblW.set(qn('w:type'), 'dxa')
    tblPr.append(tblW)
    grid = tbl._tbl.find(qn('w:tblGrid'))
    if grid is not None:
        tbl._tbl.remove(grid)
    grid = OxmlElement('w:tblGrid')
    for w in widths_cm:
        gc = OxmlElement('w:gridCol'); gc.set(qn('w:w'), str(int(w * 567)))
        grid.append(gc)
    tbl._tbl.insert(list(tbl._tbl).index(tblPr) + 1, grid)
    for row in tbl.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)

def cell_margins(cell, top=0, bottom=0, left=0, right=0):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement('w:tcMar')
    for tag, val in (('top', top), ('bottom', bottom), ('left', left), ('right', right)):
        el = OxmlElement(f'w:{tag}')
        el.set(qn('w:w'), str(val)); el.set(qn('w:type'), 'dxa')
        mar.append(el)
    tcPr.append(mar)

def build(paras, kinds, pages, opts, tune):
    """Assemble the output document. tune carries the adjustable values:
    pre_title, post_title, page_spacers {page_index: pt}."""
    title = paras[0]
    title_size = opts.title_size
    if len(title) >= 8:
        cut = (len(title) + 1) // 2
        title_lines = [title[:cut], title[cut:]]
    else:
        title_lines = [title]
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(1.9), Cm(1.9)
    sec.left_margin, sec.right_margin = Cm(2.0), Cm(2.0)

    def title_runs(p, text):
        for ch in text:
            run = p.add_run(ch)
            set_font(run, HEI, title_size,
                     RED if ch in opts.red_chars else BLACK, bold=True)

    sp0 = doc.add_paragraph()
    style_para(sp0, size=2, before=tune['pre_title'], after=10, line=1.0)
    for li, line_text in enumerate(title_lines):
        p = doc.add_paragraph()
        style_para(p, name=HEI, size=title_size, bold=True,
                   after=2 if li == 0 else 0, line=1.12,
                   left_indent=1.6 if li == 1 else 0)
        title_runs(p, line_text)
    _sp = doc.add_paragraph()
    style_para(_sp, size=1, before=tune['post_title'], after=0, line=1.0)
    sp = doc.add_paragraph()
    style_para(sp, size=2, after=8, line=1.0)

    def add_quote_table(cell, text):
        t = cell.add_table(1, 1)
        t.autofit = False
        tblPr = t._tbl.tblPr
        borders = OxmlElement('w:tblBorders')
        for edge, val, sz, col in (('top', 'nil', '0', 'auto'),
                                   ('left', 'single', '20', 'E2001A'),
                                   ('bottom', 'nil', '0', 'auto'),
                                   ('right', 'nil', '0', 'auto'),
                                   ('insideH', 'nil', '0', 'auto'),
                                   ('insideV', 'nil', '0', 'auto')):
            el = OxmlElement(f'w:{edge}')
            el.set(qn('w:val'), val); el.set(qn('w:sz'), sz)
            el.set(qn('w:space'), '0'); el.set(qn('w:color'), col)
            borders.append(el)
        tblPr.append(borders)
        set_grid(t, [7.9])
        c = t.rows[0].cells[0]
        cell_margins(c, top=0, bottom=0, left=200, right=0)
        p = c.paragraphs[0]
        style_para(p, before=0, after=0, line=1.0)
        run = p.add_run(text)
        set_font(run, YAHEI, 9.5, BLACK)

    def fill_cell(cell, items):
        first = True
        for idx, text in items:
            kind = kinds[idx]
            if kind == 'quote':
                if first and len(cell.paragraphs) == 1 and not cell.paragraphs[0].text:
                    cell._tc.remove(cell.paragraphs[0]._p)
                first = False
                add_quote_table(cell, text)
                continue
            p = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            if kind == 'heading':
                style_para(p, name=HEI, size=13, bold=True, before=13, after=7, line=1.25)
            elif kind == 'label':
                style_para(p, size=9.5, bold=True, before=6, after=3, line=1.4)
            elif kind == 'attrib':
                style_para(p, size=8.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=8, line=1.3)
            elif kind == 'sign':
                style_para(p, size=9.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=0, after=2, line=1.3)
            else:
                style_para(p)
            run = p.add_run(text)
            if kind == 'heading':
                set_font(run, HEI, 13, BLACK, bold=True)
            elif kind == 'label':
                set_font(run, YAHEI, 9.5, BLACK, bold=True)
            elif kind == 'attrib':
                set_font(run, YAHEI, 8.5, BLACK)
            else:
                set_font(run, YAHEI, 9.5, BLACK)

    def make_body_table(left_items, right_items):
        t = doc.add_table(rows=1, cols=2)
        t.autofit = False
        no_borders(t)
        set_grid(t, [8.5, 8.5])
        _b = t._tbl.tblPr.find(qn('w:tblBorders'))
        _iv = _b.find(qn('w:insideV'))
        _iv.set(qn('w:val'), 'single'); _iv.set(qn('w:sz'), '4')
        _iv.set(qn('w:space'), '0'); _iv.set(qn('w:color'), '111111')
        cl, cr = t.rows[0].cells
        cell_margins(cl, left=0, right=340)
        cell_margins(cr, left=340, right=0)
        fill_cell(cl, left_items)
        fill_cell(cr, right_items)
        return t

    for pi, (left_items, right_items) in enumerate(pages):
        if pi > 0:
            doc.add_section(WD_SECTION.NEW_PAGE)
            _spg = doc.add_paragraph()
            style_para(_spg, size=1,
                       before=tune['page_spacers'].get(pi, 50),
                       after=0, line=1.0)
        make_body_table(left_items, right_items)

    total_pages = len(pages)

    def set_static_page_number(par, n):
        style_para(par, size=8, align=WD_ALIGN_PARAGRAPH.CENTER, after=0, line=1.0)
        run = par.add_run(str(n)); set_font(run, YAHEI, 8, BLACK)

    def build_masthead(header, page_no):
        ht = header.add_table(1, 3, Cm(17.0))
        ht.autofit = False
        set_grid(ht, [5.8, 7.4, 3.8])
        _hPr = ht._tbl.tblPr
        _hb = OxmlElement('w:tblBorders')
        for edge, val, sz in (('top', 'nil', '0'), ('left', 'nil', '0'),
                              ('bottom', 'single', '18'), ('right', 'nil', '0'),
                              ('insideH', 'nil', '0'), ('insideV', 'nil', '0')):
            el = OxmlElement(f'w:{edge}')
            el.set(qn('w:val'), val); el.set(qn('w:sz'), sz)
            el.set(qn('w:space'), '0'); el.set(qn('w:color'), '111111')
            _hb.append(el)
        _hPr.append(_hb)
        for ci in range(3):
            cell_margins(ht.cell(0, ci), top=0, bottom=30, left=0, right=0)
        lp = ht.cell(0, 0).paragraphs[0]
        style_para(lp, size=9, bold=True, after=0, line=1.0)
        r = lp.add_run(opts.masthead_left); set_font(r, YAHEI, 9, BLACK, bold=True)
        mp2 = ht.cell(0, 1).paragraphs[0]
        style_para(mp2, size=9, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=0, line=1.0)
        r = mp2.add_run(opts.masthead_mid); set_font(r, YAHEI, 9, BLACK, bold=True)
        rp2 = ht.cell(0, 2).paragraphs[0]
        style_para(rp2, size=8, align=WD_ALIGN_PARAGRAPH.RIGHT, after=0, line=1.0)
        r = rp2.add_run(f"第 {page_no} / {total_pages} 页 共 {total_pages} 页")
        set_font(r, YAHEI, 8, BLACK)

    for si, section in enumerate(doc.sections):
        section.page_width, section.page_height = Cm(21.0), Cm(29.7)
        section.top_margin, section.bottom_margin = Cm(1.9), Cm(1.9)
        section.left_margin, section.right_margin = Cm(2.0), Cm(2.0)
        section.header_distance = Cm(1.0)
        section.footer_distance = Cm(1.27)
        if si > 0:
            section.header.is_linked_to_previous = False
            section.footer.is_linked_to_previous = False
        build_masthead(section.header, si + 1)
        fp = section.footer.paragraphs[0]
        set_static_page_number(fp, si + 1)
        if si == len(doc.sections) - 1:
            pPr = fp._p.get_or_add_pPr()
            bd = OxmlElement('w:pBdr')
            bt = OxmlElement('w:bottom')
            bt.set(qn('w:val'), 'single'); bt.set(qn('w:sz'), '18')
            bt.set(qn('w:space'), '6'); bt.set(qn('w:color'), '111111')
            bd.append(bt); pPr.append(bd)
    # closing rule mirrors the masthead rule about the page axis:
    # masthead rule sits 57.5pt below the top edge, so the last footer
    # is raised until its rule sits 57.5pt above the bottom edge.
    doc.sections[-1].footer_distance = Pt(57)
    normalize_tables(doc)
    return doc

TBLPR_ORDER = ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual',
               'tblStyleRowBandSize', 'tblStyleColBandSize', 'tblW',
               'jc', 'tblCellSpacing', 'tblInd', 'tblBorders',
               'shd', 'tblLayout', 'tblCellMar', 'tblLook']

def normalize_tables(doc):
    """Every table: single tblW (= grid sum), tblInd 0, explicit zero
    tblCellMar, fixed layout, tblPr children in schema order. Without
    this, renderers shift tables 0.19cm left of the margin."""
    from docx.table import Table as _Tbl
    def _get_or_add(tblPr, tag):
        el = tblPr.find(qn('w:' + tag))
        if el is None:
            el = OxmlElement('w:' + tag); tblPr.append(el)
        return el
    def norm(tbl_obj):
        tbl = tbl_obj._tbl
        tblPr = tbl.tblPr
        grid = tbl.find(qn('w:tblGrid'))
        total = sum(int(gc.get(qn('w:w'))) for gc in grid.findall(qn('w:gridCol')))
        tblWs = tblPr.findall(qn('w:tblW'))
        for extra in tblWs[1:]:
            tblPr.remove(extra)
        tblW = _get_or_add(tblPr, 'tblW')
        tblW.set(qn('w:w'), str(total)); tblW.set(qn('w:type'), 'dxa')
        ind = _get_or_add(tblPr, 'tblInd')
        ind.set(qn('w:w'), '0'); ind.set(qn('w:type'), 'dxa')
        lay = _get_or_add(tblPr, 'tblLayout')
        lay.set(qn('w:type'), 'fixed')
        cm = _get_or_add(tblPr, 'tblCellMar')
        for child in list(cm):
            cm.remove(child)
        for tag in ('top', 'left', 'bottom', 'right'):
            el = OxmlElement('w:' + tag)
            el.set(qn('w:w'), '0'); el.set(qn('w:type'), 'dxa')
            cm.append(el)
        def key(el):
            name = el.tag.split('}')[1]
            return TBLPR_ORDER.index(name) if name in TBLPR_ORDER else len(TBLPR_ORDER)
        for el in sorted(list(tblPr), key=key):
            tblPr.append(el)
    for el in doc.element.body.iter(qn('w:tbl')):
        norm(_Tbl(el, doc))
    for section in doc.sections:
        for el in section.header._element.iter(qn('w:tbl')):
            norm(_Tbl(el, doc))

# ---------------- measure (LibreOffice render) ----------------
def render_pdf(docx_path, tmpdir):
    subprocess.run([SOFFICE, '--headless', '--convert-to', 'pdf',
                    docx_path, '--outdir', tmpdir],
                   check=True, capture_output=True, timeout=300)
    base = os.path.splitext(os.path.basename(docx_path))[0] + '.pdf'
    return os.path.join(tmpdir, base)

def pdf_pages(pdf):
    out = subprocess.run([PDFINFO, pdf], capture_output=True, text=True).stdout
    m = re.search(r'Pages:\s+(\d+)', out)
    return int(m.group(1)) if m else 0

def page_words(pdf, page):
    out = subprocess.run([PDFTOTEXT, '-f', str(page), '-l', str(page),
                          '-bbox', pdf, '-'], capture_output=True, text=True).stdout
    words = []
    for m in re.finditer(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]*)</word>', out):
        words.append((float(m.group(1)), float(m.group(2)),
                      float(m.group(3)), float(m.group(4)), m.group(5)))
    return words

def measure(pdf, title_size):
    """Per page: (top, bottom) of body content; page 1 also the title
    gaps. Header/footer zones are excluded by the y window."""
    n = pdf_pages(pdf)
    spans = []
    title_gaps = None
    for p in range(1, n + 1):
        words = page_words(pdf, p)
        body = [(y0, y1) for x0, y0, x1, y1, t in words if 70 < y0 < 780]
        if not body:
            spans.append(None); continue
        spans.append((min(a for a, b in body), max(b for a, b in body)))
        if p == 1:
            big = [(y0, y1) for x0, y0, x1, y1, t in words
                   if y1 - y0 > title_size * 0.6]
            if big:
                t_top = min(a for a, b in big); t_bot = max(b for a, b in big)
                below = [(y0, y1) for x0, y0, x1, y1, t in words
                         if y1 - y0 <= title_size * 0.6 and y0 > t_bot]
                if below:
                    c_top = min(a for a, b in below)
                    title_gaps = (t_top - 57.5, c_top - t_bot)
    return spans, title_gaps

# ---------------- date & weather lookup ----------------
KNOWN_PLACES = {
    '北京市朝阳区': (39.921, 116.443),
    '北京市': (39.904, 116.407), '北京': (39.904, 116.407),
    '南京市': (32.060, 118.797), '南京': (32.060, 118.797),
    '上海市': (31.230, 121.474), '上海': (31.230, 121.474),
    '广州市': (23.129, 113.264), '深圳市': (22.543, 114.057),
    '杭州市': (30.274, 120.155), '成都市': (30.572, 104.066),
    '武汉市': (30.593, 114.305), '西安市': (34.342, 108.940),
}
WMO_ZH = {0: '晴', 1: '晴', 2: '多云', 3: '阴', 45: '雾', 48: '雾',
          51: '小雨', 53: '小雨', 55: '小雨', 56: '冻雨', 57: '冻雨',
          61: '小雨', 63: '中雨', 65: '大雨', 66: '冻雨', 67: '冻雨',
          71: '小雪', 73: '中雪', 75: '大雪', 77: '小雪',
          80: '阵雨', 81: '阵雨', 82: '暴雨', 85: '阵雪', 86: '阵雪',
          95: '雷阵雨', 96: '雷阵雨', 99: '雷阵雨'}

def _get_json(url, attempts=2):
    last = None
    for i in range(attempts):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'swiss-docx/1.0'})
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.load(r)
        except Exception as e:
            last = e
            if i + 1 < attempts:
                time.sleep(2)
    raise last

def _modal_code(codes):
    codes = [c for c in codes if c is not None]
    if not codes:
        return None
    return max(set(codes), key=codes.count)

def weather_phrase(hourly_codes, tmax, tmin):
    """Day (08-19h) vs night (20-07h) dominant conditions, in the
    masthead's own form: 晴转多云 · 6～17℃."""
    if not hourly_codes or len(hourly_codes) < 24:
        return None
    day = _modal_code(hourly_codes[8:20])
    night = _modal_code(hourly_codes[20:24] + hourly_codes[0:8])
    if day is None or night is None:
        return None
    a, b = WMO_ZH.get(day, ''), WMO_ZH.get(night, '')
    if not a or not b:
        return None
    phrase = a if a == b else f"{a}转{b}"
    if tmax is None or tmin is None:
        return phrase
    return f"{phrase} · {round(tmin)}～{round(tmax)}℃"

def fetch_weather(date, location):
    """Returns (weather_text, source) or (None, reason). Sources:
    Open-Meteo archive API, then the forecast API (which also serves
    recent past days). Coordinates from the built-in table, else the
    Open-Meteo geocoder."""
    coords = KNOWN_PLACES.get(location)
    if coords is None:
        try:
            q = urllib.parse.quote(location)
            g = _get_json(f"https://geocoding-api.open-meteo.com/v1/search"
                          f"?name={q}&count=1&language=zh&format=json", attempts=1)
            res = (g.get('results') or [None])[0]
            if res:
                coords = (res['latitude'], res['longitude'])
        except Exception:
            coords = None
    if coords is None:
        return None, f"no coordinates for {location}"
    lat, lon = coords
    d = date.isoformat()
    params = (f"latitude={lat}&longitude={lon}&start_date={d}&end_date={d}"
              f"&hourly=weather_code&daily=temperature_2m_max,temperature_2m_min"
              f"&timezone=Asia%2FShanghai")
    last_err = None
    bases = ("https://archive-api.open-meteo.com/v1/archive",
             "https://api.open-meteo.com/v1/forecast")
    if date >= datetime.date.today():
        bases = bases[::-1]  # live dates: the forecast API is the fresh source
    for base in bases:
        try:
            data = _get_json(f"{base}?{params}")
            codes = (data.get('hourly') or {}).get('weather_code') or []
            daily = data.get('daily') or {}
            tmax = (daily.get('temperature_2m_max') or [None])[0]
            tmin = (daily.get('temperature_2m_min') or [None])[0]
            text = weather_phrase(codes, tmax, tmin)
            if text:
                return text, f"Open-Meteo ({base.split('/')[2]})"
            last_err = "empty weather data"
        except Exception as e:
            last_err = str(e)
    return None, last_err or "lookup failed"

# ---------------- one article ----------------
WEEKDAYS = ['星期一', '星期二', '星期三', '星期四', '星期五', '星期六', '星期日']

def typeset(src_path, out_path, opts):
    src = Document(src_path)
    if len(src.sections) > 1 or len(src.tables) > 0 or \
            any(s.header.tables for s in src.sections):
        raise ValueError("input already looks typeset (multiple sections, "
                         "body tables, or a masthead header) — refusing to "
                         "re-typeset a finished file; feed the original "
                         "single-column manuscript instead")
    paras = [p.text for p in src.paragraphs if p.text.strip()]
    if len(paras) < 2:
        raise ValueError("article has fewer than 2 non-empty paragraphs")
    kinds, date_idx = classify(paras)
    if opts.report_classify:
        print("   classification:")
        for i, t in enumerate(paras):
            print(f"     [{i}] {kinds[i]:8s} {len(t):4d} chars  {t[:18]}")
    items = [(i, paras[i]) for i in range(len(paras))
             if kinds[i] not in ('title', 'dateline')]
    # masthead strings: the date is the production date (today, in
    # real time) unless --date deliberately overrides it; the
    # article's own date line leaves the body as before and its date
    # survives in the sign-off. Weather is fetched for the masthead
    # date and the location unless overridden or disabled.
    notes = []
    date = opts.date or datetime.date.today()
    if date_idx is not None:
        m = DATE_LINE_RE.match(paras[date_idx].strip())
        article_date = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        if article_date != date:
            notes.append(f"masthead date is the production date {date}; "
                         f"the article's own date is {article_date} (kept in its sign-off)")
    opts.masthead_left = f"{date.year}年{date.month}月{date.day}日 {WEEKDAYS[date.weekday()]}"
    weather = opts.weather
    if weather is None and not opts.no_weather:
        weather, source = fetch_weather(date, opts.location)
        if weather:
            notes.append(f"weather fetched: {weather} ({source}, {opts.location}, {date}; "
                         "gridded model data, not a station record)")
        else:
            notes.append(f"weather NOT fetched ({source}); masthead carries the "
                         "location only — agent: look the weather up and rerun "
                         "with --weather")
    opts.masthead_mid = opts.location + (f" · {weather}" if weather else "")
    # packing, with a pagination feedback loop: the height model is
    # calibrated on the reference article, so when a render overflows
    # the packed pages, shrink the budgets and repack (max 3 attempts)
    title_lines = 2 if len(paras[0]) >= 8 else 1
    p1_budget = COL_BUDGET - title_lines * opts.title_size * 1.12
    can_tune = (not opts.no_tune and SOFFICE and PDFTOTEXT and PDFINFO)
    scale = 1.0
    pages = pack(items, kinds, p1_budget)
    tune = {'pre_title': 48, 'post_title': 28,
            'page_spacers': {pi: 50 for pi in range(1, len(pages))}}
    doc = build(paras, kinds, pages, opts, tune)
    doc.save(out_path)
    if can_tune:
        with tempfile.TemporaryDirectory() as td:
            for _attempt in range(3):
                pdf = render_pdf(out_path, td)
                rendered = pdf_pages(pdf)
                if rendered == len(pages):
                    break
                if rendered < len(pages):
                    notes.append(f"render shows {rendered} pages, model packed {len(pages)}; "
                                 "kept the model pagination (underfilled, safe)")
                    break
                scale *= 0.93
                pages = pack(items, kinds, p1_budget * scale, COL_BUDGET * scale)
                tune = {'pre_title': 48, 'post_title': 28,
                        'page_spacers': {pi: 50 for pi in range(1, len(pages))}}
                doc = build(paras, kinds, pages, opts, tune)
                doc.save(out_path)
            else:
                notes.append("pagination did not converge; kept the last build")
            # spacer tuning rounds (whitespace split + title centring)
            for _round in range(2):
                pdf = render_pdf(out_path, td)
                if pdf_pages(pdf) != len(pages):
                    break
                spans, title_gaps = measure(pdf, opts.title_size)
                changed = False
                # pages 2+: whitespace split 2:1 top:bottom
                for pi in range(1, len(pages)):
                    if spans[pi] is None:
                        continue
                    top, bot = spans[pi]
                    top_ws = top - 76.0
                    bot_ws = 788.0 - bot
                    target_top = 2.0 / 3.0 * (top_ws + bot_ws)
                    delta = round(target_top - top_ws)
                    if abs(delta) >= 4:
                        cur = tune['page_spacers'].get(pi, 50)
                        tune['page_spacers'][pi] = max(4, min(200, cur + delta))
                        changed = True
                # page 1: equal whitespace above and below the title
                if title_gaps is not None:
                    above, below = title_gaps
                    shift = round((below - above) / 2)
                    if abs(shift) >= 3:
                        tune['pre_title'] = max(0, tune['pre_title'] + shift)
                        tune['post_title'] = max(4, tune['post_title'] - shift)
                        changed = True
                if not changed:
                    break
                doc = build(paras, kinds, pages, opts, tune)
                doc.save(out_path)
    elif not opts.no_tune:
        notes.append("LibreOffice/poppler not found (PATH or the usual "
                     "Windows install folder): built from calibrated "
                     "defaults without the measure-and-adjust passes; "
                     "deliverable, but the 2:1 whitespace split and the "
                     "title centring are unverified for this build")
    return len(pages), notes

def main(argv=None):
    ap = argparse.ArgumentParser(description="Swiss-style Word typesetting")
    ap.add_argument('inputs', nargs='*', help="input .docx files")
    ap.add_argument('--dir', help="folder of .docx files to convert")
    ap.add_argument('--outdir', help="output folder (default: beside each input)")
    ap.add_argument('--suffix', default='_瑞士风格双栏版')
    ap.add_argument('--title-size', type=int, default=40)
    ap.add_argument('--red-chars', default='',
                    help="title characters in red, e.g. 甲,乙")
    ap.add_argument('--date', help="masthead date YYYY-MM-DD")
    ap.add_argument('--location', default='北京市朝阳区')
    ap.add_argument('--weather', default=None,
                    help="masthead weather override; default: auto-fetch")
    ap.add_argument('--no-weather', action='store_true')
    ap.add_argument('--no-tune', action='store_true')
    ap.add_argument('--force', action='store_true',
                    help="overwrite an existing output file")
    ap.add_argument('--dry-run', action='store_true',
                    help="list what would be converted and stop")
    ap.add_argument('--report-classify', action='store_true',
                    help="print the paragraph classification table")
    opts = ap.parse_args(argv)
    opts.red_chars = set(re.sub(r'[,，、\s]', '', opts.red_chars))
    if opts.date:
        opts.date = datetime.date.fromisoformat(opts.date)
    files = list(opts.inputs)
    if opts.dir:
        files += sorted(os.path.join(opts.dir, f) for f in os.listdir(opts.dir)
                        if f.lower().endswith('.docx') and not f.startswith('~$'))
    if not files:
        ap.error("no input files")
    if opts.dry_run:
        for src_path in files:
            stem = os.path.splitext(os.path.basename(src_path))[0]
            outdir = opts.outdir or os.path.dirname(os.path.abspath(src_path))
            print(f"WOULD CONVERT {src_path} -> "
                  f"{os.path.join(outdir, stem + opts.suffix + '.docx')}")
        return 0
    failed = 0
    for src_path in files:
        stem = os.path.splitext(os.path.basename(src_path))[0]
        outdir = opts.outdir or os.path.dirname(os.path.abspath(src_path))
        os.makedirs(outdir, exist_ok=True)
        out_path = os.path.join(outdir, stem + opts.suffix + '.docx')
        if os.path.exists(out_path) and not opts.force:
            print(f"SKIP {src_path}: output exists ({out_path}); "
                  "pass --force to overwrite")
            continue
        try:
            npages, notes = typeset(src_path, out_path, opts)
            print(f"OK {src_path} -> {out_path} ({npages} pages)")
            for note in notes:
                print(f"   note: {note}")
        except Exception as e:
            failed += 1
            print(f"FAIL {src_path}: {e}")
    return 1 if failed else 0

if __name__ == '__main__':
    sys.exit(main())
