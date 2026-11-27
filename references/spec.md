# Swiss Style Parameter Sheet

Every value below is measured from, or calibrated against, a five-page
A4 reference build made with this pipeline from a ~4,300-character
Chinese essay (that manuscript is not shipped; `examples/` holds a
generated sample of the same construction). Colours: black `111111`,
red `E2001A`, white page, no other colours anywhere. Red appears only on quotation bars and on the
title characters named by `--red-chars`.

## Page and sections

- A4 (21.0 × 29.7 cm), margins: top/bottom 1.9 cm, left/right 2.0 cm.
- One section per page (section break = new page), so every page owns a
  real header and footer part. Headers/footers of sections 2+ are
  unlinked. No real Word columns anywhere: each page's two columns are
  one borderless 2-column table.
- Header distance 1.0 cm; footer distance 1.27 cm, except the last
  section at 57 pt (see Closing rule).
- Page numbers are static plain text, in the masthead (right cell) and
  in the footer (centred, 8 pt). Never use PAGE/NUMPAGES fields: a
  reader that does not refresh fields shows the cached "1" on every
  page, and a linked header can vanish on the last page.

## Masthead (in every page's header)

- 3-cell table, widths 5.8 / 7.4 / 3.8 cm; bottom border single, sz 18,
  black — this is the page's top rule. Cell margins: bottom 30 twips,
  others 0.
- Left cell: `YYYY年M月D日 星期X`, 9 pt bold. The weekday is computed
  from the date, never typed by hand.
- Centre cell: location, plus ` · ` + weather when supplied, 9 pt bold,
  centred. Default location: 北京市朝阳区.
- Right cell: `第 n / N 页 共 N 页`, 8 pt, right-aligned, with that
  page's own n as literal text.
- Date resolution: the masthead date is the production date (today,
  in real time); `--date` exists only for deliberate backdating. The
  article's own date line still leaves the body, and its date survives
  in the sign-off.
  Weather resolution: `--weather`, else an automatic Open-Meteo lookup
  for that date at the location (daytime vs nighttime dominant
  condition, daily low～high), else omitted with a printed note; the
  calling agent then supplies it from its own lookup (see SKILL.md).
  Weather is data, never a guess: an omitted weather with a note beats
  an invented one.

## Title (page 1, in the body)

- SimHei bold, default 40 pt, line spacing 1.12.
- Titles of 8+ characters split into two staggered lines: first line
  ceil(len/2) characters flush left, second line indented 1.6 cm.
  Shorter titles stay on one line.
- Characters named by `--red-chars` print red, all others black.
- Whitespace above the title (masthead rule → first title line) equals
  whitespace below it (last title line → columns). Reference: 71 / 72 pt.
  The tuner trades the pre-title spacer against the post-title spacer
  (defaults 48 / 28 pt) until the two gaps match.

## Body

- One 2-column table per page: columns 8.5 + 8.5 cm; the inside
  vertical border is single, sz 4 (0.5 pt), black; all other borders
  nil. Cell side margins: 340 twips facing the gutter, 0 at the outer
  edges.
- Every table is normalised before saving: a single `tblW` equal to the
  grid sum, `tblInd` 0, an explicit all-zero `tblCellMar`, fixed
  layout, `tblPr` children in schema order. Without this, renderers
  shift every table 0.19 cm left of the margin.
- Body text: Microsoft YaHei 9.5 pt, line spacing 1.50, 5 pt after.
- Headings: SimHei bold 13 pt, 13 pt before, 7 pt after, line 1.25.
- Labels: YaHei bold 9.5 pt, 6 pt before, 3 pt after, line 1.4.
- Attributions: YaHei 8.5 pt, right-aligned, 8 pt after, line 1.3.
- Sign-off lines (date, author): YaHei 9.5 pt, right-aligned, 2 pt
  after, line 1.3. The slogan is ordinary body text — never bolded,
  never centred, never enlarged.

## Quotations

- Each quotation (or split piece) is a single-cell table, 7.9 cm wide.
  The red bar is the cell's own left border: single, sz 20 (2.5 pt),
  `E2001A`. The text gap is the cell's left margin, 200 twips
  (≈ 1 character). Cell top/bottom margins are 0. Text: YaHei 9.5 pt,
  line spacing 1.0.
- The bar must sit flush with the quotation text. Line spacing 1.0 is
  what makes it so: at 1.35 the cell border overhangs the text block
  by roughly half a line's leading at each end in Word/WPS. Measured on
  a two-line quotation: 1.5 pt above and 2.1 pt below the text at 1.0,
  against 2.0 pt and 7.6 pt at 1.35.

## Whitespace

- Every page's slack is split 2:1 — two thirds above the columns, one
  third at the page bottom — by a spacer paragraph at the top of pages
  2+ (default 50 pt, then tuned), and on page 1 by the title spacers.
- Tuning loop (needs LibreOffice + poppler, or Word + PyMuPDF via
  `scripts/typeset_word.py`): render, measure each page's content span
  from the PDF word boxes, set each page spacer so the measured top
  share is 2/3 of that page's total slack; equalise the title gaps;
  rebuild. At most 2 tuning rounds.

## Packing model

- Heights are model points: body line = 14.7; body ceil(chars/23)
  lines; quotations ceil(chars/20) lines at the 1.0-spacing line cost
  11.4, + 24 overhead; headings ceil(chars/16) × 16.3 + 20; labels
  22.3; attributions 19.1; sign-off 15.
- Column budget 430 model points (~850 characters per page at the
  default sizes, i.e. a 4,300-character article makes 5 pages); page 1
  budget = 430 − title lines × title size × 1.12.
- Fill order: page 1 left, page 1 right, page 2 left, … A paragraph
  that does not fit may split at a sentence boundary (。！？；”) when
  at least 40 characters fit; headings, labels, attributions and
  sign-off lines never split.
- An attribution never separates from its quotation: if it does not
  fit at a column's end, the quotation (or its tail piece) moves with
  it to the next column.
- Pagination feedback: if the render has more pages than the model
  packed, multiply both budgets by 0.93 and repack (at most 3
  attempts). If the render has fewer, keep the model pagination and
  report it.

## Classification (input side)

- Paragraph 1 is the title. A dotted date line (`2026.11.23`) directly
  after it is the date line: it leaves the body and becomes the
  masthead date.
- Headings start with a Chinese numeral + 、, or with 第X章 / 第X节.
- Labels are standalone paragraphs of at most 12 characters ending in
  ： or :.
- Quotations are found by quote-depth counting over “”: a paragraph
  that opens “ and does not close it starts a block that runs until
  the depth returns to zero; a paragraph that opens “ but closes it
  mid-paragraph, with the author's text after it, is body text; a
  block never swallows a heading, label or attribution. The slogan
  “全世界无产者，联合起来！” is body text, printed exactly as written.
- Attributions start with ——.
- A trailing `YYYY年M月D日` paragraph and a short name-like last
  paragraph (≤ 8 characters, no sentence punctuation) are the sign-off.
- Everything else is body text. Empty paragraphs are dropped (they
  carry no text).

## Delivery

- Deliver the .docx only, under a file name never sent before (the
  client caches by name). PDFs are rendered internally for measuring
  and are never attached.
- Text is verbatim: concatenating the output's body in document order
  equals the source, with only two sanctioned transformations — the
  title may split into two lines, and the date line moves into the
  masthead.
