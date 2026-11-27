---
name: swiss-docx
description: "把一篇 Word 稿排成定稿的瑞士国际排版风格（白底、黑＋红、大标题、双栏、刊头线、留白上2/3下1/3），文字逐字不改，可批量，输入 docx 输出成品 docx 时用。"
---

# Swiss Style Word Typesetting

A Word manuscript goes in, the same text comes out verbatim in the Swiss
/ International Typographic Style: A4, one section per page, a masthead
with a top rule, a big two-line title, two columns separated by a hairline,
red quotation bars, static page numbers, and every page's slack split 2:1
top to bottom. Every measured value lives in `references/spec.md`.

## Run it

```
python3 scripts/swiss_typeset.py ARTICLE.docx [MORE.docx ...] [options]
python3 scripts/swiss_typeset.py --dir FOLDER [options]
```

On Windows with Word but no LibreOffice, use the Word backend — same
options, plus `--pack-factor`:

```
python3 scripts/typeset_word.py ARTICLE.docx --pack-factor 0.80
```

Options that matter per article:

- `--red-chars 甲,乙` — title characters printed in red. When the user
  has not named any, do NOT stop to ask: build the all-black title and
  say in the delivery note which characters could go red. Never guess
  red characters for a new article.
- `--date YYYY-MM-DD` — masthead date override, for deliberate
  backdating only. Normally pass nothing: the masthead is a newspaper
  date line and always carries the production date — today, in real
  time — with the weekday computed from it. The article's own date line
  still leaves the body, and its date survives in the sign-off; when the
  two differ the script prints a note saying so. Never freeze the
  masthead to the article's writing date.
- Weather is automatic too: with no `--weather`, the script fetches that
  date's weather for the location from Open-Meteo (archive API, then
  forecast API) and prints what it used, e.g. `晴转多云 · 6～17℃`.
  `--weather TEXT` overrides with a known value; `--no-weather` leaves it out.
- When the script's note says the weather was NOT fetched (the API is
  rate-limited on some networks), look the weather up yourself and rerun
  with `--weather`. Form the string as `白天转夜间 · 低～高℃` (one word
  when both halves agree) and name the source in the delivery note.
  Never invent weather, and never ship a location-only masthead in
  silence when a lookup was possible.
- `--location` — default 北京市朝阳区.
- `--title-size` — default 40. Change only when the user asks; never
  enlarge a font on your own initiative.
- `--outdir`, `--suffix` (default `_瑞士风格双栏版`), `--no-tune`
  (skip the measure-and-adjust passes; the output then uses calibrated
  defaults and the delivery note must say so). Two roads lead to untuned
  output and they mean different things: an explicit `--no-tune` is a
  choice and prints no note; a missing LibreOffice / poppler is an
  environment gap — the script prints a note and the delivery note must
  repeat it (untuned output is deliverable, but its 2:1 whitespace split
  and title centring are unverified).

Batch runs take the same options for every file. When articles in one
batch need different dates, weather or red characters, run them in
separate invocations grouped by those values.

Guards and switches:

- The script refuses an input that already looks typeset (more than one
  section, body tables, or a masthead header): re-typesetting a finished
  file would mangle it. Feed the original single-column manuscript. A
  manuscript containing its own tables is refused for the same reason —
  the pipeline is paragraph-based.
- An existing output file is never overwritten silently: the run prints
  SKIP for it. Pass `--force` only when the user wants the same name
  replaced; for delivery, prefer a fresh `--suffix` so the name is one
  never sent before.
- `--dry-run` lists what a run (including `--dir`) would convert and stops.
- `--report-classify` prints the paragraph classification table (index,
  kind, length, opening text). Check it when a build looks wrong;
  classification follows the sheet's rules and has no manual override, so
  a misclassified paragraph means the manuscript's shape is off, not a
  switch to flip.
- Capacity at the default sizes: roughly 850 body characters per page.

## What the script does

- Classifies paragraphs (title, date line, headings, labels, quotations
  by quote-depth counting, attributions, sign-off) and packs them into
  pages and columns with the calibrated height model. An attribution is
  never separated from its quotation.
- Builds one section per page, each with its own masthead header and a
  static footer page number — no fields, no linked headers — and the
  closing rule below the last page's number, mirrored against the masthead rule.
- Renders and tunes when a measuring engine is available: pagination
  feedback (shrink budgets and repack if the render overflows), then
  spacer tuning so every page's whitespace splits 2:1 top:bottom and the
  title's upper and lower gaps are equal.

## Verify before delivering

- Run `python3 scripts/verify_docx.py SOURCE.docx OUTPUT.docx` for every
  output. Deliver only on PASS: text verbatim, one section per page
  table, unlinked headers with the static page count, static footer
  numbers, the closing rule on the last section, no fields anywhere,
  normalised tables, and no column starting with an attribution.
- Report the script's notes as run facts (a pagination note, a missing
  measuring engine, a paragraph that fell back to body text), not as
  apologies.
- Deliver the .docx only, under a file name never sent before, and state
  its full path. PDFs are internal measuring tools, never attachments.

## Bundled files

- `scripts/swiss_typeset.py` — the builder (needs python-docx; the
  tuning passes also need LibreOffice and poppler-utils).
- `scripts/typeset_word.py` — the same pipeline rendered and measured by
  Microsoft Word + PyMuPDF (needs Word, pywin32, PyMuPDF).
- `scripts/verify_docx.py` — the verifier (python-docx only).
- `references/spec.md` — the parameter sheet.
- `examples/` — a synthetic sample article and its finished layout.
