#!/usr/bin/env python3
"""Verify a Swiss-style build: text verbatim, structure sound.

Usage: python3 verify_docx.py SOURCE.docx OUTPUT.docx
Prints one line per check with its measured values, then PASS/FAIL.
Exits 0 only when every check holds. Needs python-docx only.
"""
import re, sys
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

DATE_LINE_RE = re.compile(r'^\d{4}[.年/-]\d{1,2}[.月/-]\d{1,2}日?$')

def body_texts(doc):
    """All body texts in document order, descending into tables."""
    out = []
    def walk_cell(cell):
        for child in cell._tc.iterchildren():
            if child.tag == qn('w:p'):
                out.append(Paragraph(child, doc).text)
            elif child.tag == qn('w:tbl'):
                t = Table(child, doc)
                for row in t.rows:
                    for c in row.cells:
                        walk_cell(c)
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}p'):
            out.append(Paragraph(child, doc).text)
        elif child.tag.endswith('}tbl'):
            t = Table(child, doc)
            for row in t.rows:
                for cell in row.cells:
                    walk_cell(cell)
    return out

def body_tables(doc):
    tables = []
    for child in doc.element.body.iterchildren():
        if child.tag.endswith('}tbl'):
            tables.append(Table(child, doc))
    return tables

def main():
    src_path, out_path = sys.argv[1], sys.argv[2]
    src = Document(src_path)
    doc = Document(out_path)
    checks = []  # (ok, label, detail)

    # 1. text verbatim (date line moves into the masthead; title may be
    #    split into two lines — both are concatenations, so compare joins)
    paras = [p.text for p in src.paragraphs if p.text.strip()]
    expected = "".join(t for i, t in enumerate(paras)
                       if not (i == 1 and DATE_LINE_RE.match(t.strip())))
    got = "".join(t for t in body_texts(doc) if t.strip())
    checks.append((got == expected, "text verbatim",
                   f"source {len(expected)} chars vs output {len(got)} chars"))

    # 2. one section per page-table, each with its own header and footer
    tables = body_tables(doc)
    total = len(doc.sections)
    checks.append((total == len(tables), "one section per page table",
                   f"{total} sections, {len(tables)} page tables"))
    unlinked = all(not (s.header.is_linked_to_previous or s.footer.is_linked_to_previous)
                   for s in doc.sections[1:])
    checks.append((unlinked, "headers/footers unlinked (sections 2+)",
                   f"{total - 1} later sections checked"))
    counts_ok, numbers_ok, footers = True, True, []
    for si, section in enumerate(doc.sections):
        htext = "".join(p.text for p in section.header.paragraphs)
        for t in section.header.tables:
            for row in t.rows:
                for c in row.cells:
                    htext += "".join(p.text for p in c.paragraphs)
        if f"第 {si + 1} / {total} 页" not in htext:
            counts_ok = False
        ftext = "".join(p.text for p in section.footer.paragraphs)
        footers.append(ftext.strip())
        if ftext.strip() != str(si + 1):
            numbers_ok = False
    checks.append((counts_ok, "masthead static page count on every page",
                   f"expecting 第 n / {total} 页 on all {total} pages"))
    checks.append((numbers_ok, "footer static page numbers",
                   f"footers read: {footers}"))
    fp = doc.sections[-1].footer.paragraphs[0]
    pPr = fp._p.find(qn('w:pPr'))
    bd = pPr.find(qn('w:pBdr')) if pPr is not None else None
    bt = bd.find(qn('w:bottom')) if bd is not None else None
    rule_ok = bt is not None and bt.get(qn('w:val')) == 'single'
    checks.append((rule_ok, "closing rule below the last page number",
                   f"bottom border sz={bt.get(qn('w:sz')) if bt is not None else '—'}, "
                   f"last footer_distance={doc.sections[-1].footer_distance.pt:.0f}pt"))

    # 3. no page-number fields anywhere (static text only)
    import zipfile
    field_parts = []
    with zipfile.ZipFile(out_path) as z:
        for name in z.namelist():
            if name.startswith('word/') and name.endswith('.xml'):
                xml = z.read(name).decode('utf-8', 'ignore')
                if 'instrText' in xml or 'fldSimple' in xml:
                    field_parts.append(name)
    checks.append((not field_parts, "no fields anywhere",
                   f"field parts: {field_parts if field_parts else 'none'}"))

    # 4. every table normalized (zero cell margins keep it centred)
    n_tables, bad = 0, []
    for el in doc.element.body.iter(qn('w:tbl')):
        n_tables += 1
        tblPr = el.find(qn('w:tblPr'))
        cm = tblPr.find(qn('w:tblCellMar')) if tblPr is not None else None
        if cm is None or len(tblPr.findall(qn('w:tblW'))) != 1:
            bad.append(n_tables)
    checks.append((not bad, "all tables normalised (tblCellMar, single tblW)",
                   f"{n_tables} tables, bad: {bad if bad else 'none'}"))

    # 5. no attribution starts a column (it would be separated from
    #    its quotation, which ended the previous column)
    bad_cols = []
    for ti, t in enumerate(tables):
        for ci, cell in enumerate(t.rows[0].cells):
            first_text = None
            for child in cell._tc.iterchildren():
                if child.tag == qn('w:p'):
                    txt = Paragraph(child, doc).text
                    if txt.strip():
                        first_text = txt
                        break
                elif child.tag == qn('w:tbl'):
                    break
            if first_text and first_text.startswith('——'):
                bad_cols.append(f"page {ti + 1} col {ci + 1}")
    checks.append((not bad_cols, "no column starts with an attribution",
                   f"violations: {bad_cols if bad_cols else 'none'}"))

    failed = 0
    for ok, label, detail in checks:
        print(f"[{'ok' if ok else 'FAIL'}] {label} — {detail}")
        failed += 0 if ok else 1
    if failed:
        print(f"FAIL ({failed} of {len(checks)} checks)")
        return 1
    print(f"PASS ({total} pages, {len(checks)} checks, text verbatim, structure sound)")
    return 0

if __name__ == '__main__':
    sys.exit(main())
