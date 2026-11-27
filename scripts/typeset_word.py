#!/usr/bin/env python3
"""Run the same pipeline with Microsoft Word as the renderer.

swiss_typeset.py measures with LibreOffice + poppler (soffice, pdftotext,
pdfinfo). On Windows machines that only have Word, this entry point swaps
the rendering and measuring layer for Word (COM -> PDF) + PyMuPDF, and
passes every other argument straight through to swiss_typeset.

    python3 typeset_word.py ARTICLE.docx [same options as swiss_typeset.py]
                              [--pack-factor 0.80]

Why --pack-factor: the column height model is calibrated against a
LibreOffice render. Word's line metrics run taller, so a page that fills
exactly in LibreOffice can overflow by a line or two in Word — Word then
splits the table row across two pages and repeats the page header. The
factor multiplies both column budgets before packing; 0.76-0.82 is the
usual range for A4 at 9.5 pt. The tuning passes below then distribute the
remaining slack 2:1 exactly as usual.

Requirements: python-docx, pywin32, PyMuPDF, and Microsoft Word.
"""
import argparse, os, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import swiss_typeset as sw

try:
    import pymupdf
except ImportError:  # older wheels still use the fitz name
    import fitz as pymupdf
import win32com.client as win32

_WORD = None


def _word_app():
    global _WORD
    if _WORD is None:
        _WORD = win32.DispatchEx("Word.Application")
        _WORD.Visible = False
        _WORD.DisplayAlerts = 0
    return _WORD


def render_pdf(docx_path, tmpdir):
    app = _word_app()
    pdf = os.path.join(tmpdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    if os.path.exists(pdf):
        os.remove(pdf)
    doc = app.Documents.Open(os.path.abspath(docx_path), ReadOnly=False,
                             AddToRecentFiles=False, Visible=False)
    try:
        doc.ExportAsFixedFormat(OutputFileName=pdf, ExportFormat=17)  # 17 = PDF
    finally:
        doc.Close(SaveChanges=0)
    if not os.path.exists(pdf):
        raise RuntimeError("Word produced no PDF for " + docx_path)
    return pdf


def pdf_pages(pdf):
    with pymupdf.open(pdf) as d:
        return d.page_count


def page_words(pdf, page):
    """Word boxes in PDF points, origin top-left — the same shape
    measure() expects from `pdftotext -bbox`."""
    with pymupdf.open(pdf) as d:
        return [(w[0], w[1], w[2], w[3], w[4])
                for w in d[page - 1].get_text("words")]


def main(argv=None):
    ap = argparse.ArgumentParser(add_help=False)
    ap.add_argument("--pack-factor", type=float, default=1.0,
                    help="multiply both column budgets (0.76-0.82 suits Word)")
    args, rest = ap.parse_known_args(argv)

    sw.SOFFICE, sw.PDFTOTEXT, sw.PDFINFO = "WORD", "pymupdf", "pymupdf"
    sw.render_pdf, sw.pdf_pages, sw.page_words = render_pdf, pdf_pages, page_words

    if args.pack_factor != 1.0:
        orig_pack = sw.pack
        def pack(items, kinds, p1_budget, col_budget=sw.COL_BUDGET):
            f = args.pack_factor
            return orig_pack(items, kinds, p1_budget * f, col_budget * f)
        sw.pack = pack

    try:
        return sw.main(rest if rest else ["--help"])
    finally:
        if _WORD is not None:
            try:
                _WORD.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    sys.exit(main())
