"""Regenerates the small Office fixtures used by test/fixtures.test.ts.

Requires: python-docx, openpyxl, python-pptx. All content is synthetic.
Run from the repository root: python3 test/fixtures/generate.py
"""
from pathlib import Path

from docx import Document
from openpyxl import Workbook
from pptx import Presentation

OUT = Path(__file__).parent


def make_docx() -> None:
    doc = Document()
    doc.add_paragraph("Quarterly summary")
    paragraph = doc.add_paragraph()
    paragraph.add_run("Rev")
    paragraph.add_run("enue").bold = True  # a word split across two runs
    paragraph.add_run(" grew 4 & 5 < 6, caf\u00e9.")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Item"
    table.cell(0, 1).text = "Amount"
    table.cell(1, 0).text = "Hosting"
    table.cell(1, 1).text = "120"
    doc.core_properties.author = "fixture"
    doc.core_properties.last_modified_by = "fixture"
    doc.save(OUT / "sample.docx")


def make_docx_tracked() -> None:
    """Tracked changes and an XML comment inside a paragraph, as Word writes them."""
    from copy import deepcopy

    from docx.oxml import parse_xml
    from lxml import etree

    doc = Document()
    paragraph = doc.add_paragraph()
    paragraph.add_run("Keep this. ")
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    inserted = parse_xml(f'<w:ins {ns} w:id="1" w:author="fixture" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">Added. </w:t></w:r></w:ins>')
    deleted = parse_xml(f'<w:del {ns} w:id="2" w:author="fixture" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">Removed. </w:delText></w:r><w:r><w:t>Struck.</w:t></w:r></w:del>')
    paragraph._p.append(inserted)
    paragraph._p.append(deleted)
    paragraph._p.append(etree.Comment(" <w:t>hidden in a comment</w:t> "))
    paragraph._p.append(deepcopy(parse_xml(f'<w:r {ns}><w:t>The end.</w:t></w:r>')))
    doc.core_properties.author = "fixture"
    doc.core_properties.last_modified_by = "fixture"
    doc.save(OUT / "tracked.docx")


def make_xlsx() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Ledger"
    ws.append(["Item", "Amount", "Note"])
    ws.append(["Hosting", 120.5, "paid & settled"])
    ws["D2"] = "=B2*2"
    for n in range(2, 12):  # sheet2 ... sheet11, to exercise numeric ordering
        extra = wb.create_sheet(f"S{n}")
        extra["A1"] = f"sheet-{n}"
    wb.properties.creator = "fixture"
    wb.save(OUT / "sample.xlsx")


def make_xlsx_sparse() -> None:
    """Empty cells, a skipped row and a merged range: Excel omits all three from the XML."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sparse"
    ws["A1"] = "left"
    ws["C1"] = "right"
    ws["A3"] = "row3"
    ws.merge_cells("A5:C5")
    ws["A5"] = "merged"
    ws["D5"] = "after-merge"
    wb.properties.creator = "fixture"
    wb.save(OUT / "sparse.xlsx")


def make_pptx() -> None:
    prs = Presentation()
    for title, note in (("First slide", "first note"), ("Second slide", "second note")):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = title
        slide.placeholders[1].text = "Body line one\nBody line two"
        slide.notes_slide.notes_text_frame.text = note
    prs.core_properties.author = "fixture"
    prs.core_properties.last_modified_by = "fixture"
    prs.save(OUT / "sample.pptx")


if __name__ == "__main__":
    make_docx()
    make_docx_tracked()
    make_xlsx()
    make_xlsx_sparse()
    make_pptx()
