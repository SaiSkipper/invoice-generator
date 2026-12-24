from __future__ import annotations

from dataclasses import replace
from decimal import Decimal
from pathlib import Path

import pytest
from docx import Document
from pypdf import PdfReader

from invoice_generator.generator import MERGED_NAME, create_invoices
from invoice_generator.models import Item
from invoice_generator.pdf import create_pdf, installed_fonts, merge_pdfs, read_invoice_pdf, small_fonts
from invoice_generator.word import DEFAULT_TEMPLATE, create_default_template, fill_template, placeholders_in, save_docx


def items_table(document) -> None:
    row = document.add_table(rows=1, cols=2).rows[0]
    row.cells[0].text, row.cells[1].text = "{{description}}", "{{amount}}"


def test_template_needs_items_table(tmp_path: Path, invoice, company):
    document = Document()
    document.add_paragraph("{{ customer_name }}")
    path = tmp_path / "t.docx"
    document.save(path)
    with pytest.raises(ValueError, match="description"):
        fill_template(invoice, company, path)


def docx_text(document) -> str:
    parts = [p.text for p in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.extend(p.text for p in cell.paragraphs)
                for inner in cell.tables:
                    parts.extend(c.text for r in inner.rows for c in r.cells)
    return "\n".join(parts)


def test_default_template_has_placeholders():
    names = placeholders_in(DEFAULT_TEMPLATE)
    assert {"invoice_number", "customer_name", "description", "amount", "total"} <= names


def test_fill_template(invoice, company):
    text = docx_text(fill_template(invoice, company))
    assert "{{" not in text
    for expected in ("INV-2026-0001", "Acme Ltd", "Logo design", "Business cards", "498.78 JOD", "VAT (16%)",
                     "IBAN JO00 TEST"):
        assert expected in text


def test_one_table_row_per_item(invoice, company):
    invoice.items.append(Item("Hosting", Decimal("12"), Decimal("5")))
    text = docx_text(fill_template(invoice, company))
    assert text.count("Hosting") == 1 and "60.00 JOD" in text


def test_placeholder_split_across_runs(tmp_path: Path, invoice, company):
    document = Document()
    paragraph = document.add_paragraph()
    for piece in ("Invoice {{ inv", "oice_num", "ber }} for {{customer_name}}"):
        paragraph.add_run(piece)
    items_table(document)
    path = tmp_path / "t.docx"
    document.save(path)
    assert fill_template(invoice, company, path).paragraphs[0].text == "Invoice INV-2026-0001 for Acme Ltd"


def test_unknown_placeholder_is_an_error(tmp_path: Path, invoice, company):
    document = Document()
    document.add_paragraph("{{ colour }}")
    items_table(document)
    path = tmp_path / "t.docx"
    document.save(path)
    with pytest.raises(ValueError, match="colour"):
        fill_template(invoice, company, path)


def test_create_default_template_copy(tmp_path: Path):
    path = create_default_template(tmp_path / "mine.docx")
    assert placeholders_in(path) == placeholders_in(DEFAULT_TEMPLATE)


def test_save_docx_name(tmp_path: Path, invoice, company):
    assert save_docx(invoice, company, tmp_path).name == "INV-2026-0001 - Acme Ltd.docx"


def test_pdf_round_trip(tmp_path: Path, invoice, company):
    path = create_pdf(invoice, company, tmp_path)
    summary = read_invoice_pdf(path)
    assert (summary.number, summary.customer, summary.total, summary.currency) == \
        ("INV-2026-0001", "Acme Ltd", Decimal("498.78"), "JOD")


def test_pdf_writes_arabic_joined_and_right_to_left(tmp_path: Path, invoice, company):
    # Without text shaping the letters come out unjoined and in reverse order (رون ىهقم).
    invoice.customer_name = "مقهى نور"
    invoice.items[0] = Item("تصميم شعار", Decimal("1"), Decimal("350"))
    path = create_pdf(invoice, company, tmp_path)
    text = PdfReader(path).pages[0].extract_text()
    assert "مقهى نور" in text and "تصميم شعار" in text, text
    summary = read_invoice_pdf(path)
    assert (summary.number, summary.customer, summary.total) == ("INV-2026-0001", "مقهى نور", Decimal("498.78"))


def test_pdf_with_many_items_spans_pages(tmp_path: Path, invoice, company):
    invoice.items = [Item(f"Item {n}", Decimal("1"), Decimal("1")) for n in range(80)]
    path = create_pdf(invoice, company, tmp_path)
    assert len(PdfReader(path).pages) >= 2
    assert read_invoice_pdf(path).total == Decimal("92.80")


def test_read_rejects_other_pdfs(tmp_path: Path):
    from fpdf import FPDF

    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("helvetica")
    pdf.cell(text="Hello")
    path = tmp_path / "other.pdf"
    pdf.output(str(path))
    with pytest.raises(ValueError, match="does not look like an invoice"):
        read_invoice_pdf(path)


def test_merge_keeps_every_page_and_bookmarks(tmp_path: Path, invoice, company):
    first = create_pdf(invoice, company, tmp_path)
    invoice.number, invoice.customer_name = "INV-2026-0002", "Beta"
    second = create_pdf(invoice, company, tmp_path)
    merged = PdfReader(merge_pdfs([first, second], tmp_path / "all.pdf"))
    assert len(merged.pages) == 2
    assert [item.title for item in merged.outline] == [first.stem, second.stem]


def test_create_invoices(tmp_path: Path, invoice, company):
    output = create_invoices([invoice], company, tmp_path, merge=True)
    assert [p.name for p in output.files] == ["INV-2026-0001 - Acme Ltd.docx", "INV-2026-0001 - Acme Ltd.pdf",
                                              MERGED_NAME]
    assert all(p.is_file() for p in output.files)


def test_create_invoices_options(tmp_path: Path, invoice, company):
    assert create_invoices([invoice], company, tmp_path, word=False).created[0].docx is None
    with pytest.raises(ValueError, match="at least one"):
        create_invoices([invoice], company, tmp_path, word=False, pdf=False)
    with pytest.raises(ValueError, match="Merging"):
        create_invoices([invoice], company, tmp_path, pdf=False, merge=True)


@pytest.mark.skipif(installed_fonts() is None, reason="needs one of the known fonts")
def test_small_fonts_print_the_same_page(tmp_path: Path, invoice, company):
    # Many invoices share fonts cut down to the characters they use: nothing may go missing or change.
    invoice.customer_name = "شركة النور لا Zażółć Ωmega"
    invoice.items.append(Item("تصميم شعار “fi ffl” AVATAR €", Decimal("2"), Decimal("12.345")))
    full = create_pdf(invoice, company, tmp_path / "full")
    with small_fonts([invoice], company) as fonts:
        assert fonts and sum(Path(name).stat().st_size for name in fonts) < 400_000
        small = create_pdf(invoice, company, tmp_path / "small", fonts)
    assert not Path(fonts[0]).exists()

    def page(path: Path) -> tuple[str, bytes]:
        first = PdfReader(path).pages[0]
        return first.extract_text(), first.get_contents().get_data()

    assert page(small)[0] == page(full)[0]
    assert page(small)[1] == page(full)[1]  # the same characters at the same places


def test_a_batch_of_invoices_reads_back(tmp_path: Path, invoice, company):
    other = replace(invoice, number="INV-2026-0002", customer_name="Şule Ñandú")
    created = create_invoices([invoice, other], company, tmp_path, word=False).created
    assert [read_invoice_pdf(c.pdf).customer for c in created] == [invoice.customer_name, "Şule Ñandú"]
