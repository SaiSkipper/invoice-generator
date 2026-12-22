"""Word invoices: fills a .docx template that anyone can redesign in Word or Google Docs.

The template contains placeholders like {{customer_name}}. The items table has one row
with {{description}}, {{quantity}}, {{unit_price}} and {{amount}}; that row is copied
once per line item.
"""

from __future__ import annotations

import copy
import re
from collections.abc import Iterator
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentType
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.table import _Cell, _Row
from docx.text.paragraph import Paragraph

from .models import Company, Invoice, Item, Status, format_money, format_price, format_quantity

PLACEHOLDER = re.compile(r"\{\{\s*(\w+)\s*\}\}")
DEFAULT_TEMPLATE = Path(__file__).resolve().parent / "templates" / "invoice_template.docx"
ITEM_ROW_MARKER = "{{description}}"
ACCENT = RGBColor(0x1F, 0x4E, 0x79)
GREY = RGBColor(0x59, 0x59, 0x59)
STATUS_COLORS = {Status.PAID: RGBColor(0x15, 0x80, 0x3D), Status.AWAITING: RGBColor(0xB4, 0x53, 0x09),
                 Status.UNPAID: RGBColor(0xB9, 0x1C, 0x1C)}


# --------------------------------------------------------------------------- values


def invoice_values(invoice: Invoice, company: Company) -> dict[str, str]:
    currency = company.currency
    rate = f"{invoice.tax_rate * 100:.2f}".rstrip("0").rstrip(".")
    return {
        "company_name": company.name,
        "company_address": company.address,
        "company_email": company.email,
        "company_phone": company.phone,
        "company_website": company.website,
        "invoice_number": invoice.number,
        "issue_date": f"{invoice.issue_date:%d %B %Y}",
        "due_date": f"{invoice.due_date:%d %B %Y}" if invoice.due_date else "",
        "customer_name": invoice.customer_name,
        "customer_email": invoice.customer_email,
        "customer_address": invoice.customer_address,
        "subtotal": format_money(invoice.subtotal, currency),
        "tax_label": f"{company.tax_label} ({rate}%)",
        "tax": format_money(invoice.tax, currency),
        "total": format_money(invoice.total, currency),
        "currency": currency,
        "notes": invoice.notes,
        "status": invoice.badge,
        "due_line": due_line(invoice),
        "paid_date": f"{invoice.paid_date:%d %B %Y}" if invoice.paid_date else "",
        "amount_due": format_money(invoice.amount_due, currency),
        "payment_terms": invoice.payment_message,
        # bank details are only useful while something is still to be paid
        "payment_details": "" if invoice.status is Status.PAID else company.payment_details,
    }


def due_line(invoice: Invoice) -> str:
    """The line under the invoice date: "Due: 04 January 2027", "Due on receipt" or "Paid: …"."""
    if invoice.status is Status.PAID:
        return f"Paid: {invoice.paid_date:%d %B %Y}" if invoice.paid_date else "Paid"
    if invoice.status is Status.UNPAID or not invoice.due_date:
        return "Due on receipt"
    return f"Due: {invoice.due_date:%d %B %Y}"


def item_values(item: Item, currency: str) -> dict[str, str]:
    return {
        "description": item.description,
        "quantity": format_quantity(item.quantity),
        "unit_price": format_price(item.unit_price, currency),
        "amount": format_money(item.amount, currency),
    }


# --------------------------------------------------------------------------- filling


def _replace(paragraph: Paragraph, values: dict[str, str], unknown: set[str]) -> None:
    """Replace placeholders even when Word split them over several runs ("{{cust" + "omer}}")."""
    text = "".join(run.text for run in paragraph.runs)
    if "{{" not in text:
        return

    def substitute(match: re.Match[str]) -> str:
        key = match.group(1)
        if key in values:
            return values[key]
        unknown.add(key)
        return match.group(0)

    new_text = PLACEHOLDER.sub(substitute, text)
    if new_text != text:
        runs = paragraph.runs
        runs[0].text = new_text  # keeps the formatting of the first run; "\n" becomes a line break
        for run in runs[1:]:
            run.text = ""


def _cell_paragraphs(cell: _Cell) -> Iterator[Paragraph]:
    yield from cell.paragraphs
    for table in cell.tables:
        for row in table.rows:
            for inner in row.cells:
                yield from _cell_paragraphs(inner)


def _all_paragraphs(document: DocumentType) -> Iterator[Paragraph]:
    yield from document.paragraphs
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from _cell_paragraphs(cell)
    for section in document.sections:
        for part in (section.header, section.footer):
            yield from part.paragraphs


def _fill_items(document: DocumentType, items: list[Item], currency: str, unknown: set[str]) -> None:
    for table in document.tables:
        for row in table.rows:
            if ITEM_ROW_MARKER in "".join(cell.text for cell in row.cells).replace(" ", ""):
                for item in items:
                    new_tr = copy.deepcopy(row._tr)
                    row._tr.addprevious(new_tr)
                    for cell in _Row(new_tr, table).cells:
                        for paragraph in cell.paragraphs:
                            _replace(paragraph, item_values(item, currency), unknown)
                row._tr.getparent().remove(row._tr)
                return
    raise ValueError(f"The template has no table row containing {ITEM_ROW_MARKER}")


def fill_template(invoice: Invoice, company: Company, template: Path = DEFAULT_TEMPLATE) -> DocumentType:
    if not template.is_file():
        raise FileNotFoundError(f"Word template not found: {template}")
    document = Document(str(template))
    unknown: set[str] = set()
    _fill_items(document, invoice.items, company.currency, unknown)
    values = invoice_values(invoice, company)
    for paragraph in _all_paragraphs(document):
        _replace(paragraph, values, unknown)
        for run in paragraph.runs:  # colour the status line: green when paid, amber or red otherwise
            if run.text.strip() == values["status"]:
                run.font.color.rgb = STATUS_COLORS[Status.UNPAID if invoice.is_overdue() else invoice.status]
    if unknown:
        known = ", ".join(sorted(values) + sorted(item_values(invoice.items[0], "") if invoice.items else []))
        raise ValueError(f"Unknown placeholder(s) in the template: {', '.join(sorted(unknown))}. "
                         f"Available: {known}")
    document.core_properties.title = f"Invoice {invoice.number}"
    document.core_properties.author = company.name
    return document


def save_docx(invoice: Invoice, company: Company, folder: Path, template: Path = DEFAULT_TEMPLATE) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{invoice.file_stem}.docx"
    fill_template(invoice, company, template).save(str(path))
    return path


def placeholders_in(template: Path) -> set[str]:
    document = Document(str(template))
    found: set[str] = set()
    for paragraph in _all_paragraphs(document):
        found.update(PLACEHOLDER.findall(paragraph.text))
    return found


# --------------------------------------------------------------------------- default template


def _shade(cell: _Cell, color: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:fill"), color)
    properties.append(shading)


def _bottom_border(cell: _Cell, color: str = "D9D9D9") -> None:
    properties = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    bottom = OxmlElement("w:bottom")
    for key, value in (("w:val", "single"), ("w:sz", "6"), ("w:color", color)):
        bottom.set(qn(key), value)
    borders.append(bottom)
    properties.append(borders)


def _write(cell_or_doc, text: str, size: float = 10, bold: bool = False, color: RGBColor | None = None,
           align: WD_ALIGN_PARAGRAPH | None = None, new: bool = True) -> Paragraph:
    paragraph = cell_or_doc.add_paragraph() if new else cell_or_doc.paragraphs[0]
    run = paragraph.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if align is not None:
        paragraph.alignment = align
    paragraph.paragraph_format.space_after = Pt(1)
    return paragraph


def create_default_template(path: Path = DEFAULT_TEMPLATE) -> Path:
    """Build the default invoice template. Open the result in Word to change the design."""
    document = Document()
    for section in document.sections:
        section.left_margin = section.right_margin = Cm(2)
        section.top_margin = section.bottom_margin = Cm(1.8)
    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    right = WD_ALIGN_PARAGRAPH.RIGHT

    header = document.add_table(rows=1, cols=2)
    left, info = header.rows[0].cells
    _write(left, "{{company_name}}", 18, True, ACCENT, new=False)
    _write(left, "{{company_address}}", 9, color=GREY)
    _write(left, "{{company_email}}   {{company_phone}}", 9, color=GREY)
    _write(info, "INVOICE", 24, True, ACCENT, right, new=False)
    _write(info, "Invoice No. {{invoice_number}}", 10, True, align=right)
    _write(info, "Date: {{issue_date}}", 9, color=GREY, align=right)
    _write(info, "{{due_line}}", 9, color=GREY, align=right)
    _write(info, "{{status}}", 10, True, align=right)

    document.add_paragraph()
    _write(document, "BILL TO", 8, True, GREY)
    _write(document, "{{customer_name}}", 12, True)
    _write(document, "{{customer_address}}", 9)
    _write(document, "{{customer_email}}", 9, color=GREY)
    document.add_paragraph()

    items = document.add_table(rows=2, cols=4)
    items.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths = (Cm(9.5), Cm(2), Cm(2.75), Cm(2.75))
    titles = ("Description", "Qty", "Unit price", "Amount")
    fields = ("{{description}}", "{{quantity}}", "{{unit_price}}", "{{amount}}")
    for column, (title, placeholder, width) in enumerate(zip(titles, fields, widths, strict=False)):
        align = None if column == 0 else right
        head, body = items.rows[0].cells[column], items.rows[1].cells[column]
        _write(head, title, 9, True, RGBColor(0xFF, 0xFF, 0xFF), align, new=False)
        _write(body, placeholder, 10, align=align, new=False)
        _shade(head, "1F4E79")
        _bottom_border(body)
        head.width = body.width = width

    totals = document.add_table(rows=3, cols=2)
    totals.alignment = WD_TABLE_ALIGNMENT.RIGHT
    for row, (label, value) in enumerate((("Subtotal", "{{subtotal}}"), ("{{tax_label}}", "{{tax}}"),
                                          ("Total", "{{total}}"))):
        is_total = row == 2
        label_cell, value_cell = totals.rows[row].cells
        _write(label_cell, label, 11 if is_total else 10, is_total, None if is_total else GREY, right, new=False)
        _write(value_cell, value, 11 if is_total else 10, is_total, ACCENT if is_total else None, right, new=False)
        label_cell.width, value_cell.width = Cm(4), Cm(3.5)
        if is_total:
            _shade(label_cell, "DDEBF7")
            _shade(value_cell, "DDEBF7")

    document.add_paragraph()
    _write(document, "NOTES", 8, True, GREY)
    _write(document, "{{notes}}", 9)
    document.add_paragraph()
    _write(document, "PAYMENT", 8, True, GREY)
    _write(document, "{{payment_terms}}", 9)
    _write(document, "{{payment_details}}", 9)

    footer = document.sections[0].footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("Thank you for your business!  ·  {{company_name}}  ·  {{company_website}}")
    run.font.size = Pt(8)
    run.font.color.rgb = GREY

    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(path))
    return path
