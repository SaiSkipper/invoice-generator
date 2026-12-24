"""PDF invoices (drawn with fpdf2, so Microsoft Word is not needed), merging and reading PDFs (pypdf)."""

from __future__ import annotations

import json
import logging
import re
import string
import tempfile
from collections.abc import Iterable, Iterator
from contextlib import contextmanager
from dataclasses import asdict, dataclass
from decimal import Decimal
from pathlib import Path

from fpdf import FPDF
from fpdf.fonts import FontFace
from pypdf import PdfReader, PdfWriter

from .models import Company, Invoice, Status, format_money, format_price, format_quantity

# fontTools prints harmless warnings for some Windows fonts while embedding them.
logging.getLogger("fontTools.subset").setLevel(logging.ERROR)

ACCENT = (31, 78, 121)
GREY = (89, 89, 89)
LIGHT = (221, 235, 247)
# Badge colours per status: (text, background)
BADGES = {
    "PAID": ((21, 128, 61), (220, 252, 231)),
    "AWAITING PAYMENT": ((180, 83, 9), (254, 243, 199)),
    "UNPAID": ((185, 28, 28), (254, 226, 226)),
    "OVERDUE": ((185, 28, 28), (254, 226, 226)),
}


def badge_text(invoice: Invoice) -> str:
    return invoice.badge

# A Unicode TrueType font is used when one is found (accents, €, etc.); otherwise the built-in Helvetica.
FONT_CANDIDATES = [
    ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/segoeuib.ttf"),
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
]


PRINTED = string.printable + "·\u00a0"
Fonts = tuple[str, str]  # the files of the regular and the bold style


def installed_fonts() -> Fonts | None:
    return next((pair for pair in FONT_CANDIDATES if all(Path(name).is_file() for name in pair)), None)


@contextmanager
def small_fonts(invoices: Iterable[Invoice], company: Company) -> Iterator[Fonts | None]:
    """Copies of the fonts that hold only the characters these invoices use.

    Every PDF embeds its fonts, and most of the time went into reading the full ones (thousands of characters)
    again for each invoice. Cutting them down once makes a long run take less than half the time.
    """
    fonts = installed_fonts()
    if fonts is None:
        yield None
        return
    from fontTools import subset

    # Everything printed comes from these records, apart from plain ASCII and the dot in the footer.
    records = json.dumps([asdict(company), *map(asdict, invoices)], ensure_ascii=False, default=str)
    text = records + PRINTED
    with tempfile.TemporaryDirectory(prefix="invoice-fonts-", ignore_cleanup_errors=True) as folder:
        small = []
        for source in fonts:
            options = subset.Options(notdef_outline=True, glyph_names=True)
            font = subset.load_font(source, options)
            subsetter = subset.Subsetter(options)
            subsetter.populate(text=text)
            subsetter.subset(font)
            target = str(Path(folder) / Path(source).name)
            subset.save_font(font, target, options)
            font.close()
            small.append(target)
        yield small[0], small[1]


class InvoicePDF(FPDF):
    def __init__(self, company: Company, fonts: Fonts | None = None) -> None:
        super().__init__(format="A4")
        self.company = company
        self.set_margins(18, 16, 18)
        self.set_auto_page_break(True, margin=20)
        self.font_family_name = self._load_font(fonts or installed_fonts())
        self.unicode = self.font_family_name != "helvetica"
        if self.unicode:
            # Joins Arabic letters and lays right-to-left text out in the right order (needs uharfbuzz).
            self.set_text_shaping(True)

    def _load_font(self, fonts: Fonts | None) -> str:
        if fonts is None:
            return "helvetica"
        self.add_font("Body", "", fonts[0])
        self.add_font("Body", "B", fonts[1])
        return "Body"

    def text_(self, value: str) -> str:
        """Built-in fonts only know Latin-1: replace anything else instead of crashing."""
        return value if self.unicode else value.encode("latin-1", "replace").decode("latin-1")

    def use(self, size: float, bold: bool = False, color: tuple[int, int, int] = (0, 0, 0)) -> None:
        self.set_font(self.font_family_name, "B" if bold else "", size)
        self.set_text_color(*color)

    def footer(self) -> None:
        self.set_y(-14)
        self.use(8, color=GREY)
        parts = [self.company.name, self.company.website, f"Page {self.page_no()}/{{nb}}"]
        self.cell(0, 6, self.text_("  ·  ".join(p for p in parts if p)), align="C")


def render(pdf: InvoicePDF, invoice: Invoice, company: Company) -> None:
    pdf.add_page()
    width = pdf.epw  # usable page width
    t = pdf.text_
    currency = t(company.currency)

    # Header: company on the left, invoice details on the right
    top = pdf.get_y()
    pdf.use(18, True, ACCENT)
    pdf.multi_cell(width * 0.6, 9, t(company.name), new_x="LMARGIN", new_y="NEXT")
    pdf.use(9, color=GREY)
    details = "\n".join(p for p in (company.address, "   ".join(p for p in (company.email, company.phone) if p)) if p)
    pdf.multi_cell(width * 0.6, 4.6, t(details), new_x="LMARGIN", new_y="NEXT")
    left_bottom = pdf.get_y()

    pdf.set_xy(pdf.l_margin + width * 0.5, top)
    pdf.use(24, True, ACCENT)
    pdf.cell(width * 0.5, 11, "INVOICE", align="R", new_x="LEFT", new_y="NEXT")
    pdf.use(10, True)
    pdf.cell(width * 0.5, 6, t(f"Invoice No. {invoice.number}"), align="R", new_x="LEFT", new_y="NEXT")
    pdf.use(9, color=GREY)
    pdf.cell(width * 0.5, 5, f"Date: {invoice.issue_date:%d %B %Y}", align="R", new_x="LEFT", new_y="NEXT")
    if invoice.status is Status.PAID and invoice.paid_date:
        pdf.cell(width * 0.5, 5, f"Paid: {invoice.paid_date:%d %B %Y}", align="R", new_x="LEFT", new_y="NEXT")
    elif invoice.status is Status.UNPAID:
        pdf.cell(width * 0.5, 5, "Due on receipt", align="R", new_x="LEFT", new_y="NEXT")
    elif invoice.due_date:
        pdf.cell(width * 0.5, 5, f"Due: {invoice.due_date:%d %B %Y}", align="R", new_x="LEFT", new_y="NEXT")

    # Status badge, right-aligned under the dates
    label = badge_text(invoice)
    color, background = BADGES[label]
    pdf.use(8.5, True, color)
    badge_w = pdf.get_string_width(label) + 6
    pdf.set_fill_color(*background)
    pdf.set_xy(pdf.l_margin + width - badge_w, pdf.get_y() + 1.5)
    pdf.cell(badge_w, 6, label, align="C", fill=True, new_x="LMARGIN", new_y="NEXT")
    pdf.set_fill_color(255, 255, 255)  # the items table uses the current fill colour for every other row
    pdf.set_xy(pdf.l_margin, max(left_bottom, pdf.get_y()) + 6)

    # Customer
    pdf.use(8, True, GREY)
    pdf.cell(0, 5, "BILL TO", new_x="LMARGIN", new_y="NEXT")
    pdf.use(12, True)
    pdf.multi_cell(0, 6, t(invoice.customer_name), new_x="LMARGIN", new_y="NEXT")
    pdf.use(9)
    for line in (invoice.customer_address, invoice.customer_email):
        if line:
            pdf.multi_cell(0, 4.6, t(line), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)

    # Items
    pdf.use(9.5)
    pdf.set_draw_color(210, 214, 220)
    pdf.set_line_width(0.2)
    headings = FontFace(emphasis="BOLD", color=(255, 255, 255), fill_color=ACCENT)
    with pdf.table(col_widths=(width * 0.52, width * 0.12, width * 0.18, width * 0.18),
                   text_align=("LEFT", "RIGHT", "RIGHT", "RIGHT"), headings_style=headings,
                   borders_layout="HORIZONTAL_LINES", line_height=7, padding=(1.5, 2),
                   cell_fill_color=(247, 249, 252), cell_fill_mode="ROWS") as table:
        table.row(["Description", "Qty", "Unit price", "Amount"])
        for item in invoice.items:
            table.row([t(item.description), format_quantity(item.quantity),
                       format_price(item.unit_price, currency), format_money(item.amount, currency)])
    pdf.ln(3)

    # Totals
    rate = f"{invoice.tax_rate * 100:.2f}".rstrip("0").rstrip(".")
    rows = [("Subtotal", invoice.subtotal), (f"{company.tax_label} ({rate}%)", invoice.tax)]
    label_x, label_w, value_w = pdf.l_margin + width * 0.52, width * 0.26, width * 0.22
    for label, value in rows:
        pdf.set_x(label_x)
        pdf.use(10, color=GREY)
        pdf.cell(label_w, 6.5, t(label), align="R")
        pdf.use(10)
        pdf.cell(value_w, 6.5, format_money(value, currency), align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(label_x)
    pdf.set_fill_color(*LIGHT)
    pdf.use(12, True)
    pdf.cell(label_w, 9, "TOTAL", align="R", fill=True)
    pdf.use(12, True, ACCENT)
    pdf.cell(value_w, 9, format_money(invoice.total, currency), align="R", fill=True, new_x="LMARGIN", new_y="NEXT")
    if invoice.status is Status.PAID:
        for label, value in (("Paid", -invoice.total), ("Amount due", invoice.amount_due)):
            pdf.set_x(label_x)
            pdf.use(10, color=GREY)
            pdf.cell(label_w, 6.5, label, align="R")
            pdf.use(10, label == "Amount due")
            pdf.cell(value_w, 6.5, format_money(value, currency), align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(8)

    # Notes and payment
    # Bank details are only useful while something is still to be paid
    payment = [invoice.payment_message] + ([company.payment_details] if invoice.status is not Status.PAID else [])
    for title, text in (("NOTES", invoice.notes), ("PAYMENT", "\n".join(p for p in payment if p))):
        if text:
            pdf.use(8, True, GREY)
            pdf.cell(0, 5, title, new_x="LMARGIN", new_y="NEXT")
            pdf.use(9)
            pdf.multi_cell(0, 4.8, t(text), new_x="LMARGIN", new_y="NEXT")
            pdf.ln(3)


def create_pdf(invoice: Invoice, company: Company, folder: Path, fonts: Fonts | None = None) -> Path:
    """fonts: from small_fonts(), when many invoices are made in one go."""
    folder.mkdir(parents=True, exist_ok=True)
    pdf = InvoicePDF(company, fonts)
    pdf.set_title(f"Invoice {invoice.number}")
    pdf.set_author(company.name)
    pdf.set_subject(f"Invoice for {invoice.customer_name}")
    render(pdf, invoice, company)
    path = folder / f"{invoice.file_stem}.pdf"
    pdf.output(str(path))
    return path


def merge_pdfs(paths: list[Path], target: Path) -> Path:
    """Combine PDFs into one file, with a bookmark for each original file."""
    writer = PdfWriter()
    for path in paths:
        writer.append(str(path), outline_item=path.stem)
    target.parent.mkdir(parents=True, exist_ok=True)
    with open(target, "wb") as handle:
        writer.write(handle)
    return target


# --------------------------------------------------------------------------- reading PDFs back

NUMBER_PATTERN = re.compile(r"Invoice No\.\s*(\S+)")
TOTAL_PATTERN = re.compile(r"TOTAL\s*([\d,]+\.\d{2})\s*([A-Z]{3})?")
CUSTOMER_PATTERN = re.compile(r"BILL TO\s*\n(.+)")
STATUS_PATTERN = re.compile(r"\b(AWAITING PAYMENT|UNPAID|OVERDUE|PAID)\b")


@dataclass(frozen=True)
class PdfSummary:
    path: Path
    number: str
    customer: str
    total: Decimal
    currency: str
    status: str = ""  # PAID, AWAITING PAYMENT, UNPAID or OVERDUE, as printed on the badge

    @property
    def is_paid(self) -> bool:
        return self.status == "PAID"


def read_invoice_pdf(path: Path) -> PdfSummary:
    """Extract the invoice number, customer and total from a PDF made by this tool."""
    text = "\n".join(page.extract_text() or "" for page in PdfReader(str(path)).pages)
    number, total, customer = NUMBER_PATTERN.search(text), TOTAL_PATTERN.search(text), CUSTOMER_PATTERN.search(text)
    status = STATUS_PATTERN.search(text)
    if not number or not total:
        raise ValueError(f"{path.name} does not look like an invoice made by this tool")
    return PdfSummary(path, number.group(1), customer.group(1).strip() if customer else "",
                      Decimal(total.group(1).replace(",", "")), total.group(2) or "", status.group(1) if status else "")
