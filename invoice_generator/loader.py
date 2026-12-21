"""Reads orders from Excel or CSV (one line item per row) or JSON (one object per invoice).

Rows are grouped into one invoice per customer, invoices get consecutive numbers,
and every problem is reported with its row number instead of stopping everything.
"""

from __future__ import annotations

import csv
import json
import re
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .models import EMAIL, Company, Invoice, Item, Status

# Header names per field. Arabic ones are written folded (ا for أ إ آ, ه for ة, ي for ى),
# as _normalize folds them.
COLUMNS = {
    "customer": {"customer", "customer name", "client", "name", "company",
                 "العميل", "عميل", "اسم العميل", "الزبون", "اسم الزبون", "الشركه", "الاسم"},
    "email": {"email", "e-mail", "customer email", "mail",
              "البريد", "البريد الالكتروني", "الايميل", "ايميل"},
    "address": {"address", "customer address", "billing address",
                "العنوان", "عنوان"},
    "description": {"description", "item", "product", "service",
                    "الوصف", "البيان", "الصنف", "المنتج", "الخدمه"},
    "quantity": {"quantity", "qty", "hours", "units", "الكميه", "كميه", "العدد", "الساعات"},
    "unit_price": {"unit price", "price", "rate", "unit cost", "السعر", "سعر الوحده", "سعر القطعه"},
    "date": {"date", "invoice date", "issue date", "التاريخ", "تاريخ الفاتوره"},
    "notes": {"notes", "note", "comment", "ملاحظات", "ملاحظه"},
    "invoice": {"invoice", "invoice number", "invoice no", "number", "رقم الفاتوره"},
    "status": {"status", "payment status", "paid", "state", "الحاله", "حاله الدفع"},
    "due_days": {"due in", "due in days", "due days", "payment days", "days to pay", "terms", "payment terms",
                 "مده الدفع", "ايام الدفع"},
    "due_date": {"due date", "due", "pay by", "تاريخ الاستحقاق"},
    "paid_date": {"paid on", "paid date", "payment date", "date paid", "تاريخ الدفع"},
}
REQUIRED = ("customer", "description", "quantity", "unit_price")
DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y", "%d %b %Y")


@dataclass(frozen=True)
class Issue:
    row: int  # CSV line number, or position in a JSON list (1 = first); 0 = not about one row
    reason: str


@dataclass
class LoadResult:
    invoices: list[Invoice] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    source: str = ""


_ARABIC_FOLD = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي", "ـ": None})


def _normalize(header: str) -> str:
    """ "Due in (days)" → "due in days", "Unit_Price:" → "unit price", "الكمية" → "الكميه"."""
    text = re.sub(r"[()\[\]{}:#?*.]", " ", (header or "").lower().translate(_ARABIC_FOLD))
    return re.sub(r"[\s_]+", " ", text).strip()


def parse_decimal(value: Any, name: str) -> Decimal:
    text = re.sub(r"[^\d.\-]", "", str(value if value is not None else "").replace(",", ""))
    try:
        number = Decimal(text)
    except InvalidOperation:
        raise ValueError(f"{name} {str(value).strip()!r} is not a number") from None
    if not number.is_finite():
        raise ValueError(f"{name} is not a number")
    return number


def parse_date(value: Any) -> date | None:
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"date {text!r} is not valid (use YYYY-MM-DD)")


def make_item(description: Any, quantity: Any, unit_price: Any) -> Item:
    description = str(description or "").strip()
    if not description:
        raise ValueError("description is missing")
    item = Item(description, parse_decimal(quantity, "quantity"), parse_decimal(unit_price, "unit price"))
    if item.quantity <= 0:
        raise ValueError("quantity must be more than 0")
    if item.unit_price < 0:
        raise ValueError("unit price cannot be negative")
    return item


def check_email(email: str) -> str:
    email = email.strip()
    if email and not EMAIL.match(email):
        raise ValueError(f"e-mail address {email!r} is not valid")
    return email


class Numberer:
    """Hands out invoice numbers such as INV-2026-0001, INV-2026-0002…"""

    def __init__(self, prefix: str, start: int, year: int) -> None:
        self.prefix, self.next, self.year = prefix, start, year

    def __call__(self) -> str:
        number = f"{self.prefix}-{self.year}-{self.next:04d}"
        self.next += 1
        return number


def parse_days(value: Any) -> int | None:
    text = str(value if value is not None else "").strip()
    if not text:
        return None
    days = parse_decimal(text, "payment period")
    if days != days.to_integral() or days < 1:
        raise ValueError(f"payment period {text!r} must be a whole number of days, at least 1")
    return int(days)


def apply_payment(invoice: Invoice, company: Company, status: Any = "", days: Any = "", due: Any = "",
                  paid: Any = "") -> None:
    """Set status and dates from what the orders file says; empty values fall back to sensible defaults.

    No status but a "paid on" date means paid. A due date or a number of days means awaiting payment.
    """
    parsed = Status.parse(status)
    days, due, paid = parse_days(days), parse_date(due), parse_date(paid)
    if due is not None:
        if due < invoice.issue_date:
            raise ValueError(f"due date {due:%Y-%m-%d} is before the invoice date {invoice.issue_date:%Y-%m-%d}")
        days = max((due - invoice.issue_date).days, 1)
    if parsed is None:
        parsed = Status.PAID if paid else Status.AWAITING
    invoice.set_status(parsed, days or company.payment_days or 30, paid)


def _finish(invoice: Invoice, company: Company) -> Invoice:
    invoice.tax_rate = company.tax_rate
    if invoice.status is Status.AWAITING and invoice.due_date is None:
        invoice.set_status(Status.AWAITING, company.payment_days or 30)
    return invoice


def load_csv(path: Path, company: Company, start: int = 1, today: date | None = None) -> LoadResult:
    with open(path, encoding="utf-8-sig", newline="") as handle:
        sample = handle.read(4096)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = list(enumerate(csv.reader(handle, dialect), start=1))
    return load_rows(rows, path.name, company, start, today)


def _excel_text(value: Any) -> str:
    """An Excel cell as the text a CSV file would contain: 200.0 → "200", a date → "2026-12-01"."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return f"{value:%Y-%m-%d}"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def load_excel(path: Path, company: Company, start: int = 1, today: date | None = None,
               sheet: str | None = None) -> LoadResult:
    """The first sheet (or the named one) of an .xlsx file. Row numbers in messages are Excel's own."""
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)  # data_only: formula results, not formulas
    except Exception as error:  # openpyxl raises several kinds for damaged or non-Excel files
        raise ValueError(f"{path.name} could not be opened as an Excel file ({error})") from None
    try:
        if sheet and sheet not in workbook.sheetnames:
            raise ValueError(f"No sheet named {sheet!r}. Sheets: {', '.join(workbook.sheetnames)}")
        worksheet = workbook[sheet] if sheet else workbook.worksheets[0]
        rows = [(number, [_excel_text(v) for v in values])
                for number, values in enumerate(worksheet.iter_rows(values_only=True), start=1)]
    finally:
        workbook.close()
    return load_rows(rows, path.name, company, start, today)


def load_rows(rows: Iterable[tuple[int, list[str]]], source: str, company: Company, start: int = 1,
              today: date | None = None) -> LoadResult:
    """Turn (row number, cells) pairs, the first non-empty one being the header, into invoices."""
    today = today or date.today()
    result = LoadResult(source=source)
    next_number = Numberer(company.invoice_prefix, start, today.year)
    invoices: dict[str, Invoice] = {}
    failed: dict[str, str] = {}  # customer key -> customer name, for invoices with a broken row

    rows = iter(rows)
    header = next((row for _, row in rows if any(cell.strip() for cell in row)), None)
    if not header:
        raise ValueError(f"{source} is empty")
    columns = {}
    for index, name in enumerate(header):
        for key, aliases in COLUMNS.items():
            if _normalize(name) in aliases and key not in columns:
                columns[key] = index
    missing = [key for key in REQUIRED if key not in columns]
    if missing:
        found = ", ".join(name for name in header if name.strip())
        raise ValueError(f"Missing column(s): {', '.join(missing)}. Found: {found}")

    for line, row in rows:
        if not any(cell.strip() for cell in row):
            continue

        def cell(key: str) -> str:
            index = columns.get(key)
            return row[index].strip() if index is not None and index < len(row) else ""  # noqa: B023 - called right away, inside this loop

        customer = cell("customer")
        key = cell("invoice") or customer.lower()
        try:
            if not customer:
                raise ValueError("customer is missing")
            item = make_item(cell("description"), cell("quantity"), cell("unit_price"))
            email = check_email(cell("email"))
            if key not in invoices:
                invoices[key] = Invoice(
                    number=cell("invoice"),  # numbered at the end, so held-back invoices leave no gaps
                    customer_name=customer,
                    customer_email=email,
                    customer_address=cell("address").replace("\\n", "\n"),
                    issue_date=parse_date(cell("date")) or today,
                )
            invoice = invoices[key]
            payment = [cell(name) for name in ("status", "due_days", "due_date", "paid_date")]
            if any(payment) or len(invoice.items) == 0:  # the last row that says something about payment wins
                apply_payment(invoice, company, *payment)
            invoice.items.append(item)
            invoice.customer_email = invoice.customer_email or email
            invoice.customer_address = invoice.customer_address or cell("address").replace("\\n", "\n")
            if cell("notes") and cell("notes") not in invoice.notes:
                invoice.notes = f"{invoice.notes}\n{cell('notes')}".strip()
        except ValueError as error:
            result.issues.append(Issue(line, str(error)))
            if customer:
                failed[key] = customer

    # Never send an invoice with a line silently missing: hold back the whole invoice instead.
    for key, customer in failed.items():
        result.issues.append(Issue(0, f"no invoice created for {customer}: fix the row(s) above first"))
        invoices.pop(key, None)
    for invoice in invoices.values():
        invoice.number = invoice.number or next_number()
    result.invoices = [_finish(invoice, company) for invoice in invoices.values()]
    return result


def load_json(path: Path, company: Company, start: int = 1, today: date | None = None) -> LoadResult:
    """Format: [{"customer": {"name", "email", "address"}, "items": [{"description", "quantity",
    "unit_price"}], "date": "2026-12-01", "notes": "..."}, ...]"""
    today = today or date.today()
    result = LoadResult(source=path.name)
    next_number = Numberer(company.invoice_prefix, start, today.year)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise ValueError(f"{path.name} is not valid JSON: {error}") from None
    if isinstance(data, dict):
        data = data.get("invoices", [])
    if not isinstance(data, list):
        raise ValueError(f'{path.name} must contain a list of invoices (or {{"invoices": [...]}})')

    for position, entry in enumerate(data, start=1):
        try:
            if not isinstance(entry, dict):
                raise ValueError("each invoice must be a JSON object")
            customer = entry.get("customer") or {}
            if isinstance(customer, str):
                customer = {"name": customer}
            name = str(customer.get("name", "")).strip()
            if not name:
                raise ValueError("customer name is missing")
            raw_items = entry.get("items") or []
            if not raw_items:
                raise ValueError("invoice has no items")
            items = [make_item(i.get("description"), i.get("quantity", 1), i.get("unit_price")) for i in raw_items]
            invoice = Invoice(
                number=str(entry.get("number") or ""),
                customer_name=name,
                customer_email=check_email(str(customer.get("email", ""))),
                customer_address=str(customer.get("address", "")),
                issue_date=parse_date(entry.get("date")) or today,
                items=items,
                notes=str(entry.get("notes", "")),
            )
            apply_payment(invoice, company, entry.get("status", ""), entry.get("due_in_days", ""),
                          entry.get("due_date", ""), entry.get("paid_date", ""))
            result.invoices.append(_finish(invoice, company))
        except (ValueError, AttributeError) as error:
            reason = str(error) if isinstance(error, ValueError) else "items must be JSON objects"
            result.issues.append(Issue(position, reason))
    for invoice in result.invoices:
        invoice.number = invoice.number or next_number()
    return result


def load_orders(path: Path, company: Company, start: int = 1, today: date | None = None) -> LoadResult:
    suffix = path.suffix.lower()
    if suffix in (".csv", ".txt"):
        return load_csv(path, company, start, today)
    if suffix in (".xlsx", ".xlsm"):
        return load_excel(path, company, start, today)
    if suffix == ".json":
        return load_json(path, company, start, today)
    if suffix == ".xls":
        raise ValueError("Old .xls files are not supported: open it in Excel or Google Sheets and save it as .xlsx")
    raise ValueError(f"Unsupported file type {suffix or '(none)'}: use .xlsx, .csv or .json")
