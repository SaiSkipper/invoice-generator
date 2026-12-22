"""Reads orders from Excel or CSV (one line item per row) or JSON (one object per invoice).

Rows are grouped into one invoice per customer, invoices get consecutive numbers,
and every problem is reported with its row number instead of stopping everything.
"""

from __future__ import annotations

import csv
import io
import json
import re
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .models import EMAIL, Company, Invoice, Item, Status
from .numbers import parse_decimal, uses_decimal_comma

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


# What Excel shows when a formula fails; it must never be printed on an invoice.
EXCEL_ERRORS = {"#N/A", "#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}
_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")  # Word files cannot hold these


def clean_text(value: Any, name: str) -> str:
    text = _CONTROL.sub("", str(value if value is not None else "")).strip()
    if text in EXCEL_ERRORS:
        raise ValueError(f"{name} is an Excel error ({text})")
    return text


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


def make_item(description: Any, quantity: Any, unit_price: Any, decimal_comma: bool = False) -> Item:
    description = clean_text(description, "description")
    if not description:
        raise ValueError("description is missing")
    item = Item(description, parse_decimal(quantity, "quantity", decimal_comma),
                parse_decimal(unit_price, "unit price", decimal_comma))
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


def give_numbers(invoices: Iterable[Invoice], company: Company, start: int = 1, today: date | None = None) -> None:
    """Number the invoices the orders file gives no number: INV-2026-0001, INV-2026-0002…

    Called again, it numbers the same invoices anew. A number from the file is never given twice.
    """
    invoices = list(invoices)
    taken = {i.number for i in invoices if i.number and not i.auto_number}
    prefix, count = number_prefix(company, today), start
    for invoice in invoices:
        if invoice.number and not invoice.auto_number:
            continue
        while f"{prefix}{count:04d}" in taken:
            count += 1
        invoice.number, invoice.auto_number = f"{prefix}{count:04d}", True
        count += 1


def number_prefix(company: Company, today: date | None = None) -> str:
    """What automatic numbers start with this year, e.g. "INV-2026-"."""
    prefix = company.invoice_prefix.strip()
    return f"{prefix}-{(today or date.today()).year}-" if prefix else f"{(today or date.today()).year}-"


def parse_days(value: Any) -> int | None:
    text = str(value if value is not None else "").strip()
    if not text:
        return None
    if re.search(r"week|month|year|اسبوع|أسبوع|اسابيع|أسابيع|شهر|سنه|سنة", text.lower()):
        raise ValueError(f"payment period {text!r} must be a number of days")
    days = parse_decimal(text, "payment period")
    if days != days.to_integral() or days < 1:
        raise ValueError(f"payment period {text!r} must be a whole number of days, at least 1")
    return int(days)


def apply_payment(invoice: Invoice, company: Company, status: Any = "", days: Any = "", due: Any = "",
                  paid: Any = "") -> None:
    """Set status and dates from what the orders file says; empty values fall back to sensible defaults.

    No status but a "paid on" date means paid. A due date or a number of days means awaiting payment,
    and a due date on the invoice date itself means due on receipt.
    """
    parsed = Status.parse(status)
    days, due, paid = parse_days(days), parse_date(due), parse_date(paid)
    if due is not None:
        if due < invoice.issue_date:
            raise ValueError(f"due date {due:%Y-%m-%d} is before the invoice date {invoice.issue_date:%Y-%m-%d}")
        days = (due - invoice.issue_date).days
        if days == 0 and not paid and parsed in (None, Status.AWAITING):
            parsed = Status.UNPAID
    if parsed is None:
        parsed = Status.PAID if paid else Status.AWAITING
    invoice.set_status(parsed, days or company.payment_days or 30, paid)


def _finish(invoice: Invoice, company: Company) -> Invoice:
    invoice.tax_rate = company.tax_rate
    if invoice.status is Status.AWAITING and invoice.due_date is None:
        invoice.set_status(Status.AWAITING, company.payment_days or 30)
    return invoice


def load_csv(path: Path, company: Company, start: int = 1, today: date | None = None) -> LoadResult:
    data = path.read_bytes()
    try:  # Excel's "Unicode Text" is UTF-16, its "CSV UTF-8" starts with a mark
        text = data.decode("utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig")
    except UnicodeDecodeError:
        raise ValueError(f"{path.name} is not saved as UTF-8, so names could come out wrong. In Excel, choose "
                         "Save As and the type \"CSV UTF-8\", or open the .xlsx file directly") from None

    def read(delimiter: str) -> list[list[str]]:
        return list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))

    def known_headers(rows: list[list[str]]) -> int:
        header = next((row for row in rows if any(cell.strip() for cell in row)), [])
        return len(_columns(header))

    try:
        rows = max((read(delimiter) for delimiter in ",;\t"), key=known_headers)
    except csv.Error as error:
        raise ValueError(f"{path.name} could not be read as a CSV file ({error})") from None
    return load_rows(enumerate(rows, start=1), path.name, company, start, today)


def _excel_text(value: Any) -> str:
    """An Excel cell as the text a CSV file would contain: 200.0 → "200", a date → "2026-12-01"."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return f"{value:%Y-%m-%d}"
    if isinstance(value, float):
        # Excel keeps 39.99 as 39.989999999999995 after a sum; 1e-05 must not become text with an "e"
        text = f"{Decimal(repr(value)).quantize(Decimal('1E-10')):f}" if abs(value) < 1e15 else f"{Decimal(value):f}"
        return (text.rstrip("0").rstrip(".") if "." in text else text) or "0"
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


def _columns(header: list[str]) -> dict[str, int]:
    """Which column holds which field, from the header names."""
    columns: dict[str, int] = {}
    for index, name in enumerate(header):
        for key, aliases in COLUMNS.items():
            if _normalize(name) in aliases and key not in columns:
                columns[key] = index
    return columns


def load_rows(rows: Iterable[tuple[int, list[str]]], source: str, company: Company, start: int = 1,
              today: date | None = None) -> LoadResult:
    """Turn (row number, cells) pairs, the first non-empty one being the header, into invoices."""
    today = today or date.today()
    result = LoadResult(source=source)
    invoices: dict[str, Invoice] = {}
    failed: dict[str, str] = {}  # customer key -> customer name, for invoices with a broken row
    previous: tuple[str, str] | None = None  # the invoice key and customer of the row above

    rows = iter(rows)
    header = next((row for _, row in rows if any(cell.strip() for cell in row)), None)
    if not header:
        raise ValueError(f"{source} is empty")
    columns = _columns(header)
    missing = [key for key in REQUIRED if key not in columns]
    if missing:
        found = ", ".join(name for name in header if name.strip())
        raise ValueError(f"Missing column(s): {', '.join(missing)}. Found: {found}")

    rows = [(line, row) for line, row in rows if any(cell.strip() for cell in row)]
    decimal_comma = uses_decimal_comma(row[columns[key]] for _, row in rows for key in ("quantity", "unit_price")
                                       if columns[key] < len(row))
    for line, row in rows:

        def cell(key: str) -> str:
            index = columns.get(key)
            return clean_text(row[index], key.replace("_", " ")) if index is not None and index < len(row) else ""  # noqa: B023 - called right away, inside this loop

        customer = key = ""
        try:
            key = cell("invoice")
            customer = " ".join(cell("customer").split())
            key = key or customer.casefold()
            if not customer:
                raise ValueError("customer is missing")
            item = make_item(cell("description"), cell("quantity"), cell("unit_price"), decimal_comma)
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
            if customer.casefold() != invoice.customer_name.casefold():
                raise ValueError(f"invoice {key} belongs to {invoice.customer_name}, not {customer}")
            if email and invoice.customer_email and email.casefold() != invoice.customer_email.casefold():
                raise ValueError(f"{customer} already has the e-mail address {invoice.customer_email}, not {email}. "
                                 "For two customers with one name, add a column \"Invoice\" with different numbers")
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
            # An item without a customer probably belongs to the invoice above it (a row with only a total does not).
            broken = (key, customer) if key else previous
            if broken and (key or cell("description")):
                failed[broken[0]] = failed.get(broken[0]) or broken[1]
        previous = (key, customer) if key else previous

    # Never send an invoice with a line silently missing: hold back the whole invoice instead.
    for key, customer in failed.items():
        held_back = invoices.pop(key, None)
        name = held_back.customer_name if held_back else customer or f"invoice {key}"
        result.issues.append(Issue(0, f"no invoice created for {name}: fix the row(s) above first"))
    give_numbers(invoices.values(), company, start, today)
    result.invoices = [_finish(invoice, company) for invoice in invoices.values()]
    return result


def load_json(path: Path, company: Company, start: int = 1, today: date | None = None) -> LoadResult:
    """Format: [{"customer": {"name", "email", "address"}, "items": [{"description", "quantity",
    "unit_price"}], "date": "2026-12-01", "notes": "..."}, ...]"""
    today = today or date.today()
    result = LoadResult(source=path.name)
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"), parse_float=Decimal)
    except UnicodeDecodeError:
        raise ValueError(f"{path.name} is not saved as UTF-8") from None
    except json.JSONDecodeError as error:
        raise ValueError(f"{path.name} is not valid JSON: {error}") from None
    if isinstance(data, dict):
        data = data.get("invoices", [])
    if not isinstance(data, list):
        raise ValueError(f'{path.name} must contain a list of invoices (or {{"invoices": [...]}})')

    numbers: set[str] = set()
    for position, entry in enumerate(data, start=1):
        try:
            if not isinstance(entry, dict):
                raise ValueError("each invoice must be a JSON object")
            customer = entry.get("customer") or {}
            if isinstance(customer, str):
                customer = {"name": customer}
            name = clean_text(customer.get("name"), "customer name")
            if not name:
                raise ValueError("customer name is missing")
            raw_items = entry.get("items") or []
            if not raw_items:
                raise ValueError("invoice has no items")
            items = [make_item(i.get("description"), i.get("quantity", 1), i.get("unit_price")) for i in raw_items]
            number = clean_text(entry.get("number"), "invoice number")
            if number in numbers:
                raise ValueError(f"invoice number {number} is used twice")
            invoice = Invoice(
                number=number,
                customer_name=name,
                customer_email=check_email(clean_text(customer.get("email"), "e-mail address")),
                customer_address=clean_text(customer.get("address"), "address"),
                issue_date=parse_date(entry.get("date")) or today,
                items=items,
                notes=clean_text(entry.get("notes"), "notes"),
            )
            apply_payment(invoice, company, entry.get("status", ""), entry.get("due_in_days", ""),
                          entry.get("due_date", ""), entry.get("paid_date", ""))
            result.invoices.append(_finish(invoice, company))
            numbers |= {number} - {""}
        except (ValueError, AttributeError) as error:
            reason = str(error) if isinstance(error, ValueError) else "items must be JSON objects"
            result.issues.append(Issue(position, reason))
    give_numbers(result.invoices, company, start, today)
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
