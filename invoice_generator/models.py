"""Invoices, line items and the issuing company.

Money is stored as Decimal, never float: 0.1 + 0.2 must be exactly 0.30 on an invoice.
"""

from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from enum import Enum
from pathlib import Path

CENT = Decimal("0.01")
EMAIL = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")
UNSAFE_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def money(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def format_money(value: Decimal, currency: str = "") -> str:
    text = f"{money(value):,.2f}"
    return f"{text} {currency}".strip()


def _decimals(value: Decimal) -> int:
    """How many decimals a number needs (up to 6), so that 0.125 is not shown as 0.13."""
    return min(max(-value.normalize().as_tuple().exponent, 0), 6)


def format_price(value: Decimal, currency: str = "") -> str:
    """A unit price: at least two decimals, more when it has them, so quantity x price gives the amount."""
    return f"{value:,.{max(_decimals(value), 2)}f} {currency}".strip()


def format_quantity(value: Decimal) -> str:
    return f"{value:,.{_decimals(value)}f}"


@dataclass(frozen=True)
class Item:
    description: str
    quantity: Decimal
    unit_price: Decimal

    @property
    def amount(self) -> Decimal:
        return money(self.quantity * self.unit_price)


@dataclass
class Company:
    name: str = "Your Company"
    address: str = ""
    email: str = ""
    phone: str = ""
    website: str = ""
    currency: str = "USD"
    tax_rate: Decimal = Decimal("0")  # 0.16 means 16 %
    tax_label: str = "Tax"
    payment_days: int = 30
    payment_details: str = ""  # bank account, IBAN… printed at the bottom
    invoice_prefix: str = "INV"

    @classmethod
    def load(cls, path: Path) -> Company:
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"))
        except UnicodeDecodeError:
            raise ValueError(f"{path.name} is not saved as UTF-8") from None
        except json.JSONDecodeError as error:
            raise ValueError(f"{path.name} is not valid JSON: {error}") from None
        if not isinstance(data, dict):
            raise ValueError(f'{path.name} must hold one JSON object, e.g. {{"name": "Bright Pixel Studio"}}')
        unknown = set(data) - set(cls.__dataclass_fields__)
        if unknown:
            raise ValueError(f"Unknown setting(s) in {path.name}: {', '.join(sorted(unknown))}")
        if "tax_rate" in data:
            try:
                data["tax_rate"] = Decimal(str(data["tax_rate"]))
            except InvalidOperation:
                raise ValueError("tax_rate must be a fraction between 0 and 1, e.g. 0.16 for 16 %") from None
            if data["tax_rate"].is_nan() or not Decimal("0") <= data["tax_rate"] < Decimal("1"):
                raise ValueError("tax_rate must be a fraction between 0 and 1, e.g. 0.16 for 16 %")
        if "payment_days" in data:
            days = str(data["payment_days"]).strip()
            if not days.isdecimal() or int(days) < 1:
                raise ValueError("payment_days must be a whole number of days, at least 1")
            data["payment_days"] = int(days)
        for name in set(data) - {"tax_rate", "payment_days"}:
            data[name] = "" if data[name] is None else str(data[name])
        return cls(**data)

    def save(self, path: Path) -> None:
        data = asdict(self)
        data["tax_rate"] = float(self.tax_rate)
        path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


class Status(str, Enum):
    """Where the payment of an invoice stands."""

    AWAITING = "awaiting"  # to be paid within a period, e.g. 30 days
    UNPAID = "unpaid"  # to be paid now (due on receipt)
    PAID = "paid"  # already paid: the invoice works as a receipt

    @property
    def label(self) -> str:
        return {"awaiting": "Awaiting payment", "unpaid": "Unpaid", "paid": "Paid"}[self.value]

    @classmethod
    def parse(cls, text: str) -> Status | None:
        """A status as people write it in a spreadsheet; None for an empty cell."""
        key = " ".join(str(text or "").lower().replace("_", " ").replace("-", " ").split())
        if not key:
            return None
        for status, words in STATUS_WORDS.items():
            if key in words:
                return status
        raise ValueError(f"status {str(text).strip()!r} is not known (use Paid, Unpaid or Awaiting payment)")


STATUS_WORDS = {
    Status.PAID: {"paid", "paid in full", "yes", "y", "true", "1", "done", "settled", "received", "مدفوع", "مدفوعة"},
    Status.UNPAID: {"unpaid", "not paid", "no", "n", "false", "0", "due", "due now", "due on receipt",
                    "غير مدفوع", "غير مدفوعة"},
    Status.AWAITING: {"awaiting", "awaiting payment", "pending", "open", "sent", "outstanding", "later",
                      "بانتظار الدفع", "قيد الانتظار"},
}


@dataclass
class Invoice:
    number: str
    customer_name: str
    customer_email: str = ""
    customer_address: str = ""
    issue_date: date = field(default_factory=date.today)
    due_date: date | None = None
    items: list[Item] = field(default_factory=list)
    notes: str = ""
    tax_rate: Decimal = Decimal("0")
    status: Status = Status.AWAITING
    paid_date: date | None = None
    auto_number: bool = False  # numbered by this tool, not by the orders file

    def set_status(self, status: Status, days: int | None = None, paid_date: date | None = None) -> None:
        """Change the status and keep the dates consistent with it.

        Awaiting payment: due `days` after the issue date. Unpaid: due on the issue date. Paid: no due date.
        """
        if status is Status.AWAITING:
            if days is None:
                days = self.payment_days or 30
            if days < 1:
                raise ValueError("the payment period must be at least 1 day")
            self.due_date = self.issue_date + timedelta(days=days)
            self.paid_date = None
        elif status is Status.UNPAID:
            self.due_date, self.paid_date = self.issue_date, None
        else:
            self.due_date, self.paid_date = None, paid_date or self.paid_date
        self.status = status

    @property
    def payment_days(self) -> int | None:
        """Days between the issue date and the due date, e.g. 30."""
        return (self.due_date - self.issue_date).days if self.due_date else None

    def is_overdue(self, today: date | None = None) -> bool:
        return self.status is not Status.PAID and self.due_date is not None and self.due_date < (today or date.today())

    @property
    def badge(self) -> str:
        """The status as printed on the invoice: PAID, AWAITING PAYMENT, UNPAID or OVERDUE."""
        return "OVERDUE" if self.is_overdue() else self.status.label.upper()

    @property
    def amount_due(self) -> Decimal:
        return Decimal("0.00") if self.status is Status.PAID else self.total

    @property
    def payment_message(self) -> str:
        """One sentence about payment, printed on the invoice and used in e-mails."""
        if self.status is Status.PAID:
            when = f" on {self.paid_date:%d %B %Y}" if self.paid_date else ""
            return f"Paid in full{when}. Thank you!"
        if self.status is Status.UNPAID or not self.due_date:
            return "Payment is due on receipt."
        days = f"{self.payment_days} day{'' if self.payment_days == 1 else 's'}"
        return f"Please pay within {days}, by {self.due_date:%d %B %Y}."

    @property
    def subtotal(self) -> Decimal:
        return money(sum((item.amount for item in self.items), Decimal("0")))

    @property
    def tax(self) -> Decimal:
        return money(self.subtotal * self.tax_rate)

    @property
    def total(self) -> Decimal:
        return self.subtotal + self.tax

    @property
    def file_stem(self) -> str:
        """A safe file name such as "INV-2026-0001 - Acme Ltd"."""
        name = UNSAFE_FILENAME.sub("", self.customer_name).strip(" .") or "customer"
        number = UNSAFE_FILENAME.sub("-", self.number).strip(" .") or "invoice"  # numbers like 2026/001 are common
        return f"{number} - {name}"[:120].rstrip(" .")
