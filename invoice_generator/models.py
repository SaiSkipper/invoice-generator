"""Invoices, line items and the issuing company.

Money is stored as Decimal, never float: 0.1 + 0.2 must be exactly 0.30 on an invoice.
"""

from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

CENT = Decimal("0.01")
EMAIL = re.compile(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$")
UNSAFE_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def money(value: Decimal) -> Decimal:
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def format_money(value: Decimal, currency: str = "") -> str:
    text = f"{money(value):,.2f}"
    return f"{text} {currency}".strip()


def format_quantity(value: Decimal) -> str:
    return f"{value:,.2f}".rstrip("0").rstrip(".") if value != value.to_integral() else f"{value:,.0f}"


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
            data = json.loads(path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as error:
            raise ValueError(f"{path.name} is not valid JSON: {error}") from None
        unknown = set(data) - set(cls.__dataclass_fields__)
        if unknown:
            raise ValueError(f"Unknown setting(s) in {path.name}: {', '.join(sorted(unknown))}")
        if "tax_rate" in data:
            data["tax_rate"] = Decimal(str(data["tax_rate"]))
            if not Decimal("0") <= data["tax_rate"] < Decimal("1"):
                raise ValueError("tax_rate must be a fraction between 0 and 1, e.g. 0.16 for 16 %")
        return cls(**data)

    def save(self, path: Path) -> None:
        data = asdict(self)
        data["tax_rate"] = float(self.tax_rate)
        path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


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
        return f"{self.number} - {name}"[:120]
