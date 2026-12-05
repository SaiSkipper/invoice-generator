from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest

from invoice_generator.models import Company, Invoice, Item, format_money, format_quantity, money


def test_money_rounds_half_up():
    assert money(Decimal("2.345")) == Decimal("2.35")
    assert money(Decimal("2.344")) == Decimal("2.34")


def test_no_float_errors():
    item = Item("x", Decimal("3"), Decimal("0.1"))
    assert item.amount == Decimal("0.30")


def test_format_money_and_quantity():
    assert format_money(Decimal("1234.5"), "JOD") == "1,234.50 JOD"
    assert format_money(Decimal("7")) == "7.00"
    assert format_quantity(Decimal("2")) == "2"
    assert format_quantity(Decimal("1.50")) == "1.5"


def test_invoice_totals(invoice):
    assert invoice.subtotal == Decimal("429.98")
    assert invoice.tax == Decimal("68.80")  # 429.98 * 0.16 = 68.7968
    assert invoice.total == Decimal("498.78")


def test_file_stem_removes_unsafe_characters(invoice):
    invoice.customer_name = 'A/B: "Shop"?'
    assert invoice.file_stem == "INV-2026-0001 - AB Shop"


def test_company_round_trip(tmp_path: Path, company):
    path = tmp_path / "company.json"
    company.save(path)
    assert Company.load(path) == company


def test_company_rejects_unknown_keys_and_bad_tax(tmp_path: Path):
    path = tmp_path / "c.json"
    path.write_text('{"name": "X", "colour": "red"}', encoding="utf-8")
    with pytest.raises(ValueError, match="colour"):
        Company.load(path)
    path.write_text('{"name": "X", "tax_rate": 16}', encoding="utf-8")
    with pytest.raises(ValueError, match="fraction"):
        Company.load(path)
