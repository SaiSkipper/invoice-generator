from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from invoice_generator.loader import Numberer, load_orders, make_item, parse_date, parse_decimal
from invoice_generator.models import Company

from .conftest import SAMPLE_DIR, TODAY, write

HEADER = "Customer,Email,Address,Description,Quantity,Unit Price,Notes\n"


def test_parse_decimal_accepts_common_formats():
    assert parse_decimal("1,200.50", "price") == Decimal("1200.50")
    assert parse_decimal("$45", "price") == Decimal("45")
    with pytest.raises(ValueError, match="'two' is not a number"):
        parse_decimal("two", "price")


def test_parse_date_formats():
    assert parse_date("2026-12-01") == date(2026, 12, 1)
    assert parse_date("01/12/2026") == date(2026, 12, 1)
    assert parse_date("") is None
    with pytest.raises(ValueError):
        parse_date("tomorrow")


def test_make_item_validation():
    with pytest.raises(ValueError, match="more than 0"):
        make_item("x", "0", "5")
    with pytest.raises(ValueError, match="negative"):
        make_item("x", "1", "-5")
    with pytest.raises(ValueError, match="description"):
        make_item("", "1", "5")


def test_numberer():
    numbers = Numberer("INV", 7, 2026)
    assert [numbers(), numbers()] == ["INV-2026-0007", "INV-2026-0008"]


def test_csv_groups_rows_per_customer(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", HEADER +
                 "Acme,ap@acme.example,Street 5\\nIrbid,Logo,1,350,Hi\n"
                 "Beta,,,Website,1,1000,\n"
                 "acme,,,Cards,2,40,\n")
    result = load_orders(path, company, today=TODAY)
    assert not result.issues
    acme, beta = result.invoices
    assert acme.number == "INV-2026-0001" and beta.number == "INV-2026-0002"
    assert len(acme.items) == 2 and acme.customer_address == "Street 5\nIrbid"
    assert acme.due_date == date(2026, 12, 19)  # 14 payment days
    assert acme.tax_rate == Decimal("0.16")
    assert beta.customer_email == ""


def test_csv_semicolons_and_aliases(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Client;Service;Hours;Rate\nAcme;Support;3;25\n")
    (invoice,) = load_orders(path, company, today=TODAY).invoices
    assert invoice.subtotal == Decimal("75.00")


def test_csv_holds_back_invoice_with_broken_row(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", HEADER +
                 "Acme,,,Logo,1,350,\n"
                 "Beta,,,Website,1,1000,\n"
                 "Beta,,,Hosting,1,two,\n"
                 "Gamma,bad@mail,,Ads,1,10,\n")
    result = load_orders(path, company, today=TODAY)
    assert [i.customer_name for i in result.invoices] == ["Acme"]
    assert result.invoices[0].number == "INV-2026-0001"
    reasons = [(i.row, i.reason) for i in result.issues]
    assert (4, "unit price 'two' is not a number") in reasons
    assert any(row == 5 and "e-mail" in reason for row, reason in reasons)
    assert (0, "no invoice created for Beta: fix the row(s) above first") in reasons


def test_csv_missing_columns(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Customer,Description\nAcme,Logo\n")
    with pytest.raises(ValueError, match="quantity, unit_price"):
        load_orders(path, company)


def test_csv_with_arabic_headers(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "العميل,البريد الالكتروني,العنوان,الوصف,الكميه,سعر الوحدة,ملاحظات\n"
                                     "مقهى نور,a@nour.example,عمّان,تصميم شعار,2,150,شكراً\n")
    result = load_orders(path, company)
    assert not result.issues
    invoice = result.invoices[0]
    assert (invoice.customer_name, invoice.customer_email, invoice.notes) == ("مقهى نور", "a@nour.example", "شكراً")
    assert invoice.items[0].description == "تصميم شعار" and invoice.subtotal == Decimal("300")


def test_json_orders(tmp_path: Path, company):
    path = write(tmp_path / "o.json", '{"invoices": ['
                 '{"customer": "Acme", "items": [{"description": "Logo", "unit_price": 100}]},'
                 '{"customer": {"name": ""}, "items": []},'
                 '{"customer": "Beta", "date": "2026-11-01", "items": [{"description": "X", "quantity": 2, '
                 '"unit_price": 5}]}]}')
    result = load_orders(path, company, start=10, today=TODAY)
    assert [i.number for i in result.invoices] == ["INV-2026-0010", "INV-2026-0011"]
    assert result.invoices[1].issue_date == date(2026, 11, 1)
    assert result.issues[0].row == 2


def test_unsupported_file(tmp_path: Path, company):
    with pytest.raises(ValueError, match="Unsupported"):
        load_orders(write(tmp_path / "o.pdf", ""), company)
    with pytest.raises(ValueError, match="save it as .xlsx"):
        load_orders(write(tmp_path / "o.xls", ""), company)


def test_sample_data_loads():
    company = Company.load(SAMPLE_DIR / "company.json")
    result = load_orders(SAMPLE_DIR / "orders.csv", company, today=TODAY)
    assert len(result.invoices) == 5
    assert sum(i.total for i in result.invoices) == Decimal("5498.38")
    assert any("Nova Fitness" in i.reason for i in result.issues)
    assert len(load_orders(SAMPLE_DIR / "orders.json", company).invoices) == 2


def excel(path: Path, rows: list[list], sheet: str = "Orders") -> Path:
    from openpyxl import Workbook

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet
    for row in rows:
        worksheet.append(row)
    workbook.save(path)
    return path


def test_excel_orders(tmp_path: Path, company):
    path = excel(tmp_path / "orders.xlsx", [
        [],  # an empty first row is skipped: the header is the first row with something in it
        ["Customer", "Email", "Description", "Qty", "Unit Price", "Date"],
        ["Hamza", "hamza@example.com", "Website", 1, 200, date(2026, 11, 30)],
        ["Hamza", None, "Hosting", 12, 4.5, None],
        [None, None, None, None, None, None],
        ["Beta", "", "Logo", "two", 50, None],
    ])
    result = load_orders(path, company, today=TODAY)
    (hamza,) = result.invoices
    assert hamza.customer_email == "hamza@example.com"
    assert hamza.issue_date == date(2026, 11, 30)
    assert [str(i.quantity) for i in hamza.items] == ["1", "12"]
    assert hamza.subtotal == Decimal("254.00")
    assert result.issues[0].row == 6  # the same row number Excel shows
    assert "'two' is not a number" in result.issues[0].reason


def test_excel_problems(tmp_path: Path, company):
    with pytest.raises(ValueError, match="Missing column"):
        load_orders(excel(tmp_path / "a.xlsx", [["Name", "Total"], ["x", 1]]), company)
    with pytest.raises(ValueError, match="empty"):
        load_orders(excel(tmp_path / "b.xlsx", []), company)
    with pytest.raises(ValueError, match="could not be opened"):
        load_orders(write(tmp_path / "c.xlsx", "not really excel"), company)
