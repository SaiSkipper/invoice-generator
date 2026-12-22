from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from invoice_generator.loader import _excel_text, give_numbers, load_orders, make_item, parse_date
from invoice_generator.models import Company, Invoice
from invoice_generator.numbers import parse_decimal, uses_decimal_comma

from .conftest import SAMPLE_DIR, TODAY, write

HEADER = "Customer,Email,Address,Description,Quantity,Unit Price,Notes\n"


def test_parse_decimal_accepts_common_formats():
    assert parse_decimal("1,200.50", "price") == Decimal("1200.50")
    assert parse_decimal("$45", "price") == Decimal("45")
    with pytest.raises(ValueError, match="'two' is not a number"):
        parse_decimal("two", "price")


@pytest.mark.parametrize(("text", "number"), [
    ("1200,50", "1200.50"), ("1.200,50", "1200.50"), ("1,200", "1200"), ("1.200", "1.200"), ("0,125", "0.125"),
    ("1.200.000", "1200000"), ("1,00,000", "100000"), ("1 200,5", "1200.5"), ("1'200.50", "1200.50"),
    ("د.أ 350", "350"), ("350 د.أ", "350"), ("Rs.100", "100"), ("JOD 1.5", "1.5"), ("$.50", "0.50"),
    ("٣٥٠", "350"), ("٣٫٥", "3.5"), ("١٬٢٠٠٫٥", "1200.5"), ("7.5 hours", "7.5"), ("45€", "45"),
    ("-5", "-5"), ("- $5", "-5"), ("$-5", "-5"), ("(20)", "-20"), ("20-", "-20"),
])
def test_numbers_as_people_type_them(text, number):
    assert parse_decimal(text, "price") == Decimal(number)


@pytest.mark.parametrize("text", ["5 m2", "10 x 5", "1e5", "12/5", "1,2,3", "1.2.3", "50%", "1 2", "3-4", "nan", "(5",
                                  "1,20,50", "1.200,50.3"])
def test_numbers_are_never_guessed(text):
    with pytest.raises(ValueError, match="is not a number"):
        parse_decimal(text, "price")


def test_empty_number_is_missing():
    with pytest.raises(ValueError, match="price is missing"):
        parse_decimal("  ", "price")


def test_a_file_with_decimal_commas(tmp_path: Path, company):
    assert uses_decimal_comma(["12,50", "3"]) and not uses_decimal_comma(["1,200", "3"])
    assert not uses_decimal_comma(["12,50", "3.25"])  # both: each number speaks for itself
    path = write(tmp_path / "o.csv", "Customer;Item;Qty;Price\nA;x;1;12,50\nA;y;1;1.250\nA;z;1,125;8\n")
    (invoice,) = load_orders(path, company, today=TODAY).invoices
    assert [i.amount for i in invoice.items] == [Decimal("12.50"), Decimal("1250.00"), Decimal("9.00")]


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


def test_give_numbers_skips_numbers_of_the_file(company):
    invoices = [Invoice("", "A"), Invoice("INV-2026-0008", "B"), Invoice("", "C")]
    give_numbers(invoices, company, 7, TODAY)
    assert [i.number for i in invoices] == ["INV-2026-0007", "INV-2026-0008", "INV-2026-0009"]
    give_numbers(invoices, company, 1, TODAY)  # again, from another start: only the automatic ones change
    assert [i.number for i in invoices] == ["INV-2026-0001", "INV-2026-0008", "INV-2026-0002"]


def test_rows_of_two_customers_never_share_an_invoice(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Invoice,Customer,Email,Item,Qty,Price\n"
                                     "7,Acme,,x,1,10\n7,Beta,,y,1,99\n"
                                     "8,Gamma,g@x.example,x,1,10\n8,Gamma,G@X.example,y,1,5\n")
    result = load_orders(path, company, today=TODAY)
    assert [(i.number, i.subtotal) for i in result.invoices] == [("8", Decimal("15.00"))]
    assert result.issues[0].reason == "invoice 7 belongs to Acme, not Beta"

    path = write(tmp_path / "o.csv", "Customer,Email,Item,Qty,Price\nSam,a@x.example,x,1,10\nSam,b@y.example,y,1,99\n")
    result = load_orders(path, company, today=TODAY)
    assert not result.invoices and "already has the e-mail address a@x.example" in result.issues[0].reason


def test_item_without_customer_holds_back_the_invoice_above(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Customer,Item,Qty,Price\nAcme,x,1,10\n,y,1,99\nBeta,x,1,10\n,,,109\n")
    result = load_orders(path, company, today=TODAY)
    assert [i.customer_name for i in result.invoices] == ["Beta"]  # the last row is a total, not an item
    assert [i.row for i in result.issues] == [3, 5, 0]


def test_csv_encodings(tmp_path: Path, company):
    text = "Customer\tItem\tQty\tPrice\nمقهى نور\tشعار\t1\t10\n"
    path = tmp_path / "o.csv"
    path.write_bytes(text.encode("utf-16"))  # Excel's "Unicode Text"
    assert load_orders(path, company, today=TODAY).invoices[0].customer_name == "مقهى نور"
    path.write_bytes(text.encode("cp1256"))
    with pytest.raises(ValueError, match="CSV UTF-8"):
        load_orders(path, company, today=TODAY)


def test_apostrophes_do_not_confuse_the_csv_reader(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Customer,Item,Qty,Price\nJoe's,'Early bird' menu,1,10\nJoe's,Kids' menu,2,5\n")
    (invoice,) = load_orders(path, company, today=TODAY).invoices
    assert [i.description for i in invoice.items] == ["'Early bird' menu", "Kids' menu"]


def test_excel_cells_as_text():
    assert [_excel_text(v) for v in (39.989999999999995, 1e-05, 200.0, 0.0, 1e20, None)] == \
        ["39.99", "0.00001", "200", "0", "100000000000000000000", ""]


def test_excel_errors_are_not_printed_on_invoices(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Customer,Item,Qty,Price,Notes\nAcme,#N/A,1,10,\nBeta,x\x0b,1,10,#REF!\nC,x\x0b,1,1,\n")
    result = load_orders(path, company, today=TODAY)
    assert [(i.customer_name, i.items[0].description) for i in result.invoices] == [("C", "x")]
    assert "Excel error (#N/A)" in result.issues[0].reason


def test_due_on_the_invoice_date(tmp_path: Path, company):
    path = write(tmp_path / "o.csv", "Customer,Item,Qty,Price,Due date,Terms\nA,x,1,10,2026-12-05,\nB,x,1,10,,2 weeks\n"
                                     "C,x,1,10,,Net 15\n")
    result = load_orders(path, company, today=TODAY)
    assert result.invoices[0].due_date == TODAY and result.invoices[0].payment_message == "Payment is due on receipt."
    assert result.invoices[1].payment_days == 15
    assert "must be a number of days" in result.issues[0].reason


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


def test_json_empty_fields_and_repeated_numbers(tmp_path: Path, company):
    item = '"items": [{"description": "Logo", "unit_price": 0.1}]'
    path = write(tmp_path / "o.json", '[{"customer": {"name": "A", "email": null, "address": null}, "notes": null, '
                 f'"number": 5, {item}}}, {{"customer": "B", "number": 5, {item}}}]')
    result = load_orders(path, company, today=TODAY)
    (invoice,) = result.invoices
    assert (invoice.number, invoice.customer_email, invoice.customer_address, invoice.notes) == ("5", "", "", "")
    assert invoice.items[0].unit_price == Decimal("0.1")
    assert result.issues[0].reason == "invoice number 5 is used twice"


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
        ["Dana", "dana@example.com", "Website", 1, 200, date(2026, 11, 30)],
        ["Dana", None, "Hosting", 12, 4.5, None],
        [None, None, None, None, None, None],
        ["Beta", "", "Logo", "two", 50, None],
    ])
    result = load_orders(path, company, today=TODAY)
    (dana,) = result.invoices
    assert dana.customer_email == "dana@example.com"
    assert dana.issue_date == date(2026, 11, 30)
    assert [str(i.quantity) for i in dana.items] == ["1", "12"]
    assert dana.subtotal == Decimal("254.00")
    assert result.issues[0].row == 6  # the same row number Excel shows
    assert "'two' is not a number" in result.issues[0].reason


def test_excel_problems(tmp_path: Path, company):
    with pytest.raises(ValueError, match="Missing column"):
        load_orders(excel(tmp_path / "a.xlsx", [["Name", "Total"], ["x", 1]]), company)
    with pytest.raises(ValueError, match="empty"):
        load_orders(excel(tmp_path / "b.xlsx", []), company)
    with pytest.raises(ValueError, match="could not be opened"):
        load_orders(write(tmp_path / "c.xlsx", "not really excel"), company)
