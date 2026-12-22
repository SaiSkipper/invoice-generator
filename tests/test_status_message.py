"""Payment status (paid / unpaid / awaiting payment) and the editable e-mail message."""

from __future__ import annotations

import json
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from invoice_generator.cli import main
from invoice_generator.emailer import MessageTemplate, build_message
from invoice_generator.loader import load_orders, parse_days
from invoice_generator.models import Status
from invoice_generator.pdf import create_pdf, read_invoice_pdf
from invoice_generator.word import due_line, invoice_values

from .conftest import SAMPLE_DIR, TODAY, write

COMPANY = str(SAMPLE_DIR / "company.json")


# --------------------------------------------------------------------------- the model

def test_status_parse_accepts_common_words():
    assert Status.parse("Paid") is Status.PAID
    assert Status.parse(" yes ") is Status.PAID
    assert Status.parse("مدفوعة") is Status.PAID
    assert Status.parse("Due on receipt") is Status.UNPAID
    assert Status.parse("Awaiting payment") is Status.AWAITING
    assert Status.parse("pending") is Status.AWAITING
    assert Status.parse("") is None
    with pytest.raises(ValueError):
        Status.parse("maybe")


def test_set_status_keeps_dates_consistent(invoice):
    invoice.set_status(Status.AWAITING, 30)
    assert invoice.due_date == date(2027, 1, 4) and invoice.payment_days == 30
    assert invoice.payment_message == "Please pay within 30 days, by 04 January 2027."

    invoice.set_status(Status.UNPAID)
    assert invoice.due_date == invoice.issue_date
    assert invoice.payment_message == "Payment is due on receipt."

    invoice.set_status(Status.PAID, paid_date=date(2026, 12, 6))
    assert invoice.due_date is None and invoice.amount_due == Decimal("0.00")
    assert invoice.payment_message == "Paid in full on 06 December 2026. Thank you!"

    with pytest.raises(ValueError):
        invoice.set_status(Status.AWAITING, 0)


def test_overdue_only_when_not_paid(invoice):
    invoice.set_status(Status.AWAITING, 14)
    assert not invoice.is_overdue(TODAY)
    assert invoice.is_overdue(date(2027, 1, 1))
    invoice.set_status(Status.PAID)
    assert not invoice.is_overdue(date(2030, 1, 1))


# --------------------------------------------------------------------------- reading orders

def test_sample_orders_have_all_three_statuses(company):
    result = load_orders(SAMPLE_DIR / "orders.csv", company, today=TODAY)
    statuses = {i.customer_name: i.status for i in result.invoices}
    assert statuses["Café Nour"] is Status.PAID
    assert statuses["Atlas Travel"] is Status.UNPAID
    green = next(i for i in result.invoices if i.customer_name == "Green Leaf Market")
    assert green.status is Status.AWAITING and green.payment_days == 14
    paid = next(i for i in result.invoices if i.customer_name == "Café Nour")
    assert paid.paid_date == date(2026, 12, 1)


def test_csv_payment_columns(tmp_path: Path, company):
    path = write(tmp_path / "o.csv",
                 "Customer,Description,Quantity,Unit Price,Due date,Paid on,Status\n"
                 "A,Work,1,10,2026-12-25,,\n"        # due date -> awaiting 20 days
                 "B,Work,1,10,,2026-12-02,\n"        # paid date only -> paid
                 "C,Work,1,10,,,\n"                  # nothing -> company default (14 days)
                 "D,Work,1,10,2026-11-01,,\n")       # due before the invoice date -> error
    result = load_orders(path, company, today=TODAY)
    by_name = {i.customer_name: i for i in result.invoices}
    assert by_name["A"].status is Status.AWAITING and by_name["A"].payment_days == 20
    assert by_name["B"].status is Status.PAID and by_name["B"].paid_date == date(2026, 12, 2)
    assert by_name["C"].payment_days == 14
    assert "D" not in by_name
    assert result.issues[0].row == 5 and "before the invoice date" in result.issues[0].reason


def test_json_payment_keys(tmp_path: Path, company):
    path = tmp_path / "o.json"
    path.write_text(json.dumps([
        {"customer": "A", "items": [{"description": "x", "unit_price": 5}], "status": "unpaid"},
        {"customer": "B", "items": [{"description": "x", "unit_price": 5}], "due_in_days": 7},
        {"customer": "C", "items": [{"description": "x", "unit_price": 5}], "status": "nonsense"},
    ]), encoding="utf-8")
    result = load_orders(path, company, today=TODAY)
    assert [i.status for i in result.invoices] == [Status.UNPAID, Status.AWAITING]
    assert result.invoices[1].payment_days == 7
    assert len(result.issues) == 1


def test_parse_days():
    assert parse_days("14") == 14 and parse_days(30.0) == 30 and parse_days("") is None
    for bad in ("0", "2.5", "-3"):
        with pytest.raises(ValueError):
            parse_days(bad)


# --------------------------------------------------------------------------- documents

def test_pdf_shows_status_badge(tmp_path: Path, invoice, company):
    invoice.set_status(Status.PAID, paid_date=TODAY)
    summary = read_invoice_pdf(create_pdf(invoice, company, tmp_path / "paid"))
    assert summary.status == "PAID" and summary.is_paid

    invoice.issue_date = date.today()  # unpaid is due on its issue date: one in the past would print OVERDUE
    invoice.set_status(Status.UNPAID)
    assert read_invoice_pdf(create_pdf(invoice, company, tmp_path / "unpaid")).status == "UNPAID"


def test_word_values_follow_status(invoice, company, monkeypatch):
    invoice.set_status(Status.AWAITING, 14)
    monkeypatch.setattr(type(invoice), "is_overdue", lambda self: False)
    values = invoice_values(invoice, company)
    assert values["status"] == "AWAITING PAYMENT" and values["due_line"] == "Due: 19 December 2026"
    monkeypatch.setattr(type(invoice), "is_overdue", lambda self: True)
    assert invoice_values(invoice, company)["status"] == "OVERDUE"  # as on the PDF
    monkeypatch.undo()
    assert values["payment_details"] == company.payment_details

    invoice.set_status(Status.PAID, paid_date=TODAY)
    values = invoice_values(invoice, company)
    assert values["due_line"] == "Paid: 05 December 2026" and values["payment_details"] == ""
    invoice.set_status(Status.UNPAID)
    assert due_line(invoice) == "Due on receipt"


def test_cli_read_shows_what_is_still_to_be_paid(tmp_path: Path, capsys):
    main(["create", str(SAMPLE_DIR / "orders.csv"), "-c", COMPANY, "-o", str(tmp_path), "--no-word"])
    capsys.readouterr()
    assert main(["read", str(tmp_path)]) == 0
    out = capsys.readouterr().out
    assert "Paid" in out and "Unpaid" in out
    assert "Still to be paid" in out and "4,164.40 JOD" in out


# --------------------------------------------------------------------------- the e-mail message

def test_default_message_mentions_payment(invoice, company):
    invoice.set_status(Status.PAID, paid_date=TODAY)
    subject, body = MessageTemplate().render(invoice, company)
    assert subject == "Invoice INV-2026-0001 from Test Studio"
    assert "Dear Acme Ltd," in body and "Paid in full on 05 December 2026" in body


def test_message_check_finds_mistakes():
    with pytest.raises(ValueError, match="Unknown placeholder {customer}"):
        MessageTemplate("Hi", "Dear {customer}").check()
    with pytest.raises(ValueError, match="no partner"):
        MessageTemplate("Hi {invoice_number", "x").check()
    with pytest.raises(ValueError, match="subject is empty"):
        MessageTemplate("  ", "x").check()
    MessageTemplate("Hi", "Use {{braces}} like this").check()  # doubled braces are fine


def test_message_subject_is_one_line(invoice, company):
    subject, _ = MessageTemplate("Invoice\n{invoice_number}", "x").render(invoice, company)
    assert subject == "Invoice INV-2026-0001"


def test_message_save_and_load(tmp_path: Path):
    path = tmp_path / "app" / "message.json"
    assert MessageTemplate.load(path) == MessageTemplate()  # nothing saved yet
    MessageTemplate("Bill {invoice_number}", "مرحبا {customer_name}").save(path)
    assert MessageTemplate.load(path) == MessageTemplate("Bill {invoice_number}", "مرحبا {customer_name}")
    write(path, "{not json")
    with pytest.raises(ValueError, match="not a valid message file"):
        MessageTemplate.load(path)


def test_build_message_uses_template(tmp_path: Path, invoice, company):
    pdf = create_pdf(invoice, company, tmp_path)
    template = MessageTemplate("Your bill {invoice_number}", "Hello {customer_name}, you owe {amount_due}.")
    message = build_message(invoice, company, pdf, "me@studio.example", template)
    assert message["Subject"] == "Your bill INV-2026-0001"
    text = message.get_body(("plain",)).get_content()
    assert "Hello Acme Ltd, you owe 498.78 JOD." in text


def test_cli_message_option(tmp_path: Path, capsys):
    message = tmp_path / "message.json"
    MessageTemplate("Fattura {invoice_number}", "Ciao {customer_name}").save(message)
    out = tmp_path / "out"
    assert main(["create", str(SAMPLE_DIR / "orders.csv"), "-c", COMPANY, "-o", str(out), "--no-word",
                 "--email", "preview", "--message", str(message)]) == 0
    emails = list((out / "email-preview").glob("*.eml"))
    assert emails and all("Fattura INV-" in p.read_text(encoding="utf-8") for p in emails)


# --------------------------------------------------------------------------- the app

def test_app_change_status(tmp_path: Path, window):
    from invoice_generator.gui import App

    app = App(window)
    app.load(SAMPLE_DIR / "orders.csv")
    app.folder_var.set(str(tmp_path))
    app.create()
    assert app.output is not None

    atlas = next(i for i, inv in enumerate(app.result.invoices) if inv.customer_name == "Atlas Travel")
    app.table.tree.selection_set(str(atlas))
    window.update()
    assert app.status_var.get() == "Unpaid"

    app.status_var.set(Status.AWAITING.label)
    app.days_var.set("10")
    app.change_status()
    invoice = app.result.invoices[atlas]
    assert invoice.status is Status.AWAITING and invoice.payment_days == 10
    # the files on disk still show the old status, so they have to be created again before e-mailing
    assert app.output is None and str(app.email_button.cget("state")) == "disabled"

    app.status_var.set(Status.PAID.label)
    app.change_status(everyone=True)
    assert all(i.status is Status.PAID and i.paid_date for i in app.result.invoices)


def test_message_dialog_inserts_previews_and_saves(tmp_path: Path, monkeypatch, window):
    from invoice_generator import gui

    monkeypatch.setattr(gui, "MESSAGE_FILE", tmp_path / "message.json")
    app = gui.App(window)
    app.load(SAMPLE_DIR / "orders.csv")
    closed = []
    dialog = gui.MessageDialog(app, app.result.invoices[0], on_close=lambda: closed.append(True))

    dialog.body.delete("1.0", "end")
    dialog.body.insert("1.0", "Hi ")
    dialog.last_field = dialog.body
    dialog.body.mark_set("insert", "end-1c")
    dialog.insert("customer_name")
    assert "Hi Café Nour" in dialog.preview.get("1.0", "end")

    dialog.body.insert("end", " {oops}")
    dialog.update_preview()
    assert "Unknown placeholder" in dialog.error.cget("text")
    dialog.save()  # refused: nothing written, dialog stays open
    assert not gui.MESSAGE_FILE.exists() and not closed

    dialog.reset()
    assert dialog.error.cget("text") == ""
    dialog.save()
    assert closed and gui.load_message() == MessageTemplate()
