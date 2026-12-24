from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest

from invoice_generator.cli import main
from invoice_generator.gui import company_from_form, issue_text
from invoice_generator.loader import Issue

from .conftest import SAMPLE_DIR

COMPANY = str(SAMPLE_DIR / "company.json")


def test_cli_create_merge_and_preview(tmp_path: Path, capsys):
    code = main(["create", str(SAMPLE_DIR / "orders.csv"), "-c", COMPANY, "-o", str(tmp_path), "--merge",
                 "--email", "preview"])
    out = capsys.readouterr().out
    assert code == 0
    assert "Created 5 invoice(s)" in out and "5,498.38 JOD" in out and "Nova Fitness" in out
    assert len(list(tmp_path.glob("*.docx"))) == 5
    assert len(list(tmp_path.glob("*.pdf"))) == 6  # 5 invoices + All invoices.pdf
    assert len(list((tmp_path / "email-preview").glob("*.eml"))) == 5


def test_a_number_is_not_used_for_two_customers(tmp_path: Path, capsys):
    orders = tmp_path / "o.csv"
    orders.write_text("Customer,Item,Qty,Price\nAcme,x,1,10\n", encoding="utf-8")
    out = tmp_path / "out"
    assert main(["create", str(orders), "-o", str(out)]) == 0
    assert main(["create", str(orders), "-o", str(out)]) == 0  # the same orders again: the files are made anew
    orders.write_text("Customer,Item,Qty,Price\nBeta,x,1,10\n", encoding="utf-8")
    capsys.readouterr()
    assert main(["create", str(orders), "-o", str(out)]) == 1
    assert "--start 2" in capsys.readouterr().err
    assert main(["create", str(orders), "-o", str(out), "--start", "2"]) == 0
    assert len(list(out.glob("*.pdf"))) == 2


def test_cli_read_does_not_count_merged_file_twice(tmp_path: Path, capsys):
    main(["create", str(SAMPLE_DIR / "orders.csv"), "-c", COMPANY, "-o", str(tmp_path), "--merge", "--no-word"])
    capsys.readouterr()
    assert main(["read", str(tmp_path)]) == 0
    assert "Total of 5 invoice(s)" in capsys.readouterr().out


def test_cli_errors(tmp_path: Path, capsys):
    assert main(["create", str(tmp_path / "missing.csv")]) == 1
    assert "invoice-generator:" in capsys.readouterr().err
    assert main(["read", str(tmp_path)]) == 1


def test_cli_send_needs_settings(tmp_path: Path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)  # no .env here
    for name in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD"):
        monkeypatch.delenv(name, raising=False)
    code = main(["create", str(SAMPLE_DIR / "orders.json"), "-c", COMPANY, "-o", "out", "--email", "send"])
    assert code == 1 and "not set up" in capsys.readouterr().err


def test_cli_template(tmp_path: Path, capsys):
    assert main(["template", str(tmp_path / "mine.docx")]) == 0
    assert "invoice_number" in capsys.readouterr().out


def test_company_from_form():
    company = company_from_form({"name": "Studio", "tax_rate": "16%", "payment_days": "10", "currency": "EUR"})
    assert (company.tax_rate, company.payment_days, company.currency) == (Decimal("0.16"), 10, "EUR")
    with pytest.raises(ValueError, match="name"):
        company_from_form({"name": " "})
    with pytest.raises(ValueError, match="between 0 and 100"):
        company_from_form({"name": "S", "tax_rate": "150"})
    with pytest.raises(ValueError, match="number"):
        company_from_form({"name": "S", "tax_rate": "abc"})


def test_issue_text():
    assert issue_text([Issue(3, "bad price"), Issue(0, "held back")]) == "Row 3: bad price\nheld back"


def test_app_smoke(tmp_path: Path, window):
    from invoice_generator.gui import App

    app = App(window)
    app.load(SAMPLE_DIR / "orders.csv")
    assert len(app.table.tree.get_children()) == len(app.result.invoices)
    app.folder_var.set(str(tmp_path))
    app.create()
    assert app.output is not None and str(app.email_button.cget("state")) == "normal"
    assert (tmp_path / "All invoices.pdf").is_file()
    window.update()


def test_load_smtp_prefers_saved_app_settings(tmp_path: Path, monkeypatch):
    from invoice_generator import gui
    from invoice_generator.emailer import save_dotenv, settings_values

    monkeypatch.chdir(tmp_path)
    for name in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD", "SMTP_PORT", "SMTP_FROM"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setattr(gui, "SMTP_FILE", tmp_path / "app" / "email.env")
    assert gui.load_smtp() is None
    save_dotenv(tmp_path / ".env", settings_values("env@gmail.com", "x"))
    assert gui.load_smtp().user == "env@gmail.com"
    save_dotenv(gui.SMTP_FILE, settings_values("app@gmail.com", "y"))
    assert gui.load_smtp().user == "app@gmail.com"


def test_email_settings_dialog_saves(tmp_path: Path, monkeypatch, window):
    from invoice_generator import gui

    monkeypatch.setattr(gui, "SMTP_FILE", tmp_path / "email.env")
    monkeypatch.chdir(tmp_path)
    for name in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD", "SMTP_PORT", "SMTP_FROM"):
        monkeypatch.delenv(name, raising=False)
    app = gui.App(window)
    dialog = gui.EmailSettingsDialog(app)
    dialog.email.insert(0, "not-an-address")
    dialog.save()
    assert "full e-mail" in dialog.result.cget("text") and not gui.SMTP_FILE.exists()
    dialog.email.delete(0, "end")
    dialog.email.insert(0, "me@gmail.com")
    dialog.password.insert(0, "abcd efgh ijkl mnop")
    dialog.save()
    assert gui.load_smtp().password == "abcdefghijklmnop"
    assert "me@gmail.com" in app.status.get()


def test_run_in_background_reports_result_and_errors(window):
    import time

    from invoice_generator.gui import run_in_background

    calls = []
    run_in_background(window, lambda: 42, lambda result, error: calls.append((result, error)))
    run_in_background(window, lambda: 1 / 0, lambda result, error: calls.append((result, type(error))))
    deadline = time.monotonic() + 5
    while len(calls) < 2 and time.monotonic() < deadline:
        window.update()
        time.sleep(0.02)
    assert sorted(calls, key=str) == sorted([(42, None), (None, ZeroDivisionError)], key=str)


def test_email_settings_fill_in_server_for_the_provider(tmp_path: Path, monkeypatch, window):
    from invoice_generator import gui

    monkeypatch.setattr(gui, "SMTP_FILE", tmp_path / "email.env")
    monkeypatch.chdir(tmp_path)
    for name in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD", "SMTP_PORT", "SMTP_FROM"):
        monkeypatch.delenv(name, raising=False)
    dialog = gui.EmailSettingsDialog(gui.App(window))

    dialog.email.insert(0, "me@hotmail.com")
    dialog.update_provider()
    assert (dialog.host.get(), dialog.port.get()) == ("smtp.office365.com", "587")
    assert "Outlook" in dialog.provider_label.cget("text")

    dialog.host.delete(0, "end")
    dialog.host.insert(0, "my.own.server")  # a manual change survives more typing in the same address
    dialog.update_provider()
    assert dialog.host.get() == "my.own.server"

    dialog.email.delete(0, "end")
    dialog.email.insert(0, "me@gmail.com")
    dialog.update_provider()
    assert dialog.host.get() == "smtp.gmail.com"

    dialog.email.delete(0, "end")
    dialog.email.insert(0, "me@company.jo")
    dialog.update_provider()
    assert "company.jo SMTP settings" in dialog.provider_label.cget("text")
    assert dialog.host.get() == ""  # Gmail's server does not apply to company.jo
    dialog.close()


def test_plural():
    from invoice_generator.gui import plural

    assert (plural(1, "e-mail"), plural(2, "e-mail"), plural(0, "e-mail")) == ("1 e-mail", "2 e-mails", "0 e-mails")


def test_email_dialog_send_button_follows_settings(tmp_path: Path, monkeypatch, window):
    from invoice_generator import gui
    from invoice_generator.emailer import save_dotenv, settings_values

    monkeypatch.setattr(gui, "SMTP_FILE", tmp_path / "email.env")
    monkeypatch.chdir(tmp_path)
    for name in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD", "SMTP_PORT", "SMTP_FROM"):
        monkeypatch.delenv(name, raising=False)
    app = gui.App(window)
    app.load(SAMPLE_DIR / "orders.csv")
    app.folder_var.set(str(tmp_path / "out"))
    app.create()

    dialog = gui.EmailDialog(app, app.output, tmp_path / "out")
    assert dialog.send_button.cget("text") == "Send 5 e-mails"
    assert dialog.send_button.instate(["disabled"])
    monkeypatch.setattr(gui, "open_path", lambda path: None)
    dialog.preview()
    assert len(list((tmp_path / "out" / "email-preview").glob("*.eml"))) == 5

    save_dotenv(gui.SMTP_FILE, settings_values("me@gmail.com", "x"))
    dialog = gui.EmailDialog(app, app.output, tmp_path / "out")
    assert not dialog.send_button.instate(["disabled"])
    assert "me@gmail.com" in dialog.smtp_note.cget("text")
    dialog.destroy()


def test_app_first_number_and_settings_keep_statuses(tmp_path: Path, monkeypatch, window):
    from invoice_generator import gui
    from invoice_generator.models import Status

    app = gui.App(window)
    app.load(SAMPLE_DIR / "orders.csv")
    app.folder_var.set(str(tmp_path))
    app.create()
    app.table.tree.selection_set("1")
    window.update()
    app.status_var.set("Paid")
    app.change_status()
    app.set_company(app.company)  # as Company settings… does
    assert app.result.invoices[1].status is Status.PAID and app.result.invoices[2].status is not Status.PAID

    orders = tmp_path / "next.csv"
    orders.write_text("Customer,Item,Qty,Price\nSomeone new,x,1,10\n", encoding="utf-8")
    app.load(orders)
    asked = []
    monkeypatch.setattr(gui.messagebox, "askyesno", lambda *a, **k: asked.append(a[1]) or True)
    app.create()
    assert "Start at 6 instead?" in asked[0]
    assert app.result.invoices[0].number.endswith("-0006") and app.start_var.get() == "6"
    assert len(list(tmp_path.glob("*-0006 - Someone new.pdf"))) == 1


def test_sent_invoices_are_not_sent_again(tmp_path: Path, monkeypatch, window):
    import time

    from invoice_generator import gui
    from invoice_generator.emailer import SendResult, save_dotenv, settings_values

    monkeypatch.setattr(gui, "SMTP_FILE", tmp_path / "email.env")
    save_dotenv(gui.SMTP_FILE, settings_values("me@gmail.com", "x"))
    app = gui.App(window)
    app.load(SAMPLE_DIR / "orders.csv")
    app.folder_var.set(str(tmp_path / "out"))
    app.create()
    batches = []

    def fake_send(messages, settings):
        batches.append(messages)
        return [SendResult(str(m["To"]), index != 1 or len(batches) > 1) for index, m in enumerate(messages)]

    monkeypatch.setattr(gui, "send_all", fake_send)
    monkeypatch.setattr(gui.messagebox, "askyesno", lambda *a, **k: True)
    monkeypatch.setattr(gui.messagebox, "askyesnocancel", lambda *a, **k: True)
    told = []
    monkeypatch.setattr(gui.messagebox, "showinfo", lambda *a, **k: told.append(a[1]))
    for expected in (5, 1):
        dialog = gui.EmailDialog(app, app.output, tmp_path / "out")
        dialog.send()
        if expected == 1:
            dialog.destroy()  # closed while sending: the result is still told
        count, deadline = len(told), time.monotonic() + 5
        while len(told) == count and time.monotonic() < deadline:
            window.update()
            time.sleep(0.02)
        assert len(batches[-1]) == expected
    assert told[0].startswith("4 e-mails sent.") and told[1] == "1 e-mail sent."
    assert len(app.output.sent) == 5


def test_an_unexpected_error_is_shown_once(monkeypatch):
    import types

    from invoice_generator import gui as module

    shown = []
    window = types.SimpleNamespace()
    module.show_errors(window)
    error = ValueError("odd file")

    def showerror(title, text):
        shown.append(text)
        window.report_callback_exception(ValueError, error, None)  # it repeats while the message is open

    monkeypatch.setattr(module.messagebox, "showerror", showerror)
    window.report_callback_exception(ValueError, error, None)
    assert len(shown) == 1 and "ValueError: odd file" in shown[0]
