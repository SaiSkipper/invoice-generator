from __future__ import annotations

import smtplib
import socket
from pathlib import Path

import pytest

from invoice_generator.emailer import (
    SmtpSettings,
    build_message,
    detect_provider,
    explain_error,
    read_dotenv,
    save_dotenv,
    save_previews,
    send_all,
    send_test,
    settings_values,
)
from invoice_generator.pdf import create_pdf

ENV = {"SMTP_HOST": "smtp.example.com", "SMTP_USER": "me@example.com", "SMTP_PASSWORD": "secret"}


def test_settings_from_env():
    settings = SmtpSettings.from_env(ENV, dotenv=None)
    assert (settings.host, settings.port, settings.sender) == ("smtp.example.com", 587, "me@example.com")
    assert "secret" not in repr(settings)


def test_settings_missing_values():
    with pytest.raises(ValueError, match="SMTP_PASSWORD"):
        SmtpSettings.from_env({"SMTP_HOST": "h", "SMTP_USER": "u"}, dotenv=None)
    with pytest.raises(ValueError, match="587"):
        SmtpSettings.from_env({**ENV, "SMTP_PORT": "abc"}, dotenv=None)


def test_dotenv_file(tmp_path: Path):
    path = tmp_path / ".env"
    path.write_text('# comment\nSMTP_HOST="smtp.gmail.com"\nSMTP_USER=me@gmail.com\nSMTP_PASSWORD=\'abcd\'\n'
                    "SMTP_PORT=465\n", encoding="utf-8")
    assert read_dotenv(path)["SMTP_HOST"] == "smtp.gmail.com"
    settings = SmtpSettings.from_env({}, dotenv=path)
    assert (settings.password, settings.port) == ("abcd", 465)
    assert read_dotenv(tmp_path / "missing") == {}


def test_build_message(tmp_path: Path, invoice, company):
    pdf = create_pdf(invoice, company, tmp_path)
    message = build_message(invoice, company, pdf, "Studio <me@example.com>")
    assert message["To"] == "Acme Ltd <ap@acme.example>"
    assert message["Subject"] == "Invoice INV-2026-0001 from Test Studio"
    assert message["Reply-To"] == "billing@studio.example"
    assert "498.78 JOD" in message.get_body(("plain",)).get_content()
    (attachment,) = list(message.iter_attachments())
    assert attachment.get_filename() == pdf.name
    assert attachment.get_content() == pdf.read_bytes()


def test_build_message_needs_email(tmp_path: Path, invoice, company):
    pdf = create_pdf(invoice, company, tmp_path)
    invoice.customer_email = ""
    with pytest.raises(ValueError, match="no e-mail"):
        build_message(invoice, company, pdf, "me@example.com")


def test_save_previews(tmp_path: Path, invoice, company):
    message = build_message(invoice, company, create_pdf(invoice, company, tmp_path), "me@example.com")
    folder = tmp_path / "preview"
    folder.mkdir()
    (folder / "05 - an old preview.eml").write_text("old", encoding="utf-8")
    (folder / "notes.txt").write_text("not ours", encoding="utf-8")
    (path,) = save_previews([message], folder)
    assert sorted(p.name for p in folder.iterdir()) == [path.name, "notes.txt"]  # old previews are gone
    assert path.name == "01 - Invoice INV-2026-0001 from Test Studio.eml"
    assert b"Subject: Invoice INV-2026-0001" in path.read_bytes()


class FakeSMTP:
    instances: list[FakeSMTP] = []

    def __init__(self, host, port, timeout, **kwargs):
        self.host, self.port, self.sent, self.calls = host, port, [], []
        FakeSMTP.instances.append(self)

    def quit(self):
        self.calls.append("quit")

    def starttls(self, context):
        self.calls.append("starttls")

    def login(self, user, password):
        self.calls.append(f"login {user}")

    def send_message(self, message):
        if "bad" in message["To"]:
            raise smtplib.SMTPRecipientsRefused({message["To"]: (550, b"no such user")})
        self.sent.append(message["To"])


def test_send_all_uses_one_connection_and_reports_failures(tmp_path: Path, invoice, company):
    pdf = create_pdf(invoice, company, tmp_path)
    good = build_message(invoice, company, pdf, "me@example.com")
    invoice.customer_email = "bad@acme.example"
    bad = build_message(invoice, company, pdf, "me@example.com")
    FakeSMTP.instances.clear()

    results = send_all([bad, good], SmtpSettings.from_env(ENV, dotenv=None), smtp_factory=FakeSMTP)

    (server,) = FakeSMTP.instances
    assert server.calls == ["starttls", "login me@example.com", "quit"]
    assert server.sent == ["Acme Ltd <ap@acme.example>"]
    assert [r.ok for r in results] == [False, True]


def test_settings_values_from_a_form():
    values = settings_values(" me@gmail.com ", "abcd efgh ijkl mnop", "Bright Pixel")
    assert values == {"SMTP_HOST": "smtp.gmail.com", "SMTP_PORT": "465", "SMTP_USER": "me@gmail.com",
                      "SMTP_PASSWORD": "abcdefghijklmnop", "SMTP_FROM": "Bright Pixel <me@gmail.com>"}
    assert settings_values("me@outlook.com", "pass word", host="smtp.office365.com")["SMTP_PASSWORD"] == "pass word"
    with pytest.raises(ValueError, match="full e-mail"):
        settings_values("me", "x")
    with pytest.raises(ValueError, match="App Password"):
        settings_values("me@gmail.com", "  ")
    with pytest.raises(ValueError, match="Port"):
        settings_values("me@gmail.com", "x", port="abc")


def test_saved_settings_read_back(tmp_path: Path):
    values = settings_values("me@gmail.com", "abcd efgh", 'Studio "Pixel"')
    path = save_dotenv(tmp_path / "sub" / "email.env", values)
    settings = SmtpSettings.from_env({}, dotenv=path)
    assert (settings.user, settings.password, settings.port) == ("me@gmail.com", "abcdefgh", 465)
    assert settings.sender == values["SMTP_FROM"]


def test_send_test_mails_the_account_itself():
    FakeSMTP.instances.clear()
    assert send_test(SmtpSettings.from_env(ENV, dotenv=None), smtp_factory=FakeSMTP) == "me@example.com"
    (server,) = FakeSMTP.instances
    assert server.sent == ["me@example.com"] and "starttls" in server.calls


def test_port_465_uses_ssl_without_starttls():
    FakeSMTP.instances.clear()
    send_test(SmtpSettings.from_env({**ENV, "SMTP_PORT": "465"}, dotenv=None), smtp_factory=FakeSMTP)
    assert FakeSMTP.instances[0].calls == ["login me@example.com", "quit"]


def test_explain_error():
    assert "App Password" in explain_error(smtplib.SMTPAuthenticationError(535, b"bad"))
    assert "server name" in explain_error(socket.gaierror())
    assert "port" in explain_error(TimeoutError())


@pytest.mark.parametrize("email, provider", [
    ("me@gmail.com", "Gmail"), ("Me@GoogleMail.com", "Gmail"), ("me@hotmail.com", "Outlook"),
    ("me@hotmail.fr", "Outlook"), ("me@live.nl", "Outlook"), ("me@yahoo.co.uk", "Yahoo"),
    ("me@icloud.com", "iCloud"), ("me@company.jo", None), ("me@me.org", None), ("not an address", None),
])
def test_detect_provider(email, provider):
    found = detect_provider(email)
    assert (found.name if found else None) == provider


def test_server_follows_the_address():
    outlook = settings_values("me@hotmail.com", "pw")
    assert (outlook["SMTP_HOST"], outlook["SMTP_PORT"]) == ("smtp.office365.com", "587")
    own = settings_values("me@company.jo", "pw", host="mail.company.jo", port="465")
    assert (own["SMTP_HOST"], own["SMTP_PORT"]) == ("mail.company.jo", "465")
    with pytest.raises(ValueError, match="server"):
        settings_values("me@company.jo", "pw")


class BlockedPort587(FakeSMTP):
    """Like a network that lets the connection open on 587 but never lets the server answer."""

    def __init__(self, host, port, timeout, **kwargs):
        if port == 587:
            raise smtplib.SMTPServerDisconnected("Connection unexpectedly closed: timed out")
        super().__init__(host, port, timeout, **kwargs)


def test_blocked_587_falls_back_to_465_for_gmail():
    FakeSMTP.instances.clear()
    settings = SmtpSettings.from_env({**ENV, "SMTP_HOST": "smtp.gmail.com", "SMTP_PORT": "587"}, dotenv=None)
    send_test(settings, smtp_factory=BlockedPort587)
    (server,) = FakeSMTP.instances
    assert server.port == 465 and server.calls == ["login me@example.com", "quit"]  # SSL, so no STARTTLS


def test_no_fallback_for_servers_without_ssl_port():
    settings = SmtpSettings.from_env({**ENV, "SMTP_HOST": "smtp.office365.com", "SMTP_PORT": "587"}, dotenv=None)
    with pytest.raises(smtplib.SMTPServerDisconnected) as caught:
        send_test(settings, smtp_factory=BlockedPort587)
    assert "port 465" in explain_error(caught.value)


def test_failed_login_closes_the_connection():
    class WrongPassword(FakeSMTP):
        closed = False

        def login(self, user, password):
            raise smtplib.SMTPAuthenticationError(535, b"bad")

        def close(self):
            WrongPassword.closed = True

    with pytest.raises(smtplib.SMTPAuthenticationError):
        send_test(SmtpSettings.from_env(ENV, dotenv=None), smtp_factory=WrongPassword)
    assert WrongPassword.closed


@pytest.mark.parametrize("name", ["Smith, John", "Bob <thief@evil.example>, Ann"])
def test_customer_name_cannot_add_recipients(tmp_path: Path, invoice, company, name):
    # The name comes from a spreadsheet: a comma or angle brackets in it must stay part of the name.
    invoice.customer_name = name
    message = build_message(invoice, company, create_pdf(invoice, company, tmp_path), "me@example.com")

    addresses = message["To"].addresses
    assert [a.addr_spec for a in addresses] == ["ap@acme.example"]
    assert addresses[0].display_name == name


def test_preview_names_are_safe_file_names(tmp_path: Path, invoice, company):
    # The subject can carry a customer's name; on Windows \ ? * " < > | can't be in a file name.
    invoice.customer_name = r'A\B?*"<x>|'
    message = build_message(invoice, company, create_pdf(invoice, company, tmp_path), "me@example.com")
    message.replace_header("Subject", r'Invoice for ..\..\A\B?*"<x>|')
    folder = tmp_path / "preview"

    (path,) = save_previews([message], folder)

    assert path.parent == folder and path.exists()


def test_a_rude_goodbye_does_not_hide_what_was_sent(invoice, company, tmp_path):
    class Rude(FakeSMTP):
        def quit(self):
            raise smtplib.SMTPResponseException(451, b"busy")

        def close(self):
            pass

    settings = SmtpSettings.from_env(ENV, dotenv=None)
    message = build_message(invoice, company, create_pdf(invoice, company, tmp_path), settings.sender)
    assert [r.ok for r in send_all([message], settings, smtp_factory=Rude)] == [True]
