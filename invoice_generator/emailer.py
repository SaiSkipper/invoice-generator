"""E-mails invoices with the PDF attached.

Two modes:
- preview: every message is saved as an .eml file (open it with any mail program). Nothing is sent.
- send:    messages go out through an SMTP server, e.g. Gmail with an App Password.

SMTP settings are read from environment variables or a .env file, never from code:
    SMTP_HOST=smtp.gmail.com
    SMTP_PORT=587
    SMTP_USER=you@gmail.com
    SMTP_PASSWORD=your-app-password
    SMTP_FROM=Your Company <you@gmail.com>     (optional, defaults to SMTP_USER)
"""

from __future__ import annotations

import json
import os
import re
import smtplib
import socket
import ssl
from collections.abc import Callable, Iterator, Mapping
from contextlib import contextmanager
from dataclasses import dataclass, field, replace
from email.headerregistry import Address
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from pathlib import Path
from string import Formatter

from .models import EMAIL, Company, Invoice, format_money

SETTING_NAMES = ("SMTP_HOST", "SMTP_PORT", "SMTP_USER", "SMTP_PASSWORD", "SMTP_FROM")


@dataclass(frozen=True)
class SmtpSettings:
    host: str
    port: int
    user: str
    password: str = field(repr=False)  # never printed
    sender: str

    @classmethod
    def from_env(cls, env: Mapping[str, str] | None = None, dotenv: Path | None = Path(".env")) -> SmtpSettings:
        values = dict(read_dotenv(dotenv)) if dotenv else {}
        values.update({k: v for k, v in (env if env is not None else os.environ).items() if k in SETTING_NAMES})
        missing = [name for name in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD") if not values.get(name)]
        if missing:
            raise ValueError(f"E-mail is not set up. Missing: {', '.join(missing)} (see .env.example)")
        try:
            port = int(values.get("SMTP_PORT") or 587)
        except ValueError:
            raise ValueError("SMTP_PORT must be a number, usually 587") from None
        return cls(values["SMTP_HOST"], port, values["SMTP_USER"], values["SMTP_PASSWORD"],
                   values.get("SMTP_FROM") or values["SMTP_USER"])


def read_dotenv(path: Path) -> dict[str, str]:
    """Minimal .env reader: KEY=VALUE lines, # comments, optional quotes."""
    if not path.is_file():
        return {}
    values = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]  # only the outer pair: a sender like "Studio "Pixel"" keeps its quotes
        values[key.strip()] = value
    return values


def save_dotenv(path: Path, values: Mapping[str, str]) -> Path:
    """Write KEY=VALUE lines that read_dotenv() reads back."""
    path.parent.mkdir(parents=True, exist_ok=True)
    lines = ["# E-mail settings for Invoice Generator. Keep this file private."]
    lines += [f'{key}="{value}"' for key, value in values.items() if value]
    path.touch(mode=0o600)  # it holds a password: only for this user (Windows protects the home folder itself)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


@dataclass(frozen=True)
class Provider:
    name: str
    domains: tuple[str, ...]
    host: str
    port: int
    password_url: str  # where the account owner creates an App Password


PROVIDERS = (
    Provider("Gmail", ("gmail.com", "googlemail.com"), "smtp.gmail.com", 465,
             "https://myaccount.google.com/apppasswords"),
    Provider("Outlook", ("outlook.com", "hotmail.com", "live.com", "msn.com"), "smtp.office365.com", 587,
             "https://account.microsoft.com/security"),
    Provider("Yahoo", ("yahoo.com", "ymail.com"), "smtp.mail.yahoo.com", 465,
             "https://login.yahoo.com/account/security"),
    Provider("iCloud", ("icloud.com", "me.com", "mac.com"), "smtp.mail.me.com", 587, "https://account.apple.com"),
    Provider("Zoho", ("zoho.com", "zohomail.com"), "smtp.zoho.com", 465, "https://accounts.zoho.com/home#security"),
)


# Providers whose servers also accept SSL on port 465, used when port 587 is blocked.
SSL_HOSTS = {"smtp.gmail.com", "smtp.mail.yahoo.com", "smtp.zoho.com"}

COUNTRY_BRANDS = {"yahoo", "hotmail", "outlook", "live"}  # also yahoo.co.uk, hotmail.fr, live.nl…


def detect_provider(email: str) -> Provider | None:
    """The mail provider for an address, from its domain: you@hotmail.com → Outlook.

    Country versions such as yahoo.co.uk or hotmail.fr are matched by their first part.
    """
    if "@" not in email:
        return None
    domain = email.strip().rsplit("@", 1)[1].lower()
    brand = domain.split(".")[0]
    for provider in PROVIDERS:
        if domain in provider.domains:
            return provider
        if brand in COUNTRY_BRANDS and brand in {d.split(".")[0] for d in provider.domains}:
            return provider
    return None


def settings_values(email: str, password: str, name: str = "", host: str = "",
                    port: str | int = "") -> dict[str, str]:
    """Check what a person typed into a settings form and turn it into SMTP_* values.

    An empty server or port is taken from the provider of the address (Gmail, Outlook…).
    """
    email = email.strip()
    if not EMAIL.match(email):
        raise ValueError("Enter your full e-mail address, e.g. you@gmail.com")
    provider = detect_provider(email)
    host = (host or "").strip() or (provider.host if provider else "")
    if not host:
        raise ValueError("Enter the server (SMTP) of your e-mail provider, e.g. smtp.example.com")
    port = str(port).strip() or (provider.port if provider else 587)
    password = password.strip()
    if "gmail" in host:
        password = password.replace(" ", "")  # Google shows App Passwords as "abcd efgh ijkl mnop"
    if not password:
        raise ValueError("Enter the password (for Gmail: an App Password, not your normal password)")
    try:
        port = int(str(port).strip() or 587)
    except ValueError:
        raise ValueError("Port must be a number, usually 587") from None
    return {"SMTP_HOST": host, "SMTP_PORT": str(port), "SMTP_USER": email, "SMTP_PASSWORD": password,
            "SMTP_FROM": formataddr((name.strip(), email)) if name.strip() else email}


# --------------------------------------------------------------------------- the message text

# What can be used in a message, with an example shown in the app.
PLACEHOLDERS = {
    "customer_name": "Café Nour",
    "invoice_number": "INV-2026-0001",
    "total": "707.58 JOD",
    "amount_due": "707.58 JOD (0.00 JOD when paid)",
    "status": "Awaiting payment / Paid / Unpaid",
    "payment_message": "Please pay within 30 days, by 04 January 2027.",
    "due_date": "04 January 2027",
    "issue_date": "05 December 2026",
    "company_name": "Bright Pixel Studio",
}
DEFAULT_SUBJECT = "Invoice {invoice_number} from {company_name}"
DEFAULT_BODY = """Dear {customer_name},

Please find attached invoice {invoice_number} for {total}.
{payment_message}

If you have any questions, just reply to this e-mail.

Kind regards,
{company_name}"""


def message_values(invoice: Invoice, company: Company) -> dict[str, str]:
    return {
        "customer_name": invoice.customer_name,
        "invoice_number": invoice.number,
        "total": format_money(invoice.total, company.currency),
        "amount_due": format_money(invoice.amount_due, company.currency),
        "status": invoice.status.label,
        "payment_message": invoice.payment_message,
        "due_date": f"{invoice.due_date:%d %B %Y}" if invoice.due_date else "on receipt",
        "issue_date": f"{invoice.issue_date:%d %B %Y}",
        "company_name": company.name,
    }


@dataclass
class MessageTemplate:
    """The subject and text of the e-mails, with {placeholders} filled in per invoice."""

    subject: str = DEFAULT_SUBJECT
    body: str = DEFAULT_BODY

    def check(self) -> None:
        """Raise ValueError for a misspelled placeholder or a lone brace, before anything is sent."""
        if not self.subject.strip():
            raise ValueError("The subject is empty")
        if not self.body.strip():
            raise ValueError("The message is empty")
        for part in (self.subject, self.body):
            try:
                names = [name for _, name, _, _ in Formatter().parse(part) if name is not None]
            except ValueError:
                raise ValueError("A { or } has no partner. Placeholders look like {customer_name}; "
                                 "to write a brace itself, type it twice: {{ or }}") from None
            unknown = sorted({n for n in names if n not in PLACEHOLDERS})
            if unknown:
                raise ValueError(f"Unknown placeholder {', '.join('{' + n + '}' for n in unknown)}. "
                                 f"You can use: {', '.join('{' + n + '}' for n in PLACEHOLDERS)}")

    def render(self, invoice: Invoice, company: Company) -> tuple[str, str]:
        self.check()
        values = message_values(invoice, company)
        subject = " ".join(self.subject.format_map(values).split())  # a subject must be one line
        return subject, self.body.format_map(values).strip() + "\n"

    @classmethod
    def load(cls, path: Path) -> MessageTemplate:
        """Read a saved message, or the default one when there is none yet."""
        if not path.is_file():
            return cls()
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            template = cls(str(data["subject"]), str(data["body"]))
        except (json.JSONDecodeError, KeyError, TypeError) as error:
            raise ValueError(f"{path.name} is not a valid message file ({error})") from None
        template.check()
        return template

    def save(self, path: Path) -> Path:
        self.check()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps({"subject": self.subject, "body": self.body}, indent=2, ensure_ascii=False),
                        encoding="utf-8")
        return path


def text_to_html(text: str) -> str:
    """Plain text as simple HTML: blank lines start a paragraph, single line breaks stay."""
    paragraphs = [p for p in text.strip().split("\n\n") if p.strip()]
    return "\n".join(f"<p>{_html(p.strip()).replace(chr(10), '<br>')}</p>" for p in paragraphs)


def build_message(invoice: Invoice, company: Company, pdf_path: Path, sender: str,
                  template: MessageTemplate | None = None) -> EmailMessage:
    if not invoice.customer_email:
        raise ValueError(f"{invoice.customer_name} has no e-mail address")
    subject, body = (template or MessageTemplate()).render(invoice, company)

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = sender
    # Address quotes the name, so a comma or <...> in a name from the spreadsheet cannot add a recipient
    message["To"] = Address(display_name=invoice.customer_name, addr_spec=invoice.customer_email.strip())
    if company.email:
        message["Reply-To"] = company.email
    message["Date"] = formatdate(localtime=True)
    message["Message-ID"] = make_msgid(domain=sender.rsplit("@", 1)[-1].strip(">") or "localhost")
    message.set_content(body)
    message.add_alternative(text_to_html(body), subtype="html")
    message.add_attachment(pdf_path.read_bytes(), maintype="application", subtype="pdf", filename=pdf_path.name)
    return message


def _html(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _file_name(text: str) -> str:
    """Text made safe as a Windows file name: no folders, no characters Windows refuses."""
    text = re.sub(r'[\\/|<>"?*\x00-\x1f]', "-", text.replace(":", ""))
    return text.strip(" .")[:150] or "message"


def save_previews(messages: list[EmailMessage], folder: Path) -> list[Path]:
    """Save messages as .eml files instead of sending them.

    Previews from an earlier run are removed first, so the folder shows exactly what would be sent now.
    """
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.glob("*.eml"):
        old.unlink()
    paths = []
    for index, message in enumerate(messages, start=1):
        path = folder / f"{index:02d} - {_file_name(message['Subject'])}.eml"
        path.write_bytes(bytes(message))
        paths.append(path)
    return paths


@dataclass(frozen=True)
class SendResult:
    recipient: str
    ok: bool
    error: str = ""


# Errors that mean "nothing came back", typical when a network or antivirus blocks port 587.
BLOCKED = (TimeoutError, socket.timeout, ConnectionError, smtplib.SMTPServerDisconnected)


def _open(settings: SmtpSettings, smtp_factory: Callable[..., smtplib.SMTP] | None, timeout: float
          ) -> smtplib.SMTP:
    """Connect, encrypt and log in. SSL on port 465, STARTTLS on any other port."""
    context = ssl.create_default_context()
    if settings.port == 465:
        server = (smtp_factory or smtplib.SMTP_SSL)(settings.host, settings.port, timeout=timeout, context=context)
    else:
        server = (smtp_factory or smtplib.SMTP)(settings.host, settings.port, timeout=timeout)
    try:
        if settings.port != 465:
            server.starttls(context=context)
        server.login(settings.user, settings.password)
    except BaseException:
        server.close()
        raise
    return server


@contextmanager
def connect(settings: SmtpSettings, smtp_factory: Callable[..., smtplib.SMTP] | None = None) -> Iterator[smtplib.SMTP]:
    """A logged-in, encrypted connection.

    Some networks block port 587: the connection opens but the server never answers. For providers that
    also offer SSL on port 465 (Gmail, Yahoo, Zoho), that port is tried before giving up.
    """
    fallback = settings.port != 465 and settings.host in SSL_HOSTS
    try:
        server = _open(settings, smtp_factory, timeout=15 if fallback else 30)
    except BLOCKED:
        if not fallback:
            raise
        server = _open(replace(settings, port=465), smtp_factory, timeout=30)
    try:
        yield server
    finally:
        try:
            server.quit()
        except (smtplib.SMTPException, OSError):
            server.close()  # the messages are already handed over: a rude goodbye is not a failure


def explain_error(error: Exception) -> str:
    """Turn SMTP and network errors into advice a person can act on."""
    if isinstance(error, smtplib.SMTPAuthenticationError):
        return ("The server refused the e-mail address or password. For Gmail, use an App Password "
                "(https://myaccount.google.com/apppasswords), not your normal password.")
    if isinstance(error, socket.gaierror):
        return "Could not find the e-mail server. Check the server name and your internet connection."
    if isinstance(error, BLOCKED):
        return ("The e-mail server did not answer. Your network or antivirus may block this port: try port 465 "
                "(or 587) in E-mail settings, and check your internet connection.")
    return str(error) or error.__class__.__name__


def send_test(settings: SmtpSettings, smtp_factory: Callable[..., smtplib.SMTP] | None = None) -> str:
    """Send a short message to the account itself, to check the settings. Returns the address."""
    message = EmailMessage()
    message["Subject"] = "Invoice Generator: test e-mail"
    message["From"] = settings.sender
    message["To"] = settings.user
    message["Date"] = formatdate(localtime=True)
    message.set_content("Your e-mail settings work. Invoice Generator can now send invoices from this address.\n")
    with connect(settings, smtp_factory) as server:
        server.send_message(message)
    return settings.user


def send_all(messages: list[EmailMessage], settings: SmtpSettings,
             smtp_factory: Callable[..., smtplib.SMTP] | None = None) -> list[SendResult]:
    """Send over one connection. A failure for one recipient does not stop the others."""
    results = []
    with connect(settings, smtp_factory) as server:
        for message in messages:
            try:
                server.send_message(message)
                results.append(SendResult(message["To"], True))
            except (smtplib.SMTPException, OSError, ValueError) as error:
                results.append(SendResult(message["To"], False, str(error)))
    return results
