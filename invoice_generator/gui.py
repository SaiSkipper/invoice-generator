"""Desktop app for Invoice Generator, built with Tkinter.

Start it with:  invoice-generator-app   or   python -m invoice_generator.gui
"""

from __future__ import annotations

import os
import sys
import threading
import tkinter as tk
import traceback
import webbrowser
from collections.abc import Callable
from dataclasses import fields
from datetime import date
from decimal import Decimal
from email.utils import parseaddr
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .emailer import (
    PLACEHOLDERS,
    MessageTemplate,
    SmtpSettings,
    build_message,
    detect_provider,
    explain_error,
    save_dotenv,
    save_previews,
    send_all,
    send_test,
    settings_values,
)
from .generator import Output, create_invoices, next_free_number, used_numbers
from .loader import Issue, LoadResult, give_numbers, load_orders
from .models import Company, Invoice, Status, format_money, format_price, format_quantity
from .numbers import parse_decimal
from .pdf import BADGES, badge_text
from .word import due_line

SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"
SETTINGS_FILE = Path.home() / ".invoice-generator" / "company.json"
SMTP_FILE = Path.home() / ".invoice-generator" / "email.env"
MESSAGE_FILE = Path.home() / ".invoice-generator" / "message.json"
DEFAULT_OUTPUT = Path.home() / "Documents" / "Invoices"

COLORS = {"bg": "#f3f4f6", "card": "#ffffff", "border": "#e5e7eb", "text": "#111827", "muted": "#6b7280",
          "accent": "#2563eb", "navy": "#1f4e79", "light": "#ddebf7", "bad": "#dc2626", "good": "#16a34a"}
FONT = ("Segoe UI", 10)
FONT_BOLD = ("Segoe UI Semibold", 10)
FONT_TITLE = ("Segoe UI Semibold", 16)


# --------------------------------------------------------------------------- pure helpers


def load_company() -> tuple[Company, Path | None]:
    """The user's saved settings, else the sample company, else defaults."""
    for path in (SETTINGS_FILE, SAMPLE_DIR / "company.json"):
        if path.is_file():
            try:
                return Company.load(path), path
            except (ValueError, TypeError):
                continue
    return Company(), None


STATUS_ORDER = (Status.AWAITING, Status.UNPAID, Status.PAID)
STATUS_TAGS = {"paid": COLORS["good"], "awaiting": "#b45309", "unpaid": COLORS["bad"], "overdue": COLORS["bad"]}


def status_text(invoice: Invoice) -> str:
    """Short status for the table: "Paid", "Awaiting · 14 days", "Unpaid" or "Overdue"."""
    if invoice.is_overdue():
        return "Overdue"
    if invoice.status is Status.AWAITING:
        return f"Awaiting · {plural(invoice.payment_days or 0, 'day')}"
    return invoice.status.label


def plural(count: int, word: str) -> str:
    """1 e-mail, 2 e-mails."""
    return f"{count} {word}{'' if count == 1 else 's'}"


def issue_text(issues: list[Issue]) -> str:
    return "\n".join(f"Row {i.row}: {i.reason}" if i.row else i.reason for i in issues)


def company_from_form(values: dict[str, str]) -> Company:
    """Build a Company from the settings form. Tax is typed as a percentage (16 = 16 %)."""
    if not values.get("name", "").strip():
        raise ValueError("Company name is required")
    try:
        tax = parse_decimal(values.get("tax_rate", "").strip().rstrip("%٪") or "0", "Tax rate", True) / 100
    except ValueError:
        raise ValueError("Tax rate must be a number, e.g. 16") from None
    if not Decimal("0") <= tax < Decimal("1"):
        raise ValueError("Tax rate must be between 0 and 100")
    try:
        days = int(values.get("payment_days", "30") or 30)
    except ValueError:
        raise ValueError("Payment days must be a whole number") from None
    if days < 1:
        raise ValueError("Payment days must be at least 1")
    text_fields = {f.name for f in fields(Company)} - {"tax_rate", "payment_days"}
    return Company(tax_rate=tax, payment_days=days,
                   **{name: values.get(name, "").strip() for name in text_fields if name in values})


# --------------------------------------------------------------------------- widgets


class InvoicePreview(tk.Canvas):
    """Draws a page that looks like the PDF, scaled to the available space."""

    def __init__(self, master: tk.Misc) -> None:
        super().__init__(master, bg=COLORS["bg"], highlightthickness=0)
        self.invoice: Invoice | None = None
        self.company = Company()
        self.bind("<Configure>", lambda _e: self.redraw())

    def show(self, invoice: Invoice | None, company: Company) -> None:
        self.invoice, self.company = invoice, company
        self.redraw()

    def redraw(self) -> None:
        self.delete("all")
        width, height = self.winfo_width(), self.winfo_height()
        if self.invoice is None or width < 100:
            self.create_text(width / 2, height / 2, text="Select an invoice to preview it", fill=COLORS["muted"],
                             font=FONT)
            return
        # The page fills the width; the bottom of a long page is cut off, the important part is at the top.
        page_w = min(width - 24, 640)
        page_h = page_w * 1.414
        x0, y0 = (width - page_w) / 2, 12
        s = page_w / 595  # A4 is 595 points wide
        self.create_rectangle(x0 + 3, y0 + 3, x0 + page_w + 3, y0 + page_h + 3, fill="#d1d5db", width=0)
        self.create_rectangle(x0, y0, x0 + page_w, y0 + page_h, fill="white", outline=COLORS["border"])

        def text(x, y, value, size, bold=False, color=COLORS["text"], anchor="nw"):
            font = ("Segoe UI Semibold" if bold else "Segoe UI", max(7, round(size * s)))
            return self.create_text(x0 + x * s, y0 + y * s, text=value, font=font, fill=color, anchor=anchor)

        invoice, company = self.invoice, self.company
        money = lambda v: format_money(v, company.currency)  # noqa: E731
        text(50, 45, company.name, 18, True, COLORS["navy"])
        text(50, 80, company.address.replace("\n", "  ·  "), 8, color=COLORS["muted"])
        text(545, 42, "INVOICE", 22, True, COLORS["navy"], "ne")
        text(545, 80, f"Invoice No. {invoice.number}", 9, True, anchor="ne")
        text(545, 95, f"Date: {invoice.issue_date:%d %B %Y}", 8, color=COLORS["muted"], anchor="ne")
        text(545, 108, due_line(invoice), 8, color=COLORS["muted"], anchor="ne")
        label = badge_text(invoice)
        color, background = ("#{:02x}{:02x}{:02x}".format(*rgb) for rgb in BADGES[label])
        badge = text(541, 124, label, 7, True, color, "ne")
        left, top, right, bottom = self.bbox(badge)
        self.tag_lower(self.create_rectangle(left - 5, top - 2, right + 5, bottom + 2, fill=background, width=0),
                       badge)

        text(50, 130, "BILL TO", 7, True, COLORS["muted"])
        text(50, 142, invoice.customer_name, 11, True)
        details = "  ·  ".join(p for p in (invoice.customer_address.replace("\n", ", "), invoice.customer_email) if p)
        text(50, 160, details, 8)

        y = 190
        self.create_rectangle(x0 + 50 * s, y0 + y * s, x0 + 545 * s, y0 + (y + 20) * s, fill=COLORS["navy"], width=0)
        for x, label, anchor in ((56, "Description", "nw"), (345, "Qty", "ne"), (440, "Unit price", "ne"),
                                 (539, "Amount", "ne")):
            text(x, y + 5, label, 8, True, "white", anchor)
        y += 20
        for index, item in enumerate(invoice.items[:14]):
            if index % 2 == 0:
                self.create_rectangle(x0 + 50 * s, y0 + y * s, x0 + 545 * s, y0 + (y + 20) * s, fill="#f7f9fc",
                                      width=0)
            text(56, y + 5, item.description[:48], 8)
            text(345, y + 5, format_quantity(item.quantity), 8, anchor="ne")
            text(440, y + 5, format_price(item.unit_price, company.currency), 8, anchor="ne")
            text(539, y + 5, money(item.amount), 8, anchor="ne")
            y += 20
        y += 10
        rate = f"{invoice.tax_rate * 100:.2f}".rstrip("0").rstrip(".")
        for label, value in (("Subtotal", invoice.subtotal), (f"{company.tax_label} ({rate}%)", invoice.tax)):
            text(440, y, label, 8, color=COLORS["muted"], anchor="ne")
            text(539, y, money(value), 8, anchor="ne")
            y += 16
        self.create_rectangle(x0 + 330 * s, y0 + y * s, x0 + 545 * s, y0 + (y + 24) * s, fill=COLORS["light"],
                              width=0)
        text(440, y + 6, "TOTAL", 10, True, anchor="ne")
        text(539, y + 5, money(invoice.total), 11, True, COLORS["navy"], "ne")
        y += 50
        for title, value in (("NOTES", invoice.notes), ("PAYMENT", invoice.payment_message)):
            if value:
                text(50, y, title, 7, True, COLORS["muted"])
                text(50, y + 12, value, 8)
                y += 34 + 12 * value.count("\n")


class Table(ttk.Frame):
    def __init__(self, master: tk.Misc, columns: list[tuple[str, int, str]], height: int = 12) -> None:
        super().__init__(master)
        self.tree = ttk.Treeview(self, columns=[c[0] for c in columns], show="headings", height=height,
                                 selectmode="browse")
        for name, width, anchor in columns:
            self.tree.heading(name, text=name)
            self.tree.column(name, width=width, anchor=anchor, stretch=anchor == "w")
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")


class CompanyDialog(tk.Toplevel):
    LABELS = [("name", "Company name"), ("address", "Address"), ("email", "E-mail"), ("phone", "Phone"),
              ("website", "Website"), ("currency", "Currency"), ("tax_rate", "Tax rate (%)"),
              ("tax_label", "Tax name"), ("payment_days", "Payment within (days)"),
              ("payment_details", "Payment details"), ("invoice_prefix", "Invoice prefix")]

    def __init__(self, app: App) -> None:
        super().__init__(app.root)
        self.app = app
        self.title("Company settings")
        self.configure(bg=COLORS["bg"], padx=20, pady=16)
        self.transient(app.root)
        self.resizable(False, False)
        company = app.company
        self.widgets: dict[str, tk.Widget] = {}
        for row, (name, label) in enumerate(self.LABELS):
            ttk.Label(self, text=label).grid(row=row, column=0, sticky="nw", pady=3, padx=(0, 10))
            value = getattr(company, name)
            if name == "tax_rate":
                value = f"{value * 100:.2f}".rstrip("0").rstrip(".")
            if name in ("address", "payment_details"):
                widget = tk.Text(self, width=44, height=3, font=FONT, relief="solid", borderwidth=1)
                widget.insert("1.0", str(value))
            else:
                widget = ttk.Entry(self, width=46)
                widget.insert(0, str(value))
            widget.grid(row=row, column=1, sticky="ew", pady=3)
            self.widgets[name] = widget
        ttk.Label(self, style="Muted.TLabel", text=f"Saved to {SETTINGS_FILE}").grid(
            row=len(self.LABELS), column=0, columnspan=2, sticky="w", pady=(10, 6))
        buttons = ttk.Frame(self)
        buttons.grid(row=len(self.LABELS) + 1, column=0, columnspan=2, sticky="e")
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(buttons, text="Save", style="Accent.TButton", command=self.save).pack(side="right", padx=8)
        self.grab_set()

    def save(self) -> None:
        values = {name: (w.get("1.0", "end").strip() if isinstance(w, tk.Text) else w.get())
                  for name, w in self.widgets.items()}
        try:
            company = company_from_form(values)
        except ValueError as error:
            messagebox.showwarning("Company settings", str(error), parent=self)
            return
        SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        company.save(SETTINGS_FILE)
        self.app.set_company(company)
        self.destroy()


def run_in_background(widget: tk.Misc, work: Callable[[], object], done: Callable[[object, Exception | None], None]
                      ) -> None:
    """Run slow network work in a thread so the window does not freeze; call done() back on the Tk thread."""
    box: dict[str, object] = {}

    def target() -> None:
        try:
            box["result"] = work()
        except Exception as error:  # reported to the user by done()
            box["error"] = error

    thread = threading.Thread(target=target, daemon=True)
    thread.start()

    def check() -> None:
        if thread.is_alive():
            widget.after(100, check)
        else:
            done(box.get("result"), box.get("error"))  # type: ignore[arg-type]

    widget.after(100, check)


class EmailSettingsDialog(tk.Toplevel):
    """Where a person types their e-mail address and App Password, instead of editing a .env file."""

    def __init__(self, app: App, on_close: Callable[[], None] | None = None) -> None:
        super().__init__(app.root)
        self.app, self.on_close = app, on_close
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.title("E-mail settings")
        self.configure(bg=COLORS["bg"], padx=22, pady=18)
        self.transient(app.root)
        self.resizable(False, False)
        self.columnconfigure(1, weight=1)
        current = load_smtp()

        ttk.Label(self, text="Send invoices from your own e-mail", style="Bold.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        self.email = self._entry(1, "Your e-mail", current.user if current else "")
        self.provider_label = ttk.Label(self, style="Muted.TLabel", wraplength=380, justify="left")
        self.provider_label.grid(row=2, column=1, sticky="w", pady=(0, 6))

        self.password = self._entry(3, "App Password", current.password if current else "", secret=True)
        show = tk.BooleanVar(value=False)
        ttk.Checkbutton(self, text="Show password", variable=show,
                        command=lambda: self.password.configure(show="" if show.get() else "•")).grid(
            row=4, column=1, sticky="w")
        self.help = ttk.Label(self, style="Muted.TLabel", wraplength=380, justify="left")
        self.help.grid(row=5, column=1, sticky="w", pady=(4, 0))
        self.link = ttk.Label(self, foreground=COLORS["accent"], cursor="hand2")
        self.link.grid(row=6, column=1, sticky="w", pady=(0, 8))
        self.link.bind("<Button-1>", lambda _e: webbrowser.open(self.password_url) if self.password_url else None)

        name = parseaddr(current.sender)[0] if current else app.company.name
        self.name = self._entry(7, "Sender name", name)
        self.host = self._entry(8, "Server", current.host if current else "")
        self.port = self._entry(9, "Port", str(current.port) if current else "587")

        # Server and port follow the address: typing you@hotmail.com fills in Outlook's settings.
        # Saved settings are kept as they are until the address changes to another provider.
        self.password_url = ""
        self.provider = detect_provider(current.user) if current else None
        self.email.bind("<KeyRelease>", lambda _e: self.update_provider())
        self.email.bind("<FocusOut>", lambda _e: self.update_provider())
        self.update_provider(fill=False)

        self.result = ttk.Label(self, style="Muted.TLabel", wraplength=520, justify="left")
        self.result.grid(row=10, column=0, columnspan=2, sticky="w", pady=(12, 0))
        ttk.Label(self, text=f"Saved on this computer only, in {SMTP_FILE}", style="Muted.TLabel").grid(
            row=11, column=0, columnspan=2, sticky="w", pady=(6, 8))

        buttons = ttk.Frame(self)
        buttons.grid(row=12, column=0, columnspan=2, sticky="ew")
        self.test_button = ttk.Button(buttons, text="Send test e-mail", command=self.test)
        self.test_button.pack(side="left")
        ttk.Button(buttons, text="Cancel", command=self.close).pack(side="right")
        ttk.Button(buttons, text="Save", style="Accent.TButton", command=self.save).pack(side="right", padx=8)
        self.grab_set()

    def update_provider(self, fill: bool = True) -> None:
        email = self.email.get().strip()
        provider = detect_provider(email)
        if fill and provider and provider != self.provider:
            for entry, value in ((self.host, provider.host), (self.port, str(provider.port))):
                entry.delete(0, "end")
                entry.insert(0, value)
        if fill and not provider and self.provider and self.host.get().strip() == self.provider.host:
            self.host.delete(0, "end")  # the address left Gmail/Outlook…: their server no longer applies
        if provider or fill:
            self.provider = provider
        self.password_url = provider.password_url if provider else ""
        if provider:
            self.provider_label.configure(text=f"✓ {provider.name}: server and port are filled in for you.",
                                          style="Good.TLabel")
            self.help.configure(text=f"Use an App Password, not your normal {provider.name} password. Turn on "
                                     "2-Step Verification first, then create one:")
            self.link.configure(text=f"Create a {provider.name} App Password  ↗")
        elif "@" in email and "." in email.rsplit("@", 1)[1]:
            domain = email.rsplit("@", 1)[1]
            self.provider_label.configure(style="Muted.TLabel", text=(
                f"Enter the server and port of {domain} below. Your e-mail provider lists them, "
                f"search for \"{domain} SMTP settings\"."))
            self.help.configure(text="Use the password your provider gives for e-mail programs.")
            self.link.configure(text="")
        else:
            self.provider_label.configure(text="Gmail, Outlook, Hotmail, Yahoo, iCloud and Zoho are set up "
                                               "automatically.", style="Muted.TLabel")
            self.help.configure(text="")
            self.link.configure(text="")

    def close(self) -> None:
        self.destroy()
        if self.on_close:  # give the window that opened this one its focus back
            self.on_close()

    def _entry(self, row: int, label: str, value: str, secret: bool = False) -> ttk.Entry:
        ttk.Label(self, text=label).grid(row=row, column=0, sticky="w", pady=3, padx=(0, 12))
        entry = ttk.Entry(self, width=44, show="•" if secret else "")
        entry.insert(0, value)
        entry.grid(row=row, column=1, sticky="ew", pady=3)
        return entry

    def values(self) -> dict[str, str] | None:
        try:
            return settings_values(self.email.get(), self.password.get(), self.name.get(), self.host.get(),
                                   self.port.get())
        except ValueError as error:
            self.result.configure(text=str(error), style="Error.TLabel")
            return None

    def test(self) -> None:
        values = self.values()
        if values is None:
            return
        settings = SmtpSettings.from_env(values, dotenv=None)
        self.test_button.state(["disabled"])
        self.result.configure(text=f"Sending a test e-mail to {settings.user}…", style="Muted.TLabel")

        def done(_result: object, error: Exception | None) -> None:
            if not self.winfo_exists():
                return
            self.test_button.state(["!disabled"])
            if error:
                self.result.configure(text=f"✗ {explain_error(error)}", style="Error.TLabel")
            else:
                self.result.configure(text=f"✓ Test e-mail sent to {settings.user}. Check your inbox, then Save.",
                                      style="Good.TLabel")

        run_in_background(self, lambda: send_test(settings), done)

    def save(self) -> None:
        values = self.values()
        if values is None:
            return
        save_dotenv(SMTP_FILE, values)
        self.app.status.set(f"E-mail settings saved. Invoices will be sent from {values['SMTP_USER']}.")
        self.close()


def load_smtp() -> SmtpSettings | None:
    """Settings saved by the app, else a .env file in the current folder, else environment variables."""
    for dotenv in (SMTP_FILE, Path(".env"), None):
        if dotenv is None or dotenv.is_file():
            try:
                return SmtpSettings.from_env(dotenv=dotenv)
            except ValueError:
                continue
    return None


def load_message() -> MessageTemplate:
    """The message saved in the app, or the default one (also when the saved file is damaged)."""
    try:
        return MessageTemplate.load(MESSAGE_FILE)
    except ValueError:
        return MessageTemplate()


class MessageDialog(tk.Toplevel):
    """Edit the e-mail subject and text, with {placeholders} and a live preview for one invoice."""

    def __init__(self, app: App, example: Invoice, on_close: Callable[[], None] | None = None) -> None:
        super().__init__(app.root)
        self.app, self.example, self.on_close = app, example, on_close
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.title("E-mail message")
        self.configure(bg=COLORS["bg"], padx=20, pady=16)
        self.transient(app.root)
        self.geometry("980x640")
        self.columnconfigure(0, weight=3, uniform="m")
        self.columnconfigure(1, weight=2, uniform="m")
        self.rowconfigure(3, weight=1)
        template = load_message()

        ttk.Label(self, text="Subject", style="Bold.TLabel").grid(row=0, column=0, sticky="w")
        self.subject = ttk.Entry(self)
        self.subject.insert(0, template.subject)
        self.subject.grid(row=1, column=0, sticky="ew", pady=(2, 10), padx=(0, 16))
        ttk.Label(self, text="Message", style="Bold.TLabel").grid(row=2, column=0, sticky="w")
        self.body = tk.Text(self, font=FONT, wrap="word", relief="solid", borderwidth=1, undo=True, height=12)
        self.body.insert("1.0", template.body)
        self.body.grid(row=3, column=0, sticky="nsew", pady=(2, 0), padx=(0, 16))
        self.last_field: tk.Widget = self.body
        for widget in (self.subject, self.body):
            widget.bind("<FocusIn>", lambda e: setattr(self, "last_field", e.widget))
            widget.bind("<KeyRelease>", lambda _e: self.update_preview())

        side = ttk.Frame(self)
        side.grid(row=0, column=1, rowspan=4, sticky="nsew")
        ttk.Label(side, text="Click to insert", style="Bold.TLabel").pack(anchor="w")
        ttk.Label(side, style="Muted.TLabel", wraplength=340, justify="left",
                  text="These words are replaced for every customer.").pack(anchor="w", pady=(0, 6))
        chips = ttk.Frame(side)
        chips.pack(anchor="w", fill="x")
        for index, name in enumerate(PLACEHOLDERS):
            ttk.Button(chips, text="{" + name + "}", command=lambda n=name: self.insert(n)).grid(
                row=index // 2, column=index % 2, sticky="ew", padx=(0, 6), pady=2)
        ttk.Label(side, text=f"Preview for {example.customer_name}", style="Bold.TLabel").pack(anchor="w",
                                                                                            pady=(14, 2))
        self.preview = tk.Text(side, font=FONT, wrap="word", height=12, relief="flat", bg=COLORS["card"],
                               padx=10, pady=8, state="disabled")
        self.preview.pack(fill="both", expand=True)
        self.error = ttk.Label(self, style="Error.TLabel", wraplength=900, justify="left")
        self.error.grid(row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))

        buttons = ttk.Frame(self)
        buttons.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Button(buttons, text="Reset to default", command=self.reset).pack(side="left")
        ttk.Button(buttons, text="Cancel", command=self.close).pack(side="right")
        ttk.Button(buttons, text="Save", style="Accent.TButton", command=self.save).pack(side="right", padx=8)
        self.update_preview()
        self.grab_set()

    def template(self) -> MessageTemplate:
        return MessageTemplate(self.subject.get(), self.body.get("1.0", "end").rstrip("\n"))

    def insert(self, name: str) -> None:
        self.last_field.insert("insert", "{" + name + "}")
        self.last_field.focus_set()
        self.update_preview()

    def update_preview(self) -> MessageTemplate | None:
        template = self.template()
        try:
            subject, body = template.render(self.example, self.app.company)
        except ValueError as error:
            self.error.configure(text=str(error))
            return None
        self.error.configure(text="")
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", f"Subject: {subject}\n\n{body}")
        self.preview.configure(state="disabled")
        return template

    def reset(self) -> None:
        default = MessageTemplate()
        self.subject.delete(0, "end")
        self.subject.insert(0, default.subject)
        self.body.delete("1.0", "end")
        self.body.insert("1.0", default.body)
        self.update_preview()

    def save(self) -> None:
        template = self.update_preview()
        if template is None:
            return
        template.save(MESSAGE_FILE)
        self.app.status.set("E-mail message saved.")
        self.close()

    def close(self) -> None:
        self.destroy()
        if self.on_close:
            self.on_close()


class EmailDialog(tk.Toplevel):
    def __init__(self, app: App, output: Output, folder: Path) -> None:
        super().__init__(app.root)
        self.app, self.output, self.folder = app, output, folder
        self.title("E-mail invoices")
        self.configure(bg=COLORS["bg"], padx=20, pady=16)
        self.transient(app.root)
        self.geometry("820x520")
        self.settings: SmtpSettings | None = None

        table = Table(self, [("Customer", 180, "w"), ("E-mail", 210, "w"), ("Status", 130, "w"),
                             ("Attachment", 220, "w")], height=8)
        table.tree.tag_configure("missing", foreground=COLORS["bad"])
        for created in output.created:
            invoice = created.invoice
            email = invoice.customer_email or "no e-mail address, will be skipped"
            table.tree.insert("", "end", values=(invoice.customer_name, email, status_text(invoice),
                                                 created.pdf.name if created.pdf else ""),
                              tags=() if invoice.customer_email else ("missing",))
        table.pack(fill="both", expand=True)

        message_row = ttk.Frame(self)
        message_row.pack(fill="x", pady=(12, 0))
        self.subject_label = ttk.Label(message_row, style="Bold.TLabel")
        self.subject_label.pack(side="left")
        ttk.Button(message_row, text="Edit message…", command=self.edit_message).pack(side="right")
        self.refresh_message()

        self.messages_count = sum(1 for c in output.created if c.pdf and c.invoice.customer_email)
        self.smtp_note = ttk.Label(self, style="Muted.TLabel", wraplength=740, justify="left")
        self.smtp_note.pack(anchor="w", pady=(10, 0))

        buttons = ttk.Frame(self)
        buttons.pack(fill="x", pady=(14, 0))
        self.send_button = ttk.Button(buttons, text=f"Send {plural(self.messages_count, 'e-mail')}",
                                      style="Accent.TButton", command=self.send)
        self.send_button.pack(side="left")
        ttk.Button(buttons, text="Preview only (send nothing)", command=self.preview).pack(side="left", padx=8)
        ttk.Button(buttons, text="E-mail settings…",
                   command=lambda: EmailSettingsDialog(self.app, self.refresh_settings)).pack(side="left")
        ttk.Button(buttons, text="Close", command=self.destroy).pack(side="right")
        self.refresh_settings()
        self.grab_set()

    def refresh_settings(self) -> None:
        self.settings = load_smtp()
        if self.settings:
            self.send_button.state(["!disabled"])
            self.smtp_note.configure(text=f"Sends from {self.settings.sender}. Each customer gets their own "
                                          "e-mail with the PDF attached. Preview only saves the e-mails as .eml "
                                          "files you can open, without sending anything.")
        else:
            self.send_button.state(["disabled"])
            self.smtp_note.configure(text="To send for real, open E-mail settings… and add your e-mail address. "
                                          "Until then you can use Preview only.")
        if self.winfo_exists():
            self.grab_set()

    def edit_message(self) -> None:
        example = self.output.created[0].invoice
        MessageDialog(self.app, example, on_close=self.refresh_message)

    def refresh_message(self) -> None:
        example = self.output.created[0].invoice
        subject, _ = load_message().render(example, self.app.company)
        self.subject_label.configure(text=f"Subject: {subject}")
        if self.winfo_exists():
            self.grab_set()

    def invoices(self) -> list[Invoice]:
        """The invoices that can be e-mailed, in the order of messages()."""
        return [c.invoice for c in self.output.created if c.pdf and c.invoice.customer_email]

    def messages(self, skip: frozenset[str] | set[str] = frozenset()) -> list:
        sender = self.settings.sender if self.settings else (self.app.company.email or "invoices@example.com")
        template = load_message()
        try:
            messages = [build_message(c.invoice, self.app.company, c.pdf, sender, template)
                        for c in self.output.created
                        if c.pdf and c.invoice.customer_email and c.invoice.number not in skip]
        except (ValueError, OSError) as error:  # e.g. a PDF that was deleted after it was made
            messagebox.showerror("E-mail invoices", f"Could not write the e-mails:\n\n{error}", parent=self)
            return []
        if not messages:
            messagebox.showinfo("E-mail invoices", "None of these customers has an e-mail address.", parent=self)
        return messages

    def preview(self) -> None:
        messages = self.messages()
        if not messages:
            return
        folder = self.folder / "email-preview"
        try:
            save_previews(messages, folder)
        except OSError as error:
            messagebox.showerror("E-mail invoices", f"Could not save the previews:\n\n{error}", parent=self)
            return
        self.app.status.set(f"{plural(len(messages), 'e-mail preview')} saved in {folder}. Nothing was sent.")
        open_path(folder)
        self.destroy()

    def send(self) -> None:
        if not self.settings:
            return
        sent = self.output.sent
        skip: set[str] = set()
        if sent:
            left = [i for i in self.invoices() if i.number not in sent]
            if not left:
                if not messagebox.askyesno("Send e-mails", "These invoices were already sent. Send all of them "
                                                           "again?", parent=self):
                    return
            else:
                again = messagebox.askyesnocancel(
                    "Send e-mails", f"{plural(len(sent), 'invoice')} of these were already sent.\n\n"
                                    f"Yes: send only the other {len(left)}.\nNo: send all of them again.", parent=self)
                if again is None:
                    return
                skip = set(sent) if again else set()
        numbers = [i.number for i in self.invoices() if i.number not in skip]
        messages = self.messages(skip)
        if not messages:
            return
        sender = self.settings.sender
        if not messagebox.askyesno("Send e-mails", f"Send {plural(len(messages), 'e-mail')} now from {sender}?",
                                   parent=self):
            return
        self.send_button.state(["disabled"])
        self.send_button.configure(text="Sending…")
        self.app.status.set(f"Sending {plural(len(messages), 'e-mail')}…")
        settings = self.settings

        def done(results: object, error: Exception | None) -> None:
            here = bool(self.winfo_exists())  # closed while sending: the result still has to be told
            parent = self if here else self.app.root
            if here:
                self.send_button.state(["!disabled"])
                self.send_button.configure(text=f"Send {plural(self.messages_count, 'e-mail')}")
            if error:  # connection or login problems are shown, not crashed on
                self.app.status.set("Nothing was sent.")
                messagebox.showerror("E-mail invoices", f"Could not send:\n\n{explain_error(error)}", parent=parent)
                return
            sent.update(n for n, r in zip(numbers, results, strict=True) if r.ok)  # type: ignore[call-overload]
            failed = [r for r in results if not r.ok]  # type: ignore[attr-defined]
            summary = f"{plural(len(results) - len(failed), 'e-mail')} sent."  # type: ignore[arg-type]
            if failed:
                summary += "\n\nFailed:\n" + "\n".join(f"{r.recipient}: {r.error}" for r in failed)
            messagebox.showinfo("E-mail invoices", summary, parent=parent)
            self.app.status.set(summary.splitlines()[0])
            if self.winfo_exists():
                self.destroy()

        run_in_background(self.app.root, lambda: send_all(messages, settings), done)


def open_path(path: Path) -> None:
    if hasattr(os, "startfile"):
        os.startfile(path)


# --------------------------------------------------------------------------- main window


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.company, _ = load_company()
        self.result: LoadResult | None = None
        self.output: Output | None = None
        self.edited: set[int] = set()  # invoices whose status was changed in the window

        root.title("Invoice Generator")
        root.geometry("1240x820")
        root.minsize(1040, 680)
        root.configure(bg=COLORS["bg"])
        self._setup_style()
        self._build()
        self._show(self.welcome)

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=FONT, background=COLORS["bg"], foreground=COLORS["text"])
        style.configure("Muted.TLabel", foreground=COLORS["muted"])
        style.configure("Error.TLabel", foreground=COLORS["bad"])
        style.configure("Good.TLabel", foreground=COLORS["good"])
        style.configure("Title.TLabel", font=FONT_TITLE)
        style.configure("Bold.TLabel", font=FONT_BOLD)
        style.configure("TButton", padding=(12, 6))
        style.configure("Accent.TButton", background=COLORS["accent"], foreground="white", borderwidth=0)
        style.map("Accent.TButton", background=[("active", "#1d4ed8"), ("disabled", "#93c5fd")],
                  foreground=[("disabled", "#eff6ff")])
        style.configure("Treeview", rowheight=28, background=COLORS["card"], fieldbackground=COLORS["card"])
        style.configure("Treeview.Heading", font=FONT_BOLD, background="#f9fafb", relief="flat")
        style.map("Treeview", background=[("selected", "#dbeafe")], foreground=[("selected", COLORS["text"])])
        style.configure("TCheckbutton", background=COLORS["bg"])
        style.configure("TRadiobutton", background=COLORS["bg"])

    def _build(self) -> None:
        header = ttk.Frame(self.root, padding=(16, 12, 16, 4))
        header.pack(fill="x")
        ttk.Label(header, text="Invoice Generator", style="Title.TLabel").pack(side="left")
        ttk.Button(header, text="E-mail settings…", command=lambda: EmailSettingsDialog(self)).pack(side="right")
        ttk.Button(header, text="Company settings…", command=lambda: CompanyDialog(self)).pack(side="right", padx=8)
        ttk.Button(header, text="Open orders…", command=self.open_orders).pack(side="right")
        self.company_label = ttk.Label(self.root, style="Muted.TLabel", padding=(16, 0, 16, 6))
        self.company_label.pack(fill="x")
        self._update_company_label()

        self.status = tk.StringVar(value="Open an Excel, CSV or JSON file with orders to start")
        ttk.Label(self.root, textvariable=self.status, style="Muted.TLabel", padding=(16, 4)).pack(side="bottom",
                                                                                                  fill="x")
        self.body = ttk.Frame(self.root, padding=(16, 0, 16, 8))
        self.body.pack(fill="both", expand=True)

        self.welcome = ttk.Frame(self.body)
        inner = ttk.Frame(self.welcome)
        inner.place(relx=0.5, rely=0.42, anchor="center")
        ttk.Label(inner, text="Create invoices in seconds", style="Title.TLabel").pack()
        ttk.Label(inner, style="Muted.TLabel", justify="center", text=(
            "Open an Excel, CSV or JSON file with your orders. Each customer gets an invoice in Word and PDF,\n"
            "and you can merge them into one PDF and e-mail them (with a safe preview mode)."
        )).pack(pady=(6, 18))
        buttons = ttk.Frame(inner)
        buttons.pack()
        ttk.Button(buttons, text="Open orders…", style="Accent.TButton", command=self.open_orders).pack(side="left")
        if (SAMPLE_DIR / "orders.csv").is_file():
            ttk.Button(buttons, text="Try the sample orders",
                       command=lambda: self.load(SAMPLE_DIR / "orders.csv")).pack(side="left", padx=8)

        self.dashboard = ttk.Frame(self.body)
        self.dashboard.columnconfigure(0, weight=1, uniform="half")
        self.dashboard.columnconfigure(1, weight=1, uniform="half")
        self.dashboard.rowconfigure(1, weight=1)

        top = ttk.Frame(self.dashboard)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        self.source_label = ttk.Label(top, style="Bold.TLabel")
        self.source_label.pack(side="left")
        self.issues_label = ttk.Label(top, style="Error.TLabel", cursor="hand2")
        self.issues_label.pack(side="left", padx=12)
        self.issues_label.bind("<Button-1>", lambda _e: self.show_issues())

        self.table = Table(self.dashboard, [("Number", 100, "w"), ("Customer", 150, "w"), ("Total", 105, "e"),
                                            ("Status", 125, "w"), ("E-mail", 120, "w")])
        for tag, color in STATUS_TAGS.items():
            self.table.tree.tag_configure(tag, foreground=color)
        self.table.tree.bind("<<TreeviewSelect>>", lambda _e: self._preview_selected())
        self.table.grid(row=1, column=0, sticky="nsew", padx=(0, 12))

        self.preview = InvoicePreview(self.dashboard)
        self.preview.grid(row=0, column=1, rowspan=4, sticky="nsew")

        # Status of the selected invoice: paid, unpaid, or awaiting payment within a number of days
        status_bar = ttk.Frame(self.dashboard)
        status_bar.grid(row=2, column=0, sticky="ew", pady=(8, 0), padx=(0, 12))
        ttk.Label(status_bar, text="Status").pack(side="left")
        self.status_var = tk.StringVar()
        self.status_box = ttk.Combobox(status_bar, textvariable=self.status_var, state="readonly", width=17,
                                       values=[s.label for s in STATUS_ORDER])
        self.status_box.pack(side="left", padx=(8, 12))
        self.status_box.bind("<<ComboboxSelected>>", lambda _e: self.change_status())
        self.days_label = ttk.Label(status_bar, text="Pay within")
        self.days_label.pack(side="left")
        self.days_var = tk.StringVar(value="30")
        self.days_box = ttk.Spinbox(status_bar, from_=1, to=365, width=5, textvariable=self.days_var,
                                    command=self.change_status)
        self.days_box.pack(side="left", padx=6)
        self.days_box.bind("<Return>", lambda _e: self.change_status())
        self.days_box.bind("<FocusOut>", lambda _e: self.change_status())
        ttk.Label(status_bar, text="days").pack(side="left")
        ttk.Button(status_bar, text="Apply to all", command=lambda: self.change_status(everyone=True)).pack(
            side="right")

        options = ttk.Frame(self.dashboard)
        options.grid(row=3, column=0, sticky="ew", pady=(10, 0), padx=(0, 12))
        ttk.Label(options, text="Save to").grid(row=0, column=0, sticky="w")
        self.folder_var = tk.StringVar(value=str(DEFAULT_OUTPUT))
        ttk.Entry(options, textvariable=self.folder_var).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(options, text="Browse…", command=self.choose_folder).grid(row=0, column=2)
        options.columnconfigure(1, weight=1)

        checks = ttk.Frame(options)
        checks.grid(row=1, column=0, columnspan=3, sticky="ew", pady=8)
        self.word_var, self.pdf_var, self.merge_var = tk.BooleanVar(value=True), tk.BooleanVar(value=True), \
            tk.BooleanVar(value=True)
        ttk.Checkbutton(checks, text="Word (.docx)", variable=self.word_var).pack(side="left")
        ttk.Checkbutton(checks, text="PDF", variable=self.pdf_var).pack(side="left", padx=14)
        ttk.Checkbutton(checks, text="Also merge all PDFs into one file", variable=self.merge_var).pack(side="left")
        numbering = ttk.Frame(checks)
        numbering.pack(side="right")
        ttk.Label(numbering, text="First number").pack(side="left")
        self.start_var = tk.StringVar(value="1")
        self.start_box = ttk.Spinbox(numbering, from_=1, to=999999, width=6, textvariable=self.start_var,
                                     command=self.change_start)
        self.start_box.pack(side="left", padx=(6, 0))
        self.start_box.bind("<Return>", lambda _e: self.change_start())
        self.start_box.bind("<FocusOut>", lambda _e: self.change_start())

        actions = ttk.Frame(options)
        actions.grid(row=2, column=0, columnspan=3, sticky="ew")
        self.create_button = ttk.Button(actions, text="Create invoices", style="Accent.TButton",
                                        command=self.create)
        self.create_button.pack(side="left")
        self.email_button = ttk.Button(actions, text="E-mail invoices…", command=self.email, state="disabled")
        self.email_button.pack(side="left", padx=8)
        self.open_button = ttk.Button(actions, text="Open folder", command=self.open_folder, state="disabled")
        self.open_button.pack(side="left")

    def _show(self, frame: ttk.Frame) -> None:
        for child in (self.welcome, self.dashboard):
            child.pack_forget()
        frame.pack(fill="both", expand=True)

    def _update_company_label(self) -> None:
        rate = f"{self.company.tax_rate * 100:.2f}".rstrip("0").rstrip(".")
        self.company_label.configure(text=f"Issuing as {self.company.name}  ·  {self.company.currency}  ·  "
                                          f"{self.company.tax_label} {rate}%  ·  payment within "
                                          f"{self.company.payment_days} days")

    # ------------------------------------------------------------------ actions

    def set_company(self, company: Company) -> None:
        self.company = company
        self._update_company_label()
        if not self.result:
            return
        before = {(i.customer_name, i.issue_date, i.subtotal): i for index, i in enumerate(self.result.invoices)
                  if index in self.edited}
        self.load(self.result_path)
        for index, invoice in enumerate(self.result.invoices):  # a status set in the window survives new settings
            old = before.get((invoice.customer_name, invoice.issue_date, invoice.subtotal))
            if old:
                invoice.status, invoice.due_date, invoice.paid_date = old.status, old.due_date, old.paid_date
                self.edited.add(index)
                self._refresh_row(index)
        self._update_summary()
        self._preview_selected()

    def first_number(self) -> int:
        text = self.start_var.get().strip()
        if not text.isdecimal() or int(text) < 1:
            self.start_var.set("1")
            return 1
        return int(text)

    def change_start(self) -> None:
        """Number the invoices again from the number typed in the window."""
        if not self.result:
            return
        before = [i.number for i in self.result.invoices]
        give_numbers(self.result.invoices, self.company, self.first_number())
        if before == [i.number for i in self.result.invoices]:
            return
        for index in range(len(self.result.invoices)):
            self._refresh_row(index)
        self._preview_selected()
        if self.output:  # the files on disk carry the old numbers
            self.output = None
            self.email_button.configure(state="disabled")
        self.status.set("Numbers changed. Press Create invoices to make the files.")

    def open_orders(self) -> None:
        chosen = filedialog.askopenfilename(title="Open orders", filetypes=[("Orders", "*.xlsx *.xlsm *.csv *.json"),
                                                                            ("All files", "*.*")])
        if chosen:
            self.load(Path(chosen))

    def load(self, path: Path) -> None:
        try:
            result = load_orders(path, self.company, start=self.first_number())
        except (ValueError, OSError) as error:
            messagebox.showerror("Invoice Generator", f"Could not read the orders:\n\n{error}")
            return
        self.result, self.result_path, self.output, self.edited = result, path, None, set()
        tree = self.table.tree
        tree.delete(*tree.get_children())
        for index, _invoice in enumerate(result.invoices):
            tree.insert("", "end", iid=str(index))
            self._refresh_row(index)
        self._update_summary()
        self.issues_label.configure(
            text=f"⚠ {plural(len(result.issues), 'problem')}: show" if result.issues else "")
        self.email_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.create_button.configure(state="normal" if result.invoices else "disabled")
        self._show(self.dashboard)
        if result.invoices:
            tree.selection_set("0")
        self.status.set("Check the invoices, then press Create invoices")

    def show_issues(self) -> None:
        if self.result and self.result.issues:
            messagebox.showwarning("Problems in the orders file",
                                   issue_text(self.result.issues) + "\n\nFix these rows in the file and open it again.")

    def _refresh_row(self, index: int) -> None:
        invoice = self.result.invoices[index]
        tag = "overdue" if invoice.is_overdue() else invoice.status.value
        self.table.tree.item(str(index), tags=(tag,), values=(
            invoice.number, invoice.customer_name, format_money(invoice.total, self.company.currency),
            status_text(invoice), invoice.customer_email or "—"))

    def _update_summary(self) -> None:
        invoices = self.result.invoices
        currency = self.company.currency
        grand = sum((i.total for i in invoices), Decimal("0"))
        due = sum((i.amount_due for i in invoices), Decimal("0"))
        self.source_label.configure(text=f"{self.result_path.name}:  {plural(len(invoices), 'invoice')}, "
                                         f"{format_money(grand, currency)}  ·  still to be paid "
                                         f"{format_money(due, currency)}")

    def _selected(self) -> tuple[int, Invoice] | None:
        selected = self.table.tree.selection()
        if self.result and selected:
            index = int(selected[0])
            return index, self.result.invoices[index]
        return None

    def _preview_selected(self) -> None:
        current = self._selected()
        if current:
            invoice = current[1]
            self.preview.show(invoice, self.company)
            self.status_var.set(invoice.status.label)
            if invoice.status is Status.AWAITING:
                self.days_var.set(str(invoice.payment_days))
            self._update_days_state()

    def _update_days_state(self) -> None:
        state = "normal" if self.status_var.get() == Status.AWAITING.label else "disabled"
        self.days_box.configure(state=state)
        self.days_label.configure(style="TLabel" if state == "normal" else "Muted.TLabel")

    def change_status(self, everyone: bool = False) -> None:
        """Apply the status (and payment period) chosen under the table to one or all invoices."""
        current = self._selected()
        if not current or not self.status_var.get():
            return
        status = next(s for s in Status if s.label == self.status_var.get())
        self._update_days_state()
        days = None
        if status is Status.AWAITING:
            try:
                days = int(self.days_var.get())
                if not 1 <= days <= 365:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Payment period", "Enter a number of days between 1 and 365.")
                return
        targets = range(len(self.result.invoices)) if everyone else [current[0]]
        changed = False
        for index in targets:
            invoice = self.result.invoices[index]
            self.edited.add(index)
            before = (invoice.status, invoice.due_date)
            invoice.set_status(status, days, paid_date=invoice.paid_date or (date.today() if status is Status.PAID
                                                                              else None))
            changed |= before != (invoice.status, invoice.due_date)
            self._refresh_row(index)
        if not changed:
            return
        self._update_summary()
        self.preview.show(current[1], self.company)
        if self.output:  # the files on disk show the old status now
            self.output = None
            self.email_button.configure(state="disabled")
        self.status.set("Status changed. Press Create invoices to make the files with the new status.")

    def choose_folder(self) -> None:
        chosen = filedialog.askdirectory(title="Save invoices to")
        if chosen:
            self.folder_var.set(chosen)

    def create(self) -> None:
        if not self.result or not self.result.invoices:
            return
        folder = Path(self.folder_var.get()).expanduser()
        self.change_start()
        used = used_numbers(self.result.invoices, folder)
        if used:
            free = next_free_number(self.company, folder)
            automatic = all(i.auto_number for i in self.result.invoices if i.number in used)
            if not automatic:
                messagebox.showerror("Invoice Generator", f"{', '.join(used[:5])} from the orders file is already used "
                                                          f"for another customer in {folder}.")
                return
            if not messagebox.askyesno("Invoice Generator", (
                    f"{', '.join(used[:5])}{'…' if len(used) > 5 else ''} already used for another customer in this "
                    f"folder. Two invoices must not share a number.\n\nStart at {free} instead?")):
                return
            self.start_var.set(str(free))
            self.change_start()
        try:
            self.output = create_invoices(self.result.invoices, self.company, folder, word=self.word_var.get(),
                                          pdf=self.pdf_var.get(), merge=self.merge_var.get() and self.pdf_var.get())
        except PermissionError as error:
            messagebox.showerror("Invoice Generator", f"Could not write {error.filename}.\n"
                                                      "Is the file open in another program?")
            return
        except (ValueError, OSError) as error:
            messagebox.showerror("Invoice Generator", str(error))
            return
        self.open_button.configure(state="normal")
        self.email_button.configure(state="normal" if self.pdf_var.get() else "disabled")
        self.status.set(f"{len(self.output.files)} files created in {folder}")

    def open_folder(self) -> None:
        open_path(Path(self.folder_var.get()).expanduser())

    def email(self) -> None:
        if self.output:
            EmailDialog(self, self.output, Path(self.folder_var.get()).expanduser())


def show_errors(root: tk.Tk) -> None:
    """Show an unexpected error in the window: the Windows download has no console to print one to."""
    showing = False

    def show(_kind: type[BaseException], error: BaseException, _trace: object) -> None:
        nonlocal showing
        if sys.stderr:
            traceback.print_exception(error)
        if not showing:  # an error that repeats must not pile up windows
            showing = True
            messagebox.showerror("Something went wrong",
                                 f"That did not work because of an unexpected error:\n\n{type(error).__name__}: {error}")
            showing = False

    root.report_callback_exception = show


def main() -> None:
    try:  # sharp text on high-DPI Windows screens; must happen before the window exists
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except (ImportError, AttributeError, OSError):
        pass
    root = tk.Tk()
    if getattr(sys, "frozen", False):
        root.iconbitmap(default=sys.executable)
    show_errors(root)
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
