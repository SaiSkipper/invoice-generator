from __future__ import annotations

from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from invoice_generator.models import Company, Invoice, Item

SAMPLE_DIR = Path(__file__).resolve().parent.parent / "sample_data"
TODAY = date(2026, 12, 5)


@pytest.fixture
def company() -> Company:
    return Company(name="Test Studio", address="1 Main St\nAmman", email="billing@studio.example", currency="JOD",
                   tax_rate=Decimal("0.16"), tax_label="VAT", payment_days=14, payment_details="IBAN JO00 TEST")


@pytest.fixture
def invoice() -> Invoice:
    return Invoice(number="INV-2026-0001", customer_name="Acme Ltd", customer_email="ap@acme.example",
                   customer_address="Street 5\nIrbid", issue_date=TODAY, due_date=date(2026, 12, 19),
                   items=[Item("Logo design", Decimal("1"), Decimal("350")),
                          Item("Business cards", Decimal("2"), Decimal("39.99"))],
                   notes="Thank you!", tax_rate=Decimal("0.16"))


def write(path: Path, text: str) -> Path:
    path.write_text(text, encoding="utf-8")
    return path


@pytest.fixture(scope="session")
def tk_root():
    """One Tk interpreter for all GUI tests: creating several in one process is unreliable on Windows."""
    tk = pytest.importorskip("tkinter")
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display available")
    root.withdraw()
    yield root
    root.destroy()


@pytest.fixture
def window(tk_root):
    """A fresh top-level window for one test; the app treats it like its main window."""
    import tkinter as tk

    top = tk.Toplevel(tk_root)
    top.withdraw()
    yield top
    top.destroy()
