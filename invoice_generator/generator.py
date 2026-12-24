"""Creates the invoice files; shared by the command line and the desktop app."""

from __future__ import annotations

import re
from contextlib import nullcontext
from dataclasses import dataclass, field
from pathlib import Path

from .loader import number_prefix
from .models import Company, Invoice
from .pdf import create_pdf, merge_pdfs, small_fonts
from .word import DEFAULT_TEMPLATE, save_docx

MERGED_NAME = "All invoices.pdf"


def used_numbers(invoices: list[Invoice], folder: Path) -> list[str]:
    """Numbers of these invoices that a file in the folder already uses for another customer."""
    if not folder.is_dir():
        return []
    stems = {path.stem for path in folder.iterdir() if path.suffix.lower() in (".pdf", ".docx")}
    return [invoice.number for invoice in invoices
            if any(stem.startswith(invoice.file_stem.split(" - ")[0] + " - ") and stem != invoice.file_stem
                   for stem in stems)]


def next_free_number(company: Company, folder: Path) -> int:
    """The number after the highest one this year in the folder (1 for an empty folder)."""
    prefix = number_prefix(company)
    if not folder.is_dir():
        return 1
    found = [re.match(rf"{re.escape(prefix)}(\d+) - ", path.name) for path in folder.iterdir()]
    return max((int(match.group(1)) for match in found if match), default=0) + 1


@dataclass
class CreatedInvoice:
    invoice: Invoice
    docx: Path | None = None
    pdf: Path | None = None


@dataclass
class Output:
    created: list[CreatedInvoice] = field(default_factory=list)
    merged: Path | None = None
    sent: set[str] = field(default_factory=set)  # numbers of the invoices already e-mailed

    @property
    def files(self) -> list[Path]:
        paths = [p for c in self.created for p in (c.docx, c.pdf) if p]
        return paths + ([self.merged] if self.merged else [])


def create_invoices(invoices: list[Invoice], company: Company, folder: Path, word: bool = True, pdf: bool = True,
                    merge: bool = False, template: Path = DEFAULT_TEMPLATE) -> Output:
    if not (word or pdf):
        raise ValueError("Choose at least one format: Word or PDF")
    if merge and not pdf:
        raise ValueError("Merging needs PDF output")
    output = Output()
    with small_fonts(invoices, company) if pdf and len(invoices) > 1 else nullcontext() as fonts:
        for invoice in invoices:
            created = CreatedInvoice(invoice)
            if word:
                created.docx = save_docx(invoice, company, folder, template)
            if pdf:
                created.pdf = create_pdf(invoice, company, folder, fonts)
            output.created.append(created)
    if merge and output.created:
        output.merged = merge_pdfs([c.pdf for c in output.created if c.pdf], folder / MERGED_NAME)
    return output
