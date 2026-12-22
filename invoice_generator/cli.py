"""Command line: invoice-generator {create,read,template}."""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path

from . import __version__
from .emailer import MessageTemplate, SmtpSettings, build_message, save_previews, send_all
from .generator import create_invoices, next_free_number, used_numbers
from .loader import load_orders
from .models import Company, format_money
from .pdf import read_invoice_pdf
from .word import DEFAULT_TEMPLATE, create_default_template, placeholders_in

EXIT_OK = 0
EXIT_ERROR = 1


def cmd_create(args: argparse.Namespace) -> int:
    company = Company.load(args.company) if args.company else Company()
    result = load_orders(args.orders, company, start=args.start)
    for issue in result.issues:
        where = f"row {issue.row}: " if issue.row else ""
        print(f"  ! {where}{issue.reason}")
    if not result.invoices:
        print("No invoices to create.")
        return EXIT_ERROR

    used = used_numbers(result.invoices, args.output)
    if used:
        numbers = ", ".join(used[:5]) + ("…" if len(used) > 5 else "")
        print(f"invoice-generator: {numbers} already used for another customer "
              f"in {args.output}. Use --start {next_free_number(company, args.output)} or another folder, or delete "
              "the old files; nothing was created.", file=sys.stderr)
        return EXIT_ERROR
    output = create_invoices(result.invoices, company, args.output, word=not args.no_word, pdf=not args.no_pdf,
                             merge=args.merge, template=args.template)
    print(f"\nCreated {len(output.created)} invoice(s) in {args.output}:\n")
    for created in output.created:
        invoice = created.invoice
        print(f"  {invoice.number}  {invoice.customer_name:<30}{format_money(invoice.total, company.currency):>16}")
    grand_total = sum((c.invoice.total for c in output.created), Decimal("0"))
    print(f"  {'':13}  {'Total':<30}{format_money(grand_total, company.currency):>16}")
    if output.merged:
        print(f"\n  All invoices in one file: {output.merged.name}")

    if args.email:
        return email_invoices(args, company, output)
    return EXIT_OK


def email_invoices(args: argparse.Namespace, company: Company, output) -> int:
    with_pdf = [c for c in output.created if c.pdf]
    if not with_pdf:
        print("E-mail needs the PDF files (remove --no-pdf).", file=sys.stderr)
        return EXIT_ERROR

    template = MessageTemplate.load(args.message) if args.message else MessageTemplate()
    settings = SmtpSettings.from_env() if args.email == "send" else None
    sender = settings.sender if settings else (company.email or "invoices@example.com")
    messages, skipped = [], []
    for created in with_pdf:
        try:
            messages.append(build_message(created.invoice, company, created.pdf, sender, template))
        except ValueError as error:
            skipped.append(str(error))
    for reason in skipped:
        print(f"  ! not e-mailed: {reason}")

    if args.email == "preview":
        folder = args.output / "email-preview"
        paths = save_previews(messages, folder)
        print(f"\nPreview: {len(paths)} e-mail(s) saved in {folder} (nothing was sent).")
        return EXIT_OK

    if not args.yes:
        answer = input(f"\nSend {len(messages)} e-mail(s) from {settings.sender} via {settings.host}? [y/N] ")
        if answer.strip().lower() not in ("y", "yes"):
            print("Cancelled, nothing was sent.")
            return EXIT_OK
    results = send_all(messages, settings)
    for result in results:
        print(f"  {'sent  ' if result.ok else 'FAILED'} {result.recipient} {result.error}")
    return EXIT_OK if all(r.ok for r in results) else EXIT_ERROR


def cmd_read(args: argparse.Namespace) -> int:
    paths = sorted(args.folder.glob("*.pdf")) if args.folder.is_dir() else [args.folder]
    totals: dict[str, Decimal] = {}
    open_totals: dict[str, Decimal] = {}  # not paid yet
    seen: set[str] = set()  # the merged "All invoices.pdf" repeats invoices that also have their own file
    found = 0
    for path in paths:
        try:
            summary = read_invoice_pdf(path)
        except (ValueError, OSError):
            continue
        if summary.number in seen:
            continue
        seen.add(summary.number)
        found += 1
        totals[summary.currency] = totals.get(summary.currency, Decimal("0")) + summary.total
        if not summary.is_paid:
            open_totals[summary.currency] = open_totals.get(summary.currency, Decimal("0")) + summary.total
        print(f"  {summary.number}  {summary.customer[:30]:<30}{format_money(summary.total, summary.currency):>16}"
              f"  {summary.status.title()}")
    if not found:
        print("No invoice PDFs found.")
        return EXIT_ERROR
    for currency, total in totals.items():
        print(f"  {'':13}  {'Total of ' + str(found) + ' invoice(s)':<30}{format_money(total, currency):>16}")
        unpaid = open_totals.get(currency, Decimal("0"))
        print(f"  {'':13}  {'Still to be paid':<30}{format_money(unpaid, currency):>16}")
    return EXIT_OK


def cmd_template(args: argparse.Namespace) -> int:
    path = create_default_template(args.path)
    print(f"Template written to {path}. Placeholders you can use:")
    print("  " + ", ".join(sorted(placeholders_in(path))))
    return EXIT_OK


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="invoice-generator",
                                     description="Create invoices in Word and PDF from a list of orders, "
                                                 "merge them and e-mail them to customers.")
    parser.add_argument("-V", "--version", action="version", version=f"%(prog)s {__version__}")
    commands = parser.add_subparsers(dest="command", required=True, metavar="COMMAND")

    create = commands.add_parser("create", help="create invoices from an Excel, CSV or JSON file")
    create.add_argument("orders", type=Path, help="Excel .xlsx or CSV (one line item per row), or JSON file")
    create.add_argument("-c", "--company", type=Path, help="company settings JSON (name, address, tax rate…)")
    create.add_argument("-o", "--output", type=Path, default=Path("invoices"), help="folder for the files")
    create.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE, help="your own Word template")
    create.add_argument("--start", type=int, default=1, help="first invoice number (default: 1)")
    create.add_argument("--no-word", action="store_true", help="do not create .docx files")
    create.add_argument("--no-pdf", action="store_true", help="do not create .pdf files")
    create.add_argument("--merge", action="store_true", help='also combine all PDFs into "All invoices.pdf"')
    create.add_argument("--email", choices=("preview", "send"),
                        help="preview: save the e-mails as .eml files; send: send them via SMTP (.env)")
    create.add_argument("--message", type=Path,
                        help='your own e-mail text: a JSON file {"subject": ..., "body": ...} with {placeholders}')
    create.add_argument("-y", "--yes", action="store_true", help="send without asking for confirmation")
    create.set_defaults(handler=cmd_create)

    read = commands.add_parser("read", help="read invoice PDFs back and list their totals")
    read.add_argument("folder", type=Path, help="a folder of invoice PDFs, or one PDF")
    read.set_defaults(handler=cmd_read)

    template = commands.add_parser("template", help="write the default Word template so you can redesign it")
    template.add_argument("path", type=Path, nargs="?", default=Path("my_template.docx"))
    template.set_defaults(handler=cmd_template)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    try:
        return args.handler(args)
    except PermissionError as error:
        print(f"invoice-generator: cannot write {error.filename} (is it open in another program?)", file=sys.stderr)
        return EXIT_ERROR
    except (ValueError, OSError) as error:
        print(f"invoice-generator: {error}", file=sys.stderr)
        return EXIT_ERROR
