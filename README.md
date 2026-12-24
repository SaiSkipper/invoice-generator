# Invoice Generator

[![tests](https://github.com/SaiSkipper/invoice-generator/actions/workflows/tests.yml/badge.svg)](https://github.com/SaiSkipper/invoice-generator/actions/workflows/tests.yml)
![python](https://img.shields.io/badge/python-3.10%2B-blue)
![python-docx](https://img.shields.io/badge/python--docx-1.1-green)
![fpdf2](https://img.shields.io/badge/fpdf2-2.9-green)

Turns a list of orders (Excel, CSV or JSON) into **professional invoices in Word and PDF**,
merges them into one PDF for the accountant and **e-mails each customer their invoice**,
with a preview mode that sends nothing.

![Desktop app](docs/screenshots/invoices.png)

## What it does

1. **Reads orders.** An Excel workbook or a CSV file with one line item per row (from Excel, Google Sheets,
   a web shop or a form) or a JSON file. Rows are grouped into one invoice per customer and numbered `INV-2026-0001`, `0002`…
2. **Validates everything.** A price like `"two"`, a quantity of `0` or an e-mail address like
   `nova@example` is reported with its row number. An invoice with a broken row is **held back entirely**
   (an invoice with a line silently missing is worse than no invoice), and numbering has no gaps.
   Prices are read the way people type them (`1,200.50`, `1.200,50`, `350 د.أ`, `٣٥٠`), and never guessed:
   `10 x 5` is reported. Rows of two different customers never end up on one invoice.
3. **Creates a Word invoice** by filling a `.docx` template: `{{ placeholders }}` are replaced and the
   item row is repeated once per item. You can redesign the template in Word.
4. **Creates a PDF invoice** directly with fpdf2, so Microsoft Word is not needed. Long invoices continue
   on a second page with page numbers.
5. **Tracks payment.** Every invoice is *Paid*, *Unpaid* (due on receipt) or *Awaiting payment* within a
   number of days you choose. The status is printed as a coloured badge on the invoice, a paid invoice shows
   "Amount due 0.00" and no bank details, and an unpaid one past its due date is marked **OVERDUE**.
6. **Merges** all PDFs into `All invoices.pdf` with a bookmark per invoice (pypdf).
7. **Reads PDFs back:** `invoice-generator read invoices/` extracts the number, customer and total from
   each PDF with regular expressions and adds them up, including what is **still to be paid**.
8. **E-mails** every customer with the PDF attached (plain text + HTML body), over one SMTP connection.
   You write the subject and text yourself, with placeholders such as `{customer_name}` or `{amount_due}`.
   One failed recipient does not stop the others.

| The PDF invoice | E-mail step |
|---|---|
| ![PDF invoice](docs/screenshots/pdf.png) | ![E-mail dialog](docs/screenshots/email.png) |

Money is calculated with `Decimal` and rounded half-up to the cent, never with floats.

## Download for Windows

**[Download InvoiceGenerator-windows.zip](https://github.com/SaiSkipper/invoice-generator/releases/latest/download/InvoiceGenerator-windows.zip)**,
extract it and start `InvoiceGenerator.exe`. Python is not needed.

The program is built from this code by [GitHub Actions](.github/workflows/release.yml), but it is not signed with a
paid certificate. Windows may warn about it, and Smart App Control refuses to start it. If so, use Python as below.

## Installation

```bash
git clone https://github.com/SaiSkipper/invoice-generator.git
cd invoice-generator
pip install -e .
```

## Desktop app

```bash
invoice-generator-app          # or: python -m invoice_generator.gui   (or double-click app.pyw on Windows)
```

1. Click **Try the sample orders** or **Open orders…** (Excel, CSV or JSON). Click an invoice to preview it.
2. Under the table, pick a **Status** for the selected invoice (Paid, Unpaid, Awaiting payment) and,
   for Awaiting payment, how many days the customer has to pay. **Apply to all** changes every invoice.
3. Set your company once in **Company settings…** (name, address, currency, tax, bank details).
4. Choose a folder and the **First number**, and **Create invoices**. If a number is already used for another
   customer in that folder, the app offers the next free one.
5. **E-mail invoices…** shows who gets what. **Edit message…** lets you write the e-mail yourself (see below). **Preview only** saves the e-mails as `.eml` files you can
   open and check; **Send** sends them (after setting up **E-mail settings…** once, see below). Sending again
   offers only the ones that failed.

![Welcome screen](docs/screenshots/welcome.png)

## Command line

```bash
invoice-generator create sample_data/orders.csv -c sample_data/company.json --merge
invoice-generator create orders.xlsx -c company.json -o invoices/december --start 41
invoice-generator create orders.csv -c company.json --email preview     # saves .eml files, sends nothing
invoice-generator create orders.csv -c company.json --email send        # asks before sending
invoice-generator create orders.csv -c company.json --email preview --message my_message.json
invoice-generator read invoices/                                       # numbers, totals, status, still to be paid
invoice-generator template my_template.docx                            # copy the Word template to redesign it
```

```text
  ! row 13: e-mail address 'nova.fitness@example' is not valid
  ! row 14: unit price 'two' is not a number
  ! no invoice created for Nova Fitness: fix the row(s) above first

Created 5 invoice(s) in invoices:

  INV-2026-0001  Café Nour                           707.58 JOD
  INV-2026-0002  Green Leaf Market                 2,053.20 JOD
  ...
                 Total                             5,498.38 JOD
```

### Orders file

Excel (`.xlsx`, first sheet) or CSV, one line item per row. The header is the first non-empty row,
the column order does not matter, and CSV files may use commas, semicolons or tabs. Problems are reported
with the row number you see in Excel:

| Field | Required | Accepted header names |
|---|---|---|
| Customer | yes | Customer, Client, Name, Company · العميل، الزبون |
| Description | yes | Description, Item, Product, Service · الوصف، البيان، الصنف |
| Quantity | yes | Quantity, Qty, Hours, Units · الكمية، العدد |
| Unit price | yes | Unit Price, Price, Rate · السعر، سعر الوحدة |
| E-mail, Address, Date, Notes | no | |
| Invoice | no | Invoice, Invoice Number: groups rows by number instead of by customer |
| Status | no | Status, Payment status, Paid: `Paid`, `Unpaid` or `Awaiting payment` (also yes/no, pending…) |
| Due in (days) | no | Due in (days), Payment days, Terms: e.g. `14` |
| Due date | no | Due date, Pay by: instead of a number of days |
| Paid on | no | Paid on, Payment date: a paid date alone also means paid |

Without a status, an invoice is awaiting payment within the company's `payment_days`.

Headers can also be in Arabic (the other fields too: العنوان، التاريخ، ملاحظات، الحالة…), and Arabic names and
descriptions are written joined and right to left in the PDF.

JSON, one object per invoice:

```json
[{"customer": {"name": "Sunrise Bakery", "email": "owner@sunrisebakery.example"},
  "date": "2026-12-01",
  "status": "awaiting", "due_in_days": 14,
  "items": [{"description": "Packaging design", "quantity": 1, "unit_price": 420}]}]
```

`status`, `due_in_days`, `due_date` and `paid_date` are optional.

### Company settings

`company.json` holds the details printed on every invoice (see `sample_data/company.json`).
`tax_rate` is a fraction: `0.16` means 16 %. The desktop app saves them in `~/.invoice-generator/company.json`.

### Your own Word template

Run `invoice-generator template my_template.docx`, change fonts, colours or the logo in Word and keep the
`{{ placeholders }}`. Use it with `--template my_template.docx`. The table row that contains
`{{description}}` is repeated for every item. A misspelled placeholder is reported instead of being left
in the invoice.

## Sending e-mail

Gmail needs an **App Password**, not your normal password: turn on 2-Step Verification in your Google
account, then create one at <https://myaccount.google.com/apppasswords>.

**In the desktop app:** open **E-mail settings…** and enter your address. The server and port are
filled in from the address for Gmail, Outlook/Hotmail, Yahoo, iCloud and Zoho (other providers: type
them in), together with a link to the page where that provider creates App Passwords. Enter the
password, press **Send test e-mail** to check everything and **Save**. Errors are explained in plain words (wrong password,
server not found, blocked port). Sending runs in the background, so the window does not freeze.
The settings are kept on your computer only, in `~/.invoice-generator/email.env`.

![E-mail settings](docs/screenshots/email-settings.png)

**On the command line:** copy `.env.example` to `.env` (it is in `.gitignore`) and fill it in, or set the
`SMTP_*` environment variables. Port 465 uses SSL, any other port STARTTLS. Some networks block port 587: for Gmail, Yahoo and Zoho the app then retries on 465 by itself.

### Your own e-mail text

In the app, **E-mail invoices… → Edit message…** opens an editor with the subject and text. Click a
placeholder to insert it; the preview on the right shows the e-mail for a real customer while you type, and a
misspelled placeholder is pointed out before anything is sent. **Reset to default** brings back the original text.
On the command line, put the same in a JSON file and pass `--message`:

```json
{"subject": "Invoice {invoice_number} from {company_name}",
 "body": "Dear {customer_name},\n\nYour invoice for {total} is attached.\n{payment_message}\n\nThanks,\n{company_name}"}
```

Placeholders: `{customer_name}` `{invoice_number}` `{total}` `{amount_due}` `{status}` `{payment_message}`
`{due_date}` `{issue_date}` `{company_name}`. `{payment_message}` fits the status: *"Please pay within 14 days,
by 19 December 2026."*, *"Payment is due on receipt."* or *"Paid in full on 01 December 2026. Thank you!"*

![Message editor](docs/screenshots/message.png)

Always try `--email preview` (or *Preview only* in the app) first and open one of the `.eml` files.
A good first test: put your own address in the orders file and send the invoices to yourself.

## Project structure

```text
invoice_generator/
├── models.py      # Company, Invoice, Item; Decimal money and rounding
├── numbers.py     # reading prices and quantities as people type them
├── loader.py      # Excel/CSV/JSON orders → invoices, validation with row numbers, numbering
├── word.py        # filling the .docx template, creating the default template
├── pdf.py         # drawing the PDF (fpdf2), merging and reading PDFs (pypdf + regex)
├── emailer.py     # messages with attachments, .eml previews, SMTP (SSL/STARTTLS), test e-mail
├── generator.py   # creates all files for a list of invoices (shared by CLI and app)
├── cli.py         # command line
├── gui.py         # desktop app (Tkinter) with a live invoice preview
└── templates/invoice_template.docx
```

## Running the tests

```bash
pip install -e ".[dev]"
pytest
```

The tests create real Word and PDF files and read them back. Sending e-mail is tested with a fake SMTP
server, so no account or internet connection is needed. They run on GitHub Actions on Linux and Windows.

## Ideas for later

- A logo image in the PDF header
- Credit notes and partial payments
- Reminder e-mails for overdue invoices

## License

MIT, see [LICENSE](LICENSE).
