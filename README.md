# Folder Watcher and File Router (Python)

Watches the shared folder where an accounts team's invoices, bank statements, purchase orders and payroll files arrive with names like `scan0042.pdf` and `Book1 (3).xlsx`. It reads each file (the text inside a PDF, the headers of a CSV or Excel sheet), works out what it is from rules in a YAML file, renames it to the house standard and moves it into the right client, year and month folder. It never overwrites or loses a file: duplicates, unreadable files and anything it is unsure about are set aside for a person, every decision goes into an audit log, and any run can be undone.

![Python](https://img.shields.io/badge/Python-3776AB?style=flat&logo=python&logoColor=white)
![YAML](https://img.shields.io/badge/YAML-rules-CB171E?style=flat&logo=yaml&logoColor=white)
![pdfplumber](https://img.shields.io/badge/pdfplumber-PDF%20text-red?style=flat)
![openpyxl](https://img.shields.io/badge/openpyxl-Excel-217346?style=flat)
![SQLite](https://img.shields.io/badge/SQLite-audit%20log-003B57?style=flat&logo=sqlite&logoColor=white)
![Tests](https://img.shields.io/badge/tests-9%20passing-brightgreen?style=flat)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=flat)

---

## The Problem

An accounts team keeps the books for several client companies. Everything reaches them through one shared `Inbox` folder: vendor invoices forwarded from e-mail, bank statement exports, purchase orders typed in Excel, the monthly payroll file. Nobody names anything properly. The inbox looks like this:

```
scan0042.pdf    Book1 (3).xlsx    statement.csv    WhatsApp Document 2026-05-21 at 10.14.32.pdf
```

So someone opens every file, works out which client and month it belongs to, renames it to the house standard, drags it into the right folder and tells the person who handles it. It takes an hour a day, and it goes wrong in predictable ways:

- the same invoice is saved twice under two names, and later paid twice
- a file is dragged into the wrong client's folder and is "lost" until the auditor asks for it
- a half-uploaded or damaged file is filed as if it were fine
- nobody can say who moved what, when, or where a file came from

## The Solution

```bash
python file_router.py run --inbox "S:/Accounts/Inbox" --library "S:/Accounts/Clients"
```

The router looks at the inbox every few seconds (or once, for a scheduled job) and, for every file:

1. **Waits until the file is complete.** A file that is still being copied or saved is left alone until its size has stopped changing and no other program has it open
2. **Checks for an exact duplicate.** It computes the file's SHA-256 *hash* (a fingerprint of the content: two files with the same hash have the same bytes). If that content has been filed before, the file goes to `Duplicates`
3. **Tries the rules in order.** The first rule whose conditions all hold wins: extension, file-name pattern, size, text inside the PDF, column headers of a CSV or Excel sheet, a cell value. The last rule is a *catch-all* that sends anything unclaimed to `Needs review`
4. **Pulls out fields** such as vendor, invoice number, date, client and the last 4 digits of a bank account, using regular expressions (text patterns) and lookup tables
5. **Fills the templates** `{vendor}_{invoice_no}_{date:%Y-%m-%d}.pdf` and `{client}/{date:%Y}/{date:%m}/Invoices/`
6. **Moves the file safely:** copy, check the copy's hash, then delete the original. An existing file is never overwritten; a clash gets ` (2)` and a warning
7. **Logs the decision** in SQLite and CSV, and writes one unsent e-mail draft (`.eml`) per recipient listing what arrived for them

```mermaid
flowchart LR
    A[Inbox<br>scan0042.pdf<br>Book1 3.xlsx<br>statement.csv] --> B{Finished<br>writing?}
    B -->|not yet| A
    B -->|yes| C{Empty or<br>seen before?}
    C -->|empty| Q[Quarantine]
    C -->|same SHA-256| D[Duplicates]
    C -->|new| E[Rules in order<br>first match wins]
    E -->|cannot be read| Q
    E -->|no rule, or a field missing| R[Needs review]
    E -->|match| F[Fill templates<br>copy, verify, delete]
    F --> G[Client / Year / Month / Type]
    F --> L[(Audit log<br>SQLite + CSV)]
    F --> M[.eml drafts]
```

## Sample Run

The bundled inbox holds 29 files for three clients (Northgate Retail, Kaveri Foods, Sahyadri Textiles): 12 invoices from 4 vendors with 4 different layouts, bank statements from 2 banks, purchase orders, a payroll register, and some planted trouble: two exact duplicates, a re-issued copy of an invoice, an invoice billed to a company that is not a client, a delivery note, a corrupt PDF, an empty file and a phone photo.

```bash
python file_router.py
```

With no command the script runs a demo: it copies the sample inbox to `output/demo/Inbox` and routes it once.

```
Demo: copied 29 sample files to output/demo/Inbox

Run 1: 29 file(s) ready in output/demo/Inbox
  routed      Acct_Statement_XX7310_01062026.csv           -> KaveriFoods/2026/05/Bank/KaveriFoods_CoastalBank_xx7310_2026-05.csv
  routed      Acct_Statement_XX8842_01062026.csv           -> SahyadriTextiles/2026/05/Bank/SahyadriTextiles_CoastalBank_xx8842_2026-05.csv
  routed      attachment (1).pdf                           -> KaveriFoods/2026/05/Invoices/Bluewave_BW-1099_2026-05-24.pdf
  routed      attachment.pdf                               -> Northgate/2026/05/Invoices/ApexOffice_AOS-2026-0115_2026-05-07.pdf
  routed      Bill May.pdf                                 -> SahyadriTextiles/2026/05/Invoices/Meridian_MFS-26-0651_2026-05-18.pdf
  routed      Book1 (3).xlsx                               -> KaveriFoods/2026/05/Purchase Orders/PO_PO-KF-2291_2026-05-21.xlsx
  routed      Book1.xlsx                                   -> Northgate/2026/05/Purchase Orders/PO_PO-NR-0412_2026-05-14.xlsx
  review      Book2.xlsx                                   -> Needs review/Book2.xlsx
              ! no rule matched
  routed      CamScanner 05-06-2026.pdf                    -> Northgate/2026/05/Invoices/Crestline_CR-88887_2026-05-08.pdf
  routed      doc20260514.pdf                              -> SahyadriTextiles/2026/06/Invoices/ApexOffice_AOS-2026-0201_2026-06-05.pdf
  review      doc_0611.pdf                                 -> Needs review/doc_0611.pdf
              ! no rule matched
  review      fwd_invoice.pdf                              -> Needs review/fwd_invoice.pdf
              ! looks like 'Invoice - Bluewave Logistics' but could not find: client
  routed      IMG-PDF-0007.pdf                             -> Northgate/2026/05/Invoices/Bluewave_BW-1996_2026-05-26.pdf
  review      IMG_20260603_101512.heic                     -> Needs review/IMG_20260603_101512.heic
              ! no rule matched
  routed      invoice (2).pdf                              -> Northgate/2026/05/Invoices/Crestline_CR-88167_2026-05-31.pdf
  routed      Invoice.pdf                                  -> Northgate/2026/05/Invoices/Crestline_CR-88686_2026-05-19.pdf
  routed      Invoice_copy.pdf                             -> Northgate/2026/05/Invoices/Crestline_CR-88686_2026-05-19 (2).pdf
              ! name clash: Crestline_CR-88686_2026-05-19.pdf already exists, saved as Crestline_CR-88686_2026-05-19 (2).pdf (check for a near-duplicate)
  routed      PO new.xlsx                                  -> SahyadriTextiles/2026/06/Purchase Orders/PO_PO-ST-0788_2026-06-04.xlsx
  routed      salary final FINAL.xlsx                      -> KaveriFoods/2026/05/Payroll/Payroll_KaveriFoods_2026-05.xlsx
  routed      scan0042.pdf                                 -> KaveriFoods/2026/05/Invoices/Meridian_MFS-26-0510_2026-05-19.pdf
  duplicate   scan0042_resend.pdf                          -> Duplicates/scan0042_resend.pdf
              ! same content (SHA-256) as KaveriFoods/2026/05/Invoices/Meridian_MFS-26-0510_2026-05-19.pdf
  routed      scan0043.pdf                                 -> KaveriFoods/2026/05/Invoices/Meridian_MFS-26-0505_2026-05-31.pdf
  routed      scan0051.pdf                                 -> KaveriFoods/2026/05/Invoices/ApexOffice_AOS-2026-0274_2026-05-19.pdf
  quarantine  scan0057.pdf                                 -> Quarantine/scan0057.pdf
              ! could not read this PDF file (PdfminerException: Unexpected EOF) while checking rule 'Invoice - Apex Office Supplies'
  routed      statement (1).csv                            -> SahyadriTextiles/2026/06/Bank/SahyadriTextiles_HilltopBank_xx0937_2026-06.csv
  routed      statement.csv                                -> Northgate/2026/05/Bank/Northgate_HilltopBank_xx4521_2026-05.csv
  duplicate   statement_copy.csv                           -> Duplicates/statement_copy.csv
              ! same content (SHA-256) as Northgate/2026/05/Bank/Northgate_HilltopBank_xx4521_2026-05.csv
  quarantine  upload.pdf                                   -> Quarantine/upload.pdf
              ! empty file (0 bytes): probably a failed upload or save; ask the sender again
  routed      WhatsApp Document 2026-05-21 at 10.14.32.pdf -> KaveriFoods/2026/05/Invoices/Bluewave_BW-1591_2026-05-14.pdf
29 file(s) in 4.9 sec: 21 routed, 4 review, 2 duplicate, 2 quarantine
Notification drafts (not sent): 5 in output/demo/state/drafts
```

### Before and after

![The inbox before and the library after one run](images/before_after.png)

**What this says:** 21 of the 29 files were renamed and filed with no human involved, each under its client, year, month and document type. The other 8 were not guessed at: they sit in three clearly named folders, each with a reason in the log. All 29 files are accounted for, and every one is byte-for-byte the file that arrived (the end-to-end test checks the hash of each).

### Files by rule

![Files routed by rule and action](images/files_by_rule.png)

**What this says:** each rule claimed the files it was written for. The one `review` under *Invoice - Bluewave Logistics* is the invoice billed to Orchid Hotels: the layout was recognised, but Orchid is not a client, so the router stopped rather than invent a folder. The delivery note from Apex was not taken by the Apex invoice rule because that rule also requires the words "TAX INVOICE".

### Daily summary

`python file_router.py report --workspace output/demo` (the demo prints it too):

```
File router: daily summary for 14-Dec-2026
==========================================
Runs: 1   Files handled: 29   Undone: 0

By action
  routed        21
  review         4
  duplicate      2
  quarantine     2

By rule
  Invoice - Apex Office Supplies        3 routed
  Invoice - Bluewave Logistics          3 routed, 1 review
  Invoice - Crestline IT Services       4 routed
  Invoice - Meridian Facility Services  3 routed
  Bank statement - Hilltop Bank         2 routed
  Bank statement - Coastal Bank         2 routed
  Payroll register                      1 routed
  Purchase order                        3 routed
  Catch-all - needs review              3 review
  (duplicate check)                     2 duplicate
  (empty-file check)                    1 quarantine
  (unreadable file)                     1 quarantine

Needs a person (8)
  review      Book2.xlsx                       no rule matched
  review      doc_0611.pdf                     no rule matched
  review      fwd_invoice.pdf                  looks like 'Invoice - Bluewave Logistics' but could not find: client
  review      IMG_20260603_101512.heic         no rule matched
  duplicate   scan0042_resend.pdf              same content (SHA-256) as KaveriFoods/2026/05/Invoices/Meridian_MFS-26-0510_2026-05-19.pdf
  quarantine  scan0057.pdf                     could not read this PDF file (PdfminerException: Unexpected EOF) while checking rule 'Invoice - Apex Office Supplies'
  duplicate   statement_copy.csv               same content (SHA-256) as Northgate/2026/05/Bank/Northgate_HilltopBank_xx4521_2026-05.csv
  quarantine  upload.pdf                       empty file (0 bytes): probably a failed upload or save; ask the sender again

Filed under a new name because the name was taken (check for near-duplicates)
  Invoice_copy.pdf                 -> Northgate/2026/05/Invoices/Crestline_CR-88686_2026-05-19 (2).pdf
```

**What this says:** the supervisor's to-do list for the day is 8 files plus 1 possible near-duplicate, each with the reason. `Invoice_copy.pdf` is the same invoice re-issued with an extra line, so its bytes (and hash) differ from the first copy; the hash check cannot catch it, but the name clash does, and it is flagged instead of overwriting.

### Undo

Every move is in the log, so a run can be reversed exactly:

```bash
python file_router.py undo --workspace output/demo
```

```
Undoing run 1: 29 file(s) (logged as run 2)
  restored  KaveriFoods/2026/05/Invoices/Bluewave_BW-1591_2026-05-14.pdf   -> WhatsApp Document 2026-05-21 at 10.14.32.pdf
  restored  Quarantine/upload.pdf                                          -> upload.pdf
  restored  Duplicates/statement_copy.csv                                  -> statement_copy.csv
  restored  Northgate/2026/05/Bank/Northgate_HilltopBank_xx4521_2026-05.csv -> statement.csv
  ...
29 file(s) back in output/demo/Inbox
```

The files come back with their original names, bytes and modified times, and the folders the run created are removed once empty. Undo is itself logged (as `undone` rows pointing at the decisions they reverse), and the log cannot be edited: SQLite triggers reject any `UPDATE` or `DELETE`. A file that was changed after filing, or whose original name is taken again in the inbox, is left where it is and reported.

### Dry run

```bash
python file_router.py run --once --dry-run --inbox sample-data/inbox --library output/Library
```

```
DRY RUN (nothing will be moved): 29 file(s) ready in sample-data/inbox
  routed      Acct_Statement_XX7310_01062026.csv           -> KaveriFoods/2026/05/Bank/KaveriFoods_CoastalBank_xx7310_2026-05.csv
  ...
29 file(s) in 4.1 sec: 21 routed, 4 review, 2 duplicate, 2 quarantine
```

Same decisions, but no file is moved and no folder, log or draft is created. Use it every time the rules change.

### Notification drafts

One `.eml` file per recipient, ready to open in Outlook (the `X-Unsent: 1` header opens it as a draft). Nothing is ever sent. `run001_bank-recon@example.com.eml`:

```
Hello,

4 file(s) for you arrived in the shared inbox and were filed (run 1, 14-Dec-2026 14:45).

  Acct_Statement_XX7310_01062026.csv
      routed: KaveriFoods/2026/05/Bank/KaveriFoods_CoastalBank_xx7310_2026-05.csv
  Acct_Statement_XX8842_01062026.csv
      routed: SahyadriTextiles/2026/05/Bank/SahyadriTextiles_CoastalBank_xx8842_2026-05.csv
  statement (1).csv
      routed: SahyadriTextiles/2026/06/Bank/SahyadriTextiles_HilltopBank_xx0937_2026-06.csv
  statement.csv
      routed: Northgate/2026/05/Bank/Northgate_HilltopBank_xx4521_2026-05.csv

This draft was written by the file router and has not been sent.
```

### The audit log

Every decision is one row in `audit_log.sqlite`, mirrored to `audit_log.csv` for Excel. Four rows from the demo (hash shortened, full paths left out here):

| id | original_name | sha256 | rule | fields | action |
|---|---|---|---|---|---|
| 20 | scan0042.pdf | 9ddace07123b... | Invoice - Meridian Facility Services | `{"client": "KaveriFoods", "date": "2026-05-19", "invoice_no": "MFS/26/0510", "vendor": "Meridian"}` | routed |
| 21 | scan0042_resend.pdf | 9ddace07123b... | (duplicate check) | `{}` | duplicate |
| 24 | scan0057.pdf | a8bcc159235c... | (unreadable file) | `{}` | quarantine |
| 26 | statement.csv | 9aed68689a5a... | Bank statement - Hilltop Bank | `{"acct4": "4521", "bank": "HilltopBank", "client": "Northgate", "date": "2026-05-29"}` | routed |

Each row also holds the time, run id, size, original path, new path and the note.

### A rules file with mistakes

The rules are checked before anything moves, and every problem is listed in plain words:

```
output/my_rules.yaml has 5 problem(s):
  - Rule 1 ('Invoice - Apex Office Supplies'): unknown match condition 'extention' (did you mean 'extension'?)
  - Rule 1 ('Invoice - Apex Office Supplies'), field 'invoice_no': regex 'Invoice No\s*:\s*[A-Z0-9-]+' needs a capture group ( ) around the value
  - Rule 1 ('Invoice - Apex Office Supplies'): rename uses {vendor} but no field 'vendor' is extracted or set (available: date, ext, invoice_no, original, received, rule, stem)
  - Rule 1 ('Invoice - Apex Office Supplies'): destination uses {client} but no field 'client' is extracted or set (available: date, ext, invoice_no, original, received, rule, stem)
  - Rule 2 is a catch-all but is not the last rule: rule 3 could never match
```

## What It Handles

| Situation | What the router does |
|---|---|
| A file still being copied or saved | Waits until its size and modified time have been still for `stable_seconds` and no program holds it open; in `--once` mode gives up after `max_wait_seconds` and leaves it for the next run |
| Same content under another name | SHA-256 match against the log and the destination folder: moved to `Duplicates`, never filed twice |
| Same invoice re-issued (different bytes) | Cannot be caught by the hash; the target name is taken, so it is saved as ` (2)` and flagged as a possible near-duplicate |
| A file already at the target path | Never overwritten: a ` (2)`, ` (3)`... suffix, and a note in the log |
| Corrupt PDF or Excel file | `Quarantine`, with the parser's error message |
| Zero-byte file | `Quarantine` ("probably a failed upload") |
| Scanned PDF with no text layer | `Needs review`, with a note that it needs OCR |
| Known layout, unknown client | `Needs review`, naming the field that could not be found; never a made-up folder |
| Unknown file type | `Needs review` via the catch-all |
| Office lock files (`~$Book1.xlsx`), `.tmp`, `Thumbs.db` | Ignored and reported, left where they are |
| `BW/1058` inside a file name | Characters that are not allowed in names become `-`; a field value can never create a folder or climb out of the library |
| Bank CSV with preamble rows above the header | The header row is found anywhere in the first 30 rows |
| Copy fails half way, or the disk returns different bytes | The partial copy is deleted, the original stays in the inbox, the run logs an `error` |
| Ctrl+C while watching | The file being moved is finished first, then the watcher stops cleanly |
| A mistake in the rules | Listed before anything moves, with a "did you mean" hint for misspelt keys |

## How to Use

```bash
pip install -r requirements.txt
```

See what would happen to your own inbox, without moving anything:

```bash
python file_router.py run --once --dry-run --inbox "S:/Accounts/Inbox" --library "S:/Accounts/Clients"
```

Keep watching (Ctrl+C to stop):

```bash
python file_router.py run --inbox "S:/Accounts/Inbox" --library "S:/Accounts/Clients"
```

One pass, for Windows Task Scheduler or cron:

```bash
python file_router.py run --once --inbox "S:/Accounts/Inbox" --library "S:/Accounts/Clients"
```

Undo the last run, or a given run:

```bash
python file_router.py undo --run-id 12
```

Daily summary for a given day, with the two charts for the last run:

```bash
python file_router.py report --date 2026-06-03 --charts images
```

Check a rules file:

```bash
python file_router.py validate --config my_rules.yaml
```

Recreate the sample inbox, and run the tests:

```bash
python make_sample_data.py
```

```bash
python -m pytest
```

| Option | Default | Description |
|---|---|---|
| `--config` | `rules.yaml` | Rules file (settings, lookup tables, rules) |
| `--inbox` | `settings.inbox` | Folder to watch (top level only; sub-folders are not entered) |
| `--library` | `settings.library` | Root folder that files are filed into; `Needs review`, `Duplicates` and `Quarantine` live here too |
| `--state` | `settings.state` | Folder for the audit log, `.eml` drafts and daily reports |
| `--workspace` | none | Shortcut: one folder holding `Inbox/`, `Library/` and `state/` |
| `--once` | off | One pass, then exit |
| `--dry-run` | off | Show the decisions; change nothing |
| `--interval` | `settings.poll_seconds` (10) | Seconds between looks at the inbox |
| `--stable-seconds` | `settings.stable_seconds` (5) | How long a file must be unchanged before it is touched |
| `--run-id` | last run | Which run `undo` reverses |
| `--date` | today | Day for `report` |

**Writing a rule.** A rule has conditions under `match`, fields under `extract`, and two templates. This one files Hilltop Bank statements; the account number comes from inside the file and the statement month from the latest transaction date:

```yaml
- name: Bank statement - Hilltop Bank
  match:
    extension: csv
    text_contains: ["Hilltop Bank"]
    headers: [Txn Date, Narration, Debit, Credit]
  extract:
    acct4: 'Account Number\s*,\s*X*(\d{4})\b'
    client: {regex: 'Account Number\s*,\s*X*(\d{4})\b', lookup: accounts}
    date: {column: Txn Date, pick: max, date_format: '%d/%m/%Y'}
  set: {bank: HilltopBank}
  rename: "{client}_{bank}_xx{acct4}_{date:%Y-%m}.csv"
  destination: "{client}/{date:%Y}/{date:%m}/Bank/"
  notify: bank-recon@example.com
```

Conditions: `extension`, `name` (glob such as `Acct_Statement_*.csv`), `name_regex`, `min_size` / `max_size` (`"5 MB"`), `text_contains`, `text_regex`, `headers`, `cell_value`. A field can come `from: name` instead of the content, can try a list of regexes and a list of date formats, and can be mapped through a lookup table (for example, the text "Northgate Retail" or the account ending 4521 both map to the folder `Northgate`). Built-in fields: `{original}`, `{stem}`, `{ext}`, `{received}` (the file's modified time) and `{rule}`. The full commented example is [rules.yaml](rules.yaml).

## About the Sample Data and the Limits

The sample inbox is created by `make_sample_data.py` with a fixed seed: the companies, vendors, people and amounts are made up, and the same seed gives byte-identical files. The expected place of every file is saved in `sample-data/expected_routing.csv`, written from what the generator knows it put in each file, and the end-to-end test checks all 29 against it.

Limits worth knowing:

- **Rules are only as good as their patterns.** A new vendor layout needs a new rule (or a new regex). Until then its invoices go to `Needs review`, which is safe but not automatic
- **No OCR.** A scanned PDF without a text layer cannot be read, so it goes to review with a note saying so
- **Near-duplicates are flagged, not proven.** Two different files that produce the same name get ` (2)` and a warning; the router cannot know whether they are the same invoice
- **The history is the log.** A file that someone deletes from the library by hand is still "seen before" for duplicate checks, until that run is undone
- **Files are handled in name order**, one at a time, and only the top level of the inbox is read
- **Watching is by polling** (the standard library's `os.scandir` every few seconds), not by operating-system change events. That is simple and works on network drives, at the cost of a few seconds' delay
- **The "file is complete" check is a best effort.** Size and time stability plus a Windows sharing-lock test cover scanners, e-mail saves and copy jobs; a program that pauses for longer than `stable_seconds` in the middle of writing could still be caught, so set it generously for slow senders

## Project Structure

```
folder-watcher-file-router/
├── file_router.py            # rules, matching, safe moves, watcher, audit log, undo, report, charts
├── rules.yaml                # routing rules for the sample clients (commented)
├── make_sample_data.py       # recreates the messy sample inbox (fixed seed)
├── sample-data/
│   ├── inbox/                # 29 sample files: PDFs, CSVs, Excel, and the broken ones
│   └── expected_routing.csv  # where every sample file should end up
├── tests/
│   └── test_router.py        # 9 tests
├── images/                   # charts shown in this README (made by the demo)
├── requirements.txt
├── README.md
└── LICENSE
```

## Roadmap

- [ ] OCR fallback for scanned PDFs, so they can be matched instead of sent to review
- [ ] A small Excel or HTML screen for the review folder: pick the client and type, and the router files it and learns a rule suggestion
- [ ] Run as a Windows service with a heartbeat file, so a stopped watcher is noticed

---

**Author:** [Swaminathan Narayanan](https://www.linkedin.com/in/swaminathan-narayanan-9781a7154/): Data Analytics | Excel & VBA Automation | Python | SQL | Power BI
