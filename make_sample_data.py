"""Create the messy sample inbox for the file router (fixed seed, so every run gives the same files).

An outsourced accounts team keeps the books of three clients: Northgate Retail Pvt Ltd,
Kaveri Foods Pvt Ltd and Sahyadri Textiles Ltd. Everything arrives in one shared inbox under
whatever name the sender's scanner, phone or bank gave it. This script writes 29 such files to
sample-data/inbox/ and the routing a person would expect to sample-data/expected_routing.csv.

What is in the inbox (problems planted on purpose):
    12 PDF invoices from 4 vendors, each with its own layout and wording
       (Invoice No / Invoice # / Bill Number / Invoice Ref; four date formats)
    4  bank statement CSVs from 2 banks: Hilltop Bank (preamble rows above the header,
       account number inside the file) and Coastal Bank (no preamble, account number in the file name)
    3  Excel purchase orders and 1 Excel payroll register
    2  exact duplicates (same bytes, different name): an invoice and a bank statement sent twice
    1  near-duplicate: the same invoice re-issued with a "re-sent" footer, so the bytes differ
    1  invoice billed to a company that is not a client (the vendor rule matches, the client is unknown)
    1  delivery note from a known vendor (not an invoice, so no invoice rule should claim it)
    1  Excel sheet that is not a PO or payroll (petty cash)
    1  corrupt PDF, 1 zero-byte file, 1 file of an unknown type (.heic photo)

Usage:
    python make_sample_data.py

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/folder-watcher-file-router
"""
from __future__ import annotations

import csv
import hashlib
import os
import random
import re
import shutil
import zipfile
from calendar import monthrange
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

SEED = 42
HERE = Path(__file__).resolve().parent
INBOX = HERE / "sample-data" / "inbox"
EXPECTED = HERE / "sample-data" / "expected_routing.csv"

CLIENTS = {  # full name -> client folder
    "Northgate Retail Pvt Ltd": "Northgate",
    "Kaveri Foods Pvt Ltd": "KaveriFoods",
    "Sahyadri Textiles Ltd": "SahyadriTextiles",
}
VENDORS = {
    "apex": ("Apex Office Supplies", "ApexOffice",
             [("A4 copier paper (ream)", 260), ("Toner cartridge 88A", 3150), ("Box files (pack of 10)", 640),
              ("Whiteboard markers (box)", 410)]),
    "bluewave": ("Bluewave Logistics", "Bluewave",
                 [("Freight Pune - Chennai (per tonne)", 4200), ("Loading and unloading", 1800),
                  ("Transit insurance", 950)]),
    "crestline": ("Crestline IT Services LLP", "Crestline",
                  [("Annual maintenance - desktops", 18500), ("Firewall licence renewal", 42000),
                   ("On-site support visit", 3500)]),
    "meridian": ("Meridian Facility Services", "Meridian",
                 [("Housekeeping staff (per month)", 38000), ("Security guards (per month)", 52000),
                  ("Pest control", 4800)]),
}
W, H = A4
rng = random.Random(SEED)


def money(x: float) -> str:
    return f"Rs {x:,.2f}"


def items_for(vendor: str) -> list[tuple[str, int, int]]:
    catalogue = VENDORS[vendor][2]
    chosen = rng.sample(catalogue, k=min(len(catalogue), rng.randint(2, 3)))
    return [(name, rng.randint(1, 12), rate) for name, rate in chosen]


def items_table(c: canvas.Canvas, items, y: float, x0: float = 50) -> tuple[float, int]:
    c.setFont("Helvetica-Bold", 10)
    for x, text in ((x0, "Description"), (330, "Qty"), (390, "Rate"), (480, "Amount")):
        c.drawString(x, y, text)
    c.line(x0, y - 4, W - 50, y - 4)
    c.setFont("Helvetica", 10)
    subtotal = 0
    for name, qty, rate in items:
        y -= 18
        amount = qty * rate
        subtotal += amount
        c.drawString(x0, y, name)
        c.drawRightString(350, y, str(qty))
        c.drawRightString(450, y, f"{rate:,.2f}")
        c.drawRightString(W - 50, y, f"{amount:,.2f}")
    return y, subtotal


def totals(c, y, subtotal, labels=("Subtotal", "GST (18%)", "Grand Total")):
    tax = round(subtotal * 0.18, 2)
    y -= 28
    for label, value in zip(labels, (subtotal, tax, subtotal + tax)):
        c.setFont("Helvetica-Bold" if label == labels[-1] else "Helvetica", 10)
        c.drawString(360, y, label)
        c.drawRightString(W - 50, y, money(value))
        y -= 16
    return y


def pdf_apex(path, inv_no, inv_date, client, items, footer=None, delivery_note=False):
    c = canvas.Canvas(str(path), pagesize=A4, invariant=1)
    c.setFont("Helvetica-Bold", 18)
    c.drawString(50, H - 60, "Apex Office Supplies")
    c.setFont("Helvetica", 9)
    c.drawString(50, H - 76, "Plot 14, MIDC Bhosari, Pune 411026  |  GSTIN 27AAPCA1234F1Z5  |  sales@example.com")
    c.setFont("Helvetica-Bold", 15)
    c.drawRightString(W - 50, H - 60, "DELIVERY NOTE" if delivery_note else "TAX INVOICE")
    c.setFont("Helvetica", 10)
    y = H - 120
    rows = ([("DN No", inv_no), ("Dispatch Date", inv_date.strftime("%d/%m/%Y")), ("Deliver To", client)]
            if delivery_note else
            [("Invoice No", inv_no), ("Invoice Date", inv_date.strftime("%d/%m/%Y")), ("Bill To", client)])
    for label, value in rows:
        c.drawString(50, y, f"{label}: {value}")
        y -= 16
    y, subtotal = items_table(c, items, y - 24)
    if delivery_note:
        c.drawString(50, y - 40, "Goods received in good condition. Signature: ____________")
    else:
        totals(c, y, subtotal)
        c.setFont("Helvetica", 8)
        c.drawString(50, 80, "Payment due within 30 days. Bank: Hilltop Bank, A/c 0012 3456 7890, IFSC HILT0000123")
    if footer:
        c.setFont("Helvetica-Oblique", 9)
        c.drawString(50, 60, footer)
    c.save()


def pdf_bluewave(path, inv_no, inv_date, client, items, footer=None):
    c = canvas.Canvas(str(path), pagesize=A4, invariant=1)
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(W / 2, H - 60, "BLUEWAVE LOGISTICS")
    c.setFont("Helvetica", 9)
    c.drawCentredString(W / 2, H - 75, "Door 7, Harbour Road, Chennai 600001  |  GSTIN 33AABCB5678K1Z2")
    c.line(50, H - 85, W - 50, H - 85)
    c.setFont("Helvetica", 11)
    c.drawString(50, H - 110, f"Invoice # {inv_no}")
    c.drawRightString(W - 50, H - 110, f"Date: {inv_date:%B} {inv_date.day}, {inv_date:%Y}")
    c.drawString(50, H - 130, f"Billed To: {client}")
    y, subtotal = items_table(c, items, H - 170)
    totals(c, y, subtotal, ("Sub Total", "Tax @ 18%", "Amount Due"))
    if footer:
        c.setFont("Helvetica-Oblique", 9)
        c.drawString(50, 60, footer)
    c.save()


def pdf_crestline(path, inv_no, inv_date, client, items):
    c = canvas.Canvas(str(path), pagesize=A4, invariant=1)
    c.setFillColorRGB(0.12, 0.31, 0.47)
    c.rect(0, H - 40, W, 40, stroke=0, fill=1)
    c.setFillColorRGB(0, 0, 0)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, H - 75, "Crestline IT Services LLP")
    c.setFont("Helvetica", 9)
    c.drawString(50, H - 90, "4th Floor, Tech Park, Whitefield, Bengaluru 560066")
    c.setFont("Helvetica", 10)
    c.drawString(50, H - 125, f"Customer: {client}")
    c.drawString(340, H - 125, f"Bill Number: {inv_no}")
    c.drawString(340, H - 141, f"Dated: {inv_date:%Y-%m-%d}")
    y, subtotal = items_table(c, items, H - 185)
    totals(c, y, subtotal, ("Net Amount", "IGST @ 18%", "Total Payable"))
    c.save()


def pdf_meridian(path, inv_no, inv_date, client, items):
    c = canvas.Canvas(str(path), pagesize=A4, invariant=1)
    c.setFillColorRGB(0.35, 0.35, 0.35)
    c.rect(40, H - 90, W - 80, 50, stroke=0, fill=1)
    c.setFillColorRGB(1, 1, 1)
    c.setFont("Helvetica-Bold", 17)
    c.drawString(55, H - 72, "MERIDIAN FACILITY SERVICES")
    c.setFillColorRGB(0, 0, 0)
    c.setFont("Helvetica", 10)
    c.rect(40, H - 175, 250, 70)
    c.drawString(50, H - 125, f"Invoice Ref: {inv_no}")
    c.drawString(50, H - 145, f"Invoice Date: {inv_date:%d-%b-%Y}")
    c.drawString(50, H - 165, "Period: monthly service")
    c.drawString(320, H - 125, f"Client: {client}")
    y, subtotal = items_table(c, items, H - 210)
    totals(c, y, subtotal, ("Taxable Value", "GST 18%", "Invoice Total"))
    c.save()


PDF_WRITERS = {"apex": pdf_apex, "bluewave": pdf_bluewave, "crestline": pdf_crestline, "meridian": pdf_meridian}


def invoice_number(vendor: str) -> str:
    if vendor == "apex":
        return f"AOS-2026-{rng.randint(100, 399):04d}"
    if vendor == "bluewave":
        return f"BW/{rng.randint(1000, 1999)}"
    if vendor == "crestline":
        return f"CR-{rng.randint(88000, 88999)}"
    return f"MFS/26/{rng.randint(100, 999):04d}"


def clean(value: str) -> str:
    return value.replace("/", "-")


def random_date(start: date, days: int) -> date:
    return start + timedelta(days=rng.randrange(days))


# --------------------------------------------------------------------------- bank statements, Excel

def hilltop_csv(path, client, acct, month_start):
    balance = rng.randint(400_000, 1_500_000)
    lines = [["Hilltop Bank Ltd - Account Statement"], ["Account Name", client],
             ["Account Number", f"XXXXXXXX{acct}"],
             ["Statement Period", f"{month_start:%d/%m/%Y} to {month_start.replace(day=monthrange(month_start.year, month_start.month)[1]):%d/%m/%Y}"], [],
             ["Txn Date", "Narration", "Debit", "Credit", "Balance"]]
    days = sorted(rng.sample(range(0, 29), 14))
    for d in days:
        if rng.random() < 0.6:
            amt = rng.randint(2_000, 90_000)
            balance -= amt
            debit, credit = f"{amt:.2f}", ""
            text = rng.choice(["NEFT-APEX OFFICE SUPPLIES", "UPI/BLUEWAVE LOGISTICS", "CHQ 004512 CRESTLINE IT",
                               "ACH DR ELECTRICITY BOARD", "SALARY TRF BATCH 05", "GST PAYMENT CHALLAN"])
        else:
            amt = rng.randint(10_000, 250_000)
            balance += amt
            debit, credit = "", f"{amt:.2f}"
            text = rng.choice(["NEFT CR-CUSTOMER RECEIPT", "IMPS CR-RETAIL COLLECTION", "CASH DEPOSIT BR 0123"])
        lines.append([(month_start + timedelta(days=d)).strftime("%d/%m/%Y"), text, debit, credit, f"{balance:.2f}"])
    with open(path, "w", newline="", encoding="utf-8") as fh:
        csv.writer(fh).writerows(lines)
    return month_start + timedelta(days=days[-1])


def coastal_csv(path, month_start):
    balance = rng.randint(300_000, 900_000)
    lines = [["Value Date", "Particulars", "Withdrawals", "Deposits", "Balance"]]
    days = sorted(rng.sample(range(0, 29), 12))
    for d in days:
        amt = rng.randint(3_000, 120_000)
        out = rng.random() < 0.55
        balance += -amt if out else amt
        lines.append([(month_start + timedelta(days=d)).isoformat(),
                      rng.choice(["RTGS/MERIDIAN FACILITY", "NEFT/RAW MATERIAL SUPPLIER", "POS/FUEL STATION"])
                      if out else rng.choice(["NEFT/DISTRIBUTOR RECEIPT", "RTGS/EXPORT PROCEEDS"]),
                      f"{amt:.2f}" if out else "", "" if out else f"{amt:.2f}", f"{balance:.2f}"])
    with open(path, "w", newline="", encoding="utf-8") as fh:
        csv.writer(fh).writerows(lines)


def save_workbook(wb: Workbook, path: Path) -> None:
    """Save, then rewrite the zip with fixed timestamps so the same seed gives the same bytes."""
    wb.save(path)
    with zipfile.ZipFile(path) as src:
        entries = [(info.filename, src.read(info.filename)) for info in src.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for name, data in entries:
            if name == "docProps/core.xml":    # openpyxl stamps the save time here
                data = re.sub(rb"<dcterms:modified([^>]*)>[^<]*<", rb"<dcterms:modified\1>2026-06-01T09:00:00Z<", data)
            dst.writestr(zipfile.ZipInfo(name, date_time=(2026, 6, 1, 9, 0, 0)), data, zipfile.ZIP_DEFLATED)


def fixed_props(wb: Workbook) -> None:
    wb.properties.creator = "Accounts"
    wb.properties.created = wb.properties.modified = datetime(2026, 6, 1, 9, 0)


def po_xlsx(path, po_no, po_date, buyer, supplier):
    wb = Workbook()
    fixed_props(wb)
    ws = wb.active
    ws.title = "PO"
    ws["A1"] = "PURCHASE ORDER"
    ws["A1"].font = Font(bold=True, size=14)
    for r, (label, value) in enumerate([("PO Number", po_no), ("PO Date", po_date.strftime("%d/%m/%Y")),
                                        ("Buyer", buyer), ("Supplier", supplier)], start=3):
        ws.cell(r, 1, label).font = Font(bold=True)
        ws.cell(r, 2, value)
    ws.append([])
    ws.append(["Item", "Qty", "Rate (Rs)", "Amount (Rs)"])
    total = 0
    for name, qty, rate in items_for(rng.choice(list(VENDORS))):
        ws.append([name, qty, rate, qty * rate])
        total += qty * rate
    ws.append(["Total", None, None, total])
    ws.column_dimensions["A"].width = 34
    save_workbook(wb, path)


FIRST = ["Arjun", "Priya", "Ravi", "Meena", "Suresh", "Lakshmi", "Karthik", "Divya", "Anil", "Kavitha", "Manoj",
         "Deepa", "Vikram", "Asha"]
LAST = ["Iyer", "Nair", "Kulkarni", "Reddy", "Menon", "Patil", "Rao", "Sharma", "Pillai", "Desai"]


def payroll_xlsx(path, company, month):
    wb = Workbook()
    fixed_props(wb)
    ws = wb.active
    ws.title = "Payroll"
    ws["A1"] = "Payroll Register"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Company: {company}"
    ws["A3"] = f"Pay Month: {month:%B %Y}"
    ws.append([])
    ws.append(["Emp ID", "Employee Name", "Department", "Gross Pay", "PF", "TDS", "Net Pay"])
    for i in range(12):
        gross = rng.randrange(22_000, 140_000, 500)
        pf, tds = round(min(gross, 15_000) * 0.12), round(max(gross - 50_000, 0) * 0.1)
        ws.append([f"KF{1001 + i}", f"{rng.choice(FIRST)} {rng.choice(LAST)}",
                   rng.choice(["Production", "Sales", "Accounts", "Stores", "Quality"]), gross, pf, tds,
                   gross - pf - tds])
    save_workbook(wb, path)


def petty_cash_xlsx(path):
    wb = Workbook()
    fixed_props(wb)
    ws = wb.active
    ws.append(["Petty cash - May"])
    ws.append([])
    ws.append(["Date", "Particulars", "Amount (Rs)"])
    for d in sorted(rng.sample(range(1, 29), 8)):
        ws.append([f"{d:02d}/05/2026", rng.choice(["Tea and snacks", "Courier", "Auto fare", "Stationery"]),
                   rng.randint(60, 900)])
    save_workbook(wb, path)


# --------------------------------------------------------------------------- build the inbox

def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main() -> None:
    if INBOX.exists():
        shutil.rmtree(INBOX)
    INBOX.mkdir(parents=True)
    files: list[dict] = []   # name, folder, filed_name (expected when routed), action, why

    def add(name, action, folder, filed_name, why):
        files.append({"name": name, "action": action, "folder": folder, "filed_name": filed_name, "why": why})

    # 12 invoices: 3 per vendor, clients and dates at random
    names = ["scan0042.pdf", "scan0043.pdf", "scan0051.pdf", "Invoice.pdf", "invoice (2).pdf", "doc20260514.pdf",
             "WhatsApp Document 2026-05-21 at 10.14.32.pdf", "attachment.pdf", "attachment (1).pdf",
             "IMG-PDF-0007.pdf", "Bill May.pdf", "CamScanner 05-06-2026.pdf"]
    rng.shuffle(names)
    invoices = {}
    for i, vendor in enumerate(v for v in VENDORS for _ in range(3)):
        name = names[i]
        client = rng.choice(list(CLIENTS))
        inv_no, inv_date, items = invoice_number(vendor), random_date(date(2026, 5, 2), 40), items_for(vendor)
        PDF_WRITERS[vendor](INBOX / name, inv_no, inv_date, client, items)
        invoices[name] = (vendor, inv_no, inv_date, client, items)
        code = VENDORS[vendor][1]
        add(name, "routed", f"{CLIENTS[client]}/{inv_date:%Y/%m}/Invoices",
            f"{code}_{clean(inv_no)}_{inv_date:%Y-%m-%d}.pdf", f"{VENDORS[vendor][0]} invoice")

    # exact duplicate: the same PDF sent twice
    shutil.copyfile(INBOX / "scan0042.pdf", INBOX / "scan0042_resend.pdf")
    first = next(f for f in files if f["name"] == "scan0042.pdf")
    add("scan0042_resend.pdf", "routed", first["folder"], first["filed_name"], "exact copy of scan0042.pdf")

    # near-duplicate: the invoice in Invoice.pdf re-issued with a footer, so the bytes differ
    vendor, inv_no, inv_date, client, items = invoices["Invoice.pdf"]
    if vendor in ("apex", "bluewave"):
        PDF_WRITERS[vendor](INBOX / "Invoice_copy.pdf", inv_no, inv_date, client, items,
                            footer="Duplicate copy re-sent on request")
    else:
        PDF_WRITERS[vendor](INBOX / "Invoice_copy.pdf", inv_no, inv_date, client, items + [("Re-issued copy", 1, 0)])
    same = next(f for f in files if f["name"] == "Invoice.pdf")
    add("Invoice_copy.pdf", "routed", same["folder"], same["filed_name"], "re-issued copy of Invoice.pdf (different bytes)")

    # an invoice from a known vendor to a company that is not a client
    pdf_bluewave(INBOX / "fwd_invoice.pdf", "BW/1777", date(2026, 5, 28), "Orchid Hotels Pvt Ltd", items_for("bluewave"))
    add("fwd_invoice.pdf", "review", "Needs review", "fwd_invoice.pdf", "billed to a company that is not a client")

    # a delivery note from a known vendor: not an invoice
    pdf_apex(INBOX / "doc_0611.pdf", "DN-5512", date(2026, 6, 11), "Northgate Retail Pvt Ltd", items_for("apex"),
             delivery_note=True)
    add("doc_0611.pdf", "review", "Needs review", "doc_0611.pdf", "delivery note, not an invoice")

    # bank statements
    last = hilltop_csv(INBOX / "statement.csv", "Northgate Retail Pvt Ltd", "4521", date(2026, 5, 1))
    add("statement.csv", "routed", f"Northgate/{last:%Y/%m}/Bank", f"Northgate_HilltopBank_xx4521_{last:%Y-%m}.csv",
        "Hilltop Bank statement")
    last = hilltop_csv(INBOX / "statement (1).csv", "Sahyadri Textiles Ltd", "0937", date(2026, 6, 1))
    add("statement (1).csv", "routed", f"SahyadriTextiles/{last:%Y/%m}/Bank",
        f"SahyadriTextiles_HilltopBank_xx0937_{last:%Y-%m}.csv", "Hilltop Bank statement")
    shutil.copyfile(INBOX / "statement.csv", INBOX / "statement_copy.csv")
    add("statement_copy.csv", "routed", f"Northgate/2026/05/Bank", "Northgate_HilltopBank_xx4521_2026-05.csv",
        "exact copy of statement.csv")
    for acct, client in (("7310", "KaveriFoods"), ("8842", "SahyadriTextiles")):
        name = f"Acct_Statement_XX{acct}_01062026.csv"
        coastal_csv(INBOX / name, date(2026, 5, 1))
        add(name, "routed", f"{client}/2026/05/Bank", f"{client}_CoastalBank_xx{acct}_2026-05.csv",
            "Coastal Bank statement")

    # purchase orders, payroll, an unrelated sheet
    for name, po_no, po_date, buyer in (("Book1.xlsx", "PO-NR-0412", date(2026, 5, 14), "Northgate Retail Pvt Ltd"),
                                        ("Book1 (3).xlsx", "PO-KF-2291", date(2026, 5, 21), "Kaveri Foods Pvt Ltd"),
                                        ("PO new.xlsx", "PO-ST-0788", date(2026, 6, 4), "Sahyadri Textiles Ltd")):
        po_xlsx(INBOX / name, po_no, po_date, buyer, VENDORS[rng.choice(list(VENDORS))][0])
        add(name, "routed", f"{CLIENTS[buyer]}/{po_date:%Y/%m}/Purchase Orders", f"PO_{po_no}_{po_date:%Y-%m-%d}.xlsx",
            "purchase order")
    payroll_xlsx(INBOX / "salary final FINAL.xlsx", "Kaveri Foods Pvt Ltd", date(2026, 5, 1))
    add("salary final FINAL.xlsx", "routed", "KaveriFoods/2026/05/Payroll", "Payroll_KaveriFoods_2026-05.xlsx",
        "payroll register")
    petty_cash_xlsx(INBOX / "Book2.xlsx")
    add("Book2.xlsx", "review", "Needs review", "Book2.xlsx", "petty cash sheet: no rule for it")

    # broken and unknown files
    (INBOX / "scan0057.pdf").write_bytes(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R"
                                         + bytes(rng.randrange(256) for _ in range(700)))
    add("scan0057.pdf", "quarantine", "Quarantine", "scan0057.pdf", "corrupt PDF (cut off during upload)")
    (INBOX / "upload.pdf").write_bytes(b"")
    add("upload.pdf", "quarantine", "Quarantine", "upload.pdf", "zero-byte file")
    (INBOX / "IMG_20260603_101512.heic").write_bytes(b"\x00\x00\x00\x18ftypheic\x00\x00\x00\x00"
                                                     + bytes(rng.randrange(256) for _ in range(2400)))
    add("IMG_20260603_101512.heic", "review", "Needs review", "IMG_20260603_101512.heic", "phone photo: unknown type")

    # Expected outcome, in the order the router works (file name, case-insensitive): the first copy of
    # any content is filed, a later identical copy goes to Duplicates, and a later file that wants a
    # name already taken gets " (2)".
    seen, taken, rows = {}, set(), []
    for f in sorted(files, key=lambda f: f["name"].casefold()):
        path = INBOX / f["name"]
        action, folder, filed, why = f["action"], f["folder"], f["filed_name"], f["why"]
        if path.stat().st_size and sha(path) in seen:
            action, folder, filed = "duplicate", "Duplicates", f["name"]
            why = f"same bytes as {seen[sha(path)]}, which is filed first"
        elif path.stat().st_size:
            seen[sha(path)] = f["name"]
        stem, ext = os.path.splitext(filed)
        n, candidate = 1, f"{folder}/{filed}"
        while candidate.casefold() in taken:
            n += 1
            candidate = f"{folder}/{stem} ({n}){ext}"
        taken.add(candidate.casefold())
        rows.append({"file": f["name"], "expected_action": action, "expected_path": candidate, "why": why})

    # arrival times spread over the first days of June (used by the {received} field)
    arrival = datetime(2026, 6, 1, 8, 30)
    for f in files:
        arrival += timedelta(minutes=rng.randint(5, 240))
        os.utime(INBOX / f["name"], (arrival.timestamp(), arrival.timestamp()))

    with open(EXPECTED, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=["file", "expected_action", "expected_path", "why"])
        writer.writeheader()
        writer.writerows(rows)
    total = sum(p.stat().st_size for p in INBOX.iterdir())
    print(f"Wrote {len(files)} files ({total / 1024:.0f} KB) to {INBOX.relative_to(HERE).as_posix()}/")
    print(f"Expected routing: {EXPECTED.relative_to(HERE).as_posix()} "
          f"({', '.join(f'{v} {k}' for k, v in sorted(Counter(r['expected_action'] for r in rows).items()))})")


if __name__ == "__main__":
    main()
