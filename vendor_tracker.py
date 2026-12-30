"""Tracks warehouse purchase orders from vendor emails and checks invoices before payment.

    python vendor_tracker.py                      # sample data, as of 2026-12-15
    python vendor_tracker.py --as-of 2026-12-31

Steps:
  1. Read vendor emails (.eml files) and sort them: confirmation, shipped, delay, invoice.
  2. Work out the status of every purchase order (PO).
  3. Three-way match: compare each invoice with the PO (what we agreed to pay) and the
     receiving log (what arrived in good condition). Pay only if all three agree.
  4. Write everything to an Excel workbook.
"""

import argparse
import csv
import datetime as dt
import re
from collections import defaultdict
from email import message_from_bytes, policy
from email.utils import parseaddr
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

HERE = Path(__file__).parent
SAMPLE_AS_OF = "2026-12-15"  # fixed, so the sample results never change
BANK_CHANGE = re.compile(r"(new|updated?|change[ds]?).{0,30}bank|bank.{0,30}(change|update)", re.I)


# ---------- reading ----------

def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def cents(text):
    """Money as whole cents, so totals are exact."""
    return round(float(str(text).replace("$", "").replace(",", "")) * 100)


def load_orders(folder):
    """{po: {vendor, order_date, expected_date, lines: {sku: {...}}}}"""
    orders = {}
    for r in read_csv(folder / "purchase_orders.csv"):
        po = orders.setdefault(r["po"], {
            "vendor": r["vendor"], "order_date": dt.date.fromisoformat(r["order_date"]),
            "expected_date": dt.date.fromisoformat(r["expected_date"]), "lines": {}})
        po["lines"][r["sku"]] = {"description": r["description"], "ordered": int(r["qty"]),
                                 "price": cents(r["unit_price"]), "received": 0, "damaged": 0,
                                 "last_received": None}
    return orders


def add_receipts(orders, folder, as_of):
    for r in read_csv(folder / "receipts.csv"):
        day = dt.date.fromisoformat(r["received_date"])
        if day > as_of:
            continue
        line = orders[r["po"]]["lines"][r["sku"]]
        line["received"] += int(r["qty_received"])
        line["damaged"] += int(r["qty_damaged"])
        line["last_received"] = max(day, line["last_received"] or day)


def classify(subject, body):
    text = f"{subject}\n{body}"
    if BANK_CHANGE.search(text):
        return "Bank change"
    s = subject.lower()
    if "invoice" in s:
        return "Invoice"
    if "delay" in s or "backorder" in s:
        return "Delay"
    if "shipped" in s:
        return "Shipped"
    if "confirmation" in s:
        return "Confirmed"
    return "Unknown"


def parse_invoice(body):
    """Invoice details from the email text, or None if anything needed is missing."""
    number = re.search(r"^Invoice Number: *(\S+)", body, re.M)
    po = re.search(r"^PO Number: *(\S+)", body, re.M)
    date = re.search(r"^Invoice Date: *(\d{4}-\d\d-\d\d)", body, re.M)
    total = re.search(r"^Total: *\$?([\d,]+\.\d\d)", body, re.M)
    lines = re.findall(r"^Item: *(\S+) *\| *(\d+) *\| *\$?([\d,]+\.\d\d)", body, re.M)
    if not (number and po and date and total and lines):
        return None
    return {"number": number[1], "po": po[1], "date": dt.date.fromisoformat(date[1]),
            "total": cents(total[1]),
            "lines": [{"sku": s, "qty": int(q), "price": cents(p)} for s, q, p in lines]}


def read_emails(folder, vendors, orders, as_of):
    """One record per email, oldest first. Anything uncertain gets a 'review' reason."""
    by_domain = {v["email_domain"]: v["vendor"] for v in vendors}
    log = []
    for path in sorted(folder.glob("*.eml")):
        msg = message_from_bytes(path.read_bytes(), policy=policy.default)
        body = msg.get_body(preferencelist=("plain",))
        body = body.get_content() if body else ""
        date = msg["Date"].datetime.date()
        if date > as_of:
            continue
        sender = parseaddr(msg["From"])[1].lower()
        vendor = by_domain.get(sender.rpartition("@")[2])
        kind = classify(msg["Subject"], body)
        found = re.search(r"PO-\d+", f"{msg['Subject']} {body}")
        po = found[0] if found else None
        invoice = parse_invoice(body) if kind == "Invoice" else None

        review = ""
        if kind == "Bank change":
            review = "Asks to change bank details: call the vendor on a known number"
            if not vendor:
                review += ". Sender is not on the vendor list"
        elif not vendor:
            review = "Sender is not on the vendor list"
        elif kind == "Unknown":
            review = "Could not tell what this email is"
        elif kind == "Invoice" and not invoice:
            review = "Invoice details not in the email text: enter by hand"
        elif po not in orders:
            review = "PO number missing or not ours"
        elif orders[po]["vendor"] != vendor:
            review = f"{po} belongs to a different vendor"

        new_date = re.search(r"New delivery date: *(\d{4}-\d\d-\d\d)", body)
        log.append({"file": path.name, "date": date, "sender": sender, "vendor": vendor,
                    "subject": msg["Subject"], "type": kind, "po": po, "review": review,
                    "invoice": invoice, "new_date": dt.date.fromisoformat(new_date[1]) if new_date else None})
    return sorted(log, key=lambda e: (e["date"], e["file"]))


# ---------- purchase order status ----------

def order_status(po, order, emails, as_of):
    lines = order["lines"].values()
    ordered, received = sum(l["ordered"] for l in lines), sum(l["received"] for l in lines)
    updates = [e for e in emails if e["po"] == po and not e["review"] and e["type"] != "Invoice"]
    complete = all(l["received"] >= l["ordered"] for l in lines)
    if complete:
        status = "Received"
    elif received:
        status = "Partly received"
    else:
        status = {"Confirmed": "Confirmed", "Shipped": "Shipped", "Delay": "Delayed"}[updates[-1]["type"]] \
            if updates else "No vendor reply"

    done = max(l["last_received"] for l in lines) if complete else as_of
    days_late = max(0, (done - order["expected_date"]).days)
    new_dates = [e["new_date"] for e in updates if e["new_date"]]
    return {"po": po, "vendor": order["vendor"], "status": status, "ordered": ordered,
            "received": received, "damaged": sum(l["damaged"] for l in lines),
            "expected": order["expected_date"], "new_date": new_dates[-1] if new_dates else None,
            "days_late": days_late, "value": sum(l["ordered"] * l["price"] for l in lines)}


# ---------- three-way match ----------

def match_invoices(emails, orders, vendors, as_of):
    terms = {v["vendor"]: int(v["terms_days"]) for v in vendors}
    seen = set()
    already_billed = defaultdict(int)  # (po, sku) -> units billed on earlier invoices
    results = []
    for e in emails:
        inv = e["invoice"]
        if not inv or e["review"]:
            continue
        problems, payable = [], 0
        key = (e["vendor"], inv["number"])
        if key in seen:
            problems.append("Duplicate: this invoice number was already sent")
        else:
            seen.add(key)
            for line in inv["lines"]:
                sku, qty, price = line["sku"], line["qty"], line["price"]
                ordered = orders[inv["po"]]["lines"].get(sku)
                if not ordered:
                    problems.append(f"{sku}: not on the PO")
                    continue
                good = min(ordered["received"] - ordered["damaged"], ordered["ordered"])
                available = max(0, good - already_billed[inv["po"], sku])
                already_billed[inv["po"], sku] += qty
                if qty > available:
                    problems.append(f"{sku}: billed {qty}, but only {available} received in good condition")
                if price > ordered["price"]:
                    problems.append(f"{sku}: billed ${price / 100:.2f}, PO price ${ordered['price'] / 100:.2f}")
                payable += min(qty, available) * min(price, ordered["price"])
            if sum(l["qty"] * l["price"] for l in inv["lines"]) != inv["total"]:
                problems.append("Invoice lines do not add up to its total")
        due = inv["date"] + dt.timedelta(days=terms[e["vendor"]])
        results.append({"invoice": inv["number"], "vendor": e["vendor"], "po": inv["po"],
                        "date": inv["date"], "due": due, "days_to_due": (due - as_of).days,
                        "billed": inv["total"], "supported": payable,
                        "difference": inv["total"] - payable,
                        "decision": "Hold" if problems else "OK to pay", "reason": "; ".join(problems)})
    return results


def scorecard(vendors, orders, as_of):
    rows = []
    for v in vendors:
        due = [o for o in orders.values() if o["vendor"] == v["vendor"] and o["expected_date"] <= as_of]
        lines = [(o, l) for o in due for l in o["lines"].values()]
        on_time = [o for o in due if all(l["received"] >= l["ordered"] and l["last_received"] <= o["expected_date"]
                                         for l in o["lines"].values())]
        ordered, received = sum(l["ordered"] for _, l in lines), sum(l["received"] for _, l in lines)
        rows.append({"vendor": v["vendor"], "due": len(due), "on_time": len(on_time),
                     "fill": received / ordered if ordered else None,
                     "damage": sum(l["damaged"] for _, l in lines) / received if received else None})
    return rows


# ---------- Excel ----------

HEADER = PatternFill("solid", fgColor="1F4E3D")
RED, GREEN = PatternFill("solid", fgColor="FCE4D6"), PatternFill("solid", fgColor="E2F0D9")
MONEY, DATE = '"$"#,##0.00', "mmm d, yyyy"


def add_sheet(wb, title, columns, rows, color=None):
    """columns: (header, key, width, number format). color(row) returns a fill or None."""
    ws = wb.create_sheet(title)
    ws.append([c[0] for c in columns])
    for cell, (_, _, width, _) in zip(ws[1], columns):
        cell.font, cell.fill = Font(name="Calibri", bold=True, color="FFFFFF"), HEADER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[cell.column_letter].width = width
    for row in rows:
        ws.append([row[key] / 100 if fmt == MONEY else row[key] for _, key, _, fmt in columns])
        fill = color(row) if color else None
        for cell, (_, _, _, fmt) in zip(ws[ws.max_row], columns):
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if fmt:
                cell.number_format = fmt
            if fill:
                cell.fill = fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws


def summarize(pos, invoices, emails):
    ok = [i for i in invoices if i["decision"] == "OK to pay"]
    held = [i for i in invoices if i["decision"] == "Hold"]
    return [("Purchase orders", len(pos), None),
            ("Not fully received", sum(p["status"] != "Received" for p in pos), None),
            ("Not fully received and past the expected date",
             sum(p["status"] != "Received" and p["days_late"] > 0 for p in pos), None),
            ("Invoices checked", len(invoices), None),
            ("OK to pay", len(ok), None),
            ("Amount OK to pay", sum(i["billed"] for i in ok) / 100, MONEY),
            ("On hold", len(held), None),
            ("Amount on hold", sum(i["billed"] for i in held) / 100, MONEY),
            ("On hold and not supported by PO and receipts", sum(i["difference"] for i in held) / 100, MONEY),
            ("Emails that need a person", sum(bool(e["review"]) for e in emails), None)]


def write_workbook(path, as_of, summary, pos, invoices, emails, scores):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["A1"], ws["A1"].font = "Warehouse vendor tracker", Font(name="Calibri", bold=True, size=14)
    ws["A2"] = f"As of {as_of:%b} {as_of.day}, {as_of.year}"
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 50, 14
    for row, (label, value, fmt) in enumerate(summary, 4):
        ws.cell(row, 1, label)
        cell = ws.cell(row, 2, value)
        cell.font = Font(name="Calibri", bold=True)
        if fmt:
            cell.number_format = fmt

    add_sheet(wb, "Purchase Orders", [
        ("PO", "po", 10, None), ("Vendor", "vendor", 23, None), ("Status", "status", 16, None),
        ("Units ordered", "ordered", 10, None), ("Units received", "received", 10, None),
        ("Units damaged", "damaged", 10, None), ("Expected", "expected", 13, DATE),
        ("Vendor's new date", "new_date", 13, DATE), ("Days late", "days_late", 8, None),
        ("PO value", "value", 12, MONEY)], pos, lambda p: RED if p["days_late"] else None)
    add_sheet(wb, "Invoice Match", [
        ("Invoice", "invoice", 11, None), ("Vendor", "vendor", 23, None), ("PO", "po", 10, None),
        ("Invoice date", "date", 13, DATE), ("Due", "due", 13, DATE), ("Days to due", "days_to_due", 8, None),
        ("Billed", "billed", 12, MONEY), ("Supported by PO and receipt", "supported", 14, MONEY),
        ("Difference", "difference", 12, MONEY), ("Decision", "decision", 11, None),
        ("Reason", "reason", 60, None)], invoices, lambda i: RED if i["decision"] == "Hold" else GREEN)
    add_sheet(wb, "Vendor Scorecard", [
        ("Vendor", "vendor", 23, None), ("POs due", "due", 9, None), ("Complete and on time", "on_time", 12, None),
        ("Units received / ordered", "fill", 14, "0.0%"), ("Units damaged / received", "damage", 14, "0.0%")], scores)
    add_sheet(wb, "Email Log", [
        ("Date", "date", 13, DATE), ("From", "sender", 32, None), ("Subject", "subject", 36, None),
        ("Type", "type", 13, None), ("PO", "po", 10, None), ("Needs a person", "review", 60, None)],
        emails, lambda e: RED if e["review"] else None)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def run(data, email_folder, as_of):
    vendors, orders = read_csv(data / "vendors.csv"), load_orders(data)
    add_receipts(orders, data, as_of)
    emails = read_emails(email_folder, vendors, orders, as_of)
    pos = [order_status(po, o, emails, as_of) for po, o in orders.items() if o["order_date"] <= as_of]
    return pos, match_invoices(emails, orders, vendors, as_of), emails, scorecard(vendors, orders, as_of)


def main():
    ap = argparse.ArgumentParser(description="Track vendor orders and check invoices.")
    ap.add_argument("--data", type=Path, default=HERE / "data")
    ap.add_argument("--emails", type=Path, default=HERE / "sample_emails")
    ap.add_argument("--as-of", type=dt.date.fromisoformat, default=dt.date.fromisoformat(SAMPLE_AS_OF))
    ap.add_argument("--out", type=Path, default=HERE / "output" / "Vendor_Tracker.xlsx")
    a = ap.parse_args()

    pos, invoices, emails, scores = run(a.data, a.emails, a.as_of)
    summary = summarize(pos, invoices, emails)
    write_workbook(a.out, a.as_of, summary, pos, invoices, emails, scores)
    for label, value, fmt in summary:
        print(f"{label:<50}{f'${value:,.2f}' if fmt else value:>12}")
    print("\nInvoices on hold:")
    for i in invoices:
        if i["decision"] == "Hold":
            print(f"  {i['invoice']:<9}{i['vendor']:<23}{i['reason']}")
    print(f"\nSaved {a.out}")


if __name__ == "__main__":
    main()
