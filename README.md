# Warehouse Vendor Tracker

Reads vendor emails, tracks purchase orders, and checks each invoice before it gets paid. Results go into an Excel workbook.

It does the **three-way match** used in accounts payable: an invoice is OK to pay only if it agrees with the purchase order (what we agreed to pay) and the receiving log (what arrived in good condition).

**All vendors, emails, and numbers here are made up.**

## What it catches in the sample data

As of December 15, 2026, it checked 9 invoices: 4 are OK to pay ($9,033) and 5 are on hold ($8,567).

| Invoice | Problem | Billed | Not supported |
|---|---|---|---|
| NS-901 | Billed before any goods arrived | $1,600 | $1,600 |
| BP-7745 | Billed for 300 pallets, but 240 arrived | $3,450 | $690 |
| LP-3340 | Same invoice sent twice | $666 | $666 |
| NS-884 | Gloves billed at $2.35, but the PO price is $2.10 | $1,035 | $75 |
| LP-3301 | 50 boxes arrived damaged | $1,816 | $32 |

Paying all five as billed would have cost **$3,063** more than the POs and receipts support.

It also flags two emails for a person to handle:

- A request to change bank details from `badger-pallet.example`, which looks like a real vendor (`badgerpallet.example`) but isn't. This is a common payment scam.
- An invoice sent only as a PDF attachment, which the program can't read.

![Invoice Match sheet](docs/invoice_match.png)

## The workbook

| Sheet | What it answers |
|---|---|
| Summary | How much is OK to pay, and how much is on hold? |
| Purchase Orders | What has arrived, what is late, and by how many days? |
| Invoice Match | Can we pay this invoice? If not, why? |
| Vendor Scorecard | Which vendors deliver complete, on time, and undamaged? |
| Email Log | What did each vendor say, and which emails need a person? |

## How to run

```bash
pip install -r requirements.txt
python vendor_tracker.py
```

This writes `output/Vendor_Tracker.xlsx`. Each run replaces the file, so don't keep notes in it. To run the tests:

```bash
pip install pytest
pytest
```

## Files

- `data/`: vendors, purchase orders, and the receiving log, as CSV files
- `sample_emails/`: 23 vendor emails in the standard `.eml` format
- `vendor_tracker.py`: the program
- `test_vendor_tracker.py`: tests for the matching rules

## Limitations

- It reads saved `.eml` files. It does not connect to a live mailbox.
- It reads invoices only when the details are in the email text, in the format the samples use.
- It checks the sender's address but can't prove an email is genuine. Bank changes always need a phone call to a known number.
- It doesn't record payments, so "OK to pay" doesn't mean unpaid.
- It ignores freight and sales tax. An invoice that adds either one goes on hold.

By Pavan Kumar Devadi · [GitHub](https://github.com/Deva-web-code)
