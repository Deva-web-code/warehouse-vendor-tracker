"""Run with: pytest"""

import datetime as dt

import vendor_tracker as vt

AS_OF = dt.date(2026, 12, 15)
VENDORS = [{"vendor": "Acme", "email_domain": "acme.example", "terms_days": "30"}]


def order(received, damaged=0):
    return {"PO-1": {"vendor": "Acme", "order_date": dt.date(2026, 12, 1), "expected_date": dt.date(2026, 12, 10),
                     "lines": {"A": {"ordered": 10, "price": 500, "received": received, "damaged": damaged,
                                     "last_received": dt.date(2026, 12, 9)}}}}


def invoice(number="1", qty=10, price=500, total=None):
    return {"vendor": "Acme", "review": "", "invoice": {
        "number": number, "po": "PO-1", "date": dt.date(2026, 12, 9), "total": qty * price if total is None else total,
        "lines": [{"sku": "A", "qty": qty, "price": price}]}}


def match(orders, *invoices):
    return vt.match_invoices(invoices, orders, VENDORS, AS_OF)


def test_matching_invoice_is_ok_to_pay():
    [r] = match(order(10), invoice())
    assert (r["decision"], r["difference"], r["due"]) == ("OK to pay", 0, dt.date(2027, 1, 8))


def test_short_and_damaged_units_are_not_payable():
    [r] = match(order(9, damaged=2), invoice())
    assert (r["decision"], r["supported"]) == ("Hold", 7 * 500)


def test_price_above_po_is_held():
    [r] = match(order(10), invoice(price=550))
    assert (r["decision"], r["difference"]) == ("Hold", 500)


def test_duplicate_invoice_is_held_in_full():
    first, second = match(order(10), invoice(), invoice())
    assert (first["decision"], second["decision"], second["supported"]) == ("OK to pay", "Hold", 0)


def test_same_goods_billed_under_a_new_number_are_held():
    _, second = match(order(10), invoice("1"), invoice("2"))
    assert (second["decision"], second["supported"]) == ("Hold", 0)


def test_two_part_invoices_can_both_be_paid():
    results = match(order(10), invoice("1", qty=6), invoice("2", qty=4))
    assert [r["decision"] for r in results] == ["OK to pay", "OK to pay"]


def test_total_that_does_not_add_up_is_held():
    [r] = match(order(10), invoice(total=9999))
    assert r["decision"] == "Hold"


def test_sample_data_flags_the_right_emails():
    pos, invoices, emails, _ = vt.run(vt.HERE / "data", vt.HERE / "sample_emails", AS_OF)
    assert {e["type"] for e in emails if e["review"]} == {"Bank change", "Invoice"}
    assert {p["po"]: p["status"] for p in pos}["PO-1009"] == "No vendor reply"
    assert sum(i["decision"] == "OK to pay" for i in invoices) == 4
