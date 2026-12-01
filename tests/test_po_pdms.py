"""PD&MS purchase orders (one PO = one CTR) and the "TO" date of a BP purchase order (PO Valid to)."""
from __future__ import annotations

from datetime import date

import harness as H
import test_po as TP
from ctr_tools import po as P
from ctr_tools import tracker_fast as TF

PDMS = """K11 Slot 30 Production Well with Gas Lift
Purchase Order
Order No {no}
PD&MS Energy (Azerbaijan) LLC PRP-26-062Your Reference
GBYour VAT NumberKhojaly avenue 37
{cur}All Amounts inDemirchi Tower, Floor 17
{required}Order Required ByAZ1025
Client / Platform BP Caspian Flowline / ACE
Item Description Quantity Price Net
1 1 lot {amount} {amount}
Scaffolders as per approved quote
This Line For Delivery by {required} lot
Item Description Quantity Price Net
2 1 lot 0.00 0.00
Open zero value line item
TOTAL NET {total}
TOTAL VAT 0.00
{total}TOTAL GROSS
"""


def _pdms(no="0000004843", cur="Manats", required="12/11/2026", amount="68434.80", total=None):
    return PDMS.format(no=no, cur=cur, required=required, amount=amount, total=total or amount)


def test_a_pdms_po_is_one_item_with_the_total_the_prefixed_number_and_the_required_by_date():
    po = P.parse_po_text(_pdms())
    assert po.kind == "pdms" and po.po_number == "PO-0000004843"            # the zeros are kept
    assert po.currency == "AZN" and po.total == 68434.80 and P.short_company(po.company) == "PD&MS"
    assert len(po.items) == 1 and po.items[0].number == 1 and po.items[0].amount == 68434.80
    assert po.items[0].delivery == date(2026, 11, 12)                        # day / month / year
    assert po.items[0].description == "" and po.items[0].account == "" and po.items[0].pricebook == "" and not po.notes
    assert P.parse_po_text(_pdms(cur="Dollars")).currency == "USD"
    assert P.parse_po_text(_pdms(no="4931", required="04/03/2027")).items[0].delivery == date(2027, 3, 4)
    assert P.parse_po_text(_pdms(amount="1234567.50", total="1,234,567.50")).total == 1234567.50


def test_a_pdms_po_whose_lines_do_not_add_up_is_noted():
    text = _pdms(amount="100.00", total="150.00")
    assert any("add up" in n for n in P.parse_po_text(text).notes)


def test_the_two_sample_pdms_pos_are_read():
    files = sorted(TP.SAMPLE_DIR.glob("*PDMS*.pdf"))
    if not files:
        raise H.Skip("the PDMS sample POs are not here")
    got = {f.name[:9]: P.read_po(f) for f in files}
    a, b = got["PO 004843"], got["PO 004931"]
    assert (a.po_number, a.total, a.currency, a.items[0].delivery) == ("PO-0000004843", 68434.80, "AZN", date(2026, 11, 12))
    assert (b.po_number, b.total, b.currency, b.items[0].delivery) == ("PO-0000004931", 23161.19, "AZN", date(2027, 3, 4))
    assert a.kind == b.kind == "pdms"


def test_a_pdms_row_is_greyed_out_and_writes_only_what_it_has():
    work = TP._copy("po_pdms_ui.xlsm")
    rec = TP._free_row(TF.read_tracker_rows(work))
    w = TP._section(work)
    TP._load(w, P.parse_po_text(_pdms(), "pdms.pdf"))
    r = w._rows[0]
    assert not r.type_combo.isEnabled() and not r.file_btn.isEnabled()
    from ctr_tools import po_view as PV
    assert w._tbl.item(0, PV._C_DESC).background().color().name() == "#e0e0e0"          # greyed: not used for this kind
    assert w._tbl.item(0, PV._C_ACCOUNT).background().color().name() == "#e0e0e0"
    TP._pick(w, r, rec["row"])
    r.type_combo.setEditText("LIMIT")                                          # even if something is in the box ...
    f = w._fields_of(r)
    assert f == {"po_number": "PO-0000004843", "company": "PD&MS", "delivery": date(2026, 11, 12),
                 "value": 68434.80}, f                                        # ... no PO line, account or Type of PO
    assert not any("ricebook" in x for x in w.reminders(r)) and not any("ricebook" in x for x in w.problems(r)[0])
    seen, old = TP._patch_boxes()
    try:
        w._write()
        assert H.wait(lambda: not w._rows, 60), seen
        H.wait(lambda: any(k == "info" for k, _t in seen), 20)
    finally:
        TP._unpatch(old)
    row = {x["row"]: x for x in TF.read_tracker_rows(work)}[rec["row"]]
    assert (row["po"], row["line"], row["client"], row["po_value"]) == ("PO-0000004843", "", "PD&MS", 68434.80)   # no PO line
    assert row["delivery"] == date(2026, 11, 12) and not row["account"] and not row["po_type"]
    w.deleteLater()
