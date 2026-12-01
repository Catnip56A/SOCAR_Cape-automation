"""CDC (Caspian Drilling Company) service purchase orders: one PO = one CTR, PO/yy-nnnn, PO CREATION as the date,
TOTAL ORDER VALUE as the PO value, no PO line / account / Type of PO / pricebook."""
from __future__ import annotations

from datetime import date

import harness as H
import test_po as TP
from ctr_tools import po as P
from ctr_tools import tracker_fast as TF

CDC = """SERVICE PURCHASE ORDER:
(To be shown on all correspondence)
Page 1 of 8PO/25-3450
CASPIAN DRILLING COMPANY
PO Status Approved
Rev. {rev}
PURCHASER Name: Caspian Drilling Company Ltd
PO CREATION  
CURRENCY:
ISTIGLAL
-
-
{created}
AZN
PO APPROVAL  {approved}
ITEM QTY UOM TYPE OF SERVICE UNIT AMOUNT
QUOTE#CTR-25-437
3 x SCAFFOLDERS AND SCAFFOLDING MATERIALS / REV 1 - PREVIOUS COST: 13,700.24 AZN (JOB COMPLETED)
1 1 EA R&M 1 964.16 1 964.16
ITEM CODE: R&M
2 1 EA R&M 5 397.12 5 397.12
3 1 EA RENTAL 329.20 329.20
TOTAL ORDER VALUE {total}( AZN )
"""


def _cdc(rev="1", created="11/03/2025", approved="11/20/2026", total="7 690.48"):
    return CDC.format(rev=rev, created=created, approved=approved, total=total)


def test_a_cdc_po_is_one_item_with_the_printed_number_the_creation_date_and_the_total():
    po = P.parse_po_text(_cdc())
    assert po.kind == "cdc" and po.po_number == "PO/25-3450" and po.currency == "AZN" and po.revision == "1"
    assert po.total == 7690.48 and P.short_company(po.company) == "CDC"        # the space is a thousands separator
    assert len(po.items) == 1 and po.items[0].amount == 7690.48 and not po.notes
    assert po.items[0].delivery == date(2025, 11, 3)                          # PO CREATION, month / day / year
    assert po.items[0].ctr_ref == "CTR-25-437" and po.items[0].description == ""
    assert P.parse_po_text(_cdc(created="05/29/2025")).items[0].delivery == date(2025, 5, 29)
    assert P.parse_po_text(_cdc(total="12 345 690.48").replace("5 397.12", "12 338 000.00", 2)).total == 12345690.48


def test_cdc_lines_that_do_not_add_up_are_noted_and_a_non_cdc_text_is_refused():
    assert any("add up" in n for n in P.parse_po_text(_cdc(total="9 000.00")).notes)
    try:
        P.parse_po_text(_cdc().replace("PO/25-3450", "PO number missing"))
    except P.POError as exc:
        assert "PO/yy" in str(exc)
    else:
        raise AssertionError("a CDC text without its PO number must be refused")


def test_the_two_sample_cdc_pos_are_read():
    files = sorted(TP.SAMPLE_DIR.glob("CDC PO25-*rev1.pdf"))
    if not files:
        raise H.Skip("the CDC sample POs are not here")
    got = {f.name[6:13]: P.read_po(f) for f in files}
    a, b = got["25-3450"], got["25-1694"]
    assert (a.po_number, a.total, a.currency, a.items[0].delivery, a.items[0].ctr_ref) == (
        "PO/25-3450", 7690.48, "AZN", date(2025, 11, 3), "CTR-25-437")
    assert (b.po_number, b.total, b.items[0].delivery, b.items[0].ctr_ref) == (
        "PO/25-1694", 4936.54, date(2025, 5, 29), "CTR-25-251")
    assert not a.notes and not b.notes and a.revision == b.revision == "1"


def test_a_bp_change_number_is_read_as_the_revision():
    f = TP.SAMPLE_DIR / "5_.PO_4301418279 (CLOSED).PDF"
    if not f.exists():
        raise H.Skip("the BP sample is not here")
    assert P.read_po(f).revision == "3"


def test_the_ctr_in_a_cdc_po_is_the_first_suggestion_and_a_cdc_row_writes_only_what_it_has():
    work = TP._copy("po_cdc_ui.xlsm")
    rows = TF.read_tracker_rows(work)
    rec = next((r for r in reversed(rows) if r["ctr"].startswith("CTR-") and P.ctr_base(r["ctr"]) and not (
        r["po"] or r["account"] or r["po_type"] or r["line"] or r["client"]) and r["po_value"] is None
        and r["delivery"] is None), None)
    if rec is None:
        raise H.Skip("no free CTR- row in the test tracker")
    w = TP._section(work)
    po = P.parse_po_text(_cdc().replace("CTR-25-437", P.ctr_base(rec["ctr"])), "cdc.pdf")
    TP._load(w, po)
    r = w._rows[0]
    assert r.suggested and r.suggested[0]["row"] in {x["row"] for x in rows if P.ctr_base(x["ctr"]) == P.ctr_base(rec["ctr"])}
    assert r.type_combo.isEnabled() and not r.file_btn.isEnabled()          # Type of PO stays open, the pricebook button is off
    assert any("Revision 1 of the PO" in x for x in w.problems(r)[1])                         # shown as information
    w.resize(1500, 500)
    w.show()
    H.pump()
    assert w._tbl.rowHeight(0) > 46, w._tbl.rowHeight(0)                       # the row grows so the whole note shows
    TP._pick(w, r, rec["row"])
    f = w._fields_of(r)
    assert f == {"po_number": "PO/25-3450", "company": "CDC", "delivery": date(2025, 11, 3), "value": 7690.48}, f
    seen, old = TP._patch_boxes()
    try:
        w._write()
        assert H.wait(lambda: not w._rows, 60), seen
        H.wait(lambda: any(k == "info" for k, _t in seen), 20)
    finally:
        TP._unpatch(old)
    row = {x["row"]: x for x in TF.read_tracker_rows(work)}[rec["row"]]
    assert (row["po"], row["line"], row["client"], row["po_value"]) == ("PO/25-3450", "", "CDC", 7690.48)
    assert row["delivery"] == date(2025, 11, 3) and not row["account"] and not row["po_type"]
    w.deleteLater()
