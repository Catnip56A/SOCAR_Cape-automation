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


def test_a_bp_delivery_with_to_gives_valid_from_and_valid_to_even_across_a_page_break():
    f = TP.SAMPLE_DIR / "10_.PO_4301514202.PDF"
    if not f.exists():
        raise H.Skip("the 9-item sample PO is not here")
    po = P.read_po(f)
    assert len(po.items) == 9 and not po.notes                                # the items add up to the total now
    assert all(i.delivery_to == date(2026, 12, 31) for i in po.items)
    assert po.items[0].delivery == date(2025, 12, 23) and po.items[1].delivery == date(2025, 12, 22)
    four = po.items[3]                                                        # the page break falls inside this item
    assert four.amount == 268810.20 and four.account == "CC 10AZEO2170" and four.delivery_to == date(2026, 12, 31)
    one = P.read_po(TP.SAMPLE_DIR / "2_.PO_4301562184.PDF")
    assert one.items[0].delivery_to is None                                   # a single date has no "to"


def test_the_writer_writes_po_valid_to_and_reads_it_back():
    work = TP._copy("po_valid_to.xlsm")
    rec = TP._free_row(TF.read_tracker_rows(work))
    a = TP._assignment(rec, delivery_to=date(2027, 6, 30))
    TF.write_pos_fast(work, [a], make_backup=False)
    row = {r["row"]: r for r in TF.read_tracker_rows(work)}[rec["row"]]
    assert row["delivery"] == date(2027, 1, 5) and row["delivery_to"] == date(2027, 6, 30)


def test_a_pdms_row_is_greyed_out_and_writes_only_what_it_has():
    work = TP._copy("po_pdms_ui.xlsm")
    rec = TP._free_row(TF.read_tracker_rows(work))
    w = TP._section(work)
    TP._load(w, P.parse_po_text(_pdms(), "pdms.pdf"))
    r = w._rows[0]
    assert r.type_combo.isEnabled() and not r.file_btn.isEnabled()          # Type of PO stays open, the pricebook button is off
    from ctr_tools.po_view import QPalette
    for box in (r.file_btn,):                                      # greyed like the cells, not only disabled
        assert box.autoFillBackground() and box.palette().color(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Window).name() == "#e0e0e0"
    assert r.ctr_combo.lineEdit().placeholderText() == "type the CTR number"       # no description: nothing to pick by
    from ctr_tools import po_view as PV
    assert w._tbl.item(0, PV._C_DESC).background().color().name() == "#e0e0e0"
    assert w._tbl.item(0, PV._C_ACCOUNT).background().color().name() == "#e0e0e0"
    TP._pick(w, r, rec["row"])
    r.type_combo.setEditText("LIMIT")                                          # even if something is in the box ...
    f = w._fields_of(r)
    assert f == {"po_number": "PO-0000004843", "company": "PD&MS", "delivery": date(2026, 11, 12),
                 "value": 68434.80, "po_type": "LIMIT"}, f                    # ... no PO line or account; Type of PO is written
    r.type_combo.setEditText("")
    assert "po_type" not in w._fields_of(r)                                    # left empty: the cell is not touched
    r.type_combo.setEditText("LIMIT/FIX")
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
    assert row["delivery"] == date(2026, 11, 12) and not row["account"] and row["po_type"] == "LIMIT/FIX"
    w.deleteLater()


def test_the_chosen_type_must_match_the_structure_otherwise_the_file_is_declined():
    pdms, cdc = _pdms(), __import__("test_po_cdc")._cdc()
    bp = TP._text([(1, "Cleaning CTR-26-111", "4410000001", "300.00")])
    assert P.parse_po_text(pdms, "a.pdf", "pdms").kind == "pdms" and P.parse_po_text(cdc, "a.pdf", "cdc").kind == "cdc"
    assert P.parse_po_text(bp, "a.pdf", "bp").kind == "bp"
    for text, kind in ((bp, "pdms"), (bp, "cdc"), (cdc, "pdms"), (pdms, "cdc"), (pdms, "bp"), (cdc, "bp")):
        try:
            P.parse_po_text(text, "a.pdf", kind)
        except P.POError as exc:
            assert "check the chosen PO type" in str(exc), str(exc)
        else:
            raise AssertionError(f"a file of another kind must be declined for {kind}")
    try:
        P.parse_po_text(bp, "a.pdf", "nonsense")
    except P.POError:
        pass
    else:
        raise AssertionError("an unknown kind must be refused")
    # Standard: the BP layout with quantity / UoM / unit price rows; BP and Standard decline each other's files
    std = bp.replace("Delivery Date: 31-DEC-2026\n", "Delivery Date: 31-DEC-2026\n168.000 HR 53.20 8,937.60\n")
    assert P.parse_po_text(std, "a.pdf", "standard").kind == "standard"
    for text, kind, need in ((bp, "standard", "Standard purchase order"), (std, "bp", "looks like a Standard PO")):
        try:
            P.parse_po_text(text, "a.pdf", kind)
        except P.POError as exc:
            assert need in str(exc), str(exc)
        else:
            raise AssertionError(f"{kind} must decline the other one's file")
    samples = {"Standard 1_.PO_4301559215.PDF": "standard", "2_.PO_4301562184.PDF": "bp"}
    for name, kind in samples.items():
        if (TP.SAMPLE_DIR / name).exists():
            assert P.read_po(TP.SAMPLE_DIR / name, kind).kind == kind
            other = "bp" if kind == "standard" else "standard"
            try:
                P.read_po(TP.SAMPLE_DIR / name, other)
            except P.POError:
                pass
            else:
                raise AssertionError(f"{name} must be declined as {other}")


def test_the_window_needs_a_type_and_declines_a_file_of_another_type():
    from ctr_tools import po_view as PV
    work = TP._copy("po_kind_ui.xlsm")
    f = TP.SAMPLE_DIR / "PO 004843 - P014769-G-002 - SOCAR Cape (PDMS).pdf"
    if not f.exists():
        raise H.Skip("the PDMS sample is not here")
    w = TP._section(work)
    w._kind_combo.setCurrentIndex(0)
    seen, old = TP._patch_boxes()
    try:
        w.load_files([str(f)])
        assert not w._rows and any("Choose the type" in t for _k, t in seen), seen        # no type chosen: nothing read
        seen.clear()
        w.load_files([str(f)], kind="cdc")
        assert not w._rows and any("structure of a CDC" in t for _k, t in seen), seen     # wrong type: declined
        seen.clear()
        w._kind_combo.setCurrentIndex(w._kind_combo.findData("pdms"))
        w.load_files([str(f)])
    finally:
        TP._unpatch(old)
    assert len(w._rows) == 1 and w._rows[0].po.kind == "pdms"
    w.deleteLater()
