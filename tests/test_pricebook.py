"""Standard purchase orders against the pricebook: the pricebook reader, the Standard item fields (also across a page
break), the check (unit price, UoM, currency, description with its similarity) and the window (Pricebook… button, red
notes, the hover text with both descriptions and the percentage). The pricebooks are only read."""
from __future__ import annotations

import openpyxl

import harness as H
import test_po as TP
from ctr_tools import po as P
from ctr_tools import pricebook as PB

CREATOR = H.ROOT / "TEST_Files" / "CTR creator"
AZN_BOOK, USD_BOOK = CREATOR / "AZN pricebook - TEST VALUES.xlsx", CREATOR / "USD pricebook - TEST VALUES.xlsx"


def _book(name, number="4410000001", currency="AZN", lines=()):
    """A pricebook in the BP layout: (supplier part no, extension, UOM, short description, price, price unit)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Item Details and Rates"
    ws.append(["Field Description ->", "Action", "Supplier Part No. / Reference", "BP Material / Service Master No.",
               "Part Number Extension", "Product Type", "UOM", "BP Short Description", "BP Long Description",
               "Supplier Description", "Unit Price", "Price Unit"])
    ws.append(["Field Guidance Notes->"])
    for sup, ext, uom, short, price, unit in lines:
        ws.append([None, "Unchanged", sup, None, ext, "SERVICE", uom, short, short, short, price, unit])
    hd = wb.create_sheet("Header Detail")
    for row in (("Purchase Agreement Number", number), ("Currency Code", currency), ("Catalog Name", "TEST BOOK")):
        hd.append(row)
    path = H.SANDBOX / name
    wb.save(path)
    return path


def _item(**kw):
    base = dict(number=1, description="LABOR,FIELD SVC:ROPE ACCESS SUPERVISOR", pricebook="4410000001",
                vendor_part_no="1.36", part_no_ext="OV-NAT-OFF-12", quantity=168.0, uom="HR", unit_price=53.20)
    base.update(kw)
    return P.POItem(**base)


def test_the_standard_item_fields_are_read_also_across_a_page_break_and_a_free_text_item_has_none():
    f = TP.SAMPLE_DIR / "Standard 3_.PO_4301548715.PDF"
    g = TP.SAMPLE_DIR / "Standard 2_.PO_4301559787.PDF"
    if not f.exists() or not g.exists():
        raise H.Skip("the Standard sample POs are not here")
    s3, s2 = P.read_po(f, "standard"), P.read_po(g, "standard")
    one, two, three = s3.items
    assert (one.vendor_part_no, one.part_no_ext, one.quantity, one.uom, one.unit_price) == ("1.28", "SB-NAT-OFF-12", 216.0, "HR", 55.51)
    assert (two.vendor_part_no, two.part_no_ext, two.unit_price) == ("1.18", "SB-NAT-OFF-12", 33.76)   # the page break fell inside
    assert (three.vendor_part_no, three.part_no_ext, three.uom) == ("", "", "")                         # "Habitat rental": free text
    item2 = s2.items[1]
    assert (item2.vendor_part_no, item2.part_no_ext, item2.uom, item2.unit_price) == ("51", "EQ-GEN-NOR", "DAY", 46.80)
    last = s2.items[8]
    assert (last.vendor_part_no, last.part_no_ext, last.quantity, last.uom, last.unit_price) == ("2.13", "THI-PAR-CON", 1.0, "EA", 33504.78)
    assert not s3.notes and not s2.notes                                       # the items add up to the totals


def test_the_two_test_pricebooks_are_read_one_azn_one_usd():
    if not AZN_BOOK.exists() or not USD_BOOK.exists():
        raise H.Skip("the TEST VALUES pricebooks are not here")
    a, u = PB.read_pricebook(AZN_BOOK), PB.read_pricebook(USD_BOOK)
    assert (a.number, a.currency) == ("4410030127", "AZN") and (u.number, u.currency) == ("4410030190", "USD")
    assert len(a.lines) > 800 and len(u.lines) > 200
    assert len(a.find("1.36", "OV-NAT-OFF-12")) == 1 and a.find("1.36", "OV-NAT-OFF-12")[0].price == 53.20
    assert u.find("4", "EQ-GEN-NOR")[0].uom == "DAY"


def test_the_sample_standard_pos_against_the_test_pricebooks():
    if not AZN_BOOK.exists() or not USD_BOOK.exists():
        raise H.Skip("the TEST VALUES pricebooks are not here")
    books = {b.number: b for b in (PB.read_pricebook(AZN_BOOK), PB.read_pricebook(USD_BOOK))}
    s1 = P.read_po(TP.SAMPLE_DIR / "Standard 1_.PO_4301559215.PDF", "standard")
    s3 = P.read_po(TP.SAMPLE_DIR / "Standard 3_.PO_4301548715.PDF", "standard")
    s2 = P.read_po(TP.SAMPLE_DIR / "Standard 2_.PO_4301559787.PDF", "standard")
    c = [PB.check_item(i, s1.currency, books) for i in s1.items]
    assert c[0].status == "ok" and c[0].desc_score == 100                      # price, UoM (HR = HUR) and description the same
    assert c[1].status == "issues" and any("Unit price" in x for x in c[1].issues) and any("UoM" in x for x in c[1].issues)
    c3 = [PB.check_item(i, s3.currency, books) for i in s3.items]
    assert c3[0].status == "ok" and c3[1].status == "ok" and 90 <= c3[1].desc_score < 100     # a little off, still the same
    assert c3[2].status == "no_part"                                                           # not a catalogue item
    c2 = [PB.check_item(i, s2.currency, books) for i in s2.items]
    assert [x.status for x in c2] == ["ok", "ok", "ok", "ok", "issues", "ok", "issues", "ok", "ok"]
    assert any("5.00" in x and "5.18" in x for x in c2[4].issues)                              # item 5: price
    assert c2[6].desc_score < 90 and any("alike" in x for x in c2[6].issues)                   # item 7: description


def test_the_check_says_what_differs_and_what_it_could_not_check():
    book = PB.read_pricebook(_book("pb_a.xlsx", lines=[("1.36", "OV-NAT-OFF-12", "HUR", "LABOR,FIELD SVC:ROPE ACCESS SUPERVISOR", 5320, 100)]))
    books = {book.number: book}
    ok = PB.check_item(_item(), "AZN", books)
    assert ok.status == "ok" and ok.desc_score == 100                           # the price is for 100 units: 53.20 each
    assert any("53.20" in d and "same" in d for d in ok.details)
    for po_uom in ("HR", "hrs", "Hour", "H"):                                    # the same unit written differently
        assert PB.check_item(_item(uom=po_uom), "AZN", books).status == "ok", po_uom
    day = PB.read_pricebook(_book("pb_day.xlsx", lines=[("1", "EQ-GEN-NOR", "DAY", "BLAST POT", 2.88, 1), ("2", "EQ-GEN-NOR", "MON", "X", 1, 1)]))
    for po_uom, sup in (("DAYS", "1"), ("D", "1"), ("MONTH", "2")):
        assert PB.check_item(_item(vendor_part_no=sup, part_no_ext="EQ-GEN-NOR", description="BLAST POT" if sup == "1" else "X",
                                   uom=po_uom, unit_price=2.88 if sup == "1" else 1), "AZN", {day.number: day}).status == "ok", po_uom
    bad = PB.check_item(_item(unit_price=60.0, uom="DAY"), "USD", books)
    assert bad.status == "issues" and len(bad.issues) == 3                      # currency, UoM and price
    assert PB.check_item(_item(vendor_part_no="9.99"), "AZN", books).status == "not_found"
    assert PB.check_item(_item(vendor_part_no="", part_no_ext=""), "AZN", books).status == "no_part"
    other = PB.check_item(_item(pricebook="4410099999"), "AZN", books)
    assert other.status == "no_pricebook" and "not loaded" in other.issues[0]
    try:
        PB.read_pricebook(H.SANDBOX / "mr_a.xlsx" if (H.SANDBOX / "mr_a.xlsx").exists() else _book("pb_empty.xlsx"))
    except PB.PricebookError as exc:
        assert "no item lines" in str(exc) or "not a BP pricebook" in str(exc)
    else:
        raise AssertionError("an empty pricebook must be refused")


def test_the_window_checks_standard_pos_and_the_hover_shows_both_descriptions_and_the_percentage():
    if not AZN_BOOK.exists():
        raise H.Skip("the TEST VALUES pricebook is not here")
    work = TP._copy("pb_ui.xlsm")
    w = TP._section(work)
    w._settings().remove("ctr_tracker/pricebooks")
    assert w.load_pricebooks([str(AZN_BOOK)]) == [] and "4410030127 (AZN)" in w._pb_label.text()
    po = P.read_po(TP.SAMPLE_DIR / "Standard 3_.PO_4301548715.PDF", "standard")
    TP._load(w, po)
    r1, r2, r3 = w._rows
    assert not w.problems(r1)[0] or all("alike" not in x for x in w.problems(r1)[0])
    tip = r2.note.toolTip()
    assert "Pricebook check" in tip and "LABOR,FIELD SVC:HABITAT TECHNICIAN" in tip and "HABITAT TECHNICIN" in tip and "% alike" in tip
    assert any("Pricebook check OK" in x for x in [i for i in w.problems(r2)[1]])
    assert "not a catalogue item" in r3.note.text()
    # a PO whose pricebook is not loaded: every item says so, in red
    w.load_pricebooks([str(USD_BOOK)]) if USD_BOOK.exists() else None
    assert any("not loaded" in x for x in w.problems(r1)[0])
    # the pricebooks are remembered for the next window
    w2 = TP._section(work, fresh=False)
    assert "4410030190" in w2._pb_label.text() or "No pricebook" in w2._pb_label.text()
    w.deleteLater()
    w2.deleteLater()
