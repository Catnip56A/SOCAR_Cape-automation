"""1.0.30: a rate / price typed on a "✗ No match" row includes it ("✓ Manual"); Generate warns about every
hand-entered value and logs where it is in the generated document (no description, code or amount in the log)."""
import logging

import openpyxl

import harness as H
from harness import W


def _type_prices(w):
    """One ✗ row in each priced table gets a price typed, one matched row gets another price typed over it, and
    one row is added by hand. Returns the descriptions of the rows that were ✗."""
    unmatched = []
    for tbl, c_desc, c_match, c_status, c_price, add in (
            (w._req_manpower_tbl, W._MP_DESC, W._MP_MATCH, W._MP_STATUS, W._MP_RATE, None),
            (w._req_equip_tbl, W._EQ_DESC, W._EQ_MATCH, W._EQ_STATUS, W._EQ_RATE, w._add_equip_row),
            (w._req_cons_tbl, W._CS_DESC, W._CS_MATCH, W._CS_STATUS, W._CS_PRICE, None)):
        rows = [r for r in range(tbl.rowCount()) if tbl.item(r, c_status).text() == "✓ Matched"]
        first, second = rows[0], rows[1]
        tbl.item(first, c_match).setText("NO SUCH ITEM")
        tbl.item(first, c_price).setText("")
        tbl.setItem(first, c_status, W._ro_item("✗ No match — edit Match By or Description"))
        tbl.item(first, c_price).setText("7.5")
        assert tbl.item(first, c_status).text() == "✓ Manual", tbl.item(first, c_status).text()
        unmatched.append(tbl.item(first, c_desc).text())
        tbl.item(second, c_price).setText("123.45")
        if add:
            add()
            r = tbl.rowCount() - 1
            for col, text in ((W._EQ_DESC, "Hand added item"), (W._EQ_QTY, "1"), (W._EQ_UNIT, "EA"),
                              (W._EQ_RATE, "3"), (W._EQ_DAYS, "2")):
                tbl.item(r, col).setText(text)
    return unmatched


def _entries(w):
    bad = {(id(c["tbl"]), c["row"]) for c in w._incomplete_cells()}
    rows = w._collect_rows(False, bad)
    return w._manual_entries(rows, False), rows


def test_a_freshly_loaded_request_has_no_manual_values():
    w = H.generator()
    H.resolve_disparities(w)
    entries, _rows = _entries(w)
    assert entries == [], entries


def test_quantity_alone_does_not_include_an_unmatched_row():
    w = H.generator()
    tbl = w._req_cons_tbl
    tbl.setItem(0, W._CS_STATUS, W._ro_item("✗ No match — edit Match By or Description"))
    tbl.item(0, W._CS_PRICE).setText("")
    tbl.item(0, W._CS_QTY).setText("4")
    assert tbl.item(0, W._CS_STATUS).text().startswith("✗")
    tbl.item(0, W._CS_PRICE).setText("abc")
    assert tbl.item(0, W._CS_STATUS).text().startswith("✗")


def test_generate_warns_logs_and_the_line_numbers_match_the_documents():
    w = H.generator()
    unmatched = _type_prices(w)
    entries, rows = _entries(w)
    assert {e["what"] for e in entries} == {"rate entered manually", "row added by hand"}, entries
    assert set(unmatched) <= {e["desc"] for e in entries}

    records: list[str] = []
    handler = logging.Handler()
    handler.emit = lambda rec: records.append(rec.getMessage())
    logging.getLogger().addHandler(handler)
    try:
        w._refresh_stats()      # the edited rows can raise a new disparity; generate() then resolves it
        out, msgs = H.generate(w, "manual")
    finally:
        logging.getLogger().removeHandler(handler)

    text = H.all_text(msgs)
    assert f"{len(entries)} manually entered value(s) will be used" in text
    assert f"{len(entries)} manually entered value(s) were used" in text
    logged = [m for m in records if "manual value used" in m]
    assert len(logged) == len(entries), logged
    for e in entries:
        assert f"{e['doc']}, {e['section']}, line {e['line']}: {e['what']}" in text
        assert not any(e["desc"] in m for m in logged), "a description reached the log"

    # the line number is the position within the section of the generated file
    azn = openpyxl.load_workbook(H.output_file(out, "AZN")).worksheets[0]
    usd = openpyxl.load_workbook(H.output_file(out, "USD"))["Pricing"]

    def row_of(ws, text, after=0):
        return next(r for r in range(after + 1, ws.max_row + 1) if any(str(ws.cell(r, c).value or "").strip().startswith(text) for c in (1, 2)))

    header = {("AZN CTR", "Manpower (support)"): (azn, 3, row_of(azn, "Comment")),
              ("AZN CTR", "Manpower (other)"): (azn, 3, row_of(azn, "Comment", row_of(azn, "Total Project Support"))),
              ("USD CTR", "Equipment"): (usd, 2, row_of(usd, "General Equipment")),
              ("USD CTR", "Consumables"): (usd, 2, row_of(usd, "Description", row_of(usd, "Consumables & Materials")))}
    for e in entries:
        ws, col, top = header[(e["doc"], e["section"])]
        assert ws.cell(top + e["line"], col).value == W.strip_support_keyword(e["desc"]), e


def test_transport_and_word_proposal_numbering():
    w = H.generator()
    w._add_transport_row()
    tr = w._transport_tbl
    r = tr.rowCount() - 1
    for col, text in ((W._TR_DESC, "Crane"), (W._TR_QTY, "1"), (W._TR_DUR, "1"), (W._TR_RATE, "50")):
        tr.item(r, col).setText(text)
    entries, rows = _entries(w)
    assert [(e["section"], e["line"], e["what"]) for e in entries] == [
        ("Third Party Activities", r + 1, "row added by hand")], entries
    tr.item(0, W._TR_RATE).setText("999")                      # a request's transport rate typed over
    entries, rows = _entries(w)
    assert [e["line"] for e in entries] == [1, r + 1] and entries[0]["what"] == "rate entered manually", entries
    wp = w._manual_entries(rows, True)
    assert [(e["doc"], e["section"]) for e in wp] == [("Word proposal", "Transport")] * 2, wp
