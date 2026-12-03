"""MR vs CTR Comparator: each TICKED MR sheet gets ✔ / ✖ / ? (and ⚠ when the PO is closed) in front of it: the PO written in
its PO cell (config mr_po_check.po_cell, E3) against the tracker rows of the CTR the sheet names (the MR lookup's find_pos).
Sandbox only: the tracker is a stand-in list of rows and a dummy file."""
import openpyxl

import harness as H
from comparator.sheet_parser import parse_workbook
from ctr_tools import mr_lookup as ML
from ctr_tools.config import CFG
from test_ref_hint import _row


def _rows():
    def r(row, ctr, po, line="", rev="", status=""):
        return {"row": row, "ctr": ctr, "po": po, "line": line, "revision": rev, "po_status": status}
    return [r(10, "CTR-26-319", "4301489488", "7"), r(11, "CTR-26-319", "4301489488", "8", "R1"),
            r(12, "CTR-26-319R1", "4301514203", "1", status="CLOSED"),
            r(13, "CTR-26-319", "PO-0000004331"), r(14, "CTR-26-100", "4300000001", "1")]


def _check(raw, ctr="CTR-26-319"):
    return ML.check_mr_po(raw, ctr, _rows())


def test_the_po_cell_is_split_into_number_and_lines_and_the_title_is_ignored():
    assert ML.split_mr_po("4301489488-7-8        2026 EA RAT Consum/Equip   ") == ("4301489488", ["7", "8"])
    assert ML.split_mr_po("0000004331            Insulation materials") == ("0000004331", [])
    assert ML.split_mr_po("PO-0000004331") == ("0000004331", [])
    assert ML.split_mr_po(None) == ("", []) and ML.split_mr_po("   ") == ("", [])


def test_a_matching_po_and_lines_is_ok_and_leading_zeros_and_the_pdms_prefix_do_not_matter():
    assert _check("4301489488-7-8   title")["state"] == "ok"
    assert _check("0000004331   Insulation")["state"] == "ok"               # the tracker holds PO-0000004331
    assert _check("4301514203-1")["state"] == "ok"                           # CTR-26-319R1 is the same CTR


def test_a_wrong_po_or_a_missing_line_is_a_cross_with_the_reason():
    r = _check("4309999999   other")
    assert r["state"] == "bad" and "not on CTR-26-319" in r["lines"][0] and "4301489488" in r["lines"][0]
    r = _check("4301489488-7-9")
    assert r["state"] == "bad" and any("line 9 is not in the tracker" in x for x in r["lines"]) \
        and any("line 7 is in the tracker" in x for x in r["lines"])
    assert _check("4300000001", "CTR-26-319")["state"] == "bad"              # a PO of another CTR is wrong here
    assert "no PO there" in _check("4301489488", "CTR-26-555")["lines"][0]


def test_nothing_to_compare_or_no_line_named_is_a_question_mark():
    assert _check("")["state"] == "unsure" and _check(None)["state"] == "unsure"
    assert _check("4301489488   title", None)["state"] == "unsure"
    r = _check("4301489488   title")                                           # the tracker has lines 7 and 8, the cell none
    assert r["state"] == "unsure" and "names no line" in r["lines"][-1]


def test_a_closed_po_is_flagged_whatever_the_state():
    r = _check("4301514203-1")
    assert r["state"] == "ok" and r["closed"] and any(x.startswith("⚠") for x in r["lines"])
    assert not _check("4301489488-7-8")["closed"]
    r = _check("4301514203-2")
    assert r["state"] == "bad" and r["closed"]                               # a wrong line is a cross, the closed PO is still said


def test_the_po_cell_is_configurable_and_read_when_the_mr_is_parsed(tmp=None):
    assert CFG["mr_po_check"]["po_cell"] == "E3"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("NCH-1")
    ws["B6"], ws["E6"], ws["E3"], ws["F3"] = "Date of request", "CTR-26-319", "4301489488-7-8   t", "4300000001   moved"
    for c, h in enumerate(["№", "STOCKCODE *", "Item Specifications", "", "Qty *", "Unit *"], start=1):
        ws.cell(9, c, h)
    ws.cell(10, 1, 1); ws.cell(10, 2, "AN4800000000"); ws.cell(10, 3, "THING"); ws.cell(10, 5, 1); ws.cell(10, 6, "EA")
    path = H.SANDBOX / "po_cell_mr.xlsx"
    wb.save(path)
    assert parse_workbook(path)[0]["po_cell"].startswith("4301489488-7-8")
    CFG["mr_po_check"]["po_cell"] = "F3"
    try:
        assert parse_workbook(path)[0]["po_cell"].startswith("4300000001")
    finally:
        CFG["mr_po_check"]["po_cell"] = "E3"


def test_the_marks_show_only_in_front_of_ticked_sheets_with_the_reasons_in_the_tooltip():
    import app as A
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet, po in (("NCH-1", "4301489488-7-8   ok title"), ("NCH-2", "4309999999   wrong"), ("NCH-3", "4301514203-1  closed")):
        ws = wb.create_sheet(sheet)
        ws["B6"], ws["E6"], ws["E3"] = "Date of request", "CTR-26-319", po
        for c, h in enumerate(["№", "STOCKCODE *", "Item Specifications", "", "Qty *", "Unit *"], start=1):
            ws.cell(9, c, h)
        ws.cell(10, 1, 1); ws.cell(10, 2, "AN4800000000"); ws.cell(10, 3, "T"); ws.cell(10, 5, 1); ws.cell(10, 6, "EA")
    mr = H.SANDBOX / "po_marks_mr.xlsx"
    wb.save(mr)
    tracker = H.SANDBOX / "dummy_tracker.xlsx"
    tracker.write_bytes(b"x")
    win = A.MainWindow()
    win.show()
    H.pump(5)
    win._ctr_tracker._tracker_edit.setText(str(tracker))
    win._mr_tables = parse_workbook(mr)
    win._fill_table_list(win._mr_table_list, win._mr_tables, "mr")
    assert _mark(win, "NCH-1").text() == "…" or _mark(win, "NCH-1").text() == "?"      # not read yet (the dummy file is no workbook)
    win._po_rows = ((str(tracker), tracker.stat().st_mtime), _rows(), None)             # stand-in for the tracker read
    win._update_po_marks()
    ok, bad, closed = (_mark(win, s) for s in ("NCH-1", "NCH-2", "NCH-3"))
    assert ok.text() == "✔" and bad.text() == "✖" and closed.text() == "✔ ⚠"
    assert "line 8 is in the tracker" in ok.toolTip() and "4301489488" in bad.toolTip() and "CLOSED" in closed.toolTip()
    _row(win._mr_table_list, "NCH-2").setChecked(False)                                  # unticked: no mark
    assert _mark(win, "NCH-2").text() == "" and _mark(win, "NCH-1").text() == "✔"


def _mark(win, sheet):
    lw = win._mr_table_list
    for i in range(lw.count()):
        w = lw.itemWidget(lw.item(i))
        if getattr(w, "_po_mark", None) is not None and w._po_table["source_sheet"] == sheet:
            return w._po_mark
    raise AssertionError(sheet)


def test_the_po_cell_and_ctr_are_saved_with_a_comparison_and_an_old_save_says_so_in_the_tooltip():
    from comparator import comparison_history as CH
    import pandas as pd
    t = {"source_file": "m.xlsx", "source_sheet": "NCH-1", "table_name": "NCH-1", "data": pd.DataFrame([{"a": 1}]),
         "ref": "CTR-26-319", "po_cell": "4301489488-7-8   t"}
    back = CH._tables_from_json(CH._tables_to_json([t]))[0]
    assert back["po_cell"] == t["po_cell"] and back["ref"] == "CTR-26-319"
    empty = CH._tables_from_json(CH._tables_to_json([{**t, "po_cell": None}]))[0]
    assert "po_cell" in empty and empty["po_cell"] is None                       # an empty E3 is saved too (not "old save")
    old = CH._tables_from_json([{k: v for k, v in CH._tables_to_json([t])[0].items() if k not in ("ref", "po_cell")}])[0]
    assert "po_cell" not in old
    import app as A
    tracker = H.SANDBOX / "dummy_tracker2.xlsx"
    tracker.write_bytes(b"x")
    win = A.MainWindow()
    win.show()
    H.pump(5)
    win._ctr_tracker._tracker_edit.setText(str(tracker))
    win._po_rows = ((str(tracker), tracker.stat().st_mtime), _rows(), None)
    win._mr_tables = [{**old, "data": pd.DataFrame([{"Stock Code": "AN4800000000"}])}]
    win._fill_table_list(win._mr_table_list, win._mr_tables, "mr")
    m = _mark(win, "NCH-1")
    assert m.text() == "?" and "saved before version 1.0.29" in m.toolTip() and "E3" in m.toolTip()


def test_a_new_tracker_path_updates_the_marks_by_itself():
    import app as A
    import pandas as pd
    a, b = H.SANDBOX / "trk_a.xlsx", H.SANDBOX / "trk_b.xlsx"
    a.write_bytes(b"x"); b.write_bytes(b"x")
    win = A.MainWindow()
    win.show()
    H.pump(5)
    win._mr_tables = [{"source_file": "m.xlsx", "source_sheet": "NCH-1", "table_name": "NCH-1",
                       "data": pd.DataFrame([{"Stock Code": "AN4800000000"}]), "ref": "CTR-26-319",
                       "po_cell": "4301489488-7-8   t"}]
    win._fill_table_list(win._mr_table_list, win._mr_tables, "mr")
    assert "no CTR Tracker file" in _mark(win, "NCH-1").toolTip()
    win._po_rows = ((str(b), b.stat().st_mtime), _rows(), None)                         # b has been read already
    win._ctr_tracker._tracker_edit.setText(str(b))                                      # no call to _update_po_marks here
    assert _mark(win, "NCH-1").text() == "✔"
    win._ctr_tracker._tracker_edit.setText("")
    assert _mark(win, "NCH-1").text() == "?" and "no CTR Tracker file" in _mark(win, "NCH-1").toolTip()
