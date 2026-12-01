"""MR lookup (CTR Tracker tab): the CTR number an MR names is read from its pages, and the tracker rows of that CTR are
listed with their purchase orders. Read only — the tracker file is never changed."""
from __future__ import annotations

import openpyxl

import harness as H
import test_po as TP
from ctr_tools import mr_lookup as ML
from ctr_tools import tracker_fast as TF


def _mr(name, pages):
    """An MR with one page per (sheet name, CTR number): the number next to "Date of request" (E6) like a real MR."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet, ref in pages:
        ws = wb.create_sheet(sheet)
        ws["B6"], ws["E6"] = "Date of request", ref
    path = H.SANDBOX / name
    wb.save(path)
    return path


def test_the_mr_own_ctr_is_the_one_on_its_socar_cape_page_and_stale_pages_are_listed_apart():
    f = _mr("mr_a.xlsx", [("Socar-Cape", "CTR-26-319"), ("CH-1", "CTR-22-477"), ("NCH-1", "CTR-22-477"), ("CH-3", "CTR-21-026")])
    got = ML.read_mr_ctrs(f)
    assert [c["ctr"] for c in got] == ["CTR-26-319", "CTR-22-477", "CTR-21-026"]
    assert [c["primary"] for c in got] == [True, False, False] and got[1]["pages"] == ["CH-1", "NCH-1"]
    # no Socar-Cape page: the first CTR found is the MR's own
    g2 = ML.read_mr_ctrs(_mr("mr_b.xlsx", [("Page 1", "CTR-26-100"), ("Page 2", "CTR-26-200")]))
    assert [c["primary"] for c in g2] == [True, False]
    # no CTR on any page: the file name is tried, otherwise nothing
    g3 = ML.read_mr_ctrs(_mr("MR for CTR-26-555 cleaning.xlsx", [("Page 1", "no number here")]))
    assert g3 == [{"ctr": "CTR-26-555", "pages": [], "source": "file name", "primary": True}]
    assert ML.read_mr_ctrs(_mr("mr_c.xlsx", [("Page 1", "nothing")])) == []
    try:
        ML.read_mr_ctrs(H.SANDBOX / "no_such_mr.xlsx")
    except ML.MRError as exc:
        assert "was not found" in str(exc)
    else:
        raise AssertionError("a missing file must be refused")


def test_the_real_sample_mrs_name_their_own_ctr():
    mr = sorted((H.ROOT / "TEST_Files" / "MRvsCTR").glob("**/2026.09.25-ST-1183*"))
    if not mr:
        raise H.Skip("the sample MR is not here")
    got = ML.read_mr_ctrs(mr[0])
    assert next(c for c in got if c["primary"])["ctr"] == "CTR-26-190" and len(got) > 1


def _row_with_po(rows):
    for r in rows:
        if r["po"] and r["ctr"].startswith("CTR-") and ML.ctr_base(r["ctr"]):
            return r
    raise H.Skip("no tracker row with a CTR and a PO in the test tracker")


def test_find_pos_lists_every_row_of_the_ctr_whatever_its_revision():
    work = TP._copy("mr_find.xlsm")
    rows = TF.read_tracker_rows(work)
    rec = _row_with_po(rows)
    found = ML.find_pos(rec["ctr"], rows)
    assert rec in found and all(ML.ctr_base(r["ctr"]) == ML.ctr_base(rec["ctr"]) for r in found)
    assert ML.find_pos("CTR-99-999", rows) == []


def test_the_window_lists_the_pos_of_the_mr_ctr_and_writes_nothing():
    from ctr_tools.mr_lookup_view import MRLookupWidget, _C_CTR, _C_PO
    work = TP._copy("mr_ui.xlsm")
    rows = TF.read_tracker_rows(work)
    rec = _row_with_po(rows)
    base = ML.ctr_base(rec["ctr"])
    want = sorted({r["po"] for r in ML.find_pos(base, rows) if r["po"]})
    mr = _mr("mr_ui.xlsx", [("Socar-Cape", base), ("CH-1", "CTR-22-477")])
    before = work.read_bytes()
    w = MRLookupWidget(lambda: str(work))
    w.lookup(str(mr))
    assert H.wait(lambda: w._tbl.rowCount() > 0, 60), w._status.text()
    got = sorted({w._tbl.item(i, _C_PO).text() for i in range(w._tbl.rowCount()) if w._tbl.item(i, _C_PO).text() != "—"})
    assert got == want and all(w._tbl.item(i, _C_CTR).text() == base for i in range(w._tbl.rowCount()))
    assert "Other pages name CTR-22-477" in w._status.text()                  # the stale page is mentioned, not looked up
    n = w._tbl.rowCount()
    w._others_check.setChecked(True)                                           # now the other CTRs are listed as well
    assert w._tbl.rowCount() >= n and work.read_bytes() == before            # the tracker file was never touched
    w.deleteLater()


def test_a_ctr_that_is_not_in_the_tracker_and_an_mr_without_a_ctr_say_so():
    from ctr_tools.mr_lookup_view import MRLookupWidget
    work = TP._copy("mr_ui2.xlsm")
    w = MRLookupWidget(lambda: str(work))
    w.lookup(str(_mr("mr_none.xlsx", [("Socar-Cape", "CTR-99-999")])))
    assert H.wait(lambda: "not in the tracker" in w._status.text(), 60), w._status.text()
    assert w._tbl.rowCount() == 0
    w.lookup(str(_mr("mr_nonum.xlsx", [("Page 1", "nothing")])))
    assert H.wait(lambda: "No CTR number was found" in w._status.text(), 60), w._status.text()
    from PySide6.QtWidgets import QMessageBox
    from ctr_tools import mr_lookup_view as V
    seen = []
    old = V.QMessageBox.warning
    V.QMessageBox.warning = staticmethod(lambda *a, **k: seen.append(a[2]))
    try:
        MRLookupWidget(lambda: "").lookup(str(_mr("mr_x.xlsx", [("Socar-Cape", "CTR-26-1")])))
    finally:
        V.QMessageBox.warning = old
    assert any("tracker workbook" in t for t in seen)
    w.deleteLater()


def test_hidden_pages_are_marked_and_never_chosen_as_the_mr_own_ctr_and_the_info_button_explains():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet, ref, state in (("Notes", "CTR-21-026", "veryHidden"), ("Page 1", "CTR-26-100", "visible"),
                              ("CH-2", "CTR-22-477", "hidden")):
        ws = wb.create_sheet(sheet)
        ws["B6"], ws["E6"] = "Date of request", ref
        ws.sheet_state = state
    f = H.SANDBOX / "mr_hidden.xlsx"
    wb.save(f)
    got = ML.read_mr_ctrs(f)
    assert [c["ctr"] for c in got] == ["CTR-21-026", "CTR-26-100", "CTR-22-477"]
    assert [c["primary"] for c in got] == [False, True, False]                 # a very hidden page is not the MR's own
    assert got[0]["pages"] == ["Notes (hidden)"] and got[2]["pages"] == ["CH-2 (hidden)"]
    from ctr_tools.mr_lookup_view import MRLookupWidget, _HELP_TEXT
    w = MRLookupWidget(lambda: "")
    assert w._help_btn.toolTip() == _HELP_TEXT and "Socar-Cape" in _HELP_TEXT and "Also the other CTRs" in _HELP_TEXT and "macro workbook" in _HELP_TEXT and "very hidden" in _HELP_TEXT
    w.deleteLater()


def test_columns_can_be_hidden_and_shown_and_the_choice_is_remembered():
    from ctr_tools import mr_lookup_view as V
    from ctr_tools.mr_lookup_view import MRLookupWidget
    MRLookupWidget._settings().remove(V._HIDDEN_KEY)
    w = MRLookupWidget(lambda: "")
    assert w.hidden_columns() == [] and len(w._col_actions) == len(V._HEADERS)
    w._col_actions[V._C_LINE].setChecked(False)                                # "Line" hidden through the Columns menu
    w._col_actions[V._C_PAGES].setChecked(False)
    assert w._tbl.isColumnHidden(V._C_LINE) and w._tbl.isColumnHidden(V._C_PAGES) and not w._tbl.isColumnHidden(V._C_PO)
    assert w.hidden_columns() == [V._C_LINE, V._C_PAGES]
    w2 = MRLookupWidget(lambda: "")                                            # a new window starts with the same choice
    assert w2.hidden_columns() == [V._C_LINE, V._C_PAGES]
    assert not w2._col_actions[V._C_LINE].isChecked() and w2._col_actions[V._C_PO].isChecked()
    w2._cols_menu.actions()[-1].trigger()                                      # "Show all columns"
    assert w2.hidden_columns() == [] and all(a.isChecked() for a in w2._col_actions)
    assert MRLookupWidget(lambda: "").hidden_columns() == []                  # ... and that is remembered too
    for x in (w, w2):
        x.deleteLater()
