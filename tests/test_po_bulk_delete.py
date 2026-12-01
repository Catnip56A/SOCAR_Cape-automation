"""Bulk delete in the CTR Tracker tab: several CTRs of the batch, or several purchase-order items, are picked with
Ctrl / Shift + click and removed from the list with the Delete key. Nothing is written to the tracker."""
from __future__ import annotations

from datetime import date

import harness as H
import test_po as TP
from ctr_tools import po as P
from ctr_tools import tracker as T
from ctr_tools import tracker_window as TW
from PySide6.QtCore import QItemSelection, QItemSelectionModel, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QAbstractItemView


def _select(tbl, rows):
    """Ctrl-click the given rows (a selection of whole rows)."""
    sm = tbl.selectionModel()
    sm.clearSelection()
    for r in rows:
        sm.select(tbl.model().index(r, 0), QItemSelectionModel.SelectionFlag.Select | QItemSelectionModel.SelectionFlag.Rows)


def test_several_po_items_are_removed_with_the_delete_key_and_nothing_is_written():
    work = TP._copy("po_bulk.xlsm")
    w = TP._section(work)
    assert w._tbl.selectionMode() == QAbstractItemView.SelectionMode.ExtendedSelection      # Ctrl / Shift work
    text = TP._text([(n, f"Item {n}", "4410000001", "100.00") for n in (1, 2, 3, 4)], total="400.00")
    TP._load(w, P.parse_po_text(text))
    assert len(w._rows) == 4
    before = work.read_bytes()
    _select(w._tbl, [0, 2])
    w.show()
    w._tbl.setFocus()
    H.pump()
    QTest.keyClick(w._tbl, Qt.Key.Key_Delete)                                   # the real key, on the table
    H.pump()
    assert [r.item.number for r in w._rows] == [2, 4] and w._tbl.rowCount() == 2
    assert [w._tbl.item(i, 1).text() for i in range(2)] == ["2", "4"]           # the table rows follow the list
    assert work.read_bytes() == before                                          # the tracker file was not touched
    _select(w._tbl, [])
    assert w.remove_selected() == 0 and len(w._rows) == 2                       # nothing selected: nothing happens
    w.deleteLater()


def _entry(number):
    return T.CTREntry(client="C", ctr_number=number, ctr_date=date(2026, 10, 15), description="d", value=1.0,
                      currency="USD", job_type="x")


def test_several_ctrs_are_removed_from_the_batch_with_the_delete_key():
    w = TW.CTRTrackerWidget()
    assert w._batch_tbl.selectionMode() == QAbstractItemView.SelectionMode.ExtendedSelection
    for n in ("CTR-26-1", "CTR-26-2", "CTR-26-3", "CTR-26-4", "CTR-26-5"):
        e = _entry(n)
        w._batch.append(e)
        w._append_batch_row(e)
    w._refresh_batch_state()
    _select(w._batch_tbl, [1, 2, 4])
    w.show()
    w._batch_tbl.setFocus()
    H.pump()
    QTest.keyClick(w._batch_tbl, Qt.Key.Key_Delete)
    H.pump()
    assert [e.ctr_number for e in w._batch] == ["CTR-26-1", "CTR-26-4"] and w._batch_tbl.rowCount() == 2
    assert w._batch_group.title() == "Batch  (2 / 10)" or "(2 /" in w._batch_group.title()
    assert w._batch_tbl.item(1, TW._BC_CTR_NO).text() == "CTR-26-4"
    w.deleteLater()
