"""
ctr_tools/mr_lookup_view.py

The "MR lookup" section of the CTR Tracker tab (under the Purchase Orders section): choose an MR file, the app reads
the CTR number(s) it names and lists the tracker rows of that CTR with their purchase orders. Read only.
"""

from __future__ import annotations

import json
import logging
import time
from pathlib import Path

from PySide6.QtCore import QSettings, QThread, Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox, QFileDialog, QGroupBox, QHBoxLayout, QLabel, QMenu, QMessageBox, QPushButton, QToolButton, QVBoxLayout,
)

from common.last_dir import remember as _remember_dir, start_dir as _start_dir
from ctr_tools.mr_lookup import MRError, find_pos, read_mr_ctrs
from ctr_tools.tasks import TASKS
from ctr_tools.tracker_fast import read_tracker_rows
from ctr_tools.window import _group_css, _make_table, _ro_item

log = logging.getLogger(__name__)

PRIMARY = "#1976D2"
MUTED = "#757575"
RED = "#C62828"

_HIDDEN_KEY = "ctr_tracker/mr_lookup_hidden_columns"


_HELP_TEXT = (
    "How the MR's own CTR is found\n\n"
    "• The reader looks at the CTR number written on each page of the MR, next to \"Date of request\".\n"
    "• The CTR on the page whose sheet name contains \"socar\" (the \"Socar-Cape\" page) is the MR's own: that page is "
    "where the MR is written for the current CTR.\n"
    "• If no visible sheet has \"socar\" in its name, the first CTR found on a visible page is taken.\n"
    "• If no page has a CTR at all, a CTR number in the file name is used.\n\n"
    "An MR often keeps pages of earlier requests (CH-… / NCH-…) that name other CTRs. Where they come from: the MR "
    "template is a macro workbook (.xlsm) that carries a fixed set of pages, CH-1…CH-8 and NCH-1…NCH-8, and its macros "
    "hide the ones that are not used as \"very hidden\" — Excel's Unhide list does not show such a page (only the "
    "VBA editor does). Their CTR numbers are leftovers of older requests copied along with the template. Such pages "
    "are marked \"(hidden)\" here and are never taken as the MR's own CTR.\n\n"
    "Only the MR's own CTR is looked up by default. To show all of them, tick \"Also the other CTRs named on the pages\".\n\n"
    "The weak point is the sheet name: an MR with no Socar-Cape page may give a stale page's CTR first — tick the box "
    "and look at the others.")

_HEADERS = ["CTR", "Tracker row", "Rev", "Currency", "PO", "Line", "Company", "PO value", "PO status", "MR page(s)"]
(_C_CTR, _C_ROW, _C_REV, _C_CUR, _C_PO, _C_LINE, _C_COMPANY, _C_VALUE, _C_STATUS, _C_PAGES) = range(10)


class _LookupWorker(QThread):
    """Reads the MR and the tracker's rows (about 3 s on the real tracker) off the UI thread."""
    done = Signal(list, list)          # [{"ctr", "pages", "source"}], tracker rows
    error = Signal(str)

    def __init__(self, mr_path: str, tracker_path: str, parent=None):
        super().__init__(parent)
        self._mr, self._tracker = mr_path, tracker_path
        self.job = TASKS.begin_job("MR lookup", [Path(mr_path).name], stoppable=False)

    def run(self):
        self.job.start(0)
        t0 = time.time()
        try:
            ctrs = read_mr_ctrs(self._mr)
            rows = read_tracker_rows(self._tracker) if ctrs else []
        except Exception as exc:
            log.exception("MR lookup failed: %s", Path(self._mr).name)
            self.job.failed(0, str(exc))
            self.job.finish()
            self.error.emit(str(exc))
            return
        log.info("MR lookup: %s names %s; %d tracker rows read in %.1f s", Path(self._mr).name,
                 [c["ctr"] for c in ctrs] or "no CTR", len(rows), time.time() - t0)
        self.job.done(0)
        self.job.finish()
        self.done.emit(ctrs, rows)


def _money(v, currency: str) -> str:
    return f"{v:,.2f} {currency}".strip() if isinstance(v, (int, float)) else ""


class MRLookupWidget(QGroupBox):
    """tracker_path(): the tracker workbook path, supplied by the Tracker tab."""

    def __init__(self, tracker_path, parent=None):
        super().__init__("MR Lookup", parent)
        self.setStyleSheet(_group_css(PRIMARY))
        self._tracker_path = tracker_path
        self._worker: _LookupWorker | None = None
        self._mr_path = ""
        self._ctrs: list[dict] = []
        self._rows: list[dict] = []
        lay = QVBoxLayout(self)
        lay.setSpacing(6)
        info = QLabel("Choose an MR file: the CTR number it names is read from its pages (next to \"Date of request\"), "
                      "and the tracker rows of that CTR are listed with their purchase orders. Nothing is written.")
        info.setWordWrap(True)
        info.setStyleSheet(f"color: {MUTED}; font-size: 11px;")
        lay.addWidget(info)

        bar = QHBoxLayout()
        self._choose_btn = QPushButton("Choose MR file…")
        self._choose_btn.clicked.connect(self._choose)
        self._clear_btn = QPushButton("Clear")
        self._clear_btn.clicked.connect(self.clear)
        bar.addWidget(self._choose_btn)
        bar.addWidget(self._clear_btn)
        self._help_btn = QToolButton()
        self._help_btn.setText("ⓘ")
        self._help_btn.setAutoRaise(True)
        self._help_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._help_btn.setToolTip(_HELP_TEXT)
        self._help_btn.clicked.connect(lambda: QMessageBox.information(self, "How the MR's CTR is found", _HELP_TEXT))
        bar.addWidget(self._help_btn)
        self._cols_btn = QToolButton()
        self._cols_btn.setText("Columns ▾")
        self._cols_btn.setToolTip("Choose which columns of the list are shown (also: right-click a column title). "
                                  "The choice is remembered.")
        self._cols_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        bar.addWidget(self._cols_btn)
        self._others_check = QCheckBox("Also the other CTRs named on the pages")
        self._others_check.setToolTip("An MR often keeps pages of earlier requests (CH-… / NCH-…) that name other CTRs. "
                                      "By default only the MR's own CTR (its Socar-Cape page) is looked up.")
        self._others_check.toggled.connect(lambda _=None: self._render())
        bar.addWidget(self._others_check)
        bar.addStretch(1)
        lay.addLayout(bar)

        self._status = QLabel("")
        self._status.setWordWrap(True)
        self._status.setTextFormat(Qt.TextFormat.RichText)
        self._status.setStyleSheet(f"color: {MUTED}; font-size: 11px;")
        lay.addWidget(self._status)

        self._tbl = _make_table(_HEADERS, stretch_col=_C_COMPANY)
        self._tbl.setFixedHeight(180)
        for col, w in ((_C_CTR, 100), (_C_ROW, 80), (_C_REV, 50), (_C_CUR, 70), (_C_PO, 130), (_C_LINE, 45),
                       (_C_VALUE, 130), (_C_STATUS, 90), (_C_PAGES, 160)):
            self._tbl.setColumnWidth(col, w)
        lay.addWidget(self._tbl)
        self._cols_menu = self._build_columns_menu()
        self._cols_btn.setMenu(self._cols_menu)
        header = self._tbl.horizontalHeader()
        header.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        header.customContextMenuRequested.connect(lambda pos: self._cols_menu.exec(header.mapToGlobal(pos)))
        self._apply_hidden(self._load_hidden())

    # ── hide / show columns (remembered) ────────────────────────────────────

    @staticmethod
    def _settings() -> QSettings:
        return QSettings("SOCAR", "CTRGenerator")

    def _load_hidden(self) -> list[int]:
        try:
            return [int(i) for i in json.loads(str(self._settings().value(_HIDDEN_KEY, "[]") or "[]")) if 0 <= int(i) < len(_HEADERS)]
        except (ValueError, TypeError):
            return []

    def _build_columns_menu(self) -> QMenu:
        menu = QMenu(self)
        self._col_actions = []
        for i, name in enumerate(_HEADERS):
            act = menu.addAction(name)
            act.setCheckable(True)
            act.setChecked(True)
            act.toggled.connect(lambda checked, col=i: self._set_column(col, checked))
            self._col_actions.append(act)
        menu.addSeparator()
        menu.addAction("Show all columns", lambda: self._apply_hidden([], save=True))
        return menu

    def hidden_columns(self) -> list[int]:
        return [i for i in range(len(_HEADERS)) if self._tbl.isColumnHidden(i)]

    def _set_column(self, col: int, shown: bool) -> None:
        self._tbl.setColumnHidden(col, not shown)
        self._save_hidden()

    def _apply_hidden(self, hidden: list[int], save: bool = False) -> None:
        for i, act in enumerate(self._col_actions):
            act.blockSignals(True)
            act.setChecked(i not in hidden)
            act.blockSignals(False)
            self._tbl.setColumnHidden(i, i in hidden)
        if save:
            self._save_hidden()

    def _save_hidden(self) -> None:
        self._settings().setValue(_HIDDEN_KEY, json.dumps(self.hidden_columns()))
        log.info("MR lookup: hidden columns %s", [_HEADERS[i] for i in self.hidden_columns()] or "none")

    def clear(self) -> None:
        self._mr_path = ""
        self._ctrs, self._rows = [], []
        self._tbl.setRowCount(0)
        self._status.setText("")

    def _choose(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Choose an MR file", _start_dir("mr_lookup"), "Excel files (*.xlsx *.xlsm *.xls)")
        if path:
            _remember_dir("mr_lookup", path)
            self.lookup(path)

    def lookup(self, mr_path: str) -> None:
        tracker = (self._tracker_path() or "").strip()
        if not tracker or not Path(tracker).is_file():
            QMessageBox.warning(self, "MR lookup", "Pick the tracker workbook first.")
            return
        if self._worker is not None and self._worker.isRunning():
            return
        self._mr_path = mr_path
        self._status.setText(f"Reading {Path(mr_path).name} and the tracker…")
        self._tbl.setRowCount(0)
        self._worker = _LookupWorker(mr_path, tracker, self)
        self._worker.done.connect(self._show)
        self._worker.error.connect(self._failed)
        self._worker.start()

    def _failed(self, message: str) -> None:
        self._status.setText(f'<span style="color:{RED}">{message}</span>')

    def _show(self, ctrs: list, rows: list) -> None:
        self._ctrs, self._rows = ctrs, rows
        self._render()

    def _render(self) -> None:
        ctrs, rows = self._ctrs, self._rows
        name = Path(self._mr_path).name
        self._tbl.setRowCount(0)
        if not self._mr_path:
            return
        if not ctrs:
            self._status.setText(f'<span style="color:{RED}">No CTR number was found in {name} (neither next to '
                                 '"Date of request" on its pages nor in the file name).</span>')
            return
        total_rows = with_po = 0
        notes = []
        shown = [c for c in ctrs if c["primary"] or self._others_check.isChecked()]
        skipped = [c for c in ctrs if c not in shown]
        for c in shown:
            found = find_pos(c["ctr"], rows)
            if not found:
                notes.append(f'{c["ctr"]}: <span style="color:{RED}">not in the tracker</span>')
            for rec in found:
                total_rows += 1
                with_po += 1 if rec.get("po") else 0
                r = self._tbl.rowCount()
                self._tbl.insertRow(r)
                cur = rec.get("currency") or ""
                for col, text in ((_C_CTR, c["ctr"]), (_C_ROW, str(rec["row"])), (_C_REV, rec.get("revision") or ""),
                                  (_C_CUR, cur), (_C_PO, rec.get("po") or "—"),
                                  (_C_LINE, rec.get("line") or ""), (_C_COMPANY, rec.get("client") or ""),
                                  (_C_VALUE, _money(rec.get("po_value"), cur)), (_C_STATUS, rec.get("po_status") or ""),
                                  (_C_PAGES, ", ".join(c["pages"]) or f"({c['source']})")):
                    self._tbl.setItem(r, col, _ro_item(text))
        head = ", ".join(c["ctr"] for c in shown)
        if skipped:
            notes.append("Other pages name " + ", ".join(f'{c["ctr"]} ({", ".join(c["pages"][:3])}{"…" if len(c["pages"]) > 3 else ""})'
                                                         for c in skipped) + " — tick the box above to look them up too.")
        text = (f"{name}: {head} — {total_rows} tracker row(s), {with_po} with a PO."
                + ("<br>" + "<br>".join(notes) if notes else ""))
        self._status.setText(text)
        log.info("MR lookup shown: %s -> %s, %d row(s), %d with a PO", name, head, total_rows, with_po)
