"""
settings_view.py — the Settings window.

One place for the things the app remembers between runs: the SAGE Export
path, the default output folder, the folder the statistics Excel goes to, and
the saved Match By aliases, Description renames and presets. Each saved list
can be reset; before anything is deleted it is copied next to the original as
`<name>.bak-<date>-<time>.json`. The newest KEEP_BACKUPS copies per list are kept,
and **Restore…** lists them and brings one back (the list as it is now is copied to
a backup first, so a restore can be undone too).
"""

from __future__ import annotations

import json
import logging
import math
import shutil
import tempfile
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import QPointF, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QIcon, QPainter, QPainterPath, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QGroupBox, QHBoxLayout, QLabel,
    QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPlainTextEdit, QPushButton, QScrollArea, QTableWidget,
    QTableWidgetItem, QToolButton, QMenu, QVBoxLayout, QWidget, QInputDialog,
)

import ctr_tools.aliases as _aliases
import ctr_tools.config as _config
import ctr_tools.cbar_rates as _cbar
import ctr_tools.desc_renames as _renames
import ctr_tools.presets as _presets
import ctr_tools.source_choices as _choices
import ctr_tools.stockcode_types as _types
from common import last_dir as _last_dir
from common import network_check as _net
from common.last_dir import remember as _remember_dir, start_dir as _start_dir
from comparator import column_keywords as _kw
from common.keywords_view import KeywordsDialog
from stats import stats_view as _sv
from ctr_tools.paths import user_data_dir

log = logging.getLogger(__name__)

_MUTED = "color: #757575; font-size: 11px;"
KEEP_BACKUPS = 5          # newest backups kept per saved list


def gear_icon(px: int = 20, color: str = "#546E7A") -> QIcon:
    """A gear drawn with QPainter (no font or image file needed, so it looks
    the same on every machine). Rendered at 2x so it stays sharp on HiDPI."""
    scale = 2
    pm = QPixmap(px * scale, px * scale)
    pm.setDevicePixelRatio(scale)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    c = px / 2
    r_out, r_in, teeth = px * 0.47, px * 0.35, 8
    path = QPainterPath()
    pts = []
    for i in range(teeth):
        a0 = 2 * math.pi * i / teeth
        for da, rad in ((-0.30, r_in), (-0.17, r_out), (0.17, r_out), (0.30, r_in)):
            pts.append(QPointF(c + rad * math.cos(a0 + da), c + rad * math.sin(a0 + da)))
    path.moveTo(pts[0])
    for pt in pts[1:]:
        path.lineTo(pt)
    path.closeSubpath()
    path.addEllipse(QPointF(c, c), px * 0.15, px * 0.15)       # the hole
    path.setFillRule(Qt.FillRule.OddEvenFill)
    p.fillPath(path, QColor(color))
    p.end()
    return QIcon(pm)


def backups_for(path: Path) -> list[Path]:
    """The backups of a saved list, newest first (their names carry the time)."""
    path = Path(path)
    return sorted(path.parent.glob(f"{path.stem}.bak-*{path.suffix}"), reverse=True)


def prune_backups(path: Path, keep: int = KEEP_BACKUPS) -> None:
    for old in backups_for(path)[keep:]:
        old.unlink(missing_ok=True)


def check_writable(folder: Path) -> None:
    """Raise OSError with a readable message when `folder` cannot be written to."""
    folder = Path(folder)
    try:
        with tempfile.NamedTemporaryFile(dir=folder, delete=True):
            pass
    except OSError as exc:
        raise OSError(f"The folder {folder} cannot be written to ({exc.strerror or exc}).") from exc


def copy_backup(path: Path) -> Path | None:
    """Copy `path` to `<stem>.bak-<date>-<time><suffix>` beside it and keep only the
    newest KEEP_BACKUPS. Returns the backup, or None when there is nothing to copy."""
    path = Path(path)
    if not path.exists():
        return None
    stamp = f"{datetime.now():%Y%m%d-%H%M%S}"
    bak, n = path.with_name(f"{path.stem}.bak-{stamp}{path.suffix}"), 1
    while bak.exists():                                  # two in the same second
        n += 1
        bak = path.with_name(f"{path.stem}.bak-{stamp}-{n}{path.suffix}")
    shutil.copy2(path, bak)
    prune_backups(path)
    return bak


def backup_and_remove(path: Path) -> Path | None:
    """Back `path` up (see copy_backup), then delete it. Returns the backup path,
    or None when there was nothing to remove."""
    bak = copy_backup(path)
    if bak is not None:
        Path(path).unlink()
    return bak


def count_entries(data) -> int:
    """How many entries a saved list holds: aliases / renames are
    {category: {key: value}} (manpower / equipment / consumable), presets are
    {name: {...}}."""
    if not isinstance(data, dict):
        return 0
    if "ctr" in data and "mr" in data and "rows" in data:                  # the Column keywords list: its words
        return sum(len(w) for side in ("ctr", "mr") for w in data[side].values() if isinstance(w, list))
    if "equipment" in data and "consumables_stockcodes" in data:        # the Stock Code types list
        return len(data["equipment"]) + len(data["consumables_stockcodes"])
    if data and set(data) <= {"manpower", "equipment", "consumable"}:
        return sum(len(v) for v in data.values() if isinstance(v, dict))
    return len(data)


def read_entries(path: Path) -> int | None:
    """Entries in a saved-list file, or None when it is not readable JSON."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return count_entries(data) if isinstance(data, dict) else None


class _RestoreDialog(QDialog):
    """Lists the backups of one saved list (newest first); choose one to restore."""

    def __init__(self, parent, what: str, backups: list[Path]):
        super().__init__(parent)
        self.setWindowTitle(f"Restore {what}")
        self.setMinimumWidth(520)
        self._paths: list[Path] = []
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"Backups of the {what} (the newest {KEEP_BACKUPS} are kept):"))
        self._list = QListWidget()
        for b in backups:
            n = read_entries(b)
            when = datetime.fromtimestamp(b.stat().st_mtime)
            text = f"{when:%Y-%m-%d %H:%M:%S}   ·   " + (f"{n} entr{'y' if n == 1 else 'ies'}" if n is not None
                                                          else "unreadable")
            it = QListWidgetItem(text)
            it.setToolTip(str(b))
            if n is None:
                it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEnabled)
            self._list.addItem(it)
            self._paths.append(b)
        self._list.itemDoubleClicked.connect(lambda _i: self._accept_selected())
        lay.addWidget(self._list)
        row = QHBoxLayout()
        row.addStretch(1)
        self._ok = QPushButton("Restore")
        self._ok.setEnabled(False)
        self._ok.clicked.connect(self._accept_selected)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        row.addWidget(self._ok)
        row.addWidget(cancel)
        lay.addLayout(row)
        self._list.currentRowChanged.connect(
            lambda r: self._ok.setEnabled(0 <= r < len(self._paths) and bool(
                self._list.item(r).flags() & Qt.ItemFlag.ItemIsEnabled)))
        if self._paths:
            self._list.setCurrentRow(0)

    def _accept_selected(self) -> None:
        if self._ok.isEnabled():
            self.accept()

    def chosen(self) -> Path | None:
        r = self._list.currentRow()
        return self._paths[r] if 0 <= r < len(self._paths) else None


class _ConfigMergeDialog(QDialog):
    """Merge shipped… for the template config: every setting where your copy and the shipped file differ,
    with a tick per setting. New settings (a newer version brings some) start ticked; a value your copy has
    changed starts UNticked, because it may be your own — ticking it replaces it with the shipped one."""

    def __init__(self, parent, diffs: list[dict]):
        super().__init__(parent)
        self._diffs = diffs
        self.setWindowTitle("Merge shipped settings")
        self.resize(900, 520)
        lay = QVBoxLayout(self)
        note = QLabel("Tick the settings to take from the shipped file. <b>New</b> settings are ticked. A setting "
                      "marked <b>Different</b> is not ticked: your copy has another value (it may be your own); "
                      "ticking it replaces yours. A backup is made first and Restore… brings it back.")
        note.setWordWrap(True)
        note.setStyleSheet(_MUTED)
        lay.addWidget(note)
        self._find = QLineEdit()
        self._find.setPlaceholderText("Search the settings…")
        self._find.setClearButtonEnabled(True)
        self._find.textChanged.connect(self._filter)
        lay.addWidget(self._find)
        self._table = QTableWidget(len(diffs), 5)
        self._table.setHorizontalHeaderLabels(["", "Setting", "Your value", "Shipped value", "Status"])
        self._table.verticalHeader().setVisible(False)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.horizontalHeader().setStretchLastSection(True)
        for r, d in enumerate(diffs):
            tick = QTableWidgetItem()
            tick.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
            tick.setCheckState(Qt.CheckState.Checked if d["kind"] == "new" else Qt.CheckState.Unchecked)
            self._table.setItem(r, 0, tick)
            self._table.setItem(r, 1, QTableWidgetItem(" › ".join(str(k) for k in d["path"])))
            self._table.setItem(r, 2, QTableWidgetItem("—" if d["kind"] == "new" else self._show(d["mine"])))
            self._table.setItem(r, 3, QTableWidgetItem(self._show(d["shipped"])))
            self._table.setItem(r, 4, QTableWidgetItem("New" if d["kind"] == "new" else "Different"))
        self._table.setColumnWidth(0, 30)
        self._table.setColumnWidth(1, 380)
        self._table.setColumnWidth(2, 160)
        self._table.setColumnWidth(3, 160)
        lay.addWidget(self._table, 1)
        self._count = QLabel("")
        self._count.setStyleSheet(_MUTED)
        self._table.itemChanged.connect(lambda _i: self._update_count())
        row = QHBoxLayout()
        row.addWidget(self._count, 1)
        for text, fn in (("Tick new", lambda: self._tick(lambda d: d["kind"] == "new")),
                         ("Tick all", lambda: self._tick(lambda d: True)),
                         ("Untick all", lambda: self._tick(lambda d: False))):
            b = QPushButton(text)
            b.clicked.connect(fn)
            row.addWidget(b)
        ok = QPushButton("Apply ticked")
        ok.clicked.connect(self.accept)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        row.addWidget(ok)
        row.addWidget(cancel)
        lay.addLayout(row)
        self._update_count()

    @staticmethod
    def _show(v) -> str:
        text = json.dumps(v, ensure_ascii=False)
        return text if len(text) <= 90 else text[:87] + "…"

    def _filter(self, text: str) -> None:
        t = text.strip().lower()
        for r in range(self._table.rowCount()):
            hay = " ".join(self._table.item(r, c).text() for c in (1, 2, 3)).lower()
            self._table.setRowHidden(r, bool(t) and t not in hay)

    def _tick(self, which) -> None:
        was = self._table.blockSignals(True)
        for r, d in enumerate(self._diffs):
            if not self._table.isRowHidden(r):
                self._table.item(r, 0).setCheckState(Qt.CheckState.Checked if which(d) else Qt.CheckState.Unchecked)
        self._table.blockSignals(was)
        self._update_count()

    def _update_count(self) -> None:
        n = len(self.chosen())
        self._count.setText(f"{n} of {len(self._diffs)} ticked")

    def chosen(self) -> list[dict]:
        return [d for r, d in enumerate(self._diffs)
                if self._table.item(r, 0).checkState() == Qt.CheckState.Checked]


class _ChoicesDialog(QDialog):
    """Edit the rechargeability choices: for a Stock Code whose rechargeability differs between a
    document and SAGE, which source is right — the document or SAGE. The same list the Disparities
    window fills in with *Choose source…*; add a code here to decide it before it ever shows up."""

    _LABELS = (("Document is right", "DOC"), ("SAGE is right", "SAGE"))

    def __init__(self, parent, entries: dict[str, str]):
        super().__init__(parent)
        self.setWindowTitle("Rechargeability choices")
        self.resize(560, 480)
        lay = QVBoxLayout(self)
        note = QLabel(
            "For a Stock Code whose rechargeability differs between a document and SAGE, which source is "
            "right. These are the same choices you make with “Choose source…” in the Disparities window, "
            "shared by the MR vs CTR statistics and the CTR Generator. A code listed here is settled "
            "without asking; you can change or remove it at any time.")
        note.setWordWrap(True)
        note.setStyleSheet(_MUTED)
        lay.addWidget(note)
        self._table = QTableWidget(0, 2)
        self._table.setHorizontalHeaderLabels(["Stock Code", "Which source is right"])
        self._table.horizontalHeader().setStretchLastSection(True)
        self._table.setColumnWidth(0, 200)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.verticalHeader().setVisible(False)
        lay.addWidget(self._table, 1)
        for code, source in sorted(entries.items()):
            self._add(code, source)
        row = QHBoxLayout()
        add = QPushButton("Add")
        add.clicked.connect(lambda: self._add("", "DOC", edit=True))
        rem = QPushButton("Remove selected")
        rem.clicked.connect(self._remove)
        ok = QPushButton("Save")
        ok.clicked.connect(self.accept)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        row.addWidget(add)
        row.addWidget(rem)
        row.addStretch(1)
        row.addWidget(ok)
        row.addWidget(cancel)
        lay.addLayout(row)

    def _add(self, code: str, source: str, edit: bool = False) -> None:
        r = self._table.rowCount()
        self._table.insertRow(r)
        self._table.setItem(r, 0, QTableWidgetItem(code))
        combo = QComboBox()
        for label, value in self._LABELS:
            combo.addItem(label, value)
        combo.setCurrentIndex(max(0, combo.findData(source)))
        self._table.setCellWidget(r, 1, combo)
        if edit:
            self._table.setCurrentCell(r, 0)
            self._table.editItem(self._table.item(r, 0))

    def _remove(self) -> None:
        for r in sorted({i.row() for i in self._table.selectedIndexes()}, reverse=True):
            self._table.removeRow(r)

    def entries(self) -> dict[str, str]:
        out = {}
        for r in range(self._table.rowCount()):
            code = (self._table.item(r, 0).text() if self._table.item(r, 0) else "").strip().upper()
            combo = self._table.cellWidget(r, 1)
            if code and combo is not None:
                out[code] = combo.currentData()
        return out


class _CompaniesDialog(QDialog):
    """Edit the CTR Tracker's company -> Project Code list. A CTR whose Client is one of these companies
    always gets that Project Code, whatever its Location is."""

    TITLE = "CTR Tracker company codes"
    NOTE = ("A CTR whose Client is one of these companies always gets this Project Code in the CTR Tracker, "
            "whatever Location is picked (it overrides the Location's code). The company name is compared "
            "with the CTR's Client text ignoring capitals; it must otherwise match exactly.")
    HEADERS = ["Company (the CTR's Client)", "Project Code"]

    def __init__(self, parent, entries: dict[str, str]):
        super().__init__(parent)
        self.setWindowTitle(self.TITLE)
        self.resize(560, 420)
        lay = QVBoxLayout(self)
        note = QLabel(self.NOTE)
        note.setWordWrap(True)
        note.setStyleSheet(_MUTED)
        lay.addWidget(note)
        self._table = QTableWidget(0, 2)
        self._table.setHorizontalHeaderLabels(self.HEADERS)
        self._table.horizontalHeader().setStretchLastSection(True)
        self._table.setColumnWidth(0, 300)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.verticalHeader().setVisible(False)
        lay.addWidget(self._table, 1)
        for company, code in entries.items():
            self._add(company, code)
        row = QHBoxLayout()
        add = QPushButton("Add")
        add.clicked.connect(lambda: self._add("", "", edit=True))
        rem = QPushButton("Remove selected")
        rem.clicked.connect(self._remove)
        ok = QPushButton("Save")
        ok.clicked.connect(self.accept)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        row.addWidget(add)
        row.addWidget(rem)
        row.addStretch(1)
        row.addWidget(ok)
        row.addWidget(cancel)
        lay.addLayout(row)

    def _add(self, company: str, code: str, edit: bool = False) -> None:
        r = self._table.rowCount()
        self._table.insertRow(r)
        self._table.setItem(r, 0, QTableWidgetItem(company))
        self._table.setItem(r, 1, QTableWidgetItem(code))
        if edit:
            self._table.setCurrentCell(r, 0)
            self._table.editItem(self._table.item(r, 0))

    def _remove(self) -> None:
        for r in sorted({i.row() for i in self._table.selectedIndexes()}, reverse=True):
            self._table.removeRow(r)

    def entries(self) -> dict[str, str]:
        """Rows with both a company and a code; a company listed twice (ignoring capitals) keeps its last row."""
        out: dict[str, str] = {}
        seen: dict[str, str] = {}
        for r in range(self._table.rowCount()):
            company = (self._table.item(r, 0).text() if self._table.item(r, 0) else "").strip()
            code = (self._table.item(r, 1).text() if self._table.item(r, 1) else "").strip()
            if not (company and code):
                continue
            if company.lower() in seen:
                out.pop(seen[company.lower()], None)
            seen[company.lower()] = company
            out[company] = code
        return out


class _POCompaniesDialog(_CompaniesDialog):
    """Edit the PO company -> short name list: the CTR Tracker's Company column holds the short name (AIOC, BPCS …) of
    the company a purchase order names."""
    TITLE = "PO company short names"
    NOTE = ("The company as a purchase order prints it, and the short name the CTR Tracker's Company column uses for "
            "it. Capitals and a trailing LIMITED / LTD are ignored when a PO's company is matched; a company not in "
            "this list is asked for by hand when a PO is loaded.")
    HEADERS = ["Company (as on the PO)", "Short name"]


class _TypesDialog(QDialog):
    """Edit the Stock Code types list: for every Stock Code, whether it is Equipment (priced from the
    USD Pricebook, per day) or a Consumable (priced from SAGE). Searchable, with each item's
    description (from the SAGE Export when it is loaded) so it is easy to decide."""

    def __init__(self, parent, types: dict, names: dict[str, str]):
        super().__init__(parent)
        self.setWindowTitle("Stock Code types — Equipment or Consumable")
        self.resize(900, 620)
        self._orig_kind: dict[str, str] = {}
        self._confirmed: dict[str, str] = dict(types.get("confirmed", {}))
        lay = QVBoxLayout(self)
        note = QLabel(
            "Which Stock Codes are Equipment and which are Consumables. The MR vs CTR Document price uses it "
            "to choose the rate source. A code that was in both lists shows as Equipment (marked). "
            "Select lines and press a button to change their type; your changes are marked as your decision.")
        note.setWordWrap(True)
        note.setStyleSheet(_MUTED)
        lay.addWidget(note)
        self._search = QLineEdit()
        self._search.setPlaceholderText("Search by Stock Code or description…")
        self._search.setClearButtonEnabled(True)
        self._search.textChanged.connect(self._apply_filter)
        lay.addWidget(self._search)
        self._table = QTableWidget(0, 4)
        self._table.setHorizontalHeaderLabels(["Stock Code", "Type", "Description", "Note"])
        self._table.horizontalHeader().setStretchLastSection(True)
        self._table.setColumnWidth(0, 150)
        self._table.setColumnWidth(1, 110)
        self._table.setColumnWidth(2, 380)
        self._table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self._table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self._table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self._table.verticalHeader().setVisible(False)
        lay.addWidget(self._table, 1)
        both = types["equipment"] & types["consumable"]
        codes = sorted(types["equipment"] | types["consumable"])
        self._table.setRowCount(len(codes))
        for r, code in enumerate(codes):
            kind = _types.EQUIPMENT if code in types["equipment"] else _types.CONSUMABLE
            self._orig_kind[code] = kind
            note_txt = ("in both lists — Equipment" if code in both
                        else "confirmed" if code in self._confirmed else "")
            for c, v in enumerate((code, kind, names.get(code, ""), note_txt)):
                self._table.setItem(r, c, QTableWidgetItem(v))
        self._count = QLabel("")
        self._count.setStyleSheet(_MUTED)
        row = QHBoxLayout()
        add = QPushButton("Add…")
        add.clicked.connect(self._add)
        to_eq = QPushButton("Set selected → Equipment")
        to_eq.clicked.connect(lambda: self._set_selected(_types.EQUIPMENT))
        to_cons = QPushButton("Set selected → Consumable")
        to_cons.clicked.connect(lambda: self._set_selected(_types.CONSUMABLE))
        rem = QPushButton("Remove selected")
        rem.clicked.connect(self._remove)
        ok = QPushButton("Save")
        ok.clicked.connect(self.accept)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        for w in (add, to_eq, to_cons, rem):
            row.addWidget(w)
        row.addStretch(1)
        row.addWidget(ok)
        row.addWidget(cancel)
        lay.addWidget(self._count)
        lay.addLayout(row)
        self._update_count()

    def _selected_rows(self) -> list[int]:
        return sorted({i.row() for i in self._table.selectedIndexes()})

    def _apply_filter(self, text: str) -> None:
        q = text.strip().lower()
        for r in range(self._table.rowCount()):
            hit = not q or any(q in (self._table.item(r, c).text().lower() if self._table.item(r, c) else "")
                               for c in (0, 2))
            self._table.setRowHidden(r, not hit)

    def _update_count(self) -> None:
        eq = sum(1 for r in range(self._table.rowCount()) if self._table.item(r, 1).text() == _types.EQUIPMENT)
        self._count.setText(f"{eq} Equipment · {self._table.rowCount() - eq} Consumable")

    def _set_selected(self, kind: str) -> None:
        for r in self._selected_rows():
            self._table.item(r, 1).setText(kind)
            self._table.item(r, 3).setText("your decision")
        self._update_count()

    def _add(self) -> None:
        text, ok = QInputDialog.getText(self, "Add Stock Codes", "Stock Code(s), separated by spaces or commas:")
        if not ok or not text.strip():
            return
        existing = {self._table.item(r, 0).text(): r for r in range(self._table.rowCount())}
        for code in [c.strip().upper() for c in text.replace(",", " ").split() if c.strip()]:
            if code in existing:
                continue
            r = self._table.rowCount()
            self._table.insertRow(r)
            for c, v in enumerate((code, _types.CONSUMABLE, "", "new — set its type")):
                self._table.setItem(r, c, QTableWidgetItem(v))
            existing[code] = r
        self._update_count()

    def _remove(self) -> None:
        for r in reversed(self._selected_rows()):
            self._table.removeRow(r)
        self._update_count()

    def result_types(self) -> dict:
        eq, cons, conf = set(), set(), dict(self._confirmed)
        for r in range(self._table.rowCount()):
            code, kind = self._table.item(r, 0).text(), self._table.item(r, 1).text()
            (eq if kind == _types.EQUIPMENT else cons).add(code)
            if self._table.item(r, 3).text() in ("your decision", "new — set its type") or (
                    self._orig_kind.get(code) not in (None, kind)):
                conf[code] = kind                       # the user changed it: a decision, not asked again
        kept = eq | cons
        return {"equipment": eq, "consumable": cons,
                "confirmed": {k: v for k, v in conf.items() if k in kept}}


class SettingsDialog(QDialog):
    """The Settings window opened by the gear button: the same content as
    SettingsTab, in an ordinary (non-modal) window, so the rest of the app
    stays usable while it is open."""

    def __init__(self, ctr_gen, parent=None, tracker=None):
        super().__init__(parent)
        self.setWindowTitle("Settings")
        self.setModal(False)
        self.resize(640, 560)
        self.tab = SettingsTab(ctr_gen, tracker=tracker)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setWidget(self.tab)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.addWidget(scroll)

    def open_window(self) -> None:
        self.tab.refresh()
        self.show()
        self.raise_()
        self.activateWindow()


class _CurrencyListWorker(QThread):
    """Downloads CBAR's list of currencies off the main thread."""
    done  = Signal(list)
    error = Signal(str)

    def run(self):
        try:
            self.done.emit(_cbar.fetch_available())
        except Exception as exc:                      # network down, CBAR format changed …
            self.error.emit(str(exc))


class _NetworkCheckWorker(QThread):
    """Runs the Google connection check off the main thread (a blocked host can take its 10 s timeout)."""
    progress = Signal(str)
    done = Signal(object)                 # the common.network_check.Report

    def __init__(self, net_factory, parent=None):
        super().__init__(parent)
        self._net_factory = net_factory

    def run(self):
        self.done.emit(_net.run_checks(self._net_factory(), self.progress.emit))


class SettingsTab(QWidget):
    # (key, title, kind, hint): the files / folders the app remembers besides SAGE, output and statistics. A key of the
    # CTR Generator tab's boxes (window.CTRGeneratorWidget._path_edits) or "tracker" (the CTR Tracker tab's workbook).
    _REMEMBERED = [
        ("azn_template", "AZN CTR template", "file", "The AZN template the CTR Generator fills."),
        ("usd_template", "USD CTR template", "file", "The USD template the CTR Generator fills."),
        ("azn_pricebook", "AZN pricebook", "file", "The AZN pricebook the CTR Generator prices from."),
        ("usd_pricebook", "USD pricebook", "file", "The USD pricebook the CTR Generator prices from."),
        ("combined_db", "Combined DB", "file", "The Combined DB file the CTR Request is read from."),
        ("word_proposal_templates", "Word proposal templates folder", "dir", "The folder of the Word proposal templates."),
        ("tracker", "CTR Tracker workbook", "file", "The tracker file of the CTR Tracker tab; the MR vs CTR PO check reads it too."),
    ]
    keywords_changed = Signal()           # the Column keywords (words or rows) were saved, merged, imported, reset or restored

    def __init__(self, ctr_gen, parent=None, tracker=None):
        super().__init__(parent)
        self._gen = ctr_gen
        self._tracker = tracker                      # the CTR Tracker tab (its workbook path), None in tests
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(12)

        intro = QLabel("What the app remembers between runs. Changes here take effect at once.")
        intro.setStyleSheet(_MUTED)
        lay.addWidget(intro)

        # ── Folders and files ────────────────────────────────────────────────
        grp = QGroupBox("Files and folders")
        g = QVBoxLayout(grp)
        self._sage_edit = self._path_row(
            g, "SAGE Export", "The SAGE export used by the CTR Generator and the MR vs CTR statistics "
            "(shared by both tabs).", self._pick_sage, None)
        self._out_edit = self._path_row(
            g, "Default output folder", "Where the CTR Generator saves the generated CTRs.",
            self._pick_output, None)
        self._stats_edit = self._path_row(
            g, "Statistics save folder", "Where “Save statistics (Excel)” saves. It is shown before every "
            "save, so you can still change it there.", self._pick_stats, self._forget_stats,
            clear_text="Forget")
        # every other file / folder the app remembers (the boxes of the CTR Generator tab and the CTR Tracker tab)
        self._remembered: dict[str, QLineEdit] = {}
        for key, title, kind, hint in self._REMEMBERED:
            self._remembered[key] = self._path_row(
                g, title, hint, lambda _=False, k=key, t=title, kd=kind: self._pick_remembered(k, t, kd),
                lambda k=key: self._clear_remembered(k), clear_text="Clear")
        self._last_dirs_edit = self._path_row(
            g, "Last-used folders", "The folder each file window opens in (the MR vs CTR file pickers, MR lookup, "
            "pricebooks, purchase orders, keywords, renames …).", self._show_last_dirs, self._forget_last_dirs,
            clear_text="Forget all")
        self._last_dirs_edit.setPlaceholderText("(none remembered)")
        lay.addWidget(grp)

        # ── Saved lists ──────────────────────────────────────────────────────
        grp2 = QGroupBox("Saved lists")
        g2 = QVBoxLayout(grp2)
        self._counts: dict[str, QLabel] = {}
        self._restore_btns: dict[str, QPushButton] = {}
        self._saved_row(g2, "aliases", "Match By aliases",
                        "What a requested description was matched to.",
                        lambda: self._gen.open_alias_manager(), self._reset_aliases,
                        lambda: self._restore("Match By aliases", _aliases._ALIASES_PATH))
        self._saved_row(g2, "renames", "Description renames",
                        "The display text taught per category and Stock Code.",
                        lambda: self._gen.open_alias_manager(), self._reset_renames,
                        lambda: self._restore("Description renames", _renames._DESC_RENAMES_PATH))
        self._saved_row(g2, "presets", "CTR presets",
                        "Saved header details (client, location, scope, …) — managed in the CTR Generator tab.",
                        None, self._reset_presets,
                        lambda: self._restore("CTR presets", _presets._PRESETS_PATH))
        self._saved_row(g2, "choices", "Rechargeability choices",
                        "Which source (document or SAGE) is right for a Stock Code whose rechargeability "
                        "differs. Made in the Disparities list of the statistics, or edited here.",
                        self._edit_choices, self._reset_choices,
                        lambda: self._restore("Rechargeability choices", _choices._CHOICES_PATH),
                        open_text="Edit…")
        self._saved_row(g2, "companies", "Tracker company codes",
                        "Companies whose CTRs always get one Project Code in the CTR Tracker, whatever the Location "
                        "(for example Turan Drilling). Stored in your template_config.json; Restore brings back an "
                        "earlier copy of that file.",
                        self._edit_companies, self._reset_companies,
                        lambda: self._restore("Template config", _config._CONFIG_PATH),
                        open_text="Edit…")
        self._saved_row(g2, "po_companies", "PO company short names",
                        "How a purchase order's company is written in the CTR Tracker's Company column (for example "
                        "BP EXPLORATION (CASPIAN SEA) → BPCS). Stored in your template_config.json; Restore brings back "
                        "an earlier copy of that file.",
                        self._edit_po_companies, self._reset_po_companies,
                        lambda: self._restore("Template config", _config._CONFIG_PATH),
                        open_text="Edit…")
        self._saved_row(g2, "types", "Stock Code types",
                        "Which Stock Codes are Equipment and which are Consumables (used by Document price in the "
                        "MR vs CTR tab). Ships with the app; Merge adds the shipped codes you do not have yet, "
                        "Reset replaces your list with the shipped one.",
                        self._edit_types, self._reset_types,
                        lambda: self._restore("Stock Code types", _types._TYPES_PATH),
                        open_text="Edit…",
                        more=("More ▾", [
                            ("Merge shipped…", self._merge_types,
                             "Add the codes of the list that shipped with this version that your list lacks. "
                             "Your own entries and decisions are kept."),
                            ("Undo my entries…", self._undo_types,
                             "Remove the codes you added and the decisions you made, keep the shipped codes."),
                        ]))
        self._saved_row(g2, "keywords", "Column keywords",
                        "Which header spellings mean which column (Quantity, Rate, Stock Code …) in an MR or CTR file, "
                        "and the rows the headers are on. They only help the app FIND a column; it keeps its standard "
                        "names. Ships with the app; Merge adds the shipped words you do not have yet, Undo my entries "
                        "removes the words you added, Reset replaces everything with the shipped lists.",
                        self._edit_keywords, self._reset_keywords,
                        lambda: self._restore("Column keywords", _kw._KEYWORDS_PATH),
                        open_text="Edit…",
                        more=("More ▾", [
                            ("Merge shipped…", self._merge_keywords,
                             "Add the shipped words your list lacks. Your own words and header rows are kept."),
                            ("Undo my entries…", self._undo_keywords,
                             "Remove the words you added; the shipped words stay."),
                            ("Import…", self._import_keywords,
                             "Replace the list with one from a file (checked first; a backup is made)."),
                            ("Export…", self._export_keywords, "Write the list to a file."),
                        ]))
        self._saved_row(g2, "config", "Template config",
                        "The template layout positions, the Word proposal defaults (customer, signer, Hotbed rate …) and the "
                        "transport rates (template_config.json). Your copy in the data folder is what the app reads — "
                        "in the installed program too. A file with a JSON error is ignored (the shipped one is used). "
                        "Template positions apply at the next start; the Hotbed's “Reload standard” button re-reads the "
                        "Word proposal values at once. Merge shipped lists what differs from the shipped file and takes the settings you tick "
                        "(new ones are ticked; a value you changed is not, and a warning comes before it is replaced); "
                        "Reset replaces your whole copy with the shipped file.",
                        self._open_config, self._reset_config,
                        lambda: self._restore("Template config", _config._CONFIG_PATH),
                        open_text="Open file",
                        more=("More ▾", [
                            ("Merge shipped…", self._merge_config,
                             "Choose which settings to take from the shipped file: new ones, and (after a warning) different ones."),
                            ("Open folder", self._open_config_folder, "Open the data folder that holds your copy."),
                        ]))
        lay.addWidget(grp2)

        # ── Statistics defaults ──────────────────────────────────────────────
        grp3 = QGroupBox("Statistics defaults")
        g3 = QVBoxLayout(grp3)
        mode_row = QHBoxLayout()
        mode_row.addWidget(QLabel("Show first"))
        self._mode_combo = QComboBox()
        self._mode_combo.addItem("Document costs (SAGE expected cost)", _sv.MODE_COST)
        self._mode_combo.addItem("Document price (what the documents bill)", _sv.MODE_PRICE)
        self._mode_combo.currentIndexChanged.connect(lambda _=0: self._save_defaults())
        mode_row.addWidget(self._mode_combo, 1)
        g3.addLayout(mode_row)
        self._scaffold_chk = QCheckBox("Include scaffold in Document price")
        self._scaffold_chk.toggled.connect(lambda _=False: self._save_defaults())
        g3.addWidget(self._scaffold_chk)
        self._markup_chk = QCheckBox("Include the markup on consumables in Document price (CTR Generator)")
        self._markup_chk.toggled.connect(lambda _=False: self._save_defaults())
        g3.addWidget(self._markup_chk)
        hint = QLabel("These are the starting positions of the toggles in the statistics (the MR vs CTR "
                      "tab and the CTR Generator); you can still change them there at any time.")
        hint.setStyleSheet(_MUTED)
        hint.setWordWrap(True)
        g3.addWidget(hint)
        lay.addWidget(grp3)

        # ── Generate ─────────────────────────────────────────────────────────
        grp_g = QGroupBox("Generate")
        gg = QVBoxLayout(grp_g)
        self._warn_mp_chk = QCheckBox("Warn when the Manpower table is empty")
        self._warn_mp_chk.setToolTip("On: Generate asks Continue / Cancel when there are no Manpower rows. "
                                     "Off: it generates without asking.")
        self._warn_mp_chk.toggled.connect(
            lambda on: self._gen._settings().setValue(self._gen.KEY_WARN_EMPTY_MANPOWER, bool(on)))
        gg.addWidget(self._warn_mp_chk)
        self._warn_notes_chk = QCheckBox("Remind me to look at the proposal's notes before generating")
        self._warn_notes_chk.setToolTip("On: in Word proposal mode, Generate asks Continue / Cancel while the Notes button is still red. "
                                        "Off: it generates without asking.")
        self._warn_notes_chk.toggled.connect(
            lambda on: self._gen._settings().setValue(self._gen.KEY_WARN_UNSEEN_NOTES, bool(on)))
        gg.addWidget(self._warn_notes_chk)
        lay.addWidget(grp_g)

        # ── CBAR currencies (Word proposal) ──────────────────────────────────
        grp4 = QGroupBox("CBAR currencies (Word proposal)")
        g4 = QVBoxLayout(grp4)
        hint4 = QLabel("The currencies a Word proposal can use. Each one that is ticked gets its own "
                       "rate line (and Reload button) under CBAR rates in the CTR header, and is offered "
                       "in the price cells' currency drop-downs. AZN is always on (rate 1). USD, EUR and GBP are on "
                       "unless you change it.")
        hint4.setStyleSheet(_MUTED)
        hint4.setWordWrap(True)
        g4.addWidget(hint4)
        self._cur_list = QListWidget()
        self._cur_list.setMaximumHeight(150)
        self._cur_list.itemChanged.connect(lambda _i: self._save_currencies())
        g4.addWidget(self._cur_list)
        cur_row = QHBoxLayout()
        self._cur_refresh = QPushButton("Refresh the list from CBAR")
        self._cur_refresh.setToolTip("Download CBAR's current list of currencies, so any of them can be ticked.")
        self._cur_refresh.clicked.connect(self._refresh_currency_list)
        cur_row.addWidget(self._cur_refresh)
        self._cur_note = QLabel("")
        self._cur_note.setStyleSheet(_MUTED)
        cur_row.addWidget(self._cur_note, 1)
        g4.addLayout(cur_row)
        lay.addWidget(grp4)

        # ── Network check (Google) ───────────────────────────────────────────
        grp5 = QGroupBox("Network check (Google)")
        g5 = QVBoxLayout(grp5)
        hint5 = QLabel("Checks whether this laptop can reach the Google servers a Google-Sheets task log would use "
                       "(sign-in, the Sheets API, docs.google.com) and whether the company inspects HTTPS. It sends "
                       "no key, no sign-in and no data, and changes nothing. If something fails, show the report to IT.")
        hint5.setStyleSheet(_MUTED)
        hint5.setWordWrap(True)
        g5.addWidget(hint5)
        net_row = QHBoxLayout()
        self._net_btn = QPushButton("Check Google connection")
        self._net_btn.clicked.connect(self._run_network_check)
        net_row.addWidget(self._net_btn)
        self._net_note = QLabel("")
        self._net_note.setStyleSheet(_MUTED)
        net_row.addWidget(self._net_note, 1)
        self._net_copy = QPushButton("Copy")
        self._net_copy.clicked.connect(self._copy_network_report)
        self._net_save = QPushButton("Save report…")
        self._net_save.clicked.connect(self._save_network_report)
        for b in (self._net_copy, self._net_save):
            b.setVisible(False)
            net_row.addWidget(b)
        g5.addLayout(net_row)
        self._net_out = QPlainTextEdit()
        self._net_out.setReadOnly(True)
        self._net_out.setMaximumHeight(170)
        self._net_out.setStyleSheet("font-family: Consolas, 'Courier New', monospace; font-size: 11px;")
        self._net_out.setVisible(False)                 # stays hidden until the first run: no taller window
        g5.addWidget(self._net_out)
        self._net_report = ""
        self._net_factory = _net.Net                    # a test puts a fake network here
        lay.addWidget(grp5)

        self._where = QLabel()
        self._where.setStyleSheet(_MUTED)
        self._where.setWordWrap(True)
        lay.addWidget(self._where)
        lay.addStretch(1)

        self._gen.sage_path_changed.connect(lambda _p: self.refresh())
        self.refresh()

    # ── building blocks ──────────────────────────────────────────────────────

    def _path_row(self, parent_layout, title, hint, change_fn, clear_fn, clear_text="Clear"):
        top = QLabel(title)
        parent_layout.addWidget(top)
        row = QHBoxLayout()
        edit = QLineEdit()
        edit.setReadOnly(True)
        edit.setPlaceholderText("(not set)")
        change = QPushButton("Change…")
        change.clicked.connect(change_fn)
        row.addWidget(edit, 1)
        row.addWidget(change)
        if clear_fn is not None:
            clear = QPushButton(clear_text)
            clear.clicked.connect(clear_fn)
            row.addWidget(clear)
        parent_layout.addLayout(row)
        note = QLabel(hint)
        note.setStyleSheet(_MUTED)
        note.setWordWrap(True)
        parent_layout.addWidget(note)
        return edit

    def _saved_row(self, parent_layout, key, title, hint, open_fn, reset_fn, restore_fn,
                   open_text="Open manager", extra=None, extras=None, more=None):
        row = QHBoxLayout()
        label = QLabel(title)
        label.setMinimumWidth(170)
        count = QLabel("")
        self._counts[key] = count
        row.addWidget(label)
        row.addWidget(count, 1)
        if open_fn is not None:
            b = QPushButton(open_text)
            b.clicked.connect(open_fn)
            row.addWidget(b)
        for ex in ([extra] if extra is not None else []) + list(extras or []):
            x = QPushButton(ex[0])
            x.setToolTip(ex[2])
            x.clicked.connect(ex[1])
            row.addWidget(x)
        if more is not None:                      # the less used buttons behind one: (text, [(label, fn, tip), …])
            mb = QToolButton()
            mb.setText(more[0])
            mb.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
            menu = QMenu(mb)
            for label, fn, tip in more[1]:
                act = menu.addAction(label)
                act.setToolTip(tip)
                act.triggered.connect(lambda _=False, f=fn: f())
            mb.setMenu(menu)
            row.addWidget(mb)
        r = QPushButton("Reset…")
        r.clicked.connect(reset_fn)
        row.addWidget(r)
        rs = QPushButton("Restore…")
        rs.clicked.connect(restore_fn)
        self._restore_btns[key] = rs
        row.addWidget(rs)
        parent_layout.addLayout(row)
        note = QLabel(hint)
        note.setStyleSheet(_MUTED)
        note.setWordWrap(True)
        parent_layout.addWidget(note)

    # ── showing the current values ───────────────────────────────────────────

    def refresh(self) -> None:
        self._sage_edit.setText(self._gen.sage_path())
        self._out_edit.setText(self._gen.output_dir())
        self._stats_edit.setText(self._gen.stats_save_dir())
        for key, edit in self._remembered.items():
            edit.setText(self._remembered_text(key))
        n = len(_last_dir.all_dirs())
        self._last_dirs_edit.setText(f"{n} folder(s) remembered" if n else "")
        c = self._gen.saved_data_counts()
        self._counts["aliases"].setText(f"{c['aliases']} saved")
        self._counts["renames"].setText(f"{c['renames']} saved")
        self._counts["presets"].setText(f"{c['presets']} saved")
        self._counts["choices"].setText(f"{c.get('choices', 0)} saved")
        self._counts["companies"].setText(f"{len(_config.CFG.get('ctr_tracker_companies', {}))} companies")
        self._counts["po_companies"].setText(f"{len(_config.CFG.get('ctr_tracker_po_companies', {}))} companies")
        t = _types.current_types()
        self._counts["types"].setText(
            f"{len(t['equipment'])} equipment · {len(t['consumable'])} consumable"
            + ("" if _types.shipped_available() else " · (no shipped list found)"))
        kw = _kw.current()
        n_own = len(_kw.own_entries(kw))
        self._counts["keywords"].setText(
            f"{sum(len(w) for side in _kw.SIDES for w in kw[side].values())} words"
            + (f" · {n_own} yours" if n_own else "") + (f" · {_kw.new_shipped_words(kw)} new shipped word(s) to merge"
                                                         if _kw.new_shipped_words(kw) else ""))
        err = _config.check_user_config()
        changed, missing = _config.differs_from_shipped()
        self._counts["config"].setText(
            f"⚠ cannot be read ({err}) — the shipped file is used" if err else
            ("same as the shipped file" if not (changed or missing) else
             f"{changed} value(s) differ from the shipped file"
             + (f" · {missing} new shipped value(s) to merge" if missing else "")))
        d = _sv.stats_defaults()
        for w, setter in ((self._mode_combo, lambda: self._mode_combo.setCurrentIndex(
                               max(0, self._mode_combo.findData(d["mode"])))),
                          (self._scaffold_chk, lambda: self._scaffold_chk.setChecked(d["scaffold"])),
                          (self._markup_chk, lambda: self._markup_chk.setChecked(d["markup"]))):
            w.blockSignals(True)
            setter()
            w.blockSignals(False)
        self._warn_mp_chk.blockSignals(True)
        self._warn_mp_chk.setChecked(getattr(self._gen, "_warn_empty_manpower", lambda: True)())
        self._warn_mp_chk.blockSignals(False)
        self._warn_notes_chk.blockSignals(True)
        self._warn_notes_chk.setChecked(getattr(self._gen, "_warn_unseen_notes", lambda: True)())
        self._warn_notes_chk.blockSignals(False)
        for key, path in (("aliases", _aliases._ALIASES_PATH), ("renames", _renames._DESC_RENAMES_PATH),
                          ("presets", _presets._PRESETS_PATH), ("choices", _choices._CHOICES_PATH),
                          ("types", _types._TYPES_PATH), ("keywords", _kw._KEYWORDS_PATH),
                          ("config", _config._CONFIG_PATH), ("companies", _config._CONFIG_PATH),
                          ("po_companies", _config._CONFIG_PATH)):
            n = len(backups_for(path))
            btn = self._restore_btns[key]
            btn.setEnabled(n > 0)
            btn.setText(f"Restore… ({n})" if n else "Restore…")
            btn.setToolTip(f"{n} backup(s) of this list; choose one to bring back." if n
                           else "No backup yet — one is made whenever this list is reset or restored.")
        self._where.setText(f"Saved lists are stored in: {user_data_dir()}")
        self._fill_currencies()

    # ── CBAR currencies ──────────────────────────────────────────────────────

    def _fill_currencies(self) -> None:
        on = set(_cbar.enabled_currencies())
        self._cur_list.blockSignals(True)
        self._cur_list.clear()
        for code, name in _cbar.available_currencies():
            it = QListWidgetItem(f"{code}  —  {name}" if name else code)
            it.setData(Qt.ItemDataRole.UserRole, code)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            it.setCheckState(Qt.CheckState.Checked if code in on else Qt.CheckState.Unchecked)
            self._cur_list.addItem(it)
        self._cur_list.blockSignals(False)

    def _save_currencies(self) -> None:
        codes = [self._cur_list.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self._cur_list.count())
                 if self._cur_list.item(i).checkState() == Qt.CheckState.Checked]
        _cbar.set_enabled_currencies(codes)
        self._gen.cbar_currencies_changed.emit()

    def _refresh_currency_list(self) -> None:
        self._cur_refresh.setEnabled(False)
        self._cur_note.setText("Fetching…")
        worker = _CurrencyListWorker(self)
        self._cur_worker = worker                     # keep it alive until it finishes

        def _done(items: list):
            self._cur_refresh.setEnabled(True)
            self._cur_note.setText(f"{len(items)} currencies in CBAR's list.")
            self._fill_currencies()

        def _err(msg: str):
            self._cur_refresh.setEnabled(True)
            self._cur_note.setText("")
            QMessageBox.warning(self, "CBAR currencies", f"Could not get CBAR's list:\n\n{msg}")

        worker.done.connect(_done)
        worker.error.connect(_err)
        worker.start()

    # ── network check (Google) ────────────────────────────────────────────────

    def _run_network_check(self) -> None:
        self._net_btn.setEnabled(False)
        self._net_note.setText("Checking …")
        worker = _NetworkCheckWorker(self._net_factory, self)
        self._net_worker = worker                     # keep it alive until it finishes
        worker.progress.connect(self._net_note.setText)
        worker.done.connect(self._network_check_done)
        worker.finished.connect(worker.deleteLater)
        worker.start()

    def _network_check_done(self, rep) -> None:
        self._net_report = _net.format_report(rep)
        self._net_out.setPlainText(self._net_report)
        self._net_out.setVisible(True)
        self._net_copy.setVisible(True)
        self._net_save.setVisible(True)
        self._net_btn.setEnabled(True)
        self._net_note.setText(("✔ " if rep.ok else "✖ ") + rep.verdict)
        self._net_note.setStyleSheet("color: " + ("#2E7D32" if rep.ok else "#C62828") + "; font-size: 11px; font-weight: bold;")
        log.info("Google connection check: %s", "ok" if rep.ok else rep.verdict)

    def _copy_network_report(self) -> None:
        QApplication.clipboard().setText(self._net_report)

    def _save_network_report(self) -> None:
        start = _start_dir("network_report")
        path, _ = QFileDialog.getSaveFileName(
            self, "Save the report", str(Path(start) / "google_connection_report.txt") if start else "google_connection_report.txt",
            "Text (*.txt)")
        if not path:
            return
        try:
            Path(path).write_text(self._net_report, encoding="utf-8")
        except OSError as exc:
            QMessageBox.warning(self, "Save the report", f"The report could not be saved:\n{exc}")
            return
        _remember_dir("network_report", path)

    def showEvent(self, event):          # values may have changed in another tab
        self.refresh()
        super().showEvent(event)

    # ── changing paths ───────────────────────────────────────────────────────

    def _pick_sage(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "SAGE Export", self._gen.sage_path(), "Excel (*.xlsx *.xlsm *.xls)")
        if p:
            self._gen.set_sage_path(p)
            self._gen.save_settings()
            self.refresh()

    def _pick_output(self):
        d = QFileDialog.getExistingDirectory(self, "Default output folder", self._gen.output_dir())
        if d:
            self._gen.set_output_dir(d)
            self._gen.save_settings()
            self.refresh()

    def _pick_stats(self):
        d = QFileDialog.getExistingDirectory(self, "Statistics save folder", self._gen.stats_save_dir())
        if d:
            self._gen.set_stats_save_dir(d)
            self.refresh()

    def _remembered_text(self, key: str) -> str:
        if key == "tracker":
            return self._tracker._tracker_edit.text().strip() if self._tracker is not None else ""
        edits = self._gen._path_edits() if hasattr(self._gen, "_path_edits") else {}      # a stand-in generator has none
        edit = edits.get(key)
        return edit.text().strip() if edit is not None else ""

    def _set_remembered(self, key: str, text: str) -> None:
        if key == "tracker":
            if self._tracker is not None:
                self._tracker._tracker_edit.setText(text)
                self._tracker.save_settings()
            return
        self._gen._unavailable_paths = {k: v for k, v in getattr(self._gen, "_unavailable_paths", {}).items() if k != key}
        self._gen._path_edits()[key].setText(text)
        self._gen.save_settings()

    def _pick_remembered(self, key: str, title: str, kind: str) -> None:
        cur = self._remembered_text(key)
        if kind == "dir":
            p = QFileDialog.getExistingDirectory(self, title, cur)
        else:
            p, _ = QFileDialog.getOpenFileName(self, title, cur or _start_dir("settings"),
                                               "Excel / Word (*.xlsx *.xlsm *.xls *.docx);;All files (*)")
        if p:
            _remember_dir("settings", p)
            self._set_remembered(key, p)
            self.refresh()

    def _clear_remembered(self, key: str) -> None:
        self._set_remembered(key, "")
        self.refresh()

    def _show_last_dirs(self) -> None:
        d = _last_dir.all_dirs()
        QMessageBox.information(self, "Last-used folders", "\n".join(f"{k}:  {v}" for k, v in sorted(d.items()))
                                or "No folder is remembered yet.")

    def _forget_last_dirs(self) -> None:
        _last_dir.forget_all()
        self.refresh()

    def _forget_stats(self):
        self._gen.set_stats_save_dir("")
        self.refresh()

    # ── resetting saved lists ────────────────────────────────────────────────

    def _reset(self, what: str, path: Path, after_note: str) -> None:
        if QMessageBox.question(
                self, f"Reset {what}",
                f"Reset the saved {what}?\n\nThe current file is first copied next to the original "
                f"as “…bak-<date>-<time>…”, so nothing is lost for good.\n{after_note}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(path.parent)
        except OSError as exc:
            log.warning("Reset %s refused: %s", what, exc)
            QMessageBox.warning(self, "Cannot reset", f"{exc}\n\nNothing was changed.")
            return
        try:
            bak = backup_and_remove(path)
            _aliases.load_aliases()          # re-seeds the aliases that ship with the app
            # (no preset ships with the app: after a reset the preset list is empty)
            self._gen.reload_saved_data()
        except OSError as exc:
            log.exception("Reset %s failed", what)
            QMessageBox.critical(self, "Reset failed", str(exc))
            return
        log.info("Reset %s (backup: %s)", what, bak)
        QMessageBox.information(
            self, "Reset", f"{what.capitalize()} reset." + (f"\nBackup: {bak}" if bak else ""))
        self.refresh()

    def _restore(self, what: str, path: Path) -> None:
        backups = backups_for(path)
        if not backups:
            QMessageBox.information(self, "Restore", f"There is no backup of the {what} yet.")
            return
        dlg = _RestoreDialog(self, what, backups)
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        chosen = dlg.chosen()
        dlg.deleteLater()                    # one window per use, not one left behind each time
        if not accepted or chosen is None:
            return
        n = read_entries(chosen)
        if n is None:
            QMessageBox.critical(self, "Restore", f"{chosen.name} cannot be read — nothing was changed.")
            return
        now = read_entries(path) if Path(path).exists() else 0
        if QMessageBox.question(
                self, f"Restore {what}",
                f"Restore the {what} from this backup ({n} entr{'y' if n == 1 else 'ies'})?\n\n"
                f"The list as it is now ({now if now is not None else 'unreadable'} entries) is first "
                "saved as a backup, so this can be undone too.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(Path(path).parent)
            saved = copy_backup(path)
            shutil.copy2(chosen, path)
            self._gen.reload_saved_data()
        except OSError as exc:
            log.exception("Restore %s failed", what)
            QMessageBox.critical(self, "Restore failed", str(exc))
            return
        log.info("Restored %s from %s (previous list saved as %s)", what, chosen, saved)
        QMessageBox.information(self, "Restored", f"{what.capitalize()} restored from {chosen.name}.")
        if Path(path) == Path(_kw._KEYWORDS_PATH):
            self._keywords_done()
        elif Path(path) == Path(_config._CONFIG_PATH):
            self._after_config_change()
        else:
            self.refresh()

    def _reset_aliases(self):
        self._reset("Match By aliases", _aliases._ALIASES_PATH,
                    "They go back to the aliases that ship with the app.")

    def _reset_renames(self):
        self._reset("Description renames", _renames._DESC_RENAMES_PATH,
                    "The list becomes empty.")

    def _save_defaults(self) -> None:
        _sv.save_stats_defaults(self._mode_combo.currentData(), self._scaffold_chk.isChecked(),
                                self._markup_chk.isChecked())
        self._gen.stats_defaults_changed.emit()

    def _edit_choices(self) -> None:
        dlg = _ChoicesDialog(self, _choices.load_choices())
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        entries = dlg.entries() if accepted else None
        dlg.deleteLater()
        if not accepted:
            return
        try:
            check_writable(_choices._CHOICES_PATH.parent)
            copy_backup(_choices._CHOICES_PATH)
            _choices.save_choices(entries)
            self._gen.reload_saved_data()          # both statistics lists take the new choices
        except OSError as exc:
            log.exception("Saving the rechargeability choices failed")
            QMessageBox.critical(self, "Save failed", str(exc))
            return
        self.refresh()

    def _edit_companies(self) -> None:
        dlg = _CompaniesDialog(self, dict(_config.CFG.get("ctr_tracker_companies", {})))
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        entries = dlg.entries() if accepted else None
        dlg.deleteLater()
        if not accepted:
            return
        try:
            check_writable(_config._CONFIG_PATH.parent)
            copy_backup(_config._CONFIG_PATH)
            _config.save_tracker_companies(entries)
        except (OSError, ValueError) as exc:
            log.exception("Saving the tracker company codes failed")
            QMessageBox.critical(self, "Save failed", str(exc))
            return
        self.refresh()

    def _reset_companies(self) -> None:
        if QMessageBox.question(
                self, "Reset company codes",
                "Replace your company list with the one that ships with the app?\n\nYour other template settings are "
                "kept; the current template_config.json is first saved next to it as “…bak-<date>-<time>…”.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(_config._CONFIG_PATH.parent)
            copy_backup(_config._CONFIG_PATH)
            _config.save_tracker_companies(_config.shipped_tracker_companies())
        except (OSError, ValueError) as exc:
            log.exception("Reset of the tracker company codes failed")
            QMessageBox.critical(self, "Reset failed", str(exc))
            return
        self.refresh()

    def _edit_po_companies(self) -> None:
        dlg = _POCompaniesDialog(self, dict(_config.CFG.get("ctr_tracker_po_companies", {})))
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        entries = dlg.entries() if accepted else None
        dlg.deleteLater()
        if not accepted:
            return
        try:
            check_writable(_config._CONFIG_PATH.parent)
            copy_backup(_config._CONFIG_PATH)
            _config.save_po_companies(entries)
        except (OSError, ValueError) as exc:
            log.exception("Saving the PO company short names failed")
            QMessageBox.critical(self, "Save failed", str(exc))
            return
        self.refresh()

    def _reset_po_companies(self) -> None:
        if QMessageBox.question(
                self, "Reset PO company short names",
                "Replace your PO company list with the one that ships with the app?\n\nYour other template settings "
                "are kept; the current template_config.json is first saved next to it as “…bak-<date>-<time>…”.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(_config._CONFIG_PATH.parent)
            copy_backup(_config._CONFIG_PATH)
            _config.save_po_companies(_config.shipped_po_companies())
        except (OSError, ValueError) as exc:
            log.exception("Reset of the PO company short names failed")
            QMessageBox.critical(self, "Reset failed", str(exc))
            return
        self.refresh()

    def _edit_types(self) -> None:
        names = self._gen.sage_names() if hasattr(self._gen, "sage_names") else {}
        dlg = _TypesDialog(self, _types.current_types(), names)
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        result = dlg.result_types() if accepted else None
        dlg.deleteLater()
        if not accepted:
            return
        try:
            check_writable(_types._TYPES_PATH.parent)
            copy_backup(_types._TYPES_PATH)
            _types.save_types(result)
            self._gen.reload_saved_data()
        except OSError as exc:
            log.exception("Saving the Stock Code types failed")
            QMessageBox.critical(self, "Save failed", str(exc))
            return
        self.refresh()

    def _merge_types(self) -> None:
        if not _types.shipped_available():
            QMessageBox.information(self, "Merge shipped list",
                                    "No shipped Stock Code types list was found in this installation.")
            return
        try:
            check_writable(_types._TYPES_PATH.parent)
            copy_backup(_types._TYPES_PATH)
            added = _types.merge_shipped()
            self._gen.reload_saved_data()
        except OSError as exc:
            log.exception("Merging the shipped Stock Code types failed")
            QMessageBox.critical(self, "Merge failed", str(exc))
            return
        QMessageBox.information(self, "Merge shipped list",
                                f"{added} Stock Code(s) added from the shipped list. Your own entries and "
                                "decisions were kept (a backup of the list was made first).")
        self.refresh()

    def _reset_types(self) -> None:
        if not _types.shipped_available():
            QMessageBox.information(self, "Reset Stock Code types",
                                    "No shipped Stock Code types list was found in this installation, so "
                                    "there is nothing to reset to.")
            return
        if QMessageBox.question(
                self, "Reset Stock Code types",
                "Replace your Stock Code types list with the one that shipped with the app?\n\nYour edits and "
                "decisions are lost from the list (the current file is first copied next to the original as "
                "“…bak-<date>-<time>…”).",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(_types._TYPES_PATH.parent)
            copy_backup(_types._TYPES_PATH)
            _types.reset_to_shipped()
            self._gen.reload_saved_data()
        except OSError as exc:
            log.exception("Reset of the Stock Code types failed")
            QMessageBox.critical(self, "Reset failed", str(exc))
            return
        self.refresh()

    # ── Stock Code types: undo my entries ────────────────────────────────────────

    def _undo_types(self) -> None:
        if not _types.shipped_available():
            QMessageBox.information(self, "Undo my entries", "No shipped Stock Code types list was found in this "
                                                             "installation, so there is nothing to keep.")
            return
        mine, ship = _types.current_types(), _types.shipped_types()
        n = _types.my_entries_count(mine, ship)
        if n == 0:
            QMessageBox.information(self, "Undo my entries", "Your list has no entries or decisions of your own: it only "
                                                             "holds what shipped.")
            return
        if QMessageBox.question(
                self, "Undo my entries",
                f"Remove your own changes from the Stock Code types list ({n})?\n\nCodes you added are removed and "
                "decisions you made are undone (a code you moved goes back to where it shipped). Shipped codes stay; "
                "shipped codes you deleted stay deleted (Merge shipped brings them back).\n\nThe current list is first "
                "copied next to the original as “…bak-<date>-<time>…”.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(_types._TYPES_PATH.parent)
            copy_backup(_types._TYPES_PATH)
            _types.undo_my_entries()
            self._gen.reload_saved_data()
        except OSError as exc:
            log.exception("Undo of my Stock Code types failed")
            QMessageBox.critical(self, "Undo failed", str(exc))
            return
        self.refresh()

    # ── Column keywords ──────────────────────────────────────────────────────────

    def _write_keywords(self, what: str, action) -> bool:
        """Back the list up, run `action`, say what failed. True when it worked."""
        try:
            check_writable(_kw._KEYWORDS_PATH.parent)
            copy_backup(_kw._KEYWORDS_PATH)
            action()
        except (OSError, ValueError) as exc:
            log.exception("Column keywords: %s failed", what)
            QMessageBox.critical(self, f"{what} failed", str(exc))
            return False
        return True

    def _keywords_done(self) -> None:
        """The list changed: show it, and tell the main window (it offers to re-read the loaded files)."""
        self.refresh()
        self.keywords_changed.emit()

    def _edit_keywords(self) -> None:
        dlg = KeywordsDialog(self, _kw.current())
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        result = dlg.result_cfg() if accepted else None
        dlg.deleteLater()
        if accepted and self._write_keywords("Save", lambda: _kw.save(result)):
            self._keywords_done()

    def _merge_keywords(self) -> None:
        added = []
        if self._write_keywords("Merge", lambda: added.append(_kw.merge_shipped())):
            QMessageBox.information(self, "Merge shipped words",
                                    f"{added[0]} shipped word(s) added. Your own words, deletions and header rows were "
                                    "kept (a backup of the list was made first).")
            self._keywords_done()

    def _undo_keywords(self) -> None:
        n = len(_kw.own_entries(_kw.current()))
        if n == 0:
            QMessageBox.information(self, "Undo my entries", "You have added no words of your own: the list only holds "
                                                             "shipped words.")
            return
        if QMessageBox.question(
                self, "Undo my entries",
                f"Remove the {n} word(s) you added to the Column keywords?\n\nShipped words stay (also the ones you "
                "deleted stay deleted — Merge shipped brings them back); the header rows are kept. The current list is "
                "first copied next to the original as “…bak-<date>-<time>…”.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        if self._write_keywords("Undo", _kw.undo_my_entries):
            self._keywords_done()

    def _import_keywords(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Import column keywords", _start_dir("keywords"), "JSON (*.json)")
        if not path:
            return
        _remember_dir("keywords", path)
        try:
            cfg = _kw.import_from(Path(path))
        except ValueError as exc:
            QMessageBox.critical(self, "Import refused", f"{Path(path).name} was not read:\n\n{exc}\n\nNothing was changed.")
            return
        errors = [p["text"] for p in _kw.problems(cfg) if p["level"] == "error"]
        if errors:
            QMessageBox.critical(self, "Import refused", "The file has errors:\n\n• " + "\n• ".join(errors) + "\n\nNothing was changed.")
            return
        words = sum(len(w) for side in _kw.SIDES for w in cfg[side].values())
        if QMessageBox.question(
                self, "Import column keywords",
                f"Replace your Column keywords with the ones in {Path(path).name} ({words} words)?\n\nThe current list is "
                "first copied next to the original as “…bak-<date>-<time>…”, so this can be undone with Restore….",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        if self._write_keywords("Import", lambda: _kw.save(cfg)):
            self._keywords_done()

    def _export_keywords(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "Export column keywords", str(Path(_start_dir("keywords")) / "column_keywords.json") if _start_dir("keywords") else "column_keywords.json", "JSON (*.json)")
        if not path:
            return
        _remember_dir("keywords", path)
        try:
            _kw.export_to(Path(path))
        except OSError as exc:
            QMessageBox.critical(self, "Export failed", str(exc))
            return
        QMessageBox.information(self, "Exported", f"Written to {path}.")

    def _reset_keywords(self) -> None:
        if QMessageBox.question(
                self, "Reset Column keywords",
                "Replace the Column keywords (words and header rows) with the shipped ones?\n\nYour own words and "
                "settings are lost from the list (the current file is first copied next to the original as "
                "“…bak-<date>-<time>…”).",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        if self._write_keywords("Reset", _kw.reset_to_shipped):
            self._keywords_done()

    # ── Template config ──────────────────────────────────────────────────────────

    def _open_config(self) -> None:
        _config._seed_user_copy()
        path = _config._CONFIG_PATH
        if not path.exists() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
            QMessageBox.information(self, "Template config", f"Open this file in your editor:\n\n{path}")

    def _open_config_folder(self) -> None:
        folder = _config._CONFIG_PATH.parent
        if not folder.exists() or not QDesktopServices.openUrl(QUrl.fromLocalFile(str(folder))):
            QMessageBox.information(self, "Template config", f"The folder is:\n\n{folder}")

    def _after_config_change(self) -> None:
        for reload in (_config.reload_word_proposal_config, _config.reload_tracker_companies, _config.reload_po_companies):
            try:
                reload()                 # the Word proposal values and the company codes apply at once; the template positions at the next start
            except ValueError:
                pass
        self.refresh()

    def _merge_config(self) -> None:
        try:
            check_writable(_config._CONFIG_PATH.parent)
            _config._seed_user_copy()
            diffs = _config.config_differences()
        except (OSError, ValueError) as exc:
            log.exception("Reading the template config differences failed")
            QMessageBox.critical(self, "Merge failed", str(exc))
            return
        if not diffs:
            QMessageBox.information(self, "Merge shipped settings", "Your copy has every shipped setting, with the same values.")
            return
        dlg = _ConfigMergeDialog(self, diffs)
        accepted = dlg.exec() == QDialog.DialogCode.Accepted
        chosen = dlg.chosen() if accepted else []
        dlg.deleteLater()
        if not chosen:
            return
        replaced = [d for d in chosen if d["kind"] == "changed"]
        if replaced:                              # values your copy has changed (maybe your own): ask before replacing
            shown = "\n".join(f"• {' › '.join(str(k) for k in d['path'])}:  {_ConfigMergeDialog._show(d['mine'])}  →  "
                              f"{_ConfigMergeDialog._show(d['shipped'])}" for d in replaced[:12])
            if len(replaced) > 12:
                shown += f"\n… and {len(replaced) - 12} more"
            if QMessageBox.warning(
                    self, "Replace your values?",
                    f"{len(replaced)} value(s) in your copy differ from the shipped file and will be REPLACED — they may be "
                    f"settings you made yourself:\n\n{shown}\n\nYour copy is first saved as a backup; Restore… on this row "
                    "brings it back.",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                    QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
                return
        added = []
        try:
            copy_backup(_config._CONFIG_PATH)
            added.append(_config.merge_shipped_config([d["path"] for d in chosen]))
        except (OSError, ValueError) as exc:
            log.exception("Merging the shipped template config failed")
            QMessageBox.critical(self, "Merge failed", str(exc))
            return
        QMessageBox.information(self, "Merge shipped settings",
                                f"{added[0]} setting(s) taken from the shipped file"
                                + (f", {len(replaced)} of them replacing a value of yours" if replaced else "")
                                + ". A backup of your copy was made first (Restore… brings it back).")
        self._after_config_change()

    def _reset_config(self) -> None:
        if QMessageBox.question(
                self, "Reset template config",
                "Replace your template_config.json with the shipped one?\n\nYour edits are lost from the file (the current "
                "copy is first saved next to it as “…bak-<date>-<time>…”; template positions apply at the next start).",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel) != QMessageBox.StandardButton.Yes:
            return
        try:
            check_writable(_config._CONFIG_PATH.parent)
            copy_backup(_config._CONFIG_PATH)
            _config.reset_to_shipped_config()
        except OSError as exc:
            log.exception("Reset of the template config failed")
            QMessageBox.critical(self, "Reset failed", str(exc))
            return
        self._after_config_change()

    def _reset_choices(self):
        self._reset("rechargeability choices", _choices._CHOICES_PATH,
                    "The list becomes empty: every disparity will need a choice again.")

    def _reset_presets(self):
        self._reset("CTR presets", _presets._PRESETS_PATH,
                    "The list becomes empty (no preset ships with the app).")
