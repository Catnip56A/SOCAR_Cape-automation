"""
ctr_tools/tracker_window.py

CTR Tracker tab for the SOCAR Cape desktop app.

Workflow:
  1. Pick the CTR Tracker workbook (.xlsm) once — remembered across runs.
  2. For each CTR (up to 10): browse to its generated output file, "Load
     Fields" reads client / CTR number / date / revision / description /
     value / currency straight off it (see ctr_tools.tracker). The
     Location dropdown auto-selects when the file's site text (cell B4)
     matches a configured site name, filling Project Code and the
     tracker's Onshore/Offshore/Georgia bucket — otherwise it's picked by
     hand. Every field stays editable before "Add to Batch".
  3. "Write to Tracker" writes each CTR into the existing tracker row
     whose CTR number column already contains its base number (currency
     suffix stripped — a human pre-creates that row by hand; this never
     creates or shifts rows). A CTR with no matching, still-empty row is
     skipped with a warning shown after the write. Optionally writes a
     timestamped backup of the workbook next to it first. The write runs
     on a background thread (see _WriteWorker) using the fast raw-XML
     patch in ctr_tools.tracker_fast — only the target sheet is
     touched, everything else in the .xlsm is copied byte-for-byte.
"""

from __future__ import annotations

import logging
from pathlib import Path
from dataclasses import replace
from datetime import date as _date

from PySide6.QtCore import QSettings, QThread, QTimer, Qt, Signal
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QButtonGroup, QCheckBox, QComboBox, QDialog, QGroupBox, QHBoxLayout, QLabel,
    QLineEdit, QMessageBox, QProgressDialog, QPushButton, QRadioButton,
    QScrollArea, QTableWidgetItem, QVBoxLayout, QWidget,
)

from ctr_tools import config as _config
from ctr_tools.tracker import (
    CTREntry, extract_ctr_data, job_type_options,
    location_options, looks_like_location_client, match_site, project_code_for,
)
from ctr_tools.tracker_fast import IN_BATCH_CONFLICT_MARKER, find_older_revisions, write_entries_fast
from ctr_tools.po import ctr_base
from ctr_tools.mr_lookup_view import MRLookupWidget
from ctr_tools.po_view import POSectionWidget, install_delete_key
from ctr_tools.tasks import TASKS
from ctr_tools.window import _file_picker_row, _group_css, _highlight_row, _make_table, _ro_item

log = logging.getLogger(__name__)

PRIMARY = "#1976D2"
MUTED   = "#757575"
BORDER  = "#E0E0E0"

_MAX_BATCH = 10
_RETRY_COUNTDOWN_SECONDS = 3

_BATCH_HEADERS = [
    "Client", "CTR Number", "Date", "Location", "Project Code",
    "Job Type", "Description", "Value", "Currency", "Revision", "",
]
_BC_CLIENT, _BC_CTR_NO, _BC_DATE, _BC_LOCATION, _BC_PROJECT, \
    _BC_JOB_TYPE, _BC_DESC, _BC_VALUE, _BC_CURRENCY, _BC_REVISION, \
    _BC_REMOVE = range(11)


def _value_text(value) -> str:
    """A CTR value as text, without losing digits ("{:g}" keeps only 6 significant ones, which turned
    13619.76 into 13619.8) and without float noise (13619.759999999998 -> 13619.76)."""
    if value is None:
        return ""
    return format(round(float(value), 6), "f").rstrip("0").rstrip(".")


# ─────────────────────────────────────────────────────────────────────────────
# Background write worker
# ─────────────────────────────────────────────────────────────────────────────

class _WriteWorker(QThread):
    """Runs write_entries_fast() off the UI thread. It patches only the
    target sheet's raw XML and copies every other part of the .xlsm
    untouched (see tracker_fast.py), instead of round-tripping the whole
    workbook through openpyxl — ~3s instead of ~11s on the real tracker
    file, and it also stops openpyxl's data-validation/drawing/print-
    settings/calc-chain stripping on every save."""
    finished_ok = Signal(list, list, object, list)   # written[(idx, ctr_number, row)], skipped[(idx, ctr_number, reason)], backup_path | None, notes[str]
    error       = Signal(str)

    def __init__(self, tracker_path: str, entries: list[CTREntry], make_backup: bool,
                 parent=None, replace_rows: dict[int, int] | None = None):
        super().__init__(parent)
        self._tracker_path = tracker_path
        self._entries = entries
        self._make_backup = make_backup
        self._replace_rows = replace_rows or {}
        # One atomic task (a half-saved tracker is the worst outcome), so it
        # is shown in the Inspector but offers no "stop".
        self.job = TASKS.begin_job(
            "Write batch to CTR Tracker", [f"Write {len(entries)} CTR(s)"], stoppable=False)

    def run(self):
        self.job.start(0)
        try:
            written, skipped, backup_path, notes = write_entries_fast(
                self._tracker_path, self._entries, make_backup=self._make_backup,
                replace_rows=self._replace_rows,
            )
        except Exception as exc:
            log.exception("CTR Tracker write failed")
            self.job.failed(0, str(exc))
            self.job.finish()
            self.error.emit(str(exc))
            return
        self.job.done(0)
        self.job.finish()
        self.finished_ok.emit(written, skipped, backup_path, notes)


class _RevisionChoiceDialog(QDialog):
    """A CTR that is a new revision of one the tracker already has: replace one of the older rows, or give it a row of
    its own. choice() is the row to replace, or None for a new row."""

    def __init__(self, parent, entry: CTREntry, candidates: list[dict], allow_new: bool, backup_on: bool):
        super().__init__(parent)
        self.setWindowTitle("Older revision already in the tracker")
        self.setMinimumWidth(680)
        lay = QVBoxLayout(self)
        lay.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinimumSize)      # tall enough for the wrapped red text
        rev = entry.revision or "blank"
        head = QLabel(f"<b>{entry.ctr_number}</b> ({entry.currency or 'no currency'}) is revision <b>{rev}</b>. "
                      f"The tracker already has {'an older revision' if len(candidates) == 1 else 'older revisions'} of it:")
        head.setWordWrap(True)
        lay.addWidget(head)
        self._group = QButtonGroup(self)
        self._rows: list[int | None] = []
        if allow_new:
            self._add(lay, "Create a new row (keep every older revision)", None, checked=True)
        for i, d in enumerate(candidates):
            text = (f"Replace row {d['row']} — revision {d['revision'] or 'blank'}"
                    + (f" · {d['date']}" if d["date"] else "") + (f" · {d['value']}" if d["value"] else "")
                    + (f" · {d['description'][:45]}{'…' if len(d['description']) > 45 else ''}" if d["description"] else ""))
            self._add(lay, text, d["row"], checked=(not allow_new and i == 0))
            if not d["order_ok"]:
                warn = QLabel("      ⚠ the rows of this CTR would no longer be in ascending revision order")
                warn.setStyleSheet("color: #C62828; font-size: 11px;")
                lay.addWidget(warn)
        red = ("Replacing erases that row's old figures and revision — they remain only in the backup copy."
               if backup_on else
               "The backup is switched OFF: replacing erases that row's old figures and revision for good.")
        note = QLabel(red)
        note.setWordWrap(True)
        note.setStyleSheet("color: #C62828; font-weight: bold;")
        lay.addWidget(note)
        buttons = QHBoxLayout()
        buttons.addStretch(1)
        ok = QPushButton("Continue")
        ok.setDefault(True)
        ok.clicked.connect(self.accept)
        cancel = QPushButton("Cancel the write")
        cancel.clicked.connect(self.reject)
        buttons.addWidget(ok)
        buttons.addWidget(cancel)
        lay.addLayout(buttons)
        self.adjustSize()

    def _add(self, lay, text: str, row, checked: bool) -> None:
        btn = QRadioButton(text)
        btn.setChecked(checked)
        self._group.addButton(btn, len(self._rows))
        self._rows.append(row)
        lay.addWidget(btn)

    def choice(self) -> int | None:
        i = self._group.checkedId()
        return self._rows[i] if 0 <= i < len(self._rows) else None


# Older-revision handling (the combo next to the backup box): remembered as these values.
_OLDER_MODES = (("Ask me", "ask"), ("Always replace it", "replace"), ("Always create a new row", "new"))


class _ExtractWorker(QThread):
    """Runs extract_ctr_data() off the UI thread — it opens the CTR workbook
    twice through openpyxl, which blocks the window for up to a couple of
    seconds on a large file."""
    finished_ok = Signal(object)   # CTREntry
    error       = Signal(str)

    def __init__(self, path: str, parent=None):
        super().__init__(parent)
        self._path = path
        self.job = TASKS.begin_job("Load fields from CTR file", ["Read CTR file"], stoppable=False)

    def run(self):
        self.job.start(0)
        try:
            entry = extract_ctr_data(self._path)
        except Exception as exc:
            log.exception("Failed to read CTR file %s", self._path)
            self.job.failed(0, str(exc))
            self.job.finish()
            self.error.emit(str(exc))
            return
        self.job.done(0)
        self.job.finish()
        self.finished_ok.emit(entry)


def _hdr_row(label: str, widget: QWidget) -> QHBoxLayout:
    row = QHBoxLayout()
    row.setSpacing(6)
    lbl = QLabel(label)
    lbl.setFixedWidth(110)
    lbl.setStyleSheet(f"color: {MUTED}; font-size: 11px;")
    row.addWidget(lbl)
    row.addWidget(widget)
    return row


class CTRTrackerWidget(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._batch: list[CTREntry] = []
        self._current_entry: CTREntry | None = None
        self._locations = location_options()
        self._auto_project_code = ""        # the Project Code the form filled in by itself (to tell it from one typed by hand)
        self._bp_asked_for = ""             # the Client text the "add to the BP list?" question was last asked for
        self._workers: list[_WriteWorker] = []
        self._retry_tick_timer = QTimer(self)
        self._retry_tick_timer.setInterval(1000)
        self._retry_tick_timer.timeout.connect(self._on_retry_tick)
        self._retry_seconds_left = 0
        self._retry_round = 0
        self._retry_conflict_ctrs: list[str] = []
        self._build_ui()

    # ── UI construction ─────────────────────────────────────────────────────

    def _build_ui(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(10, 8, 10, 8)
        outer.setSpacing(0)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(scroll.Shape.NoFrame)
        content = QWidget()
        cl = QVBoxLayout(content)
        cl.setSpacing(12)
        cl.setContentsMargins(4, 4, 4, 4)
        scroll.setWidget(content)
        outer.addWidget(scroll)

        self._build_workbook_section(cl)
        self._build_add_section(cl)
        self._build_batch_section(cl)
        self._po_section = POSectionWidget(
            lambda: self._tracker_edit.text(), self._backup_check.isChecked, self._po_ctr_files)
        self._tracker_edit.textChanged.connect(lambda _=None: self._po_section.tracker_path_changed())
        cl.addWidget(self._po_section)
        self._mr_lookup = MRLookupWidget(lambda: self._tracker_edit.text())
        cl.addWidget(self._mr_lookup)

        cl.addStretch()

    def _build_workbook_section(self, parent_layout: QVBoxLayout):
        grp = QGroupBox("Tracker Workbook")
        grp.setStyleSheet(_group_css(PRIMARY))
        gl = QVBoxLayout(grp)
        row, self._tracker_edit = _file_picker_row(
            "CTR Tracker File", "Excel Macro-Enabled (*.xlsm);;Excel (*.xlsx)"
        )
        self._tracker_edit.textChanged.connect(self._refresh_batch_state)
        gl.addLayout(row)
        info = QLabel(
            "Each CTR is written into the existing row whose CTR number "
            "column already contains its number (e.g. \"CTR-26-217\", "
            "currency suffix not included — pre-create that row by hand "
            "first; Client/Location/Project Code may already be filled "
            "in, that's fine). A CTR with no matching row still empty in "
            "Date/Description/Value/Currency/Revision is skipped with a "
            "warning instead of guessing where it goes. Also skipped if the "
            "CTR's own Onshore/Offshore labor section doesn't match the "
            "selected Location — nothing is written until that's resolved. "
            "Where available, cost-breakdown totals (Labor, Equipment, "
            "Consumables, Customs & Transportation, 3rd Party) are also "
            "filled in from the CTR's summary section."
        )
        info.setWordWrap(True)
        info.setStyleSheet(f"color: {MUTED}; font-size: 11px;")
        gl.addWidget(info)

        self._backup_check = QCheckBox("Save a timestamped backup copy before writing")
        # Defaults on: a write can fall back to live Excel automation
        # (tracker_xlwings.py) to insert a row when no spare one is
        # available, and that path has no real-Excel verification behind
        # it — a backup is the only safety net against it corrupting the
        # shared tracker file.
        self._backup_check.setChecked(True)
        self._backup_check.setStyleSheet("font-size: 11px;")
        backup_row = QHBoxLayout()
        backup_row.addWidget(self._backup_check)
        backup_row.addStretch(1)
        older_lbl = QLabel("If an older revision is already there:")
        older_lbl.setStyleSheet("font-size: 11px;")
        self._older_combo = QComboBox()
        for label, value in _OLDER_MODES:
            self._older_combo.addItem(label, value)
        self._older_combo.setToolTip(
            "A CTR that is a NEW revision of one the tracker already has (same CTR number and currency):\n"
            "• Ask me — choose each time: a new row, or replace one of the older rows.\n"
            "• Always replace it — replace an older row without asking whether (you are asked which row when "
            "there are several).\n"
            "• Always create a new row — the revision always gets its own row, as before.\n"
            "The same revision again always overwrites its own row.")
        backup_row.addWidget(older_lbl)
        backup_row.addWidget(self._older_combo)
        gl.addLayout(backup_row)

        parent_layout.addWidget(grp)

    def _build_add_section(self, parent_layout: QVBoxLayout):
        grp = QGroupBox("Add a CTR")
        grp.setStyleSheet(_group_css(PRIMARY))
        gl = QVBoxLayout(grp)
        gl.setSpacing(6)

        row, self._ctr_file_edit = _file_picker_row("CTR File", "Excel (*.xlsx *.xls)")
        gl.addLayout(row)

        load_btn = QPushButton("Load Fields From File")
        load_btn.setFixedHeight(32)
        load_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY}; color: white;
                border: none; border-radius: 6px; font-size: 12px; font-weight: bold;
            }}
            QPushButton:hover {{ background-color: #1565C0; }}
        """)
        self._load_btn = load_btn
        load_btn.clicked.connect(self._load_fields)
        gl.addWidget(load_btn)

        self._client_edit      = QLineEdit()
        self._client_edit.textChanged.connect(self._on_client_changed)
        self._client_edit.textEdited.connect(lambda _t: setattr(self, "_bp_asked_for", ""))     # typed again = may ask again
        self._client_edit.editingFinished.connect(self._offer_bp_client)
        self._ctr_no_edit      = QLineEdit()
        self._date_edit        = QLineEdit()
        self._date_edit.setPlaceholderText("YYYY-MM-DD")
        self._revision_edit    = QLineEdit()
        self._revision_edit.setPlaceholderText("(blank = none)")
        self._desc_edit        = QLineEdit()
        self._value_edit       = QLineEdit()
        self._value_warning    = QLabel()
        self._value_warning.setStyleSheet("color: #C62828; font-size: 10px;")
        self._value_warning.setVisible(False)
        self._currency_combo   = QComboBox()
        self._currency_combo.addItems(["AZN", "USD"])
        self._markup_edit      = QLineEdit()
        self._markup_edit.setPlaceholderText("(blank = the tracker's standard rate)")
        self._markup_edit.setToolTip(
            "The consumables mark-up of this CTR, in %, read from the file (10 means 10 %). It is what the "
            "tracker's Consumables mark-up column uses; change it if it is not right, or leave it blank to use "
            "the tracker's standard rate.")

        self._site_combo = QComboBox()
        self._site_combo.addItem("(select a location)")
        self._site_combo.addItems(sorted(self._locations.keys()))
        self._site_combo.currentTextChanged.connect(self._on_site_changed)

        self._project_code_edit = QLineEdit()
        self._project_code_plain = QPalette(self._project_code_edit.palette())
        self._project_code_edit.textChanged.connect(lambda _=None: self._paint_project_code())
        self._tracker_location_combo = QComboBox()
        self._tracker_location_combo.addItems(["Onshore", "Offshore", "Georgia"])

        self._job_type_combo = QComboBox()
        self._job_type_combo.addItem("(select a job type)")
        self._job_type_combo.addItems(job_type_options())

        gl.addLayout(_hdr_row("Client:", self._client_edit))
        gl.addLayout(_hdr_row("CTR Number:", self._ctr_no_edit))
        gl.addLayout(_hdr_row("Date:", self._date_edit))
        gl.addLayout(_hdr_row("Revision:", self._revision_edit))
        gl.addLayout(_hdr_row("Description:", self._desc_edit))
        vrow = _hdr_row("Value:", self._value_edit)
        gl.addLayout(vrow)
        gl.addWidget(self._value_warning)
        gl.addLayout(_hdr_row("Currency:", self._currency_combo))
        gl.addLayout(_hdr_row("Consumables mark-up %:", self._markup_edit))
        gl.addLayout(_hdr_row("Location:", self._site_combo))
        gl.addLayout(_hdr_row("Project Code:", self._project_code_edit))
        gl.addLayout(_hdr_row("Tracker Location:", self._tracker_location_combo))
        gl.addLayout(_hdr_row("Job Type:", self._job_type_combo))

        self._add_batch_btn = QPushButton("+ Add to Batch")
        self._add_batch_btn.setFixedHeight(34)
        self._add_batch_btn.setStyleSheet(f"""
            QPushButton {{
                background: white; color: {PRIMARY};
                border: 1.5px solid {PRIMARY}; border-radius: 6px;
                font-size: 12px; font-weight: bold;
            }}
            QPushButton:hover    {{ background: #E3F2FD; }}
            QPushButton:disabled {{ color: {BORDER}; border-color: {BORDER}; }}
        """)
        self._add_batch_btn.clicked.connect(self._add_to_batch)
        gl.addWidget(self._add_batch_btn)

        parent_layout.addWidget(grp)

    def _build_batch_section(self, parent_layout: QVBoxLayout):
        grp = QGroupBox(f"Batch  (0 / {_MAX_BATCH})")
        grp.setStyleSheet(_group_css(PRIMARY))
        self._batch_group = grp
        gl = QVBoxLayout(grp)
        gl.setSpacing(6)

        self._batch_tbl = _make_table(_BATCH_HEADERS, stretch_col=_BC_DESC)
        self._batch_tbl.setFixedHeight(220)
        # Ctrl / Shift + click picks several CTRs; Delete removes them from the batch (nothing is written)
        self._batch_tbl.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self._batch_tbl.setToolTip("Select CTRs with Ctrl / Shift + click, then press Delete to remove them from the batch.")
        install_delete_key(self._batch_tbl, self.remove_selected_batch_rows)
        gl.addWidget(self._batch_tbl)

        self._write_btn = QPushButton("Write Batch to Tracker…")
        self._write_btn.setFixedHeight(40)
        self._write_btn.setEnabled(False)
        self._write_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {PRIMARY}; color: white;
                border: none; border-radius: 6px; font-size: 13px; font-weight: bold;
            }}
            QPushButton:hover    {{ background-color: #1565C0; }}
            QPushButton:disabled {{ background-color: {BORDER}; color: #9E9E9E; }}
        """)
        self._write_btn.clicked.connect(self._write_batch)
        gl.addWidget(self._write_btn)

        retry_row = QHBoxLayout()
        self._retry_label = QLabel()
        self._retry_label.setStyleSheet(f"color: {MUTED}; font-size: 11px;")
        self._retry_label.setVisible(False)
        self._retry_cancel_btn = QPushButton("Cancel")
        self._retry_cancel_btn.setFixedHeight(22)
        self._retry_cancel_btn.setVisible(False)
        self._retry_cancel_btn.clicked.connect(self._cancel_retry_countdown)
        retry_row.addWidget(self._retry_label, 1)
        retry_row.addWidget(self._retry_cancel_btn)
        gl.addLayout(retry_row)

        parent_layout.addWidget(grp)

    def _po_ctr_files(self) -> dict[str, str]:
        """CTR base number -> the CTR file loaded in the batch (or in the form), for the PO pricebook check."""
        out: dict[str, str] = {}
        for e in list(self._batch) + ([self._current_entry] if self._current_entry else []):
            base = ctr_base(e.ctr_number)
            if base and e.source_path:
                out[base] = e.source_path
        return out

    # ── Load / Add flow ─────────────────────────────────────────────────────

    def _load_fields(self):
        path = self._ctr_file_edit.text().strip()
        if not path:
            QMessageBox.warning(self, "No file selected", "Choose a CTR file first.")
            return
        self._load_btn.setEnabled(False)
        label = self._load_btn.text()
        self._load_btn.setText("Loading…")
        worker = _ExtractWorker(path, parent=self)
        self._workers.append(worker)

        def _finish():
            self._workers.remove(worker)
            self._load_btn.setText(label)
            self._load_btn.setEnabled(True)

        def _done(entry):
            _finish()
            self._apply_loaded_entry(entry)

        def _err(message: str):
            _finish()
            QMessageBox.critical(self, "Could not read file", message)

        worker.finished_ok.connect(_done)
        worker.error.connect(_err)
        worker.start()

    def _apply_loaded_entry(self, entry: CTREntry) -> None:
        """Fills the form from a freshly read CTR file (UI thread)."""
        log.info("CTR file read: %s — CTR %s rev %s, %s, value %s, site %r, scaffold %s, markup rate %s",
                 Path(entry.source_path).name, entry.ctr_number, entry.revision or "-", entry.currency or "?",
                 entry.value, entry.site_hint, entry.total_scaffold, entry.consumables_markup_rate)
        self._current_entry = entry
        self._client_edit.setText(entry.client)
        self._ctr_no_edit.setText(entry.ctr_number)
        self._date_edit.setText(entry.ctr_date.isoformat() if entry.ctr_date else "")
        self._revision_edit.setText(entry.revision)
        self._desc_edit.setText(entry.description)
        self._value_edit.setText(_value_text(entry.value))
        self._markup_edit.setText("" if entry.consumables_markup_rate is None
                                  else _value_text(entry.consumables_markup_rate * 100))
        if entry.currency in ("AZN", "USD"):
            self._currency_combo.setCurrentText(entry.currency)

        matched_site = match_site(entry.site_hint)
        self._site_combo.setCurrentText(matched_site or "(select a location)")

        if entry.value_is_estimate:
            self._value_warning.setText(
                "Couldn't read a computed total from this file (it may need to be "
                "opened and saved in Excel first) — enter the value manually."
            )
            self._value_warning.setVisible(True)
        else:
            self._value_warning.setVisible(False)
        self._bp_asked_for = ""
        self._offer_bp_client()                  # a BP-looking Client that is not in the BP list: offer to add it

    def _on_site_changed(self, name: str):
        loc = self._locations.get(name)
        if loc:
            self._tracker_location_combo.setCurrentText(loc["tracker_location"])   # the bucket follows the site, for every client
        self._update_project_code()

    def _on_client_changed(self, client: str):
        self._update_project_code()

    def _offer_bp_client(self) -> None:
        """A Client that names BP but is not in the BP list (e.g. "BP Exploration (Azerbaijan)"): ask whether to add it,
        so it gets its Location's Project Code from now on. Asked once per entry (not on every key, and not again when
        the field loses focus after the question), and again the next time the name is entered while it is not in the
        list."""
        client = self._client_edit.text().strip()
        if not looks_like_location_client(client) or client == self._bp_asked_for:
            return
        self._bp_asked_for = client
        answer = QMessageBox.question(
            self, "Add to the BP list?",
            f"“{client}” looks like a BP client, but it is not in the BP list, so its Project Code is not taken from "
            "the Location.\n\nAdd it to the BP list? (Only BP clients get their Project Code from the Location; "
            "the list is the setting ctr_tracker_location_clients in template_config.json.)")
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            _config.add_tracker_location_client(client)
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, "Could not save the BP list", f"The list could not be saved:\n{exc}")
            return
        self._update_project_code()

    def _update_project_code(self) -> None:
        """Fill the Project Code from the Client and the Location (tracker.project_code_for): a BP client gets its
        Location's code, another client its company code, and otherwise nothing. A code the form filled in earlier
        and that no longer applies is cleared; one the user typed is left alone."""
        code = project_code_for(self._client_edit.text(), self._site_combo.currentText())
        if code:
            self._auto_project_code = code
            self._project_code_edit.setText(code)
        elif self._project_code_edit.text() == self._auto_project_code:
            self._auto_project_code = ""
            self._project_code_edit.setText("")
        self._paint_project_code()

    def _paint_project_code(self) -> None:
        """Red when a CTR is being entered (a Client or a Location is set) and the Project Code is still empty, so it
        cannot be missed. A palette, not a style sheet: a style sheet on a box turns its tooltips black."""
        edit = self._project_code_edit
        missing = (bool(self._client_edit.text().strip()) or self._site_combo.currentIndex() > 0) \
            and not edit.text().strip()
        pal = QPalette(self._project_code_plain)
        if missing:
            pal.setColor(QPalette.ColorRole.Base, QColor("#FFCDD2"))
        edit.setPalette(pal)
        edit.setToolTip(
            "No Project Code could be filled in: the Location list's codes are BP's, and this Client is not BP "
            "and is not in the company list (Settings). Type the Project Code." if missing else
            "BP CTRs get the Project Code of their Location; other companies get theirs from the company list "
            "(Settings). You can type over it.")

    def _add_to_batch(self):
        if len(self._batch) >= _MAX_BATCH:
            QMessageBox.warning(
                self, "Batch full", f"At most {_MAX_BATCH} CTRs can be queued at once."
            )
            return

        ctr_no = self._ctr_no_edit.text().strip()
        if not ctr_no:
            QMessageBox.warning(self, "Missing CTR number", "Enter or load a CTR number first.")
            return
        if self._site_combo.currentIndex() == 0:
            QMessageBox.warning(self, "Missing location", "Select a Location for this CTR.")
            return
        if self._job_type_combo.currentIndex() == 0:
            QMessageBox.warning(self, "Missing job type", "Select a Job Type for this CTR.")
            return

        date_val = None
        date_txt = self._date_edit.text().strip()
        if date_txt:
            try:
                date_val = _date.fromisoformat(date_txt)
            except ValueError:
                QMessageBox.warning(self, "Invalid date", "Date must be in YYYY-MM-DD format.")
                return

        value_val = None
        value_txt = self._value_edit.text().strip()
        if value_txt:
            try:
                value_val = float(value_txt)
            except ValueError:
                QMessageBox.warning(self, "Invalid value", "Value must be a number.")
                return

        markup_rate = None
        markup_txt = self._markup_edit.text().strip().rstrip("%").strip()
        if markup_txt:
            try:
                markup_rate = float(markup_txt.replace(",", ".")) / 100.0
            except ValueError:
                QMessageBox.warning(self, "Invalid mark-up", "The consumables mark-up must be a number (10 means 10 %).")
                return
            if markup_rate < 0:
                QMessageBox.warning(self, "Invalid mark-up", "The consumables mark-up cannot be negative.")
                return

        base = self._current_entry or CTREntry()
        entry = replace(
            base,
            client=self._client_edit.text().strip(),
            ctr_number=ctr_no,
            ctr_date=date_val,
            revision=self._revision_edit.text().strip(),
            description=self._desc_edit.text().strip(),
            value=value_val,
            currency=self._currency_combo.currentText(),
            site=self._site_combo.currentText(),
            project_code=self._project_code_edit.text().strip(),
            tracker_location=self._tracker_location_combo.currentText(),
            job_type=self._job_type_combo.currentText(),
            consumables_markup_rate=markup_rate,
        )
        self._batch.append(entry)
        log.info("CTR added to the batch: %s rev %s %s value %s (batch now %d)", entry.ctr_number, entry.revision or "-",
                 entry.currency, entry.value, len(self._batch))
        self._append_batch_row(entry)
        self._refresh_batch_state()

        # Reset the whole add form for the next CTR — nothing here is
        # inferred well enough for one CTR's Location/Currency/Project
        # Code/Job Type to be a safe guess for the next one, and only
        # Site/Currency were ever refreshed by a later _load_fields
        # anyway (Project Code, Tracker Location and Job Type would
        # otherwise silently carry over unless the user noticed and
        # changed them by hand).
        self._ctr_file_edit.setText("")
        self._client_edit.setText("")
        self._ctr_no_edit.setText("")
        self._date_edit.setText("")
        self._revision_edit.setText("")
        self._desc_edit.setText("")
        self._value_edit.setText("")
        self._markup_edit.setText("")
        self._value_warning.setVisible(False)
        self._currency_combo.setCurrentIndex(0)
        self._site_combo.setCurrentIndex(0)
        self._project_code_edit.setText("")
        self._tracker_location_combo.setCurrentIndex(0)
        self._job_type_combo.setCurrentIndex(0)
        self._current_entry = None

    # ── Batch table ──────────────────────────────────────────────────────────

    def _append_batch_row(self, entry: CTREntry):
        tbl = self._batch_tbl
        r = tbl.rowCount()
        tbl.insertRow(r)
        tbl.setItem(r, _BC_CLIENT,   QTableWidgetItem(entry.client))
        tbl.setItem(r, _BC_CTR_NO,   QTableWidgetItem(entry.ctr_number))
        tbl.setItem(r, _BC_DATE,     QTableWidgetItem(entry.ctr_date.isoformat() if entry.ctr_date else ""))
        tbl.setItem(r, _BC_LOCATION, QTableWidgetItem(entry.tracker_location))
        tbl.setItem(r, _BC_PROJECT,  QTableWidgetItem(entry.project_code))
        tbl.setItem(r, _BC_JOB_TYPE, QTableWidgetItem(entry.job_type))
        tbl.setItem(r, _BC_DESC,     QTableWidgetItem(entry.description))
        tbl.setItem(r, _BC_VALUE,    QTableWidgetItem(_value_text(entry.value)))
        tbl.setItem(r, _BC_CURRENCY, QTableWidgetItem(entry.currency))
        tbl.setItem(r, _BC_REVISION, QTableWidgetItem(entry.revision))
        tbl.setItem(r, _BC_REMOVE,   _ro_item(""))

        rm_btn = QPushButton("✕")
        rm_btn.setFixedSize(24, 24)
        rm_btn.setToolTip("Remove this CTR from the batch")
        rm_btn.clicked.connect(lambda: self._remove_batch_row(rm_btn))
        tbl.setCellWidget(r, _BC_REMOVE, rm_btn)

        if entry.value_is_estimate:
            _highlight_row(tbl, r, matched=False)

    def _remove_batch_row(self, button: QPushButton):
        tbl = self._batch_tbl
        for r in range(tbl.rowCount()):
            if tbl.cellWidget(r, _BC_REMOVE) is button:
                tbl.removeRow(r)
                log.info("CTR removed from the batch: %s (nothing written)", self._batch[r].ctr_number)
                del self._batch[r]
                break
        self._refresh_batch_state()

    def remove_selected_batch_rows(self) -> int:
        """Remove the CTRs selected in the batch table (Ctrl / Shift + click, then Delete). Nothing is written."""
        picked = sorted({i.row() for i in self._batch_tbl.selectionModel().selectedRows()}, reverse=True)
        for r in picked:
            log.info("CTR removed from the batch: %s (nothing written)", self._batch[r].ctr_number)
            self._batch_tbl.removeRow(r)
            del self._batch[r]
        if picked:
            self._refresh_batch_state()
        return len(picked)

    def _remove_written_from_batch(self, written: list[tuple[int, str, int]]) -> None:
        """Drops only the entries that were actually written, by their
        exact position in the batch that was submitted — anything skipped
        stays in the batch so it's easy to fix and retry (e.g. once a
        human adds the missing row). Matching by CTR number alone would
        be ambiguous whenever two entries in the same batch share one
        (e.g. two revisions of the same CTR — see IN_BATCH_CONFLICT_MARKER
        in tracker_fast.py): it could just as easily drop the entry that
        still needs writing and keep the one already written."""
        written_indices = {idx for idx, _ctr_number, _row in written}
        for r in reversed(range(len(self._batch))):
            if r in written_indices:
                del self._batch[r]
                self._batch_tbl.removeRow(r)

    def _refresh_batch_state(self):
        n = len(self._batch)
        self._batch_group.setTitle(f"Batch  ({n} / {_MAX_BATCH})")
        self._add_batch_btn.setEnabled(n < _MAX_BATCH)
        self._write_btn.setEnabled(n > 0 and bool(self._tracker_edit.text().strip()))

    # ── Write ────────────────────────────────────────────────────────────────

    def _write_batch(self):
        """The "Write Batch to Tracker…" button handler — always asks for
        confirmation and always starts a fresh retry-round budget, since
        this is the user explicitly choosing to write right now (as
        opposed to _start_write(skip_confirm=True), the automatic
        follow-up an in-batch conflict schedules for itself — see
        _maybe_start_retry_countdown)."""
        self._cancel_retry_countdown()
        self._retry_round = 0
        self._start_write(skip_confirm=False)

    def _ask_older_revisions(self, tracker_path: str, batch: list, mode: str, backup_on: bool):
        """For each CTR of the batch that is a new revision of one the tracker already has: which older row to
        replace (or a new row). Returns ({batch index: row}, {batch index: that row's details}), or None when the
        user cancels. mode "replace" never offers a new row and only asks when there is more than one older row."""
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            found = find_older_revisions(tracker_path, batch)
        except Exception:                                  # unreadable here: the write itself reports why
            log.exception("Looking for older revisions failed")
            found = {}
        finally:
            QApplication.restoreOverrideCursor()
        rows: dict[int, int] = {}
        details: dict[int, dict] = {}
        for idx, candidates in sorted(found.items()):
            if mode == "replace" and len(candidates) == 1:
                pick = candidates[0]
            else:
                dlg = _RevisionChoiceDialog(self, batch[idx], candidates, allow_new=(mode == "ask"), backup_on=backup_on)
                accepted = dlg.exec() == QDialog.DialogCode.Accepted
                row = dlg.choice()
                dlg.deleteLater()
                if not accepted:
                    return None
                pick = next((d for d in candidates if d["row"] == row), None)
            if pick is not None:
                rows[idx] = pick["row"]
                details[idx] = pick
        return rows, details

    def _start_write(self, *, skip_confirm: bool):
        tracker_path = self._tracker_edit.text().strip()
        if not tracker_path:
            QMessageBox.warning(self, "No tracker selected", "Choose the CTR Tracker workbook first.")
            return
        if not self._batch:
            return

        n = len(self._batch)
        make_backup = self._backup_check.isChecked()

        if not skip_confirm:
            backup_note = (
                "A timestamped backup will be saved next to the file first."
                if make_backup else
                "No backup copy will be made (enable the checkbox above to save one)."
            )
            overwrite_note = (
                "\n\nA CTR whose revision is already in the tracker is updated in place; a "
                "new revision gets its own row in revision order (a spare row is used only "
                "if it keeps that order, otherwise a row is inserted — this needs Excel "
                "installed on this machine)."
                + {"ask": " If an older revision of a CTR is already there, you are asked next whether to "
                          "replace it or create a new row.",
                   "replace": " If an older revision of a CTR is already there, it is replaced (you choose "
                              "which row when there are several).",
                   "new": ""}.get(self._older_combo.currentData(), "")
            )
            reply = QMessageBox.question(
                self, "Write to Tracker",
                f"Write {n} CTR{'s' if n != 1 else ''} to:\n{tracker_path}\n\n{backup_note}"
                f"{overwrite_note}\n\nContinue?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                return

        replace_rows: dict[int, int] = {}
        replaced: dict[int, dict] = {}
        mode = self._older_combo.currentData()
        if not skip_confirm and mode != "new":      # an automatic retry never asks again
            chosen = self._ask_older_revisions(tracker_path, list(self._batch), mode, make_backup)
            if chosen is None:
                return                                # cancelled
            replace_rows, replaced = chosen

        log.info("CTR write started: %d CTR(s) %s into %s, backup %s, older-revision mode %s, rows to replace %s%s",
                 len(self._batch), [e.ctr_number for e in self._batch], Path(tracker_path).name,
                 "on" if make_backup else "OFF", mode, replace_rows or "none", " (automatic retry)" if skip_confirm else "")
        dlg = QProgressDialog(
            "Writing to the tracker workbook…",
            None, 0, 0, self,
        )
        dlg.setWindowModality(Qt.WindowModality.WindowModal)
        dlg.setWindowTitle("Writing…")
        dlg.setMinimumDuration(0)
        dlg.show()

        self._write_btn.setEnabled(False)
        self._add_batch_btn.setEnabled(False)

        batch = list(self._batch)
        worker = _WriteWorker(
            tracker_path, batch, make_backup, parent=self, replace_rows=replace_rows,
        )
        self._workers.append(worker)

        def _done(written: list, skipped: list, backup_path, notes: list):
            self._po_section.invalidate_tracker_rows()   # the rows the PO pickers list have changed
            dlg.close()
            dlg.deleteLater()
            self._workers.remove(worker)

            n_written, n_total = len(written), len(written) + len(skipped)
            lines = [f"Wrote {n_written} of {n_total} CTR{'s' if n_total != 1 else ''}."]
            for _idx, ctr_number, row in written:
                if _idx in replaced:
                    old = replaced[_idx]
                    lines.append(f"  • {ctr_number} → row {row} (replaced revision "
                                 f"{old['revision'] or 'blank'} with {batch[_idx].revision or 'blank'})")
                else:
                    lines.append(f"  • {ctr_number} → row {row}")
            if skipped:
                lines.append("")
                lines.append("Skipped (still in the batch — fix and retry):")
                for _idx, ctr_number, reason in skipped:
                    lines.append(f"  • {ctr_number}: {reason}")
            if notes:
                lines.append("")
                lines.append("Spare rows left blank (revision order):")
                for note in notes:
                    lines.append(f"  • {note}")
            if backup_path is not None:
                lines.append("")
                lines.append(f"Backup saved to:\n{backup_path.name}")
            QMessageBox.information(self, "Written", "\n".join(lines))

            self._remove_written_from_batch(written)
            self._refresh_batch_state()
            self._maybe_start_retry_countdown(skipped)

        def _err(message: str):
            dlg.close()
            dlg.deleteLater()
            self._workers.remove(worker)
            QMessageBox.critical(self, "Write failed", message + "\n\nNothing was lost: your CTRs are still in the "
                                 "batch below. Fix the problem (for example close the tracker in Excel) and write again.")
            self._refresh_batch_state()

        worker.finished_ok.connect(_done)
        worker.error.connect(_err)
        worker.start()

    # ── In-batch-conflict retry ─────────────────────────────────────────────
    #
    # Two entries in the same batch for the same CTR number + currency
    # (e.g. two revisions of one AZN CTR) can't both be placed correctly
    # in a single pass — see IN_BATCH_CONFLICT_MARKER and _plan_insertions
    # in tracker_fast.py for why. The first is written normally; the rest
    # are skipped and — since _remove_written_from_batch only drops what
    # was actually written — are still sitting in the batch table
    # afterward. Retrying them in a follow-up batch resolves correctly,
    # because by then the first entry's data is genuinely on disk instead
    # of only planned. A batch of N same-CTR-currency entries needs up to
    # N-1 such rounds to fully resolve (round 2 can itself produce a new
    # conflict between what round 1 left behind), so this keeps
    # re-arming itself — capped by _retry_round so a persistent, unrelated
    # failure can't retry forever.

    def _maybe_start_retry_countdown(self, skipped: list[tuple[int, str, str]]):
        conflict_ctrs = [
            ctr_number for _idx, ctr_number, reason in skipped
            if IN_BATCH_CONFLICT_MARKER in reason
        ]
        if not conflict_ctrs or self._retry_round >= _MAX_BATCH or not self._batch:
            self._cancel_retry_countdown()
            return

        self._retry_round += 1
        self._retry_conflict_ctrs = conflict_ctrs
        self._retry_seconds_left = _RETRY_COUNTDOWN_SECONDS
        self._update_retry_label()
        self._retry_label.setVisible(True)
        self._retry_cancel_btn.setVisible(True)
        self._retry_tick_timer.start()

    def _update_retry_label(self):
        n = len(self._retry_conflict_ctrs)
        names = ", ".join(self._retry_conflict_ctrs)
        plural = "s" if n != 1 else ""
        verb = "share" if n != 1 else "shares"
        self._retry_label.setText(
            f"{n} CTR{plural} ({names}) {verb} a CTR number + currency with one just "
            f"written — retrying in {self._retry_seconds_left}s…"
        )

    def _on_retry_tick(self):
        self._retry_seconds_left -= 1
        if self._retry_seconds_left <= 0:
            self._retry_tick_timer.stop()
            self._retry_label.setVisible(False)
            self._retry_cancel_btn.setVisible(False)
            self._start_write(skip_confirm=True)
        else:
            self._update_retry_label()

    def _cancel_retry_countdown(self):
        self._retry_tick_timer.stop()
        self._retry_label.setVisible(False)
        self._retry_cancel_btn.setVisible(False)
        self._retry_round = 0
        self._retry_conflict_ctrs = []

    # ── Settings persistence ────────────────────────────────────────────────

    @staticmethod
    def _settings() -> QSettings:
        return QSettings("SOCAR", "CTRGenerator")

    def restore_settings(self) -> None:
        s = self._settings()
        val = s.value("paths/ctr_tracker_workbook", "")
        if val:
            self._tracker_edit.setText(val)
        self._backup_check.setChecked(s.value("ctr_tracker/make_backup", True, type=bool))
        self._older_combo.setCurrentIndex(max(0, self._older_combo.findData(str(s.value("ctr_tracker/older_revision", "ask")))))
        self._refresh_batch_state()

    def save_settings(self) -> None:
        s = self._settings()
        s.setValue("paths/ctr_tracker_workbook", self._tracker_edit.text())
        s.setValue("ctr_tracker/make_backup", self._backup_check.isChecked())
        s.setValue("ctr_tracker/older_revision", self._older_combo.currentData())
