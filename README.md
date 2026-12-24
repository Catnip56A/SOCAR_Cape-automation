# SOCAR Cape Automation

A PySide6 desktop application for the SOCAR Cape commercial team, combining three tools in one window:

- **MR vs CTR Comparator** — compares **Material Requisition (MR)** and **Cost Time Resource (CTR)** Excel documents, detecting tables automatically via Excel named ranges (no manual row selection required).
- **CTR Generator** — generates the AZN and USD CTR spreadsheets (plus PDF exports) from a CTR Request, matching manpower/equipment/consumables against pricebook and SAGE reference data.
- **CTR Tracker** — writes a generated CTR's header fields and cost-breakdown totals into the master CTR tracker workbook, in batches, with revision-aware row placement.

See [USER_GUIDE.md](USER_GUIDE.md) for full step-by-step usage of all three tools.

---

## Features

### MR vs CTR Comparator
- Upload multiple MR and/or CTR files at once
- Automatic table detection via named ranges (`equip_start/end`, `cons_start/end`), with a keyword-based fallback when they're absent
- Select which sheets to include per file using a checklist, with a live preview of the combined checked data; an MR's Socar-Cape cover sheet is available as an opt-in toggle, and any loaded file can be removed individually with its ✕
- Configurable join key (default Stock Code) and optional stock code filters, independently for each side
- **Match by** — Stock Code, then Description (default), Stock Code only, or Description only (letters and digits only, case and punctuation ignored); the choice is remembered
- Items **without a Stock Code** (a forklift, a truck) are kept and compared by Description; they are not part of the cost statistics
- **Proposal mode** — compare an MR with a Word proposal (a Word `.docx`) in place of a CTR: its items table is read, lines are matched by Description, prices are shown but not compared
- **MR only** — compare with no CTR or proposal loaded: every MR row is listed under Only in MR and the statistics come from the MR alone (equipment Days are typed by the user); a warning in the Statistics tab names equipment without Days
- Comparison results across **Matched**, **Only in MR**, **Only in CTR**, **Needs Review**, and **Error Data** tabs
- **Combined View** — aggregates matched rows to one line per Stock Code, summing Qty across every contributing document per side; Stock Codes whose rows disagree on Unit are held out for manual approval in Needs Review
- **Filter documents** — show only rows from chosen MR/CTR files and sheets using `MR:<doc>><sheet>` terms joined with and/or/not and brackets; view-only, downloads keep everything
- **Statistics** — SAGE expected cost of the MR and CTR files split into rechargeable / non-rechargeable / unknown (amounts and percentages, per document and in total, optional × quantity), calculated in the background; items not in SAGE or with no quantity are flagged and not counted. A **Type** filter (Equipment / Consumable) works on the result tabs; the SAGE Export path is shared with the CTR Generator; included in the Excel report and saved comparisons
- **Disparities** — Stock Codes whose rechargeability in the documents contradicts SAGE's own tag are listed (red exclamation-mark button) and left out of the statistics
- **Compare Values** — highlights Qty/Unit and Rate-vs-Rechargeable mismatches (in Combined View, a separate Compare Values button flags Qty-total/Unit differences, while Show Combined marks Stock Codes spanning more than one source document), with ↑/↓ navigation between them
- Download a multi-sheet Excel report, and save/reload a full comparison later without the original files
- Sortable result tables (click any column header); right-click a header to hide a column (visual only — the Excel report keeps every column)

### CTR Generator
- Reads a CTR Request (Manpower, Plant & Equipment, Consumables, plus an Additional Info/Scaffold/Transport block) from a Combined DB workbook
- Matches each line against the AZN Pricebook (manpower) and USD Pricebook (equipment) and SAGE Export (consumables), with an optional equipment-names bridge, with on-screen review and correction before anything is written
- Cost statistics for the loaded request (SAGE expected cost, rechargeable vs non-rechargeable); values the request does not state (quantities, days, rates, …) are never assumed — they stay blank and red, and Generate leaves those rows out after you confirm; the statistics can be saved as Excel
- A **Go to value** button (next / pick from a list) for missing values and Stock Codes not in SAGE, and **Ctrl+F** find in every table
- Remembers manual corrections ("Saved Renames") so the same CTR Request description matches automatically next time
- **Currencies** in both modes: a default currency per category and per cell; a price in another currency than its CTR's is converted through manats at the CBAR rate and written as a formula (Generate refuses a missing rate)
- **Transport** goes to the CTR of its currency: AZN to the AZN CTR's Third Party Activities, any other to the USD CTR's (its total in the Summary's *Total Other Activities*); each line's total shows ₼ or $
- A rate or price typed on an unmatched (red) row is used, listed with its document, section and line in a warning before Generate, and logged without descriptions, codes or amounts
- Fills the AZN and USD CTR templates with all rows, totals, and header fields, and exports each to PDF via LibreOffice (a Word proposal's PDF is made by Word when it is installed, else by LibreOffice)
- A **Settings** window (gear button at the left of the tab bar) for every remembered file and folder (SAGE, templates, pricebooks, Combined DB, tracker workbook, last-used dialog folders) and saved aliases / renames / presets (each list can be reset, with a backup copy)
- **Settings → Network check (Google)**: checks whether this computer can reach the Google hosts a shared task log would need, with a report that can be saved; no key or data is sent
- Presets for recurring project field combinations (client, location, scope, revision, job ref, output folder)
- **Formulas** in every number cell and box (`=25/12`, `=(5+1.5)*2`): the cell shows the result, keeps the formula for editing, and a hover text says what the number means
- **Reload all** and **Ctrl+Shift picks**: read the CTR Request file again for a whole table or for the rows × columns you picked (your edits are replaced after a question)
- A **Word proposal** mode: the same values written into a Word proposal — short or long and for a task type you choose (Insulation, Rope Access …), from the same request, each from its own tagged template found by name in one **Word Proposal folder** (or mapped by hand in **Templates…**) — (PRP number instead of a contract number), with every price (in its own currency, per category or per cell) converted to AZN at the CBAR rate (the Manpower table shows days and a day rate, as the proposal does); **Reload CBAR** fetches the official rate, every fetched rate is kept in a log (checked for typos) and the Inspector's CBAR tab plots it and lists the documents that used each rate

### CTR Tracker
- Reads a generated CTR's header fields and cost-breakdown totals straight off the file (client, CTR number, date, revision, description, value, currency, Location)
- Batches up to 10 CTRs before writing, with a per-CTR editable review table
- Writes each CTR into its pre-created row in the master tracker workbook, matched by CTR number and Location — rows are never created or shifted on the normal path
- Revision handling: the same CTR + currency + revision overwrites its row in place; a different revision gets its own row in ascending revision order — a spare row sharing that CTR number if it keeps that order, otherwise a new one inserted via Excel automation; when an older revision is already there you can replace it instead (asked each time, always, or never)
- **Purchase orders**: loads SAP PO PDFs, you pick the CTR each item belongs to (starred suggestions from the item's description, by a CTR number or by typing; the description is already in the box) and the PO number, line, company short name, account assignment, delivery date, PO value and Type of PO are written into that row; a PO that says it has been closed (RapidFuzz on the printed sentence, with a question when only something similar is found and a warning plus a manual box when nothing is found) sets PO Status (W) to CLOSED on every tracker row of that PO; PD&MS and CDC orders are read as one item (PD&MS: PO- number, Order Required By, TOTAL NET; CDC: PO/yy-nnnn, PO creation, total order value) with the unused columns greyed out; existing different values are asked; a pricebook that differs from the CTR's is a red warning
- **Pricebook check**: Standard POs are checked against the uploaded pricebook(s) (unit price, UoM, currency, description with its similarity %)
- **MR lookup**: choose an MR file; the app reads the CTR it names and lists the tracker rows (POs) of that CTR (read only)
- **PO check in the MR vs CTR Comparator**: each ticked MR sheet shows ✔ / ✖ / ? (and ⚠ for a closed PO) — its PO cell (E3, configurable) against the tracker rows of its CTR
- Cost breakdown in USD whatever the CTR's currency (AZN figures converted at the tracker's rate); scaffold (equipment and consumables) in its own column; the CTR's own consumables mark-up (editable); the figures of an earlier CTR are cleared from the row it is written into
- A Client that names BP but is not in the BP list is offered for it (the question appears when the field is left or a CTR is loaded)
- Companies with one fixed Project Code are edited in Settings; the Location list's codes are BP's, so only a BP client gets one from its Location (any other client without a company code is left empty and shown in red)
- Optional timestamped backup of the tracker workbook before every write

---

## Running the app (development)

Requires **Python 3.11+** and [uv](https://docs.astral.sh/uv/).

```bash
# Install dependencies
just setup          # or: uv sync --all-extras

# Launch the desktop app
just run            # or: uv run python app.py
```

---

## Building the standalone .exe

The `.exe` bundles Python, PySide6, pandas, openpyxl, xlwings, and lxml — colleagues need nothing installed.

> **Important:** the build must run on **Windows** (not WSL), since PyInstaller targets the OS it runs on.

### How this was actually built (WSL project → Windows PyInstaller)

The source code lives in WSL, but the build runs in a **Windows PowerShell** session that points at the WSL filesystem via `\\wsl$\<distro>`.

1. **Find your WSL distro name** (run this in PowerShell):

   ```powershell
   wsl --list
   ```

   The distro name shown (e.g. `Ubuntu-22.04`) is what you use in the path below.
2. **Open PowerShell and navigate to the project**:

   ```powershell
   cd "\\wsl$\Ubuntu-22.04\home\alhiko56\projects\SOCAR_Cape-automation"
   ```
3. **Install dependencies** (`uv` may not be on the Windows PATH — use plain pip instead):

   ```powershell
   python -m pip install PySide6 pandas openpyxl pillow pypdf rapidfuzz lxml python-docx docxtpl xlwings pyinstaller
   ```

   Anything already installed is skipped. These are the build's own Windows libraries: what `uv sync` installs on the WSL side is not used by the build. **`pillow` is easy to miss and nothing warns you:** without it the app still builds and runs, but every CTR it generates comes out without the template's logo.
4. **Build the exe**:

   ```powershell
   python -m PyInstaller app.spec
   ```

   Note the capital `P` in `PyInstaller` — use `python -m PyInstaller` if `pyinstaller` is not found directly.
5. **Collect the output** from `dist\Commercial-automation.exe` — copy it to wherever you want to distribute it.

> **Tip:** if `\\wsl$\Ubuntu` gives a "path not found" error, run `wsl --list` to get the exact distro name (it is often `Ubuntu-22.04`, not just `Ubuntu`).

Or use GitHub Actions (see `.github/workflows/` if configured) to build automatically on push and download the artifact from the Actions tab.

### Building the installer (.exe setup)

Once `just` ([just.systems](https://just.systems)) and [Inno Setup](https://jrsoftware.org/isinfo.php) are installed on the Windows side, `just installer` builds the app (`just build`) and then packages it into a Windows installer via `setup.iss` — from the same WSL-mounted path as above:

```powershell
PS Microsoft.PowerShell.Core\FileSystem::\\wsl$\Ubuntu-22.04\home\alhiko56\projects\SOCAR_Cape-automation> cd "\\wsl$\Ubuntu-22.04\home\alhiko56\projects\SOCAR_Cape-automation"
>> just installer
```

The resulting installer is written wherever `setup.iss` configures its output (see that file for the exact path).

---

## Logs (installed .exe)

The app writes two log files to a `logs` folder next to the installed `.exe` (`common/app_logging.py`):

- **`app.log`** — rotating log (max 5 MB, 5 backups) with startup info, warnings, errors, and Qt-level messages.
- **`crash.log`** — native crash traces (`faulthandler`) plus any uncaught Python exception that would otherwise make the app silently close.

Default install location is under Program Files (via `setup.iss`'s `DefaultDirName={autopf}\SOCAR Cape automation\Commercial-automation`), so the logs would normally be at:

```
C:\Program Files (x86)\SOCAR Cape automation\Commercial-automation\logs\
```

**In practice, that folder often isn't writable** without elevated rights (Program Files is protected), so the app falls back to a temp directory instead — check there first if `logs\` is missing or empty next to the `.exe`:

```
%TEMP%\socar_cape_automation_logs\
```

(Press `Win+R`, paste that path, press Enter — resolves to `C:\Users\<username>\AppData\Local\Temp\socar_cape_automation_logs`.)

This is separate from the app's **data** folder (saved presets/renames), which always lives at `%APPDATA%\SOCAR\CTRGenerator` (`ctr_tools/paths.py`) regardless of install location.

---

## Project structure

```
SOCAR_Cape-automation/
├── app.py                  # Entry point: main window, MR vs CTR Comparator tab + wiring for the other two
├── comparator/             # MR vs CTR Comparator logic
│   ├── sheet_parser.py     #   Excel parsing (named-range table detection)
│   ├── comparison_history.py #  Save/reload full comparisons
│   └── doc_filter.py       #   "Filter documents" expression parser/evaluator
├── stats/                  # Cost and price statistics
│   ├── cost_stats.py       #   The logic (cost view, price view, disparities) — no Qt
│   └── stats_view.py       #   The panel + background worker (also embedded in the CTR Generator)
├── common/                 # Shared pieces
│   ├── app_logging.py      #   Rotating app.log / crash.log setup
│   ├── find_bar.py         #   Ctrl+F on tables and trees
│   ├── hover_text.py       #   Full text of a cut-off cell on hover
│   ├── settings_view.py    #   The Settings window
│   ├── last_dir.py         #   The folder each file window opens in
│   └── network_check.py    #   Google connection check used by Settings
├── ctr_tools/               # CTR Generator + CTR Tracker
│   ├── window.py            # CTR Generator tab
│   ├── builder_azn.py       # AZN CTR spreadsheet writer
│   ├── builder_usd.py       # USD CTR spreadsheet writer
│   ├── builder_word_proposal.py      # Word proposal writer: fills the tagged template
│   ├── word_proposal_templates.py    # Which template: the naming rule (kind + task type), the folder, the mapping (no Qt)
│   ├── word_proposal_templates_view.py  # The "Templates…" window (map a file to a kind and task type)
│   ├── word_proposal_notes.py        # The notes list of the proposal (places, placeholders, schedules, optional notes)
│   ├── word_proposal_notes_view.py   # The floating Notes window
│   ├── cbar_rates.py        # CBAR rates: fetch, log, validation, which documents used them
│   ├── word_proposal_overview.py     # "Word proposal overview" sheet of the statistics workbook (the proposal's figures with formulas)
│   ├── parser.py            # CTR Request / Combined DB parsing
│   ├── pdf_exporter.py      # LibreOffice-based xlsx → PDF export; a Word proposal's PDF by Word when installed
│   ├── config.py            # Loads template_config.json
│   ├── tracker_window.py    # CTR Tracker tab
│   ├── tracker.py           # CTR Tracker data model + CTR-file field extraction
│   ├── tracker_fast.py      # Raw-XML write path (normal case); also reads the rows and writes the purchase orders
│   ├── po.py                # Purchase orders: PDF reader, company short names, CTR row suggestions, pricebook
│   ├── po_view.py           # The Purchase Orders section of the CTR Tracker tab
│   ├── tracker_xlwings.py   # Excel-COM write path (row-insert fallback, Windows + Excel only)
│   ├── inspector.py         # F12 Inspector dock (read-only: logs, data, storage, threads, variables, tasks, charts, CBAR rates)
│   ├── tasks.py             # Ordered background tasks + "stop after current task" (used by the Inspector)
│   ├── stockcode_types.py   # Equipment / Consumable list (file handling); the shipped stockcode_types.json is
│   │                        #   hidden from git for privacy purposes and bundled into the .exe when present
│   └── aliases.py / desc_renames.py / presets.py   # Persisted user corrections/presets
├── tests/                  # Offscreen tests (python tests/run_all.py)
├── pyproject.toml          # Dependencies and project metadata
├── justfile                # Task runner (run / build / setup / clean — clean keeps Output/)
├── app.spec / setup.iss    # PyInstaller build spec / Inno Setup installer script
└── .gitignore              # Excludes Excel files, virtual environments, build output, user data
```

---

## Named range conventions (MR vs CTR Comparator)

The Comparator's parser expects the following named ranges defined in the Excel workbook. The CTR Generator parses its CTR Request/Combined DB inputs differently — by fixed sheet names and column positions — see `USER_GUIDE.md`'s CTR Generator section for that format.

| Range name      | Document | Table                   |
| --------------- | -------- | ----------------------- |
| `equip_start` | CTR      | Plant & Equipment start |
| `equip_end`   | CTR      | Plant & Equipment end   |
| `cons_start`  | CTR / MR | Consumables start       |
| `cons_end`    | CTR / MR | Consumables end         |

Each named range points to a single cell: `_start` is the header row / first column; `_end` is the last data row / last column. All cells within that rectangle are read as the table.
