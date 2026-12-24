"""
ctr_tools/config.py

Loads template layout positions from template_config.json.
Edit that file to adjust row/column positions when templates change,
instead of touching Python source.

Falls back to the built-in _DEFAULTS dict if the file is missing or
cannot be parsed, so the app always starts even with a broken config.
"""

from __future__ import annotations

import copy
import json
import logging
import shutil
from pathlib import Path

from ctr_tools.paths import user_data_dir

log = logging.getLogger(__name__)

# Two copies, like the Stock Code types and the Column keywords:
#   * the SHIPPED file next to this module — bundled into the .exe, read-only for the user there;
#   * the user's own copy in the per-user data folder, created from it on first use. THIS is what the app reads
#     and what Settings opens, so an edit applies to the installed app too (no rebuild).
_SHIPPED_CONFIG_PATH = Path(__file__).parent / "template_config.json"
_CONFIG_PATH = user_data_dir() / "template_config.json"

_DEFAULTS: dict = {
    "azn_template": {
        "sheet_name": "Main AZN",
        "onshore_data_start": 9,
        "onshore_data_end": 18,
        "onshore_total_gap": 1,   # blank rows between last data row and the total row
        "offshore_data_start": 23,
        "offshore_data_end": 62,
        "offshore_total_gap": 6,
        "cell_summary_onshore":  "G72",
        "cell_summary_offshore": "G73",
        "cell_summary_combined": "G76",
        "cell_comments_extra": "A65",
        "cell_ctr_ref":     "E3",
        "cell_job_ref":     "O3",
        "cell_client":      "B3",
        "cell_sub_client":  "C3",
        "cell_location":    "B4",
        "cell_date":        "E4",
        "cell_contract_no": "G4",
        "cell_revision":    "E5",
        "cell_scope":       "A6",
        # Free-text comments carried over from the CTR Request's own
        # Comments box (O6). Row 1 is a tall banner row whose D1:G1 holds
        # the standing PO note; C1 sits beside it and is empty in the
        # template.
        "cell_comments":    "C1",
        # Placeholder text left scattered through the templates' helper
        # cells ("AA" down the hidden column-H mirror, "aa" in the Pricing
        # sheet's margin block). It is meaningless filler that was never
        # meant to be read, and normally sits in a hidden column or outside
        # the print area — but it surfaces the moment a template is saved
        # with those columns shown, so it is stripped from the generated
        # document. Only cells whose entire value is one of these strings
        # are cleared; the real mirror formulas beside them are untouched.
        "placeholder_texts": ["AA", "aa"],
        "label_onshore_activities":  "Onshore Activities",
        "label_offshore_activities": "Offshore Activities",
        # Roles always billed out of "Project Support", even when the
        # request's wording has no "support" in it (see
        # builder_azn.is_support_manpower). Matched as a case-insensitive
        # substring, so one "Project Engineer" entry also catches "Senior
        # Project Engineer" — use full role names here, never a fragment
        # short enough to appear inside an unrelated role.
        "support_roles": ["Project Engineer"],
        # "Third Party Activities" section — not present in the shipped AZN
        # template, so build_azn inserts it (header row, column-header row,
        # one row per transport line, total row) between the activities
        # total and the Summary block, but only when the CTR Request
        # actually has TRANSPORT lines. Layout copied from a hand-made CTR
        # that has one (see build_azn._write_third_party_section).
        "third_party_label":         "Third Party Activities",
        "third_party_total_label":   "Total Third Party Activities",
        "third_party_summary_label": "Total Other Activities",
        # Mark-up is stored as a fraction (0.065) and shown as a percentage,
        # matching how the USD template already formats its consumables
        # mark-up. Without this the column inherits the "Quantity" format of
        # the labor row its styling is copied from and prints "0.065".
        "third_party_markup_format": "0.0%",
        "third_party_headers": [
            "Comment", "Quantity", "Description", "Mark Up, %",
            "Duration&\nUOM", "Rate, AZN", "Total, AZN",
        ],
    },
    "usd_template": {
        "main_sheet":    "Main",
        "pricing_sheet": "Pricing",
        "markup_rate": 0.065,
        "list_items_on_main": False,
        "equip_data_start": 11,
        "equip_data_end":   210,
        "cons_data_start": 216,
        "cons_data_end":   365,
        "cell_ctr_ref":     "E3",
        "cell_job_ref":     "O3",
        "cell_client":      "B3",
        "cell_sub_client":  "C3",
        "cell_location":    "B4",
        "cell_date":        "E4",
        "cell_contract_no": "G4",
        "cell_revision":    "E5",
        "cell_scope":       "A6",
        "cell_comments":    "C1",
        # See azn_template.placeholder_texts — same filler, same treatment.
        "placeholder_texts": ["AA", "aa"],
        # Main-sheet blocks a USD CTR never fills: Project Support, the
        # Onshore/Offshore Activities section, and Third Party Activities —
        # labor and transport are priced on the AZN document, so on this one
        # they are always empty. They're contracted like any other unused
        # capacity; left expanded, the USD CTR's first page is ~90 blank
        # rows and every real figure (equipment, consumables, the summary,
        # the CTR total) is pushed onto page 2. Only rows that are actually
        # empty across the printed columns are contracted, so a template
        # that does carry something here keeps showing it.
        "main_unused_blocks": [[9, 18], [23, 62], [67, 107]],
        # Third Party Activities on the USD CTR: transport priced in USD (or converted to it).
        "third_party_label":         "Third Party Activities",
        "third_party_total_label":   "Total Third Party Activities",
        "third_party_markup_format": "0.0%",
        "main_printed_cols": 7,
        # The Pricing sheet carries its own copy of the header block. It
        # isn't a second set of inputs — each cell mirrors the Main sheet's
        # equivalent by formula, so the two pages of one CTR can't disagree
        # and editing Main in Excel updates Pricing too. Left unwritten,
        # these keep whatever the template file had, which on a template
        # made from a previous CTR is that job's number, client and site.
        "pricing_cell_client":     "C3",
        "pricing_cell_sub_client": "D3",
        "pricing_cell_ctr_ref":    "G3",
        "pricing_cell_location":   "C4",
        "pricing_cell_date":       "G4",
        "pricing_cell_revision":   "G5",
        "pricing_cell_scope":      "B6",
        "cell_total_equip_2":     "G112",
        "cell_total_cons_raw":    "G115",
        "cell_cons_markup_rate":  "E116",
        "cell_total_cons_markup": "G116",
        "cell_total_cons_transport": "G117",
        "cell_total_cons_services_markup": "G118",
        "cell_total_cons":        "G120",
        "cell_summary_project_support": "G123",
        "cell_summary_offshore":  "G124",
        "cell_summary_other":     "G125",
        "cell_summary_equip":     "G126",
        "cell_summary_cons_raw":  "G127",
        "cell_contingency":       "G128",
        "cell_summary_grand":     "G130",
        "cell_equip_list_name": "C111",
        "cell_equip_list_cost": "G111",
        "cell_cons_list_name":  "C119",
        "cell_cons_list_cost":  "G119",
    },
    "pricebook": {
        "sheet_name": "Item Details and Rates",
        "skip_rows": 7,
        "col_stock_code":    4,
        "col_product_type":  5,
        "col_uom":           6,
        "col_supplier_desc": 9,
        "col_unit_price":    14,
    },
    # USD Pricebook (equipment rental rates) — same template layout as
    # "pricebook" above (AZN manpower) by default, kept as its own section
    # so the sheet name / column positions can be adjusted independently if
    # the equipment pricebook format ever diverges from the AZN one.
    "usd_pricebook": {
        "sheet_name": "Item Details and Rates",
        "skip_rows": 7,
        "col_stock_code":    4,
        "col_product_type":  5,
        "col_uom":           6,
        "col_supplier_desc": 9,
        "col_unit_price":    14,
    },
    # Maps an AZN labor stock code's shift-type prefix (the segment before
    # "-NAT-", e.g. "MSU" in "MSU-NAT-OFF-12") to [shift, shift_type].
    # A "GE" prefix (e.g. "GENOV-...") is stripped before lookup — see
    # ctr_tools/window.py _decode_azn_stock_code. Add new prefixes here
    # (no code changes needed) if the pricebook introduces one this table
    # doesn't cover yet — an unrecognized prefix makes manpower matching
    # refuse to guess and surface the row as unmatched instead.
    "azn_shift_prefixes": {
        "MS":  ["day",   "normal"],
        "MSU": ["day",   "normal"],
        "MF":  ["day",   "normal"],
        "OV":  ["day",   "overtime"],
        "SB":  ["day",   "standby"],
        "NS":  ["night", "normal"],
        "NOV": ["night", "overtime"],
        "NSB": ["night", "standby"],
    },
    "sage_export": {
        "sheet_name": "FROM SAGE",
        # analysis_b values (case-insensitive exact match) that mark a SAGE
        # row as non-rechargeable — "NONRECHAR" is a legacy typo variant
        # seen alongside "NONRECHARG" in real exports. Add more here (no
        # code change needed) if a differently-worded tag shows up.
        "non_recharge_tags": ["NONRECHARG", "NONRECHAR"],
    },
    "names_db": {
        "sheet_name": "CTR_NAMES_DB_USD",
        "col_product":        1,
        "col_legacy_name":    2,
        "col_canonical_name": 3,
    },
    # Cell layout for READING a generated CTR output file (AZN or USD —
    # both templates share the same header cell positions, see azn_template
    # / usd_template above). Used by the CTR Tracker tab to pull client,
    # CTR number, date, revision, description and currency straight off a
    # finished CTR so they don't have to be retyped.
    "ctr_extract": {
        "cell_client":     "B3",
        "cell_ctr_ref":    "E3",
        "cell_location":   "B4",
        "cell_date":       "E4",
        "cell_revision":   "E5",
        "cell_currency":   "G5",
        "cell_scope":      "A6",
        # None of the totals below sit at a fixed row — the summary section
        # shifts down depending on how many manpower/equipment/consumable
        # line items a CTR has, so each is found by searching for its label
        # text instead of a hardcoded cell (e.g. "Estimated CTR Total" is
        # row 71 in a short CTR, row 130 in a longer one). A label can
        # appear twice (once as its own section's subtotal, again in the
        # final Summary rollup with the same figure) — the search takes the
        # last match found, which lands on the Summary rollup when there is
        # one and the section subtotal otherwise (e.g. "Total Third Party
        # Activities" has no separate Summary line).
        "value_label":      "Estimated CTR Total",
        "value_label_col":  "A",
        "value_result_col": "G",
        "search_max_row":   400,
        # Labels searched across columns A/B/C (A: unlabelled totals like
        # "Estimated CTR Total"; B: numbered Summary rollup lines; C: the
        # Materials/Consumables breakdown) — same value_result_col (G).
        "label_cols": ["A", "B", "C"],
        "label_total_project_support":  "Total Project Support",
        "label_total_third_party":      "Total Third Party Activities",
        "label_total_equipment":        "Total Plant & Equipment",
        "label_general_consumables":    "General Consumables",
        "label_consumables_markup":     "Mark up (For Consumables)",
        "label_transportation_customs": "Transportation and Customs Clearance",
        "label_transportation_markup":  "Mark up (for services)",
        # The manpower section is labelled "Onshore Activities" or
        # "Offshore Activities" depending on the CTR's own project type —
        # read here (and combined with label_total_project_support to make
        # the tracker's Labor figure) and also used to sanity-check against
        # the tracker Location chosen in the UI before writing anything.
        "activity_labels":    ["Onshore Activities", "Offshore Activities"],
        "activity_label_col": "A",
        # Scaffold lines inside the USD CTR's Plant & Equipment block on the
        # Pricing sheet: rows from the "General Equipment" header down to the
        # "Total Plant & Equipment" label, whose description (col B) mentions
        # the keyword, summed from their Total column (G). Limited to that
        # block because the labour rows ("Scaffolder-National") match too.
        "scaffold_keyword":       "scaffold",
        "scaffold_sheet":         "Pricing",
        "scaffold_start_label":   "General Equipment",
        "scaffold_end_label":     "Total Plant & Equipment",
        "scaffold_desc_col":      "B",
        "scaffold_end_label_col": "C",
        "scaffold_total_col":     "G",
        # Scaffold materials can also sit in the Consumables & Materials block (header in col B, lines with their
        # Total in col F, closed by the "Materials and Consumables:" label in col C): they are counted as scaffold too.
        "scaffold_cons_start_label":   "Consumables & Materials",
        "scaffold_cons_end_label":     "Materials and Consumables:",
        "scaffold_cons_total_col":     "F",
    },

    # CTR Tracker tab — a CTR is written into the existing tracker row whose
    # "CTR number" column already contains its base number (currency suffix
    # stripped — see value_usd_formula note below on why AZN/USD share one
    # base number). Rows are pre-created by hand; this never creates a new
    # row or shifts existing ones. If no matching, still-empty row exists,
    # the CTR is skipped with a warning rather than guessing where to put
    # it. Column letters here match the header row of that sheet; update
    # them here (not in code) if the tracker's layout changes.
    "ctr_tracker": {
        "sheet_name":      "CTR Tracker",
        "header_row":      4,
        "col_client":        "C",
        "col_ctr_number":    "D",
        "col_job_type":      "K",
        "col_location":      "L",
        "col_date":          "N",
        "col_project_code":  "O",
        "col_description":   "P",
        "col_value":         "S",
        "col_currency":      "AC",
        "col_revision":      "AI",
        # Row-local helper formulas every real row in the sheet carries.
        # Only needed when a brand-new row is inserted (see "separate
        # revision" below); every other write path leaves whatever the
        # pre-created row already has in these columns alone.
        #
        # Confirmed against the real file's actual formulas (a full column
        # scan on Windows, not just this session's earlier sample): every
        # data row carries exactly these three, referencing only cells in
        # their own row, so a plain Excel row-insert renumbers them
        # correctly on its own — row_local_formulas just needs to seed
        # them on the brand-new row. (Column B, "No", is a running counter
        # that instead references the row *above* it and is deliberately
        # left blank on inserted rows rather than reproduced here — see
        # tracker_xlwings.insert_revision_rows.)
        "row_local_formulas": [
            ["A",  'IF(I{row}>0,H{row}&"-"&I{row},H{row})'],
            ["BA", 'D{row}&" "&AC{row}'],
            ["BB", "A{row}"],
        ],
        # Total CTR value converted to USD — always rewritten with this
        "col_value_usd":     "AJ",
        # Scaffolding cost (conventional/system scaffold, scaffold materials):
        # taken out of col_equipment and written here, so it is not counted
        # twice. Inside the total's SUM(AL:AW) range.
        "col_scaffolding":   "AO",
        # formula (AC/S are that row's own currency/value columns) using
        # the row actually being written, e.g. row 8903 becomes:
        #   =IF(AC8903="USD", S8903, IF(AC8903="AZN", S8903/1.7, ""))
        "value_usd_formula": 'IF(AC{row}="USD", S{row}, IF(AC{row}="AZN", S{row}/{rate}, ""))',
        # Column S's number format shows the currency's own symbol instead
        # of tracking whatever style the placeholder row happened to have.
        # Number format each currency's Value cell must display. The style
        # id is looked up in the tracker's own styles.xml at write time —
        # ids are positions in that table and shift, so they can't be fixed
        # here (a hard-coded USD id once pointed at a date format).
        "value_format_by_currency": {"AZN": "#,##0.00\\ [$₼-42C]", "USD": "\"$\"#,##0.00"},

        # Cost-breakdown columns (AL:AX in the tracker header). Populated
        # best-effort from whatever totals a CTR's own summary section has
        # — "not all are applicable" to every CTR, so a column with no
        # matching source in the file is simply left blank. AZN CTRs (pure
        # labor documents) only ever contribute Labor; USD CTRs (equipment/
        # consumables/third-party documents) contribute the rest. Matches
        # the convention already used throughout the tracker's real
        # historical rows: Labor and the AZN->USD conversion embed a
        # computed literal (not a cross-workbook cell reference — Excel
        # formulas can't reach into another file's cells here), while
        # Consumables markup and the row Total are formulas over the
        # tracker's own row (safe — that row number is only known once
        # placement is decided, not assumed up front).
        "col_labor":               "AM",
        "col_equipment":           "AN",
        "col_third_party":         "AV",
        "col_customs_transport":   "AR",
        "col_consumables_recharge": "AT",
        "col_consumables_markup":  "AU",
        "col_total_usd":           "AX",
        "azn_to_usd_rate":         1.7,
        "consumables_markup_rate": 0.065,
        "labor_formula":             "({support}+{activities})/{rate}",
        "consumables_markup_formula": "AT{row}*{rate}",
        "total_usd_formula":          "SUM(AL{row}:AW{row})-AS{row}",
    },

    # Options offered in the CTR Tracker "Job Type" dropdown (column K,
    # "Job type (Core Crew, Projects, FM, TAR)" in the real tracker's
    # header). The real sheet's existing ~7,300 rows carry that field as
    # free text with no data validation behind it — inconsistent casing
    # (CORE CREW / Core Crew / Core crew, the header's own style, is the
    # dominant one and is what's used here) and, alongside the header's
    # own 4 categories, two FM sub-types and a TAR sub-type in real,
    # repeated use (FM PROCESS, FM DRILLING, TAR & SHUTDOWN — 450+/70+/
    # 118+ rows respectively). Kept as first-class options here rather
    # than collapsed into their parent category. Plain "Drilling" (its
    # own, much rarer casing — 5 rows, no consistent pattern with FM
    # DRILLING's rows) is also included at the user's request despite
    # being effectively noise. Edit/add entries here — no code changes
    # needed.
    "ctr_tracker_job_types": [
        "CORE CREW", "PROJECTS", "FM", "FM PROCESS", "FM DRILLING",
        "Drilling", "TAR", "TAR & SHUTDOWN",
    ],

    # Site name -> (Project Code, tracker Location bucket) lookup offered
    # in the CTR Tracker "Location" dropdown. Selecting a site fills both
    # the Project Code and Location (Onshore/Offshore/Georgia) fields.
    # Edit/add entries here — no code changes needed.
    "ctr_tracker_locations": {
        "Company Shared Costs":  {"project_code": "FMA-SHARE",       "tracker_location": "Offshore"},
        "Central Azeri":         {"project_code": "FMA0026-CAP",     "tracker_location": "Offshore"},
        "West Azeri":            {"project_code": "FMA0027-WAP",     "tracker_location": "Offshore"},
        "East Azeri":            {"project_code": "FMA0028-EA",      "tracker_location": "Offshore"},
        "Deep Water Gunashli":   {"project_code": "FMA0029-DWGP",    "tracker_location": "Offshore"},
        "Shah Deniz":            {"project_code": "FMA0030-SD",      "tracker_location": "Offshore"},
        "Chirag 1":              {"project_code": "FMA0031-CHG1",    "tracker_location": "Offshore"},
        "West Chirag":           {"project_code": "FMA0032-WCH",     "tracker_location": "Offshore"},
        "Sangachal Terminal":    {"project_code": "FMA0033-ST",      "tracker_location": "Onshore"},
        "Azerbaijan Pipelines":  {"project_code": "FMA0034-AZPL",    "tracker_location": "Onshore"},
        "Georgia Pipelines":     {"project_code": "FMA0035-GEOPL",   "tracker_location": "Georgia"},
        "Offshore Projects":     {"project_code": "FMA0036-OFFSHPRJ", "tracker_location": "Offshore"},
        "Onshore Projects":      {"project_code": "FMA0037-SHDPRJ",  "tracker_location": "Onshore"},
        "Shah Deniz Bravo":      {"project_code": "FMA0062-SDB",     "tracker_location": "Offshore"},
        "ACE (Azeri-Central-East) Project": {"project_code": "FMA0119-ACE", "tracker_location": "Offshore"},
    },

    # Company name -> Project Code, matched case-insensitively against the
    # CTR's own Client field. Takes priority over ctr_tracker_locations —
    # some companies always use the same project code regardless of which
    # site/location the CTR is actually for. Edit/add entries here — no
    # code changes needed. (Verified against the real tracker's own
    # historical rows: Turan Drilling -> AZE0104, CDC -> AZE0129.)
    "ctr_tracker_companies": {
        "Turan Drilling": "AZE0104",
        "CDC":            "AZE0129",
        "Caspian Drilling Company":        "AZE0129",
        "Encotec":                         "AZE0078",
        "SMO":                             "AZE0151-WREP / AZE0152-BTC",
        "Socar Fugro":                     "AZE0045",
        "Khazar Engineering/Fabrication":  "AZE0048",
        "Wood Group":                      "AZE0101",
        "RAPID SOLUTIONS LTD":             "AZE0061",
        "Caspian Marine Services":         "AZE0055",
        "PD&MS":                           "AZE0082",
    },

    # Clients whose Project Code comes from the site (Location) list above: those FMA… codes are BP's. Only a CTR
    # whose Client is in this list gets a Project Code from its Location; for any other client the code comes from
    # ctr_tracker_companies, and when that has none the field stays empty (shown in red). A client in both lists
    # uses the Location code (BP wins). Add another company here when it gets its own site list.
    "ctr_tracker_location_clients": ["BP", "BP Exploration (Caspian Sea)", "BP Exploration (Shah Deniz)"],

    # Purchase orders (CTR Tracker, "Purchase orders" section). Column letters of the tracker sheet a PO is written
    # into (the row of the CTR the user picks) and the printed labels of the SAP purchase-order PDF the reader looks
    # for. Edit here, not in code, if the tracker or the PO layout changes. The company column is the tracker's own
    # "Company Name & Location" (ctr_tracker.col_client).
    "ctr_tracker_po": {
        "col_po_number": "H",    # POBackbone — the PO number
        "col_po_line":   "I",    # PO Line Number (the PO item number)
        "col_company":   "C",
        "col_account":   "M",    # Account Assignment
        "col_delivery":  "Q",    # the PO's Delivery Date (the tracker's "PO Valid from")
        "col_value":     "T",    # PO value, in the PO's own currency (the row's Currency column says which)
        "col_po_type":   "E",    # Type of PO — typed by the user, not on the PDF
        "col_delivery_to": "R",  # PO Valid to — the second date of "Delivery Date: 23-DEC-2025 TO 31-DEC-2026"
        "col_po_status": "W",    # PO Status — set to the closed value when the PO says it has been closed
        "closed_value":  "CLOSED",
        # The sentence a closed SAP PO prints. The reader compares the PO text with it (RapidFuzz, capitals and
        # spacing ignored): a score of at least closed_match is "closed"; a "closed" word near PO / purchase order
        # that scores lower — or sits in a sentence with a negation — is "unsure" and the user is asked.
        "closed_phrase": "THIS PO HAS BEEN CLOSED - ALL REQUIREMENTS HAVE BEEN FULFILLED",
        "closed_match":  88,
        # PD&MS purchase orders (one PO = one CTR; the PO number is this prefix + the printed Order No, zeros kept)
        # Standard POs are checked against the uploaded pricebook (ctr_tools/pricebook.py): a PO's UoM names mapped to
        # the pricebook's (HR is HUR there), the description similarity (%) that counts as the same, the price tolerance.
        "pricebook_uom_aliases":   {"HR": "HUR", "HRS": "HUR", "HOUR": "HUR", "HOURS": "HUR", "H": "HUR", "DAYS": "DAY", "D": "DAY", "EACH": "EA", "PC": "EA", "PCS": "EA", "PIECE": "EA", "MONTH": "MON", "MTH": "MON", "WEEK": "WEE", "WK": "WEE", "KGS": "KG", "LTR": "L", "LT": "L", "TON": "TNE", "M2": "MTK", "M3": "MTQ"},
        "pricebook_desc_min":      90,
        "pricebook_price_tolerance": 0.005,
        "pdms_po_prefix":   "PO-",
        "pdms_currencies":  {"MANATS": "AZN", "MANAT": "AZN", "DOLLARS": "USD", "US DOLLARS": "USD", "EUROS": "EUR"},
        "label_po_number":   "Purchase Order No:",
        "label_order_date":  "Order Date:",
        "label_currency":    "Currency:",
        "label_company":     "COMPANY:",
        "label_item_description": "Description:",
        "label_pricebook":   "Pricebook #",
        "label_account":     "Account Assignment:",
        "label_delivery":    "Delivery Date:",
        "label_total":       "Total Purchase Order Amount",
        "suggestions":       8,
        "default_types":     ["CONTRACT", "LIMIT", "LIMIT/FIX", "STANDARD", "STANDARD/FIX"],   # first Type of PO suggestions
    },

    # MR vs CTR Comparator: the PO check in front of each ticked MR sheet (compared with the CTR Tracker through the
    # MR lookup). "po_cell" is the cell of the MR page that holds the PO number (then the PO title, after spaces).
    "mr_po_check": {
        "po_cell": "E3",
    },

    # PO company (as printed on the PO) -> the short name the tracker's Company column uses. Matched ignoring
    # capitals and a trailing LIMITED / LTD. Edited in Settings.
    "ctr_tracker_po_companies": {
        "AZERBAIJAN INTERNATIONAL OPERATING CO.":   "AIOC",
        "BP EXPLORATION (SHAH DENIZ)":               "BPSD",
        "BP EXPLORATION (CASPIAN SEA)":              "BPCS",
        "THE BAKU-TBILISI-CEYHAN PIPELINE COMPANY":  "BTC",
        "GEORGIAN PIPELINE COMPANY":                 "GPC",
        "PD&MS ENERGY (AZERBAIJAN)":                 "PD&MS",
        "CASPIAN DRILLING COMPANY":                  "CDC",
    },

    # The "Additional Information / Type of Scaffold System / TRANSPORT"
    # block that the v1.0.9 CTR Request form carries alongside the line-item
    # table (columns U:AA, rows 3-29 in that revision; columns B:P below the
    # line items in the older hand-filled forms). Nothing here is addressed
    # by fixed cell: the block is located by searching for its own label
    # text and then reading relative to that, since it has already moved
    # once and a request form without the block at all (pre-1.0.9) must
    # parse as "no extras" rather than as an error.
    "ctr_request_extras": {
        "search_max_row": 400,
        "search_max_col": 45,
        "label_additional_info": "Additional Information",
        "label_transport": "TRANSPORT",
        "label_transport_type": "Type of Transport",
        "label_transport_qty": "Quantity",
        "label_transport_duration": "Duration",
        "label_scaffold_header": "Type of Scaffold System",
        # A scaffold entry is any cell inside the block whose text mentions
        # this word (e.g. "Conventional Scaffold", "System Scaffold") other
        # than the block's own "Type of Scaffold System" heading; the
        # tonnage is the first number in the few cells to its right, and
        # the unit is the text cell immediately before that number.
        "scaffold_keyword": "scaffold",
        "scaffold_value_span": 4,
        # An Additional Information line counts as requested only when its
        # value cell reads exactly this (case-insensitive) — the form's
        # other option is the literal "Not Required", which must not match
        # on a substring test.
        "required_value": "Required",
        "option_values": ["Required", "Not Required"],
        "max_block_rows": 24,
        "max_blank_streak": 4,
    },

    # Rates for the transport types a CTR Request can ask for. The request
    # form only says *what* and *how many/how long* — the AZN rate, the
    # mark-up and the duration's unit are commercial figures that live
    # here, seeded from a real CTR (see TEST_Files/3rd + scaffold). One
    # requested transport type can expand into several CTR lines (a minibus
    # bills the vehicle+driver and its fuel separately, and only the former
    # carries mark-up). A type with no entry here still gets a line — using
    # the requested wording, "_default"'s mark-up and a 0.00 rate — so it
    # shows up in the UI to be priced by hand rather than disappearing.
    "transport_rates": {
        "_default": [
            {"rate_azn": 0.0, "markup": 0.05, "uom": "Days"}
        ],
        "Mini Bus": [
            {"description": "Minibus+driver",  "rate_azn": 110.0, "markup": 0.05, "uom": "Days"},
            {"description": "Fuel for minibus", "rate_azn": 10.0, "markup": 0.0,   "uom": "Days"}
        ],
        "Truck": [
            {"description": "Truck", "rate_azn": 135.0, "markup": 0.05, "uom": "Trips"}
        ],
    },

    # Scaffold requested as a tonnage in the extras block becomes an
    # ordinary USD Plant & Equipment line — scaffold is equipment, and a
    # hand-made scaffold CTR shows it as one: name, tonnage, TON. Only the
    # unit fallback lives here, used when the request's own unit cell is
    # blank; the rate and duration come from the pricebook match and the
    # user, like any other equipment line.
    "scaffold": {
        "default_uom": "TON",
    },

    "ctr_request": {
        "sheet_name": "CTR_REQUEST",
        "data_start_row": 13,
        "row_requester":         5, "col_requester":         3,
        "row_client":            5, "col_client":           11,
        "row_date_of_survey":    6, "col_date_of_survey":    3,
        "row_job_id_ref":        6, "col_job_id_ref":       11,
        "row_surveyor":          7, "col_surveyor":          3,
        "row_project_type":      7, "col_project_type":     11,
        "row_location":          8, "col_location":          3,
        "row_commencement_date": 8, "col_commencement_date": 11,
        "row_job_description":   9, "col_job_description":   3,
        # The request's Comments box — merged O6:Q8, so the text lives in
        # its top-left cell O6. Same position on the 1.0.8 and 1.0.9 forms.
        "row_comments":          6, "col_comments":         15,
        "manpower_desc_col":          2,
        "manpower_qty_col":           3,
        "manpower_working_days_col":  4,
        "manpower_shift_col":         5,
        "manpower_status_col":        6,
        "manpower_encoding_col":      7,
        "equip_stock_code_col":     8,
        "equip_desc_col":            9,
        "equip_rechargability_col": 10,
        "equip_uom_col":            11,
        "equip_qty_col":            12,
        "equip_days_col":           13,
        "cons_stock_code_col":     14,
        "cons_desc_col":           15,
        "cons_uom_col":            16,
        "cons_qty_col":            17,
        "cons_rechargability_col": 18,
    },
}


def _copy_default(value):
    """Shallow-copies a _DEFAULTS section so callers can't mutate the
    module-level defaults through the returned config."""
    if isinstance(value, dict):
        return dict(value)
    if isinstance(value, list):
        return list(value)
    return value


def _seed_user_copy() -> None:
    """First use: copy the shipped file to the user's data folder (byte for byte, so its layout and comments stay)."""
    if _CONFIG_PATH.exists() or not _SHIPPED_CONFIG_PATH.exists():
        return
    try:
        _CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(_SHIPPED_CONFIG_PATH, _CONFIG_PATH)
    except OSError as exc:
        log.warning("Could not create %s from the shipped file: %s", _CONFIG_PATH, exc)


def _read_config_file(path: Path) -> dict:
    with Path(path).open("r", encoding="utf-8") as fh:
        data = json.load(fh)
    if not isinstance(data, dict):
        raise ValueError("a JSON object was expected")
    return data


def load_config() -> dict:
    """
    Load the user's template_config.json (created from the shipped one on first use), merging file values over
    _DEFAULTS section by section. Unknown keys in the file are included as-is. A user file that cannot be read
    falls back to the shipped file, then to the built-in defaults.
    """
    _seed_user_copy()
    data = None
    for path in (_CONFIG_PATH, _SHIPPED_CONFIG_PATH):
        if not Path(path).exists():
            continue
        try:
            data = _read_config_file(path)
            break
        except Exception as exc:
            log.warning("Could not load %s (%s)%s", path, exc,
                        " — trying the shipped file." if path == _CONFIG_PATH else " — using built-in defaults.")
    if data is None:
        return {k: _copy_default(v) for k, v in _DEFAULTS.items()}

    result: dict = {}
    for section, defaults in _DEFAULTS.items():
        if isinstance(defaults, dict):
            result[section] = {**defaults, **data.get(section, {})}
        else:
            # A list-shaped section (e.g. ctr_tracker_job_types) — the
            # file's own list replaces the default outright rather than
            # merging key-by-key, since a list has no keys to merge on.
            result[section] = data[section] if section in data else _copy_default(defaults)
    # Pass through any extra top-level sections from the file
    for section, values in data.items():
        if section not in result and not section.startswith("_"):
            result[section] = values
    return result


# Module-level singleton — import as `from ctr_tools.config import CFG`
CFG: dict = load_config()


def reload_word_proposal_config() -> dict:
    """Re-read the "word_proposal" block of template_config.json into CFG (an edit of the file applies without restarting).
    Only that block changes; the template positions stay as loaded. Raises ValueError when the file cannot be read,
    and CFG is then left exactly as it was."""
    try:
        with _CONFIG_PATH.open("r", encoding="utf-8") as fh:
            data = json.load(fh)
    except Exception as exc:
        raise ValueError(f"{_CONFIG_PATH.name} could not be read ({exc})") from exc
    if not isinstance(data, dict) or not isinstance(data.get("word_proposal", {}), dict):
        raise ValueError(f"{_CONFIG_PATH.name} has no usable “word_proposal” section")
    CFG["word_proposal"] = {**_DEFAULTS.get("word_proposal", {}), **data.get("word_proposal", {})}
    return CFG["word_proposal"]


# ── the CTR Tracker's company -> Project Code list (edited in Settings) ──────────────────────────────────────

def _shipped_dict(key: str) -> dict:
    """A dict section of the shipped file (the built-in default when it cannot be read)."""
    try:
        value = _read_config_file(_SHIPPED_CONFIG_PATH).get(key)
    except Exception:
        value = None
    return dict(value) if isinstance(value, dict) else dict(_DEFAULTS.get(key, {}))


def _reload_dict(key: str) -> dict:
    """Re-read one dict section of the user's copy into CFG, so an edit (or a restored file) applies at once.
    Raises ValueError when the file cannot be read; CFG is then left as it was."""
    try:
        data = _read_config_file(_CONFIG_PATH)
    except Exception as exc:
        raise ValueError(f"{_CONFIG_PATH.name} could not be read ({exc})") from exc
    value = data.get(key)
    CFG[key] = dict(value) if isinstance(value, dict) else dict(_DEFAULTS.get(key, {}))
    return CFG[key]


def _save_dict(key: str, entries: dict) -> None:
    """Write one string -> string section into the user's template_config.json (every other setting kept, file
    replaced in one step) and apply it at once. Raises ValueError if the file cannot be read (nothing is written)
    and OSError if it cannot be saved."""
    _seed_user_copy()
    try:
        data = _read_config_file(_CONFIG_PATH)
    except Exception as exc:
        raise ValueError(f"{_CONFIG_PATH.name} could not be read ({exc})") from exc
    data[key] = {str(k): str(v) for k, v in entries.items()}
    tmp = _CONFIG_PATH.with_name(_CONFIG_PATH.name + ".tmp")
    try:
        tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        tmp.replace(_CONFIG_PATH)
    finally:
        tmp.unlink(missing_ok=True)
    CFG[key] = dict(data[key])
    log.info("Settings saved: %s now has %d entr%s (%s)", key, len(data[key]), "y" if len(data[key]) == 1 else "ies",
             _CONFIG_PATH.name)


def _save_list(key: str, items: list[str]) -> None:
    """Like _save_dict, for a list-of-strings section (every other setting kept, file replaced in one step, applied at
    once). Raises ValueError if the file cannot be read (nothing is written) and OSError if it cannot be saved."""
    _seed_user_copy()
    try:
        data = _read_config_file(_CONFIG_PATH)
    except Exception as exc:
        raise ValueError(f"{_CONFIG_PATH.name} could not be read ({exc})") from exc
    data[key] = [str(x) for x in items]
    tmp = _CONFIG_PATH.with_name(_CONFIG_PATH.name + ".tmp")
    try:
        tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        tmp.replace(_CONFIG_PATH)
    finally:
        tmp.unlink(missing_ok=True)
    CFG[key] = list(data[key])
    log.info("Settings saved: %s now has %d entries (%s)", key, len(data[key]), _CONFIG_PATH.name)


def add_tracker_location_client(name: str) -> None:
    """Add a client to the list whose Project Code comes from the Location (BP's list). The list in the user's file is
    kept as it is (a file without the key starts from the built-in list); a name already there (capitals ignored) is not added twice."""
    name = name.strip()
    if not name:
        return
    try:
        current = _read_config_file(_CONFIG_PATH).get("ctr_tracker_location_clients")
    except Exception:
        current = None
    current = [str(c) for c in current] if isinstance(current, list) else [str(c) for c in _DEFAULTS["ctr_tracker_location_clients"]]
    if name.lower() not in {c.strip().lower() for c in current}:
        _save_list("ctr_tracker_location_clients", current + [name])


def shipped_tracker_companies() -> dict:
    return _shipped_dict("ctr_tracker_companies")


def reload_tracker_companies() -> dict:
    return _reload_dict("ctr_tracker_companies")


def save_tracker_companies(companies: dict) -> None:
    _save_dict("ctr_tracker_companies", companies)


def shipped_po_companies() -> dict:
    return _shipped_dict("ctr_tracker_po_companies")


def reload_po_companies() -> dict:
    return _reload_dict("ctr_tracker_po_companies")


def save_po_companies(companies: dict) -> None:
    _save_dict("ctr_tracker_po_companies", companies)


# ── the user's copy: what differs from the shipped file, and the Settings buttons ────────────────────────────

def _leaf_paths(obj, prefix=()):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from _leaf_paths(v, prefix + (k,))
    else:
        yield prefix, obj


def differs_from_shipped() -> tuple[int, int]:
    """(values the user's copy has changed, values of the shipped file the user's copy lacks). (0, 0) = the same."""
    try:
        ship, mine = _read_config_file(_SHIPPED_CONFIG_PATH), _read_config_file(_CONFIG_PATH)
    except Exception:
        return 0, 0
    mine_leaves = dict(_leaf_paths(mine))
    changed = missing = 0
    for path, value in _leaf_paths(ship):
        if path[:1] == ("_comment",) or path[0].startswith("_"):
            continue
        if path not in mine_leaves:
            missing += 1
        elif mine_leaves[path] != value:
            changed += 1
    return changed, missing


def _is_note(path: tuple) -> bool:
    """A "_comment" (or any top-level "_…" note) is not a setting."""
    return path[0].startswith("_") or str(path[-1]).startswith("_comment")


def config_differences() -> list[dict]:
    """Every setting where the user's copy and the shipped file differ, for the Merge shipped list:
    {"path": (keys…), "mine": value (None when the copy lacks it), "shipped": value, "kind": "new" | "changed"}.
    A list or a number is one setting. Notes ("_comment") are left out."""
    ship, mine = _read_config_file(_SHIPPED_CONFIG_PATH), _read_config_file(_CONFIG_PATH)
    mine_leaves = dict(_leaf_paths(mine))
    out = []
    for path, value in _leaf_paths(ship):
        if not path or _is_note(path):
            continue
        if path not in mine_leaves:
            out.append({"path": path, "mine": None, "shipped": value, "kind": "new"})
        elif mine_leaves[path] != value:
            out.append({"path": path, "mine": mine_leaves[path], "shipped": value, "kind": "changed"})
    return out


def _set_path(root: dict, path: tuple, value) -> bool:
    node = root
    for key in path[:-1]:
        nxt = node.get(key)
        if nxt is None:
            nxt = node[key] = {}
        if not isinstance(nxt, dict):
            return False                      # a value sits where the shipped file has a section: left alone
        node = nxt
    node[path[-1]] = copy.deepcopy(value)
    return True


def _merge_missing(into: dict, ship: dict) -> int:
    n = 0
    for k, v in ship.items():
        if k not in into:
            into[k] = v
            n += sum(1 for _ in _leaf_paths(v)) or 1
        elif isinstance(v, dict) and isinstance(into[k], dict):
            n += _merge_missing(into[k], v)
    return n


def merge_shipped_config(paths=None) -> int:
    """Without `paths`: add the settings of the shipped file the user's copy does not have yet (a newer version brings
    some); the user's own values are kept. With `paths` (from config_differences): take exactly those settings from
    the shipped file, a changed value included. The caller backs the file up first. Returns how many values were set."""
    ship, mine = _read_config_file(_SHIPPED_CONFIG_PATH), _read_config_file(_CONFIG_PATH)
    if paths is not None:
        ship_leaves = dict(_leaf_paths(ship))
        added = sum(1 for p in paths if p in ship_leaves and _set_path(mine, tuple(p), ship_leaves[p]))
        if added:
            _CONFIG_PATH.write_text(json.dumps(mine, indent=2, ensure_ascii=False), encoding="utf-8")
        return added
    added = _merge_missing(mine, ship)
    if added:
        _CONFIG_PATH.write_text(json.dumps(mine, indent=2, ensure_ascii=False), encoding="utf-8")
    return added


def reset_to_shipped_config() -> None:
    """Replace the user's copy with the shipped file (the caller backs the old copy up first)."""
    _CONFIG_PATH.unlink(missing_ok=True)
    _seed_user_copy()


def check_user_config() -> str | None:
    """None when the user's copy is readable, else why not (Settings shows it; the app then runs on the shipped file)."""
    try:
        _read_config_file(_CONFIG_PATH)
    except Exception as exc:
        return str(exc)
    return None