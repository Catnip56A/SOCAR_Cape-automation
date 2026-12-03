"""
ctr_tools/mr_lookup.py

MR lookup for the CTR Tracker tab: an MR (material request) workbook names the CTR it belongs to, and the tracker
holds the purchase orders of that CTR. This module has no Qt:

  read_mr_ctrs(path)       the CTR number(s) an MR file names — the number written next to "Date of request" on each page
                           (the same reading the MR vs CTR Comparator uses); the file name is the fallback. An MR also
                           carries pages left over from earlier requests (CH-… / NCH-…) that name other CTRs: the MR's
                           own CTR is the one on its "Socar-Cape" page (else the first found on a visible page) and is
                           marked "primary". Hidden / very hidden pages are marked "(hidden)".
  find_pos(ctr, rows)      the tracker rows of that CTR (any revision, any currency), each with its PO — rows as read
                           by tracker_fast.read_tracker_rows. Read only: nothing is written anywhere.
"""

from __future__ import annotations

import logging
from pathlib import Path

import openpyxl

from comparator.sheet_parser import _ref_of_ws, find_ctr_ref
from ctr_tools.po import ctr_base

log = logging.getLogger(__name__)


class MRError(ValueError):
    """The MR file could not be read (the message says why)."""


def read_mr_ctrs(path: str | Path) -> list[dict]:
    """[{"ctr": "CTR-26-319", "pages": ["Socar-Cape", ...], "source": "pages" | "file name", "primary": bool}] in the
    order the CTRs first appear; exactly one is primary (the CTR of the Socar-Cape page, else the first). A page with
    no CTR number is ignored; when no page has one the file name is tried."""
    path = Path(path)
    if not path.is_file():
        raise MRError(f"{path.name} was not found.")
    found: dict[str, list[str]] = {}
    hidden_pages: set[str] = set()
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise MRError(f"{path.name} could not be opened as an Excel file ({exc}).") from exc
    try:
        for ws in wb.worksheets:
            ref = _ref_of_ws(ws)
            if ref:
                found.setdefault(ref, []).append(ws.title)
                if getattr(ws, "sheet_state", "visible") != "visible":
                    hidden_pages.add(ws.title)       # "hidden", or "veryHidden" (Excel's Unhide list does not show it)
    finally:
        wb.close()
    if found:
        def visible(pages):
            return [p for p in pages if p not in hidden_pages]
        # the MR's own CTR: the Socar-Cape page, else the first CTR on a visible page, else the first found
        primary = next((ref for ref, pages in found.items() if any("socar" in p.lower() for p in visible(pages))),
                       next((ref for ref, pages in found.items() if visible(pages)), next(iter(found))))
        return [{"ctr": ref, "pages": [p + (" (hidden)" if p in hidden_pages else "") for p in pages],
                 "source": "pages", "primary": ref == primary} for ref, pages in found.items()]
    ref = find_ctr_ref([path.name])
    if ref:
        return [{"ctr": ref, "pages": [], "source": "file name", "primary": True}]
    return []


def find_pos(ctr: str, rows: list[dict]) -> list[dict]:
    """The tracker rows whose CTR number is `ctr` (a revision such as CTR-26-319R1 counts), in tracker order."""
    want = ctr_base(ctr)
    return [r for r in rows if want and ctr_base(r.get("ctr") or "") == want]


# ── The PO check of one MR sheet (MR vs CTR Comparator) ────────────────────────────────────────────────────────────

def split_mr_po(raw) -> tuple[str, list[str]]:
    """The PO an MR page names in its PO cell: ("4301489488", ["7", "8"]) for "4301489488-7-8        2026 EA RAT …"
    (the number, then the lines after dashes; the title after the spaces is ignored). ("", []) when the cell is empty."""
    words = str(raw or "").split()
    if not words:
        return "", []
    head = words[0]
    po, *lines = head.split("-")
    if po.upper() == "PO" and lines:                    # PD&MS: "PO-0000004331"
        po, *lines = lines
    return po.strip(), [x.strip() for x in lines if x.strip()]


def _po_key(po) -> str:
    """A PO number as compared: capitals, no "PO-" prefix, no leading zeros ("0000004331" = "PO-0000004331")."""
    s = str(po or "").strip().upper()
    if s.startswith("PO-"):
        s = s[3:]
    return s.lstrip("0") or s


def _line_key(line) -> str:
    s = str(line if line is not None else "").strip()
    return s[:-2] if s.endswith(".0") else s


def check_mr_po(raw, ctr: str | None, rows: list[dict], closed_value: str = "CLOSED") -> dict:
    """Checks the PO written on one MR page against the tracker. `raw` = the PO cell, `ctr` = the CTR the page names,
    `rows` = tracker rows (tracker_fast.read_tracker_rows). Returns {"state": "ok" | "bad" | "unsure", "closed": bool,
    "lines": [str]} — `lines` say what is right / wrong (the tooltip):
      ok      the PO is on the tracker rows of that CTR, and so is every line the cell names
      bad     the PO is not there, or a line named in the cell is not
      unsure  nothing to compare (no PO in the cell, no CTR on the page) or the cell names no line but the tracker has some
    closed: a matching tracker row says the PO is closed (PO Status = closed_value) — shown with a ⚠."""
    po, lines = split_mr_po(raw)
    out = {"state": "unsure", "closed": False, "lines": []}
    if not po:
        out["lines"].append("? The PO cell of this page is empty.")
        return out
    if not ctr:
        out["lines"].append(f"? PO {po}: this page names no CTR number, so the tracker rows cannot be found.")
        return out
    ctr_rows = find_pos(ctr, rows)
    same = [r for r in ctr_rows if _po_key(r.get("po")) == _po_key(po)]
    if not same:
        have = sorted({str(r["po"]) for r in ctr_rows if r.get("po")})
        out["state"] = "bad"
        out["lines"].append(f"✖ PO {po} is not on {ctr} in the tracker."
                            + (f" That CTR has: {', '.join(have)}." if have else " That CTR has no PO there."))
        return out
    where = ", ".join(f"row {r['row']}" + (f" rev {r['revision']}" if r.get("revision") else "") for r in same[:4])
    out["lines"].append(f"✔ PO {po} is on {ctr} in the tracker ({where}{'…' if len(same) > 4 else ''}).")
    have_lines = {_line_key(r.get("line")) for r in same if _line_key(r.get("line"))}
    state = "ok"
    if lines:
        for ln in lines:
            if _line_key(ln) in have_lines:
                out["lines"].append(f"✔ line {ln} is in the tracker.")
            else:
                state = "bad"
                out["lines"].append(f"✖ line {ln} is not in the tracker (lines there: "
                                    f"{', '.join(sorted(have_lines, key=lambda x: (len(x), x))) or 'none'}).")
        used = [r for r in same if _line_key(r.get("line")) in {_line_key(x) for x in lines}] or same
    else:
        used = same
        if have_lines:
            state = "unsure"
            out["lines"].append("? The cell names no line, but the tracker has lines "
                                f"{', '.join(sorted(have_lines, key=lambda x: (len(x), x)))}.")
    shut = {str(r["po_status"]).strip().upper() for r in used if r.get("po_status")}
    if closed_value and closed_value.strip().upper() in shut:
        out["closed"] = True
        out["lines"].append(f"⚠ This PO is {closed_value} in the tracker (PO Status).")
    out["state"] = state
    return out
