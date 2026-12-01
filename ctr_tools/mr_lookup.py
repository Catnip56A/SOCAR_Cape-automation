"""
ctr_tools/mr_lookup.py

MR lookup for the CTR Tracker tab: an MR (material request) workbook names the CTR it belongs to, and the tracker
holds the purchase orders of that CTR. This module has no Qt:

  read_mr_ctrs(path)       the CTR number(s) an MR file names — the number written next to "Date of request" on each page
                           (the same reading the MR vs CTR Comparator uses); the file name is the fallback. An MR also
                           carries pages left over from earlier requests (CH-… / NCH-…) that name other CTRs: the MR's
                           own CTR is the one on its "Socar-Cape" page (else the first found) and is marked "primary".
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
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise MRError(f"{path.name} could not be opened as an Excel file ({exc}).") from exc
    try:
        for ws in wb.worksheets:
            ref = _ref_of_ws(ws)
            if ref:
                found.setdefault(ref, []).append(ws.title)
    finally:
        wb.close()
    if found:
        primary = next((ref for ref, pages in found.items() if any("socar" in p.lower() for p in pages)), next(iter(found)))
        return [{"ctr": ref, "pages": pages, "source": "pages", "primary": ref == primary} for ref, pages in found.items()]
    ref = find_ctr_ref([path.name])
    if ref:
        return [{"ctr": ref, "pages": [], "source": "file name", "primary": True}]
    return []


def find_pos(ctr: str, rows: list[dict]) -> list[dict]:
    """The tracker rows whose CTR number is `ctr` (a revision such as CTR-26-319R1 counts), in tracker order."""
    want = ctr_base(ctr)
    return [r for r in rows if want and ctr_base(r.get("ctr") or "") == want]
