"""
ctr_tools/pricebook.py

The BP pricebook (Excel, "Item Details and Rates" + "Header Detail") and the check of a Standard purchase order's items
against it. No Qt, nothing is written.

  read_pricebook(path)   -> Pricebook: its number (Purchase Agreement Number), currency and one PBLine per item line.
  Pricebook.find(vendor_part_no, part_no_ext)  the lines with that Supplier Part No. AND Part Number Extension.
  check_item(item, currency, pricebooks)  -> Check: what differs between the PO item and its pricebook line — the unit
                         price, the UoM (HR on a PO is HUR in the pricebook: an editable list in the config), the
                         currency and the description (RapidFuzz similarity, with both texts for the user to see).

The settings (UoM names, the similarity that counts as the same description, the price tolerance) are config:
CFG["ctr_tracker_po"]["pricebook_uom_aliases" | "pricebook_desc_min" | "pricebook_price_tolerance"].
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from rapidfuzz import fuzz

from ctr_tools.config import CFG

log = logging.getLogger(__name__)


class PricebookError(ValueError):
    """The file is not a pricebook the reader understands (the message says what is missing)."""


@dataclass
class PBLine:
    sup:         str = ""          # Supplier Part No. / Reference
    ext:         str = ""          # Part Number Extension
    uom:         str = ""
    short:       str = ""          # BP Short Description
    long:        str = ""          # BP Long Description
    price:       float | None = None
    price_unit:  float = 1.0       # the price is for this many units
    action:      str = ""          # Unchanged / Add / Delete (a "Delete" line is not used)


@dataclass
class Pricebook:
    path:     str = ""
    number:   str = ""
    currency: str = ""
    name:     str = ""
    lines:    list[PBLine] = field(default_factory=list)

    def find(self, vendor_part_no: str, part_no_ext: str) -> list[PBLine]:
        sup, ext = norm_part(vendor_part_no), norm_part(part_no_ext)
        return [ln for ln in self.lines if ln.action.upper() != "DELETE" and norm_part(ln.sup) == sup
                and norm_part(ln.ext) == ext]


def norm_part(value) -> str:
    """A part number as text for comparing: 4.0 -> "4", " eq-gen-nor " -> "EQ-GEN-NOR"."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip().upper()


def _num(value) -> float | None:
    try:
        return float(str(value).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def read_pricebook(path: str | Path) -> Pricebook:
    path = Path(path)
    if not path.is_file():
        raise PricebookError(f"{path.name} was not found.")
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise PricebookError(f"{path.name} could not be opened as an Excel file ({exc}).") from exc
    try:
        if "Item Details and Rates" not in wb.sheetnames or "Header Detail" not in wb.sheetnames:
            raise PricebookError(f"{path.name} is not a BP pricebook (no 'Item Details and Rates' / 'Header Detail' sheet).")
        head = {str(r[0]).strip(): r[1] for r in wb["Header Detail"].iter_rows(values_only=True) if r and r[0]}
        pb = Pricebook(path=str(path), number=norm_part(head.get("Purchase Agreement Number")),
                       currency=str(head.get("Currency Code") or "").strip().upper(),
                       name=str(head.get("Catalog Name") or "").strip())
        if not pb.number or not pb.currency:
            raise PricebookError(f"{path.name}: the Header Detail sheet has no Purchase Agreement Number / Currency Code.")
        cols: dict[str, int] = {}
        in_data = False
        for row in wb["Item Details and Rates"].iter_rows(values_only=True):
            first = str(row[0]).strip() if row and row[0] is not None else ""
            if first.startswith("Field Description"):
                cols = {str(v).strip(): i for i, v in enumerate(row) if v}
                continue
            if first.startswith("Field Guidance"):
                in_data = True
                continue
            if not in_data or not cols:
                continue

            def get(name, row=row):
                i = cols.get(name)
                return row[i] if i is not None and i < len(row) else None
            sup, ext = get("Supplier Part No. / Reference"), get("Part Number Extension")
            if sup in (None, "") and ext in (None, ""):
                continue
            unit = _num(get("Price Unit")) or 1.0
            pb.lines.append(PBLine(
                sup=norm_part(sup), ext=norm_part(ext), uom=norm_part(get("UOM")),
                short=str(get("BP Short Description") or "").strip(), long=str(get("BP Long Description") or "").strip(),
                price=_num(get("Unit Price")), price_unit=unit, action=str(get("Action") or "").strip()))
        if not cols or not pb.lines:
            raise PricebookError(f"{path.name}: no item lines were found in 'Item Details and Rates'.")
    finally:
        wb.close()
    log.info("Pricebook read: %s number=%s currency=%s lines=%d", path.name, pb.number, pb.currency, len(pb.lines))
    return pb


@dataclass
class Check:
    status:  str = "ok"            # ok | issues | no_part | no_pricebook | not_found
    issues:  list[str] = field(default_factory=list)      # what differs (shown red)
    details: list[str] = field(default_factory=list)      # every comparison with both values (shown on hover)
    desc_score: float | None = None


def _uom(value: str) -> str:
    aliases = {str(k).upper(): str(v).upper() for k, v in CFG["ctr_tracker_po"].get("pricebook_uom_aliases", {}).items()}
    v = norm_part(value)
    return aliases.get(v, v)


def _words(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").upper()).strip()


def check_item(item, currency: str, pricebooks: dict[str, Pricebook]) -> Check:
    """Compare one Standard PO item (a po.POItem) with its pricebook line."""
    cfg = CFG["ctr_tracker_po"]
    res = Check()
    number = norm_part(item.pricebook)
    pb = pricebooks.get(number)
    if pb is None:
        res.status = "no_pricebook"
        res.issues.append(f"Pricebook {number or '(none on the PO)'} is not loaded — this item is not checked.")
        return res
    if not item.vendor_part_no or not item.part_no_ext:
        res.status = "no_part"
        res.details.append("No Vendor Part No / Part No Extension on this item: it is not a catalogue item, so it is "
                           "not checked against the pricebook.")
        return res
    found = pb.find(item.vendor_part_no, item.part_no_ext)
    if not found:
        res.status = "not_found"
        res.issues.append(f"Not in pricebook {pb.number}: Vendor Part No {item.vendor_part_no}, extension {item.part_no_ext}.")
        return res
    line = found[0]
    res.details.append(f"Pricebook {pb.number} ({pb.currency}), line Supplier Part No {line.sup} / {line.ext}"
                       + (f" — {len(found)} lines match, the first is used" if len(found) > 1 else ""))
    ok = True
    if currency and pb.currency and currency.upper() != pb.currency:
        ok = False
        res.issues.append(f"Currency: PO {currency.upper()}, pricebook {pb.currency}.")
    res.details.append(f"Currency: PO {currency.upper()}, pricebook {pb.currency} — {'same' if ok else 'DIFFERENT'}")
    po_uom, pb_uom = _uom(item.uom), _uom(line.uom)
    if po_uom != pb_uom:
        res.issues.append(f"UoM: PO {item.uom}, pricebook {line.uom}.")
    res.details.append(f"UoM: PO {item.uom}, pricebook {line.uom} — {'same' if po_uom == pb_uom else 'DIFFERENT'}")
    tol = float(cfg.get("pricebook_price_tolerance", 0.005))
    unit_price = line.price / line.price_unit if line.price is not None and line.price_unit else None
    if item.unit_price is None or unit_price is None:
        res.details.append("Unit price: could not be compared (missing on the PO or in the pricebook).")
    elif abs(item.unit_price - unit_price) > tol:
        res.issues.append(f"Unit price: PO {item.unit_price:,.2f}, pricebook {unit_price:,.2f}.")
        res.details.append(f"Unit price: PO {item.unit_price:,.2f}, pricebook {unit_price:,.2f} — DIFFERENT")
    else:
        res.details.append(f"Unit price: PO {item.unit_price:,.2f}, pricebook {unit_price:,.2f} — same")
    short_po = re.split(r"Long Description:|Vendor Text:", item.description or "")[0].strip()    # the short description only
    po_desc, pb_desc = _words(short_po), _words(line.short)
    res.desc_score = fuzz.ratio(po_desc, pb_desc) if po_desc and pb_desc else None
    need = float(cfg.get("pricebook_desc_min", 90))
    if res.desc_score is None:
        res.details.append("Description: missing on the PO or in the pricebook.")
    else:
        same = res.desc_score >= need
        if not same:
            res.issues.append(f"Description only {res.desc_score:.0f} % alike (need {need:.0f} %).")
        res.details.append(f"Description: PO “{short_po}” — pricebook “{line.short}” — {res.desc_score:.0f} % alike"
                           f" ({'same' if same else 'DIFFERENT'}; need {need:.0f} %)")
    res.status = "issues" if res.issues else "ok"
    return res
