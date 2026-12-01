"""
ctr_tools/po.py

Purchase orders for the CTR Tracker (the "Purchase orders" section of the CTR Tracker tab).

  read_po(path)            reads a SAP purchase-order PDF (the text layer; no OCR) into a POData — one POItem per PO
                           item. One PO item normally belongs to one CTR, i.e. one tracker row.
  short_company(name)      the short name the tracker's Company column uses (AIOC, BPCS …), from the editable list
                           CFG["ctr_tracker_po_companies"]; None when the company is not in the list.
  suggest_rows(item, rows) ranks tracker rows as candidates for a PO item from its DESCRIPTION only: a CTR number
                           written in it (exact), then the rows with the most alike description (RapidFuzz).
                           Suggestions only — the user always picks the row, by description or by CTR number.
  read_ctr_pricebook(path) the "Pricebook #" of a generated CTR file, to compare with the PO's.

The labels the reader looks for are config (CFG["ctr_tracker_po"]); the tracker columns the writer fills are in the
same section (tracker_fast.write_pos_fast does the writing). Nothing here touches the tracker file.
"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from rapidfuzz import fuzz, process, utils

from ctr_tools.config import CFG

log = logging.getLogger(__name__)

_MONTHS = {m: i for i, m in enumerate(
    ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"], 1)}
_DATE_RE = re.compile(r"(\d{1,2})-([A-Za-z]{3})-(\d{4})")
_MONEY_RE = re.compile(r"(?<![\d.,])\d{1,3}(?:,\d{3})*\.\d{2}(?![\d])|(?<![\d.,])\d+\.\d{2}(?![\d])")


class POError(ValueError):
    """The file is not a purchase order the reader understands (the message says what is missing)."""


@dataclass
class POItem:
    number:           int = 1
    description:      str = ""
    pricebook:        str = ""
    master_agreement: str = ""
    account:          str = ""
    delivery:         date | None = None
    delivery_to:      date | None = None      # the "TO" date of "Delivery Date: 23-DEC-2025 TO 31-DEC-2026" (PO Valid to)
    amount:           float | None = None
    quantity:         float | None = None     # the item row "168.000 HR 53.20 8,937.60": quantity, UoM, unit price
    uom:              str = ""
    unit_price:       float | None = None
    vendor_part_no:   str = ""                # "Vendor Part No:" and "Part No Extension:" (Standard POs; the pricebook key)
    part_no_ext:      str = ""
    ctr_ref:          str = ""                # a CTR number written in the PO (CDC: "QUOTE#CTR-25-437") — a suggestion


@dataclass
class POData:
    path:        str = ""
    po_number:   str = ""
    order_date:  date | None = None
    currency:    str = ""
    company:     str = ""
    total:       float | None = None
    items:       list[POItem] = field(default_factory=list)
    notes:       list[str] = field(default_factory=list)    # things worth a warning (a total that does not add up …)
    kind:        str = "bp"        # "bp" (SAP purchase order of BP / AIOC …), "pdms" (PD&MS) or "cdc" (Caspian Drilling)
    revision:    str = ""          # the PO's revision: "Change 3" of a BP PO, "Rev. 1" of a CDC PO (information only)
    closed:      str = "no"        # "yes" (the PO says it is closed), "unsure" (looks like it, ask the user) or "no"
    closed_text: str = ""          # the text of the PO that made it "yes" / "unsure" (shown to the user)


def _parse_date(text: str) -> date | None:
    m = _DATE_RE.search(text or "")
    if not m:
        return None
    month = _MONTHS.get(m.group(2).upper())
    if month is None:
        return None
    try:
        return date(int(m.group(3)), month, int(m.group(1)))
    except ValueError:
        return None


def _money(text: str) -> float | None:
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


def _pdf_text(path: Path) -> str:
    try:
        from pypdf import PdfReader
    except ImportError as exc:    # pragma: no cover - declared dependency
        raise POError("Reading PO files needs the 'pypdf' package, which is not installed.") from exc
    try:
        reader = PdfReader(str(path))
        return "\n".join((page.extract_text() or "") for page in reader.pages)
    except Exception as exc:
        raise POError(f"{path.name} could not be read as a PDF ({exc}).") from exc


# ── "this PO has been closed" ────────────────────────────────────────────────────────────────────────────

_NEGATIONS = {"NOT", "NO", "NEVER", "UNTIL", "ONCE", "WHEN", "IF", "BEFORE", "UNLESS", "WILL", "SHALL", "MAY", "SHOULD",
              "CANNOT", "UNLESS", "AFTER", "UPON", "TO"}
_PO_WORDS = ("PO", "P.O.", "PURCHASE", "ORDER")


def _norm_words(text: str) -> list[str]:
    return re.sub(r"[^\w.\-]+", " ", (text or "").upper()).split()


def _source_text(text: str, key: str) -> str:
    """The line(s) of the PO, as printed, that hold the normalised words `key` (up to three wrapped lines)."""
    lines = [ln.strip() for ln in (text or "").splitlines() if ln.strip()]
    want = " ".join(_norm_words(key))
    best, found = 0.0, key
    for size in (1, 2, 3):
        for i in range(len(lines) - size + 1):
            chunk = " ".join(lines[i:i + size])
            norm = " ".join(_norm_words(chunk))
            score = fuzz.ratio(want, norm) if len(norm) <= 1.3 * len(want) else fuzz.partial_ratio(want, norm)
            if score > best + 0.01:
                best, found = score, chunk
    return re.sub(r"\s+", " ", found).strip()


def detect_closed(text: str) -> tuple[str, str]:
    """Does the PO say it has been closed? Returns (state, text): "yes" with the line of the PO that says so, "unsure"
    with the line holding a closed-like word near PO / purchase order (a false positive is possible), or ("no", "").
    The text is the PO's own line, as printed."""
    state, key = _detect_closed_words(text)
    return state, (_source_text(text, key) if key else "")


def _detect_closed_words(text: str) -> tuple[str, str]:
    cfg = CFG["ctr_tracker_po"]
    phrase = " ".join(_norm_words(cfg.get("closed_phrase", "")))
    need = float(cfg.get("closed_match", 88))
    words = _norm_words(text)
    if not words or not phrase:
        return "no", ""
    # 1. the printed sentence itself (a typo or a changed word still scores high)
    n = len(phrase.split())
    best = None
    if len(words) >= n:
        for i in range(0, len(words) - n + 1):
            win = " ".join(words[i:i + n])
            sc = fuzz.ratio(phrase, win)
            if best is None or sc > best[0]:
                best = (sc, i)
    # 2. any closed-like word with PO words near it
    for i, w in enumerate(words):
        closed_like = fuzz.ratio(w, "CLOSED") >= 80 or fuzz.ratio(w, "CLOSE") >= 80
        if not closed_like and fuzz.ratio(w, "COMPLETED") < 85:       # "completed" is never sure, only worth a look
            continue
        before = words[max(0, i - 6):i]                 # the PO words come first ("THIS PO HAS BEEN CLOSED")
        near_po = any(b in _PO_WORDS or fuzz.ratio(b, "PURCHASE") >= 85 for b in before)
        if not near_po:
            continue
        if "NOT" in before[-3:]:
            continue                          # "has NOT been closed" says the opposite
        snippet = " ".join(words[max(0, i - 4):i + 1])
        negated = any(b in _NEGATIONS for b in before[-4:])
        if closed_like and best is not None and best[0] >= need and not negated and best[1] <= i < best[1] + n:
            return "yes", " ".join(words[best[1]:best[1] + n])
        return "unsure", snippet
    if best is not None and best[0] >= need:
        # the sentence matches, but no separate "closed" word was found (OCR-like splits: "CL OSED"). The key word must
        # still be in there: "CANCELLED" or "COMPLETED" in an otherwise identical sentence is NOT a closed PO.
        win = " ".join(words[best[1]:best[1] + n])
        if fuzz.partial_ratio("CLOSED", win.replace(" ", "")) >= 85:
            return "yes", win
    return "no", ""


# ── PD&MS purchase orders ────────────────────────────────────────────────────────────────────────────────

def is_pdms_text(text: str) -> bool:
    return bool(re.search(r"Order\s+No\b", text)) and "Order Required By" in text and "TOTAL NET" in text


def _slash_date(text: str) -> date | None:
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text or "")
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))      # day / month / year
    except ValueError:
        return None


def parse_pdms_text(text: str, path: str = "") -> POData:
    """A PD&MS purchase order: one PO is one CTR, so all its lines are one item whose amount is TOTAL NET. The
    description, the account assignment and the pricebook are not part of it. Order No -> "PO-" + the number as
    printed (zeros kept); Order Required By -> the delivery date; "All Amounts in Manats" -> AZN."""
    cfg = CFG["ctr_tracker_po"]
    name = Path(path).name or "The file"
    po = POData(path=str(path), kind="pdms")
    po.closed, po.closed_text = detect_closed(text)
    m = re.search(r"Order\s+No\s*:?\s*(\d+)", text)
    if not m:
        raise POError(f"{name} does not look like a PD&MS purchase order (no Order No found).")
    po.po_number = f"{cfg.get('pdms_po_prefix', 'PO-')}{m.group(1)}"
    m = re.search(r"Date\s*(\d{1,2}/\d{1,2}/\d{4})", text)
    po.order_date = _slash_date(m.group(1)) if m else None
    m = re.search(r"(\d{1,2}/\d{1,2}/\d{4})\s*Order\s+Required\s+By", text) or \
        re.search(r"Order\s+Required\s+By\s*:?\s*(\d{1,2}/\d{1,2}/\d{4})", text)
    required = _slash_date(m.group(1)) if m else None
    cur_map = {str(k).upper(): str(v).upper() for k, v in cfg.get("pdms_currencies", {}).items()}
    # the printed words run together ("ManatsAll Amounts inDemirchi Tower"): look for a known currency word next to it
    keys = sorted(cur_map, key=len, reverse=True)
    alt = "|".join(re.escape(k) for k in keys)
    m = re.search(rf"({alt})\s*All\s+Amounts\s+in", text, re.I) or re.search(rf"All\s+Amounts\s+in\s*({alt})", text, re.I)
    po.currency = cur_map.get(m.group(1).upper(), "") if m else ""
    m = re.search(r"PD&MS\s+Energy\s*\([^)]*\)(?:\s*(?:LLC|Limited|Ltd))?", text)
    po.company = m.group(0).strip() if m else ""
    m = re.search(r"TOTAL\s+NET\s*([\d,]+\.\d{2})", text)
    po.total = _money(m.group(1)) if m else None
    missing = [n for n, v in (("currency", po.currency), ("company", po.company), ("TOTAL NET", po.total)) if not v and v != 0]
    if missing:
        raise POError(f"{name}: the PD&MS purchase order has no {', '.join(missing)} that could be read.")
    nets = [_money(x) for x in re.findall(r"^\s*\d+\s+[\d.,]+\s+\w+\s+[\d.,]+\s+([\d.,]+)\s*$", text, re.M)]
    if nets and abs(sum(n or 0 for n in nets) - po.total) > 0.005:
        po.notes.append(f"the lines add up to {sum(n or 0 for n in nets):,.2f} but TOTAL NET is {po.total:,.2f}")
    po.items.append(POItem(number=1, description="", delivery=required, amount=po.total))
    if required is None:
        po.notes.append("item 1 has no delivery date")
    return po


# ── CDC (Caspian Drilling Company) service purchase orders ───────────────────────────────────────────────

def is_cdc_text(text: str) -> bool:
    return "SERVICE PURCHASE ORDER" in text and "TOTAL ORDER VALUE" in text


_CDC_MONEY = r"\d{1,3}(?: \d{3})*\.\d{2}|\d+\.\d{2}"          # "7 690.48": a space separates the thousands


def _us_date(text: str) -> date | None:
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", text or "")
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(1)), int(m.group(2)))      # month / day / year
    except ValueError:
        return None


def parse_cdc_text(text: str, path: str = "") -> POData:
    """A CDC service purchase order: one PO is one CTR, so all its lines are one item whose amount is TOTAL ORDER VALUE.
    The PO number is printed "PO/25-3450" (as the tracker holds it); PO CREATION (month/day/year) is the PO's date."""
    name = Path(path).name or "The file"
    po = POData(path=str(path), kind="cdc")
    po.closed, po.closed_text = detect_closed(text)
    m = re.search(r"PO/\d{2}-\d+", text)
    if not m:
        raise POError(f"{name} does not look like a CDC purchase order (no PO/yy-nnnn number found).")
    po.po_number = m.group(0)
    m = re.search(r"PURCHASER\s+Name:\s*([^\n]+)", text)
    po.company = re.sub(r"\s+", " ", m.group(1)).strip() if m else ""
    m = re.search(rf"TOTAL\s+ORDER\s+VALUE\s*({_CDC_MONEY})\s*\(\s*([A-Za-z]{{3}})\s*\)", text)
    if m:
        po.total = _money(m.group(1).replace(" ", ""))
        po.currency = m.group(2).upper()
    m = re.search(r"Rev\.?\s*(\d+)", text)
    po.revision = m.group(1) if m else ""
    approval = re.search(r"PO\s+APPROVAL\s*(\d{1,2}/\d{1,2}/\d{4})", text)
    created = None
    for dm in re.finditer(r"\d{1,2}/\d{1,2}/\d{4}", text):
        if approval and dm.start() >= approval.start(1) and dm.end() <= approval.end(1):
            continue
        created = _us_date(dm.group(0))
        break
    po.order_date = created
    missing = [n for n, v in (("company", po.company), ("TOTAL ORDER VALUE", po.total), ("currency", po.currency)) if not v and v != 0]
    if missing:
        raise POError(f"{name}: the CDC purchase order has no {', '.join(missing)} that could be read.")
    nets = []
    for ln in text.splitlines():
        if re.match(r"^\s*\d+\s+\d+\s+[A-Z]{2,}\s+\S+", ln):
            figs = re.findall(_CDC_MONEY, ln)
            if figs:
                nets.append(_money(figs[-1].replace(" ", "")) or 0.0)
    if nets and abs(sum(nets) - po.total) > 0.005:
        po.notes.append(f"the lines add up to {sum(nets):,.2f} but the total order value is {po.total:,.2f}")
    ref = re.search(r"CTR-\d{2}-\d{2,5}", text)
    po.items.append(POItem(number=1, description="", delivery=created, amount=po.total, ctr_ref=ref.group(0) if ref else ""))
    if created is None:
        po.notes.append("item 1 has no PO creation date")
    return po


PO_KINDS = {"bp": "BP (SAP)", "standard": "Standard", "pdms": "PD&MS", "cdc": "CDC"}
SAP_KINDS = ("bp", "standard")      # the BP purchase-order layout: item rows with a description, pricebook, account, delivery

_STANDARD_ROW = re.compile(r"^\s*[\d,]*\d\.\d{2,3}\s+[A-Za-z]{1,5}\s+[\d,]*\d\.\d{2,}\s+[\d,]*\d\.\d{2}\s*$", re.M)


def is_standard_text(text: str) -> bool:
    """A standard PO has item rows with a quantity, UoM, unit price and total ("168.000 HR 53.20 8,937.60"); a BP
    PO of the other kinds has only an amount per item."""
    return bool(_STANDARD_ROW.search(text))


def parse_po_text(text: str, path: str = "", kind: str | None = None) -> POData:
    """The fields of a purchase order from its text (split out of read_po so tests can feed it text).
    `kind` is what the user says the file is ("bp", "pdms", "cdc"): the text must then have that kind's structure,
    otherwise the file is declined (POError) — nothing is guessed. Without `kind` the kind is recognised from the text."""
    name = Path(path).name or "The file"
    if kind is not None:
        if kind not in PO_KINDS:
            raise POError(f"Unknown type of PO {kind!r}.")
        if kind == "pdms" and not is_pdms_text(text):
            raise POError(f"{name} does not have the structure of a PD&MS purchase order (Order No, Order Required By, "
                          "TOTAL NET) — check the chosen PO type.")
        if kind == "cdc" and not is_cdc_text(text):
            raise POError(f"{name} does not have the structure of a CDC purchase order (SERVICE PURCHASE ORDER, TOTAL "
                          "ORDER VALUE) — check the chosen PO type, or the file may be a scan without text.")
        if kind == "standard" and (is_pdms_text(text) or is_cdc_text(text) or not is_standard_text(text)):
            raise POError(f"{name} does not have the structure of a Standard purchase order (item rows with quantity, "
                          "UoM, unit price) — check the chosen PO type.")
        if kind == "bp" and is_standard_text(text) and not (is_pdms_text(text) or is_cdc_text(text)):
            raise POError(f"{name} has item rows with quantity, UoM and unit price: it looks like a Standard PO, not a "
                          "BP one — check the chosen PO type.")
        if kind == "bp" and (is_pdms_text(text) or is_cdc_text(text)):
            raise POError(f"{name} looks like a {'PD&MS' if is_pdms_text(text) else 'CDC'} purchase order, not a BP one "
                          "— check the chosen PO type.")
    if kind == "pdms" or (kind is None and is_pdms_text(text)):
        return parse_pdms_text(text, path)
    if kind == "cdc" or (kind is None and is_cdc_text(text)):
        return parse_cdc_text(text, path)
    cfg = CFG["ctr_tracker_po"]
    po = POData(path=str(path), kind=kind if kind in SAP_KINDS else "bp")
    po.closed, po.closed_text = detect_closed(text)
    m_rev = re.search(r"Purchase Order\s+\d+\s+Change\s+(\d+)", text)
    po.revision = m_rev.group(1) if m_rev else ""
    lines = [ln.rstrip() for ln in text.splitlines()]

    def after(label: str) -> str:
        for ln in lines:
            i = ln.find(label)
            if i >= 0:
                return ln[i + len(label):].strip()
        return ""

    po.po_number = after(cfg["label_po_number"]).split(" ")[0]
    po.order_date = _parse_date(after(cfg["label_order_date"]))
    po.currency = after(cfg["label_currency"]).split(" ")[0].upper()

    # The company name may wrap onto a second line ("... OPERATING" / "CO."): everything up to the Address line.
    for i, ln in enumerate(lines):
        if ln.startswith(cfg["label_company"]):
            parts = [ln[len(cfg["label_company"]):].strip()]
            for nxt in lines[i + 1:i + 4]:
                if nxt.strip().startswith("Address:") or not nxt.strip():
                    break
                parts.append(nxt.strip())
            po.company = " ".join(p for p in parts if p)
            break

    missing = [name for name, v in (("PO number", po.po_number), ("currency", po.currency), ("company", po.company)) if not v]
    if missing:
        raise POError(f"{Path(path).name or 'The file'} does not look like a purchase order (no {', '.join(missing)} found).")

    # The items block: from the "Item Description ..." header to the total line.
    start = next((i for i, ln in enumerate(lines) if ln.strip().startswith("Item") and "Description" in ln), None)
    end = next((i for i, ln in enumerate(lines) if cfg["label_total"] in ln), None)
    if start is None or end is None or end <= start:
        raise POError(f"{Path(path).name or 'The file'}: the item list of the purchase order was not found.")
    # A page break in the middle of the list prints a footer (date, "PO No: … Page 1 of 2") and a header (company, PO
    # title, the column titles) between two lines of one item; they must not become part of that item.
    page_noise = re.compile(r"PO No:\s*\d+\s+Page\s+\d+\s+of\s+\d+|^\s*COMPANY:|^\s*Purchase Order\s+\d+|"
                            r"^\s*Item\s+Description\s+Quantity", re.I)
    block = [ln for ln in lines[start + 1:end] if not page_noise.search(ln)]

    total_line = lines[end]
    amounts = _MONEY_RE.findall(total_line)
    po.total = _money(amounts[-1]) if amounts else None

    desc_label = re.escape(cfg["label_item_description"])
    item_start = re.compile(rf"^\s*(\d+)\s+{desc_label}\s*(.*)$")
    chunks: list[tuple[int, list[str]]] = []
    for ln in block:
        m = item_start.match(ln)
        if m:
            chunks.append((int(m.group(1)), [m.group(2).strip()]))
        elif chunks:
            chunks[-1][1].append(ln.strip())
    if not chunks:
        raise POError(f"{Path(path).name or 'The file'}: no item was found in the purchase order.")

    stop_labels = [cfg["label_pricebook"], "Master Agreement #", cfg["label_account"], cfg["label_delivery"]]
    for number, chunk in chunks:
        item = POItem(number=number)
        desc_parts: list[str] = []
        reading_desc = True
        field_lines: list[str] = []
        for ln in chunk:
            if reading_desc and any(ln.startswith(s) for s in stop_labels):
                reading_desc = False
            if reading_desc:
                if ln:
                    desc_parts.append(ln)
            else:
                field_lines.append(ln)
        # the description line may carry quantity/prices at its end when the PO has them; keep the words only
        item.description = re.sub(r"\s+", " ", " ".join(desc_parts)).strip()
        # the quantity row of a Standard PO item ("216.000 HR 55.51 11,990.16"); a page break can put it between a label
        # and its value ("Vendor Part No:" / the row / "1.18"), so it is taken out before the labels are read
        qty_re = re.compile(r"^\s*([\d,]*\d(?:\.\d+)?)\s+([A-Za-z]{1,5})\s+([\d,]*\d\.\d{2,})\s+([\d,]*\d\.\d{2})\s*$")
        text_rest = []
        for ln in chunk:
            qm = qty_re.match(ln)
            if qm and item.uom == "":
                item.quantity, item.uom, item.unit_price = _money(qm.group(1)), qm.group(2).upper(), _money(qm.group(3))
            else:
                text_rest.append(ln)
        rest = "\n".join(text_rest)
        mv = re.search(r"Vendor Part No:\s*(?!Part No Extension|Pricebook)([^\s|]+)", rest)
        me = re.search(r"Part No Extension:\s*(?!Pricebook)([^\s|]+)", rest)
        item.vendor_part_no = mv.group(1) if mv else ""
        item.part_no_ext = me.group(1) if me else ""
        joined = "\n".join(field_lines)

        def field_value(label: str, stops: list[str]) -> str:
            m = re.search(re.escape(label) + r"\s*(.*?)(?=" + "|".join(re.escape(s) for s in stops) + r"|\Z)",
                          joined, re.S)
            return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""

        item.pricebook = field_value(cfg["label_pricebook"], ["Master Agreement #", cfg["label_account"]])
        item.master_agreement = field_value("Master Agreement #", [cfg["label_account"], cfg["label_delivery"]])
        item.account = re.sub(r"\s+[\d,]+\.\d{2}$", "", field_value(cfg["label_account"], [cfg["label_delivery"]]))
        delivery_text = field_value(cfg["label_delivery"], ["\n\n"])
        item.delivery = _parse_date(delivery_text)
        m_to = re.search(r"\bTO\s+(\d{1,2}-[A-Za-z]{3}-\d{4})", delivery_text, re.I)
        item.delivery_to = _parse_date(m_to.group(1)) if m_to else None
        # the item's amount: the last money figure of its text (after the delivery date, where the PDF prints it)
        tail = joined[joined.find(cfg["label_delivery"]):] if cfg["label_delivery"] in joined else joined
        figures = _MONEY_RE.findall(tail) or _MONEY_RE.findall(" ".join(chunk))
        item.amount = _money(figures[-1]) if figures else None
        po.items.append(item)

    added = sum(i.amount or 0 for i in po.items)
    if po.total is not None and abs(added - po.total) > 0.005:
        po.notes.append(f"the items add up to {added:,.2f} but the PO total is {po.total:,.2f}")
    for item in po.items:
        if item.amount is None:
            po.notes.append(f"item {item.number} has no amount")
        if item.delivery is None:
            po.notes.append(f"item {item.number} has no delivery date")
    return po


def read_po(path: str | Path, kind: str | None = None) -> POData:
    """Read one purchase-order PDF of the given kind (see parse_po_text). Raises POError (with a readable message)
    when it is not one, or not of that kind."""
    path = Path(path)
    try:
        if not path.is_file():
            raise POError(f"{path.name} was not found.")
        po = parse_po_text(_pdf_text(path), str(path), kind)
    except POError as exc:
        log.warning("PO file refused: %s — %s", path.name, exc)
        raise
    log.info("PO read: file=%s po=%s company=%r currency=%s items=%d total=%s order_date=%s",
             path.name, po.po_number, po.company, po.currency, len(po.items),
             f"{po.total:,.2f}" if po.total is not None else "?", po.order_date)
    for note in po.notes:
        log.warning("PO %s: %s", po.po_number, note)
    return po


# ── company short name ──────────────────────────────────────────────────────────────────────────────────────

_SUFFIX_RE = re.compile(r"[\s,.]+(LIMITED|LTD|LLC)\.?$", re.I)


def _company_key(name: str) -> str:
    key = re.sub(r"\s+", " ", (name or "").strip()).upper().rstrip(".,")
    prev = None
    while prev != key:
        prev = key
        key = _SUFFIX_RE.sub("", key).rstrip(".,").strip()
    return key


def short_company(name: str, mapping: dict | None = None) -> str | None:
    """The tracker's short company name for a company as printed on a PO, or None when it is not in the list."""
    mapping = CFG.get("ctr_tracker_po_companies", {}) if mapping is None else mapping
    wanted = _company_key(name)
    if not wanted:
        return None
    for full, short in mapping.items():
        if _company_key(full) == wanted:
            return short
    return None


# ── suggestions: which tracker row is this PO item for? ─────────────────────────────────────────────────────

_CTR_REF_RE = re.compile(r"\b([A-Z]{2,4})[-\s]?(\d{2})[-\s]?(\d{1,4})(?:R\d+)?\b", re.I)


def ctr_base(ctr: str) -> str:
    """"CTR-22-117R1" / "ctr 22 117 AZN" -> "CTR-22-117" (revision and currency suffixes removed), or "" when the
    text is not a CTR number."""
    m = _CTR_REF_RE.search(ctr or "")
    if not m:
        return ""
    return f"{m.group(1).upper()}-{m.group(2)}-{int(m.group(3)):03d}"


_NUMBER_QUERY_RE = re.compile(r"[A-Za-z]{0,4}[-\s]*\d[\d\s\-]*(?:R\d+)?")
_MIN_SIMILARITY = 60.0


def is_number_query(text: str) -> bool:
    """True for text that is a CTR number or part of one ("334", "26-334", "ctr 26 334"): such a search is exact,
    never fuzzy."""
    return bool(_NUMBER_QUERY_RE.fullmatch((text or "").strip()))


def _similarity(a: str, b: str, **kw) -> float:
    # word set (order and extra words ignored) mostly, a little word order to separate near-ties
    return 0.75 * fuzz.token_set_ratio(a, b, **kw) + 0.25 * fuzz.token_sort_ratio(a, b, **kw)


def fuzzy_rows(query: str, rows: list[dict], limit: int = 40, cutoff: float = _MIN_SIMILARITY) -> list[tuple[dict, float]]:
    """Tracker rows whose description is like `query` (RapidFuzz; typos, word endings and word order do not matter),
    most alike first, the newest row first among equals. Rows without a description are not considered."""
    if not (query or "").strip():
        return []
    cand = [r for r in rows if r.get("description")]
    hits = process.extract(query, [r["description"] for r in cand], scorer=_similarity,
                           processor=utils.default_process, score_cutoff=cutoff, limit=limit * 3)
    out = [(cand[i], score) for _text, score, i in hits]
    out.sort(key=lambda t: (-round(t[1], 1), -t[0]["row"]))
    return out[:limit]


_TOKEN_RE = re.compile(r"[^\W_]{2,}", re.U)
_WORD_CUTOFF = 78.0


class WordIndex:
    """The words of the tracker descriptions, for a typo-tolerant search by a few typed words."""

    def __init__(self, descriptions: list[str]):
        self.tokens: dict[str, set[int]] = {}
        for pos, text in enumerate(descriptions):
            for tok in _TOKEN_RE.findall((text or "").lower()):
                self.tokens.setdefault(tok, set()).add(pos)
        self._vocab = list(self.tokens)

    def search(self, query: str, limit: int = 40) -> list[tuple[int, float]]:
        """[(position in the description list, score)] best first: every typed word must be like a word of the
        description (RapidFuzz character similarity, so a typo or another ending still counts)."""
        words = _TOKEN_RE.findall((query or "").lower())
        if not words or not self._vocab:
            return []
        score_by_pos: dict[int, float] | None = None
        for w in words:
            best: dict[int, float] = {}
            for tok, sc, _i in process.extract(w, self._vocab, scorer=fuzz.ratio, score_cutoff=_WORD_CUTOFF, limit=60):
                for pos in self.tokens[tok]:
                    if sc > best.get(pos, 0.0):
                        best[pos] = sc
            if score_by_pos is None:
                score_by_pos = best
            else:
                score_by_pos = {pos: score_by_pos[pos] + sc for pos, sc in best.items() if pos in score_by_pos}
            if not score_by_pos:
                return []
        ranked = sorted(score_by_pos.items(), key=lambda t: (-t[1], t[0]))
        return [(pos, sc / len(words)) for pos, sc in ranked[:limit]]


def suggest_rows(item: POItem, rows: list[dict], limit: int | None = None) -> list[dict]:
    """Candidate tracker rows for a PO item, best first, from the item's DESCRIPTION only: a CTR number written in
    the description counts as an exact match and comes first; the rest are the rows with the most alike description
    (RapidFuzz). Each is {"row", "score", "reasons": [...]}. `rows` come from tracker_fast.read_tracker_rows.
    Only a help — the user picks the row (and can pick any row by typing its CTR number)."""
    limit = limit or int(CFG["ctr_tracker_po"].get("suggestions", 8))
    typed = {ctr_base(m.group(0)) for m in _CTR_REF_RE.finditer(item.description or "")}
    if item.ctr_ref:
        typed.add(ctr_base(item.ctr_ref))
    typed.discard("")
    out: dict[int, dict] = {}
    for r in rows:
        if r.get("ctr") and ctr_base(r["ctr"]) in typed:
            out[r["row"]] = {"row": r["row"], "score": 1000.0, "reasons": ["the CTR number is in the PO text"]}
    for rec, score in fuzzy_rows(item.description, rows, limit=limit * 2):
        if rec.get("ctr") and rec["row"] not in out:
            out[rec["row"]] = {"row": rec["row"], "score": round(score, 1),
                               "reasons": [f"description {score:.0f} % alike"]}
    ranked = sorted(out.values(), key=lambda s: (-s["score"], -s["row"]))
    return ranked[:limit]


# ── the pricebook number of a CTR file ──────────────────────────────────────────────────────────────────────

def read_ctr_file_info(path: str | Path) -> tuple[str, str]:
    """(pricebook number, CTR base number) of a generated CTR file: the number after "Pricebook #:" and the CTR
    reference cell of its first sheet ("CTR-26-334", "CTR-26-342 USD" -> "CTR-26-342"). Either is "" when not found."""
    import openpyxl
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        pricebook = ""
        for row in ws.iter_rows(min_row=1, max_row=12, max_col=16):
            cells = list(row)
            for i, c in enumerate(cells):
                if not pricebook and isinstance(c.value, str) and c.value.strip().lower().startswith("pricebook"):
                    for nxt in cells[i + 1:i + 4]:
                        if nxt.value not in (None, ""):
                            v = nxt.value
                            pricebook = str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()
                            break
        ref_cell = CFG.get("ctr_extract", {}).get("cell_ctr_ref", "E3")
        try:
            ctr = ctr_base(str(ws[ref_cell].value or ""))
        except Exception:
            ctr = ""
        return pricebook, ctr
    finally:
        wb.close()


def read_ctr_pricebook(path: str | Path) -> str:
    """The number after "Pricebook #:" on the first sheet of a generated CTR file (blank when there is none)."""
    return read_ctr_file_info(path)[0]


def pricebook_differs(po_pricebook: str, ctr_pricebook: str) -> bool:
    """True when both are known and are not the same number."""
    a, b = re.sub(r"\D", "", po_pricebook or ""), re.sub(r"\D", "", ctr_pricebook or "")
    return bool(a and b and a != b)
