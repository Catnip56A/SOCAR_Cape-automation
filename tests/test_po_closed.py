"""A purchase order that says it has been closed: the reader (RapidFuzz on the printed sentence), the PO status
column (W) in the tracker, and the Purchase orders section (box per item, same PO = same status, questions)."""
from __future__ import annotations

import harness as H
import test_po as TP
from ctr_tools import po as P
from ctr_tools import tracker_fast as TF

SENTENCE = "THIS PO HAS BEEN CLOSED - ALL REQUIREMENTS HAVE BEEN FULFILLED"


def _state(extra: str) -> str:
    return P.detect_closed("Information\n" + extra + "\nPurchase Order Response: CONTRACTOR, if e-enabled")[0]


# ── the reader ───────────────────────────────────────────────────────────────────────────────────────────

def test_the_printed_sentence_is_found_however_it_is_written():
    for text in (
        "**THIS PO HAS BEEN CLOSED - ALL  REQUIREMENTS HAVE BEEN FULFILLED**",       # the real file (double space)
        "this po has been closed -\nall requirements have been\nfulfilled",           # lower case, wrapped
        "THIS PO HAS BEEN CLOSD - ALL REQUIREMENTS HAVE BEEN FULILLED",              # typos
        "THIS PURCHASE ORDER HAS BEEN CLOSED - ALL REQUIREMENTS HAVE BEEN FULFILLED",
        "THIS P.O. HAS BEEN CLOSED – ALL REQUIREMENTS HAVE BEEN FULFILLED",
        "THIS PO HAS BEEN CLOSED - ALL REQUIREMENTS HAVE BEEN MET",
        "TH IS PO HAS BEEN CL OSED - ALL REQUIREMENTS HAVE BEEN FULFILLED",           # broken by the PDF text layer
        "THIS PO HAS BEEN CLOSED – ALL REQUIREMENTS HAVE BEEN FULFILLED (CLOSED ON 20-NOV-2026)",
    ):
        state, shown = P.detect_closed("Header\n" + text + "\nBody")
        assert state == "yes", (text, state, shown)
        assert "CL" in shown.upper().replace(" ", "")


def test_a_closed_word_that_is_not_the_sentence_is_unsure_and_the_opposite_or_noise_is_no():
    assert _state("THIS PO HAS BEEN CLOSED") == "unsure"                         # only part of the sentence
    assert _state("Invoices must be sent before the PO is closed.") == "unsure"  # a different sentence, a false positive?
    assert _state("The PO will be closed once all requirements are fulfilled") == "unsure"
    assert _state("THIS PO HAS NOT BEEN CLOSED - REQUIREMENTS HAVE NOT BEEN FULFILLED") == "no"
    assert _state("The shop is closed on Sunday") == "no"                          # no PO words near it
    assert _state("Invoices must be submitted within 30 days of completion") == "no"
    assert _state("THIS PO HAS BEEN CANCELLED") == "no"
    # the same sentence with another key word is not a closed PO (a cancelled PO must never be written as CLOSED)
    assert _state(SENTENCE.replace("CLOSED", "CANCELLED")) == "no"
    assert _state(SENTENCE.replace("CLOSED", "COMPLETED")) == "unsure"      # worth a look, never sure
    assert _state("THIS PO HAS BEEN COMPLETED") == "unsure"
    assert _state("THIS PO HAS BEEN RE-OPENED") == "no"
    assert _state("THIS PO IS NOT CLOSED") == "no"
    assert _state("THIS PO IS CLOSED - ALL REQUIREMENTS HAVE BEEN FULFILLED") in ("yes", "unsure")   # asks rather than guesses
    assert _state("") == "no"


def test_the_sample_pos_closed_one_is_found_and_the_others_are_not():
    files = sorted(TP.SAMPLE_DIR.glob("*.[Pp][Dd][Ff]"))
    if not files:
        raise H.Skip("TEST_Files/CTR tracker/PO is not here")
    seen = {}
    for f in files:
        try:
            po = P.read_po(f)
        except P.POError:
            continue
        seen[f.name] = po.closed
    closed = [n for n, s in seen.items() if "CLOSED" in n]
    assert closed and all(seen[n] == "yes" for n in closed), seen
    assert all(s == "no" for n, s in seen.items() if "CLOSED" not in n), seen


def test_a_po_text_carries_its_state():
    plain = TP._text([(1, "Cleaning CTR-26-111", "4410000001", "300.00")])
    assert P.parse_po_text(plain).closed == "no"
    po = P.parse_po_text(plain.replace("Information\n", "Information\n**" + SENTENCE + "**\n"))
    assert po.closed == "yes" and SENTENCE.split(" - ")[0] in po.closed_text


# ── the writer ───────────────────────────────────────────────────────────────────────────────────────────

def _two_free_rows(rows):
    free = [r for r in reversed(rows) if r.get("ctr") and P.ctr_base(r["ctr"]) and not (
        r["po"] or r["account"] or r["po_type"] or r["line"] or r["client"]) and r["po_value"] is None
        and r["delivery"] is None and not r["po_status"]]
    if len(free) < 2:
        raise H.Skip("no two free CTR rows in the test tracker")
    return free[0], free[1]


def test_the_writer_sets_the_po_status_column_only_where_asked():
    work = TP._copy("po_status_writer.xlsm")
    before = TF.read_tracker_rows(work)
    a, b = _two_free_rows(before)
    asg = [{"row": a["row"], "ctr": a["ctr"], "currency": "AZN", "fields": {"po_status": "CLOSED"}}]
    written, skipped, _b = TF.write_pos_fast(work, asg, make_backup=False)
    assert written and not skipped
    after = {r["row"]: r for r in TF.read_tracker_rows(work)}
    assert after[a["row"]]["po_status"] == "CLOSED" and after[b["row"]]["po_status"] == ""
    assert after[a["row"]]["po"] == "" and after[a["row"]]["ctr"] == a["ctr"]        # nothing else of the row changed


# ── the section ──────────────────────────────────────────────────────────────────────────────────────────

def _closed_po(extra=SENTENCE):
    text = TP._text([(1, "Cleaning of tanks", "4410000001", "300.00")], total="300.00")
    return P.parse_po_text(text.replace("Information\n", "Information\n**" + extra + "**\n"))


def _write_with(w, replace_flag):
    from ctr_tools import po_view as PV
    asked = []

    class _Dlg:
        def __init__(self, parent, conflicts, titles):
            asked.append((conflicts, titles))
            self._idx = list(conflicts)

        def exec(self):
            return PV.QDialog.DialogCode.Accepted

        def replace_flags(self):
            return {i: replace_flag for i in self._idx}

        def deleteLater(self):
            pass
    real = PV._OverwriteDialog
    PV._OverwriteDialog = _Dlg
    seen, old = TP._patch_boxes()
    try:
        w._write()
        assert H.wait(lambda: not w._rows, 60), seen
        H.wait(lambda: any(k == "info" for k, _t in seen), 20)
    finally:
        PV._OverwriteDialog = real
        TP._unpatch(old)
    return asked, seen


def test_a_closed_po_sets_closed_on_every_row_of_the_po_and_asks_before_replacing():
    for tag, replace in (("keep", False), ("replace", True)):
        work = TP._copy(f"po_status_ui_{tag}.xlsm")
        a, b = _two_free_rows(TF.read_tracker_rows(work))
        # row b already belongs to this PO (another line) and holds a different status
        TF.write_pos_fast(work, [{"row": b["row"], "ctr": b["ctr"], "currency": "AZN",
                                  "fields": {"po_number": "4300000001", "po_line": 2, "po_status": "CANCELLED"}}],
                          make_backup=False)
        w = TP._section(work)
        TP._load(w, _closed_po())
        r = w._rows[0]
        assert r.status_combo.currentText() == "CLOSED"                       # taken from the PO text
        assert not any("could not tell" in x for x in w.reminders(r))
        TP._pick(w, r, a["row"])
        asked, seen = _write_with(w, replace)
        assert asked, "a filled PO status must be asked about"
        conflicts, titles = asked[0]
        assert any("same PO" in t for t in titles.values()) and any(
            ("PO status", "CANCELLED", "CLOSED") in lines for lines in conflicts.values()), (conflicts, titles)
        rows = {x["row"]: x for x in TF.read_tracker_rows(work)}
        assert rows[a["row"]]["po_status"] == "CLOSED", rows[a["row"]]["po_status"]
        assert rows[b["row"]]["po_status"] == ("CLOSED" if replace else "CANCELLED"), (tag, rows[b["row"]]["po_status"])
        w.deleteLater()


def test_a_po_that_is_not_detected_warns_and_can_be_set_by_hand_for_all_its_items():
    work = TP._copy("po_status_manual.xlsm")
    a, b = _two_free_rows(TF.read_tracker_rows(work))
    text = TP._text([(1, "Cleaning", "4410000001", "100.00"), (2, "Rope access", "4410000002", "200.00")], total="300.00")
    w = TP._section(work)
    TP._load(w, P.parse_po_text(text))
    r1, r2 = w._rows
    assert r1.status_combo.currentIndex() == 0 and any("could not tell" in x for x in w.reminders(r1))
    r1.status_combo.setCurrentIndex(1)
    assert r2.status_combo.currentIndex() == 1                                   # same PO, same status
    assert any("by hand" in x for x in w.reminders(r2)) and not any("could not tell" in x for x in w.reminders(r2))
    TP._pick(w, r1, a["row"])
    TP._pick(w, r2, b["row"])
    _write_with(w, False)
    rows = {x["row"]: x for x in TF.read_tracker_rows(work)}
    assert rows[a["row"]]["po_status"] == "CLOSED" and rows[b["row"]]["po_status"] == "CLOSED"
    w.deleteLater()


def test_an_unsure_po_starts_on_uncertain_warns_and_writes_nothing_until_the_user_decides():
    work = TP._copy("po_status_unsure.xlsm")
    a, _b = _two_free_rows(TF.read_tracker_rows(work))
    po = _closed_po("Invoices must be sent before the PO is closed.")
    assert po.closed == "unsure" and "Invoices must be sent before the PO is closed." in po.closed_text
    w = TP._section(work)
    TP._load(w, po)
    r = w._rows[0]
    assert r.status_combo.currentIndex() == 2 and "Uncertain" in r.status_combo.currentText()
    assert any("uncertain" in x and "NOT be changed" in x for x in w.problems(r)[0])      # a red warning, also in the confirmation
    assert "Invoices must be sent before the PO is closed." in r.status_combo.toolTip()   # the line that was used
    assert w._closed_value(r) == ""
    TP._pick(w, r, a["row"])
    _write_with(w, False)
    assert {x["row"]: x for x in TF.read_tracker_rows(work)}[a["row"]]["po_status"] == ""   # nothing written for Uncertain
    w.deleteLater()


def test_the_hover_text_shows_the_line_that_was_used_or_that_none_was_found():
    work = TP._copy("po_status_hover.xlsm")
    w = TP._section(work)
    TP._load(w, _closed_po())
    tip = w._rows[0].status_combo.toolTip()
    assert "THIS PO HAS BEEN CLOSED - ALL REQUIREMENTS HAVE BEEN FULFILLED" in tip and "Set to CLOSED" in tip
    w.deleteLater()
    w = TP._section(work)
    TP._load(w, P.parse_po_text(TP._text([(1, "Cleaning", "4410000001", "100.00")])))
    assert "No sentence saying the PO is closed was found" in w._rows[0].status_combo.toolTip()
    w.deleteLater()


# ── the review window: nothing is written until the user has accepted the conclusions ───────────────────────

def _recorder(answer):
    from ctr_tools import po_view as PV
    shown = []

    class _Review:
        def __init__(self, parent, entries):
            shown.append(entries)

        def exec(self):
            return PV.QDialog.DialogCode.Accepted if answer else PV.QDialog.DialogCode.Rejected

        def deleteLater(self):
            pass
    return _Review, shown


def test_nothing_is_written_until_the_conclusions_are_accepted_and_all_of_them_are_shown():
    from ctr_tools import po_view as PV
    work = TP._copy("po_status_review.xlsm")
    a, b = _two_free_rows(TF.read_tracker_rows(work))
    w = TP._section(work)
    TP._load(w, _closed_po())                                                     # PO 4300000001: closed
    other = P.parse_po_text(TP._text([(1, "Rope access", "4410000002", "50.00")], total="50.00").replace(
        "4300000001", "4300000002").replace("Information\n", "Information\nPO is completed soon\n"))
    TP._load(w, other)
    r1, r2 = w._rows
    TP._pick(w, r1, a["row"])
    TP._pick(w, r2, b["row"])
    seen, old = TP._patch_boxes()
    try:
        # 1. declined: nothing happens
        PV._ClosedReviewDialog, shown = _recorder(False)
        w._write()
        H.pump()
        assert len(shown) == 1 and len(w._rows) == 2
        assert {x["row"]: x for x in TF.read_tracker_rows(work)}[a["row"]]["po_status"] == ""
        # every PO is listed with its conclusion, the line used and what it changes
        e1, e2 = shown[0]
        assert e1["po"] == "4300000001" and "usual sentence" in e1["conclusion"] and "CLOSED on every tracker row" in e1["effect"]
        assert SENTENCE in e1["line"]
        assert e2["po"] == "4300000002" and "inconclusive" in e2["conclusion"] and "not written" in e2["effect"] and "completed" in e2["line"]
        # 2. accepted: the write goes on, and the same choices are not asked again
        PV._ClosedReviewDialog, shown = _recorder(True)
        w._write()
        assert H.wait(lambda: not w._rows, 60), seen
    finally:
        TP._unpatch(old)
        PV._ClosedReviewDialog = TP.AutoAcceptReview
    assert len(shown) == 1
    assert {x["row"]: x for x in TF.read_tracker_rows(work)}[a["row"]]["po_status"] == "CLOSED"
    w.deleteLater()


def test_changing_the_status_after_accepting_asks_again():
    from ctr_tools import po_view as PV
    work = TP._copy("po_status_review2.xlsm")
    a, _b = _two_free_rows(TF.read_tracker_rows(work))
    w = TP._section(work)
    TP._load(w, _closed_po())
    r = w._rows[0]
    TP._pick(w, r, a["row"])
    PV._ClosedReviewDialog, shown = _recorder(True)
    try:
        assert w._review_closed([r]) and len(shown) == 1
        assert w._review_closed([r]) and len(shown) == 1                          # same choice: not shown again
        r.status_combo.setCurrentIndex(0)
        assert w._review_closed([r]) and len(shown) == 2                          # another choice: read it again
    finally:
        PV._ClosedReviewDialog = TP.AutoAcceptReview
    w.deleteLater()
