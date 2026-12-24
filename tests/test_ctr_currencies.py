"""1.0.30: currencies in CTR mode. Prices are converted into their CTR's currency through manats with the CBAR rates
(as formulas), transport goes to the CTR of its currency (AZN -> AZN CTR, any other -> the USD CTR's Third Party
Activities, whose total is Summary "Total Other Activities")."""
import openpyxl

import harness as H
from harness import W


def _setup():
    w = H.generator()
    H.resolve_disparities(w)
    w._fx["USD"]["edit"].setText("1.7")
    if "EUR" in w._fx:
        w._fx["EUR"]["edit"].setText("2")
    return w


def _set_currency(tbl, row, col, code):
    tbl.item(row, col).setData(W._CUR_ROLE, code)


def _sheet(out, kind):
    return openpyxl.load_workbook(H.output_file(out, kind)).worksheets[0]


def _find(ws, col, text):
    return [r for r in range(1, ws.max_row + 1) if str(ws.cell(r, col).value or "") == text]


def test_default_currencies_leave_the_figures_alone_and_need_no_rate():
    w = H.generator()
    assert w._currencies_in_use() == set()
    bad = {(id(c["tbl"]), c["row"]) for c in w._incomplete_cells()}
    rows = w._collect_rows(False, bad)
    assert rows["usd_third_party_rows"] == []
    assert not any("formulas" in r for r in rows["equip_rows"] + rows["consump_rows"])


def test_usd_transport_goes_to_the_usd_ctr_and_prices_are_converted_by_formula():
    w = _setup()
    tr, eq, mp = w._transport_tbl, w._req_equip_tbl, w._req_manpower_tbl
    usd_desc, other = tr.item(0, W._TR_DESC).text(), tr.item(1, W._TR_DESC).text()
    _set_currency(tr, 0, W._TR_RATE, "USD")
    _set_currency(mp, 0, W._MP_RATE, "USD")
    priced = next(r for r in range(eq.rowCount()) if eq.item(r, W._EQ_STATUS).text().startswith("✓")
                  and eq.item(r, W._EQ_RATE).text().replace(".", "").isdigit())
    _set_currency(eq, priced, W._EQ_RATE, "AZN")
    azn_rate, mp_rate = float(eq.item(priced, W._EQ_RATE).text()), float(mp.item(0, W._MP_RATE).text())
    eq_desc = eq.item(priced, W._EQ_DESC).text()
    w._recalc_all_totals()
    qty = float(eq.item(priced, W._EQ_QTY).text()) * float(eq.item(priced, W._EQ_DAYS).text())
    assert abs(float(eq.item(priced, W._EQ_TOTAL).text()) - qty * azn_rate / 1.7) < 0.01
    assert w.price_totals()["usd_transport"] > 0
    under_table = w._azn_third_party_lbl.text()                # both CTRs' transport totals, separately
    assert under_table.startswith("Total:") and "AZN CTR ₼" in under_table
    assert f"USD CTR ${w._transport_sum('USD'):,.2f}" in under_table and w._transport_sum("USD") > 0

    out, msgs = H.generate(w, "currencies")
    azn, usd = _sheet(out, "AZN"), _sheet(out, "USD")
    assert not _find(azn, 3, usd_desc) and _find(azn, 3, other)
    r = _find(usd, 3, usd_desc)[0]
    assert r == 67 and str(usd.cell(r, 7).value).startswith(f"=B{r}*F{r}*") and not usd.row_dimensions[r].hidden
    assert usd["G108"].value == "=SUM(G67:G106)"
    total_row = _find(usd, 2, "Total Other Activities")[-1]
    assert usd.cell(total_row, 7).value == "=G108"
    assert not usd["G117"].value                               # the Materials block's transport line stays empty
    mp_cells = [c.value for row in azn.iter_rows(min_col=6, max_col=6) for c in row]
    assert f"={mp_rate:g}*1.7" in mp_cells, mp_cells
    pricing = openpyxl.load_workbook(H.output_file(out, "USD"))["Pricing"]
    row = _find(pricing, 2, eq_desc)[0]
    assert pricing.cell(row, 5).value == f"={azn_rate:g}/1.7", pricing.cell(row, 5).value


def test_another_currency_of_transport_is_converted_through_manats_into_the_usd_ctr():
    w = _setup()
    if "EUR" not in w._fx:
        raise H.Skip("EUR is turned off")
    tr = w._transport_tbl
    desc, rate = tr.item(0, W._TR_DESC).text(), float(tr.item(0, W._TR_RATE).text())
    _set_currency(tr, 0, W._TR_RATE, "EUR")
    w._recalc_all_totals()
    out, _ = H.generate(w, "eur_transport")
    usd = _sheet(out, "USD")
    assert usd.cell(_find(usd, 3, desc)[0], 6).value == f"={rate:g}*2/1.7"


def test_generate_is_blocked_without_the_needed_rate():
    w = _setup()
    _set_currency(w._transport_tbl, 0, W._TR_RATE, "USD")
    _set_currency(w._req_manpower_tbl, 0, W._MP_RATE, "USD")
    w._fx["USD"]["edit"].setText("")
    H.msgs.clear()
    for edit, name in ((w._azn_tpl_edit, "AZN_TEMPLATE_LEGACY.xlsx"), (w._usd_tpl_edit, "USD_TEMPLATE.xlsx")):
        edit.setText(str(H.INPUTS / name))
    w._job_ref_edit.setText("999")
    w._generate()
    assert "USD→AZN rate" in H.all_text(H.msgs)
    w._fx["USD"]["edit"].setText("1.7")


def test_a_price_typed_with_the_keyboard_is_kept_on_the_first_edit():
    """The currency is saved first and used to reload the open editor over the typed number."""
    from PySide6.QtCore import Qt
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QApplication
    w = H.generator()
    w.activateWindow()
    tbl = w._req_manpower_tbl
    for word in (False, True):
        w._word_proposal_check.setChecked(word)
        w._add_manpower_row()
        r = tbl.rowCount() - 1
        tbl.setCurrentIndex(tbl.model().index(r, W._MP_RATE))
        tbl.edit(tbl.model().index(r, W._MP_RATE))
        H.pump(3)
        box = QApplication.focusWidget()
        box.selectAll()
        QTest.keyClicks(box, "7")
        QTest.keyClick(box, Qt.Key.Key_Return)
        H.pump(3)
        assert tbl.item(r, W._MP_RATE).text() == "7", (word, tbl.item(r, W._MP_RATE).text())
    w._word_proposal_check.setChecked(False)


def test_a_transport_total_shows_the_sign_of_the_ctr_it_goes_to():
    w = _setup()
    tr = w._transport_tbl

    def shown(row):
        option = W.QStyleOptionViewItem()
        tr.itemDelegateForColumn(W._TR_TOTAL).initStyleOption(option, tr.model().index(row, W._TR_TOTAL))
        return option.text

    assert shown(0) == f"₼ {tr.item(0, W._TR_TOTAL).text()}"
    _set_currency(tr, 0, W._TR_RATE, "USD")
    w._recalc_all_totals()
    assert shown(0) == f"$ {tr.item(0, W._TR_TOTAL).text()}" and shown(1).startswith("₼ ")
