"""1.0.30: "MR only" — Compare with no CTR (or proposal). Only in effect while no CTR data is loaded; the
statistics come from the MR rows, equipment waits for typed Days; the Statistics banner warns about equipment
without days in the cost view too."""
import pandas as pd

import harness as H
from ctr_tools import stockcode_types as ST
from stats import cost_stats as cs


def _mr():
    return pd.DataFrame({"Stock Code": ["E1", "C1", ""], "Description": ["Pump", "Bolt", "Forklift truck"],
                         "Qty": [2, 5, 1], "Unit": "EA", "Rechargeable": "RECHARGE",
                         "_SourceFile": "mr.xlsm", "_SourceSheet": "S"})


def _ctr():
    return pd.DataFrame({"Stock Code": ["E1"], "Description": ["Pump"], "Quantity": [2], "Unit": "EA", "Rate": ["5"],
                         "Days": [7], "_SourceFile": "c.xlsx", "_SourceSheet": "P", "_Section": "Plant & Equipment"})


def _window():
    import app as A
    win = A.MainWindow()
    win.show()
    H.pump(10)
    return win


def test_compare_needs_a_ctr_unless_mr_only_is_ticked():
    win = _window()
    win._mr_df = _mr()
    win._update_state()
    assert not win._compare_btn.isEnabled()
    win._mr_only_chk.setChecked(True)
    assert win._compare_btn.isEnabled() and win._mr_only_chk.isEnabled()


def test_a_loaded_ctr_makes_the_tick_mean_nothing():
    win = _window()
    win._mr_only_chk.setChecked(True)
    win._mr_df, win._ctr_df = _mr(), _ctr()
    win._update_state()
    assert not win._mr_only_active() and not win._mr_only_chk.isEnabled() and win._compare_btn.isEnabled()
    win._ctr_df = pd.DataFrame()
    win._update_state()
    assert win._mr_only_active() and win._mr_only_chk.isEnabled()          # the tick is remembered


def test_mr_only_lists_every_mr_row_under_only_in_mr_and_costs_from_the_mr():
    ST.save_types({"equipment": {"E1"}, "consumable": {"C1"}, "confirmed": {}})
    win = _window()
    win._mr_df = _mr()
    win._mr_only_chk.setChecked(True)
    win._run_compare()
    H.pump(30)
    assert H.wait_stats(win, 60)
    assert len(win._display_df) == 0 and len(win._octr_dl) == 0 and len(win._omr_dl) == 3
    assert set(win._stats_items["side"]) == {"MR"} and set(win._stats_items["key"]) == {"E1", "C1"}   # the forklift has no code
    e1 = win._stats_items[win._stats_items["key"] == "E1"].iloc[0]
    assert pd.isna(e1["days"])                                              # no CTR: the user types the days


def test_mr_only_works_with_proposal_mode_and_by_description():
    win = _window()
    win._mr_df = _mr()
    win._proposal_chk.setChecked(True)
    win._mr_only_chk.setChecked(True)
    win._run_compare()
    H.pump(30)
    assert win._identifier_mode and len(win._omr_dl) == 3 and len(win._display_df) == 0


def _panel_rows():
    import app as A
    ST.save_types({"equipment": {"E1"}, "consumable": {"C1"}, "confirmed": {}})
    mr = _mr().assign(**{"_KEY_": ["E1", "C1", ""], "_CODE_": ["E1", "C1", ""]})
    items = A.MainWindow._build_stats_items(mr, pd.DataFrame({"_KEY_": pd.Series(dtype=object)}))
    return cs.cost_rows(items, {"E1": 9.0, "C1": 3.0}, True, equip_rates={"E1": 10.0})


def test_statistics_banner_warns_about_equipment_without_days_in_the_cost_view():
    from stats.stats_view import StatsPanel
    p = StatsPanel(use_stock_types=True)
    p.set_rows(_panel_rows())
    p.set_mode("cost")
    p.refresh()
    assert not p._banner.isHidden() and "no Days" in p._banner.text() and "1 equipment" in p._banner.text()


def test_the_banner_goes_when_the_days_are_typed_and_the_generator_panel_is_not_warned():
    from stats.stats_view import StatsPanel
    p = StatsPanel(use_stock_types=True)
    p.set_rows(_panel_rows())
    p.set_mode("cost")
    p.set_chosen_days("E1", 7.0)
    H.pump(10)
    assert p._banner.isHidden()                                    # nothing left to warn about
    g = StatsPanel(use_stock_types=False)
    g.set_rows(_panel_rows())
    g.set_mode("cost")
    g.refresh()
    assert g._banner.isHidden() or "no Days" not in g._banner.text()
