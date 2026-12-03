"""Settings → Files and folders lists every remembered file / folder (templates, pricebooks, Combined DB, Word proposal
templates folder, the CTR Tracker workbook) and the last-used dialog folders; each can be changed or cleared there, and the
change reaches the live box of its tab. Sandbox QSettings only (see harness)."""
import harness as H
from common import last_dir as LD


def test_the_remembered_files_are_listed_in_settings_and_clearing_reaches_the_tabs():
    import app as A
    win = A.MainWindow()
    win.show()
    H.pump(5)
    tab = win._settings_dlg.tab
    here = str(H.INPUTS / "4410030190 - 12.02.2026.xlsx")
    win._ctr_gen._usd_pb_edit.setText(here)
    win._ctr_tracker._tracker_edit.setText(here)
    tab.refresh()
    assert tab._remembered["usd_pricebook"].text() == here and tab._remembered["tracker"].text() == here
    assert set(tab._remembered) >= {"azn_template", "usd_template", "azn_pricebook", "usd_pricebook", "combined_db",
                                    "word_proposal_templates", "tracker"}
    tab._clear_remembered("usd_pricebook")
    tab._clear_remembered("tracker")
    assert win._ctr_gen._usd_pb_edit.text() == "" and win._ctr_tracker._tracker_edit.text() == ""
    s = win._ctr_gen._settings()
    assert str(s.value("paths/usd_pricebook", "")) == "" and str(s.value("paths/ctr_tracker_workbook", "")) == ""   # saved, not just shown


def test_the_last_used_folders_are_listed_and_can_be_forgotten():
    import app as A
    LD.remember("pricebooks", str(H.INPUTS / "x.xlsx"))
    assert LD.start_dir("pricebooks") == str(H.INPUTS)
    win = A.MainWindow()
    win.show()
    H.pump(5)
    tab = win._settings_dlg.tab
    tab.refresh()
    assert "remembered" in tab._last_dirs_edit.text()
    tab._forget_last_dirs()
    assert LD.start_dir("pricebooks") == "" and tab._last_dirs_edit.text() == ""
