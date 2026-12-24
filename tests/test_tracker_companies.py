"""CTR Tracker company -> Project Code list: a company's code wins over the Location's in either order, and the list is
edited in Settings (saved into the user's template_config.json, applied at once). Sandbox fixtures only."""
import json

from PySide6.QtWidgets import QMessageBox

import harness as H
import ctr_tools.config as C

SHIPPED = {"ctr_tracker_companies": {"Turan Drilling": "AZE0104", "CDC": "AZE0129"}, "word_proposal": {"hotbed_rate": 59.0}}


def _setup(tag, user=None):
    d = H.SANDBOX / f"cmp_{tag}"
    d.mkdir(exist_ok=True)
    ship, mine = d / "shipped.json", d / "user" / "template_config.json"
    ship.write_text(json.dumps(SHIPPED, indent=2), encoding="utf-8")
    mine.parent.mkdir(exist_ok=True)
    mine.write_text(json.dumps(user if user is not None else SHIPPED, indent=2), encoding="utf-8")
    old = (C._SHIPPED_CONFIG_PATH, C._CONFIG_PATH, dict(C.CFG.get("ctr_tracker_companies", {})))
    C._SHIPPED_CONFIG_PATH, C._CONFIG_PATH = ship, mine
    C.reload_tracker_companies()
    return ship, mine, old


def _restore(old):
    C._SHIPPED_CONFIG_PATH, C._CONFIG_PATH = old[0], old[1]
    C.CFG["ctr_tracker_companies"] = old[2]


def _two_sites(widget):
    sites = [(n, v) for n, v in widget._locations.items()]
    first = sites[0]
    other = next(s for s in sites if s[1]["project_code"] != first[1]["project_code"])
    return first, other


def test_a_company_client_keeps_its_code_whichever_is_set_first():
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("order")
    try:
        w = CTRTrackerWidget()
        (s1, l1), (s2, l2) = _two_sites(w)
        code = lambda: w._project_code_edit.text()
        # site first (no client yet: nothing to fill), then the company
        w._site_combo.setCurrentText(s1)
        assert code() == ""
        w._client_edit.setText("Turan Drilling")
        assert code() == "AZE0104"
        # changing the site afterwards leaves the company's code alone (both directions)
        w._site_combo.setCurrentText(s2)
        assert code() == "AZE0104"
        w._site_combo.setCurrentText(s1)
        assert code() == "AZE0104"
        w._client_edit.setText("turan drilling")                       # capitals do not matter
        assert code() == "AZE0104"
        # company first, then the site
        w._client_edit.setText("")
        w._site_combo.setCurrentIndex(0)
        w._client_edit.setText("CDC")
        assert code() == "AZE0129"
        w._site_combo.setCurrentText(s2)
        assert code() == "AZE0129"
        w.deleteLater()
    finally:
        _restore(old)


def test_only_a_bp_client_gets_the_code_of_its_location():
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("bp")
    try:
        w = CTRTrackerWidget()
        (s1, l1), (s2, l2) = _two_sites(w)
        code = lambda: w._project_code_edit.text()
        w._client_edit.setText("bp")                                   # capitals do not matter
        w._site_combo.setCurrentText(s1)
        assert code() == l1["project_code"]
        w._site_combo.setCurrentText(s2)                               # BP follows the site
        assert code() == l2["project_code"]
        for name in ("BP Exploration (Caspian Sea)", "BP EXPLORATION (SHAH DENIZ)"):
            w._client_edit.setText(name)
            assert code() == l2["project_code"], name
        # BP with no site: nothing to give
        w._site_combo.setCurrentIndex(0)
        assert code() == ""
        w._site_combo.setCurrentText(s1)
        # another client: BP's code is gone, and the Location list is never used for it
        w._client_edit.setText("Somebody else")
        assert code() == ""
        w._site_combo.setCurrentText(s2)
        assert code() == ""
        # the tracker Location (Onshore / Offshore / Georgia) still follows the site for every client
        assert w._tracker_location_combo.currentText() == l2["tracker_location"]
        # a client that is in both lists: BP wins
        C.CFG["ctr_tracker_companies"]["BP"] = "AZE9999"
        w._client_edit.setText("BP")
        assert code() == l2["project_code"]
        w.deleteLater()
    finally:
        _restore(old)


def test_a_code_typed_by_hand_is_kept_and_an_automatic_one_goes_when_it_stops_applying():
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("typed")
    try:
        w = CTRTrackerWidget()
        (s1, l1), _other = _two_sites(w)
        w._site_combo.setCurrentText(s1)
        w._client_edit.setText("BP")
        assert w._project_code_edit.text() == l1["project_code"]
        w._client_edit.setText("Somebody else")                        # the filled-in code no longer applies: cleared
        assert w._project_code_edit.text() == ""
        w._project_code_edit.setText("AZE0777")                        # typed by hand
        w._client_edit.setText("Another one")
        assert w._project_code_edit.text() == "AZE0777"
        w._client_edit.setText("BP")                                   # BP's code then takes the place
        assert w._project_code_edit.text() == l1["project_code"]
        w.deleteLater()
    finally:
        _restore(old)


def test_a_missing_project_code_is_red_only_while_a_ctr_is_being_entered():
    from PySide6.QtCore import QPoint
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("red")
    try:
        w = CTRTrackerWidget()
        edit = w._project_code_edit

        def painted_red() -> bool:
            c = edit.grab().toImage().pixelColor(edit.width() // 2, edit.height() // 2)      # what is really drawn
            return c.red() > 240 and c.green() < 225 and c.blue() < 225

        w.show()
        H.pump(5)
        assert not painted_red()                                        # an empty form is not shouting
        w._client_edit.setText("Somebody else")
        H.pump(5)
        assert painted_red() and "Type the Project Code" in edit.toolTip()
        edit.setText("AZE0777")                                         # typing clears it
        H.pump(5)
        assert not painted_red()
        edit.setText("")
        w._client_edit.setText("")
        w._site_combo.setCurrentIndex(0)
        H.pump(5)
        assert not painted_red()
        w._client_edit.setText("BP")                                    # BP without a site is red too
        H.pump(5)
        assert painted_red()
        w.close()
        w.deleteLater()
    finally:
        _restore(old)


def test_another_company_can_be_added_to_the_clients_that_use_the_location_list():
    from ctr_tools.tracker import is_location_client, project_code_for
    ship, mine, old = _setup("extend")
    before = list(C.CFG["ctr_tracker_location_clients"])
    try:
        site = next(iter(C.CFG["ctr_tracker_locations"]))
        assert project_code_for("Newco", site) is None and not is_location_client("")
        C.CFG["ctr_tracker_location_clients"] = before + ["Newco"]
        assert project_code_for("newco", site) == C.CFG["ctr_tracker_locations"][site]["project_code"]
    finally:
        C.CFG["ctr_tracker_location_clients"] = before
        _restore(old)


class _Answers:
    """Stands in for QMessageBox.question / warning: records the asks and answers as told."""
    def __init__(self, answer):
        self.answer, self.asked, self.warned = answer, [], []
        self._q, self._w = QMessageBox.question, QMessageBox.warning
        QMessageBox.question = staticmethod(lambda parent, title, text, *a, **k: (self.asked.append((title, text)), self.answer)[1])
        QMessageBox.warning = staticmethod(lambda parent, title, text, *a, **k: self.warned.append((title, text)))

    def restore(self):
        QMessageBox.question, QMessageBox.warning = self._q, self._w


def _enter(w, text):
    """The user types a Client and leaves the field (Enter, then losing focus: editingFinished comes twice)."""
    w._client_edit.setText(text)
    w._client_edit.textEdited.emit(text)
    w._client_edit.editingFinished.emit()
    w._client_edit.editingFinished.emit()


def test_the_config_of_every_test_is_in_the_sandbox():
    assert str(C._CONFIG_PATH).startswith(str(H.SANDBOX))


def test_a_client_that_names_bp_but_is_not_in_the_list_is_offered_for_the_list():
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("bpask")
    ans = _Answers(QMessageBox.StandardButton.Yes)
    before = list(C.CFG["ctr_tracker_location_clients"])
    try:
        w = CTRTrackerWidget()
        (s1, l1), _other = _two_sites(w)
        w._site_combo.setCurrentText(s1)
        _enter(w, "BP Exploration (Azerbaijan)")
        assert len(ans.asked) == 1 and "BP Exploration (Azerbaijan)" in ans.asked[0][1]      # once, not once per signal
        assert w._project_code_edit.text() == l1["project_code"]                              # Yes: it is a BP client now
        saved = json.loads(mine.read_text(encoding="utf-8"))["ctr_tracker_location_clients"]
        assert saved == before + ["BP Exploration (Azerbaijan)"] and C.CFG["ctr_tracker_location_clients"] == saved
        _enter(w, "bp exploration (azerbaijan)")                       # in the list now (capitals ignored): not asked again
        assert len(ans.asked) == 1
        w.deleteLater()
    finally:
        ans.restore()
        C.CFG["ctr_tracker_location_clients"] = before
        _restore(old)


def test_no_asks_again_the_next_time_and_names_without_the_word_bp_are_left_alone():
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("bpno")
    ans = _Answers(QMessageBox.StandardButton.No)
    before = list(C.CFG["ctr_tracker_location_clients"])
    try:
        w = CTRTrackerWidget()
        _enter(w, "BP Trading")
        assert len(ans.asked) == 1 and w._project_code_edit.text() == ""
        assert "ctr_tracker_location_clients" not in json.loads(mine.read_text(encoding="utf-8"))      # nothing saved
        w._client_edit.editingFinished.emit()                          # leaving the field again without typing: no second question
        assert len(ans.asked) == 1
        _enter(w, "BP Trading")                                        # entered again: asked again
        assert len(ans.asked) == 2
        for name in ("Alphabet", "Abpx", "Somebody else", "Turan Drilling", "", "BP", "bp exploration (caspian sea)"):
            _enter(w, name)
        assert len(ans.asked) == 2                                     # none of those is a BP lookalike outside the list
        w.deleteLater()
    finally:
        ans.restore()
        C.CFG["ctr_tracker_location_clients"] = before
        _restore(old)


def test_loading_a_ctr_with_a_bp_looking_client_asks_and_a_damaged_file_is_reported_not_overwritten():
    from ctr_tools.tracker import CTREntry
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("bpload")
    ans = _Answers(QMessageBox.StandardButton.Yes)
    before = list(C.CFG["ctr_tracker_location_clients"])
    try:
        w = CTRTrackerWidget()
        (s1, l1), _other = _two_sites(w)
        w._apply_loaded_entry(CTREntry(client="BP Exploration (Azerbaijan)", ctr_number="CTR-26-1", site_hint=s1, currency="USD"))
        assert len(ans.asked) == 1 and w._project_code_edit.text() == l1["project_code"]
        mine.write_text("{ broken", encoding="utf-8")
        broken = mine.read_bytes()
        C.CFG["ctr_tracker_location_clients"] = list(before)
        w._apply_loaded_entry(CTREntry(client="BP Gas Marketing", ctr_number="CTR-26-2", site_hint=s1, currency="USD"))
        assert len(ans.asked) == 2 and len(ans.warned) == 1 and mine.read_bytes() == broken      # told, not overwritten
        assert w._project_code_edit.text() == ""
        w.deleteLater()
    finally:
        ans.restore()
        C.CFG["ctr_tracker_location_clients"] = before
        _restore(old)


def test_loading_a_ctr_of_a_company_gives_its_code_even_though_the_site_sets_one_too():
    from ctr_tools.tracker import CTREntry
    from ctr_tools.tracker_window import CTRTrackerWidget
    ship, mine, old = _setup("load")
    try:
        w = CTRTrackerWidget()
        (s1, _), _other = _two_sites(w)
        w._apply_loaded_entry(CTREntry(client="Turan Drilling", ctr_number="CTR-26-1", site_hint=s1, currency="USD"))
        assert w._project_code_edit.text() == "AZE0104"
        w._apply_loaded_entry(CTREntry(client="BP", ctr_number="CTR-26-2", site_hint=s1, currency="USD"))      # a BP CTR: its site's code
        assert w._project_code_edit.text() == C.CFG["ctr_tracker_locations"][s1]["project_code"]
        w._apply_loaded_entry(CTREntry(client="Somebody else", ctr_number="CTR-26-3", site_hint=s1, currency="USD"))
        assert w._project_code_edit.text() == ""                                                               # not BP, no company: empty
        w.deleteLater()
    finally:
        _restore(old)


def test_saving_the_list_keeps_other_settings_and_applies_at_once():
    ship, mine, old = _setup("save", user={"ctr_tracker_companies": {"Old Co": "X1"}, "word_proposal": {"hotbed_rate": 77.0}})
    try:
        from ctr_tools.tracker import company_project_code
        assert company_project_code("old co") == "X1"
        C.save_tracker_companies({"New Co": "N9"})
        data = json.loads(mine.read_text(encoding="utf-8"))
        assert data["ctr_tracker_companies"] == {"New Co": "N9"} and data["word_proposal"]["hotbed_rate"] == 77.0
        assert company_project_code("New Co") == "N9" and company_project_code("Old Co") is None
        assert not list(mine.parent.glob("*.tmp"))
        mine.write_text("{ broken", encoding="utf-8")
        before = mine.read_bytes()
        try:
            C.save_tracker_companies({"X": "1"})
            raise AssertionError("a damaged file must not be overwritten")
        except ValueError:
            pass
        assert mine.read_bytes() == before
    finally:
        _restore(old)


def test_the_settings_row_edits_resets_and_lists_the_companies():
    from common import settings_view as SVW
    ship, mine, old = _setup("row", user={"ctr_tracker_companies": {"Old Co": "X1"}, "word_proposal": {"hotbed_rate": 77.0}})
    real_exec, real_q = SVW._CompaniesDialog.exec, QMessageBox.question
    try:
        w = H.generator()
        tab = SVW.SettingsTab(w)
        assert tab._counts["companies"].text() == "1 companies"
        dlg_entries = {}

        def fake_exec(self):
            self._add("New Co", "N9")
            self._add("new co", "N10")                                # the same company again (capitals): the last row wins
            self._add("No code", "")                                  # incomplete rows are dropped
            dlg_entries.update(self.entries())
            return SVW.QDialog.DialogCode.Accepted
        SVW._CompaniesDialog.exec = fake_exec
        tab._edit_companies()
        assert dlg_entries == {"Old Co": "X1", "new co": "N10"}
        assert json.loads(mine.read_text(encoding="utf-8"))["ctr_tracker_companies"] == {"Old Co": "X1", "new co": "N10"}
        assert tab._counts["companies"].text() == "2 companies" and SVW.backups_for(mine)
        QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Yes)
        tab._reset_companies()
        data = json.loads(mine.read_text(encoding="utf-8"))
        assert data["ctr_tracker_companies"] == SHIPPED["ctr_tracker_companies"] and data["word_proposal"]["hotbed_rate"] == 77.0
        assert tab._counts["companies"].text() == "2 companies"
    finally:
        SVW._CompaniesDialog.exec, QMessageBox.question = real_exec, real_q
        _restore(old)
