"""Settings -> Network check (Google): the checks behind the button, the verdict for each way it can go wrong, the report
text, and the button itself. A fake network stands in for the real one: nothing here contacts Google."""
from PySide6.QtWidgets import QApplication, QFileDialog

import harness as H
from common import network_check as NC
from common import settings_view as SVW


class FakeNet:
    """Everything reachable, certificates issued by Google; each test breaks one thing."""
    def __init__(self, dead=(), issuer=None, certifi_ok=None, proxies=None, http_fail=()):
        self.dead, self.issuer, self.certifi_ok = set(dead), issuer or {}, certifi_ok
        self._proxies, self.http_fail, self.calls = proxies or {}, set(http_fail), []

    def proxies(self):
        return self._proxies

    def host(self, host, cafile=None):
        self.calls.append(("host", host, cafile))
        if cafile:
            return (self.certifi_ok, "TLS TLSv1.3" if self.certifi_ok else "TLS failed (certificate verify failed)", "Google Trust Services")
        if host in self.dead:
            return False, "DNS failed (no such host)", ""
        return True, "TLS TLSv1.3", self.issuer.get(host, "Google Trust Services")

    def http(self, url, data):
        self.calls.append(("http", url, data))
        if any(h in url for h in self.http_fail):
            return False, "failed (timed out)"
        return True, "Google answered HTTP 403 PERMISSION_DENIED (expected for an empty request)"

    def certifi_file(self):
        return None if self.certifi_ok is None else "/fake/certifi.pem"


def test_everything_reachable_is_ok_and_sends_nothing_but_empty_requests():
    net = FakeNet()
    rep = NC.run_checks(net)
    assert rep.ok and "Everything is reachable" in rep.verdict
    assert [h for k, h, _c in net.calls if k == "host"] == [h for h, _ in NC.HOSTS]
    posts = [d for k, u, d in net.calls if k == "http" and d is not None]
    assert posts == [b""]                                           # the token endpoint gets an EMPTY body, no key, no data
    certifi_line = next(l for l in rep.lines if l.section == "certifi")
    assert certifi_line.ok is None and "skipped" in certifi_line.text


def test_a_blocked_host_is_reported_with_its_reason_and_the_verdict_names_it_as_a_problem():
    rep = NC.run_checks(FakeNet(dead=["sheets.googleapis.com"], http_fail=["oauth2"]))
    assert not rep.ok and "blocked" in rep.verdict
    bad = {l.label: l.text for l in rep.lines if l.ok is False}
    assert "DNS failed" in bad["sheets.googleapis.com"] and "timed out" in bad["Token endpoint"]


def test_a_certificate_not_issued_by_google_means_https_inspection():
    rep = NC.run_checks(FakeNet(issuer={"sheets.googleapis.com": "ACME Corp Security", "docs.google.com": "ACME Corp Security"}))
    assert not rep.ok and "inspects HTTPS" in rep.verdict
    assert "docs.google.com" in rep.verdict and "sheets.googleapis.com" in rep.verdict


def test_certifi_failing_when_the_system_certificates_pass_is_its_own_verdict():
    rep = NC.run_checks(FakeNet(certifi_ok=False))
    assert not rep.ok and "certifi" in rep.verdict
    assert NC.run_checks(FakeNet(certifi_ok=True)).ok


def test_the_report_hides_a_proxy_password_and_has_no_user_name():
    rep = NC.run_checks(FakeNet(proxies={"https": "http://alice:secret@proxy.corp:8080"}))
    text = NC.format_report(rep)
    assert "secret" not in text and "alice" not in text and "***@proxy.corp:8080" in text
    assert text.startswith("Google connection check") and "RESULT: Everything is reachable" in text
    assert "OK   sheets.googleapis.com" in text
    bad = NC.format_report(NC.run_checks(FakeNet(dead=["accounts.google.com"])))
    assert "FAIL accounts.google.com" in bad and "RESULT (problem)" in bad


def _tab():
    w = H.generator()
    return SVW.SettingsTab(w)


def test_the_button_runs_off_the_ui_thread_shows_the_report_and_copy_and_save_work():
    tab = _tab()
    tab.show()
    H.pump(5)
    assert not tab._net_out.isVisible() and not tab._net_copy.isVisible()      # nothing shown (and no taller window) before the first run
    tab._net_factory = lambda: FakeNet(dead=["docs.google.com"])
    tab._net_btn.click()
    assert not tab._net_btn.isEnabled()                                         # busy while it runs
    assert H.wait(lambda: tab._net_btn.isEnabled() and tab._net_report, 20)
    assert tab._net_out.isVisible() and tab._net_copy.isVisible() and tab._net_save.isVisible()
    assert "FAIL docs.google.com" in tab._net_out.toPlainText()
    assert tab._net_note.text().startswith("✖") and "blocked" in tab._net_note.text()
    tab._copy_network_report()
    assert QApplication.clipboard().text() == tab._net_report
    out = H.SANDBOX / "net_report.txt"
    real = QFileDialog.getSaveFileName
    QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (str(out), "Text (*.txt)"))
    try:
        tab._save_network_report()
    finally:
        QFileDialog.getSaveFileName = real
    assert out.read_text(encoding="utf-8") == tab._net_report
    tab._net_factory = lambda: FakeNet()                                        # a second run on a good network turns it green
    tab._net_btn.click()
    assert H.wait(lambda: tab._net_btn.isEnabled() and tab._net_note.text().startswith("✔"), 20)
    tab.close()
