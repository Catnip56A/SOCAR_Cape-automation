"""common/network_check.py — can this laptop reach the Google hosts a Google-Sheets task log would use?

Runs inside the app (Settings → Network check) with the same network code the app uses elsewhere
(`urllib`, as the CBAR rates do: the system proxy and the certificates of the computer), so the answer is the
real one for this laptop, with no terminal and no extra program. See `.claude/specs/google_sheets_task_log.md`.

What it does: DNS, port 443 and the TLS handshake for each host, who issued the certificate (Google Trust Services =
nobody intercepts; anything else = the company inspects HTTPS), and three plain requests whose *error* answer from
Google proves the host is reachable. It sends NO key, NO sign-in and NO user data, and changes nothing.

The network itself is behind the small `Net` class, so a test can replace it with a fake one.
"""
from __future__ import annotations

import json
import platform
import socket
import ssl
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime

TIMEOUT = 10.0
HOSTS = (
    ("accounts.google.com", "sign-in"),
    ("oauth2.googleapis.com", "token endpoint of a service account"),
    ("sheets.googleapis.com", "the Sheets API"),
    ("www.googleapis.com", "other Google APIs"),
    ("docs.google.com", "opening the sheet in a browser"),
)
PROBES = (       # (label, url, POST body or None): an empty request; Google's error answer is the expected result
    ("Sheets API", "https://sheets.googleapis.com/v4/spreadsheets/connection-check", None),
    ("Token endpoint", "https://oauth2.googleapis.com/token", b""),
    ("docs.google.com", "https://docs.google.com/", None),
)


@dataclass
class Line:
    section: str            # "hosts" | "requests" | "certifi" | "info"
    label: str
    ok: bool | None         # None = information only
    text: str


@dataclass
class Report:
    lines: list[Line] = field(default_factory=list)
    ok: bool = False
    verdict: str = ""


class Net:
    """The real network. A test replaces it with an object that has the same methods."""

    def proxies(self) -> dict[str, str]:
        return urllib.request.getproxies()

    def host(self, host: str, cafile: str | None = None) -> tuple[bool, str, str]:
        """DNS -> TCP 443 -> TLS handshake. Returns (ok, message, certificate issuer)."""
        try:
            addr = socket.getaddrinfo(host, 443, proto=socket.IPPROTO_TCP)[0][4][0]
        except OSError as e:
            return False, f"DNS failed ({e})", ""
        try:
            sock = socket.create_connection((host, 443), timeout=TIMEOUT)
        except OSError as e:
            return False, f"could not connect to {addr} on port 443 ({e})", ""
        try:
            ctx = ssl.create_default_context(cafile=cafile) if cafile else ssl.create_default_context()
            with ctx.wrap_socket(sock, server_hostname=host) as tls:
                cert = tls.getpeercert() or {}
                issuer = dict(x[0] for x in cert.get("issuer", ())).get("organizationName", "unknown")
                return True, f"TLS {tls.version()}", issuer
        except ssl.SSLError as e:
            return False, f"TLS failed ({e.reason or e})", ""
        except OSError as e:
            return False, f"TLS failed ({e})", ""

    def http(self, url: str, data: bytes | None) -> tuple[bool, str]:
        """One plain HTTPS request. Any HTTP answer, even an error status, proves the host is reachable."""
        req = urllib.request.Request(url, data=data, method="POST" if data is not None else "GET")
        if data is not None:
            req.add_header("Content-Type", "application/x-www-form-urlencoded")
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
                return True, f"HTTP {r.status}"
        except urllib.error.HTTPError as e:                       # Google answered: reachable
            what = ""
            try:
                err = json.loads(e.read().decode("utf-8", "replace")).get("error", "")
                what = err if isinstance(err, str) else err.get("status", "")
            except Exception:
                pass
            return True, f"Google answered HTTP {e.code} {what}".rstrip() + " (expected for an empty request)"
        except urllib.error.URLError as e:
            return False, f"failed ({e.reason})"
        except Exception as e:                                    # a timeout, a reset
            return False, f"failed ({e})"

    def certifi_file(self) -> str | None:
        """Path of certifi's certificate list when it is installed (what a bundled 'requests' would trust)."""
        try:
            import certifi
        except ImportError:
            return None
        return certifi.where()


def _mask_proxy(url: str) -> str:
    if "@" in url and "://" in url:
        scheme, rest = url.split("://", 1)
        return f"{scheme}://***@{rest.split('@', 1)[1]}"
    return url


def _google_issuer(issuer: str) -> bool:
    return "google" in issuer.lower()


def run_checks(net: Net | None = None, progress=None) -> Report:
    """Run every check. `progress(text)` (optional) is told what is being checked, for a status line."""
    net = net or Net()
    say = progress or (lambda _t: None)
    rep = Report()
    add = lambda section, label, ok, text: rep.lines.append(Line(section, label, ok, text))

    proxies = net.proxies()
    add("info", "Proxy", None, ", ".join(f"{k}={_mask_proxy(v)}" for k, v in proxies.items()) if proxies else "none set")

    issuers: dict[str, str] = {}
    for host, why in HOSTS:
        say(f"Checking {host} …")
        ok, msg, issuer = net.host(host)
        issuers[host] = issuer
        add("hosts", host, ok, f"{msg}; certificate issued by {issuer}  [{why}]" if ok else f"{msg}  [{why}]")

    for label, url, data in PROBES:
        say(f"Asking {label} …")
        t = time.time()
        ok, msg = net.http(url, data)
        add("requests", label, ok, f"{msg}  [{time.time() - t:.1f}s]")

    cafile = net.certifi_file()
    if cafile:
        say("Checking with certifi's certificates …")
        ok, msg, issuer = net.host("sheets.googleapis.com", cafile)
        add("certifi", "sheets.googleapis.com", ok,
            f"{msg}; certificate issued by {issuer}" if ok else msg)
    else:
        add("certifi", "certifi", None, "not installed here: skipped (nothing to worry about)")

    hosts_ok = all(l.ok for l in rep.lines if l.section in ("hosts", "requests"))
    foreign = sorted({h for h, i in issuers.items() if i and not _google_issuer(i)})
    certifi_failed = any(l.section == "certifi" and l.ok is False for l in rep.lines)
    if not hosts_ok:
        rep.ok = False
        rep.verdict = ("Something is blocked: show the red lines to IT (the hosts above must be reachable "
                       "on port 443).")
    elif foreign:
        rep.ok = False
        rep.verdict = ("Reachable, but the certificate of " + ", ".join(foreign) + " was not issued by Google: the "
                       "company probably inspects HTTPS. Tell IT; the app may need the company's certificate.")
    elif certifi_failed:
        rep.ok = False
        rep.verdict = ("Reachable with this computer's certificates, but not with certifi's: a bundled library "
                       "would fail. Tell IT (HTTPS inspection).")
    else:
        rep.ok = True
        rep.verdict = "Everything is reachable: this laptop can talk to Google."
    return rep


_TITLES = {"info": "This computer", "hosts": "1. Hosts (DNS, port 443, TLS)",
           "requests": "2. Empty requests (an error answer from Google is expected)",
           "certifi": "3. The same with certifi's certificates"}


def format_report(rep: Report, when: datetime | None = None) -> str:
    """The report as plain text (what Copy and Save report give; no user name, no proxy password)."""
    when = when or datetime.now()
    out = ["Google connection check", f"Time: {when:%Y-%m-%d %H:%M}",
           f"System: {platform.system()} {platform.release()}, Python {platform.python_version()}", ""]
    last = None
    for l in rep.lines:
        if l.section != last:
            if last is not None:
                out.append("")
            out.append(_TITLES.get(l.section, l.section))
            last = l.section
        mark = "  " if l.ok is None else ("OK   " if l.ok else "FAIL ")
        out.append(f"  {mark}{l.label}: {l.text}")
    out += ["", ("RESULT: " if rep.ok else "RESULT (problem): ") + rep.verdict]
    return "\n".join(out) + "\n"
