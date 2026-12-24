# Task log sync through Google Sheets — trial specification (draft, 2026-12-24)

Status: **research / trial design. Nothing in the sync is built.** Written from the discussion of 2026-12-08 to 2026-12-24.
Scope of the trial: the commercial department's **task log only**. CTC (cost to complete) is NOT part of it: it holds
money figures with rules (approval, totals) that a spreadsheet cannot enforce.

## 1. Why this, and the limits it works within

- The laptops have no internet access except Outlook; no admin rights, no PowerShell / terminals; no access to the
  server the department's files live on; a shared folder does not work (files are online-only until opened).
- The task log has no private data (colleagues' statement) — IT's approval of Google is still to be asked (§8).
- A department-owned Google account (nobody personal owns it) owns the sheet. A **service account** (a robot login) is
  the only editor; its key file is what the app uses. People who open the sheet in a browser are **Viewers**.
- Sharing stays **restricted** (named accounts only, never "anyone with the link"). The key authenticates the robot,
  the sheet must still be shared with the robot's address.

## 2. Design (agreed)

- The app keeps a **local copy**; it works offline. The UI shows what was fetched; **nothing goes to the sheet until the
  user presses Save**. A Refresh button and "last fetched at …" show how old the view is.
- Every task has a **stable Task ID** (a UUID, shown with the department's own prefix). The app finds a row by its
  ID, never by position. Nobody sorts or inserts rows in the sheet by hand.
- One owner per task: a worker edits only their own rows (a UI safeguard; the worker name is self-declared, as in the
  old Excel log). Deleting is a marker (a Deleted column), never a real delete.
- **Overwrite warning at Save:** the app remembers a snapshot of each row when it loads it. At Save it reads the row
  again and compares the **whole content** with the snapshot. Different (changed by someone else or by hand in the
  sheet) -> a conflict window, nothing written. Same -> write, then read back to confirm. No script on the Google side.
- **Conflict window:** the message says who/when if known; three columns per changed field (when I started, my edit,
  now in the sheet); fields only one side changed are resolved automatically; a choice per field both changed
  (keep mine / take theirs / type another value). The user's edit stays as a draft until resolved; after the choice the
  app saves again against the new snapshot; if it changed a second time the window comes back once, then stops.
- A deleted-in-the-meantime row: "restore with my edit" or "discard my edit".
- A **daily local backup** (an Excel export of the log) so a damaged sheet can be rebuilt.
- The key file: the user selects it once; it is **copied to the user's data folder, never into the build, never into git**.
  Never printed in a log, the Inspector or an error message. Optional: store it protected for that Windows user.
  A rejected key gives "the key was rejected, enter the new key". Rotation: new key in Google Cloud, send to the department,
  delete the old one.
- The sheet's Excel export keeps the format of the department's task log (columns like the existing log, plus Worker).

## 3. Step 1 of the trial — "Check Google connection" in Settings (build first)

A button in **Settings** (a "Network check" group) because the workers have no terminal: the check must run inside the
app they already have, with the **same network code the sync will use** (proxy, certificates), so its answer is the real one.

- Runs off the UI thread; results appear in a window with a copy button and a **Save report** (text file).
- Checks, each with OK / FAIL and the reason: DNS, port 443 and the TLS handshake for `accounts.google.com`,
  `oauth2.googleapis.com`, `sheets.googleapis.com`, `www.googleapis.com`, `docs.google.com`; the **certificate issuer**
  (Google Trust Services = nobody intercepts; anything else = the company inspects HTTPS); the detected proxy (password
  hidden); one **empty** request to the Sheets API and to the token endpoint (Google's error answer proves they are reachable).
- Sends **no key, no sign-in, no user data**. Changes nothing.
- It lives only in the app (`common/network_check.py` + the Settings group); there is no separate script to carry to a laptop.
- A plain-language verdict at the end ("everything reachable" / "blocked: show these lines to IT").
- Tested offscreen with a fake network layer (OK, DNS fail, TLS fail, certificate issuer not Google); the real result needs a
  worker laptop. Quick first sign without the app: the laptop's browser opening `https://sheets.googleapis.com/v4/spreadsheets/test`
  and showing a Google error (a browser may use other proxy / certificate settings, so it is not proof).

## 4. Later steps (only after Step 1 passes and IT agrees)

2. Settings: choose the key file and the sheet (ID or link); a "Test the sheet" button that reads the header row.
3. Read-only: fetch the log and show it in the UI.
4. Save with the snapshot comparison, the conflict window and the read-back; a fake sheet backend for tests.
5. Daily backup export; the department total view and its Excel export (the "one total log").
6. Sending the daily total by Outlook (separate question; the sync may make it unnecessary).

## 5. What the sheet cannot do (accepted)

No transactions: the gap between "check" and "write" is a fraction of a second; with one owner per row a clash in it is
very unlikely and the read-back shows it afterwards. Anyone with edit access can change rows by hand: keep people as Viewers.
No per-row permissions. Limits on API calls and cells exist (read the current quota page before relying on a number).

## 6. Not for this trial

CTC and other money figures (see the sync discussion: a central server with version checks is the better home for them);
roles and approvals; sending to people outside the department.

## 7. Risks to check on a real laptop

HTTPS inspection by the company (certificate); a proxy the app does not use; antivirus on a new library in the .exe;
the key file protected on the user's profile; a bigger build with the Google library.

## 8. Questions for IT / the manager (waiting)

1. May the department use a Google account for work data (task log, no client secrets)? Who holds its recovery?
2. Is HTTPS to the five hosts in §3 open from the laptops? Does the company inspect HTTPS?
3. Who stores and rotates the service account key?
4. Which Outlook the laptops have, and whether Task Scheduler works for a normal user (needed only for the daily send in §4.6).
5. Entry columns of the department's log (like the existing log, with what replacing Version / App Part / Functionality),
   and the behaviour when a worker enters no tasks in a day.
