# Handoff — 2026-12-24 (1.0.30: MR only, tracker Project Code, Google network check; sync research)

## Goal
1.0.30 across MR vs CTR Comparator, CTR Tracker and Settings; research on syncing the commercial department's task log / CTC.

## Done
- MR only tick + missing-days warning in the cost view: `tests/test_mr_only.py` (6); the user did Windows checks 1-6.
- Tracker Project Code: Location list codes only for BP clients (`ctr_tracker_location_clients`), company code otherwise, else empty + red; BP-looking Client (word BP) offers "add to the BP list". 12 offscreen tests; Windows NOT checked.
- Settings → Network check (Google): `common/network_check.py`, fake-network tests; one real run from WSL (all OK). NOT run on a worker laptop.
- Full suite 538 passed, 0 failed (2026-12-24, after the last code change). VERSION 1.0.30, CHANGELOG, README, USER_GUIDE, tests/README, spec `.claude/specs/google_sheets_task_log.md` written.
- Task log (Excel): MA279-MA282 added, all four sheets refreshed (timestamped backup in the repo root, git-ignored).

## In progress / not fully done
- Commits: four commands were given (parts 1-3 + documents); whether the user ran them is unknown. handoff.md is NOT in them.
- Task log still lacks rows for: tracker fix, BP prompt, network check, ARCHITECTURE.md, the reform; and the Shortened Form row for 1.0.30 (it lists released tasks only).
- .exe not built/verified (also not since the October restructure).
- Google trial: only step 1 (the check) exists; steps 2-6 of the spec unbuilt. CTC (MA282): nothing but discussion.

## Decisions (with reasoning)
- Sync: Google Sheets + service account (key typed once, copied to the user data folder, never in build/git; sheet restricted, humans = Viewers). Trial = task log only; CTC needs an internal server with version checks (IT prefers it). Graph/SharePoint out (data leaves corporate servers), shared folder out (online-only files), Outlook COM only as fallback.
- Overwrite safety: snapshot of the row at load, compare whole content at Save, conflict window, read-back; one owner per row; Deleted marker.
- BP rule order: BP > company code > none (red); "contains BP" = whole word, asked once per entry, again when re-entered; the Tracker Location bucket still follows the site for every client (user has not confirmed).
- Reform plan (next part of 1.0.30): ARCHITECTURE.md first, then shared UI helpers (`_group_css`, `_make_table`, `_file_picker_row`, `_highlight_row`, `_ro_item` in ctr_tools/window.py) to common/, then subfolders inside ctr_tools (generator/, tracker/, word_proposal/); config, paths, aliases, desc_renames, presets, stockcode_types, xl_formula, inspector and their JSON stay at ctr_tools/ (Path(__file__) and app.spec). window.py/app.py are NOT split. One move per commit, full suite each time.
- The test harness already sandboxes the config path (checked); the stand-alone check script was removed (in-app only).

## Next
Ask whether the four commits were made; user builds the .exe and does the Windows checks; then a NEW session for the reform (start with ARCHITECTURE.md). Add the task log rows when asked.

## Open questions
- Manager/IT: Google account for work data? HTTPS to the five hosts open? Who keeps/rotates the key? Which Outlook, Task Scheduler for normal users? Entry columns and "no tasks that day" behaviour.
- What exactly is CTC (inputs, outputs, who types)? Roles and conflict rules for it.
- Which Client texts do real BP CTRs show (only `BP` seen in test files)?

## Parked
- Daily send by Outlook; Google trial steps 2-6; CTC; MA133 / MA129; CDC scans / OCR; map picture and long script not updated for 1.0.28/1.0.29; deck draft 10 / plan never opened in PowerPoint / Word.

## Windows checks
- Tracker: BP CTR gets its Location's code; non-BP client without a company code → empty red field; `BP Exploration (Azerbaijan)` asks once, Yes fills the code, No asks again next entry.
- Settings → Network check: on a worker laptop (colours, Copy, Save report, small window still scrolls).
- Still open from before: Standard pricebook check with real pricebooks; 1.0.27 Word proposal items.
