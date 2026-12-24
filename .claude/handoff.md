# Handoff — 2026-12-24 (1.0.30 part 4: hand-entered values, CTR currencies, USD transport, AZN third party section)

## Goal
CTR Generator, continuation of 1.0.30 (no version bump), before the code reform.

## Done
- Part 4 committed (`3c8e937`, not pushed). The user tried it and found no bugs.
- Offscreen tests passing: CTR currencies 6, formulas 16, third party section 5, generate rules 5, manual values 4, bulk choice 5, transport mark-up 8. USD and AZN CTR output checked as PDF.
- Both AZN templates build and keep the logo (the user renamed them `AZN_TEMPLATE_LEGACY.xlsx` / `AZN_TEMPLATE_NEW.xlsx` in `TEST_Files/CTR creator/`).
- Task log: MA280 renamed "Testing of 1.0.30", MA283-MA290 added, General Form rebuilt and checked.
- README updated for part 4 and the network check.

## In progress / not fully done
- README.md, `short_summaries.json` and this handoff are NOT committed.
- Full suite not completed since part 4 (last full pass, 538, was before it). `test_disparities.py` (template name edited), word proposal overview, "Go to missing value" and waiting-for-files tests not run.
- CTR Tracker / comparator reading a CTR with the new Third Party section: untested.
- `builder_azn.py` error text and USER_GUIDE may still name `AZN_TEMPLATE.xlsx`.
- .exe not built/verified (also not since the October restructure).
- Google trial: only step 1 (the check) exists. CTC (MA282): discussion only.

## Decisions (with reasoning)
- Sync: Google Sheets + service account (key typed once, kept in the user data folder, never in build/git). Trial = task log only; CTC needs an internal server with version checks. Graph/SharePoint out (data leaves corporate servers), shared folder out (online-only files), Outlook COM only as fallback.
- Overwrite safety: row snapshot at load, whole-content compare at Save, conflict window, read-back; one owner per row; Deleted marker.
- BP rule: BP > company code > none (red); "BP" as a whole word. The Tracker Location bucket still follows the site for every client (user has not confirmed).
- Reform: ARCHITECTURE.md first (does not exist yet), then shared UI helpers (`_group_css`, `_make_table`, `_file_picker_row`, `_highlight_row`, `_ro_item` in ctr_tools/window.py) to common/, then subfolders generator/, tracker/, word_proposal/ inside ctr_tools; config, paths, aliases, desc_renames, presets, stockcode_types, xl_formula, inspector and their JSON stay (Path(__file__), app.spec). window.py/app.py are NOT split. One move per commit, full suite each time.

## Next
User commits README + summaries + handoff, then a NEW session for the reform (start with ARCHITECTURE.md).

## Open questions
- Manager/IT: Google account for work data? HTTPS to the five hosts open? Who keeps the key? Which Outlook, Task Scheduler for normal users? Entry columns, "no tasks that day"?
- What exactly is CTC (inputs, outputs, who types)?
- Which Client texts do real BP CTRs show?

## Parked
- Daily send by Outlook; Google trial steps 2-6; CTC; MA133 / MA129; CDC scans / OCR; map picture and long script not updated for 1.0.28/1.0.29; deck draft 10 never opened in PowerPoint.

## Windows checks
- Generator: re-pick `AZN_TEMPLATE_NEW.xlsx`; ₼ / $ totals not clipped in the Transport table; Excel print preview of CTRs from the new template; logo present from the .exe.
- Tracker: BP CTR gets its Location's code; non-BP client without a company code → empty red field; BP-looking client asks once.
- Settings → Network check on a worker laptop.
- Still open from before: Standard pricebook check with real pricebooks; 1.0.27 Word proposal items.
