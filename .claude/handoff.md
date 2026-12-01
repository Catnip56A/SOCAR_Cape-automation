# Handoff — 2026-12-01 (1.0.28, purchase orders in the CTR Tracker)

## Goal
CTR Tracker, 1.0.28: purchase orders (closed PO status, four PO types, Standard pricebook check), bulk delete, MR lookup. VERSION is 1.0.28.

## Done
- Nine commits ("part 1" … "part 9", one feature each, docs and tests inside): closed PO → PO Status W, PD&MS, CDC, Standard + Type of PO choice, bulk delete + Type of PO open for PD&MS/CDC, PO list improvements (PO Valid to, whole note, revision, grey CTR file button, page-break fix), MR lookup, MR info button + hidden pages, Standard pricebook check.
- Verified: about 70 offscreen PO / MR / pricebook tests pass; window-size, inspector and template-config tests pass. The user ran the Windows checklist (items 1-8: PO status, type dropdown, PD&MS/CDC, Standard + pricebook, notes, bulk delete, MR lookup, layout) and said all of it works.
- Task log updated this session: MA265-MA274 added (1.0.28), General Form rebuilt and read back; short_summaries.json has the two new 1.0.28 lines.

## In progress / not fully done
- Not verified: the full 469+ suite was not re-run (only the PO area and a few others; a `-k tracker` run timed out). No .exe build was made (the user said "later build").
- Pricebook check was only tried with test copies of the dummy pricebooks (the dummies carry placeholder prices 5 / 1); real pricebooks not tried.
- PD&MS PO revision: not built; the user writes it by hand and will clarify where it goes.
- Scanned CDC POs (`CDC PO26-3127_Signed.pdf`, `…3846…`) are still unreadable (no text layer, no OCR in the app).

## Decisions (with reasoning)
- The user picks the type of PO (BP (SAP) / Standard / PD&MS / CDC) and a file of another structure is declined: no guessing, to avoid false positives.
- Description picking is off only when a PO has no description (PD&MS, CDC); Standard keeps it.
- An MR's own CTR = the one on the page whose sheet name contains "socar", else the first on a visible page; hidden / very hidden pages (macro template CH-/NCH-) are marked and never primary.
- Unit names that count as the same (HR = HUR …) are an editable list in config (`pricebook_uom_aliases`); description must be 90 % alike (`pricebook_desc_min`).
- The page-break fix is needed by the Standard reader (a part number can sit after a page break).
- No Co-Authored-By line in commits (the user's rule). History was rewritten from 10 messy commits to 9 clean ones; backup branch `backup-1.0.28-before-reform` still exists.
- The user dropped "app optimizations" ("no need").

## Next
Ask the user what comes next (build, PD&MS revision, real pricebook test, or the Word proposal Windows checks from 1.0.27).

## Open questions
- Where does a PD&MS revision go (written by hand by the user)?
- Delete the branch `backup-1.0.28-before-reform`?
- A CDC text version of the scanned POs is still to come.

## Parked
- MA133 (new CTR Request form, 0 %) and MA129 (contract terms and pricebooks per company, 1 %) stay until feature development ends.
- CDC scans / OCR; a standard-PO pricebook upload per company (MA129).

## Windows checks
1.0.28 checklist done by the user. Still open: the Standard pricebook check with the real pricebooks; the 1.0.27 items (Word proposal template folder, Templates… window, cover text and page breaks in Word).
