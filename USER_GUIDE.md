# SOCAR Cape Automation — User Guide

This guide describes **version 1.0.30** of the app. One window, three tools on tabs, plus Settings and the Inspector:

| Tab | What it is for | Guide |
|---|---|---|
| **MR vs CTR Comparator** | Compare Material Requisitions with CTRs (or with a Word proposal): matches, differences, statistics, cost of the documents | [Part 1](#part-1--mr-vs-ctr-comparator) |
| **CTR Generator** | Make the AZN and USD CTR spreadsheets (and the Word proposal) from a CTR Request, priced from the pricebooks and SAGE | [Part 2](#part-2--ctr-generator) |
| **CTR Tracker** | Write a generated CTR, and the customer's purchase order (PO), into the master tracker workbook | [Part 3](#part-3--ctr-tracker) |
| **⚙ Settings** (left end of the tab bar) | What the app remembers between runs: paths, saved lists, company codes, short company names, template config | Part 2, [Settings](#settings) |
| **Inspector (F12)** | A read-only panel showing what the app is doing, with a Snapshot for bug reports | [Part 4](#part-4--inspector-f12) |

The changes of each release are in `CHANGELOG.md`; the short overview of the project is in `README.md`.

---

# Part 1 — MR vs CTR Comparator

---

## What the Comparator does

The MR vs CTR Comparator is a desktop tool for the SOCAR Cape commercial team. It lets you load one or more **Material Requisition (MR)** Excel files and one or more **Cost Time Resource (CTR)** Excel files, then compares them side-by-side to find:

- Items that appear in **both** documents (matched)
- Items that are in the MR but **missing from the CTR**
- Items that are in the CTR but **missing from the MR**
- Rows where the **quantity or unit** of a matched item differs between the two documents

The result can be reviewed on screen and downloaded as an Excel report.

---

## Application layout

The application window is divided into two main areas stacked vertically:

**Top area — Upload & Configure**
A scrollable panel with two columns side by side: the left column for MR files and the right column for CTR files. Each column has three numbered steps.

**Bottom area — Results**
A collapsible panel that appears after you click Compare. It shows a row of summary counts at the top, then the result tabs (Matched / Only in MR / Only in CTR / Needs Review / Error Data / Statistics), and download and save buttons at the bottom. In a narrow window the Statistics toolbar wraps onto a second line, and the tab can be scrolled.

Under the progress indicator, **Compare** and **Load Comparison…** share one line (same size), and the **SAGE Export** field (the file used for the cost statistics) sits on the line below them, followed by one line with the **USD Pricebook** and **Combined DB** fields (the files the *Document price* view needs for equipment rates; all three are shared with the CTR Generator tab).

**Ctrl+F** in any table or tree opens a find bar over it: type to search every visible column, **Enter** (or ▶) goes to the next match and **Shift+Enter** (◀) to the previous one, with a counter such as “3 of 12”; **Esc** closes it. It only moves between matches — the “Filter rows” boxes are what hide rows.

In every table, if a cell's text is cut off because the column is too narrow, rest the mouse on the cell to see the whole text in a tooltip (a cell that already has its own hint shows the full text first, then the hint).

A progress indicator at the very top of the window shows which step you are on: Upload Files → Select Tables → Compare & Review.

---

## Step-by-step usage

### Step 1 — Upload files

1. In the **MR column** (left side, blue border), click **Browse…**
2. Select one or more Excel files that contain MR data. You can select multiple files at once.
3. The file names appear in a list below the button, each with a **✕** button that removes just that file (and all its tables) without touching the others.
4. Repeat the same process in the **CTR column** (right side, teal/green border).

> You can upload multiple MR files and multiple CTR files. The app merges all checked tables from all files before comparing.

To remove all loaded files from one side at once, click **Clear**.

**If a file is edited after you added it** (for example you fixed a quantity in Excel), its name turns orange with ⟳ and a **⟳ Reload changed files** button appears above the lists — the tables you see are still the old version until you reload. Press it (or choose *Reload them and compare* in the warning Compare shows) and the app re-reads the file from where you added it and replaces its tables; sheets you had unticked stay unticked. If the file was deleted or moved you choose: **Locate it…**, **Remove it from the list**, or **Keep the old tables**. A file that cannot be read (for example locked) keeps its old tables and is named in a message; the other files still reload. After a reload press **Compare** again. If you Browse for a file whose name is already in the list, the new file **replaces** the earlier one (its tables are swapped, never doubled). If a file cannot be reloaded, the message also offers **Compare anyway** with its old tables. Files opened from a saved comparison have no file to reload from.

**Proposal mode.** Tick **Proposal mode** (next to *Match by*) to compare an MR with a **Word proposal** — the Word document (`.docx`) you send to the customer — instead of a CTR. In the CTR column, **Browse…** then also offers Word files. The app reads the proposal's items table (Description, UOM, Qty, Costs, Total; the totals rows are skipped) and pairs its lines with the MR **by Description**, because a proposal has no Stock Codes. The proposal's prices appear in the *Rate (CTR)* column but are **not compared** with anything. In this mode the Stock Code column is named **Identifier**, and the columns a proposal cannot fill — Identifier, Rechargeable (MR), Allocation, Days (MR), Days (CTR) and Local cost — start **hidden**; the **Columns** button (or a right-click on a header) shows them again. A saved comparison does not remember Proposal mode.

**MR only.** To analyse MR files **without any CTR**, tick **MR only** (next to *Proposal mode*) and press Compare — no CTR file is needed. Every MR row is listed under **Only in MR**; Matched and Only in CTR stay empty. The Statistics tab works from the MR rows. An equipment line normally takes its Days from the matching CTR row; with no CTR there is none, so its Days cell is orange — double-click it and type the days to get the cost. The tick only counts while **no CTR or proposal is loaded**: once you add one it is greyed out and Compare works as usual (the tick comes back if you remove the CTR). MR only also works with Proposal mode. A saved comparison does not remember that it was MR only.

**Days warning.** When equipment lines have no Days (in the cost view as well as in Document price), the Statistics tab shows a banner with the number of Stock Codes concerned; they are shown in red and are not counted until you type the days.

---

### Step 2 — Select tables

After files are loaded, the app automatically detects tables inside each Excel file (using named ranges — see the Excel preparation section below).

Each detected table appears as a **checkbox item** in the table list. Tables are checked by default. Uncheck any table you do not want to include in the comparison.

**MR Socar-Cape sheet.** Each MR also gets a "Socar-Cape sheet" row at the end of its group. It is the MR's cover sheet, which has the same structure as the `CH-*`/`NCH-*` sheets but repeats the whole request, so it is **unticked by default**. Tick it when you need it — instead of, or together with, the `CH-*`/`NCH-*` sheets (using both counts every row twice). If an MR has no `CH-*`/`NCH-*` data, its row is highlighted amber as a hint; the decision is always yours. If a file has no readable cover sheet the row is shown greyed out. This applies to MR files only.

Below the checklist is a **live preview** of the data that will be used (the combined rows from all checked tables). This updates automatically as you check or uncheck items.

---

**PO check of the ticked MR sheets.** Each **ticked** MR sheet gets a mark in front of it: the PO written in the sheet's PO cell (**E3** by default: the PO number, then the PO title; `4301489488-7-8` means PO 4301489488, lines 7 and 8) is looked up in the **CTR Tracker** — the tracker rows of the CTR *that sheet* names, the same lookup as MR Lookup on the CTR Tracker tab. **✔** (green): the PO is there and so is every line named. **✖** (red): the PO is not on that CTR, or a named line is not. **?** (yellow, bold): nothing to compare — the cell is empty, the sheet names no CTR, the tracker file is not set, or the cell names no line while the tracker has lines. **⚠** after the mark: the PO is CLOSED in the tracker's PO Status column. Hover the mark for what is right and wrong. Leading zeros and the PD&MS `PO-` prefix are ignored. The tracker file is the one chosen on the CTR Tracker tab; it is read in the background (a few seconds) and again when it changes. The cell is the setting `mr_po_check.po_cell` in `template_config.json`. The cell is saved with a comparison; a comparison saved before 1.0.29 shows **?** with a tooltip saying so, until the MR file is added again.

**Parse notes.** The app never drops a CTR line without saying so. A table whose label shows **⚠ n note(s)** (yellow) may have lines that were *not* compared — hover it for the details; **ⓘ lines skipped** means only lines that cannot be compared (a totals row, a line without a Description or Quantity) were left out, which is normal. A **line without a Stock Code** — a forklift, a truck, a minibus — is kept when it has a Description and a Quantity, and is compared **by Description** (see *Match by*); it is not part of the cost statistics, which need a Stock Code. A Stock Code column that has no header in the CTR is found by its content and reported. An **MR page that names another CTR** than the loaded one (for example a stale *NCH-1* page left over from an earlier request) shows **⚠ other CTR** in Step 2 with both numbers in its tooltip, and a hint to use the *Socar-Cape* sheet when that one matches; it stays ticked — you decide. A file that was read but is **faulty** (for example no Quantity or Description column is recognised) is reported in a **“Problems found in the files”** window when you browse it, and its entry in Step 1 turns red with a ⚠ — hover it for the list. The saved Excel report has a **Parse Notes** sheet with the same messages.

### Step 3 — Settings

**Match by** — the dropdown on the hint line above **Compare** chooses how rows are paired:

- **Stock Code, then Description** (default) — rows are paired by Stock Code first; the rows left over are paired by Description.
- **Stock Code only** — only Stock Codes; a row without a code is not compared.
- **Description only** — only descriptions. Only **letters and digits** count, in any case, so *Hot-wash hose 3/8"* and *HOT WASH HOSE 3/8* are the same item.

A row with no partner stays under **Only in MR** / **Only in CTR** (with its Stock Code). When one side has several rows for the same item, the **Combined View** adds their quantities, exactly as it does for a Stock Code. A row paired by Description shows the normalised description in the Stock Code column and has no SAGE cost, because it has no Stock Code in common. Your choice is **remembered** the next time you open the app, and applies at the next Compare.


**Join key** — a dropdown that lets you choose which column to use for matching rows between MR and CTR. The default is **Stock Code**. Only choose a different column if your files do not contain a Stock Code column.

**Filter** — an optional comma-separated list of stock codes. If filled in, only those codes are included in the comparison. Leave blank to compare all items.

Both the MR column and the CTR column have their own join key and filter settings.

---

### Clicking Compare

Once at least one MR table and one CTR table are loaded, the **Compare** button at the bottom of the upload area becomes active.

Click **Compare** to run the comparison. The results panel expands to fill most of the window.

---

## Reading the results

### Summary counts (top of results panel)

Three boxes show:
- **Matched keys** — number of stock codes found in both MR and CTR
- **Only in MR** — number of stock codes found in MR but not in CTR
- **Only in CTR** — number of stock codes found in CTR but not in MR

### Result tabs

**Matched tab**
Shows every item found in both documents. Columns are arranged in comparison pairs so you can read across one row:

| Stock Code | Description (MR) | Description (CTR) | Qty (MR) | Qty (CTR) | Unit (MR) | Unit (CTR) | Rechargeable (MR) | Allocation | Rate (CTR) | MR Document | CTR Document |

MR columns have a light blue tint. CTR columns have a light teal tint. Neutral columns (Stock Code) have no tint. A **missing value** in an MR or CTR column is **grey**; a column the files do not have at all (for example no Unit or Rate column) is still shown, empty and grey, and is left out of Compare Values. Red and orange highlights are drawn over the grey.

**Only in MR tab**
Shows items present in MR but absent from CTR. The same column layout is used; CTR columns are empty (shown as blank teal cells).

**Only in CTR tab**
Shows items present in CTR but absent from MR. MR columns are empty (shown as blank blue cells).

All tables are sortable — click any column header to sort. **Each header click cycles through three states: ascending, descending, and back to the original row order** (the arrow on the header disappears in the third state).

**Days and Local cost.** The last columns of **Matched**, **Only in MR** and **Only in CTR** are **Days (MR)**, **Days (CTR)** and **Local cost**. *Days* are the days of that side's line, for **equipment** only (a consumable shows none): a CTR line's own Days, an MR line's days taken from the matching CTR, or what you typed or picked in the Statistics tab. *Local cost* is SAGE's expected unit cost (`local_expect_cost`, the same figure as *Unit cost* in the Statistics tab) for the row's Stock Code; it is blank until the statistics have been calculated, and for a Stock Code that is not in the SAGE Export. Tick **Local cost total** (toolbar above the tabs; it only appears on these three tabs) to show the **total** instead, by the statistics' formula: **equipment = days × cost × quantity, consumables = cost × quantity**. **Matched** then shows **Local cost total (MR)** (with the MR quantity) and **Local cost total (CTR)** (with the CTR quantity); the Only tabs fill the column of their own side. A total that cannot be worked out stays blank, and hovering the cell says why (not in SAGE, no quantity, **needs the Days**, type unknown or undecided). Typing or picking days in the Statistics tab updates these columns at once. All of it is part of the Excel report's *Matched*, *Only in MR* and *Only in CTR* sheets. **Combined View** gets the same columns at its end (after *Flag*): one row there is a Stock Code built from several lines, so *Days* shows one number when the lines agree and **"7 / 182"** when they differ (hover for which document says what), and the **total is summed line by line** — each line's quantity × its own days × cost. They are in the *Combined* sheet of the Excel report too.

**Selecting rows.** Selecting a row turns it blue, but a **red or orange cell keeps its colour** (with a thin blue frame around it), so a mismatch or a missing Days cell never disappears under the selection. The same is true in the Statistics list for red "not counted" rows and orange cells.

**Hiding columns.** Right-click a column header and choose **Hide column** to hide it from view (any result table). This is visual only — the downloaded Excel report always contains every column, and hidden columns reset when the table is reloaded (for example on a new Compare). To bring columns back, click the **Columns (n)** button in the toolbar above the tabs, or right-click a header and choose **Unhide columns…**, then tick the ones to show. The last visible column can't be hidden.

---

## Compare Values feature

In the top-right corner of the result tabs there is a **Compare Values** button.

Click it while the **Matched** tab is open to highlight every row where:
- **Qty (MR)** and **Qty (CTR)** are different, or
- **Unit (MR)** and **Unit (CTR)** are different, or
- MR's **Rechargeable (MR)** flag and CTR's **Rate** disagree about whether the item is billable (a number in Rate means rechargeable; `NONRECHARG` means not)

This Rate/Rechargeable check is only highlighted while Compare Values is on.

The drop-down next to the button chooses which **Qty** differences count: **Qty: all differences** (default) or **Qty: CTR < MR only** (CTR − MR below 0, i.e. CTR has fewer than MR; a row with a quantity on one side only is skipped). Unit differences are always marked. The same choice applies to the Combined View's Compare Values (Qty (MR) Total, Qty (CTR) Total and Diff in red, and the ↑/↓ rows) and is remembered between runs.

Mismatched cells are highlighted in **red** with dark red text. The mismatch highlight stays visible even when the row is selected (blue selection bar).

The **Matched keys** box shows a summary below the count:
- ⚠ N value mismatches — shown in red when mismatches exist
- ✓ All values match — shown in green when all values are identical

**Navigation arrows** (↑ ↓) appear to the left of the Compare Values button. Use them to jump to the previous or next mismatched row. They follow the **order you see on screen**: after you sort a column, ↓ goes to the next highlighted row below the one selected, and the arrows wrap around at the ends. The status bar at the bottom of the window shows which mismatch you are on and the stock code of that row.

Click **Compare Values** again to clear all highlights.

In **Combined View** a second, separate **Compare Values** button appears (the original one becomes **Show Combined**, which marks Stock Codes built from several documents in orange). It highlights in red every Stock Code whose **Qty (MR) Total** and **Qty (CTR) Total** differ (including the Diff column), or whose MR and CTR units differ (shown in the **Unit** column as both units). The ↑ ↓ arrows step through the highlighted rows; with both buttons on, red wins on any shared cell. When both colours are present, a small selector next to the arrows (**All / Red / Orange**) lets the arrows step through **only the red rows** (Qty or Unit differs) or **only the orange rows** (built from several documents); choosing a colour jumps to the first row of that colour.

---

## Filter documents

Above the result tabs, the **Filter documents** box limits what you see to rows that came from the MR/CTR files (and sheets) you choose. It only changes the view — the Excel download and Save Comparison still contain the full comparison.

Write each name as `MR:<document>` or `CTR:<document>`, optionally followed by `>` and a sheet name:

| You type | Shows rows where… |
|---|---|
| `MR:Jan` | the MR side came from a file whose name contains "Jan" |
| `MR:Jan>CH-01` | … and from the sheet whose name contains "CH-01" |
| `CTR:sage` | the CTR side came from a file containing "sage" |

Part of a name is enough and capitals don't matter. As you type, a list of matching documents and sheets from your uploaded files appears (up to 200 entries; scroll for more) — pick one to complete the name: click it, or use ↑ ↓ and **Enter** / **Tab** (**Esc** closes the list, ↓ opens it again). After you choose a document, the list immediately offers that document's sheets (or type `>` yourself); press **Esc** to keep just the document. The list also appears after `(`, `and`, `or` and `not`.

Combine names with **and**, **or**, **not**, and use **( )** to group, like a search tool:

`(MR:Jan>CH-01 or MR:Feb) and not CTR:draft`

`not` is applied first, then `and`, then `or`. If a name contains brackets, `>` or the words and/or/not, put it in quotes: `MR:"Rock and Roll (1).xlsx"`. The sheet always follows the file with `>` and no spaces around it: `MR:Jan_MR.xlsx>CH-1` — writing `MR:Jan_MR.xlsx CH-1` looks for a file literally named that. When a name matches nothing, an orange note appears beside the box and the status bar explains (and points out a missing `>`). If the expression isn't valid yet (for example an open bracket), the reason is shown in red and the previous filter stays on. Clear the box to show everything. The filter resets whenever you run a new Compare or load a saved comparison.

It applies to **Matched**, **Only in MR** and **Only in CTR**, and a count ("Showing 12 of 40 matched …") sits beside the box. The ↑ ↓ arrows only visit rows you can see. **Show Document Names** now also shows each row's MR/CTR sheet.

In **Combined View** the Stock Codes that don't involve the chosen documents are hidden, but the totals shown are still the full totals. Hover a **Qty (MR) Total**, **Qty (CTR) Total** or **Diff** cell to see how much of it comes from the chosen documents, for example "MR from selected documents: 10 of 40 (25%)". Comparisons saved before version 1.0.19 can still be filtered by document, but they hold no sheet names or quantity breakdown: `>sheet` can't match and no sheets are suggested, and an orange note says so. Click **Compare** again (or upload the files and Compare) to get sheet filtering.

---

## Combined View, Needs Review and Error Data

After a Compare, the **Combined View** button (next to Compare Values) switches the Matched tab to one row per Stock Code. MR and CTR quantities are summed across every matched row, and a **Diff (CTR − MR)** column shows the difference.

Quantities can only be summed safely if the rows use the same unit. If the MR and CTR rows for a Stock Code use different units (for example `EA` in MR and `BOX` in CTR), that code is held out of the Combined table and listed in the **Needs Review** tab. For each one you choose:

- **Approve** — sum the quantities anyway. The code moves to the Combined table and is marked in the **Flag** column.
- **Reject** — leave the code out of the totals. It moves to the **Error Data** tab with the reason "Unit conflict … rejected, excluded from Combined totals".

### Flag column

The **Flag** column appears in the Combined view and in the Excel report's Combined sheet. It has two possible values:

| Flag | Meaning |
|---|---|
| *(blank)* | MR and CTR use the same unit; the totals are safe to compare. |
| ⚠ Unit conflict — approved | The units disagreed and you approved summing them in Needs Review. The Unit column shows both units (for example `BOX / EA`). Check the totals by hand before relying on them. |

Approve/Reject decisions are cleared when you run a new Compare.

**No quantity.** Rows whose quantity is blank or not a number are also listed in **Needs Review**, under a red "No quantity" heading (the tab badge counts them). There is nothing to approve: they cannot be costed, so they are left out of the cost statistics until the quantity is filled in in the source file and you Compare again.

---

## Statistics tab (cost of the MR and CTR)

The **Statistics** tab shows how much of the **SAGE expected cost** of your MR and CTR documents is rechargeable and how much is not. It is SAGE's expected cost (`local_expect_cost`), **not what the client is billed**, and it is calculated for every row of the compared files, matched or not.

**Before you start.** Choose the **SAGE Export** file in the field under the **Compare** and **Load Comparison…** buttons. It is the same field as in the CTR Generator tab — setting it in one sets it in the other. Without it nothing can be costed: a yellow banner in the tab says so and cannot be closed. Statistics are calculated in the background after Compare (the banner says they will appear shortly; you can keep working) and the banner disappears when they are ready. Changing the SAGE file after a Compare recalculates them automatically; **Reload statistics** reads the file again after you have edited it. The statistics also notice an edited file on their own: if the SAGE Export, USD Pricebook or Combined DB changed on disk since it was loaded, it is read again, and pressing **Load Files** in the CTR Generator recalculates the current statistics. When you press **Compare**, a warning names any MR / CTR file that was edited after you added it (choose *Reload them and compare*, *Compare anyway* with the old version, or cancel).

**Reading it.** The first rows are **MR — all documents shown** and **CTR — all documents shown**. Each expands to one row per document, and each document expands to its Stock Codes. Every row shows **Rechargeable**, **Non-Rechargeable** and **Unknown** cost, with a percentage beside each (the share of that group's costed total), plus **Total cost** and **Non ÷ Rech** — the Non-Rechargeable cost divided by the Rechargeable cost, in money (for example `1.34` means 1.34 of non-rechargeable cost for every 1.00 of rechargeable). It follows **Multiply cost by quantity**, which is on by default, so out of the box it compares quantity-weighted cost; with the switch off it compares unit costs. It shows **n/a** when there is non-rechargeable cost but no rechargeable cost to divide by, and is left blank on individual Stock Code lines. *Unknown* means the document does not say whether the item is rechargeable. When there is an Unknown amount, Rechargeable % + Non-Rechargeable % is less than 100 — that is intended.

**Where rechargeability comes from.** From the documents themselves: MR's *Rechargeable* column (`RECHARGE` / `NONRECHARG`) and, for the CTR, the *Rate* column (a number means rechargeable, `NONRECHARG` means not). This is the working default and is open for discussion with the department; SAGE is used only for the cost.

**Controls above the table**
- **Multiply cost by quantity** (on by default): cost = SAGE unit cost × quantity, and **× days for equipment** (the same formula as Document price; consumables are cost × quantity). Off shows the unit cost alone for each row (no quantity, no days).
- **All types / Equipment / Consumable / Uncategorised**, **All items / Rechargeable / Non-Rechargeable / Unknown / Not counted**, and a sort order for the Stock Codes inside each document (highest or lowest cost, highest or lowest unit cost, Stock Code). The totals follow these filters.
- The **Filter documents** box above the tabs also applies: only the chosen documents are listed and totalled. A CTR row stays when the MR document you chose contains the same Stock Code, as in the other tabs.

**Items that cannot be costed** are shown in red and are **not counted**: Stock Codes that are not in the SAGE Export, and rows with no quantity (while *Multiply cost by quantity* is on). For a code that is not in SAGE, double-click its **Unit cost** cell and type the cost — it is then used for every row with that Stock Code (SAGE wins if it later contains the code); clear the cell to remove it. Typed costs are kept when you save the comparison. Alternatively, update the SAGE file and press **Reload statistics**.

**Type (Equipment / Consumable).** The type of a Stock Code is the CTR section it is listed under (*Plant & Equipment* or *Consumables & Materials*). A code that is in no CTR — which includes everything in **Only in MR** — or that appears in both sections, is **Uncategorised**. The **Type** box next to *Filter documents* filters Matched, Only in MR, Only in CTR and the Combined View the same way (view only), and hovering a Stock Code shows its type. Comparisons saved before this version have no sections stored, so the Type box is disabled for them until you Compare again.

**Saving and the report.** Save Comparison stores the statistics with the comparison, so reopening it shows them straight away without SAGE (Reload statistics needs the original files). The Excel report gains the sheets **Statistics**, **Statistics Items**, **Price Statistics**, **Price Items** and **No Quantity**; they always contain everything, whatever the filters show.

### Document costs and Document price

Two buttons at the left of the toolbar choose what the figures mean:

- **Document costs** — SAGE's expected unit cost × quantity, **× days for equipment** (what the items cost us). Since version 1.0.21 equipment needs its days here too, exactly as in Document price: a line whose days are unknown, or whose type is undecided, is not counted until you supply them.
- **Document price** — what the documents **bill**: **quantity × rate**, and **× days** for equipment. A **Non-Rechargeable** item is billed at **0**, whatever its quantity and rate. The rate is looked up like the CTR Generator does it, with no fallback between the two: **equipment** from the **USD Pricebook** (the Combined DB's equipment-names sheet turns a stock code into the pricebook description; the normal `-NOR` rate is preferred), **consumables** from **SAGE**. Whether a Stock Code is equipment or a consumable comes from the **Stock Code types list** (see below).

Example: a rechargeable pump, quantity 2, rate 100, 5 days = 2 × 100 × 5 = **1,000**; the same pump non-rechargeable = **0**. A rechargeable roll of sheeting, quantity 10, rate 34 = **340**.

**Before you use Document price.** Set the **USD Pricebook** (and, if you use it, the **Combined DB**) in the line under the SAGE Export field; they are shared with the CTR Generator tab like the SAGE Export. A yellow note in the tab says when the USD Pricebook is missing, and equipment then has no rate.

**Days.** A **CTR line carries its own Days**. An **MR line takes the days of the matching CTR line** (same Stock Code) when the CTR lines agree; its Note says *days: from the matching CTR row*. When **two or more CTRs give different days** for a code (for example 7 in one CTR and 182 in another), the line is **not priced yet**: its Days cell shows *choose…* — **double-click it and pick** one of the values (each is shown with the CTR it comes from) **or type your own number**. When there is **no matching CTR line, or that CTR line has no days**, the Days cell is highlighted in **orange** (*type days*) and the line waits: double-click it and type the days. What you type or pick is used for every row with that Stock Code, overrides days taken from a CTR, and is saved with the comparison; clear the cell to remove it. **You can also edit the days directly in the results tables:** double-click a **Days (MR)** or **Days (CTR)** cell of an equipment line (Matched, Only in MR, Only in CTR, Combined View), type the days and press Enter (an empty cell clears them). If the other side has a line of the same Stock Code, a pop-up asks whether to **sync** it (*Sync with CTR/MR*), change **only this side**, or **Cancel**. Days typed for one side win over that line's own days, and are saved with the comparison. **Days affect costs as well as prices** (equipment = days × cost × quantity), so the **Days** column is shown in both views. An **orange** Days cell means the days are missing; an empty or dash cell always says why when you hover it (*a consumable is not billed per day*, *the type is not decided yet*, *no CTR line*). The same days and the same orange highlight appear in the **Days (MR) / Days (CTR)** columns of Matched, Only in MR and Only in CTR, where a total that is blank because the days are missing says so too.

**Nothing is assumed.** A row with no quantity, no rate or (equipment) no days is **not counted**; it is shown in red and the banner counts the Stock Codes. Disparities are still left out until you choose a source (in the Disparities window, or in *Settings → Rechargeability choices*).

**Equipment or Consumable.** Document price needs to know which a Stock Code is, because the rate source and the days differ. The answer comes from the **Stock Code types list** that ships with the app (Settings → *Stock Code types*, editable). The order is: **a type you confirmed**, then **the list** (a code that is in both of its lists counts as Equipment), then **the CTR section** the code is listed under. The Type column, the Type filter and the Stock Code tooltips use the same answer.

When the sources **disagree** — the list says one thing and the CTR section another, or a code is in both lists and nothing backs Equipment up — the code is **not priced** until you decide. A **Stock Code types (n)** button appears in the toolbar; it opens a window listing each such code **with its description**, what the list says, what the CTR section says and the proposal. Press **Decide…** to *accept the proposal* or choose *Equipment* / *Consumable* yourself, or **Accept all proposals**. Your decision is saved into the list (marked as confirmed) and you are not asked again. A code that **no source knows** is also not priced ("Type unknown"): choose it in the same window, or add it in Settings.

Every line that cannot be priced says **why and how to fix it** — in its Note (hover for the full text), in the yellow banner, and in a **How to fix** column of the Excel *Price Items* sheet. For example: *no rate* for equipment → add the item to the USD Pricebook (or its code to the Combined DB equipment-names sheet) and Reload statistics; *no rate* for a consumable → add the code with a cost to the SAGE Export; *no days* → type the days; *type unknown* → add it in Settings → Stock Code types.

**Include scaffold.** A tick box, **off by default** (the default can be changed in Settings). Scaffold is rechargeable equipment, so the box exists only in the CTR Generator, where the scaffold line exists; the MR vs CTR Statistics tab shows "Scaffold: not included here" in its place. It has no SAGE cost, so it never shows in Document costs.

There is **no markup option in this tab**: prices are without markup. (The CTR Generator's statistics have **With markup**, see *4c*.)

---

**Disparities.** A **Disparities** button (red exclamation mark, with the number of Stock Codes) appears in the toolbar when a Stock Code's rechargeability in the MR/CTR file contradicts SAGE's own tag. It opens a list; those lines are not counted in the totals and show in red. See the CTR Generator's *Cost statistics* for the same button.

## Downloading the report

Click **Download Excel Report…** at the bottom of the results panel. Choose a save location and file name. The downloaded file contains three sheets:

- **Matched** — all matched items with all comparison columns
- **Only in MR** — items found only in MR
- **Only in CTR** — items found only in CTR

It also contains **Combined** and **Error Data** when the Combined View has been used, and — when the cost statistics have been calculated — **Statistics**, **Statistics Items**, **Price Statistics**, **Price Items** and **No Quantity** (see *Statistics tab* above). The document and type filters never shorten the report.

---

## How to prepare your Excel file

The app reads Excel files (.xlsx, .xls, .xlsm). It finds tables automatically using **named ranges**. You do not need to select rows manually.

### Named ranges (recommended)

Define the following named ranges in your Excel workbook using the Name Manager (Formulas tab → Name Manager):

| Named range  | Points to                        | Used for                  |
|--------------|----------------------------------|---------------------------|
| `equip_start`| Top-left cell of the table       | Plant & Equipment (CTR)   |
| `equip_end`  | Bottom-right cell of the table   | Plant & Equipment (CTR)   |
| `cons_start` | Top-left cell of the table       | Consumables / MR table    |
| `cons_end`   | Bottom-right cell of the table   | Consumables / MR table    |

Each `_start` named range should point to the **header row, first column** of the table.
Each `_end` named range should point to the **last data row, last column** of the table.

The rectangle between `_start` and `_end` is read as the full table, including the header row.

> If named ranges are not present, the app falls back to searching for sheets whose names contain keywords such as "consumable", "material", "equipment", or "MR". The first detected header row is used automatically.

---

### Required columns for MR files

The app looks for the following columns in MR tables (column names are matched case-insensitively and with spaces/underscores ignored):

| Column name     | Required | Notes                               |
|-----------------|----------|-------------------------------------|
| Stock Code      | Yes      | Used as the join key                |
| Description     | Yes      | Item description                    |
| Qty             | Yes      | Quantity requested                  |
| Unit            | Yes      | Unit of measure (e.g. EA, M, L)     |
| Rechargeable    | No       | Whether the item is rechargeable    |
| Allocation      | No       | Cost allocation code                |
| Delivery Date   | No       | Expected delivery date              |
| Return Date     | No       | Expected return date                |

---

### Required columns for CTR files

| Column name  | Required | Notes                               |
|--------------|----------|-------------------------------------|
| Stock Code   | Yes      | Used as the join key                |
| Description  | Yes      | Item description                    |
| Quantity     | Yes      | Quantity in the CTR                 |
| Unit         | Yes      | Unit of measure                     |
| Rate         | No       | Unit rate / price                   |
| Days         | No       | Number of days                      |
| Total        | No       | Total cost                          |

---

### Tips for clean matching

- **Stock codes must be consistent.** The app matches rows by stock code. If the MR uses `HT7100021000` and the CTR uses `HT-7100021000`, they will not match. Ensure both files use the same format.
- **Avoid merged cells** in the table area — merged cells can confuse the column detection.
- **One header row only.** The app treats the first row of the named range rectangle as the column header row.
- **No blank rows** inside the data area. Blank rows end the table read.
- **Numeric quantities** should be stored as numbers, not text, to avoid false mismatch warnings (e.g., `1` stored as text vs `1.0` stored as a number). The app attempts to handle this automatically by converting to float before comparing, but clean data produces cleaner results.

---

## Typical workflow summary

```
1. Open the app
2. Browse → select MR Excel file(s)          [left column]
3. Browse → select CTR Excel file(s)         [right column]
4. Review detected tables, uncheck any to exclude
5. Confirm the join key is "Stock Code"
6. (Optional) enter stock code filter
7. Click Compare
8. Review Matched / Only in MR / Only in CTR tabs
9. Click Compare Values to highlight quantity/unit differences
10. Use ↑ ↓ to step through each mismatch
11. Click Download Excel Report to save results
```

---

---

# Part 2 — CTR Generator

---

## What the CTR Generator does

The **CTR Generator** tab produces the two standard CTR spreadsheets (AZN and USD) plus their PDF equivalents from a single CTR Request form. It:

1. Reads the requested manpower, equipment, and consumables from the **Combined DB** file's CTR Request sheet.
2. Looks up each requested item to find the correct rate: manpower in the **AZN Pricebook**, equipment in the **USD Pricebook** (the Combined DB's equipment-names sheet translates a request stock code into the pricebook description), and consumables in the **SAGE Export**.
3. Lets you review, correct, and approve every match on screen before writing any output.
4. Writes filled copies of the **AZN Template** and **USD Template** with all rows, totals, and header fields populated — and exports each to PDF via LibreOffice. Or, with **Word proposal** ticked (see Generate), a short or long Word proposal in Word instead (its PDF is made by Word itself when Word is installed).

---

## Required files

| File | Purpose | Format | Needed for |
|---|---|---|---|
| **AZN Template** | Blank CTR template for AZN currency | `.xlsx` | Generate |
| **USD Template** | Blank CTR template for USD currency | `.xlsx` | Generate |
| **Word Proposal folder** | The folder with the tagged Word proposal templates (`Word_Proposal_Template_<short\|long>[_<Task type>].docx`, for example `Word_Proposal_Template_long_Insulation.docx`); **Templates…** maps other files | folder | Generate, with **Word proposal** ticked (instead of the two above) |
| **AZN Pricebook** | Rates for manpower (labor) items | `.xlsx` | Load Files |
| **SAGE Export** | Reference catalog and rates for consumables (and their rechargeable flag) | `.xlsx` / `.xlsm` | Load Files |
| **USD Pricebook** | Rental rates for equipment | `.xlsx` | Load Files |
| **Combined DB** | The CTR Request sheet and the equipment-names bridge sheet, in one workbook | `.xlsx` | Load CTR Request (the names sheet is optional for Load Files) |

The **AZN and USD templates are maintained by the whole Commercial department** — there is no single owner. The app writes into fixed cell positions (`ctr_tools/template_config.json`) and refuses a template whose layout differs, so any change to a template's layout has to be agreed within the department and carried into `template_config.json` at the same time.

Load Files refuses to start until the AZN Pricebook, SAGE Export and USD Pricebook are all selected. The Combined DB is optional there: without it, equipment is matched by its "Match By" description directly against the USD Pricebook, with no stock-code bridge. It is required to load a CTR Request. It must contain these sheets:

| Sheet | Purpose |
|---|---|
| `CTR_NAMES_DB_USD` | Bridges a CTR Request equipment stock code to the description used to look the item up in the USD Pricebook |
| `CTR_REQUEST` | The customer's request form |

The templates are not installed with the app. Each user keeps their own copies and must replace them when the app's layout changes (see the template check under Generate).

---

## Input file formats

### AZN Pricebook and USD Pricebook
Both files share one layout. Each must contain a sheet named **"Item Details and Rates"**. The app reads from row 8 onwards and expects these columns:

| Column | Content |
|---|---|
| E | Stock Code |
| F | Product Type |
| G | Unit of Measure |
| J | Supplier Description |
| O | Unit Price (AZN or USD) |

On the **USD Pricebook** the stock code is not unique per item: each equipment line carries one of two generic rate codes, ending `-NOR` (normal) or `-STBY` (standby). The app matches equipment by Supplier Description and prefers the `-NOR` rate when both exist.

### SAGE Export
Sheet named **"FROM SAGE"** (in a dedicated file, usually `.xlsm`) with these columns (exact header names):

| Header | Content |
|---|---|
| `product` | Stock code / product code |
| `long_description` | Item description |
| `unit_code` | Unit of measure |
| `local_expect_cost` | Unit cost |
| `analysis_b` | Rechargeability tag. `NONRECHARG` (or `NONRECHAR`) marks a non-rechargeable consumable: it is shown as "NONRECHARG" instead of a rate |

The placeholder code `S0000000000` is ignored.

### Combined DB — CTR_NAMES_DB_USD sheet
Read by column position (A, B, C) — header text doesn't matter:

| Column | Content |
|---|---|
| A | Stock code (as written in the CTR Request) |
| B | Legacy name (fallback display name) |
| C | Canonical pricebook name used to search the USD Pricebook by description, or the literal text `NON-RECHARGEABLE` |

Equipment matching tries, in order: (1) if the stock code is tagged `NON-RECHARGEABLE` in column C, the row is auto-matched using the column B name at a rate of **0** — these items are never billed to the client, even if SAGE happens to show a rate for that code; (2) otherwise, if column C has a canonical name, the USD Pricebook is searched by that description; (3) if neither applies, the description is looked up directly in the USD Pricebook.

### Combined DB — CTR_REQUEST sheet
Must be named **"CTR_REQUEST"**. The standard SOCAR Cape CTR Request form already has the correct layout. Header fields (requester, client, date, etc.) are in rows 5–9. Line items start at row 13:

| Columns A–G | Manpower items |
|---|---|
| Columns H–L | Plant & Equipment items |
| Columns M–P | Consumables |

Beside the line-item table the form also carries an extras block — **Additional Information** (Floatel, Flight tickets, Accommodation, Per Diem, Meal, Training, each *Required* or *Not Required*), **Type of Scaffold System** (a scaffold system and its tonnage) and **TRANSPORT** (type / quantity / duration per vehicle). The app finds this block by its own heading text, so it works whether the block sits to the right of the table (current form) or below it (older forms), and a request form without the block loads exactly as before. See "Additional Info & Transport" below.

---

## Step-by-step usage

### 1. Select templates and Combined DB

In the **Source Files** group at the top, use the **Browse…** buttons next to **AZN Template**, **USD Template**, and **Combined DB (Names + Request)** to select your files; for a Word proposal choose the **Word Proposal folder** (one folder with all the templates, see *Choosing the template* below). **Templates…** next to it opens the mapping window. All are shared by both sub-tabs below.

---

### 2. Load pricebook / SAGE reference data

Click the **Pricebook-Based** sub-tab. Select the **AZN Pricebook**, **SAGE Export** and **USD Pricebook** files, then click **Load Files**. This loads those three files, plus the equipment-names sheet from the Combined DB file selected above if there is one. The button is greyed out while loading (files are parsed in parallel in the background — you can continue working). A status line shows how many rows were loaded from each source.

---

### 3. Load a CTR Request

Click the **CTR Request-Based** sub-tab and click **Load CTR Request**. This reads the CTR_REQUEST sheet from the Combined DB file selected above.

The app fills in the **CTR Header Info** fields below (Client, Location, Scope, Date, Comments) and populates three tables:

- **Manpower — AZN**: each requested labor row
- **Plant & Equipment — USD**: each requested equipment row
- **Consumables — USD**: each requested consumable row
- **Additional Info & Transport — AZN**: the request's extras block (see below)

Every row immediately shows its match status:
- **✓ Matched** — an exact match was found in the pricebook/SAGE; rate is pre-filled
- **✗ No match** — highlighted in red; the row needs attention before generating

**Nothing is assumed.** If the request does not give a value a CTR line needs, that cell stays **empty and turns red** — it is never replaced by 1, 0 or 30. The values checked are: *Manpower* — Num Employees, Qty (hours), Rate, Shift, Shift Type, Nationality; *Equipment* — Qty, Unit, Rate, Days; *Consumables* — Qty, Unit, Price; *Transport* — Qty, Duration, Unit, Rate. A rate or price may be a number **or `NONRECHARG`** (a non-rechargeable line needs no rate; a rechargeable one does); a 0 you type counts as filled in. A yellow warning above the *Cost statistics* box counts the missing values. Next to it the **Go to value** button helps you find them: *click* it to go to the next one (a missing required value first, then a Stock Code that is not in SAGE) and click again for the one after; use its **▾ arrow** to open a **list** and choose which one. A missing value is shown by selecting its whole row (blue) and painting the cell itself **orange** with a border; a Stock Code not in SAGE is opened in the *Cost statistics* list with its *Unit cost* ready for typing. A row added with **+ Add Row** starts empty for the same reason. This includes **Shift** and **Shift Type**: when the request does not state them the cells stay empty, the row stays unmatched, and you choose them from the **drop-down** in each cell (Day/Night, Normal/Overtime/Standby) — they are never assumed to be Day/Normal.

If you press **Generate** with missing values, a **red list** shows each affected row and what it lacks. **Generate without them** creates the CTRs *without those rows* (they are named in the log and the final message says how many were left out); **Cancel** takes you to the first empty cell. Enter the values to include them.

---

### 3b. Manpower: the Encoding

The **Encoding** column (e.g. `NS-NAT-OFF-12`) decides a manpower row's Type (Onshore/Offshore), Shift, Shift Type and shift length, and with them the pricebook rate. It is filled from the request. **If the request gives none, no rate is written**: the row shows *“the request gives no Encoding”* and stays red until you pick one from the cell's drop-down (click anywhere on it), which lists only the encodings valid for that role; typing letters jumps to the matching entry and Enter confirms. The Type, Shift and Shift Type are then filled in for you. Changing or clearing the Encoding clears the old rate, so a rate never stays from an earlier answer.

**Onshore and Offshore are never mixed.** An Offshore row only accepts `-OFF-` encodings and an Onshore row only `-ON-` ones; an encoding that disagrees with the request's Project Type is refused with an explanation. The exception is the roles listed as *always Onshore* in the Combined DB (sheet `ENC_LIST`, column H — in the test file Project Engineer, Senior Project Engineer, TAR Coordinator and Planner): they use Onshore encodings even in an Offshore request. The valid encodings per role come from the Combined DB's *Possible Variants* sheet and are read when you press **Load Files**. Allowance codes (floatel, hot-bed, per-diem) are not handled yet.

**Before Load Files** the rows are shown neutral with *“⏳ Waiting for Load Files”* instead of red; they are matched, and coloured if they really do not match, once the files are loaded. **Generate** will not run while rows are still waiting.

---

### 4. Fix unmatched rows

Red rows could not be matched automatically. For each:

1. Look at the **Match By** column — this is the search key used for lookup.
2. Edit **Match By** to the correct pricebook description or stock code; the app re-runs the lookup instantly.
3. Alternatively, type the rate (or, for a consumable, the unit price) yourself: the row becomes **✓ Manual** and goes into the generated documents. A quantity or Days alone do not do this.

Use the **◀ Prev Unmatched** and **Next Unmatched ▶** buttons to jump between red rows without scrolling.

Once you fix a mismatch, the correction is saved automatically. The next time the same CTR Request description appears, the app applies the saved rename without you having to fix it again.

---

### 4b. Additional Info & Transport

The **Additional Info & Transport** group shows what the request's extras block asked for.

**Additional Information.** Items marked *Required* are listed at the top of the group and appended to the AZN CTR's activities section header, e.g. `Offshore Activities : Accomadion, Per Diem required`. Nothing marked *Required* leaves the header as the plain `Onshore Activities` / `Offshore Activities` label.

**Transport.** Each requested vehicle becomes one or more lines of a CTR's **Third Party Activities** section. Which CTR depends on the line's currency: **AZN** lines (the default) go to the AZN CTR. An AZN template that has its own *Third Party Activities* section (and a *Total Other Activities* line in its Summary) is filled: one blank line and a total of 0 when there is no AZN transport, rows added when there are more lines than it holds. With an older template without the section, it is added only when there are such lines, together with its Summary item; lines in **USD or any other currency** go to the USD CTR's own Third Party Activities section, converted to USD if needed, and their total is the USD Summary's *Total Other Activities* (the *Transportation and Customs Clearance* line of Materials/Consumables is left alone). The request form only says which vehicle, how many, and for how long, so the **Description**, **Rate** (in AZN), **Mark Up %** and **Duration UOM** come from the transport rate table in `ctr_tools/template_config.json` and are editable in the table before generating:

**Quantities of 0 or less.** Generate warns about any quantity that is 0 or negative (it goes into the CTR as entered, so check it). A *transport* line with a quantity of 0 or less is **hidden** in its CTR (the row is written but hidden, so it does not print and counts as 0); if every transport line is like that, the Third Party Activities section is left out.

- one requested vehicle can bill as several lines — a minibus charges vehicle+driver and its fuel separately, and only the former carries mark-up;
- a vehicle that isn't in the rate table still gets a line, with the **Rate left empty** (red), so it's there to price by hand — generating leaves out any transport line whose Qty, Duration, Unit or Rate is still empty (after you confirm; see *Nothing is assumed* above). A quantity or duration the request does not state is left empty too, never assumed to be 1.

Each row's total is `Quantity × Rate × Duration × (1 + Mark Up)`. Each line's Total shows the sign of the currency it ends up in (₼ or $). The **Total** line under the table gives the AZN CTR's and the USD CTR's transport separately. **Duration** is read from the number at the start of the *Duration & UOM* cell (`6 Days`, `2 Trips`, `1.5 Hours`, or just `4`), so you can edit that cell in the finished CTR and the total follows; keep the number first and a space before the unit.

**One mark-up for the transport lines.** The lines share one mark-up. When you change a line's **Mark Up %**, the app asks **All lines** (every other line that shares it gets the same figure) or **Only this line** (it becomes an **exception**: its mark-up shows in *italics*, later changes leave it alone, and editing it asks nothing; type it back to the shared figure and it shares again). A line from the request starts as an exception when its mark-up differs from the usual one — for example the *Fuel for minibus* line at 0 %. A line you add by hand shares. To change a line's status **without typing a figure**, right-click it (select several lines first if you like): *Make an exception — keep its mark-up* leaves the figure as it is, and *Share the mark-up* gives the line the shared figure. The exceptions are not quoted in the Word proposal's notes.

**Scaffold.** Scaffold is equipment, so a requested scaffold tonnage is added to the **Plant & Equipment** table instead of appearing here — as an ordinary equipment line carrying the three things the request states: the system's name, the tonnage as **Quantity**, and **TON** as the unit. It reaches the USD CTR's Pricing sheet exactly like every other equipment line:

`1 | Conventional Scaffold | 66.96 | TON | rate/day | days | total`

The request gives no rate and no duration for scaffold, so **Rate/Day and Days both arrive blank** — they're yours to fill in. The row is marked **✓ Manual** rather than red: it can't match the pricebook, but the request did ask for scaffold, so the line is written to the CTR either way with its name, tonnage and unit, totalling 0.00 until you price it. If you set **Match By** to the pricebook description instead of typing a rate, that correction is remembered and the next request naming the same scaffold system matches on its own.

---

### 4c. Cost statistics

The **Cost statistics** box (after Additional Info & Transport) shows what the loaded CTR Request costs at **SAGE's expected unit cost** — not what the client is billed (use the **Document price** button for what the CTR bills, see below) — split into **Rechargeable**, **Non-Rechargeable** and **Unknown**, with a percentage beside each. Under **CTR Request** it lists **Equipment** and **Consumables**; expand either to see its lines, sort them by cost or unit cost, or filter them. It uses the same panel as the Comparator's *Statistics tab* (see that section for the controls, including *Multiply cost by quantity*, which is on by default).

- Only **✓ matched** lines are counted — the ones that go into the CTR. A grey note says how many unmatched lines are left out. Scaffold has no SAGE cost, so it is not in **Document costs**.
- **Document costs / Document price.** The two buttons at the left of the toolbar (the same as in the MR vs CTR *Statistics* tab, see *Document costs and Document price* there). In **Document price** each line is priced **as its own table row carries it**: quantity × the row's *Rate/Day* or *Unit Price* cell (× the row's *Days* for equipment and scaffold); `NONRECHARG` = 0; a row with a missing quantity, rate or days is not counted (red). Two extra tick boxes appear: **Include scaffold** (off by default; scaffold = tonnage × rate/day × days) and **With markup (6.5%)** — adds the Markup Rate from the box above to **consumables only** (the percentage follows the Markup Rate field). Both defaults can be set in Settings.
- **Price totals** (under the list, always visible): the price of the request **per category** and **per currency** — **AZN:** Manpower, Transport (Third Party Activities) and the **AZN CTR total**; **USD:** Equipment, Consumables and the **USD CTR total**. AZN and USD are **never added together**. The figures are the tables' own *Total* cells (what a generated CTR carries). Transport lines at a quantity of 0 or less count as 0 (they are hidden in the CTR). A row that is missing a required value is left out, as Generate leaves it out, and the box says how many (*“n line(s) not priced”*). Scaffold is added to Equipment only when *Include scaffold* is ticked, and consumables carry the markup only when *With markup* is ticked — the box says which.
- Rechargeability follows how the CTR is generated: a line priced `NONRECHARG` is non-rechargeable, a priced line is rechargeable. This is the working default and is open for discussion with the department.
- It needs SAGE: until the files have been loaded with **Load Files** a yellow warning says so; the figures then appear by themselves and follow every edit you make to the tables.
- A line whose Match By is not in SAGE, or whose quantity is empty, is shown in red and not counted. For a code not in SAGE, double-click its *Unit cost* to type one in.
- **Stock Codes not in SAGE have no SAGE cost.** The box says so in a yellow banner and asks you to type the cost by hand (double-click the red row's *Unit cost*). That cost fills the CTR's internal *SC cost* cell on the Pricing sheet; with none typed in, the cell is left **empty** (never 0), and **Generate** warns you which lines are affected before it goes ahead.
- **Disparities.** When a Stock Code is Rechargeable in the document but Non-Rechargeable in SAGE (or the other way round), a **Disparities** button with a red exclamation mark appears in the toolbar of the list, with the number of Stock Codes. Click it for the list (each line shows the Stock Code and the item's name from SAGE) and press **Choose source…** on a line to say which source is right: **the document** or **SAGE**. To settle many at once, select several lines (**Ctrl** or **Shift** + click) and press **Choose for selected…**: one choice (**the document**, **SAGE** or *clear*) is given to every selected Stock Code. Until you choose, the line is not counted (it shows in red) and the **CTR Generator will not generate**. Choosing SAGE makes the line in the Equipment / Consumables table say what SAGE says (non-rechargeable → `NONRECHARG`; rechargeable → the rate/price cell is emptied and you enter one); choosing the document changes nothing. **The change is reversible:** if you clear your choice, or choose the document instead, the cell gets back the text it had before — unless you have edited that cell since (your own edit is never overwritten). Your choices are remembered per Stock Code, are the same in the MR vs CTR *Statistics* tab and in the Generator, and can be reset or restored in Settings. Only rechargeability is compared.
- **Double-click a row to find it.** Double-click a Stock Code in the list and the same line is selected and scrolled to in the Equipment or Consumables table above (a code on several rows selects them all); double-click a document row to bring that table into view (it still opens/closes as well). Double-clicking the *Unit cost* cell types a cost instead, as before; a single click does nothing, so the page never scrolls by accident.
- **Save statistics (Excel)…** (under the box) saves a workbook with *Statistics* (per side), *Statistics Items* (every line, its unit cost and why it was not counted), **Price Statistics** and **Price Items** (the same lines at their price, with Rate, Days and Description) *Manpower* (the matched manpower lines) and *Price Totals* (AZN manpower, transport, USD equipment and consumables with their totals) and *Info* (job, SAGE file, cost basis, price basis, lines not counted). A request with no equipment or consumables saves only Manpower, Price Totals and Info. A small window shows the folder remembered from last time: **Save here** uses it, **Change folder…** picks another one (the first time it opens the folder chooser straight away). The chosen folder is remembered and shown again before every save.


**Manpower** is listed under the statistics too (matched lines with their Quantity, Rate and Total AZN, and their sum). It has no SAGE cost, so it is not part of the rechargeable / non-rechargeable figures — it is shown for completeness. In Word proposal mode it shows days and a day rate.
---

### 4d. Formulas in number cells

Type `=` and an expression into any number cell or box and press Enter: **`=25/12`**, **`=(5+1.5)*2`**, **`=1,5*4`**. The cell shows the result; click it again and the formula is back for editing. A small **blue corner** marks a cell that holds a formula. Only numbers, `+ - * /` (also `× ÷ −`), brackets and a minus sign are understood. A wrong formula (`=2+`, `=1/0`, `=abc`) is refused with a red tooltip and the cell keeps its value.

It works in every number cell of the four tables (Num Employees, Quantity, Rate, Days, Duration, Mark Up %, Unit Price), in the **Hotbed** Rate and Days, the **CBAR rate** boxes, the **Markup Rate** box (a preset keeps its formula too) and the statistics list's **Unit cost** and **Days** cells. The cell itself keeps the number, so totals do not change. **In Excel the formula stays a formula:** a cell typed as `=25/12` is written to the generated AZN / USD CTR, the Word proposal overview sheet and the statistics workbook's *Price Items* sheet as that formula (a Quantity formula typed in days in Word proposal mode is written in hours for the CTRs), so the sheet shows how the number was made. Typing a plain number, or anything that rewrites the cell (a re-match, a reload), ends the formula.

**Hover** over a number to see what it means — for example *Quantity in hours = working days × hours per shift*, or for a Total how it is made (*Num Employees × Quantity × Rate*, converted with its CBAR rate in Word proposal mode) — together with the formula and its result.

---

### 4e. Word proposal mode: Manpower in days

With **Word proposal** ticked the Manpower table shows **Quantity (Days)**, **Rate/Day** and **Days** in the UOM cell, as the proposal does: the hours are divided by the shift length (the number at the end of the row's Encoding, e.g. `NS-NAT-OFF-12` = 12 h) and the hourly rate is multiplied by it, to 2 decimals (25 h at 12 h/shift shows 2.08 days; the exact figure is used in the maths). **The cells still hold hours and the hourly rate** — only the display changes, and unticking Word proposal brings the hours back. What you type in Word proposal mode is in days (or a day rate) and is stored as hours. A row with **no shift length** (no Encoding, or one without hours) stays in hours and shows a **red "!"** — hover it for the reason. When you generate the proposal, a warning lists such rows and says they will be **skipped** (*Generate without them?*); choose an Encoding for a row to include it. The AZN and USD CTRs do not need the shift length and still include the row.

---

### 4f. Reload

**Reload all Manpower / Equipment / Consumables / Transport** reads every row of that table again from the CTR Request file (as it is now — save your changes in the file first) and prices it again, exactly as the first load does. A question lists the consequences first: cells you typed over or gave a formula are **replaced** (it says how many), rows new in the file are added, rows no longer in the file stay as they are, and rows you added by hand are only priced again. The default answer is *No*.

**Reload only some cells.** Hold **Ctrl+Shift** and click cells: each gets a blue frame (click again to un-pick, **Escape** drops all picks; the row a plain click selected is let go of). When you let go of the keys a question asks whether to reload — **every cell in the picked rows and the picked columns**, for example picking *Quantity* in row 3 and *Encoding* in row 7 reloads rows 3 and 7 in both columns. All columns work: numbers, Encodings, Descriptions, Match By and the rest. Cells outside those rows and columns are not touched, even if a fresh row would be priced differently (pick the Rate column as well to reprice).

**Descriptions.** A reloaded Description is the file's own text, not a saved rename of it. If a saved Description rename exists for what you reload, a question offers to also **delete the rename** (*Yes*: the next load shows the file's text too), **keep it** (*No*: the next load renames it again) or **cancel** the reload. (These are the Description renames, not the Match By aliases.)

---

### 5. Review totals

Running totals are shown below each table:
- **AZN**: Project Support (onshore) + Total Offshore + Total Third Party Activities = AZN CTR Total
- **USD**: Equipment total + Consumables (with 6.5% markup) = USD CTR Total

Only **✓ Matched** and **✓ Manual** rows are included in totals and in the generated output. Red **✗ No match** rows are excluded and never written to the output file at a rate of zero.

**Values entered by hand** are listed before generating, in *Proceed with warnings?*: rows added with **+ Add Row**, red rows you priced yourself, and rates or prices you typed over a matched one. Each is given as document, section and line (the position within that section), for example `USD CTR, Equipment, line 27: row added by hand (description)`. The log keeps the same list without the description, and the *Generation complete* message says how many were used.

---

### 6. Fill in the Generate section

Scroll down to the **Generate** group:

| Field | Notes |
|---|---|
| **Client** | Written to cell B3 of both templates |
| **Sub-Client** | Written to cell C3 |
| **Location** | Written to cell B4 |
| **Scope** | Written to cell A6 |
| **Date** | Today (set again each time a CTR Request is loaded, not the request's commencement date); editable; written to cell E4 |
| **Contract No (AZN)** | Written to cell G4 of the AZN template |
| **Contract No (USD)** | Written to cell G4 of the USD template |
| **Revision** | Defaults to 0; written to cell E5 |
| **Comments** | Free text from the request's own Comments box (O6); written to cell C1 of both templates. Always written, even when blank, so a previous request's comments can't linger in an unrelated CTR. |
| **Job Ref** | Must be a number (e.g. 217); used in the file name and cell O3 |
| **Output folder** | Where the generated files are saved |

**Word proposal.** Tick **Word proposal instead of AZN / USD CTR** to write the Word proposal (a `.docx`) instead of the two Excel CTRs. The values are the same; the header gains these rows (Sub-Client, Contract No, Revision and Comments stay: the letter does not use them, but the overview sheet lists them):

| Field | Notes |
|---|---|
| **PRP No** | Required, typed by hand (e.g. `PRP-26-056`); goes in the page header and the file name |
| **Customer / Customer city** | Start with the standard values; edit if needed |
| **Attention** | Filled from the request's requester; "Dear …," uses its first name |
| **Letter date** | Defaults to today |
| **Signer / Signer title** | Standard values; edit if needed |

The labour table shows **days** and a **day rate** as in your Word proposal sample (and, in Word proposal mode, the Manpower table in the window does too — see *4e*): the hours the Generator holds are divided by the shift length (the hours at the end of the row's Encoding, e.g. `NS-NAT-OFF-12` = 12 hours) and the hourly rate is multiplied by it, so the totals are the same as in the normal CTR. A manpower row without a shift length stops Generate and is listed — choose an Encoding for it. Under the Manpower table, **Proposal — Hotbed** has an **Include** box (on by default; **your choice is remembered** for the next start — the rate, days and currency are not), a Rate (standard 59, editable) with its currency, and Days. With a rate and days the total is calculated (rate × days) whatever the box says; with one of them missing the line is **inserted with just what is given and no total** while Include is ticked, and left out when it is not. **Reload standard** (button on the Hotbed row) puts back the standard rate and currency from `template_config.json` — the file is read again when you press it, so an edit of it applies without restarting; it shows what will change first, and the days are never touched. It is listed in the *Price totals* under AZN — Transport and counted in the AZN total there; the manpower-only figures (the *Manpower* price row and the *AZN CTR Total* under the table) say they do not include it.

Location in the proposal is the request's **Project Type** (Offshore / Onshore). Choose **Short proposal** or **Long proposal**, and the **task type**, in the two drop-downs that appear next to the Word proposal tick box when it is ticked (see *Choosing the template* below). **The task type is mandatory:** the box starts on *Choose task type…* and Generate stops until you pick one. A category with no lines — **manpower, equipment, consumables or transport (third party)** — is left out with its caption, its table and its row in the summary, and the tables are renumbered (a Hotbed line alone keeps the labour table). **Transport** lines (the Transport table) are listed at the end of the consumables table, after the last consumable, in the same look, with their description and what they cost (quantity × rate × duration × (1 + mark-up), AZN) and nothing else; they are counted in that table's total, the summary's Consumables line and the grand total. A transport line with a quantity of 0 or less is left out. The file is saved as `PRP-xx-xxx <job title>.docx`, with a PDF (made by Word when it is installed, else by LibreOffice; contents page numbers are updated in the PDF only).

**Choosing the template.** Choose **one folder** in Source Files (**Word Proposal folder**). A template in it is found by its **name**: `Word_Proposal_Template_<short or long>[_<Task type>].docx`. The task type is the part after *short* / *long*, with underscores read as spaces: `Word_Proposal_Template_long_Industrial_Cleaning.docx` is the long proposal for *Industrial Cleaning*; `Word_Proposal_Template_short_v2.docx` has no task type and is listed as *General* (of two files for the same kind and type, such as `short` and `short_v2`, the higher `_v<N>` is used). The task-type box lists the types that have a template of the chosen kind. **Names change, so the name is not the only way:** **Templates…** opens a window with a row per kind and task type (the file, and whether it was found *by name* or *mapped*). **Map to a file…** makes the selected row use any `.docx` you choose (in any folder); **Use the name again** takes the mapping away; **Add task type…** adds a row for a template that has no such name; **Remove row** deletes a row that exists only through a mapping. A mapping wins over the name. Nothing is saved until you press OK; the folder, the mapping, the kind and the task type are remembered.

**Long proposal.** The same request fills the long document (company introduction, certificates, Commercial Proposal, Terms and Conditions, contacts) from `Word_Proposal_Template_long.docx`. The cover shows the Location (Onshore / Offshore) and the job title; the Reference Number is the PRP No, the Date the letter date, and the signer comes from the Signer fields. The commercial tables are lettered **A–D** in the order they are present: Personnel (Position, Days, Shift, No of Man, Normal Day Rate, Total; the Hotbed line below it), Plant and Equipment, Materials and Consumables (the **Mark-up** beside the price before it) and **Third-Party services**, where the Transport lines are listed (quantity × duration, unit rate, their own mark-up). A table with no lines (Personnel included) is left out with its caption and note, and the other tables are lettered again. The notes take the long layout: the schedule under Table A, the **8.2 Pricing notes** and **Provided by client**. Terms and Conditions, the company pages and the contents are fixed text of the template; update the contents in Word (right-click → Update Field) if you send the `.docx`.

**Notes of the proposal.** The texts under *Schedule of Activities*, *Exclusions* and *Price Basis and Payment Terms* come from a list of **notes**. In Word proposal mode the **Notes** button under the header fields is **red until you have opened it for this job** (it turns red again for a new CTR Request or another Job Ref); it opens a floating window you can leave open beside the Generator. Tick the notes that go into this proposal (they are in the order shown; ↑ ↓ move a note inside its place), search them by text, **Edit…**, **Add note…** or **Delete note** — a change is saved at once and is the same for every later proposal. A note can be in several places, or none, with its own *pre-ticked* choice. A word in braces, such as `{working_days}` or `{hours}`, is a **placeholder**: its box under *Values* fills it. A box offers the values you typed before, the closest to your typing first, and **✕** forgets the value shown; the location, the currency and the mark-ups are filled by the app (type over them if a note needs something else). **Generate asks Continue / Cancel while the button is still red** (switch it off in Settings → Generate). **Your own placeholders and values:** **New placeholder…** gives a word in braces (for example `{crane_days}`) a label and a starting value; it is then in the note editor's *Insert placeholder* list. **Manage values…** opens a list per placeholder where you add the values it should offer (before any proposal needs them), delete several at once, move them, and choose **Use as the starting value** — a new proposal starts with it. The placeholders the app knows can have values and a starting value but cannot be deleted. The notes need a template with the note tags (`Word_Proposal_Template_short_v2.docx`); a template without them keeps its fixed texts (every tagged long template has them too). **Optional notes:** 22 notes ship with the list, each in every place and **never pre-ticked**, with a **hint** (*ONLY AZN*, *ONLY FOR OFFSHORE*, *INSULATION* …) that is shown in the list but never written into the proposal. Four of them were fixed texts of one task type's template — *Fresh water, diesel … provided by client* (INDUSTRIAL CLEANING), *Rates exclude WHT / applicable taxes*, the *5-day survey* text and *Detailed reports within 2 weeks* (INSULATION): tick them when the job needs them. A list saved earlier receives new shipped notes when it is opened (your own notes and edits stay).

**Work schedule.** The schedule notes use one choice: the **Work schedule** drop-down in the Notes window sets the location, working days, working hours, the days paid at the overtime rate (*Sunday,* or *Saturday, Sunday,*) and the overtime coefficient together. Four are shipped (Offshore Monday to Sunday 12 h; Onshore Monday to Saturday 10 h; Onshore Monday to Sunday 12 h; Onshore Monday to Friday 8 h); **Add schedule…** adds one of your own, **Delete schedule** removes one you added. Nothing is chosen until you choose, and the choice wins over the request's Onshore / Offshore. **Generate asks Continue / Cancel** when a ticked note needs a schedule and none is chosen.

**Word proposal overview in the statistics workbook.** With *Word proposal* ticked, **Save statistics (Excel)…** adds a first sheet, **Word proposal overview**: the same figures as the Word proposal (labour with the Hotbed line, equipment, consumables with the transport lines, the summary), with the calculation in the cells. The header block lists PRP No, Date, Client, Sub-Client, Customer, Customer city, Attention, Job, Location, Project type, Job Ref, Revision, Contract No (AZN / USD), Signer, Signer title and Comments. Next to it are the CBAR rates (AZN is 1; each currency shows its rate, whether it is CBAR's or typed, **the date and time it was last checked or changed, and what that last action was** — for example *Fetched from CBAR*, *Typed by hand*, or *Fetched … but not used (looked unusual)*); every line shows its price in its own currency, the rate it was converted with, and the price and total in manats. Change a rate, a quantity or a price in the sheet and the totals follow; a total is rounded to 2 decimals as in the proposal. Equipment and consumables show their **Stock code** and each manpower line its **Encoding** next to the description — in this sheet only; the Word proposal stays as in your sample.

**Mark-up.** Ticking *Word proposal* puts **10 %** in the *Markup Rate* box (the usual Word proposal mark-up, added to the consumables after the conversion to AZN); unticking puts back the value it had (6.5 % for the CTRs). Change it by hand when a job differs.

**Reload all.** The *Reload all* buttons (formerly *Re-match All*) ask before they run — see *4f. Reload* below. Editing Match By, Type, Shift, Shift Type or Encoding re-matches that row (a note under each table's buttons says so).

**Currencies and CBAR rates.** The currency boxes, the price cells' currency halves and the CBAR rates work the same with and without *Word proposal*; each mode keeps its own **Default currency** choices. Without Word proposal each CTR stays in its own currency: manpower is converted into AZN, equipment and consumables into USD, always through manats with the CBAR rates, and written to the sheet as a formula (`=100*1.7` into AZN, `=100*2/1.7` from EUR into USD); a price already in its CTR's currency is written as it is and needs no rate. Transport goes to the CTR of its currency (see 4b). Note that a matched pricebook price has no currency of its own: it follows the **Default currency** box, so leave Equipment and Consumables on USD and Manpower on AZN unless the figures really are in another currency. Every price in the Generator is in a currency. Under the header, **Default currency** sets it per category (Manpower AZN, Equipment USD, Consumables USD, Transport AZN as in the normal CTRs; the Hotbed has its own box). In Word proposal mode each Rate / Price cell is split in two halves: the number on the left, the currency on the right as its sign (₼ $ € £ …). Click the cell to edit it: a number box and a drop-down of currency codes (for example `GBP` for a price the customer gave in pounds); choosing the category's own currency leaves the cell following the Default currency box. Click the right half of the cell to open the list at once; picking a currency is the whole edit (the totals update immediately). A non-rechargeable line shows **NON-RECHARGEABLE** in capitals from the left edge of the whole cell, with no currency (also in the normal CTR tables). Only currencies turned on in Settings are offered. The Rate headers show no fixed currency. In Word proposal mode every **Total is in manats** (and so are the sums under the tables); otherwise a Total is in the currency of the CTR the line goes to. The box titles list the currencies a table uses, the default first — for example *Plant & Equipment — USD, GBP*. The proposal shows everything in AZN: each price is converted with its currency's CBAR rate **first**, then the consumables / transport mark-up is added, and each line total is rounded to 2 decimals.

The **CBAR rates** group lists one line per turned-on currency with its rate, the CBAR day it came from, and its own **Reload** button (**Reload all** fetches every line). A fetch runs in the background. If CBAR cannot be reached, or its entry cannot be read, the old rate stays and the message says why. If a figure only looks unusual (outside the usual range, or a big jump from the previous day), you are asked whether to use it — it may be correct: *Yes* uses it and the app starts from it next time, *No* keeps the old rate. The app starts from the last saved rates. You may always type any rate; Generate only warns when a typed rate is outside the usual range or more than 3 % from CBAR's, and it asks for a rate only for currencies that are actually used. **Settings → CBAR currencies** chooses which currencies appear (USD, EUR and GBP by default, AZN always); *Refresh the list from CBAR* offers every currency CBAR publishes. Every fetched rate is kept (see the Inspector's **CBAR** tab below), and each proposal records which rate it used.

**Presets** — save common field combinations (client, location, scope, revision, job ref, output folder) under a name so you don't have to re-type them for recurring projects. Use **Save…** to store the current values, then **Load** next time. Contract No (AZN/USD) is deliberately *not* included in presets, since it's specific to each generated document — loading a preset never overwrites whatever you've typed there.

---

### 7. Generate

Click **Generate CTR Documents**. The app:

1. Copies both template files to the output folder
2. Writes all matched rows and totals into the copies
3. Exports each spreadsheet to PDF via LibreOffice (requires LibreOffice to be installed; PDF step is skipped with a clear warning if LibreOffice is not found)
4. With **Word proposal** ticked, the Word file is exported to PDF by **Word itself** when Word is installed (through PowerShell, also from WSL; the contents-page numbers are updated in the PDF, the `.docx` is not changed). If Word is not installed, shows a dialog, fails or takes longer than 150 seconds, LibreOffice makes the PDF instead. `CTR_PDF_ENGINE=libreoffice` forces LibreOffice (the tests set it, so they never start Word); LibreOffice draws the long proposal's shapes and cover differently, so judge a proposal's layout by the Word-made PDF

A progress dialog is shown during generation. When complete, a message lists the four output files (AZN xlsx, USD xlsx, AZN pdf, USD pdf).

Output file names follow the pattern:  
`{JobRef}_AZN_WCH_CTR.xlsx` / `{JobRef}_USD_WCH_CTR.xlsx`

**Estimated CTR Total.** In both CTRs this is a `SUM` of the whole Summary block, **Contingency included**. Contingency is a figure you type into the Summary yourself (0 by default); once you do, the Estimated CTR Total — and the value the CTR Tracker picks up — follows.

**Template check.** Before writing, the app confirms the selected AZN/USD template has the layout it expects. If not, nothing is generated and the message says which cell was wrong. See the first row of the errors table below.

---

## Common errors and fixes

| Error message | What it means | Fix |
|---|---|---|
| *"AZN Pricebook not selected"* | The required AZN Pricebook field is empty | Select the pricebook file and click Load Files |
| *"SAGE Export not selected"* / *"USD Pricebook not selected"* | A required Pricebook-Based field is empty | Select the file and click Load Files |
| *"Select the Combined DB file first"* | You clicked Load CTR Request with no Combined DB | Select the Combined DB file in the Source Files section |
| *"…is missing expected column(s)…"* on the "FROM SAGE" sheet | The SAGE Export doesn't have the expected headers | Check that the header row uses exactly `product`, `long_description`, `unit_code`, `local_expect_cost`, `analysis_b` |
| *"Could not find a sheet named CTR_REQUEST"* | The Combined DB file uses a different sheet name | Open the file in Excel and rename the sheet to `CTR_REQUEST` |
| *"Missing values — rows will not be included"* (red list on Generate) | The request, or a row you added, left a required value empty (shown in red) | Fill in each red cell — **Go to value** takes you there — or press **Generate without them** to leave those rows out of the CTRs. Nothing is ever assumed in place of a missing value |
| *"Job Ref must be a number"* | Non-numeric text was entered in Job Ref | Enter a number only, e.g. `217` |
| *"AZN/USD template layout doesn't match template_config.json (… Is … an outdated template?)"* | The template selected in Source Files is an older (or otherwise different) layout than this version of the app writes into — e.g. an AZN template without the Comments box, whose Summary sits 5 rows higher | Replace it with the current `AZN_TEMPLATE.xlsx` / `USD_TEMPLATE.xlsx` (any custom edits must be carried over) and click Generate again |
| *"Choose the task type of the Word proposal"* | The task-type box still shows *Choose task type…* | Pick the task type next to Short / Long (the list is empty until a Word Proposal folder with templates is chosen, or templates are mapped) |
| *"No Word proposal template for long / Insulation …"* / *"Word proposal template (…) not found"* | The folder has no file with that kind and task type in its name, nothing is mapped, or the mapped file was moved | Put the template in the folder under the naming rule, or map it in **Templates…** |
| *"… is not a tagged Word proposal template"* | A normal proposal document (for example the original long proposal) was chosen as the template | Choose `Word_Proposal_Template_short_v2.docx` / `Word_Proposal_Template_long.docx` |
| *"PRP No is required for a Word proposal"* | The Word proposal box is ticked and the PRP No is empty | Type the PRP number (for example `PRP-26-056`) |
| *"Shift length missing"* (lists manpower rows) | The proposal shows days and a day rate, which need the hours at the end of the row's Encoding (`NS-NAT-OFF-12` = 12 hours) | Choose an Encoding for those rows (or set Match By to the exact stock code) and generate again |
| *"GBP→AZN rate must be a positive number … prices are in GBP"* / *"No CBAR rate for GBP"* | A price is in a currency that has no rate in the CBAR rates group | Press that currency's **Reload** or type its rate |
| *"TRY is used but turned off in Settings → CBAR currencies"* | A price still uses a currency that was turned off | Turn it on in Settings, or choose another currency in the cell |
| *"AZN Template not found"* | The template file was moved or deleted since it was selected | Browse to the file again |
| *"Cannot save … it may be open in Excel"* | The output file is already open in Excel | Close the file in Excel and click Generate again |
| *PDF export skipped* | LibreOffice (soffice) is not on PATH (for a Word proposal: neither Word nor LibreOffice could make the PDF) | Install LibreOffice (or Word) — the xlsx / docx files are still produced correctly |
| *The Word proposal PDF looks different from the Word file* | Word is not installed or did not finish within 150 s, so LibreOffice made the PDF and it draws the long proposal's shapes differently | Install Word, or save the `.docx` as PDF from Word; `CTR_PDF_ENGINE=libreoffice` forces LibreOffice |

---

## Settings

The **⚙ gear button** at the left end of the tab bar (same row as the tabs) opens the **Settings window** — one place for what the app remembers between runs:

- **SAGE Export** — the path used by both the CTR Generator and the MR vs CTR statistics (changing it here changes it there).
- **Other files and folders** — the AZN / USD CTR templates, the AZN / USD pricebooks, the Combined DB, the Word proposal templates folder and the CTR Tracker workbook: each shows its path with **Change…** and **Clear** (the same box on its own tab changes with it). **Last-used folders** lists where each file window opens (**Forget all** empties it).
- **Default output folder** — where the CTR Generator saves generated CTRs.
- **Statistics save folder** — where *Save statistics (Excel)* saves. It is still shown before every save; **Forget** makes the next save ask for a folder again.
- **Statistics defaults** — which view the statistics start in (**Document costs** or **Document price**), whether **Include scaffold** is ticked (off by default) and whether **With markup** is ticked (on by default). They set where the toggles start; you can still change them in the statistics at any time.
- **Generate → Warn when the Manpower table is empty** — on by default: pressing Generate with no Manpower rows asks *Continue / Cancel* (the CTR would have no labour rows). Untick it to generate without being asked.
- **PO company short names** — how a purchase order's company is written in the CTR Tracker's Company column (BP EXPLORATION (CASPIAN SEA) → BPCS …). **Edit…**, **Reset…**, **Restore…** like the company codes; saved in your `template_config.json`, applied at once. Capitals and a trailing LIMITED / LTD are ignored.
- **Tracker company codes** — the companies whose CTRs always get one Project Code in the CTR Tracker, whatever the Location (Turan Drilling, CDC …). **Edit…** opens the table (company as in the CTR's Client, Project Code), **Reset…** puts back the shipped list, **Restore…** brings back an earlier copy of your `template_config.json`. Saved in that file and applied at once.
- **Rechargeability choices** — which source is right (**the document** or **SAGE**) for each Stock Code whose rechargeability differs between a document and SAGE. You normally make them with **Choose source…** in the Disparities window; **Edit…** opens the same list as a table, so you can **add** a code to settle it before it ever shows up, **change** a choice, or **remove** one. It is one list for the whole app (the MR vs CTR *Statistics* tab and the CTR Generator share it). *Reset…* empties it (a backup is kept) and *Restore…* brings a backup back.
- **Stock Code types** — which Stock Codes are **Equipment** and which are **Consumables**, used by Document price in the MR vs CTR tab. The list **ships with the app** and is copied to your data folder on first use; that copy is what you edit. **Edit…** opens a searchable table (with each item's description when the SAGE Export is loaded): select lines and set their type, add codes, remove codes — your changes count as your decisions. **More ▾** has **Merge shipped…** (adds the codes of the list that came with this version that your list does not have yet; your own entries and decisions are kept) and **Undo my entries…** removes the codes you added and the decisions you made and keeps the shipped codes (a code you moved goes back; a shipped code you deleted stays deleted until you merge); **Reset…** replaces your list with the shipped one; **Restore…** brings a backup back. *The shipped list is hidden from the public GitHub repository for privacy purposes (it is the company's Stock Code catalogue); it is bundled into the app when the .exe is built from a folder that contains it.*
- **Column keywords** — which header spellings mean which column when the app reads an **MR or CTR file**, and which rows the headers are on. The words only help the app *find* a column; after that it uses its own standard names (Description, Quantity, Unit, Rate, Days, Total, Stock Code for a CTR; Stock Code, Qty, Unit, Description, dates, Rechargeable, Allocation for an MR). A word matches a header that contains it (case and punctuation ignored, starting at a word): `qty` matches “Qty *”; put `=` in front for a header that is *exactly* that: `=unit` matches “Unit” but not “Unit Price”. When several words match, the most specific one wins. **Edit…** opens a table (one row per standard column, your own words marked) and three **header row** boxes — the **MR** header row (one row for both tables; standard 9) and the **CTR equipment** and **CTR consumables** header rows (*auto* finds them by their words; a CTR read through named ranges does not use them). In the editor, **Test on a file…** parses an Excel file with the words and rows on screen (not yet saved) and shows a summary with the parse notes and, below it, **every table it read as a grid, one tab per table, with all its lines**, so you can check the result against the Excel file; **Import…** / **Export…** read and write the whole list as a file (an import is checked first and only fills the window); **Save** warns about very short or generic words, a word used by two columns and an empty column, and asks before saving anything risky. On the Settings row, **More ▾** has **Merge shipped…** (adds the words a newer version ships, keeping yours), **Undo my entries…** (removes the words you added, keeps the shipped ones), **Import…** and **Export…**; **Reset…** replaces everything (words and rows) with the shipped lists; **Restore…** brings a backup back. After a change the app asks **“Re-read the loaded files?”** for the files that were read with the previous words (*No* leaves them marked ⟳ with the **Reload changed files** button). Parse notes in Step 2 say when a header was recognised through a variant or one of your own words, when two columns were read as the same one and when a required column was not found.
- **Template config** — the template layout positions, the Word proposal defaults (customer, signer, Hotbed rate …) and the transport rates (`template_config.json`). The app reads **your own copy in the data folder**, created from the shipped file on first use — so an edit applies to the installed program too, without a rebuild. **Open file** opens it in your editor (a file with a JSON error is ignored and Settings says so; the shipped file is used meanwhile); **More ▾** has **Merge shipped…** (lists what differs from the shipped file and takes the settings you tick: **new** ones are ticked, a **different** value is not — ticking it warns you what will be replaced, and a backup is made first so **Restore…** brings it back) and **Open folder**; **Reset…** replaces your copy with the shipped file; **Restore…** brings a backup back. The row says how many values differ from the shipped file. Template positions apply at the **next start**; the Hotbed's **Reload standard** button re-reads the Word proposal values at once.
- **CBAR currencies** — which currencies can be used. Each ticked one gets its own rate line (and Reload button) under *CBAR rates* and is offered in the price cells' drop-downs. **AZN is always on**; **USD, EUR and GBP** are on by default; **Refresh the list from CBAR** offers every currency CBAR publishes.
- **Network check (Google)** — **Check Google connection** tests, from this laptop and with the app's own network code, whether the Google servers a Google-Sheets task log would use can be reached (sign-in, the Sheets API, docs.google.com), whether the company inspects HTTPS (a certificate not issued by Google), and shows OK / FAIL for each step with the reason. It sends no key, no sign-in and no data and changes nothing; it runs in the background (a blocked host can take about 10 seconds). **Copy** and **Save report…** give the text to show IT.
- **Match By aliases**, **Description renames** and **CTR presets** — how many are saved. *Open manager* opens the manager window for aliases and renames. **Reset…** asks for confirmation, copies the current file next to the original as `<name>.bak-<date>-<time>.json`, then restores the aliases that ship with the app and empties the renames and the presets (no preset ships with the app). The reset values apply from the next request load; rows already on screen are not changed. To undo a reset, press **Restore…** next to that list: it lists the backups (date and number of entries) and brings the one you choose back; the list as it is then is backed up first, so a restore can be undone too. Only the newest 5 backups of each list are kept. If the folder cannot be written to, the window says so and changes nothing.

---

## Saved Renames

When you fix a **Match By** value to get a ✓ match, the correction is remembered permanently in `ctr_tools/match_aliases.json`. Next time the same CTR Request description appears, the corrected search key is applied automatically.

To view, delete, or export saved renames: click the **Manage Saved Renames…** button in the Manpower section header. You can also use **Import…** and **Export…** to share a renames file between machines.

---

---

# Part 3 — CTR Tracker

---

## What the CTR Tracker does

The **CTR Tracker** tab writes a generated CTR's header fields and cost-breakdown totals into the master CTR Tracker workbook (the shared `.xlsm` file used to log every CTR). It reads the fields straight off a generated CTR file instead of you retyping them, lets you build up a batch of up to 10 CTRs and review/correct every field before anything is written, then writes the whole batch in one go. A second part of the tab, **Purchase Orders**, loads the customer's PO files (PDF) and writes each PO item's number, company, account assignment, delivery date and value into the tracker row of its CTR (see step 5).

It does **not** create or reorder rows in the tracker on its normal path — each CTR is written into a row a human has already reserved for it by hand. The only exception is a new revision with no spare row available (or whose spare would break revision order), which inserts a row via Excel automation (see below) — or, when the tracker already holds an older revision of that CTR, a row you choose to replace (step 4). A purchase order never inserts or moves a row.

---

## Required files

| File | Purpose | Format |
|---|---|---|
| **CTR Tracker File** | The master tracker workbook — picked once and remembered across runs | `.xlsm` (or `.xlsx`) |
| **CTR File** | A generated CTR output file (AZN or USD template) to read fields from | `.xlsx` |
| **PO file(s)** | The customer's purchase order, one file per PO (needs the CTR Tracker File above, whose rows the PO is matched to) | `.pdf` (SAP purchase order with a text layer; a scan is not readable) |
| **CTR File for a PO** (optional) | The CTR's own file, only to compare its Pricebook # with the PO's | `.xlsx` |

---

## Step-by-step usage

### 1. Select the tracker workbook

In the **Tracker Workbook** group, browse to the CTR Tracker `.xlsm` file. This is remembered the next time you open the app.

One option lives in this group:

- **Save a timestamped backup copy before writing** — on by default. A row-insert (see the revision rules below) falls back to driving Excel directly via COM automation, which has no verification against real Excel behind it — the backup is the safety net against it corrupting the shared file.
Every write behaves the same way — there is no overwrite option to choose:

- A CTR whose number, currency and revision already exist in the tracker updates that row in place.
- **If the tracker already has an older revision of that CTR (same CTR number and currency)** and the CTR you are writing is a newer revision, **Write Batch** asks first — according to the setting **If an older revision is already there** next to the backup box: **Ask me** (the default) offers *Create a new row* (preselected, nothing is replaced) or *Replace row N* for each older row (with its revision, date, value and description); **Always replace it** skips that question and replaces the older row (it asks which row only when there are several); **Always create a new row** never asks. A replaced row is rewritten completely with the new revision — its old figures remain only in the backup copy (the dialog says so in red; with the backup switched off they are lost), and replacing a row that is not the latest can leave the CTR's rows out of ascending revision order (also warned in red). Cancel in the question cancels the whole write. The automatic retry after a batch conflict does not ask again. The same revision again is never asked about: it overwrites its row.
- Otherwise a different revision is written to its own row, in ascending revision order (negative, then blank, then 0 and up). A blank spare row is used only if it keeps that order; otherwise a row is inserted at the right place via Excel automation (requires Excel installed on this machine) and the spare is left blank. The results dialog lists any spare row left blank this way.

### 2. Add a CTR

1. Browse to a **CTR File** (a generated AZN or USD output).
2. Click **Load Fields From File** — this reads Client, CTR Number, Date, Revision, Description, Value, and Currency off the file.
   - If the file has no cached computed total (e.g. it needs to be opened and saved in Excel first), a warning appears and Value must be entered by hand.
3. **Location** auto-selects when the file's site text matches a configured site name, which also fills the **Tracker Location** (Onshore / Offshore / Georgia) bucket. If it doesn't match, pick a Location by hand.
   - **Project Code** depends on the **Client**. The codes of the Location list are **BP's**, so only a BP client (`BP`, `BP Exploration (Caspian Sea)`, `BP Exploration (Shah Deniz)` — capitals do not matter) gets the code of its Location. Some other clients (e.g. Turan Drilling, CDC) always use the same Project Code regardless of Location — picking such a client fills Project Code from the client. **Any other client gets no code**: the field stays empty and is shown **in red** (with a tooltip) as soon as a Client or Location is set, so you can type the code; it turns normal once something is in it. A code you typed yourself is never replaced; one the form filled in is cleared when the Client changes to one it no longer applies to. The clients that use the Location list are the setting `ctr_tracker_location_clients` in `template_config.json` (add a company there when it gets its own site list). **A Client that names BP but is not in that list** (for example `BP Exploration (Azerbaijan)` — the word *BP* on its own, any capitals) makes the app ask, when you leave the field or load a CTR, whether to **add it to the BP list**: *Yes* saves it in your `template_config.json` and the Project Code is filled from then on; *No* leaves it, and you are asked again the next time the name is entered. The company list is edited in **Settings → Saved lists → Tracker company codes** (Edit…, Reset…, Restore…); a company name has to match the CTR's Client text (capitals do not matter).
4. Every field is editable before adding to the batch — including **Consumables mark-up %**, filled from the file (blank = the tracker's standard rate).
5. Select a **Job Type** — required, from a fixed list (Core Crew, Projects, FM, FM Process, FM Drilling, Drilling, TAR, TAR & Shutdown).
6. Click **+ Add to Batch**. CTR Number, Location, and Job Type are required; the form then clears for the next CTR (nothing is assumed to carry over safely between CTRs).

### 3. Review the batch

The batch table (up to 10 CTRs) shows Client, CTR Number, Date, Location, Project Code, Job Type, Description, Value, Currency, and Revision for each queued entry. Click the **✕** on a row to remove it from the batch without writing it. To remove several at once, select them with **Ctrl** or **Shift** + click and press **Delete**; nothing is written.

### 4. Write to Tracker

Click **Write Batch to Tracker…**. A confirmation dialog summarizes the backup and overwrite settings before anything is written. The write runs in the background (a raw-XML patch that touches only the target sheet — everything else in the `.xlsm`, including macros, is copied through untouched).

Each CTR is matched to the existing tracker row whose CTR Number column already contains its base number (currency suffix stripped, so one contract's AZN and USD documents share one row reservation). A CTR is **skipped with a warning** instead of guessed at when:
- no row with that CTR number exists and is still empty, or
- the CTR's own Onshore/Offshore labor section doesn't match the selected Location.

Skipped entries stay in the batch table so they're easy to fix and resubmit. Where available, cost-breakdown totals (Labor, Equipment, **Scaffolding** (AO), Consumables, Customs & Transportation, 3rd Party) are filled in from the CTR's own summary section, whatever the CTR's currency: an AZN figure is divided by the tracker's AZN→USD rate and written as a formula (`=11262.0/1.7`), a USD figure is written as it is, and a zero figure leaves the cell empty. The scaffold lines of the Plant & Equipment block (conventional scaffold, system scaffold) and the scaffold materials of the Consumables & Materials block (any line whose description contains "scaffold") are taken out of Equipment / Consumables and shown together in Scaffolding. The Consumables mark-up column uses the CTR's own mark-up (read from the file and shown in the **Consumables mark-up %** box of the form, e.g. 10; change it there if it is not right, leave it blank for the tracker's standard 6.5 %). When a CTR is written into a row, the cost columns, date, value and revision it does not fill are emptied first, so nothing of an earlier CTR stays behind; Client, Location, Project Code, Job Type and the other columns are not touched.

After writing, a summary lists what was written (with the row number) and what was skipped (with the reason), any spare rows left blank to keep revision order, plus the backup file's name if one was made.

**Formula cells look empty after writing?** The written formulas (USD equivalent, labor, totals) carry no stored result. Since version 1.0.21 the tracker is saved with *“recalculate on open”* switched on, so Excel recalculates every formula when you open it (Excel may then ask whether to save the file when you close it — that is the recalculation, not a problem). If a cell still looks stale, in Excel press **Ctrl+Alt+Shift+F9** — it recalculates every formula in the workbook — instead of refreshing each cell with F2 + Enter. Plain F9 won't work, since it only recalculates cells Excel already thinks are out of date.

### 5. Purchase orders

The **Purchase Orders** group at the bottom of the CTR Tracker tab writes a customer's PO into the tracker row of its CTR. It needs the tracker workbook picked above.

1. **Load PO file(s)…** — choose one or more SAP PO PDFs. Each PO **item** becomes a row (PO number, item, company short name, description, value and currency, delivery date, account assignment). A file that is not a PO is reported and skipped.
2. **Company** — filled with the short name from **Settings → PO company short names**. A company that is not in the list is flagged red: type its short name (and add it in Settings so it is found next time).
3. **CTR (tracker row)** — the box already holds the PO item's **description** as plain text (nothing is picked yet; nothing is written until you choose a CTR). Open the drop-down: the starred entries are the tracker rows whose **description is most alike** (typos, word endings and word order do not matter; the reason shows the % alike), and a CTR number written in the PO text comes first. They are only a help — you can pick any row: click the box and type. Typing searches **every** tracker row for all the words typed, in any order, anywhere in the CTR number, description, company, PO number, account, currency or value (for example `norm storage` or `334`); if nothing contains those words, rows with a *similar* word are listed (so `hidrocyclone` still finds hydrocyclone). A **CTR number** (`334`, `26-334`, `CTR-26-334`) is always searched exactly, never by similarity. The list that opens from the arrow always follows what is in the box: the description's suggestions while it is untouched, the matches for your words once you typed something. The Up/Down keys and the mouse wheel only open the list — a CTR is picked only with Enter or a click. Emptying the box and leaving it puts the PO description back. One PO item is normally one CTR.
4. **Type of PO** — type it, or pick a suggestion (the first ones are CONTRACT, LIMIT, LIMIT/FIX, STANDARD, STANDARD/FIX; the texts you type are added). The texts you wrote are remembered; **Type of PO suggestions…** lists them so you can remove the ones that should not be offered. Left blank, the cell is not touched.
5. **CTR file…** (optional) — pick the CTR's own file to compare its **Pricebook #** with the PO's; it is taken automatically from a CTR loaded in the batch above. A different number is a red warning (the write is still allowed). The file belongs to the row you picked: choose another CTR and it is forgotten. A **yellow reminder** (it never blocks anything) says when no file was picked (*Pricebook not checked*) or when the file is for another CTR than the chosen row; the same reminders are listed in the confirmation before writing.
6. **PO status** — each item has a **PO status** box (*(leave as is)*, *CLOSED* or *⚠ Uncertain (not written)*). When the PO's text says it has been closed (the SAP sentence "THIS PO HAS BEEN CLOSED - ALL REQUIREMENTS HAVE BEEN FULFILLED", read ignoring capitals, spacing and small typos) the box is set to **CLOSED** by itself and **hovering the box shows the line of the PO that was used**. If the app **cannot tell**, the box stays on *(leave as is)* and the item's note and the write confirmation say so in yellow — set CLOSED by hand if the PO is closed. If the text only *looks like* it (a "closed" after "PO" in a different sentence, for example in the terms), the check is inconclusive: the box starts on **⚠ Uncertain**, shows that line on hover, a red note and the write confirmation say the status will **not** be changed, and you set CLOSED or *(leave as is)* yourself. Uncertain and *(leave as is)* write nothing. A line with "completed" in place of "closed" is also only *uncertain*, never CLOSED. **You cannot write until you have seen the conclusions:** pressing **Write POs to Tracker…** first opens *Check the PO status conclusions*, which lists every PO in the write with the conclusion, the line of the PO that was used and what it will change in column W; **Accept — I have read these conclusions** lets the write go on, **Cancel** stops it. A PO you already accepted is not shown again unless you change its PO status box. **The same PO has the same status:** changing the box on one item changes it on all items of that PO, and on writing, **every tracker row that carries that PO number** gets CLOSED in the PO Status column (W), also the rows you did not pick (the confirmation lists them). A PO Status cell that already holds a different value (CANCELLED …) is asked about per row in the *Values already in the tracker* window; the same text in other capitals (closed / CLOSED) is not a difference.
7. **Write POs to Tracker…** — fills these cells of the picked row, and nothing else: PO number (H), PO line (I), Company (C), Account Assignment (M), delivery date (Q, *PO Valid from*), *PO Valid to* (R, when the PO gives one: "… TO …"), PO value (T, in the PO's own currency; the tracker's *PO value USD* formula converts it), Type of PO (E) and, for a closed PO, PO Status (W). If a cell already holds a **different** value, a window shows old → new for each PO: tick a PO to replace its old values; unticked, the old values stay and only empty cells are filled. The Tracker's backup setting applies. Written items leave the list; if the write fails (for example the tracker is open in Excel) nothing is lost — the items stay in the list with everything you chose and typed, and the same holds for a CTR batch; Excel recalculates on opening (Ctrl+Alt+Shift+F9 if numbers look old).

**Kinds of PO.** You choose the **Type of PO** (BP (SAP), Standard, PD&MS or CDC) in the box next to *Load PO file(s)…* — it is asked first and remembered; nothing is guessed from the file. A file that does not have the structure of the chosen type is **declined** with a message (a PD&MS file chosen as BP, a BP file chosen as CDC, a scan with no text …). SAP is BP's ordering system, which prints the BP / AIOC purchase orders in one fixed layout. How each type is read:

- **BP (SAP)** and **Standard** orders (the BP / AIOC purchase orders) — as described above. A **Standard** PO has item rows with a quantity, UoM, unit price and total (`168.000 HR 53.20 8,937.60`) and Vendor Part No / Part No Extension lines; a **BP** PO has only an amount per item. Each type declines the other's files. **Standard POs are checked against the pricebook:** press **Pricebook…** (next to *Load PO file(s)…*) and choose the pricebook file(s) (`4410030127 - … .xlsx`, `4410030190 - … .xlsx`). They are **global** — every Standard PO in the list is checked against the pricebook with its own *Pricebook #*, whatever its currency (AZN or USD) — and they are remembered for the next start. For each item the app finds the pricebook line by **Vendor Part No** (the pricebook's *Supplier Part No.*) **and Part No Extension**, then compares the **unit price** (a pricebook price for 100 units counts per unit), the **UoM**, the **currency** and the **description** (RapidFuzz; below 90 % alike is red). A difference is a red note and a warning in the confirmation before writing. **Hover the note** to see every comparison with both values — for the description both texts and the percentage. An item with no part numbers (free text, e.g. "Habitat rental") is not a catalogue item and is not checked; an item whose pricebook is not loaded says so in red. **UoM names:** a PO prints SAP's *HR*, the pricebook the ISO *HUR*; units written differently are treated as the same (HR / HRS / HOUR / H = HUR, DAYS / D = DAY, EACH / PC / PCS = EA, MONTH = MON, WEEK = WEE, KGS = KG, LTR = L, TON = TNE, M2 = MTK, M3 = MTQ …); the pairs are an editable list (`ctr_tracker_po` → `pricebook_uom_aliases` in your `template_config.json`, with `pricebook_desc_min` = 90 and `pricebook_price_tolerance`). Nothing is written to the pricebook.
- **PD&MS orders** (`PO 004843 … (PDMS).pdf`) — **one PO is one CTR**, so all its lines are one item. The PO number is **`PO-` + the Order No with its zeros** (`PO-0000004843`), there is **no PO line**, the company is **PD&MS** (list in Settings → PO company short names), *Order Required By* (day/month/year) is *PO Valid from*, **TOTAL NET** is the PO value and "All Amounts in Manats" is AZN. A PD&MS PO has no description, account assignment or pricebook, so those cells (Description, Account, CTR file…) are **greyed out and cannot be edited**, are not written, and no pricebook warning appears. **Type of PO** stays open (for example LIMIT/FIX): it is written when filled and left alone when empty. You pick the CTR by typing its number in the CTR box. A note appears if the lines do not add up to TOTAL NET.
- **CDC orders** (Caspian Drilling Company *Service Purchase Order*, `CDC PO25-3450 rev1.pdf`) — also **one PO = one CTR**: one item, the PO number as printed (`PO/25-3450`, as the tracker holds it), no PO line, company **CDC**, **PO CREATION** (month/day/year) as *PO Valid from*, **TOTAL ORDER VALUE** as the PO value (the space in "7 690.48" is a thousands separator) and its currency. The same cells as for PD&MS are greyed out, and Type of PO is open (optional). The **CTR written in the text** ("QUOTE#CTR-25-437") is offered first in the CTR box; you still pick it. A note appears if the lines do not add up to the total. CDC POs that are *scans* (no text) cannot be read.
- **Revisions** work like this for every type: a revised PO keeps its number, so a different value already in the tracker (for example the old total) is asked about in the *Values already in the tracker* window. The PO's revision is shown as grey information in the Note column — *Revision N of the PO*, read from *Change N* of a BP or Standard PO and *Rev. N* of a CDC PO. (A PD&MS PO prints none; it is still to be clarified.)

**Removing items.** Select several items in the list with **Ctrl** or **Shift** + click and press **Delete** to remove them from the list (the **×** on a row removes one). Nothing is written to the tracker.

Red notes in the **Note** column: no CTR chosen (the item is skipped), the PO's currency differs from the row's, the pricebook differs, the company is not in the list, two items point at the same row (fix that before writing), the PO's items do not add up to its total. A grey note says when the CTR value differs from the PO value (normal when a CTR is split over several PO lines).

### 6. MR lookup

The **MR Lookup** group under *Purchase Orders* answers "which purchase orders belong to this MR?". It needs the tracker workbook picked above. **Choose MR file…** reads the CTR number the MR names — the number next to *Date of request* on its pages, the same reading the MR vs CTR Comparator uses (if no page has one, a CTR number in the file name is used) — and lists **every tracker row of that CTR**, whatever its revision or currency, with its row number, PO, PO line, company, PO value and PO status. A row with no PO yet shows "—". An MR often keeps pages of earlier requests (CH-… / NCH-…) that name other CTRs: by default only the MR's **own CTR (its Socar-Cape page)** is looked up, the others are named under the table, and **Also the other CTRs named on the pages** adds them. Pages that are hidden — or *very hidden*, which Excel's Unhide list does not show — are marked "(hidden)" and are never taken as the MR's own CTR. The **ⓘ** button next to *Clear* explains how the CTR is found and where the hidden pages come from (the macro MR template carries the pages CH-1…CH-8 / NCH-1…NCH-8 and hides the unused ones as "very hidden", which Excel's Unhide list does not show). How: the reader looks at the CTR number written on each page, next to "Date of request"; the CTR on the page whose sheet name contains "socar" (the *Socar-Cape* page) is the MR's own; with no such page the first CTR on a visible page is taken; with no CTR on any page, one in the file name is used. **Columns ▾** (also a right-click on a column title) lets you tick which columns of the list are shown — for example hide *Line* or *MR page(s)* — and *Show all columns* brings them back; the choice is remembered. Nothing is written to the tracker, and *Clear* empties the list.

### In-batch conflicts (two revisions of the same CTR)

If a batch contains two entries for the same CTR number + currency (e.g. a CTR and a later revision of it, submitted together), only the first can be placed correctly in one pass — the second is skipped with a matchable reason, stays in the batch, and the app automatically counts down 3 seconds and retries it in a follow-up write (cancellable). By the second round the first entry is genuinely on disk and the conflict resolves correctly. A batch with more than two revisions of the same CTR + currency may need several such rounds.

---

## Common errors and fixes

| Message | What it means | Fix |
|---|---|---|
| *"Choose the CTR Tracker workbook first."* | No tracker file selected | Browse to the tracker `.xlsm` in the Tracker Workbook group |
| *"Choose a CTR file first."* | Load Fields clicked with no CTR File selected | Browse to a generated CTR output file |
| *"Enter or load a CTR number first."* | CTR Number is blank when adding to the batch | Type it or use Load Fields From File |
| *"Select a Location for this CTR."* | Location dropdown left on the placeholder | Pick a Location, or check that the file's site text matches a configured one |
| *"Select a Job Type for this CTR."* | Job Type dropdown left on the placeholder | Pick one of the fixed Job Type options |
| CTR skipped after writing, "no matching row" | No tracker row has that CTR number yet | Pre-create the row in the tracker by hand, then retry |
| CTR skipped after writing, Location mismatch | The CTR's own Onshore/Offshore section doesn't match the selected Location | Confirm the correct Location for this CTR and resubmit |
| *"Cannot save … it is locked, most likely open in Excel or being synced"* | The tracker file could not be replaced at the final save, so **no CTR data was written** | Close the tracker in Excel (and any other program or sync using it), then write the batch again. If the message adds that blank rows were already inserted, those spare rows stay in the tracker and are reused next time |
| *"Excel stopped responding or was closed while the row was being inserted"* | Excel went away while the app was inserting a revision row; that entry was skipped | Close any open Excel windows and write the batch again |
| Row insert requires Excel | A new revision needed a row inserted (no spare, or the spare would break revision order) | Run this on a machine with a licensed Excel install, or pre-create a spare row by hand instead |
| *"… does not look like a purchase order"* / *"the item list … was not found"* / *"could not be read as a PDF"* | The PDF is not a SAP PO, or has no text (a scan) | Load the PO as sent by the customer (the PDF that has selectable text) |
| PO table: *"Pick the tracker workbook above first — the CTR rows come from it."* | The CTR boxes need the tracker's rows | Pick the tracker workbook in **Tracker Workbook**; its rows are read at once (a few seconds) |
| PO note (red): *"No CTR chosen — this item is skipped."* | The box holds only text (the PO description is placed there for you); nothing is picked | Open the list or type words / a CTR number and pick a row |
| PO note (red): *"The PO is in USD, the tracker row in AZN."* | The picked row has the other currency | Pick the row with the PO's currency (the same CTR number can have an AZN and a USD row) |
| PO note (red): *"Pricebook differs: PO …, CTR …."* | The PO and the CTR file name different pricebooks | Check the CTR against the PO; the write is still allowed |
| PO note (yellow): *"Pricebook not checked …"* / *"The CTR file is for …, the chosen row is …"* | No CTR file was picked, or it belongs to another CTR | A reminder only — pick the right file with **CTR file…**, or ignore it |
| PO note (red): *"Company not in the short-name list …"* | The PO's company has no short name yet | Type the short name in the **Company** box, and add it in **Settings → PO company short names** |
| PO note (red): *"Another item points at row N too."* / *"Two items point at the same tracker row"* | Two PO items were given one row | Give each item its own row; the write refuses until then |
| PO write failed (for example the tracker is open in Excel) | The file could not be saved; the message ends *"Nothing was lost"* | Close the tracker in Excel and press **Write POs to Tracker…** again; the items stay in the list (they are not kept after closing the app) |
| Formula cells (e.g. USD equivalent, totals) empty after writing, formula visible in the cell | The writer stores formulas without a calculated result and Excel hasn't recalculated them yet | In Excel press **Ctrl+Alt+Shift+F9** to recalculate the whole workbook |

---

# Part 4 — Inspector (F12)

Press **F12** anywhere to open the **Inspector** — a read-only panel that shows what the app is doing. It never changes your data. It opens docked on the right; drag its title to move it to another side. Press **Float** to turn it into its own window — an ordinary window with a normal title bar you can drag, edges you can resize, and minimise/maximise buttons — and **Dock** to put it back. Press F12 again to hide it. The app remembers whether it was docked or floating, and the window's size and position, but it always starts closed.

| Tab | What it shows |
|---|---|
| **Overview** | Version, memory, CPU, running jobs, log folder, and the **last error with its date** and how long ago it happened. |
| **Logs** | The log files (`app.log`, `crash.log`, older rotations). Filter by **Level**, **Search**, and tick **Follow** to keep scrolling to the newest line as the log grows (untick it to stay where you are). **Open folder** / **Copy path** find the file. The CTR Tracker and the purchase orders write one line per step: a PO read (file, PO number, company, items, total) or refused (and why), the tracker rows read (how many, how long), the suggestions and the row you picked, the question about values already in the tracker and your answer, the write (row by row, the backup), what was written and what was skipped and why. Search for `PO ` or `write_pos_fast` / `write_entries_fast`. |
| **Data** | Everything currently held in memory — pricebooks, SAGE, request lines, MR/CTR tables — with rows, size and source path. Sources that aren't loaded show the path they are connected to. For the CTR Tracker this includes the **batch**, the **purchase-order items** (what was read from each PO and what you picked or typed) and the **tracker rows held for the PO pickers**. Select a loaded table to preview its first rows. |
| **Storage** | Every file and folder the app is connected to, as a **path only** (nothing is opened): whether it exists, size, date, and whether the app itself holds its contents. The loaded **PO files** and the CTR files picked for a pricebook check are listed too. |
| **Threads** | What every thread is doing right now (its call stack). **Copy all stacks** is handy for a bug report. |
| **Variables** | A read-only list of the app's variables with a search box. The Purchase Orders section shows counts only (items listed, with a CTR picked, with warnings, PO files, tracker rows held), never PO or CTR texts. |
| **Tasks** | The background work in order, with timings (including *Read tracker rows for purchase orders* and *Write purchase orders to CTR Tracker*). **Stop after current task** lets the running task finish and doesn't start the next ones. |
| **Charts** | Memory and CPU over time (tick **Record usage** to start sampling), time per task, memory per loaded table, space per folder. |
| **CBAR** | Pick a currency (USD and the turned-on ones) to see its AZN rates fetched so far as a line chart (a dot on every logged day; orange dots = days a document used that rate). **Hover a dot** to see the day, the rate and which documents used it; **click it** to jump to those documents in the list below. Below the chart is the **documents that used a rate**: when it was generated, the document, PRP No, every rate it used (with the CBAR day, or *typed*) and the selected currency's. **Check log** looks through the whole history for values that look like a typo or a parsing error. The same history is available from a terminal: `python -m ctr_tools.cbar_rates --history` (or `--validate`). |

**Snapshot.** The **Snapshot** button (next to Float) saves everything the tabs show — as of that moment — into one text file: overview and last error, the recent log and `crash.log`, what is loaded in memory (rows, size, source path and column names, but never table contents), every connected path, every thread's call stack, the variables list, the tasks with timings, and the chart data. The file goes into a `snapshots` folder inside the log folder (`snapshot_YYYYMMDD_HHMMSS.txt`; the 30 newest are kept) and a message shows the path with **Open folder** and **Copy path**. To keep it safe to pass around, the user name in paths is replaced with `<user>` and variables named like value / rate / price / cost / total / markup / contingency / amount are shown as `<hidden>`. It still contains client names, contract numbers, job references and file names, so send it to people inside the company only. Send it with a problem report: it shows what the app was doing when the problem happened.

**Stopping work.** Generate and file parsing also show a **Stop after current step** button in their progress window. A stop never interrupts a task that has already started — a spreadsheet being written is always finished — so the files saved so far are complete, and the result message lists them. A tracker write is a single task and can't be stopped.
