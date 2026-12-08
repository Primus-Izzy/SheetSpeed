# SheetSpeed test report

Version 1.1.0, tested 2026-12-08. Built on the owner's August 2026 version (`/home/user/gsheet/SheetSpeed`), with the review of the January copy merged in.

## How it was tested

| Suite | Command | Result |
|---|---|---|
| Static checks | `npm run check` | 0 errors, 0 warnings |
| Static, smoke and unit tests | `npm test` | 30 tests, 30 pass, 0 fail |
| Browser tests | `npm run test:ui` | 9 tests, 9 pass, 0 fail |

- **Static checks** (`tools/check-addon.mjs`): syntax, `google.script.run` targets, HTML file names,
  menu handlers, inline handlers, Apps Script API calls typechecked against
  `@types/google-apps-script`, add-on structure, manifest scopes, XSS heuristics.
- **Runtime smoke tests** (`test/smoke.test.mjs`): the code loads in the Apps Script mock, the menu is
  built in AuthMode.NONE and FULL with `createAddonMenu()`, `onInstall` adds it, and every menu item
  runs on a sample spreadsheet.
- **Browser tests** (`test-ui/`): `ui.test.mjs` renders the sidebar in headless Chromium with
  `google.script.run` wired to the real server code and clicks every visible button. In 1.0.0 it
  passed without ever pressing the audit buttons: it clicks the tabs first, and they hide the Audit
  tab. `sheetspeed-flows.test.mjs` therefore drives the flows step by step: Run Complete Audit (score,
  counts, escaped issues for a sheet whose name contains HTML), Quick Scan, Analyze Formulas Only,
  Generate Report, the automatic fixes on the Fixes tab (with the audit running again) and the Tips.
- **Unit tests** (`test/sheetspeed.test.mjs`, 12 tests, and `test/sheetspeed-owner.test.mjs`, 5 tests, run against the mock runtime):
  1. The menu works in AuthMode.NONE and offers honest Apps Script tips instead of the fake Script Optimizer.
  2. The audit is plain data `google.script.run` can deliver; the time is formatted in the
     spreadsheet's time zone; a small clean sheet scores 100 with exact sheet statistics.
  3. Volatile calls are counted per function, ignoring quoted text and look-alike names (`KNOW(`);
     warning above 20 and critical above 50, with the matching score.
  4. Circular references: `=B1*2` in B1, ranges (`A1:A3`, `C:C`, `B$1:B`, `3:3`) and the sheet's own
     quoted name are found; `=A10+1` in A1, other sheets, `LOG10(`, `DEC2BIN(` and text are not.
  5. Exact-match lookups (`FALSE` or `0` as fourth argument, inside `IF`, with commas in strings),
     imports and repeated ARRAYFORMULAs are counted correctly, with the right thresholds.
  6. Empty rows and columns beyond the data are reported with an automatic-fix recommendation; the
     quick scan reports real sizes and verdicts.
  7. The 10 million cell limit check (warning at 6.5 million cells, critical at 8.6 million).
  8. Oversized sheets are reported and their formula analysis is sampled, which the issue says.
  9. The report sheet is written, can be regenerated, is not audited itself, keeps a sheet named
     `=Totals` as text, includes the recommendation steps and the sheet sizes, and becomes active.
  10. The fixes delete exactly the empty rows and columns (keeping frozen rows), clear formatting
      outside the data, leave the data unchanged, and refuse invalid requests.
  11. Recommendations are merged per type and list every sheet.
  12. The menu items show real results (audit summary, formula analysis with cells, report).

  `test/sheetspeed-owner.test.mjs` (the owner's features and the guards):
  13. Quick Scan: spreadsheet sizes plus exact measurements of the active sheet (grid, formulas,
      volatile calls, imports, lookups, self-references, issues).
  14. **Apps Script Tips** menu item: general advice only, and it says so.
  15. A user's sheet called `SheetSpeed Report` is never cleared: the report goes to
      `SheetSpeed Report (2)`; SheetSpeed's own report is reused; a user sheet with that name is part
      of the audit and the report is not.
  16. A report at the plain name is reused only while its first cell holds the SheetSpeed title; typing
      over the title makes it the user's sheet.
  17. The report title stays text for a spreadsheet named `=1+1`.

The unit tests were also checked against deliberately broken copies of the code (a Date in the audit,
the original substring circular-reference check, the original `FALSE` lookup check, no function-call
boundary, the original report creation, trimming that ignores frozen rows): each break made the
matching test fail.

## The owner's version (August 2026) compared with our review

The owner's `Code.gs`, `Sidebar.html` and `appsscript.json` were the starting point of `src/`.

**Fixed by the owner (5 of our 23 bugs):** #3 (Quick Scan calls a real `performQuickScan`,
`Code.gs:688-770`), #5 (the client no longer calls `SpreadsheetApp`; `applyOptimizations` uses the
active sheet, see N2), #10 (`getSheetByName` / `clear()` instead of `insertSheet`, `Code.gs:588-594`),
#12 (`setValues` and `setBackgrounds` per section, `Code.gs:624-662`), #20 (`escapeHtml` in
`Sidebar.html`).

**Partly fixed (3):** #6 (deletions batched per contiguous run, but still deletes blank rows *inside*
the data and leaves the empty grid), #7 (whole A1 references, so `=A10+1` is no longer flagged, but
`=SUM(A1:A3)` in A2 and whole-column or row references are still missed), #13 (the `drive` scope and
`DriveApp` call were removed, but fixed tips are still added to every audit as the "Apps Script"
recommendation).

**Still present and fixed here (15):** #1, #2, #4, #8, #9, #11, #14, #15, #16, #17, #18, #19, #21,
#22, #23, plus the remaining parts of #6, #7 and #13. The "Owner's version" column below gives the
owner's lines.

**Owner's features kept:**

| Owner's feature | Kept as |
|---|---|
| Quick Scan of the active sheet (`performQuickScan`: used and allocated cells, formula, volatile, `IMPORTRANGE` and `ARRAYFORMULA` counts, issues, "sample truncated" note) | Merged into the Quick Scan: the existing size check of the whole spreadsheet plus an **Active sheet** section built on the audit's own measurements (`scanActiveSheet_`) |
| Report sheet reused and cleared on re-run; report excluded from the audit | Kept, but only for a report SheetSpeed wrote (first cell holds the title); see N1 |
| Whole-reference self-reference check (`extractCellReferences_`) | Replaced by the reference parser of the review, which also handles ranges, `$`, whole rows and columns and sheet names |
| `Script Optimizer` menu item (fixed tips shown as "Script Analysis") | Kept as the menu item **Apps Script Tips**, which says it is general advice and not an analysis of the script (an add-on cannot read the script source) |
| Batched deletion of empty rows and columns | Replaced by trimming the empty rows below and columns right of the data in one call each (see "Removed") |
| Escaped sidebar output, `performQuickScan` display | Kept (reworked) |

**Removed from the owner's version, and why:** the generic Apps Script recommendation inside every
audit (it was advice presented as an audit result; the same advice is on the Tips tab and in the
menu); deleting blank rows and columns *inside* the data (N3: it deleted rows whose cells hold
formulas that currently show nothing, and shifted the layout; the empty grid beyond the data is what
makes a sheet heavy, and that is what the Fixes tab now trims); the unused `include()` helper and
`setWidth(500)`.

**Owner's manifest:** `timeZone` `Africa/Lagos` became `Etc/UTC`; the scopes
(`spreadsheets.currentonly`, `script.container.ui`) are unchanged.

### New bugs found in the owner's version

| # | Owner's version | Symptom | Fix |
|---|---|---|---|
| N1 | `Code.gs:588-594` | **Generate Report** called `clear()` on any existing sheet named `SheetSpeed Report`, including a sheet of the user's with that name (data loss), and the audit skipped a sheet of that name by name only. | A report is recognised by its title in A1; only such a sheet is cleared and skipped. Otherwise the report is written to `SheetSpeed Report (2)` and the user's sheet is audited and untouched. |
| N2 | `Code.gs:700` | `applyOptimizations` changed whichever sheet was active when the button was pressed, not the sheet the audit and the confirmation were about. | The sheet is chosen in the Fixes tab, named in the confirmation and passed to the server. |
| N3 | `Code.gs:844-905` | **Remove empty rows / columns** judged emptiness with `getValues()`, so a row of formulas that currently show nothing (`=IF(...,"")`) counted as empty and was deleted with its formulas. | Only the empty grid beyond the data is trimmed (`getLastRow()` / `getLastColumn()` count formulas). |
| N4 | `Code.gs:688-770` | The Quick Scan read the formulas twice (once by hand, once through `analyzeSheet`) with different limits (1,000 × 26 against the audit's), so its counts could disagree with the audit. | One measurement path (`analyzeSheet_`), the same limits as the audit. |
| N5 | `Code.gs:507-531`, `567-579` | The menu item and the audit's recommendation were titled "Script Analysis" / "Script Optimization" although no script is analysed. | "Apps Script Tips", labelled as general advice. |
| N6 | `Sidebar.html:1026` | The fixes asked with the browser `confirm()` (may be blocked in add-on iframes). | Confirmation that names the sheet and what will change. |

## Bugs found in the original code (commit cec3bd1)

| # | Where | Symptom | Fix | Owner's version |
|---|---|---|---|---|
| 1 | `Code.gs:56` | `performFullAudit` returned `timestamp: new Date()`, so the sidebar received `null`. | Formatted text in the spreadsheet's time zone. | Present: `Code.gs:58` |
| 2 | `Sidebar.html:756` | `result.success` on that `null` threw; "Run Complete Audit" never showed results and stayed disabled. | Fixed by 1; failures re-enable the buttons. | Present (follows from 1) |
| 3 | `Sidebar.html:780-797` | Quick Scan was simulated: a 2-second `setTimeout` and fixed "good condition" text. | Real `performQuickScan()` on the server. | Fixed (`Code.gs:688-770`) |
| 4 | `Sidebar.html:838` | The automatic optimizations section only appeared for recommendation types that never existed, so it never appeared. | Shown after every audit when a sheet has empty rows or columns to trim. | Present: `Sidebar.html:885` |
| 5 | `Sidebar.html:989` | Apply called `SpreadsheetApp.getActiveSheet()` in the browser: ReferenceError. | The sheet is chosen in a list and passed to the server. | Fixed (server uses the active sheet, see N2) |
| 6 | `Code.gs:744-806` | "Remove empty rows/columns" deleted blank rows and columns *inside* the data one call at a time (slow, changed layouts) and left the empty grid beyond the data. | Deletes the rows below and the columns right of the data in one call each, keeping frozen rows/columns. | Partly fixed: `Code.gs:844-905` (batched, still inside the data) |
| 7 | `Code.gs:297-303` | Circular references were a substring test: `=A10+1` in A1 or `=AA1` in A1 was a critical issue (−15 points); `=SUM(A1:A3)` in A2 was missed. | Real reference parser with ranges, whole rows/columns, `$`, sheet names. | Partly fixed: `Code.gs:295-303`, `679-700` |
| 8 | `Code.gs:291` | Lookups were "inefficient" if `FALSE` appeared anywhere in the formula; the `,0)` form was missed. | The fourth argument of each lookup is checked. | Present: `Code.gs:293` |
| 9 | `Code.gs:274,285` | Function names were matched as text, also inside quoted strings. | Calls are matched as function calls, strings removed. | Present: `Code.gs:276-293` |
| 10 | `Code.gs:586` | The report used `insertSheet('SheetSpeed Report')`, which fails when the report already exists. | The report sheet is cleared and rewritten. | Fixed (`Code.gs:588-594`, but see N1) |
| 11 | `Code.gs:591` | The report date used the server's time zone (`toLocaleString`). | Spreadsheet time zone. | Present: `Code.gs:600` |
| 12 | `Code.gs:615-669` | One `setValues` plus one `setBackground` call per report row. | One batch write; formatting applied per row style. | Fixed (`Code.gs:624-662`) |
| 13 | `Code.gs:502-531` | `analyzeScriptProject` called `DriveApp.getFileById` (requiring the restricted `drive` scope), analyzed nothing and added fixed tips as an audit result: simulated. | Removed with the scope; tips moved to the Tips tab. | Partly fixed: `Code.gs:507-531` |
| 14 | `Code.gs:559-574` | The "Script Optimizer" menu item showed fixed tips titled "Script Analysis": simulated. | Removed. | Present: `Code.gs:18`, `567-579` |
| 15 | `Code.gs:533-557` | The Formula Analyzer only showed how many issues it found and missed circular references; `Sidebar.html:928` claimed the Issues tab had the results. | Real formula analysis returned to the sidebar and shown in the dialog. | Present: `Code.gs:533-557` |
| 16 | `Code.gs:161,252-253` | Formulas were not analyzed at all on sheets over 100,000 cells, and only rows 1–1,000 and columns A–Z elsewhere, without saying so. | Up to 250,000 cells per sheet, sampling reported. | Present: `Code.gs:161`, `252-253` |
| 17 | `Code.gs:256` | A second full read (`getValues`) whose result was never used. | Removed. | Present: `Code.gs:258` |
| 18 | `Code.gs:118` | `isHidden` was computed and never used, despite the comment about skipping hidden sheets. | Reported in the sheet statistics (hidden sheets are still calculated, so they are audited). | Present: `Code.gs:120` |
| 19 | `Code.gs:136,179,319,354,380` | One recommendation per sheet and type: the same advice repeated for every sheet. | Merged per type with the list of sheets. | Present: `Code.gs:136`, `179`, `319`, `354`, `380` |
| 20 | `Sidebar.html:870-875,902-910,1033-1036` | Issue descriptions (with sheet names), recommendations and tips were inserted with `innerHTML` unescaped. | `escapeHtml()` for every value; severity and priority classes are whitelisted. | Fixed (`Sidebar.html` escapes) |
| 21 | `Sidebar.html:744,775,922,942,983` | Buttons used the global `event`; clicking the icon disabled the icon instead of the button and corrupted its label. | Buttons are addressed by id; all actions are disabled while one runs. | Present: `Sidebar.html:746`, `777`, `969`, `989`, `1030` |
| 22 | `Sidebar.html:999` | Multi-line results were shown on one line. | `white-space: pre-line`. | Present |
| 23 | `Code.gs:27`, `Code.gs:878` | `setWidth(500)` has no effect on sidebars; `include()` was unused. | Removed. | Present: `Code.gs:27`, `976` |

## Owner's checkers (`/home/user/gsheet/tools`)

Run on the final `src/` (`wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`,
`run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`,
`stub`, `dead`, `blast`): no findings, except that `ux` reported nine font sizes of 9 to 10 px in the
sidebar (raised to 11 px). `formula` and `blast` could not call the trimming helpers (they need a
sheet and are covered by `test/sheetspeed.test.mjs`); `idtest`, `crud`, `injection`, `undo`,
`finance`, `logic` and `locale` have nothing to exercise in an auditing add-on. Where they agree with
the owner's earlier results (`scopes`: two scopes, both used) nothing changed.

## Known limitations

- The checks are heuristics with fixed thresholds (listed in the README); they flag likely causes of
  slowness, they do not measure calculation time.
- Circular references are detected when a formula refers to its own cell directly or through a range;
  loops through several cells, or through `INDIRECT`/`OFFSET`, are not detected.
- Formulas are read up to 250,000 cells per sheet; larger sheets are checked from the top.
- Data validation is sampled in the first 1,000 rows and 26 columns.
- Trimming removes everything in the deleted rows and columns, including formatting and data validation
  prepared for future entries; the confirmation says so.
- An add-on cannot read a spreadsheet's Apps Script code, so scripts are not analyzed; the Tips tab
  has Apps Script advice.
- Mock runtime: formulas are not evaluated by the mock, which does not matter here because SheetSpeed
  reads formula text only. Large grids were simulated with `insertRowsAfter`; the mock keeps empty
  cells free, so the 6.5–8.6 million cell tests run quickly.

## Manual checklist in Google Sheets

1. Install the test deployment and open a spreadsheet: Extensions › SheetSpeed shows Open SheetSpeed,
   Quick Performance Audit, Formula Analyzer and Performance Report.
2. Add 25 cells with `=NOW()`, a cell A1 with `=A1+1` (Sheets shows a circular dependency error), and
   20,000 empty rows to a sheet (Insert rows below).
3. Open SheetSpeed and click Run Complete Audit: a score below 100, one critical issue (A1), the
   volatile-function warning and the empty-cells warning.
4. Quick Scan shows the cells used against 10,000,000 and lists the sheet with many unused cells.
5. Analyze Formulas Only shows the formula counts and the cell with the circular reference.
6. Fixes tab: pick the sheet, Apply Selected Fixes, confirm: the empty rows and columns are gone, the
   data is unchanged, and the audit runs again with a higher score.
7. Generate Report twice: one "SheetSpeed Report" sheet, replaced the second time, with the date in the
   spreadsheet's time zone (File › Settings).
8. From the menu, run Quick Performance Audit and Formula Analyzer: dialogs with the same numbers.
9. Quick Scan: select a sheet with formulas first; the **Active sheet** part shows that sheet's data
   range, unused cells and formula counts; switch to another sheet and run it again.
10. Create your own sheet named `SheetSpeed Report` with some data, then click Generate Report: your
    sheet is unchanged and the report is in `SheetSpeed Report (2)`.
11. Put `=IF(A1="","",A1)` in a few rows below your data, use Fixes > trim rows: those rows stay
    (they hold formulas); only the truly empty grid below is deleted. Check **File > Version history**
    is available as the way back.
12. Extensions > SheetSpeed > Apps Script Tips: a dialog that says it is general advice.
13. Check dates in the report use your spreadsheet's time zone (File > Settings), not Africa/Lagos or
    UTC.
