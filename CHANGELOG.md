# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- **Run Complete Audit never showed results**: the audit contained a `Date` (`timestamp`), so
  `google.script.run` delivered `null` and the sidebar crashed on `result.success`, leaving the button
  stuck on "Running Audit...". The time is now sent as text in the spreadsheet's time zone.
- **Quick Scan was simulated**: it waited two seconds and showed hard-coded text ("Your sheet appears
  to be in good condition") whatever the spreadsheet contained. It now measures the spreadsheet: cells
  used against the 10 million cell limit, cells with data, the largest sheets and the sheets with many
  unused cells.
- **The automatic optimizations never ran**: their section only appeared for recommendation types the
  audit never produced, and the Apply button called `SpreadsheetApp` in the browser (ReferenceError).
  The Fixes tab now appears after every audit with a sheet picker and the exact numbers.
- **False circular references**: the check looked for the cell's address anywhere in its formula, so
  `=A10+1` in A1 (or `=AA1` in A1) was reported as a critical circular reference, costing 15 points,
  while `=SUM(A1:A3)` in A2 was missed. Cell references and ranges are now parsed properly, including
  whole columns and rows, open ranges, `$` signs and sheet names; other sheets are ignored.
- Exact-match lookups were counted when `FALSE` appeared anywhere in a formula and missed the common
  `0` form; the fourth argument of each `VLOOKUP`/`HLOOKUP` is now checked.
- Volatile and import functions were matched as plain text, including inside quoted strings; calls
  are now matched as function calls only.
- **Generate Report failed the second time** ("A sheet with the name SheetSpeed Report already
  exists"). The report sheet is now replaced, the report sheet itself is no longer audited, the date
  uses the spreadsheet's time zone instead of the server's, rows are written in one batch, sheet names
  that start with `=` stay text, and the recommendations include their steps.
- "Analyze Formulas Only" said "Check the Issues tab for results" but returned nothing, and the menu
  version only showed a number. Both now show the formula results; circular references now count as
  formula issues.
- The formula analysis silently skipped sheets with more than 100,000 cells and silently ignored
  everything beyond row 1,000 and column Z. It now reads up to 250,000 cells per sheet and says when a
  large sheet was sampled.
- Sheet names (and other values) were inserted into the sidebar without escaping; every value is now
  escaped.
- Buttons used the global `event`; clicking the icon inside a button disabled the icon instead of the
  button and garbled its label. Each button is now handled directly and all actions are disabled
  while one runs.
- Recommendations were repeated once per sheet; they are now merged per problem and list the sheets.
- Multi-line results in the sidebar are shown on separate lines.

### Added

- **Quick Scan of the active sheet** (from the owner's August 2026 version): the Quick Scan now also
  shows the active sheet's data range, unused cells, formula, volatile, import and `ARRAYFORMULA`
  counts and the issues the audit would report for it.
- **Apps Script Tips** menu item (the owner's "Script Optimizer", relabelled): general advice, stated
  as such, because an add-on cannot read the script source.
- A report sheet is only replaced when SheetSpeed wrote it (its first cell holds the report title); a
  sheet of the user's called `SheetSpeed Report` is never cleared, and the report goes to
  `SheetSpeed Report (2)`.
- Checks for Google's 10 million cell limit (across all sheets, empty cells included) and for sheets
  with more than 100,000 empty cells beyond their data, with an automatic fix.
- A warning for sheets with more than 50,000 formulas, and IMPORTXML, IMPORTHTML, IMPORTDATA and
  IMPORTFEED in the import check.
- A "Sheet Sizes" table in the report (rows and columns with data, grid size, formulas per sheet).
- Apps Script tips in the Tips tab, and more accurate formula tips.
- Unit tests (`test/sheetspeed.test.mjs`) and a step-by-step browser test of the main flows.

### Changed

- **Remove empty rows / columns** now deletes the unused rows below and the unused columns to the
  right of the data, in one operation each, keeping frozen rows and columns. It used to delete blank
  rows *between* your data one at a time, which changed layouts, was slow, and did not remove the empty
  grid that actually slows a sheet down. "Clear excessive formatting" is now "Clear formatting outside
  the data" and also covers empty sheets.
- The exact-match lookup warning starts at more than 100 lookups instead of 10, and its advice no
  longer claims INDEX/MATCH is faster than VLOOKUP.
- The ARRAYFORMULA note now explains that one ARRAYFORMULA per column is enough, instead of calling
  array formulas slow.

### Removed

- The hidden "script audit" (a generic recommendation added to every audit) and the **Script
  Optimizer** name: an add-on cannot read the Apps Script code of a spreadsheet, so these only displayed
  fixed tips presented as an analysis. The tips are in the Tips tab and the **Apps Script Tips** menu
  item. This also removed the only Drive call, so the restricted `drive` scope is
  gone.
- The manifest time zone is `Etc/UTC` (it was `Africa/Lagos`); all dates use the spreadsheet's time zone.
- The unused `include()` helper and the sidebar width setting (Sheets sidebars are always 300 px).

## 1.0.0

- Original release.
