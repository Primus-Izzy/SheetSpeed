# SheetSpeed

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

SheetSpeed inspects a Google Sheet for common performance problems, scores it, and lists
what to change. Everything it reports is measured from the live spreadsheet — there are no
canned assessments and no placeholder results.

## 2. What it checks

### Per sheet
* **Size** — used cells; critical above 500,000, warning above 200,000.
* **Formulas** (sampled: first 1,000 rows × 26 columns, and only on sheets under 100,000
  used cells) — counts of volatile functions (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`,
  `INDIRECT`, `OFFSET`), `IMPORTRANGE`, array formulas, and `VLOOKUP`/`HLOOKUP` with exact
  match.
* **Self-referencing formulas** — a formula whose text contains its own A1 address.
  Matching is on whole references: `A1` is not flagged because the formula mentions `A10`,
  `A11` or `AA1`, and sheet-qualified references (`Sheet2!A1`) are not counted as
  self-references. This is a text check, not a dependency graph — it catches direct
  self-reference, not multi-cell cycles.
* **Conditional formatting** — warning above 10 rules.
* **Protected ranges** — informational above 20.
* **Data validation** — informational above 100 rules in the first 1,000 × 26 cells.

### Per spreadsheet
* Sheet count (warning above 20) and named-range count (informational above 50).
* A fixed list of Apps Script best practices. **This is generic advice, not an analysis of
  your script** — Apps Script cannot read its own project source without the Apps Script
  API, which this add-on does not use.

The performance score is `100 − (15 × critical) − (5 × warning) − (1 × info)`, floored at 0.

## 3. Features

* **Run Complete Audit** — every sheet plus spreadsheet-level checks.
* **Quick Scan** — the same `analyzeSheet` backend run against the **active sheet only**,
  returning real measured counts (used cells, allocated grid, empty allocated cells,
  formula/volatile/IMPORTRANGE/ARRAYFORMULA counts) and the issues found. Earlier versions
  of this button were a two-second timer that printed "your sheet appears to be in good
  condition" without analysing anything; that has been replaced.
* **Analyze Formulas Only** — filters the full audit down to formula-related issues.
* **Generate Report** — writes the audit into a sheet named `SheetSpeed Report`. The sheet
  is reused and cleared on re-run (previously the second run threw because `insertSheet`
  rejects a duplicate name), and the report sheet is excluded from the audit itself.
* **Automatic optimizations** — remove empty rows, remove empty columns, clear formatting
  outside the data range. Row and column deletions are batched into one API call per
  contiguous run instead of one call per row.

## 4. Caveats

* Optimizations are **destructive and have no undo** beyond the spreadsheet's own version
  history. Empty rows/columns are removed permanently; "clear excessive formatting" clears
  formatting outside the used range.
* Formula analysis is sampled, so counts on very wide or very tall sheets are lower bounds.
  The sidebar says so when the sample was truncated.
* Thresholds are heuristics, not measurements of your actual load time.

## 5. Technical stack

* **Backend:** Google Apps Script (V8), `SpreadsheetApp` only. No external requests, no
  Drive access.
* **Frontend:** HTML Service sidebar. Server data is escaped with the file-local
  `escapeHtml` helper before insertion into the DOM.
* **Scopes:** `spreadsheets.currentonly`, `script.container.ui`. Nothing else is requested.
