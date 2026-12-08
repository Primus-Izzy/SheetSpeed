# SheetSpeed

**Find what makes a Google Sheets spreadsheet slow, and fix the common causes.**

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) · Repository: <https://github.com/Primus-Izzy/SheetSpeed> · Website: <https://primus-izzy.github.io/SheetSpeed/>

SheetSpeed is a Google Sheets editor add-on that audits the current spreadsheet for performance
problems (size, empty grid, volatile and external formulas, lookups, circular references, formatting
and structure), scores it, explains each issue with concrete steps, writes a report sheet, and can
trim the empty rows and columns that weigh a sheet down.

## Features

- **Complete audit** with a performance score (100 minus 15 per critical issue, 5 per warning and 1
  per info) and issues sorted by severity. Checks:
  - Size: data area over 200,000 cells (warning) or 500,000 (critical); more than 100,000 empty
    cells below and to the right of the data; use of Google's **10 million cell limit** (warning above
    50 %, critical above 80 %).
  - Formulas: volatile functions `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `INDIRECT`, `OFFSET` (more
    than 20 calls: warning, more than 50: critical); `IMPORTRANGE`, `IMPORTXML`, `IMPORTHTML`,
    `IMPORTDATA`, `IMPORTFEED` (more than 5); exact-match `VLOOKUP`/`HLOOKUP` (more than 100);
    `ARRAYFORMULA` repeated in many cells; more than 50,000 formulas; formulas that refer to their own
    cell (circular references, always critical, with the cells listed).
  - Formatting and structure: more than 10 conditional formatting rules, more than 20 protected
    ranges, many data validation rules, more than 20 sheets, more than 50 named ranges.
- **Quick Scan**: an instant size check of the whole spreadsheet (cells used against the limit,
  largest sheets, sheets with many unused cells) plus measurements of the **active sheet**: its data
  range, unused cells, formula, volatile, import and `ARRAYFORMULA` counts and the issues the audit
  would report for it.
- **Formula Analyzer**: formula counts, volatile calls per function, imports, exact-match lookups,
  `ARRAYFORMULA` cells and self-referencing cells for the whole spreadsheet.
- **Recommendations** merged per problem, listing the sheets they apply to, each with steps.
- **Automatic fixes** (Fixes tab): delete the empty rows below and the empty columns to the right of
  the data of a chosen sheet, and clear formatting outside the data, after a confirmation that says
  exactly what will change.
- **Performance report**: a "SheetSpeed Report" sheet with the score, every issue, the
  recommendations with their steps, and a table of sheet sizes and formula counts. Running it again
  replaces SheetSpeed's previous report. A sheet of yours that happens to have the same name is never
  cleared: the report is then written to "SheetSpeed Report (2)".
- **Tips** for formulas, data, formatting, external data and Apps Script. The menu item **Apps Script
  Tips** shows the Apps Script advice; it is general advice, not an analysis of your script, because
  an add-on cannot read a spreadsheet's script.

Formulas are read up to 250,000 cells per sheet; larger sheets are checked from the top and the
results say so.

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without tools**

1. Create a Google Sheets spreadsheet (or open the one you want to check) and open **Extensions ›
   Apps Script**.
2. Rename the project to *SheetSpeed* (a bound script's menu is named after the project).
3. Copy [`src/Code.gs`](src/Code.gs) into `Code.gs`, and create an HTML file named `Sidebar` (**+ ›
   HTML**) with the contents of [`src/Sidebar.html`](src/Sidebar.html).
4. Open **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, and replace
   the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. Save, reload the spreadsheet and open **Extensions › SheetSpeed**. Google asks you to authorize
   the script the first time you use it.

**(b) With clasp**

```bash
npm install
npm run deploy -- login    # sign in to Google once per computer
npm run deploy -- setup    # creates the Apps Script project and .clasp.json
npm run deploy -- push     # uploads src/
```

Then, in the Apps Script editor (`npm run deploy -- open`), choose **Deploy › Test deployments ›
Install** and open a spreadsheet to try the add-on. (Turn on the Apps Script API at
<https://script.google.com/home/usersettings> before the first `setup`.)

## Usage

1. Open **Extensions › SheetSpeed › Open SheetSpeed**.
2. Click **Run Complete Audit**. The score, the number of critical, warning and info issues and the
   cells used appear at the top.
3. Open the **Issues** tab for each problem, its impact and its location (for circular references,
   the cells).
4. Open the **Fixes** tab for the recommendations and their steps. To trim a sheet, pick it in
   **Automatic Fixes**, choose what to delete or clear, and click **Apply Selected Fixes**. SheetSpeed
   asks for confirmation and runs the audit again afterwards.
5. **Quick Scan** checks sizes and the active sheet's formulas; **Analyze Formulas Only** shows the formula results and lists
   the formula issues in the Issues tab.
6. **Generate Report** (or **Extensions › SheetSpeed › Performance Report**) writes the "SheetSpeed
   Report" sheet.
7. From the menu, **Quick Performance Audit**, **Formula Analyzer** and **Apps Script Tips** show
   their results in a dialog without opening the sidebar.

Automatic fixes delete rows and columns, including any formatting and data validation in them. You can
restore an earlier version from **File › Version history** if needed.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Read the structure, formulas, formatting rules and sizes of the spreadsheet you audit, write the report sheet, and apply the fixes you confirm, only in that spreadsheet. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the Extensions › SheetSpeed menu, the sidebar and the result dialogs. |

## Privacy

- SheetSpeed only works on the spreadsheet it is opened in. It stores nothing except the report sheet
  you ask for; audit results stay in the sidebar.
- It does not call any external service, does not read your email address and does not collect
  analytics. All data stays in your Google account.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # the sidebar in headless Chromium (first run: npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` – the add-on: `Code.gs` (server), `Sidebar.html` (sidebar), `appsscript.json`.
- `test/` – unit tests (`sheetspeed.test.mjs`, and `sheetspeed-owner.test.mjs` for the active-sheet
  Quick Scan, the report guard and the tips) plus the generic static and smoke tests.
- `test-ui/` – browser tests, including a step-by-step run of the main flows.
- `tools/` – the Apps Script mock runtime, static checker, browser harness and clasp helper.

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for the changes.

## Contributing

Issues and pull requests are welcome on GitHub: <https://github.com/Primus-Izzy/SheetSpeed>.
Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT – see [LICENSE](LICENSE).
