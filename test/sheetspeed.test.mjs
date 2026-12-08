// Unit tests for SheetSpeed's core behaviour, run against the gas-mock Apps Script runtime.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const SMALL = { name: 'Team budget', sheets: { Data: [['Item', 'Amount'], ['Rent', 1200], ['Food', 300]] } };

const newRuntime = (spreadsheet = SMALL, options = {}) => createAddonRuntime(SRC, { spreadsheet, ...options });
const audit = rt => rt.callFromClient('performFullAudit').audit;
const issueTypes = result => result.issues.map(issue => `${issue.type}:${issue.severity}`);
const column = (formula, rows) => Array.from({ length: rows }, () => [formula]);
/** Grows a sheet's grid (the mock keeps empty cells free, like Sheets keeps them in the 10M limit). */
const growRows = (rt, sheet, rows) => rt.eval(`SpreadsheetApp.getActive().getSheetByName(${JSON.stringify(sheet)}).insertRowsAfter(1000, ${rows - 1000})`);

test('the menu works in AuthMode.NONE and offers honest Apps Script tips instead of a fake script analysis', () => {
  const rt = newRuntime();
  rt.open('NONE');
  assert.deepEqual(rt.menuItems().map(item => item.functionName), ['openSidebar', 'quickPerformanceAudit', 'analyzeFormulas', 'showScriptTips', 'generatePerformanceReport']);
  rt.call('openSidebar');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().file], ['sidebar', 'Sidebar']);
});

test('the audit returns plain data the sidebar can receive, with the time in the spreadsheet time zone', () => {
  const rt = newRuntime(SMALL, { timeZone: 'Asia/Tokyo' });
  const result = rt.callFromClient('performFullAudit');
  assert.notEqual(result, null, 'google.script.run would deliver null if the audit contained a Date');
  assert.deepEqual(rt.state.clientProblems, []);
  assert.match(result.audit.generatedAt, /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/);
  assert.equal(result.audit.generatedAt, rt.eval(`Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm')`));
  assert.deepEqual(result.audit.summary, { totalIssues: 0, criticalIssues: 0, warningIssues: 0, infoIssues: 0, performanceScore: 100, totalCells: 26000, cellLimit: 10000000 });
  assert.deepEqual(result.audit.sheets[0], {
    name: 'Data', hidden: false, lastRow: 3, lastColumn: 2, maxRows: 1000, maxColumns: 26,
    dataCells: 6, gridCells: 26000, unusedRows: 997, unusedColumns: 24, unusedCells: 25994, formulaCells: 0,
  });
});

test('volatile functions are counted per function, ignoring text in quotes and look-alike names', () => {
  const rt = newRuntime({ name: 'Calc', sheets: { Calc: [...column('=NOW()', 21), ['="NOW() is volatile"'], ['=RANDBETWEEN(1, 6)'], ['=KNOW(1)']] } });
  const warning = audit(rt);
  assert.deepEqual(issueTypes(warning), ['many_volatile_functions:warning']);
  assert.match(warning.issues[0].description, /22 volatile function calls \(NOW ×21, RANDBETWEEN ×1\)/);
  assert.equal(warning.summary.performanceScore, 95);

  const rt2 = newRuntime({ name: 'Calc', sheets: { Calc: column('=TODAY()+OFFSET(B1,0,0)', 26) } });
  const critical = audit(rt2);
  assert.deepEqual(issueTypes(critical), ['excessive_volatile_functions:critical']);
  assert.equal(critical.summary.performanceScore, 85);
  assert.deepEqual(critical.recommendations.map(rec => `${rec.type}:${rec.priority}`), ['reduce_volatile_functions:high']);
});

test('only formulas that really refer to their own cell are reported as circular references', () => {
  const rt = newRuntime({
    name: 'Refs',
    sheets: {
      Data: [
        ['=A10+1', '=B1*2', '=Other!C1', '=LOG10(100)'],
        ['=SUM(A1:A3)', "='Data'!B2+1", '=SUM(C:C)', '="D2"'],
        ['=SUM($A$4:$A$9)', '=SUM(B$1:B)', '=DEC2BIN(5)', '=ROW(3:3)'],
      ],
      Other: [['x']],
    },
  });
  const analysis = rt.callFromClient('getFormulaAnalysis');
  assert.deepEqual(analysis.formulas.selfReferences, ['Data!B1', 'Data!A2', 'Data!B2', 'Data!C2', 'Data!B3', 'Data!D3']);
  const [issue] = analysis.issues;
  assert.deepEqual([issue.type, issue.severity], ['potential_circular_references', 'critical']);
  assert.match(issue.description, /^6 formula\(s\) in "Data" refer to their own cell/);
  assert.equal(issue.location, 'Data!B1, A2, B2, C2, B3, ...');
});

test('the formula analysis counts exact-match lookups, imports and repeated ARRAYFORMULAs', () => {
  const rt = newRuntime({
    name: 'Lookups',
    sheets: {
      Mixed: [
        ['=VLOOKUP(Z1,B:C,2,FALSE)'],
        ['=VLOOKUP(Z1,B:C,2,0)'],
        ['=VLOOKUP(Z1,B:C,2,TRUE)'],
        ['=VLOOKUP(Z1,B:C,2)'],
        ['=IF(VLOOKUP(Z1,B:C,2,FALSE)="x",FALSE,TRUE)'],
        ['=HLOOKUP("k",A1:Z2,2,FALSE)'],
        ['=VLOOKUP("a,b",B:C,2,FALSE)'],
      ],
      Lookups: column('=VLOOKUP(Z1,Mixed!A:B,2,FALSE)', 101),
      Imports: column('=IMPORTRANGE("https://docs.google.com/spreadsheets/d/abc","A1:B2")', 6),
      Arrays: column('=ARRAYFORMULA(B1:B2*2)', 12),
    },
  });
  const analysis = rt.callFromClient('getFormulaAnalysis');
  assert.equal(analysis.formulas.formulaCells, 7 + 101 + 6 + 12);
  assert.equal(analysis.formulas.exactLookups, 5 + 101);
  assert.equal(analysis.formulas.importCalls, 6);
  assert.equal(analysis.formulas.arrayFormulas, 12);
  assert.deepEqual(issueTypes(analysis).sort(), ['excessive_array_formulas:info', 'excessive_importrange:warning', 'inefficient_lookups:warning']);
  assert.equal(analysis.issues.find(issue => issue.type === 'inefficient_lookups').sheet, 'Lookups', 'seven lookups are not reported');
  assert.ok(analysis.issues.every(issue => issue.category === 'formulas'));
  assert.deepEqual(analysis.formulas.selfReferences, [], 'VLOOKUP(Z1, B:C, ...) in column A is not circular');
});

test('empty rows and columns beyond the data are reported, with an automatic fix and a quick scan', () => {
  const rt = newRuntime({ name: 'Grid', sheets: { Big: column('x', 10), Small: [['a']] } });
  growRows(rt, 'Big', 20000);
  const result = audit(rt);
  const issue = result.issues.find(entry => entry.type === 'unused_cells');
  assert.equal(issue.sheet, 'Big');
  assert.match(issue.description, /19,990 empty rows below the data and 25 empty columns to the right \(519,990 unused cells\)/);
  const rec = result.recommendations.find(entry => entry.type === 'trim_unused_cells');
  assert.deepEqual([rec.autoFix, rec.sheet], [true, 'Big']);

  const scan = rt.callFromClient('performQuickScan');
  assert.deepEqual([scan.totalCells, scan.dataCells, scan.percentOfLimit], [520000 + 26000, 11, 5.5]);
  assert.deepEqual(scan.largestSheets.map(sheet => sheet.name), ['Big', 'Small']);
  assert.deepEqual(scan.sheetsWithUnusedCells, [{ name: 'Big', unusedCells: 519990 }]);
  assert.match(scan.verdict, /many unused cells/);
  assert.match(newRuntime().callFromClient('performQuickScan').verdict, /looks fine/);
});

test('the 10 million cell limit is checked across all sheets', () => {
  const rt = newRuntime({ name: 'Huge', sheets: { Data: [['a']] } });
  growRows(rt, 'Data', 250000); // 6.5 million cells
  const warning = audit(rt);
  const limit = warning.issues.find(issue => issue.type === 'cell_limit');
  assert.equal(limit.severity, 'warning');
  assert.match(limit.description, /6,500,000 of the 10,000,000 cells .* \(65%\)/);
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('Data').insertRowsAfter(250000, 80000)`); // 8.58 million
  assert.equal(audit(rt).issues.find(issue => issue.type === 'cell_limit').severity, 'critical');
});

test('large sheets are reported and sampled for the formula analysis', () => {
  const rt = newRuntime({ name: 'Large', sheets: { Log: column('=NOW()', 25) } });
  growRows(rt, 'Log', 20000);
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('Log').getRange(20000, 26).setValue('end')`);
  const result = audit(rt);
  assert.deepEqual(issueTypes(result), ['oversized_sheet:critical', 'many_volatile_functions:warning']);
  assert.match(result.issues[0].description, /520,000 cells of data/);
  assert.match(result.issues[1].description, /\(in the first 9,615 of 20,000 rows\)/);
  assert.deepEqual(result.formulas.sampledSheets, ['Log']);
});

test('the report is written in one sheet, can be regenerated and keeps sheet names as text', () => {
  const rt = newRuntime({ name: 'Report test', sheets: { '=Totals': column('=NOW()', 21), Notes: [['n']] } });
  const first = rt.callFromClient('createPerformanceReport');
  assert.match(first.message, /written to the "SheetSpeed Report" sheet \(score 95\/100, 1 issues\)/);
  const second = rt.callFromClient('createPerformanceReport');
  assert.equal(second.score, 95, 'the report sheet itself is not audited');
  assert.equal(rt.sheetNames().filter(name => name === 'SheetSpeed Report').length, 1);
  const rows = rt.values('SheetSpeed Report');
  assert.equal(rows[0][0], 'SheetSpeed Performance Report - Report test');
  assert.match(rows[1][0], /^Generated: \d{4}-\d{2}-\d{2} \d{2}:\d{2}$/);
  const issueRow = rows.find(row => row[1] === 'Many Volatile Functions');
  assert.deepEqual([issueRow[0], issueRow[2]], ['WARNING', '=Totals']);
  assert.ok(rows.some(row => row[2] === 'Reduce Volatile Functions' && /one cell and refer to that cell/.test(row[4])));
  const sizes = rows.slice(rows.findIndex(row => row[0] === 'Sheet Sizes:') + 2).map(row => row[0]);
  assert.deepEqual(sizes, ['=Totals', 'Notes']);
  assert.deepEqual(rt.formulas('SheetSpeed Report'), [], 'nothing in the report is turned into a formula');
  assert.equal(rt.eval('SpreadsheetApp.getActiveSheet().getName()'), 'SheetSpeed Report');
});

test('automatic fixes trim empty rows and columns in one go and clear formatting outside the data', () => {
  const rt = newRuntime({ name: 'Fix', sheets: { Big: [['Item', 'Qty', 'Price'], ...column('x', 9).map(r => [r[0], 1, 2])], Blank: [] } });
  growRows(rt, 'Big', 20000);
  rt.eval(`(function () {
    var ss = SpreadsheetApp.getActive();
    ss.getSheetByName('Big').getRange('Z500').setBackground('#ff0000');
    ss.getSheetByName('Big').setFrozenRows(1);
    ss.getSheetByName('Blank').setFrozenRows(2);
  })()`);
  const before = rt.values('Big');
  const result = rt.callFromClient('optimizeSheet', { sheetName: 'Big', optimizations: ['clear_formatting', 'trim_rows', 'trim_columns'] });
  assert.equal(result.message, 'Optimized "Big".');
  // (20,000 - 10) rows x 26 columns below the data + 10 rows x 23 columns to its right
  assert.deepEqual(result.details, ['Cleared formatting from 519,970 cells outside the data', 'Deleted 19,990 empty rows', 'Deleted 23 empty columns']);
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Big').getMaxRows()`), 10);
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Big').getMaxColumns()`), 3);
  assert.deepEqual(rt.values('Big'), before, 'the data is unchanged');
  rt.callFromClient('optimizeSheet', { sheetName: 'Blank', optimizations: ['trim_rows'] });
  assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Blank').getMaxRows()`), 2, 'frozen rows are kept');
  assert.equal(rt.callFromClient('optimizeSheet', { sheetName: 'Blank', optimizations: ['trim_rows'] }).message, 'Nothing to change in "Blank".');
  assert.throws(() => rt.callFromClient('optimizeSheet', { sheetName: 'Big', optimizations: [] }), /Choose at least one fix/);
  assert.throws(() => rt.callFromClient('optimizeSheet', { sheetName: 'Big', optimizations: ['delete_everything'] }), /Choose at least one fix/);
  assert.throws(() => rt.callFromClient('optimizeSheet', { sheetName: 'Missing', optimizations: ['trim_rows'] }), /Sheet not found/);
});

test('recommendations are merged per type and list every sheet they apply to', () => {
  const rt = newRuntime({ name: 'Merge', sheets: { North: column('=NOW()', 21), South: column('=RAND()', 21) } });
  const result = audit(rt);
  assert.deepEqual(issueTypes(result), ['many_volatile_functions:warning', 'many_volatile_functions:warning']);
  assert.equal(result.recommendations.length, 1);
  assert.deepEqual(result.recommendations[0].sheets, ['North', 'South']);
  assert.equal(result.recommendations[0].sheet, 'North, South');
});

test('the menu items show real results in a dialog', () => {
  const rt = newRuntime({ name: 'Menu', sheets: { Data: [['=A1*2', 5]] } }); // refers to itself
  rt.call('quickPerformanceAudit');
  assert.equal(rt.state.alerts.at(-1).title, 'Performance Audit');
  assert.match(rt.state.alerts.at(-1).prompt, /Critical: 1[\s\S]*Overall Score: 85\/100[\s\S]*Cells used: 26,000 of 10,000,000/);
  rt.call('analyzeFormulas');
  assert.equal(rt.state.alerts.at(-1).title, 'Formula Analysis');
  assert.match(rt.state.alerts.at(-1).prompt, /Formulas: 1\n[\s\S]*refer to their own cell: 1 \(Data!A1\)[\s\S]*\[CRITICAL\]/);
  rt.call('generatePerformanceReport');
  assert.equal(rt.state.alerts.at(-1).title, 'Success');
  assert.ok(rt.sheetNames().includes('SheetSpeed Report'));
});
