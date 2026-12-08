// Tests for the owner's August 2026 features merged into SheetSpeed (the Quick Scan of the active
// sheet, the reusable report sheet, the tips menu item) and for the guard that keeps SheetSpeed from
// clearing a sheet it did not write.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const newRuntime = (sheets, options = {}) => createAddonRuntime(SRC, { spreadsheet: { name: 'Budget', sheets }, ...options });
const column = (formula, rows) => Array.from({ length: rows }, () => [formula]);

test('the Quick Scan reports the sizes of the spreadsheet and real measurements of the active sheet', () => {
  const rt = newRuntime({
    Data: [['Item', 'Amount'], ['Rent', 1200], ['Food', 300]],
    Calc: [['=NOW()', '=A1*2', '=IMPORTRANGE("x", "A1")', '=VLOOKUP(1, A1:B2, 2, FALSE)'], ['=A2+1', '', '', '']],
  });
  rt.eval(`SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName('Calc'))`);
  const scan = rt.callFromClient('performQuickScan');
  assert.equal(scan.success, true);
  assert.equal(scan.totalSheets, 2);
  assert.equal(scan.totalCells, 52000);
  assert.deepEqual(scan.activeSheet, {
    name: 'Calc', isReport: false, lastRow: 2, lastColumn: 4, dataCells: 8, gridCells: 26000, unusedCells: 25992,
    formulaCells: 5, volatileCalls: 1, importCalls: 1, arrayFormulas: 0, exactLookups: 1, selfReferences: 1,
    sampled: false, scannedRows: 2, summary: { critical: 1, warning: 0, info: 0 },
    issues: [{ severity: 'critical', description: scan.activeSheet.issues[0].description }],
  });
  assert.match(scan.activeSheet.issues[0].description, /1 formula\(s\) in "Calc" refer to their own cell/);
  rt.eval(`SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName('Data'))`);
  const clean = rt.callFromClient('performQuickScan').activeSheet;
  assert.deepEqual([clean.name, clean.formulaCells, clean.summary], ['Data', 0, { critical: 0, warning: 0, info: 0 }]);
});

test('the menu item "Apps Script Tips" shows general advice and says it is not an analysis of the script', () => {
  const rt = newRuntime({ Data: [['x']] });
  rt.call('showScriptTips');
  const alert = rt.state.alerts.at(-1);
  assert.equal(alert.title, 'Apps Script Tips');
  assert.match(alert.prompt, /not an analysis of it/);
  assert.match(alert.prompt, /Batch operations in Apps Script/);
  assert.doesNotMatch(alert.prompt, /Formula|volatile/i, 'only the script tips are listed');
});

test('a report SheetSpeed wrote is replaced and is not audited; a sheet of the user with the same name is never cleared', () => {
  const rt = newRuntime({ Data: [['x', '=NOW()']], 'SheetSpeed Report': [['My budget notes'], ['do not delete'], [42]] });
  const before = rt.values('SheetSpeed Report');
  const first = rt.callFromClient('createPerformanceReport');
  assert.equal(first.sheetName, 'SheetSpeed Report (2)', 'the report goes to the next free name');
  assert.match(first.message, /"SheetSpeed Report \(2\)"/);
  assert.deepEqual(rt.values('SheetSpeed Report'), before, 'the user sheet is untouched');
  assert.match(rt.values('SheetSpeed Report (2)')[0][0], /^SheetSpeed Performance Report - Budget$/);
  // The user's sheet is part of the audit (it is not one of SheetSpeed's reports); the report is not.
  const audit = rt.callFromClient('performFullAudit').audit;
  assert.deepEqual(audit.sheets.map(sheet => sheet.name), ['Data', 'SheetSpeed Report']);
  const again = rt.callFromClient('createPerformanceReport');
  assert.equal(again.sheetName, 'SheetSpeed Report (2)', 'its own report is reused');
  assert.equal(rt.sheetNames().filter(name => name.startsWith('SheetSpeed Report')).length, 2);
  assert.deepEqual(rt.values('SheetSpeed Report'), before);
});

test('a report at the plain name is reused only when its first cell is the SheetSpeed title', () => {
  const rt = newRuntime({ Data: [['x']] });
  assert.equal(rt.callFromClient('createPerformanceReport').sheetName, 'SheetSpeed Report');
  assert.equal(rt.callFromClient('createPerformanceReport').sheetName, 'SheetSpeed Report');
  assert.equal(rt.sheetNames().filter(name => name.startsWith('SheetSpeed Report')).length, 1);
  // Someone types over the title: it is now the user's sheet and must be kept.
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('SheetSpeed Report').getRange(1, 1).setValue('Quarterly numbers')`);
  const kept = rt.values('SheetSpeed Report');
  assert.equal(rt.callFromClient('createPerformanceReport').sheetName, 'SheetSpeed Report (2)');
  assert.deepEqual(rt.values('SheetSpeed Report'), kept);
});

test('the report title is text even when the spreadsheet name starts with = or +', () => {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: '=1+1', sheets: { Data: [['x']] } } });
  rt.callFromClient('createPerformanceReport');
  assert.deepEqual(rt.formulas('SheetSpeed Report'), []);
  assert.equal(rt.values('SheetSpeed Report')[0][0], 'SheetSpeed Performance Report - =1+1');
});
