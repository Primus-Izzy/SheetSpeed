/**
 * SheetSpeed - Performance Optimization Tool for Google Sheets
 * Analyzes spreadsheets for performance bottlenecks and provides optimization recommendations
 * Author: Isreal Oyarinde
 */

const REPORT_SHEET_NAME = 'SheetSpeed Report';
/** First cell of every report SheetSpeed writes; a sheet without it is never cleared or overwritten. */
const REPORT_TITLE_PREFIX = 'SheetSpeed Performance Report - ';
/** Google Sheets allows at most 10 million cells per spreadsheet (all sheets, empty cells included). */
const CELL_LIMIT = 10000000;
/** Cells read per sheet by the formula analysis; larger sheets are sampled from the top. */
const FORMULA_SCAN_LIMIT = 250000;
const VOLATILE_FUNCTIONS = ['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'INDIRECT', 'OFFSET'];
const IMPORT_FUNCTIONS = ['IMPORTRANGE', 'IMPORTXML', 'IMPORTHTML', 'IMPORTDATA', 'IMPORTFEED'];
const SEVERITY_ORDER = { critical: 3, warning: 2, info: 1 };
const PRIORITY_ORDER = { high: 3, medium: 2, low: 1 };
/** Compiled function-call patterns, built on first use. */
const CALL_PATTERNS = {};

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('Open SheetSpeed', 'openSidebar')
    .addSeparator()
    .addItem('Quick Performance Audit', 'quickPerformanceAudit')
    .addItem('Formula Analyzer', 'analyzeFormulas')
    .addItem('Apps Script Tips', 'showScriptTips')
    .addSeparator()
    .addItem('Performance Report', 'generatePerformanceReport')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('SheetSpeed - Performance Optimizer');
  SpreadsheetApp.getUi().showSidebar(html);
}

// ---------------------------------------------------------------------------
// Menu items
// ---------------------------------------------------------------------------

function quickPerformanceAudit() {
  const ui = SpreadsheetApp.getUi();
  try {
    const summary = runAudit_().summary;
    const message = 'Performance Audit Complete!\n\n' +
      'Issues Found: ' + summary.totalIssues + '\n' +
      'Critical: ' + summary.criticalIssues + '\n' +
      'Warning: ' + summary.warningIssues + '\n' +
      'Info: ' + summary.infoIssues + '\n\n' +
      'Overall Score: ' + summary.performanceScore + '/100\n' +
      'Cells used: ' + formatNumber_(summary.totalCells) + ' of ' + formatNumber_(CELL_LIMIT) + '\n\n' +
      'Open SheetSpeed for detailed recommendations.';
    ui.alert('Performance Audit', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('Error', 'Failed to perform audit: ' + errorMessage_(error), ui.ButtonSet.OK);
  }
}

function analyzeFormulas() {
  const ui = SpreadsheetApp.getUi();
  try {
    const analysis = getFormulaAnalysis();
    const stats = analysis.formulas;
    const lines = [
      'Formulas: ' + formatNumber_(stats.formulaCells) + (stats.sampledSheets.length ? ' (large sheets were sampled: ' + stats.sampledSheets.join(', ') + ')' : ''),
      'Volatile function calls: ' + formatNumber_(stats.volatileCalls) + describeCounts_(stats.volatile),
      'External imports (IMPORTRANGE, IMPORTXML, ...): ' + formatNumber_(stats.importCalls),
      'Exact-match VLOOKUP/HLOOKUP: ' + formatNumber_(stats.exactLookups),
      'Formulas that refer to their own cell: ' + formatNumber_(stats.selfReferences.length) +
        (stats.selfReferences.length ? ' (' + stats.selfReferences.slice(0, 5).join(', ') + ')' : '')
    ];
    const issueLines = analysis.issues.map(issue => '• [' + issue.severity.toUpperCase() + '] ' + issue.description);
    const message = 'Formula Analysis Complete!\n\n' + lines.join('\n') + '\n\n' +
      (issueLines.length ? 'Formula-related issues:\n' + issueLines.join('\n') : 'No formula-related issues found.') +
      '\n\nOpen SheetSpeed for detailed recommendations.';
    ui.alert('Formula Analysis', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('Error', 'Failed to analyze formulas: ' + errorMessage_(error), ui.ButtonSet.OK);
  }
}

/**
 * Menu: general Apps Script performance advice. An add-on cannot read the Apps Script code of a
 * spreadsheet, so this is a fixed list of tips (the same ones as the Tips tab), not an analysis.
 */
function showScriptTips() {
  const ui = SpreadsheetApp.getUi();
  const tips = getPerformanceTips().tips.filter(tip => tip.category === 'Scripts');
  const message = 'General advice for Apps Script code. SheetSpeed cannot read your script, so this is not an analysis of it.\n\n' +
    tips.map(tip => '• ' + tip.title + '\n  ' + tip.description).join('\n\n') +
    '\n\nOpen SheetSpeed and the Tips tab for more.';
  ui.alert('Apps Script Tips', message, ui.ButtonSet.OK);
}

function generatePerformanceReport() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = createPerformanceReport();
    ui.alert('Success', result.message, ui.ButtonSet.OK);
  } catch (error) {
    console.error('Error generating report:', error);
    ui.alert('Error', 'Failed to generate report: ' + errorMessage_(error), ui.ButtonSet.OK);
  }
}

// ---------------------------------------------------------------------------
// Audit
// ---------------------------------------------------------------------------

/**
 * Full audit for the sidebar. Plain data only (google.script.run cannot return Dates).
 */
function performFullAudit() {
  return { success: true, audit: runAudit_() };
}

function runAudit_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const allSheets = spreadsheet.getSheets();
  const sheets = allSheets.filter(sheet => !isReportSheet_(sheet));
  const audit = {
    generatedAt: Utilities.formatDate(new Date(), spreadsheet.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm'),
    spreadsheetName: spreadsheet.getName(),
    totalSheets: sheets.length,
    sheets: [],
    formulas: emptyFormulaTotals_(),
    issues: [],
    recommendations: [],
    summary: {
      totalIssues: 0,
      criticalIssues: 0,
      warningIssues: 0,
      infoIssues: 0,
      performanceScore: 100,
      totalCells: 0,
      cellLimit: CELL_LIMIT
    }
  };

  // Analyze each sheet
  sheets.forEach(sheet => {
    const sheetAudit = analyzeSheet_(sheet);
    audit.sheets.push(sheetAudit.stats);
    addFormulaTotals_(audit.formulas, sheetAudit.formulaStats);
    audit.issues = audit.issues.concat(sheetAudit.issues);
    audit.recommendations = audit.recommendations.concat(sheetAudit.recommendations);
  });

  // Analyze spreadsheet-level issues (the cell limit counts every sheet, including the report)
  audit.summary.totalCells = allSheets.reduce((total, sheet) => total + sheet.getMaxRows() * sheet.getMaxColumns(), 0);
  const spreadsheetAudit = analyzeSpreadsheet_(spreadsheet, audit.summary.totalCells);
  audit.issues = audit.issues.concat(spreadsheetAudit.issues);
  audit.recommendations = audit.recommendations.concat(spreadsheetAudit.recommendations);

  audit.issues.sort((a, b) => SEVERITY_ORDER[b.severity] - SEVERITY_ORDER[a.severity]);
  audit.recommendations = mergeRecommendations_(audit.recommendations);
  summarize_(audit.summary, audit.issues);
  return audit;
}

/** Counts issues and computes the score: 100 minus 15 per critical, 5 per warning, 1 per info issue. */
function summarize_(summary, issues) {
  issues.forEach(issue => {
    summary.totalIssues++;
    if (issue.severity === 'critical') summary.criticalIssues++;
    else if (issue.severity === 'warning') summary.warningIssues++;
    else if (issue.severity === 'info') summary.infoIssues++;
  });
  const penalty = summary.criticalIssues * 15 + summary.warningIssues * 5 + summary.infoIssues;
  summary.performanceScore = Math.max(0, 100 - penalty);
}

/** One recommendation per type, listing every sheet it applies to, highest priority first. */
function mergeRecommendations_(recommendations) {
  const byType = {};
  const merged = [];
  recommendations.forEach(rec => {
    const existing = byType[rec.type];
    if (existing) {
      if (existing.sheets.indexOf(rec.sheet) < 0) existing.sheets.push(rec.sheet);
      return;
    }
    const copy = Object.assign({}, rec, { sheets: [rec.sheet] });
    byType[rec.type] = copy;
    merged.push(copy);
  });
  merged.forEach(rec => {
    rec.sheet = rec.sheets.join(', ');
  });
  return merged.sort((a, b) => PRIORITY_ORDER[b.priority] - PRIORITY_ORDER[a.priority]);
}

function analyzeSheet_(sheet) {
  const issues = [];
  const recommendations = [];
  const sheetName = sheet.getName();

  // Basic sheet metrics: the data area and the whole grid (empty cells count towards the limit)
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const maxRows = sheet.getMaxRows();
  const maxColumns = sheet.getMaxColumns();
  const totalCells = lastRow * lastColumn;
  const gridCells = maxRows * maxColumns;
  const stats = {
    name: sheetName,
    hidden: sheet.isSheetHidden(),
    lastRow: lastRow,
    lastColumn: lastColumn,
    maxRows: maxRows,
    maxColumns: maxColumns,
    dataCells: totalCells,
    gridCells: gridCells,
    unusedRows: maxRows - Math.max(lastRow, 1),
    unusedColumns: maxColumns - Math.max(lastColumn, 1),
    unusedCells: gridCells - totalCells,
    formulaCells: 0
  };
  const dataLocation = lastRow && lastColumn ? sheetName + '!A1:' + columnLetter_(lastColumn) + lastRow : sheetName;

  // Check for oversized sheets
  if (totalCells > 500000) {
    issues.push({
      type: 'oversized_sheet',
      category: 'size',
      severity: 'critical',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(totalCells) + ' cells of data, which may cause performance issues',
      impact: 'High - Large sheets slow down the entire spreadsheet',
      location: dataLocation
    });
    recommendations.push({
      type: 'reduce_sheet_size',
      priority: 'high',
      sheet: sheetName,
      title: 'Reduce Sheet Size',
      description: 'Consider splitting large sheets or removing unnecessary data',
      steps: [
        'Split large datasets into multiple sheets or spreadsheets',
        'Archive old data to separate spreadsheets',
        'Use filters or QUERY instead of copying data',
        'Delete columns that are no longer needed'
      ]
    });
  } else if (totalCells > 200000) {
    issues.push({
      type: 'large_sheet',
      category: 'size',
      severity: 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(totalCells) + ' cells of data, which may impact performance',
      impact: 'Medium - May cause slower loading times',
      location: dataLocation
    });
  }

  // Empty rows and columns beyond the data still count towards the 10 million cell limit
  if (stats.unusedCells > 100000 && stats.unusedCells > totalCells) {
    issues.push({
      type: 'unused_cells',
      category: 'size',
      severity: 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(stats.unusedRows) + ' empty rows below the data and ' +
        formatNumber_(stats.unusedColumns) + ' empty columns to the right (' + formatNumber_(stats.unusedCells) + ' unused cells)',
      impact: 'Medium - Empty cells count towards the 10 million cell limit and make the sheet heavier',
      location: sheetName
    });
    recommendations.push({
      type: 'trim_unused_cells',
      priority: 'medium',
      sheet: sheetName,
      title: 'Delete Unused Rows and Columns',
      description: 'Delete the empty rows below and the empty columns to the right of your data',
      steps: [
        'Open the Fixes tab in SheetSpeed and use "Trim empty rows and columns", or',
        'Select the empty rows below your data, right-click and choose Delete rows',
        'Do the same for empty columns to the right of your data'
      ],
      autoFix: true
    });
  }

  // Analyze formulas (large sheets are sampled from the top)
  const formulaAudit = analyzeSheetFormulas_(sheet, lastRow, lastColumn);
  stats.formulaCells = formulaAudit.stats.formulaCells;
  issues.push.apply(issues, formulaAudit.issues);
  recommendations.push.apply(recommendations, formulaAudit.recommendations);

  // Check conditional formatting
  const conditionalFormatRules = sheet.getConditionalFormatRules();
  if (conditionalFormatRules.length > 10) {
    issues.push({
      type: 'excessive_conditional_formatting',
      category: 'formatting',
      severity: 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + conditionalFormatRules.length + ' conditional formatting rules',
      impact: 'Medium - Too many rules can slow down rendering',
      location: sheetName
    });
    recommendations.push({
      type: 'optimize_conditional_formatting',
      priority: 'medium',
      sheet: sheetName,
      title: 'Optimize Conditional Formatting',
      description: 'Reduce the number of conditional formatting rules',
      steps: [
        'Combine similar formatting rules',
        'Remove unused conditional formatting',
        'Apply rules to the data range only, not whole columns',
        'Use simpler conditions where possible'
      ]
    });
  }

  // Check for protected ranges (can slow down editing)
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
  if (protections.length > 20) {
    issues.push({
      type: 'excessive_protections',
      category: 'structure',
      severity: 'info',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + protections.length + ' protected ranges',
      impact: 'Low - Many protections can slow down editing',
      location: sheetName
    });
  }

  // Check for data validation rules (first 1,000 rows and 26 columns)
  if (lastRow > 0 && lastColumn > 0) {
    const validationRules = sheet.getRange(1, 1, Math.min(lastRow, 1000), Math.min(lastColumn, 26)).getDataValidations();
    let validationCount = 0;
    validationRules.forEach(row => row.forEach(rule => {
      if (rule) validationCount++;
    }));
    if (validationCount > 100) {
      issues.push({
        type: 'excessive_data_validation',
        category: 'structure',
        severity: 'info',
        sheet: sheetName,
        description: 'Sheet "' + sheetName + '" has extensive data validation rules (' + formatNumber_(validationCount) + ' cells checked have one)',
        impact: 'Low - Many validation rules can slow down data entry',
        location: sheetName
      });
    }
  }

  return { stats: stats, issues: issues, recommendations: recommendations, formulaStats: formulaAudit.stats };
}

// ---------------------------------------------------------------------------
// Formula analysis
// ---------------------------------------------------------------------------

/**
 * Formula analysis of every sheet, for the sidebar and the Formula Analyzer menu item.
 */
function getFormulaAnalysis() {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets().filter(sheet => !isReportSheet_(sheet));
  const totals = emptyFormulaTotals_();
  let issues = [];
  let recommendations = [];
  sheets.forEach(sheet => {
    const result = analyzeSheetFormulas_(sheet, sheet.getLastRow(), sheet.getLastColumn());
    addFormulaTotals_(totals, result.stats);
    issues = issues.concat(result.issues);
    recommendations = recommendations.concat(result.recommendations);
  });
  issues.sort((a, b) => SEVERITY_ORDER[b.severity] - SEVERITY_ORDER[a.severity]);
  return { success: true, formulas: totals, issues: issues, recommendations: mergeRecommendations_(recommendations) };
}

function analyzeSheetFormulas_(sheet, lastRow, lastColumn) {
  const issues = [];
  const recommendations = [];
  const sheetName = sheet.getName();
  const stats = {
    sheet: sheetName,
    formulaCells: 0,
    scannedRows: 0,
    totalRows: lastRow,
    sampled: false,
    volatile: {},
    volatileCalls: 0,
    importCalls: 0,
    exactLookups: 0,
    arrayFormulas: 0,
    selfReferences: []
  };
  if (!lastRow || !lastColumn) {
    return { stats: stats, issues: issues, recommendations: recommendations };
  }

  stats.scannedRows = Math.min(lastRow, Math.max(1, Math.floor(FORMULA_SCAN_LIMIT / lastColumn)));
  stats.sampled = stats.scannedRows < lastRow;
  const formulas = sheet.getRange(1, 1, stats.scannedRows, lastColumn).getFormulas();
  const sheetKey = sheetName.toUpperCase();
  formulas.forEach((row, rowIndex) => {
    row.forEach((formula, colIndex) => {
      if (!formula) return;
      stats.formulaCells++;
      const text = stripStrings_(String(formula).toUpperCase());
      VOLATILE_FUNCTIONS.forEach(fn => {
        const count = countCalls_(text, fn);
        if (count) {
          stats.volatile[fn] = (stats.volatile[fn] || 0) + count;
          stats.volatileCalls += count;
        }
      });
      IMPORT_FUNCTIONS.forEach(fn => {
        stats.importCalls += countCalls_(text, fn);
      });
      stats.exactLookups += countExactLookups_(text);
      if (countCalls_(text, 'ARRAYFORMULA')) stats.arrayFormulas++;
      if (refersToOwnCell_(text, sheetKey, rowIndex + 1, colIndex + 1)) {
        stats.selfReferences.push(columnLetter_(colIndex + 1) + (rowIndex + 1));
      }
    });
  });

  const scope = stats.sampled ? ' (in the first ' + formatNumber_(stats.scannedRows) + ' of ' + formatNumber_(lastRow) + ' rows)' : '';

  // Report volatile function issues
  if (stats.volatileCalls > 20) {
    const critical = stats.volatileCalls > 50;
    issues.push({
      type: critical ? 'excessive_volatile_functions' : 'many_volatile_functions',
      category: 'formulas',
      severity: critical ? 'critical' : 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(stats.volatileCalls) + ' volatile function calls' + describeCounts_(stats.volatile) + scope,
      impact: critical ? 'High - Volatile functions recalculate on every change, slowing down the sheet' : 'Medium - May cause slower recalculation',
      location: sheetName
    });
    recommendations.push({
      type: 'reduce_volatile_functions',
      priority: critical ? 'high' : 'medium',
      sheet: sheetName,
      title: 'Reduce Volatile Functions',
      description: 'Replace volatile functions with static values or non-volatile alternatives',
      steps: [
        'Put NOW() or TODAY() in one cell and refer to that cell, or type a static date (Ctrl+;)',
        'Use INDEX instead of INDIRECT and OFFSET, for example A1:INDEX(A:A, 10)',
        'Copy random values and paste them as values instead of keeping RAND() in every cell',
        'Remove volatile formulas from cells that no longer need to update'
      ]
    });
  }

  // Report external import issues
  if (stats.importCalls > 5) {
    issues.push({
      type: 'excessive_importrange',
      category: 'formulas',
      severity: 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(stats.importCalls) + ' IMPORTRANGE/IMPORTXML/IMPORTHTML/IMPORTDATA/IMPORTFEED calls' + scope,
      impact: 'Medium - Every external import is fetched separately, which slows down loading',
      location: sheetName
    });
    recommendations.push({
      type: 'optimize_importrange',
      priority: 'medium',
      sheet: sheetName,
      title: 'Optimize External References',
      description: 'Consolidate or reduce external imports',
      steps: [
        'Import one larger range once and refer to it with INDEX or QUERY',
        'Use QUERY(IMPORTRANGE(...)) to filter data at the source',
        'Copy data that no longer changes and paste it as values',
        'Combine several imports from the same file into one'
      ]
    });
  }

  // Report exact-match lookup issues
  if (stats.exactLookups > 100) {
    issues.push({
      type: 'inefficient_lookups',
      category: 'formulas',
      severity: 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(stats.exactLookups) + ' exact-match VLOOKUP/HLOOKUP calls' + scope,
      impact: 'Medium - Each exact-match lookup scans its range, so thousands of them recalculate slowly',
      location: sheetName
    });
    recommendations.push({
      type: 'optimize_lookups',
      priority: 'medium',
      sheet: sheetName,
      title: 'Optimize Lookup Functions',
      description: 'Reduce the work done by many separate lookups',
      steps: [
        'Limit lookup ranges to your data instead of whole columns',
        'Use one ARRAYFORMULA or QUERY for a whole column instead of one lookup per row',
        'On large sorted data, use approximate match (TRUE), which is much faster',
        'Paste results that no longer change as values'
      ]
    });
  }

  // Report ARRAYFORMULA copied down many rows
  if (stats.arrayFormulas > Math.max(10, stats.scannedRows * 0.5)) {
    issues.push({
      type: 'excessive_array_formulas',
      category: 'formulas',
      severity: 'info',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ARRAYFORMULA in ' + formatNumber_(stats.arrayFormulas) + ' cells' + scope,
      impact: 'Low - One ARRAYFORMULA at the top of a column usually covers every row; repeating it in each row adds work',
      location: sheetName
    });
  }

  // Report formulas that refer to their own cell (circular references)
  if (stats.selfReferences.length > 0) {
    const examples = stats.selfReferences.slice(0, 5).join(', ') + (stats.selfReferences.length > 5 ? ', ...' : '');
    issues.push({
      type: 'potential_circular_references',
      category: 'formulas',
      severity: 'critical',
      sheet: sheetName,
      description: formatNumber_(stats.selfReferences.length) + ' formula(s) in "' + sheetName + '" refer to their own cell, which creates a circular reference',
      impact: 'High - Circular references cause calculation errors and slowdowns',
      location: sheetName + '!' + examples
    });
  }

  // Report very large numbers of formulas
  if (stats.formulaCells > 50000) {
    issues.push({
      type: 'many_formulas',
      category: 'formulas',
      severity: 'warning',
      sheet: sheetName,
      description: 'Sheet "' + sheetName + '" has ' + formatNumber_(stats.formulaCells) + ' formulas' + scope,
      impact: 'Medium - Every formula is recalculated when the data it depends on changes',
      location: sheetName
    });
  }

  return { stats: stats, issues: issues, recommendations: recommendations };
}

function emptyFormulaTotals_() {
  return { formulaCells: 0, volatileCalls: 0, volatile: {}, importCalls: 0, exactLookups: 0, arrayFormulas: 0, selfReferences: [], sampledSheets: [] };
}

function addFormulaTotals_(totals, stats) {
  totals.formulaCells += stats.formulaCells;
  totals.volatileCalls += stats.volatileCalls;
  totals.importCalls += stats.importCalls;
  totals.exactLookups += stats.exactLookups;
  totals.arrayFormulas += stats.arrayFormulas;
  Object.keys(stats.volatile).forEach(fn => {
    totals.volatile[fn] = (totals.volatile[fn] || 0) + stats.volatile[fn];
  });
  stats.selfReferences.forEach(cell => totals.selfReferences.push(stats.sheet + '!' + cell));
  if (stats.sampled) totals.sampledSheets.push(stats.sheet);
}

/** Removes string literals so text inside quotes is not mistaken for functions or references. */
function stripStrings_(formulaText) {
  return formulaText.replace(/"(?:[^"]|"")*"/g, '""');
}

/** Number of calls to a function, e.g. NOW( but not KNOW( or RANDBETWEEN( for RAND. */
function countCalls_(formulaText, functionName) {
  if (formulaText.indexOf(functionName) < 0) return 0;
  if (!CALL_PATTERNS[functionName]) {
    CALL_PATTERNS[functionName] = new RegExp('(^|[^A-Z0-9_.])' + functionName + '\\s*\\(', 'g');
  }
  const matches = formulaText.match(CALL_PATTERNS[functionName]);
  return matches ? matches.length : 0;
}

/** VLOOKUP/HLOOKUP calls whose fourth argument is FALSE or 0 (exact match). */
function countExactLookups_(formulaText) {
  const pattern = /(^|[^A-Z0-9_.])[VH]LOOKUP\s*\(/g;
  let count = 0;
  let match;
  while ((match = pattern.exec(formulaText)) !== null) {
    const args = callArguments_(formulaText, pattern.lastIndex - 1);
    if (args && args.length >= 4 && /^(FALSE|0)$/.test(args[3].trim())) count++;
  }
  return count;
}

/** The top-level arguments of the call whose "(" is at openIndex, or null if unbalanced. */
function callArguments_(text, openIndex) {
  const args = [];
  let depth = 0;
  let current = '';
  for (let i = openIndex + 1; i < text.length; i++) {
    const ch = text.charAt(i);
    if (ch === '(' || ch === '{') depth++;
    if (ch === ')' || ch === '}') {
      if (depth === 0) {
        args.push(current);
        return args;
      }
      depth--;
    }
    if ((ch === ',' || ch === ';') && depth === 0) {
      args.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  return null;
}

/**
 * True when a formula (upper-case, strings removed) refers to its own cell on its own sheet,
 * directly or through a range such as A1:A10 or A:A. Other sheets' references are ignored.
 */
function refersToOwnCell_(formulaText, sheetKey, row, column) {
  const pattern = /(?<![A-Z0-9_.$'!])(?:('(?:[^']|'')+'|[A-Z_][A-Z0-9_.]*)!)?(\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]*)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]+:\$?[0-9]+)(?![A-Z0-9_(!])/g;
  let match;
  while ((match = pattern.exec(formulaText)) !== null) {
    const prefix = match[1];
    if (prefix) {
      const name = prefix.charAt(0) === "'" ? prefix.slice(1, -1).replace(/''/g, "'") : prefix;
      if (name !== sheetKey) continue;
    }
    if (rangeContains_(match[2], row, column)) return true;
  }
  return false;
}

function rangeContains_(reference, row, column) {
  const parts = reference.replace(/\$/g, '').split(':');
  const start = parseCellReference_(parts[0]);
  const end = parts.length > 1 ? parseCellReference_(parts[1]) : start;
  const firstColumn = Math.min(start.column || 1, end.column || 1);
  const lastColumn = start.column && end.column ? Math.max(start.column, end.column) : Infinity;
  const firstRow = Math.min(start.row || 1, end.row || 1);
  const lastRow = start.row && end.row ? Math.max(start.row, end.row) : Infinity;
  return row >= firstRow && row <= lastRow && column >= firstColumn && column <= lastColumn;
}

/** "B12" -> { column: 2, row: 12 }; "B" -> { column: 2, row: 0 }; "12" -> { column: 0, row: 12 }. */
function parseCellReference_(text) {
  const match = /^([A-Z]*)([0-9]*)$/.exec(text);
  let column = 0;
  for (let i = 0; i < match[1].length; i++) {
    column = column * 26 + (match[1].charCodeAt(i) - 64);
  }
  return { column: column, row: match[2] ? Number(match[2]) : 0 };
}

// ---------------------------------------------------------------------------
// Spreadsheet-level checks
// ---------------------------------------------------------------------------

function analyzeSpreadsheet_(spreadsheet, totalCells) {
  const issues = [];
  const recommendations = [];
  const sheets = spreadsheet.getSheets();
  const namedRanges = spreadsheet.getNamedRanges();

  // Check the 10 million cell limit
  if (totalCells > CELL_LIMIT * 0.5) {
    const critical = totalCells > CELL_LIMIT * 0.8;
    issues.push({
      type: 'cell_limit',
      category: 'size',
      severity: critical ? 'critical' : 'warning',
      sheet: 'Spreadsheet',
      description: 'Spreadsheet uses ' + formatNumber_(totalCells) + ' of the ' + formatNumber_(CELL_LIMIT) + ' cells Google Sheets allows (' + Math.round(totalCells / CELL_LIMIT * 100) + '%)',
      impact: critical ? 'High - Close to the limit, new rows and imports will fail and the file is slow' : 'Medium - Large grids load and recalculate slowly',
      location: 'Spreadsheet level'
    });
    recommendations.push({
      type: 'reduce_cell_count',
      priority: critical ? 'high' : 'medium',
      sheet: 'Spreadsheet',
      title: 'Reduce the Number of Cells',
      description: 'Every cell of every sheet counts, including empty ones',
      steps: [
        'Delete empty rows and columns beyond your data (SheetSpeed Fixes tab)',
        'Delete sheets you no longer need',
        'Move old data to an archive spreadsheet'
      ],
      autoFix: true
    });
  }

  // Check total number of sheets
  if (sheets.length > 20) {
    issues.push({
      type: 'too_many_sheets',
      category: 'structure',
      severity: 'warning',
      sheet: 'Spreadsheet',
      description: 'Spreadsheet has ' + sheets.length + ' sheets',
      impact: 'Medium - Many sheets can slow down loading',
      location: 'Spreadsheet level'
    });
    recommendations.push({
      type: 'reduce_sheet_count',
      priority: 'medium',
      sheet: 'Spreadsheet',
      title: 'Reduce Number of Sheets',
      description: 'Consider consolidating or removing unnecessary sheets',
      steps: [
        'Delete empty or unused sheets',
        'Combine similar data into single sheets',
        'Archive old sheets to separate spreadsheets',
        'Use filters and pivot tables instead of separate summary sheets'
      ]
    });
  }

  // Check for too many named ranges
  if (namedRanges.length > 50) {
    issues.push({
      type: 'excessive_named_ranges',
      category: 'structure',
      severity: 'info',
      sheet: 'Spreadsheet',
      description: 'Spreadsheet has ' + namedRanges.length + ' named ranges',
      impact: 'Low - Too many named ranges can slow down formula autocomplete',
      location: 'Spreadsheet level'
    });
    recommendations.push({
      type: 'optimize_named_ranges',
      priority: 'low',
      sheet: 'Spreadsheet',
      title: 'Optimize Named Ranges',
      description: 'Clean up unused named ranges',
      steps: [
        'Delete unused named ranges (Data > Named ranges)',
        'Use descriptive but concise names',
        'Avoid overlapping named ranges'
      ]
    });
  }

  return { issues: issues, recommendations: recommendations };
}

// ---------------------------------------------------------------------------
// Quick scan
// ---------------------------------------------------------------------------

/**
 * A fast size check (no cell contents are read): cells used against the limit and the sheets
 * with the most empty rows and columns.
 */
function performQuickScan() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = spreadsheet.getSheets().map(sheet => {
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    const gridCells = sheet.getMaxRows() * sheet.getMaxColumns();
    return { name: sheet.getName(), dataCells: lastRow * lastColumn, gridCells: gridCells, unusedCells: gridCells - lastRow * lastColumn };
  });
  const totalCells = sheets.reduce((total, sheet) => total + sheet.gridCells, 0);
  const dataCells = sheets.reduce((total, sheet) => total + sheet.dataCells, 0);
  const largest = sheets.slice().sort((a, b) => b.gridCells - a.gridCells).slice(0, 3);
  const wasteful = sheets.filter(sheet => sheet.unusedCells > 100000 && sheet.unusedCells > sheet.dataCells);
  const percent = Math.round(totalCells / CELL_LIMIT * 1000) / 10;
  let verdict = 'The size of this spreadsheet looks fine. Run a complete audit to check formulas and formatting too.';
  if (totalCells > CELL_LIMIT * 0.8) {
    verdict = 'This spreadsheet is close to the 10 million cell limit. Delete unused rows, columns or sheets.';
  } else if (totalCells > CELL_LIMIT * 0.5 || wasteful.length) {
    verdict = 'Some sheets have many unused cells. The Fixes tab can trim them after a complete audit.';
  }
  return {
    success: true,
    activeSheet: scanActiveSheet_(spreadsheet.getActiveSheet()),
    totalSheets: sheets.length,
    totalCells: totalCells,
    dataCells: dataCells,
    cellLimit: CELL_LIMIT,
    percentOfLimit: percent,
    largestSheets: largest,
    sheetsWithUnusedCells: wasteful.map(sheet => ({ name: sheet.name, unusedCells: sheet.unusedCells })),
    verdict: verdict
  };
}

/**
 * The Quick Scan's look at the active sheet: its size, its formula counts (volatile, imports,
 * ARRAYFORMULA, exact lookups, self-references) and the issues the full audit would report for it.
 * Measured numbers only; formulas are read up to FORMULA_SCAN_LIMIT cells.
 */
function scanActiveSheet_(sheet) {
  const audit = analyzeSheet_(sheet);
  const formulas = audit.formulaStats;
  const summary = { critical: 0, warning: 0, info: 0 };
  audit.issues.forEach(issue => {
    summary[issue.severity]++;
  });
  return {
    name: sheet.getName(),
    isReport: isReportSheet_(sheet),
    lastRow: audit.stats.lastRow,
    lastColumn: audit.stats.lastColumn,
    dataCells: audit.stats.dataCells,
    gridCells: audit.stats.gridCells,
    unusedCells: audit.stats.unusedCells,
    formulaCells: formulas.formulaCells,
    volatileCalls: formulas.volatileCalls,
    importCalls: formulas.importCalls,
    arrayFormulas: formulas.arrayFormulas,
    exactLookups: formulas.exactLookups,
    selfReferences: formulas.selfReferences.length,
    sampled: formulas.sampled,
    scannedRows: formulas.scannedRows,
    summary: summary,
    issues: audit.issues.slice(0, 5).map(issue => ({ severity: issue.severity, description: issue.description }))
  };
}

// ---------------------------------------------------------------------------
// Report
// ---------------------------------------------------------------------------

/**
 * Writes the audit to the "SheetSpeed Report" sheet (replacing an earlier report) and returns a summary.
 */
function createPerformanceReport() {
  const audit = runAudit_();
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const width = 6;
  const rows = [];
  const styles = []; // { row, bold, background }
  const add = (cells, style) => {
    const row = cells.slice(0, width);
    while (row.length < width) row.push('');
    rows.push(row);
    if (style) styles.push(Object.assign({ row: rows.length }, style));
  };

  // Header
  add([REPORT_TITLE_PREFIX + audit.spreadsheetName], { bold: true, size: 14 });
  add(['Generated: ' + audit.generatedAt]);
  add(['']);
  add(['Overall Performance Score: ' + audit.summary.performanceScore + '/100'], { bold: true });
  add(['Total Issues: ' + audit.summary.totalIssues]);
  add(['Critical: ' + audit.summary.criticalIssues + ' | Warning: ' + audit.summary.warningIssues + ' | Info: ' + audit.summary.infoIssues]);
  add(['Cells used: ' + formatNumber_(audit.summary.totalCells) + ' of ' + formatNumber_(CELL_LIMIT)]);
  add(['']);

  // Issues section
  if (audit.issues.length > 0) {
    add(['Issues Found:'], { bold: true });
    add(['Severity', 'Type', 'Sheet', 'Description', 'Impact', 'Location'], { bold: true, background: '#f0f0f0' });
    audit.issues.forEach(issue => {
      add([
        issue.severity.toUpperCase(),
        titleCase_(issue.type),
        asText_(issue.sheet),
        asText_(issue.description),
        issue.impact,
        asText_(issue.location)
      ], { firstCellBackground: issue.severity === 'critical' ? '#ffebee' : issue.severity === 'warning' ? '#fff3e0' : '#e8f5e8' });
    });
  } else {
    add(['No issues found.']);
  }
  add(['']);

  // Recommendations section
  if (audit.recommendations.length > 0) {
    add(['Optimization Recommendations:'], { bold: true });
    add(['Priority', 'Sheet', 'Title', 'Description', 'Steps'], { bold: true, background: '#f0f0f0' });
    audit.recommendations.forEach(rec => {
      add([rec.priority.toUpperCase(), asText_(rec.sheet), rec.title, rec.description, (rec.steps || []).join('\n')], {
        firstCellBackground: rec.priority === 'high' ? '#ffcdd2' : rec.priority === 'medium' ? '#ffe0b2' : '#dcedc8'
      });
    });
    add(['']);
  }

  // Sheet sizes
  add(['Sheet Sizes:'], { bold: true });
  add(['Sheet', 'Rows with data', 'Columns with data', 'Rows in grid', 'Columns in grid', 'Formulas'], { bold: true, background: '#f0f0f0' });
  audit.sheets.forEach(stats => {
    add([asText_(stats.name), stats.lastRow, stats.lastColumn, stats.maxRows, stats.maxColumns, stats.formulaCells]);
  });

  // Only a report SheetSpeed wrote earlier is replaced. A sheet of the user's that happens to be
  // called "SheetSpeed Report" is never cleared: the new report gets the next free name instead.
  let reportSheet = spreadsheet.getSheets().filter(isReportSheet_)[0];
  if (reportSheet) {
    reportSheet.clear();
  } else {
    let name = REPORT_SHEET_NAME;
    for (let n = 2; spreadsheet.getSheetByName(name); n++) name = REPORT_SHEET_NAME + ' (' + n + ')';
    reportSheet = spreadsheet.insertSheet(name);
  }
  if (reportSheet.getMaxColumns() < width) {
    reportSheet.insertColumnsAfter(reportSheet.getMaxColumns(), width - reportSheet.getMaxColumns());
  }
  if (reportSheet.getMaxRows() < rows.length) {
    reportSheet.insertRowsAfter(reportSheet.getMaxRows(), rows.length - reportSheet.getMaxRows());
  }
  reportSheet.getRange(1, 1, rows.length, width).setValues(rows);
  styles.forEach(style => {
    const range = style.firstCellBackground ? reportSheet.getRange(style.row, 1) : reportSheet.getRange(style.row, 1, 1, width);
    if (style.bold) range.setFontWeight('bold');
    if (style.size) range.setFontSize(style.size);
    if (style.background) range.setBackground(style.background);
    if (style.firstCellBackground) range.setBackground(style.firstCellBackground);
  });
  reportSheet.getRange(1, 1, rows.length, width).setVerticalAlignment('top');
  reportSheet.setColumnWidths(1, width, 160);
  reportSheet.setColumnWidth(4, 360);
  reportSheet.activate();

  return {
    success: true,
    sheetName: reportSheet.getName(),
    score: audit.summary.performanceScore,
    message: 'Performance report written to the "' + reportSheet.getName() + '" sheet (score ' + audit.summary.performanceScore + '/100, ' + audit.summary.totalIssues + ' issues).'
  };
}

// ---------------------------------------------------------------------------
// Automatic fixes
// ---------------------------------------------------------------------------

/**
 * Applies automatic fixes to one sheet:
 *   trim_rows        delete the empty rows below the last row with data
 *   trim_columns     delete the empty columns right of the last column with data
 *   clear_formatting clear formatting outside the data area
 */
function optimizeSheet(optimizationData) {
  const data = optimizationData || {};
  const optimizations = Array.isArray(data.optimizations) ? data.optimizations : [];
  const known = ['trim_rows', 'trim_columns', 'clear_formatting'];
  if (!optimizations.length || optimizations.some(name => known.indexOf(name) < 0)) {
    throw new Error('Choose at least one fix: delete empty rows, delete empty columns or clear formatting outside the data.');
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(String(data.sheetName || ''));
  if (!sheet) {
    throw new Error('Sheet not found. Run the audit again and pick a sheet from the list.');
  }

  const results = [];
  if (optimizations.indexOf('clear_formatting') >= 0) {
    const cleared = clearFormattingOutsideData_(sheet);
    if (cleared) results.push('Cleared formatting from ' + formatNumber_(cleared) + ' cells outside the data');
  }
  if (optimizations.indexOf('trim_rows') >= 0) {
    const removed = trimEmptyRows_(sheet);
    if (removed) results.push('Deleted ' + formatNumber_(removed) + ' empty rows');
  }
  if (optimizations.indexOf('trim_columns') >= 0) {
    const removed = trimEmptyColumns_(sheet);
    if (removed) results.push('Deleted ' + formatNumber_(removed) + ' empty columns');
  }
  return {
    success: true,
    message: results.length ? 'Optimized "' + sheet.getName() + '".' : 'Nothing to change in "' + sheet.getName() + '".',
    details: results
  };
}

/** Deletes the empty rows below the data (in one call), keeping frozen rows and at least one row. */
function trimEmptyRows_(sheet) {
  const keep = Math.max(sheet.getLastRow(), sheet.getFrozenRows(), 1);
  const extra = sheet.getMaxRows() - keep;
  if (extra > 0) {
    sheet.deleteRows(keep + 1, extra);
  }
  return Math.max(extra, 0);
}

/** Deletes the empty columns right of the data (in one call), keeping frozen columns and at least one. */
function trimEmptyColumns_(sheet) {
  const keep = Math.max(sheet.getLastColumn(), sheet.getFrozenColumns(), 1);
  const extra = sheet.getMaxColumns() - keep;
  if (extra > 0) {
    sheet.deleteColumns(keep + 1, extra);
  }
  return Math.max(extra, 0);
}

/** Clears formats below and to the right of the data. Returns the number of cells cleared. */
function clearFormattingOutsideData_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  const maxRows = sheet.getMaxRows();
  const maxColumns = sheet.getMaxColumns();
  if (lastRow === 0 || lastColumn === 0) {
    sheet.getRange(1, 1, maxRows, maxColumns).clearFormat();
    return maxRows * maxColumns;
  }
  let cleared = 0;
  if (lastRow < maxRows) {
    sheet.getRange(lastRow + 1, 1, maxRows - lastRow, maxColumns).clearFormat();
    cleared += (maxRows - lastRow) * maxColumns;
  }
  if (lastColumn < maxColumns) {
    sheet.getRange(1, lastColumn + 1, lastRow, maxColumns - lastColumn).clearFormat();
    cleared += lastRow * (maxColumns - lastColumn);
  }
  return cleared;
}

// ---------------------------------------------------------------------------
// Tips
// ---------------------------------------------------------------------------

function getPerformanceTips() {
  return {
    success: true,
    tips: [
      {
        category: 'Formulas',
        title: 'Minimize volatile functions',
        description: 'NOW(), TODAY(), RAND(), RANDBETWEEN(), INDIRECT() and OFFSET() recalculate after every change in the spreadsheet.',
        example: 'Put =NOW() in one cell and refer to it, or use A1:INDEX(A:A, 10) instead of OFFSET'
      },
      {
        category: 'Formulas',
        title: 'Use one ARRAYFORMULA instead of thousands of copies',
        description: 'A single ARRAYFORMULA at the top of a column replaces a formula copied into every row.',
        example: '=ARRAYFORMULA(IF(A2:A="", "", A2:A * B2:B))'
      },
      {
        category: 'Formulas',
        title: 'Keep lookups small',
        description: 'Limit lookup ranges to your data, and on large sorted data use approximate match, which is much faster than exact match. INDEX/MATCH also lets you look up to the left and survives inserted columns.',
        example: '=INDEX(B2:B500, MATCH(E2, A2:A500, 0)) instead of =VLOOKUP(E2, A:Z, 2, FALSE)'
      },
      {
        category: 'Data',
        title: 'Remove empty rows and columns',
        description: 'Empty rows and columns beyond your data count towards the 10 million cell limit and make the file heavier.',
        example: 'SheetSpeed Fixes tab: Trim empty rows and columns'
      },
      {
        category: 'Formatting',
        title: 'Limit conditional formatting rules',
        description: 'Too many conditional formatting rules, or rules applied to whole columns, slow down rendering.',
        example: 'Combine similar rules and apply them to the data range only'
      },
      {
        category: 'External Data',
        title: 'Optimize IMPORTRANGE usage',
        description: 'Each IMPORTRANGE, IMPORTXML or IMPORTHTML is fetched separately. Import a larger range once and filter locally.',
        example: '=QUERY(IMPORTRANGE("url", "Data!A:F"), "select Col1, Col3 where Col2 > 100")'
      },
      {
        category: 'Scripts',
        title: 'Batch operations in Apps Script',
        description: 'Read all values with getValues(), process them in memory and write them back with one setValues() call, instead of getValue()/setValue() in a loop.',
        example: 'const rows = range.getValues(); /* change rows */ range.setValues(rows);'
      },
      {
        category: 'Scripts',
        title: 'Cache what scripts look up repeatedly',
        description: 'Keep sheets and ranges in variables, use CacheService or PropertiesService for data that rarely changes, and avoid calling SpreadsheetApp.flush() in loops.',
        example: 'const sheet = SpreadsheetApp.getActive().getSheetByName("Data"); // once, outside the loop'
      }
    ]
  };
}

// ---------------------------------------------------------------------------
// Utility functions
// ---------------------------------------------------------------------------

/** True for a report sheet SheetSpeed wrote: its name starts with the report name and A1 holds the report title. */
function isReportSheet_(sheet) {
  if (sheet.getName().indexOf(REPORT_SHEET_NAME) !== 0 || sheet.getLastRow() < 1) return false;
  return String(sheet.getRange(1, 1).getValue()).indexOf(REPORT_TITLE_PREFIX) === 0;
}

function columnLetter_(columnNumber) {
  let letter = '';
  while (columnNumber > 0) {
    const remainder = (columnNumber - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    columnNumber = Math.floor((columnNumber - remainder) / 26);
  }
  return letter;
}

function formatNumber_(value) {
  return String(Math.round(value)).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function describeCounts_(counts) {
  const parts = Object.keys(counts).map(name => name + ' ×' + counts[name]);
  return parts.length ? ' (' + parts.join(', ') + ')' : '';
}

function titleCase_(type) {
  return type.replace(/_/g, ' ').replace(/\b\w/g, letter => letter.toUpperCase());
}

/** Text from sheet names could start with "=" or "+"; keep it as text in the report. */
function asText_(value) {
  const text = String(value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function errorMessage_(error) {
  return error && error.message ? error.message : String(error);
}
