/**
 * SheetSpeed - Performance Optimization Tool for Google Sheets
 * Analyzes spreadsheets for performance bottlenecks and provides optimization recommendations
 * Author: Isreal Oyarinde
 */

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem('Open SheetSpeed', 'openSidebar')
    .addSeparator()
    .addItem('Quick Performance Audit', 'quickPerformanceAudit')
    .addItem('Formula Analyzer', 'analyzeFormulas')
    .addItem('Script Optimizer', 'analyzeScripts')
    .addSeparator()
    .addItem('Performance Report', 'generatePerformanceReport')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('SheetSpeed - Performance Optimizer')
    .setWidth(500);
  SpreadsheetApp.getUi().showSidebar(html);
}

function quickPerformanceAudit() {
  const result = performFullAudit();
  
  if (result.success) {
    const summary = result.audit.summary;
    const message = `Performance Audit Complete!\n\n` +
      `Issues Found: ${summary.totalIssues}\n` +
      `Critical: ${summary.criticalIssues}\n` +
      `Warning: ${summary.warningIssues}\n` +
      `Info: ${summary.infoIssues}\n\n` +
      `Overall Score: ${summary.performanceScore}/100\n\n` +
      `Open SheetSpeed for detailed recommendations.`;
    
    SpreadsheetApp.getUi().alert('Performance Audit', message, SpreadsheetApp.getUi().ButtonSet.OK);
  } else {
    SpreadsheetApp.getUi().alert('Error', result.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

const REPORT_SHEET_NAME = 'SheetSpeed Report';

function performFullAudit() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = spreadsheet.getSheets().filter(sheet => sheet.getName() !== REPORT_SHEET_NAME);

    const audit = {
      timestamp: new Date(),
      spreadsheetName: spreadsheet.getName(),
      totalSheets: sheets.length,
      issues: [],
      recommendations: [],
      summary: {
        totalIssues: 0,
        criticalIssues: 0,
        warningIssues: 0,
        infoIssues: 0,
        performanceScore: 100
      }
    };
    
    // Analyze each sheet
    sheets.forEach((sheet, index) => {
      const sheetAudit = analyzeSheet(sheet);
      audit.issues = audit.issues.concat(sheetAudit.issues);
      audit.recommendations = audit.recommendations.concat(sheetAudit.recommendations);
    });
    
    // Analyze spreadsheet-level issues
    const spreadsheetAudit = analyzeSpreadsheet(spreadsheet);
    audit.issues = audit.issues.concat(spreadsheetAudit.issues);
    audit.recommendations = audit.recommendations.concat(spreadsheetAudit.recommendations);
    
    // Calculate summary
    audit.issues.forEach(issue => {
      audit.summary.totalIssues++;
      if (issue.severity === 'critical') audit.summary.criticalIssues++;
      else if (issue.severity === 'warning') audit.summary.warningIssues++;
      else if (issue.severity === 'info') audit.summary.infoIssues++;
    });
    
    // Calculate performance score (100 - penalties)
    const criticalPenalty = audit.summary.criticalIssues * 15;
    const warningPenalty = audit.summary.warningIssues * 5;
    const infoPenalty = audit.summary.infoIssues * 1;
    
    audit.summary.performanceScore = Math.max(0, 100 - criticalPenalty - warningPenalty - infoPenalty);
    
    // Sort recommendations by priority
    audit.recommendations.sort((a, b) => {
      const priorityOrder = { high: 3, medium: 2, low: 1 };
      return priorityOrder[b.priority] - priorityOrder[a.priority];
    });
    
    return { success: true, audit: audit };
    
  } catch (error) {
    console.error('Error performing audit:', error);
    return { success: false, message: 'Failed to perform audit: ' + error.message };
  }
}

function analyzeSheet(sheet) {
  const issues = [];
  const recommendations = [];
  const sheetName = sheet.getName();
  
  try {
    // Skip hidden sheets for most checks
    const isHidden = sheet.isSheetHidden();
    
    // Basic sheet metrics
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    const totalCells = lastRow * lastColumn;
    
    // Check for oversized sheets
    if (totalCells > 500000) {
      issues.push({
        type: 'oversized_sheet',
        severity: 'critical',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${totalCells.toLocaleString()} cells, which may cause performance issues`,
        impact: 'High - Large sheets slow down the entire spreadsheet',
        location: `${sheetName}!A1:${getColumnLetter(lastColumn)}${lastRow}`
      });
      
      recommendations.push({
        type: 'reduce_sheet_size',
        priority: 'high',
        sheet: sheetName,
        title: 'Reduce Sheet Size',
        description: 'Consider splitting large sheets or removing unnecessary data',
        steps: [
          'Remove empty rows and columns beyond your data',
          'Split large datasets into multiple sheets',
          'Archive old data to separate spreadsheets',
          'Use filters instead of copying data'
        ]
      });
    } else if (totalCells > 200000) {
      issues.push({
        type: 'large_sheet',
        severity: 'warning',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${totalCells.toLocaleString()} cells, which may impact performance`,
        impact: 'Medium - May cause slower loading times',
        location: `${sheetName}!A1:${getColumnLetter(lastColumn)}${lastRow}`
      });
    }
    
    // Analyze formulas if sheet is not too large
    if (totalCells <= 100000 && lastRow > 0) {
      const formulaAudit = analyzeSheetFormulas(sheet);
      issues.push(...formulaAudit.issues);
      recommendations.push(...formulaAudit.recommendations);
    }
    
    // Check conditional formatting
    const conditionalFormatRules = sheet.getConditionalFormatRules();
    if (conditionalFormatRules.length > 10) {
      issues.push({
        type: 'excessive_conditional_formatting',
        severity: 'warning',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${conditionalFormatRules.length} conditional formatting rules`,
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
          'Use simpler conditions where possible',
          'Consider using custom formulas for complex conditions'
        ]
      });
    }
    
    // Check for protected ranges (can slow down editing)
    const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    if (protections.length > 20) {
      issues.push({
        type: 'excessive_protections',
        severity: 'info',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${protections.length} protected ranges`,
        impact: 'Low - Many protections can slow down editing',
        location: sheetName
      });
    }
    
    // Check for data validation rules
    try {
      const dataRange = sheet.getRange(1, 1, Math.min(lastRow, 1000), Math.min(lastColumn, 26));
      const validationRules = dataRange.getDataValidations();
      let validationCount = 0;
      
      validationRules.forEach(row => {
        row.forEach(rule => {
          if (rule) validationCount++;
        });
      });
      
      if (validationCount > 100) {
        issues.push({
          type: 'excessive_data_validation',
          severity: 'info',
          sheet: sheetName,
          description: `Sheet "${sheetName}" has extensive data validation rules`,
          impact: 'Low - Many validation rules can slow down data entry',
          location: sheetName
        });
      }
    } catch (validationError) {
      // Skip validation check if it fails
    }
    
  } catch (error) {
    console.error('Error analyzing sheet:', error);
  }
  
  return { issues, recommendations };
}

function analyzeSheetFormulas(sheet) {
  const issues = [];
  const recommendations = [];
  const sheetName = sheet.getName();
  
  try {
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    
    if (lastRow === 0) return { issues, recommendations };
    
    // Sample formulas from the sheet (analyze first 1000 rows max)
    const maxRows = Math.min(lastRow, 1000);
    const maxCols = Math.min(lastColumn, 26);
    
    const formulas = sheet.getRange(1, 1, maxRows, maxCols).getFormulas();
    const values = sheet.getRange(1, 1, maxRows, maxCols).getValues();
    
    let volatileFunctionCount = 0;
    let arrayFormulaCount = 0;
    let importRangeCount = 0;
    let inefficientLookupsCount = 0;
    let circularRefIssues = [];

    const volatileFunctions = ['NOW', 'TODAY', 'RAND', 'RANDBETWEEN', 'INDIRECT', 'OFFSET'];
    const inefficientFunctions = ['VLOOKUP', 'HLOOKUP'];

    formulas.forEach((row, rowIndex) => {
      row.forEach((formula, colIndex) => {
        if (formula && formula.toString().startsWith('=')) {
          const formulaText = formula.toString().toUpperCase();

          // Check for volatile functions
          volatileFunctions.forEach(fn => {
            if (formulaText.includes(fn + '(')) {
              volatileFunctionCount++;
            }
          });

          // Check for array formulas
          if (formulaText.includes('ARRAYFORMULA') || formulaText.includes('{')) {
            arrayFormulaCount++;
          }

          // Check for IMPORTRANGE
          if (formulaText.includes('IMPORTRANGE')) {
            importRangeCount++;
          }

          // Check for inefficient lookups
          inefficientFunctions.forEach(fn => {
            if (formulaText.includes(fn + '(') && formulaText.includes('FALSE')) {
              inefficientLookupsCount++;
            }
          });

          // Self-reference check. Matching on whole A1 references only: a
          // substring test flags A1 for a formula that mentions A10 or AA1.
          const cellRef = getColumnLetter(colIndex + 1) + (rowIndex + 1);
          if (extractCellReferences_(formulaText)[cellRef]) {
            circularRefIssues.push({
              cell: cellRef,
              formula: formula.toString()
            });
          }
        }
      });
    });
    
    // Report volatile function issues
    if (volatileFunctionCount > 50) {
      issues.push({
        type: 'excessive_volatile_functions',
        severity: 'critical',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${volatileFunctionCount} volatile functions`,
        impact: 'High - Volatile functions recalculate constantly, slowing down the sheet',
        location: sheetName
      });
      
      recommendations.push({
        type: 'reduce_volatile_functions',
        priority: 'high',
        sheet: sheetName,
        title: 'Reduce Volatile Functions',
        description: 'Replace volatile functions with static values or alternatives',
        steps: [
          'Replace NOW() with static timestamps where possible',
          'Use INDEX/MATCH instead of INDIRECT',
          'Consider using QUERY instead of complex OFFSET formulas',
          'Cache random values instead of using RAND() in every cell'
        ]
      });
    } else if (volatileFunctionCount > 20) {
      issues.push({
        type: 'many_volatile_functions',
        severity: 'warning',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${volatileFunctionCount} volatile functions`,
        impact: 'Medium - May cause slower recalculation',
        location: sheetName
      });
    }
    
    // Report IMPORTRANGE issues
    if (importRangeCount > 5) {
      issues.push({
        type: 'excessive_importrange',
        severity: 'warning',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${importRangeCount} IMPORTRANGE functions`,
        impact: 'Medium - Multiple external references can slow down loading',
        location: sheetName
      });
      
      recommendations.push({
        type: 'optimize_importrange',
        priority: 'medium',
        sheet: sheetName,
        title: 'Optimize External References',
        description: 'Consolidate or reduce IMPORTRANGE usage',
        steps: [
          'Import larger ranges and use INDEX/MATCH to extract specific data',
          'Consider copying data instead of linking for static information',
          'Use QUERY with IMPORTRANGE to filter data at source',
          'Combine multiple IMPORTRANGE calls where possible'
        ]
      });
    }
    
    // Report inefficient lookup issues
    if (inefficientLookupsCount > 10) {
      issues.push({
        type: 'inefficient_lookups',
        severity: 'warning',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${inefficientLookupsCount} potentially inefficient lookup functions`,
        impact: 'Medium - VLOOKUP with unsorted data is slower than alternatives',
        location: sheetName
      });
      
      recommendations.push({
        type: 'optimize_lookups',
        priority: 'medium',
        sheet: sheetName,
        title: 'Optimize Lookup Functions',
        description: 'Replace inefficient lookups with better alternatives',
        steps: [
          'Use INDEX/MATCH instead of VLOOKUP for better performance',
          'Sort data and use TRUE for approximate matches where possible',
          'Consider using XLOOKUP if available',
          'Use FILTER function for multiple criteria lookups'
        ]
      });
    }
    
    // Report array formula issues
    if (arrayFormulaCount > lastRow * 0.5) {
      issues.push({
        type: 'excessive_array_formulas',
        severity: 'info',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has many array formulas`,
        impact: 'Low - Array formulas can be slower than regular formulas',
        location: sheetName
      });
    }
    
    // Report circular reference issues
    if (circularRefIssues.length > 0) {
      const sample = circularRefIssues.slice(0, 5).map(ref => ref.cell).join(', ');
      issues.push({
        type: 'potential_circular_references',
        severity: 'critical',
        sheet: sheetName,
        description: `Sheet "${sheetName}" has ${circularRefIssues.length} formula(s) that reference their own cell: ${sample}` +
          (circularRefIssues.length > 5 ? ', ...' : ''),
        impact: 'High - Circular references can cause calculation errors and slowdowns',
        location: `${sheetName}!${circularRefIssues[0].cell}`
      });
    }
    
  } catch (error) {
    console.error('Error analyzing formulas:', error);
  }
  
  return { issues, recommendations };
}

function analyzeSpreadsheet(spreadsheet) {
  const issues = [];
  const recommendations = [];
  
  try {
    const sheets = spreadsheet.getSheets();
    const namedRanges = spreadsheet.getNamedRanges();
    
    // Check total number of sheets
    if (sheets.length > 20) {
      issues.push({
        type: 'too_many_sheets',
        severity: 'warning',
        sheet: 'Spreadsheet',
        description: `Spreadsheet has ${sheets.length} sheets`,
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
        severity: 'info',
        sheet: 'Spreadsheet',
        description: `Spreadsheet has ${namedRanges.length} named ranges`,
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
          'Delete unused named ranges',
          'Use descriptive but concise names',
          'Avoid overlapping named ranges',
          'Consider using table references instead'
        ]
      });
    }
    
    // Analyze scripts (if accessible)
    try {
      const scriptAudit = analyzeScriptProject();
      issues.push(...scriptAudit.issues);
      recommendations.push(...scriptAudit.recommendations);
    } catch (scriptError) {
      // Script analysis not available or failed
    }
    
  } catch (error) {
    console.error('Error analyzing spreadsheet:', error);
  }
  
  return { issues, recommendations };
}

function analyzeScriptProject() {
  const issues = [];
  const recommendations = [];
  
  try {
    // Basic script optimization tips (since we can't easily analyze code)
    recommendations.push({
      type: 'script_optimization',
      priority: 'medium',
      sheet: 'Apps Script',
      title: 'Script Optimization Best Practices',
      description: 'Follow these guidelines for better script performance',
      steps: [
        'Minimize calls to SpreadsheetApp methods (batch operations)',
        'Use getValues()/setValues() instead of getValue()/setValue() in loops',
        'Cache frequently used objects (sheets, ranges)',
        'Use proper error handling to avoid timeouts',
        'Avoid using deprecated methods like Browser.msgBox()'
      ]
    });
    
  } catch (error) {
    // Script analysis not available
  }
  
  return { issues, recommendations };
}

function analyzeFormulas() {
  try {
    const result = performFullAudit();
    
    if (result.success) {
      const formulaIssues = result.audit.issues.filter(issue => 
        issue.type.includes('formula') || 
        issue.type.includes('volatile') || 
        issue.type.includes('lookup') ||
        issue.type.includes('importrange')
      );
      
      const message = `Formula Analysis Complete!\n\n` +
        `Formula-related issues found: ${formulaIssues.length}\n\n` +
        `Open SheetSpeed for detailed recommendations.`;
      
      SpreadsheetApp.getUi().alert('Formula Analysis', message, SpreadsheetApp.getUi().ButtonSet.OK);
    } else {
      SpreadsheetApp.getUi().alert('Error', result.message, SpreadsheetApp.getUi().ButtonSet.OK);
    }
    
  } catch (error) {
    SpreadsheetApp.getUi().alert('Error', 'Failed to analyze formulas: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function analyzeScripts() {
  const recommendations = [
    '• Batch SpreadsheetApp operations to reduce API calls',
    '• Use getValues()/setValues() instead of getValue()/setValue() in loops',
    '• Cache frequently accessed objects (sheets, ranges)',
    '• Implement proper error handling and timeouts',
    '• Avoid Browser.msgBox() - use console.log() instead',
    '• Use PropertiesService for persistent storage',
    '• Minimize use of DriveApp and other service calls'
  ];
  
  const message = `Script Optimization Tips:\n\n${recommendations.join('\n')}\n\n` +
    `For detailed analysis, open SheetSpeed and review the recommendations.`;
  
  SpreadsheetApp.getUi().alert('Script Analysis', message, SpreadsheetApp.getUi().ButtonSet.OK);
}

function generatePerformanceReport() {
  try {
    const result = performFullAudit();
    
    if (!result.success) {
      SpreadsheetApp.getUi().alert('Error', result.message, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    // Reuse the existing report sheet - insertSheet() throws on the second run.
    let reportSheet = spreadsheet.getSheetByName(REPORT_SHEET_NAME);
    if (reportSheet) {
      reportSheet.clear();
    } else {
      reportSheet = spreadsheet.insertSheet(REPORT_SHEET_NAME);
    }

    // Header
    const header = [
      [`SheetSpeed Performance Report - ${spreadsheet.getName()}`],
      [`Generated: ${new Date().toLocaleString()}`],
      [''],
      [`Overall Performance Score: ${result.audit.summary.performanceScore}/100`],
      [`Total Issues: ${result.audit.summary.totalIssues}`],
      [`Critical: ${result.audit.summary.criticalIssues} | Warning: ${result.audit.summary.warningIssues} | Info: ${result.audit.summary.infoIssues}`],
      ['']
    ];
    
    reportSheet.getRange(1, 1, header.length, 1).setValues(header);
    reportSheet.getRange(1, 1).setFontSize(14).setFontWeight('bold');
    reportSheet.getRange(4, 1).setFontWeight('bold');
    
    let currentRow = header.length + 1;
    
    // Issues section
    if (result.audit.issues.length > 0) {
      reportSheet.getRange(currentRow, 1).setValue('Issues Found:').setFontWeight('bold');
      currentRow++;
      
      const issueHeaders = ['Severity', 'Type', 'Sheet', 'Description', 'Impact'];
      reportSheet.getRange(currentRow, 1, 1, issueHeaders.length).setValues([issueHeaders]);
      reportSheet.getRange(currentRow, 1, 1, issueHeaders.length).setFontWeight('bold').setBackground('#f0f0f0');
      currentRow++;
      
      const issueRows = result.audit.issues.map(issue => [
        issue.severity.toUpperCase(),
        issue.type.replace(/_/g, ' ').replace(/\b\w/g, l => l.toUpperCase()),
        issue.sheet,
        issue.description,
        issue.impact
      ]);
      const issueColors = result.audit.issues.map(issue => [
        issue.severity === 'critical' ? '#ffebee' : (issue.severity === 'warning' ? '#fff3e0' : '#e8f5e8')
      ]);

      reportSheet.getRange(currentRow, 1, issueRows.length, issueHeaders.length).setValues(issueRows);
      reportSheet.getRange(currentRow, 1, issueColors.length, 1).setBackgrounds(issueColors);
      currentRow += issueRows.length + 2;
    }
    
    // Recommendations section
    if (result.audit.recommendations.length > 0) {
      reportSheet.getRange(currentRow, 1).setValue('Optimization Recommendations:').setFontWeight('bold');
      currentRow++;
      
      const recHeaders = ['Priority', 'Sheet', 'Title', 'Description'];
      reportSheet.getRange(currentRow, 1, 1, recHeaders.length).setValues([recHeaders]);
      reportSheet.getRange(currentRow, 1, 1, recHeaders.length).setFontWeight('bold').setBackground('#f0f0f0');
      currentRow++;
      
      const recRows = result.audit.recommendations.map(rec => [
        rec.priority.toUpperCase(),
        rec.sheet,
        rec.title,
        rec.description
      ]);
      const recColors = result.audit.recommendations.map(rec => [
        rec.priority === 'high' ? '#ffcdd2' : (rec.priority === 'medium' ? '#ffe0b2' : '#dcedc8')
      ]);

      reportSheet.getRange(currentRow, 1, recRows.length, recHeaders.length).setValues(recRows);
      reportSheet.getRange(currentRow, 1, recColors.length, 1).setBackgrounds(recColors);
      currentRow += recRows.length;
    }
    
    // Auto-resize columns
    for (let i = 1; i <= 5; i++) {
      reportSheet.autoResizeColumn(i);
    }
    
    SpreadsheetApp.setActiveSheet(reportSheet);
    SpreadsheetApp.getUi().alert('Success', 'Performance report generated successfully!', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error generating report:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to generate report: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Pulls whole A1-style references out of an upper-cased formula.
 *
 * The leading character class stops AA1 from matching A1 and the trailing
 * look-ahead stops A10/A11 from matching A1. References qualified with a sheet
 * name ("Sheet2!A1") are deliberately excluded - they are not self-references.
 */
const CELL_REFERENCE_RE = /(?:^|[^A-Z0-9_$!.])\$?([A-Z]{1,3})\$?(\d{1,7})(?![0-9])/g;

function extractCellReferences_(formulaText) {
  const refs = {};
  CELL_REFERENCE_RE.lastIndex = 0;

  let match;
  while ((match = CELL_REFERENCE_RE.exec(formulaText)) !== null) {
    refs[match[1] + match[2]] = true;
  }

  return refs;
}

/**
 * Real, single-sheet audit used by the sidebar's Quick Scan. It runs the same
 * analyzeSheet() backend as the full audit, restricted to the active sheet, and
 * reports measured numbers only.
 */
function performQuickScan() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const sheetName = sheet.getName();
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    const maxRows = sheet.getMaxRows();
    const maxColumns = sheet.getMaxColumns();

    const metrics = {
      sheetName: sheetName,
      lastRow: lastRow,
      lastColumn: lastColumn,
      usedCells: lastRow * lastColumn,
      allocatedCells: maxRows * maxColumns,
      emptyAllocatedCells: Math.max(0, (maxRows * maxColumns) - (lastRow * lastColumn)),
      formulaCells: 0,
      volatileFormulaCells: 0,
      importRangeCells: 0,
      arrayFormulaCells: 0,
      sampledRows: 0,
      sampledColumns: 0,
      sampleTruncated: false
    };

    if (lastRow > 0 && lastColumn > 0) {
      const rows = Math.min(lastRow, 1000);
      const cols = Math.min(lastColumn, 26);
      metrics.sampledRows = rows;
      metrics.sampledColumns = cols;
      metrics.sampleTruncated = rows < lastRow || cols < lastColumn;

      const volatileFunctions = ['NOW(', 'TODAY(', 'RAND(', 'RANDBETWEEN(', 'INDIRECT(', 'OFFSET('];
      const formulas = sheet.getRange(1, 1, rows, cols).getFormulas();

      formulas.forEach(row => {
        row.forEach(formula => {
          if (!formula) return;
          const text = formula.toUpperCase();
          metrics.formulaCells++;
          if (volatileFunctions.some(fn => text.includes(fn))) metrics.volatileFormulaCells++;
          if (text.includes('IMPORTRANGE(')) metrics.importRangeCells++;
          if (text.includes('ARRAYFORMULA(')) metrics.arrayFormulaCells++;
        });
      });
    }

    const sheetAudit = analyzeSheet(sheet);
    const summary = { critical: 0, warning: 0, info: 0 };
    sheetAudit.issues.forEach(issue => {
      if (summary[issue.severity] !== undefined) summary[issue.severity]++;
    });

    return {
      success: true,
      scan: {
        metrics: metrics,
        summary: summary,
        issues: sheetAudit.issues,
        recommendations: sheetAudit.recommendations
      }
    };

  } catch (error) {
    console.error('Error performing quick scan:', error);
    return { success: false, message: 'Failed to scan the active sheet: ' + error.message };
  }
}

// Utility functions
function getColumnLetter(columnNumber) {
  let letter = '';
  while (columnNumber > 0) {
    const remainder = (columnNumber - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    columnNumber = Math.floor((columnNumber - remainder) / 26);
  }
  return letter;
}

function optimizeSheet(optimizationData) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getActiveSheet();
    
    if (!sheet) {
      return { success: false, message: 'Sheet not found.' };
    }
    
    let optimizationsApplied = 0;
    const results = [];
    
    // Apply automatic optimizations based on type
    if (optimizationData.optimizations.includes('remove_empty_rows')) {
      const emptyRowsRemoved = removeEmptyRows(sheet);
      if (emptyRowsRemoved > 0) {
        optimizationsApplied++;
        results.push(`Removed ${emptyRowsRemoved} empty rows`);
      }
    }
    
    if (optimizationData.optimizations.includes('remove_empty_columns')) {
      const emptyColsRemoved = removeEmptyColumns(sheet);
      if (emptyColsRemoved > 0) {
        optimizationsApplied++;
        results.push(`Removed ${emptyColsRemoved} empty columns`);
      }
    }
    
    if (optimizationData.optimizations.includes('clear_formatting')) {
      clearExcessiveFormatting(sheet);
      optimizationsApplied++;
      results.push('Cleared excessive formatting');
    }
    
    return {
      success: true,
      message: `Applied ${optimizationsApplied} optimizations`,
      details: results
    };
    
  } catch (error) {
    console.error('Error optimizing sheet:', error);
    return { success: false, message: 'Failed to optimize sheet: ' + error.message };
  }
}

function isBlankCell_(cell) {
  return cell === '' || cell === null || cell === undefined;
}

/**
 * Deletes the given ascending 1-based indexes using one call per contiguous run
 * instead of one call per index. Returns how many were deleted.
 */
function deleteContiguousBatches_(indexes, deleteFn) {
  let deleted = 0;
  let i = indexes.length - 1;

  while (i >= 0) {
    let count = 1;
    while (i - count >= 0 && indexes[i - count] === indexes[i] - count) count++;
    deleteFn(indexes[i] - count + 1, count);
    deleted += count;
    i -= count;
  }

  return deleted;
}

function removeEmptyRows(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    if (lastRow <= 1 || lastCol === 0) return 0;

    const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const emptyRows = [];

    for (let i = 0; i < data.length; i++) {
      if (data[i].every(isBlankCell_)) emptyRows.push(i + 1);
    }

    return deleteContiguousBatches_(emptyRows, (start, count) => sheet.deleteRows(start, count));

  } catch (error) {
    console.error('Error removing empty rows:', error);
    return 0;
  }
}

function removeEmptyColumns(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    if (lastCol <= 1 || lastRow === 0) return 0;

    const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const emptyCols = [];

    for (let col = 0; col < lastCol; col++) {
      let isEmpty = true;
      for (let row = 0; row < data.length; row++) {
        if (!isBlankCell_(data[row][col])) {
          isEmpty = false;
          break;
        }
      }
      if (isEmpty) emptyCols.push(col + 1);
    }

    return deleteContiguousBatches_(emptyCols, (start, count) => sheet.deleteColumns(start, count));

  } catch (error) {
    console.error('Error removing empty columns:', error);
    return 0;
  }
}

function clearExcessiveFormatting(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    
    if (lastRow === 0) return;
    
    // Clear formatting from empty areas beyond data
    const maxRow = sheet.getMaxRows();
    const maxCol = sheet.getMaxColumns();
    
    // Clear formatting from empty rows
    if (lastRow < maxRow) {
      sheet.getRange(lastRow + 1, 1, maxRow - lastRow, maxCol).clearFormat();
    }
    
    // Clear formatting from empty columns
    if (lastCol < maxCol) {
      sheet.getRange(1, lastCol + 1, maxRow, maxCol - lastCol).clearFormat();
    }
    
  } catch (error) {
    console.error('Error clearing formatting:', error);
  }
}

function getPerformanceTips() {
  return {
    success: true,
    tips: [
      {
        category: 'Formulas',
        title: 'Use INDEX/MATCH instead of VLOOKUP',
        description: 'INDEX/MATCH is more flexible and often faster than VLOOKUP, especially for large datasets.',
        example: '=INDEX(B:B,MATCH(E2,A:A,0)) instead of =VLOOKUP(E2,A:B,2,0)'
      },
      {
        category: 'Formulas',
        title: 'Minimize volatile functions',
        description: 'Functions like NOW(), TODAY(), RAND() recalculate constantly and slow down your sheet.',
        example: 'Use static dates instead of NOW() when the current time isn\'t needed'
      },
      {
        category: 'Data',
        title: 'Remove empty rows and columns',
        description: 'Empty rows and columns beyond your data increase file size and slow down operations.',
        example: 'Select and delete unused rows/columns at the end of your data'
      },
      {
        category: 'Formatting',
        title: 'Limit conditional formatting rules',
        description: 'Too many conditional formatting rules can slow down sheet rendering.',
        example: 'Combine similar rules and remove unused ones'
      },
      {
        category: 'External Data',
        title: 'Optimize IMPORTRANGE usage',
        description: 'Multiple IMPORTRANGE functions can slow loading. Import larger ranges and filter locally.',
        example: 'Use QUERY with IMPORTRANGE to filter data at the source'
      },
      {
        category: 'Scripts',
        title: 'Batch operations in Apps Script',
        description: 'Use getValues()/setValues() for multiple cells instead of getValue()/setValue() in loops.',
        example: 'Read all values at once, process in memory, then write back'
      }
    ]
  };
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}