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

function performFullAudit() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = spreadsheet.getSheets();
    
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
          
          // Check for potential circular references (basic check)
          const cellRef = getColumnLetter(colIndex + 1) + (rowIndex + 1);
          if (formulaText.includes(cellRef)) {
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
      issues.push({
        type: 'potential_circular_references',
        severity: 'critical',
        sheet: sheetName,
        description: `Sheet "${sheetName}" may have circular references`,
        impact: 'High - Circular references can cause calculation errors and slowdowns',
        location: sheetName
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
    // Get script project (this might not always work due to permissions)
    const project = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
    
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
    const reportSheet = spreadsheet.insertSheet('SheetSpeed Report');
    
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
      
      result.audit.issues.forEach(issue => {
        const issueRow = [
          issue.severity.toUpperCase(),
          issue.type.replace(/_/g, ' ').replace(/\b\w/g, l => l.toUpperCase()),
          issue.sheet,
          issue.description,
          issue.impact
        ];
        reportSheet.getRange(currentRow, 1, 1, issueRow.length).setValues([issueRow]);
        
        // Color code by severity
        if (issue.severity === 'critical') {
          reportSheet.getRange(currentRow, 1).setBackground('#ffebee');
        } else if (issue.severity === 'warning') {
          reportSheet.getRange(currentRow, 1).setBackground('#fff3e0');
        } else {
          reportSheet.getRange(currentRow, 1).setBackground('#e8f5e8');
        }
        
        currentRow++;
      });
      
      currentRow += 2;
    }
    
    // Recommendations section
    if (result.audit.recommendations.length > 0) {
      reportSheet.getRange(currentRow, 1).setValue('Optimization Recommendations:').setFontWeight('bold');
      currentRow++;
      
      const recHeaders = ['Priority', 'Sheet', 'Title', 'Description'];
      reportSheet.getRange(currentRow, 1, 1, recHeaders.length).setValues([recHeaders]);
      reportSheet.getRange(currentRow, 1, 1, recHeaders.length).setFontWeight('bold').setBackground('#f0f0f0');
      currentRow++;
      
      result.audit.recommendations.forEach(rec => {
        const recRow = [
          rec.priority.toUpperCase(),
          rec.sheet,
          rec.title,
          rec.description
        ];
        reportSheet.getRange(currentRow, 1, 1, recRow.length).setValues([recRow]);
        
        // Color code by priority
        if (rec.priority === 'high') {
          reportSheet.getRange(currentRow, 1).setBackground('#ffcdd2');
        } else if (rec.priority === 'medium') {
          reportSheet.getRange(currentRow, 1).setBackground('#ffe0b2');
        } else {
          reportSheet.getRange(currentRow, 1).setBackground('#dcedc8');
        }
        
        currentRow++;
      });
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
    const sheet = spreadsheet.getSheetByName(optimizationData.sheetName);
    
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

function removeEmptyRows(sheet) {
  try {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    
    if (lastRow <= 1) return 0;
    
    const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    let emptyRowsRemoved = 0;
    
    // Work backwards to avoid index issues
    for (let i = data.length - 1; i >= 0; i--) {
      const row = data[i];
      const isEmpty = row.every(cell => cell === '' || cell === null || cell === undefined);
      
      if (isEmpty) {
        sheet.deleteRow(i + 1);
        emptyRowsRemoved++;
      }
    }
    
    return emptyRowsRemoved;
    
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
    let emptyColsRemoved = 0;
    
    // Work backwards to avoid index issues
    for (let col = lastCol - 1; col >= 0; col--) {
      let isEmpty = true;
      
      for (let row = 0; row < data.length; row++) {
        if (data[row][col] !== '' && data[row][col] !== null && data[row][col] !== undefined) {
          isEmpty = false;
          break;
        }
      }
      
      if (isEmpty) {
        sheet.deleteColumn(col + 1);
        emptyColsRemoved++;
      }
    }
    
    return emptyColsRemoved;
    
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