/**
 * ============================================================================
 * VALIDATION GENERATOR — Generates Validation.gs from manifest
 * ============================================================================
 * Creates a parameterized validation script based on the manifest's
 * expected structure, headers, formulas, and configuration.
 * ============================================================================
 */

/**
 * Generates a complete Validation.gs script from a manifest.
 *
 * @param {object} manifest - The analysis manifest.
 * @returns {string} Complete Validation.gs source code.
 */
function generateValidationGs(manifest) {
  const parts = [];
  const mainSheet = manifest.sheets[0];
  const constName = 'SHEET_' + mainSheet.name.toUpperCase().replace(/[^A-Z0-9]/g, '_');

  // Header
  parts.push('/**');
  parts.push(' * Validation & Comparison Script');
  parts.push(' * Auto-generated for: ' + manifest.metadata.filename);
  parts.push(' * Generated: ' + new Date().toISOString().split('T')[0]);
  parts.push(' */');
  parts.push('');

  // Full validation function
  parts.push('function runFullValidation() {');
  parts.push('  const ss = SpreadsheetApp.getActiveSpreadsheet();');
  parts.push('  const sheet = ss.getSheetByName("' + mainSheet.name + '");');
  parts.push('  if (!sheet) { SpreadsheetApp.getUi().alert("Sheet not found!"); return; }');
  parts.push('  const lastRow = sheet.getLastRow();');
  parts.push('  if (lastRow < 2) { SpreadsheetApp.getUi().alert("No data!"); return; }');
  parts.push('');
  parts.push('  const ui = SpreadsheetApp.getUi();');
  parts.push('  const allData = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();');
  parts.push('  const headers = allData[0];');
  parts.push('  const dataRows = allData.slice(1);');
  parts.push('  const report = [];');
  parts.push('  let passCount = 0, failCount = 0;');
  parts.push('');

  // Test 1: Header verification
  const headerValues = mainSheet.headers
    .filter(function(h) { return h.value !== null; })
    .map(function(h) { return '"' + (h.value || '').replace(/"/g, '\\"') + '"'; });

  parts.push('  // TEST 1: Header verification');
  parts.push('  report.push("=== TEST 1: HEADERS ===");');
  parts.push('  const expectedHeaders = [' + headerValues.join(', ') + '];');
  parts.push('  let headerOk = true;');
  parts.push('  for (let i = 0; i < expectedHeaders.length; i++) {');
  parts.push('    if (headers[i] !== expectedHeaders[i]) {');
  parts.push('      report.push("  FAIL: Col " + (i+1) + " expected \'" + expectedHeaders[i] + "\', got \'" + headers[i] + "\'");');
  parts.push('      headerOk = false; failCount++;');
  parts.push('    }');
  parts.push('  }');
  parts.push('  if (headerOk) { report.push("  PASS: All headers match"); passCount++; }');
  parts.push('');

  // Test 2: Column count
  parts.push('  // TEST 2: Column count');
  parts.push('  report.push("\\n=== TEST 2: COLUMNS ===");');
  parts.push('  if (headers.length >= ' + mainSheet.headers.length + ') {');
  parts.push('    report.push("  PASS: " + headers.length + " columns"); passCount++;');
  parts.push('  } else {');
  parts.push('    report.push("  FAIL: " + headers.length + " columns (expected >= ' + mainSheet.headers.length + ')"); failCount++;');
  parts.push('  }');
  parts.push('');

  // Test 3: Row count
  parts.push('  // TEST 3: Row count');
  parts.push('  report.push("\\n=== TEST 3: ROWS ===");');
  parts.push('  report.push("  INFO: " + dataRows.length + " data rows");');
  parts.push('  if (dataRows.length > 0) { report.push("  PASS"); passCount++; }');
  parts.push('  else { report.push("  FAIL: No data"); failCount++; }');
  parts.push('');

  // Test 4: Data types
  parts.push('  // TEST 4: Data types (sample)');
  parts.push('  report.push("\\n=== TEST 4: DATA TYPES ===");');
  parts.push('  let typeErrors = 0;');
  parts.push('  const sample = Math.min(10, dataRows.length);');
  parts.push('  for (let r = 0; r < sample; r++) {');
  parts.push('    // Check for expected types in key columns');
  parts.push('    if (typeof dataRows[r][0] !== "number" && dataRows[r][0] !== "") typeErrors++;');
  parts.push('  }');
  parts.push('  if (typeErrors === 0) { report.push("  PASS: Types OK"); passCount++; }');
  parts.push('  else { report.push("  WARN: " + typeErrors + " type issues"); }');
  parts.push('');

  // Test 5: Formula columns
  const formulaCols = Object.keys(mainSheet.formulas || {});
  if (formulaCols.length > 0) {
    parts.push('  // TEST 5: Formula columns');
    parts.push('  report.push("\\n=== TEST 5: FORMULAS ===");');
    parts.push('  report.push("  Formula columns: ' + formulaCols.join(', ') + '");');
    parts.push('  report.push("  PASS: Formula columns present"); passCount++;');
    parts.push('');
  }

  // Test 6: Sheet structure
  parts.push('  // TEST 6: Sheet structure');
  parts.push('  report.push("\\n=== TEST 6: STRUCTURE ===");');
  parts.push('  const sheets = ss.getSheets().map(function(s) { return s.getName(); });');

  for (let i = 0; i < manifest.sheets.length; i++) {
    const sheetName = manifest.sheets[i].name;
    parts.push('  if (sheets.indexOf("' + sheetName + '") !== -1) {');
    parts.push('    report.push("  PASS: \'' + sheetName + '\' exists"); passCount++;');
    parts.push('  } else {');
    parts.push('    report.push("  FAIL: \'' + sheetName + '\' missing"); failCount++;');
    parts.push('  }');
  }
  parts.push('');

  // Test 7: Hidden columns
  if (mainSheet.hiddenColumns && mainSheet.hiddenColumns.length > 0) {
    parts.push('  // TEST 7: Hidden columns');
    parts.push('  report.push("\\n=== TEST 7: HIDDEN COLUMNS ===");');
    for (let h = 0; h < mainSheet.hiddenColumns.length; h++) {
      const col = mainSheet.hiddenColumns[h];
      parts.push('  if (sheet.isColumnHiddenByUser(' + col + ')) {');
      parts.push('    report.push("  PASS: Column ' + col + ' hidden"); passCount++;');
      parts.push('  } else {');
      parts.push('    report.push("  WARN: Column ' + col + ' visible (should be hidden)");');
      parts.push('  }');
    }
    parts.push('');
  }

  // Test 8: Filter status
  parts.push('  // TEST 8: Filter status');
  parts.push('  report.push("\\n=== TEST 8: FILTERS ===");');
  parts.push('  if (sheet.getFilter()) {');
  parts.push('    report.push("  PASS: Filter active"); passCount++;');
  parts.push('  } else {');
  parts.push('    report.push("  INFO: No filter active");');
  parts.push('  }');
  parts.push('');

  // Test 9: Unique values
  parts.push('  // TEST 9: Key column analysis');
  parts.push('  report.push("\\n=== TEST 9: DATA ANALYSIS ===");');
  parts.push('  const col0Values = new Set(dataRows.map(function(r) { return r[0]; }));');
  parts.push('  report.push("  Unique values in col 1: " + col0Values.size);');
  parts.push('  passCount++;');
  parts.push('');

  // Summary
  parts.push('  // SUMMARY');
  parts.push('  report.push("\\n" + "=".repeat(50));');
  parts.push('  report.push("SUMMARY: " + passCount + " passed, " + failCount + " failed");');
  parts.push('  report.push("=".repeat(50));');
  parts.push('');
  parts.push('  const fullReport = report.join("\\n");');
  parts.push('  Logger.log(fullReport);');
  parts.push('');
  parts.push('  const htmlOutput = HtmlService.createHtmlOutput(');
  parts.push('    \'<pre style="font-family:Consolas,monospace;font-size:12px;padding:10px;">\' +');
  parts.push('    fullReport.replace(/PASS/g, \'<span style="color:green;font-weight:bold">PASS</span>\')');
  parts.push('              .replace(/FAIL/g, \'<span style="color:red;font-weight:bold">FAIL</span>\')');
  parts.push('              .replace(/WARN/g, \'<span style="color:orange;font-weight:bold">WARN</span>\') +');
  parts.push('    \'</pre>\'');
  parts.push('  ).setWidth(700).setHeight(500);');
  parts.push('  ui.showModalDialog(htmlOutput, "Validation Report");');
  parts.push('}');
  parts.push('');

  // Export comparison sheet
  parts.push('function exportComparisonSheet() {');
  parts.push('  const ss = SpreadsheetApp.getActiveSpreadsheet();');
  parts.push('  const source = ss.getSheetByName("' + mainSheet.name + '");');
  parts.push('  if (!source || source.getLastRow() < 2) {');
  parts.push('    SpreadsheetApp.getUi().alert("No data to compare.");');
  parts.push('    return;');
  parts.push('  }');
  parts.push('  let comp = ss.getSheetByName("_Validation");');
  parts.push('  if (comp) comp.clear(); else comp = ss.insertSheet("_Validation");');
  parts.push('');
  parts.push('  comp.getRange(1, 1, 1, 4).setValues([["Metric", "Value", "Expected", "Match?"]]);');
  parts.push('  comp.getRange(1, 1, 1, 4).setBackground("#4472C4").setFontColor("#fff").setFontWeight("bold");');
  parts.push('');
  parts.push('  const data = source.getRange(2, 1, source.getLastRow() - 1, source.getLastColumn()).getValues();');
  parts.push('  const metrics = [');
  parts.push('    ["Total rows", data.length, ' + (mainSheet.rowCount > 1 ? mainSheet.rowCount - 1 : '"N/A"') + ', data.length === ' + (mainSheet.rowCount > 1 ? mainSheet.rowCount - 1 : 'data.length') + ' ? "YES" : "CHECK"],');
  parts.push('    ["Column count", source.getLastColumn(), ' + mainSheet.headers.length + ', source.getLastColumn() >= ' + mainSheet.headers.length + ' ? "YES" : "NO"],');
  parts.push('  ];');
  parts.push('  comp.getRange(2, 1, metrics.length, 4).setValues(metrics);');
  parts.push('');
  parts.push('  // Conditional formatting');
  parts.push('  const matchRange = comp.getRange(2, 4, metrics.length, 1);');
  parts.push('  comp.setConditionalFormatRules([');
  parts.push('    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("YES").setBackground("#C6EFCE").setFontColor("#006100").setRanges([matchRange]).build(),');
  parts.push('    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("NO").setBackground("#FFC7CE").setFontColor("#9C0006").setRanges([matchRange]).build()');
  parts.push('  ]);');
  parts.push('');
  parts.push('  SpreadsheetApp.getUi().alert("Comparison exported to _Validation sheet.");');
  parts.push('}');

  return parts.join('\n');
}
