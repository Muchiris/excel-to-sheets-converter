/**
 * ============================================================================
 * VALIDATION ENGINE — Runs validation and produces reports
 * ============================================================================
 * Executes validation tests against a converted Google Sheet using the
 * original manifest as the ground truth. Produces HTML reports and
 * exports comparison sheets.
 * ============================================================================
 */

/**
 * Runs validation on a converted spreadsheet using the manifest.
 *
 * @param {object} manifest - The analysis manifest (ground truth).
 * @param {string} [spreadsheetId] - The converted spreadsheet ID. Uses active if omitted.
 * @returns {{passed: number, failed: number, warnings: number, report: string, details: Array}}
 */
function runValidationFromManifest(manifest, spreadsheetId) {
  const ss = spreadsheetId
    ? SpreadsheetApp.openById(spreadsheetId)
    : SpreadsheetApp.getActiveSpreadsheet();

  const results = {
    passed: 0,
    failed: 0,
    warnings: 0,
    report: '',
    details: [],
  };

  // Run tests for each sheet
  for (let i = 0; i < manifest.sheets.length; i++) {
    const sheetManifest = manifest.sheets[i];
    if (sheetManifest.state === 'veryHidden') continue;

    const sheet = ss.getSheetByName(sheetManifest.name);
    if (!sheet) {
      results.details.push({
        test: 'Sheet Exists: ' + sheetManifest.name,
        status: 'FAIL',
        message: 'Sheet not found',
      });
      results.failed++;
      continue;
    }

    // Test: Sheet exists
    addResult_(results, 'Sheet Exists: ' + sheetManifest.name, 'PASS', 'Sheet found');

    // Test: Headers
    if (sheetManifest.headers && sheetManifest.headers.length > 0) {
      const actualHeaders = sheet.getRange(1, 1, 1, sheetManifest.headers.length).getValues()[0];
      const expectedHeaders = sheetManifest.headers.map(function(h) { return h.value; });

      let headerMatch = true;
      for (let h = 0; h < expectedHeaders.length; h++) {
        if (actualHeaders[h] !== expectedHeaders[h]) {
          headerMatch = false;
          addResult_(results, 'Header ' + (h+1) + ' in ' + sheetManifest.name, 'FAIL',
            'Expected "' + expectedHeaders[h] + '", got "' + actualHeaders[h] + '"');
        }
      }
      if (headerMatch) {
        addResult_(results, 'Headers in ' + sheetManifest.name, 'PASS',
          expectedHeaders.length + ' headers match');
      }
    }

    // Test: Row count
    const lastRow = sheet.getLastRow();
    const dataRows = lastRow > 1 ? lastRow - 1 : 0;
    const expectedRows = sheetManifest.rowCount > 1 ? sheetManifest.rowCount - 1 : 0;

    if (expectedRows > 0) {
      if (dataRows === expectedRows) {
        addResult_(results, 'Row Count: ' + sheetManifest.name, 'PASS',
          dataRows + ' rows (matches expected)');
      } else {
        addResult_(results, 'Row Count: ' + sheetManifest.name, 'WARN',
          dataRows + ' rows (expected ' + expectedRows + ')');
      }
    } else {
      addResult_(results, 'Row Count: ' + sheetManifest.name, 'INFO',
        dataRows + ' data rows');
    }

    // Test: Column count
    const lastCol = sheet.getLastColumn();
    if (lastCol >= sheetManifest.headers.length) {
      addResult_(results, 'Column Count: ' + sheetManifest.name, 'PASS',
        lastCol + ' columns');
    } else {
      addResult_(results, 'Column Count: ' + sheetManifest.name, 'FAIL',
        lastCol + ' columns (expected >= ' + sheetManifest.headers.length + ')');
    }

    // Test: Hidden columns
    if (sheetManifest.hiddenColumns) {
      for (let hc = 0; hc < sheetManifest.hiddenColumns.length; hc++) {
        const col = sheetManifest.hiddenColumns[hc];
        if (sheet.isColumnHiddenByUser(col)) {
          addResult_(results, 'Hidden Column ' + col + ': ' + sheetManifest.name, 'PASS', 'Hidden');
        } else {
          addResult_(results, 'Hidden Column ' + col + ': ' + sheetManifest.name, 'WARN',
            'Not hidden (should be hidden)');
        }
      }
    }

    // Test: Frozen rows
    if (sheetManifest.frozenRows > 0) {
      if (sheet.getFrozenRows() === sheetManifest.frozenRows) {
        addResult_(results, 'Frozen Rows: ' + sheetManifest.name, 'PASS',
          sheetManifest.frozenRows + ' row(s) frozen');
      } else {
        addResult_(results, 'Frozen Rows: ' + sheetManifest.name, 'WARN',
          sheet.getFrozenRows() + ' frozen (expected ' + sheetManifest.frozenRows + ')');
      }
    }

    // Test: Filter
    if (sheetManifest.autoFilter) {
      const filter = sheet.getFilter();
      if (filter) {
        addResult_(results, 'Filter: ' + sheetManifest.name, 'PASS', 'Filter active');
      } else {
        addResult_(results, 'Filter: ' + sheetManifest.name, 'WARN', 'No filter active');
      }
    }
  }

  // Test: Slicer sidebar availability
  if (manifest.slicers && manifest.slicers.length > 0) {
    addResult_(results, 'Slicers', 'INFO',
      manifest.slicers.length + ' slicer(s) configured (HTML sidebar)');
  }

  // Test: VBA conversion
  if (manifest.vba && manifest.vba.hasVba) {
    addResult_(results, 'VBA Macros', 'INFO',
      manifest.vba.modules.length + ' module(s) — translated to Apps Script');
  }

  // Test: Power Query conversion
  if (manifest.powerQuery && manifest.powerQuery.hasConnections) {
    addResult_(results, 'Power Query', 'INFO',
      manifest.powerQuery.connections.length + ' connection(s) — translated to GAS data loaders');
  }

  // Build report string
  results.report = buildReportString_(results);

  return results;
}


/**
 * Generates a conversion report showing what was converted, adjusted, or failed.
 */
function generateConversionReport(manifest) {
  const report = [];

  report.push('═══════════════════════════════════════════════════');
  report.push('  CONVERSION REPORT: ' + manifest.metadata.filename);
  report.push('═══════════════════════════════════════════════════');
  report.push('');
  report.push('Convertibility Score: ' + manifest.metadata.convertibilityScore + '% (' + manifest.metadata.convertibilityGrade + ')');
  report.push('');

  // Feature breakdown
  report.push('─── Feature Breakdown ───');
  if (manifest.conversionNotes) {
    for (let i = 0; i < manifest.conversionNotes.length; i++) {
      const note = manifest.conversionNotes[i];
      const icon = note.status === 'full' ? '✅' :
                   note.status === 'partial' ? '⚠️' :
                   note.status === 'limited' ? '❌' : '·';
      report.push('  ' + icon + ' ' + note.feature + ': ' + note.note);
    }
  }

  report.push('');
  report.push('─── Sheets ───');
  for (let s = 0; s < manifest.sheets.length; s++) {
    const sheet = manifest.sheets[s];
    report.push('  • ' + sheet.name + ' (' + sheet.rowCount + ' rows × ' + sheet.columnCount + ' cols)');
  }

  if (manifest.slicers.length > 0) {
    report.push('');
    report.push('─── Slicers ───');
    for (let sl = 0; sl < manifest.slicers.length; sl++) {
      const slicer = manifest.slicers[sl];
      report.push('  • ' + slicer.caption + ' (' + slicer.columnCount + '-col grid, style: ' + slicer.style + ')');
    }
  }

  if (manifest.vba.hasVba) {
    report.push('');
    report.push('─── VBA Modules ───');
    for (let v = 0; v < manifest.vba.modules.length; v++) {
      const mod = manifest.vba.modules[v];
      report.push('  • ' + mod.name + ' (' + mod.type + ', ' + mod.lineCount + ' lines)');
    }
  }

  if (manifest.errors && manifest.errors.length > 0) {
    report.push('');
    report.push('─── Errors ───');
    for (let e = 0; e < manifest.errors.length; e++) {
      report.push('  ❌ ' + manifest.errors[e].module + ': ' + manifest.errors[e].error);
    }
  }

  return report.join('\n');
}


/**
 * Shows the validation report in a modal dialog.
 */
function showValidationReport(manifest, spreadsheetId) {
  const results = runValidationFromManifest(manifest, spreadsheetId);

  const html = HtmlService.createHtmlOutput(
    '<pre style="font-family:Consolas,monospace;font-size:12px;white-space:pre-wrap;padding:10px;">' +
    results.report
      .replace(/PASS/g, '<span style="color:green;font-weight:bold">PASS</span>')
      .replace(/FAIL/g, '<span style="color:red;font-weight:bold">FAIL</span>')
      .replace(/WARN/g, '<span style="color:orange;font-weight:bold">WARN</span>') +
    '</pre>'
  ).setWidth(700).setHeight(600);

  SpreadsheetApp.getUi().showModalDialog(html, 'Validation Report');
}


// ===== Helper Functions =====

function addResult_(results, testName, status, message) {
  results.details.push({
    test: testName,
    status: status,
    message: message,
  });

  if (status === 'PASS') results.passed++;
  else if (status === 'FAIL') results.failed++;
  else if (status === 'WARN') results.warnings++;
}

function buildReportString_(results) {
  const lines = [];

  lines.push('═══════════════════════════════════════');
  lines.push('  VALIDATION RESULTS');
  lines.push('═══════════════════════════════════════');
  lines.push('');

  for (let i = 0; i < results.details.length; i++) {
    const d = results.details[i];
    lines.push('  ' + d.status + ': ' + d.test);
    if (d.message) {
      lines.push('        ' + d.message);
    }
  }

  lines.push('');
  lines.push('═══════════════════════════════════════');
  lines.push('  SUMMARY: ' + results.passed + ' passed, ' + results.failed + ' failed, ' + results.warnings + ' warnings');
  lines.push('═══════════════════════════════════════');

  return lines.join('\n');
}
