/**
 * ============================================================================
 * SHEET BUILDER — Creates and formats Google Sheets from manifests
 * ============================================================================
 * Takes an analysis manifest and builds the actual Google Sheet with
 * correct structure, formatting, data, formulas, and filters.
 * ============================================================================
 */

/**
 * Builds a complete Google Sheet from an analysis manifest.
 *
 * @param {object} manifest - The analysis manifest.
 * @param {string} [spreadsheetId] - Optional existing spreadsheet ID. Creates new if omitted.
 * @param {Object<string, Array<Array>>} [sheetDataMap] - Optional map of sheet name → data rows.
 * @returns {{spreadsheetUrl: string, spreadsheetId: string, sheetsCreated: number}}
 */
function buildSheetFromManifest(manifest, spreadsheetId, sheetDataMap) {
  let ss;

  if (spreadsheetId) {
    ss = SpreadsheetApp.openById(spreadsheetId);
  } else {
    const name = manifest.metadata.filename.replace(/\.[^.]+$/, '');
    ss = SpreadsheetApp.create(name);
  }

  const sheetsCreated = [];

  // Create each sheet
  for (let i = 0; i < manifest.sheets.length; i++) {
    const sheetManifest = manifest.sheets[i];

    // Skip hidden/very hidden sheets
    if (sheetManifest.state === 'veryHidden') continue;

    const sheet = createSheetStructure_(ss, sheetManifest, i);

    // Import data if available
    if (sheetDataMap && sheetDataMap[sheetManifest.name]) {
      importSheetData_(sheet, sheetDataMap[sheetManifest.name]);
    }

    // Apply formulas after data import (so row references are correct)
    applySheetFormulas_(sheet, sheetManifest);

    // Apply formatting (banding, number formats, etc.)
    applySheetFormatting_(sheet, sheetManifest);

    // Apply filters
    applySheetFilters_(sheet, sheetManifest);

    sheetsCreated.push(sheetManifest.name);
  }

  // Remove default Sheet1 if we created other sheets
  if (sheetsCreated.length > 0) {
    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && ss.getSheets().length > 1) {
      try { ss.deleteSheet(defaultSheet); } catch (e) {}
    }
  }

  return {
    spreadsheetUrl: ss.getUrl(),
    spreadsheetId: ss.getId(),
    sheetsCreated: sheetsCreated.length,
  };
}


/**
 * Creates a sheet with headers and basic structure.
 */
function createSheetStructure_(ss, sheetManifest, index) {
  let sheet = ss.getSheetByName(sheetManifest.name);

  if (!sheet) {
    sheet = ss.insertSheet(sheetManifest.name, index);
  }

  // Set headers
  if (sheetManifest.headers && sheetManifest.headers.length > 0) {
    const headerValues = sheetManifest.headers.map(function(h) {
      return h.value || '';
    });
    sheet.getRange(1, 1, 1, headerValues.length).setValues([headerValues]);
  }

  // Set column widths
  const widths = sheetManifest.columnWidths || {};
  for (const colLetter in widths) {
    const colIdx = letterToColNum_(colLetter);
    if (colIdx > 0 && widths[colLetter] > 0) {
      sheet.setColumnWidth(colIdx, widths[colLetter]);
    }
  }

  // Hide columns
  if (sheetManifest.hiddenColumns) {
    for (let h = 0; h < sheetManifest.hiddenColumns.length; h++) {
      const col = sheetManifest.hiddenColumns[h];
      if (col > 0) {
        sheet.hideColumns(col);
      }
    }
  }

  // Freeze rows
  if (sheetManifest.frozenRows > 0) {
    sheet.setFrozenRows(sheetManifest.frozenRows);
  }
  if (sheetManifest.frozenCols > 0) {
    sheet.setFrozenColumns(sheetManifest.frozenCols);
  }

  // Merged cells
  if (sheetManifest.mergedCells) {
    for (let m = 0; m < sheetManifest.mergedCells.length; m++) {
      const merge = sheetManifest.mergedCells[m];
      try {
        sheet.getRange(merge.range).merge();
      } catch (e) {
        Logger.log('Could not merge: ' + merge.range + ' — ' + e.message);
      }
    }
  }

  return sheet;
}


/**
 * Applies formatting to a sheet based on manifest.
 */
function applySheetFormatting_(sheet, sheetManifest) {
  const colCount = sheetManifest.headers ? sheetManifest.headers.length : sheetManifest.columnCount || 1;

  // Find matching table style
  const colors = getTableColors_(sheetManifest);

  // Format headers
  const headerRange = sheet.getRange(1, 1, 1, colCount);
  headerRange
    .setBackground(colors.headerBg)
    .setFontColor(colors.headerFg)
    .setFontFamily('Calibri')
    .setFontSize(11)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 25);

  // Use actual row count from sheet (in case data was imported)
  const actualLastRow = sheet.getLastRow();
  const rowCount = actualLastRow > 1 ? actualLastRow - 1 : 0;
  if (rowCount > 0 && sheetManifest.numberFormats) {
    for (const colLetter in sheetManifest.numberFormats) {
      const colIdx = letterToColNum_(colLetter);
      const fmt = sheetManifest.numberFormats[colLetter];
      if (colIdx > 0 && fmt) {
        try {
          sheet.getRange(2, colIdx, rowCount, 1).setNumberFormat(fmt);
        } catch (e) {
          Logger.log('Format error for column ' + colLetter + ': ' + e.message);
        }
      }
    }
  }

  // Apply row banding
  if (rowCount > 0) {
    const bandings = sheet.getBandings();
    for (const b of bandings) { b.remove(); }

    const dataRange = sheet.getRange(2, 1, rowCount, colCount);
    dataRange.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY)
      .setHeaderRowColor(null)
      .setFirstRowColor(colors.stripe2)
      .setSecondRowColor(colors.stripe1);
  }

  // Set font for all data
  if (rowCount > 0) {
    sheet.getRange(2, 1, rowCount, colCount)
      .setFontFamily('Calibri')
      .setFontSize(11);
  }
}


/**
 * Applies filters to a sheet based on manifest.
 */
function applySheetFilters_(sheet, sheetManifest) {
  if (!sheetManifest.autoFilter) return;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow < 2 || lastCol < 1) return;

  try {
    // Remove existing filter
    const existingFilter = sheet.getFilter();
    if (existingFilter) {
      existingFilter.remove();
    }

    // Create new filter
    const range = sheet.getRange(1, 1, lastRow, lastCol);
    range.createFilter();
  } catch (e) {
    Logger.log('Filter error: ' + e.message);
  }
}


/**
 * Imports data into a sheet.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Array<Array>} data - 2D array of data (without headers).
 */
function importSheetData_(sheet, data) {
  if (!data || data.length === 0) return;

  const colCount = data[0].length;
  sheet.getRange(2, 1, data.length, colCount).setValues(data);
}


/**
 * Applies calculated column formulas from the manifest.
 */
function applySheetFormulas_(sheet, sheetManifest) {
  const formulas = sheetManifest.formulas || {};
  const rowCount = sheet.getLastRow() - 1;

  if (rowCount <= 0) return;

  for (const colLetter in formulas) {
    const patterns = formulas[colLetter];
    if (!patterns || patterns.length === 0) continue;

    const colIdx = letterToColNum_(colLetter);
    const formula = patterns[0].formula;

    // Set formulas for all data rows
    const formulaArray = [];
    for (let i = 2; i <= rowCount + 1; i++) {
      // Replace row numbers in the formula template
      const rowFormula = formula.replace(/(\$?[A-Z]+)(\d+)/g, function(match, col, row) {
        const rowNum = parseInt(row);
        if (rowNum === patterns[0].firstRow) {
          return col + i;
        }
        return match;
      });
      formulaArray.push(['=' + rowFormula]);
    }

    sheet.getRange(2, colIdx, rowCount, 1).setFormulas(formulaArray);
  }
}


// ===== Utility Functions =====

/**
 * Gets table colors based on manifest table/style info.
 */
function getTableColors_(sheetManifest) {
  const defaultColors = {
    headerBg: '#4472C4',
    headerFg: '#FFFFFF',
    stripe1: '#D6E4F0',
    stripe2: '#FFFFFF',
  };

  // This function can be extended to support more table styles
  return defaultColors;
}

/**
 * Converts column letter to 1-based column number.
 */
function letterToColNum_(letter) {
  if (!letter || typeof letter !== 'string') return 0;
  let num = 0;
  for (let i = 0; i < letter.length; i++) {
    num = num * 26 + (letter.charCodeAt(i) - 64);
  }
  return num;
}
