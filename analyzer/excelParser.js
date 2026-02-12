/**
 * @fileoverview Excel Parser Module
 *
 * Reads an Excel file using SheetJS (xlsx) and extracts comprehensive
 * structural information for conversion to Google Sheets. This includes
 * sheet metadata, column definitions, formulas, formatting, tables,
 * merged cells, data validations, conditional formatting, named ranges,
 * and chart detection.
 *
 * @module excelParser
 */

'use strict';

const XLSX = require('xlsx');

/**
 * Converts a zero-based column index to an Excel column letter (e.g., 0 -> "A", 25 -> "Z", 26 -> "AA").
 * @param {number} col - Zero-based column index.
 * @returns {string} The Excel column letter(s).
 */
function colIndexToLetter(col) {
  let letter = '';
  let temp = col;
  while (temp >= 0) {
    letter = String.fromCharCode((temp % 26) + 65) + letter;
    temp = Math.floor(temp / 26) - 1;
  }
  return letter;
}

/**
 * Extracts column header values from the first row of a worksheet.
 * @param {object} ws - SheetJS worksheet object.
 * @param {object} range - Decoded range object with s (start) and e (end).
 * @returns {Array<{index: number, letter: string, value: string|null}>}
 */
function extractColumnHeaders(ws, range) {
  const headers = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cellAddr = XLSX.utils.encode_cell({ r: range.s.r, c });
    const cell = ws[cellAddr];
    headers.push({
      index: c,
      letter: colIndexToLetter(c),
      value: cell ? String(cell.v) : null,
    });
  }
  return headers;
}

/**
 * Extracts non-default column width information and hidden column flags.
 * @param {object} ws - SheetJS worksheet object.
 * @returns {{widths: Array<{index: number, letter: string, width: number}>, hidden: Array<{index: number, letter: string}>}}
 */
function extractColumnInfo(ws) {
  const widths = [];
  const hidden = [];
  const cols = ws['!cols'] || [];

  for (let i = 0; i < cols.length; i++) {
    const col = cols[i];
    if (!col) continue;

    if (col.wch !== undefined && col.wch !== null) {
      widths.push({
        index: i,
        letter: colIndexToLetter(i),
        width: col.wch,
      });
    }

    if (col.hidden) {
      hidden.push({
        index: i,
        letter: colIndexToLetter(i),
      });
    }
  }

  return { widths, hidden };
}

/**
 * Extracts freeze pane (frozen rows/columns) settings from a worksheet.
 * SheetJS stores pane info in different properties depending on the file format.
 * @param {object} ws - SheetJS worksheet object.
 * @returns {{frozenRows: number, frozenCols: number}|null}
 */
function extractFreezePanes(ws) {
  // SheetJS uses '!freeze' for some formats
  if (ws['!freeze']) {
    const freeze = ws['!freeze'];
    return {
      frozenRows: freeze.ySplit || 0,
      frozenCols: freeze.xSplit || 0,
    };
  }

  // Some versions use '!panes'
  if (ws['!panes']) {
    const panes = ws['!panes'];
    if (Array.isArray(panes) && panes.length > 0) {
      const pane = panes[0];
      return {
        frozenRows: pane.ySplit || 0,
        frozenCols: pane.xSplit || 0,
      };
    }
  }

  // Try views property (XLSX format often stores freeze info here)
  if (ws['!views'] && Array.isArray(ws['!views'])) {
    for (const view of ws['!views']) {
      if (view.state === 'frozen' || view.ySplit || view.xSplit) {
        return {
          frozenRows: view.ySplit || 0,
          frozenCols: view.xSplit || 0,
        };
      }
    }
  }

  return null;
}

/**
 * Scans all cells in a worksheet to find unique formula patterns per column.
 * Groups identical formulas and notes the range of rows where each pattern appears.
 * @param {object} ws - SheetJS worksheet object.
 * @param {object} range - Decoded range object.
 * @returns {Object<string, Array<{formula: string, firstRow: number, lastRow: number, count: number}>>}
 *   A map from column letter to array of formula pattern objects.
 */
function extractFormulas(ws, range) {
  const formulasByCol = {};

  for (let c = range.s.c; c <= range.e.c; c++) {
    const colLetter = colIndexToLetter(c);
    const patterns = new Map();

    for (let r = range.s.r; r <= range.e.r; r++) {
      const cellAddr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[cellAddr];
      if (cell && cell.f) {
        // Normalize formula: replace row numbers with # to detect patterns
        const normalized = cell.f.replace(/\d+/g, '#');
        if (!patterns.has(normalized)) {
          patterns.set(normalized, {
            formula: cell.f,
            firstRow: r + 1,
            lastRow: r + 1,
            count: 0,
          });
        }
        const entry = patterns.get(normalized);
        entry.lastRow = r + 1;
        entry.count += 1;
      }
    }

    if (patterns.size > 0) {
      formulasByCol[colLetter] = Array.from(patterns.values());
    }
  }

  return formulasByCol;
}

/**
 * Extracts number format information per column by sampling cells.
 * @param {object} ws - SheetJS worksheet object.
 * @param {object} range - Decoded range object.
 * @returns {Object<string, string>} Map from column letter to the most common number format in that column.
 */
function extractNumberFormats(ws, range) {
  const formatsByCol = {};

  for (let c = range.s.c; c <= range.e.c; c++) {
    const colLetter = colIndexToLetter(c);
    const fmtCounts = new Map();

    for (let r = range.s.r; r <= range.e.r; r++) {
      const cellAddr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[cellAddr];
      if (cell && cell.z && cell.z !== 'General') {
        const count = fmtCounts.get(cell.z) || 0;
        fmtCounts.set(cell.z, count + 1);
      }
    }

    if (fmtCounts.size > 0) {
      // Pick the most common format for this column
      let bestFmt = null;
      let bestCount = 0;
      for (const [fmt, count] of fmtCounts.entries()) {
        if (count > bestCount) {
          bestFmt = fmt;
          bestCount = count;
        }
      }
      formatsByCol[colLetter] = bestFmt;
    }
  }

  return formatsByCol;
}

/**
 * Extracts merged cell ranges from a worksheet.
 * @param {object} ws - SheetJS worksheet object.
 * @returns {Array<{range: string, startRow: number, startCol: number, endRow: number, endCol: number}>}
 */
function extractMergedCells(ws) {
  const merges = ws['!merges'] || [];
  return merges.map((merge) => ({
    range: XLSX.utils.encode_range(merge),
    startRow: merge.s.r + 1,
    startCol: merge.s.c,
    endRow: merge.e.r + 1,
    endCol: merge.e.c,
    startColLetter: colIndexToLetter(merge.s.c),
    endColLetter: colIndexToLetter(merge.e.c),
  }));
}

/**
 * Extracts data validation rules from a worksheet.
 * @param {object} ws - SheetJS worksheet object.
 * @returns {Array<object>} Array of data validation configuration objects.
 */
function extractDataValidations(ws) {
  const validations = [];

  // SheetJS stores data validations in '!dataValidation' (array)
  const dvList = ws['!dataValidation'] || ws['!dataValidations'] || [];

  if (Array.isArray(dvList)) {
    for (const dv of dvList) {
      validations.push({
        range: dv.sqref || dv.ref || 'unknown',
        type: dv.type || 'unknown',
        operator: dv.operator || null,
        formula1: dv.formula1 || null,
        formula2: dv.formula2 || null,
        allowBlank: dv.allowBlank !== false,
        showInputMessage: dv.showInputMessage !== false,
        showErrorMessage: dv.showErrorMessage !== false,
        errorTitle: dv.errorTitle || null,
        error: dv.error || null,
        promptTitle: dv.promptTitle || null,
        prompt: dv.prompt || null,
      });
    }
  }

  return validations;
}

/**
 * Extracts conditional formatting rules from a worksheet.
 * @param {object} ws - SheetJS worksheet object.
 * @returns {Array<object>} Array of conditional formatting rule objects.
 */
function extractConditionalFormatting(ws) {
  const cfRules = [];

  // SheetJS stores conditional formatting in '!condfmt'
  const cfList = ws['!condfmt'] || ws['!conditionalFormatting'] || [];

  if (Array.isArray(cfList)) {
    for (const cf of cfList) {
      const rules = cf.rules || [cf];
      const sqref = cf.sqref || cf.ref || 'unknown';

      for (const rule of rules) {
        cfRules.push({
          range: sqref,
          type: rule.type || 'unknown',
          priority: rule.priority || null,
          operator: rule.operator || null,
          formula: rule.formula || rule.formula1 || null,
          style: rule.style || rule.dxf || null,
          stopIfTrue: rule.stopIfTrue || false,
        });
      }
    }
  }

  return cfRules;
}

/**
 * Extracts table definitions from the workbook and worksheets.
 * @param {object} wb - SheetJS workbook object.
 * @returns {Array<object>} Array of table definition objects.
 */
function extractTables(wb) {
  const tables = [];

  // SheetJS stores table info in various places depending on version
  // Check workbook-level Tables property
  if (wb.Tables) {
    for (const table of wb.Tables) {
      tables.push({
        name: table.name || table.Name || 'unknown',
        sheet: table.Sheet || null,
        ref: table.ref || table.Ref || null,
        style: table.style || table.TableStyleInfo || null,
        columns: (table.columns || table.Columns || []).map((col) => ({
          name: col.name || col.Name || 'unknown',
          id: col.id || col.Id || null,
        })),
        autoFilter: table.autoFilter || table.AutoFilter || null,
        totalRow: table.totalsRowShown || false,
      });
    }
  }

  // Also check per-sheet for autofilter as table-like structure
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (ws['!autofilter']) {
      const af = ws['!autofilter'];
      // Only add if not already captured as a table
      const alreadyExists = tables.some(
        (t) => t.sheet === sheetName && t.ref === af.ref
      );
      if (!alreadyExists) {
        tables.push({
          name: `AutoFilter_${sheetName}`,
          sheet: sheetName,
          ref: af.ref,
          style: null,
          columns: [],
          autoFilter: af,
          totalRow: false,
          isAutoFilter: true,
        });
      }
    }
  }

  return tables;
}

/**
 * Extracts named ranges (defined names) from the workbook.
 * @param {object} wb - SheetJS workbook object.
 * @returns {Array<{name: string, ref: string, scope: string|null, comment: string|null}>}
 */
function extractNamedRanges(wb) {
  const namedRanges = [];

  // SheetJS stores defined names in Workbook.Names or wb.Workbook.Names
  const names =
    (wb.Workbook && wb.Workbook.Names) || wb.DefinedNames || wb.Names || [];

  for (const n of names) {
    // Skip internal/hidden names that start with _xlfn or _xlnm
    const name = n.Name || n.name || '';
    if (name.startsWith('_xlfn') || name.startsWith('_xlnm')) continue;

    namedRanges.push({
      name: name,
      ref: n.Ref || n.ref || n.Formula || null,
      scope: n.Sheet != null ? wb.SheetNames[n.Sheet] || String(n.Sheet) : 'Workbook',
      comment: n.Comment || null,
    });
  }

  return namedRanges;
}

/**
 * Detects the presence of charts in the workbook.
 * SheetJS has limited chart support; we detect them via the workbook metadata.
 * @param {object} wb - SheetJS workbook object.
 * @returns {Array<{sheet: string, detected: boolean}>}
 */
function detectCharts(wb) {
  const charts = [];

  // Check if workbook files list references chart parts
  if (wb.Workbook && wb.Workbook.Sheets) {
    for (const sheetMeta of wb.Workbook.Sheets) {
      if (
        sheetMeta.CodeName &&
        sheetMeta.CodeName.toLowerCase().includes('chart')
      ) {
        charts.push({
          sheet: sheetMeta.name || sheetMeta.Name || 'unknown',
          type: 'chartSheet',
          detected: true,
        });
      }
    }
  }

  // Check sheet types for chart sheets
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    // SheetJS may flag chart sheets differently
    if (ws['!type'] === 'chart') {
      const alreadyDetected = charts.some((c) => c.sheet === sheetName);
      if (!alreadyDetected) {
        charts.push({
          sheet: sheetName,
          type: 'chartSheet',
          detected: true,
        });
      }
    }
  }

  // Check workbook-level chart references in the files manifest
  if (wb.Directory) {
    for (const path of Object.keys(wb.Directory)) {
      if (path.includes('chart') || path.includes('Chart')) {
        charts.push({
          path: path,
          type: 'embeddedChart',
          detected: true,
        });
      }
    }
  }

  return charts;
}

/**
 * Parses an Excel file and extracts comprehensive structural information.
 *
 * @param {string} filePath - Absolute path to the Excel file (.xlsx, .xlsm, .xls).
 * @returns {{
 *   sheets: Array<object>,
 *   tables: Array<object>,
 *   namedRanges: Array<object>,
 *   charts: Array<object>,
 *   workbookMetadata: object
 * }}
 * @throws {Error} If the file cannot be read or parsed.
 */
function parseExcel(filePath) {
  const wb = XLSX.readFile(filePath, {
    cellFormula: true,
    cellStyles: true,
    cellDates: true,
    bookVBA: true,
    WTF: false,
  });

  const sheets = [];

  for (let i = 0; i < wb.SheetNames.length; i++) {
    const sheetName = wb.SheetNames[i];
    const ws = wb.Sheets[sheetName];

    // Determine sheet state (visible, hidden, very hidden)
    let state = 'visible';
    if (wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[i]) {
      const sheetMeta = wb.Workbook.Sheets[i];
      if (sheetMeta.Hidden === 1) state = 'hidden';
      else if (sheetMeta.Hidden === 2) state = 'veryHidden';
    }

    // Decode used range
    const ref = ws['!ref'];
    if (!ref) {
      // Empty sheet
      sheets.push({
        name: sheetName,
        index: i,
        state: state,
        dimensions: null,
        rowCount: 0,
        columnCount: 0,
        headers: [],
        columnWidths: [],
        hiddenColumns: [],
        freezePanes: null,
        formulas: {},
        numberFormats: {},
        mergedCells: [],
        dataValidations: [],
        conditionalFormatting: [],
        autoFilter: null,
      });
      continue;
    }

    const range = XLSX.utils.decode_range(ref);
    const rowCount = range.e.r - range.s.r + 1;
    const colCount = range.e.c - range.s.c + 1;

    // Extract all sub-structures
    const headers = extractColumnHeaders(ws, range);
    const colInfo = extractColumnInfo(ws);
    const freezePanes = extractFreezePanes(ws);
    const formulas = extractFormulas(ws, range);
    const numberFormats = extractNumberFormats(ws, range);
    const mergedCells = extractMergedCells(ws);
    const dataValidations = extractDataValidations(ws);
    const conditionalFormatting = extractConditionalFormatting(ws);
    const autoFilter = ws['!autofilter'] || null;

    sheets.push({
      name: sheetName,
      index: i,
      state: state,
      dimensions: ref,
      rowCount: rowCount,
      columnCount: colCount,
      headers: headers,
      columnWidths: colInfo.widths,
      hiddenColumns: colInfo.hidden,
      freezePanes: freezePanes,
      formulas: formulas,
      numberFormats: numberFormats,
      mergedCells: mergedCells,
      dataValidations: dataValidations,
      conditionalFormatting: conditionalFormatting,
      autoFilter: autoFilter,
    });
  }

  const tables = extractTables(wb);
  const namedRanges = extractNamedRanges(wb);
  const charts = detectCharts(wb);

  // Workbook-level metadata
  const workbookMetadata = {
    sheetCount: wb.SheetNames.length,
    sheetNames: wb.SheetNames,
    hasVba: !!wb.vbaraw,
    definedNamesCount: namedRanges.length,
    author: (wb.Props && wb.Props.Author) || null,
    lastAuthor: (wb.Props && wb.Props.LastAuthor) || null,
    created: (wb.Props && wb.Props.CreatedDate) || null,
    modified: (wb.Props && wb.Props.ModifiedDate) || null,
    application: (wb.Props && wb.Props.Application) || null,
  };

  return {
    sheets,
    tables,
    namedRanges,
    charts,
    workbookMetadata,
  };
}

module.exports = { parseExcel };
