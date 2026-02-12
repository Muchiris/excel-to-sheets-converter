/**
 * @fileoverview Manifest Builder
 *
 * Combines outputs from all analyzer modules (excelParser, powerQueryExtractor,
 * slicerExtractor, vbaExtractor) into a unified JSON manifest that drives
 * the code generation pipeline.
 *
 * @module manifestBuilder
 */

'use strict';

const path = require('path');
const fs = require('fs');
const { parseExcel } = require('./excelParser');
const { extractPowerQuery } = require('./powerQueryExtractor');
const { extractSlicers } = require('./slicerExtractor');
const { extractVba } = require('./vbaExtractor');

/**
 * Builds a comprehensive analysis manifest for an Excel file.
 *
 * @param {string} filePath - Absolute path to the Excel file.
 * @returns {Promise<object>} The complete analysis manifest.
 */
async function buildManifest(filePath) {
  const startTime = Date.now();
  const fileName = path.basename(filePath);
  const fileStats = fs.statSync(filePath);

  console.log(`\n[Manifest Builder] Analyzing: ${fileName}`);
  console.log(`  File size: ${(fileStats.size / 1024).toFixed(1)} KB`);

  // ─── Run all extractors ───
  const errors = [];

  // 1. Excel structure (synchronous)
  console.log('  [1/4] Parsing Excel structure...');
  let excelData;
  try {
    excelData = parseExcel(filePath);
    console.log(`    ✓ ${excelData.sheets.length} sheet(s), ${excelData.tables.length} table(s), ${excelData.namedRanges.length} named range(s)`);
  } catch (e) {
    errors.push({ module: 'excelParser', error: e.message });
    excelData = { sheets: [], tables: [], namedRanges: [], charts: [], workbookMetadata: {} };
    console.log(`    ✗ Error: ${e.message}`);
  }

  // 2. Power Query (async)
  console.log('  [2/4] Extracting Power Query...');
  let pqData;
  try {
    pqData = await extractPowerQuery(filePath);
    if (pqData.connections.length > 0) {
      console.log(`    ✓ ${pqData.connections.length} connection(s) found`);
    } else {
      console.log('    · No Power Query connections detected');
    }
  } catch (e) {
    errors.push({ module: 'powerQueryExtractor', error: e.message });
    pqData = { connections: [], rawMCode: null };
    console.log(`    ✗ Error: ${e.message}`);
  }

  // 3. Slicers (async)
  console.log('  [3/4] Extracting Slicers...');
  let slicerData;
  try {
    slicerData = await extractSlicers(filePath);
    if (slicerData.length > 0) {
      console.log(`    ✓ ${slicerData.length} slicer(s) found`);
    } else {
      console.log('    · No slicers detected');
    }
  } catch (e) {
    errors.push({ module: 'slicerExtractor', error: e.message });
    slicerData = [];
    console.log(`    ✗ Error: ${e.message}`);
  }

  // 4. VBA (synchronous)
  console.log('  [4/4] Extracting VBA macros...');
  let vbaData;
  try {
    vbaData = extractVba(filePath);
    if (vbaData.hasVba) {
      console.log(`    ✓ VBA detected: ${vbaData.modules.length} module(s)`);
    } else {
      console.log('    · No VBA macros detected');
    }
  } catch (e) {
    errors.push({ module: 'vbaExtractor', error: e.message });
    vbaData = { hasVba: false, modules: [], rawBinarySize: null, error: e.message };
    console.log(`    ✗ Error: ${e.message}`);
  }

  // ─── Build unified manifest ───
  const manifest = {
    metadata: {
      filename: fileName,
      filePath: filePath,
      fileSize: fileStats.size,
      fileSizeFormatted: formatFileSize(fileStats.size),
      analyzedAt: new Date().toISOString(),
      analysisDurationMs: 0, // Set below
      version: '1.0.0',
    },

    sheets: excelData.sheets.map((sheet) => ({
      name: sheet.name,
      index: sheet.index,
      state: sheet.state,
      dimensions: sheet.dimensions,
      rowCount: sheet.rowCount,
      columnCount: sheet.columnCount,
      headers: sheet.headers,
      columnWidths: buildColumnWidthMap(sheet.columnWidths),
      hiddenColumns: sheet.hiddenColumns.map((h) => h.index + 1), // 1-based
      frozenRows: sheet.freezePanes ? sheet.freezePanes.frozenRows : 0,
      frozenCols: sheet.freezePanes ? sheet.freezePanes.frozenCols : 0,
      formulas: sheet.formulas,
      numberFormats: sheet.numberFormats,
      mergedCells: sheet.mergedCells,
      dataValidations: sheet.dataValidations,
      conditionalFormatting: sheet.conditionalFormatting,
      autoFilter: sheet.autoFilter,
    })),

    tables: excelData.tables.map((table) => ({
      name: table.name,
      sheet: table.sheet,
      ref: table.ref,
      style: table.style,
      columns: table.columns,
      autoFilter: table.autoFilter,
      totalRow: table.totalRow,
    })),

    vba: {
      hasVba: vbaData.hasVba,
      modules: vbaData.modules.map((mod) => ({
        name: mod.name,
        type: mod.type,
        code: mod.code,
        lineCount: mod.code ? mod.code.split('\n').length : 0,
      })),
      rawBinarySize: vbaData.rawBinarySize,
    },

    powerQuery: {
      hasConnections: pqData.connections.length > 0,
      connections: pqData.connections,
      rawMCode: pqData.rawMCode,
    },

    slicers: slicerData.map((slicer) => ({
      name: slicer.name,
      caption: slicer.caption,
      columnName: slicer.columnName,
      style: slicer.style,
      columnCount: slicer.columnCount,
      rowHeight: slicer.rowHeight,
      sortOrder: slicer.sortOrder,
      sourceTable: slicer.sourceTable,
    })),

    namedRanges: excelData.namedRanges,

    charts: excelData.charts,

    conversionNotes: [],

    errors: errors,
  };

  // ─── Calculate convertibility score ───
  const scoreResult = calculateConvertibilityScore(manifest);
  manifest.metadata.convertibilityScore = scoreResult.score;
  manifest.metadata.convertibilityGrade = scoreResult.grade;
  manifest.conversionNotes = scoreResult.notes;

  const duration = Date.now() - startTime;
  manifest.metadata.analysisDurationMs = duration;

  console.log(`\n[Manifest Builder] Analysis complete in ${duration}ms`);
  console.log(`  Convertibility: ${scoreResult.score}% (${scoreResult.grade})`);
  console.log(`  Notes: ${scoreResult.notes.length} conversion note(s)`);

  return manifest;
}

/**
 * Calculates a convertibility score (0-100%) based on the manifest contents.
 * Higher scores mean more features can be auto-converted.
 *
 * @param {object} manifest
 * @returns {{score: number, grade: string, notes: Array<{feature: string, status: string, note: string}>}}
 */
function calculateConvertibilityScore(manifest) {
  const notes = [];
  let totalWeight = 0;
  let achievedWeight = 0;

  // Feature: Sheet structure (weight: 20)
  totalWeight += 20;
  if (manifest.sheets.length > 0) {
    achievedWeight += 20;
    notes.push({
      feature: 'Sheet Structure',
      status: 'full',
      note: `${manifest.sheets.length} sheet(s) — fully convertible`,
    });
  }

  // Feature: Column headers (weight: 10)
  totalWeight += 10;
  const hasHeaders = manifest.sheets.some((s) => s.headers.length > 0);
  if (hasHeaders) {
    achievedWeight += 10;
    notes.push({ feature: 'Column Headers', status: 'full', note: 'Fully convertible' });
  }

  // Feature: Formatting (weight: 15)
  totalWeight += 15;
  achievedWeight += 12; // Most formatting converts well
  notes.push({
    feature: 'Formatting',
    status: 'partial',
    note: 'Column widths, number formats, row banding — mostly convertible. Some conditional formatting may need manual review.',
  });

  // Feature: Formulas (weight: 15)
  totalWeight += 15;
  const formulaSheets = manifest.sheets.filter((s) => Object.keys(s.formulas).length > 0);
  if (formulaSheets.length > 0) {
    achievedWeight += 13; // Most Excel formulas work in GSheets
    notes.push({
      feature: 'Formulas',
      status: 'partial',
      note: `Formulas found in ${formulaSheets.length} sheet(s). Most Excel formulas are compatible with Google Sheets. Complex array formulas may need review.`,
    });
  } else {
    achievedWeight += 15;
    notes.push({ feature: 'Formulas', status: 'full', note: 'No formulas to convert' });
  }

  // Feature: VBA Macros (weight: 15)
  if (manifest.vba.hasVba) {
    totalWeight += 15;
    const moduleCount = manifest.vba.modules.length;
    const hasSimpleMacros = manifest.vba.modules.some(
      (m) => m.type === 'standard' && m.lineCount < 50
    );
    const hasComplexVba = manifest.vba.modules.some(
      (m) => m.type === 'form' || m.lineCount > 200 ||
        (m.code && (m.code.includes('UserForm') || m.code.includes('CreateObject') ||
          m.code.includes('API') || m.code.includes('Declare')))
    );

    if (hasComplexVba) {
      achievedWeight += 5;
      notes.push({
        feature: 'VBA Macros',
        status: 'partial',
        note: `${moduleCount} module(s) with complex VBA (UserForms, API calls). Partial auto-translation; manual review required.`,
      });
    } else if (hasSimpleMacros) {
      achievedWeight += 10;
      notes.push({
        feature: 'VBA Macros',
        status: 'partial',
        note: `${moduleCount} simple module(s). Auto-translation available for basic patterns.`,
      });
    } else {
      achievedWeight += 7;
      notes.push({
        feature: 'VBA Macros',
        status: 'partial',
        note: `${moduleCount} module(s). Auto-translation with manual review.`,
      });
    }
  }

  // Feature: Power Query (weight: 10)
  if (manifest.powerQuery.hasConnections) {
    totalWeight += 10;
    const connCount = manifest.powerQuery.connections.length;
    const hasCsvSource = manifest.powerQuery.connections.some(
      (c) => c.mCode && c.mCode.includes('Csv.Document')
    );
    const hasComplexPQ = manifest.powerQuery.connections.some(
      (c) => c.mCode && (c.mCode.includes('Table.Join') || c.mCode.includes('OData') ||
        c.mCode.includes('Sql.Database') || c.mCode.includes('Web.Contents'))
    );

    if (hasCsvSource && !hasComplexPQ) {
      achievedWeight += 8;
      notes.push({
        feature: 'Power Query',
        status: 'partial',
        note: `${connCount} connection(s) — CSV source detected. Auto-translation to GAS data loader available.`,
      });
    } else if (hasComplexPQ) {
      achievedWeight += 3;
      notes.push({
        feature: 'Power Query',
        status: 'limited',
        note: `${connCount} connection(s) with complex sources (SQL/OData/Web). Manual conversion required.`,
      });
    } else {
      achievedWeight += 5;
      notes.push({
        feature: 'Power Query',
        status: 'partial',
        note: `${connCount} connection(s). Partial auto-translation available.`,
      });
    }
  }

  // Feature: Slicers (weight: 10)
  if (manifest.slicers.length > 0) {
    totalWeight += 10;
    achievedWeight += 7;
    notes.push({
      feature: 'Slicers',
      status: 'partial',
      note: `${manifest.slicers.length} slicer(s). Converted to HTML sidebar with interactive filtering.`,
    });
  }

  // Feature: Tables (weight: 5)
  if (manifest.tables.length > 0) {
    totalWeight += 5;
    achievedWeight += 3;
    notes.push({
      feature: 'Tables',
      status: 'partial',
      note: `${manifest.tables.length} table(s). Converted to formatted ranges with banding + filters.`,
    });
  }

  // Feature: Data Validations (weight: 5)
  const dvSheets = manifest.sheets.filter((s) => s.dataValidations.length > 0);
  if (dvSheets.length > 0) {
    totalWeight += 5;
    achievedWeight += 4;
    notes.push({
      feature: 'Data Validations',
      status: 'partial',
      note: 'Most data validation rules are directly compatible.',
    });
  }

  // Feature: Named Ranges (weight: 3)
  if (manifest.namedRanges.length > 0) {
    totalWeight += 3;
    achievedWeight += 3;
    notes.push({
      feature: 'Named Ranges',
      status: 'full',
      note: `${manifest.namedRanges.length} named range(s) — fully convertible.`,
    });
  }

  // Feature: Charts (weight: 7)
  if (manifest.charts.length > 0) {
    totalWeight += 7;
    achievedWeight += 1;
    notes.push({
      feature: 'Charts',
      status: 'limited',
      note: `${manifest.charts.length} chart(s) detected. Charts require manual recreation in Google Sheets.`,
    });
  }

  // Calculate final score
  const score = totalWeight > 0 ? Math.round((achievedWeight / totalWeight) * 100) : 100;

  let grade;
  if (score >= 90) grade = 'Excellent';
  else if (score >= 75) grade = 'Good';
  else if (score >= 50) grade = 'Fair';
  else if (score >= 25) grade = 'Limited';
  else grade = 'Requires Manual Conversion';

  return { score, grade, notes };
}

/**
 * Converts column width array to a letter-indexed map.
 * @param {Array<{index: number, letter: string, width: number}>} widths
 * @returns {Object<string, number>}
 */
function buildColumnWidthMap(widths) {
  const map = {};
  for (const w of widths) {
    // Convert Excel character width to pixel approximation
    // Excel width unit ≈ 7.5 pixels per character
    map[w.letter] = Math.round(w.width * 7.5);
  }
  return map;
}

/**
 * Formats file size in human-readable form.
 * @param {number} bytes
 * @returns {string}
 */
function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

module.exports = { buildManifest };
