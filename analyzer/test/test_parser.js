/**
 * @fileoverview Basic test for the Excel analyzer pipeline.
 *
 * Runs buildManifest on a fixture or the POC Excel file and validates
 * the manifest has the expected structure.
 *
 * Usage: node test/test_parser.js
 */

'use strict';

const path = require('path');
const fs = require('fs');
const { buildManifest } = require('../manifestBuilder');

// ─── Test configuration ───
const FIXTURE_PATH = path.join(__dirname, 'fixtures', 'Controle PV filialen (1).xlsm');
const POC_PATH = '/Users/cicd/Downloads/filedevelopmentpoc/Controle PV filialen (1).xlsm';

let testFile;
if (fs.existsSync(FIXTURE_PATH)) {
  testFile = FIXTURE_PATH;
} else if (fs.existsSync(POC_PATH)) {
  testFile = POC_PATH;
} else {
  console.error('No test fixture found. Place an .xlsm file in test/fixtures/ or check POC path.');
  process.exit(1);
}

// ─── Test runner ───
let passed = 0;
let failed = 0;

function assert(condition, message) {
  if (condition) {
    console.log(`  ✅ PASS: ${message}`);
    passed++;
  } else {
    console.log(`  ❌ FAIL: ${message}`);
    failed++;
  }
}

async function runTests() {
  console.log('═══════════════════════════════════════════');
  console.log('  EXCEL ANALYZER TEST SUITE');
  console.log('═══════════════════════════════════════════');
  console.log(`  Test file: ${testFile}\n`);

  let manifest;

  try {
    manifest = await buildManifest(testFile);
  } catch (err) {
    console.error(`\n❌ FATAL: buildManifest threw an error: ${err.message}`);
    console.error(err.stack);
    process.exit(1);
  }

  // ─── Test 1: Manifest structure ───
  console.log('\n--- Test 1: Manifest Structure ---');
  assert(manifest !== null && typeof manifest === 'object', 'Manifest is an object');
  assert(manifest.metadata !== undefined, 'Has metadata section');
  assert(manifest.sheets !== undefined, 'Has sheets section');
  assert(manifest.vba !== undefined, 'Has vba section');
  assert(manifest.powerQuery !== undefined, 'Has powerQuery section');
  assert(manifest.slicers !== undefined, 'Has slicers section');
  assert(manifest.namedRanges !== undefined, 'Has namedRanges section');
  assert(manifest.charts !== undefined, 'Has charts section');
  assert(manifest.conversionNotes !== undefined, 'Has conversionNotes section');

  // ─── Test 2: Metadata ───
  console.log('\n--- Test 2: Metadata ---');
  assert(typeof manifest.metadata.filename === 'string', 'Filename is a string');
  assert(manifest.metadata.fileSize > 0, `File size is positive (${manifest.metadata.fileSize})`);
  assert(typeof manifest.metadata.analyzedAt === 'string', 'AnalyzedAt is a timestamp');
  assert(
    typeof manifest.metadata.convertibilityScore === 'number',
    `Convertibility score is a number (${manifest.metadata.convertibilityScore}%)`
  );
  assert(manifest.metadata.analysisDurationMs > 0, `Analysis duration > 0 (${manifest.metadata.analysisDurationMs}ms)`);

  // ─── Test 3: Sheets ───
  console.log('\n--- Test 3: Sheets ---');
  assert(Array.isArray(manifest.sheets), 'Sheets is an array');
  assert(manifest.sheets.length >= 1, `At least 1 sheet (found ${manifest.sheets.length})`);

  if (manifest.sheets.length > 0) {
    const firstSheet = manifest.sheets[0];
    assert(typeof firstSheet.name === 'string', `First sheet has name: "${firstSheet.name}"`);
    assert(typeof firstSheet.rowCount === 'number', `Row count is number: ${firstSheet.rowCount}`);
    assert(typeof firstSheet.columnCount === 'number', `Column count is number: ${firstSheet.columnCount}`);
    assert(Array.isArray(firstSheet.headers), 'Headers is an array');
    assert(firstSheet.headers.length > 0, `Has headers (${firstSheet.headers.length})`);
    assert(typeof firstSheet.columnWidths === 'object', 'Column widths is an object');
    assert(Array.isArray(firstSheet.hiddenColumns), 'Hidden columns is an array');
    assert(typeof firstSheet.formulas === 'object', 'Formulas is an object');
  }

  // ─── Test 4: Specific to POC file (Controle PV filialen) ───
  console.log('\n--- Test 4: POC-Specific Checks ---');
  const controleSheet = manifest.sheets.find((s) => s.name === 'Controle');
  const toelichtingSheet = manifest.sheets.find((s) => s.name === 'Toelichting');

  if (controleSheet) {
    assert(true, 'Controle sheet found');
    assert(controleSheet.rowCount > 100, `Controle has data (${controleSheet.rowCount} rows)`);
    assert(controleSheet.columnCount >= 11, `Controle has >= 11 columns (${controleSheet.columnCount})`);

    // Check for expected headers
    const headerValues = controleSheet.headers.map((h) => h.value);
    assert(headerValues.includes('WH'), 'Header "WH" found');
    assert(headerValues.includes('Datum'), 'Header "Datum" found');
    assert(headerValues.includes('Artnr'), 'Header "Artnr" found');
    assert(headerValues.includes('Omschrijving'), 'Header "Omschrijving" found');

    // Check hidden columns
    assert(controleSheet.hiddenColumns.length > 0, 'Has hidden columns');
  } else {
    assert(false, 'Controle sheet not found (may be a different test file)');
  }

  if (toelichtingSheet) {
    assert(true, 'Toelichting sheet found');
  } else {
    console.log('  · Toelichting sheet not found (may be a different test file)');
  }

  // ─── Test 5: VBA ───
  console.log('\n--- Test 5: VBA ---');
  assert(typeof manifest.vba.hasVba === 'boolean', 'hasVba is boolean');
  if (manifest.vba.hasVba) {
    assert(manifest.vba.modules.length > 0, `VBA modules found (${manifest.vba.modules.length})`);
    for (const mod of manifest.vba.modules) {
      assert(typeof mod.name === 'string', `Module "${mod.name}" has name`);
      assert(typeof mod.code === 'string', `Module "${mod.name}" has code`);
    }
  } else {
    console.log('  · No VBA detected (expected for .xlsx files)');
  }

  // ─── Test 6: Power Query ───
  console.log('\n--- Test 6: Power Query ---');
  assert(typeof manifest.powerQuery.hasConnections === 'boolean', 'hasConnections is boolean');
  if (manifest.powerQuery.hasConnections) {
    assert(manifest.powerQuery.connections.length > 0, `Connections found (${manifest.powerQuery.connections.length})`);
    for (const conn of manifest.powerQuery.connections) {
      assert(typeof conn.name === 'string', `Connection "${conn.name}" has name`);
      assert(typeof conn.mCode === 'string', `Connection "${conn.name}" has M code`);
    }
  } else {
    console.log('  · No Power Query connections detected');
  }

  // ─── Test 7: Slicers ───
  console.log('\n--- Test 7: Slicers ---');
  assert(Array.isArray(manifest.slicers), 'Slicers is an array');
  if (manifest.slicers.length > 0) {
    for (const slicer of manifest.slicers) {
      assert(typeof slicer.name === 'string', `Slicer "${slicer.name}" has name`);
      assert(typeof slicer.columnCount === 'number', `Slicer "${slicer.name}" has columnCount`);
      assert(typeof slicer.style === 'string', `Slicer "${slicer.name}" has style`);
    }
  } else {
    console.log('  · No slicers detected');
  }

  // ─── Test 8: Conversion Notes ───
  console.log('\n--- Test 8: Conversion Notes ---');
  assert(Array.isArray(manifest.conversionNotes), 'Conversion notes is an array');
  assert(manifest.conversionNotes.length > 0, `Has conversion notes (${manifest.conversionNotes.length})`);
  for (const note of manifest.conversionNotes) {
    assert(typeof note.feature === 'string', `Note for "${note.feature}"`);
    assert(['full', 'partial', 'limited', 'none'].includes(note.status), `  Status: ${note.status}`);
  }

  // ─── Summary ───
  console.log('\n═══════════════════════════════════════════');
  console.log(`  RESULTS: ${passed} passed, ${failed} failed`);
  console.log('═══════════════════════════════════════════');

  if (failed > 0) {
    process.exit(1);
  }
}

runTests().catch((err) => {
  console.error('Test suite error:', err);
  process.exit(1);
});
