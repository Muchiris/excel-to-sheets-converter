/**
 * @fileoverview Excel-to-Google-Sheets Analyzer — Entry Point
 *
 * Google Cloud Function (HTTP-triggered) and CLI tool for analyzing
 * Excel files and producing JSON manifests.
 *
 * Usage:
 *   Cloud Function: POST /analyze with file in request body or fileId param
 *   CLI: node index.js /path/to/file.xlsm [--pretty] [--output manifest.json]
 *
 * @module index
 */

'use strict';

const path = require('path');
const fs = require('fs');
const { buildManifest } = require('./manifestBuilder');

// ─── Cloud Function Entry Point ───

/**
 * HTTP Cloud Function for Excel analysis.
 * Accepts:
 *   - POST with multipart/form-data file upload
 *   - POST with JSON body { filePath: "/path/to/file" }
 *   - POST with JSON body { fileId: "google-drive-file-id" }
 *
 * @param {object} req - HTTP request.
 * @param {object} res - HTTP response.
 */
async function analyzeExcel(req, res) {
  // CORS headers
  res.set('Access-Control-Allow-Origin', '*');
  res.set('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.set('Access-Control-Allow-Headers', 'Content-Type');

  if (req.method === 'OPTIONS') {
    res.status(204).send('');
    return;
  }

  if (req.method !== 'POST') {
    res.status(405).json({ error: 'Method not allowed. Use POST.' });
    return;
  }

  try {
    let filePath;

    // Check for file path in request body
    if (req.body && req.body.filePath) {
      filePath = req.body.filePath;
    }
    // Check for uploaded file
    else if (req.file) {
      filePath = req.file.path;
    }
    // Check for base64 encoded file in body
    else if (req.body && req.body.fileData && req.body.fileName) {
      const tempDir = require('os').tmpdir();
      filePath = path.join(tempDir, req.body.fileName);
      const buffer = Buffer.from(req.body.fileData, 'base64');
      fs.writeFileSync(filePath, buffer);
    } else {
      res.status(400).json({
        error: 'No file provided. Send filePath, file upload, or base64 fileData.',
      });
      return;
    }

    // Validate file exists
    if (!fs.existsSync(filePath)) {
      res.status(404).json({ error: `File not found: ${filePath}` });
      return;
    }

    // Build manifest
    const manifest = await buildManifest(filePath);

    // Clean up temp file if we created one
    if (req.body && req.body.fileData) {
      try {
        fs.unlinkSync(filePath);
      } catch (e) {
        // Non-critical
      }
    }

    res.status(200).json(manifest);
  } catch (err) {
    console.error('Analysis error:', err);
    res.status(500).json({
      error: 'Analysis failed',
      message: err.message,
      stack: process.env.NODE_ENV === 'development' ? err.stack : undefined,
    });
  }
}

// ─── CLI Entry Point ───

async function runCli() {
  const args = process.argv.slice(2);

  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    console.log(`
Excel-to-Google-Sheets Analyzer
================================
Usage: node index.js <file.xlsx|file.xlsm> [options]

Options:
  --pretty      Pretty-print JSON output
  --output, -o  Write manifest to file (default: stdout)
  --quiet, -q   Suppress progress messages
  --help, -h    Show this help

Examples:
  node index.js workbook.xlsm
  node index.js workbook.xlsm --pretty --output manifest.json
  node index.js workbook.xlsm -o manifest.json -q
`);
    process.exit(0);
  }

  // Parse arguments
  const filePath = args[0];
  const pretty = args.includes('--pretty');
  const quiet = args.includes('--quiet') || args.includes('-q');
  const outputIdx = args.indexOf('--output') !== -1
    ? args.indexOf('--output')
    : args.indexOf('-o');
  const outputFile = outputIdx !== -1 ? args[outputIdx + 1] : null;

  // Resolve file path
  const resolvedPath = path.resolve(filePath);

  if (!fs.existsSync(resolvedPath)) {
    console.error(`Error: File not found: ${resolvedPath}`);
    process.exit(1);
  }

  // Suppress console output in quiet mode
  if (quiet) {
    console.log = () => {};
  }

  try {
    const manifest = await buildManifest(resolvedPath);

    const jsonOutput = pretty
      ? JSON.stringify(manifest, null, 2)
      : JSON.stringify(manifest);

    if (outputFile) {
      const outputPath = path.resolve(outputFile);
      fs.writeFileSync(outputPath, jsonOutput, 'utf-8');
      if (!quiet) {
        // Restore console for final message
        const origLog = console.log;
        console.log = origLog;
        console.log(`\nManifest written to: ${outputPath}`);
        console.log(`  Size: ${(Buffer.byteLength(jsonOutput) / 1024).toFixed(1)} KB`);
      }
    } else {
      // Write to stdout
      process.stdout.write(jsonOutput + '\n');
    }

    // Print summary
    if (!quiet) {
      console.log('\n═══════════════════════════════════');
      console.log('  ANALYSIS SUMMARY');
      console.log('═══════════════════════════════════');
      console.log(`  File:            ${manifest.metadata.filename}`);
      console.log(`  Size:            ${manifest.metadata.fileSizeFormatted}`);
      console.log(`  Sheets:          ${manifest.sheets.length}`);
      console.log(`  Tables:          ${manifest.tables.length}`);
      console.log(`  VBA Modules:     ${manifest.vba.modules.length}`);
      console.log(`  Power Queries:   ${manifest.powerQuery.connections.length}`);
      console.log(`  Slicers:         ${manifest.slicers.length}`);
      console.log(`  Named Ranges:    ${manifest.namedRanges.length}`);
      console.log(`  Charts:          ${manifest.charts.length}`);
      console.log(`  Convertibility:  ${manifest.metadata.convertibilityScore}% (${manifest.metadata.convertibilityGrade})`);
      console.log(`  Duration:        ${manifest.metadata.analysisDurationMs}ms`);
      console.log('═══════════════════════════════════');

      if (manifest.conversionNotes.length > 0) {
        console.log('\n  Conversion Notes:');
        for (const note of manifest.conversionNotes) {
          const icon = note.status === 'full' ? '✅' :
            note.status === 'partial' ? '⚠️' :
            note.status === 'limited' ? '❌' : '·';
          console.log(`    ${icon} ${note.feature}: ${note.note}`);
        }
      }

      if (manifest.errors.length > 0) {
        console.log('\n  Errors:');
        for (const err of manifest.errors) {
          console.log(`    ❌ ${err.module}: ${err.error}`);
        }
      }
    }
  } catch (err) {
    console.error(`\nFatal error: ${err.message}`);
    if (process.env.NODE_ENV === 'development') {
      console.error(err.stack);
    }
    process.exit(1);
  }
}

// ─── Run CLI if executed directly ───
if (require.main === module) {
  runCli().catch((err) => {
    console.error('Unhandled error:', err);
    process.exit(1);
  });
}

// Export for Cloud Function
module.exports = { analyzeExcel };
