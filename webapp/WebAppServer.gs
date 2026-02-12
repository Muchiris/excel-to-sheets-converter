/**
 * ============================================================================
 * WEB APP SERVER — Server-side handlers for the converter web app
 * ============================================================================
 * Handles file uploads, analysis, conversion orchestration, and status
 * tracking for the Excel-to-Google-Sheets converter.
 *
 * CONFIGURATION: Set the Cloud Function URL after deploying the analyzer.
 * If left empty, the app falls back to local (limited) analysis.
 * ============================================================================
 */

// ──── CONFIGURATION ────
// Paste your Cloud Function URL here after running deploy.sh
var CLOUD_FUNCTION_URL_ = 'https://europe-west1-clean-algebra-487119-v2.cloudfunctions.net/excel-analyzer';

/**
 * Serves the web app HTML page.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('WebApp')
    .setTitle('Excel → Google Sheets Converter')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Handles file upload from the web app form.
 * Accepts a form element submitted via google.script.run.
 *
 * @param {object} formElement - The HTML form element.
 * @returns {{fileId: string, fileName: string, fileSize: number}}
 */
function uploadFile(formElement) {
  const folder = getWorkingFolder_();
  const blob = formElement.file;
  const fileName = blob.getName();
  const file = folder.createFile(blob);

  return {
    fileId: file.getId(),
    fileName: fileName,
    fileSize: file.getSize(),
    fileSizeFormatted: formatSize_(file.getSize()),
  };
}

/**
 * Analyzes an uploaded Excel file.
 * Tries the Cloud Function first (full VBA/PQ/Slicer extraction),
 * then falls back to local analysis if the Cloud Function is not configured.
 *
 * @param {string} fileId - Google Drive file ID of the uploaded Excel file.
 * @returns {object} Analysis manifest.
 */
function analyzeFile(fileId) {
  var file = DriveApp.getFileById(fileId);
  var fileName = file.getName();

  setJobStatus_(fileId, 'analyzing', 10, 'Starting analysis...');

  // Try Cloud Function first (if configured)
  if (CLOUD_FUNCTION_URL_ && CLOUD_FUNCTION_URL_.length > 0) {
    try {
      var cloudManifest = analyzeViaCloudFunction_(fileId, fileName, file);
      if (cloudManifest) {
        setJobStatus_(fileId, 'analyzed', 100, 'Analysis complete (Cloud Function)');
        PropertiesService.getScriptProperties().setProperty(
          'manifest_' + fileId, JSON.stringify(cloudManifest)
        );
        return cloudManifest;
      }
    } catch (cloudErr) {
      Logger.log('Cloud Function failed, falling back to local: ' + cloudErr.message);
      setJobStatus_(fileId, 'analyzing', 15, 'Cloud Function unavailable, using local analysis...');
    }
  }

  // Fallback: local analysis via Google Sheets conversion
  return analyzeFileLocally_(fileId, fileName, file);
}

/**
 * Sends the Excel file to the Cloud Function for full analysis.
 * The file content is sent as base64-encoded data.
 *
 * @param {string} fileId
 * @param {string} fileName
 * @param {DriveApp.File} file
 * @returns {object|null} manifest or null on failure
 */
function analyzeViaCloudFunction_(fileId, fileName, file) {
  setJobStatus_(fileId, 'analyzing', 15, 'Sending to Cloud Function...');

  // Get file content as base64
  var blob = file.getBlob();
  var base64Data = Utilities.base64Encode(blob.getBytes());

  setJobStatus_(fileId, 'analyzing', 25, 'Analyzing with Cloud Function...');

  var resp = UrlFetchApp.fetch(CLOUD_FUNCTION_URL_, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      fileData: base64Data,
      fileName: fileName,
    }),
    muteHttpExceptions: true,
  });

  var code = resp.getResponseCode();
  if (code !== 200) {
    throw new Error('Cloud Function returned HTTP ' + code + ': ' + resp.getContentText().substring(0, 200));
  }

  setJobStatus_(fileId, 'analyzing', 80, 'Processing Cloud Function results...');

  var manifest = JSON.parse(resp.getContentText());

  // Add analysis method flag
  manifest.metadata.analysisMethod = 'cloudFunction';

  // Calculate convertibility if not already set
  if (!manifest.metadata.convertibilityScore) {
    manifest.metadata.convertibilityScore = calculateScore_(manifest);
    manifest.metadata.convertibilityGrade = getGrade_(manifest.metadata.convertibilityScore);
  }

  return manifest;
}

/**
 * Analyzes a file locally using Google Sheets conversion.
 * This is the fallback when the Cloud Function is not available.
 *
 * @param {string} fileId
 * @param {string} fileName
 * @param {DriveApp.File} file
 * @returns {object} manifest
 */
function analyzeFileLocally_(fileId, fileName, file) {
  try {
    setJobStatus_(fileId, 'analyzing', 20, 'Converting for local analysis...');

    var tempName = '_temp_analysis_' + Date.now();
    var tempFileId;

    // Create a copy in Google Sheets format
    try {
      // Try Drive Advanced Service (v2)
      var copied = Drive.Files.copy(
        { title: tempName, mimeType: 'application/vnd.google-apps.spreadsheet' },
        fileId
      );
      tempFileId = copied.id;
    } catch (driveApiErr) {
      // Fallback: use Drive API v3 via UrlFetchApp
      var token = ScriptApp.getOAuthToken();
      var resp = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + fileId + '/copy',
        {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + token },
          payload: JSON.stringify({
            name: tempName,
            mimeType: 'application/vnd.google-apps.spreadsheet',
          }),
        }
      );
      var respData = JSON.parse(resp.getContentText());
      tempFileId = respData.id;
    }

    var tempSs = SpreadsheetApp.openById(tempFileId);

    setJobStatus_(fileId, 'analyzing', 40, 'Extracting structure...');

    // Build manifest from Google Sheet
    var manifest = buildManifestFromSheet_(tempSs, fileName, file.getSize());
    manifest.metadata.analysisMethod = 'local';

    setJobStatus_(fileId, 'analyzing', 80, 'Cleaning up...');

    // Delete temp file
    DriveApp.getFileById(tempFileId).setTrashed(true);

    // Calculate convertibility
    manifest.metadata.convertibilityScore = calculateScore_(manifest);
    manifest.metadata.convertibilityGrade = getGrade_(manifest.metadata.convertibilityScore);

    setJobStatus_(fileId, 'analyzed', 100, 'Analysis complete (local)');

    // Store manifest
    PropertiesService.getScriptProperties().setProperty(
      'manifest_' + fileId, JSON.stringify(manifest)
    );

    return manifest;
  } catch (e) {
    setJobStatus_(fileId, 'error', 0, 'Analysis failed: ' + e.message);
    throw new Error('Analysis failed: ' + e.message);
  }
}

/**
 * Converts an Excel file to Google Sheets using the manifest.
 *
 * @param {string} fileId - Google Drive file ID.
 * @param {object} manifest - Analysis manifest (or null to use stored).
 * @returns {{spreadsheetUrl: string, validationResults: object, generatedFiles: object}}
 */
function convertFile(fileId, manifest) {
  // Retrieve stored manifest if not provided
  if (!manifest) {
    const stored = PropertiesService.getScriptProperties().getProperty('manifest_' + fileId);
    if (stored) {
      manifest = JSON.parse(stored);
    } else {
      throw new Error('No manifest found. Run analysis first.');
    }
  }

  setJobStatus_(fileId, 'converting', 10, 'Generating Apps Script code...');

  try {
    // Step 1: Generate code files
    const codeGs = generateCodeGs(manifest);
    setJobStatus_(fileId, 'converting', 20, 'Code.gs generated');

    let slicerHtml = null;
    if (manifest.slicers && manifest.slicers.length > 0) {
      slicerHtml = generateSlicerHtml(manifest);
      setJobStatus_(fileId, 'converting', 30, 'SlicerSidebar.html generated');
    }

    const validationGs = generateValidationGs(manifest);
    setJobStatus_(fileId, 'converting', 40, 'Validation.gs generated');

    // Step 2: Translate VBA if present
    let vbaTranslation = null;
    if (manifest.vba && manifest.vba.hasVba) {
      for (let i = 0; i < manifest.vba.modules.length; i++) {
        const mod = manifest.vba.modules[i];
        if (mod.code && mod.code.indexOf('TODO') === -1) {
          vbaTranslation = translateVba(mod.code);
        }
      }
      setJobStatus_(fileId, 'converting', 50, 'VBA translated');
    }

    // Step 3: Translate Power Query if present
    let pqTranslation = null;
    if (manifest.powerQuery && manifest.powerQuery.hasConnections) {
      pqTranslation = translatePowerQuery(manifest.powerQuery);
      setJobStatus_(fileId, 'converting', 55, 'Power Query translated');
    }

    // Step 3.5: Extract data from the original Excel file
    setJobStatus_(fileId, 'converting', 58, 'Extracting data from Excel...');
    var tempConvertId = convertExcelToTempSheet_(fileId);
    var sheetDataMap = extractSheetData_(tempConvertId);
    DriveApp.getFileById(tempConvertId).setTrashed(true);
    setJobStatus_(fileId, 'converting', 60, 'Data extracted');

    // Step 4: Build the Google Sheet (with data)
    setJobStatus_(fileId, 'converting', 62, 'Creating Google Sheet...');
    const buildResult = buildSheetFromManifest(manifest, null, sheetDataMap);
    setJobStatus_(fileId, 'converting', 80, 'Sheet structure and data created');

    // Step 5: Run validation
    setJobStatus_(fileId, 'validating', 85, 'Running validation...');
    const validationResults = runValidationFromManifest(manifest, buildResult.spreadsheetId);
    setJobStatus_(fileId, 'validating', 95, 'Validation complete');

    // Step 6: Compile results
    const result = {
      spreadsheetUrl: buildResult.spreadsheetUrl,
      spreadsheetId: buildResult.spreadsheetId,
      sheetsCreated: buildResult.sheetsCreated,
      validationResults: {
        passed: validationResults.passed,
        failed: validationResults.failed,
        warnings: validationResults.warnings,
        report: validationResults.report,
      },
      generatedFiles: {
        codeGs: codeGs,
        slicerHtml: slicerHtml,
        validationGs: validationGs,
        vbaTranslation: vbaTranslation ? vbaTranslation.translatedCode : null,
        pqTranslation: pqTranslation ? pqTranslation.gasCode : null,
      },
      conversionReport: generateConversionReport(manifest),
    };

    setJobStatus_(fileId, 'complete', 100, 'Conversion complete!');

    // Store result
    PropertiesService.getScriptProperties().setProperty(
      'result_' + fileId,
      JSON.stringify({
        spreadsheetUrl: result.spreadsheetUrl,
        passed: result.validationResults.passed,
        failed: result.validationResults.failed,
      })
    );

    return result;
  } catch (e) {
    setJobStatus_(fileId, 'error', 0, 'Conversion failed: ' + e.message);
    throw new Error('Conversion failed: ' + e.message);
  }
}

/**
 * Gets the current conversion status for a file.
 */
function getConversionStatus(fileId) {
  const status = PropertiesService.getScriptProperties().getProperty('status_' + fileId);
  if (status) {
    return JSON.parse(status);
  }
  return { status: 'unknown', progress: 0, message: 'No status available' };
}

/**
 * Returns generated code files for download.
 */
function getGeneratedFiles(fileId) {
  const result = PropertiesService.getScriptProperties().getProperty('result_' + fileId);
  if (result) {
    return JSON.parse(result);
  }
  return null;
}

/**
 * Batch converts multiple files.
 */
function batchConvert(fileIds) {
  const results = [];
  for (let i = 0; i < fileIds.length; i++) {
    try {
      const manifest = analyzeFile(fileIds[i]);
      const result = convertFile(fileIds[i], manifest);
      results.push({ fileId: fileIds[i], success: true, result: result });
    } catch (e) {
      results.push({ fileId: fileIds[i], success: false, error: e.message });
    }
  }
  return results;
}


// ===== Helper Functions =====

function getWorkingFolder_() {
  const folderName = 'Excel-to-Sheets-Converter';
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(folderName);
}

function setJobStatus_(fileId, status, progress, message) {
  PropertiesService.getScriptProperties().setProperty(
    'status_' + fileId,
    JSON.stringify({
      status: status,
      progress: progress,
      message: message,
      updatedAt: new Date().toISOString(),
    })
  );
}

function buildManifestFromSheet_(ss, fileName, fileSize) {
  const sheets = ss.getSheets();
  const manifest = {
    metadata: {
      filename: fileName,
      fileSize: fileSize,
      fileSizeFormatted: formatSize_(fileSize),
      analyzedAt: new Date().toISOString(),
      version: '1.0.0',
    },
    sheets: [],
    tables: [],
    vba: { hasVba: fileName.endsWith('.xlsm'), modules: [] },
    powerQuery: { hasConnections: false, connections: [] },
    slicers: [],
    namedRanges: [],
    charts: [],
    conversionNotes: [],
    errors: [],
  };

  for (let i = 0; i < sheets.length; i++) {
    const sheet = sheets[i];
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    // Get headers
    const headers = [];
    if (lastCol > 0) {
      const headerValues = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      for (let c = 0; c < headerValues.length; c++) {
        headers.push({
          index: c,
          letter: String.fromCharCode(65 + c),
          value: headerValues[c] ? String(headerValues[c]) : null,
        });
      }
    }

    // Get column widths
    const columnWidths = {};
    for (let c = 1; c <= Math.min(lastCol, 26); c++) {
      const width = sheet.getColumnWidth(c);
      if (width !== 100) { // 100 is default
        columnWidths[String.fromCharCode(64 + c)] = width;
      }
    }

    // Check hidden columns
    const hiddenColumns = [];
    for (let c = 1; c <= Math.min(lastCol, 26); c++) {
      if (sheet.isColumnHiddenByUser(c)) {
        hiddenColumns.push(c);
      }
    }

    // Detect formulas
    const formulas = {};
    if (lastRow > 1 && lastCol > 0) {
      const formulaRange = sheet.getRange(2, 1, Math.min(5, lastRow - 1), lastCol).getFormulas();
      for (let c = 0; c < lastCol; c++) {
        for (let r = 0; r < formulaRange.length; r++) {
          if (formulaRange[r][c] && formulaRange[r][c] !== '') {
            const colLetter = String.fromCharCode(65 + c);
            if (!formulas[colLetter]) {
              formulas[colLetter] = [{
                formula: formulaRange[r][c],
                firstRow: r + 2,
                lastRow: lastRow,
                count: lastRow - 1,
              }];
            }
            break;
          }
        }
      }
    }

    manifest.sheets.push({
      name: sheet.getName(),
      index: i,
      state: sheet.isSheetHidden() ? 'hidden' : 'visible',
      dimensions: 'A1:' + String.fromCharCode(64 + Math.max(lastCol, 1)) + lastRow,
      rowCount: lastRow,
      columnCount: lastCol,
      headers: headers,
      columnWidths: columnWidths,
      hiddenColumns: hiddenColumns,
      frozenRows: sheet.getFrozenRows(),
      frozenCols: sheet.getFrozenColumns(),
      formulas: formulas,
      numberFormats: {},
      mergedCells: [],
      dataValidations: [],
      conditionalFormatting: [],
      autoFilter: sheet.getFilter() ? { ref: 'A1' } : null,
    });
  }

  // Add conversion notes for .xlsm features we can't detect locally
  if (manifest.vba.hasVba) {
    manifest.conversionNotes.push({
      feature: 'VBA Macros',
      status: 'limited',
      note: 'VBA detected (.xlsm file) but code cannot be extracted locally. Use the Node.js analyzer for full VBA extraction.',
    });
  }

  manifest.conversionNotes.push({
    feature: 'Local Analysis',
    status: 'partial',
    note: 'Analysis performed locally via Google Sheets conversion. Power Query, slicers, and VBA code require the full Node.js analyzer for detailed extraction.',
  });

  return manifest;
}

function calculateScore_(manifest) {
  let score = 60; // Base score for sheet structure

  if (manifest.sheets.length > 0) score += 10;
  if (manifest.sheets.some(function(s) { return Object.keys(s.formulas).length > 0; })) score += 10;
  if (manifest.vba.hasVba) score -= 10; // Reduce for VBA complexity
  if (manifest.powerQuery.hasConnections) score -= 5;

  return Math.max(0, Math.min(100, score));
}

function getGrade_(score) {
  if (score >= 90) return 'Excellent';
  if (score >= 75) return 'Good';
  if (score >= 50) return 'Fair';
  if (score >= 25) return 'Limited';
  return 'Requires Manual Conversion';
}

function formatSize_(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
}

/**
 * Converts an Excel file on Drive to a temporary Google Sheet.
 * Returns the file ID of the temp Google Sheet.
 *
 * @param {string} fileId - Drive file ID of the Excel file.
 * @returns {string} File ID of the temporary Google Sheet.
 */
function convertExcelToTempSheet_(fileId) {
  var tempName = '_temp_convert_' + Date.now();
  var tempFileId;

  try {
    // Try Drive Advanced Service (v2)
    var copied = Drive.Files.copy(
      { title: tempName, mimeType: 'application/vnd.google-apps.spreadsheet' },
      fileId
    );
    tempFileId = copied.id;
  } catch (driveApiErr) {
    // Fallback: Drive API v3 via UrlFetchApp
    var token = ScriptApp.getOAuthToken();
    var resp = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v3/files/' + fileId + '/copy',
      {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({
          name: tempName,
          mimeType: 'application/vnd.google-apps.spreadsheet',
        }),
      }
    );
    var respData = JSON.parse(resp.getContentText());
    tempFileId = respData.id;
  }

  return tempFileId;
}

/**
 * Extracts all data (excluding headers) from all sheets in a Google Spreadsheet.
 *
 * @param {string} spreadsheetId - The spreadsheet to extract data from.
 * @returns {Object<string, Array<Array>>} Map of sheet name → 2D data array (no headers).
 */
function extractSheetData_(spreadsheetId) {
  var ss = SpreadsheetApp.openById(spreadsheetId);
  var sheets = ss.getSheets();
  var dataMap = {};

  for (var s = 0; s < sheets.length; s++) {
    var sheet = sheets[s];
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();

    if (lastRow > 1 && lastCol > 0) {
      dataMap[sheet.getName()] = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    }
  }

  return dataMap;
}
