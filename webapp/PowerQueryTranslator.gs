/**
 * ============================================================================
 * POWER QUERY TRANSLATOR — M Code to GAS Translation
 * ============================================================================
 * Translates Power Query M code into equivalent Google Apps Script data
 * loading functions. Handles common M patterns: CSV sources, Excel sources,
 * type transformations, column operations, and filtering.
 * ============================================================================
 */

/**
 * Translates Power Query M code to Google Apps Script.
 *
 * @param {object} powerQueryManifest - The powerQuery section of the manifest.
 * @returns {{gasCode: string, warnings: string[], dataSourceType: string}}
 */
function translatePowerQuery(powerQueryManifest) {
  if (!powerQueryManifest || !powerQueryManifest.hasConnections) {
    return { gasCode: '// No Power Query connections to translate\n', warnings: [], dataSourceType: 'none' };
  }

  const result = {
    gasCode: '',
    warnings: [],
    dataSourceType: 'unknown',
  };

  const codeParts = [];
  codeParts.push('// ===== DATA LOADING (translated from Power Query) =====\n');

  for (let i = 0; i < powerQueryManifest.connections.length; i++) {
    const conn = powerQueryManifest.connections[i];
    const translation = translateConnection_(conn, i);
    codeParts.push(translation.code);
    result.warnings = result.warnings.concat(translation.warnings);

    if (i === 0) {
      result.dataSourceType = translation.dataSourceType;
    }
  }

  result.gasCode = codeParts.join('\n\n');
  return result;
}


/**
 * Translates a single Power Query connection.
 */
function translateConnection_(conn, index) {
  const mCode = conn.mCode || '';
  const name = conn.name || 'Query' + index;
  const warnings = [];
  let dataSourceType = 'unknown';
  let code = '';

  // Detect data source type from M code
  if (mCode.includes('Csv.Document')) {
    dataSourceType = 'csv';
    code = translateCsvSource_(mCode, name, warnings);
  }
  else if (mCode.includes('Excel.Workbook')) {
    dataSourceType = 'excel';
    code = translateExcelSource_(mCode, name, warnings);
  }
  else if (mCode.includes('Sql.Database')) {
    dataSourceType = 'sql';
    code = translateSqlSource_(mCode, name, warnings);
  }
  else if (mCode.includes('Web.Contents')) {
    dataSourceType = 'web';
    code = translateWebSource_(mCode, name, warnings);
  }
  else if (mCode.includes('OData.Feed')) {
    dataSourceType = 'odata';
    code = translateODataSource_(mCode, name, warnings);
  }
  else if (mCode.includes('Folder.Files')) {
    dataSourceType = 'folder';
    code = translateFolderSource_(mCode, name, warnings);
  }
  else {
    dataSourceType = 'custom';
    code = translateGenericSource_(mCode, name, warnings);
  }

  return { code: code, warnings: warnings, dataSourceType: dataSourceType };
}


// ===== CSV Source Translation =====
function translateCsvSource_(mCode, name, warnings) {
  // Extract parameters from M code
  const fileMatch = mCode.match(/File\.Contents\("([^"]+)"\)/);
  const delimMatch = mCode.match(/Delimiter\s*=\s*"([^"]+)"/);
  const colMatch = mCode.match(/Columns\s*=\s*(\d+)/);
  const encMatch = mCode.match(/Encoding\s*=\s*(\d+)/);

  const fileName = fileMatch ? fileMatch[1].split(/[\\/]/).pop() : 'data.csv';
  const delimiter = delimMatch ? delimMatch[1] : ',';
  const expectedCols = colMatch ? colMatch[1] : 'null';
  const encoding = encMatch ? encMatch[1] : '65001'; // UTF-8

  // Extract type transformations
  const typeTransforms = extractTypeTransforms_(mCode);

  let code = '';
  code += '/**\n';
  code += ' * Loads data from CSV file on Google Drive.\n';
  code += ' * Translated from Power Query: ' + name + '\n';
  code += ' * Original source: ' + (fileMatch ? fileMatch[1] : 'CSV file') + '\n';
  code += ' * Delimiter: "' + delimiter + '"\n';
  code += ' */\n';
  code += 'function loadDataFromDrive_() {\n';
  code += '  const CSV_FILE = "' + fileName + '";\n';
  code += '  const DELIMITER = "' + delimiter + '";\n\n';
  code += '  const files = DriveApp.getFilesByName(CSV_FILE);\n';
  code += '  if (!files.hasNext()) {\n';
  code += '    Logger.log("File not found: " + CSV_FILE);\n';
  code += '    return null;\n';
  code += '  }\n\n';
  code += '  const file = files.next();\n';
  code += '  const content = file.getBlob().getDataAsString("UTF-8");\n';
  code += '  const rows = parseCsv_(content, DELIMITER);\n\n';

  // Add type transformation
  if (typeTransforms.length > 0) {
    code += '  // Type transformations (from Power Query TransformColumnTypes)\n';
    code += '  return rows.map(function(row, rowIndex) {\n';
    code += '    if (rowIndex === 0) return row; // Keep headers\n';
    code += '    return [\n';

    for (let t = 0; t < typeTransforms.length; t++) {
      const transform = typeTransforms[t];
      const sep = t < typeTransforms.length - 1 ? ',' : '';
      code += '      ' + generateTypeTransform_(transform, t) + sep + ' // ' + transform.column + ' → ' + transform.type + '\n';
    }

    code += '    ];\n';
    code += '  });\n';
  } else {
    code += '  return rows;\n';
  }

  code += '}\n';

  // Add CSV parser
  code += '\n' + generateCsvParser_();

  if (encoding !== '65001' && encoding !== 'null') {
    warnings.push('Original encoding was ' + encoding + ' (Windows). UTF-8 is used in Google Sheets. Some special characters may differ.');
  }

  return code;
}


// ===== Excel Source Translation =====
function translateExcelSource_(mCode, name, warnings) {
  const fileMatch = mCode.match(/File\.Contents\("([^"]+)"\)/);
  const fileName = fileMatch ? fileMatch[1].split(/[\\/]/).pop() : 'source.xlsx';

  warnings.push('Excel file source detected (' + fileName + '). The file must be uploaded to Google Drive or converted to Google Sheets.');

  let code = '';
  code += '/**\n';
  code += ' * Loads data from an Excel file on Google Drive.\n';
  code += ' * Translated from Power Query: ' + name + '\n';
  code += ' * NOTE: The source Excel file must be in Google Drive.\n';
  code += ' */\n';
  code += 'function loadDataFromDrive_() {\n';
  code += '  const SOURCE_FILE = "' + fileName + '";\n\n';
  code += '  const files = DriveApp.getFilesByName(SOURCE_FILE);\n';
  code += '  if (!files.hasNext()) {\n';
  code += '    Logger.log("Source file not found: " + SOURCE_FILE);\n';
  code += '    return null;\n';
  code += '  }\n\n';
  code += '  const file = files.next();\n';
  code += '  // Option 1: If the file is a Google Sheet\n';
  code += '  const sourceSpreadsheet = SpreadsheetApp.open(file);\n';
  code += '  const sourceSheet = sourceSpreadsheet.getSheets()[0]; // First sheet\n';
  code += '  const data = sourceSheet.getDataRange().getValues();\n';
  code += '  return data;\n';
  code += '}\n';

  return code;
}


// ===== SQL Source Translation =====
function translateSqlSource_(mCode, name, warnings) {
  const serverMatch = mCode.match(/Sql\.Database\("([^"]+)"/);
  const dbMatch = mCode.match(/Sql\.Database\("[^"]+",\s*"([^"]+)"/);

  warnings.push('SQL Server data source detected. Consider using Google BigQuery or JDBC connection in Apps Script.');
  warnings.push('Server: ' + (serverMatch ? serverMatch[1] : 'unknown') + ', Database: ' + (dbMatch ? dbMatch[1] : 'unknown'));

  let code = '';
  code += '/**\n';
  code += ' * TODO: Manual conversion needed — SQL Server data source.\n';
  code += ' * Original Power Query: ' + name + '\n';
  code += ' * Server: ' + (serverMatch ? serverMatch[1] : 'unknown') + '\n';
  code += ' * Database: ' + (dbMatch ? dbMatch[1] : 'unknown') + '\n';
  code += ' *\n';
  code += ' * Options for Google Sheets:\n';
  code += ' *   1. JDBC connection: Jdbc.getConnection("jdbc:sqlserver://server;database=db")\n';
  code += ' *   2. BigQuery: Use Apps Script BigQuery service\n';
  code += ' *   3. Export data to CSV and use CSV loader\n';
  code += ' */\n';
  code += 'function loadDataFromDrive_() {\n';
  code += '  // TODO: Implement SQL data loading\n';
  code += '  // Example JDBC connection:\n';
  code += '  // const conn = Jdbc.getConnection("jdbc:sqlserver://' + (serverMatch ? serverMatch[1] : 'server') + ';database=' + (dbMatch ? dbMatch[1] : 'db') + '", user, password);\n';
  code += '  // const stmt = conn.createStatement();\n';
  code += '  // const results = stmt.executeQuery("SELECT * FROM table");\n';
  code += '  Logger.log("SQL data loading not yet implemented");\n';
  code += '  return null;\n';
  code += '}\n';

  return code;
}


// ===== Web Source Translation =====
function translateWebSource_(mCode, name, warnings) {
  const urlMatch = mCode.match(/Web\.Contents\("([^"]+)"\)/);
  warnings.push('Web data source detected. Using UrlFetchApp for API access.');

  let code = '';
  code += '/**\n';
  code += ' * Loads data from a web API.\n';
  code += ' * Translated from Power Query: ' + name + '\n';
  code += ' * URL: ' + (urlMatch ? urlMatch[1] : 'unknown') + '\n';
  code += ' */\n';
  code += 'function loadDataFromDrive_() {\n';
  code += '  const url = "' + (urlMatch ? urlMatch[1] : 'https://api.example.com/data') + '";\n';
  code += '  const response = UrlFetchApp.fetch(url);\n';
  code += '  const json = JSON.parse(response.getContentText());\n';
  code += '  // TODO: Transform JSON to row array format\n';
  code += '  return json;\n';
  code += '}\n';

  return code;
}


// ===== OData Source Translation =====
function translateODataSource_(mCode, name, warnings) {
  warnings.push('OData feed detected. Consider using UrlFetchApp with OData endpoints.');

  let code = '';
  code += '// TODO: OData source translation for "' + name + '"\n';
  code += '// Original M code:\n';
  mCode.split('\n').forEach(function(line) {
    code += '//   ' + line + '\n';
  });
  code += 'function loadDataFromDrive_() {\n';
  code += '  // TODO: Implement OData loading using UrlFetchApp\n';
  code += '  return null;\n';
  code += '}\n';

  return code;
}


// ===== Folder Source Translation =====
function translateFolderSource_(mCode, name, warnings) {
  warnings.push('Folder data source detected. Use DriveApp.getFoldersByName() to iterate files.');

  let code = '';
  code += '/**\n';
  code += ' * Loads data from multiple files in a Google Drive folder.\n';
  code += ' * Translated from Power Query: ' + name + ' (Folder.Files)\n';
  code += ' */\n';
  code += 'function loadDataFromDrive_() {\n';
  code += '  const FOLDER_NAME = "DataFolder"; // TODO: Set folder name\n';
  code += '  const folders = DriveApp.getFoldersByName(FOLDER_NAME);\n';
  code += '  if (!folders.hasNext()) return null;\n';
  code += '  const folder = folders.next();\n';
  code += '  const files = folder.getFiles();\n';
  code += '  const allData = [];\n';
  code += '  while (files.hasNext()) {\n';
  code += '    const file = files.next();\n';
  code += '    // TODO: Parse each file and append to allData\n';
  code += '  }\n';
  code += '  return allData;\n';
  code += '}\n';

  return code;
}


// ===== Generic/Unknown Source Translation =====
function translateGenericSource_(mCode, name, warnings) {
  warnings.push('Unknown Power Query source type for "' + name + '". Manual conversion required.');

  let code = '';
  code += '/**\n';
  code += ' * TODO: Manual conversion needed.\n';
  code += ' * Power Query: ' + name + '\n';
  code += ' * Original M code:\n';
  mCode.split('\n').forEach(function(line) {
    code += ' *   ' + line.trim() + '\n';
  });
  code += ' */\n';
  code += 'function loadDataFromDrive_() {\n';
  code += '  // TODO: Implement data loading\n';
  code += '  return null;\n';
  code += '}\n';

  return code;
}


// ===== M Code Parsing Utilities =====

/**
 * Extracts column type transformations from Table.TransformColumnTypes.
 */
function extractTypeTransforms_(mCode) {
  const transforms = [];

  // Pattern: {"ColumnName", type text} or {"ColumnName", Int64.Type}
  const transformMatch = mCode.match(/Table\.TransformColumnTypes\([^,]+,\s*\{([^}]+(?:\{[^}]*\}[^}]*)*)\}\)/);
  if (!transformMatch) return transforms;

  const typeList = transformMatch[1];
  const pairPattern = /\{"([^"]+)",\s*([^}]+)\}/g;
  let pair;

  while ((pair = pairPattern.exec(typeList)) !== null) {
    const colName = pair[1];
    const typeStr = pair[2].trim();

    let gasType = 'string';
    if (typeStr.includes('Int64') || typeStr.includes('int')) gasType = 'integer';
    else if (typeStr.includes('type number') || typeStr.includes('Decimal')) gasType = 'float';
    else if (typeStr.includes('type date')) gasType = 'date';
    else if (typeStr.includes('type text')) gasType = 'string';
    else if (typeStr.includes('type logical')) gasType = 'boolean';

    transforms.push({ column: colName, type: gasType });
  }

  return transforms;
}

/**
 * Generates a GAS type conversion expression.
 */
function generateTypeTransform_(transform, index) {
  switch (transform.type) {
    case 'integer':
      return 'parseInt(row[' + index + ']) || 0';
    case 'float':
      return 'parseFloat(row[' + index + ']) || 0';
    case 'date':
      return 'row[' + index + '] ? new Date(row[' + index + ']) : ""';
    case 'boolean':
      return 'Boolean(row[' + index + '])';
    case 'string':
    default:
      return 'String(row[' + index + '] || "")';
  }
}

/**
 * Generates the standard CSV parser function.
 */
function generateCsvParser_() {
  let code = '// ===== CSV PARSER =====\n';
  code += 'function parseCsv_(text, delimiter) {\n';
  code += '  const rows = [];\n';
  code += '  let currentRow = [], currentField = "", inQuotes = false;\n';
  code += '  for (let i = 0; i < text.length; i++) {\n';
  code += '    const c = text[i], n = text[i + 1];\n';
  code += '    if (inQuotes) {\n';
  code += '      if (c === \'"\' && n === \'"\') { currentField += \'"\'; i++; }\n';
  code += '      else if (c === \'"\') { inQuotes = false; }\n';
  code += '      else { currentField += c; }\n';
  code += '    } else {\n';
  code += '      if (c === \'"\') { inQuotes = true; }\n';
  code += '      else if (c === delimiter) { currentRow.push(currentField.trim()); currentField = ""; }\n';
  code += '      else if (c === "\\n" || (c === "\\r" && n === "\\n")) {\n';
  code += '        currentRow.push(currentField.trim());\n';
  code += '        if (currentRow.length > 1 || currentRow[0] !== "") rows.push(currentRow);\n';
  code += '        currentRow = []; currentField = "";\n';
  code += '        if (c === "\\r") i++;\n';
  code += '      } else { currentField += c; }\n';
  code += '    }\n';
  code += '  }\n';
  code += '  if (currentField || currentRow.length > 0) {\n';
  code += '    currentRow.push(currentField.trim());\n';
  code += '    if (currentRow.length > 1 || currentRow[0] !== "") rows.push(currentRow);\n';
  code += '  }\n';
  code += '  return rows;\n';
  code += '}\n';
  return code;
}
