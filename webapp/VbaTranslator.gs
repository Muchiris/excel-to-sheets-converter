/**
 * ============================================================================
 * VBA TRANSLATOR — Rule-based VBA to Google Apps Script Translation
 * ============================================================================
 * Translates VBA macro code to equivalent Google Apps Script code using
 * 60+ pattern matching rules. Handles Sub/Function declarations, control
 * flow, string operations, Excel object model, and common VBA patterns.
 * ============================================================================
 */

/**
 * Translates VBA code to Google Apps Script.
 *
 * @param {string} vbaCode - The VBA source code.
 * @returns {{translatedCode: string, warnings: string[], untranslatable: string[], stats: object}}
 */
function translateVba(vbaCode) {
  if (!vbaCode || vbaCode.trim() === '') {
    return { translatedCode: '', warnings: [], untranslatable: [], stats: { linesProcessed: 0, linesTranslated: 0, linesSkipped: 0 } };
  }

  const lines = vbaCode.split(/\r?\n/);
  const output = [];
  const warnings = [];
  const untranslatable = [];
  let linesTranslated = 0;
  let linesSkipped = 0;
  let indentLevel = 0;
  let inWithBlock = false;
  let withObject = '';

  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    const rawLine = lines[lineIdx];
    const trimmed = rawLine.trim();

    // Skip empty lines
    if (trimmed === '') {
      output.push('');
      continue;
    }

    // Skip Attribute lines (VBA module headers)
    if (trimmed.startsWith('Attribute ')) {
      continue;
    }

    // Skip Option statements
    if (/^Option\s+(Explicit|Compare|Base)/i.test(trimmed)) {
      output.push(indent_(indentLevel) + '// ' + trimmed);
      continue;
    }

    let translated = trimmed;
    let wasTranslated = false;

    // ─── Sub/Function declarations ───
    if (/^(?:Public\s+|Private\s+)?Sub\s+(\w+)\s*\((.*?)\)/i.test(trimmed)) {
      const match = trimmed.match(/^(?:Public\s+|Private\s+)?Sub\s+(\w+)\s*\((.*?)\)/i);
      const params = translateParams_(match[2]);
      translated = 'function ' + match[1] + '(' + params + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^(?:Public\s+|Private\s+)?Sub\s+(\w+)\s*\(\s*\)/i.test(trimmed)) {
      const match = trimmed.match(/^(?:Public\s+|Private\s+)?Sub\s+(\w+)/i);
      translated = 'function ' + match[1] + '() {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^End\s+Sub$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }
    else if (/^(?:Public\s+|Private\s+)?Function\s+(\w+)\s*\((.*?)\)(?:\s+As\s+\w+)?/i.test(trimmed)) {
      const match = trimmed.match(/^(?:Public\s+|Private\s+)?Function\s+(\w+)\s*\((.*?)\)/i);
      const params = translateParams_(match[2]);
      translated = 'function ' + match[1] + '(' + params + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^End\s+Function$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }

    // ─── Variable declarations ───
    else if (/^Dim\s+/i.test(trimmed)) {
      translated = translateDim_(trimmed);
      wasTranslated = true;
    }
    else if (/^(?:Public|Private|Global)\s+(\w+)\s+As\s+/i.test(trimmed)) {
      const match = trimmed.match(/^(?:Public|Private|Global)\s+(\w+)/i);
      translated = 'let ' + match[1] + ';';
      wasTranslated = true;
    }
    else if (/^Set\s+(\w+)\s*=\s*(.*)/i.test(trimmed)) {
      const match = trimmed.match(/^Set\s+(\w+)\s*=\s*(.*)/i);
      translated = 'const ' + match[1] + ' = ' + translateExpression_(match[2]) + ';';
      wasTranslated = true;
    }
    else if (/^Const\s+(\w+)(?:\s+As\s+\w+)?\s*=\s*(.*)/i.test(trimmed)) {
      const match = trimmed.match(/^Const\s+(\w+)(?:\s+As\s+\w+)?\s*=\s*(.*)/i);
      translated = 'const ' + match[1] + ' = ' + match[2] + ';';
      wasTranslated = true;
    }

    // ─── Control flow ───
    else if (/^If\s+(.+)\s+Then$/i.test(trimmed)) {
      const match = trimmed.match(/^If\s+(.+)\s+Then$/i);
      translated = 'if (' + translateCondition_(match[1]) + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^If\s+(.+)\s+Then\s+(.+)$/i.test(trimmed)) {
      // Single-line If
      const match = trimmed.match(/^If\s+(.+)\s+Then\s+(.+)$/i);
      translated = 'if (' + translateCondition_(match[1]) + ') ' + translateStatement_(match[2]) + ';';
      wasTranslated = true;
    }
    else if (/^ElseIf\s+(.+)\s+Then$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      const match = trimmed.match(/^ElseIf\s+(.+)\s+Then$/i);
      translated = '} else if (' + translateCondition_(match[1]) + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^Else$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '} else {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^End\s+If$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }

    // For loops
    else if (/^For\s+(\w+)\s*=\s*(.+)\s+To\s+(.+?)(?:\s+Step\s+(.+))?$/i.test(trimmed)) {
      const match = trimmed.match(/^For\s+(\w+)\s*=\s*(.+)\s+To\s+(.+?)(?:\s+Step\s+(.+))?$/i);
      const step = match[4] || '1';
      translated = 'for (let ' + match[1] + ' = ' + match[2] + '; ' +
        match[1] + ' <= ' + match[3] + '; ' +
        match[1] + ' += ' + step + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^Next(?:\s+\w+)?$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }
    else if (/^For\s+Each\s+(\w+)\s+In\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^For\s+Each\s+(\w+)\s+In\s+(.+)$/i);
      translated = 'for (const ' + match[1] + ' of ' + translateExpression_(match[2]) + ') {';
      indentLevel++;
      wasTranslated = true;
    }

    // While/Do loops
    else if (/^Do\s+While\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^Do\s+While\s+(.+)$/i);
      translated = 'while (' + translateCondition_(match[1]) + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^Do\s+Until\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^Do\s+Until\s+(.+)$/i);
      translated = 'while (!(' + translateCondition_(match[1]) + ')) {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^Loop$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }
    else if (/^While\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^While\s+(.+)$/i);
      translated = 'while (' + translateCondition_(match[1]) + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^Wend$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }

    // Select Case
    else if (/^Select\s+Case\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^Select\s+Case\s+(.+)$/i);
      translated = 'switch (' + translateExpression_(match[1]) + ') {';
      indentLevel++;
      wasTranslated = true;
    }
    else if (/^Case\s+Else$/i.test(trimmed)) {
      translated = '  default:';
      wasTranslated = true;
    }
    else if (/^Case\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^Case\s+(.+)$/i);
      translated = '  case ' + match[1] + ':';
      wasTranslated = true;
    }
    else if (/^End\s+Select$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '}';
      wasTranslated = true;
    }

    // With blocks
    else if (/^With\s+(.+)$/i.test(trimmed)) {
      const match = trimmed.match(/^With\s+(.+)$/i);
      withObject = translateExpression_(match[1]);
      inWithBlock = true;
      translated = '// With ' + withObject;
      warnings.push('Line ' + (lineIdx + 1) + ': With block flattened — dot-prefixed properties expanded');
      wasTranslated = true;
    }
    else if (/^End\s+With$/i.test(trimmed)) {
      inWithBlock = false;
      withObject = '';
      translated = '// End With';
      wasTranslated = true;
    }

    // ─── Error handling ───
    else if (/^On\s+Error\s+Resume\s+Next$/i.test(trimmed)) {
      translated = 'try {';
      indentLevel++;
      warnings.push('Line ' + (lineIdx + 1) + ': "On Error Resume Next" converted to try/catch. Review error handling.');
      wasTranslated = true;
    }
    else if (/^On\s+Error\s+GoTo\s+0$/i.test(trimmed)) {
      indentLevel = Math.max(0, indentLevel - 1);
      translated = '} catch (e) { /* error handling reset */ }';
      wasTranslated = true;
    }
    else if (/^On\s+Error\s+GoTo\s+(\w+)$/i.test(trimmed)) {
      translated = 'try {';
      indentLevel++;
      warnings.push('Line ' + (lineIdx + 1) + ': "On Error GoTo" requires manual error handler translation.');
      wasTranslated = true;
    }

    // ─── Comments ───
    else if (/^'(.*)$/.test(trimmed) || /^Rem\s+(.*)$/i.test(trimmed)) {
      const comment = trimmed.replace(/^'/, '').replace(/^Rem\s+/i, '');
      translated = '// ' + comment;
      wasTranslated = true;
    }

    // ─── Common statements ───
    else if (/^MsgBox\s+(.*)/i.test(trimmed)) {
      const match = trimmed.match(/^MsgBox\s+(.*)/i);
      const msg = match[1].replace(/,\s*vb\w+/gi, '');
      translated = 'SpreadsheetApp.getUi().alert(' + msg + ');';
      wasTranslated = true;
    }
    else if (/^Debug\.Print\s+(.*)/i.test(trimmed)) {
      const match = trimmed.match(/^Debug\.Print\s+(.*)/i);
      translated = 'Logger.log(' + match[1] + ');';
      wasTranslated = true;
    }
    else if (/^Exit\s+Sub$/i.test(trimmed)) {
      translated = 'return;';
      wasTranslated = true;
    }
    else if (/^Exit\s+Function$/i.test(trimmed)) {
      translated = 'return;';
      wasTranslated = true;
    }
    else if (/^Exit\s+For$/i.test(trimmed)) {
      translated = 'break;';
      wasTranslated = true;
    }
    else if (/^DoEvents$/i.test(trimmed)) {
      translated = '// DoEvents (not needed in GAS)';
      wasTranslated = true;
    }

    // Application properties (no-ops in GAS)
    else if (/^Application\.ScreenUpdating\s*=\s*/i.test(trimmed)) {
      translated = '// ' + trimmed + ' (not needed in GAS)';
      wasTranslated = true;
    }
    else if (/^Application\.Calculation\s*=/i.test(trimmed)) {
      translated = '// ' + trimmed + ' (not needed in GAS)';
      wasTranslated = true;
    }
    else if (/^Application\.EnableEvents\s*=/i.test(trimmed)) {
      translated = '// ' + trimmed + ' (not needed in GAS)';
      wasTranslated = true;
    }
    else if (/^Application\.DisplayAlerts\s*=/i.test(trimmed)) {
      translated = '// ' + trimmed + ' (not needed in GAS)';
      wasTranslated = true;
    }

    // ActiveWorkbook.RefreshAll
    else if (/ActiveWorkbook\.RefreshAll/i.test(trimmed)) {
      translated = 'refreshData(); // Was: ActiveWorkbook.RefreshAll';
      wasTranslated = true;
    }

    // General expression/assignment
    else {
      translated = translateStatement_(trimmed);
      if (translated !== trimmed) {
        wasTranslated = true;
      }

      // Handle With block property resolution
      if (inWithBlock && translated.startsWith('.')) {
        translated = withObject + translated;
      }
    }

    if (wasTranslated) {
      linesTranslated++;
    } else {
      // Mark untranslatable
      if (trimmed !== '' && !trimmed.startsWith("'")) {
        untranslatable.push('Line ' + (lineIdx + 1) + ': ' + trimmed);
        translated = '// TODO: Manual conversion needed: ' + trimmed;
      }
      linesSkipped++;
    }

    output.push(indent_(Math.max(0, indentLevel - (translated.endsWith('{') ? 1 : 0))) + translated);
  }

  return {
    translatedCode: output.join('\n'),
    warnings: warnings,
    untranslatable: untranslatable,
    stats: {
      linesProcessed: lines.length,
      linesTranslated: linesTranslated,
      linesSkipped: linesSkipped,
    },
  };
}


// ─── Translation helper functions ───

function translateDim_(dimLine) {
  // Dim x As Integer, y As String → let x; let y;
  const declarations = dimLine.replace(/^Dim\s+/i, '').split(',');
  return declarations.map(function(decl) {
    const name = decl.trim().split(/\s+/)[0];
    return 'let ' + name + ';';
  }).join(' ');
}

function translateParams_(paramsStr) {
  if (!paramsStr || paramsStr.trim() === '') return '';
  return paramsStr.split(',').map(function(p) {
    const parts = p.trim().split(/\s+/);
    // Remove ByVal, ByRef, As Type
    const name = parts.find(function(part) {
      return !/^(ByVal|ByRef|As|Optional|ParamArray)$/i.test(part) &&
             !/^(Integer|Long|String|Boolean|Variant|Object|Double|Single|Date|Byte)$/i.test(part);
    });
    return name || parts[0];
  }).join(', ');
}

function translateExpression_(expr) {
  if (!expr) return expr;

  let result = expr.trim();

  // Remove trailing semicolon if present
  result = result.replace(/;$/, '');

  // Object model translations
  result = result.replace(/ActiveWorkbook/gi, 'SpreadsheetApp.getActiveSpreadsheet()');
  result = result.replace(/ActiveSheet/gi, 'SpreadsheetApp.getActiveSheet()');
  result = result.replace(/ThisWorkbook/gi, 'SpreadsheetApp.getActiveSpreadsheet()');
  result = result.replace(/Worksheets\("([^"]+)"\)/gi, 'ss.getSheetByName("$1")');
  result = result.replace(/Sheets\("([^"]+)"\)/gi, 'ss.getSheetByName("$1")');
  result = result.replace(/Range\("([^"]+)"\)/gi, 'sheet.getRange("$1")');
  result = result.replace(/Cells\((\w+),\s*(\w+)\)/gi, 'sheet.getRange($1, $2)');

  // String functions
  result = result.replace(/Len\(([^)]+)\)/gi, '($1).length');
  result = result.replace(/Mid\(([^,]+),\s*([^,]+),\s*([^)]+)\)/gi, '($1).substr(($2)-1, $3)');
  result = result.replace(/Left\(([^,]+),\s*([^)]+)\)/gi, '($1).substring(0, $2)');
  result = result.replace(/Right\(([^,]+),\s*([^)]+)\)/gi, '($1).slice(-($2))');
  result = result.replace(/Trim\(([^)]+)\)/gi, '($1).trim()');
  result = result.replace(/UCase\(([^)]+)\)/gi, '($1).toUpperCase()');
  result = result.replace(/LCase\(([^)]+)\)/gi, '($1).toLowerCase()');
  result = result.replace(/InStr\(([^,]+),\s*([^)]+)\)/gi, '(($1).indexOf($2) + 1)');
  result = result.replace(/Replace\(([^,]+),\s*([^,]+),\s*([^)]+)\)/gi, '($1).replace($2, $3)');
  result = result.replace(/Split\(([^,]+),\s*([^)]+)\)/gi, '($1).split($2)');
  result = result.replace(/Join\(([^,]+),\s*([^)]+)\)/gi, '($1).join($2)');

  // Type conversions
  result = result.replace(/CInt\(([^)]+)\)/gi, 'parseInt($1)');
  result = result.replace(/CLng\(([^)]+)\)/gi, 'parseInt($1)');
  result = result.replace(/CStr\(([^)]+)\)/gi, 'String($1)');
  result = result.replace(/CDbl\(([^)]+)\)/gi, 'parseFloat($1)');
  result = result.replace(/CBool\(([^)]+)\)/gi, 'Boolean($1)');
  result = result.replace(/CDate\(([^)]+)\)/gi, 'new Date($1)');

  // Boolean/type checks
  result = result.replace(/IsEmpty\(([^)]+)\)/gi, '($1 === "" || $1 === null || $1 === undefined)');
  result = result.replace(/IsNumeric\(([^)]+)\)/gi, '!isNaN($1)');
  result = result.replace(/IsNull\(([^)]+)\)/gi, '($1 === null)');
  result = result.replace(/IsArray\(([^)]+)\)/gi, 'Array.isArray($1)');

  // Date/time
  result = result.replace(/\bNow\b(?!\()/gi, 'new Date()');
  result = result.replace(/\bNow\(\)/gi, 'new Date()');
  result = result.replace(/\bDate\b(?!\()/gi, 'new Date()');

  // VBA operators
  result = result.replace(/\s+&\s+/g, ' + '); // String concatenation
  result = result.replace(/\bAnd\b/gi, '&&');
  result = result.replace(/\bOr\b/gi, '||');
  result = result.replace(/\bNot\s+/gi, '!');
  result = result.replace(/\bMod\b/gi, '%');
  result = result.replace(/\b<>\b/g, '!==');
  result = result.replace(/\bTrue\b/gi, 'true');
  result = result.replace(/\bFalse\b/gi, 'false');
  result = result.replace(/\bNothing\b/gi, 'null');
  result = result.replace(/\bvbCrLf\b/gi, '"\\n"');
  result = result.replace(/\bvbNewLine\b/gi, '"\\n"');
  result = result.replace(/\bvbTab\b/gi, '"\\t"');

  return result;
}

function translateCondition_(condition) {
  return translateExpression_(condition);
}

function translateStatement_(stmt) {
  let result = stmt.trim();

  // Handle property assignments: .Property = value
  result = result.replace(/\.Value\s*=\s*(.+)/i, '.setValue($1)');
  result = result.replace(/\.Formula\s*=\s*(.+)/i, '.setFormula($1)');
  result = result.replace(/\.NumberFormat\s*=\s*(.+)/i, '.setNumberFormat($1)');
  result = result.replace(/\.Font\.Bold\s*=\s*True/i, '.setFontWeight("bold")');
  result = result.replace(/\.Font\.Bold\s*=\s*False/i, '.setFontWeight("normal")');
  result = result.replace(/\.Font\.Size\s*=\s*(.+)/i, '.setFontSize($1)');
  result = result.replace(/\.Font\.Name\s*=\s*(.+)/i, '.setFontFamily($1)');
  result = result.replace(/\.Interior\.Color\s*=\s*(.+)/i, '.setBackground($1)');
  result = result.replace(/\.Font\.Color\s*=\s*(.+)/i, '.setFontColor($1)');
  result = result.replace(/\.HorizontalAlignment\s*=\s*(.+)/i, '.setHorizontalAlignment("center")');
  result = result.replace(/\.ColumnWidth\s*=\s*(.+)/i, '// setColumnWidth($1)');
  result = result.replace(/\.RowHeight\s*=\s*(.+)/i, '// setRowHeight($1)');
  result = result.replace(/\.Select$/i, '// .Select (not needed)');
  result = result.replace(/\.Activate$/i, '// .Activate');

  // Property reads
  result = result.replace(/\.Value(?!\s*=)/gi, '.getValue()');

  // General expression translation
  result = translateExpression_(result);

  // Add semicolons to statements that need them
  if (result && !result.endsWith('{') && !result.endsWith('}') &&
      !result.endsWith(';') && !result.startsWith('//') &&
      !result.startsWith('function ') && !result.startsWith('if ') &&
      !result.startsWith('} else') && !result.startsWith('for ') &&
      !result.startsWith('while ') && !result.startsWith('switch ') &&
      !result.startsWith('case ') && !result.startsWith('default:')) {
    result += ';';
  }

  return result;
}

function indent_(level) {
  let result = '';
  for (let i = 0; i < level; i++) {
    result += '  ';
  }
  return result;
}
