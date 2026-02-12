/**
 * @fileoverview VBA Macro Extractor
 *
 * Extracts VBA macro code from Excel .xlsm files. Uses the CFB (Compound
 * File Binary) library to read the OLE storage embedded within the workbook,
 * then decompresses VBA module streams using the VBA compression algorithm
 * (MS-OVBA specification).
 *
 * @module vbaExtractor
 */

'use strict';

const fs = require('fs');
const XLSX = require('xlsx');

/**
 * Extracts VBA macros from an Excel file.
 *
 * @param {string} filePath - Absolute path to the .xlsm file.
 * @returns {{
 *   hasVba: boolean,
 *   modules: Array<{name: string, type: string, code: string}>,
 *   rawBinarySize: number|null,
 *   error: string|null
 * }}
 */
function extractVba(filePath) {
  const result = {
    hasVba: false,
    modules: [],
    rawBinarySize: null,
    error: null,
  };

  try {
    // Method 1: Use SheetJS bookVBA to get the raw VBA binary
    const wb = XLSX.readFile(filePath, {
      bookVBA: true,
      type: 'file',
    });

    if (!wb.vbaraw) {
      return result;
    }

    result.hasVba = true;
    result.rawBinarySize = wb.vbaraw.length;

    // Parse the VBA project binary to extract module code
    try {
      const modules = parseVbaProject(wb.vbaraw);
      result.modules = modules;
    } catch (parseErr) {
      // Fallback: try to extract module names at minimum
      result.error = `VBA parsing error: ${parseErr.message}. Module names may be incomplete.`;
      try {
        const moduleNames = extractModuleNames(wb.vbaraw);
        result.modules = moduleNames.map((name) => ({
          name: name,
          type: 'unknown',
          code: '// VBA code could not be decompressed. Use oletools for full extraction.',
        }));
      } catch (e) {
        result.error = `VBA extraction failed: ${e.message}. VBA detected but code not extractable.`;
      }
    }
  } catch (err) {
    result.error = `File read error: ${err.message}`;
  }

  return result;
}

/**
 * Parses a VBA project binary (from wb.vbaraw) to extract module names and code.
 *
 * The VBA project binary is a CFB (Compound File Binary Format) container
 * with the following structure:
 *   VBA/
 *     dir           - Directory stream listing all modules
 *     Module1       - Compressed VBA code for Module1
 *     ThisWorkbook  - Compressed VBA code for ThisWorkbook
 *     Sheet1        - Compressed VBA code for Sheet1
 *     ...
 *
 * @param {Buffer} vbaRaw - The raw VBA project binary.
 * @returns {Array<{name: string, type: string, code: string}>}
 */
function parseVbaProject(vbaRaw) {
  const modules = [];

  try {
    const CFB = require('cfb');
    const cfb = CFB.read(vbaRaw, { type: 'buffer' });

    // Find the dir stream to get module listing
    const dirEntry = CFB.find(cfb, '/VBA/dir');
    let moduleNames = [];

    if (dirEntry) {
      // Decompress the dir stream
      const dirData = decompressVba(dirEntry.content);
      moduleNames = parseDirStream(dirData);
    }

    // If we couldn't parse dir, try to discover modules from CFB entries
    if (moduleNames.length === 0) {
      for (const entry of cfb.FileIndex) {
        if (entry.name && !entry.name.startsWith('__') &&
            entry.name !== 'dir' && entry.name !== '_VBA_PROJECT' &&
            entry.name !== 'PROJECT' && entry.name !== 'PROJECTwm' &&
            entry.type === 2) {
          // Check if it's under VBA directory
          const fullPath = CFB.utils.cfb_get_path(cfb, entry);
          if (fullPath && fullPath.includes('VBA')) {
            moduleNames.push({
              name: entry.name,
              type: classifyModuleType(entry.name),
            });
          }
        }
      }
    }

    // Extract code from each module
    for (const mod of moduleNames) {
      const modEntry = CFB.find(cfb, `/VBA/${mod.name}`);
      if (modEntry && modEntry.content && modEntry.content.length > 0) {
        try {
          const decompressed = decompressVba(modEntry.content);
          const code = extractCodeFromModule(decompressed);
          modules.push({
            name: mod.name,
            type: mod.type,
            code: code || '// Code could not be decompressed',
          });
        } catch (e) {
          modules.push({
            name: mod.name,
            type: mod.type,
            code: `// Decompression error: ${e.message}`,
          });
        }
      }
    }
  } catch (e) {
    // CFB parsing failed — try simple string scanning
    const scanned = scanForVbaStrings(vbaRaw);
    if (scanned.length > 0) {
      return scanned;
    }
    throw e;
  }

  return modules;
}

/**
 * Decompresses VBA compressed data using the MS-OVBA decompression algorithm.
 *
 * The algorithm uses a combination of literal bytes and copy tokens:
 *   - Each compressed chunk starts with a 2-byte header
 *   - Then a flag byte followed by 8 data elements
 *   - Flag bit 0 = literal byte, flag bit 1 = copy token (offset + length)
 *
 * @param {Buffer} compressed - The compressed VBA data.
 * @returns {Buffer} The decompressed data.
 */
function decompressVba(compressed) {
  if (!compressed || compressed.length === 0) {
    return Buffer.alloc(0);
  }

  const output = [];
  let pos = 0;

  // First byte should be 0x01 (signature)
  if (compressed[0] === 0x01) {
    pos = 1;
  }

  while (pos < compressed.length) {
    // Read chunk header (2 bytes, little-endian)
    if (pos + 1 >= compressed.length) break;

    const header = compressed[pos] | (compressed[pos + 1] << 8);
    pos += 2;

    const chunkSize = (header & 0x0fff) + 3; // Size includes header
    const chunkIsCompressed = (header & 0x8000) !== 0;
    const chunkEnd = Math.min(pos + chunkSize - 2, compressed.length);

    if (!chunkIsCompressed) {
      // Raw data — copy 4096 bytes directly
      while (pos < chunkEnd) {
        output.push(compressed[pos++]);
      }
      continue;
    }

    // Compressed chunk
    const chunkStart = output.length;

    while (pos < chunkEnd) {
      // Read flag byte
      if (pos >= compressed.length) break;
      const flagByte = compressed[pos++];

      for (let bit = 0; bit < 8 && pos < chunkEnd; bit++) {
        if ((flagByte & (1 << bit)) === 0) {
          // Literal byte
          if (pos < compressed.length) {
            output.push(compressed[pos++]);
          }
        } else {
          // Copy token
          if (pos + 1 >= compressed.length) break;

          const token = compressed[pos] | (compressed[pos + 1] << 8);
          pos += 2;

          // Calculate bit sizes for offset and length
          const decompressedChunkSoFar = output.length - chunkStart;
          let bitCount = 4;
          let powVal = 16;
          while (powVal < decompressedChunkSoFar && bitCount < 12) {
            bitCount++;
            powVal *= 2;
          }

          const lengthMask = (1 << (16 - bitCount)) - 1;
          const offsetMask = ~lengthMask & 0xffff;

          const length = (token & lengthMask) + 3;
          const offset = ((token & offsetMask) >> (16 - bitCount)) + 1;

          // Copy bytes from output buffer
          const copyStart = output.length - offset;
          for (let i = 0; i < length; i++) {
            if (copyStart + i >= 0 && copyStart + i < output.length) {
              output.push(output[copyStart + i]);
            } else {
              output.push(0);
            }
          }
        }
      }
    }
  }

  return Buffer.from(output);
}

/**
 * Parses the VBA dir stream to extract module names and types.
 *
 * @param {Buffer} dirData - Decompressed dir stream data.
 * @returns {Array<{name: string, type: string}>}
 */
function parseDirStream(dirData) {
  const modules = [];

  try {
    const text = dirData.toString('utf-8');

    // Look for module names — they typically appear as readable strings
    // after MODULE records (ID 0x0019)
    let pos = 0;
    while (pos < dirData.length - 6) {
      const id = dirData[pos] | (dirData[pos + 1] << 8);
      const size = dirData[pos + 2] | (dirData[pos + 3] << 8) |
                   (dirData[pos + 4] << 16) | (dirData[pos + 5] << 24);

      if (id === 0x0019 && size > 0 && size < 256) {
        // MODULENAME record
        const name = dirData.slice(pos + 6, pos + 6 + size).toString('ascii').replace(/\0/g, '');
        if (name && /^[a-zA-Z_]\w*$/.test(name)) {
          modules.push({
            name: name,
            type: classifyModuleType(name),
          });
        }
      }

      pos += 6 + Math.max(0, size);
      if (size <= 0) pos += 1; // Prevent infinite loop
    }
  } catch (e) {
    // Fallback: scan for recognizable module names
    const text = dirData.toString('ascii');
    const names = text.match(/(?:Module\d+|ThisWorkbook|Sheet\d+)/g);
    if (names) {
      const unique = [...new Set(names)];
      for (const name of unique) {
        modules.push({ name, type: classifyModuleType(name) });
      }
    }
  }

  return modules;
}

/**
 * Extracts the readable VBA code from a decompressed module stream.
 * The code starts after the "Attribute" declarations section.
 *
 * @param {Buffer} decompressed - Decompressed module data.
 * @returns {string}
 */
function extractCodeFromModule(decompressed) {
  let text = decompressed.toString('utf-8');

  // Remove null bytes and control characters (except newlines/tabs)
  text = text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');

  // The actual code typically starts after the Attribute lines
  const lines = text.split(/\r?\n/);
  let codeStart = 0;
  let foundAttribute = false;

  for (let i = 0; i < lines.length; i++) {
    if (lines[i].trim().startsWith('Attribute ')) {
      foundAttribute = true;
    } else if (foundAttribute && !lines[i].trim().startsWith('Attribute ')) {
      codeStart = i;
      break;
    }
  }

  const codeLines = lines.slice(codeStart);
  return codeLines.join('\n').trim();
}

/**
 * Classifies a VBA module by its name.
 * @param {string} name
 * @returns {string} Module type: 'standard', 'class', 'document', 'form'
 */
function classifyModuleType(name) {
  const lower = name.toLowerCase();
  if (lower.startsWith('sheet') || lower === 'thisworkbook') return 'document';
  if (lower.startsWith('userform') || lower.startsWith('frm')) return 'form';
  if (lower.startsWith('class') || lower.startsWith('cls')) return 'class';
  return 'standard';
}

/**
 * Scans binary data for recognizable VBA code strings as a last resort.
 * @param {Buffer} data
 * @returns {Array<{name: string, type: string, code: string}>}
 */
function scanForVbaStrings(data) {
  const modules = [];
  const text = data.toString('ascii');

  // Look for Sub/Function declarations
  const subPattern = /(?:Public\s+|Private\s+)?(?:Sub|Function)\s+(\w+)\s*\(/g;
  let match;
  const foundSubs = new Set();

  while ((match = subPattern.exec(text)) !== null) {
    foundSubs.add(match[1]);
  }

  if (foundSubs.size > 0) {
    // Try to extract surrounding code
    for (const subName of foundSubs) {
      const startIdx = text.indexOf(`Sub ${subName}`);
      const funcIdx = text.indexOf(`Function ${subName}`);
      const idx = startIdx >= 0 ? startIdx : funcIdx;

      if (idx >= 0) {
        // Find End Sub or End Function
        const endSub = text.indexOf('End Sub', idx);
        const endFunc = text.indexOf('End Function', idx);
        const endIdx = endSub >= 0 ? endSub + 7 : (endFunc >= 0 ? endFunc + 12 : idx + 500);

        const code = text.substring(idx, Math.min(endIdx, idx + 5000))
          .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');

        modules.push({
          name: subName,
          type: 'standard',
          code: code.trim(),
        });
      }
    }
  }

  return modules;
}

/**
 * Extracts just module names from VBA binary without full decompression.
 * @param {Buffer} vbaRaw
 * @returns {string[]}
 */
function extractModuleNames(vbaRaw) {
  const names = [];
  const text = vbaRaw.toString('ascii');

  // Common VBA module names pattern
  const patterns = [
    /Module\d+/g,
    /ThisWorkbook/g,
    /Sheet\d+/g,
    /UserForm\d*/g,
  ];

  const seen = new Set();
  for (const pattern of patterns) {
    let match;
    while ((match = pattern.exec(text)) !== null) {
      if (!seen.has(match[0])) {
        seen.add(match[0]);
        names.push(match[0]);
      }
    }
  }

  return names;
}

module.exports = { extractVba };
