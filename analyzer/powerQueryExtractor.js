/**
 * @fileoverview Power Query M Code Extractor
 *
 * Extracts Power Query (M language) code from Excel files by parsing the
 * DataMashup binary format embedded in customXml/item1.xml.
 *
 * Binary format:
 *   - Read customXml/item1.xml from the .xlsm ZIP
 *   - Decode UTF-16-LE content
 *   - Find base64 content within <DataMashup> tags
 *   - Base64 decode to binary
 *   - Parse: uint32 version, uint32 pkgLen, byte[pkgLen] innerZip, ...
 *   - Inner ZIP contains Formulas/Section1.m with the M code
 *
 * @module powerQueryExtractor
 */

'use strict';

const fs = require('fs');
const JSZip = require('jszip');

/**
 * Extracts Power Query M code from an Excel file.
 *
 * @param {string} filePath - Absolute path to the Excel file.
 * @returns {Promise<{connections: Array<{name: string, mCode: string}>, rawMCode: string|null}>}
 */
async function extractPowerQuery(filePath) {
  const result = {
    connections: [],
    rawMCode: null,
  };

  try {
    const fileBuffer = fs.readFileSync(filePath);
    const zip = await JSZip.loadAsync(fileBuffer);

    // Step 1: Find customXml/item*.xml files
    const customXmlFiles = Object.keys(zip.files).filter(
      (f) => f.startsWith('customXml/item') && f.endsWith('.xml')
    );

    if (customXmlFiles.length === 0) {
      return result; // No Power Query
    }

    // Step 2: Try each customXml file for DataMashup content
    for (const xmlPath of customXmlFiles) {
      try {
        const rawBytes = await zip.files[xmlPath].async('uint8array');

        // Try UTF-16-LE first, then UTF-8
        let text = tryDecodeUtf16LE(rawBytes);
        if (!text || !text.includes('DataMashup')) {
          text = new TextDecoder('utf-8').decode(rawBytes);
        }

        if (!text.includes('DataMashup')) {
          continue;
        }

        // Step 3: Extract base64 content between DataMashup tags
        const b64Match = text.match(/>([A-Za-z0-9+/=\s]+)<\/DataMashup>/);
        if (!b64Match) continue;

        const b64Content = b64Match[1].replace(/\s/g, '');
        const decoded = Buffer.from(b64Content, 'base64');

        // Step 4: Parse DataMashup binary format
        const mCode = parseDataMashupBinary(decoded);
        if (mCode) {
          result.rawMCode = mCode;
          result.connections = parseMCodeConnections(mCode);
        }

        break; // Found it, stop looking
      } catch (innerErr) {
        // Try next customXml file
        continue;
      }
    }

    // Also try to extract from xl/connections.xml for connection metadata
    const connectionsXml = zip.files['xl/connections.xml'];
    if (connectionsXml) {
      try {
        const connText = await connectionsXml.async('string');
        const connNames = extractConnectionNames(connText);
        // Merge connection names with M code connections
        for (const conn of result.connections) {
          const match = connNames.find(
            (cn) => cn.toLowerCase() === conn.name.toLowerCase()
          );
          if (match) {
            conn.connectionName = match;
          }
        }
      } catch (e) {
        // Non-critical
      }
    }
  } catch (err) {
    console.error(`Power Query extraction error: ${err.message}`);
  }

  return result;
}

/**
 * Attempts to decode a byte array as UTF-16-LE.
 * @param {Uint8Array} bytes
 * @returns {string|null}
 */
function tryDecodeUtf16LE(bytes) {
  try {
    // Check for UTF-16-LE BOM (FF FE) or just try decoding
    const decoder = new TextDecoder('utf-16le', { fatal: false });
    const text = decoder.decode(bytes);
    // Quick sanity check — valid UTF-16 will have recognizable XML
    if (text.includes('<') && text.includes('>')) {
      return text;
    }
    return null;
  } catch (e) {
    return null;
  }
}

/**
 * Parses the DataMashup binary format to extract M code.
 *
 * Format:
 *   uint32 version
 *   uint32 packageLength
 *   byte[packageLength] packageZip  (contains Formulas/Section1.m)
 *   uint32 permissionsLength
 *   byte[permissionsLength] permissions
 *   ... more optional sections
 *
 * @param {Buffer} data - The decoded DataMashup binary.
 * @returns {string|null} The M code, or null if not found.
 */
function parseDataMashupBinary(data) {
  if (data.length < 8) return null;

  // Method 1: Parse structured format
  try {
    const version = data.readUInt32LE(0);
    const pkgLen = data.readUInt32LE(4);

    if (pkgLen > 0 && pkgLen < data.length - 8) {
      const pkgData = data.slice(8, 8 + pkgLen);

      // Check if it starts with PK (ZIP signature)
      if (pkgData[0] === 0x50 && pkgData[1] === 0x4b) {
        const mCode = extractMCodeFromZip(pkgData);
        if (mCode) return mCode;
      }
    }
  } catch (e) {
    // Fall through to Method 2
  }

  // Method 2: Scan for PK signature anywhere in the binary
  try {
    for (let i = 0; i < data.length - 4; i++) {
      if (
        data[i] === 0x50 &&
        data[i + 1] === 0x4b &&
        data[i + 2] === 0x03 &&
        data[i + 3] === 0x04
      ) {
        // Found ZIP local file header — find the end
        for (let j = i; j < data.length - 4; j++) {
          if (
            data[j] === 0x50 &&
            data[j + 1] === 0x4b &&
            data[j + 2] === 0x05 &&
            data[j + 3] === 0x06
          ) {
            const endPos = j + 22; // Minimum EOCD size
            const zipData = data.slice(i, Math.min(endPos, data.length));
            const mCode = extractMCodeFromZip(zipData);
            if (mCode) return mCode;
            break;
          }
        }
        break;
      }
    }
  } catch (e) {
    // Couldn't find M code
  }

  return null;
}

/**
 * Extracts M code from an inner ZIP buffer (synchronous using adm-zip).
 * @param {Buffer} zipData
 * @returns {string|null}
 */
function extractMCodeFromZip(zipData) {
  try {
    const AdmZip = require('adm-zip');
    const innerZip = new AdmZip(Buffer.from(zipData));
    const entries = innerZip.getEntries();

    // Look for Formulas/Section1.m or any .m file
    let mCode = null;

    for (const entry of entries) {
      if (entry.entryName.endsWith('.m') || entry.entryName.includes('Section')) {
        try {
          const content = entry.getData().toString('utf-8');
          if (content.includes('let') || content.includes('Source') || content.includes('=')) {
            if (!mCode) {
              mCode = content;
            } else {
              mCode += '\n\n// --- ' + entry.entryName + ' ---\n' + content;
            }
          }
        } catch (e) {
          // Skip binary entries
        }
      }
    }

    return mCode;
  } catch (e) {
    return null;
  }
}

/**
 * Parses M code to extract individual query/connection definitions.
 *
 * M code typically has the format:
 *   section Section1;
 *   shared QueryName = let
 *     Source = ...,
 *     ...
 *   in FinalStep;
 *
 * @param {string} mCode - The raw M code string.
 * @returns {Array<{name: string, mCode: string}>}
 */
function parseMCodeConnections(mCode) {
  const connections = [];

  // Pattern 1: shared QueryName = let ... in ...;
  const sharedPattern = /shared\s+(\w+)\s*=\s*(let[\s\S]*?in\s+\w[\s\S]*?);/gi;
  let match;

  while ((match = sharedPattern.exec(mCode)) !== null) {
    connections.push({
      name: match[1],
      mCode: match[2].trim(),
    });
  }

  // Pattern 2: If no shared keyword, try to find let...in blocks
  if (connections.length === 0) {
    const letPattern = /let\s+([\s\S]*?)in\s+(\w+)/gi;
    let idx = 0;
    while ((match = letPattern.exec(mCode)) !== null) {
      connections.push({
        name: `Query${idx + 1}`,
        mCode: match[0].trim(),
      });
      idx++;
    }
  }

  // If still nothing but we have raw M code, add it as a single connection
  if (connections.length === 0 && mCode && mCode.trim().length > 0) {
    connections.push({
      name: 'DefaultQuery',
      mCode: mCode.trim(),
    });
  }

  return connections;
}

/**
 * Extracts connection names from xl/connections.xml.
 * @param {string} xmlText - The connections.xml content.
 * @returns {string[]}
 */
function extractConnectionNames(xmlText) {
  const names = [];
  const namePattern = /name="([^"]+)"/gi;
  let match;
  while ((match = namePattern.exec(xmlText)) !== null) {
    names.push(match[1]);
  }
  return names;
}

module.exports = { extractPowerQuery };
