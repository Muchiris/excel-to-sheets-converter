/**
 * @fileoverview Slicer Configuration Extractor
 *
 * Extracts Excel slicer definitions from the .xlsm/.xlsx ZIP structure.
 * Slicers are stored in:
 *   - xl/slicers/slicer1.xml (slicer definitions)
 *   - xl/slicerCaches/slicerCache1.xml (slicer data cache with source info)
 *
 * @module slicerExtractor
 */

'use strict';

const fs = require('fs');
const JSZip = require('jszip');

/**
 * Extracts slicer configurations from an Excel file.
 *
 * @param {string} filePath - Absolute path to the Excel file.
 * @returns {Promise<Array<{
 *   name: string,
 *   caption: string,
 *   columnName: string,
 *   style: string,
 *   columnCount: number,
 *   rowHeight: number,
 *   sortOrder: string,
 *   sourceTable: string|null,
 *   cacheInfo: object|null
 * }>>}
 */
async function extractSlicers(filePath) {
  const slicers = [];

  try {
    const fileBuffer = fs.readFileSync(filePath);
    const zip = await JSZip.loadAsync(fileBuffer);

    // Step 1: Find slicer definition files
    const slicerFiles = Object.keys(zip.files).filter(
      (f) => f.match(/xl\/slicers\/slicer\d*\.xml$/i)
    );

    // Step 2: Find slicer cache files
    const cacheFiles = Object.keys(zip.files).filter(
      (f) => f.match(/xl\/slicerCaches\/slicerCache\d*\.xml$/i)
    );

    // Step 3: Parse slicer caches first (for source table info)
    const cacheMap = {};
    for (const cachePath of cacheFiles) {
      try {
        const cacheXml = await zip.files[cachePath].async('string');
        const cacheInfo = parseSlicerCache(cacheXml);
        if (cacheInfo) {
          cacheMap[cacheInfo.name] = cacheInfo;
        }
      } catch (e) {
        console.error(`Error parsing slicer cache ${cachePath}: ${e.message}`);
      }
    }

    // Step 4: Parse slicer definitions
    for (const slicerPath of slicerFiles) {
      try {
        const slicerXml = await zip.files[slicerPath].async('string');
        const parsedSlicers = parseSlicerDefinitions(slicerXml);

        for (const slicer of parsedSlicers) {
          // Try to match with cache for source table info
          const cache = cacheMap[slicer.cacheName] || findCacheByColumn(cacheMap, slicer.columnName);
          if (cache) {
            slicer.sourceTable = cache.sourceTable;
            slicer.sourceColumn = cache.sourceColumn;
            slicer.cacheInfo = cache;
          }

          slicers.push(slicer);
        }
      } catch (e) {
        console.error(`Error parsing slicer file ${slicerPath}: ${e.message}`);
      }
    }

    // Step 5: If no slicer XML files found, check for slicer references in drawings
    if (slicers.length === 0) {
      const drawingFiles = Object.keys(zip.files).filter(
        (f) => f.match(/xl\/drawings\/drawing\d*\.xml$/i)
      );

      for (const drawingPath of drawingFiles) {
        try {
          const drawingXml = await zip.files[drawingPath].async('string');
          if (drawingXml.includes('slicer') || drawingXml.includes('Slicer')) {
            // Slicers detected in drawings but couldn't parse definitions
            slicers.push({
              name: 'DetectedSlicer',
              caption: 'Unknown',
              columnName: 'unknown',
              style: 'SlicerStyleDark6',
              columnCount: 1,
              rowHeight: 0,
              sortOrder: 'ascending',
              sourceTable: null,
              cacheInfo: null,
              detectedOnly: true,
            });
          }
        } catch (e) {
          // Non-critical
        }
      }
    }
  } catch (err) {
    console.error(`Slicer extraction error: ${err.message}`);
  }

  return slicers;
}

/**
 * Parses a slicer definition XML file.
 *
 * Expected XML structure:
 * <slicers>
 *   <slicer name="Slicer_WH" cache="Slicer_WH" caption="WH"
 *           columnCount="3" style="SlicerStyleDark6" ...>
 *   </slicer>
 * </slicers>
 *
 * @param {string} xml - The slicer XML content.
 * @returns {Array<object>} Parsed slicer definitions.
 */
function parseSlicerDefinitions(xml) {
  const slicers = [];

  // Match <slicer ...> or <mc:AlternateContent> containing slicer elements
  // Use a flexible regex since namespace prefixes vary
  const slicerPattern = /<(?:\w+:)?slicer\s+([^>]+?)\/?\s*>/gi;
  let match;

  while ((match = slicerPattern.exec(xml)) !== null) {
    const attrs = match[1];

    const slicer = {
      name: extractAttr(attrs, 'name') || 'Unknown',
      cacheName: extractAttr(attrs, 'cache') || '',
      caption: extractAttr(attrs, 'caption') || extractAttr(attrs, 'name') || '',
      columnName: '', // Will be set from caption or cache
      style: extractAttr(attrs, 'style') || 'SlicerStyleDark6',
      columnCount: parseInt(extractAttr(attrs, 'columnCount') || '1', 10),
      rowHeight: parseFloat(extractAttr(attrs, 'rowHeight') || '0'),
      sortOrder: 'ascending',
      sourceTable: null,
      cacheInfo: null,
    };

    // Caption usually matches the column name
    slicer.columnName = slicer.caption || slicer.name.replace('Slicer_', '');

    // Check for sort order attributes
    if (attrs.includes('sortOrder')) {
      slicer.sortOrder = extractAttr(attrs, 'sortOrder') || 'ascending';
    }

    // Check for locked state
    slicer.lockedPosition = attrs.includes('lockedPosition="1"');

    slicers.push(slicer);
  }

  return slicers;
}

/**
 * Parses a slicer cache XML file.
 *
 * Expected structure:
 * <slicerCacheDefinition name="Slicer_WH" sourceName="WH">
 *   <extLst>
 *     <ext>
 *       <tableSlicerCache tableId="1" column="1" sortOrder="ascending"/>
 *     </ext>
 *   </extLst>
 * </slicerCacheDefinition>
 *
 * @param {string} xml - The slicer cache XML content.
 * @returns {object|null}
 */
function parseSlicerCache(xml) {
  try {
    // Extract the cache definition attributes
    const defMatch = xml.match(/<(?:\w+:)?slicerCacheDefinition\s+([^>]+)>/i);
    if (!defMatch) return null;

    const attrs = defMatch[1];
    const name = extractAttr(attrs, 'name');
    const sourceName = extractAttr(attrs, 'sourceName');

    // Try to find table reference
    let sourceTable = null;
    let sourceColumn = null;

    // Look for tableSlicerCache element
    const tableSlicerMatch = xml.match(/<(?:\w+:)?tableSlicerCache\s+([^>]+)/i);
    if (tableSlicerMatch) {
      const tableAttrs = tableSlicerMatch[1];
      const tableId = extractAttr(tableAttrs, 'tableId');
      sourceColumn = extractAttr(tableAttrs, 'column');
      // tableId references the table, but we'd need to cross-reference with tables XML
      sourceTable = `Table_${tableId}`;
    }

    // Also check for pivotTable source
    const pivotMatch = xml.match(/<(?:\w+:)?pivotTables\s*>[\s\S]*?pivotTable\s+([^>]+)/i);
    if (pivotMatch) {
      const pivotAttrs = pivotMatch[1];
      sourceTable = extractAttr(pivotAttrs, 'name') || sourceTable;
    }

    return {
      name: name,
      sourceName: sourceName,
      sourceTable: sourceTable,
      sourceColumn: sourceColumn || sourceName,
    };
  } catch (e) {
    return null;
  }
}

/**
 * Finds a cache entry by column name.
 * @param {Object} cacheMap - Map of cache name → cache info.
 * @param {string} columnName - Column name to search for.
 * @returns {object|null}
 */
function findCacheByColumn(cacheMap, columnName) {
  for (const key of Object.keys(cacheMap)) {
    const cache = cacheMap[key];
    if (
      cache.sourceName === columnName ||
      cache.sourceColumn === columnName ||
      key.includes(columnName)
    ) {
      return cache;
    }
  }
  return null;
}

/**
 * Extracts an XML attribute value from an attributes string.
 * @param {string} attrs - The attributes portion of an XML tag.
 * @param {string} name - The attribute name to find.
 * @returns {string|null}
 */
function extractAttr(attrs, name) {
  // Handle both name="value" and ns:name="value"
  const pattern = new RegExp(`(?:^|\\s)(?:\\w+:)?${name}="([^"]*)"`, 'i');
  const match = attrs.match(pattern);
  return match ? match[1] : null;
}

module.exports = { extractSlicers };
