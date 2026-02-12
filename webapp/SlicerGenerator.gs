/**
 * ============================================================================
 * SLICER GENERATOR — Generates SlicerSidebar.html from manifest
 * ============================================================================
 * Creates a complete HTML sidebar with interactive slicer controls matching
 * the Excel slicer configurations. Supports dynamic slicer counts,
 * grid/list layouts, and configurable color themes.
 * ============================================================================
 */

/**
 * Generates a complete SlicerSidebar.html from slicer configurations.
 *
 * @param {object} manifest - The analysis manifest.
 * @returns {string} Complete HTML source for the slicer sidebar.
 */
function generateSlicerHtml(manifest) {
  const slicers = manifest.slicers || [];

  if (slicers.length === 0) {
    return '<!-- No slicers configured -->\n<html><body><p>No slicers available.</p></body></html>';
  }

  const parts = [];

  // HTML head
  parts.push('<!DOCTYPE html>');
  parts.push('<html>');
  parts.push('<head>');
  parts.push('  <base target="_top">');
  parts.push('  <style>');
  parts.push(generateSlicerCss_(slicers));
  parts.push('  </style>');
  parts.push('</head>');
  parts.push('<body>');

  // Refresh button
  parts.push('  <div class="refresh-bar">');
  parts.push('    <button class="refresh-btn" onclick="refreshData()">🔄 Refresh Data</button>');
  parts.push('  </div>');

  // Generate each slicer
  for (let i = 0; i < slicers.length; i++) {
    parts.push(generateSlicerSection_(slicers[i], i));
  }

  // Action buttons
  parts.push('  <div class="actions">');
  parts.push('    <button class="btn-apply" onclick="applyFilters()">Apply Filters</button>');
  parts.push('    <button class="btn-clear" onclick="clearAll()">Clear All</button>');
  parts.push('  </div>');

  // Status bar
  parts.push('  <div class="status-bar" id="statusBar">Ready</div>');

  // JavaScript
  parts.push('  <script>');
  parts.push(generateSlicerJs_(slicers));
  parts.push('  </script>');

  parts.push('</body>');
  parts.push('</html>');

  return parts.join('\n');
}


// ===== CSS Generator =====
function generateSlicerCss_(slicers) {
  const primaryColor = getSlicerStyleColor_(slicers[0].style);
  const darkColor = darkenColor_(primaryColor, 20);

  let css = '';
  css += '    * { margin: 0; padding: 0; box-sizing: border-box; }\n';
  css += '    body { font-family: "Segoe UI", Roboto, sans-serif; font-size: 13px; background: #f5f5f5; }\n';
  css += '    \n';

  // Refresh bar
  css += '    .refresh-bar { padding: 8px; background: #fff; border-bottom: 1px solid #ddd; }\n';
  css += '    .refresh-btn { width: 100%; padding: 8px; background: #217346; color: #fff; border: none; border-radius: 4px; cursor: pointer; font-size: 13px; font-weight: 600; }\n';
  css += '    .refresh-btn:hover { background: #1a5c38; }\n';
  css += '    \n';

  // Slicer container
  css += '    .slicer { margin: 8px; background: #fff; border-radius: 6px; box-shadow: 0 1px 3px rgba(0,0,0,0.12); overflow: hidden; }\n';
  css += '    .slicer-header { padding: 10px 12px; color: #fff; font-weight: 600; font-size: 13px; ';
  css += 'background: linear-gradient(135deg, ' + primaryColor + ', ' + darkColor + '); ';
  css += 'display: flex; justify-content: space-between; align-items: center; }\n';
  css += '    .slicer-controls { display: flex; gap: 8px; }\n';
  css += '    .slicer-controls a { color: rgba(255,255,255,0.8); text-decoration: none; font-size: 11px; cursor: pointer; }\n';
  css += '    .slicer-controls a:hover { color: #fff; }\n';
  css += '    \n';

  // Slicer body
  css += '    .slicer-body { max-height: 200px; overflow-y: auto; padding: 4px; }\n';

  // Grid layout (for multi-column slicers)
  for (let i = 0; i < slicers.length; i++) {
    if (slicers[i].columnCount > 1) {
      css += '    .slicer-grid-' + i + ' { display: grid; grid-template-columns: repeat(' + slicers[i].columnCount + ', 1fr); gap: 2px; }\n';
    }
  }

  // Slicer items
  css += '    .slicer-item { padding: 5px 8px; border-radius: 3px; cursor: pointer; user-select: none; transition: background 0.15s; display: flex; justify-content: space-between; align-items: center; }\n';
  css += '    .slicer-item:hover { background: #e8f0fe; }\n';
  css += '    .slicer-item.selected { background: ' + primaryColor + '1a; border: 1px solid ' + primaryColor + '4d; }\n';
  css += '    .slicer-item.deselected { opacity: 0.5; }\n';
  css += '    .slicer-item .count { font-size: 10px; color: #999; margin-left: 4px; }\n';
  css += '    \n';

  // Loading spinner
  css += '    .loading { text-align: center; padding: 20px; color: #999; }\n';
  css += '    .spinner { display: inline-block; width: 20px; height: 20px; border: 2px solid #ddd; border-top-color: ' + primaryColor + '; border-radius: 50%; animation: spin 0.6s linear infinite; }\n';
  css += '    @keyframes spin { to { transform: rotate(360deg); } }\n';
  css += '    \n';

  // Action buttons
  css += '    .actions { padding: 8px; display: flex; gap: 8px; }\n';
  css += '    .btn-apply { flex: 1; padding: 8px; background: ' + primaryColor + '; color: #fff; border: none; border-radius: 4px; cursor: pointer; font-weight: 600; }\n';
  css += '    .btn-apply:hover { background: ' + darkColor + '; }\n';
  css += '    .btn-clear { flex: 1; padding: 8px; background: #fff; color: #333; border: 1px solid #ddd; border-radius: 4px; cursor: pointer; }\n';
  css += '    .btn-clear:hover { background: #f5f5f5; }\n';
  css += '    \n';

  // Status bar
  css += '    .status-bar { padding: 6px 12px; font-size: 11px; color: #666; background: #f9f9f9; border-top: 1px solid #eee; }\n';
  css += '    .status-bar.success { color: #217346; background: #e6f5ec; }\n';
  css += '    .status-bar.error { color: #c62828; background: #fde8e8; }\n';

  return css;
}


// ===== Slicer Section Generator =====
function generateSlicerSection_(slicer, index) {
  const isGrid = slicer.columnCount > 1;

  let html = '';
  html += '  <div class="slicer" id="slicer' + index + '">\n';
  html += '    <div class="slicer-header">\n';
  html += '      <span>' + (slicer.caption || slicer.columnName) + '</span>\n';
  html += '      <div class="slicer-controls">\n';
  html += '        <a onclick="selectAll(' + index + ')">All</a>\n';
  html += '        <a onclick="selectNone(' + index + ')">None</a>\n';
  html += '      </div>\n';
  html += '    </div>\n';
  html += '    <div class="slicer-body">\n';
  html += '      <div id="slicerItems' + index + '" class="' + (isGrid ? 'slicer-grid-' + index : '') + '">\n';
  html += '        <div class="loading"><div class="spinner"></div><br>Loading...</div>\n';
  html += '      </div>\n';
  html += '    </div>\n';
  html += '  </div>\n';

  return html;
}


// ===== JavaScript Generator =====
function generateSlicerJs_(slicers) {
  let js = '';

  // Slicer configuration
  js += '    const SLICER_CONFIG = [\n';
  for (let i = 0; i < slicers.length; i++) {
    js += '      { index: ' + i + ', columnName: "' + slicers[i].columnName + '", caption: "' + (slicers[i].caption || slicers[i].columnName) + '", columnCount: ' + slicers[i].columnCount + ' },\n';
  }
  js += '    ];\n\n';

  // State management
  js += '    const slicerData = {};\n';
  js += '    const slicerSelections = {};\n\n';

  // Initialize
  js += '    function init() {\n';
  js += '      SLICER_CONFIG.forEach(function(config) {\n';
  js += '        slicerSelections[config.index] = new Set();\n';
  js += '        loadSlicerValues(config.index, config.columnName);\n';
  js += '      });\n';
  js += '    }\n\n';

  // Load slicer values
  js += '    function loadSlicerValues(index, columnName) {\n';
  js += '      google.script.run\n';
  js += '        .withSuccessHandler(function(values) {\n';
  js += '          slicerData[index] = values;\n';
  js += '          slicerSelections[index] = new Set(values.map(function(v) { return v.value; }));\n';
  js += '          renderSlicer(index, values);\n';
  js += '        })\n';
  js += '        .withFailureHandler(function(err) {\n';
  js += '          document.getElementById("slicerItems" + index).innerHTML = "<p style=\\"color:red;padding:10px\\">Error: " + err.message + "</p>";\n';
  js += '        })\n';
  js += '        .getSlicerValues(columnName);\n';
  js += '    }\n\n';

  // Render slicer
  js += '    function renderSlicer(index, values) {\n';
  js += '      const container = document.getElementById("slicerItems" + index);\n';
  js += '      const config = SLICER_CONFIG[index];\n';
  js += '      const isGrid = config.columnCount > 1;\n';
  js += '      let html = "";\n';
  js += '      values.forEach(function(item) {\n';
  js += '        const isSelected = slicerSelections[index].has(item.value);\n';
  js += '        const cls = isSelected ? "slicer-item selected" : "slicer-item deselected";\n';
  js += '        html += \'<div class="\' + cls + \'" onclick="toggleItem(\' + index + \', \\\'\' + item.value.replace(/\'/g, "\\\\\'") + \'\\\')">\';\n';
  js += '        html += \'<span>\' + item.value + \'</span>\';\n';
  js += '        if (!isGrid) html += \'<span class="count">\' + item.count + \'</span>\';\n';
  js += '        html += \'</div>\';\n';
  js += '      });\n';
  js += '      container.innerHTML = html;\n';
  js += '    }\n\n';

  // Toggle item
  js += '    function toggleItem(index, value) {\n';
  js += '      if (slicerSelections[index].has(value)) {\n';
  js += '        slicerSelections[index].delete(value);\n';
  js += '      } else {\n';
  js += '        slicerSelections[index].add(value);\n';
  js += '      }\n';
  js += '      renderSlicer(index, slicerData[index]);\n';
  js += '    }\n\n';

  // Select all / none
  js += '    function selectAll(index) {\n';
  js += '      slicerSelections[index] = new Set(slicerData[index].map(function(v) { return v.value; }));\n';
  js += '      renderSlicer(index, slicerData[index]);\n';
  js += '    }\n\n';
  js += '    function selectNone(index) {\n';
  js += '      slicerSelections[index] = new Set();\n';
  js += '      renderSlicer(index, slicerData[index]);\n';
  js += '    }\n\n';

  // Apply filters
  js += '    function applyFilters() {\n';
  js += '      setStatus("Applying filters...", "");\n';
  js += '      const filterConfig = {};\n';
  js += '      SLICER_CONFIG.forEach(function(config) {\n';
  js += '        const selected = Array.from(slicerSelections[config.index]);\n';
  js += '        const total = slicerData[config.index] ? slicerData[config.index].length : 0;\n';
  js += '        if (selected.length > 0 && selected.length < total) {\n';
  js += '          filterConfig[config.columnName] = selected;\n';
  js += '        }\n';
  js += '      });\n\n';
  js += '      if (Object.keys(filterConfig).length === 0) {\n';
  js += '        google.script.run\n';
  js += '          .withSuccessHandler(function() { setStatus("All filters cleared", "success"); })\n';
  js += '          .withFailureHandler(function(err) { setStatus("Error: " + err.message, "error"); })\n';
  js += '          .clearSlicerFilters();\n';
  js += '      } else {\n';
  js += '        google.script.run\n';
  js += '          .withSuccessHandler(function() { setStatus("Filters applied", "success"); })\n';
  js += '          .withFailureHandler(function(err) { setStatus("Error: " + err.message, "error"); })\n';
  js += '          .applySlicerFilter(filterConfig);\n';
  js += '      }\n';
  js += '    }\n\n';

  // Clear all
  js += '    function clearAll() {\n';
  js += '      SLICER_CONFIG.forEach(function(config) {\n';
  js += '        selectAll(config.index);\n';
  js += '      });\n';
  js += '      google.script.run\n';
  js += '        .withSuccessHandler(function() { setStatus("All filters cleared", "success"); })\n';
  js += '        .clearSlicerFilters();\n';
  js += '    }\n\n';

  // Refresh data
  js += '    function refreshData() {\n';
  js += '      setStatus("Refreshing data...", "");\n';
  js += '      google.script.run\n';
  js += '        .withSuccessHandler(function() {\n';
  js += '          setStatus("Data refreshed!", "success");\n';
  js += '          SLICER_CONFIG.forEach(function(config) {\n';
  js += '            loadSlicerValues(config.index, config.columnName);\n';
  js += '          });\n';
  js += '        })\n';
  js += '        .withFailureHandler(function(err) { setStatus("Error: " + err.message, "error"); })\n';
  js += '        .refreshData();\n';
  js += '    }\n\n';

  // Status bar
  js += '    function setStatus(msg, type) {\n';
  js += '      const bar = document.getElementById("statusBar");\n';
  js += '      bar.textContent = msg;\n';
  js += '      bar.className = "status-bar" + (type ? " " + type : "");\n';
  js += '    }\n\n';

  // Initialize on load
  js += '    init();\n';

  return js;
}


// ===== Color Utilities =====

function getSlicerStyleColor_(styleName) {
  const styleColors = {
    'SlicerStyleDark1': '#333333',
    'SlicerStyleDark2': '#4472C4',
    'SlicerStyleDark3': '#ED7D31',
    'SlicerStyleDark4': '#A5A5A5',
    'SlicerStyleDark5': '#FFC000',
    'SlicerStyleDark6': '#4472C4',
    'SlicerStyleLight1': '#D6E4F0',
    'SlicerStyleLight2': '#D6E4F0',
    'SlicerStyleLight3': '#FCE4D6',
    'SlicerStyleLight4': '#E2E2E2',
    'SlicerStyleLight5': '#FFF2CC',
    'SlicerStyleLight6': '#D6E4F0',
  };
  return styleColors[styleName] || '#4472C4';
}

function darkenColor_(hex, percent) {
  // Simple hex color darkening
  const r = Math.max(0, parseInt(hex.substring(1, 3), 16) - percent);
  const g = Math.max(0, parseInt(hex.substring(3, 5), 16) - percent);
  const b = Math.max(0, parseInt(hex.substring(5, 7), 16) - percent);
  return '#' + r.toString(16).padStart(2, '0') + g.toString(16).padStart(2, '0') + b.toString(16).padStart(2, '0');
}
