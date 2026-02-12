# Excel → Google Sheets Converter

A web application that converts Excel workbooks (.xlsx/.xlsm) to Google Sheets, preserving macros, Power Query connections, slicers, formulas, formatting, and data validations.

## Architecture

```
┌─────────────────────────────────────────────────────┐
│  Google Apps Script Web App (webapp/)                │
│  ┌───────────┐ ┌──────────────┐ ┌────────────────┐  │
│  │ WebApp UI │→│ WebAppServer │→│ Code Generators│  │
│  │  (HTML)   │ │    (.gs)     │ │ & Translators  │  │
│  └───────────┘ └──────┬───────┘ └────────────────┘  │
│                       │                              │
│              ┌────────▼────────┐                     │
│              │  Sheet Builder  │                     │
│              │  & Validator    │                     │
│              └─────────────────┘                     │
└──────────────────────┬──────────────────────────────┘
                       │ base64 file upload
              ┌────────▼────────┐
              │  Cloud Function │
              │  (analyzer/)    │
              │  Node.js        │
              └─────────────────┘
```

**Apps Script Web App** — Handles file upload, orchestrates conversion, generates Apps Script code, builds Google Sheets, and runs validation.

**Node.js Cloud Function** — Parses Excel binary formats to extract VBA macros, Power Query M code, slicer XML, sheet structure, formulas, and data validations. Returns a JSON manifest.

## Features

| Feature | Support |
|---------|---------|
| Sheet structure (headers, widths, freeze panes) | Full |
| Cell formulas | Full |
| Number formats | Full |
| Data validations | Full |
| Named ranges | Full |
| AutoFilters | Full |
| Row banding / table styles | Full |
| VBA Macros → Apps Script | Partial (60+ translation rules) |
| Power Query → GAS data loaders | Partial (CSV, Excel, SQL, Web sources) |
| Slicers → HTML sidebar | Partial (interactive filtering) |
| Charts | Detection only (manual recreation) |

## Directory Structure

```
excel-to-sheets-converter/
├── analyzer/                    # Node.js Cloud Function
│   ├── index.js                 # HTTP + CLI entry point
│   ├── excelParser.js           # Sheet structure extraction (SheetJS)
│   ├── vbaExtractor.js          # VBA binary decompression (MS-OVBA)
│   ├── powerQueryExtractor.js   # DataMashup binary → M code
│   ├── slicerExtractor.js       # Slicer XML parsing
│   ├── manifestBuilder.js       # Combines extractors → JSON manifest
│   ├── package.json
│   ├── deploy.sh                # GCP deployment script
│   └── test/
│       └── test_parser.js
├── webapp/                      # Google Apps Script web app
│   ├── WebAppServer.gs          # Server: upload, analyze, convert
│   ├── WebApp.html              # UI: drag-drop upload, progress, reports
│   ├── CodeGenerator.gs         # Generates Code.gs from manifest
│   ├── SlicerGenerator.gs       # Generates slicer HTML sidebar
│   ├── ValidationGenerator.gs   # Generates validation test suite
│   ├── VbaTranslator.gs         # VBA → Google Apps Script translation
│   ├── PowerQueryTranslator.gs  # M code → GAS data loader translation
│   ├── SheetBuilder.gs          # Creates formatted Google Sheets
│   ├── ValidationEngine.gs      # Runs validation, generates reports
│   └── appsscript.json          # Apps Script manifest
└── templates/                   # Golden templates from POC
    ├── Code.gs.template
    ├── SlicerSidebar.html.template
    └── Validation.gs.template
```

## Setup

### 1. Deploy the Cloud Function

```bash
cd analyzer
npm install
# Configure gcloud
gcloud auth login
gcloud config set project YOUR_PROJECT_ID
gcloud services enable cloudfunctions.googleapis.com cloudbuild.googleapis.com
# Deploy
npm run deploy
```

### 2. Deploy the Apps Script Web App

1. Go to [script.google.com](https://script.google.com) → New Project
2. Copy all `.gs` files from `webapp/` into the project
3. Copy `WebApp.html` as an HTML file
4. In `WebAppServer.gs`, set `CLOUD_FUNCTION_URL_` to your Cloud Function URL
5. Enable the **Drive API** service (Services → + → Drive API)
6. Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone

### 3. Use the Web App

1. Open the deployment URL
2. Drag & drop `.xlsx` or `.xlsm` files
3. Click **Analyze** to inspect the file
4. Click **Convert** to create a Google Sheet with all features carried over
5. Review the validation report

## How It Works

1. **Upload** — File is uploaded to Google Drive via `google.script.run` form submission
2. **Analyze** — File is sent to the Cloud Function as base64. The analyzer extracts sheet structure, VBA code, Power Query M code, slicer definitions, formulas, and data validations into a JSON manifest
3. **Convert** — The manifest drives code generation (Code.gs, SlicerSidebar.html, Validation.gs), VBA translation, Power Query translation, and Google Sheet creation with data import
4. **Validate** — Automated tests verify headers, formulas, structure, and data integrity. Results are shown as PASS/FAIL/WARN

## License

MIT
