# SheetForge Converter

SheetForge is a standalone PDF and screenshot to Excel converter with a browser-based editable grid. Upload a PDF, screenshot, image, CSV, or Excel file, review the extracted table structure in the grid, make edits, and export a clean `.xlsx` workbook.

## What it does

- Converts native PDFs into structured sheets by extracting tables directly
- Falls back to text parsing for PDFs that contain text but no clear table borders
- Uses OCR for screenshots and scanned PDFs when Tesseract is installed
- Lets you edit headers and cells in a grid before exporting
- Produces formatted Excel workbooks with frozen headers, filters, widths, and a notes tab

## Project layout

```text
sheetforge-converter/
├── app.py
├── backend/
│   ├── app.py
│   ├── converter.py
│   ├── exporter.py
│   └── session_store.py
├── web/
│   ├── index.html
│   ├── app.js
│   └── styles.css
└── runtime/
    ├── uploads/
    ├── exports/
    └── sessions/
```

## Run it

```bash
cd /Users/sainathreddy/Documents/Codex_test/sheetforge-converter
python3 app.py
```

Open [http://127.0.0.1:8010](http://127.0.0.1:8010).

## Dependencies

The app expects the Python packages in `requirements.txt`.

```bash
pip install -r requirements.txt
```

### OCR note

Screenshots and scanned PDFs require the `tesseract` binary in your shell path.

macOS:

```bash
brew install tesseract
```

Ubuntu/Debian:

```bash
sudo apt-get install -y tesseract-ocr
```

Without Tesseract, direct table extraction still works for structured PDFs, CSVs, and Excel files.
