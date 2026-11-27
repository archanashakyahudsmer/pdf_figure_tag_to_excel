# PDF Figure Tag to Excel

A small local web app that accepts one ZIP containing PDFs, extracts each PDF's tagged `/Figure` images, generates one Excel image report per PDF, and returns a ZIP containing all successful Excel reports plus a CSV processing report.

## Frontend

The interface intentionally contains only:
- Choose/drop one ZIP file
- Process ZIP
- Download Excel ZIP (shown after processing)

## Excel workbook

The report uses the 16-column image-report layout from the supplied reference workbook. The **Discipline** and **Author** columns are intentionally left blank. PDF `/Alt` text is copied to `Alt text - Long` when present. Fields not available in the source PDF remain blank.

## Limits and safeguards

Defaults:
- Uploaded ZIP: maximum 10 MB
- PDFs inside one ZIP: maximum 100
- Extracted archive contents: maximum 500 MB
- One extracted PDF: maximum 100 MB
- ZIP entries: maximum 500

The app does not use `extractall()`: it streams PDF entries into a private temporary folder, avoiding archive path traversal. It skips non-PDF entries and continues processing remaining PDFs when one file fails. Failures are listed in `processing_report.csv`.

## Run on Windows (source launcher)

1. Extract the project folder.
2. Double-click `run_windows.bat`.
3. The launcher creates a private virtual environment, installs requirements on first use, starts the local server, and opens the browser.
4. Keep the launcher window open while using the app. Press Ctrl+C to stop it.

Python 3.10+ is required for this source-launcher path. Internet access is required on first launch to install Python packages.

## Build standalone Windows EXE

On a Windows build computer, double-click `BUILD_WINDOWS_EXE.bat`. It builds `dist\PDFFigureTagToExcel.exe` using PyInstaller. The standalone executable has not been built in this Linux environment; test the resulting EXE on Windows before distribution.

## Run manually

```bash
python -m venv .venv
# Activate the environment, then:
pip install -r requirements.txt
python -m uvicorn backend.main:app --host 127.0.0.1 --port 8765
```

Open `http://127.0.0.1:8765`.

## Mapping limitation

For each PDF page, the extractor verifies the count of `/Figure` tags against the page's image placements, then pairs them in page order. If the counts differ or a Figure tag cannot be assigned to a page, that PDF is marked failed rather than generating a potentially mismatched workbook. Other PDFs in the ZIP continue processing.


### Version 1.0.1 image transparency fix

- Correctly strips an existing alpha channel before applying PDF `/SMask` data.
- Flattens transparent thumbnails onto a white background before embedding in Excel.
- Uses a rendered page-region fallback if a PDF image mask cannot be decoded.
- This prevents black thumbnail blocks in Excel for PDFs using soft masks.
