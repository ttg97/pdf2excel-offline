# PDF to Excel (offline, Windows)

Drag a PDF onto the window and get an `.xlsx` next to it. Nothing is uploaded; the app also blocks itself from opening network connections.

## Privacy and safety design

- **Local only.** No cloud APIs, no telemetry, no update checks. `app.py` disables sockets at startup, so any accidental network call raises an error. You can also verify by running it with Wi-Fi off or a firewall rule.
- **No content in logs.** Errors show only generic messages.
- **No stray copies.** OCR temp files go to a private folder that is deleted afterwards. Output is written atomically and existing files are never overwritten (`name (1).xlsx`).
- **Formula injection blocked.** Cells starting with `= + - @` are stored as literal text, so a malicious PDF cannot plant live formulas in your workbook.
- **Limits.** 200 MB, 1000 pages, 20 minute timeout (edit the constants at the top of `converter.py`).
- **Optional Excel password.** Real AES encryption via `msoffcrypto-tool`, done in memory (no unencrypted file on disk). Use a strong password; weak ones can be cracked.

## How extraction works

1. Text pages: tables are detected with pdfplumber, one sheet per table (or one combined sheet).
2. Text pages without ruled tables: lines are split into columns on wide spaces.
3. Scanned pages (little text plus images): rendered at 300 DPI and OCR'd by a local Tesseract, columns split on wide gaps.

Accuracy is best on ruled tables and clean scans. Always spot-check totals on financial documents.

## Build (Windows 10/11)

1. Install Python 3.10+ from python.org (tick "Add to PATH").
2. *(For scanned PDFs)* Install Tesseract from the UB Mannheim build, then copy the whole `C:\Program Files\Tesseract-OCR` folder to `vendor\tesseract` in this project. To keep the package small, delete unneeded files from `vendor\tesseract\tessdata`, keeping `eng.traineddata` and any languages you need (for example `msa` for Malay).
3. Double-click `build.bat` (or run `build.bat onedir`). The result is `dist\PDF2Excel.exe`.

Users just double-click the exe; no install, no registry or system-folder writes.

## Publishing it safely

- Code-sign the exe (an unsigned one triggers SmartScreen warnings).
- Publish the SHA-256 printed by the build.
- `onedir` mode gets fewer antivirus false positives than `onefile`.
- Run `pip freeze` after a good build and pin versions; rebuild regularly to pick up PDF-parser security fixes.
- Tesseract is Apache 2.0; ship its licence file with the bundle.
