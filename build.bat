@echo off
rem Builds PDF2Excel.exe for Windows.  Usage:  build.bat          (single .exe)
rem                                            build.bat onedir   (folder; fewer antivirus false positives)
setlocal
cd /d "%~dp0"

set MODE=--onefile
if /i "%~1"=="onedir" set MODE=--onedir

if not exist .venv ( python -m venv .venv || goto :fail )
call .venv\Scripts\activate.bat || goto :fail
python -m pip install --upgrade pip || goto :fail
pip install -r requirements.txt pyinstaller || goto :fail

set EXTRA=
if exist "vendor\tesseract\tesseract.exe" (
    set EXTRA=--add-data "vendor\tesseract;tesseract"
) else (
    echo.
    echo NOTE: vendor\tesseract not found, so this build has NO bundled OCR.
    echo       See README.md to bundle Tesseract for scanned PDFs.
    echo.
)

pyinstaller --noconfirm --clean %MODE% --windowed --name PDF2Excel ^
  --collect-all tkinterdnd2 --collect-all pdfplumber --collect-all pdfminer ^
  --collect-all pypdfium2 --collect-all msoffcrypto ^
  %EXTRA% app.py
if errorlevel 1 goto :fail

echo.
echo SHA-256 of the build (publish this next to your download):
if "%MODE%"=="--onefile" (
    certutil -hashfile dist\PDF2Excel.exe SHA256
) else (
    certutil -hashfile dist\PDF2Excel\PDF2Excel.exe SHA256
)
echo.
echo Done. Output is in the dist folder.
exit /b 0

:fail
echo.
echo Build failed.
exit /b 1
