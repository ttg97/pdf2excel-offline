"""Local-only PDF -> Excel conversion core.

Design rules:
  * No network access, no telemetry, no logging of document contents.
  * Scanned pages are OCR'd with a local Tesseract binary (bundled or installed).
  * Cell values are never allowed to become live Excel formulas.
  * Any temp files go into a private folder that is always deleted afterwards.
"""
from __future__ import annotations

import io
import os
import re
import shutil
import sys
import tempfile
import time
from dataclasses import dataclass, field
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from pdfminer.pdfdocument import PDFPasswordIncorrect
from pdfminer.pdfparser import PDFSyntaxError

# ---- safety limits (raise or lower to taste) -------------------------------
MAX_FILE_MB = 200
MAX_PAGES = 1000
TIMEOUT_SECONDS = 20 * 60
MIN_TEXT_CHARS = 20      # page with fewer text chars AND images => treated as scanned
OCR_DPI = 300
OCR_PAGE_TIMEOUT = 180   # seconds per page
MAX_CELL_CHARS = 32000   # Excel's hard limit is 32,767

_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_DANGEROUS_START = ("=", "+", "-", "@", "\t", "\r")
_NUM_PLAIN = re.compile(r"^-?\d+(\.\d+)?$")
_NUM_THOUSANDS = re.compile(r"^-?\d{1,3}(,\d{3})+(\.\d+)?$")
_NUM_PAREN = re.compile(r"^\((\d[\d,]*(\.\d+)?)\)$")


class ConversionError(Exception):
    """A problem the user can understand (message is safe to display)."""


class Cancelled(ConversionError):
    pass


@dataclass
class Result:
    output: Path
    pages: int = 0
    tables: int = 0
    text_pages: int = 0
    ocr_pages: int = 0
    warnings: list = field(default_factory=list)


# ---- cell handling ----------------------------------------------------------
def _clean(value):
    if value is None:
        return None
    s = _ILLEGAL_XML.sub("", str(value)).strip()
    return s[:MAX_CELL_CHARS] if s else None


def _to_number(s: str):
    """Return int/float for clean numeric strings, else None (keeps IDs as text)."""
    t, neg = s, False
    m = _NUM_PAREN.match(t)
    if m:
        t, neg = m.group(1), True
    if not (_NUM_PLAIN.match(t) or _NUM_THOUSANDS.match(t)):
        return None
    core = t.lstrip("-")
    if len(core) > 1 and core.startswith("0") and not core.startswith("0."):
        return None                       # 00123 is an ID, not a number
    if len(re.sub(r"\D", "", t)) > 15:
        return None                       # would lose precision as a float
    try:
        n = float(t.replace(",", ""))
    except ValueError:
        return None
    n = -n if neg else n
    return n if "." in t else int(n)


def _put(ws, row, col, raw, convert_numbers):
    s = _clean(raw)
    if s is None:
        return
    cell = ws.cell(row=row, column=col)
    if convert_numbers:
        n = _to_number(s)
        if n is not None:
            cell.value = n
            return
    cell.value = s
    if s.startswith(_DANGEROUS_START):
        cell.data_type = "s"        # stored as literal text, never parsed as a formula
        cell.quotePrefix = True     # Excel keeps treating it as text if the user edits it


# ---- OCR (local Tesseract only) --------------------------------------------
_ocr_cache = None


def _find_tesseract():
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    exe_name = "tesseract.exe" if os.name == "nt" else "tesseract"
    for folder in (base / "tesseract", base / "vendor" / "tesseract"):
        exe = folder / exe_name
        if exe.exists():
            td = folder / "tessdata"
            return exe, (td if td.is_dir() else None)
    found = shutil.which("tesseract")
    if found:
        return Path(found), None
    if os.name == "nt":
        p = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
        if p.exists():
            return p, None
    return None, None


def ocr_available():
    """-> (available, [installed language codes])"""
    global _ocr_cache
    if _ocr_cache is not None:
        return _ocr_cache
    result = (False, [])
    try:
        import pytesseract

        exe, tessdata = _find_tesseract()
        if exe:
            pytesseract.pytesseract.tesseract_cmd = str(exe)
            if tessdata:
                os.environ["TESSDATA_PREFIX"] = str(tessdata)
                langs = [p.name.split(".")[0] for p in tessdata.glob("*.traineddata")]
            else:
                langs = pytesseract.get_languages(config="")
            langs = sorted(l for l in langs if l != "osd")
            result = (bool(langs), langs)
    except Exception:
        pass
    _ocr_cache = result
    return result


def _ocr_rows(img, lang):
    """OCR one page image into rows of cells (columns split on wide gaps)."""
    import pytesseract

    data = pytesseract.image_to_data(
        img, lang=lang, config="--psm 6",
        output_type=pytesseract.Output.DICT, timeout=OCR_PAGE_TIMEOUT,
    )
    lines = {}
    for i, text in enumerate(data["text"]):
        text = (text or "").strip()
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError):
            conf = -1
        if not text or conf < 0:
            continue
        key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
        lines.setdefault(key, []).append(
            (data["left"][i], data["width"][i], data["height"][i], data["top"][i], text)
        )
    rows = []
    for words in sorted(lines.values(), key=lambda w: min(x[3] for x in w)):
        words.sort(key=lambda w: w[0])
        height = sorted(w[2] for w in words)[len(words) // 2]
        gap_limit = max(height * 1.5, 10)
        cells = [[words[0][4]]]
        prev_right = words[0][0] + words[0][1]
        for left, width, _h, _t, text in words[1:]:
            if left - prev_right > gap_limit:
                cells.append([text])
            else:
                cells[-1].append(text)
            prev_right = left + width
        rows.append([" ".join(c) for c in cells])
    return rows


# ---- helpers ----------------------------------------------------------------
def unique_output_path(src: Path) -> Path:
    """Next to the source, never overwriting an existing file."""
    base = src.with_suffix(".xlsx")
    p, n = base, 1
    while p.exists():
        p = base.with_name(f"{base.stem} ({n}).xlsx")
        n += 1
    return p


def _validate(src: Path):
    if not src.is_file():
        raise ConversionError("File not found.")
    if src.suffix.lower() != ".pdf":
        raise ConversionError("Please choose a .pdf file.")
    if src.stat().st_size > MAX_FILE_MB * 1024 * 1024:
        raise ConversionError(f"File is larger than the {MAX_FILE_MB} MB limit.")
    with open(src, "rb") as f:
        if b"%PDF-" not in f.read(1024):
            raise ConversionError("This doesn't look like a valid PDF file.")


def _write_output(wb, dst: Path, password):
    """Save atomically. Encrypts in memory when a password is given (no plaintext on disk)."""
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    tmp = dst.with_name(dst.name + ".part")
    try:
        with open(tmp, "wb") as out:
            if password:
                try:
                    import msoffcrypto
                except ImportError:
                    raise ConversionError("Excel password protection is not available in this build.")
                msoffcrypto.OfficeFile(buf).encrypt(password, out)
            else:
                out.write(buf.getvalue())
        os.replace(tmp, dst)
    except PermissionError:
        raise ConversionError("Can't write the Excel file. Is a file with that name open in Excel?")
    finally:
        if tmp.exists():
            tmp.unlink()


# ---- main entry point -------------------------------------------------------
def convert(src, dst=None, *, pdf_password=None, excel_password=None, ocr=True,
            ocr_lang="eng", convert_numbers=True, single_sheet=False,
            progress=None, cancel=None) -> Result:
    """Convert a PDF to .xlsx entirely on this machine.

    progress(done, total, message) is optional; cancel is an optional threading.Event.
    """
    src = Path(src)
    _validate(src)
    dst = Path(dst) if dst else unique_output_path(src)
    progress = progress or (lambda *_a: None)
    deadline = time.monotonic() + TIMEOUT_SECONDS

    ocr_ok = False
    if ocr:
        ocr_ok, langs = ocr_available()
        if ocr_ok and any(l not in langs for l in ocr_lang.split("+")):
            raise ConversionError(f"OCR language '{ocr_lang}' is not installed.")

    private_tmp = tempfile.mkdtemp(prefix="pdf2xl_")
    old_tmp, tempfile.tempdir = tempfile.tempdir, private_tmp
    try:
        wb = Workbook()
        wb.remove(wb.active)
        combined = wb.create_sheet("Data") if single_sheet else None
        state = {"next_row": 1, "emitted": 0}
        res = Result(output=dst)

        def emit(rows, sheet_name, page_no):
            rows = [r for r in rows if any(_clean(c) for c in r)]
            if not rows:
                return False
            if combined is not None:
                ws, r0, c0 = combined, state["next_row"], 2
            else:
                ws, r0, c0 = wb.create_sheet(sheet_name[:31]), 1, 1
            for dr, row in enumerate(rows):
                if combined is not None:
                    ws.cell(row=r0 + dr, column=1, value=page_no)
                for dc, val in enumerate(row):
                    _put(ws, r0 + dr, c0 + dc, val, convert_numbers)
            state["next_row"] = r0 + len(rows)
            state["emitted"] += 1
            return True

        try:
            pdf_cm = pdfplumber.open(str(src), password=pdf_password or None)
        except PDFPasswordIncorrect:
            raise ConversionError("This PDF is password-protected. Enter its password and try again.")
        except PDFSyntaxError:
            raise ConversionError("This PDF is damaged or not a valid PDF.")

        with pdf_cm as pdf:
            total = len(pdf.pages)
            if total > MAX_PAGES:
                raise ConversionError(f"PDF has {total} pages; the limit is {MAX_PAGES}.")
            res.pages = total
            for i, page in enumerate(pdf.pages, 1):
                if cancel is not None and cancel.is_set():
                    raise Cancelled("Cancelled.")
                if time.monotonic() > deadline:
                    raise ConversionError("Conversion took too long and was stopped.")
                progress(i - 1, total, f"Page {i} of {total}")

                text = (page.extract_text() or "").strip()
                scanned = len(text) < MIN_TEXT_CHARS and bool(page.images)
                if scanned:
                    if ocr_ok:
                        img = page.to_image(resolution=OCR_DPI).original
                        if emit(_ocr_rows(img, ocr_lang), f"P{i}_OCR", i):
                            res.ocr_pages += 1
                    else:
                        res.warnings.append(f"Page {i} looks scanned; OCR is unavailable so it was skipped.")
                elif text:
                    found = False
                    for j, table in enumerate(page.extract_tables(), 1):
                        if emit(table, f"P{i}_T{j}", i):
                            res.tables += 1
                            found = True
                    if not found:
                        lines = (page.extract_text(layout=True) or "").splitlines()
                        rows = [re.split(r"\s{2,}", ln.strip()) for ln in lines if ln.strip()]
                        if emit(rows, f"P{i}_Text", i):
                            res.text_pages += 1
                if hasattr(page, "flush_cache"):
                    page.flush_cache()

        if state["emitted"] == 0:
            hint = ""
            if not ocr_ok:
                hint = (" If it is a scan, turn OCR on." if not ocr
                        else " If it is a scan, OCR is not available (Tesseract not found).")
            raise ConversionError("Nothing could be extracted from this PDF." + hint)
        progress(total, total, "Saving")
        _write_output(wb, dst, excel_password)
        return res
    finally:
        tempfile.tempdir = old_tmp
        shutil.rmtree(private_tmp, ignore_errors=True)
