"""
build_shareable_excel.py
=========================
Combines two features:

  1. EMBED MODE  (--embed)
     Read declarations.xlsx, find PDF paths in columns E/F/G,
     copy them into a hidden "Files" sheet as BASE64, add a VBA
     macro so any recipient can extract + open the file by pressing
     Ctrl+Shift+O on the cell.
     → outputs declarations_share.xlsx

  2. PARSE MODE  (--parse)
     Read all Invoice PDFs (column F), extract key fields, write
     results into a new sheet "InvoiceData" inside declarations.xlsx.
     → adds columns: Invoice No, Invoice Date, Shipper, Consignee,
       Incoterms, Vehicle, Total Amount (USD), Total Weight (kg),
       HS Code, Product Description, Quantity, Unit Price, Line Total

Usage:
  python build_shareable_excel.py --embed
  python build_shareable_excel.py --parse
  python build_shareable_excel.py --embed --parse
"""

import argparse
import base64
import re
import shutil
import tempfile
import zipfile
from pathlib import Path as _Path
from typing import Optional

# Alias for use in type annotations throughout this file
Path = _Path

# Will be set in main() via `import config as _cfg`
config = None  # type: ignore[assignment]


# ── Config ────────────────────────────────────────────────────────────────────

# ── Path Resolution ───────────────────────────────────────────────────────────

def _resolve_run_dir(run_label: Optional[str]) -> Path:
    """
    Resolve the effective run directory for this invocation.

    Priority (first found wins):
      1. Explicit --run <label>  →  output/runs/<label>
      2. "latest" (default)      →  output/runs/latest (symlink)
      3. "master"                 →  output/master/
      4. "" (legacy fallback)     →  output/   (original flat structure)

    Returns (resolved_dir, mode_label) where mode_label is the human-readable
    qualifier used for output filenames.
    """
    SCRIPT_DIR = _Path(__file__).parent.resolve()
    RUNS_DIR    = SCRIPT_DIR / "output" / "runs"
    MASTER_DIR  = SCRIPT_DIR / "output" / "master"
    LEGACY_DIR  = SCRIPT_DIR / "output"

    if run_label:
        label = run_label.strip()
        # Explicit label — treat as a run subfolder
        run_dir = RUNS_DIR / label
        if run_dir.exists():
            return run_dir, label
        # Label might be "master" or a bare run name
        if label == "master" and MASTER_DIR.exists():
            return MASTER_DIR, "master"
        if label == "latest" and (RUNS_DIR / "latest").is_symlink():
            return (RUNS_DIR / "latest").resolve(), "latest"
        if not run_dir.exists():
            print(f"[build_shareable_excel] Run dir not found: {run_dir}")
            print(f"  Available runs: {[p.name for p in RUNS_DIR.iterdir() if p.is_dir()] if RUNS_DIR.exists() else []}")
        return run_dir, label

    # No explicit label — try latest symlink first
    latest = RUNS_DIR / "latest"
    if latest.is_symlink():
        return latest.resolve(), "latest"

    # Fall back to master
    if MASTER_DIR.exists():
        return MASTER_DIR, "master"

    # Last resort: old flat structure
    return LEGACY_DIR, "legacy"


def _resolve_paths(run_label: Optional[str] = None):
    """
    Resolve EXCEL_PATH and FILES_DIR based on the run structure.
    Sets module-level globals so all existing references keep working.
    """
    global EXCEL_PATH, FILES_DIR, OUTPUT_DIR

    run_dir, mode = _resolve_run_dir(run_label)

    EXCEL_PATH = run_dir / "declarations.xlsx"
    FILES_DIR  = run_dir / "embedded_files"
    OUTPUT_DIR = run_dir   # used for OUT_PARSED / embed_out paths

    print(f"[build_shareable_excel] Source run  : {run_dir}  (mode={mode})")
    if not EXCEL_PATH.exists():
        print(f"[build_shareable_excel] WARNING: declarations.xlsx not found at {EXCEL_PATH}")
        print(f"  (only --embed / --parse that don't need it will work)")
    return run_dir, mode


# ── Lazy / stub globals (filled by _resolve_paths / main) ─────────────────────

OUTPUT_DIR: Path = Path("output")   # placeholder; updated in main() via _resolve_paths
EXCEL_PATH: Path = Path("output/declarations.xlsx")
FILES_DIR:  Path = Path("output/embedded_files")
OUT_PARSED: Optional[Path] = None
ACTUAL_DATE_FROM: Optional[str] = None
ACTUAL_DATE_TO:   Optional[str] = None

FILE_COLS = ["E", "F", "G"]

def _parse_date(date_str: str):
    """Parse DD.MM.YYYY or YYYY-MM-DD string to datetime.date."""
    from datetime import datetime
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(str(date_str).strip(), fmt).date()
        except (ValueError, AttributeError):
            pass
    return None


def _actual_date_range(excel_path: Path) -> tuple[str, str]:
    """
    Read the 'Date and Time' column from excel_path and return
    (min_date_str, max_date_str) in YYYY-MM-DD format.
    Falls back to config.DATE_FROM / DATE_TO if the column is missing or unreadable.
    """
    import pandas as pd
    try:
        df = pd.read_excel(excel_path)
    except Exception:
        return None, None

    col = None
    for candidate in ("Date and Time", "Date", "date"):
        if candidate in df.columns:
            col = candidate
            break
    if col is None:
        return None, None

    dates = []
    for val in df[col].dropna():
        d = _parse_date(str(val))
        if d:
            dates.append(d)

    if not dates:
        return None, None
    return min(dates).strftime("%Y-%m-%d"), max(dates).strftime("%Y-%m-%d")


def _date_suffix_for_range(date_from: str, date_to: str) -> str:
    """Return a date-range suffix string."""
    return f"{date_from}_to_{date_to}"


def _dated_parsed_name_for(date_from: str, date_to: str) -> str:
    return f"declarations_parsed_{_date_suffix_for_range(date_from, date_to)}.xlsx"


# ── Lazy imports ──────────────────────────────────────────────────────────────

def _pdfplumber():
    global pdfplumber
    import pdfplumber as _m
    pdfplumber = _m
    return _m

def _openpyxl():
    global load_workbook, Alignment, Border, Font, PatternFill, Side, get_column_letter
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    return load_workbook

def _xlwings():
    global xlwings
    import xlwings as _m
    xlwings = _m
    return _m


# ─────────────────────────────────────────────────────────────────────────────
# VBA MACRO CODE
# ─────────────────────────────────────────────────────────────────────────────

VBA_MACRO = r'''
Attribute VB_Name = "OpenFile"
' ============================================================
'  HOW TO USE
'  1. Open the workbook, enable macros when prompted.
'  2. Click on any Invoice cell.
'  3. Press Ctrl+Shift+O  ← the embedded file opens.
'
'  You can also right-click the sheet tab → View Code,
'  paste this code, and save as .xlsm.
' ============================================================
Sub OpenEmbeddedFile()
    Dim wsFiles  As Object
    Dim wsMain   As Object
    Dim cellRef  As String
    Dim b64Data  As String
    Dim outPath  As String
    Dim tmpFile  As String
    Dim sh       As Object
    Dim fRow     As Long
    Dim found    As Boolean
    Dim vbaLines()

    Set wsMain = ActiveSheet
    Set wsFiles = Nothing
    On Error Resume Next
    Set wsFiles = ThisWorkbook.Sheets("Files")
    On Error GoTo 0

    If wsFiles Is Nothing Then
        MsgBox "The hidden 'Files' sheet was not found." & vbNewLine & _
               "Please use the .xlsm file.", vbCritical
        Exit Sub
    End If

    ' Get the selected cell value (= filename)
    Dim selVal As String
    selVal = Trim(ActiveCell.Value)
    If selVal = "" Then
        MsgBox "Click on an Invoice cell first.", vbExclamation
        Exit Sub
    End If

    ' Locate the row in Files sheet
    found = False
    Dim lastRow As Long
    lastRow = wsFiles.Cells(wsFiles.Rows.Count, 1).End(xlUp).Row
    Dim i As Long
    For i = 2 To lastRow
        If Trim(wsFiles.Cells(i, 2).Value) = selVal And _
           Trim(wsFiles.Cells(i, 1).Value) = "FILE" Then
            b64Data = wsFiles.Cells(i, 5).Value
            found = True
            Exit For
        End If
    Next i

    If Not found Then
        MsgBox "Embedded file not found for: " & selVal, vbCritical
        Exit Sub
    End If

    ' Decode Base64 using ADODB.Stream
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1   ' adTypeBinary
    stream.Open

    ' Write Base64 as binary using an intermediate UTF-16LE string → byte array
    Dim bytes() As Byte
    Dim strPtr As Long
    Dim char As Integer
    Dim b64Idx As Long
    Dim decodedBytes() As Byte
    Dim dbLen As Long
    Dim outIdx As Long

    ' Simple manual Base64 decode (no external dependency)
    Dim alphabet As String
    alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

    Dim padding As Long
    padding = 0
    If Right(b64Data, 1) = "=" Then padding = padding + 1
    If Right(b64Data, 2) Like "==*" Then padding = padding + 1

    Dim rawLen As Long
    rawLen = Len(b64Data)
    ReDim decodedBytes(0 To (rawLen * 6 \ 8) - 1)

    Dim chunk As Long
    Dim buf(1 To 4) As Long
    outIdx = 0

    For chunk = 1 To rawLen Step 4
        Dim validChars As Long
        validChars = 0
        Dim j As Long
        For j = 1 To 4
            Dim ch As String
            Dim pos As Long
            ch = Mid(b64Data, chunk + j - 1, 1)
            If ch = "=" Or ch = "" Then
                buf(j) = 0
            Else
                pos = InStr(alphabet, ch)
                If pos > 0 Then
                    buf(j) = pos - 1
                    validChars = validChars + 1
                Else
                    buf(j) = 0
                End If
            End If
        Next j

        ' 4 × 6-bit → 3 × 8-bit
        decodedBytes(outIdx)     = (buf(1) << 2) Or ((buf(2) And &H30) \ &H10)
        outIdx = outIdx + 1
        If outIdx < UBound(decodedBytes) + 1 And validChars > 2 Then
            decodedBytes(outIdx) = ((buf(2) And &HF) << 4) Or ((buf(3) And &H3C) \ &H10)
            outIdx = outIdx + 1
        End If
        If outIdx < UBound(decodedBytes) + 1 And validChars > 3 Then
            decodedBytes(outIdx) = ((buf(3) And &H3) << 6) Or buf(4)
            outIdx = outIdx + 1
        End If
    Next chunk

    ' Write to temp file
    Dim tmpPath As String
    tmpPath = Environ("TEMP") & "\" & selVal

    On Error Resume Next
    Kill tmpPath
    On Error GoTo 0

    Open tmpPath For Binary As #1
        Put #1, , decodedBytes
    Close #1

    ' Open with system default app
    If Dir(tmpPath) <> "" Then
        Shell "cmd /c start """" """ & tmpPath & """", vbHide
    Else
        MsgBox "Failed to write temp file.", vbCritical
    End If
End Sub
'''


# ─────────────────────────────────────────────────────────────────────────────
# PDF PARSING
# ─────────────────────────────────────────────────────────────────────────────

def _parse_number(text: str) -> str:
    """
    Parse European number format (space as thousands sep, comma as decimal) to float string.
    Example: "5 787,93" -> "5787.93"
    Handles embedded newlines that can occur from pdfplumber's text extraction.
    """
    # Strip newlines and other whitespace before processing
    cleaned = text.replace("\n", " ").replace("\r", " ").replace(" ", "")
    cleaned = re.sub(r"\s+", "", cleaned)  # collapse any remaining whitespace
    cleaned = cleaned.replace(",", ".")
    try:
        return f"{float(cleaned):.2f}"
    except ValueError:
        return text


def _parse_number_str(s: str) -> str:
    """Parse a number string that may contain spaces/commas into a float string."""
    return _parse_number(s)


def _parse_header_fields(text: str) -> dict:
    """Parse header fields from raw PDF text."""
    result = {}

    # Invoice No
    m = re.search(r"Отправитель\s+груза:\s*([^\n]+)", text)
    if m:
        shipper_line = m.group(1).strip()
        # Extract just the name (stop at "Инвойс №")
        shipper_name = re.split(r"\s+Инвойс\s*№", shipper_line)[0].strip()
        result["shipper"] = re.sub(r"\s+", " ", shipper_name).rstrip(".,")

    m = re.search(r"Получатель\s+груза:\s*([^\n]+)", text)
    if m:
        consignee_line = m.group(1).strip()
        consignee_name = re.split(r"\s+Дата\s+инвойса", consignee_line)[0].strip()
        consignee_name = re.split(r"\s+Покупатель", consignee_name)[0].strip()
        result["consignee"] = re.sub(r"\s+", " ", consignee_name).rstrip(".,")

    m = re.search(r"Условия\s+поставки:\s*([^\n]+)", text)
    if m:
        incoterms_line = m.group(1).strip()
        result["incoterms"] = re.split(r"\s+Дата\s+контракта", incoterms_line)[0].strip().rstrip(".,")

    m = re.search(r"Транспортное\s+средство:\s*([A-Z0-9]{6,20}(?:\s*/\s*[A-Z0-9]{6,20})?)", text)
    if m:
        result["vehicle"] = m.group(1).strip()

    m = re.search(r"Инвойс\s*№\s*[:.]?\s*([A-Z0-9\-]+)", text)
    if m:
        result["invoice_no"] = m.group(1).strip()

    m = re.search(r"Дата\s+инвойса\s*[:.]?\s*(\d{4}-\d{2}-\d{2})", text)
    if m:
        result["invoice_date"] = m.group(1)

    # Total amount - European format: 5 787,93 (space=thousands, comma=decimal)
    m = re.search(r"Общая\s+факт\.?\s*стоим\.?\s*[:.]?\s*([\d\s,]+)", text)
    if m:
        result["total_amount_usd"] = _parse_number(m.group(1))

    # Total weight - European format
    m = re.search(r"Общий\s+вес\s+брутто\s*[:.]?\s*([\d\s,]+)", text)
    if not m:
        m = re.search(r"вес\s+брутто\s*[:.]?\s*([\d\s,]+)", text)
    if m:
        result["total_weight_kg"] = _parse_number(m.group(1))

    return result


def _clean_product_description(text: str) -> str:
    """Clean and format product description."""
    # Replace newlines with spaces
    text = re.sub(r"\n", " ", text)
    text = re.sub(r"\s+", " ", text).strip()

    # Remove common prefixes/suffixes
    text = re.sub(r"^Плитки\s*[`'«»\"]*\s*", "", text)
    text = re.sub(r"\s*керамогранит\s*", " ", text)
    text = re.sub(r"\s*глазурованный\s*", " ", text)
    text = re.sub(r"\s*International\s*$", "", text, flags=re.I)
    text = re.sub(r"\s+[A-Z]{2,4}\s*$", "", text)
    text = re.sub(r"\s*США\s*", "", text)

    # Clean up extra whitespace and punctuation
    text = re.sub(r"\s+", " ", text).strip()
    text = text.rstrip("-.,")

    return text


def _extract_numbers_from_text(text: str) -> dict:
    """
    Extract total amounts and weights from raw text (more reliable for totals).
    Returns dict with 'total_amount' and 'total_weight'.
    """
    result = {"total_amount": "", "total_weight": ""}

    # Total amount - format: "Общая факт.стоим.: 5 787,93"
    m = re.search(r"Общая\s+факт\.?\s*стоим\.?\s*[:.]?\s*([\d\s]+,\d{2})", text)
    if m:
        result["total_amount"] = _parse_number(m.group(1))

    # Total weight - format: "Общий вес брутто: 19 521,00"
    m = re.search(r"Общий\s+вес\s+брутто\s*[:.]?\s*([\d\s]+,\d{2})", text)
    if not m:
        m = re.search(r"вес\s+брутто\s*[:.]?\s*([\d\s]+,\d{2})", text)
    if m:
        result["total_weight"] = _parse_number(m.group(1))

    return result


def _parse_product_table_from_tables(tables: list, raw_text: str = "") -> list[dict]:
    """
    Parse product rows from pdfplumber table extraction.
    Returns list of product dicts.
    """
    products = []

    # Extract line totals from raw text (more reliable for complete numbers)
    raw_totals = {}  # item_num -> line_total
    if raw_text:
        for line in raw_text.splitlines():
            m = re.match(r"^(\d+)\s+(6907\d+)\s+", line.strip())
            if m:
                item_num = m.group(1)
                # Find all decimal numbers in this line
                nums = re.findall(r"[\d\s]+,\d{2}", line)
                if len(nums) >= 5:
                    # Last number is line total
                    line_total = nums[-1]
                    raw_totals[item_num] = _parse_number(line_total)

    for table in tables:
        if not table or len(table) < 2:
            continue

        # Find header row to get column indices
        header = table[0]
        data_rows = table[1:]

        for row in data_rows:
            if not row or len(row) < 9:
                continue

            # Skip footer/total rows
            if row[0] and re.match(r"Общий|Total", str(row[0])):
                continue

            # Extract fields from table columns
            # Headers: №, ТН ВЭД код, Описания товара, Производитель,
            #          Тип валюты, Тип упаковки, Ед.изм.,
            #          Цена за ед.измерения, Количество, Нетто, Брутто, Фактурная стоимость
            # 0-based indices:  col0=№, col1=HS код, col2=описание, col3=производитель,
            #                   col4=тип валюты, col5=тип упаковки, col6=ед.изм.,
            #                   col7=цена за ед., col8=количество, col9=нетто, col10=брутто, col11=факт.стоим.

            item_num = str(row[0]).strip() if row[0] else ""
            if not item_num or not item_num.isdigit():
                continue

            hs_code = str(row[1]).strip() if row[1] else ""
            if not hs_code or not re.match(r"^\d{6,10}$", hs_code):
                continue

            # Product description (column 2)
            product_desc = _clean_product_description(str(row[2]).strip() if row[2] else "")

            # Unit price (column 7)
            unit_price = ""
            if row[7]:
                val = _parse_number(str(row[7]))
                unit_price = val if val else str(row[7])

            # Quantity in m2 (column 8)
            qty = ""
            if row[8]:
                val = _parse_number(str(row[8]))
                qty = val if val else str(row[8])

            # Net weight (column 9)
            net_weight = ""
            if row[9]:
                val = _parse_number(str(row[9]))
                net_weight = val if val else str(row[9])

            # Gross weight (column 10)
            gross_weight = ""
            if row[10]:
                val = _parse_number(str(row[10]))
                gross_weight = val if val else str(row[10])

            # Line total: use raw text if table value is truncated/incomplete
            line_total = ""
            table_val = str(row[11]).strip() if row[11] else ""

            # Use raw text fallback if:
            # 1. Table value is empty, or
            # 2. Table value ends with comma (truncated), or
            # 3. Table value has space (thousands sep) without full decimal
            if item_num in raw_totals:
                if not table_val or table_val.endswith(",") or " " in table_val and "," not in table_val.split()[-1]:
                    line_total = raw_totals[item_num]
                else:
                    # Verify table value is complete
                    val = _parse_number(table_val)
                    # If parsed value is significantly different, use raw text
                    try:
                        if abs(float(val) - float(raw_totals[item_num])) > 0.01:
                            line_total = raw_totals[item_num]
                        else:
                            line_total = val
                    except (ValueError, TypeError):
                        line_total = raw_totals[item_num]
            elif table_val:
                line_total = _parse_number(table_val)

            products.append({
                "item_num":      item_num,
                "hs_code":       hs_code,
                "product_desc":  product_desc,
                "quantity_m2":   qty,
                "unit_price":    unit_price,
                "net_weight":    net_weight,
                "gross_weight":  gross_weight,
                "line_total":    line_total,
            })

    return products


def parse_invoice(pdf_path: Path) -> dict:
    """
    Extract structured fields from a single Invoice PDF.
    Handles multi-page PDFs and extracts ALL product rows using table extraction.
    """
    _pdfplumber()
    result: dict = {
        "invoice_no":       "",
        "invoice_date":     "",
        "shipper":          "",
        "consignee":        "",
        "incoterms":        "",
        "vehicle":          "",
        "total_amount_usd": "",
        "total_weight_kg":  "",
        "products":         [],
        "raw_text":         "",
        "gross_weight_kg":  "",   # document-level gross weight (from "Общий вес брутто")
        "net_weight_kg":    "",   # document-level net weight (from "Общий вес нетто")
    }

    try:
        with pdfplumber.open(pdf_path) as pdf:
            # Extract raw text for header fields
            pages_text = []
            all_tables = []
            for page in pdf.pages:
                text = page.extract_text() or ""
                pages_text.append(text)
                tables = page.extract_tables()
                if tables:
                    all_tables.extend(tables)
            text = "\n".join(pages_text)
        result["raw_text"] = text
    except Exception:
        return result

    text_lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    # Parse header fields (excluding totals)
    header = _parse_header_fields(text)
    result.update(header)

    # Extract totals from raw text (more reliable)
    totals = _extract_numbers_from_text(text)
    if totals["total_amount"]:
        result["total_amount_usd"] = totals["total_amount"]
    if totals["total_weight"]:
        result["total_weight_kg"] = totals["total_weight"]

    # Extract gross weight from document-level footer
    # Pattern: "Общий вес брутто:" followed by the weight value
    gross_m = re.search(r"Общий\s+вес\s+брутто\s*[:.]?\s*([\d\s]+,\d{2})", text)
    if gross_m:
        result["gross_weight_kg"] = _parse_number(gross_m.group(1))

    # Extract net weight from document-level footer
    # Pattern: "Общий вес нетто:" followed by the weight value
    net_m = re.search(r"Общий\s+вес\s+нетто\s*[:.]?\s*([\d\s]+,\d{2})", text)
    if net_m:
        result["net_weight_kg"] = _parse_number(net_m.group(1))

    # Parse product table using table extraction
    result["products"] = _parse_product_table_from_tables(all_tables, text)

    return result


# ─────────────────────────────────────────────────────────────────────────────
# EMBED PDFs AS BASE64
def _resolve_file_from_cell(raw: str, files_dir: Path) -> Optional[Path]:
    """
    Given a cell value (HYPERLINK formula or plain path), return the resolved file Path.

    Handles three tricky cases:
      1. HYPERLINK formula  →  extract filename from formula
      2. Extensionless file  →  try .pdf / .xml / .xlsx suffixes
      3. Duplicate-stem file (e.g. "0001_sa" matches "0001_sa.pdf")  →  scan embedded_files/
    """
    if not raw or raw in ("nan", ""):
        return None

    path_str: Optional[str] = None

    # HYPERLINK formula: =HYPERLINK("embedded_files/0001.pdf","0001.pdf")
    if raw.startswith("=HYPERLINK("):
        m = re.search(r'=HYPERLINK\s*\(\s*"([^"]+)"', raw)
        if m:
            href = m.group(1)
            path_str = href.split("/")[-1] if "/" in href else href

    # Plain path
    elif not raw.startswith("=") and not raw.startswith("http"):
        path_str = raw

    if not path_str:
        return None

    p = files_dir / path_str
    if p.exists():
        return p

    p2 = Path(path_str)
    if p2.exists():
        return p2

    # Extensionless or mismatched extension — try common suffixes
    if "." not in path_str:
        for suffix in (".pdf", ".xml", ".xlsx"):
            p_suffixed = files_dir / (path_str + suffix)
            if p_suffixed.exists():
                return p_suffixed
            p2_suffixed = p2.with_suffix(suffix)
            if p2_suffixed.exists():
                return p2_suffixed

    # Scan embedded_files/ for any file whose name starts with path_str stem
    # (handles cases like "0001_sa" stored but "0001_sa.pdf" exists on disk)
    stem = Path(path_str).stem
    try:
        for candidate in files_dir.iterdir():
            if candidate.stem == stem or candidate.name.startswith(stem + "."):
                return candidate
    except Exception:
        pass

    return None


# ─────────────────────────────────────────────────────────────────────────────

def embed_pdfs(src_excel: Path, dst_excel: Path, files_dir: Path):
    """
    Copy all PDF files referenced in columns E/F/G into a hidden 'Files'
    sheet as BASE64 strings, and write a VBA macro to open them.
    Saves as .xlsm.
    """
    _openpyxl()
    if src_excel.suffix.lower() != ".xlsx":
        raise ValueError("Source must be a .xlsx file")

    shutil.copy2(src_excel, dst_excel)

    wb = load_workbook(dst_excel)
    ws_main = wb.active

    # ── Styles ────────────────────────────────────────────────────
    hdr_fill  = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    hdr_font  = Font(bold=True, color="FFFFFF", size=11)
    thin      = Side(style="thin", color="BFBFBF")
    border    = Border(left=thin, right=thin, top=thin, bottom=thin)
    even_fill = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid")
    link_font = Font(color="1155CC", underline="single", size=10)
    plain_font = Font(size=10)

    for cell in ws_main[1]:
        cell.fill      = hdr_fill
        cell.font      = hdr_font
        cell.border    = border

    for row in ws_main.iter_rows(min_row=2):
        for cell in row:
            cell.border    = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if cell.row % 2 == 0:
                cell.fill = even_fill
            if cell.column_letter in FILE_COLS:
                raw = str(cell.value or "").strip()
                if raw and raw not in ("", "nan"):
                    cell.font = link_font
                else:
                    cell.font = plain_font
            else:
                cell.font = plain_font

    for cl in FILE_COLS:
        ws_main.column_dimensions[cl].width = 28

    # ── Hidden Files sheet ─────────────────────────────────────────
    if "Files" in wb.sheetnames:
        del wb["Files"]
    ws_files = wb.create_sheet("Files")
    ws_files.sheet_state = "hidden"

    for col, h in enumerate(["Type", "Filename", "CellRef", "Ext", "Base64Data"], start=1):
        c = ws_files.cell(row=1, column=col, value=h)
        c.fill = hdr_fill; c.font = hdr_font; c.border = border

    ws_files.column_dimensions["E"].width = 80

    file_row = 2
    embedded = 0

    for row in ws_main.iter_rows(min_row=2):
        for cell in row:
            if cell.column_letter not in FILE_COLS:
                continue
            raw = str(cell.value or "").strip()
            if not raw or raw == "nan":
                continue

            # Resolve file path from HYPERLINK formula or plain path
            src_file = _resolve_file_from_cell(raw, files_dir)
            if not src_file or not src_file.exists():
                continue

            try:
                data = src_file.read_bytes()
                b64  = base64.b64encode(data).decode("ascii")
            except Exception:
                continue

            ws_files.cell(row=file_row, column=1, value="FILE")
            ws_files.cell(row=file_row, column=2, value=src_file.name)
            ws_files.cell(row=file_row, column=3, value=cell.coordinate)
            ws_files.cell(row=file_row, column=4, value=src_file.suffix.lower())
            ws_files.cell(row=file_row, column=5, value=b64)

            # Update main sheet: show filename
            cell.value = src_file.name
            cell.font  = link_font

            file_row += 1
            embedded += 1
            if embedded % 500 == 0:
                print(f"  Embedded {embedded} files...")

    # ── Macro instructions sheet ────────────────────────────────────
    if "HowToUse" in wb.sheetnames:
        del wb["HowToUse"]
    ws_help = wb.create_sheet("HowToUse")
    ws_help.sheet_state = "visible"
    ws_help["A1"] = "HOW TO OPEN EMBEDDED FILES"
    ws_help["A1"].font = Font(bold=True, size=14, color="366092")
    ws_help["A2"] = (
        "1. Click on any cell in the Invoice column.\n"
        "2. Press Ctrl+Shift+O  →  the file opens in your default app.\n\n"
        "Alternatively:\n"
        "  • Press Alt+F11 to open the VBA editor.\n"
        "  • In the editor: File → Import File → select this workbook (.bas).\n"
        "  • Close the editor, enable macros when asked.\n"
        "  • Click any file cell and run the 'OpenEmbeddedFile' macro.\n\n"
        "Tip: The embedded files are stored in the hidden 'Files' sheet.\n"
        "This workbook is fully self-contained — share it with anyone, anywhere."
    )
    ws_help["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws_help.row_dimensions[2].height = 180
    ws_help.column_dimensions["A"].width = 72

    # Write VBA macro to a Code sheet (visible, read-only reference)
    if "VBACode" in wb.sheetnames:
        del wb["VBACode"]
    ws_vba = wb.create_sheet("VBACode")
    ws_vba.sheet_state = "visible"
    ws_vba["A1"] = "VBA MACRO CODE (for manual import)"
    ws_vba["A1"].font = Font(bold=True, size=12, color="C0392B")
    ws_vba["A2"] = "To enable one-click opening, import this code via Alt+F11 → File → Import File:"
    ws_vba["A2"].font = Font(italic=True, size=10)
    for i, line in enumerate(VBA_MACRO.strip().splitlines(), start=4):
        c = ws_vba.cell(row=i, column=1, value=line)
        c.font = Font(name="Courier New", size=9, color="1A5276")

    # Save as .xlsm
    xlsm_path = dst_excel.with_suffix(".xlsm")
    dst_excel = xlsm_path
    xlsm_path.parent.mkdir(parents=True, exist_ok=True)

    wb.save(xlsm_path)

    # Write the .bas VBA file alongside for easy import
    bas_path = xlsm_path.parent / "OpenEmbeddedFile.bas"
    bas_path.write_text(VBA_MACRO.strip())

    print(f"\n[embed] {embedded} files embedded  →  {xlsm_path}")
    print(f"        VBA macro          →  {bas_path}")
    return embedded


# ─────────────────────────────────────────────────────────────────────────────
# PARSE INVOICES
# ─────────────────────────────────────────────────────────────────────────────

def parse_invoices_and_write(excel_path: Path, files_dir: Path):
    """
    For every Invoice PDF (column F), parse it and write extracted fields to
    new sheets in the workbook:
      - InvoiceData: one row per invoice product line

    Also writes key fields back into Sheet1 columns N onwards:
      N  Invoice Amount (USD)
      O  Invoice Date
      P  HS Code Summary
      Q  Total Weight (kg)
      R  Net Weight (kg)
      S  Shipper
      T  Consignee
      U  Vehicle

    And adds an Invoice Amount (USD) summary block at the top of InvoiceData.
    """
    _openpyxl()
    _pdfplumber()
    wb = load_workbook(excel_path)
    ws_main = wb.active

    # Pre-build header row for the new Sheet1 columns (will write after parsing)
    sheet1_new_headers = {
        "N": "Invoice Amount (USD)",
        "O": "Invoice Date",
        "P": "HS Code Summary",
        "Q": "Total Weight (kg)",
        "R": "Net Weight (kg)",
        "S": "Shipper",
        "T": "Consignee",
        "U": "Vehicle",
    }

    # Style helpers (re-use InvoiceData header style)
    hdr_fill = PatternFill(start_color="2E4057", end_color="2E4057", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    thin     = Side(style="thin", color="BFBFBF")
    border   = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Write new Sheet1 headers now so they appear even if no invoices are parsed
    from openpyxl.utils import column_index_from_string
    for col_letter, header_text in sheet1_new_headers.items():
        c = ws_main.cell(row=1, column=column_index_from_string(col_letter), value=header_text)
        c.fill      = hdr_fill
        c.font      = hdr_font
        c.border    = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_main.row_dimensions[1].height = 30

    # Per-row result dict keyed by excel_row_num (used to fill Sheet1)
    sheet1_row_data: dict[int, dict] = {}

    # ── Parse all invoices ─────────────────────────────────────────
    invoice_data: list[dict] = []
    skipped = 0

    for row in ws_main.iter_rows(min_row=2):
        excel_row_num = row[0].row  # No. column (A)
        invoice_cell = None
        for cell in row:
            if cell.column_letter == "F":
                invoice_cell = cell
                break
        if not invoice_cell:
            continue

        raw = str(invoice_cell.value or "").strip()
        if not raw or raw == "nan":
            continue

        src_file = _resolve_file_from_cell(raw, files_dir)
        if not src_file or not src_file.exists():
            skipped += 1
            continue

        # Read contract/datetime from the main sheet row (columns K, L, M)
        contract_no   = ""
        contract_date  = ""
        datetime_val   = ""
        for cell in row:
            if cell.column_letter == "K":
                contract_no = str(cell.value or "").strip()
            elif cell.column_letter == "L":
                contract_date = str(cell.value or "").strip()
            elif cell.column_letter == "M":
                datetime_val = str(cell.value or "").strip()

        print(f"  Parsing row {excel_row_num}: {src_file.name}")
        try:
            fields = parse_invoice(src_file)
        except Exception as exc:
            print(f"  WARNING: Failed to parse Invoice {src_file.name}: {exc}")
            fields = {}

        # Build Sheet1 row data for this declaration
        # Collect HS codes from products
        hs_codes = list(dict.fromkeys(
            p.get("hs_code", "") for p in fields.get("products", [])
            if p.get("hs_code")
        ))
        hs_summary = ", ".join(hs_codes[:3]) + ("..." if len(hs_codes) > 3 else "")

        sheet1_row_data[excel_row_num] = {
            "total_amount_usd": fields.get("total_amount_usd", ""),
            "invoice_date":    fields.get("invoice_date", ""),
            "hs_summary":      hs_summary,
            "total_weight_kg": fields.get("total_weight_kg", ""),
            "gross_weight_kg": fields.get("gross_weight_kg", ""),
            "net_weight_kg":   fields.get("net_weight_kg", ""),
            "shipper":         fields.get("shipper", ""),
            "consignee":       fields.get("consignee", ""),
            "vehicle":         fields.get("vehicle", ""),
        }

        # Create one row per product
        products = fields.get("products", [])
        if not products:
            # No products found, create one row with just header info
            invoice_data.append({
                "excel_row":    excel_row_num,
                "filename":     src_file.name,
                "item_num":     "",
                "invoice_no":   fields.get("invoice_no", ""),
                "invoice_date": fields.get("invoice_date", ""),
                "shipper":      fields.get("shipper", ""),
                "consignee":    fields.get("consignee", ""),
                "incoterms":    fields.get("incoterms", ""),
                "vehicle":      fields.get("vehicle", ""),
                "total_amount_usd": fields.get("total_amount_usd", ""),
                "total_weight_kg":  fields.get("total_weight_kg", ""),
                "gross_weight_kg":  fields.get("gross_weight_kg", ""),
                "hs_code":      "",
                "product_desc":"",
                "quantity_m2":  "",
                "unit_price":  "",
                "net_weight":   "",
                "gross_weight": "",
                "line_total":  "",
                "contract_no":   contract_no,
                "contract_date":  contract_date,
                "datetime_val":  datetime_val,
            })
        else:
            # Add each product as a separate row
            for prod in products:
                invoice_data.append({
                    "excel_row":    excel_row_num,
                    "filename":     src_file.name,
                    "item_num":     prod.get("item_num", ""),
                    "invoice_no":   fields.get("invoice_no", ""),
                    "invoice_date": fields.get("invoice_date", ""),
                    "shipper":      fields.get("shipper", ""),
                    "consignee":    fields.get("consignee", ""),
                    "incoterms":    fields.get("incoterms", ""),
                    "vehicle":      fields.get("vehicle", ""),
                    "total_amount_usd": fields.get("total_amount_usd", ""),
                    "total_weight_kg":  fields.get("total_weight_kg", ""),
                    "gross_weight_kg":  fields.get("gross_weight_kg", ""),
                    "hs_code":      prod.get("hs_code", ""),
                    "product_desc": prod.get("product_desc", ""),
                    "quantity_m2":  prod.get("quantity_m2", ""),
                    "unit_price":   prod.get("unit_price", ""),
                    "net_weight":   prod.get("net_weight", ""),
                    "gross_weight": prod.get("gross_weight", ""),
                    "line_total":   prod.get("line_total", ""),
                    "contract_no":   contract_no,
                    "contract_date":  contract_date,
                    "datetime_val":  datetime_val,
                })

        if len(invoice_data) % 50 == 0:
            print(f"  Parsed {len(invoice_data)} rows...")

    print(f"  {skipped} invoices not found on disk")

    # ── Write all new columns into Sheet1 ───────────────────────────────
    print("  Writing extended fields into Sheet1 columns N–Y...")
    from openpyxl.utils import column_index_from_string as _col_idx

    # Column map: letter → field key in sheet1_row_data
    col_field_map = [
        ("N",  "total_amount_usd"),
        ("O",  "invoice_date"),
        ("P",  "hs_summary"),
        ("Q",  "total_weight_kg"),
        ("R",  "net_weight_kg"),
        ("S",  "shipper"),
        ("T",  "consignee"),
        ("U",  "vehicle"),
    ]

    for row in ws_main.iter_rows(min_row=2):
        excel_row_num = row[0].row
        data = sheet1_row_data.get(excel_row_num)
        if not data:
            continue
        for col_letter, field_key in col_field_map:
            val = data.get(field_key, "")
            c = ws_main.cell(row=excel_row_num, column=_col_idx(col_letter))
            c.value = val if val is not None else ""
            c.border    = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
            # Numeric right-aligned columns
            if col_letter in ("N", "Q", "R") and val:
                c.font = Font(bold=True, color="1F3864", size=10)
                c.alignment = Alignment(horizontal="right", vertical="center")
    ws_main.freeze_panes = "A2"

    # Auto-size Sheet1 new columns
    col_widths = {
        "N":  22, "O":  14, "P":  20,
        "Q":  18, "R":  18, "S":  35,
        "T":  35, "U":  20,
    }
    for cl, width in col_widths.items():
        ws_main.column_dimensions[cl].width = width

    # ── Write InvoiceData sheet ───────────────────────────────────
    if "InvoiceData" in wb.sheetnames:
        del wb["InvoiceData"]
    ws = wb.create_sheet("InvoiceData")

    # ── Invoice Amount summary block (rows 1-8) ──────────────────
    sum_fill_dark = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    sum_fill_mid  = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
    sum_fill_light= PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
    sum_fill_val  = PatternFill(start_color="DEEAF1", end_color="DEEAF1", fill_type="solid")
    sum_font_w    = Font(bold=True, color="FFFFFF", size=11)
    sum_font_b    = Font(bold=True, color="1F3864", size=10)
    sum_font_val  = Font(bold=True, color="1F3864", size=14)
    total_border  = Border(
        left   = Side(style="medium", color="1F3864"),
        right  = Side(style="medium", color="1F3864"),
        top    = Side(style="medium", color="1F3864"),
        bottom = Side(style="medium", color="1F3864"),
    )
    thin_b = Border(
        left   = Side(style="thin",   color="BFBFBF"),
        right  = Side(style="thin",   color="BFBFBF"),
        top    = Side(style="thin",   color="BFBFBF"),
        bottom = Side(style="thin",   color="BFBFBF"),
    )

    # Merge title across columns
    ws.merge_cells("A1:K1")
    ws["A1"] = "📊  INVOICE AMOUNT SUMMARY  —  Total Invoice Amount (USD) per Declaration"
    ws["A1"].fill      = sum_fill_dark
    ws["A1"].font      = sum_font_w
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # Build per-declaration summary from invoice_data.
    # IMPORTANT: each declaration has ONE total_amount_usd in the invoice header,
    # which appears in every product row. We take it once (not summed per product row).
    totals_by_decl: dict[int, dict] = {}
    for rec in invoice_data:
        row_num = rec["excel_row"]
        if row_num not in totals_by_decl:
            amt   = rec.get("total_amount_usd", "")
            wt    = rec.get("total_weight_kg", "")
            gwt   = rec.get("gross_weight_kg", "")
            totals_by_decl[row_num] = {
                "decl_num":       row_num,
                "filename":       rec["filename"],
                "invoice_no":     rec["invoice_no"],
                "invoice_date":   rec["invoice_date"],
                "shipper":        rec["shipper"],
                "consignee":      rec["consignee"],
                "vehicle":        rec.get("vehicle", ""),
                "contract_no":     rec.get("contract_no", ""),
                "contract_date":   rec.get("contract_date", ""),
                "datetime_val":   rec.get("datetime_val", ""),
                "total_usd":      float(amt) if amt else 0.0,
                "total_weight":   float(wt)  if wt  else 0.0,
                "gross_weight":   float(gwt) if gwt else 0.0,
            }

    grand_total_usd     = sum(v["total_usd"]     for v in totals_by_decl.values())
    grand_total_weight  = sum(v["total_weight"]  for v in totals_by_decl.values())
    grand_gross_weight  = sum(v["gross_weight"]   for v in totals_by_decl.values())
    decl_count         = len(totals_by_decl)
    invoice_count      = len(set(rec["filename"] for rec in invoice_data))

    ws.merge_cells("A2:K2")
    ws["A2"] = (
        f"  Declarations: {decl_count}   |   Invoices parsed: {invoice_count}   |   "
        f"Date range: {ACTUAL_DATE_FROM} → {ACTUAL_DATE_TO}"
    )
    ws["A2"].fill      = sum_fill_mid
    ws["A2"].font      = sum_font_w
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 22

    # Summary stat row
    ws.merge_cells("A3:C3"); ws["A3"] = "Stat";  ws["A3"].fill = sum_fill_light; ws["A3"].font = sum_font_b
    ws.merge_cells("D3:E3"); ws["D3"] = "Total Amount (USD)"; ws["D3"].fill = sum_fill_light; ws["D3"].font = sum_font_b
    ws.merge_cells("F3:G3"); ws["F3"] = "Total Weight (kg)"; ws["F3"].fill = sum_fill_light; ws["F3"].font = sum_font_b
    ws.merge_cells("H3:I3"); ws["H3"] = "Gross Weight (kg)"; ws["H3"].fill = sum_fill_light; ws["H3"].font = sum_font_b
    ws.merge_cells("J3:K3"); ws["J3"] = "Invoices"; ws["J3"].fill = sum_fill_light; ws["J3"].font = sum_font_b

    ws.merge_cells("A4:C4"); ws["A4"] = "GRAND TOTAL"; ws["A4"].fill = sum_fill_dark; ws["A4"].font = sum_font_w
    ws.merge_cells("D4:E4"); ws["D4"] = f"{grand_total_usd:,.2f}"; ws["D4"].fill = sum_fill_val; ws["D4"].font = sum_font_val; ws["D4"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("F4:G4"); ws["F4"] = f"{grand_total_weight:,.2f}"; ws["F4"].fill = sum_fill_val; ws["F4"].font = sum_font_val; ws["F4"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("H4:I4"); ws["H4"] = f"{grand_gross_weight:,.2f}"; ws["H4"].fill = sum_fill_val; ws["H4"].font = sum_font_val; ws["H4"].alignment = Alignment(horizontal="right", vertical="center")
    ws.merge_cells("J4:K4"); ws["J4"] = str(invoice_count); ws["J4"].fill = sum_fill_val; ws["J4"].font = sum_font_val; ws["J4"].alignment = Alignment(horizontal="center", vertical="center")
    for cl in ["A4","D4","F4","H4","J4"]:
        ws[cl].border = total_border

    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 28

    # Spacer
    ws.merge_cells("A5:K5")
    ws["A5"].fill = PatternFill(fill_type=None)
    ws.row_dimensions[5].height = 6

    # Per-declaration summary table header
    hdr_sum = [
        "No.", "Filename", "Invoice No", "Invoice Date",
        "Shipper", "Consignee",
        "Contract No", "Contract Date", "Date & Time",
        "Total Amount (USD)", "Total Weight (kg)", "Gross Weight (kg)",
    ]
    ws["A6"] = "Per-Declaration Summary"
    ws["A6"].fill = sum_fill_mid
    ws["A6"].font = sum_font_w
    ws["A6"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A6:M6")
    ws.row_dimensions[6].height = 22

    for col, h in enumerate(hdr_sum, start=1):
        c = ws.cell(row=7, column=col, value=h)
        c.fill      = sum_fill_light
        c.font      = sum_font_b
        c.border    = thin_b
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[7].height = 30

    # Per-declaration summary rows
    for r_idx, (row_num, info) in enumerate(totals_by_decl.items(), start=8):
        row_fill = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid") if r_idx % 2 == 0 else PatternFill(fill_type=None)
        vals = [
            info["decl_num"],
            info["filename"],
            info["invoice_no"],
            info["invoice_date"],
            info["shipper"],
            info["consignee"],
            info["contract_no"],
            info["contract_date"],
            info["datetime_val"],
            f"{info['total_usd']:,.2f}",
            f"{info['total_weight']:,.2f}",
            f"{info['gross_weight']:,.2f}",
        ]
        for col, val in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=col, value=val)
            c.fill      = row_fill
            c.border    = thin_b
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if col in (10, 11, 12):  # amount/weight columns
                c.font = Font(bold=True, color="1F3864")
                c.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r_idx].height = 20

    # Spacer between summary and detail
    detail_start = 8 + len(totals_by_decl)
    ws.merge_cells(f"A{detail_start}:M{detail_start}")
    ws[f"A{detail_start}"].fill = PatternFill(fill_type=None)

    # ── Detail table header ────────────────────────────────────────
    hdr_detail_start = detail_start + 1
    ws.merge_cells(f"A{hdr_detail_start}:V{hdr_detail_start}")
    ws.cell(row=hdr_detail_start, column=1).value = "DETAILED INVOICE LINE ITEMS"
    ws.cell(row=hdr_detail_start, column=1).fill  = sum_fill_mid
    ws.cell(row=hdr_detail_start, column=1).font  = sum_font_w
    ws.cell(row=hdr_detail_start, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[hdr_detail_start].height = 22

    headers = [
        "Excel Row", "Filename", "Item #",
        "Invoice No", "Invoice Date",
        "Shipper", "Consignee",
        "Incoterms", "Vehicle",
        "Total Amount (USD)", "Total Weight (kg)", "Gross Weight (kg)",
        "HS Code", "Product Description",
        "Quantity (m²)", "Unit Price",
        "Net Weight", "Gross Weight", "Line Total (USD)",
        "Contract No", "Contract Date", "Date & Time",
    ]
    hdr_row = hdr_detail_start + 1
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=hdr_row, column=col, value=h)
        c.fill = sum_fill_light; c.font = sum_font_b; c.border = thin_b
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hdr_row].height = 30

    key_fields = [
        "excel_row", "filename", "item_num",
        "invoice_no", "invoice_date",
        "shipper", "consignee",
        "incoterms", "vehicle",
        "total_amount_usd", "total_weight_kg", "gross_weight_kg",
        "hs_code", "product_desc",
        "quantity_m2", "unit_price",
        "net_weight", "gross_weight", "line_total",
        "contract_no", "contract_date", "datetime_val",
    ]

    for r, record in enumerate(invoice_data, start=hdr_row + 1):
        row_fill = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid") if r % 2 == 0 else PatternFill(fill_type=None)
        for c_idx, field in enumerate(key_fields, start=1):
            val = record.get(field, "")
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.fill = row_fill
            cell.border = thin_b
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c_idx in (10, 11, 12, 17, 18, 19):  # amount/weight/price/total columns
                cell.font = Font(bold=True, color="1F3864")
                cell.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r].height = 18

    # Auto-width (respect 50-char max)
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                max_len = max(max_len, len(str(cell.value or "")))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

    wb.save(excel_path)
    print(f"\n[parse] {len(invoice_data)} invoice rows — skipped: {skipped}")
    print(f"        'InvoiceData' sheet  →  {excel_path}")
    return len(invoice_data)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    import config as _cfg
    global config
    config = _cfg

    parser = argparse.ArgumentParser(
        description="Build shareable Excel with embedded PDFs or parse Invoice data.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--embed", action="store_true", help="Embed PDFs as BASE64 and add VBA macro")
    parser.add_argument("--parse", action="store_true", help="Parse Invoice PDFs and write to InvoiceData sheet")
    parser.add_argument(
        "--run", metavar="LABEL",
        help=(
            "Which run to process.  Defaults to 'latest' (output/runs/latest/). "
            "Examples: --run 20260602_170000  |  --run master  |  --run latest"
        ),
    )
    args = parser.parse_args()

    if not args.embed and not args.parse:
        parser.print_help()
        return

    # ── Resolve source run directory ─────────────────────────────────────────
    run_dir, mode = _resolve_paths(args.run)
    actual_from, actual_to = _actual_date_range(EXCEL_PATH)
    if actual_from and actual_to:
        date_from = actual_from
        date_to   = actual_to
        print(f"[date] Using actual data range: {date_from} → {date_to}")
    else:
        date_from = _cfg.DATE_FROM
        date_to   = _cfg.DATE_TO
        print(f"[date] No 'Date and Time' column found; falling back to config: {date_from} → {date_to}")

    global ACTUAL_DATE_FROM, ACTUAL_DATE_TO, OUT_PARSED
    ACTUAL_DATE_FROM = date_from
    ACTUAL_DATE_TO   = date_to
    OUT_PARSED = OUTPUT_DIR / _dated_parsed_name_for(date_from, date_to)

    if args.embed:
        if not EXCEL_PATH.exists():
            print(f"ERROR: declarations.xlsx not found at {EXCEL_PATH}")
            print("  Run 'python pipeline.py --scrape' first, or use --parse without --embed.")
            return 1
        print("=== EMBED MODE ===")
        embed_out = OUTPUT_DIR / f"declarations_share_{_date_suffix_for_range(date_from, date_to)}.xlsx"
        embedded = embed_pdfs(EXCEL_PATH, embed_out, FILES_DIR)
        print(f"Done — {embedded} files embedded.")

        # If also parsing, add InvoiceData sheet to the same .xlsm
        if args.parse:
            print("\n=== PARSE MODE (adding to .xlsm) ===")
            embed_xlsm = embed_out.with_suffix(".xlsm")
            parsed = parse_invoices_and_write(embed_xlsm, FILES_DIR)
            print(f"Done — {parsed} invoices parsed → 'InvoiceData' sheet in {embed_xlsm}")

    elif args.parse:
        print("=== PARSE MODE ===")
        parsed_path = OUT_PARSED
        if EXCEL_PATH.exists():
            shutil.copy2(EXCEL_PATH, parsed_path)
        parsed = parse_invoices_and_write(parsed_path, FILES_DIR)
        print(f"Done — {parsed} invoices parsed → 'InvoiceData' sheet in {parsed_path}")
        print(f"      Output dir : {parsed_path.parent}")


if __name__ == "__main__":
    main()
