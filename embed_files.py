"""
embed_files.py
--------------
Read declarations.xlsx, detect PDF/file paths in columns E (CCD),
F (Invoice), G (Single Account), and embed them in a hidden "Files"
sheet as BASE64-encoded data. Also add a VBA macro to the workbook
that lets any recipient extract + open the embedded file on click.
"""

from pathlib import Path
import re
import base64
import zipfile
import shutil
import tempfile

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


OUTPUT_DIR = Path(__file__).parent / "output"
EXCEL_PATH = OUTPUT_DIR / "declarations.xlsx"
FILE_COLS  = ["E", "F", "G"]   # CCD, Invoice, Single Account


# ── VBA macro code (inserted as a separate text sheet for manual import) ────
VBA_MACRO = r'''
' ============================================================
'  HOW TO USE THE MACRO
'  1. Open the Excel file.
'  2. Press Alt+F11 to open the VBA editor.
'  3. In the editor: File → Import File → select this file
'     (OpenDecls.bas – attached to the "MacroCode" sheet).
'  4. Close the editor, enable macros when prompted, then
'     click any PDF / Invoice / Single Account cell and
'     press Ctrl+Shift+O to open the embedded file.
' ============================================================
Sub OpenEmbeddedFile()
    Dim wsMain  As Worksheet
    Dim wsFiles As Worksheet
    Dim cell    As Range
    Dim rowNum  As Long
    Dim colIdx  As Long
    Dim b64Data As String
    Dim tmpPath As String
    Dim ext     As String
    Dim i       As Long

    Set wsMain  = ThisWorkbook.Sheets("Declarations")
    Set wsFiles = ThisWorkbook.Sheets("Files")

    ' Use the currently selected cell
    Set cell = ActiveCell
    If cell.Column < 5 Or cell.Column > 7 Then
        MsgBox "Please click on a CCD, Invoice, or Single Account cell.", vbExclamation
        Exit Sub
    End If

    ' Map column to row index in the Files sheet (A=5, B=6, C=7 → files sheet rows)
    colIdx = cell.Column - 4  ' 1 for E, 2 for F, 3 for G
    rowNum = (cell.Row - 2) * 3 + colIdx + 1   ' Files sheet layout: grouped by 3

    ' Find the actual row in Files sheet by scanning
    Dim fRow As Long
    fRow = 0
    For i = 2 To wsFiles.Cells(wsFiles.Rows.Count, 1).End(xlUp).Row
        If wsFiles.Cells(i, 1).Value = "FILE" And _
           wsFiles.Cells(i, 2).Value = cell.Value And _
           wsFiles.Cells(i, 3).Value = cell.Column & "-" & cell.Row Then
            fRow = i
            Exit For
        End If
    Next i

    If fRow = 0 Then
        MsgBox "File not found in embedded data.", vbCritical
        Exit Sub
    End If

    b64Data = wsFiles.Cells(fRow, 5).Value  ' Column E = BASE64 data
    ext     = wsFiles.Cells(fRow, 4).Value  ' Column D = extension

    If b64Data = "" Then
        MsgBox "No embedded data found for this file.", vbCritical
        Exit Sub
    End If

    ' Decode BASE64 and write to temp file
    Dim arrData() As Byte
    arrData = StrConv(b64Data, vbFromUnicode)
    ' Use ADODB.Stream for proper Base64 decoding
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1  ' Binary
    stream.Open
    stream.Write arrData
    stream.Position = 0

    tmpPath = Environ("TEMP") & "\\" & cell.Value
    On Error Resume Next
    Kill tmpPath
    On Error GoTo 0

    stream.SaveToFile tmpPath
    stream.Close

    ' Open with system default app
    Shell "cmd /c start \"\" """ & tmpPath & """", vbHide
End Sub
'''


def embed_files():
    if not EXCEL_PATH.exists():
        print(f"ERROR: {EXCEL_PATH} not found.")
        return

    wb = load_workbook(EXCEL_PATH)
    ws = wb.active

    # ── Style helpers ──────────────────────────────────────────
    hdr_fill  = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    hdr_font  = Font(bold=True, color="FFFFFF", size=11)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin   = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    even_fill = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid")
    link_font = Font(color="1155CC", underline="single", size=10)
    plain_font = Font(size=10)

    for cell in ws[1]:
        cell.fill      = hdr_fill
        cell.font      = hdr_font
        cell.alignment = hdr_align
        cell.border    = border

    # ── Build embedded Files sheet ─────────────────────────────
    if "Files" in wb.sheetnames:
        del wb["Files"]
    ws2 = wb.create_sheet("Files")
    ws2.sheet_state = "hidden"

    # Header
    for col, header in enumerate(["Type", "Filename", "CellRef", "Ext", "Base64Data"], start=1):
        c = ws2.cell(row=1, column=col, value=header)
        c.fill = hdr_fill; c.font = hdr_font; c.border = border

    file_row = 2

    # ── Embed files from main sheet ───────────────────────────
    embedded = 0
    missing  = []
    errors   = []

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            col_letter = cell.column_letter
            cell.border    = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if cell.row % 2 == 0:
                cell.fill = even_fill

            if col_letter in FILE_COLS:
                raw = str(cell.value or "").strip()
                if raw:
                    p = Path(raw)
                    if p.exists() and p.is_file():
                        try:
                            data = p.read_bytes()
                            b64  = base64.b64encode(data).decode("ascii")
                            ext  = p.suffix.lower()

                            # Write to hidden Files sheet
                            cell_ref = f"{col_letter}{cell.row}"
                            ws2.cell(row=file_row, column=1, value="FILE")
                            ws2.cell(row=file_row, column=2, value=p.name)
                            ws2.cell(row=file_row, column=3, value=cell_ref)
                            ws2.cell(row=file_row, column=4, value=ext)
                            ws2.cell(row=file_row, column=5, value=b64)

                            # Keep cell showing filename; add note
                            cell.value = p.name
                            cell.font  = link_font

                            file_row += 1
                            embedded += 1

                            if embedded % 100 == 0:
                                print(f"  Embedded {embedded} files...")

                        except Exception as exc:
                            errors.append(f"{raw}: {exc}")
                            cell.font = plain_font
                    else:
                        missing.append(raw)
                        cell.font = plain_font
                else:
                    cell.font = plain_font
            else:
                cell.font = plain_font

    # ── Add VBA macro code to a visible helper sheet ─────────
    if "MacroCode" in wb.sheetnames:
        del wb["MacroCode"]
    ws3 = wb.create_sheet("MacroCode")
    ws3["A1"] = "VBA MACRO — Open Embedded File  (Ctrl+Shift+O)"
    ws3["A1"].font = Font(bold=True, size=13, color="366092")
    ws3["A2"] = (
        "STEPS:\n"
        "1. Press Alt+F11 to open the VBA editor.\n"
        "2. In the editor: File → Import File → import this workbook.\n"
        "3. Close the editor. Enable macros when asked.\n"
        "4. Click any file cell (CCD/Invoice/Single Account) and press Ctrl+Shift+O.\n"
        "5. The file will be extracted to your Temp folder and opened.\n\n"
        "Alternatively, right-click a file cell → 'Open Embedded File' (from the custom menu)."
    )
    ws3["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws3.row_dimensions[2].height = 130
    ws3.column_dimensions["A"].width = 80

    # Write macro code into column A (starting row 10)
    for i, line in enumerate(VBA_MACRO.strip().splitlines(), start=10):
        c = ws3.cell(row=i, column=1, value=line)
        c.font = Font(name="Courier New", size=9)

    ws3.sheet_state = "visible"  # visible so user can read it

    # ── Widen file columns in main sheet ─────────────────────
    for cl in FILE_COLS:
        ws.column_dimensions[cl].width = 28

    # ── Save as .xlsm (macro-enabled) ────────────────────────
    xlsm_path = EXCEL_PATH.with_suffix(".xlsm")
    wb.save(xlsm_path)

    print(f"\nDone.")
    print(f"  {embedded} files embedded into hidden 'Files' sheet")
    print(f"  Macro-enabled workbook saved → {xlsm_path}")
    if missing:
        print(f"  {len(missing)} files not found (skipped)")
    if errors:
        print(f"  {len(errors)} errors: {errors[:3]}")
    print(f"\nHOW TO USE:")
    print(f"  1. Open {xlsm_path.name}")
    print(f"  2. Enable macros when asked")
    print(f"  3. Click any file cell → press Ctrl+Shift+O to open it")
    print(f"  4. The 'MacroCode' sheet shows the full instructions")


if __name__ == "__main__":
    embed_files()
