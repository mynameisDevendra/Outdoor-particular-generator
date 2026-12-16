import io
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
import streamlit as st
from PIL import Image
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, landscape
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

try:
    import pypdfium2 as pdfium
    HAS_PYPDFIUM2 = True
except ImportError:
    pdfium = None
    HAS_PYPDFIUM2 = False

try:
    import ezdxf
    from ezdxf.enums import TextEntityAlignment
    from ezdxf.addons import odafc
    HAS_EZDXF = True
except ImportError:
    ezdxf = None
    TextEntityAlignment = None
    odafc = None
    HAS_EZDXF = False

# ---------------------------------------------------------------------------
# Configuration & Constants
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="CTR Generator Pro",
    page_icon="📐",
    layout="wide",
)

PAGE_WIDTH, PAGE_HEIGHT = landscape(A3)  # ~1190.55 x 841.89 pt (420 x 297 mm)
PT_TO_MM = 25.4 / 72.0
MARGIN = 22.0
ALT_COL_W = 88.0
FOOTER_H = 74.0
SPECIAL_KEYWORDS = {"SPARE", "SP", "NI"}
IGNORED_EXCEL_SHEETS = {"INSTRUCTIONS", "README", "GUIDE", "HELP"}

# Permanent symbol library folder (lives next to app.py in your GitHub repo)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SYMBOLS_DIR = os.path.join(BASE_DIR, "symbols")
ALLOWED_SYMBOL_EXTS = {".png", ".jpg", ".jpeg", ".webp"}

META_KEYS = {
    "HEADING",
    "RAILWAY",
    "DIVISION",
    "STATION",
    "LOCATION",
    "TITLE",
    "SIP_REF",
    "SIP",
    "DRG_NO",
    "DRG_SUB",
    "SHEET",
    "PREPARED_BY",
    "DRAWN_BY",
    "CHECKED_1",
    "CHECKED_2",
    "APPROVED_BY",
    "PINS_PER_ROW",
}

DEFAULT_META = {
    "HEADING": "CTR-3 CONT....",
    "RAILWAY": "E.Co.R.",
    "DIVISION": "DIV-KUR",
    "STATION": "MERAMANDALI",
    "LOCATION": "RELAY ROOM CTR-3",
    "TITLE": "CABLE LAYOUT & TERMINATION DETAILS",
    "SIP_REF": "TO SUIT SIP No. SIP.ECOR.KUR.MRDL.01 & PCSTE's REFERENCE No.21423",
    "DRG_NO": "OD.ECOR.KUR.MRDL.01",
    "DRG_SUB": "OD",
    "SHEET": "005",
    "PREPARED_BY": "THAKUR ENTERPRISES",
    "DRAWN_BY": "",
    "CHECKED_1": "SSE/S/C/HND",
    "CHECKED_2": "ASTE/C/BBS",
    "APPROVED_BY": "DY.CSTE/C/BBS",
    "PINS_PER_ROW": "36",
    "FILENAME": "Sheet_005_CTR3",
}


# ---------------------------------------------------------------------------
# Permanent Symbol Library Loader (from ./symbols folder in GitHub repo)
# ---------------------------------------------------------------------------
def load_permanent_symbols(symbols_dir: str = SYMBOLS_DIR) -> Dict[str, Image.Image]:
    """Load all PNG/JPG symbols stored in the permanent ./symbols/ folder."""
    loaded: Dict[str, Image.Image] = {}
    if not os.path.isdir(symbols_dir):
        return loaded

    for fname in sorted(os.listdir(symbols_dir)):
        stem, ext = os.path.splitext(fname)
        if ext.lower() not in ALLOWED_SYMBOL_EXTS or fname.startswith("."):
            continue
        full_path = os.path.join(symbols_dir, fname)
        if not os.path.isfile(full_path):
            continue
        try:
            with Image.open(full_path) as img:
                loaded[stem.strip().upper()] = img.convert("RGBA")
        except Exception:
            continue
    return loaded


def load_permanent_dxf_symbols(symbols_dir: str = SYMBOLS_DIR) -> Dict[str, str]:
    """Return mapping of UPPERCASE symbol names to .dxf file paths inside ./symbols/ (optional)."""
    dxf_map: Dict[str, str] = {}
    if not os.path.isdir(symbols_dir):
        return dxf_map

    for fname in sorted(os.listdir(symbols_dir)):
        stem, ext = os.path.splitext(fname)
        if ext.lower() == ".dxf" and not fname.startswith("."):
            full_path = os.path.join(symbols_dir, fname)
            if os.path.isfile(full_path):
                dxf_map[stem.strip().upper()] = full_path
    return dxf_map


def get_combined_symbols() -> Dict[str, Image.Image]:
    """Merge permanent symbols from ./symbols/ with any session-uploaded symbols."""
    combined = load_permanent_symbols()
    combined.update(st.session_state.get("symbols", {}))
    return combined


# ---------------------------------------------------------------------------
# Built-in MRDL CTR-3 Sample Dataset (Rows A to G — Terminals 1 to 30 only)
# ---------------------------------------------------------------------------
def get_sample_mrdl_data() -> Tuple[Dict[str, str], pd.DataFrame, List[Dict[str, str]]]:
    """Return metadata, terminal DataFrame (pins 1-30), and sample alterations."""
    meta = dict(DEFAULT_META)

    def tlbi_row(row_id: str, tppr_lbl: str, line_hdr: str, asr_lbl: str, cable_line: str):
        cable = f'1X30C TO TLBI CUP BOARD "{cable_line}"'
        gh = f"BLOCK LINE\n{line_hdr}"
        return [
            (row_id, 1, 2, tppr_lbl, "", False, cable, ""),
            (row_id, 3, 4, "B60V", gh, True, cable, ""),
            (row_id, 5, 6, "N60V", gh, True, cable, ""),
            (row_id, 7, 8, "1R", "", False, cable, ""),
            (row_id, 9, 10, "B/N 24V", "", False, cable, ""),
            (row_id, 11, 12, asr_lbl, "", False, cable, ""),
            (row_id, 13, 14, "BLOCK LOCAL\nB/N 24V", "", False, cable, ""),
            (row_id, 15, 16, "BUZZER", "", False, cable, ""),
            (row_id, 17, 17, "B24", "", False, cable, ""),
            (row_id, 18, 18, "TCFR", "", False, cable, ""),
            (row_id, 19, 20, "2R", "", False, cable, ""),
            (row_id, 21, 22, "SP", "", False, cable, ""),
            (row_id, 23, 24, "2R\nCRS PRO", "", False, cable, ""),
            (row_id, 25, 30, "SP", "", False, cable, ""),
        ]

    def dlbi_row(row_id: str, cable_target: str):
        cable = f'1X30C TO DLBI "{cable_target}"'
        return [
            (row_id, 1, 2, "B24V", "", True, cable, ""),
            (row_id, 3, 4, "N24V", "", True, cable, ""),
            (row_id, 5, 6, "B18V", "", True, cable, ""),
            (row_id, 7, 8, "N18V", "", True, cable, ""),
            (row_id, 9, 10, "B12V", "", True, cable, ""),
            (row_id, 11, 12, "N12V", "", True, cable, ""),
            (row_id, 13, 14, "B/N 3V", "", False, cable, ""),
            (row_id, 15, 16, "TOL\nCONTACT", "", False, cable, ""),
            (row_id, 17, 18, "DOOR\nCOIL", "", False, cable, ""),
            (row_id, 19, 20, "PR R1", "", False, cable, ""),
            (row_id, 21, 30, "SP", "", False, cable, ""),
        ]

    records = []
    records.extend(tlbi_row("A", "1\nTPPR", "MRDL-BDPK 3RD LINE", "46\nASR", "MRDL-BDPK 3rd LINE"))
    records.extend(tlbi_row("B", "SP", "MRDL-BDPK 4TH LINE", "ASR", "MRDL-BDPK 4th LINE"))
    records.extend(tlbi_row("C", "6\nTPPR", "MRDL-HND 3RD LINE", "41\nASR", "MRDL-HND 3rd LINE"))
    records.extend(tlbi_row("D", "2\nTPPR", "MRDL-HND 4TH LINE", "45\nASR", "MRDL-HND 4TH LINE"))
    records.extend(tlbi_row("E", "5\nTPPR", "MRDL-TSM LINE", "44\nASR", "MRDL-TSM LINE"))
    records.extend(dlbi_row("F", "MRDL-HND"))
    records.extend(dlbi_row("G", "MRDL-BDPK"))

    df = pd.DataFrame(
        records,
        columns=["RowID", "Start", "End", "Function", "GroupHeader", "Looped", "CableDetail", "Symbol"],
    )
    alterations = []
    return meta, df, alterations


# ---------------------------------------------------------------------------
# Excel Template Generator
# ---------------------------------------------------------------------------
def create_excel_template() -> bytes:
    """Generate a professionally styled .xlsx template with Symbol column & dynamic terminals."""
    meta, df, _ = get_sample_mrdl_data()
    wb = openpyxl.Workbook()

    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    slate_fill = PatternFill("solid", fgColor="334E68")
    meta_key_fill = PatternFill("solid", fgColor="EBF1F5")
    zebra_fill = PatternFill("solid", fgColor="F7FAFC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    accent_fill = PatternFill("solid", fgColor="FEF3C7")

    thin_side = Side(style="thin", color="CBD5E1")
    med_bottom = Side(style="medium", color="1E3A5F")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_bottom)

    white_bold = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    key_font = Font(name="Calibri", size=10, bold=True, color="1E293B")
    val_font = Font(name="Calibri", size=10, color="0F172A")
    title_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    # ---------------- TAB 1: Sheet_005_CTR3 ----------------
    ws = wb.active
    ws.title = "Sheet_005_CTR3"
    ws.views.sheetView[0].showGridLines = True

    ws.merge_cells("A1:H1")
    ws["A1"] = "CTR GENERATOR PRO — DRAWING SHEET INPUT (Duplicate this tab for additional A3 sheets)"
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    meta_order = [
        ("HEADING", meta["HEADING"], "Top-center drawing heading (e.g., CTR-3 CONT....)"),
        ("RAILWAY", meta["RAILWAY"], "Railway Zone (e.g., E.Co.R.)"),
        ("DIVISION", meta["DIVISION"], "Division code (e.g., DIV-KUR)"),
        ("STATION", meta["STATION"], "Station full name (e.g., MERAMANDALI)"),
        ("LOCATION", meta["LOCATION"], "Location / Rack ID (e.g., RELAY ROOM CTR-3)"),
        ("TITLE", meta["TITLE"], "Drawing title (e.g., CABLE LAYOUT & TERMINATION DETAILS)"),
        ("SIP_REF", meta["SIP_REF"], "SIP & PCSTE reference printed above bottom-right border"),
        ("DRG_NO", meta["DRG_NO"], "Drawing number (e.g., OD.ECOR.KUR.MRDL.01)"),
        ("DRG_SUB", meta["DRG_SUB"], "Drawing sub-code below Drg No (e.g., OD)"),
        ("SHEET", meta["SHEET"], "Sheet number (e.g., 005)"),
        ("PREPARED_BY", meta["PREPARED_BY"], "Prepared by / Agency name"),
        ("DRAWN_BY", meta["DRAWN_BY"], "Drawn by (leave blank for manual signature)"),
        ("CHECKED_1", meta["CHECKED_1"], "Checked by - Left designation"),
        ("CHECKED_2", meta["CHECKED_2"], "Checked by - Right designation"),
        ("APPROVED_BY", meta["APPROVED_BY"], "Approved by designation"),
        ("PINS_PER_ROW", int(meta["PINS_PER_ROW"]), "Max rack width scale (e.g. 36). Only entered terminals are drawn!"),
    ]

    for idx, (k, v, note) in enumerate(meta_order, start=2):
        ws.cell(row=idx, column=1, value=k)
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)
        ws.cell(row=idx, column=2, value=v)
        ws.merge_cells(start_row=idx, start_column=6, end_row=idx, end_column=8)
        ws.cell(row=idx, column=6, value=note)

        c_k = ws.cell(row=idx, column=1)
        c_k.font = key_font
        c_k.fill = meta_key_fill
        c_k.alignment = Alignment(horizontal="left", vertical="center")
        c_k.border = cell_border

        for col_i in range(2, 6):
            c_v = ws.cell(row=idx, column=col_i)
            c_v.font = val_font
            c_v.fill = white_fill
            c_v.alignment = Alignment(horizontal="left", vertical="center")
            c_v.border = cell_border

        for col_i in range(6, 9):
            c_n = ws.cell(row=idx, column=col_i)
            c_n.font = Font(name="Calibri", size=9, italic=True, color="64748B")
            c_n.fill = zebra_fill
            c_n.alignment = Alignment(horizontal="left", vertical="center")
            c_n.border = cell_border
        ws.row_dimensions[idx].height = 19

    ws.row_dimensions[18].height = 10

    headers = ["RowID", "Start", "End", "Function", "GroupHeader", "Looped", "CableDetail", "Symbol"]
    header_row = 19
    ws.row_dimensions[header_row].height = 24
    for col_i, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_i, value=h)
        cell.font = white_bold
        cell.fill = slate_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = header_border

    for r_offset, (_, r) in enumerate(df.iterrows()):
        r_idx = header_row + 1 + r_offset
        row_vals = [
            r["RowID"],
            int(r["Start"]),
            int(r["End"]),
            r["Function"],
            r["GroupHeader"],
            "Y" if r["Looped"] else "N",
            r["CableDetail"],
            r["Symbol"],
        ]
        fill = zebra_fill if r_offset % 2 == 1 else white_fill
        for col_i, val in enumerate(row_vals, start=1):
            c = ws.cell(row=r_idx, column=col_i, value=val)
            c.font = key_font if col_i == 1 else val_font
            c.fill = accent_fill if (col_i == 6 and val == "Y") else fill
            c.border = cell_border
            if col_i in (1, 2, 3, 6, 8):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r_idx].height = (
            26 if ("\n" in str(r["Function"]) or "\n" in str(r["GroupHeader"])) else 19
        )

    dv_loop = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
    ws.add_data_validation(dv_loop)
    dv_loop.add(f"F{header_row + 1}:F500")

    dv_pin = DataValidation(type="whole", operator="between", formula1="1", formula2="99", allow_blank=True)
    ws.add_data_validation(dv_pin)
    dv_pin.add(f"B{header_row + 1}:C500")

    ws.auto_filter.ref = f"A{header_row}:H{header_row + len(df)}"
    ws.freeze_panes = f"A{header_row + 1}"

    col_widths = {1: 14, 2: 8, 3: 8, 4: 22, 5: 25, 6: 9, 7: 44, 8: 16}
    for col_i, width in col_widths.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_i)].width = width

    # ---------------- TAB 2: Alterations ----------------
    ws_alt = wb.create_sheet("Alterations")
    ws_alt.merge_cells("A1:D1")
    ws_alt["A1"] = "ALTERATION LOG (Printed inside the left-most ALTERATION column on every A3 sheet)"
    ws_alt["A1"].font = title_font
    ws_alt["A1"].fill = navy_fill
    ws_alt["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_alt.row_dimensions[1].height = 24

    alt_headers = ["AltNo", "Date", "Particulars", "Sign"]
    ws_alt.row_dimensions[2].height = 22
    for col_i, h in enumerate(alt_headers, start=1):
        c = ws_alt.cell(row=2, column=col_i, value=h)
        c.font = white_bold
        c.fill = slate_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = header_border

    for r_idx in range(3, 13):
        ws_alt.row_dimensions[r_idx].height = 20
        for col_i in range(1, 5):
            c = ws_alt.cell(row=r_idx, column=col_i, value="")
            c.font = val_font
            c.fill = zebra_fill if r_idx % 2 == 0 else white_fill
            c.border = cell_border
            c.alignment = Alignment(
                horizontal="center" if col_i != 3 else "left", vertical="center", wrap_text=True
            )

    for col_i, width in {1: 12, 2: 16, 3: 54, 4: 18}.items():
        ws_alt.column_dimensions[openpyxl.utils.get_column_letter(col_i)].width = width

    # ---------------- TAB 3: Instructions ----------------
    ws_ins = wb.create_sheet("Instructions")
    ws_ins.merge_cells("A1:B1")
    ws_ins["A1"] = "CTR GENERATOR PRO — EXCEL INPUT, SYMBOL & CAD EXPORT GUIDE"
    ws_ins["A1"].font = title_font
    ws_ins["A1"].fill = navy_fill
    ws_ins["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_ins.row_dimensions[1].height = 24

    guide_rows = [
        ("1. Dynamic Terminals (No Extra Pins)", "ONLY terminals entered in this sheet are drawn. If pins 1–30 are listed and 31–36 are omitted, pins 31–36 will NOT appear."),
        ("2. Special Symbols (No Grouping Bracket)", "Enter the symbol name in Column H (Symbol), e.g., CHARGER, CHOKE, FUSE. When a symbol spans 2+ positions (like 27–28), a single clean symbol is drawn across those positions with NO top grouping bracket."),
        ("3. Permanent Symbol Library", "Store reusable PNG/JPG symbols (and optional matching .dxf vector blocks) inside a 'symbols/' folder next to app.py in your GitHub repo."),
        ("4. CAD Export (.DXF & .DWG)", "Tab 4 exports layered A3 vector CAD drawings (.dxf for AutoCAD/LibreCAD, and direct .dwg when ODA File Converter or LibreDWG dxf2dwg is installed)."),
        ("5. Multiple A3 Sheets", "Each worksheet tab (except 'Alterations' and 'Instructions') becomes one A3 Landscape sheet. Duplicate 'Sheet_005_CTR3' to add more sheets."),
        ("6. Metadata (Rows 2–17)", "Edit Column B to update the bottom title block, SIP reference, station name, signature designations, and PINS_PER_ROW."),
        ("7. Single Terminals", "For a single pin (e.g., Pin 17 = B24), put the same number in Start and End (or leave End blank). Its label prints vertically above the pin."),
        ("8. Multi-line Labels", "Press Alt+Enter inside a cell (or type \\n) to stack text on 2 lines (e.g., '1' over 'TPPR')."),
        ("9. Looped / Shorted Pairs", "Select 'Y' in Column F (Looped) for shorted power pairs (e.g., B60V, N60V) to draw the horizontal jumper bar."),
    ]
    for idx, (topic, desc) in enumerate(guide_rows, start=2):
        c1 = ws_ins.cell(row=idx, column=1, value=topic)
        c2 = ws_ins.cell(row=idx, column=2, value=desc)
        c1.font = key_font
        c1.fill = meta_key_fill
        c1.border = cell_border
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.font = val_font
        c2.fill = white_fill
        c2.border = cell_border
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_ins.row_dimensions[idx].height = 36

    ws_ins.column_dimensions["A"].width = 32
    ws_ins.column_dimensions["B"].width = 96

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Input Parsers (Excel .xlsx & Legacy Text .txt)
# ---------------------------------------------------------------------------
def parse_ctr_excel(
    file_obj, filename: str = "Workbook.xlsx"
) -> Tuple[List[Tuple[Dict[str, str], pd.DataFrame]], List[Dict[str, str]]]:
    """Parse worksheets in an Excel workbook into (sheets, alterations)."""
    xls = pd.ExcelFile(file_obj, engine="openpyxl")
    sheets_out: List[Tuple[Dict[str, str], pd.DataFrame]] = []
    alterations_out: List[Dict[str, str]] = []

    col_aliases = {
        "rowid": "RowID",
        "row": "RowID",
        "start": "Start",
        "startterm": "Start",
        "end": "End",
        "endterm": "End",
        "function": "Function",
        "circuit": "Function",
        "circuitfunction": "Function",
        "groupheader": "GroupHeader",
        "superheader": "GroupHeader",
        "group": "GroupHeader",
        "looped": "Looped",
        "loop": "Looped",
        "link": "Looped",
        "cabledetail": "CableDetail",
        "cable": "CableDetail",
        "symbol": "Symbol",
        "specialsymbol": "Symbol",
        "symbolname": "Symbol",
    }

    sheet_counter = 0
    for sheet_name in xls.sheet_names:
        norm_tab = sheet_name.strip().upper()
        if norm_tab in IGNORED_EXCEL_SHEETS:
            continue

        raw_df = pd.read_excel(xls, sheet_name=sheet_name, header=None, dtype=object)

        # Dedicated Alterations tab
        if norm_tab in {"ALTERATION", "ALTERATIONS"}:
            alt_hdr_idx = None
            alt_map = {}
            for idx, row in raw_df.iterrows():
                vals = [re.sub(r"[^a-z0-9]", "", str(v).lower()) if pd.notna(v) else "" for v in row]
                if "altno" in vals or "particulars" in vals:
                    alt_hdr_idx = idx
                    for ci, v in enumerate(vals):
                        if v in {"altno", "alt", "no"}:
                            alt_map["AltNo"] = ci
                        elif v == "date":
                            alt_map["Date"] = ci
                        elif "particular" in v or "desc" in v:
                            alt_map["Particulars"] = ci
                        elif "sign" in v:
                            alt_map["Sign"] = ci
                    break
            if alt_hdr_idx is not None:
                for idx in range(alt_hdr_idx + 1, len(raw_df)):
                    row = raw_df.iloc[idx]
                    if row.isna().all():
                        continue

                    def a_cell(k: str) -> str:
                        ci = alt_map.get(k)
                        if ci is None or ci >= len(row) or pd.isna(row.iloc[ci]):
                            return ""
                        return str(row.iloc[ci]).strip()

                    rec = {k: a_cell(k) for k in ("AltNo", "Date", "Particulars", "Sign")}
                    if any(rec.values()):
                        alterations_out.append(rec)
            continue

        sheet_counter += 1
        metadata = dict(DEFAULT_META)
        metadata["SHEET"] = f"{sheet_counter:03d}"
        metadata["FILENAME"] = f"{filename} [{sheet_name}]"

        header_row_idx = None
        col_map = {}

        for idx, row in raw_df.iterrows():
            first_cell = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
            norm_first = re.sub(r"[^a-z0-9]", "", first_cell.lower())

            if norm_first in {"rowid", "row"}:
                header_row_idx = idx
                for col_i, val in enumerate(row):
                    norm_col = re.sub(r"[^a-z0-9]", "", str(val).lower()) if pd.notna(val) else ""
                    if norm_col in col_aliases:
                        col_map[col_aliases[norm_col]] = col_i
                break

            meta_key = first_cell.rstrip(":").upper().replace(" ", "_")
            if meta_key in META_KEYS:
                val = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ""
                if meta_key == "SIP":
                    metadata["SIP_REF"] = val
                elif meta_key == "PINS_PER_ROW":
                    num = pd.to_numeric(val, errors="coerce")
                    metadata["PINS_PER_ROW"] = str(int(num)) if pd.notna(num) else "36"
                else:
                    metadata[meta_key] = val

        rows = []
        if header_row_idx is not None:
            last_row_id = ""
            for idx in range(header_row_idx + 1, len(raw_df)):
                row = raw_df.iloc[idx]
                if row.isna().all():
                    continue

                def get_cell(field: str) -> str:
                    c_idx = col_map.get(field)
                    if c_idx is None or c_idx >= len(row) or pd.isna(row.iloc[c_idx]):
                        return ""
                    return str(row.iloc[c_idx]).strip().replace("\\n", "\n")

                row_id = get_cell("RowID") or last_row_id
                last_row_id = row_id

                start_val = pd.to_numeric(get_cell("Start"), errors="coerce")
                end_val = pd.to_numeric(get_cell("End"), errors="coerce")
                if pd.isna(start_val):
                    continue

                start_term = int(start_val)
                end_term = int(end_val) if pd.notna(end_val) else start_term
                func_clean = get_cell("Function")
                group_hdr = get_cell("GroupHeader")
                looped_flag = get_cell("Looped").upper() in {"Y", "YES", "TRUE", "1"}
                cable_raw = get_cell("CableDetail")
                symbol_clean = get_cell("Symbol").upper()

                if cable_raw.upper() in SPECIAL_KEYWORDS:
                    if not func_clean:
                        func_clean = cable_raw.upper()
                    cable_clean = ""
                else:
                    cable_clean = cable_raw

                rows.append(
                    {
                        "RowID": row_id,
                        "Start": start_term,
                        "End": end_term,
                        "Function": func_clean,
                        "GroupHeader": group_hdr,
                        "Looped": looped_flag,
                        "CableDetail": cable_clean,
                        "Symbol": symbol_clean,
                    }
                )

        df = pd.DataFrame(
            rows,
            columns=["RowID", "Start", "End", "Function", "GroupHeader", "Looped", "CableDetail", "Symbol"],
        )
        sheets_out.append((metadata, df))

    return sheets_out, alterations_out


def parse_ctr_text(content: str, filename: str = "Sheet.txt") -> Tuple[Dict[str, str], pd.DataFrame]:
    """Legacy parser for plain-text (.txt) CTR input files."""
    metadata = dict(DEFAULT_META)
    metadata["FILENAME"] = filename
    rows = []

    for raw_line in content.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue

        header_match = re.match(r"^([A-Z0-9_ ]+)\s*:\s*(.*)$", line, re.IGNORECASE)
        if header_match:
            key = header_match.group(1).strip().upper().replace(" ", "_")
            if key in META_KEYS:
                val = header_match.group(2).strip()
                if key == "SIP":
                    metadata["SIP_REF"] = val
                else:
                    metadata[key] = val
                continue

        parts = [p.strip() for p in line.split(",")]
        if len(parts) < 2:
            continue

        row_id = parts[0]
        func_raw = parts[1]
        cable_raw = parts[2] if len(parts) >= 3 else ""
        symbol_raw = parts[3].upper() if len(parts) >= 4 else ""

        start_term, end_term = 0, 0
        range_match = re.search(r"\[\s*(\d+)\s*(?:to|-)\s*(\d+)\s*\]", func_raw, re.IGNORECASE)
        single_match = re.search(r"\[\s*(\d+)\s*\]", func_raw)

        if range_match:
            start_term = int(range_match.group(1))
            end_term = int(range_match.group(2))
            func_clean = re.sub(r"\[\s*\d+\s*(?:to|-)\s*\d+\s*\]", "", func_raw, flags=re.IGNORECASE).strip()
        elif single_match:
            start_term = int(single_match.group(1))
            end_term = start_term
            func_clean = re.sub(r"\[\s*\d+\s*\]", "", func_raw).strip()
        else:
            func_clean = func_raw

        if cable_raw.upper() in SPECIAL_KEYWORDS:
            if not func_clean:
                func_clean = cable_raw.upper()
            cable_clean = ""
        else:
            cable_clean = cable_raw

        rows.append(
            {
                "RowID": row_id,
                "Start": start_term,
                "End": end_term,
                "Function": func_clean.replace("\\n", "\n"),
                "GroupHeader": "",
                "Looped": False,
                "CableDetail": cable_clean,
                "Symbol": symbol_raw,
            }
        )

    df = pd.DataFrame(
        rows,
        columns=["RowID", "Start", "End", "Function", "GroupHeader", "Looped", "CableDetail", "Symbol"],
    )
    return metadata, df


# ---------------------------------------------------------------------------
# Sequence & Symbol Validator (Per RowID)
# ---------------------------------------------------------------------------
def validate_sequence(
    df: pd.DataFrame,
    pins_per_row: int = 36,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
) -> List[str]:
    """Validate terminal ranges per RowID and flag missing symbols referenced in Excel."""
    warnings = []
    if df.empty:
        return ["No terminal rows found."]

    avail_syms = {k.upper() for k in (symbol_library or {}).keys()}

    for row_id, grp in df.groupby("RowID", sort=False):
        valid_ranges = []
        for idx, row in grp.iterrows():
            s = int(row["Start"]) if pd.notna(row["Start"]) else 0
            e = int(row["End"]) if pd.notna(row["End"]) else 0
            func_lbl = str(row.get("Function", "")).replace("\n", " ").strip() or f"Entry {idx + 1}"
            sym_name = (
                str(row.get("Symbol", "")).strip().upper()
                if "Symbol" in row and pd.notna(row.get("Symbol"))
                else ""
            )

            if sym_name:
                stem = os.path.splitext(sym_name)[0]
                if sym_name not in avail_syms and stem not in avail_syms:
                    warnings.append(
                        f"Row {row_id} [{s}–{e}]: Symbol '{sym_name}' not found in permanent 'symbols/' folder or Tab 3 library."
                    )

            if s <= 0 or e <= 0:
                warnings.append(f"Row {row_id} ({func_lbl}): Missing or invalid terminal number (Start={s}, End={e}).")
                continue
            if e < s:
                warnings.append(f"Row {row_id} ({func_lbl}): End terminal ({e}) is less than Start terminal ({s}).")
                continue
            if e > pins_per_row:
                warnings.append(f"Row {row_id} ({func_lbl}): Terminal {e} exceeds PINS_PER_ROW ({pins_per_row}).")
                continue
            valid_ranges.append((s, e, func_lbl))

        valid_ranges.sort(key=lambda x: x[0])
        for i in range(1, len(valid_ranges)):
            prev_s, prev_e, prev_f = valid_ranges[i - 1]
            curr_s, curr_e, curr_f = valid_ranges[i]
            if curr_s <= prev_e:
                warnings.append(
                    f"Row {row_id}: Overlap between [{prev_s}–{prev_e}] ({prev_f}) and [{curr_s}–{curr_e}] ({curr_f})."
                )
            elif curr_s > prev_e + 1:
                m_s, m_e = prev_e + 1, curr_s - 1
                if m_s == m_e:
                    warnings.append(
                        f"Row {row_id}: Sequence gap — terminal {m_s} omitted between ({prev_f}) and ({curr_f})."
                    )
                else:
                    warnings.append(
                        f"Row {row_id}: Sequence gap — terminals {m_s}–{m_e} omitted between ({prev_f}) and ({curr_f})."
                    )

    return warnings


# ---------------------------------------------------------------------------
# Symbol Resolution Helpers (Shared by PDF & CAD Engines)
# ---------------------------------------------------------------------------
def resolve_symbol_key(
    symbol_col_val: str,
    func_text: str,
    available_keys: List[str],
) -> Optional[str]:
    """Return matched symbol key from explicit Excel Symbol column or Function keyword."""
    if not available_keys:
        return None
    upper_map = {k.upper(): k for k in available_keys}

    sym_key = str(symbol_col_val or "").strip().upper()
    if sym_key:
        if sym_key in upper_map:
            return upper_map[sym_key]
        stem = os.path.splitext(sym_key)[0]
        if stem in upper_map:
            return upper_map[stem]

    upper_func = str(func_text or "").upper()
    for up_k, orig_k in upper_map.items():
        if up_k in upper_func:
            return orig_k
    return None


def resolve_symbol(
    symbol_col_val: str,
    func_text: str,
    symbol_library: Dict[str, Image.Image],
) -> Tuple[Optional[str], Optional[Image.Image]]:
    """Return (matched_key, PIL Image) if matched, else (None, None)."""
    matched_key = resolve_symbol_key(symbol_col_val, func_text, list(symbol_library.keys()))
    if matched_key is not None:
        return matched_key, symbol_library[matched_key]
    return None, None


def compute_contiguous_spans(sorted_df: pd.DataFrame, field: str) -> List[Tuple[str, int, int]]:
    """Merge contiguous rows in a RowID that share the exact same non-empty string field."""
    spans: List[Tuple[str, int, int]] = []
    cur_val, span_s, span_e = "", None, None
    for _, r in sorted_df.iterrows():
        s = int(r["Start"]) if pd.notna(r["Start"]) else 0
        e = int(r["End"]) if pd.notna(r["End"]) else s
        if s <= 0 or e < s:
            continue
        val = str(r.get(field, "")).strip()
        if val and val == cur_val:
            span_e = e
        else:
            if cur_val and span_s is not None and span_e is not None:
                spans.append((cur_val, span_s, span_e))
            cur_val = val
            span_s, span_e = (s, e) if val else (None, None)
    if cur_val and span_s is not None and span_e is not None:
        spans.append((cur_val, span_s, span_e))
    return spans


# ---------------------------------------------------------------------------
# ReportLab A3 Landscape PDF Engine (E.Co.R. / MRDL CTR Layout)
# ---------------------------------------------------------------------------
def draw_mrdl_frame(
    c: canvas.Canvas,
    meta: Dict[str, str],
    alterations: Optional[List[Dict[str, str]]] = None,
):
    """Draw A3 border, left-most ALTERATION column, SIP line, and 8-section bottom title block."""
    alterations = alterations or []
    inner_x = MARGIN
    inner_y = MARGIN
    inner_w = PAGE_WIDTH - 2 * MARGIN
    inner_h = PAGE_HEIGHT - 2 * MARGIN
    footer_top = inner_y + FOOTER_H
    draw_left = inner_x + ALT_COL_W

    # 1. Outer A3 Border
    c.setStrokeColor(colors.black)
    c.setFillColor(colors.black)
    c.setLineWidth(1.4)
    c.rect(inner_x, inner_y, inner_w, inner_h)

    # 2. Left-most ALTERATION column (top border down to footer_top)
    c.setLineWidth(0.9)
    c.line(draw_left, footer_top, draw_left, PAGE_HEIGHT - MARGIN)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString(inner_x + ALT_COL_W / 2, PAGE_HEIGHT - MARGIN - 24, "ALTERATION")

    alt_y = PAGE_HEIGHT - MARGIN - 46
    for alt in alterations:
        if alt_y < footer_top + 14:
            break
        alt_no = str(alt.get("AltNo", "")).strip()
        alt_dt = str(alt.get("Date", "")).strip()
        alt_part = str(alt.get("Particulars", "")).strip()
        alt_sign = str(alt.get("Sign", "")).strip()
        header_line = f"{alt_no} {alt_dt}".strip()
        if header_line:
            c.setFont("Helvetica-Bold", 6.8)
            c.drawString(inner_x + 4, alt_y, header_line[:18])
            alt_y -= 9
        c.setFont("Helvetica", 6.5)
        cur_ln = ""
        for w in alt_part.split():
            if len(cur_ln) + len(w) + 1 <= 18:
                cur_ln = f"{cur_ln} {w}".strip()
            else:
                if alt_y > footer_top + 10:
                    c.drawString(inner_x + 4, alt_y, cur_ln)
                    alt_y -= 8.5
                cur_ln = w
        if cur_ln and alt_y > footer_top + 10:
            c.drawString(inner_x + 4, alt_y, cur_ln)
            alt_y -= 8.5
        if alt_sign and alt_y > footer_top + 10:
            c.setFont("Helvetica-Oblique", 6.2)
            c.drawString(inner_x + 4, alt_y, f"Sign: {alt_sign[:12]}")
            alt_y -= 9
        c.setLineWidth(0.4)
        c.line(inner_x + 3, alt_y + 3, draw_left - 3, alt_y + 3)
        alt_y -= 7

    # 3. Sheet Heading centered in drawing canvas
    draw_center_x = draw_left + (PAGE_WIDTH - MARGIN - draw_left) / 2
    c.setFont("Helvetica-Bold", 14.5)
    c.drawCentredString(draw_center_x, PAGE_HEIGHT - MARGIN - 28, str(meta.get("HEADING", "")))

    # 4. SIP / PCSTE Reference line directly above bottom title block
    sip_ref = str(meta.get("SIP_REF", "")).strip()
    if sip_ref:
        c.setFont("Helvetica", 7.8)
        c.drawRightString(PAGE_WIDTH - MARGIN - 4, footer_top + 4, sip_ref)

    # 5. Full-width Bottom Title Block (8 proportional sections)
    c.setLineWidth(1.2)
    c.line(inner_x, footer_top, PAGE_WIDTH - MARGIN, footer_top)

    ratios = [0.165, 0.105, 0.050, 0.185, 0.150, 0.125, 0.140, 0.080]
    xs = [inner_x]
    for r in ratios:
        xs.append(xs[-1] + inner_w * r)
    xs[-1] = PAGE_WIDTH - MARGIN

    c.setLineWidth(0.9)
    for x in xs[1:-1]:
        c.line(x, inner_y, x, footer_top)

    hdr_y = footer_top - 16
    desig_y = inner_y + 15

    # Box 0: PREPARED BY
    c.line(xs[0], hdr_y, xs[1], hdr_y)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString((xs[0] + xs[1]) / 2, hdr_y + 4.5, "PREPARED BY")
    c.setFont("Helvetica-Bold", 9.0)
    c.drawCentredString((xs[0] + xs[1]) / 2, inner_y + (FOOTER_H - 16) / 2 - 3, str(meta.get("PREPARED_BY", "")))

    # Box 1: DRAWN BY
    c.line(xs[1], hdr_y, xs[2], hdr_y)
    c.line(xs[1], desig_y, xs[2], desig_y)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString((xs[1] + xs[2]) / 2, hdr_y + 4.5, "DRAWN BY")
    drawn_by = str(meta.get("DRAWN_BY", "")).strip()
    if drawn_by:
        c.setFont("Helvetica", 7.5)
        c.drawCentredString((xs[1] + xs[2]) / 2, inner_y + 4.5, drawn_by[:22])

    # Box 2: Railway / Division
    c.setFont("Times-Roman", 11)
    c.drawCentredString((xs[2] + xs[3]) / 2, inner_y + FOOTER_H * 0.56, str(meta.get("RAILWAY", "E.Co.R.")))
    c.setFont("Helvetica", 8)
    c.drawCentredString((xs[2] + xs[3]) / 2, inner_y + 5, str(meta.get("DIVISION", "DIV-KUR")))

    # Box 3: CHECKED (split into 2 sub-columns)
    mid_chk = xs[3] + (xs[4] - xs[3]) * 0.44
    c.line(xs[3], hdr_y, xs[4], hdr_y)
    c.line(xs[3], desig_y, xs[4], desig_y)
    c.line(mid_chk, inner_y, mid_chk, hdr_y)
    c.setFont("Helvetica", 7.5)
    c.drawCentredString((xs[3] + xs[4]) / 2, hdr_y + 4.5, "CHECKED")
    c.setFont("Helvetica", 7.0)
    c.drawCentredString((xs[3] + mid_chk) / 2, inner_y + 4.5, str(meta.get("CHECKED_1", ""))[:18])
    c.drawCentredString((mid_chk + xs[4]) / 2, inner_y + 4.5, str(meta.get("CHECKED_2", ""))[:20])

    # Box 4: APPROVED
    c.line(xs[4], hdr_y, xs[5], hdr_y)
    c.line(xs[4], desig_y, xs[5], desig_y)
    c.setFont("Helvetica", 7.5)
    c.drawCentredString((xs[4] + xs[5]) / 2, hdr_y + 4.5, "APPROVED")
    c.setFont("Helvetica", 7.0)
    c.drawCentredString((xs[4] + xs[5]) / 2, inner_y + 4.5, str(meta.get("APPROVED_BY", ""))[:24])

    # Box 5: LOCATION & DRAWING TITLE
    cx5 = (xs[5] + xs[6]) / 2
    loc_line = str(meta.get("LOCATION", "")).strip()
    title_raw = str(meta.get("TITLE", "CABLE LAYOUT & TERMINATION DETAILS")).strip()
    if "&" in title_raw:
        t1, t2 = title_raw.split("&", 1)
        title_lines = [loc_line, f"{t1.strip()} &", t2.strip()]
    else:
        title_lines = [loc_line, title_raw]
    c.setFont("Helvetica", 8.5)
    start_ty = footer_top - 22
    for idx_l, tline in enumerate(title_lines[:3]):
        c.drawCentredString(cx5, start_ty - idx_l * 14, tline[:28])

    # Box 6: STATION NAME
    c.setFont("Times-Bold", 12.5)
    c.drawCentredString((xs[6] + xs[7]) / 2, inner_y + FOOTER_H / 2 - 4, str(meta.get("STATION", "")))

    # Box 7: SH NO. / DRG NO. / DRG SUB
    c.line(xs[7], footer_top - 14, xs[8], footer_top - 14)
    c.line(xs[7], inner_y + 24, xs[8], inner_y + 24)
    c.setFont("Helvetica", 7.2)
    c.drawString(xs[7] + 4, footer_top - 10, f"SH NO :   {meta.get('SHEET', '')}")

    drg_no = str(meta.get("DRG_NO", "")).strip()
    c.setFont("Helvetica", 8.5)
    if len(drg_no) > 13 and "." in drg_no:
        split_at = drg_no.rfind(".", 0, 14) + 1
        c.drawString(xs[7] + 3, footer_top - 27, drg_no[:split_at])
        c.drawString(xs[7] + 3, footer_top - 39, drg_no[split_at:])
    else:
        c.drawString(xs[7] + 3, footer_top - 33, drg_no)

    c.setFont("Helvetica", 8.5)
    c.drawString(xs[7] + 8, inner_y + 8, str(meta.get("DRG_SUB", "OD")))


def draw_ara_pin(c: canvas.Canvas, cx: float, cy_bottom: float, pin_num: int, pin_h: float = 24.0):
    """Draw one vertical oblong ARA terminal link with screw circles and rotated number."""
    half_w = 2.6
    r = 1.9
    cy_top = cy_bottom + pin_h

    c.setStrokeColor(colors.black)
    c.setFillColor(colors.white)
    c.setLineWidth(0.8)
    c.roundRect(cx - half_w, cy_bottom - 2.6, 2 * half_w, pin_h + 5.2, half_w, stroke=1, fill=1)

    c.setLineWidth(0.75)
    c.circle(cx, cy_top, r, stroke=1, fill=1)
    c.circle(cx, cy_bottom, r, stroke=1, fill=1)
    c.setFillColor(colors.black)
    c.circle(cx, cy_top, 0.75, stroke=0, fill=1)
    c.circle(cx, cy_bottom, 0.75, stroke=0, fill=1)

    c.saveState()
    c.translate(cx - 5.2, cy_bottom + pin_h / 2)
    c.rotate(90)
    c.setFont("Helvetica-Bold", 6.5)
    c.drawCentredString(0, 0, f"{pin_num:02d}")
    c.restoreState()


def draw_ctr_row(
    c: canvas.Canvas,
    row_id: str,
    group_df: pd.DataFrame,
    row_y: float,
    strip_x: float,
    pin_pitch: float,
    symbol_library: Dict[str, Image.Image],
    symbol_placement: str = "replace",
):
    """Draw one horizontal CTR row rendering ONLY explicitly entered terminals.

    When a special symbol is matched across 2+ positions (e.g., 27–28), NO top
    grouping bracket is drawn in the symbol's position — only the clean symbol
    spanning those positions and its label above.
    """
    pin_h = 24.0
    pin_top_y = row_y + pin_h

    # 1. Row ID label (A, B, C, ...)
    c.setFillColor(colors.black)
    c.setFont("Times-Bold", 11.5)
    c.drawCentredString(strip_x - 38, row_y + pin_h / 2 - 4, str(row_id))

    def pin_x(n: int) -> float:
        return strip_x + (n - 1) * pin_pitch

    sorted_df = group_df.sort_values("Start")

    active_pins = set()
    replaced_pins = set()
    row_entries = []
    for _, r in sorted_df.iterrows():
        s = int(r["Start"]) if pd.notna(r["Start"]) else 0
        e = int(r["End"]) if pd.notna(r["End"]) else s
        if s <= 0 or e < s:
            continue
        sym_col = str(r.get("Symbol", "")).strip() if "Symbol" in r and pd.notna(r.get("Symbol")) else ""
        func_text = str(r.get("Function", "")).strip()
        sym_key, sym_img = resolve_symbol(sym_col, func_text, symbol_library)

        for p in range(s, e + 1):
            active_pins.add(p)
            if sym_img is not None and symbol_placement == "replace":
                replaced_pins.add(p)
        row_entries.append((r, s, e, func_text, sym_key, sym_img))

    # 2. Draw ONLY active pins entered in Excel (skips unlisted pins such as 31–36)
    for n in sorted(active_pins):
        if n not in replaced_pins:
            draw_ara_pin(c, pin_x(n), row_y, n, pin_h=pin_h)

    # 3. Draw per-circuit brackets, labels, looped jumpers, and special symbols
    for r, s, e, func_text, sym_key, sym_img in row_entries:
        is_looped = bool(r.get("Looped", False))
        x_s, x_e = pin_x(s), pin_x(e)
        x_mid = (x_s + x_e) / 2
        span_w = max(pin_pitch * 0.85, (x_e - x_s) + pin_pitch * 0.55)
        has_symbol = sym_img is not None
        lines = [ln.strip() for ln in func_text.split("\n") if ln.strip()]

        # Case A: Special symbol replaces ARA pins (NO grouping bracket drawn)
        if has_symbol and symbol_placement == "replace":
            img_reader = ImageReader(sym_img)
            aspect = sym_img.width / max(1, sym_img.height)
            max_h = pin_h + 4.0
            sym_w = min(span_w, max_h * aspect)
            sym_h = sym_w / max(0.05, aspect)
            if sym_h > max_h:
                sym_h = max_h
                sym_w = sym_h * aspect
            c.drawImage(
                img_reader,
                x_mid - sym_w / 2,
                row_y + (pin_h - sym_h) / 2,
                width=sym_w,
                height=sym_h,
                mask="auto",
            )
            # Subtle terminal index underneath (clears bottom cable bus at row_y - 9.0)
            c.setFillColor(colors.black)
            c.setFont("Helvetica-Bold", 5.8)
            term_tag = f"{s:02d}" if s == e else f"{s:02d}–{e:02d}"
            c.drawCentredString(x_mid, row_y - 5.2, term_tag)

            # Function label directly above symbol — NO grouping bracket
            c.setFont("Helvetica", 6.8)
            label_base_y = max(pin_top_y + 4.5, row_y + (pin_h + sym_h) / 2 + 3.5)
            for idx_l, ln in enumerate(reversed(lines)):
                c.drawCentredString(x_mid, label_base_y + idx_l * 8.2, ln)
            continue

        # Case B: Special symbol placed above ARA pins (NO grouping bracket drawn)
        if has_symbol and symbol_placement == "above":
            img_reader = ImageReader(sym_img)
            aspect = sym_img.width / max(1, sym_img.height)
            sym_h = 15.0
            sym_w = min(span_w, sym_h * aspect)
            sym_y = pin_top_y + 4.5
            c.drawImage(
                img_reader,
                x_mid - sym_w / 2,
                sym_y,
                width=sym_w,
                height=sym_h,
                mask="auto",
            )
            if is_looped and e > s:
                c.setStrokeColor(colors.black)
                c.setLineWidth(1.1)
                c.line(x_s + 2.6, row_y + 1.5, x_e - 2.6, row_y + 1.5)

            c.setFillColor(colors.black)
            if e > s:
                c.setFont("Helvetica", 6.8)
                for idx_l, ln in enumerate(reversed(lines)):
                    c.drawCentredString(x_mid, sym_y + sym_h + 3.0 + idx_l * 8.2, ln)
            else:
                c.saveState()
                c.translate(x_s + 2.4, sym_y + sym_h + 3.0)
                c.rotate(90)
                c.setFont("Helvetica", 6.8)
                c.drawString(0, 0, func_text.replace("\n", " "))
                c.restoreState()
            continue

        # Case C: Standard ARA terminal entry (no special symbol)
        if e > s:
            br_y = pin_top_y + 6.0
            c.setStrokeColor(colors.black)
            c.setLineWidth(0.95)
            c.line(x_s, pin_top_y + 2.6, x_s, br_y)
            c.line(x_s, br_y, x_e, br_y)
            c.line(x_e, br_y, x_e, pin_top_y + 2.6)

            if is_looped:
                c.setLineWidth(1.1)
                c.line(x_s + 2.6, row_y + 1.5, x_e - 2.6, row_y + 1.5)

            c.setFillColor(colors.black)
            c.setFont("Helvetica", 6.8)
            for idx_l, ln in enumerate(reversed(lines)):
                c.drawCentredString(x_mid, br_y + 3.5 + idx_l * 8.2, ln)
        else:
            c.saveState()
            c.translate(x_s + 2.4, pin_top_y + 6.5)
            c.rotate(90)
            c.setFillColor(colors.black)
            c.setFont("Helvetica", 6.8)
            c.drawString(0, 0, func_text.replace("\n", " "))
            c.restoreState()

    # 4. Shared GroupHeaders across contiguous matching entries
    c.setFillColor(colors.black)
    c.setFont("Helvetica", 6.8)
    for gh_text, gs, ge in compute_contiguous_spans(sorted_df, "GroupHeader"):
        x_mid = (pin_x(gs) + pin_x(ge)) / 2
        lines = [ln.strip() for ln in gh_text.split("\n") if ln.strip()]
        for idx_l, ln in enumerate(reversed(lines)):
            c.drawCentredString(x_mid, pin_top_y + 20.5 + idx_l * 8.2, ln)

    # 5. Continuous bottom cable bus lines across contiguous matching CableDetail entries
    bus_y = row_y - 9.0
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.95)
    for cd_text, cs, ce in compute_contiguous_spans(sorted_df, "CableDetail"):
        x1, x2 = pin_x(cs), pin_x(ce)
        c.line(x1, row_y - 2.6, x1, bus_y)
        c.line(x1, bus_y, x2, bus_y)
        c.line(x2, bus_y, x2, row_y - 2.6)
        c.setFillColor(colors.black)
        c.setFont("Helvetica", 7.2)
        c.drawCentredString((x1 + x2) / 2, bus_y - 10.0, cd_text)


def generate_ctr_pdf(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    symbol_library: Dict[str, Image.Image],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
) -> bytes:
    """Render one or more CTR sheets into an A3 Landscape PDF matching E.Co.R. CTR layout."""
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=landscape(A3))

    draw_left = MARGIN + ALT_COL_W
    strip_x = draw_left + 72.0
    right_limit = PAGE_WIDTH - MARGIN - 22.0
    usable_top = PAGE_HEIGHT - MARGIN - 112.0
    usable_bottom = MARGIN + FOOTER_H + 28.0
    row_pitch = 90.0  # fits 7 rows (A–G) comfortably on one A3 landscape page

    for sheet_idx, (meta, df) in enumerate(sheets):
        if sheet_idx > 0:
            c.showPage()

        meta_pins = int(meta.get("PINS_PER_ROW", 36) or 36)
        max_entered_pin = int(df["End"].max()) if (not df.empty and df["End"].notna().any()) else meta_pins
        grid_cols = max(meta_pins, max_entered_pin)
        pin_pitch = min(26.8, (right_limit - strip_x) / max(1, grid_cols - 1))

        draw_mrdl_frame(c, meta, alterations=alterations)
        current_y = usable_top

        for row_id, group_df in df.groupby("RowID", sort=False):
            if current_y < usable_bottom:
                c.showPage()
                draw_mrdl_frame(c, meta, alterations=alterations)
                current_y = usable_top

            draw_ctr_row(
                c=c,
                row_id=str(row_id),
                group_df=group_df,
                row_y=current_y,
                strip_x=strip_x,
                pin_pitch=pin_pitch,
                symbol_library=symbol_library,
                symbol_placement=symbol_placement,
            )
            current_y -= row_pitch

    c.save()
    return buffer.getvalue()


def render_pdf_preview_images(pdf_bytes: bytes, scale: float = 1.35) -> List[Image.Image]:
    """Render each page of an in-memory PDF byte stream to a PIL Image for live preview."""
    if not HAS_PYPDFIUM2 or not pdf_bytes:
        return []

    images: List[Image.Image] = []
    pdf_doc = pdfium.PdfDocument(pdf_bytes)
    try:
        for page_idx in range(len(pdf_doc)):
            page = pdf_doc[page_idx]
            bitmap = page.render(scale=scale)
            try:
                images.append(bitmap.to_pil().copy())
            finally:
                if hasattr(bitmap, "close"):
                    bitmap.close()
                if hasattr(page, "close"):
                    page.close()
    finally:
        if hasattr(pdf_doc, "close"):
            pdf_doc.close()
    return images


# ---------------------------------------------------------------------------
# AutoCAD / LibreCAD Vector Engine (.DXF + Optional .DWG via ODAFC / LibreDWG)
# ---------------------------------------------------------------------------
def _dxf_add_text(
    msp,
    text: str,
    x_pt: float,
    y_pt: float,
    h_pt: float,
    layer: str,
    align=None,
    rotation: float = 0.0,
    x_off_mm: float = 0.0,
):
    """Place a single-line CAD TEXT entity converted from ReportLab points to A3 millimeters."""
    clean = str(text or "").strip()
    if not clean:
        return
    if align is None:
        align = TextEntityAlignment.LEFT
    x_mm = x_off_mm + x_pt * PT_TO_MM
    y_mm = y_pt * PT_TO_MM
    h_mm = max(1.0, h_pt * PT_TO_MM * 0.78)
    ent = msp.add_text(
        clean,
        height=h_mm,
        dxfattribs={"layer": layer, "rotation": rotation, "style": "CTR_FONT"},
    )
    ent.set_placement((x_mm, y_mm), align=align)


def _dxf_line(msp, x1_pt: float, y1_pt: float, x2_pt: float, y2_pt: float, layer: str, x_off_mm: float = 0.0):
    msp.add_line(
        (x_off_mm + x1_pt * PT_TO_MM, y1_pt * PT_TO_MM),
        (x_off_mm + x2_pt * PT_TO_MM, y2_pt * PT_TO_MM),
        dxfattribs={"layer": layer},
    )


def _dxf_rect(msp, x_pt: float, y_pt: float, w_pt: float, h_pt: float, layer: str, x_off_mm: float = 0.0):
    x1 = x_off_mm + x_pt * PT_TO_MM
    y1 = y_pt * PT_TO_MM
    x2 = x1 + w_pt * PT_TO_MM
    y2 = y1 + h_pt * PT_TO_MM
    msp.add_lwpolyline(
        [(x1, y1), (x2, y1), (x2, y2), (x1, y2)],
        close=True,
        dxfattribs={"layer": layer},
    )


def _draw_mrdl_frame_dxf(
    msp,
    meta: Dict[str, str],
    alterations: Optional[List[Dict[str, str]]] = None,
    x_off_mm: float = 0.0,
):
    """Mirror draw_mrdl_frame() in exact A3 Landscape CAD millimeters (420 x 297 mm)."""
    alterations = alterations or []
    inner_x = MARGIN
    inner_y = MARGIN
    inner_w = PAGE_WIDTH - 2 * MARGIN
    inner_h = PAGE_HEIGHT - 2 * MARGIN
    footer_top = inner_y + FOOTER_H
    draw_left = inner_x + ALT_COL_W

    # 1. Outer A3 Border
    _dxf_rect(msp, inner_x, inner_y, inner_w, inner_h, "BORDER", x_off_mm)

    # 2. Left-most ALTERATION column
    _dxf_line(msp, draw_left, footer_top, draw_left, PAGE_HEIGHT - MARGIN, "ALTERATION", x_off_mm)
    _dxf_add_text(
        msp, "ALTERATION", inner_x + ALT_COL_W / 2, PAGE_HEIGHT - MARGIN - 22,
        8.5, "ALTERATION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
    )

    alt_y = PAGE_HEIGHT - MARGIN - 44
    for alt in alterations:
        if alt_y < footer_top + 14:
            break
        header_line = f"{str(alt.get('AltNo', '')).strip()} {str(alt.get('Date', '')).strip()}".strip()
        if header_line:
            _dxf_add_text(msp, header_line[:18], inner_x + 4, alt_y, 6.8, "ALTERATION", TextEntityAlignment.LEFT, 0.0, x_off_mm)
            alt_y -= 9
        cur_ln = ""
        for w in str(alt.get("Particulars", "")).strip().split():
            if len(cur_ln) + len(w) + 1 <= 18:
                cur_ln = f"{cur_ln} {w}".strip()
            else:
                if alt_y > footer_top + 10:
                    _dxf_add_text(msp, cur_ln, inner_x + 4, alt_y, 6.5, "ALTERATION", TextEntityAlignment.LEFT, 0.0, x_off_mm)
                    alt_y -= 8.5
                cur_ln = w
        if cur_ln and alt_y > footer_top + 10:
            _dxf_add_text(msp, cur_ln, inner_x + 4, alt_y, 6.5, "ALTERATION", TextEntityAlignment.LEFT, 0.0, x_off_mm)
            alt_y -= 8.5
        alt_sign = str(alt.get("Sign", "")).strip()
        if alt_sign and alt_y > footer_top + 10:
            _dxf_add_text(msp, f"Sign: {alt_sign[:12]}", inner_x + 4, alt_y, 6.2, "ALTERATION", TextEntityAlignment.LEFT, 0.0, x_off_mm)
            alt_y -= 9
        _dxf_line(msp, inner_x + 3, alt_y + 3, draw_left - 3, alt_y + 3, "ALTERATION", x_off_mm)
        alt_y -= 7

    # 3. Sheet Heading
    draw_center_x = draw_left + (PAGE_WIDTH - MARGIN - draw_left) / 2
    _dxf_add_text(
        msp, str(meta.get("HEADING", "")), draw_center_x, PAGE_HEIGHT - MARGIN - 25,
        14.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
    )

    # 4. SIP / PCSTE Reference line
    sip_ref = str(meta.get("SIP_REF", "")).strip()
    if sip_ref:
        _dxf_add_text(
            msp, sip_ref, PAGE_WIDTH - MARGIN - 4, footer_top + 6,
            7.6, "TITLE_BLOCK", TextEntityAlignment.RIGHT, 0.0, x_off_mm,
        )

    # 5. Full-width 8-section Bottom Title Block
    _dxf_line(msp, inner_x, footer_top, PAGE_WIDTH - MARGIN, footer_top, "TITLE_BLOCK", x_off_mm)

    ratios = [0.165, 0.105, 0.050, 0.185, 0.150, 0.125, 0.140, 0.080]
    xs = [inner_x]
    for r in ratios:
        xs.append(xs[-1] + inner_w * r)
    xs[-1] = PAGE_WIDTH - MARGIN

    for x in xs[1:-1]:
        _dxf_line(msp, x, inner_y, x, footer_top, "TITLE_BLOCK", x_off_mm)

    hdr_y = footer_top - 16
    desig_y = inner_y + 15

    # Box 0: PREPARED BY
    _dxf_line(msp, xs[0], hdr_y, xs[1], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "PREPARED BY", (xs[0] + xs[1]) / 2, hdr_y + 8, 8.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
    _dxf_add_text(msp, str(meta.get("PREPARED_BY", "")), (xs[0] + xs[1]) / 2, inner_y + (FOOTER_H - 16) / 2, 8.8, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 1: DRAWN BY
    _dxf_line(msp, xs[1], hdr_y, xs[2], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[1], desig_y, xs[2], desig_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "DRAWN BY", (xs[1] + xs[2]) / 2, hdr_y + 8, 8.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
    drawn_by = str(meta.get("DRAWN_BY", "")).strip()
    if drawn_by:
        _dxf_add_text(msp, drawn_by[:22], (xs[1] + xs[2]) / 2, inner_y + 7.5, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 2: Railway / Division
    _dxf_add_text(msp, str(meta.get("RAILWAY", "E.Co.R.")), (xs[2] + xs[3]) / 2, inner_y + FOOTER_H * 0.60, 10.5, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
    _dxf_add_text(msp, str(meta.get("DIVISION", "DIV-KUR")), (xs[2] + xs[3]) / 2, inner_y + 8.5, 7.8, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 3: CHECKED
    mid_chk = xs[3] + (xs[4] - xs[3]) * 0.44
    _dxf_line(msp, xs[3], hdr_y, xs[4], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[3], desig_y, xs[4], desig_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, mid_chk, inner_y, mid_chk, hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "CHECKED", (xs[3] + xs[4]) / 2, hdr_y + 8, 7.5, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
    _dxf_add_text(msp, str(meta.get("CHECKED_1", ""))[:18], (xs[3] + mid_chk) / 2, inner_y + 7.5, 6.8, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
    _dxf_add_text(msp, str(meta.get("CHECKED_2", ""))[:20], (mid_chk + xs[4]) / 2, inner_y + 7.5, 6.8, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 4: APPROVED
    _dxf_line(msp, xs[4], hdr_y, xs[5], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[4], desig_y, xs[5], desig_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "APPROVED", (xs[4] + xs[5]) / 2, hdr_y + 8, 7.5, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
    _dxf_add_text(msp, str(meta.get("APPROVED_BY", ""))[:24], (xs[4] + xs[5]) / 2, inner_y + 7.5, 6.8, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 5: LOCATION & TITLE
    cx5 = (xs[5] + xs[6]) / 2
    loc_line = str(meta.get("LOCATION", "")).strip()
    title_raw = str(meta.get("TITLE", "CABLE LAYOUT & TERMINATION DETAILS")).strip()
    if "&" in title_raw:
        t1, t2 = title_raw.split("&", 1)
        title_lines = [loc_line, f"{t1.strip()} &", t2.strip()]
    else:
        title_lines = [loc_line, title_raw]
    start_ty = footer_top - 19
    for idx_l, tline in enumerate(title_lines[:3]):
        _dxf_add_text(msp, tline[:28], cx5, start_ty - idx_l * 14, 8.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 6: STATION
    _dxf_add_text(msp, str(meta.get("STATION", "")), (xs[6] + xs[7]) / 2, inner_y + FOOTER_H / 2, 12.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Box 7: SH NO / DRG NO / DRG SUB
    _dxf_line(msp, xs[7], footer_top - 14, xs[8], footer_top - 14, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[7], inner_y + 24, xs[8], inner_y + 24, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, f"SH NO : {meta.get('SHEET', '')}", xs[7] + 4, footer_top - 7, 7.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm)

    drg_no = str(meta.get("DRG_NO", "")).strip()
    if len(drg_no) > 13 and "." in drg_no:
        split_at = drg_no.rfind(".", 0, 14) + 1
        _dxf_add_text(msp, drg_no[:split_at], xs[7] + 3, footer_top - 24, 8.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm)
        _dxf_add_text(msp, drg_no[split_at:], xs[7] + 3, footer_top - 36, 8.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm)
    else:
        _dxf_add_text(msp, drg_no, xs[7] + 3, footer_top - 30, 8.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm)
    _dxf_add_text(msp, str(meta.get("DRG_SUB", "OD")), xs[7] + 8, inner_y + 12, 8.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm)


def _draw_ara_pin_dxf(msp, cx_pt: float, cy_bottom_pt: float, pin_num: int, pin_h_pt: float = 24.0, x_off_mm: float = 0.0):
    """Draw a pure-vector ARA terminal link (capsule, screw circles, rotated number) in CAD."""
    half_w = 2.6
    r_screw = 1.9
    cy_top = cy_bottom_pt + pin_h_pt

    cx_mm = x_off_mm + cx_pt * PT_TO_MM
    y_bot_mm = cy_bottom_pt * PT_TO_MM
    y_top_mm = cy_top * PT_TO_MM
    hw_mm = half_w * PT_TO_MM

    # Vertical pill capsule: 2 vertical rails + top & bottom semicircular arcs
    msp.add_line((cx_mm - hw_mm, y_bot_mm), (cx_mm - hw_mm, y_top_mm), dxfattribs={"layer": "TERMINALS"})
    msp.add_line((cx_mm + hw_mm, y_bot_mm), (cx_mm + hw_mm, y_top_mm), dxfattribs={"layer": "TERMINALS"})
    msp.add_arc((cx_mm, y_top_mm), radius=hw_mm, start_angle=0, end_angle=180, dxfattribs={"layer": "TERMINALS"})
    msp.add_arc((cx_mm, y_bot_mm), radius=hw_mm, start_angle=180, end_angle=360, dxfattribs={"layer": "TERMINALS"})

    # Screw circles & center dots
    msp.add_circle((cx_mm, y_top_mm), radius=r_screw * PT_TO_MM, dxfattribs={"layer": "TERMINALS"})
    msp.add_circle((cx_mm, y_bot_mm), radius=r_screw * PT_TO_MM, dxfattribs={"layer": "TERMINALS"})
    msp.add_circle((cx_mm, y_top_mm), radius=0.65 * PT_TO_MM, dxfattribs={"layer": "TERMINALS"})
    msp.add_circle((cx_mm, y_bot_mm), radius=0.65 * PT_TO_MM, dxfattribs={"layer": "TERMINALS"})

    # Rotated 2-digit terminal number
    _dxf_add_text(
        msp, f"{pin_num:02d}", cx_pt - 5.2, cy_bottom_pt + pin_h_pt / 2,
        6.5, "PIN_NUMBERS", TextEntityAlignment.MIDDLE_CENTER, 90.0, x_off_mm,
    )


def _draw_symbol_vector_dxf(
    msp,
    sym_label: str,
    x_mid_pt: float,
    y_bot_pt: float,
    box_w_pt: float,
    box_h_pt: float,
    x_off_mm: float = 0.0,
):
    """Draw a self-contained CAD component symbol block (double border + centered tag)."""
    x0 = x_mid_pt - box_w_pt / 2
    _dxf_rect(msp, x0, y_bot_pt, box_w_pt, box_h_pt, "SYMBOLS", x_off_mm)
    _dxf_rect(msp, x0 + 1.5, y_bot_pt + 1.5, max(2.0, box_w_pt - 3.0), max(2.0, box_h_pt - 3.0), "SYMBOLS", x_off_mm)
    _dxf_add_text(
        msp, sym_label[:14], x_mid_pt, y_bot_pt + box_h_pt / 2,
        6.2, "SYMBOLS", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
    )


def _draw_ctr_row_dxf(
    msp,
    row_id: str,
    group_df: pd.DataFrame,
    row_y: float,
    strip_x: float,
    pin_pitch: float,
    available_symbol_keys: List[str],
    symbol_placement: str = "replace",
    x_off_mm: float = 0.0,
):
    """Draw one horizontal CTR row in DXF mirroring draw_ctr_row() (no grouping brackets on symbols)."""
    pin_h = 24.0
    pin_top_y = row_y + pin_h

    # Row ID
    _dxf_add_text(
        msp, str(row_id), strip_x - 38, row_y + pin_h / 2,
        11.0, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
    )

    def pin_x(n: int) -> float:
        return strip_x + (n - 1) * pin_pitch

    sorted_df = group_df.sort_values("Start")
    active_pins = set()
    replaced_pins = set()
    row_entries = []

    for _, r in sorted_df.iterrows():
        s = int(r["Start"]) if pd.notna(r["Start"]) else 0
        e = int(r["End"]) if pd.notna(r["End"]) else s
        if s <= 0 or e < s:
            continue
        sym_col = str(r.get("Symbol", "")).strip() if "Symbol" in r and pd.notna(r.get("Symbol")) else ""
        func_text = str(r.get("Function", "")).strip()
        # Match either explicit Excel Symbol name or known library keyword
        sym_key = resolve_symbol_key(sym_col, func_text, available_symbol_keys)
        if sym_key is None and sym_col:
            sym_key = os.path.splitext(sym_col.upper())[0]

        for p in range(s, e + 1):
            active_pins.add(p)
            if sym_key is not None and symbol_placement == "replace":
                replaced_pins.add(p)
        row_entries.append((r, s, e, func_text, sym_key))

    # Draw ONLY active entered pins
    for n in sorted(active_pins):
        if n not in replaced_pins:
            _draw_ara_pin_dxf(msp, pin_x(n), row_y, n, pin_h, x_off_mm)

    # Draw per-circuit symbols, brackets (omitted on symbol positions), jumpers, labels
    for r, s, e, func_text, sym_key in row_entries:
        is_looped = bool(r.get("Looped", False))
        x_s, x_e = pin_x(s), pin_x(e)
        x_mid = (x_s + x_e) / 2
        span_w = max(pin_pitch * 0.85, (x_e - x_s) + pin_pitch * 0.55)
        lines = [ln.strip() for ln in func_text.split("\n") if ln.strip()]

        if sym_key is not None and symbol_placement == "replace":
            _draw_symbol_vector_dxf(msp, sym_key, x_mid, row_y, span_w, pin_h, x_off_mm)
            term_tag = f"{s:02d}" if s == e else f"{s:02d}-{e:02d}"
            _dxf_add_text(msp, term_tag, x_mid, row_y - 4.2, 5.8, "PIN_NUMBERS", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
            for idx_l, ln in enumerate(reversed(lines)):
                _dxf_add_text(msp, ln, x_mid, pin_top_y + 6.5 + idx_l * 8.2, 6.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
            continue

        if sym_key is not None and symbol_placement == "above":
            sym_y = pin_top_y + 4.5
            sym_h = 15.0
            _draw_symbol_vector_dxf(msp, sym_key, x_mid, sym_y, span_w, sym_h, x_off_mm)
            if is_looped and e > s:
                _dxf_line(msp, x_s + 2.6, row_y + 1.5, x_e - 2.6, row_y + 1.5, "LOOP_JUMPERS", x_off_mm)
            if e > s:
                for idx_l, ln in enumerate(reversed(lines)):
                    _dxf_add_text(msp, ln, x_mid, sym_y + sym_h + 5.5 + idx_l * 8.2, 6.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
            else:
                _dxf_add_text(msp, func_text.replace("\n", " "), x_s, sym_y + sym_h + 4.0, 6.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_LEFT, 90.0, x_off_mm)
            continue

        # Standard ARA terminal entry (no special symbol)
        if e > s:
            br_y = pin_top_y + 6.0
            _dxf_line(msp, x_s, pin_top_y + 2.6, x_s, br_y, "BRACKETS", x_off_mm)
            _dxf_line(msp, x_s, br_y, x_e, br_y, "BRACKETS", x_off_mm)
            _dxf_line(msp, x_e, br_y, x_e, pin_top_y + 2.6, "BRACKETS", x_off_mm)

            if is_looped:
                _dxf_line(msp, x_s + 2.6, row_y + 1.5, x_e - 2.6, row_y + 1.5, "LOOP_JUMPERS", x_off_mm)

            for idx_l, ln in enumerate(reversed(lines)):
                _dxf_add_text(msp, ln, x_mid, br_y + 6.0 + idx_l * 8.2, 6.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)
        else:
            _dxf_add_text(
                msp, func_text.replace("\n", " "), x_s, pin_top_y + 6.5,
                6.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_LEFT, 90.0, x_off_mm,
            )

    # Shared GroupHeaders
    for gh_text, gs, ge in compute_contiguous_spans(sorted_df, "GroupHeader"):
        x_mid = (pin_x(gs) + pin_x(ge)) / 2
        lines = [ln.strip() for ln in gh_text.split("\n") if ln.strip()]
        for idx_l, ln in enumerate(reversed(lines)):
            _dxf_add_text(msp, ln, x_mid, pin_top_y + 23.0 + idx_l * 8.2, 6.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)

    # Bottom cable bus lines
    bus_y = row_y - 9.0
    for cd_text, cs, ce in compute_contiguous_spans(sorted_df, "CableDetail"):
        x1, x2 = pin_x(cs), pin_x(ce)
        _dxf_line(msp, x1, row_y - 2.6, x1, bus_y, "BRACKETS", x_off_mm)
        _dxf_line(msp, x1, bus_y, x2, bus_y, "BRACKETS", x_off_mm)
        _dxf_line(msp, x2, bus_y, x2, row_y - 2.6, "BRACKETS", x_off_mm)
        _dxf_add_text(msp, cd_text, (x1 + x2) / 2, bus_y - 8.5, 7.2, "TEXT_CABLE", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm)


def build_ctr_dxf_document(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    available_symbol_keys: List[str],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    dxf_version: str = "R2010",
):
    """Build an ezdxf Drawing containing all CTR sheets side-by-side in A3 millimeters."""
    if not HAS_EZDXF:
        raise RuntimeError("ezdxf is not installed. Add `ezdxf>=1.3.0` to requirements.txt.")

    doc = ezdxf.new(dxfversion=dxf_version, setup=True)
    doc.header["$INSUNITS"] = 4  # Millimeters
    doc.header["$MEASUREMENT"] = 1  # Metric

    if "CTR_FONT" not in doc.styles:
        doc.styles.add("CTR_FONT", font="arial.ttf")

    layer_defs = [
        ("BORDER", 7),
        ("TITLE_BLOCK", 7),
        ("ALTERATION", 7),
        ("TERMINALS", 7),
        ("PIN_NUMBERS", 5),
        ("BRACKETS", 7),
        ("LOOP_JUMPERS", 1),
        ("TEXT_FUNCTION", 7),
        ("TEXT_CABLE", 3),
        ("SYMBOLS", 6),
    ]
    for lname, aci_color in layer_defs:
        if lname not in doc.layers:
            doc.layers.add(lname, color=aci_color)

    msp = doc.modelspace()
    draw_left = MARGIN + ALT_COL_W
    strip_x = draw_left + 72.0
    right_limit = PAGE_WIDTH - MARGIN - 22.0
    usable_top = PAGE_HEIGHT - MARGIN - 112.0
    usable_bottom = MARGIN + FOOTER_H + 28.0
    row_pitch = 90.0
    sheet_spacing_mm = 450.0  # 420 mm A3 width + 30 mm gap between sheets

    page_index = 0
    for meta, df in sheets:
        meta_pins = int(meta.get("PINS_PER_ROW", 36) or 36)
        max_entered_pin = int(df["End"].max()) if (not df.empty and df["End"].notna().any()) else meta_pins
        grid_cols = max(meta_pins, max_entered_pin)
        pin_pitch = min(26.8, (right_limit - strip_x) / max(1, grid_cols - 1))

        x_off_mm = page_index * sheet_spacing_mm
        _draw_mrdl_frame_dxf(msp, meta, alterations=alterations, x_off_mm=x_off_mm)
        current_y = usable_top

        for row_id, group_df in df.groupby("RowID", sort=False):
            if current_y < usable_bottom:
                page_index += 1
                x_off_mm = page_index * sheet_spacing_mm
                _draw_mrdl_frame_dxf(msp, meta, alterations=alterations, x_off_mm=x_off_mm)
                current_y = usable_top

            _draw_ctr_row_dxf(
                msp=msp,
                row_id=str(row_id),
                group_df=group_df,
                row_y=current_y,
                strip_x=strip_x,
                pin_pitch=pin_pitch,
                available_symbol_keys=available_symbol_keys,
                symbol_placement=symbol_placement,
                x_off_mm=x_off_mm,
            )
            current_y -= row_pitch

        page_index += 1

    return doc


def generate_ctr_dxf_bytes(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    available_symbol_keys: List[str],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    dxf_version: str = "R2010",
) -> bytes:
    """Serialize the generated ezdxf Drawing to UTF-8 DXF bytes."""
    doc = build_ctr_dxf_document(
        sheets=sheets,
        available_symbol_keys=available_symbol_keys,
        alterations=alterations,
        symbol_placement=symbol_placement,
        dxf_version=dxf_version,
    )
    stream = io.StringIO()
    doc.write(stream)
    return stream.getvalue().encode("utf-8")


def detect_dwg_backend(custom_odafc_path: str = "") -> Tuple[Optional[str], str]:
    """Detect whether a native .dwg converter (ODA File Converter or LibreDWG dxf2dwg) is available."""
    if not HAS_EZDXF:
        return None, "Python package `ezdxf` is not installed."

    # 1. Check custom ODAFC path if provided
    custom_clean = (custom_odafc_path or "").strip().strip('"')
    if custom_clean and os.path.isfile(custom_clean):
        if os.name == "nt":
            odafc.win_exec_path = custom_clean
        else:
            odafc.unix_exec_path = custom_clean
        return "odafc", f"ODA File Converter ({custom_clean})"

    # 2. Check environment variable ODAFC_PATH
    env_path = os.environ.get("ODAFC_PATH", "").strip().strip('"')
    if env_path and os.path.isfile(env_path):
        if os.name == "nt":
            odafc.win_exec_path = env_path
        else:
            odafc.unix_exec_path = env_path
        return "odafc", f"ODA File Converter ({env_path})"

    # 3. Check standard ODA File Converter installation
    try:
        if odafc.is_installed():
            return "odafc", "ODA File Converter (auto-detected)"
    except Exception:
        pass

    # 4. Check GNU LibreDWG CLI (dxf2dwg) on system PATH
    dxf2dwg_bin = shutil.which("dxf2dwg")
    if dxf2dwg_bin:
        return "libredwg", f"LibreDWG dxf2dwg ({dxf2dwg_bin})"

    return None, "No local DWG binary converter detected (ODA File Converter or LibreDWG dxf2dwg)."


def generate_ctr_dwg_bytes(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    available_symbol_keys: List[str],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    dwg_version: str = "R2018",
    custom_odafc_path: str = "",
) -> Tuple[Optional[bytes], str]:
    """Generate a real binary AutoCAD .dwg file using ODA File Converter or LibreDWG dxf2dwg."""
    backend, info = detect_dwg_backend(custom_odafc_path)
    if backend is None:
        return None, info

    doc = build_ctr_dxf_document(
        sheets=sheets,
        available_symbol_keys=available_symbol_keys,
        alterations=alterations,
        symbol_placement=symbol_placement,
        dxf_version="R2010",
    )

    with tempfile.TemporaryDirectory() as tmpdir:
        dwg_path = os.path.join(tmpdir, "CTR_Drawings_A3.dwg")
        if backend == "odafc":
            try:
                odafc.export_dwg(doc, dwg_path, version=dwg_version, replace=True)
                with open(dwg_path, "rb") as f:
                    return f.read(), f"Exported binary DWG ({dwg_version}) via {info}."
            except Exception as exc:
                return None, f"ODA File Converter error: {exc}"

        if backend == "libredwg":
            dxf_path = os.path.join(tmpdir, "CTR_Drawings_A3.dxf")
            doc.saveas(dxf_path)
            try:
                res = subprocess.run(
                    ["dxf2dwg", "-o", dwg_path, dxf_path],
                    capture_output=True,
                    text=True,
                    check=False,
                    timeout=60,
                )
                if os.path.isfile(dwg_path) and os.path.getsize(dwg_path) > 0:
                    with open(dwg_path, "rb") as f:
                        return f.read(), f"Exported binary DWG via {info}."
                return None, f"dxf2dwg failed: {res.stderr or res.stdout}"
            except Exception as exc:
                return None, f"LibreDWG dxf2dwg error: {exc}"

    return None, "Unable to export DWG."


# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------
def main():
    st.title("📐 CTR Generator Pro")
    st.caption(
        "Excel & Text to A3 Landscape PDF & CAD (.DXF / .DWG) CTR Drawing Generator — "
        "Dynamic Terminals, Permanent Symbol Library, Live Preview & Bottom Title Block"
    )

    if "sheets" not in st.session_state:
        st.session_state["sheets"] = []
    if "symbols" not in st.session_state:
        st.session_state["symbols"] = {}
    if "alterations" not in st.session_state:
        st.session_state["alterations"] = pd.DataFrame(columns=["AltNo", "Date", "Particulars", "Sign"])
    if "symbol_placement" not in st.session_state:
        st.session_state["symbol_placement"] = "replace"
    if "odafc_path" not in st.session_state:
        st.session_state["odafc_path"] = ""

    permanent_symbols = load_permanent_symbols()
    all_symbols = get_combined_symbols()
    all_symbol_keys = sorted(set(all_symbols.keys()) | set(load_permanent_dxf_symbols().keys()))

    tab_upload, tab_editor, tab_symbols, tab_export = st.tabs(
        ["1. Upload Excel / Text", "2. CTR Editor & Live Preview", "3. Symbol Library", "4. Export PDF / DXF / DWG"]
    )

    # --- TAB 1: UPLOAD & PARSE ---
    with tab_upload:
        st.subheader("Upload CTR Excel Workbook (.xlsx), Text Files, or Batch ZIP")
        col1, col2 = st.columns([2, 1])

        with col1:
            uploaded_files = st.file_uploader(
                "Upload `.xlsx` workbook(s), `.txt` files, or a `.zip` archive",
                type=["xlsx", "txt", "zip"],
                accept_multiple_files=True,
            )

        with col2:
            st.write("Quick Start:")
            st.download_button(
                label="⬇️ Download MRDL Excel Template (.xlsx)",
                data=create_excel_template(),
                file_name="CTR3_MRDL_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
            if st.button("Load Sample MRDL CTR-3 Sheet (Pins 1–30)", use_container_width=True):
                meta, df, alts = get_sample_mrdl_data()
                st.session_state["sheets"] = [(meta, df)]
                st.session_state["alterations"] = pd.DataFrame(
                    alts, columns=["AltNo", "Date", "Particulars", "Sign"]
                )
                st.success("Loaded MRDL CTR-3 sample (Pins 1–30 only; 31–36 omitted). Inspect in Tab 2 or export in Tab 4.")

        if uploaded_files:
            parsed_sheets = []
            parsed_alts = []
            for uf in uploaded_files:
                fname = uf.name.lower()
                if fname.endswith(".xlsx"):
                    s_list, a_list = parse_ctr_excel(uf, filename=uf.name)
                    parsed_sheets.extend(s_list)
                    parsed_alts.extend(a_list)
                elif fname.endswith(".zip"):
                    with zipfile.ZipFile(uf) as zf:
                        for name in sorted(zf.namelist()):
                            if name.lower().endswith(".txt") and not name.startswith("__MACOSX"):
                                text = zf.read(name).decode("utf-8", errors="replace")
                                parsed_sheets.append(parse_ctr_text(text, filename=os.path.basename(name)))
                else:
                    text = uf.read().decode("utf-8", errors="replace")
                    parsed_sheets.append(parse_ctr_text(text, filename=uf.name))

            if parsed_sheets:
                st.session_state["sheets"] = parsed_sheets
                if parsed_alts:
                    st.session_state["alterations"] = pd.DataFrame(
                        parsed_alts, columns=["AltNo", "Date", "Particulars", "Sign"]
                    )
                st.success(f"Successfully parsed {len(parsed_sheets)} CTR sheet(s).")

    # --- TAB 2: TABLE EDITOR & LIVE PREVIEW ---
    with tab_editor:
        st.subheader("Inspect, Edit & Validate Terminal Strips")
        if not st.session_state["sheets"]:
            st.info("No sheets loaded yet. Upload an `.xlsx` file or click 'Load Sample MRDL CTR-3 Sheet' in Tab 1.")
        else:
            sheet_names = [
                f"{i + 1}. {m['FILENAME']} (SH NO: {m.get('SHEET', '')})"
                for i, (m, _) in enumerate(st.session_state["sheets"])
            ]
            selected_idx = st.selectbox(
                "Select Sheet to Edit", range(len(sheet_names)), format_func=lambda i: sheet_names[i]
            )
            meta, df = st.session_state["sheets"][selected_idx]

            with st.expander("Edit Sheet Metadata & Bottom Title Block", expanded=False):
                c1, c2, c3 = st.columns(3)
                meta["HEADING"] = c1.text_input("Top Heading", meta.get("HEADING", ""), key=f"h_{selected_idx}")
                meta["STATION"] = c2.text_input("Station", meta.get("STATION", ""), key=f"st_{selected_idx}")
                meta["LOCATION"] = c3.text_input("Location", meta.get("LOCATION", ""), key=f"loc_{selected_idx}")

                meta["RAILWAY"] = c1.text_input("Railway", meta.get("RAILWAY", "E.Co.R."), key=f"rly_{selected_idx}")
                meta["DIVISION"] = c2.text_input("Division", meta.get("DIVISION", "DIV-KUR"), key=f"div_{selected_idx}")
                meta["TITLE"] = c3.text_input("Drawing Title", meta.get("TITLE", ""), key=f"ttl_{selected_idx}")

                meta["DRG_NO"] = c1.text_input("Drawing No.", meta.get("DRG_NO", ""), key=f"drg_{selected_idx}")
                meta["DRG_SUB"] = c2.text_input("Drg Sub-Code", meta.get("DRG_SUB", "OD"), key=f"sub_{selected_idx}")
                meta["SHEET"] = c3.text_input("Sheet No.", meta.get("SHEET", ""), key=f"sh_{selected_idx}")

                meta["PREPARED_BY"] = c1.text_input("Prepared By", meta.get("PREPARED_BY", ""), key=f"prep_{selected_idx}")
                meta["DRAWN_BY"] = c2.text_input("Drawn By", meta.get("DRAWN_BY", ""), key=f"drwn_{selected_idx}")
                meta["PINS_PER_ROW"] = str(
                    c3.number_input(
                        "Max Rack Width Scale (Pins)",
                        min_value=8,
                        max_value=72,
                        value=int(meta.get("PINS_PER_ROW", 36) or 36),
                        help="Sets horizontal spacing scale. Unlisted terminals will NOT be drawn.",
                        key=f"pins_{selected_idx}",
                    )
                )

                meta["CHECKED_1"] = c1.text_input("Checked By (Left)", meta.get("CHECKED_1", ""), key=f"chk1_{selected_idx}")
                meta["CHECKED_2"] = c2.text_input("Checked By (Right)", meta.get("CHECKED_2", ""), key=f"chk2_{selected_idx}")
                meta["APPROVED_BY"] = c3.text_input("Approved By", meta.get("APPROVED_BY", ""), key=f"app_{selected_idx}")

                meta["SIP_REF"] = st.text_input("SIP & PCSTE Reference Line", meta.get("SIP_REF", ""), key=f"sip_{selected_idx}")

            with st.expander("Edit Left-Most ALTERATION Column Entries", expanded=False):
                st.session_state["alterations"] = st.data_editor(
                    st.session_state["alterations"],
                    num_rows="dynamic",
                    use_container_width=True,
                    key="alterations_editor",
                )

            edited_df = st.data_editor(
                df,
                num_rows="dynamic",
                use_container_width=True,
                key=f"editor_{selected_idx}",
            )
            st.session_state["sheets"][selected_idx] = (meta, edited_df)

            st.markdown("### Sequence & Symbol Validation Report (Per Row)")
            pins_n = int(meta.get("PINS_PER_ROW", 36) or 36)
            warnings = validate_sequence(edited_df, pins_per_row=pins_n, symbol_library=all_symbols)
            if not warnings:
                st.success("All entered terminal sequences and symbol references look good.")
            else:
                for w in warnings:
                    st.warning(w)

            # --- LIVE A3 DRAWING PREVIEW ---
            st.divider()
            st.markdown("### Live A3 Drawing Preview")
            pcol1, pcol2, pcol3 = st.columns([1, 1.3, 1.7])
            with pcol1:
                show_preview = st.toggle(
                    "Show Live Preview",
                    value=True,
                    key="toggle_live_preview",
                    help="Turn off temporarily while making rapid bulk table edits.",
                )
            with pcol2:
                quality_label = st.selectbox(
                    "Preview Resolution",
                    options=["Standard (Fast)", "High Detail (Crisp)"],
                    index=0,
                    key="preview_quality_select",
                )
                preview_scale = 1.25 if quality_label.startswith("Standard") else 2.0
            with pcol3:
                place_options = ["In place of ARA terminal pins", "Above terminal bracket"]
                cur_place_idx = 0 if st.session_state["symbol_placement"] == "replace" else 1
                chosen_place = st.selectbox(
                    "Special Symbol Placement",
                    options=place_options,
                    index=cur_place_idx,
                    key="tab2_symbol_placement",
                )
                st.session_state["symbol_placement"] = (
                    "replace" if chosen_place.startswith("In place") else "above"
                )

            if show_preview:
                alt_records = st.session_state["alterations"].to_dict("records")
                preview_pdf_bytes = generate_ctr_pdf(
                    [(meta, edited_df)],
                    all_symbols,
                    alterations=alt_records,
                    symbol_placement=st.session_state["symbol_placement"],
                )

                if HAS_PYPDFIUM2:
                    try:
                        preview_images = render_pdf_preview_images(preview_pdf_bytes, scale=preview_scale)
                        if not preview_images:
                            st.info("No preview pages rendered for this sheet.")
                        else:
                            page_to_show = 0
                            if len(preview_images) > 1:
                                page_to_show = st.radio(
                                    "Preview Page (sheet spans multiple A3 pages)",
                                    options=list(range(len(preview_images))),
                                    format_func=lambda p: f"Page {p + 1} of {len(preview_images)}",
                                    horizontal=True,
                                    key=f"preview_page_sel_{selected_idx}",
                                )
                            st.image(
                                preview_images[page_to_show],
                                caption=(
                                    f"Live A3 Landscape Preview — {meta.get('FILENAME', 'Sheet')} "
                                    f"(SH NO: {meta.get('SHEET', '')} | Page {page_to_show + 1} of {len(preview_images)})"
                                ),
                                use_container_width=True,
                            )
                    except Exception as exc:
                        st.error(f"Could not render preview image: {exc}")
                else:
                    st.warning(
                        "Live image preview requires `pypdfium2`. Add `pypdfium2>=4.25.0` to your "
                        "`requirements.txt` and redeploy (or download the sheet PDF directly below)."
                    )

                safe_sh = re.sub(r"[^A-Za-z0-9_-]+", "_", str(meta.get("SHEET", "001"))).strip("_") or "001"
                dcol1, dcol2 = st.columns(2)
                with dcol1:
                    st.download_button(
                        label=f"⬇️ Download Current Sheet PDF (SH {meta.get('SHEET', '')})",
                        data=preview_pdf_bytes,
                        file_name=f"CTR_Sheet_{safe_sh}_A3.pdf",
                        mime="application/pdf",
                        key=f"dl_single_sheet_{selected_idx}",
                        use_container_width=True,
                    )
                with dcol2:
                    if HAS_EZDXF:
                        single_dxf = generate_ctr_dxf_bytes(
                            [(meta, edited_df)],
                            all_symbol_keys,
                            alterations=alt_records,
                            symbol_placement=st.session_state["symbol_placement"],
                        )
                        st.download_button(
                            label=f"⬇️ Download Current Sheet CAD (.DXF) (SH {meta.get('SHEET', '')})",
                            data=single_dxf,
                            file_name=f"CTR_Sheet_{safe_sh}_A3.dxf",
                            mime="application/dxf",
                            key=f"dl_single_dxf_{selected_idx}",
                            use_container_width=True,
                        )

    # --- TAB 3: SYMBOL LIBRARY (PERMANENT + SESSION) ---
    with tab_symbols:
        st.subheader("Permanent & Session Symbol Library")
        st.info(
            "Permanent Library Location: Add PNG/JPG files inside a `symbols/` folder in your GitHub repository "
            "(next to `app.py`). Example: `symbols/CHARGER.png` is referenced by typing `CHARGER` in Excel's **Symbol** column. "
            "When a symbol spans 2+ positions (e.g., 27–28), it renders as a single clean symbol with NO top grouping bracket."
        )

        st.markdown(f"### Permanent Symbols Loaded from `symbols/` ({len(permanent_symbols)})")
        if permanent_symbols:
            cols = st.columns(5)
            for idx, (kw, img) in enumerate(permanent_symbols.items()):
                with cols[idx % 5]:
                    st.image(img, caption=f"{kw} (Permanent)", width=90)
        else:
            st.caption("No permanent symbols found yet in `./symbols/`. Create a `symbols/` folder in GitHub and upload PNG/JPG images there.")

        st.divider()
        st.markdown("### Add Temporary Symbol (Current Session Only)")
        sym_keyword = st.text_input("Symbol Name (matches Excel 'Symbol' column, e.g., CHARGER)")
        sym_file = st.file_uploader("Upload Symbol Image (PNG/JPG)", type=["png", "jpg", "jpeg", "webp"])

        if st.button("Add Symbol for This Session") and sym_keyword and sym_file:
            img = Image.open(sym_file).convert("RGBA")
            st.session_state["symbols"][sym_keyword.strip().upper()] = img
            st.success(f"Added session symbol: `{sym_keyword.strip().upper()}`")
            st.rerun()

        if st.session_state["symbols"]:
            st.markdown(f"### Session-Uploaded Symbols ({len(st.session_state['symbols'])})")
            cols = st.columns(5)
            for idx, (kw, img) in enumerate(st.session_state["symbols"].items()):
                with cols[idx % 5]:
                    st.image(img, caption=f"{kw} (Session)", width=90)

    # --- TAB 4: EXPORT PDF / DXF / DWG ---
    with tab_export:
        st.subheader("Export Multi-Sheet A3 Drawings (PDF, AutoCAD DXF & Binary DWG)")
        if not st.session_state["sheets"]:
            st.info("Upload an Excel/Text file or load the MRDL sample in Tab 1 first.")
        else:
            st.write(f"Ready to export **{len(st.session_state['sheets'])}** A3 Landscape sheet(s).")
            placement_choice = st.radio(
                "Special Symbol Placement",
                options=["In place of ARA terminal pins", "Above terminal bracket"],
                index=0 if st.session_state["symbol_placement"] == "replace" else 1,
                horizontal=True,
                key="tab4_symbol_placement",
            )
            placement_mode = "replace" if placement_choice.startswith("In place") else "above"
            st.session_state["symbol_placement"] = placement_mode

            alt_records = st.session_state["alterations"].to_dict("records")

            c_pdf, c_dxf, c_dwg = st.columns(3)

            # --- Column 1: A3 PDF ---
            with c_pdf:
                st.markdown("#### 1. A3 Landscape PDF")
                st.caption("Print-ready vector PDF (420 × 297 mm) with embedded PNG/JPG symbols.")
                if st.button("Generate A3 PDF", type="primary", use_container_width=True):
                    pdf_bytes = generate_ctr_pdf(
                        st.session_state["sheets"],
                        get_combined_symbols(),
                        alterations=alt_records,
                        symbol_placement=placement_mode,
                    )
                    st.download_button(
                        label="⬇️ Download CTR_Drawings_A3.pdf",
                        data=pdf_bytes,
                        file_name="CTR_Drawings_A3.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                    )
                    st.success("PDF ready! Print on A3 Landscape at 100% scale.")

            # --- Column 2: AutoCAD / LibreCAD DXF ---
            with c_dxf:
                st.markdown("#### 2. AutoCAD / LibreCAD (.DXF)")
                st.caption("Layered 1:1 mm vector CAD file. Opens directly in AutoCAD, LibreCAD, QCAD & ZWCAD.")
                if not HAS_EZDXF:
                    st.warning("Add `ezdxf>=1.3.0` to `requirements.txt` to enable CAD export.")
                else:
                    if st.button("Generate CAD (.DXF)", use_container_width=True):
                        dxf_bytes = generate_ctr_dxf_bytes(
                            st.session_state["sheets"],
                            all_symbol_keys,
                            alterations=alt_records,
                            symbol_placement=placement_mode,
                        )
                        st.download_button(
                            label="⬇️ Download CTR_Drawings_A3.dxf",
                            data=dxf_bytes,
                            file_name="CTR_Drawings_A3.dxf",
                            mime="application/dxf",
                            use_container_width=True,
                        )
                        st.success("DXF generated (AutoCAD R2010 / Metric mm)!")

            # --- Column 3: Binary AutoCAD DWG ---
            with c_dwg:
                st.markdown("#### 3. AutoCAD Binary (.DWG)")
                backend, backend_msg = detect_dwg_backend(st.session_state["odafc_path"])
                dwg_ver = st.selectbox(
                    "Target DWG Version",
                    options=["R2018", "R2013", "R2010", "R2007"],
                    index=0,
                    key="dwg_version_select",
                )
                if backend is not None:
                    st.caption(f"Converter active: `{backend_msg}`")
                    if st.button("Generate AutoCAD (.DWG)", use_container_width=True):
                        dwg_bytes, msg = generate_ctr_dwg_bytes(
                            st.session_state["sheets"],
                            all_symbol_keys,
                            alterations=alt_records,
                            symbol_placement=placement_mode,
                            dwg_version=dwg_ver,
                            custom_odafc_path=st.session_state["odafc_path"],
                        )
                        if dwg_bytes:
                            st.download_button(
                                label="⬇️ Download CTR_Drawings_A3.dwg",
                                data=dwg_bytes,
                                file_name="CTR_Drawings_A3.dwg",
                                mime="application/acad",
                                use_container_width=True,
                            )
                            st.success(msg)
                        else:
                            st.error(msg)
                else:
                    st.caption(
                        "Direct `.dwg` export requires a local binary converter (ODA File Converter or LibreDWG `dxf2dwg`), "
                        "which is not pre-installed on Streamlit Cloud. Use `.DXF` in Column 2 (opens directly in AutoCAD / LibreCAD) "
                        "or run locally with free ODA File Converter installed."
                    )

            with st.expander("Optional: Local ODA File Converter Path (for 1-click .DWG on Windows/Linux)", expanded=False):
                st.session_state["odafc_path"] = st.text_input(
                    "Path to ODAFileConverter executable (leave blank for auto-detect)",
                    value=st.session_state["odafc_path"],
                    placeholder=r"C:\Program Files\ODA\ODAFileConverter\ODAFileConverter.exe",
                    key="odafc_path_input",
                )


if __name__ == "__main__":
    main()
