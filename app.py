import copy
import io
import re
import traceback
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from datetime import datetime

import pandas as pd
import requests
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import Color
from openpyxl.utils import column_index_from_string, get_column_letter

# =====================================================================
# KONFIGURASI DEFAULT (SESUAI SOP & TEMPLATE MAHEERA344AB)
# =====================================================================
DEFAULT_MASTERDATA_ID = "1tUcQG14GpyY3CGpoW8U0VbU7EN5qGWLJ3H6rdBI3AfE"
DEFAULT_MASTERDATA_CSV_URL = (
    f"https://docs.google.com/spreadsheets/d/{DEFAULT_MASTERDATA_ID}/export?format=csv&gid=441135085"
)
PIPL_SHEET_NAME = "PIPL货运专用"
PRICE_RMB_MULTIPLIER = 0.475
MARKS_PREFIX = " COMSTAR "
DATA_START_ROW = 3
DEFAULT_FREIGHT = 7000
DEFAULT_KURS = 2756.07
DEFAULT_REPORT_NO = 70

THIN_SIDE = Side(border_style="thin", color="000000")
FALLBACK_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)

EMU_PER_PX = 9525


# =====================================================================
# HELPER GOOGLE SHEETS / URL
# =====================================================================
def extract_spreadsheet_id(url_or_id: str) -> str:
    s = (url_or_id or "").strip()
    if not s:
        return ""
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", s)
    return m.group(1) if m else s


def download_google_sheet_as_xlsx_bytes(url_or_id: str, label: str = "Spreadsheet") -> bytes:
    ss_id = extract_spreadsheet_id(url_or_id)
    if not ss_id:
        raise ValueError(f"URL atau ID {label} kosong.")
    export_url = f"https://docs.google.com/spreadsheets/d/{ss_id}/export?format=xlsx"
    resp = requests.get(export_url, timeout=45)
    resp.raise_for_status()
    content = resp.content
    if content[:2] != b"PK":
        raise ValueError(
            f"Gagal mengunduh {label} sebagai .xlsx. Pastikan akses link aktif atau gunakan upload .xlsx lokal."
        )
    return content


def build_google_sheet_csv_url(url_or_id: str, gid: str = "441135085") -> str:
    s = (url_or_id or "").strip()
    if "export?format=csv" in s:
        return s
    gid_match = re.search(r"[?&#]gid=([0-9]+)", s)
    resolved_gid = gid_match.group(1) if gid_match else gid
    ss_id = extract_spreadsheet_id(s)
    return f"https://docs.google.com/spreadsheets/d/{ss_id}/export?format=csv&gid={resolved_gid}"


# =====================================================================
# CLONING WARNA & STYLE (RGB, THEME/TINT, INDEXED)
# =====================================================================
def clone_color(src_color):
    if src_color is None:
        return None
    try:
        ctype = getattr(src_color, "type", None)
        if ctype == "rgb":
            rgb = getattr(src_color, "rgb", None)
            if isinstance(rgb, str) and rgb:
                return Color(type="rgb", rgb=rgb)
        elif ctype == "theme":
            theme = getattr(src_color, "theme", None)
            tint = getattr(src_color, "tint", 0.0)
            if isinstance(theme, int):
                return Color(type="theme", theme=theme, tint=0.0 if tint is None else float(tint))
        elif ctype == "indexed":
            idx = getattr(src_color, "indexed", None)
            if isinstance(idx, int):
                return Color(type="indexed", indexed=idx)
        elif ctype == "auto":
            return Color(type="auto", auto=True)
    except Exception:
        pass
    return copy.copy(src_color)


def clone_fill(src_fill):
    if not src_fill or not getattr(src_fill, "fill_type", None):
        return PatternFill(fill_type=None)
    fg = clone_color(getattr(src_fill, "fgColor", None))
    bg = clone_color(getattr(src_fill, "bgColor", None))
    kwargs = {"fill_type": src_fill.fill_type}
    if fg is not None:
        kwargs["start_color"] = fg
    if bg is not None:
        kwargs["end_color"] = bg
    try:
        return PatternFill(**kwargs)
    except Exception:
        return PatternFill(fill_type=None)


def clone_font(src_font):
    if not src_font:
        return Font()
    return Font(
        name=src_font.name,
        size=src_font.size,
        bold=src_font.bold,
        italic=src_font.italic,
        underline=src_font.underline,
        strike=src_font.strike,
        color=clone_color(getattr(src_font, "color", None)),
    )


def clone_border(src_border):
    if not src_border:
        return Border()
    return Border(
        left=copy.copy(src_border.left),
        right=copy.copy(src_border.right),
        top=copy.copy(src_border.top),
        bottom=copy.copy(src_border.bottom),
        diagonal=copy.copy(src_border.diagonal),
        diagonal_direction=src_border.diagonal_direction,
        outline=src_border.outline,
        vertical=copy.copy(src_border.vertical),
        horizontal=copy.copy(src_border.horizontal),
    )


def clone_alignment(src_align):
    if not src_align:
        return Alignment()
    return Alignment(
        horizontal=src_align.horizontal,
        vertical=src_align.vertical,
        text_rotation=src_align.text_rotation,
        wrap_text=src_align.wrap_text,
        shrink_to_fit=src_align.shrink_to_fit,
        indent=src_align.indent,
    )


def snapshot_cell_style(cell):
    return {
        "font": clone_font(cell.font),
        "fill": clone_fill(cell.fill),
        "border": clone_border(cell.border),
        "alignment": clone_alignment(cell.alignment),
        "number_format": cell.number_format,
    }


def apply_cell_style(cell, style_snap, fallback_border=False, force_center_wrap=False):
    if not style_snap:
        if fallback_border:
            cell.border = FALLBACK_BORDER
        if force_center_wrap:
            cell.alignment = CENTER_WRAP
        return
    cell.font = clone_font(style_snap.get("font"))
    fill = clone_fill(style_snap.get("fill"))
    if fill and fill.fill_type:
        cell.fill = fill
    border = clone_border(style_snap.get("border"))
    has_any_side = any(
        getattr(border, side, None) and getattr(border, side).style
        for side in ("left", "right", "top", "bottom")
    )
    if has_any_side:
        cell.border = border
    elif fallback_border:
        cell.border = FALLBACK_BORDER

    if force_center_wrap:
        cell.alignment = CENTER_WRAP
    else:
        cell.alignment = clone_alignment(style_snap.get("alignment"))
    if style_snap.get("number_format"):
        cell.number_format = style_snap["number_format"]


def color_signature(color_obj):
    if color_obj is None:
        return "none"
    ctype = getattr(color_obj, "type", None)
    if ctype == "rgb":
        return f"rgb:{getattr(color_obj, 'rgb', '')}"
    if ctype == "theme":
        return f"theme:{getattr(color_obj, 'theme', '')}:tint:{round(float(getattr(color_obj, 'tint', 0.0) or 0.0), 3)}"
    if ctype == "indexed":
        return f"idx:{getattr(color_obj, 'indexed', '')}"
    return f"{ctype}"


# =====================================================================
# HELPER UMUM, ANGKA & PERSEN
# =====================================================================
def to_num(val) -> float:
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s.startswith("="):
        return 0.0
    s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_percent(val):
    """Mengubah nilai BM/PPH ('7.5%', '7,5%', 7.5, 0.075) menjadi rasio desimal, atau '' jika kosong."""
    if val is None or isinstance(val, bool):
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    if isinstance(val, (int, float)):
        num = float(val)
        return num / 100.0 if abs(num) > 1.0 else num
    s = str(val).strip().replace(",", ".")
    if not s or s.upper() in ("-", "NAN", "N/A", "NONE"):
        return ""
    has_pct = s.endswith("%")
    s_clean = s.rstrip("%").strip()
    try:
        num = float(s_clean)
        if has_pct or abs(num) > 1.0:
            return num / 100.0
        return num
    except ValueError:
        return ""


def index_to_suffix(idx: int) -> str:
    result = ""
    n = idx
    while n >= 0:
        result = chr((n % 26) + 65) + result
        n = (n // 26) - 1
    return result


def detect_suffix(filename: str, fallback_idx: int) -> str:
    match = re.search(r"[A-Za-z0-9]+([A-Z])(?:\s|_|\.)", filename)
    if match:
        return match.group(1).upper()
    match_end = re.search(r"([A-Z])$", filename.strip(), re.IGNORECASE)
    if match_end:
        return match_end.group(1).upper()
    return index_to_suffix(fallback_idx)


def ensure_unique_sheet_name(wb: Workbook, desired_name: str) -> str:
    name = desired_name[:31]
    if name not in wb.sheetnames:
        return name
    i = 1
    while True:
        suffix = f"_{i}"
        candidate = name[: 31 - len(suffix)] + suffix
        if candidate not in wb.sheetnames:
            return candidate
        i += 1


def get_real_dimensions(ws):
    scan_r = min(ws.max_row, 5000)
    scan_c = min(ws.max_column, 80)
    max_r = 1
    max_c = 1
    for r in range(1, scan_r + 1):
        for c in range(1, scan_c + 1):
            v = ws.cell(r, c).value
            if v is not None and str(v).strip() != "":
                if r > max_r:
                    max_r = r
                if c > max_c:
                    max_c = c
    for m in ws.merged_cells.ranges:
        if m.max_row <= 5000 and m.max_row > max_r:
            max_r = m.max_row
        if m.max_col <= 80 and m.max_col > max_c:
            max_c = m.max_col
    return max_r, max_c


# =====================================================================
# EKSTRAKSI & PENEMPATAN GAMBAR (BERDASARKAN RELASI XML ASLI)
# =====================================================================
def safe_image_bytes(img):
    if img is None:
        return None
    try:
        data_fn = getattr(img, "_data", None)
        if not callable(data_fn):
            return None
        data = data_fn()
        return bytes(data) if data else None
    except Exception:
        return None


def _resolve_zip_path(base_dir: str, target: str) -> str:
    parts = (base_dir + "/" + target).replace("\\", "/").split("/")
    out = []
    for p in parts:
        if not p or p == ".":
            continue
        if p == "..":
            if out:
                out.pop()
        else:
            out.append(p)
    return "/".join(out)


def extract_zip_images_by_sheet(raw_xlsx_bytes: bytes, wb) -> dict:
    """Membaca relasi XML asli per sheet sehingga sheet tanpa drawing (seperti SUMMARY) tetap kosong."""
    result = defaultdict(lambda: defaultdict(list))
    try:
        with zipfile.ZipFile(io.BytesIO(raw_xlsx_bytes), "r") as zf:
            names = set(zf.namelist())
            ns = {
                "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
                "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
            }
            wb_xml = "xl/workbook.xml"
            wb_rels_xml = "xl/_rels/workbook.xml.rels"
            if wb_xml not in names or wb_rels_xml not in names:
                return result

            wb_rels = ET.fromstring(zf.read(wb_rels_xml))
            wb_rid_to_target = {
                rel.attrib.get("Id"): rel.attrib.get("Target", "")
                for rel in wb_rels
            }

            wb_root = ET.fromstring(zf.read(wb_xml))
            for sheet_el in wb_root.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet"):
                s_name = sheet_el.attrib.get("name", "")
                s_rid = sheet_el.attrib.get(
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", ""
                )
                s_target = wb_rid_to_target.get(s_rid, "")
                if not s_target:
                    continue
                ws_path = _resolve_zip_path("xl", s_target)
                ws_dir, ws_file = ws_path.rsplit("/", 1)
                ws_rels_path = f"{ws_dir}/_rels/{ws_file}.rels"
                if ws_rels_path not in names:
                    continue

                ws_rels = ET.fromstring(zf.read(ws_rels_path))
                for rel in ws_rels:
                    if "drawing" not in (rel.attrib.get("Type") or ""):
                        continue
                    d_path = _resolve_zip_path(ws_dir, rel.attrib.get("Target", ""))
                    if d_path not in names:
                        continue
                    d_dir, d_file = d_path.rsplit("/", 1)
                    d_rels_path = f"{d_dir}/_rels/{d_file}.rels"
                    if d_rels_path not in names:
                        continue
                    d_rels = ET.fromstring(zf.read(d_rels_path))
                    img_rid_map = {
                        r_el.attrib.get("Id"): _resolve_zip_path(d_dir, r_el.attrib.get("Target", ""))
                        for r_el in d_rels
                        if "image" in (r_el.attrib.get("Type") or "")
                    }
                    d_root = ET.fromstring(zf.read(d_path))
                    for anchor in list(d_root.findall("xdr:twoCellAnchor", ns)) + list(
                        d_root.findall("xdr:oneCellAnchor", ns)
                    ):
                        frm = anchor.find("xdr:from", ns)
                        blip = anchor.find(".//a:blip", ns)
                        if frm is None or blip is None:
                            continue
                        r_el = frm.find("xdr:row", ns)
                        c_el = frm.find("xdr:col", ns)
                        embed = blip.attrib.get(
                            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", ""
                        )
                        media_path = img_rid_map.get(embed, "")
                        if r_el is not None and media_path in names:
                            row_n = int(r_el.text) + 1
                            col_n = (int(c_el.text) + 1) if c_el is not None else 1
                            result[s_name][row_n].append(
                                {
                                    "bytes": zf.read(media_path),
                                    "col": col_n,
                                    "width": 70,
                                    "height": 70,
                                }
                            )
    except Exception:
        pass
    return result


def place_image_inside_border(ws, row_num: int, col_letter: str, images: list, row_span: int = 1):
    """Hanya dipakai untuk sheet PIPL货运专用 dan hasil gabungannya agar gambar pas di tengah border."""
    if not images:
        return
    info = images[0] or {}
    img_bytes = info.get("bytes")
    if not img_bytes:
        return

    col_idx = column_index_from_string(col_letter)
    col_w_chars = ws.column_dimensions[col_letter].width or 16
    cell_w_px = max(col_w_chars * 7.2, 76)

    if row_span == 1:
        cur_h = ws.row_dimensions[row_num].height or 64
        if cur_h < 62:
            cur_h = 64
        ws.row_dimensions[row_num].height = cur_h
        total_h_pt = cur_h
    else:
        total_h_pt = sum((ws.row_dimensions[r].height or 54) for r in range(row_num, row_num + row_span))

    cell_h_px = max(total_h_pt * (96.0 / 72.0), 58)

    try:
        xl_img = XLImage(io.BytesIO(img_bytes))
        orig_w = float(xl_img.width or info.get("width") or 70)
        orig_h = float(xl_img.height or info.get("height") or 70)
        pad = 6.0
        scale = min((cell_w_px - pad) / orig_w, (cell_h_px - pad) / orig_h, 1.0)
        draw_w = max(orig_w * scale, 24.0)
        draw_h = max(orig_h * scale, 24.0)
        xl_img.width = draw_w
        xl_img.height = draw_h

        col_off = int(max((cell_w_px - draw_w) / 2.0, 1.0) * EMU_PER_PX)
        row_off = int(max((cell_h_px - draw_h) / 2.0, 1.0) * EMU_PER_PX)
        marker = AnchorMarker(col=col_idx - 1, colOff=col_off, row=row_num - 1, rowOff=row_off)
        xl_img.anchor = OneCellAnchor(
            _from=marker,
            ext=XDRPositiveSize2D(int(draw_w * EMU_PER_PX), int(draw_h * EMU_PER_PX)),
        )
        ws.add_image(xl_img)
    except Exception:
        try:
            xl_img = XLImage(io.BytesIO(img_bytes))
            xl_img.width = 68
            xl_img.height = 68
            ws.add_image(xl_img, f"{col_letter}{row_num}")
        except Exception:
            pass


def copy_image_verbatim(src_img, dst_ws):
    """Menyalin gambar persis mengikuti posisi, ukuran, dan anchor aslinya."""
    try:
        img_bytes = safe_image_bytes(src_img)
        if not img_bytes:
            return
        new_img = XLImage(io.BytesIO(img_bytes))
        if getattr(src_img, "width", None):
            new_img.width = src_img.width
        if getattr(src_img, "height", None):
            new_img.height = src_img.height
        if getattr(src_img, "anchor", None) is not None:
            new_img.anchor = copy.deepcopy(src_img.anchor)
        dst_ws.add_image(new_img)
    except Exception:
        pass


# =====================================================================
# PENYALINAN SHEET BAWAAN
# =====================================================================
def copy_conditional_formatting(src_ws, dst_ws):
    try:
        for cf in src_ws.conditional_formatting:
            sqref = str(cf.sqref)
            for r_obj in cf.rules:
                if isinstance(r_obj, Rule):
                    dst_ws.conditional_formatting.add(sqref, copy.deepcopy(r_obj))
    except Exception:
        pass


def copy_sheet_full(src_ws, dst_ws, sheet_img_map: dict, fit_pipl_border: bool = False):
    max_r, max_c = get_real_dimensions(src_ws)

    for r in range(1, max_r + 1):
        h = src_ws.row_dimensions[r].height
        if h:
            dst_ws.row_dimensions[r].height = h
        for c in range(1, max_c + 1):
            s_cell = src_ws.cell(r, c)
            d_cell = dst_ws.cell(r, c, value=s_cell.value)
            apply_cell_style(d_cell, snapshot_cell_style(s_cell), fallback_border=False, force_center_wrap=False)

    for col_letter, dim in src_ws.column_dimensions.items():
        if dim.width:
            dst_ws.column_dimensions[col_letter].width = dim.width

    for m_range in src_ws.merged_cells.ranges:
        if m_range.max_row <= max_r + 5:
            try:
                dst_ws.merge_cells(str(m_range))
            except Exception:
                pass

    copy_conditional_formatting(src_ws, dst_ws)

    if fit_pipl_border:
        for row_n, imgs in sheet_img_map.items():
            for info in imgs:
                col_l = get_column_letter(info.get("col", 3))
                place_image_inside_border(dst_ws, row_n, col_l, [info], row_span=1)
    else:
        src_images = getattr(src_ws, "_images", None) or []
        if src_images:
            for s_img in src_images:
                copy_image_verbatim(s_img, dst_ws)
        elif sheet_img_map:
            for row_n, imgs in sheet_img_map.items():
                for info in imgs:
                    img_bytes = info.get("bytes")
                    if not img_bytes:
                        continue
                    try:
                        xl_img = XLImage(io.BytesIO(img_bytes))
                        xl_img.width = info.get("width", 70)
                        xl_img.height = info.get("height", 70)
                        col_l = get_column_letter(info.get("col", 1))
                        dst_ws.add_image(xl_img, f"{col_l}{row_n}")
                    except Exception:
                        pass


def apply_template_layout(tpl_ws, dst_ws, max_cols: int):
    if tpl_ws is None:
        return
    for c in range(1, max_cols + 1):
        col_l = get_column_letter(c)
        w = tpl_ws.column_dimensions[col_l].width
        if w:
            dst_ws.column_dimensions[col_l].width = w
    for r in (1, 2):
        h = tpl_ws.row_dimensions[r].height
        if h:
            dst_ws.row_dimensions[r].height = h


# =====================================================================
# MASTERDATA ENSIKLOPEDIA SKU (READ-ONLY)
# =====================================================================
def load_masterdata_from_df(df: pd.DataFrame) -> dict:
    if df is None or df.empty:
        return {}
    cols = {str(c).strip().lower(): c for c in df.columns}

    def find_col(candidates):
        for cand in candidates:
            for k, orig in cols.items():
                if cand in k:
                    return orig
        return None

    c_sku = find_col(["sku"])
    c_short = find_col(["jenis barang", "short name", "simple name", "sort name"])
    c_mat = find_col(["detail material", "material"])
    c_bm = find_col(["bea masuk", "bm"])
    c_pph = find_col(["pph"])

    sku_map = {}
    if not c_sku:
        return sku_map

    for _, row in df.iterrows():
        raw_sku = row.get(c_sku, "")
        sku = "" if pd.isna(raw_sku) else str(raw_sku).strip().upper()
        if not sku or sku == "NAN":
            continue
        if sku not in sku_map:
            sku_map[sku] = {
                "shortName": "" if (not c_short or pd.isna(row.get(c_short))) else str(row.get(c_short, "")).strip(),
                "material": "" if (not c_mat or pd.isna(row.get(c_mat))) else str(row.get(c_mat, "")).strip(),
                "bm": parse_percent(row.get(c_bm)) if c_bm else "",
                "pph": parse_percent(row.get(c_pph)) if c_pph else "",
            }
    return sku_map


def read_masterdata_excel_smart(raw_bytes: bytes) -> pd.DataFrame:
    preview = pd.read_excel(io.BytesIO(raw_bytes), header=None, nrows=10)
    header_row = 0
    for idx, row in preview.iterrows():
        row_text = " ".join(str(v).lower() for v in row.values if v is not None)
        if "sku" in row_text and ("bm" in row_text or "pph" in row_text or "material" in row_text or "jenis" in row_text):
            header_row = idx
            break
    return pd.read_excel(io.BytesIO(raw_bytes), header=header_row)


def fetch_masterdata_google_sheets(url: str) -> pd.DataFrame:
    resp = requests.get(url, timeout=25)
    resp.raise_for_status()
    text = resp.text.lstrip()
    if text.startswith("<!DOCTYPE html") or text.startswith("<html"):
        raise ValueError("Google Sheets mengembalikan HTML. Gunakan 'Upload file Excel/CSV lokal'.")
    return pd.read_csv(io.BytesIO(resp.content))


# =====================================================================
# PARSING PIPL (DETEKSI DINAMIS SIMPLE NAME, TOTAL, SHIPPING)
# =====================================================================
def parse_pipl_container(ws, suffix: str, sheet_img_map: dict) -> dict:
    max_r, max_c = get_real_dimensions(ws)
    max_c = max(max_c, 30)
    header_vals = [
        [ws.cell(1, c).value for c in range(1, max_c + 1)],
        [ws.cell(2, c).value for c in range(1, max_c + 1)],
    ]
    header_styles = [
        [snapshot_cell_style(ws.cell(1, c)) for c in range(1, max_c + 1)],
        [snapshot_cell_style(ws.cell(2, c)) for c in range(1, max_c + 1)],
    ]
    header_heights = [
        ws.row_dimensions[1].height or 28,
        ws.row_dimensions[2].height or 28,
    ]
    col_widths = {}
    for c in range(1, max_c + 1):
        cl = get_column_letter(c)
        if ws.column_dimensions[cl].width:
            col_widths[cl] = ws.column_dimensions[cl].width

    simple_col_idx = -1
    for c in range(max_c):
        h1 = str(header_vals[0][c] or "").lower()
        h2 = str(header_vals[1][c] or "").lower()
        if "simple name" in h1 or "simple name" in h2:
            simple_col_idx = c
            break

    items = []
    shipping_lines = []
    totals = {"weight": 0.0, "volume": 0.0, "ctns": 0.0, "qty": 0.0, "rmb": 0.0}
    subtotal_seen = False

    for r in range(DATA_START_ROW, max_r + 1):
        vals = [ws.cell(r, c).value for c in range(1, max_c + 1)]
        styles = [snapshot_cell_style(ws.cell(r, c)) for c in range(1, max_c + 1)]
        row_h = ws.row_dimensions[r].height
        marks = str(vals[0] or "").strip()
        sku = str(vals[3] or "").strip().upper()
        joined = "\n".join(str(v or "").strip() for v in vals if str(v or "").strip()).strip()

        if re.search(r"(VESSEL\s*[:：]|CONTAINER NUMBER\s*[:：]|SEAL\s*[:：]|Shipping number)", joined, re.I):
            shipping_lines.append({"suffix": suffix, "text": joined, "row_height": row_h})
            continue

        qty_val = vals[17] if len(vals) > 17 else None
        wt_val = vals[10] if len(vals) > 10 else None
        is_sum_row = (
            (isinstance(qty_val, str) and qty_val.strip().upper().startswith("=SUM"))
            or (isinstance(wt_val, str) and wt_val.strip().upper().startswith("=SUM"))
        )
        if not marks and not sku and is_sum_row:
            subtotal_seen = True
            continue

        if not marks and not sku:
            continue

        w = to_num(vals[10] if len(vals) > 10 else 0)
        v = to_num(vals[14] if len(vals) > 14 else 0)
        c = to_num(vals[16] if len(vals) > 16 else 0)
        q = to_num(vals[17] if len(vals) > 17 else 0)
        p = to_num(vals[18] if len(vals) > 18 else 0)
        rmb = to_num(vals[19] if len(vals) > 19 else 0) or (q * p)
        if not subtotal_seen:
            totals["weight"] += w
            totals["volume"] += v
            totals["ctns"] += c
            totals["qty"] += q
            totals["rmb"] += rmb

        raw_simple = ""
        if 0 <= simple_col_idx < len(vals):
            raw_simple = str(vals[simple_col_idx] or "").strip()

        items.append(
            {
                "suffix": suffix,
                "orig_row": r,
                "sku": sku,
                "supplier_code": str(vals[4] or "").strip() if len(vals) > 4 else "",
                "raw_simple_name": raw_simple,
                "row": vals,
                "styles": styles,
                "row_height": row_h,
                "images": sheet_img_map.get(r, []),
            }
        )

    return {
        "suffix": suffix,
        "max_col": max_c,
        "col_widths": col_widths,
        "header_vals": header_vals,
        "header_styles": header_styles,
        "header_heights": header_heights,
        "items": items,
        "shipping_lines": shipping_lines,
        "totals": totals,
    }


def apply_header_verbatim_plus_extras(ws, ref_rec: dict, extra_headers: dict):
    max_c = max(ref_rec["max_col"], max(extra_headers.keys(), default=0))
    for c in range(1, max_c + 1):
        v1 = ref_rec["header_vals"][0][c - 1] if c - 1 < len(ref_rec["header_vals"][0]) else None
        v2 = ref_rec["header_vals"][1][c - 1] if c - 1 < len(ref_rec["header_vals"][1]) else None
        if c in extra_headers:
            v1, v2 = extra_headers[c]
        c1 = ws.cell(1, c, value=v1)
        c2 = ws.cell(2, c, value=v2)
        s1 = ref_rec["header_styles"][0][c - 1] if c - 1 < len(ref_rec["header_styles"][0]) else None
        s2 = ref_rec["header_styles"][1][c - 1] if c - 1 < len(ref_rec["header_styles"][1]) else None
        apply_cell_style(c1, s1, fallback_border=True, force_center_wrap=(c in extra_headers))
        apply_cell_style(c2, s2, fallback_border=True, force_center_wrap=(c in extra_headers))

    for cl, w in ref_rec["col_widths"].items():
        ws.column_dimensions[cl].width = w
    for c in extra_headers:
        cl = get_column_letter(c)
        if not ws.column_dimensions[cl].width:
            ws.column_dimensions[cl].width = 16

    ws.freeze_panes = "A3"
    ws.row_dimensions[1].height = ref_rec["header_heights"][0]
    ws.row_dimensions[2].height = ref_rec["header_heights"][1]


def write_shipping_blocks(ws, start_row: int, records: list, text_col: int, report_lbl_col: int, report_val_col: int):
    """Menulis blok VESSEL / SO / CONTAINER NUMBER / SEAL / Shipping number di kolom G (Chinese), tanpa border."""
    cur_r = start_row
    for rec in records:
        for line in rec["shipping_lines"]:
            txt = line["text"]
            if re.search(r"Shipping number", txt, re.I):
                parts = re.split(r"Shipping number\s*[:：]?\s*", txt, maxsplit=1, flags=re.I)
                lbl_c = ws.cell(cur_r, text_col - 1, value="Shipping number")
                val_c = ws.cell(cur_r, text_col, value=(parts[1].strip() if len(parts) > 1 else ""))
                lbl_c.font = Font(bold=True)
                val_c.font = Font(bold=True)
            else:
                cell = ws.cell(cur_r, text_col, value=txt)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                ws.cell(cur_r, report_lbl_col, value="报关").alignment = CENTER_WRAP
                ws.cell(cur_r, report_val_col, value=DEFAULT_REPORT_NO).alignment = CENTER_WRAP
            if line["row_height"]:
                ws.row_dimensions[cur_r].height = line["row_height"]
            cur_r += 1
        cur_r += 1


def apply_vertical_merge_by_group(
    ws,
    items: list,
    merge_cols: list,
    total_amt_col: int,
    qty_col: int,
    price_rmb_col: int,
    extra_qty_col: int = None,
    picture_cols: list = None,
):
    qty_l = get_column_letter(qty_col)
    price_l = get_column_letter(price_rmb_col)
    pic_cols_set = set(picture_cols or [])
    i = 0
    n = len(items)

    while i < n:
        curr = items[i]
        key = f"{curr['sku']}||{(curr['simple_name'] or '').upper()}||{curr['supplier_code']}"
        j = i
        while (
            j + 1 < n
            and key != "||||"
            and f"{items[j+1]['sku']}||{(items[j+1]['simple_name'] or '').upper()}||{items[j+1]['supplier_code']}" == key
        ):
            j += 1

        if j > i:
            r1 = DATA_START_ROW + i
            r2 = DATA_START_ROW + j
            span = r2 - r1 + 1
            if extra_qty_col:
                ws.cell(r1, extra_qty_col, value=f"=SUM({qty_l}{r1}:{qty_l}{r2})")
            ws.cell(r1, total_amt_col, value=f"={price_l}{r1}*SUM({qty_l}{r1}:{qty_l}{r2})")
            for col in merge_cols:
                try:
                    ws.merge_cells(start_row=r1, start_column=col, end_row=r2, end_column=col)
                    ws.cell(r1, col).alignment = CENTER_WRAP
                    if col in pic_cols_set:
                        place_image_inside_border(ws, r1, get_column_letter(col), curr["images"], row_span=span)
                except Exception:
                    pass
        i = j + 1


def collect_color_stats(ws, max_row=250, max_col=40):
    bg_set, fg_set = set(), set()
    for r in range(1, min(ws.max_row + 1, max_row)):
        for c in range(1, min(ws.max_column + 1, max_col)):
            cell = ws.cell(r, c)
            if cell.fill and cell.fill.fill_type:
                bg_set.add(f"{cell.fill.fill_type}:{color_signature(cell.fill.fgColor)}")
            if cell.font and cell.font.color:
                fg_set.add(color_signature(cell.font.color))
    return sorted(bg_set), sorted(fg_set)


# =====================================================================
# PROSES UTAMA
# =====================================================================
def process_simple_doc(container_entries: list, sku_map: dict, template_bytes: bytes = None):
    sku_map = sku_map or {}
    entries = [
        {"name": e["name"], "bytes": e["bytes"], "suffix": detect_suffix(e["name"], i)}
        for i, e in enumerate(container_entries)
    ]
    entries.sort(key=lambda x: x["suffix"])
    combined_suffix = "".join(e["suffix"] for e in entries)

    out_wb = Workbook()
    default_ws = out_wb.active

    tpl_rmb_ws = None
    tpl_simple_ws = None
    if template_bytes:
        try:
            tpl_wb = load_workbook(io.BytesIO(template_bytes), data_only=False)
            for s in tpl_wb.sheetnames:
                if s.upper().endswith("RMB SIMPLE"):
                    tpl_simple_ws = tpl_wb[s]
                elif s.upper().endswith("RMB"):
                    tpl_rmb_ws = tpl_wb[s]
        except Exception:
            pass

    records = []
    all_items = []
    src_bg, src_fg = set(), set()
    missing_skus = set()

    # 1. Pertahankan seluruh sheet bawaan + suffix (tidak diubah isinya)
    for entry in entries:
        raw = entry["bytes"]
        src_wb = load_workbook(io.BytesIO(raw), data_only=False)
        img_by_sheet = extract_zip_images_by_sheet(raw, src_wb)
        sfx = entry["suffix"]

        for s_name in src_wb.sheetnames:
            src_ws = src_wb[s_name]
            is_pipl = s_name.strip() == PIPL_SHEET_NAME
            base_title = "PI " if s_name.strip().lower() == "pi" else s_name.strip()
            dst_ws = out_wb.create_sheet(title=ensure_unique_sheet_name(out_wb, f"{base_title}{sfx}"))
            copy_sheet_full(src_ws, dst_ws, img_by_sheet.get(s_name, {}), fit_pipl_border=is_pipl)

            if is_pipl:
                bg_s, fg_s = collect_color_stats(src_ws)
                src_bg.update(bg_s)
                src_fg.update(fg_s)
                parsed = parse_pipl_container(src_ws, sfx, img_by_sheet.get(s_name, {}))
                records.append(parsed)
                all_items.extend(parsed["items"])

    if default_ws in out_wb.worksheets:
        out_wb.remove(default_ws)

    # 2. Enrich dari Ensiklopedia SKU (kosongkan jika tidak ditemukan, jangan fallback Mandarin)
    enriched = []
    for idx, it in enumerate(all_items):
        sku = it["sku"]
        master = sku_map.get(sku)
        if sku and not master:
            missing_skus.add(sku)
        simple_name = master["shortName"] if (master and master.get("shortName")) else ""
        enriched.append(
            {
                **it,
                "simple_name": simple_name,
                "material": master["material"] if master else "",
                "bm": master["bm"] if master else "",
                "pph": master["pph"] if master else "",
                "orig_order": idx,
            }
        )

    ref_rec = records[0]

    # 3. Sheet PIPL货运专用{SUFFIX}
    ws_comb = out_wb.create_sheet(title=ensure_unique_sheet_name(out_wb, f"{PIPL_SHEET_NAME}{combined_suffix}"))
    apply_header_verbatim_plus_extras(
        ws_comb,
        ref_rec,
        {
            27: ("", "Simple name"),
            28: ("", "Material"),
            29: ("", "BM"),
            30: ("", "PPH"),
        },
    )
    ws_comb.column_dimensions["C"].width = max(ws_comb.column_dimensions["C"].width or 0, 16)

    for i, it in enumerate(enriched):
        r = it["row"]
        rn = DATA_START_ROW + i
        if it["row_height"]:
            ws_comb.row_dimensions[rn].height = max(it["row_height"], 64 if it["images"] else it["row_height"])
        row_vals = list(r[:26]) + [it["simple_name"], it["material"], it["bm"], it["pph"]]
        row_vals[2] = ""
        row_vals[19] = f"=S{rn}*R{rn}"
        if not row_vals[25]:
            row_vals[25] = "FCL"
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_comb.cell(rn, c_idx, value=val)
            apply_cell_style(
                cell,
                it["styles"][c_idx - 1] if c_idx - 1 < len(it["styles"]) else None,
                fallback_border=True,
                force_center_wrap=(c_idx >= 27),
            )
        if isinstance(it["bm"], (int, float)):
            ws_comb.cell(rn, 29).number_format = "0.0%"
        if isinstance(it["pph"], (int, float)):
            ws_comb.cell(rn, 30).number_format = "0.0%"
        place_image_inside_border(ws_comb, rn, "C", it["images"], row_span=1)

    last_comb = DATA_START_ROW + len(enriched) - 1
    tot_r_comb = last_comb + 1
    ws_comb.cell(tot_r_comb, 6, value=f"TOTAL {combined_suffix}").font = Font(bold=True)
    for col_i in (11, 15, 17, 18, 20):
        cl = get_column_letter(col_i)
        c_cell = ws_comb.cell(tot_r_comb, col_i, value=f"=SUM({cl}{DATA_START_ROW}:{cl}{last_comb})")
        c_cell.font = Font(bold=True)
        c_cell.alignment = CENTER_WRAP
        c_cell.border = FALLBACK_BORDER
        c_cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_comb.cell(tot_r_comb, 6).fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_comb.cell(tot_r_comb, 6).border = FALLBACK_BORDER
    # Kolom G (7 / Chinese) untuk VESSEL & nilai Shipping number; kolom F (6) untuk label "Shipping number"
    write_shipping_blocks(ws_comb, tot_r_comb + 2, records, 7, 14, 15)

    # 4. Sheet PIPL货运专用{SUFFIX} RMB
    enriched_sorted = sorted(enriched, key=lambda x: ((x["simple_name"] or "").lower(), x["orig_order"]))
    ws_rmb = out_wb.create_sheet(title=ensure_unique_sheet_name(out_wb, f"{PIPL_SHEET_NAME}{combined_suffix} RMB"))
    apply_header_verbatim_plus_extras(
        ws_rmb,
        ref_rec,
        {
            10: ("", "Material"),
            22: ("", "Price RMB"),
            23: ("", "Total Amount RMB"),
            24: ("", "Marks&No"),
            30: ("图片", "Picture"),
            31: ("产品编号", "Supplier code"),
            32: ("", "Simple name"),
            33: ("", "BM"),
            34: ("", "PPH"),
        },
    )
    apply_template_layout(tpl_rmb_ws, ws_rmb, 34)
    ws_rmb.column_dimensions["C"].width = max(ws_rmb.column_dimensions["C"].width or 0, 16)
    ws_rmb.column_dimensions["AD"].width = max(ws_rmb.column_dimensions["AD"].width or 0, 16)

    style_map_rmb = [
        0, 1, 2, 3, 4, 5, 6, 7, 8, 8,
        9, 10, 11, 12, 13, 14, 15, 16, 17, 18,
        19, 18, 19, 0,
        20, 21, 22, 23, 24, 2, 4,
        27, 27, 27,
    ]
    added_cols_rmb = {10, 22, 23, 24, 30, 31, 32, 33, 34}
    for i, it in enumerate(enriched_sorted):
        r = it["row"]
        rn = DATA_START_ROW + i
        if it["row_height"]:
            ws_rmb.row_dimensions[rn].height = max(it["row_height"], 64 if it["images"] else it["row_height"])
        row_vals = [
            r[0], r[1], "", r[3], r[4], it["simple_name"], r[6], r[7], r[8], it["material"],
            r[9], f"=K{rn}*R{rn}", r[11], r[12], r[13], f"=O{rn}*N{rn}*M{rn}*R{rn}*0.000001",
            r[15], r[16], f"=R{rn}*Q{rn}", r[18], f"=T{rn}*S{rn}",
            f"=ROUND(T{rn}*47.5%,2)", f"=V{rn}*S{rn}",
            f'=CONCATENATE("{MARKS_PREFIX}",A{rn}," BOX NO ",B{rn})',
            r[20], r[21], r[22], r[23], r[24], "", r[4],
            it["simple_name"], it["bm"], it["pph"],
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_rmb.cell(rn, c_idx, value=val)
            si = style_map_rmb[c_idx - 1]
            apply_cell_style(
                cell,
                it["styles"][si] if si < len(it["styles"]) else None,
                fallback_border=True,
                force_center_wrap=(c_idx in added_cols_rmb),
            )
        if isinstance(it["bm"], (int, float)):
            ws_rmb.cell(rn, 33).number_format = "0.0%"
        if isinstance(it["pph"], (int, float)):
            ws_rmb.cell(rn, 34).number_format = "0.0%"
        place_image_inside_border(ws_rmb, rn, "C", it["images"], row_span=1)
        place_image_inside_border(ws_rmb, rn, "AD", it["images"], row_span=1)

    apply_vertical_merge_by_group(
        ws_rmb,
        enriched_sorted,
        [3, 4, 5, 6, 7, 8, 9, 22, 23, 30],
        23,
        19,
        22,
        picture_cols=[3, 30],
    )
    last_rmb = DATA_START_ROW + len(enriched_sorted) - 1
    tot_r_rmb = last_rmb + 1
    ws_rmb.cell(tot_r_rmb, 6, value=f"TOTAL {combined_suffix}").font = Font(bold=True)
    for col_i in (12, 16, 18, 19, 21, 23):
        cl = get_column_letter(col_i)
        c_cell = ws_rmb.cell(tot_r_rmb, col_i, value=f"=SUM({cl}{DATA_START_ROW}:{cl}{last_rmb})")
        c_cell.font = Font(bold=True)
        c_cell.alignment = CENTER_WRAP
        c_cell.border = FALLBACK_BORDER
        c_cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_rmb.cell(tot_r_rmb, 6).fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_rmb.cell(tot_r_rmb, 6).border = FALLBACK_BORDER
    write_shipping_blocks(ws_rmb, tot_r_rmb + 2, records, 7, 15, 16)

    # 5. Sheet PIPL货运专用{SUFFIX} RMB SIMPLE
    ws_simple = out_wb.create_sheet(
        title=ensure_unique_sheet_name(out_wb, f"{PIPL_SHEET_NAME}{combined_suffix} RMB SIMPLE")
    )
    apply_header_verbatim_plus_extras(
        ws_simple,
        ref_rec,
        {
            10: ("", "Material"),
            11: ("", "HS Code"),
            21: ("", "Total Qty"),
            22: ("", "Real Price"),
            25: ("", "Price RMB"),
            26: ("", "Total Amount RMB"),
            27: ("", "Marks&No"),
            33: ("图片", "Picture"),
            34: ("产品编号", "Supplier code"),
            35: ("", "BM"),
            36: ("", "PPH"),
        },
    )
    apply_template_layout(tpl_simple_ws, ws_simple, 36)
    ws_simple.column_dimensions["C"].width = max(ws_simple.column_dimensions["C"].width or 0, 16)
    ws_simple.column_dimensions["AG"].width = max(ws_simple.column_dimensions["AG"].width or 0, 16)

    style_map_simple = [
        0, 1, 2, 3, 4, 5, 6, 7, 8, 8, 8,
        9, 10, 11, 12, 13, 14, 15, 16, 17,
        17, 18, 18, 19, 18, 19, 0,
        20, 21, 22, 23, 24, 2, 4,
        27, 27,
    ]
    added_cols_simple = {10, 11, 21, 22, 25, 26, 27, 33, 34, 35, 36}
    for i, it in enumerate(enriched_sorted):
        r = it["row"]
        rn = DATA_START_ROW + i
        if it["row_height"]:
            ws_simple.row_dimensions[rn].height = max(it["row_height"], 64 if it["images"] else it["row_height"])
        row_vals = [
            r[0], r[1], "", r[3], r[4], it["simple_name"], r[6], r[7], r[8], it["material"], "",
            r[9], f"=L{rn}*S{rn}", r[11], r[12], r[13], f"=P{rn}*O{rn}*N{rn}*S{rn}*0.000001",
            r[15], r[16], f"=S{rn}*R{rn}",
            f"=T{rn}", f"=W{rn}", r[18], f"=W{rn}*T{rn}",
            f"=ROUND(V{rn}*0.475,2)", f"=Y{rn}*T{rn}",
            f'=CONCATENATE("{MARKS_PREFIX}",A{rn}," BOX NO ",B{rn})',
            r[20], r[21], r[22], r[23], r[24], "", r[4],
            it["bm"], it["pph"],
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_simple.cell(rn, c_idx, value=val)
            si = style_map_simple[c_idx - 1]
            apply_cell_style(
                cell,
                it["styles"][si] if si < len(it["styles"]) else None,
                fallback_border=True,
                force_center_wrap=(c_idx in added_cols_simple),
            )
        if isinstance(it["bm"], (int, float)):
            ws_simple.cell(rn, 35).number_format = "0.0%"
        if isinstance(it["pph"], (int, float)):
            ws_simple.cell(rn, 36).number_format = "0.0%"
        place_image_inside_border(ws_simple, rn, "C", it["images"], row_span=1)
        place_image_inside_border(ws_simple, rn, "AG", it["images"], row_span=1)

    apply_vertical_merge_by_group(
        ws_simple,
        enriched_sorted,
        [3, 4, 5, 6, 7, 8, 9, 11, 21, 25, 26, 33],
        26,
        20,
        25,
        extra_qty_col=21,
        picture_cols=[3, 33],
    )

    last_smp = DATA_START_ROW + len(enriched_sorted) - 1
    tot_r_smp = last_smp + 1
    ws_simple.cell(tot_r_smp, 6, value=f"TOTAL {combined_suffix}").font = Font(bold=True)
    for col_i in (13, 17, 19, 20, 21, 24, 26):
        cl = get_column_letter(col_i)
        c_cell = ws_simple.cell(tot_r_smp, col_i, value=f"=SUM({cl}{DATA_START_ROW}:{cl}{last_smp})")
        c_cell.font = Font(bold=True)
        c_cell.alignment = CENTER_WRAP
        c_cell.border = FALLBACK_BORDER
        c_cell.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_simple.cell(tot_r_smp, 22, value=PRICE_RMB_MULTIPLIER).font = Font(bold=True)
    ws_simple.cell(tot_r_smp, 25, value="RMB").font = Font(bold=True)
    ws_simple.cell(tot_r_smp, 6).fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    ws_simple.cell(tot_r_smp, 6).border = FALLBACK_BORDER

    # Blok FREIGHT, INSURANCE, NILAI FOB, SUMIF tarif, ESTIMASI PIB
    r_f = tot_r_smp + 1
    r_i = tot_r_smp + 2
    r_fob = tot_r_smp + 3
    r_rate = tot_r_smp + 4
    r_pib = tot_r_smp + 5

    ws_simple.cell(r_f, 24, value=DEFAULT_FREIGHT)
    ws_simple.cell(r_f, 25, value="FREIGHT")
    ws_simple.cell(r_f, 26, value=f"=X{r_f}*W{r_pib}")
    ws_simple.cell(r_f, 27, value=0.025)
    ws_simple.cell(r_f, 28, value=f"=SUMIF(AJ:AJ,AA{r_f},Z:Z)")

    ws_simple.cell(r_i, 24, value=f"=SUM(Z{tot_r_smp},X{r_f})*0.2/100")
    ws_simple.cell(r_i, 25, value="INSURANCE")
    ws_simple.cell(r_i, 26, value=f"=X{r_i}*W{r_pib}")
    ws_simple.cell(r_i, 27, value=0.05)
    ws_simple.cell(r_i, 28, value=f"=SUMIF(AI:AI,AA{r_i},Z:Z)")

    ws_simple.cell(r_fob, 24, value=f"=SUM(Z{tot_r_smp},X{r_f}:X{r_i})")
    ws_simple.cell(r_fob, 25, value="NILAI FOB")
    ws_simple.cell(r_fob, 26, value=f"=X{r_fob}*W{r_pib}")
    ws_simple.cell(r_fob, 27, value=0.075)
    ws_simple.cell(r_fob, 28, value=f"=SUMIF(AJ:AJ,AA{r_fob},Z:Z)")

    ws_simple.cell(r_rate, 27, value=0.1)
    ws_simple.cell(r_rate, 28, value=f"=SUMIF(AJ:AJ,AA{r_rate},Z:Z)")

    for r_pct in (r_f, r_i, r_fob, r_rate):
        ws_simple.cell(r_pct, 27).number_format = "0.0%"

    ws_simple.cell(r_pib, 23, value=DEFAULT_KURS)
    ws_simple.cell(
        r_pib,
        24,
        value=f"=(X{r_fob}*11%)+(AA{r_f}*AB{r_f})+(AA{r_i}*AB{r_i})+(AA{r_fob}*AB{r_fob})+(AA{r_rate}*AB{r_rate})",
    )
    ws_simple.cell(r_pib, 25, value="ESTIMASI PIB").font = Font(bold=True)
    ws_simple.cell(r_pib, 26, value=f"=X{r_pib}*W{r_pib}").font = Font(bold=True)

    write_shipping_blocks(ws_simple, r_pib + 2, records, 7, 16, 17)

    # 6. Log Validasi
    tot_w = sum(rec["totals"]["weight"] for rec in records)
    tot_v = sum(rec["totals"]["volume"] for rec in records)
    tot_c = sum(rec["totals"]["ctns"] for rec in records)
    tot_q = sum(rec["totals"]["qty"] for rec in records)
    tot_r = sum(rec["totals"]["rmb"] for rec in records)
    missing_list = sorted(missing_skus)

    comb_bg, _ = collect_color_stats(ws_comb)
    rmb_bg, _ = collect_color_stats(ws_rmb)
    simple_bg, _ = collect_color_stats(ws_simple)

    ws_log = out_wb.create_sheet(title="_VALIDASI_LOG")
    log_rows = [
        ("Parameter Validasi", "Hasil"),
        ("Waktu Eksekusi", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Container Diproses", combined_suffix),
        ("Jumlah Container", len(records)),
        ("Total Baris Item", len(enriched)),
        ("Total Weight", round(tot_w, 4)),
        ("Total Volume", round(tot_v, 6)),
        ("Total Ctns", round(tot_c, 2)),
        ("Total Qty", round(tot_q, 2)),
        ("TOTAL RMB", round(tot_r, 2)),
        ("Variasi Warna BG Sumber", len(src_bg)),
        ("Variasi Warna BG Gabungan", len(comb_bg)),
        ("Variasi Warna BG RMB", len(rmb_bg)),
        ("Variasi Warna BG RMB SIMPLE", len(simple_bg)),
        ("SKU Tidak Ditemukan (Jumlah)", len(missing_list)),
        ("Daftar SKU Tidak Ditemukan", ", ".join(missing_list) if missing_list else "Lengkap"),
    ]
    for r_idx, (k, v) in enumerate(log_rows, start=1):
        ws_log.cell(r_idx, 1, value=k).font = Font(bold=(r_idx == 1))
        ws_log.cell(r_idx, 2, value=v).font = Font(bold=(r_idx == 1))
    ws_log.column_dimensions["A"].width = 34
    ws_log.column_dimensions["B"].width = 65

    out_io = io.BytesIO()
    out_wb.save(out_io)
    out_io.seek(0)
    return out_io, {
        "combined_suffix": combined_suffix,
        "total_rows": len(enriched),
        "total_weight": round(tot_w, 4),
        "total_volume": round(tot_v, 6),
        "total_ctns": round(tot_c, 2),
        "total_qty": round(tot_q, 2),
        "total_rmb": round(tot_r, 2),
        "missing_skus": missing_list,
        "src_bg": len(src_bg),
        "comb_bg": len(comb_bg),
        "rmb_bg": len(rmb_bg),
        "simple_bg": len(simple_bg),
    }


# =====================================================================
# UI STREAMLIT
# =====================================================================
st.set_page_config(page_title="Simple Doc Automation (Python)", page_icon="📦", layout="wide")
st.title("📦 Simple Doc Automation Generator (Python)")

with st.sidebar:
    st.header("⚙️ Masterdata Ensiklopedia SKU")
    master_mode = st.radio("Sumber Masterdata:", ["Otomatis dari Google Sheets", "Upload file Excel/CSV lokal"])
    master_file = None
    if master_mode == "Otomatis dari Google Sheets":
        master_gs_input = st.text_input("URL / ID Google Sheets Ensiklopedia:", value=DEFAULT_MASTERDATA_CSV_URL)
    else:
        master_file = st.file_uploader("Upload Ensiklopedia SKU (.xlsx / .csv)", type=["xlsx", "csv"])

    st.divider()
    st.header("📐 Template SIMPLE DOC")
    tpl_mode = st.radio("Sumber Template:", ["Tanpa Template (Default)", "URL / ID Google Sheets", "Upload .xlsx lokal"])
    tpl_gs_url = ""
    tpl_file = None
    if tpl_mode == "URL / ID Google Sheets":
        tpl_gs_url = st.text_input("URL / ID Google Sheets Template:", placeholder="https://docs.google.com/spreadsheets/d/...")
    elif tpl_mode == "Upload .xlsx lokal":
        tpl_file = st.file_uploader("Upload SIMPLE DOC.xlsx", type=["xlsx"])

source_mode = st.radio(
    "Sumber File Container:",
    ["Upload file .xlsx lokal", "Google Sheets (URL / ID per Container)"],
    horizontal=True,
)
uploaded_containers, gs_containers_text = [], ""
if source_mode == "Upload file .xlsx lokal":
    uploaded_containers = st.file_uploader("Pilih file container (.xlsx)", type=["xlsx"], accept_multiple_files=True)
else:
    gs_containers_text = st.text_area(
        "1 URL/ID per baris (opsional: Nama_A | URL)",
        height=120,
        placeholder="MAHEERA344A | https://docs.google.com/spreadsheets/d/...\nMAHEERA344B | https://docs.google.com/spreadsheets/d/...",
    )

bl_output_name = st.text_input("Nama File Output (tanpa .xlsx):", value="SIMPLE_DOC_OUTPUT")
can_run = bool(uploaded_containers) if source_mode == "Upload file .xlsx lokal" else bool(gs_containers_text.strip())

if st.button("🚀 Generate Simple Doc", type="primary", disabled=not can_run):
    with st.spinner("Memproses data, warna, gambar, BM/PPH, rumus, TOTAL, PIB, dan shipping..."):
        try:
            if master_mode == "Otomatis dari Google Sheets":
                df_master = fetch_masterdata_google_sheets(build_google_sheet_csv_url(master_gs_input))
            else:
                if master_file is None:
                    st.error("Upload file masterdata terlebih dahulu.")
                    st.stop()
                raw_m = master_file.getvalue()
                df_master = (
                    pd.read_csv(io.BytesIO(raw_m))
                    if master_file.name.lower().endswith(".csv")
                    else read_masterdata_excel_smart(raw_m)
                )
            sku_map = load_masterdata_from_df(df_master)

            tpl_bytes = None
            if tpl_mode == "URL / ID Google Sheets":
                tpl_bytes = download_google_sheet_as_xlsx_bytes(tpl_gs_url, "Template SIMPLE DOC")
            elif tpl_mode == "Upload .xlsx lokal" and tpl_file is not None:
                tpl_bytes = tpl_file.getvalue()

            if source_mode == "Upload file .xlsx lokal":
                entries = [{"name": uf.name, "bytes": uf.getvalue()} for uf in uploaded_containers]
            else:
                entries = []
                for idx, ln in enumerate([l.strip() for l in gs_containers_text.splitlines() if l.strip()]):
                    if "|" in ln:
                        n_part, u_part = [p.strip() for p in ln.split("|", 1)]
                    else:
                        n_part, u_part = f"CONTAINER_{index_to_suffix(idx)}", ln
                    entries.append({"name": n_part, "bytes": download_google_sheet_as_xlsx_bytes(u_part, n_part)})

            result_io, summary = process_simple_doc(entries, sku_map, template_bytes=tpl_bytes)

            st.success(f"Selesai! Container: **{summary['combined_suffix']}**")
            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("Total Weight", f"{summary['total_weight']:,.2f}")
            c2.metric("Total Volume", f"{summary['total_volume']:,.2f}")
            c3.metric("Total Ctns", f"{summary['total_ctns']:,.0f}")
            c4.metric("Total Qty", f"{summary['total_qty']:,.0f}")
            c5.metric("TOTAL RMB", f"{summary['total_rmb']:,.2f}")

            st.caption(
                f"Variasi Warna BG — Sumber: {summary['src_bg']} | Gabungan: {summary['comb_bg']} | "
                f"RMB: {summary['rmb_bg']} | RMB SIMPLE: {summary['simple_bg']}"
            )

            out_name = f"{bl_output_name.strip() or 'SIMPLE_DOC_OUTPUT'}_{summary['combined_suffix']}.xlsx"
            st.download_button(
                f"⬇️ Download {out_name}",
                data=result_io,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
        except Exception as e:
            st.error(f"Terjadi kesalahan: {e}")
            st.code(traceback.format_exc())