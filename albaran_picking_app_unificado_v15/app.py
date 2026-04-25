import ast
import csv
import io
import json
import math
import os
import re
import tempfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import fitz
import pandas as pd
import streamlit as st
from PIL import Image as PILImage, ImageOps
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.worksheet.pagebreak import Break
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

APP_TITLE = "Picking Alpinaluz - Odoo PDF + Sendcloud CSV"
DEFAULT_IMG_DIR = str(Path.home() / "Downloads" / "imagenes_picking")
IMAGE_EXTS = [".jpg", ".jpeg", ".png", ".webp"]

st.set_page_config(page_title=APP_TITLE, layout="wide")

if "pdf_files" not in st.session_state:
    st.session_state.pdf_files = []
if "csv_files" not in st.session_state:
    st.session_state.csv_files = []
if "last_result" not in st.session_state:
    st.session_state.last_result = None

def is_valid_sku(code: str) -> bool:
    code = str(code or "").strip()
    if not code or code.lower() in ["nan", "none", "null"]:
        return False
    return bool(re.search(r"[A-Za-z]", code)) and bool(re.search(r"\d", code))

def normalize_qty(q):
    if q is None:
        return 1
    s = str(q).strip().replace(" ", "")
    if not s:
        return 1
    s = s.replace(".", "").replace(",", ".") if re.search(r"\d,\d", s) else s
    try:
        return int(round(float(s)))
    except Exception:
        return 1

def family_from_ref(ref: str) -> str:
    ref = str(ref or "").strip().upper()
    clean = re.sub(r"\s+", "", ref)
    if re.fullmatch(r"\d{8,14}", clean):
        return "CDISCOUNT/EAN13"
    if re.fullmatch(r"\d+", clean):
        return "OTROS"
    known = ["WL", "CL", "LT", "RL", "W", "C", "F", "T", "L"]
    for k in known:
        if clean.startswith(k):
            return k
    if "-" not in clean and re.match(r"[A-Z]{3,}.*\d", clean):
        return "CDISCOUNT"
    m = re.match(r"([A-Z]+)", clean)
    if m:
        return m.group(1)
    return "OTROS"

def extract_order_from_text(text: str):
    patterns = [
        r"(?:Orden|Commande|Pedido|Ordine)\s*:?\s*([A-Z]?\d{4,})",
        r"(?:Order)\s*:?\s*([A-Z]?\d{4,})",
    ]
    clean = re.sub(r"\s+", " ", text or "")
    for p in patterns:
        m = re.search(p, clean, flags=re.I)
        if m:
            return m.group(1).strip()
    return ""

def extract_out_from_filename(filename: str):
    m = re.search(r"WH[_ -]?OUT[_ -]?(\d+)", filename or "", flags=re.I)
    if m:
        return f"WH_OUT_{m.group(1)}"
    return ""

def clean_pdf_lines(text: str):
    lines = []
    for raw in (text or "").splitlines():
        line = re.sub(r"\s+", " ", raw).strip()
        if line:
            lines.append(line)
    return lines

def parse_odoo_pdf_bytes(file_name: str, file_bytes: bytes):
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    text = "\n".join(page.get_text("text") for page in doc)
    lines = clean_pdf_lines(text)
    order = extract_order_from_text(text)
    out_ref = extract_out_from_filename(file_name)
    rows = []

    sku_positions = []
    for i, line in enumerate(lines):
        if re.search(r"\[[A-Za-z0-9][A-Za-z0-9._/\-]+\]", line):
            if re.search(r"\d+\s*%|descuento|sconto|réduction|discount", line, flags=re.I):
                continue
            sku_positions.append(i)

    for pos_i, line_idx in enumerate(sku_positions):
        line = lines[line_idx]
        sku_match = re.search(r"\[([^\]]+)\]", line)
        if not sku_match:
            continue
        sku = sku_match.group(1).strip()
        if not sku:
            continue
        end_idx = sku_positions[pos_i + 1] if pos_i + 1 < len(sku_positions) else min(len(lines), line_idx + 12)
        block = " ".join(lines[line_idx:end_idx])
        if re.search(r"\d+\s*%|descuento|sconto|réduction|discount", block, flags=re.I) and not sku:
            continue
        qty = None
        qty_patterns = [
            r"(\d+(?:[,.]\d+)?)\s*(?:Unidades|Unidade\(s\)|Unidades|Unità|Unité\(s\)|Units?|Ud\.?|u\.)\b",
            r"\b(\d+[,.]\d{2})\b",
        ]
        for pat in qty_patterns:
            ms = re.findall(pat, block, flags=re.I)
            if ms:
                qty = normalize_qty(ms[0])
                break
        if qty is None:
            qty = 1
        desc = re.sub(r"^.*?\]", "", block).strip()
        desc = re.sub(r"\d+(?:[,.]\d+)?\s*(?:Unidades|Unidade\(s\)|Unità|Unité\(s\)|Units?|Ud\.?)", "", desc, flags=re.I).strip()
        rows.append({
            "fuente": "ODOO PDF",
            "archivo": file_name,
            "pedido": order,
            "documento": out_ref,
            "referencia": sku,
            "cantidad": qty,
            "descripcion": desc[:220],
            "familia": family_from_ref(sku),
        })
    status = "OK" if rows else "SIN LÍNEAS"
    return rows, {"fuente": "ODOO PDF", "archivo": file_name, "pedido": order, "documento": out_ref, "lineas": len(rows), "unidades": sum(r["cantidad"] for r in rows), "estado": status}

def parse_parcel_items(raw_text):
    raw = str(raw_text or "").strip()
    if not raw or raw.lower() in ["nan", "none"]:
        return []
    candidates = []
    candidates.append(raw)
    if raw.startswith("b'") or raw.startswith('b"'):
        try:
            b = ast.literal_eval(raw)
            if isinstance(b, (bytes, bytearray)):
                candidates.append(b.decode("utf-8", errors="ignore"))
            else:
                candidates.append(str(b))
        except Exception:
            pass
    try:
        candidates.append(bytes(raw.strip("b").strip("'").strip('"'), "utf-8").decode("unicode_escape"))
    except Exception:
        pass
    for cand in candidates:
        try:
            data = json.loads(cand)
            return data if isinstance(data, list) else []
        except Exception:
            continue
    return []

def read_csv_robust(file_bytes: bytes):
    text = file_bytes.decode("utf-8-sig", errors="replace")
    try:
        sample = text[:4096]
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        sep = dialect.delimiter
    except Exception:
        sep = ","
    return pd.read_csv(io.StringIO(text), sep=sep, dtype=str, keep_default_na=False)

def parse_sendcloud_csv_bytes(file_name: str, file_bytes: bytes):
    df = read_csv_robust(file_bytes)
    col_map = {c.lower().strip(): c for c in df.columns}
    parcel_col = col_map.get("parcel items")
    order_col = col_map.get("order number")
    tracking_col = col_map.get("tracking number")
    if not parcel_col:
        return [], {"fuente": "SENDCLOUD CSV", "archivo": file_name, "pedido": "", "documento": "CSV", "lineas": 0, "unidades": 0, "estado": "ERROR: falta columna parcel items"}
    rows = []
    for idx, row in df.iterrows():
        order_no = str(row.get(order_col, "")).strip() if order_col else ""
        tracking = str(row.get(tracking_col, "")).strip() if tracking_col else ""
        items = parse_parcel_items(row.get(parcel_col, ""))
        for item in items:
            props = item.get("properties", {}) if isinstance(item, dict) else {}
            offer_sku = props.get("offer_sku", "") if isinstance(props, dict) else ""
            sku = item.get("sku", "") if isinstance(item, dict) else ""
            final_sku = offer_sku if is_valid_sku(offer_sku) else (sku if is_valid_sku(sku) else (offer_sku or sku))
            final_sku = str(final_sku or "").strip()
            if not final_sku:
                continue
            qty = normalize_qty(item.get("quantity", 1))
            rows.append({
                "fuente": "SENDCLOUD CSV",
                "archivo": file_name,
                "pedido": order_no,
                "documento": tracking or "CSV",
                "referencia": final_sku,
                "cantidad": qty,
                "descripcion": str(item.get("description", ""))[:220],
                "familia": family_from_ref(final_sku),
            })
    orders = len(set(r["pedido"] for r in rows if r["pedido"]))
    status = "OK" if rows else "SIN LÍNEAS"
    return rows, {"fuente": "SENDCLOUD CSV", "archivo": file_name, "pedido": f"{orders} pedidos" if orders else "", "documento": "CSV", "lineas": len(rows), "unidades": sum(r["cantidad"] for r in rows), "estado": status}

def find_image_path(ref: str, img_dir: str):
    if not img_dir:
        return None
    base = Path(os.path.expanduser(img_dir))
    if not base.exists():
        return None
    candidates = []
    for ext in IMAGE_EXTS:
        candidates.append(base / f"{ref}{ext}")
        candidates.append(base / f"{ref.upper()}{ext}")
        candidates.append(base / f"{ref.lower()}{ext}")
    for c in candidates:
        if c.exists():
            return str(c)
    try:
        ref_l = ref.lower()
        for p in base.iterdir():
            if p.is_file() and p.suffix.lower() in IMAGE_EXTS and p.stem.lower() == ref_l:
                return str(p)
    except Exception:
        pass
    return None

def prepare_xl_image(src_path, canvas_w_px=72, canvas_h_px=72, product_px=64):
    img = PILImage.open(src_path).convert("RGB")
    img = ImageOps.contain(img, (product_px, product_px))
    canvas_w_px = max(12, int(canvas_w_px))
    canvas_h_px = max(12, int(canvas_h_px))
    canvas = PILImage.new("RGB", (canvas_w_px, canvas_h_px), "white")
    canvas.paste(img, ((canvas_w_px - img.width) // 2, (canvas_h_px - img.height) // 2))
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
    canvas.save(tmp.name, "PNG")
    return tmp.name

def alternating_fill(row_idx):
    return PatternFill("solid", fgColor="F8FAFC" if row_idx % 2 == 0 else "FFFFFF")


def px_to_emu(px: int) -> int:
    return int(px * 9525)

def col_width_to_px(width: float) -> int:
    # Aproximación Excel: suficiente para centrar miniaturas dentro de la celda.
    return int(width * 7 + 5)

def points_to_px(points: float) -> int:
    return int(points * 96 / 72)

def add_centered_image(ws, img_path, row, col, product_px, tmp_images):
    col_letter = get_column_letter(col)
    cell_w_px = max(18, col_width_to_px(ws.column_dimensions[col_letter].width or 12) - 4)
    cell_h_px = max(18, points_to_px(ws.row_dimensions[row].height or 24) - 4)
    product_px = min(int(product_px), cell_w_px, cell_h_px)
    tmp_path = prepare_xl_image(img_path, cell_w_px, cell_h_px, product_px)
    tmp_images.append(tmp_path)
    xl_img = XLImage(tmp_path)
    xl_img.width = cell_w_px
    xl_img.height = cell_h_px
    marker = AnchorMarker(col=col - 1, colOff=px_to_emu(2), row=row - 1, rowOff=px_to_emu(2))
    xl_img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(px_to_emu(cell_w_px), px_to_emu(cell_h_px)))
    ws.add_image(xl_img)

def ordered_items_for_picking(picking_df):
    if picking_df.empty:
        return []
    tmp = picking_df.copy()
    # Orden inteligente: primero familia/zona, luego referencia.
    tmp = tmp.sort_values(["familia", "referencia"]).reset_index(drop=True)
    return [{"type": "item", **r.to_dict()} for _, r in tmp.iterrows()]

def group_rows_for_picking(picking_df):
    if picking_df.empty:
        return []
    ordered = []
    for fam in sorted(picking_df["familia"].unique()):
        sub = picking_df[picking_df["familia"] == fam].sort_values("referencia")
        ordered.append({"type": "family", "familia": fam})
        for _, r in sub.iterrows():
            ordered.append({"type": "item", **r.to_dict()})
    return ordered

def split_for_columns(grouped_rows, max_refs_per_page=34):
    items_count = sum(1 for r in grouped_rows if r["type"] == "item")
    if items_count <= 18:
        return [[grouped_rows], []], 1
    families = []
    cur = []
    for r in grouped_rows:
        if r["type"] == "family":
            if cur:
                families.append(cur)
            cur = [r]
        else:
            cur.append(r)
    if cur:
        families.append(cur)
    left, right = [], []
    lc = rc = 0
    for fam_block in families:
        c = sum(1 for r in fam_block if r["type"] == "item")
        if lc <= rc:
            left.extend(fam_block); lc += c
        else:
            right.extend(fam_block); rc += c
    return [[left, right], []], 2

def write_title(ws, title, summary, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(1, 1, title).font = Font(size=18, bold=True)
    ws.cell(2, 1, summary).font = Font(size=11, bold=True, color="475569")
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(2, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 20

def style_cell(cell, fill=None, bold=False, size=11, center=False):
    cell.font = Font(size=size, bold=bold)
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center", wrap_text=True)
    if fill:
        cell.fill = fill
    cell.border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"), top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

def write_block(ws, start_col, start_row, rows, img_dir, row_height, img_px, show_sin_imagen=True):
    headers = ["REFERENCIA", "IMAGEN", "CANT.", "COGIDO"]
    header_fill = PatternFill("solid", fgColor="E2E8F0")
    family_fill = PatternFill("solid", fgColor="DBEAFE")
    for j, h in enumerate(headers):
        c = ws.cell(start_row, start_col + j, h)
        c.font = Font(size=10, bold=True)
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(bottom=Side(style="thin", color="94A3B8"))
    row = start_row + 1
    tmp_images = []
    for entry in rows:
        if entry["type"] == "family":
            ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=start_col + 3)
            c = ws.cell(row, start_col, f"FAMILIA {entry['familia']}")
            c.font = Font(size=10, bold=True, color="1E3A8A")
            c.fill = family_fill
            c.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[row].height = 18
            row += 1
            continue
        fill = alternating_fill(row)
        ref = str(entry["referencia"])
        qty = int(entry["cantidad"])
        ws.row_dimensions[row].height = row_height
        c_ref = ws.cell(row, start_col, ref)
        style_cell(c_ref, fill, bold=True, size=15, center=False)
        c_img = ws.cell(row, start_col + 1, "")
        style_cell(c_img, fill, center=True)
        c_qty = ws.cell(row, start_col + 2, qty)
        style_cell(c_qty, fill, bold=True, size=18, center=True)
        c_chk = ws.cell(row, start_col + 3, "☐")
        style_cell(c_chk, fill, bold=True, size=18, center=True)
        img_path = entry.get("imagen_path")
        if img_path:
            try:
                add_centered_image(ws, img_path, row, start_col + 1, img_px, tmp_images)
            except Exception:
                if show_sin_imagen:
                    c_img.value = "SIN IMAGEN"
                    c_img.font = Font(size=8, bold=True, color="64748B")
        elif show_sin_imagen:
            c_img.value = "SIN IMAGEN"
            c_img.font = Font(size=8, bold=True, color="64748B")
        row += 1
    return row, tmp_images


def write_compact_continuous(ws, items, img_dir, show_sin_imagen=True, rows_per_col=36, row_height=19, img_px=22, show_family_headers=True):
    headers = ["REFERENCIA", "IMAGEN", "CANT.", "COGIDO"]
    header_fill = PatternFill("solid", fgColor="E2E8F0")
    family_fill = PatternFill("solid", fgColor="DBEAFE")
    starts = [1, 6]
    block_height = rows_per_col + 2
    tmp_images = []
    printable = []
    last_fam = None
    for entry in items:
        fam = entry.get("familia", "OTROS")
        if show_family_headers and fam != last_fam:
            printable.append({"type": "family", "familia": fam})
            last_fam = fam
        printable.append(entry)
    page = 0
    idx = 0
    while idx < len(printable):
        page_start = 4 + page * block_height
        for start_col in starts:
            for j, h in enumerate(headers):
                c = ws.cell(page_start, start_col + j, h)
                c.font = Font(size=8, bold=True)
                c.fill = header_fill
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = Border(bottom=Side(style="thin", color="94A3B8"))
            for rpos in range(rows_per_col):
                if idx >= len(printable):
                    break
                entry = printable[idx]
                row = page_start + 1 + rpos
                if entry.get("type") == "family":
                    ws.row_dimensions[row].height = max(12, min(row_height, 15))
                    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=start_col + 3)
                    c = ws.cell(row, start_col, f"FAMILIA {entry['familia']}")
                    c.font = Font(size=7, bold=True, color="1E3A8A")
                    c.fill = family_fill
                    c.alignment = Alignment(horizontal="left", vertical="center")
                    c.border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"), top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))
                    idx += 1
                    continue
                ws.row_dimensions[row].height = row_height
                fill = alternating_fill(row)
                ref = str(entry["referencia"])
                qty = int(entry["cantidad"])
                c_ref = ws.cell(row, start_col, ref)
                style_cell(c_ref, fill, bold=True, size=9, center=False)
                c_ref.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c_img = ws.cell(row, start_col + 1, "")
                style_cell(c_img, fill, center=True)
                c_qty = ws.cell(row, start_col + 2, qty)
                style_cell(c_qty, fill, bold=True, size=11, center=True)
                c_chk = ws.cell(row, start_col + 3, "☐")
                style_cell(c_chk, fill, bold=True, size=11, center=True)
                img_path = entry.get("imagen_path")
                if img_path:
                    try:
                        add_centered_image(ws, img_path, row, start_col + 1, img_px, tmp_images)
                    except Exception:
                        if show_sin_imagen:
                            c_img.value = "SIN IMAGEN"
                            c_img.font = Font(size=5, bold=True, color="64748B")
                elif show_sin_imagen:
                    c_img.value = "SIN IMAGEN"
                    c_img.font = Font(size=5, bold=True, color="64748B")
                idx += 1
        if idx < len(printable):
            try:
                ws.row_breaks.append(Break(id=page_start + rows_per_col + 1))
            except Exception:
                pass
        page += 1
    return tmp_images

def make_excel(picking_df, detail_df, validation_df, missing_imgs, img_dir, layout_mode, show_sin_imagen=True, compact_rows_per_col=36, compact_row_height=19, compact_img_px=22, show_family_headers=True):
    wb = Workbook()
    ws = wb.active
    ws.title = "Picking"

    date_str = datetime.now().strftime("%d-%m-%Y")
    n_orders = detail_df["pedido"].replace("", pd.NA).dropna().nunique() if not detail_df.empty else 0
    n_refs = len(picking_df)
    units = int(picking_df["cantidad"].sum()) if not picking_df.empty else 0
    compact_continuous = (layout_mode == "Automático inteligente" and n_refs > 45) or layout_mode == "Compacto continuo 2 columnas"
    smart_two = layout_mode == "Automático inteligente" and 18 < n_refs <= 45
    two_cols = layout_mode == "2 columnas A4" or smart_two or compact_continuous

    max_col = 9 if two_cols else 4
    write_title(ws, "LISTA DE PICKING – ODOO WEB + SENDCLOUD", f"{date_str} | {n_orders} pedidos | {n_refs} referencias | {units} unidades", max_col)

    for col, width in [(1, 27), (2, 13), (3, 8), (4, 8), (5, 2), (6, 27), (7, 13), (8, 8), (9, 8)]:
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A4"

    grouped = group_rows_for_picking(picking_df)
    tmp_images = []
    if compact_continuous:
        for col, width in [(1, 22), (2, 10.5), (3, 6), (4, 6), (5, 1.2), (6, 22), (7, 10.5), (8, 6), (9, 6)]:
            ws.column_dimensions[get_column_letter(col)].width = width
        items = ordered_items_for_picking(picking_df)
        tmp_images = write_compact_continuous(
            ws, items, img_dir, show_sin_imagen,
            rows_per_col=compact_rows_per_col,
            row_height=compact_row_height,
            img_px=compact_img_px,
            show_family_headers=show_family_headers,
        )
        ws.page_setup.orientation = "portrait"
    elif two_cols:
        img_px = 56 if n_refs > 35 else 64
        row_height = 46 if n_refs > 35 else 56
        blocks_pages, _ = split_for_columns(grouped)
        left, right = blocks_pages[0]
        _, t1 = write_block(ws, 1, 4, left, img_dir, row_height, img_px, show_sin_imagen)
        _, t2 = write_block(ws, 6, 4, right, img_dir, row_height, img_px, show_sin_imagen)
        tmp_images.extend(t1 + t2)
        ws.page_setup.orientation = "landscape"
    else:
        img_px = 64 if n_refs > 25 else 72
        row_height = 52 if n_refs > 25 else 62
        _, tmp_images = write_block(ws, 1, 4, grouped, img_dir, row_height, img_px, show_sin_imagen)
        ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25

    wv = wb.create_sheet("Validacion")
    for r_idx, row in enumerate([validation_df.columns.tolist()] + validation_df.fillna("").values.tolist(), 1):
        for c_idx, val in enumerate(row, 1):
            c = wv.cell(r_idx, c_idx, val)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if r_idx == 1:
                c.font = Font(bold=True)
                c.fill = PatternFill("solid", fgColor="E2E8F0")
    for c in range(1, len(validation_df.columns) + 1):
        wv.column_dimensions[get_column_letter(c)].width = 22

    wd = wb.create_sheet("Lineas detectadas")
    show_cols = ["fuente", "pedido", "documento", "referencia", "cantidad", "familia", "archivo"]
    dd = detail_df[show_cols].copy() if not detail_df.empty else pd.DataFrame(columns=show_cols)
    for r_idx, row in enumerate([dd.columns.tolist()] + dd.fillna("").values.tolist(), 1):
        for c_idx, val in enumerate(row, 1):
            c = wd.cell(r_idx, c_idx, val)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if r_idx == 1:
                c.font = Font(bold=True)
                c.fill = PatternFill("solid", fgColor="E2E8F0")
    widths = [16, 18, 18, 24, 10, 12, 48]
    for i, w in enumerate(widths, 1):
        wd.column_dimensions[get_column_letter(i)].width = w

    wm = wb.create_sheet("Faltan imagenes")
    wm.cell(1, 1, "REFERENCIA").font = Font(bold=True)
    wm.cell(1, 1).fill = PatternFill("solid", fgColor="E2E8F0")
    for i, ref in enumerate(missing_imgs, 2):
        wm.cell(i, 1, ref)
    wm.column_dimensions["A"].width = 28

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    for p in tmp_images:
        try:
            os.unlink(p)
        except Exception:
            pass
    return out.getvalue()

def validate_docs(rows, validations):
    vdf = pd.DataFrame(validations)
    if vdf.empty:
        return vdf
    vdf["estado"] = vdf["estado"].fillna("OK")
    for col in ["archivo", "documento"]:
        if col in vdf.columns:
            counts = vdf[col].replace("", pd.NA).dropna().value_counts()
            duplicates = set(counts[counts > 1].index)
            if duplicates:
                mask = vdf[col].isin(duplicates) & (vdf["estado"] == "OK")
                vdf.loc[mask, "estado"] = f"{col.upper()} REPETIDO"
    return vdf

def build_result(pdf_files, csv_files, img_dir):
    all_rows, validations = [], []
    for f in pdf_files:
        rows, val = parse_odoo_pdf_bytes(f["name"], f["bytes"])
        all_rows.extend(rows)
        validations.append(val)
    for f in csv_files:
        rows, val = parse_sendcloud_csv_bytes(f["name"], f["bytes"])
        all_rows.extend(rows)
        validations.append(val)
    detail_df = pd.DataFrame(all_rows)
    validation_df = validate_docs(all_rows, validations)
    if detail_df.empty:
        picking_df = pd.DataFrame(columns=["referencia", "cantidad", "familia", "imagen_path", "imagen"])
        missing = []
    else:
        picking_df = detail_df.groupby("referencia", as_index=False).agg({"cantidad": "sum"})
        picking_df["familia"] = picking_df["referencia"].apply(family_from_ref)
        img_paths = []
        missing = []
        for ref in picking_df["referencia"]:
            p = find_image_path(ref, img_dir)
            img_paths.append(p)
            if not p:
                missing.append(ref)
        picking_df["imagen_path"] = img_paths
        picking_df["imagen"] = picking_df["imagen_path"].apply(lambda x: "OK" if x else "SIN IMAGEN")
        picking_df = picking_df.sort_values(["familia", "referencia"]).reset_index(drop=True)
    return detail_df, validation_df, picking_df, missing

st.title("📦 Picking Alpinaluz")
st.caption("Genera picking desde PDF Odoo Web y CSV Sendcloud, con fotos locales, validación y modo compacto continuo para muchas referencias.")

with st.sidebar:
    st.header("Configuración")
    img_dir = st.text_input("Carpeta local de imágenes", DEFAULT_IMG_DIR)
    layout_mode = st.selectbox("Diseño Excel A4", ["Automático inteligente", "Compacto continuo 2 columnas", "1 columna clásica", "2 columnas A4"], index=0)
    show_sin_imagen = st.checkbox("Mostrar texto SIN IMAGEN", value=True)
    st.markdown("**Ajustes modo compacto / muchas referencias**")
    compact_rows_per_col = st.slider("Filas por columna", 28, 42, 36, 1)
    compact_row_height = st.slider("Altura de fila compacta", 15, 28, 19, 1)
    compact_img_px = st.slider("Tamaño producto en imagen", 12, 34, 22, 1)
    show_family_headers = st.checkbox("Mostrar separadores de familia", value=True)
    st.info("Nombra las imágenes con la referencia exacta: WL043-REC-NQ.jpg, CL001-G300.png, etc.")

col1, col2 = st.columns(2)
with col1:
    uploaded_pdfs = st.file_uploader("Subir albaranes PDF de Odoo Web", type=["pdf"], accept_multiple_files=True)
with col2:
    uploaded_csvs = st.file_uploader("Subir CSV de Sendcloud", type=["csv"], accept_multiple_files=True)

b1, b2, b3 = st.columns([1.2, 1.4, 1])
with b1:
    generate_clicked = st.button("Generar picking", type="primary")
with b2:
    regen_clicked = st.button("Volver a generar con archivos cargados")
with b3:
    clear_clicked = st.button("Vaciar archivos cargados")

if clear_clicked:
    st.session_state.pdf_files = []
    st.session_state.csv_files = []
    st.session_state.last_result = None
    st.success("Archivos en memoria vaciados.")

if uploaded_pdfs:
    st.session_state.pdf_files = [{"name": f.name, "bytes": f.getvalue()} for f in uploaded_pdfs]
if uploaded_csvs:
    st.session_state.csv_files = [{"name": f.name, "bytes": f.getvalue()} for f in uploaded_csvs]

if generate_clicked or regen_clicked:
    if not st.session_state.pdf_files and not st.session_state.csv_files:
        st.warning("Sube al menos un PDF de Odoo o un CSV de Sendcloud.")
    else:
        detail_df, validation_df, picking_df, missing = build_result(st.session_state.pdf_files, st.session_state.csv_files, img_dir)
        st.session_state.last_result = {
            "detail_df": detail_df,
            "validation_df": validation_df,
            "picking_df": picking_df,
            "missing": missing,
            "img_dir": img_dir,
            "layout_mode": layout_mode,
            "show_sin_imagen": show_sin_imagen,
            "compact_rows_per_col": compact_rows_per_col,
            "compact_row_height": compact_row_height,
            "compact_img_px": compact_img_px,
            "show_family_headers": show_family_headers,
        }

if st.session_state.last_result:
    detail_df = st.session_state.last_result["detail_df"]
    validation_df = st.session_state.last_result["validation_df"]
    picking_df = st.session_state.last_result["picking_df"]
    missing = st.session_state.last_result["missing"]

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Documentos", len(validation_df))
    c2.metric("Pedidos detectados", detail_df["pedido"].replace("", pd.NA).dropna().nunique() if not detail_df.empty else 0)
    c3.metric("Referencias únicas", len(picking_df))
    c4.metric("Unidades", int(picking_df["cantidad"].sum()) if not picking_df.empty else 0)

    st.subheader("Validación por documento")
    st.dataframe(validation_df, use_container_width=True, hide_index=True)

    st.subheader("Picking consolidado")
    st.dataframe(picking_df[["familia", "referencia", "cantidad", "imagen"]], use_container_width=True, hide_index=True)

    with st.expander("Ver líneas detectadas por pedido/documento"):
        if not detail_df.empty:
            st.dataframe(detail_df[["fuente", "pedido", "documento", "referencia", "cantidad", "familia", "archivo"]], use_container_width=True, hide_index=True)
        else:
            st.write("No hay líneas detectadas.")

    if missing:
        st.warning(f"Faltan {len(missing)} imágenes.")
        st.download_button("Descargar listado de imágenes faltantes", "\n".join(missing).encode("utf-8"), file_name="faltan_imagenes.txt", mime="text/plain")
    else:
        st.success("Todas las referencias tienen imagen.")

    excel_bytes = make_excel(
        picking_df, detail_df, validation_df, missing, img_dir, layout_mode, show_sin_imagen,
        compact_rows_per_col=st.session_state.last_result.get("compact_rows_per_col", 36),
        compact_row_height=st.session_state.last_result.get("compact_row_height", 19),
        compact_img_px=st.session_state.last_result.get("compact_img_px", 22),
        show_family_headers=st.session_state.last_result.get("show_family_headers", True),
    )
    today = datetime.now().strftime("%Y-%m-%d")
    n_orders = detail_df["pedido"].replace("", pd.NA).dropna().nunique() if not detail_df.empty else 0
    fname = f"{today}_picking_unificado_{n_orders}pedidos_{len(picking_df)}refs.xlsx"
    st.download_button("Descargar Excel de picking", excel_bytes, file_name=fname, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Sube PDFs, CSV o ambos, y pulsa Generar picking.")
