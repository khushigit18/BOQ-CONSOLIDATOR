# customiseapp.py
# FINAL CORRECT VERSION 
import streamlit as st
import pandas as pd
import io
import re

from openpyxl import load_workbook
from openpyxl.styles import Border, Side, PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="BOQ Consolidator — COM & ALTERNATIVE", layout="wide")

# ====== Styles ======
THIN_BORDER = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
HEADER_FILL = PatternFill(start_color="C4D79B", end_color="C4D79B", fill_type="solid")
HEADER_FONT = Font(bold=True)
TITLE_FONT = Font(bold=True, size=12)

# ====== Helpers (text/number parsing) ======
def simple_norm(s: str):
    if s is None:
        return ""
    return re.sub(r'[\s\._\$\(\)\-]+', '', str(s).lower())

def parse_number(x):
    """Return float or None from messy strings like '1,234.50 USD' or '$1,234'."""
    if x is None:
        return None
    if isinstance(x, (int, float)):
        try:
            return float(x)
        except:
            return None
    s = str(x).strip()
    if s == "":
        return None
    # remove currency words/symbols and commas
    s = re.sub(r'[^\d\.\-]', '', s)
    try:
        return float(s)
    except:
        return None

# ====== Detect columns in supplier sheet ======
def detect_columns_supplier(df):
    """
    Map supplier columns to logical names. Heuristics look for:
    - ref
    - unit_fabric_qty, total_fabric_qty

    - com_unit_amount ($), com_total_amount ($)
    - alt_unit_amount_usd, alt_total_amount_usd
    - cbm, remark
    """
    mapping = {
        "ref": None,
        "unit_fabric_qty": None,
        "total_fabric_qty": None,
        "com_unit_amount": None,
        "com_total_amount": None,
        "alt_unit_amount_usd": None,
        "alt_total_amount_usd": None,
        "cbm": None,
        "remark": None
    }

    cols = list(df.columns)
    norm_map = {col: simple_norm(col) for col in cols}
    lower_map = {col: (col.lower() if isinstance(col, str) else "") for col in cols}

    unit_candidates = []
    total_candidates = []

    for col in cols:
        norm = norm_map[col]
        low = lower_map[col]

        # ref
        if mapping["ref"] is None and re.search(r'\b(ref|reference|refno|ref_no|itemno|itemnumber)\b', low):
            mapping["ref"] = col
            continue

        # fabric qty cols
        if mapping["unit_fabric_qty"] is None:
            if "fabric" in norm and ("unit" in norm or "qty" in norm or "quantity" in norm):
                mapping["unit_fabric_qty"] = col
                continue

        if mapping["total_fabric_qty"] is None:
            if "fabric" in norm and ("total" in norm or "qty" in norm or "quantity" in norm):
                mapping["total_fabric_qty"] = col
                continue

        # cbm
        if mapping["cbm"] is None and ("cbm" in norm or "cubic" in low or "m3" in low):
            mapping["cbm"] = col
            continue

        # remark
        if mapping["remark"] is None and any(tok in low for tok in ["remark", "remarks", "note", "notes"]):
            mapping["remark"] = col
            continue

        # price candidates
        if ("unit" in norm and ("amount" in norm or "price" in norm or "rate" in norm)) or \
           ("unitamount" in norm) or ("unitprice" in norm):
            unit_candidates.append(col)
        if ("total" in norm and ("amount" in norm or "price" in norm)) or \
           ("totalamount" in norm) or ("totalprice" in norm):
            total_candidates.append(col)

    # classify unit/total columns: prefer ($) for COM and (USD) for ALT
    def pick_com_and_alt(unit_cands, total_cands):
        com_u = com_t = alt_u = alt_t = None

        def has_usd(col): return 'usd' in lower_map[col]
        def has_dollar(col): return '$' in str(col) or '$' in lower_map[col]

        for col in unit_cands:
            if has_dollar(col):
                com_u = col
                break
        for col in unit_cands:
            if has_usd(col):
                alt_u = col
                break
        if com_u is None and unit_cands:
            if alt_u and len(unit_cands) > 1:
                com_u = next((c for c in unit_cands if c != alt_u), unit_cands[0])
            else:
                com_u = unit_cands[0]
        if alt_u is None:
            alt_u = next((c for c in unit_cands if 'usd' in lower_map[c]), None)

        for col in total_cands:
            if has_dollar(col):
                com_t = col
                break
        for col in total_cands:
            if has_usd(col):
                alt_t = col
                break
        if com_t is None and total_cands:
            if alt_t and len(total_cands) > 1:
                com_t = next((c for c in total_cands if c != alt_t), total_cands[0])
            else:
                com_t = total_cands[0]
        if alt_t is None:
            alt_t = next((c for c in total_cands if 'usd' in lower_map[c]), None)

        return com_u, com_t, alt_u, alt_t

    com_u, com_t, alt_u, alt_t = pick_com_and_alt(unit_candidates, total_candidates)
    mapping["com_unit_amount"] = com_u
    mapping["com_total_amount"] = com_t
    mapping["alt_unit_amount_usd"] = alt_u
    mapping["alt_total_amount_usd"] = alt_t

    return mapping

# ====== Worksheet helpers ======
def write_header_cell(ws, r, c, value, bold=True, fill=True, center=True):
    cell = ws.cell(row=r, column=c, value=value)
    if bold:
        cell.font = HEADER_FONT
    if fill:
        cell.fill = HEADER_FILL
    if center:
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    return cell

def write_plain_cell(ws, r, c, value, wrap=True, center=True):
    cell = ws.cell(row=r, column=c, value=value)
    cell.alignment = Alignment(horizontal="center" if center else "left",
                               vertical="center", wrap_text=wrap)
    cell.border = THIN_BORDER
    return cell

def merge_and_center(ws, start_row, start_col, end_col, text):
    ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=end_col)
    cell = ws.cell(row=start_row, column=start_col, value=text)
    cell.font = TITLE_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    # add border to merged area
    for c in range(start_col, end_col + 1):
        ws.cell(row=start_row, column=c).border = THIN_BORDER

def autosize_columns(ws, start_col, end_col, min_w=10, max_w=45):
    for col_idx in range(start_col, end_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, min_row=1, max_row=ws.max_row):
            cell = row[0]
            v = cell.value
            if v is None:
                continue
            s = str(v)
            # approximate visible width; line breaks reduce needed width
            s = max((len(line) for line in s.splitlines()), default=0)
            if s > max_len:
                max_len = s
        width = max(min_w, min(max_len + 2, max_w))
        ws.column_dimensions[col_letter].width = width

def set_number_format(cell, kind: str):
    """
    kind in {"USD","AED","QTY","CBM","PLAIN"}
    """
    if kind == "USD":
        cell.number_format = '#,##0.00 "USD"'
    elif kind == "AED":
        cell.number_format = '#,##0.00 "AED"'
    elif kind in ("QTY", "CBM"):
        cell.number_format = '#,##0.00'
    else:
        cell.number_format = 'General'

# ====== UI ======
st.title("BOQ Consolidator — COM & ALTERNATIVE")
st.caption("• Upload your BOQ and supplier quotes • Enter USD→AED manually • Keeps BOQ intact and appends suppliers to the right")

boq_file = st.file_uploader("Upload BOQ (.xlsx)", type=["xlsx"])
supplier_files = st.file_uploader("Upload Supplier Files (.xlsx)", type=["xlsx"], accept_multiple_files=True)
aed_rate = st.number_input("USD → AED rate (manual input)", min_value=0.1, step=0.01, format="%.4f", value=3.6700)
# main logic starts
if st.button("Generate Consolidated BOQ"):
    if not boq_file:
        st.error("Please upload the BOQ file.")
        st.stop()
    if not supplier_files:
        st.error("Please upload at least one supplier file.")
        st.stop()

    # Read BOQ with pandas to detect ref values
    try:
        boq_df = pd.read_excel(boq_file, dtype=str).fillna("")
    except Exception as e:
        st.error(f"Could not read BOQ file: {e}")
        st.stop()

    # Detect reference column in BOQ DataFrame
    boq_ref_col = None
    for col in boq_df.columns:
        if simple_norm(col) in ("ref", "reference", "refno", "ref_no", "itemno", "itemnumber", "reference#"):
            boq_ref_col = col
            break
    if boq_ref_col is None:
        for col in boq_df.columns:
            if "ref" in simple_norm(col):
                boq_ref_col = col
                break
    if boq_ref_col is None:
        st.error("Cannot detect reference column in BOQ. Add a 'Ref' or 'Reference' column.")
        st.stop()

    valid_refs = set(boq_df[boq_ref_col].astype(str).str.strip())

    # Process supplier files
    suppliers = []
    for f in supplier_files:
        try:
            df = pd.read_excel(f, dtype=str).fillna("")
        except Exception as e:
            st.warning(f"Skipping {f.name}: cannot read ({e})")
            continue

        mapping = detect_columns_supplier(df)
        if not mapping.get("ref"):
            st.warning(f"Skipping {f.name}: Ref column not detected.")
            continue

        ref_col = mapping["ref"]
        df = df[df[ref_col].astype(str).str.strip().isin(valid_refs)].copy()
        if df.empty:
            st.warning(f"Skipping {f.name}: no rows match BOQ references.")
            continue

        df = df.drop_duplicates(subset=[ref_col], keep="first")

        # Create map by ref
        df_map = {}
        for _, row in df.iterrows():
            key = str(row[ref_col]).strip()
            df_map[key] = row.to_dict()

        suppliers.append({
            "name": f.name.replace(".xlsx", "").replace(".xls", ""),
            "map": mapping,
            "df_map": df_map
        })

    if not suppliers:
        st.error("No matching supplier data found for BOQ references.")
        st.stop()

    # Open BOQ workbook with openpyxl to append columns on the right
    try:
        boq_file.seek(0)
        wb = load_workbook(boq_file)
    except Exception as e:
        st.error(f"Cannot open BOQ workbook: {e}")
        st.stop()

    ws = wb.active

    # Locate reference column index in the worksheet (top 6 rows)
    def detect_ref_col_idx(ws, max_rows=6):
        candidates = {"ref", "reference", "refno", "ref_no", "itemno", "itemnumber"}
        for r in range(1, max_rows + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if v and simple_norm(v) in candidates:
                    return c
        for r in range(1, max_rows + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if v and "ref" in simple_norm(v):
                    return c
        return None

    ref_col_idx = detect_ref_col_idx(ws)
    if ref_col_idx is None:
        st.error("Could not find the reference column in the BOQ sheet.")
        st.stop()

    # Insert a single spacer column after existing data
    original_max_col = ws.max_column
    spacer_cols = 1
    ws.insert_cols(original_max_col + 1, amount=spacer_cols)
    # keep spacer narrow
    ws.column_dimensions[get_column_letter(original_max_col + 1)].width = 2

    start_col = original_max_col + spacer_cols + 1
    data_start_row = 5  # your BOQ data starts at row 5

    # ========== Append each supplier ==========
    for sp in suppliers:
        name = sp["name"]
        mapping = sp["map"]
        df_map = sp["df_map"]
        is_fabric = ("fabric" in name.lower())

        if is_fabric:
            # COM (4) + ALT (4) + CBM + Remark
            sub_headers = [
                "Unit_Fabric_Qty", "Total_Fabric_Qty", "Unit Amount ($)", "Total Amount ($)",
                "Unit Amount (USD)", "Unit Amount (AED)", "Total Amount (USD)", "Total Amount (AED)",
                "CBM", "Remark"
            ]
            end_col = start_col + len(sub_headers) - 1

            # Row 1: supplier name merged & centered
            merge_and_center(ws, 1, start_col, end_col, name.upper())

            # Row 2: column headers
            for i, hn in enumerate(sub_headers):
                write_header_cell(ws, 2, start_col + i, hn, bold=True, fill=True, center=True)

            # Row 3: group headings (COM & ALTERNATIVE), NO "OTHER"
            # COM group over first 4 columns
            ws.merge_cells(start_row=3, start_column=start_col, end_row=3, end_column=start_col+3)
            write_plain_cell(ws, 3, start_col, "COM", wrap=True, center=True).font = Font(bold=True)
            for cc in range(start_col, start_col+4):
                ws.cell(row=3, column=cc).border = THIN_BORDER

            # ALT group next 4 columns
            ws.merge_cells(start_row=3, start_column=start_col+4, end_row=3, end_column=start_col+7)
            write_plain_cell(ws, 3, start_col+4, "ALTERNATIVE", wrap=True, center=True).font = Font(bold=True)
            for cc in range(start_col+4, start_col+8):
                ws.cell(row=3, column=cc).border = THIN_BORDER

            # CBM & Remark: no group heading; just borders
            for cc in range(start_col+8, start_col+10):
                ws.cell(row=3, column=cc).border = THIN_BORDER

            # Row 4: blank row with borders to match format
            for cc in range(start_col, end_col + 1):
                ws.cell(row=4, column=cc).border = THIN_BORDER

            # Fill data rows
            for r in range(data_start_row, ws.max_row + 1):
                ref_val = ws.cell(row=r, column=ref_col_idx).value
                # Apply borders & wrapping even if empty
                for cc in range(start_col, end_col + 1):
                    ws.cell(row=r, column=cc).border = THIN_BORDER
                    ws.cell(row=r, column=cc).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                if not ref_val or str(ref_val).strip() == "":
                    continue

                key = str(ref_val).strip()
                if key not in df_map:
                    continue

                row_data = df_map[key]

                def get_val(logical_key):
                    col = mapping.get(logical_key)
                    return "" if not col else row_data.get(col, "")

                # Unit/Total Fabric Qty
                uf = parse_number(get_val("unit_fabric_qty"))
                tf = parse_number(get_val("total_fabric_qty"))
                if tf is None and uf is not None:
                    tf = uf

                c = start_col
                if uf is not None:
                    ws.cell(row=r, column=c, value=uf); set_number_format(ws.cell(row=r, column=c), "QTY")
                c += 1
                if tf is not None:
                    ws.cell(row=r, column=c, value=tf); set_number_format(ws.cell(row=r, column=c), "QTY")
                c += 1

                # COM ($) strictly from supplier COM columns
                com_u = parse_number(get_val("com_unit_amount"))
                com_t = parse_number(get_val("com_total_amount"))
                if com_u is not None:
                    ws.cell(row=r, column=c, value=com_u); set_number_format(ws.cell(row=r, column=c), "USD")
                c += 1
                if com_t is not None:
                    ws.cell(row=r, column=c, value=com_t); set_number_format(ws.cell(row=r, column=c), "USD")
                c += 1

                # ALTERNATIVE USD and AED (prefer ALT columns, fallback to COM)
                alt_u_usd = parse_number(get_val("alt_unit_amount_usd"))
                alt_t_usd = parse_number(get_val("alt_total_amount_usd"))
                if alt_u_usd is None:
                    alt_u_usd = com_u
                if alt_t_usd is None:
                    alt_t_usd = com_t

                # Unit USD
                if alt_u_usd is not None:
                    ws.cell(row=r, column=c, value=alt_u_usd); set_number_format(ws.cell(row=r, column=c), "USD")
                c += 1
                # Unit AED
                if alt_u_usd is not None:
                    ws.cell(row=r, column=c, value=alt_u_usd * aed_rate); set_number_format(ws.cell(row=r, column=c), "AED")
                c += 1
                # Total USD
                if alt_t_usd is not None:
                    ws.cell(row=r, column=c, value=alt_t_usd); set_number_format(ws.cell(row=r, column=c), "USD")
                c += 1
                # Total AED
                if alt_t_usd is not None:
                    ws.cell(row=r, column=c, value=alt_t_usd * aed_rate); set_number_format(ws.cell(row=r, column=c), "AED")
                c += 1

                # CBM
                cbm_v = parse_number(get_val("cbm"))
                if cbm_v is not None:
                    ws.cell(row=r, column=c, value=cbm_v); set_number_format(ws.cell(row=r, column=c), "CBM")
                c += 1

                # Remark (wrap + left align)
                remark = get_val("remark")
                cell = ws.cell(row=r, column=c, value=remark)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                cell.border = THIN_BORDER

        else:
            # Non-FABRIC: ALT only + CBM, Remark (no group headings)
            sub_headers = ["Unit Amount (USD)", "Unit Amount (AED)", "Total Amount (USD)", "Total Amount (AED)", "CBM", "Remark"]
            end_col = start_col + len(sub_headers) - 1

            # Row 1: supplier name merged & centered
            merge_and_center(ws, 1, start_col, end_col, name.upper())

            # Row 2: column headers
            for i, hn in enumerate(sub_headers):
                write_header_cell(ws, 2, start_col + i, hn, bold=True, fill=True, center=True)

            # Row 3 & Row 4: blank with borders, to keep same grid
            for rr in (3, 4):
                for cc in range(start_col, end_col + 1):
                    ws.cell(row=rr, column=cc).border = THIN_BORDER

            # Fill data
            for r in range(data_start_row, ws.max_row + 1):
                ref_val = ws.cell(row=r, column=ref_col_idx).value
                for cc in range(start_col, end_col + 1):
                    ws.cell(row=r, column=cc).border = THIN_BORDER
                    ws.cell(row=r, column=cc).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                if not ref_val or str(ref_val).strip() == "":
                    continue
                key = str(ref_val).strip()
                if key not in df_map:
                    continue
                row_data = df_map[key]

                def get_val(logical_key):
                    col = mapping.get(logical_key)
                    return "" if not col else row_data.get(col, "")

                alt_u_usd = parse_number(get_val("alt_unit_amount_usd"))
                alt_t_usd = parse_number(get_val("alt_total_amount_usd"))
                # fallback to COM if ALT missing
                if alt_u_usd is None:
                    alt_u_usd = parse_number(get_val("com_unit_amount"))
                if alt_t_usd is None:
                    alt_t_usd = parse_number(get_val("com_total_amount"))

                c = start_col
                if alt_u_usd is not None:
                    ws.cell(row=r, column=c, value=alt_u_usd); set_number_format(ws.cell(row=r, column=c), "USD")
                c += 1
                if alt_u_usd is not None:
                    ws.cell(row=r, column=c, value=alt_u_usd * aed_rate); set_number_format(ws.cell(row=r, column=c), "AED")
                c += 1
                if alt_t_usd is not None:
                    ws.cell(row=r, column=c, value=alt_t_usd); set_number_format(ws.cell(row=r, column=c), "USD")
                c += 1
                if alt_t_usd is not None:
                    ws.cell(row=r, column=c, value=alt_t_usd * aed_rate); set_number_format(ws.cell(row=r, column=c), "AED")
                c += 1

                # CBM
                cbm_v = parse_number(get_val("cbm"))
                if cbm_v is not None:
                    ws.cell(row=r, column=c, value=cbm_v); set_number_format(ws.cell(row=r, column=c), "CBM")
                c += 1

                # Remark
                remark = get_val("remark")
                cell = ws.cell(row=r, column=c, value=remark)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                cell.border = THIN_BORDER

        # Auto-size just this supplier block; keep spacer narrow
        autosize_columns(ws, start_col, end_col)
        # add a single normal-width blank column as gap (not wide)
        ws.insert_cols(end_col + 1, amount=1)
        ws.column_dimensions[get_column_letter(end_col + 1)].width = 2
        start_col = end_col + 2  # next supplier starts after the gap

    # Output for download
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    st.success("BOQ consolidated successfully with manual USD→AED conversion.")
    st.download_button(
        label="Download Final Consolidated BOQ",
        data=out.getvalue(),
        file_name="Final_Consolidated_BOQ.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
