import io
import os
import re
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="SAP Trial Balance Refiner",
    page_icon="📊",
    layout="wide",
)

HEADERS = [
    "SAP GL",
    "DESCRIPTION",
    "Currnt Year Openg B",
    "Debit.Bal",
    "Pro.Debit Bal",
    "Credit.Bal",
    "Pro.Credit Bal",
    "Net Balance",
]


def parse_num(value: str) -> float:
    cleaned = value.strip().replace(",", "")
    return 0.0 if cleaned == "" else float(cleaned)


def decode_uploaded_bytes(raw_bytes: bytes) -> str:
    """Decode SAP UTF-16 tab-delimited exports with safe fallbacks."""
    if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw_bytes.decode("utf-16")
    for encoding in ("utf-16", "utf-8-sig", "utf-8", "latin-1"):
        try:
            text = raw_bytes.decode(encoding)
            if "\x00" not in text:
                return text
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("latin-1", errors="replace")


def extract_metadata(lines: list[str], total_rows: int) -> list[tuple[str, str | int]]:
    """Dynamically extract SAP report header & footer metadata."""
    meta = {
        "Company": "",
        "Report": "",
        "Company Code": "",
        "Business Area": "",
        "Profit Centre": "",
        "Period": "",
        "Fiscal Year": "",
        "Export Timestamp": "",
    }

    for line in lines[:20]:
        s = line.strip()
        if not s:
            continue
        if "BHARAT SANCHAR" in s or ("LIMITED" in s and not meta["Company"]):
            meta["Company"] = s
        elif "TRIAL BALANCE" in s and not meta["Report"]:
            meta["Report"] = s
        elif s.startswith("COMPANY CODE:"):
            meta["Company Code"] = re.sub(r"\s+", " ", s.split(":", 1)[1]).strip()
        elif s.startswith("BUSINESS AREA:"):
            val = s.split(":", 1)[1].replace("Business Area", "").strip()
            meta["Business Area"] = re.sub(r"\s+", " ", val)
        elif s.startswith("PROFIT CENTRE:"):
            val = s.split(":", 1)[1].replace("Profit Center", "").strip()
            meta["Profit Centre"] = re.sub(r"\s+", " ", val)
        elif "PERIOD:" in s and "FISCAL YEAR:" in s:
            p_match = re.search(r"PERIOD:\s*([^\s]+)", s)
            f_match = re.search(r"FISCAL YEAR:\s*([^\s]+)", s)
            if p_match:
                meta["Period"] = p_match.group(1).strip()
            if f_match:
                meta["Fiscal Year"] = f_match.group(1).strip()

    for line in reversed(lines[-10:]):
        s = line.strip()
        ts_match = re.search(r"\d{2}\.\d{2}\.\d{4}\s+\d{2}:\d{2}:\d{2}", s)
        if ts_match:
            meta["Export Timestamp"] = re.sub(r"\s+", " ", ts_match.group(0))
            break

    rows = [(k, v if v else "N/A") for k, v in meta.items()]
    rows.append(("Total GL Accounts", total_rows))
    return rows


def parse_sap_tb(raw_bytes: bytes) -> tuple[pd.DataFrame, list[tuple[str, str | int]]]:
    text = decode_uploaded_bytes(raw_bytes)
    lines = [l.rstrip("\r\n") for l in text.splitlines()]

    parsed_rows = []
    for line in lines:
        if not line.strip():
            continue
        parts = [p.strip() for p in line.split("\t") if p.strip() != ""]
        if len(parts) == 7:
            match = re.match(r"^(\d+)\s+(.*)$", parts[0])
            if match:
                sap_gl = match.group(1)
                description = match.group(2).strip()
                values = [parse_num(p) for p in parts[1:]]
                parsed_rows.append([sap_gl, description] + values)

    df = pd.DataFrame(parsed_rows, columns=HEADERS)
    metadata = extract_metadata(lines, len(df))
    return df, metadata


def build_output_filename(original_name: str) -> str:
    stem = Path(original_name).stem.strip()
    clean_stem = re.sub(r"\s+", "_", stem)
    return f"{clean_stem}_Refined.xlsx"


def generate_excel_bytes(
    df: pd.DataFrame, metadata: list[tuple[str, str | int]]
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Trial Balance"

    # Styling palette
    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F4F6F9")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    total_fill = PatternFill("solid", fgColor="D9E1F2")
    data_font = Font(name="Calibri", size=10, color="1A1A1A")
    total_font = Font(name="Calibri", size=10, bold=True, color="1F3864")

    thin_side = Side(style="thin", color="D0D7DE")
    med_navy = Side(style="medium", color="1F3864")
    data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
    total_border = Border(
        left=thin_side,
        right=thin_side,
        top=med_navy,
        bottom=Side(style="double", color="1F3864"),
    )
    num_fmt = '#,##0.00;-#,##0.00;"0.00"'

    # Header row
    ws.append(HEADERS)
    ws.row_dimensions[1].height = 28
    for c_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = header_border
        if c_idx == 1:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        elif c_idx == 2:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Data rows
    for r_idx, row_data in enumerate(df.itertuples(index=False, name=None), start=2):
        ws.append(list(row_data))
        ws.row_dimensions[r_idx].height = 18
        row_fill = zebra_fill if r_idx % 2 == 1 else white_fill
        for c_idx in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = row_fill
            cell.font = data_font
            cell.border = data_border
            if c_idx == 1:
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Total row with live SUM formulas
    total_row_idx = len(df) + 2
    ws.row_dimensions[total_row_idx].height = 22
    c_tot_lbl = ws.cell(row=total_row_idx, column=1, value="TOTAL")
    c_tot_lbl.alignment = Alignment(horizontal="center", vertical="center")
    c_tot_cnt = ws.cell(row=total_row_idx, column=2, value=f"{len(df)} GL Accounts")
    c_tot_cnt.alignment = Alignment(horizontal="left", vertical="center")

    for c_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=total_row_idx, column=c_idx)
        cell.fill = total_fill
        cell.font = total_font
        cell.border = total_border
        if c_idx >= 3:
            col_letter = get_column_letter(c_idx)
            cell.value = f"=SUM({col_letter}2:{col_letter}{total_row_idx - 1})"
            cell.number_format = num_fmt
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # Auto-fit column widths to avoid overlap / ###
    for c_idx in range(1, len(HEADERS) + 1):
        col_letter = get_column_letter(c_idx)
        max_len = len(HEADERS[c_idx - 1])
        col_series = df.iloc[:, c_idx - 1]
        for val in col_series:
            s = f"{val:,.2f}" if isinstance(val, (int, float)) else str(val)
            if len(s) > max_len:
                max_len = len(s)
        if c_idx == 1:
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)
        elif c_idx == 2:
            ws.column_dimensions[col_letter].width = max(max_len + 4, 48)
        else:
            ws.column_dimensions[col_letter].width = max(max_len + 5, 22)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{total_row_idx - 1}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # Secondary Report Info sheet
    ws_info = wb.create_sheet(title="Report Info")
    info_table = [("Field", "Value")] + metadata
    for r_i, (k, v) in enumerate(info_table, start=1):
        c1 = ws_info.cell(row=r_i, column=1, value=k)
        c2 = ws_info.cell(row=r_i, column=2, value=v)
        if r_i == 1:
            c1.fill = header_fill
            c2.fill = header_fill
            c1.font = header_font
            c2.font = header_font
            c1.border = header_border
            c2.border = header_border
        else:
            r_fill = zebra_fill if r_i % 2 == 1 else white_fill
            c1.fill = r_fill
            c2.fill = r_fill
            c1.font = Font(name="Calibri", size=10, bold=True, color="1F3864")
            c2.font = data_font
            c1.border = data_border
            c2.border = data_border
        ws_info.row_dimensions[r_i].height = 20

    ws_info.column_dimensions["A"].width = 24
    ws_info.column_dimensions["B"].width = 40

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# --- Streamlit UI ---
st.title("SAP Trial Balance Refiner")
st.caption(
    "Upload a raw SAP UTF-16 `.xls` Trial Balance export to clean, split `SAP GL` & `DESCRIPTION`, "
    "reconcile totals, preview on screen, and download as a formatted `.xlsx` workbook."
)

uploaded_file = st.file_uploader(
    "Upload SAP Trial Balance file (.xls / .txt)",
    type=["xls", "txt"],
)

if uploaded_file is not None:
    raw_bytes = uploaded_file.getvalue()
    df, metadata = parse_sap_tb(raw_bytes)

    if df.empty:
        st.error(
            "No valid Trial Balance rows were detected. Ensure the file is a tab-delimited SAP Trial Balance export."
        )
        st.stop()

    output_name = build_output_filename(uploaded_file.name)
    xlsx_bytes = generate_excel_bytes(df, metadata)

    # Top action & reconciliation bar
    col_dl, col_meta = st.columns([1, 2])
    with col_dl:
        st.download_button(
            label=f"⬇️ Download {output_name}",
            data=xlsx_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    net_total = df["Net Balance"].sum()
    open_total = df["Currnt Year Openg B"].sum()
    with col_meta:
        if abs(net_total) < 0.01 and abs(open_total) < 0.01:
            st.success(f"Reconciled: {len(df):,} GL accounts | Opening Total: 0.00 | Net Balance Total: 0.00")
        else:
            st.warning(
                f"Check totals: {len(df):,} GL accounts | Opening: {open_total:,.2f} | Net Balance: {net_total:,.2f}"
            )

    # Key balance metrics
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Debit.Bal", f"{df['Debit.Bal'].sum():,.2f}")
    m2.metric("Credit.Bal", f"{df['Credit.Bal'].sum():,.2f}")
    m3.metric("Pro.Debit Bal", f"{df['Pro.Debit Bal'].sum():,.2f}")
    m4.metric("Pro.Credit Bal", f"{df['Pro.Credit Bal'].sum():,.2f}")

    # On-screen search & preview table
    tab_data, tab_info = st.tabs(["Trial Balance", "Report Info"])

    with tab_data:
        query = st.text_input("Filter by SAP GL or DESCRIPTION", placeholder="e.g. 1310101 or SUNDRY")
        display_df = df
        if query.strip():
            q = query.strip()
            mask = (
                df["SAP GL"].str.contains(q, case=False, na=False)
                | df["DESCRIPTION"].str.contains(q, case=False, na=False)
            )
            display_df = df[mask]

        fmt_map = {col: "{:,.2f}" for col in HEADERS[2:]}
        st.dataframe(
            display_df.style.format(fmt_map),
            use_container_width=True,
            hide_index=True,
            height=520,
        )

    with tab_info:
        meta_df = pd.DataFrame(metadata, columns=["Field", "Value"])
        st.dataframe(meta_df, use_container_width=True, hide_index=True)