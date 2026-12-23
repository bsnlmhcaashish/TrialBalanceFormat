import io
import os
import re
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import streamlit as st

st.set_page_config(page_title="BSNL SAP Trial Balance Refiner", layout="wide")


def parse_num(s: str) -> float:
    s = s.strip().replace(",", "")
    return 0.0 if s == "" else float(s)


def parse_sap_tb(raw_bytes: bytes):
    """Parse UTF-16 (or fallback UTF-8/latin-1) tab-delimited SAP Trial Balance .xls export."""
    text = None
    for enc in ("utf-16", "utf-16-le", "utf-8-sig", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            if "Account Number" in text or "TRIAL BALANCE" in text:
                break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("Unable to decode the uploaded file. Please upload a valid SAP TB export.")

    lines = [l.rstrip("\r\n") for l in text.splitlines()]
    rows = []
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

    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue

        # Capture header/footer metadata
        if "BHARAT SANCHAR NIGAM LIMITED" in stripped:
            meta["Company"] = stripped
        elif stripped == "TRIAL BALANCE":
            meta["Report"] = stripped
        elif stripped.startswith("COMPANY CODE:"):
            meta["Company Code"] = stripped.replace("COMPANY CODE:", "").strip()
        elif stripped.startswith("BUSINESS AREA:"):
            meta["Business Area"] = re.sub(r"\s+Business Area$", "", stripped.replace("BUSINESS AREA:", "").strip())
        elif stripped.startswith("PROFIT CENTRE:"):
            meta["Profit Centre"] = re.sub(r"\s+Profit Center$", "", stripped.replace("PROFIT CENTRE:", "").strip())
        elif "PERIOD:" in stripped and "FISCAL YEAR:" in stripped:
            m_p = re.search(r"PERIOD:\s*(\S+)", stripped)
            m_y = re.search(r"FISCAL YEAR:\s*(\S+)", stripped)
            if m_p:
                meta["Period"] = m_p.group(1)
            if m_y:
                meta["Fiscal Year"] = m_y.group(1)
        elif re.match(r"^\d{2}\.\d{2}\.\d{4}\s+\d{2}:\d{2}:\d{2}$", stripped):
            meta["Export Timestamp"] = stripped

        # Parse 7-part data rows
        parts = [p.strip() for p in line.split("\t") if p.strip() != ""]
        if len(parts) == 7:
            m = re.match(r"^(\d+)\s+(.*)$", parts[0])
            if m:
                sap_gl = int(m.group(1))  # Integer -> General format in Excel
                desc = m.group(2).strip()
                vals = [parse_num(p) for p in parts[1:]]
                rows.append([sap_gl, desc] + vals)

    columns = [
        "SAP GL",
        "DESCRIPTION",
        "Currnt Year Openg B",
        "Debit.Bal",
        "Pro.Debit Bal",
        "Credit.Bal",
        "Pro.Credit Bal",
        "Net Balance",
    ]
    df = pd.DataFrame(rows, columns=columns)
    meta["Total GL Accounts"] = len(df)
    return df, meta


def apply_tb_analytics(df: pd.DataFrame) -> pd.DataFrame:
    """Add S, Category, and Bank Type columns."""
    out = df.copy()
    gl_series = out["SAP GL"].astype("int64")
    gl_str = gl_series.astype(str)

    # a) First digit from left
    out["S"] = gl_str.str[0].astype(int)

    # b) & c) Category mapping with 10-digit > 2510000000 override to Bank
    s_map = {
        1: "Liability",
        2: "Asset",
        4: "Income",
        5: "Expense",
        6: "CR-BBNL",
        9: "Remitt",
    }
    out["Category"] = out["S"].map(s_map).fillna("Other")
    is_bank_10d = (gl_str.str.len() == 10) & (gl_series > 2510000000)
    out.loc[is_bank_10d, "Category"] = "Bank"

    # d) Collection / Operation / Clearing classification
    out["Bank Type"] = ""
    is_op = gl_series.between(2521600890, 2521600894)
    is_clg = gl_series.isin([2510000097, 2510000099])
    is_coll = is_bank_10d & (~is_op) & (~is_clg)

    out.loc[is_op, "Bank Type"] = "OP"
    out.loc[is_clg, "Bank Type"] = "CLG"
    out.loc[is_coll, "Bank Type"] = "COLL"
    return out


def apply_deeper_analytics(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure base analytics exist, then add Rev and Rev Status columns."""
    out = df.copy()
    if "Bank Type" not in out.columns:
        out = apply_tb_analytics(out)

    # a) For each COLL row: SAP GL - last digit of SAP GL
    out["Rev"] = pd.NA
    coll_mask = out["Bank Type"] == "COLL"
    coll_gls = out.loc[coll_mask, "SAP GL"].astype("int64")
    out.loc[coll_mask, "Rev"] = (coll_gls - (coll_gls % 10)).astype("Int64")

    # b) Duplicate check on Rev column: Duplicate -> OK, Single -> CHECK
    out["Rev Status"] = ""
    rev_non_null = out.loc[coll_mask, "Rev"]
    counts = rev_non_null.value_counts()
    dup_flags = rev_non_null.map(lambda x: "OK" if counts.get(x, 0) > 1 else "CHECK")
    out.loc[coll_mask, "Rev Status"] = dup_flags
    return out


def build_excel_bytes(df: pd.DataFrame, meta: dict) -> bytes:
    """Generate polished XLSX with SAP GL as General format and live SUM totals."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Trial Balance"

    HEADER_FILL = PatternFill("solid", fgColor="1F3864")
    HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ZEBRA_FILL = PatternFill("solid", fgColor="F4F6F9")
    WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
    TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
    DATA_FONT = Font(name="Calibri", size=10, color="1A1A1A")
    TOTAL_FONT = Font(name="Calibri", size=10, bold=True, color="1F3864")
    CHECK_FILL = PatternFill("solid", fgColor="FCE4D6")
    OK_FILL = PatternFill("solid", fgColor="E2EFDA")

    thin = Side(style="thin", color="D0D7DE")
    med_navy = Side(style="medium", color="1F3864")
    DATA_BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
    HEADER_BORDER = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)
    TOTAL_BORDER = Border(left=thin, right=thin, top=med_navy, bottom=Side(style="double", color="1F3864"))

    headers = list(df.columns)
    num_cols = {
        "Currnt Year Openg B",
        "Debit.Bal",
        "Pro.Debit Bal",
        "Credit.Bal",
        "Pro.Credit Bal",
        "Net Balance",
    }
    center_cols = {"SAP GL", "S", "Category", "Bank Type", "Rev", "Rev Status"}
    num_fmt = '#,##0.00;-#,##0.00;"0.00"'

    # Header row
    ws.append(headers)
    ws.row_dimensions[1].height = 28
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = HEADER_BORDER
        if h == "DESCRIPTION":
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        elif h in center_cols:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Data rows
    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=2):
        clean_row = [None if pd.isna(v) else (int(v) if headers[i] in {"SAP GL", "S", "Rev"} else v) for i, v in enumerate(row)]
        ws.append(clean_row)
        ws.row_dimensions[r_idx].height = 18
        base_fill = ZEBRA_FILL if r_idx % 2 == 1 else WHITE_FILL
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = base_fill
            cell.font = DATA_FONT
            cell.border = DATA_BORDER
            if h == "SAP GL":
                cell.number_format = "General"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h in {"S", "Rev"}:
                cell.number_format = "General"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif h == "DESCRIPTION":
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif h in num_cols:
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if h == "Rev Status":
                    if cell.value == "CHECK":
                        cell.fill = CHECK_FILL
                    elif cell.value == "OK":
                        cell.fill = OK_FILL

    # Total row
    total_row_idx = len(df) + 2
    ws.row_dimensions[total_row_idx].height = 22
    ws.cell(row=total_row_idx, column=1, value="TOTAL").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=total_row_idx, column=2, value=f"{len(df)} GL Accounts").alignment = Alignment(horizontal="left", vertical="center")
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=total_row_idx, column=c_idx)
        cell.fill = TOTAL_FILL
        cell.font = TOTAL_FONT
        cell.border = TOTAL_BORDER
        if h in num_cols:
            col_letter = get_column_letter(c_idx)
            cell.value = f"=SUM({col_letter}2:{col_letter}{total_row_idx - 1})"
            cell.number_format = num_fmt
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # Auto-fit column widths generously
    for c_idx, h in enumerate(headers, start=1):
        col_letter = get_column_letter(c_idx)
        max_len = len(str(h))
        for val in df[h].dropna():
            s = f"{val:,.2f}" if isinstance(val, float) and h in num_cols else str(val)
            if len(s) > max_len:
                max_len = len(s)
        if h == "DESCRIPTION":
            ws.column_dimensions[col_letter].width = max(max_len + 4, 48)
        elif h in num_cols:
            ws.column_dimensions[col_letter].width = max(max_len + 5, 22)
        else:
            ws.column_dimensions[col_letter].width = max(max_len + 4, 13)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{total_row_idx - 1}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # Report Info metadata sheet
    ws_info = wb.create_sheet(title="Report Info")
    info_items = [("Field", "Value")] + list(meta.items())
    for r_i, (k, v) in enumerate(info_items, start=1):
        c1 = ws_info.cell(row=r_i, column=1, value=k)
        c2 = ws_info.cell(row=r_i, column=2, value=v)
        if r_i == 1:
            c1.fill = HEADER_FILL; c2.fill = HEADER_FILL
            c1.font = HEADER_FONT; c2.font = HEADER_FONT
            c1.border = HEADER_BORDER; c2.border = HEADER_BORDER
        else:
            f_fill = ZEBRA_FILL if r_i % 2 == 1 else WHITE_FILL
            c1.fill = f_fill; c2.fill = f_fill
            c1.font = Font(name="Calibri", size=10, bold=True, color="1F3864")
            c2.font = DATA_FONT
            c1.border = DATA_BORDER; c2.border = DATA_BORDER
        ws_info.row_dimensions[r_i].height = 20
    ws_info.column_dimensions["A"].width = 22
    ws_info.column_dimensions["B"].width = 38

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def output_filename_from_upload(uploaded_name: str) -> str:
    stem, _ = os.path.splitext(uploaded_name)
    clean_stem = re.sub(r"\s+", "_", stem.strip())
    return f"{clean_stem}_Refined.xlsx"


# ---------------- UI ----------------
st.title("SAP Trial Balance Refiner & Analytics")
st.caption("Upload the raw SAP `.xls` Trial Balance export to clean, split GL & Description, run analytics, and download as `.xlsx`.")

uploaded = st.file_uploader("Upload SAP Trial Balance (.xls)", type=["xls", "txt"])

if uploaded is not None:
    file_sig = (uploaded.name, uploaded.size)
    if st.session_state.get("file_sig") != file_sig:
        df_base, meta = parse_sap_tb(uploaded.getvalue())
        st.session_state["file_sig"] = file_sig
        st.session_state["df_current"] = df_base
        st.session_state["meta"] = meta
        st.session_state["analytics_stage"] = "Refined"

    col_btn1, col_btn2, col_btn3 = st.columns([1.2, 1.2, 2])
    with col_btn1:
        if st.button("Run Trial Balance Analytics", use_container_width=True):
            st.session_state["df_current"] = apply_tb_analytics(st.session_state["df_current"])
            st.session_state["analytics_stage"] = "Trial Balance Analytics"

    with col_btn2:
        if st.button("Run Deeper Analytics", use_container_width=True):
            st.session_state["df_current"] = apply_deeper_analytics(st.session_state["df_current"])
            st.session_state["analytics_stage"] = "Deeper Analytics"

    df_view = st.session_state["df_current"]
    meta = st.session_state["meta"]
    out_name = output_filename_from_upload(uploaded.name)
    xlsx_bytes = build_excel_bytes(df_view, meta)

    with col_btn3:
        st.download_button(
            label=f"Download {out_name}",
            data=xlsx_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    # Quick reconciliation metrics
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("GL Accounts", f"{len(df_view):,}")
    m2.metric("Debit.Bal Sum", f"{df_view['Debit.Bal'].sum():,.2f}")
    m3.metric("Credit.Bal Sum", f"{df_view['Credit.Bal'].sum():,.2f}")
    m4.metric("Net Balance Sum", f"{df_view['Net Balance'].sum():,.2f}")

    st.subheader(f"Preview — {st.session_state['analytics_stage']}")
    st.dataframe(df_view, use_container_width=True, hide_index=True)
else:
    st.info("Upload your SAP Trial Balance `.xls` file above to begin.")
