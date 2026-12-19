import gc
import io
import os
from collections import OrderedDict
import re
import html as _html
import zipfile
import datetime
import lxml.etree as ET
import numpy as np
import pandas as pd
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference

st.set_page_config(
    page_title="Trackon Ops — Network Utilization & Payment Status",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ------------------------------------------------------------------
# CRISP EXECUTIVE WHITE THEME + CENTERED TABLE STYLING
# ------------------------------------------------------------------
st.markdown(
    """
    <style>
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
    }
    [data-testid="stSidebar"] {
        background-color: #F8FAFC !important;
        border-right: 1px solid #E2E8F0 !important;
    }
    .block-container {
        padding-top: 3.6rem !important;
        padding-bottom: 1.5rem !important;
        max-width: 98% !important;
    }
    h1, h2, h3 {
        color: #1B365D !important;
        font-weight: 700 !important;
        letter-spacing: -0.01em;
    }
    [data-testid="stMetric"] {
        background-color: #F8FAFC !important;
        border: 1px solid #E2E8F0 !important;
        border-left: 4px solid #1B365D !important;
        border-radius: 8px !important;
        padding: 12px 14px !important;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
    }
    [data-testid="stMetricLabel"] {
        color: #475569 !important;
        font-size: 0.82rem !important;
        font-weight: 600 !important;
    }
    [data-testid="stMetricValue"] {
        color: #0F172A !important;
        font-size: 1.45rem !important;
        font-weight: 700 !important;
    }
    label, .stSelectbox label, .stTextInput label, .stToggle label, p {
        color: #1E293B !important;
        font-weight: 600 !important;
    }
    button[kind="primary"], button[kind="primary"] p,
    [data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primary"] p {
        color: #FFFFFF !important;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        border-bottom: 2px solid #CBD5E1;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: #F1F5F9 !important;
        border: 1px solid #CBD5E1 !important;
        border-bottom: none !important;
        border-radius: 6px 6px 0 0 !important;
        padding: 8px 14px !important;
        color: #1E293B !important;
        font-weight: 600 !important;
    }
    .stTabs [data-baseweb="tab"] p {
        color: #1E293B !important;
    }
    .stTabs [aria-selected="true"] {
        background-color: #1B365D !important;
        color: #FFFFFF !important;
        border-color: #1B365D !important;
    }
    .stTabs [aria-selected="true"] p {
        color: #FFFFFF !important;
    }
    /* Crisp Executive Frame around st.dataframe */
    [data-testid="stDataFrame"] {
        border: 1.5px solid #94A3B8 !important;
        border-top: 3px solid #1B365D !important;
        border-radius: 8px !important;
        overflow: hidden !important;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06) !important;
    }
    /* Attractive Centered Bordered Executive HTML Tables */
    .exec-tbl-wrap {
        width: 100%;
        overflow-x: auto;
        overflow-y: auto;
        border: 1.5px solid #94A3B8;
        border-top: 3px solid #1B365D;
        border-radius: 8px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06);
        background: #FFFFFF;
        margin-bottom: 10px;
    }
    .exec-tbl {
        width: 100%;
        border-collapse: collapse;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        font-size: 13px;
        color: #0F172A;
    }
    .exec-tbl thead th {
        position: sticky;
        top: 0;
        z-index: 3;
        background-color: #1B365D;
        color: #FFFFFF;
        font-weight: 700;
        text-align: center;
        padding: 10px 10px;
        border: 1px solid #334155;
        white-space: nowrap;
    }
    .exec-tbl tbody td {
        text-align: center;
        padding: 8px 10px;
        border: 1px solid #CBD5E1;
        white-space: nowrap;
    }
    .exec-tbl tbody tr.gt-row td {
        position: sticky;
        top: 37px;
        z-index: 2;
        background-color: #E2E8F0 !important;
        color: #0F172A !important;
        font-weight: 800 !important;
        border-top: 2px solid #1B365D !important;
        border-bottom: 2px solid #1B365D !important;
    }
    .exec-tbl tbody tr:nth-child(even) td {
        background-color: #F8FAFC;
    }
    .exec-tbl tbody tr:hover td {
        background-color: #EFF6FF !important;
    }
    .exec-tbl tbody tr.gt-row:hover td {
        background-color: #CBD5E1 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

SOUTH_ROS = ["BLRRO", "CHIRO", "COKRO", "HYDRO"]
DAYWISE_CATS = ["Regional LH", "Feeder", "OFD", "PickUp", "Pickup", "CO-LOADER", "Co-Loader", "Local"]
PRIO_MAP = {"National LH": 1, "Zonal LH": 2, "Regional LH": 3, "Feeder": 4, "CO-LOADER": 5, "OFD": 6, "PickUp": 7}


def map_lh_group(val):
    s = str(val or "").strip().upper()
    if "NATIONAL" in s:
        return "National"
    if "ZONAL" in s:
        return "Zonal"
    if "REGIONAL" in s:
        return "Regional"
    return "Feeder"


def _south_ro_of_trip(row):
    for col in ("Origin_RO", "Dest_RO", "VendorRO"):
        v = str(row.get(col, "")).strip().upper()
        if v in SOUTH_ROS:
            return v
    return str(row.get("Origin_RO", "UNKNOWN")).strip().upper()



# ------------------------------------------------------------------
# UNIVERSAL GRAND TOTAL ROW HELPER (2ND ROW BELOW HEADER)
# ------------------------------------------------------------------
def _is_gt_val(val):
    return str(val or "").strip().upper() == "GRAND TOTAL"


def add_grand_total_row(df, overrides=None, skip_cols=None):
    """Prepend a crisp GRAND TOTAL row as row 0 (2nd row right below header) with exact weighted KPIs."""
    if df is None or df.empty:
        return df
    if _is_gt_val(df.iloc[0, 0]):
        return df

    ov = dict(overrides or {})
    sk = set(skip_cols or [])
    gt = {}
    first_col = df.columns[0]
    gt[first_col] = "GRAND TOTAL"

    for col in df.columns[1:]:
        if col in ov:
            gt[col] = ov[col]
            continue
        if col in sk:
            gt[col] = np.nan if pd.api.types.is_numeric_dtype(df[col]) else ""
            continue
        if pd.api.types.is_numeric_dtype(df[col]) and not pd.api.types.is_bool_dtype(df[col]):
            cl = str(col).lower()
            s_num = pd.to_numeric(df[col], errors="coerce").dropna()
            if ("util" in cl and "status" not in cl) or (cl == "cpk" or cl.startswith("cpk ")) or ("per trip cost" in cl):
                gt[col] = 0.0
            elif "avg " in cl or "days pending" in cl:
                gt[col] = round(float(s_num.mean()), 1) if not s_num.empty else 0.0
            elif "max " in cl:
                gt[col] = int(round(float(s_num.max()))) if not s_num.empty else 0
            elif cl == "min rate (rs)":
                gt[col] = int(round(float(s_num.min()))) if not s_num.empty else 0
            elif cl in ("max rate (rs)", "rate gap (rs)"):
                gt[col] = int(round(float(s_num.max()))) if not s_num.empty else 0
            elif cl in ("rate", "cap (kg)", "erp rate", "contract rate (₹)"):
                gt[col] = int(round(float(s_num.mean()))) if not s_num.empty else 0
            else:
                s_val = float(s_num.sum()) if not s_num.empty else 0.0
                gt[col] = int(round(s_val)) if pd.api.types.is_integer_dtype(df[col]) else round(s_val, 2)
        else:
            gt[col] = ""

    # Auto-compute exact weighted Util %, CPK, and Per Trip Cost if not overridden
    wt_col = next((c for c in ("Total Wt (kg)", "Carried Wt (kg)", "Total_Wt") if c in df.columns), None)
    cap_col = next((c for c in ("Total Cap (kg)", "Cap (kg)", "Total_Cap") if c in df.columns and (c != "Cap (kg)" or "Total Cap (kg)" not in df.columns)), None)
    cost_col = next((c for c in ("Total Cost", "Day Cost (₹)", "Trip Cost (₹)", "Total_Cost") if c in df.columns), None)
    trip_col = next((c for c in ("Trips", "Days / Trips") if c in df.columns), None)

    tot_wt = float(pd.to_numeric(df[wt_col], errors="coerce").fillna(0).sum()) if wt_col else 0.0
    tot_cap = float(pd.to_numeric(df[cap_col], errors="coerce").fillna(0).sum()) if cap_col else 0.0
    tot_cost = float(pd.to_numeric(df[cost_col], errors="coerce").fillna(0).sum()) if cost_col else 0.0
    tot_trips = float(pd.to_numeric(df[trip_col], errors="coerce").fillna(0).sum()) if trip_col else 0.0

    for u_col in ("Util %", "Util_Pct"):
        if u_col in df.columns and u_col not in ov and tot_cap > 0:
            gt[u_col] = round(tot_wt / tot_cap * 100.0, 1)
    for c_col in ("CPK", "CPK (₹/kg)"):
        if c_col in df.columns and c_col not in ov and tot_wt > 0:
            gt[c_col] = round(tot_cost / tot_wt, 2)
    if "Per Trip Cost" in df.columns and "Per Trip Cost" not in ov and tot_trips > 0:
        gt["Per Trip Cost"] = int(round(tot_cost / tot_trips))
    if "Cap (kg)" in df.columns and "Cap (kg)" not in ov and pd.api.types.is_numeric_dtype(df["Cap (kg)"]) and tot_trips > 0 and tot_cap > 0:
        gt["Cap (kg)"] = int(round(tot_cap / tot_trips))

    gt_df = pd.DataFrame([gt], columns=df.columns)
    return pd.concat([gt_df, df], ignore_index=True)


def add_invoice_grand_total(disp_df, full_df=None):
    """Prepend exact GRAND TOTAL row to a formatted invoice table (using full_df totals when capped on screen)."""
    if disp_df is None or disp_df.empty:
        return disp_df
    src_df = full_df if (full_df is not None and not full_df.empty) else disp_df
    ov = {}
    if "Bill No." in disp_df.columns:
        ov["Bill No."] = f"{len(src_df):,} Bills"
    if full_df is not None and not full_df.empty:
        if "Bill Amount (₹)" in disp_df.columns and "Amount" in full_df.columns:
            ov["Bill Amount (₹)"] = int(pd.to_numeric(full_df["Amount"], errors="coerce").fillna(0).sum())
        if "Net Payable (₹)" in disp_df.columns and "Net Payable Amount" in full_df.columns:
            ov["Net Payable (₹)"] = int(pd.to_numeric(full_df["Net Payable Amount"], errors="coerce").fillna(0).sum())
        if "Balance Payable (₹)" in disp_df.columns and "Balance Payable Amount" in full_df.columns:
            ov["Balance Payable (₹)"] = int(pd.to_numeric(full_df["Balance Payable Amount"], errors="coerce").fillna(0).sum())
        if "Days Pending" in disp_df.columns and "Days Pending" in full_df.columns:
            _np = full_df[full_df["Status_Clean"] != "PAID"] if "Status_Clean" in full_df.columns else full_df
            ov["Days Pending"] = int(round(float(_np["Days Pending"].mean()))) if not _np.empty else 0
    return add_grand_total_row(disp_df, overrides=ov)


def _highlight_gt_row_styler(row):
    if _is_gt_val(row.iloc[0]):
        return ["background-color: #E2E8F0; color: #0F172A; font-weight: 800; border-top: 2px solid #1B365D; border-bottom: 2px solid #1B365D; text-align: center;"] * len(row)
    return [""] * len(row)


# ------------------------------------------------------------------
# COLOR HIGHLIGHTING + CENTER ALIGNMENT
# ------------------------------------------------------------------
def _style_util(val):
    try:
        v = float(val)
        if np.isnan(v):
            return "text-align: center;"
        if v < 35.0:
            return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
        if v < 60.0:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
        if v < 80.0:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 700; text-align: center;"
    except Exception:
        return "text-align: center;"


def _style_cpk(val):
    try:
        v = float(val)
        if np.isnan(v):
            return "text-align: center;"
        if v > 5.0:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
        if v > 3.5:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
    except Exception:
        return "text-align: center;"


def _style_status(val):
    s = str(val or "").upper()
    if "CRITICAL" in s or "FAIL" in s or "LOW" in s:
        return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
    if "WATCH" in s:
        return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"
    if "GOOD" in s or "STAR" in s:
        return "background-color: #DCFCE7; color: #166534; font-weight: 700; text-align: center;"
    return "text-align: center;"


def _style_saving(val):
    try:
        v = float(val)
        if np.isnan(v):
            return "text-align: center;"
        if v >= 50000:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
        if v >= 20000:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 700; text-align: center;"
        return "text-align: center;"
    except Exception:
        return "text-align: center;"


def _style_fails(val):
    try:
        v = float(val)
        if np.isnan(v):
            return "text-align: center;"
        if v >= 20:
            return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
        if v > 0:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 700; text-align: center;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
    except Exception:
        return "text-align: center;"


def _styler_map(styler, fn, subset):
    return styler.map(fn, subset=subset) if hasattr(styler, "map") else styler.applymap(fn, subset=subset)


def style_table(df, util_cols=None, cpk_cols=None, status_cols=None, saving_cols=None, fail_cols=None, fmt_map=None):
    styler = df.style.set_properties(**{"text-align": "center"})
    styler = styler.set_table_styles([{"selector": "th", "props": [("text-align", "center")]}])
    for cols, fn in [
        (util_cols, _style_util),
        (cpk_cols, _style_cpk),
        (status_cols, _style_status),
        (saving_cols, _style_saving),
        (fail_cols, _style_fails),
    ]:
        if cols:
            for c in cols:
                if c in df.columns:
                    styler = _styler_map(styler, fn, subset=[c])

    # Highlight GRAND TOTAL row (2nd row right below header)
    styler = styler.apply(_highlight_gt_row_styler, axis=1)

    # Auto-format EVERY numeric column so pandas NEVER prints 24.000000 anywhere!
    auto_fmt = {}
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]) and not pd.api.types.is_bool_dtype(df[col]):
            cl = str(col).lower()
            if "util" in cl and "status" not in cl:
                auto_fmt[col] = "{:.1f}%"
            elif cl == "cpk" or cl.startswith("cpk "):
                auto_fmt[col] = "₹{:.2f}"
            elif any(k in cl for k in ("cost", "rate", "saving", "gap")):
                auto_fmt[col] = "₹{:,.0f}"
            else:
                auto_fmt[col] = "{:.1f}" if "avg days" in cl else "{:,.0f}"
    if fmt_map:
        for k, v in fmt_map.items():
            if k in df.columns:
                auto_fmt[k] = v
    if auto_fmt:
        styler = styler.format(auto_fmt, na_rep="-")
    return styler

def render_exec_html_table(df, height=340, util_cols=None, cpk_cols=None, status_cols=None, saving_cols=None, fail_cols=None):
    """Render an attractive, 100% centered, solidly bordered executive HTML table with sticky navy headers."""
    if df is None or df.empty:
        st.info("No data available.")
        return
    import html as _html

    u_set = set(util_cols or [])
    c_set = set(cpk_cols or [])
    s_set = set(status_cols or [])
    sv_set = set(saving_cols or [])
    f_set = set(fail_cols or [])

    ths = "".join(f"<th>{_html.escape(str(col))}</th>" for col in df.columns)
    rows_html = []
    for _, row in df.iterrows():
        is_gt = _is_gt_val(row.iloc[0])
        tds = []
        for col in df.columns:
            val = row[col]
            cl = str(col).lower()
            style_str = ""
            if not is_gt:
                if col in u_set:
                    style_str = _style_util(val)
                elif col in c_set:
                    style_str = _style_cpk(val)
                elif col in s_set:
                    style_str = _style_status(val)
                elif col in sv_set:
                    style_str = _style_saving(val)
                elif col in f_set:
                    style_str = _style_fails(val)

            if pd.isna(val):
                disp = "-"
            elif isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
                fv = float(val)
                if "util" in cl and "status" not in cl:
                    disp = f"{fv:.1f}%"
                elif cl == "cpk" or cl.startswith("cpk "):
                    disp = f"₹{fv:.2f}"
                elif any(k in cl for k in ("cost", "rate", "saving", "gap")):
                    disp = f"₹{fv:,.0f}"
                else:
                    disp = f"{fv:,.0f}"
            else:
                disp = str(val)

            if style_str:
                tds.append(f'<td style="{style_str}">{_html.escape(disp)}</td>')
            else:
                tds.append(f"<td>{_html.escape(disp)}</td>")
        tr_cls = ' class="gt-row"' if is_gt else ""
        rows_html.append(f"<tr{tr_cls}>" + "".join(tds) + "</tr>")

    max_h = min(int(height), 56 + 37 * len(df))
    tbl_html = (
        f'<div class="exec-tbl-wrap" style="max-height:{max_h}px;">'
        f'<table class="exec-tbl"><thead><tr>{ths}</tr></thead>'
        f'<tbody>{"".join(rows_html)}</tbody></table></div>'
    )
    st.markdown(tbl_html, unsafe_allow_html=True)



# ------------------------------------------------------------------
# STYLISH SINGLE-TAB EXCEL 2013 WRITER
# ------------------------------------------------------------------
def _write_styled_sheet_2013(writer, df_in, sheet_name, title_txt):
    wb = writer.book
    safe_name = str(sheet_name)[:31]
    ws = wb.add_worksheet(safe_name)
    writer.sheets[safe_name] = ws

    f_title = wb.add_format({"bold": True, "font_size": 13, "font_color": "#FFFFFF", "bg_color": "#1B365D", "align": "center", "valign": "vcenter"})
    f_hdr   = wb.add_format({"bold": True, "font_size": 10, "font_color": "#FFFFFF", "bg_color": "#1B365D", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter", "text_wrap": True})
    f_txt   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter"})
    f_int   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    f_dec   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "#,##0.0"})
    f_inr   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "₹#,##0"})
    f_cpk   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "₹#,##0.00", "bold": True})
    f_pct   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "0.0%", "bold": True})
    f_txt_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter"})
    f_int_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    f_inr_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "₹#,##0"})
    f_cpk_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "₹#,##0.00", "bold": True})
    f_pct_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "0.0%", "bold": True})
    f_gt_txt = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter"})
    f_gt_int = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    f_gt_inr = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "₹#,##0"})
    f_gt_cpk = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "₹#,##0.00"})
    f_gt_pct = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "0.0%"})
    cf_fail = wb.add_format({"bg_color": "#FEE2E2", "font_color": "#991B1B", "bold": True})
    cf_warn = wb.add_format({"bg_color": "#FEF3C7", "font_color": "#92400E", "bold": True})
    cf_good = wb.add_format({"bg_color": "#DCFCE7", "font_color": "#166534", "bold": True})

    if df_in is None or df_in.empty:
        ws.write(0, 0, "No Data Available", f_hdr)
        return

    df = df_in.reset_index(drop=True).copy()
    ws.merge_range(0, 0, 0, max(len(df.columns) - 1, 0), title_txt, f_title)
    ws.set_row(0, 26)
    ws.set_row(1, 26)
    for ci, col_name in enumerate(df.columns):
        ws.write(1, ci, str(col_name), f_hdr)

    col_kinds = []
    for col_name in df.columns:
        c_low = str(col_name).lower()
        if "util" in c_low and "status" not in c_low:
            col_kinds.append("pct")
        elif c_low == "cpk" or c_low.startswith("cpk "):
            col_kinds.append("cpk")
        elif any(k in c_low for k in ("cost", "rate", "saving", "gap")):
            col_kinds.append("inr")
        else:
            col_kinds.append("int")

    has_gt = (len(df) > 0 and _is_gt_val(df.iloc[0, 0]))
    start_r = 2
    for ri, row_t in enumerate(df.itertuples(index=False, name=None), start=start_r):
        is_gt_r = (ri == start_r and has_gt)
        ws.set_row(ri, 24 if is_gt_r else 22)
        if is_gt_r:
            _ft, _fi, _fr, _fc, _fp = f_gt_txt, f_gt_int, f_gt_inr, f_gt_cpk, f_gt_pct
        else:
            is_z = (ri % 2 == 1)
            _ft, _fi, _fr, _fc, _fp = (f_txt_z, f_int_z, f_inr_z, f_cpk_z, f_pct_z) if is_z else (f_txt, f_int, f_inr, f_cpk, f_pct)
        for ci, val in enumerate(row_t):
            if val is None or (isinstance(val, float) and np.isnan(val)):
                ws.write(ri, ci, "", _ft)
            elif isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
                fv = float(val)
                kd = col_kinds[ci]
                if kd == "pct":
                    ws.write_number(ri, ci, fv / 100.0, _fp)
                elif kd == "cpk":
                    ws.write_number(ri, ci, fv, _fc)
                elif kd == "inr":
                    ws.write_number(ri, ci, fv, _fr)
                else:
                    ws.write_number(ri, ci, fv, _fi)
            else:
                ws.write(ri, ci, str(val), _ft)

    last_r = start_r + len(df) - 1
    cf_start_r = start_r + 1 if has_gt else start_r
    for ci, col_name in enumerate(df.columns):
        c_low = str(col_name).lower()
        max_l = max(len(str(col_name)), int(df.iloc[:, ci].fillna("").astype(str).str.len().max() or 8)) + 4
        ws.set_column(ci, ci, min(max(max_l, 12), 36))
        if last_r >= cf_start_r:
            if "util" in c_low and "status" not in c_low:
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": "<", "value": 0.6, "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": "between", "minimum": 0.6, "maximum": 0.7999, "format": cf_warn})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": ">=", "value": 0.8, "format": cf_good})
            elif c_low == "cpk" or c_low.startswith("cpk "):
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": ">", "value": 5.0, "format": cf_fail})
            elif "status" in c_low:
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "CRITICAL", "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "FAIL", "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "LOW", "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "GOOD", "format": cf_good})
            elif "saving" in c_low:
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": ">=", "value": 50000, "format": cf_fail})

    ws.autofilter(1, 0, last_r, max(len(df.columns) - 1, 0))
    ws.freeze_panes(3 if has_gt else 2, 0)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(1)




def disp_uni(df):
    """Clean display column names (zero underscores, all weights & capacities in kg)."""
    if df is None or df.empty:
        return df
    return df.rename(columns={
        "VehicleNo": "Vehicle No",
        "VendorBranch": "Route Pair / Branch",
        "Util_Pct": "Util %",
        "Total_Cost": "Total Cost",
        "VehicleModel": "Vehicle Model",
        "Cap": "Cap (kg)",
        "Total_Wt": "Total Wt (kg)",
        "Total_Cap": "Total Cap (kg)",
        "Units": "Days / Trips",
        "VendorRO": "RO",
        "LH_Group": "LH Group",
        "Primary_Type": "Primary Type",
        "ContractType": "Contract Type",
        "MCD_Wt": "MCD Wt (kg)",
        "OFD_Wt": "OFD Wt (kg)",
        "Pickup_Wt": "PickUp Wt (kg)",
        "Coloader_Wt": "Co-Load Wt (kg)",
    })


def build_filter_meta(sel_period, sel_ro, sel_branch, sel_lh, sel_route_pair, sel_direction, sel_model, q_search):
    parts_lbl = [sel_period]
    parts_tag = ["P1" if "Oct" in sel_period else ("P2" if "Nov" in sel_period else "2M")]
    if sel_ro != "ALL SOUTH":
        parts_lbl.append(f"RO: {sel_ro}")
        parts_tag.append(sel_ro)
    else:
        parts_tag.append("ALL_SOUTH")
    if sel_branch != "ALL BRANCHES":
        b_short = sel_branch.split("-")[0].strip()
        parts_lbl.append(f"Branch: {b_short}")
        parts_tag.append(b_short)
    if sel_lh != "ALL":
        parts_lbl.append(f"LH: {sel_lh}")
        parts_tag.append(sel_lh)
    if sel_route_pair != "ALL ROUTES":
        rp_short = re.sub(r"[^A-Za-z0-9-]+", "_", sel_route_pair).strip("_")[:22]
        parts_lbl.append(f"Route: {sel_route_pair}")
        parts_tag.append(rp_short)
    if sel_direction != "ALL DIRECTIONS":
        dir_short = re.sub(r"[^A-Za-z0-9]+", "_", sel_direction).strip("_")[:22]
        parts_lbl.append(f"Dir: {sel_direction}")
        parts_tag.append(dir_short)
    if sel_model != "ALL MODELS":
        m_short = re.sub(r"[^A-Za-z0-9]+", "_", sel_model).strip("_")[:18]
        parts_lbl.append(f"Model: {sel_model}")
        parts_tag.append(m_short)
    if q_search:
        q_short = re.sub(r"[^A-Za-z0-9]+", "_", q_search).strip("_")[:15]
        parts_lbl.append(f"Search: {q_search}")
        parts_tag.append(f"Q_{q_short}")
    return " | ".join(parts_lbl), "_".join(parts_tag)


def make_single_module_excel(sheets_dict):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        for sh_name, (df_obj, title_txt) in sheets_dict.items():
            _write_styled_sheet_2013(writer, df_obj, sh_name, title_txt)
    return buf.getvalue()

def format_raw_daily_logical(df_d, veh_set=None):
    """Return Daily Raw Data in clean logical order: key identity & KPIs upfront, weight splits & metadata at the back."""
    if df_d is None or df_d.empty:
        return pd.DataFrame()
    d = df_d.copy()
    if veh_set is not None:
        d = d[d["VehicleNo"].isin(veh_set)]
    if d.empty:
        return pd.DataFrame()
    if "Missing_Contract" in d.columns:
        d = d[~d["Missing_Contract"]].copy()
    if d.empty:
        return pd.DataFrame()

    # Important columns FIRST -> secondary columns at the BACK
    col_spec = [
        ("VehicleNo", "Vehicle No"),
        ("VendorRO", "RO"),
        ("VendorBranch", "Branch"),
        ("Date", "Date"),
        ("Day_Util_Pct", "Util %"),
        ("Day_CPK", "CPK (₹/kg)"),
        ("Calc_Cost", "Day Cost (₹)"),
        ("TotalWt", "Total Wt (kg)"),
        ("VehicleCapacity", "Cap (kg)"),
        ("ContractCost", "Contract Rate (₹)"),
        ("VendorName", "Vendor"),
        ("VehicleModel", "Vehicle Model"),
        ("Primary_Type", "Primary Type"),
        ("LH_Group", "LH Group"),
        ("ContractType", "Contract Type"),
        ("Period", "Period"),
        ("MCDWt", "MCD Wt (kg)"),
        ("OFDWt", "OFD Wt (kg)"),
        ("PickupWt", "PickUp Wt (kg)"),
        ("ColoaderWt", "Co-Load Wt (kg)"),
    ]
    keep = [c for c, _ in col_spec if c in d.columns]
    out = d[keep].rename(columns=dict(col_spec)).copy()
    for ic in ["Day Cost (₹)", "Total Wt (kg)", "Cap (kg)", "Contract Rate (₹)", "MCD Wt (kg)", "OFD Wt (kg)", "PickUp Wt (kg)", "Co-Load Wt (kg)"]:
        if ic in out.columns:
            out[ic] = pd.to_numeric(out[ic], errors="coerce").fillna(0).round(0).astype(int)
    if "Util %" in out.columns:
        out["Util %"] = pd.to_numeric(out["Util %"], errors="coerce").fillna(0.0).clip(lower=0.0).round(1)
    if "CPK (₹/kg)" in out.columns:
        out["CPK (₹/kg)"] = pd.to_numeric(out["CPK (₹/kg)"], errors="coerce").fillna(0.0).round(2)
    sort_cols = [c for c in ["Util %", "RO", "Vehicle No", "Date"] if c in out.columns]
    if sort_cols:
        out = out.sort_values(sort_cols, ascending=[True] * len(sort_cols))
    return out.reset_index(drop=True)


def format_raw_mcd_logical(df_m, veh_set=None, tripwise_only=False):
    """Return MCD Trip Raw Data in clean logical order: Route/Vehicle/Util/CPK/Cost/Wt upfront, metadata at the back."""
    if df_m is None or df_m.empty:
        return pd.DataFrame()
    m = df_m.copy()
    if tripwise_only:
        m = m[(m["Final_Type"].isin(["National LH", "Zonal LH"]) | (m["ContractType"].str.upper() == "FIXED PER TRIP")) & (m["Cost"] > 0) & (m["Cap"] > 0)]
    if veh_set is not None:
        m = m[m["VehicleNo"].isin(veh_set)]
    if m.empty:
        return pd.DataFrame()

    col_spec = [
        ("Route_Pair", "Route Pair"),
        ("Direction", "Direction"),
        ("VehicleNo", "Vehicle No"),
        ("Date", "Date"),
        ("Trip_Util_Pct", "Util %"),
        ("Trip_CPK", "CPK (₹/kg)"),
        ("Cost", "Trip Cost (₹)"),
        ("Wt", "Carried Wt (kg)"),
        ("Cap", "Cap (kg)"),
        ("VendorName", "Vendor"),
        ("Final_Type", "Segment"),
        ("Final_Route", "Full Route"),
        ("Origin_RO", "Origin RO"),
        ("Dest_RO", "Dest RO"),
        ("ContractType", "Contract Type"),
        ("Period", "Period"),
        ("RefNumber", "MCD Ref No"),
    ]
    keep = [c for c, _ in col_spec if c in m.columns]
    out = m[keep].rename(columns=dict(col_spec)).copy()
    for ic in ["Trip Cost (₹)", "Carried Wt (kg)", "Cap (kg)"]:
        if ic in out.columns:
            out[ic] = pd.to_numeric(out[ic], errors="coerce").fillna(0).round(0).astype(int)
    if "Util %" in out.columns:
        out["Util %"] = pd.to_numeric(out["Util %"], errors="coerce").fillna(0.0).clip(lower=0.0).round(1)
    if "CPK (₹/kg)" in out.columns:
        out["CPK (₹/kg)"] = pd.to_numeric(out["CPK (₹/kg)"], errors="coerce").fillna(0.0).round(2)
    sort_cols = [c for c in ["Util %", "Route Pair", "Date"] if c in out.columns]
    if sort_cols:
        out = out.sort_values(sort_cols, ascending=[True] * len(sort_cols))
    return out.reset_index(drop=True)


# ------------------------------------------------------------------
# SHARED SERVER-SIDE EXCEL LRU CACHE (50-100 CONCURRENT USERS SAFE)
# ------------------------------------------------------------------
@st.cache_resource
def _get_shared_excel_cache():
    return OrderedDict()


def _xl_cache_get(key):
    c = _get_shared_excel_cache()
    if key in c:
        c.move_to_end(key)
        return c[key]
    return None


def _xl_cache_put(key, data_bytes, max_entries=12):
    c = _get_shared_excel_cache()
    c[key] = data_bytes
    c.move_to_end(key)
    while len(c) > max_entries:
        c.popitem(last=False)
    gc.collect()


def _xl_cache_clear():
    c = _get_shared_excel_cache()
    c.clear()
    gc.collect()


def render_excel_download_box(col_w, label_short, file_name, sheets_builder_fn, cache_key, sig, btn_type="secondary"):
    """Memory-safe shared Excel builder: 50-100 users share 1 cached copy instead of duplicating RAM!"""
    full_k = ("NU", cache_key, sig)
    cached_bytes = _xl_cache_get(full_k)
    if cached_bytes is not None:
        col_w.download_button(
            f"⬇️ Download {label_short} (.xlsx)",
            data=cached_bytes,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            key=f"dl_{cache_key}",
        )
    else:
        if col_w.button(f"📥 Prepare {label_short} + Raw (.xlsx)", key=f"prep_{cache_key}", type=btn_type, width="stretch"):
            with st.spinner("Building Excel with Logical Raw Data..."):
                _xl_cache_put(full_k, make_single_module_excel(sheets_builder_fn()))
            st.rerun()



# ------------------------------------------------------------------
# FAST XML READER & DATA LOADERS
# ------------------------------------------------------------------
def fast_read_xlsx_sheet(file_source, sheet_name):
    with zipfile.ZipFile(file_source, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        rid = next((sh.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                    for sh in wb_xml.findall(".//m:sheet", ns) if sh.attrib.get("name") == sheet_name), None)
        if not rid:
            return pd.DataFrame()
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = next((rel.attrib.get("Target") for rel in rels_xml if rel.attrib.get("Id") == rid), None)
        if not target:
            return pd.DataFrame()
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            with z.open("xl/sharedStrings.xml") as f:
                for _, elem in ET.iterparse(f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"):
                    ss.append("".join(t.text or "" for t in elem.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")))
                    elem.clear()
        rows, col_map, headers, ncols = [], {}, None, 0
        def col_idx(ref):
            letters = "".join(c for c in ref if c.isalpha())
            if letters not in col_map:
                idx = 0
                for c in letters:
                    idx = idx * 26 + (ord(c.upper()) - ord("A") + 1)
                col_map[letters] = idx - 1
            return col_map[letters]
        with z.open(target) as f:
            for _, elem in ET.iterparse(f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
                vals = {}
                for c in elem:
                    r, t = c.attrib.get("r", ""), c.attrib.get("t", "")
                    v_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text
                        if t == "s":
                            val = ss[int(val)]
                        elif t == "b":
                            val = val == "1"
                        elif t not in ("str", "e"):
                            try:
                                fv = float(val)
                                val = int(fv) if fv.is_integer() else fv
                            except Exception:
                                pass
                    else:
                        is_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is")
                        val = "".join(x.text or "" for x in is_el.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")) if is_el is not None else None
                    if r:
                        vals[col_idx(r)] = val
                if headers is None:
                    ncols = max(vals.keys()) + 1 if vals else 0
                    headers = [vals.get(i, f"Col{i}") for i in range(ncols)]
                else:
                    rows.append([vals.get(i, None) for i in range(ncols)])
                elem.clear()
        return pd.DataFrame(rows, columns=headers)


def process_south_datasets(dly_list, det_list, rl_list, div30_vehicles=None):
    div30_set = {v.strip().upper() for v in (div30_vehicles or []) if v.strip()}
    dly = pd.concat(dly_list, ignore_index=True)
    det = pd.concat(det_list, ignore_index=True)
    rl = pd.concat(rl_list, ignore_index=True)

    for df_x in (dly, det):
        for col in ["VehicleNo", "VendorRO", "VendorName", "VendorBranch"]:
            if col in df_x.columns:
                df_x[col] = df_x[col].fillna("").astype(str).str.strip().str.upper()
        if "ContractType" in df_x.columns:
            df_x["ContractType"] = df_x["ContractType"].fillna("").astype(str).str.strip()

    if "VehicleModel" not in dly.columns:
        dly["VehicleModel"] = "UNKNOWN"
    dly["VehicleModel"] = dly["VehicleModel"].fillna("UNKNOWN").astype(str).str.strip().str.upper()
    dly.loc[dly["VehicleModel"].isin(["", "NAN", "NONE"]), "VehicleModel"] = "UNKNOWN"

    dly_s = dly[dly["VendorRO"].isin(SOUTH_ROS)].copy()
    det_s = det[det["VendorRO"].isin(SOUTH_ROS)].copy()
    det_s["Type_Clean"] = det_s["Type"].fillna("").astype(str).str.replace("MCD-", "", regex=False).str.strip()
    det_s["_prio"] = det_s["Type_Clean"].map(PRIO_MAP).fillna(99)

    vmap = det_s.sort_values("_prio").groupby(["Period", "VehicleNo"])["Type_Clean"].agg(
        Primary_Type="first", All_Types=lambda s: ", ".join(sorted(set(s)))
    ).reset_index()
    dly_s = dly_s.merge(vmap, on=["Period", "VehicleNo"], how="left")
    dly_s["Primary_Type"] = dly_s["Primary_Type"].fillna("OFD")

    for nc in ["VehicleCapacity", "ContractCost", "NoOftrips", "ColoaderWt", "OFDWt", "MCDWt", "PickupWt", "TotalWt", "TotalCost"]:
        dly_s[nc] = pd.to_numeric(dly_s.get(nc, 0), errors="coerce").fillna(0.0)

    ct_d = dly_s["ContractType"].str.upper()
    dly_s["Missing_Contract"] = ct_d.isin(["", "NAN", "NONE", "NULL"]) | (dly_s["VehicleCapacity"] <= 0) | (dly_s["ContractCost"] <= 0)
    d_div = np.where(dly_s["VehicleNo"].isin(div30_set), 30.0, 26.0)
    dly_s["Divisor_Days"] = np.where(ct_d == "FIXED PER MONTH", d_div.astype(int), np.where(ct_d == "FIXED PER DAY", 1, 0))
    dly_s["Calc_Cost"] = np.where(
        ct_d == "FIXED PER MONTH", (dly_s["ContractCost"] / d_div).round(2),
        np.where(ct_d == "FIXED PER DAY", dly_s["ContractCost"].round(2), dly_s["TotalCost"].round(2)),
    )
    dly_s["Day_Util_Pct"] = np.where(dly_s["VehicleCapacity"] > 0, (dly_s["TotalWt"] / dly_s["VehicleCapacity"] * 100.0).round(1), 0.0)
    dly_s["Day_CPK"] = np.where(dly_s["TotalWt"] > 0, (dly_s["Calc_Cost"] / dly_s["TotalWt"]).round(2), 0.0)
    dly_s["LH_Group"] = dly_s["Primary_Type"].apply(map_lh_group)

    mcd = det[det["Type"].fillna("").astype(str).str.startswith("MCD-")].copy()
    mcd["Ref_clean"] = mcd["RefNumber"].fillna("").astype(str).str.strip().str.upper()
    rl["MCD_clean"] = rl["MasterCDNo"].fillna("").astype(str).str.strip().str.upper()
    rl_keep = [c for c in ["MCD_clean", "LH_Type", "Route", "MCD_FromRO", "MCD_FromBranch", "MCD_ToRO", "MCD_ToBranch"] if c in rl.columns]
    mcd = mcd.merge(rl[rl_keep].drop_duplicates("MCD_clean"), left_on="Ref_clean", right_on="MCD_clean", how="left")
    mcd_s = mcd[mcd["MCD_FromRO"].isin(SOUTH_ROS) | mcd["MCD_ToRO"].isin(SOUTH_ROS) | mcd["VendorRO"].isin(SOUTH_ROS)].copy()

    mcd_s["Cap"] = pd.to_numeric(mcd_s["VehicleCapacity"], errors="coerce").fillna(0.0)
    mcd_s["Wt"] = pd.to_numeric(mcd_s["Weight"], errors="coerce").fillna(0.0)
    mcd_s["ContractCost_Raw"] = pd.to_numeric(mcd_s["ContractCost"], errors="coerce").fillna(0.0)
    mcd_s["Trips"] = 1.0
    mcd_s["Final_Type"] = mcd_s["LH_Type"].fillna(mcd_s["Type"].str.replace("MCD-", "", regex=False))
    mcd_s["Final_Route"] = mcd_s["Route"].fillna("LOCAL").astype(str).str.strip().str.upper()
    mcd_s["Origin"] = mcd_s["MCD_FromBranch"].fillna("").astype(str).str.strip().str.upper()
    mcd_s["Dest"] = mcd_s["MCD_ToBranch"].fillna("").astype(str).str.strip().str.upper()
    mcd_s["Origin_RO"] = mcd_s["MCD_FromRO"].fillna(mcd_s["VendorRO"]).astype(str).str.strip().str.upper()
    mcd_s["Dest_RO"] = mcd_s["MCD_ToRO"].fillna(mcd_s["VendorRO"]).astype(str).str.strip().str.upper()
    mcd_s["Route_Pair"] = [f"{min(o, d)}-{max(o, d)}" for o, d in zip(mcd_s["Origin"], mcd_s["Dest"])]
    mcd_s["Direction"] = mcd_s["Origin"] + " -> " + mcd_s["Dest"]
    mcd_s["South_RO"] = mcd_s.apply(_south_ro_of_trip, axis=1)

    ct_m = mcd_s["ContractType"].str.upper()
    m_div = np.where(mcd_s["VehicleNo"].isin(div30_set), 30.0, 26.0)
    day_t = mcd_s.groupby(["VehicleNo", "Date"])["Trips"].transform("sum").clip(lower=1)
    mcd_s["Cost"] = np.where(
        ct_m == "FIXED PER MONTH", ((mcd_s["ContractCost_Raw"] / m_div) * mcd_s["Trips"]) / day_t,
        np.where(ct_m == "FIXED PER DAY", (mcd_s["ContractCost_Raw"] * mcd_s["Trips"]) / day_t,
                 mcd_s["ContractCost_Raw"] * mcd_s["Trips"]),
    ).round(2)
    mcd_s["Trip_Util_Pct"] = np.where(mcd_s["Cap"] > 0, (mcd_s["Wt"] / mcd_s["Cap"] * 100.0).round(1), 0.0)
    mcd_s["Trip_CPK"] = np.where(mcd_s["Wt"] > 0, (mcd_s["Cost"] / mcd_s["Wt"]).round(2), 0.0)
    mcd_s["LH_Group"] = mcd_s["Final_Type"].apply(map_lh_group)
    return dly_s, mcd_s



CACHE_SCHEMA_VER = "v15_true_util_uncapped"


def ensure_south_schema(dly_s, mcd_s):
    """Guarantee every required column exists even if Streamlit cache or uploaded files differ."""
    dly_s = dly_s.copy() if isinstance(dly_s, pd.DataFrame) else pd.DataFrame()
    mcd_s = mcd_s.copy() if isinstance(mcd_s, pd.DataFrame) else pd.DataFrame()

    if not dly_s.empty:
        for col, default in [
            ("Period", "Unknown"), ("Date", ""), ("VehicleNo", ""), ("VendorRO", "UNKNOWN"),
            ("VendorBranch", "UNKNOWN"), ("VendorName", "UNKNOWN"), ("VehicleModel", "UNKNOWN"),
            ("Primary_Type", "OFD"), ("ContractType", ""),
        ]:
            if col not in dly_s.columns:
                dly_s[col] = default
            dly_s[col] = dly_s[col].fillna(default).astype(str).str.strip()
        for col in ["VehicleCapacity", "ContractCost", "NoOftrips", "ColoaderWt", "OFDWt", "MCDWt", "PickupWt", "TotalWt", "TotalCost", "Calc_Cost", "Day_Util_Pct", "Day_CPK"]:
            if col not in dly_s.columns:
                dly_s[col] = 0.0
            dly_s[col] = pd.to_numeric(dly_s[col], errors="coerce").fillna(0.0)
        if "Missing_Contract" not in dly_s.columns:
            ct_d = dly_s["ContractType"].str.upper()
            dly_s["Missing_Contract"] = ct_d.isin(["", "NAN", "NONE", "NULL"]) | (dly_s["VehicleCapacity"] <= 0) | (dly_s["ContractCost"] <= 0)
        else:
            dly_s["Missing_Contract"] = dly_s["Missing_Contract"].fillna(False).astype(bool)
        dly_s["Day_Util_Pct"] = dly_s["Day_Util_Pct"].clip(lower=0.0).round(1)
        dly_s["LH_Group"] = dly_s["Primary_Type"].apply(map_lh_group)

    if not mcd_s.empty:
        for col, default in [
            ("Period", "Unknown"), ("Date", ""), ("VehicleNo", ""), ("VendorRO", "UNKNOWN"),
            ("VendorBranch", "UNKNOWN"), ("VendorName", "UNKNOWN"), ("ContractType", ""),
            ("Final_Type", "Regional LH"), ("Final_Route", "LOCAL"), ("Origin", ""), ("Dest", ""),
            ("Origin_RO", "UNKNOWN"), ("Dest_RO", "UNKNOWN"), ("RefNumber", ""),
        ]:
            if col not in mcd_s.columns:
                mcd_s[col] = default
            mcd_s[col] = mcd_s[col].fillna(default).astype(str).str.strip()
        for col in ["Cap", "Wt", "ContractCost_Raw", "Trips", "Cost", "Trip_Util_Pct", "Trip_CPK"]:
            if col not in mcd_s.columns:
                mcd_s[col] = 1.0 if col == "Trips" else 0.0
            mcd_s[col] = pd.to_numeric(mcd_s[col], errors="coerce").fillna(1.0 if col == "Trips" else 0.0)
        if "Route_Pair" not in mcd_s.columns:
            mcd_s["Route_Pair"] = [f"{min(o, d)}-{max(o, d)}" for o, d in zip(mcd_s["Origin"], mcd_s["Dest"])]
        else:
            mcd_s["Route_Pair"] = mcd_s["Route_Pair"].fillna("UNKNOWN").astype(str).str.strip()
        if "Direction" not in mcd_s.columns:
            mcd_s["Direction"] = mcd_s["Origin"] + " -> " + mcd_s["Dest"]
        else:
            mcd_s["Direction"] = mcd_s["Direction"].fillna("UNKNOWN").astype(str).str.strip()
        mcd_s["Trip_Util_Pct"] = mcd_s["Trip_Util_Pct"].clip(lower=0.0).round(1)
        mcd_s["South_RO"] = mcd_s.apply(_south_ro_of_trip, axis=1)
        mcd_s["LH_Group"] = mcd_s["Final_Type"].apply(map_lh_group)

    return dly_s, mcd_s


@st.cache_data(show_spinner=False, max_entries=3, ttl=3600)
def load_prebuilt_south_gz(div30_tuple, _v=CACHE_SCHEMA_VER):
    dly_s = pd.read_csv("south_daily.csv.gz", low_memory=False)
    mcd_s = pd.read_csv("south_mcd.csv.gz", low_memory=False)
    dly_s["LH_Group"] = dly_s["Primary_Type"].apply(map_lh_group)
    mcd_s["LH_Group"] = mcd_s["Final_Type"].apply(map_lh_group)
    mcd_s["South_RO"] = mcd_s.apply(_south_ro_of_trip, axis=1)
    div30_set = {v.strip().upper() for v in div30_tuple if v.strip()}
    if div30_set:
        ct_d = dly_s["ContractType"].fillna("").astype(str).str.strip().str.upper()
        d_div = np.where(dly_s["VehicleNo"].isin(div30_set), 30.0, 26.0)
        dly_s["Divisor_Days"] = np.where(ct_d == "FIXED PER MONTH", d_div.astype(int), np.where(ct_d == "FIXED PER DAY", 1, 0))
        dly_s["Calc_Cost"] = np.where(
            ct_d == "FIXED PER MONTH", (dly_s["ContractCost"] / d_div).round(2),
            np.where(ct_d == "FIXED PER DAY", dly_s["ContractCost"].round(2), dly_s["TotalCost"].round(2)),
        )
        dly_s["Day_CPK"] = np.where(dly_s["TotalWt"] > 0, (dly_s["Calc_Cost"] / dly_s["TotalWt"]).round(2), 0.0)
    return ensure_south_schema(dly_s, mcd_s)


@st.cache_data(show_spinner="Reading Uploaded ZIP File...", max_entries=2, ttl=1800)
def load_from_uploaded_zip(zip_bytes, div30_tuple, _v=CACHE_SCHEMA_VER):
    dly_list, det_list, rl_list = [], [], []
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as z:
        names = z.namelist()
        cpk_files = sorted([n for n in names if n.lower().endswith(".xlsx") and "cpk" in n.lower() and not os.path.basename(n).startswith("~$")])
        rl_files = sorted([n for n in names if n.lower().endswith(".xlsx") and "lookup" in n.lower() and not os.path.basename(n).startswith("~$")])
        for idx, cf in enumerate(cpk_files):
            folder_lbl = os.path.basename(os.path.dirname(cf)) or f"Period {idx+1}"
            lbl = "P1: 16 Oct - 16 Nov" if "oct" in folder_lbl.lower() else ("P2: 17 Nov - 17 Dec" if "nov" in folder_lbl.lower() else folder_lbl)
            b = io.BytesIO(z.read(cf))
            dly_list.append(fast_read_xlsx_sheet(b, "ContractVehicle_DailyReport").assign(Period=lbl))
            b.seek(0)
            det_list.append(fast_read_xlsx_sheet(b, "ContractVehicle_DetailReport").assign(Period=lbl))
        for idx, rf in enumerate(rl_files):
            folder_lbl = os.path.basename(os.path.dirname(rf)) or f"Period {idx+1}"
            lbl = "P1: 16 Oct - 16 Nov" if "oct" in folder_lbl.lower() else ("P2: 17 Nov - 17 Dec" if "nov" in folder_lbl.lower() else folder_lbl)
            rl_list.append(pd.read_excel(io.BytesIO(z.read(rf))).assign(Period=lbl))
    d_out, m_out = process_south_datasets(dly_list, det_list, rl_list, list(div30_tuple))
    return ensure_south_schema(d_out, m_out)


# ------------------------------------------------------------------
# UNIFIED HYBRID VEHICLE ENGINE (INCLUDES NATIONAL LH BLRSH-DELAP, CHIH-BWNDLH, HYDH-BWNDLH!)
# ------------------------------------------------------------------
@st.cache_data(show_spinner=False, max_entries=24, ttl=1800)
def build_unified_vehicle_table(dly_sub, mcd_sub, _v=CACHE_SCHEMA_VER):
    """
    Combines:
      1) Day-wise Fixed Month/Day vehicles from DailyReport (Regional, Feeder, OFD, PickUp, CO-LOADER)
      2) Trip-wise vehicles from MCD/RouteLookup (National LH, Zonal LH, and Fixed Per Trip Regional/Feeder)
    Guarantees 0 double-counting AND ensures National LH (BLRSH-DELAP, CHIH-BWNDLH, HYDH-BWNDLH) always appear!
    """
    parts = []

    # Part 1: Day-wise Fixed Month/Day from dly_sub
    if dly_sub is not None and not dly_sub.empty:
        dw = dly_sub[
            (~dly_sub["Missing_Contract"])
            & dly_sub["Primary_Type"].isin(DAYWISE_CATS)
            & dly_sub["ContractType"].str.upper().isin(["FIXED PER MONTH", "FIXED PER DAY"])
        ].copy()
        if not dw.empty:
            ded = dw.groupby(
                ["Period", "VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "LH_Group", "Primary_Type", "ContractType", "Date"],
                dropna=False,
            ).agg(
                Vendor=("VendorName", "first"), Cap=("VehicleCapacity", "max"), Rate=("ContractCost", "max"),
                MCDWt=("MCDWt", "sum"), OFDWt=("OFDWt", "sum"), PickupWt=("PickupWt", "sum"), ColoaderWt=("ColoaderWt", "sum"),
                TotalWt=("TotalWt", "sum"), TotalCost=("Calc_Cost", "max"),
            ).reset_index()
            # Sort by Period so "last" picks latest month's Primary_Type, Rate, Cap, Model if changed across 2 months
            ded = ded.sort_values(["Period", "Date"])
            g1 = ded.groupby(
                ["VendorRO", "VendorBranch", "VehicleNo"],
                dropna=False,
            ).agg(
                VehicleModel=("VehicleModel", "last"),
                LH_Group=("LH_Group", "last"),
                Primary_Type=("Primary_Type", "last"),
                ContractType=("ContractType", "last"),
                Vendor=("Vendor", "last"),
                Cap=("Cap", "median"),
                Rate=("Rate", "last"),
                Units=("Date", "nunique"),
                Total_Wt=("TotalWt", "sum"),
                Total_Cost=("TotalCost", "sum"),
                MCD_Wt=("MCDWt", "sum"),
                OFD_Wt=("OFDWt", "sum"),
                Pickup_Wt=("PickupWt", "sum"),
                Coloader_Wt=("ColoaderWt", "sum"),
            ).reset_index()
            g1["Total_Cap"] = g1["Cap"] * g1["Units"]
            g1["Mode"] = "Day-wise"
            parts.append(g1)

    # Part 2: Trip-wise (National LH, Zonal LH, and Fixed Per Trip Regional/Feeder) from mcd_sub
    if mcd_sub is not None and not mcd_sub.empty:
        tw = mcd_sub[
            (mcd_sub["Final_Type"].isin(["National LH", "Zonal LH"]) | (mcd_sub["ContractType"].str.upper() == "FIXED PER TRIP"))
            & (mcd_sub["Cost"] > 0)
            & (mcd_sub["Cap"] > 0)
        ].copy()
        if not tw.empty:
            tw["VehicleModel"] = tw["Cap"].round(0).astype(int).astype(str) + " kg (" + tw["Final_Type"].astype(str) + ")"
            tw["TotCap"] = tw["Cap"] * tw["Trips"]
            g2 = tw.groupby(
                ["South_RO", "Route_Pair", "VehicleNo", "VehicleModel", "LH_Group", "Final_Type", "ContractType"],
                dropna=False,
            ).agg(
                Vendor=("VendorName", "first"), Cap=("Cap", "median"), Rate=("ContractCost_Raw", "median"),
                Units=("Trips", "sum"), Total_Wt=("Wt", "sum"), Total_Cap=("TotCap", "sum"), Total_Cost=("Cost", "sum"),
            ).reset_index().rename(columns={"South_RO": "VendorRO", "Route_Pair": "VendorBranch", "Final_Type": "Primary_Type"})
            g2["MCD_Wt"] = g2["Total_Wt"]
            g2["OFD_Wt"] = 0.0
            g2["Pickup_Wt"] = 0.0
            g2["Coloader_Wt"] = 0.0
            g2["Mode"] = "Trip-wise"
            parts.append(g2)

    if not parts:
        return pd.DataFrame()

    df_all = pd.concat(parts, ignore_index=True)
    df_all["Util_Pct"] = np.where(df_all["Total_Cap"] > 0, (df_all["Total_Wt"] / df_all["Total_Cap"] * 100.0).round(1), 0.0)
    df_all["CPK"] = np.where(df_all["Total_Wt"] > 0, (df_all["Total_Cost"] / df_all["Total_Wt"]).round(2), 0.0)
    for ic in ["Cap", "Rate", "Units", "Total_Wt", "Total_Cap", "Total_Cost", "MCD_Wt", "OFD_Wt", "Pickup_Wt", "Coloader_Wt"]:
        if ic in df_all.columns:
            df_all[ic] = pd.to_numeric(df_all[ic], errors="coerce").fillna(0).round(0).astype(int)
    df_all["Status"] = np.where(
        df_all["Util_Pct"] < 35.0, "CRITICAL (<35%)",
        np.where(df_all["Util_Pct"] < 60.0, "LOW (<60%)",
                 np.where(df_all["Util_Pct"] >= 80.0, "GOOD (>=80%)", "WATCH (60-80%)")),
    )
    df_all = df_all.sort_values(["Util_Pct", "Total_Cost"], ascending=[True, False]).reset_index(drop=True)
    cols = [
        "VehicleNo", "VendorBranch", "Status", "Util_Pct", "CPK", "Total_Cost", "Rate", "Vendor",
        "VehicleModel", "Cap", "Total_Wt", "Total_Cap", "Units",
        "VendorRO", "LH_Group", "Primary_Type", "ContractType", "Mode",
        "MCD_Wt", "OFD_Wt", "Pickup_Wt", "Coloader_Wt",
    ]
    return df_all[cols]


@st.cache_data(show_spinner=False, max_entries=24, ttl=1800)
def build_rate_disparity_table(uni_df, _v=CACHE_SCHEMA_VER):
    if uni_df is None or uni_df.empty:
        return pd.DataFrame()
    dw = uni_df[uni_df["Mode"] == "Day-wise"].copy()
    if dw.empty:
        return pd.DataFrame()
    # Exclude obvious ERP rate typos (e.g. Fixed Per Month < Rs.15,000 for >=500kg vehicle like Thiruvalla Rs.2,000)
    is_erp_typo = dw["ContractType"].str.upper().eq("FIXED PER MONTH") & (dw["Cap"] >= 500) & (dw["Rate"] < 15000)
    dw = dw[~is_erp_typo].copy()
    if dw.empty:
        return pd.DataFrame()
    rows = []
    for (ro, br, mod, cap, ct), grp in dw.groupby(["VendorRO", "VendorBranch", "VehicleModel", "Cap", "ContractType"]):
        if len(grp) < 2:
            continue
        mn, mx = float(grp["Rate"].min()), float(grp["Rate"].max())
        gap_cut = 1000.0 if "Month" in str(ct) else 100.0
        if (mx - mn) >= gap_cut:
            above = grp[grp["Rate"] > mn]
            mult = 1.0 if "Month" in str(ct) else 26.0
            est_sav = float((above["Rate"] - mn).sum()) * mult
            min_ven = ", ".join(sorted(set(grp[grp["Rate"] == mn]["Vendor"].dropna().astype(str)))[:2])
            max_ven = ", ".join(sorted(set(grp[grp["Rate"] == mx]["Vendor"].dropna().astype(str)))[:2])
            costly_v = ", ".join(above.sort_values("Rate", ascending=False)["VehicleNo"].head(4).tolist())
            note = f"Verify if Rs.{mn:,.0f} is part-time/half-day rate before aligning {len(above)} veh(s)" if ("Month" in str(ct) and mn < 20000) else f"Align {len(above)} costly vehicle(s) to Rs.{mn:,.0f}"
            rows.append({
                "RO": ro, "Branch": br, "Vehicle Model": mod, "Cap (kg)": int(round(cap)),
                "Est Monthly Saving (Rs)": int(round(est_sav)), "Rate Gap (Rs)": int(round(mx - mn)),
                "Min Rate (Rs)": int(round(mn)), "Min Rate Vendor": min_ven,
                "Max Rate (Rs)": int(round(mx)), "Max Rate Vendor": max_ven,
                "Costly Count": len(above), "Total Vehs": len(grp),
                "Contract Type": ct, "Costly Vehicles": costly_v, "Action Note": note,
            })
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values("Est Monthly Saving (Rs)", ascending=False).reset_index(drop=True)


@st.cache_data(show_spinner=False, max_entries=24, ttl=1800)
def build_tripwise_pair_table(mcd_sub, _v=CACHE_SCHEMA_VER):
    if mcd_sub is None or mcd_sub.empty:
        return pd.DataFrame()
    tw = mcd_sub[(mcd_sub["Final_Type"].isin(["National LH", "Zonal LH"]) | (mcd_sub["ContractType"].str.upper() == "FIXED PER TRIP")) & (mcd_sub["Cost"] > 0) & (mcd_sub["Cap"] > 0)].copy()
    if tw.empty:
        return pd.DataFrame()
    tw["Cap_Int"] = tw["Cap"].round(0).astype(int)
    g = tw.groupby(["Final_Type", "Route_Pair", "Direction", "Cap_Int", "Origin_RO", "Dest_RO"], dropna=False).agg(
        Trips=("Trips", "sum"), Carried_Wt=("Wt", "sum"), Total_Cost=("Cost", "sum"),
        Vendors=("VendorName", lambda s: ", ".join(sorted(set(x for x in s if x))[:3])),
    ).reset_index()
    g["Total_Cap"] = g["Trips"] * g["Cap_Int"]
    g["Util_Pct"] = np.where(g["Total_Cap"] > 0, (g["Carried_Wt"] / g["Total_Cap"] * 100.0).round(1), 0.0)
    g["CPK"] = np.where(g["Carried_Wt"] > 0, (g["Total_Cost"] / g["Carried_Wt"]).round(2), 0.0)
    g["Per_Trip_Cost"] = np.where(g["Trips"] > 0, (g["Total_Cost"] / g["Trips"]).round(0), 0.0)
    g["Status"] = np.where(g["Util_Pct"] < 60.0, "FAIL (<60%)", np.where(g["Util_Pct"] >= 80.0, "GOOD (>=80%)", "WATCH (60-80%)"))
    for ic in ["Cap_Int", "Trips", "Carried_Wt", "Total_Cap", "Total_Cost", "Per_Trip_Cost"]:
        g[ic] = pd.to_numeric(g[ic], errors="coerce").fillna(0).round(0).astype(int)
    # Group UP & DOWN directions of each Route Pair together, ordered by worst Route Pair Util % first
    g["_pair_min_util"] = g.groupby("Route_Pair")["Util_Pct"].transform("min")
    g["_pair_tot_cost"] = g.groupby("Route_Pair")["Total_Cost"].transform("sum")
    g = g.sort_values(
        ["_pair_min_util", "_pair_tot_cost", "Route_Pair", "Direction", "Cap_Int"],
        ascending=[True, False, True, True, False],
    ).drop(columns=["_pair_min_util", "_pair_tot_cost"]).reset_index(drop=True)
    col_order = ["Route_Pair", "Direction", "Status", "Util_Pct", "CPK", "Per_Trip_Cost", "Total_Cost", "Cap_Int", "Trips", "Carried_Wt", "Total_Cap", "Final_Type", "Origin_RO", "Dest_RO", "Vendors"]
    return g[col_order]


# ==================================================================
# PAYMENT STATUS MODULE — HELPERS & ENGINE
# ==================================================================
BUCKET_LABELS = [
    "Payment Pending / Paid",
    "Draft",
    "Cost Control Pending",
    "Finance Pending",
    "Finance Hold",
]
STUCK_BUCKETS = ["Draft", "Cost Control Pending", "Finance Pending", "Finance Hold"]
EXCLUDED_STATUSES = {"CANCELLED", "DECLINED", "FAILED"}
CACHE_VER = "pay_v3_upper_filters_ageing"

# Default RO -> Zone mapping (used when Ro & Branch list is not present)
RO_ZONE_FALLBACK = {
    "BLRRO": "SOUTH", "CHIRO": "SOUTH", "COKRO": "SOUTH", "HYDRO": "SOUTH",
    "DELRO": "NORTH", "GGNRO": "NORTH", "HRYRO": "NORTH", "JPRRO": "NORTH",
    "LKORO": "NORTH", "UPWRO": "NORTH", "PBRO": "NORTH", "HPJRO": "NORTH", "HORO": "NORTH",
    "MUMRO": "WEST", "MAHRO": "WEST", "AMDRO": "WEST", "BHORO": "WEST", "NGPRO": "WEST",
    "CCURO": "EAST", "BBSRO": "EAST", "PATRO": "EAST", "GAURO": "EAST", "RNCRO": "EAST",
}


def map_pay_group(s):
    u = str(s or "").strip().upper()
    if u in ("PAID", "PAYMENT_PENDING"):
        return "Payment Pending / Paid"
    if u == "DRAFT":
        return "Draft"
    if u == "PENDING":
        return "Cost Control Pending"
    if u == "FINANCE_PENDING":
        return "Finance Pending"
    if u in ("FINANCE_HOLD", "HOLD"):
        return "Finance Hold"
    return "Other"


def _fmt_pct_cnt(cnt, tot):
    pct = (cnt / tot * 100.0) if tot > 0 else 0.0
    return f"{pct:.1f}% ({int(cnt):,})"


def _sort_months_desc(months):
    def _key(m):
        try:
            return pd.to_datetime(f"01-{m}", format="%d-%b-%Y")
        except Exception:
            return pd.Timestamp("1900-01-01")
    return sorted(set(months), key=_key, reverse=True)


# ------------------------------------------------------------------
# FAST XML XLSX READER (READS 110MB+ ALL_DATA.XLSX CLEANLY)
# ------------------------------------------------------------------
def fast_read_payment_xlsx(file_source):
    with zipfile.ZipFile(file_source, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        sh = wb_xml.find(".//m:sheet", ns)
        if sh is None:
            return pd.DataFrame()
        rid = sh.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = next((rel.attrib.get("Target") for rel in rels_xml if rel.attrib.get("Id") == rid), None)
        if not target:
            return pd.DataFrame()
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")

        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            with z.open("xl/sharedStrings.xml") as f:
                for _, elem in ET.iterparse(f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"):
                    ss.append("".join(t.text or "" for t in elem.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")))
                    elem.clear()

        keep_names = {
            "Invoice Id", "Bill No.", "Status", "Amount", "Net Payable Amount", "Balance Payable Amount",
            "Vendor Name", "ro_selection", "branch_name", "state_name", "Category",
            "Invoice Date", "start date", "end date", "Submitted At", "Approved_at", "Last Approved At",
            "Name", "Pending With", "TAT", "vehicle_no", "Utr Number",
            "Finance Revert Remarks 1", "Approver Revert Remarks", "Invoice remarks", "Approver Remarks",
            "hold.name", "hold.time",
        }
        col_map = {}
        def col_idx(ref):
            letters = "".join(c for c in ref if c.isalpha())
            if letters not in col_map:
                idx = 0
                for c in letters:
                    idx = idx * 26 + (ord(c.upper()) - ord("A") + 1)
                col_map[letters] = idx - 1
            return col_map[letters]

        headers = None
        keep_indices = []
        keep_headers = []
        rows = []
        with z.open(target) as f:
            for _, elem in ET.iterparse(f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"):
                vals = {}
                for c in elem:
                    r, t = c.attrib.get("r", ""), c.attrib.get("t", "")
                    ci = col_idx(r) if r else -1
                    if headers is not None and ci not in keep_indices_set:
                        continue
                    v_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                    if v_el is not None and v_el.text is not None:
                        val = ss[int(v_el.text)] if t == "s" else v_el.text
                    else:
                        is_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is")
                        val = "".join(x.text or "" for x in is_el.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")) if is_el is not None else None
                    if ci >= 0:
                        vals[ci] = val
                if headers is None:
                    ncols = max(vals.keys()) + 1 if vals else 0
                    headers = [str(vals.get(i, f"Col{i}")).strip() for i in range(ncols)]
                    keep_indices = [i for i, h in enumerate(headers) if h in keep_names]
                    keep_indices_set = set(keep_indices)
                    keep_headers = [headers[i] for i in keep_indices]
                else:
                    rows.append([vals.get(i, None) for i in keep_indices])
                elem.clear()
        return pd.DataFrame(rows, columns=keep_headers)


def prepare_payment_frame(df_in):
    """Exact cleaning, reconciliation, 5-bucket mapping, Invoice Month, Days Pending & Aging Buckets."""
    if df_in is None or df_in.empty:
        return pd.DataFrame(), 0, 0
    raw_total = len(df_in)
    df = df_in.copy()

    # Load RO->Zone map if file exists
    ro_z_map = dict(RO_ZONE_FALLBACK)
    if os.path.exists("Ro & Branch list (1).xlsx"):
        try:
            d_ro = pd.read_excel("Ro & Branch list (1).xlsx")
            for _, r in d_ro.dropna(subset=["RPTRO", "Zone"]).iterrows():
                ro_z_map[str(r["RPTRO"]).strip().upper()] = str(r["Zone"]).strip().upper()
        except Exception:
            pass

    for col in ["Invoice Id", "Bill No.", "Status", "Vendor Name", "ro_selection", "branch_name", "Category", "Name", "Pending With", "vehicle_no", "Utr Number"]:
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()

    if "RO Name" not in df.columns:
        df["RO Name"] = df["ro_selection"].str.upper().replace("", "UNASSIGNED")
    else:
        df["RO Name"] = df["RO Name"].fillna("UNASSIGNED").astype(str).str.strip().str.upper()

    if "Zone" not in df.columns:
        df["Zone"] = df["RO Name"].map(ro_z_map).fillna("OTHER")
    else:
        df["Zone"] = df["Zone"].fillna("OTHER").astype(str).str.strip().str.upper()

    df["Status_Clean"] = df["Status"].str.upper()
    df["Is_Excluded"] = df["Status_Clean"].isin(EXCLUDED_STATUSES)
    excluded_cnt = int(df["Is_Excluded"].sum())
    df = df[~df["Is_Excluded"]].copy()

    df["Payment Group"] = df["Status_Clean"].apply(map_pay_group)
    df["Bill Uploader"] = df["Name"].replace("", "Unassigned")
    df["Branch"] = df["branch_name"].replace("", "—")

    for nc in ["Amount", "Net Payable Amount", "Balance Payable Amount"]:
        if nc not in df.columns:
            df[nc] = 0.0
        df[nc] = pd.to_numeric(df[nc], errors="coerce").fillna(0.0).round(0).astype(int)

    # Parse Dates cleanly
    inv_dt = pd.to_datetime(df.get("Invoice Date", ""), dayfirst=True, errors="coerce")
    sub_dt = pd.to_datetime(df.get("Submitted At", ""), dayfirst=True, errors="coerce")
    base_dt = sub_dt.fillna(inv_dt)
    df["Invoice Month"] = inv_dt.dt.strftime("%b-%Y").fillna("Unknown")

    # Days Pending (for non-paid bills, from Submitted/Invoice date to max date in dataset)
    ref_today = base_dt.max() if base_dt.notna().any() else pd.Timestamp.today()
    raw_days = (ref_today - base_dt).dt.days.fillna(0).clip(lower=0).astype(int)
    df["Days Pending"] = np.where(df["Status_Clean"] == "PAID", 0, raw_days).astype(int)

    df["Aging Bucket"] = np.where(
        df["Status_Clean"] == "PAID", "Paid",
        np.where(df["Days Pending"] <= 7, "0-7 Days",
                 np.where(df["Days Pending"] <= 15, "8-15 Days",
                          np.where(df["Days Pending"] <= 30, "16-30 Days", "30+ Days (Critical)"))),
    )

    # Combine key remarks into single clean column
    rem_cols = [c for c in ["Finance Revert Remarks 1", "Approver Revert Remarks", "Approver Remarks", "Invoice remarks"] if c in df.columns]
    if rem_cols:
        df["Remarks"] = df[rem_cols].fillna("").astype(str).apply(
            lambda r: " | ".join(x.strip() for x in r if x.strip() and x.strip().lower() not in ("nan", "none"))[:120] or "—",
            axis=1,
        )
    else:
        df["Remarks"] = "—"

    return df.reset_index(drop=True), raw_total, excluded_cnt


@st.cache_data(show_spinner=False, max_entries=2, ttl=3600)
def load_prebuilt_payment(_v=CACHE_VER):
    df_raw = pd.read_csv("payment_data.csv.gz", low_memory=False)
    return prepare_payment_frame(df_raw)


@st.cache_data(show_spinner="Reading Uploaded Payment File...", max_entries=2, ttl=1800)
def load_uploaded_payment(file_bytes, file_name, _v=CACHE_VER):
    if file_name.lower().endswith(".zip"):
        with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as z:
            xlsx_list = [n for n in z.namelist() if n.lower().endswith(".xlsx") and not os.path.basename(n).startswith("~$")]
            if not xlsx_list:
                return pd.DataFrame(), 0, 0
            df_raw = fast_read_payment_xlsx(io.BytesIO(z.read(xlsx_list[0])))
    elif file_name.lower().endswith(".csv") or file_name.lower().endswith(".gz"):
        df_raw = pd.read_csv(io.BytesIO(file_bytes), low_memory=False)
    else:
        df_raw = fast_read_payment_xlsx(io.BytesIO(file_bytes))
    return prepare_payment_frame(df_raw)


# ------------------------------------------------------------------
# STYLING & EXECUTIVE HTML + EXCEL 2013 WRITERS
# ------------------------------------------------------------------
def _extract_pct_cnt_pair(val):
    s = str(val or "")
    m_p = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*%", s)
    m_c = re.search(r"\(([0-9,]+)\)", s)
    pct = float(m_p.group(1)) if m_p else None
    cnt = int(m_c.group(1).replace(",", "")) if m_c else None
    return pct, cnt


def _style_bucket_cell(val):
    s = str(val or "").upper()
    if "HOLD" in s or "DRAFT" in s or "30+" in s:
        return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
    if "16-30" in s:
        return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
    if "8-15" in s or ("PENDING" in s and "PAID" not in s):
        return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"
    if "PAID" in s or "0-7" in s:
        return "background-color: #DCFCE7; color: #166534; font-weight: 700; text-align: center;"
    return "text-align: center;"


def _style_days(val):
    try:
        v = float(val)
        if np.isnan(v):
            return "text-align: center;"
        if v > 30:
            return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
        if v > 15:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
        if v > 7:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
    except Exception:
        return "text-align: center;"


def _style_pay_stuck_num(val, red_hi=20, red_lo=5):
    try:
        v = float(val)
        if np.isnan(v):
            return "text-align: center;"
        if v >= red_hi:
            return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
        if v >= red_lo:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
        if v > 0:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 700; text-align: center;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
    except Exception:
        return "text-align: center;"


def _style_pay_paid_pct(val):
    pct, _ = _extract_pct_cnt_pair(val)
    if pct is None:
        return "text-align: center;"
    if pct < 60.0:
        return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
    if pct < 80.0:
        return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"
    return "background-color: #DCFCE7; color: #166534; font-weight: 700; text-align: center;"


def _style_pay_crit_bkt_pct(val):
    pct, cnt = _extract_pct_cnt_pair(val)
    if cnt is None:
        return "text-align: center;"
    if cnt == 0:
        return "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
    if (pct is not None and pct >= 10.0) or cnt >= 10:
        return "background-color: #FECACA; color: #7F1D1D; font-weight: 700; text-align: center;"
    return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"


def _style_pay_warn_bkt_pct(val):
    pct, cnt = _extract_pct_cnt_pair(val)
    if cnt is None:
        return "text-align: center;"
    if cnt == 0:
        return "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
    if (pct is not None and pct >= 15.0) or cnt >= 15:
        return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
    return "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;"


def style_pay_df(df, status_cols=None, days_cols=None):
    styler = df.style.set_properties(**{"text-align": "center"})
    styler = styler.set_table_styles([{"selector": "th", "props": [("text-align", "center")]}])

    # Auto-highlight Payment Summary failure/stuck columns cleanly
    if "Stuck Bills" in df.columns:
        styler = _styler_map(styler, lambda v: _style_pay_stuck_num(v, 20, 5), subset=["Stuck Bills"])
    if "30+ Days" in df.columns:
        styler = _styler_map(styler, lambda v: _style_pay_stuck_num(v, 10, 1), subset=["30+ Days"])
    if "Avg Days" in df.columns:
        styler = _styler_map(styler, lambda v: _style_days(v), subset=["Avg Days"])
    if "Max Days" in df.columns:
        styler = _styler_map(styler, lambda v: _style_days(v), subset=["Max Days"])
    if "Payment Pending / Paid" in df.columns:
        styler = _styler_map(styler, _style_pay_paid_pct, subset=["Payment Pending / Paid"])
    for cc in ["Draft", "Finance Hold"]:
        if cc in df.columns:
            styler = _styler_map(styler, _style_pay_crit_bkt_pct, subset=[cc])
    for wc in ["Cost Control Pending", "Finance Pending"]:
        if wc in df.columns:
            styler = _styler_map(styler, _style_pay_warn_bkt_pct, subset=[wc])

    for c in (status_cols or []):
        if c in df.columns:
            styler = _styler_map(styler, _style_bucket_cell, subset=[c])
    for c in (days_cols or []):
        if c in df.columns:
            styler = _styler_map(styler, _style_days, subset=[c])

    # Highlight GRAND TOTAL row (2nd row right below header)
    styler = styler.apply(_highlight_gt_row_styler, axis=1)

    auto_fmt = {}
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]) and not pd.api.types.is_bool_dtype(df[col]):
            cl = str(col).lower()
            if any(k in cl for k in ("amount", "payable", "balance", "spend", "value")):
                auto_fmt[col] = "₹{:,.0f}"
            else:
                auto_fmt[col] = "{:.1f}" if "avg days" in cl else "{:,.0f}"
    if auto_fmt:
        styler = styler.format(auto_fmt, na_rep="-")
    return styler


def render_pay_html_table(df, height=380, status_cols=None, days_cols=None, fail_cols=None):
    if df is None or df.empty:
        st.info("No records available.")
        return
    s_set = set(status_cols or [])
    d_set = set(days_cols or [])
    f_set = set(fail_cols or [])
    ths = "".join(f"<th>{_html.escape(str(c))}</th>" for c in df.columns)
    rows_html = []
    for _, row in df.iterrows():
        is_gt = _is_gt_val(row.iloc[0])
        tds = []
        for col in df.columns:
            val = row[col]
            cl = str(col).lower()
            st_css = ""
            if not is_gt:
                if col in s_set:
                    st_css = _style_bucket_cell(val)
                elif col in d_set:
                    st_css = _style_days(val)
                elif col in f_set:
                    if "30+" in cl:
                        st_css = _style_pay_stuck_num(val, 10, 1)
                    elif "16-30" in cl:
                        st_css = _style_pay_stuck_num(val, 25, 5)
                    elif "8-15" in cl:
                        st_css = "background-color: #FEF3C7; color: #92400E; font-weight: 600; text-align: center;" if (pd.notna(val) and float(val) > 0) else "background-color: #DCFCE7; color: #166534; font-weight: 600; text-align: center;"
                    else:
                        st_css = _style_pay_stuck_num(val, 50, 10)

            if pd.isna(val):
                disp = "-"
            elif isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
                fv = float(val)
                disp = f"₹{fv:,.0f}" if any(k in cl for k in ("amount", "payable", "balance", "value")) else (f"{fv:.1f}" if "avg days" in cl else f"{fv:,.0f}")
            else:
                disp = str(val)
            tds.append(f'<td style="{st_css}">{_html.escape(disp)}</td>' if st_css else f"<td>{_html.escape(disp)}</td>")
        tr_cls = ' class="gt-row"' if is_gt else ""
        rows_html.append(f"<tr{tr_cls}>" + "".join(tds) + "</tr>")
    max_h = min(int(height), 56 + 37 * len(df))
    st.markdown(
        f'<div class="exec-tbl-wrap" style="max-height:{max_h}px;">'
        f'<table class="exec-tbl"><thead><tr>{ths}</tr></thead><tbody>{"".join(rows_html)}</tbody></table></div>',
        unsafe_allow_html=True,
    )


def format_detailed_invoices_logical(df_in):
    """Logical column order: Identity -> Status/Aging -> Money -> Vendor/RO/Category -> Dates/Metadata at back."""
    if df_in is None or df_in.empty:
        return pd.DataFrame()
    spec = [
        ("Invoice Id", "Invoice Id"),
        ("Bill No.", "Bill No."),
        ("Payment Group", "Payment Bucket"),
        ("Status_Clean", "ERP Status"),
        ("Days Pending", "Days Pending"),
        ("Aging Bucket", "Aging Bucket"),
        ("Amount", "Bill Amount (₹)"),
        ("Net Payable Amount", "Net Payable (₹)"),
        ("Balance Payable Amount", "Balance Payable (₹)"),
        ("Vendor Name", "Vendor"),
        ("RO Name", "RO"),
        ("Branch", "Branch"),
        ("Zone", "Zone"),
        ("Category", "Category"),
        ("Invoice Month", "Invoice Month"),
        ("Pending With", "Pending With"),
        ("Bill Uploader", "Bill Uploader"),
        ("Remarks", "Remarks"),
        ("Invoice Date", "Invoice Date"),
        ("Submitted At", "Submitted At"),
        ("vehicle_no", "Vehicle No"),
        ("Utr Number", "UTR Number"),
    ]
    keep = [c for c, _ in spec if c in df_in.columns]
    out = df_in[keep].rename(columns=dict(spec)).copy()
    return out.reset_index(drop=True)


def _write_pay_sheet_2013(writer, df_in, sheet_name, title_txt):
    wb = writer.book
    safe_name = str(sheet_name)[:31]
    ws = wb.add_worksheet(safe_name)
    writer.sheets[safe_name] = ws

    f_title = wb.add_format({"bold": True, "font_size": 13, "font_color": "#FFFFFF", "bg_color": "#1B365D", "align": "center", "valign": "vcenter"})
    f_hdr   = wb.add_format({"bold": True, "font_size": 10, "font_color": "#FFFFFF", "bg_color": "#1B365D", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter", "text_wrap": True})
    f_txt   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter"})
    f_int   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    f_inr   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "₹#,##0"})
    f_txt_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter"})
    f_int_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    f_inr_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "₹#,##0"})
    f_dec   = wb.add_format({"border": 1, "border_color": "#94A3B8", "align": "center", "valign": "vcenter", "num_format": "0.0"})
    f_dec_z = wb.add_format({"border": 1, "border_color": "#94A3B8", "bg_color": "#F8FAFC", "align": "center", "valign": "vcenter", "num_format": "0.0"})
    f_gt_txt = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter"})
    f_gt_int = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    f_gt_dec = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "0.0"})
    f_gt_inr = wb.add_format({"bold": True, "font_color": "#0F172A", "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "top": 2, "top_color": "#1B365D", "bottom": 2, "bottom_color": "#1B365D", "align": "center", "valign": "vcenter", "num_format": "₹#,##0"})
    cf_fail = wb.add_format({"bg_color": "#FEE2E2", "font_color": "#991B1B", "bold": True})
    cf_warn = wb.add_format({"bg_color": "#FEF3C7", "font_color": "#92400E", "bold": True})
    cf_good = wb.add_format({"bg_color": "#DCFCE7", "font_color": "#166534", "bold": True})

    if df_in is None or df_in.empty:
        ws.write(0, 0, "No Data Available", f_hdr)
        return

    df = df_in.reset_index(drop=True).copy()
    ws.merge_range(0, 0, 0, max(len(df.columns) - 1, 0), title_txt, f_title)
    ws.set_row(0, 26); ws.set_row(1, 26)
    for ci, cname in enumerate(df.columns):
        ws.write(1, ci, str(cname), f_hdr)

    col_kinds = [
        "inr" if any(k in str(c).lower() for k in ("amount", "payable", "balance", "value"))
        else ("dec" if "avg days" in str(c).lower() else "int")
        for c in df.columns
    ]
    has_gt = (len(df) > 0 and _is_gt_val(df.iloc[0, 0]))
    start_r = 2
    for ri, row_t in enumerate(df.itertuples(index=False, name=None), start=start_r):
        is_gt_r = (ri == start_r and has_gt)
        ws.set_row(ri, 24 if is_gt_r else 21)
        if is_gt_r:
            _ft, _fi, _fd, _fr = f_gt_txt, f_gt_int, f_gt_dec, f_gt_inr
        else:
            is_z = (ri % 2 == 1)
            _ft, _fi, _fd, _fr = (f_txt_z, f_int_z, f_dec_z, f_inr_z) if is_z else (f_txt, f_int, f_dec, f_inr)
        for ci, val in enumerate(row_t):
            if val is None or (isinstance(val, float) and np.isnan(val)):
                ws.write(ri, ci, "", _ft)
            elif isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
                kd = col_kinds[ci]
                ws.write_number(ri, ci, float(val), _fr if kd == "inr" else (_fd if kd == "dec" else _fi))
            else:
                ws.write(ri, ci, str(val), _ft)

    last_r = start_r + len(df) - 1
    cf_start_r = start_r + 1 if has_gt else start_r
    for ci, cname in enumerate(df.columns):
        cl = str(cname).lower()
        max_l = max(len(str(cname)), int(df.iloc[:, ci].fillna("").astype(str).str.len().max() or 8)) + 4
        ws.set_column(ci, ci, min(max(max_l, 12), 36))
        if last_r >= cf_start_r:
            if "days pending" in cl:
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": ">", "value": 15, "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": "between", "minimum": 8, "maximum": 15, "format": cf_warn})
            elif any(k in cl for k in ("stuck bills", "30+ days", "16-30 days")):
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": ">=", "value": 5, "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": "between", "minimum": 1, "maximum": 4, "format": cf_warn})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": "==", "value": 0, "format": cf_good})
            elif "8-15 days" in cl:
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "cell", "criteria": ">", "value": 0, "format": cf_warn})
            elif "bucket" in cl or "status" in cl:
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "Hold", "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "Draft", "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "30+", "format": cf_fail})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "Pending", "format": cf_warn})
                ws.conditional_format(cf_start_r, ci, last_r, ci, {"type": "text", "criteria": "containing", "value": "Paid", "format": cf_good})

    ws.autofilter(1, 0, last_r, max(len(df.columns) - 1, 0))
    ws.freeze_panes(3 if has_gt else 2, 0)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(1)


def make_pay_excel(sheets_dict):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        for sh_name, (df_obj, title_txt) in sheets_dict.items():
            _write_pay_sheet_2013(writer, df_obj, sh_name, title_txt)
    return buf.getvalue()


def render_pay_excel_box(col_w, label_short, file_name, builder_fn, cache_key, sig, btn_type="secondary"):
    full_k = ("PAY", cache_key, sig)
    cached_bytes = _xl_cache_get(full_k)
    if cached_bytes is not None:
        col_w.download_button(
            f"⬇️ Download {label_short} (.xlsx)",
            data=cached_bytes,
            file_name=file_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", width="stretch", key=f"pdl_{cache_key}",
        )
    else:
        if col_w.button(f"📥 Prepare {label_short} + Raw (.xlsx)", key=f"pprep_{cache_key}", type=btn_type, width="stretch"):
            with st.spinner("Building Excel with Logical Raw Invoices..."):
                _xl_cache_put(full_k, make_pay_excel(builder_fn()))
            st.rerun()





# ==================================================================
# SHARED LIVE DATA STORE (ADMIN UPLOADS -> INSTANTLY LIVE FOR ALL USERS)
# ==================================================================
LIVE_DATA_DIR = "_live_data"


@st.cache_resource
def get_shared_live_store():
    """Singleton shared across ALL user sessions on the server for instant 0ms sync."""
    return {
        "nu_dly": None,
        "nu_mcd": None,
        "nu_updated": None,
        "nu_source": None,
        "nu_div30": (),
        "pay_df": None,
        "pay_raw_cnt": 0,
        "pay_excl_cnt": 0,
        "pay_updated": None,
        "pay_source": None,
    }


def _publish_nu_live(dly_df, mcd_df, source_name="Uploaded ZIP", div30_tuple=()):
    store = get_shared_live_store()
    now_str = datetime.datetime.now().strftime("%d %b %Y, %I:%M %p")
    store["nu_dly"] = dly_df
    store["nu_mcd"] = mcd_df
    store["nu_updated"] = now_str
    store["nu_source"] = source_name
    store["nu_div30"] = tuple(div30_tuple)
    _xl_cache_clear()
    try:
        os.makedirs(LIVE_DATA_DIR, exist_ok=True)
        dly_df.to_csv(os.path.join(LIVE_DATA_DIR, "south_daily.csv.gz"), index=False, compression="gzip")
        mcd_df.to_csv(os.path.join(LIVE_DATA_DIR, "south_mcd.csv.gz"), index=False, compression="gzip")
    except Exception:
        pass


def _clear_nu_live():
    store = get_shared_live_store()
    store["nu_dly"] = None
    store["nu_mcd"] = None
    store["nu_updated"] = None
    store["nu_source"] = None
    store["nu_div30"] = ()
    _xl_cache_clear()
    for fn in ("south_daily.csv.gz", "south_mcd.csv.gz"):
        p = os.path.join(LIVE_DATA_DIR, fn)
        if os.path.exists(p):
            try:
                os.remove(p)
            except Exception:
                pass


def _get_live_nu_data(div30_override=None):
    """Fast 3-tier lookup: (1) Shared RAM store -> (2) _live_data/ disk -> (3) Repo prebuilt .csv.gz."""
    store = get_shared_live_store()
    if store["nu_dly"] is not None and store["nu_mcd"] is not None:
        return store["nu_dly"], store["nu_mcd"], store["nu_updated"], store["nu_source"]

    live_d = os.path.join(LIVE_DATA_DIR, "south_daily.csv.gz")
    live_m = os.path.join(LIVE_DATA_DIR, "south_mcd.csv.gz")
    if os.path.exists(live_d) and os.path.exists(live_m):
        try:
            d_df = pd.read_csv(live_d, low_memory=False)
            m_df = pd.read_csv(live_m, low_memory=False)
            d_df, m_df = ensure_south_schema(d_df, m_df)
            store["nu_dly"] = d_df
            store["nu_mcd"] = m_df
            store["nu_updated"] = "Live Published"
            store["nu_source"] = "Admin Live Data"
            return d_df, m_df, store["nu_updated"], store["nu_source"]
        except Exception:
            pass

    if os.path.exists("south_daily.csv.gz") and os.path.exists("south_mcd.csv.gz"):
        div_t = div30_override if div30_override is not None else store.get("nu_div30", ())
        d_df, m_df = load_prebuilt_south_gz(tuple(div_t))
        return d_df, m_df, "Pre-Loaded Repo", "Default Data"

    return pd.DataFrame(), pd.DataFrame(), None, None


def _publish_pay_live(df_pay, raw_cnt, excl_cnt, source_name="Uploaded Payment File"):
    store = get_shared_live_store()
    now_str = datetime.datetime.now().strftime("%d %b %Y, %I:%M %p")
    store["pay_df"] = df_pay
    store["pay_raw_cnt"] = int(raw_cnt)
    store["pay_excl_cnt"] = int(excl_cnt)
    store["pay_updated"] = now_str
    store["pay_source"] = source_name
    _xl_cache_clear()
    try:
        os.makedirs(LIVE_DATA_DIR, exist_ok=True)
        df_pay.to_csv(os.path.join(LIVE_DATA_DIR, "payment_data.csv.gz"), index=False, compression="gzip")
    except Exception:
        pass


def _clear_pay_live():
    store = get_shared_live_store()
    store["pay_df"] = None
    store["pay_raw_cnt"] = 0
    store["pay_excl_cnt"] = 0
    store["pay_updated"] = None
    store["pay_source"] = None
    _xl_cache_clear()
    p = os.path.join(LIVE_DATA_DIR, "payment_data.csv.gz")
    if os.path.exists(p):
        try:
            os.remove(p)
        except Exception:
            pass


def _get_live_pay_data():
    """Fast 3-tier lookup: (1) Shared RAM store -> (2) _live_data/ disk -> (3) Repo prebuilt payment_data.csv.gz."""
    store = get_shared_live_store()
    if store["pay_df"] is not None and not store["pay_df"].empty:
        return store["pay_df"], store["pay_raw_cnt"], store["pay_excl_cnt"], store["pay_updated"], store["pay_source"]

    live_p = os.path.join(LIVE_DATA_DIR, "payment_data.csv.gz")
    if os.path.exists(live_p):
        try:
            raw_df = pd.read_csv(live_p, low_memory=False)
            p_df, rc, ec = prepare_payment_frame(raw_df)
            store["pay_df"] = p_df
            store["pay_raw_cnt"] = rc
            store["pay_excl_cnt"] = ec
            store["pay_updated"] = "Live Published"
            store["pay_source"] = "Admin Live Data"
            return p_df, rc, ec, store["pay_updated"], store["pay_source"]
        except Exception:
            pass

    if os.path.exists("payment_data.csv.gz"):
        p_df, rc, ec = load_prebuilt_payment()
        return p_df, rc, ec, "Pre-Loaded Repo", "Default Data"

    return pd.DataFrame(), 0, 0, None, None


# ==================================================================
# ROLE-BASED LOGIN GATE (admin / 5272 -> FULL + UPLOAD | user / 9211 -> VIEWER)
# ==================================================================
AUTH_USERS = {
    "admin": {"pin": "5272", "role": "admin", "label": "Admin"},
    "user": {"pin": "9211", "role": "user", "label": "User"},
}


def render_login_gate():
    """Crisp executive login gate. Returns (username, role) once authenticated."""
    if st.session_state.get("_auth_role") in ("admin", "user"):
        return st.session_state["_auth_user"], st.session_state["_auth_role"]

    _, mid, _ = st.columns([1.4, 1.6, 1.4])
    with mid:
        st.markdown(
            "<div style='text-align:center; padding:18px 10px 8px 10px;'>"
            "<h2 style='margin:0; color:#1B365D;'>🚚 Trackon Operations Hub</h2>"
            "<p style='margin:6px 0 0 0; color:#475569; font-size:0.92rem;'>Sign in to access Network Utilization & Payment Status</p>"
            "</div>",
            unsafe_allow_html=True,
        )
        with st.form("trackon_login_form", clear_on_submit=False):
            u_in = st.text_input("Username", placeholder="Enter username")
            p_in = st.text_input("Password", type="password", placeholder="Enter password")
            submitted = st.form_submit_button("🔐 Sign In", type="primary", width="stretch")
            if submitted:
                u_clean = u_in.strip().lower()
                p_clean = p_in.strip()
                rec = AUTH_USERS.get(u_clean)
                if rec and p_clean == rec["pin"]:
                    st.session_state["_auth_user"] = rec["label"]
                    st.session_state["_auth_role"] = rec["role"]
                    st.rerun()
                else:
                    st.error("Invalid username or password.")
    st.stop()


def render_admin_sidebar_gate():
    """Return True only for Admin role; User role stays in fast read-only viewer mode."""
    is_admin = st.session_state.get("_auth_role") == "admin"
    with st.sidebar:
        if is_admin:
            st.success("🔓 Logged in as **Admin** (Upload Enabled)")
        else:
            st.info("👁️ Logged in as **User** (All filters, drill-downs & Excel downloads enabled)")
        if st.button("🚪 Logout", key="sb_logout_btn", width="stretch"):
            st.session_state.pop("_auth_user", None)
            st.session_state.pop("_auth_role", None)
            st.rerun()
        if is_admin:
            st.markdown("---")
    return is_admin


_auth_user, _auth_role = render_login_gate()

# ==================================================================
# MODULE ROUTER (1-CLICK SWITCH: NETWORK UTILIZATION <-> PAYMENT STATUS)
# ==================================================================
if "active_module" not in st.session_state:
    st.session_state["active_module"] = "NU"

nav_c1, nav_c2, nav_c3, nav_c4, nav_c5 = st.columns([2.0, 1.55, 1.45, 0.72, 0.78])
_role_tag = "🔓 Admin" if _auth_role == "admin" else "👁️ User"
nav_c1.markdown(
    f"<h3 style='margin:4px 0 0 0; color:#1B365D;'>Trackon Operations Hub "
    f"<span style='font-size:0.78rem; color:#475569; font-weight:600;'>({_role_tag})</span></h3>",
    unsafe_allow_html=True,
)
if nav_c2.button(
    "🚚 Network Utilization & CPK",
    type="primary" if st.session_state["active_module"] == "NU" else "secondary",
    width="stretch",
    key="nav_btn_nu",
):
    st.session_state["active_module"] = "NU"
    st.rerun()
if nav_c3.button(
    "💳 Payment Status",
    type="primary" if st.session_state["active_module"] == "PAY" else "secondary",
    width="stretch",
    key="nav_btn_pay",
):
    st.session_state["active_module"] = "PAY"
    st.rerun()
if nav_c4.button("🔄 Sync", key="top_sync_btn", width="stretch", help="Sync latest live data"):
    st.rerun()
if nav_c5.button("🚪 Logout", key="top_logout_btn", width="stretch"):
    st.session_state.pop("_auth_user", None)
    st.session_state.pop("_auth_role", None)
    st.rerun()
st.markdown("<hr style='margin:6px 0 12px 0; border-color:#CBD5E1;'>", unsafe_allow_html=True)
active_module = st.session_state["active_module"]


def render_network_utilization_module():
    # ------------------------------------------------------------------
    # DATA LOADER (SHARED LIVE STORE — ADMIN UPLOADS ARE LIVE FOR ALL USERS!)
    # ------------------------------------------------------------------
    is_admin = render_admin_sidebar_gate()
    store = get_shared_live_store()

    if is_admin:
        with st.sidebar:
            st.header("Network Util (Admin)")
            div30_input = st.text_input("30-Day Divisor Vehicles (optional):", value=", ".join(store.get("nu_div30", ())), key="nu_div30")
            div30_tuple = tuple(sorted({x.strip().upper() for x in div30_input.split(",") if x.strip()}))
            up_zip_sb = st.file_uploader("Upload New Monthly Util.zip (Publishes Live for All Users)", type=["zip"], key="nu_zip_sb")
            if up_zip_sb is not None:
                _up_sig = (up_zip_sb.name, up_zip_sb.size, div30_tuple)
                if st.session_state.get("_nu_last_pub_sig") != _up_sig:
                    _d_new, _m_new = load_from_uploaded_zip(up_zip_sb.getvalue(), div30_tuple)
                    _publish_nu_live(_d_new, _m_new, source_name=up_zip_sb.name, div30_tuple=div30_tuple)
                    st.session_state["_nu_last_pub_sig"] = _up_sig
                    st.rerun()
            if store.get("nu_updated"):
                st.success(f"✅ Live for All Users ({store['nu_updated']})")
                if st.button("🗑️ Revert to Default Repo Data", key="nu_rm_zip", width="stretch"):
                    _clear_nu_live()
                    st.session_state.pop("_nu_last_pub_sig", None)
                    st.rerun()
            dly_s, mcd_s, _nu_upd, _nu_src = _get_live_nu_data(div30_override=div30_tuple)
    else:
        dly_s, mcd_s, _nu_upd, _nu_src = _get_live_nu_data()

    if dly_s.empty and mcd_s.empty:
        if is_admin:
            st.subheader("Upload Network Utilization Data (Monthly Util.zip)")
            up_zip_main = st.file_uploader("Drop Monthly Util.zip here — it will publish LIVE for all users:", type=["zip"], key="nu_zip_main")
            if up_zip_main is not None:
                _d_new, _m_new = load_from_uploaded_zip(up_zip_main.getvalue(), ())
                _publish_nu_live(_d_new, _m_new, source_name=up_zip_main.name, div30_tuple=())
                st.rerun()
        else:
            st.info("Network Utilization data is currently being refreshed by Admin. Click **🔄 Sync** above once uploaded.")
        st.stop()

    # ------------------------------------------------------------------
    # HEADER + RESET FILTERS + FULL SCREEN TOGGLE
    # ------------------------------------------------------------------
    if "_nu_persist" not in st.session_state:
        st.session_state["_nu_persist"] = {}
    _nup = st.session_state["_nu_persist"]

    def _reset_nu_filters():
        st.session_state["_nu_persist"] = {}
        for _k in ("_nu_pick_mod", "_nu_pick_veh", "_nu_pick_rdb", "_nu_pick_tw"):
            st.session_state.pop(_k, None)

    h_c1, h_c2, h_c3 = st.columns([4.4, 0.9, 1.0])
    h_c1.title("South Zone Contract Vehicle Review")
    h_c2.button("🔄 Reset Filters", key="nu_reset_btn", width="stretch", on_click=_reset_nu_filters)
    full_screen = h_c3.toggle("Full-Screen Tables", value=bool(_nup.get("fs", False)), key="nu_fs_toggle")
    _nup["fs"] = full_screen
    tbl_h = 620 if full_screen else 400

    # ------------------------------------------------------------------
    # TOP CASCADING FILTER BAR (PERIOD, RO, BRANCH, LH WISE, ROUTE PAIR, DIRECTION, MODEL, SEARCH)
    # ------------------------------------------------------------------
    f_c1, f_c2, f_c3, f_c4, f_c5, f_c6, f_c7, f_c8 = st.columns([1.15, 0.78, 1.05, 0.82, 1.05, 1.12, 0.98, 0.95])
    periods = ["Both Months (Combined)"] + sorted(set(dly_s["Period"].dropna().unique()) | set(mcd_s["Period"].dropna().unique()))
    _p_def = _nup.get("period", periods[-1])
    sel_period = f_c1.selectbox("Period", periods, index=periods.index(_p_def) if _p_def in periods else len(periods) - 1)
    _nup["period"] = sel_period

    ro_list = ["ALL SOUTH"] + SOUTH_ROS
    _ro_def = _nup.get("ro", "ALL SOUTH")
    sel_ro = f_c2.selectbox("RO", ro_list, index=ro_list.index(_ro_def) if _ro_def in ro_list else 0)
    _nup["ro"] = sel_ro

    _tmp_b = dly_s if (sel_ro == "ALL SOUTH" or dly_s.empty) else dly_s[dly_s["VendorRO"] == sel_ro]
    br_opts = ["ALL BRANCHES"] + (sorted(_tmp_b["VendorBranch"].dropna().unique().tolist()) if not _tmp_b.empty else [])
    _br_def = _nup.get("branch", "ALL BRANCHES")
    sel_branch = f_c3.selectbox("Branch", br_opts, index=br_opts.index(_br_def) if _br_def in br_opts else 0)
    _nup["branch"] = sel_branch

    lh_opts = ["ALL", "National", "Zonal", "Regional", "Feeder"]
    _lh_def = _nup.get("lh", "ALL")
    sel_lh = f_c4.selectbox("LH Wise", lh_opts, index=lh_opts.index(_lh_def) if _lh_def in lh_opts else 0, help="Feeder includes Feeder, CO-LOADER, OFD, and PickUp")
    _nup["lh"] = sel_lh

    # Cascading Route Pair -> Direction filters from MCD / Route Lookup
    _tmp_rp = mcd_s.copy()
    if not _tmp_rp.empty:
        if sel_period != "Both Months (Combined)":
            _tmp_rp = _tmp_rp[_tmp_rp["Period"] == sel_period]
        if sel_ro != "ALL SOUTH":
            _tmp_rp = _tmp_rp[(_tmp_rp["Origin_RO"] == sel_ro) | (_tmp_rp["Dest_RO"] == sel_ro) | (_tmp_rp["VendorRO"] == sel_ro)]
        if sel_lh != "ALL":
            _tmp_rp = _tmp_rp[_tmp_rp["LH_Group"] == sel_lh]
        if sel_branch != "ALL BRANCHES":
            _bc = sel_branch.split("-")[0].strip()
            _tmp_rp = _tmp_rp[(_tmp_rp["Origin"] == _bc) | (_tmp_rp["Dest"] == _bc) | (_tmp_rp["VendorBranch"] == sel_branch)]
    rp_opts = ["ALL ROUTES"] + (sorted(_tmp_rp["Route_Pair"].dropna().unique().tolist()) if not _tmp_rp.empty else [])
    _rp_def = _nup.get("route_pair", "ALL ROUTES")
    sel_route_pair = f_c5.selectbox("Route Pair", rp_opts, index=rp_opts.index(_rp_def) if _rp_def in rp_opts else 0, help="Trip-wise Route Pairs (e.g. BWNDLH-CHIH, BLRSH-DELAP, CLTH-COKH)")
    _nup["route_pair"] = sel_route_pair

    _tmp_dir = _tmp_rp if (sel_route_pair == "ALL ROUTES" or _tmp_rp.empty) else _tmp_rp[_tmp_rp["Route_Pair"] == sel_route_pair]
    dir_opts = ["ALL DIRECTIONS"] + (sorted(_tmp_dir["Direction"].dropna().unique().tolist()) if not _tmp_dir.empty else [])
    _dir_def = _nup.get("direction", "ALL DIRECTIONS")
    sel_direction = f_c6.selectbox("Direction", dir_opts, index=dir_opts.index(_dir_def) if _dir_def in dir_opts else 0, help="UP / DOWN Direction (e.g. CLTH -> COKH, COKH -> CLTH)")
    _nup["direction"] = sel_direction

    _tmp_m = _tmp_b if (sel_branch == "ALL BRANCHES" or _tmp_b.empty) else _tmp_b[_tmp_b["VendorBranch"] == sel_branch]
    mod_opts = ["ALL MODELS"] + (sorted(_tmp_m["VehicleModel"].dropna().unique().tolist()) if not _tmp_m.empty else [])
    _m_def = _nup.get("model", "ALL MODELS")
    sel_model = f_c7.selectbox("Vehicle Model", mod_opts, index=mod_opts.index(_m_def) if _m_def in mod_opts else 0)
    _nup["model"] = sel_model

    _q_def = _nup.get("search", "")
    q_search = f_c8.text_input("Search", value=_q_def, placeholder="Veh / Vendor / Route").strip().upper()
    _nup["search"] = q_search

    # Apply Filters cleanly to BOTH dly_f AND mcd_f (100% empty-safe)
    dly_f = dly_s.copy()
    mcd_f = mcd_s.copy()
    if sel_period != "Both Months (Combined)":
        if not dly_f.empty: dly_f = dly_f[dly_f["Period"] == sel_period]
        if not mcd_f.empty: mcd_f = mcd_f[mcd_f["Period"] == sel_period]
    if sel_ro != "ALL SOUTH":
        if not dly_f.empty: dly_f = dly_f[dly_f["VendorRO"] == sel_ro]
        if not mcd_f.empty: mcd_f = mcd_f[(mcd_f["Origin_RO"] == sel_ro) | (mcd_f["Dest_RO"] == sel_ro) | (mcd_f["VendorRO"] == sel_ro)]
    if sel_branch != "ALL BRANCHES":
        if not dly_f.empty: dly_f = dly_f[dly_f["VendorBranch"] == sel_branch]
        br_code = sel_branch.split("-")[0].strip()
        if not mcd_f.empty: mcd_f = mcd_f[(mcd_f["Origin"] == br_code) | (mcd_f["Dest"] == br_code) | (mcd_f["VendorBranch"] == sel_branch)]
    if sel_lh != "ALL":
        if not dly_f.empty: dly_f = dly_f[dly_f["LH_Group"] == sel_lh]
        if not mcd_f.empty: mcd_f = mcd_f[mcd_f["LH_Group"] == sel_lh]
    if sel_route_pair != "ALL ROUTES":
        if not mcd_f.empty: mcd_f = mcd_f[mcd_f["Route_Pair"] == sel_route_pair]
        kept_rp_v = set(mcd_f["VehicleNo"].unique()) if not mcd_f.empty else set()
        if not dly_f.empty: dly_f = dly_f[dly_f["VehicleNo"].isin(kept_rp_v)]
    if sel_direction != "ALL DIRECTIONS":
        if not mcd_f.empty: mcd_f = mcd_f[mcd_f["Direction"] == sel_direction]
        kept_dir_v = set(mcd_f["VehicleNo"].unique()) if not mcd_f.empty else set()
        if not dly_f.empty: dly_f = dly_f[dly_f["VehicleNo"].isin(kept_dir_v)]
    if sel_model != "ALL MODELS":
        if not dly_f.empty: dly_f = dly_f[dly_f["VehicleModel"] == sel_model]
        kept_v = set(dly_f["VehicleNo"].unique()) if not dly_f.empty else set()
        if not mcd_f.empty: mcd_f = mcd_f[mcd_f["VehicleNo"].isin(kept_v)]
    if q_search:
        if not dly_f.empty:
            dly_f = dly_f[dly_f["VehicleNo"].str.contains(q_search, na=False, regex=False) | dly_f["VendorName"].str.contains(q_search, na=False, regex=False) | dly_f["VendorBranch"].str.contains(q_search, na=False, regex=False)]
        if not mcd_f.empty:
            mcd_f = mcd_f[mcd_f["VehicleNo"].str.contains(q_search, na=False, regex=False) | mcd_f["VendorName"].str.contains(q_search, na=False, regex=False) | mcd_f["Final_Route"].str.contains(q_search, na=False, regex=False) | mcd_f["Route_Pair"].str.contains(q_search, na=False, regex=False) | mcd_f["Direction"].str.contains(q_search, na=False, regex=False)]

    # Unified Hybrid Tables (Zero 0-bug for National LH!)
    uni_df = build_unified_vehicle_table(dly_f, mcd_f)
    rdb_df = build_rate_disparity_table(uni_df)
    tw_df = build_tripwise_pair_table(mcd_f)
    handoff_cols = ["VehicleNo", "VendorRO", "VendorBranch", "VehicleModel", "VehicleCapacity", "TotalWt", "Date", "VendorName", "Primary_Type", "ContractType", "ContractCost", "Period"]
    handoff_df = dly_f[dly_f["Missing_Contract"]].sort_values("TotalWt", ascending=False)[handoff_cols].reset_index(drop=True) if not dly_f.empty else pd.DataFrame(columns=handoff_cols)

    # Top Executive KPI Strip (100% Unified Hybrid — National LH Included!)
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    tot_v = int(uni_df["VehicleNo"].nunique()) if not uni_df.empty else 0
    tot_ven = int(uni_df["Vendor"].nunique()) if not uni_df.empty else 0
    crit_v = int(uni_df.loc[uni_df["Util_Pct"] < 35.0, "VehicleNo"].nunique()) if not uni_df.empty else 0
    low_v = int(uni_df.loc[uni_df["Util_Pct"] < 60.0, "VehicleNo"].nunique()) if not uni_df.empty else 0
    h_util = (uni_df["Total_Wt"].sum() / uni_df["Total_Cap"].sum() * 100.0) if (not uni_df.empty and uni_df["Total_Cap"].sum() > 0) else 0.0
    h_cpk = (uni_df["Total_Cost"].sum() / uni_df["Total_Wt"].sum()) if (not uni_df.empty and uni_df["Total_Wt"].sum() > 0) else 0.0
    sav_tot = int(rdb_df["Est Monthly Saving (Rs)"].sum()) if not rdb_df.empty else 0

    k1.metric("Unique Vehicles", f"{tot_v:,}")
    k2.metric("Unique Vendors", f"{tot_ven:,}")
    k3.metric("Critical (<35%) / Low (<60%)", f"{crit_v:,} / {low_v:,}")
    k4.metric("Overall Util %", f"{h_util:.1f}%")
    k5.metric("Overall CPK", f"₹{h_cpk:.2f}/kg")
    k6.metric("Rate Gap Saving", f"₹{sav_tot/1e5:.2f} L/mo")

    filter_title, filter_tag = build_filter_meta(sel_period, sel_ro, sel_branch, sel_lh, sel_route_pair, sel_direction, sel_model, q_search)
    filter_sig = (sel_period, sel_ro, sel_branch, sel_lh, sel_route_pair, sel_direction, sel_model, q_search)

    # Build Summary Tables once (100% synced with active filters!)
    if not uni_df.empty:
        ov_ro = uni_df.groupby("VendorRO").agg(
            Total_Vehs=("VehicleNo", "nunique"),
            Critical_35=("Util_Pct", lambda s: int((s < 35.0).sum())),
            Low_60=("Util_Pct", lambda s: int((s < 60.0).sum())),
            Watch_60_80=("Util_Pct", lambda s: int(((s >= 60.0) & (s < 80.0)).sum())),
            Good_80=("Util_Pct", lambda s: int((s >= 80.0).sum())),
            High_CPK_5=("CPK", lambda s: int((s > 5.0).sum())),
            Total_Wt=("Total_Wt", "sum"),
            Total_Cap=("Total_Cap", "sum"),
            Total_Cost=("Total_Cost", "sum"),
        ).reset_index()
        ov_ro["Util_Pct"] = np.where(ov_ro["Total_Cap"] > 0, (ov_ro["Total_Wt"] / ov_ro["Total_Cap"] * 100.0).round(1), 0.0)
        ov_ro["CPK"] = np.where(ov_ro["Total_Wt"] > 0, (ov_ro["Total_Cost"] / ov_ro["Total_Wt"]).round(2), 0.0)
        if not rdb_df.empty:
            rsav = rdb_df.groupby("RO")["Est Monthly Saving (Rs)"].sum().reset_index().rename(columns={"RO": "VendorRO", "Est Monthly Saving (Rs)": "Rate_Gap_Saving"})
            ov_ro = ov_ro.merge(rsav, on="VendorRO", how="left")
            ov_ro["Rate_Gap_Saving"] = ov_ro["Rate_Gap_Saving"].fillna(0).astype(int)
        else:
            ov_ro["Rate_Gap_Saving"] = 0
        ov_ro["Total Wt (kg)"] = ov_ro["Total_Wt"].round(0).astype(int)
        ov_ro["Total Cap (kg)"] = ov_ro["Total_Cap"].round(0).astype(int)
        ov_ro["Total Cost"] = ov_ro["Total_Cost"].round(0).astype(int)
        ov_ro = ov_ro.rename(columns={
            "VendorRO": "RO", "Util_Pct": "Util %", "Critical_35": "Critical (<35%)",
            "Low_60": "Low (<60%)", "High_CPK_5": "High CPK (>₹5)", "Good_80": "Good (>=80%)",
            "Total_Vehs": "Total Vehs", "Rate_Gap_Saving": "Rate Gap Saving",
        })
        ov_ro = ov_ro[["RO", "Util %", "CPK", "Critical (<35%)", "Low (<60%)", "High CPK (>₹5)", "Rate Gap Saving", "Total Cost", "Total Vehs", "Good (>=80%)", "Total Wt (kg)", "Total Cap (kg)"]].sort_values("Util %").reset_index(drop=True)

        ov_lh = uni_df.groupby("LH_Group").agg(
            Total_Vehs=("VehicleNo", "nunique"),
            Critical_35=("Util_Pct", lambda s: int((s < 35.0).sum())),
            Low_60=("Util_Pct", lambda s: int((s < 60.0).sum())),
            High_CPK_5=("CPK", lambda s: int((s > 5.0).sum())),
            Total_Wt=("Total_Wt", "sum"),
            Total_Cap=("Total_Cap", "sum"),
            Total_Cost=("Total_Cost", "sum"),
        ).reset_index()
        ov_lh["Util %"] = np.where(ov_lh["Total_Cap"] > 0, (ov_lh["Total_Wt"] / ov_lh["Total_Cap"] * 100.0).round(1), 0.0)
        ov_lh["CPK"] = np.where(ov_lh["Total_Wt"] > 0, (ov_lh["Total_Cost"] / ov_lh["Total_Wt"]).round(2), 0.0)
        ov_lh["Total Wt (kg)"] = ov_lh["Total_Wt"].round(0).astype(int)
        ov_lh["Total Cap (kg)"] = ov_lh["Total_Cap"].round(0).astype(int)
        ov_lh["Total Cost"] = ov_lh["Total_Cost"].round(0).astype(int)
        ov_lh = ov_lh.rename(columns={
            "LH_Group": "LH Group", "Critical_35": "Critical (<35%)", "Low_60": "Low (<60%)",
            "High_CPK_5": "High CPK (>₹5)", "Total_Vehs": "Total Vehs",
        })
        ov_lh = ov_lh[["LH Group", "Util %", "CPK", "Critical (<35%)", "Low (<60%)", "High CPK (>₹5)", "Total Cost", "Total Vehs", "Total Wt (kg)", "Total Cap (kg)"]].sort_values("Util %").reset_index(drop=True)

        mod_piv = uni_df.pivot_table(index="VehicleModel", columns="VendorRO", values="VehicleNo", aggfunc="nunique", fill_value=0)
        ro_cols_present = [c for c in SOUTH_ROS if c in mod_piv.columns]
        mu = uni_df.groupby("VehicleModel").agg(
            Cap_Disp=("Cap", lambda s: " / ".join(f"{int(c):,}" for c in sorted({int(round(x)) for x in s.dropna() if x > 0})) or "-"),
            Total_Vehicles=("VehicleNo", "nunique"),
            Unique_Vendors=("Vendor", "nunique"),
            Fail_Vehs=("Util_Pct", lambda s: int((s < 60.0).sum())),
            W=("Total_Wt", "sum"), C=("Total_Cap", "sum"), Cost=("Total_Cost", "sum"),
        )
        mod_piv["Cap (kg)"] = mu["Cap_Disp"]
        mod_piv["Util %"] = np.where(mu["C"] > 0, (mu["W"] / mu["C"] * 100.0).round(1), 0.0)
        mod_piv["CPK"] = np.where(mu["W"] > 0, (mu["Cost"] / mu["W"]).round(2), 0.0)
        mod_piv["Fail Vehs"] = mu["Fail_Vehs"].astype(int)
        mod_piv["Total Vehs"] = mu["Total_Vehicles"].astype(int)
        mod_piv["Vendors"] = mu["Unique_Vendors"].astype(int)
        mod_piv["Total Cost"] = mu["Cost"].round(0).astype(int)
        mod_piv["Total Wt (kg)"] = mu["W"].round(0).astype(int)
        mod_piv = mod_piv.reset_index().rename(columns={"VehicleModel": "Vehicle Model"})
        mod_piv = mod_piv[["Vehicle Model", "Cap (kg)", "Util %", "CPK", "Fail Vehs", "Total Vehs", "Vendors", "Total Cost", "Total Wt (kg)"] + ro_cols_present]
        mod_piv = mod_piv.sort_values(["Fail Vehs", "Util %"], ascending=[False, True]).reset_index(drop=True)

        # Build exact GRAND TOTAL versions (2nd row right below header)
        ov_ro_gt = add_grand_total_row(ov_ro, overrides={"Total Vehs": tot_v})
        ov_lh_gt = add_grand_total_row(ov_lh, overrides={"Total Vehs": tot_v})
        _mod_ov = {
            "Cap (kg)": "",
            "Util %": round(h_util, 1),
            "CPK": round(h_cpk, 2),
            "Total Vehs": tot_v,
            "Vendors": tot_ven,
        }
        for _rc in ro_cols_present:
            _mod_ov[_rc] = int(uni_df.loc[uni_df["VendorRO"] == _rc, "VehicleNo"].nunique())
        mod_piv_gt = add_grand_total_row(mod_piv, overrides=_mod_ov)
    else:
        ov_ro = pd.DataFrame()
        ov_lh = pd.DataFrame()
        mod_piv = pd.DataFrame()
        ov_ro_gt = pd.DataFrame()
        ov_lh_gt = pd.DataFrame()
        mod_piv_gt = pd.DataFrame()

    def _build_full_filtered_sheets():
        sh = {
            "0_RO_Health_Summary": (ov_ro_gt, f"RO Health Summary ({filter_title})"),
            "0B_LH_Summary": (ov_lh_gt, f"LH-Wise Summary ({filter_title})"),
            "1_Model_Summary": (mod_piv_gt, f"Vehicle Model Summary ({filter_title})"),
            "2_All_Vehicles": (add_grand_total_row(disp_uni(uni_df)), f"All Filtered Vehicles ({filter_title})"),
            "3_Rate_Gaps": (add_grand_total_row(rdb_df, skip_cols=["Cap (kg)", "Rate Gap (Rs)", "Min Rate (Rs)", "Max Rate (Rs)"]), f"Same-Branch Rate Gaps ({filter_title})"),
            "4_Tripwise_LH": (add_grand_total_row(tw_df.rename(columns={"Route_Pair": "Route Pair", "Util_Pct": "Util %", "Per_Trip_Cost": "Per Trip Cost", "Total_Cost": "Total Cost", "Cap_Int": "Cap (kg)", "Carried_Wt": "Carried Wt (kg)", "Total_Cap": "Total Cap (kg)", "Final_Type": "Segment", "Origin_RO": "Origin RO", "Dest_RO": "Dest RO"})), f"Trip-wise Linehaul ({filter_title})"),
            "5_Missing_Contracts": (add_grand_total_row(handoff_df.rename(columns={"VehicleNo": "Vehicle No", "VendorRO": "RO", "VendorBranch": "Branch", "VehicleModel": "Vehicle Model", "VehicleCapacity": "Cap (kg)", "TotalWt": "Total Wt (kg)", "VendorName": "Vendor", "Primary_Type": "Primary Type", "ContractType": "Contract Type", "ContractCost": "ERP Rate"}).assign(**{"Cap (kg)": lambda x: pd.to_numeric(x["Cap (kg)"], errors="coerce").fillna(0).round(0).astype(int), "Total Wt (kg)": lambda x: pd.to_numeric(x["Total Wt (kg)"], errors="coerce").fillna(0).round(0).astype(int), "ERP Rate": lambda x: pd.to_numeric(x["ERP Rate"], errors="coerce").fillna(0).round(0).astype(int)}), overrides={"RO": f"{handoff_df['VehicleNo'].nunique()} Vehs", "Date": f"{len(handoff_df):,} Days"}) if not handoff_df.empty else pd.DataFrame(), f"Missing ERP Contracts ({filter_title})"),
        }
        raw_d = format_raw_daily_logical(dly_f)
        if not raw_d.empty:
            sh["6_Raw_Daily_Data"] = (add_grand_total_row(raw_d), f"Raw Daily Data — Logical Order ({filter_title})")
        raw_m = format_raw_mcd_logical(mcd_f)
        if not raw_m.empty:
            sh["7_Raw_MCD_Trips"] = (add_grand_total_row(raw_m), f"Raw MCD Trips — Logical Order ({filter_title})")
        return sh

    # Active Filter Strip + Fast On-Demand Full Filtered Excel (with Logical Raw Data!)
    af_c1, af_c2 = st.columns([4.1, 1.9])
    af_c1.caption(f"Active Filter: **{filter_title}**")
    render_excel_download_box(
        af_c2, "Full Filtered Excel",
        f"South_Filtered_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx",
        _build_full_filtered_sheets, "full_top", filter_sig, btn_type="primary",
    )

    tab0, tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "0. Overall Summary",
        "1. Fleet & Model Counts",
        "2. Low Util & High CPK",
        "3. Same-Branch Rate Gaps",
        "4. Trip-wise Linehaul",
        "5. Missing ERP Contracts",
        "6. Full Excel",
    ])

    # ------------------------------------------------------------------
    # TAB 0: OVERALL EXECUTIVE DECISION-MAKING SUMMARY
    # ------------------------------------------------------------------
    with tab0:
        if uni_df.empty:
            st.info("No vehicles match the active filters.")
        else:
            t0_h1, t0_h2 = st.columns([4.5, 1.5])
            t0_h1.subheader("RO-wise Health Matrix (Critical / Low / High CPK / Saving)")
            def _t0_sheets():
                sh = {
                    "RO_Health_Matrix": (ov_ro_gt, f"South RO Health Matrix ({filter_title})"),
                    "LH_Group_Summary": (ov_lh_gt, f"LH-Wise Summary ({filter_title})"),
                }
                rd = format_raw_daily_logical(dly_f)
                if not rd.empty: sh["Raw_Daily_Data"] = (add_grand_total_row(rd), f"Raw Daily Data ({filter_title})")
                rm = format_raw_mcd_logical(mcd_f)
                if not rm.empty: sh["Raw_MCD_Trips"] = (add_grand_total_row(rm), f"Raw MCD Trips ({filter_title})")
                return sh
            render_excel_download_box(t0_h2, "Tab 0 Excel", f"Tab0_Overall_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t0_sheets, "tab0", filter_sig)
            render_exec_html_table(
                ov_ro_gt, height=280, util_cols=["Util %"], cpk_cols=["CPK"],
                fail_cols=["Critical (<35%)", "Low (<60%)", "High CPK (>₹5)"], saving_cols=["Rate Gap Saving"],
            )

            st.markdown("---")
            st.subheader("LH-Wise Summary (National / Zonal / Regional / Feeder)")
            render_exec_html_table(
                ov_lh_gt, height=280, util_cols=["Util %"], cpk_cols=["CPK"],
                fail_cols=["Critical (<35%)", "Low (<60%)", "High CPK (>₹5)"],
            )

            st.markdown("---")
            st.subheader("Top 5 Immediate Action Vehicles (Critical <35% & Highest Cost)")
            top5_crit_raw = uni_df[uni_df["Util_Pct"] < 35.0].sort_values("Total_Cost", ascending=False).head(5)
            top5_crit = top5_crit_raw[
                ["VehicleNo", "VendorRO", "VendorBranch", "VehicleModel", "Cap", "Util_Pct", "CPK", "Total_Cost", "Rate", "Vendor", "LH_Group"]
            ]
            if not top5_crit.empty:
                _t5_u = round(top5_crit_raw["Total_Wt"].sum() / top5_crit_raw["Total_Cap"].sum() * 100.0, 1) if top5_crit_raw["Total_Cap"].sum() > 0 else 0.0
                _t5_c = round(top5_crit_raw["Total_Cost"].sum() / top5_crit_raw["Total_Wt"].sum(), 2) if top5_crit_raw["Total_Wt"].sum() > 0 else 0.0
                render_exec_html_table(
                    add_grand_total_row(disp_uni(top5_crit), overrides={"Util %": _t5_u, "CPK": _t5_c}),
                    height=300, util_cols=["Util %"], cpk_cols=["CPK"],
                )
            else:
                st.success("Zero Critical (<35%) vehicles in active filter!")

    # ------------------------------------------------------------------
    # TAB 1: FLEET & MODEL COUNTS
    # ------------------------------------------------------------------
    with tab1:
        if uni_df.empty:
            st.info("No records match the active filters.")
        else:
            t1_h1, t1_h2 = st.columns([4.5, 1.5])
            t1_h1.subheader("Vehicle Model-wise Summary (Click row to see Route Pair / Branch & Vehicles)")
            def _t1_sheets():
                sh = {"Model_Summary": (mod_piv_gt, f"Vehicle Model Summary ({filter_title})")}
                rd = format_raw_daily_logical(dly_f)
                if not rd.empty: sh["Raw_Daily_Data"] = (add_grand_total_row(rd), f"Raw Daily Data ({filter_title})")
                rm = format_raw_mcd_logical(mcd_f)
                if not rm.empty: sh["Raw_MCD_Trips"] = (add_grand_total_row(rm), f"Raw MCD Trips ({filter_title})")
                return sh
            render_excel_download_box(t1_h2, "Tab 1 Excel", f"Tab1_Model_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t1_sheets, "tab1", filter_sig)
            st_mod = style_table(mod_piv_gt, util_cols=["Util %"], cpk_cols=["CPK"], fail_cols=["Fail Vehs"])
            ev_mod = st.dataframe(st_mod, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row", key="nu_df_mod")
            if ev_mod and ev_mod.selection.rows and 0 < ev_mod.selection.rows[0] <= len(mod_piv):
                st.session_state["_nu_pick_mod"] = mod_piv.iloc[ev_mod.selection.rows[0] - 1]["Vehicle Model"]
            picked_mod = st.session_state.get("_nu_pick_mod")
            if picked_mod and picked_mod in set(mod_piv["Vehicle Model"].tolist()):
                _pm1, _pm2 = st.columns([5.0, 1.0])
                _pm1.info(f"Vehicles under Model: {picked_mod}")
                if _pm2.button("✖ Close", key="nu_clr_mod", width="stretch"):
                    st.session_state.pop("_nu_pick_mod", None)
                    st.rerun()
                sub_mod_raw = uni_df[uni_df["VehicleModel"] == picked_mod].reset_index(drop=True)
                sub_mod_gt = add_grand_total_row(disp_uni(sub_mod_raw))
                render_exec_html_table(sub_mod_gt, height=360, util_cols=["Util %"], cpk_cols=["CPK"], status_cols=["Status"])
                def _t1_dd_sheets():
                    _vset = set(sub_mod_raw["VehicleNo"].unique())
                    sh = {"Model_Vehicles": (sub_mod_gt, f"{picked_mod} ({filter_title})")}
                    rd = format_raw_daily_logical(dly_f, veh_set=_vset)
                    if not rd.empty: sh["Raw_Daily_Data"] = (add_grand_total_row(rd), f"Raw Daily Data — {picked_mod} ({filter_title})")
                    rm = format_raw_mcd_logical(mcd_f, veh_set=_vset)
                    if not rm.empty: sh["Raw_MCD_Trips"] = (add_grand_total_row(rm), f"Raw MCD Trips — {picked_mod} ({filter_title})")
                    return sh
                render_excel_download_box(
                    st, f"{picked_mod} Excel",
                    f"Model_{re.sub(r'[^A-Za-z0-9]+', '_', picked_mod).strip('_')[:20]}_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx",
                    _t1_dd_sheets, "tab1_dd", (filter_sig, picked_mod),
                )

    # ------------------------------------------------------------------
    # TAB 2: LOW UTIL & HIGH CPK (ZERO KEYERROR + INCLUDES NATIONAL/ZONAL!)
    # ------------------------------------------------------------------
    with tab2:
        f1, f2, f3 = st.columns([2.0, 1.8, 1.5])
        status_pick = f1.selectbox("Filter by Status:", ["ALL", "CRITICAL (<35%)", "LOW (<60%)", "WATCH (60-80%)", "GOOD (>=80%)"])
        cpk_only = f2.checkbox("Show only High CPK (> ₹5/kg)", value=False)

        vd_show = uni_df.copy()
        if not vd_show.empty:
            if status_pick != "ALL" and "Status" in vd_show.columns:
                vd_show = vd_show[vd_show["Status"] == status_pick]
            if cpk_only and "CPK" in vd_show.columns:
                vd_show = vd_show[vd_show["CPK"] > 5.0]

        t2_extra = f" | Status: {status_pick}" if status_pick != "ALL" else ""
        t2_extra += " | CPK > Rs.5" if cpk_only else ""
        t2_tag = filter_tag + (f"_{status_pick.split()[0]}" if status_pick != "ALL" else "") + ("_HighCPK" if cpk_only else "")
        vd_disp_gt = add_grand_total_row(disp_uni(vd_show)) if not vd_show.empty else pd.DataFrame()
        def _t2_sheets():
            _vset = set(vd_show["VehicleNo"].unique()) if not vd_show.empty else set()
            sh = {"Vehicles_Util_CPK": (vd_disp_gt, f"Vehicle Utilization & CPK ({filter_title}{t2_extra})")}
            rd = format_raw_daily_logical(dly_f, veh_set=_vset)
            if not rd.empty: sh["Raw_Daily_Data"] = (add_grand_total_row(rd), f"Matched Raw Daily Data ({filter_title}{t2_extra})")
            rm = format_raw_mcd_logical(mcd_f, veh_set=_vset)
            if not rm.empty: sh["Raw_MCD_Trips"] = (add_grand_total_row(rm), f"Matched Raw MCD Trips ({filter_title}{t2_extra})")
            return sh
        render_excel_download_box(f3, "Tab 2 Excel", f"Tab2_Vehicles_{t2_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t2_sheets, "tab2", (filter_sig, status_pick, cpk_only))
        if vd_show.empty:
            st.info("No vehicles match this Status / CPK filter.")
        else:
            st_vd = style_table(vd_disp_gt, util_cols=["Util %"], cpk_cols=["CPK"], status_cols=["Status"])
            ev_vd = st.dataframe(st_vd, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row", key="nu_df_vd")
            if ev_vd and ev_vd.selection.rows and 0 < ev_vd.selection.rows[0] <= len(vd_show):
                _rv = vd_show.iloc[ev_vd.selection.rows[0] - 1]
                st.session_state["_nu_pick_veh"] = (_rv["VehicleNo"], _rv["Mode"])
            _pv = st.session_state.get("_nu_pick_veh")
            if _pv and _pv[0] in set(vd_show["VehicleNo"].tolist()):
                picked_v, _pv_mode = _pv
                row_v = {"VehicleNo": picked_v, "Mode": _pv_mode}
                _pv1, _pv2 = st.columns([5.0, 1.0])
                _pv1.info(f"Raw History — {picked_v} ({row_v['Mode']})")
                if _pv2.button("✖ Close", key="nu_clr_veh", width="stretch"):
                    st.session_state.pop("_nu_pick_veh", None)
                    st.rerun()
                if row_v["Mode"] == "Trip-wise":
                    raw_v = add_grand_total_row(format_raw_mcd_logical(mcd_f, veh_set={picked_v}))
                    render_exec_html_table(raw_v, height=340, util_cols=["Util %"], cpk_cols=["CPK (₹/kg)"])
                else:
                    raw_v = add_grand_total_row(format_raw_daily_logical(dly_f, veh_set={picked_v}))
                    render_exec_html_table(raw_v, height=340, util_cols=["Util %"], cpk_cols=["CPK (₹/kg)"])

    # ------------------------------------------------------------------
    # TAB 3: SAME-BRANCH RATE GAPS
    # ------------------------------------------------------------------
    with tab3:
        t3_h1, t3_h2 = st.columns([4.5, 1.5])
        t3_h1.subheader("Same-Branch Rate Gaps (Highest Monthly Saving First)")
        if rdb_df.empty:
            st.success("No same-branch rate differences found in active filter.")
        else:
            rdb_gt = add_grand_total_row(rdb_df, skip_cols=["Cap (kg)", "Rate Gap (Rs)", "Min Rate (Rs)", "Max Rate (Rs)"])
            def _t3_sheets():
                _r_keys = set(zip(rdb_df["RO"], rdb_df["Branch"], rdb_df["Vehicle Model"]))
                _dw_m = uni_df[uni_df["Mode"] == "Day-wise"]
                _vset = set(_dw_m.loc[[(r, b, m) in _r_keys for r, b, m in zip(_dw_m["VendorRO"], _dw_m["VendorBranch"], _dw_m["VehicleModel"])], "VehicleNo"].unique())
                sh = {"Rate_Disparity": (rdb_gt, f"Same-Branch Rate Gaps ({filter_title})")}
                rd = format_raw_daily_logical(dly_f, veh_set=_vset)
                if not rd.empty: sh["Raw_Daily_Data"] = (add_grand_total_row(rd), f"Matched Raw Daily Data — Rate Gap Vehicles ({filter_title})")
                return sh
            render_excel_download_box(t3_h2, "Tab 3 Excel", f"Tab3_RateGaps_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t3_sheets, "tab3", filter_sig)
            st_r = style_table(rdb_gt, saving_cols=["Est Monthly Saving (Rs)", "Rate Gap (Rs)"], fmt_map={"Min Rate (Rs)": "₹{:,.0f}", "Max Rate (Rs)": "₹{:,.0f}", "Rate Gap (Rs)": "₹{:,.0f}", "Est Monthly Saving (Rs)": "₹{:,.0f}"})
            ev_r = st.dataframe(st_r, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row", key="nu_df_rdb")
            if ev_r and ev_r.selection.rows and 0 < ev_r.selection.rows[0] <= len(rdb_df):
                _rr = rdb_df.iloc[ev_r.selection.rows[0] - 1]
                st.session_state["_nu_pick_rdb"] = (_rr["RO"], _rr["Branch"], _rr["Vehicle Model"], int(_rr["Cap (kg)"]), _rr["Contract Type"])
            _pr = st.session_state.get("_nu_pick_rdb")
            _m_rdb = rdb_df[(rdb_df["RO"] == _pr[0]) & (rdb_df["Branch"] == _pr[1]) & (rdb_df["Vehicle Model"] == _pr[2]) & (rdb_df["Cap (kg)"] == _pr[3]) & (rdb_df["Contract Type"] == _pr[4])] if _pr else pd.DataFrame()
            if not _m_rdb.empty:
                row_r = _m_rdb.iloc[0]
                _pr1, _pr2 = st.columns([5.0, 1.0])
                _pr1.info(f"All Vehicles in {row_r['Branch']} | {row_r['Vehicle Model']} ({row_r['Cap (kg)']} kg, {row_r['Contract Type']})")
                if _pr2.button("✖ Close", key="nu_clr_rdb", width="stretch"):
                    st.session_state.pop("_nu_pick_rdb", None)
                    st.rerun()
                sub_r = uni_df[(uni_df["Mode"] == "Day-wise") & (uni_df["VendorRO"] == row_r["RO"]) & (uni_df["VendorBranch"] == row_r["Branch"]) & (uni_df["VehicleModel"] == row_r["Vehicle Model"]) & (uni_df["Cap"].round(0).astype(int) == row_r["Cap (kg)"]) & (uni_df["ContractType"] == row_r["Contract Type"])].sort_values("Rate", ascending=False).copy()
                sub_r_cols = [
                    "VehicleNo", "ContractType", "Primary_Type", "Rate", "Vendor",
                    "Status", "Util_Pct", "CPK", "Total_Cost",
                    "VehicleModel", "Cap", "Total_Wt", "Total_Cap", "Units",
                    "VendorRO", "VendorBranch"
                ]
                sub_r = sub_r[[c for c in sub_r_cols if c in sub_r.columns]].reset_index(drop=True)
                sub_r_gt = add_grand_total_row(disp_uni(sub_r))
                render_exec_html_table(sub_r_gt, height=320, util_cols=["Util %"], cpk_cols=["CPK"], status_cols=["Status"])
                def _t3_dd_sheets():
                    _vset = set(sub_r["VehicleNo"].unique())
                    sh = {"Branch_Vehicles": (sub_r_gt, f"{row_r['Branch']} | {row_r['Vehicle Model']} ({filter_title})")}
                    rd = format_raw_daily_logical(dly_f, veh_set=_vset)
                    if not rd.empty: sh["Raw_Daily_Data"] = (add_grand_total_row(rd), f"Raw Daily Data — {row_r['Branch']} {row_r['Vehicle Model']}")
                    return sh
                render_excel_download_box(
                    st, f"{row_r['Branch'].split('-')[0].strip()} {row_r['Vehicle Model']} Excel",
                    f"RateGap_{row_r['RO']}_{row_r['Branch'].split('-')[0].strip()}_{datetime.date.today():%d_%b_%Y}.xlsx",
                    _t3_dd_sheets, "tab3_dd", (filter_sig, row_r["RO"], row_r["Branch"], row_r["Vehicle Model"]),
                )

    # ------------------------------------------------------------------
    # TAB 4: TRIP-WISE LINEHAUL (NATIONAL, ZONAL, FIXED-PER-TRIP REGIONAL)
    # ------------------------------------------------------------------
    with tab4:
        t4_h1, t4_h2 = st.columns([4.5, 1.5])
        t4_h1.subheader("Trip-wise Linehaul Performance (Failures First)")
        if tw_df.empty:
            st.info("No trip-wise linehaul records in active filter.")
        else:
            tw_disp = tw_df.rename(columns={
                "Route_Pair": "Route Pair", "Util_Pct": "Util %", "Per_Trip_Cost": "Per Trip Cost",
                "Total_Cost": "Total Cost", "Cap_Int": "Cap (kg)", "Carried_Wt": "Carried Wt (kg)",
                "Total_Cap": "Total Cap (kg)", "Final_Type": "Segment", "Origin_RO": "Origin RO", "Dest_RO": "Dest RO",
            })
            tw_disp_gt = add_grand_total_row(tw_disp)
            def _t4_sheets():
                sh = {"Tripwise_Linehaul": (tw_disp_gt, f"Trip-wise Linehaul ({filter_title})")}
                rm = format_raw_mcd_logical(mcd_f, tripwise_only=True)
                if not rm.empty: sh["Raw_MCD_Trips"] = (add_grand_total_row(rm), f"Matched Raw MCD Trips ({filter_title})")
                return sh
            render_excel_download_box(t4_h2, "Tab 4 Excel", f"Tab4_Linehaul_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t4_sheets, "tab4", filter_sig)
            st_tw = style_table(tw_disp_gt, util_cols=["Util %"], cpk_cols=["CPK"], status_cols=["Status"])
            ev_tw = st.dataframe(st_tw, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row", key="nu_df_tw")
            if ev_tw and ev_tw.selection.rows and 0 < ev_tw.selection.rows[0] <= len(tw_df):
                _rtw = tw_df.iloc[ev_tw.selection.rows[0] - 1]
                st.session_state["_nu_pick_tw"] = (_rtw["Direction"], int(_rtw["Cap_Int"]), _rtw["Final_Type"])
            _ptw = st.session_state.get("_nu_pick_tw")
            _m_tw = tw_df[(tw_df["Direction"] == _ptw[0]) & (tw_df["Cap_Int"] == _ptw[1]) & (tw_df["Final_Type"] == _ptw[2])] if _ptw else pd.DataFrame()
            if not _m_tw.empty:
                r_tw = _m_tw.iloc[0]
                _tw1, _tw2 = st.columns([5.0, 1.0])
                _tw1.info(f"Raw MCD Trips — {r_tw['Direction']} ({int(r_tw['Cap_Int'])} kg)")
                if _tw2.button("✖ Close", key="nu_clr_tw", width="stretch"):
                    st.session_state.pop("_nu_pick_tw", None)
                    st.rerun()
                sub_tw_m = mcd_f[(mcd_f["Direction"] == r_tw["Direction"]) & (mcd_f["Cap"].round(0).astype(int) == r_tw["Cap_Int"]) & (mcd_f["Final_Type"] == r_tw["Final_Type"])]
                render_exec_html_table(add_grand_total_row(format_raw_mcd_logical(sub_tw_m)), height=340, util_cols=["Util %"], cpk_cols=["CPK (₹/kg)"])

    # ------------------------------------------------------------------
    # TAB 5: MISSING ERP CONTRACTS
    # ------------------------------------------------------------------
    with tab5:
        t5_h1, t5_h2 = st.columns([4.5, 1.5])
        t5_h1.subheader("Missing / Blank ERP Contracts (Excluded from Main Averages)")
        if handoff_df.empty:
            st.success("Zero missing ERP contracts in active filter!")
        else:
            h_disp = handoff_df.rename(columns={
                "VehicleNo": "Vehicle No", "VendorRO": "RO", "VendorBranch": "Branch",
                "VehicleModel": "Vehicle Model", "VehicleCapacity": "Cap (kg)", "TotalWt": "Total Wt (kg)",
                "VendorName": "Vendor", "Primary_Type": "Primary Type", "ContractType": "Contract Type", "ContractCost": "ERP Rate",
            }).copy()
            for _hc in ("Cap (kg)", "Total Wt (kg)", "ERP Rate"):
                if _hc in h_disp.columns:
                    h_disp[_hc] = pd.to_numeric(h_disp[_hc], errors="coerce").fillna(0).round(0).astype(int)
            h_disp_gt = add_grand_total_row(h_disp, overrides={"RO": f"{handoff_df['VehicleNo'].nunique()} Vehs", "Date": f"{len(handoff_df):,} Days"})
            t5_h2.download_button("⬇️ Download Tab 5 Excel (.xlsx)", data=make_single_module_excel({"Missing_Contracts": (h_disp_gt, f"Missing ERP Contracts ({filter_title})")}), file_name=f"Tab5_Missing_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
            st.warning(f"{handoff_df['VehicleNo'].nunique()} vehicle(s) across {len(handoff_df)} day(s) have blank ContractType, Capacity, or Rate in ERP.")
            render_exec_html_table(h_disp_gt, height=tbl_h)

    # ------------------------------------------------------------------
    # TAB 6: FULL EXCEL EXPORT
    # ------------------------------------------------------------------
    with tab6:
        st.subheader("Full Filtered Excel Export")
        st.caption(f"Includes all summary tabs (with GRAND TOTAL on Row 2) + Logical Raw Daily & MCD Trip sheets for: **{filter_title}**")
        c_dl1, _ = st.columns([1.8, 3.2])
        render_excel_download_box(
            c_dl1, "Full Filtered Excel",
            f"South_Filtered_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx",
            _build_full_filtered_sheets, "full_tab6", filter_sig, btn_type="primary",
        )


def render_payment_status_module():
    # ------------------------------------------------------------------
    # DATA LOADER (SHARED LIVE STORE — ADMIN UPLOADS ARE LIVE FOR ALL USERS!)
    # ------------------------------------------------------------------
    is_admin = render_admin_sidebar_gate()
    store = get_shared_live_store()

    if is_admin:
        with st.sidebar:
            st.header("Payment Data (Admin)")
            up_file_sb = st.file_uploader("Upload Payment file.zip / all_data.xlsx (Publishes Live for All Users)", type=["zip", "xlsx", "csv", "gz"], key="pay_up_sb")
            if up_file_sb is not None:
                _p_sig = (up_file_sb.name, up_file_sb.size)
                if st.session_state.get("_pay_last_pub_sig") != _p_sig:
                    _p_df, _rc, _ec = load_uploaded_payment(up_file_sb.getvalue(), up_file_sb.name)
                    _publish_pay_live(_p_df, _rc, _ec, source_name=up_file_sb.name)
                    st.session_state["_pay_last_pub_sig"] = _p_sig
                    st.rerun()
            if store.get("pay_updated"):
                st.success(f"✅ Live for All Users ({store['pay_updated']})")
                if st.button("🗑️ Revert to Default Repo Data", key="pay_rm_file", width="stretch"):
                    _clear_pay_live()
                    st.session_state.pop("_pay_last_pub_sig", None)
                    st.rerun()

    df_pay_all, raw_tot_cnt, excl_cnt, _pay_upd, _pay_src = _get_live_pay_data()

    if df_pay_all.empty:
        if is_admin:
            st.subheader("Upload Payment Data (Payment file.zip or all_data.xlsx)")
            up_file_main = st.file_uploader("Drop Payment file.zip or all_data.xlsx here — it will publish LIVE for all users:", type=["zip", "xlsx", "csv", "gz"], key="pay_up_main")
            if up_file_main is not None:
                _p_df, _rc, _ec = load_uploaded_payment(up_file_main.getvalue(), up_file_main.name)
                _publish_pay_live(_p_df, _rc, _ec, source_name=up_file_main.name)
                st.rerun()
        else:
            st.info("Payment Status data is currently being refreshed by Admin. Click **🔄 Sync** above once uploaded.")
        st.stop()

    # ------------------------------------------------------------------
    # HEADER + RECONCILIATION + FULL SCREEN TOGGLE
    # ------------------------------------------------------------------
    if "_pay_persist" not in st.session_state:
        st.session_state["_pay_persist"] = {}
    _pp = st.session_state["_pay_persist"]

    def _reset_pay_filters():
        st.session_state["_pay_persist"] = {}
        st.session_state["pay_top_bucket"] = "ALL BUCKETS"
        st.session_state["pay_sel_bkt"] = "ALL BUCKETS"
        st.session_state.pop("_pay_pick_grp", None)

    hc1, hc2, hc3 = st.columns([4.4, 0.9, 1.0])
    hc1.title("Pending Payments Tracker")
    hc2.button("🔄 Reset Filters", key="pay_reset_btn", width="stretch", on_click=_reset_pay_filters)
    full_screen = hc3.toggle("Full-Screen Tables", value=bool(_pp.get("fs", False)), key="pay_fs_toggle")
    _pp["fs"] = full_screen
    tbl_h = 620 if full_screen else 420

    st.caption(
        f"File Reconciliation: Total Rows in File: **{raw_tot_cnt:,}** · "
        f"Excluded (Cancelled / Declined / Failed): **{excl_cnt:,}** · "
        f"Active Bills Loaded: **{len(df_pay_all):,}**"
    )

    # ------------------------------------------------------------------
    # TOP CASCADING FILTER BAR (INCLUDES BUCKET & AGING DAYS FILTER)
    # ------------------------------------------------------------------
    bkt_opts = ["ALL BUCKETS"] + BUCKET_LABELS
    if "pay_top_bucket" not in st.session_state or st.session_state["pay_top_bucket"] not in bkt_opts:
        st.session_state["pay_top_bucket"] = "ALL BUCKETS"
    if "pay_sel_bkt" not in st.session_state or st.session_state["pay_sel_bkt"] not in bkt_opts:
        st.session_state["pay_sel_bkt"] = st.session_state["pay_top_bucket"]

    def _set_pay_bucket(val):
        st.session_state["pay_top_bucket"] = val
        st.session_state["pay_sel_bkt"] = val

    fc1, fc2, fc3, fc4, fc5, fc6, fc7 = st.columns([0.82, 0.85, 1.0, 1.28, 0.95, 1.22, 1.0])
    zone_opts = ["ALL ZONES"] + sorted([z for z in df_pay_all["Zone"].unique() if z])
    _z_def = _pp.get("zone", "ALL ZONES")
    sel_zone = fc1.selectbox("Zone", zone_opts, index=zone_opts.index(_z_def) if _z_def in zone_opts else 0)
    _pp["zone"] = sel_zone

    _tmp_r = df_pay_all if sel_zone == "ALL ZONES" else df_pay_all[df_pay_all["Zone"] == sel_zone]
    ro_opts = ["ALL ROs"] + sorted([r for r in _tmp_r["RO Name"].unique() if r])
    _pro_def = _pp.get("ro", "ALL ROs")
    sel_ro = fc2.selectbox("RO", ro_opts, index=ro_opts.index(_pro_def) if _pro_def in ro_opts else 0)
    _pp["ro"] = sel_ro

    month_opts = ["ALL MONTHS"] + _sort_months_desc([m for m in _tmp_r["Invoice Month"].unique() if m and m != "Unknown"])
    _pm_def = _pp.get("month", "ALL MONTHS")
    sel_month = fc3.selectbox("Invoice Month", month_opts, index=month_opts.index(_pm_def) if _pm_def in month_opts else 0)
    _pp["month"] = sel_month

    sel_bkt = fc4.selectbox("Payment Bucket", bkt_opts, key="pay_sel_bkt")
    st.session_state["pay_top_bucket"] = sel_bkt

    aging_opts = ["ALL AGING", "30+ Days (Critical)", "16-30 Days", "8-15 Days", "0-7 Days", "Paid"]
    _pa_def = _pp.get("aging", "ALL AGING")
    sel_aging = fc5.selectbox("Ageing / Days", aging_opts, index=aging_opts.index(_pa_def) if _pa_def in aging_opts else 0)
    _pp["aging"] = sel_aging

    cat_opts = ["ALL CATEGORIES"] + sorted([c for c in _tmp_r["Category"].unique() if c])
    _pc_def = _pp.get("cat", "ALL CATEGORIES")
    sel_cat = fc6.selectbox("Category", cat_opts, index=cat_opts.index(_pc_def) if _pc_def in cat_opts else 0)
    _pp["cat"] = sel_cat

    _pq_def = _pp.get("search", "")
    q_search = fc7.text_input("Search", value=_pq_def, placeholder="Bill / Vendor / Veh").strip().upper()
    _pp["search"] = q_search

    # Quick 1-Click Upper Bucket Filter Pills (on_click callback prevents StreamlitWidgetAlreadyInstantiatedError)
    pill_cols = st.columns([1.45, 0.9, 1.35, 1.15, 1.1, 0.85])
    pill_specs = [
        ("ALL BUCKETS", "All Active"),
        ("Payment Pending / Paid", "Pending / Paid"),
        ("Draft", "Draft"),
        ("Cost Control Pending", "Cost Control"),
        ("Finance Pending", "Finance Pending"),
        ("Finance Hold", "Finance Hold"),
    ]
    for pc_i, (p_val, p_lbl) in enumerate(pill_specs):
        pill_cols[pc_i].button(
            p_lbl,
            type="primary" if sel_bkt == p_val else "secondary",
            width="stretch",
            key=f"pay_pill_{pc_i}",
            on_click=_set_pay_bucket,
            args=(p_val,),
        )

    # Apply Filters
    df_f = df_pay_all.copy()
    if sel_zone != "ALL ZONES":
        df_f = df_f[df_f["Zone"] == sel_zone]
    if sel_ro != "ALL ROs":
        df_f = df_f[df_f["RO Name"] == sel_ro]
    if sel_month != "ALL MONTHS":
        df_f = df_f[df_f["Invoice Month"] == sel_month]
    if sel_bkt != "ALL BUCKETS":
        df_f = df_f[df_f["Payment Group"] == sel_bkt]
    if sel_aging != "ALL AGING":
        df_f = df_f[df_f["Aging Bucket"] == sel_aging]
    if sel_cat != "ALL CATEGORIES":
        df_f = df_f[df_f["Category"] == sel_cat]
    if q_search:
        m_q = (
            df_f["Invoice Id"].str.upper().str.contains(q_search, na=False, regex=False)
            | df_f["Bill No."].str.upper().str.contains(q_search, na=False, regex=False)
            | df_f["Vendor Name"].str.upper().str.contains(q_search, na=False, regex=False)
            | df_f["Bill Uploader"].str.upper().str.contains(q_search, na=False, regex=False)
            | df_f["Pending With"].str.upper().str.contains(q_search, na=False, regex=False)
            | df_f["vehicle_no"].str.upper().str.contains(q_search, na=False, regex=False)
        )
        df_f = df_f[m_q]

    if df_f.empty:
        st.warning("No active payment records match the selected filters.")
        st.stop()

    # Active filter metadata
    f_parts = [sel_zone, sel_ro, sel_month]
    if sel_bkt != "ALL BUCKETS": f_parts.append(sel_bkt)
    if sel_aging != "ALL AGING": f_parts.append(sel_aging)
    if sel_cat != "ALL CATEGORIES": f_parts.append(sel_cat[:24])
    if q_search: f_parts.append(f"Q:{q_search}")
    filter_title = " | ".join(f_parts)
    filter_tag = re.sub(r"[^A-Za-z0-9]+", "_", "_".join(f_parts[:4])).strip("_")[:35]
    filter_sig = (sel_zone, sel_ro, sel_month, sel_bkt, sel_aging, sel_cat, q_search)

    # ------------------------------------------------------------------
    # TOP 5-BUCKET EXECUTIVE KPI STRIP
    # ------------------------------------------------------------------
    tot_bills = len(df_f)
    bkt_cnts = df_f["Payment Group"].value_counts().to_dict()
    bkt_amts = df_f.groupby("Payment Group")["Amount"].sum().to_dict()
    stuck_df = df_f[df_f["Payment Group"].isin(STUCK_BUCKETS)].copy()

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Active Bills", f"{tot_bills:,}", delta=f"₹{df_f['Amount'].sum()/1e7:.2f} Cr", delta_color="off")
    k2.metric("Payment Pending / Paid", f"{bkt_cnts.get('Payment Pending / Paid', 0):,}", delta=f"{(bkt_cnts.get('Payment Pending / Paid', 0)/tot_bills*100):.1f}%", delta_color="off")
    k3.metric("Draft (Red)", f"{bkt_cnts.get('Draft', 0):,}", delta=f"₹{bkt_amts.get('Draft', 0)/1e5:.1f} L", delta_color="off")
    k4.metric("Cost Control Pending", f"{bkt_cnts.get('Cost Control Pending', 0):,}", delta=f"₹{bkt_amts.get('Cost Control Pending', 0)/1e5:.1f} L", delta_color="off")
    k5.metric("Finance Pending", f"{bkt_cnts.get('Finance Pending', 0):,}", delta=f"₹{bkt_amts.get('Finance Pending', 0)/1e5:.1f} L", delta_color="off")
    k6.metric("Finance Hold (Red)", f"{bkt_cnts.get('Finance Hold', 0):,}", delta=f"₹{bkt_amts.get('Finance Hold', 0)/1e5:.1f} L", delta_color="off")

    if sel_bkt != "ALL BUCKETS" or sel_aging != "ALL AGING":
        _non_paid = df_f[df_f["Status_Clean"] != "PAID"]
        _avg_d = float(_non_paid["Days Pending"].mean()) if not _non_paid.empty else 0.0
        _max_d = int(_non_paid["Days Pending"].max()) if not _non_paid.empty else 0
        _c30_b = int((_non_paid["Days Pending"] > 30).sum()) if not _non_paid.empty else 0
        _c16_30 = int(((_non_paid["Days Pending"] > 15) & (_non_paid["Days Pending"] <= 30)).sum()) if not _non_paid.empty else 0
        _c8_15 = int(((_non_paid["Days Pending"] > 7) & (_non_paid["Days Pending"] <= 15)).sum()) if not _non_paid.empty else 0
        _c0_7 = int((_non_paid["Days Pending"] <= 7).sum()) if not _non_paid.empty else 0
        st.info(
            f"⏳ **Ageing Breakdown ({filter_title}):** "
            f"Avg Pending: **{_avg_d:.1f} days** · Max: **{_max_d} days** | "
            f"30+ Days: **{_c30_b:,}** · 16–30 Days: **{_c16_30:,}** · 8–15 Days: **{_c8_15:,}** · 0–7 Days: **{_c0_7:,}**"
        )

    tab1, tab2, tab3, tab4 = st.tabs([
        "1. Payment Summary",
        f"2. Stuck Bills & Aging ({len(stuck_df):,})",
        f"3. Detailed Invoices ({tot_bills:,})",
        "4. Full Excel",
    ])

    # ------------------------------------------------------------------
    # TAB 1: PAYMENT PERFORMANCE SUMMARY (CLICK ROW -> RAW INVOICES)
    # ------------------------------------------------------------------
    with tab1:
        t1_c1, t1_c2 = st.columns([3.8, 1.8])
        grp_mode = t1_c1.radio("Group Summary By:", ["RO-wise", "Vendor-wise", "Uploader-wise", "Month-wise", "Category-wise"], horizontal=True, key="pay_grp_radio")
        grp_map = {"RO-wise": ("RO Name", "RO"), "Vendor-wise": ("Vendor Name", "Vendor"), "Uploader-wise": ("Bill Uploader", "Bill Uploader"), "Month-wise": ("Invoice Month", "Invoice Month"), "Category-wise": ("Category", "Category")}
        g_col, g_lbl = grp_map[grp_mode]

        g_clean = df_f[g_col].fillna("Unassigned").astype(str).str.strip().replace("", "Unassigned")
        piv = pd.crosstab(g_clean, df_f["Payment Group"]).reindex(columns=BUCKET_LABELS, fill_value=0)
        tot_s = piv.sum(axis=1).astype(int)
        amt_s = df_f.groupby(g_clean)["Amount"].sum().reindex(piv.index).fillna(0).astype(int)
        stuck_s = piv[STUCK_BUCKETS].sum(axis=1).astype(int)

        _np_df = df_f[df_f["Status_Clean"] != "PAID"]
        _avg_map = _np_df.groupby(g_clean)["Days Pending"].mean().round(1) if not _np_df.empty else pd.Series(dtype=float)
        _max_map = _np_df.groupby(g_clean)["Days Pending"].max() if not _np_df.empty else pd.Series(dtype=int)
        _c30_map = _np_df[_np_df["Days Pending"] > 30].groupby(g_clean)["Invoice Id"].count() if not _np_df.empty else pd.Series(dtype=int)
        avg_s = piv.index.map(_avg_map).fillna(0.0).round(1)
        max_s = piv.index.map(_max_map).fillna(0).astype(int)
        c30_s = piv.index.map(_c30_map).fillna(0).astype(int)

        pay_sum = pd.DataFrame({
            g_lbl: piv.index.astype(str),
            "Total Bills": tot_s.values,
            "Stuck Bills": stuck_s.values,
            "30+ Days": c30_s.values,
            "Avg Days": avg_s.values,
            "Max Days": max_s.values,
            "Total Amount (₹)": amt_s.values,
        })
        for b in BUCKET_LABELS:
            pay_sum[b] = [_fmt_pct_cnt(c, t) for c, t in zip(piv[b].values, tot_s.values)]

        if grp_mode == "Month-wise":
            m_ord = {m: i for i, m in enumerate(_sort_months_desc(pay_sum[g_lbl].tolist()))}
            pay_sum = pay_sum.assign(_o=pay_sum[g_lbl].map(m_ord).fillna(999)).sort_values("_o").drop(columns=["_o"]).reset_index(drop=True)
        else:
            pay_sum = pay_sum.sort_values(["Stuck Bills", "Total Bills"], ascending=[False, False]).reset_index(drop=True)

        _gt_tot_b = int(tot_s.sum())
        _pay_gt_ov = {
            "Total Bills": _gt_tot_b,
            "Stuck Bills": int(stuck_s.sum()),
            "30+ Days": int((_np_df["Days Pending"] > 30).sum()) if not _np_df.empty else 0,
            "Avg Days": round(float(_np_df["Days Pending"].mean()), 1) if not _np_df.empty else 0.0,
            "Max Days": int(_np_df["Days Pending"].max()) if not _np_df.empty else 0,
            "Total Amount (₹)": int(amt_s.sum()),
        }
        for b in BUCKET_LABELS:
            _pay_gt_ov[b] = _fmt_pct_cnt(int(piv[b].sum()), _gt_tot_b)
        pay_sum_gt = add_grand_total_row(pay_sum, overrides=_pay_gt_ov)

        def _t1_xl():
            _sorted_all = df_f.sort_values(["Days Pending", "Amount"], ascending=[False, False])
            return {
                f"{grp_mode}_Summary": (pay_sum_gt, f"Payment {grp_mode} Summary ({filter_title})"),
                "Raw_Invoices": (add_invoice_grand_total(format_detailed_invoices_logical(_sorted_all), _sorted_all), f"Matched Invoices ({filter_title})"),
            }
        render_pay_excel_box(t1_c2, "Tab 1 Excel", f"Payment_{grp_mode}_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t1_xl, "pay_t1", (filter_sig, grp_mode))

        ev_sum = st.dataframe(style_pay_df(pay_sum_gt), width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row", key="pay_df_sum")
        if ev_sum and ev_sum.selection.rows and 0 < ev_sum.selection.rows[0] <= len(pay_sum):
            st.session_state["_pay_pick_grp"] = (grp_mode, pay_sum.iloc[ev_sum.selection.rows[0] - 1][g_lbl])
        _pg = st.session_state.get("_pay_pick_grp")
        if _pg and _pg[0] == grp_mode and _pg[1] in set(pay_sum[g_lbl].tolist()):
            picked_g = _pg[1]
            _pg1, _pg2 = st.columns([5.0, 1.0])
            _pg1.info(f"Invoices for **{picked_g}** (sorted by highest Days Pending)")
            if _pg2.button("✖ Close", key="pay_clr_grp", width="stretch"):
                st.session_state.pop("_pay_pick_grp", None)
                st.rerun()
            sub_g = df_f[g_clean == picked_g].sort_values(["Days Pending", "Amount"], ascending=[False, False])
            sub_disp = add_invoice_grand_total(format_detailed_invoices_logical(sub_g.head(300)), sub_g)
            render_pay_html_table(sub_disp, height=360, status_cols=["Payment Bucket", "ERP Status", "Aging Bucket"], days_cols=["Days Pending"])
            render_pay_excel_box(
                st, f"{picked_g[:20]} Invoices Excel",
                f"Invoices_{re.sub(r'[^A-Za-z0-9]+', '_', picked_g).strip('_')[:20]}_{datetime.date.today():%d_%b_%Y}.xlsx",
                lambda: {"Invoices": (add_invoice_grand_total(format_detailed_invoices_logical(sub_g), sub_g), f"Invoices — {picked_g} ({filter_title})")},
                "pay_t1_dd", (filter_sig, grp_mode, picked_g),
            )

    # ------------------------------------------------------------------
    # TAB 2: STUCK BILLS & AGING ESCALATION
    # ------------------------------------------------------------------
    age_tbl_gt = pd.DataFrame()
    with tab2:
        if stuck_df.empty:
            st.success("Zero stuck bills in active filter!")
        else:
            t2_c1, t2_c2 = st.columns([4.0, 1.8])
            t2_c1.subheader(f"Stuck Bills Aging Matrix ({len(stuck_df):,} Bills | ₹{stuck_df['Amount'].sum()/1e7:.2f} Cr)")
            age_cols = ["30+ Days (Critical)", "16-30 Days", "8-15 Days", "0-7 Days"]
            age_piv = pd.crosstab(stuck_df["Payment Group"], stuck_df["Aging Bucket"]).reindex(index=STUCK_BUCKETS, columns=age_cols, fill_value=0)
            age_amt = stuck_df.groupby("Payment Group")["Amount"].sum().reindex(STUCK_BUCKETS).fillna(0).astype(int)
            age_tbl = pd.DataFrame({
                "Payment Bucket": age_piv.index,
                "Total Stuck Bills": age_piv.sum(axis=1).values,
                "Stuck Amount (₹)": age_amt.values,
                "30+ Days (Critical)": age_piv["30+ Days (Critical)"].values,
                "16-30 Days": age_piv["16-30 Days"].values,
                "8-15 Days": age_piv["8-15 Days"].values,
                "0-7 Days": age_piv["0-7 Days"].values,
            })
            age_tbl_gt = add_grand_total_row(age_tbl)
            stuck_sorted = stuck_df.sort_values(["Days Pending", "Amount"], ascending=[False, False])
            def _t2_xl():
                return {
                    "Stuck_Aging_Matrix": (age_tbl_gt, f"Stuck Bills Aging Matrix ({filter_title})"),
                    "Stuck_Raw_Invoices": (add_invoice_grand_total(format_detailed_invoices_logical(stuck_sorted), stuck_sorted), f"Stuck Bills Detailed ({filter_title})"),
                }
            render_pay_excel_box(t2_c2, "Stuck Bills Excel", f"Stuck_Bills_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _t2_xl, "pay_t2", filter_sig)
            render_pay_html_table(age_tbl_gt, height=270, status_cols=["Payment Bucket"], fail_cols=["Total Stuck Bills", "30+ Days (Critical)", "16-30 Days", "8-15 Days"])

            st.markdown("---")
            st.subheader("Top Stuck Bills (Oldest & Highest Amount First)")
            stuck_disp = add_invoice_grand_total(format_detailed_invoices_logical(stuck_sorted.head(300)), stuck_sorted)
            render_pay_html_table(stuck_disp, height=tbl_h, status_cols=["Payment Bucket", "ERP Status", "Aging Bucket"], days_cols=["Days Pending"])

    # ------------------------------------------------------------------
    # TAB 3: DETAILED INVOICES
    # ------------------------------------------------------------------
    with tab3:
        t3_c1, t3_c2 = st.columns([4.0, 1.8])
        t3_c1.subheader(f"Detailed Invoice Explorer (Showing Top 400 of {tot_bills:,} Bills)")
        det_sorted = df_f.sort_values(["Days Pending", "Amount"], ascending=[False, False])
        render_pay_excel_box(
            t3_c2, "All Invoices Excel",
            f"Detailed_Invoices_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx",
            lambda: {"Detailed_Invoices": (add_invoice_grand_total(format_detailed_invoices_logical(det_sorted), det_sorted), f"Detailed Invoices ({filter_title})")},
            "pay_t3", filter_sig,
        )
        render_pay_html_table(add_invoice_grand_total(format_detailed_invoices_logical(det_sorted.head(400)), det_sorted), height=tbl_h, status_cols=["Payment Bucket", "ERP Status", "Aging Bucket"], days_cols=["Days Pending"])

    # ------------------------------------------------------------------
    # TAB 4: FULL EXCEL EXPORT
    # ------------------------------------------------------------------
    with tab4:
        st.subheader("Full Payment Excel Pack")
        st.caption(f"Includes Summary ({grp_mode}), Stuck Bills Aging Matrix, and All Filtered Invoices (all with GRAND TOTAL on Row 2) for: **{filter_title}**")
        def _full_pay_xl():
            return {
                "1_Summary": (pay_sum_gt, f"Payment {grp_mode} Summary ({filter_title})"),
                "2_Stuck_Aging": (age_tbl_gt if not stuck_df.empty else pd.DataFrame(), f"Stuck Bills Aging ({filter_title})"),
                "3_Detailed_Invoices": (add_invoice_grand_total(format_detailed_invoices_logical(det_sorted), det_sorted), f"All Filtered Invoices ({filter_title})"),
            }
        d1, _ = st.columns([1.8, 3.2])
        render_pay_excel_box(d1, "Full Payment Excel", f"Payment_Full_Report_{filter_tag}_{datetime.date.today():%d_%b_%Y}.xlsx", _full_pay_xl, "pay_full", (filter_sig, grp_mode), btn_type="primary")


if active_module == "NU":
    render_network_utilization_module()
else:
    render_payment_status_module()
