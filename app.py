import io
import os
import zipfile
import datetime
import lxml.etree as ET
import numpy as np
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="South Zone Contract Vehicle Review",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ------------------------------------------------------------------
# CRISP EXECUTIVE WHITE THEME + ATTRACTIVE TABLE STYLING
# ------------------------------------------------------------------
st.markdown(
    """
    <style>
    /* Force clean white executive theme */
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
    }
    [data-testid="stSidebar"] {
        background-color: #F8FAFC !important;
        border-right: 1px solid #E2E8F0 !important;
    }
    .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 1.5rem !important;
        max-width: 98% !important;
    }
    h1, h2, h3 {
        color: #1B365D !important;
        font-weight: 700 !important;
        letter-spacing: -0.01em;
    }
    /* Executive KPI Cards */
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
    /* Crisp dark labels everywhere */
    label, .stSelectbox label, .stTextInput label, .stToggle label, p {
        color: #1E293B !important;
        font-weight: 600 !important;
    }
    /* Clean Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        border-bottom: 2px solid #CBD5E1;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: #F1F5F9 !important;
        border: 1px solid #CBD5E1 !important;
        border-bottom: none !important;
        border-radius: 6px 6px 0 0 !important;
        padding: 8px 16px !important;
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
    return "Feeder"  # Feeder + CO-LOADER + OFD + PickUp grouped under Feeder filter


# ------------------------------------------------------------------
# COLOR HIGHLIGHTING HELPERS (RED = FAILURE, AMBER = WATCH, GREEN = GOOD)
# ------------------------------------------------------------------
def _style_util(val):
    try:
        v = float(val)
        if v < 35.0:
            return "background-color: #FECACA; color: #7F1D1D; font-weight: 700;"
        if v < 60.0:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700;"
        if v < 80.0:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 600;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 700;"
    except Exception:
        return ""


def _style_cpk(val):
    try:
        v = float(val)
        if v > 5.0:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700;"
        if v > 3.5:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 600;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 600;"
    except Exception:
        return ""


def _style_status(val):
    s = str(val or "").upper()
    if "CRITICAL" in s or "FAIL" in s or "LOW" in s:
        return "background-color: #FEE2E2; color: #991B1B; font-weight: 700;"
    if "WATCH" in s:
        return "background-color: #FEF3C7; color: #92400E; font-weight: 600;"
    if "GOOD" in s or "STAR" in s:
        return "background-color: #DCFCE7; color: #166534; font-weight: 700;"
    return ""


def _style_saving(val):
    try:
        v = float(val)
        if v >= 50000:
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700;"
        if v >= 20000:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 700;"
        return ""
    except Exception:
        return ""


def _style_fails(val):
    try:
        v = float(val)
        if v >= 20:
            return "background-color: #FECACA; color: #7F1D1D; font-weight: 700;"
        if v > 0:
            return "background-color: #FEF3C7; color: #92400E; font-weight: 700;"
        return "background-color: #DCFCE7; color: #166534; font-weight: 600;"
    except Exception:
        return ""


def style_table(df, util_cols=None, cpk_cols=None, status_cols=None, saving_cols=None, fail_cols=None, fmt_map=None):
    styler = df.style
    if util_cols:
        for c in util_cols:
            if c in df.columns:
                styler = styler.map(_style_util, subset=[c])
    if cpk_cols:
        for c in cpk_cols:
            if c in df.columns:
                styler = styler.map(_style_cpk, subset=[c])
    if status_cols:
        for c in status_cols:
            if c in df.columns:
                styler = styler.map(_style_status, subset=[c])
    if saving_cols:
        for c in saving_cols:
            if c in df.columns:
                styler = styler.map(_style_saving, subset=[c])
    if fail_cols:
        for c in fail_cols:
            if c in df.columns:
                styler = styler.map(_style_fails, subset=[c])
    if fmt_map:
        valid_fmt = {k: v for k, v in fmt_map.items() if k in df.columns}
        if valid_fmt:
            styler = styler.format(valid_fmt, na_rep="-")
    return styler


# ------------------------------------------------------------------
# FAST XML-BASED XLSX READER (FOR OPTIONAL NEW ZIP UPLOADS)
# ------------------------------------------------------------------
def fast_read_xlsx_sheet(file_source, sheet_name):
    with zipfile.ZipFile(file_source, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        rid = None
        for sh in wb_xml.findall(".//m:sheet", ns):
            if sh.attrib.get("name") == sheet_name:
                rid = sh.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                break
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
                for _, elem in ET.iterparse(
                    f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"
                ):
                    ts = elem.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
                    ss.append("".join(t.text or "" for t in ts))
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
            for _, elem in ET.iterparse(
                f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"
            ):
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

    vmap = (
        det_s.sort_values("_prio")
        .groupby(["Period", "VehicleNo"])["Type_Clean"]
        .agg(Primary_Type="first", All_Types=lambda s: ", ".join(sorted(set(s))))
        .reset_index()
    )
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


@st.cache_data(show_spinner=False)
def load_prebuilt_south_gz(div30_tuple):
    dly_s = pd.read_csv("south_daily.csv.gz", low_memory=False)
    mcd_s = pd.read_csv("south_mcd.csv.gz", low_memory=False)
    dly_s["LH_Group"] = dly_s["Primary_Type"].apply(map_lh_group)
    mcd_s["LH_Group"] = mcd_s["Final_Type"].apply(map_lh_group)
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
    return dly_s, mcd_s


@st.cache_data(show_spinner="Reading Uploaded ZIP File...")
def load_from_uploaded_zip(zip_bytes, div30_tuple):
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
    return process_south_datasets(dly_list, det_list, rl_list, list(div30_tuple))


# ------------------------------------------------------------------
# CACHED ANALYTICAL TABLE BUILDERS (FAILURES ALWAYS SORTED ON TOP!)
# ------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def build_daywise_vehicle_summary(dly_sub):
    valid = dly_sub[
        (~dly_sub["Missing_Contract"])
        & dly_sub["Primary_Type"].isin(DAYWISE_CATS)
        & dly_sub["ContractType"].str.upper().isin(["FIXED PER MONTH", "FIXED PER DAY"])
    ].copy()
    if valid.empty:
        return pd.DataFrame()

    dedup = valid.groupby(
        ["Period", "VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "Primary_Type", "ContractType", "Date"],
        dropna=False,
    ).agg(
        VendorName=("VendorName", "first"),
        Cap=("VehicleCapacity", "max"),
        Rate=("ContractCost", "max"),
        MCDWt=("MCDWt", "sum"),
        OFDWt=("OFDWt", "sum"),
        PickupWt=("PickupWt", "sum"),
        ColoaderWt=("ColoaderWt", "sum"),
        TotalWt=("TotalWt", "sum"),
        TotalCost=("Calc_Cost", "max"),
    ).reset_index()

    g = dedup.groupby(
        ["VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "Primary_Type", "ContractType"],
        dropna=False,
    ).agg(
        Vendor=("VendorName", "first"),
        Cap=("Cap", "median"),
        Rate=("Rate", "median"),
        Active_Days=("Date", "nunique"),
        Zero_Wt_Days=("TotalWt", lambda s: int((s <= 0).sum())),
        MCD_Wt=("MCDWt", "sum"),
        OFD_Wt=("OFDWt", "sum"),
        Pickup_Wt=("PickupWt", "sum"),
        Coloader_Wt=("ColoaderWt", "sum"),
        Total_Wt=("TotalWt", "sum"),
        Total_Cost=("TotalCost", "sum"),
    ).reset_index()

    g["Day_Cap"] = g["Cap"] * g["Active_Days"]
    g["Util_Pct"] = np.where(g["Day_Cap"] > 0, (g["Total_Wt"] / g["Day_Cap"] * 100.0).round(1), 0.0)
    g["CPK"] = np.where(g["Total_Wt"] > 0, (g["Total_Cost"] / g["Total_Wt"]).round(2), 0.0)
    g["Status"] = np.where(
        g["Util_Pct"] < 35.0, "CRITICAL (<35%)",
        np.where(g["Util_Pct"] < 60.0, "LOW (<60%)",
                 np.where(g["Util_Pct"] >= 80.0, "GOOD (>=80%)", "WATCH (60-80%)")),
    )
    # Failures strictly at the top (lowest Util % first, then highest Cost)
    return g.sort_values(["Util_Pct", "Total_Cost"], ascending=[True, False]).reset_index(drop=True)


@st.cache_data(show_spinner=False)
def build_rate_disparity_table(veh_day_df):
    if veh_day_df.empty:
        return pd.DataFrame()
    rows = []
    for (ro, br, mod, cap, ct), grp in veh_day_df.groupby(
        ["VendorRO", "VendorBranch", "VehicleModel", "Cap", "ContractType"]
    ):
        if len(grp) < 2:
            continue
        mn, mx = float(grp["Rate"].min()), float(grp["Rate"].max())
        gap_cut = 1000.0 if "Month" in str(ct) else 100.0
        if (mx - mn) >= gap_cut:
            above = grp[grp["Rate"] > mn]
            mult = 1.0 if "Month" in str(ct) else 26.0
            est_sav = float((above["Rate"] - mn).sum()) * mult
            costly_v = ", ".join(above.sort_values("Rate", ascending=False)["VehicleNo"].head(4).tolist())
            note = "Check ERP rate entry (very low min rate)" if ("Month" in str(ct) and mn < 15000) else f"Align {len(above)} costly vehicle(s) to Rs.{mn:,.0f}"
            rows.append({
                "RO": ro,
                "Branch": br,
                "Vehicle Model": mod,
                "Cap (kg)": int(round(cap)),
                "Contract Type": ct,
                "Total Vehs": len(grp),
                "Min Rate (Rs)": int(round(mn)),
                "Max Rate (Rs)": int(round(mx)),
                "Rate Gap (Rs)": int(round(mx - mn)),
                "Costly Count": len(above),
                "Costly Vehicles": costly_v,
                "Est Monthly Saving (Rs)": int(round(est_sav)),
                "Action Note": note,
            })
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values("Est Monthly Saving (Rs)", ascending=False).reset_index(drop=True)


@st.cache_data(show_spinner=False)
def build_tripwise_pair_table(mcd_sub):
    tw = mcd_sub[
        mcd_sub["Final_Type"].isin(["National LH", "Zonal LH"])
        | (mcd_sub["ContractType"].str.upper() == "FIXED PER TRIP")
    ].copy()
    if tw.empty:
        return pd.DataFrame()
    tw["Cap_Int"] = tw["Cap"].round(0).astype(int)
    g = tw.groupby(["Final_Type", "Route_Pair", "Direction", "Cap_Int", "Origin_RO", "Dest_RO"], dropna=False).agg(
        Trips=("Trips", "sum"),
        Carried_Wt=("Wt", "sum"),
        Total_Cost=("Cost", "sum"),
        Vendors=("VendorName", lambda s: ", ".join(sorted(set(x for x in s if x))[:3])),
    ).reset_index()
    g["Total_Cap"] = g["Trips"] * g["Cap_Int"]
    g["Util_Pct"] = np.where(g["Total_Cap"] > 0, (g["Carried_Wt"] / g["Total_Cap"] * 100.0).round(1), 0.0)
    g["CPK"] = np.where(g["Carried_Wt"] > 0, (g["Total_Cost"] / g["Carried_Wt"]).round(2), 0.0)
    g["Per_Trip_Cost"] = np.where(g["Trips"] > 0, (g["Total_Cost"] / g["Trips"]).round(0), 0.0)
    g["Status"] = np.where(
        g["Util_Pct"] < 60.0, "FAIL (<60%)",
        np.where(g["Util_Pct"] >= 80.0, "GOOD (>=80%)", "WATCH (60-80%)"),
    )
    # Failures strictly at the top (lowest Util % first, then highest Cost)
    return g.sort_values(["Util_Pct", "Total_Cost"], ascending=[True, False]).reset_index(drop=True)


def generate_easy_english_notes(dly_sub, veh_day, rdb_df, tw_df, handoff_df, period_label):
    tot_vehs = int(dly_sub["VehicleNo"].nunique())
    tot_vens = int(dly_sub["VendorName"].nunique())
    lines = [
        "SOUTH ZONE CONTRACT VEHICLE REVIEW - MEETING NOTES",
        f"Period Covered : {period_label}",
        "ROs Covered    : BLRRO, CHIRO, COKRO, HYDRO",
        f"Prepared On    : {datetime.datetime.now().strftime('%d-%b-%Y %I:%M %p')}",
        "=" * 72,
        "",
        "1. FLEET COUNT OVERVIEW",
        f"   - Total Unique Vehicles : {tot_vehs}",
        f"   - Total Unique Vendors  : {tot_vens}",
    ]
    for ro in SOUTH_ROS:
        sub = dly_sub[dly_sub["VendorRO"] == ro]
        if not sub.empty:
            lines.append(f"   - {ro}: {sub['VehicleNo'].nunique()} vehicles | {sub['VendorName'].nunique()} vendors")

    lines += ["", "2. DAY-WISE UTILIZATION & CPK (FIXED PER MONTH / DAY VEHICLES)"]
    if not veh_day.empty:
        tot_wt, tot_cap, tot_cost = veh_day["Total_Wt"].sum(), veh_day["Day_Cap"].sum(), veh_day["Total_Cost"].sum()
        u_pct = (tot_wt / tot_cap * 100.0) if tot_cap > 0 else 0.0
        cpk = (tot_cost / tot_wt) if tot_wt > 0 else 0.0
        fails = int((veh_day["Util_Pct"] < 60.0).sum())
        crits = int((veh_day["Util_Pct"] < 35.0).sum())
        hi_cpk = int((veh_day["CPK"] > 5.0).sum())
        lines.append(f"   - Overall Util: {u_pct:.1f}% | Overall CPK: Rs.{cpk:.2f}/kg | Total Spend: Rs.{tot_cost/1e5:.2f} Lakh")
        lines.append(f"   - Vehicles Below 60% Util: {fails} (Critical <35%: {crits}) | CPK > Rs.5/kg: {hi_cpk}")

    lines += ["", "3. SAME-BRANCH RATE DIFFERENCES"]
    if not rdb_df.empty:
        tot_sav = int(rdb_df["Est Monthly Saving (Rs)"].sum())
        lines.append(f"   - {len(rdb_df)} flagged branches | Monthly Saving Scope: Rs.{tot_sav:,} (Rs.{tot_sav/1e5:.2f} Lakh/month)")
        for _, r in rdb_df.head(5).iterrows():
            lines.append(
                f"     * {r['RO']} - {r['Branch']} | {r['Vehicle Model']} ({r['Cap (kg)']} kg): "
                f"Rs.{r['Min Rate (Rs)']:,} to Rs.{r['Max Rate (Rs)']:,} (Saving Rs.{r['Est Monthly Saving (Rs)']:,}/mo)"
            )
    else:
        lines.append("   - No same-branch rate differences in current filter.")

    lines += ["", "4. MISSING ERP CONTRACTS (HANDOFFS)"]
    if not handoff_df.empty:
        lines.append(f"   - {handoff_df['VehicleNo'].nunique()} vehicle(s) ({len(handoff_df)} days) have blank ERP ContractType/Cap/Rate.")
    else:
        lines.append("   - Zero missing ERP contracts in current filter.")
    return "\n".join(lines)


def build_excel_export(dly_sub, veh_day, rdb_df, tw_df, handoff_df, notes_text):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        wb = writer.book
        f_hdr = wb.add_format({"bold": True, "bg_color": "#1B365D", "font_color": "#FFFFFF", "border": 1})
        f_txt = wb.add_format({"border": 1})
        ws_n = wb.add_worksheet("0_Meeting_Notes")
        ws_n.set_column(0, 0, 110)
        for i, line in enumerate(notes_text.split("\n")):
            ws_n.write(i, 0, line, f_hdr if i == 0 else f_txt)

        mod_piv = dly_sub.pivot_table(index="VehicleModel", columns="VendorRO", values="VehicleNo", aggfunc="nunique", fill_value=0)
        mod_piv["Total_Vehicles"] = dly_sub.groupby("VehicleModel")["VehicleNo"].nunique()
        mod_piv = mod_piv.sort_values("Total_Vehicles", ascending=False).reset_index()
        mod_piv.to_excel(writer, sheet_name="1_Fleet_Model_Counts", index=False)
        if not rdb_df.empty:
            rdb_df.to_excel(writer, sheet_name="2_Rate_Disparity", index=False)
        if not veh_day.empty:
            veh_day.to_excel(writer, sheet_name="3_Daywise_Vehicles", index=False)
        if not tw_df.empty:
            tw_df.to_excel(writer, sheet_name="4_Tripwise_Routes", index=False)
        if not handoff_df.empty:
            handoff_df.to_excel(writer, sheet_name="5_Missing_Contracts", index=False)
        dly_sub.to_excel(writer, sheet_name="6_Raw_Daily_Data", index=False)
    return buf.getvalue()


# ------------------------------------------------------------------
# SIDEBAR (ONLY FOR OPTIONAL DATA UPLOAD / 30-DAY OVERRIDE)
# ------------------------------------------------------------------
with st.sidebar:
    st.header("Data Settings")
    has_prebuilt = os.path.exists("south_daily.csv.gz") and os.path.exists("south_mcd.csv.gz")
    opts = ["Pre-Loaded South Data (Instant)", "Upload New Monthly Util.zip"] if has_prebuilt else ["Upload New Monthly Util.zip"]
    src_mode = st.radio("Data Source:", opts, index=0)
    div30_input = st.text_input("30-Day Divisor Vehicles (optional):", value="")
    div30_tuple = tuple(sorted({x.strip().upper() for x in div30_input.split(",") if x.strip()}))

    dly_s, mcd_s = pd.DataFrame(), pd.DataFrame()
    if src_mode == "Pre-Loaded South Data (Instant)":
        dly_s, mcd_s = load_prebuilt_south_gz(div30_tuple)
    else:
        up_zip = st.file_uploader("Upload Monthly Util.zip", type=["zip"])
        if up_zip is not None:
            dly_s, mcd_s = load_from_uploaded_zip(up_zip.getvalue(), div30_tuple)

if dly_s.empty:
    st.info("Upload Monthly Util.zip from the left sidebar to load data.")
    st.stop()

# ------------------------------------------------------------------
# HEADER + FULL SCREEN TOGGLE
# ------------------------------------------------------------------
h_c1, h_c2 = st.columns([5.2, 1.0])
h_c1.title("South Zone Contract Vehicle Review")
full_screen = h_c2.toggle("Full-Screen Tables", value=False)
tbl_h = 620 if full_screen else 390

# ------------------------------------------------------------------
# TOP CASCADING FILTER BAR (PERIOD, RO, BRANCH, LH-WISE, VEHICLE TYPE, SEARCH)
# ------------------------------------------------------------------
f_c1, f_c2, f_c3, f_c4, f_c5, f_c6 = st.columns([1.25, 1.0, 1.35, 1.05, 1.2, 1.15])

periods = ["Both Months (Combined)"] + sorted(dly_s["Period"].unique().tolist())
sel_period = f_c1.selectbox("Period", periods, index=len(periods) - 1)

ro_opts = ["ALL SOUTH"] + SOUTH_ROS
sel_ro = f_c2.selectbox("RO", ro_opts, index=0)

# Cascading Branch options
_tmp_b = dly_s if sel_ro == "ALL SOUTH" else dly_s[dly_s["VendorRO"] == sel_ro]
br_opts = ["ALL BRANCHES"] + sorted(_tmp_b["VendorBranch"].dropna().unique().tolist())
sel_branch = f_c3.selectbox("Branch", br_opts, index=0)

lh_opts = ["ALL", "National", "Zonal", "Regional", "Feeder"]
sel_lh = f_c4.selectbox("LH Wise", lh_opts, index=0, help="Feeder includes Feeder, CO-LOADER, OFD, and PickUp")

# Cascading Vehicle Model / Type options
_tmp_m = _tmp_b if sel_branch == "ALL BRANCHES" else _tmp_b[_tmp_b["VendorBranch"] == sel_branch]
mod_opts = ["ALL MODELS"] + sorted(_tmp_m["VehicleModel"].dropna().unique().tolist())
sel_model = f_c5.selectbox("Vehicle Type / Model", mod_opts, index=0)

q_search = f_c6.text_input("Search", placeholder="Vehicle / Vendor / Route").strip().upper()

# Apply Top Filters
dly_f = dly_s.copy()
mcd_f = mcd_s.copy()
if sel_period != "Both Months (Combined)":
    dly_f = dly_f[dly_f["Period"] == sel_period]
    mcd_f = mcd_f[mcd_f["Period"] == sel_period]
if sel_ro != "ALL SOUTH":
    dly_f = dly_f[dly_f["VendorRO"] == sel_ro]
    mcd_f = mcd_f[(mcd_f["Origin_RO"] == sel_ro) | (mcd_f["Dest_RO"] == sel_ro) | (mcd_f["VendorRO"] == sel_ro)]
if sel_branch != "ALL BRANCHES":
    dly_f = dly_f[dly_f["VendorBranch"] == sel_branch]
    br_code = sel_branch.split("-")[0].strip()
    mcd_f = mcd_f[(mcd_f["Origin"] == br_code) | (mcd_f["Dest"] == br_code) | (mcd_f["VendorBranch"] == sel_branch)]
if sel_lh != "ALL":
    dly_f = dly_f[dly_f["LH_Group"] == sel_lh]
    mcd_f = mcd_f[mcd_f["LH_Group"] == sel_lh]
if sel_model != "ALL MODELS":
    dly_f = dly_f[dly_f["VehicleModel"] == sel_model]
    kept_v = set(dly_f["VehicleNo"].unique())
    mcd_f = mcd_f[mcd_f["VehicleNo"].isin(kept_v)]
if q_search:
    dly_f = dly_f[
        dly_f["VehicleNo"].str.contains(q_search, na=False)
        | dly_f["VendorName"].str.contains(q_search, na=False)
        | dly_f["VendorBranch"].str.contains(q_search, na=False)
    ]
    mcd_f = mcd_f[
        mcd_f["VehicleNo"].str.contains(q_search, na=False)
        | mcd_f["VendorName"].str.contains(q_search, na=False)
        | mcd_f["Final_Route"].str.contains(q_search, na=False)
    ]

# Compute Cached Tables
veh_day = build_daywise_vehicle_summary(dly_f)
rdb_df = build_rate_disparity_table(veh_day)
tw_df = build_tripwise_pair_table(mcd_f)
handoff_df = dly_f[dly_f["Missing_Contract"]].sort_values("TotalWt", ascending=False).copy()

# Top Executive KPI Strip (No hardcoded TATA ACE!)
k1, k2, k3, k4, k5, k6 = st.columns(6)
tot_v = int(dly_f["VehicleNo"].nunique())
tot_ven = int(dly_f["VendorName"].nunique())
fail_v = int((veh_day["Util_Pct"] < 60.0).sum()) if not veh_day.empty else 0
d_util = (veh_day["Total_Wt"].sum() / veh_day["Day_Cap"].sum() * 100.0) if (not veh_day.empty and veh_day["Day_Cap"].sum() > 0) else 0.0
d_cpk = (veh_day["Total_Cost"].sum() / veh_day["Total_Wt"].sum()) if (not veh_day.empty and veh_day["Total_Wt"].sum() > 0) else 0.0
sav_tot = int(rdb_df["Est Monthly Saving (Rs)"].sum()) if not rdb_df.empty else 0

k1.metric("Unique Vehicles", f"{tot_v:,}")
k2.metric("Unique Vendors", f"{tot_ven:,}")
k3.metric("Failed Vehs (<60%)", f"{fail_v:,}")
k4.metric("Day-wise Util %", f"{d_util:.1f}%")
k5.metric("Day-wise CPK", f"₹{d_cpk:.2f}/kg")
k6.metric("Rate Gap Saving", f"₹{sav_tot/1e5:.2f} L/mo")

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "1. Fleet & Model Counts",
    "2. Low Util & High CPK",
    "3. Same-Branch Rate Gaps",
    "4. Trip-wise Linehaul",
    "5. Missing ERP Contracts",
    "6. Meeting Notes & Downloads",
])

# ------------------------------------------------------------------
# TAB 1: FLEET & MODEL COUNTS (FAILURES ON TOP + HIGHLIGHTED)
# ------------------------------------------------------------------
with tab1:
    st.subheader("RO-wise Summary (Sorted Worst Utilization First)")
    ro_cnt = dly_f.groupby("VendorRO").agg(
        Unique_Vehicles=("VehicleNo", "nunique"),
        Unique_Vendors=("VendorName", "nunique"),
        Active_Veh_Days=("Date", "count"),
        Total_Wt_MT=("TotalWt", lambda s: round(s.sum() / 1000.0, 1)),
        Total_Cost_Rs=("Calc_Cost", lambda s: round(s.sum(), 0)),
    ).reset_index()
    if not veh_day.empty:
        ro_u = veh_day.groupby("VendorRO").agg(
            Day_Wt=("Total_Wt", "sum"),
            Day_Cap=("Day_Cap", "sum"),
            Day_Cost=("Total_Cost", "sum"),
            Fail_Vehs=("Util_Pct", lambda s: int((s < 60.0).sum())),
        ).reset_index()
        ro_u["Util_Pct"] = np.where(ro_u["Day_Cap"] > 0, (ro_u["Day_Wt"] / ro_u["Day_Cap"] * 100.0).round(1), 0.0)
        ro_u["CPK"] = np.where(ro_u["Day_Wt"] > 0, (ro_u["Day_Cost"] / ro_u["Day_Wt"]).round(2), 0.0)
        ro_cnt = ro_cnt.merge(ro_u[["VendorRO", "Fail_Vehs", "Util_Pct", "CPK"]], on="VendorRO", how="left")
        ro_cnt = ro_cnt.sort_values("Util_Pct", ascending=True).reset_index(drop=True)

    st_ro = style_table(
        ro_cnt,
        util_cols=["Util_Pct"],
        cpk_cols=["CPK"],
        fail_cols=["Fail_Vehs"],
        fmt_map={"Total_Cost_Rs": "₹{:,.0f}", "Util_Pct": "{:.1f}%", "CPK": "₹{:.2f}", "Total_Wt_MT": "{:,.1f}"},
    )
    ev_ro = st.dataframe(st_ro, width="stretch", hide_index=True, on_select="rerun", selection_mode="single-row")
    if ev_ro and ev_ro.selection.rows:
        picked_ro = ro_cnt.iloc[ev_ro.selection.rows[0]]["VendorRO"]
        st.info(f"Raw Vehicle List — {picked_ro}")
        raw_ro = dly_f[dly_f["VendorRO"] == picked_ro].groupby(
            ["VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "VendorName", "Primary_Type", "ContractType"], dropna=False
        ).agg(Days=("Date", "nunique"), Cap=("VehicleCapacity", "median"), Rate=("ContractCost", "median"), Total_Wt=("TotalWt", "sum"), Total_Cost=("Calc_Cost", "sum")).reset_index()
        st.dataframe(raw_ro, width="stretch", hide_index=True, height=tbl_h)

    st.markdown("---")
    st.subheader("Vehicle Model-wise Count (All Models Across South ROs)")
    mod_piv = dly_f.pivot_table(index="VehicleModel", columns="VendorRO", values="VehicleNo", aggfunc="nunique", fill_value=0)
    mod_piv["Total_Vehicles"] = dly_f.groupby("VehicleModel")["VehicleNo"].nunique()
    mod_piv["Unique_Vendors"] = dly_f.groupby("VehicleModel")["VendorName"].nunique()
    if not veh_day.empty:
        mu = veh_day.groupby("VehicleModel").agg(W=("Total_Wt", "sum"), C=("Day_Cap", "sum"), Cost=("Total_Cost", "sum"), Fails=("Util_Pct", lambda s: int((s < 60.0).sum())))
        mod_piv["Fail_Vehs"] = mu["Fails"].reindex(mod_piv.index).fillna(0).astype(int)
        mod_piv["Util_Pct"] = np.where(mu["C"].reindex(mod_piv.index).fillna(0) > 0, (mu["W"].reindex(mod_piv.index).fillna(0) / mu["C"].reindex(mod_piv.index).fillna(1) * 100.0).round(1), 0.0)
        mod_piv["CPK"] = np.where(mu["W"].reindex(mod_piv.index).fillna(0) > 0, (mu["Cost"].reindex(mod_piv.index).fillna(0) / mu["W"].reindex(mod_piv.index).fillna(1)).round(2), 0.0)
        mod_piv = mod_piv.sort_values(["Fail_Vehs", "Total_Vehicles"], ascending=[False, False]).reset_index()
    else:
        mod_piv = mod_piv.sort_values("Total_Vehicles", ascending=False).reset_index()

    st_mod = style_table(mod_piv, util_cols=["Util_Pct"], cpk_cols=["CPK"], fail_cols=["Fail_Vehs"], fmt_map={"Util_Pct": "{:.1f}%", "CPK": "₹{:.2f}"})
    ev_mod = st.dataframe(st_mod, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row")
    if ev_mod and ev_mod.selection.rows:
        picked_mod = mod_piv.iloc[ev_mod.selection.rows[0]]["VehicleModel"]
        st.info(f"Raw Daily Data — {picked_mod}")
        sub_m = dly_f[dly_f["VehicleModel"] == picked_mod]
        st.dataframe(
            sub_m[["Period", "Date", "VendorRO", "VendorBranch", "VehicleNo", "VendorName", "Primary_Type", "VehicleCapacity", "ContractType", "ContractCost", "TotalWt", "Calc_Cost", "Day_Util_Pct", "Day_CPK"]],
            width="stretch", hide_index=True, height=tbl_h,
        )

# ------------------------------------------------------------------
# TAB 2: LOW / ZERO UTILIZATION & HIGH CPK (FAILURES ON TOP)
# ------------------------------------------------------------------
with tab2:
    st.subheader("Day-wise Vehicle Utilization & CPK (Failures Sorted on Top)")
    f1, f2 = st.columns(2)
    status_pick = f1.selectbox("Filter by Status:", ["ALL", "CRITICAL (<35%)", "LOW (<60%)", "WATCH (60-80%)", "GOOD (>=80%)"])
    cpk_only = f2.checkbox("Show only High CPK (> ₹5/kg)", value=False)

    vd_show = veh_day.copy()
    if status_pick != "ALL":
        vd_show = vd_show[vd_show["Status"] == status_pick]
    if cpk_only:
        vd_show = vd_show[vd_show["CPK"] > 5.0]

    st_vd = style_table(
        vd_show,
        util_cols=["Util_Pct"],
        cpk_cols=["CPK"],
        fail_cols=["Fail_Vehs"],
        status_cols=["Status"],
        fmt_map={"Rate": "₹{:,.0f}", "Total_Cost": "₹{:,.0f}", "Util_Pct": "{:.1f}%", "CPK": "₹{:.2f}", "Total_Wt": "{:,.0f}", "Day_Cap": "{:,.0f}"},
    )
    ev_vd = st.dataframe(st_vd, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row")
    if ev_vd and ev_vd.selection.rows:
        picked_v = vd_show.iloc[ev_vd.selection.rows[0]]["VehicleNo"]
        st.info(f"Day-by-Day Raw Data — {picked_v}")
        raw_v = dly_f[dly_f["VehicleNo"] == picked_v][
            ["Period", "Date", "VendorRO", "VendorBranch", "VehicleModel", "Primary_Type", "ContractType", "ContractCost", "VehicleCapacity", "MCDWt", "OFDWt", "PickupWt", "ColoaderWt", "TotalWt", "Calc_Cost", "Day_Util_Pct", "Day_CPK"]
        ]
        st.dataframe(raw_v, width="stretch", hide_index=True, height=340)

# ------------------------------------------------------------------
# TAB 3: SAME-BRANCH RATE DISPARITY (HIGHEST SAVING ON TOP)
# ------------------------------------------------------------------
with tab3:
    st.subheader("Same-Branch Rate Gaps (Highest Monthly Saving on Top)")
    if rdb_df.empty:
        st.success("No same-branch rate differences found in current filter.")
    else:
        st_r = style_table(
            rdb_df,
            saving_cols=["Est Monthly Saving (Rs)", "Rate Gap (Rs)"],
            fmt_map={"Min Rate (Rs)": "₹{:,.0f}", "Max Rate (Rs)": "₹{:,.0f}", "Rate Gap (Rs)": "₹{:,.0f}", "Est Monthly Saving (Rs)": "₹{:,.0f}"},
        )
        ev_r = st.dataframe(st_r, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row")
        if ev_r and ev_r.selection.rows:
            row_r = rdb_df.iloc[ev_r.selection.rows[0]]
            st.info(f"All Vehicles in {row_r['Branch']} | {row_r['Vehicle Model']} ({row_r['Cap (kg)']} kg, {row_r['Contract Type']})")
            sub_r = veh_day[
                (veh_day["VendorRO"] == row_r["RO"])
                & (veh_day["VendorBranch"] == row_r["Branch"])
                & (veh_day["VehicleModel"] == row_r["Vehicle Model"])
                & (veh_day["Cap"].round(0).astype(int) == row_r["Cap (kg)"])
                & (veh_day["ContractType"] == row_r["Contract Type"])
            ].sort_values("Rate", ascending=False)
            st.dataframe(sub_r, width="stretch", hide_index=True)

# ------------------------------------------------------------------
# TAB 4: TRIP-WISE LINEHAUL (FAILURES ON TOP)
# ------------------------------------------------------------------
with tab4:
    st.subheader("Trip-wise Linehaul Performance (Failures Sorted on Top)")
    if tw_df.empty:
        st.info("No trip-wise linehaul records in current filter.")
    else:
        st_tw = style_table(
            tw_df,
            util_cols=["Util_Pct"],
            cpk_cols=["CPK"],
            status_cols=["Status"],
            fmt_map={"Total_Cost": "₹{:,.0f}", "Per_Trip_Cost": "₹{:,.0f}", "Util_Pct": "{:.1f}%", "CPK": "₹{:.2f}", "Carried_Wt": "{:,.0f}", "Total_Cap": "{:,.0f}"},
        )
        ev_tw = st.dataframe(st_tw, width="stretch", hide_index=True, height=tbl_h, on_select="rerun", selection_mode="single-row")
        if ev_tw and ev_tw.selection.rows:
            r_tw = tw_df.iloc[ev_tw.selection.rows[0]]
            st.info(f"Raw MCD Trips — {r_tw['Direction']} ({r_tw['Cap_Int']} kg)")
            sub_tw = mcd_f[
                (mcd_f["Direction"] == r_tw["Direction"])
                & (mcd_f["Cap"].round(0).astype(int) == r_tw["Cap_Int"])
                & (mcd_f["Final_Type"] == r_tw["Final_Type"])
            ][["Period", "Date", "RefNumber", "VehicleNo", "VendorName", "Final_Route", "Cap", "Wt", "Cost", "Trip_Util_Pct", "Trip_CPK", "ContractType"]]
            st.dataframe(sub_tw, width="stretch", hide_index=True, height=340)

# ------------------------------------------------------------------
# TAB 5: MISSING ERP CONTRACTS (HIGHEST WEIGHT ON TOP)
# ------------------------------------------------------------------
with tab5:
    st.subheader("Missing / Blank ERP Contracts (Excluded from Main Averages)")
    if handoff_df.empty:
        st.success("Zero missing ERP contracts in active filter!")
    else:
        st.warning(f"{handoff_df['VehicleNo'].nunique()} vehicle(s) across {len(handoff_df)} day(s) have blank ContractType, Capacity, or Rate in ERP.")
        st.dataframe(
            handoff_df[["Period", "Date", "VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "VendorName", "Primary_Type", "VehicleCapacity", "ContractType", "ContractCost", "TotalWt"]],
            width="stretch", hide_index=True, height=tbl_h,
        )

# ------------------------------------------------------------------
# TAB 6: MEETING NOTES & ON-DEMAND DOWNLOADS (NEVER SLOWS DOWN CLICKS!)
# ------------------------------------------------------------------
with tab6:
    st.subheader("Meeting Summary & Action Notes")
    notes_text = generate_easy_english_notes(dly_f, veh_day, rdb_df, tw_df, handoff_df, sel_period)
    st.text_area("Meeting Notes (Easy Professional English):", value=notes_text, height=380)
    c_dl1, c_dl2 = st.columns(2)
    c_dl1.download_button(
        "Download Meeting Notes (.txt)",
        data=notes_text.encode("utf-8"),
        file_name=f"South_Zone_Meeting_Notes_{datetime.date.today():%d_%b_%Y}.txt",
        mime="text/plain",
        width="stretch",
    )
    if c_dl2.button("Prepare Filtered Excel Report (.xlsx)", type="primary", width="stretch"):
        st.session_state["_xl_bytes"] = build_excel_export(dly_f, veh_day, rdb_df, tw_df, handoff_df, notes_text)
    if "_xl_bytes" in st.session_state:
        st.download_button(
            "Download Ready Excel Report (.xlsx)",
            data=st.session_state["_xl_bytes"],
            file_name=f"South_Zone_Report_{datetime.date.today():%d_%b_%Y}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
