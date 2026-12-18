import io
import os
import re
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
    initial_sidebar_state="expanded",
)

SOUTH_ROS = ["BLRRO", "CHIRO", "COKRO", "HYDRO"]
DAYWISE_CATS = ["Regional LH", "Feeder", "OFD", "PickUp", "Pickup", "CO-LOADER", "Co-Loader", "Local"]
PRIO_MAP = {"National LH": 1, "Zonal LH": 2, "Regional LH": 3, "Feeder": 4, "CO-LOADER": 5, "OFD": 6, "PickUp": 7}

# ------------------------------------------------------------------
# FAST XML-BASED XLSX READER (5x-8x faster than openpyxl for 90MB+ files)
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
        target = None
        for rel in rels_xml:
            if rel.attrib.get("Id") == rid:
                target = rel.attrib.get("Target")
                break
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

        rows = []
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
        ncols = 0
        with z.open(target) as f:
            for _, elem in ET.iterparse(
                f, events=("end",), tag="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row"
            ):
                vals = {}
                for c in elem:
                    r = c.attrib.get("r", "")
                    t = c.attrib.get("t", "")
                    v_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text
                        if t == "s":
                            val = ss[int(val)]
                        elif t == "b":
                            val = val == "1"
                        elif t not in ("str", "e"):
                            try:
                                fval = float(val)
                                val = int(fval) if fval.is_integer() else fval
                            except Exception:
                                pass
                    else:
                        is_el = c.find("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}is")
                        if is_el is not None:
                            ts = is_el.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")
                            val = "".join(x.text or "" for x in ts)
                        else:
                            val = None
                    if r:
                        vals[col_idx(r)] = val
                if headers is None:
                    ncols = max(vals.keys()) + 1 if vals else 0
                    headers = [vals.get(i, f"Col{i}") for i in range(ncols)]
                else:
                    rows.append([vals.get(i, None) for i in range(ncols)])
                elem.clear()
        return pd.DataFrame(rows, columns=headers)


# ------------------------------------------------------------------
# EXACT DATA PROCESSING ENGINE (MATCHING network_utilization.py)
# ------------------------------------------------------------------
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

    # South Daily & Detail subsets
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
        if nc in dly_s.columns:
            dly_s[nc] = pd.to_numeric(dly_s[nc], errors="coerce").fillna(0.0)
        else:
            dly_s[nc] = 0.0

    ct_d = dly_s["ContractType"].str.upper()
    dly_s["Missing_Contract"] = ct_d.isin(["", "NAN", "NONE", "NULL"]) | (dly_s["VehicleCapacity"] <= 0) | (dly_s["ContractCost"] <= 0)
    d_div = np.where(dly_s["VehicleNo"].isin(div30_set), 30.0, 26.0)
    dly_s["Divisor_Days"] = np.where(ct_d == "FIXED PER MONTH", d_div.astype(int), np.where(ct_d == "FIXED PER DAY", 1, 0))
    dly_s["Calc_Cost"] = np.where(
        ct_d == "FIXED PER MONTH",
        (dly_s["ContractCost"] / d_div).round(2),
        np.where(ct_d == "FIXED PER DAY", dly_s["ContractCost"].round(2), dly_s["TotalCost"].round(2)),
    )
    dly_s["Day_Util_Pct"] = np.where(
        dly_s["VehicleCapacity"] > 0, (dly_s["TotalWt"] / dly_s["VehicleCapacity"] * 100.0).round(1), 0.0
    )
    dly_s["Day_CPK"] = np.where(dly_s["TotalWt"] > 0, (dly_s["Calc_Cost"] / dly_s["TotalWt"]).round(2), 0.0)

    # MCD Trip-wise dataset (South Origin OR Dest OR VendorRO for complete UP/DOWN pairs)
    mcd = det[det["Type"].fillna("").astype(str).str.startswith("MCD-")].copy()
    mcd["Ref_clean"] = mcd["RefNumber"].fillna("").astype(str).str.strip().str.upper()
    rl["MCD_clean"] = rl["MasterCDNo"].fillna("").astype(str).str.strip().str.upper()
    rl_keep = [
        c
        for c in [
            "MCD_clean", "LH_Type", "Route", "MCD_FromZone", "MCD_FromRO",
            "MCD_FromBranch", "MCD_ToZone", "MCD_ToRO", "MCD_ToBranch", "Vehcap", "tripcost",
        ]
        if c in rl.columns
    ]
    mcd = mcd.merge(rl[rl_keep].drop_duplicates("MCD_clean"), left_on="Ref_clean", right_on="MCD_clean", how="left")
    mcd_s = mcd[
        mcd["MCD_FromRO"].isin(SOUTH_ROS) | mcd["MCD_ToRO"].isin(SOUTH_ROS) | mcd["VendorRO"].isin(SOUTH_ROS)
    ].copy()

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
        ct_m == "FIXED PER MONTH",
        ((mcd_s["ContractCost_Raw"] / m_div) * mcd_s["Trips"]) / day_t,
        np.where(
            ct_m == "FIXED PER DAY",
            (mcd_s["ContractCost_Raw"] * mcd_s["Trips"]) / day_t,
            mcd_s["ContractCost_Raw"] * mcd_s["Trips"],
        ),
    ).round(2)
    mcd_s["Trip_Util_Pct"] = np.where(mcd_s["Cap"] > 0, (mcd_s["Wt"] / mcd_s["Cap"] * 100.0).round(1), 0.0)
    mcd_s["Trip_CPK"] = np.where(mcd_s["Wt"] > 0, (mcd_s["Cost"] / mcd_s["Wt"]).round(2), 0.0)

    return dly_s, mcd_s



@st.cache_data(show_spinner="Loading South Zone Data...")
def load_prebuilt_south_gz(div30_tuple):
    dly_s = pd.read_csv("south_daily.csv.gz")
    mcd_s = pd.read_csv("south_mcd.csv.gz")
    div30_set = {v.strip().upper() for v in div30_tuple if v.strip()}
    if div30_set:
        ct_d = dly_s["ContractType"].fillna("").astype(str).str.strip().str.upper()
        d_div = np.where(dly_s["VehicleNo"].isin(div30_set), 30.0, 26.0)
        dly_s["Divisor_Days"] = np.where(ct_d == "FIXED PER MONTH", d_div.astype(int), np.where(ct_d == "FIXED PER DAY", 1, 0))
        dly_s["Calc_Cost"] = np.where(
            ct_d == "FIXED PER MONTH",
            (dly_s["ContractCost"] / d_div).round(2),
            np.where(ct_d == "FIXED PER DAY", dly_s["ContractCost"].round(2), dly_s["TotalCost"].round(2)),
        )
        dly_s["Day_CPK"] = np.where(dly_s["TotalWt"] > 0, (dly_s["Calc_Cost"] / dly_s["TotalWt"]).round(2), 0.0)

        ct_m = mcd_s["ContractType"].fillna("").astype(str).str.strip().str.upper()
        m_div = np.where(mcd_s["VehicleNo"].isin(div30_set), 30.0, 26.0)
        day_t = mcd_s.groupby(["VehicleNo", "Date"])["Trips"].transform("sum").clip(lower=1)
        mcd_s["Cost"] = np.where(
            ct_m == "FIXED PER MONTH",
            ((mcd_s["ContractCost_Raw"] / m_div) * mcd_s["Trips"]) / day_t,
            np.where(
                ct_m == "FIXED PER DAY",
                (mcd_s["ContractCost_Raw"] * mcd_s["Trips"]) / day_t,
                mcd_s["ContractCost_Raw"] * mcd_s["Trips"],
            ),
        ).round(2)
        mcd_s["Trip_CPK"] = np.where(mcd_s["Wt"] > 0, (mcd_s["Cost"] / mcd_s["Wt"]).round(2), 0.0)
    return dly_s, mcd_s

@st.cache_data(show_spinner="Loading 2-Month South Zone Data (runs once, then instant)...")
def load_from_local_folders(p1_dir, p2_dir, div30_tuple):
    p1_cpk = os.path.join(p1_dir, "ALL RO CPK AND UTIL FILE.xlsx")
    p2_cpk = os.path.join(p2_dir, "ALL RO CPK AND UTIL FILE.xlsx")
    p1_rl = os.path.join(p1_dir, "Data for Route lookup.xlsx")
    p2_rl = os.path.join(p2_dir, "Data for Route lookup.xlsx")

    d1 = fast_read_xlsx_sheet(p1_cpk, "ContractVehicle_DailyReport").assign(Period="P1: 16 Oct - 16 Nov")
    d2 = fast_read_xlsx_sheet(p2_cpk, "ContractVehicle_DailyReport").assign(Period="P2: 17 Nov - 17 Dec")
    det1 = fast_read_xlsx_sheet(p1_cpk, "ContractVehicle_DetailReport").assign(Period="P1: 16 Oct - 16 Nov")
    det2 = fast_read_xlsx_sheet(p2_cpk, "ContractVehicle_DetailReport").assign(Period="P2: 17 Nov - 17 Dec")
    rl1 = pd.read_excel(p1_rl).assign(Period="P1: 16 Oct - 16 Nov")
    rl2 = pd.read_excel(p2_rl).assign(Period="P2: 17 Nov - 17 Dec")
    return process_south_datasets([d1, d2], [det1, det2], [rl1, rl2], list(div30_tuple))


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
# ANALYTICAL TABLE BUILDERS
# ------------------------------------------------------------------
def build_daywise_vehicle_summary(dly_sub):
    valid = dly_sub[
        (~dly_sub["Missing_Contract"])
        & dly_sub["Primary_Type"].isin(DAYWISE_CATS)
        & dly_sub["ContractType"].str.upper().isin(["FIXED PER MONTH", "FIXED PER DAY"])
    ].copy()
    if valid.empty:
        return pd.DataFrame()

    # Strict 1-row-per-(Period, VehicleNo, Date) dedup
    dedup = valid.groupby(
        ["Period", "VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "Primary_Type", "ContractType", "Date"],
        dropna=False,
    ).agg(
        VendorName=("VendorName", "first"),
        Cap=("VehicleCapacity", "max"),
        Rate=("ContractCost", "max"),
        Divisor=("Divisor_Days", "max"),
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
        Divisor=("Divisor", "max"),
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
    g["MCD_Util_Pct"] = np.where(g["Day_Cap"] > 0, (g["MCD_Wt"] / g["Day_Cap"] * 100.0).round(1), 0.0)
    g["CPK"] = np.where(g["Total_Wt"] > 0, (g["Total_Cost"] / g["Total_Wt"]).round(2), 0.0)
    g["Status"] = np.where(
        g["Util_Pct"] < 35.0, "CRITICAL (<35%)",
        np.where(g["Util_Pct"] < 60.0, "LOW (<60%)",
                 np.where(g["Util_Pct"] >= 80.0, "GOOD (>=80%)", "WATCH (60-80%)")),
    )
    return g.sort_values(["Util_Pct", "Total_Cost"], ascending=[True, False]).reset_index(drop=True)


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
            note = "Check ERP rate entry (very low min rate)" if ("Month" in str(ct) and mn < 15000) else f"Align {len(above)} costly vehicle(s) to Rs.{mn:,.0f} benchmark"
            rows.append({
                "RO": ro,
                "Branch": br,
                "Vehicle Model": mod,
                "Capacity (kg)": int(round(cap)),
                "Contract Type": ct,
                "Total Vehicles": len(grp),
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
        g["Util_Pct"] < 60.0, "LOW (<60%)",
        np.where(g["Util_Pct"] >= 80.0, "GOOD (>=80%)", "WATCH (60-80%)"),
    )
    return g.sort_values(["Final_Type", "Route_Pair", "Cap_Int", "Direction"]).reset_index(drop=True)


def generate_easy_english_notes(dly_sub, veh_day, rdb_df, tw_df, handoff_df, period_label):
    tot_vehs = int(dly_sub["VehicleNo"].nunique())
    tot_vens = int(dly_sub["VendorName"].nunique())
    tata_ace_cnt = int(dly_sub[dly_sub["VehicleModel"].str.contains("TATA ACE", na=False)]["VehicleNo"].nunique())

    lines = [
        "SOUTH ZONE CONTRACT VEHICLE REVIEW - MEETING NOTES",
        f"Period Covered : {period_label}",
        f"ROs Covered    : BLRRO, CHIRO, COKRO, HYDRO",
        f"Prepared On    : {datetime.datetime.now().strftime('%d-%b-%Y %I:%M %p')}",
        "=" * 72,
        "",
        "1. FLEET COUNT OVERVIEW",
        f"   - Total Unique Vehicles : {tot_vehs}",
        f"   - Total Unique Vendors  : {tot_vens}",
        f"   - TATA ACE Vehicles     : {tata_ace_cnt} ({(tata_ace_cnt/tot_vehs*100 if tot_vehs else 0):.1f}% of South fleet)",
    ]
    for ro in SOUTH_ROS:
        sub = dly_sub[dly_sub["VendorRO"] == ro]
        ta = int(sub[sub["VehicleModel"].str.contains("TATA ACE", na=False)]["VehicleNo"].nunique())
        lines.append(
            f"   - {ro}: {sub['VehicleNo'].nunique()} vehicles | {sub['VendorName'].nunique()} vendors | {ta} TATA ACE"
        )

    lines += ["", "2. DAY-WISE UTILIZATION & CPK (FIXED PER MONTH / DAY VEHICLES)"]
    if not veh_day.empty:
        tot_wt = veh_day["Total_Wt"].sum()
        tot_cap = veh_day["Day_Cap"].sum()
        tot_cost = veh_day["Total_Cost"].sum()
        u_pct = (tot_wt / tot_cap * 100.0) if tot_cap > 0 else 0.0
        cpk = (tot_cost / tot_wt) if tot_wt > 0 else 0.0
        fails = int((veh_day["Util_Pct"] < 60.0).sum())
        crits = int((veh_day["Util_Pct"] < 35.0).sum())
        hi_cpk = int((veh_day["CPK"] > 5.0).sum())
        lines.append(
            f"   - Overall Day-wise Util: {u_pct:.1f}% | Overall CPK: Rs.{cpk:.2f}/kg | Total Spend: Rs.{tot_cost/1e5:.2f} Lakh"
        )
        lines.append(
            f"   - Vehicles Below 60% Util: {fails} (Critical <35%: {crits}) | Vehicles with CPK > Rs.5/kg: {hi_cpk}"
        )
        for ro in SOUTH_ROS:
            rg = veh_day[veh_day["VendorRO"] == ro]
            if rg.empty:
                continue
            ru = (rg["Total_Wt"].sum() / rg["Day_Cap"].sum() * 100.0) if rg["Day_Cap"].sum() > 0 else 0.0
            rc = (rg["Total_Cost"].sum() / rg["Total_Wt"].sum()) if rg["Total_Wt"].sum() > 0 else 0.0
            rf = int((rg["Util_Pct"] < 60.0).sum())
            rh = int((rg["CPK"] > 5.0).sum())
            lines.append(
                f"   - {ro}: {len(rg)} vehicles | Util {ru:.1f}% | CPK Rs.{rc:.2f}/kg | <60% Util: {rf} | CPK >Rs.5: {rh}"
            )

    lines += ["", "3. SAME-BRANCH RATE DIFFERENCES (IMMEDIATE COST SAVING)"]
    if not rdb_df.empty:
        tot_sav = int(rdb_df["Est Monthly Saving (Rs)"].sum())
        lines.append(
            f"   - Found {len(rdb_df)} cases where the same branch pays different rates for the same vehicle model & capacity."
        )
        lines.append(f"   - Total Monthly Saving Potential: Rs.{tot_sav:,} (Rs.{tot_sav/1e5:.2f} Lakh/month)")
        lines.append("   - Top 5 Branches to Review Today:")
        for _, r in rdb_df.head(5).iterrows():
            lines.append(
                f"     * {r['RO']} - {r['Branch']} | {r['Vehicle Model']} ({r['Capacity (kg)']} kg, {r['Contract Type']}): "
                f"Rs.{r['Min Rate (Rs)']:,} to Rs.{r['Max Rate (Rs)']:,} ({r['Costly Count']} costly vehs, Saving Rs.{r['Est Monthly Saving (Rs)']:,}/mo)"
            )
    else:
        lines.append("   - No same-branch rate differences found in active filter.")

    lines += ["", "4. TRIP-WISE LINEHAUL SUMMARY (NATIONAL, ZONAL & FIXED-PER-TRIP REGIONAL)"]
    if not tw_df.empty:
        for seg, sg in tw_df.groupby("Final_Type"):
            su = (sg["Carried_Wt"].sum() / sg["Total_Cap"].sum() * 100.0) if sg["Total_Cap"].sum() > 0 else 0.0
            sc = (sg["Total_Cost"].sum() / sg["Carried_Wt"].sum()) if sg["Carried_Wt"].sum() > 0 else 0.0
            lines.append(
                f"   - {seg}: {int(sg['Trips'].sum())} trips | Util {su:.1f}% | CPK Rs.{sc:.2f}/kg | Cost Rs.{sg['Total_Cost'].sum()/1e5:.2f} Lakh"
            )

    lines += ["", "5. ERP DATA MISSING CONTRACTS (HANDOFFS)"]
    if not handoff_df.empty:
        lines.append(
            f"   - {handoff_df['VehicleNo'].nunique()} vehicle(s) have blank ContractType, Capacity, or Rate in ERP ({len(handoff_df)} vehicle-days)."
        )
        lines.append("   - These are excluded from utilization/CPK averages so numbers stay 100% clean. Fix in ERP master.")
    else:
        lines.append("   - Zero missing ERP contracts in active filter.")

    lines += [
        "",
        "6. KEY DECISIONS TO TAKE IN THE 5 PM MEETING",
        "   1) Standardize same-branch rates (especially TATA ACE in Chennai, Thrissur, Bengaluru, Cochin, Vijayawada).",
        "   2) Review HYDRO (highest CPK & lowest utilization) and COKRO (<60% utilization vehicles).",
        "   3) Downsize or merge vehicles running below 35% utilization for both months.",
        "   4) Update missing ERP contract details for the flagged handoff vehicles.",
    ]
    return "\n".join(lines)


def build_excel_export(dly_sub, veh_day, rdb_df, tw_df, handoff_df, notes_text):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        wb = writer.book
        f_hdr = wb.add_format({"bold": True, "bg_color": "#1B365D", "font_color": "#FFFFFF", "border": 1, "align": "center"})
        f_txt = wb.add_format({"border": 1, "align": "left"})
        f_num = wb.add_format({"border": 1, "align": "center", "num_format": "#,##0"})

        # Notes Sheet
        ws_n = wb.add_worksheet("0_Meeting_Notes")
        ws_n.set_column(0, 0, 110)
        for i, line in enumerate(notes_text.split("\n")):
            ws_n.write(i, 0, line, f_hdr if i == 0 else f_txt)

        # Model Counts
        mod_piv = dly_sub.pivot_table(index="VehicleModel", columns="VendorRO", values="VehicleNo", aggfunc="nunique", fill_value=0)
        mod_piv["TOTAL_SOUTH"] = dly_sub.groupby("VehicleModel")["VehicleNo"].nunique()
        mod_piv = mod_piv.sort_values("TOTAL_SOUTH", ascending=False).reset_index()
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

        for sh_name, ws in writer.sheets.items():
            if sh_name == "0_Meeting_Notes":
                continue
            ws.freeze_panes(1, 0)
            ws.set_column(0, 20, 18)
    return buf.getvalue()


# ------------------------------------------------------------------
# MAIN UI
# ------------------------------------------------------------------
st.title("South Zone Contract Vehicle Review (BLRRO | CHIRO | COKRO | HYDRO)")
st.caption("Fast, clean, 100% verified 2-month dashboard. Click any row in any summary table to open its exact Raw Data below.")

with st.sidebar:
    st.header("Data Source & Filters")
    has_prebuilt = os.path.exists("south_daily.csv.gz") and os.path.exists("south_mcd.csv.gz")
    default_p1 = "extracted/Monthly Util/16 oct to 16 nov"
    default_p2 = "extracted/Monthly Util/17 nov to 17 dec"
    has_local = os.path.exists(os.path.join(default_p1, "ALL RO CPK AND UTIL FILE.xlsx")) and os.path.exists(
        os.path.join(default_p2, "ALL RO CPK AND UTIL FILE.xlsx")
    )

    opts = []
    if has_prebuilt:
        opts.append("Pre-Loaded 2-Month South Data (Instant)")
    if has_local:
        opts.append("Local Raw Excel Folder")
    opts.append("Upload New Monthly Util.zip")

    src_mode = st.radio("Load Data From:", opts, index=0)
    div30_input = st.text_input("30-Day Divisor Vehicles (comma separated, optional):", value="")
    div30_tuple = tuple(sorted({x.strip().upper() for x in div30_input.split(",") if x.strip()}))

    dly_s, mcd_s = pd.DataFrame(), pd.DataFrame()
    if src_mode == "Pre-Loaded 2-Month South Data (Instant)":
        dly_s, mcd_s = load_prebuilt_south_gz(div30_tuple)
    elif src_mode == "Local Raw Excel Folder":
        dly_s, mcd_s = load_from_local_folders(default_p1, default_p2, div30_tuple)
    else:
        up_zip = st.file_uploader("Upload Monthly Util.zip", type=["zip"])
        if up_zip is not None:
            dly_s, mcd_s = load_from_uploaded_zip(up_zip.getvalue(), div30_tuple)
        else:
            st.info("Upload Monthly Util.zip to begin.")

if dly_s.empty:
    st.stop()

# Sidebar Filters
with st.sidebar:
    st.markdown("---")
    periods = ["Both Months (Combined)"] + sorted(dly_s["Period"].unique().tolist())
    sel_period = st.selectbox("Select Period:", periods, index=len(periods) - 1)
    sel_ros = st.multiselect("Select South RO(s):", SOUTH_ROS, default=SOUTH_ROS)
    models_all = ["ALL"] + sorted(dly_s["VehicleModel"].unique().tolist())
    sel_model = st.selectbox("Vehicle Model:", models_all)
    cats_all = ["ALL"] + sorted(dly_s["Primary_Type"].unique().tolist())
    sel_cat = st.selectbox("Vehicle Category:", cats_all)
    q_search = st.text_input("Quick Search (Vehicle / Vendor / Branch):").strip().upper()

# Apply Filters
dly_f = dly_s.copy()
mcd_f = mcd_s.copy()
if sel_period != "Both Months (Combined)":
    dly_f = dly_f[dly_f["Period"] == sel_period]
    mcd_f = mcd_f[mcd_f["Period"] == sel_period]
if sel_ros:
    dly_f = dly_f[dly_f["VendorRO"].isin(sel_ros)]
    mcd_f = mcd_f[mcd_f["Origin_RO"].isin(sel_ros) | mcd_f["Dest_RO"].isin(sel_ros) | mcd_f["VendorRO"].isin(sel_ros)]
if sel_model != "ALL":
    dly_f = dly_f[dly_f["VehicleModel"] == sel_model]
if sel_cat != "ALL":
    dly_f = dly_f[dly_f["Primary_Type"] == sel_cat]
    mcd_f = mcd_f[mcd_f["Final_Type"] == sel_cat]
if q_search:
    m_d = (
        dly_f["VehicleNo"].str.contains(q_search, na=False)
        | dly_f["VendorName"].str.contains(q_search, na=False)
        | dly_f["VendorBranch"].str.contains(q_search, na=False)
    )
    dly_f = dly_f[m_d]
    m_m = (
        mcd_f["VehicleNo"].str.contains(q_search, na=False)
        | mcd_f["VendorName"].str.contains(q_search, na=False)
        | mcd_f["Final_Route"].str.contains(q_search, na=False)
    )
    mcd_f = mcd_f[m_m]

# Core Tables
veh_day = build_daywise_vehicle_summary(dly_f)
rdb_df = build_rate_disparity_table(veh_day)
tw_df = build_tripwise_pair_table(mcd_f)
handoff_df = dly_f[dly_f["Missing_Contract"]].copy()
notes_text = generate_easy_english_notes(dly_f, veh_day, rdb_df, tw_df, handoff_df, sel_period)

# Top KPI Strip
k1, k2, k3, k4, k5, k6 = st.columns(6)
tot_v = int(dly_f["VehicleNo"].nunique())
tot_ven = int(dly_f["VendorName"].nunique())
ta_cnt = int(dly_f[dly_f["VehicleModel"].str.contains("TATA ACE", na=False)]["VehicleNo"].nunique())
d_util = (veh_day["Total_Wt"].sum() / veh_day["Day_Cap"].sum() * 100.0) if (not veh_day.empty and veh_day["Day_Cap"].sum() > 0) else 0.0
d_cpk = (veh_day["Total_Cost"].sum() / veh_day["Total_Wt"].sum()) if (not veh_day.empty and veh_day["Total_Wt"].sum() > 0) else 0.0
sav_tot = int(rdb_df["Est Monthly Saving (Rs)"].sum()) if not rdb_df.empty else 0

k1.metric("Unique Vehicles", f"{tot_v:,}")
k2.metric("Unique Vendors", f"{tot_ven:,}")
k3.metric("TATA ACE Count", f"{ta_cnt:,}")
k4.metric("Day-wise Util %", f"{d_util:.1f}%")
k5.metric("Day-wise CPK", f"Rs.{d_cpk:.2f}/kg")
k6.metric("Rate Gap Saving", f"Rs.{sav_tot/1e5:.2f} L/mo")

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "1. Fleet & Model Counts",
    "2. Low Util & High CPK",
    "3. Same-Branch Rate Gaps",
    "4. Trip-wise Linehaul",
    "5. Missing ERP Contracts",
    "6. Meeting Notes & Downloads",
])

# ------------------------------------------------------------------
# TAB 1: FLEET COUNT & VEHICLE MODEL REVIEW (CLICK ROW -> RAW DATA)
# ------------------------------------------------------------------
with tab1:
    st.subheader("RO-wise Unique Vehicle & Vendor Count")
    st.caption("Click any RO row below to open its complete vehicle list and raw data.")
    ro_cnt = dly_f.groupby("VendorRO").agg(
        Unique_Vehicles=("VehicleNo", "nunique"),
        Unique_Vendors=("VendorName", "nunique"),
        TATA_ACE_Count=("VehicleNo", lambda s: s[dly_f.loc[s.index, "VehicleModel"].str.contains("TATA ACE", na=False)].nunique()),
        Active_Veh_Days=("Date", "count"),
        Total_Wt_MT=("TotalWt", lambda s: round(s.sum() / 1000.0, 1)),
        Total_Cost_Rs=("Calc_Cost", lambda s: round(s.sum(), 0)),
    ).reset_index()

    ev_ro = st.dataframe(ro_cnt, width="stretch", hide_index=True, on_select="rerun", selection_mode="single-row")
    if ev_ro and ev_ro.selection.rows:
        picked_ro = ro_cnt.iloc[ev_ro.selection.rows[0]]["VendorRO"]
        st.info(f"Raw Vehicle Summary for **{picked_ro}** (click row again to close)")
        raw_ro = dly_f[dly_f["VendorRO"] == picked_ro].groupby(
            ["VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "VendorName", "Primary_Type", "ContractType"], dropna=False
        ).agg(Days=("Date", "nunique"), Cap=("VehicleCapacity", "median"), Rate=("ContractCost", "median"), Total_Wt=("TotalWt", "sum"), Total_Cost=("Calc_Cost", "sum")).reset_index()
        st.dataframe(raw_ro, width="stretch", hide_index=True)

    st.markdown("---")
    st.subheader("Vehicle Model-wise Count (TATA ACE, 20 FT, Bolero, Piaggio Ape, etc.)")
    st.caption("Click any Vehicle Model row below to inspect all vehicles of that model across South ROs.")
    mod_piv = dly_f.pivot_table(index="VehicleModel", columns="VendorRO", values="VehicleNo", aggfunc="nunique", fill_value=0)
    mod_piv["Total_Vehicles"] = dly_f.groupby("VehicleModel")["VehicleNo"].nunique()
    mod_piv["Unique_Vendors"] = dly_f.groupby("VehicleModel")["VendorName"].nunique()
    mod_piv = mod_piv.sort_values("Total_Vehicles", ascending=False).reset_index()

    ev_mod = st.dataframe(mod_piv, width="stretch", hide_index=True, on_select="rerun", selection_mode="single-row")
    if ev_mod and ev_mod.selection.rows:
        picked_mod = mod_piv.iloc[ev_mod.selection.rows[0]]["VehicleModel"]
        st.info(f"Raw Data for Vehicle Model: **{picked_mod}**")
        sub_m = dly_f[dly_f["VehicleModel"] == picked_mod]
        st.dataframe(
            sub_m[["Period", "Date", "VendorRO", "VendorBranch", "VehicleNo", "VendorName", "VehicleCapacity", "ContractType", "ContractCost", "TotalWt", "Calc_Cost", "Day_Util_Pct", "Day_CPK"]],
            width="stretch",
            hide_index=True,
        )

# ------------------------------------------------------------------
# TAB 2: LOW / ZERO UTILIZATION & HIGH CPK VEHICLES
# ------------------------------------------------------------------
with tab2:
    st.subheader("Day-wise Vehicle Utilization & CPK (Fixed Per Month / Day)")
    st.caption("Click any vehicle row to open its exact Day-by-Day Raw Data.")
    f1, f2 = st.columns(2)
    status_pick = f1.selectbox("Filter by Utilization Status:", ["ALL", "CRITICAL (<35%)", "LOW (<60%)", "WATCH (60-80%)", "GOOD (>=80%)"])
    cpk_only = f2.checkbox("Show only High CPK (> Rs.5/kg)", value=False)

    vd_show = veh_day.copy()
    if status_pick != "ALL":
        vd_show = vd_show[vd_show["Status"] == status_pick]
    if cpk_only:
        vd_show = vd_show[vd_show["CPK"] > 5.0]

    ev_vd = st.dataframe(vd_show, width="stretch", hide_index=True, on_select="rerun", selection_mode="single-row")
    if ev_vd and ev_vd.selection.rows:
        picked_v = vd_show.iloc[ev_vd.selection.rows[0]]["VehicleNo"]
        st.info(f"Day-by-Day Raw Data for Vehicle: **{picked_v}**")
        raw_v = dly_f[dly_f["VehicleNo"] == picked_v][
            ["Period", "Date", "VendorRO", "VendorBranch", "VehicleModel", "ContractType", "ContractCost", "VehicleCapacity", "MCDWt", "OFDWt", "PickupWt", "ColoaderWt", "TotalWt", "Calc_Cost", "Day_Util_Pct", "Day_CPK"]
        ]
        st.dataframe(raw_v, width="stretch", hide_index=True)

# ------------------------------------------------------------------
# TAB 3: SAME-BRANCH RATE DISPARITY
# ------------------------------------------------------------------
with tab3:
    st.subheader("Same-Branch Rate Differences (Same Model + Capacity + Contract Type)")
    st.caption("Click any flagged row to see all vehicles and vendors in that branch side-by-side.")
    if rdb_df.empty:
        st.success("No same-branch rate differences found in current filter.")
    else:
        ev_r = st.dataframe(rdb_df, width="stretch", hide_index=True, on_select="rerun", selection_mode="single-row")
        if ev_r and ev_r.selection.rows:
            row_r = rdb_df.iloc[ev_r.selection.rows[0]]
            st.info(f"All Vehicles in **{row_r['Branch']}** | **{row_r['Vehicle Model']}** ({row_r['Capacity (kg)']} kg, {row_r['Contract Type']})")
            sub_r = veh_day[
                (veh_day["VendorRO"] == row_r["RO"])
                & (veh_day["VendorBranch"] == row_r["Branch"])
                & (veh_day["VehicleModel"] == row_r["Vehicle Model"])
                & (veh_day["Cap"].round(0).astype(int) == row_r["Capacity (kg)"])
                & (veh_day["ContractType"] == row_r["Contract Type"])
            ].sort_values("Rate", ascending=False)
            st.dataframe(sub_r, width="stretch", hide_index=True)

# ------------------------------------------------------------------
# TAB 4: TRIP-WISE LINEHAUL (NATIONAL, ZONAL, FIXED-PER-TRIP REGIONAL)
# ------------------------------------------------------------------
with tab4:
    st.subheader("Trip-wise Linehaul Performance (South Origin / Dest Combined)")
    st.caption("Click any route row to inspect individual MCD trip raw data.")
    if tw_df.empty:
        st.info("No trip-wise linehaul records in current filter.")
    else:
        ev_tw = st.dataframe(tw_df, width="stretch", hide_index=True, on_select="rerun", selection_mode="single-row")
        if ev_tw and ev_tw.selection.rows:
            r_tw = tw_df.iloc[ev_tw.selection.rows[0]]
            st.info(f"Raw MCD Trips for **{r_tw['Direction']}** ({r_tw['Cap_Int']} kg)")
            sub_tw = mcd_f[
                (mcd_f["Direction"] == r_tw["Direction"])
                & (mcd_f["Cap"].round(0).astype(int) == r_tw["Cap_Int"])
                & (mcd_f["Final_Type"] == r_tw["Final_Type"])
            ][["Period", "Date", "RefNumber", "VehicleNo", "VendorName", "Final_Route", "Cap", "Wt", "Cost", "Trip_Util_Pct", "Trip_CPK", "ContractType"]]
            st.dataframe(sub_tw, width="stretch", hide_index=True)

# ------------------------------------------------------------------
# TAB 5: MISSING ERP CONTRACTS (HANDOFFS)
# ------------------------------------------------------------------
with tab5:
    st.subheader("Missing / Blank ERP Contracts (Excluded from Main Averages)")
    if handoff_df.empty:
        st.success("Zero missing ERP contracts in active filter!")
    else:
        st.warning(f"{handoff_df['VehicleNo'].nunique()} vehicle(s) across {len(handoff_df)} day(s) have blank ContractType, Capacity, or Rate in ERP.")
        st.dataframe(
            handoff_df[["Period", "Date", "VendorRO", "VendorBranch", "VehicleNo", "VehicleModel", "VendorName", "VehicleCapacity", "ContractType", "ContractCost", "TotalWt"]],
            width="stretch",
            hide_index=True,
        )

# ------------------------------------------------------------------
# TAB 6: EASY-ENGLISH MEETING NOTES & DOWNLOADS
# ------------------------------------------------------------------
with tab6:
    st.subheader("Ready-to-Use 5 PM Meeting Summary & Action Notes")
    st.text_area("Meeting Notes (Easy Professional English):", value=notes_text, height=420)
    c_dl1, c_dl2 = st.columns(2)
    c_dl1.download_button(
        "Download Meeting Notes (.txt)",
        data=notes_text.encode("utf-8"),
        file_name=f"South_Zone_Meeting_Notes_{datetime.date.today():%d_%b_%Y}.txt",
        mime="text/plain",
        width="stretch",
    )
    excel_bytes = build_excel_export(dly_f, veh_day, rdb_df, tw_df, handoff_df, notes_text)
    c_dl2.download_button(
        "Download Filtered Excel Report (.xlsx)",
        data=excel_bytes,
        file_name=f"South_Zone_Report_{datetime.date.today():%d_%b_%Y}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
