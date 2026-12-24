import os
import json
import streamlit as st
import pandas as pd

from distance_engine import load_office_master, compute_unique_route_distances
from feeder_engine import (
    read_feeder_files,
    auto_detect_schema,
    build_feeder_report,
    add_top_grand_total_row,
    export_vp_excel,
    TARGET_TYPES,
)

st.set_page_config(page_title="Trackon Feeder VP Dashboard", layout="wide")
st.title("Feeder Fleet & Route KM — VP Reporting Dashboard")

# ---------------- SIDEBAR ----------------
with st.sidebar:
    st.header("1. Upload Data")
    data_files = st.file_uploader(
        "ContractVehicle_DetailReport (1–4 Months Excel/CSV)",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
    )

    default_office = "OfficeMaster.xlsx" if os.path.exists("OfficeMaster.xlsx") else None
    office_file = st.file_uploader(
        "OfficeMaster.xlsx (Auto-loads if in repo)",
        type=["xlsx", "xls"],
    )
    cache_upload = st.file_uploader(
        "Optional: Existing route_distance_cache.json",
        type=["json"],
    )

    st.divider()
    st.header("2. Routing & Cost Rules")
    routing_mode = st.radio(
        "Road Distance Engine",
        ["Free OSRM (No Key Needed)", "Google Maps API (Exact Traffic/Road)"],
    )
    provider = "google" if "Google" in routing_mode else "osrm"
    google_key = ""
    if provider == "google":
        google_key = st.text_input("Google Maps API Key", type="password")

    monthly_divisor = st.number_input("Fixed Per Month Divisor (Days)", min_value=1, max_value=31, value=26)
    cpk_limit = st.number_input("Red Alert: CPK Above (₹)", min_value=1.0, value=5.0, step=0.5)
    util_limit = st.number_input("Red Alert: Utilization Below (%)", min_value=10.0, max_value=100.0, value=60.0, step=5.0)

# ---------------- LOAD OFFICE MASTER ----------------
office_source = office_file if office_file is not None else default_office
if not office_source:
    st.warning("Sidebar se `OfficeMaster.xlsx` upload karo (ya GitHub repo mein rakho).")
    st.stop()

office_map, office_audit_df = load_office_master(office_source)
st.sidebar.success(f"Offices Loaded: {len(office_map)} | Coord Fixes/Missing: {len(office_audit_df)}")

if not data_files:
    st.info("Sidebar se apne 4 months ke Excel/CSV files upload karo. Sirf ye 5 Feeder Types process honge: " + ", ".join(sorted(TARGET_TYPES)))
    st.stop()

# ---------------- LOAD & INSPECT DATA ----------------
with st.spinner("Excel files read ho rahi hain..."):
    raw_df = read_feeder_files(data_files)

detected = auto_detect_schema(raw_df)
all_cols = ["(None)"] + list(raw_df.columns)

with st.expander("Column Mapping Verify Karo (Auto-Detected)", expanded=False):
    c1, c2, c3, c4 = st.columns(4)
    col_map = {}
    keys = [
        ("date", "Date *"),
        ("vehicle", "Vehicle No *"),
        ("type", "Type *"),
        ("contract_type", "Contract Type"),
        ("cost", "Cost *"),
        ("route", "Route"),
        ("origin", "Origin"),
        ("destination", "Destination"),
        ("capacity", "Capacity"),
        ("weight", "Carried Weight"),
        ("vendor", "Vendor Name"),
        ("ro", "Origin RO"),
    ]
    cols_ui = [c1, c2, c3, c4]
    for i, (k, label) in enumerate(keys):
        default_col = detected.get(k) or "(None)"
        idx = all_cols.index(default_col) if default_col in all_cols else 0
        chosen = cols_ui[i % 4].selectbox(label, all_cols, index=idx, key=f"map_{k}")
        col_map[k] = None if chosen == "(None)" else chosen

if not all(col_map.get(k) for k in ["date", "vehicle", "type", "cost"]):
    st.error("Date, Vehicle No, Type, aur Cost columns map karna zaroori hai.")
    st.stop()

# ---------------- DYNAMIC FILTERS ----------------
dates_series = pd.to_datetime(raw_df[col_map["date"]], errors="coerce").dropna().dt.date
min_d, max_d = dates_series.min(), dates_series.max()

f1, f2, f3 = st.columns(3)
date_range = f1.date_input("Date Range", value=(min_d, max_d), min_value=min_d, max_value=max_d)

ro_options = sorted({v["ro"] for v in office_map.values() if v["ro"]})
ro_filter = f2.multiselect("Filter by Origin RO (Blank = All)", ro_options)

ct_options = (
    sorted(raw_df[col_map["contract_type"]].dropna().astype(str).str.strip().str.upper().unique())
    if col_map.get("contract_type")
    else []
)
contract_filter = f3.multiselect("Filter by Contract Type (Blank = All)", ct_options)

# ---------------- ROUTE DISTANCE CALCULATION ----------------
ext_cache = json.load(cache_upload) if cache_upload else None

# Collect unique routes for filtered feeder types only (saves API calls!)
feeder_mask = raw_df[col_map["type"]].astype(str).str.strip().str.upper().isin(TARGET_TYPES)
feeder_preview = raw_df[feeder_mask]
if col_map.get("route"):
    unique_routes = feeder_preview[col_map["route"]].dropna().astype(str).str.strip().str.upper().unique().tolist()
elif col_map.get("origin") and col_map.get("destination"):
    unique_routes = (
        feeder_preview[col_map["origin"]].astype(str).str.strip().str.upper()
        + "-"
        + feeder_preview[col_map["destination"]].astype(str).str.strip().str.upper()
    ).unique().tolist()
else:
    unique_routes = []

if st.button("Generate VP Report & Calculate Road KMs", type="primary"):
    pbar = st.progress(0.0, text=f"{len(unique_routes)} unique routes ke road KMs calculate ho rahe hain...")
    route_km_map, route_audit_df, updated_cache = compute_unique_route_distances(
        unique_routes,
        office_map,
        provider=provider,
        google_api_key=google_key,
        external_cache=ext_cache,
        progress_cb=lambda p: pbar.progress(p, text=f"Calculating Road KMs... {int(p*100)}%"),
    )
    pbar.empty()

    sheets_dict, all_veh_df = build_feeder_report(
        raw_df=raw_df,
        col_map=col_map,
        office_map=office_map,
        route_km_map=route_km_map,
        monthly_divisor=monthly_divisor,
        date_range=date_range if isinstance(date_range, tuple) and len(date_range) == 2 else None,
        ro_filter=ro_filter or None,
        contract_filter=contract_filter or None,
    )

    st.session_state["report_data"] = (sheets_dict, all_veh_df, route_audit_df, updated_cache)

# ---------------- DISPLAY RESULTS ----------------
if "report_data" in st.session_state:
    sheets_dict, all_veh_df, route_audit_df, updated_cache = st.session_state["report_data"]

    if all_veh_df.empty:
        st.warning("Selected filters mein koi Feeder data nahi mila.")
        st.stop()

    # Top KPIs
    tot_cost = all_veh_df["Total_Cost"].sum()
    tot_km = all_veh_df["Total_KMs"].sum()
    avg_cpk = tot_cost / tot_km if tot_km > 0 else 0
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Total Feeder Vehicles", f"{len(all_veh_df):,}")
    k2.metric("Total Cost (₹)", f"₹{tot_cost:,.0f}")
    k3.metric("Total Road KMs", f"{tot_km:,.0f} km")
    k4.metric("Overall CPK", f"₹{avg_cpk:.2f}/km")
    k5.metric("Unique Working Days", f"{int(all_veh_df['Working_Days'].sum()):,}")

    # Downloads
    d1, d2 = st.columns(2)
    excel_bytes = export_vp_excel(
        sheets_dict, all_veh_df, route_audit_df, office_audit_df, cpk_limit=cpk_limit, util_limit=util_limit
    )
    d1.download_button(
        "Download VP Excel Report (Excel 2013 Ready)",
        data=excel_bytes,
        file_name="Feeder_VP_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
    d2.download_button(
        "Download Route KM Cache (JSON — Commit to GitHub for Instant Runs)",
        data=json.dumps(updated_cache, indent=2),
        file_name="route_distance_cache.json",
        mime="application/json",
    )

    # Highlight styling for Streamlit preview
    def _highlight_alerts(row):
        styles = [""] * len(row)
        if str(row.iloc[0]).startswith("GRAND TOTAL"):
            return ["background-color: #D9E1F2; font-weight: bold"] * len(row)
        if "CPK" in row.index and pd.notna(row["CPK"]) and float(row["CPK"]) > cpk_limit:
            styles[row.index.get_loc("CPK")] = "background-color: #FFC7CE; color: #9C0006; font-weight: bold"
        if "Utilization_%" in row.index and pd.notna(row["Utilization_%"]) and 0 < float(row["Utilization_%"]) < util_limit:
            styles[row.index.get_loc("Utilization_%")] = "background-color: #FFC7CE; color: #9C0006; font-weight: bold"
        return styles

    tab_names = list(sheets_dict.keys()) + ["Route KM Audit", "Office Coords Audit"]
    tabs = st.tabs(tab_names)

    for i, name in enumerate(sheets_dict.keys()):
        with tabs[i]:
            display_df = add_top_grand_total_row(sheets_dict[name])
            st.dataframe(display_df.style.apply(_highlight_alerts, axis=1), use_container_width=True, height=520)

    with tabs[-2]:
        st.dataframe(route_audit_df, use_container_width=True, height=450)
    with tabs[-1]:
        st.dataframe(office_audit_df, use_container_width=True, height=450)
