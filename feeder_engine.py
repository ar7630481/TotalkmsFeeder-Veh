import io
import re
import duckdb
import numpy as np
import pandas as pd

TARGET_TYPES = {
    "CO-LOADER",
    "MCD-FEEDER",
    "MCD-REGIONAL LH",
    "OFD",
    "PICKUP",
}

MCD_TYPES = {"MCD-FEEDER", "MCD-REGIONAL LH"}


def _find_col(columns, candidates):
    norm_map = {re.sub(r"[^a-z0-9]", "", str(c).lower()): c for c in columns}
    for cand in candidates:
        key = re.sub(r"[^a-z0-9]", "", cand.lower())
        if key in norm_map:
            return norm_map[key]
    return None


def read_feeder_files(uploaded_files, sheet_name="ContractVehicle_DetailReport"):
    """Reads multiple monthly Excel/CSV files cleanly into one DataFrame."""
    frames = []
    for f in uploaded_files:
        name = f.name.lower()
        if name.endswith(".csv"):
            df = pd.read_csv(f, low_memory=False)
        else:
            xls = pd.ExcelFile(f)
            target_sheet = sheet_name if sheet_name in xls.sheet_names else xls.sheet_names[0]
            df = pd.read_excel(xls, sheet_name=target_sheet)
        df["_SourceFile"] = f.name
        frames.append(df)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def auto_detect_schema(df):
    cols = list(df.columns)
    return {
        "date": _find_col(cols, ["Date", "Trip Date", "Manifest Date", "Vehicle Date", "Run Date"]),
        "vehicle": _find_col(cols, ["Vehicle No", "VehicleNo", "Vehicle Number", "Reg No"]),
        "type": _find_col(cols, ["Type", "Vehicle Type", "Movement Type", "Service Type"]),
        "contract_type": _find_col(cols, ["Contract Type", "ContractType", "Billing Type", "Rate Type"]),
        "cost": _find_col(cols, ["Cost", "Vehicle Cost", "Amount", "Freight", "Total Cost", "Rate"]),
        "route": _find_col(cols, ["Route", "Route Name", "RouteCode", "Route Code"]),
        "origin": _find_col(cols, ["Origin", "Origin Branch", "From Branch", "Origin Code"]),
        "destination": _find_col(cols, ["Destination", "Dest Branch", "To Branch", "Destination Code"]),
        "capacity": _find_col(cols, ["Capacity", "Vehicle Capacity", "Cap (Kg)", "Capacity Kg"]),
        "weight": _find_col(cols, ["Carried Weight", "Actual Weight", "Weight", "Total Weight", "Load Weight"]),
        "vendor": _find_col(cols, ["Vendor Name", "Vendor", "Transporter", "Owner Name"]),
        "ro": _find_col(cols, ["Origin RO", "RO", "OPSROCode", "Region"]),
    }


def build_feeder_report(
    raw_df,
    col_map,
    office_map,
    route_km_map,
    monthly_divisor=26.0,
    date_range=None,
    ro_filter=None,
    contract_filter=None,
):
    """
    Core DuckDB + Pandas transformation:
    - Filters to 5 Feeder Types
    - Computes Unique Working Days per Vehicle (Vehicle + Date)
    - Computes Non-Duplicated Cost (Fixed Per Month = Monthly Cost / 26 * Working Days)
    - Computes Road KMs split by MCD, OFD, Pickup, Co-Loader, Total
    - Buckets vehicles into exact requested sheets
    """
    df = raw_df.copy()

    # Standardize essential columns
    df["Date"] = pd.to_datetime(df[col_map["date"]], errors="coerce").dt.date
    df["Vehicle_No"] = (
        df[col_map["vehicle"]]
        .astype(str)
        .str.upper()
        .str.replace(r"[^A-Z0-9]", "", regex=True)
    )
    df["Type_Clean"] = df[col_map["type"]].astype(str).str.strip().str.upper()
    df = df[df["Type_Clean"].isin(TARGET_TYPES) & df["Date"].notna() & (df["Vehicle_No"] != "")].copy()

    if date_range and len(date_range) == 2:
        df = df[(df["Date"] >= date_range[0]) & (df["Date"] <= date_range[1])]

    if df.empty:
        return {}, pd.DataFrame()

    # Contract Type & Cost
    if col_map.get("contract_type"):
        df["Contract_Type"] = df[col_map["contract_type"]].astype(str).str.strip().str.upper()
    else:
        df["Contract_Type"] = "UNKNOWN"

    df["Raw_Cost"] = pd.to_numeric(df[col_map["cost"]], errors="coerce").fillna(0.0)

    # Route construction (Route col OR Origin-Destination fallback)
    if col_map.get("route") and col_map["route"] in df.columns:
        df["Route_Str"] = df[col_map["route"]].astype(str).str.strip().str.upper()
    elif col_map.get("origin") and col_map.get("destination"):
        df["Route_Str"] = (
            df[col_map["origin"]].astype(str).str.strip().str.upper()
            + "-"
            + df[col_map["destination"]].astype(str).str.strip().str.upper()
        )
    else:
        df["Route_Str"] = ""

    # Origin Branch & Origin RO lookup from OfficeMaster
    if col_map.get("origin") and col_map["origin"] in df.columns:
        df["Origin_Branch"] = df[col_map["origin"]].astype(str).str.strip().str.upper()
    else:
        df["Origin_Branch"] = df["Route_Str"].str.split(r"[-/>|,→]+").str[0].fillna("")

    if col_map.get("ro") and col_map["ro"] in df.columns:
        df["Origin_RO"] = df[col_map["ro"]].astype(str).str.strip().str.upper()
    else:
        df["Origin_RO"] = df["Origin_Branch"].map(lambda x: office_map.get(x, {}).get("ro", "UNMAPPED"))

    if ro_filter:
        df = df[df["Origin_RO"].isin(ro_filter)]
    if contract_filter:
        df = df[df["Contract_Type"].isin(contract_filter)]

    if df.empty:
        return {}, pd.DataFrame()

    # Optional Weight / Capacity / Vendor
    df["Capacity"] = pd.to_numeric(df[col_map["capacity"]], errors="coerce").fillna(0.0) if col_map.get("capacity") else 0.0
    df["Carried_Weight"] = pd.to_numeric(df[col_map["weight"]], errors="coerce").fillna(0.0) if col_map.get("weight") else 0.0
    df["Vendor_Name"] = df[col_map["vendor"]].astype(str).str.strip() if col_map.get("vendor") else ""

    # Map Road KM per trip
    df["Trip_KM"] = df["Route_Str"].map(route_km_map).fillna(0.0)

    # Category Flags for KM Split
    df["MCD_KM"] = np.where(df["Type_Clean"].isin(MCD_TYPES), df["Trip_KM"], 0.0)
    df["OFD_KM"] = np.where(df["Type_Clean"] == "OFD", df["Trip_KM"], 0.0)
    df["PICKUP_KM"] = np.where(df["Type_Clean"] == "PICKUP", df["Trip_KM"], 0.0)
    df["COLOADER_KM"] = np.where(df["Type_Clean"] == "CO-LOADER", df["Trip_KM"], 0.0)

    # DuckDB fast aggregation at Vehicle + Date level first (prevents multi-trip cost/capacity duplication)
    con = duckdb.connect()
    con.register("trips", df)

    day_agg = con.execute(
        f"""
        SELECT
            Vehicle_No,
            Date,
            FIRST(Origin_RO) AS Origin_RO,
            FIRST(Origin_Branch) AS Origin_Branch,
            FIRST(Contract_Type) AS Contract_Type,
            FIRST(Vendor_Name) AS Vendor_Name,
            COUNT(*) AS Day_Trips,
            MAX(Raw_Cost) AS Max_Raw_Cost,
            SUM(Raw_Cost) AS Sum_Raw_Cost,
            MAX(Capacity) AS Day_Capacity,
            SUM(Carried_Weight) AS Day_Weight,
            SUM(MCD_KM) AS Day_MCD_KM,
            SUM(OFD_KM) AS Day_OFD_KM,
            SUM(PICKUP_KM) AS Day_PICKUP_KM,
            SUM(COLOADER_KM) AS Day_COLOADER_KM,
            SUM(Trip_KM) AS Day_Total_KM
        FROM trips
        GROUP BY Vehicle_No, Date
        """
    ).df()

    # Calculate Per Day Cost cleanly (1 day = 1 cost even if vehicle did 2-4+ trips)
    def _calc_day_cost(row):
        ct = str(row["Contract_Type"]).upper()
        if "MONTH" in ct:
            return row["Max_Raw_Cost"] / float(monthly_divisor)
        elif "DAY" in ct or "FIXED" in ct:
            return row["Max_Raw_Cost"]
        else:
            return row["Sum_Raw_Cost"]

    day_agg["Day_Actual_Cost"] = day_agg.apply(_calc_day_cost, axis=1)

    # Vehicle-level types operated & primary route
    veh_types = (
        df.groupby("Vehicle_No")["Type_Clean"]
        .apply(lambda s: set(s.unique()))
        .to_dict()
    )
    veh_routes = (
        df.groupby("Vehicle_No")["Route_Str"]
        .agg(lambda s: s.value_counts().index[0] if len(s) > 0 else "")
        .to_dict()
    )

    # Aggregate Vehicle-level final table
    con.register("day_agg", day_agg)
    veh_df = con.execute(
        """
        SELECT
            Vehicle_No,
            FIRST(Origin_RO) AS Origin_RO,
            FIRST(Origin_Branch) AS Origin_Branch,
            FIRST(Contract_Type) AS Contract_Type,
            COUNT(DISTINCT Date) AS Working_Days,
            SUM(Day_Trips) AS Total_Trips,
            ROUND(AVG(Day_Actual_Cost), 2) AS Per_Day_Cost,
            ROUND(SUM(Day_Actual_Cost), 2) AS Total_Cost,
            ROUND(SUM(Day_MCD_KM), 2) AS MCD_KMs,
            ROUND(SUM(Day_OFD_KM), 2) AS OFD_KMs,
            ROUND(SUM(Day_PICKUP_KM), 2) AS Pickup_KMs,
            ROUND(SUM(Day_COLOADER_KM), 2) AS CoLoader_KMs,
            ROUND(SUM(Day_Total_KM), 2) AS Total_KMs,
            ROUND(SUM(Day_Weight), 2) AS Carried_Weight,
            ROUND(SUM(Day_Capacity), 2) AS Total_Capacity,
            FIRST(Vendor_Name) AS Vendor_Name
        FROM day_agg
        GROUP BY Vehicle_No
        """
    ).df()
    con.close()

    # Derived VP KPIs
    veh_df["CPK"] = np.where(veh_df["Total_KMs"] > 0, (veh_df["Total_Cost"] / veh_df["Total_KMs"]).round(2), 0.0)
    veh_df["Utilization_%"] = np.where(
        veh_df["Total_Capacity"] > 0,
        ((veh_df["Carried_Weight"] / veh_df["Total_Capacity"]) * 100).round(1),
        0.0,
    )
    veh_df["Avg_KM_Per_Day"] = np.where(
        veh_df["Working_Days"] > 0, (veh_df["Total_KMs"] / veh_df["Working_Days"]).round(1), 0.0
    )

    # Assign exact Feeder Bucket
    def _classify_vehicle(v):
        tset = veh_types.get(v, set())
        has_mcd = bool(tset & MCD_TYPES)
        non_mcd = tset - MCD_TYPES

        if has_mcd and not non_mcd:
            return "Only MCD"
        if has_mcd and non_mcd:
            return "MCD + Mixed"
        if tset == {"OFD"}:
            return "Only OFD"
        if tset == {"PICKUP"}:
            return "Only Pickup"
        if tset == {"CO-LOADER"}:
            return "Only Co-Loader"
        return "Other Non-MCD Mixed"

    veh_df["Feeder_Category"] = veh_df["Vehicle_No"].map(_classify_vehicle)
    veh_df["Types_Operated"] = veh_df["Vehicle_No"].map(lambda v: ", ".join(sorted(veh_types.get(v, set()))))
    veh_df["Primary_Route"] = veh_df["Vehicle_No"].map(veh_routes)

    # IMPORTANT COLUMNS FRONT, EXTRA COLUMNS BACK
    front_cols = [
        "Vehicle_No",
        "Origin_RO",
        "Origin_Branch",
        "Feeder_Category",
        "Contract_Type",
        "Working_Days",
        "Total_Trips",
        "Per_Day_Cost",
        "Total_Cost",
        "MCD_KMs",
        "OFD_KMs",
        "Pickup_KMs",
        "CoLoader_KMs",
        "Total_KMs",
        "CPK",
        "Utilization_%",
        "Avg_KM_Per_Day",
    ]
    back_cols = [
        "Carried_Weight",
        "Total_Capacity",
        "Types_Operated",
        "Primary_Route",
        "Vendor_Name",
    ]
    veh_df = veh_df[front_cols + back_cols].sort_values(by=["Total_Cost", "Total_KMs"], ascending=False).reset_index(drop=True)

    # Split into exact sheets
    bucket_order = [
        "Only MCD",
        "MCD + Mixed",
        "Only OFD",
        "Only Pickup",
        "Only Co-Loader",
        "Other Non-MCD Mixed",
    ]
    sheets = {}
    for b in bucket_order:
        sub = veh_df[veh_df["Feeder_Category"] == b].reset_index(drop=True)
        if not sub.empty:
            sheets[b] = sub

    return sheets, veh_df


def add_top_grand_total_row(df):
    """Places Grand Total in Row 1 (Excel Row 2) for VP readability."""
    if df.empty:
        return df
    total = {col: "" for col in df.columns}
    total[df.columns[0]] = f"GRAND TOTAL ({len(df)} Vehicles)"

    sum_cols = [
        "Working_Days",
        "Total_Trips",
        "Total_Cost",
        "MCD_KMs",
        "OFD_KMs",
        "Pickup_KMs",
        "CoLoader_KMs",
        "Total_KMs",
        "Carried_Weight",
        "Total_Capacity",
    ]
    for c in sum_cols:
        if c in df.columns:
            total[c] = round(df[c].sum(), 2)

    if "Per_Day_Cost" in df.columns and total.get("Working_Days", 0) > 0:
        total["Per_Day_Cost"] = round(total["Total_Cost"] / total["Working_Days"], 2)
    if "CPK" in df.columns and total.get("Total_KMs", 0) > 0:
        total["CPK"] = round(total["Total_Cost"] / total["Total_KMs"], 2)
    if "Utilization_%" in df.columns and total.get("Total_Capacity", 0) > 0:
        total["Utilization_%"] = round((total["Carried_Weight"] / total["Total_Capacity"]) * 100, 1)
    if "Avg_KM_Per_Day" in df.columns and total.get("Working_Days", 0) > 0:
        total["Avg_KM_Per_Day"] = round(total["Total_KMs"] / total["Working_Days"], 1)

    return pd.concat([pd.DataFrame([total]), df], ignore_index=True)


def export_vp_excel(sheets_dict, all_veh_df, route_audit_df, office_audit_df, cpk_limit=5.0, util_limit=60.0):
    """Generates Excel 2013-compatible multi-sheet VP report with Row-2 Grand Total & Red Alerts."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book

        hdr_fmt = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "white", "border": 1, "align": "center"})
        tot_fmt = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1, "num_format": "#,##0.00"})
        tot_txt = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})
        num_fmt = wb.add_format({"border": 1, "num_format": "#,##0.00"})
        int_fmt = wb.add_format({"border": 1, "num_format": "#,##0"})
        txt_fmt = wb.add_format({"border": 1})
        red_fmt = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "bold": True, "border": 1})

        # 1. VP Executive Summary Sheet
        summary_rows = []
        for name, sdf in sheets_dict.items():
            tot_cost = sdf["Total_Cost"].sum()
            tot_km = sdf["Total_KMs"].sum()
            tot_cap = sdf["Total_Capacity"].sum()
            tot_wt = sdf["Carried_Weight"].sum()
            summary_rows.append(
                {
                    "Feeder_Category": name,
                    "Vehicles": len(sdf),
                    "Working_Days": int(sdf["Working_Days"].sum()),
                    "Total_Trips": int(sdf["Total_Trips"].sum()),
                    "Total_Cost": round(tot_cost, 2),
                    "MCD_KMs": round(sdf["MCD_KMs"].sum(), 2),
                    "OFD_KMs": round(sdf["OFD_KMs"].sum(), 2),
                    "Pickup_KMs": round(sdf["Pickup_KMs"].sum(), 2),
                    "CoLoader_KMs": round(sdf["CoLoader_KMs"].sum(), 2),
                    "Total_KMs": round(tot_km, 2),
                    "CPK": round(tot_cost / tot_km, 2) if tot_km > 0 else 0.0,
                    "Utilization_%": round((tot_wt / tot_cap) * 100, 1) if tot_cap > 0 else 0.0,
                }
            )
        sum_df = pd.DataFrame(summary_rows)
        if not sum_df.empty:
            sum_df = add_top_grand_total_row(sum_df)
            sum_df.to_excel(writer, sheet_name="VP_Summary", index=False, startrow=1, header=False)
            ws = writer.sheets["VP_Summary"]
            for col_idx, col_name in enumerate(sum_df.columns):
                ws.write(0, col_idx, col_name, hdr_fmt)
                ws.set_column(col_idx, col_idx, max(14, len(col_name) + 3))
            for col_idx, val in enumerate(sum_df.iloc[0]):
                ws.write(1, col_idx, val, tot_txt if isinstance(val, str) else tot_fmt)
            ws.freeze_panes(2, 1)

        # 2. Individual Category Sheets
        for sheet_name, sdf in sheets_dict.items():
            safe_name = sheet_name[:31]
            out_df = add_top_grand_total_row(sdf)
            out_df.to_excel(writer, sheet_name=safe_name, index=False, startrow=1, header=False)
            ws = writer.sheets[safe_name]

            for col_idx, col_name in enumerate(out_df.columns):
                ws.write(0, col_idx, col_name, hdr_fmt)
                ws.set_column(col_idx, col_idx, max(13, len(col_name) + 3))

            # Style Row 2 (Grand Total)
            for col_idx, val in enumerate(out_df.iloc[0]):
                ws.write(1, col_idx, val, tot_txt if isinstance(val, str) else tot_fmt)

            # Conditional Formatting on Data Rows (Row 3 onwards)
            n_rows = len(out_df)
            if n_rows > 1:
                if "CPK" in out_df.columns:
                    c_idx = out_df.columns.get_loc("CPK")
                    ws.conditional_format(2, c_idx, n_rows, c_idx, {"type": "cell", "criteria": ">", "value": cpk_limit, "format": red_fmt})
                if "Utilization_%" in out_df.columns:
                    u_idx = out_df.columns.get_loc("Utilization_%")
                    ws.conditional_format(2, u_idx, n_rows, u_idx, {"type": "cell", "criteria": "between", "minimum": 0.01, "maximum": util_limit, "format": red_fmt})

            ws.freeze_panes(2, 2)
            ws.autofilter(0, 0, n_rows, len(out_df.columns) - 1)

        # 3. Route Distance Audit & Office Master Audit
        if not route_audit_df.empty:
            route_audit_df.to_excel(writer, sheet_name="Route_KM_Audit", index=False)
        if not office_audit_df.empty:
            office_audit_df.to_excel(writer, sheet_name="Office_Coord_Audit", index=False)

    return output.getvalue()
