import re
import os
import json
import time
import math
import requests
import pandas as pd

CACHE_FILE = "route_distance_cache.json"
GEO_CACHE_FILE = "office_geocode_cache.json"


def _dms_to_decimal(val):
    """Converts decimal or DMS strings like 23°40'00.9"N to float."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null", "-"}:
        return None
    try:
        return float(s)
    except ValueError:
        pass

    match = re.match(
        r"""^\s*(\d+(?:\.\d+)?)\s*[°d]\s*(\d+(?:\.\d+)?)?\s*['’m]?\s*(\d+(?:\.\d+)?)?\s*["”s]?\s*([NSEW])?\s*$""",
        s,
        re.IGNORECASE,
    )
    if not match:
        return None
    deg = float(match.group(1))
    mins = float(match.group(2) or 0)
    secs = float(match.group(3) or 0)
    hemi = (match.group(4) or "").upper()
    dec = deg + mins / 60.0 + secs / 3600.0
    if hemi in {"S", "W"}:
        dec = -dec
    return round(dec, 6)


def _is_valid_india_coord(lat, lng):
    return lat is not None and lng is not None and (6.0 <= lat <= 38.0) and (68.0 <= lng <= 98.0)


def _haversine_road_est(lat1, lon1, lat2, lon2):
    """Fallback straight-line * 1.25 road factor if API is unreachable."""
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return round(2 * r * math.asin(math.sqrt(a)) * 1.25, 2)


def load_json_cache(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def save_json_cache(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass


def load_office_master(file_source):
    """Reads OfficeMaster.xlsx, fixes DMS & swapped Lat/Lng, returns lookup dict + audit df."""
    df = pd.read_excel(file_source)
    df.columns = [str(c).strip() for c in df.columns]

    geo_cache = load_json_cache(GEO_CACHE_FILE)
    office_map = {}
    audit_rows = []

    for _, row in df.iterrows():
        code = str(row.get("OfficeCode", "")).strip().upper()
        if not code or code == "NAN":
            continue

        raw_lat = _dms_to_decimal(row.get("Latitude"))
        raw_lng = _dms_to_decimal(row.get("Longitude"))
        status = "OK"

        # Auto-fix swapped Lat/Lng (e.g. ANGH: 85.10, 20.84)
        if raw_lat is not None and raw_lng is not None:
            if not _is_valid_india_coord(raw_lat, raw_lng) and _is_valid_india_coord(raw_lng, raw_lat):
                raw_lat, raw_lng = raw_lng, raw_lat
                status = "Auto-Swapped Lat/Lng"
            elif not _is_valid_india_coord(raw_lat, raw_lng):
                raw_lat, raw_lng = None, None
                status = "Invalid Coords (Needs Geocode)"
        else:
            status = "Missing Coords (Needs Geocode)"

        if raw_lat is None and code in geo_cache:
            raw_lat, raw_lng = geo_cache[code]["lat"], geo_cache[code]["lng"]
            status = "Resolved via Geo Cache"

        office_map[code] = {
            "ro": str(row.get("OPSROCode", "")).strip().upper(),
            "name": str(row.get("OfficeName", "")).strip(),
            "city": str(row.get("CityName", "")).strip(),
            "state": str(row.get("StateName", "")).strip(),
            "pincode": str(row.get("Pincode", "")).split(".")[0].strip(),
            "address": str(row.get("Address", "")).strip(),
            "lat": raw_lat,
            "lng": raw_lng,
            "status": status,
        }
        if status != "OK":
            audit_rows.append(
                {
                    "OfficeCode": code,
                    "OPSROCode": office_map[code]["ro"],
                    "City": office_map[code]["city"],
                    "Pincode": office_map[code]["pincode"],
                    "Lat": raw_lat,
                    "Lng": raw_lng,
                    "Status": status,
                }
            )

    return office_map, pd.DataFrame(audit_rows)


def geocode_missing_offices(office_map, codes_needed, provider="osrm", google_api_key=""):
    """Geocodes only missing offices actually used in routes."""
    geo_cache = load_json_cache(GEO_CACHE_FILE)
    updated = False

    for code in sorted(set(codes_needed)):
        info = office_map.get(code)
        if not info or (info["lat"] is not None and info["lng"] is not None):
            continue

        query = f"{info['city']}, {info['pincode']}, {info['state']}, India"
        lat, lng = None, None

        if provider == "google" and google_api_key:
            try:
                r = requests.get(
                    "https://maps.googleapis.com/maps/api/geocode/json",
                    params={"address": query, "key": google_api_key},
                    timeout=10,
                ).json()
                if r.get("status") == "OK":
                    loc = r["results"][0]["geometry"]["location"]
                    lat, lng = loc["lat"], loc["lng"]
            except Exception:
                pass
        else:
            # Free OpenStreetMap Nominatim
            try:
                r = requests.get(
                    "https://nominatim.openstreetmap.org/search",
                    params={"q": query, "format": "json", "limit": 1},
                    headers={"User-Agent": "TrackonFeederApp/1.0"},
                    timeout=10,
                ).json()
                if r:
                    lat, lng = float(r[0]["lat"]), float(r[0]["lon"])
                time.sleep(1.0)  # Respect Nominatim rate limit
            except Exception:
                pass

        if _is_valid_india_coord(lat, lng):
            info["lat"], info["lng"] = lat, lng
            info["status"] = f"Geocoded ({provider.upper()})"
            geo_cache[code] = {"lat": lat, "lng": lng}
            updated = True

    if updated:
        save_json_cache(GEO_CACHE_FILE, geo_cache)
    return office_map


def parse_route_stops(route_str):
    """Splits route like 'DELH-GGNH-FBDH' or 'DELH -> GGNH' into clean uppercase stop codes."""
    if pd.isna(route_str):
        return []
    s = str(route_str).upper().strip()
    s = re.sub(r"\([^)]*\)", "", s)  # Remove notes like (Optional Once a Month)
    parts = [p.strip() for p in re.split(r"[-/>|,→]+", s) if p.strip()]
    # Remove consecutive duplicate stops
    clean = []
    for p in parts:
        if not clean or clean[-1] != p:
            clean.append(p)
    return clean


def _fetch_leg_km(c1, c2, provider="osrm", google_api_key=""):
    """Gets real road distance (KM) between two (lat, lng) points."""
    lat1, lng1 = c1
    lat2, lng2 = c2

    if provider == "google" and google_api_key:
        try:
            r = requests.get(
                "https://maps.googleapis.com/maps/api/directions/json",
                params={
                    "origin": f"{lat1},{lng1}",
                    "destination": f"{lat2},{lng2}",
                    "mode": "driving",
                    "key": google_api_key,
                },
                timeout=10,
            ).json()
            if r.get("status") == "OK":
                meters = r["routes"][0]["legs"][0]["distance"]["value"]
                return round(meters / 1000.0, 2), "Google Maps"
        except Exception:
            pass

    if provider in {"osrm", "google"}:
        # OSRM Public Routing Engine (Free road distance)
        try:
            url = f"http://router.project-osrm.org/route/v1/driving/{lng1},{lat1};{lng2},{lat2}?overview=false"
            r = requests.get(url, timeout=10).json()
            if r.get("code") == "Ok" and r.get("routes"):
                meters = r["routes"][0]["distance"]
                return round(meters / 1000.0, 2), "OSRM Road"
        except Exception:
            pass

    return _haversine_road_est(lat1, lng1, lat2, lng2), "Haversine Est (x1.25)"


def compute_unique_route_distances(
    unique_routes,
    office_map,
    provider="osrm",
    google_api_key="",
    external_cache=None,
    progress_cb=None,
):
    """
    Calculates road KM for each unique route string using leg-level caching.
    Returns: route_km_dict, route_audit_df, updated_cache_dict
    """
    cache = load_json_cache(CACHE_FILE)
    if external_cache:
        cache.update(external_cache)

    # First check if any missing office codes can be geocoded
    all_stops = set()
    for r in unique_routes:
        all_stops.update(parse_route_stops(r))
    missing_coords_stops = [
        s for s in all_stops if s in office_map and office_map[s]["lat"] is None
    ]
    if missing_coords_stops:
        office_map = geocode_missing_offices(
            office_map, missing_coords_stops, provider=provider, google_api_key=google_api_key
        )

    route_km = {}
    audit_rows = []
    cache_dirty = False
    total = len(unique_routes)

    for idx, route in enumerate(unique_routes):
        stops = parse_route_stops(route)
        if len(stops) < 2:
            route_km[route] = 0.0
            audit_rows.append(
                {"Route": route, "Stops": len(stops), "Total_KM": 0.0, "Source": "Single/Empty Stop", "Missing_Codes": ""}
            )
            continue

        total_km = 0.0
        missing = []
        sources = set()

        for i in range(len(stops) - 1):
            a, b = stops[i], stops[i + 1]
            leg_key = f"{a}__{b}"
            rev_key = f"{b}__{a}"

            if leg_key in cache and (provider != "google" or cache[leg_key].get("source") == "Google Maps"):
                total_km += cache[leg_key]["km"]
                sources.add(cache[leg_key]["source"] + " (Cached)")
                continue
            elif rev_key in cache and (provider != "google" or cache[rev_key].get("source") == "Google Maps"):
                total_km += cache[rev_key]["km"]
                sources.add(cache[rev_key]["source"] + " (Cached)")
                continue

            info_a = office_map.get(a)
            info_b = office_map.get(b)
            if not info_a or info_a["lat"] is None:
                missing.append(a)
                continue
            if not info_b or info_b["lat"] is None:
                missing.append(b)
                continue

            km, src = _fetch_leg_km(
                (info_a["lat"], info_a["lng"]),
                (info_b["lat"], info_b["lng"]),
                provider=provider,
                google_api_key=google_api_key,
            )
            cache[leg_key] = {"km": km, "source": src}
            cache_dirty = True
            total_km += km
            sources.add(src)

        route_km[route] = round(total_km, 2)
        audit_rows.append(
            {
                "Route": route,
                "Stops": len(stops),
                "Total_KM": round(total_km, 2),
                "Source": ", ".join(sorted(sources)) if sources else "Unmapped",
                "Missing_Codes": ", ".join(sorted(set(missing))),
            }
        )
        if progress_cb and (idx % 10 == 0 or idx == total - 1):
            progress_cb((idx + 1) / max(total, 1))

    if cache_dirty:
        save_json_cache(CACHE_FILE, cache)

    return route_km, pd.DataFrame(audit_rows), cache
