# -*- coding: utf-8 -*-
from flask import Flask, render_template, request, jsonify, abort, g, Response
from sqlalchemy import text
from datetime import datetime, date, timedelta
from functools import wraps
import base64
import json
import logging
import math
import os
import pytz
import requests as http_requests
import time
from src.database_setup import get_engine


import pandas as pd
from src.excel_helper import get_excel_download_buffer

app = Flask(__name__)
logger = logging.getLogger(__name__)
engine = get_engine()

GEOCODIO_API_KEY = os.getenv("GEOCODIO_API_KEY")
ORS_API_KEY      = os.getenv("ORS_API_KEY")

# SharePoint / Graph API
SP_TENANT_ID     = os.getenv("SHAREPOINT_TENANT_ID")
SP_CLIENT_ID     = os.getenv("SHAREPOINT_CLIENT_ID")
SP_CLIENT_SECRET = os.getenv("SHAREPOINT_CLIENT_SECRET")
SP_SITE_URL      = os.getenv("SHAREPOINT_SITE_URL")   # e.g. https://anitascorp.sharepoint.com/sites/catering
SP_DRIVE_ID      = os.getenv("SHAREPOINT_DRIVE_ID")   # document library drive ID
SP_MAX_BYTES     = 25 * 1024 * 1024                    # 25 MB upload cap

# ── Startup cache ─────────────────────────────────────────────────────────────
_cache = {}

def _load_cache():
    with engine.connect() as conn:
        _cache["locations"] = [dict(r) for r in conn.execute(text("""
            SELECT store_guid::text AS guid, location_name AS name
            FROM locations ORDER BY location_name
        """)).mappings().all()]

        _cache["dining_options"] = [dict(r) for r in conn.execute(text("""
            SELECT guid::text, name FROM dining_options
            WHERE name LIKE '%Catering%' ORDER BY name
        """)).mappings().all()]

_load_cache()


# ── Auth ──────────────────────────────────────────────────────────────────────

@app.before_request
def load_user():
    """Decode EasyAuth principal once per request and store on g.user."""
    user_id = request.headers.get("X-Ms-Client-Principal-Id")

    if not user_id:
        # Local dev — no EasyAuth headers present
        g.user = {"user_id": "dev", "username": "dev@local", "roles": ["admin"], "is_admin": True}
        return

    roles = []
    principal_encoded = request.headers.get("X-Ms-Client-Principal")
    if principal_encoded:
        try:
            principal = json.loads(base64.b64decode(principal_encoded))
            roles = [
                c["val"] for c in principal.get("claims", [])
                if c.get("typ") == "roles"
            ]
        except Exception as e:
            logger.warning(f"Failed to decode X-Ms-Client-Principal: {e}")

    g.user = {
        "user_id":  user_id,
        "username": request.headers.get("X-Ms-Client-Principal-Name", ""),
        "roles":    roles,
        "is_admin": "admin" in roles,
    }


@app.context_processor
def inject_user():
    """Make g.user available as 'user' in every template automatically."""
    return {"user": g.user}


def role_required(*roles):
    """
    Decorator that checks g.user has at least one of the required roles.
    Usage: @role_required("admin")  or  @role_required("admin", "gm")
    """
    def decorator(f):
        @wraps(f)
        def decorated(*args, **kwargs):
            if not any(role in g.user["roles"] for role in roles):
                abort(403)
            return f(*args, **kwargs)
        return decorated
    return decorator


# ── Helpers ───────────────────────────────────────────────────────────────────

def _fmt(value):
    """Format a numeric value as a currency string with commas."""
    try:
        return f"${float(value):,.2f}"
    except (TypeError, ValueError):
        return "$0.00"


def _haversine_miles(lat1, lon1, lat2, lon2):
    """Straight-line distance in miles between two coordinate pairs."""
    R = 3958.8
    lat1, lon1, lat2, lon2 = map(math.radians, [lat1, lon1, lat2, lon2])
    dlat = lat2 - lat1
    dlon = lon2 - lon1
    a = math.sin(dlat/2)**2 + math.cos(lat1) * math.cos(lat2) * math.sin(dlon/2)**2
    return R * 2 * math.asin(math.sqrt(a))


def _estimate_travel_minutes(lat1, lon1, lat2, lon2):
    """
    Estimate driving time in minutes using Haversine + road factor.
    Road factor 1.25, average speed 28 mph — tuned for Northern Virginia.
    Returns minutes rounded to nearest 5.
    """
    straight = _haversine_miles(lat1, lon1, lat2, lon2)
    road_dist = straight * 1.25
    minutes   = (road_dist / 28) * 60
    return int(round(minutes / 5) * 5)


def _geocode_address(address):
    """
    Geocode a street address using Geocodio.
    Returns (lat, lon) or (None, None) on failure.
    """
    if not GEOCODIO_API_KEY:
        logger.warning("[GEOCODE] GEOCODIO_API_KEY not set — cannot geocode")
        return None, None
    try:
        logger.info(f"[GEOCODE] Calling Geocodio for: '{address}'")
        resp = http_requests.get(
            "https://api.geocod.io/v1.7/geocode",
            params={"q": address, "api_key": GEOCODIO_API_KEY},
            timeout=10,
        )
        resp.raise_for_status()
        data = resp.json()
        results = data.get("results", [])
        if results:
            loc = results[0]["location"]
            lat, lon = float(loc["lat"]), float(loc["lng"])
            logger.info(f"[GEOCODE] Success: {lat}, {lon}")
            return lat, lon
        else:
            logger.warning(f"[GEOCODE] No results returned for: '{address}'")
    except Exception as e:
        logger.error(f"[GEOCODE] Error for '{address}': {e}")
    return None, None


def _get_ors_route(store_lat, store_lon, delivery_lat, delivery_lon):
    """
    Fetch actual driving route from OpenRouteService.
    Returns (route_geojson, distance_miles, duration_minutes) or (None, None, None) on failure.
    """
    if not ORS_API_KEY:
        logger.warning("[ORS] ORS_API_KEY not set — cannot route")
        print("[ORS] ORS_API_KEY not set — cannot route")
        return None, None, None
    try:
        url = "https://api.openrouteservice.org/v2/directions/driving-car/geojson"
        headers = {
            "Authorization": ORS_API_KEY,
            "Content-Type": "application/json",
        }
        body = {
            "coordinates": [
                [store_lon, store_lat],
                [delivery_lon, delivery_lat],
            ],
        }
        logger.info(f"[ORS] Requesting route: {store_lat},{store_lon} -> {delivery_lat},{delivery_lon}")
        print(f"[ORS] Requesting route: {store_lat},{store_lon} -> {delivery_lat},{delivery_lon}")

        resp = http_requests.post(url, headers=headers, json=body, timeout=10)
        resp.raise_for_status()
        data = resp.json()
        print(f"[ORS] Raw response keys: {list(data.keys())}")

        features = data.get("features", [])
        if features:
            feature          = features[0]
            props            = feature["properties"]["summary"]
            geojson          = feature["geometry"]
            distance_miles   = round(props["distance"] / 1609.34, 1)
            duration_minutes = int(round(props["duration"] / 60 / 5) * 5)
            logger.info(f"[ORS] Success: {distance_miles} mi, {duration_minutes} min")
            print(f"[ORS] Success: {distance_miles} mi, {duration_minutes} min")
            return geojson, distance_miles, duration_minutes
        else:
            logger.warning("[ORS] No features in response")
            print("[ORS] No features in response")
    except Exception as e:
        logger.warning(f"[ORS] Failed — falling back to Haversine: {e}")
        print(f"[ORS] Failed — falling back to Haversine: {e}")
    return None, None, None


def _cache_coordinates(order_guid, lat, lon):
    """Store geocoded coordinates back into order_delivery_info."""
    try:
        with engine.begin() as conn:
            conn.execute(text("""
                UPDATE order_delivery_info
                SET latitude = :lat, longitude = :lon
                WHERE order_guid = :guid
            """), {"lat": lat, "lon": lon, "guid": order_guid})
        logger.info(f"[GEOCODE] Cached coordinates for order {order_guid}")
    except Exception as e:
        logger.error(f"[GEOCODE] Failed to cache coordinates for {order_guid}: {e}")

def _get_dining_options():
    return _cache["dining_options"]

def _get_locations():
    return _cache["locations"]


def _get_store_locations_for_user(user):
    """
    Returns a filtered list of locations the user is allowed to see,
    or all locations for admin/catering/gm.

    Supports two patterns:
    1. store role + email: vienna@anitascorp.com matched against locations.contact_email
    2. store_ role (future): store_vienna matched against location_name
    """
    roles = user["roles"]

    # Full access roles
    if any(r in roles for r in ["admin", "catering", "gm"]):
        return _get_locations()

    allowed_guids = set()

    # Pattern 1 — store role, match by email
    if "store" in roles:
        email = user.get("username", "").lower().strip()
        if email:
            with engine.connect() as conn:
                rows = conn.execute(text("""
                    SELECT store_guid::text AS guid, location_name AS name
                    FROM locations
                    WHERE LOWER(contact_email) = :email
                    ORDER BY location_name
                """), {"email": email}).mappings().all()
            for r in rows:
                allowed_guids.add(r["guid"])

    # Pattern 2 — store_ roles (future proofing)
    store_names = [r.replace("store_", "").lower() for r in roles if r.startswith("store_")]
    if store_names:
        with engine.connect() as conn:
            rows = conn.execute(text("""
                SELECT store_guid::text AS guid, location_name AS name
                FROM locations
                WHERE LOWER(location_name) = ANY(:store_names)
                ORDER BY location_name
            """), {"store_names": store_names}).mappings().all()
        for r in rows:
            allowed_guids.add(r["guid"])

    # Return matched locations in name order
    if allowed_guids:
        all_locs = _get_locations()
        return [l for l in all_locs if l["guid"] in allowed_guids]

    return []

def _get_client_types():
    """Load all active catering client types for the dropdown."""
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT name
            FROM catering_client_types
            WHERE active = TRUE
            ORDER BY sort_order, name
        """)).mappings().all()
    return [r["name"] for r in rows]


# Shared by the manager page (/store) and the Reviews page. Both queries use the
# same aliases: oc = first order check, cd = catering_details, ccc = customer's company.
_SQL_COMPANY  = "COALESCE(NULLIF(cd.event_company, ''), ccc.company_name)"
_SQL_CTYPE    = "COALESCE(NULLIF(cd.client_type, ''), ccc.client_type)"
_SQL_CUSTOMER = "CONCAT_WS(' ', oc.customer_first, oc.customer_last)"


def _like_terms(expr, value, params, prefix):
    """
    One ILIKE condition per word typed (max 6): every word must appear in expr,
    in any order. %, _ and backslash are matched literally. Fills `params`.
    """
    conds = []
    for i, term in enumerate((value or "").split()[:6]):
        key = f"{prefix}{i}"
        params[key] = "%" + term.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"
        conds.append(f"{expr} ILIKE :{key} ESCAPE '\\'")
    return conds


def _catering_filter_sql(params, company="", customer="", client_types=None):
    """
    'AND ...' lines for the company / customer / company-type filters.
    Blank filters add nothing. Fills `params`.
    """
    conds  = _like_terms(_SQL_COMPANY,  company,  params, "co")
    conds += _like_terms(_SQL_CUSTOMER, customer, params, "cu")
    types = [t.strip().lower() for t in (client_types or []) if t and t.strip()]
    if types:
        params["ctypes"] = types
        conds.append(f"LOWER({_SQL_CTYPE}) = ANY(:ctypes)")
    return "".join(f"AND {c}\n" for c in conds)


def _parse_catering_filters():
    """Company / customer / company-type values from the query string."""
    company  = (request.args.get("company")  or "").strip()[:100]
    customer = (request.args.get("customer") or "").strip()[:100]
    types    = [t.strip() for t in request.args.getlist("client_type") if t and t.strip()][:30]
    return company, customer, types


def _parse_locations():
    """Location guids from the query string (?location=...), limited to known locations."""
    known = {l["guid"] for l in _get_locations()}
    return [x for x in request.args.getlist("location") if x in known][:60]


def _location_label(guids):
    names = {l["guid"]: l["name"] for l in _get_locations()}
    return ", ".join(names[g] for g in guids if g in names)


def to_date_str(val):
    """Convert a date/datetime/string to YYYY-MM-DD string or None."""
    if val is None:
        return None
    if hasattr(val, 'isoformat'):
        return val.isoformat()[:10]
    s = str(val).strip()
    if len(s) >= 10 and s[4] == '-':
        return s[:10]
    return None


def _get_drivers_by_location():
    """
    Returns a dict of {location_id (str): [driver display names]}
    for all active drivers with store assignments.
    Uses nickname if set, otherwise full_name.
    """
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT
                cdl.store_guid::text AS location_id,
                COALESCE(NULLIF(cd.nickname, ''), cd.full_name) AS display_name
            FROM catering_driver_locations cdl
            JOIN catering_drivers cd ON cd.id = cdl.driver_id
            WHERE cd.active = TRUE
            ORDER BY cdl.store_guid, display_name
        """)).mappings().all()

    result = {}
    for row in rows:
        loc = row["location_id"]
        if loc not in result:
            result[loc] = []
        result[loc].append(row["display_name"])
        # Add "No Driver" to every location's list
    for loc in result:
        result[loc].append("No Driver!")
    return result


# ── Driver filter (overview page) ─────────────────────────────────────────────
# Orders store the driver as TEXT (nickname, else full name) in
# catering_details.driver_assigned, so the filter matches on that name.
# A selected group expands to the display names of all of its members.

NO_DRIVER_FILTER = "__none__"   # filter value meaning "no driver assigned"


def _get_driver_filter_options():
    """Every driver for the filter dropdown, active first: [{name, active}]."""
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT COALESCE(NULLIF(nickname, ''), full_name) AS display_name, active
            FROM catering_drivers
            ORDER BY active DESC, LOWER(COALESCE(NULLIF(nickname, ''), full_name))
        """)).mappings().all()

    seen, options = set(), []
    for r in rows:
        key = r["display_name"].lower()
        if key in seen:           # two drivers sharing a display name match the same orders
            continue
        seen.add(key)
        options.append({"name": r["display_name"], "active": bool(r["active"])})
    return options


def _get_driver_groups():
    """All driver groups with member counts: [{id, name, member_count}]."""
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT g.id, g.name, COUNT(m.driver_id) AS member_count
            FROM catering_driver_groups g
            LEFT JOIN catering_driver_group_members m ON m.group_id = g.id
            GROUP BY g.id, g.name
            ORDER BY LOWER(g.name)
        """)).mappings().all()
    return [dict(r) for r in rows]


def _parse_driver_filter():
    """Read ?driver=...&group=... from the request. Returns (names, group_ids)."""
    names = [n.strip() for n in request.args.getlist("driver") if n and n.strip()]
    group_ids = []
    for v in request.args.getlist("group"):
        try:
            group_ids.append(int(v))
        except (TypeError, ValueError):
            pass                  # ignore junk instead of failing the page
    return names, group_ids


def _resolve_driver_filter(names, group_ids):
    """
    Collapse the raw selections into what the orders query needs:
        (driver_names_lowercase, include_unassigned, filter_active)
    Group members are included whether or not they're still active, so older
    orders worked by a since-deactivated driver still show under their group.
    """
    filter_active      = bool(names or group_ids)
    include_unassigned = NO_DRIVER_FILTER in names
    resolved           = {n.lower() for n in names if n != NO_DRIVER_FILTER}

    if group_ids:
        with engine.connect() as conn:
            rows = conn.execute(text("""
                SELECT DISTINCT COALESCE(NULLIF(cd.nickname, ''), cd.full_name) AS display_name
                FROM catering_driver_group_members m
                JOIN catering_drivers cd ON cd.id = m.driver_id
                WHERE m.group_id = ANY(:gids)
            """), {"gids": group_ids}).mappings().all()
        resolved.update(r["display_name"].lower() for r in rows)

    return sorted(resolved), include_unassigned, filter_active


def _driver_filter_sql(driver_filter, params):
    """
    SQL fragment (and params) for the resolved driver filter, or "" when no
    filter is set. A filter that resolves to nobody (e.g. an empty group)
    returns no orders rather than silently showing everything.
    """
    if not driver_filter:
        return ""
    driver_names, include_unassigned, filter_active = driver_filter
    if not filter_active:
        return ""

    clauses = []
    if driver_names:
        clauses.append("LOWER(TRIM(cd.driver_assigned)) = ANY(:driver_names)")
        params["driver_names"] = driver_names
    if include_unassigned:
        clauses.append("(cd.driver_assigned IS NULL "
                       "OR TRIM(cd.driver_assigned) = '' "
                       "OR LOWER(TRIM(cd.driver_assigned)) = 'no driver!')")
    if not clauses:
        return "AND FALSE"
    return "AND (" + " OR ".join(clauses) + ")"


def _get_store_orders(start_date, end_date, location_guids=None, dining_option_guids=None,
                      company="", customer="", client_types=None):
    """
    Same as _get_orders but filtered by location(s) and without route grouping.
    Returns { location_name: {"orders": [...], "location_total": "$x,xxx.xx"} }
    """
    location_filter = ""
    dining_filter   = ""
    params = {"start_date": start_date, "end_date": end_date}

    if location_guids:
        location_filter = "AND oh.location_id::text = ANY(:location_guids)"
        params["location_guids"] = location_guids
    if dining_option_guids:
        dining_filter = "AND oh.dining_option_guid::text = ANY(:dining_option_guids)"
        params["dining_option_guids"] = dining_option_guids
    catering_filter = _catering_filter_sql(params, company, customer, client_types)

    sql = text(f"""
        SELECT
            oh.order_guid,
            oh.estimated_fulfillment_date,
            oh.location_id::text AS location_id,
            l.location_name,
            l.route,
            l.timezone,

            UPPER(oc.customer_first) AS customer_first,
            UPPER(oc.customer_last)  AS customer_last,
            oc.customer_guid,
            oc.total_amount,

            COALESCE(
                NULLIF(cd.service_type, ''),
                CASE
                    WHEN do_.name ILIKE '%delivery%' THEN 'DEL'
                    WHEN do_.name ILIKE '%pickup%'   THEN 'PICK UP'
                    ELSE NULL
                END
            ) AS service_type,
            cd.travel_time,
            cd.departure_time,
            cd.arrival_time,
            cd.duration,
            cd.return_time,
            cd.num_employees,
            cd.driver_assigned,
            COALESCE(NULLIF(cd.event_company, ''), ccc.company_name) AS event_company,
            COALESCE(NULLIF(cd.client_type, ''), ccc.client_type)    AS client_type,
            cd.notes

        FROM orders_head oh
        JOIN locations l
            ON oh.location_id::text = l.store_guid::text
        LEFT JOIN LATERAL (
            SELECT customer_first, customer_last, customer_guid, total_amount
            FROM order_checks
            WHERE order_guid = oh.order_guid
            ORDER BY opened_date NULLS LAST, check_guid
            LIMIT 1
        ) oc ON true
        LEFT JOIN catering_details cd
            ON cd.order_guid = oh.order_guid
        LEFT JOIN dining_options do_
            ON do_.guid::text = oh.dining_option_guid::text
        LEFT JOIN catering_customer_companies ccc
            ON ccc.customer_guid = oc.customer_guid
        WHERE (oh.source = 'Catering'
          OR oh.source = 'Invoice')
          AND oh.voided = FALSE
          AND (oh.estimated_fulfillment_date AT TIME ZONE l.timezone)::date
                BETWEEN :start_date AND :end_date
          {location_filter}
          {dining_filter}
          {catering_filter}
        ORDER BY
            l.location_name,
            oh.estimated_fulfillment_date
    """)

    with engine.connect() as conn:
        rows = conn.execute(sql, params).mappings().all()

    grouped = {}
    for row in rows:
        loc = row["location_name"] or "Unknown"
        if loc not in grouped:
            grouped[loc] = {"orders": [], "location_total": "$0.00"}

        order = dict(row)
        efd = order["estimated_fulfillment_date"]
        if efd and hasattr(efd, "strftime"):
            if efd.tzinfo is not None:
                tz  = pytz.timezone(order.get("timezone") or "America/New_York")
                efd = efd.astimezone(tz)
            order["display_date"] = f"{efd.month}/{efd.day}"
            order["display_day"]  = efd.strftime("%a").upper()
        else:
            order["display_date"] = ""
            order["display_day"]  = ""

        order["display_total"] = _fmt(order.get("total_amount"))
        grouped[loc]["orders"].append(order)

    for loc, data in grouped.items():
        subtotal = sum(float(o.get("total_amount") or 0) for o in data["orders"])
        data["location_total"] = _fmt(subtotal)

    return grouped



def _get_orders(start_date, end_date, dining_option_guids=None, driver_filter=None,
                company="", customer="", client_types=None, location_guids=None):
    """
    Pull all catering orders in the date range, joined to location and
    catering_details. Returns rows grouped as:
        { route: { location_name: {"orders": [...], "location_total": "$x,xxx.xx"} } }
    Optional dining_option_guids (list) filters to specific dining options.
    Optional driver_filter is the tuple from _resolve_driver_filter().
    Optional company / customer (words, any order) and client_types (list) narrow further.
    """
    dining_filter = ""
    params = {"start_date": start_date, "end_date": end_date}
    if dining_option_guids:
        dining_filter = "AND oh.dining_option_guid::text = ANY(:dining_option_guids)"
        params["dining_option_guids"] = dining_option_guids
    driver_sql = _driver_filter_sql(driver_filter, params)
    catering_filter = _catering_filter_sql(params, company, customer, client_types)
    if location_guids:
        catering_filter += "AND oh.location_id::text = ANY(:location_guids)\n"
        params["location_guids"] = list(location_guids)

    sql = text(f"""
        SELECT
            oh.order_guid,
            oh.estimated_fulfillment_date,
            oh.closed_date,
            oh.location_id::text AS location_id,
            l.location_name,
            l.route,
            l.abbreviation,

            -- Customer name and total from first check
            UPPER(oc.customer_first) AS customer_first,
            UPPER(oc.customer_last)  AS customer_last,
            oc.customer_guid,
            oc.total_amount,

            -- Catering detail fields — derive service_type from dining option if blank
            COALESCE(
                NULLIF(cd.service_type, ''),
                CASE
                    WHEN do_.name ILIKE '%delivery%' THEN 'DEL'
                    WHEN do_.name ILIKE '%pickup%'   THEN 'PICK UP'
                    ELSE NULL
                END
            ) AS service_type,
            cd.travel_time,
            cd.departure_time,
            cd.arrival_time,
            cd.duration,
            cd.return_time,
            cd.num_employees,
            cd.driver_assigned,
            COALESCE(NULLIF(cd.event_company, ''), ccc.company_name) AS event_company,
            COALESCE(NULLIF(cd.client_type, ''), ccc.client_type)    AS client_type,
            cd.notes

        FROM orders_head oh
        JOIN locations l
            ON oh.location_id::text = l.store_guid::text
        LEFT JOIN LATERAL (
            SELECT customer_first, customer_last, customer_guid, total_amount
            FROM order_checks
            WHERE order_guid = oh.order_guid
            ORDER BY opened_date NULLS LAST, check_guid
            LIMIT 1
        ) oc ON true
        LEFT JOIN catering_details cd
            ON cd.order_guid = oh.order_guid
        LEFT JOIN dining_options do_
            ON do_.guid::text = oh.dining_option_guid::text
        LEFT JOIN catering_customer_companies ccc
            ON ccc.customer_guid = oc.customer_guid
        WHERE (oh.source = 'Catering'
          OR oh.source = 'Invoice')
          AND oh.voided = FALSE
          AND (oh.estimated_fulfillment_date AT TIME ZONE l.timezone)::date
              BETWEEN :start_date AND :end_date
          {dining_filter}
          {driver_sql}
          {catering_filter}
        ORDER BY
            l.route DESC,
            l.location_name,
            oh.estimated_fulfillment_date
    """)

    with engine.connect() as conn:
        rows = conn.execute(sql, params).mappings().all()

    grouped = {}

    for row in rows:
        route = (row["route"] or "Unassigned").title()
        loc   = row["location_name"] or "Unknown"

        if route not in grouped:
            grouped[route] = {}
        if loc not in grouped[route]:
            grouped[route][loc] = {"orders": [], "location_total": "$0.00"}

        order = dict(row)

        efd = order["estimated_fulfillment_date"]
        if efd and hasattr(efd, "strftime"):
            if efd.tzinfo is not None:
                tz  = pytz.timezone(order.get("timezone") or "America/New_York")
                efd = efd.astimezone(tz)
            order["display_date"] = f"{efd.month}/{efd.day}"
            order["display_day"]  = efd.strftime("%a").upper()
        else:
            order["display_date"] = ""
            order["display_day"]  = ""

        order["display_total"] = _fmt(order.get("total_amount"))

        grouped[route][loc]["orders"].append(order)

    for route, locations in grouped.items():
        for loc, data in locations.items():
            subtotal = sum(float(o.get("total_amount") or 0) for o in data["orders"])
            data["location_total"] = _fmt(subtotal)

    return grouped


def _get_route_totals(grouped):
    """Compute per-route and grand total — all returned as formatted strings."""
    totals = {}
    grand  = 0.0
    for route, locations in grouped.items():
        rt = sum(
            float(o.get("total_amount") or 0)
            for data in locations.values()
            for o in data["orders"]
        )
        totals[route] = _fmt(rt)
        grand += rt
    totals["Grand Total"] = _fmt(grand)
    return totals


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def home():
    return render_template("home.html", year=datetime.now().year)


@app.route("/admin")
@role_required("admin","catering")
def admin():
    return render_template("admin.html")

@app.route("/schedule")
@role_required("admin","catering")
def index():
    today     = date.today()
    start_str = request.args.get("start", today.strftime("%Y-%m-%d"))
    end_str   = request.args.get("end",   (today + timedelta(days=7)).strftime("%Y-%m-%d"))

    try:
        start_date = datetime.strptime(start_str, "%Y-%m-%d").date()
        end_date   = datetime.strptime(end_str,   "%Y-%m-%d").date()
    except ValueError:
        start_date = today
        end_date   = today + timedelta(days=7)

    dining_options = _get_dining_options()
    client_types = _get_client_types()
    default_guid   = next((d["guid"] for d in dining_options if d["name"] == "Catering- Delivery"), "")
    selected_guids = request.args.getlist("dining_option")

    if not selected_guids or selected_guids == [""]:
        selected_guids = [default_guid] if default_guid else []

    if "" in selected_guids:
        selected_guids = []

    selected_drivers, selected_group_ids = _parse_driver_filter()
    driver_filter = _resolve_driver_filter(selected_drivers, selected_group_ids)

    company, customer, selected_types = _parse_catering_filters()

    selected_locations = _parse_locations()
    grouped = _get_orders(start_date, end_date, selected_guids or None, driver_filter,
                          company, customer, selected_types, selected_locations or None)
    totals  = _get_route_totals(grouped)

    # Collect all order guids for notification check
    all_guids = [
        o["order_guid"]
        for locs in grouped.values()
        for data in locs.values()
        for o in data["orders"]
    ]
    unread          = _get_unread_notifications(all_guids, g.user["username"])
    has_attachments = _get_orders_with_attachments(all_guids)
    all_printed     = _get_orders_printed_by_store(all_guids)

    return render_template(
        "orders.html",
        grouped              = grouped,
        totals               = totals,
        start_date           = start_date.strftime("%Y-%m-%d"),
        end_date             = end_date.strftime("%Y-%m-%d"),
        today                = today.strftime("%Y-%m-%d"),
        dining_options       = dining_options,
        dining_option_guids  = selected_guids,
        client_types         = client_types,
        drivers_by_location  = _get_drivers_by_location(),
        unread_notifications = unread,
        has_attachments      = has_attachments,
        all_printed          = all_printed,
        driver_options       = _get_driver_filter_options(),
        driver_groups        = _get_driver_groups(),
        selected_drivers     = selected_drivers,
        selected_groups      = [str(i) for i in selected_group_ids],
        company              = company,
        customer             = customer,
        selected_types       = selected_types,
        locations            = _get_locations(),
        selected_locations   = selected_locations,
    )


@app.route("/save/<order_guid>", methods=["POST"])
@role_required("admin","catering","store","gm")
def save_order(order_guid):
    """Upsert catering_details for one order.
    Only updates fields that are present in the payload — missing fields
    are not overwritten, allowing partial saves (e.g. driver only).
    """
    data = request.get_json(force=True)

    def t(val):
        if not val or str(val).strip() == "":
            return None
        try:
            datetime.strptime(val.strip(), "%H:%M")
            return val.strip()
        except ValueError:
            return None

    def i(val):
        try:
            return int(val)
        except (TypeError, ValueError):
            return None

    # All possible fields with their processed values
    all_fields = {
        "service_type":   data.get("service_type"),
        "travel_time":    data.get("travel_time"),
        "departure_time": t(data.get("departure_time")),
        "arrival_time":   t(data.get("arrival_time")),
        "duration":       data.get("duration"),
        "return_time":    t(data.get("return_time")),
        "num_employees":  i(data.get("num_employees")),
        "driver_assigned":data.get("driver_assigned"),
        "event_company":  data.get("event_company"),
        "client_type":    data.get("client_type"),
        "notes":          data.get("notes"),
    }

    # Only include fields that were explicitly sent in the payload
    sent_fields = {k: v for k, v in all_fields.items() if k in data}

    if not sent_fields:
        return jsonify({"status": "ok"})

    # Build dynamic UPDATE SET — only update what was sent
    update_set = ", ".join(f"{k} = EXCLUDED.{k}" for k in sent_fields)
    insert_cols = ", ".join(["order_guid"] + list(sent_fields.keys()) + ["last_updated"])
    insert_vals = ", ".join([":order_guid"] + [f":{k}" for k in sent_fields] + ["NOW()"])

    sql = text(f"""
        INSERT INTO catering_details ({insert_cols})
        VALUES ({insert_vals})
        ON CONFLICT (order_guid) DO UPDATE SET
            {update_set},
            last_updated = NOW()
    """)

    try:
        with engine.begin() as conn:
            params = {"order_guid": order_guid, **sent_fields}
            conn.execute(sql, params)

            # If event_company or client_type was saved, update the customer lookup
            if ("event_company" in sent_fields and sent_fields["event_company"]) or \
               ("client_type" in sent_fields and sent_fields["client_type"]):

                customer_row = conn.execute(text("""
                    SELECT oc.customer_guid
                    FROM order_checks oc
                    WHERE oc.order_guid = :order_guid
                      AND oc.customer_guid IS NOT NULL
                    ORDER BY oc.opened_date NULLS LAST
                    LIMIT 1
                """), {"order_guid": order_guid}).first()

                if customer_row and customer_row[0]:
                    # Build dynamic update — only set fields that were sent
                    update_parts = ["last_updated = NOW()"]
                    upsert_params = {"customer_guid": customer_row[0]}

                    if "event_company" in sent_fields and sent_fields["event_company"]:
                        update_parts.append("company_name = EXCLUDED.company_name")
                        upsert_params["company_name"] = sent_fields["event_company"]
                    else:
                        upsert_params["company_name"] = None

                    if "client_type" in sent_fields and sent_fields["client_type"]:
                        update_parts.append("client_type = EXCLUDED.client_type")
                        upsert_params["client_type"] = sent_fields["client_type"]
                    else:
                        upsert_params["client_type"] = None

                    conn.execute(text(f"""
                        INSERT INTO catering_customer_companies
                            (customer_guid, company_name, client_type, last_updated)
                        VALUES
                            (:customer_guid, :company_name, :client_type, NOW())
                        ON CONFLICT (customer_guid) DO UPDATE SET
                            {', '.join(update_parts)}
                    """), upsert_params)

        return jsonify({"status": "ok"})
    except Exception as e:
        logger.error(f"Save failed for {order_guid}: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/schedule/print")
@role_required("admin","catering","store","gm")
def print_view():
    start_str      = request.args.get("start", date.today().strftime("%Y-%m-%d"))
    end_str        = request.args.get("end",   (date.today() + timedelta(days=7)).strftime("%Y-%m-%d"))
    route_filter   = request.args.get("route", "both").lower()
    selected_guids = request.args.getlist("dining_option")
    if "" in selected_guids:
        selected_guids = []

    try:
        start_date = datetime.strptime(start_str, "%Y-%m-%d").date()
        end_date   = datetime.strptime(end_str,   "%Y-%m-%d").date()
    except ValueError:
        start_date = date.today()
        end_date   = date.today() + timedelta(days=7)

    selected_drivers, selected_group_ids = _parse_driver_filter()
    driver_filter = _resolve_driver_filter(selected_drivers, selected_group_ids)

    company, customer, selected_types = _parse_catering_filters()

    selected_locations = _parse_locations()
    grouped = _get_orders(start_date, end_date, selected_guids or None, driver_filter,
                          company, customer, selected_types, selected_locations or None)

    if route_filter != "both":
        grouped = {
            route: locs
            for route, locs in grouped.items()
            if route.lower() == route_filter
        }

    totals = _get_route_totals(grouped)
    eastern = pytz.timezone("America/New_York")
    now_et  = datetime.now(pytz.utc).astimezone(eastern).strftime("%m/%d/%Y %I:%M %p ET")

    # Human-readable description of the driver filter, shown in the print header
    driver_label_parts = []
    if selected_group_ids:
        with engine.connect() as conn:
            group_names = conn.execute(text(
                "SELECT name FROM catering_driver_groups WHERE id = ANY(:ids) ORDER BY LOWER(name)"
            ), {"ids": selected_group_ids}).scalars().all()
        driver_label_parts += [f"{n} (group)" for n in group_names]
    driver_label_parts += ["No driver assigned" if n == NO_DRIVER_FILTER else n
                           for n in selected_drivers]

    return render_template(
        "print.html",
        grouped             = grouped,
        totals              = totals,
        start_date          = start_date.strftime("%m/%d/%Y"),
        end_date            = end_date.strftime("%m/%d/%Y"),
        now                 = now_et,
        route_filter        = route_filter,
        dining_option_guids = selected_guids,
        driver_filter_label = ", ".join(driver_label_parts),
        filter_label        = "; ".join(
            ([f"Location: {_location_label(selected_locations)}"] if selected_locations else []) +
            ([f"Company: {company}"]            if company else []) +
            ([f"Customer: {customer}"]          if customer else []) +
            ([f"Type: {', '.join(selected_types)}"] if selected_types else [])
        ),
    )


@app.route("/map/<order_guid>")
@role_required("admin","catering","store","gm")
def map_view(order_guid):
    """
    Returns JSON with store + delivery coordinates and travel estimate.
    Geocodes delivery address on demand if coordinates are missing,
    then caches the result back to order_delivery_info.
    """
    sql = text("""
        SELECT
            oh.order_guid,
            oh.estimated_fulfillment_date,
            l.location_name,
            l.timezone,
            l.address   AS store_address,
            l.latitude  AS store_lat,
            l.longitude AS store_lon,
            di.address1,
            di.address2,
            di.city,
            di.state,
            di.zip_code,
            di.latitude  AS delivery_lat,
            di.longitude AS delivery_lon,
            oc.customer_first,
            oc.customer_last,
            oc.total_amount

        FROM orders_head oh
        JOIN locations l
            ON oh.location_id::text = l.store_guid::text
        LEFT JOIN order_delivery_info di
            ON di.order_guid = oh.order_guid
        LEFT JOIN LATERAL (
            SELECT customer_first, customer_last, total_amount
            FROM order_checks
            WHERE order_guid = oh.order_guid
            ORDER BY opened_date NULLS LAST, check_guid
            LIMIT 1
        ) oc ON true
        WHERE oh.order_guid = :order_guid
    """)

    with engine.connect() as conn:
        row = conn.execute(sql, {"order_guid": order_guid}).mappings().first()

    if not row:
        return jsonify({"error": "Order not found"}), 404

    row = dict(row)

    parts = [row.get("address1"), row.get("address2"),
             row.get("city"), row.get("state"), row.get("zip_code")]
    delivery_address = ", ".join(p for p in parts if p)

    delivery_lat = row.get("delivery_lat")
    delivery_lon = row.get("delivery_lon")
    geocoded     = False

    if (delivery_lat is None or delivery_lon is None) and delivery_address:
        delivery_lat, delivery_lon = _geocode_address(delivery_address)
        if delivery_lat and delivery_lon:
            geocoded = True
            _cache_coordinates(order_guid, delivery_lat, delivery_lon)

    store_lat = row.get("store_lat")
    store_lon = row.get("store_lon")

    travel_minutes = None
    distance_miles = None
    route_geojson  = None

    if all(v is not None for v in [store_lat, store_lon, delivery_lat, delivery_lon]):
        route_geojson, distance_miles, travel_minutes = _get_ors_route(
            float(store_lat), float(store_lon),
            float(delivery_lat), float(delivery_lon)
        )
        if travel_minutes is None:
            logger.info(f"[MAP] Using Haversine fallback for order {order_guid}")
            print(f"[MAP] Using Haversine fallback for order {order_guid}")
            travel_minutes = _estimate_travel_minutes(
                float(store_lat), float(store_lon),
                float(delivery_lat), float(delivery_lon)
            )
            distance_miles = round(
                _haversine_miles(
                    float(store_lat), float(store_lon),
                    float(delivery_lat), float(delivery_lon)
                ) * 1.25, 1
            )
        else:
            logger.info(f"[MAP] Using ORS route for order {order_guid}")
            print(f"[MAP] Using ORS route for order {order_guid}")
    else:
        logger.warning(f"[MAP] Missing coordinates for order {order_guid}")

    efd = row.get("estimated_fulfillment_date")
    if efd and efd.tzinfo is not None:
        tz  = pytz.timezone(row.get("timezone") or "America/New_York")
        efd = efd.astimezone(tz)

    return jsonify({
        "order_guid":     order_guid,
        "display_date":   f"{efd.month}/{efd.day}" if efd else "",
        "customer":       f"{row.get('customer_first') or ''} {row.get('customer_last') or ''}".strip(),
        "total":          _fmt(row.get("total_amount")),
        "store": {
            "name":    row.get("location_name"),
            "address": row.get("store_address"),
            "lat":     float(store_lat) if store_lat else None,
            "lon":     float(store_lon) if store_lon else None,
        },
        "delivery": {
            "address":  delivery_address,
            "lat":      float(delivery_lat) if delivery_lat else None,
            "lon":      float(delivery_lon) if delivery_lon else None,
            "geocoded": geocoded,
        },
        "travel_minutes": travel_minutes,
        "distance_miles": distance_miles,
        "route_geojson":  route_geojson,
        "routed":         route_geojson is not None,
    })


@app.route("/store")
@role_required("admin","catering","store","gm")
def store():
    today     = date.today()
    start_str = request.args.get("start", today.strftime("%Y-%m-%d"))
    end_str   = request.args.get("end",   (today + timedelta(days=7)).strftime("%Y-%m-%d"))

    try:
        start_date = datetime.strptime(start_str, "%Y-%m-%d").date()
        end_date   = datetime.strptime(end_str,   "%Y-%m-%d").date()
    except ValueError:
        start_date = today
        end_date   = today + timedelta(days=7)

    locations      = _get_store_locations_for_user(g.user)
    dining_options = _get_dining_options()

    # Default dining option to Catering- Delivery
    default_dining = next((d["guid"] for d in dining_options if d["name"] == "Catering- Delivery"), "")
    selected_dining_guids  = request.args.getlist("dining_option")

    if not selected_dining_guids or selected_dining_guids == [""]:
        selected_dining_guids = [default_dining] if default_dining else []
    if "" in selected_dining_guids:
        selected_dining_guids = []

    # For store role users — auto-apply their location, ignore URL params
    if "store" in g.user["roles"] and not any(r in g.user["roles"] for r in ["admin", "catering", "gm"]):
        selected_locations = [l["guid"] for l in locations]
    else:
        selected_locations = request.args.getlist("location")

    company, customer, selected_types = _parse_catering_filters()

    grouped = _get_store_orders(
        start_date, end_date,
        selected_locations or None,
        selected_dining_guids or None,
        company, customer, selected_types,
    )

    # Grand total
    grand_total = _fmt(sum(
        float(o.get("total_amount") or 0)
        for data in grouped.values()
        for o in data["orders"]
    ))

    # Collect all order guids for notification and attachment checks
    all_guids       = [o["order_guid"] for data in grouped.values() for o in data["orders"]]
    unread          = _get_unread_notifications(all_guids, g.user["username"])
    has_attachments = _get_orders_with_attachments(all_guids)
    all_printed     = _get_orders_printed_by_store(all_guids)

    return render_template(
        "store.html",
        grouped               = grouped,
        grand_total           = grand_total,
        start_date            = start_date.strftime("%Y-%m-%d"),
        end_date              = end_date.strftime("%Y-%m-%d"),
        locations             = locations,
        selected_locations    = selected_locations,
        dining_options        = dining_options,
        dining_option_guids   = selected_dining_guids,
        company               = company,
        customer              = customer,
        selected_types        = selected_types,
        client_types          = _get_client_types(),
        drivers_by_location   = _get_drivers_by_location(),
        unread_notifications  = unread,
        has_attachments       = has_attachments,
        all_printed           = all_printed,
    )


@app.route("/store/print")
@role_required("admin","catering","store","gm")
def store_print():
    start_str = request.args.get("start", date.today().strftime("%Y-%m-%d"))
    end_str   = request.args.get("end",   (date.today() + timedelta(days=7)).strftime("%Y-%m-%d"))

    try:
        start_date = datetime.strptime(start_str, "%Y-%m-%d").date()
        end_date   = datetime.strptime(end_str,   "%Y-%m-%d").date()
    except ValueError:
        start_date = date.today()
        end_date   = date.today() + timedelta(days=7)

    selected_locations    = request.args.getlist("location")
    selected_dining_guids = request.args.getlist("dining_option")
    if "" in selected_dining_guids:
        selected_dining_guids = []

    company, customer, selected_types = _parse_catering_filters()

    grouped = _get_store_orders(
        start_date, end_date,
        selected_locations or None,
        selected_dining_guids or None,
        company, customer, selected_types,
    )

    grand_total = _fmt(sum(
        float(o.get("total_amount") or 0)
        for data in grouped.values()
        for o in data["orders"]
    ))

    eastern = pytz.timezone("America/New_York")
    now_et  = datetime.now(pytz.utc).astimezone(eastern).strftime("%m/%d/%Y %I:%M %p ET")

    return render_template(
        "store_print.html",
        grouped            = grouped,
        grand_total        = grand_total,
        start_date         = start_date.strftime("%m/%d/%Y"),
        end_date           = end_date.strftime("%m/%d/%Y"),
        now                = now_et,
    )


###Drivers###
@app.route("/drivers")
@role_required("admin","catering")
def manage_drivers():
    """Render the driver management console."""
    # 1. Fetch all locations for both assignments AND profile dropdown tracking
    with engine.connect() as conn:
        loc_rows = conn.execute(text("""
            SELECT store_guid::text AS guid, location_name AS name, route
            FROM locations
            ORDER BY location_name
        """)).mappings().all()
        locations_list = [dict(r) for r in loc_rows]  # converted to plain dicts

    # 2. Fetch all drivers with their fields
    with engine.connect() as conn:
        drivers_rows = conn.execute(text("""
            SELECT id, full_name, first_name, last_name, nickname,
                   has_id, gender, dob, state, location, route, active,
                   has_auth, has_mvr, license_number, last_completed
            FROM catering_drivers
            ORDER BY active DESC, full_name ASC
        """)).mappings().all()

        # Convert RowMappings into JSON-serializable plain dictionaries
        # Dates must be converted to strings for tojson to work in the template
        drivers_list = []
        for r in drivers_rows:
            d = dict(r)
            d["dob"]            = to_date_str(d.get("dob"))
            d["last_completed"] = to_date_str(d.get("last_completed"))
            drivers_list.append(d)

        # 3. Fetch all current driver-location assignments
        assignment_rows = conn.execute(text("""
            SELECT driver_id, store_guid::text AS store_guid
            FROM catering_driver_locations
        """)).mappings().all()

        # 4. Driver groups and which drivers belong to which
        group_rows = conn.execute(text("""
            SELECT id, name FROM catering_driver_groups ORDER BY LOWER(name)
        """)).mappings().all()
        membership_rows = conn.execute(text("""
            SELECT driver_id, group_id FROM catering_driver_group_members
        """)).mappings().all()

    assignments = {}
    for row in assignment_rows:
        assignments.setdefault(row["driver_id"], []).append(row["store_guid"])

    groups_list   = [dict(r) for r in group_rows]
    driver_groups = {}
    for row in membership_rows:
        driver_groups.setdefault(row["driver_id"], []).append(row["group_id"])

    return render_template(
        "drivers.html",
        drivers=drivers_list,  # Pass the serializable list of plain dicts
        locations=locations_list,
        assignments=assignments,
        groups=groups_list,
        driver_groups=driver_groups,
    )


@app.route("/drivers/save", methods=["POST"])
@role_required("admin","catering")
def save_driver():
    """Create or update a driver profile."""
    data = request.get_json(force=True)
    driver_id = data.get("id")

    def parse_date(val):
        if not val or str(val).strip() == "": return None
        try:
            return datetime.strptime(val.strip(), "%Y-%m-%d").date()
        except ValueError:
            return None

    params = {
        "full_name": data.get("full_name"),
        "first_name": data.get("first_name") or None,
        "last_name": data.get("last_name") or None,
        "nickname": data.get("nickname") or None,
        "has_id": bool(data.get("has_id")),
        "gender": data.get("gender") or None,
        "dob": parse_date(data.get("dob")),
        "state": data.get("state") or None,
        "location": data.get("location") or None,
        "route": data.get("route") or None,
        "active": bool(data.get("active", True)),
        "has_auth": bool(data.get("has_auth")),
        "has_mvr": bool(data.get("has_mvr")),
        "license_number": data.get("license_number") or None,
        "last_completed": parse_date(data.get("last_completed"))
    }

    if driver_id:
        # Update existing driver
        params["id"] = int(driver_id)
        sql = text("""
            UPDATE catering_drivers SET
                full_name = :full_name, first_name = :first_name, last_name = :last_name, nickname = :nickname,
                has_id = :has_id, gender = :gender, dob = :dob, state = :state, location = :location,
                route = :route, active = :active, has_auth = :has_auth, has_mvr = :has_mvr,
                license_number = :license_number, last_completed = :last_completed
            WHERE id = :id
        """)
    else:
        # Create new driver
        sql = text("""
            INSERT INTO catering_drivers (
                full_name, first_name, last_name, nickname, has_id, gender, dob, state,
                location, route, active, has_auth, has_mvr, license_number, last_completed
            ) VALUES (
                :full_name, :first_name, :last_name, :nickname, :has_id, :gender, :dob, :state,
                :location, :route, :active, :has_auth, :has_mvr, :license_number, :last_completed
            ) RETURNING id
        """)

    try:
        with engine.begin() as conn:
            result = conn.execute(sql, params)
            if not driver_id:
                driver_id = result.scalar()
        return jsonify({"status": "ok", "driver_id": driver_id})
    except Exception as e:
        logger.error(f"Failed to save driver: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/drivers/save_locations", methods=["POST"])
@role_required("admin","catering")
def save_driver_locations():
    """Sync locations assigned to a driver."""
    data = request.get_json(force=True)
    driver_id = data.get("driver_id")
    store_guids = data.get("store_guids", [])  # List of UUID strings

    if not driver_id:
        return jsonify({"status": "error", "message": "Missing driver_id"}), 400

    try:
        with engine.begin() as conn:
            # Clear old locations
            conn.execute(text("DELETE FROM catering_driver_locations WHERE driver_id = :id"), {"id": driver_id})
            # Insert new selections
            if store_guids:
                ins_sql = text("INSERT INTO catering_driver_locations (driver_id, store_guid) VALUES (:id, :guid)")
                for guid in store_guids:
                    conn.execute(ins_sql, {"id": driver_id, "guid": guid})
        return jsonify({"status": "ok"})
    except Exception as e:
        logger.error(f"Failed to save driver locations: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/drivers/groups/save", methods=["POST"])
@role_required("admin","catering")
def save_driver_group():
    """Create a driver group, or rename one when an id is supplied."""
    data     = request.get_json(force=True)
    name     = (data.get("name") or "").strip()
    group_id = data.get("id")

    if not name:
        return jsonify({"status": "error", "message": "Group name is required."}), 400
    if len(name) > 60:
        return jsonify({"status": "error", "message": "Group name is too long (60 max)."}), 400

    try:
        with engine.begin() as conn:
            if group_id:
                group_id  = int(group_id)
                duplicate = conn.execute(text("""
                    SELECT 1 FROM catering_driver_groups
                    WHERE LOWER(name) = LOWER(:name) AND id <> :id
                """), {"name": name, "id": group_id}).first()
                if not duplicate:
                    conn.execute(text("UPDATE catering_driver_groups SET name = :name WHERE id = :id"),
                                 {"name": name, "id": group_id})
            else:
                duplicate = conn.execute(text("""
                    SELECT 1 FROM catering_driver_groups WHERE LOWER(name) = LOWER(:name)
                """), {"name": name}).first()
                if not duplicate:
                    group_id = conn.execute(text("""
                        INSERT INTO catering_driver_groups (name) VALUES (:name) RETURNING id
                    """), {"name": name}).scalar()
        if duplicate:
            return jsonify({"status": "error",
                            "message": f'A group named "{name}" already exists.'}), 409
        return jsonify({"status": "ok", "id": group_id, "name": name})
    except Exception as e:
        logger.error(f"Failed to save driver group: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/drivers/groups/delete", methods=["POST"])
@role_required("admin","catering")
def delete_driver_group():
    """Delete a group. Drivers are untouched; they just lose the membership."""
    data     = request.get_json(force=True)
    group_id = data.get("id")
    if not group_id:
        return jsonify({"status": "error", "message": "Missing id"}), 400
    try:
        with engine.begin() as conn:
            conn.execute(text("DELETE FROM catering_driver_groups WHERE id = :id"),
                         {"id": int(group_id)})
        return jsonify({"status": "ok"})
    except Exception as e:
        logger.error(f"Failed to delete driver group: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/drivers/save_groups", methods=["POST"])
@role_required("admin","catering")
def save_driver_groups():
    """Replace the set of groups a driver belongs to."""
    data      = request.get_json(force=True)
    driver_id = data.get("driver_id")
    if not driver_id:
        return jsonify({"status": "error", "message": "Missing driver_id"}), 400

    try:
        group_ids = [int(g) for g in (data.get("group_ids") or [])]
    except (TypeError, ValueError):
        return jsonify({"status": "error", "message": "Invalid group ids"}), 400

    try:
        with engine.begin() as conn:
            conn.execute(text("DELETE FROM catering_driver_group_members WHERE driver_id = :d"),
                         {"d": int(driver_id)})
            # Selecting from the groups table skips any group deleted in another tab
            saved = conn.execute(text("""
                INSERT INTO catering_driver_group_members (driver_id, group_id)
                SELECT :d, id FROM catering_driver_groups WHERE id = ANY(:gids)
                RETURNING group_id
            """), {"d": int(driver_id), "gids": group_ids}).scalars().all()
        return jsonify({"status": "ok", "group_ids": sorted(saved)})
    except Exception as e:
        logger.error(f"Failed to save driver groups: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/drivers/print")
@role_required("admin","catering")
def print_drivers():
    include_inactive = request.args.get("inactive", "false").lower() == "true"

    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT
                cd.full_name,
                cd.nickname,
                cd.location,
                cd.has_id,
                cd.has_auth,
                cd.has_mvr,
                cd.last_completed,
                cd.active
            FROM catering_drivers cd
            WHERE cd.active = TRUE OR :include_inactive
            ORDER BY cd.location, cd.full_name
        """), {"include_inactive": include_inactive}).mappings().all()

    # Group by location
    grouped = {}
    for row in rows:
        loc = row["location"] or "Unassigned"
        if loc not in grouped:
            grouped[loc] = []
        d = dict(row)
        d["last_completed"] = to_date_str(d.get("last_completed"))
        grouped[loc].append(d)

    eastern = pytz.timezone("America/New_York")
    now_et  = datetime.now(pytz.utc).astimezone(eastern).strftime("%m/%d/%Y %I:%M %p ET")

    return render_template(
        "drivers_print.html",
        grouped          = grouped,
        include_inactive = include_inactive,
        now              = now_et,
    )




# ── SharePoint / Graph API helpers ────────────────────────────────────────────

# SharePoint token cache
_sp_token_cache = {"token": None, "expires_at": 0}

def _get_graph_token():
    """Get an app-level OAuth token, cached until near expiry."""
    import time
    now = time.time()
    if _sp_token_cache["token"] and now < _sp_token_cache["expires_at"] - 60:
        return _sp_token_cache["token"]

    resp = http_requests.post(
        f"https://login.microsoftonline.com/{SP_TENANT_ID}/oauth2/v2.0/token",
        data={
            "grant_type":    "client_credentials",
            "client_id":     SP_CLIENT_ID,
            "client_secret": SP_CLIENT_SECRET,
            "scope":         "https://graph.microsoft.com/.default",
        }
    )
    resp.raise_for_status()
    result = resp.json()
    _sp_token_cache["token"]      = result["access_token"]
    _sp_token_cache["expires_at"] = now + result.get("expires_in", 3600)
    return _sp_token_cache["token"]


def _sp_upload(order_guid, filename, file_bytes, kind="pre"):
    """
    Upload a file to SharePoint under Catering Attachments/{order_guid}/filename.
    Post-order review documents go in a post-review/ subfolder of the same order folder.
    Uses a unique prefix on the SharePoint filename to prevent path collisions.
    Returns the Graph API item ID.
    """
    import uuid
    token   = _get_graph_token()
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/octet-stream"}

    # Unique name in SharePoint to prevent cross-order collisions
    unique_prefix = uuid.uuid4().hex[:8]
    sp_name       = f"{unique_prefix}_{filename}"
    subfolder     = "post-review/" if kind == "post" else ""
    path          = f"Catering Attachments/{order_guid}/{subfolder}{sp_name}"
    url           = f"https://graph.microsoft.com/v1.0/drives/{SP_DRIVE_ID}/root:/{path}:/content"

    resp = http_requests.put(url, headers=headers, data=file_bytes)
    resp.raise_for_status()
    return resp.json()["id"]


def _sp_download(sharepoint_id):
    """
    Download a file from SharePoint by item ID.
    Returns (filename, content_bytes, mime_type).
    """
    token   = _get_graph_token()
    headers = {"Authorization": f"Bearer {token}"}

    # Get file metadata first
    meta_url  = f"https://graph.microsoft.com/v1.0/drives/{SP_DRIVE_ID}/items/{sharepoint_id}"
    meta_resp = http_requests.get(meta_url, headers=headers)
    meta_resp.raise_for_status()
    meta      = meta_resp.json()
    filename  = meta.get("name", "attachment")
    mime      = meta.get("file", {}).get("mimeType", "application/octet-stream")

    # Download content
    dl_url    = meta["@microsoft.graph.downloadUrl"]
    dl_resp   = http_requests.get(dl_url)
    dl_resp.raise_for_status()
    return filename, dl_resp.content, mime


def _sp_delete(sharepoint_id):
    """Delete a file from SharePoint by item ID."""
    token   = _get_graph_token()
    headers = {"Authorization": f"Bearer {token}"}
    url     = f"https://graph.microsoft.com/v1.0/drives/{SP_DRIVE_ID}/items/{sharepoint_id}"
    resp    = http_requests.delete(url, headers=headers)
    resp.raise_for_status()


# ── Attachment kinds ──────────────────────────────────────────────────────────
# order_attachments.kind:
#   'pre'  = documents attached before the order (the original feature)
#   'post' = post-order review documents
# Counts, dots, print tracking and notifications are all 'pre'-only.

ATTACHMENT_KINDS = ("pre", "post")
ATTACHMENT_UPLOAD_TYPES = {
    "pre":  {".pdf"},
    "post": {".pdf", ".jpg", ".jpeg", ".png"},
}
ATTACHMENT_MIME = {
    ".pdf":  "application/pdf",
    ".jpg":  "image/jpeg",
    ".jpeg": "image/jpeg",
    ".png":  "image/png",
}


def _attachment_kind():
    """Read ?kind= from the request ('pre' by default); 400 on anything else."""
    kind = (request.args.get("kind") or "pre").lower()
    if kind not in ATTACHMENT_KINDS:
        abort(400)
    return kind


def _file_matches_type(ext, data):
    """Cheap content check so a renamed file can't pass as a PDF/JPG/PNG."""
    if ext == ".pdf":
        return b"%PDF" in data[:1024]
    if ext in (".jpg", ".jpeg"):
        return data[:3] == b"\xff\xd8\xff"
    if ext == ".png":
        return data[:8] == b"\x89PNG\r\n\x1a\n"
    return False


def _user_can_view_order(order_guid):
    """
    True if the current user may see this order: admin/catering/gm see everything,
    store users only orders at their own location(s).
    """
    if any(r in g.user["roles"] for r in ("admin", "catering", "gm")):
        return True
    with engine.connect() as conn:
        loc = conn.execute(text(
            "SELECT location_id::text FROM orders_head WHERE order_guid = :g"
        ), {"g": order_guid}).scalar()
    if not loc:
        return False
    return loc in {l["guid"] for l in _get_store_locations_for_user(g.user)}


# ── Attachment DB helpers ─────────────────────────────────────────────────────

def _get_attachments(order_guid, kind="pre"):
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT id, filename, uploaded_by,
                   uploaded_at AT TIME ZONE 'America/New_York' AS uploaded_at,
                   printed_log
            FROM order_attachments
            WHERE order_guid = :order_guid AND kind = :kind
            ORDER BY uploaded_at DESC
        """), {"order_guid": order_guid, "kind": kind}).mappings().all()
    return [dict(r) for r in rows]


def _get_unread_notifications(order_guids, user_email):
    """
    Returns set of order_guids that have unread notifications for this user.
    """
    if not order_guids:
        return set()
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT DISTINCT order_guid
            FROM order_notifications
            WHERE order_guid = ANY(:guids)
              AND NOT (:email = ANY(seen_by))
        """), {"guids": list(order_guids), "email": user_email}).mappings().all()
    return {r["order_guid"] for r in rows}


def _get_orders_with_attachments(order_guids):
    """Returns set of order_guids that have at least one pre-order attachment."""
    if not order_guids:
        return set()
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT DISTINCT order_guid
            FROM order_attachments
            WHERE order_guid = ANY(:guids) AND kind = 'pre'
        """), {"guids": list(order_guids)}).mappings().all()
    return {r["order_guid"] for r in rows}


def _get_orders_printed_by_store(order_guids):
    """
    Returns set of order_guids where every attachment has at least one entry
    in printed_log (i.e. the store has printed all docs for that order).
    Only orders that actually have attachments are considered.
    """
    if not order_guids:
        return set()
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT order_guid
            FROM order_attachments
            WHERE order_guid = ANY(:guids) AND kind = 'pre'
            GROUP BY order_guid
            HAVING COUNT(*) > 0
               AND COUNT(*) = COUNT(CASE WHEN jsonb_array_length(printed_log) > 0 THEN 1 END)
        """), {"guids": list(order_guids)}).mappings().all()
    return {r["order_guid"] for r in rows}


def _create_notification(order_guid, change_type):
    with engine.begin() as conn:
        conn.execute(text("""
            INSERT INTO order_notifications (order_guid, change_type, changed_by)
            VALUES (:order_guid, :change_type, :changed_by)
        """), {
            "order_guid":  order_guid,
            "change_type": change_type,
            "changed_by":  g.user["username"],
        })


def _mark_seen(order_guid):
    email = g.user["username"]
    with engine.begin() as conn:
        conn.execute(text("""
            UPDATE order_notifications
            SET seen_by = array_append(seen_by, :email)
            WHERE order_guid = :order_guid
              AND NOT (:email = ANY(seen_by))
        """), {"order_guid": order_guid, "email": email})


# ── Attachment routes ─────────────────────────────────────────────────────────

@app.route("/attachments/<order_guid>")
@role_required("admin", "catering", "gm", "store")
def list_attachments(order_guid):
    kind = _attachment_kind()
    # Review documents: a store user may only see their own location's orders
    if kind == "post" and not _user_can_view_order(order_guid):
        abort(403)
    attachments = _get_attachments(order_guid, kind)
    eastern = pytz.timezone("America/New_York")
    for a in attachments:
        if a.get("uploaded_at"):
            a["uploaded_at"] = a["uploaded_at"].strftime("%m/%d/%Y %I:%M %p")
        # Build a human-readable list for the popover — JS just renders these strings
        log = a.get("printed_log") or []
        formatted = []
        for entry in log:
            try:
                dt = datetime.strptime(entry["printed_at"], "%Y-%m-%d %H:%M:%S")
                dt = eastern.localize(dt)
                # No %-m / %-I here: those directives don't exist on Windows
                label = f"{dt.month}/{dt.day}/{dt.year} {dt.strftime('%I:%M %p').lstrip('0')} ET"
            except Exception:
                label = entry.get("printed_at", "")
            formatted.append({"email": entry["email"], "printed_at": label})
        a["printed_log"] = formatted
    return jsonify({"attachments": attachments})


@app.route("/attachments/<order_guid>/upload", methods=["POST"])
@role_required("admin", "catering")
def upload_attachment(order_guid):
    kind = _attachment_kind()

    if "file" not in request.files:
        return jsonify({"status": "error", "message": "No file provided"}), 400

    f = request.files["file"]
    if not f.filename:
        return jsonify({"status": "error", "message": "No filename"}), 400

    # Check allowed types — PDF for pre-order; PDF/JPG/PNG for post-order reviews
    allowed = ATTACHMENT_UPLOAD_TYPES[kind]
    ext     = os.path.splitext(f.filename)[1].lower()
    if ext not in allowed:
        message = ("Only PDF files are allowed" if kind == "pre"
                   else "Only PDF, JPG or PNG files are allowed")
        return jsonify({"status": "error", "message": message}), 400

    # Check file size
    file_bytes = f.read()
    if len(file_bytes) > SP_MAX_BYTES:
        return jsonify({"status": "error", "message": "File exceeds 25MB limit"}), 400

    # Review documents: confirm the contents match the extension
    if kind == "post" and not _file_matches_type(ext, file_bytes):
        return jsonify({
            "status":  "error",
            "message": f'"{f.filename}" is not a valid {ext.lstrip(".").upper()} file.'
        }), 400

    # Check for duplicate filename on this order (within the same kind)
    with engine.connect() as conn:
        existing = conn.execute(text("""
            SELECT id FROM order_attachments
            WHERE order_guid = :order_guid AND filename = :filename AND kind = :kind
        """), {"order_guid": order_guid, "filename": f.filename, "kind": kind}).first()

    if existing:
        return jsonify({
            "status":  "error",
            "message": f'A file named "{f.filename}" is already attached to this order.'
        }), 400

    try:
        sp_id = _sp_upload(order_guid, f.filename, file_bytes, kind)
    except Exception as e:
        logger.error(f"SharePoint upload failed: {e}")
        return jsonify({"status": "error", "message": "Upload to SharePoint failed"}), 500

    with engine.begin() as conn:
        conn.execute(text("""
            INSERT INTO order_attachments (order_guid, filename, sharepoint_id, uploaded_by, kind)
            VALUES (:order_guid, :filename, :sharepoint_id, :uploaded_by, :kind)
        """), {
            "order_guid":    order_guid,
            "filename":      f.filename,
            "sharepoint_id": sp_id,
            "uploaded_by":   g.user["username"],
            "kind":          kind,
        })

    if kind == "pre":                       # review documents raise no alerts
        _create_notification(order_guid, "file_attached")
    return jsonify({"status": "ok"})


@app.route("/attachments/<int:attachment_id>/download")
@role_required("admin", "catering", "gm", "store")
def download_attachment(attachment_id):
    with engine.connect() as conn:
        row = conn.execute(text("""
            SELECT filename, sharepoint_id, order_guid, kind
            FROM order_attachments WHERE id = :id
        """), {"id": attachment_id}).mappings().first()

    if not row:
        abort(404)

    # Review documents: a store user may only open their own location's files
    if row["kind"] == "post" and not _user_can_view_order(row["order_guid"]):
        abort(403)

    try:
        filename, content, mime = _sp_download(row["sharepoint_id"])
    except Exception as e:
        logger.error(f"SharePoint download failed: {e}")
        abort(500)

    # Serve with the type that matches the file (pre-order files are all PDFs)
    ext = os.path.splitext(row["filename"])[1].lower()
    return Response(
        content,
        mimetype=ATTACHMENT_MIME.get(ext, "application/pdf"),
        headers={
            "Content-Disposition": f'inline; filename="{row["filename"]}"',
            "X-Content-Type-Options": "nosniff",
        }
    )


@app.route("/attachments/<int:attachment_id>/printed", methods=["POST"])
@role_required("admin", "catering", "gm", "store")
def mark_attachment_printed(attachment_id):
    """Record first print per user. Only records if current user hasn't printed it before."""
    with engine.connect() as conn:
        row = conn.execute(text("""
            SELECT oa.id, oa.printed_log, oa.kind, oh.location_id::text
            FROM order_attachments oa
            JOIN orders_head oh ON oh.order_guid = oa.order_guid
            WHERE oa.id = :id
        """), {"id": attachment_id}).mappings().first()

    if not row:
        abort(404)

    # Print tracking is a pre-order feature; review documents are never recorded
    if row["kind"] != "pre":
        return jsonify({"status": "ok", "recorded": False})

    # Look up the store's contact_email
    with engine.connect() as conn:
        contact_email = conn.execute(text("""
            SELECT contact_email FROM locations WHERE store_guid::text = :loc_id
        """), {"loc_id": row["location_id"]}).scalar()

    # Only record if the current user IS the store
    current_email = g.user["username"]
    if not contact_email or current_email.lower() != contact_email.lower():
        return jsonify({"status": "ok", "recorded": False})

    # Check if this user has already printed it
    import json as _json
    printed_log = row["printed_log"] or []
    already_printed = any(e["email"] == current_email for e in printed_log)
    if already_printed:
        return jsonify({"status": "ok", "recorded": False, "printed_log": printed_log})

    # Append this user's first print
    with engine.begin() as conn:
        updated_log = conn.execute(text("""
            UPDATE order_attachments
            SET printed_log = printed_log || jsonb_build_object(
                'email', :email,
                'printed_at', to_char(NOW() AT TIME ZONE 'America/New_York', 'YYYY-MM-DD HH24:MI:SS')
            )::jsonb
            WHERE id = :id
            RETURNING printed_log
        """), {"id": attachment_id, "email": current_email}).scalar()

    return jsonify({"status": "ok", "recorded": True, "printed_log": updated_log})


@app.route("/attachments/<int:attachment_id>/delete", methods=["POST"])
@role_required("admin", "catering")
def delete_attachment(attachment_id):
    with engine.connect() as conn:
        row = conn.execute(text("""
            SELECT order_guid, sharepoint_id, kind
            FROM order_attachments WHERE id = :id
        """), {"id": attachment_id}).mappings().first()

    if not row:
        abort(404)

    try:
        _sp_delete(row["sharepoint_id"])
    except Exception as e:
        logger.error(f"SharePoint delete failed: {e}")
        return jsonify({"status": "error", "message": "Failed to delete from SharePoint"}), 500

    with engine.begin() as conn:
        conn.execute(text(
            "DELETE FROM order_attachments WHERE id = :id"
        ), {"id": attachment_id})

    if row["kind"] == "pre":                # review documents raise no alerts
        _create_notification(row["order_guid"], "file_deleted")
    return jsonify({"status": "ok"})


# ── Notification routes ───────────────────────────────────────────────────────

@app.route("/notifications/<order_guid>/seen", methods=["POST"])
@role_required("admin", "catering", "gm", "store")
def mark_notification_seen(order_guid):
    _mark_seen(order_guid)
    return jsonify({"status": "ok"})





# ── Toast Order Detail ────────────────────────────────────────────────────────

TOAST_API_BASE = "https://ws-api.toasttab.com"
EASTERN = pytz.timezone("America/New_York")

import platform
DATE_FMT = "%#m/%#d/%y, %#I:%M %p" if platform.system() == "Windows" else "%-m/%-d/%y, %-I:%M %p"


def _get_toast_token():
    # api_tokens holds one row per service (e.g. 'toast', 'toast_menu_sync'); always use
    # the main Toast token, never whichever row Postgres happens to return first.
    with engine.connect() as conn:
        row = conn.execute(text("""
            SELECT access_token
            FROM api_tokens
            WHERE service_name = 'toast'
            LIMIT 1
        """)).first()
    if not row:
        abort(503)
    return row[0]


def _fetch_toast(path, token, location_id):
    resp = http_requests.get(
        f"{TOAST_API_BASE}{path}",
        headers={
            "Authorization": f"Bearer {token}",
            "Toast-Restaurant-External-ID": location_id,
        },
        timeout=15,
    )
    if resp.status_code == 404:
        return None
    resp.raise_for_status()
    return resp.json()


def _fetch_employee_name(guid, token, location_id):
    """Fetch a single employee name by GUID. Returns empty string if not found."""
    if not guid:
        return ""
    emp = _fetch_toast(f"/labor/v1/employees/{guid}", token, location_id)
    if not emp:
        return ""
    return " ".join(filter(None, [emp.get("firstName"), emp.get("lastName")]))


def _fmt_money(val):
    try:
        return f"${float(val or 0):,.2f}"
    except (TypeError, ValueError):
        return "$0.00"


def _fmt_date(iso):
    if not iso or str(iso).startswith("1970"):
        return ""
    try:
        iso = str(iso).split("+")[0].split("Z")[0]
        dt = datetime.strptime(iso[:26], "%Y-%m-%dT%H:%M:%S.%f").replace(tzinfo=pytz.utc).astimezone(EASTERN)
        return dt.strftime(DATE_FMT)
    except Exception:
        return str(iso)


def _fmt_biz_date(bd):
    s = str(bd or "")
    return f"{s[4:6]}/{s[6:8]}/{s[:4]}" if len(s) == 8 else s or "—"


def _collect_mods(modifiers, depth=0):
    """Recursively collect modifier display info with depth for HTML indentation."""
    parts = []
    for m in modifiers:
        if not m.get("displayName") or m.get("optionGroup") is None:
            continue
        name  = m.get("displayName", "")
        price = m.get("price") or 0
        mode  = m.get("optionGroupPricingMode") or ""
        parts.append({
            "name":  f"{name} (+{_fmt_money(price)})" if price and mode == "ADJUSTS_PRICE" else name,
            "depth": depth,
        })
        if m.get("modifiers"):
            parts.extend(_collect_mods(m["modifiers"], depth + 1))
    return parts


def _process_order(raw, server_name="", rc_name="", opened_by_names=None, location_name="", approver_names=None, dining_option=""):
    """Transform raw Toast API order dict into clean template context."""
    if opened_by_names is None:
        opened_by_names = {}
    if approver_names is None:
        approver_names = {}

    checks_raw  = raw.get("checks") or []
    first_check = checks_raw[0] if checks_raw else {}
    voided      = raw.get("voided", False)
    pay_status  = first_check.get("paymentStatus") or ""

    if voided:
        status_label, status_cls = "Voided", "voided"
    elif pay_status in ("CLOSED", "CAPTURED"):
        status_label, status_cls = "Closed", "closed"
    elif pay_status == "OPEN":
        status_label, status_cls = "Open", "open"
    else:
        status_label, status_cls = pay_status.replace("_", " ").title() or "—", "neutral"

    # Delivery info
    di       = raw.get("deliveryInfo") or {}
    delivery = None
    if di:
        parts   = [di.get("address1"), di.get("address2"),
                   di.get("city"), di.get("state"), di.get("zipCode")]
        address = ", ".join(p for p in parts if p)
        delivery = {
            "address":        address,
            "notes":          di.get("notes") or "",
            "delivery_state": (di.get("deliveryState") or "").replace("_", " ").title(),
            "delivered_date": _fmt_date(di.get("deliveredDate")),
        }

    # Process checks
    checks = []
    for chk in checks_raw:
        if chk.get("deleted"):
            continue
        chk_voided = chk.get("voided", False)
        chk_status = chk.get("paymentStatus") or ""

        if chk_voided:
            chk_status_label, chk_status_cls = "Voided", "voided"
        elif chk_status in ("CLOSED", "CAPTURED"):
            chk_status_label, chk_status_cls = "Closed", "closed"
        elif chk_status == "OPEN":
            chk_status_label, chk_status_cls = "Open", "open"
        else:
            chk_status_label, chk_status_cls = chk_status.replace("_", " ").title() or "—", "neutral"

        # Customer
        cust      = chk.get("customer") or {}
        cust_name = " ".join(filter(None, [cust.get("firstName"), cust.get("lastName")]))
        phone     = cust.get("phone") or ""
        if phone and len(phone) == 10:
            phone = f"+1 {phone[:3]}-{phone[3:6]}-{phone[6:]}"

        # Opened by — resolved from lookup dict passed in from route
        check_guid  = chk.get("guid") or ""
        opened_by   = opened_by_names.get(check_guid, "")

        # Financials
        subtotal  = chk.get("amount") or 0
        tax       = chk.get("taxAmount") or 0
        total     = chk.get("totalAmount") or 0
        tip       = sum(p.get("tipAmount") or 0 for p in chk.get("payments", []))
        gratuity  = sum(
            sc.get("chargeAmount") or 0
            for sc in chk.get("appliedServiceCharges", [])
            if sc.get("gratuity")
        )
        disc_total = (
            sum(float(d.get("discountAmount") or 0)
                for s in chk.get("selections", [])
                for d in s.get("appliedDiscounts", [])
                if d.get("processingState") != 'VOID')
            + sum(float(d.get("discountAmount") or 0)
                  for d in chk.get("appliedDiscounts", [])
                  if d.get("processingState") != 'VOID')
        )
        pre_disc_total = sum(
            sel.get("preDiscountPrice") or 0
            for sel in chk.get("selections", [])
            if not sel.get("deleted")
            and not sel.get("voided")
            and sel.get("optionGroup") is None
        )

        # Items — top-level selections only
        sel_list = []
        for sel in chk.get("selections", []):
            if sel.get("optionGroup") is not None:
                continue

            mods = _collect_mods(sel.get("modifiers", []))
            notes = [
                m.get("displayName", "")
                for m in sel.get("modifiers", [])
                if m.get("displayName")
                and m.get("optionGroup") is None
            ]

            item_disc = sum(
                float(d.get("discountAmount") or 0)
                for d in sel.get("appliedDiscounts", [])
                if d.get("processingState") != 'VOID'
            )

            qty            = sel.get("quantity") or 1
            qty_display    = int(qty) if qty == int(qty) else qty
            unit_price     = sel.get("receiptLinePrice") or 0
            extended       = unit_price * qty
            voided         = sel.get("voided", False)

            sel_list.append({
                "name":      sel.get("displayName") or "—",
                "modifiers": mods,
                "notes":     notes,
                "unit_price": _fmt_money(unit_price),
                "qty":        qty_display,
                "extended":   _fmt_money(extended),
                "disc":       _fmt_money(item_disc) if item_disc else "",
                "tax":        _fmt_money(sel.get("tax")),
                "total":      _fmt_money(sel.get("price")),
                "voided":     voided,
            })

        # Discounts — item-level + check-level combined
        disc_rows = []
        for sel in chk.get("selections", []):
            for d in sel.get("appliedDiscounts", []):
                r   = d.get("appliedDiscountReason") or {}
                pct = d.get("discountPercent")
                disc_rows.append({
                    "item": sel.get("displayName") or "",
                    "name": d.get("name") or "Discount",
                    "reason": r.get("name") or "",
                    "comment": r.get("comment") or "",
                    "pct": f"{pct:.0f}" if pct else "",
                    "amount": _fmt_money(d.get("discountAmount")),
                    "approver": approver_names.get((d.get("approver") or {}).get("guid") or "", ""),
                })
        for d in chk.get("appliedDiscounts", []):
            r   = d.get("appliedDiscountReason") or {}
            pct = d.get("discountPercent")
            disc_rows.append({
                "item": "",
                "name": d.get("name") or "Discount",
                "reason": r.get("name") or "",
                "comment": r.get("comment") or "",
                "pct": f"{pct:.0f}" if pct else "",
                "amount": _fmt_money(d.get("discountAmount")),
                "approver": approver_names.get((d.get("approver") or {}).get("guid") or "", ""),
            })

        # Service charges
        svc_list = []
        for sc in chk.get("appliedServiceCharges", []):
            svc_list.append({
                "name":     sc.get("name") or "—",
                "gratuity": sc.get("gratuity", False),
                "amount":   _fmt_money(sc.get("chargeAmount")),
                "tax":      _fmt_money(sum(
                    t.get("taxAmount", 0) for t in sc.get("appliedTaxes", [])
                )),
                "refund":   _fmt_money((sc.get("refundDetails") or {}).get("refundAmount")),
            })

        # Payments
        pay_list = []
        for p in chk.get("payments", []):
            ptype = (p.get("type") or "").upper()
            if p.get("cardType"):
                method = p["cardType"].title()
                if p.get("last4Digits"):
                    method += f" ···{p['last4Digits']}"
            elif ptype == "CASH":
                method = "Cash"
            elif ptype == "GIFT_CARD":
                method = "Gift Card"
            else:
                method = ptype.replace("_", " ").title() or "—"

            ps = (p.get("paymentStatus") or "").upper()
            if ps == "CAPTURED":
                p_label, p_cls = "Captured", "captured"
            elif ps == "VOIDED":
                p_label, p_cls = "Voided", "voided"
            elif ps == "OPEN":
                p_label, p_cls = "Open", "open"
            else:
                p_label, p_cls = ps.replace("_", " ").title() or "—", "neutral"

            refund_obj = p.get("refund") or {}
            pay_total  = (p.get("amount") or 0) + (p.get("tipAmount") or 0)

            pay_list.append({
                "method":       method,
                "date":         _fmt_date(p.get("paidDate")),
                "amount":       _fmt_money(p.get("amount")),
                "tip":          _fmt_money(p.get("tipAmount")),
                "gratuity":     _fmt_money(p.get("gratuityAmount")),
                "total":        _fmt_money(pay_total),
                "refund":       _fmt_money(refund_obj.get("refundAmount")),
                "status_label": p_label,
                "status_cls":   p_cls,
            })

        checks.append({
            "guid":           check_guid,
            "display_number": chk.get("displayNumber") or "—",
            "status_label":   chk_status_label,
            "status_cls":     chk_status_cls,
            "voided":         chk_voided,
            "void_date":      _fmt_date(chk.get("voidDate")),
            "tab_name":       chk.get("tabName") or "",
            "customer_name":  cust_name,
            "customer_phone": phone,
            "customer_email": cust.get("email") or "",
            "opened_by":      opened_by,
            "opened":         _fmt_date(chk.get("openedDate")),
            "closed":         _fmt_date(chk.get("closedDate")),
            "paid":           _fmt_date(chk.get("paidDate")),
            "subtotal":       _fmt_money(subtotal),
            "tax":            _fmt_money(tax),
            "tip":            _fmt_money(tip) if tip else "",
            "gratuity":       _fmt_money(gratuity) if gratuity else "",
            "disc_total":     _fmt_money(disc_total) if disc_total else "",
            "total":          _fmt_money(total),
            "sel_list":       sel_list,
            "disc_rows":      disc_rows,
            "svc_list":       svc_list,
            "pay_list":       pay_list,
            "pre_disc_total": _fmt_money(pre_disc_total) if pre_disc_total else "",
        })

    grand_total = sum(c.get("totalAmount") or 0 for c in checks_raw)
    grand_disc  = (
        sum(float(d.get("discountAmount") or 0)
            for c in checks_raw
            for s in c.get("selections", [])
            for d in s.get("appliedDiscounts", [])
            if d.get("processingState") != 'VOID')
        + sum(float(d.get("discountAmount") or 0)
              for c in checks_raw
              for d in c.get("appliedDiscounts", [])
              if d.get("processingState") != 'VOID')
    )

    return {
        "guid":          raw.get("guid") or "",
        "display_number": raw.get("displayNumber") or "—",
        "status_label":  status_label,
        "status_cls":    status_cls,
        "source":        raw.get("source") or "—",
        "business_date": _fmt_biz_date(raw.get("businessDate")),
        "num_guests":    raw.get("numberOfGuests") or "—",
        "opened":        _fmt_date(raw.get("openedDate")),
        "closed":        _fmt_date(raw.get("closedDate")),
        "grand_total":   _fmt_money(grand_total),
        "grand_disc":    _fmt_money(grand_disc) if grand_disc else "",
        "delivery":      delivery,
        "server_name":   server_name,
        "rc_name":       rc_name,
        "dining_option": dining_option,
        "checks":        checks,
        "location_name": location_name,
    }


@app.route("/order/<order_guid>")
def order_detail(order_guid):
    # 1. Get location_id from DB
    with engine.connect() as conn:
        row = conn.execute(text("""
            SELECT oh.location_id::text, l.location_name, l.abbreviation
            FROM orders_head oh
            JOIN locations l ON l.store_guid::text = oh.location_id
            WHERE oh.order_guid = :guid
            LIMIT 1
        """), {"guid": order_guid}).first()

    if not row:
        abort(404)

    location_id   = row[0]
    location_name = row[1] or ""
    token         = _get_toast_token()

    # 2. Fetch order
    order_raw = _fetch_toast(f"/orders/v2/orders/{order_guid}", token, location_id)
    if not order_raw:
        abort(404)

    # 3. Fetch server name
    server_name = _fetch_employee_name(
        (order_raw.get("server") or {}).get("guid"), token, location_id
    )

    # 4. Fetch revenue center name
    rc_name = ""
    rc_guid = (order_raw.get("revenueCenter") or {}).get("guid")
    if rc_guid:
        rc = _fetch_toast(f"/config/v2/revenueCenters/{rc_guid}", token, location_id)
        if rc:
            rc_name = rc.get("name") or ""

    # 5. Fetch dining option name
    do_name = ""
    do_guid = (order_raw.get("diningOption") or {}).get("guid")
    if do_guid:
        do = _fetch_toast(f"/config/v2/diningOptions/{do_guid}", token, location_id)
        if do:
            do_name = do.get("name") or ""

    # 6. Fetch opened_by name per check
    opened_by_names = {}
    for chk in order_raw.get("checks") or []:
        ob_guid = (chk.get("openedBy") or {}).get("guid")
        if ob_guid:
            name = _fetch_employee_name(ob_guid, token, location_id)
            if name:
                opened_by_names[chk.get("guid")] = name
    # 7. Collect and resolve discount approver GUIDs
    approver_guids = set()
    for chk in order_raw.get("checks") or []:
        for sel in chk.get("selections", []):
            for d in sel.get("appliedDiscounts", []):
                guid = (d.get("approver") or {}).get("guid")
                if guid:
                    approver_guids.add(guid)
        for d in chk.get("appliedDiscounts", []):
            guid = (d.get("approver") or {}).get("guid")
            if guid:
                approver_guids.add(guid)

    approver_names = {}
    for guid in approver_guids:
        name = _fetch_employee_name(guid, token, location_id)
        if name:
            approver_names[guid] = name
    # 8. Process and render
    order = _process_order(order_raw, server_name, rc_name, opened_by_names, location_name, approver_names, do_name)
    return render_template("order_detail.html", order=order)



################################################################
# ─────────────────────────────────────────────────────────────────────────────
# FORECAST — add these imports to the top of app.py if not already present:
#   import pandas as pd
#   from src.excel_helper import get_excel_download_buffer
# ─────────────────────────────────────────────────────────────────────────────


# ─────────────────────────────────────────────
# FORECAST: ROUTE EXPORT RULES
# Controls which weekdays allow Excel export,
# and how many days each export window covers.
# ─────────────────────────────────────────────

ROUTE_LOOK_AHEAD_MAP = {
    "North": {
        0: [0, 1],       # Mon export covers: Mon, Tue
        1: [],           # Tue restricted
        2: [2, 3],       # Wed export covers: Wed, Thu
        3: [],           # Thu restricted
        4: [4, 5, 6],   # Fri export covers: Fri, Sat, Sun
        5: [],           # Sat restricted
        6: [],           # Sun restricted
    },
    "South": {
        0: [],           # Mon restricted
        1: [1, 2],       # Tue export covers: Tue, Wed
        2: [],           # Wed restricted
        3: [3, 4],       # Thu export covers: Thu, Fri
        4: [],           # Fri restricted
        5: [5, 6, 0],   # Sat export covers: Sat, Sun, Next Mon
        6: [],           # Sun restricted
    },
    "Default": {
        0: [0, 1, 2], 1: [1, 2], 2: [2, 3], 3: [3, 4],
        4: [4, 5],    5: [5, 6], 6: [6, 0]
    }
}


# ─────────────────────────────────────────────
# FORECAST: TEMPLATE FILTER
# ─────────────────────────────────────────────

@app.template_filter('padding')
def padding_filter(s, width=3):
    return str(s).rjust(width)


# ─────────────────────────────────────────────
# FORECAST: HELPERS
# ─────────────────────────────────────────────

def _forecast_get_location_maps():
    """Lightweight (loc_name → store_guid, loc_name → route) from locations."""
    with engine.connect() as conn:
        rows = conn.execute(text(
            "SELECT location_name, store_guid, route FROM locations ORDER BY location_name"
        )).fetchall()
    loc_map   = {r.location_name: r.store_guid for r in rows}
    route_map = {r.location_name: r.route      for r in rows}
    return loc_map, route_map


def _forecast_build_grid(days=7, time_from=None, time_to=None):
    """
    Returns (all_dates, matrix, loc_map, route_map, daily_totals) for the
    rolling N-day window starting tomorrow.

    time_from / time_to are optional "HH:MM" strings (24h). When provided,
    only orders whose local fulfillment time falls within the window are counted.

    matrix is a list of:
        {"location": str, "cells": [{"date", "date_str", "am", "pm",
                                      "rev", "is_gold", "is_empty"}, ...]}
    daily_totals is a list of floats (one per date, summed across all locations).
    """
    start_date = datetime.now().date() + timedelta(days=1)
    end_date   = start_date + timedelta(days=days - 1)
    all_dates  = [start_date + timedelta(days=n) for n in range(days)]

    time_filter = ""
    params = {
        "start":     start_date,
        "end":       end_date,
        "start_pre": start_date - timedelta(days=1),
        "end_pre":   end_date   + timedelta(days=1),
    }
    if time_from:
        h, m = int(time_from.split(":")[0]), int(time_from.split(":")[1])
        params["from_minutes"] = h * 60 + m
        time_filter += """
          AND (extract(hour FROM (h.estimated_fulfillment_date AT TIME ZONE l.timezone)) * 60
             + extract(minute FROM (h.estimated_fulfillment_date AT TIME ZONE l.timezone)))
             >= :from_minutes"""
    if time_to:
        h, m = int(time_to.split(":")[0]), int(time_to.split(":")[1])
        params["to_minutes"] = h * 60 + m
        time_filter += """
          AND (extract(hour FROM (h.estimated_fulfillment_date AT TIME ZONE l.timezone)) * 60
             + extract(minute FROM (h.estimated_fulfillment_date AT TIME ZONE l.timezone)))
             <= :to_minutes"""

    query = text("""
        SELECT
            l.location_name                                                       AS "Location",
            l.store_guid                                                          AS "location_id",
            l.route                                                               AS "Route",
            (h.estimated_fulfillment_date AT TIME ZONE l.timezone)::date          AS "Date",
            CASE
                WHEN extract(hour FROM (h.estimated_fulfillment_date AT TIME ZONE l.timezone)) < 13
                THEN 'AM' ELSE 'PM'
            END                                                                   AS "DayPart",
            count(DISTINCT h.order_guid)                                          AS "OrderCount",
            sum(sum(c.total_amount)) OVER (
                PARTITION BY
                    l.location_name,
                    (h.estimated_fulfillment_date AT TIME ZONE l.timezone)::date
            )                                                                     AS "DailyTotalRevenue"
        FROM orders_head h
        LEFT JOIN locations l
               ON h.location_id::uuid = l.store_guid
        JOIN order_checks c
               ON h.order_guid = c.order_guid
        WHERE h.estimated_fulfillment_date
              BETWEEN :start_pre AND :end_pre
          AND (h.estimated_fulfillment_date AT TIME ZONE l.timezone)::date
              BETWEEN :start AND :end
          AND h.voided  = FALSE
          AND c.voided  = FALSE
        """ + time_filter + """
        GROUP BY 1, 2, 3, 4, 5
    """)

    with engine.connect() as conn:
        df = pd.read_sql(query, conn, params=params)

    if df.empty:
        return all_dates, [], {}, {}, [0.0] * days

    rev_map   = df.groupby(["Location", "Date"])["DailyTotalRevenue"].first().to_dict()
    route_map = dict(zip(df["Location"], df["Route"]))
    loc_map   = dict(zip(df["Location"], df["location_id"]))

    pivot = df.pivot_table(
        index="Location",
        columns=["Date", "DayPart"],
        values="OrderCount",
        aggfunc="sum"
    ).fillna(0).astype(int)

    day_parts = pivot.columns.get_level_values("DayPart")
    am = pivot.xs("AM", axis=1, level="DayPart") if "AM" in day_parts \
        else pd.DataFrame(0, index=pivot.index, columns=all_dates)
    pm = pivot.xs("PM", axis=1, level="DayPart") if "PM" in day_parts \
        else pd.DataFrame(0, index=pivot.index, columns=all_dates)

    am = am.reindex(columns=all_dates, fill_value=0)
    pm = pm.reindex(columns=all_dates, fill_value=0)

    matrix = []
    for loc in pivot.index:
        cells = []
        for dt in all_dates:
            a = int(am.at[loc, dt])
            p = int(pm.at[loc, dt])
            rev = rev_map.get((loc, dt), 0.0)
            cells.append({
                "date":     dt,
                "date_str": dt.strftime("%Y-%m-%d"),
                "am":       a,
                "pm":       p,
                "rev":      rev,
                "is_gold":  rev >= 1000,
                "is_empty": (a == 0 and p == 0),
            })
        matrix.append({"location": loc, "cells": cells})

    daily_totals = [
        sum(rev_map.get((loc, dt), 0.0) for loc in pivot.index)
        for dt in all_dates
    ]

    return all_dates, matrix, loc_map, route_map, daily_totals


# ─────────────────────────────────────────────
# FORECAST: ROUTES
# ─────────────────────────────────────────────

@app.route("/forecast")
@role_required("admin", "catering", "gm","store")
def forecast():
    days      = min(max(int(request.args.get("days", 7)), 7), 14)
    time_from = request.args.get("time_from", "").strip() or None
    time_to   = request.args.get("time_to",   "").strip() or None

    all_dates, matrix, _, route_map, daily_totals = _forecast_build_grid(
        days=days, time_from=time_from, time_to=time_to
    )

    seen_routes  = []
    route_groups = {}
    for row in matrix:
        route = route_map.get(row["location"], "Other")
        if route not in route_groups:
            route_groups[route] = []
            seen_routes.append(route)
        route_groups[route].append(row)

    return render_template(
        "forecast.html",
        all_dates=all_dates,
        route_groups=route_groups,
        seen_routes=seen_routes,
        daily_totals=daily_totals,
        days=days,
        time_from=time_from or "",
        time_to=time_to or "",
    )


@app.route("/forecast/drill-down")
@role_required("admin", "catering", "gm","store")
def forecast_drill_down():
    loc_name  = request.args.get("location", "")
    date_str  = request.args.get("date", "")
    time_from = request.args.get("time_from", "").strip() or None
    time_to   = request.args.get("time_to",   "").strip() or None

    loc_map, route_map = _forecast_get_location_maps()
    loc_id     = loc_map.get(loc_name)
    sel_route  = route_map.get(loc_name, "Default")
    sel_date   = datetime.strptime(date_str, "%Y-%m-%d").date()

    route_rules     = ROUTE_LOOK_AHEAD_MAP.get(sel_route, ROUTE_LOOK_AHEAD_MAP["Default"])
    day_offsets     = route_rules.get(sel_date.weekday(), [])
    export_disabled = (len(day_offsets) == 0)

    # Build time filter — must be done before the query is constructed
    dd_time_filter = ""
    dd_params = {
        "loc_id":   str(loc_id),
        "sel_date": sel_date,
        "sel_pre":  sel_date - timedelta(days=1),
        "sel_post": sel_date + timedelta(days=1),
    }
    if time_from:
        h, m = int(time_from.split(":")[0]), int(time_from.split(":")[1])
        dd_params["from_minutes"] = h * 60 + m
        dd_time_filter += """
          AND (extract(hour FROM (h.estimated_fulfillment_date AT TIME ZONE
               (SELECT timezone FROM locations WHERE store_guid = :loc_id))) * 60
             + extract(minute FROM (h.estimated_fulfillment_date AT TIME ZONE
               (SELECT timezone FROM locations WHERE store_guid = :loc_id))))
             >= :from_minutes"""
    if time_to:
        h, m = int(time_to.split(":")[0]), int(time_to.split(":")[1])
        dd_params["to_minutes"] = h * 60 + m
        dd_time_filter += """
          AND (extract(hour FROM (h.estimated_fulfillment_date AT TIME ZONE
               (SELECT timezone FROM locations WHERE store_guid = :loc_id))) * 60
             + extract(minute FROM (h.estimated_fulfillment_date AT TIME ZONE
               (SELECT timezone FROM locations WHERE store_guid = :loc_id))))
             <= :to_minutes"""

    detail_query = text("""
        WITH OrderTotals AS (
            SELECT
                h.order_guid,
                SUM(c.total_amount) AS true_order_total
            FROM orders_head h
            JOIN order_checks c ON h.order_guid = c.order_guid
            WHERE h.location_id::uuid = :loc_id
              AND h.estimated_fulfillment_date
                  BETWEEN :sel_pre AND :sel_post
              AND (h.estimated_fulfillment_date AT TIME ZONE
                   (SELECT timezone FROM locations WHERE store_guid = :loc_id))::date = :sel_date
              AND h.voided = FALSE
              AND c.voided = FALSE
        """ + dd_time_filter + """
            GROUP BY h.order_guid
        )
        SELECT
            h.order_guid,
            h.order_number,
            CONCAT_WS(' ', c.customer_first, c.customer_last)  AS customer_name,
            (h.estimated_fulfillment_date AT TIME ZONE
             (SELECT timezone FROM locations WHERE store_guid = :loc_id)) AS local_time,
            oi.item_name,
            oi.quantity,
            STRING_AGG(DISTINCT im.mod_name, ', ')              AS mods,
            ot.true_order_total                                 AS order_total,
            od.name                                             AS dining_option
        FROM orders_head h
        JOIN order_checks c
               ON h.order_guid = c.order_guid
        JOIN order_items oi
               ON c.check_guid = oi.check_guid
        LEFT JOIN dining_options od
               ON h.dining_option_guid::uuid = od.guid
        LEFT JOIN item_modifiers im
               ON oi.selection_guid = im.selection_guid
        JOIN OrderTotals ot
               ON h.order_guid = ot.order_guid
        WHERE h.location_id::uuid = :loc_id
          AND h.estimated_fulfillment_date
              BETWEEN :sel_pre AND :sel_post
          AND (h.estimated_fulfillment_date AT TIME ZONE
               (SELECT timezone FROM locations WHERE store_guid = :loc_id))::date = :sel_date
          AND h.voided  = FALSE
          AND c.voided  = FALSE
          AND oi.voided = FALSE
        """ + dd_time_filter + """
        GROUP BY 1, 2, 3, 4, 5, 6, 8, 9
        ORDER BY local_time ASC
    """)

    with engine.connect() as conn:
        full_df = pd.read_sql(detail_query, conn, params=dd_params)
        full_df["mods"] = full_df["mods"].fillna("")

    bb_badges, taco_badges, orders = [], [], {}

    if not full_df.empty:
        bb_mask = full_df["item_name"].str.contains("BB", case=False, na=False)
        if bb_mask.any():
            bb_badges = (
                full_df[bb_mask]
                .groupby("item_name")["quantity"].sum()
                .reset_index()
                .to_dict(orient="records")
            )

        taco_mask = full_df["item_name"].str.contains("Taco Bar", case=False, na=False)
        if taco_mask.any():
            taco_badges = (
                full_df[taco_mask]
                .groupby("item_name")["quantity"].sum()
                .reset_index()
                .to_dict(orient="records")
            )

        for order_id, group in full_df.groupby("order_guid", sort=False):
            orders[order_id] = {
                "number":      group["order_number"].iloc[0],
                "customer":    (group["customer_name"].iloc[0] or "").strip() or "NO NAME",
                "time":        group["local_time"].iloc[0].strftime("%I:%M %p"),
                "total":       group["order_total"].iloc[0],
                "is_high":     group["order_total"].iloc[0] >= 2000,
                "is_delivery": group["item_name"].str.contains("delivery", case=False, na=False).any(),
                "lines": group[["quantity", "item_name", "mods"]].to_dict(orient="records"),
            }

    return render_template(
        "partials/drill_details.html",
        location=loc_name,
        date=date_str,
        route=sel_route,
        bb_badges=bb_badges,
        taco_badges=taco_badges,
        orders=orders,
        export_disabled=export_disabled,
        day_name=sel_date.strftime("%A"),
        time_from=time_from or "",
        time_to=time_to or "",
    )


@app.route("/forecast/export")
@role_required("admin", "catering", "gm")
def forecast_export():
    loc_name = request.args.get("location", "")
    date_str = request.args.get("date", "")

    loc_map, route_map = _forecast_get_location_maps()
    loc_id        = loc_map.get(loc_name)
    sel_route     = route_map.get(loc_name, "Default")
    clicked_date  = datetime.strptime(date_str, "%Y-%m-%d").date()
    export_weekday = clicked_date.weekday()

    route_rules = ROUTE_LOOK_AHEAD_MAP.get(sel_route, ROUTE_LOOK_AHEAD_MAP["Default"])
    day_offsets = route_rules.get(export_weekday, [])

    if not day_offsets:
        return Response(
            f"Downloads are restricted for {loc_name} ({sel_route} Route) on {clicked_date.strftime('%A')}s.",
            status=403,
            mimetype="text/plain",
        )

    target_dates = []
    for offset in day_offsets:
        days_to_add = offset - export_weekday
        if days_to_add < 0:
            days_to_add += 7
        target_dates.append(clicked_date + timedelta(days=days_to_add))

    target_date_strs = tuple(d.strftime("%Y-%m-%d") for d in target_dates)
    params = {
        "loc_id":       str(loc_id),
        "target_dates": target_date_strs,
        "min_pre":      target_dates[0]  - timedelta(days=1),
        "max_post":     target_dates[-1] + timedelta(days=1),
    }

    combined_query = text("""
        WITH OrderTotals AS (
            SELECT
                h.order_guid,
                SUM(c.total_amount) AS true_order_total
            FROM orders_head h
            JOIN order_checks c ON h.order_guid = c.order_guid
            WHERE h.location_id::uuid = :loc_id
              AND h.estimated_fulfillment_date
                  BETWEEN :min_pre AND :max_post
              AND (h.estimated_fulfillment_date AT TIME ZONE
                   (SELECT timezone FROM locations WHERE store_guid = :loc_id))::date
                   IN :target_dates
              AND h.voided = FALSE
              AND c.voided = FALSE
            GROUP BY h.order_guid
        )
        SELECT
            h.order_guid,
            h.order_number,
            CONCAT_WS(' ', c.customer_first, c.customer_last)  AS customer_name,
            (h.estimated_fulfillment_date AT TIME ZONE
             (SELECT timezone FROM locations WHERE store_guid = :loc_id)) AS local_time,
            ot.true_order_total                                 AS order_total,
            od.name                                             AS dining_option,
            cpc.supply_id,
            cpc.supply_name,
            cpc.supply_type,
            oi.quantity                                         AS item_qty,
            cpc.quantity                                        AS supply_qty,
            (oi.quantity * cpc.quantity)                        AS units_needed
        FROM orders_head h
        JOIN order_checks c
               ON h.order_guid = c.order_guid
        JOIN order_items oi
               ON c.check_guid = oi.check_guid
        JOIN catering_pack_components cpc
               ON oi.item_guid::uuid = cpc.item_guid
        LEFT JOIN dining_options od
               ON h.dining_option_guid::uuid = od.guid
        JOIN OrderTotals ot
               ON h.order_guid = ot.order_guid
        WHERE h.location_id::uuid = :loc_id
          AND h.estimated_fulfillment_date
              BETWEEN :min_pre AND :max_post
          AND (h.estimated_fulfillment_date AT TIME ZONE
               (SELECT timezone FROM locations WHERE store_guid = :loc_id))::date
               IN :target_dates
          AND h.voided  = FALSE
          AND c.voided  = FALSE
          AND oi.voided = FALSE
        ORDER BY local_time ASC, h.order_number
    """)

    with engine.connect() as conn:
        full_df = pd.read_sql(combined_query, conn, params=params)

    if not full_df.empty:
        store_prep_df = (
            full_df.groupby(["supply_id", "supply_name", "supply_type"], as_index=False)
            ["units_needed"].sum()
            .rename(columns={
                "supply_name": "Supply Item",
                "supply_type": "Type",
                "units_needed": "Total Qty",
            })
            .sort_values(["Type", "Supply Item"])
        )
        supply_df = full_df[[
            "order_guid", "order_number", "customer_name", "local_time",
            "order_total", "dining_option", "supply_id", "supply_name",
            "supply_type", "units_needed",
        ]].copy()
    else:
        store_prep_df = pd.DataFrame(columns=["supply_id", "Supply Item", "Type", "Total Qty"])
        supply_df = pd.DataFrame(columns=[
            "order_guid", "order_number", "customer_name", "local_time",
            "order_total", "dining_option", "supply_id", "supply_name",
            "supply_type", "units_needed",
        ])

    range_label = (
        f"{target_dates[0].strftime('%m.%d')}-{target_dates[-1].strftime('%m.%d')}"
        if len(target_dates) > 1
        else target_dates[0].strftime("%m.%d")
    )

    excel_bin = get_excel_download_buffer(
        store_prep_df,
        supply_df,
        sheet_name=f"{loc_name[:5]}_{range_label}",
        location_name=loc_name,
        route=sel_route,
        report_date=clicked_date,
    )

    filename = f"PREP_{loc_name}_{date_str}_BATCHED.xlsx"
    return Response(
        excel_bin,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# ── Review documents: search + combined PDF ───────────────────────────────────
# /reviews      – find orders (by company / client / address / order #) that have
#                 post-order review documents
# /reviews/pdf  – merge every review document for those orders into one PDF
#                 (photos are fitted onto letter pages, optional cover sheet per order)

REVIEW_MAX_ROWS        = 200
REVIEW_PDF_MAX_FILES   = 100
REVIEW_PDF_MAX_BYTES   = 150 * 1024 * 1024
REVIEW_PDF_DL_WORKERS  = 6


def _review_args():
    """
    Filters from the query string: company, customer, address, order #,
    company type(s) and date range. Blank filters are ignored.
    """
    def _d(key):
        try:
            return datetime.strptime(request.args.get(key) or "", "%Y-%m-%d").date()
        except ValueError:
            return None

    company, customer, types = _parse_catering_filters()
    return {
        "company":  company,
        "customer": customer,
        "address":  (request.args.get("address") or "").strip()[:100],
        "order":    (request.args.get("order")   or "").strip()[:20],
        "types":    types,
        "locations": _parse_locations(),
        "dining":    [x for x in request.args.getlist("dining_option")
                      if x in {d["guid"] for d in _get_dining_options()}][:20],
        "start":    _d("start"),
        "end":      _d("end"),
        "docs":     request.args.get("docs") if request.args.get("docs") in ("has", "none") else "any",
    }


# Query-string keys the search form sends. The page only searches once at least one is present.
REVIEW_FILTER_KEYS = ("start", "end", "location", "dining_option", "company", "customer", "client_type", "address", "order", "docs")


def _review_blank_filters():
    return {"company": "", "customer": "", "address": "", "order": "",
            "types": [], "locations": [], "dining": [], "start": None, "end": None, "docs": "has"}


def _review_search(f, guids=None, limit=REVIEW_MAX_ROWS, newest_first=True):
    """
    Catering orders that match every filter in `f` (see _review_args); f["docs"] is
    "has" (only orders with review documents), "none" (only orders without) or
    "any". Each box matches on all the words typed,
    in any order, so address "main st arlington" finds "123 Main St, Arlington".
    Returns (orders, truncated).
    """
    address = "CONCAT_WS(' ', di.address1, di.address2, di.city, di.state, di.zip_code)"

    params = {"dkinds": list(f.get("doc_kinds") or ("post",))}
    extra  = ""
    if f["docs"] == "has":
        extra += "AND EXISTS (SELECT 1 FROM order_attachments oa WHERE oa.order_guid = oh.order_guid AND oa.kind = ANY(:dkinds))\n"
    elif f["docs"] == "none":
        extra += "AND NOT EXISTS (SELECT 1 FROM order_attachments oa WHERE oa.order_guid = oh.order_guid AND oa.kind = ANY(:dkinds))\n"
    extra += _catering_filter_sql(params, f["company"], f["customer"], f["types"])
    extra += "".join(f"AND {c}\n" for c in
                     _like_terms(address, f["address"], params, "ad") +
                     _like_terms("oh.order_number::text", f["order"], params, "on"))
    if f.get("locations"):
        params["locs"] = list(f["locations"])
        extra += "AND oh.location_id::text = ANY(:locs)\n"
    if f.get("dining"):
        params["dguids"] = list(f["dining"])
        extra += "AND oh.dining_option_guid::text = ANY(:dguids)\n"
    if guids:
        params["guids"] = list(guids)
        extra += "AND oh.order_guid = ANY(:guids)\n"
    if f["start"]:
        params["start"] = f["start"]
        extra += "AND (oh.estimated_fulfillment_date AT TIME ZONE l.timezone)::date >= :start\n"
    if f["end"]:
        params["end"] = f["end"]
        extra += "AND (oh.estimated_fulfillment_date AT TIME ZONE l.timezone)::date <= :end\n"
    params["lim"] = limit + 1
    direction = "DESC" if newest_first else "ASC"

    sql = text(f"""
        SELECT
            oh.order_guid,
            oh.order_number,
            l.location_name,
            do_.name AS dining,
            (oh.estimated_fulfillment_date AT TIME ZONE l.timezone)::date AS order_date,
            {_SQL_COMPANY} AS company,
            {_SQL_CTYPE}   AS client_type,
            NULLIF(TRIM({_SQL_CUSTOMER}), '') AS client,
            NULLIF(CONCAT_WS(', ', NULLIF(di.address1, ''), NULLIF(di.address2, ''),
                             NULLIF(di.city, ''), NULLIF(di.state, ''),
                             NULLIF(di.zip_code, '')), '') AS address
        FROM orders_head oh
        JOIN locations l
            ON oh.location_id::text = l.store_guid::text
        LEFT JOIN dining_options do_
            ON do_.guid::text = oh.dining_option_guid::text
        LEFT JOIN LATERAL (
            SELECT customer_first, customer_last, customer_guid
            FROM order_checks
            WHERE order_guid = oh.order_guid
            ORDER BY opened_date NULLS LAST, check_guid
            LIMIT 1
        ) oc ON true
        LEFT JOIN catering_details cd
            ON cd.order_guid = oh.order_guid
        LEFT JOIN catering_customer_companies ccc
            ON ccc.customer_guid = oc.customer_guid
        LEFT JOIN order_delivery_info di
            ON di.order_guid = oh.order_guid
        WHERE oh.voided = FALSE
          AND (oh.source = 'Catering' OR oh.source = 'Invoice')
          {extra}
        ORDER BY order_date {direction}, l.location_name, oh.order_number
        LIMIT :lim
    """)
    with engine.connect() as conn:
        rows = [dict(r) for r in conn.execute(sql, params).mappings().all()]

    truncated = len(rows) > limit
    rows = rows[:limit]
    for r in rows:
        d = r.get("order_date")
        r["date_label"] = f"{d.month}/{d.day}/{d.year}" if d else ""
    return rows, truncated


REVIEW_INCLUDE = {"review": ("post",), "sent": ("pre",), "both": ("pre", "post")}


def _review_files(order_guids, kinds=("post",)):
    """
    {order_guid: [file rows]} for the given orders, oldest upload first.
    kinds: "post" = review documents, "pre" = the documents we sent (the order's attachments).
    Each row carries its `kind`; with both kinds, sent files come before review files.
    """
    out = {}
    if not order_guids:
        return out
    with engine.connect() as conn:
        rows = conn.execute(text("""
            SELECT id, order_guid, kind, filename, sharepoint_id, uploaded_at
            FROM order_attachments
            WHERE kind = ANY(:kinds) AND order_guid = ANY(:guids)
            ORDER BY (kind = 'post'), uploaded_at, id
        """), {"guids": list(order_guids), "kinds": list(kinds)}).mappings().all()
    for r in rows:
        out.setdefault(r["order_guid"], []).append(dict(r))
    return out


@app.route("/reviews")
@role_required("admin", "catering")
def reviews():
    f = _review_args()
    # Nothing is queried until a search is made (the form always sends `docs`,
    # so pressing SEARCH with every box blank lists the newest orders).
    searched = any(k in request.args for k in REVIEW_FILTER_KEYS)
    orders, truncated = _review_search(f) if searched else ([], False)
    guids_ = [o["order_guid"] for o in orders]
    review_f, sent_f = _review_files(guids_, ("post",)), _review_files(guids_, ("pre",))
    for o in orders:
        o["files"] = review_f.get(o["order_guid"], [])      # review documents
        o["sent"]  = sent_f.get(o["order_guid"], [])        # documents we sent
    total_files  = sum(len(o["files"]) for o in orders)
    total_sent   = sum(len(o["sent"]) for o in orders)
    orders_with  = sum(1 for o in orders if o["files"])
    orders_sent  = sum(1 for o in orders if o["sent"])
    return render_template(
        "reviews.html",
        searched=searched, docs=f["docs"], orders_with=orders_with,
        orders_sent=orders_sent, total_sent=total_sent,
        orders=orders, truncated=truncated, total_files=total_files,
        company=f["company"], customer=f["customer"],
        address=f["address"], order_no=f["order"],
        selected_types=f["types"], client_types=_get_client_types(),
        locations=_get_locations(), selected_locations=f["locations"],
        dining_options=_get_dining_options(), selected_dining=f["dining"],
        today=datetime.now(pytz.timezone("America/New_York")).date(),
        start=f["start"].isoformat() if f["start"] else "",
        end=f["end"].isoformat() if f["end"] else "",
        filters_active=any([f["company"], f["customer"], f["address"], f["order"],
                            f["types"], f["locations"], f["dining"], f["start"], f["end"], f["docs"] != "any"]),
        max_rows=REVIEW_MAX_ROWS, max_files=REVIEW_PDF_MAX_FILES,
    )


def _pdf_font(size):
    from PIL import ImageFont
    try:
        return ImageFont.load_default(size=size)
    except TypeError:               # very old Pillow: fixed-size font
        return ImageFont.load_default()


def _pil_page_to_pdf(page):
    import io as _io
    buf = _io.BytesIO()
    page.save(buf, "PDF", resolution=150.0, quality=88)
    return buf.getvalue()


def _text_page_pdf(blocks):
    """
    A letter-size page (150 dpi) of text. blocks = [(text, font_size, bold_gap)].
    Long lines are word-wrapped to the page width.
    """
    from PIL import Image, ImageDraw
    W, H, M = 1275, 1650, 110
    page = Image.new("RGB", (W, H), "white")
    draw = ImageDraw.Draw(page)
    y = M
    for text_, size, gap in blocks:
        font = _pdf_font(size)
        line = ""
        for word in str(text_).split():
            trial = (line + " " + word).strip()
            if draw.textlength(trial, font=font) <= W - 2 * M or not line:
                line = trial
            else:
                draw.text((M, y), line, font=font, fill="black")
                y += int(size * 1.3)
                line = word
        if line:
            draw.text((M, y), line, font=font, fill="black")
            y += int(size * 1.3)
        y += gap
        if y > H - M:
            break
    return _pil_page_to_pdf(page)


def _image_to_pdf_bytes(data):
    """Fit a JPG/PNG onto a letter page (landscape photos get a landscape page)."""
    import io as _io
    from PIL import Image, ImageOps
    img = Image.open(_io.BytesIO(data))
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, "white")
        bg.paste(img, mask=img.split()[-1])
        img = bg
    else:
        img = img.convert("RGB")
    w, h = img.size
    W, H = (1650, 1275) if w > h else (1275, 1650)
    M = 75
    scale = min((W - 2 * M) / w, (H - 2 * M) / h, 2.0)
    nw, nh = max(1, int(w * scale)), max(1, int(h * scale))
    img = img.resize((nw, nh), Image.LANCZOS)
    page = Image.new("RGB", (W, H), "white")
    page.paste(img, ((W - nw) // 2, (H - nh) // 2))
    return _pil_page_to_pdf(page)


def _build_review_pdf(orders, files_by_order, blobs, covers):
    """Merge the review documents into one PDF. Returns (pdf_bytes, skipped)."""
    import io as _io
    from pypdf import PdfReader, PdfWriter

    writer, skipped = PdfWriter(), []

    def _add(pdf_bytes):
        for p in list(PdfReader(_io.BytesIO(pdf_bytes)).pages):
            writer.add_page(p)

    for o in orders:
        files = files_by_order.get(o["order_guid"], [])
        if not files:
            continue
        label = f"Order #{o.get('order_number') or '?'}"
        first_page = len(writer.pages)
        if covers:
            blocks = [(label, 78, 18),
                      (o.get("company") or "", 46, 4),
                      (o.get("client") or "", 46, 4),
                      (o.get("address") or "", 40, 28),
                      (f"{o['date_label']}  -  {o['location_name']}", 40, 28),
                      (f"{len(files)} document{'s' if len(files) != 1 else ''}:", 38, 6)]
            kinds_here = {f.get("kind") for f in files}
            tag = lambda f: (" (sent)" if f.get("kind") == "pre" else " (review)") if len(kinds_here) > 1 else ""
            blocks += [(f["filename"] + tag(f), 34, 0) for f in files[:14]]
            if len(files) > 14:
                blocks.append((f"... and {len(files) - 14} more", 34, 0))
            _add(_text_page_pdf([b for b in blocks if b[0]]))
        for f in files:
            data = blobs.get(f["id"])
            ext = os.path.splitext(f["filename"])[1].lower()
            if data is None:
                skipped.append((label, f["filename"], "could not be downloaded"))
                continue
            if not _file_matches_type(ext, data):
                skipped.append((label, f["filename"], "is not a valid file"))
                continue
            try:
                if ext == ".pdf":
                    reader = PdfReader(_io.BytesIO(data))
                    if reader.is_encrypted and not reader.decrypt(""):
                        raise ValueError("password-protected")
                    for p in list(reader.pages):
                        writer.add_page(p)
                else:
                    _add(_image_to_pdf_bytes(data))
            except Exception as e:                       # one bad file must not sink the batch
                logger.warning(f"[REVIEWS] skipped {f['filename']}: {e}")
                skipped.append((label, f["filename"], "could not be read"))
        if len(writer.pages) > first_page:
            title = label + (f" - {o['company']}" if o.get("company") else
                             f" - {o['client']}" if o.get("client") else "")
            writer.add_outline_item(title, first_page)

    if skipped:
        blocks = [("Not included", 64, 20),
                  ("These files could not be added to this PDF. Open them from the Reviews page.", 36, 24)]
        blocks += [(f"{a}: {b} {c}", 34, 4) for a, b, c in skipped[:28]]
        _add(_text_page_pdf(blocks))

    out = _io.BytesIO()
    writer.write(out)
    return out.getvalue(), skipped


@app.route("/reviews/pdf")
@role_required("admin", "catering")
def reviews_pdf():
    try:
        import pypdf, PIL                                  # noqa: F401
    except ImportError:
        return Response("PDF export needs the 'pypdf' and 'Pillow' packages. "
                        "Add them to requirements.txt and redeploy.", status=501,
                        mimetype="text/plain")

    f = _review_args()
    guids = [x for x in request.args.getlist("guid") if x][:REVIEW_MAX_ROWS]
    file_ids = [int(x) for x in request.args.getlist("file") if x.isdigit()][:REVIEW_PDF_MAX_FILES + 1]
    covers = request.args.get("covers", "1") != "0"
    include = request.args.get("include", "review")
    if include not in REVIEW_INCLUDE:
        include = "review"
    kinds = REVIEW_INCLUDE[include]
    f["doc_kinds"] = kinds
    if f["docs"] == "any":      # orders without documents add nothing, and shouldn't use up the row limit
        f["docs"] = "has"

    picked = None
    if file_ids:    # individually ticked files win over everything else
        with engine.connect() as conn:
            rows = conn.execute(text("""
                SELECT id, order_guid, kind, filename, sharepoint_id, uploaded_at
                FROM order_attachments
                WHERE id::text = ANY(:ids) AND kind IN ('pre', 'post')
                ORDER BY (kind = 'post'), uploaded_at, id
            """), {"ids": [str(i) for i in file_ids]}).mappings().all()
        picked = {}
        for r in rows:
            picked.setdefault(r["order_guid"], []).append(dict(r))
        kinds = ("pre", "post")
        guids = list(picked)
    if guids:   # ticked rows win: the filters only built the list they came from
        orders, _ = _review_search({**_review_blank_filters(), "doc_kinds": kinds}, guids=guids,
                                   limit=REVIEW_MAX_ROWS, newest_first=False)
    else:
        orders, _ = _review_search(f, limit=REVIEW_MAX_ROWS, newest_first=False)
    files_by_order = picked if picked is not None else _review_files([o["order_guid"] for o in orders], kinds)
    all_files = [f for o in orders for f in files_by_order.get(o["order_guid"], [])]

    if not all_files:
        return Response("No documents match.", status=404, mimetype="text/plain")
    if len(all_files) > REVIEW_PDF_MAX_FILES:
        return Response(f"That is {len(all_files)} files; the limit is {REVIEW_PDF_MAX_FILES} per PDF. "
                        "Narrow the search or tick fewer orders.", status=400, mimetype="text/plain")

    def _fetch(f):
        try:
            return f["id"], _sp_download(f["sharepoint_id"])[1]
        except Exception as e:
            logger.error(f"[REVIEWS] download failed for {f['filename']}: {e}")
            return f["id"], None

    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=REVIEW_PDF_DL_WORKERS) as pool:
        blobs = dict(pool.map(_fetch, all_files))

    if sum(len(b) for b in blobs.values() if b) > REVIEW_PDF_MAX_BYTES:
        return Response("Those files add up to more than 150 MB. Tick fewer orders.",
                        status=413, mimetype="text/plain")

    pdf, _skipped = _build_review_pdf(orders, files_by_order, blobs, covers)
    stamp = datetime.now(pytz.timezone("America/New_York")).strftime("%Y%m%d")
    return Response(pdf, mimetype="application/pdf", headers={
        "Content-Disposition": f'inline; filename="{"review" if include == "review" else "order"}-documents-{stamp}.pdf"',
        "X-Content-Type-Options": "nosniff",
    })


@app.route("/admin/reload-cache")
@role_required("admin")
def reload_cache():
    _load_cache()
    return jsonify({
        "status": "ok",
        "locations": len(_cache["locations"]),
        "dining_options": len(_cache["dining_options"]),
    })

















if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=8000)
