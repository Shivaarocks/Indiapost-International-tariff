import base64
from datetime import datetime, timedelta, timezone
import io
import json
import math
import os
import re
import hashlib
import secrets
import sqlite3
import urllib.parse
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

st.set_page_config(page_title="India Post | International Tariff & Delay Alert Portal", page_icon="📮", layout="wide")

st.markdown(
    """
    <style>
        .stApp { background: linear-gradient(180deg, #FAF6EE 0%, #F4EFE4 100%); color: #1F1F1F; }
        .indiapost-banner {
            background: linear-gradient(135deg, #CE2029 0%, #9E141B 100%);
            border-bottom: 4px solid #FFCC00; border-radius: 8px; padding: 12px 20px; margin-bottom: 14px;
            box-shadow: 0 3px 10px rgba(206, 32, 41, 0.16);
        }
        .indiapost-banner h1 { color: #FFFFFF !important; font-size: 1.35rem !important; margin: 0 !important; font-weight: 800 !important; letter-spacing: 0.2px; }
        .indiapost-footer {
            margin-top: 28px; padding: 12px 18px; border-top: 3px solid #FFCC00;
            background-color: #FFFDF5; border-radius: 8px; text-align: center;
            color: #8B0000; font-weight: 700; font-size: 0.88rem;
            box-shadow: 0 2px 8px rgba(158, 20, 27, 0.06);
        }
        .login-card-header {
            background: linear-gradient(180deg, #FFFFFF 0%, #FFFDF5 100%); border: 2px solid #FFCC00;
            border-top: 5px solid #CE2029; border-radius: 10px; padding: 16px 20px 12px 20px;
            box-shadow: 0 6px 18px rgba(158, 20, 27, 0.08); margin-bottom: 14px;
        }
        .stTabs [data-baseweb="tab-list"] { gap: 8px; border-bottom: none; }
        .stTabs [data-baseweb="tab"] {
            background-color: #FFCC00 !important; border: 2px solid #CE2029 !important;
            border-bottom: none !important; border-radius: 8px 8px 0 0 !important; padding: 10px 22px !important;
        }
        .stTabs [data-baseweb="tab"] p, .stTabs [data-baseweb="tab"] span { color: #8B0000 !important; font-weight: 800 !important; font-size: 0.98rem !important; }
        .stTabs [aria-selected="true"] { background-color: #CE2029 !important; border-color: #CE2029 !important; }
        .stTabs [aria-selected="true"] p, .stTabs [aria-selected="true"] span { color: #FFFFFF !important; font-weight: 800 !important; }
        .stTabs [data-baseweb="tab-panel"] {
            background: linear-gradient(180deg, #FFFFFF 0%, #FFFDF7 100%); border: 2px solid #FFCC00;
            border-top: 4px solid #CE2029; border-radius: 0 10px 10px 10px; padding: 24px 26px 28px 26px;
            box-shadow: 0 6px 18px rgba(158, 20, 27, 0.08);
        }
        label, .stSelectbox label, .stNumberInput label, .stTextInput label, .stToggle label, .stRadio label { color: #9E141B !important; font-weight: 700 !important; }
        [data-testid="stMetric"] { background-color: #FFFDF2; border: 2px solid #FFCC00; border-left: 6px solid #CE2029; border-radius: 8px; padding: 10px 14px; }
        [data-testid="stMetricLabel"] { color: #9E141B !important; font-weight: 700 !important; }
        [data-testid="stMetricValue"] { color: #CE2029 !important; font-weight: 800 !important; }
        .stButton > button, .stFormSubmitButton > button, .stDownloadButton > button, .stLinkButton > a {
            background-color: #CE2029 !important; color: #FFFFFF !important; border: 2px solid #FFCC00 !important; border-radius: 6px !important; font-weight: 700 !important;
        }
        .stButton > button:hover, .stFormSubmitButton > button:hover, .stDownloadButton > button:hover, .stLinkButton > a:hover {
            background-color: #FFCC00 !important; color: #8B0000 !important; border-color: #CE2029 !important;
        }
        h2, h3 { color: #CE2029 !important; border-left: 4px solid #FFCC00; padding-left: 10px; }
        [data-testid="stDataFrame"] { border: 2px solid #FFCC00; border-radius: 8px; background-color: #FFFFFF; }
        div[data-testid="stDialog"] div[role="dialog"] {
            max-width: 440px !important; border: 2px solid #CE2029 !important; border-top: 5px solid #FFCC00 !important; border-radius: 10px !important; padding: 14px 18px !important;
        }
        /* Responsive transparent icon-only buttons inside O.M. & Notifications rows (Desktop & Mobile) */
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] {
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            gap: 4px !important;
            align-items: center !important;
            justify-content: center !important;
            width: 100% !important;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            width: auto !important;
            min-width: 0 !important;
            max-width: none !important;
            flex: 1 1 0% !important;
            padding: 0 !important;
            margin: 0 !important;
            overflow: visible !important;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] button,
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] a {
            background: transparent !important;
            background-color: transparent !important;
            border: none !important;
            box-shadow: none !important;
            padding: 2px !important;
            margin: 0 auto !important;
            min-width: 26px !important;
            width: 100% !important;
            min-height: 28px !important;
            height: 28px !important;
            font-size: 1.05rem !important;
            line-height: 1 !important;
            display: flex !important;
            align-items: center !important;
            justify-content: center !important;
            overflow: visible !important;
            color: #8B0000 !important;
            transition: transform 0.15s ease !important;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] button p,
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] a p {
            font-size: 1.05rem !important;
            line-height: 1 !important;
            margin: 0 !important;
            padding: 0 !important;
            overflow: visible !important;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] button:hover,
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] a:hover {
            background: transparent !important;
            background-color: transparent !important;
            border: none !important;
            transform: scale(1.18) !important;
            color: #CE2029 !important;
        }
        div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) iframe {
            max-width: 100% !important;
            min-width: 24px !important;
            display: block !important;
            margin: 0 auto !important;
        }
        @media (max-width: 768px) {
            /* Hide the desktop-only grid header and PDF size badge on narrow phone viewports */
            .om-desktop-hdr,
            .om-size-badge,
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:has(.om-size-badge),
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] > div[data-testid="column"]:has(.om-size-badge) {
                display: none !important;
            }
            /* Keep inner icon row strictly horizontal on mobile by overriding Streamlit's width:100% column rule */
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] {
                display: flex !important;
                flex-direction: row !important;
                flex-wrap: nowrap !important;
                gap: 6px !important;
                justify-content: flex-start !important;
                width: 100% !important;
            }
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"],
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] > div[data-testid="column"] {
                width: auto !important;
                min-width: 32px !important;
                max-width: 44px !important;
                flex: 0 0 auto !important;
                padding: 0 !important;
            }
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] button,
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] a,
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] button p,
            div[data-testid="stVerticalBlockBorderWrapper"]:has(.om-row-marker) [data-testid="stHorizontalBlock"] [data-testid="stHorizontalBlock"] a p {
                font-size: 1.05rem !important;
                min-width: 30px !important;
                min-height: 30px !important;
                height: 30px !important;
                padding: 2px !important;
            }
        }
    </style>
    """,
    unsafe_allow_html=True,
)

EXCEL_FILE = "India_Post_International_Tariff_Delay_Alert_Calculator-v9.xlsx"
IPGX_CONFIG_FILE = "ipgx_config.json"
ROUTING_CONFIG_FILE = "routing_config.json"
LEG_MASTER_FILE = "leg_master_config.json"
ROUTING_DB_FILE = "portal_routing.db"
OM_UPLOAD_DIR = "om_notifications_pdfs"


def get_ist_timestamp():
    ist_tz = timezone(timedelta(hours=5, minutes=30))
    return datetime.now(ist_tz).strftime("%d-%b-%Y %I:%M:%S %p IST")


def get_secret(key, fallback):
    try:
        return st.secrets.get(key, fallback)
    except Exception:
        return fallback


ROLE_PASSWORDS = {
    "Booking Counter PA": get_secret("PA_PASSWORD", "counter123"),
    "FPO User": get_secret("FPO_PASSWORD", "fpo123"),
    "Super user": get_secret("ADMIN_PASSWORD", "indiapost123"),
}


def _ensure_ipgx_fuel_table(conn):
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS ipgx_fuel_config (
            id INTEGER PRIMARY KEY,
            fuel_pct REAL NOT NULL DEFAULT 0.0,
            updated_at TEXT DEFAULT ''
        )
        """
    )
    conn.commit()


def get_ipgx_fuel():
    # 0. Try Supabase REST first
    if _supabase_enabled():
        try:
            rows = sb_select("ipgx_fuel_config", "id=eq.1&select=fuel_pct")
            if rows and rows[0].get("fuel_pct") is not None:
                val = float(rows[0]["fuel_pct"])
                try:
                    with open(IPGX_CONFIG_FILE, "w", encoding="utf-8") as f:
                        json.dump({"fuel_pct": val}, f)
                except Exception:
                    pass
                return val
            return 0.0
        except Exception:
            pass
    # 1. Try local SQLite next
    try:
        conn = get_routing_db_conn()
        try:
            _ensure_ipgx_fuel_table(conn)
            row = conn.execute("SELECT fuel_pct FROM ipgx_fuel_config WHERE id = 1").fetchone()
            if row is not None and row[0] is not None:
                val = float(row[0])
                # Mirror to local JSON cache for fast reads
                try:
                    with open(IPGX_CONFIG_FILE, "w", encoding="utf-8") as f:
                        json.dump({"fuel_pct": val}, f)
                except Exception:
                    pass
                return val
        finally:
            conn.close()
    except Exception:
        pass

    # 2. Fallback to local JSON file
    if os.path.exists(IPGX_CONFIG_FILE):
        try:
            with open(IPGX_CONFIG_FILE, "r", encoding="utf-8") as f:
                return float(json.load(f).get("fuel_pct", 0.0))
        except Exception:
            return 0.0
    return 0.0


def set_ipgx_fuel(val):
    fval = float(val)
    ts_now = get_ist_timestamp()
    # Mirror to local JSON cache
    try:
        with open(IPGX_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump({"fuel_pct": fval}, f)
    except Exception:
        pass
    # Persist to Supabase REST when configured
    if _supabase_enabled():
        sb_upsert(
            "ipgx_fuel_config",
            [{"id": 1, "fuel_pct": fval, "updated_at": ts_now}],
            on_conflict="id",
        )
        return
    # Persist to local SQLite fallback
    conn = get_routing_db_conn()
    try:
        _ensure_ipgx_fuel_table(conn)
        conn.execute(
            """
            INSERT INTO ipgx_fuel_config (id, fuel_pct, updated_at)
            VALUES (1, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                fuel_pct = excluded.fuel_pct,
                updated_at = excluded.updated_at
            """,
            (fval, ts_now),
        )
        _ensure_ipgx_fuel_table(conn)
        conn.commit()
    finally:
        conn.close()


# =========================================================
# SQLITE DATABASE FOR ROUTING & LEG 1 / LEG 2 MASTER DATA
# =========================================================
DEFAULT_LEG_MASTER = [
    {"Leg Type": "LEG 1", "Route Code": "MAA-DIRECT-DXB", "Airline Name": "Emirates", "Flight No.": "EK-543 / EK-545", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "Dubai (DXB)", "Sector Label": "Emirates EK-543 (MAA → DXB)"},
    {"Leg Type": "LEG 1", "Route Code": "MAA-DIRECT-SIN", "Airline Name": "Singapore Airlines", "Flight No.": "SQ-529", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "Singapore (SIN)", "Sector Label": "Singapore Airlines SQ-529 (MAA → SIN)"},
    {"Leg Type": "LEG 1", "Route Code": "MAA-DIRECT-LHR", "Airline Name": "British Airways", "Flight No.": "BA-036", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "London Heathrow (LHR)", "Sector Label": "British Airways BA-036 (MAA → LHR)"},
    {"Leg Type": "LEG 1", "Route Code": "MAA-DIRECT-FRA", "Airline Name": "Lufthansa", "Flight No.": "LH-759", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "Frankfurt (FRA)", "Sector Label": "Lufthansa LH-759 (MAA → FRA)"},
    {"Leg Type": "LEG 1", "Route Code": "MAA-BOM-RAMP", "Airline Name": "Air India", "Flight No.": "AI-571", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "Mumbai (BOM)", "Sector Label": "Air India AI-571 (MAA → BOM)"},
    {"Leg Type": "LEG 1", "Route Code": "MAA-DEL-RAMP", "Airline Name": "Air India", "Flight No.": "AI-539 / AI-430", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "Delhi (DEL)", "Sector Label": "Air India AI-539 (MAA → DEL)"},
    {"Leg Type": "LEG 1", "Route Code": "MAA-BLR-RAMP", "Airline Name": "IndiGo / Air India", "Flight No.": "6E / AI", "Origin Hub": "Chennai (MAA)", "Transit / Gateway Hub": "Bangalore (BLR)", "Sector Label": "Chennai–Bangalore Feeder (MAA → BLR)"},
    {"Leg Type": "LEG 2", "Route Code": "BOM-JFK-ONW", "Airline Name": "Air India", "Flight No.": "AI-119", "Origin Hub": "Mumbai (BOM)", "Transit / Gateway Hub": "New York (JFK)", "Sector Label": "Air India AI-119 (BOM → JFK)"},
    {"Leg Type": "LEG 2", "Route Code": "DEL-LHR-ONW", "Airline Name": "Air India", "Flight No.": "AI-161", "Origin Hub": "Delhi (DEL)", "Transit / Gateway Hub": "London (LHR)", "Sector Label": "Air India AI-161 (DEL → LHR)"},
    {"Leg Type": "LEG 2", "Route Code": "BLR-INTL-ONW", "Airline Name": "Connecting Carrier", "Flight No.": "BLR-Onward", "Origin Hub": "Bangalore (BLR)", "Transit / Gateway Hub": "Onward Destination", "Sector Label": "Bangalore International Onward (BLR → Dest)"},
    {"Leg Type": "LEG 2", "Route Code": "DXB-EUROPE-ONW", "Airline Name": "Emirates", "Flight No.": "EK-Connecting", "Origin Hub": "Dubai (DXB)", "Transit / Gateway Hub": "Onward Destination", "Sector Label": "Emirates Onward (DXB → Dest)"},
    {"Leg Type": "LEG 2", "Route Code": "SIN-APAC-ONW", "Airline Name": "Singapore Airlines", "Flight No.": "SQ-Connecting", "Origin Hub": "Singapore (SIN)", "Transit / Gateway Hub": "Onward Destination", "Sector Label": "Singapore Airlines Onward (SIN → Dest)"},
    {"Leg Type": "LEG 2", "Route Code": "FRA-USA-ONW", "Airline Name": "Lufthansa", "Flight No.": "LH-400", "Origin Hub": "Frankfurt (FRA)", "Transit / Gateway Hub": "New York (JFK)", "Sector Label": "Lufthansa LH-400 (FRA → JFK)"},
]

DIRECT_MODE_OPTIONS = [
    "Direct from Chennai (MAA)",
    "Ramp Transfer via Mumbai (BOM)",
    "Ramp Transfer via Delhi (DEL)",
    "Ramp Transfer via Bangalore (BLR)",
]


def derive_effective_routing_path(conn_type, direct_mode, transit_country, leg1_str, leg2_str):
    """Derives the standardized routing pathway classification from LEG 1, LEG 2, Direct Mode, and Transit Country."""
    if conn_type == "Suspended":
        return "Suspended Route"
    if conn_type == "Direct":
        if "Mumbai" in direct_mode or "BOM" in direct_mode:
            return "Ramp Transfer via Mumbai (BOM)"
        if "Delhi" in direct_mode or "DEL" in direct_mode:
            return "Ramp Transfer via Delhi (DEL)"
        if "Bangalore" in direct_mode or "Bengaluru" in direct_mode or "BLR" in direct_mode:
            return "Ramp Transfer via Bangalore (BLR)"
        return "Direct from Chennai (MAA)"

    combined = f"{transit_country} {leg1_str} {leg2_str}".upper()
    has_bom = any(tok in combined for tok in ["MUMBAI", "(BOM)", "BOM →", "→ BOM", "BOM-"])
    has_del = any(tok in combined for tok in ["DELHI", "(DEL)", "DEL →", "→ DEL", "DEL-"])
    has_blr = any(tok in combined for tok in ["BANGALORE", "BENGALURU", "(BLR)", "BLR →", "→ BLR", "BLR-"])

    hubs = []
    if has_bom:
        hubs.append("Mumbai (BOM)")
    if has_del:
        hubs.append("Delhi (DEL)")
    if has_blr:
        hubs.append("Bangalore (BLR)")
    if hubs:
        return "Via " + " & ".join(hubs)
    if transit_country and transit_country != "—":
        return f"Via {transit_country} (Foreign Hub)"
    return "Via Foreign Transit Hub (LEG 1 + LEG 2)"



MARKETING_EXEC_DB_FILE = "marketing_executives.db"



import urllib.request
import urllib.error


def _clean_ctrl(val):
    return "".join(ch for ch in str(val or "") if ord(ch) >= 32 and ord(ch) != 127)


def _supabase_config():
    url = _clean_ctrl(get_secret("SUPABASE_URL", "")).strip().rstrip("/")
    key = _clean_ctrl(get_secret("SUPABASE_KEY", "")).strip()
    bucket = _clean_ctrl(get_secret("SUPABASE_OM_BUCKET", "om-pdfs")).strip() or "om-pdfs"
    if url and key:
        return url, key, bucket
    return None, None, bucket


def _supabase_enabled():
    url, key, _ = _supabase_config()
    return bool(url and key)


def _sb_headers(key, prefer=None, content_type="application/json"):
    hdrs = {
        "apikey": key,
        "Authorization": f"Bearer {key}",
    }
    if content_type:
        hdrs["Content-Type"] = content_type
    if prefer:
        hdrs["Prefer"] = prefer
    return hdrs


def sb_select(table, params=""):
    url, key, _ = _supabase_config()
    if not url:
        return None
    endpoint = f"{url}/rest/v1/{table}" + (f"?{params}" if params else "")
    req = urllib.request.Request(endpoint, headers=_sb_headers(key, content_type=None), method="GET")
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Supabase SELECT {table} HTTP {e.code}: {err_body}") from e


def sb_insert(table, rows):
    url, key, _ = _supabase_config()
    if not url or not rows:
        return
    endpoint = f"{url}/rest/v1/{table}"
    payload = json.dumps(rows).encode("utf-8")
    req = urllib.request.Request(
        endpoint,
        data=payload,
        headers=_sb_headers(key, prefer="return=minimal"),
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            resp.read()
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Supabase INSERT {table} HTTP {e.code}: {err_body}") from e


def sb_upsert(table, rows, on_conflict):
    url, key, _ = _supabase_config()
    if not url or not rows:
        return
    conflict_cols = [c.strip() for c in str(on_conflict or "").split(",") if c.strip()]
    if conflict_cols:
        deduped = {}
        for r in rows:
            k = tuple(str(r.get(c, "")).strip() for c in conflict_cols)
            deduped[k] = r
        rows_clean = list(deduped.values())
    else:
        rows_clean = list(rows)
    q = urllib.parse.urlencode({"on_conflict": on_conflict})
    endpoint = f"{url}/rest/v1/{table}?{q}"
    # Chunk large payloads (e.g. category_tariff_master)
    chunk_size = 200
    for i in range(0, len(rows_clean), chunk_size):
        payload = json.dumps(rows_clean[i:i + chunk_size]).encode("utf-8")
        req = urllib.request.Request(
            endpoint,
            data=payload,
            headers=_sb_headers(key, prefer="resolution=merge-duplicates,return=minimal"),
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                resp.read()
        except urllib.error.HTTPError as e:
            err_body = e.read().decode("utf-8", errors="replace")
            raise RuntimeError(f"Supabase UPSERT {table} (on_conflict={on_conflict}, rows={len(rows_clean)}) HTTP {e.code}: {err_body}") from e


def sb_update(table, filter_query, values_dict):
    url, key, _ = _supabase_config()
    if not url:
        return
    endpoint = f"{url}/rest/v1/{table}?{filter_query}"
    payload = json.dumps(values_dict).encode("utf-8")
    req = urllib.request.Request(
        endpoint,
        data=payload,
        headers=_sb_headers(key, prefer="return=minimal"),
        method="PATCH",
    )
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            resp.read()
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Supabase UPDATE {table} HTTP {e.code}: {err_body}") from e


def sb_delete(table, filter_query):
    url, key, _ = _supabase_config()
    if not url:
        return
    endpoint = f"{url}/rest/v1/{table}?{filter_query}"
    req = urllib.request.Request(endpoint, headers=_sb_headers(key, content_type=None), method="DELETE")
    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            resp.read()
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Supabase DELETE {table} HTTP {e.code}: {err_body}") from e


def _storage_object_url(url, bucket, object_path):
    safe_bucket = urllib.parse.quote(_clean_ctrl(bucket).strip(), safe="")
    safe_path = urllib.parse.quote(_clean_ctrl(object_path).lstrip("/"), safe="/")
    return f"{url}/storage/v1/object/{safe_bucket}/{safe_path}"


def sb_upload_pdf(object_path, pdf_bytes):
    url, key, bucket = _supabase_config()
    if not url:
        return False
    endpoint = _storage_object_url(url, bucket, object_path)
    hdrs = _sb_headers(key, content_type="application/pdf")
    hdrs["x-upsert"] = "true"
    req = urllib.request.Request(endpoint, data=pdf_bytes, headers=hdrs, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            resp.read()
        return True
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Supabase Storage UPLOAD HTTP {e.code}: {err_body}") from e


def sb_download_pdf(object_path):
    url, key, bucket = _supabase_config()
    if not url or not object_path:
        return None
    endpoint = _storage_object_url(url, bucket, object_path)
    req = urllib.request.Request(endpoint, headers=_sb_headers(key, content_type=None), method="GET")
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return resp.read()
    except urllib.error.HTTPError:
        return None


def sb_delete_pdf(object_path):
    url, key, bucket = _supabase_config()
    if not url or not object_path:
        return
    endpoint = _storage_object_url(url, bucket, object_path)
    req = urllib.request.Request(endpoint, headers=_sb_headers(key, content_type=None), method="DELETE")
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            resp.read()
    except Exception:
        pass


def get_db_backend_summary():
    sb_url, sb_key, sb_bucket = _supabase_config()
    if sb_url and sb_key:
        host = sb_url.split("/")[2] if "://" in sb_url else sb_url
        return {
            "routing_mode": "Supabase (PostgreSQL REST)",
            "routing_host": host,
            "routing_warn": None,
            "me_mode": "Supabase (PostgreSQL REST)",
            "me_host": f"{host} | Bucket: {sb_bucket}",
            "me_warn": None,
        }
    raw_url = str(get_secret("SUPABASE_URL", "") or "").strip()
    raw_key = str(get_secret("SUPABASE_KEY", "") or "").strip()
    warn = None
    if raw_url and not raw_key:
        warn = "SUPABASE_KEY is missing in Secrets; falling back to local SQLite."
    elif raw_key and not raw_url:
        warn = "SUPABASE_URL is missing in Secrets; falling back to local SQLite."
    return {
        "routing_mode": "Local SQLite (fallback)",
        "routing_host": "local",
        "routing_warn": warn,
        "me_mode": "Local SQLite (fallback)",
        "me_host": "local",
        "me_warn": warn,
    }


def get_me_db_conn():
    conn = sqlite3.connect(MARKETING_EXEC_DB_FILE, check_same_thread=False)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    return conn


def hash_me_password(plain_pwd):
    pwd_str = str(plain_pwd or "")
    if not pwd_str:
        return ""
    salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", pwd_str.encode("utf-8"), salt.encode("utf-8"), 120000).hex()
    return f"pbkdf2_sha256${salt}${digest}"


def verify_me_password(plain_pwd, stored_hash):
    pwd_str = str(plain_pwd or "")
    sh = str(stored_hash or "").strip()
    if not pwd_str or not sh:
        return False
    parts = sh.split("$")
    if len(parts) != 3 or parts[0] != "pbkdf2_sha256":
        return False
    _, salt, expected_hex = parts
    actual_hex = hashlib.pbkdf2_hmac("sha256", pwd_str.encode("utf-8"), salt.encode("utf-8"), 120000).hex()
    return secrets.compare_digest(actual_hex, expected_hex)


def init_marketing_exec_db():
    if _supabase_enabled():
        return
    conn = get_me_db_conn()
    try:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS marketing_executives (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                exec_name TEXT NOT NULL UNIQUE,
                designation TEXT NOT NULL DEFAULT 'Marketing Executive',
                circle_office TEXT DEFAULT 'IBC, Foreign Post, Chennai',
                password_hash TEXT DEFAULT '',
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT DEFAULT '',
                updated_at TEXT DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS idx_me_active ON marketing_executives(active, exec_name);
            """
        )
        cols_existing = [r[1] for r in conn.execute("PRAGMA table_info(marketing_executives)").fetchall()]
        if "password_hash" not in cols_existing:
            conn.execute("ALTER TABLE marketing_executives ADD COLUMN password_hash TEXT DEFAULT ''")
        conn.commit()
    finally:
        conn.close()


def set_marketing_executive_password(exec_id, plain_pwd):
    pwd_str = str(plain_pwd or "").strip()
    if len(pwd_str) < 4:
        raise ValueError("Password must be at least 4 characters long.")
    init_marketing_exec_db()
    ts_now = get_ist_timestamp()
    pwd_hash = hash_me_password(pwd_str)
    if _supabase_enabled():
        sb_update("marketing_executives", f"id=eq.{int(exec_id)}", {"password_hash": pwd_hash, "updated_at": ts_now})
        return
    conn = get_me_db_conn()
    try:
        conn.execute(
            "UPDATE marketing_executives SET password_hash = ?, updated_at = ? WHERE id = ?",
            (pwd_hash, ts_now, int(exec_id)),
        )
        conn.commit()
    finally:
        conn.close()


def load_marketing_executives(active_only=False):
    if _supabase_enabled():
        cols = "id,exec_name,designation,circle_office,password_hash,active,created_at,updated_at"
        q = f"select={cols}&active=eq.1&order=exec_name.asc" if active_only else f"select={cols}&order=active.desc,exec_name.asc"
        rows = sb_select("marketing_executives", q) or []
        return pd.DataFrame(rows, columns=["id", "exec_name", "designation", "circle_office", "password_hash", "active", "created_at", "updated_at"])
    init_marketing_exec_db()
    conn = get_me_db_conn()
    try:
        if active_only:
            return pd.read_sql_query(
                """
                SELECT id, exec_name, designation, circle_office, password_hash, active, created_at, updated_at
                FROM marketing_executives
                WHERE active = 1
                ORDER BY exec_name ASC
                """,
                conn,
            )
        return pd.read_sql_query(
            """
            SELECT id, exec_name, designation, circle_office, password_hash, active, created_at, updated_at
            FROM marketing_executives
            ORDER BY active DESC, exec_name ASC
            """,
            conn,
        )
    finally:
        conn.close()


def upsert_marketing_executive(exec_name, designation, circle_office="IBC, Foreign Post, Chennai", active=True, password=None):
    clean_name = str(exec_name or "").strip()
    clean_desg = str(designation or "").strip() or "Marketing Executive"
    clean_circ = str(circle_office or "").strip() or "IBC, Foreign Post, Chennai"
    if not clean_name:
        raise ValueError("Executive Name cannot be empty.")
    init_marketing_exec_db()
    ts_now = get_ist_timestamp()
    act_val = 1 if active else 0
    pwd_clean = str(password or "").strip()
    if pwd_clean and len(pwd_clean) < 4:
        raise ValueError("Password must be at least 4 characters long.")
    if _supabase_enabled():
        existing_rows = sb_select("marketing_executives", f"select=password_hash&exec_name=ilike.{urllib.parse.quote(clean_name)}") or []
        existing_hash = str(existing_rows[0].get("password_hash") or "") if existing_rows else ""
        final_hash = hash_me_password(pwd_clean) if pwd_clean else existing_hash
        sb_upsert(
            "marketing_executives",
            [{
                "exec_name": clean_name,
                "designation": clean_desg,
                "circle_office": clean_circ,
                "password_hash": final_hash,
                "active": act_val,
                "created_at": ts_now,
                "updated_at": ts_now,
            }],
            on_conflict="exec_name",
        )
        return
    conn = get_me_db_conn()
    try:
        existing = conn.execute(
            "SELECT password_hash FROM marketing_executives WHERE LOWER(exec_name) = LOWER(?)",
            (clean_name,),
        ).fetchone()
        existing_hash = str(existing[0] or "") if existing else ""
        final_hash = hash_me_password(pwd_clean) if pwd_clean else existing_hash
        conn.execute(
            """
            INSERT INTO marketing_executives (exec_name, designation, circle_office, password_hash, active, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(exec_name) DO UPDATE SET
                designation=excluded.designation,
                circle_office=excluded.circle_office,
                password_hash=excluded.password_hash,
                active=excluded.active,
                updated_at=excluded.updated_at
            """,
            (clean_name, clean_desg, clean_circ, final_hash, act_val, ts_now, ts_now),
        )
        conn.commit()
    finally:
        conn.close()


def save_marketing_executives_bulk(df_me):
    init_marketing_exec_db()
    ts_now = get_ist_timestamp()
    if _supabase_enabled():
        existing_rows = sb_select("marketing_executives", "select=exec_name,password_hash") or []
        existing_hashes = {str(r.get("exec_name", "")).strip().lower(): str(r.get("password_hash") or "") for r in existing_rows}
        sb_delete("marketing_executives", "id=gt.0")
        rows = []
        seen = set()
        for _, r in df_me.iterrows():
            name = str(r.get("Executive Name", r.get("exec_name", "")) or "").strip()
            if not name or name.lower() in seen:
                continue
            seen.add(name.lower())
            desg = str(r.get("Designation", r.get("designation", "Marketing Executive")) or "").strip() or "Marketing Executive"
            circ = str(r.get("Office / Circle", r.get("circle_office", "IBC, Foreign Post, Chennai")) or "").strip() or "IBC, Foreign Post, Chennai"
            raw_act = r.get("Active", r.get("active", True))
            act_val = 1 if (raw_act is True or str(raw_act).strip().lower() in ("1", "true", "yes")) else 0
            rows.append({
                "exec_name": name,
                "designation": desg,
                "circle_office": circ,
                "password_hash": existing_hashes.get(name.lower(), ""),
                "active": act_val,
                "created_at": ts_now,
                "updated_at": ts_now,
            })
        if rows:
            sb_insert("marketing_executives", rows)
        return
    conn = get_me_db_conn()
    try:
        existing_hashes = {
            str(name).strip().lower(): str(ph or "")
            for name, ph in conn.execute("SELECT exec_name, password_hash FROM marketing_executives").fetchall()
        }
        conn.execute("DELETE FROM marketing_executives")
        rows = []
        seen = set()
        for _, r in df_me.iterrows():
            name = str(r.get("Executive Name", r.get("exec_name", "")) or "").strip()
            if not name or name.lower() in seen:
                continue
            seen.add(name.lower())
            desg = str(r.get("Designation", r.get("designation", "Marketing Executive")) or "").strip() or "Marketing Executive"
            circ = str(r.get("Office / Circle", r.get("circle_office", "IBC, Foreign Post, Chennai")) or "").strip() or "IBC, Foreign Post, Chennai"
            raw_act = r.get("Active", r.get("active", True))
            act_val = 1 if (raw_act is True or str(raw_act).strip().lower() in ("1", "true", "yes")) else 0
            ph_keep = existing_hashes.get(name.lower(), "")
            rows.append((name, desg, circ, ph_keep, act_val, ts_now, ts_now))
        if rows:
            conn.executemany(
                """
                INSERT INTO marketing_executives (exec_name, designation, circle_office, password_hash, active, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                rows,
            )
        conn.commit()
    finally:
        conn.close()


def delete_marketing_executive(exec_id):
    if _supabase_enabled():
        sb_delete("marketing_executives", f"id=eq.{int(exec_id)}")
        return
    init_marketing_exec_db()
    conn = get_routing_db_conn() if False else get_me_db_conn()
    try:
        conn.execute("DELETE FROM marketing_executives WHERE id = ?", (int(exec_id),))
        conn.commit()
    finally:
        conn.close()


def get_routing_db_conn():
    conn = sqlite3.connect(ROUTING_DB_FILE, check_same_thread=False)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    return conn


def init_routing_db(country_list):
    """Creates indexed SQLite tables (`routing_master` and `leg_sector_master`) and migrates legacy JSON files once."""
    if _supabase_enabled():
        # Seed leg_sector_master in Supabase if empty
        try:
            legs_existing = sb_select("leg_sector_master", "select=id&limit=1") or []
            if not legs_existing:
                sb_insert("leg_sector_master", [
                    {
                        "leg_type": str(r.get("Leg Type", "LEG 1")).strip() or "LEG 1",
                        "route_code": str(r.get("Route Code", "") or "").strip(),
                        "airline_name": str(r.get("Airline Name", "") or "").strip(),
                        "flight_no": str(r.get("Flight No.", "") or "").strip(),
                        "origin_hub": str(r.get("Origin Hub", "") or "").strip(),
                        "gateway_hub": str(r.get("Transit / Gateway Hub", "") or "").strip(),
                        "sector_label": str(r.get("Sector Label", "") or "").strip(),
                    }
                    for r in DEFAULT_LEG_MASTER
                    if str(r.get("Sector Label", "") or "").strip()
                ])
        except Exception:
            pass
        # Seed missing countries into routing_master in Supabase
        try:
            existing_rows = sb_select("routing_master", "select=destination") or []
            existing_dests = {r.get("destination") for r in existing_rows}
            missing = [c for c in country_list if c not in existing_dests]
            if missing:
                ts_init = get_ist_timestamp()
                sb_upsert("routing_master", [
                    {
                        "destination": c,
                        "connectivity_type": "Transit via Other Country",
                        "direct_mode": "—",
                        "routing_classification": "Via Foreign Transit Hub (LEG 1 + LEG 2)",
                        "transit_country": "—",
                        "transit_type": "Closed Transit",
                        "suspension_type": "—",
                        "leg1_sector": "",
                        "leg2_sector": "",
                        "remarks": "",
                        "updated_at": ts_init,
                    }
                    for c in missing
                ], on_conflict="destination")
        except Exception:
            pass
        return
    conn = get_routing_db_conn()
    try:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS leg_sector_master (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                leg_type TEXT NOT NULL,
                route_code TEXT DEFAULT '',
                airline_name TEXT DEFAULT '',
                flight_no TEXT DEFAULT '',
                origin_hub TEXT DEFAULT '',
                gateway_hub TEXT DEFAULT '',
                sector_label TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_leg_type ON leg_sector_master(leg_type);

            CREATE TABLE IF NOT EXISTS routing_master (
                destination TEXT PRIMARY KEY,
                connectivity_type TEXT NOT NULL,
                direct_mode TEXT DEFAULT '—',
                routing_classification TEXT NOT NULL,
                transit_country TEXT DEFAULT '—',
                transit_type TEXT DEFAULT '—',
                suspension_type TEXT DEFAULT '—',
                leg1_sector TEXT DEFAULT '',
                leg2_sector TEXT DEFAULT '',
                remarks TEXT DEFAULT '',
                updated_at TEXT DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS idx_routing_conn ON routing_master(connectivity_type);
            CREATE INDEX IF NOT EXISTS idx_routing_class ON routing_master(routing_classification);

            CREATE TABLE IF NOT EXISTS custom_destinations (
                destination TEXT PRIMARY KEY,
                created_at TEXT DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS om_notifications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                order_date TEXT NOT NULL,
                subject TEXT NOT NULL,
                category TEXT DEFAULT 'Office Memorandum',
                file_name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                uploaded_by TEXT DEFAULT 'Super user',
                uploaded_at TEXT DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS idx_om_order_date ON om_notifications(order_date DESC);

            CREATE TABLE IF NOT EXISTS airline_handover_logs (
                handover_date TEXT PRIMARY KEY,
                handover_iso_date TEXT DEFAULT '',
                source_filename TEXT DEFAULT '',
                total_bags INTEGER DEFAULT 0,
                total_weight_kg REAL DEFAULT 0.0,
                uploaded_by TEXT DEFAULT '',
                uploaded_at TEXT DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS airline_handover_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                handover_date TEXT NOT NULL,
                handover_iso_date TEXT DEFAULT '',
                flight_route TEXT NOT NULL,
                airline_name TEXT NOT NULL,
                receptacle_id TEXT NOT NULL,
                ibc_branch TEXT DEFAULT '',
                mail_category TEXT DEFAULT '',
                impc_code TEXT DEFAULT '',
                mail_subclass TEXT DEFAULT '',
                despatch_no TEXT DEFAULT '',
                receptacle_no TEXT DEFAULT '',
                weight_kg REAL DEFAULT 0.0,
                country_iso TEXT DEFAULT '',
                destination_name TEXT DEFAULT '',
                configured_pathway TEXT DEFAULT '',
                configured_leg1 TEXT DEFAULT '',
                configured_leg2 TEXT DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS idx_handover_date ON airline_handover_items(handover_date);
            CREATE INDEX IF NOT EXISTS idx_handover_iso_date ON airline_handover_items(handover_iso_date);
            CREATE INDEX IF NOT EXISTS idx_handover_airline ON airline_handover_items(airline_name);
            CREATE INDEX IF NOT EXISTS idx_handover_dest ON airline_handover_items(destination_name);

            CREATE TABLE IF NOT EXISTS category_tariff_master (
                destination TEXT NOT NULL,
                category_key TEXT NOT NULL,
                available TEXT DEFAULT 'Yes',
                first_slab_gst REAL DEFAULT 0.0,
                addl_slab_gst REAL DEFAULT 0.0,
                slab_grams INTEGER DEFAULT 250,
                max_weight_kg REAL DEFAULT 2.0,
                updated_at TEXT DEFAULT '',
                PRIMARY KEY (destination, category_key)
            );
            CREATE INDEX IF NOT EXISTS idx_cat_tariff_dest ON category_tariff_master(destination);
            """
        )

        # Normalize any legacy connectivity_type string in existing DB
        conn.execute(
            "UPDATE routing_master SET connectivity_type = 'Transit via Other Country' WHERE connectivity_type LIKE 'Transit via Other Country (%'"
        )

        # Safely migrate older airline_handover_logs / items tables to include handover_iso_date
        for tbl_name in ("airline_handover_logs", "airline_handover_items"):
            cols_existing = [r[1] for r in conn.execute(f"PRAGMA table_info({tbl_name})").fetchall()]
            if "handover_iso_date" not in cols_existing:
                conn.execute(f"ALTER TABLE {tbl_name} ADD COLUMN handover_iso_date TEXT DEFAULT ''")
            rows_no_iso = conn.execute(
                f"SELECT DISTINCT handover_date FROM {tbl_name} WHERE handover_iso_date IS NULL OR handover_iso_date = ''"
            ).fetchall()
            for (hd_str,) in rows_no_iso:
                try:
                    iso_val = datetime.strptime(str(hd_str).strip(), "%d-%b-%Y").strftime("%Y-%m-%d")
                except Exception:
                    iso_val = str(hd_str).strip()
                conn.execute(
                    f"UPDATE {tbl_name} SET handover_iso_date = ? WHERE handover_date = ?",
                    (iso_val, hd_str),
                )

        # 1. Seed / migrate leg_sector_master if empty
        leg_cnt = conn.execute("SELECT COUNT(*) FROM leg_sector_master").fetchone()[0]
        if leg_cnt == 0:
            seed_legs = DEFAULT_LEG_MASTER
            if os.path.exists(LEG_MASTER_FILE):
                try:
                    with open(LEG_MASTER_FILE, "r", encoding="utf-8") as f:
                        raw_legs = json.load(f)
                        if isinstance(raw_legs, list) and len(raw_legs) > 0:
                            seed_legs = raw_legs
                except Exception:
                    pass
            conn.executemany(
                """
                INSERT INTO leg_sector_master (leg_type, route_code, airline_name, flight_no, origin_hub, gateway_hub, sector_label)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                [
                    (
                        str(r.get("Leg Type", "LEG 1")).strip() or "LEG 1",
                        str(r.get("Route Code", "") or "").strip(),
                        str(r.get("Airline Name", "") or "").strip(),
                        str(r.get("Flight No.", "") or "").strip(),
                        str(r.get("Origin Hub", "") or "").strip(),
                        str(r.get("Transit / Gateway Hub", "") or "").strip(),
                        str(r.get("Sector Label", "") or "").strip(),
                    )
                    for r in seed_legs
                    if str(r.get("Sector Label", "") or "").strip()
                ],
            )

        # 2. Seed / sync routing_master with all countries in country_list
        existing_dests = {row[0] for row in conn.execute("SELECT destination FROM routing_master").fetchall()}
        missing_dests = [c for c in country_list if c not in existing_dests]
        if missing_dests:
            saved_map = {}
            if os.path.exists(ROUTING_CONFIG_FILE):
                try:
                    with open(ROUTING_CONFIG_FILE, "r", encoding="utf-8") as f:
                        raw = json.load(f)
                        if isinstance(raw, dict):
                            saved_map = raw
                        elif isinstance(raw, list):
                            for item in raw:
                                c_name = str(item.get("Destination", "")).strip()
                                if c_name:
                                    saved_map[c_name] = item
                except Exception:
                    saved_map = {}

            ts_init = get_ist_timestamp()
            insert_rows = []
            for c in missing_dests:
                rec = saved_map.get(c, {})
                raw_conn = str(rec.get("Connectivity Type", "Transit via Other Country")).strip()
                if raw_conn == "Suspended" or raw_conn.startswith("Suspended"):
                    conn_type = "Suspended"
                    susp_type = rec.get("Suspension Type", "Temporary Suspension")
                    if susp_type not in ["Temporary Suspension", "No Service Available"]:
                        susp_type = "Temporary Suspension"
                    dir_mode, transit_country, transit_mode, leg1, leg2 = "—", "—", "—", "—", "—"
                elif raw_conn.startswith("Direct"):
                    conn_type = "Direct"
                    susp_type = "—"
                    raw_dm = str(rec.get("Direct Mode", "Direct from Chennai (MAA)")).strip()
                    if raw_dm in ["Airlift from Chennai (MAA)", "Direct from Chennai (MAA)"]:
                        dir_mode = "Direct from Chennai (MAA)"
                    elif "Mumbai" in raw_dm or "BOM" in raw_dm:
                        dir_mode = "Ramp Transfer via Mumbai (BOM)"
                    elif "Delhi" in raw_dm or "DEL" in raw_dm or raw_dm == "Ramp Transfer":
                        dir_mode = "Ramp Transfer via Delhi (DEL)"
                    else:
                        dir_mode = "Direct from Chennai (MAA)"
                    transit_country, transit_mode = "—", "—"
                    leg1 = str(rec.get("LEG 1 Airline & Sector", "") or "").strip()
                    leg2 = str(rec.get("LEG 2 Airline & Sector", "") or "").strip() if "Ramp Transfer" in dir_mode else "—"
                else:
                    conn_type = "Transit via Other Country"
                    susp_type, dir_mode = "—", "—"
                    transit_country = str(rec.get("Transit Country", "") or "").strip() or "—"
                    t_mode = str(rec.get("Transit Type", "Closed Transit")).strip()
                    transit_mode = t_mode if t_mode in ["Closed Transit", "Open Transit"] else "Closed Transit"
                    leg1 = str(rec.get("LEG 1 Airline & Sector", "") or "").strip()
                    leg2 = str(rec.get("LEG 2 Airline & Sector", "") or "").strip()

                eff_route = derive_effective_routing_path(conn_type, dir_mode, transit_country, leg1, leg2)
                remarks = str(rec.get("Remarks", "") or "").strip()
                insert_rows.append((c, conn_type, dir_mode, eff_route, transit_country, transit_mode, susp_type, leg1, leg2, remarks, ts_init))

            conn.executemany(
                """
                INSERT OR IGNORE INTO routing_master
                (destination, connectivity_type, direct_mode, routing_classification, transit_country, transit_type, suspension_type, leg1_sector, leg2_sector, remarks, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                insert_rows,
            )

        conn.commit()
    finally:
        conn.close()



def get_all_destinations_list(excel_countries):
    """Combines Excel master country list with any Super user-added destinations in Supabase/SQLite."""
    if _supabase_enabled():
        try:
            db_custom = [r["destination"] for r in (sb_select("custom_destinations", "select=destination") or [])]
            db_routing = [r["destination"] for r in (sb_select("routing_master", "select=destination") or [])]
        except Exception:
            db_custom, db_routing = [], []
        return sorted([c for c in (set(excel_countries) | set(db_custom) | set(db_routing)) if str(c).strip()])
    conn = get_routing_db_conn()
    try:
        conn.execute("CREATE TABLE IF NOT EXISTS custom_destinations (destination TEXT PRIMARY KEY, created_at TEXT DEFAULT '')")
        db_custom = [r[0] for r in conn.execute("SELECT destination FROM custom_destinations").fetchall()]
        db_routing = [r[0] for r in conn.execute("SELECT destination FROM routing_master").fetchall()]
    except Exception:
        db_custom, db_routing = [], []
    finally:
        conn.close()
    combined = set(excel_countries) | set(db_custom) | set(db_routing)
    return sorted([c for c in combined if str(c).strip()])


def add_new_destination_to_system(
    dest_name,
    excel_path,
    conn_type="Direct",
    direct_mode="Direct from Chennai (MAA)",
    transit_country="—",
    transit_type="Closed Transit",
    suspension_type="Temporary Suspension",
    leg1_sector="",
    leg2_sector="",
    remarks="",
    ems_doc_avail="No",
    ems_doc_f250=0.0,
    ems_doc_a250=0.0,
    ems_doc_max=0.0,
    ems_mer_avail="No",
    ems_mer_f250=0.0,
    ems_mer_a250=0.0,
    ems_mer_max=0.0,
    ap_avail="No",
    ap_f250=0.0,
    ap_a250=0.0,
    ap_max=0.0,
    itps_avail="No",
    itps_f50=0.0,
    itps_a50=0.0,
    itps_max=0.0,
):
    """Adds a brand-new destination to SQLite (`custom_destinations` & `routing_master`) AND appends it to the master Excel workbook."""
    clean_dest = str(dest_name).strip()
    if not clean_dest:
        raise ValueError("Destination name cannot be empty.")

    ts_now = get_ist_timestamp()

    # 1. Insert into SQLite custom_destinations & routing_master
    if conn_type == "Suspended":
        d_mode, t_cntry, t_mode, s_type, l1, l2 = "—", "—", "—", suspension_type, "—", "—"
    elif conn_type == "Direct":
        d_mode = direct_mode if direct_mode in DIRECT_MODE_OPTIONS else "Direct from Chennai (MAA)"
        t_cntry, t_mode, s_type = "—", "—", "—"
        l1 = str(leg1_sector or "").strip()
        l2 = str(leg2_sector or "").strip() if "Ramp Transfer" in d_mode else "—"
    else:
        conn_type = "Transit via Other Country"
        d_mode, s_type = "—", "—"
        t_cntry = str(transit_country or "").strip() or "—"
        t_mode = transit_type if transit_type in ["Closed Transit", "Open Transit"] else "Closed Transit"
        l1 = str(leg1_sector or "").strip()
        l2 = str(leg2_sector or "").strip()

    eff_route = derive_effective_routing_path(conn_type, d_mode, t_cntry, l1, l2)
    clean_rem = str(remarks or "").strip()

    conn = get_routing_db_conn()
    try:
        conn.execute(
            "INSERT OR REPLACE INTO custom_destinations (destination, created_at) VALUES (?, ?)",
            (clean_dest, ts_now),
        )
        conn.execute(
            """
            INSERT INTO routing_master
            (destination, connectivity_type, direct_mode, routing_classification, transit_country, transit_type, suspension_type, leg1_sector, leg2_sector, remarks, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(destination) DO UPDATE SET
                connectivity_type=excluded.connectivity_type,
                direct_mode=excluded.direct_mode,
                routing_classification=excluded.routing_classification,
                transit_country=excluded.transit_country,
                transit_type=excluded.transit_type,
                suspension_type=excluded.suspension_type,
                leg1_sector=excluded.leg1_sector,
                leg2_sector=excluded.leg2_sector,
                remarks=excluded.remarks,
                updated_at=excluded.updated_at
            """,
            (clean_dest, conn_type, d_mode, eff_route, t_cntry, t_mode, s_type, l1, l2, clean_rem, ts_now),
        )
        conn.commit()
    finally:
        conn.close()

    # 2. Append to Excel workbook (`LookupLists` and `Service Availability Master`) so Tariff Calculator also includes it
    if os.path.exists(excel_path):
        wb = openpyxl.load_workbook(excel_path)
        ws_lk = wb["LookupLists"]
        existing_lk = {
            str(ws_lk.cell(r, 5).value).strip().upper()
            for r in range(2, ws_lk.max_row + 1)
            if ws_lk.cell(r, 5).value
        }
        if clean_dest.upper() not in existing_lk:
            # Find last non-empty row in Column E (col 5 = Country_Name)
            last_lk_r = 1
            for r in range(ws_lk.max_row, 1, -1):
                if ws_lk.cell(r, 5).value is not None and str(ws_lk.cell(r, 5).value).strip() != "":
                    last_lk_r = r
                    break
            nr = last_lk_r + 1
            ws_lk.cell(nr, 5).value = clean_dest
            ws_lk.cell(nr, 6).value = float(ems_doc_f250)
            ws_lk.cell(nr, 7).value = float(ems_doc_a250)
            ws_lk.cell(nr, 8).value = float(ems_doc_max)
            ws_lk.cell(nr, 9).value = float(ems_mer_f250)
            ws_lk.cell(nr, 10).value = float(ems_mer_a250)
            ws_lk.cell(nr, 11).value = float(ems_mer_max)
            ws_lk.cell(nr, 12).value = float(ap_f250)
            ws_lk.cell(nr, 13).value = float(ap_a250)
            ws_lk.cell(nr, 14).value = float(ap_max)
            ws_lk.cell(nr, 15).value = float(itps_f50)
            ws_lk.cell(nr, 16).value = float(itps_a50)
            ws_lk.cell(nr, 17).value = float(itps_max)

        ws_av = wb["Service Availability Master"]
        existing_av = {
            str(ws_av.cell(r, 2).value).strip().upper()
            for r in range(5, ws_av.max_row + 1)
            if ws_av.cell(r, 2).value
        }
        if clean_dest.upper() not in existing_av:
            last_av_r = 4
            for r in range(ws_av.max_row, 4, -1):
                if ws_av.cell(r, 2).value is not None and str(ws_av.cell(r, 2).value).strip() != "":
                    last_av_r = r
                    break
            nav = last_av_r + 1
            ws_av.cell(nav, 1).value = nav - 4
            ws_av.cell(nav, 2).value = clean_dest
            ws_av.cell(nav, 3).value = ems_doc_avail
            ws_av.cell(nav, 5).value = ems_mer_avail
            ws_av.cell(nav, 7).value = ap_avail
            ws_av.cell(nav, 9).value = itps_avail

        wb.save(excel_path)
        load_data_cached.clear()


def load_leg_master():
    if _supabase_enabled():
        rows = sb_select("leg_sector_master", "select=leg_type,route_code,airline_name,flight_no,origin_hub,gateway_hub,sector_label&order=leg_type.asc,id.asc") or []
        return pd.DataFrame([
            {
                "Leg Type": r.get("leg_type", "LEG 1"),
                "Route Code": r.get("route_code", ""),
                "Airline Name": r.get("airline_name", ""),
                "Flight No.": r.get("flight_no", ""),
                "Origin Hub": r.get("origin_hub", ""),
                "Transit / Gateway Hub": r.get("gateway_hub", ""),
                "Sector Label": r.get("sector_label", ""),
            }
            for r in rows
        ], columns=["Leg Type", "Route Code", "Airline Name", "Flight No.", "Origin Hub", "Transit / Gateway Hub", "Sector Label"])
    conn = get_routing_db_conn()
    try:
        df = pd.read_sql_query(
            """
            SELECT
                leg_type AS "Leg Type",
                route_code AS "Route Code",
                airline_name AS "Airline Name",
                flight_no AS "Flight No.",
                origin_hub AS "Origin Hub",
                gateway_hub AS "Transit / Gateway Hub",
                sector_label AS "Sector Label"
            FROM leg_sector_master
            ORDER BY leg_type ASC, id ASC
            """,
            conn,
        )
        return df
    finally:
        conn.close()


def save_leg_master(df_legs):
    clean = df_legs.dropna(subset=["Sector Label"]).copy()
    clean = clean[clean["Sector Label"].astype(str).str.strip() != ""]
    records = []
    for _, r in clean.iterrows():
        ltype = str(r.get("Leg Type", "LEG 1")).strip()
        if ltype not in ["LEG 1", "LEG 2"]:
            ltype = "LEG 1"
        records.append((
            ltype,
            str(r.get("Route Code", "") or "").strip(),
            str(r.get("Airline Name", "") or "").strip(),
            str(r.get("Flight No.", "") or "").strip(),
            str(r.get("Origin Hub", "") or "").strip(),
            str(r.get("Transit / Gateway Hub", "") or "").strip(),
            str(r.get("Sector Label", "") or "").strip(),
        ))
    if _supabase_enabled():
        sb_delete("leg_sector_master", "id=gt.0")
        if records:
            payload_legs = [
                {
                    "leg_type": _clean_ctrl(rec[0]).strip(),
                    "route_code": _clean_ctrl(rec[1]).strip(),
                    "airline_name": _clean_ctrl(rec[2]).strip(),
                    "flight_no": _clean_ctrl(rec[3]).strip(),
                    "origin_hub": _clean_ctrl(rec[4]).strip(),
                    "gateway_hub": _clean_ctrl(rec[5]).strip(),
                    "sector_label": _clean_ctrl(rec[6]).strip(),
                }
                for rec in records
            ]
            sb_insert("leg_sector_master", payload_legs)
        return
    conn = get_routing_db_conn()
    try:
        conn.execute("DELETE FROM leg_sector_master")
        conn.executemany(
            """
            INSERT INTO leg_sector_master (leg_type, route_code, airline_name, flight_no, origin_hub, gateway_hub, sector_label)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            records,
        )
        conn.commit()
    finally:
        conn.close()


def load_routing_data(country_list):
    """Real-time lookup for destination airline routing records (Supabase or SQLite)."""
    if _supabase_enabled():
        rows = sb_select("routing_master", "select=destination,connectivity_type,direct_mode,routing_classification,transit_country,transit_type,suspension_type,leg1_sector,leg2_sector,remarks,updated_at&order=destination.asc") or []
        df = pd.DataFrame([
            {
                "Destination": r.get("destination", ""),
                "Connectivity Type": r.get("connectivity_type", "Transit via Other Country"),
                "Direct / Ramp Option": r.get("direct_mode", "—"),
                "Routing Classification": r.get("routing_classification", ""),
                "Transit Country": r.get("transit_country", "—"),
                "Transit Type": r.get("transit_type", "—"),
                "Suspension Type": r.get("suspension_type", "—"),
                "LEG 1 Airline & Sector": r.get("leg1_sector", ""),
                "LEG 2 Airline & Sector": r.get("leg2_sector", ""),
                "Remarks": r.get("remarks", ""),
                "Last Updated": r.get("updated_at") or "—",
            }
            for r in rows
        ], columns=[
            "Destination", "Connectivity Type", "Direct / Ramp Option", "Routing Classification",
            "Transit Country", "Transit Type", "Suspension Type", "LEG 1 Airline & Sector",
            "LEG 2 Airline & Sector", "Remarks", "Last Updated",
        ])
        if country_list and not df.empty:
            df = df[df["Destination"].isin(country_list)].reset_index(drop=True)
        return df
    conn = get_routing_db_conn()
    try:
        df = pd.read_sql_query(
            """
            SELECT
                destination AS "Destination",
                connectivity_type AS "Connectivity Type",
                direct_mode AS "Direct / Ramp Option",
                routing_classification AS "Routing Classification",
                transit_country AS "Transit Country",
                transit_type AS "Transit Type",
                suspension_type AS "Suspension Type",
                leg1_sector AS "LEG 1 Airline & Sector",
                leg2_sector AS "LEG 2 Airline & Sector",
                remarks AS "Remarks",
                COALESCE(NULLIF(updated_at, ''), '—') AS "Last Updated"
            FROM routing_master
            ORDER BY destination ASC
            """,
            conn,
        )
        if country_list:
            df = df[df["Destination"].isin(country_list)].reset_index(drop=True)
        return df
    finally:
        conn.close()


def save_routing_data(df_routing):
    ts_now = get_ist_timestamp()
    rows_to_upsert = []
    for _, row in df_routing.iterrows():
        dest = str(row["Destination"]).strip()
        if not dest:
            continue
        conn_type = str(row["Connectivity Type"]).strip()
        if conn_type == "Suspended":
            susp_type = str(row.get("Suspension Type", "Temporary Suspension")).strip()
            if susp_type not in ["Temporary Suspension", "No Service Available"]:
                susp_type = "Temporary Suspension"
            dir_mode, t_country, t_mode, leg1, leg2 = "—", "—", "—", "—", "—"
        elif conn_type == "Direct":
            susp_type = "—"
            direct_mode = str(row.get("Direct / Ramp Option", row.get("Direct Mode", "Direct from Chennai (MAA)"))).strip()
            if direct_mode not in DIRECT_MODE_OPTIONS:
                direct_mode = "Direct from Chennai (MAA)"
            dir_mode = direct_mode
            t_country, t_mode = "—", "—"
            leg1 = str(row.get("LEG 1 Airline & Sector", "") or "").strip()
            leg2_raw = str(row.get("LEG 2 Airline & Sector", "") or "").strip()
            leg2 = (leg2_raw if leg2_raw else "—") if "Ramp Transfer" in dir_mode else "—"
        else:
            conn_type = "Transit via Other Country"
            susp_type, dir_mode = "—", "—"
            raw_tc = str(row.get("Transit Country", "") or "").strip()
            t_country = raw_tc if raw_tc else "—"
            raw_tm = str(row.get("Transit Type", "Closed Transit")).strip()
            t_mode = raw_tm if raw_tm in ["Closed Transit", "Open Transit"] else "Closed Transit"
            leg1 = str(row.get("LEG 1 Airline & Sector", "") or "").strip()
            leg2 = str(row.get("LEG 2 Airline & Sector", "") or "").strip()

        eff_route = derive_effective_routing_path(conn_type, dir_mode, t_country, leg1, leg2)
        remarks = str(row.get("Remarks", "") or "").strip()
        rows_to_upsert.append((dest, conn_type, dir_mode, eff_route, t_country, t_mode, susp_type, leg1, leg2, remarks, ts_now))

    if _supabase_enabled():
        payload_rows = [
            {
                "destination": _clean_ctrl(t[0]).strip(),
                "connectivity_type": _clean_ctrl(t[1]).strip(),
                "direct_mode": _clean_ctrl(t[2]).strip(),
                "routing_classification": _clean_ctrl(t[3]).strip(),
                "transit_country": _clean_ctrl(t[4]).strip(),
                "transit_type": _clean_ctrl(t[5]).strip(),
                "suspension_type": _clean_ctrl(t[6]).strip(),
                "leg1_sector": _clean_ctrl(t[7]).strip(),
                "leg2_sector": _clean_ctrl(t[8]).strip(),
                "remarks": _clean_ctrl(t[9]).strip(),
                "updated_at": _clean_ctrl(t[10]).strip(),
            }
            for t in rows_to_upsert
        ]
        sb_upsert("routing_master", payload_rows, on_conflict="destination")
        return
    conn = get_routing_db_conn()
    try:
        conn.executemany(
            """
            INSERT INTO routing_master
            (destination, connectivity_type, direct_mode, routing_classification, transit_country, transit_type, suspension_type, leg1_sector, leg2_sector, remarks, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(destination) DO UPDATE SET
                connectivity_type=excluded.connectivity_type,
                direct_mode=excluded.direct_mode,
                routing_classification=excluded.routing_classification,
                transit_country=excluded.transit_country,
                transit_type=excluded.transit_type,
                suspension_type=excluded.suspension_type,
                leg1_sector=excluded.leg1_sector,
                leg2_sector=excluded.leg2_sector,
                remarks=excluded.remarks,
                updated_at=excluded.updated_at
            """,
            rows_to_upsert,
        )
        conn.commit()
    finally:
        conn.close()





# =========================================================
# REGISTERED LETTER & CATEGORY TARIFF / MAX SLAB MANAGEMENT
# =========================================================
def sync_and_load_tariff_master(excel_path, df_countries, df_avail, all_dests):
    """
    Ensures every destination in `all_dests` has tariff & max-weight slab entries for:
      - EMS Speed Post — Documents (250g slab)
      - EMS Speed Post — Merchandise (250g slab)
      - International Air Parcel (250g slab)
      - International Tracked Packet (ITPS) (50g slab)
      - Registered Letter (20g initial slab + 20g additional slab, max 2 Kg)
    Returns a DataFrame with one row per destination containing all slabs & max weights.
    """
    lk_map = {}
    for _, r in df_countries.iterrows():
        lk_map[str(r["Country_Name"]).strip()] = r

    av_map = {}
    for _, r in df_avail.iterrows():
        av_map[str(r["Country / Destination"]).strip()] = r

    if _supabase_enabled():
        existing_rows_sb = sb_select("category_tariff_master", "select=destination,category_key,available,first_slab_gst,addl_slab_gst,slab_grams,max_weight_kg") or []
        db_map = {
            (str(r.get("destination", "")).strip(), str(r.get("category_key", "")).strip()): (
                str(r.get("available", "Yes")),
                float(r.get("first_slab_gst") or 0),
                float(r.get("addl_slab_gst") or 0),
                int(r.get("slab_grams") or 250),
                float(r.get("max_weight_kg") or 0),
            )
            for r in existing_rows_sb
        }
        ts_now = get_ist_timestamp()
        to_insert_sb = []
        for dest in all_dests:
            cr = lk_map.get(dest)
            ar = av_map.get(dest)
            defaults = {
                "ems_doc": (
                    str(ar.iloc[2]).strip() if ar is not None else "Yes",
                    float(cr["EMS_Doc_First250_GST"]) if cr is not None and pd.notna(cr["EMS_Doc_First250_GST"]) else 1200.0,
                    float(cr["EMS_Doc_Add250_GST"]) if cr is not None and pd.notna(cr["EMS_Doc_Add250_GST"]) else 350.0,
                    250,
                    float(cr["EMS_Doc_MaxKg"]) if cr is not None and pd.notna(cr["EMS_Doc_MaxKg"]) else 35.0,
                ),
                "ems_mer": (
                    str(ar.iloc[4]).strip() if ar is not None else "Yes",
                    float(cr["EMS_Mer_First250_GST"]) if cr is not None and pd.notna(cr["EMS_Mer_First250_GST"]) else 1450.0,
                    float(cr["EMS_Mer_Add250_GST"]) if cr is not None and pd.notna(cr["EMS_Mer_Add250_GST"]) else 420.0,
                    250,
                    float(cr["EMS_Mer_MaxKg"]) if cr is not None and pd.notna(cr["EMS_Mer_MaxKg"]) else 35.0,
                ),
                "air_parcel": (
                    str(ar.iloc[6]).strip() if ar is not None else "Yes",
                    float(cr["AP_First250_GST"]) if cr is not None and pd.notna(cr["AP_First250_GST"]) else 850.0,
                    float(cr["AP_Add250_GST"]) if cr is not None and pd.notna(cr["AP_Add250_GST"]) else 280.0,
                    250,
                    float(cr["AP_MaxKg"]) if cr is not None and pd.notna(cr["AP_MaxKg"]) else 20.0,
                ),
                "itps": (
                    str(ar.iloc[8]).strip() if ar is not None else "Yes",
                    float(cr["ITPS_First50_GST"]) if cr is not None and pd.notna(cr["ITPS_First50_GST"]) else 220.0,
                    float(cr["ITPS_Add50_GST"]) if cr is not None and pd.notna(cr["ITPS_Add50_GST"]) else 85.0,
                    50,
                    float(cr["ITPS_MaxKg"]) if cr is not None and pd.notna(cr["ITPS_MaxKg"]) else 2.0,
                ),
                "reg_letter": ("Yes", 140.0, 65.0, 20, 2.0),
            }
            for c_key, d_tup in defaults.items():
                if (dest, c_key) not in db_map:
                    db_map[(dest, c_key)] = d_tup
                    to_insert_sb.append({
                        "destination": dest,
                        "category_key": c_key,
                        "available": d_tup[0],
                        "first_slab_gst": d_tup[1],
                        "addl_slab_gst": d_tup[2],
                        "slab_grams": d_tup[3],
                        "max_weight_kg": d_tup[4],
                        "updated_at": ts_now,
                    })
        if to_insert_sb:
            dedup_map = {}
            for row_d in to_insert_sb:
                k = (str(row_d.get("destination", "")).strip(), str(row_d.get("category_key", "")).strip())
                dedup_map[k] = row_d
            sb_upsert("category_tariff_master", list(dedup_map.values()), on_conflict="destination,category_key")
        out_rows = []
        for dest in all_dests:
            ed = db_map[(dest, "ems_doc")]
            em = db_map[(dest, "ems_mer")]
            ap = db_map[(dest, "air_parcel")]
            it = db_map[(dest, "itps")]
            rl = db_map[(dest, "reg_letter")]
            out_rows.append({
                "Destination": dest,
                "EMS_Doc_Avail": ed[0], "EMS_Doc_First": ed[1], "EMS_Doc_Add": ed[2], "EMS_Doc_MaxKg": ed[4],
                "EMS_Mer_Avail": em[0], "EMS_Mer_First": em[1], "EMS_Mer_Add": em[2], "EMS_Mer_MaxKg": em[4],
                "AP_Avail": ap[0], "AP_First": ap[1], "AP_Add": ap[2], "AP_MaxKg": ap[4],
                "ITPS_Avail": it[0], "ITPS_First": it[1], "ITPS_Add": it[2], "ITPS_MaxKg": it[4],
                "RegLetter_Avail": rl[0], "RegLetter_First": rl[1], "RegLetter_Add": rl[2], "RegLetter_SlabG": rl[3], "RegLetter_MaxKg": rl[4],
            })
        return pd.DataFrame(out_rows)

    conn = get_routing_db_conn()
    try:
        existing_rows = conn.execute(
            "SELECT destination, category_key, available, first_slab_gst, addl_slab_gst, slab_grams, max_weight_kg FROM category_tariff_master"
        ).fetchall()
        db_map = {(str(d).strip(), str(k).strip()): (str(av), float(f1 or 0), float(a1 or 0), int(sg or 250), float(mkg or 0)) for d, k, av, f1, a1, sg, mkg in existing_rows}

        ts_now = get_ist_timestamp()
        to_insert = []
        for dest in all_dests:
            cr = lk_map.get(dest)
            ar = av_map.get(dest)

            defaults = {
                "ems_doc": (
                    str(ar.iloc[2]).strip() if ar is not None else "Yes",
                    float(cr["EMS_Doc_First250_GST"]) if cr is not None and pd.notna(cr["EMS_Doc_First250_GST"]) else 1200.0,
                    float(cr["EMS_Doc_Add250_GST"]) if cr is not None and pd.notna(cr["EMS_Doc_Add250_GST"]) else 350.0,
                    250,
                    float(cr["EMS_Doc_MaxKg"]) if cr is not None and pd.notna(cr["EMS_Doc_MaxKg"]) else 35.0,
                ),
                "ems_mer": (
                    str(ar.iloc[4]).strip() if ar is not None else "Yes",
                    float(cr["EMS_Mer_First250_GST"]) if cr is not None and pd.notna(cr["EMS_Mer_First250_GST"]) else 1450.0,
                    float(cr["EMS_Mer_Add250_GST"]) if cr is not None and pd.notna(cr["EMS_Mer_Add250_GST"]) else 420.0,
                    250,
                    float(cr["EMS_Mer_MaxKg"]) if cr is not None and pd.notna(cr["EMS_Mer_MaxKg"]) else 35.0,
                ),
                "air_parcel": (
                    str(ar.iloc[6]).strip() if ar is not None else "Yes",
                    float(cr["AP_First250_GST"]) if cr is not None and pd.notna(cr["AP_First250_GST"]) else 850.0,
                    float(cr["AP_Add250_GST"]) if cr is not None and pd.notna(cr["AP_Add250_GST"]) else 280.0,
                    250,
                    float(cr["AP_MaxKg"]) if cr is not None and pd.notna(cr["AP_MaxKg"]) else 20.0,
                ),
                "itps": (
                    str(ar.iloc[8]).strip() if ar is not None else "Yes",
                    float(cr["ITPS_First50_GST"]) if cr is not None and pd.notna(cr["ITPS_First50_GST"]) else 220.0,
                    float(cr["ITPS_Add50_GST"]) if cr is not None and pd.notna(cr["ITPS_Add50_GST"]) else 85.0,
                    50,
                    float(cr["ITPS_MaxKg"]) if cr is not None and pd.notna(cr["ITPS_MaxKg"]) else 2.0,
                ),
                "reg_letter": (
                    "Yes",
                    140.0,
                    65.0,
                    20,
                    2.0,
                ),
            }

            for c_key, d_tup in defaults.items():
                if (dest, c_key) not in db_map:
                    db_map[(dest, c_key)] = d_tup
                    to_insert.append((dest, c_key, d_tup[0], d_tup[1], d_tup[2], d_tup[3], d_tup[4], ts_now))

        if to_insert:
            conn.executemany(
                """
                INSERT OR IGNORE INTO category_tariff_master
                (destination, category_key, available, first_slab_gst, addl_slab_gst, slab_grams, max_weight_kg, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                to_insert,
            )
            conn.commit()

        out_rows = []
        for dest in all_dests:
            ed = db_map[(dest, "ems_doc")]
            em = db_map[(dest, "ems_mer")]
            ap = db_map[(dest, "air_parcel")]
            it = db_map[(dest, "itps")]
            rl = db_map[(dest, "reg_letter")]
            out_rows.append({
                "Destination": dest,
                "EMS_Doc_Avail": ed[0], "EMS_Doc_First": ed[1], "EMS_Doc_Add": ed[2], "EMS_Doc_MaxKg": ed[4],
                "EMS_Mer_Avail": em[0], "EMS_Mer_First": em[1], "EMS_Mer_Add": em[2], "EMS_Mer_MaxKg": em[4],
                "AP_Avail": ap[0], "AP_First": ap[1], "AP_Add": ap[2], "AP_MaxKg": ap[4],
                "ITPS_Avail": it[0], "ITPS_First": it[1], "ITPS_Add": it[2], "ITPS_MaxKg": it[4],
                "RegLetter_Avail": rl[0], "RegLetter_First": rl[1], "RegLetter_Add": rl[2], "RegLetter_SlabG": rl[3], "RegLetter_MaxKg": rl[4],
            })
        return pd.DataFrame(out_rows)
    finally:
        conn.close()


def save_category_tariff_dataframe(df_in, excel_path=None):
    """Persists updated tariff slabs & max weight slabs across all categories into SQLite (and syncs Excel if provided)."""
    ts_now = get_ist_timestamp()
    if _supabase_enabled():
        upsert_dicts = []
        for _, r in df_in.iterrows():
            dest = str(r.get("Destination", "") or "").strip()
            if not dest:
                continue
            for c_key, av_k, f_k, a_k, sg_v, m_k in [
                ("ems_doc", "EMS_Doc_Avail", "EMS_Doc_First", "EMS_Doc_Add", 250, "EMS_Doc_MaxKg"),
                ("ems_mer", "EMS_Mer_Avail", "EMS_Mer_First", "EMS_Mer_Add", 250, "EMS_Mer_MaxKg"),
                ("air_parcel", "AP_Avail", "AP_First", "AP_Add", 250, "AP_MaxKg"),
                ("itps", "ITPS_Avail", "ITPS_First", "ITPS_Add", 50, "ITPS_MaxKg"),
                ("reg_letter", "RegLetter_Avail", "RegLetter_First", "RegLetter_Add", int(r.get("RegLetter_SlabG", 20) or 20), "RegLetter_MaxKg"),
            ]:
                upsert_dicts.append({
                    "destination": dest,
                    "category_key": c_key,
                    "available": str(r.get(av_k, "Yes")).strip() or "Yes",
                    "first_slab_gst": float(r.get(f_k, 0.0) or 0.0),
                    "addl_slab_gst": float(r.get(a_k, 0.0) or 0.0),
                    "slab_grams": sg_v,
                    "max_weight_kg": float(r.get(m_k, 0.0) or 0.0),
                    "updated_at": ts_now,
                })
        if upsert_dicts:
            sb_upsert("category_tariff_master", upsert_dicts, on_conflict="destination,category_key")
    else:
        conn = get_routing_db_conn()
        try:
            upsert_rows = []
            for _, r in df_in.iterrows():
                dest = str(r.get("Destination", "") or "").strip()
                if not dest:
                    continue
                upsert_rows.append((
                    dest, "ems_doc",
                    str(r.get("EMS_Doc_Avail", "Yes")).strip() or "Yes",
                    float(r.get("EMS_Doc_First", 1200.0) or 0.0),
                    float(r.get("EMS_Doc_Add", 350.0) or 0.0),
                    250,
                    float(r.get("EMS_Doc_MaxKg", 35.0) or 0.0),
                    ts_now,
                ))
                upsert_rows.append((
                    dest, "ems_mer",
                    str(r.get("EMS_Mer_Avail", "Yes")).strip() or "Yes",
                    float(r.get("EMS_Mer_First", 1450.0) or 0.0),
                    float(r.get("EMS_Mer_Add", 420.0) or 0.0),
                    250,
                    float(r.get("EMS_Mer_MaxKg", 35.0) or 0.0),
                    ts_now,
                ))
                upsert_rows.append((
                    dest, "air_parcel",
                    str(r.get("AP_Avail", "Yes")).strip() or "Yes",
                    float(r.get("AP_First", 850.0) or 0.0),
                    float(r.get("AP_Add", 280.0) or 0.0),
                    250,
                    float(r.get("AP_MaxKg", 20.0) or 0.0),
                    ts_now,
                ))
                upsert_rows.append((
                    dest, "itps",
                    str(r.get("ITPS_Avail", "Yes")).strip() or "Yes",
                    float(r.get("ITPS_First", 220.0) or 0.0),
                    float(r.get("ITPS_Add", 85.0) or 0.0),
                    50,
                    float(r.get("ITPS_MaxKg", 2.0) or 0.0),
                    ts_now,
                ))
                upsert_rows.append((
                    dest, "reg_letter",
                    str(r.get("RegLetter_Avail", "Yes")).strip() or "Yes",
                    float(r.get("RegLetter_First", 140.0) or 0.0),
                    float(r.get("RegLetter_Add", 65.0) or 0.0),
                    int(r.get("RegLetter_SlabG", 20) or 20),
                    float(r.get("RegLetter_MaxKg", 2.0) or 0.0),
                    ts_now,
                ))

            conn.executemany(
                """
                INSERT INTO category_tariff_master
                (destination, category_key, available, first_slab_gst, addl_slab_gst, slab_grams, max_weight_kg, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(destination, category_key) DO UPDATE SET
                    available=excluded.available,
                    first_slab_gst=excluded.first_slab_gst,
                    addl_slab_gst=excluded.addl_slab_gst,
                    slab_grams=excluded.slab_grams,
                    max_weight_kg=excluded.max_weight_kg,
                    updated_at=excluded.updated_at
                """,
                upsert_rows,
            )
            conn.commit()
        finally:
            conn.close()

    if excel_path and os.path.exists(excel_path):
        wb = openpyxl.load_workbook(excel_path)
        ws_lk = wb["LookupLists"]
        ws_av = wb["Service Availability Master"]
        lk_row_map = {str(ws_lk.cell(r, 5).value).strip().upper(): r for r in range(2, ws_lk.max_row + 1) if ws_lk.cell(r, 5).value}
        av_row_map = {str(ws_av.cell(r, 2).value).strip().upper(): r for r in range(5, ws_av.max_row + 1) if ws_av.cell(r, 2).value}

        for _, r in df_in.iterrows():
            du = str(r.get("Destination", "") or "").strip().upper()
            if du in lk_row_map:
                lr = lk_row_map[du]
                ws_lk.cell(lr, 6).value = float(r.get("EMS_Doc_First", 1200.0) or 0.0)
                ws_lk.cell(lr, 7).value = float(r.get("EMS_Doc_Add", 350.0) or 0.0)
                ws_lk.cell(lr, 8).value = float(r.get("EMS_Doc_MaxKg", 35.0) or 0.0)
                ws_lk.cell(lr, 9).value = float(r.get("EMS_Mer_First", 1450.0) or 0.0)
                ws_lk.cell(lr, 10).value = float(r.get("EMS_Mer_Add", 420.0) or 0.0)
                ws_lk.cell(lr, 11).value = float(r.get("EMS_Mer_MaxKg", 35.0) or 0.0)
                ws_lk.cell(lr, 12).value = float(r.get("AP_First", 850.0) or 0.0)
                ws_lk.cell(lr, 13).value = float(r.get("AP_Add", 280.0) or 0.0)
                ws_lk.cell(lr, 14).value = float(r.get("AP_MaxKg", 20.0) or 0.0)
                ws_lk.cell(lr, 15).value = float(r.get("ITPS_First", 220.0) or 0.0)
                ws_lk.cell(lr, 16).value = float(r.get("ITPS_Add", 85.0) or 0.0)
                ws_lk.cell(lr, 17).value = float(r.get("ITPS_MaxKg", 2.0) or 0.0)
            if du in av_row_map:
                ar = av_row_map[du]
                ws_av.cell(ar, 3).value = str(r.get("EMS_Doc_Avail", "Yes")).strip() or "Yes"
                ws_av.cell(ar, 5).value = str(r.get("EMS_Mer_Avail", "Yes")).strip() or "Yes"
                ws_av.cell(ar, 7).value = str(r.get("AP_Avail", "Yes")).strip() or "Yes"
                ws_av.cell(ar, 9).value = str(r.get("ITPS_Avail", "Yes")).strip() or "Yes"

        wb.save(excel_path)
        load_data_cached.clear()


def generate_tariff_slabs_template_excel(tariff_master_df):
    """Generates a downloadable Excel template (.xlsx) for editing tariff slabs & max weight slabs across all categories."""
    buf = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tariff_Max_Slabs"

    red_fill = PatternFill(start_color="CE2029", end_color="CE2029", fill_type="solid")
    gold_fill = PatternFill(start_color="FFCC00", end_color="FFCC00", fill_type="solid")
    cream_fill = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True, size=10)
    maroon_font = Font(color="8B0000", bold=True, size=10)
    thin = Side(style="thin", color="D9C9A3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    cols = list(tariff_master_df.columns)
    end_col_letter = openpyxl.utils.get_column_letter(len(cols))
    ws.merge_cells(f"A1:{end_col_letter}1")
    ws["A1"] = "INDIA POST — All Categories Tariff & Maximum Weight Slab Configuration Template"
    ws["A1"].fill = red_fill
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=12)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(f"A2:{end_col_letter}2")
    ws["A2"] = "Edit First Slab (Incl. GST), Addl. Slab (Incl. GST), Max Weight (Kg) & Availability (Yes/No) for EMS Doc, EMS Mer, Air Parcel, ITPS & Registered Letter."
    ws["A2"].fill = gold_fill
    ws["A2"].font = maroon_font
    ws.row_dimensions[2].height = 20

    for c_idx, c_name in enumerate(cols, start=1):
        cell = ws.cell(4, c_idx, c_name)
        cell.fill = red_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx_zero, row in enumerate(tariff_master_df.itertuples(index=False)):
        r_idx = 5 + r_idx_zero
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = cream_fill

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = 18

    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def parse_tariff_slabs_upload(uploaded_file, current_master_df):
    """Parses uploaded Excel file with updated tariff & max weight slabs across all categories."""
    xl = pd.ExcelFile(uploaded_file)
    sname = "Tariff_Max_Slabs" if "Tariff_Max_Slabs" in xl.sheet_names else xl.sheet_names[0]
    raw_prev = pd.read_excel(xl, sheet_name=sname, header=None, nrows=8)
    hdr_idx = 0
    for r_i in range(len(raw_prev)):
        r_vals = [str(v).strip() for v in raw_prev.iloc[r_i].tolist()]
        if "Destination" in r_vals and "RegLetter_First" in r_vals:
            hdr_idx = r_i
            break
    df_up = pd.read_excel(xl, sheet_name=sname, header=hdr_idx)
    if "Destination" not in df_up.columns:
        raise ValueError("Uploaded Excel must contain a 'Destination' column.")

    out_df = current_master_df.copy()
    dest_lookup = {str(d).strip().upper(): d for d in out_df["Destination"].tolist()}
    matched_cnt = 0

    num_cols = [
        "EMS_Doc_First", "EMS_Doc_Add", "EMS_Doc_MaxKg",
        "EMS_Mer_First", "EMS_Mer_Add", "EMS_Mer_MaxKg",
        "AP_First", "AP_Add", "AP_MaxKg",
        "ITPS_First", "ITPS_Add", "ITPS_MaxKg",
        "RegLetter_First", "RegLetter_Add", "RegLetter_SlabG", "RegLetter_MaxKg",
    ]
    avail_cols = ["EMS_Doc_Avail", "EMS_Mer_Avail", "AP_Avail", "ITPS_Avail", "RegLetter_Avail"]

    for _, r in df_up.iterrows():
        raw_d = str(r.get("Destination", "") or "").strip()
        if not raw_d or raw_d.lower() == "nan":
            continue
        canon_d = dest_lookup.get(raw_d.upper())
        if not canon_d:
            continue
        m = out_df["Destination"] == canon_d
        for ac in avail_cols:
            if ac in df_up.columns and pd.notna(r.get(ac)):
                v_str = str(r.get(ac)).strip().capitalize()
                if v_str in ("Yes", "No"):
                    out_df.loc[m, ac] = v_str
        for nc in num_cols:
            if nc in df_up.columns and pd.notna(r.get(nc)):
                try:
                    out_df.loc[m, nc] = float(r.get(nc))
                except Exception:
                    pass
        matched_cnt += 1

    return out_df, matched_cnt


# =========================================================
# O.M. & CIRCULAR NOTIFICATIONS REPOSITORY (PDF VIEW & DOWNLOAD)
# =========================================================
def _format_file_size_label(file_path):
    """Returns a human-readable PDF file size badge such as '2.6 MB' or '412 KB'."""
    try:
        if file_path and os.path.exists(file_path):
            sz = os.path.getsize(file_path)
            if sz >= 1024 * 1024:
                return f"{sz / (1024 * 1024):.1f} MB"
            return f"{max(1, round(sz / 1024))} KB"
    except Exception:
        pass
    return "PDF"


def save_om_notification_pdf(order_date_str, subject_str, category_str, uploaded_pdf_file, uploaded_by="Super user"):
    """Stores an uploaded O.M. or Circular PDF in Supabase Storage (or local disk) and records metadata."""
    ts_now = get_ist_timestamp()
    safe_orig = re.sub(r"[^A-Za-z0-9._-]+", "_", uploaded_pdf_file.name)
    stamp = datetime.now(timezone(timedelta(hours=5, minutes=30))).strftime("%Y%m%d_%H%M%S")
    stored_name = f"{stamp}_{safe_orig}"
    pdf_bytes = uploaded_pdf_file.getvalue()

    if _supabase_enabled():
        sb_upload_pdf(stored_name, pdf_bytes)
        sb_insert("om_notifications", [{
            "order_date": str(order_date_str).strip(),
            "subject": str(subject_str).strip(),
            "category": str(category_str).strip() or "Office Memorandum (O.M.)",
            "file_name": uploaded_pdf_file.name,
            "file_path": stored_name,
            "uploaded_by": uploaded_by,
            "uploaded_at": ts_now,
        }])
        return

    os.makedirs(OM_UPLOAD_DIR, exist_ok=True)
    stored_path = os.path.join(OM_UPLOAD_DIR, stored_name)
    with open(stored_path, "wb") as f_out:
        f_out.write(pdf_bytes)

    conn = get_routing_db_conn()
    try:
        conn.execute(
            """
            INSERT INTO om_notifications (order_date, subject, category, file_name, file_path, uploaded_by, uploaded_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                str(order_date_str).strip(),
                str(subject_str).strip(),
                str(category_str).strip() or "Office Memorandum (O.M.)",
                uploaded_pdf_file.name,
                stored_path,
                uploaded_by,
                ts_now,
            ),
        )
        conn.commit()
    finally:
        conn.close()


def _parse_om_order_date(val):
    s = str(val or "").strip()
    for fmt in ("%d-%b-%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt)
        except Exception:
            pass
    return datetime.min


def _parse_om_upload_ts(val):
    s = str(val or "").strip().replace(" IST", "")
    for fmt in ("%d-%b-%Y %I:%M:%S %p", "%d-%m-%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s, fmt)
        except Exception:
            pass
    return datetime.min


def _read_om_pdf_bytes(fpath):
    if _supabase_enabled() and fpath and not os.path.exists(fpath):
        return sb_download_pdf(fpath)
    if fpath and os.path.exists(fpath):
        with open(fpath, "rb") as pf:
            return pf.read()
    if _supabase_enabled() and fpath:
        return sb_download_pdf(fpath)
    return None


def load_om_notifications(sort_mode="order_and_upload_desc"):
    """
    Returns all uploaded O.M. & Circular notifications.
    Default `order_and_upload_desc` orders by Order Release Date (newest first) AND Upload Date/Time (newest first).
    """
    if _supabase_enabled():
        rows = sb_select("om_notifications", "select=id,order_date,category,subject,file_name,file_path,uploaded_by,uploaded_at") or []
        if not rows:
            return pd.DataFrame(columns=["ID", "Date of Order Released", "Document Type", "Subject", "File Name", "File Path", "Uploaded By", "Uploaded On"])
        df = pd.DataFrame([
            {
                "ID": r.get("id"),
                "Date of Order Released": r.get("order_date", ""),
                "Document Type": r.get("category", "Office Memorandum (O.M.)"),
                "Subject": r.get("subject", ""),
                "File Name": r.get("file_name", ""),
                "File Path": r.get("file_path", ""),
                "Uploaded By": r.get("uploaded_by", "Super user"),
                "Uploaded On": r.get("uploaded_at", ""),
            }
            for r in rows
        ])
        df["_order_dt"] = df["Date of Order Released"].apply(_parse_om_order_date)
        df["_upload_dt"] = df["Uploaded On"].apply(_parse_om_upload_ts)
        df["_size_lbl"] = "PDF"
        if sort_mode == "order_date_asc":
            df = df.sort_values(by=["_order_dt", "_upload_dt", "ID"], ascending=[True, True, True])
        elif sort_mode == "upload_date_desc":
            df = df.sort_values(by=["_upload_dt", "_order_dt", "ID"], ascending=[False, False, False])
        elif sort_mode == "title_asc":
            df = df.sort_values(by=["Subject", "_order_dt"], ascending=[True, False])
        else:
            df = df.sort_values(by=["_order_dt", "_upload_dt", "ID"], ascending=[False, False, False])
        return df.reset_index(drop=True)
    conn = get_routing_db_conn()
    try:
        df = pd.read_sql_query(
            """
            SELECT
                id AS "ID",
                order_date AS "Date of Order Released",
                category AS "Document Type",
                subject AS "Subject",
                file_name AS "File Name",
                file_path AS "File Path",
                uploaded_by AS "Uploaded By",
                uploaded_at AS "Uploaded On"
            FROM om_notifications
            """,
            conn,
        )
        if df.empty:
            return df

        df["_order_dt"] = df["Date of Order Released"].apply(_parse_om_order_date)
        df["_upload_dt"] = df["Uploaded On"].apply(_parse_om_upload_ts)
        df["_size_lbl"] = df["File Path"].apply(_format_file_size_label)

        if sort_mode == "order_date_asc":
            df = df.sort_values(by=["_order_dt", "_upload_dt", "ID"], ascending=[True, True, True])
        elif sort_mode == "upload_date_desc":
            df = df.sort_values(by=["_upload_dt", "_order_dt", "ID"], ascending=[False, False, False])
        elif sort_mode == "title_asc":
            df = df.sort_values(by=["Subject", "_order_dt"], ascending=[True, False])
        else:
            # Primary: Most Recent Order Release Date, Secondary: Most Recent Upload Date/Time
            df = df.sort_values(by=["_order_dt", "_upload_dt", "ID"], ascending=[False, False, False])

        return df.reset_index(drop=True)
    finally:
        conn.close()


def delete_om_notification(om_id):
    """Deletes an O.M. / Circular record and its stored PDF file."""
    if _supabase_enabled():
        rows = sb_select("om_notifications", f"select=file_path&id=eq.{int(om_id)}") or []
        if rows and rows[0].get("file_path"):
            sb_delete_pdf(rows[0]["file_path"])
        sb_delete("om_notifications", f"id=eq.{int(om_id)}")
        return
    conn = get_routing_db_conn()
    try:
        row = conn.execute("SELECT file_path FROM om_notifications WHERE id = ?", (int(om_id),)).fetchone()
        if row and row[0] and os.path.exists(row[0]):
            try:
                os.remove(row[0])
            except Exception:
                pass
        conn.execute("DELETE FROM om_notifications WHERE id = ?", (int(om_id),))
        conn.commit()
    finally:
        conn.close()


def _render_small_whatsapp_pdf_share_btn(pdf_bytes, filename, title_text, share_body_text, btn_id):
    """Renders a transparent icon-only WhatsApp PDF file share button with mouseover tooltip."""
    b64_pdf = base64.b64encode(pdf_bytes).decode("ascii")
    safe_fn = json.dumps(filename)
    safe_title = json.dumps(title_text)
    safe_text = json.dumps(share_body_text)

    html_snippet = f"""
    <!DOCTYPE html>
    <html><body style="margin:0;padding:0;overflow:hidden;background:transparent;">
    <div style="font-family:sans-serif;margin:0;padding:0;display:flex;justify-content:center;align-items:center;width:100%;height:26px;">
        <button id="{btn_id}" title="Share PDF File via WhatsApp" style="
            background:transparent;border:none;box-shadow:none;padding:0;margin:0;
            width:24px;height:24px;font-size:15px;line-height:1;cursor:pointer;
            display:flex;align-items:center;justify-content:center;transition:transform 0.15s ease;
        " onmouseover="this.style.transform='scale(1.18)'" onmouseout="this.style.transform='scale(1)'">
            📤
        </button>
    </div>
    <script>
        document.getElementById("{btn_id}").addEventListener("click", async () => {{
            try {{
                const byteChars = atob("{b64_pdf}");
                const byteNumbers = new Array(byteChars.length);
                for (let i = 0; i < byteChars.length; i++) {{
                    byteNumbers[i] = byteChars.charCodeAt(i);
                }}
                const byteArray = new Uint8Array(byteNumbers);
                const pdfFile = new File([byteArray], {safe_fn}, {{ type: "application/pdf" }});
                if (navigator.canShare && navigator.canShare({{ files: [pdfFile] }})) {{
                    await navigator.share({{
                        files: [pdfFile],
                        title: {safe_title},
                        text: {safe_text}
                    }});
                }} else {{
                    const url = URL.createObjectURL(pdfFile);
                    const a = document.createElement("a");
                    a.href = url;
                    a.download = {safe_fn};
                    document.body.appendChild(a);
                    a.click();
                    a.remove();
                    URL.revokeObjectURL(url);
                }}
            }} catch (err) {{}}
        }});
    </script>
    </body></html>
    """
    components.html(html_snippet, height=28)


@st.dialog("📄 View Order / Notification PDF", width="large")
def popup_view_om_pdf(doc_type, order_dt, up_on, subj, fname, fpath):
    """Modal PDF viewer opened when the user clicks the 'VIEW' button on any order row."""
    st.markdown(
        f'<div style="background:#FFFDF6;border:1.5px solid #FFCC00;border-left:5px solid #CE2029;padding:8px 12px;border-radius:6px;margin-bottom:8px;">'
        f'<div style="font-size:0.78rem;color:#8B0000;font-weight:700;">{doc_type} &nbsp;|&nbsp; 📅 Order Date: {order_dt} &nbsp;|&nbsp; 🕒 Uploaded: {up_on}</div>'
        f'<div style="font-size:0.95rem;font-weight:800;color:#1F1F1F;margin-top:2px;">{subj}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )
    pdf_bytes = _read_om_pdf_bytes(fpath)
    if pdf_bytes is not None:
        d_col, c_col = st.columns([1.2, 1.0])
        with d_col:
            st.download_button(
                label="📥 Download PDF",
                data=pdf_bytes,
                file_name=fname,
                mime="application/pdf",
                use_container_width=True,
                key=f"dlg_dl_{fname}_{order_dt}",
            )
        with c_col:
            if st.button("✖ Close Viewer", use_container_width=True, key=f"dlg_close_{fname}_{order_dt}"):
                st.rerun()
        b64_pdf = base64.b64encode(pdf_bytes).decode("ascii")
        viewer_html = f'<iframe src="data:application/pdf;base64,{b64_pdf}" width="100%" height="560px" style="border:2px solid #CE2029;border-radius:8px;margin-top:6px;"></iframe>'
        components.html(viewer_html, height=575)
    else:
        st.warning(f"PDF file `{fname}` could not be found on disk.")


def render_om_notifications_card(allow_delete=False, key_prefix="om_view"):
    """
    Renders all uploaded O.M., Circular, and Public Notice PDFs neatly in full-width rows
    inside a single clean window (without a side-by-side preview pane), with compact VIEW,
    Download PDF, and WhatsApp Share buttons aligned alongside each row.
    """
    om_df_raw = load_om_notifications(sort_mode="order_and_upload_desc")
    if om_df_raw.empty:
        st.info("No Office Memoranda (O.M.), Circulars, or Public Notices have been uploaded yet.")
        return

    # 4-control top filter toolbar
    tb1, tb2, tb3, tb4 = st.columns([2.3, 1.6, 1.5, 1.0])
    with tb1:
        om_search = st.text_input(
            "Search within orders and notices",
            placeholder="🔍 Search within orders and notices...",
            label_visibility="collapsed",
            key=f"{key_prefix}_search",
        )
    with tb2:
        sort_labels = {
            "Sort By: Order Release & Upload Date (Newest)": "order_and_upload_desc",
            "Sort By: Date of Upload (Newest First)": "upload_date_desc",
            "Sort By: Order Release Date (Oldest First)": "order_date_asc",
            "Sort By: Subject (A → Z)": "title_asc",
        }
        sel_sort_lbl = st.selectbox(
            "Sort By",
            list(sort_labels.keys()),
            label_visibility="collapsed",
            key=f"{key_prefix}_sort_by",
        )
    with tb3:
        cat_opts_filter = ["Category: All Types"] + sorted(om_df_raw["Document Type"].dropna().unique().tolist())
        sel_cat_lbl = st.selectbox(
            "Category",
            cat_opts_filter,
            label_visibility="collapsed",
            key=f"{key_prefix}_cat_filter",
        )
    with tb4:
        page_size_lbl = st.selectbox(
            "Per Page",
            ["10 per page", "20 per page", "50 per page", "All"],
            label_visibility="collapsed",
            key=f"{key_prefix}_page_size",
        )

    om_df = load_om_notifications(sort_mode=sort_labels[sel_sort_lbl])

    if om_search.strip():
        q = om_search.strip()
        om_df = om_df[
            om_df["Subject"].str.contains(q, case=False, na=False)
            | om_df["Date of Order Released"].str.contains(q, case=False, na=False)
            | om_df["File Name"].str.contains(q, case=False, na=False)
            | om_df["Document Type"].str.contains(q, case=False, na=False)
        ]

    if sel_cat_lbl != "Category: All Types":
        om_df = om_df[om_df["Document Type"] == sel_cat_lbl]

    if om_df.empty:
        st.warning("No orders or notices match the selected search/filter criteria.")
        return

    # Pagination
    total_records = len(om_df)
    page_limit = total_records if page_size_lbl == "All" else int(page_size_lbl.split()[0])
    total_pages = max(1, math.ceil(total_records / page_limit))
    page_num_key = f"{key_prefix}_page_num"
    cur_page = st.session_state.get(page_num_key, 1)
    if cur_page > total_pages or cur_page < 1:
        cur_page = 1
        st.session_state[page_num_key] = 1

    start_idx = (cur_page - 1) * page_limit
    page_df = om_df.iloc[start_idx : start_idx + page_limit].reset_index(drop=True)

    # Single Clean Window Container with Full-Width Rows
    with st.container(border=True):
        # Rose-tinted header bar matching the clean directory table
        st.markdown(
            """
            <div class="om-desktop-hdr" style="background-color:#F8E2E2;border-radius:8px;padding:10px 16px;margin-bottom:10px;
                        display:grid;grid-template-columns:3.35fr 1.0fr 0.85fr 1.9fr;gap:8px;align-items:center;">
                <span style="color:#8B1A1A;font-weight:800;font-size:0.8rem;letter-spacing:0.4px;">TITLE</span>
                <span style="color:#8B1A1A;font-weight:800;font-size:0.8rem;letter-spacing:0.4px;text-align:center;">ORDER DATE</span>
                <span style="color:#8B1A1A;font-weight:800;font-size:0.8rem;letter-spacing:0.4px;text-align:center;">TYPE / SIZE</span>
                <span style="color:#8B1A1A;font-weight:800;font-size:0.8rem;letter-spacing:0.4px;text-align:center;">ACTION</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        for _, row in page_df.iterrows():
            om_id = int(row["ID"])
            order_dt = str(row["Date of Order Released"])
            doc_type = str(row["Document Type"])
            subj = str(row["Subject"])
            fname = str(row["File Name"])
            fpath = str(row["File Path"])
            up_on = str(row["Uploaded On"])
            size_lbl = str(row["_size_lbl"])

            c_title, c_date, c_size, c_act = st.columns([3.35, 1.0, 0.85, 1.9], vertical_alignment="center")

            with c_title:
                st.markdown(
                    f"""
                    <div class="om-row-marker" style="padding:6px 6px;">
                        <div style="display:flex;align-items:flex-start;gap:10px;">
                            <span style="color:#A62626;font-size:1.2rem;line-height:1.25;">📄</span>
                            <div>
                                <div style="font-weight:800;color:#1A1A1A;font-size:0.94rem;line-height:1.32;">
                                    {subj}
                                </div>
                                <div style="color:#666666;font-size:0.76rem;margin-top:3px;">
                                    🏷️ {doc_type} &nbsp;•&nbsp; File: {fname} &nbsp;•&nbsp; Uploaded: {up_on}
                                </div>
                            </div>
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            with c_date:
                st.markdown(
                    f"<div style='text-align:center;color:#222222;font-weight:600;font-size:0.88rem;'>{order_dt}</div>",
                    unsafe_allow_html=True,
                )

            with c_size:
                st.markdown(
                    f"""
                    <div class="om-size-badge" style="text-align:center;">
                        <span style="color:#A62626;font-weight:700;font-size:0.8rem;border:1px solid #D9B3B3;border-radius:4px;padding:3px 7px;background:#FFF8F8;">
                            PDF {size_lbl}
                        </span>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            with c_act:
                pdf_data = _read_om_pdf_bytes(fpath)
                if pdf_data is not None:

                    om_wa_msg = "\n".join([
                        f"*INDIA POST — {doc_type}*",
                        f"*Order Release Date:* {order_dt}",
                        f"*Subject:* {subj}",
                        f"*File:* {fname}",
                        "_IBC, O/o Director, Foreign Post, Chennai 600001_",
                    ])
                    om_wa_url = f"https://wa.me/?text={urllib.parse.quote(om_wa_msg)}"

                    st.markdown('<div class="om-icon-actions">', unsafe_allow_html=True)
                    btn_cols = st.columns([1, 1, 1, 1, 1] if allow_delete else [1, 1, 1, 1], gap="small")
                    with btn_cols[0]:
                        if st.button(
                            "👁️",
                            key=f"{key_prefix}_row_view_{om_id}",
                            help="View PDF",
                            use_container_width=True,
                        ):
                            popup_view_om_pdf(doc_type, order_dt, up_on, subj, fname, fpath)
                    with btn_cols[1]:
                        st.download_button(
                            label="📥",
                            data=pdf_data,
                            file_name=fname,
                            mime="application/pdf",
                            key=f"{key_prefix}_row_dl_{om_id}",
                            help="Download PDF",
                            use_container_width=True,
                        )
                    with btn_cols[2]:
                        st.link_button(
                            label="💬",
                            url=om_wa_url,
                            help="Share Notice Summary on WhatsApp",
                            use_container_width=True,
                        )
                    with btn_cols[3]:
                        _render_small_whatsapp_pdf_share_btn(
                            pdf_bytes=pdf_data,
                            filename=fname,
                            title_text=f"{doc_type} - {subj} ({order_dt})",
                            share_body_text=f"India Post {doc_type} ({order_dt}): {subj}",
                            btn_id=f"{key_prefix}_row_share_pdf_{om_id}",
                        )
                    if allow_delete:
                        with btn_cols[4]:
                            if st.button("🗑️", key=f"{key_prefix}_row_del_{om_id}", help="Delete Order / Notification", use_container_width=True):
                                delete_om_notification(om_id)
                                st.rerun()
                    st.markdown("</div>", unsafe_allow_html=True)
                else:
                    st.caption("⚠️ File missing")

            st.markdown('<hr style="margin:6px 0;border:none;border-top:1px solid #ECE6D8;"/>', unsafe_allow_html=True)

        if total_pages > 1:
            p_prev, p_info, p_next = st.columns([1, 2.5, 1])
            with p_prev:
                if st.button("← Previous", disabled=(cur_page <= 1), key=f"{key_prefix}_prev_pg", use_container_width=True):
                    st.session_state[page_num_key] = cur_page - 1
                    st.rerun()
            with p_info:
                st.markdown(
                    f"<div style='text-align:center;font-weight:700;color:#8B0000;padding-top:6px;'>Page {cur_page} of {total_pages} ({total_records} orders)</div>",
                    unsafe_allow_html=True,
                )
            with p_next:
                if st.button("Next →", disabled=(cur_page >= total_pages), key=f"{key_prefix}_next_pg", use_container_width=True):
                    st.session_state[page_num_key] = cur_page + 1
                    st.rerun()


def render_latest_om_banner(key_prefix="calc_latest_om"):
    """
    Displays a prominent India Post banner on the main calculator tab for the most recent O.M., Circular, or Public Notice
    determined by Order Release Date (newest) and Upload Date/Time (newest).
    """
    om_df = load_om_notifications(sort_mode="order_and_upload_desc")
    if om_df.empty:
        return

    latest = om_df.iloc[0]
    om_id = int(latest["ID"])
    order_dt = str(latest["Date of Order Released"])
    doc_type = str(latest["Document Type"])
    subj = str(latest["Subject"])
    fname = str(latest["File Name"])
    fpath = str(latest["File Path"])
    up_on = str(latest["Uploaded On"])

    b_col1, b_col2 = st.columns([4.2, 1.1])
    with b_col1:
        st.markdown(
            f"""
            <div style="background:linear-gradient(90deg,#FFFDF2 0%,#FFF5CC 100%);border:1.5px solid #CE2029;border-left:7px solid #CE2029;border-radius:8px;padding:9px 14px;margin-bottom:10px;box-shadow:0 2px 6px rgba(206,32,41,0.08);">
                <div style="display:flex;align-items:center;flex-wrap:wrap;gap:8px;">
                    <span style="background:#CE2029;color:#FFFFFF;padding:2px 8px;border-radius:4px;font-size:0.74rem;font-weight:800;letter-spacing:0.3px;">📢 LATEST {doc_type.upper()}</span>
                    <span style="color:#8B0000;font-weight:700;font-size:0.82rem;">📅 Order Date: {order_dt}</span>
                    <span style="color:#5C4500;font-weight:600;font-size:0.78rem;">🕒 Uploaded: {up_on}</span>
                </div>
                <div style="font-size:0.94rem;font-weight:800;color:#1F1F1F;margin-top:4px;">
                    {subj} <span style="font-weight:600;color:#5C4500;font-size:0.8rem;">({fname})</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with b_col2:
        pdf_bytes = _read_om_pdf_bytes(fpath)
        if pdf_bytes is not None:
            st.download_button(
                label="📥 Download PDF",
                data=pdf_bytes,
                file_name=fname,
                mime="application/pdf",
                use_container_width=True,
                key=f"{key_prefix}_dl_{om_id}",
            )
        else:
            st.caption("View in O.M. tab")


# =========================================================
# DAILY AIRLINE BAG HANDOVER MONITORING (CLOSING SCAN PARSER)
# =========================================================
ISO2_TO_COUNTRY_CANONICAL = {
    "AE": "United Arab Emirates", "AF": "Afghanistan", "AL": "Albania", "AM": "Armenia", "AO": "Angola",
    "AR": "Argentina", "AT": "Austria", "AU": "Australia", "AZ": "Azerbaijan", "BA": "Bosnia and Herzegovina",
    "BB": "Barbados", "BD": "Bangladesh", "BE": "Belgium", "BF": "Burkina Faso", "BG": "Bulgaria",
    "BH": "Bahrain", "BI": "Burundi", "BJ": "Benin", "BN": "Brunei Darussalam", "BO": "Bolivia",
    "BR": "Brazil", "BS": "Bahamas", "BT": "Bhutan", "BW": "Botswana", "BY": "Belarus",
    "BZ": "Belize", "CA": "Canada", "CD": "Congo (Dem. Rep.)", "CH": "Switzerland", "CI": "Cote d'Ivoire",
    "CL": "Chile", "CM": "Cameroon", "CN": "China", "CO": "Colombia", "CR": "Costa Rica",
    "CU": "Cuba", "CV": "Cape Verde", "CY": "Cyprus", "CZ": "Czech Republic", "DE": "Germany",
    "DJ": "Djibouti", "DK": "Denmark", "DM": "Dominica", "DO": "Dominican Republic", "DZ": "Algeria",
    "EC": "Ecuador", "EE": "Estonia", "EG": "Egypt", "ER": "Eritrea", "ES": "Spain",
    "ET": "Ethiopia", "FI": "Finland", "FJ": "Fiji", "FR": "France", "GA": "Gabon",
    "GB": "United Kingdom", "GD": "Grenada", "GE": "Georgia", "GH": "Ghana", "GM": "Gambia",
    "GN": "Guinea", "GR": "Greece", "GT": "Guatemala", "GY": "Guyana", "HK": "Hong Kong",
    "HN": "Honduras", "HR": "Croatia", "HT": "Haiti", "HU": "Hungary", "ID": "Indonesia",
    "IE": "Ireland", "IL": "Israel", "IN": "India", "IQ": "Iraq", "IR": "Iran",
    "IS": "Iceland", "IT": "Italy", "JM": "Jamaica", "JO": "Jordan", "JP": "Japan",
    "KE": "Kenya", "KG": "Kyrgyzstan", "KH": "Cambodia", "KR": "Korea (Rep.)", "KW": "Kuwait",
    "KZ": "Kazakhstan", "LA": "Laos", "LB": "Lebanon", "LC": "Saint Lucia", "LI": "Liechtenstein",
    "LK": "Sri Lanka", "LR": "Liberia", "LS": "Lesotho", "LT": "Lithuania", "LU": "Luxembourg",
    "LV": "Latvia", "LY": "Libya", "MA": "Morocco", "MC": "Monaco", "MD": "Moldova",
    "ME": "Montenegro", "MG": "Madagascar", "MK": "North Macedonia", "ML": "Mali", "MM": "Myanmar",
    "MN": "Mongolia", "MO": "Macao", "MR": "Mauritania", "MT": "Malta", "MU": "Mauritius",
    "MV": "Maldives", "MW": "Malawi", "MX": "Mexico", "MY": "Malaysia", "MZ": "Mozambique",
    "NA": "Namibia", "NE": "Niger", "NG": "Nigeria", "NI": "Nicaragua", "NL": "Netherlands",
    "NO": "Norway", "NP": "Nepal", "NZ": "New Zealand", "OM": "Oman", "PA": "Panama",
    "PE": "Peru", "PG": "Papua New Guinea", "PH": "Philippines", "PK": "Pakistan", "PL": "Poland",
    "PT": "Portugal", "PY": "Paraguay", "QA": "Qatar", "RO": "Romania", "RS": "Serbia",
    "RU": "Russian Federation", "RW": "Rwanda", "SA": "Saudi Arabia", "SB": "Solomon Islands",
    "SC": "Seychelles", "SD": "Sudan", "SE": "Sweden", "SG": "Singapore", "SI": "Slovenia",
    "SK": "Slovakia", "SL": "Sierra Leone", "SN": "Senegal", "SO": "Somalia", "SR": "Suriname",
    "SV": "El Salvador", "SY": "Syria", "SZ": "Eswatini", "TD": "Chad", "TG": "Togo",
    "TH": "Thailand", "TJ": "Tajikistan", "TM": "Turkmenistan", "TN": "Tunisia", "TO": "Tonga",
    "TR": "Turkey", "TT": "Trinidad and Tobago", "TW": "Taiwan", "TZ": "Tanzania", "UA": "Ukraine",
    "UG": "Uganda", "US": "United States of America", "UY": "Uruguay", "UZ": "Uzbekistan",
    "VC": "Saint Vincent and the Grenadines", "VE": "Venezuela", "VN": "Vietnam", "VU": "Vanuatu",
    "WS": "Samoa", "YE": "Yemen", "ZA": "South Africa", "ZM": "Zambia", "ZW": "Zimbabwe",
}

AIRLINE_PREFIX_MAP = {
    "LH": "Lufthansa (LH)",
    "SQ": "Singapore Airlines (SQ)",
    "EY": "Etihad Airways (EY)",
    "EK": "Emirates (EK)",
    "AI": "Air India (AI)",
    "6E": "IndiGo (6E)",
    "BA": "British Airways (BA)",
    "QR": "Qatar Airways (QR)",
    "FZ": "flydubai (FZ)",
    "GF": "Gulf Air (GF)",
    "WY": "Oman Air (WY)",
    "UL": "SriLankan Airlines (UL)",
    "MH": "Malaysia Airlines (MH)",
    "TG": "Thai Airways (TG)",
    "CX": "Cathay Pacific (CX)",
    "JL": "Japan Airlines (JL)",
    "NH": "All Nippon Airways (NH)",
    "AF": "Air France (AF)",
    "KL": "KLM Royal Dutch Airlines (KL)",
    "TK": "Turkish Airlines (TK)",
    "ET": "Ethiopian Airlines (ET)",
    "SV": "Saudia (SV)",
    "KU": "Kuwait Airways (KU)",
}

IBC_BRANCH_MAP = {
    "B": "EMS Speed Post",
    "C": "International Air Parcel",
    "A": "FLM / Letter Mail",
}


def resolve_airline_from_flight_route(flight_route_str, configured_leg1="", configured_leg2=""):
    """Maps a Closing Scan `Flight Route` code + configured Routing Plan LEG 1/LEG 2 into a standardized Airline name."""
    fr = str(flight_route_str or "").strip()
    fru = fr.upper()

    # Check explicit airline codes in Flight Route (e.g., LH0759, SQ0529, EY0269, CMB (6E), 6E MUM, AI MUM, AI DEL, AI BLR)
    if "(6E)" in fru or fru.startswith("6E ") or fru.startswith("6E-") or re.match(r"^6E\d+", fru):
        return "IndiGo (6E)"
    if fru.startswith("AI ") or fru.startswith("AI-") or re.match(r"^AI\d+", fru) or "VIA DEL" in fru or "VIA BOM" in fru or "VIA BLR" in fru:
        return "Air India (AI)"

    m_code = re.match(r"^([A-Z]{2})\d+", fru)
    if m_code:
        prefix = m_code.group(1)
        if prefix in AIRLINE_PREFIX_MAP:
            return AIRLINE_PREFIX_MAP[prefix]

    # If Flight Route is a destination/gateway code (e.g. FR, DE, GB, CA, MCT), check configured LEG 1 / LEG 2 in Routing Plan
    leg_combined = f"{configured_leg1} {configured_leg2}".strip()
    if leg_combined and leg_combined not in ("—", "nan"):
        for code, airline_label in AIRLINE_PREFIX_MAP.items():
            short_name = airline_label.split(" (")[0].upper()
            if short_name in leg_combined.upper() or re.search(rf"\b{code}[-\s]?\d+", leg_combined.upper()):
                return airline_label

    if fru in ("FR", "DE", "GB", "CA", "MCT"):
        return f"Air India / Connecting ({fru} Ramp/Direct)"
    return fr if fr else "Unassigned Carrier"


def _match_iso_to_routing_row(iso2, routing_lookup_upper):
    """Matches a 2-letter ISO country code to the closest destination entry in `routing_master`."""
    iso_clean = str(iso2 or "").strip().upper()
    canonical = ISO2_TO_COUNTRY_CANONICAL.get(iso_clean, "")
    if canonical and canonical.upper() in routing_lookup_upper:
        return canonical, routing_lookup_upper[canonical.upper()]
    # Fallback partial match
    if canonical:
        for k_up, r_obj in routing_lookup_upper.items():
            if canonical.upper() in k_up or k_up in canonical.upper():
                return r_obj["Destination"], r_obj
    return (canonical if canonical else iso_clean), None


def extract_date_from_excel_or_filename(xl_file_obj, fallback_date_str):
    """Attempts to detect the reporting date from the filename (e.g., '26 Nov 2026.xlsm') or 'DR' / 'Receipts & Desp' sheet."""
    fname = getattr(xl_file_obj, "name", "") or ""
    m = re.search(r"(\d{1,2}[\s._-]+[A-Za-z]{3,9}[\s._-]+\d{4})", fname)
    if m:
        raw_dt = re.sub(r"[\s._-]+", " ", m.group(1)).strip()
        for fmt in ("%d %b %Y", "%d %B %Y"):
            try:
                return datetime.strptime(raw_dt, fmt).strftime("%d-%b-%Y")
            except Exception:
                pass
    m2 = re.search(r"(\d{1,2}[.-]\d{1,2}[.-]\d{4})", fname)
    if m2:
        raw_dt2 = m2.group(1).replace(".", "-")
        for fmt in ("%d-%m-%Y", "%m-%d-%Y"):
            try:
                return datetime.strptime(raw_dt2, fmt).strftime("%d-%b-%Y")
            except Exception:
                pass
    return fallback_date_str


def parse_closing_scan_excel(uploaded_excel_file, routing_df):
    """
    Parses the 'Closing Scan' sheet from the daily uploaded Excel (.xlsx / .xlsm),
    decodes UPU S9 Receptacle IDs, maps Flight Routes & Destinations to configured Routing Plan airlines,
    and returns a structured DataFrame of all closed receptacles.
    """
    xl = pd.ExcelFile(uploaded_excel_file)
    target_sheet = None
    for sname in xl.sheet_names:
        if sname.strip().lower() == "closing scan":
            target_sheet = sname
            break
    if target_sheet is None:
        raise ValueError("The uploaded Excel workbook does not contain a 'Closing Scan' sheet.")

    df_raw = pd.read_excel(xl, sheet_name=target_sheet)
    # Identify Flight Route and Receptacle ID columns
    col_map = {str(c).strip().lower(): c for c in df_raw.columns}
    fr_col = col_map.get("flight route", df_raw.columns[0])
    rec_col = col_map.get("receptacle id", df_raw.columns[1] if len(df_raw.columns) > 1 else df_raw.columns[0])

    routing_lookup_upper = {
        str(r["Destination"]).strip().upper(): r
        for _, r in routing_df.iterrows()
    }

    parsed_rows = []
    for _, row in df_raw.iterrows():
        rec_id = str(row.get(rec_col, "") or "").strip()
        # Valid UPU S9 receptacle ID is 29 chars (e.g., INMAACHRZAGCACN60102001100103)
        if not rec_id or rec_id.lower() == "nan" or len(rec_id) < 25 or not rec_id[:2].isalpha():
            continue

        flight_route = str(row.get(fr_col, "") or "").strip()
        if flight_route.lower() == "nan":
            flight_route = ""

        # Decode UPU S9 barcode fields directly (works even if Excel formulas weren't cached)
        ibc_branch_code = rec_id[5:6].upper()
        impc_code = rec_id[6:12].upper()
        mail_subclass = rec_id[12:15].upper()
        despatch_no = rec_id[16:20]
        receptacle_no = rec_id[20:23]
        raw_wt_digits = rec_id[-4:]
        try:
            weight_kg = round(int(raw_wt_digits) / 10.0, 2)
        except Exception:
            wt_val = row.get(col_map.get("in kgs.", ""), 0.0)
            weight_kg = float(wt_val) if pd.notna(wt_val) else 0.0

        country_iso = impc_code[:2]
        dest_name, r_rec = _match_iso_to_routing_row(country_iso, routing_lookup_upper)

        if r_rec is not None:
            cfg_pathway = str(r_rec.get("Routing Classification", "—"))
            cfg_leg1 = str(r_rec.get("LEG 1 Airline & Sector", "—"))
            cfg_leg2 = str(r_rec.get("LEG 2 Airline & Sector", "—"))
        else:
            cfg_pathway, cfg_leg1, cfg_leg2 = "Not Configured in Routing Plan", "—", "—"

        airline_name = resolve_airline_from_flight_route(flight_route, cfg_leg1, cfg_leg2)
        mail_cat = IBC_BRANCH_MAP.get(ibc_branch_code, f"Other ({ibc_branch_code})")

        parsed_rows.append({
            "Flight Route": flight_route if flight_route else "Unspecified",
            "Airline Name": airline_name,
            "Receptacle ID": rec_id,
            "IBC Branch": ibc_branch_code,
            "Mail Category": mail_cat,
            "IMPC Code": impc_code,
            "Mail/Sub Class": mail_subclass,
            "Despatch No.": despatch_no,
            "Receptacle No.": receptacle_no,
            "Weight (Kgs)": weight_kg,
            "Country ISO": country_iso,
            "Destination": dest_name,
            "Configured Routing Plan": cfg_pathway,
            "Configured LEG 1": cfg_leg1,
            "Configured LEG 2": cfg_leg2,
        })

    if not parsed_rows:
        raise ValueError("No valid 29-character UPU Receptacle IDs were found in the 'Closing Scan' sheet.")

    return pd.DataFrame(parsed_rows)


def _to_iso_date_str(handover_date_str):
    try:
        return datetime.strptime(str(handover_date_str).strip(), "%d-%b-%Y").strftime("%Y-%m-%d")
    except Exception:
        return str(handover_date_str).strip()


def save_airline_handover_batch(handover_date_str, source_filename, parsed_df, uploaded_by="FPO User"):
    """Persists a daily Closing Scan batch into SQLite (`airline_handover_logs` and `airline_handover_items`)."""
    ts_now = get_ist_timestamp()
    iso_dt = _to_iso_date_str(handover_date_str)
    total_bags = int(len(parsed_df))
    total_wt = round(float(parsed_df["Weight (Kgs)"].sum()), 2)

    if _supabase_enabled():
        sb_delete("airline_handover_items", f"handover_date=eq.{urllib.parse.quote(handover_date_str)}")
        sb_upsert("airline_handover_logs", [{
            "handover_date": handover_date_str,
            "handover_iso_date": iso_dt,
            "source_filename": source_filename,
            "total_bags": total_bags,
            "total_weight_kg": total_wt,
            "uploaded_by": uploaded_by,
            "uploaded_at": ts_now,
        }], on_conflict="handover_date")
        sb_insert("airline_handover_items", [
            {
                "handover_date": handover_date_str,
                "handover_iso_date": iso_dt,
                "flight_route": str(r["Flight Route"]),
                "airline_name": str(r["Airline Name"]),
                "receptacle_id": str(r["Receptacle ID"]),
                "ibc_branch": str(r["IBC Branch"]),
                "mail_category": str(r["Mail Category"]),
                "impc_code": str(r["IMPC Code"]),
                "mail_subclass": str(r["Mail/Sub Class"]),
                "despatch_no": str(r["Despatch No."]),
                "receptacle_no": str(r["Receptacle No."]),
                "weight_kg": float(r["Weight (Kgs)"]),
                "country_iso": str(r["Country ISO"]),
                "destination_name": str(r["Destination"]),
                "configured_pathway": str(r["Configured Routing Plan"]),
                "configured_leg1": str(r["Configured LEG 1"]),
                "configured_leg2": str(r["Configured LEG 2"]),
            }
            for _, r in parsed_df.iterrows()
        ])
        return
    conn = get_routing_db_conn()
    try:
        conn.execute("DELETE FROM airline_handover_items WHERE handover_date = ?", (handover_date_str,))
        conn.execute(
            """
            INSERT INTO airline_handover_logs (handover_date, handover_iso_date, source_filename, total_bags, total_weight_kg, uploaded_by, uploaded_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(handover_date) DO UPDATE SET
                handover_iso_date=excluded.handover_iso_date,
                source_filename=excluded.source_filename,
                total_bags=excluded.total_bags,
                total_weight_kg=excluded.total_weight_kg,
                uploaded_by=excluded.uploaded_by,
                uploaded_at=excluded.uploaded_at
            """,
            (handover_date_str, iso_dt, source_filename, total_bags, total_wt, uploaded_by, ts_now),
        )
        conn.executemany(
            """
            INSERT INTO airline_handover_items (
                handover_date, handover_iso_date, flight_route, airline_name, receptacle_id, ibc_branch, mail_category,
                impc_code, mail_subclass, despatch_no, receptacle_no, weight_kg,
                country_iso, destination_name, configured_pathway, configured_leg1, configured_leg2
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    handover_date_str,
                    iso_dt,
                    str(r["Flight Route"]),
                    str(r["Airline Name"]),
                    str(r["Receptacle ID"]),
                    str(r["IBC Branch"]),
                    str(r["Mail Category"]),
                    str(r["IMPC Code"]),
                    str(r["Mail/Sub Class"]),
                    str(r["Despatch No."]),
                    str(r["Receptacle No."]),
                    float(r["Weight (Kgs)"]),
                    str(r["Country ISO"]),
                    str(r["Destination"]),
                    str(r["Configured Routing Plan"]),
                    str(r["Configured LEG 1"]),
                    str(r["Configured LEG 2"]),
                )
                for _, r in parsed_df.iterrows()
            ],
        )
        conn.commit()
    finally:
        conn.close()


def load_airline_handover_logs():
    if _supabase_enabled():
        rows = sb_select("airline_handover_logs", "select=handover_date,handover_iso_date,source_filename,total_bags,total_weight_kg,uploaded_by,uploaded_at&order=handover_iso_date.desc,uploaded_at.desc") or []
        return pd.DataFrame([
            {
                "Handover Date": r.get("handover_date", ""),
                "ISO Date": r.get("handover_iso_date", ""),
                "Excel File": r.get("source_filename", ""),
                "Total Bags": r.get("total_bags", 0),
                "Total Weight (Kgs)": r.get("total_weight_kg", 0.0),
                "Uploaded By": r.get("uploaded_by", ""),
                "Uploaded At": r.get("uploaded_at", ""),
            }
            for r in rows
        ], columns=["Handover Date", "ISO Date", "Excel File", "Total Bags", "Total Weight (Kgs)", "Uploaded By", "Uploaded At"])
    conn = get_routing_db_conn()
    try:
        return pd.read_sql_query(
            """
            SELECT
                handover_date AS "Handover Date",
                handover_iso_date AS "ISO Date",
                source_filename AS "Excel File",
                total_bags AS "Total Bags",
                total_weight_kg AS "Total Weight (Kgs)",
                uploaded_by AS "Uploaded By",
                uploaded_at AS "Uploaded At"
            FROM airline_handover_logs
            ORDER BY handover_iso_date DESC, uploaded_at DESC
            """,
            conn,
        )
    finally:
        conn.close()


def load_airline_handover_items_by_range(start_iso=None, end_iso=None):
    """Fetches stored Closing Scan bag records filtered by ISO date range (inclusive)."""
    if _supabase_enabled():
        q = "select=handover_date,handover_iso_date,airline_name,flight_route,destination_name,country_iso,mail_category,ibc_branch,mail_subclass,despatch_no,receptacle_no,receptacle_id,weight_kg,configured_pathway,configured_leg1,configured_leg2&order=handover_iso_date.asc,id.asc"
        if start_iso and end_iso:
            q += f"&handover_iso_date=gte.{start_iso}&handover_iso_date=lte.{end_iso}"
        rows = sb_select("airline_handover_items", q) or []
        return pd.DataFrame([
            {
                "Handover Date": r.get("handover_date", ""),
                "ISO Date": r.get("handover_iso_date", ""),
                "Airline Name": r.get("airline_name", ""),
                "Flight Route": r.get("flight_route", ""),
                "Destination": r.get("destination_name", ""),
                "ISO": r.get("country_iso", ""),
                "Mail Category": r.get("mail_category", ""),
                "Branch": r.get("ibc_branch", ""),
                "Sub-Class": r.get("mail_subclass", ""),
                "Despatch No.": r.get("despatch_no", ""),
                "Bag No.": r.get("receptacle_no", ""),
                "Receptacle ID": r.get("receptacle_id", ""),
                "Weight (Kgs)": r.get("weight_kg", 0.0),
                "Configured Routing Plan": r.get("configured_pathway", ""),
                "Configured LEG 1": r.get("configured_leg1", ""),
                "Configured LEG 2": r.get("configured_leg2", ""),
            }
            for r in rows
        ], columns=[
            "Handover Date", "ISO Date", "Airline Name", "Flight Route", "Destination", "ISO",
            "Mail Category", "Branch", "Sub-Class", "Despatch No.", "Bag No.", "Receptacle ID",
            "Weight (Kgs)", "Configured Routing Plan", "Configured LEG 1", "Configured LEG 2",
        ])
    conn = get_routing_db_conn()
    try:
        if start_iso and end_iso:
            return pd.read_sql_query(
                """
                SELECT
                    handover_date AS "Handover Date",
                    handover_iso_date AS "ISO Date",
                    airline_name AS "Airline Name",
                    flight_route AS "Flight Route",
                    destination_name AS "Destination",
                    country_iso AS "ISO",
                    mail_category AS "Mail Category",
                    ibc_branch AS "Branch",
                    mail_subclass AS "Sub-Class",
                    despatch_no AS "Despatch No.",
                    receptacle_no AS "Bag No.",
                    receptacle_id AS "Receptacle ID",
                    weight_kg AS "Weight (Kgs)",
                    configured_pathway AS "Configured Routing Plan",
                    configured_leg1 AS "Configured LEG 1",
                    configured_leg2 AS "Configured LEG 2"
                FROM airline_handover_items
                WHERE handover_iso_date >= ? AND handover_iso_date <= ?
                ORDER BY handover_iso_date ASC, id ASC
                """,
                conn,
                params=(start_iso, end_iso),
            )
        return pd.read_sql_query(
            """
            SELECT
                handover_date AS "Handover Date",
                handover_iso_date AS "ISO Date",
                airline_name AS "Airline Name",
                flight_route AS "Flight Route",
                destination_name AS "Destination",
                country_iso AS "ISO",
                mail_category AS "Mail Category",
                ibc_branch AS "Branch",
                mail_subclass AS "Sub-Class",
                despatch_no AS "Despatch No.",
                receptacle_no AS "Bag No.",
                receptacle_id AS "Receptacle ID",
                weight_kg AS "Weight (Kgs)",
                configured_pathway AS "Configured Routing Plan",
                configured_leg1 AS "Configured LEG 1",
                configured_leg2 AS "Configured LEG 2"
            FROM airline_handover_items
            ORDER BY handover_iso_date ASC, id ASC
            """,
            conn,
        )
    finally:
        conn.close()


def delete_airline_handover_date(handover_date_str):
    if _supabase_enabled():
        q = f"handover_date=eq.{urllib.parse.quote(handover_date_str)}"
        sb_delete("airline_handover_items", q)
        sb_delete("airline_handover_logs", q)
        return
    conn = get_routing_db_conn()
    try:
        conn.execute("DELETE FROM airline_handover_items WHERE handover_date = ?", (handover_date_str,))
        conn.execute("DELETE FROM airline_handover_logs WHERE handover_date = ?", (handover_date_str,))
        conn.commit()
    finally:
        conn.close()


def render_airline_handover_monitoring_dashboard(routing_df, current_role, key_prefix="handover"):
    """
    Renders the Daily Airline Bag Handover Monitoring Dashboard with Date Range selection:
      - Daily Excel (.xlsx / .xlsm) uploader reading the 'Closing Scan' sheet
      - Date Range selector (From Date -> To Date) + Destination filter
      - Day-Wise & Destination-Wise Bag Breakup (`Date`, `Destination`, `No. of Bags`, `Weight (Kgs)`, category split)
      - Consolidated Destination-Wise Summary & Airline-Wise Handover Summary across the selected Date Range
      - Excel, CSV, Print & WhatsApp Share + SQLite DB Backup Download
    """
    st.markdown(
        """
        <div style="background:linear-gradient(135deg,#FFFDF2 0%,#FFF8E1 100%);border:2px solid #FFCC00;border-left:6px solid #CE2029;border-radius:10px;padding:14px 18px;margin-bottom:14px;">
            <h3 style="margin:0 0 4px 0;color:#CE2029;border:none;padding:0;">✈️ Daily Airline Bag Handover Monitoring Dashboard</h3>
            <p style="margin:0;color:#5C4500;font-size:0.88rem;font-weight:600;">
                Upload daily despatch workbooks (<code>.xlsx</code> / <code>.xlsm</code>) to extract the <b>Closing Scan</b> sheet,
                query any <b>Date Range</b> from the database, and view day-wise destination bag counts & weights in Kgs.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.expander("📤 Upload Daily Closing Scan Excel (.xlsx / .xlsm)", expanded=True):
        up_c1, up_c2, up_c3 = st.columns([2.0, 1.3, 1.3])
        with up_c1:
            daily_xl_file = st.file_uploader(
                "Attach Daily Despatch Excel File (must include 'Closing Scan' sheet)",
                type=["xlsx", "xlsm"],
                key=f"{key_prefix}_daily_xl_uploader",
            )
        default_dt = datetime.now(timezone(timedelta(hours=5, minutes=30))).date()
        if daily_xl_file is not None:
            detected_str = extract_date_from_excel_or_filename(daily_xl_file, default_dt.strftime("%d-%b-%Y"))
            try:
                default_dt = datetime.strptime(detected_str, "%d-%b-%Y").date()
            except Exception:
                pass
        with up_c2:
            handover_dt_val = st.date_input(
                "Handover / Despatch Date",
                value=default_dt,
                key=f"{key_prefix}_handover_date_input",
            )
        with up_c3:
            st.write("")
            st.write("")
            process_btn = st.button(
                "🚀 Import Closing Scan",
                use_container_width=True,
                key=f"{key_prefix}_import_closing_btn",
            )

        if process_btn:
            if daily_xl_file is None:
                st.error("Please select a daily Excel file (.xlsx or .xlsm) first.")
            else:
                try:
                    parsed_df = parse_closing_scan_excel(daily_xl_file, routing_df)
                    h_date_str = handover_dt_val.strftime("%d-%b-%Y")
                    save_airline_handover_batch(
                        handover_date_str=h_date_str,
                        source_filename=daily_xl_file.name,
                        parsed_df=parsed_df,
                        uploaded_by=current_role,
                    )
                    st.success(
                        f"Imported **{len(parsed_df)} bags** ({parsed_df['Weight (Kgs)'].sum():,.1f} Kgs) "
                        f"for **{h_date_str}** from `{daily_xl_file.name}`!"
                    )
                    st.rerun()
                except Exception as ex:
                    st.error(f"Failed to parse Closing Scan sheet: {ex}")

    logs_df = load_airline_handover_logs()
    if logs_df.empty:
        st.info("No daily Closing Scan records uploaded yet. Upload a daily Excel file above to view the Airline Handover Monitoring Dashboard.")
        return

    # Determine min and max stored dates for the Date Range Picker
    valid_iso_dates = sorted([d for d in logs_df["ISO Date"].tolist() if str(d).strip()])
    min_stored_date = datetime.strptime(valid_iso_dates[0], "%Y-%m-%d").date() if valid_iso_dates else default_dt
    max_stored_date = datetime.strptime(valid_iso_dates[-1], "%Y-%m-%d").date() if valid_iso_dates else default_dt

    st.markdown("#### 📅 Select Date Range, Airline & Destination Filters")
    dr_col1, dr_col2, dr_col3, dr_col4 = st.columns([1.1, 1.1, 1.5, 1.5])
    with dr_col1:
        from_date = st.date_input(
            "From Date",
            value=min_stored_date,
            min_value=min_stored_date,
            max_value=max_stored_date,
            key=f"{key_prefix}_from_date",
        )
    with dr_col2:
        to_date = st.date_input(
            "To Date",
            value=max_stored_date,
            min_value=min_stored_date,
            max_value=max_stored_date,
            key=f"{key_prefix}_to_date",
        )

    if from_date > to_date:
        st.error("'From Date' cannot be later than 'To Date'.")
        return

    start_iso = from_date.strftime("%Y-%m-%d")
    end_iso = to_date.strftime("%Y-%m-%d")
    range_label = (
        from_date.strftime("%d-%b-%Y")
        if from_date == to_date
        else f"{from_date.strftime('%d-%b-%Y')} to {to_date.strftime('%d-%b-%Y')}"
    )

    items_df = load_airline_handover_items_by_range(start_iso=start_iso, end_iso=end_iso)
    if items_df.empty:
        st.warning(f"No Closing Scan records found between **{from_date.strftime('%d-%b-%Y')}** and **{to_date.strftime('%d-%b-%Y')}**.")
        return

    with dr_col3:
        avail_airlines = ["All Airlines"] + sorted(items_df["Airline Name"].dropna().unique().tolist())
        sel_airline_filter = st.selectbox(
            "Filter by Airline / Carrier",
            avail_airlines,
            key=f"{key_prefix}_airline_filter",
        )

    if sel_airline_filter != "All Airlines":
        items_df = items_df[items_df["Airline Name"] == sel_airline_filter].reset_index(drop=True)
        range_label = f"{range_label} | Airline: {sel_airline_filter}"

    with dr_col4:
        avail_dests = ["All Destinations"] + sorted(items_df["Destination"].dropna().unique().tolist())
        sel_dest_filter = st.selectbox(
            "Filter by Destination",
            avail_dests,
            key=f"{key_prefix}_dest_filter",
        )

    if sel_dest_filter != "All Destinations":
        items_df = items_df[items_df["Destination"] == sel_dest_filter].reset_index(drop=True)
        range_label = f"{range_label} | Dest: {sel_dest_filter}"

    if items_df.empty:
        st.warning("No Closing Scan records match the selected Airline and Destination filters.")
        return

    # Top KPI Metrics for Selected Date Range
    tot_bags = len(items_df)
    tot_wt_kg = round(float(items_df["Weight (Kgs)"].sum()), 2)
    ems_bags = len(items_df[items_df["Branch"] == "B"])
    parcel_bags = len(items_df[items_df["Branch"] == "C"])
    flm_bags = len(items_df[items_df["Branch"] == "A"])
    unique_dests = items_df["Destination"].nunique()
    days_covered = items_df["Handover Date"].nunique()

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Total Bags Handed Over", f"{tot_bags}")
    k2.metric("Total Weight (Kgs)", f"{tot_wt_kg:,.1f} kg")
    k3.metric("EMS / Parcel / FLM", f"{ems_bags} / {parcel_bags} / {flm_bags}")
    k4.metric("Destinations Covered", f"{unique_dests}")
    k5.metric("Despatch Days in Range", f"{days_covered}")

    # 1. Day-Wise & Destination-Wise Breakup (Date, Destination, No. of Bags, Weight in Kgs)
    st.markdown(f"#### 📆 Day-Wise & Destination-Wise Bag Breakup ({range_label})")
    day_dest_rows = []
    for (iso_d, h_date, dest, iso_c, cfg_plan), grp in items_df.groupby(
        ["ISO Date", "Handover Date", "Destination", "ISO", "Configured Routing Plan"]
    ):
        airlines_used = ", ".join(sorted(grp["Airline Name"].unique().tolist()))
        routes_used = ", ".join(sorted(grp["Flight Route"].unique().tolist()))
        day_dest_rows.append({
            "ISO_Sort": iso_d,
            "Date": h_date,
            "Destination": dest,
            "ISO": iso_c,
            "Airline / Carrier": airlines_used,
            "Flight Route": routes_used,
            "Configured Routing Plan": cfg_plan,
            "EMS Bags": len(grp[grp["Branch"] == "B"]),
            "Parcel Bags": len(grp[grp["Branch"] == "C"]),
            "FLM Bags": len(grp[grp["Branch"] == "A"]),
            "No. of Bags": len(grp),
            "Weight (Kgs)": round(float(grp["Weight (Kgs)"].sum()), 2),
        })
    day_wise_dest_df = (
        pd.DataFrame(day_dest_rows)
        .sort_values(by=["ISO_Sort", "Destination"], ascending=[True, True])
        .drop(columns=["ISO_Sort"])
        .reset_index(drop=True)
    )
    st.dataframe(day_wise_dest_df, use_container_width=True, hide_index=True)

    # 2. Consolidated Destination-Wise Summary across the Date Range
    st.markdown(f"#### 🌍 Consolidated Destination-Wise Summary ({range_label})")
    dest_tot_rows = []
    for (dest, iso_c, cfg_plan), grp in items_df.groupby(["Destination", "ISO", "Configured Routing Plan"]):
        dest_tot_rows.append({
            "Destination": dest,
            "ISO": iso_c,
            "Configured Routing Plan": cfg_plan,
            "Active Days": grp["Handover Date"].nunique(),
            "EMS Bags": len(grp[grp["Branch"] == "B"]),
            "Parcel Bags": len(grp[grp["Branch"] == "C"]),
            "FLM Bags": len(grp[grp["Branch"] == "A"]),
            "Total No. of Bags": len(grp),
            "Total Weight (Kgs)": round(float(grp["Weight (Kgs)"].sum()), 2),
        })
    dest_summary_df = (
        pd.DataFrame(dest_tot_rows)
        .sort_values(by=["Total No. of Bags", "Total Weight (Kgs)"], ascending=[False, False])
        .reset_index(drop=True)
    )
    st.dataframe(dest_summary_df, use_container_width=True, hide_index=True)

    # 3. Airline-Wise Handover Summary across the Date Range
    st.markdown(f"#### 🛫 Airline-Wise Bag Handover Summary ({range_label})")
    airline_rows = []
    for airline, grp in items_df.groupby("Airline Name"):
        routes_str = ", ".join(sorted(grp["Flight Route"].unique().tolist()))
        dests_cnt = grp["Destination"].nunique()
        b_ems = len(grp[grp["Branch"] == "B"])
        b_par = len(grp[grp["Branch"] == "C"])
        b_flm = len(grp[grp["Branch"] == "A"])
        airline_rows.append({
            "Airline / Carrier": airline,
            "Flight Route Codes": routes_str,
            "Destinations": dests_cnt,
            "EMS Bags": b_ems,
            "Parcel Bags": b_par,
            "FLM Bags": b_flm,
            "Total No. of Bags": len(grp),
            "Total Weight (Kgs)": round(float(grp["Weight (Kgs)"].sum()), 2),
        })
    airline_summary_df = pd.DataFrame(airline_rows).sort_values(by=["Total No. of Bags", "Total Weight (Kgs)"], ascending=False).reset_index(drop=True)
    st.dataframe(airline_summary_df, use_container_width=True, hide_index=True)

    # 4. Export, Print & WhatsApp Share for Date Range Report
    ts_ho = get_ist_timestamp()
    safe_dt_lbl = f"{start_iso}_to_{end_iso}"
    ho_xlsx_buf = io.BytesIO()
    with pd.ExcelWriter(ho_xlsx_buf, engine="openpyxl") as writer:
        day_wise_dest_df.to_excel(writer, index=False, sheet_name="Day_Wise_Destination_Breakup")
        dest_summary_df.to_excel(writer, index=False, sheet_name="Destination_Summary")
        airline_summary_df.to_excel(writer, index=False, sheet_name="Airline_Summary")
        items_df.drop(columns=["ISO Date"]).to_excel(writer, index=False, sheet_name="All_Scanned_Bags")
    ho_xlsx_buf.seek(0)

    ho_wa_lines = [
        f"*INDIA POST — Airline & Destination Bag Handover Report ({range_label})*",
        f"*Total Bags:* {tot_bags} | *Total Weight:* {tot_wt_kg:,.1f} Kgs",
        f"*EMS:* {ems_bags} | *Parcel:* {parcel_bags} | *FLM:* {flm_bags}",
        "----------------------------------------",
    ]
    for _, ar in airline_summary_df.iterrows():
        ho_wa_lines.append(
            f"• *{ar['Airline / Carrier']}*: *{ar['Total No. of Bags']} bags* ({ar['Total Weight (Kgs)']} Kgs)"
        )
    ho_wa_lines.extend([
        "----------------------------------------",
        f"_Generated on: {ts_ho}_",
        "_International Business Centre, O/o The Director, Foreign Post, Chennai 600001_",
    ])
    ho_wa_url = f"https://wa.me/?text={urllib.parse.quote(chr(10).join(ho_wa_lines))}"

    ex1, ex2, ex3 = st.columns([1.5, 1.5, 1.5])
    with ex1:
        st.download_button(
            label="📥 Download Date-Range Report (Excel)",
            data=ho_xlsx_buf.getvalue(),
            file_name=f"India_Post_Bag_Handover_{safe_dt_lbl}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"{key_prefix}_dl_ho_xlsx_{safe_dt_lbl}",
        )
    with ex2:
        st.link_button(
            label="💬 Share Summary on WhatsApp",
            url=ho_wa_url,
            use_container_width=True,
        )
    with ex3:
        ho_html_1 = f"<h2>Day-Wise & Destination-Wise Bag Breakup ({range_label})</h2>" + _df_to_clean_html_table(day_wise_dest_df)
        ho_html_2 = f"<h2>Airline-Wise Bag Handover Summary ({range_label})</h2>" + _df_to_clean_html_table(airline_summary_df)
        render_dedicated_print_button(
            button_label="🖨️ Print Date-Range Report",
            report_title=f"Destination & Airline Bag Handover Report ({range_label})",
            subtitle_line=f"Total Bags: {tot_bags} | Total Weight: {tot_wt_kg:,.1f} Kgs | EMS: {ems_bags} | Parcel: {parcel_bags} | FLM: {flm_bags}",
            tables_html_list=[ho_html_1, ho_html_2],
            generated_ts=ts_ho,
            btn_id=f"{key_prefix}_print_ho_{safe_dt_lbl}",
            bg_color="#CE2029",
        )

    with st.expander("🗄️ Database History, Backup & Individual Receptacles"):
        st.markdown("**Stored Daily Closing Scan Batches in Database (`portal_routing.db`):**")
        st.dataframe(logs_df.drop(columns=["ISO Date"]), use_container_width=True, hide_index=True)

        db_c1, db_c2 = st.columns([1.6, 2.0])
        with db_c1:
            if os.path.exists(ROUTING_DB_FILE):
                with open(ROUTING_DB_FILE, "rb") as dbf:
                    st.download_button(
                        label="💾 Download Full SQLite Database Backup (.db)",
                        data=dbf.read(),
                        file_name=f"portal_routing_backup_{datetime.now().strftime('%Y%m%d')}.db",
                        mime="application/octet-stream",
                        use_container_width=True,
                        key=f"{key_prefix}_dl_db_backup",
                    )
        with db_c2:
            del_date_sel = st.selectbox(
                "Select a Stored Date to Delete (if re-uploading)",
                logs_df["Handover Date"].tolist(),
                key=f"{key_prefix}_del_date_sel",
            )
            if st.button("🗑️ Delete Selected Date Batch", key=f"{key_prefix}_del_batch_btn"):
                delete_airline_handover_date(del_date_sel)
                st.success(f"Deleted Closing Scan log for {del_date_sel}.")
                st.rerun()

        st.markdown("**Individual Scanned Receptacles in Selected Range:**")
        st.dataframe(items_df.drop(columns=["ISO Date"]), use_container_width=True, hide_index=True)


def get_latest_routing_db_timestamp(routing_df):
    """Returns the most recent `Last Updated` timestamp recorded in `routing_master`."""
    if routing_df is None or routing_df.empty or "Last Updated" not in routing_df.columns:
        return "—"
    valid_ts = [
        str(v).strip()
        for v in routing_df["Last Updated"].tolist()
        if str(v).strip() not in ("", "—", "nan", "None")
    ]
    if not valid_ts:
        return "—"
    def _parse_ist(s):
        try:
            return datetime.strptime(s.replace(" IST", ""), "%d-%b-%Y %I:%M:%S %p")
        except Exception:
            return datetime.min
    return max(valid_ts, key=_parse_ist)


def build_routing_dashboard_whatsapp_message(kpis, summary_df, generated_ts, last_db_updated="—"):
    """Builds a WhatsApp-formatted message containing ONLY the Routing Summary Dashboard data."""
    lines = [
        "*INDIA POST — International Mail Routing Summary Dashboard*",
        f"*Total:* {kpis['total']} | *Direct/Ramp:* {kpis['direct']} | *Transit:* {kpis['transit']} | *Suspended:* {kpis['suspended']}",
        f"*Via Mumbai (BOM):* {kpis['via_bom']} | *Via Delhi (DEL):* {kpis['via_del']} | *Via Bangalore (BLR):* {kpis['via_blr']}",
        "----------------------------------------",
    ]
    for _, row in summary_df.iterrows():
        cat = str(row["Routing Category / Pathway Classification"]).strip()
        cnt = row["Number of Destinations"]
        lines.append(f"• *{cat}*: {cnt}")
    lines.extend([
        "----------------------------------------",
        f"_Routing DB Last Updated: {last_db_updated}_",
        f"_Report Generated on: {generated_ts}_",
        "_International Business Centre, O/o The Director, Foreign Post, Chennai 600001_",
    ])
    return "\n".join(lines)


def build_routing_plan_whatsapp_message(kpis, full_routing_df, generated_ts, last_db_updated="—"):
    """Builds a WhatsApp-formatted message containing the Routing Plan / Schedule across configured destinations."""
    lines = [
        "*INDIA POST — Complete International Mail Routing Plan*",
        f"*Total:* {kpis['total']} | *Direct/Ramp:* {kpis['direct']} | *Transit:* {kpis['transit']} | *Suspended:* {kpis['suspended']}",
        f"*Via Mumbai (BOM):* {kpis['via_bom']} | *Via Delhi (DEL):* {kpis['via_del']} | *Via Bangalore (BLR):* {kpis['via_blr']}",
        f"_Routing DB Last Updated: {last_db_updated}_",
        "----------------------------------------",
    ]
    for _, r in full_routing_df.iterrows():
        dest = str(r["Destination"]).strip()
        ctype = str(r["Connectivity Type"]).strip()
        rclass = str(r["Routing Classification"]).strip()
        l1 = str(r["LEG 1 Airline & Sector"]).strip()
        l2 = str(r["LEG 2 Airline & Sector"]).strip()
        tc = str(r["Transit Country"]).strip()
        tt = str(r["Transit Type"]).strip()
        st_type = str(r["Suspension Type"]).strip()

        if ctype == "Suspended":
            lines.append(f"• *{dest}*: SUSPENDED ({st_type})")
        elif ctype == "Direct":
            sec = l1 if l1 and l1 != "—" else rclass
            if l2 and l2 != "—":
                sec = f"{sec} → {l2}"
            lines.append(f"• *{dest}*: {rclass} [{sec}]")
        else:
            hub = f" via {tc} ({tt})" if tc and tc != "—" else ""
            sec = f" | {l1}" if l1 and l1 != "—" else ""
            if l2 and l2 != "—":
                sec += f" → {l2}"
            lines.append(f"• *{dest}*: {rclass}{hub}{sec}")

    lines.extend([
        "----------------------------------------",
        f"_Report Generated on: {generated_ts}_",
        "_International Business Centre, O/o The Director, Foreign Post, Chennai 600001_",
    ])
    return "\n".join(lines)


def _df_to_clean_html_table(df_in):
    """Converts a DataFrame into an India Post crimson-and-gold styled HTML table for dedicated clean printing."""
    ths = "".join(f"<th>{c}</th>" for c in df_in.columns)
    trs = []
    for idx, row in enumerate(df_in.itertuples(index=False)):
        bg = "#FFFFFF" if idx % 2 == 0 else "#FFFDF5"
        tds = "".join(f"<td>{val if str(val).strip() else '—'}</td>" for val in row)
        trs.append(f"<tr style='background:{bg};'>{tds}</tr>")
    return f"<table><thead><tr>{ths}</tr></thead><tbody>{''.join(trs)}</tbody></table>"


def render_dedicated_print_button(
    button_label,
    report_title,
    subtitle_line,
    tables_html_list,
    generated_ts,
    btn_id,
    bg_color="#CE2029",
):
    """
    Renders a button that opens a dedicated, clean print window containing ONLY the chosen report
    (either Dashboard Only OR Complete Routing Plan) without clutter from the rest of the Streamlit UI.
    """
    tables_joined = "<br/>".join(tables_html_list)
    full_doc_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8"/>
        <title>{report_title}</title>
        <style>
            @page {{ size: A4 landscape; margin: 12mm; }}
            body {{ font-family: Arial, Helvetica, sans-serif; color: #1F1F1F; margin: 0; padding: 12px; }}
            .banner {{
                background: #CE2029; color: #FFFFFF; padding: 10px 16px;
                border-bottom: 4px solid #FFCC00; border-radius: 6px; margin-bottom: 8px;
                -webkit-print-color-adjust: exact; print-color-adjust: exact;
            }}
            .banner h1 {{ margin: 0; font-size: 16px; }}
            .sub {{
                background: #FFFDF0; border: 1px solid #FFCC00; color: #5C4500;
                padding: 6px 12px; font-size: 11px; font-weight: bold; margin-bottom: 12px;
                -webkit-print-color-adjust: exact; print-color-adjust: exact;
            }}
            h2 {{ color: #9E141B; font-size: 13px; border-left: 4px solid #FFCC00; padding-left: 8px; margin: 10px 0 6px 0; }}
            table {{ width: 100%; border-collapse: collapse; font-size: 10.5px; margin-bottom: 12px; }}
            th {{
                background: #CE2029; color: #FFFFFF; font-weight: bold; padding: 6px 7px;
                border: 1px solid #B51921; text-align: left;
                -webkit-print-color-adjust: exact; print-color-adjust: exact;
            }}
            td {{ padding: 5px 7px; border: 1px solid #D9C9A3; vertical-align: top; }}
            .footer {{
                margin-top: 14px; padding-top: 8px; border-top: 2px solid #FFCC00;
                text-align: center; color: #8B0000; font-size: 10.5px; font-weight: bold;
            }}
        </style>
    </head>
    <body>
        <div class="banner"><h1>📮 INDIA POST — {report_title}</h1></div>
        <div class="sub">{subtitle_line} &nbsp;|&nbsp; Report Generated on: {generated_ts}</div>
        {tables_joined}
        <div class="footer">International Business Centre, O/o The Director, Foreign Post, Chennai 600001 &nbsp;|&nbsp; Report Generated on: {generated_ts}</div>
    </body>
    </html>
    """
    b64_html = base64.b64encode(full_doc_html.encode("utf-8")).decode("ascii")

    widget_html = f"""
    <div style="font-family: sans-serif; margin-top: 2px;">
        <button id="{btn_id}" style="
            width: 100%; padding: 9px 12px; background-color: {bg_color}; color: #FFFFFF;
            border: 2px solid #FFCC00; border-radius: 6px; font-weight: 700; font-size: 13.5px;
            cursor: pointer; display: flex; align-items: center; justify-content: center; gap: 6px;
        ">
            {button_label}
        </button>
    </div>
    <script>
        document.getElementById("{btn_id}").addEventListener("click", () => {{
            const rawHtml = decodeURIComponent(escape(atob("{b64_html}")));
            const printWin = window.open("", "_blank", "width=1100,height=780");
            if (printWin) {{
                printWin.document.open();
                printWin.document.write(rawHtml);
                printWin.document.close();
                printWin.focus();
                setTimeout(() => {{ printWin.print(); }}, 300);
            }} else {{
                window.parent.print();
            }}
        }});
    </script>
    """
    components.html(widget_html, height=48)


def render_routing_print_and_share_controls(kpis, summary_df, full_routing_df, leg_master_df, generated_ts, prefix):
    """
    Renders TWO SEPARATE Print & Share sections:
      1. Routing Summary Dashboard Only (prints/shares ONLY the dashboard summary metrics & breakdown table)
      2. Complete Routing Plan / Schedule (prints/shares the ENTIRE destination-wise routing schedule)
    """
    st.markdown("#### 🖨️ Print & 💬 Share Options (Dashboard Only vs. Entire Routing Plan)")
    wa_num_col, _ = st.columns([1.6, 2.4])
    with wa_num_col:
        wa_mobile = st.text_input(
            "Recipient WhatsApp Mobile (Optional, 10 digits)",
            placeholder="e.g., 9840012345",
            max_chars=12,
            key=f"{prefix}_wa_mobile",
        )
    digits = "".join(ch for ch in wa_mobile if ch.isdigit())
    wa_base = f"https://wa.me/91{digits}" if len(digits) == 10 else (f"https://wa.me/{digits}" if len(digits) > 10 else "https://wa.me/")

    last_db_updated = get_latest_routing_db_timestamp(full_routing_df)

    # Prepare WhatsApp URLs for Option A (Dashboard Only) and Option B (Entire Routing Plan)
    dash_wa_msg = build_routing_dashboard_whatsapp_message(kpis, summary_df, generated_ts, last_db_updated=last_db_updated)
    dash_wa_url = f"{wa_base}?text={urllib.parse.quote(dash_wa_msg)}"

    plan_wa_msg = build_routing_plan_whatsapp_message(kpis, full_routing_df, generated_ts, last_db_updated=last_db_updated)
    plan_wa_url = f"{wa_base}?text={urllib.parse.quote(plan_wa_msg)}"

    # Build clean HTML tables for dedicated printing
    dash_table_html = (
        f"<h2>Routing Summary Dashboard (Total: {kpis['total']} | Direct/Ramp: {kpis['direct']} | Transit: {kpis['transit']} | Suspended: {kpis['suspended']} | "
        f"Via BOM: {kpis['via_bom']} | Via DEL: {kpis['via_del']} | Via BLR: {kpis['via_blr']})</h2>"
        + _df_to_clean_html_table(summary_df)
    )
    full_plan_table_html = (
        f"<h2>Complete Destination-Wise Airline Routing Schedule ({len(full_routing_df)} Destinations — Last DB Update: {last_db_updated})</h2>"
        + _df_to_clean_html_table(full_routing_df)
    )

    c_dash, c_plan = st.columns(2)
    with c_dash:
        st.markdown(
            '<div style="background:#FFFDF2;border:1.5px solid #FFCC00;border-left:5px solid #CE2029;padding:10px 14px;border-radius:8px;margin-bottom:8px;">'
            '<div style="font-weight:800;color:#CE2029;font-size:0.95rem;">1️⃣ Routing Summary Dashboard Only</div>'
            '<div style="font-size:0.82rem;color:#5C4500;">Prints or shares <b>only</b> the Routing Summary Dashboard counts & pathway breakdown.</div>'
            '</div>',
            unsafe_allow_html=True,
        )
        d_b1, d_b2 = st.columns(2)
        with d_b1:
            render_dedicated_print_button(
                button_label="🖨️ Print Dashboard Only",
                report_title="International Mail Routing Summary Dashboard",
                subtitle_line=f"Total: {kpis['total']} | Direct/Ramp: {kpis['direct']} | Transit: {kpis['transit']} | Suspended: {kpis['suspended']} | Via BOM: {kpis['via_bom']} | Via DEL: {kpis['via_del']} | Via BLR: {kpis['via_blr']} | Last DB Update: {last_db_updated}",
                tables_html_list=[dash_table_html],
                generated_ts=generated_ts,
                btn_id=f"{prefix}_print_dash_only_btn",
                bg_color="#CE2029",
            )
        with d_b2:
            st.write("")
            st.link_button(
                "💬 Share Dashboard (WhatsApp)",
                url=dash_wa_url,
                use_container_width=True,
            )

    with c_plan:
        st.markdown(
            '<div style="background:#FFFDF2;border:1.5px solid #FFCC00;border-left:5px solid #9E141B;padding:10px 14px;border-radius:8px;margin-bottom:8px;">'
            '<div style="font-weight:800;color:#9E141B;font-size:0.95rem;">2️⃣ Complete Routing Plan / Schedule</div>'
            '<div style="font-size:0.82rem;color:#5C4500;">Prints or shares the <b>entire</b> destination-wise airline routing schedule (all destinations).</div>'
            '</div>',
            unsafe_allow_html=True,
        )
        p_b1, p_b2 = st.columns(2)
        with p_b1:
            render_dedicated_print_button(
                button_label="🖨️ Print Entire Routing Plan",
                report_title="Complete International Mail Routing Schedule (All Destinations)",
                subtitle_line=f"Origin Hub: Foreign Post Office, Chennai (MAA) | Total Destinations: {kpis['total']} | Last DB Update: {last_db_updated}",
                tables_html_list=[dash_table_html, full_plan_table_html],
                generated_ts=generated_ts,
                btn_id=f"{prefix}_print_full_plan_btn",
                bg_color="#9E141B",
            )
        with p_b2:
            st.write("")
            st.link_button(
                "💬 Share Routing Plan (WhatsApp)",
                url=plan_wa_url,
                use_container_width=True,
            )


def build_routing_summary_dashboard(routing_df):
    """Computes live routing KPI counts, the Routing Summary Dashboard DataFrame, and per-Transit-Country breakdown."""
    total_dest = len(routing_df)
    direct_df = routing_df[routing_df["Connectivity Type"] == "Direct"]
    transit_df = routing_df[routing_df["Connectivity Type"] == "Transit via Other Country"]
    suspended_df = routing_df[routing_df["Connectivity Type"] == "Suspended"]

    direct_maa_count = len(direct_df[direct_df["Direct / Ramp Option"] == "Direct from Chennai (MAA)"])
    ramp_bom_count = len(direct_df[direct_df["Direct / Ramp Option"] == "Ramp Transfer via Mumbai (BOM)"])
    ramp_del_count = len(direct_df[direct_df["Direct / Ramp Option"] == "Ramp Transfer via Delhi (DEL)"])
    ramp_blr_count = len(direct_df[direct_df["Direct / Ramp Option"] == "Ramp Transfer via Bangalore (BLR)"])

    via_bom_transit_count = len(transit_df[transit_df["Routing Classification"].str.contains(r"Mumbai \(BOM\)", na=False)])
    via_del_transit_count = len(transit_df[transit_df["Routing Classification"].str.contains(r"Delhi \(DEL\)", na=False)])
    via_blr_transit_count = len(transit_df[transit_df["Routing Classification"].str.contains(r"Bangalore \(BLR\)", na=False)])
    via_foreign_count = len(transit_df[transit_df["Routing Classification"].str.contains("Foreign", na=False)])

    # Combined gateway totals (Ramp Transfer + Multi-Leg Transit via BOM / DEL / BLR) for dashboard cards
    total_via_bom = ramp_bom_count + via_bom_transit_count
    total_via_del = ramp_del_count + via_del_transit_count
    total_via_blr = ramp_blr_count + via_blr_transit_count

    closed_transit_count = len(transit_df[transit_df["Transit Type"] == "Closed Transit"])
    open_transit_count = len(transit_df[transit_df["Transit Type"] == "Open Transit"])
    temp_susp_count = len(suspended_df[suspended_df["Suspension Type"] == "Temporary Suspension"])
    no_svc_susp_count = len(suspended_df[suspended_df["Suspension Type"] == "No Service Available"])

    # Compute per-Transit-Country counts (normalized whitespace & case-safe grouping)
    valid_tc_df = transit_df[
        transit_df["Transit Country"].notna()
        & (~transit_df["Transit Country"].astype(str).str.strip().isin(["", "—", "nan", "None"]))
    ].copy()

    tc_breakdown_rows = []
    if not valid_tc_df.empty:
        valid_tc_df["_tc_clean"] = valid_tc_df["Transit Country"].astype(str).str.strip()
        valid_tc_df["_tt_clean"] = valid_tc_df["Transit Type"].astype(str).str.strip()
        valid_tc_df["_tc_key"] = valid_tc_df["_tc_clean"].str.upper()
        for _, grp in valid_tc_df.groupby("_tc_key", sort=False):
            tc_label = grp["_tc_clean"].mode().iloc[0] if not grp["_tc_clean"].mode().empty else grp["_tc_clean"].iloc[0]
            c_cnt = int((grp["_tt_clean"] == "Closed Transit").sum())
            o_cnt = int((grp["_tt_clean"] == "Open Transit").sum())
            dests_list = sorted(grp["Destination"].astype(str).str.strip().unique().tolist())
            preview = ", ".join(dests_list[:6]) + (f" (+{len(dests_list) - 6} more)" if len(dests_list) > 6 else "")
            tc_breakdown_rows.append({
                "Transit Country (Hub)": tc_label,
                "Number of Destinations": len(grp),
                "Closed Transit": c_cnt,
                "Open Transit": o_cnt,
                "Destinations Routed via Hub": preview,
            })
        tc_breakdown_rows.sort(key=lambda x: (-x["Number of Destinations"], x["Transit Country (Hub)"]))

    tc_counts_df = pd.DataFrame(
        tc_breakdown_rows,
        columns=["Transit Country (Hub)", "Number of Destinations", "Closed Transit", "Open Transit", "Destinations Routed via Hub"],
    )

    summary_rows = [
        {
            "Routing Category / Pathway Classification": "Direct from Chennai (MAA)",
            "Number of Destinations": direct_maa_count,
            "Operational Description": "Direct international uplift ex-Chennai Airport (MAA)",
        },
        {
            "Routing Category / Pathway Classification": "Ramp Transfer via Mumbai (BOM)",
            "Number of Destinations": ramp_bom_count,
            "Operational Description": "Direct airline-to-airline ramp transfer at Mumbai Gateway (BOM)",
        },
        {
            "Routing Category / Pathway Classification": "Ramp Transfer via Delhi (DEL)",
            "Number of Destinations": ramp_del_count,
            "Operational Description": "Direct airline-to-airline ramp transfer at Delhi Gateway (DEL)",
        },
        {
            "Routing Category / Pathway Classification": "Ramp Transfer via Bangalore (BLR)",
            "Number of Destinations": ramp_blr_count,
            "Operational Description": "Direct airline-to-airline ramp transfer at Bangalore Gateway (BLR)",
        },
        {
            "Routing Category / Pathway Classification": "Total Direct & Ramp Transfer Destinations",
            "Number of Destinations": len(direct_df),
            "Operational Description": "Combined Direct from Chennai + Ramp Transfer via Mumbai / Delhi / Bangalore",
        },
        {
            "Routing Category / Pathway Classification": "Transit via Other Country — Via Mumbai (BOM)",
            "Number of Destinations": via_bom_transit_count,
            "Operational Description": "Routed via Mumbai (BOM) hub based on LEG 1 / LEG 2 sector mapping",
        },
        {
            "Routing Category / Pathway Classification": "Transit via Other Country — Via Delhi (DEL)",
            "Number of Destinations": via_del_transit_count,
            "Operational Description": "Routed via Delhi (DEL) hub based on LEG 1 / LEG 2 sector mapping",
        },
        {
            "Routing Category / Pathway Classification": "Transit via Other Country — Via Bangalore (BLR)",
            "Number of Destinations": via_blr_transit_count,
            "Operational Description": "Routed via Bangalore (BLR) hub based on LEG 1 / LEG 2 sector mapping",
        },
        {
            "Routing Category / Pathway Classification": "Transit via Other Country — Via Foreign Transit Country (Closed / Open)",
            "Number of Destinations": via_foreign_count,
            "Operational Description": f"Intermediate foreign country hub (Closed Transit: {closed_transit_count} | Open Transit: {open_transit_count})",
        },
    ]

    # Append individual Transit Country rows directly in the dashboard breakdown as well
    for tc_r in tc_breakdown_rows:
        summary_rows.append({
            "Routing Category / Pathway Classification": f"   ↳ Transit Hub Country: {tc_r['Transit Country (Hub)']}",
            "Number of Destinations": tc_r["Number of Destinations"],
            "Operational Description": f"Closed Transit: {tc_r['Closed Transit']} | Open Transit: {tc_r['Open Transit']} ({tc_r['Destinations Routed via Hub']})",
        })

    summary_rows.extend([
        {
            "Routing Category / Pathway Classification": "Total Transit via Other Country Destinations",
            "Number of Destinations": len(transit_df),
            "Operational Description": "All multi-leg destinations routed via BOM, DEL, or foreign transit hub",
        },
        {
            "Routing Category / Pathway Classification": "Suspended Routes — Temporary Suspension",
            "Number of Destinations": temp_susp_count,
            "Operational Description": "Route temporarily suspended due to airline/airspace/operational disruption",
        },
        {
            "Routing Category / Pathway Classification": "Suspended Routes — No Service Available",
            "Number of Destinations": no_svc_susp_count,
            "Operational Description": "No international mail routing / airlift service currently available",
        },
        {
            "Routing Category / Pathway Classification": "Total Suspended Routes",
            "Number of Destinations": len(suspended_df),
            "Operational Description": "Combined Suspended routes (Temporary Suspension + No Service Available)",
        },
    ])

    kpis = {
        "total": total_dest,
        "direct": len(direct_df),
        "transit": len(transit_df),
        "suspended": len(suspended_df),
        "via_bom": total_via_bom,
        "via_del": total_via_del,
        "via_blr": total_via_blr,
    }
    return kpis, pd.DataFrame(summary_rows), tc_counts_df


def render_transit_country_report_section(routing_df, prefix):
    """
    Renders an interactive Transit Country Report generator where the user selects any Transit Country
    (e.g., France, Singapore, UAE, Germany) and views/prints/exports/shares the list of destinations routed via that hub.
    """
    st.markdown("#### 🌍 Transit Country-Wise Destination Report")
    transit_only = routing_df[
        (routing_df["Connectivity Type"] == "Transit via Other Country")
        & routing_df["Transit Country"].notna()
        & (~routing_df["Transit Country"].astype(str).str.strip().isin(["", "—", "nan", "None"]))
    ].copy()

    transit_only = transit_only.copy()
    transit_only["_tc_clean"] = transit_only["Transit Country"].astype(str).str.strip()
    transit_only["_tt_clean"] = transit_only["Transit Type"].astype(str).str.strip()
    configured_hubs = sorted(transit_only["_tc_clean"].unique().tolist())
    if not configured_hubs:
        st.info("No destinations are currently configured with an intermediate Transit Country.")
        return

    tc_col1, tc_col2, tc_col3 = st.columns([1.8, 1.2, 1.2])
    with tc_col1:
        sel_tc_report = st.selectbox(
            "Select Transit Country to View Routed Destinations",
            configured_hubs,
            key=f"{prefix}_sel_tc_report",
        )

    matched_dests_df = transit_only[transit_only["_tc_clean"].str.upper() == str(sel_tc_report).strip().upper()].sort_values("Destination").reset_index(drop=True)
    closed_cnt = int((matched_dests_df["_tt_clean"] == "Closed Transit").sum())
    open_cnt = int((matched_dests_df["_tt_clean"] == "Open Transit").sum())

    with tc_col2:
        st.metric(f"Destinations via {sel_tc_report}", f"{len(matched_dests_df)}")
    with tc_col3:
        st.metric("Closed / Open Transit", f"{closed_cnt} / {open_cnt}")

    report_cols = [
        "Destination",
        "Transit Country",
        "Transit Type",
        "Routing Classification",
        "LEG 1 Airline & Sector",
        "LEG 2 Airline & Sector",
        "Remarks",
        "Last Updated",
    ]
    report_view_df = matched_dests_df[report_cols].copy()
    st.dataframe(report_view_df, use_container_width=True, hide_index=True)

    # Export, Print & WhatsApp Share for the selected Transit Country Report
    ts_tc = get_ist_timestamp()
    safe_tc = sel_tc_report.replace(" ", "_")
    tc_csv_bytes = report_view_df.to_csv(index=False).encode("utf-8-sig")

    # Build Excel for Transit Country Report
    tc_xlsx_buf = io.BytesIO()
    with pd.ExcelWriter(tc_xlsx_buf, engine="openpyxl") as writer:
        report_view_df.to_excel(writer, index=False, sheet_name=f"Via_{safe_tc[:24]}")
    tc_xlsx_buf.seek(0)

    tc_wa_lines = [
        f"*INDIA POST — Destinations Routed via Transit Country: {sel_tc_report}*",
        f"*Total Destinations:* {len(report_view_df)} (Closed Transit: {closed_cnt} | Open Transit: {open_cnt})",
        "----------------------------------------",
    ]
    for _, r in report_view_df.iterrows():
        l1 = r["LEG 1 Airline & Sector"] if str(r["LEG 1 Airline & Sector"]).strip() not in ("", "—") else ""
        l2 = r["LEG 2 Airline & Sector"] if str(r["LEG 2 Airline & Sector"]).strip() not in ("", "—") else ""
        sec = f" | {l1}" if l1 else ""
        if l2:
            sec += f" → {l2}"
        tc_wa_lines.append(f"• *{r['Destination']}* ({r['Transit Type']}){sec}")
    tc_wa_lines.extend([
        "----------------------------------------",
        f"_Generated on: {ts_tc}_",
        "_International Business Centre, O/o The Director, Foreign Post, Chennai 600001_",
    ])
    tc_wa_url = f"https://wa.me/?text={urllib.parse.quote(chr(10).join(tc_wa_lines))}"

    e1, e2, e3, e4 = st.columns(4)
    with e1:
        st.download_button(
            label=f"📥 Excel (Via {sel_tc_report})",
            data=tc_xlsx_buf.getvalue(),
            file_name=f"India_Post_Destinations_Via_{safe_tc}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"{prefix}_tc_xlsx_{safe_tc}",
        )
    with e2:
        st.download_button(
            label=f"📊 CSV (Via {sel_tc_report})",
            data=tc_csv_bytes,
            file_name=f"India_Post_Destinations_Via_{safe_tc}.csv",
            mime="text/csv",
            use_container_width=True,
            key=f"{prefix}_tc_csv_{safe_tc}",
        )
    with e3:
        st.link_button(
            label="💬 Share on WhatsApp",
            url=tc_wa_url,
            use_container_width=True,
        )
    with e4:
        tc_html_tbl = (
            f"<h2>Destinations Routed via Transit Country: {sel_tc_report} (Total: {len(report_view_df)} | Closed: {closed_cnt} | Open: {open_cnt})</h2>"
            + _df_to_clean_html_table(report_view_df)
        )
        render_dedicated_print_button(
            button_label="🖨️ Print Transit Report",
            report_title=f"Destinations Routed via {sel_tc_report}",
            subtitle_line=f"Transit Hub Country: {sel_tc_report} | Total Destinations: {len(report_view_df)} | Closed: {closed_cnt} | Open: {open_cnt}",
            tables_html_list=[tc_html_tbl],
            generated_ts=ts_tc,
            btn_id=f"{prefix}_print_tc_{safe_tc}",
            bg_color="#CE2029",
        )


def generate_routing_template_excel(routing_df, leg_master_df, country_list):
    """Generates a pre-populated Excel template (.xlsx) with dropdown validations for Routing Configuration and LEG 1/LEG 2 Master."""
    from openpyxl.worksheet.datavalidation import DataValidation

    buf = io.BytesIO()
    wb = openpyxl.Workbook()

    # Sheet 1: Routing_Configuration
    ws = wb.active
    ws.title = "Routing_Configuration"

    red_fill = PatternFill(start_color="CE2029", end_color="CE2029", fill_type="solid")
    gold_fill = PatternFill(start_color="FFCC00", end_color="FFCC00", fill_type="solid")
    cream_fill = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    lock_fill = PatternFill(start_color="F2EFE9", end_color="F2EFE9", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True, size=10)
    maroon_font = Font(color="8B0000", bold=True, size=10)
    thin = Side(style="thin", color="D9C9A3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    cols = [
        "Destination",
        "Connectivity Type",
        "Direct / Ramp Option",
        "Transit Country",
        "Transit Type",
        "Suspension Type",
        "LEG 1 Airline & Sector",
        "LEG 2 Airline & Sector",
        "Remarks",
    ]
    end_col_letter = openpyxl.utils.get_column_letter(len(cols))

    ws.merge_cells(f"A1:{end_col_letter}1")
    ws["A1"] = "INDIA POST — Destination Airline Routing Configuration Template"
    ws["A1"].fill = red_fill
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=12)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells(f"A2:{end_col_letter}2")
    ws["A2"] = "Instructions: Edit Connectivity Type, Direct/Ramp Option, Transit Country/Type, Suspension Type, LEG 1, LEG 2 & Remarks. Do not rename Destination."
    ws["A2"].fill = gold_fill
    ws["A2"].font = maroon_font
    ws.row_dimensions[2].height = 20

    hdr_r = 4
    for c_idx, c_name in enumerate(cols, start=1):
        cell = ws.cell(hdr_r, c_idx, c_name)
        cell.fill = red_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    export_df = routing_df[cols].copy()
    # Set default Connectivity Type to "Direct" (and "Direct from Chennai (MAA)") for unconfigured rows in the bulk Excel template
    for r_i in range(len(export_df)):
        cur_conn = str(export_df.at[r_i, "Connectivity Type"]).strip()
        cur_tc = str(export_df.at[r_i, "Transit Country"]).strip()
        cur_l1 = str(export_df.at[r_i, "LEG 1 Airline & Sector"]).strip()
        cur_l2 = str(export_df.at[r_i, "LEG 2 Airline & Sector"]).strip()
        is_unconfigured_transit = (
            cur_conn == "Transit via Other Country"
            and cur_tc in ("", "—", "nan")
            and cur_l1 in ("", "—", "nan")
            and cur_l2 in ("", "—", "nan")
        )
        if is_unconfigured_transit:
            export_df.at[r_i, "Connectivity Type"] = "Direct"
            export_df.at[r_i, "Direct / Ramp Option"] = "Direct from Chennai (MAA)"
            export_df.at[r_i, "Transit Country"] = "—"
            export_df.at[r_i, "Transit Type"] = "—"
            export_df.at[r_i, "Suspension Type"] = "—"
    for idx_zero, row in enumerate(export_df.itertuples(index=False)):
        r_idx = hdr_r + 1 + idx_zero
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, str(val) if pd.notna(val) else "")
            cell.border = border
            if c_idx == 1:
                cell.fill = lock_fill
                cell.font = Font(bold=True, color="1F1F1F", size=10)
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                if r_idx % 2 == 1:
                    cell.fill = cream_fill
                cell.alignment = Alignment(horizontal="left" if c_idx in (4, 7, 8, 9) else "center", vertical="center")

    max_data_r = hdr_r + len(export_df)

    # Sheet 2: LEG_Master_Template
    ws_leg = wb.create_sheet(title="LEG_Master_Template")
    leg_cols = ["Leg Type", "Route Code", "Airline Name", "Flight No.", "Origin Hub", "Transit / Gateway Hub", "Sector Label"]
    l_end = openpyxl.utils.get_column_letter(len(leg_cols))
    ws_leg.merge_cells(f"A1:{l_end}1")
    ws_leg["A1"] = "INDIA POST — LEG 1 & LEG 2 Airline Sector Master Template (Optional Bulk Update)"
    ws_leg["A1"].fill = red_fill
    ws_leg["A1"].font = Font(color="FFFFFF", bold=True, size=12)
    ws_leg.row_dimensions[1].height = 24

    for c_idx, c_name in enumerate(leg_cols, start=1):
        c = ws_leg.cell(3, c_idx, c_name)
        c.fill = red_fill
        c.font = white_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx_zero, row in enumerate(leg_master_df[leg_cols].itertuples(index=False)):
        r_idx = 4 + idx_zero
        for c_idx, val in enumerate(row, start=1):
            c = ws_leg.cell(r_idx, c_idx, str(val) if pd.notna(val) else "")
            c.border = border
            if r_idx % 2 == 1:
                c.fill = cream_fill

    # Sheet 3: Transit_Country_Master (Master list driving the Transit Country dropdown)
    ws_tc = wb.create_sheet(title="Transit_Country_Master")
    tc_cols = ["Transit Country Code", "Transit Country Name", "Hub Region / Gateway", "Default Transit Mode", "Remarks"]
    tc_end = openpyxl.utils.get_column_letter(len(tc_cols))
    ws_tc.merge_cells(f"A1:{tc_end}1")
    ws_tc["A1"] = "INDIA POST — Transit Country Master (Drives Transit Country Dropdown)"
    ws_tc["A1"].fill = red_fill
    ws_tc["A1"].font = Font(color="FFFFFF", bold=True, size=12)
    ws_tc.row_dimensions[1].height = 24

    ws_tc.merge_cells(f"A2:{tc_end}2")
    ws_tc["A2"] = "Add, edit, or remove Transit Countries in Column B (Transit Country Name). The Transit Country dropdown on Routing_Configuration reads directly from this master."
    ws_tc["A2"].fill = gold_fill
    ws_tc["A2"].font = maroon_font
    ws_tc.row_dimensions[2].height = 20

    for c_idx, c_name in enumerate(tc_cols, start=1):
        c = ws_tc.cell(3, c_idx, c_name)
        c.fill = red_fill
        c.font = white_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    existing_tc_vals = []
    if "Transit Country" in routing_df.columns:
        for v_tc in routing_df["Transit Country"].dropna().tolist():
            s_tc = str(v_tc).strip()
            if s_tc and s_tc != "—" and s_tc not in existing_tc_vals:
                existing_tc_vals.append(s_tc)

    tc_master_rows = [("NONE", "—", "No Transit", "—", "No intermediate transit country")]
    seen_tc_upper = {"—"}
    for idx_c, c_name in enumerate(existing_tc_vals + list(country_list), start=1):
        c_str = str(c_name).strip()
        if not c_str or c_str.upper() in seen_tc_upper:
            continue
        seen_tc_upper.add(c_str.upper())
        code_str = "".join(ch for ch in c_str.upper() if ch.isalpha())[:3].ljust(3, "X")
        tc_master_rows.append((f"{code_str}-{idx_c:02d}", c_str, "International Hub", "Closed Transit", ""))

    for idx_zero, tc_r in enumerate(tc_master_rows):
        r_idx = 4 + idx_zero
        for c_idx, val in enumerate(tc_r, start=1):
            c = ws_tc.cell(r_idx, c_idx, val)
            c.border = border
            if r_idx % 2 == 1:
                c.fill = cream_fill

    max_tc_row = 3 + len(tc_master_rows)

    # Sheet 4: Reference_Lists (for Excel dropdown validations)
    ws_ref = wb.create_sheet(title="Reference_Lists")
    ws_ref["A1"] = "Connectivity_Types"
    ws_ref["B1"] = "Direct_Ramp_Options"
    ws_ref["C1"] = "Transit_Types"
    ws_ref["D1"] = "Suspension_Types"
    ws_ref["E1"] = "Countries"
    ws_ref["F1"] = "Leg_Types"
    ws_ref["G1"] = "LEG1_Sectors"
    ws_ref["H1"] = "LEG2_Sectors"

    conn_opts = ["Direct", "Transit via Other Country", "Suspended"]
    dir_opts = ["Direct from Chennai (MAA)", "Ramp Transfer via Mumbai (BOM)", "Ramp Transfer via Delhi (DEL)", "Ramp Transfer via Bangalore (BLR)", "—"]
    tr_opts = ["Closed Transit", "Open Transit", "—"]
    su_opts = ["Temporary Suspension", "No Service Available", "—"]
    c_opts = ["—"] + list(country_list)
    lt_opts = ["LEG 1", "LEG 2"]

    for i, v in enumerate(conn_opts, start=2):
        ws_ref.cell(i, 1, v)
    for i, v in enumerate(dir_opts, start=2):
        ws_ref.cell(i, 2, v)
    for i, v in enumerate(tr_opts, start=2):
        ws_ref.cell(i, 3, v)
    for i, v in enumerate(su_opts, start=2):
        ws_ref.cell(i, 4, v)
    for i, v in enumerate(c_opts, start=2):
        ws_ref.cell(i, 5, v)
    for i, v in enumerate(lt_opts, start=2):
        ws_ref.cell(i, 6, v)

    leg1_opts = ["—"] + sorted(
        {str(v).strip() for v in leg_master_df[leg_master_df["Leg Type"] == "LEG 1"]["Sector Label"].dropna().tolist() if str(v).strip()}
    )
    leg2_opts = ["—"] + sorted(
        {str(v).strip() for v in leg_master_df[leg_master_df["Leg Type"] == "LEG 2"]["Sector Label"].dropna().tolist() if str(v).strip()}
    )
    for i, v in enumerate(leg1_opts, start=2):
        ws_ref.cell(i, 7, v)
    for i, v in enumerate(leg2_opts, start=2):
        ws_ref.cell(i, 8, v)

    ws_ref.sheet_state = "hidden"

    # Apply Excel DataValidations to Routing_Configuration
    dv_conn = DataValidation(type="list", formula1="=Reference_Lists!$A$2:$A$4", allow_blank=False)
    dv_dir = DataValidation(type="list", formula1="=Reference_Lists!$B$2:$B$6", allow_blank=True)
    dv_tr_cntry = DataValidation(type="list", formula1=f"=Transit_Country_Master!$B$4:$B${max_tc_row}", allow_blank=True)
    dv_tr_type = DataValidation(type="list", formula1="=Reference_Lists!$C$2:$C$4", allow_blank=True)
    dv_susp = DataValidation(type="list", formula1="=Reference_Lists!$D$2:$D$4", allow_blank=True)
    dv_leg1 = DataValidation(type="list", formula1=f"=Reference_Lists!$G$2:$G${len(leg1_opts)+1}", allow_blank=True, errorStyle="information")
    dv_leg2 = DataValidation(type="list", formula1=f"=Reference_Lists!$H$2:$H${len(leg2_opts)+1}", allow_blank=True, errorStyle="information")

    ws.add_data_validation(dv_conn)
    ws.add_data_validation(dv_dir)
    ws.add_data_validation(dv_tr_cntry)
    ws.add_data_validation(dv_tr_type)
    ws.add_data_validation(dv_susp)
    ws.add_data_validation(dv_leg1)
    ws.add_data_validation(dv_leg2)

    dv_conn.add(f"B5:B{max_data_r}")
    dv_dir.add(f"C5:C{max_data_r}")
    dv_tr_cntry.add(f"D5:D{max_data_r}")
    dv_tr_type.add(f"E5:E{max_data_r}")
    dv_susp.add(f"F5:F{max_data_r}")
    dv_leg1.add(f"G5:G{max_data_r}")
    dv_leg2.add(f"H5:H{max_data_r}")

    dv_leg_type = DataValidation(type="list", formula1="=Reference_Lists!$F$2:$F$3", allow_blank=False)
    ws_leg.add_data_validation(dv_leg_type)
    dv_leg_type.add("A4:A200")

    for sheet_obj in (ws, ws_leg, ws_tc):
        for col in sheet_obj.columns:
            max_len = 0
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            for cell in col:
                if cell.row not in (1, 2) and cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            sheet_obj.column_dimensions[col_letter].width = max(16, min(max_len + 4, 36))

    ws.freeze_panes = "B5"
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def parse_and_apply_routing_upload(uploaded_file, current_routing_df, country_list):
    """Parses uploaded routing Excel template and updates matching destinations + optional LEG Master sheet."""
    xl = pd.ExcelFile(uploaded_file)
    sheet_name = "Routing_Configuration" if "Routing_Configuration" in xl.sheet_names else xl.sheet_names[0]

    # Detect header row dynamically (row index 3 in our template where 'Destination' appears)
    raw_preview = pd.read_excel(xl, sheet_name=sheet_name, header=None, nrows=10)
    header_row_idx = 0
    for r_i in range(len(raw_preview)):
        row_vals = [str(v).strip() for v in raw_preview.iloc[r_i].tolist()]
        if "Destination" in row_vals and "Connectivity Type" in row_vals:
            header_row_idx = r_i
            break

    df_up = pd.read_excel(xl, sheet_name=sheet_name, header=header_row_idx)
    required_cols = {"Destination", "Connectivity Type"}
    if not required_cols.issubset(set(df_up.columns)):
        raise ValueError("Uploaded Excel must contain 'Destination' and 'Connectivity Type' columns.")

    valid_countries_map = {c.strip().upper(): c for c in country_list}
    alias_map = {
        "USA": "United States of America",
        "UNITED STATES": "United States of America",
        "UK": "United Kingdom",
        "GREAT BRITAIN": "United Kingdom",
        "UAE": "United Arab Emirates",
        "SOUTH KOREA": "Korea (Rep.)",
        "RUSSIA": "Russian Federation",
    }
    for k_al, v_dest in alias_map.items():
        if v_dest in country_list and k_al not in valid_countries_map:
            valid_countries_map[k_al] = v_dest
    tc_master_map = dict(valid_countries_map)
    if "Transit_Country_Master" in xl.sheet_names:
        raw_tc_prev = pd.read_excel(xl, sheet_name="Transit_Country_Master", header=None, nrows=8)
        tc_hdr_idx = 0
        for r_i in range(len(raw_tc_prev)):
            r_vals = [str(v).strip() for v in raw_tc_prev.iloc[r_i].tolist()]
            if "Transit Country Name" in r_vals:
                tc_hdr_idx = r_i
                break
        df_tc_up = pd.read_excel(xl, sheet_name="Transit_Country_Master", header=tc_hdr_idx)
        if "Transit Country Name" in df_tc_up.columns:
            for t_val in df_tc_up["Transit Country Name"].dropna().tolist():
                t_clean = str(t_val).strip()
                if t_clean and t_clean != "—" and t_clean.lower() != "nan":
                    tc_master_map[t_clean.upper()] = t_clean
    updated_df = current_routing_df.copy()
    updated_count = 0
    changed_dests = []
    skipped_rows = []

    for _, row in df_up.iterrows():
        raw_dest = str(row.get("Destination", "") or "").strip()
        if not raw_dest or raw_dest.lower() == "nan":
            continue
        canonical_dest = valid_countries_map.get(raw_dest.upper())
        if not canonical_dest:
            skipped_rows.append(raw_dest)
            continue

        raw_ctype = str(row.get("Connectivity Type", "") or "").strip()
        raw_dmode = str(row.get("Direct / Ramp Option", row.get("Direct Mode", "")) or "").strip()
        raw_tc = str(row.get("Transit Country", "") or "").strip()
        raw_tt = str(row.get("Transit Type", "") or "").strip()
        raw_st = str(row.get("Suspension Type", "") or "").strip()
        if raw_dmode.lower() == "nan":
            raw_dmode = ""
        if raw_tc.lower() == "nan":
            raw_tc = ""
        if raw_tt.lower() == "nan":
            raw_tt = ""
        if raw_st.lower() == "nan":
            raw_st = ""

        if raw_ctype.lower().startswith("susp") or (raw_st in ["Temporary Suspension", "No Service Available"] and not raw_ctype.lower().startswith("direct")):
            ctype = "Suspended"
        elif raw_ctype.lower().startswith("direct") or (raw_dmode in DIRECT_MODE_OPTIONS and not raw_ctype.lower().startswith("susp")):
            ctype = "Direct"
        else:
            ctype = "Transit via Other Country"

        m = updated_df["Destination"] == canonical_dest
        updated_df.loc[m, "Connectivity Type"] = ctype
        raw_l1 = str(row.get("LEG 1 Airline & Sector", "") or "").strip()
        raw_l2 = str(row.get("LEG 2 Airline & Sector", "") or "").strip()
        raw_rem = str(row.get("Remarks", "") or "").strip()

        if raw_l1.lower() == "nan":
            raw_l1 = ""
        if raw_l2.lower() == "nan":
            raw_l2 = ""
        if raw_rem.lower() == "nan":
            raw_rem = ""

        if ctype == "Suspended":
            stype = raw_st if raw_st in ["Temporary Suspension", "No Service Available"] else "Temporary Suspension"
            updated_df.loc[m, "Direct / Ramp Option"] = "—"
            updated_df.loc[m, "Transit Country"] = "—"
            updated_df.loc[m, "Transit Type"] = "—"
            updated_df.loc[m, "Suspension Type"] = stype
            updated_df.loc[m, "LEG 1 Airline & Sector"] = "—"
            updated_df.loc[m, "LEG 2 Airline & Sector"] = "—"
        elif ctype == "Direct":
            if "Mumbai" in raw_dmode or "BOM" in raw_dmode:
                dmode = "Ramp Transfer via Mumbai (BOM)"
            elif "Delhi" in raw_dmode or "DEL" in raw_dmode:
                dmode = "Ramp Transfer via Delhi (DEL)"
            elif "Bangalore" in raw_dmode or "Bengaluru" in raw_dmode or "BLR" in raw_dmode:
                dmode = "Ramp Transfer via Bangalore (BLR)"
            else:
                dmode = "Direct from Chennai (MAA)"
            updated_df.loc[m, "Direct / Ramp Option"] = dmode
            updated_df.loc[m, "Transit Country"] = "—"
            updated_df.loc[m, "Transit Type"] = "—"
            updated_df.loc[m, "Suspension Type"] = "—"
            updated_df.loc[m, "LEG 1 Airline & Sector"] = "" if raw_l1 == "—" else raw_l1
            updated_df.loc[m, "LEG 2 Airline & Sector"] = ("" if raw_l2 == "—" else raw_l2) if "Ramp Transfer" in dmode else "—"
        else:
            tc_canonical = tc_master_map.get(raw_tc.upper()) or valid_countries_map.get(raw_tc.upper(), "—") if raw_tc and raw_tc != "—" else "—"
            ttype = raw_tt if raw_tt in ["Closed Transit", "Open Transit"] else "Closed Transit"
            updated_df.loc[m, "Direct / Ramp Option"] = "—"
            updated_df.loc[m, "Transit Country"] = tc_canonical
            updated_df.loc[m, "Transit Type"] = ttype
            updated_df.loc[m, "Suspension Type"] = "—"
            updated_df.loc[m, "LEG 1 Airline & Sector"] = "" if raw_l1 == "—" else raw_l1
            updated_df.loc[m, "LEG 2 Airline & Sector"] = "" if raw_l2 == "—" else raw_l2

        updated_df.loc[m, "Remarks"] = raw_rem
        old_row = current_routing_df.loc[m].iloc[0]
        new_row = updated_df.loc[m].iloc[0]
        if (
            str(old_row["Connectivity Type"]) != str(new_row["Connectivity Type"])
            or str(old_row["Direct / Ramp Option"]) != str(new_row["Direct / Ramp Option"])
            or str(old_row["Transit Country"]) != str(new_row["Transit Country"])
            or str(old_row["Transit Type"]) != str(new_row["Transit Type"])
            or str(old_row["Suspension Type"]) != str(new_row["Suspension Type"])
            or str(old_row["LEG 1 Airline & Sector"]) != str(new_row["LEG 1 Airline & Sector"])
            or str(old_row["LEG 2 Airline & Sector"]) != str(new_row["LEG 2 Airline & Sector"])
            or str(old_row["Remarks"]) != str(new_row["Remarks"])
        ):
            changed_dests.append(f"{canonical_dest} ({new_row['Connectivity Type']})")
        updated_count += 1

    # Also check if LEG_Master_Template sheet is present and has valid Sector Labels
    leg_updated = False
    if "LEG_Master_Template" in xl.sheet_names:
        raw_leg_prev = pd.read_excel(xl, sheet_name="LEG_Master_Template", header=None, nrows=8)
        leg_hdr_idx = 0
        for r_i in range(len(raw_leg_prev)):
            r_vals = [str(v).strip() for v in raw_leg_prev.iloc[r_i].tolist()]
            if "Leg Type" in r_vals and "Sector Label" in r_vals:
                leg_hdr_idx = r_i
                break
        df_leg_up = pd.read_excel(xl, sheet_name="LEG_Master_Template", header=leg_hdr_idx)
        if {"Leg Type", "Sector Label"}.issubset(set(df_leg_up.columns)):
            clean_legs = df_leg_up.dropna(subset=["Sector Label"]).copy()
            clean_legs = clean_legs[clean_legs["Sector Label"].astype(str).str.strip() != ""]
            if not clean_legs.empty:
                save_leg_master(clean_legs)
                leg_updated = True

    return updated_df, updated_count, skipped_rows, leg_updated, changed_dests


def generate_routing_excel(summary_df, full_routing_df, leg_master_df, generated_ts):
    """Generates formatted Excel workbook with Summary Dashboard, All Destinations Routing Directory, and LEG 1 / LEG 2 Master Data."""
    buf = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "All Destinations Routing"

    red_fill = PatternFill(start_color="CE2029", end_color="CE2029", fill_type="solid")
    gold_fill = PatternFill(start_color="FFCC00", end_color="FFCC00", fill_type="solid")
    cream_fill = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True, size=11)
    maroon_font = Font(color="8B0000", bold=True, size=10)
    thin = Side(style="thin", color="D9C9A3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    num_cols = len(full_routing_df.columns)
    end_col_letter = openpyxl.utils.get_column_letter(num_cols)

    ws.merge_cells(f"A1:{end_col_letter}1")
    ws["A1"] = "INDIA POST — International Mail Routing & Airline Connectivity (All Destinations)"
    ws["A1"].fill = red_fill
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=13)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26

    last_db_ts = get_latest_routing_db_timestamp(full_routing_df)
    ws.merge_cells(f"A2:{end_col_letter}2")
    ws["A2"] = f"Total Destinations: {len(full_routing_df)} | Origin: Foreign Post Office, Chennai (MAA) | Routing DB Last Updated: {last_db_ts} | Report Generated on: {generated_ts}"
    ws["A2"].fill = gold_fill
    ws["A2"].font = maroon_font
    ws.row_dimensions[2].height = 20

    ws.merge_cells(f"A4:{end_col_letter}4")
    ws["A4"] = "Routing Summary Dashboard (Direct Chennai, Ramp BOM/DEL, Via BOM/DEL, Transit Country & Suspended Breakdown)"
    ws["A4"].fill = gold_fill
    ws["A4"].font = maroon_font

    sum_hdr_r = 5
    for c_idx, col_name in enumerate(summary_df.columns, start=1):
        cell = ws.cell(sum_hdr_r, c_idx, col_name)
        cell.fill = red_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, row in enumerate(summary_df.itertuples(index=False), start=sum_hdr_r + 1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, val)
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = cream_fill
            cell.alignment = Alignment(horizontal="center" if c_idx == 2 else "left", vertical="center")

    dir_title_r = sum_hdr_r + len(summary_df) + 2
    ws.merge_cells(f"A{dir_title_r}:{end_col_letter}{dir_title_r}")
    ws.cell(dir_title_r, 1, "Complete Destination-Wise Airline Routing Directory (All Destinations)").fill = gold_fill
    ws.cell(dir_title_r, 1).font = maroon_font

    dir_hdr_r = dir_title_r + 1
    for c_idx, col_name in enumerate(full_routing_df.columns, start=1):
        cell = ws.cell(dir_hdr_r, c_idx, col_name)
        cell.fill = red_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, row in enumerate(full_routing_df.itertuples(index=False), start=dir_hdr_r + 1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, str(val) if str(val).strip() else "—")
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = cream_fill
            cell.alignment = Alignment(horizontal="left" if c_idx in (1, 4, 5, 8, 9, 10) else "center", vertical="center")

    footer_r = ws.max_row + 2
    ws.cell(footer_r, 1, f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001  |  Report Generated on: {generated_ts}").font = maroon_font

    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.row not in (1, 2, 4, dir_title_r) and cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(15, min(max_len + 4, 34))

    if leg_master_df is not None and not leg_master_df.empty:
        ws_leg = wb.create_sheet(title="LEG 1 & LEG 2 Master")
        l_end = openpyxl.utils.get_column_letter(len(leg_master_df.columns))
        ws_leg.merge_cells(f"A1:{l_end}1")
        ws_leg["A1"] = "INDIA POST — LEG 1 & LEG 2 Airline Sector Master Data"
        ws_leg["A1"].fill = red_fill
        ws_leg["A1"].font = Font(color="FFFFFF", bold=True, size=12)
        for c_idx, col_name in enumerate(leg_master_df.columns, start=1):
            c = ws_leg.cell(3, c_idx, col_name)
            c.fill = red_fill
            c.font = white_font
            c.border = border
        for r_idx, row in enumerate(leg_master_df.itertuples(index=False), start=4):
            for c_idx, val in enumerate(row, start=1):
                c = ws_leg.cell(r_idx, c_idx, str(val))
                c.border = border
                if r_idx % 2 == 1:
                    c.fill = cream_fill
        for col in ws_leg.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws_leg.column_dimensions[col_letter].width = 24

    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_routing_pdf(summary_df, full_routing_df, generated_ts):
    """Generates landscape A4 PDF report for all destinations routing directory & dashboard summary."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=16, rightMargin=16, topMargin=18, bottomMargin=18)
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle("RTitle", parent=styles["Heading1"], fontSize=13, textColor=colors.HexColor("#CE2029"), spaceAfter=4)
    sub_style = ParagraphStyle("RSub", parent=styles["Normal"], fontSize=8.8, textColor=colors.HexColor("#5C4500"), spaceAfter=8)
    sec_style = ParagraphStyle("RSec", parent=styles["Heading2"], fontSize=10, textColor=colors.HexColor("#9E141B"), spaceBefore=7, spaceAfter=4)
    cell_style = ParagraphStyle("RCell", parent=styles["Normal"], fontSize=6.8, leading=8.8)
    hdr_style = ParagraphStyle("RHdr", parent=styles["Normal"], fontSize=6.8, leading=8.8, textColor=colors.white, fontName="Helvetica-Bold")
    foot_style = ParagraphStyle("RFoot", parent=styles["Normal"], fontSize=8.2, textColor=colors.HexColor("#8B0000"), alignment=1, spaceBefore=10)

    last_db_ts = get_latest_routing_db_timestamp(full_routing_df)
    story = [
        Paragraph("INDIA POST — International Mail Routing & Airline Connectivity (All Destinations)", title_style),
        Paragraph(
            f"<b>Total Destinations:</b> {len(full_routing_df)} &nbsp;|&nbsp; <b>Origin Hub:</b> Foreign Post Office, Chennai (MAA) &nbsp;|&nbsp; "
            f"<b>Routing DB Last Updated:</b> {last_db_ts} &nbsp;|&nbsp; <b>Report Generated on:</b> {generated_ts}",
            sub_style,
        ),
        Paragraph("Routing Summary Dashboard (Direct Chennai, Ramp BOM/DEL, Via BOM/DEL, Transit Country & Suspended Breakdown)", sec_style),
    ]

    avail_w = landscape(A4)[0] - 32

    sum_data = [[Paragraph(str(c), hdr_style) for c in summary_df.columns]]
    for row in summary_df.itertuples(index=False):
        sum_data.append([Paragraph(str(v), cell_style) for v in row])
    sum_tbl = Table(sum_data, colWidths=[avail_w * 0.44, avail_w * 0.14, avail_w * 0.42], repeatRows=1)
    sum_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#CE2029")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FFFDF5")]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D9C9A3")),
        ("LINEABOVE", (0, 0), (-1, 0), 2, colors.HexColor("#FFCC00")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(sum_tbl)
    story.append(Spacer(1, 8))
    story.append(Paragraph("Complete Destination-Wise Airline Routing Directory (All Destinations)", sec_style))

    dir_data = [[Paragraph(str(c), hdr_style) for c in full_routing_df.columns]]
    for row in full_routing_df.itertuples(index=False):
        dir_data.append([Paragraph(str(v) if str(v).strip() else "—", cell_style) for v in row])
    dir_widths = [
        avail_w * 0.10,
        avail_w * 0.09,
        avail_w * 0.10,
        avail_w * 0.10,
        avail_w * 0.08,
        avail_w * 0.07,
        avail_w * 0.08,
        avail_w * 0.11,
        avail_w * 0.10,
        avail_w * 0.08,
        avail_w * 0.09,
    ]
    dir_tbl = Table(dir_data, colWidths=dir_widths, repeatRows=1)
    dir_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#CE2029")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FFFDF5")]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D9C9A3")),
        ("LINEABOVE", (0, 0), (-1, 0), 2, colors.HexColor("#FFCC00")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(dir_tbl)
    footer_sender_parts = []
    if str(shared_by_name or "").strip():
        footer_sender_parts.append(f"<b>Shared By:</b> {str(shared_by_name).strip()}")
    if str(shared_by_desg or "").strip():
        footer_sender_parts.append(f"<b>Designation:</b> {str(shared_by_desg).strip()}")
    footer_sender_clause = (" &nbsp;|&nbsp; " + " &nbsp;|&nbsp; ".join(footer_sender_parts)) if footer_sender_parts else ""

    story.append(
        Paragraph(
            f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001{footer_sender_clause} &nbsp;|&nbsp; Report Generated on: {generated_ts}",
            foot_style,
        )
    )
    doc.build(story)
    buf.seek(0)
    return buf.getvalue()


def render_footer():
    st.markdown(
        '<div class="indiapost-footer">International Business Centre, O/o The Director, Foreign Post, Chennai 600001</div>',
        unsafe_allow_html=True,
    )


import hmac
import time

SESSION_TTL_SECONDS = 3600  # 1 hour


def _session_secret() -> str:
    secret = str(get_secret("SESSION_SIGNING_SECRET", "") or "").strip()
    if secret:
        return secret
    fallback_seed = f"{get_secret('ADMIN_PASSWORD', 'indiapost123')}|chennaifpo-session"
    return hashlib.sha256(fallback_seed.encode("utf-8")).hexdigest()


def _b64url_encode(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")


def _b64url_decode(text: str) -> bytes:
    padded = text + "=" * ((4 - len(text) % 4) % 4)
    return base64.urlsafe_b64decode(padded.encode("ascii"))


def create_session_token(role: str, me_name: str = "", me_designation: str = "", me_is_guest: bool = False) -> str:
    payload = {
        "role": role,
        "me_name": me_name,
        "me_designation": me_designation,
        "me_is_guest": bool(me_is_guest),
        "exp": int(time.time()) + SESSION_TTL_SECONDS,
    }
    payload_b64 = _b64url_encode(json.dumps(payload, separators=(",", ":")).encode("utf-8"))
    sig = hmac.new(_session_secret().encode("utf-8"), payload_b64.encode("ascii"), hashlib.sha256).digest()
    return f"{payload_b64}.{_b64url_encode(sig)}"


def verify_session_token(token: str):
    if not token or "." not in token:
        return None
    try:
        payload_b64, sig_b64 = token.split(".", 1)
        expected_sig = hmac.new(_session_secret().encode("utf-8"), payload_b64.encode("ascii"), hashlib.sha256).digest()
        actual_sig = _b64url_decode(sig_b64)
        if not hmac.compare_digest(expected_sig, actual_sig):
            return None
        data = json.loads(_b64url_decode(payload_b64).decode("utf-8"))
        if int(data.get("exp", 0)) <= int(time.time()):
            return None
        if data.get("role") not in ["Marketing Executive", "Booking Counter PA", "FPO User", "Super user"]:
            return None
        return data
    except Exception:
        return None


def persist_login_session(role: str, me_name: str = "", me_designation: str = "", me_is_guest: bool = False):
    st.session_state.authenticated_role = role
    st.session_state.me_name = me_name
    st.session_state.me_designation = me_designation
    st.session_state.me_is_guest = me_is_guest
    try:
        st.query_params["s"] = create_session_token(role, me_name, me_designation, me_is_guest)
    except Exception:
        pass


def clear_login_session():
    st.session_state.authenticated_role = None
    st.session_state.last_alerted_country = None
    try:
        if "s" in st.query_params:
            del st.query_params["s"]
    except Exception:
        pass


if "authenticated_role" not in st.session_state:
    restored = None
    try:
        restored = verify_session_token(st.query_params.get("s", ""))
    except Exception:
        restored = None
    if restored:
        st.session_state.authenticated_role = restored["role"]
        st.session_state.me_name = restored.get("me_name", "")
        st.session_state.me_designation = restored.get("me_designation", "")
        st.session_state.me_is_guest = bool(restored.get("me_is_guest", False))
    else:
        st.session_state.authenticated_role = None

if st.session_state.authenticated_role not in ["Marketing Executive", "Booking Counter PA", "FPO User", "Super user"]:
    _, login_col, _ = st.columns([1.1, 1.5, 1.1])
    with login_col:
        st.markdown(
            """
            <div class="indiapost-banner">
                <h1>📮 INDIA POST — International Mails Tariff Portal</h1>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            '<div class="login-card-header"><h3 style="margin:0 0 6px 0;color:#CE2029;">🔐 Portal User Login</h3>'
            '<p style="margin:0;color:#5C4500;font-size:0.92rem;font-weight:600;">Select your user category to enter the portal.</p></div>',
            unsafe_allow_html=True,
        )
        selected_type = st.selectbox("Select User Type", ["Marketing Executive", "Booking Counter PA", "FPO User", "Super user"])
        if selected_type == "Marketing Executive":
            me_active_df = load_marketing_executives(active_only=True)
            me_lookup = {
                str(r["exec_name"]).strip(): {
                    "designation": str(r["designation"]).strip(),
                    "password_hash": str(r.get("password_hash", "") or "").strip(),
                }
                for _, r in me_active_df.iterrows()
            }
            me_mode = st.radio(
                "Access Mode",
                ["Registered Marketing Executive (Password)", "Guest Login"],
                horizontal=True,
                key="login_me_mode",
            )
            if me_mode == "Guest Login":
                st.info("Guest tariff lookup mode — read-only access with Guest sender label.")
                if st.button("Enter as Guest →", use_container_width=True):
                    persist_login_session("Marketing Executive", "Guest", "Guest", True)
                    st.session_state.last_alerted_country = None
                    st.rerun()
            else:
                if not me_lookup:
                    st.warning("No active Marketing Executives found in `marketing_executives.db`. Please use Guest Login or ask Super user to add executives.")
                else:
                    exec_names = list(me_lookup.keys())
                    sel_exec = st.selectbox("Select Registered Executive", exec_names, key="login_me_select")
                    sel_meta = me_lookup.get(sel_exec, {})
                    sel_desg = sel_meta.get("designation", "Marketing Executive")
                    sel_hash = sel_meta.get("password_hash", "")
                    st.text_input("Designation (from DB)", value=sel_desg, disabled=True, key="login_me_desg_ro")
                    me_pwd = st.text_input("Executive Password", type="password", placeholder="Enter your password", key="login_me_pwd")
                    if st.button("Enter Marketing Executive Portal →", use_container_width=True):
                        if not sel_hash:
                            st.error("Password is not set for this executive. Ask the Super user to set a password in Role Management.")
                        elif not verify_me_password(me_pwd, sel_hash):
                            st.error("Incorrect password for this Marketing Executive.")
                        else:
                            persist_login_session("Marketing Executive", sel_exec, sel_desg, False)
                            st.session_state.last_alerted_country = None
                            st.rerun()
        else:
            pwd_input = st.text_input(f"Enter {selected_type} Password", type="password", placeholder="Enter password")
            if st.button(f"Login as {selected_type} →", use_container_width=True):
                if pwd_input == ROLE_PASSWORDS[selected_type]:
                    persist_login_session(selected_type)
                    st.session_state.last_alerted_country = None
                    st.rerun()
                else:
                    st.error(f"Incorrect password for {selected_type}.")
        render_footer()
    st.stop()

st.markdown(
    """
    <div class="indiapost-banner">
        <h1>📮 INDIA POST — International Mails Tariff Portal</h1>
    </div>
    """,
    unsafe_allow_html=True,
)

IPGX_SLABS = [
    0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5, 5.0, 5.5, 6.0, 6.5, 7.0, 7.5, 8.0, 8.5, 9.0, 9.5, 10.0,
    10.5, 11.0, 11.5, 12.0, 12.5, 13.0, 13.5, 14.0, 14.5, 15.0, 15.5, 16.0, 16.5, 17.0, 17.5, 18.0, 18.5, 19.0, 19.5, 20.0,
    21.0, 22.0, 23.0, 24.0, 25.0, 26.0, 27.0, 28.0, 29.0, 30.0,
]
_EU = [1354, 1579, 1799, 2018, 2246, 2540, 2834, 3128, 3422, 3716, 3845, 3973, 4102, 4230, 4358, 4487, 4615, 4744, 4872, 5000, 5213, 5425, 5638, 5850, 6062, 6275, 6487, 6700, 6912, 7124, 7337, 7549, 7762, 7974, 8186, 8399, 8611, 8824, 9036, 9248, 9702, 10164, 10626, 11088, 11550, 12012, 12474, 12936, 13398, 13860]
_US = [1740, 1956, 2166, 2376, 2626, 2916, 3206, 3497, 3787, 4078, 4222, 4366, 4510, 4654, 4798, 4942, 5086, 5230, 5374, 5518, 5788, 6058, 6328, 6598, 6868, 7138, 7408, 7678, 7948, 8218, 8488, 8758, 9028, 9298, 9568, 9838, 10108, 10378, 10648, 10918, 11844, 12408, 12972, 13536, 14100, 14664, 15228, 15792, 16356, 16920]
_AU = [1610, 1814, 2123, 2431, 2747, 3019, 3292, 3564, 3836, 4109, 4343, 4577, 4811, 5045, 5279, 5513, 5747, 5981, 6215, 6449, 6654, 6859, 7064, 7270, 7475, 7680, 7885, 8090, 8296, 8501, 8706, 8911, 9116, 9322, 9527, 9732, 9937, 10142, 10348, 10553, 11340, 11880, 12420, 12960, 13500, 14040, 14580, 15120, 15660, 16200]
_BR = [2494, 3244, 3605, 3966, 4330, 4704, 5078, 5453, 5827, 6202, 8513, 10824, 13135, 15446, 17758, 20069, 22380, 24691, 27002, 29314, 29449, 29585, 29720, 29856, 29992, 30127, 30263, 30398, 30534, 30670, 30805, 30941, 31076, 31212, 31348, 31483, 31619, 31754, 31890, 32026, 43999, 46094, 48190, 50285, 52380, 54475, 56570, 58666, 60761, 62856]

IPGX_RATES = {
    "UAE": [1308, 1558, 1858, 2158, 2449, 2689, 2929, 3169, 3409, 3649, 3758, 3868, 3977, 4086, 4195, 4304, 4414, 4523, 4632, 4741, 4882, 5022, 5162, 5303, 5443, 5584, 5724, 5864, 6005, 6145, 6286, 6426, 6566, 6707, 6847, 6988, 7128, 7268, 7409, 7549, 8442, 8844, 9246, 9648, 10050, 10452, 10854, 11256, 11658, 12060],
    "SINGAPORE": [1320, 1556, 1858, 2159, 2426, 2686, 2945, 3204, 3463, 3722, 3919, 4116, 4313, 4510, 4706, 4903, 5100, 5297, 5494, 5690, 5788, 5885, 5982, 6079, 6176, 6274, 6371, 6468, 6565, 6662, 6760, 6857, 6954, 7051, 7148, 7246, 7343, 7440, 7537, 7634, 8568, 8976, 9384, 9792, 10200, 10608, 11016, 11424, 11832, 12240],
    "JAPAN": [1362, 1739, 2030, 2322, 2586, 2822, 3059, 3295, 3532, 3768, 4084, 4399, 4715, 5030, 5346, 5662, 5977, 6293, 6608, 6924, 7054, 7183, 7313, 7442, 7572, 7702, 7831, 7961, 8090, 8220, 8350, 8479, 8609, 8738, 8868, 8998, 9127, 9257, 9386, 9516, 9979, 10454, 10930, 11405, 11880, 12355, 12830, 13306, 13781, 14256],
    "AUSTRALIA": _AU, "NEW ZEALAND": _AU, "FRANCE": _EU, "GERMANY": _EU, "UK": _EU,
    "CANADA": _US, "USA": _US, "BRAZIL": _BR, "SOUTH AFRICA": _BR,
}
IPGX_FLAT_30 = {"USA": 540, "UK": 462, "GERMANY": 462, "FRANCE": 462, "CANADA": 462, "AUSTRALIA": 540, "NEW ZEALAND": 540, "JAPAN": 475, "SINGAPORE": 408, "UAE": 402, "BRAZIL": 1001, "SOUTH AFRICA": 1001}
IPGX_ALIASES = {"UNITED ARAB EMIRATES": "UAE", "UAE": "UAE", "UNITED STATES OF AMERICA": "USA", "UNITED STATES": "USA", "USA": "USA", "UNITED KINGDOM": "UK", "GREAT BRITAIN": "UK", "UK": "UK", "SINGAPORE": "SINGAPORE", "JAPAN": "JAPAN", "AUSTRALIA": "AUSTRALIA", "NEW ZEALAND": "NEW ZEALAND", "FRANCE": "FRANCE", "GERMANY": "GERMANY", "CANADA": "CANADA", "BRAZIL": "BRAZIL", "SOUTH AFRICA": "SOUTH AFRICA"}



ASIA_COUNTRIES = {
    "AFGHANISTAN", "BAHRAIN", "BANGLADESH", "BHUTAN", "BRUNEI DARUSSALAM", "CAMBODIA", "CHINA",
    "CYPRUS", "HONG KONG", "INDONESIA", "IRAN", "IRAQ", "ISRAEL", "JAPAN", "JORDAN", "KAZAKHSTAN",
    "KOREA (REP.)", "KUWAIT", "KYRGYZSTAN", "LAOS", "LEBANON", "MACAO", "MALAYSIA", "MALDIVES",
    "MONGOLIA", "MYANMAR", "NEPAL", "OMAN", "PAKISTAN", "PANAMA", "PHILIPPINES", "QATAR",
    "SAUDI ARABIA", "SINGAPORE", "SRI LANKA", "SYRIA", "TAIWAN", "TAJIKISTAN", "THAILAND",
    "TIMOR-LESTE", "TURKEY", "TURKMENISTAN", "UNITED ARAB EMIRATES", "UZBEKISTAN", "VIETNAM", "YEMEN"
}
EUROPE_COUNTRIES = {
    "ALBANIA", "ANDORRA", "ARMENIA", "AUSTRIA", "AZERBAIJAN", "BELARUS", "BELGIUM",
    "BOSNIA AND HERZEGOVINA", "BULGARIA", "CROATIA", "CYPRUS", "CZECH REPUBLIC", "DENMARK",
    "ESTONIA", "FINLAND", "FRANCE", "GEORGIA", "GERMANY", "GREECE", "HUNGARY", "ICELAND",
    "IRELAND", "ITALY", "KOSOVO", "LATVIA", "LIECHTENSTEIN", "LITHUANIA", "LUXEMBOURG",
    "MALTA", "MOLDOVA", "MONACO", "MONTENEGRO", "NETHERLANDS", "NORTH MACEDONIA", "NORWAY",
    "POLAND", "PORTUGAL", "ROMANIA", "RUSSIAN FEDERATION", "SAN MARINO", "SERBIA", "SLOVAKIA",
    "SLOVENIA", "SPAIN", "SWEDEN", "SWITZERLAND", "TURKEY", "UKRAINE", "UNITED KINGDOM", "VATICAN CITY"
}
AFRICA_COUNTRIES = {
    "ALGERIA", "ANGOLA", "BENIN", "BOTSWANA", "BURKINA FASO", "BURUNDI", "CAMEROON", "CAPE VERDE",
    "CENTRAL AFRICAN REPUBLIC", "CHAD", "COMOROS", "CONGO", "CONGO (DEM. REP.)", "COTE D'IVOIRE",
    "DJIBOUTI", "EGYPT", "EQUATORIAL GUINEA", "ERITREA", "ESWATINI", "ETHIOPIA", "GABON", "GAMBIA",
    "GHANA", "GUINEA", "GUINEA-BISSAU", "KENYA", "LESOTHO", "LIBERIA", "LIBYA", "MADAGASCAR",
    "MALAWI", "MALI", "MAURITANIA", "MAURITIUS", "MOROCCO", "MOZAMBIQUE", "NAMIBIA", "NIGER",
    "NIGERIA", "RWANDA", "SAO TOME AND PRINCIPE", "SENEGAL", "SEYCHELLES", "SIERRA LEONE", "SOMALIA",
    "SOUTH AFRICA", "SOUTH SUDAN", "SUDAN", "TANZANIA", "TOGO", "TUNISIA", "UGANDA", "ZAMBIA", "ZIMBABWE"
}
NORTH_AMERICA_AUS_COUNTRIES = {
    "UNITED STATES OF AMERICA", "UNITED STATES", "USA", "CANADA", "MEXICO",
    "AUSTRALIA", "NEW ZEALAND", "FIJI", "PAPUA NEW GUINEA", "SAMOA", "SOLOMON ISLANDS", "TONGA", "VANUATU"
}
SOUTH_AMERICA_COUNTRIES = {
    "ARGENTINA", "BOLIVIA", "BRAZIL", "CHILE", "COLOMBIA", "ECUADOR", "GUYANA", "PARAGUAY",
    "PERU", "SURINAME", "TRINIDAD AND TOBAGO", "URUGUAY", "VENEZUELA"
}


def get_air_surcharge_per_20g(country_name):
    c_up = str(country_name or "").strip().upper()
    if c_up in SOUTH_AMERICA_COUNTRIES:
        return 10.0, "South America (₹10/20g)"
    if c_up in NORTH_AMERICA_AUS_COUNTRIES:
        return 8.0, "North America & Australia (₹8/20g)"
    if c_up in EUROPE_COUNTRIES:
        return 5.0, "Europe (₹5/20g)"
    if c_up in AFRICA_COUNTRIES:
        return 5.0, "Africa (₹5/20g)"
    if c_up in ASIA_COUNTRIES:
        return 4.0, "Asia (₹4/20g)"
    return 5.0, "Other / Default (₹5/20g)"


def calc_registered_letter(country_name, weight_gms, reg_first_gst=None, reg_addl_gst=None, reg_slab_g=20, reg_max_kg=2.0):
    """
    Calculates Registered Letter postage (inclusive of 18% GST) per Basic Tariff for Air Letter-Post Items:
      - LETTERS (up to 2000 gms):
          * USA: First 20g = ₹32.00; every additional 20g or part thereof = ₹22.00
          * All other countries: First 20g = ₹25.00; every additional 20g or part thereof = ₹15.00
      - Air surcharge fee (every 20g or part thereof, added to surface letter tariff):
          * Asia: ₹4.00 | Europe: ₹5.00 | Africa: ₹5.00 | North America & Australia: ₹8.00 | South America: ₹10.00
      - 18% GST applied on the combined postage + air surcharge.
    """
    max_g = int(round(float(reg_max_kg or 2.0) * 1000))
    if max_g <= 0:
        max_g = 2000
    if weight_gms > max_g:
        return ("Available", f"Exceeds Max ({max_g // 1000 if max_g >= 1000 else max_g} Kg)", "Exceeds Max Weight", f"{max_g / 1000:g} Kg")

    c_up = str(country_name or "").strip().upper()
    is_usa = c_up in ("UNITED STATES OF AMERICA", "UNITED STATES", "USA")
    first_20_surf = 32.0 if is_usa else 25.0
    addl_20_surf = 22.0 if is_usa else 15.0

    slab_unit = max(1, int(reg_slab_g or 20))
    slabs_20g = max(1, math.ceil(weight_gms / slab_unit))

    if slabs_20g == 1:
        surface_amt = first_20_surf
    else:
        surface_amt = first_20_surf + (slabs_20g - 1) * addl_20_surf

    air_fee_20g, _ = get_air_surcharge_per_20g(country_name)
    air_surcharge_amt = slabs_20g * air_fee_20g

    total_pre_gst = surface_amt + air_surcharge_amt
    total_with_gst = round(total_pre_gst * 1.18, 2)
    return ("Available", "Within Limit", f"₹ {total_with_gst:,.2f}", f"{max_g / 1000:g} Kg")


def calc_ipgx(country_name, weight_gms, fuel_pct):
    cleaned = str(country_name).strip().upper()
    key = IPGX_ALIASES.get(cleaned) or next((v for k, v in IPGX_ALIASES.items() if k in cleaned), None)
    if not key:
        return (False, "Not Covered under IPGX", "—", "—", "—", "Not Covered under IPGX")
    if weight_gms > 300000:
        return (True, "Available", "Exceeds Max (300 Kg)", "—", "—", "Exceeds Max Weight")
    wt_kg = weight_gms / 1000.0
    if wt_kg <= 20.0:
        slab_kg = max(0.5, math.ceil(wt_kg * 2.0) / 2.0)
        base = float(IPGX_RATES[key][IPGX_SLABS.index(slab_kg)])
        lbl = f"{slab_kg:.1f} Kg slab"
    elif wt_kg <= 30.0:
        slab_kg = float(math.ceil(wt_kg))
        base = float(IPGX_RATES[key][IPGX_SLABS.index(slab_kg)])
        lbl = f"{int(slab_kg)} Kg slab"
    else:
        billed = math.ceil(wt_kg)
        rate = IPGX_FLAT_30[key]
        base = float(billed * rate)
        lbl = f"{billed} Kg × ₹{rate}/kg"
    # `base` from IPGX_RATES / IPGX_FLAT_30 already includes the 20% India Post markup:
    #   base = pre_markup_tariff * 1.20  =>  pre_markup_tariff = base / 1.20
    # Fuel surcharge is calculated on the tariff WITHOUT the 20% markup (`pre_markup_tariff`),
    # and 18% GST is added separately on the base tariff and on the fuel surcharge.
    pre_markup_tariff = base / 1.20
    fuel_raw = round(pre_markup_tariff * (fuel_pct / 100.0), 2)
    base_with_gst = round(base * 1.18, 2)
    fuel_with_gst = round(fuel_raw * 1.18, 2)
    total = round(base_with_gst + fuel_with_gst, 2)
    return (
        True,
        "Available",
        f"Within Limit ({lbl})",
        f"₹ {base_with_gst:,.2f} (Base ₹{base:,.0f} + 18% GST)",
        f"₹ {fuel_with_gst:,.2f} ({fuel_pct:.1f}% Fuel ₹{fuel_raw:,.2f} + 18% GST)",
        f"₹ {total:,.2f}",
    )



def _compute_postage_rows_for_weight(country_name, wg_val, services_list, act_delays_df, fuel_pct_val, is_customer_view=False):
    """Computes postage rows for a given weight in grams (`wg_val`)."""
    out_rows = []
    for s in services_list:
        active = str(s["avail"]).strip() == "Yes"
        mkg = s["max_kg"]
        cdel = not act_delays_df[act_delays_df["Affected Product / Category ▼"].isin(["All Categories", s["name"]])].empty
        if not active:
            st_t, dl_t, wt_t, pg_t = "Not Available / Suspended", "—", "Service Inactive", "Service Unavailable"
        elif s["name"] == "Registered Letter":
            _, wt_t, pg_t, _ = calc_registered_letter(country_name, wg_val, s["base"], s["addl"], s["slab_g"], mkg)
            st_t = "Available"
            dl_t = "⚠️ Delay in Delivery" if cdel else "On Time Delivery"
        elif mkg == 0:
            st_t, dl_t, wt_t, pg_t = "Available", ("⚠️ Delay in Delivery" if cdel else "On Time Delivery"), "No Tariff Defined", "No Tariff Defined"
        elif wg_val > int(mkg * 1000):
            st_t, dl_t, wt_t, pg_t = "Available", ("⚠️ Delay in Delivery" if cdel else "On Time Delivery"), f"Exceeds Max ({int(mkg)} Kg)", "Exceeds Max Weight"
        else:
            st_t, dl_t, wt_t = "Available", ("⚠️ Delay in Delivery" if cdel else "On Time Delivery"), "Within Limit"
            slabs = max(1, math.ceil(wg_val / s["slab_g"]))
            pg_t = f"₹ {round(s['base'] + (slabs - 1) * s['addl'], 2):,.2f}"

        if is_customer_view:
            pg_c = f"{pg_t} (Inclusive of 18% GST)" if pg_t.startswith("₹") else pg_t
            out_rows.append({
                "Weight Slab": f"{wg_val} g",
                "Product / Service Category": s["name"],
                "Final Postage": pg_c,
            })
        else:
            out_rows.append({
                "Weight Slab": f"{wg_val} g",
                "Product / Service Category": s["name"],
                "Master Service Status": st_t,
                "Delivery Performance": dl_t,
                "Weight Check": wt_t,
                "Final Postage (Incl. 18% GST)": pg_t,
                "Fuel Surcharge % (IPGX Only)": "—",
                "Base / Slab (Incl. GST)": f"₹ {s['base']:,.2f}" if mkg > 0 else "—",
                "Addl. Slab / Fuel (Incl. GST)": f"₹ {s['addl']:,.2f}" if mkg > 0 else "—",
                "Max Weight": f"{mkg:g} Kg" if mkg > 0 else "—",
            })

    icov_s, istat_s, iwt_s, ibase_s, ifuel_s, ifinal_s = calc_ipgx(country_name, wg_val, fuel_pct_val)
    idel_s = not act_delays_df[act_delays_df["Affected Product / Category ▼"].isin(["All Categories", "India Post Global Express (IPGX)"])].empty
    if is_customer_view:
        pg_ic = f"{ifinal_s} (Inclusive of 18% GST | Fuel Surcharge: {fuel_pct_val:.1f}%)" if icov_s else ifinal_s
        out_rows.append({
            "Weight Slab": f"{wg_val} g",
            "Product / Service Category": "India Post Global Express (IPGX)",
            "Final Postage": pg_ic,
        })
    else:
        out_rows.append({
            "Weight Slab": f"{wg_val} g",
            "Product / Service Category": "India Post Global Express (IPGX)",
            "Master Service Status": istat_s,
            "Delivery Performance": "—" if not icov_s else ("⚠️ Delay in Delivery" if idel_s else "On Time Delivery"),
            "Weight Check": iwt_s,
            "Final Postage (Incl. 18% GST)": ifinal_s,
            "Fuel Surcharge % (IPGX Only)": f"{fuel_pct_val:.1f}%" if icov_s else "—",
            "Base / Slab (Incl. GST)": ibase_s,
            "Addl. Slab / Fuel (Incl. GST)": ifuel_s,
            "Max Weight": "300 Kg" if icov_s else "—",
        })
    return out_rows


def _get_extra_slabs_for_weight(base_wt_g):
    """Returns 3 additional weight slabs in grams (for 1000g -> [2000, 3000, 5000])."""
    if base_wt_g == 1000:
        return [2000, 3000, 5000]
    candidates = [base_wt_g + 1000, base_wt_g + 2000, base_wt_g + 4000]
    out = []
    for c in candidates:
        c_int = int(min(300000, max(base_wt_g + 500, c)))
        if c_int not in out:
            out.append(c_int)
    return out[:3]


def build_all_destinations_whatsapp_message(all_dest_list, tariff_master_df, df_avail_in, df_delay_in, wt_gms, fuel_pct_val, is_customer_view=False, shared_by_name="", shared_by_desg="", gen_ts=""):
    """Builds a WhatsApp-formatted message sharing postage for ALL destinations at `wt_gms`."""
    av_lookup = {str(r["Country / Destination"]).strip(): r for _, r in df_avail_in.iterrows()}
    tm_lookup = {str(r["Destination"]).strip(): r for _, r in tariff_master_df.iterrows()}

    lines = [
        "*INDIA POST — All Destinations International Tariff Quote*",
        f"*Weight:* {wt_gms} g ({wt_gms / 1000:.3f} kg) | *Total Destinations:* {len(all_dest_list)}",
        "----------------------------------------",
    ]
    for d_name in all_dest_list:
        tr_row = tm_lookup.get(d_name)
        ar_row = av_lookup.get(d_name)
        if tr_row is None:
            continue
        svcs_d = [
            {"name": "EMS Doc", "avail": tr_row["EMS_Doc_Avail"], "base": tr_row["EMS_Doc_First"], "addl": tr_row["EMS_Doc_Add"], "max_kg": tr_row["EMS_Doc_MaxKg"], "slab_g": 250},
            {"name": "EMS Mer", "avail": tr_row["EMS_Mer_Avail"], "base": tr_row["EMS_Mer_First"], "addl": tr_row["EMS_Mer_Add"], "max_kg": tr_row["EMS_Mer_MaxKg"], "slab_g": 250},
            {"name": "Parcel", "avail": tr_row["AP_Avail"], "base": tr_row["AP_First"], "addl": tr_row["AP_Add"], "max_kg": tr_row["AP_MaxKg"], "slab_g": 250},
            {"name": "ITPS", "avail": tr_row["ITPS_Avail"], "base": tr_row["ITPS_First"], "addl": tr_row["ITPS_Add"], "max_kg": tr_row["ITPS_MaxKg"], "slab_g": 50},
            {"name": "Reg. Letter", "avail": tr_row["RegLetter_Avail"], "base": tr_row["RegLetter_First"], "addl": tr_row["RegLetter_Add"], "max_kg": tr_row["RegLetter_MaxKg"], "slab_g": int(tr_row["RegLetter_SlabG"] or 20)},
        ]
        parts = []
        for s in svcs_d:
            mkg = float(s["max_kg"] or 0)
            if str(s["avail"]).strip() == "Yes" and mkg > 0:
                if s["name"] == "Reg. Letter":
                    _, rl_wt_chk, rl_pg_str, _ = calc_registered_letter(d_name, wt_gms, s["base"], s["addl"], s["slab_g"], mkg)
                    if rl_pg_str.startswith("₹"):
                        parts.append(f"{s['name']}: {rl_pg_str}")
                elif wt_gms <= int(mkg * 1000):
                    slabs = max(1, math.ceil(wt_gms / s["slab_g"]))
                    amt = round(float(s["base"]) + (slabs - 1) * float(s["addl"]), 2)
                    parts.append(f"{s['name']}: ₹{amt:,.2f}")
        icov_d, _, _, _, _, ifinal_d = calc_ipgx(d_name, wt_gms, fuel_pct_val)
        if icov_d and ifinal_d.startswith("₹"):
            parts.append(f"IPGX: {ifinal_d} (Fuel {fuel_pct_val:.1f}%)")
        summary_str = " | ".join(parts) if parts else "No service within slab/availability"
        lines.append(f"• *{d_name}*: {summary_str}")

    lines.append("----------------------------------------")
    lines.append("_All tariffs are inclusive of 18% GST._")
    sender_bits = []
    if str(shared_by_name or "").strip():
        sender_bits.append(f"*Shared By:* {str(shared_by_name).strip()}")
    if str(shared_by_desg or "").strip():
        sender_bits.append(f"*Designation:* {str(shared_by_desg).strip()}")
    if sender_bits:
        lines.append(" | ".join(sender_bits))
    if gen_ts:
        lines.append(f"_Generated on: {gen_ts}_")
    lines.append("_International Business Centre, O/o The Director, Foreign Post, Chennai 600001_")
    return "\n".join(lines)


def build_comparison(country_name, services, fuel_pct):
    """Builds the pivoted Service-Wise Rate Comparison Chart matching the exact layout:
    Columns: Weight Slab | IPGX | EMS | ITPS | Air Parcel | Registered Letter
    Rows: 250 g, 500 g, 1 kg, 2 kg, 5 kg, 10 kg, 15 kg, 20 kg
    """
    slabs_g = [
        ("250 g", 250),
        ("500 g", 500),
        ("1 kg", 1000),
        ("2 kg", 2000),
        ("5 kg", 5000),
        ("10 kg", 10000),
        ("15 kg", 15000),
        ("20 kg", 20000),
    ]
    svc_map = {s["name"]: s for s in services}

    def _fmt_std(svc_obj, wg):
        if not svc_obj or str(svc_obj.get("avail", "")).strip() != "Yes":
            return "—"
        mkg = float(svc_obj.get("max_kg", 0) or 0)
        if mkg <= 0 or wg > int(round(mkg * 1000)):
            return "—"
        n = max(1, math.ceil(wg / svc_obj["slab_g"]))
        return f"₹ {round(svc_obj['base'] + (n - 1) * svc_obj['addl'], 2):,.2f}"

    rows = []
    for lbl, wg in slabs_g:
        cov, _, _, _, _, ipgx_amt = calc_ipgx(country_name, wg, fuel_pct)
        ipgx_val = ipgx_amt if (cov and str(ipgx_amt).startswith("₹")) else "—"

        ems_obj = svc_map.get("EMS Speed Post — Merchandise") or svc_map.get("EMS Speed Post — Documents")
        ems_val = _fmt_std(ems_obj, wg)

        itps_val = _fmt_std(svc_map.get("International Tracked Packet (ITPS)"), wg)
        ap_val = _fmt_std(svc_map.get("International Air Parcel"), wg)

        rl_obj = svc_map.get("Registered Letter")
        if rl_obj and str(rl_obj.get("avail", "")).strip() == "Yes":
            _, _, rl_pg, _ = calc_registered_letter(
                country_name,
                wg,
                rl_obj.get("base"),
                rl_obj.get("addl"),
                rl_obj.get("slab_g", 20),
                rl_obj.get("max_kg", 2.0),
            )
            rl_val = rl_pg if str(rl_pg).startswith("₹") else "—"
        else:
            rl_val = "—"

        rows.append({
            "Weight Slab": lbl,
            "IPGX": ipgx_val,
            "EMS": ems_val,
            "ITPS": itps_val,
            "Air Parcel": ap_val,
            "Registered Letter": rl_val,
        })
    return pd.DataFrame(rows)


def build_complete_tariff_schedule_df(df_countries, df_avail, fuel_pct):
    """
    Generates the Complete Postal Tariff across ALL destinations and ALL 5 categories
    with weight slabs: 250g, 500g, 1000g, and steps of 1000g up to each service's maximum weight.
    Each destination appears once at the top of its 5-row block so it is not repeated on every product row.
    """
    weight_steps_g = [250, 500, 1000] + list(range(2000, 35001, 1000))

    avail_lookup = {}
    for _, arow in df_avail.iterrows():
        cname = str(arow["Country / Destination"]).strip()
        avail_lookup[cname] = arow

    rows = []
    sorted_countries = df_countries.sort_values("Country_Name")
    for _, crow in sorted_countries.iterrows():
        cname = str(crow["Country_Name"]).strip()
        arow = avail_lookup.get(cname)

        svc_defs = [
            ("EMS Speed Post — Documents", arow.iloc[2] if arow is not None else "No", crow["EMS_Doc_First250_GST"], crow["EMS_Doc_Add250_GST"], crow["EMS_Doc_MaxKg"], 250),
            ("EMS Speed Post — Merchandise", arow.iloc[4] if arow is not None else "No", crow["EMS_Mer_First250_GST"], crow["EMS_Mer_Add250_GST"], crow["EMS_Mer_MaxKg"], 250),
            ("International Air Parcel", arow.iloc[6] if arow is not None else "No", crow["AP_First250_GST"], crow["AP_Add250_GST"], crow["AP_MaxKg"], 250),
            ("International Tracked Packet (ITPS)", arow.iloc[8] if arow is not None else "No", crow["ITPS_First50_GST"], crow["ITPS_Add50_GST"], crow["ITPS_MaxKg"], 50),
        ]

        country_block_rows = []
        for s_name, s_avail, s_base, s_addl, s_max_kg, s_slab_g in svc_defs:
            active = str(s_avail).strip() == "Yes"
            mkg = 0 if pd.isna(s_max_kg) else float(s_max_kg)
            max_g = int(mkg * 1000)

            row_dict = {
                "Destination Country": cname,
                "Product / Service Category": s_name,
                "Service Status": "Available" if (active and mkg > 0) else "Unavailable",
                "Max Weight": f"{int(mkg)} Kg" if mkg > 0 else "—",
            }

            for wg in weight_steps_g:
                col_lbl = f"{wg}g" if wg < 1000 else f"{wg // 1000} Kg"
                if not active or mkg <= 0 or wg > max_g:
                    row_dict[col_lbl] = "—"
                else:
                    slabs = max(1, math.ceil(wg / s_slab_g))
                    amt = round(float(s_base) + (slabs - 1) * float(s_addl), 2)
                    row_dict[col_lbl] = f"₹ {amt:,.2f}"
            country_block_rows.append(row_dict)

        ipgx_cov, _, _, _, _, _ = calc_ipgx(cname, 500, fuel_pct)
        ipgx_row = {
            "Destination Country": cname,
            "Product / Service Category": "India Post Global Express (IPGX)",
            "Service Status": "Available" if ipgx_cov else "Not Covered",
            "Max Weight": "300 Kg" if ipgx_cov else "—",
        }
        for wg in weight_steps_g:
            col_lbl = f"{wg}g" if wg < 1000 else f"{wg // 1000} Kg"
            if not ipgx_cov:
                ipgx_row[col_lbl] = "—"
            else:
                _, _, _, _, _, amt_str = calc_ipgx(cname, wg, fuel_pct)
                ipgx_row[col_lbl] = amt_str
        country_block_rows.append(ipgx_row)

        for idx_in_block, r_item in enumerate(country_block_rows):
            if idx_in_block > 0:
                r_item["Destination Country"] = ""
            rows.append(r_item)

    return pd.DataFrame(rows)


def generate_tariff_excel(country_name, weight_gms, tariff_df, comp_df, generated_ts, is_all_destinations=False):
    buf = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Complete Tariff Schedule" if is_all_destinations else "Tariff Quote"

    red_fill = PatternFill(start_color="CE2029", end_color="CE2029", fill_type="solid")
    gold_fill = PatternFill(start_color="FFCC00", end_color="FFCC00", fill_type="solid")
    cream_fill = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    dest_fill = PatternFill(start_color="FFF8E7", end_color="FFF8E7", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True, size=10)
    maroon_font = Font(color="8B0000", bold=True, size=10)
    dest_font = Font(color="8B0000", bold=True, size=10)
    thin = Side(style="thin", color="D9C9A3")
    thick_top = Side(style="medium", color="CE2029")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    num_cols = max(len(tariff_df.columns), len(comp_df.columns) if comp_df is not None else 4)
    end_col_letter = openpyxl.utils.get_column_letter(num_cols)

    scope_label = "All Destinations & All Categories (250g, 500g, 1 Kg – 35 Kg)" if is_all_destinations else country_name
    ws.merge_cells(f"A1:{end_col_letter}1")
    ws["A1"] = f"INDIA POST — International Mails Tariff Schedule ({scope_label})"
    ws["A1"].fill = red_fill
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=13)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26

    sub_text = (
        f"Scope: All Destinations & All Categories | Slabs: 250g, 500g, 1 Kg to Max Weight (1 Kg steps) | All Rates Incl. 18% GST | Report Generated on: {generated_ts}"
        if is_all_destinations
        else f"Destination: {country_name} | Weight: {weight_gms} g ({weight_gms/1000:.3f} kg) | All Rates Incl. 18% GST | Report Generated on: {generated_ts}"
    )
    ws.merge_cells(f"A2:{end_col_letter}2")
    ws["A2"] = sub_text
    ws["A2"].fill = gold_fill
    ws["A2"].font = maroon_font
    ws.row_dimensions[2].height = 20

    start_r = 4
    for c_idx, col_name in enumerate(tariff_df.columns, start=1):
        cell = ws.cell(start_r, c_idx, col_name)
        cell.fill = red_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    merge_blocks = []
    block_start_r = None
    for idx_zero, row in enumerate(tariff_df.itertuples(index=False)):
        r_idx = start_r + 1 + idx_zero
        if is_all_destinations:
            dest_val = str(row[0]).strip()
            if dest_val != "":
                if block_start_r is not None and r_idx - 1 >= block_start_r:
                    merge_blocks.append((block_start_r, r_idx - 1))
                block_start_r = r_idx

        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, str(val))
            cell.border = border
            if is_all_destinations and c_idx == 1:
                cell.fill = dest_fill
                cell.font = dest_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                if r_idx % 2 == 1:
                    cell.fill = cream_fill
                cell.alignment = Alignment(horizontal="left" if c_idx in (1, 2) else "center", vertical="center")

    if is_all_destinations and block_start_r is not None:
        final_data_r = start_r + len(tariff_df)
        if final_data_r >= block_start_r:
            merge_blocks.append((block_start_r, final_data_r))

        for m_start, m_end in merge_blocks:
            if m_end > m_start:
                ws.merge_cells(start_row=m_start, start_column=1, end_row=m_end, end_column=1)
            for col_i in range(1, num_cols + 1):
                c_cell = ws.cell(m_start, col_i)
                c_cell.border = Border(left=thin, right=thin, top=thick_top, bottom=thin)
            for col_i in range(1, num_cols + 1):
                b_cell = ws.cell(m_end, col_i)
                b_cell.border = Border(
                    left=thin,
                    right=thin,
                    top=thick_top if m_end == m_start else thin,
                    bottom=thick_top,
                )

    if comp_df is not None and not comp_df.empty:
        comp_start = start_r + len(tariff_df) + 3
        ws.merge_cells(start_row=comp_start - 1, start_column=1, end_row=comp_start - 1, end_column=len(comp_df.columns))
        hdr = ws.cell(comp_start - 1, 1, f"Service-Wise Rate Comparison Chart — {country_name} (Incl. 18% GST)")
        hdr.fill = gold_fill
        hdr.font = maroon_font

        for c_idx, col_name in enumerate(comp_df.columns, start=1):
            cell = ws.cell(comp_start, c_idx, col_name)
            cell.fill = red_fill
            cell.font = white_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for r_idx, row in enumerate(comp_df.itertuples(index=False), start=comp_start + 1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(r_idx, c_idx, str(val))
                cell.border = border
                if r_idx % 2 == 1:
                    cell.fill = cream_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")

    footer_r = ws.max_row + 2
    ws.cell(footer_r, 1, f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001  |  Report Generated on: {generated_ts}").font = maroon_font

    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.row not in (1, 2) and cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(13, min(max_len + 3, 32))

    if is_all_destinations:
        ws.freeze_panes = "E5"

    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_tariff_pdf(country_name, weight_gms, tariff_df, comp_df, generated_ts, is_all_destinations=False, shared_by_name="", shared_by_desg=""):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=14, rightMargin=14, topMargin=16, bottomMargin=16)
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle("IPTitle", parent=styles["Heading1"], fontSize=12.5, textColor=colors.HexColor("#CE2029"), spaceAfter=3)
    sub_style = ParagraphStyle("IPSub", parent=styles["Normal"], fontSize=8.5, textColor=colors.HexColor("#5C4500"), spaceAfter=7)
    sec_style = ParagraphStyle("IPSec", parent=styles["Heading2"], fontSize=10, textColor=colors.HexColor("#9E141B"), spaceBefore=7, spaceAfter=4)
    foot_style = ParagraphStyle("IPFoot", parent=styles["Normal"], fontSize=8, textColor=colors.HexColor("#8B0000"), alignment=1, spaceBefore=8)

    scope_label = "All Destinations & All Categories (250g, 500g, 1 Kg – 35 Kg)" if is_all_destinations else country_name

    sub_line = (
        f"<b>Scope:</b> All Destinations & All Categories (250g, 500g, 1 Kg to Max Weight in 1 Kg steps) &nbsp;|&nbsp; "
        f"All tariffs inclusive of 18% GST &nbsp;|&nbsp; <b>Report Generated on:</b> {generated_ts}"
        if is_all_destinations
        else f"<b>Destination:</b> {country_name} &nbsp;|&nbsp; <b>Weight:</b> {weight_gms} g ({weight_gms/1000:.3f} kg) &nbsp;|&nbsp; "
             f"All tariffs inclusive of 18% GST &nbsp;|&nbsp; <b>Report Generated on:</b> {generated_ts}"
    )

    sender_banner_items = []
    if str(shared_by_name or "").strip():
        sender_banner_items.append(f"SHARED BY: {str(shared_by_name).strip().upper()}")
    if str(shared_by_desg or "").strip():
        sender_banner_items.append(f"DESIGNATION: {str(shared_by_desg).strip().upper()}")

    sender_style = ParagraphStyle(
        "IPSender",
        parent=styles["Normal"],
        fontSize=11.5,
        leading=14.5,
        textColor=colors.HexColor("#8B0000"),
        fontName="Helvetica-Bold",
        spaceAfter=6,
    )

    story = [
        Paragraph(f"INDIA POST — International Mails Tariff Schedule ({scope_label})", title_style),
        Paragraph(sub_line, sub_style),
    ]
    if sender_banner_items:
        sender_tbl = Table(
            [[Paragraph(" &nbsp;&nbsp;|&nbsp;&nbsp; ".join(sender_banner_items), sender_style)]],
            colWidths=[landscape(A4)[0] - 28],
        )
        sender_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF5CC")),
            ("BOX", (0, 0), (-1, -1), 1.2, colors.HexColor("#CE2029")),
            ("LINELEFT", (0, 0), (0, -1), 5, colors.HexColor("#CE2029")),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ]))
        story.append(sender_tbl)
        story.append(Spacer(1, 6))

    avail_w = landscape(A4)[0] - 28

    def build_rl_table_chunk(df_slice, custom_widths=None, font_sz=7.5, merge_dest_col=False):
        c_style = ParagraphStyle("IPCellDyn", parent=styles["Normal"], fontSize=font_sz, leading=font_sz + 1.8)
        dest_style = ParagraphStyle("IPDestDyn", parent=styles["Normal"], fontSize=font_sz + 0.4, leading=font_sz + 2.2, textColor=colors.HexColor("#8B0000"), fontName="Helvetica-Bold", alignment=1)
        h_style = ParagraphStyle("IPHdrDyn", parent=styles["Normal"], fontSize=font_sz, leading=font_sz + 1.8, textColor=colors.white, fontName="Helvetica-Bold")

        data = [[Paragraph(str(c).replace("₹", "Rs."), h_style) for c in df_slice.columns]]
        span_cmds = []
        block_start = None
        for idx_zero, row in enumerate(df_slice.itertuples(index=False)):
            r_num = idx_zero + 1
            row_cells = []
            for c_i, v in enumerate(row):
                txt = str(v).replace("₹", "Rs.")
                if merge_dest_col and c_i == 0:
                    row_cells.append(Paragraph(txt, dest_style) if txt.strip() else "")
                else:
                    row_cells.append(Paragraph(txt, c_style))
            data.append(row_cells)

            if merge_dest_col:
                if str(row[0]).strip() != "":
                    if block_start is not None and r_num - 1 >= block_start:
                        if r_num - 1 > block_start:
                            span_cmds.append(("SPAN", (0, block_start), (0, r_num - 1)))
                        span_cmds.append(("LINEABOVE", (0, block_start), (-1, block_start), 1.1, colors.HexColor("#CE2029")))
                    block_start = r_num

        if merge_dest_col and block_start is not None:
            last_r = len(data) - 1
            if last_r > block_start:
                span_cmds.append(("SPAN", (0, block_start), (0, last_r)))
            span_cmds.append(("LINEABOVE", (0, block_start), (-1, block_start), 1.1, colors.HexColor("#CE2029")))
            span_cmds.append(("LINEBELOW", (0, last_r), (-1, last_r), 1.1, colors.HexColor("#CE2029")))

        col_w = custom_widths if custom_widths else ([avail_w / len(df_slice.columns)] * len(df_slice.columns))
        tbl = Table(data, colWidths=col_w, repeatRows=1)
        base_style = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#CE2029")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FFFDF5")]),
            ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#D9C9A3")),
            ("LINEABOVE", (0, 0), (-1, 0), 2, colors.HexColor("#FFCC00")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]
        if merge_dest_col:
            base_style.append(("BACKGROUND", (0, 1), (0, -1), colors.HexColor("#FFF8E7")))
            base_style.extend(span_cmds)
        tbl.setStyle(TableStyle(base_style))
        return tbl

    if is_all_destinations:
        id_cols = ["Destination Country", "Product / Service Category", "Service Status", "Max Weight"]
        all_slab_cols = [c for c in tariff_df.columns if c not in id_cols]
        part1_slabs = all_slab_cols[:19]
        part2_slabs = all_slab_cols[19:]

        story.append(Paragraph("Part 1: Weight Slabs 250g, 500g & 1 Kg to 17 Kg (Incl. 18% GST)", sec_style))
        df_p1 = tariff_df[id_cols + part1_slabs]
        w_p1 = [avail_w * 0.11, avail_w * 0.13, avail_w * 0.06, avail_w * 0.05] + [(avail_w * 0.65) / len(part1_slabs)] * len(part1_slabs)
        story.append(build_rl_table_chunk(df_p1, custom_widths=w_p1, font_sz=5.6, merge_dest_col=True))

        story.append(Spacer(1, 10))
        story.append(Paragraph("Part 2: Weight Slabs 18 Kg to 35 Kg (Incl. 18% GST)", sec_style))
        df_p2 = tariff_df[id_cols + part2_slabs]
        w_p2 = [avail_w * 0.11, avail_w * 0.13, avail_w * 0.06, avail_w * 0.05] + [(avail_w * 0.65) / len(part2_slabs)] * len(part2_slabs)
        story.append(build_rl_table_chunk(df_p2, custom_widths=w_p2, font_sz=5.6, merge_dest_col=True))
    else:
        story.append(build_rl_table_chunk(tariff_df, font_sz=8.2))
        if comp_df is not None and not comp_df.empty:
            story.append(Spacer(1, 8))
            story.append(Paragraph(f"Service-Wise Rate Comparison Chart — {country_name} (Incl. 18% GST)", sec_style))
            story.append(build_rl_table_chunk(comp_df, font_sz=8.0))

    story.append(
        Paragraph(
            f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001 &nbsp;|&nbsp; Report Generated on: {generated_ts}",
            foot_style,
        )
    )
    doc.build(story)
    buf.seek(0)
    return buf.getvalue()


def build_whatsapp_quote_message(country_name, weight_gms, tariff_df, generated_ts):
    """Builds a clean, WhatsApp-formatted text summary of the postage quote (Option 1)."""
    lines = [
        "*INDIA POST — International Mails Tariff Quote*",
        f"*Destination:* {country_name}",
        f"*Weight:* {weight_gms} g ({weight_gms / 1000:.3f} kg)",
        "----------------------------------------",
    ]
    has_max_wt = "Max Weight" in tariff_df.columns
    has_fuel_pct = "Fuel Surcharge % (IPGX Only)" in tariff_df.columns
    for _, row in tariff_df.iterrows():
        svc = str(row["Product / Service Category"]).strip()
        postage_col = "Final Postage" if "Final Postage" in tariff_df.columns else "Final Postage (Incl. 18% GST)"
        postage = str(row[postage_col]).strip()
        suffix_parts = []
        if has_max_wt:
            max_wt = str(row["Max Weight"]).strip()
            if max_wt and max_wt != "—":
                suffix_parts.append(f"Max: {max_wt}")
        if has_fuel_pct:
            fuel_lbl = str(row["Fuel Surcharge % (IPGX Only)"]).strip()
            if fuel_lbl and fuel_lbl != "—":
                suffix_parts.append(f"IPGX Fuel: {fuel_lbl}")
        suffix = f" ({', '.join(suffix_parts)})" if suffix_parts else ""
        lines.append(f"• *{svc}*: {postage}{suffix}")
    lines.extend([
        "----------------------------------------",
        "_All tariffs are inclusive of 18% GST._",
        f"_Generated on: {generated_ts}_",
        "_International Business Centre, O/o The Director, Foreign Post, Chennai 600001_",
    ])
    return "\n".join(lines)


def render_whatsapp_pdf_share_button(pdf_bytes, filename, title_text, share_body_text, btn_id="sharePdfBtn", button_label="📤 Share PDF File (Mobile / Edge)"):
    """Renders an HTML/JS button using Web Share Level 2 API (navigator.share) to share the actual PDF file via WhatsApp/OS share sheet (Option 2)."""
    b64_pdf = base64.b64encode(pdf_bytes).decode("ascii")
    safe_fn = json.dumps(filename)
    safe_title = json.dumps(title_text)
    safe_text = json.dumps(share_body_text)
    status_id = f"{btn_id}_status"

    html_snippet = f"""
    <div style="font-family: sans-serif; margin-top: 2px;">
        <button id="{btn_id}" style="
            width: 100%; padding: 9px 14px; background-color: #128C7E; color: #FFFFFF;
            border: 2px solid #FFCC00; border-radius: 6px; font-weight: 700; font-size: 13.5px;
            cursor: pointer; display: flex; align-items: center; justify-content: center; gap: 6px;
        ">
            {button_label}
        </button>
        <div id="{status_id}" style="font-size: 11px; color: #5C4500; margin-top: 3px; text-align: center;"></div>
    </div>
    <script>
        document.getElementById("{btn_id}").addEventListener("click", async () => {{
            const statusEl = document.getElementById("{status_id}");
            try {{
                const byteChars = atob("{b64_pdf}");
                const byteNumbers = new Array(byteChars.length);
                for (let i = 0; i < byteChars.length; i++) {{
                    byteNumbers[i] = byteChars.charCodeAt(i);
                }}
                const byteArray = new Uint8Array(byteNumbers);
                const pdfFile = new File([byteArray], {safe_fn}, {{ type: "application/pdf" }});

                if (navigator.canShare && navigator.canShare({{ files: [pdfFile] }})) {{
                    await navigator.share({{
                        files: [pdfFile],
                        title: {safe_title},
                        text: {safe_text}
                    }});
                    statusEl.textContent = "Share sheet opened.";
                }} else {{
                    // Fallback: download the PDF automatically if browser doesn't support direct file sharing
                    const url = URL.createObjectURL(pdfFile);
                    const a = document.createElement("a");
                    a.href = url;
                    a.download = {safe_fn};
                    document.body.appendChild(a);
                    a.click();
                    a.remove();
                    URL.revokeObjectURL(url);
                    statusEl.textContent = "Browser doesn't support direct file share — PDF downloaded so you can attach it in WhatsApp.";
                }}
            }} catch (err) {{
                if (err && err.name !== "AbortError") {{
                    statusEl.textContent = "Unable to open share sheet: " + err.message;
                }}
            }}
        }});
    </script>
    """
    components.html(html_snippet, height=68)


@st.cache_data(show_spinner=False)
def get_cached_complete_tariff_bundle(df_countries, df_avail, fuel_pct, bucket_ts):
    complete_df = build_complete_tariff_schedule_df(df_countries, df_avail, fuel_pct)
    xlsx_b = generate_tariff_excel("All_Destinations", 0, complete_df, None, bucket_ts, is_all_destinations=True)
    csv_b = complete_df.to_csv(index=False).encode("utf-8-sig")
    pdf_b = generate_tariff_pdf("All_Destinations", 0, complete_df, None, bucket_ts, is_all_destinations=True) if HAS_REPORTLAB else None
    return xlsx_b, csv_b, pdf_b


def render_all_categories_tariff_export_bar(df_countries, df_avail, fuel_pct, key_prefix):
    """Renders on-demand Excel, CSV, and PDF download buttons for the complete multi-slab postal tariff across all destinations & categories."""
    st.divider()
    st.markdown("#### 📦 Download Complete Postal Tariff (All Destinations & All Categories: 250g, 500g, 1 Kg – Max Weight)")
    st.caption(
        f"Exports the complete tariff schedule across all {len(df_countries)} destinations and all 5 postal categories "
        "(EMS Documents, EMS Merchandise, Air Parcel, ITPS, and IPGX) for 250g, 500g, 1 Kg, and every 1 Kg step up to the maximum weight."
    )
    ready_flag_key = f"{key_prefix}_complete_ready"
    if not st.session_state.get(ready_flag_key, False):
        if st.button("⚡ Generate Complete Tariff Files (Excel, CSV & PDF)", key=f"{key_prefix}_gen_btn"):
            st.session_state[ready_flag_key] = True
            st.rerun()
        return

    with st.spinner("Preparing Complete Tariff files..."):
        ts_now = get_ist_timestamp()
        all_excel_bytes, all_csv_bytes, all_pdf_bytes = get_cached_complete_tariff_bundle(df_countries, df_avail, fuel_pct, ts_now)

    b1, b2, b3 = st.columns(3)
    with b1:
        st.download_button(
            label="📥 Download Complete Tariff (Excel .xlsx)",
            data=all_excel_bytes,
            file_name="India_Post_Complete_Tariff_All_Destinations_250g_to_Max.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"{key_prefix}_complete_xlsx",
        )
    with b2:
        st.download_button(
            label="📊 Download Complete Tariff (CSV .csv)",
            data=all_csv_bytes,
            file_name="India_Post_Complete_Tariff_All_Destinations_250g_to_Max.csv",
            mime="text/csv",
            use_container_width=True,
            key=f"{key_prefix}_complete_csv",
        )
    with b3:
        if HAS_REPORTLAB and all_pdf_bytes is not None:
            st.download_button(
                label="📄 Download Complete Tariff (PDF .pdf)",
                data=all_pdf_bytes,
                file_name="India_Post_Complete_Tariff_All_Destinations_250g_to_Max.pdf",
                mime="application/pdf",
                use_container_width=True,
                key=f"{key_prefix}_complete_pdf",
            )
        else:
            st.info("Add `reportlab` to `requirements.txt` for PDF.")


@st.cache_data(show_spinner=False)
def load_data_cached(path, mtime):
    lk = pd.read_excel(path, sheet_name="LookupLists").iloc[:, 4:17].dropna(subset=["Country_Name"]).copy()
    av = pd.read_excel(path, sheet_name="Service Availability Master", header=3).dropna(subset=["Country / Destination"]).copy()
    dl = pd.read_excel(path, sheet_name="Delay in Delivery List", header=3).dropna(subset=["Country / Destination ▼"]).copy()
    return lk, av, dl


def load_data(path):
    mtime = os.path.getmtime(path) if os.path.exists(path) else 0
    return load_data_cached(path, mtime)


def save_avail(path, df_u):
    if not os.path.exists(path):
        load_data_cached.clear()
        return
    wb = openpyxl.load_workbook(path)
    ws = wb["Service Availability Master"]
    rmap = {str(ws.cell(r, 2).value).strip(): r for r in range(5, ws.max_row + 1) if ws.cell(r, 2).value}
    for _, row in df_u.iterrows():
        cn = str(row["Country / Destination"]).strip()
        if cn in rmap:
            r = rmap[cn]
            ws.cell(r, 3).value, ws.cell(r, 5).value, ws.cell(r, 7).value, ws.cell(r, 9).value = row.iloc[2], row.iloc[4], row.iloc[6], row.iloc[8]
    wb.save(path)
    load_data_cached.clear()


def save_delays(path, df_u):
    if not os.path.exists(path):
        load_data_cached.clear()
        return
    wb = openpyxl.load_workbook(path)
    ws = wb["Delay in Delivery List"]
    for r in range(5, 155):
        for c in range(2, 7):
            ws.cell(r, c).value = None
    clean = df_u.dropna(subset=["Country / Destination ▼"]).reset_index(drop=True)
    for idx, row in clean.iterrows():
        if idx >= 150:
            break
        r = idx + 5
        ws.cell(r, 2).value = row["Country / Destination ▼"]
        ws.cell(r, 3).value = row.get("Affected Product / Category ▼", "All Categories") or "All Categories"
        ws.cell(r, 4).value = row.get("Delay Status ▼", "Active Delay") or "Active Delay"
        ws.cell(r, 5).value = row.get("Reason / Operational Remarks", "")
        dv = row.get("Est. Delay (Days)")
        ws.cell(r, 6).value = int(dv) if pd.notna(dv) and str(dv).strip() != "" else None
    wb.save(path)
    load_data_cached.clear()


@st.dialog("🚫 Service Not Available", width="small")
def popup_unavail(country_name, unavail_list):
    items = "".join(f"<li style='margin:3px 0;'><strong>{s}</strong></li>" for s in unavail_list)
    st.markdown(
        f'<div style="background:#FCE8E6;border:1.5px solid #CE2029;border-left:5px solid #CE2029;padding:10px 14px;border-radius:6px;color:#8B0000;font-size:0.9rem;margin-bottom:10px;">'
        f'<div style="font-weight:800;color:#CE2029;margin-bottom:4px;">Destination: {country_name}</div>'
        f'<div>No service available for:</div><ul style="margin:6px 0 2px 18px;padding:0;">{items}</ul></div>',
        unsafe_allow_html=True,
    )
    if st.button("OK", key="ok_unavail", use_container_width=True):
        st.session_state.pending_unavail_popup = False
        st.rerun()


@st.dialog("⚠️ Delay in Delivery Alert", width="small")
def popup_delay(country_name, delay_df):
    items = ""
    for _, d in delay_df.iterrows():
        rsn = d["Reason / Operational Remarks"] if pd.notna(d["Reason / Operational Remarks"]) and str(d["Reason / Operational Remarks"]).strip() else "Operational transit delay"
        dy = f" (~{int(d['Est. Delay (Days)'])} days)" if pd.notna(d["Est. Delay (Days)"]) else ""
        items += f"<li style='margin:4px 0;'><strong>{d['Affected Product / Category ▼']}:</strong> {rsn}{dy}</li>"
    st.markdown(
        f'<div style="background:#FFFDF0;border:1.5px solid #FFCC00;border-left:5px solid #CE2029;padding:10px 14px;border-radius:6px;color:#5C4500;font-size:0.9rem;margin-bottom:10px;">'
        f'<div style="font-weight:800;color:#9E141B;margin-bottom:4px;">Destination: {country_name}</div>'
        f'<div>Delay in delivery reported for:</div><ul style="margin:6px 0 2px 18px;padding:0;">{items}</ul></div>',
        unsafe_allow_html=True,
    )
    if st.button("OK", key="ok_delay", use_container_width=True):
        st.session_state.pending_delay_popup = False
        st.rerun()


if not os.path.exists(EXCEL_FILE):
    st.error(f"Missing workbook `{EXCEL_FILE}` in the app folder. Place your tariff workbook there to load all destination rates.")
    render_footer()
    st.stop()

df_countries, df_avail, df_delay = load_data(EXCEL_FILE)
excel_country_list = sorted(df_countries["Country_Name"].unique().tolist())
init_routing_db(excel_country_list)
country_list = get_all_destinations_list(excel_country_list)

role = st.session_state.authenticated_role
is_cust, is_pa, is_fpo, is_sup = role == "Marketing Executive", role == "Booking Counter PA", role == "FPO User", role == "Super user"

bl, br = st.columns([4, 1])
with bl:
    st.markdown(
        f'<div style="background:#FFFDF2;border:1.5px solid #FFCC00;border-left:6px solid #CE2029;padding:8px 14px;border-radius:6px;color:#8B0000;font-weight:700;margin-bottom:10px;">'
        f'👤 Logged in as: <span style="color:#CE2029;">{role}</span></div>',
        unsafe_allow_html=True,
    )
with br:
    if st.button("🚪 Switch User / Logout", use_container_width=True):
        clear_login_session()
        st.rerun()

if is_cust:
    tab_calc, tab_om_cust = st.tabs(["🧮 Postage Calculator & Rate Comparison", "📜 O.M. and Notifications"])
elif is_pa:
    tab_calc, tab_pa, tab_om_pa = st.tabs(["🧮 Counter Postage & Status", "📋 Active Delay Watchlist", "📜 O.M. and Notifications"])
elif is_fpo:
    tab_calc, tab_fpo, tab_fpo_routing, tab_fpo_handover, tab_om_fpo = st.tabs([
        "🧮 Postage & Service Status",
        "🛃 FPO Delay Watchlist Manager",
        "✈️ Routing",
        "📊 Airline Handover Dashboard",
        "📜 O.M. and Notifications",
    ])
else:
    tab_calc, tab_admin, tab_sup_handover, tab_om_sup = st.tabs([
        "🧮 Postage & Service Status",
        "🔐 Super user Admin Panel",
        "📊 Airline Handover Dashboard",
        "📜 O.M. and Notifications",
    ])

with tab_calc:
    render_latest_om_banner(key_prefix="calc_top_om")
    fuel_pct = get_ipgx_fuel()
    c1, c2, c3 = st.columns([2, 1.2, 1])
    with c1:
        def_idx = country_list.index("United States of America") if "United States of America" in country_list else 0
        sel_country = st.selectbox("1. Select Destination Country", country_list, index=def_idx)
    with c2:
        wt_gms = st.number_input("2. Enter Weight (Grams)", min_value=1, max_value=300000, value=1000, step=50)
    with c3:
        st.metric("Equivalent Weight", f"{wt_gms / 1000:.3f} kg")

    tariff_master_df = sync_and_load_tariff_master(EXCEL_FILE, df_countries, df_avail, country_list)
    trow = tariff_master_df[tariff_master_df["Destination"] == sel_country].iloc[0]
    services = [
        {"name": "EMS Speed Post — Documents", "avail": trow["EMS_Doc_Avail"], "base": trow["EMS_Doc_First"], "addl": trow["EMS_Doc_Add"], "max_kg": trow["EMS_Doc_MaxKg"], "slab_g": 250},
        {"name": "EMS Speed Post — Merchandise", "avail": trow["EMS_Mer_Avail"], "base": trow["EMS_Mer_First"], "addl": trow["EMS_Mer_Add"], "max_kg": trow["EMS_Mer_MaxKg"], "slab_g": 250},
        {"name": "International Air Parcel", "avail": trow["AP_Avail"], "base": trow["AP_First"], "addl": trow["AP_Add"], "max_kg": trow["AP_MaxKg"], "slab_g": 250},
        {"name": "International Tracked Packet (ITPS)", "avail": trow["ITPS_Avail"], "base": trow["ITPS_First"], "addl": trow["ITPS_Add"], "max_kg": trow["ITPS_MaxKg"], "slab_g": 50},
        {"name": "Registered Letter", "avail": trow["RegLetter_Avail"], "base": trow["RegLetter_First"], "addl": trow["RegLetter_Add"], "max_kg": trow["RegLetter_MaxKg"], "slab_g": int(trow["RegLetter_SlabG"] or 20)},
    ]

    unavail_list = [s["name"] for s in services if str(s["avail"]).strip() != "Yes" or pd.isna(s["max_kg"]) or s["max_kg"] <= 0]
    act_delays = df_delay[(df_delay["Country / Destination ▼"] == sel_country) & (df_delay["Delay Status ▼"] == "Active Delay")]

    if "last_alerted_country" not in st.session_state:
        st.session_state.last_alerted_country = None
        st.session_state.pending_unavail_popup = False
        st.session_state.pending_delay_popup = False

    if st.session_state.last_alerted_country != sel_country:
        st.session_state.last_alerted_country = sel_country
        st.session_state.pending_unavail_popup = len(unavail_list) > 0
        st.session_state.pending_delay_popup = not act_delays.empty

    if st.session_state.pending_unavail_popup and unavail_list:
        popup_unavail(sel_country, unavail_list)
    elif st.session_state.pending_delay_popup and not act_delays.empty:
        popup_delay(sel_country, act_delays)

    if not act_delays.empty:
        for _, d in act_delays.iterrows():
            dy = f" (~{int(d['Est. Delay (Days)'])} days)" if pd.notna(d["Est. Delay (Days)"]) else ""
            st.markdown(
                f'<div style="background:#FCE8E6;border:2px solid #CE2029;border-left:8px solid #CE2029;padding:12px 16px;border-radius:6px;margin:12px 0;color:#8B0000;font-weight:600;">'
                f'⚠️ <strong>DELAY IN DELIVERY ALERT ({sel_country.upper()})</strong> — <strong>Category:</strong> {d["Affected Product / Category ▼"]} | <strong>Reason:</strong> {d["Reason / Operational Remarks"]}{dy}</div>',
                unsafe_allow_html=True,
            )
    else:
        st.markdown(
            f'<div style="background:#FFFDF0;border:1px solid #FFCC00;border-left:8px solid #FFCC00;padding:10px 16px;border-radius:6px;margin:12px 0;color:#5C4500;font-weight:600;">'
            f'✅ <strong>NO DELAY ALERT:</strong> Normal transit schedule active for <strong>{sel_country}</strong>.</div>',
            unsafe_allow_html=True,
        )

    results = []
    for s in services:
        active = str(s["avail"]).strip() == "Yes"
        mkg = s["max_kg"]
        cdel = not act_delays[act_delays["Affected Product / Category ▼"].isin(["All Categories", s["name"]])].empty
        if not active:
            st_t, dl_t, wt_t, pg_t = "Not Available / Suspended", "—", "Service Inactive", "Service Unavailable"
        elif s["name"] == "Registered Letter":
            _, wt_t, pg_t, _ = calc_registered_letter(sel_country, wt_gms, s["base"], s["addl"], s["slab_g"], mkg)
            st_t = "Available"
            dl_t = "⚠️ Delay in Delivery" if cdel else "On Time Delivery"
        elif mkg == 0:
            st_t, dl_t, wt_t, pg_t = "Available", ("⚠️ Delay in Delivery" if cdel else "On Time Delivery"), "No Tariff Defined", "No Tariff Defined"
        elif wt_gms > int(mkg * 1000):
            st_t, dl_t, wt_t, pg_t = "Available", ("⚠️ Delay in Delivery" if cdel else "On Time Delivery"), f"Exceeds Max ({int(mkg)} Kg)", "Exceeds Max Weight"
        else:
            st_t, dl_t, wt_t = "Available", ("⚠️ Delay in Delivery" if cdel else "On Time Delivery"), "Within Limit"
            slabs = max(1, math.ceil(wt_gms / s["slab_g"]))
            pg_t = f"₹ {round(s['base'] + (slabs - 1) * s['addl'], 2):,.2f}"
        results.append({
            "Product / Service Category": s["name"], "Master Service Status": st_t, "Delivery Performance": dl_t,
            "Weight Check": wt_t, "Final Postage (Incl. 18% GST)": pg_t,
            "Fuel Surcharge % (IPGX Only)": "—",
            "Base / Slab (Incl. GST)": f"₹ {s['base']:,.2f}" if mkg > 0 else "—",
            "Addl. Slab / Fuel (Incl. GST)": f"₹ {s['addl']:,.2f}" if mkg > 0 else "—",
            "Max Weight": f"{mkg:g} Kg" if mkg > 0 else "—",
        })

    icov, istat, iwt, ibase, ifuel, ifinal = calc_ipgx(sel_country, wt_gms, fuel_pct)
    idel = not act_delays[act_delays["Affected Product / Category ▼"].isin(["All Categories", "India Post Global Express (IPGX)"])].empty
    results.append({
        "Product / Service Category": "India Post Global Express (IPGX)", "Master Service Status": istat,
        "Delivery Performance": "—" if not icov else ("⚠️ Delay in Delivery" if idel else "On Time Delivery"),
        "Weight Check": iwt, "Final Postage (Incl. 18% GST)": ifinal,
        "Fuel Surcharge % (IPGX Only)": f"{fuel_pct:.1f}%" if icov else "—",
        "Base / Slab (Incl. GST)": ibase, "Addl. Slab / Fuel (Incl. GST)": ifuel, "Max Weight": "300 Kg" if icov else "—",
    })

    st.subheader("Calculated Postage & Service Status")
    full_df = pd.DataFrame(results)
    me_name_cur = st.session_state.get("me_name", "").strip() if is_cust else ""
    me_desg_cur = (st.session_state.get("me_designation", "Marketing Executive") or "Marketing Executive").strip() if is_cust else ""

    comp_chart_df = build_comparison(sel_country, services, fuel_pct)

    if is_cust:
        cust_rows = []
        for _, r_item in full_df.iterrows():
            cat_lbl = str(r_item["Product / Service Category"])
            pg_raw = str(r_item["Final Postage (Incl. 18% GST)"])
            if cat_lbl == "India Post Global Express (IPGX)" and icov:
                pg_disp = f"{pg_raw} (Inclusive of 18% GST | Fuel Surcharge: {fuel_pct:.1f}%)"
            else:
                pg_disp = f"{pg_raw} (Inclusive of 18% GST)" if pg_raw.startswith("₹") else pg_raw
            cust_rows.append({
                "Product / Service Category": cat_lbl,
                "Final Postage": pg_disp,
            })
        export_tariff_df = pd.DataFrame(cust_rows)
        st.dataframe(export_tariff_df, use_container_width=True, hide_index=True)

        st.markdown(f"#### 📊 Service-Wise Rate Comparison Chart — {sel_country} (Incl. 18% GST)")
        st.dataframe(comp_chart_df, use_container_width=True, hide_index=True)

        export_comp_df = comp_chart_df
        extra_slabs_df = comp_chart_df
        st.caption(f"Marketing Executive View • All postage rates are inclusive of 18% GST • IPGX Fuel Surcharge: {fuel_pct:.1f}%.")
    else:
        export_tariff_df = full_df
        export_comp_df = comp_chart_df
        extra_slabs_df = comp_chart_df
        st.dataframe(full_df, use_container_width=True, hide_index=True)
        st.markdown(f"#### 📊 Service-Wise Rate Comparison Chart — {sel_country} (Incl. 18% GST)")
        st.dataframe(comp_chart_df, use_container_width=True, hide_index=True)
        st.caption(f"Staff View ({role}) • Active IPGX Weekly Fuel Surcharge Applied: {fuel_pct:.1f}% (Configured by Super user).")

    # 1. Particular Weight Quote Export (Excel, CSV & PDF)
    st.markdown(f"#### 🧾 Download & Share Quote for Selected Destination & Weight ({sel_country} — {wt_gms} g)")
    generated_ts = get_ist_timestamp()
    safe_country = sel_country.replace(" ", "_")
    excel_bytes = generate_tariff_excel(sel_country, wt_gms, export_tariff_df, export_comp_df, generated_ts)
    csv_bytes = export_tariff_df.to_csv(index=False).encode("utf-8-sig")
    pdf_bytes = (
        generate_tariff_pdf(
            sel_country,
            wt_gms,
            export_tariff_df,
            export_comp_df,
            generated_ts,
            shared_by_name=me_name_cur,
            shared_by_desg=me_desg_cur,
        )
        if HAS_REPORTLAB
        else None
    )

    dl1, dl2, dl3 = st.columns(3)
    with dl1:
        st.download_button(
            label="📥 Download Quote as Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"India_Post_Tariff_{safe_country}_{wt_gms}g.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with dl2:
        st.download_button(
            label="📊 Download Quote as CSV (.csv)",
            data=csv_bytes,
            file_name=f"India_Post_Tariff_{safe_country}_{wt_gms}g.csv",
            mime="text/csv",
            use_container_width=True,
        )
    with dl3:
        if HAS_REPORTLAB and pdf_bytes is not None:
            st.download_button(
                label="📄 Download Quote as PDF (.pdf)",
                data=pdf_bytes,
                file_name=f"India_Post_Tariff_{safe_country}_{wt_gms}g.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        else:
            st.info("Add `reportlab` to `requirements.txt` to enable PDF export.")

    # WhatsApp Sharing Section (Option 1: One-Click Formatted Text Quote + All Destinations Share + Option 2: Native PDF File Share Sheet)
    if is_cust:
        me_c1, me_c2 = st.columns(2)
        with me_c1:
            st.text_input("Executive / User Name", value=me_name_cur or "Guest", disabled=True, key="calc_me_name_ro")
        with me_c2:
            st.text_input("Designation", value=me_desg_cur or "Guest", disabled=True, key="calc_me_desg_ro")

    wa_col1, wa_col2, wa_col3, wa_col4 = st.columns([1.3, 1.2, 1.2, 1.2])
    with wa_col1:
        cust_mobile = st.text_input(
            "Customer WhatsApp Mobile (Optional, 10 digits)",
            placeholder="e.g., 9840012345",
            max_chars=12,
            key="wa_cust_mobile",
        )
    wa_text = build_whatsapp_quote_message(sel_country, wt_gms, export_tariff_df, generated_ts)
    if not extra_slabs_df.empty:
        extra_lines = ["", "*Service-Wise Rate Comparison Chart (Incl. 18% GST):*"]
        for _, er_row in extra_slabs_df.iterrows():
            w_lbl = str(er_row["Weight Slab"]).strip()
            parts = []
            for col_name in ["IPGX", "EMS", "ITPS", "Air Parcel", "Registered Letter"]:
                if col_name in extra_slabs_df.columns:
                    val = str(er_row[col_name]).strip()
                    if val and val != "—":
                        parts.append(f"{col_name}: {val}")
            if parts:
                extra_lines.append(f"• *{w_lbl}*: " + " | ".join(parts))
        wa_text = wa_text + "\n" + "\n".join(extra_lines)

    if is_cust:
        sender_lines = ["----------------------------------------"]
        if me_name_cur:
            sender_lines.append(f"*SHARED BY: {me_name_cur.upper()}*")
        sender_lines.append(f"*DESIGNATION: {me_desg_cur.upper()}*")
        wa_text = wa_text + "\n" + "\n".join(sender_lines)

    encoded_wa_text = urllib.parse.quote(wa_text)
    digits_only = "".join(ch for ch in cust_mobile if ch.isdigit())
    if len(digits_only) == 10:
        wa_base_url = f"https://wa.me/91{digits_only}"
    elif len(digits_only) > 10:
        wa_base_url = f"https://wa.me/{digits_only}"
    else:
        wa_base_url = "https://wa.me/"
    wa_url = f"{wa_base_url}?text={encoded_wa_text}"

    all_dest_wa_msg = build_all_destinations_whatsapp_message(
        all_dest_list=country_list,
        tariff_master_df=tariff_master_df,
        df_avail_in=df_avail,
        df_delay_in=df_delay,
        wt_gms=wt_gms,
        fuel_pct_val=fuel_pct,
        is_customer_view=bool(is_cust),
        shared_by_name=me_name_cur,
        shared_by_desg=me_desg_cur,
        gen_ts=generated_ts,
    )
    all_dest_wa_url = f"{wa_base_url}?text={urllib.parse.quote(all_dest_wa_msg)}"

    with wa_col2:
        st.write("")
        st.write("")
        st.link_button(
            "💬 Share Quote (WA)",
            url=wa_url,
            use_container_width=True,
        )

    with wa_col3:
        st.write("")
        st.write("")
        st.link_button(
            "🌍 Share All Destinations",
            url=all_dest_wa_url,
            use_container_width=True,
        )

    with wa_col4:
        st.write("")
        if HAS_REPORTLAB and pdf_bytes is not None:
            _me_share_note = f" | Shared by {me_name_cur} (Marketing Executive)" if me_name_cur else ""
            render_whatsapp_pdf_share_button(
                pdf_bytes=pdf_bytes,
                filename=f"India_Post_Tariff_{safe_country}_{wt_gms}g.pdf",
                title_text=f"India Post Tariff Quote - {sel_country} ({wt_gms}g)",
                share_body_text=f"India Post International Tariff Quote for {sel_country} ({wt_gms} g){_me_share_note}",
            )
        else:
            st.caption("Enable `reportlab` for PDF file share.")

    render_all_categories_tariff_export_bar(
        df_countries,
        df_avail,
        fuel_pct,
        key_prefix="calc_tab_me" if is_cust else "calc_tab",
    )

cat_opts = ["All Categories", "EMS Speed Post — Documents", "EMS Speed Post — Merchandise", "International Air Parcel", "International Tracked Packet (ITPS)", "India Post Global Express (IPGX)"]

if is_pa:
    with tab_pa:
        st.subheader("Active Delay in Delivery Watchlist")
        act_only = df_delay[df_delay["Delay Status ▼"] == "Active Delay"]
        if act_only.empty:
            st.success("No active delivery delays reported.")
        else:
            st.dataframe(act_only[["Country / Destination ▼", "Affected Product / Category ▼", "Delay Status ▼", "Reason / Operational Remarks", "Est. Delay (Days)"]], use_container_width=True, hide_index=True)
        render_all_categories_tariff_export_bar(df_countries, df_avail, fuel_pct, key_prefix="pa_tab")

    with tab_om_pa:
        render_om_notifications_card(allow_delete=False, key_prefix="pa_om")

if is_cust:
    with tab_om_cust:
        render_om_notifications_card(allow_delete=False, key_prefix="cust_om")

if is_fpo:
    with tab_fpo:
        st.subheader("FPO Operations — Delay in Delivery Watchlist")
        with st.form("fpo_delay_form", clear_on_submit=True):
            f1, f2, f3, f4 = st.columns([1.8, 1.8, 2.2, 1])
            dc = f1.selectbox("Destination Country", country_list)
            dcat = f2.selectbox("Affected Category", cat_opts)
            drsn = f3.text_input("Reason / Operational Remarks", placeholder="e.g., Customs hold")
            ddys = f4.number_input("Est. Delay (Days)", min_value=1, max_value=90, value=7)
            if st.form_submit_button("➕ Add Active Delay Alert"):
                nr = pd.DataFrame([{"Sl. No.": len(df_delay) + 1, "Country / Destination ▼": dc, "Affected Product / Category ▼": dcat, "Delay Status ▼": "Active Delay", "Reason / Operational Remarks": drsn, "Est. Delay (Days)": ddys}])
                save_delays(EXCEL_FILE, pd.concat([df_delay, nr], ignore_index=True))
                st.session_state.last_alerted_country = None
                st.rerun()
        ed_cols = ["Country / Destination ▼", "Affected Product / Category ▼", "Delay Status ▼", "Reason / Operational Remarks", "Est. Delay (Days)"]
        ed_df = st.data_editor(df_delay[ed_cols], num_rows="dynamic", use_container_width=True, key="fpo_ed")
        if st.button("💾 Save Delay Watchlist Changes"):
            save_delays(EXCEL_FILE, ed_df)
            st.session_state.last_alerted_country = None
            st.success("Saved!")
            st.rerun()
        with open(EXCEL_FILE, "rb") as fx:
            st.download_button("📥 Download Updated Master Excel (.xlsx)", data=fx, file_name=EXCEL_FILE, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        render_all_categories_tariff_export_bar(df_countries, df_avail, fuel_pct, key_prefix="fpo_delay_tab")

    with tab_fpo_routing:
        st.subheader("✈️ International Mail Routing & Airline Connectivity")
        routing_df = load_routing_data(country_list)
        leg_master_df = load_leg_master()

        # 1. Quick Single-Destination Routing Lookup SHOWN FIRST
        st.markdown("#### 🔎 Check Routing by Destination Country")
        dest_only_list = sorted(routing_df["Destination"].dropna().unique().tolist())
        def_r_idx = dest_only_list.index("United States of America") if "United States of America" in dest_only_list else 0
        quick_dest = st.selectbox(
            "Select Destination Country to View Routing",
            dest_only_list,
            index=def_r_idx,
            key="fpo_quick_dest_lookup",
        )
        q_row = routing_df[routing_df["Destination"] == quick_dest].iloc[0]
        qd_c1, qd_c2, qd_c3 = st.columns(3)
        qd_c1.metric("Connectivity Type", str(q_row["Connectivity Type"]))
        qd_c2.metric("Routing Pathway", str(q_row["Routing Classification"]))
        qd_c3.metric("Transit / Suspension", str(q_row["Transit Country"]) if q_row["Connectivity Type"] == "Transit via Other Country" else (str(q_row["Suspension Type"]) if q_row["Connectivity Type"] == "Suspended" else str(q_row["Direct / Ramp Option"])))
        st.dataframe(
            pd.DataFrame([{
                "Destination": q_row["Destination"],
                "Connectivity Type": q_row["Connectivity Type"],
                "Routing Classification": q_row["Routing Classification"],
                "Direct / Ramp Option": q_row["Direct / Ramp Option"],
                "Transit Country": q_row["Transit Country"],
                "Transit Type": q_row["Transit Type"],
                "Suspension Type": q_row["Suspension Type"],
                "LEG 1 Airline & Sector": q_row["LEG 1 Airline & Sector"],
                "LEG 2 Airline & Sector": q_row["LEG 2 Airline & Sector"],
                "Remarks": q_row["Remarks"],
                "Last Updated": q_row["Last Updated"],
            }]),
            use_container_width=True,
            hide_index=True,
        )

        st.divider()

        kpis, summary_df, tc_counts_df = build_routing_summary_dashboard(routing_df)

        fpo_last_db_ts = get_latest_routing_db_timestamp(routing_df)
        st.caption(f"🕒 **Routing Database Last Updated:** `{fpo_last_db_ts}`")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Destinations", f"{kpis['total']}")
        m2.metric("Direct / Ramp Connectivity", f"{kpis['direct']}")
        m3.metric("Transit via Other Country", f"{kpis['transit']}")
        m4.metric("Suspended Routes", f"{kpis['suspended']}")

        g1, g2, g3 = st.columns(3)
        g1.metric("🛫 Via Mumbai (BOM)", f"{kpis['via_bom']}")
        g2.metric("🛫 Via Delhi (DEL)", f"{kpis['via_del']}")
        g3.metric("🛫 Via Bangalore (BLR)", f"{kpis['via_blr']}")

        st.markdown("#### 📊 Routing Summary Dashboard (Direct Chennai, Ramp BOM/DEL, Via BOM/DEL, Transit Countries & Suspended)")
        st.dataframe(summary_df, use_container_width=True, hide_index=True)

        if not tc_counts_df.empty:
            st.markdown("#### 🌐 Transit Country-Wise Destination Count Summary")
            st.dataframe(tc_counts_df, use_container_width=True, hide_index=True)

        render_transit_country_report_section(routing_df, prefix="fpo")

        render_routing_print_and_share_controls(kpis, summary_df, routing_df, leg_master_df, get_ist_timestamp(), prefix="fpo")

        if not st.session_state.get("fpo_routing_export_ready", False):
            if st.button("⚡ Prepare All Destinations Routing Export (Excel & PDF)", key="fpo_prep_routing_btn"):
                st.session_state["fpo_routing_export_ready"] = True
                st.rerun()
        else:
            route_ts = get_ist_timestamp()
            route_excel_bytes = generate_routing_excel(summary_df, routing_df, leg_master_df, route_ts)
            rdl1, rdl2, _ = st.columns([1.5, 1.5, 2.0])
            with rdl1:
                st.download_button(
                    label="📥 Download All Destinations Routing (Excel)",
                    data=route_excel_bytes,
                    file_name="India_Post_All_Destinations_Routing.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="fpo_dl_routing_excel",
                )
            with rdl2:
                if HAS_REPORTLAB:
                    route_pdf_bytes = generate_routing_pdf(summary_df, routing_df, route_ts)
                    st.download_button(
                        label="📄 Download All Destinations Routing (PDF)",
                        data=route_pdf_bytes,
                        file_name="India_Post_All_Destinations_Routing.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                        key="fpo_dl_routing_pdf",
                    )
                else:
                    st.info("Add `reportlab` to `requirements.txt` to enable PDF export.")

        st.divider()
        st.markdown("#### 🗺️ Destination-Wise Airline Routing Directory (Direct MAA, Ramp BOM/DEL, Via BOM/DEL & Suspended)")
        rf1, rf2 = st.columns([2, 1.6])
        with rf1:
            r_search = st.text_input("Search Destination, Gateway Hub, Airline, or Status", placeholder="Type destination, Mumbai, Delhi, airline, or Closed/Open transit...", key="fpo_route_search")
        with rf2:
            r_filter = st.selectbox(
                "Filter by Routing Pathway / Status",
                [
                    "All Destinations",
                    "Direct from Chennai (MAA)",
                    "Ramp Transfer via Mumbai (BOM)",
                    "Ramp Transfer via Delhi (DEL)",
                    "Ramp Transfer via Bangalore (BLR)",
                    "All Direct & Ramp Transfer",
                    "Via Mumbai (BOM) (All)",
                    "Via Delhi (DEL) (All)",
                    "Via Bangalore (BLR) (All)",
                    "Via Foreign Transit Country",
                    "Transit — Closed Transit",
                    "Transit — Open Transit",
                    "Suspended Routes (All)",
                    "Suspended — Temporary Suspension",
                    "Suspended — No Service Available",
                ],
                key="fpo_route_filter",
            )

        filtered_routing = routing_df.copy()
        if r_search.strip():
            q = r_search.strip()
            mask = (
                filtered_routing["Destination"].str.contains(q, case=False, na=False)
                | filtered_routing["Routing Classification"].str.contains(q, case=False, na=False)
                | filtered_routing["Direct / Ramp Option"].str.contains(q, case=False, na=False)
                | filtered_routing["Transit Country"].str.contains(q, case=False, na=False)
                | filtered_routing["Transit Type"].str.contains(q, case=False, na=False)
                | filtered_routing["LEG 1 Airline & Sector"].str.contains(q, case=False, na=False)
                | filtered_routing["LEG 2 Airline & Sector"].str.contains(q, case=False, na=False)
                | filtered_routing["Suspension Type"].str.contains(q, case=False, na=False)
                | filtered_routing["Remarks"].str.contains(q, case=False, na=False)
            )
            filtered_routing = filtered_routing[mask]

        if r_filter == "Direct from Chennai (MAA)":
            filtered_routing = filtered_routing[filtered_routing["Direct / Ramp Option"] == "Direct from Chennai (MAA)"]
        elif r_filter == "Ramp Transfer via Mumbai (BOM)":
            filtered_routing = filtered_routing[filtered_routing["Direct / Ramp Option"] == "Ramp Transfer via Mumbai (BOM)"]
        elif r_filter == "Ramp Transfer via Delhi (DEL)":
            filtered_routing = filtered_routing[filtered_routing["Direct / Ramp Option"] == "Ramp Transfer via Delhi (DEL)"]
        elif r_filter == "Ramp Transfer via Bangalore (BLR)":
            filtered_routing = filtered_routing[filtered_routing["Direct / Ramp Option"] == "Ramp Transfer via Bangalore (BLR)"]
        elif r_filter == "All Direct & Ramp Transfer":
            filtered_routing = filtered_routing[filtered_routing["Connectivity Type"] == "Direct"]
        elif r_filter == "Via Mumbai (BOM) (All)":
            filtered_routing = filtered_routing[filtered_routing["Routing Classification"].str.contains(r"Mumbai \(BOM\)", na=False)]
        elif r_filter == "Via Delhi (DEL) (All)":
            filtered_routing = filtered_routing[filtered_routing["Routing Classification"].str.contains(r"Delhi \(DEL\)", na=False)]
        elif r_filter == "Via Bangalore (BLR) (All)":
            filtered_routing = filtered_routing[filtered_routing["Routing Classification"].str.contains(r"Bangalore \(BLR\)", na=False)]
        elif r_filter == "Via Foreign Transit Country":
            filtered_routing = filtered_routing[filtered_routing["Routing Classification"].str.contains("Foreign", na=False)]
        elif r_filter == "Transit — Closed Transit":
            filtered_routing = filtered_routing[filtered_routing["Transit Type"] == "Closed Transit"]
        elif r_filter == "Transit — Open Transit":
            filtered_routing = filtered_routing[filtered_routing["Transit Type"] == "Open Transit"]
        elif r_filter == "Suspended Routes (All)":
            filtered_routing = filtered_routing[filtered_routing["Connectivity Type"] == "Suspended"]
        elif r_filter == "Suspended — Temporary Suspension":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Suspended") & (filtered_routing["Suspension Type"] == "Temporary Suspension")]
        elif r_filter == "Suspended — No Service Available":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Suspended") & (filtered_routing["Suspension Type"] == "No Service Available")]

        st.dataframe(filtered_routing, use_container_width=True, hide_index=True)

        with st.expander("🛫 View LEG 1 & LEG 2 Airline Sector Master Data"):
            st.dataframe(leg_master_df, use_container_width=True, hide_index=True)

    with tab_fpo_handover:
        render_airline_handover_monitoring_dashboard(routing_df, current_role="FPO User", key_prefix="fpo_ho")

    with tab_om_fpo:
        render_om_notifications_card(allow_delete=False, key_prefix="fpo_om")


if is_sup:
    with tab_admin:
        st.subheader("Super user Operational Controls")
        _db_info = get_db_backend_summary()
        st.caption(
            f"🗄️ **DB Backend:** Routing → `{_db_info['routing_mode']}` (`{_db_info['routing_host']}`) | "
            f"Marketing Executives → `{_db_info['me_mode']}` (`{_db_info['me_host']}`)"
        )
        for _w in (_db_info["routing_warn"], _db_info["me_warn"]):
            if _w:
                st.warning(f"⚠️ {_w}")
        if st.session_state.get("sup_routing_confirm_msg"):
            st.success(st.session_state["sup_routing_confirm_msg"], icon="✅")
            st.toast(st.session_state["sup_routing_confirm_msg"], icon="✅")
            st.session_state["sup_routing_confirm_msg"] = None
        st.markdown("### 1. Weekly IPGX Fuel Surcharge (%)")
        fc1, fc2 = st.columns([1.5, 3])
        afuel = fc1.number_input("Weekly IPGX Fuel Surcharge (%)", min_value=0.0, max_value=100.0, value=get_ipgx_fuel(), step=0.5)
        fc2.write("")
        fc2.write("")
        if fc2.button("💾 Save IPGX Fuel Surcharge"):
            set_ipgx_fuel(afuel)
            st.success(f"Saved {afuel:.1f}%!")
            st.rerun()

        st.divider()
        st.markdown("### 2. Maintain Separate LEG 1 & LEG 2 Airline Sector Master Data")
        st.caption("Configure standard LEG 1 (ex-Chennai MAA) and LEG 2 onward airline sectors here. These sectors appear as quick-select options when configuring destination routing below.")
        leg_master_sup = load_leg_master()
        edited_leg_master = st.data_editor(
            leg_master_sup,
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Leg Type": st.column_config.SelectboxColumn("Leg Type", options=["LEG 1", "LEG 2"], required=True),
                "Route Code": st.column_config.TextColumn("Route Code", required=True),
                "Airline Name": st.column_config.TextColumn("Airline Name", required=True),
                "Flight No.": st.column_config.TextColumn("Flight No."),
                "Origin Hub": st.column_config.TextColumn("Origin Hub"),
                "Transit / Gateway Hub": st.column_config.TextColumn("Transit / Gateway Hub"),
                "Sector Label": st.column_config.TextColumn("Sector Label (Displayed in Routing)", required=True),
            },
            key=f"sup_leg_master_editor_{st.session_state.get('leg_master_nonce', 0)}",
        )
        if st.button("💾 Save LEG 1 & LEG 2 Master Data", key="save_leg_master_btn"):
            save_leg_master(edited_leg_master)
            st.cache_data.clear()
            st.session_state["leg_master_nonce"] = int(st.session_state.get("leg_master_nonce", 0)) + 1
            valid_leg_cnt = len(edited_leg_master.dropna(subset=["Sector Label"]))
            st.session_state["sup_routing_confirm_msg"] = (
                f"LEG 1 & LEG 2 Master Data updated ({valid_leg_cnt} sector records saved to database)."
            )
            st.rerun()

        st.divider()
        st.markdown("### 3. Configure Destination Airline Routing (Direct MAA, Ramp BOM/DEL, Transit & Suspended)")

        with st.expander("➕ Add New Destination Country / Territory"):
            st.caption("Add a new destination to the Routing Database and Tariff/Availability Master.")
            with st.form("sup_add_new_dest_form", clear_on_submit=True):
                nd1, nd2, nd3 = st.columns([1.8, 1.5, 1.5])
                new_dest_name = nd1.text_input("New Destination Name *", placeholder="e.g., Vatican City / Kosovo / Taiwan")
                new_dest_conn = nd2.selectbox(
                    "Initial Routing Connectivity",
                    ["Direct", "Transit via Other Country", "Suspended"],
                )
                new_dest_dir_mode = nd3.selectbox(
                    "Direct / Ramp Option (if Direct)",
                    DIRECT_MODE_OPTIONS,
                )

                nd4, nd5, nd6 = st.columns([1.6, 1.4, 1.8])
                new_dest_tc = nd4.selectbox(
                    "Transit Country (if Transit via Other Country)",
                    [""] + country_list,
                    format_func=lambda x: "-- Select Transit Country --" if x == "" else x,
                )
                new_dest_tt = nd5.selectbox("Transit Mode", ["Closed Transit", "Open Transit"])
                new_dest_susp = nd6.selectbox("Suspension Type (if Suspended)", ["Temporary Suspension", "No Service Available"])

                nd7, nd8, nd9 = st.columns([1.6, 1.6, 1.6])
                new_dest_l1 = nd7.text_input("LEG 1 Airline & Sector (Optional)", placeholder="e.g., Emirates EK-543 (MAA → DXB)")
                new_dest_l2 = nd8.text_input("LEG 2 Airline & Sector (Optional)", placeholder="e.g., Emirates Onward")
                new_dest_rem = nd9.text_input("Remarks (Optional)", placeholder="e.g., Newly added destination")

                st.markdown("**Optional Service Availability in Tariff Calculator (`Yes` / `No`):**")
                av1, av2, av3, av4 = st.columns(4)
                nd_ems_doc = av1.selectbox("EMS Documents", ["No", "Yes"], key="nd_ems_doc")
                nd_ems_mer = av2.selectbox("EMS Merchandise", ["No", "Yes"], key="nd_ems_mer")
                nd_ap = av3.selectbox("Air Parcel", ["No", "Yes"], key="nd_ap")
                nd_itps = av4.selectbox("ITPS Packet", ["No", "Yes"], key="nd_itps")

                if st.form_submit_button("➕ Add New Destination to Portal"):
                    clean_nd = str(new_dest_name or "").strip()
                    if not clean_nd:
                        st.error("Please enter a valid Destination Name.")
                    elif clean_nd.upper() in {c.upper() for c in country_list}:
                        st.warning(f"'{clean_nd}' already exists in the destination list.")
                    else:
                        add_new_destination_to_system(
                            dest_name=clean_nd,
                            excel_path=EXCEL_FILE,
                            conn_type=new_dest_conn,
                            direct_mode=new_dest_dir_mode,
                            transit_country=new_dest_tc if new_dest_tc else "—",
                            transit_type=new_dest_tt,
                            suspension_type=new_dest_susp,
                            leg1_sector=new_dest_l1,
                            leg2_sector=new_dest_l2,
                            remarks=new_dest_rem,
                            ems_doc_avail=nd_ems_doc,
                            ems_mer_avail=nd_ems_mer,
                            ap_avail=nd_ap,
                            itps_avail=nd_itps,
                        )
                        st.session_state["fpo_routing_export_ready"] = False
                        st.session_state["sup_routing_export_ready"] = False
                        st.session_state["sup_routing_confirm_msg"] = (
                            f"New Destination **{clean_nd}** added to Routing Database & Master Workbook "
                            f"(Connectivity: **{new_dest_conn}**)."
                        )
                        st.rerun()
        routing_df_sup = load_routing_data(country_list)
        leg1_master_opts = [""] + sorted(edited_leg_master[edited_leg_master["Leg Type"] == "LEG 1"]["Sector Label"].dropna().unique().tolist())
        leg2_master_opts = [""] + sorted(edited_leg_master[edited_leg_master["Leg Type"] == "LEG 2"]["Sector Label"].dropna().unique().tolist())

        rc1, rc2 = st.columns([1.8, 1.5])
        with rc1:
            sel_route_dest = st.selectbox("Select Destination to Configure Routing", country_list, key="sup_route_dest_sel")
        existing_rec = routing_df_sup[routing_df_sup["Destination"] == sel_route_dest].iloc[0]

        with rc2:
            st.write("")
            suspended_toggle = st.toggle(
                "Route Suspended",
                value=(existing_rec["Connectivity Type"] == "Suspended"),
                key=f"susp_tgl_{sel_route_dest}",
                help="Turn ON if the route is currently Suspended (Temporary Suspension or No Service Available).",
            )

        if suspended_toggle:
            st.error(f"🚫 **{sel_route_dest}** is marked as **Route Suspended**.")
            susp_opts = ["Temporary Suspension", "No Service Available"]
            cur_susp = existing_rec["Suspension Type"] if existing_rec["Suspension Type"] in susp_opts else "Temporary Suspension"
            sel_susp_type = st.selectbox(
                "Suspension Category",
                susp_opts,
                index=susp_opts.index(cur_susp),
                key=f"susp_type_{sel_route_dest}",
            )
            sel_direct_mode = "—"
            sel_transit_country = "—"
            sel_transit_type = "—"
            leg1_val = "—"
            leg2_val = "—"
            final_conn_type = "Suspended"
        else:
            sel_susp_type = "—"
            direct_toggle = st.toggle(
                "Direct / Ramp Connectivity",
                value=(existing_rec["Connectivity Type"] == "Direct"),
                key=f"direct_tgl_{sel_route_dest}",
                help="Turn ON for Direct from Chennai (MAA) or Ramp Transfer via Mumbai/Delhi; turn OFF for Transit via Other Country.",
            )

            if direct_toggle:
                final_conn_type = "Direct"
                sel_transit_country = "—"
                sel_transit_type = "—"
                st.info(f"**{sel_route_dest}** is set to **Direct / Ramp Connectivity**.")

                cur_mode = existing_rec["Direct / Ramp Option"] if existing_rec["Direct / Ramp Option"] in DIRECT_MODE_OPTIONS else "Direct from Chennai (MAA)"
                sel_direct_mode = st.selectbox(
                    "Select Direct / Ramp Transfer Pathway",
                    DIRECT_MODE_OPTIONS,
                    index=DIRECT_MODE_OPTIONS.index(cur_mode),
                    key=f"dir_mode_{sel_route_dest}",
                )

                cur_l1 = "" if existing_rec["LEG 1 Airline & Sector"] == "—" else existing_rec["LEG 1 Airline & Sector"]
                if "Ramp Transfer" in sel_direct_mode:
                    d_col1, d_col2 = st.columns(2)
                    with d_col1:
                        m1_pick = st.selectbox("Quick-Pick LEG 1 from Master (Optional)", leg1_master_opts, format_func=lambda x: "-- Custom / Keep Below --" if x == "" else x, key=f"mp_dir1_{sel_route_dest}")
                        w_key_d1 = f"dir_leg1_{sel_route_dest}_{m1_pick}"
                        leg1_val = st.text_input(
                            "LEG 1 Sector (Chennai MAA → Mumbai/Delhi)",
                            value=m1_pick if m1_pick else cur_l1,
                            placeholder="e.g., Air India AI-571 (MAA → BOM)",
                            key=w_key_d1,
                        )
                    with d_col2:
                        cur_l2 = "" if existing_rec["LEG 2 Airline & Sector"] == "—" else existing_rec["LEG 2 Airline & Sector"]
                        m2_pick = st.selectbox("Quick-Pick LEG 2 from Master (Optional)", leg2_master_opts, format_func=lambda x: "-- Custom / Keep Below --" if x == "" else x, key=f"mp_dir2_{sel_route_dest}")
                        w_key_d2 = f"dir_leg2_{sel_route_dest}_{m2_pick}"
                        leg2_val = st.text_input(
                            "LEG 2 Connecting Sector (Mumbai/Delhi → Destination)",
                            value=m2_pick if m2_pick else cur_l2,
                            placeholder="e.g., Air India AI-119 (BOM → JFK)",
                            key=w_key_d2,
                        )
                else:
                    m1_pick = st.selectbox("Quick-Pick Direct LEG 1 from Master (Optional)", leg1_master_opts, format_func=lambda x: "-- Custom / Keep Below --" if x == "" else x, key=f"mp_maa1_{sel_route_dest}")
                    w_key_m1 = f"maa_leg1_{sel_route_dest}_{m1_pick}"
                    leg1_val = st.text_input(
                        "Direct Carrier / Flight Sector (Ex-Chennai MAA)",
                        value=m1_pick if m1_pick else cur_l1,
                        placeholder="e.g., Emirates EK-543 (MAA → DXB) or British Airways BA-036",
                        key=w_key_m1,
                    )
                    leg2_val = "—"
            else:
                final_conn_type = "Transit via Other Country"
                sel_direct_mode = "—"
                st.info(f"**{sel_route_dest}** is set to **Transit via Other Country**.")

                tc1, tc2 = st.columns([1.8, 1.5])
                with tc1:
                    transit_country_opts = [""] + [c for c in country_list if c != sel_route_dest]
                    cur_tc = existing_rec["Transit Country"] if existing_rec["Transit Country"] in transit_country_opts else ""
                    sel_transit_country = st.selectbox(
                        "Transit Country (Intermediate Hub Country)",
                        transit_country_opts,
                        index=transit_country_opts.index(cur_tc),
                        format_func=lambda x: "-- Select Transit Country --" if x == "" else x,
                        key=f"tc_sel_{sel_route_dest}",
                    )
                with tc2:
                    t_type_opts = ["Closed Transit", "Open Transit"]
                    cur_tt = existing_rec["Transit Type"] if existing_rec["Transit Type"] in t_type_opts else "Closed Transit"
                    sel_transit_type = st.radio(
                        "Transit Mode",
                        t_type_opts,
                        index=t_type_opts.index(cur_tt),
                        horizontal=True,
                        key=f"tt_rad_{sel_route_dest}",
                    )

                l1_col, l2_col = st.columns(2)
                with l1_col:
                    cur_l1 = "" if existing_rec["LEG 1 Airline & Sector"] == "—" else existing_rec["LEG 1 Airline & Sector"]
                    m1_pick = st.selectbox("Quick-Pick LEG 1 from Master (Optional)", leg1_master_opts, format_func=lambda x: "-- Custom / Keep Below --" if x == "" else x, key=f"mp_ind1_{sel_route_dest}")
                    w_key_i1 = f"ind_leg1_{sel_route_dest}_{m1_pick}"
                    leg1_val = st.text_input(
                        "LEG 1 Airline & Sector (MAA → Gateway / Transit Country)",
                        value=m1_pick if m1_pick else cur_l1,
                        placeholder="e.g., Lufthansa LH-759 (MAA → FRA) or AI-571 (MAA → BOM)",
                        key=w_key_i1,
                    )
                with l2_col:
                    cur_leg2 = "" if existing_rec["LEG 2 Airline & Sector"] == "—" else existing_rec["LEG 2 Airline & Sector"]
                    m2_pick = st.selectbox("Quick-Pick LEG 2 from Master (Optional)", leg2_master_opts, format_func=lambda x: "-- Custom / Keep Below --" if x == "" else x, key=f"mp_ind2_{sel_route_dest}")
                    w_key_i2 = f"ind_leg2_{sel_route_dest}_{m2_pick}"
                    leg2_val = st.text_input(
                        "LEG 2 Airline & Onward Sector (Transit → Destination)",
                        value=m2_pick if m2_pick else cur_leg2,
                        placeholder="e.g., Lufthansa LH-400 (FRA → JFK)",
                        key=w_key_i2,
                    )

        route_remarks = st.text_input(
            "Operational Routing / Transit / Suspension Remarks (Optional)",
            value=existing_rec["Remarks"],
            placeholder="e.g., Ramp transfer at BOM / Closed bags via FRA / Airspace suspension",
            key=f"route_rem_{sel_route_dest}",
        )

        if st.button("💾 Save Destination Routing Configuration", key="save_single_route_btn"):
            updated_routing = routing_df_sup.copy()
            mask = updated_routing["Destination"] == sel_route_dest
            tc_clean = sel_transit_country if sel_transit_country else "—"
            updated_routing.loc[mask, "Connectivity Type"] = final_conn_type
            updated_routing.loc[mask, "Direct / Ramp Option"] = sel_direct_mode
            updated_routing.loc[mask, "Transit Country"] = tc_clean
            updated_routing.loc[mask, "Transit Type"] = sel_transit_type
            updated_routing.loc[mask, "Suspension Type"] = sel_susp_type
            updated_routing.loc[mask, "LEG 1 Airline & Sector"] = leg1_val
            updated_routing.loc[mask, "LEG 2 Airline & Sector"] = leg2_val
            updated_routing.loc[mask, "Remarks"] = route_remarks
            save_routing_data(updated_routing)
            st.cache_data.clear()
            st.session_state.pop("sup_bulk_route_editor", None)
            st.session_state["fpo_routing_export_ready"] = False
            st.session_state["sup_routing_export_ready"] = False

            eff_preview = derive_effective_routing_path(final_conn_type, sel_direct_mode, tc_clean, leg1_val, leg2_val)
            detail_parts = [f"Connectivity: **{final_conn_type}**", f"Pathway: **{eff_preview}**"]
            if final_conn_type == "Direct":
                detail_parts.append(f"Mode: **{sel_direct_mode}**")
                if leg1_val and leg1_val != "—":
                    detail_parts.append(f"LEG 1: **{leg1_val}**")
                if leg2_val and leg2_val != "—":
                    detail_parts.append(f"LEG 2: **{leg2_val}**")
            elif final_conn_type == "Suspended":
                detail_parts.append(f"Suspension: **{sel_susp_type}**")
            else:
                if tc_clean != "—":
                    detail_parts.append(f"Transit Country: **{tc_clean}** ({sel_transit_type})")
                if leg1_val and leg1_val != "—":
                    detail_parts.append(f"LEG 1: **{leg1_val}**")
                if leg2_val and leg2_val != "—":
                    detail_parts.append(f"LEG 2: **{leg2_val}**")
            if route_remarks.strip():
                detail_parts.append(f"Remarks: *{route_remarks.strip()}*")

            st.session_state["sup_routing_confirm_msg"] = (
                f"Routing updated for **{sel_route_dest}** → " + " | ".join(detail_parts)
            )
            st.rerun()

                # Download Excel Template & Upload Updated Excel for Bulk Routing Configuration
        with st.expander("📤 Download Excel Template / Upload Updated Routing Excel (.xlsx)"):
            st.caption(
                "Download the pre-populated Excel template (complete with Excel dropdown lists for Connectivity Type, "
                "Direct/Ramp Option, Transit Country, Transit Mode, Suspension Type, and LEG 1/LEG 2 Master), update your routes offline, and upload it here."
            )
            tpl_bytes = generate_routing_template_excel(routing_df_sup, edited_leg_master, country_list)
            t_col1, t_col2 = st.columns([1.4, 2.2])
            with t_col1:
                st.write("")
                st.download_button(
                    label="📥 Download Routing Excel Template (.xlsx)",
                    data=tpl_bytes,
                    file_name="India_Post_Routing_Configuration_Template.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_routing_tpl_btn",
                )
            upload_nonce = int(st.session_state.get("routing_upload_nonce", 0))
            with t_col2:
                uploaded_route_xlsx = st.file_uploader(
                    "Upload Updated Routing Excel (.xlsx)",
                    type=["xlsx"],
                    key=f"upload_routing_xlsx_widget_{upload_nonce}",
                )

            if uploaded_route_xlsx is not None:
                if st.button("🚀 Apply & Save Uploaded Routing Excel", key="apply_uploaded_routing_btn"):
                    try:
                        new_routing_df, upd_cnt, skip_list, leg_upd_flag, changed_dests = parse_and_apply_routing_upload(
                            uploaded_route_xlsx, routing_df_sup, country_list
                        )
                        save_routing_data(new_routing_df)
                        st.cache_data.clear()
                        st.session_state["routing_upload_nonce"] = upload_nonce + 1
                        for k_ed in [k for k in list(st.session_state.keys()) if k.startswith("sup_bulk_route_editor")]:
                            st.session_state.pop(k_ed, None)
                        st.session_state["fpo_routing_export_ready"] = False
                        st.session_state["sup_routing_export_ready"] = False
                        if changed_dests:
                            preview_str = ", ".join(changed_dests[:8])
                            more_str = f" (+{len(changed_dests) - 8} more)" if len(changed_dests) > 8 else ""
                            msg = f"Excel Routing Import Complete: **{len(changed_dests)} destination(s) modified** ({preview_str}{more_str}) out of {upd_cnt} rows processed."
                        else:
                            msg = f"Excel Routing Import Complete: {upd_cnt} destination(s) verified (no field differences detected)."
                        if leg_upd_flag:
                            msg += " LEG 1 & LEG 2 Master Data also updated."
                        if skip_list:
                            msg += f" Skipped unrecognized ({len(skip_list)}): {', '.join(skip_list[:10])}."
                        st.session_state["sup_routing_confirm_msg"] = msg
                        st.rerun()
                    except Exception as ex:
                        st.error(f"Could not import routing Excel: {ex}")

        with st.expander("📋 Bulk View / Edit All Destination Routings"):
            sc_route = st.text_input("Filter routing table by country", placeholder="Type country name...", key="sup_bulk_route_search")
            disp_route = routing_df_sup.drop(columns=["Routing Classification"]).copy()
            if sc_route.strip():
                disp_route = disp_route[disp_route["Destination"].str.contains(sc_route.strip(), case=False, na=False)]
            ed_route = st.data_editor(
                disp_route,
                use_container_width=True,
                hide_index=True,
                disabled=["Destination"],
                column_config={
                    "Connectivity Type": st.column_config.SelectboxColumn("Connectivity Type", options=["Direct", "Transit via Other Country", "Suspended"], required=True),
                    "Direct / Ramp Option": st.column_config.SelectboxColumn("Direct / Ramp Option", options=DIRECT_MODE_OPTIONS + ["—"], required=True),
                    "Transit Country": st.column_config.SelectboxColumn("Transit Country", options=["—"] + country_list, required=True),
                    "Transit Type": st.column_config.SelectboxColumn("Transit Type", options=["Closed Transit", "Open Transit", "—"], required=True),
                    "Suspension Type": st.column_config.SelectboxColumn("Suspension Type", options=["Temporary Suspension", "No Service Available", "—"], required=True),
                },
                key=f"sup_bulk_route_editor_{st.session_state.get('routing_upload_nonce', 0)}",
            )
            if st.button("💾 Save Bulk Routing Changes", key="save_bulk_route_btn"):
                full_r = routing_df_sup.copy()
                bulk_changed = []
                for _, er in ed_route.iterrows():
                    dest_name = er["Destination"]
                    m = full_r["Destination"] == dest_name
                    old_r = full_r.loc[m].iloc[0]
                    ctype = er["Connectivity Type"]
                    full_r.loc[m, "Connectivity Type"] = ctype
                    if ctype == "Suspended":
                        stype = er["Suspension Type"] if er["Suspension Type"] != "—" else "Temporary Suspension"
                        full_r.loc[m, "Direct / Ramp Option"] = "—"
                        full_r.loc[m, "Transit Country"] = "—"
                        full_r.loc[m, "Transit Type"] = "—"
                        full_r.loc[m, "Suspension Type"] = stype
                        full_r.loc[m, "LEG 1 Airline & Sector"] = "—"
                        full_r.loc[m, "LEG 2 Airline & Sector"] = "—"
                    elif ctype == "Direct":
                        dmode = er["Direct / Ramp Option"] if er["Direct / Ramp Option"] in DIRECT_MODE_OPTIONS else "Direct from Chennai (MAA)"
                        full_r.loc[m, "Direct / Ramp Option"] = dmode
                        full_r.loc[m, "Transit Country"] = "—"
                        full_r.loc[m, "Transit Type"] = "—"
                        full_r.loc[m, "Suspension Type"] = "—"
                        full_r.loc[m, "LEG 1 Airline & Sector"] = er["LEG 1 Airline & Sector"]
                        full_r.loc[m, "LEG 2 Airline & Sector"] = er["LEG 2 Airline & Sector"] if "Ramp Transfer" in dmode else "—"
                    else:
                        ttype = er["Transit Type"] if er["Transit Type"] != "—" else "Closed Transit"
                        full_r.loc[m, "Direct / Ramp Option"] = "—"
                        full_r.loc[m, "Transit Country"] = er["Transit Country"] if er["Transit Country"] else "—"
                        full_r.loc[m, "Transit Type"] = ttype
                        full_r.loc[m, "Suspension Type"] = "—"
                        full_r.loc[m, "LEG 1 Airline & Sector"] = er["LEG 1 Airline & Sector"]
                        full_r.loc[m, "LEG 2 Airline & Sector"] = er["LEG 2 Airline & Sector"]
                    full_r.loc[m, "Remarks"] = er["Remarks"]

                    new_r = full_r.loc[m].iloc[0]
                    if (
                        str(old_r["Connectivity Type"]) != str(new_r["Connectivity Type"])
                        or str(old_r["Direct / Ramp Option"]) != str(new_r["Direct / Ramp Option"])
                        or str(old_r["Transit Country"]) != str(new_r["Transit Country"])
                        or str(old_r["Transit Type"]) != str(new_r["Transit Type"])
                        or str(old_r["Suspension Type"]) != str(new_r["Suspension Type"])
                        or str(old_r["LEG 1 Airline & Sector"]) != str(new_r["LEG 1 Airline & Sector"])
                        or str(old_r["LEG 2 Airline & Sector"]) != str(new_r["LEG 2 Airline & Sector"])
                        or str(old_r["Remarks"]) != str(new_r["Remarks"])
                    ):
                        bulk_changed.append(f"{dest_name} ({ctype})")

                save_routing_data(full_r)
                st.cache_data.clear()
                st.session_state["fpo_routing_export_ready"] = False
                st.session_state["sup_routing_export_ready"] = False
                if bulk_changed:
                    p_str = ", ".join(bulk_changed[:8])
                    m_str = f" (+{len(bulk_changed) - 8} more)" if len(bulk_changed) > 8 else ""
                    st.session_state["sup_routing_confirm_msg"] = (
                        f"Bulk Routing Changes Saved: **{len(bulk_changed)} destination(s) updated** ({p_str}{m_str})."
                    )
                else:
                    st.session_state["sup_routing_confirm_msg"] = "Bulk Routing Editor Saved (no field modifications detected)."
                st.rerun()

        st.divider()
        st.markdown("### 📊 Live Routing Summary Dashboard & Directory (Super user View)")
        latest_routing_sup = load_routing_data(country_list)
        sup_kpis, sup_summary_df, sup_tc_counts_df = build_routing_summary_dashboard(latest_routing_sup)
        sup_last_db_ts = get_latest_routing_db_timestamp(latest_routing_sup)
        st.caption(f"🕒 **Routing Database Last Updated:** `{sup_last_db_ts}`")

        sk1, sk2, sk3, sk4 = st.columns(4)
        sk1.metric("Total Destinations", f"{sup_kpis['total']}")
        sk2.metric("Direct / Ramp Connectivity", f"{sup_kpis['direct']}")
        sk3.metric("Transit via Other Country", f"{sup_kpis['transit']}")
        sk4.metric("Suspended Routes", f"{sup_kpis['suspended']}")

        sg1, sg2, sg3 = st.columns(3)
        sg1.metric("🛫 Via Mumbai (BOM)", f"{sup_kpis['via_bom']}")
        sg2.metric("🛫 Via Delhi (DEL)", f"{sup_kpis['via_del']}")
        sg3.metric("🛫 Via Bangalore (BLR)", f"{sup_kpis['via_blr']}")
        st.dataframe(sup_summary_df, use_container_width=True, hide_index=True)

        if not sup_tc_counts_df.empty:
            st.markdown("#### 🌐 Transit Country-Wise Destination Count Summary")
            st.dataframe(sup_tc_counts_df, use_container_width=True, hide_index=True)

        render_transit_country_report_section(latest_routing_sup, prefix="sup")

        # Separate Print & Share Controls: (1) Dashboard Only vs (2) Entire Routing Plan
        sup_dash_ts = get_ist_timestamp()
        sup_leg_df = load_leg_master()
        render_routing_print_and_share_controls(sup_kpis, sup_summary_df, latest_routing_sup, sup_leg_df, sup_dash_ts, prefix="sup")

        if not st.session_state.get("sup_routing_export_ready", False):
            if st.button("⚡ Prepare Routing Dashboard Export (Excel & PDF)", key="sup_prep_routing_btn"):
                st.session_state["sup_routing_export_ready"] = True
                st.rerun()
        else:
            sup_route_xlsx = generate_routing_excel(sup_summary_df, latest_routing_sup, sup_leg_df, sup_dash_ts)
            s_dl1, s_dl2, _ = st.columns([1.5, 1.5, 2.0])
            with s_dl1:
                st.download_button(
                    label="📥 Download Routing Dashboard (Excel)",
                    data=sup_route_xlsx,
                    file_name="India_Post_All_Destinations_Routing.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="sup_dl_routing_excel",
                )
            with s_dl2:
                if HAS_REPORTLAB:
                    sup_route_pdf = generate_routing_pdf(sup_summary_df, latest_routing_sup, sup_dash_ts)
                    st.download_button(
                        label="📄 Download Routing Dashboard (PDF)",
                        data=sup_route_pdf,
                        file_name="India_Post_All_Destinations_Routing.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                        key="sup_dl_routing_pdf",
                    )

        with st.expander("🗺️ View Configured Destination-Wise Routing Directory"):
            st.dataframe(latest_routing_sup, use_container_width=True, hide_index=True)

        st.divider()
        st.markdown("### 4. Manage Delay in Delivery Watchlist")
        with st.form("sup_delay_form", clear_on_submit=True):
            f1, f2, f3, f4 = st.columns([1.8, 1.8, 2.2, 1])
            dc = f1.selectbox("Destination Country", country_list)
            dcat = f2.selectbox("Affected Category", cat_opts)
            drsn = f3.text_input("Reason / Operational Remarks", placeholder="e.g., Airspace / customs hold")
            ddys = f4.number_input("Est. Delay (Days)", min_value=1, max_value=90, value=7)
            if st.form_submit_button("➕ Add Active Delay Alert"):
                nr = pd.DataFrame([{"Sl. No.": len(df_delay) + 1, "Country / Destination ▼": dc, "Affected Product / Category ▼": dcat, "Delay Status ▼": "Active Delay", "Reason / Operational Remarks": drsn, "Est. Delay (Days)": ddys}])
                save_delays(EXCEL_FILE, pd.concat([df_delay, nr], ignore_index=True))
                st.session_state.last_alerted_country = None
                st.rerun()
        ed_cols = ["Country / Destination ▼", "Affected Product / Category ▼", "Delay Status ▼", "Reason / Operational Remarks", "Est. Delay (Days)"]
        ed_df = st.data_editor(df_delay[ed_cols], num_rows="dynamic", use_container_width=True, key="sup_ed")
        if st.button("💾 Save Delay Watchlist Changes"):
            save_delays(EXCEL_FILE, ed_df)
            st.session_state.last_alerted_country = None
            st.success("Saved!")
            st.rerun()

        st.divider()
        st.markdown("### 5. Update Category-Wise Service Availability (`Yes` / `No`)")
        sc = st.text_input("Filter countries by name", placeholder="Type country name...")
        ac = list(df_avail.columns)
        disp = df_avail[[ac[1], ac[2], ac[4], ac[6], ac[8]]].copy()
        if sc.strip():
            disp = disp[disp[ac[1]].str.contains(sc.strip(), case=False, na=False)]
        ed_av = st.data_editor(
            disp, use_container_width=True, hide_index=True, disabled=[ac[1]],
            column_config={
                ac[2]: st.column_config.SelectboxColumn("EMS Documents", options=["Yes", "No"], required=True),
                ac[4]: st.column_config.SelectboxColumn("EMS Merchandise", options=["Yes", "No"], required=True),
                ac[6]: st.column_config.SelectboxColumn("Air Parcel", options=["Yes", "No"], required=True),
                ac[8]: st.column_config.SelectboxColumn("ITPS Packet", options=["Yes", "No"], required=True),
            },
            key="sup_av",
        )
        if st.button("💾 Save Service Availability Changes"):
            fav = df_avail.copy()
            for _, er in ed_av.iterrows():
                m = fav[ac[1]] == er[ac[1]]
                fav.loc[m, ac[2]], fav.loc[m, ac[4]], fav.loc[m, ac[6]], fav.loc[m, ac[8]] = er[ac[2]], er[ac[4]], er[ac[6]], er[ac[8]]
            save_avail(EXCEL_FILE, fav)
            st.session_state.last_alerted_country = None
            st.success("Updated!")
            st.rerun()

        st.divider()
        st.markdown("### 5B. Tariff & Maximum Weight Slabs for All Categories (Incl. Registered Letter) — Excel Download & Upload")
        st.caption("Download the Excel template to update tariff slabs and maximum weight limits across all destinations for EMS Documents, EMS Merchandise, Air Parcel, ITPS, and Registered Letter, then upload it back.")
        t_master_df = sync_and_load_tariff_master(EXCEL_FILE, df_countries, df_avail, country_list)
        t_tpl_bytes = generate_tariff_slabs_template_excel(t_master_df)
        ts_c1, ts_c2 = st.columns([1.4, 2.2])
        with ts_c1:
            st.write("")
            st.download_button(
                label="📥 Download Tariff & Max Slabs Excel (.xlsx)",
                data=t_tpl_bytes,
                file_name="India_Post_Tariff_And_Max_Slabs_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="sup_dl_tariff_slabs_tpl",
            )
        with ts_c2:
            up_slabs_xlsx = st.file_uploader(
                "Upload Updated Tariff & Max Slabs Excel (.xlsx)",
                type=["xlsx"],
                key="sup_up_tariff_slabs_file",
            )
        if up_slabs_xlsx is not None:
            if st.button("🚀 Apply & Save Uploaded Tariff / Max Slabs Excel", key="sup_apply_slabs_xlsx_btn"):
                try:
                    updated_slabs_df, m_cnt = parse_tariff_slabs_upload(up_slabs_xlsx, t_master_df)
                    save_category_tariff_dataframe(updated_slabs_df, excel_path=EXCEL_FILE)
                    st.session_state.last_alerted_country = None
                    st.success(f"Updated Tariff & Maximum Weight Slabs for {m_cnt} destination(s) across all categories (including Registered Letter)!")
                    st.rerun()
                except Exception as ex_s:
                    st.error(f"Could not import tariff slabs Excel: {ex_s}")

        st.divider()
        with open(EXCEL_FILE, "rb") as fx:
            st.download_button("📥 Download Updated Master Excel (.xlsx)", data=fx, file_name=EXCEL_FILE, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


        st.divider()
        st.markdown("### 7. Marketing Executive Role Management (`marketing_executives.db`)")
        st.caption(
            "Maintain authorized Marketing Executives (Name & Designation) in the dedicated `marketing_executives.db` database. "
            "Only active executives in this DB and Guest users can log in under Marketing Executive."
        )
        with st.form("sup_add_me_form", clear_on_submit=True):
            mec1, mec2, mec3, mec4, mec5 = st.columns([1.6, 1.5, 1.5, 1.3, 0.7])
            new_me_name = mec1.text_input("Executive Name *", placeholder="e.g., S. Meenakshi")
            new_me_desg = mec2.text_input("Designation *", placeholder="e.g., Marketing Executive")
            new_me_circ = mec3.text_input("Office / Circle", value="IBC, Foreign Post, Chennai")
            new_me_pwd = mec4.text_input("Password (min 4 chars)", type="password", placeholder="Set login password")
            new_me_act = mec5.checkbox("Active", value=True)
            if st.form_submit_button("➕ Add / Update Executive"):
                try:
                    upsert_marketing_executive(
                        new_me_name,
                        new_me_desg,
                        new_me_circ,
                        active=new_me_act,
                        password=new_me_pwd,
                    )
                    st.session_state["sup_routing_confirm_msg"] = f"Saved Marketing Executive **{new_me_name.strip()}** ({new_me_desg.strip()})."
                    st.rerun()
                except Exception as ex_me:
                    st.error(str(ex_me))

        me_all_df = load_marketing_executives(active_only=False)
        if not me_all_df.empty:
            me_editor_in = pd.DataFrame({
                "ID": me_all_df["id"],
                "Executive Name": me_all_df["exec_name"],
                "Designation": me_all_df["designation"],
                "Office / Circle": me_all_df["circle_office"],
                "Password Set": me_all_df["password_hash"].apply(lambda h: "Yes" if str(h or "").strip() else "Not Set"),
                "Active": me_all_df["active"].astype(bool),
            })
            me_edited = st.data_editor(
                me_editor_in,
                use_container_width=True,
                hide_index=True,
                disabled=["ID", "Password Set"],
                num_rows="dynamic",
                key="sup_me_role_editor",
            )
            me_b1, me_b2 = st.columns([1.4, 2.2])
            with me_b1:
                if st.button("💾 Save Executive Roles", key="save_me_roles_btn", use_container_width=True):
                    save_marketing_executives_bulk(me_edited)
                    st.session_state["sup_routing_confirm_msg"] = "Marketing Executive roles saved to `marketing_executives.db`."
                    st.rerun()
            with me_b2:
                del_me_choices = {f"{r['exec_name']} (ID {r['id']})": int(r["id"]) for _, r in me_all_df.iterrows()}
                del_me_sel = st.selectbox("Select Executive to Delete", list(del_me_choices.keys()), key="del_me_sel")
                if st.button("🗑️ Delete Selected Executive", key="del_me_btn"):
                    delete_marketing_executive(del_me_choices[del_me_sel])
                    st.session_state["sup_routing_confirm_msg"] = f"Deleted **{del_me_sel}** from `marketing_executives.db`."
                    st.rerun()

            with st.expander("🔑 Set / Reset Executive Login Password"):
                pwd_exec_choices = {f"{r['exec_name']} (ID {r['id']})": int(r["id"]) for _, r in me_all_df.iterrows()}
                pc1, pc2, pc3 = st.columns([1.8, 1.8, 1.2])
                pwd_exec_sel = pc1.selectbox("Executive", list(pwd_exec_choices.keys()), key="pwd_me_sel")
                new_exec_pwd = pc2.text_input("New Password (min 4 chars)", type="password", key="pwd_me_inp")
                pc3.write("")
                pc3.write("")
                if pc3.button("🔐 Update Password", key="pwd_me_btn", use_container_width=True):
                    try:
                        set_marketing_executive_password(pwd_exec_choices[pwd_exec_sel], new_exec_pwd)
                        st.session_state["sup_routing_confirm_msg"] = f"Updated login password for **{pwd_exec_sel}**."
                        st.rerun()
                    except Exception as ex_p:
                        st.error(str(ex_p))
        else:
            st.info("No Marketing Executives added yet. Add one above to enable registered executive login (Guest login remains available).")

        st.divider()
        st.markdown("### 6. Upload Latest O.M. & Circular Notifications (PDF)")
        st.caption("Upload Office Memoranda (O.M.), Circulars, and Public Notices in PDF format. All uploaded PDFs appear immediately in the 'O.M. and Notifications' card for FPO Users and staff to view and download.")
        with st.form("sup_upload_om_form", clear_on_submit=True):
            om1, om2, om3 = st.columns([1.2, 1.4, 2.4])
            om_order_date = om1.date_input(
                "Date of Order Released *",
                value=datetime.now(timezone(timedelta(hours=5, minutes=30))).date(),
            )
            om_doc_type = om2.selectbox(
                "Document Category",
                ["Office Memorandum (O.M.)", "Circular", "Public Notice", "Tariff / Service Notification", "Operational Instruction"],
            )
            om_subject = om3.text_input(
                "Subject of O.M. / Circular *",
                placeholder="e.g., Revision of International Air Mail Routing / IPGX Fuel Surcharge Order",
            )
            om_pdf_file = st.file_uploader("Upload O.M. / Circular PDF File *", type=["pdf"])
            if st.form_submit_button("📤 Publish O.M. / Circular PDF"):
                if not str(om_subject or "").strip():
                    st.error("Please enter the Subject of the O.M. / Circular.")
                elif om_pdf_file is None:
                    st.error("Please attach a PDF file to upload.")
                else:
                    formatted_om_dt = om_order_date.strftime("%d-%b-%Y")
                    save_om_notification_pdf(
                        order_date_str=formatted_om_dt,
                        subject_str=om_subject,
                        category_str=om_doc_type,
                        uploaded_pdf_file=om_pdf_file,
                        uploaded_by="Super user",
                    )
                    st.session_state["sup_routing_confirm_msg"] = (
                        f"Published O.M. / Circular PDF: **{om_subject.strip()}** (Order Date: **{formatted_om_dt}**)."
                    )
                    st.rerun()

        render_all_categories_tariff_export_bar(df_countries, df_avail, fuel_pct, key_prefix="sup_admin_tab")

    with tab_sup_handover:
        render_airline_handover_monitoring_dashboard(latest_routing_sup, current_role="Super user", key_prefix="sup_ho")

    with tab_om_sup:
        render_om_notifications_card(allow_delete=True, key_prefix="sup_om")

render_footer()
