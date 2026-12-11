import json
import math
import os
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="India Post | International Tariff & Delay Alert Portal",
    page_icon="📮",
    layout="wide",
)

st.markdown(
    """
    <style>
        .stApp { background: linear-gradient(180deg, #FAF6EE 0%, #F4EFE4 100%); color: #1F1F1F; }
        .indiapost-banner {
            background: linear-gradient(135deg, #CE2029 0%, #9E141B 100%);
            border-bottom: 5px solid #FFCC00; border-radius: 10px;
            padding: 18px 24px; margin-bottom: 18px;
            box-shadow: 0 4px 14px rgba(206, 32, 41, 0.20);
            display: flex; align-items: center; justify-content: space-between;
        }
        .indiapost-banner h1 { color: #FFFFFF !important; font-size: 1.75rem !important; margin: 0 !important; font-weight: 800 !important; }
        .indiapost-banner p { color: #FFCC00 !important; font-size: 0.98rem !important; margin: 4px 0 0 0 !important; font-weight: 600 !important; }
        .indiapost-badge {
            background-color: #FFCC00; color: #8B0000; font-weight: 800;
            padding: 8px 14px; border-radius: 6px; font-size: 0.85rem;
            text-transform: uppercase; letter-spacing: 0.5px; border: 1px solid #FFFFFF;
            text-align: right; line-height: 1.4;
        }
        .login-card-header {
            background: linear-gradient(180deg, #FFFFFF 0%, #FFFDF5 100%);
            border: 2px solid #FFCC00; border-top: 5px solid #CE2029;
            border-radius: 10px; padding: 18px 22px 12px 22px;
            box-shadow: 0 6px 18px rgba(158, 20, 27, 0.08);
            margin-bottom: 14px;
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
            background: linear-gradient(180deg, #FFFFFF 0%, #FFFDF7 100%);
            border: 2px solid #FFCC00; border-top: 4px solid #CE2029;
            border-radius: 0 10px 10px 10px; padding: 24px 26px 28px 26px;
            box-shadow: 0 6px 18px rgba(158, 20, 27, 0.08);
        }
        label, .stSelectbox label, .stNumberInput label, .stTextInput label { color: #9E141B !important; font-weight: 700 !important; }
        [data-testid="stMetric"] {
            background-color: #FFFDF2; border: 2px solid #FFCC00;
            border-left: 6px solid #CE2029; border-radius: 8px; padding: 10px 14px;
        }
        [data-testid="stMetricLabel"] { color: #9E141B !important; font-weight: 700 !important; }
        [data-testid="stMetricValue"] { color: #CE2029 !important; font-weight: 800 !important; }
        .stButton > button, .stFormSubmitButton > button, .stDownloadButton > button {
            background-color: #CE2029 !important; color: #FFFFFF !important;
            border: 2px solid #FFCC00 !important; border-radius: 6px !important; font-weight: 700 !important;
        }
        .stButton > button:hover, .stFormSubmitButton > button:hover, .stDownloadButton > button:hover {
            background-color: #FFCC00 !important; color: #8B0000 !important; border-color: #CE2029 !important;
        }
        h2, h3 { color: #CE2029 !important; border-left: 4px solid #FFCC00; padding-left: 10px; }
        [data-testid="stDataFrame"] { border: 2px solid #FFCC00; border-radius: 8px; background-color: #FFFFFF; }
        div[data-testid="stDialog"] div[role="dialog"] {
            max-width: 440px !important; border: 2px solid #CE2029 !important;
            border-top: 5px solid #FFCC00 !important; border-radius: 10px !important; padding: 14px 18px !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

EXCEL_FILE = "India_Post_International_Tariff_Delay_Alert_Calculator-v9.xlsx"
IPGX_CONFIG_FILE = "ipgx_config.json"


def get_secret_or_default(key_name, fallback):
    if hasattr(st, "secrets"):
        try:
            return st.secrets.get(key_name, fallback)
        except Exception:
            return fallback
    return fallback


ROLE_PASSWORDS = {
    "Booking Counter PA": get_secret_or_default("PA_PASSWORD", "counter123"),
    "FPO User": get_secret_or_default("FPO_PASSWORD", "fpo123"),
    "Supervisor": get_secret_or_default("ADMIN_PASSWORD", "indiapost123"),
}


def get_saved_ipgx_fuel():
    if os.path.exists(IPGX_CONFIG_FILE):
        try:
            with open(IPGX_CONFIG_FILE, "r", encoding="utf-8") as f:
                return float(json.load(f).get("fuel_pct", 0.0))
        except Exception:
            return 0.0
    return 0.0


def save_ipgx_fuel(fuel_pct):
    with open(IPGX_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump({"fuel_pct": float(fuel_pct)}, f)


st.markdown(
    """
    <div class="indiapost-banner">
        <div>
            <h1>📮 INDIA POST — International Mails Tariff Portal</h1>
            <p>Dak Ghar Niryat Kendra • Live Postage, Service Availability & Delay Watchlist</p>
        </div>
        <div class="indiapost-badge">
            International Business Centre,<br>O/o The Director<br>Foreign Post,<br>Chennai 600001
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

if "authenticated_role" not in st.session_state:
    st.session_state.authenticated_role = None

if st.session_state.authenticated_role not in ["Customer", "Booking Counter PA", "FPO User", "Supervisor"]:
    _, login_col, _ = st.columns([1.1, 1.5, 1.1])
    with login_col:
        st.markdown(
            """
            <div class="login-card-header">
                <h3 style="margin:0 0 6px 0; color:#CE2029;">🔐 Portal User Login</h3>
                <p style="margin:0; color:#5C4500; font-size:0.92rem; font-weight:600;">
                    Select your user category below to access the International Tariff & Delay Alert Portal.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        role_choices = ["Customer", "Booking Counter PA", "FPO User", "Supervisor"]
        selected_user_type = st.selectbox("Select User Type", role_choices, key="login_role_selector")

        if selected_user_type == "Customer":
            st.info("Public tariff lookup & rate comparison mode — no password required.")
            if st.button("Enter Customer Portal →", use_container_width=True, key="btn_enter_customer"):
                st.session_state.authenticated_role = "Customer"
                st.session_state.last_alerted_country = None
                st.rerun()
        else:
            entered_pwd = st.text_input(
                f"Enter {selected_user_type} Password",
                type="password",
                placeholder="Enter password",
                key="login_pwd_input",
            )
            if st.button(f"Login as {selected_user_type} →", use_container_width=True, key="btn_login_staff"):
                if entered_pwd == ROLE_PASSWORDS[selected_user_type]:
                    st.session_state.authenticated_role = selected_user_type
                    st.session_state.last_alerted_country = None
                    st.rerun()
                else:
                    st.error(f"Incorrect password for {selected_user_type}.")

    st.stop()

# =========================================================
# IPGX ANNEXURE-X OFFICIAL BASE TARIFF SCHEDULE
# =========================================================
IPGX_WEIGHT_SLABS = [
    0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5, 5.0,
    5.5, 6.0, 6.5, 7.0, 7.5, 8.0, 8.5, 9.0, 9.5, 10.0,
    10.5, 11.0, 11.5, 12.0, 12.5, 13.0, 13.5, 14.0, 14.5, 15.0,
    15.5, 16.0, 16.5, 17.0, 17.5, 18.0, 18.5, 19.0, 19.5, 20.0,
    21.0, 22.0, 23.0, 24.0, 25.0, 26.0, 27.0, 28.0, 29.0, 30.0,
]

_IPGX_EU_UK = [
    1354, 1579, 1799, 2018, 2246, 2540, 2834, 3128, 3422, 3716,
    3845, 3973, 4102, 4230, 4358, 4487, 4615, 4744, 4872, 5000,
    5213, 5425, 5638, 5850, 6062, 6275, 6487, 6700, 6912, 7124,
    7337, 7549, 7762, 7974, 8186, 8399, 8611, 8824, 9036, 9248,
    9702, 10164, 10626, 11088, 11550, 12012, 12474, 12936, 13398, 13860,
]
_IPGX_US_CA = [
    1740, 1956, 2166, 2376, 2626, 2916, 3206, 3497, 3787, 4078,
    4222, 4366, 4510, 4654, 4798, 4942, 5086, 5230, 5374, 5518,
    5788, 6058, 6328, 6598, 6868, 7138, 7408, 7678, 7948, 8218,
    8488, 8758, 9028, 9298, 9568, 9838, 10108, 10378, 10648, 10918,
    11844, 12408, 12972, 13536, 14100, 14664, 15228, 15792, 16356, 16920,
]
_IPGX_AU_NZ = [
    1610, 1814, 2123, 2431, 2747, 3019, 3292, 3564, 3836, 4109,
    4343, 4577, 4811, 5045, 5279, 5513, 5747, 5981, 6215, 6449,
    6654, 6859, 7064, 7270, 7475, 7680, 7885, 8090, 8296, 8501,
    8706, 8911, 9116, 9322, 9527, 9732, 9937, 10142, 10348, 10553,
    11340, 11880, 12420, 12960, 13500, 14040, 14580, 15120, 15660, 16200,
]
_IPGX_BR_ZA = [
    2494, 3244, 3605, 3966, 4330, 4704, 5078, 5453, 5827, 6202,
    8513, 10824, 13135, 15446, 17758, 20069, 22380, 24691, 27002, 29314,
    29449, 29585, 29720, 29856, 29992, 30127, 30263, 30398, 30534, 30670,
    30805, 30941, 31076, 31212, 31348, 31483, 31619, 31754, 31890, 32026,
    43999, 46094, 48190, 50285, 52380, 54475, 56570, 58666, 60761, 62856,
]

IPGX_SLAB_RATES = {
    "UAE": [
        1308, 1558, 1858, 2158, 2449, 2689, 2929, 3169, 3409, 3649,
        3758, 3868, 3977, 4086, 4195, 4304, 4414, 4523, 4632, 4741,
        4882, 5022, 5162, 5303, 5443, 5584, 5724, 5864, 6005, 6145,
        6286, 6426, 6566, 6707, 6847, 6988, 7128, 7268, 7409, 7549,
        8442, 8844, 9246, 9648, 10050, 10452, 10854, 11256, 11658, 12060,
    ],
    "SINGAPORE": [
        1320, 1556, 1858, 2159, 2426, 2686, 2945, 3204, 3463, 3722,
        3919, 4116, 4313, 4510, 4706, 4903, 5100, 5297, 5494, 5690,
        5788, 5885, 5982, 6079, 6176, 6274, 6371, 6468, 6565, 6662,
        6760, 6857, 6954, 7051, 7148, 7246, 7343, 7440, 7537, 7634,
        8568, 8976, 9384, 9792, 10200, 10608, 11016, 11424, 11832, 12240,
    ],
    "JAPAN": [
        1362, 1739, 2030, 2322, 2586, 2822, 3059, 3295, 3532, 3768,
        4084, 4399, 4715, 5030, 5346, 5662, 5977, 6293, 6608, 6924,
        7054, 7183, 7313, 7442, 7572, 7702, 7831, 7961, 8090, 8220,
        8350, 8479, 8609, 8738, 8868, 8998, 9127, 9257, 9386, 9516,
        9979, 10454, 10930, 11405, 11880, 12355, 12830, 13306, 13781, 14256,
    ],
    "AUSTRALIA": _IPGX_AU_NZ,
    "NEW ZEALAND": _IPGX_AU_NZ,
    "FRANCE": _IPGX_EU_UK,
    "GERMANY": _IPGX_EU_UK,
    "UK": _IPGX_EU_UK,
    "CANADA": _IPGX_US_CA,
    "USA": _IPGX_US_CA,
    "BRAZIL": _IPGX_BR_ZA,
    "SOUTH AFRICA": _IPGX_BR_ZA,
}

IPGX_FLAT_PER_KG_ABOVE_30 = {
    "USA": 540,
    "UK": 462,
    "GERMANY": 462,
    "FRANCE": 462,
    "CANADA": 462,
    "AUSTRALIA": 540,
    "NEW ZEALAND": 540,
    "JAPAN": 475,
    "SINGAPORE": 408,
    "UAE": 402,
    "BRAZIL": 1001,
    "SOUTH AFRICA": 1001,
}

IPGX_COUNTRY_ALIASES = {
    "UNITED ARAB EMIRATES": "UAE",
    "UAE": "UAE",
    "U.A.E.": "UAE",
    "UNITED STATES OF AMERICA": "USA",
    "UNITED STATES": "USA",
    "USA": "USA",
    "U.S.A.": "USA",
    "UNITED KINGDOM": "UK",
    "GREAT BRITAIN": "UK",
    "UK": "UK",
    "U.K.": "UK",
    "SINGAPORE": "SINGAPORE",
    "JAPAN": "JAPAN",
    "AUSTRALIA": "AUSTRALIA",
    "NEW ZEALAND": "NEW ZEALAND",
    "FRANCE": "FRANCE",
    "GERMANY": "GERMANY",
    "CANADA": "CANADA",
    "BRAZIL": "BRAZIL",
    "SOUTH AFRICA": "SOUTH AFRICA",
}


def resolve_ipgx_key(country_name):
    cleaned = str(country_name).strip().upper()
    if cleaned in IPGX_COUNTRY_ALIASES:
        return IPGX_COUNTRY_ALIASES[cleaned]
    for alias, key in IPGX_COUNTRY_ALIASES.items():
        if alias in cleaned:
            return key
    return None


def calculate_ipgx_rate(country_name, weight_gms, fuel_pct):
    ipgx_key = resolve_ipgx_key(country_name)
    if not ipgx_key:
        return (False, "Not Covered under IPGX", "—", "—", "—", "Not Covered under IPGX")

    if weight_gms > 300000:
        return (True, "Available", "Exceeds Max (300 Kg)", "—", "—", "Exceeds Max Weight")

    wt_kg = weight_gms / 1000.0
    if wt_kg <= 20.0:
        slab_kg = max(0.5, math.ceil(wt_kg * 2.0) / 2.0)
        idx = IPGX_WEIGHT_SLABS.index(slab_kg)
        base_charge = float(IPGX_SLAB_RATES[ipgx_key][idx])
        slab_label = f"{slab_kg:.1f} Kg slab"
    elif wt_kg <= 30.0:
        slab_kg = float(math.ceil(wt_kg))
        idx = IPGX_WEIGHT_SLABS.index(slab_kg)
        base_charge = float(IPGX_SLAB_RATES[ipgx_key][idx])
        slab_label = f"{int(slab_kg)} Kg slab"
    else:
        billed_kg = math.ceil(wt_kg)
        per_kg = IPGX_FLAT_PER_KG_ABOVE_30[ipgx_key]
        base_charge = float(billed_kg * per_kg)
        slab_label = f"{billed_kg} Kg × ₹{per_kg}/kg"

    fuel_amt = round(base_charge * (fuel_pct / 100.0), 2)
    total_incl_gst = round((base_charge + fuel_amt) * 1.18, 2)
    base_incl_gst = round(base_charge * 1.18, 2)
    fuel_incl_gst = round(fuel_amt * 1.18, 2)

    return (
        True,
        "Available",
        f"Within Limit ({slab_label})",
        f"₹ {base_incl_gst:,.2f} (Base ₹{base_charge:,.0f})",
        f"₹ {fuel_incl_gst:,.2f} ({fuel_pct:.1f}% Fuel)",
        f"₹ {total_incl_gst:,.2f}",
    )


def build_customer_comparison_table(country_name, services, fuel_pct):
    """Generates a side-by-side rate comparison across standard international weight slabs."""
    sample_weights_g = [
        ("250 g", 250),
        ("500 g", 500),
        ("1 Kg", 1000),
        ("2 Kg", 2000),
        ("5 Kg", 5000),
        ("10 Kg", 10000),
        ("15 Kg", 15000),
        ("20 Kg", 20000),
    ]
    rows = []
    for label, wt_g in sample_weights_g:
        row_data = {"Weight Slab": label}
        for svc in services:
            is_active = str(svc["avail"]).strip() == "Yes"
            max_kg = svc["max_kg"]
            max_g = int(max_kg * 1000)
            if not is_active or max_kg <= 0 or wt_g > max_g:
                row_data[svc["name"]] = "—"
            else:
                slabs = max(1, math.ceil(wt_g / svc["slab_g"]))
                amt = round(svc["base"] + (slabs - 1) * svc["addl"], 2)
                row_data[svc["name"]] = f"₹ {amt:,.2f}"

        ipgx_cov, _, _, _, _, ipgx_amt = calculate_ipgx_rate(country_name, wt_g, fuel_pct)
        row_data["India Post Global Express (IPGX)"] = ipgx_amt if ipgx_cov else "—"
        rows.append(row_data)
    return pd.DataFrame(rows)


def load_tariff_data(file_path):
    df_lookup = pd.read_excel(file_path, sheet_name="LookupLists")
    df_countries = df_lookup.iloc[:, 4:17].dropna(subset=["Country_Name"]).copy()
    df_avail = pd.read_excel(file_path, sheet_name="Service Availability Master", header=3).dropna(subset=["Country / Destination"]).copy()
    df_delay = pd.read_excel(file_path, sheet_name="Delay in Delivery List", header=3).dropna(subset=["Country / Destination ▼"]).copy()
    return df_countries, df_avail, df_delay


def save_availability_to_excel(file_path, updated_avail_df):
    wb = openpyxl.load_workbook(file_path)
    ws_avail = wb["Service Availability Master"]
    row_map = {str(ws_avail.cell(r, 2).value).strip(): r for r in range(5, ws_avail.max_row + 1) if ws_avail.cell(r, 2).value}
    for _, row in updated_avail_df.iterrows():
        c_name = str(row["Country / Destination"]).strip()
        if c_name in row_map:
            r = row_map[c_name]
            ws_avail.cell(r, 3).value = row.iloc[2]
            ws_avail.cell(r, 5).value = row.iloc[4]
            ws_avail.cell(r, 7).value = row.iloc[6]
            ws_avail.cell(r, 9).value = row.iloc[8]
    wb.save(file_path)


def save_delays_to_excel(file_path, updated_delay_df):
    wb = openpyxl.load_workbook(file_path)
    ws_delay = wb["Delay in Delivery List"]
    for r in range(5, 155):
        for col_i in range(2, 7):
            ws_delay.cell(r, col_i).value = None
    clean_df = updated_delay_df.dropna(subset=["Country / Destination ▼"]).reset_index(drop=True)
    for idx, row in clean_df.iterrows():
        if idx >= 150:
            break
        r = idx + 5
        ws_delay.cell(r, 2).value = row["Country / Destination ▼"]
        ws_delay.cell(r, 3).value = row.get("Affected Product / Category ▼", "All Categories") or "All Categories"
        ws_delay.cell(r, 4).value = row.get("Delay Status ▼", "Active Delay") or "Active Delay"
        ws_delay.cell(r, 5).value = row.get("Reason / Operational Remarks", "")
        days_val = row.get("Est. Delay (Days)")
        ws_delay.cell(r, 6).value = int(days_val) if pd.notna(days_val) and str(days_val).strip() != "" else None
    wb.save(file_path)


@st.dialog("🚫 Service Not Available", width="small")
def show_unavailable_popup(country_name, unavailable_services):
    items_html = "".join(f"<li style='margin:3px 0;'><strong>{s}</strong></li>" for s in unavailable_services)
    html_box = (
        f'<div style="background:#FCE8E6;border:1.5px solid #CE2029;border-left:5px solid #CE2029;'
        f'padding:10px 14px;border-radius:6px;color:#8B0000;font-size:0.9rem;margin-bottom:10px;">'
        f'<div style="font-weight:800;color:#CE2029;margin-bottom:4px;">Destination: {country_name}</div>'
        f'<div>No service available for the following category(s):</div>'
        f'<ul style="margin:6px 0 2px 18px;padding:0;">{items_html}</ul></div>'
    )
    st.markdown(html_box, unsafe_allow_html=True)
    if st.button("OK", key="ack_unavail_btn", use_container_width=True):
        st.session_state.pending_unavail_popup = False
        st.rerun()


@st.dialog("⚠️ Delay in Delivery Alert", width="small")
def show_delay_popup(country_name, delay_records):
    rows_html = ""
    for _, d_row in delay_records.iterrows():
        cat = d_row["Affected Product / Category ▼"]
        reason = d_row["Reason / Operational Remarks"]
        days = d_row["Est. Delay (Days)"]
        reason_txt = reason if pd.notna(reason) and str(reason).strip() != "" else "Operational transit delay"
        day_txt = f" (~{int(days)} days)" if pd.notna(days) else ""
        rows_html += f"<li style='margin:4px 0;'><strong>{cat}:</strong> {reason_txt}{day_txt}</li>"
    html_box = (
        f'<div style="background:#FFFDF0;border:1.5px solid #FFCC00;border-left:5px solid #CE2029;'
        f'padding:10px 14px;border-radius:6px;color:#5C4500;font-size:0.9rem;margin-bottom:10px;">'
        f'<div style="font-weight:800;color:#9E141B;margin-bottom:4px;">Destination: {country_name}</div>'
        f'<div>Delay in delivery reported for:</div>'
        f'<ul style="margin:6px 0 2px 18px;padding:0;">{rows_html}</ul></div>'
    )
    st.markdown(html_box, unsafe_allow_html=True)
    if st.button("OK", key="ack_delay_btn", use_container_width=True):
        st.session_state.pending_delay_popup = False
        st.rerun()


if not os.path.exists(EXCEL_FILE):
    st.error(f"Missing workbook `{EXCEL_FILE}` in the app folder.")
    st.stop()

df_countries, df_avail, df_delay = load_tariff_data(EXCEL_FILE)
country_list = sorted(df_countries["Country_Name"].unique().tolist())

active_role = st.session_state.authenticated_role
is_customer = active_role == "Customer"
is_counter_pa = active_role == "Booking Counter PA"
is_fpo_user = active_role == "FPO User"
is_supervisor = active_role == "Supervisor"

bar_l, bar_r = st.columns([4, 1])
with bar_l:
    st.markdown(
        f"""
        <div style="background-color:#FFFDF2; border:1.5px solid #FFCC00; border-left:6px solid #CE2029;
                    padding:8px 14px; border-radius:6px; color:#8B0000; font-weight:700; margin-bottom:10px;">
            👤 Logged in as: <span style="color:#CE2029;">{active_role}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
with bar_r:
    if st.button("🚪 Switch User / Logout", use_container_width=True):
        st.session_state.authenticated_role = None
        st.session_state.last_alerted_country = None
        st.rerun()

if is_customer:
    tabs = st.tabs(["🧮 Postage Calculator & Rate Comparison"])
    tab_calc = tabs[0]
elif is_counter_pa:
    tabs = st.tabs(["🧮 Counter Postage & Status", "📋 Active Delay Watchlist"])
    tab_calc, tab_pa_delays = tabs[0], tabs[1]
elif is_fpo_user:
    tabs = st.tabs(["🧮 Postage & Service Status", "🛃 FPO Delay Watchlist Manager"])
    tab_calc, tab_fpo = tabs[0], tabs[1]
else:
    tabs = st.tabs(["🧮 Postage & Service Status", "🔐 Supervisor Admin Panel"])
    tab_calc, tab_admin = tabs[0], tabs[1]

with tab_calc:
    current_ipgx_fuel = get_saved_ipgx_fuel()

    col1, col2, col3 = st.columns([2, 1.2, 1])
    with col1:
        default_idx = country_list.index("United States of America") if "United States of America" in country_list else 0
        selected_country = st.selectbox("1. Select Destination Country", country_list, index=default_idx)
    with col2:
        weight_gms = st.number_input("2. Enter Weight (Grams)", min_value=1, max_value=300000, value=1000, step=50)
    with col3:
        st.metric("Equivalent Weight", f"{weight_gms / 1000:.3f} kg")

    c_row = df_countries[df_countries["Country_Name"] == selected_country].iloc[0]
    a_row = df_avail[df_avail["Country / Destination"] == selected_country].iloc[0]

    services = [
        {"name": "EMS Speed Post — Documents", "avail": a_row.iloc[2], "base": c_row["EMS_Doc_First250_GST"], "addl": c_row["EMS_Doc_Add250_GST"], "max_kg": c_row["EMS_Doc_MaxKg"], "slab_g": 250},
        {"name": "EMS Speed Post — Merchandise", "avail": a_row.iloc[4], "base": c_row["EMS_Mer_First250_GST"], "addl": c_row["EMS_Mer_Add250_GST"], "max_kg": c_row["EMS_Mer_MaxKg"], "slab_g": 250},
        {"name": "International Air Parcel", "avail": a_row.iloc[6], "base": c_row["AP_First250_GST"], "addl": c_row["AP_Add250_GST"], "max_kg": c_row["AP_MaxKg"], "slab_g": 250},
        {"name": "International Tracked Packet (ITPS)", "avail": a_row.iloc[8], "base": c_row["ITPS_First50_GST"], "addl": c_row["ITPS_Add50_GST"], "max_kg": c_row["ITPS_MaxKg"], "slab_g": 50},
    ]

    unavailable_list = [s["name"] for s in services if str(s["avail"]).strip() != "Yes" or pd.isna(s["max_kg"]) or s["max_kg"] <= 0]
    active_delays = df_delay[(df_delay["Country / Destination ▼"] == selected_country) & (df_delay["Delay Status ▼"] == "Active Delay")]

    if "last_alerted_country" not in st.session_state:
        st.session_state.last_alerted_country = None
        st.session_state.pending_unavail_popup = False
        st.session_state.pending_delay_popup = False

    if st.session_state.last_alerted_country != selected_country:
        st.session_state.last_alerted_country = selected_country
        st.session_state.pending_unavail_popup = len(unavailable_list) > 0
        st.session_state.pending_delay_popup = not active_delays.empty

    if st.session_state.pending_unavail_popup and unavailable_list:
        show_unavailable_popup(selected_country, unavailable_list)
    elif st.session_state.pending_delay_popup and not active_delays.empty:
        show_delay_popup(selected_country, active_delays)

    if not active_delays.empty:
        for _, d_row in active_delays.iterrows():
            cat = d_row["Affected Product / Category ▼"]
            reason = d_row["Reason / Operational Remarks"]
            days = d_row["Est. Delay (Days)"]
            day_txt = f" (~{int(days)} days)" if pd.notna(days) else ""
            alert_html = (
                f'<div style="background:#FCE8E6;border:2px solid #CE2029;border-left:8px solid #CE2029;'
                f'padding:12px 16px;border-radius:6px;margin:12px 0;color:#8B0000;font-weight:600;">'
                f'⚠️ <strong>DELAY IN DELIVERY ALERT ({selected_country.upper()})</strong> — '
                f'<strong>Category:</strong> {cat} | <strong>Reason:</strong> {reason}{day_txt}</div>'
            )
            st.markdown(alert_html, unsafe_allow_html=True)
    else:
        ok_html = (
            f'<div style="background:#FFFDF0;border:1px solid #FFCC00;border-left:8px solid #FFCC00;'
            f'padding:10px 16px;border-radius:6px;margin:12px 0;color:#5C4500;font-weight:600;">'
            f'✅ <strong>NO DELAY ALERT:</strong> Normal transit schedule active for <strong>{selected_country}</strong>.</div>'
        )
        st.markdown(ok_html, unsafe_allow_html=True)

    results = []
    for svc in services:
        is_active = str(svc["avail"]).strip() == "Yes"
        max_kg = svc["max_kg"]
        max_g = int(max_kg * 1000)
        cat_delayed = not active_delays[active_delays["Affected Product / Category ▼"].isin(["All Categories", svc["name"]])].empty

        if not is_active:
            status_txt, deliv_txt, wt_txt, postage_txt = "Not Available / Suspended", "—", "Service Inactive", "Service Unavailable"
        elif max_kg == 0:
            status_txt, deliv_txt, wt_txt, postage_txt = "Available", ("⚠️ Delay in Delivery" if cat_delayed else "On Time Delivery"), "No Tariff Defined", "No Tariff Defined"
        elif weight_gms > max_g:
            status_txt, deliv_txt, wt_txt, postage_txt = "Available", ("⚠️ Delay in Delivery" if cat_delayed else "On Time Delivery"), f"Exceeds Max ({int(max_kg)} Kg)", "Exceeds Max Weight"
        else:
            status_txt = "Available"
            deliv_txt = "⚠️ Delay in Delivery" if cat_delayed else "On Time Delivery"
            wt_txt = "Within Limit"
            slabs = max(1, math.ceil(weight_gms / svc["slab_g"]))
            postage_txt = f"₹ {round(svc['base'] + (slabs - 1) * svc['addl'], 2):,.2f}"

        results.append({
            "Product / Service Category": svc["name"],
            "Master Service Status": status_txt,
            "Delivery Performance": deliv_txt,
            "Weight Check": wt_txt,
            "Max Weight": f"{int(max_kg)} Kg" if max_kg > 0 else "—",
            "Base / Slab (Incl. GST)": f"₹ {svc['base']:,.2f}" if max_kg > 0 else "—",
            "Addl. Slab / Fuel (Incl. GST)": f"₹ {svc['addl']:,.2f}" if max_kg > 0 else "—",
            "Final Postage (Incl. 18% GST)": postage_txt,
        })

    ipgx_covered, ipgx_status, ipgx_wt, ipgx_base, ipgx_fuel_str, ipgx_final = calculate_ipgx_rate(
        selected_country, weight_gms, current_ipgx_fuel
    )
    ipgx_delayed = not active_delays[
        active_delays["Affected Product / Category ▼"].isin(["All Categories", "India Post Global Express (IPGX)"])
    ].empty
    ipgx_deliv = "—" if not ipgx_covered else ("⚠️ Delay in Delivery" if ipgx_delayed else "On Time Delivery")

    results.append({
        "Product / Service Category": "India Post Global Express (IPGX)",
        "Master Service Status": ipgx_status,
        "Delivery Performance": ipgx_deliv,
        "Weight Check": ipgx_wt,
        "Max Weight": "300 Kg" if ipgx_covered else "—",
        "Base / Slab (Incl. GST)": ipgx_base,
        "Addl. Slab / Fuel (Incl. GST)": ipgx_fuel_str,
        "Final Postage (Incl. 18% GST)": ipgx_final,
    })

    st.subheader("Calculated Postage & Service Status")
    full_df = pd.DataFrame(results)

    if is_customer:
        customer_cols = [
            "Product / Service Category",
            "Max Weight",
            "Final Postage (Incl. 18% GST)",
        ]
        st.dataframe(full_df[customer_cols], use_container_width=True, hide_index=True)

        st.divider()
        st.subheader(f"📊 Service-Wise Rate Comparison Chart — {selected_country} (Incl. 18% GST)")
        comp_df = build_customer_comparison_table(selected_country, services, current_ipgx_fuel)
        st.dataframe(comp_df, use_container_width=True, hide_index=True)
        st.caption(
            "Note: All displayed tariffs are inclusive of 18% GST. India Post Global Express (IPGX) rates are dynamic "
            "and may vary with weekly fuel surcharges. '—' indicates the service is unavailable or exceeds the weight limit."
        )
    else:
        st.dataframe(full_df, use_container_width=True, hide_index=True)
        st.caption(
            f"Staff Operational View ({active_role}) • Active IPGX
