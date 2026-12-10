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

# India Post Official Brand Palette:
# Crimson Red: #CE2029 | Deep Maroon: #9E141B | Golden Yellow: #FFCC00 | Warm Cream: #FAF6EE | Pure White: #FFFFFF
st.markdown(
    """
    <style>
        /* Outer Page Canvas */
        .stApp {
            background: linear-gradient(180deg, #FAF6EE 0%, #F4EFE4 100%);
            color: #1F1F1F;
        }

        /* Top India Post Header Banner */
        .indiapost-banner {
            background: linear-gradient(135deg, #CE2029 0%, #9E141B 100%);
            border-bottom: 5px solid #FFCC00;
            border-radius: 10px;
            padding: 18px 24px;
            margin-bottom: 18px;
            box-shadow: 0 4px 14px rgba(206, 32, 41, 0.20);
            display: flex;
            align-items: center;
            justify-content: space-between;
        }
        .indiapost-banner h1 {
            color: #FFFFFF !important;
            font-size: 1.75rem !important;
            margin: 0 !important;
            font-weight: 800 !important;
            letter-spacing: 0.3px;
        }
        .indiapost-banner p {
            color: #FFCC00 !important;
            font-size: 0.98rem !important;
            margin: 4px 0 0 0 !important;
            font-weight: 600 !important;
        }
        .indiapost-badge {
            background-color: #FFCC00;
            color: #8B0000;
            font-weight: 800;
            padding: 8px 14px;
            border-radius: 6px;
            font-size: 0.85rem;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            border: 1px solid #FFFFFF;
            text-align: right;
            line-height: 1.4;
        }

        /* Tabs Bar Styling */
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
            border-bottom: none;
            padding-bottom: 0px;
            margin-bottom: 0px;
        }
        .stTabs [data-baseweb="tab"] {
            background-color: #FFCC00 !important;
            border: 2px solid #CE2029 !important;
            border-bottom: none !important;
            border-radius: 8px 8px 0 0 !important;
            padding: 10px 22px !important;
        }
        .stTabs [data-baseweb="tab"] p, .stTabs [data-baseweb="tab"] span {
            color: #8B0000 !important;
            font-weight: 800 !important;
            font-size: 0.98rem !important;
        }
        .stTabs [aria-selected="true"] {
            background-color: #CE2029 !important;
            border-color: #CE2029 !important;
        }
        .stTabs [aria-selected="true"] p, .stTabs [aria-selected="true"] span {
            color: #FFFFFF !important;
            font-weight: 800 !important;
        }

        /* Background Panel Card for Both Postage Calculator & Admin Panel */
        .stTabs [data-baseweb="tab-panel"] {
            background: linear-gradient(180deg, #FFFFFF 0%, #FFFDF7 100%);
            border: 2px solid #FFCC00;
            border-top: 4px solid #CE2029;
            border-radius: 0 10px 10px 10px;
            padding: 24px 26px 28px 26px;
            box-shadow: 0 6px 18px rgba(158, 20, 27, 0.08);
        }

        /* Input Labels */
        label, .stSelectbox label, .stNumberInput label, .stTextInput label {
            color: #9E141B !important;
            font-weight: 700 !important;
        }

        /* Metric Card (Equivalent Weight) */
        [data-testid="stMetric"] {
            background-color: #FFFDF2;
            border: 2px solid #FFCC00;
            border-left: 6px solid #CE2029;
            border-radius: 8px;
            padding: 10px 14px;
        }
        [data-testid="stMetricLabel"] {
            color: #9E141B !important;
            font-weight: 700 !important;
        }
        [data-testid="stMetricValue"] {
            color: #CE2029 !important;
            font-weight: 800 !important;
        }

        /* Primary & Secondary Buttons */
        .stButton > button, .stFormSubmitButton > button, .stDownloadButton > button {
            background-color: #CE2029 !important;
            color: #FFFFFF !important;
            border: 2px solid #FFCC00 !important;
            border-radius: 6px !important;
            font-weight: 700 !important;
            padding: 0.45rem 1.1rem !important;
        }
        .stButton > button:hover, .stFormSubmitButton > button:hover, .stDownloadButton > button:hover {
            background-color: #FFCC00 !important;
            color: #8B0000 !important;
            border-color: #CE2029 !important;
        }

        /* Subheaders */
        h2, h3 {
            color: #CE2029 !important;
            border-left: 4px solid #FFCC00;
            padding-left: 10px;
        }

        /* Table Container Border */
        [data-testid="stDataFrame"] {
            border: 2px solid #FFCC00;
            border-radius: 8px;
            background-color: #FFFFFF;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

EXCEL_FILE = "India_Post_International_Tariff_Delay_Alert_Calculator-v9.xlsx"
ADMIN_PASSWORD = st.secrets.get("ADMIN_PASSWORD", "indiapost123") if hasattr(st, "secrets") else "indiapost123"


def load_tariff_data(file_path):
    df_lookup = pd.read_excel(file_path, sheet_name="LookupLists")
    df_countries = df_lookup.iloc[:, 4:17].dropna(subset=["Country_Name"]).copy()

    df_avail = pd.read_excel(file_path, sheet_name="Service Availability Master", header=3)
    df_avail = df_avail.dropna(subset=["Country / Destination"]).copy()

    df_delay = pd.read_excel(file_path, sheet_name="Delay in Delivery List", header=3)
    df_delay = df_delay.dropna(subset=["Country / Destination ▼"]).copy()

    return df_countries, df_avail, df_delay


def save_availability_to_excel(file_path, updated_avail_df):
    wb = openpyxl.load_workbook(file_path)
    ws_avail = wb["Service Availability Master"]

    country_row_map = {}
    for r in range(5, ws_avail.max_row + 1):
        c_val = ws_avail.cell(r, 2).value
        if c_val:
            country_row_map[str(c_val).strip()] = r

    for _, row in updated_avail_df.iterrows():
        c_name = str(row["Country / Destination"]).strip()
        if c_name in country_row_map:
            r = country_row_map[c_name]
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


# =========================================================
# SEPARATE POP-UP DIALOGS FOR SUSPENSION & UNUSUAL DELIVERY
# =========================================================
@st.dialog("🚫 SERVICE SUSPENSION NOTICE", width="large")
def show_suspension_popup(country_name, suspended_services):
    st.markdown(
        f"""
        <div style="background-color:#FCE8E6; border:2px solid #CE2029; border-left:8px solid #CE2029;
                    padding:14px 18px; border-radius:8px; color:#8B0000; margin-bottom:12px;">
            <h4 style="margin:0 0 6px 0; color:#CE2029;">Destination: {country_name.upper()}</h4>
            <p style="margin:0; font-weight:600;">
                The following international mail service(s) are currently <strong>SUSPENDED / NOT AVAILABLE</strong>
                for booking to <strong>{country_name}</strong>:
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    for svc_name in suspended_services:
        st.markdown(f"- ❌ **{svc_name}** — *Booking Suspended / Not Available*")

    st.info("Please advise the customer and select an active alternative service if available.")
    if st.button("Acknowledge & Continue", key="ack_suspension_btn"):
        st.session_state.pending_suspension_popup = False
        st.rerun()


@st.dialog("⚠️ UNUSUAL DELIVERY / TRANSIT DELAY ALERT", width="large")
def show_delay_popup(country_name, delay_records):
    st.markdown(
        f"""
        <div style="background-color:#FFFDF0; border:2px solid #FFCC00; border-left:8px solid #CE2029;
                    padding:14px 18px; border-radius:8px; color:#5C4500; margin-bottom:12px;">
            <h4 style="margin:0 0 6px 0; color:#9E141B;">Destination: {country_name.upper()}</h4>
            <p style="margin:0; font-weight:600;">
                Delivery service to <strong>{country_name}</strong> is currently experiencing
                <strong>UNUSUAL TRANSIT CONDITIONS / DELAY IN DELIVERY</strong>:
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    for _, d_row in delay_records.iterrows():
        cat = d_row["Affected Product / Category ▼"]
        reason = d_row["Reason / Operational Remarks"]
        days = d_row["Est. Delay (Days)"]
        day_txt = f"**Estimated Delay:** ~{int(days)} days" if pd.notna(days) else "**Estimated Delay:** Variable"
        reason_txt = reason if pd.notna(reason) and str(reason).strip() != "" else "Operational / routing disruption"
        st.markdown(
            f"- ⏳ **Category:** `{cat}`  \n"
            f"  **Reason:** {reason_txt} | {day_txt}"
        )

    st.warning("Inform the sender about expected transit delays prior to booking.")
    if st.button("Acknowledge Delay Notice", key="ack_delay_btn"):
        st.session_state.pending_delay_popup = False
        st.rerun()


if not os.path.exists(EXCEL_FILE):
    st.error(f"Missing workbook `{EXCEL_FILE}` in the app folder.")
    st.stop()

df_countries, df_avail, df_delay = load_tariff_data(EXCEL_FILE)
country_list = sorted(df_countries["Country_Name"].unique().tolist())

# India Post Branded Header Banner
st.markdown(
    """
    <div class="indiapost-banner">
        <div>
            <h1>📮 INDIA POST — International Mails Tariff Portal</h1>
            <p>Dak Ghar Niryat Kendra • Live Postage, Service Availability & Delay Watchlist</p>
        </div>
        <div class="indiapost-badge">
            International Business Centre,<br>
            O/o The Director<br>
            Foreign Post,<br>
            Chennai 600001
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_calc, tab_admin = st.tabs(["🧮 Postage Calculator", "🔐 Supervisor Admin Panel"])

# =========================================================
# TAB 1: COUNTER POSTAGE CALCULATOR
# =========================================================
with tab_calc:
    col1, col2, col3 = st.columns([2, 1.2, 1])
    with col1:
        default_idx = country_list.index("United States of America") if "United States of America" in country_list else 0
        selected_country = st.selectbox("1. Select Destination Country", country_list, index=default_idx)

    with col2:
        weight_gms = st.number_input(
            "2. Enter Weight in Grams",
            min_value=1,
            max_value=35000,
            value=1000,
            step=50,
        )

    with col3:
        st.metric("Equivalent Weight", f"{weight_gms / 1000:.3f} kg")

    c_row = df_countries[df_countries["Country_Name"] == selected_country].iloc[0]
    a_row = df_avail[df_avail["Country / Destination"] == selected_country].iloc[0]

    services = [
        {
            "name": "EMS Speed Post — Documents",
            "avail": a_row.iloc[2],
            "base": c_row["EMS_Doc_First250_GST"],
            "addl": c_row["EMS_Doc_Add250_GST"],
            "max_kg": c_row["EMS_Doc_MaxKg"],
            "slab_g": 250,
        },
        {
            "name": "EMS Speed Post — Merchandise",
            "avail": a_row.iloc[4],
            "base": c_row["EMS_Mer_First250_GST"],
            "addl": c_row["EMS_Mer_Add250_GST"],
            "max_kg": c_row["EMS_Mer_MaxKg"],
            "slab_g": 250,
        },
        {
            "name": "International Air Parcel",
            "avail": a_row.iloc[6],
            "base": c_row["AP_First250_GST"],
            "addl": c_row["AP_Add250_GST"],
            "max_kg": c_row["AP_MaxKg"],
            "slab_g": 250,
        },
        {
            "name": "International Tracked Packet (ITPS)",
            "avail": a_row.iloc[8],
            "base": c_row["ITPS_First50_GST"],
            "addl": c_row["ITPS_Add50_GST"],
            "max_kg": c_row["ITPS_MaxKg"],
            "slab_g": 50,
        },
    ]

    # Identify suspended services & active delays for selected country
    suspended_list = [svc["name"] for svc in services if str(svc["avail"]).strip() != "Yes"]
    active_delays = df_delay[
        (df_delay["Country / Destination ▼"] == selected_country)
        & (df_delay["Delay Status ▼"] == "Active Delay")
    ]

    # Trigger separate pop-ups once whenever the user selects a country with suspensions or unusual delivery delays
    if "last_alerted_country" not in st.session_state:
        st.session_state.last_alerted_country = None
        st.session_state.pending_suspension_popup = False
        st.session_state.pending_delay_popup = False

    if st.session_state.last_alerted_country != selected_country:
        st.session_state.last_alerted_country = selected_country
        st.session_state.pending_suspension_popup = len(suspended_list) > 0
        st.session_state.pending_delay_popup = not active_delays.empty

    # Show Suspension Pop-up first; once acknowledged, show Unusual Delivery Pop-up separately
    if st.session_state.pending_suspension_popup and suspended_list:
        show_suspension_popup(selected_country, suspended_list)
    elif st.session_state.pending_delay_popup and not active_delays.empty:
        show_delay_popup(selected_country, active_delays)

    # Persistent inline alert banners + quick re-open buttons on the main screen
    if suspended_list:
        st.markdown(
            f"""
            <div style="background-color:#FCE8E6; border:2px solid #CE2029; border-left:8px solid #CE2029;
                        padding:10px 16px; border-radius:6px; margin:8px 0; color:#8B0000; font-weight:600;">
                🚫 <strong>SERVICE SUSPENSION NOTICE ({selected_country.upper()}):</strong>
                Suspended Categories — <strong>{", ".join(suspended_list)}</strong>
            </div>
            """,
            unsafe_allow_html=True,
        )

    if not active_delays.empty:
        for _, d_row in active_delays.iterrows():
            cat = d_row["Affected Product / Category ▼"]
            reason = d_row["Reason / Operational Remarks"]
            days = d_row["Est. Delay (Days)"]
            day_txt = f" (~{int(days)} days)" if pd.notna(days) else ""
            st.markdown(
                f"""
                <div style="background-color:#FFF8E7; border:2px solid #CE2029; border-left:8px solid #FFCC00;
                            padding:10px 16px; border-radius:6px; margin:8px 0; color:#8B0000; font-weight:600;">
                    ⚠️ <strong>UNUSUAL DELIVERY / DELAY ALERT ({selected_country.upper()})</strong> —
                    <strong>Category:</strong> {cat} | <strong>Reason:</strong> {reason}{day_txt}
                </div>
                """,
                unsafe_allow_html=True,
            )

    if not suspended_list and active_delays.empty:
        st.markdown(
            f"""
            <div style="background-color:#FFFDF0; border:1px solid #FFCC00; border-left:8px solid #FFCC00;
                        padding:10px 16px; border-radius:6px; margin:10px 0; color:#5C4500; font-weight:600;">
                ✅ <strong>NORMAL SERVICE:</strong> All listed services are active with normal transit schedule for <strong>{selected_country}</strong>.
            </div>
            """,
            unsafe_allow_html=True,
        )

    results = []
    for svc in services:
        is_active = str(svc["avail"]).strip() == "Yes"
        max_g = int(svc["max_kg"] * 1000)

        cat_delayed = not active_delays[
            active_delays["Affected Product / Category ▼"].isin(["All Categories", svc["name"]])
        ].empty

        if not is_active:
            status_txt = "Not Available / Suspended"
            deliv_txt = "—"
            wt_txt = "Service Inactive"
            postage_txt = "Service Unavailable"
        elif svc["max_kg"] == 0:
            status_txt = "Available"
            deliv_txt = "⚠️ Delay in Delivery" if cat_delayed else "On Time Delivery"
            wt_txt = "No Tariff Defined"
            postage_txt = "No Tariff Defined"
        elif weight_gms > max_g:
            status_txt = "Available"
            deliv_txt = "⚠️ Delay in Delivery" if cat_delayed else "On Time Delivery"
            wt_txt = f"Exceeds Max ({int(svc['max_kg'])} Kg)"
            postage_txt = "Exceeds Max Weight"
        else:
            status_txt = "Available"
            deliv_txt = "⚠️ Delay in Delivery" if cat_delayed else "On Time Delivery"
            wt_txt = "Within Limit"
            slabs = max(1, math.ceil(weight_gms / svc["slab_g"]))
            total_postage = round(svc["base"] + (slabs - 1) * svc["addl"], 2)
            postage_txt = f"₹ {total_postage:,.2f}"

        results.append(
            {
                "Product / Service Category": svc["name"],
                "Master Service Status": status_txt,
                "Delivery Performance": deliv_txt,
                "Weight Check": wt_txt,
                "Max Weight": f"{int(svc['max_kg'])} Kg" if svc["max_kg"] > 0 else "—",
                "Base Slab (Incl. GST)": f"₹ {svc['base']:,.2f}" if svc["max_kg"] > 0 else "—",
                "Addl. Slab (Incl. GST)": f"₹ {svc['addl']:,.2f}" if svc["max_kg"] > 0 else "—",
                "Final Postage (Incl. 18% GST)": postage_txt,
            }
        )

    st.subheader("Calculated Postage & Service Status")
    st.dataframe(pd.DataFrame(results), use_container_width=True, hide_index=True)

# =========================================================
# TAB 2: SUPERVISOR ADMIN PANEL
# =========================================================
with tab_admin:
    st.subheader("Supervisor Operational Controls")
    if "admin_authenticated" not in st.session_state:
        st.session_state.admin_authenticated = False

    if not st.session_state.admin_authenticated:
        pwd = st.text_input("Enter Supervisor Password", type="password", placeholder="Enter password")
        if st.button("Unlock Admin Panel"):
            if pwd == ADMIN_PASSWORD:
                st.session_state.admin_authenticated = True
                st.rerun()
            else:
                st.error("Incorrect password.")
    else:
        top_bar_l, top_bar_r = st.columns([3, 1])
        with top_bar_l:
            st.info("Authenticated as Supervisor. Changes saved below update the live calculator immediately.")
        with top_bar_r:
            if st.button("Lock Panel"):
                st.session_state.admin_authenticated = False
                st.rerun()

        st.divider()

        st.markdown("### 1. Manage Delay in Delivery Watchlist")
        with st.form("add_delay_form", clear_on_submit=True):
            f1, f2, f3, f4 = st.columns([1.8, 1.8, 2.2, 1])
            with f1:
                new_delay_country = st.selectbox("Destination Country", country_list)
            with f2:
                new_delay_cat = st.selectbox(
                    "Affected Category",
                    [
                        "All Categories",
                        "EMS Speed Post — Documents",
                        "EMS Speed Post — Merchandise",
                        "International Air Parcel",
                        "International Tracked Packet (ITPS)",
                    ],
                )
            with f3:
                new_delay_reason = st.text_input("Reason / Operational Remarks", placeholder="e.g., Airspace / customs hold")
            with f4:
                new_delay_days = st.number_input("Est. Delay (Days)", min_value=1, max_value=90, value=7)

            submitted_delay = st.form_submit_button("➕ Add Active Delay Alert")
            if submitted_delay:
                new_row = pd.DataFrame(
                    [
                        {
                            "Sl. No.": len(df_delay) + 1,
                            "Country / Destination ▼": new_delay_country,
                            "Affected Product / Category ▼": new_delay_cat,
                            "Delay Status ▼": "Active Delay",
                            "Reason / Operational Remarks": new_delay_reason,
                            "Est. Delay (Days)": new_delay_days,
                        }
                    ]
                )
                updated_delay_df = pd.concat([df_delay, new_row], ignore_index=True)
                save_delays_to_excel(EXCEL_FILE, updated_delay_df)
                st.session_state.last_alerted_country = None
                st.success(f"Added Active Delay alert for {new_delay_country} ({new_delay_cat}).")
                st.rerun()

        st.markdown("**Current Watchlist Entries (Edit Status to 'Resolved' or delete rows directly, then click Save):**")
        editable_delay_cols = [
            "Country / Destination ▼",
            "Affected Product / Category ▼",
            "Delay Status ▼",
            "Reason / Operational Remarks",
            "Est. Delay (Days)",
        ]
        edited_delays = st.data_editor(
            df_delay[editable_delay_cols],
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Country / Destination ▼": st.column_config.SelectboxColumn("Country / Destination", options=country_list, required=True),
                "Affected Product / Category ▼": st.column_config.SelectboxColumn(
                    "Affected Category",
                    options=[
                        "All Categories",
                        "EMS Speed Post — Documents",
                        "EMS Speed Post — Merchandise",
                        "International Air Parcel",
                        "International Tracked Packet (ITPS)",
                    ],
                    required=True,
                ),
                "Delay Status ▼": st.column_config.SelectboxColumn("Delay Status", options=["Active Delay", "Resolved"], required=True),
                "Est. Delay (Days)": st.column_config.NumberColumn("Est. Delay (Days)", min_value=1, max_value=90),
            },
            key="delay_editor",
        )
        if st.button("💾 Save Delay Watchlist Changes"):
            save_delays_to_excel(EXCEL_FILE, edited_delays)
            st.session_state.last_alerted_country = None
            st.success("Delay in Delivery Watchlist saved!")
            st.rerun()

        st.divider()

        st.markdown("### 2. Update Category-Wise Service Availability (`Yes` / `No`)")
        search_cntry = st.text_input("Filter countries by name", placeholder="Type country name (e.g., France, Japan, United Arab Emirates)...")

        avail_cols = list(df_avail.columns)
        col_country = avail_cols[1]
        col_doc = avail_cols[2]
        col_mer = avail_cols[4]
        col_ap = avail_cols[6]
        col_itps = avail_cols[8]

        display_avail = df_avail[[col_country, col_doc, col_mer, col_ap, col_itps]].copy()
        if search_cntry.strip():
            display_avail = display_avail[
                display_avail[col_country].str.contains(search_cntry.strip(), case=False, na=False)
            ]

        edited_avail = st.data_editor(
            display_avail,
            use_container_width=True,
            hide_index=True,
            disabled=[col_country],
            column_config={
                col_doc: st.column_config.SelectboxColumn("EMS Documents", options=["Yes", "No"], required=True),
                col_mer: st.column_config.SelectboxColumn("EMS Merchandise", options=["Yes", "No"], required=True),
                col_ap: st.column_config.SelectboxColumn("Air Parcel", options=["Yes", "No"], required=True),
                col_itps: st.column_config.SelectboxColumn("ITPS Packet", options=["Yes", "No"], required=True),
            },
            key="avail_editor",
        )

        if st.button("💾 Save Service Availability Changes"):
            full_avail = df_avail.copy()
            for _, erow in edited_avail.iterrows():
                mask = full_avail[col_country] == erow[col_country]
                full_avail.loc[mask, col_doc] = erow[col_doc]
                full_avail.loc[mask, col_mer] = erow[col_mer]
                full_avail.loc[mask, col_ap] = erow[col_ap]
                full_avail.loc[mask, col_itps] = erow[col_itps]
            save_availability_to_excel(EXCEL_FILE, full_avail)
            st.session_state.last_alerted_country = None
            st.success("Service Availability Master updated!")
            st.rerun()

        st.divider()
        with open(EXCEL_FILE, "rb") as f_excel:
            st.download_button(
                label="📥 Download Updated Master Excel (.xlsx)",
                data=f_excel,
                file_name=EXCEL_FILE,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
