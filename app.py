import math
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="India Post International Tariff Calculator",
    page_icon="📮",
    layout="wide",
)

EXCEL_FILE = "India_Post_International_Tariff_Delay_Alert_Calculator-v9.xlsx"


@st.cache_data
def load_tariff_data(file_path):
    df_lookup = pd.read_excel(file_path, sheet_name="LookupLists")
    df_countries = df_lookup.iloc[:, 4:17].dropna(subset=["Country_Name"]).copy()

    df_avail = pd.read_excel(file_path, sheet_name="Service Availability Master", header=3)
    df_avail = df_avail.dropna(subset=["Country / Destination"]).copy()

    df_delay = pd.read_excel(file_path, sheet_name="Delay in Delivery List", header=3)
    df_delay = df_delay.dropna(subset=["Country / Destination ▼"]).copy()

    return df_countries, df_avail, df_delay


df_countries, df_avail, df_delay = load_tariff_data(EXCEL_FILE)

st.title("📮 India Post International Postage Calculator (Incl. 18% GST)")
st.caption("Live Tariff, Service Availability & Delay in Delivery Alert Portal")

# Input Controls
col1, col2, col3 = st.columns([2, 1.2, 1])
with col1:
    country_list = sorted(df_countries["Country_Name"].unique().tolist())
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

# Delay Alert Check
active_delays = df_delay[
    (df_delay["Country / Destination ▼"] == selected_country)
    & (df_delay["Delay Status ▼"] == "Active Delay")
]

if not active_delays.empty:
    for _, d_row in active_delays.iterrows():
        cat = d_row["Affected Product / Category ▼"]
        reason = d_row["Reason / Operational Remarks"]
        days = d_row["Est. Delay (Days)"]
        day_txt = f" (~{int(days)} days)" if pd.notna(days) else ""
        st.error(
            f"⚠️ **DELAY IN DELIVERY ALERT ({selected_country.upper()})** — "
            f"**Category:** {cat} | **Reason:** {reason}{day_txt}"
        )
else:
    st.success(f"✅ **NO DELAY ALERT:** Normal transit schedule active for **{selected_country}**.")

# Fetch Country Row & Availability Row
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

results = []
for svc in services:
    is_active = str(svc["avail"]).strip() == "Yes"
    max_g = int(svc["max_kg"] * 1000)

    # Check category-specific or all-category delay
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
