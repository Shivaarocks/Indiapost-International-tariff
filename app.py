from datetime import datetime, timedelta, timezone
import io
import json
import math
import os
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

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
        .stButton > button, .stFormSubmitButton > button, .stDownloadButton > button {
            background-color: #CE2029 !important; color: #FFFFFF !important; border: 2px solid #FFCC00 !important; border-radius: 6px !important; font-weight: 700 !important;
        }
        .stButton > button:hover, .stFormSubmitButton > button:hover, .stDownloadButton > button:hover {
            background-color: #FFCC00 !important; color: #8B0000 !important; border-color: #CE2029 !important;
        }
        h2, h3 { color: #CE2029 !important; border-left: 4px solid #FFCC00; padding-left: 10px; }
        [data-testid="stDataFrame"] { border: 2px solid #FFCC00; border-radius: 8px; background-color: #FFFFFF; }
        div[data-testid="stDialog"] div[role="dialog"] {
            max-width: 440px !important; border: 2px solid #CE2029 !important; border-top: 5px solid #FFCC00 !important; border-radius: 10px !important; padding: 14px 18px !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

EXCEL_FILE = "India_Post_International_Tariff_Delay_Alert_Calculator-v9.xlsx"
IPGX_CONFIG_FILE = "ipgx_config.json"
ROUTING_CONFIG_FILE = "routing_config.json"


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
    "Supervisor": get_secret("ADMIN_PASSWORD", "indiapost123"),
}


def get_ipgx_fuel():
    if os.path.exists(IPGX_CONFIG_FILE):
        try:
            with open(IPGX_CONFIG_FILE, "r", encoding="utf-8") as f:
                return float(json.load(f).get("fuel_pct", 0.0))
        except Exception:
            return 0.0
    return 0.0


def set_ipgx_fuel(val):
    with open(IPGX_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump({"fuel_pct": float(val)}, f)


def load_routing_data(country_list):
    """Loads destination airline routing records including Direct, Transit via Third Country (Closed/Open), and Suspended routes."""
    saved_map = {}
    if os.path.exists(ROUTING_CONFIG_FILE):
        try:
            with open(ROUTING_CONFIG_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
                if isinstance(raw, dict):
                    saved_map = raw
                elif isinstance(raw, list):
                    for item in raw:
                        c = str(item.get("Destination", "")).strip()
                        if c:
                            saved_map[c] = item
        except Exception:
            saved_map = {}

    rows = []
    for c in country_list:
        rec = saved_map.get(c, {})
        raw_conn = str(rec.get("Connectivity Type", "Transit via Other Country (LEG 1 + LEG 2)")).strip()
        if raw_conn == "Suspended" or raw_conn.startswith("Suspended"):
            conn_type = "Suspended"
            susp_type = rec.get("Suspension Type", "Temporary Suspension")
            if susp_type not in ["Temporary Suspension", "No Service Available"]:
                susp_type = "Temporary Suspension"
            dir_mode = "—"
            transit_country = "—"
            transit_mode = "—"
            leg1 = "—"
            leg2 = "—"
        elif raw_conn.startswith("Direct"):
            conn_type = "Direct"
            susp_type = "—"
            dir_mode = rec.get("Direct Mode", "Airlift from Chennai (MAA)")
            if dir_mode not in ["Ramp Transfer", "Airlift from Chennai (MAA)"]:
                dir_mode = "Airlift from Chennai (MAA)"
            transit_country = "—"
            transit_mode = "—"
            leg1 = rec.get("LEG 1 Airline & Sector", "")
            leg2 = "—"
        else:
            conn_type = "Transit via Other Country (LEG 1 + LEG 2)"
            susp_type = "—"
            dir_mode = "—"
            transit_country = str(rec.get("Transit Country", "") or "").strip()
            t_mode = str(rec.get("Transit Type", "Closed Transit")).strip()
            transit_mode = t_mode if t_mode in ["Closed Transit", "Open Transit"] else "Closed Transit"
            leg1 = rec.get("LEG 1 Airline & Sector", "")
            leg2 = rec.get("LEG 2 Airline & Sector", "")

        rows.append({
            "Destination": c,
            "Connectivity Type": conn_type,
            "Direct Mode": dir_mode,
            "Transit Country": transit_country if transit_country else ("—" if conn_type != "Transit via Other Country (LEG 1 + LEG 2)" else ""),
            "Transit Type": transit_mode,
            "Suspension Type": susp_type,
            "LEG 1 Airline & Sector": leg1,
            "LEG 2 Airline & Sector": leg2,
            "Remarks": rec.get("Remarks", ""),
        })
    return pd.DataFrame(rows)


def save_routing_data(df_routing):
    payload = {}
    for _, row in df_routing.iterrows():
        dest = str(row["Destination"]).strip()
        if not dest:
            continue
        conn_type = str(row["Connectivity Type"]).strip()
        if conn_type == "Suspended":
            susp_type = str(row.get("Suspension Type", "Temporary Suspension")).strip()
            if susp_type not in ["Temporary Suspension", "No Service Available"]:
                susp_type = "Temporary Suspension"
            payload[dest] = {
                "Destination": dest,
                "Connectivity Type": "Suspended",
                "Direct Mode": "—",
                "Transit Country": "—",
                "Transit Type": "—",
                "Suspension Type": susp_type,
                "LEG 1 Airline & Sector": "—",
                "LEG 2 Airline & Sector": "—",
                "Remarks": str(row.get("Remarks", "") or "").strip(),
            }
        elif conn_type == "Direct":
            direct_mode = str(row.get("Direct Mode", "Airlift from Chennai (MAA)")).strip()
            if direct_mode not in ["Ramp Transfer", "Airlift from Chennai (MAA)"]:
                direct_mode = "Airlift from Chennai (MAA)"
            payload[dest] = {
                "Destination": dest,
                "Connectivity Type": "Direct",
                "Direct Mode": direct_mode,
                "Transit Country": "—",
                "Transit Type": "—",
                "Suspension Type": "—",
                "LEG 1 Airline & Sector": str(row.get("LEG 1 Airline & Sector", "") or "").strip(),
                "LEG 2 Airline & Sector": "—",
                "Remarks": str(row.get("Remarks", "") or "").strip(),
            }
        else:
            t_country = str(row.get("Transit Country", "") or "").strip()
            if t_country == "—":
                t_country = ""
            t_mode = str(row.get("Transit Type", "Closed Transit")).strip()
            if t_mode not in ["Closed Transit", "Open Transit"]:
                t_mode = "Closed Transit"
            payload[dest] = {
                "Destination": dest,
                "Connectivity Type": "Transit via Other Country (LEG 1 + LEG 2)",
                "Direct Mode": "—",
                "Transit Country": t_country,
                "Transit Type": t_mode,
                "Suspension Type": "—",
                "LEG 1 Airline & Sector": str(row.get("LEG 1 Airline & Sector", "") or "").strip(),
                "LEG 2 Airline & Sector": str(row.get("LEG 2 Airline & Sector", "") or "").strip(),
                "Remarks": str(row.get("Remarks", "") or "").strip(),
            }
    with open(ROUTING_CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)


def generate_routing_excel(summary_df, full_routing_df, generated_ts):
    """Generates formatted Excel workbook for all destinations routing directory & dashboard summary."""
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

    ws.merge_cells(f"A2:{end_col_letter}2")
    ws["A2"] = f"Total Destinations Covered: {len(full_routing_df)} | Ex-Chennai Airport (MAA) | Report Generated on: {generated_ts}"
    ws["A2"].fill = gold_fill
    ws["A2"].font = maroon_font
    ws.row_dimensions[2].height = 20

    ws.merge_cells(f"A4:{end_col_letter}4")
    ws["A4"] = "Routing Summary Dashboard (Direct, Transit via Other Country & Suspended Routes Breakdown)"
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
            cell.alignment = Alignment(horizontal="left" if c_idx in (1, 4, 7, 8, 9) else "center", vertical="center")

    footer_r = ws.max_row + 2
    ws.cell(footer_r, 1, f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001  |  Report Generated on: {generated_ts}").font = maroon_font

    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.row not in (1, 2, 4, dir_title_r) and cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(15, min(max_len + 4, 34))

    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_routing_pdf(summary_df, full_routing_df, generated_ts):
    """Generates landscape A4 PDF report for all destinations routing directory & dashboard summary."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=18, rightMargin=18, topMargin=18, bottomMargin=18)
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle("RTitle", parent=styles["Heading1"], fontSize=13, textColor=colors.HexColor("#CE2029"), spaceAfter=4)
    sub_style = ParagraphStyle("RSub", parent=styles["Normal"], fontSize=8.8, textColor=colors.HexColor("#5C4500"), spaceAfter=8)
    sec_style = ParagraphStyle("RSec", parent=styles["Heading2"], fontSize=10, textColor=colors.HexColor("#9E141B"), spaceBefore=7, spaceAfter=4)
    cell_style = ParagraphStyle("RCell", parent=styles["Normal"], fontSize=7.2, leading=9.2)
    hdr_style = ParagraphStyle("RHdr", parent=styles["Normal"], fontSize=7.2, leading=9.2, textColor=colors.white, fontName="Helvetica-Bold")
    foot_style = ParagraphStyle("RFoot", parent=styles["Normal"], fontSize=8.2, textColor=colors.HexColor("#8B0000"), alignment=1, spaceBefore=10)

    story = [
        Paragraph("INDIA POST — International Mail Routing & Airline Connectivity (All Destinations)", title_style),
        Paragraph(
            f"<b>Total Destinations:</b> {len(full_routing_df)} &nbsp;|&nbsp; <b>Origin Hub:</b> Foreign Post Office, Chennai (MAA) &nbsp;|&nbsp; "
            f"<b>Report Generated on:</b> {generated_ts}",
            sub_style,
        ),
        Paragraph("Routing Summary Dashboard (Direct, Transit via Other Country & Suspended Routes Breakdown)", sec_style),
    ]

    avail_w = landscape(A4)[0] - 36

    sum_data = [[Paragraph(str(c), hdr_style) for c in summary_df.columns]]
    for row in summary_df.itertuples(index=False):
        sum_data.append([Paragraph(str(v), cell_style) for v in row])
    sum_tbl = Table(sum_data, colWidths=[avail_w * 0.42, avail_w * 0.16, avail_w * 0.42], repeatRows=1)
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
        avail_w * 0.12,
        avail_w * 0.12,
        avail_w * 0.11,
        avail_w * 0.11,
        avail_w * 0.09,
        avail_w * 0.10,
        avail_w * 0.13,
        avail_w * 0.13,
        avail_w * 0.09,
    ]
    dir_tbl = Table(dir_data, colWidths=dir_widths, repeatRows=1)
    dir_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#CE2029")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FFFDF5")]),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D9C9A3")),
        ("LINEABOVE", (0, 0), (-1, 0), 2, colors.HexColor("#FFCC00")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.append(dir_tbl)
    story.append(
        Paragraph(
            f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001 &nbsp;|&nbsp; Report Generated on: {generated_ts}",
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


if "authenticated_role" not in st.session_state:
    st.session_state.authenticated_role = None

if st.session_state.authenticated_role not in ["Customer", "Booking Counter PA", "FPO User", "Supervisor"]:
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
        selected_type = st.selectbox("Select User Type", ["Customer", "Booking Counter PA", "FPO User", "Supervisor"])
        if selected_type == "Customer":
            st.info("Public tariff lookup & rate comparison mode — no password required.")
            if st.button("Enter Customer Portal →", use_container_width=True):
                st.session_state.authenticated_role = "Customer"
                st.session_state.last_alerted_country = None
                st.rerun()
        else:
            pwd_input = st.text_input(f"Enter {selected_type} Password", type="password", placeholder="Enter password")
            if st.button(f"Login as {selected_type} →", use_container_width=True):
                if pwd_input == ROLE_PASSWORDS[selected_type]:
                    st.session_state.authenticated_role = selected_type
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
    fuel_amt = round(base * (fuel_pct / 100.0), 2)
    total = round((base + fuel_amt) * 1.18, 2)
    return (True, "Available", f"Within Limit ({lbl})", f"₹ {base * 1.18:,.2f} (Base ₹{base:,.0f})", f"₹ {fuel_amt * 1.18:,.2f} ({fuel_pct:.1f}% Fuel)", f"₹ {total:,.2f}")


def build_comparison(country_name, services, fuel_pct):
    slabs_g = [("250 g", 250), ("500 g", 500), ("1 Kg", 1000), ("2 Kg", 2000), ("5 Kg", 5000), ("10 Kg", 10000), ("15 Kg", 15000), ("20 Kg", 20000)]
    rows = []
    for lbl, wg in slabs_g:
        r = {"Weight Slab": lbl}
        for s in services:
            if str(s["avail"]).strip() != "Yes" or s["max_kg"] <= 0 or wg > int(s["max_kg"] * 1000):
                r[s["name"]] = "—"
            else:
                n = max(1, math.ceil(wg / s["slab_g"]))
                r[s["name"]] = f"₹ {round(s['base'] + (n - 1) * s['addl'], 2):,.2f}"
        cov, _, _, _, _, ipgx_amt = calc_ipgx(country_name, wg, fuel_pct)
        r["India Post Global Express (IPGX)"] = ipgx_amt if cov else "—"
        rows.append(r)
    return pd.DataFrame(rows)


def generate_tariff_excel(country_name, weight_gms, tariff_df, comp_df, generated_ts):
    buf = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tariff Quote"

    red_fill = PatternFill(start_color="CE2029", end_color="CE2029", fill_type="solid")
    gold_fill = PatternFill(start_color="FFCC00", end_color="FFCC00", fill_type="solid")
    cream_fill = PatternFill(start_color="FFFDF5", end_color="FFFDF5", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True, size=11)
    maroon_font = Font(color="8B0000", bold=True, size=10)
    thin = Side(style="thin", color="D9C9A3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    num_cols = max(len(tariff_df.columns), len(comp_df.columns) if comp_df is not None else 3)
    end_col_letter = openpyxl.utils.get_column_letter(num_cols)

    ws.merge_cells(f"A1:{end_col_letter}1")
    ws["A1"] = f"INDIA POST — International Mails Tariff Quote ({country_name})"
    ws["A1"].fill = red_fill
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=13)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 26

    ws.merge_cells(f"A2:{end_col_letter}2")
    ws["A2"] = f"Destination: {country_name} | Weight: {weight_gms} g ({weight_gms/1000:.3f} kg) | All Rates Incl. 18% GST | Report Generated on: {generated_ts}"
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

    for r_idx, row in enumerate(tariff_df.itertuples(index=False), start=start_r + 1):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(r_idx, c_idx, str(val))
            cell.border = border
            if r_idx % 2 == 1:
                cell.fill = cream_fill
            cell.alignment = Alignment(horizontal="left" if c_idx == 1 else "center", vertical="center")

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
        ws.column_dimensions[col_letter].width = max(16, min(max_len + 4, 34))

    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_tariff_pdf(country_name, weight_gms, tariff_df, comp_df, generated_ts):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=24, rightMargin=24, topMargin=22, bottomMargin=22)
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle("IPTitle", parent=styles["Heading1"], fontSize=14, textColor=colors.HexColor("#CE2029"), spaceAfter=4)
    sub_style = ParagraphStyle("IPSub", parent=styles["Normal"], fontSize=9.5, textColor=colors.HexColor("#5C4500"), spaceAfter=10)
    sec_style = ParagraphStyle("IPSec", parent=styles["Heading2"], fontSize=11, textColor=colors.HexColor("#9E141B"), spaceBefore=10, spaceAfter=6)
    cell_style = ParagraphStyle("IPCell", parent=styles["Normal"], fontSize=8.5, leading=10.5)
    hdr_style = ParagraphStyle("IPHdr", parent=styles["Normal"], fontSize=8.5, leading=10.5, textColor=colors.white, fontName="Helvetica-Bold")
    foot_style = ParagraphStyle("IPFoot", parent=styles["Normal"], fontSize=8.5, textColor=colors.HexColor("#8B0000"), alignment=1, spaceBefore=12)

    story = [
        Paragraph(f"INDIA POST — International Mails Tariff Quote ({country_name})", title_style),
        Paragraph(
            f"<b>Destination:</b> {country_name} &nbsp;|&nbsp; <b>Weight:</b> {weight_gms} g ({weight_gms/1000:.3f} kg) &nbsp;|&nbsp; "
            f"All tariffs inclusive of 18% GST &nbsp;|&nbsp; <b>Report Generated on:</b> {generated_ts}",
            sub_style,
        ),
    ]

    def df_to_rl_table(df_in):
        data = [[Paragraph(str(c).replace("₹", "Rs."), hdr_style) for c in df_in.columns]]
        for row in df_in.itertuples(index=False):
            data.append([Paragraph(str(v).replace("₹", "Rs."), cell_style) for v in row])
        avail_w = landscape(A4)[0] - 48
        col_w = [avail_w / len(df_in.columns)] * len(df_in.columns)
        tbl = Table(data, colWidths=col_w, repeatRows=1)
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#CE2029")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FFFDF5")]),
            ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#D9C9A3")),
            ("LINEABOVE", (0, 0), (-1, 0), 2, colors.HexColor("#FFCC00")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ]))
        return tbl

    story.append(df_to_rl_table(tariff_df))

    if comp_df is not None and not comp_df.empty:
        story.append(Spacer(1, 8))
        story.append(Paragraph(f"Service-Wise Rate Comparison Chart — {country_name} (Incl. 18% GST)", sec_style))
        story.append(df_to_rl_table(comp_df))

    story.append(
        Paragraph(
            f"International Business Centre, O/o The Director, Foreign Post, Chennai 600001 &nbsp;|&nbsp; Report Generated on: {generated_ts}",
            foot_style,
        )
    )
    doc.build(story)
    buf.seek(0)
    return buf.getvalue()


def load_data(path):
    lk = pd.read_excel(path, sheet_name="LookupLists").iloc[:, 4:17].dropna(subset=["Country_Name"]).copy()
    av = pd.read_excel(path, sheet_name="Service Availability Master", header=3).dropna(subset=["Country / Destination"]).copy()
    dl = pd.read_excel(path, sheet_name="Delay in Delivery List", header=3).dropna(subset=["Country / Destination ▼"]).copy()
    return lk, av, dl


def save_avail(path, df_u):
    wb = openpyxl.load_workbook(path)
    ws = wb["Service Availability Master"]
    rmap = {str(ws.cell(r, 2).value).strip(): r for r in range(5, ws.max_row + 1) if ws.cell(r, 2).value}
    for _, row in df_u.iterrows():
        cn = str(row["Country / Destination"]).strip()
        if cn in rmap:
            r = rmap[cn]
            ws.cell(r, 3).value, ws.cell(r, 5).value, ws.cell(r, 7).value, ws.cell(r, 9).value = row.iloc[2], row.iloc[4], row.iloc[6], row.iloc[8]
    wb.save(path)


def save_delays(path, df_u):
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
    st.error(f"Missing workbook `{EXCEL_FILE}` in the app folder.")
    render_footer()
    st.stop()

df_countries, df_avail, df_delay = load_data(EXCEL_FILE)
country_list = sorted(df_countries["Country_Name"].unique().tolist())

role = st.session_state.authenticated_role
is_cust, is_pa, is_fpo, is_sup = role == "Customer", role == "Booking Counter PA", role == "FPO User", role == "Supervisor"

bl, br = st.columns([4, 1])
with bl:
    st.markdown(
        f'<div style="background:#FFFDF2;border:1.5px solid #FFCC00;border-left:6px solid #CE2029;padding:8px 14px;border-radius:6px;color:#8B0000;font-weight:700;margin-bottom:10px;">'
        f'👤 Logged in as: <span style="color:#CE2029;">{role}</span></div>',
        unsafe_allow_html=True,
    )
with br:
    if st.button("🚪 Switch User / Logout", use_container_width=True):
        st.session_state.authenticated_role = None
        st.session_state.last_alerted_country = None
        st.rerun()

if is_cust:
    tab_calc = st.tabs(["🧮 Postage Calculator & Rate Comparison"])[0]
elif is_pa:
    tab_calc, tab_pa = st.tabs(["🧮 Counter Postage & Status", "📋 Active Delay Watchlist"])
elif is_fpo:
    tab_calc, tab_fpo, tab_fpo_routing = st.tabs(["🧮 Postage & Service Status", "🛃 FPO Delay Watchlist Manager", "✈️ Routing"])
else:
    tab_calc, tab_admin = st.tabs(["🧮 Postage & Service Status", "🔐 Supervisor Admin Panel"])

with tab_calc:
    fuel_pct = get_ipgx_fuel()
    c1, c2, c3 = st.columns([2, 1.2, 1])
    with c1:
        def_idx = country_list.index("United States of America") if "United States of America" in country_list else 0
        sel_country = st.selectbox("1. Select Destination Country", country_list, index=def_idx)
    with c2:
        wt_gms = st.number_input("2. Enter Weight (Grams)", min_value=1, max_value=300000, value=1000, step=50)
    with c3:
        st.metric("Equivalent Weight", f"{wt_gms / 1000:.3f} kg")

    crow = df_countries[df_countries["Country_Name"] == sel_country].iloc[0]
    arow = df_avail[df_avail["Country / Destination"] == sel_country].iloc[0]
    services = [
        {"name": "EMS Speed Post — Documents", "avail": arow.iloc[2], "base": crow["EMS_Doc_First250_GST"], "addl": crow["EMS_Doc_Add250_GST"], "max_kg": crow["EMS_Doc_MaxKg"], "slab_g": 250},
        {"name": "EMS Speed Post — Merchandise", "avail": arow.iloc[4], "base": crow["EMS_Mer_First250_GST"], "addl": crow["EMS_Mer_Add250_GST"], "max_kg": crow["EMS_Mer_MaxKg"], "slab_g": 250},
        {"name": "International Air Parcel", "avail": arow.iloc[6], "base": crow["AP_First250_GST"], "addl": crow["AP_Add250_GST"], "max_kg": crow["AP_MaxKg"], "slab_g": 250},
        {"name": "International Tracked Packet (ITPS)", "avail": arow.iloc[8], "base": crow["ITPS_First50_GST"], "addl": crow["ITPS_Add50_GST"], "max_kg": crow["ITPS_MaxKg"], "slab_g": 50},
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
            "Base / Slab (Incl. GST)": f"₹ {s['base']:,.2f}" if mkg > 0 else "—",
            "Addl. Slab / Fuel (Incl. GST)": f"₹ {s['addl']:,.2f}" if mkg > 0 else "—",
            "Max Weight": f"{int(mkg)} Kg" if mkg > 0 else "—",
        })

    icov, istat, iwt, ibase, ifuel, ifinal = calc_ipgx(sel_country, wt_gms, fuel_pct)
    idel = not act_delays[act_delays["Affected Product / Category ▼"].isin(["All Categories", "India Post Global Express (IPGX)"])].empty
    results.append({
        "Product / Service Category": "India Post Global Express (IPGX)", "Master Service Status": istat,
        "Delivery Performance": "—" if not icov else ("⚠️ Delay in Delivery" if idel else "On Time Delivery"),
        "Weight Check": iwt, "Final Postage (Incl. 18% GST)": ifinal,
        "Base / Slab (Incl. GST)": ibase, "Addl. Slab / Fuel (Incl. GST)": ifuel, "Max Weight": "300 Kg" if icov else "—",
    })

    st.subheader("Calculated Postage & Service Status")
    full_df = pd.DataFrame(results)
    if is_cust:
        export_tariff_df = full_df[["Product / Service Category", "Final Postage (Incl. 18% GST)", "Max Weight"]]
        st.dataframe(export_tariff_df, use_container_width=True, hide_index=True)
        st.divider()
        st.subheader(f"📊 Service-Wise Rate Comparison Chart — {sel_country} (Incl. 18% GST)")
        export_comp_df = build_comparison(sel_country, services, fuel_pct)
        st.dataframe(export_comp_df, use_container_width=True, hide_index=True)
        st.caption("Note: All displayed tariffs include 18% GST. IPGX rates are dynamic and include the applicable weekly fuel surcharge.")
    else:
        export_tariff_df = full_df
        export_comp_df = None
        st.dataframe(full_df, use_container_width=True, hide_index=True)
        st.caption(f"Staff View ({role}) • Active IPGX Weekly Fuel Surcharge Applied: {fuel_pct:.1f}% (Configured by Supervisor).")

    generated_ts = get_ist_timestamp()
    safe_country = sel_country.replace(" ", "_")
    excel_bytes = generate_tariff_excel(sel_country, wt_gms, export_tariff_df, export_comp_df, generated_ts)

    dl1, dl2, _ = st.columns([1.3, 1.3, 2.4])
    with dl1:
        st.download_button(
            label="📥 Download Tariff as Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"India_Post_Tariff_{safe_country}_{wt_gms}g.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with dl2:
        if HAS_REPORTLAB:
            pdf_bytes = generate_tariff_pdf(sel_country, wt_gms, export_tariff_df, export_comp_df, generated_ts)
            st.download_button(
                label="📄 Download Tariff as PDF (.pdf)",
                data=pdf_bytes,
                file_name=f"India_Post_Tariff_{safe_country}_{wt_gms}g.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        else:
            st.info("Add `reportlab` to `requirements.txt` to enable PDF export.")

cat_opts = ["All Categories", "EMS Speed Post — Documents", "EMS Speed Post — Merchandise", "International Air Parcel", "International Tracked Packet (ITPS)", "India Post Global Express (IPGX)"]

if is_pa:
    with tab_pa:
        st.subheader("Active Delay in Delivery Watchlist")
        act_only = df_delay[df_delay["Delay Status ▼"] == "Active Delay"]
        if act_only.empty:
            st.success("No active delivery delays reported.")
        else:
            st.dataframe(act_only[["Country / Destination ▼", "Affected Product / Category ▼", "Delay Status ▼", "Reason / Operational Remarks", "Est. Delay (Days)"]], use_container_width=True, hide_index=True)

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

    with tab_fpo_routing:
        st.subheader("✈️ International Mail Routing & Airline Connectivity")
        routing_df = load_routing_data(country_list)

        total_dest = len(routing_df)
        direct_df = routing_df[routing_df["Connectivity Type"] == "Direct"]
        transit_df = routing_df[routing_df["Connectivity Type"] == "Transit via Other Country (LEG 1 + LEG 2)"]
        suspended_df = routing_df[routing_df["Connectivity Type"] == "Suspended"]

        airlift_maa_count = len(direct_df[direct_df["Direct Mode"] == "Airlift from Chennai (MAA)"])
        ramp_transfer_count = len(direct_df[direct_df["Direct Mode"] == "Ramp Transfer"])
        closed_transit_count = len(transit_df[transit_df["Transit Type"] == "Closed Transit"])
        open_transit_count = len(transit_df[transit_df["Transit Type"] == "Open Transit"])
        temp_susp_count = len(suspended_df[suspended_df["Suspension Type"] == "Temporary Suspension"])
        no_svc_susp_count = len(suspended_df[suspended_df["Suspension Type"] == "No Service Available"])

        leg2_configured_count = len(transit_df[(transit_df["LEG 2 Airline & Sector"].str.strip() != "") & (transit_df["LEG 2 Airline & Sector"].str.strip() != "—")])

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Destinations", f"{total_dest}")
        m2.metric("Direct Connectivity", f"{len(direct_df)}")
        m3.metric("Transit via Other Country", f"{len(transit_df)}")
        m4.metric("Suspended Routes", f"{len(suspended_df)}")

        st.markdown("#### 📊 Routing Summary Dashboard (Direct, Transit Country & Suspended Breakdown)")
        summary_rows = [
            {
                "Routing Category / Connectivity Mode": "Direct Connectivity — Airlift from Chennai (MAA)",
                "Number of Destinations": airlift_maa_count,
                "Operational Description": "Direct uplift ex-Chennai Airport (MAA) without intermediate hub leg",
            },
            {
                "Routing Category / Connectivity Mode": "Direct Connectivity — Ramp Transfer",
                "Number of Destinations": ramp_transfer_count,
                "Operational Description": "Direct airline-to-airline ramp transfer connectivity",
            },
            {
                "Routing Category / Connectivity Mode": "Total Direct Connectivity Destinations",
                "Number of Destinations": len(direct_df),
                "Operational Description": "Combined Direct destinations (Airlift from Chennai + Ramp Transfer)",
            },
            {
                "Routing Category / Connectivity Mode": "Transit via Other Country — Closed Transit (Closed Bags)",
                "Number of Destinations": closed_transit_count,
                "Operational Description": "Sealed mail bags transiting via intermediate country without opening/sorting",
            },
            {
                "Routing Category / Connectivity Mode": "Transit via Other Country — Open Transit (À Découvert)",
                "Number of Destinations": open_transit_count,
                "Operational Description": "Mail items sent in open transit via intermediate country postal operator for onward dispatch",
            },
            {
                "Routing Category / Connectivity Mode": "Transit via Other Country — Complete LEG 1 + LEG 2 Configured",
                "Number of Destinations": leg2_configured_count,
                "Operational Description": "Both LEG 1 (to Transit Country) and LEG 2 (to Destination) airline sectors mapped",
            },
            {
                "Routing Category / Connectivity Mode": "Total Transit via Other Country Destinations",
                "Number of Destinations": len(transit_df),
                "Operational Description": "All destinations routed via an intermediate transit country (Closed + Open Transit)",
            },
            {
                "Routing Category / Connectivity Mode": "Suspended Routes — Temporary Suspension",
                "Number of Destinations": temp_susp_count,
                "Operational Description": "Route temporarily suspended due to airline/airspace/operational disruption",
            },
            {
                "Routing Category / Connectivity Mode": "Suspended Routes — No Service Available",
                "Number of Destinations": no_svc_susp_count,
                "Operational Description": "No international mail routing / airlift service currently available",
            },
            {
                "Routing Category / Connectivity Mode": "Total Suspended Routes",
                "Number of Destinations": len(suspended_df),
                "Operational Description": "Combined Suspended routes (Temporary Suspension + No Service Available)",
            },
        ]
        summary_df = pd.DataFrame(summary_rows)
        st.dataframe(summary_df, use_container_width=True, hide_index=True)

        # Download Routing Report for All Destinations (Excel & PDF)
        route_ts = get_ist_timestamp()
        route_excel_bytes = generate_routing_excel(summary_df, routing_df, route_ts)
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
        st.markdown("#### 🗺️ Destination-Wise Airline Routing Directory (Direct, Transit Country & Suspended)")
        rf1, rf2 = st.columns([2, 1.5])
        with rf1:
            r_search = st.text_input("Search Destination, Transit Country, Airline, or Status", placeholder="Type destination, transit hub country, airline, or Closed/Open transit...", key="fpo_route_search")
        with rf2:
            r_filter = st.selectbox(
                "Filter by Connectivity / Transit Mode",
                [
                    "All Destinations",
                    "Direct Only",
                    "Direct — Airlift from Chennai (MAA)",
                    "Direct — Ramp Transfer",
                    "Transit via Other Country (All)",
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
                | filtered_routing["Transit Country"].str.contains(q, case=False, na=False)
                | filtered_routing["Transit Type"].str.contains(q, case=False, na=False)
                | filtered_routing["LEG 1 Airline & Sector"].str.contains(q, case=False, na=False)
                | filtered_routing["LEG 2 Airline & Sector"].str.contains(q, case=False, na=False)
                | filtered_routing["Suspension Type"].str.contains(q, case=False, na=False)
                | filtered_routing["Remarks"].str.contains(q, case=False, na=False)
            )
            filtered_routing = filtered_routing[mask]

        if r_filter == "Direct Only":
            filtered_routing = filtered_routing[filtered_routing["Connectivity Type"] == "Direct"]
        elif r_filter == "Direct — Airlift from Chennai (MAA)":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Direct") & (filtered_routing["Direct Mode"] == "Airlift from Chennai (MAA)")]
        elif r_filter == "Direct — Ramp Transfer":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Direct") & (filtered_routing["Direct Mode"] == "Ramp Transfer")]
        elif r_filter == "Transit via Other Country (All)":
            filtered_routing = filtered_routing[filtered_routing["Connectivity Type"] == "Transit via Other Country (LEG 1 + LEG 2)"]
        elif r_filter == "Transit — Closed Transit":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Transit via Other Country (LEG 1 + LEG 2)") & (filtered_routing["Transit Type"] == "Closed Transit")]
        elif r_filter == "Transit — Open Transit":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Transit via Other Country (LEG 1 + LEG 2)") & (filtered_routing["Transit Type"] == "Open Transit")]
        elif r_filter == "Suspended Routes (All)":
            filtered_routing = filtered_routing[filtered_routing["Connectivity Type"] == "Suspended"]
        elif r_filter == "Suspended — Temporary Suspension":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Suspended") & (filtered_routing["Suspension Type"] == "Temporary Suspension")]
        elif r_filter == "Suspended — No Service Available":
            filtered_routing = filtered_routing[(filtered_routing["Connectivity Type"] == "Suspended") & (filtered_routing["Suspension Type"] == "No Service Available")]

        st.dataframe(filtered_routing, use_container_width=True, hide_index=True)

if is_sup:
    with tab_admin:
        st.subheader("Supervisor Operational Controls")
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
        st.markdown("### 2. Configure Destination Airline Routing (Direct, Transit via Other Country & Suspended)")
        routing_df_sup = load_routing_data(country_list)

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
                "Direct Connectivity",
                value=(existing_rec["Connectivity Type"] == "Direct"),
                key=f"direct_tgl_{sel_route_dest}",
                help="Turn ON for Direct Connectivity (Ramp Transfer or Airlift from Chennai); turn OFF for Transit via Other Country (Closed/Open Transit).",
            )

            if direct_toggle:
                final_conn_type = "Direct"
                sel_transit_country = "—"
                sel_transit_type = "—"
                st.info(f"**{sel_route_dest}** is set to **Direct Connectivity**.")
                sub_col1, sub_col2 = st.columns([1.5, 2.2])
                with sub_col1:
                    dir_opts = ["Airlift from Chennai (MAA)", "Ramp Transfer"]
                    cur_mode = existing_rec["Direct Mode"] if existing_rec["Direct Mode"] in dir_opts else "Airlift from Chennai (MAA)"
                    sel_direct_mode = st.selectbox("Direct Connectivity Sub-Option", dir_opts, index=dir_opts.index(cur_mode), key=f"dir_mode_{sel_route_dest}")
                with sub_col2:
                    cur_l1 = "" if existing_rec["LEG 1 Airline & Sector"] == "—" else existing_rec["LEG 1 Airline & Sector"]
                    leg1_val = st.text_input(
                        "Direct Carrier / Flight Sector (LEG 1)",
                        value=cur_l1,
                        placeholder="e.g., Emirates EK-543 (MAA → DXB) or Air India Direct",
                        key=f"dir_leg1_{sel_route_dest}",
                    )
                leg2_val = "—"
            else:
                final_conn_type = "Transit via Other Country (LEG 1 + LEG 2)"
                sel_direct_mode = "—"
                st.info(f"**{sel_route_dest}** is set to **Transit via Other Country (LEG 1 + LEG 2)**.")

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
                    leg1_val = st.text_input(
                        "LEG 1 Airline & Sector (MAA → Transit Country)",
                        value=cur_l1,
                        placeholder="e.g., Lufthansa LH-759 (MAA → FRA)",
                        key=f"ind_leg1_{sel_route_dest}",
                    )
                with l2_col:
                    cur_leg2 = "" if existing_rec["LEG 2 Airline & Sector"] == "—" else existing_rec["LEG 2 Airline & Sector"]
                    leg2_val = st.text_input(
                        "LEG 2 Airline & Onward Sector (Transit → Destination)",
                        value=cur_leg2,
                        placeholder="e.g., Lufthansa LH-400 (FRA → JFK)",
                        key=f"ind_leg2_{sel_route_dest}",
                    )

        route_remarks = st.text_input(
            "Operational Routing / Transit / Suspension Remarks (Optional)",
            value=existing_rec["Remarks"],
            placeholder="e.g., Closed bags via Frankfurt / Open transit via Singapore / Airspace suspension",
            key=f"route_rem_{sel_route_dest}",
        )

        if st.button("💾 Save Destination Routing Configuration", key="save_single_route_btn"):
            updated_routing = routing_df_sup.copy()
            mask = updated_routing["Destination"] == sel_route_dest
            updated_routing.loc[mask, "Connectivity Type"] = final_conn_type
            updated_routing.loc[mask, "Direct Mode"] = sel_direct_mode
            updated_routing.loc[mask, "Transit Country"] = sel_transit_country if sel_transit_country else "—"
            updated_routing.loc[mask, "Transit Type"] = sel_transit_type
            updated_routing.loc[mask, "Suspension Type"] = sel_susp_type
            updated_routing.loc[mask, "LEG 1 Airline & Sector"] = leg1_val
            updated_routing.loc[mask, "LEG 2 Airline & Sector"] = leg2_val
            updated_routing.loc[mask, "Remarks"] = route_remarks
            save_routing_data(updated_routing)
            st.success(f"Routing configuration saved for {sel_route_dest}!")
            st.rerun()

        with st.expander("📋 Bulk View / Edit All Destination Routings"):
            sc_route = st.text_input("Filter routing table by country", placeholder="Type country name...", key="sup_bulk_route_search")
            disp_route = routing_df_sup.copy()
            if sc_route.strip():
                disp_route = disp_route[disp_route["Destination"].str.contains(sc_route.strip(), case=False, na=False)]
            ed_route = st.data_editor(
                disp_route,
                use_container_width=True,
                hide_index=True,
                disabled=["Destination"],
                column_config={
                    "Connectivity Type": st.column_config.SelectboxColumn("Connectivity Type", options=["Direct", "Transit via Other Country (LEG 1 + LEG 2)", "Suspended"], required=True),
                    "Direct Mode": st.column_config.SelectboxColumn("Direct Mode", options=["Airlift from Chennai (MAA)", "Ramp Transfer", "—"], required=True),
                    "Transit Country": st.column_config.SelectboxColumn("Transit Country", options=["—"] + country_list, required=True),
                    "Transit Type": st.column_config.SelectboxColumn("Transit Type", options=["Closed Transit", "Open Transit", "—"], required=True),
                    "Suspension Type": st.column_config.SelectboxColumn("Suspension Type", options=["Temporary Suspension", "No Service Available", "—"], required=True),
                },
                key="sup_bulk_route_editor",
            )
            if st.button("💾 Save Bulk Routing Changes", key="save_bulk_route_btn"):
                full_r = routing_df_sup.copy()
                for _, er in ed_route.iterrows():
                    m = full_r["Destination"] == er["Destination"]
                    ctype = er["Connectivity Type"]
                    full_r.loc[m, "Connectivity Type"] = ctype
                    if ctype == "Suspended":
                        stype = er["Suspension Type"] if er["Suspension Type"] != "—" else "Temporary Suspension"
                        full_r.loc[m, "Direct Mode"] = "—"
                        full_r.loc[m, "Transit Country"] = "—"
                        full_r.loc[m, "Transit Type"] = "—"
                        full_r.loc[m, "Suspension Type"] = stype
                        full_r.loc[m, "LEG 1 Airline & Sector"] = "—"
                        full_r.loc[m, "LEG 2 Airline & Sector"] = "—"
                    elif ctype == "Direct":
                        dmode = er["Direct Mode"] if er["Direct Mode"] != "—" else "Airlift from Chennai (MAA)"
                        full_r.loc[m, "Direct Mode"] = dmode
                        full_r.loc[m, "Transit Country"] = "—"
                        full_r.loc[m, "Transit Type"] = "—"
                        full_r.loc[m, "Suspension Type"] = "—"
                        full_r.loc[m, "LEG 1 Airline & Sector"] = er["LEG 1 Airline & Sector"]
                        full_r.loc[m, "LEG 2 Airline & Sector"] = "—"
                    else:
                        ttype = er["Transit Type"] if er["Transit Type"] != "—" else "Closed Transit"
                        full_r.loc[m, "Direct Mode"] = "—"
                        full_r.loc[m, "Transit Country"] = er["Transit Country"] if er["Transit Country"] else "—"
                        full_r.loc[m, "Transit Type"] = ttype
                        full_r.loc[m, "Suspension Type"] = "—"
                        full_r.loc[m, "LEG 1 Airline & Sector"] = er["LEG 1 Airline & Sector"]
                        full_r.loc[m, "LEG 2 Airline & Sector"] = er["LEG 2 Airline & Sector"]
                    full_r.loc[m, "Remarks"] = er["Remarks"]
                save_routing_data(full_r)
                st.success("All routing changes saved!")
                st.rerun()

        st.divider()
        st.markdown("### 3. Manage Delay in Delivery Watchlist")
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
        st.markdown("### 4. Update Category-Wise Service Availability (`Yes` / `No`)")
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
        with open(EXCEL_FILE, "rb") as fx:
            st.download_button("📥 Download Updated Master Excel (.xlsx)", data=fx, file_name=EXCEL_FILE, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

render_footer()
