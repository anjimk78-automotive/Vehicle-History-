import base64
import html
import inspect
import io
import os
import re
import csv
import time
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import gspread
from google.oauth2.service_account import Credentials

# PDF export for the Serviced Report. Imported defensively so the rest of the
# app keeps working even if reportlab isn't installed yet (add "reportlab" to
# requirements.txt).
try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.pdfbase.pdfmetrics import stringWidth
    from reportlab.pdfgen import canvas
    _REPORTLAB_AVAILABLE = True
except ImportError:
    _REPORTLAB_AVAILABLE = False

# =========================================================================
# CONFIG
# =========================================================================
st.set_page_config(page_title="Vehicle History Monitoring System - KMN", layout="wide", page_icon="🚗", initial_sidebar_state="expanded")

SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]

# Falls back to this Sheet if [gsheet] sheet_id isn't set in secrets.
DEFAULT_SHEET_ID = "1uHRV6X1xYkid9XhUYULK3xrDBFVHW7oStMaLi7oY2es"
DEFAULT_WORKSHEET_NAME = "VehicleHistory"
DEFAULT_VEHICLE_SHEET_NAME = "Sheet2"
# NOTE: a NEW tab name is used for the redesigned Weekly Mileage Inspection
# (one row per mileage entry). The old "WeeklyMileage" tab used a different
# column layout, so it is left untouched instead of being overwritten.
DEFAULT_MILEAGE_LOG_SHEET_NAME = "MileageLog"

# Storage columns for the Mileage Inspection sheet: one row per entry.
# "Oil Type" is appended last so existing rows/columns never shift position.
MILEAGE_LOG_COLUMNS = ["Timestamp", "Vehicle No", "Vehicle Type", "Mileage Type", "Date", "Mileage (KM)", "User", "Oil Type"]
MILEAGE_TYPES = [
    "Weekly Mileage", "Serviced Mileage", "Half Serviced Mileage", "Additive Changed Mileage",
    "Diesel System Tune - Up Changed", "Brake Piston Cleaning Mileage",
]

# Oil Type options and how many KM after a service the next one is due.
OIL_SERVICE_INTERVALS = {"Castrol": 3000, "Bajaj Genuine": 2500, "Yamaha Genuine":2000, "Caltex Havoline 20W 50":2500, "Mac 4T plus 20W - 40":2500}
OIL_TYPES = list(OIL_SERVICE_INTERVALS.keys())

# Chemical additive: how many KM after an Additive Changed Mileage entry the
# next additive change is due. Change this one number to adjust it.
ADDITIVE_INTERVAL_KM = 5000

# Diesel System Tune - Up (Lorry only): how many KM after a "Diesel System
# Tune - Up Changed" entry the next tune-up is due. Change this one number to
# adjust it.
DIESEL_TUNEUP_INTERVAL_KM = 25000

# Brake Piston Cleaning (Lorry and Car/Cab): the next cleaning is due after
# this many KM OR this many months from the last cleaning, whichever comes
# first. Change these numbers to adjust it.
BRAKE_PISTON_INTERVAL_KM_LORRY = 10000
BRAKE_PISTON_INTERVAL_KM_CAR = 5000  # Car/Cab
BRAKE_PISTON_INTERVAL_MONTHS = 5
# The Next Brake Piston Cleaning box also turns red when the 5-month date is
# this many days away (or already passed).
BRAKE_DUE_WARN_DAYS = 14

# Lorries that service every 5000 km. Every other Lorry services every 6000 km.
# Vehicle Nos are compared ignoring spaces and letter case.
LORRY_5000_KM_VEHICLES = {"LB8797", "227-4969"}

# Vehicles that are hidden from the Service Details, Half Service Details,
# Chemical Additive Details, Diesel System Tune - Up and Brake Piston Cleaning pages (Mileage
# Lines and reports/PDFs), e.g. because the vehicle was sold. Compared
# ignoring spaces, hyphens and letter case. Add more Vehicle Nos here if
# other vehicles are sold later.
HIDDEN_FROM_REPORTS_VEHICLES = {"LO9819"}


def _normalize_vno(vno):
    return re.sub(r"\s+", "", str(vno)).upper()


def is_hidden_from_reports(vno):
    """True for vehicles that must not appear in the Mileage Lines / reports
    (see HIDDEN_FROM_REPORTS_VEHICLES)."""
    key = re.sub(r"[\s\-]+", "", str(vno)).upper()
    return key in {re.sub(r"[\s\-]+", "", str(v)).upper() for v in HIDDEN_FROM_REPORTS_VEHICLES}


EVENT_TYPES = ["Service", "Repair", "Accident", "Recall", "Inspection", "Other"]

# Vehicle Part options, dependent on the selected Event Type.
REPAIR_PARTS = [
    "Body", "Tires", "Battery", "AC", "Engine", "Suspension Repairs", "Electric Repairs", "Others", "Belt Changing", "Chasis"
]
SERVICE_PARTS = ["Oil Changing", "AC/Air Filter", "Tune Up & Additive", "Other"]


def vehicle_part_options(event_type):
    if event_type == "Repair":
        return REPAIR_PARTS
    if event_type == "Service":
        return SERVICE_PARTS
    return ["N/A"]


# NOTE: "User" added to record who entered the record (from the logged-in
# session). "Vehicle Part" is appended last so existing rows/columns never
# shift position — the View page reorders columns for display separately
# (see VIEW_DISPLAY_COLUMNS below) without touching this storage order.
# "Edited Date" and "Edited By" are appended after that: they stay blank
# until a record is changed from the Edit Entry section, which then fills in
# when it was edited and which logged-in user edited it.
# "Record ID" is the very last column: every entry gets one automatically
# (R0001, R0002, ...) and the Edit Entry section selects records by it.
COLUMN_ORDER = [
    "Timestamp", "Vehicle No", "Vehicle Type", "Date", "Mileage (KM)",
    "Event Type", "Place", "Description of Goods / Service", "Cost", "User",
    "Vehicle Part", "Edited Date", "Edited By", "Record ID",
]
RECORD_ID_COL = COLUMN_ORDER.index("Record ID")  # 0-based position in the sheet

# Display-only column order for the View page and Vehicle Details' service
# history — Vehicle Part shows as the 6th column here (right after Event
# Type) even though it's stored as the last column in the sheet. Record ID
# is shown first on the View page.
VIEW_DISPLAY_COLUMNS = [
    "Record ID", "Vehicle No", "Vehicle Type", "Date", "Mileage (KM)", "Event Type",
    "Vehicle Part", "Place", "Description of Goods / Service", "Cost", "User",
]

# Login credentials come from Streamlit secrets (the [users] section), not
# from the code. Add them in the app's Secrets like this:
#   [users]
#   Username = "password"
# If the section is missing, nobody can log in.
try:
    USERS = {str(k): str(v) for k, v in st.secrets["users"].items()}
except Exception:
    USERS = {}

# Background image used behind the blurred login card (auto-maintenance themed).
LOGIN_BG_IMAGE_URL = "https://images.unsplash.com/photo-1520340356584-f9917d1eea6f?auto=format&fit=crop&w=1950&q=80"

# =========================================================================
# SESSION STATE INIT
# =========================================================================
if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False
if "username" not in st.session_state:
    st.session_state["username"] = ""

# =========================================================================
# STYLE
# =========================================================================
def inject_base_style():
    st.markdown("""
    <style>
    ul[role="listbox"], div[role="listbox"] {
        width: max-content !important;
        min-width: 220px !important;
        max-width: 92vw !important;
    }
    [role="option"] {
        width: auto !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: unset !important;
        word-break: break-word !important;
    }
    [role="option"] * {
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: unset !important;
    }

    button[kind="primary"], button[kind="primaryFormSubmit"] {
        background-color: #e63946 !important;
        border-color: #e63946 !important;
        color: #ffffff !important;
    }
    button[kind="primary"]:hover, button[kind="primaryFormSubmit"]:hover {
        background-color: #c1121f !important;
        border-color: #c1121f !important;
        color: #ffffff !important;
    }

    .status-saved {
        display: inline-block;
        width: 100%;
        text-align: center;
        background-color: #2a9d8f;
        color: #ffffff;
        font-weight: 600;
        padding: 0.45rem 0.6rem;
        border-radius: 0.5rem;
    }

    @media (max-width: 700px) {
        div[data-testid="stHorizontalBlock"] {
            flex-direction: column !important;
        }
        div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
            width: 100% !important;
            min-width: 100% !important;
        }
    }
    </style>
    """, unsafe_allow_html=True)


def inject_sidebar_style():
    """Navy sidebar with a branded header, grouped menu buttons (the active
    page is highlighted), an account card and a footer. Every rule is scoped
    to the sidebar so the rest of the app is not affected."""
    st.markdown("""
    <style>
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0b2545 0%, #13315c 100%);
    }
    [data-testid="stSidebar"] > div:first-child {
        padding-top: 1.2rem;
        background: transparent !important;
    }
    [data-testid="stSidebarContent"], [data-testid="stSidebarUserContent"] {
        background: transparent !important;
    }
    [data-testid="stSidebar"] .nav-logo {
        display: flex; justify-content: center; align-items: center;
        padding: 2px 0 10px 0;
    }
    [data-testid="stSidebar"] .nav-logo img {
        max-width: 70%; max-height: 90px; height: auto; object-fit: contain;
    }
    [data-testid="stSidebar"] .nav-brand {
        padding: 4px 6px 14px 6px;
        margin-bottom: 6px;
        border-bottom: 1px solid rgba(255,255,255,0.18);
    }
    [data-testid="stSidebar"] .nav-brand-title {
        color: #ffffff; font-size: 1.25rem; font-weight: 700; letter-spacing: .3px; line-height: 1.2;
    }
    [data-testid="stSidebar"] .nav-brand-sub {
        color: #8da9c4; font-size: 0.78rem; margin-top: 3px; letter-spacing: .4px;
    }
    [data-testid="stSidebar"] .nav-group {
        color: #8da9c4; font-size: 0.70rem; font-weight: 700; letter-spacing: 1.2px;
        text-transform: uppercase; margin: 16px 0 6px 6px;
    }
    [data-testid="stSidebar"] .nav-spacer { height: 10px; }
    /* Sections list (radio) styled as a menu */
    [data-testid="stSidebar"] [data-testid="stRadio"] > div[role="radiogroup"] { gap: 0.3rem; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label {
        width: 100%; margin: 0 !important; padding: 0.55rem 0.85rem;
        border-radius: 8px; border: 1px solid transparent; cursor: pointer;
        transition: background 0.15s ease;
    }
    /* Hide the round radio-point icon in front of each menu item */
    [data-testid="stSidebar"] [data-testid="stRadio"] label > div:first-child,
    [data-testid="stSidebar"] [data-testid="stRadio"] label > span:first-child,
    [data-testid="stSidebar"] [data-testid="stRadio"] label[data-baseweb="radio"] > div:first-child,
    [data-testid="stSidebar"] [data-testid="stRadio"] label > *:not([data-testid="stMarkdownContainer"]):not(:has([data-testid="stMarkdownContainer"])) {
        display: none !important;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label > div[data-testid="stMarkdownContainer"],
    [data-testid="stSidebar"] [data-testid="stRadio"] label > div:has([data-testid="stMarkdownContainer"]) {
        display: block !important;
        margin-left: 0 !important;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:hover { background: rgba(255,255,255,0.10); }
    [data-testid="stSidebar"] [data-testid="stRadio"] label * { color: #dbe7f3 !important; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) * { color: #ffffff !important; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label p {
        color: #dbe7f3 !important; font-size: 0.92rem; font-weight: 500; margin: 0;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) {
        background: #1f77d0; border: 1px solid #4a97e3;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p {
        color: #ffffff !important; font-weight: 600;
    }
    [data-testid="stSidebar"] .stButton { margin-bottom: -6px; }
    [data-testid="stSidebar"] .stButton > button {
        width: 100%;
        justify-content: flex-start;
        text-align: left;
        background: transparent !important;
        border: 1px solid transparent !important;
        border-radius: 8px;
        padding: 0.45rem 0.8rem;
        color: #dbe7f3 !important;
        font-weight: 500;
        box-shadow: none;
    }
    [data-testid="stSidebar"] .stButton > button p,
    [data-testid="stSidebar"] .stButton > button div {
        color: #dbe7f3 !important; text-align: left; font-size: 0.92rem;
    }
    /* Left-align the text of every sidebar button (menu items included) */
    [data-testid="stSidebar"] .stButton > button {
        display: flex !important;
        justify-content: flex-start !important;
        text-align: left !important;
    }
    [data-testid="stSidebar"] .stButton > button > div,
    [data-testid="stSidebar"] .stButton > button [data-testid="stMarkdownContainer"] {
        width: 100% !important;
        display: flex !important;
        justify-content: flex-start !important;
        text-align: left !important;
    }
    [data-testid="stSidebar"] .stButton > button p {
        width: 100% !important;
        text-align: left !important;
    }
    [data-testid="stSidebar"] .stButton > button:hover {
        background: rgba(255,255,255,0.10) !important;
        border: 1px solid rgba(255,255,255,0.18) !important;
    }
    [data-testid="stSidebar"] .stButton > button[kind="primary"] {
        background: #1f77d0 !important;
        border: 1px solid #4a97e3 !important;
        color: #ffffff !important;
        font-weight: 600;
    }
    [data-testid="stSidebar"] .stButton > button[kind="primary"]:hover {
        background: #1a68b8 !important;
    }
    [data-testid="stSidebar"] .stButton > button[kind="primary"] p,
    [data-testid="stSidebar"] .stButton > button[kind="primary"] div {
        color: #ffffff !important;
    }
    [data-testid="stSidebar"] .nav-user {
        display: flex; align-items: center; gap: 0.7rem;
        padding: 0.6rem 0.7rem; margin: 2px 0 8px 0;
        border-radius: 10px;
        background: rgba(255,255,255,0.07);
        border: 1px solid rgba(255,255,255,0.14);
    }
    [data-testid="stSidebar"] .nav-avatar {
        flex: 0 0 auto; width: 2.1rem; height: 2.1rem; border-radius: 50%;
        display: flex; align-items: center; justify-content: center;
        background: #1f77d0; color: #ffffff; font-weight: 800; font-size: 0.95rem;
    }
    [data-testid="stSidebar"] .nav-user-name {
        color: #ffffff; font-weight: 700; font-size: 0.9rem; line-height: 1.2;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    }
    [data-testid="stSidebar"] .nav-user-status {
        color: #8da9c4; font-size: 0.72rem; margin-top: 2px;
    }
    [data-testid="stSidebar"] .nav-dot {
        display: inline-block; width: 0.45rem; height: 0.45rem; border-radius: 50%;
        background: #22c55e; margin-right: 0.35rem; vertical-align: middle;
    }
    [data-testid="stSidebar"] .nav-footer {
        color: #8da9c4; font-size: 0.72rem; margin-top: 22px; padding: 10px 6px 0 6px;
        border-top: 1px solid rgba(255,255,255,0.18); line-height: 1.5;
    }
    [data-testid="stSidebarCollapseButton"] button,
    [data-testid="stSidebarCollapseButton"] svg,
    [data-testid="stSidebarCollapsedControl"] button {
        color: #e5e7eb !important;
    }
    </style>
    """, unsafe_allow_html=True)


def inject_login_style():
    st.markdown(f"""
    <style>
    [data-testid="stAppViewContainer"] {{
        background-image: url('{LOGIN_BG_IMAGE_URL}');
        background-size: cover;
        background-position: center;
        background-attachment: fixed;
    }}
    [data-testid="stAppViewContainer"]::before {{
        content: "";
        position: fixed;
        inset: 0;
        backdrop-filter: blur(10px);
        -webkit-backdrop-filter: blur(10px);
        background: rgba(10, 15, 20, 0.55);
        z-index: 0;
    }}
    [data-testid="stHeader"],
    [data-testid="stToolbar"],
    [data-testid="stDecoration"],
    [data-testid="stStatusWidget"],
    #MainMenu,
    header {{
        display: none !important;
        visibility: hidden !important;
        height: 0 !important;
    }}
    [data-testid="stAppViewContainer"] > .main {{
        padding-top: 0 !important;
    }}
    /* Neutralize any transform on Streamlit's own wrapper elements — a
       transform on an ancestor silently changes what position:fixed
       centers against, which is what was throwing off centering. */
    html, body, .stApp,
    [data-testid="stAppViewContainer"],
    [data-testid="stMain"],
    .main, .block-container {{
        transform: none !important;
        filter: none !important;
    }}
    .block-container {{
        padding-top: 2rem !important;
    }}
    .login-title {{
        text-align: center !important;
        width: 100%;
        font-weight: 800;
        font-size: clamp(0.95rem, 3.4vw, 1.3rem);
        white-space: nowrap;
        margin-bottom: 0.7rem;
        color: #c1121f;
        letter-spacing: 0.2px;
    }}
    div[data-testid="stForm"] .stMarkdown {{
        width: 100%;
    }}
    div[data-testid="stForm"] {{
        position: fixed !important;
        top: 50vh !important;
        left: 50vw !important;
        transform: translate(-50%, -50%) !important;
        margin: 0 !important;
        z-index: 2;
        width: 90%;
        max-width: 640px;
        height: auto !important;
        min-height: 0 !important;
        max-height: 90vh;
        overflow-y: auto;
        border: 1px solid #d6d6d6;
        border-radius: 0.8rem;
        padding: 1.9rem 2.2rem 1.3rem 2.2rem;
        background: rgba(255, 255, 255, 0.94);
        box-shadow: 0 12px 40px rgba(0,0,0,0.35);
    }}
    div[data-testid="stForm"] div {{
        height: auto !important;
        min-height: 0 !important;
        flex-grow: 0 !important;
    }}
    div[data-testid="stForm"] > div {{
        display: flex !important;
        flex-direction: column !important;
        align-items: center !important;
    }}
    div[data-testid="stForm"] .stTextInput input {{
        border: 2px solid #000000 !important;
        border-radius: 0.75rem !important;
    }}
    div[data-testid="stForm"] .stTextInput,
    div[data-testid="stForm"] .stFormSubmitButton {{
        width: 100%;
    }}
    </style>
    """, unsafe_allow_html=True)


# =========================================================================
# GOOGLE SHEETS BACKEND
# =========================================================================
def _gsheet_configured():
    return "gcp_service_account" in st.secrets


def _sheet_id():
    return st.secrets.get("gsheet", {}).get("sheet_id", DEFAULT_SHEET_ID)


def _worksheet_name():
    return st.secrets.get("gsheet", {}).get("worksheet_name", DEFAULT_WORKSHEET_NAME)


def _vehicle_worksheet_name():
    return st.secrets.get("gsheet", {}).get("vehicle_worksheet_name", DEFAULT_VEHICLE_SHEET_NAME)


def _mileage_log_worksheet_name():
    return st.secrets.get("gsheet", {}).get("mileage_log_worksheet_name", DEFAULT_MILEAGE_LOG_SHEET_NAME)


def _normalize_private_key(creds_dict: dict) -> dict:
    """Defends against the #1 cause of 'Unable to load PEM file' errors:
    a private_key that was pasted into secrets.toml with literal two-
    character '\\n' text instead of real line breaks. If the key doesn't
    already contain real newlines, this converts any literal backslash-n
    sequences into actual newlines before handing it to google-auth."""
    creds_dict = dict(creds_dict)
    key = creds_dict.get("private_key", "")
    if isinstance(key, str) and "\n" not in key and "\\n" in key:
        key = key.replace("\\n", "\n")
    creds_dict["private_key"] = key
    return creds_dict


@st.cache_resource(show_spinner=False)
def get_spreadsheet():
    creds_dict = _normalize_private_key(dict(st.secrets["gcp_service_account"]))
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    return client.open_by_key(_sheet_id())


@st.cache_resource(show_spinner=False)
def get_worksheet():
    sh = get_spreadsheet()
    worksheet_name = _worksheet_name()
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=worksheet_name, rows=2000, cols=len(COLUMN_ORDER) + 2)
        ws.append_row(COLUMN_ORDER, value_input_option="USER_ENTERED")
    # If this worksheet was created back when COLUMN_ORDER had fewer
    # columns (e.g. before "Vehicle Part" existed), it may not physically
    # have enough columns for the current schema — grow it if needed
    # before writing/reading, or a newly added column can silently fail
    # to hold data.
    if ws.col_count < len(COLUMN_ORDER):
        ws.resize(cols=len(COLUMN_ORDER))
    header = ws.row_values(1)
    if header != COLUMN_ORDER:
        # gspread's Worksheet.update() signature was swapped between major
        # versions — explicit keyword args make this version-proof.
        ws.update(range_name="A1", values=[COLUMN_ORDER])
    return ws


@st.cache_resource(show_spinner=False)
def get_vehicle_worksheet():
    sh = get_spreadsheet()
    return sh.worksheet(_vehicle_worksheet_name())


@st.cache_resource(show_spinner=False)
def get_mileage_log_worksheet():
    """Mileage Inspection entries live in their own sheet/tab
    (separate from VehicleHistory and Sheet2), created automatically the
    first time it's needed. One row per mileage entry."""
    sh = get_spreadsheet()
    worksheet_name = _mileage_log_worksheet_name()
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=worksheet_name, rows=2000, cols=len(MILEAGE_LOG_COLUMNS) + 2)
        ws.append_row(MILEAGE_LOG_COLUMNS, value_input_option="USER_ENTERED")
    if ws.col_count < len(MILEAGE_LOG_COLUMNS):
        ws.resize(cols=len(MILEAGE_LOG_COLUMNS))
    header = ws.row_values(1)
    if header != MILEAGE_LOG_COLUMNS:
        ws.update(range_name="A1", values=[MILEAGE_LOG_COLUMNS])
    return ws


def clear_data_caches():
    """Invalidates all cached reads so the next load fetches fresh data
    from the sheet — called after a write, and from the manual refresh
    button on the View page."""
    _load_data_cached.clear()
    load_vehicle_details.clear()
    load_vehicle_all_columns.clear()
    load_mileage_log.clear()


# -------------------------------------------------------------------------
# Record IDs
# -------------------------------------------------------------------------
def _record_id_number(value):
    """Numeric part of a Record ID such as 'R0042' (0 if there isn't one)."""
    match = re.search(r"(\d+)\s*$", str(value))
    return int(match.group(1)) if match else 0


def _format_record_id(number):
    return f"R{number:04d}"


def next_record_ids(count):
    """The next `count` Record IDs, continuing after the highest one already
    in the sheet's Record ID column."""
    ws = get_worksheet()
    existing = ws.col_values(RECORD_ID_COL + 1)[1:]
    highest = max([_record_id_number(v) for v in existing] or [0])
    return [_format_record_id(highest + i + 1) for i in range(count)]


@st.cache_resource(show_spinner=False)
def backfill_record_ids():
    """One-time fix-up: gives a Record ID to every existing row that doesn't
    have one yet (in sheet order, continuing after the highest ID), so older
    entries can be selected in Edit Entry too. Runs once per app process."""
    ws = get_worksheet()
    values = ws.get_all_values()
    if len(values) <= 1:
        return 0
    data_rows = values[1:]
    ids = [(row[RECORD_ID_COL].strip() if len(row) > RECORD_ID_COL else "") for row in data_rows]
    missing = [
        i for i, row in enumerate(data_rows)
        if not ids[i] and any(str(cell).strip() for cell in row)
    ]
    if not missing:
        return 0
    highest = max([_record_id_number(v) for v in ids] or [0])
    for i in missing:
        highest += 1
        ids[i] = _format_record_id(highest)
    col_letter = re.sub(r"\d+", "", gspread.utils.rowcol_to_a1(1, RECORD_ID_COL + 1))
    ws.update(
        range_name=f"{col_letter}2:{col_letter}{len(ids) + 1}",
        values=[[v] for v in ids],
        value_input_option="USER_ENTERED",
    )
    _load_data_cached.clear()
    return len(missing)


@st.cache_data(show_spinner=False, ttl=300)
def _load_data_cached(sheet_id):
    ws = get_worksheet()
    # get_all_values() reads the raw grid and never raises on duplicate or
    # blank header cells the way get_all_records() does, so it's used here
    # instead — the sheet's header row is already enforced to COLUMN_ORDER
    # by get_worksheet(), so records are mapped back to it by position.
    values = ws.get_all_values()
    n = len(COLUMN_ORDER)
    if len(values) <= 1:
        return pd.DataFrame(columns=COLUMN_ORDER)
    data_rows = values[1:]
    padded_rows = [(row + [""] * n)[:n] for row in data_rows]
    df = pd.DataFrame(padded_rows, columns=COLUMN_ORDER)
    df = df.astype(str).replace("nan", "")
    return df


def load_data():
    try:
        return _load_data_cached(_sheet_id())
    except Exception as e:
        st.error(f"❌ Could not read data from the Google Sheet.\n\n{e}")
        return pd.DataFrame(columns=COLUMN_ORDER)


def load_data_with_rows():
    """Fresh (uncached) read of the history sheet that also returns each
    record's physical sheet row number in a "_row" column — used by the Edit
    Entry section so it updates exactly the row the user picked."""
    ws = get_worksheet()
    values = ws.get_all_values()
    n = len(COLUMN_ORDER)
    cols = COLUMN_ORDER + ["_row"]
    if len(values) <= 1:
        return pd.DataFrame(columns=cols)
    rows = []
    for i, row in enumerate(values[1:], start=2):
        rows.append((row + [""] * n)[:n] + [i])
    df = pd.DataFrame(rows, columns=cols)
    for c in COLUMN_ORDER:
        df[c] = df[c].astype(str).replace("nan", "")
    return df


def append_record(record: dict):
    ws = get_worksheet()
    record = dict(record)
    if not str(record.get("Record ID", "")).strip():
        record["Record ID"] = next_record_ids(1)[0]
    row = [str(record.get(c, "")) for c in COLUMN_ORDER]
    ws.append_row(row, value_input_option="USER_ENTERED")
    _load_data_cached.clear()


def append_records(records: list):
    """Batch version of append_record — used to save several Description/Cost
    line items from the same entry (same Vehicle No, Date, Mileage, Place)
    as separate sheet rows in a single API call. Each row gets its own
    automatically generated Record ID."""
    ws = get_worksheet()
    new_ids = next_record_ids(len(records))
    rows = []
    for rec, rid in zip(records, new_ids):
        rec = dict(rec)
        rec["Record ID"] = rid
        rows.append([str(rec.get(c, "")) for c in COLUMN_ORDER])
    ws.append_rows(rows, value_input_option="USER_ENTERED")
    _load_data_cached.clear()


def _find_column_index(headers, *candidates):
    """Case/whitespace-insensitive match of a header name to its column index."""
    norm = {}
    for i, h in enumerate(headers):
        key = str(h).strip().lower()
        if key and key not in norm:  # keep the first occurrence of duplicates
            norm[key] = i
    for cand in candidates:
        key = cand.strip().lower()
        if key in norm:
            return norm[key]
    return None


@st.cache_data(show_spinner=False, ttl=300)
def load_vehicle_details():
    """Returns {vehicle_no: {"Vehicle Type": ..., "Rider": ..., "Brand": ...}}
    sourced from Sheet2. Uses raw grid values (not get_all_records()) so
    duplicate or blank header cells in that tab can't crash the app."""
    ws = get_vehicle_worksheet()
    values = ws.get_all_values()
    if not values:
        return {}
    header = values[0]
    vno_idx = _find_column_index(header, "Vehicle No", "Vehicle No.", "VehicleNo", "Vehicle Number")
    vtype_idx = _find_column_index(header, "Vehicle Type", "VehicleType", "Type")
    rider_idx = _find_column_index(header, "Rider", "Rider Name", "Driver", "Driver Name")
    brand_idx = _find_column_index(header, "Brand", "Vehicle Brand", "Make")
    if vno_idx is None:
        return {}

    def _cell(row, idx):
        return row[idx].strip() if (idx is not None and idx < len(row)) else ""

    details = {}
    for row in values[1:]:
        vno = _cell(row, vno_idx)
        if not vno:
            continue
        details[vno] = {
            "Vehicle Type": _cell(row, vtype_idx),
            "Rider": _cell(row, rider_idx),
            "Brand": _cell(row, brand_idx),
        }
    return details


def to_number(value, as_int=False):
    value = str(value).strip()
    if value == "" or value.lower() == "nan":
        return 0 if as_int else 0.0
    try:
        return int(float(value)) if as_int else float(value)
    except ValueError:
        return 0 if as_int else 0.0


# Newer Streamlit versions let st.selectbox suggest existing options while
# still accepting freshly typed text (a combobox). Checked once at import
# time so the Place field can use it when available and fall back to a
# plain text box on older Streamlit installs, instead of ever crashing.
_SELECTBOX_SUPPORTS_NEW_OPTIONS = "accept_new_options" in inspect.signature(st.selectbox).parameters


def known_places():
    """Distinct, non-blank Place values seen in past records, for the
    Place field's autocomplete suggestions."""
    try:
        return sorted({p for p in load_data()["Place"].tolist() if p})
    except Exception:
        return []


# Column names (Sheet2) that hold a 3D model — either a bare embed URL or
# a full pasted embed snippet (e.g. Sketchfab's iframe block). Checked
# case-insensitively against Sheet2's headers.
_3D_MODEL_COLUMN_NAMES = {"3d model", "3d", "model 3d", "sketchfab", "3d view", "3d model url"}


def extract_embed_src(value):
    """Pulls the iframe src URL out of either a bare link or a full pasted
    embed snippet (like Sketchfab's <iframe ...> block), so the 3D Model
    column can hold whichever the user finds easier to paste into Sheet2."""
    value = str(value).strip()
    if not value:
        return None
    match = re.search(r'src=["\']([^"\']+)["\']', value)
    if match:
        return match.group(1)
    if value.startswith("http"):
        return value
    return None


# -------------------------------------------------------------------------
# Vehicle preview card (Vehicle Details)
# -------------------------------------------------------------------------
# Sheet2 column names (case-insensitive) used by the preview card. Each
# picture cell can hold an image link (https://...), a Google Drive share link
# (the file must be shared as "Anyone with the link"), or the path of an
# image file kept in the app's GitHub repo (e.g. images/BJF 0588.jpg).
_VEHICLE_IMAGE_COLUMN_NAMES = ("vehicle image", "vehicle photo", "vehicle picture", "image", "photo")
_RIDER_IMAGE_COLUMN_NAMES = ("rider image", "rider photo", "rider picture")
# Line shown at the bottom of the card; the first filled column is used.
_MODEL_COLUMN_NAMES = ("vehicle model", "model", "brand")
_IMAGE_FILE_TYPES = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                     ".gif": "image/gif", ".webp": "image/webp"}
_MAX_REPO_IMAGE_BYTES = 5 * 1024 * 1024


def _field(info, names):
    """First non-blank value among the given Sheet2 column names."""
    lowered = {str(k).strip().lower(): v for k, v in info.items()}
    for name in names:
        value = str(lowered.get(name, "")).strip()
        if value:
            return value
    return ""


def image_src_from_cell(value):
    """Turns a Sheet2 picture cell into something an <img> tag can show: a web
    link, a Google Drive share link, or an image file kept in the app's repo.
    Returns None when the cell is blank or can't be used."""
    value = str(value).strip()
    if not value:
        return None
    if value.lower().startswith(("http://", "https://")):
        drive = (re.search(r"drive\.google\.com/file/d/([\w-]+)", value)
                 or re.search(r"drive\.google\.com/\S*[?&]id=([\w-]+)", value))
        if drive:
            return f"https://drive.google.com/thumbnail?id={drive.group(1)}&sz=w1000"
        return value
    # A file inside the app's own folder (anything outside it is refused).
    try:
        base = os.path.realpath(os.path.dirname(os.path.abspath(__file__)))
        path = os.path.realpath(os.path.join(base, value))
        mime = _IMAGE_FILE_TYPES.get(os.path.splitext(path)[1].lower())
        if (mime and os.path.commonpath([base, path]) == base and os.path.isfile(path)
                and os.path.getsize(path) <= _MAX_REPO_IMAGE_BYTES):
            with open(path, "rb") as fh:
                return f"data:{mime};base64," + base64.b64encode(fh.read()).decode("ascii")
    except (ValueError, OSError):
        pass
    return None


def build_vehicle_card_html(vehicle_no, vehicle_src, rider_src, model_text):
    """The preview card: Vehicle No on top, the vehicle picture on the left,
    the rider picture with a 'Rider' label on the right, and the model line
    underneath. A missing picture shows a grey 'No image' box."""
    def pic(src, alt):
        if src:
            return f'<img src="{html.escape(src, quote=True)}" alt="{html.escape(alt)}" referrerpolicy="no-referrer">'
        return '<div class="empty">No image</div>'

    return f"""
    <style>
      body {{ margin: 0; font-family: Arial, Helvetica, sans-serif; background: transparent; }}
      .card {{ max-width: 560px; border: 1px solid #000; background: #fff; color: #000; }}
      .title {{ text-align: center; font-size: 18px; padding: 8px 6px; border-bottom: 1px solid #000; }}
      .body {{ display: grid; grid-template-columns: 1.25fr 1fr; border-bottom: 1px solid #000; }}
      .vehicle {{
        height: 250px; box-sizing: border-box; padding: 6px; border-right: 1px solid #000;
        display: flex; align-items: center; justify-content: center;
      }}
      .vehicle img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
      .rider {{ height: 250px; display: flex; flex-direction: column; }}
      .photo {{
        flex: 1; min-height: 0; box-sizing: border-box; padding: 6px; border-bottom: 1px solid #000;
        display: flex; align-items: center; justify-content: center;
      }}
      .photo img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
      .label {{ flex: 0 0 40px; line-height: 40px; text-align: center; font-size: 18px; }}
      .model {{ padding: 8px 6px; font-size: 18px; text-transform: uppercase; }}
      .empty {{
        width: 100%; height: 100%; display: flex; align-items: center; justify-content: center;
        background: #eee; color: #888; font-size: 14px;
      }}
    </style>
    <div class="card">
      <div class="title">{html.escape(str(vehicle_no))}</div>
      <div class="body">
        <div class="vehicle">{pic(vehicle_src, "Vehicle")}</div>
        <div class="rider">
          <div class="photo">{pic(rider_src, "Rider")}</div>
          <div class="label">Rider</div>
        </div>
      </div>
      <div class="model">{html.escape(str(model_text)) or "&nbsp;"}</div>
    </div>
    """


def build_details_table_html(headers, info):
    """Compact two-column table (Field | Value), one line per Sheet2 column,
    kept the same width as the preview card. Colours follow the app theme."""
    rows = "".join(
        f"<tr><th>{html.escape(str(h))}</th><td>{html.escape(str(info.get(h, '')))}</td></tr>"
        for h in headers
    )
    return (
        "<style>"
        ".vd-table{width:100%;max-width:560px;border-collapse:collapse;font-size:13px;line-height:1.25;}"
        ".vd-table th,.vd-table td{border:1px solid rgba(128,128,128,0.45);padding:3px 8px;"
        "text-align:left;vertical-align:top;word-break:break-word;}"
        ".vd-table th{width:38%;font-weight:600;background:rgba(128,128,128,0.12);}"
        "</style>"
        f'<table class="vd-table"><tbody>{rows}</tbody></table>'
    )


@st.cache_data(show_spinner=False, ttl=300)
def load_vehicle_all_columns():
    """Returns ({vehicle_no: {header: value, ...}}, [headers]) covering
    every column present in Sheet2 (not just Vehicle Type/Rider/Brand) —
    used by the Vehicle Details page so it shows whatever columns that
    sheet actually has, including ones added later."""
    ws = get_vehicle_worksheet()
    values = ws.get_all_values()
    if not values:
        return {}, []
    header = values[0]
    vno_idx = _find_column_index(header, "Vehicle No", "Vehicle No.", "VehicleNo", "Vehicle Number")
    if vno_idx is None:
        return {}, []

    def _cell(row, idx):
        return row[idx].strip() if idx < len(row) else ""

    headers = [h for i, h in enumerate(header) if str(h).strip() and i != vno_idx]
    details = {}
    for row in values[1:]:
        vno = _cell(row, vno_idx)
        if not vno:
            continue
        details[vno] = {h: _cell(row, i) for i, h in enumerate(header) if str(h).strip()}
    return details, headers


# -------------------------------------------------------------------------
# Mileage Inspection helpers
# -------------------------------------------------------------------------
@st.cache_data(show_spinner=False, ttl=300)
def load_mileage_log(sheet_id):
    ws = get_mileage_log_worksheet()
    values = ws.get_all_values()
    n = len(MILEAGE_LOG_COLUMNS)
    if len(values) <= 1:
        return pd.DataFrame(columns=MILEAGE_LOG_COLUMNS)
    data_rows = values[1:]
    padded_rows = [(row + [""] * n)[:n] for row in data_rows]
    df = pd.DataFrame(padded_rows, columns=MILEAGE_LOG_COLUMNS)
    df = df.astype(str).replace("nan", "")
    return df


def append_mileage_record(record: dict):
    ws = get_mileage_log_worksheet()
    row = [str(record.get(c, "")) for c in MILEAGE_LOG_COLUMNS]
    ws.append_row(row, value_input_option="USER_ENTERED")
    load_mileage_log.clear()


def latest_mileage_entry(log_df, vehicle_no, mileage_type):
    """Returns (mileage, date_str) of the most recent entry (by Date, then
    by Timestamp) for this vehicle and mileage type, or None."""
    if log_df.empty:
        return None
    sub = log_df[(log_df["Vehicle No"] == vehicle_no) & (log_df["Mileage Type"] == mileage_type)]
    if sub.empty:
        return None
    sub = sub.sort_values(["Date", "Timestamp"], ascending=[False, False])
    top = sub.iloc[0]
    return top["Mileage (KM)"], top["Date"]


def latest_serviced_oil_type(log_df, vehicle_no):
    """Oil Type recorded on the most recent Serviced Mileage entry for this
    vehicle, or "" if there is none (or it was saved without one)."""
    if log_df.empty:
        return ""
    sub = log_df[(log_df["Vehicle No"] == vehicle_no) & (log_df["Mileage Type"] == "Serviced Mileage")]
    if sub.empty:
        return ""
    sub = sub.sort_values(["Date", "Timestamp"], ascending=[False, False])
    return str(sub.iloc[0]["Oil Type"]).strip()


def is_fixed_interval_type(vehicle_type):
    """True for Lorry and Car/Cab vehicle types. For these the next service
    interval is fixed (Lorry 5000/6000 km, Car/Cab 6000 km) and does not
    depend on the oil type, so Oil Type is a free-text, optional field for
    them."""
    vtype = str(vehicle_type).strip().lower()
    return "lorry" in vtype or "car" in vtype or "cab" in vtype


def next_service_interval(log_df, vehicle_no):
    """Returns (km_interval, label) for the next service, or (None, "").
    Lorry -> 5000 km for LB 8797 and 227 - 4969, 6000 km for all other
    lorries. Car/Cab -> 6000 km. Any other type (bikes) depends on the
    Oil Type of the last service (see OIL_SERVICE_INTERVALS)."""
    vtype = str(vehicle_map.get(vehicle_no, "")).strip().lower()
    if "lorry" in vtype:
        if _normalize_vno(vehicle_no) in {_normalize_vno(v) for v in LORRY_5000_KM_VEHICLES}:
            return 5000, "Lorry"
        return 6000, "Lorry"
    if "car" in vtype or "cab" in vtype:
        return 6000, "Car/Cab"
    oil_type = latest_serviced_oil_type(log_df, vehicle_no)
    interval = OIL_SERVICE_INTERVALS.get(oil_type)
    if interval:
        return interval, oil_type
    return None, ""


def next_additive_interval(log_df, vehicle_no):
    """Returns (km_interval, label) for the next chemical additive change.
    A single fixed interval (ADDITIVE_INTERVAL_KM) is used for every vehicle."""
    return ADDITIVE_INTERVAL_KM, "Additive"


# The "kinds" of mileage line / report: Service Details (Serviced Mileage),
# Chemical Additive Details (Additive Changed Mileage), Diesel System Tune -
# Up and Brake Piston Cleaning. All use the same layout; only the mileage
# type, captions and interval differ.
SERVICE_KIND = {
    "key": "service",
    "mileage_type": "Serviced Mileage",
    "last_caption": "Last Serviced",
    "next_caption": "Next Service",
    "report_title": "Serviced Report",
    "interval": next_service_interval,
}
ADDITIVE_KIND = {
    "key": "additive",
    "mileage_type": "Additive Changed Mileage",
    "last_caption": "Last Additive Changed",
    "next_caption": "Next Additive Change",
    "report_title": "Chemical Additive Report",
    "interval": next_additive_interval,
}


def is_lorry_type(vehicle_type):
    """True for the Lorry vehicle type only."""
    return "lorry" in str(vehicle_type).strip().lower()


def next_half_service_interval(log_df, vehicle_no):
    """Returns (km_interval, label) for the next Half Service: exactly half of
    the normal service interval (Lorry LB 8797 and 227 - 4969: 5000 -> 2500 km,
    all other Lorries: 6000 -> 3000 km, Car/Cab: 6000 -> 3000 km). Only Lorry
    and Car/Cab use Half Service."""
    interval, label = next_service_interval(log_df, vehicle_no)
    if interval:
        return interval // 2, f"Half {label}"
    return None, ""


HALF_SERVICE_KIND = {
    "key": "half_service",
    "mileage_type": "Half Serviced Mileage",
    "last_caption": "Last Half Serviced",
    "next_caption": "Next Half Service",
    "report_title": "Half Service Report",
    "interval": next_half_service_interval,
}


def next_diesel_interval(log_df, vehicle_no):
    """Returns (km_interval, label) for the next Diesel System Tune - Up.
    A single fixed interval (DIESEL_TUNEUP_INTERVAL_KM) is used."""
    return DIESEL_TUNEUP_INTERVAL_KM, "Tune - Up"


DIESEL_KIND = {
    "key": "diesel",
    "mileage_type": "Diesel System Tune - Up Changed",
    "last_caption": "Last Tune - Up",
    "next_caption": "Next Tune - Up",
    "report_title": "Diesel System Tune - Up Report",
    "interval": next_diesel_interval,
}


def next_brake_interval(log_df, vehicle_no):
    """Returns (km_interval, label) for the next Brake Piston Cleaning.
    Lorry -> BRAKE_PISTON_INTERVAL_KM_LORRY, Car/Cab ->
    BRAKE_PISTON_INTERVAL_KM_CAR. The 5-month limit is handled separately
    (see due_date_info)."""
    if is_lorry_type(vehicle_map.get(vehicle_no, "")):
        return BRAKE_PISTON_INTERVAL_KM_LORRY, "Brake Piston"
    return BRAKE_PISTON_INTERVAL_KM_CAR, "Brake Piston"


BRAKE_KIND = {
    "key": "brake",
    "mileage_type": "Brake Piston Cleaning Mileage",
    "last_caption": "Last Brake Piston Cleaning",
    "next_caption": "Next Brake Piston Cleaning",
    "report_title": "Brake Piston Cleaning Report",
    "interval": next_brake_interval,
}

# Which Vehicle Types each kind applies to (Service: all, Chemical Additive:
# Lorry and Car/Cab, Diesel System Tune - Up: Lorry only, Brake Piston
# Cleaning: Lorry and Car/Cab) and its interval.
SERVICE_KIND["applies"] = lambda t: True
HALF_SERVICE_KIND["applies"] = is_fixed_interval_type
ADDITIVE_KIND["applies"] = is_fixed_interval_type
DIESEL_KIND["applies"] = is_lorry_type
BRAKE_KIND["applies"] = is_fixed_interval_type
SERVICE_KIND["interval_km"] = None
HALF_SERVICE_KIND["interval_km"] = "3000 (Car/Cab) / 2500 or 3000 (Lorry)"
ADDITIVE_KIND["interval_km"] = ADDITIVE_INTERVAL_KM
DIESEL_KIND["interval_km"] = DIESEL_TUNEUP_INTERVAL_KM
BRAKE_KIND["interval_km"] = f"{BRAKE_PISTON_INTERVAL_KM_LORRY} (Lorry) / {BRAKE_PISTON_INTERVAL_KM_CAR} (Car/Cab)"
# Optional second limit: the next one is also due this many months after the
# last one (only Brake Piston Cleaning uses it).
SERVICE_KIND["interval_months"] = None
HALF_SERVICE_KIND["interval_months"] = None
ADDITIVE_KIND["interval_months"] = None
DIESEL_KIND["interval_months"] = None
BRAKE_KIND["interval_months"] = BRAKE_PISTON_INTERVAL_MONTHS


def due_date_info(log_df, vehicle_no, kind):
    """For kinds that also have a months limit (Brake Piston Cleaning):
    returns (due_date, days_left) where due_date is the last cleaning date
    plus the months limit. Returns None for other kinds or when there is no
    usable last entry."""
    months = kind.get("interval_months")
    if not months:
        return None
    last = latest_mileage_entry(log_df, vehicle_no, kind["mileage_type"])
    if not last:
        return None
    last_date = pd.to_datetime(last[1], errors="coerce")
    if pd.isna(last_date):
        return None
    due = (last_date + pd.DateOffset(months=months)).date()
    return due, (due - date.today()).days


def is_due_by_date(log_df, vehicle_no, kind):
    """True when the months limit has passed or is within the warning window."""
    info = due_date_info(log_df, vehicle_no, kind)
    return bool(info) and info[1] <= BRAKE_DUE_WARN_DAYS


def _fmt_mileage(value):
    num = to_number(value)
    if str(value).strip() == "":
        return "—"
    return f"{int(num)}" if num == int(num) else f"{num}"


def urgency_km(log_df, vehicle_no, kind):
    """The figure used to order vehicles: KM left to the next one, smallest
    first. For Brake Piston Cleaning, a vehicle whose 5-month date has
    passed (or is close) is treated as due now. None = can't be worked out."""
    km = km_to_next_service(log_df, vehicle_no, kind)
    if is_due_by_date(log_df, vehicle_no, kind):
        return min(km, 0) if km is not None else 0
    return km


def build_mileage_lines_html(log_df, vehicles, red_below_km=None, kind=None):
    """One horizontal 'line' per vehicle: a thick black track with an orange
    Last Serviced box and a white Weekly Mileage box (each with its date
    underneath), mirroring the reference layout. The Rider's name (from
    Sheet2) is shown in brackets on the line below the Vehicle No."""
    kind = kind or SERVICE_KIND
    last_type = kind["mileage_type"]
    interval_fn = kind["interval"]

    # Vehicles that were sold (see HIDDEN_FROM_REPORTS_VEHICLES) are left out.
    vehicles = [v for v in vehicles if not is_hidden_from_reports(v)]

    # Lines are ordered by km left to the next service, smallest first
    # (overdue vehicles with negative values come first); vehicles whose
    # value can't be calculated go last, in Vehicle No order.
    vehicles = sorted(
        vehicles,
        key=lambda v: (
            urgency_km(log_df, v, kind) is None,
            urgency_km(log_df, v, kind) if urgency_km(log_df, v, kind) is not None else 0,
            v,
        ),
    )

    rows_html = []
    for vno in vehicles:
        serviced = latest_mileage_entry(log_df, vno, last_type)
        weekly = latest_mileage_entry(log_df, vno, "Weekly Mileage")

        # Rider name (from Sheet2) shown in brackets under the Vehicle No.
        rider_name = str(vehicle_details.get(vno, {}).get("Rider", "")).strip()
        rider_html = f'<div class="rider">({html.escape(rider_name)})</div>' if rider_name else ""

        # Others (Fork Lift, Generator, ...) record Hours and have no next service.
        is_hours = is_hours_vehicle_type(vehicle_map.get(vno, ""))
        unit = "hrs" if is_hours else "km"

        s_val = _fmt_mileage(serviced[0]) if serviced else "—"
        s_date = html.escape(serviced[1]) if serviced else "&nbsp;"
        w_val = _fmt_mileage(weekly[0]) if weekly else "—"
        w_date = html.escape(weekly[1]) if weekly else "&nbsp;"

        # Next service = last serviced mileage + the interval for the oil
        # used at that service (Castrol 5000 km, Bajaj Genuine 2500 km).
        interval, interval_label = interval_fn(log_df, vno)
        due_info = due_date_info(log_df, vno, kind)
        if serviced and interval:
            n_val = _fmt_mileage(to_number(serviced[0]) + interval)
            if due_info:
                n_note = f"or by {html.escape(due_info[0].isoformat())}"
            else:
                n_note = f"{html.escape(interval_label)} (+{interval} km)"
        else:
            n_val = "—"
            n_note = "Oil type not set" if serviced else "&nbsp;"

        # Difference between the latest Weekly Mileage and the Last Serviced
        # mileage (KM run since the service), shown in red on the line
        # between those two boxes. Plain line if either value is missing.
        if serviced and weekly:
            diff_val = to_number(weekly[0]) - to_number(serviced[0])
            diff_html = f'<div class="diff"><span>{html.escape(_fmt_mileage(diff_val))} {unit}</span></div>'
        else:
            diff_html = '<div class="seg mid"></div>'

        # KM still to go until the next service: Next Service mileage minus
        # the latest Weekly Mileage, shown in red on the line between those
        # two boxes. Plain line if the next service can't be worked out yet.
        if serviced and interval and weekly:
            remaining_val = (to_number(serviced[0]) + interval) - to_number(weekly[0])
            remaining_html = f'<div class="diff"><span>{html.escape(_fmt_mileage(remaining_val))} km</span></div>'
        else:
            remaining_html = '<div class="seg mid"></div>'

        # Only when asked for (the Serviced Report): colour the Next Service
        # box red once the KM left to the next service is below the limit
        # (or, for Brake Piston Cleaning, the 5-month date is near/passed).
        next_box_class = "nextsvc"
        if red_below_km is not None:
            km_low = bool(serviced and interval and weekly and remaining_val < red_below_km)
            date_low = bool(due_info and due_info[1] <= BRAKE_DUE_WARN_DAYS)
            if km_low or date_low:
                next_box_class = "nextsvc low"

        if is_hours:
            tail_html = ""
        else:
            tail_html = f"""{remaining_html}
            <div class="col wide">
              <div class="cap">{html.escape(kind["next_caption"])}</div>
              <div class="box {next_box_class}">{html.escape(n_val)}</div>
              <div class="dt">{n_note}</div>
            </div>"""

        rows_html.append(f"""
        <div class="row">
          <div class="vlabel">
            <div class="vno">{html.escape(vno)}</div>
            {rider_html}
          </div>
          <div class="track">
            <div class="seg short"></div>
            <div class="col">
              <div class="cap">{html.escape(kind["last_caption"])}</div>
              <div class="box serviced">{html.escape(s_val)}</div>
              <div class="dt">{s_date}</div>
            </div>
            {diff_html}
            <div class="col">
              <div class="cap">{"Weekly Hours" if is_hours else "Weekly Mileage"}</div>
              <div class="box weekly">{html.escape(w_val)}</div>
              <div class="dt">{w_date}</div>
            </div>
            {tail_html}
            <div class="seg long"></div>
          </div>
        </div>
        """)

    return f"""
    <style>
      body {{ margin: 0; font-family: "Source Sans Pro", Arial, sans-serif; background: transparent; }}
      .row {{
        display: flex; align-items: center; height: 104px;
        background: #ffffff; border: 1px solid #cfcfcf; border-radius: 6px;
        margin-bottom: 10px; padding: 0 10px; box-sizing: border-box;
      }}
      .vlabel {{
        flex: 0 0 140px; display: flex; flex-direction: column;
        align-items: center; justify-content: center; text-align: center;
      }}
      .vno {{ font-weight: 700; font-size: 15px; color: #111; }}
      .rider {{
        font-weight: 600; font-size: 12px; color: #555; margin-top: 3px;
        max-width: 130px; word-break: break-word; line-height: 1.2;
      }}
      .track {{ flex: 1; display: flex; align-items: center; min-width: 0; }}
      .seg {{ height: 6px; background: #000; }}
      .seg.short {{ flex: 0 0 24px; }}
      .seg.mid {{ flex: 0 0 40px; }}
      .seg.long {{ flex: 1; }}
      .col {{ flex: 0 0 112px; text-align: center; }}
      .cap {{ font-size: 13px; color: #111; margin-bottom: 3px; white-space: nowrap; }}
      .box {{
        height: 38px; line-height: 38px; font-weight: 700; font-size: 18px;
        box-sizing: border-box; color: #111;
      }}
      .box.serviced {{ background: #ed7d31; }}
      .box.weekly {{ background: #ffffff; border: 2px solid #f2b705; }}
      .col.wide {{ flex: 0 0 150px; }}
      .box.nextsvc {{ background: #1e6fd9; color: #ffffff; }}
      .box.nextsvc.low {{ background: #e00000; }}
      .diff {{ flex: 0 0 80px; position: relative; height: 6px; background: #000; }}
      .diff span {{
        position: absolute; left: -10px; right: -10px; bottom: 9px;
        text-align: center; color: #e00000; font-weight: 700; font-size: 13px; white-space: nowrap;
      }}
      .dt {{ font-size: 12px; font-weight: 700; color: #111; margin-top: 3px; }}
    </style>
    {''.join(rows_html)}
    """


def build_mileage_timeline_html(log_df, vehicle_no):
    """One horizontal line for a single vehicle that lists every Weekly
    Mileage (white box) and Serviced Mileage (orange box) entry in date
    order, oldest on the left. The KM run between two consecutive entries is
    shown in red on the line between their boxes. Returns "" when the
    vehicle has no Weekly/Serviced entries. Scrolls sideways if long."""
    if log_df.empty:
        return ""
    sub = log_df[
        (log_df["Vehicle No"] == vehicle_no)
        & (log_df["Mileage Type"].isin(["Weekly Mileage", "Serviced Mileage"]))
    ]
    if sub.empty:
        return ""
    sub = sub.sort_values(["Date", "Timestamp"], ascending=[True, True])

    rider_name = str(vehicle_details.get(vehicle_no, {}).get("Rider", "")).strip()
    rider_html = f'<div class="rider">({html.escape(rider_name)})</div>' if rider_name else ""

    unit = "hrs" if is_hours_vehicle_type(vehicle_map.get(vehicle_no, "")) else "km"
    parts = ['<div class="seg short"></div>']
    prev_mileage = None
    for _, entry in sub.iterrows():
        is_service = entry["Mileage Type"] == "Serviced Mileage"
        current = to_number(entry["Mileage (KM)"])
        if prev_mileage is not None:
            parts.append(
                f'<div class="diff"><span>{html.escape(_fmt_mileage(current - prev_mileage))} {unit}</span></div>'
            )
        parts.append(f"""
            <div class="col">
              <div class="cap">{"Serviced" if is_service else "Weekly"}</div>
              <div class="box {"serviced" if is_service else "weekly"}">{html.escape(_fmt_mileage(entry["Mileage (KM)"]))}</div>
              <div class="dt">{html.escape(str(entry["Date"]))}</div>
            </div>
        """)
        prev_mileage = current
    parts.append('<div class="seg end"></div>')

    return f"""
    <style>
      body {{ margin: 0; font-family: "Source Sans Pro", Arial, sans-serif; background: transparent; }}
      .scroller {{ overflow-x: auto; padding-bottom: 6px; }}
      .row {{
        display: flex; align-items: center; height: 104px; min-width: max-content;
        background: #ffffff; border: 1px solid #cfcfcf; border-radius: 6px;
        padding: 0 10px; box-sizing: border-box;
      }}
      .vlabel {{
        flex: 0 0 140px; display: flex; flex-direction: column;
        align-items: center; justify-content: center; text-align: center;
      }}
      .vno {{ font-weight: 700; font-size: 15px; color: #111; }}
      .rider {{
        font-weight: 600; font-size: 12px; color: #555; margin-top: 3px;
        max-width: 130px; word-break: break-word; line-height: 1.2;
      }}
      .track {{ display: flex; align-items: center; }}
      .seg {{ height: 6px; background: #000; }}
      .seg.short {{ flex: 0 0 24px; }}
      .seg.end {{ flex: 0 0 40px; }}
      .col {{ flex: 0 0 104px; text-align: center; }}
      .cap {{ font-size: 13px; color: #111; margin-bottom: 3px; white-space: nowrap; }}
      .box {{
        height: 38px; line-height: 38px; font-weight: 700; font-size: 18px;
        box-sizing: border-box; color: #111;
      }}
      .box.serviced {{ background: #ed7d31; }}
      .box.weekly {{ background: #ffffff; border: 2px solid #f2b705; }}
      .diff {{ flex: 0 0 80px; position: relative; height: 6px; background: #000; }}
      .diff span {{
        position: absolute; left: -10px; right: -10px; bottom: 9px;
        text-align: center; color: #e00000; font-weight: 700; font-size: 13px; white-space: nowrap;
      }}
      .dt {{ font-size: 12px; font-weight: 700; color: #111; margin-top: 3px; }}
    </style>
    <div class="scroller">
      <div class="row">
        <div class="vlabel">
          <div class="vno">{html.escape(str(vehicle_no))}</div>
          {rider_html}
        </div>
        <div class="track">
          {''.join(parts)}
        </div>
      </div>
    </div>
    """


# -------------------------------------------------------------------------
# Serviced Report / Chemical Additive Report helpers
# -------------------------------------------------------------------------
# Vehicle Types left out of the Mileage Inspection and the reports.
EXCLUDED_VEHICLE_TYPES = {"other", "others"}


def is_excluded_vehicle_type(vehicle_type):
    return str(vehicle_type).strip().lower() in EXCLUDED_VEHICLE_TYPES


def is_hours_vehicle_type(vehicle_type):
    """True for the Others vehicle type (Fork Lift, Generator, ...). These
    have no mileage: they record Hours instead, and are only shown (no next
    service) on the Service Details page."""
    return is_excluded_vehicle_type(vehicle_type)


def vehicle_type_group_rank(vehicle_type):
    """Report group order: Bike (0), Lorry (1), Car/Cab (2); a
    vehicle with a blank Vehicle Type goes last (3), Others after that (4)."""
    vtype = str(vehicle_type).strip().lower()
    if not vtype:
        return 3
    if is_hours_vehicle_type(vtype):
        return 4
    if "lorry" in vtype:
        return 1
    if "car" in vtype or "cab" in vtype:
        return 2
    return 0


def km_to_next_service(log_df, vehicle_no, kind=None):
    """KM still to go until the next service (or additive change): (last
    Serviced/Additive Changed Mileage + interval) minus the latest Weekly
    Mileage — the same figure shown in red on the Mileage Lines. Negative
    means overdue. Returns None when it can't be worked out."""
    kind = kind or SERVICE_KIND
    serviced = latest_mileage_entry(log_df, vehicle_no, kind["mileage_type"])
    weekly = latest_mileage_entry(log_df, vehicle_no, "Weekly Mileage")
    interval, _ = kind["interval"](log_df, vehicle_no)
    if serviced and weekly and interval:
        return (to_number(serviced[0]) + interval) - to_number(weekly[0])
    return None


def build_serviced_report_rows(log_df, vehicle_types=None, kind=None):
    """One row per vehicle (optionally limited to the given Vehicle Types),
    leaving out the Others vehicle type and sold vehicles. Rows are grouped
    Bike, Lorry, then Car/Cab, and within each group ordered by KM left to
    the next service, smallest first (overdue vehicles first); vehicles
    whose value can't be calculated go last in their group."""
    rows = []
    for vno, info in vehicle_details.items():
        vtype = info.get("Vehicle Type", "")
        # Others (Fork Lift, Generator, ...) appear in the Service report only.
        if is_excluded_vehicle_type(vtype) and (kind or SERVICE_KIND) is not SERVICE_KIND:
            continue
        # Sold vehicles are hidden from all reports.
        if is_hidden_from_reports(vno):
            continue
        if vehicle_types and vtype not in vehicle_types:
            continue
        # Chemical additive: Lorry and Car/Cab only. Diesel tune-up: Lorry
        # only. Brake piston cleaning: Lorry and Car/Cab only.
        if not (kind or SERVICE_KIND)["applies"](vtype):
            continue
        rows.append({
            "Vehicle No": vno,
            "Vehicle Type": vtype,
            "Rider": info.get("Rider", ""),
            "km": urgency_km(log_df, vno, kind or SERVICE_KIND),
        })
    rows.sort(key=lambda r: (
        vehicle_type_group_rank(r["Vehicle Type"]),
        r["km"] is None,
        r["km"] if r["km"] is not None else 0,
        r["Vehicle No"],
    ))
    return rows


def serviced_line_data(log_df, vehicle_no, kind=None):
    """The figures shown on one report line — the same values the Mileage
    Lines show for a vehicle (Last Serviced / Additive Changed, Weekly
    Mileage, the two red KM figures and the Next figure)."""
    kind = kind or SERVICE_KIND
    serviced = latest_mileage_entry(log_df, vehicle_no, kind["mileage_type"])
    weekly = latest_mileage_entry(log_df, vehicle_no, "Weekly Mileage")
    interval, interval_label = kind["interval"](log_df, vehicle_no)
    due_info = due_date_info(log_df, vehicle_no, kind)

    data = {
        "s_val": _fmt_mileage(serviced[0]) if serviced else "—",
        "s_date": serviced[1] if serviced else "",
        "w_val": _fmt_mileage(weekly[0]) if weekly else "—",
        "w_date": weekly[1] if weekly else "",
        "diff": None,
        "remaining": None,
        "remaining_km": None,
        "date_low": bool(due_info and due_info[1] <= BRAKE_DUE_WARN_DAYS),
        "is_hours": is_hours_vehicle_type(vehicle_map.get(vehicle_no, "")),
    }
    if serviced and interval:
        data["n_val"] = _fmt_mileage(to_number(serviced[0]) + interval)
        if due_info:
            data["n_note"] = f"or by {due_info[0].isoformat()}"
        else:
            data["n_note"] = f"{interval_label} (+{interval} km)"
    else:
        data["n_val"] = "—"
        data["n_note"] = "Oil type not set" if serviced else ""
    if serviced and weekly:
        data["diff"] = f"{_fmt_mileage(to_number(weekly[0]) - to_number(serviced[0]))} {'hrs' if data['is_hours'] else 'km'}"
    if serviced and interval and weekly:
        remaining_km = (to_number(serviced[0]) + interval) - to_number(weekly[0])
        data["remaining_km"] = remaining_km
        data["remaining"] = f"{_fmt_mileage(remaining_km)} km"
    return data


def build_serviced_report_pdf(rows, log_df, kind=None):
    """Renders the Serviced Report (or Chemical Additive Report) as a
    portrait PDF laid out like the Mileage Lines: one line per vehicle
    (Vehicle No with the Rider in brackets, orange Last Serviced box, white
    Weekly Mileage box, blue Next Service box, red KM figures on the line),
    grouped Bike, Lorry, Car/Cab. `rows` must already be ordered (see
    build_serviced_report_rows)."""
    kind = kind or SERVICE_KIND
    group_names = {0: "Bike", 1: "Lorry", 2: "Car/Cab", 3: "No Vehicle Type", 4: "Others"}
    buffer = io.BytesIO()
    page_w, page_h = A4
    c = canvas.Canvas(buffer, pagesize=(page_w, page_h))
    c.setTitle(kind["report_title"])

    margin = 12 * mm
    row_h = 26 * mm
    gap = 3 * mm
    head_h = 9 * mm
    left, right = margin, page_w - margin
    bottom_limit = margin + 6 * mm
    black = colors.black
    grey = colors.HexColor("#555555")
    red = colors.HexColor("#e00000")

    def fit_text(text, font, size, max_w):
        text = str(text)
        if stringWidth(text, font, size) <= max_w:
            return text
        while text and stringWidth(text + "..", font, size) > max_w:
            text = text[:-1]
        return text + ".."

    def new_page_top():
        c.showPage()
        return page_h - margin

    def draw_heading(y, text):
        c.setFillColor(black)
        c.setFont("Helvetica-Bold", 12)
        c.drawString(left, y - 6 * mm, text)
        return y - head_h

    def draw_row(yb, r):
        d = serviced_line_data(log_df, r["Vehicle No"], kind)
        cy = yb + row_h / 2

        # Row card
        c.setFillColor(colors.white)
        c.setStrokeColor(colors.HexColor("#cfcfcf"))
        c.setLineWidth(0.6)
        c.roundRect(left, yb, right - left, row_h, 1.5 * mm, stroke=1, fill=1)

        # Vehicle No, with the Rider in brackets underneath
        label_cx = left + 17 * mm
        rider = str(r["Rider"]).strip()
        c.setFillColor(black)
        c.setFont("Helvetica-Bold", 10)
        c.drawCentredString(
            label_cx, cy + (1.5 * mm if rider else -1.2 * mm),
            fit_text(r["Vehicle No"], "Helvetica-Bold", 10, 30 * mm),
        )
        if rider:
            c.setFont("Helvetica-Bold", 8)
            c.setFillColor(grey)
            c.drawCentredString(label_cx, cy - 3 * mm, fit_text(f"({rider})", "Helvetica-Bold", 8, 30 * mm))

        # The thick black track
        x_track = left + 34 * mm
        x_end = right - 4 * mm
        c.setFillColor(black)
        c.rect(x_track, cy - 0.7 * mm, x_end - x_track, 1.4 * mm, stroke=0, fill=1)

        box_h = 9 * mm

        def draw_col(x_left, col_w, caption, value, note, fill, text_color, stroke=None):
            cx = x_left + col_w / 2
            bw = col_w - 2 * mm
            c.setFillColor(black)
            c.setFont("Helvetica", 8)
            c.drawCentredString(cx, cy + box_h / 2 + 2 * mm, fit_text(caption, "Helvetica", 8, col_w + 8 * mm))
            c.setFillColor(fill)
            if stroke is not None:
                c.setStrokeColor(stroke)
                c.setLineWidth(1)
                c.rect(cx - bw / 2, cy - box_h / 2, bw, box_h, stroke=1, fill=1)
            else:
                c.rect(cx - bw / 2, cy - box_h / 2, bw, box_h, stroke=0, fill=1)
            c.setFillColor(text_color)
            c.setFont("Helvetica-Bold", 12)
            c.drawCentredString(cx, cy - 1.5 * mm, value)
            c.setFillColor(black)
            c.setFont("Helvetica-Bold", 7.5)
            c.drawCentredString(cx, cy - box_h / 2 - 3.5 * mm, fit_text(note, "Helvetica-Bold", 7.5, col_w + 8 * mm))

        def draw_seg_text(x_left, seg_w, text):
            if text:
                c.setFillColor(red)
                c.setFont("Helvetica-Bold", 8)
                c.drawCentredString(x_left + seg_w / 2, cy + 2 * mm, text)

        # The Next Service box turns red when 500 km or fewer are left
        # (below 501 km), including vehicles that are already overdue. For
        # Brake Piston Cleaning it also turns red when the 5-month date is
        # near or passed.
        low_km = (d["remaining_km"] is not None and d["remaining_km"] < 501) or d["date_low"]
        next_fill = red if low_km else colors.HexColor("#1e6fd9")

        x = x_track + 3 * mm
        draw_col(x, 26 * mm, kind["last_caption"], d["s_val"], d["s_date"], colors.HexColor("#ed7d31"), black)
        x += 26 * mm
        draw_seg_text(x, 17 * mm, d["diff"])
        x += 17 * mm
        draw_col(x, 26 * mm, "Weekly Hours" if d["is_hours"] else "Weekly Mileage", d["w_val"], d["w_date"], colors.white, black, stroke=colors.HexColor("#f2b705"))
        if d["is_hours"]:
            return  # Others (Fork Lift, Generator, ...): no next service
        x += 26 * mm
        draw_seg_text(x, 17 * mm, d["remaining"])
        x += 17 * mm
        draw_col(x, 42 * mm, kind["next_caption"], d["n_val"], d["n_note"], next_fill, colors.white)

    # Page title
    c.setFillColor(black)
    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(page_w / 2, page_h - margin - 5 * mm, "Vehicle History Monitoring System - KMN")
    c.setFont("Helvetica-Bold", 12)
    c.drawString(left, page_h - margin - 14 * mm, kind["report_title"])
    c.setFont("Helvetica", 8)
    c.setFillColor(grey)
    c.drawRightString(right, page_h - margin - 14 * mm, f"Generated on {date.today().isoformat()}")
    y = page_h - margin - 19 * mm

    current_rank = None
    for r in rows:
        rank = vehicle_type_group_rank(r["Vehicle Type"])
        if rank != current_rank:
            if y - (head_h + row_h) < bottom_limit:
                y = new_page_top()
            y = draw_heading(y, group_names.get(rank, ""))
            current_rank = rank
        elif y - row_h < bottom_limit:
            y = new_page_top()
            y = draw_heading(y, f"{group_names.get(rank, '')} (continued)")
        draw_row(y - row_h, r)
        y -= row_h + gap

    footer_extra = 4 if kind.get("interval_months") else 0
    if y - (13 + footer_extra * 1) * mm < margin:
        y = new_page_top()
    c.setFont("Helvetica", 7.5)
    c.setFillColor(grey)
    c.drawString(
        left, y - 3 * mm,
        f"Red figures on the line: KM run since the {kind['last_caption'].lower()} mileage (between {kind['last_caption']} and Weekly Mileage) and",
    )
    c.drawString(
        left, y - 6.5 * mm,
        f"KM left until the next one (between Weekly Mileage and {kind['next_caption']}). Zero or negative = due or overdue.",
    )
    c.drawString(
        left, y - 10 * mm,
        f"A red {kind['next_caption']} box means 500 km or fewer are left.",
    )
    if kind.get("interval_months"):
        c.drawString(
            left, y - 13.5 * mm,
            f"The next one is due after {kind['interval_km']} km or {kind['interval_months']} months from the last one, whichever comes first "
            f"(date shown under the box; red when it is within {BRAKE_DUE_WARN_DAYS} days or passed).",
        )
    c.save()
    return buffer.getvalue()


# =========================================================================
# LOGIN GATE
# =========================================================================
def render_login():
    inject_login_style()

    with st.form("login_form"):
        st.markdown('<div class="login-title">Welcome 👋 Vehicle History Monitoring System 🔧🚗</div>', unsafe_allow_html=True)
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("🔐 Login", type="primary", use_container_width=True)
        if submitted:
            if username in USERS and USERS[username] == password:
                st.session_state["authenticated"] = True
                st.session_state["username"] = username
                st.rerun()
            else:
                st.error("❌ Invalid username or password.")


if not st.session_state["authenticated"]:
    render_login()
    st.stop()

# =========================================================================
# MAIN APP (authenticated)
# =========================================================================
inject_base_style()
inject_sidebar_style()

st.markdown("<h1 style='text-align: center;'>Vehicle History Monitoring System - KMN</h1>", unsafe_allow_html=True)

# Sidebar: branded header, the same Sections list as before (styled only),
# Refresh, the signed-in user card with Log out, and a footer.
# Logo shown at the top centre of the sidebar. The file must sit in the same
# folder as this app (e.g. the GitHub repo root). If it is missing, nothing
# is shown and the rest of the sidebar is unaffected.
SIDEBAR_LOGO_FILE = "KMN-Aqua-logo.png"
_sidebar_logo_src = image_src_from_cell(SIDEBAR_LOGO_FILE)
_sidebar_logo_html = (
    f"<div class='nav-logo'><img src=\"{html.escape(_sidebar_logo_src, quote=True)}\" alt='KMN Aqua'></div>"
    if _sidebar_logo_src else ""
)

with st.sidebar:
    st.markdown(
        f"{_sidebar_logo_html}"
        "<div class='nav-brand'>"
        "<div class='nav-brand-title'>Vehicle History</div>"
        "<div class='nav-brand-sub'>KMN &middot; Monitoring System</div>"
        "</div>",
        unsafe_allow_html=True,
    )
    # Menu items are buttons (no round radio point); the active one is
    # highlighted. The chosen section is kept in session state.
    SECTIONS = [
        "Record Entering", "View", "Vehicle Details", "Analytics",
        "Mileage Inspection", "Service Details", "Half Service Details",
        "Chemical Additive Details",
        "Diesel System Tune - Up", "Brake Piston Cleaning",
    ]
    if st.session_state.get("phase") not in SECTIONS:
        st.session_state["phase"] = SECTIONS[0]
    def _go_to_section(section):
        st.session_state["phase"] = section

    # on_click runs before the page reruns, so a click costs one run instead
    # of two (the old click + st.rerun() ran the whole script twice).
    for _section in SECTIONS:
        st.button(
            _section,
            key=f"nav_{_section}",
            use_container_width=True,
            type="primary" if st.session_state["phase"] == _section else "secondary",
            on_click=_go_to_section,
            args=(_section,),
        )
    phase = st.session_state["phase"]
    st.markdown("<div class='nav-spacer'></div>", unsafe_allow_html=True)
    # One Refresh for the whole app: clears every cached read so the next
    # load fetches fresh data from the Google Sheet.
    if st.button("🔄 Refresh data", use_container_width=True, key="sidebar_refresh"):
        clear_data_caches()
        st.rerun()
    _sb_username = st.session_state["username"] or "User"
    st.markdown(
        f"<div class='nav-user'>"
        f"<div class='nav-avatar'>{html.escape(_sb_username[:1].upper())}</div>"
        f"<div><div class='nav-user-name'>{html.escape(_sb_username)}</div>"
        f"<div class='nav-user-status'><span class='nav-dot'></span>Signed in</div></div>"
        f"</div>",
        unsafe_allow_html=True,
    )
    if st.button("🚪 Log out", use_container_width=True, key="sidebar_logout"):
        st.session_state["authenticated"] = False
        st.session_state["username"] = ""
        st.rerun()
    st.markdown(
        f"<div class='nav-footer'>Data as of {date.today().strftime('%d %b %Y')}<br>Vehicle History Monitoring System</div>",
        unsafe_allow_html=True,
    )
st.markdown("---")

# =========================================================================
# SETUP CHECK
# =========================================================================
if not _gsheet_configured():
    st.error("❌ Google Sheets is not configured yet.")
    with st.expander("⚙️ How to connect this app to a Google Sheet", expanded=True):
        st.markdown(
            "1. Create a Google Cloud project, enable the **Google Sheets API** and "
            "**Google Drive API**, and create a **Service Account**.\n"
            "2. Create a JSON key for that service account and copy its contents.\n"
            "3. Open the target Google Sheet and share it (Editor access) with the "
            "service account's `client_email` address.\n"
            "4. Make sure the Sheet has a tab named **Sheet2** with columns "
            "**Vehicle No**, **Vehicle Type**, **Rider**, and **Brand** listing every vehicle.\n"
            "5. Add the following to your app's Streamlit secrets:\n"
        )
        st.code(
            '[gcp_service_account]\n'
            'type = "service_account"\n'
            'project_id = "..."\n'
            'private_key_id = "..."\n'
            'private_key = \'\'\'-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n\'\'\'\n'
            'client_email = "...@....iam.gserviceaccount.com"\n'
            'client_id = "..."\n'
            'auth_uri = "https://accounts.google.com/o/oauth2/auth"\n'
            'token_uri = "https://oauth2.googleapis.com/token"\n'
            'auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"\n'
            'client_x509_cert_url = "..."\n\n'
            '[gsheet]\n'
            'sheet_id = "the-id-from-the-sheet-url"\n'
            'worksheet_name = "VehicleHistory"\n'
            'vehicle_worksheet_name = "Sheet2"\n'
            'mileage_log_worksheet_name = "MileageLog"\n',
            language="toml",
        )
    st.stop()

try:
    get_worksheet()
except Exception as e:
    st.error(f"❌ Could not connect to the Google Sheet. Check your secrets and sharing settings.\n\n{e}")
    st.stop()

# Give every existing record without a Record ID one (runs once per app start).
try:
    backfill_record_ids()
except Exception as e:
    st.warning(f"⚠️ Could not add Record IDs to existing records.\n\n{e}")

try:
    vehicle_details = load_vehicle_details()
except Exception as e:
    vehicle_details = {}
    st.warning(
        f"⚠️ Could not read the vehicle list from **{_vehicle_worksheet_name()}**. "
        f"Make sure that tab exists with a 'Vehicle No' column.\n\n{e}"
    )

vehicle_map = {vno: info.get("Vehicle Type", "") for vno, info in vehicle_details.items()}

# =========================================================================
# PHASE 1 — RECORD ENTERING
# =========================================================================
if phase == "Record Entering":
    st.markdown("#### 📋 Record Entering")

    vehicle_options = sorted(vehicle_map.keys())

    if not vehicle_options:
        st.info(
            f"No vehicles found in the **{_vehicle_worksheet_name()}** tab yet. "
            "Add vehicles there (with a 'Vehicle No' column) before creating records."
        )
    else:
        # Vehicle No lives outside the form so the Vehicle Type preview
        # updates live as soon as a vehicle is selected. Event Type is also
        # kept outside the form for the same reason — the Vehicle Part
        # options below depend on it, and widgets inside a form don't
        # trigger a rerun on change.
        vehicle_no = st.selectbox("Vehicle No *", vehicle_options, key="entry_vehicle_no")
        vehicle_type = vehicle_map.get(vehicle_no, "")
        st.text_input("Vehicle Type", value=vehicle_type, disabled=True)
        event_type = st.selectbox("Event Type", EVENT_TYPES, key="entry_event_type")

        # The Description/Cost table resets after a save by rendering it
        # under a brand-new widget key each time.
        if "_items_key_version" not in st.session_state:
            st.session_state["_items_key_version"] = 0
        items_key = f"entry_items_{st.session_state['_items_key_version']}"

        with st.form("add_entry_form", clear_on_submit=False):
            c1, c2 = st.columns(2)
            with c1:
                event_date = st.date_input("Date *", value=date.today(), key="entry_date")
                mileage = st.text_input(
                    "Mileage (KM) *", key="entry_mileage",
                    placeholder="e.g. 15000 or NA",
                )
            with c2:
                part_options = vehicle_part_options(event_type)
                if _SELECTBOX_SUPPORTS_NEW_OPTIONS:
                    place = st.selectbox(
                        "Place *",
                        options=known_places(),
                        index=None,
                        placeholder="Start typing a place...",
                        accept_new_options=True,
                        key="entry_place",
                    )
                    place = place or ""
                else:
                    place = st.text_input("Place *", key="entry_place")

            st.markdown("**Description of Goods / Service \\*, Vehicle Part, and Cost \\***")
            items_df = st.data_editor(
                pd.DataFrame({
                    "Description of Goods / Service *": [""],
                    "Cost *": [0.0],
                    "Vehicle Part": [part_options[0]]
                }),
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                key=items_key,
                column_config={
                    "Description of Goods / Service *": st.column_config.TextColumn(width="large"),
                    "Cost *": st.column_config.NumberColumn(step=0.01, format="%.2f"),
                    "Vehicle Part": st.column_config.SelectboxColumn(options=part_options)
                },
            )

            submitted = st.form_submit_button("💾 Save Entry", type="primary", use_container_width=True)
            if submitted:
                errors = []
                if not vehicle_no:
                    errors.append("Vehicle No is required.")
                if not place.strip():
                    errors.append("Place is required.")
                mileage_str = mileage.strip()
                mileage_value = ""
                if not mileage_str:
                    errors.append("Mileage (KM) is required.")
                elif mileage_str.upper() == "NA":
                    mileage_value = "NA"
                else:
                    try:
                        as_float = float(mileage_str)
                        if as_float < 0:
                            errors.append("Mileage (KM) must be a positive number or 'NA'.")
                        else:
                            mileage_value = int(as_float) if as_float == int(as_float) else as_float
                    except ValueError:
                        errors.append("Mileage (KM) must be a number or 'NA'.")

                valid_items = []
                incomplete_row = False
                for _, item in items_df.iterrows():
                    desc = str(item.get("Description of Goods / Service *", "") or "").strip()
                    row_part = str(item.get("Vehicle Part", "") or "").strip() or part_options[0]
                    try:
                        cost_val = float(item.get("Cost *", 0.0) or 0.0)
                    except (TypeError, ValueError):
                        cost_val = 0.0

                    if not desc and cost_val == 0:
                        continue
                    if not desc:
                        incomplete_row = True
                        continue
                    valid_items.append((desc, row_part, cost_val))

                if incomplete_row:
                    errors.append("Each row with a Cost needs a Description of Goods / Service too.")
                if not valid_items:
                    errors.append("Add at least one Description of Goods / Service and Cost entry.")

                if errors:
                    for err in errors:
                        st.error(f"❌ {err}")
                else:
                    records = [
                        {
                            "Timestamp": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S.%f"),
                            "Vehicle No": vehicle_no,
                            "Vehicle Type": vehicle_type,
                            "Date": event_date.isoformat(),
                            "Mileage (KM)": mileage_value,
                            "Event Type": event_type,
                            "Place": place.strip(),
                            "Description of Goods / Service": desc,
                            "Cost": cost_val,
                            "User": st.session_state["username"],
                            "Vehicle Part": row_part,
                        }
                        for desc, row_part, cost_val in valid_items
                    ]
                    append_records(records)
                    entry_word = "entry" if len(records) == 1 else "entries"
                    st.success(f"✅ Saved {len(records)} {entry_word} for Vehicle No {vehicle_no}.")
                    time.sleep(1)
                    st.session_state["_items_key_version"] += 1
                    st.rerun()

        # -----------------------------------------------------------------
        # EDIT ENTRY — fix an entry that was entered by mistake. Pick the
        # record by its Record ID; it is updated in place in the Google
        # Sheet. The original Timestamp, Vehicle No, Vehicle Type, User and
        # Record ID are kept, and the "Edited Date" and "Edited By" columns
        # record when it was edited and by whom.
        # -----------------------------------------------------------------
        st.markdown("---")
        with st.expander("✏️ Edit Entry", expanded=False):
            st.caption("Select a Record ID, correct the entry and save. The sheet records the edited date and the user who edited it.")

            try:
                edit_all_df = load_data_with_rows()
            except Exception as e:
                edit_all_df = pd.DataFrame(columns=COLUMN_ORDER + ["_row"])
                st.error(f"❌ Could not read data from the Google Sheet.\n\n{e}")

            edit_df = edit_all_df[edit_all_df["Record ID"].str.strip() != ""]

            if edit_df.empty:
                st.info("No records with a Record ID yet.")
            else:
                edit_df = edit_df.assign(_idnum=edit_df["Record ID"].map(_record_id_number))
                edit_df = edit_df.sort_values("_idnum", ascending=False)
                edit_record_id = st.selectbox(
                    "Record ID",
                    edit_df["Record ID"].tolist(),
                    key="edit_record_id",
                )
                sel = edit_df[edit_df["Record ID"] == edit_record_id].iloc[0]
                edit_row_no = int(sel["_row"])

                st.caption(f"Vehicle No: {sel['Vehicle No']} ({sel['Vehicle Type']})")

                # Event Type sits outside the form so the Vehicle Part options
                # below update live when it changes.
                edit_event_options = list(EVENT_TYPES)
                if sel["Event Type"] and sel["Event Type"] not in edit_event_options:
                    edit_event_options.append(sel["Event Type"])
                edit_event_default = edit_event_options.index(sel["Event Type"]) if sel["Event Type"] in edit_event_options else 0
                edit_event_type = st.selectbox(
                    "Event Type",
                    edit_event_options,
                    index=edit_event_default,
                    key=f"edit_event_type_{edit_record_id}",
                )

                edit_part_options = list(vehicle_part_options(edit_event_type))
                if sel["Vehicle Part"] and sel["Vehicle Part"] not in edit_part_options and edit_event_type == sel["Event Type"]:
                    edit_part_options.append(sel["Vehicle Part"])
                edit_part_default = edit_part_options.index(sel["Vehicle Part"]) if sel["Vehicle Part"] in edit_part_options else 0

                parsed_date = pd.to_datetime(sel["Date"], errors="coerce")
                edit_date_default = parsed_date.date() if pd.notna(parsed_date) else date.today()

                with st.form("edit_entry_form", clear_on_submit=False):
                    e1, e2 = st.columns(2)
                    with e1:
                        edit_date = st.date_input("Date *", value=edit_date_default, key=f"edit_date_{edit_record_id}")
                        edit_mileage = st.text_input(
                            "Mileage (KM) *", value=sel["Mileage (KM)"], key=f"edit_mileage_{edit_record_id}",
                            placeholder="e.g. 15000 or NA",
                        )
                        edit_part = st.selectbox(
                            "Vehicle Part", edit_part_options, index=edit_part_default,
                            key=f"edit_part_{edit_record_id}_{edit_event_type}",
                        )
                    with e2:
                        edit_place = st.text_input("Place *", value=sel["Place"], key=f"edit_place_{edit_record_id}")
                        edit_desc = st.text_input(
                            "Description of Goods / Service *", value=sel["Description of Goods / Service"],
                            key=f"edit_desc_{edit_record_id}",
                        )
                        edit_cost = st.number_input(
                            "Cost *", value=float(to_number(sel["Cost"])), step=0.01, format="%.2f",
                            key=f"edit_cost_{edit_record_id}",
                        )

                    if sel["Edited Date"] or sel["Edited By"]:
                        st.caption(f"Last edited: {sel['Edited Date']} by {sel['Edited By']}")

                    edit_submitted = st.form_submit_button("💾 Save Changes", type="primary", use_container_width=True)
                    if edit_submitted:
                        edit_errors = []
                        edit_mileage_value = ""
                        edit_mileage_str = edit_mileage.strip()
                        if not edit_place.strip():
                            edit_errors.append("Place is required.")
                        if not edit_desc.strip():
                            edit_errors.append("Description of Goods / Service is required.")
                        if not edit_mileage_str:
                            edit_errors.append("Mileage (KM) is required.")
                        elif edit_mileage_str.upper() == "NA":
                            edit_mileage_value = "NA"
                        else:
                            try:
                                as_float = float(edit_mileage_str)
                                if as_float < 0:
                                    edit_errors.append("Mileage (KM) must be a positive number or 'NA'.")
                                else:
                                    edit_mileage_value = int(as_float) if as_float == int(as_float) else as_float
                            except ValueError:
                                edit_errors.append("Mileage (KM) must be a number or 'NA'.")

                        if edit_errors:
                            for err in edit_errors:
                                st.error(f"❌ {err}")
                        else:
                            try:
                                ws = get_worksheet()
                                n_cols = len(COLUMN_ORDER)
                                current_row = (ws.row_values(edit_row_no) + [""] * n_cols)[:n_cols]
                                if current_row[RECORD_ID_COL] != edit_record_id:
                                    st.error("❌ This record changed in the sheet since it was loaded. Press Refresh and try again.")
                                else:
                                    updated = dict(zip(COLUMN_ORDER, current_row))
                                    updated.update({
                                        "Date": edit_date.isoformat(),
                                        "Mileage (KM)": edit_mileage_value,
                                        "Event Type": edit_event_type,
                                        "Place": edit_place.strip(),
                                        "Description of Goods / Service": edit_desc.strip(),
                                        "Cost": edit_cost,
                                        "Vehicle Part": edit_part,
                                        "Edited Date": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"),
                                        "Edited By": st.session_state["username"],
                                    })
                                    new_row = [str(updated.get(c, "")) for c in COLUMN_ORDER]
                                    ws.update(
                                        range_name=f"A{edit_row_no}",
                                        values=[new_row],
                                        value_input_option="USER_ENTERED",
                                    )
                                    _load_data_cached.clear()
                                    st.success(f"✅ Record {edit_record_id} updated.")
                                    time.sleep(1)
                                    st.rerun()
                            except Exception as e:
                                st.error(f"❌ Could not update the record.\n\n{e}")

# =========================================================================
# PHASE 2 — VIEW
# =========================================================================
elif phase == "View":
    st.markdown("#### 📊 View Vehicle History")

    df = load_data()

    if df.empty:
        st.info("No records yet. Add one from the Record Entering section.")
    else:
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            vn_options = sorted([v for v in df["Vehicle No"].unique().tolist() if v])
            vn_filter = st.multiselect("Filter by VN", vn_options)
        with c2:
            type_filter = st.multiselect("Filter by Event Type", EVENT_TYPES)
        with c3:
            place_options = sorted([p for p in df["Place"].unique().tolist() if p])
            place_filter = st.multiselect("Filter by Place", place_options)
        with c4:
            if type_filter:
                part_options_view = sorted({
                    p for et in type_filter for p in vehicle_part_options(et)
                })
            else:
                part_options_view = sorted([p for p in df["Vehicle Part"].unique().tolist() if p])
            part_filter = st.multiselect("Filter by Vehicle Part", part_options_view)

        search_text = st.text_input(
            "🔍 Search",
            placeholder="Search anything: record id, vehicle no, place, description, part, user, date...",
            key="view_search",
        )

        filtered = df.copy()
        if vn_filter:
            filtered = filtered[filtered["Vehicle No"].isin(vn_filter)]
        if type_filter:
            filtered = filtered[filtered["Event Type"].isin(type_filter)]
        if place_filter:
            filtered = filtered[filtered["Place"].isin(place_filter)]
        if part_filter:
            filtered = filtered[filtered["Vehicle Part"].isin(part_filter)]

        if search_text.strip():
            haystack = (
                filtered[VIEW_DISPLAY_COLUMNS]
                .astype(str)
                .agg(" ".join, axis=1)
                .str.lower()
            )
            search_mask = pd.Series(True, index=filtered.index)
            for term in search_text.strip().lower().split():
                search_mask &= haystack.str.contains(term, regex=False)
            filtered = filtered[search_mask]

        display_cols = list(VIEW_DISPLAY_COLUMNS)

        group_cols = ["Vehicle No", "Date", "Place"]
        table_df = filtered[display_cols].copy()
        cost_numeric = filtered["Cost"].apply(to_number)
        group_totals = cost_numeric.groupby(
            [filtered[c] for c in group_cols]
        ).transform("sum")
        is_last_in_group = ~filtered.duplicated(subset=group_cols, keep="last")
        table_df["Total Amount"] = ""
        table_df.loc[is_last_in_group, "Total Amount"] = group_totals[is_last_in_group].map(
            lambda x: f"{x:,.2f}"
        )

        st.dataframe(table_df, use_container_width=True, hide_index=True)

        total_amount = sum(to_number(c) for c in filtered["Cost"])
        st.markdown(
            f"<p style='text-align: right; font-weight: 700; font-size: 1.05rem;'>"
            f"Total Amount: {total_amount:,.2f}</p>",
            unsafe_allow_html=True,
        )

        # Time range for the download only (the table above is not affected).
        record_dates = pd.to_datetime(
            df["Date"].apply(lambda v: pd.to_datetime(v, errors="coerce")), errors="coerce"
        ).dropna()
        today = date.today()
        first_date = min(record_dates.min().date(), today) if not record_dates.empty else today

        st.markdown("##### 📅 Download Time Range")
        d1, d2 = st.columns(2)
        with d1:
            from_date = st.date_input(
                "From date", value=first_date,
                min_value=min(first_date, date(2000, 1, 1)), key="view_from_date",
            )
        with d2:
            to_date = st.date_input(
                "To date", value=today,
                min_value=min(first_date, date(2000, 1, 1)), key="view_to_date",
            )
        if from_date > to_date:
            st.error("'From date' cannot be after 'To date'.")

        filtered_dates = pd.to_datetime(
            filtered["Date"].apply(lambda v: pd.to_datetime(v, errors="coerce")), errors="coerce"
        ).dt.normalize()
        in_range = filtered_dates.between(pd.Timestamp(from_date), pd.Timestamp(to_date))
        export_rows = filtered[in_range]
        export_total = sum(to_number(c) for c in export_rows["Cost"])
        if from_date <= to_date:
            st.caption(f"{len(export_rows)} record(s) in the selected range.")

        vn_type_pairs = sorted({
            f"{vn} ({vt})" if vt else vn
            for vn, vt in zip(export_rows["Vehicle No"], export_rows["Vehicle Type"])
            if vn
        })
        event_part_pairs = sorted({
            f"{et} - {vp}" if vp else et
            for et, vp in zip(export_rows["Event Type"], export_rows["Vehicle Part"])
            if et
        })

        export_table_cols = [
            "Date", "Mileage (KM)", "Event Type", "Vehicle Part", "Place",
            "Description of Goods / Service", "Cost", "Total Amount",
        ]
        export_table_df = table_df.loc[in_range, export_table_cols]

        export_buffer = io.StringIO()
        csv_writer = csv.writer(export_buffer)
        csv_writer.writerow(["Vehicle History Monitoring System - KMN"])
        csv_writer.writerow(["; ".join(vn_type_pairs)])
        csv_writer.writerow(["; ".join(event_part_pairs)])
        csv_writer.writerow([])
        csv_writer.writerow(export_table_cols)
        for row in export_table_df.itertuples(index=False, name=None):
            csv_writer.writerow(row)
        csv_writer.writerow(["Total", "", "", "", "", "", f"{export_total:,.2f}", ""])

        st.download_button(
            "⬇️ Download filtered results as CSV",
            export_buffer.getvalue().encode("utf-8-sig"),
            file_name=f"vehicle_history_{from_date.isoformat()}_to_{to_date.isoformat()}.csv",
            mime="text/csv",
            disabled=from_date > to_date or export_rows.empty,
        )

# =========================================================================
# PHASE 3 — VEHICLE DETAILS
# =========================================================================
elif phase == "Vehicle Details":
    st.markdown("#### 🚙 Vehicle Details")

    try:
        all_details, detail_headers = load_vehicle_all_columns()
    except Exception as e:
        all_details, detail_headers = {}, []
        st.warning(
            f"⚠️ Could not read the full vehicle details from "
            f"**{_vehicle_worksheet_name()}**.\n\n{e}"
        )

    detail_options = sorted(all_details.keys())

    if not detail_options:
        st.info(
            f"No vehicles found in the **{_vehicle_worksheet_name()}** tab yet. "
            "Add vehicles there (with a 'Vehicle No' column) first."
        )
    else:
        selected_vno = st.selectbox("Vehicle No", detail_options, key="details_vehicle_no")
        info = all_details.get(selected_vno, {})

        # Preview card: Vehicle No, vehicle picture, rider picture and model,
        # taken from the Vehicle Image / Rider Image / Model columns of Sheet2.
        components.html(
            build_vehicle_card_html(
                selected_vno,
                image_src_from_cell(_field(info, _VEHICLE_IMAGE_COLUMN_NAMES)),
                image_src_from_cell(_field(info, _RIDER_IMAGE_COLUMN_NAMES)),
                _field(info, _MODEL_COLUMN_NAMES),
            ),
            height=350,
        )

        if not detail_headers:
            st.info("No additional columns found for this vehicle.")
        else:
            model_col = next(
                (h for h in detail_headers if h.strip().lower() in _3D_MODEL_COLUMN_NAMES),
                None,
            )
            # The picture columns are shown on the preview card, so their long
            # links are left out of the details table.
            picture_cols = set(_VEHICLE_IMAGE_COLUMN_NAMES) | set(_RIDER_IMAGE_COLUMN_NAMES)
            table_headers = [
                h for h in detail_headers
                if h != model_col and h.strip().lower() not in picture_cols
            ]

            if table_headers:
                # A compact static table (not the scrolling grid) so every field
                # is listed line by line, all visible at once.
                st.markdown(build_details_table_html(table_headers, info), unsafe_allow_html=True)

            if model_col:
                embed_src = extract_embed_src(info.get(model_col, ""))
                if embed_src:
                    st.markdown("**🧊 3D Model**")
                    components.iframe(embed_src, height=480, scrolling=True)
                elif info.get(model_col, "").strip():
                    st.caption(f"3D Model: {info.get(model_col, '')}")

        st.markdown("---")
        st.markdown(f"**📜 Service History — {selected_vno}**")

        history_df = load_data()
        vehicle_history = history_df[history_df["Vehicle No"] == selected_vno]

        if vehicle_history.empty:
            st.info("No service history recorded for this vehicle yet.")
        else:
            history_display_cols = [c for c in VIEW_DISPLAY_COLUMNS if c not in ("Vehicle No", "Record ID")]
            st.dataframe(vehicle_history[history_display_cols], use_container_width=True, hide_index=True)

            vehicle_total = sum(to_number(c) for c in vehicle_history["Cost"])
            st.markdown(
                f"<p style='text-align: right; font-weight: 700; font-size: 1.05rem;'>"
                f"Total Amount: {vehicle_total:,.2f}</p>",
                unsafe_allow_html=True,
            )

# =========================================================================
# PHASE 4 — ANALYTICS
# =========================================================================
elif phase == "Analytics":
    st.markdown("#### 📈 Analytics")

    analytics_df = load_data()

    if analytics_df.empty:
        st.info("No records yet. Add one from the Record Entering section.")
    else:
        a1, a2, a3, a4 = st.columns(4)
        with a1:
            an_vn_options = sorted([v for v in analytics_df["Vehicle No"].unique().tolist() if v])
            an_vn_filter = st.multiselect("Vehicle No", an_vn_options, key="analytics_vehicle_no")
        with a2:
            an_timeframe = st.selectbox("Time Frame", ["Monthly", "Yearly"], key="analytics_timeframe")
        with a3:
            an_event_filter = st.multiselect("Event Type", EVENT_TYPES, key="analytics_event_type")
        with a4:
            an_part_options = sorted([p for p in analytics_df["Vehicle Part"].unique().tolist() if p])
            an_part_filter = st.multiselect("Vehicle Part", an_part_options, key="analytics_vehicle_part")

        an_filtered = analytics_df.copy()
        if an_vn_filter:
            an_filtered = an_filtered[an_filtered["Vehicle No"].isin(an_vn_filter)]
        if an_event_filter:
            an_filtered = an_filtered[an_filtered["Event Type"].isin(an_event_filter)]
        if an_part_filter:
            an_filtered = an_filtered[an_filtered["Vehicle Part"].isin(an_part_filter)]

        if an_filtered.empty:
            st.info("No records match the selected filters.")
        else:
            an_dates = pd.to_datetime(an_filtered["Date"], errors="coerce")
            an_costs = an_filtered["Cost"].apply(to_number)
            valid_mask = an_dates.notna()
            an_dates = an_dates[valid_mask]
            an_costs = an_costs[valid_mask]

            if an_dates.empty:
                st.info("No records with a valid Date match the selected filters.")
            else:
                if an_timeframe == "Monthly":
                    period_labels = an_dates.dt.strftime("%Y-%m")
                else:
                    period_labels = an_dates.dt.strftime("%Y")

                summary = (
                    pd.DataFrame({"Period": period_labels.values, "Cost": an_costs.values})
                    .groupby("Period", as_index=False)["Cost"].sum()
                    .sort_values("Period")
                )

                axis_title = "Month" if an_timeframe == "Monthly" else "Year"
                base = alt.Chart(summary).encode(
                    x=alt.X("Period:N", title=axis_title, sort=None),
                    y=alt.Y("Cost:Q", title="Total Cost"),
                )
                line = base.mark_line(color="#e63946", strokeWidth=2)
                points = base.mark_point(color="#e63946", size=70, filled=True)
                labels = base.mark_text(
                    align="center", baseline="line-bottom", dy=-8, color="#333333"
                ).encode(text=alt.Text("Cost:Q", format=",.2f"))
                chart = (line + points + labels).properties(height=420)
                st.altair_chart(chart, use_container_width=True)

                summary_display = summary.rename(
                    columns={"Period": an_timeframe, "Cost": "Total Cost"}
                )
                summary_display["Total Cost"] = summary_display["Total Cost"].map(lambda x: f"{x:,.2f}")
                with st.expander("📄 Show data table", expanded=False):
                    st.dataframe(summary_display, use_container_width=True, hide_index=True)

# =========================================================================
# PHASES 5-10 — MILEAGE INSPECTION (Entering), SERVICE DETAILS, HALF SERVICE
# DETAILS, CHEMICAL ADDITIVE DETAILS, DIESEL SYSTEM TUNE - UP and BRAKE
# PISTON CLEANING (Mileage Lines + report each)
# =========================================================================
elif phase in (
    "Mileage Inspection", "Service Details", "Half Service Details",
    "Chemical Additive Details", "Diesel System Tune - Up", "Brake Piston Cleaning",
):
    st.markdown(f"#### 🛣️ {phase}")

    if phase == "Mileage Inspection":
        st.caption(
            "Entries are kept in their own "
            f"**{_mileage_log_worksheet_name()}** sheet, separate from the vehicle history records."
        )
        st.markdown("---")

    # Others (Fork Lift, Generator, ...) are available in Mileage Inspection
    # and Service Details only.
    vehicle_types_available = sorted({
        t for t in vehicle_map.values()
        if t and (not is_excluded_vehicle_type(t) or phase in ("Mileage Inspection", "Service Details"))
    })
    # Half service applies to Lorry and Car/Cab only; chemical additive
    # applies to Lorry and Car/Cab only; Diesel System Tune - Up applies to
    # Lorry only; Brake Piston Cleaning applies to Lorry and Car/Cab only.
    if phase == "Half Service Details":
        vehicle_types_available = [t for t in vehicle_types_available if HALF_SERVICE_KIND["applies"](t)]
    elif phase == "Chemical Additive Details":
        vehicle_types_available = [t for t in vehicle_types_available if ADDITIVE_KIND["applies"](t)]
    elif phase == "Diesel System Tune - Up":
        vehicle_types_available = [t for t in vehicle_types_available if DIESEL_KIND["applies"](t)]
    elif phase == "Brake Piston Cleaning":
        vehicle_types_available = [t for t in vehicle_types_available if BRAKE_KIND["applies"](t)]

    if not vehicle_map:
        st.info(
            f"No vehicles found in the **{_vehicle_worksheet_name()}** tab yet. "
            "Add vehicles there (with a 'Vehicle No' column) before recording mileage."
        )
    elif not vehicle_types_available:
        st.info(
            f"No Vehicle Type values found in the **{_vehicle_worksheet_name()}** tab. "
            "Fill the 'Vehicle Type' column for your vehicles first."
        )
    else:
        try:
            mileage_log_df = load_mileage_log(_sheet_id())
        except Exception as e:
            mileage_log_df = pd.DataFrame(columns=MILEAGE_LOG_COLUMNS)
            st.error(f"❌ Could not read the **{_mileage_log_worksheet_name()}** sheet.\n\n{e}")

        # ---------------------------------------------------------------
        # MILEAGE INSPECTION — ENTERING
        # ---------------------------------------------------------------
        if phase == "Mileage Inspection":
            # Selections live outside the form so Vehicle No's options
            # update live as soon as the Vehicle Type changes.
            ml_vehicle_type = st.selectbox("Vehicle Type *", vehicle_types_available, key="mil_vehicle_type")
            ml_vehicle_options = sorted(v for v, t in vehicle_map.items() if t == ml_vehicle_type)
            ml_vehicle_no = st.selectbox("Vehicle No *", ml_vehicle_options, key="mil_vehicle_no")
            # Half Serviced Mileage is only offered for Lorry and Car/Cab;
            # Additive Changed Mileage is only offered for Lorry and Car/Cab;
            # Diesel System Tune - Up Changed only for Lorry; Brake Piston
            # Cleaning Mileage only for Lorry and Car/Cab.
            ml_mileage_type_options = [
                m for m in MILEAGE_TYPES
                if (m != "Half Serviced Mileage" or HALF_SERVICE_KIND["applies"](ml_vehicle_type))
                and (m != "Additive Changed Mileage" or ADDITIVE_KIND["applies"](ml_vehicle_type))
                and (m != "Diesel System Tune - Up Changed" or DIESEL_KIND["applies"](ml_vehicle_type))
                and (m != "Brake Piston Cleaning Mileage" or BRAKE_KIND["applies"](ml_vehicle_type))
            ]
            # Others (Fork Lift, Generator, ...) record Hours, not Mileage, so
            # the labels change to "Type" and "Hours".
            ml_is_hours = is_hours_vehicle_type(ml_vehicle_type)
            if ml_is_hours:
                ml_mileage_type = st.selectbox(
                    "Type *", ml_mileage_type_options, key="mil_mileage_type",
                    format_func=lambda m: {"Weekly Mileage": "Weekly Hours", "Serviced Mileage": "Serviced Hours"}.get(m, m),
                )
            else:
                ml_mileage_type = st.selectbox("Mileage Type *", ml_mileage_type_options, key="mil_mileage_type")
            # Oil Type only applies to a service, so it appears when
            # Serviced Mileage is selected (outside the form so it shows live).
            # It is not shown for Weekly Mileage or Additive Changed Mileage.
            # Lorry and Car/Cab: free-text and optional (their next service
            # interval is fixed and doesn't depend on the oil). Other types
            # (bikes): a required selection, as the oil decides the interval.
            ml_oil_type = ""
            if ml_mileage_type == "Serviced Mileage" and not ml_is_hours:
                if is_fixed_interval_type(ml_vehicle_type):
                    ml_oil_type = st.text_input(
                        "Oil Type (optional)",
                        key="mil_oil_type_text",
                        placeholder="Type the oil used (optional)",
                    ).strip()
                else:
                    ml_oil_type = st.selectbox("Oil Type *", OIL_TYPES, key="mil_oil_type")

            with st.form("mileage_entry_form", clear_on_submit=True):
                f1, f2 = st.columns(2)
                with f1:
                    ml_date = st.date_input("Date *", value=date.today(), key="mil_date")
                with f2:
                    ml_label = "Hours" if ml_is_hours else "Mileage (KM)"
                    ml_mileage = st.text_input(
                        f"{ml_label} *", key="mil_mileage",
                        placeholder="e.g. 1250" if ml_is_hours else "e.g. 12600",
                    )

                ml_submitted = st.form_submit_button("💾 Save", type="primary", use_container_width=True)
                if ml_submitted:
                    ml_errors = []
                    ml_value = ""
                    ml_str = ml_mileage.strip()
                    if not ml_vehicle_no:
                        ml_errors.append("Vehicle No is required.")
                    if not ml_str:
                        ml_errors.append(f"{ml_label} is required.")
                    else:
                        try:
                            as_float = float(ml_str)
                            if as_float < 0:
                                ml_errors.append(f"{ml_label} must be a positive number.")
                            else:
                                ml_value = int(as_float) if as_float == int(as_float) else as_float
                        except ValueError:
                            ml_errors.append(f"{ml_label} must be a number.")

                    if ml_errors:
                        for err in ml_errors:
                            st.error(f"❌ {err}")
                    else:
                        append_mileage_record({
                            "Timestamp": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S.%f"),
                            "Vehicle No": ml_vehicle_no,
                            "Vehicle Type": ml_vehicle_type,
                            "Mileage Type": ml_mileage_type,
                            "Date": ml_date.isoformat(),
                            "Mileage (KM)": ml_value,
                            "User": st.session_state["username"],
                            "Oil Type": ml_oil_type,
                        })
                        st.success(f"✅ Saved {ml_mileage_type} for {ml_vehicle_no}.")
                        time.sleep(1)
                        st.rerun()

            # All entries for the selected vehicle, shown below the form.
            st.markdown(f"**📜 Mileage Entries — {ml_vehicle_no}**")
            vehicle_entries = mileage_log_df[mileage_log_df["Vehicle No"] == ml_vehicle_no] \
                if not mileage_log_df.empty else mileage_log_df
            if vehicle_entries.empty:
                st.info("No mileage entries recorded for this vehicle yet.")
            else:
                entries_view = (
                    vehicle_entries.sort_values(["Date", "Timestamp"], ascending=[False, False])
                    [["Vehicle No", "Mileage Type", "Date", "Mileage (KM)"]]
                    .rename(columns={"Mileage (KM)": "Hours" if ml_is_hours else "Mileage"})
                )
                if ml_is_hours:
                    entries_view = entries_view.rename(columns={"Mileage Type": "Type"})
                    entries_view["Type"] = entries_view["Type"].replace(
                        {"Weekly Mileage": "Weekly Hours", "Serviced Mileage": "Serviced Hours"}
                    )
                st.dataframe(entries_view, use_container_width=True, hide_index=True)

            # Mileage line for the selected vehicle: every Weekly Mileage and
            # Serviced Mileage entry on one line, in date order (oldest first).
            st.markdown(f"**📍 Mileage Line — {ml_vehicle_no}**")
            timeline_html = build_mileage_timeline_html(mileage_log_df, ml_vehicle_no)
            if not timeline_html:
                st.info("No Weekly or Serviced mileage entries recorded for this vehicle yet.")
            else:
                components.html(timeline_html, height=150, scrolling=False)
                st.caption(
                    "Shows every Weekly Mileage (white) and Serviced Mileage (orange) entry in date order, "
                    "oldest on the left. The red figure between two boxes is the KM run between those entries."
                )

        # ---------------------------------------------------------------
        # SERVICE DETAILS / HALF SERVICE DETAILS / CHEMICAL ADDITIVE DETAILS
        # / DIESEL SYSTEM TUNE - UP / BRAKE PISTON CLEANING
        # ---------------------------------------------------------------
        else:
            kind = {
                "Service Details": SERVICE_KIND,
                "Half Service Details": HALF_SERVICE_KIND,
                "Chemical Additive Details": ADDITIVE_KIND,
                "Diesel System Tune - Up": DIESEL_KIND,
                "Brake Piston Cleaning": BRAKE_KIND,
            }[phase]
            sub_options = ["📍 Mileage Lines", f"📑 {kind['report_title']}"]
            detail_subphase = st.radio(
                "Detail phase",
                sub_options,
                horizontal=True,
                label_visibility="collapsed",
                key=f"detail_subphase_{kind['key']}",
            )
            st.markdown("---")

            # -----------------------------------------------------------
            # MILEAGE LINES
            # -----------------------------------------------------------
            if detail_subphase == sub_options[0]:
                lines_vehicle_type = st.selectbox(
                    "Vehicle Type", vehicle_types_available, key=f"mil_lines_vehicle_type_{kind['key']}"
                )
                # Sold vehicles (HIDDEN_FROM_REPORTS_VEHICLES) are not listed.
                lines_vehicles = sorted(
                    v for v, t in vehicle_map.items()
                    if t == lines_vehicle_type and not is_hidden_from_reports(v)
                )

                if not lines_vehicles:
                    st.info("No vehicles found for this Vehicle Type.")
                else:
                    lines_html = build_mileage_lines_html(
                        mileage_log_df, lines_vehicles, red_below_km=501, kind=kind
                    )
                    components.html(
                        lines_html,
                        height=min(len(lines_vehicles) * 114 + 20, 900),
                        scrolling=True,
                    )
                    if kind is SERVICE_KIND:
                        st.caption(
                            "Shows each vehicle's latest Serviced Mileage (orange) and latest "
                            "Weekly Mileage (white) with their dates. Next Service is the last serviced "
                            "mileage + 6000 km for Car/Cab, + 5000 km for Lorry LB 8797 and 227 - 4969 "
                            "(+ 6000 km for all other Lorries), and for bikes "
                            "+ 5000 km (Castrol) or + 2500 km (Bajaj Genuine). "
                            "A red Next Service box means 500 km or fewer are left."
                        )
                        if is_hours_vehicle_type(lines_vehicle_type):
                            st.caption(
                                "Others (Fork Lift, Generator, ...) show their latest Serviced Hours and Weekly Hours "
                                "with the hours run in between. No next service is calculated for them."
                            )
                    elif kind is HALF_SERVICE_KIND:
                        st.caption(
                            "Shows each vehicle's latest Half Serviced Mileage (orange) and latest "
                            "Weekly Mileage (white) with their dates. Next Half Service is the last half serviced "
                            "mileage + half of the normal service interval: + 3000 km for Car/Cab, "
                            "+ 2500 km for Lorry LB 8797 and 227 - 4969 (+ 3000 km for all other Lorries). "
                            "A red Next Half Service box means 500 km or fewer are left."
                        )
                    else:
                        st.caption(
                            f"Shows each vehicle's latest {kind['mileage_type']} (orange) and latest "
                            f"Weekly Mileage (white) with their dates. {kind['next_caption']} is the last "
                            f"{kind['mileage_type'].lower()} mileage + {kind['interval_km']} km. "
                            f"A red {kind['next_caption']} box means 500 km or fewer are left."
                        )
                        if kind.get("interval_months"):
                            st.caption(
                                f"{kind['next_caption']} is due after {kind['interval_km']} km or "
                                f"{kind['interval_months']} months from the last one, whichever comes first. "
                                f"The date shown under the box is the {kind['interval_months']}-month date; the box also "
                                f"turns red when that date is within {BRAKE_DUE_WARN_DAYS} days or has passed."
                            )

            # -----------------------------------------------------------
            # SERVICED REPORT / HALF SERVICE REPORT / CHEMICAL ADDITIVE REPORT / DIESEL REPORT /
            # BRAKE PISTON CLEANING REPORT
            # -----------------------------------------------------------
            else:
                report_type_options = sorted(
                    {
                        t for t in vehicle_map.values()
                        if t and (not is_excluded_vehicle_type(t) or kind is SERVICE_KIND)
                        and kind["applies"](t)
                    },
                    key=lambda t: (vehicle_type_group_rank(t), t),
                )
                report_type_filter = st.multiselect(
                    "Filter by Vehicle Type (leave empty for all)",
                    report_type_options,
                    key=f"report_types_{kind['key']}",
                )

                report_rows = build_serviced_report_rows(mileage_log_df, report_type_filter, kind)

                if not report_rows:
                    st.info("No vehicles match the selected Vehicle Type.")
                else:
                    # Same line layout as the Mileage Lines, one block per vehicle
                    # type group (Bike, Lorry, Car/Cab). Each block is ordered by
                    # KM left to the next one, smallest first.
                    report_group_names = {0: "Bike", 1: "Lorry", 2: "Car/Cab", 3: "No Vehicle Type", 4: "Others"}
                    for report_rank in sorted({vehicle_type_group_rank(r["Vehicle Type"]) for r in report_rows}):
                        group_vehicles = [
                            r["Vehicle No"] for r in report_rows
                            if vehicle_type_group_rank(r["Vehicle Type"]) == report_rank
                        ]
                        st.markdown(f"##### {report_group_names[report_rank]}")
                        components.html(
                            build_mileage_lines_html(mileage_log_df, group_vehicles, red_below_km=501, kind=kind),
                            height=min(len(group_vehicles) * 114 + 20, 900),
                            scrolling=True,
                        )
                    if kind is SERVICE_KIND:
                        st.caption(
                            "Shows each vehicle's latest Serviced Mileage (orange) and latest "
                            "Weekly Mileage (white) with their dates, and the Next Service mileage (blue). "
                            "The red figures are the KM run since the last service and the KM left until the next "
                            "service (zero or negative means due or overdue). Grouped Bike, Lorry, then Car/Cab, "
                            "with the fewest KM left first within each group. A red Next Service box means "
                            "500 km or fewer are left."
                        )
                    else:
                        st.caption(
                            f"Shows each vehicle's latest {kind['mileage_type']} (orange) and latest "
                            f"Weekly Mileage (white) with their dates, and the {kind['next_caption']} mileage (blue). "
                            f"The red figures are the KM run since the {kind['last_caption'].lower()} and the KM left until the "
                            "next one (zero or negative means due or overdue). Grouped Bike, Lorry, then Car/Cab, "
                            f"with the fewest KM left first within each group. A red {kind['next_caption']} box means "
                            "500 km or fewer are left."
                        )
                        if kind.get("interval_months"):
                            st.caption(
                                f"{kind['next_caption']} is due after {kind['interval_km']} km or "
                                f"{kind['interval_months']} months from the last one, whichever comes first. "
                                f"The date shown under the box is the {kind['interval_months']}-month date; the box also "
                                f"turns red when that date is within {BRAKE_DUE_WARN_DAYS} days or has passed."
                            )

                    if _REPORTLAB_AVAILABLE:
                        pdf_prefix = {
                            "service": "serviced_report",
                            "half_service": "half_service_report",
                            "additive": "chemical_additive_report",
                            "diesel": "diesel_system_tune_up_report",
                            "brake": "brake_piston_cleaning_report",
                        }[kind["key"]]
                        st.download_button(
                            f"⬇️ Download {kind['report_title']} as PDF",
                            build_serviced_report_pdf(report_rows, mileage_log_df, kind),
                            file_name=f"{pdf_prefix}_{date.today().isoformat()}.pdf",
                            mime="application/pdf",
                            key=f"download_pdf_{kind['key']}",
                        )
                    else:
                        st.warning(
                            "PDF export needs the **reportlab** package. Add `reportlab` to your "
                            "requirements.txt and redeploy, then the download button will appear here."
                        )

st.markdown("---")
st.markdown(
    "<p style='text-align: center; color: gray;'>Vehicle History Monitoring System</p>",
    unsafe_allow_html=True,
)
