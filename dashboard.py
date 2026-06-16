"""
B&B Concrete - Payroll Time Card Dashboard (OFFLINE)
=====================================================

Drop every weekly time-card CSV/XLSX into the "payroll csv" folder.
Double-click  run_dashboard.bat  to launch.

Reference data (auto-loaded from app folder):
  - CB.xlsx        -> sheet "CC": Project Code + Cost Code -> Description
  - Projects.xlsx  -> Project Code -> Project Name
  - Employees.xlsx -> Crew ID -> Employee Name

Handles two CSV header formats automatically:
  Format A: Crew ID, Date, Time Card Project, Hours, Earn Code, Shift Code, Union Code, Budget Code
  Format B: Emp No,  Date, Job Code,          Hours, Earn Code, Shift Code, TC,         cc

Filters (Excel pivot style):
  - Empty = show ALL
  - Project filter shows "code (Project Name)"
  - Crew filter shows "crew id (Employee Name)"
  - Cost Code filter shows "code (Description)"

Reports tab provides CSV + PDF exports for:
  - Summary by Crew
  - Summary by Project
  - Summary by Project + Cost Code + Description
"""

import os
import glob
import io
import re
from datetime import datetime, timedelta

import pandas as pd
import plotly.express as px
import streamlit as st


# =============================================================================
# Natural sort helper (used for multi-key Project / Cost Code sorting)
# =============================================================================
def _natural_key(value):
    """Return a sort key that handles mixed alpha-numeric strings the way
    a human reads them: "2" < "10" < "24021"; "0020001FLD" < "0020003FLD".

    Plain lexicographic sort would order "10" before "2"; this splits the
    string into runs of digits and non-digits and sorts digit runs as
    integers so 2 < 10 numerically.

    Returns a tuple of (kind, value) pairs where kind 0 = digit run (int),
    kind 1 = text run (str). Mixing the kind tag keeps comparisons type-safe.
    """
    s = "" if value is None or pd.isna(value) else str(value)
    # Special-case the pinned grand-total row so it always sorts last.
    if s.strip().upper() == "TOTAL":
        return ((9, "~~~TOTAL~~~"),)
    parts = re.split(r"(\d+)", s)
    out = []
    for p in parts:
        if p == "":
            continue
        if p.isdigit():
            out.append((0, int(p)))
        else:
            out.append((1, p.lower()))
    return tuple(out) if out else ((1, ""),)


def _multikey_sort(df: pd.DataFrame, by: list, ascending=True) -> pd.DataFrame:
    """Sort df by the given list of columns, ascending, using natural
    sort. Works for any column type (numeric or string)."""
    if df.empty or not by:
        return df
    asc_list = ascending if isinstance(ascending, (list, tuple)) else [ascending] * len(by)
    return df.sort_values(
        by=by, ascending=asc_list,
        key=lambda col: col.map(_natural_key),
        kind="mergesort",  # stable
    )

# =============================================================================
# Config
# =============================================================================
APP_DIR = os.path.dirname(os.path.abspath(__file__))
PAYROLL_DIR = os.path.join(APP_DIR, "payroll csv")
os.makedirs(PAYROLL_DIR, exist_ok=True)

CB_XLSX        = os.path.join(APP_DIR, "CB.xlsx")
PROJECTS_XLSX  = os.path.join(APP_DIR, "Projects.xlsx")
EMPLOYEES_XLSX = os.path.join(APP_DIR, "Employees.xlsx")
CC_TYPE_XLSX   = os.path.join(APP_DIR, "CC Type.xlsx")

# Cost Code Type categories - display order (matches CC Type.xlsx columns,
# with Misc pushed to the end so it's always the fallback bucket).
CC_TYPE_CATEGORIES = [
    "Project Management", "Field Management",
    "Delay", "Punchlist", "Field Hrs", "Misc",
]

COL_ALIASES = {
    "Emp No":   "Crew ID",
    "Job Code": "Time Card Project",
    "TC":       "Union Code",
    "cc":       "Budget Code",
}

STRING_COLS = [
    "Crew ID", "Union Code", "Earn Code",
    "Time Card Project", "Shift Code", "Budget Code",
]

EARN_CODES = ["REG", "OT", "PRO", "VAC"]

# B&B brand palette
C_NAVY      = "#0F172A"
C_NAVY_MID  = "#1E3A5F"
C_NAVY_SOFT = "#334155"
C_RED       = "#EF4444"
C_BODY      = "#475569"
C_MUTED     = "#94A3B8"
C_DIVIDER   = "#E2E8F0"
C_OFFWHITE  = "#F1F5F9"
C_GREEN     = "#10B981"
C_AMBER     = "#F59E0B"
C_BLUE      = "#3B82F6"
C_PURPLE    = "#8B5CF6"

BLANK_LABEL = "(Blank)"

EARN_COLORS = {"REG": C_NAVY, "OT": C_AMBER, "PRO": C_PURPLE, "VAC": C_BLUE, "N/A": C_MUTED}

# Filter columns use DISPLAY versions so users see friendly names.
# "Month (W/E)" is bucketed by the W/E (Saturday) of each row's payroll
# week, so a Sun-Sat week whose Saturday lands in May counts as May even
# if some punches were in late April.
FILTER_COLS = [
    ("Month (W/E)",        "Month (by W/E date)"),
    ("Project Display",    "Project"),
    ("Crew Display",       "Crew ID"),
    ("Earn Code",          "Earn Code"),
    ("Cost Code Display",  "Cost Code"),
    ("Union Code",         "Union Code"),
]

st.set_page_config(
    page_title="B&B Concrete - Payroll Dashboard",
    page_icon="bldg",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={},
)

# =============================================================================
# Theme (Day / Night) - WCAG AA compliant (4.5:1 min for normal text)
# =============================================================================
if "theme_mode" not in st.session_state:
    st.session_state["theme_mode"] = "Day"

# Day mode: white surfaces, dark text (navy on white = 16:1)
# Night mode: deep-navy surfaces, off-white text (#F1F5F9 on #0B1220 = 15:1)
THEMES = {
    "Day": {
        "bg":          "#FFFFFF",
        "surface":     "#FFFFFF",
        "surface_alt": "#F1F5F9",
        "text":        "#0F172A",   # 16:1 on white
        "text_soft":   "#334155",   # 10:1 on white
        "text_muted":  "#64748B",   # 4.6:1 on white (AA pass)
        "border":      "#E2E8F0",
        "sidebar_bg1": "#0F172A",
        "sidebar_bg2": "#1E3A5F",
        "sidebar_surface": "#334155",
        "sidebar_text":    "#FFFFFF",   # 18:1 on sidebar
        "sidebar_muted":   "#CBD5E1",   # 7:1 on sidebar
        "accent":      "#EF4444",
        "accent_hover":"#DC2626",
        "kpi_reg":     C_NAVY,
        "kpi_ot":      "#B45309",   # darker amber for AA on white
        "kpi_pro":     "#6D28D9",   # darker purple for AA on white
        "kpi_vac":     "#1D4ED8",   # darker blue for AA on white
        "kpi_total":   "#047857",   # darker green for AA on white
        "grid":        "#E2E8F0",
        "banner_bg1":  "#0F172A",
        "banner_bg2":  "#1E3A5F",
    },
    "Night": {
        "bg":          "#0B1220",
        "surface":     "#111827",
        "surface_alt": "#1F2937",
        "text":        "#F1F5F9",   # 15:1 on #0B1220
        "text_soft":   "#E2E8F0",   # 13:1
        "text_muted":  "#94A3B8",   # 7:1 on #0B1220 (AA pass)
        "border":      "#334155",
        "sidebar_bg1": "#050814",
        "sidebar_bg2": "#0F172A",
        "sidebar_surface": "#1E293B",
        "sidebar_text":    "#F1F5F9",
        "sidebar_muted":   "#CBD5E1",
        "accent":      "#F87171",   # lighter red for contrast on dark
        "accent_hover":"#EF4444",
        "kpi_reg":     "#93C5FD",   # light blue-ish, AA on dark
        "kpi_ot":      "#FBBF24",   # brighter amber
        "kpi_pro":     "#C4B5FD",   # brighter purple
        "kpi_vac":     "#60A5FA",   # brighter blue
        "kpi_total":   "#34D399",   # brighter green
        "grid":        "#334155",
        "banner_bg1":  "#050814",
        "banner_bg2":  "#0F172A",
    },
}

T = THEMES[st.session_state["theme_mode"]]
IS_NIGHT = st.session_state["theme_mode"] == "Night"

# =============================================================================
# CSS
# =============================================================================
BNB_CSS = f"""
<style>
  html, body, [class*="css"] {{
      font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif;
  }}
  html, body, .stApp, [data-testid="stAppViewContainer"] {{
      background-color: {T['bg']} !important;
      color: {T['text']} !important;
  }}
  .block-container {{ padding-top: 1rem; padding-bottom: 2rem; }}
  #MainMenu, footer {{ visibility: hidden; }}

  /* Keep the Streamlit header visible (it holds the sidebar expand arrow
     when the sidebar is collapsed) but style it to match the theme. */
  header[data-testid="stHeader"] {{
      background: {T['bg']} !important;
      height: 2.75rem;
  }}
  /* Sidebar collapse / expand control - force high-contrast accent color */
  [data-testid="stSidebarCollapseButton"],
  [data-testid="stSidebarCollapsedControl"],
  [data-testid="collapsedControl"],
  header[data-testid="stHeader"] button[kind="header"] {{
      color: {T['accent']} !important;
      opacity: 1 !important;
      visibility: visible !important;
      background: transparent !important;
  }}
  [data-testid="stSidebarCollapseButton"] svg,
  [data-testid="stSidebarCollapsedControl"] svg,
  [data-testid="collapsedControl"] svg,
  header[data-testid="stHeader"] button[kind="header"] svg {{
      fill: {T['accent']} !important;
      color: {T['accent']} !important;
      stroke: {T['accent']} !important;
  }}
  [data-testid="stSidebarCollapseButton"]:hover,
  [data-testid="stSidebarCollapsedControl"]:hover {{
      background: {T['surface_alt']} !important;
  }}

  /* default text color everywhere in main body */
  .stApp p, .stApp li, .stApp span, .stApp div, .stApp label,
  .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6 {{
      color: {T['text']};
  }}
  .stMarkdown, .stMarkdown p, .stMarkdown li {{ color: {T['text']}; }}
  .stCaption, .stApp small {{ color: {T['text_muted']} !important; }}

  /* dataframe */
  [data-testid="stDataFrame"] {{
      background: {T['surface']} !important;
  }}
  [data-testid="stDataFrame"] * {{
      color: {T['text']} !important;
  }}

  /* Dataframe toolbar (search, download CSV, fullscreen, hide columns, etc.)
     Make buttons & icons clearly visible in BOTH Day and Night modes. */
  [data-testid="stElementToolbar"],
  [data-testid="stElementToolbarButton"],
  [data-testid="stDataFrameToolbar"] {{
      background: {T['surface_alt']} !important;
      border: 1px solid {T['border']} !important;
      border-radius: 6px !important;
      opacity: 1 !important;
  }}
  [data-testid="stElementToolbar"] button,
  [data-testid="stDataFrameToolbar"] button {{
      color: {T['text']} !important;
      background: transparent !important;
      border: none !important;
  }}
  [data-testid="stElementToolbar"] button:hover,
  [data-testid="stDataFrameToolbar"] button:hover {{
      background: {T['border']} !important;
      color: {T['accent']} !important;
  }}
  [data-testid="stElementToolbar"] svg,
  [data-testid="stDataFrameToolbar"] svg,
  [data-testid="stElementToolbar"] button svg,
  [data-testid="stDataFrameToolbar"] button svg {{
      fill: {T['text']} !important;
      color: {T['text']} !important;
      stroke: {T['text']} !important;
      opacity: 1 !important;
  }}
  [data-testid="stElementToolbar"] button:hover svg,
  [data-testid="stDataFrameToolbar"] button:hover svg {{
      fill: {T['accent']} !important;
      color: {T['accent']} !important;
      stroke: {T['accent']} !important;
  }}
  /* Search input inside toolbar */
  [data-testid="stElementToolbar"] input,
  [data-testid="stDataFrameToolbar"] input {{
      color: {T['text']} !important;
      background: {T['surface']} !important;
      border: 1px solid {T['border']} !important;
  }}
  [data-testid="stElementToolbar"] input::placeholder,
  [data-testid="stDataFrameToolbar"] input::placeholder {{
      color: {T['text_muted']} !important;
  }}
  /* Tooltip popovers from the toolbar */
  [data-baseweb="tooltip"] {{
      background: {T['surface_alt']} !important;
      color: {T['text']} !important;
      border: 1px solid {T['border']} !important;
  }}

  /* tabs */
  .stTabs [data-baseweb="tab-list"] {{
      background: {T['surface']};
      border-bottom: 1px solid {T['border']};
  }}
  .stTabs [data-baseweb="tab"] {{
      color: {T['text_soft']} !important;
  }}
  .stTabs [aria-selected="true"] {{
      color: {T['accent']} !important;
      font-weight: 700;
  }}

  /* radio (main body) */
  .stApp .stRadio label, .stApp .stRadio label span {{
      color: {T['text']} !important;
  }}

  /* sidebar */
  section[data-testid="stSidebar"] {{
      background: linear-gradient(180deg, {T['sidebar_bg1']} 0%, {T['sidebar_bg2']} 100%) !important;
  }}
  section[data-testid="stSidebar"],
  section[data-testid="stSidebar"] * {{
      color: {T['sidebar_text']} !important;
  }}
  section[data-testid="stSidebar"] h2 {{
      color: {T['sidebar_text']} !important;
      font-size: 20px !important;
      border-bottom: 2px solid {T['accent']};
      padding-bottom: 6px;
  }}
  section[data-testid="stSidebar"] .stCaption,
  section[data-testid="stSidebar"] small {{
      color: {T['sidebar_muted']} !important;
  }}
  section[data-testid="stSidebar"] hr {{
      border-color: {T['sidebar_surface']} !important;
  }}
  section[data-testid="stSidebar"] .stRadio label {{
      color: {T['sidebar_text']} !important;
      font-weight: 500;
  }}
  section[data-testid="stSidebar"] .stRadio label span {{
      color: {T['sidebar_text']} !important;
  }}
  section[data-testid="stSidebar"] [data-baseweb="select"] {{
      background-color: {T['sidebar_surface']} !important;
      border-color: {T['sidebar_surface']} !important;
      border-radius: 6px;
  }}
  /* Streamlit's light base theme fills these widgets with a near-white
     background. The visible value box is a DEEPLY nested container, so we
     must force the dark surface on EVERY descendant div + the inner <input>
     (not just one or two levels) and set all text to the light sidebar
     color. Tags keep their own accent-red rule below (higher specificity),
     so selected multiselect chips stay red with white text. */
  section[data-testid="stSidebar"] [data-baseweb="select"] div,
  section[data-testid="stSidebar"] [data-baseweb="select"] input {{
      background-color: {T['sidebar_surface']} !important;
  }}
  section[data-testid="stSidebar"] [data-baseweb="select"] *:not([data-baseweb="tag"]):not([data-baseweb="tag"] *) {{
      color: {T['sidebar_text']} !important;
      -webkit-text-fill-color: {T['sidebar_text']} !important;
  }}
  section[data-testid="stSidebar"] [data-baseweb="input"] {{
      background-color: {T['sidebar_surface']} !important;
      color: {T['sidebar_text']} !important;
  }}
  section[data-testid="stSidebar"] [data-baseweb="tag"] {{
      background-color: {T['accent']} !important;
      color: #FFFFFF !important;
      border: none !important;
  }}
  section[data-testid="stSidebar"] [data-baseweb="tag"] span {{
      color: #FFFFFF !important;
  }}
  [data-baseweb="popover"],
  [data-baseweb="menu"] {{
      background-color: {T['sidebar_bg1']} !important;
      border: 1px solid {T['sidebar_surface']} !important;
  }}
  [data-baseweb="menu"] li {{
      background-color: {T['sidebar_bg1']} !important;
      color: {T['sidebar_text']} !important;
  }}
  [data-baseweb="menu"] li:hover {{
      background-color: {T['sidebar_bg2']} !important;
  }}
  [data-baseweb="menu"] [role="option"] {{
      color: {T['sidebar_text']} !important;
  }}
  section[data-testid="stSidebar"] .stSelectbox [data-baseweb="select"] {{
      background-color: {T['sidebar_surface']} !important;
  }}
  section[data-testid="stSidebar"] .stDateInput input {{
      background-color: {T['sidebar_surface']} !important;
      color: {T['sidebar_text']} !important;
      border-color: {T['sidebar_surface']} !important;
  }}
  section[data-testid="stSidebar"] .stButton > button {{
      background-color: {T['accent']} !important;
      color: #FFFFFF !important;
      border: none !important;
      font-weight: 700;
  }}
  section[data-testid="stSidebar"] .stButton > button:hover {{
      background-color: {T['accent_hover']} !important;
  }}
  section[data-testid="stSidebar"] label {{
      color: {T['sidebar_text']} !important;
      font-weight: 600 !important;
      font-size: 13px !important;
  }}

  /* download buttons in main body */
  .stApp .stDownloadButton > button,
  .stApp .stButton > button {{
      background-color: {T['accent']} !important;
      color: #FFFFFF !important;
      border: none !important;
      font-weight: 700;
  }}
  .stApp .stDownloadButton > button:hover,
  .stApp .stButton > button:hover {{
      background-color: {T['accent_hover']} !important;
  }}

  /* expander */
  .stApp [data-testid="stExpander"] {{
      background: {T['surface']};
      border: 1px solid {T['border']};
      border-radius: 8px;
  }}
  .stApp [data-testid="stExpander"] * {{ color: {T['text']}; }}
  .stApp [data-testid="stExpander"] summary {{ color: {T['text']} !important; }}

  /* alerts */
  .stApp [data-testid="stAlert"] {{ color: {T['text']}; }}

  .bnb-banner {{
      position: relative;
      background: linear-gradient(90deg, {T['banner_bg1']} 0%, {T['banner_bg2']} 100%);
      color: #FFFFFF; padding: 22px 28px; border-radius: 12px;
      overflow: hidden; margin-bottom: 18px;
      box-shadow: 0 2px 10px rgba(0,0,0,0.22);
  }}
  .bnb-banner::before {{
      content: ""; position: absolute;
      top: 0; right: -40px; bottom: 0; width: 170px;
      background: {T['accent']}; transform: skewX(-18deg); opacity: 0.92;
  }}
  /* Force white text on banner with maximum specificity so it always wins
     against the global .stApp h1 rule above. */
  .stApp .bnb-banner,
  .stApp .bnb-banner *,
  .stApp .bnb-banner h1,
  .stApp .bnb-banner p,
  .stApp .bnb-banner .tag,
  .stApp .bnb-banner code {{
      color: #FFFFFF !important;
  }}
  .stApp .bnb-banner h1 {{
      margin: 0 !important;
      font-size: 28px !important;
      font-weight: 800 !important;
      font-family: "Georgia", "Merriweather", serif !important;
      position: relative; z-index: 1;
      color: #FFFFFF !important;
      text-shadow: 0 1px 2px rgba(0,0,0,0.25);
  }}
  .stApp .bnb-banner p {{
      margin: 6px 0 0 0 !important;
      font-size: 13.5px !important;
      opacity: 0.95;
      position: relative; z-index: 1;
      color: #FFFFFF !important;
  }}
  .stApp .bnb-banner .tag {{
      display: inline-block;
      padding: 2px 10px; border-radius: 4px;
      background: rgba(255,255,255,0.20) !important;
      font-size: 11px; font-weight: 700;
      letter-spacing: 1px; margin-bottom: 8px;
      position: relative; z-index: 1;
      color: #FFFFFF !important;
  }}
  .stApp .bnb-banner code {{
      background: rgba(255,255,255,0.22) !important;
      color: #FFFFFF !important;
      padding: 1px 6px;
      border-radius: 4px;
      font-family: "Consolas", "Monaco", monospace;
      font-size: 12.5px;
  }}

  .kpi {{
      background: {T['surface']}; border: 1px solid {T['border']};
      border-left: 5px solid {T['kpi_reg']}; border-radius: 10px;
      padding: 16px 20px 14px 20px; box-shadow: 0 1px 3px rgba(0,0,0,0.06);
      height: 100%;
  }}
  .kpi .lbl {{ font-size: 11px; font-weight: 800; color: {T['text_muted']}; letter-spacing: 1.2px; text-transform: uppercase; }}
  .kpi .val {{ font-size: 28px; font-weight: 800; margin-top: 4px; color: {T['text']}; }}
  .kpi .sub {{ font-size: 11.5px; color: {T['text_muted']}; margin-top: 2px; }}
  .kpi-reg   {{ border-left-color: {T['kpi_reg']};   }} .kpi-reg   .val {{ color: {T['kpi_reg']};   }}
  .kpi-ot    {{ border-left-color: {T['kpi_ot']};    }} .kpi-ot    .val {{ color: {T['kpi_ot']};    }}
  .kpi-pro   {{ border-left-color: {T['kpi_pro']};   }} .kpi-pro   .val {{ color: {T['kpi_pro']};   }}
  .kpi-vac   {{ border-left-color: {T['kpi_vac']};   }} .kpi-vac   .val {{ color: {T['kpi_vac']};   }}
  .kpi-total {{ border-left-color: {T['kpi_total']}; }} .kpi-total .val {{ color: {T['kpi_total']}; }}

  .range-pill {{
      display: inline-block; padding: 4px 12px; border-radius: 999px;
      background: {T['surface_alt']}; color: {T['text']};
      font-size: 12.5px; font-weight: 700; margin-bottom: 6px;
      border: 1px solid {T['border']};
  }}
  .totals-bar {{
      background: {T['surface_alt']}; border: 1px solid {T['border']};
      border-radius: 8px; padding: 10px 16px; margin-bottom: 10px;
      font-size: 13px; color: {T['text']}; font-weight: 600;
  }}
  .totals-bar strong {{ color: {T['text']}; }}
  .filter-hint {{
      background: {T['sidebar_surface']}; color: {T['sidebar_muted']};
      padding: 8px 12px; border-radius: 6px; font-size: 11.5px;
      margin-bottom: 12px; line-height: 1.5;
  }}
</style>
"""
st.markdown(BNB_CSS, unsafe_allow_html=True)


# =============================================================================
# Helpers
# =============================================================================
def normalize_numeric_string(val) -> str:
    s = str(val).strip().upper()
    if s in ("NAN", "NONE", "", "N/A"):
        return BLANK_LABEL
    try:
        f = float(s)
        if f == 0:
            return BLANK_LABEL
        i = int(f)
        if float(i) == f:
            return str(i)
        return s
    except (ValueError, OverflowError):
        return s


def clean_string_col(series: pd.Series, numeric_normalize: bool = False) -> pd.Series:
    if numeric_normalize:
        return series.apply(normalize_numeric_string)
    return (
        series.astype(str).str.strip().str.upper()
        .replace({"NAN": "N/A", "NONE": "N/A", "": "N/A"})
    )


def parse_dates_robust(series: pd.Series) -> pd.Series:
    raw = series.astype(str).str.strip()
    parsed = pd.to_datetime(raw, errors="coerce", format="%m/%d/%Y")
    for fmt in ("%m-%d-%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        m = parsed.isna()
        if m.any():
            parsed.loc[m] = pd.to_datetime(raw[m], errors="coerce", format=fmt)
    m = parsed.isna()
    if m.any():
        parsed.loc[m] = pd.to_datetime(raw[m], errors="coerce")
    return parsed


# =============================================================================
# Reference data loaders
# =============================================================================
@st.cache_data(show_spinner=False)
def load_cost_code_map(path: str, sig=None) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame(columns=["Project Code", "Cost Code", "Cost Code Description"])
    try:
        df = pd.read_excel(path, sheet_name="CC")
    except Exception:
        df = pd.read_excel(path)
    df.columns = [str(c).strip() for c in df.columns]

    def _norm(c):
        # Normalize column header for matching: lowercase, strip leading
        # "N." prefixes (e.g. "1.cost_code_no" -> "cost_code_no"), and
        # remove spaces / underscores / dots.
        s = str(c).lower().strip()
        # Strip leading numbering like "1.", "12.", etc.
        while s and (s[0].isdigit() or s[0] == "."):
            s = s[1:]
        return s.replace(" ", "").replace("_", "").replace(".", "")

    # Build a normalized -> original lookup, preserving the first match.
    norm_map = {}
    for c in df.columns:
        n = _norm(c)
        norm_map.setdefault(n, c)

    # Project / job code candidates (CB.xlsx uses "job_no").
    project_keys = ("projectcode", "project", "projectno", "jobno", "job", "jobcode")
    cost_keys    = ("costcode", "costcodeno", "ccno", "cc", "budgetcode")
    desc_keys    = ("costcodedescription", "ccdescription", "description",
                    "costcodedesc", "ccdesc", "costcodename")

    col_p = next((norm_map[k] for k in project_keys if k in norm_map), None)
    col_c = next((norm_map[k] for k in cost_keys    if k in norm_map), None)
    col_d = next((norm_map[k] for k in desc_keys    if k in norm_map), None)
    # Fallback: any column containing "description"
    if not col_d:
        col_d = next((c for c in df.columns if "description" in str(c).lower()), None)

    if not (col_c and col_d):
        return pd.DataFrame(columns=["Project Code", "Cost Code", "Cost Code Description"])

    # If no project column, build a flat (no-project) lookup table.
    if not col_p:
        out = df[[col_c, col_d]].copy()
        out.columns = ["Cost Code", "Cost Code Description"]
        out.insert(0, "Project Code", "")
    else:
        out = df[[col_p, col_c, col_d]].copy()
        out.columns = ["Project Code", "Cost Code", "Cost Code Description"]
        out["Project Code"] = out["Project Code"].apply(normalize_numeric_string)

    out["Cost Code"] = out["Cost Code"].apply(normalize_numeric_string)
    out["Cost Code Description"] = out["Cost Code Description"].astype(str).str.strip()
    out = out[out["Cost Code Description"].str.lower().ne("nan")]
    out = out[out["Cost Code Description"].ne("")]
    out = out.drop_duplicates(subset=["Project Code", "Cost Code"], keep="first")
    return out


def _build_cc_global_map(cc_df: pd.DataFrame) -> dict:
    """Build a fallback Cost Code -> Description lookup, ignoring project.
    If the same code maps to multiple descriptions, the most common is kept.
    """
    if cc_df is None or cc_df.empty:
        return {}
    # Use mode-like: most common non-empty description per cost code.
    sub = cc_df[cc_df["Cost Code Description"].astype(str).str.strip().ne("")]
    if sub.empty:
        return {}
    return (sub.groupby("Cost Code")["Cost Code Description"]
              .agg(lambda s: s.value_counts().index[0])
              .to_dict())


@st.cache_data(show_spinner=False)
def load_projects_map(path: str, sig=None) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame(columns=["Project Code", "Project Name"])
    df = pd.read_excel(path)
    df.columns = [str(c).strip() for c in df.columns]
    col_p = next((c for c in df.columns if c.lower().replace(" ", "") in ("projectcode", "code")), None)
    col_n = next((c for c in df.columns if "name" in c.lower()), None)
    if not (col_p and col_n):
        return pd.DataFrame(columns=["Project Code", "Project Name"])
    out = df[[col_p, col_n]].copy()
    out.columns = ["Project Code", "Project Name"]
    out["Project Code"] = out["Project Code"].apply(normalize_numeric_string)
    out["Project Name"] = out["Project Name"].astype(str).str.strip()
    return out.drop_duplicates(subset=["Project Code"], keep="first")


@st.cache_data(show_spinner=False)
def load_employees_map(path: str, sig=None) -> pd.DataFrame:
    if not os.path.exists(path):
        return pd.DataFrame(columns=["Crew ID", "Employee Name"])
    df = pd.read_excel(path)
    df.columns = [str(c).strip() for c in df.columns]
    col_c = next((c for c in df.columns if c.lower().replace(" ", "") in ("crewid", "empno", "employeeid", "empid")), None)
    col_n = next((c for c in df.columns if "name" in c.lower()), None)
    if not (col_c and col_n):
        return pd.DataFrame(columns=["Crew ID", "Employee Name"])
    out = df[[col_c, col_n]].copy()
    out.columns = ["Crew ID", "Employee Name"]
    out["Crew ID"] = out["Crew ID"].apply(normalize_numeric_string)
    out["Employee Name"] = out["Employee Name"].astype(str).str.strip()
    return out.drop_duplicates(subset=["Crew ID"], keep="first")


# =============================================================================
# Cost Code Type classifier (reads CC Type.xlsx)
# =============================================================================
@st.cache_data(show_spinner=False)
def load_cc_type_rules(path: str, sig=None):
    """Read CC Type.xlsx and return a dict of category -> set of literal cost
    codes. Cells that contain spaces/commas (i.e. rule descriptions like
    'ending with FLD' or 'any thing other than A1,B1,...') are ignored;
    the suffix rule for Field Hrs and the Misc fallback are hard-coded.
    Returns (rules_dict, found_bool).
    """
    if not path or not os.path.exists(path):
        return {cat: set() for cat in CC_TYPE_CATEGORIES}, False
    try:
        df = pd.read_excel(path)
    except Exception:
        return {cat: set() for cat in CC_TYPE_CATEGORIES}, False
    df.columns = df.columns.str.strip()
    rules = {cat: set() for cat in CC_TYPE_CATEGORIES}
    for col in df.columns:
        if col not in rules:
            continue
        for v in df[col].dropna().astype(str):
            v = v.strip()
            if not v:
                continue
            # Skip rule descriptions (English phrases) and keep only codes.
            if " " in v or "," in v:
                continue
            rules[col].add(v)
    return rules, True


def classify_cost_code(code, rules):
    """Map a cost code to its type per CC Type.xlsx rules."""
    if code is None:
        return "Misc"
    s = str(code).strip()
    if not s or s == BLANK_LABEL or s.lower() == "nan":
        return "Misc"
    # Priority: explicit categories first, then FLD suffix, then Misc.
    for cat in ["Project Management", "Field Management", "Delay",
                "Punchlist", "Field Hrs"]:
        if s in rules.get(cat, set()):
            return cat
    if s.upper().endswith("FLD"):
        return "Field Hrs"
    return "Misc"


# =============================================================================
# Payroll loader + enrichment
# =============================================================================
def _file_sig(path: str):
    """Return a (mtime_ns, size) tuple for one file, or None if it's missing.
    Used purely as a cache-busting key so @st.cache_data re-reads a file
    after it changes on disk."""
    try:
        s = os.stat(path)
        return (s.st_mtime_ns, s.st_size)
    except OSError:
        return None


def _source_signature(folder: str, ref_paths) -> tuple:
    """Signature of every payroll file in `folder` plus the reference
    workbooks. Changes whenever a file is added, removed, or modified, so
    load_data()'s cache invalidates automatically - no manual 'Reload'
    needed when a new weekly file is dropped in."""
    sig = []
    for f in sorted(glob.glob(os.path.join(folder, "*.csv"))
                    + glob.glob(os.path.join(folder, "*.xlsx"))):
        sig.append((os.path.basename(f), _file_sig(f)))
    for p in ref_paths:
        sig.append((os.path.basename(p), _file_sig(p)))
    return tuple(sig)


@st.cache_data(show_spinner="Loading time-card files...")
def load_data(folder: str, cc_path: str, proj_path: str, emp_path: str,
              signature=None):
    # `signature` is unused in the body - it only varies the cache key so a
    # changed/added/removed source file forces a fresh load.
    files = sorted(
        glob.glob(os.path.join(folder, "*.csv"))
        + glob.glob(os.path.join(folder, "*.xlsx"))
    )
    frames, loaded, skipped = [], [], []

    for f in files:
        try:
            df = pd.read_excel(f) if f.lower().endswith(".xlsx") else pd.read_csv(f)
        except Exception:
            skipped.append(os.path.basename(f))
            continue

        df.columns = df.columns.str.strip()
        df.rename(columns=COL_ALIASES, inplace=True)

        if not {"Date", "Hours"}.issubset(df.columns):
            skipped.append(os.path.basename(f))
            continue

        df["Date"]  = parse_dates_robust(df["Date"])
        df["Hours"] = pd.to_numeric(df["Hours"], errors="coerce").fillna(0)

        for c in STRING_COLS:
            if c not in df.columns:
                df[c] = BLANK_LABEL

        df["__source_file"] = os.path.basename(f)
        frames.append(df)
        loaded.append(os.path.basename(f))

    if not frames:
        return pd.DataFrame(), loaded, skipped, {}, {}, pd.DataFrame()

    out = pd.concat(frames, ignore_index=True).dropna(subset=["Date"])

    for c in ["Union Code", "Crew ID", "Time Card Project", "Budget Code", "Shift Code"]:
        out[c] = clean_string_col(out[c], numeric_normalize=True)

    out["Earn Code"] = clean_string_col(out["Earn Code"], numeric_normalize=False)

    cc_df   = load_cost_code_map(cc_path,  _file_sig(cc_path))
    proj_df = load_projects_map(proj_path, _file_sig(proj_path))
    emp_df  = load_employees_map(emp_path, _file_sig(emp_path))

    proj_map = dict(zip(proj_df["Project Code"], proj_df["Project Name"]))
    emp_map  = dict(zip(emp_df["Crew ID"],       emp_df["Employee Name"]))

    out["Project Name"]  = out["Time Card Project"].map(proj_map).fillna("")
    out["Employee Name"] = out["Crew ID"].map(emp_map).fillna("")

    if not cc_df.empty:
        # Descriptions are PROJECT-SPECIFIC: a cost code can have different
        # meanings on different jobs (e.g. "0010003FLD" is "Site Curbs" on
        # 21108 but unassigned on 25075). Match strictly on the (Project +
        # Cost Code) pair. If the pair isn't in CB.xlsx the description
        # stays blank - we do NOT borrow a description from another job.
        out = out.merge(
            cc_df, how="left",
            left_on=["Time Card Project", "Budget Code"],
            right_on=["Project Code", "Cost Code"],
        )
        out.drop(columns=["Project Code", "Cost Code"], inplace=True, errors="ignore")
    else:
        out["Cost Code Description"] = ""
    out["Cost Code Description"] = out["Cost Code Description"].fillna("").astype(str)

    def _disp(code, name):
        code = "" if code in (None, "nan", "NaN") else str(code)
        name = "" if name in (None, "nan", "NaN") else str(name).strip()
        if code == BLANK_LABEL or code == "":
            return BLANK_LABEL
        return f"{code} ({name})" if name else code

    out["Project Display"] = [
        _disp(c, n) for c, n in zip(out["Time Card Project"], out["Project Name"])
    ]
    out["Crew Display"] = [
        _disp(c, n) for c, n in zip(out["Crew ID"], out["Employee Name"])
    ]
    out["Cost Code Display"] = [
        _disp(c, d) for c, d in zip(out["Budget Code"], out["Cost Code Description"])
    ]

    # Month bucketed by the W/E (Saturday) of each row's payroll week.
    # Format "YYYY-MM (Mmm)" so it sorts chronologically AND is readable.
    days_since_sun = (out["Date"].dt.weekday + 1) % 7  # Sun=0
    we_sat = (out["Date"]
              - pd.to_timedelta(days_since_sun, unit="D")
              + pd.Timedelta(days=6))
    out["Month (W/E)"] = we_sat.dt.strftime("%Y-%m (%b)")

    return out, loaded, skipped, proj_map, emp_map, cc_df


# =============================================================================
# Week helpers
# =============================================================================
def week_sun_sat(d):
    d = pd.to_datetime(d).date()
    days_since_sun = (d.weekday() + 1) % 7
    sun = d - timedelta(days=days_since_sun)
    return sun, sun + timedelta(days=6)


def list_sun_sat_weeks(min_d, max_d):
    sun0, _ = week_sun_sat(min_d)
    _, satN = week_sun_sat(max_d)
    weeks, cur = [], sun0
    while cur <= satN:
        weeks.append((cur, cur + timedelta(days=6)))
        cur += timedelta(days=7)
    return weeks


# =============================================================================
# Banner
# =============================================================================
st.markdown(
    """
    <div class="bnb-banner">
      <div class="tag">B&B CONCRETE</div>
      <h1>Payroll Time Card Dashboard</h1>
      <p>Consolidates every weekly time-card file in your <code>payroll csv</code> folder.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Signature of all source files - when a payroll/reference file is added,
# removed, or edited, this changes and the cached loaders refresh on their
# own (no manual "Reload folder" click needed).
_src_sig = _source_signature(
    PAYROLL_DIR, [CB_XLSX, PROJECTS_XLSX, EMPLOYEES_XLSX, CC_TYPE_XLSX]
)

df_all, loaded, skipped, proj_map, emp_map, cc_df = load_data(
    PAYROLL_DIR, CB_XLSX, PROJECTS_XLSX, EMPLOYEES_XLSX, _src_sig
)

# Load CC Type.xlsx rules and enrich df_all with a Cost Code Type column.
cc_type_rules, cc_type_found = load_cc_type_rules(CC_TYPE_XLSX, _file_sig(CC_TYPE_XLSX))
if not df_all.empty:
    df_all["Cost Code Type"] = df_all["Budget Code"].apply(
        lambda c: classify_cost_code(c, cc_type_rules)
    )

with st.expander(f"Payroll folder - {len(loaded)} file(s) loaded", expanded=df_all.empty):
    st.caption(f"**Folder:** `{PAYROLL_DIR}`")
    ref_bits = []
    ref_bits.append(f"**CB.xlsx** - {len(cc_df):,} cost-code rows" if not cc_df.empty else "**CB.xlsx** - NOT FOUND")
    ref_bits.append(f"**Projects.xlsx** - {len(proj_map):,} projects" if proj_map else "**Projects.xlsx** - NOT FOUND")
    ref_bits.append(f"**Employees.xlsx** - {len(emp_map):,} employees" if emp_map else "**Employees.xlsx** - NOT FOUND")
    if cc_type_found:
        rule_counts = sum(len(v) for v in cc_type_rules.values())
        ref_bits.append(f"**CC Type.xlsx** - {rule_counts:,} literal codes + FLD suffix rule")
    else:
        ref_bits.append("**CC Type.xlsx** - NOT FOUND (all codes will be 'Misc')")
    st.caption(" | ".join(ref_bits))
    if loaded:
        st.success("Loaded:\n\n- " + "\n- ".join(loaded))
    if skipped:
        st.warning("Skipped:\n\n- " + "\n- ".join(skipped))
    c1, c2 = st.columns([1, 4])
    with c1:
        if st.button("Reload folder"):
            st.cache_data.clear()
            st.rerun()
    with c2:
        st.caption("Drop new CSV/XLSX into the folder, then click **Reload**.")


if df_all.empty:
    st.info(
        f"No time-card data found.\n\n"
        f"Place CSV/XLSX files in:\n\n`{PAYROLL_DIR}`"
    )
    st.stop()


# =============================================================================
# Filters
# =============================================================================
def apply_active_filters(df, skip_col=None, date_start=None, date_end=None):
    out = df
    if date_start is not None and date_end is not None:
        out = out[(out["Date"].dt.date >= date_start) & (out["Date"].dt.date <= date_end)]
    for col, _ in FILTER_COLS:
        if col == skip_col:
            continue
        sel = st.session_state.get(f"flt_{col}", [])
        if sel:
            out = out[out[col].isin(sel)]
    return out


with st.sidebar:
    # --- Theme toggle (Day / Night) ---
    new_theme = st.radio(
        "Theme",
        ["Day", "Night"],
        index=0 if st.session_state["theme_mode"] == "Day" else 1,
        horizontal=True,
        key="theme_radio",
    )
    if new_theme != st.session_state["theme_mode"]:
        st.session_state["theme_mode"] = new_theme
        st.rerun()

    st.divider()

    st.header("Filters")

    st.markdown(
        '<div class="filter-hint">'
        'Works like Excel pivot filters:<br>'
        'Leave empty = show all | Pick values = narrow down'
        '</div>',
        unsafe_allow_html=True,
    )

    global_min = df_all["Date"].min().date()
    global_max = df_all["Date"].max().date()

    mode = st.radio("Date filter", ["All dates", "Payroll week (Sun-Sat)", "Custom range"], index=0)

    if mode == "Payroll week (Sun-Sat)":
        weeks = list_sun_sat_weeks(global_min, global_max)
        labels = [f"{s.strftime('%b %d')} - {e.strftime('%b %d, %Y')}" for s, e in weeks]
        sel_label = st.selectbox("Payroll week", labels, index=len(weeks) - 1, key="week_sel")
        start_date, end_date = weeks[labels.index(sel_label)]
    elif mode == "Custom range":
        dr = st.date_input("From - To", value=(global_min, global_max),
                           min_value=global_min, max_value=global_max, key="custom_range")
        if isinstance(dr, tuple) and len(dr) == 2:
            start_date, end_date = dr
        else:
            start_date, end_date = global_min, global_max
    else:
        start_date, end_date = global_min, global_max

    st.divider()

    def _reset_filters():
        for col, _ in FILTER_COLS:
            st.session_state[f"flt_{col}"] = []

    st.button("Reset all filters", use_container_width=True, on_click=_reset_filters)

    st.divider()

    for col, label in FILTER_COLS:
        sub = apply_active_filters(df_all, skip_col=col,
                                   date_start=start_date, date_end=end_date)
        available = sorted(sub[col].unique().tolist(), key=str)

        key = f"flt_{col}"
        if key not in st.session_state:
            st.session_state[key] = []
        else:
            pruned = [v for v in st.session_state[key] if v in available]
            if pruned != st.session_state[key]:
                st.session_state[key] = pruned

        count_hint = f" ({len(available)})"
        st.multiselect(
            f"{label}{count_hint}",
            options=available,
            key=key,
            placeholder=f"All {label}s",
        )

    st.caption(f"Total rows: **{len(df_all):,}** | Files: **{len(loaded)}**")
    st.caption(f"**{global_min:%m/%d/%Y}** -> **{global_max:%m/%d/%Y}**")


# =============================================================================
# Apply filters
# =============================================================================
fdf = df_all[
    (df_all["Date"].dt.date >= start_date) & (df_all["Date"].dt.date <= end_date)
].copy()
for col, _ in FILTER_COLS:
    sel = st.session_state.get(f"flt_{col}", [])
    if sel:
        fdf = fdf[fdf[col].isin(sel)]

active_count = sum(1 for col, _ in FILTER_COLS if st.session_state.get(f"flt_{col}", []))
st.markdown(
    f'<span class="range-pill">{start_date:%a %b %d, %Y} -> {end_date:%a %b %d, %Y}</span>'
    f'&nbsp;&nbsp;<span style="color:{C_MUTED};font-size:12.5px;">'
    f'{len(fdf):,} rows | {active_count} filter(s) active</span>',
    unsafe_allow_html=True,
)
st.write("")


# =============================================================================
# KPIs
# =============================================================================
reg_hrs   = fdf.loc[fdf["Earn Code"] == "REG", "Hours"].sum()
ot_hrs    = fdf.loc[fdf["Earn Code"] == "OT",  "Hours"].sum()
pro_hrs   = fdf.loc[fdf["Earn Code"] == "PRO", "Hours"].sum()
vac_hrs   = fdf.loc[fdf["Earn Code"] == "VAC", "Hours"].sum()
total_hrs = fdf["Hours"].sum()


def kpi(col, klass, label, value, sub=""):
    col.markdown(
        f'<div class="kpi {klass}">'
        f'<div class="lbl">{label}</div>'
        f'<div class="val">{value:,.2f}</div>'
        f'<div class="sub">{sub}</div></div>',
        unsafe_allow_html=True,
    )


c1, c2, c3, c4, c5 = st.columns(5)
kpi(c1, "kpi-reg",   "REG HOURS",   reg_hrs,   "Regular")
kpi(c2, "kpi-ot",    "OT HOURS",    ot_hrs,    "Overtime")
kpi(c3, "kpi-pro",   "PRO HOURS",   pro_hrs,   "Project")
kpi(c4, "kpi-vac",   "VAC HOURS",   vac_hrs,   "Vacation")
kpi(c5, "kpi-total", "TOTAL HOURS", total_hrs, f"{len(fdf):,} rows")

st.write("")

if fdf.empty:
    st.warning("No data matches the current filters.")
    st.stop()


# =============================================================================
# Breakdown helpers (Earn Code / Union Code) + chart theming
# =============================================================================
UNION_PALETTE = [C_NAVY, C_AMBER, C_PURPLE, C_BLUE, C_GREEN, C_RED,
                 "#0EA5E9", "#14B8A6", "#F472B6", "#84CC16", "#A855F7", "#F97316"]


def _ordered_breakdown_values(df, breakdown_col):
    """Return values in a stable display order. REG/OT/PRO/VAC first for Earn
    Code; chronological for Payroll Week (uses the 'W/E Order' helper column);
    alphabetical for union (with (Blank)/N/A pushed to the end)."""
    if breakdown_col == "Earn Code":
        present = df[breakdown_col].dropna().unique().tolist()
        extras = sorted([v for v in present if v not in EARN_CODES])
        return [v for v in EARN_CODES if v in present] + extras
    if breakdown_col == "Payroll Week" and "W/E Order" in df.columns:
        # chronological (by Saturday W/E date)
        ord_df = (df[[breakdown_col, "W/E Order"]]
                  .dropna(subset=[breakdown_col])
                  .drop_duplicates(breakdown_col)
                  .sort_values("W/E Order"))
        return ord_df[breakdown_col].tolist()
    if breakdown_col == "Cost Code Type":
        present = df[breakdown_col].dropna().unique().tolist()
        return [c for c in CC_TYPE_CATEGORIES if c in present]
    vals = sorted(df[breakdown_col].dropna().unique().tolist(), key=str)
    tail = [BLANK_LABEL, "N/A"]
    head = [v for v in vals if v not in tail]
    trail = [v for v in tail if v in vals]
    return head + trail


def _breakdown_toggle(key: str, include_week: bool = False) -> str:
    """Radio selector to switch between Earn Code and Union breakdowns.
    When include_week=True, also offers 'Payroll Week' as an option."""
    options = ["Earn Code", "Union Code"]
    if include_week:
        options.append("Payroll Week")
    return st.radio(
        "Break down by",
        options,
        index=0, horizontal=True, key=key,
    )


def _color_map_for(breakdown_col: str, values):
    if breakdown_col == "Earn Code":
        # EARN_COLORS uses C_NAVY for REG which is too dark in Night mode;
        # substitute a brighter shade so the stacked bars stay legible.
        if IS_NIGHT:
            return {"REG": "#93C5FD", "OT": C_AMBER, "PRO": C_PURPLE,
                    "VAC": C_BLUE, "N/A": T["text_muted"]}
        return EARN_COLORS
    return {v: UNION_PALETTE[i % len(UNION_PALETTE)] for i, v in enumerate(values)}


def apply_chart_theme(fig):
    """Apply current theme's backgrounds / grid / font color to a Plotly fig."""
    fig.update_layout(
        plot_bgcolor=T["surface"],
        paper_bgcolor=T["surface"],
        font=dict(color=T["text"]),
        legend=dict(font=dict(color=T["text"])),
        title=dict(font=dict(color=T["text"])),
    )
    fig.update_xaxes(gridcolor=T["grid"], linecolor=T["grid"],
                     tickfont=dict(color=T["text"]),
                     title_font=dict(color=T["text"]))
    fig.update_yaxes(gridcolor=T["grid"], linecolor=T["grid"],
                     tickfont=dict(color=T["text"]),
                     title_font=dict(color=T["text"]))
    return fig


# =============================================================================
# Pivot helper (parameterized by breakdown column)
# =============================================================================
def pivot_hours(df, by, label, breakdown_col="Earn Code"):
    """Return (data_df, totals_dict, breakdown_values).

    The total row is returned *separately* so it can be pinned below a
    sortable dataframe and never move when users click column headers.
    """
    values = _ordered_breakdown_values(df, breakdown_col)
    piv = (
        df.pivot_table(index=by, columns=breakdown_col, values="Hours",
                       aggfunc="sum", fill_value=0)
        .reset_index().rename(columns={by: label})
    )
    for v in values:
        if v not in piv.columns:
            piv[v] = 0.0
    piv["TOTAL"] = piv[values].sum(axis=1) if values else 0.0
    all_cols = [label] + values + ["TOTAL"]
    piv = piv[[c for c in all_cols if c in piv.columns]].sort_values("TOTAL", ascending=False)

    totals = {label: "-- TOTAL --"}
    for c in piv.columns:
        if c != label:
            totals[c] = float(piv[c].sum())
    return piv.reset_index(drop=True), totals, values


def _pivot_styler(df, label_col, bold=False):
    """Pandas Styler with:
       * first column  -> left aligned
       * other columns -> center aligned
       * numeric cols  -> thousand-separator formatting
    """
    sty = df.style
    other_cols = [c for c in df.columns if c != label_col]
    if label_col in df.columns:
        sty = sty.set_properties(subset=[label_col], **{"text-align": "left"})
    if other_cols:
        sty = sty.set_properties(subset=other_cols, **{"text-align": "center"})
    if bold:
        sty = sty.set_properties(**{"font-weight": "800"})
    fmt = {c: "{:,.2f}" for c in other_cols
           if pd.api.types.is_numeric_dtype(df[c])}
    if fmt:
        sty = sty.format(fmt)
    sty = sty.hide(axis="index")
    return sty


def render_table(data_df, totals_dict, label_col, key_prefix, height=None):
    """Render sortable data rows + pinned non-sortable TOTAL row.

    * An "Autosize columns" checkbox toggles between full-width (stretched
      to the container, with centre-aligned data columns via pandas Styler)
      and content-sized columns (native Streamlit dataframe, default
      alignment, but lets users see the whole value without scrolling).
    * Sorting in the main dataframe never moves the TOTAL row — it is
      rendered as a separate dataframe locked underneath.
    """
    autosize = st.checkbox(
        "Autosize columns (fit to content)",
        value=False, key=f"{key_prefix}_autosize",
    )
    use_cw = not autosize  # full-width when NOT autosized

    other_cols = [c for c in data_df.columns if c != label_col]
    num_config = {c: st.column_config.NumberColumn(format="%.2f")
                  for c in other_cols}

    # Streamlit rejects height=None — only pass the kwarg when we have a value.
    height_kw = {"height": height} if height is not None else {}

    # ---- data rows (sortable; TOTAL row is NOT here) ----
    if use_cw:
        st.dataframe(
            _pivot_styler(data_df, label_col),
            use_container_width=True, hide_index=True, **height_kw,
        )
    else:
        st.dataframe(
            data_df,
            use_container_width=False, hide_index=True,
            column_config=num_config, **height_kw,
        )

    # ---- pinned TOTAL row (separate widget, cannot be sorted) ----
    tot_df = pd.DataFrame(
        [{c: totals_dict.get(c, "") for c in data_df.columns}]
    )
    if use_cw:
        st.dataframe(
            _pivot_styler(tot_df, label_col, bold=True),
            use_container_width=True, hide_index=True,
        )
    else:
        st.dataframe(
            tot_df,
            use_container_width=False, hide_index=True,
            column_config=num_config,
        )


def show_pivot(df, by, label, show_chart=False, chart_top_n=15,
               breakdown_col="Earn Code"):
    data_rows, totals, values = pivot_hours(df, by, label,
                                            breakdown_col=breakdown_col)

    parts = []
    for v in values + ["TOTAL"]:
        if v in data_rows.columns:
            parts.append(f"**{v}**: {data_rows[v].sum():,.2f}")
    st.markdown(
        f'<div class="totals-bar">Column totals - {" | ".join(parts)}</div>',
        unsafe_allow_html=True,
    )

    render_table(
        data_rows, totals, label,
        key_prefix=f"pivot_{label}_{breakdown_col}",
    )

    if show_chart:
        chart_data = data_rows.head(chart_top_n)
        y_cols = [c for c in values if c in chart_data.columns and chart_data[c].sum() > 0]
        if y_cols:
            color_map = _color_map_for(breakdown_col, values)
            fig = px.bar(chart_data, x=label, y=y_cols,
                         color_discrete_map=color_map,
                         title=f"Top {min(chart_top_n, len(chart_data))} by total hours")
            apply_chart_theme(fig)
            # Show hours value centered inside each stacked segment; Plotly
            # auto-hides the label on segments that are too small to fit it.
            fig.update_traces(
                texttemplate="%{y:,.1f}",
                textposition="inside",
                insidetextanchor="middle",
                textfont=dict(size=11, color="white"),
                cliponaxis=False,
            )
            fig.update_layout(height=360, margin=dict(l=10, r=10, t=40, b=10),
                              legend_title=breakdown_col, uniformtext_minsize=8,
                              uniformtext_mode="hide")
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})


# =============================================================================
# Tabs
# =============================================================================
tabs = st.tabs(["By Crew", "By Project", "By Cost Code", "By Cost Code Type",
                "By Union", "By W/E Date", "By Month", "Raw Detail", "Reports"])

with tabs[0]:
    bd = _breakdown_toggle("bd_crew")
    show_pivot(fdf, "Crew Display", "Crew ID",
               show_chart=True, breakdown_col=bd)

with tabs[1]:
    bd = _breakdown_toggle("bd_project")
    show_pivot(fdf, "Project Display", "Project",
               show_chart=True, breakdown_col=bd)

with tabs[2]:
    bd = _breakdown_toggle("bd_costcode", include_week=True)
    cc_df = fdf
    if bd == "Payroll Week":
        # Add a 'Payroll Week' column (W/E Saturday label) + ordering key
        # so weeks become the pivot columns, sorted chronologically.
        cc_df = fdf.copy()
        days_since_sun = (cc_df["Date"].dt.weekday + 1) % 7  # Sun=0
        we_saturday = (cc_df["Date"]
                       - pd.to_timedelta(days_since_sun, unit="D")
                       + pd.Timedelta(days=6))
        cc_df["W/E Order"]   = we_saturday
        cc_df["Payroll Week"] = we_saturday.dt.strftime("%b %d, %y")
    show_pivot(cc_df, "Cost Code Display", "Cost Code",
               breakdown_col=bd)

with tabs[3]:
    # Cost Code Type groups individual cost codes into categories per
    # CC Type.xlsx (Project Management, Field Management, Delay, Punchlist,
    # Field Hrs, Misc). Toggle controls the column breakdown.
    bd = _breakdown_toggle("bd_cctype", include_week=True)
    cct_df = fdf
    if bd == "Payroll Week":
        cct_df = fdf.copy()
        days_since_sun = (cct_df["Date"].dt.weekday + 1) % 7
        we_saturday = (cct_df["Date"]
                       - pd.to_timedelta(days_since_sun, unit="D")
                       + pd.Timedelta(days=6))
        cct_df["W/E Order"]   = we_saturday
        cct_df["Payroll Week"] = we_saturday.dt.strftime("%b %d, %y")
    show_pivot(cct_df, "Cost Code Type", "Cost Code Type",
               show_chart=True, breakdown_col=bd)

with tabs[4]:
    # The "By Union" tab already pivots on Union Code for rows; keep the
    # column breakdown as Earn Code so users see REG/OT/PRO/VAC per union.
    show_pivot(fdf, "Union Code", "Union Code")


# --- time-series helper: pivot by time bucket preserving chronological order ---
# Breakdown can be "Earn Code" (REG/OT/PRO/VAC) or "Union Code"
def show_time_pivot(df, bucket_col, order_col, label, title,
                    breakdown_col="Earn Code"):
    values = _ordered_breakdown_values(df, breakdown_col)
    color_map = _color_map_for(breakdown_col, values)

    # chart
    chart_df = (
        df.groupby([bucket_col, order_col, breakdown_col])["Hours"]
        .sum().reset_index().sort_values(order_col)
    )
    cat_order = chart_df.drop_duplicates(bucket_col).sort_values(order_col)[bucket_col].tolist()
    fig = px.bar(chart_df, x=bucket_col, y="Hours", color=breakdown_col,
                 color_discrete_map=color_map, barmode="stack",
                 title=title,
                 category_orders={bucket_col: cat_order, breakdown_col: values})
    apply_chart_theme(fig)
    # Centered hours label inside each stacked segment (auto-hidden if too small).
    fig.update_traces(
        texttemplate="%{y:,.1f}",
        textposition="inside",
        insidetextanchor="middle",
        textfont=dict(size=11, color="white"),
        cliponaxis=False,
    )
    fig.update_layout(height=400, margin=dict(l=10, r=10, t=40, b=10),
                      legend_title=breakdown_col, uniformtext_minsize=8,
                      uniformtext_mode="hide")
    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    # pivot table in chronological order (oldest -> newest)
    piv = (
        df.pivot_table(index=[order_col, bucket_col],
                       columns=breakdown_col, values="Hours",
                       aggfunc="sum", fill_value=0)
        .reset_index()
    )
    for v in values:
        if v not in piv.columns:
            piv[v] = 0.0
    piv["TOTAL"] = piv[values].sum(axis=1)
    piv = piv.sort_values(order_col).drop(columns=[order_col])
    piv = piv.rename(columns={bucket_col: label})
    piv = piv[[label] + values + ["TOTAL"]].reset_index(drop=True)

    # column totals bar
    parts = [f"**{v}**: {piv[v].sum():,.2f}" for v in values + ["TOTAL"] if v in piv.columns]
    st.markdown(
        f'<div class="totals-bar">Column totals - {" | ".join(parts)}</div>',
        unsafe_allow_html=True,
    )

    # grand total dict
    totals_row = {label: "-- TOTAL --"}
    for c in piv.columns:
        if c != label:
            totals_row[c] = float(piv[c].sum())

    render_table(
        piv, totals_row, label,
        key_prefix=f"time_{label}_{breakdown_col}",
    )


with tabs[5]:
    # Week ending = Saturday of the Sun-Sat week each row falls in
    tmp = fdf.copy()
    days_since_sun = (tmp["Date"].dt.weekday + 1) % 7  # Sun=0
    we_saturday = tmp["Date"] - pd.to_timedelta(days_since_sun, unit="D") + pd.Timedelta(days=6)
    tmp["W/E Order"] = we_saturday
    tmp["W/E Date"]  = we_saturday.dt.strftime("%b %d, %y")
    bd = _breakdown_toggle("bd_we")
    show_time_pivot(tmp, "W/E Date", "W/E Order", "W/E Date",
                    f"Hours by week ending ({bd})", breakdown_col=bd)

with tabs[6]:
    # Month is bucketed by the W/E (Saturday) date that each row falls in,
    # NOT by the actual punch date. This keeps a Sun-Sat payroll week
    # whose Saturday lands in the next month from being split across two
    # months (a week ending Sat May 2 counts as May, even though the
    # Sun/Mon/etc. punches were in April).
    tmp = fdf.copy()
    days_since_sun = (tmp["Date"].dt.weekday + 1) % 7  # Sun=0
    we_saturday = (tmp["Date"]
                   - pd.to_timedelta(days_since_sun, unit="D")
                   + pd.Timedelta(days=6))
    tmp["Month Order"] = we_saturday.dt.to_period("M").dt.to_timestamp()
    tmp["Month"]       = tmp["Month Order"].dt.strftime("%b, %y")
    bd = _breakdown_toggle("bd_month")
    st.caption("Month is based on the **week-ending (Saturday)** date.")
    show_time_pivot(tmp, "Month", "Month Order", "Month",
                    f"Hours by month ({bd})", breakdown_col=bd)

with tabs[7]:
    show = [c for c in [
        "Date", "Crew ID", "Employee Name", "Union Code", "Earn Code", "Shift Code",
        "Time Card Project", "Project Name", "Budget Code", "Cost Code Description",
        "Hours", "__source_file",
    ] if c in fdf.columns]
    tbl = fdf[show].copy().sort_values("Date")
    tbl["Date"] = tbl["Date"].dt.strftime("%m/%d/%Y")
    tbl = tbl.rename(columns={
        "Time Card Project": "Project Code",
        "Budget Code": "Cost Code",
        "__source_file": "Source File",
    })
    st.dataframe(tbl, use_container_width=True, hide_index=True, height=420)


# =============================================================================
# Report builders
# =============================================================================
def build_crew_summary(df: pd.DataFrame) -> pd.DataFrame:
    g = (df.groupby(["Crew ID", "Employee Name", "Earn Code"])["Hours"]
           .sum().unstack(fill_value=0).reset_index())
    for ec in EARN_CODES:
        if ec not in g.columns:
            g[ec] = 0.0
    earn_cols = EARN_CODES + (["N/A"] if "N/A" in g.columns else [])
    g["TOTAL"] = g[earn_cols].sum(axis=1)
    g = g[["Crew ID", "Employee Name"] + earn_cols + ["TOTAL"]]
    g = _multikey_sort(g, by=["Crew ID"])
    totals = {c: g[c].sum() if c in earn_cols + ["TOTAL"] else "" for c in g.columns}
    totals["Crew ID"] = "TOTAL"
    g = pd.concat([g, pd.DataFrame([totals])], ignore_index=True)
    return g


def build_project_summary(df: pd.DataFrame) -> pd.DataFrame:
    g = (df.groupby(["Time Card Project", "Project Name", "Earn Code"])["Hours"]
           .sum().unstack(fill_value=0).reset_index())
    for ec in EARN_CODES:
        if ec not in g.columns:
            g[ec] = 0.0
    earn_cols = EARN_CODES + (["N/A"] if "N/A" in g.columns else [])
    g["TOTAL"] = g[earn_cols].sum(axis=1)
    g = g.rename(columns={"Time Card Project": "Project Code"})
    g = g[["Project Code", "Project Name"] + earn_cols + ["TOTAL"]]
    g = _multikey_sort(g, by=["Project Code"])
    totals = {c: g[c].sum() if c in earn_cols + ["TOTAL"] else "" for c in g.columns}
    totals["Project Code"] = "TOTAL"
    g = pd.concat([g, pd.DataFrame([totals])], ignore_index=True)
    return g


def build_project_costcode_summary(df: pd.DataFrame) -> pd.DataFrame:
    g = (df.groupby(["Time Card Project", "Project Name",
                     "Budget Code", "Cost Code Description", "Earn Code"])["Hours"]
           .sum().unstack(fill_value=0).reset_index())
    for ec in EARN_CODES:
        if ec not in g.columns:
            g[ec] = 0.0
    earn_cols = EARN_CODES + (["N/A"] if "N/A" in g.columns else [])
    g["TOTAL"] = g[earn_cols].sum(axis=1)
    g = g.rename(columns={
        "Time Card Project": "Project Code",
        "Budget Code": "Cost Code",
        "Cost Code Description": "Description",
    })
    g = g[["Project Code", "Project Name", "Cost Code", "Description"] + earn_cols + ["TOTAL"]]
    # Multi-key sort: Project Code ascending (natural / numeric-aware),
    # then Cost Code ascending. This is the order the user expects: every
    # project's cost codes appear together, in ascending order, with the
    # projects themselves in ascending order.
    g = _multikey_sort(g, by=["Project Code", "Cost Code"])
    totals = {c: g[c].sum() if c in earn_cols + ["TOTAL"] else "" for c in g.columns}
    totals["Project Code"] = "TOTAL"
    g = pd.concat([g, pd.DataFrame([totals])], ignore_index=True)
    return g


def _earn_pivot(df: pd.DataFrame, group_cols: list) -> pd.DataFrame:
    """Group by `group_cols`, then pivot Earn Code into REG/OT/PRO/VAC columns
    and append a Total Hrs column. Always returns the same column order
    (REG, OT, PRO, VAC, Total Hrs) so reports look identical regardless of
    which earn codes happen to be present.
    """
    g = (df.groupby(group_cols + ["Earn Code"], dropna=False)["Hours"]
           .sum().unstack(fill_value=0).reset_index())
    for ec in EARN_CODES:
        if ec not in g.columns:
            g[ec] = 0.0
    earn_cols = EARN_CODES + (["N/A"] if "N/A" in g.columns else [])
    g["Total Hrs"] = g[earn_cols].sum(axis=1)
    g = g.rename(columns={
        "REG": "REG Hrs",
        "OT":  "OT Hrs",
        "PRO": "PRO Hrs",
        "VAC": "VAC Hrs",
    })
    return g


def build_project_date_costcode_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Project Code | Project Name | Date | W/E Date | Cost Code |
    Description | REG Hrs | OT Hrs | PRO Hrs | VAC Hrs | Total Hrs.

    One row per (project, punch date, cost code). W/E Date is included so
    users can see which payroll week each date belongs to and filter by it.
    """
    cols_out = ["Project Code", "Project Name", "Date", "W/E Date",
                "Cost Code", "Description",
                "REG Hrs", "OT Hrs", "PRO Hrs", "VAC Hrs", "Total Hrs"]
    if df.empty:
        return pd.DataFrame(columns=cols_out)

    tmp = df.copy()
    days_since_sun = (tmp["Date"].dt.weekday + 1) % 7  # Sun=0
    we_sat = (tmp["Date"]
              - pd.to_timedelta(days_since_sun, unit="D")
              + pd.Timedelta(days=6))
    tmp["W/E Order"] = we_sat

    g = _earn_pivot(tmp, ["Time Card Project", "Project Name", "Date",
                          "W/E Order", "Budget Code", "Cost Code Description"])
    g = g.rename(columns={
        "Time Card Project": "Project Code",
        "Budget Code": "Cost Code",
        "Cost Code Description": "Description",
    })
    # Multi-key sort: Project asc, Cost Code asc, then Date asc. Date stays
    # a real datetime here so the chronological tie-break is correct; we
    # format to MM/DD/YYYY text AFTER sorting.
    g = _multikey_sort(g, by=["Project Code", "Cost Code", "Date"])
    g["W/E Date"] = pd.to_datetime(g["W/E Order"]).dt.strftime("%m/%d/%Y")
    g["Date"]     = pd.to_datetime(g["Date"]).dt.strftime("%m/%d/%Y")
    g = g[cols_out]

    total_row = {c: "" for c in g.columns}
    total_row["Project Code"] = "TOTAL"
    for c in ["REG Hrs", "OT Hrs", "PRO Hrs", "VAC Hrs", "Total Hrs"]:
        total_row[c] = float(g[c].sum())
    g = pd.concat([g, pd.DataFrame([total_row])], ignore_index=True)
    return g


def build_project_we_costcode_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Project Code | Project Name | W/E Date | Cost Code | Description |
    REG Hrs | OT Hrs | PRO Hrs | VAC Hrs | Total Hrs.

    W/E Date is the Saturday of the Sun-Sat payroll week each row falls in.
    """
    cols_out = ["Project Code", "Project Name", "W/E Date",
                "Cost Code", "Description",
                "REG Hrs", "OT Hrs", "PRO Hrs", "VAC Hrs", "Total Hrs"]
    if df.empty:
        return pd.DataFrame(columns=cols_out)

    tmp = df.copy()
    days_since_sun = (tmp["Date"].dt.weekday + 1) % 7  # Sun=0
    we_sat = (tmp["Date"]
              - pd.to_timedelta(days_since_sun, unit="D")
              + pd.Timedelta(days=6))
    tmp["W/E Order"] = we_sat

    g = _earn_pivot(tmp, ["Time Card Project", "Project Name",
                          "W/E Order", "Budget Code", "Cost Code Description"])
    g = g.rename(columns={
        "Time Card Project": "Project Code",
        "Budget Code": "Cost Code",
        "Cost Code Description": "Description",
    })
    # Multi-key sort: Project asc, Cost Code asc, then W/E Date asc.
    g = _multikey_sort(g, by=["Project Code", "Cost Code", "W/E Order"])
    g["W/E Date"] = pd.to_datetime(g["W/E Order"]).dt.strftime("%m/%d/%Y")
    g = g[cols_out]

    total_row = {c: "" for c in g.columns}
    total_row["Project Code"] = "TOTAL"
    for c in ["REG Hrs", "OT Hrs", "PRO Hrs", "VAC Hrs", "Total Hrs"]:
        total_row[c] = float(g[c].sum())
    g = pd.concat([g, pd.DataFrame([total_row])], ignore_index=True)
    return g


def df_to_pdf_bytes(title: str, subtitle: str, df: pd.DataFrame) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import landscape, LETTER
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                    Paragraph, Spacer)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(LETTER),
        leftMargin=0.4 * inch, rightMargin=0.4 * inch,
        topMargin=0.4 * inch, bottomMargin=0.4 * inch,
    )
    styles = getSampleStyleSheet()
    h_style = ParagraphStyle(
        "TitleX", parent=styles["Title"], fontSize=16,
        textColor=colors.HexColor(C_NAVY), alignment=0,
    )
    sub_style = ParagraphStyle(
        "SubX", parent=styles["Normal"], fontSize=9,
        textColor=colors.HexColor(C_MUTED),
    )

    story = [Paragraph(title, h_style), Paragraph(subtitle, sub_style), Spacer(1, 10)]

    df2 = df.copy()
    for c in df2.columns:
        if pd.api.types.is_numeric_dtype(df2[c]):
            df2[c] = df2[c].apply(lambda v: f"{v:,.2f}" if pd.notna(v) else "")
        else:
            df2[c] = df2[c].astype(str)
    data = [list(df2.columns)] + df2.values.tolist()

    page_w = landscape(LETTER)[0] - 0.8 * inch
    wide_hints = ("Description", "Employee Name", "Project Name")
    weights = []
    for c in df2.columns:
        if any(h in c for h in wide_hints):
            weights.append(2.2)
        elif c in EARN_CODES + ["N/A", "TOTAL"]:
            weights.append(0.8)
        else:
            weights.append(1.0)
    total_w = sum(weights)
    col_widths = [page_w * (w / total_w) for w in weights]

    tbl = Table(data, colWidths=col_widths, repeatRows=1)
    tbl.setStyle(TableStyle([
        ("BACKGROUND",  (0, 0), (-1, 0), colors.HexColor(C_NAVY)),
        ("TEXTCOLOR",   (0, 0), (-1, 0), colors.white),
        ("FONTNAME",    (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",    (0, 0), (-1, 0), 9),
        ("ALIGN",       (0, 0), (-1, 0), "CENTER"),
        ("FONTSIZE",    (0, 1), (-1, -1), 8),
        ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2),
            [colors.white, colors.HexColor(C_OFFWHITE)]),
        ("BACKGROUND",  (0, -1), (-1, -1), colors.HexColor(C_OFFWHITE)),
        ("FONTNAME",    (0, -1), (-1, -1), "Helvetica-Bold"),
        ("LINEABOVE",   (0, -1), (-1, -1), 1, colors.HexColor(C_NAVY)),
        ("GRID",        (0, 0), (-1, -1), 0.25, colors.HexColor(C_DIVIDER)),
    ]))
    story.append(tbl)
    doc.build(story)
    return buf.getvalue()


# =============================================================================
# Reports tab
# =============================================================================
with tabs[8]:
    st.subheader("Reports")
    st.caption(
        "Summaries respect the active sidebar filters AND the per-column "
        "filters below each table. Export to CSV, Excel (with built-in "
        "filter dropdowns), or PDF."
    )

    range_text = f"{start_date:%m/%d/%Y} to {end_date:%m/%d/%Y}"
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    # ------------------------------------------------------------------
    # CSV export with date columns wrapped in Excel ="..." formula
    # so Excel can't auto-convert MM/DD/YYYY to a date in DD/MM locales.
    # ------------------------------------------------------------------
    def _csv_bytes_text_safe(df_out: pd.DataFrame, text_cols=None) -> bytes:
        out = df_out.copy()
        if text_cols:
            for c in text_cols:
                if c in out.columns:
                    out[c] = out[c].apply(
                        lambda v: (f'="{v}"'
                                   if isinstance(v, str) and v.strip() != ""
                                   else v)
                    )
        return out.to_csv(index=False).encode("utf-8")

    # ------------------------------------------------------------------
    # XLSX export with a formatted Excel Table. When the user opens the
    # file in Excel the table's filter dropdowns are already enabled on
    # every column, with frozen header row and banded rows.
    # ------------------------------------------------------------------
    def _xlsx_bytes_with_table(df_out: pd.DataFrame, sheet_name: str,
                               table_name: str = "Data") -> bytes:
        from openpyxl import Workbook
        from openpyxl.worksheet.table import Table, TableStyleInfo
        from openpyxl.utils import get_column_letter
        from openpyxl.styles import Alignment, Font

        wb = Workbook()
        ws = wb.active
        ws.title = (sheet_name or "Report")[:31]

        cols = list(df_out.columns)
        ws.append(cols)
        for _, row in df_out.iterrows():
            ws.append([row[c] for c in cols])

        n_rows = len(df_out) + 1
        n_cols = len(cols)
        if n_cols >= 1 and n_rows >= 2:
            last = get_column_letter(n_cols)
            ref = f"A1:{last}{n_rows}"
            safe = "".join(ch if ch.isalnum() or ch == "_" else "_"
                           for ch in (table_name or "Data"))[:30] or "Data"
            tbl = Table(displayName=safe, ref=ref)
            tbl.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2",
                showFirstColumn=False, showLastColumn=False,
                showRowStripes=True, showColumnStripes=False,
            )
            ws.add_table(tbl)

        # Header styling + frozen panes + auto column widths.
        header_font = Font(bold=True, color="FFFFFF")
        for col_idx, name in enumerate(cols, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "A2"
        for i, c in enumerate(cols, start=1):
            try:
                max_len = max(
                    len(str(c)),
                    int(df_out[c].astype(str).str.len().max() or 0)
                    if not df_out.empty else 0,
                )
            except Exception:
                max_len = len(str(c))
            ws.column_dimensions[get_column_letter(i)].width = min(max(max_len + 2, 10), 42)

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    def _split_total(full_df: pd.DataFrame, label_col: str):
        if full_df.empty:
            return full_df, {}
        data_rows = full_df.iloc[:-1].reset_index(drop=True)
        total_row = full_df.iloc[-1].to_dict()
        return data_rows, total_row

    # ------------------------------------------------------------------
    # Per-column filter widgets (used above every summary table).
    #
    # Filters are INTERDEPENDENT (cascading) — just like Excel pivot
    # filters and the sidebar filters. Each dropdown's option list is
    # computed from rows that match every OTHER currently-active filter
    # in this section, so picking a Project Code narrows the Project
    # Name / Cost Code / Description / Date / W/E Date dropdowns to
    # only values that actually exist in rows for that project.
    # ------------------------------------------------------------------
    def _option_list(series: pd.Series, col_name: str) -> list:
        """Build a sorted, deduplicated option list for one column.
        Date columns are sorted chronologically (not lexicographically)
        so 01/05/2026 comes after 12/29/2025."""
        raw = series.dropna().astype(str).str.strip()
        raw = raw[raw != ""]
        if raw.empty:
            return []
        uniq = list(dict.fromkeys(raw.tolist()))  # preserve first-seen
        if col_name in ("Date", "W/E Date"):
            try:
                pairs = [(pd.to_datetime(v, format="%m/%d/%Y", errors="coerce"), v)
                         for v in uniq]
                pairs.sort(key=lambda t: (t[0] is pd.NaT, t[0]))
                return [v for _, v in pairs]
            except Exception:
                pass
        return sorted(uniq, key=str)

    def _summary_filters(data_df: pd.DataFrame, key_prefix: str,
                         filter_cols: list) -> pd.DataFrame:
        if data_df.empty:
            return data_df
        avail = [c for c in filter_cols if c in data_df.columns]
        if not avail:
            return data_df

        def _apply_others(df: pd.DataFrame, skip_col: str) -> pd.DataFrame:
            """Apply every active filter in this section EXCEPT skip_col."""
            out = df
            for c in avail:
                if c == skip_col:
                    continue
                sel = st.session_state.get(f"{key_prefix}_filt_{c}", [])
                if sel:
                    out = out[out[c].astype(str).isin(sel)]
            return out

        with st.expander("Column filters (cascading)", expanded=False):
            n = min(4, len(avail))
            cols_layout = st.columns(n)
            for i, col in enumerate(avail):
                with cols_layout[i % n]:
                    sub = _apply_others(data_df, skip_col=col)
                    opts = _option_list(sub[col], col)
                    key = f"{key_prefix}_filt_{col}"
                    # Prune any stale selections that are no longer
                    # in the option list (because OTHER filters changed).
                    if key in st.session_state:
                        cur = [v for v in st.session_state[key] if v in opts]
                        if cur != st.session_state[key]:
                            st.session_state[key] = cur
                    count_hint = f" ({len(opts)})" if opts else ""
                    st.multiselect(
                        f"{col}{count_hint}",
                        options=opts, key=key,
                        placeholder=f"All {col}",
                    )

        out = data_df.copy()
        for col in avail:
            sel = st.session_state.get(f"{key_prefix}_filt_{col}", [])
            if sel:
                out = out[out[col].astype(str).isin(sel)]
        return out

    def _recompute_totals(filtered: pd.DataFrame, label_col: str,
                          hour_cols: list) -> dict:
        total = {c: "" for c in filtered.columns}
        if label_col in filtered.columns:
            total[label_col] = "TOTAL"
        for c in hour_cols:
            if c in filtered.columns:
                ser = pd.to_numeric(filtered[c], errors="coerce")
                total[c] = float(ser.sum())
        return total

    def _export_buttons(filtered_export: pd.DataFrame, file_stem: str,
                        pdf_title: str, pdf_sub: str,
                        csv_text_cols=None, xlsx_text_cols=None):
        r1, r2, r3 = st.columns(3)
        with r1:
            st.download_button(
                "Export CSV",
                data=_csv_bytes_text_safe(filtered_export, text_cols=csv_text_cols),
                file_name=f"{file_stem}_{stamp}.csv",
                mime="text/csv", use_container_width=True,
                key=f"csv_{file_stem}",
            )
        with r2:
            try:
                xbytes = _xlsx_bytes_with_table(
                    filtered_export, sheet_name=pdf_title[:31],
                    table_name=file_stem,
                )
                st.download_button(
                    "Export Excel (with filters)",
                    data=xbytes,
                    file_name=f"{file_stem}_{stamp}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"xlsx_{file_stem}",
                )
            except Exception as e:
                st.caption(f"Excel unavailable: {e}")
        with r3:
            try:
                pbytes = df_to_pdf_bytes(pdf_title, pdf_sub, filtered_export)
                st.download_button(
                    "Export PDF",
                    data=pbytes,
                    file_name=f"{file_stem}_{stamp}.pdf",
                    mime="application/pdf", use_container_width=True,
                    key=f"pdf_{file_stem}",
                )
            except Exception as e:
                st.caption(f"PDF unavailable: {e}")

    def _render_filtered_summary(title: str, caption: str,
                                 full_sum: pd.DataFrame, label_col: str,
                                 key_prefix: str, filter_cols: list,
                                 hour_cols: list, file_stem: str,
                                 pdf_title: str,
                                 csv_text_cols=None):
        st.markdown(f"#### {title}")
        if caption:
            st.caption(caption)
        data_df, _ = _split_total(full_sum, label_col)
        if data_df.empty:
            st.info("No data for this report.")
            return
        filtered = _summary_filters(data_df, key_prefix, filter_cols)
        totals = _recompute_totals(filtered, label_col, hour_cols)
        # Live row count (post per-column filter)
        st.caption(f"**{len(filtered):,}** row(s) after column filters.")
        render_table(filtered, totals, label_col,
                     key_prefix=f"{key_prefix}_tbl")
        full_export = pd.concat([filtered, pd.DataFrame([totals])],
                                ignore_index=True)
        _export_buttons(
            full_export, file_stem, pdf_title,
            f"Date range: {range_text}  |  Rows: {len(filtered):,}",
            csv_text_cols=csv_text_cols,
        )

    # ---------------------------- Crew ---------------------------------
    _render_filtered_summary(
        title="Summary by Crew",
        caption="Hours per employee, split by earn code.",
        full_sum=build_crew_summary(fdf),
        label_col="Crew ID",
        key_prefix="rpt_crew",
        filter_cols=["Crew ID", "Employee Name"],
        hour_cols=EARN_CODES + ["TOTAL"],
        file_stem="BNB_crew_summary",
        pdf_title="B&B Concrete - Crew Summary",
    )
    st.divider()

    # ---------------------------- Project ------------------------------
    _render_filtered_summary(
        title="Summary by Project",
        caption="Hours per project, split by earn code.",
        full_sum=build_project_summary(fdf),
        label_col="Project Code",
        key_prefix="rpt_project",
        filter_cols=["Project Code", "Project Name"],
        hour_cols=EARN_CODES + ["TOTAL"],
        file_stem="BNB_project_summary",
        pdf_title="B&B Concrete - Project Summary",
    )
    st.divider()

    # ------------------------ Project + CC -----------------------------
    _render_filtered_summary(
        title="Summary by Project / Cost Code / Description",
        caption="Hours per (project + cost code), split by earn code.",
        full_sum=build_project_costcode_summary(fdf),
        label_col="Project Code",
        key_prefix="rpt_pcc",
        filter_cols=["Project Code", "Project Name",
                     "Cost Code", "Description"],
        hour_cols=EARN_CODES + ["TOTAL"],
        file_stem="BNB_project_costcode_summary",
        pdf_title="B&B Concrete - Project / Cost Code Summary",
    )
    st.divider()

    # --------- Project + Date + W/E + CC (most detailed) ---------------
    _render_filtered_summary(
        title="Summary by Project / Date / Cost Code / Description",
        caption=("One row per (project, punch date, cost code). "
                 "W/E Date column lets you trace which payroll week each "
                 "punch belongs to and filter on it."),
        full_sum=build_project_date_costcode_summary(fdf),
        label_col="Project Code",
        key_prefix="rpt_pdcc",
        filter_cols=["Project Code", "Project Name", "Date", "W/E Date",
                     "Cost Code", "Description"],
        hour_cols=["REG Hrs", "OT Hrs", "PRO Hrs", "VAC Hrs", "Total Hrs"],
        file_stem="BNB_project_date_costcode_summary",
        pdf_title="B&B Concrete - Project / Date / Cost Code Summary",
        csv_text_cols=["Date", "W/E Date"],
    )
    st.divider()

    # --------------- Project + W/E + CC --------------------------------
    _render_filtered_summary(
        title="Summary by Project / W/E Date / Cost Code / Description",
        caption=("Hours per project per payroll week-ending Saturday per "
                 "cost code."),
        full_sum=build_project_we_costcode_summary(fdf),
        label_col="Project Code",
        key_prefix="rpt_pwcc",
        filter_cols=["Project Code", "Project Name", "W/E Date",
                     "Cost Code", "Description"],
        hour_cols=["REG Hrs", "OT Hrs", "PRO Hrs", "VAC Hrs", "Total Hrs"],
        file_stem="BNB_project_we_costcode_summary",
        pdf_title="B&B Concrete - Project / W/E Date / Cost Code Summary",
        csv_text_cols=["W/E Date"],
    )


# =============================================================================
# Raw Export (bottom of page)
# =============================================================================
st.divider()
st.subheader("Raw Export")

stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
export_cols = [c for c in [
    "Date", "Crew ID", "Employee Name", "Union Code", "Earn Code", "Shift Code",
    "Time Card Project", "Project Name", "Budget Code", "Cost Code Description",
    "Hours", "__source_file",
] if c in df_all.columns]


def make_export(source_df):
    out = source_df[export_cols].copy().sort_values(["Date", "Crew ID"])
    out["Date"] = out["Date"].dt.strftime("%m/%d/%Y")
    return out.rename(columns={
        "Time Card Project": "Project Code",
        "Budget Code": "Cost Code",
        "__source_file": "Source File",
    })


def _csv_text_safe(df_out: pd.DataFrame, text_cols=("Date",)) -> bytes:
    out = df_out.copy()
    for c in text_cols:
        if c in out.columns:
            out[c] = out[c].apply(
                lambda v: (f'="{v}"' if isinstance(v, str) and v.strip() != "" else v)
            )
    return out.to_csv(index=False).encode("utf-8")


e1, e2, e3 = st.columns(3)
with e1:
    st.download_button(
        "Full consolidated",
        data=_csv_text_safe(make_export(df_all)),
        file_name=f"BNB_payroll_consolidated_{stamp}.csv",
        mime="text/csv", use_container_width=True,
    )
with e2:
    st.download_button(
        "Filtered detail",
        data=_csv_text_safe(make_export(fdf)),
        file_name=f"BNB_payroll_detail_{stamp}.csv",
        mime="text/csv", use_container_width=True,
    )
with e3:
    sum_df = pd.DataFrame({
        "Metric": ["REG", "OT", "PRO", "VAC", "TOTAL", "Rows", "From", "To"],
        "Value":  [f"{reg_hrs:.2f}", f"{ot_hrs:.2f}", f"{pro_hrs:.2f}", f"{vac_hrs:.2f}",
                   f"{total_hrs:.2f}", f"{len(fdf)}",
                   start_date.strftime("%m/%d/%Y"), end_date.strftime("%m/%d/%Y")],
    })
    st.download_button(
        "KPI summary",
        data=sum_df.to_csv(index=False).encode("utf-8"),
        file_name=f"BNB_payroll_summary_{stamp}.csv",
        mime="text/csv", use_container_width=True,
    )
