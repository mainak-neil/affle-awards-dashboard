"""
Affle Awards Dashboard — Streamlit app backed by a Google Sheet.

Edit the Google Sheet -> the app picks up the change (auto every 5 min, or the
"Refresh data" button). No code changes needed for new awards, BUs or quarters.
"""
from __future__ import annotations

import base64
import io
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st

# ----------------------------------------------------------------------------
# Config
# ----------------------------------------------------------------------------
APP_DIR = Path(__file__).parent
LOCAL_FILE = APP_DIR / "awards_data_template.xlsx"
ASSETS = APP_DIR / "assets"
CACHE_TTL_SECONDS = 300  # how often the app re-reads the Google Sheet

st.set_page_config(page_title="Affle Awards Dashboard", page_icon="🏆", layout="wide")

BU_COLORS = {
    "appnext": "#0ea99b", "mdsp": "#ff7a4a", "mediasmart": "#7c6ff0",
    "newton": "#f2a53c", "revx": "#ef5da8", "ultra iris": "#3b8fd6", "jampp": "#26a0c9",
}
EXTRA_COLORS = ["#5bb85c", "#8d6e63", "#26a0c9", "#c2185b", "#7cb342", "#455a64"]
STATUS_COLORS = {"Declared": "#0ea99b", "Pending": "#f2a53c", "Upcoming": "#8a8f98"}
px.defaults.color_discrete_sequence = ["#0ea99b", "#ff7a4a", "#7c6ff0", "#f2a53c", "#ef5da8", "#3b8fd6", "#5bb85c"]
LOGO_FILES = {
    "affle": "affle.png",
    "appnext": "appnext.png", "mdsp": "mdsp.png", "mediasmart": "mediasmart.png",
    "newton": "newton.webp", "revx": "revx.webp", "ultra": "ultra.png", "jampp": "jampp.png",
}

# Canonical column name -> accepted spellings in the sheet (case-insensitive)
COLUMN_ALIASES = {
    "Award": ["award", "award name", "awards name", "award program"],
    "BU": ["bu", "business unit", "platform"],
    "Status": ["status", "result status"],
    "Submissions": ["submissions", "entries", "no. of submissions"],
    "Won": ["won", "awards won", "wins"],
    "Cost (USD)": ["cost (usd)", "cost", "cost usd", "spend", "spend (usd)", "fee (usd)"],
    "Submission Date": ["submission date", "submitted on", "due date", "deadline"],
    "Result Date": ["result date", "declared on", "result declared date", "announcement date"],
    "Quarter": ["quarter", "qtr"],
    "Case Studies Submitted": ["case studies submitted", "case studies", "submitted case studies"],
    "Case Studies Won": ["case studies won", "won case studies"],
    "Notes": ["notes", "remarks", "comments"],
}
REQUIRED = ["Award", "BU", "Status", "Submissions", "Won"]


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def secret(key: str, default=None):
    try:
        return st.secrets.get(key, default)
    except Exception:  # no secrets.toml present
        return default


def bu_color_map(bus) -> dict:
    out, extra = {}, iter(EXTRA_COLORS * 5)
    for bu in bus:
        out[bu] = BU_COLORS.get(str(bu).strip().lower()) or next(extra)
    return out


def logo_data_uri(name: str) -> str | None:
    key = next((k for k in LOGO_FILES if k in str(name).lower()), None)
    if not key:
        return None
    path = ASSETS / LOGO_FILES[key]
    if not path.exists():  # accept the logo in any common format, e.g. assets/jampp.svg
        path = next((ASSETS / f"{Path(LOGO_FILES[key]).stem}{ext}" for ext in (".png", ".webp", ".svg", ".jpg", ".jpeg")
                     if (ASSETS / f"{Path(LOGO_FILES[key]).stem}{ext}").exists()), None)
        if path is None:
            return None
    mime = {".webp": "image/webp", ".svg": "image/svg+xml", ".jpg": "image/jpeg", ".jpeg": "image/jpeg"}.get(path.suffix.lower(), "image/png")
    return f"data:{mime};base64,{base64.b64encode(path.read_bytes()).decode()}"


def sheet_id_from(url_or_id: str) -> str:
    m = re.search(r"/d/([a-zA-Z0-9_-]+)", url_or_id or "")
    return m.group(1) if m else (url_or_id or "").strip()


# ----------------------------------------------------------------------------
# Data loading
# ----------------------------------------------------------------------------
@st.cache_data(ttl=CACHE_TTL_SECONDS, show_spinner="Loading data from Google Sheets…")
def load_workbook(source: str) -> tuple[dict[str, pd.DataFrame], str]:
    """Return ({tab_name: DataFrame}, loaded_at). source = sheet URL/ID or '__local__'."""
    loaded_at = datetime.now().strftime("%d %b %Y, %H:%M")
    if source == "__local__":
        return pd.read_excel(LOCAL_FILE, sheet_name=None), loaded_at

    # "File -> Share -> Publish to web" link (…/spreadsheets/d/e/2PACX…/pubhtml)
    pub = re.search(r"/spreadsheets/d/e/([a-zA-Z0-9_-]+)", source)
    if pub:
        url = f"https://docs.google.com/spreadsheets/d/e/{pub.group(1)}/pub?output=xlsx"
        resp = requests.get(url, timeout=30)
        if resp.status_code != 200 or "text/html" in resp.headers.get("Content-Type", ""):
            raise PermissionError(
                "Couldn't read the published sheet. In Google Sheets check File → Share → "
                "Publish to web → 'Entire document' is published and 'Automatically republish' is on."
            )
        return pd.read_excel(io.BytesIO(resp.content), sheet_name=None), loaded_at

    sid = sheet_id_from(source)
    sa_info = secret("gcp_service_account")
    if sa_info:  # private sheet, shared with a service account
        import gspread

        gc = gspread.service_account_from_dict(dict(sa_info))
        sh = gc.open_by_key(sid)
        tabs = {}
        for ws in sh.worksheets():
            values = ws.get_all_values()
            if values:
                tabs[ws.title] = pd.DataFrame(values[1:], columns=values[0])
        return tabs, loaded_at

    # "Anyone with the link can view" sheet: download the whole workbook in one go
    url = f"https://docs.google.com/spreadsheets/d/{sid}/export?format=xlsx"
    resp = requests.get(url, timeout=30)
    if resp.status_code != 200 or "text/html" in resp.headers.get("Content-Type", ""):
        raise PermissionError(
            "Couldn't read the Google Sheet. Make sure it's shared as "
            "'Anyone with the link – Viewer', or set up a service account (see README)."
        )
    return pd.read_excel(io.BytesIO(resp.content), sheet_name=None), loaded_at


def find_tab(tabs: dict, name: str):
    for k, v in tabs.items():
        if k.strip().lower() == name.lower():
            return v
    return None


def read_settings(tabs: dict) -> dict:
    df = find_tab(tabs, "Settings")
    out = {"fx": 95.42, "fy_start": 4, "title": "Affle Awards Dashboard"}
    if df is None or df.shape[1] < 2:
        return out
    for _, r in df.iterrows():
        key, val = str(r.iloc[0]).strip().lower(), r.iloc[1]
        try:
            if key.startswith("fx"):
                out["fx"] = float(val)
            elif "fiscal" in key or "fy start" in key:
                out["fy_start"] = int(float(val))
            elif "title" in key and str(val).strip() and str(val) != "nan":
                out["title"] = str(val).strip()
        except (TypeError, ValueError):
            pass
    return out


def quarter_label(d: pd.Timestamp, fy_start: int) -> tuple[str, tuple]:
    q = (d.month - fy_start) % 12 // 3 + 1
    if fy_start == 1:
        return f"Q{q} {d.year}", (d.year, q)
    fy = d.year + (1 if d.month >= fy_start else 0)
    return f"Q{q} FY{str(fy)[-2:]}", (fy, q)


def quarter_sort_key(label: str) -> tuple:
    m = re.search(r"Q\s*([1-4])\D*?(\d{2,4})", str(label), re.I)
    if not m:
        return (9999, 9)
    year = int(m.group(2))
    return (year + 2000 if year < 100 else year, int(m.group(1)))


def normalise_status(s: str) -> str:
    s = str(s).strip().lower()
    if s.startswith(("declared", "result", "won", "lost", "closed")):
        return "Declared"
    if s.startswith(("upcoming", "planned", "to submit", "not submitted")):
        return "Upcoming"
    return "Pending" if s else "Pending"


def parse_date(value):
    """Parse one date cell: real dates, ISO text (2026-08-05) or day-first text (05/08/2026)."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return pd.NaT
    if isinstance(value, (pd.Timestamp, datetime)):
        return pd.Timestamp(value)
    s = str(value).strip()
    if not s or s.lower() in {"nan", "nat", "none", "-"}:
        return pd.NaT
    iso = bool(re.match(r"^\d{4}-\d{1,2}-\d{1,2}", s))
    return pd.to_datetime(s, errors="coerce", dayfirst=not iso)


MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
_MON = r"(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
_DATE_RES = [
    re.compile(r"(\d{1,2})(?:st|nd|rd|th)?\s*(?:of\s+)?" + _MON + r"\.?,?\s*(\d{4})", re.I),   # 5th January 2027
    re.compile(_MON + r"\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s*(\d{4})", re.I),                    # January 15, 2027
    re.compile(r"(\d{4})-(\d{1,2})-(\d{1,2})"),                                                   # 2027-01-15
    re.compile(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})"),                                           # 15/01/2027
]


def extract_dates(text) -> list:
    """All (label, date) pairs in a deadline cell, e.g.
    'Early Bird – 5th January 2027 | Extended – 10th February 2027' -> [('Early Bird', 5 Jan), ('Extended', 10 Feb)]."""
    if isinstance(text, (pd.Timestamp, datetime)):
        return [("", pd.Timestamp(text))]
    s = str(text or "")
    found = []
    for i, rx in enumerate(_DATE_RES):
        for m in rx.finditer(s):
            g = m.groups()
            try:
                if i == 0:
                    d = pd.Timestamp(int(g[2]), MONTHS[g[1][:3].lower()], int(g[0]))
                elif i == 1:
                    d = pd.Timestamp(int(g[2]), MONTHS[g[0][:3].lower()], int(g[1]))
                elif i == 2:
                    d = pd.Timestamp(int(g[0]), int(g[1]), int(g[2]))
                else:
                    d = pd.Timestamp(int(g[2]), int(g[1]), int(g[0]))
            except (ValueError, KeyError):
                continue
            if any(abs(m.start() - st) < 3 for st, _, _ in found):
                continue
            seg = re.split(r"[|;\n]", s[:m.start()])[-1]
            label = re.sub(r"(deadline|date)", "", seg, flags=re.I).strip(" –—-:,()").strip()
            found.append((m.start(), label.title() if label.islower() else label, d))
    return [(l, d) for _, l, d in sorted(found)]


def pick_deadline(text, today=None):
    """(date used for the countdown, note listing the other milestones)."""
    today = today or pd.Timestamp(datetime.now().date())
    ds = extract_dates(text)
    if not ds:
        d = parse_date(text)
        return d, ""
    future = [x for x in ds if x[1] >= today]
    main = future[0] if future else ds[-1]
    others = [f"{l or 'Also'} {d:%d %b %Y}" for l, d in ds if (l, d) != main]
    note = (f"{main[0]} · " if main[0] else "") + " · ".join(others)
    return main[1], note.strip(" ·")


def normalise_quarter(value, fy_start: int) -> str | None:
    """Turn whatever was typed in the Quarter column into 'Q1 FY27' (or 'Q1 2026').
    Accepts quarter text in many styles, or a date typed in the wrong column."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (pd.Timestamp, datetime)):
        return quarter_label(pd.Timestamp(value), fy_start)[0]
    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "nat", "-"}:
        return None
    m = re.search(r"\bQ(?:TR|UARTER)?\s*-?\s*([1-4])\b", s, re.I)
    if m:
        q = int(m.group(1))
        rest = s[:m.start()] + " " + s[m.end():]
        y = re.search(r"(\d{4}|\d{2})", rest)
        if not y:
            return f"Q{q}"
        yr = int(y.group(1))
        yr = yr + 2000 if yr < 100 else yr
        return f"Q{q} {yr}" if fy_start == 1 else f"Q{q} FY{str(yr)[-2:]}"
    d = parse_date(s)  # a date typed in the Quarter column
    if pd.notna(d):
        return quarter_label(d, fy_start)[0]
    return s


def clean_entries(raw: pd.DataFrame, fy_start: int) -> tuple[pd.DataFrame, list[str]]:
    df = raw.copy()
    lookup = {str(c).strip().lower(): c for c in df.columns}
    rename = {}
    for canon, aliases in COLUMN_ALIASES.items():
        for a in aliases:
            if a in lookup:
                rename[lookup[a]] = canon
                break
    df = df.rename(columns=rename)
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"The 'Entries' tab is missing column(s): {', '.join(missing)}")
    for c in COLUMN_ALIASES:
        if c not in df.columns:
            df[c] = None

    df["_q_raw"] = df["Quarter"]
    text_cols = ["Award", "BU", "Status", "Quarter", "Case Studies Submitted", "Case Studies Won", "Notes"]
    for c in text_cols:
        df[c] = df[c].fillna("").astype(str).str.strip().replace({"nan": "", "None": ""})
    df = df[df["Award"] != ""].copy()
    df["BU"] = df["BU"].replace("", "Unassigned")
    for c in ["Submissions", "Won", "Cost (USD)"]:
        df[c] = pd.to_numeric(
            df[c].astype(str).str.replace(r"[,$₹\s]", "", regex=True), errors="coerce"
        ).fillna(0)
    df["Status"] = df["Status"].map(normalise_status)
    sd = df["Submission Date"].map(pick_deadline)
    df["Deadline note"] = sd.map(lambda x: x[1])
    df["Submission Date"] = pd.to_datetime(sd.map(lambda x: x[0]), errors="coerce")
    if not pd.api.types.is_datetime64_any_dtype(df["Result Date"]):
        df["Result Date"] = pd.to_datetime(df["Result Date"].map(parse_date), errors="coerce")

    # Quarter: manual override > Result Date > Submission Date
    labels = []
    for _, r in df.iterrows():
        manual = normalise_quarter(r["_q_raw"], fy_start)
        if manual:
            labels.append(manual)
        elif pd.notna(r["Result Date"]):
            labels.append(quarter_label(r["Result Date"], fy_start)[0])
        elif pd.notna(r["Submission Date"]):
            labels.append(quarter_label(r["Submission Date"], fy_start)[0])
        else:
            labels.append("Unassigned")
    df["Quarter"] = labels
    df = df.drop(columns="_q_raw")

    warnings = []
    n_unq = int(((df["Quarter"] == "Unassigned") & (df["Status"] == "Declared")).sum())
    if n_unq:
        warnings.append(f"{n_unq} declared row(s) have no Result Date or Quarter, so they show as 'Unassigned' in quarterly views.")
    bad = df[df["Won"] > df["Submissions"]]
    if len(bad):
        warnings.append(f"{len(bad)} row(s) have more wins than submissions: " + ", ".join(bad["Award"].head(3)))
    n_cost = int(((df["Cost (USD)"] == 0) & (df["Status"] != "Upcoming") & (df["Submissions"] > 0)).sum())
    if n_cost:
        warnings.append(f"{n_cost} submitted row(s) have no cost entered, so spend totals are understated.")
    return df, warnings


def parse_case_studies(text: str) -> list[tuple[str, int]]:
    """'Kissht – 2, Redbus' -> [('Kissht', 2), ('Redbus', 1)]"""
    out = []
    if str(text or "").strip().lower() in {"", "0", "-", "–", "none", "na", "n/a", "nil", "nan", "no", "not won"}:
        return out
    for part in str(text or "").split(","):
        part = part.strip()
        if not part or part.lower() in {"0", "-", "–", "none", "na", "n/a", "nil"}:
            continue
        m = re.match(r"^(.*?)\s*[–—-]\s*(\d+)\s*$", part)
        out.append((m.group(1).strip(), int(m.group(2))) if m else (part, 1))
    return out



# ----------------------------------------------------------------------------
# Visual system
# ----------------------------------------------------------------------------
import html as _html
import plotly.io as pio

NAVY, INK, MUTED, LINE, GOLD = "#0E1A3A", "#1D2740", "#6A7389", "#E4E8EF", "#E8B44A"
pio.templates["affle"] = go.layout.Template(layout=dict(
    font=dict(family="DM Sans, Segoe UI, sans-serif", color=INK, size=12),
    colorway=["#0ea99b", "#ff7a4a", "#7c6ff0", "#f2a53c", "#ef5da8", "#3b8fd6", "#5bb85c"],
    plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)",
    xaxis=dict(showgrid=False, linecolor=LINE, ticks="", title=None),
    yaxis=dict(gridcolor="#EEF1F5", zeroline=False, ticks=""),
    hoverlabel=dict(bgcolor=NAVY, font=dict(color="white", family="DM Sans"), bordercolor=NAVY),
    barcornerradius=5,
    title=dict(font=dict(family="Sora, Segoe UI, Helvetica, Arial, sans-serif", size=15, color=NAVY, weight=700), x=0, xanchor="left"),
    legend=dict(orientation="h", yanchor="top", y=-0.14, x=0, title=None, font=dict(size=11)),
    margin=dict(l=8, r=8, t=44, b=8),
))
pio.templates.default = "plotly_white+affle"

st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@500;600;700;800&family=DM+Sans:opsz,wght@9..40,400;9..40,500;9..40,600;9..40,700&display=swap');
.stApp {font-family:'DM Sans', 'Segoe UI', sans-serif;
  background:
    radial-gradient(1100px 560px at 88% -8%, rgba(59,143,214,.24), rgba(59,143,214,0) 62%),
    radial-gradient(820px 480px at -4% 18%, rgba(14,169,155,.16), rgba(14,169,155,0) 60%),
    radial-gradient(900px 520px at 55% 108%, rgba(232,180,74,.14), rgba(232,180,74,0) 60%),
    linear-gradient(180deg, #EEF2F9 0%, #F5F7FB 40%, #F2F5FA 100%) !important;
  background-attachment:fixed !important;}
.stApp::before {content:""; position:fixed; inset:0; pointer-events:none; z-index:0;
  background-image:radial-gradient(rgba(14,26,58,.085) 1px, transparent 1.2px);
  background-size:22px 22px;
  -webkit-mask-image:linear-gradient(180deg, rgba(0,0,0,.9), rgba(0,0,0,.35) 55%, rgba(0,0,0,.15));
          mask-image:linear-gradient(180deg, rgba(0,0,0,.9), rgba(0,0,0,.35) 55%, rgba(0,0,0,.15));}
[data-testid="stAppViewContainer"], [data-testid="stMain"], .main {background:transparent !important;}
[data-testid="stMain"] {position:relative; z-index:1;}
[data-testid="stExpander"] details {background:#fff; border-radius:12px;}
.block-container {padding-top:1.4rem; max-width:1320px;}
h1,h2,h3,.sora {font-family:'Sora', 'Segoe UI', sans-serif !important; letter-spacing:-0.02em;}
header[data-testid="stHeader"] {background:transparent;}

/* cards = bordered containers */
div[data-testid="stLayoutWrapper"] > div[data-testid="stVerticalBlock"],
div[data-testid="stVerticalBlockBorderWrapper"] {
  background:#fff; border-color:#E4E8EF !important; border-radius:14px !important;
  box-shadow:0 1px 2px rgba(14,26,58,.04), 0 6px 18px rgba(14,26,58,.04);}

/* pill tabs */
.stTabs div[role="tablist"] {display:flex; gap:4px; background:#fff; padding:5px; border-radius:12px;
  border:1px solid #E4E8EF; overflow-x:auto;}
.stTabs [role="tab"] {height:38px; padding:0 16px !important; border-radius:9px; white-space:nowrap; margin:0 !important;}
.stTabs [role="tab"] p {font-weight:600; font-size:14px; color:#4A5470;}
.stTabs [role="tab"]:hover p {color:#0E1A3A;}
.stTabs [role="tab"][aria-selected="true"] {background:#0E1A3A;}
.stTabs [role="tab"][aria-selected="true"] p {color:#fff !important;}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"], .stTabs .react-aria-SelectionIndicator {display:none;}
.stTabs [role="tab"] {display:flex; align-items:center; cursor:pointer; transition:background .15s;}
.stTabs [data-baseweb="tab-panel"], .stTabs div[role="tabpanel"] {padding-top:18px;}

/* section titles */
.sec {font-family:'Sora',sans-serif; font-size:18px; font-weight:700; color:#0E1A3A; margin:6px 0 2px;}
.sec-sub {color:#6A7389; font-size:13px; margin-bottom:10px;}

/* sidebar */
section[data-testid="stSidebar"] {border-right:none !important;
  background:radial-gradient(140% 55% at 0% 0%, rgba(42,78,156,.55) 0%, rgba(42,78,156,0) 62%),
             radial-gradient(90% 40% at 100% 100%, rgba(14,169,155,.16) 0%, rgba(14,169,155,0) 70%),
             linear-gradient(180deg,#0E1A3A 0%,#0B1630 100%) !important;}
section[data-testid="stSidebar"]::before {content:""; position:absolute; inset:0 0 auto 0; height:3px; z-index:2;
  background:linear-gradient(90deg,#0ea99b,#E8B44A,#7c6ff0);}
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {color:#AEB8D0 !important; font-size:12.5px !important; font-weight:600 !important;}
section[data-testid="stSidebar"] div[data-baseweb="select"] > div {background:rgba(255,255,255,.055) !important;
  border:1px solid rgba(255,255,255,.12) !important; border-radius:11px !important; min-height:42px;
  transition:border-color .2s ease, box-shadow .2s ease, background .2s ease;}
section[data-testid="stSidebar"] div[data-baseweb="select"] > div:hover {border-color:rgba(14,169,155,.75) !important;
  background:rgba(255,255,255,.085) !important;}
section[data-testid="stSidebar"] div[data-baseweb="select"] > div:focus-within {border-color:#E8B44A !important;
  box-shadow:0 0 0 3px rgba(232,180,74,.18), 0 0 22px rgba(232,180,74,.12) !important;}
section[data-testid="stSidebar"] div[data-baseweb="select"] div, section[data-testid="stSidebar"] div[data-baseweb="select"] input {color:#C9D1E3 !important;}
section[data-testid="stSidebar"] div[data-baseweb="select"] svg {fill:#9FAAC4 !important; color:#9FAAC4 !important;}
section[data-testid="stSidebar"] span[data-baseweb="tag"] {background:#E8B44A !important; border-radius:999px !important;
  animation:sbPop .25s ease both;}
section[data-testid="stSidebar"] span[data-baseweb="tag"], section[data-testid="stSidebar"] span[data-baseweb="tag"] * {color:#0E1A3A !important; fill:#0E1A3A !important; font-weight:600;}
section[data-testid="stSidebar"] .stMultiSelect .react-aria-ComboBox > div[role="group"],
section[data-testid="stSidebar"] .stTextInput [data-testid="stTextInputRootElement"] {background:rgba(255,255,255,.055) !important;
  border:1px solid rgba(255,255,255,.12) !important; border-radius:11px !important; min-height:42px;
  transition:border-color .2s ease, box-shadow .2s ease, background .2s ease;}
section[data-testid="stSidebar"] .stMultiSelect .react-aria-ComboBox > div[role="group"]:hover,
section[data-testid="stSidebar"] .stTextInput [data-testid="stTextInputRootElement"]:hover {border-color:rgba(14,169,155,.75) !important; background:rgba(255,255,255,.085) !important;}
section[data-testid="stSidebar"] .stMultiSelect .react-aria-ComboBox > div[role="group"]:focus-within,
section[data-testid="stSidebar"] .stTextInput [data-testid="stTextInputRootElement"]:focus-within {border-color:#E8B44A !important;
  box-shadow:0 0 0 3px rgba(232,180,74,.18), 0 0 22px rgba(232,180,74,.12) !important;}
section[data-testid="stSidebar"] .stMultiSelect input, section[data-testid="stSidebar"] .stTextInput input {color:#E3E8F3 !important; background:transparent !important;}
section[data-testid="stSidebar"] .stMultiSelect input::placeholder, section[data-testid="stSidebar"] .stTextInput input::placeholder {color:#AEB8D0 !important; opacity:1;}
section[data-testid="stSidebar"] .stMultiSelect button svg {color:#AEB8D0 !important;}
section[data-testid="stSidebar"] .stMultiSelect [data-tag] {background:#E8B44A !important; border-radius:999px !important; animation:sbPop .25s ease both;}
section[data-testid="stSidebar"] .stMultiSelect [data-tag], section[data-testid="stSidebar"] .stMultiSelect [data-tag] * {color:#0E1A3A !important; font-weight:600;}
section[data-testid="stSidebar"] [data-testid="stTooltipIcon"] svg {color:#AEB8D0 !important;}
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button {background:rgba(255,255,255,.055) !important;
  border-color:rgba(255,255,255,.14) !important; transition:background .2s ease;}
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button p {color:#C9D1E3 !important; font-weight:600;}
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button[kind*="Active"],
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button[aria-checked="true"],
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button[aria-pressed="true"] {background:#E8B44A !important; border-color:#E8B44A !important;}
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button[kind*="Active"] p,
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button[aria-checked="true"] p,
section[data-testid="stSidebar"] [data-testid="stButtonGroup"] button[aria-pressed="true"] p {color:#0E1A3A !important;}
section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] {border:none !important; border-radius:11px !important;
  background:linear-gradient(135deg,#12B5A6,#0B8F84) !important; box-shadow:0 6px 18px rgba(14,169,155,.28);
  transition:transform .15s ease, box-shadow .15s ease;}
section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"]:hover {transform:translateY(-1px);
  box-shadow:0 10px 24px rgba(14,169,155,.38);}
section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] *, section[data-testid="stSidebar"] [data-testid="stBaseButton-secondary"] p {color:#fff !important; font-weight:600;}
section[data-testid="stSidebar"] [data-testid="stBaseButton-tertiary"] p, section[data-testid="stSidebar"] [data-testid="stBaseButton-tertiary"] span {color:#E8B44A !important; font-size:12.5px !important; font-weight:600;}
section[data-testid="stSidebar"] [data-testid="stBaseButton-tertiary"]:hover p {color:#FFD27A !important;}
section[data-testid="stSidebar"] hr {border-color:rgba(255,255,255,.1) !important;}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] svg, section[data-testid="stSidebar"] button[kind="header"] svg {fill:#AEB8D0 !important; color:#AEB8D0 !important;}
section[data-testid="stSidebar"] .st-key-nav_intel button {position:relative; overflow:hidden; border:none !important;
  min-height:48px; border-radius:12px !important; padding-right:54px !important;
  background:linear-gradient(110deg,#E8B44A 0%,#F6D27E 35%,#E8B44A 55%,#C98F22 100%) !important; background-size:220% 100% !important;
  box-shadow:0 0 0 1px rgba(255,226,150,.55), 0 8px 26px rgba(232,180,74,.38);
  animation:navShine 5s ease-in-out infinite, navGlow 2.6s ease-in-out infinite; transition:transform .15s ease;}
section[data-testid="stSidebar"] .st-key-nav_intel button:hover {transform:translateY(-1px) scale(1.01);}
section[data-testid="stSidebar"] .st-key-nav_intel button p, section[data-testid="stSidebar"] .st-key-nav_intel button span {color:#0E1A3A !important; font-weight:800 !important; font-size:14.5px !important; letter-spacing:.01em;}
section[data-testid="stSidebar"] .st-key-nav_intel button::after {content:"NEW"; position:absolute; right:10px; top:50%; transform:translateY(-50%);
  font-size:9.5px; font-weight:800; letter-spacing:.08em; color:#E8B44A; background:#0E1A3A; padding:2px 6px; border-radius:999px;}
section[data-testid="stSidebar"] .st-key-nav_qoq button {min-height:44px; border-radius:12px !important;
  background:rgba(255,255,255,.06) !important; border:1px solid rgba(124,111,240,.55) !important; transition:background .2s ease, border-color .2s ease;}
section[data-testid="stSidebar"] .st-key-nav_qoq button:hover {background:rgba(124,111,240,.18) !important; border-color:#A79CFF !important;}
section[data-testid="stSidebar"] .st-key-nav_qoq button p, section[data-testid="stSidebar"] .st-key-nav_qoq button span {color:#E3E8F3 !important; font-weight:700 !important;}
@keyframes navShine {0%,100%{background-position:100% 0} 50%{background-position:0% 0}}
@keyframes navGlow {0%,100%{box-shadow:0 0 0 1px rgba(255,226,150,.55), 0 6px 20px rgba(232,180,74,.30)} 50%{box-shadow:0 0 0 1px rgba(255,236,180,.9), 0 10px 32px rgba(232,180,74,.55)}}
section[data-testid="stSidebar"] .st-key-nav_rec button {min-height:44px; border-radius:12px !important;
  background:rgba(22,185,120,.10) !important; border:1.5px solid #2FCB8A !important; transition:all .2s;}
section[data-testid="stSidebar"] .st-key-nav_rec button:hover {background:rgba(22,185,120,.22) !important; transform:translateY(-1px);}
section[data-testid="stSidebar"] .st-key-nav_rec button p, section[data-testid="stSidebar"] .st-key-nav_rec button span {color:#E3F7EE !important; font-weight:700 !important;}
@media (prefers-reduced-motion: reduce){ section[data-testid="stSidebar"] .st-key-nav_intel button {animation:none;} }
.sb-brand {display:flex; align-items:center; gap:12px; padding:14px; margin:4px 0 18px; border-radius:14px;
  background:rgba(255,255,255,.05); border:1px solid rgba(255,255,255,.09);}
.sb-brand img {height:36px; border-radius:8px; box-shadow:0 0 0 1px rgba(255,255,255,.14), 0 6px 16px rgba(0,0,0,.25);}
.sb-brand b {display:block; font-family:'Sora','Segoe UI',sans-serif; font-size:15.5px; color:#fff; letter-spacing:-0.01em;}
.sb-brand span {display:flex; align-items:center; gap:6px; font-size:12px; color:#9FAAC4; margin-top:3px;}
.sb-dot {width:7px; height:7px; border-radius:50%; background:#3DDC97; display:inline-block; animation:sbPulse 2s infinite;}
.sb-sec {display:flex; align-items:center; justify-content:space-between; margin:0 0 6px;}
.sb-sec b {font-family:'Sora','Segoe UI',sans-serif; font-size:13px; color:#fff; letter-spacing:.01em;}
.sb-sec em {font-style:normal; font-size:11.5px; font-weight:600; color:#0E1A3A; background:#E8B44A; padding:2px 8px; border-radius:999px;}
.sb-sec em.off {background:rgba(255,255,255,.08); color:#9FAAC4;}
.sb-status {margin-top:6px; padding:12px 14px; border-radius:12px; background:rgba(255,255,255,.045);
  border:1px solid rgba(255,255,255,.08); font-size:12px; color:#9FAAC4; line-height:1.6;}
.sb-status .r {display:flex; align-items:center; gap:7px; color:#E3E8F3; font-weight:600; font-size:12.5px; margin-bottom:2px;}
@keyframes sbPulse {0%{box-shadow:0 0 0 0 rgba(61,220,151,.55)}70%{box-shadow:0 0 0 7px rgba(61,220,151,0)}100%{box-shadow:0 0 0 0 rgba(61,220,151,0)}}
@keyframes sbIn {from{opacity:0; transform:translateY(8px)} to{opacity:1; transform:none}}
@keyframes sbPop {from{transform:scale(.85); opacity:0} to{transform:scale(1); opacity:1}}
section[data-testid="stSidebar"] [data-testid="stElementContainer"] {animation:sbIn .5s cubic-bezier(.2,.8,.2,1) both;}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(2){animation-delay:.04s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(3){animation-delay:.08s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(4){animation-delay:.12s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(5){animation-delay:.16s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(6){animation-delay:.20s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(7){animation-delay:.24s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(8){animation-delay:.28s}
section[data-testid="stSidebar"] [data-testid="stElementContainer"]:nth-child(n+9){animation-delay:.32s}
@media (prefers-reduced-motion: reduce) {
  section[data-testid="stSidebar"] [data-testid="stElementContainer"], .sb-dot, section[data-testid="stSidebar"] span[data-baseweb="tag"] {animation:none !important;}}

/* metric (quarter compare) */
div[data-testid="stMetric"] {background:#fff; border:1px solid #E4E8EF; border-radius:12px; padding:12px 14px;}
div[data-testid="stMetricValue"] {font-family:'Sora',sans-serif; font-weight:700; color:#0E1A3A;}

/* status pill */
.pill {display:inline-block; padding:3px 10px; border-radius:999px; font-size:12px; font-weight:600;}
</style>
""",
    unsafe_allow_html=True,
)

COMMON_HTML_CSS = """
<style>
.kgrid {display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:10px; margin:2px 0 6px;}
.k {background:#fff; border:1px solid #E4E8EF; border-radius:12px; padding:13px 14px 12px; position:relative; overflow:hidden;}
.k::before {content:""; position:absolute; left:0; top:0; bottom:0; width:3px; background:var(--c,#0ea99b);}
.k .l {font-size:12.5px; color:#6A7389; font-weight:600;}
.k .v {font-family:'Sora',sans-serif; font-size:24px; font-weight:700; color:#0E1A3A; margin-top:4px; line-height:1.15; white-space:nowrap;}
.k .s {font-size:12px; color:#8A92A6; margin-top:3px;}
</style>
"""


def html_block(body: str, js: str = ""):
    """Render HTML (+ optional JS) without an iframe; falls back to static HTML."""
    if js:
        try:
            st.html(body + f"<script>{js}</script>", unsafe_allow_javascript=True)
            return
        except TypeError:  # older Streamlit without JS support
            pass
    st.html(body)


COUNT_UP_JS = """
(function(){
  if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  document.querySelectorAll('.cu:not([data-done])').forEach(function(el){
    el.dataset.done = '1';
    var to = parseFloat(el.dataset.to||'0'), dec = parseInt(el.dataset.dec||'0'),
        pre = el.dataset.pre||'', suf = el.dataset.suf||'', loc = el.dataset.loc||'en-US';
    var fmt = function(v){ return pre + v.toLocaleString(loc,{minimumFractionDigits:dec, maximumFractionDigits:dec}) + suf; };
    var t0 = performance.now(), dur = 1400;
    function step(t){ var p = Math.min(1,(t-t0)/dur), e = 1-Math.pow(1-p,3); el.textContent = fmt(to*e); if(p<1) requestAnimationFrame(step); }
    requestAnimationFrame(step);
  });
})();
"""


def esc(s) -> str:
    return _html.escape(str(s))


def cu(value: float, dec: int = 0, pre: str = "", suf: str = "", loc: str = "en-US") -> str:
    """A number that counts up on load; shows the final value if JS is unavailable."""
    final = f"{pre}{value:,.{dec}f}{suf}"
    return (f'<span class="cu" data-to="{value}" data-dec="{dec}" data-pre="{esc(pre)}" '
            f'data-suf="{esc(suf)}" data-loc="{loc}">{esc(final)}</span>')


def mini_cards(items):
    """items: list of (label, value_html, sub, color)."""
    cards = "".join(
        f'<div class="k" style="--c:{c}"><div class="l">{esc(l)}</div><div class="v">{v}</div>'
        f'<div class="s">{esc(s)}</div></div>' for l, v, s, c in items)
    html_block(COMMON_HTML_CSS + f'<div class="kgrid">{cards}</div>', COUNT_UP_JS)


def section(title: str, sub: str = ""):
    st.markdown(f'<div class="sec">{esc(title)}</div>' + (f'<div class="sec-sub">{esc(sub)}</div>' if sub else ""),
                unsafe_allow_html=True)


def how_to(md: str, label: str = "How to use", container=None):
    """Small ⓘ popover with usage notes."""
    host = container or st
    try:
        pop = host.popover(label, icon=":material/info:", type="tertiary")
    except TypeError:  # older Streamlit without popover type
        pop = host.popover(f"ⓘ {label}")
    with pop:
        st.markdown(md)


def go_to(tab: str, **state):
    st.session_state["main_tab"] = tab
    st.session_state["scroll_to_tabs"] = True
    for k, v in state.items():
        st.session_state[k] = v


def show_df(data, container=None, **kw):
    if isinstance(data, pd.DataFrame):
        data = data.copy()
        num = data.select_dtypes("number").columns
        data[num] = data[num].round(2)
    (container or st).dataframe(data, **kw)


def chart(fig, height=340, container=None):
    fig.update_layout(template="plotly_white+affle", height=height, legend_title_text=None,
                      paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)")
    fig.update_xaxes(title=None)
    (container or st).plotly_chart(fig, width="stretch", theme=None, config={"displaylogo": False})


def donut(labels, values, colors, title, center_big, center_small):
    fig = go.Figure(go.Pie(labels=labels, values=values, hole=0.68, sort=False,
                           marker=dict(colors=colors, line=dict(color="#fff", width=2)),
                           textinfo="none", hovertemplate="%{label}: %{value:,.0f} (%{percent})<extra></extra>"))
    fig.update_layout(title=title, showlegend=True,
                      annotations=[dict(text=f"<b style='font-size:22px'>{center_big}</b><br>"
                                              f"<span style='font-size:11px;color:{MUTED}'>{center_small}</span>",
                                        x=0.5, y=0.5, showarrow=False, font=dict(family="Sora, Segoe UI, Helvetica, Arial, sans-serif", color=NAVY))])
    return fig


def status_pill(status: str) -> str:
    bg = {"Declared": "#E3F6F3", "Pending": "#FDF1DE", "Upcoming": "#EEF0F4"}.get(status, "#EEF0F4")
    fg = {"Declared": "#0B7F74", "Pending": "#A86A0C", "Upcoming": "#59617A"}.get(status, "#59617A")
    return f'<span class="pill" style="background:{bg};color:{fg}">{esc(status)}</span>'


# ----------------------------------------------------------------------------
# Sidebar: data source + filters
# ----------------------------------------------------------------------------
default_sheet = secret("sheet_url", "")
with st.sidebar:
    logo_uri = logo_data_uri("affle")
    live_txt = "Live from Google Sheets" if default_sheet else "Connect your sheet"
    st.markdown(
        f'<div class="sb-brand">{f"<img src={chr(34)}{logo_uri}{chr(34)} alt={chr(34)}Affle{chr(34)}>" if logo_uri else ""}'
        f'<div><b>Awards dashboard</b><span><i class="sb-dot"></i>{live_txt}</span></div></div>',
        unsafe_allow_html=True)
    if default_sheet:
        source = default_sheet
    else:
        typed = st.text_input("Google Sheet link", placeholder="https://docs.google.com/spreadsheets/d/…",
                              help="Or set sheet_url in the app's Secrets.")
        source = typed.strip() or "__local__"
        if source == "__local__" and not LOCAL_FILE.exists():
            st.info("Add your Google Sheet link above, or set `sheet_url` in the app's Secrets.")
            st.stop()

try:
    tabs, loaded_at = load_workbook(source)
    settings = read_settings(tabs)
    entries_raw = find_tab(tabs, "Entries")
    if entries_raw is None:
        raise ValueError("No tab named 'Entries' found in the sheet.")
    df_all, data_warnings = clean_entries(entries_raw, settings["fy_start"])
except Exception as e:
    st.error(f"**Couldn't load the data.** {e}")
    st.stop()

quarters_all = sorted(df_all["Quarter"].unique(), key=quarter_sort_key)
NOT_A_BU = re.compile(r"interest|checking|^tbd$|unassigned|evaluat|planning|shortlist", re.I)  # stage words, not BUs
bus_all = sorted([b for b in df_all["BU"].unique() if not NOT_A_BU.search(str(b))], key=str.lower)
COLORS = bu_color_map(bus_all)


# ---- Region: from the sheet's "Region" tab (Award -> India / SEA), or a Region column in Entries
def norm_region(v) -> str:
    t = str(v or "").strip().lower()
    if not t or t in {"nan", "none", "-"}:
        return ""
    if t in {"in", "india", "ind"} or "india" in t:
        return "India"
    if t in {"global", "worldwide", "world", "international", "intl"} or "global" in t:
        return "Global"
    if any(k in t for k in ["sea", "south east", "southeast", "south-east", "indonesia", "malaysia", "singapore",
                            "thailand", "vietnam", "philippines"]):
        return "SEA"
    return str(v).strip()


region_map = {}
_rt = find_tab(tabs, "Region")
if _rt is not None and _rt.shape[1] >= 2:
    for a, r in zip(_rt.iloc[:, 0].astype(str), _rt.iloc[:, 1]):
        if a.strip() and a.strip().lower() != "nan" and norm_region(r):
            region_map[" ".join(a.split()).lower()] = norm_region(r)
_col = next((c for c in entries_raw.columns if str(c).strip().lower() == "region"), None)
_row_region = (entries_raw.loc[df_all.index, _col].map(norm_region) if _col is not None
               else pd.Series("", index=df_all.index))
df_all["Region"] = [rr or region_map.get(" ".join(a.split()).lower(), "") for a, rr in zip(df_all["Award"], _row_region)]
df_all["Region"] = df_all["Region"].replace("", "Not set")
_unset = sorted(df_all.loc[df_all["Region"] == "Not set", "Award"].unique())
if _unset:
    data_warnings.append(f"{len(_unset)} award(s) have no region in the Region tab: " + ", ".join(_unset[:4])
                         + ("…" if len(_unset) > 4 else "") + ". They are hidden when a Region filter is on.")
regions_all = ["India", "SEA", "Global"] + \
              sorted(r for r in set(df_all["Region"]) if r not in {"India", "SEA", "Global", "Not set"})



# ---- Partner recognitions: optional "Recognitions" tab (no entry, no cost; kept out of award metrics)
PARTNER_COLORS = {"appsflyer": "#0f9fe6", "singular": "#6b4ef6", "adjust": "#1e5bd8", "branch": "#0aa06e",
                  "kochava": "#f97316", "google": "#34a853", "meta": "#1877f2"}
REC_FIELDS = {  # canonical -> header keywords (first match wins)
    "Date": ["date", "announced", "period"], "BU": ["bu", "business unit"],
    "Partner": ["recognised by", "recognized by", "partner", "source"], "Programme": ["programme", "program", "index"],
    "Recognition": ["recognition", "rank", "tier"], "Type": ["type"], "Region": ["region"], "Link": ["link", "url"],
    "Notes": ["notes", "remarks"], "Show": ["show"], "QuarterTyped": ["quarter"],
}


def load_recognitions(tabs, fy_start, known_bus):
    t = find_tab(tabs, "Recognitions")
    if t is None or t.empty:
        return pd.DataFrame()
    t = t.copy().fillna("")
    cols = {}
    for c in t.columns:
        h = str(c).strip().lower()
        for k, keys in REC_FIELDS.items():
            if k not in cols and any(w == h or w in h for w in keys):
                if k == "Date" and "quarter" in h:
                    continue
                cols[k] = c
                break
    out = pd.DataFrame({k: (t[cols[k]] if k in cols else "") for k in REC_FIELDS})
    for k in REC_FIELDS:
        if k != "Date":
            out[k] = out[k].astype(str).str.strip().replace({"nan": "", "None": "", "NaT": ""})
    out = out[(out["Partner"] != "") | (out["Programme"] != "") | (out["Recognition"] != "")]
    out = out[~out["Show"].str.lower().isin(["no", "n", "hide", "false"])]
    if out.empty:
        return pd.DataFrame()
    lower = {b.lower(): b for b in known_bus}

    def canon_bu(b):
        x = " ".join(str(b).split())
        if not x:
            return "Not set"
        if x.lower() in lower:
            return lower[x.lower()]
        hit = next((v for k, v in lower.items() if k.startswith(x.lower()) or x.lower().startswith(k)), None)
        return hit or x

    out["BU"] = out["BU"].map(canon_bu)
    out["Region"] = out["Region"].map(norm_region).replace("", "Not set")
    nice = {"appsflyer": "AppsFlyer", "singular": "Singular", "adjust": "Adjust", "branch": "Branch",
            "kochava": "Kochava", "google": "Google", "meta": "Meta"}
    out["Partner"] = out["Partner"].map(lambda v: nice.get(v.lower().replace(" ", ""), v))
    out["Type"] = out["Type"].replace("", "Recognition")
    dates = out["Date"].map(parse_date)
    out["When"] = [d.strftime("%d %b %Y") if pd.notna(d) else str(raw).strip()
                   for d, raw in zip(dates, out["Date"])]
    out["Quarter"] = [quarter_label(d, fy_start)[0] if pd.notna(d) else (normalise_quarter(qt, fy_start) or "No date")
                      for d, qt in zip(dates, out["QuarterTyped"])]
    out["_d"] = dates
    rk = out["Recognition"].str.extract(r"#\s*(\d+)|top[\s-]*(\d+)|rank(?:ed)?\s*(\d+)", flags=re.I)
    out["_rank"] = pd.to_numeric(rk.bfill(axis=1).iloc[:, 0], errors="coerce")
    return out.sort_values("_d", ascending=False, na_position="last").reset_index(drop=True)


rec_all = load_recognitions(tabs, settings["fy_start"], bus_all)
if len(rec_all):
    quarters_all = sorted(set(quarters_all) | (set(rec_all["Quarter"]) - {"No date"}), key=quarter_sort_key)
    bus_all = sorted(set(bus_all) | (set(rec_all["BU"]) - {"Not set"}), key=str.lower)
    COLORS = bu_color_map(bus_all)

FILTER_KEYS = ("f_region", "f_quarter", "f_bu", "f_status", "f_award")


def _clear_filters():
    for k in FILTER_KEYS:
        st.session_state[k] = []


with st.sidebar:
    st.markdown('<div class="sb-sec"><b>Quick access</b></div>', unsafe_allow_html=True)
    st.button("Awards Intelligence", key="nav_intel", icon=":material/auto_awesome:", width="stretch",
              on_click=go_to, args=("✦ Intelligence",), help="Analyst engine: priorities, competitors, cost optimisation")
    st.button("Q-o-Q comparison", key="nav_qoq", icon=":material/compare_arrows:", width="stretch",
              on_click=go_to, args=("Quarters · Q-o-Q",), help="Every quarter compared with the one before")
    st.button("Partner recognitions", key="nav_rec", icon=":material/military_tech:", width="stretch",
              on_click=go_to, args=("🏅 Recognitions",), help="Rankings and badges from AppsFlyer, Singular and other partners")
    st.markdown('<div style="height:6px"></div>', unsafe_allow_html=True)
    n_active = sum(1 for k in FILTER_KEYS if st.session_state.get(k))
    st.markdown(f'<div class="sb-sec"><b>Filters</b><em class="{"" if n_active else "off"}">'
                f'{n_active if n_active else "None"} active</em></div>', unsafe_allow_html=True)
    f_region = st.multiselect("Region", regions_all, placeholder="All regions", key="f_region")
    f_quarter = st.multiselect("Quarter", quarters_all, placeholder="All quarters", key="f_quarter")
    f_bu = st.multiselect("Business unit", bus_all, placeholder="All business units", key="f_bu")
    f_status = st.multiselect("Status", ["Declared", "Pending", "Upcoming"], placeholder="All statuses", key="f_status")
    f_award = st.multiselect("Award", sorted(df_all["Award"].unique()), placeholder="All awards", key="f_award")
    if n_active:
        st.button("Clear all filters", type="tertiary", icon=":material/close:", on_click=_clear_filters)
    currency = st.segmented_control("Currency", ["US$", "₹"], default="US$") or "US$"
    st.divider()
    if st.button("Refresh data", icon=":material/refresh:", width="stretch"):
        load_workbook.clear()
        st.rerun()
    st.markdown(
        f'<div class="sb-status"><div class="r"><i class="sb-dot"></i>'
        f'{"Live Google Sheet" if source != "__local__" else "Sample file"}</div>'
        f'Last loaded {loaded_at}<br>Auto-refresh every {CACHE_TTL_SECONDS // 60} min</div>',
        unsafe_allow_html=True)

df = df_all.copy()
for col, sel in [("Region", f_region), ("Quarter", f_quarter), ("BU", f_bu), ("Status", f_status), ("Award", f_award)]:
    if sel:
        df = df[df[col].isin(sel)]

INR = currency == "₹"
FX = settings["fx"] if INR else 1.0
SYM = "₹" if INR else "$"
LOC = "en-IN" if INR else "en-US"


def money(v: float, decimals: int = 0) -> str:
    v = v * FX
    if INR:  # Indian digit grouping
        s = f"{abs(v):.{decimals}f}"
        whole, _, frac = s.partition(".")
        if len(whole) > 3:
            head, tail = whole[:-3], whole[-3:]
            head = ",".join([head[max(0, i - 2):i] for i in range(len(head), 0, -2)][::-1])
            whole = f"{head},{tail}"
        return f"{'-' if v < 0 else ''}₹{whole}{'.' + frac if frac else ''}"
    return f"${v:,.{decimals}f}"


if df.empty:
    st.info("No rows match the current filters. Clear a filter in the sidebar.")
    st.stop()

# ----------------------------------------------------------------------------
# Core numbers
# ----------------------------------------------------------------------------
declared = df[df["Status"] == "Declared"]
total_subs = int(df.loc[df["Status"] != "Upcoming", "Submissions"].sum())  # planned entries are not submissions yet
declared_subs = int(declared["Submissions"].sum())
won = int(df["Won"].sum())
spend = float(df["Cost (USD)"].sum())
declared_spend = float(declared["Cost (USD)"].sum())
win_rate = won / declared_subs if declared_subs else 0
cost_per_win = declared_spend / won if won else 0
pending_subs = int(df.loc[df.Status == "Pending", "Submissions"].sum())
participated = df[df["Status"] != "Upcoming"]
programs = participated["Award"].nunique()  # programs actually entered
upcoming_programs = df.loc[df["Status"] == "Upcoming", "Award"].nunique()

# ----------------------------------------------------------------------------
# Hero: headline sentence + animated podium of top BUs by wins
# ----------------------------------------------------------------------------
bu_wins = df.groupby("BU")["Won"].sum().sort_values(ascending=False)
top = [(b, int(w)) for b, w in bu_wins.items() if w > 0][:3]
order = [1, 0, 2] if len(top) == 3 else ([1, 0] if len(top) == 2 else [0])
medal = {0: GOLD, 1: "#C3CCD8", 2: "#C98A5A"}
max_w = max([w for _, w in top], default=1)
podium_cols = ""
for idx in order:
    if idx >= len(top):
        continue
    bu, w = top[idx]
    uri = logo_data_uri(bu)
    name = f'<img src="{uri}" alt="{esc(bu)}">' if uri else f"<span>{esc(bu)}</span>"
    h = 46 + 104 * (w / max_w)
    podium_cols += (
        f'<div class="pc{" first" if idx == 0 else ""}">{"<div class=beam></div>" if idx == 0 else ""}'
        f'<div class="pn">{name}</div><div class="pw">{cu(w)}</div>'
        f'<div class="pb" style="height:{h:.0f}px;--m:{medal[idx]};animation-delay:{0.15 * (2 - idx):.2f}s">'
        f'<i>{idx + 1}</i></div></div>')
SPARKS = "".join(f'<i class="spk" style="left:{x}%;animation-delay:{d}s;animation-duration:{t}s;--s:{z}px"></i>'
                 for x, d, t, z in [(12, 0, 5.5, 4), (24, 1.8, 6.5, 3), (38, 3.2, 5, 5), (47, .8, 7, 3), (55, 2.6, 6, 4),
                                    (63, 4.1, 5.8, 3), (74, 1.2, 6.8, 5), (86, 3.6, 5.4, 3)])
podium = (f'<div class="podium">{SPARKS}<div class="pt">Most awards won</div><div class="prow">{podium_cols}</div></div>'
          if top else "")

TODAY = pd.Timestamp(datetime.now().date())


def deadline_text(d):
    """(short countdown, date string, days) for an upcoming deadline."""
    if pd.isna(d):
        return "No deadline set", "", None
    days = (d - TODAY).days
    when = ("Due today" if days == 0 else f"Due in {days} day{'s' if days != 1 else ''}" if days > 0
            else f"Deadline passed {-days} day{'s' if days != -1 else ''} ago")
    return when, d.strftime("%d %b %Y"), days


def upcoming_owner(bus_values) -> str:
    """'Status: Interest Checking' for stage words, 'BU: mediasmart, Newton' for real BUs."""
    vals = sorted({str(b).strip() for b in bus_values if str(b).strip()}, key=str.lower)
    txt = ", ".join(vals)
    if not txt or txt.upper() in {"TBD", "UNASSIGNED"}:
        return "BUs to be confirmed"
    if re.search(r"interest|checking|tbd|evaluat|planning|shortlist", txt, re.I):
        return f"Status: {txt}"
    return f"BU: {txt}"


def deadline_note(g) -> str:
    notes = [n for n in g.get("Deadline note", pd.Series(dtype=str)) if n]
    return notes[0] if notes else ""


def upcoming_cards(up: pd.DataFrame) -> str:
    cards = ""
    for award, g in up.groupby("Award"):
        when, date_s, days = deadline_text(g["Submission Date"].min())
        note = "; ".join(sorted({n for n in g["Notes"] if n}))
        owner = upcoming_owner(g["BU"].unique())
        dnote = deadline_note(g)
        color = "#ef5da8" if (days is not None and days < 0) else "#f2a53c"
        planned = int(g["Submissions"].sum())
        when = when + (f" · {planned} planned entr{'y' if planned == 1 else 'ies'}" if planned else "")
        cards += (f'<div class="k" style="--c:{color}"><div class="l">{esc(when)}</div>'
                  f'<div class="v" style="font-size:16px;white-space:normal">{esc(award)}</div>'
                  f'<div class="s">{esc(date_s) + " · " if date_s else ""}{esc(dnote) + " · " if dnote else ""}{esc(owner)}'
                  f'{" · " + esc(note) if note else ""}</div></div>')
    return (COMMON_HTML_CSS + '<style>.kgrid-wide{grid-template-columns:repeat(auto-fit,minmax(260px,1fr));}</style>'
            + f'<div class="kgrid kgrid-wide">{cards}</div>')


upcoming_df = df[df["Status"] == "Upcoming"]
only_upcoming = (not df.empty) and bool((df["Status"] == "Upcoming").all())
if only_upcoming:
    _nd = upcoming_df["Submission Date"].dropna()
    next_row = upcoming_df.loc[_nd.idxmin()] if len(_nd) else upcoming_df.iloc[0]
    nx_when, nx_date, nx_days = deadline_text(next_row["Submission Date"])
    nx_bus = ", ".join(sorted(upcoming_df["BU"].unique()))
    nx_bus = "To be confirmed" if nx_bus.upper() in {"TBD", "UNASSIGNED"} else nx_bus

if declared_subs:
    lede = f"{cu(won)} awards won from {cu(declared_subs)} declared entries"
elif total_subs:
    lede = f"{cu(total_subs)} submissions awaiting results"
elif only_upcoming:
    lede = f"{cu(upcoming_programs)} upcoming award program{'s' if upcoming_programs != 1 else ''}"
else:
    lede = "No entries match these filters"

planned_n = int(upcoming_df["Submissions"].sum())
if only_upcoming:
    hero_stats = (f'<div><span class="hsv">{esc(nx_date or "Not set")}</span><span class="hsl">next deadline</span></div>'
                  f'<div><span class="hsv">{esc(nx_bus)}</span><span class="hsl">business units</span></div>'
                  f'<div><span class="hsv">{cu(planned_n)}</span><span class="hsl">planned entr{"y" if planned_n == 1 else "ies"}</span></div>')
    overdue = nx_days is not None and nx_days < 0
    big = "–" if nx_days is None else str(abs(nx_days))
    unit = ("no date in the sheet" if nx_days is None else "days overdue" if overdue
            else "days to go" if nx_days != 1 else "day to go")
    podium = (f'<div class="nxp{" late" if overdue else ""}"><div class="pt">Next deadline</div>'
              f'<div class="nx-big">{big}</div><div class="nx-unit">{unit}</div>'
              f'<div class="nx-name">{esc(next_row["Award"])}</div>'
              f'{"<div class=nx-tip>Submitted already? Change its Status to Pending in the sheet.</div>" if overdue else ""}</div>')
else:
    _up_txt = f" · {upcoming_programs} upcoming" if upcoming_programs else ""
    hero_stats = (
        f'<div><span class="hsv">{cu(win_rate * 100, 0, suf="%")}</span><span class="hsl">win rate on declared</span></div>'
        f'<div><span class="hsv">{cu(spend * FX, 0, pre=SYM, loc=LOC)}</span><span class="hsl">total spend</span></div>'
        f'<div><span class="hsv">{cu(cost_per_win * FX, 0, pre=SYM, loc=LOC)}</span><span class="hsl">cost per award won</span></div>'
        f'<div><span class="hsv">{cu(programs)}</span><span class="hsl">award programs entered{_up_txt}</span></div>')
hero = f"""
<style>
.hero {{position:relative; display:grid; grid-template-columns:minmax(0,1.35fr) minmax(0,1fr); gap:28px;
  background:radial-gradient(120% 140% at 100% 0%, #1F3A75 0%, #0E1A3A 55%, #0A132B 100%);
  border-radius:18px; padding:26px 30px 0; color:#fff; overflow:hidden; margin-bottom:14px;}}
.hero::after {{content:""; position:absolute; inset:-40px; pointer-events:none;
  background:repeating-linear-gradient(115deg, rgba(255,255,255,.028) 0 2px, transparent 2px 22px);
  animation:drift 38s linear infinite;}}
@keyframes drift {{from{{transform:translateX(0)}} to{{transform:translateX(-46px)}}}}
.aur {{position:absolute; border-radius:50%; filter:blur(60px); pointer-events:none; z-index:0; opacity:.55;}}
.a1 {{width:420px; height:420px; background:#2F63D6; top:-180px; right:8%; animation:floatA 16s ease-in-out infinite alternate;}}
.a2 {{width:340px; height:340px; background:#0ea99b; bottom:-200px; left:-60px; opacity:.32; animation:floatB 19s ease-in-out infinite alternate;}}
.a3 {{width:260px; height:260px; background:#7c6ff0; top:20%; left:42%; opacity:.22; animation:floatA 22s ease-in-out infinite alternate-reverse;}}
@keyframes floatA {{0%{{transform:translate(0,0) scale(1)}} 100%{{transform:translate(-70px,50px) scale(1.15)}}}}
@keyframes floatB {{0%{{transform:translate(0,0) scale(1)}} 100%{{transform:translate(90px,-40px) scale(1.1)}}}}
.hl {{padding-bottom:24px; position:relative; z-index:1;}}
.live {{display:inline-flex; align-items:center; gap:7px; font-size:12px; color:#B9C3DA;
  background:rgba(255,255,255,.07); border:1px solid rgba(255,255,255,.1); padding:4px 10px; border-radius:999px;}}
.live i {{width:7px; height:7px; border-radius:50%; background:#3DDC97; box-shadow:0 0 0 0 rgba(61,220,151,.6);
  animation:pulse 2s infinite;}}
@keyframes pulse {{0%{{box-shadow:0 0 0 0 rgba(61,220,151,.55)}}70%{{box-shadow:0 0 0 8px rgba(61,220,151,0)}}100%{{box-shadow:0 0 0 0 rgba(61,220,151,0)}}}}
.ht {{font-family:'Sora',sans-serif; font-size:15px; font-weight:600; color:#B9C3DA; margin:16px 0 6px;}}
.hh {{font-family:'Sora',sans-serif; font-size:clamp(26px,3.1vw,40px); font-weight:700; line-height:1.15;
  letter-spacing:-0.025em; margin:0; max-width:22ch;}}
.hh .cu {{color:{GOLD}; background:linear-gradient(100deg, {GOLD} 0%, {GOLD} 38%, #FFF0C8 50%, {GOLD} 62%, {GOLD} 100%);
  background-size:250% 100%; background-position:100% 0; -webkit-background-clip:text; background-clip:text;
  -webkit-text-fill-color:transparent; animation:shimmer 6s ease-in-out 1.8s infinite;}}
@keyframes shimmer {{0%{{background-position:100% 0}} 35%{{background-position:0% 0}} 100%{{background-position:0% 0}}}}
.hs > div {{animation:fadeUp .7s cubic-bezier(.2,.8,.2,1) both;}}
.hs > div:nth-child(1){{animation-delay:.35s}} .hs > div:nth-child(2){{animation-delay:.47s}}
.hs > div:nth-child(3){{animation-delay:.59s}} .hs > div:nth-child(4){{animation-delay:.71s}}
@keyframes fadeUp {{from{{opacity:0; transform:translateY(10px)}} to{{opacity:1; transform:none}}}}
.hs {{display:flex; flex-wrap:wrap; gap:26px; margin-top:22px;}}
.hsv {{display:block; font-family:'Sora','Segoe UI',sans-serif; font-size:24px; font-weight:700; color:#fff; line-height:1.2;}}
.hsl {{display:block; font-size:12.5px; color:#9FAAC4; margin-top:2px;}}
.podium {{position:relative; z-index:1; display:flex; flex-direction:column; justify-content:flex-end;}}
.pt {{font-size:12.5px; color:#9FAAC4; text-align:center; margin-bottom:10px;}}
.prow {{display:flex; align-items:flex-end; justify-content:center; gap:12px;}}
.pc {{flex:1; max-width:150px; display:flex; flex-direction:column; align-items:center; position:relative;}}
.beam {{position:absolute; left:50%; top:-70px; width:190%; height:calc(100% + 70px); transform:translateX(-50%);
  pointer-events:none; z-index:0;
  background:conic-gradient(from 155deg at 50% 0%, transparent 0deg, rgba(232,180,74,.22) 14deg,
             rgba(255,236,190,.42) 25deg, rgba(232,180,74,.22) 36deg, transparent 50deg);
  -webkit-mask:linear-gradient(180deg, #000 0%, #000 55%, transparent 100%);
          mask:linear-gradient(180deg, #000 0%, #000 55%, transparent 100%);
  animation:beam 4.5s ease-in-out infinite;}}
.pc.first .pn, .pc.first .pw, .pc.first .pb {{position:relative; z-index:1;}}
.pc.first .pb {{box-shadow:0 -12px 40px rgba(232,180,74,.18), inset 0 1px 0 rgba(255,255,255,.18);}}
.pc.first .pb i {{box-shadow:0 0 0 0 rgba(232,180,74,.6); animation:medal 2.8s ease-in-out 1.2s infinite;}}
@keyframes beam {{0%,100%{{opacity:.55}} 50%{{opacity:1}}}}
@keyframes medal {{0%{{box-shadow:0 0 0 0 rgba(232,180,74,.55)}} 70%{{box-shadow:0 0 0 10px rgba(232,180,74,0)}} 100%{{box-shadow:0 0 0 0 rgba(232,180,74,0)}}}}
.spk {{position:absolute; bottom:0; width:var(--s); height:var(--s); border-radius:50%; z-index:0; pointer-events:none;
  background:#FFE3A1; box-shadow:0 0 8px 2px rgba(232,180,74,.55); opacity:0; animation:rise2 6s ease-in infinite;}}
@keyframes rise2 {{0%{{transform:translateY(0) scale(.6); opacity:0}} 15%{{opacity:.9}} 80%{{opacity:.6}}
  100%{{transform:translateY(-230px) translateX(14px) scale(1.1); opacity:0}}}}
.pn {{height:30px; display:flex; align-items:center;}}
.pn img {{max-height:22px; max-width:110px;}}
.pn span {{font-weight:600; font-size:13px;}}
.pw {{font-family:'Sora',sans-serif; font-size:26px; font-weight:700; margin:2px 0 8px;}}
.pb {{width:100%; border-radius:10px 10px 0 0; position:relative; transform-origin:bottom;
  background:linear-gradient(180deg, rgba(255,255,255,.16), rgba(255,255,255,.05));
  border:1px solid rgba(255,255,255,.14); border-bottom:none; animation:rise .9s cubic-bezier(.2,.8,.2,1) both;}}
.pb i {{position:absolute; top:10px; left:50%; transform:translateX(-50%); width:26px; height:26px; border-radius:50%;
  background:var(--m); color:#0E1A3A; font-style:normal; font-weight:800; font-size:13px;
  display:flex; align-items:center; justify-content:center; font-family:'Sora',sans-serif;}}
.nxp {{position:relative; z-index:1; align-self:center; justify-self:center; text-align:center; padding:22px 26px 24px;
  margin-bottom:24px; border-radius:18px; background:rgba(255,255,255,.06); border:1px solid rgba(255,255,255,.12);
  min-width:240px; max-width:340px; animation:fadeUp .8s cubic-bezier(.2,.8,.2,1) .2s both;}}
.nxp .pt {{margin-bottom:6px;}}
.nx-big {{font-family:'Sora','Segoe UI',sans-serif; font-size:64px; font-weight:700; line-height:1; color:{GOLD};}}
.nxp.late .nx-big {{color:#FF8FB8;}}
.nx-unit {{font-size:13px; color:#C3CCE0; margin-top:4px;}}
.nx-name {{font-family:'Sora','Segoe UI',sans-serif; font-size:15px; font-weight:600; color:#fff; margin-top:14px; line-height:1.3;}}
.nx-tip {{font-size:12px; color:#AEB8D0; margin-top:10px; padding-top:10px; border-top:1px solid rgba(255,255,255,.1);}}
@keyframes rise {{from {{transform:scaleY(0); opacity:.3;}} to {{transform:scaleY(1); opacity:1;}}}}
@media (prefers-reduced-motion: reduce) {{ .pb, .live i, .aur, .hero::after, .hh .cu, .hs > div, .beam, .spk,
  .pc.first .pb i {{animation:none !important;}} .spk {{display:none;}} .hh .cu {{background-position:0 0;}} }}
@media (max-width: 760px) {{ .hero {{grid-template-columns:1fr; padding:22px 20px 0;}} }}
</style>
<div class="hero">
  <div class="aur a1"></div><div class="aur a2"></div><div class="aur a3"></div>
  <div class="hl">
    <span class="live"><i></i>{'Live from Google Sheets' if source != '__local__' else 'Sample data'} · as of {datetime.now():%d %b %Y}</span>
    <div class="ht">{esc(settings['title'])}</div>
    <h1 class="hh">{lede}</h1>
    <div class="hs">{hero_stats}</div>
  </div>
  {podium}
</div>
"""
html_block(hero, COUNT_UP_JS)

# ---- KPI strip: icon + animated mini-visual per card --------------------------------
KPI_CSS = """
<style>
.kx {display:grid; grid-template-columns:repeat(6,minmax(0,1fr)); gap:12px; margin:2px 0 8px;}
@media (max-width:1560px){ .kx {grid-template-columns:repeat(3,minmax(0,1fr));} }
@media (max-width:760px){ .kx {grid-template-columns:repeat(2,minmax(0,1fr));} }
.kc {position:relative; background:#fff; border:1px solid #E4E8EF; border-radius:16px; padding:15px 16px 14px;
  overflow:hidden; display:flex; flex-direction:column; min-height:168px;
  box-shadow:0 1px 2px rgba(14,26,58,.04), 0 8px 22px rgba(14,26,58,.05);
  transition:transform .22s ease, box-shadow .22s ease, border-color .22s ease;
  animation:kIn .6s cubic-bezier(.2,.8,.2,1) both;}
.kc:nth-child(2){animation-delay:.05s}.kc:nth-child(3){animation-delay:.1s}.kc:nth-child(4){animation-delay:.15s}
.kc:nth-child(5){animation-delay:.2s}.kc:nth-child(6){animation-delay:.25s}
.kc::before {content:""; position:absolute; inset:0 0 auto 0; height:3px;
  background:linear-gradient(90deg, var(--c), color-mix(in srgb, var(--c) 30%, transparent));}
.kc::after {content:""; position:absolute; top:0; bottom:0; left:-60%; width:45%; pointer-events:none;
  background:linear-gradient(105deg, transparent, rgba(255,255,255,.65), transparent); transform:skewX(-18deg); opacity:0;}
.kc:hover {transform:translateY(-4px); border-color:color-mix(in srgb, var(--c) 40%, #E4E8EF);
  box-shadow:0 18px 36px color-mix(in srgb, var(--c) 18%, rgba(14,26,58,.08));}
.kc:hover::after {animation:kShine .9s ease;}
.kt {display:flex; align-items:center; gap:10px;}
.ki {width:34px; height:34px; border-radius:10px; flex:none; display:flex; align-items:center; justify-content:center;
  background:color-mix(in srgb, var(--c) 13%, #fff); color:var(--c);}
.ki img {width:18px; height:18px; display:block;}
.kl {font-size:13px; font-weight:600; color:#4A5470; line-height:1.25;}
.kv-row {display:flex; align-items:center; justify-content:space-between; gap:8px; margin-top:12px;}
.kv {font-family:'Sora','Segoe UI',sans-serif; font-size:29px; font-weight:700; color:#0E1A3A; line-height:1.05;
  letter-spacing:-0.02em; white-space:nowrap;}
.ks {font-size:12px; color:#6A7389; margin-top:4px;}
.kz {margin-top:auto; padding-top:12px;}
.seg {display:flex; height:7px; border-radius:99px; overflow:hidden; background:#EEF1F5; gap:2px;}
.seg i {display:block; height:100%; transform-origin:left; animation:kGrow 1.1s cubic-bezier(.2,.8,.2,1) both;}
.seg i:first-child {border-radius:99px 0 0 99px;} .seg i:last-child {border-radius:0 99px 99px 0;}
.kleg {display:flex; flex-wrap:wrap; gap:4px 10px; margin-top:7px; font-size:11.5px; color:#6A7389;}
.kleg span {display:inline-flex; align-items:center; gap:5px; white-space:nowrap;}
.kleg b {width:7px; height:7px; border-radius:50%; display:inline-block;}
.ring {width:54px; height:54px; flex:none; position:relative; border-radius:50%; 
  background:conic-gradient(var(--c) calc(var(--p) * 1%), #EEF1F5 0);
  -webkit-mask:radial-gradient(farthest-side, transparent calc(100% - 7px), #000 calc(100% - 6px));
          mask:radial-gradient(farthest-side, transparent calc(100% - 7px), #000 calc(100% - 6px));
  animation:kRing 1.4s cubic-bezier(.2,.8,.2,1) .3s both;}
.ring-wrap {position:relative; width:54px; height:54px; flex:none;}
.ring-wrap span {position:absolute; inset:0; display:flex; align-items:center; justify-content:center;
  font-family:'Sora','Segoe UI',sans-serif; font-size:12px; font-weight:700; color:#0E1A3A;}
.dots {display:flex; gap:6px; align-items:center;}
.dots i {width:10px; height:10px; border-radius:50%; background:var(--c); animation:kBlink 2.4s ease-in-out infinite;}
.dots i:nth-child(2){animation-delay:.3s}.dots i:nth-child(3){animation-delay:.6s}.dots i:nth-child(4){animation-delay:.9s}
.dots i:nth-child(5){animation-delay:1.2s}.dots i:nth-child(n+6){animation-delay:1.5s}
.alt {display:flex; align-items:center; justify-content:space-between; font-size:12px; color:#6A7389;
  background:#F6F7FB; border-radius:9px; padding:7px 10px;}
.alt b {color:#0E1A3A; font-weight:700; font-variant-numeric:tabular-nums;}
@keyframes kIn {from{opacity:0; transform:translateY(10px)} to{opacity:1; transform:none}}
@keyframes kGrow {from{transform:scaleX(0)} to{transform:scaleX(1)}}
@keyframes kRing {from{transform:rotate(-120deg) scale(.6); opacity:0} to{transform:none; opacity:1}}
@keyframes kShine {from{left:-60%; opacity:1} to{left:130%; opacity:1}}
@keyframes kBlink {0%,100%{opacity:1} 50%{opacity:.35}}
@media (prefers-reduced-motion: reduce){ .kc,.seg i,.ring,.dots i,.kc:hover::after {animation:none !important;} .kc:hover{transform:none;} }
</style>
"""

KPI_ICONS = {
    "send": '<path d="M22 2 11 13"/><path d="M22 2 15 22l-4-9-9-4 20-7z"/>',
    "check": '<circle cx="12" cy="12" r="9"/><path d="m8.5 12.5 2.5 2.5 4.5-5"/>',
    "trophy": '<path d="M8 21h8M12 17v4M7 4h10v5a5 5 0 0 1-10 0V4z"/><path d="M17 5h3v2a3 3 0 0 1-3 3M7 5H4v2a3 3 0 0 0 3 3"/>',
    "clock": '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    "wallet": '<rect x="2.5" y="6" width="19" height="13" rx="2.5"/><path d="M16 12.5h2M2.5 10h19"/>',
    "target": '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.2"/>',
}


def kpi_icon(name: str, color: str = "#0E1A3A") -> str:
    """Icon as an <img> data URI (Streamlit's HTML sanitiser drops inline <svg>)."""
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="{color}" '
           f'stroke-width="2" stroke-linecap="round" stroke-linejoin="round">{KPI_ICONS[name]}</svg>')
    return f'<img alt="" src="data:image/svg+xml;base64,{base64.b64encode(svg.encode()).decode()}">'


def seg_bar(parts):
    """parts: list of (value, color, label). Renders an animated segmented bar + legend."""
    tot = sum(v for v, _, _ in parts) or 1
    bars = "".join(f'<i style="width:{v / tot * 100:.2f}%;background:{c};animation-delay:{0.25 + i * 0.12:.2f}s" '
                   f'title="{esc(l)}"></i>' for i, (v, c, l) in enumerate(parts) if v > 0)
    return f'<div class="seg">{bars}</div>'


def kpi_card(color, icon, label, value_html, sub, viz="", side=""):
    return (f'<div class="kc" style="--c:{color}"><div class="kt"><span class="ki">{kpi_icon(icon, color)}</span>'
            f'<span class="kl">{esc(label)}</span></div>'
            f'<div class="kv-row"><div><div class="kv">{value_html}</div><div class="ks">{esc(sub)}</div></div>{side}</div>'
            f'<div class="kz">{viz}</div></div>')


upcoming_subs_n = df.loc[df.Status == "Upcoming", "Award"].nunique()
pending_programs = df.loc[df.Status == "Pending", "Award"].nunique()
declared_share = declared_subs / total_subs if total_subs else 0
bu_spend = df.groupby("BU")["Cost (USD)"].sum().sort_values(ascending=False)
bu_spend = bu_spend[bu_spend > 0]
top_bu = bu_spend.index[0] if len(bu_spend) else None
per_entry = spend / total_subs if total_subs else 0
undeclared_spend = spend - declared_spend          # pending + upcoming entries
all_in_cost_per_win = spend / won if won else 0     # declared + not declared spend ÷ wins
alt_cost = (f"₹{cost_per_win * settings['fx']:,.0f}" if not INR else f"${cost_per_win:,.2f}")

cards = [
    kpi_card("#0ea99b", "send", "Total submissions", cu(total_subs), f"{programs} programs entered",
             seg_bar([(declared_subs, "#0ea99b", "Declared"), (pending_subs, "#f2a53c", "Pending")])
             + f'<div class="kleg"><span><b style="background:#0ea99b"></b>{declared_subs} declared</span>'
               f'<span><b style="background:#f2a53c"></b>{pending_subs} pending</span></div>'),
    kpi_card("#3b8fd6", "check", "Results declared", cu(declared_subs), f"{declared['Award'].nunique()} programs",
             seg_bar([(declared_subs, "#3b8fd6", "Declared"), (total_subs - declared_subs, "#E4E8EF", "Not yet")])
             + f'<div class="kleg"><span>{declared_share:.0%} of all entries have results</span></div>'),
    kpi_card(GOLD, "trophy", "Awards won", cu(won), f"{win_rate:.0%} win rate",
             f'<div class="kleg"><span><b style="background:{GOLD}"></b>{won} won</span>'
             f'<span><b style="background:#D5DBE5"></b>{max(declared_subs - won, 0)} not won</span></div>',
             side=(f'<div class="ring-wrap"><div class="ring" style="--p:{win_rate * 100:.1f}"></div>'
                   f'<span>{win_rate:.0%}</span></div>')),
    kpi_card("#f2a53c", "clock", "Pending results", cu(pending_subs),
             f"{pending_programs} program{'s' if pending_programs != 1 else ''} awaiting",
             f'<div class="dots">{"".join("<i></i>" for _ in range(min(pending_programs, 8)))}</div>'
             f'<div class="kleg"><span>{upcoming_subs_n} upcoming program{"s" if upcoming_subs_n != 1 else ""}</span></div>'),
    kpi_card("#7c6ff0", "wallet", "Total spend", cu(spend * FX, 0, pre=SYM, loc=LOC),
             "declared + not declared",
             seg_bar([(declared_spend, "#7c6ff0", "Declared"), (undeclared_spend, "#C9C2FA", "Not declared")])
             + f'<div class="kleg"><span><b style="background:#7c6ff0"></b>Declared {money(declared_spend)}</span>'
               f'<span><b style="background:#C9C2FA"></b>Not declared {money(undeclared_spend)}</span></div>'),
    kpi_card("#ef5da8", "target", "Cost per award won", cu(cost_per_win * FX, 2, pre=SYM, loc=LOC),
             "declared spend ÷ wins",
             f'<div class="alt"><span>All spend ÷ wins</span><b>{money(all_in_cost_per_win, 2)}</b></div>'
             f'<div class="alt" style="margin-top:6px"><span>Per entry</span><b>{money(per_entry, 0)}</b></div>'),
]
if only_upcoming:
    section("Upcoming award programs", "Not submitted yet, so planned entries don’t count towards submissions, wins or spend")
    html_block(upcoming_cards(upcoming_df))
    st.info("Charts and tables appear once entries are submitted. To see them, clear the Status filter "
            "or add Declared or Pending.", icon=":material/insights:")
    st.stop()
else:
    html_block(KPI_CSS + f'<div class="kx">{"".join(cards)}</div>', COUNT_UP_JS)
    if not upcoming_df.empty:
        items = ""
        _ord = upcoming_df.groupby("Award")["Submission Date"].min().sort_values(na_position="last").index
        for award in _ord:
            g = upcoming_df[upcoming_df["Award"] == award]
            when, date_s, days = deadline_text(g["Submission Date"].min())
            planned = int(g["Submissions"].sum())
            owner = upcoming_owner(g["BU"].unique())
            dnote = deadline_note(g)
            late = days is not None and days < 0
            planned_txt = f"{planned} planned entr{'y' if planned == 1 else 'ies'}" if planned else ""
            items += (f'<div class="cu-item"><div class="cu-name">{esc(award)}</div>'
                      f'<div class="cu-meta"><span class="cu-pill{" late" if late else ""}">{esc(when)}</span>'
                      f'{f"<span>{esc(date_s)}</span>" if date_s else ""}'
                      f'{f"<span class=cu-note>{esc(dnote)}</span>" if dnote else ""}'
                      f'{f"<span>{planned_txt}</span>" if planned_txt else ""}'
                      f'<span class="cu-own">{esc(owner)}</span></div></div>')
        html_block("""<style>
.cu-wrap {display:flex; align-items:stretch; gap:14px; background:linear-gradient(100deg,#FFF8EA,#FFFFFF 60%);
  border:1px solid #F3DFB4; border-radius:14px; padding:12px 16px; margin:2px 0 6px; flex-wrap:wrap;}
.cu-tag {display:flex; align-items:center; gap:8px; font-family:'Sora','Segoe UI',sans-serif; font-weight:700;
  font-size:13px; color:#7A5408; white-space:nowrap; padding-right:14px; border-right:1px solid #F3DFB4;}
.cu-tag i {width:8px; height:8px; border-radius:50%; background:#E8B44A; animation:cuPulse 2s infinite;}
.cu-list {display:flex; flex-wrap:wrap; gap:10px 26px; flex:1; min-width:0;}
.cu-item {min-width:0;}
.cu-name {font-weight:700; color:#0E1A3A; font-size:14px;}
.cu-meta {display:flex; flex-wrap:wrap; gap:4px 12px; font-size:12px; color:#6A7389; margin-top:3px; align-items:center;}
.cu-pill {font-weight:600; color:#8A5A0B; background:#FDF1DE; padding:1px 8px; border-radius:999px;}
.cu-pill.late {color:#A3185A; background:#FDE4EF;}
.cu-note {color:#7A5408;}
.cu-own {font-weight:600; color:#4A5470;}
@keyframes cuPulse {0%{box-shadow:0 0 0 0 rgba(232,180,74,.6)}70%{box-shadow:0 0 0 7px rgba(232,180,74,0)}100%{box-shadow:0 0 0 0 rgba(232,180,74,0)}}
@media (prefers-reduced-motion: reduce){ .cu-tag i {animation:none;} }
</style>""" + f'<div class="cu-wrap"><div class="cu-tag"><i></i>Coming up</div><div class="cu-list">{items}</div></div>')

if data_warnings:
    with st.expander(f"{len(data_warnings)} data note(s) to fix in the Google Sheet", icon=":material/info:"):
        for w in data_warnings:
            st.markdown(f"- {w}")

TAB_LABELS = ["Overview", "✦ Intelligence", "Awards", "Business units", "Quarters · Q-o-Q", "🏅 Recognitions", "Clients",
              "Pipeline", "Build your own", "Data"]
try:
    t_over, t_intel, t_award, t_bu, t_q, t_rec, t_client, t_pipe, t_custom, t_data = st.tabs(
        TAB_LABELS, key="main_tab", on_change="rerun")
except TypeError:  # older Streamlit: tabs can't be switched from code
    t_over, t_intel, t_award, t_bu, t_q, t_rec, t_client, t_pipe, t_custom, t_data = st.tabs(TAB_LABELS)
if st.session_state.pop("scroll_to_tabs", False):
    html_block("<span></span>", "setTimeout(function(){var t=document.querySelector('[role=tablist]');"
               "if(t){t.scrollIntoView({behavior:'smooth',block:'start'});}},350);")

# ----------------------------------------------------------------------------
# Overview
# ----------------------------------------------------------------------------
with t_over:
    c1, c2, c3 = st.columns(3)
    with c1.container(border=True):
        ss = df.groupby("Status")["Submissions"].sum().reindex(["Declared", "Pending", "Upcoming"]).fillna(0)
        ss = ss[ss > 0]
        chart(donut(ss.index, ss.values, [STATUS_COLORS[s] for s in ss.index], "Submission status",
                    f"{total_subs:,}", "submissions"), 300)
    with c2.container(border=True):
        g = go.Figure(go.Indicator(
            mode="gauge+number", value=win_rate * 100, number=dict(suffix="%", font=dict(family="Sora, Segoe UI, Helvetica, Arial, sans-serif", size=40, color=NAVY)),
            gauge=dict(axis=dict(range=[0, 100], tickwidth=0, tickcolor="white", tickfont=dict(size=10, color=MUTED)),
                       bar=dict(color="#0ea99b", thickness=0.32), bgcolor="#EEF1F5", borderwidth=0,
                       threshold=dict(line=dict(color=GOLD, width=3), thickness=0.8, value=win_rate * 100))))
        g.update_layout(title="Win rate on declared entries",
                        annotations=[dict(text=f"{won} won of {declared_subs} declared", x=0.5, y=-0.05,
                                          showarrow=False, font=dict(size=12, color=MUTED))])
        chart(g, 300)
    with c3.container(border=True):
        sb = df.groupby("BU")["Cost (USD)"].sum().sort_values(ascending=False)
        sb = sb[sb > 0]
        chart(donut(sb.index, (sb * FX).values, [COLORS[b] for b in sb.index], f"Spend by BU ({currency})",
                    money(sb.sum()), "total spend"), 300)

    c4, c5 = st.columns([1, 1.15])
    with c4.container(border=True):
        q = df.groupby(["Quarter", "BU"], as_index=False)["Won"].sum()
        fig = px.bar(q, x="Quarter", y="Won", color="BU", color_discrete_map=COLORS,
                     category_orders={"Quarter": quarters_all}, title="Awards won per quarter")
        chart(fig, 360)
    with c5.container(border=True):
        ac = df.groupby(["Award", "BU"], as_index=False)["Cost (USD)"].sum()
        ac = ac[ac["Cost (USD)"] > 0]
        ac["Spend"] = ac["Cost (USD)"] * FX
        top_aw = ac.groupby("Award")["Spend"].sum().nlargest(8).index
        ac = ac[ac["Award"].isin(top_aw)]
        ac["Short"] = ac["Award"].str.slice(0, 38) + ac["Award"].map(lambda s: "…" if len(s) > 38 else "")
        fig = px.bar(ac, y="Short", x="Spend", color="BU", orientation="h", color_discrete_map=COLORS,
                     title=f"Award-wise total cost, top 8 ({currency})", hover_data={"Award": True, "Short": False})
        fig.update_yaxes(categoryorder="total ascending", title=None)
        fig.update_xaxes(title=None)
        chart(fig, 360)

    with st.container(border=True):
        section("Business unit leaderboard", "Ranked by awards won")
        t = df.groupby("BU").agg(Programs=("Award", lambda s: s[df.loc[s.index, "Status"] != "Upcoming"].nunique()), Submissions=("Submissions", "sum"),
                                 Won=("Won", "sum"), Spend=("Cost (USD)", "sum")).reset_index()
        dsub = declared.groupby("BU")["Submissions"].sum()
        t["Win rate"] = (t["Won"] / t["BU"].map(dsub)).where(t["BU"].map(dsub) > 0)
        t["Share of spend"] = t["Spend"] / t["Spend"].sum() if t["Spend"].sum() else 0
        t["Cost per win"] = (t["Spend"] / t["Won"]).where(t["Won"] > 0) * FX
        t["Spend"] = t["Spend"] * FX
        show_df(t.sort_values(["Won", "Spend"], ascending=False), hide_index=True, width="stretch", column_config={
            "Spend": st.column_config.NumberColumn(f"Spend ({currency})", format="localized"),
            "Cost per win": st.column_config.NumberColumn(f"Cost per win ({currency})", format="localized"),
            "Win rate": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
            "Share of spend": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
        })

# ----------------------------------------------------------------------------
# Awards explorer
# ----------------------------------------------------------------------------
with t_award:
    aw = df.groupby("Award").agg(
        Status=("Status", lambda s: s.mode().iat[0]),
        Quarter=("Quarter", lambda s: ", ".join(sorted(set(s), key=quarter_sort_key))),
        BUs=("BU", "nunique"), Submissions=("Submissions", "sum"), Won=("Won", "sum"),
        Cost=("Cost (USD)", "sum")).reset_index()
    aw["Win rate"] = (aw["Won"] / aw["Submissions"]).where((aw["Status"] == "Declared") & (aw["Submissions"] > 0))
    aw["Cost per win"] = (aw["Cost"] / aw["Won"]).where(aw["Won"] > 0)
    aw = aw.sort_values("Cost", ascending=False)

    pick = st.selectbox("Choose an award", aw["Award"], index=0, key="award_pick")
    a = df[df["Award"] == pick]
    ar = aw[aw["Award"] == pick].iloc[0]
    st.markdown(f"{status_pill(ar['Status'])} &nbsp;<span style='color:{MUTED};font-size:13px'>"
                f"Quarter: {esc(ar['Quarter'])}</span>", unsafe_allow_html=True)
    mini_cards([
        ("Total cost", cu(ar["Cost"] * FX, 2, pre=SYM, loc=LOC), f"across {int(ar['BUs'])} BU(s)", "#7c6ff0"),
        ("Submissions", cu(ar["Submissions"]), "entries", "#0ea99b"),
        ("Won", cu(ar["Won"]), "awards", GOLD),
        ("Win rate", f"{ar['Win rate']:.0%}" if pd.notna(ar["Win rate"]) else "–", "on this award", "#3b8fd6"),
        ("Cost per win", money(ar["Cost per win"], 2) if pd.notna(ar["Cost per win"]) else "–", "", "#ef5da8"),
    ])
    c1, c2 = st.columns(2)
    with c1.container(border=True):
        cs = a.groupby("BU")["Cost (USD)"].sum()
        cs = cs[cs > 0]
        if cs.empty:
            st.caption("No cost entered for this award yet.")
        else:
            chart(donut(cs.index, (cs * FX).values, [COLORS[b] for b in cs.index], f"Cost split by BU ({currency})",
                        money(cs.sum()), "total"), 300)
    with c2.container(border=True):
        sw = a.groupby("BU", as_index=False)[["Submissions", "Won"]].sum().melt(id_vars="BU", var_name="Metric")
        fig = px.bar(sw, x="BU", y="value", color="Metric", barmode="group", text="value",
                     color_discrete_map={"Submissions": "#C9D2E0", "Won": GOLD}, title="Submissions vs won by BU")
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_yaxes(title=None)
        chart(fig, 300)
    detail = a[["BU", "Status", "Submissions", "Won", "Cost (USD)", "Case Studies Submitted", "Case Studies Won", "Notes"]].copy()
    detail["Cost (USD)"] = detail["Cost (USD)"] * FX
    show_df(detail.rename(columns={"Cost (USD)": f"Cost ({currency})"}), hide_index=True, width="stretch")

    st.write("")
    with st.container(border=True):
        section("All awards by total cost", "Every award program, highest spend first")
        tbl = aw.copy()
        tbl["Cost"] = tbl["Cost"] * FX
        tbl["Cost per win"] = tbl["Cost per win"] * FX
        show_df(tbl, hide_index=True, width="stretch", column_config={
            "Award": st.column_config.TextColumn(width="large"),
            "Cost": st.column_config.ProgressColumn(f"Total cost ({currency})", format="localized",
                                                    min_value=0, max_value=float(tbl["Cost"].max() or 1)),
            "Cost per win": st.column_config.NumberColumn(f"Cost per win ({currency})", format="localized"),
            "Win rate": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
        })

# ----------------------------------------------------------------------------
# Business unit explorer
# ----------------------------------------------------------------------------
with t_bu:
    bu_rank = [b for b in df.groupby("BU")["Cost (USD)"].sum().sort_values(ascending=False).index if not NOT_A_BU.search(str(b))]
    bpick = st.selectbox("Choose a business unit", bu_rank, key="bu_pick")
    b = df[df["BU"] == bpick]
    bd = b[b["Status"] == "Declared"]
    b_won, b_dsubs, b_spend = int(b["Won"].sum()), int(bd["Submissions"].sum()), float(b["Cost (USD)"].sum())
    uri = logo_data_uri(bpick)
    if uri:
        st.markdown(f'<span style="display:inline-flex;background:{NAVY};padding:6px 12px;border-radius:8px">'
                    f'<img src="{uri}" style="max-height:20px"></span>', unsafe_allow_html=True)
    mini_cards([
        ("Programs entered", cu(b.loc[b["Status"] != "Upcoming", "Award"].nunique()), "excludes upcoming", "#0ea99b"),
        ("Submissions", cu(b["Submissions"].sum()), f"{b_dsubs} declared", "#3b8fd6"),
        ("Won", cu(b_won), f"{(b_won / b_dsubs if b_dsubs else 0):.0%} win rate", GOLD),
        ("Spend", cu(b_spend * FX, 0, pre=SYM, loc=LOC), f"{(b_spend / spend if spend else 0):.0%} of total", "#7c6ff0"),
        ("Cost per win", money(bd["Cost (USD)"].sum() / b_won, 2) if b_won else "–", "declared spend ÷ wins", "#ef5da8"),
    ])
    c1, c2 = st.columns([1.2, 1])
    with c1.container(border=True):
        bc = b.groupby(["Award", "Status"], as_index=False)["Cost (USD)"].sum()
        bc = bc[bc["Cost (USD)"] > 0]
        bc["Spend"] = bc["Cost (USD)"] * FX
        bc["Short"] = bc["Award"].str.slice(0, 36) + bc["Award"].map(lambda s: "…" if len(s) > 36 else "")
        if bc.empty:
            st.caption("No cost entered for this BU yet.")
        else:
            fig = px.bar(bc, y="Short", x="Spend", color="Status", orientation="h", color_discrete_map=STATUS_COLORS,
                         title=f"Cost by award ({currency})", hover_data={"Award": True, "Short": False})
            fig.update_yaxes(categoryorder="total ascending", title=None)
            fig.update_xaxes(title=None)
            chart(fig, max(300, 46 * len(bc) + 80))
    with c2.container(border=True):
        bq = b.groupby("Quarter", as_index=False)["Won"].sum()
        fig = px.bar(bq, x="Quarter", y="Won", text="Won", category_orders={"Quarter": quarters_all},
                     color_discrete_sequence=[COLORS.get(bpick, "#0ea99b")], title="Awards won by quarter")
        fig.update_traces(textposition="outside", cliponaxis=False)
        fig.update_yaxes(title=None)
        chart(fig, 300)
    bt = b[["Award", "Status", "Quarter", "Submissions", "Won", "Cost (USD)", "Case Studies Won"]].copy()
    bt["Cost (USD)"] = bt["Cost (USD)"] * FX
    show_df(bt.rename(columns={"Cost (USD)": f"Cost ({currency})"}).sort_values("Won", ascending=False),
            hide_index=True, width="stretch", column_config={"Award": st.column_config.TextColumn(width="large")})

# ----------------------------------------------------------------------------
# Quarters: compare two quarters + BU × quarter grid
# ----------------------------------------------------------------------------
with t_q:
    from plotly.subplots import make_subplots
    qq1, qq2 = st.columns([0.86, 0.14], vertical_alignment="bottom")
    with qq1:
        section("Quarter-over-quarter comparison", "Each quarter compared with the one before, based on result dates")
    with qq2:
        how_to("**What it shows:** how every quarter performed against the previous one.\n\n"
               "- Quarters come from the **Result Date** column (Indian FY: Apr–Jun = Q1). Awards without a result date are left out.\n"
               "- **Δ columns** show the change vs the previous quarter: green is better, red is worse "
               "(for cost per win, lower is better).\n"
               "- The top cards compare the **latest quarter with the one before**.\n"
               "- Open a quarter at the bottom to see which awards were declared in it.\n"
               "- Sidebar filters apply, so pick one BU to see its own Q-o-Q trend.\n\n"
               "Further down, *Compare any two quarters* lets you pick a specific pair.", "How to use")
    dq = df[(df["Status"] == "Declared") & (df["Quarter"] != "Unassigned") & (df["Submissions"] > 0)]
    qorder = [q for q in quarters_all if q in dq["Quarter"].unique()]
    if len(qorder) < 2:
        st.info("Q-o-Q needs declared awards in at least two quarters. Fill the Result Date for each declared award in the sheet.")
    else:
        qt = dq.groupby("Quarter").agg(Programs=("Award", "nunique"), Entries=("Submissions", "sum"),
                                       Wins=("Won", "sum"), Spend=("Cost (USD)", "sum")).reindex(qorder)
        qt["Win rate"] = qt["Wins"] / qt["Entries"]
        qt["Cost per win"] = (qt["Spend"] / qt["Wins"]).where(qt["Wins"] > 0)
        qt["Spend"] *= FX
        qt["Cost per win"] *= FX
        qt["Δ Wins"] = qt["Wins"].diff()
        qt["Δ Win rate (pts)"] = (qt["Win rate"].diff() * 100).round(0)
        qt["Δ Spend %"] = qt["Spend"].pct_change() * 100
        qt["Δ Cost/win %"] = qt["Cost per win"].pct_change() * 100
        cur, prev = qt.iloc[-1], qt.iloc[-2]

        def arrow(v, good_up=True, pct=False, pts=False):
            if pd.isna(v) or v == 0:
                return "no change"
            up = v > 0
            sym = "▲" if up else "▼"
            unit = "%" if pct else (" pts" if pts else "")
            return f"{sym} {abs(v):,.0f}{unit} vs {qorder[-2]}"
        mini_cards([
            (f"Wins · {qorder[-1]}", cu(int(cur["Wins"])), arrow(cur["Δ Wins"]), GOLD),
            (f"Win rate · {qorder[-1]}", f"{cur['Win rate']:.0%}", arrow(cur["Δ Win rate (pts)"], pts=True), "#0ea99b"),
            (f"Spend · {qorder[-1]}", money(cur["Spend"] / FX), arrow(cur["Δ Spend %"], pct=True), "#7c6ff0"),
            (f"Cost per win · {qorder[-1]}", money(cur["Cost per win"] / FX, 0) if pd.notna(cur["Cost per win"]) else "–",
             arrow(cur["Δ Cost/win %"], pct=True), "#ef5da8"),
        ])
        with st.container(border=True):
            fig = make_subplots(specs=[[{"secondary_y": True}]])
            wb = dq.groupby(["Quarter", "BU"], as_index=False)["Won"].sum()
            for bu in sorted(wb["BU"].unique(), key=str.lower):
                w = wb[wb["BU"] == bu].set_index("Quarter").reindex(qorder)["Won"].fillna(0)
                fig.add_bar(x=qorder, y=w, name=bu, marker_color=COLORS.get(bu, "#8A92A6"), secondary_y=False)
            fig.add_scatter(x=qorder, y=qt["Win rate"], name="Win rate", mode="lines+markers+text",
                            text=[f"{v:.0%}" for v in qt["Win rate"]], textposition="top center",
                            line=dict(color="#0E1A3A", width=3), marker=dict(size=9), secondary_y=True)
            fig.update_layout(barmode="stack", title="Wins by BU and win rate, quarter by quarter")
            fig.update_yaxes(title_text="Wins", secondary_y=False)
            fig.update_yaxes(title_text="Win rate", tickformat=".0%", range=[0, 1.15], secondary_y=True, showgrid=False)
            chart(fig, 380)
        show_df(qt.reset_index(), hide_index=True, width="stretch", column_config={
            "Win rate": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
            "Spend": st.column_config.NumberColumn(f"Spend ({currency})", format="localized"),
            "Cost per win": st.column_config.NumberColumn(f"Cost/win ({currency})", format="localized"),
            "Δ Wins": st.column_config.NumberColumn(format="%+d"),
            "Δ Win rate (pts)": st.column_config.NumberColumn(format="%+d"),
            "Δ Spend %": st.column_config.NumberColumn(format="%+.0f%%"),
            "Δ Cost/win %": st.column_config.NumberColumn(format="%+.0f%%")})
        bq = dq.pivot_table(index="BU", columns="Quarter", values="Won", aggfunc="sum", fill_value=0)
        bq = bq[[q for q in qorder if q in bq.columns]]
        bq[f"Change {qorder[-2]} → {qorder[-1]}"] = bq[qorder[-1]] - bq[qorder[-2]]
        st.markdown("**Wins by BU, quarter by quarter**")
        show_df(bq.sort_values(qorder[-1], ascending=False).reset_index(), hide_index=True, width="stretch",
                column_config={f"Change {qorder[-2]} → {qorder[-1]}": st.column_config.NumberColumn(format="%+d")})
        st.markdown("**Awards declared each quarter**")
        for q in reversed(qorder):
            aq = dq[dq["Quarter"] == q].groupby("Award", as_index=False)[["Submissions", "Won"]].sum().sort_values("Won", ascending=False)
            with st.expander(f"{q} · {int(aq['Won'].sum())} wins from {int(aq['Submissions'].sum())} entries · {len(aq)} programs"):
                for a, sbm, w in aq[["Award", "Submissions", "Won"]].values:
                    st.markdown(f"- **{a}** — {int(w)} of {int(sbm)} won")
    st.divider()
    st.markdown("#### Compare any two quarters")
    dfq = df[df["Status"] != "Upcoming"]  # upcoming deadlines are not quarter activity
    qs = [x for x in quarters_all if x in dfq["Quarter"].unique()]
    dated = [x for x in qs if x != "Unassigned"]
    if len(qs) < 2:
        st.info("Add Result Dates (or a Quarter) in the sheet to compare quarters. "
                "Right now everything falls in one quarter.")
    else:
        c1, c2 = st.columns(2)
        qa = c1.selectbox("Compare", qs, index=max(0, len(dated) - 2) if len(dated) >= 2 else 0, key="qa")
        qb = c2.selectbox("with", qs, index=qs.index(dated[-1]) if dated else len(qs) - 1, key="qb")

        def qstats(qq):
            d = dfq[dfq["Quarter"] == qq]
            dd = d[d["Status"] == "Declared"]
            w, ds = d["Won"].sum(), dd["Submissions"].sum()
            return dict(subs=d["Submissions"].sum(), won=w, spend=d["Cost (USD)"].sum() * FX,
                        rate=(w / ds * 100) if ds else 0, prog=d["Award"].nunique())

        A, B = qstats(qa), qstats(qb)
        def cmp_card(label, a_val, b_val, fmt, unit="", good_up=True, color="#0ea99b"):
            diff = b_val - a_val
            if abs(diff) < 1e-9:
                cls, arrow = "eq", "→"
            else:
                better = (diff > 0) == good_up
                cls, arrow = ("up" if better else "down"), ("▲" if diff > 0 else "▼")
            dtxt = "No change" if cls == "eq" else f"{arrow} {fmt(abs(diff))}{unit}"
            return (f'<div class="qc" style="--c:{color}"><div class="ql">{esc(label)}</div>'
                    f'<div class="qv">{fmt(b_val)}{unit if unit != " pts" else "%"}</div>'
                    f'<div class="qd {cls}">{esc(dtxt)}</div>'
                    f'<div class="qf"><span>{esc(qa)}</span><b>{fmt(a_val)}{unit if unit != " pts" else "%"}</b></div></div>')
        num = lambda v: f"{v:,.0f}"
        cur_ = lambda v: f"{SYM}{v:,.0f}"
        cards_q = "".join([
            cmp_card("Submissions", A["subs"], B["subs"], num, color="#0ea99b"),
            cmp_card("Awards won", A["won"], B["won"], num, color=GOLD),
            cmp_card("Spend", A["spend"], B["spend"], cur_, good_up=False, color="#7c6ff0"),
            cmp_card("Win rate", A["rate"], B["rate"], num, unit=" pts", color="#3b8fd6"),
            cmp_card("Programs", A["prog"], B["prog"], num, color="#ef5da8"),
        ])
        html_block(f"""<style>
.qhead {{font-size:13px; color:#6A7389; margin:2px 0 8px;}} .qhead b {{color:#0E1A3A;}}
.qg {{display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:12px;}}
@media (max-width:1100px){{ .qg {{grid-template-columns:repeat(3,minmax(0,1fr));}} }}
@media (max-width:640px){{ .qg {{grid-template-columns:repeat(2,minmax(0,1fr));}} }}
.qc {{background:#fff; border:1px solid #E4E8EF; border-top:3px solid var(--c); border-radius:14px; padding:14px 16px;
  display:flex; flex-direction:column; gap:6px; min-width:0;}}
.ql {{font-size:13px; font-weight:600; color:#4A5470;}}
.qv {{font-family:'Sora','Segoe UI',sans-serif; font-size:30px; font-weight:700; color:#0E1A3A; line-height:1.1; white-space:nowrap;}}
.qd {{align-self:flex-start; font-size:12.5px; font-weight:700; padding:3px 10px; border-radius:999px; white-space:nowrap;}}
.qd.up {{background:#E3F6F3; color:#0B7F74;}} .qd.down {{background:#FDE4EF; color:#A3185A;}} .qd.eq {{background:#F3F5F9; color:#59617A;}}
.qf {{display:flex; justify-content:space-between; gap:8px; font-size:12px; color:#6A7389; border-top:1px solid #F0F2F6; padding-top:7px; margin-top:2px;}}
.qf b {{color:#1D2740;}}
</style><div class="qhead">Showing <b>{esc(qb)}</b>, with the change from <b>{esc(qa)}</b> (green = better, red = worse)</div>
<div class="qg">{cards_q}</div>""")

        with st.container(border=True):
            cmp_ = dfq[dfq["Quarter"].isin([qa, qb])].groupby(["BU", "Quarter"], as_index=False)["Won"].sum()
            fig = px.bar(cmp_, x="BU", y="Won", color="Quarter", barmode="group", text="Won",
                         color_discrete_sequence=["#C9D2E0", "#0ea99b"], category_orders={"Quarter": [qa, qb]},
                         title=f"Awards won by BU: {qa} vs {qb}")
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_yaxes(title=None)
            chart(fig, 340)

    with st.container(border=True):
        section("Business unit × quarter grid")
        metric_q = st.segmented_control("Show", ["Won", "Submissions", "Spend"], default="Won", key="qmetric") or "Won"
        val_col = "Cost (USD)" if metric_q == "Spend" else metric_q
        piv = dfq.pivot_table(index="BU", columns="Quarter", values=val_col, aggfunc="sum", fill_value=0)
        piv = piv[[c for c in quarters_all if c in piv.columns]] * (FX if metric_q == "Spend" else 1)
        piv["Total"] = piv.sum(axis=1)
        piv = piv.sort_values("Total", ascending=False)
        piv.loc["Total"] = piv.sum()
        st.dataframe(piv.style.format("{:,.0f}"), width="stretch")

# ----------------------------------------------------------------------------
# Partner recognitions (no entry, no cost — kept out of every award metric)
# ----------------------------------------------------------------------------
REC_CSS = """<style>
.rh {position:relative; overflow:hidden; border-radius:18px; padding:22px 24px; color:#fff;
  background:radial-gradient(120% 140% at 0% 0%, #13424A 0%, #0E1A3A 55%, #17204A 100%);}
.rh::before {content:""; position:absolute; inset:-40%; background:conic-gradient(from 0deg, transparent 0 70%, rgba(47,203,138,.25) 80%, transparent 90%);
  animation:rhspin 14s linear infinite;}
@keyframes rhspin {to {transform:rotate(360deg);}}
.rh > * {position:relative;}
.rh .top {display:flex; align-items:center; gap:10px; flex-wrap:wrap;}
.rh h2 {font-family:'Sora','Segoe UI',sans-serif; font-size:26px; margin:0; color:#fff;}
.rh h2 b {color:#5BE3A8;}
.rh .pill {font-size:12px; font-weight:700; padding:4px 10px; border-radius:999px; background:rgba(47,203,138,.18); color:#7CF0BE; border:1px solid rgba(47,203,138,.45);}
.rh p {color:#C9D3E8; margin:6px 0 14px; font-size:14px;}
.rh .stats {display:flex; gap:12px; flex-wrap:wrap;}
.rh .st {background:rgba(255,255,255,.07); border:1px solid rgba(255,255,255,.12); border-radius:12px; padding:10px 14px; min-width:120px;}
.rh .st .v {font-family:'Sora',sans-serif; font-size:22px; font-weight:700;}
.rh .st .l {font-size:12px; color:#AEB8CF;}
.rgrid {display:grid; grid-template-columns:repeat(auto-fill,minmax(270px,1fr)); gap:14px; margin-top:4px;}
.rc {background:#fff; border:1px solid #E5E9F2; border-radius:14px; padding:14px 16px; box-shadow:0 2px 10px rgba(14,26,58,.05);
  border-top:4px solid var(--pc); transition:transform .2s, box-shadow .2s; display:flex; flex-direction:column; gap:7px;}
.rc:hover {transform:translateY(-3px); box-shadow:0 10px 24px rgba(14,26,58,.12);}
.rc .row {display:flex; justify-content:space-between; align-items:center; gap:8px;}
.rc .pb {flex:0 0 auto; width:auto; font-size:12px; font-weight:800; color:#fff; background:var(--pc); padding:3px 9px; border-radius:999px;}
.rc .ty {flex:0 0 auto; font-size:11.5px; font-weight:700; color:#5A6378; background:#F1F4FA; padding:3px 8px; border-radius:6px;}
.rc .pg {font-size:13.5px; color:#3A4358; font-weight:600; line-height:1.35;}
.rc .rk {font-family:'Sora',sans-serif; font-size:20px; font-weight:700; color:#0E1A3A;}
.rc .bu {display:flex; align-items:center; gap:6px; font-size:12.5px; font-weight:700; color:#0E1A3A;}
.rc .bu img {height:18px; max-width:70px; object-fit:contain; background:#0E1A3A; border-radius:4px; padding:2px 4px;}
.rc .bu i {width:9px; height:9px; border-radius:50%; background:var(--bc); display:inline-block;}
.rc .mt {font-size:12px; color:#7A839A;}
.rc .nt {font-size:12px; color:#5A6378; font-style:italic;}
.rc a {font-size:12.5px; font-weight:700; color:#1e5bd8; text-decoration:none;}
.rempty {border:1.5px dashed #BFD0E6; border-radius:14px; padding:18px 20px; background:#F7FAFF; color:#3A4358; font-size:14px;}
.rempty b {color:#0E1A3A;}
</style>"""

with t_rec:
    rec = rec_all.copy() if len(rec_all) else pd.DataFrame()
    if len(rec):  # the sidebar filters apply here too (Status / Award don't exist for recognitions)
        for col, sel in [("Region", f_region), ("Quarter", f_quarter), ("BU", f_bu)]:
            if sel:
                rec = rec[rec[col].isin(sel)]
    hdr_l, hdr_r = st.columns([5, 1])
    with hdr_r:
        how_to("**What it is:** rankings, badges and certifications that partners such as AppsFlyer, Singular or "
               "Google give our BUs. We don't submit anything and nothing is paid.\n\n"
               "- Add one row per recognition in the sheet's **Recognitions** tab.\n"
               "- Put an actual date in **Date announced** so it lands in the right quarter.\n"
               "- Set **Show on dashboard** to *No* to hide a row without deleting it.\n"
               "- Sidebar Region, Quarter and BU filters apply here. These never count in award wins, spend or cost per win.",
               container=hdr_r)
    if rec_all.empty:
        html_block(REC_CSS + '<div class="rempty"><b>No partner recognitions yet.</b><br>'
                   'Add them in the Google Sheet\'s <b>Recognitions</b> tab: one row each with Date announced, BU, '
                   'Recognised by (AppsFlyer, Singular…), Programme / Index, Recognition (rank or tier), Type, Region and Link. '
                   'They appear here after <b>Refresh data</b> or within 5 minutes.</div>')
    elif rec.empty:
        st.info("No recognitions match the current sidebar filters.")
    else:
        n, n_p, n_b = len(rec), rec["Partner"].replace("", pd.NA).nunique(), rec.loc[rec["BU"] != "Not set", "BU"].nunique()
        top10 = int((rec["_rank"] <= 10).sum())
        yrs = sorted({d.year for d in rec["_d"] if pd.notna(d)})
        span = (f" in {yrs[0]}" if len(yrs) == 1 else f" · {yrs[0]}–{yrs[-1]}") if yrs else ""
        html_block(REC_CSS + f'''<div class="rh"><div class="top"><h2><b>{cu(n)}</b> partner recognition{"" if n == 1 else "s"}{esc(span)}</h2>
          <span class="pill">No entry · no cost</span></div>
          <p>Rankings, badges and certifications earned through performance on partner platforms.</p>
          <div class="stats"><div class="st"><div class="v">{cu(n_p)}</div><div class="l">partners</div></div>
          <div class="st"><div class="v">{cu(n_b)}</div><div class="l">BUs recognised</div></div>
          <div class="st"><div class="v">{cu(top10)}</div><div class="l">top-10 rankings</div></div>
          <div class="st"><div class="v">{cu(rec["Quarter"].replace("No date", pd.NA).nunique())}</div><div class="l">quarters</div></div></div></div>''',
                   COUNT_UP_JS)

        partners = [p for p in rec["Partner"].value_counts().index if p]
        pick = st.pills("Recognised by", ["All"] + partners, default="All", key="rec_partner") or "All"
        view = rec if pick == "All" else rec[rec["Partner"] == pick]

        def pcol(p):
            return PARTNER_COLORS.get(str(p).lower().replace(" ", ""), "#5A6378")

        cards = []
        for _, r in view.iterrows():
            logo = logo_data_uri(r["BU"]) if r["BU"] != "Not set" else None
            bu_html = (f'<img src="{logo}" alt="">{esc(r["BU"])}' if logo else f'<i style="--bc:{COLORS.get(r["BU"], "#8a8f98")}"></i>{esc(r["BU"])}')
            meta = " · ".join(x for x in [r["When"], r["Quarter"] if r["Quarter"] != "No date" else "", r["Region"] if r["Region"] != "Not set" else ""] if x)
            link = r["Link"] if re.match(r"https?://", r["Link"]) else ""
            cards.append(
                f'<div class="rc" style="--pc:{pcol(r["Partner"])}"><div class="row"><span class="pb">{esc(r["Partner"] or "Partner")}</span>'
                f'<span class="ty">{esc(r["Type"])}</span></div>'
                f'<div class="pg">{esc(r["Programme"])}</div>'
                + (f'<div class="rk">{esc(r["Recognition"])}</div>' if r["Recognition"] else "")
                + f'<div class="row"><span class="bu">{bu_html}</span></div>'
                + (f'<div class="mt">{esc(meta)}</div>' if meta else "")
                + (f'<div class="nt">{esc(r["Notes"])}</div>' if r["Notes"] else "")
                + (f'<a href="{esc(link)}" target="_blank" rel="noopener">View source ↗</a>' if link else "")
                + '</div>')
        html_block(REC_CSS + '<div class="rgrid">' + "".join(cards) + '</div>')

        st.write("")
        c1, c2 = st.columns(2)
        with c1:
            section("Recognitions by BU")
            b = view.groupby("BU").size().sort_values().reset_index(name="Recognitions")
            fig = px.bar(b, x="Recognitions", y="BU", orientation="h", color="BU",
                         color_discrete_map={**COLORS, "Not set": "#8a8f98"}, text="Recognitions")
            fig.update_layout(showlegend=False, yaxis_title=None)
            fig.update_xaxes(dtick=1, tickformat=",d")
            fig.update_traces(textposition="outside", cliponaxis=False)
            chart(fig, height=max(240, 46 * len(b) + 80))
        with c2:
            section("Recognitions by quarter", "Indian FY quarters, from Date announced")
            qd = view[view["Quarter"] != "No date"].assign(Partner=lambda x: x["Partner"].replace("", "Other"))
            if qd.empty:
                st.caption("Add dates in the Date announced column to see the quarter view.")
            else:
                qq = qd.groupby(["Quarter", "Partner"]).size().reset_index(name="Recognitions")
                order = sorted(qq["Quarter"].unique(), key=quarter_sort_key)
                fig = px.bar(qq, x="Quarter", y="Recognitions", color="Partner", category_orders={"Quarter": order},
                             color_discrete_map={p: pcol(p) for p in qq["Partner"].unique()})
                fig.update_layout(barmode="stack", yaxis_title=None, legend=dict(orientation="h", y=-0.2))
                fig.update_yaxes(dtick=1, tickformat=",d")
                chart(fig, height=max(240, 46 * len(b) + 80))
        with st.expander("All recognitions (table)", icon=":material/table:"):
            show_df(view[["When", "Quarter", "BU", "Partner", "Programme", "Recognition", "Type", "Region", "Link", "Notes"]],
                    hide_index=True, width="stretch",
                    column_config={"Link": st.column_config.LinkColumn(display_text="Open ↗")})

# ----------------------------------------------------------------------------
# Clients explorer
# ----------------------------------------------------------------------------
CLIENT_CSS = """
<style>
.lb {background:#fff; border:1px solid #E4E8EF; border-radius:14px; overflow:hidden;}
.lb-head {display:flex; justify-content:space-between; align-items:baseline; padding:16px 18px 10px;}
.lb-head b {font-family:'Sora','Segoe UI',sans-serif; font-size:15px; color:#0E1A3A;}
.lb-head span {font-size:12px; color:#8A92A6;}
.lb-scroll {max-height:470px; overflow:auto;}
.lb table {width:100%; border-collapse:collapse; font-size:13px;}
.lb th {position:sticky; top:0; background:#F7F8FB; color:#6A7389; font-weight:600; text-align:left;
  padding:9px 10px; border-bottom:1px solid #E4E8EF; white-space:nowrap; z-index:1;}
.lb td {padding:10px; border-bottom:1px solid #F0F2F6; vertical-align:middle; color:#1D2740;}
.lb tr:last-child td {border-bottom:none;}
.lb .num {text-align:right; font-variant-numeric:tabular-nums;}
.lb .rk {width:30px; color:#9AA2B5; font-weight:600; text-align:center;}
.lb .rk.top {color:#0E1A3A;}
.lb .nm {font-weight:600; color:#0E1A3A;}
.lb .wn {font-family:'Sora','Segoe UI',sans-serif; font-weight:700; color:#B8860B;}
.chip {display:inline-flex; align-items:center; gap:5px; font-size:11.5px; color:#4A5470; background:#F3F5F9;
  border-radius:999px; padding:2px 8px 2px 6px; margin:1px 4px 1px 0; white-space:nowrap;}
.chip i {width:7px; height:7px; border-radius:50%; background:var(--c);}
.bar {position:relative; height:6px; width:90px; background:#EEF1F5; border-radius:99px; display:inline-block; vertical-align:middle;}
.bar b {position:absolute; left:0; top:0; bottom:0; border-radius:99px; background:#0ea99b;}
.rate {font-size:12px; color:#4A5470; margin-left:8px; font-variant-numeric:tabular-nums;}
.lb td.rt {white-space:nowrap;}
.muted {color:#B0B7C6;}
.pf {background:#fff; border:1px solid #E4E8EF; border-radius:16px; overflow:hidden;}
.pf-top {display:grid; grid-template-columns:minmax(0,1fr) auto; gap:20px; align-items:center;
  padding:20px 22px; background:linear-gradient(135deg,#0E1A3A,#1C346A); color:#fff;}
.pf-name {font-family:'Sora','Segoe UI',sans-serif; font-size:24px; font-weight:700; letter-spacing:-0.02em;}
.pf-top .chip {background:rgba(255,255,255,.1); color:#DCE3F2;}
.pf-stats {display:flex; gap:26px;}
.pf-v {display:block; font-family:'Sora','Segoe UI',sans-serif; font-size:26px; font-weight:700; line-height:1.1; color:#fff;}
.pf-l {display:block; font-size:12px; color:#9FAAC4; margin-top:2px;}
.pf-v.gold {color:#E8B44A;}
.aw {display:grid; grid-template-columns:minmax(0,1fr) auto; gap:14px; align-items:center;
  padding:14px 22px; border-top:1px solid #F0F2F6;}
.aw-t {font-weight:600; color:#0E1A3A; font-size:14px; margin-bottom:4px;}
.aw-m {font-size:12px; color:#6A7389;}
.aw-r {text-align:right; white-space:nowrap;}
.aw-v {font-family:'Sora','Segoe UI',sans-serif; font-size:18px; font-weight:700; color:#0E1A3A;}
.aw-l {font-size:12px; color:#8A92A6;}
.pill {display:inline-block; padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:600; margin-right:6px;}
@media (max-width:760px){ .pf-top{grid-template-columns:1fr;} .pf-stats{flex-wrap:wrap; gap:18px;} }
</style>
"""


def bu_chips(bus) -> str:
    return "".join(f'<span class="chip"><i style="--c:{COLORS.get(b, "#8A92A6")}"></i>{esc(b)}</span>' for b in bus)


with t_client:
    recs = []
    for _, r in df.iterrows():
        sub = parse_case_studies(r["Case Studies Submitted"])
        wonl = parse_case_studies(r["Case Studies Won"])
        for name, n in sub:
            recs.append(dict(Client=name, BU=r["BU"], Award=r["Award"], Status=r["Status"], Quarter=r["Quarter"],
                             Submitted=n, Won=0))
        for name, n in wonl:
            recs.append(dict(Client=name, BU=r["BU"], Award=r["Award"], Status=r["Status"], Quarter=r["Quarter"],
                             Submitted=0, Won=n))
    if not recs:
        st.info("No clients listed yet. Fill the 'Case Studies Submitted / Won' columns in the sheet.")
    else:
        cs = pd.DataFrame(recs)
        # merge spelling variants: "Mother Dairy", "mother dairy ", "Mother  Dairy"
        cs["Key"] = cs["Client"].str.lower().str.replace(r"\s+", " ", regex=True).str.strip()
        display = cs.groupby("Key")["Client"].agg(lambda s: s.value_counts().index[0])
        cs["Client"] = cs["Key"].map(display)
        cs["Decided"] = cs["Submitted"].where(cs["Status"] == "Declared", 0)
        cs["Awaiting"] = cs["Submitted"].where(cs["Status"] == "Pending", 0)

        cl = cs.groupby("Client").agg(Entries=("Submitted", "sum"), Wins=("Won", "sum"), Decided=("Decided", "sum"),
                                      Awaiting=("Awaiting", "sum"), Awards=("Award", "nunique"),
                                      BUs=("BU", lambda s: sorted(set(s), key=str.lower))).reset_index()
        cl["Entries"] = cl[["Entries", "Wins"]].max(axis=1)  # a win always implies an entry
        cl["Decided"] = cl[["Decided", "Wins"]].max(axis=1)
        cl["Rate"] = (cl["Wins"] / cl["Decided"]).where(cl["Decided"] > 0)
        cl = cl.sort_values(["Wins", "Entries", "Client"], ascending=[False, False, True]).reset_index(drop=True)

        mini_cards([
            ("Clients", cu(len(cl)), "with at least one entry", "#0ea99b"),
            ("Clients with a win", cu(int((cl["Wins"] > 0).sum())), f"{(cl['Wins'] > 0).mean():.0%} of clients", GOLD),
            ("Client entries", cu(int(cl["Entries"].sum())), f"{int(cl['Awaiting'].sum())} awaiting results", "#3b8fd6"),
            ("Top client", esc(cl.iloc[0]["Client"]) if cl.iloc[0]["Wins"] > 0 else "–",
             f"{int(cl.iloc[0]['Wins'])} awards won" if cl.iloc[0]["Wins"] > 0 else "no wins yet", "#7c6ff0"),
        ])

        left, right = st.columns([1.15, 1])
        with left:
            rows = ""
            for i, r in cl.iterrows():
                rate = (f'<span class="bar"><b style="width:{r["Rate"] * 100:.0f}%"></b></span>'
                        f'<span class="rate">{r["Rate"]:.0%}</span>') if pd.notna(r["Rate"]) else '<span class="muted">awaiting</span>'
                rows += (f'<tr><td class="rk {"top" if i < 3 else ""}">{i + 1}</td>'
                         f'<td><div class="nm">{esc(r["Client"])}</div>{bu_chips(r["BUs"])}</td>'
                         f'<td class="num">{int(r["Entries"])}</td>'
                         f'<td class="num">{f'<span class="wn">{int(r.Wins)}</span>' if r["Wins"] else '<span class="muted">0</span>'}</td>'
                         f'<td class="rt">{rate}</td><td class="num">{int(r["Awards"])}</td></tr>')
            html_block(CLIENT_CSS + f'''<div class="lb"><div class="lb-head"><b>Client leaderboard</b>
                <span>ranked by awards won</span></div><div class="lb-scroll"><table><thead><tr>
                <th></th><th>Client</th><th class="num">Entries</th><th class="num">Wins</th><th>Win rate</th>
                <th class="num">Awards</th></tr></thead><tbody>{rows}</tbody></table></div></div>''')
        with right.container(border=True):
            top_n = cl.sort_values(["Entries", "Wins"], ascending=False).head(12)
            not_won = (top_n["Decided"] - top_n["Wins"]).clip(lower=0)
            fig = go.Figure()
            for name, vals, colr in [("Won", top_n["Wins"], GOLD), ("Not won", not_won, "#C9D2E0"),
                                     ("Awaiting results", top_n["Awaiting"], "#F6D9A8")]:
                fig.add_bar(y=top_n["Client"], x=vals, name=name, orientation="h", marker_color=colr,
                            hovertemplate="%{y}: %{x} " + name.lower() + "<extra></extra>")
            fig.update_layout(barmode="stack", title="Entries by outcome, top 12 clients", bargap=0.35)
            fig.update_yaxes(categoryorder="array", categoryarray=top_n["Client"].tolist()[::-1], title=None)
            fig.update_xaxes(dtick=1 if top_n["Entries"].max() <= 12 else None)
            chart(fig, max(380, 30 * len(top_n) + 120))

        st.write("")
        section("Client profile", "Pick a client to see every award they were entered in")
        cpick = st.selectbox("Client", cl["Client"], key="client_pick", label_visibility="collapsed")
        crow = cl[cl["Client"] == cpick].iloc[0]
        c = cs[cs["Client"] == cpick]
        per = c.groupby(["Award", "BU", "Status", "Quarter"], as_index=False)[["Submitted", "Won"]].sum()
        per["Submitted"] = per[["Submitted", "Won"]].max(axis=1)
        per["_o"] = per["Status"].map({"Declared": 0, "Pending": 1, "Upcoming": 2})
        per = per.sort_values(["_o", "Won", "Submitted"], ascending=[True, False, False])
        items = ""
        for _, r in per.iterrows():
            outcome = (f'<span class="aw-v">{int(r.Won)}</span><span class="aw-l"> of {int(r.Submitted)} won</span>'
                       if r["Status"] == "Declared" else
                       f'<span class="aw-v">{int(r.Submitted)}</span><span class="aw-l"> entr{"y" if r.Submitted == 1 else "ies"}, awaiting</span>')
            items += (f'<div class="aw"><div><div class="aw-t">{esc(r["Award"])}</div><div class="aw-m">'
                      f'{status_pill(r["Status"])}{bu_chips([r["BU"]])}'
                      f'{"" if r["Quarter"] == "Unassigned" else "· " + esc(r["Quarter"])}</div></div>'
                      f'<div class="aw-r">{outcome}</div></div>')
        rate_txt = f"{crow['Rate']:.0%}" if pd.notna(crow["Rate"]) else "–"
        html_block(CLIENT_CSS + f'''<div class="pf"><div class="pf-top"><div><div class="pf-name">{esc(cpick)}</div>
            <div style="margin-top:8px">{bu_chips(crow["BUs"])}</div></div>
            <div class="pf-stats"><div><span class="pf-v">{cu(int(crow["Entries"]))}</span><span class="pf-l">entries</span></div>
            <div><span class="pf-v gold">{cu(int(crow["Wins"]))}</span><span class="pf-l">awards won</span></div>
            <div><span class="pf-v">{rate_txt}</span><span class="pf-l">win rate</span></div>
            <div><span class="pf-v">{cu(int(crow["Awards"]))}</span><span class="pf-l">award programs</span></div></div></div>
            {items}</div>''', COUNT_UP_JS)

# ----------------------------------------------------------------------------
# Pipeline: pending + upcoming
# ----------------------------------------------------------------------------
with t_pipe:
    today = pd.Timestamp(datetime.now().date())
    up = df[df["Status"] == "Upcoming"]
    if not up.empty:
        section("Upcoming submissions")
        html_block(upcoming_cards(up))
    pe = df[df["Status"] == "Pending"]
    section("Submitted, awaiting results", f"{int(pe['Submissions'].sum())} submissions across {pe['Award'].nunique()} programs")
    if pe.empty:
        st.caption("Nothing pending in the current filter.")
    else:
        pt = pe.groupby("Award").apply(lambda g: pd.Series({
            "Submitted on": g["Submission Date"].min(), "Submissions": g["Submissions"].sum(),
            "BU split": ", ".join(f"{b} – {int(n)}" for b, n in zip(g["BU"], g["Submissions"])),
            f"Cost ({currency})": g["Cost (USD)"].sum() * FX,
        }), include_groups=False).reset_index()
        show_df(pt, hide_index=True, width="stretch", column_config={
            "Submitted on": st.column_config.DateColumn(format="DD MMM YYYY"),
            "Award": st.column_config.TextColumn(width="large")})

# ----------------------------------------------------------------------------
# Build your own view
# ----------------------------------------------------------------------------
with t_custom:
    st.caption("Pick any combination. The chart and table update instantly and respect the sidebar filters.")
    dims = ["BU", "Quarter", "Award", "Status"]
    metrics = ["Awards won", "Submissions", f"Spend ({currency})", "Win rate", f"Cost per win ({currency})", "Award programs"]
    c1, c2, c3, c4 = st.columns(4)
    row_dim = c1.selectbox("Group by", dims, index=1)
    split_dim = c2.selectbox("Split by", ["(none)"] + [d_ for d_ in dims if d_ != row_dim])
    metric = c3.selectbox("Metric", metrics)
    chart_t = c4.selectbox("Chart", ["Bar", "Stacked bar", "Line", "Donut", "Table only"])

    keys = [row_dim] + ([] if split_dim == "(none)" else [split_dim])
    g = df.groupby(keys).agg(Won=("Won", "sum"), Submissions=("Submissions", "sum"),
                             Cost=("Cost (USD)", "sum"), Programs=("Award", "nunique")).reset_index()
    decl = declared.groupby(keys).agg(DSubs=("Submissions", "sum"), DCost=("Cost (USD)", "sum")).reset_index()
    g = g.merge(decl, on=keys, how="left").fillna({"DSubs": 0, "DCost": 0})
    if metric == "Awards won":
        g["Value"] = g["Won"]
    elif metric == "Submissions":
        g["Value"] = g["Submissions"]
    elif metric == "Award programs":
        g["Value"] = g["Programs"]
    elif metric == "Win rate":
        g["Value"] = (g["Won"] / g["DSubs"]).where(g["DSubs"] > 0)
    elif metric.startswith("Spend"):
        g["Value"] = g["Cost"] * FX
    else:
        g["Value"] = (g["DCost"] / g["Won"]).where(g["Won"] > 0) * FX

    orders = {"Quarter": quarters_all, "Status": ["Declared", "Pending", "Upcoming"]}
    color = None if split_dim == "(none)" else split_dim
    cmap = COLORS if color == "BU" else (STATUS_COLORS if color == "Status" else None)
    if chart_t != "Table only":
        with st.container(border=True):
            if chart_t == "Donut":
                gg = g.groupby(row_dim, as_index=False)["Value"].sum()
                cols = [COLORS.get(x) if row_dim == "BU" else STATUS_COLORS.get(x) for x in gg[row_dim]]
                fig = donut(gg[row_dim], gg["Value"], cols if all(cols) else None, f"{metric} by {row_dim}",
                            f"{gg['Value'].sum():,.0f}", metric.lower())
            elif chart_t == "Line":
                fig = px.line(g, x=row_dim, y="Value", color=color, markers=True, color_discrete_map=cmap,
                              category_orders=orders)
            else:
                fig = px.bar(g, x=row_dim, y="Value", color=color,
                             color_discrete_map=cmap or (COLORS if row_dim == "BU" else None),
                             category_orders=orders, barmode="stack" if chart_t == "Stacked bar" else "group")
            if chart_t != "Donut":
                fig.update_layout(title=f"{metric} by {row_dim}" + (f", split by {color}" if color else ""),
                                  yaxis_title=metric)
            if metric == "Win rate" and chart_t != "Donut":
                fig.update_yaxes(tickformat=".0%")
            chart(fig, 420)
    if color:
        tbl = g.pivot_table(index=row_dim, columns=split_dim, values="Value", aggfunc="sum")
    else:
        tbl = g.set_index(row_dim)[["Value"]].rename(columns={"Value": metric})
    if row_dim in orders:
        tbl = tbl.reindex([x for x in orders[row_dim] if x in tbl.index])
    st.dataframe(tbl.style.format("{:.0%}" if metric == "Win rate" else "{:,.0f}", na_rep="–"), width="stretch")

# ----------------------------------------------------------------------------
# Raw data
# ----------------------------------------------------------------------------
with t_data:
    st.caption("Rows from the 'Entries' tab after the sidebar filters. To change anything, edit the Google Sheet "
               "and press Refresh data.")
    show = df[[c for c in df.columns if c in COLUMN_ALIASES or c == "Region"]]
    show_df(show, hide_index=True, width="stretch", column_config={
        "Submission Date": st.column_config.DateColumn(format="DD MMM YYYY"),
        "Result Date": st.column_config.DateColumn(format="DD MMM YYYY"),
        "Cost (USD)": st.column_config.NumberColumn(format="localized"),
    })
    st.download_button("Download filtered data (CSV)", show.to_csv(index=False).encode(), "awards_filtered.csv",
                       "text/csv", icon=":material/download:")

# ============================================================================
# AWARDS INTELLIGENCE ENGINE
# Re-scores every award from the sheet each time a result is logged.
# Reads optional tabs: "Competitors" (research) and "Campaigns" (client status).
# ============================================================================
VERDICT_COLORS = {"Double down": "#0ea99b", "Keep": "#3b8fd6", "Be selective": "#f2a53c", "Pause": "#ef5da8"}
VERDICT_ORDER = ["Double down", "Keep", "Be selective", "Pause"]
VERDICT_ACTION = {
    "Double down": "Enter again with more case studies; this stage reliably converts.",
    "Keep": "Re-enter with the same number of entries and only proven case studies.",
    "Be selective": "Cut entries to the 1–2 strongest case studies with hard business results.",
    "Pause": "Skip next cycle, or enter one flagship case only if the category fit is clear.",
}

# Organiser families let the engine predict how an upcoming award will go
FAMILY_RULES = [
    ("e4m", ["e4m", "exchange4media"]), ("Adgully", ["adgully", "digixx"]),
    ("Agency Reporter", ["agency reporter", "agencyreporter"]), ("ET (Economic Times)", ["et brand", "et martech", "et "]),
    ("MMA SMARTIES", ["smarties", "mma "]), ("MARKETECH APAC", ["marketech"]), ("Marketing-Interactive", ["marketing excellence"]),
    ("afaqs!", ["afaqs"]), ("IAMAI", ["iamai"]), ("Storyboard18", ["storyboard18"]),
]


def award_family(name: str) -> str:
    n = f" {str(name).lower()} "
    for fam, keys in FAMILY_RULES:
        if any(k in n for k in keys):
            return fam
    return "Other"


# Research the engine starts with (sourced Dec 2026). Overridden by a "Competitors" tab in the sheet.
DEFAULT_COMPETITORS = [
    dict(Award="MMA SMARTIES, India", Year="2026",
         Winners="Best in Show: Titan with Amazon Ads. Advertiser of the Year: L'Oréal India. Enabling Technology: Logy.AI.",
         Agencies="Wavemaker India led the medal tally; EssenceMediacom and Mindshare close behind. Amazon Ads took the most Gold credits.",
         Distinguisher="Judges rewarded measurable business impact over creativity; winners linked strategy, execution and hard results, often pairing AI with commerce or first-party data.",
         Gap="Our entries were platform-led case studies without brand-side business KPIs (sales, share, ROI), so they could not compete with brand + agency entries.",
         Action="Cut to 3–4 entries. Co-enter with the brand and its media agency, lead with sales or brand-lift proof, and put one flagship case into Enabling Technology.",
         Source="https://www.freepressjournal.in/press-release/smarties-india-2026-top-wins-spread-across-non-cpg-categories-titan-takes-best-in-show"),
    dict(Award="MMA SMARTIES, Indonesia", Year="2026",
         Winners="Best in Show: OBH Combi. Advertiser of the Year: Unilever Indonesia. Tech Enabler: InMobi Advertising.",
         Agencies="WPP Media (holding), Ogilvy (creative), Mindshare Indonesia (media), M+C Saatchi Performance (independent).",
         Distinguisher="Entries were scored on strategy, execution, results and creative as one connected story; the winning tech enabler was a direct ad-tech competitor.",
         Gap="A competitor (InMobi) won the tech-enabler slot we should target; our 8 entries spread thin across brand categories.",
         Action="Enter the Tech Enabler category with one mediasmart or Ultra Iris case backed by client results, partnered with the local media agency.",
         Source="https://www.fortuneidn.com/business/mma-indonesia-umumkan-pemenang-smarties-indonesia-awards-2026-00-3bbtz-xkjf2g"),
    dict(Award="ET MARTECH+ Awards", Year="2026",
         Winners="MoEngage named MarTech Solution Provider of the Year again.",
         Agencies="Customer-engagement and CRM platforms dominate the solution-provider categories.",
         Distinguisher="The jury favours customer-engagement / lifecycle marketing technology with retention and CRM outcomes.",
         Gap="Ad-tech user-acquisition stories are a weak fit for a martech jury, which explains 0 of 4.",
         Action="Pause, or enter only an ad-tech-specific category with one strong case.",
         Source="https://www.moengage.com/blog/moengage-named-martech-solution-provider-of-the-year-et-martech-awards-2026/"),
    dict(Award="ET Brand Equity DG+ Awards", Year="2026",
         Winners="JioStar won 20 awards; Campaign of the Year: Kingfisher's Good Times Hangout. Google led brand wins with five.",
         Agencies="Publishers and big platforms (JioStar, Google, OpenAI) took most metals; WPP and OMD appear on winning work.",
         Distinguisher="Big, culturally visible campaigns tied to live moments (IPL, AI launches) with publisher partnerships.",
         Gap="We won 4 of 11 but at about $894 per win, roughly double the portfolio average; Appnext went 0 of 2.",
         Action="Keep Newton and mediasmart's strongest client cases; drop Appnext entries here.",
         Source="https://indiantelevision.com/mam/jiostar-wins-20-awards-at-et-digiplus-awards-with-kingfishers-good-times-hangout-named-digital-campaign-of-the-year/"),
    dict(Award="e4m IDMA 2026 | Indian Digital Marketing Awards", Year="2026",
         Winners="UltraTech: Advertiser of the Year. Wavemaker India: Agency of the Year. Mother Dairy & Omnicom Media won Silver.",
         Agencies="Mindshare India won 24 metals; holding-company media agencies dominate.",
         Distinguisher="Strategy plus creativity plus data-driven execution with measurable business outcomes, usually entered by the brand's agency.",
         Gap="Our client Mother Dairy won here through its agency, not through us: the same campaign earned credit elsewhere.",
         Action="Coordinate joint entries with each client's media agency so the platform is credited; enter fewer, stronger cases.",
         Source="https://e4mevents.com/idma-2026/e4m-idma-2026-mother-dairy-and-omnicom-media-win-silver-metal-92.html"),
    dict(Award="e4m Mobile Awards The Maddies 2026", Year="2026",
         Winners="Mindshare India: Agency of the Year (35 metals). UltraTech Cement: Mobile Marketer of the Year.",
         Agencies="Mindshare, EssenceMediacom and Wavemaker India led the tally.",
         Distinguisher="Mobile-first execution with clear performance metrics.",
         Gap="Good conversion (7 of 15) but mDSP went 0 of 1.",
         Action="Keep. Lead with mobile performance proof; mediasmart and Appnext cases convert best.",
         Source="https://www.exchange4media.com/marketing-news/the-maddies-2026-big-wins-for-mindshare-india-and-ultratech-cement-160857.html"),
    dict(Award="Marketing Excellence Awards Indonesia", Year="2026",
         Winners="Telkomsel took 8 awards (reported by Bisnis.com). BCA had been Marketer of the Year three years running.",
         Agencies="Large local brands with their lead agencies.",
         Distinguisher="Big local brands entering many categories with integrated, brand-led work.",
         Gap="1 of 6 at $1,194 per win, the most expensive win in the portfolio.",
         Action="Be selective: one or two Polytron-style cases with clear results only.",
         Source="https://market.bisnis.com/read/20261028/192/2016395/telkomsel-borong-8-marketing-excellence-awards-2026"),
]


def norm_client(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def score_awards(d: pd.DataFrame, keys: list, portfolio_cpw: float) -> pd.DataFrame:
    """Score 0–100 = win rate (55) + cost per win vs portfolio average (30) + sample size (15)."""
    g = d.groupby(keys).agg(Submissions=("Submissions", "sum"), Won=("Won", "sum"), Cost=("Cost (USD)", "sum")).reset_index()
    g = g[g["Submissions"] > 0].copy()
    g["Win rate"] = g["Won"] / g["Submissions"]
    g["Cost per win"] = (g["Cost"] / g["Won"]).where(g["Won"] > 0)
    eff = (portfolio_cpw / g["Cost per win"]).clip(upper=1.5).fillna(0) / 1.5 if portfolio_cpw else 0
    g["Score"] = (g["Win rate"] * 55 + eff * 30 + (g["Submissions"] / 10).clip(upper=1) * 15).round(0)
    g["Verdict"] = pd.cut(g["Score"], [-1, 29.99, 49.99, 69.99, 101], labels=VERDICT_ORDER[::-1]).astype(str)
    g.loc[g["Won"] == 0, "Verdict"] = "Pause"
    g["Small sample"] = g["Submissions"] < 3
    return g.sort_values(["Score", "Won"], ascending=False)


def read_optional_tab(name: str) -> pd.DataFrame | None:
    t = find_tab(tabs, name)
    if t is None or t.empty:
        return None
    t = t.copy()
    t.columns = [str(c).strip() for c in t.columns]
    return t.fillna("").astype(str)


INTEL_CSS = """<style>
.ib {background:linear-gradient(135deg,#0E1A3A,#1C346A); color:#fff; border-radius:16px; padding:20px 22px; margin-bottom:6px;}
.ib h3 {font-family:'Sora','Segoe UI',sans-serif; font-size:18px; margin:0 0 10px; color:#fff;}
.ib ul {margin:0; padding-left:18px;} .ib li {margin:6px 0; color:#DCE3F2; font-size:14px; line-height:1.5;}
.ib b {color:#E8B44A;}
.vc {display:grid; grid-template-columns:repeat(auto-fit,minmax(230px,1fr)); gap:12px;}
.vk {background:#fff; border:1px solid #E4E8EF; border-radius:14px; padding:14px 16px; border-top:4px solid var(--c);}
.vk .t {font-family:'Sora','Segoe UI',sans-serif; font-weight:700; color:#0E1A3A; font-size:15px;}
.vk .n {font-size:12px; color:#6A7389; margin:2px 0 8px;}
.vk .a {font-size:12.5px; color:#3B4560; line-height:1.45; margin-bottom:8px;}
.vk ul {margin:0; padding-left:16px;} .vk li {font-size:12.5px; color:#1D2740; margin:3px 0;}
.cc {background:#fff; border:1px solid #E4E8EF; border-radius:14px; padding:16px 18px; margin-bottom:12px;}
.cc .h {display:flex; justify-content:space-between; gap:12px; align-items:baseline; flex-wrap:wrap;}
.cc .h b {font-family:'Sora','Segoe UI',sans-serif; font-size:15px; color:#0E1A3A;}
.cc .us {font-size:12.5px; font-weight:600; padding:2px 10px; border-radius:999px; background:#F3F5F9; color:#3B4560;}
.cc .g {display:grid; grid-template-columns:repeat(auto-fit,minmax(220px,1fr)); gap:10px 18px; margin-top:10px;}
.cc .g div {font-size:13px; color:#1D2740; line-height:1.5;}
.cc .g span {display:block; font-size:11.5px; font-weight:700; color:#6A7389; text-transform:uppercase; letter-spacing:.04em; margin-bottom:2px;}
.cc .act {margin-top:10px; padding:10px 12px; background:#FFF8EA; border:1px solid #F3DFB4; border-radius:10px; font-size:13px; color:#5A3E06;}
.cc a {font-size:12px; color:#0B7F74;}
.pb2 {background:#fff; border:1px solid #E4E8EF; border-radius:14px; padding:16px 20px; margin-bottom:12px;}
.pb2 h4 {font-family:'Sora','Segoe UI',sans-serif; font-size:15px; color:#0E1A3A; margin:0 0 8px;}
.pb2 li, .pb2 p {font-size:13.5px; color:#1D2740; line-height:1.55;}
</style>"""



def ai_analyst_brief(context: str, research: bool) -> str:
    """Optional: ask Claude (with web search) for an analyst brief. Needs anthropic_api_key in secrets."""
    import anthropic
    client = anthropic.Anthropic(api_key=secret("anthropic_api_key"))
    tools = [{"type": "web_search_20250305", "name": "web_search", "max_uses": 8}] if research else []
    system = ("You are a senior awards analyst for Affle, an Indian ad-tech group whose business units "
              "(mediasmart, mDSP, Appnext, Newton, RevX, Ultra Iris) enter marketing awards with client case studies. "
              "Be specific, numerate and practical. Use short headed sections and bullets. "
              "If you search, check who won the awards Affle lost this year and what set those winners apart. "
              "Always end with a prioritised action list and where to cut or move spend.")
    messages = [{"role": "user", "content": context}]
    out = []
    for _ in range(4):  # handle pause_turn on long searches
        resp = client.messages.create(model=secret("anthropic_model", "claude-sonnet-5-5"), max_tokens=4000,
                                      system=system, messages=messages, tools=tools)
        out += [b.text for b in resp.content if getattr(b, "type", "") == "text"]
        if resp.stop_reason != "pause_turn":
            break
        messages = messages + [{"role": "assistant", "content": resp.content}]
    return "".join(out).strip()


with t_intel:
    html_block(INTEL_CSS)
    dec = df[(df["Status"] == "Declared") & (df["Submissions"] > 0)].copy()
    if dec.empty:
        st.info("The engine needs at least one Declared award. Log results in the sheet (Status = Declared, Won = number of wins).")
        st.stop()

    port_cpw = dec["Cost (USD)"].sum() / dec["Won"].sum() if dec["Won"].sum() else 0
    port_rate = dec["Won"].sum() / dec["Submissions"].sum()
    sc = score_awards(dec, ["Award"], port_cpw)
    sc_bu = score_awards(dec, ["BU", "Award"], port_cpw)
    sc["Family"] = sc["Award"].map(award_family)
    fam = dec.assign(Family=dec["Award"].map(award_family)).groupby("Family").agg(
        S=("Submissions", "sum"), W=("Won", "sum"), C=("Cost (USD)", "sum"))
    fam_bu = dec.assign(Family=dec["Award"].map(award_family)).groupby(["Family", "BU"]).agg(
        S=("Submissions", "sum"), W=("Won", "sum"))

    # ---- clients ----------------------------------------------------------
    crow = []
    for _, r in df[df["Status"] != "Upcoming"].iterrows():
        for nme, n in parse_case_studies(r["Case Studies Submitted"]):
            crow.append(dict(Key=norm_client(nme), Client=nme, BU=r["BU"], Award=r["Award"], Status=r["Status"], S=n, W=0))
        for nme, n in parse_case_studies(r["Case Studies Won"]):
            crow.append(dict(Key=norm_client(nme), Client=nme, BU=r["BU"], Award=r["Award"], Status=r["Status"], S=0, W=n))
    cl = pd.DataFrame(crow)
    if not cl.empty:
        disp = cl.groupby("Key")["Client"].agg(lambda s: s.value_counts().index[0])
        cl["Client"] = cl["Key"].map(disp)
        cl["DS"] = cl["S"].where(cl["Status"] == "Declared", 0)
        cagg = cl.groupby("Client").agg(Entries=("S", "sum"), Declared=("DS", "sum"), Wins=("W", "sum"),
                                        BUs=("BU", lambda s: ", ".join(sorted(set(s), key=str.lower))),
                                        WonAt=("Award", lambda s: s.nunique())).reset_index()
        won_at = cl[cl["W"] > 0].groupby("Client")["Award"].agg(lambda s: sorted(set(s)))
        cagg["Won at"] = cagg["Client"].map(won_at).apply(lambda v: v if isinstance(v, list) else [])
        cagg["Win rate"] = (cagg["Wins"] / cagg["Declared"]).where(cagg["Declared"] > 0)
    else:
        cagg = pd.DataFrame(columns=["Client", "Entries", "Declared", "Wins", "BUs", "Won at", "Win rate"])
    camp = read_optional_tab("Campaigns")
    status_map = {}
    if camp is not None and "Client" in camp.columns:
        stc = next((c for c in camp.columns if "status" in c.lower()), None)
        if stc:
            status_map = {norm_client(c): s.strip().title() for c, s in zip(camp["Client"], camp[stc]) if s.strip()}
    cagg["Campaign"] = cagg["Client"].map(lambda c: status_map.get(norm_client(c), "Unknown"))
    use_camp = bool(status_map)  # campaign status is optional: everything about it stays hidden until the tab is filled

    # ---- upcoming ----------------------------------------------------------
    up_names = list(dict.fromkeys(df.loc[df["Status"] == "Upcoming", "Award"].tolist()))
    up_tab = read_optional_tab("Upcoming")
    deadlines, interest = {}, {}
    if up_tab is not None and len(up_tab.columns) >= 2:
        icol = next((c for c in up_tab.columns if "interest" in c.lower()), None)
        for i, (a, d) in enumerate(zip(up_tab.iloc[:, 0], up_tab.iloc[:, 1])):
            if a.strip():
                deadlines[a.strip()] = " ".join(d.split())
                if icol:
                    interest[a.strip()] = " ".join(str(up_tab.iloc[i][icol]).split())
                if a.strip() not in up_names:
                    up_names.append(a.strip())

    def upcoming_reco(name: str):
        note = interest.get(name, "")
        if re.search(r"not relevant|no interest|skip|not interested", note, re.I):
            return "Skip", f"BU feedback in the Upcoming tab: {note}", "—"
        f = award_family(name)
        if f in fam.index and fam.loc[f, "S"] >= 3:
            rate = fam.loc[f, "W"] / fam.loc[f, "S"]
            cpw = fam.loc[f, "C"] / fam.loc[f, "W"] if fam.loc[f, "W"] else None
            best = (fam_bu.loc[f].assign(r=lambda x: x.W / x.S).query("S >= 1 and W > 0")
                    .sort_values(["r", "W"], ascending=False).index.tolist()[:3]) if f in fam_bu.index.get_level_values(0) else []
            if rate >= 0.6:
                verdict = "Enter"
            elif rate >= 0.35:
                verdict = "Enter selectively"
            else:
                verdict = "Be cautious"
            why = (f"{f} awards: {int(fam.loc[f, 'W'])} wins from {int(fam.loc[f, 'S'])} entries ({rate:.0%})"
                   + (f", ${cpw:,.0f} per win" if cpw else ""))
            return verdict, why, ", ".join(best) or "—"
        return "New stage: test", "No track record with this organiser yet. Enter 1–2 of your strongest cases to test it.", "Strongest BU cases"

    upc = pd.DataFrame([dict(Award=n, Deadline=deadlines.get(n, ""), **dict(zip(["Recommendation", "Why", "Lead with"], upcoming_reco(n))))
                        for n in up_names]) if up_names else pd.DataFrame()

    # ---- sub-navigation ----------------------------------------------------
    INTEL_HELP = {
        "Analyst brief": "**What it is:** an automatic analyst summary of every declared award.\n\n"
                         "- It rewrites itself whenever you update **Won**, **Status** or **Cost** in the sheet and click *Refresh data*.\n"
                         "- **Double down / Pause / Be selective** come from the Award scorecard.\n"
                         "- *Re-enter* clients come from the Case Studies columns.\n"
                         "- Use the sidebar filters (e.g. one BU) to get a brief for just that slice.",
        "Award scorecard": "**What it is:** a 0–100 score and a verdict for every declared award.\n\n"
                           "- **Score** = win rate (55) + cost per win vs average (30) + number of entries (15).\n"
                           "- **Verdicts:** Double down 70+, Keep 50–69, Be selective 30–49, Pause below 30 or no wins.\n"
                           "- In the bubble chart, **bottom-right is best** (high win rate, low cost per win); bigger bubble = more entries.\n"
                           "- Ticked *<3 entries* means the verdict is provisional.",
        "BU priorities": "**What it is:** a plan for one business unit.\n\n"
                         "- Pick the BU in the dropdown.\n"
                         "- The four cards sort that BU's awards into Double down, Keep, Be selective and Pause.\n"
                         "- **Next-cycle plan** judges each upcoming award by how that organiser has gone for us before. "
                         "Write *not relevant* in the Upcoming tab's BU Interest column to mark an award **Skip**.",
        "Case studies": "**What it is:** which client case studies to re-enter, rework or retire.\n\n"
                        "- Win rate uses the Case Studies Submitted / Won columns.\n"
                        "- **Target next** lists upcoming awards from organisers where that client has already won.",
        "Competitors": "**What it is:** who won the awards we lost, what set them apart and our next move.\n\n"
                       "- Content comes from the sheet's **Competitors** tab, so anyone can edit or add rows.\n"
                       "- *Our result* is calculated live from the Entries tab.\n"
                       "- After a new result, ask Claude in chat to research the winners and update this tab.",
        "Cost optimisation": "**What it is:** where the money goes and how to spend it better.\n\n"
                             "- *Spend by verdict* shows how much goes to awards we should pause.\n"
                             "- *Cost per win by BU*: bars above the dotted line cost more than average.\n"
                             "- Use the **Reallocation simulator** to test moving budget (its own ⓘ explains the sliders).",
        "Playbook": "**What it is:** the rules for deciding and writing entries.\n\n"
                    "- Run every entry through the **10-point gate**; submit only at 8+.\n"
                    "- The calendar at the bottom reads the **Upcoming** tab and Upcoming rows in Entries.",
    }
    vc1, vc2 = st.columns([0.86, 0.14], vertical_alignment="center")
    with vc1:
        view = st.segmented_control(
            "View", list(INTEL_HELP), default="Analyst brief", key="intel_view",
            label_visibility="collapsed") or "Analyst brief"
    with vc2:
        how_to(INTEL_HELP[view], "How to use")
    st.caption(f"Scores re-calculate from the Google Sheet every refresh · {len(sc)} declared programs · "
               f"portfolio win rate {port_rate:.0%} · average ${port_cpw:,.0f} per win")

    # ===== Analyst brief =====================================================
    if view == "Analyst brief":
        dd = sc[sc["Verdict"] == "Double down"]
        pz = sc[sc["Verdict"] == "Pause"]
        sel = sc[sc["Verdict"] == "Be selective"]
        pause_spend = pz["Cost"].sum()
        best_bu = (dec.groupby("BU").agg(S=("Submissions", "sum"), W=("Won", "sum"))
                   .assign(r=lambda x: x.W / x.S).query("S >= 3").sort_values("r", ascending=False))
        reentry = cagg[(cagg["Wins"] > 0) & (cagg["Campaign"] != "Ended") & (cagg["Win rate"].fillna(1) >= 0.5)].sort_values(["Wins", "Win rate"], ascending=False)
        rework = cagg[(cagg["Declared"] >= 3) & (cagg["Wins"] == 0)]
        bullets = [
            f"<b>{int(dec['Won'].sum())} wins from {int(dec['Submissions'].sum())} declared entries</b> ({port_rate:.0%}) "
            f"at ${port_cpw:,.0f} per win across {len(sc)} programs.",
            ("<b>Double down:</b> " + ", ".join(f"{a} ({int(w)}/{int(s)})" for a, w, s in dd[["Award", "Won", "Submissions"]].head(5).values))
            if len(dd) else "No award is in Double-down territory yet.",
            (f"<b>Pause:</b> {', '.join(pz['Award'].head(5))}. These cost ${pause_spend:,.0f} "
             f"({pause_spend / dec['Cost (USD)'].sum():.0%} of declared spend) for {int(pz['Won'].sum())} win{'' if int(pz['Won'].sum()) == 1 else 's'}.") if len(pz) else
            "No award needs pausing.",
            (f"<b>Be selective:</b> {', '.join(sel['Award'].head(4))}. Keep only the strongest 1–2 case studies per BU.") if len(sel) else "",
            (f"<b>Strongest BU:</b> {best_bu.index[0]} ({best_bu.iloc[0]['r']:.0%} win rate). "
             f"<b>Weakest:</b> {best_bu.index[-1]} ({best_bu.iloc[-1]['r']:.0%}).") if len(best_bu) >= 2 else "",
            ("<b>Re-enter these winning case studies:</b> " + ", ".join(reentry["Client"].head(6))
             + ".") if len(reentry) else "",
            ("<b>Rework or retire:</b> " + ", ".join(rework["Client"].head(6)) + " have 3+ declared entries and no wins.") if len(rework) else "",
            "<b>Pattern behind our losses:</b> the awards we lost were won by brand + media-agency entries proving business results, "
            "and tech-enabler slots went to platforms such as InMobi and Amazon Ads. See the Competitors view.",
        ]
        if len(upc):
            go_ = upc[upc["Recommendation"].isin(["Enter", "Enter selectively"])]["Award"].head(4).tolist()
            bullets.append("<b>Next cycle:</b> " + (("prioritise " + ", ".join(go_) + ". ") if go_ else "") +
                           "See BU priorities for who should enter what.")
        html_block(INTEL_CSS + '<div class="ib"><h3>Analyst read-out</h3><ul>' +
                   "".join(f"<li>{b}</li>" for b in bullets if b) + "</ul></div>")

        if secret("anthropic_api_key"):  # whole block stays hidden until a key is added
            st.write("")
            st.markdown("**Deep-dive brief with live research (Claude)**")
            research = st.toggle("Research competitor winners on the web", value=True)
            if st.button("Generate analyst brief", icon=":material/auto_awesome:", type="primary"):
                ctx = ("Affle awards data (declared awards, scored by our engine):\n" +
                       sc[["Award", "Submissions", "Won", "Cost", "Win rate", "Cost per win", "Score", "Verdict"]].round(2).to_csv(index=False) +
                       "\nBy BU and award:\n" + sc_bu[["BU", "Award", "Submissions", "Won", "Cost", "Verdict"]].round(2).to_csv(index=False) +
                       "\nClient case studies:\n" + cagg[["Client", "Entries", "Wins", "BUs"] + (["Campaign"] if use_camp else [])].to_csv(index=False) +
                       ("\nUpcoming awards:\n" + upc.to_csv(index=False) if len(upc) else "") +
                       f"\nToday is {datetime.now():%d %b %Y}. Write: 1) headline, 2) per-BU priorities, 3) where we lose and why vs "
                       "this year's winners, 4) cost optimisation with $ figures, 5) case studies to re-enter, 6) action list.")
                with st.spinner("Claude is analysing and researching… (about a minute)"):
                    try:
                        st.session_state["ai_brief"] = ai_analyst_brief(ctx, research)
                    except Exception as e:
                        st.error(f"Couldn't generate the brief: {e}")
            if st.session_state.get("ai_brief"):
                with st.container(border=True):
                    st.markdown(st.session_state["ai_brief"])

    # ===== Award scorecard ===================================================
    elif view == "Award scorecard":
        counts = sc["Verdict"].value_counts()
        mini_cards([(v, str(int(counts.get(v, 0))), VERDICT_ACTION[v].split(";")[0], VERDICT_COLORS[v]) for v in VERDICT_ORDER])
        with st.container(border=True):
            fig = px.scatter(sc, x="Win rate", y="Cost per win", size="Submissions", color="Verdict",
                             color_discrete_map=VERDICT_COLORS, hover_name="Award", size_max=42,
                             category_orders={"Verdict": VERDICT_ORDER},
                             title="Win rate vs cost per win (bubble = entries)")
            fig.add_hline(y=port_cpw, line_dash="dot", line_color="#8A92A6",
                          annotation_text=f"avg ${port_cpw:,.0f}/win", annotation_position="top left")
            fig.update_xaxes(tickformat=".0%", title="Win rate")
            fig.update_yaxes(title="Cost per win (US$)")
            chart(fig, 420)
        tbl = sc[["Award", "Verdict", "Score", "Submissions", "Won", "Win rate", "Cost", "Cost per win", "Small sample"]].copy()
        tbl["Next step"] = tbl["Verdict"].map(VERDICT_ACTION)
        show_df(tbl, hide_index=True, width="stretch", column_config={
            "Award": st.column_config.TextColumn(width="large"),
            "Score": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%d"),
            "Win rate": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
            "Cost": st.column_config.NumberColumn("Cost (US$)", format="localized"),
            "Cost per win": st.column_config.NumberColumn("Cost/win (US$)", format="localized"),
            "Small sample": st.column_config.CheckboxColumn("<3 entries"),
            "Next step": st.column_config.TextColumn(width="large")})
        with st.expander("How the score works"):
            st.markdown("**Score (0–100)** = win rate × 55 + cost efficiency × 30 + sample size × 15.\n\n"
                        "- *Cost efficiency* compares the award's cost per win with the portfolio average (capped at 1.5× better).\n"
                        "- *Sample size* reaches full marks at 10 entries, so one lucky win doesn't look like a sure thing.\n\n"
                        "**Verdicts:** Double down 70+, Keep 50–69, Be selective 30–49, Pause under 30 or zero wins. "
                        "Awards with fewer than 3 entries are flagged: treat their verdict as provisional.")

    # ===== BU priorities =====================================================
    elif view == "BU priorities":
        bus = sorted(dec["BU"].unique(), key=str.lower)
        pick = st.selectbox("Business unit", bus, key="intel_bu")
        b = sc_bu[sc_bu["BU"] == pick]
        bd = dec[dec["BU"] == pick]
        bw, bs, bc = bd["Won"].sum(), bd["Submissions"].sum(), bd["Cost (USD)"].sum()
        mini_cards([("Win rate", f"{bw / bs:.0%}" if bs else "–", f"{int(bw)} wins / {int(bs)} entries", "#0ea99b"),
                    ("Spend (declared)", money(bc), f"{bc / dec['Cost (USD)'].sum():.0%} of portfolio", "#7c6ff0"),
                    ("Cost per win", money(bc / bw, 0) if bw else "–", f"portfolio ${port_cpw:,.0f}", "#ef5da8"),
                    ("Pending", str(int(df[(df.BU == pick) & (df.Status == "Pending")]["Submissions"].sum())), "entries awaiting results", "#f2a53c")])
        cards = ""
        for v in VERDICT_ORDER:
            rows = b[b["Verdict"] == v]
            items = "".join(f"<li>{esc(a)} — {int(w)}/{int(s)}{' · $' + format(c, ',.0f') + '/win' if pd.notna(c) else ''}</li>"
                            for a, w, s, c in rows[["Award", "Won", "Submissions", "Cost per win"]].values) or "<li>None</li>"
            cards += (f'<div class="vk" style="--c:{VERDICT_COLORS[v]}"><div class="t">{v}</div>'
                      f'<div class="n">{len(rows)} award(s)</div><div class="a">{VERDICT_ACTION[v]}</div><ul>{items}</ul></div>')
        html_block(INTEL_CSS + f'<div class="vc">{cards}</div>')
        if len(upc):
            st.write("")
            section(f"Next-cycle plan for {pick}", "Upcoming awards, judged on how this organiser has gone for us before")
            u = upc.copy()
            u[f"{pick} fit"] = u["Award"].map(lambda a: (
                lambda f: (f"{int(fam_bu.loc[(f, pick), 'W'])}/{int(fam_bu.loc[(f, pick), 'S'])} with this organiser"
                           if (f, pick) in fam_bu.index else "No history"))(award_family(a)))
            show_df(u[["Award", "Deadline", "Recommendation", f"{pick} fit", "Why"]], hide_index=True, width="stretch",
                    column_config={"Award": st.column_config.TextColumn(width="medium"), "Why": st.column_config.TextColumn(width="large")})
        ccs = cagg[cagg["BUs"].str.contains(re.escape(pick), case=False, na=False)].sort_values(["Wins", "Entries"], ascending=False)
        if len(ccs):
            section(f"{pick} case studies to lead with")
            show_df(ccs[["Client", "Entries", "Wins", "Win rate"] + (["Campaign"] if use_camp else [])].head(10), hide_index=True, width="stretch",
                    column_config={"Win rate": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1)})

    # ===== Case studies ======================================================
    elif view == "Case studies":
        if cagg.empty:
            st.info("Fill the Case Studies Submitted / Won columns in the sheet to unlock this view.")
        else:
            def target(r):
                if r["Wins"] > 0 and r["Campaign"] == "Ended":
                    return "Archive: campaign ended (use as credential)"
                if r["Wins"] > 0 and (pd.isna(r["Win rate"]) or r["Win rate"] >= 0.5):
                    return "Re-enter: proven winner"
                if r["Wins"] > 0:
                    return "Re-enter selectively"
                if r["Declared"] >= 3:
                    return "Rework story or retire"
                if r["Declared"] == 0:
                    return "Awaiting first result"
                return "Needs stronger proof"
            cagg["Plan"] = cagg.apply(target, axis=1)
            fams_won = cl[cl["W"] > 0].assign(F=cl["Award"].map(award_family)).groupby("Client")["F"].agg(lambda s: set(s))
            cagg["Target next"] = cagg["Client"].map(lambda c: ", ".join(
                [n for n in up_names if award_family(n) in fams_won.get(c, set())][:3]) or "—")
            k = cagg["Plan"].value_counts()
            mini_cards([("Proven winners", str(int(k.get("Re-enter: proven winner", 0))), "re-enter next cycle", "#0ea99b"),
                        ("Selective", str(int(k.get("Re-enter selectively", 0))), "pick categories carefully", "#3b8fd6"),
                        ("Rework / retire", str(int(k.get("Rework story or retire", 0))), "3+ entries, no wins", "#ef5da8"),
                        ("Awaiting result", str(int(k.get("Awaiting first result", 0))), "no declared entry yet", "#f2a53c")])
            show_df(cagg.sort_values(["Wins", "Entries"], ascending=False)[
                ["Client", "BUs", "Entries", "Wins", "Win rate"] + (["Campaign"] if use_camp else []) + ["Plan", "Target next"]],
                hide_index=True, width="stretch", column_config={
                    "Win rate": st.column_config.ProgressColumn(format="percent", min_value=0, max_value=1),
                    "Target next": st.column_config.TextColumn(width="large")})
            if use_camp:
                st.caption("**Campaign** comes from the Campaigns tab in the sheet (Client, BU, Campaign status = Ongoing / Ended). "
                           "Ongoing winners are the best re-entry bets because the jury can see fresh results.")

    # ===== Competitors =======================================================
    elif view == "Competitors":
        comp = read_optional_tab("Competitors")
        if comp is not None and "Award" in comp.columns:
            alias = {"who won": "Winners", "winners": "Winners", "leading agencies / players": "Agencies", "agencies": "Agencies",
                     "what set winners apart": "Distinguisher", "distinguisher": "Distinguisher", "our gap": "Gap", "gap": "Gap",
                     "next move": "Action", "next action": "Action", "action": "Action", "source": "Source", "year": "Year", "award": "Award"}
            comp = comp.rename(columns={c: alias.get(c.strip().lower(), c) for c in comp.columns})
            comp_rows = [r for r in comp.to_dict("records") if str(r.get("Award", "")).strip()]
        else:
            comp_rows = DEFAULT_COMPETITORS
        st.caption("Who won where we lost, what set them apart, and our next move. Edit or add rows in the "
                   "sheet's Competitors tab; the generated brief in Analyst brief can research new winners.")
        res = sc.set_index("Award")
        for r in comp_rows:
            a = r.get("Award", "")
            us = (f"Our result: {int(res.loc[a, 'Won'])}/{int(res.loc[a, 'Submissions'])} · {res.loc[a, 'Verdict']}"
                  if a in res.index else "Our result: not declared")
            src = r.get("Source", "")
            html_block(INTEL_CSS + f'''<div class="cc"><div class="h"><b>{esc(a)} {esc(r.get("Year", ""))}</b>
              <span class="us">{esc(us)}</span></div><div class="g">
              <div><span>Who won</span>{esc(r.get("Winners", ""))}</div>
              <div><span>Leading agencies / players</span>{esc(r.get("Agencies", ""))}</div>
              <div><span>What set winners apart</span>{esc(r.get("Distinguisher", ""))}</div>
              <div><span>Our gap</span>{esc(r.get("Gap", ""))}</div></div>
              <div class="act"><b>Next move:</b> {esc(r.get("Action", ""))}</div>
              {f'<a href="{esc(src)}" target="_blank" rel="noopener">Source</a>' if src.startswith("http") else ""}</div>''')
        html_block(INTEL_CSS + '''<div class="pb2"><h4>The common distinguisher</h4><ul>
          <li><b>Brand-led entries win.</b> Winners entered with the brand and its media agency and led with business outcomes (sales, share, ROI), not platform features.</li>
          <li><b>Credit leaks to agencies.</b> Our client work (for example Mother Dairy at IDMA) won through the agency's entry. Joint entries keep Affle on the trophy.</li>
          <li><b>Tech-enabler categories are our natural lane.</b> InMobi (SMARTIES Indonesia), Logy.AI and Amazon Ads (SMARTIES India) took the platform slots we should contest.</li>
          <li><b>AI + commerce + first-party data</b> was the 2026 storyline juries rewarded most.</li></ul></div>''')

    # ===== Cost optimisation =================================================
    elif view == "Cost optimisation":
        sv = sc.groupby("Verdict").agg(Spend=("Cost", "sum"), Wins=("Won", "sum"), Programs=("Award", "count")).reindex(VERDICT_ORDER).fillna(0).reset_index()
        sv["Cost per win"] = (sv["Spend"] / sv["Wins"]).where(sv["Wins"] > 0)
        c1, c2 = st.columns([1.1, 1])
        with c1.container(border=True):
            fig = px.bar(sv, x="Verdict", y="Spend", color="Verdict", color_discrete_map=VERDICT_COLORS, text_auto=",.0f",
                         title="Declared spend by verdict (US$)", labels={"Spend": "US$"})
            chart(fig.update_layout(showlegend=False), 330)
        with c2.container(border=True):
            bcpw = dec.groupby("BU").agg(C=("Cost (USD)", "sum"), W=("Won", "sum")).assign(cpw=lambda x: x.C / x.W.where(x.W > 0)).reset_index()
            fig = px.bar(bcpw.sort_values("cpw"), x="BU", y="cpw", color="BU", color_discrete_map=COLORS, text_auto=",.0f",
                         title="Cost per win by BU (US$)", labels={"cpw": "Cost per win"})
            fig.add_hline(y=port_cpw, line_dash="dot", line_color="#8A92A6", annotation_text="portfolio avg")
            chart(fig.update_layout(showlegend=False), 330)

        sh1, sh2 = st.columns([0.86, 0.14], vertical_alignment="bottom")
        with sh1:
            section("Reallocation simulator", "Move budget from weak stages to strong ones and see the projected effect")
        with sh2:
            how_to("**What it does:** estimates what happens if you move entry budget from weak awards "
                   "(*Pause* and *Be selective*) to strong ones (*Double down* and *Keep*).\n\n"
                   "**Slider 1 – How well extra entries convert:** extra entries are usually your second-best case studies, "
                   "so they win less often than today's. *Realistic (70%)* assumes they win at 70% of today's rate in strong awards.\n\n"
                   "**Slider 2 – Share of spend to move:** 50% means half of the money spent on weak awards is moved.\n\n"
                   "**Reading the cards:**\n"
                   "- *Budget moved* – dollars shifted (anything strong awards can't absorb is shown as savings).\n"
                   "- *Extra entries* – how many more entries that money buys in strong awards.\n"
                   "- *Net wins* – wins gained minus wins given up by cutting weak entries.\n"
                   "- *New cost per win* – what each win would cost after the move.\n\n"
                   "It is a planning estimate, not a guarantee: strong awards have a limited number of relevant categories.",
                   "How to use")
        weak = sv[sv["Verdict"].isin(["Pause", "Be selective"])]["Spend"].sum()
        strong = sc[sc["Verdict"].isin(["Double down", "Keep"])]
        strong_cpe = strong["Cost"].sum() / strong["Submissions"].sum() if strong["Submissions"].sum() else 0
        strong_rate = strong["Won"].sum() / strong["Submissions"].sum() if strong["Submissions"].sum() else 0
        realism = st.select_slider("How well extra entries convert vs today", ["Cautious (50%)", "Realistic (70%)", "Same as today (100%)"],
                                   value="Realistic (70%)")
        rf = {"Cautious (50%)": 0.5, "Realistic (70%)": 0.7, "Same as today (100%)": 1.0}[realism]
        pct = st.slider("Share of Pause + Be selective spend to move", 0, 100, 50, 5, format="%d%%")
        moved = weak * pct / 100
        lost_wins = sc[sc["Verdict"].isin(["Pause", "Be selective"])]["Won"].sum() * pct / 100
        cap = strong["Submissions"].sum() * 0.5  # strong stages can absorb ~50% more entries before categories run out
        extra_entries = min(moved / strong_cpe if strong_cpe else 0, cap)
        unused = max(moved - extra_entries * strong_cpe, 0)
        gained = extra_entries * strong_rate * rf
        new_cpw = dec["Cost (USD)"].sum() / max(dec["Won"].sum() - lost_wins + gained, 1)
        mini_cards([("Budget moved", money(moved), (f"{money(unused)} left over as savings" if unused > 1 else f"of {money(weak)} in weak stages"), "#7c6ff0"),
                    ("Extra entries", f"{extra_entries:.0f}", f"at ${strong_cpe:,.0f} per entry in strong stages", "#3b8fd6"),
                    ("Net wins", f"{gained - lost_wins:+.1f}", f"+{gained:.1f} gained, −{lost_wins:.1f} given up", "#0ea99b"),
                    ("New cost per win", money(new_cpw, 0), f"was ${port_cpw:,.0f}", GOLD)])
        st.caption("Extra entries are converted at the strong stages' current win rate, discounted by the setting above, "
                   "because the best case studies are entered first. Extra entries are capped at +50% of today's entries in strong stages "
                   "(they have limited relevant categories); any budget beyond that is shown as savings.")
        html_block(INTEL_CSS + f'''<div class="pb2"><h4>Spend rules the engine recommends</h4><ul>
          <li><b>Entry caps by verdict:</b> Double down = no cap (best cases only); Keep = same as last year; Be selective = max 2 per BU; Pause = 0–1 flagship.</li>
          <li><b>Kill switch:</b> any stage at 0 wins after 4+ entries goes to Pause until a strategy change.</li>
          <li><b>Cost ceiling:</b> don't enter where expected cost per win exceeds 1.5× portfolio average (${port_cpw * 1.5:,.0f}).</li>
          <li><b>Early-bird fees:</b> track deadlines in the Upcoming tab and submit before late-fee windows open.</li>
          <li><b>Joint entries:</b> co-entering with the client's agency often splits the fee and raises win odds.</li></ul></div>''')

    # ===== Playbook ==========================================================
    else:
        html_block(INTEL_CSS + '''
        <div class="pb2"><h4>1 · Tier every award before you enter</h4><ul>
          <li><b>Tier 1 (always):</b> stages with Double-down verdicts, enter your best 3–6 cases.</li>
          <li><b>Tier 2 (selective):</b> Keep / Be-selective stages, 1–2 cases per BU with hard numbers.</li>
          <li><b>Tier 3 (test):</b> new organisers, one flagship case to learn the jury.</li>
          <li><b>No-go:</b> Pause stages and juries that don't fit ad-tech (e.g. CRM-focused martech awards).</li></ul></div>
        <div class="pb2"><h4>2 · 10-point entry gate (score 8+ to submit)</h4><ol>
          <li>Clear business objective set by the brand, not the platform.</li>
          <li>One sharp insight in one sentence.</li>
          <li>Idea explained in under 50 words.</li>
          <li>Results vs a baseline or control (sales, ROAS, installs, brand lift).</li>
          <li>At least one third-party or client-verified metric.</li>
          <li>Client sign-off and, ideally, a quote.</li>
          <li>Category fit checked against last year's winners.</li>
          <li>Agency / brand co-entry agreed so Affle is credited.</li>
          <li>Campaign still live or ended within the eligibility window.</li>
          <li>2-minute case video or strong visuals ready.</li></ol></div>
        <div class="pb2"><h4>3 · Write entries the way winners do</h4><ul>
          <li>Structure: Challenge → Insight → Idea → Execution → Results (≈ 10 / 20 / 20 / 20 / 30%).</li>
          <li>Lead with the brand's business result; the platform is the "how", not the hero.</li>
          <li>Name the AI / data / commerce mechanism concretely; 2026 juries rewarded this most.</li>
          <li>Use the same campaign in categories that fit (effectiveness, mobile, programmatic) rather than many weak categories.</li></ul></div>
        <div class="pb2"><h4>4 · BU angles</h4><ul>
          <li><b>mediasmart:</b> CTV and programmatic effectiveness for big Indian brands; strongest at Agency Reporter, Adgully, e4m.</li>
          <li><b>mDSP:</b> Domino's performance story converts at programmatic awards; avoid broad brand awards.</li>
          <li><b>Appnext:</b> on-device discovery for app installs; best at programmatic and mobile awards, weak at ET.</li>
          <li><b>Newton:</b> Kiddopia and MakeMyTrip storytelling won at ET DG+; keep entries tight.</li>
          <li><b>RevX / Ultra Iris:</b> SEA retargeting and CTV; target tech-enabler categories in Indonesia.</li>
          <li><b>Jampp:</b> app-marketing and retargeting for big SEA apps (Tokopedia won at MEA Indonesia); lead with
              re-engagement and ROAS proof, and target mobile and performance categories in Indonesia and SEA.</li></ul></div>''')
        if len(upc):
            section("Calendar and recommendations", "From the Upcoming tab and upcoming rows in Entries")
            show_df(upc, hide_index=True, width="stretch", column_config={"Why": st.column_config.TextColumn(width="large")})
