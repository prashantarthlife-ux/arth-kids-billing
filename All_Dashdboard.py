import base64
import datetime
import glob
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import uuid
import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

# ==============================================================================
# AUTO-RUN STREAMLIT WHEN LAUNCHED DIRECTLY VIA `python` / `py`
# ==============================================================================
try:
  from streamlit.runtime.scriptrunner import get_script_run_ctx

  if get_script_run_ctx() is None:
    cmd = [
        sys.executable,
        "-m",
        "streamlit",
        "run",
        os.path.abspath(__file__),
    ]
    raise SystemExit(subprocess.call(cmd))
except SystemExit:
  raise
except Exception:
  pass

# ==============================================================================
# 1. PAGE CONFIG & EXECUTIVE STYLING
# ==============================================================================
st.set_page_config(
    page_title="ARTH LIFE Kids Fashion — Analytics Hub",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def _html(raw_html: str):
  """Flatten HTML lines so Markdown never treats indented tags as code blocks."""
  lines = [ln.strip() for ln in raw_html.strip().splitlines() if ln.strip()]
  st.markdown("".join(lines), unsafe_allow_html=True)


def _to_safe_date(val, fallback: datetime.date) -> datetime.date:
  """Safely convert any date/timestamp/string value to datetime.date without NaT."""
  if val is None:
    return fallback
  if isinstance(val, datetime.datetime):
    return fallback if pd.isna(val) else val.date()
  if isinstance(val, datetime.date):
    return val
  ts = pd.to_datetime(val, errors="coerce")
  if pd.isna(ts):
    return fallback
  return ts.date()


def _fmt_date(val, fmt: str = "%d %b %Y") -> str:
  """Safely format a date/timestamp/NaT value for display."""
  if val is None:
    return "N/A"
  try:
    if pd.isna(val):
      return "N/A"
  except Exception:
    pass
  if isinstance(val, datetime.datetime):
    return val.strftime(fmt)
  if isinstance(val, datetime.date):
    return val.strftime(fmt)
  ts = pd.to_datetime(val, errors="coerce")
  if pd.isna(ts):
    return "N/A"
  return ts.date().strftime(fmt)


def _style_fig(
    fig: go.Figure,
    height: int = 360,
    margins: dict = None,
    showlegend: bool = True,
    hovermode: str = "closest",
) -> go.Figure:
  """Apply consistent executive SaaS styling to Plotly figures."""
  m = margins or dict(l=14, r=18, t=34, b=26)
  fig.update_layout(
      height=height,
      margin=m,
      paper_bgcolor="rgba(0,0,0,0)",
      plot_bgcolor="rgba(0,0,0,0)",
      hovermode=hovermode,
      showlegend=showlegend,
      font=dict(
          family="Plus Jakarta Sans, sans-serif", size=11.5, color="#1E293B"
      ),
      hoverlabel=dict(
          bgcolor="#0F172A",
          bordercolor="#334155",
          font=dict(
              family="Plus Jakarta Sans, sans-serif", size=12, color="#FFFFFF"
          ),
      ),
      legend=dict(
          orientation="h",
          yanchor="bottom",
          y=1.03,
          xanchor="right",
          x=1,
          bgcolor="rgba(255,255,255,0.75)",
          font=dict(size=11.5, color="#1E293B"),
      ),
  )
  fig.update_xaxes(
      showgrid=False, zeroline=False, tickfont=dict(color="#475569", size=11)
  )
  fig.update_yaxes(
      showgrid=True,
      gridcolor="#EEF2F6",
      zeroline=False,
      tickfont=dict(color="#475569", size=11),
  )
  return fig


def _to_excel_bytes(data_or_sheets, sheet_name: str = "Report") -> bytes:
  """Export a DataFrame or dict of {sheet_name: df} to an Excel (.xlsx) byte stream."""
  out = io.BytesIO()
  sheets = (
      data_or_sheets
      if isinstance(data_or_sheets, dict)
      else {sheet_name: data_or_sheets}
  )
  clean_sheets = {}
  for s_nm, raw_df in sheets.items():
    safe_s = re.sub(r"[\\/*?:\[\]]", "", str(s_nm or "Report"))[:31] or "Report"
    while safe_s in clean_sheets:
      safe_s = (safe_s[:28] + f"_{len(clean_sheets)+1}")[:31]
    cdf = raw_df.copy() if raw_df is not None else pd.DataFrame()
    for col in cdf.columns:
      if isinstance(cdf[col].dtype, pd.DatetimeTZDtype):
        cdf[col] = cdf[col].dt.tz_localize(None)
    clean_sheets[safe_s] = cdf

  try:
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
      for s_nm, cdf in clean_sheets.items():
        cdf.to_excel(writer, sheet_name=s_nm, index=False)
  except Exception:
    with pd.ExcelWriter(out) as writer:
      for s_nm, cdf in clean_sheets.items():
        cdf.to_excel(writer, sheet_name=s_nm, index=False)
  out.seek(0)
  return out.getvalue()


_html("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Plus Jakarta Sans', sans-serif !important;
}
.stApp {
    background: linear-gradient(180deg, #F8FAFC 0%, #EEF2FF 45%, #F4F6FB 100%);
    overflow-x: hidden;
}

#MainMenu, footer { visibility: hidden; }
header[data-testid="stHeader"] { background: transparent !important; }
[data-testid="stToolbar"] { visibility: hidden; }

.block-container {
    padding-top: 1.0rem !important;
    padding-bottom: 2.4rem !important;
    padding-left: 1.8rem !important;
    padding-right: 1.8rem !important;
    max-width: 100% !important;
}

section[data-testid="stSidebar"] {
    background-color: #FFFFFF;
    border-right: 1px solid #E2E8F0;
}

/* Login Card */
.login-wrap {
    max-width: 440px;
    margin: 56px auto 18px auto;
    background: #FFFFFF;
    border-radius: 24px;
    padding: 34px 32px;
    box-shadow: 0 20px 45px rgba(15, 23, 42, 0.08);
    border: 1px solid #E2E8F0;
    text-align: center;
}
.login-badge {
    width: 72px;
    height: 72px;
    margin: 0 auto 14px auto;
    border-radius: 50%;
    background: linear-gradient(135deg, #312E81 0%, #7C3AED 100%);
    color: #FFFFFF;
    font-size: 34px;
    display: flex;
    align-items: center;
    justify-content: center;
    box-shadow: 0 10px 22px rgba(124, 58, 237, 0.25);
}
.login-title { font-size: 22px; font-weight: 800; color: #0F172A; margin: 0; }
.login-sub   { font-size: 13px; color: #64748B; margin-top: 5px; margin-bottom: 12px; }

/* Top Switcher Bar */
.hub-topbar {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 18px;
    padding: 12px 18px;
    margin-bottom: 12px;
    box-shadow: 0 6px 20px rgba(15, 23, 42, 0.04);
}
.hub-brand-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    flex-wrap: wrap;
}
.hub-brand-title { font-size: 18px; font-weight: 800; color: #0F172A; margin: 0; }
.hub-brand-sub { font-size: 12px; color: #64748B; }
.hub-status-badge {
    background: #EEF2FF;
    color: #4338CA;
    border: 1px solid #C7D2FE;
    padding: 4px 12px;
    border-radius: 999px;
    font-size: 11.5px;
    font-weight: 700;
    white-space: nowrap;
}

/* Daily Banner & Cards */
.main-banner {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 16px;
    padding: 14px 18px;
    margin-bottom: 14px;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
}
.main-h1 { font-size: 20px; font-weight: 800; color: #0F172A; margin: 0; }
.main-sub { font-size: 12.5px; color: #64748B; margin-top: 3px; }

/* Channel Executive Banner */
.exec-banner {
    background: linear-gradient(135deg, #0F172A 0%, #312E81 55%, #7C3AED 100%);
    border-radius: 22px;
    padding: 22px 28px;
    color: #FFFFFF;
    margin-bottom: 16px;
    box-shadow: 0 14px 30px rgba(30, 41, 59, 0.18);
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
    flex-wrap: wrap;
}
.exec-banner.combined { background: linear-gradient(135deg, #0F172A 0%, #1E1B4B 42%, #4F46E5 78%, #0EA5E9 100%); }
.exec-banner.myntra   { background: linear-gradient(135deg, #0F172A 0%, #831843 55%, #7C3AED 100%); }
.exec-banner.nykaa    { background: linear-gradient(135deg, #0F172A 0%, #9D174D 55%, #7C3AED 100%); }
.exec-banner-left { display: flex; align-items: center; gap: 16px; }
.exec-title { font-size: 24px; font-weight: 800; letter-spacing: -0.4px; margin: 0; color: #FFFFFF; }
.exec-sub   { font-size: 13px; opacity: 0.9; margin-top: 4px; color: #F8FAFC; }
.exec-pill  {
    background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.30);
    padding: 8px 16px;
    border-radius: 999px;
    font-size: 12.5px;
    font-weight: 700;
    color: #FFFFFF;
    white-space: nowrap;
}

/* Daily KPI & Section Bars */
.sec-bar {
    font-size: 14.5px;
    font-weight: 800;
    color: #0F172A;
    margin: 18px 0 8px 2px;
    padding-left: 10px;
    border-left: 4px solid #4F46E5;
}
.kpi-box {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-top: 4px solid var(--accent, #4F46E5);
    border-bottom: none;
    border-radius: 14px 14px 0 0;
    padding: 14px 16px 8px 16px;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
}
div[data-testid="stPlotlyChart"] > div {
    border-radius: 0 0 14px 14px;
    overflow: hidden;
}
.kpi-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap; }
.kpi-lbl { font-size: 11px; font-weight: 800; color: #64748B; text-transform: uppercase; letter-spacing: 0.4px; }
.kpi-pill-pos { background: #ECFDF5; color: #059669; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; white-space: nowrap; }
.kpi-pill-neg { background: #FFF1F2; color: #E11D48; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; white-space: nowrap; }
.kpi-pill-neu { background: #F1F5F9; color: #475569; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; white-space: nowrap; }
.kpi-main-num { font-size: 28px; font-weight: 800; color: #0F172A; margin: 8px 0 6px 0; line-height: 1.05; }
.kpi-foot { font-size: 11.5px; font-weight: 600; color: #334155; border-top: 1px dashed #E2E8F0; padding-top: 6px; }

.viz-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 16px;
    padding: 14px 16px 12px 16px;
    box-shadow: 0 6px 18px rgba(15, 23, 42, 0.04);
    margin-bottom: 14px;
}
.viz-heading { text-align: center; font-size: 14.5px; font-weight: 800; color: #0F172A; margin-bottom: 6px; }
.viz-info {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
    padding: 8px 12px;
    margin-top: 8px;
    font-size: 12px;
    color: #334155;
}

/* Channel Section Headers & KPI Cards */
.sec-header-rev {
    background: linear-gradient(90deg, #EEF2FF 0%, #FFFFFF 100%);
    border-left: 5px solid #4F46E5;
    border-radius: 14px;
    padding: 14px 20px;
    margin-top: 14px;
    margin-bottom: 14px;
    border-top: 1px solid #E0E7FF;
    border-right: 1px solid #E0E7FF;
    border-bottom: 1px solid #E0E7FF;
}
.sec-header-ord {
    background: linear-gradient(90deg, #ECFEFF 0%, #FFFFFF 100%);
    border-left: 5px solid #0EA5E9;
    border-radius: 14px;
    padding: 14px 20px;
    margin-top: 18px;
    margin-bottom: 14px;
    border-top: 1px solid #CFFAFE;
    border-right: 1px solid #CFFAFE;
    border-bottom: 1px solid #CFFAFE;
}
.sec-header-rto {
    background: linear-gradient(90deg, #FFF1F2 0%, #FFFFFF 100%);
    border-left: 5px solid #EF4444;
    border-radius: 14px;
    padding: 14px 20px;
    margin-top: 14px;
    margin-bottom: 14px;
    border-top: 1px solid #FFE4E6;
    border-right: 1px solid #FFE4E6;
    border-bottom: 1px solid #FFE4E6;
}
.sec-header-exch {
    background: linear-gradient(90deg, #F5F3FF 0%, #FFFFFF 100%);
    border-left: 5px solid #8B5CF6;
    border-radius: 14px;
    padding: 14px 20px;
    margin-top: 22px;
    margin-bottom: 14px;
    border-top: 1px solid #EDE9FE;
    border-right: 1px solid #EDE9FE;
    border-bottom: 1px solid #EDE9FE;
}
.sec-header-ctrl {
    background: linear-gradient(90deg, #FFFBEB 0%, #FFFFFF 100%);
    border-left: 5px solid #F59E0B;
    border-radius: 14px;
    padding: 14px 20px;
    margin-top: 24px;
    margin-bottom: 14px;
    border-top: 1px solid #FEF3C7;
    border-right: 1px solid #FEF3C7;
    border-bottom: 1px solid #FEF3C7;
}
.sec-title { font-size: 18px; font-weight: 800; color: #0F172A; margin: 0; }
.sec-sub   { font-size: 12.5px; color: #64748B; margin-top: 2px; }

.kpi-card {
    background: #FFFFFF;
    border-radius: 18px;
    padding: 18px 20px;
    box-shadow: 0 8px 22px rgba(15, 23, 42, 0.05);
    border: 1px solid #E6EAF2;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
    transition: transform 0.18s ease, box-shadow 0.18s ease;
}
.kpi-card:hover { transform: translateY(-3px); box-shadow: 0 12px 28px rgba(15, 23, 42, 0.10); }
.kpi-val  { font-size: 22px; font-weight: 800; color: #0F172A; margin: 5px 0; letter-spacing: -0.5px; }
.kpi-tag  { display: inline-block; font-size: 11px; font-weight: 700; padding: 3.5px 10px; border-radius: 999px; }
.kpi-ico  {
    width: 54px;
    height: 54px;
    min-width: 54px;
    border-radius: 16px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 28px;
    line-height: 1;
    box-shadow: inset 0 0 0 1px rgba(15, 23, 42, 0.05);
}
.sub-kpi {
    background: #FFFFFF;
    border-radius: 14px;
    padding: 14px 18px;
    border: 1px solid #E6EAF2;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.03);
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 14px;
}
.sub-kpi-lbl { font-size: 11px; font-weight: 700; color: #64748B; text-transform: uppercase; }
.sub-kpi-val { font-size: 21px; font-weight: 800; color: #0F172A; margin-top: 2px; }
.sub-kpi-ico { width: 46px; height: 46px; border-radius: 13px; display: flex; align-items: center; justify-content: center; font-size: 24px; }

.card-box {
    background: #FFFFFF;
    border-radius: 18px;
    padding: 20px 22px;
    box-shadow: 0 6px 20px rgba(15, 23, 42, 0.04);
    border: 1px solid #E6EAF2;
    margin-bottom: 18px;
}
.card-title { font-size: 15.5px; font-weight: 700; color: #0F172A; margin-bottom: 12px; }

.prod-row { margin-bottom: 13px; }
.prod-meta { display: flex; justify-content: space-between; font-size: 13px; font-weight: 600; color: #1E293B; margin-bottom: 5px; }
.prod-track { width: 100%; height: 9px; background: #F1F5F9; border-radius: 999px; overflow: hidden; }
.prod-fill  { height: 100%; border-radius: 999px; background: linear-gradient(90deg, #EC4899 0%, #8B5CF6 100%); }

@media (max-width: 992px) {
    .block-container { padding-left: 1.0rem !important; padding-right: 1.0rem !important; }
    .exec-banner { padding: 18px 20px; border-radius: 18px; }
    .exec-title { font-size: 20px; }
    .kpi-main-num { font-size: 24px; }
    .kpi-val { font-size: 19px; }
}

@media (max-width: 640px) {
    .block-container {
        padding-top: 0.65rem !important;
        padding-left: 0.75rem !important;
        padding-right: 0.75rem !important;
    }
    .login-wrap { margin: 24px auto 14px auto; padding: 24px 18px; border-radius: 18px; }
    .hub-topbar, .main-banner, .card-box, .viz-card { padding: 12px 14px; border-radius: 14px; }
    .hub-brand-title { font-size: 15.5px; }
    .exec-banner {
        padding: 14px 16px;
        border-radius: 16px;
        flex-direction: column;
        align-items: flex-start;
        gap: 10px;
    }
    .exec-banner-left { gap: 11px; }
    .exec-title { font-size: 17px; }
    .exec-sub { font-size: 11.5px; }
    .exec-pill { font-size: 11.5px; padding: 6px 12px; white-space: normal; }
    .sec-title { font-size: 15.5px; }
    .kpi-card { padding: 14px 15px; margin-bottom: 8px; }
    .kpi-main-num { font-size: 22px; }
    .kpi-val { font-size: 18px; }
    .kpi-ico { width: 44px; height: 44px; min-width: 44px; font-size: 22px; border-radius: 12px; }
    .stButton > button, .stDownloadButton > button { width: 100% !important; }
}
</style>
""")

# ==============================================================================
# 2. SHARED HELPERS & LOGO LOADER
# ==============================================================================
LOGO_CANDIDATES = [
    "logo.jpeg",
    "Arth_life_Loge.jpeg",
    "Arth_life_Logo.jpeg",
    "arth_life_loge.jpeg",
    "logo.jpg",
    "logo.png",
]


def _search_dirs():
  """Return candidate directories for data files and assets."""
  script_dir = os.path.dirname(os.path.abspath(__file__))
  cwd_dir = os.getcwd()
  base_roots = [
      script_dir,
      os.path.dirname(script_dir),
      cwd_dir,
      os.path.dirname(cwd_dir),
  ]
  dirs = []
  seen = set()
  for r in base_roots:
    for sub in ["", "data", "Data", "assets", "myntra", "nykaa", "files", "uploads"]:
      cand = os.path.abspath(os.path.join(r, sub)) if sub else os.path.abspath(r)
      if cand not in seen and os.path.isdir(cand):
        seen.add(cand)
        dirs.append(cand)
  return dirs


def _norm_key(name: str) -> str:
  """Normalize filenames so punctuation and spacing differences still match."""
  stem, ext = os.path.splitext(str(name or "").lower().strip())
  stem_clean = re.sub(r"[^a-z0-9]+", "", stem)
  return f"{stem_clean}{ext}"


def _find_local_file(candidates: list, globs: list = None, keyword_tokens: list = None):
  """Locate a matching file in known folders or nearby subdirectories."""
  norm_targets = {_norm_key(c) for c in candidates}
  exact_lower = {str(c).lower().strip() for c in candidates}

  for folder in _search_dirs():
    try:
      entries = os.listdir(folder)
    except Exception:
      continue
    for fn in sorted(entries):
      fp = os.path.join(folder, fn)
      if not os.path.isfile(fp):
        continue
      low = fn.lower().strip()
      if low in exact_lower or _norm_key(fn) in norm_targets:
        return os.path.abspath(fp)

  if globs:
    for folder in _search_dirs():
      for pat in globs:
        matches = sorted(glob.glob(os.path.join(folder, pat)))
        if matches:
          return os.path.abspath(matches[0])

  roots = list(
      dict.fromkeys([
          os.path.abspath(os.path.dirname(os.path.abspath(__file__))),
          os.path.abspath(os.getcwd()),
      ])
  )
  for root in roots:
    for cur_root, _, files in os.walk(root):
      rel_depth = len(os.path.relpath(cur_root, root).split(os.sep))
      if rel_depth > 3:
        continue
      for fn in sorted(files):
        fp = os.path.join(cur_root, fn)
        low = fn.lower().strip()
        if low in exact_lower or _norm_key(fn) in norm_targets:
          return os.path.abspath(fp)
        if (
            keyword_tokens
            and any(tok in low for tok in keyword_tokens)
            and low.endswith((".xlsx", ".xls", ".csv"))
        ):
          return os.path.abspath(fp)
  return None


def _get_logo_data_uri():
  """Load brand logo as a base64 data URI if available."""
  fp = _find_local_file(LOGO_CANDIDATES)
  if fp:
    ext = os.path.splitext(fp)[1].lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext or 'png'}"
    try:
      with open(fp, "rb") as img_f:
        b64 = base64.b64encode(img_f.read()).decode("utf-8")
      return f"data:{mime};base64,{b64}"
    except Exception:
      return None
  return None


LOGO_URI = _get_logo_data_uri()
LOGO_LOGIN_HTML = (
    f'<img src="{LOGO_URI}" alt="ARTH LIFE Logo" '
    'style="width:82px;height:82px;border-radius:50%;object-fit:cover;margin:0'
    ' auto 12px auto;display:block;box-shadow:0 8px 20px'
    ' rgba(15,23,42,0.14);border:2px solid #E2E8F0;" />'
    if LOGO_URI
    else '<div class="login-badge">📊</div>'
)
LOGO_BANNER_HTML = (
    f'<img src="{LOGO_URI}" alt="ARTH LIFE Logo" '
    'style="width:58px;height:58px;min-width:58px;border-radius:50%;object-fit:cover;border:2px'
    ' solid rgba(255,255,255,0.45);box-shadow:0 6px 16px rgba(0,0,0,0.22);" />'
    if LOGO_URI
    else ""
)


def _github_raw_url(filename: str):
  """Build GitHub raw URL if [github] repo settings exist in st.secrets."""
  try:
    if "github" in st.secrets:
      repo = str(st.secrets["github"].get("repo", "")).strip().strip("/")
      branch = str(st.secrets["github"].get("branch", "main")).strip()
      base_path = str(st.secrets["github"].get("path", "")).strip().strip("/")
      if repo:
        parts = [p for p in [base_path, filename] if p]
        return (
            f"https://raw.githubusercontent.com/{repo}/{branch}/"
            + "/".join(parts)
        )
  except Exception:
    pass
  return None


@st.cache_data(show_spinner=False)
def _fetch_bytes_from_url(url: str):
  """Fetch raw file bytes from a URL."""
  req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
  with urllib.request.urlopen(req, timeout=25) as resp:
    return resp.read()


def _resolve_source(
    local_candidates: list,
    globs: list,
    github_filename: str,
    fallback_local_path: str = None,
    keyword_tokens: list = None,
    uploaded_obj=None,
):
  """Resolve file source from upload, repository/local path, or GitHub raw URL."""
  if uploaded_obj is not None:
    return uploaded_obj, f"Uploaded: {getattr(uploaded_obj, 'name', 'File')}"
  local_fp = _find_local_file(
      local_candidates, globs=globs, keyword_tokens=keyword_tokens
  )
  if local_fp:
    return local_fp, f"GitHub Repo: {os.path.basename(local_fp)}"
  if fallback_local_path and os.path.exists(fallback_local_path):
    return (
        fallback_local_path,
        f"Local Path: {os.path.basename(fallback_local_path)}",
    )
  gh_url = _github_raw_url(github_filename)
  if gh_url:
    try:
      raw_bytes = _fetch_bytes_from_url(gh_url)
      return io.BytesIO(raw_bytes), f"GitHub Raw: {github_filename}"
    except Exception:
      pass
  return None, "Not Connected"


def _find_col(df: pd.DataFrame, candidates: list):
  """Find a matching column name case-insensitively."""
  if df is None or df.empty:
    return None
  col_map = {str(c).strip().lower(): c for c in df.columns}
  for cand in candidates:
    key = cand.strip().lower()
    if key in col_map:
      return col_map[key]
  return None


def _to_num(series: pd.Series) -> pd.Series:
  """Convert currency or comma-formatted strings to float cleanly."""
  cleaned = (
      series.astype(str)
      .str.replace(",", "", regex=False)
      .str.replace("₹", "", regex=False)
      .str.strip()
  )
  return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)


def _fmt_period_delta(
    cur_val: float,
    prev_val: float,
    is_currency: bool = False,
    is_int: bool = True,
) -> str:
  """Format current vs previous equal-length window delta and percentage change."""
  diff = cur_val - prev_val
  pct = (
      ((diff / prev_val) * 100.0)
      if prev_val > 0
      else (100.0 if cur_val > 0 else 0.0)
  )
  if is_currency:
    prev_str = f"₹{prev_val:,.0f}"
    diff_str = f"{'+' if diff >= 0 else '-'}₹{abs(diff):,.0f}"
  elif is_int:
    prev_str = f"{int(round(prev_val)):,}"
    diff_str = f"{int(round(diff)):+,}"
  else:
    prev_str = f"{prev_val:,.1f}"
    diff_str = f"{diff:+,.1f}"
  return f"Prev: {prev_str} ({diff_str} | {pct:+.1f}%)"


def _safe_dataframe(df: pd.DataFrame, **kwargs):
  """Render a DataFrame safely for Streamlit without large-int or object overflow."""
  if df is None or df.empty:
    st.dataframe(pd.DataFrame(), **kwargs)
    return
  clean_df = df.copy()
  for col in clean_df.columns:
    s = clean_df[col]
    if pd.api.types.is_numeric_dtype(s):
      num_s = (
          pd.to_numeric(s, errors="coerce")
          .replace([float("inf"), float("-inf")], 0.0)
          .fillna(0.0)
      )
      if (num_s.abs() > 9e15).any():
        clean_df[col] = num_s.apply(
            lambda v: f"{int(round(v))}" if float(v).is_integer() else f"{v:.2f}"
        )
      else:
        clean_df[col] = num_s
    elif pd.api.types.is_datetime64_any_dtype(s):
      clean_df[col] = s.dt.strftime("%Y-%m-%d %H:%M:%S").fillna("")
    else:
      clean_df[col] = s.apply(
          lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)
      )
  st.dataframe(clean_df, **kwargs)


def _make_donut_fig(labels, values, colors, center_text):
  """Build a styled Plotly donut chart with crisp slice callouts."""
  fig = go.Figure(
      go.Pie(
          labels=labels,
          values=values,
          hole=0.60,
          textinfo="percent+value",
          textposition="inside",
          insidetextorientation="horizontal",
          pull=[0.03 if i == 0 else 0.0 for i in range(len(labels))],
          marker=dict(
              colors=colors[: len(labels)],
              line=dict(color="#FFFFFF", width=2.5),
          ),
          hovertemplate=(
              "<b>%{label}</b><br>Value: %{value:,.0f}<br>Share:"
              " %{percent}<extra></extra>"
          ),
      )
  )
  fig.update_layout(
      height=370,
      margin=dict(l=15, r=15, t=20, b=65),
      paper_bgcolor="rgba(0,0,0,0)",
      showlegend=True,
      legend=dict(
          orientation="h",
          yanchor="top",
          y=-0.06,
          xanchor="center",
          x=0.5,
          font=dict(size=11.5, color="#1E293B"),
      ),
      annotations=[dict(text=center_text, x=0.5, y=0.5, font_size=14, showarrow=False)],
  )
  return fig


def _extract_size_from_text(series: pd.Series) -> pd.Series:
  """Extract garment/kids age size label from product title or variant text if explicit Size column is missing."""
  s = series.fillna("").astype(str)
  pat = r"(?i)\b(\d{1,2}\s*[-–to]+\s*\d{1,2}\s*(?:yrs?|years?|months?|m)|newborn|free\s*size|xs|s|m|l|xl|xxl)\b"
  extracted = s.str.extract(pat, expand=False).fillna("").str.strip()
  return extracted.replace("", "Unspecified")


def _render_rto_return_control_section(
    sku_df: pd.DataFrame,
    size_df: pd.DataFrame,
    sku_col_name: str,
    size_col_name: str,
    rto_col_name: str,
    ret_col_name: str,
    issue_col_name: str,
    total_ord_col_name: str,
    start_date: datetime.date,
    end_date: datetime.date,
    key_prefix: str,
):
  """Render the RTO & Return Control block at the bottom of the returns tab."""
  _html("""
    <div class="sec-header-ctrl">
        <div class="sec-title">🎯 RTO & Return Control: High-Return SKUs & Size / Age-Group Issues</div>
        <div class="sec-sub">Identify high-return SKUs and size or fit issues to improve upcoming production batches</div>
    </div>
    """)

  if sku_df is None or sku_df.empty:
    st.info("No SKU-level return or RTO data available for the selected period.")
    return

  sk_work = sku_df.copy()
  sk_work["RTO_%"] = np.where(
      sk_work[total_ord_col_name] > 0,
      (sk_work[rto_col_name] / sk_work[total_ord_col_name] * 100).round(1),
      0.0,
  )
  sk_work["Return_Size_%"] = np.where(
      sk_work[total_ord_col_name] > 0,
      (sk_work[ret_col_name] / sk_work[total_ord_col_name] * 100).round(1),
      0.0,
  )
  sk_work["Total_Issue_%"] = np.where(
      sk_work[total_ord_col_name] > 0,
      (sk_work[issue_col_name] / sk_work[total_ord_col_name] * 100).round(1),
      0.0,
  )
  sk_work["Production_Action"] = np.where(
      (sk_work["Return_Size_%"] >= 12.0) & (sk_work[ret_col_name] >= 2),
      "⚠️ Fit / Size Issue — Review Size Chart & Grading",
      np.where(
          (sk_work["RTO_%"] >= 20.0) & (sk_work[rto_col_name] >= 2),
          "🚨 High RTO — Verify COD & Listing Details",
          np.where(
              sk_work[issue_col_name] > 0,
              "🔍 Monitor Quality & Fit",
              "✅ Healthy",
          ),
      ),
  )
  sk_work = sk_work.sort_values(
      by=[issue_col_name, "Total_Issue_%"], ascending=[False, False]
  )

  ct_l, ct_r = st.columns([1.25, 1.0])
  with ct_l:
    _html(
        '<div class="card-box"><div class="card-title">🚨 Top 10'
        " High-Return / RTO SKUs</div>"
    )
    top10_sku = sk_work[sk_work[issue_col_name] > 0].head(10).iloc[::-1]
    if not top10_sku.empty:
      fig_sku_ret = go.Figure()
      fig_sku_ret.add_trace(
          go.Bar(
              y=top10_sku[sku_col_name].apply(
                  lambda x: str(x)[:36] + "..." if len(str(x)) > 36 else str(x)
              ),
              x=top10_sku[rto_col_name],
              name="RTO Units / Orders",
              orientation="h",
              marker=dict(color="#EF4444", cornerradius=5),
              text=top10_sku[rto_col_name],
              textposition="inside",
          )
      )
      fig_sku_ret.add_trace(
          go.Bar(
              y=top10_sku[sku_col_name].apply(
                  lambda x: str(x)[:36] + "..." if len(str(x)) > 36 else str(x)
              ),
              x=top10_sku[ret_col_name],
              name="Return / Exchange Units / Orders",
              orientation="h",
              marker=dict(color="#8B5CF6", cornerradius=5),
              text=top10_sku[ret_col_name],
              textposition="inside",
          )
      )
      _style_fig(
          fig_sku_ret,
          height=350,
          margins=dict(l=10, r=25, t=28, b=15),
          hovermode="y unified",
      )
      fig_sku_ret.update_layout(barmode="stack")
      st.plotly_chart(
          fig_sku_ret, use_container_width=True, key=f"{key_prefix}_sku_ret_ctrl"
      )
    else:
      st.info("No SKU-level RTO or return issues recorded in this period.")
    _html("</div>")

  with ct_r:
    _html(
        '<div class="card-box"><div class="card-title">📏 Size / Age-Group'
        " Return Rate (%)</div>"
    )
    if size_df is not None and not size_df.empty:
      sz_work = size_df.copy()
      sz_work["Issue_%"] = np.where(
          sz_work["Orders"] > 0,
          (sz_work["Issues"] / sz_work["Orders"] * 100).round(1),
          0.0,
      )
      sz_work = sz_work.sort_values(
          by=["Issues", "Issue_%"], ascending=[False, False]
      ).head(10)
      fig_sz = go.Figure()
      fig_sz.add_trace(
          go.Bar(
              x=sz_work[size_col_name],
              y=sz_work["Issue_%"],
              name="Issue Rate %",
              marker=dict(color="#F59E0B", cornerradius=6),
              text=[
                  f"{v:.1f}% ({int(c)})"
                  for v, c in zip(sz_work["Issue_%"], sz_work["Issues"])
              ],
              textposition="outside",
          )
      )
      _style_fig(
          fig_sz,
          height=350,
          margins=dict(l=10, r=10, t=28, b=25),
          showlegend=False,
      )
      fig_sz.update_yaxes(
          range=[0, max(float(sz_work["Issue_%"].max()) * 1.28, 10.0)]
      )
      st.plotly_chart(
          fig_sz, use_container_width=True, key=f"{key_prefix}_size_ret_ctrl"
      )
    else:
      st.info("No size or age-group return breakdown available for this period.")
    _html("</div>")

  _html(
      '<div class="card-box"><div class="card-title">📋 SKU-Wise Return &'
      " Production Action Summary</div>"
  )
  _safe_dataframe(
      sk_work[[
          sku_col_name,
          total_ord_col_name,
          rto_col_name,
          "RTO_%",
          ret_col_name,
          "Return_Size_%",
          "Total_Issue_%",
          "Production_Action",
      ]],
      use_container_width=True,
      height=250,
      hide_index=True,
  )
  st.download_button(
      "⬇️ Download SKU Return & Size Control CSV",
      sk_work.to_csv(index=False).encode("utf-8"),
      f"{key_prefix}_sku_return_control_{start_date}_{end_date}.csv",
      "text/csv",
      key=f"dl_{key_prefix}_sku_ctrl",
  )
  _html("</div>")


# ==============================================================================
# 2B. MONTH-WISE & LATEST/CURRENT DATE HELPERS
# ==============================================================================
def _resolve_default_latest_date(
    min_d: datetime.date, max_d: datetime.date
) -> datetime.date:
  """Resolve default selected date to the latest data date or today (whichever fits bounds)."""
  today_ist = datetime.datetime.now(
      datetime.timezone(datetime.timedelta(hours=5, minutes=30))
  ).date()
  cand = max(max_d, today_ist) if max_d else today_ist
  return min(max(cand, min_d), max_d)


def _sync_refresh_dates(
    prefix: str,
    min_d: datetime.date,
    max_d: datetime.date,
    default_start: datetime.date,
    default_end: datetime.date,
):
  """Ensure date widgets always default to latest/current dates on fresh load or refresh."""
  run_token = st.session_state.get("_app_boot_id")
  if run_token is None:
    run_token = str(uuid.uuid4())
    st.session_state["_app_boot_id"] = run_token

  token_key = f"_{prefix}_boot_token"
  s_key = f"{prefix}_start_date"
  e_key = f"{prefix}_end_date"

  if st.session_state.get(token_key) != run_token:
    st.session_state[token_key] = run_token
    st.session_state[s_key] = min(max(default_start, min_d), max_d)
    st.session_state[e_key] = min(max(default_end, min_d), max_d)
  else:
    if s_key in st.session_state:
      st.session_state[s_key] = min(max(st.session_state[s_key], min_d), max_d)
    if e_key in st.session_state:
      st.session_state[e_key] = min(max(st.session_state[e_key], min_d), max_d)


def _month_bounds(ym_str: str, min_d: datetime.date, max_d: datetime.date):
  """Return clamped (start_date, end_date) for a YYYY-MM month string."""
  p = pd.Period(ym_str, freq="M")
  m_start = max(_to_safe_date(p.start_time, min_d), min_d)
  m_end = min(_to_safe_date(p.end_time, max_d), max_d)
  if m_start > m_end:
    m_start = m_end
  return m_start, m_end


# ==============================================================================
# 3. SECURE LOGIN GATE
# ==============================================================================
def _get_credentials():
  """Read login credentials from st.secrets with fallback defaults."""
  try:
    if "auth" in st.secrets:
      return str(st.secrets["auth"].get("username", "arthlife")), str(
          st.secrets["auth"].get("password", "Arth@2026")
      )
  except Exception:
    pass
  return "arthlife", "Arth@2026"


VALID_USER, VALID_PASS = _get_credentials()
if "authenticated" not in st.session_state:
  st.session_state["authenticated"] = False

if not st.session_state["authenticated"]:
  _html(f"""
    <div class="login-wrap">
        {LOGO_LOGIN_HTML}
        <div class="login-title">ARTH LIFE Kids Fashion</div>
        <div class="login-sub">Omnichannel & Individual Channel Analytics — Please Sign In</div>
    </div>
    """)
  _, mid_col, _ = st.columns([1.15, 1, 1.15])
  with mid_col:
    with st.form("login_form", clear_on_submit=False):
      in_user = st.text_input("👤 User ID", placeholder="Enter User ID")
      in_pass = st.text_input(
          "🔑 Password", type="password", placeholder="Enter Password"
      )
      if st.form_submit_button("🔓 Sign In to Dashboard", use_container_width=True):
        if in_user.strip() == VALID_USER and in_pass == VALID_PASS:
          st.session_state["authenticated"] = True
          st.rerun()
        else:
          st.error("Invalid User ID or Password. Please try again.")
  st.stop()


# ==============================================================================
# 4. DATA LOADERS (MODEL EXCEL, MYNTRA, NYKAA, EXHIBITION & B2B)
# ==============================================================================
DEFAULT_MODEL_PATH = r"C:\Users\yasha\OneDrive\Desktop\New folder (4)\New folder (4)\New folder\PowerBI_Dimensional_Model_Ecommerce_2.2.xlsx"
MODEL_FILENAME = "PowerBI_Dimensional_Model_Ecommerce_2.2.xlsx"
MYNTRA_CONSOLIDATED_NAME = "Myntra_Master_Data.xlsx"
MYNTRA_ALT_NAMES = [
    "Myntra_Master_Data.xlsx",
    "Myntra_Master_Data_3.xlsx",
    "Myntra_Consolidated_Orders_Final.xlsx",
    "Myntra_Consolidated_Orders.xlsx",
]
MYNTRA_DEFAULT_PATH = r"C:\Users\yasha\OneDrive\Desktop\New folder (4)\New folder (4)\New folder\Myntra_Data\Output_File\Myntra_Master_Data.xlsx"
MYNTRA_MAIN_SHEET_NAME = "Order_Flow"
NYKAA_DEFAULT_NAME = "Nykaa_Dashboard_tool.xlsx"
NYKAA_ALT_NAMES = [
    "Nykaa_Dashboard_tool.xlsx",
    "Nykaa_Consolidated_Orders_Final.xlsx",
    "OrderExport (16).xls",
]
EXHIB_B2B_DEFAULT_NAME = "Combined_Exhibition_and_B2B_Analysis.xlsx"
EXHIB_B2B_ALT_NAMES = [
    "Combined_Exhibition_and_B2B_Analysis.xlsx",
    "Combined_Exhibition_and_B2B_Analysis_2.xlsx",
]

INDIA_STATE_MAP = {
    "MH": "Maharashtra", "TS": "Telangana", "KA": "Karnataka", "GJ": "Gujarat",
    "UP": "Uttar Pradesh", "DL": "Delhi", "AP": "Andhra Pradesh", "RJ": "Rajasthan",
    "HR": "Haryana", "PB": "Punjab", "TN": "Tamil Nadu", "WB": "West Bengal",
    "MP": "Madhya Pradesh", "BR": "Bihar", "KL": "Kerala", "OR": "Odisha",
    "OD": "Odisha", "JH": "Jharkhand", "CG": "Chhattisgarh", "AS": "Assam",
    "UK": "Uttarakhand", "UT": "Uttarakhand", "GA": "Goa", "HP": "Himachal Pradesh",
    "JK": "Jammu & Kashmir", "CH": "Chandigarh", "PY": "Puducherry", "TR": "Tripura",
    "MN": "Manipur", "ML": "Meghalaya", "NL": "Nagaland", "MZ": "Mizoram",
    "AR": "Arunachal Pradesh", "SK": "Sikkim", "DN": "Dadra & Nagar Haveli",
}

MYNTRA_ID_COLS = ["sale_order_code", "order_number", "packed_id", "item_id", "return_id", "Sale_Order_Code", "order_id", "shipment_id"]
MYNTRA_DUP_COLS = ["sale_order_code", "invoice_number", "product_sku_code"]


def _read_excel_or_html_table(file_src, preferred_sheet=None):
  """Read real Excel workbooks or HTML-exported .xls files."""
  if hasattr(file_src, "seek"):
    file_src.seek(0)
  try:
    xls = pd.ExcelFile(file_src)
    sheet = (
        preferred_sheet
        if (preferred_sheet and preferred_sheet in xls.sheet_names)
        else xls.sheet_names[0]
    )
    return pd.read_excel(xls, sheet_name=sheet)
  except Exception:
    if hasattr(file_src, "seek"):
      file_src.seek(0)
      raw_bytes = file_src.read()
    else:
      with open(file_src, "rb") as f:
        raw_bytes = f.read()
    html_tables = pd.read_html(io.BytesIO(raw_bytes))
    if html_tables:
      return html_tables[0]
    raise


@st.cache_data(show_spinner=False)
def load_model_excel(file_source):
  """Load Dim_Orders, Fact_Dispatches, and Fact_Reverse_Logistics from model workbook."""
  if hasattr(file_source, "seek"):
    file_source.seek(0)
  xls = pd.ExcelFile(file_source)
  orders_sheet = (
      "Dim_Orders (2)" if "Dim_Orders (2)" in xls.sheet_names else "Dim_Orders"
  )
  disp_sheet = (
      "Fact_Dispatches (2)"
      if "Fact_Dispatches (2)" in xls.sheet_names
      else "Fact_Dispatches"
  )
  rev_sheet = (
      "Fact_Reverse_Logistics (2)"
      if "Fact_Reverse_Logistics (2)" in xls.sheet_names
      else (
          "Fact_Reverse_Logistics"
          if "Fact_Reverse_Logistics" in xls.sheet_names
          else None
      )
  )

  orders = pd.read_excel(xls, sheet_name=orders_sheet)
  disp = pd.read_excel(xls, sheet_name=disp_sheet)
  rev = pd.read_excel(xls, sheet_name=rev_sheet) if rev_sheet else pd.DataFrame()

  orders["Order_Date_dt"] = pd.to_datetime(
      orders["Order_Date"], format="mixed", dayfirst=True, errors="coerce"
  )
  for c in [
      "Order_Total",
      "Order_Subtotal",
      "Discount",
      "Shipping",
      "Total_Line_Items",
  ]:
    if c in orders.columns:
      orders[c] = _to_num(orders[c])

  pm = (
      orders["Payment_Method"].fillna("Unknown").astype(str)
      if "Payment_Method" in orders.columns
      else pd.Series(["Unknown"] * len(orders))
  )
  orders["Payment_Category"] = np.where(
      pm.str.lower().str.contains("cod|cash on delivery"),
      "COD",
      np.where(
          pm.str.lower().str.contains("razorpay|upi|card|wallet|prepaid"),
          "Prepaid (Razorpay)",
          np.where(pm.str.lower().str.contains("manual"), "Manual", "Other / Blank"),
      ),
  )

  if "Dispatch_Date" in disp.columns:
    disp["Dispatch_Date_dt"] = pd.to_datetime(
        disp["Dispatch_Date"], format="mixed", dayfirst=True, errors="coerce"
    )
  disp["Amount"] = _to_num(disp.get("Amount", 0))
  disp["Is_Delivered"] = disp.get("Is_Delivered", False).fillna(False).astype(bool)
  disp["Is_RTO"] = disp.get("Is_RTO", False).fillna(False).astype(bool)

  if not rev.empty and "Pickup_Date" in rev.columns:
    rev["Pickup_Date_dt"] = pd.to_datetime(
        rev["Pickup_Date"], format="mixed", dayfirst=True, errors="coerce"
    )
    rev["Amount"] = _to_num(rev.get("Amount", 0))

  return orders, disp, rev


def _open_excel_safe(source):
    """Open Excel workbook safely, copying to a temp file if locked by Excel/OneDrive."""
    if hasattr(source, "seek"):
        source.seek(0)
        return pd.ExcelFile(source), None

    tmp_path = None
    if isinstance(source, str) and os.path.isfile(source):
        try:
            with open(source, "rb"):
                pass
            return pd.ExcelFile(source), None
        except PermissionError:
            fd, tmp_path = tempfile.mkstemp(suffix=".xlsx")
            os.close(fd)
            shutil.copy2(source, tmp_path)
            return pd.ExcelFile(tmp_path), tmp_path

    return pd.ExcelFile(source), None


def _get_final_status_from_two_cols(order_item_status, return_type):
    """Derive exact unit status using ONLY order_item_status + return_type."""
    ois = str(order_item_status or "").strip().lower()
    rt = str(return_type or "").strip().lower()
    if rt in ("", "nan", "none"):
        rt = ""

    if "rto" in rt:
        return "RTO"
    if rt == "return_refund" or "return" in rt:
        return "Customer Return"
    if "exchange" in rt:
        return "Exchange"

    if ois == "delivered":
        return "Delivered"
    if ois == "in_transit":
        return "In Transit"
    if ois == "reverse_in_transit":
        return "Reverse In Transit"

    return ois.title() if ois and ois != "nan" else "Unknown"


@st.cache_data(show_spinner=False)
def load_myntra_data(source):
    """Load Order_Flow sheet + audit sheets (Dispatch, RTO) and compute 2-column status & reconciliation."""
    if source is None:
        return pd.DataFrame(), {}

    name = source if isinstance(source, str) else getattr(source, "name", MYNTRA_ALT_NAMES[0])
    base_nm = os.path.basename(str(name))
    dtype_map = {col: str for col in MYNTRA_ID_COLS}

    xls, tmp_path = _open_excel_safe(source)
    disp_df = pd.DataFrame()
    rto_df = pd.DataFrame()
    try:
        sheet_used = MYNTRA_MAIN_SHEET_NAME if MYNTRA_MAIN_SHEET_NAME in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=sheet_used, dtype=dtype_map)

        for id_c in MYNTRA_ID_COLS:
            if id_c in df.columns:
                df[id_c] = df[id_c].fillna("").astype(str).str.strip().replace("nan", "")

        if "item_id" in df.columns and df["item_id"].fillna("").astype(str).str.strip().ne("").any():
            df = df.drop_duplicates(subset=["item_id"], keep="last").copy()
        elif all(c in df.columns for c in MYNTRA_DUP_COLS):
            df = df.drop_duplicates(subset=MYNTRA_DUP_COLS, keep="last").copy()
        df = df.reset_index(drop=True)

        ord_dt_col = _find_col(df, ["order_date", "Order Date", "order_created_date"])
        if ord_dt_col:
            parsed_dates = pd.to_datetime(df[ord_dt_col], errors="coerce", utc=True).dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
            df["order_date_dt"] = parsed_dates
        else:
            df["order_date_dt"] = pd.Series(pd.NaT, index=df.index)

        df["Order_Create_Date"] = df["order_date_dt"].dt.date
        df["Year_Month"] = df["order_date_dt"].dt.strftime("%Y-%m")
        df["Month_Label"] = df["order_date_dt"].dt.strftime("%b %Y")

        for canonical, cands in [
            ("seller_paid_amount", ["seller_paid_amount", "Seller Paid Amount", "seller_payable_amount"]),
            ("Total_Customer_Paid", ["Total_Customer_Paid", "total_customer_paid"]),
            ("mrp", ["mrp", "MRP"]),
            ("commission_total_amount", ["commission_total_amount", "Commission Total Amount"]),
            ("prepaid_amount", ["prepaid_amount", "Prepaid_Amount"]),
            ("postpaid_amount", ["postpaid_amount", "Postpaid_Amount"]),
        ]:
            fc = _find_col(df, cands)
            df[canonical] = _to_num(df[fc]) if fc else 0.0

        df["Payment_Mode"] = np.where(
            (df["postpaid_amount"] > 0) & (df["prepaid_amount"] == 0), "COD",
            np.where(
                (df["prepaid_amount"] > 0) & (df["postpaid_amount"] == 0), "Prepaid",
                np.where((df["prepaid_amount"] > 0) & (df["postpaid_amount"] > 0), "Partial COD / Split", "Unknown"),
            ),
        )

        idx_s = pd.Series(df.index.astype(str), index=df.index)
        ord_c = _find_col(df, ["order_number", "Order Number"])
        sale_c = _find_col(df, ["sale_order_code", "Sale Order Code"])
        item_c = _find_col(df, ["item_id", "Item ID"])

        df["Unique_Order_Key"] = (
            np.where(df[ord_c].fillna("").astype(str).str.strip() != "", df[ord_c].astype(str).str.strip(), idx_s)
            if ord_c else idx_s
        )
        sale_s = df[sale_c].fillna("").astype(str).str.strip() if sale_c else pd.Series([""] * len(df), index=df.index)
        df["Unit_Key"] = (
            np.where(df[item_c].fillna("").astype(str).str.strip() != "", df[item_c].astype(str).str.strip(), np.where(sale_s != "", sale_s, idx_s))
            if item_c else np.where(sale_s != "", sale_s, idx_s)
        )

        ois_c = _find_col(df, ["order_item_status", "Order Item Status", "status"])
        rt_c = _find_col(df, ["return_type", "Return Type"])
        raw_ois = df[ois_c].fillna("").astype(str).str.strip() if ois_c else pd.Series([""] * len(df))
        raw_rt = df[rt_c].fillna("").astype(str).str.strip() if rt_c else pd.Series([""] * len(df))

        df["order_item_status_clean"] = np.where(raw_ois != "", raw_ois, "<BLANK>")
        df["return_type_clean"] = np.where(raw_rt != "", raw_rt, "<BLANK>")
        df["Raw_Status_Combo"] = np.where(raw_rt != "", raw_ois + " + " + raw_rt, raw_ois)
        df["Final_Status"] = [
            _get_final_status_from_two_cols(a, b) for a, b in zip(raw_ois, raw_rt)
        ]

        art_c = _find_col(df, ["article_type", "Article Type", "category"])
        sku_c = _find_col(df, ["product_sku_code", "Product SKU Code", "sku_code"])
        st_c = _find_col(df, ["customer_state", "Customer State", "state"])

        df["Article_Clean"] = df[art_c].fillna("Unknown").astype(str).str.strip().replace("", "Unknown") if art_c else "Unknown"
        df["SKU_Clean"] = df[sku_c].fillna("Unknown").astype(str).str.strip().replace("", "Unknown") if sku_c else "Unknown"
        if st_c:
            st_raw = df[st_c].fillna("Unknown").astype(str).str.strip().str.upper()
            df["State_Full"] = st_raw.map(INDIA_STATE_MAP).fillna(st_raw)
        else:
            df["State_Full"] = "Unknown"

        pack_c = _find_col(df, ["packing_date", "Packing Date", "packed_date"])
        df["packing_date_dt"] = pd.to_datetime(df[pack_c], format="mixed", errors="coerce") if pack_c else pd.Series(pd.NaT, index=df.index)
        size_c = _find_col(df, ["size", "Size", "product_size", "variant_size", "age_group"])
        df["Size_Clean"] = df[size_c].fillna("Unspecified").astype(str).str.strip().replace("", "Unspecified") if size_c else _extract_size_from_text(df["SKU_Clean"])
        df["Status_Clean"] = raw_ois.str.lower()
        df["Return_Type_Clean"] = raw_rt.str.lower()
        rev_c = _find_col(df, ["return_status", "Return Status", "reverse_status"])
        df["Reverse_Status_Clean"] = df[rev_c].fillna("UNKNOWN").astype(str).str.strip().str.upper().replace("", "UNKNOWN") if rev_c else "UNKNOWN"
        df["Combined_Status"] = df["Final_Status"]
        of_gross_all = float(df["seller_paid_amount"].sum())
        of_rto_all = float(df.loc[df["Final_Status"] == "RTO", "seller_paid_amount"].sum())
        of_rto_codes = set(df.loc[df["Final_Status"] == "RTO", "sale_order_code"].loc[lambda s: s != ""])
        of_all_codes = set(df["sale_order_code"].loc[lambda s: s != ""])

        disp_rows, disp_total_amt, disp_missing_codes = 0, 0.0, sorted(list(of_all_codes))
        if "Dispatch" in xls.sheet_names:
            disp_df = pd.read_excel(xls, sheet_name="Dispatch", dtype=str)
            disp_rows = len(disp_df)
            tot_col = _find_col(disp_df, ["Total_Amount", "total_amount"])
            soc_col = _find_col(disp_df, ["Sale_Order_Code", "sale_order_code"])
            if tot_col:
                disp_total_amt = float(_to_num(disp_df[tot_col]).sum())
            if soc_col:
                disp_codes = set(disp_df[soc_col].fillna("").astype(str).str.strip())
                disp_missing_codes = sorted(list(of_all_codes - disp_codes))

        rto_rows, rto_seller_amt, rto_final_amt, rto_missing_codes = 0, 0.0, 0.0, sorted(list(of_rto_codes))
        if "RTO" in xls.sheet_names:
            rto_df = pd.read_excel(xls, sheet_name="RTO", dtype=str)
            rto_rows = len(rto_df)
            sp_col = _find_col(rto_df, ["seller_price", "Seller_Price"])
            fa_col = _find_col(rto_df, ["final_amount", "Final_Amount"])
            oid_col = _find_col(rto_df, ["order_id", "sale_order_code"])
            if sp_col:
                rto_seller_amt = float(_to_num(rto_df[sp_col]).sum())
            if fa_col:
                rto_final_amt = float(_to_num(rto_df[fa_col]).sum())
            if oid_col:
                rto_oids = set(rto_df[oid_col].fillna("").astype(str).str.strip())
                rto_missing_codes = sorted(list(of_rto_codes - rto_oids))
    finally:
        xls.close()
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    in_tr = int((df["Final_Status"] == "In Transit").sum())
    audit_info = {
        "file_name": base_nm,
        "full_path": str(source) if isinstance(source, str) else base_nm,
        "sheet_used": sheet_used,
        "order_flow_rows": len(df),
        "in_transit_units": in_tr,
        "cohort_finality_pct": round((len(df) - in_tr) / max(len(df), 1) * 100.0, 2),
        "of_gross_all": of_gross_all,
        "disp_rows": disp_rows,
        "disp_total_amt": disp_total_amt,
        "disp_gap": of_gross_all - disp_total_amt,
        "disp_missing_codes": disp_missing_codes,
        "of_rto_all": of_rto_all,
        "rto_rows": rto_rows,
        "rto_seller_amt": rto_seller_amt,
        "rto_final_amt": rto_final_amt,
        "rto_gap": of_rto_all - rto_seller_amt,
        "rto_missing_codes": rto_missing_codes,
    }
    return df, audit_info


@st.cache_data(show_spinner=False)
def load_nykaa_data(file_src):
  """Load and normalize Nykaa export data."""
  if file_src is None:
    return pd.DataFrame()
  name = (
      file_src
      if isinstance(file_src, str)
      else getattr(file_src, "name", NYKAA_DEFAULT_NAME)
  )
  if str(name).lower().endswith(".csv"):
    if hasattr(file_src, "seek"):
      file_src.seek(0)
    df = pd.read_csv(file_src, low_memory=False)
  else:
    df = _read_excel_or_html_table(file_src, preferred_sheet="Export")
    if df is not None and not df.empty and "Web Order No" not in df.columns:
      for c_try in df.columns:
        match_rows = df[df[c_try].astype(str).str.strip().str.lower() == "web order no"]
        if not match_rows.empty:
          h_i = match_rows.index[0]
          new_hdr = df.iloc[h_i].fillna("").astype(str).str.strip().tolist()
          df = df.iloc[h_i + 1:].copy()
          df.columns = new_hdr
          df = df.dropna(how="all").reset_index(drop=True)
          break

  df = df.drop_duplicates().copy()
  odate_col = _find_col(df, ["Order Date", "order_date", "Created Date"])
  df["Order_Date_dt"] = pd.to_datetime(
      df[odate_col] if odate_col else pd.Series(dtype=str),
      format="mixed",
      dayfirst=True,
      errors="coerce",
  )
  if (
      hasattr(df["Order_Date_dt"].dt, "tz")
      and df["Order_Date_dt"].dt.tz is not None
  ):
    df["Order_Date_dt"] = (
        df["Order_Date_dt"].dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
    )
  df["Order_Create_Date"] = df["Order_Date_dt"].dt.date

  for canonical, cands in [
      ("Qty", ["Qty", "Quantity", "qty"]),
      ("Unit Price", ["Unit Price", "unit_price", "Price"]),
      ("Line Amount", ["Line Amount", "line_amount", "Total Amount", "Amount"]),
  ]:
    found_c = _find_col(df, cands)
    df[canonical] = _to_num(df[found_c]) if found_c else 0.0

  wno_col = _find_col(
      df, ["Web Order No", "web_order_no", "Order No", "Order ID"]
  )
  df["Order_Key"] = (
      df[wno_col].fillna("").astype(str).str.strip()
      if wno_col
      else pd.Series(df.index.astype(str), index=df.index)
  )

  st_col = _find_col(df, ["Status", "status", "Order Status"])
  df["Status_Clean"] = (
      df[st_col].fillna("Unknown").astype(str).str.strip()
      if st_col
      else pd.Series(["Unknown"] * len(df))
  )
  df["Status_Lower"] = df["Status_Clean"].str.lower()

  ot_col = _find_col(df, ["Order Type", "order_type", "Payment Mode"])
  df["Order_Type_Clean"] = (
      df[ot_col].fillna("Unknown").astype(str).str.strip()
      if ot_col
      else pd.Series(["Unknown"] * len(df))
  )

  skuc_col = _find_col(df, ["SKU Code", "sku_code", "SKU"])
  skun_col = _find_col(df, ["SKU Name", "sku_name", "Product Name"])
  size_col = _find_col(df, ["Size", "size", "Variant", "Age Group"])

  df["SKU_Code_Clean"] = (
      df[skuc_col].fillna("Unknown").astype(str).str.strip()
      if skuc_col
      else pd.Series(["Unknown"] * len(df))
  )
  df["SKU_Name_Clean"] = (
      df[skun_col].fillna("Unknown").astype(str).str.strip()
      if skun_col
      else pd.Series(["Unknown"] * len(df))
  )
  if size_col:
    df["Size_Clean"] = (
        df[size_col]
        .fillna("Unspecified")
        .astype(str)
        .str.strip()
        .replace("", "Unspecified")
    )
  else:
    df["Size_Clean"] = _extract_size_from_text(
        df["SKU_Name_Clean"] + " " + df["SKU_Code_Clean"]
    )
  return df


@st.cache_data(show_spinner=False)
def load_exhibition_b2b_data(file_src, file_mtime: float = 0.0):
  """Load Exhibition Sales, B2B Sales, B2B Returns, Audit & Operating Expenses (supports multi-sheet & legacy workbooks)."""
  empty_tuple = (
      pd.DataFrame(),
      pd.DataFrame(),
      pd.DataFrame(),
      pd.DataFrame(),
      pd.DataFrame(),
  )
  if file_src is None:
    return empty_tuple

  if hasattr(file_src, "seek"):
    file_src.seek(0)
  xls = pd.ExcelFile(file_src)
  sheets = set(xls.sheet_names)

  # 1. Exhibition Sales
  if "Exhibition_Sales_SKU_Wise" in sheets:
    exh = pd.read_excel(xls, sheet_name="Exhibition_Sales_SKU_Wise").copy()
    exh["Date_dt"] = pd.to_datetime(exh.get("Date"), errors="coerce")
    for c in ["Quantity", "Rate", "Total_Amount", "Discount", "Net_Revenue"]:
      exh[c] = _to_num(exh[c]) if c in exh.columns else 0.0
    for col_txt, d_val in [
        ("Channel_Name", "Unknown"),
        ("City", "Unknown"),
        ("Buyer_Seller_Name", "Retail Customer"),
        ("SKU_Clean", "UNKNOWN"),
        ("Payment_Method", "Unspecified"),
        ("Bill_No", ""),
        ("Unique_ID", ""),
    ]:
      exh[col_txt] = (
          exh[col_txt].fillna(d_val).astype(str).str.strip().replace("", d_val)
          if col_txt in exh.columns
          else d_val
      )
    bad_pm = exh["Payment_Method"].str.lower().str.contains(
        "skip|cancel|page missing|page blank|not received", na=False
    )
    exh = exh[
        (~bad_pm) & ((exh["Net_Revenue"] > 0) | (exh["Total_Amount"] > 0))
    ].copy()
    exh["Sale_Type"] = "Exhibition"
    exh["Bill_Or_Voucher_No"] = exh["Bill_No"]
    exh["Year_Month"] = exh["Date_dt"].dt.to_period("M").astype(str)
  elif "Combined_Sales_SKU_Wise" in sheets:
    comb_s = pd.read_excel(xls, sheet_name="Combined_Sales_SKU_Wise").copy()
    comb_s["Date_dt"] = pd.to_datetime(comb_s.get("Date"), errors="coerce")
    for c in ["Quantity", "Rate", "Total_Amount", "Discount", "Net_Revenue"]:
      comb_s[c] = _to_num(comb_s[c]) if c in comb_s.columns else 0.0
    comb_s["Year_Month"] = comb_s["Date_dt"].dt.to_period("M").astype(str)
    exh = comb_s[comb_s.get("Sale_Type", "") == "Exhibition"].copy()
  else:
    exh = pd.DataFrame()

  # 2. B2B Sales
  if "B2B_Sales_SKU_Wise" in sheets:
    b2b_s = pd.read_excel(xls, sheet_name="B2B_Sales_SKU_Wise").copy()
    b2b_s["Date_dt"] = pd.to_datetime(b2b_s.get("Date"), errors="coerce")
    for c in [
        "Quantity",
        "Rate",
        "Taxable_Value",
        "SGST_2.5%",
        "CGST_2.5%",
        "IGST_5%",
        "Voucher_Discount_Allowed",
        "Voucher_Gross_Total",
    ]:
      b2b_s[c] = _to_num(b2b_s[c]) if c in b2b_s.columns else 0.0
    for col_txt, d_val in [
        ("Party_Name", "Unknown"),
        ("Voucher_No", ""),
        ("SKU_Clean", "UNKNOWN"),
        ("GSTIN_UIN", ""),
    ]:
      b2b_s[col_txt] = (
          b2b_s[col_txt]
          .fillna(d_val)
          .astype(str)
          .str.strip()
          .replace("", d_val)
          if col_txt in b2b_s.columns
          else d_val
      )
    b2b_s["Sale_Type"] = "B2B"
    b2b_s["Channel_Name"] = "B2B Wholesale"
    b2b_s["City"] = "B2B Wholesale"
    b2b_s["Buyer_Seller_Name"] = b2b_s["Party_Name"]
    b2b_s["Bill_Or_Voucher_No"] = b2b_s["Voucher_No"]
    b2b_s["Total_Amount"] = b2b_s["Taxable_Value"]
    b2b_s["Discount"] = 0.0
    b2b_s["Net_Revenue"] = b2b_s["Taxable_Value"]
    b2b_s["Payment_Method"] = "B2B Credit / Invoice"
    b2b_s["Year_Month"] = b2b_s["Date_dt"].dt.to_period("M").astype(str)
  elif "Combined_Sales_SKU_Wise" in sheets:
    comb_s = pd.read_excel(xls, sheet_name="Combined_Sales_SKU_Wise").copy()
    comb_s["Date_dt"] = pd.to_datetime(comb_s.get("Date"), errors="coerce")
    b2b_s = comb_s[comb_s.get("Sale_Type", "") == "B2B"].copy()
    if not b2b_s.empty:
      b2b_s["Party_Name"] = b2b_s.get("Buyer_Seller_Name", "Unknown")
      b2b_s["Voucher_No"] = b2b_s.get("Bill_Or_Voucher_No", "")
      b2b_s["Taxable_Value"] = _to_num(b2b_s.get("Net_Revenue", 0))
      b2b_s["Quantity"] = _to_num(b2b_s.get("Quantity", 0))
      b2b_s["Year_Month"] = b2b_s["Date_dt"].dt.to_period("M").astype(str)
  else:
    b2b_s = pd.DataFrame()

  # 3. B2B Returns (Deduplicate repeated rows in sheet)
  if "B2B_Returns_SKU_Wise" in sheets:
    b2b_r = pd.read_excel(xls, sheet_name="B2B_Returns_SKU_Wise").copy()
    for c in [
        "Quantity",
        "Rate",
        "Taxable_Value",
        "SGST_2.5%",
        "CGST_2.5%",
        "IGST_5%",
        "Voucher_Gross_Total",
    ]:
      b2b_r[c] = _to_num(b2b_r[c]) if c in b2b_r.columns else 0.0
    for col_txt, d_val in [
        ("Party_Name", "Unknown"),
        ("Voucher_No", ""),
        ("Ref_Invoice_No", ""),
        ("SKU_Clean", "UNKNOWN"),
        ("SKU", "UNKNOWN"),
    ]:
      b2b_r[col_txt] = (
          b2b_r[col_txt]
          .fillna(d_val)
          .astype(str)
          .str.strip()
          .replace("", d_val)
          if col_txt in b2b_r.columns
          else d_val
      )
    b2b_r = b2b_r.drop_duplicates(
        subset=["Voucher_No", "SKU", "Quantity", "Rate", "Taxable_Value"],
        keep="first",
    ).copy()
    b2b_r["Date_dt"] = pd.to_datetime(b2b_r.get("Date"), errors="coerce")
    b2b_r["Return_Qty"] = b2b_r["Quantity"].abs()
    b2b_r["Return_Taxable"] = b2b_r["Taxable_Value"].abs()
    b2b_r["Return_Tax"] = (
        b2b_r["SGST_2.5%"].abs()
        + b2b_r["CGST_2.5%"].abs()
        + b2b_r["IGST_5%"].abs()
    )
    b2b_r["Year_Month"] = b2b_r["Date_dt"].dt.to_period("M").astype(str)
  else:
    b2b_r = pd.DataFrame()

  # 4. B2B Return Audit (Deduplicated)
  if "B2B_Return_Audit" in sheets:
    b2b_aud = pd.read_excel(xls, sheet_name="B2B_Return_Audit").copy()
    b2b_aud["Ret_Qty_Abs"] = _to_num(b2b_aud.get("Ret_Qty_Abs", 0))
    b2b_aud["Ret_Val_Abs"] = _to_num(b2b_aud.get("Ret_Val_Abs", 0))
    b2b_aud = b2b_aud.drop_duplicates(
        subset=["Voucher_No", "SKU", "Ret_Qty_Abs", "Ret_Val_Abs"],
        keep="first",
    ).copy()
    b2b_aud["Date_dt"] = pd.to_datetime(b2b_aud.get("Date"), errors="coerce")
    b2b_aud["Year_Month"] = b2b_aud["Date_dt"].dt.to_period("M").astype(str)
  else:
    b2b_aud = pd.DataFrame()

  # 5. Expenses Data (Exclude summary lines & B2B Return credit note entries)
  if "Expenses_Data" in sheets:
    exp_raw = pd.read_excel(xls, sheet_name="Expenses_Data").copy()
    if (
        "Exhibition_Name" in exp_raw.columns
        and "Channel_Name" not in exp_raw.columns
    ):
      exp_raw = exp_raw.rename(columns={"Exhibition_Name": "Channel_Name"})
    if "`" in exp_raw.columns and "Channel_Name" not in exp_raw.columns:
      exp_raw = exp_raw.rename(columns={"`": "Channel_Name"})
    exp_raw["Date_dt"] = pd.to_datetime(exp_raw.get("Date"), errors="coerce")
    exp_raw["Amount"] = _to_num(exp_raw.get("Amount", 0))
    for col_txt, d_val in [
        ("Channel_Name", "Unknown"),
        ("City", "Unknown"),
        ("Expense_Category", "Other"),
        ("Payment_Mode", "Unspecified"),
    ]:
      exp_raw[col_txt] = (
          exp_raw[col_txt]
          .fillna(d_val)
          .astype(str)
          .str.strip()
          .replace("", d_val)
          if col_txt in exp_raw.columns
          else d_val
      )
    exp_raw["Year_Month"] = exp_raw["Date_dt"].dt.to_period("M").astype(str)

    summary_tokens = {
        "TOTAL EXPENSES",
        "COG 40%",
        "NET P&L",
        "BALANCE CASH",
        "CASH IN HAND",
        "CASH DEPOSIT",
    }
    cat_upper = exp_raw["Expense_Category"].str.upper().str.strip()
    is_b2b_ret_entry = exp_raw["Channel_Name"].str.lower().str.contains(
        "b2b", na=False
    ) | cat_upper.str.startswith("B2B RETURN", na=False)
    exp_op = exp_raw[
        (~cat_upper.isin(summary_tokens)) & (~is_b2b_ret_entry)
    ].copy()
  else:
    exp_op = pd.DataFrame()

  return exh, b2b_s, b2b_r, b2b_aud, exp_op


# ==============================================================================
# 4B. UNIFIED MULTI-CHANNEL NORMALIZER
# ==============================================================================
def _compute_shopify_window_summary(
    df_orders: pd.DataFrame,
    df_disp: pd.DataFrame,
    df_rev: pd.DataFrame,
    start_date: datetime.date,
    end_date: datetime.date,
):
  """Compute Shopify totals & daily series using exact Shopify created-Order_ID logic."""
  empty_daily = pd.DataFrame(
      columns=[
          "Date",
          "Channel",
          "Gross_Revenue",
          "Net_Revenue",
          "Orders_Created",
          "Orders_Dispatched",
          "Delivered_Orders",
          "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": "Shopify",
      "gross_rev": 0.0,
      "net_rev": 0.0,
      "return_amt": 0.0,
      "orders_created": 0,
      "orders_dispatched": 0,
      "delivered_orders": 0,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": empty_daily,
  }
  if df_orders is None or df_orders.empty:
    return empty_res

  p_orders = df_orders[
      (df_orders["Order_Date_dt"].dt.date >= start_date)
      & (df_orders["Order_Date_dt"].dt.date <= end_date)
  ].copy()
  fin_col = _find_col(p_orders, ["Financial_Status"])
  if fin_col:
    p_orders = p_orders[
        p_orders[fin_col].fillna("").astype(str).str.strip().str.lower()
        != "voided"
    ].copy()

  base_oid_col = _find_col(p_orders, ["Base_Order_ID", "Order_ID", "Name"])
  if not base_oid_col or p_orders.empty:
    return empty_res

  p_orders[base_oid_col] = p_orders[base_oid_col].astype(str).str.strip()
  p_orders_uniq = p_orders.drop_duplicates(subset=[base_oid_col]).copy()
  period_ids = set(p_orders_uniq[base_oid_col].dropna())

  disp_base_col = (
      _find_col(df_disp, ["Base_Order_ID", "Order_ID"])
      if (df_disp is not None and not df_disp.empty)
      else None
  )
  p_disp = (
      df_disp[
          df_disp[disp_base_col].astype(str).str.strip().isin(period_ids)
      ].copy()
      if disp_base_col
      else pd.DataFrame()
  )
  if not p_disp.empty and disp_base_col:
    p_disp[disp_base_col] = p_disp[disp_base_col].astype(str).str.strip()
    status_col_d = _find_col(p_disp, ["Shipment_Status", "Status"])
    status_u = (
        p_disp[status_col_d].fillna("").astype(str).str.strip().str.upper()
        if status_col_d
        else pd.Series([""] * len(p_disp), index=p_disp.index)
    )
    del_col_d = _find_col(p_disp, ["Delivered_Date"])
    has_del = (
        (
            p_disp[del_col_d].notna()
            & (p_disp[del_col_d].astype(str).str.strip() != "")
        )
        if del_col_d
        else pd.Series([False] * len(p_disp), index=p_disp.index)
    )
    is_rto = (
        p_disp["Is_RTO"].astype(bool)
        if "Is_RTO" in p_disp.columns
        else pd.Series([False] * len(p_disp), index=p_disp.index)
    )
    is_del = (
        p_disp["Is_Delivered"].astype(bool)
        if "Is_Delivered" in p_disp.columns
        else pd.Series([False] * len(p_disp), index=p_disp.index)
    )
    is_bad = status_u.isin(["CANCELLED", "CANCELED", "LOST"])
    true_del = (
        (
            is_del
            | (
                status_u.isin(["SHIPPED", "PROCESSING", "OUT_FOR_DELIVERY"])
                & has_del
            )
        )
        & (~is_rto)
        & (~is_bad)
    )
    dispatched_ids = set(p_disp[disp_base_col].dropna())
    del_oids = set(p_disp[true_del][disp_base_col].dropna())
    rto_all_oids = set(p_disp[is_rto][disp_base_col].dropna())
  else:
    dispatched_ids = set()
    del_oids = set()
    rto_all_oids = set()

  rev_base_col = (
      _find_col(df_rev, ["Base_Order_ID", "Order_ID"])
      if (df_rev is not None and not df_rev.empty)
      else None
  )
  rev_status_col = (
      _find_col(
          df_rev, ["Reverse_Status", "Return_Status", "Exchange_Status", "Status"]
      )
      if (df_rev is not None and not df_rev.empty)
      else None
  )
  if rev_base_col:
    rev_work = df_rev.copy()
    rev_work["_base_oid"] = rev_work[rev_base_col].astype(str).str.strip()
    p_rev_all = rev_work[rev_work["_base_oid"].isin(period_ids)].copy()
    if rev_status_col and not p_rev_all.empty:
      rev_st_u = (
          p_rev_all[rev_status_col]
          .fillna("")
          .astype(str)
          .str.strip()
          .str.upper()
      )
      canc_tokens = {"CANCELLED", "CANCELED", "VOID"}
      canc_exch_oids = set(
          p_rev_all[rev_st_u.isin(canc_tokens)]["_base_oid"].dropna()
      )
      act_exch_oids = set(
          p_rev_all[~rev_st_u.isin(canc_tokens)]["_base_oid"].dropna()
      )
    else:
      canc_exch_oids = set()
      act_exch_oids = set(p_rev_all["_base_oid"].dropna())
  else:
    canc_exch_oids = set()
    act_exch_oids = set()

  all_ret_oids = rto_all_oids.union(canc_exch_oids)

  p_orders_uniq["_d"] = p_orders_uniq["Order_Date_dt"].dt.date
  p_orders_uniq["_is_disp"] = p_orders_uniq[base_oid_col].isin(dispatched_ids)
  p_orders_uniq["_is_del"] = p_orders_uniq[base_oid_col].isin(del_oids)
  p_orders_uniq["_is_ret"] = p_orders_uniq[base_oid_col].isin(all_ret_oids)
  p_orders_uniq["_ret_amt"] = np.where(
      p_orders_uniq["_is_ret"], p_orders_uniq["Order_Total"], 0.0
  )

  gross_rev = float(p_orders_uniq["Order_Total"].sum())
  ret_amt = float(p_orders_uniq["_ret_amt"].sum())
  net_rev = max(gross_rev - ret_amt, 0.0)

  daily = (
      p_orders_uniq.groupby("_d")
      .agg(
          Gross_Revenue=("Order_Total", "sum"),
          Return_Amt=("_ret_amt", "sum"),
          Orders_Created=(base_oid_col, "nunique"),
          Orders_Dispatched=("_is_disp", "sum"),
          Delivered_Orders=("_is_del", "sum"),
          Return_RTO_Orders=("_is_ret", "sum"),
      )
      .reset_index()
      .rename(columns={"_d": "Date"})
  )
  daily["Net_Revenue"] = np.maximum(
      daily["Gross_Revenue"] - daily["Return_Amt"], 0.0
  )
  daily["Channel"] = "Shopify"
  daily = daily[[
      "Date",
      "Channel",
      "Gross_Revenue",
      "Net_Revenue",
      "Orders_Created",
      "Orders_Dispatched",
      "Delivered_Orders",
      "Return_RTO_Orders",
  ]]

  return {
      "channel": "Shopify",
      "gross_rev": gross_rev,
      "net_rev": net_rev,
      "return_amt": ret_amt,
      "orders_created": int(p_orders_uniq[base_oid_col].nunique()),
      "orders_dispatched": int(len(dispatched_ids)),
      "delivered_orders": int(len(del_oids)),
      "rto_return_orders": int(len(rto_all_oids) + len(canc_exch_oids)),
      "exchange_orders": int(len(act_exch_oids)),
      "daily": daily,
  }


def _compute_myntra_window_summary(
    df_myntra: pd.DataFrame,
    start_date: datetime.date,
    end_date: datetime.date,
):
  """Compute Myntra totals & daily series using verified Unit-level Final_Status & seller_paid_amount."""
  empty_daily = pd.DataFrame(
      columns=[
          "Date",
          "Channel",
          "Gross_Revenue",
          "Net_Revenue",
          "Orders_Created",
          "Orders_Dispatched",
          "Delivered_Orders",
          "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": "Myntra",
      "gross_rev": 0.0,
      "net_rev": 0.0,
      "return_amt": 0.0,
      "orders_created": 0,
      "orders_dispatched": 0,
      "delivered_orders": 0,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": empty_daily,
  }
  if df_myntra is None or df_myntra.empty:
    return empty_res

  sub = df_myntra[
      (df_myntra["order_date_dt"].dt.date >= start_date)
      & (df_myntra["order_date_dt"].dt.date <= end_date)
  ].copy()
  if sub.empty:
    return empty_res

  fs = sub["Final_Status"]
  deliv_m = fs == "Delivered"
  rto_m = fs == "RTO"
  cret_m = fs == "Customer Return"
  ex_m = fs == "Exchange"
  ret_rto_m = rto_m | cret_m

  has_p = sub["packing_date_dt"].notna()
  i_col = _find_col(sub, ["invoice_number", "Invoice Number"])
  has_i = (
      (sub[i_col].fillna("").astype(str).str.strip() != "")
      if i_col
      else pd.Series([False] * len(sub), index=sub.index)
  )
  disp_m = (
      has_p
      | has_i
      | fs.isin(["Delivered", "In Transit", "RTO", "Customer Return", "Exchange"])
  )

  sub["_d"] = sub["order_date_dt"].dt.date
  sub["_deliv_amt"] = np.where(deliv_m, sub["seller_paid_amount"], 0.0)
  sub["_ret_amt"] = np.where(ret_rto_m, sub["seller_paid_amount"], 0.0)
  sub["_is_disp"] = disp_m.astype(int)
  sub["_is_del"] = deliv_m.astype(int)
  sub["_is_ret"] = ret_rto_m.astype(int)

  gross_rev = float(sub["seller_paid_amount"].sum())
  net_rev = float(sub["_deliv_amt"].sum())
  ret_amt = float(sub["_ret_amt"].sum())

  daily = (
      sub.groupby("_d")
      .agg(
          Gross_Revenue=("seller_paid_amount", "sum"),
          Net_Revenue=("_deliv_amt", "sum"),
          Orders_Created=("Unit_Key", "nunique"),
          Orders_Dispatched=("_is_disp", "sum"),
          Delivered_Orders=("_is_del", "sum"),
          Return_RTO_Orders=("_is_ret", "sum"),
      )
      .reset_index()
      .rename(columns={"_d": "Date"})
  )
  daily["Channel"] = "Myntra"
  daily = daily[[
      "Date",
      "Channel",
      "Gross_Revenue",
      "Net_Revenue",
      "Orders_Created",
      "Orders_Dispatched",
      "Delivered_Orders",
      "Return_RTO_Orders",
  ]]

  return {
      "channel": "Myntra",
      "gross_rev": gross_rev,
      "net_rev": net_rev,
      "return_amt": ret_amt,
      "orders_created": int(len(sub)),
      "orders_dispatched": int(disp_m.sum()),
      "delivered_orders": int(deliv_m.sum()),
      "rto_return_orders": int(ret_rto_m.sum()),
      "exchange_orders": int(ex_m.sum()),
      "daily": daily,
  }


def _compute_nykaa_window_summary(
    df_nykaa: pd.DataFrame,
    start_date: datetime.date,
    end_date: datetime.date,
):
  """Compute Nykaa totals & daily series using exact Nykaa non-cancelled & RTO/return logic."""
  empty_daily = pd.DataFrame(
      columns=[
          "Date",
          "Channel",
          "Gross_Revenue",
          "Net_Revenue",
          "Orders_Created",
          "Orders_Dispatched",
          "Delivered_Orders",
          "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": "Nykaa",
      "gross_rev": 0.0,
      "net_rev": 0.0,
      "return_amt": 0.0,
      "orders_created": 0,
      "orders_dispatched": 0,
      "delivered_orders": 0,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": empty_daily,
  }
  if df_nykaa is None or df_nykaa.empty:
    return empty_res

  sub = df_nykaa[
      (df_nykaa["Order_Date_dt"].dt.date >= start_date)
      & (df_nykaa["Order_Date_dt"].dt.date <= end_date)
  ].copy()
  if sub.empty:
    return empty_res

  st_l = sub["Status_Lower"]
  nc_m = st_l != "cancelled"
  ex_m = st_l.str.contains("exchange", na=False)
  rto_m = (~ex_m) & st_l.str.contains("rto", na=False)
  ret_m = (~ex_m) & (~rto_m) & st_l.str.contains("return", na=False)
  ret_rto_m = rto_m | ret_m
  deliv_m = st_l == "delivered"

  disp_m = nc_m & (
      deliv_m
      | st_l.str.contains("ship|transit|dispat", na=False)
      | ret_rto_m
      | ex_m
  )

  sub["_d"] = sub["Order_Date_dt"].dt.date
  sub["_gross_amt"] = np.where(nc_m, sub["Line Amount"], 0.0)
  sub["_ret_amt"] = np.where(ret_rto_m, sub["Line Amount"], 0.0)

  gross_rev = float(sub["_gross_amt"].sum())
  ret_amt = float(sub["_ret_amt"].sum())
  net_rev = max(gross_rev - ret_amt, 0.0)

  daily_base = (
      sub.groupby("_d")
      .agg(
          Gross_Revenue=("_gross_amt", "sum"),
          Return_Amt=("_ret_amt", "sum"),
          Orders_Created=("Order_Key", "nunique"),
      )
      .reset_index()
      .rename(columns={"_d": "Date"})
  )
  disp_by_d = (
      sub[disp_m]
      .groupby("_d")["Order_Key"]
      .nunique()
      .rename("Orders_Dispatched")
  )
  del_by_d = (
      sub[deliv_m]
      .groupby("_d")["Order_Key"]
      .nunique()
      .rename("Delivered_Orders")
  )
  ret_by_d = (
      sub[ret_rto_m]
      .groupby("_d")["Order_Key"]
      .nunique()
      .rename("Return_RTO_Orders")
  )

  daily = (
      daily_base.merge(disp_by_d, left_on="Date", right_index=True, how="left")
      .merge(del_by_d, left_on="Date", right_index=True, how="left")
      .merge(ret_by_d, left_on="Date", right_index=True, how="left")
  )
  for col_z in ["Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders"]:
    daily[col_z] = daily[col_z].fillna(0).astype(int)
  daily["Net_Revenue"] = np.maximum(
      daily["Gross_Revenue"] - daily["Return_Amt"], 0.0
  )
  daily["Channel"] = "Nykaa"
  daily = daily[[
      "Date",
      "Channel",
      "Gross_Revenue",
      "Net_Revenue",
      "Orders_Created",
      "Orders_Dispatched",
      "Delivered_Orders",
      "Return_RTO_Orders",
  ]]

  rto_cnt = int(sub[rto_m]["Order_Key"].nunique()) if rto_m.any() else 0
  ret_cnt = int(sub[ret_m]["Order_Key"].nunique()) if ret_m.any() else 0
  ex_cnt = int(sub[ex_m]["Order_Key"].nunique()) if ex_m.any() else 0

  return {
      "channel": "Nykaa",
      "gross_rev": gross_rev,
      "net_rev": net_rev,
      "return_amt": ret_amt,
      "orders_created": int(sub["Order_Key"].nunique()),
      "orders_dispatched": (
          int(sub[disp_m]["Order_Key"].nunique()) if disp_m.any() else 0
      ),
      "delivered_orders": (
          int(sub[deliv_m]["Order_Key"].nunique()) if deliv_m.any() else 0
      ),
      "rto_return_orders": rto_cnt + ret_cnt,
      "exchange_orders": ex_cnt,
      "daily": daily,
  }


def _compute_exhibition_b2b_window_summary(
    df_sales: pd.DataFrame,
    sale_type: str,
    start_date: datetime.date,
    end_date: datetime.date,
    df_b2b_ret: pd.DataFrame = None,
    df_expenses: pd.DataFrame = None,
):
  """Compute Exhibition or B2B totals & daily series:
  - Exhibition Net Sale = Total_Amount - Discount - Operating Expenses
  - B2B Net Sale = Total Sale (Taxable_Value) - Voucher Discount - Return Sale
  """
  empty_daily = pd.DataFrame(
      columns=[
          "Date",
          "Channel",
          "Gross_Revenue",
          "Net_Revenue",
          "Orders_Created",
          "Orders_Dispatched",
          "Delivered_Orders",
          "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": sale_type,
      "gross_rev": 0.0,
      "net_rev": 0.0,
      "return_amt": 0.0,
      "discount_amt": 0.0,
      "expense_amt": 0.0,
      "orders_created": 0,
      "orders_dispatched": 0,
      "delivered_orders": 0,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": empty_daily,
  }
  if df_sales is None or df_sales.empty or "Date_dt" not in df_sales.columns:
    return empty_res

  st_series = (
      df_sales["Sale_Type"].fillna("").astype(str).str.strip()
      if "Sale_Type" in df_sales.columns
      else pd.Series([""] * len(df_sales), index=df_sales.index)
  )
  st_norm = str(sale_type).strip().lower()
  sub = df_sales[
      (st_series.str.lower() == st_norm)
      & df_sales["Date_dt"].notna()
      & (df_sales["Date_dt"].dt.date >= start_date)
      & (df_sales["Date_dt"].dt.date <= end_date)
  ].copy()

  ret_sub = pd.DataFrame()
  if (
      st_norm == "b2b"
      and df_b2b_ret is not None
      and not df_b2b_ret.empty
      and "Date_dt" in df_b2b_ret.columns
  ):
    ret_sub = df_b2b_ret[
        df_b2b_ret["Date_dt"].notna()
        & (df_b2b_ret["Date_dt"].dt.date >= start_date)
        & (df_b2b_ret["Date_dt"].dt.date <= end_date)
    ].copy()

  exp_sub = pd.DataFrame()
  if (
      st_norm == "exhibition"
      and df_expenses is not None
      and not df_expenses.empty
      and "Date_dt" in df_expenses.columns
  ):
    exp_sub = df_expenses[
        df_expenses["Date_dt"].notna()
        & (df_expenses["Date_dt"].dt.date >= start_date)
        & (df_expenses["Date_dt"].dt.date <= end_date)
    ].copy()

  if sub.empty and ret_sub.empty and exp_sub.empty:
    return empty_res

  disc_amt = 0.0
  if not sub.empty:
    sub["_d"] = sub["Date_dt"].dt.date
    v_col = _find_col(
        sub, ["Bill_Or_Voucher_No", "Voucher_No", "Bill_No", "Invoice_No"]
    )
    if v_col:
      raw_v = sub[v_col].fillna("").astype(str).str.strip()
      sub["_bill_key"] = np.where(
          raw_v.ne("") & (~raw_v.str.lower().isin(["nan", "none"])),
          raw_v,
          sub.index.astype(str),
      )
    else:
      sub["_bill_key"] = sub.index.astype(str)

    gross_col = _find_col(sub, ["Total_Amount", "Taxable_Value", "Net_Revenue"])
    sub["_g_amt"] = _to_num(sub[gross_col]) if gross_col else 0.0

    if st_norm == "b2b":
      vdisc_col = _find_col(sub, ["Voucher_Discount_Allowed"])
      if vdisc_col:
        sub["_vdisc"] = _to_num(sub[vdisc_col])
        disc_amt = float(
            sub.groupby("_bill_key")["_vdisc"].first().sum()
        )
    else:
      disc_col = _find_col(sub, ["Discount"])
      if disc_col:
        sub["_disc"] = _to_num(sub[disc_col])
        disc_amt = float(sub["_disc"].sum())

    gross_rev = float(sub["_g_amt"].sum())
    ord_cnt = int(sub["_bill_key"].nunique())

    if st_norm == "b2b":
      d_disc = (
          sub.groupby(["_d", "_bill_key"])["_vdisc"].first().reset_index().groupby("_d")["_vdisc"].sum()
          if "_vdisc" in sub.columns
          else pd.Series(dtype=float)
      )
      daily = (
          sub.groupby("_d")
          .agg(
              Gross_Revenue=("_g_amt", "sum"),
              Orders_Created=("_bill_key", "nunique"),
          )
          .reset_index()
          .rename(columns={"_d": "Date"})
      )
      daily["_d_disc"] = daily["Date"].map(d_disc).fillna(0.0) if not d_disc.empty else 0.0
      daily["Net_Revenue"] = daily["Gross_Revenue"] - daily["_d_disc"]
      daily = daily.drop(columns=["_d_disc"])
    else:
      d_disc_s = sub["_disc"] if "_disc" in sub.columns else pd.Series(0.0, index=sub.index)
      daily = (
          sub.assign(_d_disc=d_disc_s)
          .groupby("_d")
          .agg(
              Gross_Revenue=("_g_amt", "sum"),
              _d_disc=("_d_disc", "sum"),
              Orders_Created=("_bill_key", "nunique"),
          )
          .reset_index()
          .rename(columns={"_d": "Date"})
      )
      daily["Net_Revenue"] = daily["Gross_Revenue"] - daily["_d_disc"]
      daily = daily.drop(columns=["_d_disc"])

    daily["Orders_Dispatched"] = daily["Orders_Created"].astype(int)
    daily["Delivered_Orders"] = daily["Orders_Created"].astype(int)
    daily["Return_RTO_Orders"] = 0
  else:
    gross_rev, ord_cnt = 0.0, 0
    daily = pd.DataFrame(
        columns=[
            "Date",
            "Gross_Revenue",
            "Net_Revenue",
            "Orders_Created",
            "Orders_Dispatched",
            "Delivered_Orders",
            "Return_RTO_Orders",
        ]
    )

  ret_amt = 0.0
  ret_cnt = 0
  if not ret_sub.empty:
    r_val_col = _find_col(ret_sub, ["Return_Taxable", "Taxable_Value", "Ret_Val_Abs"])
    r_vouch_col = _find_col(ret_sub, ["Voucher_No", "Voucher"])
    r_vals = _to_num(ret_sub[r_val_col]).abs() if r_val_col else pd.Series(0.0, index=ret_sub.index)
    ret_amt = float(r_vals.sum())
    ret_cnt = (
        int(ret_sub[r_vouch_col].fillna("").astype(str).str.strip().nunique())
        if r_vouch_col
        else int(len(ret_sub))
    )
    r_daily = (
        ret_sub.assign(_d=ret_sub["Date_dt"].dt.date, _r_val=r_vals)
        .groupby("_d")
        .agg(
            _ret_amt=("_r_val", "sum"),
            _ret_cnt=(r_vouch_col, "nunique") if r_vouch_col else ("_r_val", "count"),
        )
        .reset_index()
        .rename(columns={"_d": "Date"})
    )
    if daily.empty:
      daily = pd.DataFrame({
          "Date": r_daily["Date"],
          "Gross_Revenue": 0.0,
          "Net_Revenue": -r_daily["_ret_amt"].astype(float),
          "Orders_Created": 0,
          "Orders_Dispatched": 0,
          "Delivered_Orders": 0,
          "Return_RTO_Orders": r_daily["_ret_cnt"].astype(int),
      })
    else:
      daily = daily.merge(r_daily, on="Date", how="outer").fillna(0.0)
      daily["Net_Revenue"] = daily["Net_Revenue"] - daily["_ret_amt"]
      daily["Return_RTO_Orders"] = (
          daily["Return_RTO_Orders"] + daily["_ret_cnt"]
      ).astype(int)
      for ci in ["Orders_Created", "Orders_Dispatched", "Delivered_Orders"]:
        daily[ci] = daily[ci].astype(int)
      daily = daily.drop(columns=["_ret_amt", "_ret_cnt"])

  exp_amt = 0.0
  if not exp_sub.empty and "Amount" in exp_sub.columns:
    exp_amt = float(_to_num(exp_sub["Amount"]).sum())
    e_daily = (
        exp_sub.assign(_d=exp_sub["Date_dt"].dt.date, _e_amt=_to_num(exp_sub["Amount"]))
        .groupby("_d")["_e_amt"]
        .sum()
        .reset_index()
        .rename(columns={"_d": "Date"})
    )
    if daily.empty:
      daily = pd.DataFrame({
          "Date": e_daily["Date"],
          "Gross_Revenue": 0.0,
          "Net_Revenue": -e_daily["_e_amt"].astype(float),
          "Orders_Created": 0,
          "Orders_Dispatched": 0,
          "Delivered_Orders": 0,
          "Return_RTO_Orders": 0,
      })
    else:
      daily = daily.merge(e_daily, on="Date", how="outer").fillna(0.0)
      daily["Net_Revenue"] = daily["Net_Revenue"] - daily["_e_amt"]
      for ci in ["Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders"]:
        daily[ci] = daily[ci].astype(int)
      daily = daily.drop(columns=["_e_amt"])

  # Exact user formulas:
  # Exhibition Net Sale = Total Sale - Discount - Expenses
  # B2B Net Sale = Total Sale - Discount - Return Sale
  if st_norm == "exhibition":
    net_rev = gross_rev - disc_amt - exp_amt
  elif st_norm == "b2b":
    net_rev = gross_rev - disc_amt - ret_amt
  else:
    net_rev = gross_rev - disc_amt - ret_amt - exp_amt

  daily["Channel"] = sale_type
  daily = daily[[
      "Date",
      "Channel",
      "Gross_Revenue",
      "Net_Revenue",
      "Orders_Created",
      "Orders_Dispatched",
      "Delivered_Orders",
      "Return_RTO_Orders",
  ]]

  return {
      "channel": sale_type,
      "gross_rev": gross_rev,
      "net_rev": net_rev,
      "return_amt": ret_amt,
      "discount_amt": disc_amt,
      "expense_amt": exp_amt,
      "orders_created": ord_cnt,
      "orders_dispatched": ord_cnt,
      "delivered_orders": ord_cnt,
      "rto_return_orders": ret_cnt,
      "exchange_orders": 0,
      "daily": daily,
  }


# ==============================================================================
# 4C. CUSTOMER COHORT MATRIX BUILDER
# ==============================================================================
def _detect_customer_key(df: pd.DataFrame):
  """Detect the best customer identifier column in orders data."""
  cust_col = _find_col(
      df,
      [
          "Customer_ID",
          "Customer Id",
          "Customer_Email",
          "Email",
          "Customer_Phone",
          "Phone",
          "Customer_Name",
          "Customer Name",
      ],
  )
  if not cust_col:
    return None
  s = df[cust_col].fillna("").astype(str).str.strip()
  s = s[~s.str.lower().isin(["", "nan", "none", "guest", "unknown"])]
  if s.empty:
    return None
  return cust_col


def _render_customer_cohort_matrix(orders_df: pd.DataFrame, max_months: int = 8):
  """Render a detailed Customer Cohort Analysis matrix with cohort size & retention insights."""
  _html(
      '<div class="card-box"><div class="card-title">📊 Customer Cohort'
      " Retention Analysis (Month-by-Month Repeat Activity)</div>"
  )

  if orders_df is None or orders_df.empty or "_dt" not in orders_df.columns:
    st.info("No order history available to compute customer cohorts.")
    _html("</div>")
    return

  cust_col = _detect_customer_key(orders_df)
  if not cust_col:
    st.info(
        "Customer identifier column (Customer_Email / Customer_ID /"
        " Customer_Name) not found in orders sheet."
    )
    _html("</div>")
    return

  cdf = orders_df.dropna(subset=["_dt"]).copy()
  cdf["_cust"] = cdf[cust_col].fillna("").astype(str).str.strip()
  cdf = cdf[
      ~cdf["_cust"].str.lower().isin(["", "nan", "none", "guest", "unknown"])
  ].copy()
  if cdf.empty:
    st.info("No valid customer records found for cohort analysis.")
    _html("</div>")
    return

  cdf["_order_ym"] = cdf["_dt"].dt.to_period("M")
  first_ym_map = cdf.groupby("_cust")["_order_ym"].min()
  cdf["_cohort_ym"] = cdf["_cust"].map(first_ym_map)
  cdf["_month_idx"] = (
      cdf["_order_ym"].dt.year - cdf["_cohort_ym"].dt.year
  ) * 12 + (cdf["_order_ym"].dt.month - cdf["_cohort_ym"].dt.month)
  cdf = cdf[cdf["_month_idx"] >= 0].copy()

  cohort_sizes = cdf.groupby("_cohort_ym")["_cust"].nunique()
  if cohort_sizes.empty:
    st.info("No cohort sizes available.")
    _html("</div>")
    return

  max_m_data = int(cdf["_month_idx"].max())
  num_cols = min(max_months, max(1, max_m_data + 1))
  month_cols = [f"Month {i}" for i in range(num_cols)]

  active_by_cm = (
      cdf[cdf["_month_idx"] < num_cols]
      .groupby(["_cohort_ym", "_month_idx"])["_cust"]
      .nunique()
      .unstack(fill_value=0)
  )

  pct_matrix = pd.DataFrame(
      index=cohort_sizes.index, columns=range(num_cols), dtype=float
  )
  cnt_matrix = pd.DataFrame(
      index=cohort_sizes.index, columns=range(num_cols), dtype=float
  )
  for c_ym, c_size in cohort_sizes.items():
    if c_size <= 0:
      continue
    for m_i in range(num_cols):
      if m_i in active_by_cm.columns and c_ym in active_by_cm.index:
        act_cnt = float(active_by_cm.loc[c_ym, m_i])
        if m_i == 0 or act_cnt > 0:
          cnt_matrix.loc[c_ym, m_i] = act_cnt
          pct_matrix.loc[c_ym, m_i] = (act_cnt / float(c_size)) * 100.0

  all_cohorts_row = {}
  for m_i in range(num_cols):
    col_vals = pct_matrix[m_i].dropna()
    all_cohorts_row[m_i] = (
        float(col_vals.mean()) if not col_vals.empty else np.nan
    )

  def _fmt_pct(val):
    if pd.isna(val):
      return ""
    rounded = round(float(val), 2)
    if float(rounded).is_integer():
      return f"{int(rounded)}%"
    s = f"{rounded:.2f}".rstrip("0").rstrip(".")
    return f"{s}%"

  def _cell_style(val, max_v):
    if pd.isna(val) or max_v <= 0:
      return "background: transparent; color: transparent;"
    ratio = float(np.clip(val / max_v, 0.0, 1.0))
    r = int(round(220 + ratio * (15 - 220)))
    g = int(round(228 + ratio * (47 - 228)))
    b = int(round(250 + ratio * (158 - 250)))
    txt_color = "#FFFFFF" if ratio >= 0.62 else "#0F172A"
    return (
        f"background-color: rgb({r},{g},{b}); color: {txt_color}; font-weight:"
        " 600;"
    )

  max_cell_val = float(pct_matrix.max().max()) if not pct_matrix.empty else 1.0
  if pd.isna(max_cell_val) or max_cell_val <= 0:
    max_cell_val = 1.0

  th_cells = [
      '<th style="text-align:left; padding:10px 14px; color:#334155;'
      ' font-weight:700; font-size:13px; border-bottom:1px solid'
      ' #E2E8F0;">Cohort (Users)</th>'
  ]
  for mc in month_cols:
    th_cells.append(
        f'<th style="text-align:center; padding:10px 10px; color:#334155;'
        " font-weight:600; font-size:13px; border-bottom:1px solid"
        f' #E2E8F0;">{mc}</th>'
    )

  all_cells = [
      '<td style="text-align:left; padding:12px 14px; font-weight:800;'
      ' color:#0F172A; font-size:13px; border-bottom:1px solid'
      ' #E2E8F0;">All cohorts</td>'
  ]
  for m_i in range(num_cols):
    v = all_cohorts_row.get(m_i, np.nan)
    lbl = _fmt_pct(v)
    all_cells.append(
        '<td style="text-align:center; padding:12px 10px; font-weight:800;'
        " color:#0F172A; font-size:13px; border-bottom:1px solid"
        f' #E2E8F0;">{lbl}</td>'
    )

  body_rows_html = []
  m1_rates = []
  for c_ym in sorted(pct_matrix.index):
    c_lbl = c_ym.strftime("%b %Y")
    c_sz = int(cohort_sizes.get(c_ym, 0))
    if 1 in pct_matrix.columns and not pd.isna(pct_matrix.loc[c_ym, 1]):
      m1_rates.append(float(pct_matrix.loc[c_ym, 1]))
    tds = [
        '<td style="text-align:left; padding:6px 14px; color:#1E293B;'
        f' font-size:13px; white-space:nowrap;"><b>{c_lbl}</b> <span'
        f' style="color:#64748B; font-size:11.5px;">({c_sz:,})</span></td>'
    ]
    for m_i in range(num_cols):
      val = pct_matrix.loc[c_ym, m_i]
      act_u = (
          cnt_matrix.loc[c_ym, m_i]
          if not pd.isna(cnt_matrix.loc[c_ym, m_i])
          else 0.0
      )
      if pd.isna(val):
        tds.append('<td style="padding:4px; text-align:center;"></td>')
      else:
        st_css = _cell_style(val, max_cell_val)
        lbl = _fmt_pct(val)
        tip = (
            f"{c_lbl} | Month {m_i}: {lbl} ({int(act_u):,}/{c_sz:,} customers)"
        )
        tds.append(
            f'<td style="padding:3px; text-align:center;" title="{tip}">'
            f'<div style="{st_css} border-radius:6px; padding:10px 8px;'
            f' font-size:12.5px; min-width:74px;">{lbl}</div>'
            "</td>"
        )
    body_rows_html.append("<tr>" + "".join(tds) + "</tr>")

  table_html = (
      '<div style="overflow-x:auto; width:100%;">'
      '<table style="width:100%; border-collapse:separate; border-spacing:2px'
      ' 4px; font-family:Plus Jakarta Sans,sans-serif;">'
      f'<thead><tr>{"".join(th_cells)}</tr></thead>'
      f'<tbody><tr>{"".join(all_cells)}</tr>{"".join(body_rows_html)}</tbody>'
      "</table></div>"
  )
  _html(table_html)

  avg_m1 = f"{np.mean(m1_rates):.1f}%" if m1_rates else "N/A"
  largest_c_ym = cohort_sizes.idxmax()
  _html(f"""
    <div class="viz-info">
        <b>Cohort Intelligence:</b> Tracked <b>{len(cohort_sizes):,}</b> monthly cohorts (Total first-time customers: <b>{int(cohort_sizes.sum()):,}</b>) ·
        Largest cohort: <b>{largest_c_ym.strftime('%b %Y')} ({int(cohort_sizes.max()):,} users)</b> ·
        Avg Month 1 repeat retention: <b>{avg_m1}</b>. Hover any cell for exact active customer counts.
    </div>
    """)
  _html("</div>")


# ==============================================================================
# 5. CONNECT GITHUB FILES & NAVIGATION
# ==============================================================================
DASHBOARD_PAGES = [
    "🌐 All Channels Combined",
    "📊 Daily Analysis",
    "👗 Shopify Analysis",
    "🔮 Shopify Forecast",
    "🛍️ Myntra Analysis",
    "💄 Nykaa Analysis",
    "🎪 Exhibition & B2B",
]

if "active_page" not in st.session_state:
  st.session_state["active_page"] = DASHBOARD_PAGES[0]

with st.sidebar:
  if LOGO_URI:
    sb1, sb2 = st.columns([1, 3.2])
    with sb1:
      st.image(LOGO_URI, width=44)
    with sb2:
      st.markdown("### ARTH LIFE")
  else:
    st.markdown("### 📊 ARTH LIFE")
  st.caption("GitHub Connected • Omnichannel Hub")

  sb_page = st.radio(
      "🎯 Select Dashboard View",
      options=DASHBOARD_PAGES,
      index=DASHBOARD_PAGES.index(st.session_state["active_page"]),
      key="sidebar_page_radio",
  )
  st.session_state["active_page"] = sb_page

  col_sb1, col_sb2 = st.columns(2)
  with col_sb1:
    if st.button("🔄 Refresh", use_container_width=True):
      st.cache_data.clear()
      st.rerun()
  with col_sb2:
    if st.button("🚪 Logout", use_container_width=True):
      st.session_state["authenticated"] = False
      st.rerun()

  st.divider()
  st.markdown("#### 📂 Manual Override (Optional)")
  sb_up_myntra = st.file_uploader(
      "Myntra_Master_Data.xlsx",
      type=["xlsx"],
      key="sb_up_myntra",
  )
  sb_up_nykaa = st.file_uploader(
      "Nykaa_Dashboard_tool.xlsx / OrderExport",
      type=["xlsx", "xls", "csv"],
      key="sb_up_nykaa",
  )
  sb_up_exhib = st.file_uploader(
      "Combined_Exhibition_and_B2B_Analysis.xlsx",
      type=["xlsx", "xls"],
      key="sb_up_exhib",
  )

model_src, model_status = _resolve_source(
    [MODEL_FILENAME],
    ["*dimensional_model*.xlsx"],
    MODEL_FILENAME,
    fallback_local_path=DEFAULT_MODEL_PATH,
    keyword_tokens=["dimensional_model"],
)
myntra_src, myntra_status = _resolve_source(
    MYNTRA_ALT_NAMES,
    ["*Myntra_Master_Data*.xlsx", "*Myntra_Consolidated*.xlsx"],
    MYNTRA_CONSOLIDATED_NAME,
    fallback_local_path=MYNTRA_DEFAULT_PATH,
    keyword_tokens=["myntra_master_data"],
    uploaded_obj=sb_up_myntra,
)
nykaa_src, nykaa_status = _resolve_source(
    NYKAA_ALT_NAMES,
    ["*Nykaa_Dashboard*.xlsx", "*Nykaa_Consolidated*.xlsx", "*OrderExport*.xls*", "*nykaa*.xls*", "*nykaa*.csv"],
    NYKAA_DEFAULT_NAME,
    keyword_tokens=["nykaa_dashboard", "orderexport", "nykaa"],
    uploaded_obj=sb_up_nykaa,
)
exhib_src, exhib_status = _resolve_source(
    EXHIB_B2B_ALT_NAMES,
    ["*Exhibition*B2B*.xlsx", "*Exhibition*.xlsx"],
    EXHIB_B2B_DEFAULT_NAME,
    keyword_tokens=["exhibition", "b2b"],
    uploaded_obj=sb_up_exhib,
)
exhib_mtime = (
    float(getattr(exhib_src, "size", 0))
    if (exhib_src is not None and not isinstance(exhib_src, str))
    else (
        os.path.getmtime(exhib_src)
        if (isinstance(exhib_src, str) and os.path.isfile(exhib_src))
        else 0.0
    )
)

with st.sidebar:
  st.divider()
  st.markdown("#### 🔗 Connection Status")
  st.caption(f"• Shopify Model: **{model_status}**")
  st.caption(f"• Myntra: **{myntra_status}**")
  st.caption(f"• Nykaa: **{nykaa_status}**")
  st.caption(f"• Exhibition & B2B: **{exhib_status}**")

_html("""
<div class="hub-topbar">
    <div class="hub-brand-row">
        <div>
            <div class="hub-brand-title">ARTH LIFE Kids Fashion — Omnichannel & Channel Analytics Hub</div>
            <div class="hub-brand-sub">Unified Shopify + Myntra + Nykaa + Exhibition + B2B Intelligence with Channel-Specific Revenue & Dispatch Logic</div>
        </div>
        <div class="hub-status-badge">🔗 GitHub Connected</div>
    </div>
</div>
""")

top_nav1, top_nav2 = st.columns([4.4, 0.6])
with top_nav1:
  chosen_page = st.radio(
      "Select Dashboard View",
      options=DASHBOARD_PAGES,
      index=DASHBOARD_PAGES.index(st.session_state["active_page"]),
      horizontal=True,
      label_visibility="collapsed",
      key="top_page_radio",
  )
  st.session_state["active_page"] = chosen_page
with top_nav2:
  if st.button("🚪 Logout", key="top_logout_btn", use_container_width=True):
    st.session_state["authenticated"] = False
    st.rerun()


# ==============================================================================
# 5B. PAGE 0: ALL CHANNELS COMBINED
# ==============================================================================
def render_combined_channels_page():
  """Combine Shopify, Myntra, Nykaa, Exhibition & B2B preserving each channel's exact business logic."""
  df_orders, df_disp, df_rev = (
      load_model_excel(model_src)
      if model_src is not None
      else (pd.DataFrame(), pd.DataFrame(), pd.DataFrame())
  )
  df_myntra, _ = (
      load_myntra_data(myntra_src)
      if myntra_src is not None
      else (pd.DataFrame(), [])
  )
  df_nykaa = (
      load_nykaa_data(nykaa_src) if nykaa_src is not None else pd.DataFrame()
  )
  df_exh_only, df_b2b_only, df_b2b_ret_comb, _, df_exhib_exp = (
      load_exhibition_b2b_data(exhib_src, file_mtime=exhib_mtime)
      if exhib_src is not None
      else (
          pd.DataFrame(),
          pd.DataFrame(),
          pd.DataFrame(),
          pd.DataFrame(),
          pd.DataFrame(),
      )
  )
  df_exhib_sales = pd.concat(
      [df for df in [df_exh_only, df_b2b_only] if not df.empty],
      ignore_index=True,
  )

  date_bounds = []
  if not df_orders.empty and "Order_Date_dt" in df_orders.columns:
    s_dt = df_orders["Order_Date_dt"].dropna()
    if not s_dt.empty:
      date_bounds.extend([s_dt.min().date(), s_dt.max().date()])
  if not df_myntra.empty and "order_date_dt" in df_myntra.columns:
    m_dt = df_myntra["order_date_dt"].dropna()
    if not m_dt.empty:
      date_bounds.extend([m_dt.min().date(), m_dt.max().date()])
  if not df_nykaa.empty and "Order_Date_dt" in df_nykaa.columns:
    n_dt = df_nykaa["Order_Date_dt"].dropna()
    if not n_dt.empty:
      date_bounds.extend([n_dt.min().date(), n_dt.max().date()])
  if not df_exhib_sales.empty and "Date_dt" in df_exhib_sales.columns:
    e_dt = df_exhib_sales["Date_dt"].dropna()
    if not e_dt.empty:
      date_bounds.extend([e_dt.min().date(), e_dt.max().date()])

  if not date_bounds:
    st.warning(
        "No connected data found across Shopify, Myntra, Nykaa, Exhibition, or"
        " B2B. Please check GitHub files or upload files in the sidebar."
    )
    return

  min_d = min(date_bounds)
  max_d = max(date_bounds)

  all_months_series = pd.Series(dtype="period[M]")
  for d_s in [
      df_orders.get("Order_Date_dt", pd.Series(dtype="datetime64[ns]")),
      df_myntra.get("order_date_dt", pd.Series(dtype="datetime64[ns]")),
      df_nykaa.get("Order_Date_dt", pd.Series(dtype="datetime64[ns]")),
      df_exhib_sales.get("Date_dt", pd.Series(dtype="datetime64[ns]")),
  ]:
    if d_s is not None and not d_s.dropna().empty:
      all_months_series = pd.concat(
          [all_months_series, d_s.dropna().dt.to_period("M")]
      )

  avail_months_comb = sorted(
      all_months_series.dropna().astype(str).unique().tolist(), reverse=True
  )
  latest_m_comb = (
      avail_months_comb[0] if avail_months_comb else max_d.strftime("%Y-%m")
  )
  def_end_comb = _resolve_default_latest_date(min_d, max_d)
  def_start_comb, _ = _month_bounds(latest_m_comb, min_d, def_end_comb)
  _sync_refresh_dates("comb", min_d, max_d, def_start_comb, def_end_comb)

  disp_c_start = min(
      max(st.session_state.get("comb_start_date", def_start_comb), min_d), max_d
  )
  disp_c_end = min(
      max(st.session_state.get("comb_end_date", def_end_comb), min_d), max_d
  )

  _html(f"""
    <div class="exec-banner combined">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Omnichannel Executive Hub</div>
                <div class="exec-sub">Combined Shopify + Myntra + Nykaa + Exhibition + B2B • Each Channel Calculated with Its Exact Native Revenue, Return & Dispatch Logic</div>
            </div>
        </div>
        <div class="exec-pill">🌐 Combined Window: {_fmt_date(disp_c_start)} — {_fmt_date(disp_c_end)}</div>
    </div>
    """)

  f1, f2, f3, f4, f5 = st.columns([1.1, 1.0, 0.9, 0.9, 1.3])
  with f1:
    sel_m_comb = st.selectbox(
        "🗓️ Month-wise Filter",
        options=["Latest Month (" + latest_m_comb + ")"]
        + avail_months_comb
        + ["All Available Dates"],
        index=0,
        key="comb_month_sel",
    )
  with f2:
    preset_comb = st.selectbox(
        "📅 Quick Preset",
        [
            "Month / Latest",
            "Last 7 Days",
            "Last 30 Days",
            "All Available Dates",
        ],
        index=0,
        key="comb_preset",
    )

  if preset_comb == "Last 7 Days":
    p_e = max_d
    p_s = max(min_d, max_d - datetime.timedelta(days=6))
  elif preset_comb == "Last 30 Days":
    p_e = max_d
    p_s = max(min_d, max_d - datetime.timedelta(days=29))
  elif (
      preset_comb == "All Available Dates"
      or sel_m_comb == "All Available Dates"
  ):
    p_s, p_e = min_d, max_d
  else:
    chosen_m = (
        latest_m_comb if sel_m_comb.startswith("Latest Month") else sel_m_comb
    )
    p_s, p_e = _month_bounds(chosen_m, min_d, max_d)

  if st.session_state.get("_comb_last_choice") != (sel_m_comb, preset_comb):
    st.session_state["_comb_last_choice"] = (sel_m_comb, preset_comb)
    st.session_state["comb_start_date"] = p_s
    st.session_state["comb_end_date"] = p_e
    st.rerun()

  with f3:
    start_date = st.date_input(
        "📅 Start Date",
        min_value=min_d,
        max_value=max_d,
        key="comb_start_date",
    )
  with f4:
    end_date = st.date_input(
        "📅 End Date", min_value=min_d, max_value=max_d, key="comb_end_date"
    )
  all_channel_opts = ["Shopify", "Myntra", "Nykaa", "Exhibition", "B2B"]
  with f5:
    sel_channels = st.multiselect(
        "🏪 Active Channels",
        options=all_channel_opts,
        default=all_channel_opts,
        key="comb_channels_sel",
    )

  if not sel_channels:
    sel_channels = all_channel_opts

  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  cur_map = {
      "Shopify": _compute_shopify_window_summary(
          df_orders, df_disp, df_rev, start_date, end_date
      ),
      "Myntra": _compute_myntra_window_summary(df_myntra, start_date, end_date),
      "Nykaa": _compute_nykaa_window_summary(df_nykaa, start_date, end_date),
      "Exhibition": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "Exhibition", start_date, end_date, df_expenses=df_exhib_exp
      ),
      "B2B": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "B2B", start_date, end_date, df_b2b_ret=df_b2b_ret_comb
      ),
  }

  span_days = max((end_date - start_date).days + 1, 1)
  prev_end = start_date - datetime.timedelta(days=1)
  prev_start = prev_end - datetime.timedelta(days=span_days - 1)
  prv_map = {
      "Shopify": _compute_shopify_window_summary(
          df_orders, df_disp, df_rev, prev_start, prev_end
      ),
      "Myntra": _compute_myntra_window_summary(df_myntra, prev_start, prev_end),
      "Nykaa": _compute_nykaa_window_summary(df_nykaa, prev_start, prev_end),
      "Exhibition": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "Exhibition", prev_start, prev_end, df_expenses=df_exhib_exp
      ),
      "B2B": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "B2B", prev_start, prev_end, df_b2b_ret=df_b2b_ret_comb
      ),
  }

  active_cur = [cur_map[ch] for ch in sel_channels]
  active_prv = [prv_map[ch] for ch in sel_channels]

  tot_gross_rev = sum(x["gross_rev"] for x in active_cur)
  tot_net_rev = sum(x["net_rev"] for x in active_cur)
  tot_ret_amt = sum(x["return_amt"] for x in active_cur)
  tot_ord_created = sum(x["orders_created"] for x in active_cur)
  tot_ord_dispatched = sum(x["orders_dispatched"] for x in active_cur)
  tot_ord_delivered = sum(x["delivered_orders"] for x in active_cur)
  tot_rto_ret_ord = sum(x["rto_return_orders"] for x in active_cur)
  tot_exch_ord = sum(x["exchange_orders"] for x in active_cur)

  prv_gross_rev = sum(x["gross_rev"] for x in active_prv)
  prv_net_rev = sum(x["net_rev"] for x in active_prv)
  prv_ord_created = sum(x["orders_created"] for x in active_prv)
  prv_ord_dispatched = sum(x["orders_dispatched"] for x in active_prv)

  net_retention_pct = (
      (tot_net_rev / tot_gross_rev * 100.0) if tot_gross_rev > 0 else 0.0
  )
  dispatch_rate_pct = (
      (tot_ord_dispatched / tot_ord_created * 100.0)
      if tot_ord_created > 0
      else 0.0
  )
  combined_aov = tot_gross_rev / tot_ord_created if tot_ord_created > 0 else 0.0

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Combined Gross Revenue</div>
                <div class="kpi-val">₹{tot_gross_rev:,.2f}</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{_fmt_period_delta(tot_gross_rev, prv_gross_rev, is_currency=True)}</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">💰</div>
        </div>
        """)
  with k2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Combined Net Revenue</div>
                <div class="kpi-val">₹{tot_net_rev:,.2f}</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">{net_retention_pct:.1f}% Retained · {_fmt_period_delta(tot_net_rev, prv_net_rev, is_currency=True)}</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">📈</div>
        </div>
        """)
  with k3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Orders Created</div>
                <div class="kpi-val">{tot_ord_created:,}</div>
                <span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">{_fmt_period_delta(tot_ord_created, prv_ord_created)} · AOV: ₹{combined_aov:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#F5F3FF;">🛍️</div>
        </div>
        """)
  with k4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Orders Dispatched</div>
                <div class="kpi-val">{tot_ord_dispatched:,}</div>
                <span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">{dispatch_rate_pct:.1f}% Dispatch Rate · {_fmt_period_delta(tot_ord_dispatched, prv_ord_dispatched)}</span>
            </div>
            <div class="kpi-ico" style="background:#ECFEFF;">📦</div>
        </div>
        """)
  with k5:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Delivered & Return Impact</div>
                <div class="kpi-val">{tot_ord_delivered:,} Deliv</div>
                <span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">RTO/Ret: {tot_rto_ret_ord:,} (₹{tot_ret_amt:,.0f}) · Exch: {tot_exch_ord:,}</span>
            </div>
            <div class="kpi-ico" style="background:#FEF2F2;">🚚</div>
        </div>
        """)

  st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

  all_days_idx = pd.date_range(start=start_date, end=end_date, freq="D").date
  daily_frames = [
      x["daily"]
      for x in active_cur
      if x["daily"] is not None and not x["daily"].empty
  ]
  if daily_frames:
    raw_daily_comb = pd.concat(daily_frames, ignore_index=True)
    daily_agg = (
        raw_daily_comb.groupby("Date")
        .agg(
            Gross_Revenue=("Gross_Revenue", "sum"),
            Net_Revenue=("Net_Revenue", "sum"),
            Orders_Created=("Orders_Created", "sum"),
            Orders_Dispatched=("Orders_Dispatched", "sum"),
            Delivered_Orders=("Delivered_Orders", "sum"),
            Return_RTO_Orders=("Return_RTO_Orders", "sum"),
        )
        .reindex(all_days_idx, fill_value=0)
        .reset_index()
        .rename(columns={"index": "Date"})
    )
  else:
    raw_daily_comb = pd.DataFrame()
    daily_agg = pd.DataFrame({
        "Date": all_days_idx,
        "Gross_Revenue": 0.0,
        "Net_Revenue": 0.0,
        "Orders_Created": 0,
        "Orders_Dispatched": 0,
        "Delivered_Orders": 0,
        "Return_RTO_Orders": 0,
    })

  daily_agg["Date_Label"] = pd.to_datetime(daily_agg["Date"]).dt.strftime(
      "%d %b"
  )
  daily_agg["Retention_%"] = np.where(
      daily_agg["Gross_Revenue"] > 0,
      (daily_agg["Net_Revenue"] / daily_agg["Gross_Revenue"] * 100.0).round(1),
      0.0,
  )
  daily_agg["Dispatch_%"] = np.where(
      daily_agg["Orders_Created"] > 0,
      (
          daily_agg["Orders_Dispatched"] / daily_agg["Orders_Created"] * 100.0
      ).round(1),
      0.0,
  )

  ch_rows = []
  for x in active_cur:
    g_v = x["gross_rev"]
    n_v = x["net_rev"]
    c_o = x["orders_created"]
    d_o = x["orders_dispatched"]
    dl_o = x["delivered_orders"]
    rt_o = x["rto_return_orders"]
    ch_rows.append({
        "Channel": x["channel"],
        "Gross_Revenue_INR": round(g_v, 2),
        "Return_RTO_Deduction_INR": round(x["return_amt"], 2),
        "Net_Revenue_INR": round(n_v, 2),
        "Net_Retention_%": round((n_v / g_v * 100.0) if g_v > 0 else 0.0, 1),
        "Orders_Created": int(c_o),
        "Orders_Dispatched": int(d_o),
        "Dispatch_Rate_%": round((d_o / c_o * 100.0) if c_o > 0 else 0.0, 1),
        "Delivered_Orders": int(dl_o),
        "RTO_Return_Orders": int(rt_o),
        "Exchange_Orders": int(x["exchange_orders"]),
        "AOV_INR": round((g_v / c_o) if c_o > 0 else 0.0, 0),
    })
  ch_summary_df = pd.DataFrame(ch_rows)

  offline_channels_selected = bool({"Exhibition", "B2B"}.intersection(sel_channels))
  total_operating_expenses = 0.0
  expenses_loaded = False
  if (
      offline_channels_selected
      and not df_exhib_exp.empty
      and "Date_dt" in df_exhib_exp.columns
      and "Amount" in df_exhib_exp.columns
  ):
    expense_period = df_exhib_exp[
        df_exhib_exp["Date_dt"].notna()
        & (df_exhib_exp["Date_dt"].dt.date >= start_date)
        & (df_exhib_exp["Date_dt"].dt.date <= end_date)
    ]
    total_operating_expenses = float(expense_period["Amount"].sum())
    expenses_loaded = True

  top_rev_row = ch_summary_df.sort_values(
      "Net_Revenue_INR", ascending=False
  ).iloc[0]
  top_ord_row = ch_summary_df.sort_values(
      "Orders_Created", ascending=False
  ).iloc[0]
  best_ret_row = ch_summary_df.sort_values(
      "Net_Retention_%", ascending=False
  ).iloc[0]

  _html(f"""
    <div class="viz-card">
        <div class="card-title">💡 Omnichannel Executive Pulse ({_fmt_date(start_date)} – {_fmt_date(end_date)})</div>
        <div style="font-size:13px; color:#1E293B; line-height:1.65;">
• <b>Top Net Revenue Driver:</b> <b>{top_rev_row['Channel']}</b> leads with <b>₹{top_rev_row['Net_Revenue_INR']:,.2f}</b> Net Revenue ({top_rev_row['Net_Revenue_INR']/max(tot_net_rev,1)*100:.1f}% of total net revenue).<br>
• <b>Highest Order Volume:</b> <b>{top_ord_row['Channel']}</b> generated <b>{int(top_ord_row['Orders_Created']):,}</b> created orders and <b>{int(top_ord_row['Orders_Dispatched']):,}</b> dispatches ({top_ord_row['Dispatch_Rate_%']:.1f}% dispatch rate).<br>
• <b>Best Revenue Retention:</b> <b>{best_ret_row['Channel']}</b> retained <b>{best_ret_row['Net_Retention_%']:.1f}%</b> of gross revenue after channel-specific RTO & customer return deductions.
        </div>
    </div>
    """)

  _html(f"""
    <div class="sec-header-rev">
        <div class="sec-title">💰 Chart 1: Combined Gross Revenue vs. Net Revenue (Gross: ₹{tot_gross_rev:,.2f} | Net: ₹{tot_net_rev:,.2f})</div>
        <div class="sec-sub">Daily Gross vs. Net Revenue Trend + Channel-Wise Gross & Net Revenue Breakdown (Native Channel Deduction Rules)</div>
    </div>
    """)

  r_col1, r_col2 = st.columns([1.65, 1.15])
  with r_col1:
    _html(
        '<div class="card-box"><div class="card-title">📊 Daily Combined Gross'
        " Revenue vs. Net Revenue Trend</div>"
    )
    fig_gn = make_subplots(specs=[[{"secondary_y": True}]])
    fig_gn.add_trace(
        go.Bar(
            x=daily_agg["Date_Label"],
            y=daily_agg["Gross_Revenue"],
            name="Gross Revenue (₹)",
            marker=dict(color="#6366F1", cornerradius=5),
            opacity=0.88,
            hovertemplate="<b>%{x}</b><br>Gross Revenue: ₹%{y:,.2f}<extra></extra>",
        ),
        secondary_y=False,
    )
    fig_gn.add_trace(
        go.Bar(
            x=daily_agg["Date_Label"],
            y=daily_agg["Net_Revenue"],
            name="Net Revenue (₹)",
            marker=dict(color="#10B981", cornerradius=5),
            opacity=0.92,
            hovertemplate="<b>%{x}</b><br>Net Revenue: ₹%{y:,.2f}<extra></extra>",
        ),
        secondary_y=False,
    )
    fig_gn.add_trace(
        go.Scatter(
            x=daily_agg["Date_Label"],
            y=daily_agg["Retention_%"],
            name="Net Retention %",
            mode="lines+markers",
            line=dict(color="#F59E0B", width=2.6, shape="spline"),
            marker=dict(
                size=6.5, color="#FFFFFF", line=dict(color="#F59E0B", width=2)
            ),
            hovertemplate="Net Retention: %{y:.1f}%<extra></extra>",
        ),
        secondary_y=True,
    )
    max_gn_y = max(float(daily_agg["Gross_Revenue"].max()) * 1.25, 100.0)
    _style_fig(
        fig_gn,
        height=395,
        margins=dict(l=14, r=14, t=36, b=55),
        hovermode="x unified",
    )
    fig_gn.update_layout(barmode="group", bargap=0.22)
    fig_gn.update_xaxes(tickangle=-45, nticks=18)
    fig_gn.update_yaxes(
        title_text="Revenue (₹)", range=[0, max_gn_y], secondary_y=False
    )
    fig_gn.update_yaxes(
        title_text="Retention %",
        range=[0, 120],
        showgrid=False,
        secondary_y=True,
    )
    st.plotly_chart(fig_gn, use_container_width=True, key="comb_daily_gn_chart")
    _html("</div>")

  with r_col2:
    _html(
        '<div class="card-box"><div class="card-title">🏪 Channel-Wise Gross'
        " vs. Net Revenue + Total Expenses</div>"
    )
    _ch_labels = ch_summary_df["Channel"].tolist() + (
        ["Total Expenses"] if (offline_channels_selected and expenses_loaded) else []
    )
    _g_vals = ch_summary_df["Gross_Revenue_INR"].tolist() + (
        [0.0] if (offline_channels_selected and expenses_loaded) else []
    )
    _n_vals = ch_summary_df["Net_Revenue_INR"].tolist() + (
        [0.0] if (offline_channels_selected and expenses_loaded) else []
    )
    _e_vals = ([0.0] * len(ch_summary_df)) + (
        [total_operating_expenses] if (offline_channels_selected and expenses_loaded) else []
    )

    def _fmt_rev_lbl(v):
      if v <= 0:
        return ""
      return f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v:,.0f}"

    fig_ch_gn = go.Figure()
    fig_ch_gn.add_trace(
        go.Bar(
            x=_ch_labels,
            y=_g_vals,
            name="Gross Revenue (₹)",
            marker=dict(color="#4F46E5", cornerradius=6),
            text=[_fmt_rev_lbl(v) for v in _g_vals],
            textposition="outside",
            textfont=dict(size=10, color="#1E293B"),
            cliponaxis=False,
        )
    )
    fig_ch_gn.add_trace(
        go.Bar(
            x=_ch_labels,
            y=_n_vals,
            name="Net Revenue (₹)",
            marker=dict(color="#10B981", cornerradius=6),
            text=[_fmt_rev_lbl(v) for v in _n_vals],
            textposition="outside",
            textfont=dict(size=10, color="#1E293B"),
            cliponaxis=False,
        )
    )
    if offline_channels_selected and expenses_loaded:
      fig_ch_gn.add_trace(
          go.Bar(
              x=_ch_labels,
              y=_e_vals,
              name="Total Expenses (Exhibition Operating)",
              marker=dict(color="#EF4444", cornerradius=6),
              text=[_fmt_rev_lbl(v) for v in _e_vals],
              textposition="outside",
              textfont=dict(size=10, color="#991B1B"),
              cliponaxis=False,
          )
      )

    max_ch_rev = max(
        float(ch_summary_df["Gross_Revenue_INR"].max()) * 1.18,
        total_operating_expenses * 1.18,
        100.0,
    )
    _style_fig(
        fig_ch_gn,
        height=410,
        margins=dict(l=14, r=14, t=48, b=42),
        hovermode="x unified",
    )
    fig_ch_gn.update_layout(barmode="group", bargap=0.24, bargroupgap=0.08)
    fig_ch_gn.update_xaxes(tickfont=dict(size=10.5, color="#1E293B"))
    fig_ch_gn.update_yaxes(range=[0, max_ch_rev])
    st.plotly_chart(
        fig_ch_gn, use_container_width=True, key="comb_ch_gn_chart"
    )
    _html("</div>")

  _html(f"""
    <div class="sec-header-ord">
        <div class="sec-title">📦 Chart 2: Total Orders Created vs. Total Orders Dispatched (Created: {tot_ord_created:,} | Dispatched: {tot_ord_dispatched:,})</div>
        <div class="sec-sub">Daily Created vs. Dispatched Order Velocity & Channel-Wise Fulfillment Comparison</div>
    </div>
    """)

  o_col1, o_col2 = st.columns([1.65, 1.15])
  with o_col1:
    _html(
        '<div class="card-box"><div class="card-title">📅 Daily Total Orders'
        " Created vs. Total Orders Dispatched</div>"
    )
    fig_od = make_subplots(specs=[[{"secondary_y": True}]])
    fig_od.add_trace(
        go.Bar(
            x=daily_agg["Date_Label"],
            y=daily_agg["Orders_Created"],
            name="Orders Created",
            marker=dict(color="#7C3AED", cornerradius=5),
            opacity=0.88,
            hovertemplate="<b>%{x}</b><br>Orders Created: %{y:,}<extra></extra>",
        ),
        secondary_y=False,
    )
    fig_od.add_trace(
        go.Bar(
            x=daily_agg["Date_Label"],
            y=daily_agg["Orders_Dispatched"],
            name="Orders Dispatched",
            marker=dict(color="#0EA5E9", cornerradius=5),
            opacity=0.92,
            hovertemplate="<b>%{x}</b><br>Orders Dispatched: %{y:,}<extra></extra>",
        ),
        secondary_y=False,
    )
    fig_od.add_trace(
        go.Scatter(
            x=daily_agg["Date_Label"],
            y=daily_agg["Dispatch_%"],
            name="Dispatch Rate %",
            mode="lines+markers",
            line=dict(color="#EC4899", width=2.6, shape="spline"),
            marker=dict(
                size=6.5, color="#FFFFFF", line=dict(color="#EC4899", width=2)
            ),
            hovertemplate="Dispatch Rate: %{y:.1f}%<extra></extra>",
        ),
        secondary_y=True,
    )
    max_od_y = max(
        float(
            max(
                daily_agg["Orders_Created"].max(),
                daily_agg["Orders_Dispatched"].max(),
            )
        )
        * 1.28,
        5.0,
    )
    _style_fig(
        fig_od,
        height=395,
        margins=dict(l=14, r=14, t=36, b=55),
        hovermode="x unified",
    )
    fig_od.update_layout(barmode="group", bargap=0.22)
    fig_od.update_xaxes(tickangle=-45, nticks=18)
    fig_od.update_yaxes(
        title_text="Unique Orders", range=[0, max_od_y], secondary_y=False
    )
    fig_od.update_yaxes(
        title_text="Dispatch %",
        range=[0, 125],
        showgrid=False,
        secondary_y=True,
    )
    st.plotly_chart(fig_od, use_container_width=True, key="comb_daily_od_chart")
    _html("</div>")

  with o_col2:
    _html(
        '<div class="card-box"><div class="card-title">🚚 Channel-Wise'
        " Created, Dispatched & Delivered Orders</div>"
    )
    fig_ch_od = go.Figure()
    fig_ch_od.add_trace(
        go.Bar(
            x=ch_summary_df["Channel"],
            y=ch_summary_df["Orders_Created"],
            name="Created",
            marker=dict(color="#7C3AED", cornerradius=6),
            text=ch_summary_df["Orders_Created"],
            textposition="outside",
            cliponaxis=False,
        )
    )
    fig_ch_od.add_trace(
        go.Bar(
            x=ch_summary_df["Channel"],
            y=ch_summary_df["Orders_Dispatched"],
            name="Dispatched",
            marker=dict(color="#0EA5E9", cornerradius=6),
            text=ch_summary_df["Orders_Dispatched"],
            textposition="outside",
            cliponaxis=False,
        )
    )
    fig_ch_od.add_trace(
        go.Bar(
            x=ch_summary_df["Channel"],
            y=ch_summary_df["Delivered_Orders"],
            name="Delivered",
            marker=dict(color="#10B981", cornerradius=6),
            text=ch_summary_df["Delivered_Orders"],
            textposition="outside",
            cliponaxis=False,
        )
    )
    max_ch_ord = max(float(ch_summary_df["Orders_Created"].max()) * 1.28, 5.0)
    _style_fig(
        fig_ch_od,
        height=395,
        margins=dict(l=12, r=12, t=36, b=30),
        hovermode="x unified",
    )
    fig_ch_od.update_layout(barmode="group", bargap=0.22)
    fig_ch_od.update_yaxes(range=[0, max_ch_ord])
    st.plotly_chart(
        fig_ch_od, use_container_width=True, key="comb_ch_od_chart"
    )
    _html("</div>")

  _html("""
    <div class="sec-header-exch">
        <div class="sec-title">🎯 Section 3: Omnichannel Mix, Retention Efficiency & Master Reconciliation</div>
        <div class="sec-sub">Channel Contribution Shares (Net Revenue & Created Orders) + Channel-Wise Logic Reconciliation Table</div>
    </div>
    """)

  d_col1, d_col2, d_col3 = st.columns([1.0, 1.0, 1.45])
  ch_colors = ["#4F46E5", "#EC4899", "#F59E0B", "#10B981", "#0EA5E9"]
  with d_col1:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Net Revenue Share'
        " by Channel</div>"
    )
    if tot_net_rev > 0:
      st.plotly_chart(
          _make_donut_fig(
              ch_summary_df["Channel"].tolist(),
              ch_summary_df["Net_Revenue_INR"].tolist(),
              ch_colors,
              f"<b>₹{tot_net_rev/1e5:.2f}L</b><br>Net Rev",
          ),
          use_container_width=True,
          key="comb_net_donut",
      )
    else:
      st.info("No Net Revenue in selected window.")
    _html("</div>")

  with d_col2:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Created Orders Share'
        " by Channel</div>"
    )
    if tot_ord_created > 0:
      st.plotly_chart(
          _make_donut_fig(
              ch_summary_df["Channel"].tolist(),
              ch_summary_df["Orders_Created"].tolist(),
              ch_colors,
              f"<b>{tot_ord_created:,}</b><br>Orders",
          ),
          use_container_width=True,
          key="comb_ord_donut",
      )
    else:
      st.info("No Created Orders in selected window.")
    _html("</div>")

  with d_col3:
    _html(
        '<div class="card-box"><div class="card-title">📋 Channel-Wise Logic'
        " & Reconciliation Summary</div>"
    )
    _safe_dataframe(
        ch_summary_df, use_container_width=True, height=275, hide_index=True
    )
    daily_export_df = daily_agg.drop(columns=["Date_Label"]).copy()
    st.download_button(
        label="📊 Download Combined Omnichannel Report (Excel)",
        data=_to_excel_bytes({
            "Channel_Summary": ch_summary_df,
            "Daily_Combined_Trend": daily_export_df,
            "Daily_By_Channel": raw_daily_comb,
        }),
        file_name=f"arth_life_combined_channels_{start_date}_{end_date}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_comb_excel",
    )
    _html("</div>")


# ==============================================================================
# 6. PAGE 1: DAILY ANALYSIS
# ==============================================================================
def render_daily_page():
  if model_src is None:
    st.warning(
        f"Model file `{MODEL_FILENAME}` was not found in GitHub or local"
        " folders."
    )
    return

  df_orders, df_disp, df_rev = load_model_excel(model_src)
  valid_dates = df_orders["Order_Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid dates found in Order_Date.")
    return

  min_d = valid_dates.min().date()
  max_d = valid_dates.max().date()
  init_date = _resolve_default_latest_date(min_d, max_d)
  if "_daily_boot_seen" not in st.session_state:
    st.session_state["_daily_boot_seen"] = True
    st.session_state["arth_daily_date"] = init_date

  b1, b2 = st.columns([1.8, 1.0])
  with b1:
    _html("""
        <div class="main-banner">
            <div class="main-h1">Arth life Daily Analysis</div>
            <div class="main-sub">Particular Date KPIs + Rolling 7-Day Trend (Scoped to Created Order_IDs), Daily RTO & Exchange Status</div>
        </div>
        """)
  with b2:
    selected_date = st.date_input(
        "📅 Select Particular Date (Auto 7 Days)",
        value=init_date,
        min_value=min_d,
        max_value=max_d,
        key="arth_daily_date",
    )

  start_7d = selected_date - datetime.timedelta(days=6)
  dates_7d = [start_7d + datetime.timedelta(days=i) for i in range(7)]
  date_lbls_7d = [d.strftime("%d %b") for d in dates_7d]
  prev_date = selected_date - datetime.timedelta(days=1)

  f_orders = df_orders.copy()
  f_orders["Base_Order_ID"] = f_orders["Base_Order_ID"].astype(str).str.strip()
  f_orders["_ord_d"] = f_orders["Order_Date_dt"].dt.date
  f_orders["_ym"] = f_orders["Order_Date_dt"].dt.to_period("M").astype(str)

  fin_low = (
      f_orders["Financial_Status"].fillna("").astype(str).str.strip().str.lower()
  )
  valid_orders = f_orders[~fin_low.isin(["voided", "cancelled"])].copy()
  dax_orders = f_orders[
      ~fin_low.isin(["voided", "cancelled", "refunded"])
  ].copy()

  win_7d_orders = valid_orders[
      (valid_orders["_ord_d"] >= start_7d)
      & (valid_orders["_ord_d"] <= selected_date)
  ].copy()
  win_7d_oids = set(win_7d_orders["Base_Order_ID"].dropna().astype(str))

  df_disp_c = df_disp.copy()
  df_disp_c["Base_Order_ID"] = (
      df_disp_c["Base_Order_ID"].astype(str).str.strip()
  )
  if "Dispatch_Date_dt" in df_disp_c.columns:
    df_disp_c["_disp_d"] = df_disp_c["Dispatch_Date_dt"].dt.date
  else:
    df_disp_c["_disp_d"] = pd.NaT

  car_col = _find_col(df_disp_c, ["Dispatch_Category", "Carrier"])
  if car_col:
    car_low = df_disp_c[car_col].fillna("").astype(str).str.strip().str.lower()
    df_disp_c["_carrier_norm"] = np.where(
        car_low.str.contains("delhivery", na=False),
        "Delhivery",
        np.where(
            car_low.str.contains("dtdc", na=False),
            "DTDC",
            df_disp_c[car_col].fillna("Other").astype(str).str.strip(),
        ),
    )
  else:
    df_disp_c["_carrier_norm"] = "Other"

  f_disp = df_disp_c[df_disp_c["Base_Order_ID"].isin(win_7d_oids)].copy()
  stat_str = (
      f_disp["Shipment_Status"].fillna("").astype(str).str.strip()
      if "Shipment_Status" in f_disp.columns
      else pd.Series([""] * len(f_disp), index=f_disp.index)
  )
  valid_disp = f_disp[
      ~stat_str.isin(["CANCELLED", "Stop Booking/Delivery"])
  ].copy()

  f_rev_id_col = None
  if not df_rev.empty:
    rev_c = df_rev.copy()
    rev_base = _find_col(rev_c, ["Base_Order_ID", "Order_ID"])
    if rev_base:
      rev_c["_base_oid"] = rev_c[rev_base].astype(str).str.strip()
      f_rev = rev_c[rev_c["_base_oid"].isin(win_7d_oids)].copy()
      f_rev_id_col = "_base_oid"
      ord_dt_map = (
          win_7d_orders.dropna(subset=["_ord_d"])
          .drop_duplicates("Base_Order_ID")
          .set_index("Base_Order_ID")["_ord_d"]
      )
      f_rev["_rev_d"] = f_rev["_base_oid"].map(ord_dt_map)
      f_rev["Order_Created_Date"] = pd.to_datetime(f_rev["_rev_d"]).dt.strftime(
          "%Y-%m-%d"
      )
    else:
      f_rev = pd.DataFrame(columns=["_base_oid", "_rev_d"])
  else:
    f_rev = pd.DataFrame(columns=["_base_oid", "_rev_d"])

  latest_ym_val = (
      f_orders[f_orders["_ord_d"] <= selected_date]["_ym"].dropna().max()
  )
  if pd.isna(latest_ym_val) or not latest_ym_val:
    latest_ym_val = f_orders["_ym"].dropna().max()

  ful_str_dax = (
      dax_orders["Fulfillment_Status"].fillna("").astype(str).str.strip()
  )
  latest_month_unful_df = dax_orders[
      (dax_orders["_ym"] == latest_ym_val)
      & (ful_str_dax.loc[dax_orders.index] == "Unfulfilled")
  ].copy()
  latest_month_unful_cnt = int(len(latest_month_unful_df))

  day_ord = valid_orders[valid_orders["_ord_d"] == selected_date]
  day_oids = set(day_ord["Base_Order_ID"].dropna().astype(str))
  ord_day_cnt = len(day_oids)
  ord_prev_cnt = len(
      set(
          valid_orders[valid_orders["_ord_d"] == prev_date]["Base_Order_ID"]
          .dropna()
          .astype(str)
      )
  )
  ord_diff = ord_day_cnt - ord_prev_cnt
  day_rev_amt = float(day_ord["Order_Total"].sum())
  day_aov_amt = day_rev_amt / ord_day_cnt if ord_day_cnt > 0 else 0.0

  pre_day_cnt = len(
      set(
          day_ord[
              day_ord["Financial_Status"]
              .fillna("")
              .astype(str)
              .str.strip()
              .str.lower()
              .isin(["paid", "authorized"])
          ]["Base_Order_ID"]
          .dropna()
          .astype(str)
      )
  )
  cod_day_cnt = max(0, ord_day_cnt - pre_day_cnt)

  ful_low = (
      valid_orders["Fulfillment_Status"]
      .fillna("")
      .astype(str)
      .str.strip()
      .str.lower()
  )
  ful_day_cnt = len(
      set(
          valid_orders[
              (valid_orders["_ord_d"] == selected_date)
              & (ful_low == "fulfilled")
          ]["Base_Order_ID"]
          .dropna()
          .astype(str)
      )
  )
  unful_day_cnt = len(
      set(
          valid_orders[
              (valid_orders["_ord_d"] == selected_date)
              & (~ful_low.isin(["fulfilled", "shipped"]))
          ]["Base_Order_ID"]
          .dropna()
          .astype(str)
      )
  )
  unful_prev_cnt = len(
      set(
          valid_orders[
              (valid_orders["_ord_d"] == prev_date)
              & (~ful_low.isin(["fulfilled", "shipped"]))
          ]["Base_Order_ID"]
          .dropna()
          .astype(str)
      )
  )
  unful_diff = unful_day_cnt - unful_prev_cnt

  disp_day_cnt = len(
      set(
          valid_disp[valid_disp["Base_Order_ID"].isin(day_oids)][
              "Base_Order_ID"
          ]
          .dropna()
          .astype(str)
      )
  )
  prev_oids = set(
      valid_orders[valid_orders["_ord_d"] == prev_date]["Base_Order_ID"]
      .dropna()
      .astype(str)
  )
  disp_prev_cnt = len(
      set(
          valid_disp[valid_disp["Base_Order_ID"].isin(prev_oids)][
              "Base_Order_ID"
          ]
          .dropna()
          .astype(str)
      )
  )
  disp_diff = disp_day_cnt - disp_prev_cnt

  all_valid_disp_oids = set(
      df_disp_c[
          ~df_disp_c["Shipment_Status"]
          .fillna("")
          .astype(str)
          .str.strip()
          .isin(["CANCELLED", "Stop Booking/Delivery"])
      ]["Base_Order_ID"]
      .dropna()
      .astype(str)
  )
  rto_mask = (
      f_disp["Is_RTO"].astype(bool)
      if "Is_RTO" in f_disp.columns
      else pd.Series([False] * len(f_disp), index=f_disp.index)
  ) | stat_str.isin([
      "RETURNED_TO_ORIGIN",
      "RETURNING_TO_ORIGIN",
      "RTO Delivered",
      "Set RTO",
  ])

  rows_7d = []
  for d_k in dates_7d:
    odf_k = valid_orders[valid_orders["_ord_d"] == d_k]
    oids_k = set(odf_k["Base_Order_ID"].dropna().astype(str))
    ord_k = len(oids_k)
    rev_k = float(odf_k["Order_Total"].sum())
    aov_k = rev_k / ord_k if ord_k > 0 else 0.0

    pre_k = len(
        set(
            odf_k[
                odf_k["Financial_Status"]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
                .isin(["paid", "authorized"])
            ]["Base_Order_ID"]
            .dropna()
            .astype(str)
        )
    )
    cod_k = max(0, ord_k - pre_k)

    ddf_k = valid_disp[valid_disp["Base_Order_ID"].isin(oids_k)]
    dp_k = len(set(ddf_k["Base_Order_ID"].dropna().astype(str)))
    delh_k = int(
        ddf_k[ddf_k["_carrier_norm"] == "Delhivery"]["Base_Order_ID"].nunique()
    )
    dtdc_k = int(
        ddf_k[ddf_k["_carrier_norm"] == "DTDC"]["Base_Order_ID"].nunique()
    )

    undisp_k = len(oids_k - all_valid_disp_oids)
    ful_k = len(
        set(
            odf_k[
                odf_k["Fulfillment_Status"]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
                .isin(["fulfilled", "shipped"])
            ]["Base_Order_ID"]
            .dropna()
            .astype(str)
        )
    )
    unful_k = len(
        set(
            odf_k[
                ~odf_k["Fulfillment_Status"]
                .fillna("")
                .astype(str)
                .str.strip()
                .str.lower()
                .isin(["fulfilled", "shipped"])
            ]["Base_Order_ID"]
            .dropna()
            .astype(str)
        )
    )

    rto_k = int(
        f_disp[f_disp["Base_Order_ID"].isin(oids_k) & rto_mask][
            "Base_Order_ID"
        ].nunique()
    )
    ex_k = (
        int(f_rev[f_rev[f_rev_id_col].isin(oids_k)][f_rev_id_col].nunique())
        if (not f_rev.empty and f_rev_id_col)
        else 0
    )

    rows_7d.append({
        "Date": d_k.strftime("%d %b"),
        "Orders": ord_k,
        "Prepaid": pre_k,
        "COD": cod_k,
        "Revenue": rev_k,
        "AOV": aov_k,
        "Dispatched": dp_k,
        "Delhivery": delh_k,
        "DTDC": dtdc_k,
        "Undispatched": undisp_k,
        "Fulfilled": ful_k,
        "Unfulfilled": unful_k,
        "RTO": rto_k,
        "Exchange": ex_k,
    })
  df_7d = pd.DataFrame(rows_7d)

  def _spark(
      x_labels, y_vals, line_color="#4F46E5", fill_rgba="rgba(79, 70, 229, 0.08)"
  ):
    y_arr = np.asarray(y_vals, dtype=float)
    y_min = float(np.min(y_arr)) if len(y_arr) else 0.0
    y_max = float(np.max(y_arr)) if len(y_arr) else 1.0
    span = max(y_max - y_min, 1.0)
    pad_low = max(0.0, y_min - span * 0.25)
    pad_high = y_max + span * 0.30

    fig = go.Figure(
        go.Scatter(
            x=list(range(len(x_labels))),
            y=y_arr,
            mode="lines+markers",
            fill="tozeroy",
            fillcolor=fill_rgba,
            line=dict(color=line_color, width=2.2, shape="spline"),
            marker=dict(
                size=5, color="#FFFFFF", line=dict(color=line_color, width=1.8)
            ),
            customdata=list(x_labels),
            text=[f"{int(v):,}" for v in y_arr],
            hovertemplate="%{customdata}: <b>%{text}</b><extra></extra>",
        )
    )
    fig.update_layout(
        height=46,
        margin=dict(l=10, r=10, t=6, b=6),
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        showlegend=False,
        xaxis=dict(
            visible=False,
            range=[-0.4, max(len(x_labels) - 0.6, 0.6)],
            fixedrange=True,
        ),
        yaxis=dict(
            visible=False,
            range=[pad_low, pad_high],
            fixedrange=True,
        ),
    )
    return fig

  def _pill(diff_val, prev_val):
    if prev_val > 0:
      pct = diff_val / prev_val * 100.0
      cls = "kpi-pill-pos" if diff_val >= 0 else "kpi-pill-neg"
      return f'<span class="{cls}">{diff_val:+d} ({pct:+.1f}%)</span>'
    if diff_val != 0:
      cls = "kpi-pill-pos" if diff_val > 0 else "kpi-pill-neg"
      return f'<span class="{cls}">{diff_val:+d}</span>'
    return '<span class="kpi-pill-neu">0 (0.0%)</span>'

  c_k1, c_k2, c_k3, c_k4 = st.columns(4)
  with c_k1:
    _html(f"""
        <div class="kpi-box" style="--accent:#4F46E5;">
            <div class="kpi-head"><span class="kpi-lbl">Orders Created ({selected_date.strftime('%d %b')})</span>{_pill(ord_diff, ord_prev_cnt)}</div>
            <div class="kpi-main-num">{ord_day_cnt:,}</div>
            <div class="kpi-foot">Prepaid: <b>{pre_day_cnt:,}</b> | COD: <b>{cod_day_cnt:,}</b> · Rev: <b>₹{day_rev_amt:,.0f}</b></div>
        </div>
        """)
    st.plotly_chart(
        _spark(
            df_7d["Date"], df_7d["Orders"], "#4F46E5", "rgba(79, 70, 229, 0.08)"
        ),
        use_container_width=True,
    )

  with c_k2:
    _html(f"""
        <div class="kpi-box" style="--accent:#E11D48;">
            <div class="kpi-head"><span class="kpi-lbl">Unfulfilled Orders ({latest_ym_val})</span><span class="kpi-pill-neg">Latest Month</span></div>
            <div class="kpi-main-num">{latest_month_unful_cnt:,}</div>
            <div class="kpi-foot">Year_Month: <b>{latest_ym_val}</b> • Status: Unfulfilled</div>
        </div>
        """)
    st.plotly_chart(
        _spark(
            df_7d["Date"],
            df_7d["Unfulfilled"],
            "#E11D48",
            "rgba(225, 29, 72, 0.08)",
        ),
        use_container_width=True,
    )

  with c_k3:
    val_ful_disp = f"{ful_day_cnt:,}" if ful_day_cnt > 0 else "—"
    _html(f"""
        <div class="kpi-box" style="--accent:#7C3AED;">
            <div class="kpi-head"><span class="kpi-lbl">Day Wise Fulfilled</span><span class="kpi-pill-neu">AOV: ₹{day_aov_amt:,.0f}</span></div>
            <div class="kpi-main-num">{val_ful_disp}</div>
            <div class="kpi-foot">Fulfilled on {selected_date.strftime('%d %b')}</div>
        </div>
        """)
    st.plotly_chart(
        _spark(
            df_7d["Date"],
            df_7d["Fulfilled"],
            "#7C3AED",
            "rgba(124, 58, 237, 0.08)",
        ),
        use_container_width=True,
    )

  with c_k4:
    _html(f"""
        <div class="kpi-box" style="--accent:#F59E0B;">
            <div class="kpi-head"><span class="kpi-lbl">Day Wise Unfulfilled</span>{_pill(unful_diff, unful_prev_cnt)}</div>
            <div class="kpi-main-num">{unful_day_cnt:,}</div>
            <div class="kpi-foot">Prev Day ({prev_date.strftime('%d %b')}): <b>{unful_prev_cnt:,}</b> Unfulfilled</div>
        </div>
        """)
    st.plotly_chart(
        _spark(
            df_7d["Date"],
            df_7d["Unfulfilled"],
            "#F59E0B",
            "rgba(245, 158, 11, 0.08)",
        ),
        use_container_width=True,
    )

  tot_7d_ord = int(df_7d["Orders"].sum())
  tot_7d_pre = int(df_7d["Prepaid"].sum())
  tot_7d_cod = int(df_7d["COD"].sum())
  tot_7d_rev = float(df_7d["Revenue"].sum())
  avg_7d_aov = tot_7d_rev / tot_7d_ord if tot_7d_ord > 0 else 0.0
  tot_7d_undisp = int(df_7d["Undispatched"].sum())
  tot_7d_ful = int(df_7d["Fulfilled"].sum())
  tot_7d_disp = int(df_7d["Dispatched"].sum())
  tot_7d_delh = int(df_7d["Delhivery"].sum())
  tot_7d_dtdc = int(df_7d["DTDC"].sum())
  tot_7d_rto = int(df_7d["RTO"].sum())
  tot_7d_ex = int(df_7d["Exchange"].sum())

  _html(
      '<div class="sec-bar">Section 1 — Orders Created, Revenue/AOV & Daily'
      " Dispatches (7 Days)</div>"
  )
  s1_l, s1_r = st.columns([1.05, 1.0])
  with s1_l:
    _html(
        '<div class="viz-card"><div class="viz-heading">Order Created by'
        " Prepaid or COD</div>"
    )
    fig_oc = go.Figure()
    fig_oc.add_trace(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["Prepaid"],
            name="Prepaid Orders",
            marker=dict(color="#4F46E5", cornerradius=5),
            text=df_7d["Prepaid"],
            textposition="inside",
            textfont=dict(color="#FFFFFF", size=10.5),
        )
    )
    fig_oc.add_trace(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["COD"],
            name="COD Orders",
            marker=dict(color="#06B6D4", cornerradius=5),
            text=df_7d["COD"],
            textposition="inside",
            textfont=dict(color="#0F172A", size=10.5),
        )
    )
    fig_oc.add_trace(
        go.Scatter(
            x=df_7d["Date"],
            y=df_7d["Orders"],
            name="Total Orders",
            mode="lines+markers+text",
            line=dict(color="#1E1B4B", width=1.8, dash="dot"),
            marker=dict(size=6, color="#1E1B4B"),
            text=[f"<b>{v}</b>" for v in df_7d["Orders"]],
            textposition="top center",
            textfont=dict(size=11.5, color="#1E1B4B"),
        )
    )
    _style_fig(
        fig_oc, height=275, margins=dict(l=8, r=8, t=28, b=6), hovermode="x unified"
    )
    fig_oc.update_layout(barmode="stack")
    fig_oc.update_yaxes(range=[0, max(df_7d["Orders"].max(), 1) * 1.32])
    st.plotly_chart(fig_oc, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>7D Orders:</b> Total <b>{tot_7d_ord:,}</b>'
        f" orders (Prepaid: <b>{tot_7d_pre:,}</b> | COD:"
        f" <b>{tot_7d_cod:,}</b>) · Avg"
        f" <b>{tot_7d_ord/7:.1f}/day</b>.</div></div>"
    )

    _html(
        '<div class="viz-card"><div class="viz-heading">Daily Order Revenue'
        " (₹) & Average Order Value (AOV)</div>"
    )
    fig_rev = make_subplots(specs=[[{"secondary_y": True}]])
    fig_rev.add_trace(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["Revenue"],
            name="Revenue (₹)",
            marker=dict(color="#6366F1", cornerradius=6),
            opacity=0.88,
            text=[f"₹{v/1000:.1f}k" for v in df_7d["Revenue"]],
            textposition="outside",
            textfont=dict(size=10, color="#312E81"),
        ),
        secondary_y=False,
    )
    fig_rev.add_trace(
        go.Scatter(
            x=df_7d["Date"],
            y=df_7d["AOV"],
            name="AOV (₹)",
            mode="lines+markers",
            line=dict(color="#F59E0B", width=2.8, shape="spline"),
            marker=dict(
                size=7.5, color="#FFFFFF", line=dict(color="#F59E0B", width=2.2)
            ),
        ),
        secondary_y=True,
    )
    _style_fig(
        fig_rev,
        height=245,
        margins=dict(l=8, r=8, t=26, b=6),
        hovermode="x unified",
    )
    fig_rev.update_yaxes(
        range=[0, max(df_7d["Revenue"].max(), 1) * 1.30], secondary_y=False
    )
    fig_rev.update_yaxes(
        range=[0, max(df_7d["AOV"].max(), 1) * 1.38],
        showgrid=False,
        secondary_y=True,
    )
    st.plotly_chart(fig_rev, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>7D Revenue:</b> Gross'
        f" <b>₹{tot_7d_rev:,.0f}</b> · 7-Day Avg AOV:"
        f" <b>₹{avg_7d_aov:,.0f}</b>.</div></div>"
    )

  with s1_r:
    _html(f"""
        <div class="kpi-box" style="--accent:#10B981;">
            <div class="kpi-head"><span class="kpi-lbl">Total Dispatched Output ({selected_date.strftime('%d %b')})</span>{_pill(disp_diff, disp_prev_cnt)}</div>
            <div class="kpi-main-num">{disp_day_cnt:,}</div>
            <div class="kpi-foot">Prev Day ({prev_date.strftime('%d %b')}): <b>{disp_prev_cnt:,}</b> Dispatched</div>
        </div>
        """)
    st.plotly_chart(
        _spark(
            df_7d["Date"],
            df_7d["Dispatched"],
            "#10B981",
            "rgba(16, 185, 129, 0.08)",
        ),
        use_container_width=True,
    )

    _html(
        '<div class="viz-card"><div class="viz-heading">Dispatched Orders (7'
        " Days)</div>"
    )
    fig_dp = go.Figure(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["Dispatched"],
            name="Dispatched",
            marker=dict(color="#10B981", cornerradius=6),
            text=[f"<b>{v}</b>" for v in df_7d["Dispatched"]],
            textposition="outside",
            textfont=dict(color="#065F46", size=11),
        )
    )
    _style_fig(
        fig_dp,
        height=235,
        margins=dict(l=8, r=8, t=26, b=6),
        showlegend=False,
    )
    fig_dp.update_yaxes(range=[0, max(df_7d["Dispatched"].max(), 1) * 1.30])
    st.plotly_chart(fig_dp, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>Dispatch Summary:</b> Total'
        f" <b>{tot_7d_disp:,}</b> dispatches in 7 days · Peak:"
        f' <b>{int(df_7d["Dispatched"].max()):,}</b> · Avg:'
        f" <b>{tot_7d_disp/7:.1f}/day</b>.</div></div>"
    )

    _html(
        '<div class="viz-card"><div class="viz-heading">Carrier-wise Daily'
        " Dispatch (Delhivery vs DTDC)</div>"
    )
    fig_car = go.Figure()
    fig_car.add_trace(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["Delhivery"],
            name="Delhivery",
            marker=dict(color="#0EA5E9", cornerradius=5),
            text=[str(v) if v > 0 else "" for v in df_7d["Delhivery"]],
            textposition="inside",
        )
    )
    fig_car.add_trace(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["DTDC"],
            name="DTDC",
            marker=dict(color="#8B5CF6", cornerradius=5),
            text=[str(v) if v > 0 else "" for v in df_7d["DTDC"]],
            textposition="inside",
        )
    )
    max_car_y = max(int((df_7d["Delhivery"] + df_7d["DTDC"]).max()), 1) * 1.25
    _style_fig(
        fig_car,
        height=215,
        margins=dict(l=8, r=8, t=24, b=6),
        hovermode="x unified",
    )
    fig_car.update_layout(barmode="stack")
    fig_car.update_yaxes(range=[0, max_car_y])
    st.plotly_chart(fig_car, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>7D Carrier Orders:</b> Delhivery:'
        f" <b>{tot_7d_delh:,}</b> | DTDC:"
        f" <b>{tot_7d_dtdc:,}</b>.</div></div>"
    )

  _html(
      '<div class="sec-bar">Section 2 — Undispatched Orders, Fulfilled, Daily'
      " RTO & Exchange (7 Days)</div>"
  )
  s2_1, s2_2, s2_3, s2_4 = st.columns(4)
  with s2_1:
    _html(
        '<div class="viz-card"><div class="viz-heading">Undispatched Orders'
        " (7D)</div>"
    )
    fig_bl = go.Figure(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["Undispatched"],
            marker=dict(color="#F43F5E", cornerradius=6),
            text=[f"<b>{v}</b>" for v in df_7d["Undispatched"]],
            textposition="outside",
            textfont=dict(color="#9F1239", size=10.5),
        )
    )
    _style_fig(
        fig_bl,
        height=210,
        margins=dict(l=6, r=6, t=24, b=6),
        showlegend=False,
    )
    fig_bl.update_yaxes(range=[0, max(df_7d["Undispatched"].max(), 1) * 1.34])
    st.plotly_chart(fig_bl, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>Total Undispatched (7D):</b>'
        f" <b>{tot_7d_undisp:,}</b></div></div>"
    )

  with s2_2:
    _html(
        '<div class="viz-card"><div class="viz-heading">Daily Fulfilled'
        " (7D)</div>"
    )
    fig_fl = go.Figure(
        go.Scatter(
            x=df_7d["Date"],
            y=df_7d["Fulfilled"],
            mode="lines+markers+text",
            fill="tozeroy",
            fillcolor="rgba(124, 58, 237, 0.16)",
            line=dict(color="#7C3AED", width=2.8, shape="spline"),
            marker=dict(
                size=7, color="#FFFFFF", line=dict(color="#7C3AED", width=2.2)
            ),
            text=[f"<b>{v}</b>" for v in df_7d["Fulfilled"]],
            textposition="top center",
            textfont=dict(color="#5B21B6", size=10.5),
        )
    )
    _style_fig(
        fig_fl,
        height=210,
        margins=dict(l=6, r=6, t=24, b=6),
        showlegend=False,
    )
    fig_fl.update_yaxes(range=[0, max(df_7d["Fulfilled"].max(), 1) * 1.36])
    st.plotly_chart(fig_fl, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>Total Fulfilled:</b>'
        f" <b>{tot_7d_ful:,}</b></div></div>"
    )

  with s2_3:
    _html('<div class="viz-card"><div class="viz-heading">Daily RTO (7D)</div>')
    fig_rto = go.Figure(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["RTO"],
            marker=dict(color="#EF4444", cornerradius=6),
            text=[f"<b>{v}</b>" for v in df_7d["RTO"]],
            textposition="outside",
            textfont=dict(color="#991B1B", size=10.5),
        )
    )
    _style_fig(
        fig_rto,
        height=210,
        margins=dict(l=6, r=6, t=24, b=6),
        showlegend=False,
    )
    fig_rto.update_yaxes(range=[0, max(df_7d["RTO"].max(), 1) * 1.36])
    st.plotly_chart(fig_rto, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>7D RTO Count:</b>'
        f" <b>{tot_7d_rto:,}</b></div></div>"
    )

  with s2_4:
    _html(
        '<div class="viz-card"><div class="viz-heading">Daily Exchange'
        " (7D)</div>"
    )
    fig_ex = go.Figure(
        go.Bar(
            x=df_7d["Date"],
            y=df_7d["Exchange"],
            marker=dict(color="#8B5CF6", cornerradius=6),
            text=[f"<b>{v}</b>" for v in df_7d["Exchange"]],
            textposition="outside",
            textfont=dict(color="#5B21B6", size=10.5),
        )
    )
    _style_fig(
        fig_ex,
        height=210,
        margins=dict(l=6, r=6, t=24, b=6),
        showlegend=False,
    )
    fig_ex.update_yaxes(range=[0, max(df_7d["Exchange"].max(), 1) * 1.36])
    st.plotly_chart(fig_ex, use_container_width=True)
    _html(
        f'<div class="viz-info"><b>7D Exchange Orders:</b>'
        f" <b>{tot_7d_ex:,}</b></div></div>"
    )

  _html(
      '<div class="sec-bar">Section 2B — Daily RTO Status & Daily Exchange'
      " Status (7 Days + Full Data Excel)</div>"
  )
  s2b_l, s2b_r = st.columns(2)
  status_palette = [
      "#EF4444",
      "#F97316",
      "#F59E0B",
      "#8B5CF6",
      "#0EA5E9",
      "#10B981",
      "#EC4899",
      "#64748B",
  ]

  with s2b_l:
    _html(
        '<div class="viz-card"><div class="viz-heading">🚚 Daily RTO Status'
        " Breakdown (7 Days)</div>"
    )
    rto_7d_df = f_disp[rto_mask].copy()
    rto_7d_df["_plot_d"] = rto_7d_df["Base_Order_ID"].map(
        win_7d_orders.drop_duplicates("Base_Order_ID").set_index(
            "Base_Order_ID"
        )["_ord_d"]
    )
    st_col_d = (
        _find_col(rto_7d_df, ["Shipment_Status", "Status"])
        if not rto_7d_df.empty
        else None
    )
    if not rto_7d_df.empty:
      rto_7d_df["_rto_st"] = (
          rto_7d_df[st_col_d]
          .fillna("RTO")
          .astype(str)
          .str.strip()
          .replace("", "RTO")
          if st_col_d
          else "RTO"
      )
      rto_st_piv = pd.DataFrame(
          0,
          index=date_lbls_7d,
          columns=sorted(rto_7d_df["_rto_st"].unique().tolist()),
      )
      for d_k, d_lbl in zip(dates_7d, date_lbls_7d):
        sub_d = rto_7d_df[rto_7d_df["_plot_d"] == d_k]
        if not sub_d.empty:
          vc = sub_d.groupby("_rto_st")["Base_Order_ID"].nunique()
          for k_st, v_cnt in vc.items():
            rto_st_piv.loc[d_lbl, k_st] = int(v_cnt)

      fig_rto_st = go.Figure()
      for idx_s, st_nm in enumerate(rto_st_piv.columns):
        y_s = rto_st_piv[st_nm].to_numpy(dtype=int)
        fig_rto_st.add_trace(
            go.Bar(
                x=rto_st_piv.index,
                y=y_s,
                name=st_nm,
                marker=dict(
                    color=status_palette[idx_s % len(status_palette)],
                    cornerradius=4,
                ),
                text=[str(v) if v > 0 else "" for v in y_s],
                textposition="inside",
            )
        )
      _style_fig(
          fig_rto_st,
          height=245,
          margins=dict(l=8, r=8, t=28, b=10),
          hovermode="x unified",
      )
      fig_rto_st.update_layout(barmode="stack")
      st.plotly_chart(
          fig_rto_st, use_container_width=True, key="daily_rto_status_chart"
      )

      rto_full_cols = [
          c
          for c in [
              "Base_Order_ID",
              "Order_ID",
              "Dispatch_Date",
              "Order_Date",
              "Customer_Name",
              "Carrier",
              "Tracking_Number",
              "Shipment_Status",
              "Amount",
              "Order_Notes",
          ]
          if c in rto_7d_df.columns
      ]
      rto_full_view = rto_7d_df.sort_values(
          by="Dispatch_Date_dt", ascending=False
      )[rto_full_cols if rto_full_cols else rto_7d_df.columns.tolist()]
      rto_sum_df = rto_st_piv.reset_index().rename(
          columns={"index": "Order_Date"}
      )
      rto_sum_df["Total_RTO_Orders"] = rto_st_piv.sum(axis=1).values

      st.download_button(
          label="📊 Download Full RTO Status Data (Excel)",
          data=_to_excel_bytes({
              "RTO_Full_Details": rto_full_view,
              "RTO_Daily_Summary": rto_sum_df,
          }),
          file_name=f"daily_rto_status_full_{start_7d}_{selected_date}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          key="dl_daily_rto_status_xlsx",
      )
      _safe_dataframe(
          rto_full_view, use_container_width=True, height=195, hide_index=True
      )
      _html(
          f'<div class="viz-info"><b>7D RTO Full Records:</b>'
          f" <b>{len(rto_full_view):,}</b> rows"
          f" ({int(rto_7d_df['Base_Order_ID'].nunique()):,} unique created"
          f" orders) across <b>{len(rto_st_piv.columns)}</b> status(es).</div>"
      )
    else:
      empty_rto_df = pd.DataFrame(
          {"Order_Date": date_lbls_7d, "RTO_Orders": [0] * 7}
      )
      st.download_button(
          label="📊 Download Full RTO Status Data (Excel)",
          data=_to_excel_bytes({
              "RTO_Full_Details": pd.DataFrame(),
              "RTO_Daily_Summary": empty_rto_df,
          }),
          file_name=f"daily_rto_status_full_{start_7d}_{selected_date}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          key="dl_daily_rto_status_empty_xlsx",
      )
      st.info("No RTO orders in the selected 7-day window.")
    _html("</div>")

  with s2b_r:
    _html(
        '<div class="viz-card"><div class="viz-heading">🔄 Daily Exchange'
        " Status Breakdown (7 Days)</div>"
    )
    ex_7d_df = (
        f_rev[f_rev["_rev_d"].isin(dates_7d)].copy()
        if (not f_rev.empty and "_rev_d" in f_rev.columns)
        else pd.DataFrame()
    )
    ex_st_col = (
        _find_col(
            ex_7d_df,
            ["Reverse_Status", "Return_Status", "Exchange_Status", "Status"],
        )
        if not ex_7d_df.empty
        else None
    )
    if not ex_7d_df.empty and f_rev_id_col:
      ex_7d_df["_ex_st"] = (
          ex_7d_df[ex_st_col]
          .fillna("Exchange")
          .astype(str)
          .str.strip()
          .replace("", "Exchange")
          if ex_st_col
          else "Exchange"
      )
      ex_st_piv = pd.DataFrame(
          0,
          index=date_lbls_7d,
          columns=sorted(ex_7d_df["_ex_st"].unique().tolist()),
      )
      for d_k, d_lbl in zip(dates_7d, date_lbls_7d):
        sub_e = ex_7d_df[ex_7d_df["_rev_d"] == d_k]
        if not sub_e.empty:
          vc_e = sub_e.groupby("_ex_st")[f_rev_id_col].nunique()
          for k_st, v_cnt in vc_e.items():
            ex_st_piv.loc[d_lbl, k_st] = int(v_cnt)

      fig_ex_st = go.Figure()
      for idx_e, st_nm in enumerate(ex_st_piv.columns):
        y_e = ex_st_piv[st_nm].to_numpy(dtype=int)
        fig_ex_st.add_trace(
            go.Bar(
                x=ex_st_piv.index,
                y=y_e,
                name=st_nm,
                marker=dict(
                    color=status_palette[(idx_e + 2) % len(status_palette)],
                    cornerradius=4,
                ),
                text=[str(v) if v > 0 else "" for v in y_e],
                textposition="inside",
            )
        )
      _style_fig(
          fig_ex_st,
          height=245,
          margins=dict(l=8, r=8, t=28, b=10),
          hovermode="x unified",
      )
      fig_ex_st.update_layout(barmode="stack")
      st.plotly_chart(
          fig_ex_st, use_container_width=True, key="daily_ex_status_chart"
      )

      prio_ex_7d = [
          c
          for c in [
              "Order_Created_Date",
              "Base_Order_ID",
              "Order_ID",
              "Pickup_Date",
              "Reverse_Status",
              "Amount",
          ]
          if c in ex_7d_df.columns
      ]
      other_ex_7d = [
          c
          for c in ex_7d_df.columns
          if c not in prio_ex_7d
          and not c.startswith("_")
          and not c.endswith("_dt")
      ]
      ex_full_cols = prio_ex_7d + other_ex_7d
      ex_sort_col = (
          "Pickup_Date_dt" if "Pickup_Date_dt" in ex_7d_df.columns else None
      )
      ex_full_view = (
          ex_7d_df.sort_values(by=ex_sort_col, ascending=False)[ex_full_cols]
          if ex_sort_col
          else ex_7d_df[ex_full_cols]
      )
      ex_sum_df = ex_st_piv.reset_index().rename(
          columns={"index": "Order_Date"}
      )
      ex_sum_df["Total_Exchange_Orders"] = ex_st_piv.sum(axis=1).values

      st.download_button(
          label="📊 Download Full Exchange Status Data (Excel)",
          data=_to_excel_bytes({
              "Exchange_Full_Details": ex_full_view,
              "Exchange_Daily_Summary": ex_sum_df,
          }),
          file_name=f"daily_exchange_status_full_{start_7d}_{selected_date}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          key="dl_daily_ex_status_xlsx",
      )
      _safe_dataframe(
          ex_full_view, use_container_width=True, height=195, hide_index=True
      )
      _html(
          f'<div class="viz-info"><b>7D Exchange Full Records:</b>'
          f" <b>{len(ex_full_view):,}</b> rows"
          f" ({int(ex_7d_df[f_rev_id_col].nunique()):,} unique created orders)"
          f" across <b>{len(ex_st_piv.columns)}</b> status(es).</div>"
      )
    else:
      empty_ex_df = pd.DataFrame(
          {"Order_Date": date_lbls_7d, "Exchange_Orders": [0] * 7}
      )
      st.download_button(
          label="📊 Download Full Exchange Status Data (Excel)",
          data=_to_excel_bytes({
              "Exchange_Full_Details": pd.DataFrame(),
              "Exchange_Daily_Summary": empty_ex_df,
          }),
          file_name=f"daily_exchange_status_full_{start_7d}_{selected_date}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          key="dl_daily_ex_status_empty_xlsx",
      )
      st.info(
          "No exchange records for orders created in the selected 7-day window."
      )
    _html("</div>")

  _html(
      '<div class="sec-bar">Section 3 — MOM RTO & Actionable Unfulfilled'
      " Orders</div>"
  )
  s3_1, s3_2 = st.columns([1.0, 1.6])
  with s3_1:
    _html(
        '<div class="viz-card"><div class="viz-heading">RTO Count Analysis'
        " MOM</div>"
    )
    all_valid_oids = set(valid_orders["Base_Order_ID"].dropna().astype(str))
    ord_ym_map = (
        valid_orders.dropna(subset=["Order_Date_dt"])
        .drop_duplicates("Base_Order_ID")
        .set_index("Base_Order_ID")["Order_Date_dt"]
        .dt.to_period("M")
    )
    rto_all_mask = (
        df_disp_c["Is_RTO"].astype(bool)
        if "Is_RTO" in df_disp_c.columns
        else pd.Series([False] * len(df_disp_c), index=df_disp_c.index)
    ) | df_disp_c["Shipment_Status"].fillna("").astype(str).str.strip().isin([
        "RETURNED_TO_ORIGIN",
        "RETURNING_TO_ORIGIN",
        "RTO Delivered",
        "Set RTO",
    ])
    rto_m = df_disp_c[
        df_disp_c["Base_Order_ID"].isin(all_valid_oids) & rto_all_mask
    ].copy()
    rto_m["YM"] = rto_m["Base_Order_ID"].map(ord_ym_map)
    rto_m = rto_m[
        rto_m["YM"].notna()
        & (rto_m["YM"].dt.to_timestamp().dt.date <= selected_date)
    ]
    mom_s = rto_m.groupby("YM")["Base_Order_ID"].nunique().tail(5)
    m_lbls = [p.strftime("%b") for p in mom_s.index]
    m_vals = mom_s.values
    indigo_shades = ["#818CF8", "#6366F1", "#4F46E5", "#312E81", "#A5B4FC"][
        : len(m_vals)
    ]
    fig_mom = go.Figure(
        go.Bar(
            x=m_lbls,
            y=m_vals,
            marker=dict(color=indigo_shades, cornerradius=6),
            text=[f"<b>{v}</b>" for v in m_vals],
            textposition="outside",
            textfont=dict(size=10.5),
        )
    )
    _style_fig(
        fig_mom,
        height=240,
        margins=dict(l=6, r=6, t=24, b=6),
        showlegend=False,
    )
    fig_mom.update_yaxes(range=[0, max(list(m_vals) + [1]) * 1.30])
    st.plotly_chart(fig_mom, use_container_width=True)
    peak_m_txt = (
        f"{m_lbls[int(np.argmax(m_vals))]} ({int(np.max(m_vals)):,})"
        if len(m_vals) > 0
        else "N/A"
    )
    _html(
        f'<div class="viz-info"><b>Peak Month:</b>'
        f" <b>{peak_m_txt}</b></div></div>"
    )

  with s3_2:
    _html(
        '<div class="viz-card"><div class="viz-heading">Actionable'
        f" Unfulfilled Orders ({latest_ym_val}:"
        f" {latest_month_unful_cnt})</div>"
    )
    show_cols = [
        c
        for c in [
            "Base_Order_ID",
            "Order_Date",
            "Customer_Name",
            "Financial_Status",
            "Fulfillment_Status",
            "Order_Total",
            "Order_Notes",
        ]
        if c in latest_month_unful_df.columns
    ]
    pending_view = latest_month_unful_df.sort_values(
        by="Order_Date_dt", ascending=False
    )[show_cols]
    _safe_dataframe(
        pending_view, use_container_width=True, height=235, hide_index=True
    )
    st.download_button(
        label="⬇️ Download Unfulfilled Orders CSV",
        data=pending_view.to_csv(index=False).encode("utf-8"),
        file_name=f"unfulfilled_{latest_ym_val}_{selected_date.strftime('%Y%m%d')}.csv",
        mime="text/csv",
        key="dl_daily_unful",
    )
    _html("</div>")


# ==============================================================================
# 7. PAGE 2: SHOPIFY ANALYSIS
# ==============================================================================
def render_shopify_page():
  if model_src is None:
    st.warning(
        f"Model file `{MODEL_FILENAME}` was not found in GitHub or local"
        " folders."
    )
    return

  df_orders, df_disp, df_rev = load_model_excel(model_src)
  valid_order_dates = df_orders["Order_Date_dt"].dropna()
  if valid_order_dates.empty:
    st.error("No valid dates found in Order_Date.")
    return

  min_d = valid_order_dates.min().date()
  max_d = valid_order_dates.max().date()

  avail_months_shp = sorted(
      valid_order_dates.dt.to_period("M").astype(str).unique().tolist(),
      reverse=True,
  )
  latest_m_shp = avail_months_shp[0]
  def_end_shp = _resolve_default_latest_date(min_d, max_d)
  def_start_shp, _ = _month_bounds(latest_m_shp, min_d, def_end_shp)
  _sync_refresh_dates("shp", min_d, max_d, def_start_shp, def_end_shp)

  disp_start = st.session_state.get("shp_start_date", def_start_shp)
  disp_end = st.session_state.get("shp_end_date", def_end_shp)

  _html(f"""
    <div class="exec-banner">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Shopify Analysis</div>
                <div class="exec-sub">Every Count Scoped to Order_IDs Created in Selected Period • RTO, Exchange, Dispatch & Return Control</div>
            </div>
        </div>
        <div class="exec-pill">📅 Created: {_fmt_date(disp_start)} — {_fmt_date(disp_end)}</div>
    </div>
    """)

  f_c1, f_c2, f_c3, f_c4 = st.columns([1.15, 1.05, 1.0, 1.0])
  with f_c1:
    sel_m_shp = st.selectbox(
        "🗓️ Month-wise Filter",
        options=["Latest Month (" + latest_m_shp + ")"]
        + avail_months_shp
        + ["All Available Dates"],
        index=0,
        key="shp_month_sel",
    )
  with f_c2:
    preset = st.selectbox(
        "📅 Quick Preset",
        [
            "Month / Latest",
            "01 Oct – 05 Nov 2026",
            "01 Sep – 14 Sep 2026",
            "All Available Dates",
        ],
        index=0,
        key="shp_preset",
    )
  if preset == "01 Sep – 14 Sep 2026":
    p_s = min(max(datetime.date(2026, 9, 1), min_d), max_d)
    p_e = max(min(datetime.date(2026, 9, 14), max_d), min_d)
  elif preset == "All Available Dates" or sel_m_shp == "All Available Dates":
    p_s, p_e = min_d, max_d
  elif preset == "01 Oct – 05 Nov 2026":
    p_s = min(max(datetime.date(2026, 10, 1), min_d), max_d)
    p_e = max(min(datetime.date(2026, 11, 5), max_d), min_d)
  else:
    chosen_m = (
        latest_m_shp if sel_m_shp.startswith("Latest Month") else sel_m_shp
    )
    p_s, p_e = _month_bounds(chosen_m, min_d, max_d)

  if st.session_state.get("_shp_last_choice") != (sel_m_shp, preset):
    st.session_state["_shp_last_choice"] = (sel_m_shp, preset)
    st.session_state["shp_start_date"] = p_s
    st.session_state["shp_end_date"] = p_e
    st.rerun()

  with f_c3:
    start_date = st.date_input(
        "📅 Start Date", min_value=min_d, max_value=max_d, key="shp_start_date"
    )
  with f_c4:
    end_date = st.date_input(
        "📅 End Date", min_value=min_d, max_value=max_d, key="shp_end_date"
    )

  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_orders = df_orders[
      (df_orders["Order_Date_dt"].dt.date >= start_date)
      & (df_orders["Order_Date_dt"].dt.date <= end_date)
  ].copy()

  fin_status_col = _find_col(p_orders, ["Financial_Status"])
  if fin_status_col:
    p_orders = p_orders[
        p_orders[fin_status_col].fillna("").astype(str).str.strip().str.lower()
        != "voided"
    ].copy()

  base_oid_col = _find_col(p_orders, ["Base_Order_ID", "Order_ID", "Name"])
  if base_oid_col:
    p_orders[base_oid_col] = p_orders[base_oid_col].astype(str).str.strip()
  period_ids = set(p_orders[base_oid_col].dropna()) if base_oid_col else set()

  disp_base_col = _find_col(df_disp, ["Base_Order_ID", "Order_ID"])
  p_disp = (
      df_disp[
          df_disp[disp_base_col].astype(str).str.strip().isin(period_ids)
      ].copy()
      if (not df_disp.empty and disp_base_col)
      else pd.DataFrame()
  )
  if not p_disp.empty and disp_base_col:
    p_disp[disp_base_col] = p_disp[disp_base_col].astype(str).str.strip()

  if not p_disp.empty and base_oid_col:
    merge_cols = [
        c
        for c in [
            base_oid_col,
            "Order_Date",
            "Order_Date_dt",
            "Payment_Category",
            "Order_Total",
            "Order_Notes",
            "Customer_Name",
            "Customer_Region",
            "Shipping_State",
            "State",
            "Shipping_City",
        ]
        if c in p_orders.columns
        and (c == base_oid_col or c not in p_disp.columns)
    ]
    p_disp = p_disp.merge(
        p_orders[merge_cols].drop_duplicates(subset=[base_oid_col]),
        left_on=disp_base_col,
        right_on=base_oid_col,
        how="left",
    )

    status_col_d = _find_col(p_disp, ["Shipment_Status", "Status"])
    status_u = (
        p_disp[status_col_d].fillna("").astype(str).str.strip().str.upper()
        if status_col_d
        else pd.Series([""] * len(p_disp))
    )
    del_col_d = _find_col(p_disp, ["Delivered_Date"])
    has_del = (
        (
            p_disp[del_col_d].notna()
            & (p_disp[del_col_d].astype(str).str.strip() != "")
        )
        if del_col_d
        else pd.Series([False] * len(p_disp))
    )
    is_rto = (
        p_disp["Is_RTO"].astype(bool)
        if "Is_RTO" in p_disp.columns
        else pd.Series([False] * len(p_disp))
    )
    is_del = (
        p_disp["Is_Delivered"].astype(bool)
        if "Is_Delivered" in p_disp.columns
        else pd.Series([False] * len(p_disp))
    )
    is_bad = status_u.isin(["CANCELLED", "CANCELED", "LOST"])

    p_disp["True_Delivered"] = (
        (
            is_del
            | (
                status_u.isin(["SHIPPED", "PROCESSING", "OUT_FOR_DELIVERY"])
                & has_del
            )
        )
        & (~is_rto)
        & (~is_bad)
    )
    p_disp["True_In_Transit"] = (
        (~p_disp["True_Delivered"])
        & (~is_rto)
        & (~is_bad)
        & (status_u != "UNDELIVERED")
    )

    received_hub_tokens = {
        "RTO DELIVERED",
        "RTO_DELIVERED",
        "DELIVERED TO HUB",
        "RECEIVED AT HUB",
        "RETURN DELIVERED",
        "RET DELIVERED",
        "RTO RECEIVED",
    }
    p_disp["RTO_Pending_Hub"] = (
        is_rto & (~has_del) & (~status_u.isin(received_hub_tokens))
    )
  else:
    if not p_disp.empty:
      p_disp["True_Delivered"] = False
      p_disp["True_In_Transit"] = False
      p_disp["RTO_Pending_Hub"] = False

  dispatched_ids = (
      set(p_disp[disp_base_col].dropna())
      if (not p_disp.empty and disp_base_col)
      else set()
  )
  not_dispatched = (
      p_orders[~p_orders[base_oid_col].isin(dispatched_ids)].copy()
      if base_oid_col
      else pd.DataFrame()
  )

  del_oids = (
      set(p_disp[p_disp["True_Delivered"]][disp_base_col].dropna())
      if (not p_disp.empty and disp_base_col)
      else set()
  )
  rto_all_oids = (
      set(p_disp[p_disp["Is_RTO"]][disp_base_col].dropna())
      if (not p_disp.empty and disp_base_col)
      else set()
  )
  rto_oids = rto_all_oids - del_oids

  rto_pending_hub_df = (
      p_disp[p_disp["RTO_Pending_Hub"]].copy()
      if not p_disp.empty
      else pd.DataFrame()
  )
  rto_pending_hub_oids = (
      set(rto_pending_hub_df[disp_base_col].dropna())
      if (not rto_pending_hub_df.empty and disp_base_col)
      else set()
  )
  int_oids = (
      (
          set(p_disp[p_disp["True_In_Transit"]][disp_base_col].dropna())
          - del_oids
          - rto_oids
      )
      if (not p_disp.empty and disp_base_col)
      else set()
  )

  rev_base_col = (
      _find_col(df_rev, ["Base_Order_ID", "Order_ID"])
      if not df_rev.empty
      else None
  )
  rev_status_col = (
      _find_col(
          df_rev, ["Reverse_Status", "Return_Status", "Exchange_Status", "Status"]
      )
      if not df_rev.empty
      else None
  )

  if not df_rev.empty and rev_base_col and base_oid_col:
    rev_work = df_rev.copy()
    rev_work["_base_oid"] = rev_work[rev_base_col].astype(str).str.strip()
    p_rev_all = rev_work[rev_work["_base_oid"].isin(period_ids)].copy()

    ord_dt_map_shp = (
        p_orders.dropna(subset=["Order_Date_dt"])
        .drop_duplicates(subset=[base_oid_col])
        .set_index(base_oid_col)["Order_Date_dt"]
    )
    p_rev_all["_created_order_dt"] = p_rev_all["_base_oid"].map(ord_dt_map_shp)
    p_rev_all["Order_Created_Date"] = p_rev_all[
        "_created_order_dt"
    ].dt.strftime("%Y-%m-%d")

    if rev_status_col:
      rev_st_upper = (
          p_rev_all[rev_status_col]
          .fillna("")
          .astype(str)
          .str.strip()
          .str.upper()
      )
      cancelled_tokens = {"CANCELLED", "CANCELED", "VOID"}
      p_rev_active = p_rev_all[~rev_st_upper.isin(cancelled_tokens)].copy()
      p_rev_cancelled = p_rev_all[rev_st_upper.isin(cancelled_tokens)].copy()
    else:
      p_rev_active = p_rev_all.copy()
      p_rev_cancelled = pd.DataFrame(columns=p_rev_all.columns)
  else:
    p_rev_all = pd.DataFrame()
    p_rev_active = pd.DataFrame()
    p_rev_cancelled = pd.DataFrame()

  if not p_orders.empty and base_oid_col:
    p_orders_uniq = p_orders.drop_duplicates(subset=[base_oid_col]).copy()
    tot_ord = int(p_orders[base_oid_col].nunique())
  else:
    p_orders_uniq = p_orders.copy()
    tot_ord = len(p_orders)

  gross_rev = (
      float(p_orders_uniq["Order_Total"].sum())
      if (len(p_orders_uniq) > 0 and "Order_Total" in p_orders_uniq.columns)
      else 0.0
  )
  tot_disc = (
      float(p_orders_uniq["Discount"].sum())
      if ("Discount" in p_orders_uniq.columns and len(p_orders_uniq) > 0)
      else 0.0
  )
  tot_ship = (
      float(p_orders_uniq["Shipping"].sum())
      if ("Shipping" in p_orders_uniq.columns and len(p_orders_uniq) > 0)
      else 0.0
  )

  pure_rto_cnt = len(rto_all_oids)
  canc_exch_cnt = (
      int(p_rev_cancelled["_base_oid"].nunique())
      if (not p_rev_cancelled.empty and "_base_oid" in p_rev_cancelled.columns)
      else 0
  )
  exch_cnt = (
      int(p_rev_active["_base_oid"].nunique())
      if (not p_rev_active.empty and "_base_oid" in p_rev_active.columns)
      else 0
  )

  tot_ret_cnt = pure_rto_cnt + canc_exch_cnt
  disp_cnt = len(dispatched_ids)
  tot_ret_pct = (tot_ret_cnt / disp_cnt * 100) if disp_cnt > 0 else 0.0

  rto_order_ids_set = set(rto_all_oids)
  canc_exch_order_ids_set = (
      set(p_rev_cancelled["_base_oid"].dropna())
      if (not p_rev_cancelled.empty and "_base_oid" in p_rev_cancelled.columns)
      else set()
  )
  all_affected_ret_oids = rto_order_ids_set.union(canc_exch_order_ids_set)

  tot_ret_amt = (
      float(
          p_orders_uniq[p_orders_uniq[base_oid_col].isin(all_affected_ret_oids)][
              "Order_Total"
          ].sum()
      )
      if (len(p_orders_uniq) > 0 and base_oid_col)
      else 0.0
  )
  net_rev = max(gross_rev - tot_ret_amt, 0.0)
  realized_deliv_rev = (
      float(
          p_orders_uniq[p_orders_uniq[base_oid_col].isin(del_oids)][
              "Order_Total"
          ].sum()
      )
      if (len(p_orders_uniq) > 0 and base_oid_col)
      else 0.0
  )

  aov = gross_rev / tot_ord if tot_ord > 0 else 0.0
  deliv_cnt = len(del_oids)
  deliv_pct = (deliv_cnt / disp_cnt * 100) if disp_cnt > 0 else 0.0

  rto_hub_parcels = (
      int(p_disp["RTO_Pending_Hub"].sum()) if not p_disp.empty else 0
  )
  rto_hub_orders = len(rto_pending_hub_oids)

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Unique Orders</div>
                <div class="kpi-val">{tot_ord:,}</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{int(p_orders_uniq['Total_Line_Items'].sum()) if ('Total_Line_Items' in p_orders_uniq.columns and len(p_orders_uniq)>0) else 0:,} Items</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">🛍️</div>
        </div>
        """)
  with k2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Gross Revenue</div>
                <div class="kpi-val">₹{gross_rev:,.2f}</div>
                <span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">AOV: ₹{aov:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#F5F3FF;">💰</div>
        </div>
        """)
  with k3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Net Revenue</div>
                <div class="kpi-val">₹{net_rev:,.2f}</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">Delivered: ₹{realized_deliv_rev:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">📈</div>
        </div>
        """)
  with k4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Discount</div>
                <div class="kpi-val">₹{tot_disc:,.2f}</div>
                <span class="kpi-tag" style="background:#FDF2F8; color:#BE185D;">{tot_disc/max(gross_rev+tot_disc,1)*100:.1f}% Disc. Share</span>
            </div>
            <div class="kpi-ico" style="background:#FDF2F8;">🏷️</div>
        </div>
        """)
  with k5:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Shipping Cost</div>
                <div class="kpi-val">₹{tot_ship:,.2f}</div>
                <span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">Avg: ₹{tot_ship/max(tot_ord,1):,.1f}/Order</span>
            </div>
            <div class="kpi-ico" style="background:#ECFEFF;">🚢</div>
        </div>
        """)

  st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

  f1, f2, f3, f4, f5 = st.columns(5)
  with f1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Unique Dispatched</div>
                <div class="kpi-val">{disp_cnt:,}</div>
                <span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">{disp_cnt/max(tot_ord,1)*100:.1f}% of Orders</span>
            </div>
            <div class="kpi-ico" style="background:#ECFEFF;">📦</div>
        </div>
        """)
  with f2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Unique Delivered</div>
                <div class="kpi-val">{deliv_cnt:,}</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">▲ {deliv_pct:.1f}% Success</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">🚚</div>
        </div>
        """)
  with f3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Returns Display</div>
                <div class="kpi-val">{tot_ret_cnt:,} ({tot_ret_pct:.2f}%)</div>
                <span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">RTO {pure_rto_cnt:,} + Exch Canc {canc_exch_cnt:,}</span>
            </div>
            <div class="kpi-ico" style="background:#FEF2F2;">↩️</div>
        </div>
        """)
  with f4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Pure RTO / Exch Canc</div>
                <div class="kpi-val">{pure_rto_cnt:,} / {canc_exch_cnt:,}</div>
                <span class="kpi-tag" style="background:#FFF1F2; color:#BE123C;">Active Exch: {exch_cnt:,}</span>
            </div>
            <div class="kpi-ico" style="background:#FFF1F2;">🔄</div>
        </div>
        """)
  with f5:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">RTO Pending Hub</div>
                <div class="kpi-val">{rto_hub_parcels:,}</div>
                <span class="kpi-tag" style="background:#FFF7ED; color:#C2410C;">{rto_hub_orders:,} Unique Orders</span>
            </div>
            <div class="kpi-ico" style="background:#FFF7ED;">🏭</div>
        </div>
        """)

  st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)

  if p_orders.empty:
    st.info(
        "No orders found between"
        f" {_fmt_date(start_date)} and {_fmt_date(end_date)}."
    )
    return

  tab1, tab2, tab3, tab4 = st.tabs([
      "📈 Overview & Funnel",
      "↩️ RTO & Exchange Analysis",
      "👗 Top Products & Age Groups",
      "📋 Actionable Tables",
  ])

  with tab1:
    c_left, c_right = st.columns([1.85, 1.15])
    with c_left:
      _html(
          '<div class="card-box"><div class="card-title">📊 Daily Unique'
          " Orders & Revenue Trend</div>"
      )
      p_orders_uniq["Order_Date_Only"] = p_orders_uniq["Order_Date_dt"].dt.date
      daily = (
          p_orders_uniq.groupby("Order_Date_Only")
          .agg(Orders=(base_oid_col, "nunique"), Revenue=("Order_Total", "sum"))
          .reset_index()
          .sort_values("Order_Date_Only")
      )
      daily["Date_Label"] = pd.to_datetime(daily["Order_Date_Only"]).dt.strftime(
          "%d %b"
      )
      daily["Rev_Lakhs"] = (daily["Revenue"] / 1e5).round(2)
      daily["AOV"] = np.where(
          daily["Orders"] > 0, daily["Revenue"] / daily["Orders"], 0.0
      )
      daily["Custom_Hover"] = [
          f"₹{rev:,.2f} (₹{rev/1e5:.2f}L) | AOV: ₹{aov_v:,.0f}"
          for rev, aov_v in zip(daily["Revenue"], daily["AOV"])
      ]

      fig_dual = make_subplots(specs=[[{"secondary_y": True}]])
      fig_dual.add_trace(
          go.Bar(
              x=daily["Date_Label"],
              y=daily["Orders"],
              name="Unique Orders",
              marker=dict(color="#6366F1", cornerradius=6),
              opacity=0.88,
              text=daily["Orders"],
              textposition="outside",
              cliponaxis=False,
              textfont=dict(
                  size=10, color="#312E81", family="Plus Jakarta Sans"
              ),
              hovertemplate=(
                  "<b>%{x}</b><br>Unique Orders: %{y:,}<extra></extra>"
              ),
          ),
          secondary_y=False,
      )
      fig_dual.add_trace(
          go.Scatter(
              x=daily["Date_Label"],
              y=daily["Rev_Lakhs"],
              name="Revenue (₹ Lakhs)",
              mode="lines+markers",
              fill="tozeroy",
              fillcolor="rgba(236, 72, 153, 0.08)",
              line=dict(color="#EC4899", width=3, shape="spline"),
              marker=dict(
                  size=7, color="#FFFFFF", line=dict(width=2.5, color="#EC4899")
              ),
              customdata=daily["Custom_Hover"],
              hovertemplate="Revenue: %{customdata}<extra></extra>",
          ),
          secondary_y=True,
      )
      max_ord_y = (
          max(float(daily["Orders"].max()) * 1.28, 5.0)
          if not daily.empty
          else 10.0
      )
      max_rev_y = (
          max(float(daily["Rev_Lakhs"].max()) * 1.28, 0.5)
          if not daily.empty
          else 1.0
      )
      _style_fig(
          fig_dual,
          height=410,
          margins=dict(l=15, r=15, t=40, b=60),
          hovermode="x unified",
      )
      fig_dual.update_layout(barmode="group", bargap=0.28)
      fig_dual.update_xaxes(
          tickangle=-45, tickfont=dict(size=11, color="#475569"), nticks=18
      )
      fig_dual.update_yaxes(
          title_text="Unique Orders", range=[0, max_ord_y], secondary_y=False
      )
      fig_dual.update_yaxes(
          title_text="Revenue (₹ Lakhs)",
          range=[0, max_rev_y],
          showgrid=False,
          secondary_y=True,
      )
      st.plotly_chart(fig_dual, use_container_width=True)

      _html(
          '<div style="font-size:13px; font-weight:700; color:#334155;'
          ' margin-top:10px; margin-bottom:6px;">📋 Day-Wise Orders &'
          " Revenue Verification</div>"
      )
      d_verify = (
          p_orders_uniq.groupby("Order_Date_Only")
          .agg(
              Unique_Orders=(base_oid_col, "nunique"),
              Revenue_INR=("Order_Total", "sum"),
              Discount_INR=(
                  ("Discount", "sum")
                  if "Discount" in p_orders_uniq.columns
                  else ("Order_Total", lambda s: 0.0)
              ),
              Shipping_INR=(
                  ("Shipping", "sum")
                  if "Shipping" in p_orders_uniq.columns
                  else ("Order_Total", lambda s: 0.0)
              ),
          )
          .reset_index()
          .sort_values("Order_Date_Only")
      )
      d_verify["Date"] = pd.to_datetime(d_verify["Order_Date_Only"]).dt.strftime(
          "%d %b %Y"
      )
      d_verify["AOV_INR"] = np.where(
          d_verify["Unique_Orders"] > 0,
          (d_verify["Revenue_INR"] / d_verify["Unique_Orders"]).round(0),
          0,
      )
      d_verify["Revenue_INR"] = d_verify["Revenue_INR"].round(2)
      d_verify["Discount_INR"] = d_verify["Discount_INR"].round(2)
      d_verify["Shipping_INR"] = d_verify["Shipping_INR"].round(2)
      _safe_dataframe(
          d_verify[[
              "Date",
              "Unique_Orders",
              "Revenue_INR",
              "AOV_INR",
              "Discount_INR",
              "Shipping_INR",
          ]],
          use_container_width=True,
          height=210,
          hide_index=True,
      )
      st.markdown("</div>", unsafe_allow_html=True)

    with c_right:
      _html(
          '<div class="card-box"><div class="card-title">🎯 Order-to-Delivery'
          " Funnel (Unique Orders)</div>"
      )
      funnel_labels = [
          "Orders Created",
          "Dispatched",
          "True Delivered",
          "Pure RTO Orders",
          "Exch Cancelled",
          "RTO Pending Hub",
          "In-Transit",
          "Not Dispatched",
      ]
      funnel_vals = [
          tot_ord,
          disp_cnt,
          deliv_cnt,
          pure_rto_cnt,
          canc_exch_cnt,
          rto_hub_orders,
          len(int_oids),
          len(not_dispatched),
      ]
      funnel_colors = [
          "#4F46E5",
          "#0EA5E9",
          "#10B981",
          "#EF4444",
          "#E11D48",
          "#EA580C",
          "#F59E0B",
          "#94A3B8",
      ]
      fig_fun = go.Figure(
          go.Bar(
              y=funnel_labels[::-1],
              x=funnel_vals[::-1],
              orientation="h",
              marker=dict(color=funnel_colors[::-1], cornerradius=8),
              text=[f"<b>{v:,}</b>" for v in funnel_vals[::-1]],
              textposition="outside",
              cliponaxis=False,
              textfont=dict(size=12, color="#0F172A"),
          )
      )
      _style_fig(
          fig_fun,
          height=410,
          margins=dict(l=10, r=60, t=20, b=20),
          showlegend=False,
      )
      fig_fun.update_xaxes(range=[0, max(funnel_vals + [1]) * 1.22])
      fig_fun.update_yaxes(showgrid=False, tickfont=dict(size=12))
      st.plotly_chart(fig_fun, use_container_width=True)
      st.markdown("</div>", unsafe_allow_html=True)

  with tab2:
    m1, m2, m3, m4, m5 = st.columns(5)
    with m1:
      _html(
          '<div class="sub-kpi"><div><div class="sub-kpi-lbl">Total Returns'
          f' Display</div><div class="sub-kpi-val">{tot_ret_cnt:,}'
          f' ({tot_ret_pct:.2f}%)</div></div><div class="sub-kpi-ico"'
          ' style="background:#FEF2F2;">↩️</div></div>'
      )
    with m2:
      _html(
          '<div class="sub-kpi"><div><div class="sub-kpi-lbl">Total Return'
          ' Amount</div><div'
          f' class="sub-kpi-val">₹{tot_ret_amt:,.2f}</div></div><div'
          ' class="sub-kpi-ico" style="background:#FFF1F2;">💸</div></div>'
      )
    with m3:
      _html(
          '<div class="sub-kpi"><div><div class="sub-kpi-lbl">Pure RTO'
          f' Orders</div><div class="sub-kpi-val">{pure_rto_cnt:,}</div></div><div'
          ' class="sub-kpi-ico" style="background:#FFEDD5;">🚚</div></div>'
      )
    with m4:
      _html(
          '<div class="sub-kpi"><div><div class="sub-kpi-lbl">Exchanged'
          ' Cancelled</div><div'
          f' class="sub-kpi-val">{canc_exch_cnt:,}</div></div><div'
          ' class="sub-kpi-ico" style="background:#FCE7F3;">❌</div></div>'
      )
    with m5:
      _html(
          '<div class="sub-kpi"><div><div class="sub-kpi-lbl">Active Exchange'
          f' Orders</div><div class="sub-kpi-val">{exch_cnt:,}</div></div><div'
          ' class="sub-kpi-ico" style="background:#F3E8FF;">🔄</div></div>'
      )

    _html(f"""
        <div class="sec-header-rto">
            <div class="sec-title">🚚 Section 1: Pure RTO Analysis (Created Orders — Pure RTO: {pure_rto_cnt:,} | Cancelled Exchanges: {canc_exch_cnt:,} | Total Returns: {tot_ret_cnt:,})</div>
            <div class="sec-sub">RTO Status Donut, Region & State-wise RTO Returns & Day-Wise RTO Orders Trend (by Order Created Date)</div>
        </div>
        """)

    rto_df = (
        p_disp[p_disp["Is_RTO"]].copy()
        if (not p_disp.empty and "Is_RTO" in p_disp.columns)
        else pd.DataFrame()
    )
    rto_c1, rto_c2, rto_c3 = st.columns([1.05, 1.1, 1.35])

    with rto_c1:
      _html(
          '<div class="card-box"><div class="card-title">🍩 RTO Status'
          " Breakdown (Donut)</div>"
      )
      if not rto_df.empty and disp_base_col:
        st_col_rto = _find_col(rto_df, ["Shipment_Status", "Status"])
        if st_col_rto:
          rto_st_agg = (
              rto_df.groupby(
                  rto_df[st_col_rto].fillna("RTO").astype(str).str.strip()
              )[disp_base_col]
              .nunique()
              .reset_index(name="Count")
          )
          rto_st_agg.columns = ["Status", "Count"]
        else:
          rto_st_agg = pd.DataFrame({
              "Status": ["RTO Pending Hub", "RTO Received Hub"],
              "Count": [rto_hub_orders, max(pure_rto_cnt - rto_hub_orders, 0)],
          })
        rto_st_agg = rto_st_agg[rto_st_agg["Count"] > 0]
        st.plotly_chart(
            _make_donut_fig(
                rto_st_agg["Status"].tolist(),
                rto_st_agg["Count"].tolist(),
                ["#EF4444", "#F97316", "#F59E0B", "#0EA5E9", "#8B5CF6", "#10B981"],
                f"<b>{pure_rto_cnt:,}</b><br>Pure RTO",
            ),
            use_container_width=True,
            key="shp_s1_rto_donut",
        )
        top_rto_st = rto_st_agg.sort_values("Count", ascending=False).iloc[0]
        _html(
            f'<div class="viz-info"><b>Top RTO Status:</b>'
            f' <b>{top_rto_st["Status"]}</b>'
            f' ({int(top_rto_st["Count"]):,}) · Pending Hub:'
            f" <b>{rto_hub_orders:,}</b>.</div>"
        )
      else:
        st.info("No RTO orders in selected period.")
      _html("</div>")

    with rto_c2:
      _html(
          '<div class="card-box"><div class="card-title">🗺️ Region &'
          " State-wise RTO Returns</div>"
      )
      if not rto_df.empty and disp_base_col:
        r_col_d = _find_col(rto_df, ["Customer_Region", "Region"])
        s_col_d = _find_col(rto_df, ["Shipping_State", "State"])
        if r_col_d and s_col_d:
          rto_df["Region_State_Lbl"] = (
              rto_df[r_col_d].fillna("Unknown").astype(str).str.strip()
              + " — "
              + rto_df[s_col_d].fillna("Unknown").astype(str).str.strip()
          )
          geo_rto = (
              rto_df.groupby("Region_State_Lbl")[disp_base_col]
              .nunique()
              .reset_index(name="RTO_Orders")
              .sort_values("RTO_Orders", ascending=True)
              .tail(8)
          )
          y_lbl_col = "Region_State_Lbl"
        else:
          fallback_col = (
              r_col_d or s_col_d or _find_col(rto_df, ["Shipping_City", "City"])
          )
          geo_rto = (
              rto_df.groupby(
                  rto_df[fallback_col].fillna("Unknown").astype(str).str.strip()
              )[disp_base_col]
              .nunique()
              .reset_index(name="RTO_Orders")
              .sort_values("RTO_Orders", ascending=True)
              .tail(8)
          )
          y_lbl_col = fallback_col

        fig_geo_rto = go.Figure(
            go.Bar(
                y=geo_rto[y_lbl_col],
                x=geo_rto["RTO_Orders"],
                orientation="h",
                marker=dict(color="#0284C7", cornerradius=8),
                text=geo_rto["RTO_Orders"],
                textposition="outside",
                cliponaxis=False,
            )
        )
        _style_fig(
            fig_geo_rto,
            height=370,
            margins=dict(l=10, r=45, t=20, b=20),
            showlegend=False,
        )
        fig_geo_rto.update_xaxes(
            range=[0, max(float(geo_rto["RTO_Orders"].max()) * 1.28, 3.0)]
        )
        st.plotly_chart(
            fig_geo_rto, use_container_width=True, key="shp_s1_geo_rto"
        )
        top_geo_row = geo_rto.iloc[-1]
        _html(
            f'<div class="viz-info"><b>Highest RTO Segment:</b>'
            f' <b>{top_geo_row[y_lbl_col]}</b>'
            f' ({int(top_geo_row["RTO_Orders"]):,} orders).</div>'
        )
      else:
        st.info("No RTO region/state data.")
      _html("</div>")

    with rto_c3:
      _html(
          '<div class="card-box"><div class="card-title">📅 Day-Wise RTO Orders'
          " Analysis (Created Date)</div>"
      )
      if (
          not rto_df.empty
          and "Order_Date_dt" in rto_df.columns
          and disp_base_col
      ):
        d_rto = (
            rto_df.groupby(rto_df["Order_Date_dt"].dt.date)[disp_base_col]
            .nunique()
            .reset_index(name="RTO_Count")
            .sort_values("Order_Date_dt")
        )
        d_rto["Date_Lbl"] = pd.to_datetime(d_rto["Order_Date_dt"]).dt.strftime(
            "%d %b"
        )
        fig_d_rto = go.Figure()
        fig_d_rto.add_trace(
            go.Bar(
                x=d_rto["Date_Lbl"],
                y=d_rto["RTO_Count"],
                name="Day-Wise RTO",
                marker=dict(color="#FB923C", cornerradius=6),
                text=d_rto["RTO_Count"],
                textposition="outside",
                cliponaxis=False,
            )
        )
        fig_d_rto.add_trace(
            go.Scatter(
                x=d_rto["Date_Lbl"],
                y=d_rto["RTO_Count"],
                name="Trend",
                mode="lines+markers",
                fill="tozeroy",
                fillcolor="rgba(234, 88, 12, 0.10)",
                line=dict(color="#EA580C", width=2.6, shape="spline"),
                marker=dict(
                    size=6.5,
                    color="#FFFFFF",
                    line=dict(color="#EA580C", width=2),
                ),
            )
        )
        _style_fig(
            fig_d_rto,
            height=370,
            margins=dict(l=15, r=15, t=25, b=55),
            showlegend=False,
            hovermode="x unified",
        )
        fig_d_rto.update_xaxes(tickangle=-45, nticks=18)
        fig_d_rto.update_yaxes(
            range=[0, max(float(d_rto["RTO_Count"].max()) * 1.32, 3.0)]
        )
        st.plotly_chart(
            fig_d_rto, use_container_width=True, key="shp_s1_day_rto"
        )
        peak_rto_row = d_rto.loc[d_rto["RTO_Count"].idxmax()]
        _html(
            '<div class="viz-info"><b>Peak RTO Day:</b>'
            f' <b>{peak_rto_row["Date_Lbl"]}</b>'
            f' ({int(peak_rto_row["RTO_Count"]):,}) · Avg:'
            f' <b>{d_rto["RTO_Count"].mean():.1f}/day</b>.</div>'
        )
      else:
        st.info("No day-wise RTO data.")
      _html("</div>")

    all_exch_cnt = (
        int(p_rev_all["_base_oid"].nunique())
        if (not p_rev_all.empty and "_base_oid" in p_rev_all.columns)
        else 0
    )
    _html(f"""
        <div class="sec-header-exch">
            <div class="sec-title">🔄 Section 2: Exchange Analysis (Created Orders — All Unique Exchanges: {all_exch_cnt:,} | Active: {exch_cnt:,} | Cancelled: {canc_exch_cnt:,})</div>
            <div class="sec-sub">Exchanged Status by Reverse_Status, Day-Wise Exchange Orders (by Order Created Date) & Reverse Logistics Table</div>
        </div>
        """)

    ex_c1, ex_c2 = st.columns([1.05, 1.45])
    with ex_c1:
      _html(
          '<div class="card-box"><div class="card-title">🍩 Exchange Status'
          " by Reverse_Status (Unique Orders)</div>"
      )
      if not p_rev_all.empty and "_base_oid" in p_rev_all.columns:
        if rev_status_col:
          ex_st_df = (
              p_rev_all.groupby(
                  p_rev_all[rev_status_col]
                  .fillna("Unknown")
                  .astype(str)
                  .str.strip()
              )["_base_oid"]
              .nunique()
              .reset_index(name="Count")
          )
          ex_st_df.columns = ["Reverse_Status", "Count"]
        else:
          ex_st_df = pd.DataFrame({
              "Reverse_Status": ["Recorded"],
              "Count": [int(p_rev_all["_base_oid"].nunique())],
          })
        ex_st_df = ex_st_df[ex_st_df["Count"] > 0]
        st.plotly_chart(
            _make_donut_fig(
                ex_st_df["Reverse_Status"].tolist(),
                ex_st_df["Count"].tolist(),
                ["#10B981", "#8B5CF6", "#F59E0B", "#0EA5E9", "#EF4444", "#EC4899"],
                f"<b>{all_exch_cnt:,}</b><br>Total Exch",
            ),
            use_container_width=True,
            key="shp_s2_ex_donut",
        )
        _html(
            f'<div class="viz-info"><b>Exchange Mix:</b> Active'
            f" <b>{exch_cnt:,}</b> vs Cancelled <b>{canc_exch_cnt:,}</b>"
            f" across {len(ex_st_df)} statuses (created orders).</div>"
        )
      else:
        st.info("No Exchange records for orders created in selected period.")
      _html("</div>")

    with ex_c2:
      _html(
          '<div class="card-box"><div class="card-title">📅 Day-Wise Exchange'
          " Orders Analysis (Created Date)</div>"
      )
      if (
          not p_rev_all.empty
          and "_created_order_dt" in p_rev_all.columns
          and p_rev_all["_created_order_dt"].notna().any()
      ):
        d_ex = (
            p_rev_all.dropna(subset=["_created_order_dt"])
            .groupby(p_rev_all["_created_order_dt"].dt.date)["_base_oid"]
            .nunique()
            .reset_index(name="Exchange_Count")
            .rename(columns={"_created_order_dt": "Order_Date_dt"})
            .sort_values("Order_Date_dt")
        )
        d_ex["Date_Lbl"] = pd.to_datetime(d_ex["Order_Date_dt"]).dt.strftime(
            "%d %b"
        )
        fig_d_ex = go.Figure()
        fig_d_ex.add_trace(
            go.Bar(
                x=d_ex["Date_Lbl"],
                y=d_ex["Exchange_Count"],
                name="Day-Wise Exchanges",
                marker=dict(color="#A855F7", cornerradius=6),
                text=d_ex["Exchange_Count"],
                textposition="outside",
                cliponaxis=False,
            )
        )
        fig_d_ex.add_trace(
            go.Scatter(
                x=d_ex["Date_Lbl"],
                y=d_ex["Exchange_Count"],
                name="Trend",
                mode="lines+markers",
                fill="tozeroy",
                fillcolor="rgba(124, 58, 237, 0.10)",
                line=dict(color="#7C3AED", width=2.6, shape="spline"),
                marker=dict(
                    size=6.5,
                    color="#FFFFFF",
                    line=dict(color="#7C3AED", width=2),
                ),
            )
        )
        _style_fig(
            fig_d_ex,
            height=370,
            margins=dict(l=15, r=15, t=25, b=55),
            showlegend=False,
            hovermode="x unified",
        )
        fig_d_ex.update_xaxes(tickangle=-45, nticks=18)
        fig_d_ex.update_yaxes(
            range=[0, max(float(d_ex["Exchange_Count"].max()) * 1.32, 3.0)]
        )
        st.plotly_chart(
            fig_d_ex, use_container_width=True, key="shp_s2_day_ex"
        )
        peak_ex_row = d_ex.loc[d_ex["Exchange_Count"].idxmax()]
        _html(
            '<div class="viz-info"><b>Peak Exchange Day:</b>'
            f' <b>{peak_ex_row["Date_Lbl"]}</b>'
            f' ({int(peak_ex_row["Exchange_Count"]):,}) · Unique Orders:'
            f' <b>{all_exch_cnt:,}</b> · Avg:'
            f' <b>{d_ex["Exchange_Count"].mean():.1f}/day</b>.</div>'
        )
      else:
        st.info("No day-wise exchange data in selected period.")
      _html("</div>")

    st.markdown(
        "#### 🔄 Exchanges Detail (Fact_Reverse_Logistics — Active:"
        f" {exch_cnt:,} | Cancelled: {canc_exch_cnt:,})"
    )
    if not p_rev_all.empty:
      prio_rev_cols = [
          c
          for c in [
              "Order_Created_Date",
              "Base_Order_ID",
              "Order_ID",
              "Pickup_Date",
              "Reverse_Status",
              "Amount",
          ]
          if c in p_rev_all.columns
      ]
      other_rev_cols = [
          c
          for c in p_rev_all.columns
          if c not in prio_rev_cols and not c.startswith("_")
      ]
      rev_show_cols = prio_rev_cols + other_rev_cols
      _safe_dataframe(
          p_rev_all[rev_show_cols],
          use_container_width=True,
          height=250,
          hide_index=True,
      )
      st.download_button(
          "⬇️ Download Reverse Logistics CSV",
          p_rev_all[rev_show_cols].to_csv(index=False).encode("utf-8"),
          f"exchanges_{start_date}_{end_date}.csv",
          "text/csv",
          key="dl_shp_exch",
      )
    else:
      st.info("No Exchange records found for orders created in selected window.")

    if not p_disp.empty and disp_base_col:
      prod_col_ctrl = _find_col(
          p_disp, ["Clean_Product_Name", "Product_Name", "Title", "SKU"]
      )
      age_col_ctrl = _find_col(
          p_disp, ["Product_Age_Group", "Age_Group", "Size"]
      )
      exch_all_oids = (
          set(p_rev_all["_base_oid"].dropna())
          if (not p_rev_all.empty and "_base_oid" in p_rev_all.columns)
          else set()
      )

      ctrl_df = p_disp.copy()
      ctrl_df["_sku_lbl"] = (
          ctrl_df[prod_col_ctrl]
          .fillna("Unknown")
          .astype(str)
          .str.strip()
          .replace("", "Unknown")
          if prod_col_ctrl
          else "Unknown"
      )
      if age_col_ctrl:
        ctrl_df["_size_lbl"] = (
            ctrl_df[age_col_ctrl]
            .fillna("Unspecified")
            .astype(str)
            .str.strip()
            .replace("", "Unspecified")
        )
      else:
        ctrl_df["_size_lbl"] = _extract_size_from_text(ctrl_df["_sku_lbl"])

      ctrl_df["_is_rto_flag"] = ctrl_df[disp_base_col].isin(rto_all_oids)
      ctrl_df["_is_exch_flag"] = ctrl_df[disp_base_col].isin(exch_all_oids)
      ctrl_df["_is_issue_flag"] = (
          ctrl_df["_is_rto_flag"] | ctrl_df["_is_exch_flag"]
      )

      sku_grp = (
          ctrl_df[
              ~ctrl_df["_sku_lbl"]
              .str.lower()
              .isin(["", "nan", "none", "unknown", "standard"])
          ]
          .groupby("_sku_lbl")
          .agg(
              Dispatched_Orders=(disp_base_col, "nunique"),
              RTO_Orders=(
                  disp_base_col,
                  lambda s: s[ctrl_df.loc[s.index, "_is_rto_flag"]].nunique(),
              ),
              Exchange_Return_Orders=(
                  disp_base_col,
                  lambda s: s[ctrl_df.loc[s.index, "_is_exch_flag"]].nunique(),
              ),
              Total_Issue_Orders=(
                  disp_base_col,
                  lambda s: s[ctrl_df.loc[s.index, "_is_issue_flag"]].nunique(),
              ),
          )
          .reset_index()
          .rename(columns={"_sku_lbl": "Product_SKU"})
      )
      size_grp = (
          ctrl_df[
              ~ctrl_df["_size_lbl"].str.lower().isin([
                  "",
                  "nan",
                  "none",
                  "unspecified",
                  "standard / free size",
              ])
          ]
          .groupby("_size_lbl")
          .agg(
              Orders=(disp_base_col, "nunique"),
              Issues=(
                  disp_base_col,
                  lambda s: s[ctrl_df.loc[s.index, "_is_issue_flag"]].nunique(),
              ),
          )
          .reset_index()
          .rename(columns={"_size_lbl": "Size_Age_Group"})
      )
      _render_rto_return_control_section(
          sku_df=sku_grp,
          size_df=size_grp,
          sku_col_name="Product_SKU",
          size_col_name="Size_Age_Group",
          rto_col_name="RTO_Orders",
          ret_col_name="Exchange_Return_Orders",
          issue_col_name="Total_Issue_Orders",
          total_ord_col_name="Dispatched_Orders",
          start_date=start_date,
          end_date=end_date,
          key_prefix="shp",
      )

  with tab3:
    p1, p2 = st.columns([1.2, 1])
    with p1:
      _html(
          '<div class="card-box"><div class="card-title">🏆 Top 7 Bestselling'
          " Delivered Products</div>"
      )
      prod_col = (
          _find_col(p_disp, ["Clean_Product_Name", "Product_Name", "Title"])
          if not p_disp.empty
          else None
      )
      if not p_disp.empty and prod_col:
        prod_s = (
            p_disp[p_disp["True_Delivered"]][prod_col]
            .dropna()
            .astype(str)
            .str.strip()
        )
        prod_s = prod_s[
            ~prod_s.str.lower().isin([
                "",
                "nan",
                "none",
                "garment item",
                "manual dispatch item",
                "dresses",
                "standard",
            ])
        ]
        top_p = prod_s.value_counts().head(7)
        if not top_p.empty:
          mv = top_p.max()
          for rank, (name, cnt) in enumerate(top_p.items(), start=1):
            pct = cnt / mv * 100
            short = name if len(name) <= 44 else name[:44] + "..."
            _html(
                f'<div class="prod-row"><div class="prod-meta"><span>#{rank}'
                f' &nbsp;{short}</span><span style="color:#DB2777;">{cnt:,}'
                ' pcs</span></div><div class="prod-track"><div'
                f' class="prod-fill" style="width:{pct:.1f}%;"></div></div></div>'
            )
      _html("</div>")

    with p2:
      _html(
          '<div class="card-box"><div class="card-title">👶 Top Kids Age'
          " Groups (Delivered)</div>"
      )
      age_col = (
          _find_col(p_disp, ["Product_Age_Group", "Age_Group", "Size"])
          if not p_disp.empty
          else None
      )
      if not p_disp.empty and age_col:
        age_s = (
            p_disp[p_disp["True_Delivered"]][age_col]
            .dropna()
            .astype(str)
            .str.strip()
        )
        age_s = age_s[
            ~age_s.str.lower().isin(["", "nan", "none", "standard / free size"])
        ]
        top_a = age_s.value_counts().head(7).reset_index()
        top_a.columns = ["Age Group", "Count"]
        if not top_a.empty:
          age_palette = [
              "#8B5CF6",
              "#7C3AED",
              "#6366F1",
              "#4F46E5",
              "#0EA5E9",
              "#06B6D4",
              "#10B981",
          ]
          fig_age = go.Figure(
              go.Bar(
                  x=top_a["Age Group"],
                  y=top_a["Count"],
                  marker=dict(
                      color=age_palette[: len(top_a)], cornerradius=8
                  ),
                  text=top_a["Count"],
                  textposition="outside",
                  cliponaxis=False,
              )
          )
          _style_fig(
              fig_age,
              height=310,
              margins=dict(l=10, r=10, t=25, b=10),
              showlegend=False,
          )
          fig_age.update_yaxes(
              range=[0, max(float(top_a["Count"].max()) * 1.25, 3.0)]
          )
          st.plotly_chart(fig_age, use_container_width=True)
      _html("</div>")

  with tab4:
    st.markdown(
        f"#### 🏭 RTO Pending to Hub ({rto_hub_parcels} Parcels /"
        f" {rto_hub_orders} Unique Orders)"
    )
    hub_cols = [
        c
        for c in [
            "Order_ID",
            "Base_Order_ID",
            "Order_Date",
            "Dispatch_Date",
            "Carrier",
            "Tracking_Number",
            "Shipment_Status",
            "Order_Total",
            "Order_Notes",
        ]
        if c in rto_pending_hub_df.columns
    ]
    hub_view = (
        rto_pending_hub_df[hub_cols]
        if not rto_pending_hub_df.empty
        else pd.DataFrame(columns=hub_cols)
    )
    _safe_dataframe(
        hub_view, use_container_width=True, height=280, hide_index=True
    )
    st.download_button(
        "⬇️ Download RTO Pending Hub CSV",
        hub_view.to_csv(index=False).encode("utf-8"),
        "rto_pending_hub.csv",
        "text/csv",
        key="dl_shp_hub",
    )

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    t_col1, t_col2 = st.columns(2)
    with t_col1:
      st.markdown(
          "#### 🚚 Truly In-Transit Parcels"
          f" ({int(p_disp['True_In_Transit'].sum()) if (not p_disp.empty and 'True_In_Transit' in p_disp.columns) else 0})"
      )
      it_cols = [
          c
          for c in [
              "Order_ID",
              "Base_Order_ID",
              "Order_Date",
              "Dispatch_Date",
              "Carrier",
              "Shipment_Status",
              "Order_Total",
              "Order_Notes",
          ]
          if c in p_disp.columns
      ]
      it_view = (
          p_disp[p_disp["True_In_Transit"]][it_cols]
          if (not p_disp.empty and "True_In_Transit" in p_disp.columns)
          else pd.DataFrame(columns=it_cols)
      )
      _safe_dataframe(
          it_view, use_container_width=True, height=340, hide_index=True
      )
      st.download_button(
          "⬇️ Download In-Transit CSV",
          it_view.to_csv(index=False).encode("utf-8"),
          "in_transit.csv",
          "text/csv",
          key="dl_shp_it",
      )

    with t_col2:
      st.markdown(f"#### ⏳ Not Dispatched Orders ({len(not_dispatched)})")
      nd_cols = [
          c
          for c in [
              base_oid_col,
              "Order_Date",
              "Financial_Status",
              "Fulfillment_Status",
              "Order_Total",
              "Order_Notes",
          ]
          if c and c in not_dispatched.columns
      ]
      nd_view = (
          not_dispatched[nd_cols]
          if not not_dispatched.empty
          else pd.DataFrame(columns=nd_cols)
      )
      _safe_dataframe(
          nd_view, use_container_width=True, height=340, hide_index=True
      )
      st.download_button(
          "⬇️ Download Not-Dispatched CSV",
          nd_view.to_csv(index=False).encode("utf-8"),
          "not_dispatched.csv",
          "text/csv",
          key="dl_shp_nd",
      )


# ==============================================================================
# 7B. PAGE 2B: SHOPIFY FORECAST & COHORT
# ==============================================================================
def render_shopify_forecast_page():
  """Render Shopify July-to-latest-month comparison, forecast & Customer Cohort Analysis at bottom."""
  if model_src is None:
    st.warning(
        f"Model file `{MODEL_FILENAME}` was not found in GitHub or local"
        " folders."
    )
    return

  df_orders, df_disp, df_rev = load_model_excel(model_src)
  valid_dates = df_orders["Order_Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid dates found in Order_Date.")
    return

  fin_col = _find_col(df_orders, ["Financial_Status"])
  if fin_col:
    orders_clean = df_orders[
        df_orders[fin_col].fillna("").astype(str).str.strip().str.lower()
        != "voided"
    ].copy()
  else:
    orders_clean = df_orders.copy()

  oid_col = _find_col(orders_clean, ["Base_Order_ID", "Order_ID", "Name"])
  if not oid_col:
    st.error("Order identifier column (Base_Order_ID / Order_ID) not found.")
    return

  orders_clean["_dt"] = orders_clean["Order_Date_dt"]
  orders_clean = orders_clean.dropna(subset=["_dt"]).copy()
  if orders_clean.empty:
    st.error("No valid non-voided order dates available.")
    return

  max_dt = orders_clean["_dt"].max().date()
  min_dt = orders_clean["_dt"].min().date()
  latest_end_fc = _resolve_default_latest_date(min_dt, max_dt)
  july_candidate = datetime.date(latest_end_fc.year, 7, 1)
  if july_candidate > latest_end_fc:
    july_candidate = datetime.date(latest_end_fc.year - 1, 7, 1)
  start_bound = max(min_dt, july_candidate)

  jul_df = orders_clean[
      (orders_clean["_dt"].dt.date >= start_bound)
      & (orders_clean["_dt"].dt.date <= max_dt)
  ].copy()
  if jul_df.empty:
    jul_df = orders_clean.copy()
    start_bound = jul_df["_dt"].min().date()

  avail_months_fc = sorted(
      orders_clean["_dt"].dt.to_period("M").astype(str).unique().tolist(),
      reverse=True,
  )
  latest_m_fc = avail_months_fc[0]
  m_start_fc, _ = _month_bounds(latest_m_fc, min_dt, latest_end_fc)

  if "_shp_fc_boot_seen" not in st.session_state:
    st.session_state["_shp_fc_boot_seen"] = True
    st.session_state["shp_fc_start"] = m_start_fc
    st.session_state["shp_fc_end"] = latest_end_fc

  disp_h_fc = st.session_state.get("shp_fc_horizon", 14)

  _html(f"""
    <div class="exec-banner">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Shopify Forecast & Comparison</div>
                <div class="exec-sub">July ({start_bound.strftime('%b %Y')}) to Latest ({max_dt.strftime('%d %b %Y')}) • Period Comparison, Seasonality, Risk, Forecast & Cohort</div>
            </div>
        </div>
        <div class="exec-pill">🔮 +{disp_h_fc}d Forecast</div>
    </div>
    """)

  c_f1, c_f2, c_f3, c_f4, c_f5, c_f6 = st.columns(
      [1.05, 0.95, 0.95, 0.9, 1.1, 0.85]
  )
  with c_f1:
    sel_m_fc = st.selectbox(
        "🗓️ Month / Range",
        options=["Latest Month (" + latest_m_fc + ")"]
        + avail_months_fc
        + ["July to Latest"],
        index=0,
        key="shp_fc_month_sel",
    )
  if st.session_state.get("_shp_fc_last_m") != sel_m_fc:
    st.session_state["_shp_fc_last_m"] = sel_m_fc
    if sel_m_fc == "July to Latest":
      st.session_state["shp_fc_start"] = start_bound
      st.session_state["shp_fc_end"] = latest_end_fc
    else:
      m_c = latest_m_fc if sel_m_fc.startswith("Latest Month") else sel_m_fc
      ms_c, me_c = _month_bounds(m_c, min_dt, max_dt)
      st.session_state["shp_fc_start"] = ms_c
      st.session_state["shp_fc_end"] = (
          max(me_c, latest_end_fc) if m_c == latest_m_fc else me_c
      )
    st.rerun()

  with c_f2:
    range_start = st.date_input(
        "📅 Start Date", min_value=min_dt, max_value=max_dt, key="shp_fc_start"
    )
  with c_f3:
    range_end = st.date_input(
        "📅 End Date", min_value=min_dt, max_value=max_dt, key="shp_fc_end"
    )
  with c_f4:
    horizon_days = st.selectbox(
        "🔮 Forecast Horizon",
        options=[7, 14, 30],
        index=1,
        format_func=lambda d: f"Next {d} Days",
        key="shp_fc_horizon",
    )
  with c_f5:
    compare_mode = st.selectbox(
        "⚖️ Comparison Baseline",
        options=["Previous Equal Window", "Previous Calendar Month"],
        index=0,
        key="shp_fc_cmp_mode",
    )
  with c_f6:
    conf_level = st.selectbox(
        "🛡️ Confidence Band",
        options=[0.80, 0.90],
        index=0,
        format_func=lambda c: f"{int(c*100)}% Band",
        key="shp_fc_conf",
    )

  if range_start > range_end:
    st.error("Analysis Start Date must be on or before Analysis End Date.")
    return

  cur_df = orders_clean[
      (orders_clean["_dt"].dt.date >= range_start)
      & (orders_clean["_dt"].dt.date <= range_end)
  ].copy()
  cur_uniq = (
      cur_df.drop_duplicates(subset=[oid_col]).copy()
      if not cur_df.empty
      else cur_df.copy()
  )

  span_days = max((range_end - range_start).days + 1, 1)
  if compare_mode == "Previous Equal Window":
    prev_end = range_start - datetime.timedelta(days=1)
    prev_start = prev_end - datetime.timedelta(days=span_days - 1)
  else:
    first_of_range = datetime.date(range_start.year, range_start.month, 1)
    prev_end = first_of_range - datetime.timedelta(days=1)
    prev_start = datetime.date(prev_end.year, prev_end.month, 1)

  prev_df = orders_clean[
      (orders_clean["_dt"].dt.date >= prev_start)
      & (orders_clean["_dt"].dt.date <= prev_end)
  ].copy()
  prev_uniq = (
      prev_df.drop_duplicates(subset=[oid_col]).copy()
      if not prev_df.empty
      else prev_df.copy()
  )

  cur_orders_cnt = int(cur_uniq[oid_col].nunique()) if not cur_uniq.empty else 0
  prev_orders_cnt = (
      int(prev_uniq[oid_col].nunique()) if not prev_uniq.empty else 0
  )

  cur_rev = (
      float(cur_uniq["Order_Total"].sum())
      if (not cur_uniq.empty and "Order_Total" in cur_uniq.columns)
      else 0.0
  )
  prev_rev = (
      float(prev_uniq["Order_Total"].sum())
      if (not prev_uniq.empty and "Order_Total" in prev_uniq.columns)
      else 0.0
  )

  cur_aov = cur_rev / cur_orders_cnt if cur_orders_cnt > 0 else 0.0
  prev_aov = prev_rev / prev_orders_cnt if prev_orders_cnt > 0 else 0.0

  cur_oids_set = (
      set(cur_uniq[oid_col].dropna().astype(str))
      if not cur_uniq.empty
      else set()
  )
  prev_oids_set = (
      set(prev_uniq[oid_col].dropna().astype(str))
      if not prev_uniq.empty
      else set()
  )

  cur_cod_cnt = (
      int(cur_uniq[cur_uniq["Payment_Category"] == "COD"][oid_col].nunique())
      if (not cur_uniq.empty and "Payment_Category" in cur_uniq.columns)
      else 0
  )
  prev_cod_cnt = (
      int(prev_uniq[prev_uniq["Payment_Category"] == "COD"][oid_col].nunique())
      if (not prev_uniq.empty and "Payment_Category" in prev_uniq.columns)
      else 0
  )
  cur_cod_share = (
      (cur_cod_cnt / cur_orders_cnt * 100.0) if cur_orders_cnt > 0 else 0.0
  )
  prev_cod_share = (
      (prev_cod_cnt / prev_orders_cnt * 100.0) if prev_orders_cnt > 0 else 0.0
  )

  disp_oid_col = (
      _find_col(df_disp, ["Base_Order_ID", "Order_ID"])
      if not df_disp.empty
      else None
  )
  cur_rto_cnt = (
      int(
          df_disp[
              df_disp[disp_oid_col].astype(str).isin(cur_oids_set)
              & df_disp["Is_RTO"].astype(bool)
          ][disp_oid_col].nunique()
      )
      if (not df_disp.empty and disp_oid_col and "Is_RTO" in df_disp.columns)
      else 0
  )
  prev_rto_cnt = (
      int(
          df_disp[
              df_disp[disp_oid_col].astype(str).isin(prev_oids_set)
              & df_disp["Is_RTO"].astype(bool)
          ][disp_oid_col].nunique()
      )
      if (not df_disp.empty and disp_oid_col and "Is_RTO" in df_disp.columns)
      else 0
  )
  cur_disp_cnt = (
      int(
          df_disp[df_disp[disp_oid_col].astype(str).isin(cur_oids_set)][
              disp_oid_col
          ].nunique()
      )
      if (not df_disp.empty and disp_oid_col)
      else 0
  )
  cur_rto_rate = (cur_rto_cnt / cur_disp_cnt * 100.0) if cur_disp_cnt > 0 else 0.0

  def _delta_pct(cur_v, prev_v):
    if prev_v > 0:
      return ((cur_v - prev_v) / prev_v) * 100.0
    return 0.0

  ord_chg_pct = _delta_pct(cur_orders_cnt, prev_orders_cnt)
  rev_chg_pct = _delta_pct(cur_rev, prev_rev)
  aov_chg_pct = _delta_pct(cur_aov, prev_aov)

  all_dates_idx = pd.date_range(start=range_start, end=range_end, freq="D")
  daily_cur = (
      cur_uniq.assign(_d=cur_uniq["_dt"].dt.normalize())
      .groupby("_d")
      .agg(Orders=(oid_col, "nunique"), Revenue=("Order_Total", "sum"))
      .reindex(all_dates_idx, fill_value=0.0)
  )
  daily_cur["Orders"] = daily_cur["Orders"].astype(float)
  daily_cur["Revenue"] = daily_cur["Revenue"].astype(float)

  fit_window = daily_cur.tail(min(60, len(daily_cur))).copy()
  dow_arr = fit_window.index.dayofweek
  z_score = 1.2816 if conf_level == 0.80 else 1.6449

  def _forecast_with_band(y_series: np.ndarray, days_ahead: int):
    fut_dates = pd.date_range(
        start=range_end + datetime.timedelta(days=1),
        periods=days_ahead,
        freq="D",
    )
    clean_y = y_series.copy()
    if len(clean_y) > 7 and clean_y[-1] == 0:
      clean_y = clean_y[:-1]

    if len(clean_y) >= 3 and np.std(clean_y) > 0:
      recent_7 = clean_y[-min(7, len(clean_y)) :]
      recent_14 = clean_y[-min(14, len(clean_y)) :]
      baseline_level = float(np.mean(recent_7))

      x_rec = np.arange(len(recent_14), dtype=float)
      raw_slope, _ = np.polyfit(x_rec, recent_14, 1)
      max_daily_step = baseline_level * 0.025
      damped_slope = float(
          np.clip(raw_slope * 0.45, -max_daily_step, max_daily_step)
      )

      dow_use = dow_arr[-len(clean_y) :]
      overall_mean = max(float(np.mean(clean_y)), 1e-6)
      dow_factors = {}
      for dow_i in range(7):
        vals_d = clean_y[dow_use == dow_i]
        raw_f = (
            float(np.mean(vals_d)) / overall_mean if len(vals_d) > 0 else 1.0
        )
        dow_factors[dow_i] = float(np.clip(raw_f, 0.75, 1.35))
      avg_f = np.mean(list(dow_factors.values())) or 1.0
      dow_factors = {k: v / avg_f for k, v in dow_factors.items()}

      preds = []
      for step_i, dt in enumerate(fut_dates, start=1):
        effective_steps = sum(0.92**k for k in range(step_i))
        level_t = max(
            baseline_level * 0.55, baseline_level + damped_slope * effective_steps
        )
        preds.append(level_t * dow_factors[int(dt.dayofweek)])
      preds = np.array(preds, dtype=float)

      sigma = (
          float(np.std(recent_14, ddof=1))
          if len(recent_14) > 1
          else baseline_level * 0.15
      )
      sigma = min(sigma, baseline_level * 0.35)
      step_scale = np.sqrt(
          1.0
          + np.arange(1, days_ahead + 1, dtype=float)
          / max(len(recent_14), 1)
      )
      margin = z_score * sigma * step_scale
      lower = np.maximum(preds * 0.35, preds - margin)
      upper = preds + margin
      return fut_dates, preds, lower, upper, damped_slope

    avg_val = max(0.0, float(np.mean(clean_y))) if len(clean_y) > 0 else 0.0
    preds = np.full(days_ahead, avg_val, dtype=float)
    return fut_dates, preds, preds * 0.75, preds * 1.25, 0.0

  fut_dates, fc_orders, ord_low, ord_high, ord_slope = _forecast_with_band(
      fit_window["Orders"].to_numpy(dtype=float), horizon_days
  )
  _, fc_rev, rev_low, rev_high, rev_slope = _forecast_with_band(
      fit_window["Revenue"].to_numpy(dtype=float), horizon_days
  )

  pred_orders_total = float(np.sum(fc_orders))
  pred_rev_total = float(np.sum(fc_rev))
  pred_aov = (
      pred_rev_total / pred_orders_total if pred_orders_total > 0 else cur_aov
  )

  k1, k2, k3, k4 = st.columns(4)
  with k1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Selected Period Orders</div>
                <div class="kpi-val">{cur_orders_cnt:,}</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">Prev: {prev_orders_cnt:,} ({ord_chg_pct:+.1f}%)</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">📦</div>
        </div>
        """)
  with k2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Selected Period Revenue</div>
                <div class="kpi-val">₹{cur_rev:,.0f}</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">Prev: ₹{prev_rev:,.0f} ({rev_chg_pct:+.1f}%)</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">💰</div>
        </div>
        """)
  with k3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Forecast Orders ({horizon_days}d)</div>
                <div class="kpi-val">{pred_orders_total:,.0f}</div>
                <span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">Range: {np.sum(ord_low):,.0f} – {np.sum(ord_high):,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#F5F3FF;">🔮</div>
        </div>
        """)
    
  with k4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Forecast Revenue ({horizon_days}d)</div>
                <div class="kpi-val">₹{pred_rev_total:,.0f}</div>
                <span class="kpi-tag" style="background:#FDF2F8; color:#BE185D;">Est. AOV: ₹{pred_aov:,.0f} ({aov_chg_pct:+.1f}%)</span>
            </div>
            <div class="kpi-ico" style="background:#FDF2F8;">📈</div>
        </div>
        """)

  st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

  trend_dir = (
      "Upward" if rev_slope > 0 else ("Downward" if rev_slope < 0 else "Flat")
  )
  best_dow_idx = (
      int(np.argmax(fc_rev[: min(7, len(fc_rev))])) if len(fc_rev) > 0 else 0
  )
  best_fc_day = (
      fut_dates[best_dow_idx].strftime("%a (%d %b)")
      if len(fut_dates) > 0
      else "N/A"
  )
  best_fc_val = float(fc_rev[best_dow_idx]) if len(fc_rev) > 0 else 0.0
  expected_rto_in_fc = pred_orders_total * (cur_rto_rate / 100.0)

  _html(f"""
    <div class="viz-card">
        <div class="card-title">💡 Executive Forecast & Comparison Insights</div>
        <div style="font-size:13px; color:#1E293B; line-height:1.65;">
• <b>Period Comparison ({range_start.strftime('%d %b')}–{range_end.strftime('%d %b')} vs {prev_start.strftime('%d %b')}–{prev_end.strftime('%d %b')}):</b>
              Revenue changed by <b>{rev_chg_pct:+.1f}%</b> and orders changed by <b>{ord_chg_pct:+.1f}%</b>, while AOV shifted from <b>₹{prev_aov:,.0f}</b> to <b>₹{cur_aov:,.0f}</b>.<br>
• <b>Trend & Peak Window:</b> Recent 14-day revenue trajectory is <b>{trend_dir}</b> (<b>₹{rev_slope:+,.0f}/day</b> damped slope). Highest projected day in the forecast window is <b>{best_fc_day}</b> at <b>₹{best_fc_val:,.0f}</b>.<br>
• <b>COD & Return Watchout:</b> Current COD share is <b>{cur_cod_share:.1f}%</b> (Prev: <b>{prev_cod_share:.1f}%</b>) and historical RTO rate is <b>{cur_rto_rate:.1f}%</b> (Prev RTO orders: <b>{prev_rto_cnt:,}</b>), implying ~<b>{expected_rto_in_fc:.0f}</b> potential RTO orders across the next {horizon_days} days.
        </div>
    </div>
    """)

  _html(
      '<div class="card-box"><div class="card-title">📈 Daily Shopify'
      " Revenue — Actual, 7D Moving Avg & Forecast Band</div>"
  )
  roll_rev_7d = daily_cur["Revenue"].rolling(7, min_periods=1).mean()
  fig_fc_rev = go.Figure()
  fig_fc_rev.add_trace(
      go.Bar(
          x=daily_cur.index.strftime("%d %b"),
          y=daily_cur["Revenue"],
          name="Actual Revenue (₹)",
          marker=dict(color="#6366F1", cornerradius=5),
          opacity=0.84,
      )
  )
  fig_fc_rev.add_trace(
      go.Scatter(
          x=daily_cur.index.strftime("%d %b"),
          y=roll_rev_7d,
          name="7-Day Rolling Avg (₹)",
          mode="lines",
          line=dict(color="#0F172A", width=2.4, shape="spline"),
      )
  )
  fig_fc_rev.add_trace(
      go.Scatter(
          x=fut_dates.strftime("%d %b"),
          y=rev_high,
          name=f"Upper Band ({int(conf_level*100)}%)",
          mode="lines",
          line=dict(width=0),
          showlegend=False,
      )
  )
  fig_fc_rev.add_trace(
      go.Scatter(
          x=fut_dates.strftime("%d %b"),
          y=rev_low,
          name=f"{int(conf_level*100)}% Confidence Band",
          mode="lines",
          line=dict(width=0),
          fill="tonexty",
          fillcolor="rgba(236, 72, 153, 0.16)",
      )
  )
  fig_fc_rev.add_trace(
      go.Scatter(
          x=fut_dates.strftime("%d %b"),
          y=fc_rev,
          name=f"Forecast Revenue ({horizon_days}d)",
          mode="lines+markers",
          line=dict(color="#EC4899", width=3, dash="dash"),
          marker=dict(
              size=7.5, color="#FFFFFF", line=dict(color="#EC4899", width=2.2)
          ),
      )
  )
  _style_fig(
      fig_fc_rev,
      height=385,
      margins=dict(l=15, r=15, t=30, b=50),
      hovermode="x unified",
  )
  fig_fc_rev.update_xaxes(tickangle=-45, nticks=20)
  st.plotly_chart(fig_fc_rev, use_container_width=True)
  _html("</div>")

  ch_l, ch_r = st.columns([1.35, 1.0])
  with ch_l:
    _html(
        '<div class="card-box"><div class="card-title">📦 Daily Orders —'
        " Actual, 7D Avg & Forecast Band</div>"
    )
    roll_ord_7d = daily_cur["Orders"].rolling(7, min_periods=1).mean()
    fig_fc_ord = go.Figure()
    fig_fc_ord.add_trace(
        go.Bar(
            x=daily_cur.index.strftime("%d %b"),
            y=daily_cur["Orders"],
            name="Actual Orders",
            marker=dict(color="#0EA5E9", cornerradius=5),
            opacity=0.84,
        )
    )
    fig_fc_ord.add_trace(
        go.Scatter(
            x=daily_cur.index.strftime("%d %b"),
            y=roll_ord_7d,
            name="7D Avg Orders",
            mode="lines",
            line=dict(color="#0F172A", width=2.4, shape="spline"),
        )
    )
    fig_fc_ord.add_trace(
        go.Scatter(
            x=fut_dates.strftime("%d %b"),
            y=ord_high,
            name="Upper Orders",
            mode="lines",
            line=dict(width=0),
            showlegend=False,
        )
    )
    fig_fc_ord.add_trace(
        go.Scatter(
            x=fut_dates.strftime("%d %b"),
            y=ord_low,
            name=f"{int(conf_level*100)}% Order Band",
            mode="lines",
            line=dict(width=0),
            fill="tonexty",
            fillcolor="rgba(16, 185, 129, 0.16)",
        )
    )
    fig_fc_ord.add_trace(
        go.Scatter(
            x=fut_dates.strftime("%d %b"),
            y=fc_orders,
            name=f"Forecast Orders ({horizon_days}d)",
            mode="lines+markers",
            line=dict(color="#10B981", width=3, dash="dash"),
            marker=dict(
                size=7.5, color="#FFFFFF", line=dict(color="#10B981", width=2.2)
            ),
        )
    )
    _style_fig(
        fig_fc_ord,
        height=350,
        margins=dict(l=15, r=15, t=30, b=50),
        hovermode="x unified",
    )
    fig_fc_ord.update_xaxes(tickangle=-45, nticks=18)
    st.plotly_chart(fig_fc_ord, use_container_width=True)
    _html("</div>")

  with ch_r:
    _html(
        '<div class="card-box"><div class="card-title">📅 Avg Revenue by'
        " Day of Week</div>"
    )
    dow_order = [
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
        "Sunday",
    ]
    dow_agg = (
        cur_uniq.assign(_dow=cur_uniq["_dt"].dt.day_name())
        .groupby("_dow")
        .agg(Avg_Rev=("Order_Total", "sum"), Orders=(oid_col, "nunique"))
        .reindex(dow_order)
        .fillna(0.0)
    )
    dow_counts = (
        pd.Series(all_dates_idx.day_name())
        .value_counts()
        .reindex(dow_order)
        .fillna(1)
    )
    dow_agg["Daily_Avg_Rev"] = (dow_agg["Avg_Rev"] / dow_counts.values).round(0)

    dow_colors = [
        "#818CF8",
        "#6366F1",
        "#4F46E5",
        "#7C3AED",
        "#8B5CF6",
        "#A855F7",
        "#EC4899",
    ]
    fig_dow = go.Figure(
        go.Bar(
            x=[d[:3] for d in dow_order],
            y=dow_agg["Daily_Avg_Rev"],
            marker=dict(color=dow_colors, cornerradius=7),
            text=[
                f"₹{v/1000:.1f}k" if v >= 1000 else f"₹{v:.0f}"
                for v in dow_agg["Daily_Avg_Rev"]
            ],
            textposition="outside",
            cliponaxis=False,
        )
    )
    _style_fig(
        fig_dow,
        height=350,
        margins=dict(l=10, r=10, t=30, b=35),
        showlegend=False,
    )
    fig_dow.update_yaxes(
        range=[0, max(float(dow_agg["Daily_Avg_Rev"].max()) * 1.25, 100.0)]
    )
    st.plotly_chart(fig_dow, use_container_width=True)
    _html("</div>")

  _html(
      '<div class="card-box"><div class="card-title">🗓️ Monthly Shopify'
      " Performance (July to Latest Month)</div>"
  )
  jul_uniq = jul_df.drop_duplicates(subset=[oid_col]).copy()
  jul_uniq["Year_Month"] = jul_uniq["_dt"].dt.to_period("M").astype(str)
  m_tbl = (
      jul_uniq.groupby("Year_Month")
      .agg(
          Unique_Orders=(oid_col, "nunique"),
          Gross_Revenue_INR=("Order_Total", "sum"),
      )
      .reset_index()
      .sort_values("Year_Month")
  )
  m_tbl["AOV_INR"] = np.where(
      m_tbl["Unique_Orders"] > 0,
      (m_tbl["Gross_Revenue_INR"] / m_tbl["Unique_Orders"]).round(0),
      0,
  )
  m_tbl["MoM_Revenue_Change_%"] = (
      m_tbl["Gross_Revenue_INR"].pct_change().fillna(0.0).mul(100).round(1)
  )
  m_tbl["Gross_Revenue_INR"] = m_tbl["Gross_Revenue_INR"].round(2)
  _safe_dataframe(m_tbl, use_container_width=True, height=220, hide_index=True)
  _html("</div>")

  st.markdown(f"#### 🔮 Future Forecast Schedule ({horizon_days} Days)")
  fc_schedule = pd.DataFrame({
      "Forecast_Date": fut_dates.strftime("%Y-%m-%d"),
      "Day_of_Week": fut_dates.day_name(),
      "Predicted_Orders": np.round(fc_orders, 1),
      "Orders_Lower": np.round(ord_low, 1),
      "Orders_Upper": np.round(ord_high, 1),
      "Predicted_Revenue_INR": np.round(fc_rev, 2),
      "Revenue_Lower_INR": np.round(rev_low, 2),
      "Revenue_Upper_INR": np.round(rev_high, 2),
  })
  _safe_dataframe(
      fc_schedule, use_container_width=True, height=260, hide_index=True
  )
  st.download_button(
      "⬇️ Download Shopify Forecast CSV",
      fc_schedule.to_csv(index=False).encode("utf-8"),
      f"shopify_forecast_{range_start}_{range_end}_{horizon_days}d.csv",
      "text/csv",
      key="dl_shp_forecast_csv",
  )

  _render_customer_cohort_matrix(orders_clean, max_months=8)


# ==============================================================================
# 8. PAGE 3: MYNTRA ORDER_FLOW COHORT, KPIs & RECONCILIATION
# ==============================================================================
def render_myntra_page():
    if myntra_src is None:
        st.warning(f"File `{MYNTRA_CONSOLIDATED_NAME}` was not found in the connected source or upload panel.")
        return

    df_all, audit_info = load_myntra_data(myntra_src)
    if df_all.empty or df_all["order_date_dt"].dropna().empty:
        st.error(f"`{MYNTRA_MAIN_SHEET_NAME}` sheet has no valid `order_date` values.")
        return
    valid_dates = df_all["order_date_dt"].dropna()
    min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
    avail_months = sorted(valid_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True)
    latest_m = avail_months[0]

    src_id = f"{audit_info.get('full_path')}_{len(df_all)}_{max_d}"
    if st.session_state.get("_active_src_id") != src_id:
        st.session_state["_active_src_id"] = src_id
        st.session_state["myn_start"] = min_d
        st.session_state["myn_end"] = max_d
        st.session_state["_last_m"] = "All Available Dates"

    _html(f"""
    <div class="exec-banner myntra">
        <div>
            <div class="exec-title">ARTH LIFE Kids Fashion — Myntra Order_Flow Hub</div>
            <div class="exec-sub">File: <b>{audit_info.get('file_name')}</b> • Sheet: <b>{audit_info.get('sheet_used')}</b> • Logic: <b>order_item_status + return_type</b> • Cohort: <b>order_date</b></div>
        </div>
        <div class="exec-pill">📅 {_fmt_date(st.session_state['myn_start'])} — {_fmt_date(st.session_state['myn_end'])}</div>
    </div>
    """)

    f1, f2, f3, f4, f5 = st.columns([1.15, 0.9, 0.9, 1.15, 1.15])
    with f1:
        sel_m = st.selectbox("🗓️ Month-wise Filter", ["All Available Dates", f"Latest Month ({latest_m})"] + avail_months, index=0)

    if st.session_state.get("_last_m") != sel_m:
        st.session_state["_last_m"] = sel_m
        if sel_m == "All Available Dates":
            st.session_state["myn_start"], st.session_state["myn_end"] = min_d, max_d
        else:
            chosen = latest_m if sel_m.startswith("Latest Month") else sel_m
            st.session_state["myn_start"], st.session_state["myn_end"] = _month_bounds(chosen, min_d, max_d)
        st.rerun()

    with f2:
        start_date = st.date_input("📅 Start Date", min_value=min_d, max_value=max_d, key="myn_start")
    with f3:
        end_date = st.date_input("📅 End Date", min_value=min_d, max_value=max_d, key="myn_end")

    status_opts = sorted(df_all["Final_Status"].unique().tolist())
    pm_opts = sorted(df_all["Payment_Mode"].unique().tolist())
    with f4:
        sel_statuses = st.multiselect("🔀 Final Status (2-Col Logic)", status_opts, default=status_opts)
    with f5:
        sel_pms = st.multiselect("💳 Payment Mode", pm_opts, default=pm_opts)

    if not sel_statuses:
        sel_statuses = status_opts
    if not sel_pms:
        sel_pms = pm_opts
    if start_date > end_date:
        st.error("Start Date must be on or before End Date.")
        return

    p_df = df_all[
        (df_all["order_date_dt"].dt.date >= start_date)
        & (df_all["order_date_dt"].dt.date <= end_date)
        & (df_all["Final_Status"].isin(sel_statuses))
        & (df_all["Payment_Mode"].isin(sel_pms))
    ].copy()

    span_days = max((end_date - start_date).days + 1, 1)
    prev_end = start_date - datetime.timedelta(days=1)
    prev_start = prev_end - datetime.timedelta(days=span_days - 1)
    prev_df = df_all[
        (df_all["order_date_dt"].dt.date >= prev_start)
        & (df_all["order_date_dt"].dt.date <= prev_end)
        & (df_all["Final_Status"].isin(sel_statuses))
        & (df_all["Payment_Mode"].isin(sel_pms))
    ].copy()

    if p_df.empty:
        st.info("Selected filters madhe kontyahi Myntra orders nahit.")
        return

    def _calc_metrics(sub: pd.DataFrame):
        if sub.empty:
            return dict(units=0, orders=0, gross=0.0, net_deliv=0.0, deliv_comm=0.0, deliv=0, rto=0, cr=0, exch=0, in_tr=0, rto_val=0.0, cr_val=0.0)
        fs = sub["Final_Status"]
        deliv_m, rto_m, cr_m, exch_m, int_m = (fs == "Delivered"), (fs == "RTO"), (fs == "Customer Return"), (fs == "Exchange"), (fs == "In Transit")
        return dict(
            units=len(sub), orders=int(sub["Unique_Order_Key"].nunique()),
            gross=float(sub["seller_paid_amount"].sum()),
            net_deliv=float(sub.loc[deliv_m, "seller_paid_amount"].sum()),
            deliv_comm=float(sub.loc[deliv_m, "commission_total_amount"].sum()),
            deliv=int(deliv_m.sum()), rto=int(rto_m.sum()), cr=int(cr_m.sum()), exch=int(exch_m.sum()), in_tr=int(int_m.sum()),
            rto_val=float(sub.loc[rto_m, "seller_paid_amount"].sum()),
            cr_val=float(sub.loc[cr_m, "seller_paid_amount"].sum()),
        )

    cm, pm = _calc_metrics(p_df), _calc_metrics(prev_df)
    rto_pct = (cm["rto"] / cm["units"] * 100.0) if cm["units"] > 0 else 0.0
    cr_pct = (cm["cr"] / (cm["deliv"] + cm["cr"]) * 100.0) if (cm["deliv"] + cm["cr"]) > 0 else 0.0
    net_share_pct = (cm["net_deliv"] / cm["gross"] * 100.0) if cm["gross"] > 0 else 0.0
    est_payout = max(cm["net_deliv"] - cm["deliv_comm"], 0.0)
    aov = cm["gross"] / cm["orders"] if cm["orders"] > 0 else 0.0
    asp = cm["gross"] / cm["units"] if cm["units"] > 0 else 0.0

    k1, k2, k3, k4, k5 = st.columns(5)
    with k1: _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Units / Orders</div><div class="kpi-val">{cm["units"]:,} Units</div><span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{cm["orders"]:,} Orders · {_fmt_period_delta(cm["units"], pm["units"])}</span></div><div class="kpi-ico" style="background:#EEF2FF;">🛍️</div></div>')
    with k2: _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Gross Seller Payable</div><div class="kpi-val">₹{cm["gross"]:,.0f}</div><span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">AOV ₹{aov:,.0f} · ASP ₹{asp:,.0f}</span></div><div class="kpi-ico" style="background:#F5F3FF;">💰</div></div>')
    with k3: _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Net Delivered Revenue</div><div class="kpi-val">₹{cm["net_deliv"]:,.0f}</div><span class="kpi-tag" style="background:#ECFDF5; color:#059669;">{net_share_pct:.1f}% Retained · Payout ₹{est_payout:,.0f}</span></div><div class="kpi-ico" style="background:#ECFDF5;">📈</div></div>')
    with k4: _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Cohort RTO Rate</div><div class="kpi-val">{rto_pct:.1f}%</div><span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">{cm["rto"]:,} Units · ₹{cm["rto_val"]:,.0f}</span></div><div class="kpi-ico" style="background:#FEF2F2;">↩️</div></div>')
    with k5: _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Cohort Cust. Return %</div><div class="kpi-val">{cr_pct:.1f}%</div><span class="kpi-tag" style="background:#FFFBEB; color:#D97706;">{cm["cr"]:,} Units · ₹{cm["cr_val"]:,.0f}</span></div><div class="kpi-ico" style="background:#FFFBEB;">📥</div></div>')

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    s1, s2, s3, s4 = st.columns(4)
    with s1: _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">Delivered Units</div><div class="sub-kpi-val">{cm["deliv"]:,} ({cm["deliv"]/max(cm["units"],1)*100:.1f}%)</div></div><div class="sub-kpi-ico" style="background:#ECFDF5;">🚚</div></div>')
    with s2: _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">In-Transit / Exchange</div><div class="sub-kpi-val">{cm["in_tr"]:,} / {cm["exch"]:,}</div></div><div class="sub-kpi-ico" style="background:#ECFEFF;">📦</div></div>')
    with s3: _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">Delivered Commission</div><div class="sub-kpi-val">₹{cm["deliv_comm"]:,.0f}</div></div><div class="sub-kpi-ico" style="background:#F3E8FF;">🏷️</div></div>')
    with s4: _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">RTO + Cust. Return Leakage</div><div class="sub-kpi-val">₹{(cm["rto_val"] + cm["cr_val"]):,.0f}</div></div><div class="sub-kpi-ico" style="background:#FEF2F2;">💸</div></div>')

    monthly = p_df.groupby(["Year_Month", "Month_Label"], as_index=False).agg(
        Units=("Unit_Key", "count"),
        Orders=("Unique_Order_Key", "nunique"),
        Gross=("seller_paid_amount", "sum"),
        Net=("seller_paid_amount", lambda s: s[p_df.loc[s.index, "Final_Status"] == "Delivered"].sum()),
        Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
        RTO=("Final_Status", lambda s: (s == "RTO").sum()),
        RTO_Amt=("seller_paid_amount", lambda s: s[p_df.loc[s.index, "Final_Status"] == "RTO"].sum()),
        Cust_Return=("Final_Status", lambda s: (s == "Customer Return").sum()),
        CR_Amt=("seller_paid_amount", lambda s: s[p_df.loc[s.index, "Final_Status"] == "Customer Return"].sum()),
        Exchange=("Final_Status", lambda s: (s == "Exchange").sum()),
        In_Transit=("Final_Status", lambda s: (s == "In Transit").sum()),
    ).sort_values("Year_Month").reset_index(drop=True)
    monthly["RTO_%"] = np.where(monthly["Units"] > 0, (monthly["RTO"] / monthly["Units"] * 100.0).round(1), 0.0)
    monthly["CR_%"] = np.where((monthly["Delivered"] + monthly["Cust_Return"]) > 0, (monthly["Cust_Return"] / (monthly["Delivered"] + monthly["Cust_Return"]) * 100.0).round(1), 0.0)

    two_col_summary = (
        p_df.groupby(["order_item_status_clean", "return_type_clean", "Final_Status"], as_index=False)
        .agg(
            Units=("Unit_Key", "count"),
            Unique_Orders=("Unique_Order_Key", "nunique"),
            Gross_Seller_Paid=("seller_paid_amount", "sum"),
        )
        .sort_values("Units", ascending=False)
        .reset_index(drop=True)
    )
    two_col_summary["Gross_Seller_Paid"] = two_col_summary["Gross_Seller_Paid"].round(2)

    tab1, tab2, tab3, tab4 = st.tabs([
        "📈 Cohort Trends & 2-Col Status",
        "🗺️ States & RTO/Return Control",
        "👗 Categories & Top SKUs",
        "📋 Orders, Reconciliation & Excel",
    ])

    with tab1:
        c1, c2 = st.columns([1.15, 1.0])
        with c1:
            _html('<div class="card-box"><div class="card-title">💰 Monthly Gross vs. Net Delivered Revenue (order_date Cohort)</div>')
            fig_mgn = go.Figure()
            fig_mgn.add_trace(go.Bar(x=monthly["Month_Label"], y=monthly["Gross"], name="Gross (₹)", marker=dict(color="#2563EB", cornerradius=6), text=[f"₹{v/1000:.1f}K" for v in monthly["Gross"]], textposition="outside", cliponaxis=False))
            fig_mgn.add_trace(go.Bar(x=monthly["Month_Label"], y=monthly["Net"], name="Net Delivered (₹)", marker=dict(color="#10B981", cornerradius=6), text=[f"₹{v/1000:.1f}K" for v in monthly["Net"]], textposition="outside", cliponaxis=False))
            _style_fig(fig_mgn, height=360, hovermode="x unified")
            fig_mgn.update_layout(barmode="group", bargap=0.25)
            fig_mgn.update_yaxes(range=[0, max(float(monthly["Gross"].max()) * 1.26, 1000.0)])
            st.plotly_chart(fig_mgn, width="stretch")
            _html("</div>")

        with c2:
            _html('<div class="card-box"><div class="card-title">📉 Cohort Monthly RTO % vs. Customer Return %</div>')
            fig_tr = go.Figure()
            fig_tr.add_trace(go.Scatter(x=monthly["Month_Label"], y=monthly["CR_%"], name="Customer Return %", mode="lines+markers+text", fill="tozeroy", fillcolor="rgba(245,158,11,0.08)", line=dict(color="#F59E0B", width=3, shape="spline"), text=[f"{v:.1f}%" for v in monthly["CR_%"]], textposition="top center"))
            fig_tr.add_trace(go.Scatter(x=monthly["Month_Label"], y=monthly["RTO_%"], name="RTO %", mode="lines+markers+text", fill="tozeroy", fillcolor="rgba(239,68,68,0.08)", line=dict(color="#EF4444", width=3, shape="spline"), text=[f"{v:.1f}%" for v in monthly["RTO_%"]], textposition="bottom center"))
            _style_fig(fig_tr, height=360, hovermode="x unified")
            fig_tr.update_yaxes(range=[0, max(float(max(monthly["CR_%"].max(), monthly["RTO_%"].max())) * 1.32, 45.0)], ticksuffix="%")
            st.plotly_chart(fig_tr, width="stretch")
            _html("</div>")

        f_l, f_r = st.columns([1.1, 1.2])
        with f_l:
            _html('<div class="card-box"><div class="card-title">🔍 Two-Column Status Breakdown (order_item_status + return_type)</div>')
            _safe_dataframe(two_col_summary, height=340)
            _html("</div>")

        with f_r:
            _html('<div class="card-box"><div class="card-title">📋 Monthly Cohort Reconciliation Table</div>')
            m_view = monthly[["Month_Label", "Units", "Orders", "Gross", "Net", "Delivered", "RTO", "RTO_Amt", "RTO_%", "Cust_Return", "CR_Amt", "CR_%"]].copy()
            for col in ["Gross", "Net", "RTO_Amt", "CR_Amt"]:
                m_view[col] = m_view[col].round(0)
            _safe_dataframe(m_view, height=340)
            _html("</div>")

    with tab2:
        st_l, st_r = st.columns([1.3, 1.0])
        with st_l:
            _html('<div class="card-box"><div class="card-title">🗺️ Top 10 States by Units (Red = High RTO ≥ 30%)</div>')
            state_df = p_df.groupby("State_Full", as_index=False).agg(
                Units=("Unit_Key", "count"),
                Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
                RTO=("Final_Status", lambda s: (s == "RTO").sum()),
                Cust_Return=("Final_Status", lambda s: (s == "Customer Return").sum()),
                Total_Return=("Final_Status", lambda s: s.isin(["RTO", "Customer Return"]).sum()),
                Net_INR=("seller_paid_amount", lambda s: s[p_df.loc[s.index, "Final_Status"] == "Delivered"].sum()),
            ).sort_values("Units", ascending=False).head(10).sort_values("Units", ascending=True).reset_index(drop=True)
            state_df["RTO_%"] = np.where(state_df["Units"] > 0, (state_df["RTO"] / state_df["Units"] * 100.0).round(1), 0.0)
            state_df["Return_%"] = np.where(state_df["Units"] > 0, (state_df["Total_Return"] / state_df["Units"] * 100.0).round(1), 0.0)
            fig_st = go.Figure(go.Bar(
                y=state_df["State_Full"], x=state_df["Units"], orientation="h",
                customdata=state_df[["RTO", "Cust_Return", "Total_Return", "Return_%"]].to_numpy(),
                marker=dict(color=["#EF4444" if r >= 30.0 else "#2563EB" for r in state_df["RTO_%"]], cornerradius=6),
                text=[f"{int(u)} Units | {int(t)} Returns ({pct:.1f}%)" for u, t, pct in zip(state_df["Units"], state_df["Total_Return"], state_df["Return_%"])],
                textposition="outside", cliponaxis=False,
                hovertemplate="<b>%{y}</b><br>Units: %{x:,.0f}<br>RTO: %{customdata[0]:,.0f}<br>Customer Return: %{customdata[1]:,.0f}<br>Total Returns: %{customdata[2]:,.0f} (%{customdata[3]:.1f}%)<extra></extra>",
            ))
            _style_fig(fig_st, height=380, margins=dict(l=10, r=115, t=20, b=20), showlegend=False)
            fig_st.update_xaxes(range=[0, max(float(state_df["Units"].max()) * 1.42, 5.0)])
            st.plotly_chart(fig_st, width="stretch")
            _html("</div>")

        with st_r:
            _html('<div class="card-box"><div class="card-title">📋 State-Wise Risk & Net Revenue</div>')
            st_show = state_df.sort_values("Units", ascending=False)[["State_Full", "Units", "Delivered", "RTO", "RTO_%", "Cust_Return", "Net_INR"]].copy()
            st_show["Net_INR"] = st_show["Net_INR"].round(0)
            _safe_dataframe(st_show, height=370)
            _html("</div>")

        _html('<div class="sec-header-ctrl"><div class="sec-title">🎯 High-Return SKUs & Production Action Plan</div><div class="sec-sub">SKUs sorted by total RTO + Return issues</div></div>')
        m_ctrl = p_df.copy()
        m_ctrl["_is_rto"] = m_ctrl["Final_Status"] == "RTO"
        m_ctrl["_is_ret"] = m_ctrl["Final_Status"].isin(["Customer Return", "Exchange"])
        m_ctrl["_is_issue"] = m_ctrl["_is_rto"] | m_ctrl["_is_ret"]
        sku_ctrl = m_ctrl.groupby("SKU_Clean", as_index=False).agg(
            Total_Units=("Unit_Key", "count"), RTO_Units=("_is_rto", "sum"),
            Return_Units=("_is_ret", "sum"), Total_Issues=("_is_issue", "sum"),
        )
        sku_ctrl["RTO_%"] = (sku_ctrl["RTO_Units"] / sku_ctrl["Total_Units"] * 100).round(1)
        sku_ctrl["Return_%"] = (sku_ctrl["Return_Units"] / sku_ctrl["Total_Units"] * 100).round(1)
        high_return = (sku_ctrl["Return_%"] >= 20.0) & (sku_ctrl["Return_Units"] >= 2)
        high_rto = (sku_ctrl["RTO_%"] >= 25.0) & (sku_ctrl["RTO_Units"] >= 2)
        both_risks = high_return & high_rto
        sku_ctrl["Priority"] = np.select(
            [both_risks, high_return | high_rto],
            ["P1 - Critical", "P2 - Review"],
            default="P3 - Monitor",
        )
        sku_ctrl["Action"] = np.select(
            [both_risks, high_return, high_rto],
            [
                "Review fit/quality and COD/listing together",
                "Review size chart, fit, and product quality",
                "Check COD, listing accuracy, and delivery issues",
            ],
            default="Monitor next month; no immediate action",
        )
        sku_ctrl["_Priority_Order"] = sku_ctrl["Priority"].map({
            "P1 - Critical": 1, "P2 - Review": 2, "P3 - Monitor": 3,
        })
        sku_ctrl = sku_ctrl.sort_values(
            ["_Priority_Order", "Total_Issues", "Return_%", "RTO_%"],
            ascending=[True, False, False, False],
        ).drop(columns="_Priority_Order")
        _safe_dataframe(sku_ctrl, height=280)

    with tab3:
        cat_l, cat_r = st.columns([1.2, 1.0])
        with cat_l:
            _html('<div class="card-box"><div class="card-title">👗 Category-wise Units: Delivered vs. RTO vs. Return</div>')
            cat_df = p_df.groupby("Article_Clean", as_index=False).agg(
                Units=("Unit_Key", "count"),
                Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
                RTO=("Final_Status", lambda s: (s == "RTO").sum()),
                Cust_Return=("Final_Status", lambda s: (s == "Customer Return").sum()),
                Total_Return=("Final_Status", lambda s: s.isin(["RTO", "Customer Return"]).sum()),
            ).sort_values("Units", ascending=False)
            fig_cat = go.Figure()
            fig_cat.add_trace(go.Bar(x=cat_df["Article_Clean"], y=cat_df["Delivered"], name="Delivered", marker=dict(color="#10B981", cornerradius=6), text=cat_df["Delivered"], textposition="outside", cliponaxis=False))
            fig_cat.add_trace(go.Bar(x=cat_df["Article_Clean"], y=cat_df["RTO"], name="RTO", marker=dict(color="#EF4444", cornerradius=6), text=cat_df["RTO"], textposition="outside", cliponaxis=False))
            fig_cat.add_trace(go.Bar(x=cat_df["Article_Clean"], y=cat_df["Cust_Return"], name="Customer Return", marker=dict(color="#F59E0B", cornerradius=6), text=cat_df["Cust_Return"], textposition="outside", cliponaxis=False))
            _style_fig(fig_cat, height=360, hovermode="x unified")
            fig_cat.update_layout(barmode="group", bargap=0.22)
            fig_cat.update_yaxes(range=[0, max(float(cat_df["Delivered"].max()) * 1.28, 5.0)])
            st.plotly_chart(fig_cat, width="stretch")
            _html("</div>")

        with cat_r:
            _html('<div class="card-box"><div class="card-title">🏆 Top 10 SKUs by Units & Net Revenue</div>')
            sku_tbl = p_df.groupby(["SKU_Clean", "Article_Clean"], as_index=False).agg(
                Units=("Unit_Key", "count"),
                Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
                RTO=("Final_Status", lambda s: (s == "RTO").sum()),
                Cust_Return=("Final_Status", lambda s: (s == "Customer Return").sum()),
                Total_Return=("Final_Status", lambda s: s.isin(["RTO", "Customer Return"]).sum()),
                Net_INR=("seller_paid_amount", lambda s: s[p_df.loc[s.index, "Final_Status"] == "Delivered"].sum()),
            ).sort_values("Units", ascending=False).head(10)
            sku_tbl["Net_INR"] = sku_tbl["Net_INR"].round(0)
            _safe_dataframe(sku_tbl, height=350)
            _html("</div>")

    with tab4:
        disp_gap = audit_info.get("disp_gap", 0.0)
        rto_gap = audit_info.get("rto_gap", 0.0)
        disp_miss_str = ", ".join(audit_info.get("disp_missing_codes", [])) or "None"
        rto_miss_str = ", ".join(audit_info.get("rto_missing_codes", [])) or "None"

        _html(f"""
        <div class="viz-card">
            <div class="card-title">🔄 Sheet Reconciliation Math (Order_Flow vs. Dispatch & RTO)</div>
            <div style="font-size:13px; color:#1E293B; line-height:1.7;">
• <b>Dispatch Gap:</b> Order_Flow Gross (₹{audit_info.get('of_gross_all', 0):,.0f}, {audit_info.get('order_flow_rows', 0)} units) − Dispatch Total_Amount (₹{audit_info.get('disp_total_amt', 0):,.0f}, {audit_info.get('disp_rows', 0)} rows) = <b>₹{disp_gap:+,.0f}</b> · Missing in Dispatch: <code>{disp_miss_str}</code><br>
• <b>RTO Sheet Gap:</b> Order_Flow RTO seller_paid_amount (₹{audit_info.get('of_rto_all', 0):,.0f}) − RTO Sheet seller_price (₹{audit_info.get('rto_seller_amt', 0):,.0f}, {audit_info.get('rto_rows', 0)} rows) = <b>₹{rto_gap:+,.0f}</b> (RTO final_amount: ₹{audit_info.get('rto_final_amt', 0):,.0f}) · Missing in RTO Sheet: <code>{rto_miss_str}</code>
            </div>
        </div>
        """)

        tbl_cols = [
            c for c in [
                "order_number", "sale_order_code", "item_id", "invoice_number",
                "Order_Create_Date", "Year_Month", "Payment_Mode", "order_item_status", "return_type",
                "Raw_Status_Combo", "Final_Status", "product_sku_code", "article_type",
                "State_Full", "seller_paid_amount", "commission_total_amount",
            ]
            if c in p_df.columns
        ]
        _safe_dataframe(p_df[tbl_cols], height=330)

        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button(
                "📊 Download Order_Flow Report (Excel)",
                data=_to_excel_bytes({
                    "Order_Flow": p_df[tbl_cols],
                    "Two_Col_Status_Summary": two_col_summary,
                    "Monthly_Cohort": monthly,
                    "RTO": p_df[p_df["Final_Status"] == "RTO"][tbl_cols],
                    "Customer_Returns": p_df[p_df["Final_Status"] == "Customer Return"][tbl_cols],
                }),
                file_name=f"Myntra_Order_Flow_Report_{start_date}_{end_date}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with dl2:
            st.download_button(
                "⬇️ Download Filtered CSV",
                p_df[tbl_cols].to_csv(index=False).encode("utf-8"),
                f"myntra_order_flow_{start_date}_{end_date}.csv",
                "text/csv",
            )


# ==============================================================================
# 9. PAGE 4: NYKAA ANALYSIS
# ==============================================================================
def render_nykaa_page():
  if nykaa_src is None:
    st.warning(
        f"File `{NYKAA_DEFAULT_NAME}` was not found in GitHub or upload panel."
    )
    return

  df_all = load_nykaa_data(nykaa_src)
  valid_dates = df_all["Order_Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid dates found in Order Date.")
    return

  min_d = valid_dates.min().date()
  max_d = valid_dates.max().date()

  avail_months_nyk = sorted(
      valid_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True
  )
  latest_m_nyk = avail_months_nyk[0]
  def_end_nyk = _resolve_default_latest_date(min_d, max_d)
  def_start_nyk, _ = _month_bounds(latest_m_nyk, min_d, def_end_nyk)
  _sync_refresh_dates("nykaa", min_d, max_d, def_start_nyk, def_end_nyk)

  disp_n_start = st.session_state.get("nykaa_start_date", def_start_nyk)
  disp_n_end = st.session_state.get("nykaa_end_date", def_end_nyk)

  _html(f"""
    <div class="exec-banner nykaa">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Nykaa Analysis</div>
                <div class="exec-sub">Connected to OrderExport (16).xls • Unique Order Counts, RTO/Return, Exchange, Delivered & Net Revenue</div>
            </div>
        </div>
        <div class="exec-pill">📅 Orders: {_fmt_date(disp_n_start)} — {_fmt_date(disp_n_end)}</div>
    </div>
    """)

  f1, f2, f3, f4, f5, f6 = st.columns([1.05, 0.95, 0.85, 0.85, 1.05, 1.2])
  with f1:
    sel_m_nyk = st.selectbox(
        "🗓️ Month-wise Filter",
        options=["Latest Month (" + latest_m_nyk + ")"]
        + avail_months_nyk
        + ["All Available Dates"],
        index=0,
        key="nyk_month_sel",
    )
  with f2:
    preset = st.selectbox(
        "📅 Quick Preset",
        [
            "Month / Latest",
            "01 Oct – 31 Oct 2026",
            "01 Jul – 31 Oct 2026",
            "All Available Dates",
        ],
        index=0,
        key="nyk_preset",
    )
  if preset == "01 Oct – 31 Oct 2026":
    p_s = min(max(datetime.date(2026, 10, 1), min_d), max_d)
    p_e = max(min(datetime.date(2026, 10, 31), max_d), min_d)
  elif preset == "01 Jul – 31 Oct 2026":
    p_s = min(max(datetime.date(2026, 7, 1), min_d), max_d)
    p_e = max(min(datetime.date(2026, 10, 31), max_d), min_d)
  elif preset == "All Available Dates" or sel_m_nyk == "All Available Dates":
    p_s, p_e = min_d, max_d
  else:
    chosen_m = (
        latest_m_nyk if sel_m_nyk.startswith("Latest Month") else sel_m_nyk
    )
    p_s, p_e = _month_bounds(chosen_m, min_d, max_d)

  if st.session_state.get("_nyk_last_choice") != (sel_m_nyk, preset):
    st.session_state["_nyk_last_choice"] = (sel_m_nyk, preset)
    st.session_state["nykaa_start_date"] = p_s
    st.session_state["nykaa_end_date"] = p_e
    st.rerun()

  all_otypes = sorted(df_all["Order_Type_Clean"].unique().tolist())
  all_statuses = sorted(df_all["Status_Clean"].unique().tolist())

  with f3:
    start_date = st.date_input(
        "📅 Start Date", min_value=min_d, max_value=max_d, key="nykaa_start_date"
    )
  with f4:
    end_date = st.date_input(
        "📅 End Date", min_value=min_d, max_value=max_d, key="nykaa_end_date"
    )
  with f5:
    sel_otypes = st.multiselect(
        "💳 Filter Order Type (COD / Prepaid)",
        all_otypes,
        default=all_otypes,
        key="nyk_otypes",
    )
  with f6:
    sel_statuses = st.multiselect(
        "📦 Filter Status",
        all_statuses,
        default=all_statuses,
        key="nyk_statuses",
    )

  if not sel_otypes:
    sel_otypes = all_otypes
  if not sel_statuses:
    sel_statuses = all_statuses

  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_df = df_all[
      (df_all["Order_Date_dt"].dt.date >= start_date)
      & (df_all["Order_Date_dt"].dt.date <= end_date)
      & (df_all["Order_Type_Clean"].isin(sel_otypes))
      & (df_all["Status_Clean"].isin(sel_statuses))
  ].copy()

  span_days = max((end_date - start_date).days + 1, 1)
  prev_end = start_date - datetime.timedelta(days=1)
  prev_start = prev_end - datetime.timedelta(days=span_days - 1)
  prev_df = df_all[
      (df_all["Order_Date_dt"].dt.date >= prev_start)
      & (df_all["Order_Date_dt"].dt.date <= prev_end)
      & (df_all["Order_Type_Clean"].isin(sel_otypes))
      & (df_all["Status_Clean"].isin(sel_statuses))
  ].copy()

  if p_df.empty:
    st.info(
        "No Nykaa orders found between"
        f" {_fmt_date(start_date)} and {_fmt_date(end_date)}."
    )
    return

  def _nykaa_metrics(sub_df: pd.DataFrame):
    if sub_df.empty:
      return {
          "tot_ord": 0,
          "tot_rows": 0,
          "tot_qty": 0,
          "non_canc_df": sub_df.copy(),
          "canc_df": sub_df.copy(),
          "deliv_df": sub_df.copy(),
          "shipped_df": sub_df.copy(),
          "rto_df": sub_df.copy(),
          "ret_df": sub_df.copy(),
          "exch_df": sub_df.copy(),
          "deliv_exch_df": sub_df.copy(),
          "deliv_cnt": 0,
          "shipped_cnt": 0,
          "rto_cnt": 0,
          "ret_cnt": 0,
          "exch_cnt": 0,
          "deliv_exch_cnt": 0,
          "canc_cnt": 0,
          "gross_rev": 0.0,
          "rto_amt": 0.0,
          "ret_amt": 0.0,
          "canc_amt": 0.0,
          "net_rev": 0.0,
      }

    t_ord = int(sub_df["Order_Key"].nunique())
    t_rows = len(sub_df)
    t_qty = int(sub_df["Qty"].sum())

    st_l = sub_df["Status_Lower"]
    nc_df = sub_df[st_l != "cancelled"].copy()
    c_df = sub_df[st_l == "cancelled"].copy()
    dv_df = sub_df[st_l == "delivered"].copy()
    sh_df = sub_df[st_l == "shipped"].copy()

    ex_m = st_l.str.contains("exchange", na=False)
    rto_m = (~ex_m) & st_l.str.contains("rto", na=False)
    ret_m = (~ex_m) & (~rto_m) & st_l.str.contains("return", na=False)
    deliv_ex_m = ex_m & (st_l == "delivered")

    r_df = sub_df[rto_m].copy()
    rt_df = sub_df[ret_m].copy()
    e_df = sub_df[ex_m].copy()
    de_df = sub_df[deliv_ex_m].copy()

    dv_cnt = int(dv_df["Order_Key"].nunique()) if not dv_df.empty else 0
    sh_cnt = int(sh_df["Order_Key"].nunique()) if not sh_df.empty else 0
    r_cnt = int(r_df["Order_Key"].nunique()) if not r_df.empty else 0
    rt_cnt = int(rt_df["Order_Key"].nunique()) if not rt_df.empty else 0
    e_cnt = int(e_df["Order_Key"].nunique()) if not e_df.empty else 0
    de_cnt = int(de_df["Order_Key"].nunique()) if not de_df.empty else 0
    c_cnt = int(c_df["Order_Key"].nunique()) if not c_df.empty else 0

    g_rev = float(nc_df["Line Amount"].sum()) if not nc_df.empty else 0.0
    r_a = float(r_df["Line Amount"].sum()) if not r_df.empty else 0.0
    rt_a = float(rt_df["Line Amount"].sum()) if not rt_df.empty else 0.0
    c_a = float(c_df["Line Amount"].sum()) if not c_df.empty else 0.0
    n_rev = max(g_rev - r_a - rt_a, 0.0)

    return {
        "tot_ord": t_ord,
        "tot_rows": t_rows,
        "tot_qty": t_qty,
        "non_canc_df": nc_df,
        "canc_df": c_df,
        "deliv_df": dv_df,
        "shipped_df": sh_df,
        "rto_df": r_df,
        "ret_df": rt_df,
        "exch_df": e_df,
        "deliv_exch_df": de_df,
        "deliv_cnt": dv_cnt,
        "shipped_cnt": sh_cnt,
        "rto_cnt": r_cnt,
        "ret_cnt": rt_cnt,
        "exch_cnt": e_cnt,
        "deliv_exch_cnt": de_cnt,
        "canc_cnt": c_cnt,
        "gross_rev": g_rev,
        "rto_amt": r_a,
        "ret_amt": rt_a,
        "canc_amt": c_a,
        "net_rev": n_rev,
    }

  cur_n = _nykaa_metrics(p_df)
  prv_n = _nykaa_metrics(prev_df)

  tot_ord = cur_n["tot_ord"]
  tot_rows = cur_n["tot_rows"]
  tot_qty = cur_n["tot_qty"]
  non_canc_df = cur_n["non_canc_df"]
  canc_df = cur_n["canc_df"]
  deliv_cnt = cur_n["deliv_cnt"]
  shipped_cnt = cur_n["shipped_cnt"]
  rto_cnt = cur_n["rto_cnt"]
  ret_cnt = cur_n["ret_cnt"]
  exch_cnt = cur_n["exch_cnt"]
  deliv_exch_cnt = cur_n["deliv_exch_cnt"]
  canc_cnt = cur_n["canc_cnt"]
  gross_rev = cur_n["gross_rev"]
  rto_amt = cur_n["rto_amt"]
  ret_amt = cur_n["ret_amt"]
  canc_amt = cur_n["canc_amt"]
  net_rev = cur_n["net_rev"]

  rto_ret_comb_cnt = rto_cnt + ret_cnt
  prv_rto_ret_comb_cnt = prv_n["rto_cnt"] + prv_n["ret_cnt"]
  rto_ret_pct = (
      (rto_ret_comb_cnt / max(tot_ord, 1) * 100) if tot_ord > 0 else 0.0
  )
  rto_only_pct = (rto_cnt / max(tot_ord, 1) * 100) if tot_ord > 0 else 0.0
  ret_only_pct = (ret_cnt / max(tot_ord, 1) * 100) if tot_ord > 0 else 0.0
  deliv_pct = (deliv_cnt / max(tot_ord, 1) * 100) if tot_ord > 0 else 0.0

  aov = (
      gross_rev / max(int(non_canc_df["Order_Key"].nunique()), 1)
      if not non_canc_df.empty
      else 0.0
  )

  ord_delta_txt = _fmt_period_delta(tot_ord, prv_n["tot_ord"])
  rto_ret_delta_txt = _fmt_period_delta(rto_ret_comb_cnt, prv_rto_ret_comb_cnt)
  exch_delta_txt = _fmt_period_delta(exch_cnt, prv_n["exch_cnt"])
  gross_delta_txt = _fmt_period_delta(
      gross_rev, prv_n["gross_rev"], is_currency=True
  )

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Orders Created</div>
                <div class="kpi-val">{tot_ord:,}</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{ord_delta_txt}</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">🛍️</div>
        </div>
        """)
  with k2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">RTO / Customer Return</div>
                <div class="kpi-val">{rto_ret_comb_cnt:,} ({rto_ret_pct:.1f}%)</div>
                <span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">{rto_ret_delta_txt}</span>
            </div>
            <div class="kpi-ico" style="background:#FEF2F2;">↩️</div>
        </div>
        """)
  with k3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Exchange Count (Unique)</div>
                <div class="kpi-val">{exch_cnt:,}</div>
                <span class="kpi-tag" style="background:#F3E8FF; color:#7C3AED;">{exch_delta_txt} · Deliv Exch: {deliv_exch_cnt:,}</span>
            </div>
            <div class="kpi-ico" style="background:#F3E8FF;">🔄</div>
        </div>
        """)
  with k4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Gross Revenue</div>
                <div class="kpi-val">₹{gross_rev:,.2f}</div>
                <span class="kpi-tag" style="background:#FDF2F8; color:#BE185D;">{gross_delta_txt}</span>
            </div>
            <div class="kpi-ico" style="background:#FDF2F8;">💰</div>
        </div>
        """)
  with k5:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Net Revenue</div>
                <div class="kpi-val">₹{net_rev:,.2f}</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">AOV: ₹{aov:,.0f} · Excl. RTO & Ret</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">📈</div>
        </div>
        """)

  st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

  s_k1, s_k2, s_k3, s_k4 = st.columns(4)
  with s_k1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Successfully Delivered</div>
                <div class="kpi-val">{deliv_cnt:,} ({deliv_pct:.1f}%)</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">{_fmt_period_delta(deliv_cnt, prv_n['deliv_cnt'])} · Ship: {shipped_cnt:,}</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">🚚</div>
        </div>
        """)
  with s_k2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Qty & Rows</div>
                <div class="kpi-val">{tot_qty:,} Qty</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{tot_rows:,} Order Rows</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">📦</div>
        </div>
        """)
  with s_k3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">RTO Split (Unique)</div>
                <div class="kpi-val">{rto_cnt:,} ({rto_only_pct:.1f}%)</div>
                <span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">₹{rto_amt:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#FEF2F2;">🔙</div>
        </div>
        """)
  with s_k4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Customer Return Split (Unique)</div>
                <div class="kpi-val">{ret_cnt:,} ({ret_only_pct:.1f}%)</div>
                <span class="kpi-tag" style="background:#FFF1F2; color:#BE123C;">₹{ret_amt:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#FFF1F2;">📥</div>
        </div>
        """)

  st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)

  tab1, tab2, tab3, tab4 = st.tabs([
      "📈 Overview & Daily Trend",
      "↩️ RTO & Exchange Analysis",
      "👗 Top SKUs & Payment Mix",
      "📋 Orders Table & Download",
  ])

  st_tbl = (
      p_df.groupby("Status_Clean")
      .agg(
          Unique_Orders=("Order_Key", "nunique"),
          Qty=("Qty", "sum"),
          Line_Amount_INR=("Line Amount", "sum"),
      )
      .reset_index()
      .sort_values("Unique_Orders", ascending=False)
  )
  st_tbl["Line_Amount_INR"] = st_tbl["Line_Amount_INR"].round(2)

  with tab1:
    c_left, c_right = st.columns([1.85, 1.15])
    with c_left:
      _html(
          '<div class="card-box"><div class="card-title">📊 Daily Unique'
          " Orders & Revenue Trend (Excl. Cancelled)</div>"
      )
      nc_u = non_canc_df.copy()
      nc_u["Order_Date_Only"] = nc_u["Order_Date_dt"].dt.date
      daily = (
          nc_u.groupby("Order_Date_Only")
          .agg(Orders=("Order_Key", "nunique"), Revenue=("Line Amount", "sum"))
          .reset_index()
          .sort_values("Order_Date_Only")
      )
      daily["Date_Label"] = pd.to_datetime(daily["Order_Date_Only"]).dt.strftime(
          "%d %b"
      )
      daily["Rev_Lakhs"] = (daily["Revenue"] / 1e5).round(2)
      daily["AOV"] = np.where(
          daily["Orders"] > 0, daily["Revenue"] / daily["Orders"], 0.0
      )
      daily["Custom_Hover"] = [
          f"₹{rev:,.2f} (₹{rev/1e5:.2f}L) | AOV: ₹{aov_v:,.0f}"
          for rev, aov_v in zip(daily["Revenue"], daily["AOV"])
      ]

      fig_dual = make_subplots(specs=[[{"secondary_y": True}]])
      fig_dual.add_trace(
          go.Bar(
              x=daily["Date_Label"],
              y=daily["Orders"],
              name="Unique Orders",
              marker=dict(color="#6366F1", cornerradius=6),
              opacity=0.88,
              text=daily["Orders"],
              textposition="outside",
              cliponaxis=False,
              textfont=dict(
                  size=10, color="#312E81", family="Plus Jakarta Sans"
              ),
              hovertemplate=(
                  "<b>%{x}</b><br>Unique Orders: %{y:,}<extra></extra>"
              ),
          ),
          secondary_y=False,
      )
      fig_dual.add_trace(
          go.Scatter(
              x=daily["Date_Label"],
              y=daily["Rev_Lakhs"],
              name="Revenue (₹ Lakhs)",
              mode="lines+markers",
              fill="tozeroy",
              fillcolor="rgba(236, 72, 153, 0.08)",
              line=dict(color="#EC4899", width=3, shape="spline"),
              marker=dict(
                  size=7, color="#FFFFFF", line=dict(width=2.5, color="#EC4899")
              ),
              customdata=daily["Custom_Hover"],
              hovertemplate="Revenue: %{customdata}<extra></extra>",
          ),
          secondary_y=True,
      )
      max_ord_y = (
          max(float(daily["Orders"].max()) * 1.28, 5.0)
          if not daily.empty
          else 10.0
      )
      max_rev_y = (
          max(float(daily["Rev_Lakhs"].max()) * 1.28, 0.5)
          if not daily.empty
          else 1.0
      )
      _style_fig(
          fig_dual,
          height=400,
          margins=dict(l=15, r=15, t=40, b=60),
          hovermode="x unified",
      )
      fig_dual.update_layout(bargap=0.28)
      fig_dual.update_xaxes(
          tickangle=-45, tickfont=dict(size=11, color="#475569"), nticks=18
      )
      fig_dual.update_yaxes(
          title_text="Unique Orders", range=[0, max_ord_y], secondary_y=False
      )
      fig_dual.update_yaxes(
          title_text="Revenue (₹ Lakhs)",
          range=[0, max_rev_y],
          showgrid=False,
          secondary_y=True,
      )
      st.plotly_chart(fig_dual, use_container_width=True, key="ny_dual")
      _html("</div>")

    with c_right:
      _html(
          '<div class="card-box"><div class="card-title">🍩 Status Breakdown'
          " (Unique Orders)</div>"
      )
      st.plotly_chart(
          _make_donut_fig(
              st_tbl["Status_Clean"].tolist(),
              st_tbl["Unique_Orders"].tolist(),
              ["#10B981", "#F59E0B", "#EF4444", "#94A3B8", "#0EA5E9"],
              f"<b>{tot_ord:,}</b><br>Orders",
          ),
          use_container_width=True,
          key="ny_dn",
      )
      _html("</div>")

  with tab2:
    _html(f"""
        <div class="sec-header-rto">
            <div class="sec-title">🚚 Section 1: Nykaa RTO & Customer Return Analysis (Unique — RTO: {rto_cnt:,} | Cust Return: {ret_cnt:,} | Exchange: {exch_cnt:,} | Deliv Exch: {deliv_exch_cnt:,} | Cancelled: {canc_cnt:,})</div>
            <div class="sec-sub">Order Status Breakdown & Day-Wise RTO + Return Unique Orders Trend</div>
        </div>
        """)
    r1, r2, r3 = st.columns(3)
    r1.metric("RTO Unique Orders", f"{rto_cnt:,}", f"₹{rto_amt:,.2f}")
    r2.metric(
        "Customer Returned Unique Orders", f"{ret_cnt:,}", f"₹{ret_amt:,.2f}"
    )
    r3.metric("Cancelled Unique Orders", f"{canc_cnt:,}", f"₹{canc_amt:,.2f}")

    n_s1_l, n_s1_r = st.columns([1.05, 1.45])
    with n_s1_l:
      _html(
          '<div class="card-box"><div class="card-title">🍩 Status Mix'
          " (Unique Orders)</div>"
      )
      st.plotly_chart(
          _make_donut_fig(
              st_tbl["Status_Clean"].tolist(),
              st_tbl["Unique_Orders"].tolist(),
              ["#10B981", "#F59E0B", "#EF4444", "#8B5CF6", "#0EA5E9"],
              f"<b>{tot_ord:,}</b><br>Orders",
          ),
          use_container_width=True,
          key="ny_s1_dn",
      )
      _html("</div>")

    with n_s1_r:
      _html(
          '<div class="card-box"><div class="card-title">📅 Day-Wise RTO &'
          " Customer Return Unique Orders Trend</div>"
      )
      ny_rr_df = p_df[
          p_df["Status_Lower"].str.contains("rto|return", na=False)
      ].copy()
      if not ny_rr_df.empty and ny_rr_df["Order_Date_dt"].notna().any():
        d_nr = (
            ny_rr_df.groupby(ny_rr_df["Order_Date_dt"].dt.date)["Order_Key"]
            .nunique()
            .reset_index(name="Return_Count")
            .sort_values("Order_Date_dt")
        )
        d_nr["Date_Lbl"] = pd.to_datetime(d_nr["Order_Date_dt"]).dt.strftime(
            "%d %b"
        )
        fig_dnr = go.Figure()
        fig_dnr.add_trace(
            go.Bar(
                x=d_nr["Date_Lbl"],
                y=d_nr["Return_Count"],
                name="RTO + Return",
                marker=dict(color="#FB7185", cornerradius=6),
                text=d_nr["Return_Count"],
                textposition="outside",
                cliponaxis=False,
            )
        )
        fig_dnr.add_trace(
            go.Scatter(
                x=d_nr["Date_Lbl"],
                y=d_nr["Return_Count"],
                name="Trend",
                mode="lines+markers",
                fill="tozeroy",
                fillcolor="rgba(225, 29, 72, 0.08)",
                line=dict(color="#E11D48", width=2.5, shape="spline"),
                marker=dict(
                    size=6.5,
                    color="#FFFFFF",
                    line=dict(color="#E11D48", width=2),
                ),
            )
        )
        _style_fig(
            fig_dnr,
            height=370,
            margins=dict(l=15, r=15, t=25, b=55),
            showlegend=False,
            hovermode="x unified",
        )
        fig_dnr.update_xaxes(tickangle=-45, nticks=18)
        fig_dnr.update_yaxes(
            range=[0, max(float(d_nr["Return_Count"].max()) * 1.32, 3.0)]
        )
        st.plotly_chart(fig_dnr, use_container_width=True, key="ny_s1_day_rr")
      else:
        st.info("No day-wise RTO or Customer Return records in selected period.")
      _html("</div>")

    _html("""
        <div class="sec-header-exch">
            <div class="sec-title">🔄 Section 2: Nykaa Status Summary & Net Revenue Impact</div>
            <div class="sec-sub">Status-wise Unique Orders, Quantity & Line Amount Impact</div>
        </div>
        """)
    _html(
        '<div class="card-box"><div class="card-title">📋 Status-Wise Summary'
        " Table</div>"
    )
    _safe_dataframe(st_tbl, use_container_width=True, height=230, hide_index=True)
    _html("</div>")

    n_ctrl = non_canc_df.copy()
    n_ctrl["_is_rto"] = n_ctrl["Status_Lower"].str.contains("rto", na=False)
    n_ctrl["_is_ret"] = (~n_ctrl["_is_rto"]) & n_ctrl[
        "Status_Lower"
    ].str.contains("return", na=False)
    n_ctrl["_is_issue"] = n_ctrl["_is_rto"] | n_ctrl["_is_ret"]

    n_sku_grp = (
        n_ctrl.groupby("SKU_Code_Clean")
        .agg(
            Total_Orders=("Order_Key", "nunique"),
            RTO_Orders=(
                "Order_Key",
                lambda s: s[n_ctrl.loc[s.index, "_is_rto"]].nunique(),
            ),
            Return_Orders=(
                "Order_Key",
                lambda s: s[n_ctrl.loc[s.index, "_is_ret"]].nunique(),
            ),
            Total_Issue_Orders=(
                "Order_Key",
                lambda s: s[n_ctrl.loc[s.index, "_is_issue"]].nunique(),
            ),
        )
        .reset_index()
        .rename(columns={"SKU_Code_Clean": "SKU_Code"})
    )
    n_sz = (
        n_ctrl[n_ctrl["Size_Clean"] != "Unspecified"]
        .groupby("Size_Clean")
        .agg(
            Orders=("Order_Key", "nunique"),
            Issues=(
                "Order_Key",
                lambda s: s[n_ctrl.loc[s.index, "_is_issue"]].nunique(),
            ),
        )
        .reset_index()
    )
    _render_rto_return_control_section(
        sku_df=n_sku_grp,
        size_df=n_sz,
        sku_col_name="SKU_Code",
        size_col_name="Size_Clean",
        rto_col_name="RTO_Orders",
        ret_col_name="Return_Orders",
        issue_col_name="Total_Issue_Orders",
        total_ord_col_name="Total_Orders",
        start_date=start_date,
        end_date=end_date,
        key_prefix="nyk",
    )

  with tab3:
    t1, t2 = st.columns([1.3, 1])
    with t1:
      _html(
          '<div class="card-box"><div class="card-title">🏆 Top 7 SKUs by'
          " Revenue (Excl. Cancelled)</div>"
      )
      top_sku = (
          non_canc_df.groupby(["SKU_Code_Clean", "SKU_Name_Clean"])[
              "Line Amount"
          ]
          .sum()
          .sort_values(ascending=False)
          .head(7)
      )
      if not top_sku.empty:
        mv = top_sku.max()
        for rank, ((skuc, skun), amt) in enumerate(top_sku.items(), start=1):
          pct = amt / mv * 100
          short_n = (
              f"{skuc} — {skun[:42]}..."
              if len(skun) > 42
              else f"{skuc} — {skun}"
          )
          _html(
              f'<div class="prod-row"><div class="prod-meta"><span>#{rank}'
              f' &nbsp;{short_n}</span><span'
              f' style="color:#DB2777;">₹{amt:,.0f}</span></div><div'
              ' class="prod-track"><div class="prod-fill"'
              f' style="width:{pct:.1f}%;"></div></div></div>'
          )
      _html("</div>")

    with t2:
      _html(
          '<div class="card-box"><div class="card-title">💳 Order Type (COD'
          " vs Prepaid)</div>"
      )
      ot_tbl = (
          p_df.groupby("Order_Type_Clean")
          .agg(
              Unique_Orders=("Order_Key", "nunique"),
              Line_Amount_INR=("Line Amount", "sum"),
          )
          .reset_index()
      )
      ot_tbl["Line_Amount_INR"] = ot_tbl["Line_Amount_INR"].round(2)
      _safe_dataframe(
          ot_tbl, use_container_width=True, height=220, hide_index=True
      )
      _html("</div>")

  with tab4:
    st.markdown(
        f"#### 📋 Filtered Nykaa Orders ({tot_ord:,} Unique Orders /"
        f" {tot_rows:,} Rows)"
    )
    tbl_cols = [
        c
        for c in [
            "Web Order No",
            "Order_Create_Date",
            "Order Date",
            "Customer Name",
            "SKU Code",
            "SKU Name",
            "Order Type",
            "Qty",
            "Unit Price",
            "Line Amount",
            "Status",
            "Ship by Date",
        ]
        if c in p_df.columns
    ]
    _safe_dataframe(
        p_df[tbl_cols], use_container_width=True, height=360, hide_index=True
    )
    st.download_button(
        "⬇️ Download Nykaa Orders CSV",
        p_df[tbl_cols].to_csv(index=False).encode("utf-8"),
        f"nykaa_analysis_{start_date}_{end_date}.csv",
        "text/csv",
        key="dl_nyk_csv",
    )


# ==============================================================================
# 9B. PAGE 5: EXHIBITION & B2B ANALYSIS (FULL UPDATED MULTI-SHEET VERSION)
# ==============================================================================
def render_exhibition_b2b_page():
  if exhib_src is None:
    st.warning(
        f"File `{EXHIB_B2B_DEFAULT_NAME}` was not found in GitHub or upload"
        " panel."
    )
    return

  df_exh, df_b2b_s, df_b2b_r, df_b2b_aud, df_exp = load_exhibition_b2b_data(
      exhib_src, file_mtime=exhib_mtime
  )

  with st.sidebar:
    st.divider()
    st.markdown("#### 🎪 Exhibition & B2B Options")
    exclude_apr_jun_b2b_ret = st.checkbox(
        "Exclude Apr–Jun B2B Returns (Pre-July)",
        value=True,
        key="exb_excl_pre_jul_ret",
        help=(
            "Apr–Jun मधील जुने B2B रिटर्न बार वगळण्यासाठी सुरू ठेवा; सर्व"
            " रिटर्न्स पाहण्यासाठी बंद करा."
        ),
    )

  if exclude_apr_jun_b2b_ret:
    if not df_b2b_r.empty and "Date_dt" in df_b2b_r.columns:
      df_b2b_r = df_b2b_r[
          df_b2b_r["Date_dt"].isna() | (df_b2b_r["Date_dt"].dt.month >= 7)
      ].copy()
    if not df_b2b_aud.empty and "Date_dt" in df_b2b_aud.columns:
      df_b2b_aud = df_b2b_aud[
          df_b2b_aud["Date_dt"].isna() | (df_b2b_aud["Date_dt"].dt.month >= 7)
      ].copy()

  date_series_list = [
      pd.to_datetime(df["Date_dt"], errors="coerce").dropna()
      for df in [df_exh, df_b2b_s, df_b2b_r, df_exp]
      if not df.empty and "Date_dt" in df.columns
  ]
  all_dates = (
      pd.concat(date_series_list, ignore_index=True)
      if date_series_list
      else pd.Series(dtype="datetime64[ns]")
  )
  if all_dates.empty:
    st.error("No valid dates found in Combined_Exhibition_and_B2B_Analysis.xlsx.")
    return

  min_d = _to_safe_date(all_dates.min(), datetime.date(2026, 4, 1))
  max_d = _to_safe_date(all_dates.max(), min_d)
  if min_d > max_d:
    min_d, max_d = max_d, min_d

  avail_months = sorted(
      all_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True
  )

  src_sig = f"{exhib_status}_{exhib_mtime}_{min_d}_{max_d}_{exclude_apr_jun_b2b_ret}"
  if st.session_state.get("_exb_src_sig") != src_sig:
    st.session_state["_exb_src_sig"] = src_sig
    st.session_state["exb_start_date"] = min_d
    st.session_state["exb_end_date"] = max_d
    st.session_state["_exb_last_m"] = "All Available Dates"

  st.session_state["exb_start_date"] = min(
      max(_to_safe_date(st.session_state.get("exb_start_date"), min_d), min_d),
      max_d,
  )
  st.session_state["exb_end_date"] = min(
      max(_to_safe_date(st.session_state.get("exb_end_date"), max_d), min_d),
      max_d,
  )

  _html(f"""
    <div class="exec-banner combined">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Exhibition & B2B Analysis</div>
                <div class="exec-sub">Exhibition Sales & Expenses + B2B Sales, Returns, Customer Scorecard & Return Audit</div>
            </div>
        </div>
        <div class="exec-pill">🎪 Selected: {_fmt_date(st.session_state['exb_start_date'])} — {_fmt_date(st.session_state['exb_end_date'])}</div>
    </div>
    """)

  f1, f2, f3, f4, f5 = st.columns([1.05, 0.9, 0.9, 1.05, 1.25])
  with f1:
    sel_month = st.selectbox(
        "🗓️ Month-wise Filter",
        options=["All Available Dates"] + avail_months,
        index=0,
        key="exb_month_sel",
    )

  if st.session_state.get("_exb_last_m") != sel_month:
    st.session_state["_exb_last_m"] = sel_month
    if sel_month == "All Available Dates":
      st.session_state["exb_start_date"] = min_d
      st.session_state["exb_end_date"] = max_d
    else:
      ms, me = _month_bounds(sel_month, min_d, max_d)
      st.session_state["exb_start_date"] = ms
      st.session_state["exb_end_date"] = me
    st.rerun()

  with f2:
    start_date = st.date_input(
        "📅 Start Date",
        min_value=min_d,
        max_value=max_d,
        key="exb_start_date",
    )
  with f3:
    end_date = st.date_input(
        "📅 End Date",
        min_value=min_d,
        max_value=max_d,
        key="exb_end_date",
    )

  all_cities = (
      sorted(df_exh["City"].unique().tolist()) if not df_exh.empty else []
  )
  all_parties = sorted(
      set(
          (df_b2b_s["Party_Name"].tolist() if not df_b2b_s.empty else [])
          + (df_b2b_r["Party_Name"].tolist() if not df_b2b_r.empty else [])
      )
  )

  with f4:
    sel_cities = st.multiselect(
        "📍 Exhibition City",
        options=all_cities,
        default=all_cities,
        key="exb_city",
    )
  with f5:
    sel_parties = st.multiselect(
        "🏢 B2B Party",
        options=all_parties,
        default=all_parties,
        key="exb_party",
    )

  if not sel_cities:
    sel_cities = all_cities
  if not sel_parties:
    sel_parties = all_parties
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_exh = (
      df_exh[
          df_exh["Date_dt"].notna()
          & (df_exh["Date_dt"].dt.date >= start_date)
          & (df_exh["Date_dt"].dt.date <= end_date)
          & (df_exh["City"].isin(sel_cities))
      ].copy()
      if not df_exh.empty
      else pd.DataFrame()
  )
  p_exp = (
      df_exp[
          df_exp["Date_dt"].notna()
          & (df_exp["Date_dt"].dt.date >= start_date)
          & (df_exp["Date_dt"].dt.date <= end_date)
          & (df_exp["City"].isin(sel_cities + ["All/Various"]))
      ].copy()
      if not df_exp.empty
      else pd.DataFrame()
  )
  p_b2b_s = (
      df_b2b_s[
          df_b2b_s["Date_dt"].notna()
          & (df_b2b_s["Date_dt"].dt.date >= start_date)
          & (df_b2b_s["Date_dt"].dt.date <= end_date)
          & (df_b2b_s["Party_Name"].isin(sel_parties))
      ].copy()
      if not df_b2b_s.empty
      else pd.DataFrame()
  )
  p_b2b_r = (
      df_b2b_r[
          df_b2b_r["Date_dt"].notna()
          & (df_b2b_r["Date_dt"].dt.date >= start_date)
          & (df_b2b_r["Date_dt"].dt.date <= end_date)
          & (df_b2b_r["Party_Name"].isin(sel_parties))
      ].copy()
      if not df_b2b_r.empty
      else pd.DataFrame()
  )
  p_b2b_aud = (
      df_b2b_aud[
          df_b2b_aud["Date_dt"].notna()
          & (df_b2b_aud["Date_dt"].dt.date >= start_date)
          & (df_b2b_aud["Date_dt"].dt.date <= end_date)
          & (df_b2b_aud["Party_Name"].isin(sel_parties))
      ].copy()
      if not df_b2b_aud.empty
      else pd.DataFrame()
  )

  exh_gross = float(p_exh["Total_Amount"].sum()) if not p_exh.empty else 0.0
  exh_disc_tot = float(p_exh["Discount"].sum()) if (not p_exh.empty and "Discount" in p_exh.columns) else 0.0
  exh_qty = int(p_exh["Quantity"].sum()) if not p_exh.empty else 0
  exh_bills = int(p_exh["Bill_No"].nunique()) if not p_exh.empty else 0
  exh_exp_tot = float(p_exp["Amount"].sum()) if not p_exp.empty else 0.0
  # Exhibition Net Sale = Total Sale - Expenses - Discount
  exh_net = exh_gross - exh_exp_tot - exh_disc_tot
  exh_profit = exh_net

  b2b_gross_sale = (
      float(p_b2b_s["Taxable_Value"].sum()) if not p_b2b_s.empty else 0.0
  )
  b2b_disc_tot = (
      float(p_b2b_s.groupby("Voucher_No")["Voucher_Discount_Allowed"].first().sum())
      if (not p_b2b_s.empty and "Voucher_Discount_Allowed" in p_b2b_s.columns)
      else 0.0
  )
  b2b_sold_qty = int(p_b2b_s["Quantity"].sum()) if not p_b2b_s.empty else 0
  b2b_inv_cnt = int(p_b2b_s["Voucher_No"].nunique()) if not p_b2b_s.empty else 0

  b2b_ret_val = (
      float(p_b2b_r["Return_Taxable"].sum()) if not p_b2b_r.empty else 0.0
  )
  b2b_ret_qty = int(p_b2b_r["Return_Qty"].sum()) if not p_b2b_r.empty else 0
  b2b_cn_cnt = int(p_b2b_r["Voucher_No"].nunique()) if not p_b2b_r.empty else 0

  # B2B Net Sale = Total Sale - Discount - Return Sale
  b2b_net_sale = b2b_gross_sale - b2b_disc_tot - b2b_ret_val
  b2b_net_qty = b2b_sold_qty - b2b_ret_qty
  b2b_ret_pct = (
      (b2b_ret_val / b2b_gross_sale * 100.0) if b2b_gross_sale > 0 else 0.0
  )

  total_net_product_sale = exh_net + b2b_net_sale
  total_net_product_qty = exh_qty + b2b_net_qty

  st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

  # Original KPI Card Format (.kpi-card + .kpi-ico + .kpi-tag)
  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Exhibition Product Sale</div>
                <div class="kpi-val">₹{exh_net:,.0f}</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">Count: {exh_qty:,} Qty · {exh_bills:,} Bills</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">🎪</div>
        </div>
        """)
  with k2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">B2B Product Sale</div>
                <div class="kpi-val">₹{b2b_gross_sale:,.0f}</div>
                <span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">Count: {b2b_sold_qty:,} Qty · Net: ₹{b2b_net_sale:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#F5F3FF;">🏢</div>
        </div>
        """)
  with k3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Total Product Sale (Exh + B2B)</div>
                <div class="kpi-val">₹{total_net_product_sale:,.0f}</div>
                <span class="kpi-tag" style="background:#ECFDF5; color:#059669;">Total Count: {total_net_product_qty:,} Qty</span>
            </div>
            <div class="kpi-ico" style="background:#ECFDF5;">🛍️</div>
        </div>
        """)
  with k4:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">B2B Return Sale & Count</div>
                <div class="kpi-val">₹{b2b_ret_val:,.0f}</div>
                <span class="kpi-tag" style="background:#FFF1F2; color:#BE123C;">Count: {b2b_ret_qty:,} Qty ({b2b_ret_pct:.1f}%) · {b2b_cn_cnt:,} CNs</span>
            </div>
            <div class="kpi-ico" style="background:#FFF1F2;">↩️</div>
        </div>
        """)
  with k5:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Exhibition Expenses & P&L</div>
                <div class="kpi-val">₹{exh_exp_tot:,.0f}</div>
                <span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">Contribution: ₹{exh_profit:,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#ECFEFF;">💸</div>
        </div>
        """)

  st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

  # Theme-Matched Executive Revenue-to-Net Breakdown (Light SaaS Palette: Indigo, Sky, Emerald, Rose, Amber)
  _html(f"""
    <div class="sec-header-rev">
        <div class="sec-title">🌊 Revenue-to-Net Executive Breakdown (Combined Net Sale: ₹{total_net_product_sale:,.0f})</div>
        <div class="sec-sub">Exhibition: Gross (₹{exh_gross:,.0f}) − Discount (₹{exh_disc_tot:,.0f}) − Expenses (₹{exh_exp_tot:,.0f}) = ₹{exh_net:,.0f} &nbsp;|&nbsp; B2B: Gross (₹{b2b_gross_sale:,.0f}) − Discount (₹{b2b_disc_tot:,.0f}) − Returns (₹{b2b_ret_val:,.0f}) = ₹{b2b_net_sale:,.0f}</div>
    </div>
    """)

  wf_l, wf_r = st.columns([1.05, 1.35])
  with wf_l:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Gross-to-Net &'
        " Expense Split (Sunburst)</div>"
    )
    comb_gross_all = exh_gross + b2b_gross_sale
    if comb_gross_all > 0:
      if not p_exp.empty:
        exp_cat_s = (
            p_exp.groupby("Expense_Category")["Amount"]
            .sum()
            .sort_values(ascending=False)
        )
        stall_rent_val = float(
            exp_cat_s[exp_cat_s.index.str.upper().str.contains("STALL RENT")].sum()
        )
        other_exp_val = max(exh_exp_tot - stall_rent_val, 0.0)
      else:
        stall_rent_val = 0.0
        other_exp_val = exh_exp_tot

      sb_ids = ["Total Gross"]
      sb_labels = [f"Total Gross<br>₹{comb_gross_all/1e5:.2f}L"]
      sb_parents = [""]
      sb_values = [comb_gross_all]
      sb_colors = ["#EEF2FF"]

      if exh_gross > 0:
        sb_ids.append("Exhibition")
        sb_labels.append(f"Exhibition<br>₹{exh_gross/1e5:.2f}L")
        sb_parents.append("Total Gross")
        sb_values.append(exh_gross)
        sb_colors.append("#4F46E5")

        for c_id, c_lbl, c_val, c_col in [
            ("Exh Net", f"Exh Net Sale<br>₹{max(exh_net,0)/1e5:.2f}L", max(exh_net, 0.0), "#10B981"),
            ("Stall Rent", f"Stall Rent<br>₹{stall_rent_val/1e5:.2f}L", stall_rent_val, "#EF4444"),
            ("Other Exp", f"Other Expenses<br>₹{other_exp_val/1e5:.2f}L", other_exp_val, "#F97316"),
            ("Exh Disc", f"Discount<br>₹{exh_disc_tot/1e5:.2f}L", exh_disc_tot, "#F59E0B"),
        ]:
          if c_val > 0:
            sb_ids.append(c_id)
            sb_labels.append(c_lbl)
            sb_parents.append("Exhibition")
            sb_values.append(c_val)
            sb_colors.append(c_col)

      if b2b_gross_sale > 0:
        sb_ids.append("B2B")
        sb_labels.append(f"B2B Wholesale<br>₹{b2b_gross_sale/1e5:.2f}L")
        sb_parents.append("Total Gross")
        sb_values.append(b2b_gross_sale)
        sb_colors.append("#0EA5E9")

        for c_id, c_lbl, c_val, c_col in [
            ("B2B Net", f"B2B Net Sale<br>₹{max(b2b_net_sale,0)/1e5:.2f}L", max(b2b_net_sale, 0.0), "#059669"),
            ("B2B Ret", f"B2B Returns<br>₹{b2b_ret_val/1e5:.2f}L", b2b_ret_val, "#EC4899"),
            ("B2B Disc", f"B2B Discount<br>₹{b2b_disc_tot/1e5:.2f}L", b2b_disc_tot, "#F59E0B"),
        ]:
          if c_val > 0:
            sb_ids.append(c_id)
            sb_labels.append(c_lbl)
            sb_parents.append("B2B")
            sb_values.append(c_val)
            sb_colors.append(c_col)

      fig_sb = go.Figure(
          go.Sunburst(
              ids=sb_ids,
              labels=sb_labels,
              parents=sb_parents,
              values=sb_values,
              branchvalues="total",
              marker=dict(colors=sb_colors, line=dict(color="#FFFFFF", width=2)),
              textinfo="label+percent parent",
              insidetextorientation="radial",
              hovertemplate="<b>%{label}</b><br>Amount: ₹%{value:,.2f}<br>Share: %{percentRoot:.1%}<extra></extra>",
          )
      )
      fig_sb.update_layout(
          height=385,
          margin=dict(l=8, r=8, t=12, b=12),
          paper_bgcolor="rgba(0,0,0,0)",
          font=dict(family="Plus Jakarta Sans, sans-serif", size=11.5, color="#0F172A"),
      )
      st.plotly_chart(fig_sb, use_container_width=True, key="theme_sunburst_hub")
    else:
      st.info("No revenue data available for selected filters.")
    _html("</div>")

  with wf_r:
    _html(
        '<div class="card-box"><div class="card-title">📊 100% Revenue'
        " Retention vs. Expense & Return Split (₹ & %)</div>"
    )
    if comb_gross_all > 0:
      if not p_exp.empty:
        exp_cat_s2 = p_exp.groupby("Expense_Category")["Amount"].sum()
        sr_val = float(
            exp_cat_s2[exp_cat_s2.index.str.upper().str.contains("STALL RENT")].sum()
        )
        oth_e_val = max(exh_exp_tot - sr_val, 0.0)
      else:
        sr_val = 0.0
        oth_e_val = exh_exp_tot

      bar_rows = [
          (
              f"Exhibition<br>(Gross ₹{exh_gross/1e5:.2f}L)",
              exh_gross,
              max(exh_net, 0.0),
              sr_val,
              oth_e_val,
              exh_disc_tot,
              0.0,
          ),
          (
              f"B2B Wholesale<br>(Gross ₹{b2b_gross_sale/1e5:.2f}L)",
              b2b_gross_sale,
              max(b2b_net_sale, 0.0),
              0.0,
              0.0,
              b2b_disc_tot,
              b2b_ret_val,
          ),
          (
              f"Combined Total<br>(Gross ₹{comb_gross_all/1e5:.2f}L)",
              comb_gross_all,
              max(total_net_product_sale, 0.0),
              sr_val,
              oth_e_val,
              exh_disc_tot + b2b_disc_tot,
              b2b_ret_val,
          ),
      ]

      y_lbls = [r[0] for r in bar_rows][::-1]
      g_bases = [max(r[1], 1e-6) for r in bar_rows][::-1]
      net_p = [r[2] / b * 100.0 for r, b in zip(bar_rows[::-1], g_bases)]
      sr_p = [r[3] / b * 100.0 for r, b in zip(bar_rows[::-1], g_bases)]
      oth_p = [r[4] / b * 100.0 for r, b in zip(bar_rows[::-1], g_bases)]
      disc_p = [r[5] / b * 100.0 for r, b in zip(bar_rows[::-1], g_bases)]
      ret_p = [r[6] / b * 100.0 for r, b in zip(bar_rows[::-1], g_bases)]

      net_v = [r[2] for r in bar_rows][::-1]
      sr_v = [r[3] for r in bar_rows][::-1]
      oth_v = [r[4] for r in bar_rows][::-1]
      disc_v = [r[5] for r in bar_rows][::-1]
      ret_v = [r[6] for r in bar_rows][::-1]

      fig_split = go.Figure()
      for seg_name, p_list, v_list, seg_col in [
          ("Net Retained Sale", net_p, net_v, "#10B981"),
          ("Stall Rent", sr_p, sr_v, "#EF4444"),
          ("Other Expenses", oth_p, oth_v, "#F97316"),
          ("Discount", disc_p, disc_v, "#F59E0B"),
          ("B2B Returns", ret_p, ret_v, "#EC4899"),
      ]:
        fig_split.add_trace(
            go.Bar(
                y=y_lbls,
                x=p_list,
                name=seg_name,
                orientation="h",
                marker=dict(color=seg_col, line=dict(color="#FFFFFF", width=1.5)),
                customdata=v_list,
                text=[
                    f"{p:.1f}% (₹{v/1e5:.2f}L)"
                    if p >= 14.0
                    else (f"{p:.1f}%" if p >= 6.5 else "")
                    for p, v in zip(p_list, v_list)
                ],
                textposition="inside",
                insidetextanchor="middle",
                textfont=dict(color="#FFFFFF", size=11, family="Plus Jakarta Sans"),
                hovertemplate=f"<b>{seg_name}</b><br>Share: %{{x:.1f}}%<br>Amount: ₹%{{customdata:,.2f}}<extra></extra>",
            )
        )

      _style_fig(
          fig_split,
          height=385,
          margins=dict(l=10, r=14, t=42, b=24),
          hovermode="y unified",
      )
      fig_split.update_layout(
          barmode="stack",
          bargap=0.36,
          legend=dict(
              orientation="h",
              yanchor="bottom",
              y=1.02,
              xanchor="center",
              x=0.5,
              font=dict(size=11, color="#1E293B"),
          ),
      )
      fig_split.update_xaxes(range=[0, 100], ticksuffix="%", showgrid=True, gridcolor="#EEF2F6")
      fig_split.update_yaxes(showgrid=False, tickfont=dict(size=11.5, color="#0F172A"))
      st.plotly_chart(fig_split, use_container_width=True, key="theme_split_bar_hub")
    else:
      st.info("No revenue allocation data for selected filters.")
    _html("</div>")

  # Section 1: Exhibition Sales & Expenses
  _html(f"""
    <div class="sec-header-rev">
        <div class="sec-title">🎪 Section 1: Exhibition Sales & Expenses (Sales: ₹{exh_net:,.0f} | Qty: {exh_qty:,} | Expenses: ₹{exh_exp_tot:,.0f})</div>
        <div class="sec-sub">Monthly Sales vs. Operating Expenses, Expense Categories, City Mix & Event-Wise P&L</div>
    </div>
    """)

  e1_l, e1_r = st.columns([1.45, 1.05])
  with e1_l:
    _html(
        '<div class="card-box"><div class="card-title">📊 Monthly Exhibition Net'
        " Sales vs. Operating Expenses (₹)</div>"
    )
    m_exh_s = (
        p_exh.groupby("Year_Month")["Net_Revenue"].sum().rename("Exh_Sales")
        if not p_exh.empty
        else pd.Series(dtype=float, name="Exh_Sales")
    )
    m_exh_e = (
        p_exp.groupby("Year_Month")["Amount"].sum().rename("Exh_Expenses")
        if not p_exp.empty
        else pd.Series(dtype=float, name="Exh_Expenses")
    )
    m_exh_df = pd.concat([m_exh_s, m_exh_e], axis=1).fillna(0.0).sort_index()
    if not m_exh_df.empty:
      fig_me = go.Figure()
      fig_me.add_trace(
          go.Bar(
              x=m_exh_df.index.tolist(),
              y=m_exh_df["Exh_Sales"],
              name="Exhibition Net Sales (₹)",
              marker=dict(color="#4F46E5", cornerradius=6),
              text=[
                  f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v/1000:.0f}k"
                  for v in m_exh_df["Exh_Sales"]
              ],
              textposition="outside",
              cliponaxis=False,
          )
      )
      fig_me.add_trace(
          go.Bar(
              x=m_exh_df.index.tolist(),
              y=m_exh_df["Exh_Expenses"],
              name="Operating Expenses (₹)",
              marker=dict(color="#EF4444", cornerradius=6),
              text=[
                  f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v/1000:.0f}k"
                  for v in m_exh_df["Exh_Expenses"]
              ],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(
          fig_me,
          height=350,
          margins=dict(l=12, r=12, t=32, b=30),
          hovermode="x unified",
      )
      fig_me.update_layout(barmode="group", bargap=0.25)
      fig_me.update_yaxes(
          range=[0, max(float(m_exh_df.max().max()) * 1.28, 1000.0)]
      )
      st.plotly_chart(fig_me, use_container_width=True, key="exb_m_se_hub")
    else:
      st.info("No monthly exhibition data for selected filters.")
    _html("</div>")

  with e1_r:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Expense Category'
        " Breakdown (₹)</div>"
    )
    if not p_exp.empty:
      cat_df = (
          p_exp.groupby("Expense_Category")["Amount"]
          .sum()
          .reset_index()
          .sort_values("Amount", ascending=False)
      )
      cat_df = cat_df[cat_df["Amount"] > 0]
      if not cat_df.empty:
        st.plotly_chart(
            _make_donut_fig(
                cat_df["Expense_Category"].tolist(),
                cat_df["Amount"].tolist(),
                [
                    "#EF4444",
                    "#F97316",
                    "#F59E0B",
                    "#8B5CF6",
                    "#0EA5E9",
                    "#10B981",
                    "#EC4899",
                    "#64748B",
                ],
                f"<b>₹{exh_exp_tot/1e5:.2f}L</b><br>Expenses",
            ),
            use_container_width=True,
            key="exb_cat_dn_hub",
        )
      else:
        st.info("No positive expense categories.")
    else:
      st.info("No operating expense data available.")
    _html("</div>")

  e2_l, e2_r = st.columns([1.15, 1.35])
  with e2_l:
    _html(
        '<div class="card-box"><div class="card-title">📍 City-Wise Exhibition'
        " Net Sales & Qty</div>"
    )
    if not p_exh.empty:
      city_s = (
          p_exh.groupby("City", as_index=False)
          .agg(Net_Revenue=("Net_Revenue", "sum"), Qty=("Quantity", "sum"))
          .sort_values("Net_Revenue", ascending=True)
      )
      fig_city = go.Figure(
          go.Bar(
              y=city_s["City"],
              x=city_s["Net_Revenue"],
              orientation="h",
              marker=dict(color="#0EA5E9", cornerradius=7),
              text=[
                  f"₹{v/1e5:.2f}L ({int(q):,} qty)"
                  if v >= 100000
                  else f"₹{v:,.0f} ({int(q):,} qty)"
                  for v, q in zip(city_s["Net_Revenue"], city_s["Qty"])
              ],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(
          fig_city,
          height=320,
          margins=dict(l=10, r=95, t=15, b=15),
          showlegend=False,
      )
      fig_city.update_xaxes(
          range=[0, max(float(city_s["Net_Revenue"].max()) * 1.32, 1000.0)]
      )
      st.plotly_chart(fig_city, use_container_width=True, key="exb_city_hub")
    else:
      st.info("No city-wise exhibition sales data.")
    _html("</div>")

  with e2_r:
    _html(
        '<div class="card-box"><div class="card-title">⚖️ Exhibition Event-Wise'
        " P&L (Sales, Qty vs. Expenses)</div>"
    )
    ev_sales = (
        p_exh.groupby("Channel_Name")
        .agg(Net_Sales=("Net_Revenue", "sum"), Sale_Qty=("Quantity", "sum"))
        if not p_exh.empty
        else pd.DataFrame(columns=["Net_Sales", "Sale_Qty"])
    )
    ev_exp = (
        p_exp.groupby("Channel_Name")["Amount"]
        .sum()
        .rename("Operating_Expenses")
        if not p_exp.empty
        else pd.Series(dtype=float, name="Operating_Expenses")
    )
    ev_pnl = (
        ev_sales.join(ev_exp, how="outer")
        .fillna(0.0)
        .reset_index()
        .rename(columns={"index": "Exhibition_Name"})
    )
    ev_pnl["Sale_Qty"] = ev_pnl["Sale_Qty"].astype(int)
    ev_pnl["Net_Profit"] = (
        ev_pnl["Net_Sales"] - ev_pnl["Operating_Expenses"]
    ).round(2)
    ev_pnl["Expense_%"] = np.where(
        ev_pnl["Net_Sales"] > 0,
        (ev_pnl["Operating_Expenses"] / ev_pnl["Net_Sales"] * 100.0).round(1),
        0.0,
    )
    for c_r in ["Net_Sales", "Operating_Expenses"]:
      ev_pnl[c_r] = ev_pnl[c_r].round(2)
    ev_pnl = ev_pnl.sort_values("Net_Sales", ascending=False)
    _safe_dataframe(
        ev_pnl, use_container_width=True, height=320, hide_index=True
    )
    _html("</div>")

  # Section 2: B2B Sales, Returns & Return Audit
  _html(f"""
    <div class="sec-header-exch">
        <div class="sec-title">🏢 Section 2: B2B Sales & Returns Analysis (Sales: ₹{b2b_gross_sale:,.0f} / {b2b_sold_qty:,} Qty | Returns: ₹{b2b_ret_val:,.0f} / {b2b_ret_qty:,} Qty | Net: ₹{b2b_net_sale:,.0f})</div>
        <div class="sec-sub">Monthly B2B Sales vs. Credit Note Returns, Party-Wise Summary & B2B Return Audit</div>
    </div>
    """)

  b1_l, b1_r = st.columns([1.35, 1.15])
  with b1_l:
    _html(
        '<div class="card-box"><div class="card-title">📅 Monthly B2B Taxable'
        " Sales vs. Returns (₹)</div>"
    )
    m_b2b_s = (
        p_b2b_s.groupby("Year_Month")["Taxable_Value"].sum().rename("B2B_Sales")
        if not p_b2b_s.empty
        else pd.Series(dtype=float, name="B2B_Sales")
    )
    m_b2b_r = (
        p_b2b_r.groupby("Year_Month")["Return_Taxable"].sum().rename("B2B_Returns")
        if not p_b2b_r.empty
        else pd.Series(dtype=float, name="B2B_Returns")
    )
    m_b2b_df = pd.concat([m_b2b_s, m_b2b_r], axis=1).fillna(0.0).sort_index()
    if not m_b2b_df.empty:
      fig_mb = go.Figure()
      fig_mb.add_trace(
          go.Bar(
              x=m_b2b_df.index.tolist(),
              y=m_b2b_df["B2B_Sales"],
              name="B2B Sales (₹)",
              marker=dict(color="#10B981", cornerradius=6),
              text=[
                  f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v/1000:.0f}k"
                  for v in m_b2b_df["B2B_Sales"]
              ],
              textposition="outside",
              cliponaxis=False,
          )
      )
      fig_mb.add_trace(
          go.Bar(
              x=m_b2b_df.index.tolist(),
              y=m_b2b_df["B2B_Returns"],
              name="B2B Returns (₹)",
              marker=dict(color="#EF4444", cornerradius=6),
              text=[
                  f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v/1000:.0f}k"
                  for v in m_b2b_df["B2B_Returns"]
              ],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(
          fig_mb,
          height=340,
          margins=dict(l=12, r=12, t=32, b=30),
          hovermode="x unified",
      )
      fig_mb.update_layout(barmode="group", bargap=0.25)
      fig_mb.update_yaxes(
          range=[
              0,
              max(
                  float(
                      max(m_b2b_df["B2B_Sales"].max(), m_b2b_df["B2B_Returns"].max())
                  )
                  * 1.28,
                  1000.0,
              ),
          ]
      )
      st.plotly_chart(fig_mb, use_container_width=True, key="b2b_m_sr_hub")
    else:
      st.info("No B2B sales or return records in selected window.")
    _html("</div>")

  with b1_r:
    _html(
        '<div class="card-box"><div class="card-title">🏢 Party-Wise B2B'
        " Sales, Returns & Net</div>"
    )
    pt_s = (
        p_b2b_s.groupby("Party_Name").agg(
            Sold_Qty=("Quantity", "sum"), Sales_Taxable=("Taxable_Value", "sum")
        )
        if not p_b2b_s.empty
        else pd.DataFrame(columns=["Sold_Qty", "Sales_Taxable"])
    )
    pt_r = (
        p_b2b_r.groupby("Party_Name").agg(
            Ret_Qty=("Return_Qty", "sum"), Return_Taxable=("Return_Taxable", "sum")
        )
        if not p_b2b_r.empty
        else pd.DataFrame(columns=["Ret_Qty", "Return_Taxable"])
    )
    party_tbl = (
        pt_s.join(pt_r, how="outer")
        .fillna(0.0)
        .reset_index()
        .rename(columns={"index": "Party_Name"})
    )
    if not party_tbl.empty:
      party_tbl["Net_B2B"] = (
          party_tbl["Sales_Taxable"] - party_tbl["Return_Taxable"]
      ).round(2)
      party_tbl["Net_Qty"] = (
          (party_tbl["Sold_Qty"] - party_tbl["Ret_Qty"]).round(0).astype(int)
      )
      party_tbl["Return_%"] = np.where(
          party_tbl["Sales_Taxable"] > 0,
          (party_tbl["Return_Taxable"] / party_tbl["Sales_Taxable"] * 100.0).round(
              1
          ),
          0.0,
      )
      for c_r in ["Sales_Taxable", "Return_Taxable"]:
        party_tbl[c_r] = party_tbl[c_r].round(2)
      for c_i in ["Sold_Qty", "Ret_Qty"]:
        party_tbl[c_i] = party_tbl[c_i].astype(int)
      party_tbl = party_tbl.sort_values("Sales_Taxable", ascending=False)
      _safe_dataframe(
          party_tbl, use_container_width=True, height=340, hide_index=True
      )
    else:
      st.info("No party-wise B2B data available.")
    _html("</div>")

  # Section 2B: Customer / Party-Wise B2B Analysis
  _html("""
    <div class="sec-header-rev">
        <div class="sec-title">👥 Section 2B: Customer / Party-Wise B2B Performance Analysis</div>
        <div class="sec-sub">Gross vs. Net Sale, Orders (Invoices) & Return Rate, Top 5 Monthly Trend, Revenue Share & Month × Customer Matrix</div>
    </div>
    """)

  if not p_b2b_s.empty or not p_b2b_r.empty:
    s_grp = (
        p_b2b_s.groupby("Party_Name", as_index=False).agg(
            Invoices=("Voucher_No", "nunique"),
            Sold_Qty=("Quantity", "sum"),
            Taxable_Sale=("Taxable_Value", "sum"),
            Active_Months=("Year_Month", "nunique"),
        )
        if not p_b2b_s.empty
        else pd.DataFrame(
            columns=[
                "Party_Name",
                "Invoices",
                "Sold_Qty",
                "Taxable_Sale",
                "Active_Months",
            ]
        )
    )
    r_grp = (
        p_b2b_r.groupby("Party_Name", as_index=False).agg(
            Credit_Notes=("Voucher_No", "nunique"),
            Ret_Qty=("Return_Qty", "sum"),
            Ret_Taxable=("Return_Taxable", "sum"),
        )
        if not p_b2b_r.empty
        else pd.DataFrame(
            columns=["Party_Name", "Credit_Notes", "Ret_Qty", "Ret_Taxable"]
        )
    )

    cust_b2b = pd.merge(s_grp, r_grp, on="Party_Name", how="outer").fillna(0.0)
    for c_int in [
        "Invoices",
        "Sold_Qty",
        "Active_Months",
        "Credit_Notes",
        "Ret_Qty",
    ]:
      cust_b2b[c_int] = cust_b2b[c_int].round(0).astype(int)

    tot_b2b_sale_all = float(cust_b2b["Taxable_Sale"].sum())
    cust_b2b["Net_Sale"] = (
        cust_b2b["Taxable_Sale"] - cust_b2b["Ret_Taxable"]
    ).round(2)
    cust_b2b["Avg_Invoice_Val"] = np.where(
        cust_b2b["Invoices"] > 0,
        (cust_b2b["Taxable_Sale"] / cust_b2b["Invoices"]).round(0),
        0.0,
    )
    cust_b2b["Sale_Share_%"] = np.where(
        tot_b2b_sale_all > 0,
        (cust_b2b["Taxable_Sale"] / tot_b2b_sale_all * 100.0).round(1),
        0.0,
    )
    cust_b2b["Return_%"] = np.where(
        cust_b2b["Taxable_Sale"] > 0,
        (cust_b2b["Ret_Taxable"] / cust_b2b["Taxable_Sale"] * 100.0).round(1),
        0.0,
    )
    cust_b2b["Taxable_Sale"] = cust_b2b["Taxable_Sale"].round(2)
    cust_b2b["Ret_Taxable"] = cust_b2b["Ret_Taxable"].round(2)
    cust_b2b = cust_b2b.sort_values("Taxable_Sale", ascending=False).reset_index(
        drop=True
    )

    c2b_top_l, c2b_top_r = st.columns([1.25, 1.0])
    with c2b_top_l:
      _html(
          '<div class="card-box"><div class="card-title">1. Gross vs. Net'
          " Taxable Sale by Party (₹)</div>"
      )
      c_bar = cust_b2b.iloc[::-1]
      fig_cb = go.Figure()
      fig_cb.add_trace(
          go.Bar(
              y=c_bar["Party_Name"],
              x=c_bar["Taxable_Sale"],
              name="Gross Taxable Sale (₹)",
              orientation="h",
              marker=dict(color="#4F46E5", cornerradius=5),
          )
      )
      fig_cb.add_trace(
          go.Bar(
              y=c_bar["Party_Name"],
              x=c_bar["Net_Sale"],
              name="Net Sale After Return (₹)",
              orientation="h",
              marker=dict(color="#10B981", cornerradius=5),
          )
      )
      _style_fig(
          fig_cb,
          height=350,
          margins=dict(l=10, r=20, t=28, b=20),
          hovermode="y unified",
      )
      fig_cb.update_layout(barmode="group", bargap=0.22)
      st.plotly_chart(fig_cb, use_container_width=True, key="b2b_cust_gn_hub")
      _html("</div>")

    with c2b_top_r:
      _html(
          '<div class="card-box"><div class="card-title">2. Return % &'
          " Invoices (Avg Order Value)</div>"
      )
      c_ret = cust_b2b.iloc[::-1]
      ret_bar_cols = [
          "#EF4444" if r >= 25.0 else ("#F59E0B" if r >= 12.0 else "#0EA5E9")
          for r in c_ret["Return_%"]
      ]
      fig_cr = go.Figure(
          go.Bar(
              y=[
                  f"{p} ({int(inv)} Inv)"
                  for p, inv in zip(c_ret["Party_Name"], c_ret["Invoices"])
              ],
              x=c_ret["Return_%"],
              orientation="h",
              marker=dict(color=ret_bar_cols, cornerradius=6),
              text=[
                  f"{r:.1f}% (Avg ₹{avg:,.0f})"
                  for r, avg in zip(c_ret["Return_%"], c_ret["Avg_Invoice_Val"])
              ],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(
          fig_cr,
          height=350,
          margins=dict(l=10, r=115, t=20, b=20),
          showlegend=False,
      )
      fig_cr.update_xaxes(
          range=[0, max(float(c_ret["Return_%"].max()) * 1.45, 45.0)],
          ticksuffix="%",
      )
      st.plotly_chart(fig_cr, use_container_width=True, key="b2b_cust_ret_hub")
      _html("</div>")

    c2b_bot_l, c2b_bot_r = st.columns([1.25, 1.0])
    with c2b_bot_l:
      _html(
          '<div class="card-box"><div class="card-title">3. Monthly B2B Sale'
          " Trend (Top 5 Parties)</div>"
      )
      if not p_b2b_s.empty:
        piv_m = p_b2b_s.pivot_table(
            index="Party_Name",
            columns="Year_Month",
            values="Taxable_Value",
            aggfunc="sum",
            fill_value=0.0,
        ).sort_index(axis=1)
        top5_pt = cust_b2b.head(5)["Party_Name"].tolist()
        p5_cols = ["#4F46E5", "#0EA5E9", "#10B981", "#F59E0B", "#EC4899"]
        fig_p5 = go.Figure()
        for idx_p, pt_nm in enumerate(top5_pt):
          if pt_nm in piv_m.index:
            fig_p5.add_trace(
                go.Bar(
                    x=piv_m.columns.tolist(),
                    y=piv_m.loc[pt_nm].to_numpy(dtype=float),
                    name=pt_nm,
                    marker=dict(color=p5_cols[idx_p % len(p5_cols)]),
                )
            )
        _style_fig(
            fig_p5,
            height=360,
            margins=dict(l=12, r=12, t=35, b=25),
            hovermode="x unified",
        )
        fig_p5.update_layout(barmode="stack")
        st.plotly_chart(fig_p5, use_container_width=True, key="b2b_top5_m_hub")
      else:
        st.info("No monthly B2B sales trend data.")
      _html("</div>")

    with c2b_bot_r:
      _html(
          '<div class="card-box"><div class="card-title">4. Revenue Share by'
          " B2B Customer</div>"
      )
      pos_cust = cust_b2b[cust_b2b["Taxable_Sale"] > 0]
      if not pos_cust.empty:
        st.plotly_chart(
            _make_donut_fig(
                pos_cust["Party_Name"].tolist(),
                pos_cust["Taxable_Sale"].tolist(),
                [
                    "#4F46E5",
                    "#0EA5E9",
                    "#10B981",
                    "#F59E0B",
                    "#EC4899",
                    "#8B5CF6",
                    "#14B8A6",
                ],
                f"<b>₹{tot_b2b_sale_all/1e5:.2f}L</b><br>Gross B2B",
            ),
            use_container_width=True,
            key="b2b_cust_share_hub",
        )
      else:
        st.info("No B2B customer share data.")
      _html("</div>")

    _html(
        '<div class="card-box"><div class="card-title">📋 Customer /'
        " Party-Wise B2B Scorecard & Month × Customer Matrix</div>"
    )
    _safe_dataframe(
        cust_b2b[[
            "Party_Name",
            "Invoices",
            "Sold_Qty",
            "Taxable_Sale",
            "Sale_Share_%",
            "Avg_Invoice_Val",
            "Credit_Notes",
            "Ret_Qty",
            "Ret_Taxable",
            "Net_Sale",
            "Return_%",
            "Active_Months",
        ]],
        use_container_width=True,
        height=260,
        hide_index=True,
    )
    if not p_b2b_s.empty:
      st.markdown("**🗓️ Month × Customer B2B Taxable Sale Matrix (₹)**")
      piv_party_m = (
          p_b2b_s.pivot_table(
              index="Party_Name",
              columns="Year_Month",
              values="Taxable_Value",
              aggfunc="sum",
              fill_value=0.0,
          )
          .round(2)
          .reset_index()
      )
      _safe_dataframe(
          piv_party_m, use_container_width=True, height=220, hide_index=True
      )
    _html("</div>")
  else:
    cust_b2b = pd.DataFrame()
    st.info("No customer-wise B2B data for selected filters.")

  _html(
      '<div class="card-box"><div class="card-title">🔍 B2B Return Audit'
      " Details</div>"
  )
  if not p_b2b_aud.empty:
    aud_cols = [
        c
        for c in [
            "Date",
            "Party_Name",
            "Voucher_No",
            "Ref_Invoice_No",
            "SKU",
            "Ret_Qty_Abs",
            "Matched_Invoice_Sold_Qty",
            "Party_Total_Sold_Qty",
            "Ret_Val_Abs",
            "Audit_Status",
        ]
        if c in p_b2b_aud.columns
    ]
    _safe_dataframe(
        p_b2b_aud.sort_values("Date_dt", ascending=False)[aud_cols],
        use_container_width=True,
        height=260,
        hide_index=True,
    )
  else:
    st.info("No B2B return audit entries in selected range.")
  _html("</div>")

  # Section 3: Top SKUs & Download
  _html("""
    <div class="sec-header-ctrl">
        <div class="sec-title">🏆 Section 3: Top SKUs & Excel Export</div>
        <div class="sec-sub">Exhibition & B2B Top SKUs + Full Cleaned Multi-Sheet Workbook Export</div>
    </div>
    """)
  s3_l, s3_r = st.columns(2)
  with s3_l:
    _html(
        '<div class="card-box"><div class="card-title">🎪 Top 10 Exhibition'
        " SKUs</div>"
    )
    if not p_exh.empty:
      top_exh_sku = (
          p_exh[p_exh["SKU_Clean"].str.upper() != "UNKNOWN"]
          .groupby("SKU_Clean", as_index=False)
          .agg(Qty=("Quantity", "sum"), Net_Revenue=("Net_Revenue", "sum"))
          .sort_values("Net_Revenue", ascending=False)
          .head(10)
      )
      top_exh_sku["Qty"] = top_exh_sku["Qty"].astype(int)
      top_exh_sku["Net_Revenue"] = top_exh_sku["Net_Revenue"].round(2)
      _safe_dataframe(
          top_exh_sku, use_container_width=True, height=240, hide_index=True
      )
    else:
      st.info("No Exhibition SKU data.")
    _html("</div>")

  with s3_r:
    _html(
        '<div class="card-box"><div class="card-title">🏢 Top 10 B2B'
        " Wholesale SKUs</div>"
    )
    if not p_b2b_s.empty:
      top_b2b_sku = (
          p_b2b_s[p_b2b_s["SKU_Clean"].str.upper() != "UNKNOWN"]
          .groupby(["SKU", "SKU_Clean"], as_index=False)
          .agg(Sold_Qty=("Quantity", "sum"), Sales_Taxable=("Taxable_Value", "sum"))
          .sort_values("Sales_Taxable", ascending=False)
          .head(10)
      )
      top_b2b_sku["Sold_Qty"] = top_b2b_sku["Sold_Qty"].astype(int)
      top_b2b_sku["Sales_Taxable"] = top_b2b_sku["Sales_Taxable"].round(2)
      _safe_dataframe(
          top_b2b_sku, use_container_width=True, height=240, hide_index=True
      )
    else:
      st.info("No B2B SKU data.")
    _html("</div>")

  st.download_button(
      label="📊 Download Complete Exhibition + B2B Report (Excel)",
      data=_to_excel_bytes({
          "Exhibition_Event_PnL": ev_pnl,
          "Exhibition_Sales": p_exh,
          "Exhibition_Expenses": p_exp,
          "B2B_Customer_Scorecard": cust_b2b,
          "B2B_Sales": p_b2b_s,
          "B2B_Returns_Dedup": p_b2b_r,
          "B2B_Return_Audit": p_b2b_aud,
      }),
      file_name=f"arth_life_exhibition_b2b_full_{start_date}_{end_date}.xlsx",
      mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      key="dl_exb_hub_full_excel",
  )


# ==============================================================================
# 10. INDIVIDUAL & COMBINED PAGE ROUTER
# ==============================================================================
page_now = st.session_state["active_page"]
if page_now == "🌐 All Channels Combined":
  render_combined_channels_page()
elif page_now == "📊 Daily Analysis":
  render_daily_page()
elif page_now == "👗 Shopify Analysis":
  render_shopify_page()
elif page_now == "🔮 Shopify Forecast":
  render_shopify_forecast_page()
elif page_now == "🛍️ Myntra Analysis":
  render_myntra_page()
elif page_now == "💄 Nykaa Analysis":
  render_nykaa_page()
elif page_now == "🎪 Exhibition & B2B":
  render_exhibition_b2b_page()
