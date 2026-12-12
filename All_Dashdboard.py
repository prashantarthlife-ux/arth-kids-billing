import base64
import datetime
import glob
import io
import os
import re
import shutil
import tempfile
import urllib.request
import uuid
import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st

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
      clickmode="event+select",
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
# 2. SHARED HELPERS, LOGO LOADER & CROSS-FILTER ENGINE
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
      clickmode="event+select",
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


# --- Interactive Cross-Filter Helpers ---
def _extract_click_val(event, axis: str = "x"):
  """Extract clicked category/date label from a Streamlit Plotly selection event."""
  if not event:
    return None
  sel = getattr(event, "selection", None)
  if sel is None and isinstance(event, dict):
    sel = event.get("selection", {})
  points = (
      sel.get("points", [])
      if isinstance(sel, dict)
      else getattr(sel, "points", [])
  )
  if not points:
    return None
  p0 = points[0]
  if isinstance(p0, dict):
    val = p0.get(axis) or p0.get("label") or p0.get("x") or p0.get("y")
  else:
    val = (
        getattr(p0, axis, None)
        or getattr(p0, "label", None)
        or getattr(p0, "x", None)
        or getattr(p0, "y", None)
    )
  return str(val).strip() if val is not None and str(val).strip() != "" else None


def _update_cross_filter(page_key: str, field: str, clicked_val):
  """Set or toggle cross-filter in session_state when a chart point/slice is clicked."""
  if not clicked_val:
    return
  state_key = f"_xf_{page_key}"
  cur = st.session_state.get(state_key)
  new_val = (field, clicked_val)
  if cur == new_val:
    del st.session_state[state_key]
    st.rerun()
  elif cur != new_val:
    st.session_state[state_key] = new_val
    st.rerun()


def _render_cross_filter_bar(page_key: str, label_map: dict = None):
  """Show an active cross-filter banner with a Clear button."""
  state_key = f"_xf_{page_key}"
  active = st.session_state.get(state_key)
  if not active:
    return None
  field, val = active
  nice_field = (label_map or {}).get(field, field)
  b_l, b_r = st.columns([4.2, 0.8])
  with b_l:
    _html(
        '<div style="background:#EEF2FF; border:1px solid #818CF8;'
        ' border-radius:12px; padding:8px 14px; margin-bottom:10px;'
        ' font-size:13px; color:#1E1B4B; font-weight:600;">'
        f"🎯 Active Chart Cross-Filter: <b>{nice_field} = {val}</b> "
        '<span style="color:#64748B; font-weight:400;">(Click same bar/slice'
        " to toggle off, click another to switch, or click Clear)</span></div>"
    )
  with b_r:
    if st.button(
        "✖ Clear Filter", key=f"clr_xf_{page_key}", use_container_width=True
    ):
      del st.session_state[state_key]
      st.rerun()
  return active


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
          hovermode="closest",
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
  m_start = max(p.start_time.date(), min_d)
  m_end = min(p.end_time.date(), max_d)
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
def load_exhibition_b2b_data(file_src):
  """Load and clean Combined_Sales_SKU_Wise and Expenses_Data sheets."""
  if file_src is None:
    return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

  if hasattr(file_src, "seek"):
    file_src.seek(0)
  xls = pd.ExcelFile(file_src)

  sales_sh = (
      "Combined_Sales_SKU_Wise"
      if "Combined_Sales_SKU_Wise" in xls.sheet_names
      else xls.sheet_names[0]
  )
  exp_sh = (
      "Expenses_Data"
      if "Expenses_Data" in xls.sheet_names
      else (xls.sheet_names[1] if len(xls.sheet_names) > 1 else None)
  )

  sales = pd.read_excel(xls, sheet_name=sales_sh).copy()
  sales["Date_dt"] = pd.to_datetime(sales.get("Date"), errors="coerce")
  for c in ["Quantity", "Rate", "Total_Amount", "Discount", "Net_Revenue"]:
    if c in sales.columns:
      sales[c] = _to_num(sales[c])
    else:
      sales[c] = 0.0

  for col_txt, default_val in [
      ("Sale_Type", "Unknown"),
      ("Channel_Name", "Unknown"),
      ("City", "Unknown"),
      ("Buyer_Seller_Name", "Unknown"),
      ("SKU_Clean", "UNKNOWN"),
      ("Payment_Method", "Unspecified"),
      ("Bill_Or_Voucher_No", ""),
  ]:
    if col_txt in sales.columns:
      sales[col_txt] = (
          sales[col_txt]
          .fillna(default_val)
          .astype(str)
          .str.strip()
          .replace("", default_val)
      )
    else:
      sales[col_txt] = default_val

  bad_pm = sales["Payment_Method"].str.lower().str.contains(
      "skip|cancel|page missing", na=False
  )
  sales = sales[
      (~bad_pm) & ((sales["Net_Revenue"] > 0) | (sales["Total_Amount"] > 0))
  ].copy()
  sales["Year_Month"] = sales["Date_dt"].dt.to_period("M").astype(str)

  if exp_sh:
    exp_raw = pd.read_excel(xls, sheet_name=exp_sh).copy()
    if "`" in exp_raw.columns and "Channel_Name" not in exp_raw.columns:
      exp_raw = exp_raw.rename(columns={"`": "Channel_Name"})
    exp_raw["Date_dt"] = pd.to_datetime(exp_raw.get("Date"), errors="coerce")
    exp_raw["Amount"] = _to_num(exp_raw.get("Amount", 0))
    for col_txt, default_val in [
        ("Channel_Name", "Unknown"),
        ("City", "Unknown"),
        ("Expense_Category", "Other"),
        ("Payment_Mode", "Unspecified"),
    ]:
      if col_txt in exp_raw.columns:
        exp_raw[col_txt] = (
            exp_raw[col_txt]
            .fillna(default_val)
            .astype(str)
            .str.strip()
            .replace("", default_val)
        )
      else:
        exp_raw[col_txt] = default_val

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
    exp_op = exp_raw[~cat_upper.isin(summary_tokens)].copy()
    exp_summary = exp_raw[cat_upper.isin(summary_tokens)].copy()
  else:
    exp_op = pd.DataFrame()
    exp_summary = pd.DataFrame()

  return sales, exp_op, exp_summary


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
):
  """Compute Exhibition or B2B totals & daily series for the All Channels Combined hub."""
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
      "orders_created": 0,
      "orders_dispatched": 0,
      "delivered_orders": 0,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": empty_daily,
  }
  if df_sales is None or df_sales.empty or "Date_dt" not in df_sales.columns:
    return empty_res

  sub = df_sales[
      (df_sales["Sale_Type"] == sale_type)
      & (df_sales["Date_dt"].dt.date >= start_date)
      & (df_sales["Date_dt"].dt.date <= end_date)
  ].copy()
  if sub.empty:
    return empty_res

  sub["_d"] = sub["Date_dt"].dt.date
  uid_s = (
      sub["Unique_ID"].astype(str).str.strip()
      if "Unique_ID" in sub.columns
      else pd.Series([""] * len(sub), index=sub.index)
  )
  bill_s = sub["Bill_Or_Voucher_No"].astype(str).str.strip()
  sub["_bill_key"] = np.where(
      bill_s != "", uid_s + "|" + bill_s, sub.index.astype(str)
  )

  gross_rev = float(sub["Total_Amount"].sum())
  net_rev = float(sub["Net_Revenue"].sum())
  ord_cnt = int(sub["_bill_key"].nunique())

  daily = (
      sub.groupby("_d")
      .agg(
          Gross_Revenue=("Total_Amount", "sum"),
          Net_Revenue=("Net_Revenue", "sum"),
          Orders_Created=("_bill_key", "nunique"),
      )
      .reset_index()
      .rename(columns={"_d": "Date"})
  )
  daily["Orders_Dispatched"] = daily["Orders_Created"].astype(int)
  daily["Delivered_Orders"] = daily["Orders_Created"].astype(int)
  daily["Return_RTO_Orders"] = 0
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
      "return_amt": 0.0,
      "orders_created": ord_cnt,
      "orders_dispatched": ord_cnt,
      "delivered_orders": ord_cnt,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": daily,
  }


# ==============================================================================
# 5. CONNECT GITHUB FILES & NAVIGATION
# ==============================================================================
DASHBOARD_PAGES = [
    "🌐 All Channels Combined",
    "📊 Daily Analysis",
    "👗 Shopify Analysis",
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
    [EXHIB_B2B_DEFAULT_NAME],
    ["*Exhibition*B2B*.xlsx", "*Exhibition*.xlsx"],
    EXHIB_B2B_DEFAULT_NAME,
    keyword_tokens=["exhibition", "b2b"],
    uploaded_obj=sb_up_exhib,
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
            <div class="hub-brand-sub">Interactive Cross-Filtered Dashboards Across Shopify, Myntra, Nykaa, Exhibition & B2B</div>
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
# 6. PAGE 0: ALL CHANNELS COMBINED (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_combined_channels_page():
  """Combine Shopify, Myntra, Nykaa, Exhibition & B2B with interactive chart cross-filtering."""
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
  df_exhib_sales, df_exhib_exp, _ = (
      load_exhibition_b2b_data(exhib_src)
      if exhib_src is not None
      else (pd.DataFrame(), pd.DataFrame(), pd.DataFrame())
  )

  date_bounds = []
  for df_tmp, col_tmp in [
      (df_orders, "Order_Date_dt"),
      (df_myntra, "order_date_dt"),
      (df_nykaa, "Order_Date_dt"),
      (df_exhib_sales, "Date_dt"),
  ]:
    if not df_tmp.empty and col_tmp in df_tmp.columns:
      s_dt = df_tmp[col_tmp].dropna()
      if not s_dt.empty:
        date_bounds.extend([s_dt.min().date(), s_dt.max().date()])

  if not date_bounds:
    st.warning("No connected data found across channels.")
    return

  min_d, max_d = min(date_bounds), max(date_bounds)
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
                <div class="exec-sub">Click any Channel bar, Donut slice, or Daily bar to cross-filter KPIs, charts & tables</div>
            </div>
        </div>
        <div class="exec-pill">🌐 Combined Window: {disp_c_start.strftime('%d %b %Y')} — {disp_c_end.strftime('%d %b %Y')}</div>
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
    p_e, p_s = max_d, max(min_d, max_d - datetime.timedelta(days=6))
  elif preset_comb == "Last 30 Days":
    p_e, p_s = max_d, max(min_d, max_d - datetime.timedelta(days=29))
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

  xf = _render_cross_filter_bar(
      "comb", {"channel": "Channel", "date_lbl": "Date"}
  )
  eff_channels = sel_channels
  if xf and xf[0] == "channel" and xf[1] in all_channel_opts:
    eff_channels = [xf[1]]

  cur_map = {
      "Shopify": _compute_shopify_window_summary(
          df_orders, df_disp, df_rev, start_date, end_date
      ),
      "Myntra": _compute_myntra_window_summary(df_myntra, start_date, end_date),
      "Nykaa": _compute_nykaa_window_summary(df_nykaa, start_date, end_date),
      "Exhibition": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "Exhibition", start_date, end_date
      ),
      "B2B": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "B2B", start_date, end_date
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
          df_exhib_sales, "Exhibition", prev_start, prev_end
      ),
      "B2B": _compute_exhibition_b2b_window_summary(
          df_exhib_sales, "B2B", prev_start, prev_end
      ),
  }

  active_cur = []
  for ch in eff_channels:
    item = dict(cur_map[ch])
    d_df = item["daily"].copy()
    if xf and xf[0] == "date_lbl" and not d_df.empty:
      d_df["_lbl"] = pd.to_datetime(d_df["Date"]).dt.strftime("%d %b")
      d_df = d_df[d_df["_lbl"] == xf[1]].drop(columns=["_lbl"])
      item["daily"] = d_df
      item["gross_rev"] = float(d_df["Gross_Revenue"].sum())
      item["net_rev"] = float(d_df["Net_Revenue"].sum())
      item["orders_created"] = int(d_df["Orders_Created"].sum())
      item["orders_dispatched"] = int(d_df["Orders_Dispatched"].sum())
      item["delivered_orders"] = int(d_df["Delivered_Orders"].sum())
      item["rto_return_orders"] = int(d_df["Return_RTO_Orders"].sum())
    active_cur.append(item)

  active_prv = [prv_map[ch] for ch in eff_channels]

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
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Combined Gross'
        f' Revenue</div><div class="kpi-val">₹{tot_gross_rev:,.2f}</div><span'
        ' class="kpi-tag" style="background:#EEF2FF;'
        f' color:#4F46E5;">{_fmt_period_delta(tot_gross_rev, prv_gross_rev,'
        ' is_currency=True)}</span></div><div class="kpi-ico"'
        ' style="background:#EEF2FF;">💰</div></div>'
    )
  with k2:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Combined Net'
        f' Revenue</div><div class="kpi-val">₹{tot_net_rev:,.2f}</div><span'
        ' class="kpi-tag" style="background:#ECFDF5;'
        f' color:#059669;">{net_retention_pct:.1f}% Retained ·'
        f" {_fmt_period_delta(tot_net_rev, prv_net_rev,"
        ' is_currency=True)}</span></div><div class="kpi-ico"'
        ' style="background:#ECFDF5;">📈</div></div>'
    )
  with k3:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Total Orders'
        f' Created</div><div class="kpi-val">{tot_ord_created:,}</div><span'
        ' class="kpi-tag" style="background:#F5F3FF;'
        f' color:#7C3AED;">{_fmt_period_delta(tot_ord_created,'
        f" prv_ord_created)} · AOV: ₹{combined_aov:,.0f}</span></div><div"
        ' class="kpi-ico" style="background:#F5F3FF;">🛍️</div></div>'
    )
  with k4:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Total Orders'
        ' Dispatched</div><div'
        f' class="kpi-val">{tot_ord_dispatched:,}</div><span class="kpi-tag"'
        ' style="background:#ECFEFF;'
        f' color:#0891B2;">{dispatch_rate_pct:.1f}% Dispatch Rate ·'
        f" {_fmt_period_delta(tot_ord_dispatched,"
        ' prv_ord_dispatched)}</span></div><div class="kpi-ico"'
        ' style="background:#ECFEFF;">📦</div></div>'
    )
  with k5:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Delivered & Return'
        f' Impact</div><div class="kpi-val">{tot_ord_delivered:,}'
        ' Deliv</div><span class="kpi-tag" style="background:#FEF2F2;'
        f' color:#DC2626;">RTO/Ret: {tot_rto_ret_ord:,} (₹{tot_ret_amt:,.0f})'
        f' · Exch: {tot_exch_ord:,}</span></div><div class="kpi-ico"'
        ' style="background:#FEF2F2;">🚚</div></div>'
    )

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

  ch_rows = [
      {
          "Channel": x["channel"],
          "Gross_Revenue_INR": round(x["gross_rev"], 2),
          "Return_RTO_Deduction_INR": round(x["return_amt"], 2),
          "Net_Revenue_INR": round(x["net_rev"], 2),
          "Net_Retention_%": round(
              (x["net_rev"] / x["gross_rev"] * 100.0)
              if x["gross_rev"] > 0
              else 0.0,
              1,
          ),
          "Orders_Created": int(x["orders_created"]),
          "Orders_Dispatched": int(x["orders_dispatched"]),
          "Dispatch_Rate_%": round(
              (x["orders_dispatched"] / x["orders_created"] * 100.0)
              if x["orders_created"] > 0
              else 0.0,
              1,
          ),
          "Delivered_Orders": int(x["delivered_orders"]),
          "RTO_Return_Orders": int(x["rto_return_orders"]),
          "Exchange_Orders": int(x["exchange_orders"]),
          "AOV_INR": round(
              (x["gross_rev"] / x["orders_created"])
              if x["orders_created"] > 0
              else 0.0,
              0,
          ),
      }
      for x in active_cur
  ]
  ch_summary_df = pd.DataFrame(ch_rows)

  offline_channels_selected = bool(
      {"Exhibition", "B2B"}.intersection(eff_channels)
  )
  total_operating_expenses = 0.0
  expenses_loaded = False
  if (
      offline_channels_selected
      and not df_exhib_exp.empty
      and "Date_dt" in df_exhib_exp.columns
  ):
    expense_period = df_exhib_exp[
        df_exhib_exp["Date_dt"].notna()
        & (df_exhib_exp["Date_dt"].dt.date >= start_date)
        & (df_exhib_exp["Date_dt"].dt.date <= end_date)
    ]
    total_operating_expenses = float(expense_period["Amount"].sum())
    expenses_loaded = True

  r_col1, r_col2 = st.columns([1.65, 1.15])
  with r_col1:
    _html(
        '<div class="card-box"><div class="card-title">📊 Daily Gross vs. Net'
        " Revenue (Click any day bar to filter)</div>"
    )
    fig_gn = make_subplots(specs=[[{"secondary_y": True}]])
    fig_gn.add_trace(
        go.Bar(
            x=daily_agg["Date_Label"],
            y=daily_agg["Gross_Revenue"],
            name="Gross Revenue (₹)",
            marker=dict(color="#6366F1", cornerradius=5),
            opacity=0.88,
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
        ),
        secondary_y=True,
    )
    max_gn_y = max(float(daily_agg["Gross_Revenue"].max()) * 1.25, 100.0)
    _style_fig(
        fig_gn,
        height=395,
        margins=dict(l=14, r=14, t=36, b=55),
        hovermode="closest",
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
    ev_gn = st.plotly_chart(
        fig_gn,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="comb_daily_gn_chart",
    )
    _update_cross_filter("comb", "date_lbl", _extract_click_val(ev_gn, "x"))
    _html("</div>")

  with r_col2:
    _html(
        '<div class="card-box"><div class="card-title">🏪 Channel-Wise Gross'
        " vs. Net Revenue (Click channel bar)</div>"
    )
    fig_ch_gn = go.Figure()
    fig_ch_gn.add_trace(
        go.Bar(
            x=ch_summary_df["Channel"],
            y=ch_summary_df["Gross_Revenue_INR"],
            name="Gross Revenue (₹)",
            marker=dict(color="#4F46E5", cornerradius=7),
            text=[
                f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v:,.0f}"
                for v in ch_summary_df["Gross_Revenue_INR"]
            ],
            textposition="outside",
            cliponaxis=False,
        )
    )
    fig_ch_gn.add_trace(
        go.Bar(
            x=ch_summary_df["Channel"],
            y=ch_summary_df["Net_Revenue_INR"],
            name="Net Revenue (₹)",
            marker=dict(color="#10B981", cornerradius=7),
            text=[
                f"₹{v/1e5:.2f}L" if v >= 100000 else f"₹{v:,.0f}"
                for v in ch_summary_df["Net_Revenue_INR"]
            ],
            textposition="outside",
            cliponaxis=False,
        )
    )
    if offline_channels_selected and expenses_loaded:
      fig_ch_gn.add_trace(
          go.Bar(
              x=["Total Expenses"],
              y=[total_operating_expenses],
              name="Total Expenses",
              marker=dict(color="#EF4444", cornerradius=7),
              text=[f"₹{total_operating_expenses:,.0f}"],
              textposition="outside",
              cliponaxis=False,
          )
      )
    max_ch_rev = max(
        float(ch_summary_df["Gross_Revenue_INR"].max()) * 1.28,
        total_operating_expenses * 1.28,
        100.0,
    )
    _style_fig(
        fig_ch_gn,
        height=395,
        margins=dict(l=12, r=12, t=36, b=30),
        hovermode="closest",
    )
    fig_ch_gn.update_layout(barmode="group", bargap=0.28)
    fig_ch_gn.update_yaxes(range=[0, max_ch_rev])
    ev_ch_gn = st.plotly_chart(
        fig_ch_gn,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="comb_ch_gn_chart",
    )
    clicked_ch = _extract_click_val(ev_ch_gn, "x")
    if clicked_ch in all_channel_opts:
      _update_cross_filter("comb", "channel", clicked_ch)
    _html("</div>")

  o_col1, o_col2 = st.columns([1.65, 1.15])
  with o_col1:
    _html(
        '<div class="card-box"><div class="card-title">📅 Daily Orders'
        " Created vs. Dispatched (Click day bar)</div>"
    )
    fig_od = make_subplots(specs=[[{"secondary_y": True}]])
    fig_od.add_trace(
        go.Bar(
            x=daily_agg["Date_Label"],
            y=daily_agg["Orders_Created"],
            name="Orders Created",
            marker=dict(color="#7C3AED", cornerradius=5),
            opacity=0.88,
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
        ),
        secondary_y=True,
    )
    max_od_y = (
        max(
            float(
                max(
                    daily_agg["Orders_Created"].max(),
                    daily_agg["Orders_Dispatched"].max(),
                )
            )
            * 1.28,
            5.0,
        )
        if not daily_agg.empty
        else 5.0
    )
    _style_fig(
        fig_od,
        height=395,
        margins=dict(l=14, r=14, t=36, b=55),
        hovermode="closest",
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
    ev_od = st.plotly_chart(
        fig_od,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="comb_daily_od_chart",
    )
    _update_cross_filter("comb", "date_lbl", _extract_click_val(ev_od, "x"))
    _html("</div>")

  with o_col2:
    _html(
        '<div class="card-box"><div class="card-title">🚚 Channel-Wise'
        " Created, Dispatched & Delivered (Click channel)</div>"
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
        hovermode="closest",
    )
    fig_ch_od.update_layout(barmode="group", bargap=0.22)
    fig_ch_od.update_yaxes(range=[0, max_ch_ord])
    ev_ch_od = st.plotly_chart(
        fig_ch_od,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="comb_ch_od_chart",
    )
    clicked_ch2 = _extract_click_val(ev_ch_od, "x")
    if clicked_ch2 in all_channel_opts:
      _update_cross_filter("comb", "channel", clicked_ch2)
    _html("</div>")

  d_col1, d_col2, d_col3 = st.columns([1.0, 1.0, 1.45])
  ch_colors = ["#4F46E5", "#EC4899", "#F59E0B", "#10B981", "#0EA5E9"]
  with d_col1:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Net Revenue Share'
        " (Click slice)</div>"
    )
    if tot_net_rev > 0:
      ev_dn1 = st.plotly_chart(
          _make_donut_fig(
              ch_summary_df["Channel"].tolist(),
              ch_summary_df["Net_Revenue_INR"].tolist(),
              ch_colors,
              f"<b>₹{tot_net_rev/1e5:.2f}L</b><br>Net Rev",
          ),
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="comb_net_donut",
      )
      _update_cross_filter("comb", "channel", _extract_click_val(ev_dn1, "label"))
    _html("</div>")

  with d_col2:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Created Orders Share'
        " (Click slice)</div>"
    )
    if tot_ord_created > 0:
      ev_dn2 = st.plotly_chart(
          _make_donut_fig(
              ch_summary_df["Channel"].tolist(),
              ch_summary_df["Orders_Created"].tolist(),
              ch_colors,
              f"<b>{tot_ord_created:,}</b><br>Orders",
          ),
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="comb_ord_donut",
      )
      _update_cross_filter("comb", "channel", _extract_click_val(ev_dn2, "label"))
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
# 7. PAGE 1: DAILY ANALYSIS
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
        fig_oc,
        height=275,
        margins=dict(l=8, r=8, t=28, b=6),
        hovermode="closest",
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
        hovermode="closest",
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
        hovermode="closest",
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
      "#EF4444", "#F97316", "#F59E0B", "#8B5CF6",
      "#0EA5E9", "#10B981", "#EC4899", "#64748B",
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
          hovermode="closest",
      )
      fig_rto_st.update_layout(barmode="stack")
      st.plotly_chart(
          fig_rto_st, use_container_width=True, key="daily_rto_status_chart"
      )

      rto_full_cols = [
          c
          for c in [
              "Base_Order_ID", "Order_ID", "Dispatch_Date", "Order_Date",
              "Customer_Name", "Carrier", "Tracking_Number", "Shipment_Status",
              "Amount", "Order_Notes",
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
    else:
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
          hovermode="closest",
      )
      fig_ex_st.update_layout(barmode="stack")
      st.plotly_chart(
          fig_ex_st, use_container_width=True, key="daily_ex_status_chart"
      )

      prio_ex_7d = [
          c
          for c in [
              "Order_Created_Date", "Base_Order_ID", "Order_ID",
              "Pickup_Date", "Reverse_Status", "Amount",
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
    else:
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
        "RETURNED_TO_ORIGIN", "RETURNING_TO_ORIGIN",
        "RTO Delivered", "Set RTO",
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
            "Base_Order_ID", "Order_Date", "Customer_Name",
            "Financial_Status", "Fulfillment_Status", "Order_Total", "Order_Notes",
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
# 8. PAGE 2: SHOPIFY ANALYSIS (INTERACTIVE CROSS-FILTER)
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
                <div class="exec-sub">Click any Daily bar, RTO slice, Region/State bar, Exchange slice, or Age Group bar to cross-filter</div>
            </div>
        </div>
        <div class="exec-pill">📅 Created: {disp_start.strftime('%d %b %Y')} — {disp_end.strftime('%d %b %Y')}</div>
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

  disp_base_col = _find_col(df_disp, ["Base_Order_ID", "Order_ID"])
  xf_shp = _render_cross_filter_bar(
      "shp",
      {
          "date_lbl": "Order Date",
          "rto_status": "RTO Status",
          "geo": "Region / State",
          "ex_status": "Exchange Status",
          "age": "Age Group",
      },
  )
  if xf_shp and base_oid_col:
    f_type, f_val = xf_shp
    if f_type == "date_lbl":
      p_orders = p_orders[
          p_orders["Order_Date_dt"].dt.strftime("%d %b") == f_val
      ].copy()
    elif f_type == "rto_status" and not df_disp.empty and disp_base_col:
      st_c = _find_col(df_disp, ["Shipment_Status", "Status"])
      if st_c:
        match_ids = set(
            df_disp[df_disp[st_c].fillna("").astype(str).str.strip() == f_val][
                disp_base_col
            ]
            .astype(str)
            .str.strip()
        )
        p_orders = p_orders[p_orders[base_oid_col].isin(match_ids)].copy()
    elif f_type == "geo" and not df_disp.empty and disp_base_col:
      r_c = _find_col(df_disp, ["Customer_Region", "Region"])
      s_c = _find_col(df_disp, ["Shipping_State", "State"])
      if r_c and s_c:
        lbl_s = (
            df_disp[r_c].fillna("Unknown").astype(str).str.strip()
            + " — "
            + df_disp[s_c].fillna("Unknown").astype(str).str.strip()
        )
        match_ids = set(
            df_disp[lbl_s == f_val][disp_base_col].astype(str).str.strip()
        )
        p_orders = p_orders[p_orders[base_oid_col].isin(match_ids)].copy()
    elif f_type == "ex_status" and not df_rev.empty:
      rv_st = _find_col(
          df_rev,
          ["Reverse_Status", "Return_Status", "Exchange_Status", "Status"],
      )
      rv_id = _find_col(df_rev, ["Base_Order_ID", "Order_ID"])
      if rv_st and rv_id:
        match_ids = set(
            df_rev[df_rev[rv_st].fillna("").astype(str).str.strip() == f_val][
                rv_id
            ]
            .astype(str)
            .str.strip()
        )
        p_orders = p_orders[p_orders[base_oid_col].isin(match_ids)].copy()
    elif f_type == "age" and not df_disp.empty and disp_base_col:
      ag_c = _find_col(df_disp, ["Product_Age_Group", "Age_Group", "Size"])
      if ag_c:
        match_ids = set(
            df_disp[df_disp[ag_c].fillna("").astype(str).str.strip() == f_val][
                disp_base_col
            ]
            .astype(str)
            .str.strip()
        )
        p_orders = p_orders[p_orders[base_oid_col].isin(match_ids)].copy()

  period_ids = set(p_orders[base_oid_col].dropna()) if base_oid_col else set()

  p_disp = (
      df_disp[
          df_disp[disp_base_col].astype(str).str.strip().isin(period_ids)
      ].copy()
      if (not df_disp.empty and disp_base_col)
      else pd.DataFrame()
  )
  if not p_disp.empty and disp_base_col:
    p_disp[disp_base_col] = p_disp[disp_base_col].astype(str).str.strip()
    merge_cols = [
        c
        for c in [
            base_oid_col, "Order_Date", "Order_Date_dt", "Payment_Category",
            "Order_Total", "Order_Notes", "Customer_Name", "Customer_Region",
            "Shipping_State", "State", "Shipping_City",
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
        "RTO DELIVERED", "RTO_DELIVERED", "DELIVERED TO HUB",
        "RECEIVED AT HUB", "RETURN DELIVERED", "RET DELIVERED", "RTO RECEIVED",
    }
    p_disp["RTO_Pending_Hub"] = (
        is_rto & (~has_del) & (~status_u.isin(received_hub_tokens))
    )
  elif not p_disp.empty:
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

  all_affected_ret_oids = set(rto_all_oids).union(
      set(p_rev_cancelled["_base_oid"].dropna())
      if (not p_rev_cancelled.empty and "_base_oid" in p_rev_cancelled.columns)
      else set()
  )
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
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Unique'
        f' Orders</div><div class="kpi-val">{tot_ord:,}</div><span'
        ' class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">'
        f"{int(p_orders_uniq['Total_Line_Items'].sum()) if ('Total_Line_Items' in p_orders_uniq.columns and len(p_orders_uniq)>0) else 0:,}"
        ' Items</span></div><div class="kpi-ico"'
        ' style="background:#EEF2FF;">🛍️</div></div>'
    )
  with k2:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Gross'
        f' Revenue</div><div class="kpi-val">₹{gross_rev:,.2f}</div><span'
        ' class="kpi-tag" style="background:#F5F3FF;'
        f' color:#7C3AED;">AOV: ₹{aov:,.0f}</span></div><div class="kpi-ico"'
        ' style="background:#F5F3FF;">💰</div></div>'
    )
  with k3:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Net'
        f' Revenue</div><div class="kpi-val">₹{net_rev:,.2f}</div><span'
        ' class="kpi-tag" style="background:#ECFDF5;'
        f' color:#059669;">Delivered: ₹{realized_deliv_rev:,.0f}</span></div><div'
        ' class="kpi-ico" style="background:#ECFDF5;">📈</div></div>'
    )
  with k4:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Total'
        f' Discount</div><div class="kpi-val">₹{tot_disc:,.2f}</div><span'
        ' class="kpi-tag" style="background:#FDF2F8;'
        f' color:#BE185D;">{tot_disc/max(gross_rev+tot_disc,1)*100:.1f}% Disc.'
        ' Share</span></div><div class="kpi-ico"'
        ' style="background:#FDF2F8;">🏷️</div></div>'
    )
  with k5:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Total Shipping'
        f' Cost</div><div class="kpi-val">₹{tot_ship:,.2f}</div><span'
        ' class="kpi-tag" style="background:#ECFEFF;'
        f' color:#0891B2;">Avg: ₹{tot_ship/max(tot_ord,1):,.1f}/Order</span></div><div'
        ' class="kpi-ico" style="background:#ECFEFF;">🚢</div></div>'
    )

  st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

  f1, f2, f3, f4, f5 = st.columns(5)
  with f1:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Unique'
        f' Dispatched</div><div class="kpi-val">{disp_cnt:,}</div><span'
        ' class="kpi-tag" style="background:#ECFEFF;'
        f' color:#0891B2;">{disp_cnt/max(tot_ord,1)*100:.1f}% of'
        ' Orders</span></div><div class="kpi-ico"'
        ' style="background:#ECFEFF;">📦</div></div>'
    )
  with k2 if False else f2:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Unique'
        f' Delivered</div><div class="kpi-val">{deliv_cnt:,}</div><span'
        ' class="kpi-tag" style="background:#ECFDF5; color:#059669;">▲'
        f' {deliv_pct:.1f}% Success</span></div><div class="kpi-ico"'
        ' style="background:#ECFDF5;">🚚</div></div>'
    )
  with f3:
    _html(
        '<div class="kpi-card"><div><div class="kpi-lbl">Total Returns'
        f' Display</div><div class="kpi-val">{tot_ret_cnt:,}'
        ' ({tot_ret_pct:.2f}%)</div><span class="kpi-tag"'
        ' style="background:#FEF2F2; color:#DC2626;">RTO'
        f' {pure_rto_cnt:,} + Exch Canc {canc_exch_cnt:,}</span></div><div'
        ' class="kpi-ico" style="background:#FEF2F2;">↩️</div></div>'
    )
  with f4:
    _html(
        '<div class="kpi-card"><div><div class="kpi-lbl">Pure RTO / Exch'
        f' Canc</div><div class="kpi-val">{pure_rto_cnt:,} /'
        ' {canc_exch_cnt:,}</div><span class="kpi-tag"'
        ' style="background:#FFF1F2; color:#BE123C;">Active Exch:'
        f' {exch_cnt:,}</span></div><div class="kpi-ico"'
        ' style="background:#FFF1F2;">🔄</div></div>'
    )
  with f5:
    _html(
        '<div class="kpi-card"><div><div class="kpi-lbl">RTO Pending'
        f' Hub</div><div class="kpi-val">{rto_hub_parcels:,}</div><span'
        ' class="kpi-tag" style="background:#FFF7ED;'
        f' color:#C2410C;">{rto_hub_orders:,} Unique Orders</span></div><div'
        ' class="kpi-ico" style="background:#FFF7ED;">🏭</div></div>'
    )

  st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)

  if p_orders.empty:
    st.info("No orders found for the current filter selection.")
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
          " Orders & Revenue Trend (Click day bar to filter)</div>"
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
          hovermode="closest",
      )
      fig_dual.update_layout(bargap=0.28)
      fig_dual.update_xaxes(tickangle=-45, nticks=18)
      fig_dual.update_yaxes(
          title_text="Unique Orders", range=[0, max_ord_y], secondary_y=False
      )
      fig_dual.update_yaxes(
          title_text="Revenue (₹ Lakhs)",
          range=[0, max_rev_y],
          showgrid=False,
          secondary_y=True,
      )
      ev_shp_d = st.plotly_chart(
          fig_dual,
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="shp_daily_chart",
      )
      _update_cross_filter(
          "shp", "date_lbl", _extract_click_val(ev_shp_d, "x")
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
      _safe_dataframe(
          d_verify[[
              "Date", "Unique_Orders", "Revenue_INR",
              "AOV_INR", "Discount_INR", "Shipping_INR",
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
          "Orders Created", "Dispatched", "True Delivered",
          "Pure RTO Orders", "Exch Cancelled", "RTO Pending Hub",
          "In-Transit", "Not Dispatched",
      ]
      funnel_vals = [
          tot_ord, disp_cnt, deliv_cnt, pure_rto_cnt,
          canc_exch_cnt, rto_hub_orders, len(int_oids), len(not_dispatched),
      ]
      funnel_colors = [
          "#4F46E5", "#0EA5E9", "#10B981", "#EF4444",
          "#E11D48", "#EA580C", "#F59E0B", "#94A3B8",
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
          )
      )
      _style_fig(
          fig_fun,
          height=410,
          margins=dict(l=10, r=60, t=20, b=20),
          showlegend=False,
      )
      fig_fun.update_xaxes(range=[0, max(funnel_vals + [1]) * 1.22])
      st.plotly_chart(fig_fun, use_container_width=True, key="shp_funnel_chart")
      st.markdown("</div>", unsafe_allow_html=True)

  with tab2:
    rto_df = (
        p_disp[p_disp["Is_RTO"]].copy()
        if (not p_disp.empty and "Is_RTO" in p_disp.columns)
        else pd.DataFrame()
    )
    rto_c1, rto_c2, rto_c3 = st.columns([1.05, 1.1, 1.35])

    with rto_c1:
      _html(
          '<div class="card-box"><div class="card-title">🍩 RTO Status'
          " Breakdown (Click slice)</div>"
      )
      if not rto_df.empty and disp_base_col:
        st_col_rto = _find_col(rto_df, ["Shipment_Status", "Status"])
        rto_st_agg = (
            rto_df.groupby(
                rto_df[st_col_rto].fillna("RTO").astype(str).str.strip()
            )[disp_base_col]
            .nunique()
            .reset_index(name="Count")
            if st_col_rto
            else pd.DataFrame({
                "Shipment_Status": ["RTO Pending Hub", "RTO Received Hub"],
                "Count": [rto_hub_orders, max(pure_rto_cnt - rto_hub_orders, 0)],
            })
        )
        rto_st_agg.columns = ["Status", "Count"]
        rto_st_agg = rto_st_agg[rto_st_agg["Count"] > 0]
        ev_rto_dn = st.plotly_chart(
            _make_donut_fig(
                rto_st_agg["Status"].tolist(),
                rto_st_agg["Count"].tolist(),
                ["#EF4444", "#F97316", "#F59E0B", "#0EA5E9", "#8B5CF6", "#10B981"],
                f"<b>{pure_rto_cnt:,}</b><br>Pure RTO",
            ),
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="shp_s1_rto_donut",
        )
        _update_cross_filter(
            "shp", "rto_status", _extract_click_val(ev_rto_dn, "label")
        )
      else:
        st.info("No RTO orders in selected period.")
      _html("</div>")

    with rto_c2:
      _html(
          '<div class="card-box"><div class="card-title">🗺️ Region &'
          " State-wise RTO (Click bar)</div>"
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
        ev_geo = st.plotly_chart(
            fig_geo_rto,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="shp_s1_geo_rto",
        )
        _update_cross_filter("shp", "geo", _extract_click_val(ev_geo, "y"))
      else:
        st.info("No RTO region/state data.")
      _html("</div>")

    with rto_c3:
      _html(
          '<div class="card-box"><div class="card-title">📅 Day-Wise RTO'
          " Orders Trend (Click day bar)</div>"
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
        fig_d_rto = go.Figure(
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
        _style_fig(
            fig_d_rto,
            height=370,
            margins=dict(l=15, r=15, t=25, b=55),
            showlegend=False,
        )
        fig_d_rto.update_xaxes(tickangle=-45, nticks=18)
        fig_d_rto.update_yaxes(
            range=[0, max(float(d_rto["RTO_Count"].max()) * 1.32, 3.0)]
        )
        ev_d_rto = st.plotly_chart(
            fig_d_rto,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="shp_s1_day_rto",
        )
        _update_cross_filter(
            "shp", "date_lbl", _extract_click_val(ev_d_rto, "x")
        )
      else:
        st.info("No day-wise RTO data.")
      _html("</div>")

    all_exch_cnt = (
        int(p_rev_all["_base_oid"].nunique())
        if (not p_rev_all.empty and "_base_oid" in p_rev_all.columns)
        else 0
    )
    ex_c1, ex_c2 = st.columns([1.05, 1.45])
    with ex_c1:
      _html(
          '<div class="card-box"><div class="card-title">🍩 Exchange Status'
          " (Click slice)</div>"
      )
      if not p_rev_all.empty and "_base_oid" in p_rev_all.columns:
        ex_st_df = (
            p_rev_all.groupby(
                p_rev_all[rev_status_col]
                .fillna("Unknown")
                .astype(str)
                .str.strip()
            )["_base_oid"]
            .nunique()
            .reset_index(name="Count")
            if rev_status_col
            else pd.DataFrame({
                "Reverse_Status": ["Recorded"],
                "Count": [all_exch_cnt],
            })
        )
        ex_st_df.columns = ["Reverse_Status", "Count"]
        ex_st_df = ex_st_df[ex_st_df["Count"] > 0]
        ev_ex_dn = st.plotly_chart(
            _make_donut_fig(
                ex_st_df["Reverse_Status"].tolist(),
                ex_st_df["Count"].tolist(),
                ["#10B981", "#8B5CF6", "#F59E0B", "#0EA5E9", "#EF4444", "#EC4899"],
                f"<b>{all_exch_cnt:,}</b><br>Total Exch",
            ),
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="shp_s2_ex_donut",
        )
        _update_cross_filter(
            "shp", "ex_status", _extract_click_val(ev_ex_dn, "label")
        )
      else:
        st.info("No Exchange records for selected period.")
      _html("</div>")

    with ex_c2:
      _html(
          '<div class="card-box"><div class="card-title">📅 Day-Wise Exchange'
          " Orders (Click day bar)</div>"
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
        fig_d_ex = go.Figure(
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
        _style_fig(
            fig_d_ex,
            height=370,
            margins=dict(l=15, r=15, t=25, b=55),
            showlegend=False,
        )
        fig_d_ex.update_xaxes(tickangle=-45, nticks=18)
        fig_d_ex.update_yaxes(
            range=[0, max(float(d_ex["Exchange_Count"].max()) * 1.32, 3.0)]
        )
        ev_d_ex = st.plotly_chart(
            fig_d_ex,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="shp_s2_day_ex",
        )
        _update_cross_filter(
            "shp", "date_lbl", _extract_click_val(ev_d_ex, "x")
        )
      else:
        st.info("No day-wise exchange data in selected period.")
      _html("</div>")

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
      ctrl_df["_size_lbl"] = (
          ctrl_df[age_col_ctrl]
          .fillna("Unspecified")
          .astype(str)
          .str.strip()
          .replace("", "Unspecified")
          if age_col_ctrl
          else _extract_size_from_text(ctrl_df["_sku_lbl"])
      )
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
                  "", "nan", "none", "unspecified", "standard / free size",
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
                "", "nan", "none", "garment item",
                "manual dispatch item", "dresses", "standard",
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
          " Groups (Click bar to filter)</div>"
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
          fig_age = go.Figure(
              go.Bar(
                  x=top_a["Age Group"],
                  y=top_a["Count"],
                  marker=dict(color="#7C3AED", cornerradius=8),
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
          ev_age = st.plotly_chart(
              fig_age,
              use_container_width=True,
              on_select="rerun",
              selection_mode="points",
              key="shp_age_chart",
          )
          _update_cross_filter("shp", "age", _extract_click_val(ev_age, "x"))
      _html("</div>")

  with tab4:
    st.markdown(
        f"#### 🏭 RTO Pending to Hub ({rto_hub_parcels} Parcels /"
        f" {rto_hub_orders} Unique Orders)"
    )
    hub_cols = [
        c
        for c in [
            "Order_ID", "Base_Order_ID", "Order_Date", "Dispatch_Date",
            "Carrier", "Tracking_Number", "Shipment_Status", "Order_Total", "Order_Notes",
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


# ==============================================================================
# 9. PAGE 3: MYNTRA ORDER_FLOW (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_myntra_page():
  if myntra_src is None:
    st.warning(
        f"File `{MYNTRA_CONSOLIDATED_NAME}` was not found in the connected"
        " source or upload panel."
    )
    return

  df_all, audit_info = load_myntra_data(myntra_src)
  if df_all.empty or df_all["order_date_dt"].dropna().empty:
    st.error(f"`{MYNTRA_MAIN_SHEET_NAME}` sheet has no valid `order_date` values.")
    return
  valid_dates = df_all["order_date_dt"].dropna()
  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
  avail_months = sorted(
      valid_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True
  )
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
            <div class="exec-sub">Click Month bars, State bars, or Category bars to cross-filter KPIs, charts & tables</div>
        </div>
        <div class="exec-pill">📅 {st.session_state['myn_start'].strftime('%d %b %Y')} — {st.session_state['myn_end'].strftime('%d %b %Y')}</div>
    </div>
    """)

  f1, f2, f3, f4, f5 = st.columns([1.15, 0.9, 0.9, 1.15, 1.15])
  with f1:
    sel_m = st.selectbox(
        "🗓️ Month-wise Filter",
        ["All Available Dates", f"Latest Month ({latest_m})"] + avail_months,
        index=0,
    )

  if st.session_state.get("_last_m") != sel_m:
    st.session_state["_last_m"] = sel_m
    if sel_m == "All Available Dates":
      st.session_state["myn_start"], st.session_state["myn_end"] = min_d, max_d
    else:
      chosen = latest_m if sel_m.startswith("Latest Month") else sel_m
      st.session_state["myn_start"], st.session_state["myn_end"] = _month_bounds(
          chosen, min_d, max_d
      )
    st.rerun()

  with f2:
    start_date = st.date_input(
        "📅 Start Date", min_value=min_d, max_value=max_d, key="myn_start"
    )
  with f3:
    end_date = st.date_input(
        "📅 End Date", min_value=min_d, max_value=max_d, key="myn_end"
    )

  status_opts = sorted(df_all["Final_Status"].unique().tolist())
  pm_opts = sorted(df_all["Payment_Mode"].unique().tolist())
  with f4:
    sel_statuses = st.multiselect(
        "🔀 Final Status (2-Col Logic)", status_opts, default=status_opts
    )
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

  xf_myn = _render_cross_filter_bar(
      "myn",
      {
          "month": "Cohort Month",
          "state": "State",
          "category": "Category",
          "status": "Final Status",
      },
  )
  if xf_myn:
    f_type, f_val = xf_myn
    if f_type == "month":
      p_df = p_df[p_df["Month_Label"] == f_val].copy()
    elif f_type == "state":
      p_df = p_df[p_df["State_Full"] == f_val].copy()
    elif f_type == "category":
      p_df = p_df[p_df["Article_Clean"] == f_val].copy()
    elif f_type == "status":
      p_df = p_df[p_df["Final_Status"] == f_val].copy()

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
    st.info("No Myntra orders found for the selected filters.")
    return

  def _calc_metrics(sub: pd.DataFrame):
    if sub.empty:
      return dict(
          units=0, orders=0, gross=0.0, net_deliv=0.0,
          deliv_comm=0.0, deliv=0, rto=0, cr=0, exch=0,
          in_tr=0, rto_val=0.0, cr_val=0.0,
      )
    fs = sub["Final_Status"]
    deliv_m, rto_m, cr_m, exch_m, int_m = (
        fs == "Delivered",
        fs == "RTO",
        fs == "Customer Return",
        fs == "Exchange",
        fs == "In Transit",
    )
    return dict(
        units=len(sub),
        orders=int(sub["Unique_Order_Key"].nunique()),
        gross=float(sub["seller_paid_amount"].sum()),
        net_deliv=float(sub.loc[deliv_m, "seller_paid_amount"].sum()),
        deliv_comm=float(sub.loc[deliv_m, "commission_total_amount"].sum()),
        deliv=int(deliv_m.sum()),
        rto=int(rto_m.sum()),
        cr=int(cr_m.sum()),
        exch=int(exch_m.sum()),
        in_tr=int(int_m.sum()),
        rto_val=float(sub.loc[rto_m, "seller_paid_amount"].sum()),
        cr_val=float(sub.loc[cr_m, "seller_paid_amount"].sum()),
    )

  cm, pm = _calc_metrics(p_df), _calc_metrics(prev_df)
  rto_pct = (cm["rto"] / cm["units"] * 100.0) if cm["units"] > 0 else 0.0
  cr_pct = (
      (cm["cr"] / (cm["deliv"] + cm["cr"]) * 100.0)
      if (cm["deliv"] + cm["cr"]) > 0
      else 0.0
  )
  net_share_pct = (
      (cm["net_deliv"] / cm["gross"] * 100.0) if cm["gross"] > 0 else 0.0
  )
  est_payout = max(cm["net_deliv"] - cm["deliv_comm"], 0.0)
  aov = cm["gross"] / cm["orders"] if cm["orders"] > 0 else 0.0
  asp = cm["gross"] / cm["units"] if cm["units"] > 0 else 0.0

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Total Units /'
        f' Orders</div><div class="kpi-val">{cm["units"]:,} Units</div><span'
        ' class="kpi-tag" style="background:#EEF2FF;'
        f' color:#4F46E5;">{cm["orders"]:,} Orders ·'
        f" {_fmt_period_delta(cm["units"],"
        ' pm["units"])}</span></div><div class="kpi-ico"'
        ' style="background:#EEF2FF;">🛍️</div></div>'
    )
  with k2:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Gross Seller'
        f' Payable</div><div class="kpi-val">₹{cm["gross"]:,.0f}</div><span'
        ' class="kpi-tag" style="background:#F5F3FF;'
        f' color:#7C3AED;">AOV ₹{aov:,.0f} · ASP'
        f' ₹{asp:,.0f}</span></div><div class="kpi-ico"'
        ' style="background:#F5F3FF;">💰</div></div>'
    )
  with k3:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Net Delivered'
        ' Revenue</div><div'
        f' class="kpi-val">₹{cm["net_deliv"]:,.0f}</div><span class="kpi-tag"'
        ' style="background:#ECFDF5;'
        f' color:#059669;">{net_share_pct:.1f}% Retained · Payout'
        f' ₹{est_payout:,.0f}</span></div><div class="kpi-ico"'
        ' style="background:#ECFDF5;">📈</div></div>'
    )
  with k4:
    _html(
        f'<div class="kpi-card"><div><div class="kpi-lbl">Cohort RTO'
        f' Rate</div><div class="kpi-val">{rto_pct:.1f}%</div><span'
        ' class="kpi-tag" style="background:#FEF2F2;'
        f' color:#DC2626;">{cm["rto"]:,} Units ·'
        f' ₹{cm["rto_val"]:,.0f}</span></div><div class="kpi-ico"'
        ' style="background:#FEF2F2;">↩️</div></div>'
    )
  with k5:
    _html(
        '<div class="kpi-card"><div><div class="kpi-lbl">Cohort Cust.'
        f' Return %</div><div class="kpi-val">{cr_pct:.1f}%</div><span'
        ' class="kpi-tag" style="background:#FFFBEB;'
        f' color:#D97706;">{cm["cr"]:,} Units ·'
        f' ₹{cm["cr_val"]:,.0f}</span></div><div class="kpi-ico"'
        ' style="background:#FFFBEB;">📥</div></div>'
    )

  monthly = (
      p_df.groupby(["Year_Month", "Month_Label"], as_index=False)
      .agg(
          Units=("Unit_Key", "count"),
          Orders=("Unique_Order_Key", "nunique"),
          Gross=("seller_paid_amount", "sum"),
          Net=(
              "seller_paid_amount",
              lambda s: s[p_df.loc[s.index, "Final_Status"] == "Delivered"].sum(),
          ),
          Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
          RTO=("Final_Status", lambda s: (s == "RTO").sum()),
          RTO_Amt=(
              "seller_paid_amount",
              lambda s: s[p_df.loc[s.index, "Final_Status"] == "RTO"].sum(),
          ),
          Cust_Return=(
              "Final_Status",
              lambda s: (s == "Customer Return").sum(),
          ),
          CR_Amt=(
              "seller_paid_amount",
              lambda s: s[
                  p_df.loc[s.index, "Final_Status"] == "Customer Return"
              ].sum(),
          ),
      )
      .sort_values("Year_Month")
      .reset_index(drop=True)
  )
  monthly["RTO_%"] = np.where(
      monthly["Units"] > 0,
      (monthly["RTO"] / monthly["Units"] * 100.0).round(1),
      0.0,
  )
  monthly["CR_%"] = np.where(
      (monthly["Delivered"] + monthly["Cust_Return"]) > 0,
      (
          monthly["Cust_Return"]
          / (monthly["Delivered"] + monthly["Cust_Return"])
          * 100.0
      ).round(1),
      0.0,
  )

  tab1, tab2, tab3, tab4 = st.tabs([
      "📈 Cohort Trends",
      "🗺️ States & RTO Control",
      "👗 Categories & Top SKUs",
      "📋 Orders & Excel",
  ])

  with tab1:
    c1, c2 = st.columns([1.15, 1.0])
    with c1:
      _html(
          '<div class="card-box"><div class="card-title">💰 Monthly Gross vs.'
          " Net Delivered Revenue (Click month)</div>"
      )
      fig_mgn = go.Figure()
      fig_mgn.add_trace(
          go.Bar(
              x=monthly["Month_Label"],
              y=monthly["Gross"],
              name="Gross (₹)",
              marker=dict(color="#2563EB", cornerradius=6),
          )
      )
      fig_mgn.add_trace(
          go.Bar(
              x=monthly["Month_Label"],
              y=monthly["Net"],
              name="Net Delivered (₹)",
              marker=dict(color="#10B981", cornerradius=6),
          )
      )
      _style_fig(fig_mgn, height=360, hovermode="closest")
      fig_mgn.update_layout(barmode="group", bargap=0.25)
      fig_mgn.update_yaxes(
          range=[0, max(float(monthly["Gross"].max()) * 1.26, 1000.0)]
      )
      ev_mgn = st.plotly_chart(
          fig_mgn,
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="myn_monthly_rev_chart",
      )
      _update_cross_filter("myn", "month", _extract_click_val(ev_mgn, "x"))
      _html("</div>")

    with c2:
      _html(
          '<div class="card-box"><div class="card-title">📉 Cohort Monthly'
          " RTO % vs. Customer Return % (Click point)</div>"
      )
      fig_tr = go.Figure()
      fig_tr.add_trace(
          go.Scatter(
              x=monthly["Month_Label"],
              y=monthly["CR_%"],
              name="Customer Return %",
              mode="lines+markers",
              line=dict(color="#F59E0B", width=3, shape="spline"),
          )
      )
      fig_tr.add_trace(
          go.Scatter(
              x=monthly["Month_Label"],
              y=monthly["RTO_%"],
              name="RTO %",
              mode="lines+markers",
              line=dict(color="#EF4444", width=3, shape="spline"),
          )
      )
      _style_fig(fig_tr, height=360, hovermode="closest")
      fig_tr.update_yaxes(
          range=[
              0,
              max(float(max(monthly["CR_%"].max(), monthly["RTO_%"].max())) * 1.32, 45.0),
          ],
          ticksuffix="%",
      )
      ev_tr = st.plotly_chart(
          fig_tr,
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="myn_trend_chart",
      )
      _update_cross_filter("myn", "month", _extract_click_val(ev_tr, "x"))
      _html("</div>")

  with tab2:
    st_l, st_r = st.columns([1.3, 1.0])
    with st_l:
      _html(
          '<div class="card-box"><div class="card-title">🗺️ Top 10 States by'
          " Units (Click state bar)</div>"
      )
      state_df = (
          p_df.groupby("State_Full", as_index=False)
          .agg(
              Units=("Unit_Key", "count"),
              Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
              RTO=("Final_Status", lambda s: (s == "RTO").sum()),
              Cust_Return=(
                  "Final_Status",
                  lambda s: (s == "Customer Return").sum(),
              ),
          )
          .sort_values("Units", ascending=False)
          .head(10)
          .sort_values("Units", ascending=True)
      )
      fig_st = go.Figure(
          go.Bar(
              y=state_df["State_Full"],
              x=state_df["Units"],
              orientation="h",
              marker=dict(color="#2563EB", cornerradius=6),
              text=state_df["Units"],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(
          fig_st,
          height=380,
          margins=dict(l=10, r=60, t=20, b=20),
          showlegend=False,
      )
      fig_st.update_xaxes(
          range=[0, max(float(state_df["Units"].max()) * 1.3, 5.0)]
      )
      ev_st = st.plotly_chart(
          fig_st,
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="myn_state_chart",
      )
      _update_cross_filter("myn", "state", _extract_click_val(ev_st, "y"))
      _html("</div>")

    with st_r:
      _html(
          '<div class="card-box"><div class="card-title">📋 State-Wise'
          " Summary</div>"
      )
      _safe_dataframe(
          state_df.sort_values("Units", ascending=False),
          height=370,
          hide_index=True,
      )
      _html("</div>")

  with tab3:
    cat_l, cat_r = st.columns([1.2, 1.0])
    with cat_l:
      _html(
          '<div class="card-box"><div class="card-title">👗 Category-wise'
          " Units (Click category bar)</div>"
      )
      cat_df = (
          p_df.groupby("Article_Clean", as_index=False)
          .agg(
              Units=("Unit_Key", "count"),
              Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
              RTO=("Final_Status", lambda s: (s == "RTO").sum()),
              Cust_Return=(
                  "Final_Status",
                  lambda s: (s == "Customer Return").sum(),
              ),
          )
          .sort_values("Units", ascending=False)
      )
      fig_cat = go.Figure()
      fig_cat.add_trace(
          go.Bar(
              x=cat_df["Article_Clean"],
              y=cat_df["Delivered"],
              name="Delivered",
              marker=dict(color="#10B981", cornerradius=6),
          )
      )
      fig_cat.add_trace(
          go.Bar(
              x=cat_df["Article_Clean"],
              y=cat_df["RTO"],
              name="RTO",
              marker=dict(color="#EF4444", cornerradius=6),
          )
      )
      fig_cat.add_trace(
          go.Bar(
              x=cat_df["Article_Clean"],
              y=cat_df["Cust_Return"],
              name="Customer Return",
              marker=dict(color="#F59E0B", cornerradius=6),
          )
      )
      _style_fig(fig_cat, height=360, hovermode="closest")
      fig_cat.update_layout(barmode="group", bargap=0.22)
      ev_cat = st.plotly_chart(
          fig_cat,
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="myn_cat_chart",
      )
      _update_cross_filter("myn", "category", _extract_click_val(ev_cat, "x"))
      _html("</div>")

    with cat_r:
      _html(
          '<div class="card-box"><div class="card-title">🏆 Top 10 SKUs by'
          " Units</div>"
      )
      sku_tbl = (
          p_df.groupby(["SKU_Clean", "Article_Clean"], as_index=False)
          .agg(
              Units=("Unit_Key", "count"),
              Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
              RTO=("Final_Status", lambda s: (s == "RTO").sum()),
          )
          .sort_values("Units", ascending=False)
          .head(10)
      )
      _safe_dataframe(sku_tbl, height=350, hide_index=True)
      _html("</div>")

  with tab4:
    tbl_cols = [
        c
        for c in [
            "order_number", "sale_order_code", "item_id", "Order_Create_Date",
            "Year_Month", "Payment_Mode", "Final_Status", "product_sku_code",
            "article_type", "State_Full", "seller_paid_amount",
        ]
        if c in p_df.columns
    ]
    _safe_dataframe(p_df[tbl_cols], height=330, hide_index=True)


# ==============================================================================
# 10. PAGE 4: NYKAA ANALYSIS (INTERACTIVE CROSS-FILTER)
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

  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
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
                <div class="exec-sub">Click any Daily bar or Status donut slice to cross-filter KPIs & charts</div>
            </div>
        </div>
        <div class="exec-pill">📅 Orders: {disp_n_start.strftime('%d %b %Y')} — {disp_n_end.strftime('%d %b %Y')}</div>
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
    p_s, p_e = min(max(datetime.date(2026, 10, 1), min_d), max_d), max(
        min(datetime.date(2026, 10, 31), max_d), min_d
    )
  elif preset == "01 Jul – 31 Oct 2026":
    p_s, p_e = min(max(datetime.date(2026, 7, 1), min_d), max_d), max(
        min(datetime.date(2026, 10, 31), max_d), min_d
    )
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
        "💳 Filter Order Type", all_otypes, default=all_otypes, key="nyk_otypes"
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

  xf_nyk = _render_cross_filter_bar(
      "nyk", {"date_lbl": "Order Date", "status": "Order Status"}
  )
  if xf_nyk:
    f_type, f_val = xf_nyk
    if f_type == "date_lbl":
      p_df = p_df[
          p_df["Order_Date_dt"].dt.strftime("%d %b") == f_val
      ].copy()
    elif f_type == "status":
      p_df = p_df[p_df["Status_Clean"] == f_val].copy()

  if p_df.empty:
    st.info("No Nykaa orders found for the current selection.")
    return

  tot_ord = int(p_df["Order_Key"].nunique())
  st_l = p_df["Status_Lower"]
  nc_df = p_df[st_l != "cancelled"].copy()
  ex_m = st_l.str.contains("exchange", na=False)
  rto_m = (~ex_m) & st_l.str.contains("rto", na=False)
  ret_m = (~ex_m) & (~rto_m) & st_l.str.contains("return", na=False)
  gross_rev = float(nc_df["Line Amount"].sum()) if not nc_df.empty else 0.0
  rto_amt = float(p_df[rto_m]["Line Amount"].sum())
  ret_amt = float(p_df[ret_m]["Line Amount"].sum())
  net_rev = max(gross_rev - rto_amt - ret_amt, 0.0)

  k1, k2, k3, k4 = st.columns(4)
  k1.metric("Unique Orders", f"{tot_ord:,}")
  k2.metric("Gross Revenue", f"₹{gross_rev:,.2f}")
  k3.metric("Net Revenue", f"₹{net_rev:,.2f}")
  k4.metric("RTO + Return Orders", f"{int(p_df[rto_m | ret_m]['Order_Key'].nunique()):,}")

  st_tbl = (
      p_df.groupby("Status_Clean")
      .agg(Unique_Orders=("Order_Key", "nunique"), Line_Amount=("Line Amount", "sum"))
      .reset_index()
      .sort_values("Unique_Orders", ascending=False)
  )

  c_left, c_right = st.columns([1.85, 1.15])
  with c_left:
    _html(
        '<div class="card-box"><div class="card-title">📊 Daily Unique'
        " Orders & Revenue (Click day bar)</div>"
    )
    nc_u = nc_df.copy()
    nc_u["d_only"] = nc_u["Order_Date_dt"].dt.date
    daily = (
        nc_u.groupby("d_only")
        .agg(Orders=("Order_Key", "nunique"), Revenue=("Line Amount", "sum"))
        .reset_index()
        .sort_values("d_only")
    )
    daily["Date_Label"] = pd.to_datetime(daily["d_only"]).dt.strftime("%d %b")
    fig_dual = make_subplots(specs=[[{"secondary_y": True}]])
    fig_dual.add_trace(
        go.Bar(
            x=daily["Date_Label"],
            y=daily["Orders"],
            name="Unique Orders",
            marker=dict(color="#6366F1", cornerradius=6),
        ),
        secondary_y=False,
    )
    fig_dual.add_trace(
        go.Scatter(
            x=daily["Date_Label"],
            y=daily["Revenue"],
            name="Revenue (₹)",
            mode="lines+markers",
            line=dict(color="#EC4899", width=3, shape="spline"),
        ),
        secondary_y=True,
    )
    _style_fig(fig_dual, height=390, hovermode="closest")
    ev_ny_d = st.plotly_chart(
        fig_dual,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="ny_dual",
    )
    _update_cross_filter("nyk", "date_lbl", _extract_click_val(ev_ny_d, "x"))
    _html("</div>")

  with c_right:
    _html(
        '<div class="card-box"><div class="card-title">🍩 Status Breakdown'
        " (Click slice)</div>"
    )
    ev_ny_dn = st.plotly_chart(
        _make_donut_fig(
            st_tbl["Status_Clean"].tolist(),
            st_tbl["Unique_Orders"].tolist(),
            ["#10B981", "#F59E0B", "#EF4444", "#94A3B8", "#0EA5E9"],
            f"<b>{tot_ord:,}</b><br>Orders",
        ),
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="ny_dn",
    )
    _update_cross_filter("nyk", "status", _extract_click_val(ev_ny_dn, "label"))
    _html("</div>")

  _safe_dataframe(p_df, use_container_width=True, height=280, hide_index=True)


# ==============================================================================
# 11. PAGE 5: EXHIBITION & B2B (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_exhibition_b2b_page():
  if exhib_src is None:
    st.warning(
        f"File `{EXHIB_B2B_DEFAULT_NAME}` was not found in GitHub or upload"
        " panel."
    )
    return

  df_sales, df_exp, _ = load_exhibition_b2b_data(exhib_src)
  if df_sales.empty:
    st.error("No valid sales records found in Combined_Sales_SKU_Wise.")
    return
  valid_dates = df_sales["Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid dates found in Combined_Sales_SKU_Wise.")
    return

  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
  avail_months = sorted(
      valid_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True
  )
  _sync_refresh_dates("exb", min_d, max_d, min_d, max_d)

  _html(f"""
    <div class="exec-banner combined">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Exhibition & B2B Analysis</div>
                <div class="exec-sub">Click Month bars, City bars, SKU bars, Payment slices, or Expense categories to cross-filter</div>
            </div>
        </div>
        <div class="exec-pill">🎪 {min_d.strftime('%d %b %Y')} — {max_d.strftime('%d %b %Y')}</div>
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
  if sel_month == "All Available Dates":
    def_s, def_e = min_d, max_d
  else:
    def_s, def_e = _month_bounds(sel_month, min_d, max_d)

  if st.session_state.get("_exb_last_m") != sel_month:
    st.session_state["_exb_last_m"] = sel_month
    st.session_state["exb_start_date"] = def_s
    st.session_state["exb_end_date"] = def_e
    st.rerun()

  with f2:
    start_date = st.date_input(
        "📅 Start Date", min_value=min_d, max_value=max_d, key="exb_start_date"
    )
  with f3:
    end_date = st.date_input(
        "📅 End Date", min_value=min_d, max_value=max_d, key="exb_end_date"
    )

  all_types = sorted(df_sales["Sale_Type"].unique().tolist())
  all_cities = sorted(df_sales["City"].unique().tolist())
  with f4:
    sel_types = st.multiselect(
        "🏷️ Sale Type", options=all_types, default=all_types, key="exb_sale_type"
    )
  with f5:
    sel_cities = st.multiselect(
        "📍 City", options=all_cities, default=all_cities, key="exb_city"
    )

  if not sel_types:
    sel_types = all_types
  if not sel_cities:
    sel_cities = all_cities
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_sales = df_sales[
      (df_sales["Date_dt"].dt.date >= start_date)
      & (df_sales["Date_dt"].dt.date <= end_date)
      & (df_sales["Sale_Type"].isin(sel_types))
      & (df_sales["City"].isin(sel_cities))
  ].copy()
  p_exp = (
      df_exp[
          (df_exp["Date_dt"].dt.date >= start_date)
          & (df_exp["Date_dt"].dt.date <= end_date)
          & (df_exp["City"].isin(sel_cities))
      ].copy()
      if not df_exp.empty
      else pd.DataFrame()
  )

  xf_exb = _render_cross_filter_bar(
      "exb",
      {
          "month": "Month",
          "city": "City",
          "sku": "SKU",
          "pm": "Payment Method",
          "exp_cat": "Expense Category",
      },
  )
  if xf_exb:
    f_type, f_val = xf_exb
    if f_type == "month":
      p_sales = p_sales[p_sales["Year_Month"] == f_val].copy()
      if not p_exp.empty:
        p_exp = p_exp[p_exp["Year_Month"] == f_val].copy()
    elif f_type == "city":
      p_sales = p_sales[p_sales["City"] == f_val].copy()
      if not p_exp.empty:
        p_exp = p_exp[p_exp["City"] == f_val].copy()
    elif f_type == "sku":
      p_sales = p_sales[p_sales["SKU_Clean"] == f_val].copy()
    elif f_type == "pm":
      p_sales = p_sales[p_sales["Payment_Method"] == f_val].copy()
    elif f_type == "exp_cat" and not p_exp.empty:
      p_exp = p_exp[p_exp["Expense_Category"] == f_val].copy()

  tot_net_sales = float(p_sales["Net_Revenue"].sum()) if not p_sales.empty else 0.0
  tot_op_exp = float(p_exp["Amount"].sum()) if not p_exp.empty else 0.0
  k1, k2, k3 = st.columns(3)
  k1.metric("Total Net Sales", f"₹{tot_net_sales:,.0f}")
  k2.metric("Operating Expenses", f"₹{tot_op_exp:,.0f}")
  k3.metric("Net Contribution", f"₹{(tot_net_sales - tot_op_exp):,.0f}")

  s1_l, s1_r = st.columns([1.6, 1.1])
  with s1_l:
    _html(
        '<div class="card-box"><div class="card-title">📊 Monthly Net Sales'
        " (Click month bar)</div>"
    )
    m_sales = (
        p_sales.groupby(["Year_Month", "Sale_Type"])["Net_Revenue"]
        .sum()
        .unstack(fill_value=0.0)
        .sort_index()
    )
    fig_ms = go.Figure()
    for stype, col_hex in [("Exhibition", "#4F46E5"), ("B2B", "#10B981")]:
      if stype in m_sales.columns:
        fig_ms.add_trace(
            go.Bar(
                x=m_sales.index.tolist(),
                y=m_sales[stype],
                name=stype,
                marker=dict(color=col_hex, cornerradius=6),
            )
        )
    _style_fig(fig_ms, height=350, hovermode="closest")
    fig_ms.update_layout(barmode="group", bargap=0.25)
    ev_ms = st.plotly_chart(
        fig_ms,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="exb_monthly_sales",
    )
    _update_cross_filter("exb", "month", _extract_click_val(ev_ms, "x"))
    _html("</div>")

  with s1_r:
    _html(
        '<div class="card-box"><div class="card-title">📍 City-Wise Net'
        " Sales (Click city bar)</div>"
    )
    city_s = (
        p_sales.groupby("City")["Net_Revenue"]
        .sum()
        .reset_index()
        .sort_values("Net_Revenue", ascending=True)
        .tail(10)
    )
    fig_city = go.Figure(
        go.Bar(
            y=city_s["City"],
            x=city_s["Net_Revenue"],
            orientation="h",
            marker=dict(color="#0EA5E9", cornerradius=7),
        )
    )
    _style_fig(fig_city, height=350, showlegend=False)
    ev_city = st.plotly_chart(
        fig_city,
        use_container_width=True,
        on_select="rerun",
        selection_mode="points",
        key="exb_city_sales",
    )
    _update_cross_filter("exb", "city", _extract_click_val(ev_city, "y"))
    _html("</div>")

  if not p_exp.empty:
    cat_df = (
        p_exp.groupby("Expense_Category")["Amount"]
        .sum()
        .reset_index()
        .sort_values("Amount", ascending=False)
    )
    cat_df = cat_df[cat_df["Amount"] > 0]
    if not cat_df.empty:
      _html(
          '<div class="card-box"><div class="card-title">🍩 Expense Category'
          " Share (Click slice)</div>"
      )
      ev_exp_dn = st.plotly_chart(
          _make_donut_fig(
              cat_df["Expense_Category"].tolist(),
              cat_df["Amount"].tolist(),
              ["#EF4444", "#F97316", "#F59E0B", "#8B5CF6", "#0EA5E9", "#10B981"],
              f"<b>₹{tot_op_exp/1e5:.2f}L</b><br>Expenses",
          ),
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="exb_exp_donut",
      )
      _update_cross_filter(
          "exb", "exp_cat", _extract_click_val(ev_exp_dn, "label")
      )
      _html("</div>")

  _safe_dataframe(p_sales, use_container_width=True, height=260, hide_index=True)


# ==============================================================================
# 12. PAGE ROUTER
# ==============================================================================
page_now = st.session_state["active_page"]
if page_now == "🌐 All Channels Combined":
  render_combined_channels_page()
elif page_now == "📊 Daily Analysis":
  render_daily_page()
elif page_now == "👗 Shopify Analysis":
  render_shopify_page()
elif page_now == "🛍️ Myntra Analysis":
  render_myntra_page()
elif page_now == "💄 Nykaa Analysis":
  render_nykaa_page()
elif page_now == "🎪 Exhibition & B2B":
  render_exhibition_b2b_page()
