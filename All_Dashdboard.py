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
# 4. DATA LOADERS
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
      "Order_Total", "Order_Subtotal", "Discount", "Shipping", "Total_Line_Items",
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
  """Load Order_Flow sheet + audit sheets (Dispatch, RTO)."""
  if source is None:
    return pd.DataFrame(), {}

  name = source if isinstance(source, str) else getattr(source, "name", MYNTRA_ALT_NAMES[0])
  base_nm = os.path.basename(str(name))
  dtype_map = {col: str for col in MYNTRA_ID_COLS}

  xls, tmp_path = _open_excel_safe(source)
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
  finally:
    xls.close()
    if tmp_path and os.path.exists(tmp_path):
      try:
        os.remove(tmp_path)
      except OSError:
        pass

  audit_info = {
      "file_name": base_nm,
      "full_path": str(source) if isinstance(source, str) else base_nm,
      "sheet_used": sheet_used,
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
    sales[c] = _to_num(sales[c]) if c in sales.columns else 0.0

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
        "TOTAL EXPENSES", "COG 40%", "NET P&L",
        "BALANCE CASH", "CASH IN HAND", "CASH DEPOSIT",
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
  empty_daily = pd.DataFrame(
      columns=[
          "Date", "Channel", "Gross_Revenue", "Net_Revenue",
          "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": "Shopify", "gross_rev": 0.0, "net_rev": 0.0, "return_amt": 0.0,
      "orders_created": 0, "orders_dispatched": 0, "delivered_orders": 0,
      "rto_return_orders": 0, "exchange_orders": 0, "daily": empty_daily,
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
    dispatched_ids, del_oids, rto_all_oids = set(), set(), set()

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
      canc_exch_oids, act_exch_oids = set(), set(p_rev_all["_base_oid"].dropna())
  else:
    canc_exch_oids, act_exch_oids = set(), set()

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
      "Date", "Channel", "Gross_Revenue", "Net_Revenue",
      "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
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
  empty_daily = pd.DataFrame(
      columns=[
          "Date", "Channel", "Gross_Revenue", "Net_Revenue",
          "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": "Myntra", "gross_rev": 0.0, "net_rev": 0.0, "return_amt": 0.0,
      "orders_created": 0, "orders_dispatched": 0, "delivered_orders": 0,
      "rto_return_orders": 0, "exchange_orders": 0, "daily": empty_daily,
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
      "Date", "Channel", "Gross_Revenue", "Net_Revenue",
      "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
  ]]

  return {
      "channel": "Myntra",
      "gross_rev": float(sub["seller_paid_amount"].sum()),
      "net_rev": float(sub["_deliv_amt"].sum()),
      "return_amt": float(sub["_ret_amt"].sum()),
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
  empty_daily = pd.DataFrame(
      columns=[
          "Date", "Channel", "Gross_Revenue", "Net_Revenue",
          "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": "Nykaa", "gross_rev": 0.0, "net_rev": 0.0, "return_amt": 0.0,
      "orders_created": 0, "orders_dispatched": 0, "delivered_orders": 0,
      "rto_return_orders": 0, "exchange_orders": 0, "daily": empty_daily,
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
      sub[disp_m].groupby("_d")["Order_Key"].nunique().rename("Orders_Dispatched")
  )
  del_by_d = (
      sub[deliv_m].groupby("_d")["Order_Key"].nunique().rename("Delivered_Orders")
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
      "Date", "Channel", "Gross_Revenue", "Net_Revenue",
      "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
  ]]

  return {
      "channel": "Nykaa",
      "gross_rev": gross_rev,
      "net_rev": net_rev,
      "return_amt": ret_amt,
      "orders_created": int(sub["Order_Key"].nunique()),
      "orders_dispatched": int(sub[disp_m]["Order_Key"].nunique()) if disp_m.any() else 0,
      "delivered_orders": int(sub[deliv_m]["Order_Key"].nunique()) if deliv_m.any() else 0,
      "rto_return_orders": int(sub[rto_m]["Order_Key"].nunique()) + int(sub[ret_m]["Order_Key"].nunique()),
      "exchange_orders": int(sub[ex_m]["Order_Key"].nunique()) if ex_m.any() else 0,
      "daily": daily,
  }


def _compute_exhibition_b2b_window_summary(
    df_sales: pd.DataFrame,
    sale_type: str,
    start_date: datetime.date,
    end_date: datetime.date,
):
  empty_daily = pd.DataFrame(
      columns=[
          "Date", "Channel", "Gross_Revenue", "Net_Revenue",
          "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
      ]
  )
  empty_res = {
      "channel": sale_type, "gross_rev": 0.0, "net_rev": 0.0, "return_amt": 0.0,
      "orders_created": 0, "orders_dispatched": 0, "delivered_orders": 0,
      "rto_return_orders": 0, "exchange_orders": 0, "daily": empty_daily,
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
      "Date", "Channel", "Gross_Revenue", "Net_Revenue",
      "Orders_Created", "Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders",
  ]]

  return {
      "channel": sale_type,
      "gross_rev": float(sub["Total_Amount"].sum()),
      "net_rev": float(sub["Net_Revenue"].sum()),
      "return_amt": 0.0,
      "orders_created": ord_cnt,
      "orders_dispatched": ord_cnt,
      "delivered_orders": ord_cnt,
      "rto_return_orders": 0,
      "exchange_orders": 0,
      "daily": daily,
  }


# ==============================================================================
# 5. CONNECT FILES & NAVIGATION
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
  sb_up_myntra = st.file_uploader("Myntra_Master_Data.xlsx", type=["xlsx"], key="sb_up_myntra")
  sb_up_nykaa = st.file_uploader("Nykaa_Dashboard_tool.xlsx / OrderExport", type=["xlsx", "xls", "csv"], key="sb_up_nykaa")
  sb_up_exhib = st.file_uploader("Combined_Exhibition_and_B2B_Analysis.xlsx", type=["xlsx", "xls"], key="sb_up_exhib")

model_src, model_status = _resolve_source(
    [MODEL_FILENAME], ["*dimensional_model*.xlsx"], MODEL_FILENAME,
    fallback_local_path=DEFAULT_MODEL_PATH, keyword_tokens=["dimensional_model"],
)
myntra_src, myntra_status = _resolve_source(
    MYNTRA_ALT_NAMES, ["*Myntra_Master_Data*.xlsx", "*Myntra_Consolidated*.xlsx"],
    MYNTRA_CONSOLIDATED_NAME, fallback_local_path=MYNTRA_DEFAULT_PATH,
    keyword_tokens=["myntra_master_data"], uploaded_obj=sb_up_myntra,
)
nykaa_src, nykaa_status = _resolve_source(
    NYKAA_ALT_NAMES, ["*Nykaa_Dashboard*.xlsx", "*Nykaa_Consolidated*.xlsx", "*OrderExport*.xls*", "*nykaa*.xls*", "*nykaa*.csv"],
    NYKAA_DEFAULT_NAME, keyword_tokens=["nykaa_dashboard", "orderexport", "nykaa"],
    uploaded_obj=sb_up_nykaa,
)
exhib_src, exhib_status = _resolve_source(
    [EXHIB_B2B_DEFAULT_NAME], ["*Exhibition*B2B*.xlsx", "*Exhibition*.xlsx"],
    EXHIB_B2B_DEFAULT_NAME, keyword_tokens=["exhibition", "b2b"], uploaded_obj=sb_up_exhib,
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
  df_orders, df_disp, df_rev = (
      load_model_excel(model_src)
      if model_src is not None
      else (pd.DataFrame(), pd.DataFrame(), pd.DataFrame())
  )
  df_myntra, _ = (
      load_myntra_data(myntra_src)
      if myntra_src is not None
      else (pd.DataFrame(), {})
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
        ["Month / Latest", "Last 7 Days", "Last 30 Days", "All Available Dates"],
        index=0,
        key="comb_preset",
    )

  if preset_comb == "Last 7 Days":
    p_e, p_s = max_d, max(min_d, max_d - datetime.timedelta(days=6))
  elif preset_comb == "Last 30 Days":
    p_e, p_s = max_d, max(min_d, max_d - datetime.timedelta(days=29))
  elif preset_comb == "All Available Dates" or sel_m_comb == "All Available Dates":
    p_s, p_e = min_d, max_d
  else:
    chosen_m = latest_m_comb if sel_m_comb.startswith("Latest Month") else sel_m_comb
    p_s, p_e = _month_bounds(chosen_m, min_d, max_d)

  if st.session_state.get("_comb_last_choice") != (sel_m_comb, preset_comb):
    st.session_state["_comb_last_choice"] = (sel_m_comb, preset_comb)
    st.session_state["comb_start_date"] = p_s
    st.session_state["comb_end_date"] = p_e
    st.rerun()

  with f3:
    start_date = st.date_input("📅 Start Date", min_value=min_d, max_value=max_d, key="comb_start_date")
  with f4:
    end_date = st.date_input("📅 End Date", min_value=min_d, max_value=max_d, key="comb_end_date")
  all_channel_opts = ["Shopify", "Myntra", "Nykaa", "Exhibition", "B2B"]
  with f5:
    sel_channels = st.multiselect("🏪 Active Channels", options=all_channel_opts, default=all_channel_opts, key="comb_channels_sel")
  if not sel_channels:
    sel_channels = all_channel_opts
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  xf = _render_cross_filter_bar("comb", {"channel": "Channel", "date_lbl": "Date"})
  eff_channels = [xf[1]] if (xf and xf[0] == "channel" and xf[1] in all_channel_opts) else sel_channels

  cur_map = {
      "Shopify": _compute_shopify_window_summary(df_orders, df_disp, df_rev, start_date, end_date),
      "Myntra": _compute_myntra_window_summary(df_myntra, start_date, end_date),
      "Nykaa": _compute_nykaa_window_summary(df_nykaa, start_date, end_date),
      "Exhibition": _compute_exhibition_b2b_window_summary(df_exhib_sales, "Exhibition", start_date, end_date),
      "B2B": _compute_exhibition_b2b_window_summary(df_exhib_sales, "B2B", start_date, end_date),
  }
  span_days = max((end_date - start_date).days + 1, 1)
  prev_end = start_date - datetime.timedelta(days=1)
  prev_start = prev_end - datetime.timedelta(days=span_days - 1)
  prv_map = {
      "Shopify": _compute_shopify_window_summary(df_orders, df_disp, df_rev, prev_start, prev_end),
      "Myntra": _compute_myntra_window_summary(df_myntra, prev_start, prev_end),
      "Nykaa": _compute_nykaa_window_summary(df_nykaa, prev_start, prev_end),
      "Exhibition": _compute_exhibition_b2b_window_summary(df_exhib_sales, "Exhibition", prev_start, prev_end),
      "B2B": _compute_exhibition_b2b_window_summary(df_exhib_sales, "B2B", prev_start, prev_end),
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

  d_gross = _fmt_period_delta(tot_gross_rev, prv_gross_rev, is_currency=True)
  d_net = _fmt_period_delta(tot_net_rev, prv_net_rev, is_currency=True)
  d_ord = _fmt_period_delta(tot_ord_created, prv_ord_created)
  d_disp = _fmt_period_delta(tot_ord_dispatched, prv_ord_dispatched)
  net_retention_pct = (tot_net_rev / tot_gross_rev * 100.0) if tot_gross_rev > 0 else 0.0
  dispatch_rate_pct = (tot_ord_dispatched / tot_ord_created * 100.0) if tot_ord_created > 0 else 0.0
  combined_aov = tot_gross_rev / tot_ord_created if tot_ord_created > 0 else 0.0

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Combined Gross Revenue</div><div class="kpi-val">₹{tot_gross_rev:,.2f}</div><span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{d_gross}</span></div><div class="kpi-ico" style="background:#EEF2FF;">💰</div></div>')
  with k2:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Combined Net Revenue</div><div class="kpi-val">₹{tot_net_rev:,.2f}</div><span class="kpi-tag" style="background:#ECFDF5; color:#059669;">{net_retention_pct:.1f}% Retained · {d_net}</span></div><div class="kpi-ico" style="background:#ECFDF5;">📈</div></div>')
  with k3:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Orders Created</div><div class="kpi-val">{tot_ord_created:,}</div><span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">{d_ord} · AOV: ₹{combined_aov:,.0f}</span></div><div class="kpi-ico" style="background:#F5F3FF;">🛍️</div></div>')
  with k4:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Orders Dispatched</div><div class="kpi-val">{tot_ord_dispatched:,}</div><span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">{dispatch_rate_pct:.1f}% Dispatch Rate · {d_disp}</span></div><div class="kpi-ico" style="background:#ECFEFF;">📦</div></div>')
  with k5:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Delivered & Return Impact</div><div class="kpi-val">{tot_ord_delivered:,} Deliv</div><span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">RTO/Ret: {tot_rto_ret_ord:,} (₹{tot_ret_amt:,.0f}) · Exch: {tot_exch_ord:,}</span></div><div class="kpi-ico" style="background:#FEF2F2;">🚚</div></div>')

  all_days_idx = pd.date_range(start=start_date, end=end_date, freq="D").date
  daily_frames = [x["daily"] for x in active_cur if x["daily"] is not None and not x["daily"].empty]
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
        "Date": all_days_idx, "Gross_Revenue": 0.0, "Net_Revenue": 0.0,
        "Orders_Created": 0, "Orders_Dispatched": 0, "Delivered_Orders": 0, "Return_RTO_Orders": 0,
    })

  daily_agg["Date_Label"] = pd.to_datetime(daily_agg["Date"]).dt.strftime("%d %b")
  daily_agg["Retention_%"] = np.where(daily_agg["Gross_Revenue"] > 0, (daily_agg["Net_Revenue"] / daily_agg["Gross_Revenue"] * 100.0).round(1), 0.0)
  daily_agg["Dispatch_%"] = np.where(daily_agg["Orders_Created"] > 0, (daily_agg["Orders_Dispatched"] / daily_agg["Orders_Created"] * 100.0).round(1), 0.0)

  ch_rows = [
      {
          "Channel": x["channel"],
          "Gross_Revenue_INR": round(x["gross_rev"], 2),
          "Return_RTO_Deduction_INR": round(x["return_amt"], 2),
          "Net_Revenue_INR": round(x["net_rev"], 2),
          "Net_Retention_%": round((x["net_rev"] / x["gross_rev"] * 100.0) if x["gross_rev"] > 0 else 0.0, 1),
          "Orders_Created": int(x["orders_created"]),
          "Orders_Dispatched": int(x["orders_dispatched"]),
          "Dispatch_Rate_%": round((x["orders_dispatched"] / x["orders_created"] * 100.0) if x["orders_created"] > 0 else 0.0, 1),
          "Delivered_Orders": int(x["delivered_orders"]),
          "RTO_Return_Orders": int(x["rto_return_orders"]),
          "Exchange_Orders": int(x["exchange_orders"]),
          "AOV_INR": round((x["gross_rev"] / x["orders_created"]) if x["orders_created"] > 0 else 0.0, 0),
      }
      for x in active_cur
  ]
  ch_summary_df = pd.DataFrame(ch_rows)

  offline_channels_selected = bool({"Exhibition", "B2B"}.intersection(eff_channels))
  total_operating_expenses = 0.0
  expenses_loaded = False
  if offline_channels_selected and not df_exhib_exp.empty and "Date_dt" in df_exhib_exp.columns:
    expense_period = df_exhib_exp[
        df_exhib_exp["Date_dt"].notna()
        & (df_exhib_exp["Date_dt"].dt.date >= start_date)
        & (df_exhib_exp["Date_dt"].dt.date <= end_date)
    ]
    total_operating_expenses = float(expense_period["Amount"].sum())
    expenses_loaded = True

  r_col1, r_col2 = st.columns([1.65, 1.15])
  with r_col1:
    _html('<div class="card-box"><div class="card-title">📊 Daily Gross vs. Net Revenue (Click day bar)</div>')
    fig_gn = make_subplots(specs=[[{"secondary_y": True}]])
    fig_gn.add_trace(go.Bar(x=daily_agg["Date_Label"], y=daily_agg["Gross_Revenue"], name="Gross Revenue (₹)", marker=dict(color="#6366F1", cornerradius=5), opacity=0.88), secondary_y=False)
    fig_gn.add_trace(go.Bar(x=daily_agg["Date_Label"], y=daily_agg["Net_Revenue"], name="Net Revenue (₹)", marker=dict(color="#10B981", cornerradius=5), opacity=0.92), secondary_y=False)
    fig_gn.add_trace(go.Scatter(x=daily_agg["Date_Label"], y=daily_agg["Retention_%"], name="Net Retention %", mode="lines+markers", line=dict(color="#F59E0B", width=2.6, shape="spline")), secondary_y=True)
    _style_fig(fig_gn, height=395, margins=dict(l=14, r=14, t=36, b=55), hovermode="closest")
    fig_gn.update_layout(barmode="group", bargap=0.22)
    fig_gn.update_xaxes(tickangle=-45, nticks=18)
    fig_gn.update_yaxes(title_text="Revenue (₹)", range=[0, max(float(daily_agg["Gross_Revenue"].max()) * 1.25, 100.0)], secondary_y=False)
    fig_gn.update_yaxes(title_text="Retention %", range=[0, 120], showgrid=False, secondary_y=True)
    ev_gn = st.plotly_chart(fig_gn, use_container_width=True, on_select="rerun", selection_mode="points", key="comb_daily_gn_chart")
    _update_cross_filter("comb", "date_lbl", _extract_click_val(ev_gn, "x"))
    _html("</div>")

  with r_col2:
    _html('<div class="card-box"><div class="card-title">🏪 Channel-Wise Gross vs. Net Revenue (Click channel bar)</div>')
    fig_ch_gn = go.Figure()
    fig_ch_gn.add_trace(go.Bar(x=ch_summary_df["Channel"], y=ch_summary_df["Gross_Revenue_INR"], name="Gross Revenue (₹)", marker=dict(color="#4F46E5", cornerradius=7)))
    fig_ch_gn.add_trace(go.Bar(x=ch_summary_df["Channel"], y=ch_summary_df["Net_Revenue_INR"], name="Net Revenue (₹)", marker=dict(color="#10B981", cornerradius=7)))
    if offline_channels_selected and expenses_loaded:
      fig_ch_gn.add_trace(go.Bar(x=["Total Expenses"], y=[total_operating_expenses], name="Total Expenses", marker=dict(color="#EF4444", cornerradius=7)))
    _style_fig(fig_ch_gn, height=395, margins=dict(l=12, r=12, t=36, b=30), hovermode="closest")
    fig_ch_gn.update_layout(barmode="group", bargap=0.28)
    ev_ch_gn = st.plotly_chart(fig_ch_gn, use_container_width=True, on_select="rerun", selection_mode="points", key="comb_ch_gn_chart")
    clicked_ch = _extract_click_val(ev_ch_gn, "x")
    if clicked_ch in all_channel_opts:
      _update_cross_filter("comb", "channel", clicked_ch)
    _html("</div>")

  o_col1, o_col2 = st.columns([1.65, 1.15])
  with o_col1:
    _html('<div class="card-box"><div class="card-title">📅 Daily Orders Created vs. Dispatched (Click day bar)</div>')
    fig_od = make_subplots(specs=[[{"secondary_y": True}]])
    fig_od.add_trace(go.Bar(x=daily_agg["Date_Label"], y=daily_agg["Orders_Created"], name="Orders Created", marker=dict(color="#7C3AED", cornerradius=5), opacity=0.88), secondary_y=False)
    fig_od.add_trace(go.Bar(x=daily_agg["Date_Label"], y=daily_agg["Orders_Dispatched"], name="Orders Dispatched", marker=dict(color="#0EA5E9", cornerradius=5), opacity=0.92), secondary_y=False)
    fig_od.add_trace(go.Scatter(x=daily_agg["Date_Label"], y=daily_agg["Dispatch_%"], name="Dispatch Rate %", mode="lines+markers", line=dict(color="#EC4899", width=2.6, shape="spline")), secondary_y=True)
    max_od_y = max(float(max(daily_agg["Orders_Created"].max(), daily_agg["Orders_Dispatched"].max())) * 1.28, 5.0) if not daily_agg.empty else 5.0
    _style_fig(fig_od, height=395, margins=dict(l=14, r=14, t=36, b=55), hovermode="closest")
    fig_od.update_layout(barmode="group", bargap=0.22)
    fig_od.update_xaxes(tickangle=-45, nticks=18)
    fig_od.update_yaxes(title_text="Unique Orders", range=[0, max_od_y], secondary_y=False)
    fig_od.update_yaxes(title_text="Dispatch %", range=[0, 125], showgrid=False, secondary_y=True)
    ev_od = st.plotly_chart(fig_od, use_container_width=True, on_select="rerun", selection_mode="points", key="comb_daily_od_chart")
    _update_cross_filter("comb", "date_lbl", _extract_click_val(ev_od, "x"))
    _html("</div>")

  with o_col2:
    _html('<div class="card-box"><div class="card-title">🚚 Channel-Wise Created, Dispatched & Delivered (Click channel)</div>')
    fig_ch_od = go.Figure()
    fig_ch_od.add_trace(go.Bar(x=ch_summary_df["Channel"], y=ch_summary_df["Orders_Created"], name="Created", marker=dict(color="#7C3AED", cornerradius=6)))
    fig_ch_od.add_trace(go.Bar(x=ch_summary_df["Channel"], y=ch_summary_df["Orders_Dispatched"], name="Dispatched", marker=dict(color="#0EA5E9", cornerradius=6)))
    fig_ch_od.add_trace(go.Bar(x=ch_summary_df["Channel"], y=ch_summary_df["Delivered_Orders"], name="Delivered", marker=dict(color="#10B981", cornerradius=6)))
    _style_fig(fig_ch_od, height=395, margins=dict(l=12, r=12, t=36, b=30), hovermode="closest")
    fig_ch_od.update_layout(barmode="group", bargap=0.22)
    ev_ch_od = st.plotly_chart(fig_ch_od, use_container_width=True, on_select="rerun", selection_mode="points", key="comb_ch_od_chart")
    clicked_ch2 = _extract_click_val(ev_ch_od, "x")
    if clicked_ch2 in all_channel_opts:
      _update_cross_filter("comb", "channel", clicked_ch2)
    _html("</div>")

  d_col1, d_col2, d_col3 = st.columns([1.0, 1.0, 1.45])
  ch_colors = ["#4F46E5", "#EC4899", "#F59E0B", "#10B981", "#0EA5E9"]
  with d_col1:
    _html('<div class="card-box"><div class="card-title">🍩 Net Revenue Share (Click slice)</div>')
    if tot_net_rev > 0:
      ev_dn1 = st.plotly_chart(_make_donut_fig(ch_summary_df["Channel"].tolist(), ch_summary_df["Net_Revenue_INR"].tolist(), ch_colors, f"<b>₹{tot_net_rev/1e5:.2f}L</b><br>Net Rev"), use_container_width=True, on_select="rerun", selection_mode="points", key="comb_net_donut")
      _update_cross_filter("comb", "channel", _extract_click_val(ev_dn1, "label"))
    _html("</div>")

  with d_col2:
    _html('<div class="card-box"><div class="card-title">🍩 Created Orders Share (Click slice)</div>')
    if tot_ord_created > 0:
      ev_dn2 = st.plotly_chart(_make_donut_fig(ch_summary_df["Channel"].tolist(), ch_summary_df["Orders_Created"].tolist(), ch_colors, f"<b>{tot_ord_created:,}</b><br>Orders"), use_container_width=True, on_select="rerun", selection_mode="points", key="comb_ord_donut")
      _update_cross_filter("comb", "channel", _extract_click_val(ev_dn2, "label"))
    _html("</div>")

  with d_col3:
    _html('<div class="card-box"><div class="card-title">📋 Channel-Wise Logic & Reconciliation Summary</div>')
    _safe_dataframe(ch_summary_df, use_container_width=True, height=275, hide_index=True)
    daily_export_df = daily_agg.drop(columns=["Date_Label"]).copy()
    st.download_button(
        label="📊 Download Combined Omnichannel Report (Excel)",
        data=_to_excel_bytes({"Channel_Summary": ch_summary_df, "Daily_Combined_Trend": daily_export_df, "Daily_By_Channel": raw_daily_comb}),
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
    st.warning(f"Model file `{MODEL_FILENAME}` was not found.")
    return
  df_orders, df_disp, _ = load_model_excel(model_src)
  valid_dates = df_orders["Order_Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid dates found in Order_Date.")
    return

  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
  init_date = _resolve_default_latest_date(min_d, max_d)
  if "_daily_boot_seen" not in st.session_state:
    st.session_state["_daily_boot_seen"] = True
    st.session_state["arth_daily_date"] = init_date

  b1, b2 = st.columns([1.8, 1.0])
  with b1:
    _html('<div class="main-banner"><div class="main-h1">Arth life Daily Analysis</div><div class="main-sub">Click any 7-day bar to jump to that date</div></div>')
  with b2:
    selected_date = st.date_input("📅 Select Particular Date (Auto 7 Days)", value=init_date, min_value=min_d, max_value=max_d, key="arth_daily_date")

  start_7d = selected_date - datetime.timedelta(days=6)
  dates_7d = [start_7d + datetime.timedelta(days=i) for i in range(7)]
  f_orders = df_orders.copy()
  f_orders["Base_Order_ID"] = f_orders["Base_Order_ID"].astype(str).str.strip()
  f_orders["_ord_d"] = f_orders["Order_Date_dt"].dt.date
  fin_low = f_orders["Financial_Status"].fillna("").astype(str).str.strip().str.lower()
  valid_orders = f_orders[~fin_low.isin(["voided", "cancelled"])].copy()

  rows_7d = []
  for d_k in dates_7d:
    odf_k = valid_orders[valid_orders["_ord_d"] == d_k]
    rows_7d.append({
        "Date": d_k.strftime("%d %b"),
        "ISO": d_k.isoformat(),
        "Orders": int(odf_k["Base_Order_ID"].nunique()),
        "Revenue": float(odf_k["Order_Total"].sum()),
    })
  df_7d = pd.DataFrame(rows_7d)

  fig_7d = go.Figure(go.Bar(x=df_7d["Date"], y=df_7d["Orders"], marker=dict(color="#4F46E5", cornerradius=6), text=df_7d["Orders"], textposition="outside"))
  _style_fig(fig_7d, height=340, showlegend=False)
  ev_7d = st.plotly_chart(fig_7d, use_container_width=True, on_select="rerun", selection_mode="points", key="daily_7d_chart")
  clicked_lbl = _extract_click_val(ev_7d, "x")
  if clicked_lbl:
    match_rows = df_7d[df_7d["Date"] == clicked_lbl]
    if not match_rows.empty:
      target_d = datetime.date.fromisoformat(match_rows.iloc[0]["ISO"])
      if target_d != selected_date:
        st.session_state["arth_daily_date"] = target_d
        st.rerun()

  _safe_dataframe(df_7d.drop(columns=["ISO"]), use_container_width=True, hide_index=True)


# ==============================================================================
# 8. PAGE 2: SHOPIFY ANALYSIS (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_shopify_page():
  if model_src is None:
    st.warning(f"Model file `{MODEL_FILENAME}` was not found.")
    return
  df_orders, df_disp, df_rev = load_model_excel(model_src)
  valid_order_dates = df_orders["Order_Date_dt"].dropna()
  if valid_order_dates.empty:
    st.error("No valid dates found in Order_Date.")
    return

  min_d, max_d = valid_order_dates.min().date(), valid_order_dates.max().date()
  avail_months_shp = sorted(valid_order_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True)
  latest_m_shp = avail_months_shp[0]
  def_end_shp = _resolve_default_latest_date(min_d, max_d)
  def_start_shp, _ = _month_bounds(latest_m_shp, min_d, def_end_shp)
  _sync_refresh_dates("shp", min_d, max_d, def_start_shp, def_end_shp)

  _html(f'<div class="exec-banner"><div class="exec-banner-left">{LOGO_BANNER_HTML}<div><div class="exec-title">ARTH LIFE Kids Fashion — Shopify Analysis</div><div class="exec-sub">Click any Daily bar to cross-filter</div></div></div><div class="exec-pill">📅 {st.session_state["shp_start_date"].strftime("%d %b %Y")} — {st.session_state["shp_end_date"].strftime("%d %b %Y")}</div></div>')

  f1, f2, f3, f4 = st.columns([1.15, 1.05, 1.0, 1.0])
  with f1:
    sel_m_shp = st.selectbox("🗓️ Month-wise Filter", ["Latest Month (" + latest_m_shp + ")"] + avail_months_shp + ["All Available Dates"], index=0, key="shp_month_sel")
  with f2:
    preset = st.selectbox("📅 Quick Preset", ["Month / Latest", "All Available Dates"], index=0, key="shp_preset")

  if preset == "All Available Dates" or sel_m_shp == "All Available Dates":
    p_s, p_e = min_d, max_d
  else:
    chosen_m = latest_m_shp if sel_m_shp.startswith("Latest Month") else sel_m_shp
    p_s, p_e = _month_bounds(chosen_m, min_d, max_d)

  if st.session_state.get("_shp_last_choice") != (sel_m_shp, preset):
    st.session_state["_shp_last_choice"] = (sel_m_shp, preset)
    st.session_state["shp_start_date"] = p_s
    st.session_state["shp_end_date"] = p_e
    st.rerun()

  with f3:
    start_date = st.date_input("📅 Start Date", min_value=min_d, max_value=max_d, key="shp_start_date")
  with f4:
    end_date = st.date_input("📅 End Date", min_value=min_d, max_value=max_d, key="shp_end_date")
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_orders = df_orders[(df_orders["Order_Date_dt"].dt.date >= start_date) & (df_orders["Order_Date_dt"].dt.date <= end_date)].copy()
  base_oid_col = _find_col(p_orders, ["Base_Order_ID", "Order_ID", "Name"])
  if base_oid_col:
    p_orders[base_oid_col] = p_orders[base_oid_col].astype(str).str.strip()

  xf_shp = _render_cross_filter_bar("shp", {"date_lbl": "Order Date"})
  if xf_shp and xf_shp[0] == "date_lbl":
    p_orders = p_orders[p_orders["Order_Date_dt"].dt.strftime("%d %b") == xf_shp[1]].copy()

  p_orders_uniq = p_orders.drop_duplicates(subset=[base_oid_col]).copy() if base_oid_col else p_orders.copy()
  tot_ord = int(p_orders_uniq[base_oid_col].nunique()) if base_oid_col else len(p_orders_uniq)
  gross_rev = float(p_orders_uniq["Order_Total"].sum()) if "Order_Total" in p_orders_uniq.columns else 0.0

  k1, k2 = st.columns(2)
  k1.metric("Unique Orders", f"{tot_ord:,}")
  k2.metric("Gross Revenue", f"₹{gross_rev:,.2f}")

  if not p_orders_uniq.empty:
    p_orders_uniq["d_only"] = p_orders_uniq["Order_Date_dt"].dt.date
    daily = p_orders_uniq.groupby("d_only").agg(Orders=(base_oid_col, "nunique"), Revenue=("Order_Total", "sum")).reset_index().sort_values("d_only")
    daily["Date_Label"] = pd.to_datetime(daily["d_only"]).dt.strftime("%d %b")
    fig_dual = make_subplots(specs=[[{"secondary_y": True}]])
    fig_dual.add_trace(go.Bar(x=daily["Date_Label"], y=daily["Orders"], name="Unique Orders", marker=dict(color="#6366F1", cornerradius=6)), secondary_y=False)
    fig_dual.add_trace(go.Scatter(x=daily["Date_Label"], y=daily["Revenue"], name="Revenue (₹)", mode="lines+markers", line=dict(color="#EC4899", width=3, shape="spline")), secondary_y=True)
    _style_fig(fig_dual, height=390, hovermode="closest")
    ev_shp = st.plotly_chart(fig_dual, use_container_width=True, on_select="rerun", selection_mode="points", key="shp_daily_chart")
    _update_cross_filter("shp", "date_lbl", _extract_click_val(ev_shp, "x"))

  _safe_dataframe(p_orders_uniq, use_container_width=True, height=260, hide_index=True)


# ==============================================================================
# 9. PAGE 3: MYNTRA ORDER_FLOW (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_myntra_page():
  if myntra_src is None:
    st.warning(f"File `{MYNTRA_CONSOLIDATED_NAME}` was not found.")
    return
  df_all, audit_info = load_myntra_data(myntra_src)
  if df_all.empty or df_all["order_date_dt"].dropna().empty:
    st.error("No valid order_date values in Myntra data.")
    return

  valid_dates = df_all["order_date_dt"].dropna()
  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
  avail_months = sorted(valid_dates.dt.to_period("M").astype(str).unique().tolist(), reverse=True)
  latest_m = avail_months[0]

  src_id = f"{audit_info.get('full_path')}_{len(df_all)}_{max_d}"
  if st.session_state.get("_active_src_id") != src_id:
    st.session_state["_active_src_id"] = src_id
    st.session_state["myn_start"], st.session_state["myn_end"] = min_d, max_d
    st.session_state["_last_m"] = "All Available Dates"

  _html(f'<div class="exec-banner myntra"><div><div class="exec-title">ARTH LIFE Kids Fashion — Myntra Order_Flow Hub</div><div class="exec-sub">Click Month bars or State bars to cross-filter</div></div><div class="exec-pill">📅 {st.session_state["myn_start"].strftime("%d %b %Y")} — {st.session_state["myn_end"].strftime("%d %b %Y")}</div></div>')

  f1, f2, f3 = st.columns([1.2, 1.0, 1.0])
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
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_df = df_all[(df_all["order_date_dt"].dt.date >= start_date) & (df_all["order_date_dt"].dt.date <= end_date)].copy()
  xf_myn = _render_cross_filter_bar("myn", {"month": "Month", "state": "State"})
  if xf_myn:
    if xf_myn[0] == "month":
      p_df = p_df[p_df["Month_Label"] == xf_myn[1]].copy()
    elif xf_myn[0] == "state":
      p_df = p_df[p_df["State_Full"] == xf_myn[1]].copy()

  if p_df.empty:
    st.info("No Myntra records for current filter.")
    return

  c1, c2 = st.columns(2)
  with c1:
    monthly = p_df.groupby(["Year_Month", "Month_Label"], as_index=False).agg(Gross=("seller_paid_amount", "sum")).sort_values("Year_Month")
    fig_m = go.Figure(go.Bar(x=monthly["Month_Label"], y=monthly["Gross"], marker=dict(color="#2563EB", cornerradius=6)))
    _style_fig(fig_m, height=340, showlegend=False)
    ev_m = st.plotly_chart(fig_m, use_container_width=True, on_select="rerun", selection_mode="points", key="myn_m_chart")
    _update_cross_filter("myn", "month", _extract_click_val(ev_m, "x"))

  with c2:
    st_df = p_df.groupby("State_Full", as_index=False).agg(Units=("Unit_Key", "count")).sort_values("Units", ascending=True).tail(10)
    fig_s = go.Figure(go.Bar(y=st_df["State_Full"], x=st_df["Units"], orientation="h", marker=dict(color="#10B981", cornerradius=6)))
    _style_fig(fig_s, height=340, showlegend=False)
    ev_s = st.plotly_chart(fig_s, use_container_width=True, on_select="rerun", selection_mode="points", key="myn_s_chart")
    _update_cross_filter("myn", "state", _extract_click_val(ev_s, "y"))

  _safe_dataframe(p_df, use_container_width=True, height=260, hide_index=True)


# ==============================================================================
# 10. PAGE 4: NYKAA ANALYSIS (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_nykaa_page():
  if nykaa_src is None:
    st.warning(f"File `{NYKAA_DEFAULT_NAME}` was not found.")
    return
  df_all = load_nykaa_data(nykaa_src)
  valid_dates = df_all["Order_Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid Order Date in Nykaa data.")
    return

  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
  _sync_refresh_dates("nykaa", min_d, max_d, min_d, max_d)

  _html(f'<div class="exec-banner nykaa"><div class="exec-banner-left">{LOGO_BANNER_HTML}<div><div class="exec-title">ARTH LIFE Kids Fashion — Nykaa Analysis</div><div class="exec-sub">Click Status slice or Daily bar to cross-filter</div></div></div><div class="exec-pill">📅 {min_d.strftime("%d %b %Y")} — {max_d.strftime("%d %b %Y")}</div></div>')

  c1, c2 = st.columns(2)
  with c1:
    start_date = st.date_input("📅 Start Date", min_value=min_d, max_value=max_d, key="nykaa_start_date")
  with c2:
    end_date = st.date_input("📅 End Date", min_value=min_d, max_value=max_d, key="nykaa_end_date")
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_df = df_all[(df_all["Order_Date_dt"].dt.date >= start_date) & (df_all["Order_Date_dt"].dt.date <= end_date)].copy()
  xf_nyk = _render_cross_filter_bar("nyk", {"status": "Order Status", "date_lbl": "Order Date"})
  if xf_nyk:
    if xf_nyk[0] == "status":
      p_df = p_df[p_df["Status_Clean"] == xf_nyk[1]].copy()
    elif xf_nyk[0] == "date_lbl":
      p_df = p_df[p_df["Order_Date_dt"].dt.strftime("%d %b") == xf_nyk[1]].copy()

  if p_df.empty:
    st.info("No Nykaa orders for current filter.")
    return

  st_tbl = p_df.groupby("Status_Clean", as_index=False).agg(Unique_Orders=("Order_Key", "nunique"))
  left, right = st.columns(2)
  with left:
    ev_dn = st.plotly_chart(_make_donut_fig(st_tbl["Status_Clean"].tolist(), st_tbl["Unique_Orders"].tolist(), ["#10B981", "#F59E0B", "#EF4444", "#0EA5E9"], f"<b>{int(p_df['Order_Key'].nunique()):,}</b><br>Orders"), use_container_width=True, on_select="rerun", selection_mode="points", key="ny_dn")
    _update_cross_filter("nyk", "status", _extract_click_val(ev_dn, "label"))

  with right:
    p_df["d_lbl"] = p_df["Order_Date_dt"].dt.strftime("%d %b")
    d_tbl = p_df.groupby("d_lbl", as_index=False).agg(Orders=("Order_Key", "nunique"))
    fig_d = go.Figure(go.Bar(x=d_tbl["d_lbl"], y=d_tbl["Orders"], marker=dict(color="#6366F1", cornerradius=6)))
    _style_fig(fig_d, height=370, showlegend=False)
    ev_d = st.plotly_chart(fig_d, use_container_width=True, on_select="rerun", selection_mode="points", key="ny_day")
    _update_cross_filter("nyk", "date_lbl", _extract_click_val(ev_d, "x"))

  _safe_dataframe(p_df.drop(columns=["d_lbl"], errors="ignore"), use_container_width=True, height=260, hide_index=True)


# ==============================================================================
# 11. PAGE 5: EXHIBITION & B2B (INTERACTIVE CROSS-FILTER)
# ==============================================================================
def render_exhibition_b2b_page():
  if exhib_src is None:
    st.warning(f"File `{EXHIB_B2B_DEFAULT_NAME}` was not found.")
    return
  df_sales, df_exp, _ = load_exhibition_b2b_data(exhib_src)
  if df_sales.empty:
    st.error("No valid sales records found.")
    return
  valid_dates = df_sales["Date_dt"].dropna()
  if valid_dates.empty:
    st.error("No valid dates found.")
    return

  min_d, max_d = valid_dates.min().date(), valid_dates.max().date()
  _sync_refresh_dates("exb", min_d, max_d, min_d, max_d)

  _html(f'<div class="exec-banner combined"><div class="exec-banner-left">{LOGO_BANNER_HTML}<div><div class="exec-title">ARTH LIFE Kids Fashion — Exhibition & B2B Analysis</div><div class="exec-sub">Click Month bar or City bar to cross-filter</div></div></div><div class="exec-pill">🎪 {min_d.strftime("%d %b %Y")} — {max_d.strftime("%d %b %Y")}</div></div>')

  c1, c2 = st.columns(2)
  with c1:
    start_date = st.date_input("📅 Start Date", min_value=min_d, max_value=max_d, key="exb_start_date")
  with c2:
    end_date = st.date_input("📅 End Date", min_value=min_d, max_value=max_d, key="exb_end_date")
  if start_date > end_date:
    st.error("Start Date must be on or before End Date.")
    return

  p_sales = df_sales[(df_sales["Date_dt"].dt.date >= start_date) & (df_sales["Date_dt"].dt.date <= end_date)].copy()
  xf_exb = _render_cross_filter_bar("exb", {"month": "Month", "city": "City"})
  if xf_exb:
    if xf_exb[0] == "month":
      p_sales = p_sales[p_sales["Year_Month"] == xf_exb[1]].copy()
    elif xf_exb[0] == "city":
      p_sales = p_sales[p_sales["City"] == xf_exb[1]].copy()

  if p_sales.empty:
    st.info("No sales for current filter.")
    return

  l_col, r_col = st.columns(2)
  with l_col:
    m_s = p_sales.groupby("Year_Month", as_index=False).agg(Net=("Net_Revenue", "sum")).sort_values("Year_Month")
    fig_m = go.Figure(go.Bar(x=m_s["Year_Month"], y=m_s["Net"], marker=dict(color="#4F46E5", cornerradius=6)))
    _style_fig(fig_m, height=340, showlegend=False)
    ev_m = st.plotly_chart(fig_m, use_container_width=True, on_select="rerun", selection_mode="points", key="exb_m_chart")
    _update_cross_filter("exb", "month", _extract_click_val(ev_m, "x"))

  with r_col:
    c_s = p_sales.groupby("City", as_index=False).agg(Net=("Net_Revenue", "sum")).sort_values("Net", ascending=True).tail(10)
    fig_c = go.Figure(go.Bar(y=c_s["City"], x=c_s["Net"], orientation="h", marker=dict(color="#0EA5E9", cornerradius=6)))
    _style_fig(fig_c, height=340, showlegend=False)
    ev_c = st.plotly_chart(fig_c, use_container_width=True, on_select="rerun", selection_mode="points", key="exb_c_chart")
    _update_cross_filter("exb", "city", _extract_click_val(ev_c, "y"))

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
# ==============================================================================
# 9. PAGE 3: MYNTRA ORDER_FLOW COHORT, KPIs & RECONCILIATION (INTERACTIVE CROSS-FILTER)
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
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Myntra Order_Flow Hub</div>
                <div class="exec-sub">File: <b>{audit_info.get('file_name')}</b> • Click Month bars, State bars, or Category bars to cross-filter</div>
            </div>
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
        key="myn_m_sel",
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
        "🔀 Final Status (2-Col Logic)",
        status_opts,
        default=status_opts,
        key="myn_st_ms",
    )
  with f5:
    sel_pms = st.multiselect(
        "💳 Payment Mode", pm_opts, default=pm_opts, key="myn_pm_ms"
    )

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
          "category": "Article Category",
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
    st.info("Selected filters madhe kontyahi Myntra orders nahit.")
    return

  def _calc_metrics(sub: pd.DataFrame):
    if sub.empty:
      return dict(
          units=0, orders=0, gross=0.0, net_deliv=0.0,
          deliv_comm=0.0, deliv=0, rto=0, cr=0, exch=0,
          in_tr=0, rto_val=0.0, cr_val=0.0,
      )
    fs = sub["Final_Status"]
    deliv_m = fs == "Delivered"
    rto_m = fs == "RTO"
    cr_m = fs == "Customer Return"
    exch_m = fs == "Exchange"
    int_m = fs == "In Transit"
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
  d_units = _fmt_period_delta(cm["units"], pm["units"])

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Units / Orders</div><div class="kpi-val">{cm["units"]:,} Units</div><span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{cm["orders"]:,} Orders · {d_units}</span></div><div class="kpi-ico" style="background:#EEF2FF;">🛍️</div></div>')
  with k2:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Gross Seller Payable</div><div class="kpi-val">₹{cm["gross"]:,.0f}</div><span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">AOV ₹{aov:,.0f} · ASP ₹{asp:,.0f}</span></div><div class="kpi-ico" style="background:#F5F3FF;">💰</div></div>')
  with k3:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Net Delivered Revenue</div><div class="kpi-val">₹{cm["net_deliv"]:,.0f}</div><span class="kpi-tag" style="background:#ECFDF5; color:#059669;">{net_share_pct:.1f}% Retained · Payout ₹{est_payout:,.0f}</span></div><div class="kpi-ico" style="background:#ECFDF5;">📈</div></div>')
  with k4:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Cohort RTO Rate</div><div class="kpi-val">{rto_pct:.1f}%</div><span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">{cm["rto"]:,} Units · ₹{cm["rto_val"]:,.0f}</span></div><div class="kpi-ico" style="background:#FEF2F2;">↩️</div></div>')
  with k5:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Cohort Cust. Return %</div><div class="kpi-val">{cr_pct:.1f}%</div><span class="kpi-tag" style="background:#FFFBEB; color:#D97706;">{cm["cr"]:,} Units · ₹{cm["cr_val"]:,.0f}</span></div><div class="kpi-ico" style="background:#FFFBEB;">📥</div></div>')

  st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
  s1, s2, s3, s4 = st.columns(4)
  with s1:
    _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">Delivered Units</div><div class="sub-kpi-val">{cm["deliv"]:,} ({cm["deliv"]/max(cm["units"],1)*100:.1f}%)</div></div><div class="sub-kpi-ico" style="background:#ECFDF5;">🚚</div></div>')
  with s2:
    _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">In-Transit / Exchange</div><div class="sub-kpi-val">{cm["in_tr"]:,} / {cm["exch"]:,}</div></div><div class="sub-kpi-ico" style="background:#ECFEFF;">📦</div></div>')
  with s3:
    _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">Delivered Commission</div><div class="sub-kpi-val">₹{cm["deliv_comm"]:,.0f}</div></div><div class="sub-kpi-ico" style="background:#F3E8FF;">🏷️</div></div>')
  with s4:
    _html(f'<div class="sub-kpi"><div><div class="sub-kpi-lbl">RTO + Cust. Return Leakage</div><div class="sub-kpi-val">₹{(cm["rto_val"] + cm["cr_val"]):,.0f}</div></div><div class="sub-kpi-ico" style="background:#FEF2F2;">💸</div></div>')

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
          Exchange=("Final_Status", lambda s: (s == "Exchange").sum()),
          In_Transit=("Final_Status", lambda s: (s == "In Transit").sum()),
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

  two_col_summary = (
      p_df.groupby(
          ["order_item_status_clean", "return_type_clean", "Final_Status"],
          as_index=False,
      )
      .agg(
          Units=("Unit_Key", "count"),
          Unique_Orders=("Unique_Order_Key", "nunique"),
          Gross_Seller_Paid=("seller_paid_amount", "sum"),
      )
      .sort_values("Units", ascending=False)
      .reset_index(drop=True)
  )
  two_col_summary["Gross_Seller_Paid"] = two_col_summary[
      "Gross_Seller_Paid"
  ].round(2)

  tab1, tab2, tab3, tab4 = st.tabs([
      "📈 Cohort Trends & 2-Col Status",
      "🗺️ States & RTO/Return Control",
      "👗 Categories & Top SKUs",
      "📋 Orders, Reconciliation & Excel",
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
              text=[f"₹{v/1000:.1f}K" for v in monthly["Gross"]],
              textposition="outside",
              cliponaxis=False,
          )
      )
      fig_mgn.add_trace(
          go.Bar(
              x=monthly["Month_Label"],
              y=monthly["Net"],
              name="Net Delivered (₹)",
              marker=dict(color="#10B981", cornerradius=6),
              text=[f"₹{v/1000:.1f}K" for v in monthly["Net"]],
              textposition="outside",
              cliponaxis=False,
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
          key="myn_mgn_chart",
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
              mode="lines+markers+text",
              fill="tozeroy",
              fillcolor="rgba(245,158,11,0.08)",
              line=dict(color="#F59E0B", width=3, shape="spline"),
              text=[f"{v:.1f}%" for v in monthly["CR_%"]],
              textposition="top center",
          )
      )
      fig_tr.add_trace(
          go.Scatter(
              x=monthly["Month_Label"],
              y=monthly["RTO_%"],
              name="RTO %",
              mode="lines+markers+text",
              fill="tozeroy",
              fillcolor="rgba(239,68,68,0.08)",
              line=dict(color="#EF4444", width=3, shape="spline"),
              text=[f"{v:.1f}%" for v in monthly["RTO_%"]],
              textposition="bottom center",
          )
      )
      _style_fig(fig_tr, height=360, hovermode="closest")
      fig_tr.update_yaxes(
          range=[
              0,
              max(
                  float(max(monthly["CR_%"].max(), monthly["RTO_%"].max()))
                  * 1.32,
                  45.0,
              ),
          ],
          ticksuffix="%",
      )
      ev_tr = st.plotly_chart(
          fig_tr,
          use_container_width=True,
          on_select="rerun",
          selection_mode="points",
          key="myn_tr_chart",
      )
      _update_cross_filter("myn", "month", _extract_click_val(ev_tr, "x"))
      _html("</div>")

    f_l, f_r = st.columns([1.1, 1.2])
    with f_l:
      _html(
          '<div class="card-box"><div class="card-title">🔍 Two-Column Status'
          " Breakdown (order_item_status + return_type)</div>"
      )
      _safe_dataframe(two_col_summary, height=340, hide_index=True)
      _html("</div>")

    with f_r:
      _html(
          '<div class="card-box"><div class="card-title">📋 Monthly Cohort'
          " Reconciliation Table</div>"
      )
      m_view = monthly[[
          "Month_Label", "Units", "Orders", "Gross", "Net",
          "Delivered", "RTO", "RTO_Amt", "RTO_%", "Cust_Return", "CR_Amt", "CR_%",
      ]].copy()
      for col in ["Gross", "Net", "RTO_Amt", "CR_Amt"]:
        m_view[col] = m_view[col].round(0)
      _safe_dataframe(m_view, height=340, hide_index=True)
      _html("</div>")

  with tab2:
    st_l, st_r = st.columns([1.3, 1.0])
    with st_l:
      _html(
          '<div class="card-box"><div class="card-title">🗺️ Top 10 States by'
          " Units (Click state bar to filter)</div>"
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
              Total_Return=(
                  "Final_Status",
                  lambda s: s.isin(["RTO", "Customer Return"]).sum(),
              ),
              Net_INR=(
                  "seller_paid_amount",
                  lambda s: s[
                      p_df.loc[s.index, "Final_Status"] == "Delivered"
                  ].sum(),
              ),
          )
          .sort_values("Units", ascending=False)
          .head(10)
          .sort_values("Units", ascending=True)
          .reset_index(drop=True)
      )
      state_df["RTO_%"] = np.where(
          state_df["Units"] > 0,
          (state_df["RTO"] / state_df["Units"] * 100.0).round(1),
          0.0,
      )
      state_df["Return_%"] = np.where(
          state_df["Units"] > 0,
          (state_df["Total_Return"] / state_df["Units"] * 100.0).round(1),
          0.0,
      )
      fig_st = go.Figure(
          go.Bar(
              y=state_df["State_Full"],
              x=state_df["Units"],
              orientation="h",
              customdata=state_df[
                  ["RTO", "Cust_Return", "Total_Return", "Return_%"]
              ].to_numpy(),
              marker=dict(
                  color=[
                      "#EF4444" if r >= 30.0 else "#2563EB"
                      for r in state_df["RTO_%"]
                  ],
                  cornerradius=6,
              ),
              text=[
                  f"{int(u)} Units | {int(t)} Returns ({pct:.1f}%)"
                  for u, t, pct in zip(
                      state_df["Units"],
                      state_df["Total_Return"],
                      state_df["Return_%"],
                  )
              ],
              textposition="outside",
              cliponaxis=False,
              hovertemplate=(
                  "<b>%{y}</b><br>Units: %{x:,.0f}<br>RTO:"
                  " %{customdata[0]:,.0f}<br>Customer Return:"
                  " %{customdata[1]:,.0f}<br>Total Returns:"
                  " %{customdata[2]:,.0f} (%{customdata[3]:.1f}%)<extra></extra>"
              ),
          )
      )
      _style_fig(
          fig_st,
          height=380,
          margins=dict(l=10, r=115, t=20, b=20),
          showlegend=False,
      )
      fig_st.update_xaxes(
          range=[0, max(float(state_df["Units"].max()) * 1.42, 5.0)]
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
          '<div class="card-box"><div class="card-title">📋 State-Wise Risk &'
          " Net Revenue</div>"
      )
      st_show = state_df.sort_values("Units", ascending=False)[[
          "State_Full", "Units", "Delivered", "RTO", "RTO_%", "Cust_Return", "Net_INR",
      ]].copy()
      st_show["Net_INR"] = st_show["Net_INR"].round(0)
      _safe_dataframe(st_show, height=370, hide_index=True)
      _html("</div>")

    _html(
        '<div class="sec-header-ctrl"><div class="sec-title">🎯 High-Return'
        ' SKUs & Production Action Plan</div><div class="sec-sub">SKUs sorted'
        " by total RTO + Return issues</div></div>"
    )
    m_ctrl = p_df.copy()
    m_ctrl["_is_rto"] = m_ctrl["Final_Status"] == "RTO"
    m_ctrl["_is_ret"] = m_ctrl["Final_Status"].isin(
        ["Customer Return", "Exchange"]
    )
    m_ctrl["_is_issue"] = m_ctrl["_is_rto"] | m_ctrl["_is_ret"]
    sku_ctrl = m_ctrl.groupby("SKU_Clean", as_index=False).agg(
        Total_Units=("Unit_Key", "count"),
        RTO_Units=("_is_rto", "sum"),
        Return_Units=("_is_ret", "sum"),
        Total_Issues=("_is_issue", "sum"),
    )
    sku_ctrl["RTO_%"] = (
        sku_ctrl["RTO_Units"] / sku_ctrl["Total_Units"] * 100
    ).round(1)
    sku_ctrl["Return_%"] = (
        sku_ctrl["Return_Units"] / sku_ctrl["Total_Units"] * 100
    ).round(1)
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
    sku_ctrl["_Priority_Order"] = sku_ctrl["Priority"].map(
        {"P1 - Critical": 1, "P2 - Review": 2, "P3 - Monitor": 3}
    )
    sku_ctrl = sku_ctrl.sort_values(
        ["_Priority_Order", "Total_Issues", "Return_%", "RTO_%"],
        ascending=[True, False, False, False],
    ).drop(columns="_Priority_Order")
    _safe_dataframe(sku_ctrl, height=280, hide_index=True)

  with tab3:
    cat_l, cat_r = st.columns([1.2, 1.0])
    with cat_l:
      _html(
          '<div class="card-box"><div class="card-title">👗 Category-wise'
          " Units (Click category bar to filter)</div>"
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
              text=cat_df["Delivered"],
              textposition="outside",
              cliponaxis=False,
          )
      )
      fig_cat.add_trace(
          go.Bar(
              x=cat_df["Article_Clean"],
              y=cat_df["RTO"],
              name="RTO",
              marker=dict(color="#EF4444", cornerradius=6),
              text=cat_df["RTO"],
              textposition="outside",
              cliponaxis=False,
          )
      )
      fig_cat.add_trace(
          go.Bar(
              x=cat_df["Article_Clean"],
              y=cat_df["Cust_Return"],
              name="Customer Return",
              marker=dict(color="#F59E0B", cornerradius=6),
              text=cat_df["Cust_Return"],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(fig_cat, height=360, hovermode="closest")
      fig_cat.update_layout(barmode="group", bargap=0.22)
      fig_cat.update_yaxes(
          range=[0, max(float(cat_df["Delivered"].max()) * 1.28, 5.0)]
      )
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
          " Units & Net Revenue</div>"
      )
      sku_tbl = (
          p_df.groupby(["SKU_Clean", "Article_Clean"], as_index=False)
          .agg(
              Units=("Unit_Key", "count"),
              Delivered=("Final_Status", lambda s: (s == "Delivered").sum()),
              RTO=("Final_Status", lambda s: (s == "RTO").sum()),
              Cust_Return=(
                  "Final_Status",
                  lambda s: (s == "Customer Return").sum(),
              ),
              Net_INR=(
                  "seller_paid_amount",
                  lambda s: s[
                      p_df.loc[s.index, "Final_Status"] == "Delivered"
                  ].sum(),
              ),
          )
          .sort_values("Units", ascending=False)
          .head(10)
      )
      sku_tbl["Net_INR"] = sku_tbl["Net_INR"].round(0)
      _safe_dataframe(sku_tbl, height=350, hide_index=True)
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
- <b>Dispatch Gap:</b> Order_Flow Gross (₹{audit_info.get('of_gross_all', 0):,.0f}, {audit_info.get('order_flow_rows', 0)} units) − Dispatch Total_Amount (₹{audit_info.get('disp_total_amt', 0):,.0f}, {audit_info.get('disp_rows', 0)} rows) = <b>₹{disp_gap:+,.0f}</b> · Missing in Dispatch: <code>{disp_miss_str}</code><br>
- <b>RTO Sheet Gap:</b> Order_Flow RTO seller_paid_amount (₹{audit_info.get('of_rto_all', 0):,.0f}) − RTO Sheet seller_price (₹{audit_info.get('rto_seller_amt', 0):,.0f}, {audit_info.get('rto_rows', 0)} rows) = <b>₹{rto_gap:+,.0f}</b> (RTO final_amount: ₹{audit_info.get('rto_final_amt', 0):,.0f}) · Missing in RTO Sheet: <code>{rto_miss_str}</code>
            </div>
        </div>
        """)

    tbl_cols = [
        c
        for c in [
            "order_number", "sale_order_code", "item_id", "invoice_number",
            "Order_Create_Date", "Year_Month", "Payment_Mode", "order_item_status",
            "return_type", "Raw_Status_Combo", "Final_Status", "product_sku_code",
            "article_type", "State_Full", "seller_paid_amount", "commission_total_amount",
        ]
        if c in p_df.columns
    ]
    _safe_dataframe(p_df[tbl_cols], height=330, hide_index=True)

    dl1, dl2 = st.columns(2)
    with dl1:
      st.download_button(
          "📊 Download Order_Flow Report (Excel)",
          data=_to_excel_bytes({
              "Order_Flow": p_df[tbl_cols],
              "Two_Col_Status_Summary": two_col_summary,
              "Monthly_Cohort": monthly,
              "RTO": p_df[p_df["Final_Status"] == "RTO"][tbl_cols],
              "Customer_Returns": p_df[p_df["Final_Status"] == "Customer Return"][
                  tbl_cols
              ],
          }),
          file_name=f"Myntra_Order_Flow_Report_{start_date}_{end_date}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          key="dl_myn_xlsx",
      )
    with dl2:
      st.download_button(
          "⬇️ Download Filtered CSV",
          p_df[tbl_cols].to_csv(index=False).encode("utf-8"),
          f"myntra_order_flow_{start_date}_{end_date}.csv",
          "text/csv",
          key="dl_myn_csv",
      )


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
                <div class="exec-sub">Click any Daily bar or Status donut slice to cross-filter KPIs, charts & tables</div>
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
        f" {start_date.strftime('%d %b %Y')} and {end_date.strftime('%d %b %Y')}."
    )
    return

  def _nykaa_metrics(sub_df: pd.DataFrame):
    if sub_df.empty:
      return dict(
          tot_ord=0, tot_rows=0, tot_qty=0, non_canc_df=sub_df.copy(),
          deliv_cnt=0, shipped_cnt=0, rto_cnt=0, ret_cnt=0, exch_cnt=0,
          deliv_exch_cnt=0, canc_cnt=0, gross_rev=0.0, rto_amt=0.0,
          ret_amt=0.0, canc_amt=0.0, net_rev=0.0,
      )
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
    g_rev = float(nc_df["Line Amount"].sum()) if not nc_df.empty else 0.0
    r_a = float(r_df["Line Amount"].sum()) if not r_df.empty else 0.0
    rt_a = float(rt_df["Line Amount"].sum()) if not rt_df.empty else 0.0
    c_a = float(c_df["Line Amount"].sum()) if not c_df.empty else 0.0
    return dict(
        tot_ord=t_ord, tot_rows=t_rows, tot_qty=t_qty, non_canc_df=nc_df,
        deliv_cnt=int(dv_df["Order_Key"].nunique()) if not dv_df.empty else 0,
        shipped_cnt=int(sh_df["Order_Key"].nunique()) if not sh_df.empty else 0,
        rto_cnt=int(r_df["Order_Key"].nunique()) if not r_df.empty else 0,
        ret_cnt=int(rt_df["Order_Key"].nunique()) if not rt_df.empty else 0,
        exch_cnt=int(e_df["Order_Key"].nunique()) if not e_df.empty else 0,
        deliv_exch_cnt=int(de_df["Order_Key"].nunique()) if not de_df.empty else 0,
        canc_cnt=int(c_df["Order_Key"].nunique()) if not c_df.empty else 0,
        gross_rev=g_rev, rto_amt=r_a, ret_amt=rt_a, canc_amt=c_a,
        net_rev=max(g_rev - r_a - rt_a, 0.0),
    )

  cur_n = _nykaa_metrics(p_df)
  prv_n = _nykaa_metrics(prev_df)

  tot_ord = cur_n["tot_ord"]
  tot_rows = cur_n["tot_rows"]
  tot_qty = cur_n["tot_qty"]
  non_canc_df = cur_n["non_canc_df"]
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
  rto_ret_pct = (rto_ret_comb_cnt / max(tot_ord, 1) * 100) if tot_ord > 0 else 0.0
  aov = (
      gross_rev / max(int(non_canc_df["Order_Key"].nunique()), 1)
      if not non_canc_df.empty
      else 0.0
  )

  ord_delta_txt = _fmt_period_delta(tot_ord, prv_n["tot_ord"])
  rto_ret_delta_txt = _fmt_period_delta(
      rto_ret_comb_cnt, prv_n["rto_cnt"] + prv_n["ret_cnt"]
  )
  exch_delta_txt = _fmt_period_delta(exch_cnt, prv_n["exch_cnt"])
  gross_delta_txt = _fmt_period_delta(
      gross_rev, prv_n["gross_rev"], is_currency=True
  )

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Orders Created</div><div class="kpi-val">{tot_ord:,}</div><span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{ord_delta_txt}</span></div><div class="kpi-ico" style="background:#EEF2FF;">🛍️</div></div>')
  with k2:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">RTO / Customer Return</div><div class="kpi-val">{rto_ret_comb_cnt:,} ({rto_ret_pct:.1f}%)</div><span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">{rto_ret_delta_txt}</span></div><div class="kpi-ico" style="background:#FEF2F2;">↩️</div></div>')
  with k3:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Exchange Count (Unique)</div><div class="kpi-val">{exch_cnt:,}</div><span class="kpi-tag" style="background:#F3E8FF; color:#7C3AED;">{exch_delta_txt} · Deliv Exch: {deliv_exch_cnt:,}</span></div><div class="kpi-ico" style="background:#F3E8FF;">🔄</div></div>')
  with k4:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Gross Revenue</div><div class="kpi-val">₹{gross_rev:,.2f}</div><span class="kpi-tag" style="background:#FDF2F8; color:#BE185D;">{gross_delta_txt}</span></div><div class="kpi-ico" style="background:#FDF2F8;">💰</div></div>')
  with k5:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Net Revenue</div><div class="kpi-val">₹{net_rev:,.2f}</div><span class="kpi-tag" style="background:#ECFDF5; color:#059669;">AOV: ₹{aov:,.0f} · Excl. RTO & Ret</span></div><div class="kpi-ico" style="background:#ECFDF5;">📈</div></div>')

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
          " Orders & Revenue Trend (Click day bar to filter)</div>"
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

      fig_dual = make_subplots(specs=[[{"secondary_y": True}]])
      fig_dual.add_trace(
          go.Bar(
              x=daily["Date_Label"],
              y=daily["Orders"],
              name="Unique Orders",
              marker=dict(color="#6366F1", cornerradius=6),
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
              line=dict(color="#EC4899", width=3, shape="spline"),
          ),
          secondary_y=True,
      )
      _style_fig(
          fig_dual,
          height=400,
          margins=dict(l=15, r=15, t=40, b=60),
          hovermode="closest",
      )
      fig_dual.update_layout(bargap=0.28)
      fig_dual.update_xaxes(tickangle=-45, nticks=18)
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
          " (Click slice to filter)</div>"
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

  with tab2:
    r1, r2, r3 = st.columns(3)
    r1.metric("RTO Unique Orders", f"{rto_cnt:,}", f"₹{rto_amt:,.2f}")
    r2.metric(
        "Customer Returned Unique Orders", f"{ret_cnt:,}", f"₹{ret_amt:,.2f}"
    )
    r3.metric("Cancelled Unique Orders", f"{canc_cnt:,}", f"₹{canc_amt:,.2f}")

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
            "Web Order No", "Order_Create_Date", "Order Date",
            "Customer Name", "SKU Code", "SKU Name", "Order Type",
            "Qty", "Unit Price", "Line Amount", "Status", "Ship by Date",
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
# 11. PAGE 5: EXHIBITION & B2B ANALYSIS (INTERACTIVE CROSS-FILTER)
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

  disp_s = min(max(st.session_state.get("exb_start_date", min_d), min_d), max_d)
  disp_e = min(max(st.session_state.get("exb_end_date", max_d), min_d), max_d)

  _html(f"""
    <div class="exec-banner combined">
        <div class="exec-banner-left">
            {LOGO_BANNER_HTML}
            <div>
                <div class="exec-title">ARTH LIFE Kids Fashion — Exhibition & B2B Analysis</div>
                <div class="exec-sub">Click Month bars, City bars, SKU bars, Payment slices, or Expense categories to cross-filter</div>
            </div>
        </div>
        <div class="exec-pill">🎪 Selected: {disp_s.strftime('%d %b %Y')} — {disp_e.strftime('%d %b %Y')}</div>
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
        "🏷️ Sale Type",
        options=all_types,
        default=all_types,
        key="exb_sale_type",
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
          "event": "Event / Channel",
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
    elif f_type == "event":
      prefix_v = f_val.rstrip(".")
      p_sales = p_sales[
          p_sales["Channel_Name"].str.startswith(prefix_v, na=False)
      ].copy()
      if not p_exp.empty:
        p_exp = p_exp[
            p_exp["Channel_Name"].str.startswith(prefix_v, na=False)
        ].copy()

  tot_gross_sales = float(p_sales["Total_Amount"].sum()) if not p_sales.empty else 0.0
  tot_discount = float(p_sales["Discount"].sum()) if not p_sales.empty else 0.0
  tot_net_sales = float(p_sales["Net_Revenue"].sum()) if not p_sales.empty else 0.0
  exhib_net = (
      float(p_sales[p_sales["Sale_Type"] == "Exhibition"]["Net_Revenue"].sum())
      if not p_sales.empty
      else 0.0
  )
  b2b_net = (
      float(p_sales[p_sales["Sale_Type"] == "B2B"]["Net_Revenue"].sum())
      if not p_sales.empty
      else 0.0
  )
  tot_qty = int(p_sales["Quantity"].sum()) if not p_sales.empty else 0
  tot_bills = int(p_sales["Bill_Or_Voucher_No"].nunique()) if not p_sales.empty else 0
  tot_op_exp = float(p_exp["Amount"].sum()) if not p_exp.empty else 0.0
  net_contribution = tot_net_sales - tot_op_exp
  exp_ratio_pct = (
      (tot_op_exp / tot_net_sales * 100.0) if tot_net_sales > 0 else 0.0
  )

  k1, k2, k3, k4, k5 = st.columns(5)
  with k1:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Net Sales</div><div class="kpi-val">₹{tot_net_sales:,.0f}</div><span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">Gross: ₹{tot_gross_sales:,.0f} · Disc: ₹{tot_discount:,.0f}</span></div><div class="kpi-ico" style="background:#EEF2FF;">💰</div></div>')
  with k2:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Exhibition / B2B Split</div><div class="kpi-val">₹{exhib_net/1e5:.2f}L / ₹{b2b_net/1e5:.2f}L</div><span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">Exhib {exhib_net/max(tot_net_sales,1)*100:.1f}% · B2B {b2b_net/max(tot_net_sales,1)*100:.1f}%</span></div><div class="kpi-ico" style="background:#F5F3FF;">🏪</div></div>')
  with k3:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Total Units & Bills</div><div class="kpi-val">{tot_qty:,} Qty</div><span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">{tot_bills:,} Unique Bills / Vouchers</span></div><div class="kpi-ico" style="background:#ECFEFF;">📦</div></div>')
  with k4:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Operating Expenses</div><div class="kpi-val">₹{tot_op_exp:,.0f}</div><span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">{exp_ratio_pct:.1f}% of Net Sales</span></div><div class="kpi-ico" style="background:#FEF2F2;">💸</div></div>')
  with k5:
    _html(f'<div class="kpi-card"><div><div class="kpi-lbl">Net Contribution</div><div class="kpi-val">₹{net_contribution:,.0f}</div><span class="kpi-tag" style="background:#ECFDF5; color:#059669;">Sales − Operating Expenses</span></div><div class="kpi-ico" style="background:#ECFDF5;">📈</div></div>')

  st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

  if not p_sales.empty:
    s1_l, s1_r = st.columns([1.6, 1.1])
    with s1_l:
      _html(
          '<div class="card-box"><div class="card-title">📊 Monthly Net Sales'
          " Trend (Click month bar)</div>"
      )
      m_sales = (
          p_sales.groupby(["Year_Month", "Sale_Type"])["Net_Revenue"]
          .sum()
          .unstack(fill_value=0.0)
          .sort_index()
      )
      if not m_sales.empty:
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
        _style_fig(
            fig_ms,
            height=370,
            margins=dict(l=12, r=12, t=32, b=30),
            hovermode="closest",
        )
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
      if not city_s.empty:
        fig_city = go.Figure(
            go.Bar(
                y=city_s["City"],
                x=city_s["Net_Revenue"],
                orientation="h",
                marker=dict(color="#0EA5E9", cornerradius=7),
            )
        )
        _style_fig(
            fig_city,
            height=370,
            margins=dict(l=10, r=65, t=20, b=20),
            showlegend=False,
        )
        ev_city = st.plotly_chart(
            fig_city,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="exb_city_sales",
        )
        _update_cross_filter("exb", "city", _extract_click_val(ev_city, "y"))
      _html("</div>")

    s2_l, s2_r = st.columns([1.2, 1.0])
    with s2_l:
      _html(
          '<div class="card-box"><div class="card-title">🏆 Top 10 SKUs by'
          " Net Revenue (Click SKU bar)</div>"
      )
      top_sku = (
          p_sales[p_sales["SKU_Clean"].str.upper() != "UNKNOWN"]
          .groupby("SKU_Clean")
          .agg(Net_Revenue=("Net_Revenue", "sum"), Qty=("Quantity", "sum"))
          .sort_values("Net_Revenue", ascending=False)
          .head(10)
          .iloc[::-1]
          .reset_index()
      )
      if not top_sku.empty:
        fig_sku = go.Figure(
            go.Bar(
                y=top_sku["SKU_Clean"],
                x=top_sku["Net_Revenue"],
                orientation="h",
                marker=dict(color="#8B5CF6", cornerradius=6),
            )
        )
        _style_fig(
            fig_sku,
            height=360,
            margins=dict(l=10, r=95, t=15, b=15),
            showlegend=False,
        )
        ev_sku = st.plotly_chart(
            fig_sku,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="exb_top_sku",
        )
        _update_cross_filter("exb", "sku", _extract_click_val(ev_sku, "y"))
      _html("</div>")

    with s2_r:
      _html(
          '<div class="card-box"><div class="card-title">💳 Payment Method'
          " Mix (Click slice)</div>"
      )
      pm_df = (
          p_sales.groupby("Payment_Method")["Net_Revenue"]
          .sum()
          .reset_index()
          .sort_values("Net_Revenue", ascending=False)
      )
      pm_df = pm_df[pm_df["Net_Revenue"] > 0]
      if not pm_df.empty:
        ev_pm = st.plotly_chart(
            _make_donut_fig(
                pm_df["Payment_Method"].tolist(),
                pm_df["Net_Revenue"].tolist(),
                ["#4F46E5", "#10B981", "#0EA5E9", "#F59E0B", "#EC4899", "#8B5CF6"],
                f"<b>₹{tot_net_sales/1e5:.2f}L</b><br>Net Sales",
            ),
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="exb_pm_donut",
        )
        _update_cross_filter("exb", "pm", _extract_click_val(ev_pm, "label"))
      _html("</div>")

  if not p_exp.empty:
    e1_l, e1_r = st.columns([1.05, 1.45])
    cat_df = (
        p_exp.groupby("Expense_Category")["Amount"]
        .sum()
        .reset_index()
        .sort_values("Amount", ascending=False)
    )
    cat_df = cat_df[cat_df["Amount"] > 0]

    with e1_l:
      _html(
          '<div class="card-box"><div class="card-title">🍩 Expense Category'
          " Share (Click slice)</div>"
      )
      if not cat_df.empty:
        ev_exp_dn = st.plotly_chart(
            _make_donut_fig(
                cat_df["Expense_Category"].tolist(),
                cat_df["Amount"].tolist(),
                [
                    "#EF4444", "#F97316", "#F59E0B", "#8B5CF6",
                    "#0EA5E9", "#10B981", "#EC4899", "#64748B",
                ],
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

    with e1_r:
      _html(
          '<div class="card-box"><div class="card-title">📊 Expense Category'
          " Breakdown (Click bar)</div>"
      )
      if not cat_df.empty:
        cat_bar = cat_df.head(10).iloc[::-1]
        fig_ecat = go.Figure(
            go.Bar(
                y=cat_bar["Expense_Category"],
                x=cat_bar["Amount"],
                orientation="h",
                marker=dict(color="#EF4444", cornerradius=7),
            )
        )
        _style_fig(
            fig_ecat,
            height=370,
            margins=dict(l=10, r=70, t=20, b=20),
            showlegend=False,
        )
        ev_ecat = st.plotly_chart(
            fig_ecat,
            use_container_width=True,
            on_select="rerun",
            selection_mode="points",
            key="exb_exp_cat_bar",
        )
        _update_cross_filter(
            "exb", "exp_cat", _extract_click_val(ev_ecat, "y")
        )
      _html("</div>")

  ev_sales = (
      p_sales[p_sales["Sale_Type"] == "Exhibition"]
      .groupby("Channel_Name")["Net_Revenue"]
      .sum()
      .rename("Net_Sales")
      if not p_sales.empty
      else pd.Series(dtype=float, name="Net_Sales")
  )
  ev_exp = (
      p_exp.groupby("Channel_Name")["Amount"]
      .sum()
      .rename("Operating_Expenses")
      if not p_exp.empty
      else pd.Series(dtype=float, name="Operating_Expenses")
  )
  ev_pnl = (
      pd.concat([ev_sales, ev_exp], axis=1)
      .fillna(0.0)
      .reset_index()
      .rename(columns={"index": "Channel_Name"})
  )
  if not ev_pnl.empty:
    ev_pnl["Net_Contribution"] = (
        ev_pnl["Net_Sales"] - ev_pnl["Operating_Expenses"]
    ).round(2)
    _safe_dataframe(
        ev_pnl.sort_values("Net_Sales", ascending=False),
        use_container_width=True,
        height=250,
        hide_index=True,
    )
    st.download_button(
        label="📊 Download Exhibition & B2B Sales + Expenses Report (Excel)",
        data=_to_excel_bytes({
            "Event_Sales_vs_Expenses": ev_pnl,
            "Filtered_Sales": p_sales,
            "Operating_Expenses": p_exp,
        }),
        file_name=f"arth_life_exhibition_b2b_{start_date}_{end_date}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_exb_excel",
    )


# ==============================================================================
# 12. INDIVIDUAL & COMBINED PAGE ROUTER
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
