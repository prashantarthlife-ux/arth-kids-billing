import base64
import datetime
import glob
import io
import os
import re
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
      if pd.api.types.is_datetime64tz_dtype(cdf[col]):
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
    .block-container { padding-top: 0.65rem !important; padding-left: 0.75rem !important; padding-right: 0.75rem !important; }
    .login-wrap { margin: 24px auto 14px auto; padding: 24px 18px; border-radius: 18px; }
    .hub-topbar, .main-banner, .card-box, .viz-card { padding: 12px 14px; border-radius: 14px; }
    .hub-brand-title { font-size: 15.5px; }
    .exec-banner { padding: 14px 16px; border-radius: 16px; flex-direction: column; align-items: flex-start; gap: 10px; }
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
  stem, ext = os.path.splitext(str(name or "").lower().strip())
  stem_clean = re.sub(r"[^a-z0-9]+", "", stem)
  return f"{stem_clean}{ext}"


def _find_local_file(candidates: list, globs: list = None, keyword_tokens: list = None):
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
  if df is None or df.empty:
    return None
  col_map = {str(c).strip().lower(): c for c in df.columns}
  for cand in candidates:
    key = cand.strip().lower()
    if key in col_map:
      return col_map[key]
  return None


def _to_num(series: pd.Series) -> pd.Series:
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
      annotations=[
          dict(text=center_text, x=0.5, y=0.5, font_size=14, showarrow=False)
      ],
  )
  return fig


def _extract_size_from_text(series: pd.Series) -> pd.Series:
  s = series.fillna("").astype(str)
  pat = r"(?i)\b(\d{1,2}\s*[-–to]+\s*\d{1,2}\s*(?:yrs?|years?|months?|m)|newborn|free\s*size|xs|s|m|l|xl|xxl)\b"
  extracted = s.str.extract(pat, expand=False).fillna("").str.strip()
  return extracted.replace("", "Unspecified")


def _resolve_default_latest_date(
    min_d: datetime.date, max_d: datetime.date
) -> datetime.date:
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
MYNTRA_CONSOLIDATED_NAME = "Myntra_Consolidated_Orders.xlsx"
NYKAA_DEFAULT_NAME = "OrderExport (16).xls"
EXH_B2B_FILENAME = "Combined_Exhibition_and_B2B_Analysis.xlsx"

NON_OPEX_EXPENSE_TOKENS = {
    "total expenses",
    "cog 40%",
    "net p&l",
    "balance cash",
    "cash in hand",
    "cash deposit",
}


def _read_excel_or_html_table(file_src, preferred_sheet=None):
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


def _read_myntra_sheets(src):
  name = (
      src
      if isinstance(src, str)
      else getattr(src, "name", MYNTRA_CONSOLIDATED_NAME)
  )
  base_nm = os.path.basename(str(name))
  low = str(name).lower()
  if low.endswith(".csv"):
    if hasattr(src, "seek"):
      src.seek(0)
    df_all = pd.read_csv(src, low_memory=False)
    return df_all, pd.DataFrame(), pd.DataFrame(), base_nm

  if hasattr(src, "seek"):
    src.seek(0)
  try:
    xls = pd.ExcelFile(src)
    sheets = xls.sheet_names
    main_sh = "Myntra_All_Orders" if "Myntra_All_Orders" in sheets else sheets[0]
    df_all = pd.read_excel(xls, sheet_name=main_sh)
    df_rto = (
        pd.read_excel(xls, sheet_name="RTO_Returns")
        if "RTO_Returns" in sheets
        else pd.DataFrame()
    )
    df_ex = (
        pd.read_excel(xls, sheet_name="Exchanges")
        if "Exchanges" in sheets
        else pd.DataFrame()
    )
    return df_all, df_rto, df_ex, base_nm
  except Exception:
    df_all = _read_excel_or_html_table(src, preferred_sheet="Myntra_All_Orders")
    return df_all, pd.DataFrame(), pd.DataFrame(), base_nm


def _build_combined_status(s_val, r_val):
  sl = str(s_val or "").strip().lower()
  rl = str(r_val or "").strip().lower()
  s_clean = str(s_val or "").strip()
  r_clean = str(r_val or "").strip()
  if sl == "delivered" and r_clean == "":
    return "Delivered (No Return)"
  if rl == "return_refund":
    return f"Customer Return ({s_clean or 'Unknown'})"
  if rl == "release_rto_refund":
    return f"RTO ({s_clean or 'Unknown'})"
  if rl == "exchange":
    return f"Exchange ({s_clean or 'Unknown'})"
  if r_clean != "":
    return f"{s_clean or 'Unknown'} | {r_clean}"
  return s_clean or "Unknown"


@st.cache_data(show_spinner=False)
def load_myntra_data(source):
  if source is None:
    return pd.DataFrame(), []
  tmp, rto_sh, ex_sh, nm = _read_myntra_sheets(source)
  meta_ignore = [
      c for c in ["_source_file", "_part_tag", "order_date_dt"] if c in tmp.columns
  ]
  biz_cols = [c for c in tmp.columns if c not in meta_ignore]
  df = tmp.drop_duplicates(
      subset=biz_cols if biz_cols else None, keep="last"
  ).copy()
  if "item_id" in df.columns and df["item_id"].notna().any():
    df = df.drop_duplicates(subset=["item_id"], keep="last").copy()

  rto_item_ids = (
      set(rto_sh["item_id"].dropna().astype(str).str.strip())
      if (not rto_sh.empty and "item_id" in rto_sh.columns)
      else set()
  )
  ex_item_ids = (
      set(ex_sh["item_id"].dropna().astype(str).str.strip())
      if (not ex_sh.empty and "item_id" in ex_sh.columns)
      else set()
  )
  item_s = (
      df["item_id"].astype(str).str.strip()
      if "item_id" in df.columns
      else pd.Series([""] * len(df), index=df.index)
  )
  df["_in_rto_returns_sheet"] = item_s.isin(rto_item_ids)
  df["_in_exchanges_sheet"] = item_s.isin(ex_item_ids)

  ord_dt_existing = _find_col(df, ["order_date_dt"])
  ord_dt_col = _find_col(df, ["order_date", "Order Date", "order_created_date"])
  pack_dt_col = _find_col(df, ["packing_date", "Packing Date", "packed_date"])

  parsed_from_raw = (
      pd.to_datetime(df[ord_dt_col], format="mixed", errors="coerce")
      if ord_dt_col
      else pd.Series(pd.NaT, index=df.index)
  )
  if hasattr(parsed_from_raw.dt, "tz") and parsed_from_raw.dt.tz is not None:
    parsed_from_raw = parsed_from_raw.dt.tz_convert(
        "Asia/Kolkata"
    ).dt.tz_localize(None)

  if ord_dt_existing:
    parsed_existing = pd.to_datetime(
        df[ord_dt_existing], format="mixed", errors="coerce"
    )
    if hasattr(parsed_existing.dt, "tz") and parsed_existing.dt.tz is not None:
      parsed_existing = parsed_existing.dt.tz_convert(
          "Asia/Kolkata"
      ).dt.tz_localize(None)
    df["order_date_dt"] = parsed_existing.fillna(parsed_from_raw)
  else:
    df["order_date_dt"] = parsed_from_raw

  df["Order_Create_Date"] = df["order_date_dt"].dt.date

  df["packing_date_dt"] = (
      pd.to_datetime(df[pack_dt_col], format="mixed", errors="coerce")
      if pack_dt_col
      else pd.Series(pd.NaT, index=df.index)
  )
  if (
      hasattr(df["packing_date_dt"].dt, "tz")
      and df["packing_date_dt"].dt.tz is not None
  ):
    df["packing_date_dt"] = (
        df["packing_date_dt"].dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)
    )

  for canonical, cands in [
      (
          "seller_paid_amount",
          [
              "seller_paid_amount",
              "Seller Paid Amount",
              "seller_payable_amount",
          ],
      ),
      (
          "Total_Customer_Paid",
          [
              "Total_Customer_Paid",
              "total_customer_paid",
              "customer_paid_amount",
          ],
      ),
      ("mrp", ["mrp", "MRP"]),
      ("discount_amount", ["discount_amount", "Discount Amount", "discount"]),
      (
          "delivery_charges",
          ["delivery_charges", "Delivery Charges", "shipping_fee"],
      ),
  ]:
    found_c = _find_col(df, cands)
    df[canonical] = _to_num(df[found_c]) if found_c else 0.0

  ord_num_col = _find_col(df, ["order_number", "Order Number"])
  sale_ord_col = _find_col(df, ["sale_order_code", "Sale Order Code"])
  if ord_num_col and df[ord_num_col].notna().any():
    df["Unique_Order_Key"] = df[ord_num_col].astype(str).str.strip()
  elif sale_ord_col and df[sale_ord_col].notna().any():
    df["Unique_Order_Key"] = df[sale_ord_col].astype(str).str.strip()
  else:
    df["Unique_Order_Key"] = df.index.astype(str)

  ois_col = _find_col(df, ["order_item_status", "Order Item Status", "status"])
  rt_col = _find_col(df, ["return_type", "Return Type"])
  rst_col = _find_col(df, ["return_status", "Return Status", "reverse_status"])

  raw_ois = (
      df[ois_col].fillna("").astype(str).str.strip()
      if ois_col
      else pd.Series([""] * len(df))
  )
  raw_rt = (
      df[rt_col].fillna("").astype(str).str.strip()
      if rt_col
      else pd.Series([""] * len(df))
  )
  rst_u = (
      df[rst_col]
      .fillna("UNKNOWN")
      .astype(str)
      .str.strip()
      .str.upper()
      .replace("", "UNKNOWN")
      if rst_col
      else pd.Series(["UNKNOWN"] * len(df))
  )

  df["Status_Clean"] = raw_ois.str.lower()
  df["Return_Type_Clean"] = raw_rt.str.lower()
  df["Reverse_Status_Clean"] = rst_u
  df["Combined_Status"] = [
      _build_combined_status(a, b) for a, b in zip(raw_ois, raw_rt)
  ]

  art_col = _find_col(df, ["article_type", "Article Type", "category"])
  sku_col = _find_col(
      df, ["product_sku_code", "Product SKU Code", "sku_code", "sku"]
  )
  size_col = _find_col(
      df, ["size", "Size", "product_size", "variant_size", "age_group"]
  )

  df["Article_Clean"] = (
      df[art_col].fillna("Unknown").astype(str).str.strip().replace("", "Unknown")
      if art_col
      else pd.Series(["Unknown"] * len(df))
  )
  df["SKU_Clean"] = (
      df[sku_col].fillna("Unknown").astype(str).str.strip().replace("", "Unknown")
      if sku_col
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
    df["Size_Clean"] = _extract_size_from_text(df["SKU_Clean"])
  return df, [nm]


@st.cache_data(show_spinner=False)
def load_nykaa_data(file_src):
  """Load and normalize Nykaa export data (.xls, .xlsx, .csv, or HTML-xls)."""
  if file_src is None:
    return pd.DataFrame()

  name = (
      file_src
      if isinstance(file_src, str)
      else getattr(file_src, "name", NYKAA_DEFAULT_NAME)
  )
  low_name = str(name).lower().strip()

  if low_name.endswith(".csv"):
    if hasattr(file_src, "seek"):
      file_src.seek(0)
    df = pd.read_csv(file_src, low_memory=False)
  else:
    raw_bytes = None
    if hasattr(file_src, "seek"):
      file_src.seek(0)
      raw_bytes = file_src.read()
    elif isinstance(file_src, (bytes, bytearray)):
      raw_bytes = bytes(file_src)
    else:
      with open(file_src, "rb") as f:
        raw_bytes = f.read()

    df = None
    for eng in (None, "openpyxl", "xlrd"):
      try:
        bio = io.BytesIO(raw_bytes)
        xls = pd.ExcelFile(bio, engine=eng) if eng else pd.ExcelFile(bio)
        pref = next(
            (
                sh
                for sh in xls.sheet_names
                if str(sh).strip().lower() in ("export", "orders", "order_export")
            ),
            xls.sheet_names[0],
        )
        df = pd.read_excel(xls, sheet_name=pref)
        if df is not None and not df.empty:
          break
      except Exception:
        continue

    if df is None or df.empty:
      try:
        tables = pd.read_html(io.BytesIO(raw_bytes))
        if tables:
          df = max(tables, key=lambda t: len(t))
      except Exception:
        df = pd.DataFrame()

  if df is None or df.empty:
    return pd.DataFrame()

  df = df.dropna(how="all").drop_duplicates().copy()

  odate_col = _find_col(
      df,
      [
          "Order Date",
          "order_date",
          "Order_Date",
          "Created Date",
          "created_date",
          "Order Created Date",
          "Date",
      ],
  )
  if odate_col:
    dt_parsed = pd.to_datetime(
        df[odate_col], format="mixed", dayfirst=True, errors="coerce"
    )
    if dt_parsed.isna().all():
      dt_parsed = pd.to_datetime(df[odate_col], errors="coerce")
  else:
    dt_parsed = pd.Series(pd.NaT, index=df.index)

  if hasattr(dt_parsed.dt, "tz") and dt_parsed.dt.tz is not None:
    dt_parsed = dt_parsed.dt.tz_convert("Asia/Kolkata").dt.tz_localize(None)

  df["Order_Date_dt"] = dt_parsed
  df["Order_Create_Date"] = df["Order_Date_dt"].dt.date

  for canonical, cands in [
      ("Qty", ["Qty", "Quantity", "qty", "Order Qty", "Item Quantity"]),
      ("Unit Price", ["Unit Price", "unit_price", "Unit_Price", "Price", "MRP"]),
      (
          "Line Amount",
          [
              "Line Amount",
              "line_amount",
              "Line_Amount",
              "Total Amount",
              "total_amount",
              "Net Amount",
              "Amount",
              "Order Amount",
          ],
      ),
  ]:
    found_c = _find_col(df, cands)
    df[canonical] = _to_num(df[found_c]) if found_c else 0.0

  wno_col = _find_col(
      df,
      [
          "Web Order No",
          "web_order_no",
          "Web_Order_No",
          "Order No",
          "Order Number",
          "Order ID",
          "order_id",
      ],
  )
  df["Order_Key"] = (
      df[wno_col].fillna("").astype(str).str.strip()
      if wno_col
      else pd.Series(df.index.astype(str), index=df.index)
  )

  st_col = _find_col(
      df,
      [
          "Status",
          "status",
          "Order Status",
          "order_status",
          "Item Status",
          "Fulfillment Status",
      ],
  )
  df["Status_Clean"] = (
      df[st_col].fillna("Unknown").astype(str).str.strip()
      if st_col
      else pd.Series(["Unknown"] * len(df), index=df.index)
  )
  df["Status_Lower"] = df["Status_Clean"].str.lower()

  ot_col = _find_col(
      df,
      [
          "Order Type",
          "order_type",
          "Order_Type",
          "Payment Mode",
          "Payment Method",
          "Mode",
      ],
  )
  df["Order_Type_Clean"] = (
      df[ot_col].fillna("Unknown").astype(str).str.strip()
      if ot_col
      else pd.Series(["Unknown"] * len(df), index=df.index)
  )

  skuc_col = _find_col(
      df, ["SKU Code", "sku_code", "SKU_Code", "SKU", "sku", "Seller SKU"]
  )
  skun_col = _find_col(
      df,
      [
          "SKU Name",
          "sku_name",
          "SKU_Name",
          "Product Name",
          "product_name",
          "Item Name",
      ],
  )
  size_col = _find_col(df, ["Size", "size", "Variant", "Age Group"])

  df["SKU_Code_Clean"] = (
      df[skuc_col].fillna("Unknown").astype(str).str.strip()
      if skuc_col
      else pd.Series(["Unknown"] * len(df), index=df.index)
  )
  df["SKU_Name_Clean"] = (
      df[skun_col].fillna("Unknown").astype(str).str.strip()
      if skun_col
      else pd.Series(["Unknown"] * len(df), index=df.index)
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
  """Load Combined_Sales_SKU_Wise & Expenses_Data from Combined_Exhibition_and_B2B_Analysis.xlsx."""
  if file_src is None:
    return pd.DataFrame(), pd.DataFrame()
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

  sales = pd.read_excel(xls, sheet_name=sales_sh)
  exp = pd.read_excel(xls, sheet_name=exp_sh) if exp_sh else pd.DataFrame()

  if not sales.empty:
    sales = sales.dropna(how="all").copy()
    sales["Date_dt"] = pd.to_datetime(
        sales.get("Date"), format="mixed", errors="coerce"
    )
    sales["Sale_Type_Clean"] = (
        sales.get("Sale_Type", "Exhibition")
        .fillna("Exhibition")
        .astype(str)
        .str.strip()
    )
    sales["Channel_Name_Clean"] = (
        sales.get("Channel_Name", "Unknown")
        .fillna("Unknown")
        .astype(str)
        .str.strip()
    )
    sales["City_Clean"] = (
        sales.get("City", "Unknown").fillna("Unknown").astype(str).str.strip()
    )
    sales["SKU_Clean_Val"] = (
        sales.get("SKU_Clean", sales.get("SKU", "Unknown"))
        .fillna("Unknown")
        .astype(str)
        .str.strip()
    )
    sales["Bill_Key"] = (
        sales.get("Bill_Or_Voucher_No", pd.Series(sales.index, index=sales.index))
        .fillna("")
        .astype(str)
        .str.strip()
    )
    sales["Payment_Clean"] = (
        sales.get("Payment_Method", "Unspecified")
        .fillna("Unspecified")
        .astype(str)
        .str.strip()
    )
    for num_c in ["Quantity", "Rate", "Total_Amount", "Discount", "Net_Revenue"]:
      sales[num_c] = _to_num(sales[num_c]) if num_c in sales.columns else 0.0

  if not exp.empty:
    exp = exp.dropna(how="all").copy()
    if "`" in exp.columns and "Channel_Name" not in exp.columns:
      exp = exp.rename(columns={"`": "Channel_Name"})
    exp["Date_dt"] = pd.to_datetime(
        exp.get("Date"), format="mixed", errors="coerce"
    )
    exp["Channel_Name_Clean"] = (
        exp.get("Channel_Name", "Unknown")
        .fillna("Unknown")
        .astype(str)
        .str.strip()
    )
    exp["City_Clean"] = (
        exp.get("City", "Unknown").fillna("Unknown").astype(str).str.strip()
    )
    exp["Expense_Category_Clean"] = (
        exp.get("Expense_Category", "Other")
        .fillna("Other")
        .astype(str)
        .str.strip()
    )
    exp["Expense_Cat_Lower"] = exp["Expense_Category_Clean"].str.lower()
    exp["Amount"] = _to_num(exp["Amount"]) if "Amount" in exp.columns else 0.0
    exp["Is_Operating_Expense"] = ~exp["Expense_Cat_Lower"].isin(
        NON_OPEX_EXPENSE_TOKENS
    )

  return sales, exp


# ==============================================================================
# 4B. UNIFIED MULTI-CHANNEL NORMALIZERS (5 CHANNELS)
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

  has_p = sub["packing_date_dt"].notna()
  i_col = _find_col(sub, ["invoice_number", "Invoice Number"])
  has_i = (
      (sub[i_col].fillna("").astype(str).str.strip() != "")
      if i_col
      else pd.Series([False] * len(sub), index=sub.index)
  )
  d_mask = (
      has_p
      | has_i
      | sub["Status_Clean"].isin(
          ["delivered", "in_transit", "reverse_in_transit", "shipped"]
      )
  )

  rt_s = sub["Return_Type_Clean"]
  st_s = sub["Status_Clean"]
  in_r = (
      sub["_in_rto_returns_sheet"].astype(bool)
      if "_in_rto_returns_sheet" in sub.columns
      else pd.Series([False] * len(sub), index=sub.index)
  )
  in_e = (
      sub["_in_exchanges_sheet"].astype(bool)
      if "_in_exchanges_sheet" in sub.columns
      else pd.Series([False] * len(sub), index=sub.index)
  )

  ex_mask = rt_s.str.contains("exchange", na=False) | in_e
  rto_m = (~ex_mask) & (
      rt_s.str.contains("rto", na=False)
      | st_s.str.contains("rto", na=False)
      | (in_r & (~rt_s.str.contains("return", na=False)))
  )
  cret_m = (
      (~ex_mask)
      & (~rto_m)
      & (
          rt_s.str.contains("return", na=False)
          | st_s.str.contains("reverse", na=False)
          | in_r
      )
  )
  deliv_m = st_s == "delivered"
  ret_rto_m = rto_m | cret_m

  sub["_d"] = sub["order_date_dt"].dt.date
  sub["_ret_amt"] = np.where(ret_rto_m, sub["seller_paid_amount"], 0.0)

  gross_rev = float(sub["seller_paid_amount"].sum())
  ret_amt = float(sub["_ret_amt"].sum())
  net_rev = max(gross_rev - ret_amt, 0.0)

  daily_rev = (
      sub.groupby("_d")
      .agg(
          Gross_Revenue=("seller_paid_amount", "sum"),
          Return_Amt=("_ret_amt", "sum"),
          Orders_Created=("Unique_Order_Key", "nunique"),
      )
      .reset_index()
      .rename(columns={"_d": "Date"})
  )
  disp_by_d = (
      sub[d_mask]
      .groupby("_d")["Unique_Order_Key"]
      .nunique()
      .rename("Orders_Dispatched")
  )
  del_by_d = (
      sub[deliv_m]
      .groupby("_d")["Unique_Order_Key"]
      .nunique()
      .rename("Delivered_Orders")
  )
  ret_by_d = (
      sub[ret_rto_m]
      .groupby("_d")["Unique_Order_Key"]
      .nunique()
      .rename("Return_RTO_Orders")
  )

  daily = (
      daily_rev.merge(disp_by_d, left_on="Date", right_index=True, how="left")
      .merge(del_by_d, left_on="Date", right_index=True, how="left")
      .merge(ret_by_d, left_on="Date", right_index=True, how="left")
  )
  for col_z in ["Orders_Dispatched", "Delivered_Orders", "Return_RTO_Orders"]:
    daily[col_z] = daily[col_z].fillna(0).astype(int)
  daily["Net_Revenue"] = np.maximum(
      daily["Gross_Revenue"] - daily["Return_Amt"], 0.0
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

  rto_cnt = int(sub[rto_m]["Unique_Order_Key"].nunique()) if rto_m.any() else 0
  cret_cnt = (
      int(sub[cret_m]["Unique_Order_Key"].nunique()) if cret_m.any() else 0
  )
  ex_cnt = int(sub[ex_mask]["Unique_Order_Key"].nunique()) if ex_mask.any() else 0

  return {
      "channel": "Myntra",
      "gross_rev": gross_rev,
      "net_rev": net_rev,
      "return_amt": ret_amt,
      "orders_created": int(sub["Unique_Order_Key"].nunique()),
      "orders_dispatched": (
          int(sub[d_mask]["Unique_Order_Key"].nunique()) if d_mask.any() else 0
      ),
      "delivered_orders": (
          int(sub[deliv_m]["Unique_Order_Key"].nunique()) if deliv_m.any() else 0
      ),
      "rto_return_orders": rto_cnt + cret_cnt,
      "exchange_orders": ex_cnt,
      "daily": daily,
  }


def _compute_nykaa_window_summary(
    df_nykaa: pd.DataFrame,
    start_date: datetime.date,
    end_date: datetime.date,
):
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
    start_date: datetime.date,
    end_date: datetime.date,
    sale_type: str,
):
  """Compute Exhibition or B2B totals & daily series using line-level Total_Amount & Net_Revenue."""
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
  if df_sales is None or df_sales.empty:
    return empty_res

  sub = df_sales[
      (df_sales["Sale_Type_Clean"].str.lower() == sale_type.lower())
      & (df_sales["Date_dt"].dt.date >= start_date)
      & (df_sales["Date_dt"].dt.date <= end_date)
  ].copy()
  if sub.empty:
    return empty_res

  sub["_d"] = sub["Date_dt"].dt.date
  gross_rev = float(sub["Total_Amount"].sum())
  net_rev = float(sub["Net_Revenue"].sum())
  disc_or_diff = max(gross_rev - net_rev, 0.0)
  uniq_bills = int(sub["Bill_Key"].nunique())

  daily = (
      sub.groupby("_d")
      .agg(
          Gross_Revenue=("Total_Amount", "sum"),
          Net_Revenue=("Net_Revenue", "sum"),
          Orders_Created=("Bill_Key", "nunique"),
      )
      .reset_index()
      .rename(columns={"_d": "Date"})
  )
  # Offline Exhibition & B2B bills are fulfilled/handed over directly
  daily["Orders_Dispatched"] = daily["Orders_Created"]
  daily["Delivered_Orders"] = daily["Orders_Created"]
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
      "return_amt": disc_or_diff,
      "orders_created": uniq_bills,
      "orders_dispatched": uniq_bills,
      "delivered_orders": uniq_bills,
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
    "🔮 Shopify Forecast",
    "🛍️ Myntra Analysis",
    "💄 Nykaa Analysis",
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
      "Myntra_Consolidated_Orders.xlsx",
      type=["xlsx", "xls", "csv"],
      key="sb_up_myntra",
  )
  sb_up_nykaa = st.file_uploader(
      "OrderExport (16).xls",
      type=["xls", "xlsx", "csv"],
      key="sb_up_nykaa",
  )
  sb_up_exh_b2b = st.file_uploader(
      "Combined_Exhibition_and_B2B_Analysis.xlsx",
      type=["xlsx", "xls"],
      key="sb_up_exh_b2b",
  )

model_src, model_status = _resolve_source(
    [MODEL_FILENAME],
    ["*dimensional_model*.xlsx"],
    MODEL_FILENAME,
    fallback_local_path=DEFAULT_MODEL_PATH,
    keyword_tokens=["dimensional_model"],
)
myntra_src, myntra_status = _resolve_source(
    [MYNTRA_CONSOLIDATED_NAME],
    [
        "*Myntra_Consolidated*.xlsx",
        "*myntra*.xlsx",
        "part-*.csv",
        "*myntra*.csv",
    ],
    MYNTRA_CONSOLIDATED_NAME,
    keyword_tokens=["myntra"],
    uploaded_obj=sb_up_myntra,
)
nykaa_src, nykaa_status = _resolve_source(
    [NYKAA_DEFAULT_NAME],
    ["*OrderExport*.xls*", "*nykaa*.xls*", "*nykaa*.csv"],
    NYKAA_DEFAULT_NAME,
    keyword_tokens=["orderexport", "nykaa"],
    uploaded_obj=sb_up_nykaa,
)
exh_b2b_src, exh_b2b_status = _resolve_source(
    [EXH_B2B_FILENAME],
    ["*Exhibition*B2B*.xlsx", "*exhibition*.xlsx"],
    EXH_B2B_FILENAME,
    keyword_tokens=["exhibition", "b2b"],
    uploaded_obj=sb_up_exh_b2b,
)

with st.sidebar:
  st.divider()
  st.markdown("#### 🔗 Connection Status")
  st.caption(f"• Shopify Model: **{model_status}**")
  st.caption(f"• Myntra: **{myntra_status}**")
  st.caption(f"• Nykaa: **{nykaa_status}**")
  st.caption(f"• Exhibition & B2B: **{exh_b2b_status}**")

_html("""
<div class="hub-topbar">
    <div class="hub-brand-row">
        <div>
            <div class="hub-brand-title">ARTH LIFE Kids Fashion — Omnichannel & Channel Analytics Hub</div>
            <div class="hub-brand-sub">Unified Shopify + Myntra + Nykaa + Exhibition + B2B Intelligence with Native Revenue, Dispatch & Expense Logic</div>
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
# 6. PAGE 0: ALL CHANNELS COMBINED (SHOPIFY + MYNTRA + NYKAA + EXHIBITION + B2B)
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
      else (pd.DataFrame(), [])
  )
  df_nykaa = (
      load_nykaa_data(nykaa_src) if nykaa_src is not None else pd.DataFrame()
  )
  df_exh_sales, df_exh_exp = (
      load_exhibition_b2b_data(exh_b2b_src)
      if exh_b2b_src is not None
      else (pd.DataFrame(), pd.DataFrame())
  )

  date_bounds = []
  for dt_series in [
      df_orders.get("Order_Date_dt", pd.Series(dtype="datetime64[ns]")),
      df_myntra.get("order_date_dt", pd.Series(dtype="datetime64[ns]")),
      df_nykaa.get("Order_Date_dt", pd.Series(dtype="datetime64[ns]")),
      df_exh_sales.get("Date_dt", pd.Series(dtype="datetime64[ns]")),
      df_exh_exp.get("Date_dt", pd.Series(dtype="datetime64[ns]")),
  ]:
    if dt_series is not None and not dt_series.dropna().empty:
      date_bounds.extend(
          [dt_series.dropna().min().date(), dt_series.dropna().max().date()]
      )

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
      df_exh_sales.get("Date_dt", pd.Series(dtype="datetime64[ns]")),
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
                <div class="exec-sub">Shopify + Myntra + Nykaa + Exhibition + B2B • Native Revenue, Dispatch & Exhibition Expense Analytics</div>
            </div>
        </div>
        <div class="exec-pill">🌐 Combined Window: {disp_c_start.strftime('%d %b %Y')} — {disp_c_end.strftime('%d %b %Y')}</div>
    </div>
    """)

  ALL_CHANNELS = ["Shopify", "Myntra", "Nykaa", "Exhibition", "B2B"]
  f1, f2, f3, f4, f5 = st.columns([1.05, 0.95, 0.85, 0.85, 1.5])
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
  with f5:
    sel_channels = st.multiselect(
        "🏪 Active Channels",
        options=ALL_CHANNELS,
        default=ALL_CHANNELS,
        key="comb_channels_sel",
    )

  if not sel_channels:
    sel_channels = ALL_CHANNELS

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
          df_exh_sales, start_date, end_date, "Exhibition"
      ),
      "B2B": _compute_exhibition_b2b_window_summary(
          df_exh_sales, start_date, end_date, "B2B"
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
          df_exh_sales, prev_start, prev_end, "Exhibition"
      ),
      "B2B": _compute_exhibition_b2b_window_summary(
          df_exh_sales, prev_start, prev_end, "B2B"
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
                <div class="kpi-lbl">Total Orders / Bills Created</div>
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
        "Return_Disc_Deduction_INR": round(x["return_amt"], 2),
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

  if tot_net_rev > 0:
    top_rev_row = ch_summary_df.sort_values(
        "Net_Revenue_INR", ascending=False
    ).iloc[0]
    top_ord_row = ch_summary_df.sort_values(
        "Orders_Created", ascending=False
    ).iloc[0]
    best_ret_row = ch_summary_df[ch_summary_df["Gross_Revenue_INR"] > 0].sort_values(
        "Net_Retention_%", ascending=False
    ).iloc[0]
    _html(f"""
      <div class="viz-card">
          <div class="card-title">💡 Omnichannel Executive Pulse ({start_date.strftime('%d %b %Y')} – {end_date.strftime('%d %b %Y')})</div>
          <div style="font-size:13px; color:#1E293B; line-height:1.65;">
              • <b>Top Net Revenue Driver:</b> <b>{top_rev_row['Channel']}</b> leads with <b>₹{top_rev_row['Net_Revenue_INR']:,.2f}</b> Net Revenue ({top_rev_row['Net_Revenue_INR']/max(tot_net_rev,1)*100:.1f}% of total).<br>
              • <b>Highest Order Volume:</b> <b>{top_ord_row['Channel']}</b> generated <b>{int(top_ord_row['Orders_Created']):,}</b> created orders/bills and <b>{int(top_ord_row['Orders_Dispatched']):,}</b> dispatches ({top_ord_row['Dispatch_Rate_%']:.1f}%).<br>
              • <b>Best Revenue Retention:</b> <b>{best_ret_row['Channel']}</b> retained <b>{best_ret_row['Net_Retention_%']:.1f}%</b> of gross revenue after channel-specific deductions.
          </div>
      </div>
      """)
  else:
    st.info(
        f"No sales recorded between {start_date} and {end_date} for the"
        " selected channels. Switch **Month-wise Filter** to **All Available"
        " Dates** or choose an earlier month."
    )

  # ============================================================================
  # CHART 1: GROSS REVENUE & NET REVENUE
  # ============================================================================
  _html(f"""
    <div class="sec-header-rev">
        <div class="sec-title">💰 Chart 1: Combined Gross Revenue vs. Net Revenue (Gross: ₹{tot_gross_rev:,.2f} | Net: ₹{tot_net_rev:,.2f})</div>
        <div class="sec-sub">Daily Gross vs. Net Revenue Trend + 5-Channel Gross & Net Revenue Breakdown</div>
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
        " vs. Net Revenue</div>"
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
    max_ch_rev = max(
        float(ch_summary_df["Gross_Revenue_INR"].max()) * 1.28, 100.0
    )
    _style_fig(
        fig_ch_gn,
        height=395,
        margins=dict(l=12, r=12, t=36, b=30),
        hovermode="x unified",
    )
    fig_ch_gn.update_layout(barmode="group", bargap=0.28)
    fig_ch_gn.update_yaxes(range=[0, max_ch_rev])
    st.plotly_chart(
        fig_ch_gn, use_container_width=True, key="comb_ch_gn_chart"
    )
    _html("</div>")

  # ============================================================================
  # CHART 2: TOTAL ORDERS CREATED & TOTAL ORDERS DISPATCHED
  # ============================================================================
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

  # ============================================================================
  # SECTION 3: OMNICHANNEL MIX & MASTER RECONCILIATION
  # ============================================================================
  _html("""
    <div class="sec-header-exch">
        <div class="sec-title">🎯 Section 3: Omnichannel Mix, Retention Efficiency & Master Reconciliation</div>
        <div class="sec-sub">Channel Contribution Shares (Net Revenue & Created Orders) + Master Channel Summary</div>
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

  # ============================================================================
  # SECTION 4: EXHIBITION & B2B SALES, EXPENSES & PROFITABILITY ANALYSIS
  # ============================================================================
  _html("""
    <div class="sec-header-ctrl">
        <div class="sec-title">🎪 Section 4: Exhibition & B2B Sales, Expenses & Profitability Analysis</div>
        <div class="sec-sub">Exhibition vs. B2B Revenue, Operating Expenses (Excl. Summary/Cash-Flow Rows), City/Event P&L & Top SKUs</div>
    </div>
    """)

  if df_exh_sales.empty and df_exh_exp.empty:
    st.info(
        f"Upload `{EXH_B2B_FILENAME}` in the sidebar or add it to your GitHub"
        " repository to view Exhibition & B2B analytics."
    )
    return

  exh_s_win = (
      df_exh_sales[
          (df_exh_sales["Date_dt"].dt.date >= start_date)
          & (df_exh_sales["Date_dt"].dt.date <= end_date)
      ].copy()
      if not df_exh_sales.empty
      else pd.DataFrame()
  )
  exh_e_win = (
      df_exh_exp[
          (df_exh_exp["Date_dt"].dt.date >= start_date)
          & (df_exh_exp["Date_dt"].dt.date <= end_date)
      ].copy()
      if not df_exh_exp.empty
      else pd.DataFrame()
  )

  exh_only_s = (
      exh_s_win[exh_s_win["Sale_Type_Clean"].str.lower() == "exhibition"]
      if not exh_s_win.empty
      else pd.DataFrame()
  )
  b2b_only_s = (
      exh_s_win[exh_s_win["Sale_Type_Clean"].str.lower() == "b2b"]
      if not exh_s_win.empty
      else pd.DataFrame()
  )
  opex_win = (
      exh_e_win[exh_e_win["Is_Operating_Expense"]].copy()
      if not exh_e_win.empty
      else pd.DataFrame()
  )

  exh_net_v = float(exh_only_s["Net_Revenue"].sum()) if not exh_only_s.empty else 0.0
  b2b_net_v = float(b2b_only_s["Net_Revenue"].sum()) if not b2b_only_s.empty else 0.0
  tot_opex_v = float(opex_win["Amount"].sum()) if not opex_win.empty else 0.0
  exh_op_profit = exh_net_v - tot_opex_v
  exp_ratio_pct = (tot_opex_v / exh_net_v * 100.0) if exh_net_v > 0 else 0.0

  ek1, ek2, ek3, ek4, ek5 = st.columns(5)
  with ek1:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Exhibition Net Revenue</div>
                <div class="kpi-val">₹{exh_net_v:,.2f}</div>
                <span class="kpi-tag" style="background:#EEF2FF; color:#4F46E5;">{int(exh_only_s['Bill_Key'].nunique()) if not exh_only_s.empty else 0:,} Bills · {int(exh_only_s['Quantity'].sum()) if not exh_only_s.empty else 0:,} Qty</span>
            </div>
            <div class="kpi-ico" style="background:#EEF2FF;">🎪</div>
        </div>
        """)
  with ek2:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">B2B Net Revenue</div>
                <div class="kpi-val">₹{b2b_net_v:,.2f}</div>
                <span class="kpi-tag" style="background:#ECFEFF; color:#0891B2;">{int(b2b_only_s['Bill_Key'].nunique()) if not b2b_only_s.empty else 0:,} Vouchers · {int(b2b_only_s['Quantity'].sum()) if not b2b_only_s.empty else 0:,} Qty</span>
            </div>
            <div class="kpi-ico" style="background:#ECFEFF;">🏢</div>
        </div>
        """)
  with ek3:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Exhibition Operating Exp.</div>
                <div class="kpi-val">₹{tot_opex_v:,.2f}</div>
                <span class="kpi-tag" style="background:#FEF2F2; color:#DC2626;">{exp_ratio_pct:.1f}% of Exh. Rev</span>
            </div>
            <div class="kpi-ico" style="background:#FEF2F2;">💸</div>
        </div>
        """)
  with ek4:
    prof_bg = "#ECFDF5" if exh_op_profit >= 0 else "#FFF1F2"
    prof_fg = "#059669" if exh_op_profit >= 0 else "#E11D48"
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Exhibition Op. Profit</div>
                <div class="kpi-val">₹{exh_op_profit:,.2f}</div>
                <span class="kpi-tag" style="background:{prof_bg}; color:{prof_fg};">Net Rev − OpEx</span>
            </div>
            <div class="kpi-ico" style="background:{prof_bg};">📊</div>
        </div>
        """)
  with ek5:
    _html(f"""
        <div class="kpi-card">
            <div>
                <div class="kpi-lbl">Combined Offline + B2B</div>
                <div class="kpi-val">₹{(exh_net_v + b2b_net_v):,.2f}</div>
                <span class="kpi-tag" style="background:#F5F3FF; color:#7C3AED;">After OpEx: ₹{(exh_net_v + b2b_net_v - tot_opex_v):,.0f}</span>
            </div>
            <div class="kpi-ico" style="background:#F5F3FF;">🏆</div>
        </div>
        """)

  st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)

  ex_c1, ex_c2 = st.columns([1.15, 1.35])
  with ex_c1:
    _html(
        '<div class="card-box"><div class="card-title">💸 Exhibition Operating'
        " Expense Breakdown</div>"
    )
    if not opex_win.empty:
      exp_cat_df = (
          opex_win.groupby("Expense_Category_Clean")["Amount"]
          .sum()
          .reset_index()
          .sort_values("Amount", ascending=True)
          .tail(10)
      )
      fig_exp_cat = go.Figure(
          go.Bar(
              y=exp_cat_df["Expense_Category_Clean"],
              x=exp_cat_df["Amount"],
              orientation="h",
              marker=dict(color="#F97316", cornerradius=7),
              text=[f"₹{v:,.0f}" for v in exp_cat_df["Amount"]],
              textposition="outside",
              cliponaxis=False,
          )
      )
      _style_fig(
          fig_exp_cat,
          height=360,
          margins=dict(l=10, r=70, t=20, b=20),
          showlegend=False,
      )
      fig_exp_cat.update_xaxes(
          range=[0, max(float(exp_cat_df["Amount"].max()) * 1.28, 100.0)]
      )
      st.plotly_chart(
          fig_exp_cat, use_container_width=True, key="comb_exh_exp_cat"
      )
    else:
      st.info("No Exhibition operating expenses in the selected date window.")
    _html("</div>")

  with ex_c2:
    _html(
        '<div class="card-box"><div class="card-title">🗺️ City-Wise'
        " Exhibition Revenue vs. Operating Expenses</div>"
    )
    if not exh_only_s.empty or not opex_win.empty:
      city_rev = (
          exh_only_s.groupby("City_Clean")["Net_Revenue"].sum()
          if not exh_only_s.empty
          else pd.Series(dtype=float)
      )
      city_exp = (
          opex_win.groupby("City_Clean")["Amount"].sum()
          if not opex_win.empty
          else pd.Series(dtype=float)
      )
      city_pnl = (
          pd.DataFrame({"Net_Revenue": city_rev, "Operating_Expenses": city_exp})
          .fillna(0.0)
          .reset_index()
          .rename(columns={"index": "City"})
      )
      if "City_Clean" in city_pnl.columns:
        city_pnl = city_pnl.rename(columns={"City_Clean": "City"})
      city_pnl["Operating_Profit"] = (
          city_pnl["Net_Revenue"] - city_pnl["Operating_Expenses"]
      )
      city_pnl = city_pnl.sort_values("Net_Revenue", ascending=False).head(10)

      fig_city = go.Figure()
      fig_city.add_trace(
          go.Bar(
              x=city_pnl["City"],
              y=city_pnl["Net_Revenue"],
              name="Net Revenue (₹)",
              marker=dict(color="#10B981", cornerradius=6),
          )
      )
      fig_city.add_trace(
          go.Bar(
              x=city_pnl["City"],
              y=city_pnl["Operating_Expenses"],
              name="Operating Expenses (₹)",
              marker=dict(color="#EF4444", cornerradius=6),
          )
      )
      _style_fig(
          fig_city,
          height=360,
          margins=dict(l=12, r=12, t=30, b=35),
          hovermode="x unified",
      )
      fig_city.update_layout(barmode="group", bargap=0.25)
      st.plotly_chart(
          fig_city, use_container_width=True, key="comb_exh_city_pnl"
      )
    else:
      st.info("No city-wise Exhibition data in the selected date window.")
    _html("</div>")

  ex_b1, ex_b2 = st.columns([1.05, 1.45])
  with ex_b1:
    _html(
        '<div class="card-box"><div class="card-title">🏆 Top 10 Exhibition &'
        " B2B SKUs by Net Revenue</div>"
    )
    if not exh_s_win.empty:
      top_exh_skus = (
          exh_s_win[
              ~exh_s_win["SKU_Clean_Val"].str.lower().isin(["unknown", "", "nan"])
          ]
          .groupby("SKU_Clean_Val")
          .agg(
              Net_Revenue=("Net_Revenue", "sum"),
              Qty=("Quantity", "sum"),
          )
          .reset_index()
          .sort_values("Net_Revenue", ascending=False)
          .head(10)
      )
      if not top_exh_skus.empty:
        mv_s = float(top_exh_skus["Net_Revenue"].max())
        for rank, row_s in enumerate(top_exh_skus.itertuples(), start=1):
          pct_s = (row_s.Net_Revenue / mv_s * 100.0) if mv_s > 0 else 0.0
          _html(
              f'<div class="prod-row"><div class="prod-meta"><span>#{rank}'
              f' &nbsp;{row_s.SKU_Clean_Val} ({int(row_s.Qty):,} qty)</span>'
              f'<span style="color:#4F46E5;">₹{row_s.Net_Revenue:,.0f}</span>'
              '</div><div class="prod-track"><div class="prod-fill"'
              f' style="width:{pct_s:.1f}%;"></div></div></div>'
          )
      else:
        st.info("No valid SKU codes in selected window.")
    else:
      st.info("No Exhibition/B2B SKU sales in selected window.")
    _html("</div>")

  with ex_b2:
    _html(
        '<div class="card-box"><div class="card-title">📋 Exhibition / Event'
        " P&L Reconciliation</div>"
    )
    if not exh_only_s.empty or not opex_win.empty:
      ev_rev = (
          exh_only_s.groupby(["Channel_Name_Clean", "City_Clean"])
          .agg(
              Bills=("Bill_Key", "nunique"),
              Qty=("Quantity", "sum"),
              Net_Revenue=("Net_Revenue", "sum"),
          )
          .reset_index()
          if not exh_only_s.empty
          else pd.DataFrame(
              columns=["Channel_Name_Clean", "City_Clean", "Bills", "Qty", "Net_Revenue"]
          )
      )
      ev_exp = (
          opex_win.groupby(["Channel_Name_Clean", "City_Clean"])["Amount"]
          .sum()
          .reset_index()
          .rename(columns={"Amount": "Operating_Expenses"})
          if not opex_win.empty
          else pd.DataFrame(
              columns=["Channel_Name_Clean", "City_Clean", "Operating_Expenses"]
          )
      )
      ev_pnl = ev_rev.merge(
          ev_exp, on=["Channel_Name_Clean", "City_Clean"], how="outer"
      ).fillna(0.0)
      ev_pnl["Operating_Profit"] = (
          ev_pnl["Net_Revenue"] - ev_pnl["Operating_Expenses"]
      )
      ev_pnl["Margin_%"] = np.where(
          ev_pnl["Net_Revenue"] > 0,
          (ev_pnl["Operating_Profit"] / ev_pnl["Net_Revenue"] * 100.0).round(1),
          0.0,
      )
      ev_pnl = ev_pnl.rename(
          columns={
              "Channel_Name_Clean": "Exhibition_Name",
              "City_Clean": "City",
          }
      ).sort_values("Net_Revenue", ascending=False)
      _safe_dataframe(
          ev_pnl, use_container_width=True, height=280, hide_index=True
      )
      st.download_button(
          label="📊 Download Exhibition & B2B P&L (Excel)",
          data=_to_excel_bytes({
              "Exhibition_PnL": ev_pnl,
              "Operating_Expenses": opex_win,
              "Exhibition_B2B_Sales": exh_s_win,
          }),
          file_name=f"exhibition_b2b_pnl_{start_date}_{end_date}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          key="dl_exh_b2b_pnl",
      )
    else:
      st.info("No Exhibition event data in selected date window.")
    _html("</div>")


# ==============================================================================
# NOTE: Keep your existing render_daily_page(), render_shopify_page(),
# render_shopify_forecast_page(), render_myntra_page(), and render_nykaa_page()
# functions right below here unchanged, followed by the router:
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
