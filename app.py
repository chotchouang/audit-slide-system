"""
app.py — Audit Monthly Report Web Dashboard & Auto-PPTX Generator
Theme: iOS 27 Liquid Glass — 05 Rose Quartz Warm Glass (Bento Single-Scroll v2)
Run locally: streamlit run app.py
"""
from __future__ import annotations

import html
import inspect
import io
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

try:
    import altair as alt
except Exception:  # pragma: no cover
    alt = None

import data_loader
import pptx_engine

# ---------------------------------------------------------------------------
# Page Config & Compatibility Helpers
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Audit Monthly Slide Generator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_SHEET_URL = (
    "https://docs.google.com/spreadsheets/d/1SpbMKMwqqT3JlUHi4b4WcCndQ-R8BlVIJGf43EARd4Q/edit?gid=548632772#gid=548632772"
)
BASE_DIR = Path(__file__).resolve().parent
DEFAULT_TEMPLATE_PATH = BASE_DIR / "templates" / "Audit_Present_Soft_Corporate_V2_Prompt(2).pptx"

# Rose Quartz Warm Glass Palette (Theme 05)
ACCENT_PRIMARY = "#EA580C"    # Warm Coral Orange
ACCENT_SECONDARY = "#E11D48"  # Rose Quartz Crimson
ACCENT_TEAL = "#0F766E"       # Deep Seafoam Teal
ACCENT_AMBER = "#D97706"      # Champagne Gold
TEXT_PRIMARY = "#1E293B"
TEXT_MUTED = "#64748B"


def _full_width_kw(fn: Any) -> dict[str, Any]:
    """Use width='stretch' on newer Streamlit (>=1.49) and use_container_width=True on older versions."""
    try:
        params = inspect.signature(fn).parameters
        if "width" in params:
            return {"width": "stretch"}
    except Exception:
        pass
    return {"use_container_width": True}


BTN_FULL = _full_width_kw(st.button)
DL_FULL = _full_width_kw(st.download_button)
DF_FULL = _full_width_kw(st.dataframe)
ALT_FULL = _full_width_kw(st.altair_chart)


# ---------------------------------------------------------------------------
# iOS 27 Liquid Glass — 05 Rose Quartz Warm Glass CSS (Balanced & Overflow-Safe)
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=Prompt:wght@300;400;500;600;700&display=swap');

      html {
        scroll-behavior: smooth;
      }

      *, *::before, *::after {
        box-sizing: border-box;
      }

      html, body, [class*="css"], .stApp {
        font-family: 'Prompt', -apple-system, BlinkMacSystemFont, sans-serif !important;
        color: #1E293B !important;
      }

      /* Warm Champagne-Blush Ambient Mesh Background */
      [data-testid="stAppViewContainer"] {
        background:
          radial-gradient(circle at 12% 10%, rgba(249, 115, 22, 0.20) 0%, transparent 40%),
          radial-gradient(circle at 88% 18%, rgba(244, 63, 94, 0.17) 0%, transparent 42%),
          radial-gradient(circle at 52% 88%, rgba(234, 179, 8, 0.16) 0%, transparent 46%),
          linear-gradient(135deg, #FFF5EB 0%, #FDF2F8 50%, #FEF7E6 100%) !important;
        background-attachment: fixed !important;
      }

      [data-testid="stHeader"] {
        background: rgba(255, 248, 243, 0.58) !important;
        backdrop-filter: blur(18px) saturate(170%) !important;
        -webkit-backdrop-filter: blur(18px) saturate(170%) !important;
        border-bottom: 1px solid rgba(255, 255, 255, 0.72) !important;
      }

      .block-container {
        padding-top: 1.4rem !important;
        padding-bottom: 3rem !important;
        max-width: 1380px !important;
      }

      /* Frosted Milk-Glass Sidebar */
      [data-testid="stSidebar"] {
        background: rgba(255, 255, 255, 0.64) !important;
        backdrop-filter: blur(26px) saturate(185%) !important;
        -webkit-backdrop-filter: blur(26px) saturate(185%) !important;
        border-right: 1px solid rgba(255, 255, 255, 0.90) !important;
        box-shadow: 6px 0 30px rgba(154, 52, 18, 0.05) !important;
      }

      [data-testid="stSidebar"] * {
        color: #1E293B;
      }

      [data-testid="stSidebar"] [data-testid="stCaptionContainer"] {
        overflow-wrap: anywhere;
      }

      /* Sidebar Inputs & Selectboxes */
      [data-testid="stSidebar"] input,
      [data-testid="stSidebar"] [data-baseweb="select"] > div {
        background: rgba(255, 255, 255, 0.80) !important;
        border: 1px solid rgba(234, 88, 12, 0.18) !important;
        border-radius: 14px !important;
        color: #1E293B !important;
      }

      /* Buttons */
      [data-testid="stDownloadButton"] button[kind="primary"],
      button[kind="primary"] {
        background: linear-gradient(135deg, #EA580C 0%, #E11D48 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.45) !important;
        border-radius: 16px !important;
        font-weight: 600 !important;
        padding: 0.68rem 1.15rem !important;
        box-shadow: 0 10px 24px rgba(225, 29, 72, 0.24), inset 0 1px 0 rgba(255, 255, 255, 0.42) !important;
        transition: all 0.2s ease !important;
      }

      [data-testid="stDownloadButton"] button[kind="primary"]:hover,
      button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0 14px 28px rgba(225, 29, 72, 0.32), inset 0 1px 0 rgba(255, 255, 255, 0.55) !important;
      }

      [data-testid="stSidebar"] button[kind="secondary"] {
        background: rgba(255, 255, 255, 0.82) !important;
        color: #9A3412 !important;
        border: 1px solid rgba(234, 88, 12, 0.25) !important;
        border-radius: 14px !important;
        font-weight: 600 !important;
      }

      /* Prevent column children from overflowing horizontally */
      [data-testid="column"] {
        min-width: 0 !important;
      }

      /* Liquid Glass Surface Base */
      .lg-card {
        background: rgba(255, 255, 255, 0.68);
        backdrop-filter: blur(22px) saturate(180%);
        -webkit-backdrop-filter: blur(22px) saturate(180%);
        border: 1px solid rgba(255, 255, 255, 0.92);
        border-radius: 22px;
        padding: 18px 20px;
        box-shadow: 0 10px 30px rgba(154, 52, 18, 0.06), inset 0 1px 0 rgba(255, 255, 255, 0.96);
        margin-bottom: 14px;
        overflow: hidden;
      }

      /* Hero Bento Card */
      .lg-hero {
        background: linear-gradient(135deg, rgba(30, 41, 59, 0.93) 0%, rgba(194, 65, 12, 0.88) 100%);
        backdrop-filter: blur(22px) saturate(175%);
        -webkit-backdrop-filter: blur(22px) saturate(175%);
        border: 1px solid rgba(255, 255, 255, 0.36);
        border-radius: 24px;
        padding: 24px 26px;
        color: #FFFFFF !important;
        box-shadow: 0 16px 38px rgba(154, 52, 18, 0.18), inset 0 1px 0 rgba(255, 255, 255, 0.36);
        margin-bottom: 12px;
        min-height: 224px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
      }
      .lg-hero-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        padding: 4px 12px;
        border-radius: 999px;
        background: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.28);
        font-size: 0.78rem;
        font-weight: 600;
        color: #FFFFFF;
        width: fit-content;
        margin-bottom: 10px;
      }
      .lg-hero-dot {
        width: 8px; height: 8px; border-radius: 999px;
        background: #34D399; display: inline-block;
        box-shadow: 0 0 8px rgba(52, 211, 153, 0.8);
      }
      .lg-hero-title {
        font-size: 1.68rem;
        font-weight: 700;
        color: #FFFFFF;
        line-height: 1.25;
        margin: 0;
      }
      .lg-hero-month {
        font-size: 1.02rem;
        font-weight: 500;
        color: rgba(255, 255, 255, 0.92);
        margin-top: 4px;
      }
      .lg-hero-meta {
        font-size: 0.82rem;
        color: rgba(255, 255, 255, 0.80);
        margin-top: 14px;
        line-height: 1.55;
      }

      /* Readiness Matrix Grid */
      .lg-matrix-grid {
        display: grid;
        grid-template-columns: repeat(3, minmax(0, 1fr));
        gap: 10px;
        margin-top: 12px;
      }
      @media (max-width: 900px) {
        .lg-matrix-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      }
      .lg-mini-card {
        display: block;
        text-decoration: none !important;
        background: rgba(255, 255, 255, 0.64);
        border: 1px solid rgba(255, 255, 255, 0.92);
        border-radius: 16px;
        padding: 10px 12px;
        color: #1E293B !important;
        box-shadow: 0 4px 14px rgba(154, 52, 18, 0.05), inset 0 1px 0 rgba(255, 255, 255, 0.92);
        transition: transform 0.18s ease, box-shadow 0.18s ease, border-color 0.18s ease;
        min-width: 0;
      }
      .lg-mini-card:hover {
        transform: translateY(-2px);
        border-color: rgba(234, 88, 12, 0.45);
        box-shadow: 0 10px 22px rgba(234, 88, 12, 0.12);
      }
      .lg-mini-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 4px;
        font-size: 0.72rem;
        color: #64748B;
      }
      .lg-mini-topic {
        font-size: 0.79rem;
        font-weight: 600;
        color: #334155;
        margin-top: 3px;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }
      .lg-mini-val {
        font-size: 1.02rem;
        font-weight: 700;
        color: #0F172A;
        margin-top: 2px;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }

      /* Badges */
      .badge-ok {
        display: inline-block; padding: 2px 9px; border-radius: 999px;
        background: rgba(16, 185, 129, 0.15); color: #047857;
        font-size: 0.72rem; font-weight: 700; white-space: nowrap;
      }
      .badge-warn {
        display: inline-block; padding: 2px 9px; border-radius: 999px;
        background: rgba(225, 29, 72, 0.14); color: #BE123C;
        font-size: 0.72rem; font-weight: 700; white-space: nowrap;
      }
      .badge-wait {
        display: inline-block; padding: 2px 9px; border-radius: 999px;
        background: rgba(100, 116, 139, 0.14); color: #475569;
        font-size: 0.72rem; font-weight: 600; white-space: nowrap;
      }
      .delta-down {
        display: inline-block; padding: 2px 9px; border-radius: 999px;
        background: rgba(225, 29, 72, 0.12); color: #BE123C;
        font-size: 0.74rem; font-weight: 600; white-space: nowrap;
      }
      .delta-up {
        display: inline-block; padding: 2px 9px; border-radius: 999px;
        background: rgba(16, 185, 129, 0.14); color: #047857;
        font-size: 0.74rem; font-weight: 600; white-space: nowrap;
      }
      .delta-flat {
        display: inline-block; padding: 2px 9px; border-radius: 999px;
        background: rgba(100, 116, 139, 0.12); color: #475569;
        font-size: 0.74rem; font-weight: 600; white-space: nowrap;
      }

      /* Section Header Bar */
      .lg-sec-head {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 12px;
        margin: 28px 0 12px 0;
        padding-top: 6px;
        scroll-margin-top: 76px;
      }
      .lg-sec-left {
        display: flex;
        align-items: center;
        gap: 12px;
        min-width: 0;
      }
      .lg-sec-num {
        width: 36px; height: 36px;
        border-radius: 12px;
        background: linear-gradient(135deg, #EA580C 0%, #E11D48 100%);
        color: #FFFFFF;
        font-weight: 700;
        font-size: 0.92rem;
        display: flex; align-items: center; justify-content: center;
        box-shadow: 0 6px 16px rgba(234, 88, 12, 0.28);
        flex-shrink: 0;
      }
      .lg-sec-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #0F172A;
        line-height: 1.25;
      }
      .lg-sec-sub {
        font-size: 0.80rem;
        color: #64748B;
        margin-top: 2px;
      }

      /* KPI Bento Tile (Uniform Height) */
      .lg-kpi {
        background: rgba(255, 255, 255, 0.68);
        backdrop-filter: blur(20px) saturate(180%);
        -webkit-backdrop-filter: blur(20px) saturate(180%);
        border: 1px solid rgba(255, 255, 255, 0.92);
        border-radius: 20px;
        padding: 16px 18px;
        box-shadow: 0 8px 24px rgba(154, 52, 18, 0.06), inset 0 1px 0 rgba(255, 255, 255, 0.96);
        min-height: 124px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        margin-bottom: 14px;
        overflow: hidden;
      }
      .lg-kpi-label {
        font-size: 0.80rem;
        color: #64748B;
        font-weight: 500;
      }
      .lg-kpi-val {
        font-size: 1.72rem;
        font-weight: 700;
        color: #0F172A;
        line-height: 1.15;
        margin: 6px 0;
      }
      .lg-kpi-foot {
        font-size: 0.76rem;
        color: #64748B;
      }

      /* Horizontal Glass Progress Bar */
      .lg-bar-row {
        margin-bottom: 10px;
      }
      .lg-bar-row:last-child {
        margin-bottom: 0;
      }
      .lg-bar-head {
        display: flex;
        justify-content: space-between;
        align-items: baseline;
        gap: 8px;
        font-size: 0.81rem;
        margin-bottom: 4px;
        color: #334155;
      }
      .lg-bar-lbl {
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
        min-width: 0;
      }
      .lg-bar-num {
        white-space: nowrap;
        flex-shrink: 0;
      }
      .lg-bar-track {
        width: 100%;
        height: 8px;
        border-radius: 999px;
        background: rgba(154, 52, 18, 0.09);
        overflow: hidden;
      }
      .lg-bar-fill {
        height: 100%;
        border-radius: 999px;
      }

      /* Split Ratio Bar & Legend */
      .lg-split-bar {
        display: flex;
        width: 100%;
        height: 11px;
        border-radius: 999px;
        overflow: hidden;
        background: rgba(154, 52, 18, 0.09);
        margin: 10px 0 8px 0;
      }
      .lg-split-legend {
        display: flex;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 4px 12px;
        font-size: 0.78rem;
        color: #334155;
      }

      /* Compact Embedded Glass Mini-Table (inside left cards for visual symmetry) */
      .lg-mini-table {
        width: 100%;
        border-collapse: collapse;
        margin-top: 14px;
        font-size: 0.79rem;
      }
      .lg-mini-table th {
        text-align: right;
        padding: 6px 8px;
        color: #64748B;
        font-weight: 600;
        border-bottom: 1px solid rgba(154, 52, 18, 0.12);
      }
      .lg-mini-table th:first-child,
      .lg-mini-table td:first-child {
        text-align: left;
      }
      .lg-mini-table td {
        text-align: right;
        padding: 6px 8px;
        color: #1E293B;
        border-bottom: 1px solid rgba(154, 52, 18, 0.06);
      }
      .lg-mini-table tr:last-child td {
        border-bottom: none;
      }
      .lg-mini-table tr.is-curr td {
        font-weight: 700;
        color: #9A3412;
        background: rgba(234, 88, 12, 0.06);
      }

      /* Chip Grid for Special Plates (02 Class) */
      .lg-chip-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(115px, 1fr));
        gap: 8px;
        margin-top: 8px;
      }
      .lg-chip {
        background: rgba(253, 242, 248, 0.78);
        border: 1px solid rgba(225, 29, 72, 0.16);
        border-radius: 12px;
        padding: 8px 10px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 6px;
        font-size: 0.79rem;
      }

      /* Sidebar Quick-Jump Links */
      .lg-jump-wrap {
        display: flex;
        flex-direction: column;
        gap: 5px;
        margin-top: 6px;
      }
      .lg-jump-link {
        display: flex;
        align-items: center;
        justify-content: space-between;
        text-decoration: none !important;
        padding: 7px 11px;
        border-radius: 12px;
        background: rgba(255, 255, 255, 0.60);
        border: 1px solid rgba(255, 255, 255, 0.88);
        color: #334155 !important;
        font-size: 0.80rem;
        font-weight: 500;
        transition: all 0.16s ease;
      }
      .lg-jump-link:hover {
        background: rgba(234, 88, 12, 0.12);
        border-color: rgba(234, 88, 12, 0.35);
        color: #9A3412 !important;
        transform: translateX(2px);
      }

      /* Staff Spotlight Card */
      .lg-staff-card {
        background: rgba(255, 255, 255, 0.70);
        backdrop-filter: blur(20px) saturate(180%);
        border: 1px solid rgba(255, 255, 255, 0.94);
        border-radius: 20px;
        padding: 16px 18px;
        box-shadow: 0 8px 24px rgba(154, 52, 18, 0.06), inset 0 1px 0 rgba(255, 255, 255, 0.96);
        margin-bottom: 12px;
        min-height: 142px;
      }
      .lg-staff-name {
        font-size: 1.02rem;
        font-weight: 700;
        color: #0F172A;
      }
      .lg-staff-stat {
        display: flex;
        gap: 8px;
        margin-top: 8px;
        flex-wrap: wrap;
      }
      .lg-staff-pill {
        background: rgba(234, 88, 12, 0.08);
        border: 1px solid rgba(234, 88, 12, 0.16);
        border-radius: 11px;
        padding: 5px 10px;
        font-size: 0.77rem;
        color: #9A3412;
      }

      /* Style Streamlit Native Charts & Dataframes on Glass — Strict Overflow Containment */
      [data-testid="stVegaLiteChart"] {
        background: rgba(255, 255, 255, 0.68) !important;
        backdrop-filter: blur(20px) saturate(180%) !important;
        -webkit-backdrop-filter: blur(20px) saturate(180%) !important;
        border: 1px solid rgba(255, 255, 255, 0.92) !important;
        border-radius: 22px !important;
        padding: 14px 16px 10px 14px !important;
        box-shadow: 0 10px 30px rgba(154, 52, 18, 0.06), inset 0 1px 0 rgba(255, 255, 255, 0.96) !important;
        overflow: hidden !important;
        width: 100% !important;
        max-width: 100% !important;
      }

      [data-testid="stVegaLiteChart"] > div,
      [data-testid="stVegaLiteChart"] canvas,
      [data-testid="stVegaLiteChart"] svg {
        max-width: 100% !important;
      }

      [data-testid="stDataFrame"] {
        background: rgba(255, 255, 255, 0.68) !important;
        backdrop-filter: blur(18px) saturate(175%) !important;
        border: 1px solid rgba(255, 255, 255, 0.92) !important;
        border-radius: 20px !important;
        padding: 10px 12px !important;
        box-shadow: 0 8px 24px rgba(154, 52, 18, 0.05) !important;
        overflow: hidden !important;
      }

      /* Pre-Export Validation Warning Banners */
      .lg-alert-err {
        background: rgba(254, 226, 226, 0.88);
        backdrop-filter: blur(16px);
        border: 1px solid rgba(225, 29, 72, 0.45);
        border-left: 4px solid #E11D48;
        border-radius: 14px;
        padding: 10px 14px;
        margin-bottom: 10px;
        color: #881337;
        font-size: 0.80rem;
        line-height: 1.45;
        box-shadow: 0 6px 18px rgba(225, 29, 72, 0.10);
      }
      .lg-alert-warn {
        background: rgba(254, 243, 199, 0.88);
        backdrop-filter: blur(16px);
        border: 1px solid rgba(217, 119, 6, 0.42);
        border-left: 4px solid #D97706;
        border-radius: 14px;
        padding: 10px 14px;
        margin-bottom: 10px;
        color: #78350F;
        font-size: 0.80rem;
        line-height: 1.45;
        box-shadow: 0 6px 18px rgba(217, 119, 6, 0.09);
      }

      hr {
        border-color: rgba(154, 52, 18, 0.12) !important;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# UI Rendering Helpers
# ---------------------------------------------------------------------------
def _esc(val: Any) -> str:
    return html.escape(str(val))


def _status_badge_html(status_text: str) -> str:
    st_txt = str(status_text or "").strip()
    if st_txt in ("ยอดตรง", "พร้อม"):
        return f'<span class="badge-ok">✓ {_esc(st_txt)}</span>'
    if "ไม่ตรง" in st_txt or "ผิด" in st_txt:
        return f'<span class="badge-warn">⚠ {_esc(st_txt)}</span>'
    return f'<span class="badge-wait">• {_esc(st_txt or "รอข้อมูล")}</span>'


def _mom_badge_html(mom: dict[str, Any] | None, suffix: str = "จากเดือนก่อน") -> str:
    if not mom:
        return '<span class="delta-flat">• —</span>'
    direction = mom.get("direction", "flat")
    pct_text = mom.get("pct_text", "0.00%")
    if direction == "up":
        return f'<span class="delta-up">↑ +{_esc(pct_text)} {_esc(suffix)}</span>'
    if direction == "down":
        return f'<span class="delta-down">↓ -{_esc(pct_text)} {_esc(suffix)}</span>'
    return f'<span class="delta-flat">• {_esc(pct_text)} {_esc(suffix)}</span>'


def _section_header(sec_id: str, num: str, title: str, subtitle: str, status: str) -> None:
    st.markdown(
        f"""
        <div id="{_esc(sec_id)}" class="lg-sec-head">
          <div class="lg-sec-left">
            <div class="lg-sec-num">{_esc(num)}</div>
            <div>
              <div class="lg-sec-title">{_esc(title)}</div>
              <div class="lg-sec-sub">{_esc(subtitle)}</div>
            </div>
          </div>
          <div>{_status_badge_html(status)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _kpi_card(label: str, value: str, footer_html: str) -> None:
    st.markdown(
        f"""
        <div class="lg-kpi">
          <div class="lg-kpi-label">{_esc(label)}</div>
          <div class="lg-kpi-val">{_esc(value)}</div>
          <div class="lg-kpi-foot">{footer_html}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _mini_table_html(headers: list[str], rows: list[list[Any]], highlight_last: bool = True) -> str:
    th_html = "".join(f"<th>{_esc(h)}</th>" for h in headers)
    body_rows = []
    for i, r in enumerate(rows):
        cls = ' class="is-curr"' if (highlight_last and i == len(rows) - 1) else ""
        tds = []
        for j, cell in enumerate(r):
            if j > 0 and isinstance(cell, (int, float)):
                tds.append(f"<td>{int(round(cell)):,}</td>")
            else:
                tds.append(f"<td>{_esc(cell)}</td>")
        body_rows.append(f"<tr{cls}>{''.join(tds)}</tr>")
    return (
        f'<table class="lg-mini-table">'
        f"<thead><tr>{th_html}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody>"
        f"</table>"
    )


def _render_altair_bar(
    df: pd.DataFrame,
    x_col: str,
    y_col: str,
    color: str,
    title: str = "",
    height: int = 250,
    x_sort: list[Any] | None = None,
    dense_x: bool = False,
) -> None:
    if alt is None:
        if title:
            st.markdown(f"**{title}**")
        st.bar_chart(df.set_index(x_col)[[y_col]], color=color)
        return

    axis_kw: dict[str, Any] = {
        "labelAngle": 0,
        "labelColor": TEXT_MUTED,
        "labelFont": "Prompt, sans-serif",
        "labelFontSize": 10 if dense_x else 11,
        "tickSize": 0,
        "labelPadding": 6,
    }
    if dense_x:
        axis_kw["labelOverlap"] = "parity"

    title_spec = (
        alt.TitleParams(
            text=title,
            anchor="start",
            font="Prompt, sans-serif",
            fontSize=13,
            fontWeight=600,
            color=TEXT_PRIMARY,
            offset=12,
        )
        if title
        else ""
    )

    chart = (
        alt.Chart(df, title=title_spec)
        .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5, color=color)
        .encode(
            x=alt.X(
                f"{x_col}:O",
                sort=x_sort,
                title=None,
                scale=alt.Scale(paddingInner=0.26, paddingOuter=0.18),
                axis=alt.Axis(**axis_kw),
            ),
            y=alt.Y(
                f"{y_col}:Q",
                title=None,
                axis=alt.Axis(
                    labelColor=TEXT_MUTED,
                    labelFont="Prompt, sans-serif",
                    labelFontSize=10,
                    gridColor="rgba(154,52,18,0.08)",
                    domain=False,
                    tickSize=0,
                ),
            ),
            tooltip=[x_col, alt.Tooltip(f"{y_col}:Q", format=",")],
        )
        .properties(
            height=height,
            autosize=alt.AutoSizeParams(type="fit", contains="padding"),
            padding={"left": 4, "right": 10, "top": 4, "bottom": 4},
        )
        .configure(background="transparent")
        .configure_view(strokeWidth=0, fill="transparent")
    )
    st.altair_chart(chart, **ALT_FULL)


def _render_altair_grouped(
    df_long: pd.DataFrame,
    x_col: str,
    y_col: str,
    series_col: str,
    domain: list[str],
    colors: list[str],
    title: str = "",
    height: int = 270,
    x_sort: list[Any] | None = None,
) -> None:
    if alt is None:
        if title:
            st.markdown(f"**{title}**")
        piv = df_long.pivot(index=x_col, columns=series_col, values=y_col).fillna(0)
        st.bar_chart(piv)
        return

    title_spec = (
        alt.TitleParams(
            text=title,
            anchor="start",
            font="Prompt, sans-serif",
            fontSize=13,
            fontWeight=600,
            color=TEXT_PRIMARY,
            offset=12,
        )
        if title
        else ""
    )

    chart = (
        alt.Chart(df_long, title=title_spec)
        .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
        .encode(
            x=alt.X(
                f"{x_col}:O",
                sort=x_sort,
                title=None,
                scale=alt.Scale(paddingInner=0.28, paddingOuter=0.18),
                axis=alt.Axis(
                    labelAngle=0,
                    labelColor=TEXT_MUTED,
                    labelFont="Prompt, sans-serif",
                    labelFontSize=11,
                    tickSize=0,
                    labelPadding=6,
                ),
            ),
            xOffset=alt.XOffset(f"{series_col}:N", sort=domain),
            y=alt.Y(
                f"{y_col}:Q",
                title=None,
                axis=alt.Axis(
                    labelColor=TEXT_MUTED,
                    labelFont="Prompt, sans-serif",
                    labelFontSize=10,
                    gridColor="rgba(154,52,18,0.08)",
                    domain=False,
                    tickSize=0,
                ),
            ),
            color=alt.Color(
                f"{series_col}:N",
                scale=alt.Scale(domain=domain, range=colors),
                legend=alt.Legend(
                    orient="top",
                    title=None,
                    labelColor=TEXT_PRIMARY,
                    labelFont="Prompt, sans-serif",
                    labelFontSize=11,
                ),
            ),
            tooltip=[x_col, series_col, alt.Tooltip(f"{y_col}:Q", format=",")],
        )
        .properties(
            height=height,
            autosize=alt.AutoSizeParams(type="fit", contains="padding"),
            padding={"left": 4, "right": 10, "top": 4, "bottom": 4},
        )
        .configure(background="transparent")
        .configure_view(strokeWidth=0, fill="transparent")
    )
    st.altair_chart(chart, **ALT_FULL)


def _progress_bars_html(
    items: list[tuple[str, int | float]],
    bar_gradient: str = "linear-gradient(90deg, #EA580C 0%, #E11D48 100%)",
    empty_msg: str = "ยังไม่มีรายการในเดือนนี้",
) -> str:
    clean = [(str(k), float(v or 0)) for k, v in items if float(v or 0) > 0]
    if not clean:
        return f'<div style="color:#64748B;font-size:0.84rem;padding:8px 0;">{_esc(empty_msg)}</div>'
    max_v = max(v for _, v in clean) or 1.0
    total_v = sum(v for _, v in clean) or 1.0
    rows = []
    for label, val in clean:
        w = max(4.0, (val / max_v) * 100.0)
        pct = (val / total_v) * 100.0
        rows.append(
            f'<div class="lg-bar-row">'
            f'  <div class="lg-bar-head"><span class="lg-bar-lbl">{_esc(label)}</span>'
            f'  <span class="lg-bar-num"><b>{int(round(val)):,}</b> <span style="color:#64748B;">({pct:.1f}%)</span></span></div>'
            f'  <div class="lg-bar-track"><div class="lg-bar-fill" style="width:{w:.1f}%;background:{bar_gradient};"></div></div>'
            f'</div>'
        )
    return "".join(rows)


# ---------------------------------------------------------------------------
# Optional Team Password Gate (active only when APP_PASSWORD is set in Secrets)
# ---------------------------------------------------------------------------
def _require_password_if_configured() -> None:
    try:
        expected_pw = str(st.secrets.get("APP_PASSWORD", "")).strip()
    except Exception:
        expected_pw = ""
    if not expected_pw:
        return
    if st.session_state.get("_audit_auth_ok"):
        return

    _, mid, _ = st.columns([1.2, 1.6, 1.2])
    with mid:
        st.markdown(
            '''
            <div class="lg-hero" style="min-height:auto;margin-top:3rem;">
              <div class="lg-hero-pill"><span class="lg-hero-dot"></span> จำกัดสิทธิ์เฉพาะทีมงานที่เกี่ยวข้อง</div>
              <div class="lg-hero-title">Audit Monthly Report</div>
              <div class="lg-hero-meta" style="margin-top:6px;">กรุณากรอกรหัสผ่านของทีมเพื่อเข้าดูข้อมูลและดาวน์โหลดสไลด์ PowerPoint</div>
            </div>
            ''',
            unsafe_allow_html=True,
        )
        with st.form("audit_login_form", clear_on_submit=False):
            pw_in = st.text_input("รหัสผ่านเข้าใช้งาน", type="password", placeholder="กรอกรหัสผ่าน...")
            submitted = st.form_submit_button("🔓 เข้าสู่ระบบ", type="primary", **BTN_FULL)
            if submitted:
                if pw_in == expected_pw:
                    st.session_state["_audit_auth_ok"] = True
                    st.rerun()
                else:
                    st.error("รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง")
    st.stop()


_require_password_if_configured()


# ---------------------------------------------------------------------------
# Cached Google Sheet Fetcher
# ---------------------------------------------------------------------------
@st.cache_data(ttl=120, show_spinner=False)
def _cached_fetch_sheet(url: str) -> bytes:
    return data_loader.fetch_google_sheet_bytes(url)


# ---------------------------------------------------------------------------
# Sidebar Controls
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown(
        """
        <div style="display:flex;align-items:center;gap:10px;margin-bottom:14px;">
          <div style="width:38px;height:38px;border-radius:13px;background:linear-gradient(135deg,#EA580C,#E11D48);
                      color:#FFF;font-weight:700;display:flex;align-items:center;justify-content:center;
                      box-shadow:0 6px 16px rgba(234,88,12,0.28);flex-shrink:0;">AU</div>
          <div>
            <div style="font-weight:700;font-size:0.98rem;color:#0F172A;line-height:1.2;">Audit Slide System</div>
            <div style="font-size:0.74rem;color:#9A3412;">Rose Quartz Liquid Glass</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("##### ⚙️ แหล่งข้อมูลรายงาน")
    source_mode = st.radio(
        "วิธีดึงข้อมูลรายงาน",
        ["เชื่อมต่อ Google Sheet อัตโนมัติ", "อัปโหลดไฟล์ Excel (.xlsx)"],
        index=0,
        label_visibility="collapsed",
    )

    excel_bytes: bytes | None = None
    if source_mode == "เชื่อมต่อ Google Sheet อัตโนมัติ":
        sheet_url = st.text_input("ลิงก์ Google Sheet (Data Audit)", value=DEFAULT_SHEET_URL)
        if st.button("🔄 รีเฟรชข้อมูลล่าสุด", **BTN_FULL):
            _cached_fetch_sheet.clear()
        try:
            with st.spinner("กำลังดึงข้อมูลล่าสุดจาก Google Sheet..."):
                excel_bytes = _cached_fetch_sheet(sheet_url)
            st.success("เชื่อมต่อ Google Sheet สำเร็จ")
        except Exception as e:
            st.error(
                f"ไม่สามารถดึงไฟล์จาก Google Sheet ได้: {e}\n\n"
                "💡 ตรวจสอบว่าแชร์ไฟล์แบบ 'ทุกคนที่มีลิงก์ดูได้' หรือสลับไปใช้โหมดอัปโหลดไฟล์ .xlsx แทน"
            )
    else:
        up_xlsx = st.file_uploader("เลือกไฟล์ Data Audit (.xlsx)", type=["xlsx"])
        if up_xlsx is not None:
            excel_bytes = up_xlsx.getvalue()

    st.divider()
    st.markdown("##### 🎨 ไฟล์ Template PowerPoint")
    use_custom_tmpl = st.checkbox("อัปโหลด Template .pptx ใหม่เอง", value=False)
    template_bytes: bytes | None = None
    if use_custom_tmpl:
        up_pptx = st.file_uploader("เลือกไฟล์ Template (.pptx)", type=["pptx"])
        if up_pptx is not None:
            template_bytes = up_pptx.getvalue()
    else:
        if DEFAULT_TEMPLATE_PATH.exists():
            template_bytes = DEFAULT_TEMPLATE_PATH.read_bytes()
            st.caption(f"✅ Master Template: `{DEFAULT_TEMPLATE_PATH.name}`")
        else:
            st.warning("ไม่พบไฟล์ Master Template ในโฟลเดอร์ `templates/` กรุณาอัปโหลดไฟล์ .pptx")
            up_pptx = st.file_uploader("เลือกไฟล์ Template (.pptx)", type=["pptx"])
            if up_pptx is not None:
                template_bytes = up_pptx.getvalue()


# ---------------------------------------------------------------------------
# Empty State Guard
# ---------------------------------------------------------------------------
if not excel_bytes:
    st.markdown(
        """
        <div class="lg-hero">
          <div>
            <div class="lg-hero-pill"><span class="lg-hero-dot"></span> พร้อมเชื่อมต่อข้อมูล</div>
            <div class="lg-hero-title">Audit Monthly Report System</div>
          </div>
          <div class="lg-hero-meta">เชื่อมต่อ Google Sheet หรืออัปโหลดไฟล์ Excel ทางด้านซ้ายเพื่อพรีวิวข้อมูลทั้ง 9 หัวข้อและออกไฟล์ PowerPoint 21 สไลด์อัตโนมัติ</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

available_months, default_ym = data_loader.list_available_months(io.BytesIO(excel_bytes))
if not available_months:
    st.error("ไม่พบคอลัมน์เดือนในไฟล์ข้อมูล กรุณาตรวจสอบแท็บ `01 Product-Day`")
    st.stop()

with st.sidebar:
    st.divider()
    st.markdown("##### 📅 เลือกเดือนรายงาน")
    month_labels = {ym: f"{data_loader.thai_month_full(ym)} ({ym})" for ym in available_months}
    default_idx = available_months.index(default_ym) if default_ym in available_months else len(available_months) - 1
    selected_ym = st.selectbox(
        "เดือนรายงาน",
        options=available_months,
        index=default_idx,
        format_func=lambda ym: month_labels[ym],
        label_visibility="collapsed",
    )

report = data_loader.load_report_data(io.BytesIO(excel_bytes), selected_ym)

readiness_list: list[dict[str, Any]] = report["readiness"]
status_by_idx = {i + 1: item["status"] for i, item in enumerate(readiness_list)}
ok_count = sum(1 for r in readiness_list if r["status"] in ("ยอดตรง", "พร้อม"))
total_topics = len(readiness_list)

# Sidebar Quick-Jump Links (9 Presentation Topics)
with st.sidebar:
    st.divider()
    st.markdown("##### 🧭 ทางลัด 9 หัวข้อ (เลื่อนดูหน้าเดียว)")
    jump_items = [
        ("sec-01", "01 Product/Day"),
        ("sec-02", "02 Class ไม่ตรง"),
        ("sec-03", "03 HQ สูญหาย"),
        ("sec-04", "04 รถยกเว้น"),
        ("sec-05", "05 Dispute"),
        ("sec-06", "06 TXN Manual"),
        ("sec-07", "07 ชดเชยส่วนต่าง"),
        ("sec-08", "08 SLA ประจำเดือน"),
        ("sec-09", "09 Performance Team"),
    ]
    jump_html = ['<div class="lg-jump-wrap">']
    for sec_id, lbl in jump_items:
        jump_html.append(f'<a class="lg-jump-link" href="#{sec_id}"><span>{lbl}</span><span>↓</span></a>')
    jump_html.append("</div>")
    st.markdown("".join(jump_html), unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# TOP HERO BENTO + 9-TOPIC READINESS MATRIX
# ---------------------------------------------------------------------------
presenters_str = " • ".join([p for p in report["presenters"] if p]) or "—"
three_m_str = " / ".join(report["three_months_short"])

col_hero, col_matrix = st.columns([5, 7], gap="medium")

with col_hero:
    st.markdown(
        f"""
        <div class="lg-hero">
          <div>
            <div class="lg-hero-pill"><span class="lg-hero-dot"></span> พร้อมออกสไลด์ {ok_count} / {total_topics} หัวข้อ</div>
            <div class="lg-hero-title">Audit Monthly Report</div>
            <div class="lg-hero-month">ประจำเดือน {_esc(report['month_full'])}</div>
          </div>
          <div class="lg-hero-meta">
            ผู้จัดทำรายงาน: {_esc(presenters_str)}<br>
            เปรียบเทียบย้อนหลัง 3 เดือน: {_esc(three_m_str)}
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    # Pre-Export Data Readiness & Mismatch Warning Banner
    mismatch_items = [
        r for r in readiness_list if ("ไม่ตรง" in str(r["status"]) or "ผิด" in str(r["status"]))
    ]
    waiting_items = [
        r for r in readiness_list
        if r["status"] not in ("ยอดตรง", "พร้อม") and r not in mismatch_items
    ]
    if mismatch_items:
        names = " • ".join(_esc(r["topic"]) for r in mismatch_items)
        st.markdown(
            f'<div class="lg-alert-err">'
            f'<b>🚨 แจ้งเตือนก่อนดาวน์โหลด: พบยอดไม่ตรง {len(mismatch_items)} หัวข้อ</b><br>'
            f'{names}<br>'
            f'<span style="opacity:0.88;">กรุณาตรวจสอบและแก้ไขตัวเลขใน Google Sheet ก่อนนำสไลด์ไปใช้งาน</span>'
            f'</div>',
            unsafe_allow_html=True,
        )
    if waiting_items:
        names = " • ".join(_esc(r["topic"]) for r in waiting_items)
        st.markdown(
            f'<div class="lg-alert-warn">'
            f'<b>⏳ ข้อมูลยังไม่ครบ {len(waiting_items)} หัวข้อ</b><br>'
            f'{names}'
            f'</div>',
            unsafe_allow_html=True,
        )

    if template_bytes:
        try:
            pptx_bytes = pptx_engine.generate_pptx_bytes(template_bytes, report)
            yr_be = int(selected_ym.split("-")[0]) + 543
            mo_num = selected_ym.split("-")[1]
            out_name = f"Audit_Monthly_Report_{yr_be}_{mo_num}.pptx"
            if mismatch_items:
                dl_label = f"⚠️ ดาวน์โหลด PowerPoint ({report['month_short']}) — พบยอดไม่ตรง {len(mismatch_items)} หัวข้อ"
            elif waiting_items:
                dl_label = f"⬇️ ดาวน์โหลด PowerPoint ({report['month_short']}) — ข้อมูลครบ {ok_count}/{total_topics} หัวข้อ"
            else:
                dl_label = f"⬇️ ดาวน์โหลด PowerPoint 21 สไลด์ ({report['month_short']})"
            st.download_button(
                label=dl_label,
                data=pptx_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                **DL_FULL,
            )
        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดขณะสร้างไฟล์ PPTX: {e}")
    else:
        st.warning("กรุณาระบุไฟล์ Template .pptx ทางด้านซ้ายก่อนดาวน์โหลด")

with col_matrix:
    cards_html = []
    for idx, item in enumerate(readiness_list):
        sec_target = f"sec-{idx + 1:02d}"
        cards_html.append(
            f'<a class="lg-mini-card" href="#{sec_target}">'
            f'  <div class="lg-mini-top"><span>สไลด์ {_esc(item["slide"])}</span>{_status_badge_html(item["status"])}</div>'
            f'  <div class="lg-mini-topic">{_esc(item["topic"])}</div>'
            f'  <div class="lg-mini-val">{_esc(item["value"])}</div>'
            f'</a>'
        )
    st.markdown(
        f"""
        <div class="lg-card" style="margin-bottom:0;">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
            <div>
              <div style="font-weight:700;font-size:0.98rem;color:#0F172A;">สถานะความพร้อมข้อมูล 9 หัวข้อหลัก</div>
              <div style="font-size:0.76rem;color:#64748B;">คลิกการ์ดเพื่อเลื่อนไปยังหัวข้อนั้นทันที หรือเลื่อนเมาส์ลงดูต่อเนื่อง</div>
            </div>
            <span class="badge-ok">✓ {ok_count}/{total_topics} พร้อม</span>
          </div>
          <div class="lg-matrix-grid">{"".join(cards_html)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# 01 PRODUCT / DAY (สไลด์ 04)
# ---------------------------------------------------------------------------
pd_data = report["product_day"]
pd_total = pd_data["total"] or 0
prev_pct = (pd_data["prev_work"] / pd_total * 100.0) if pd_total > 0 else 0.0
curr_pct = (pd_data["curr_work"] / pd_total * 100.0) if pd_total > 0 else 0.0

_section_header(
    "sec-01",
    "01",
    "Product / Day — ภาพรวมปริมาณงานรายวัน",
    f"สไลด์ 04 • รวม {pd_total:,} เคส (Class {pd_data['class_err']:,} • HQ {pd_data['hq']:,} • ยกเว้น {pd_data['exempt']:,})",
    status_by_idx.get(1, "รอข้อมูล"),
)

k1, k2, k3, k4 = st.columns(4)
with k1:
    _kpi_card("รวม 3 ประเภท", f"{pd_total:,}", _mom_badge_html(pd_data.get("mom")))
with k2:
    _kpi_card("งานเดือนก่อนหน้า", f"{pd_data['prev_work']:,}", f"{prev_pct:.1f}% ของยอดรวม")
with k3:
    _kpi_card("งานเดือนปัจจุบัน", f"{pd_data['curr_work']:,}", f"{curr_pct:.1f}% ของยอดรวม")
with k4:
    _kpi_card(
        f"เฉลี่ยต่อวัน ({len(pd_data['daily'])} วัน)",
        f"{pd_data['avg_day']:,}",
        f'<span class="badge-ok">Min {pd_data["min_day"]:,} • Max {pd_data["max_day"]:,}</span>',
    )

c01_l, c01_r = st.columns([8, 4], gap="medium")
with c01_l:
    daily_df = pd.DataFrame(
        {"วันที่": [str(d) for d in range(1, len(pd_data["daily"]) + 1)], "จำนวนรายการ": pd_data["daily"]}
    )
    _render_altair_bar(
        daily_df,
        x_col="วันที่",
        y_col="จำนวนรายการ",
        color=ACCENT_PRIMARY,
        title=f"จำนวนรายการรายวัน ({report['month_full']})",
        height=260,
        x_sort=daily_df["วันที่"].tolist(),
        dense_x=True,
    )
with c01_r:
    m3_df = pd.DataFrame({"เดือน": report["three_months_short"], "จำนวนรายการ": pd_data["three_months"]})
    _render_altair_bar(
        m3_df,
        x_col="เดือน",
        y_col="จำนวนรายการ",
        color=ACCENT_SECONDARY,
        title="เปรียบเทียบย้อนหลัง 3 เดือน",
        height=260,
        x_sort=report["three_months_short"],
    )


# ---------------------------------------------------------------------------
# 02 CLASS ไม่ตรง (สไลด์ 06) — Balanced 2-Column Bento [5, 7]
# ---------------------------------------------------------------------------
ce = report["class_err"]
_section_header(
    "sec-02",
    "02",
    "Class ไม่ตรง — สัดส่วนสมาชิกและประเภทรถ R2–R7",
    f"สไลด์ 06 • รวม {ce['total']:,} เคส • Non-Member {ce['non_member']:,} ({ce['non_member_pct']:.1f}%) vs Member {ce['member']:,} ({ce['member_pct']:.1f}%)",
    status_by_idx.get(2, "รอข้อมูล"),
)

c02_l, c02_r = st.columns([5, 7], gap="medium")
with c02_l:
    nm_p = max(0.0, min(100.0, float(ce["non_member_pct"])))
    mb_p = max(0.0, min(100.0, float(ce["member_pct"])))
    st.markdown(
        f"""
        <div class="lg-card">
          <div class="lg-kpi-label">ยอดรวม Class ไม่ตรง ({_esc(report['month_short'])})</div>
          <div class="lg-kpi-val">{ce['total']:,} <span style="font-size:0.9rem;font-weight:500;color:#64748B;">เคส</span></div>
          <div style="margin-bottom:12px;">{_mom_badge_html(ce.get('mom'))}</div>
          <div style="font-size:0.80rem;font-weight:600;color:#334155;">สัดส่วน Non-Member vs Member</div>
          <div class="lg-split-bar">
            <div style="width:{nm_p:.1f}%;background:{ACCENT_PRIMARY};"></div>
            <div style="width:{mb_p:.1f}%;background:{ACCENT_TEAL};"></div>
          </div>
          <div class="lg-split-legend">
            <span>● Non-Member <b>{ce['non_member']:,}</b> ({nm_p:.1f}%)</span>
            <span>● Member <b>{ce['member']:,}</b> ({mb_p:.1f}%)</span>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    m3_ce = pd.DataFrame({"เดือน": report["three_months_short"], "จำนวน": ce["three_months"]})
    _render_altair_bar(
        m3_ce,
        x_col="เดือน",
        y_col="จำนวน",
        color=ACCENT_PRIMARY,
        title="แนวโน้ม Class ไม่ตรง (ย้อนหลัง 3 เดือน)",
        height=205,
        x_sort=report["three_months_short"],
    )

with c02_r:
    others_items = [(str(k), int(round(float(v or 0)))) for k, v in ce.get("others", []) if float(v or 0) > 0]
    if others_items:
        chips_html = "".join(
            f'<div class="lg-chip"><span>{_esc(k)}</span><b style="color:#BE123C;">{v:,}</b></div>'
            for k, v in others_items
        )
        others_block = f'<div class="lg-chip-grid">{chips_html}</div>'
    else:
        others_block = '<div style="color:#64748B;font-size:0.82rem;margin-top:6px;">ไม่มีรายการป้ายพิเศษในเดือนนี้</div>'

    st.markdown(
        f"""
        <div class="lg-card" style="min-height:438px;display:flex;flex-direction:column;justify-content:space-between;">
          <div>
            <div style="font-weight:700;font-size:0.94rem;color:#0F172A;margin-bottom:12px;">แยกตามประเภทรถ (R2–R7)</div>
            {_progress_bars_html(ce['r2_r7'], 'linear-gradient(90deg, #EA580C 0%, #FB923C 100%)')}
          </div>
          <div style="margin-top:16px;padding-top:14px;border-top:1px solid rgba(154,52,18,0.10);">
            <div style="font-weight:700;font-size:0.88rem;color:#0F172A;">ป้ายพิเศษ / อื่น ๆ</div>
            {others_block}
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# 03 HQ สูญหาย (สไลด์ 08) — Balanced 2-Column Bento [5, 7]
# ---------------------------------------------------------------------------
hq = report["hq"]
hq_found_curr = hq["found"][-1] if hq["found"] else 0
hq_nf_curr = hq["not_found"][-1] if hq["not_found"] else 0
hq_sum = (hq_found_curr + hq_nf_curr) or 1
hq_f_pct = hq_found_curr / hq_sum * 100.0
hq_nf_pct = hq_nf_curr / hq_sum * 100.0

_section_header(
    "sec-03",
    "03",
    "HQ สูญหาย — สถานะการตรวจสอบในระบบ",
    f"สไลด์ 08 • รวม {hq['total']:,} เคส • พบในระบบ {hq_found_curr:,} ({hq_f_pct:.1f}%) • ไม่พบ {hq_nf_curr:,} ({hq_nf_pct:.1f}%)",
    status_by_idx.get(3, "รอข้อมูล"),
)

c03_l, c03_r = st.columns([5, 7], gap="medium")
with c03_l:
    hq_rows = [
        [m, f_v, nf_v, t_v]
        for m, f_v, nf_v, t_v in zip(report["three_months_short"], hq["found"], hq["not_found"], hq["totals"])
    ]
    st.markdown(
        f"""
        <div class="lg-card" style="min-height:316px;display:flex;flex-direction:column;justify-content:space-between;">
          <div>
            <div class="lg-kpi-label">ยอดรวม HQ สูญหาย ({_esc(report['month_short'])})</div>
            <div class="lg-kpi-val">{hq['total']:,} <span style="font-size:0.9rem;font-weight:500;color:#64748B;">เคส</span></div>
            <div style="margin-bottom:12px;">{_mom_badge_html(hq.get('mom'))}</div>
            <div class="lg-split-bar">
              <div style="width:{hq_f_pct:.1f}%;background:{ACCENT_TEAL};"></div>
              <div style="width:{hq_nf_pct:.1f}%;background:{ACCENT_SECONDARY};"></div>
            </div>
            <div class="lg-split-legend">
              <span>● พบในระบบ <b>{hq_found_curr:,}</b> ({hq_f_pct:.1f}%)</span>
              <span>● ไม่พบในระบบ <b>{hq_nf_curr:,}</b> ({hq_nf_pct:.1f}%)</span>
            </div>
          </div>
          {_mini_table_html(["เดือน", "พบในระบบ", "ไม่พบ", "รวม"], hq_rows)}
        </div>
        """,
        unsafe_allow_html=True,
    )

with c03_r:
    hq_long = pd.DataFrame(
        [{"เดือน": m, "สถานะ": "พบในระบบ", "จำนวน": v} for m, v in zip(report["three_months_short"], hq["found"])]
        + [{"เดือน": m, "สถานะ": "ไม่พบในระบบ", "จำนวน": v} for m, v in zip(report["three_months_short"], hq["not_found"])]
    )
    _render_altair_grouped(
        hq_long,
        x_col="เดือน",
        y_col="จำนวน",
        series_col="สถานะ",
        domain=["พบในระบบ", "ไม่พบในระบบ"],
        colors=[ACCENT_TEAL, ACCENT_SECONDARY],
        title="เปรียบเทียบพบในระบบ vs ไม่พบในระบบ (ย้อนหลัง 3 เดือน)",
        height=290,
        x_sort=report["three_months_short"],
    )


# ---------------------------------------------------------------------------
# 04 รถยกเว้น (สไลด์ 10) — Balanced 2-Column Bento [5, 7]
# ---------------------------------------------------------------------------
ex = report["exempt"]
_section_header(
    "sec-04",
    "04",
    "รถยกเว้น — จำแนกตามหน่วยงาน",
    f"สไลด์ 10 • รวม {ex['total']:,} เคส • พบ {sum(1 for _, v in ex['items'] if v > 0)} หน่วยงานที่มีรายการ",
    status_by_idx.get(4, "รอข้อมูล"),
)

c04_l, c04_r = st.columns([5, 7], gap="medium")
with c04_l:
    st.markdown(
        f"""
        <div class="lg-card">
          <div class="lg-kpi-label">ยอดรวมรถยกเว้น ({_esc(report['month_short'])})</div>
          <div class="lg-kpi-val">{ex['total']:,} <span style="font-size:0.9rem;font-weight:500;color:#64748B;">เคส</span></div>
          <div>{_mom_badge_html(ex.get('mom'))}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    m3_ex = pd.DataFrame({"เดือน": report["three_months_short"], "จำนวน": ex["three_months"]})
    _render_altair_bar(
        m3_ex,
        x_col="เดือน",
        y_col="จำนวน",
        color=ACCENT_AMBER,
        title="แนวโน้มรถยกเว้น (ย้อนหลัง 3 เดือน)",
        height=190,
        x_sort=report["three_months_short"],
    )

with c04_r:
    st.markdown(
        f"""
        <div class="lg-card" style="min-height:368px;">
          <div style="font-weight:700;font-size:0.94rem;color:#0F172A;margin-bottom:12px;">รายละเอียดตามหน่วยงาน ({_esc(report['month_short'])})</div>
          {_progress_bars_html(ex['items'], 'linear-gradient(90deg, #D97706 0%, #EA580C 100%)', 'ไม่มีรายการรถยกเว้นในเดือนนี้')}
        </div>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# 05 DISPUTE (สไลด์ 12) — Balanced 2-Column Bento [5, 7]
# ---------------------------------------------------------------------------
dp = report["dispute"]
dp_norm = dp["normal"][-1] if dp["normal"] else 0
dp_ex = dp["exempt"][-1] if dp["exempt"] else 0
dp_sum = (dp_norm + dp_ex) or 1
dp_norm_pct = dp_norm / dp_sum * 100.0
dp_ex_pct = dp_ex / dp_sum * 100.0

_section_header(
    "sec-05",
    "05",
    "Dispute — รายการโต้แย้งค่าผ่านทาง",
    f"สไลด์ 12 • รวม {dp['total']:,} เคส • ปกติ {dp_norm:,} ({dp_norm_pct:.1f}%) • ยกเว้น {dp_ex:,} ({dp_ex_pct:.1f}%)",
    status_by_idx.get(5, "รอข้อมูล"),
)

c05_l, c05_r = st.columns([5, 7], gap="medium")
with c05_l:
    dp_rows = [
        [m, n_v, e_v, t_v]
        for m, n_v, e_v, t_v in zip(report["three_months_short"], dp["normal"], dp["exempt"], dp["totals"])
    ]
    st.markdown(
        f"""
        <div class="lg-card" style="min-height:316px;display:flex;flex-direction:column;justify-content:space-between;">
          <div>
            <div class="lg-kpi-label">ยอดรวม Dispute ({_esc(report['month_short'])})</div>
            <div class="lg-kpi-val">{dp['total']:,} <span style="font-size:0.9rem;font-weight:500;color:#64748B;">เคส</span></div>
            <div style="margin-bottom:12px;">{_mom_badge_html(dp.get('mom'))}</div>
            <div class="lg-split-bar">
              <div style="width:{dp_norm_pct:.1f}%;background:{ACCENT_PRIMARY};"></div>
              <div style="width:{max(dp_ex_pct, 1.5 if dp_ex > 0 else 0):.1f}%;background:{ACCENT_TEAL};"></div>
            </div>
            <div class="lg-split-legend">
              <span>● ปกติ <b>{dp_norm:,}</b> ({dp_norm_pct:.1f}%)</span>
              <span>● ยกเว้น <b>{dp_ex:,}</b> ({dp_ex_pct:.1f}%)</span>
            </div>
          </div>
          {_mini_table_html(["เดือน", "ปกติ", "ยกเว้น", "รวม"], dp_rows)}
        </div>
        """,
        unsafe_allow_html=True,
    )

with c05_r:
    m3_dp = pd.DataFrame({"เดือน": report["three_months_short"], "จำนวน": dp["totals"]})
    _render_altair_bar(
        m3_dp,
        x_col="เดือน",
        y_col="จำนวน",
        color=ACCENT_PRIMARY,
        title="แนวโน้ม Dispute ย้อนหลัง 3 เดือน",
        height=290,
        x_sort=report["three_months_short"],
    )


# ---------------------------------------------------------------------------
# 06 TXN MANUAL (สไลด์ 14) — Balanced 2-Column Bento [5, 7]
# ---------------------------------------------------------------------------
tm = report["txn_manual"]
tm_lost = tm["lost"][-1] if tm["lost"] else 0
tm_wrong = tm["wrong"][-1] if tm["wrong"] else 0
tm_tow = tm["tow"][-1] if tm["tow"] else 0

_section_header(
    "sec-06",
    "06",
    "TXN Manual — รายการบันทึกด้วยตนเอง",
    f"สไลด์ 14 • รวม {tm['total']:,} เคส • รถสูญหาย {tm_lost:,} • อนุมัติผิด {tm_wrong:,} • รถลากจูง {tm_tow:,}",
    status_by_idx.get(6, "รอข้อมูล"),
)

c06_l, c06_r = st.columns([5, 7], gap="medium")
with c06_l:
    st.markdown(
        f"""
        <div class="lg-card" style="min-height:316px;display:flex;flex-direction:column;justify-content:space-between;">
          <div>
            <div class="lg-kpi-label">ยอดรวม TXN Manual ({_esc(report['month_short'])})</div>
            <div class="lg-kpi-val">{tm['total']:,} <span style="font-size:0.9rem;font-weight:500;color:#64748B;">เคส</span></div>
            <div style="margin-bottom:14px;">{_mom_badge_html(tm.get('mom'))}</div>
          </div>
          <div>
            {_progress_bars_html([('รถสูญหาย', tm_lost), ('อนุมัติผิด', tm_wrong), ('รถลากจูง', tm_tow)], 'linear-gradient(90deg, #E11D48 0%, #EA580C 100%)')}
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

with c06_r:
    tm_long = pd.DataFrame(
        [{"เดือน": m, "ประเภท": "รถสูญหาย", "จำนวน": v} for m, v in zip(report["three_months_short"], tm["lost"])]
        + [{"เดือน": m, "ประเภท": "อนุมัติผิด", "จำนวน": v} for m, v in zip(report["three_months_short"], tm["wrong"])]
        + [{"เดือน": m, "ประเภท": "รถลากจูง", "จำนวน": v} for m, v in zip(report["three_months_short"], tm["tow"])]
    )
    _render_altair_grouped(
        tm_long,
        x_col="เดือน",
        y_col="จำนวน",
        series_col="ประเภท",
        domain=["รถสูญหาย", "อนุมัติผิด", "รถลากจูง"],
        colors=[ACCENT_SECONDARY, ACCENT_PRIMARY, ACCENT_AMBER],
        title="เปรียบเทียบแยกประเภท TXN Manual (ย้อนหลัง 3 เดือน)",
        height=290,
        x_sort=report["three_months_short"],
    )


# ---------------------------------------------------------------------------
# 07 ชดเชยส่วนต่าง (สไลด์ 16)
# ---------------------------------------------------------------------------
comp = report["compensation"]
thai_m = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
filled_months = sum(
    1 for a, b in zip(comp["months_curr"], comp["months_back"]) if (a or 0) > 0 or (b or 0) > 0
)

_section_header(
    "sec-07",
    "07",
    "ชดเชยส่วนต่าง — แนวโน้มรายเดือนเทียบค่าเฉลี่ยรายปี",
    f"สไลด์ 16 • บันทึกข้อมูลแล้ว {filled_months} เดือน • เฉลี่ยปี 68: {comp['avg68_curr']:,.0f} / {comp['avg68_back']:,.0f}",
    status_by_idx.get(7, "รอข้อมูล"),
)

ck1, ck2, ck3 = st.columns(3)
with ck1:
    _kpi_card("เฉลี่ยปี 67 (ณ เดือน / ย้อนหลัง)", f"{comp['avg67_curr']:,.0f}", f"ย้อนหลังเฉลี่ย {comp['avg67_back']:,.0f}")
with ck2:
    _kpi_card("เฉลี่ยปี 68 (ณ เดือน / ย้อนหลัง)", f"{comp['avg68_curr']:,.0f}", f"ย้อนหลังเฉลี่ย {comp['avg68_back']:,.0f}")
with ck3:
    _kpi_card("เดือนที่มีข้อมูล", f"{filled_months} / 12 เดือน", _mom_badge_html(comp.get("mom"), "เดือนล่าสุด"))

comp_long = pd.DataFrame(
    [{"เดือน": m, "ประเภท": "ณ เดือนตรวจสอบ", "จำนวนเงิน": float(v or 0)} for m, v in zip(thai_m, comp["months_curr"])]
    + [{"เดือน": m, "ประเภท": "ย้อนหลัง", "จำนวนเงิน": float(v or 0)} for m, v in zip(thai_m, comp["months_back"])]
)
_render_altair_grouped(
    comp_long,
    x_col="เดือน",
    y_col="จำนวนเงิน",
    series_col="ประเภท",
    domain=["ณ เดือนตรวจสอบ", "ย้อนหลัง"],
    colors=[ACCENT_PRIMARY, ACCENT_TEAL],
    title="แนวโน้มชดเชยส่วนต่างรายเดือน (ณ เดือนตรวจสอบ vs ย้อนหลัง)",
    height=265,
    x_sort=thai_m,
)

with st.expander("ดูตารางตัวเลขชดเชยส่วนต่างรายเดือน (12 เดือน)", expanded=False):
    df_comp = pd.DataFrame(
        {
            "เดือน": thai_m,
            "ณ เดือนตรวจสอบ": comp["months_curr"],
            "ย้อนหลัง": comp["months_back"],
        }
    )
    st.dataframe(df_comp, hide_index=True, **DF_FULL)


# ---------------------------------------------------------------------------
# 08 SLA ประจำเดือน (สไลด์ 18) & 09 PERFORMANCE TEAM (สไลด์ 20)
# ---------------------------------------------------------------------------
sla = report["sla"]
sla_days = (sla["pass"] + sla["fail"]) or 0
sla_rate = (sla["pass"] / sla_days * 100.0) if sla_days > 0 else 0.0

_section_header(
    "sec-08",
    "08",
    "SLA ประจำเดือน — ความตรงต่อเวลาภายใน 24 ชม.",
    f"สไลด์ 18 • Pass {sla['pass']} / {sla_days} วัน ({sla_rate:.1f}%) • ค่าปรับ {sla['fine']:,.0f} บาท",
    status_by_idx.get(8, "รอข้อมูล"),
)

s1, s2, s3 = st.columns(3)
with s1:
    _kpi_card("ภายใน 24 ชม. (Pass)", f"{sla['pass']} วัน", f'<span class="badge-ok">✓ {sla_rate:.1f}% ของวันทั้งหมด</span>')
with s2:
    fail_badge = (
        f'<span class="badge-warn">⚠ {sla["fail"]} วัน</span>'
        if sla["fail"] > 0
        else '<span class="badge-ok">✓ ไม่มีล่าช้า</span>'
    )
    _kpi_card("เกิน 24 ชม. (Not Pass)", f"{sla['fail']} วัน", fail_badge)
with s3:
    fine_str = f"{sla['fine']:,.0f} บาท" if sla["fine"] > 0 else "0 บาท"
    fine_foot = '<span class="badge-warn">มีค่าปรับ</span>' if sla["fine"] > 0 else '<span class="badge-ok">✓ ไม่มีค่าปรับ</span>'
    _kpi_card("รวมค่าปรับ SLA", fine_str, fine_foot)

# 09 Performance Team
team = report["team"]
_section_header(
    "sec-09",
    "09",
    "Performance Team — ผลงานรายบุคคล",
    f"สไลด์ 20 • เจ้าหน้าที่ {len(team)} คน • รวม {sum(t['total'] for t in team):,} เคส",
    status_by_idx.get(9, "รอข้อมูล"),
)

if team:
    t_cols = st.columns(min(len(team), 3), gap="medium")
    for idx, member in enumerate(team):
        with t_cols[idx % len(t_cols)]:
            st.markdown(
                f"""
                <div class="lg-staff-card">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
                    <div class="lg-staff-name">👤 {_esc(member['name'])}</div>
                    <span class="badge-ok">{member['avg_day']:,} เคส/วัน</span>
                  </div>
                  <div class="lg-kpi-val" style="margin-top:8px;">{member['total']:,} <span style="font-size:0.86rem;font-weight:500;color:#64748B;">เคสทั้งหมด</span></div>
                  <div class="lg-staff-stat">
                    <div class="lg-staff-pill">วันทำงาน <b>{member['work_days']}</b> วัน</div>
                    <div class="lg-staff-pill">Class <b>{member['class_err']:,}</b></div>
                    <div class="lg-staff-pill">Dispute <b>{member['disp_price'] + member['disp_exempt'] + member['disp_fine']:,}</b></div>
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    df_team = pd.DataFrame(team).rename(
        columns={
            "name": "เจ้าหน้าที่",
            "class_err": "Class ไม่ตรง",
            "hq": "สูญหาย",
            "exempt": "ยกเว้น",
            "txn_manual": "TXN Manual",
            "disp_price": "Dispute ปรับราคา",
            "disp_exempt": "Dispute ยกเว้น",
            "disp_fine": "Dispute พินัย",
            "total": "รวม",
            "work_days": "วันทำงาน",
            "avg_day": "เฉลี่ย/วัน",
        }
    )
    st.dataframe(df_team, hide_index=True, **DF_FULL)
else:
    st.info("ยังไม่มีข้อมูล Performance Team ในเดือนนี้")
