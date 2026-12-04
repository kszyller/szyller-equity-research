"""Szyller Equity Research - desktop web app (Streamlit).
Start it with Szyller_App.bat; it opens in your browser at http://localhost:8501."""
import datetime as dt
import io
import json
import logging
import os
import zipfile
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

import szyller_config as cfg
import szyller_fmt as F
import szyller_lookup as L
import szyller_sec as S

APP_VERSION = "2.1"
# Private-bank palette: deep forest green, ivory paper, champagne gold
NAVY = "#0F2F23"      # primary (kept name for the charts code): deep forest green
GREEN2 = "#1E4A38"    # secondary green
SAGE = "#7C9A86"
GOLD = "#B8954E"      # champagne gold accent
IVORY = "#F7F3EA"
INK, MUTED = "#1B2620", "#6E7B73"
RATING_COLORS = {"BUY": "#2E6B48", "HOLD": "#9A7428", "SELL": "#7E2A2A"}
ASSETS = Path(__file__).resolve().parent / "assets"


def _b64(name):
    import base64
    try:
        return base64.b64encode((ASSETS / name).read_bytes()).decode()
    except OSError:
        return ""


MONO = _b64("ks_monogram.png")
st.set_page_config(page_title="Szyller Research Group", page_icon=str(ASSETS / "ks_favicon.png") if (ASSETS / "ks_favicon.png").exists() else "📈",
                   layout="wide", initial_sidebar_state="expanded")

CSS = f"""
<style>
  @import url('https://fonts.googleapis.com/css2?family=EB+Garamond:ital,wght@0,400;0,500;0,600;0,700;0,800;1,400;1,500&display=swap');
  html, body, [class*="st-"], .stMarkdown, .stText, p, li, label, input, textarea, select, button, td, th, div[data-baseweb] {{
      font-family: 'EB Garamond', Garamond, 'Times New Roman', serif !important;}}
  .material-icons, [data-testid="stIconMaterial"], span[class*="material"] {{font-family: 'Material Symbols Rounded' !important;}}
  #MainMenu, footer, [data-testid="stMainMenu"], [data-testid="stToolbarActions"], [data-testid="stAppDeployButton"] {{display: none !important;}}
  [data-testid="stToolbar"], [data-testid="stHeaderLogo"], [data-testid="stTopNav"], [data-testid="stTopNavLink"] {{visibility: visible !important;}}
  [data-testid="stTopNav"] {{gap: 4px;}}
  [data-testid="stDecoration"] {{display: none !important;}}
  /* ---------- top bar: firm navigation ---------- */
  [data-testid="stHeader"] {{background: linear-gradient(90deg, #0B241B 0%, {NAVY} 60%, {GREEN2} 100%) !important;
       border-bottom: 1px solid {GOLD}; height: 4.6rem !important; box-shadow: 0 4px 16px rgba(11,36,27,.25);}}
  [data-testid="stHeader"] [data-testid="stLogo"], [data-testid="stHeader"] img {{height: 3.1rem !important; max-height: 3.1rem !important; width: auto !important;}}
  [data-testid="stHeader"] a, [data-testid="stHeader"] [data-testid="stTopNavLinkContainer"] a span, [data-testid="stTopNavLink"] span {{
       color: #EFE6CF !important; font-family: 'EB Garamond', Garamond, serif !important; font-size: 1.12rem !important;
       letter-spacing: .06em; font-weight: 500;}}
  [data-testid="stTopNavLink"] {{border-radius: 2px !important; padding: 6px 14px !important;}}
  [data-testid="stTopNavLink"]:hover {{background: rgba(184,149,78,.16) !important;}}
  [data-testid="stTopNavLink"][aria-current="page"], [data-testid="stTopNavLink"].active {{box-shadow: inset 0 -2px 0 {GOLD}; background: rgba(255,255,255,.04) !important;}}
  [data-testid="stHeader"] button svg {{fill: #EFE6CF !important; color: #EFE6CF !important;}}
  [data-testid="stAppViewContainer"] .block-container {{padding-top: 6.2rem !important;}}
  .stApp {{background: {IVORY};}}
  .block-container {{padding-top: 1.2rem; padding-bottom: 3rem; max-width: 1300px;}}
  p, li, label {{font-size: 1.06rem;}}

  /* ---------- sidebar: deep green with ivory type ---------- */
  [data-testid="stSidebar"] {{background: linear-gradient(180deg, {NAVY} 0%, #0B241B 100%); border-right: 1px solid #0A1F17;}}
  [data-testid="stSidebar"] * {{color: #EFE6CF;}}
  [data-testid="stSidebar"] h3 {{font-variant: small-caps; letter-spacing: .12em; font-weight: 600; color: {GOLD} !important;
       font-size: 1.05rem; border-bottom: 1px solid rgba(184,149,78,.35); padding-bottom: 4px;}}
  [data-testid="stSidebar"] input, [data-testid="stSidebar"] textarea, [data-testid="stSidebar"] [data-baseweb="select"] div {{
       background: #163D2E !important; color: #F7F3EA !important; border-color: #2B5A46 !important;}}
  [data-testid="stSidebar"] hr {{border-color: rgba(184,149,78,.25);}}
  [data-testid="stSidebar"] [data-testid="stExpander"] {{border: 1px solid #2B5A46; border-radius: 6px; background: rgba(255,255,255,.02);}}
  .sz-side-brand {{display: flex; align-items: center; gap: 12px; margin: -6px 0 14px 0;}}
  .sz-side-brand img {{width: 50px; height: 50px;}}
  .sz-side-brand .n {{font-size: 1.25rem; font-weight: 600; letter-spacing: .02em; line-height: 1.1;}}
  .sz-side-brand .t {{font-size: .82rem; font-style: italic; color: #CDBF98 !important;}}

  /* ---------- hero ---------- */
  .sz-hero {{position: relative; overflow: hidden; color: #F7F3EA; border-radius: 4px; padding: 34px 40px 28px 40px; margin-bottom: 22px;
            background: radial-gradient(1200px 300px at 85% -40%, rgba(184,149,78,.22), transparent 60%),
                        linear-gradient(135deg, #0B241B 0%, {NAVY} 45%, {GREEN2} 100%);
            border: 1px solid #0A1F17; box-shadow: 0 10px 30px rgba(11,36,27,.25);}}
  .sz-hero:after {{content: ""; position: absolute; inset: 10px; border: 1px solid rgba(184,149,78,.45); pointer-events: none; border-radius: 2px;}}
  .sz-hero .row {{display: flex; align-items: center; gap: 26px;}}
  .sz-hero img.mono {{width: 96px; height: 96px; flex: none; filter: drop-shadow(0 4px 10px rgba(0,0,0,.35));}}
  .sz-hero .eyebrow {{font-variant: small-caps; letter-spacing: .28em; color: {GOLD}; font-size: .95rem; margin: 0 0 2px 0;}}
  .sz-hero h1 {{color: #F7F3EA; font-size: 2.7rem; font-weight: 500; margin: 0; letter-spacing: .01em; line-height: 1.05;}}
  .sz-hero .sub {{color: #DCD3BC; font-size: 1.12rem; margin: 8px 0 0 0; font-style: italic; max-width: 820px;}}
  .sz-hero .cred {{margin-top: 16px; padding-top: 12px; border-top: 1px solid rgba(184,149,78,.35); display: flex; flex-wrap: wrap;
                  gap: 6px 22px; font-size: .98rem; color: #EFE6CF;}}
  .sz-hero .cred b {{color: {GOLD}; font-weight: 600; letter-spacing: .04em;}}

  /* ---------- cards, KPIs, sections ---------- */
  .sz-card {{background: #FFFDF8; border: 1px solid #E5DCC7; border-top: 3px solid {GOLD}; border-radius: 3px; padding: 14px 18px 14px 18px; min-height: 152px;
            box-shadow: 0 2px 8px rgba(27,38,32,.05);}}
  .sz-kpi-label {{color: {MUTED}; font-size: .82rem; font-variant: small-caps; letter-spacing: .14em; margin-bottom: 2px;}}
  .sz-kpi-value {{color: {NAVY}; font-size: clamp(1.3rem, 2.2vw, 2.0rem); font-weight: 600; line-height: 1.15; white-space: nowrap;}}
  .sz-kpi-note {{color: {MUTED}; font-size: .9rem; margin-top: 2px; font-style: italic;}}
  .sz-pill {{display: inline-block; padding: 5px 22px; border-radius: 2px; color: #fff; font-weight: 600; letter-spacing: .22em;
            font-size: 1.05rem; font-variant: small-caps; box-shadow: inset 0 0 0 1px rgba(255,255,255,.25);}}
  .sz-company {{font-size: 2.15rem; font-weight: 600; color: {NAVY}; margin: 0; line-height: 1.15;}}
  .sz-meta {{color: {MUTED}; font-size: 1.0rem; margin: 2px 0 0 0; font-style: italic;}}
  .sz-section {{color: {NAVY}; font-weight: 600; font-size: 1.3rem; margin: 22px 0 10px 0; display: flex; align-items: center; gap: 12px;
               letter-spacing: .01em;}}
  .sz-section:after {{content: ""; flex: 1; height: 1px; background: linear-gradient(90deg, {GOLD}, rgba(184,149,78,0));}}
  .sz-flag {{padding: 9px 14px; border-radius: 2px; margin-bottom: 6px; font-size: 1.0rem; background: #FFFDF8;}}
  .sz-ERROR {{border-left: 3px solid #7E2A2A; background: #F8ECEA;}}
  .sz-WARN {{border-left: 3px solid #9A7428; background: #FAF3E3;}}
  .sz-INFO {{border-left: 3px solid {SAGE}; background: #F1F4EF;}}
  .sz-foot {{color: {MUTED}; font-size: .92rem; text-align: center; margin-top: 40px; padding-top: 14px; border-top: 1px solid #E5DCC7;
            font-style: italic;}}
  .sz-foot img {{width: 26px; height: 26px; vertical-align: middle; margin-right: 8px;}}

  /* ---------- buttons, inputs ---------- */
  button[kind="primary"], button[kind="primaryFormSubmit"], [data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"] {{
      background: {NAVY} !important; border: 1px solid {GOLD} !important; color: #F7F3EA !important; border-radius: 2px !important;
      letter-spacing: .08em; font-weight: 600 !important;}}
  button[kind="primary"]:hover, button[kind="primaryFormSubmit"]:hover, [data-testid="stBaseButton-primary"]:hover {{
      background: {GREEN2} !important; color: #fff !important; box-shadow: 0 0 0 2px rgba(184,149,78,.35);}}
  button[kind="secondary"], [data-testid="stBaseButton-secondary"] {{border-radius: 2px !important; border-color: #CFC4A8 !important;
      background: #FFFDF8 !important; color: {NAVY} !important;}}
  [data-testid="stForm"] {{background: #FFFDF8; border: 1px solid #E5DCC7; border-radius: 3px; padding: 18px 20px;}}
  [data-testid="stTextInput"] input {{font-size: 1.12rem !important;}}

  /* ---------- tabs: engraved buttons ---------- */
  .stTabs [role="tablist"] {{gap: 6px; flex-wrap: wrap; border-bottom: 1px solid #DCCFAE !important; margin: 8px 0 14px 0; padding-bottom: 8px;}}
  .stTabs .react-aria-SelectionIndicator, .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{display: none !important;}}
  .stTabs [role="tab"] {{height: auto !important; padding: 8px 18px !important; border-radius: 2px; background: #FFFDF8;
       border: 1px solid #DCCFAE; cursor: pointer;}}
  .stTabs [role="tab"] p {{font-size: 1.08rem !important; font-weight: 600; color: {NAVY}; letter-spacing: .03em;}}
  .stTabs [role="tab"]:hover {{border-color: {GOLD};}}
  .stTabs [role="tab"][aria-selected="true"] {{background: {NAVY}; border-color: {NAVY}; box-shadow: inset 0 -3px 0 {GOLD};}}
  .stTabs [role="tab"][aria-selected="true"] p {{color: #F7F3EA;}}
  .sz-dlhead {{font-weight: 600; color: {NAVY}; font-size: 1.12rem; margin: 4px 0 6px 0; font-variant: small-caps; letter-spacing: .1em;}}
  [data-testid="stDataFrame"] {{border: 1px solid #E5DCC7; border-radius: 3px;}}
  .sz-conf {{margin-top: 8px; font-size: .86rem; letter-spacing: .06em; font-variant: small-caps;}}
  .sz-conf-high {{color: #1E6B45;}} .sz-conf-medium {{color: #8A6D2F;}} .sz-conf-low {{color: #A23B2A; font-weight: 600;}}
  .sz-chk {{border-left: 3px solid #D9D4C7; padding: 6px 12px; margin: 6px 0; background: #FFFDF8; font-size: .95rem;}}
  .sz-chk span {{color: {MUTED}; font-size: .82rem;}}
  .sz-chk-pass {{border-left-color: #1E6B45;}} .sz-chk-warn {{border-left-color: {GOLD};}} .sz-chk-fail {{border-left-color: #A23B2A;}}
  .sz-lib {{background: #FFFDF8; border: 1px solid #E5DCC7; border-top: 3px solid {NAVY}; border-radius: 3px;
            padding: 16px 18px 12px 18px; min-height: 292px; margin-bottom: 8px;}}
  .sz-lib .top {{display: flex; justify-content: space-between; align-items: flex-start; gap: 10px;}}
  .sz-lib .nm {{font-size: 1.28rem; color: {NAVY}; font-weight: 600; line-height: 1.2;}}
  .sz-lib .tk {{font-size: .82rem; color: {MUTED}; margin-top: 3px;}}
  .sz-lib .bd {{color: #fff; font-size: .8rem; letter-spacing: .14em; padding: 4px 10px; border-radius: 2px; font-weight: 600;}}
  .sz-lib .nums {{display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; margin: 14px 0 10px 0;
                  border-top: 1px solid #EFE6CF; border-bottom: 1px solid #EFE6CF; padding: 8px 0;}}
  .sz-lib .nums span {{display: block; font-size: .72rem; color: {MUTED}; font-variant: small-caps; letter-spacing: .06em;}}
  .sz-lib .nums b {{font-size: 1.08rem; color: {INK};}}
  .sz-lib .hl {{font-style: italic; color: {INK}; font-size: .98rem; line-height: 1.45;}}
  .sz-lib .ft {{font-size: .76rem; color: {MUTED}; margin-top: 10px;}}
  .sz-implied {{background: #FFFDF8; border: 1px solid #E5DCC7; border-left: 4px solid {GOLD}; border-radius: 3px;
                 padding: 14px 20px 14px 18px; margin: 18px 0 6px 0;}}
  .sz-implied-k {{font-variant: small-caps; letter-spacing: .12em; color: {GOLD}; font-size: .95rem; margin-bottom: 4px;}}
  .sz-implied-t {{color: {INK}; font-size: 1.08rem; line-height: 1.55;}}
  .sz-implied-t b {{color: {NAVY};}}
  /* sliders, selects, sidebar logo */
  [data-baseweb="slider"] [role="slider"] {{background: {NAVY} !important; border: 2px solid {GOLD} !important; box-shadow: none !important;}}
  [data-testid="stSliderThumbValue"] {{color: {NAVY} !important; font-weight: 600;}}
  [data-baseweb="slider"] > div > div > div:first-child {{background: {GOLD} !important;}}
  [data-testid="stSidebar"] [data-testid="stSelectbox"] [role="group"] {{background: #163D2E !important; border: 1px solid #2B5A46 !important; border-radius: 3px;}}
  [data-testid="stSidebar"] [data-testid="stSelectbox"] input {{background: transparent !important; color: #EFE6CF !important;}}
  [data-testid="stSidebar"] [data-testid="stSelectbox"] [role="group"] button, [data-testid="stSidebar"] [data-testid="stSelectbox"] [role="group"] button:hover {{background: transparent !important; color: {GOLD} !important; border: none !important;}}
  [data-testid="stSidebarLogo"] {{height: 2.6rem !important; max-height: 2.6rem !important; width: auto !important; max-width: 100% !important;}}
  [data-testid="stSidebarHeader"] {{padding-bottom: 6px; border-bottom: 1px solid rgba(184,149,78,.3); margin-bottom: 8px;}}
  /* ---------- firm pages ---------- */
  .sz-phead {{padding: 6px 0 18px 0; margin-bottom: 8px; border-bottom: 1px solid #DCCFAE;}}
  .sz-phead .eyebrow {{font-variant: small-caps; letter-spacing: .3em; color: {GOLD}; font-size: 1.0rem; margin: 0;}}
  .sz-phead h1 {{color: {NAVY}; font-size: 2.6rem; font-weight: 500; margin: 2px 0 4px 0; line-height: 1.1;}}
  .sz-phead .sub {{color: {MUTED}; font-size: 1.15rem; font-style: italic; margin: 0; max-width: 900px;}}
  .sz-hero.home {{padding: 52px 48px 34px 48px;}}
  .sz-hero.home h1 {{font-size: 3.1rem;}}
  [data-testid="stPageLink"] a {{background: {NAVY}; border: 1px solid {GOLD}; border-radius: 2px; padding: 8px 16px; justify-content: center;}}
  [data-testid="stPageLink"] a span, [data-testid="stPageLink"] a p {{color: #F7F3EA !important; letter-spacing: .06em; font-size: 1.05rem;}}
  [data-testid="stPageLink"] a:hover {{background: {GREEN2};}}
  .sz-stats {{display: grid; grid-template-columns: repeat(4, 1fr); gap: 0; margin: 26px 0 8px 0; border-top: 1px solid #DCCFAE; border-bottom: 1px solid #DCCFAE;}}
  .sz-stats > div {{padding: 18px 20px; border-right: 1px solid #E5DCC7;}}
  .sz-stats > div:last-child {{border-right: none;}}
  .sz-stats b {{display: block; font-size: 2.3rem; font-weight: 500; color: {NAVY}; line-height: 1.1;}}
  .sz-stats span {{color: {MUTED}; font-size: 1.0rem; font-style: italic;}}
  .sz-grid3 {{display: grid; grid-template-columns: repeat(3, 1fr); gap: 18px;}}
  .sz-pillar {{background: #FFFDF8; border: 1px solid #E5DCC7; border-top: 3px solid {GOLD}; padding: 22px 24px; border-radius: 3px;}}
  .sz-pillar .num {{color: {GOLD}; font-size: 1.5rem; letter-spacing: .1em;}}
  .sz-pillar h3 {{color: {NAVY}; font-size: 1.55rem; font-weight: 600; margin: 2px 0 8px 0;}}
  .sz-pillar p {{color: {INK}; font-size: 1.06rem; line-height: 1.55; margin: 0;}}
  .sz-steps {{display: grid; grid-template-columns: repeat(5, 1fr); gap: 0; position: relative;}}
  .sz-steps .st {{padding: 0 16px 0 0; position: relative;}}
  .sz-steps .n {{width: 46px; height: 46px; border-radius: 50%; background: {NAVY}; color: #EFE6CF; border: 2px solid {GOLD};
       display: flex; align-items: center; justify-content: center; font-size: 1.35rem; margin-bottom: 10px; position: relative; z-index: 2;}}
  .sz-steps .st:not(:last-child):after {{content: ""; position: absolute; top: 23px; left: 46px; right: 0; height: 1px; background: {GOLD}; z-index: 1;}}
  .sz-steps h4 {{color: {NAVY}; font-size: 1.3rem; font-weight: 600; margin: 0 0 4px 0;}}
  .sz-steps p {{color: {MUTED}; font-size: 1.0rem; line-height: 1.45; margin: 0;}}
  .sz-deliv {{display: grid; grid-template-columns: repeat(5, 1fr); gap: 14px;}}
  .sz-deliv > div {{background: #FFFDF8; border: 1px solid #E5DCC7; padding: 16px 16px; border-radius: 3px;}}
  .sz-deliv .fmt {{font-variant: small-caps; letter-spacing: .16em; color: {GOLD}; font-size: .95rem;}}
  .sz-deliv h4, .sz-steps h4, .sz-pillar h3 {{padding: 0 !important;}}
  .sz-deliv h4 a, .sz-steps h4 a, .sz-pillar h3 a, .sz-phead h1 a {{display: none !important;}}
  .sz-deliv h4 {{color: {NAVY}; font-size: 1.25rem; font-weight: 600; margin: 2px 0 6px 0;}}
  .sz-deliv p {{color: {INK}; font-size: .98rem; line-height: 1.45; margin: 0;}}
  .sz-quote {{margin: 36px 0 6px 0; padding: 30px 40px; background: linear-gradient(135deg, #0B241B, {NAVY}); color: #F7F3EA; text-align: center;
       border-radius: 3px; position: relative;}}
  .sz-quote:after {{content: ""; position: absolute; inset: 8px; border: 1px solid rgba(184,149,78,.45);}}
  .sz-quote p {{font-size: 1.9rem; font-style: italic; margin: 0 0 6px 0; color: #F7F3EA;}}
  .sz-quote span {{font-variant: small-caps; letter-spacing: .25em; color: {GOLD};}}
  .sz-portrait {{width: 100%; max-width: 340px; aspect-ratio: 1; border-radius: 50%; padding: 8px; margin: 6px auto 18px auto;
       background: conic-gradient({GOLD}, #E7D3A1, {GOLD}, #8C6E33, {GOLD}); box-shadow: 0 12px 30px rgba(11,36,27,.25);}}
  .sz-portrait img {{width: 100%; height: 100%; object-fit: cover; border-radius: 50%; border: 5px solid {IVORY};}}
  .sz-contact {{text-align: center;}}
  .sz-contact .h {{font-variant: small-caps; letter-spacing: .22em; color: {GOLD}; margin: 0 0 4px 0;}}
  .sz-contact p {{margin: 2px 0;}}
  .sz-contact a {{color: {NAVY} !important; text-decoration: none; border-bottom: 1px solid {GOLD};}}
  .sz-story .lead {{font-size: 1.75rem; color: {NAVY}; font-style: italic; margin: 4px 0 14px 0; line-height: 1.25;}}
  .sz-story p {{font-size: 1.18rem; line-height: 1.65; color: {INK}; text-align: justify;}}
  .sz-facts {{display: grid; grid-template-columns: repeat(3, 1fr); gap: 0; margin-top: 18px; border-top: 1px solid #DCCFAE; border-bottom: 1px solid #DCCFAE;}}
  .sz-facts > div {{padding: 14px 16px; border-right: 1px solid #E5DCC7;}}
  .sz-facts > div:last-child {{border-right: none;}}
  .sz-facts span {{display: block; font-variant: small-caps; letter-spacing: .18em; color: {GOLD}; font-size: .95rem;}}
  .sz-facts b {{display: block; color: {NAVY}; font-size: 1.15rem; font-weight: 600;}}
  .sz-facts i {{color: {MUTED}; font-size: .98rem;}}
  .sz-mlist p {{font-size: 1.12rem; line-height: 1.6; padding: 8px 0 8px 22px; margin: 0; border-bottom: 1px solid #EEE6D2; position: relative;}}
  .sz-mlist p:before {{content: "◆"; color: {GOLD}; position: absolute; left: 0; top: 9px; font-size: .8rem;}}
  @media (max-width: 1100px) {{ .sz-steps, .sz-deliv {{grid-template-columns: repeat(2, 1fr); gap: 16px;}} .sz-stats {{grid-template-columns: repeat(2, 1fr);}} }}
  [data-testid="stMetricValue"] {{color: {NAVY};}}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ------------------------------------------------------------------ helpers
def usd(x, d=2):
    return "–" if x is None else (f"-${abs(x):,.{d}f}" if x < 0 else f"${x:,.{d}f}")


def pct(x, d=1):
    return "–" if x is None else f"{x:+.{d}%}"


def kpi(col, label, value, note=""):
    col.markdown(f'<div class="sz-card"><div class="sz-kpi-label">{label}</div><div class="sz-kpi-value">{value}</div>'
                 f'<div class="sz-kpi-note">{note}</div></div>', unsafe_allow_html=True)


def _alt_theme():
    return {"config": {"font": "EB Garamond", "background": "transparent",
                       "axis": {"labelFont": "EB Garamond", "titleFont": "EB Garamond", "labelFontSize": 13, "titleFontSize": 13,
                                "labelColor": INK, "titleColor": MUTED, "gridColor": "#E8E1CF", "domainColor": "#CFC4A8"},
                       "legend": {"labelFont": "EB Garamond", "labelFontSize": 13, "titleFont": "EB Garamond"},
                       "view": {"stroke": None}}}


try:
    alt.theme.register("szyller", enable=True)(_alt_theme)
except Exception:
    try:
        alt.themes.register("szyller", _alt_theme)
        alt.themes.enable("szyller")
    except Exception:
        pass


def football_chart(ff, price, target):
    df = pd.DataFrame([{"Method": x["method"], "Low": min(x["low"], x["high"]), "High": max(x["low"], x["high"]),
                        "Detail": x.get("detail", "")} for x in ff])
    kind = lambda m: "DCF" if m.startswith("DCF") else ("Comparables" if m.startswith("Comps") or m.startswith("Own") else "Reference")
    df["Kind"] = df["Method"].map(kind)
    base = alt.Chart(df).encode(y=alt.Y("Method:N", sort=list(df["Method"]), title=None, axis=alt.Axis(labelLimit=260, labelFontSize=12)))
    bars = base.mark_bar(cornerRadius=3, height=18).encode(
        x=alt.X("Low:Q", title="Value per share ($)", scale=alt.Scale(zero=False)), x2="High:Q",
        color=alt.Color("Kind:N", scale=alt.Scale(domain=["DCF", "Comparables", "Reference"], range=[NAVY, SAGE, "#C9C1AE"]),
                        legend=alt.Legend(title=None, orient="top")),
        tooltip=["Method", alt.Tooltip("Low:Q", format="$,.0f"), alt.Tooltip("High:Q", format="$,.0f"), "Detail"])
    lines = pd.DataFrame([{"v": price, "label": f"Price {usd(price, 0)}"}, {"v": target, "label": f"Target {usd(target, 0)}"}])
    rule = alt.Chart(lines).mark_rule(strokeWidth=2.5, strokeDash=[6, 4]).encode(
        x="v:Q", color=alt.Color("label:N", scale=alt.Scale(domain=list(lines["label"]), range=[MUTED, GOLD]),
                                 legend=alt.Legend(title=None, orient="top")), tooltip=["label"])
    return (bars + rule).properties(height=46 * len(df) + 50).resolve_scale(color="independent")


def fmt_df(df, fm=None, na="–"):
    """Format numbers as text for display so missing values show a dash (Streamlit's grid would print 'None')."""
    out = df.copy()
    for c, f in (fm or {}).items():
        if c in out.columns:
            out[c] = out[c].map(lambda v: f.format(v) if isinstance(v, (int, float)) and v == v else na)
    for c in out.columns:
        if out[c].dtype == object:
            out[c] = out[c].map(lambda v: na if v is None or (isinstance(v, float) and v != v) else v)
    return out


class Sty:
    """Drop-in for DataFrame.pipe(Sty).format(...) that returns display text with dashes for missing values."""
    def __init__(self, df):
        self.df = df

    def format(self, fm=None, na_rep="–"):
        return fmt_df(self.df, fm, na_rep)


def section(title):
    st.markdown(f'<div class="sz-section">{title}</div>', unsafe_allow_html=True)


@st.cache_resource(show_spinner=False)
def keys():
    try:
        return cfg.load_keys(), None
    except Exception as e:
        return {}, str(e)


@st.cache_data(show_spinner="Loading the SEC list of U.S.-listed companies…", ttl=24 * 3600)
def sec_tickers(user_agent):
    return S.SecClient(user_agent, logging.getLogger("szyller.app")).tickers()


def past_runs():
    runs = []
    if cfg.OUTPUTS.exists():
        for p in cfg.OUTPUTS.glob("Szyller_*_*/Szyller_*_Run_Summary_*.json"):
            try:
                d = json.loads(p.read_text(encoding="utf-8"))
                if d.get("status") == "done":
                    runs.append((p.stat().st_mtime, p, d))
            except Exception:
                pass
    return [(p, d) for _, p, d in sorted(runs, key=lambda x: x[0], reverse=True)]


FILE_LABELS = [("model", "Excel valuation model", "↓"), ("report", "Equity research report (Word)", "↓"),
               ("deck", "Pitch deck (PowerPoint)", "↓"), ("sources", "Sources & methodology (Word)", "↓"),
               ("powerbi_data", "Power BI dataset (Excel)", "↓"), ("football_png", "Football field chart (PNG)", "↓")]


def track_record_view(key):
    import szyller_track as T
    T.seed_from_outputs()
    rows = T._load()
    if not rows:
        st.caption("No calls logged yet. Every analysis you run is added here and scored automatically as time passes.")
        return
    if not T.scored_today() and not st.button("Score the track record against actual returns", key=f"trb_{key}", type="primary"):
        st.caption(f"{len(rows)} calls logged since {min(r['date'] for r in rows)}. Scoring fetches today's prices (about 30 seconds).")
        return
    with st.spinner("Scoring the live track record against actual returns…"):
        try:
            sc = T.score()
        except Exception as e:
            st.warning(f"Could not fetch prices to score the track record ({e}).")
            return
    sm = T.summary(sc)
    c = st.columns(4)
    kpi(c[0], "Calls logged", f"{sm['calls']}", f"since {sm['first']}")
    kpi(c[1], "On track", f"{sm['on_track']} of {sm['scored']}" if sm["scored"] else "–", "Buy beating / Sell lagging the S&P 500")
    kpi(c[2], "Buy ratings vs S&P", pct(sm["buy_excess"]) if sm["buy_excess"] is not None else "–", "average, to date")
    kpi(c[3], "Sell ratings vs S&P", pct(sm["sell_excess"]) if sm["sell_excess"] is not None else "–", "average, to date")
    df = pd.DataFrame([{"Date": r["date"], "Company": r["ticker"], "Rating": r["rating"], "Price then": r["price"], "Target": r["target"],
                        "Predicted": r.get("predicted_total_return"), "Actual to date": r.get("return_to_date"),
                        "S&P 500": r.get("spy_to_date"), "Vs S&P": r.get("excess_to_date"),
                        "3 mo": r.get("return_3m"), "6 mo": r.get("return_6m"), "12 mo": r.get("return_12m"),
                        "On track": {True: "yes", False: "no"}.get(r.get("on_track"), "–"), "Model": r.get("model_version")}
                       for r in sorted(sc, key=lambda r: r["date"], reverse=True)])
    for col_ in ("3 mo", "6 mo", "12 mo"):  # fill in as dates pass; show a dash until then
        df[col_] = df[col_].map(lambda v: f"{v:+.1%}" if isinstance(v, (int, float)) else "–")
    for col_ in ("Price then", "Target", "Predicted", "Actual to date", "S&P 500", "Vs S&P"):
        df[col_] = pd.to_numeric(df[col_], errors="coerce")
    st.dataframe(df.pipe(Sty).format({"Price then": "${:,.2f}", "Target": "${:,.2f}", "Predicted": "{:+.1%}", "Actual to date": "{:+.1%}",
                                  "S&P 500": "{:+.1%}", "Vs S&P": "{:+.1%}"},
                                 na_rep="–"), hide_index=True, width="stretch", key=f"tr_{key}")
    st.caption("Every rating is logged the moment it is issued, with the price and target shown at the time, and scored against the "
               "stock's actual total return (dividends included) versus the S&P 500. Unlike a backtest, it cannot use hindsight. "
               "Returns at 3, 6 and 12 months fill in as those dates pass.")




# ===================================================================== pages
FIRM = "Szyller Research Group"


def profile():
    try:
        return json.loads((Path(__file__).resolve().parent / "site_profile.json").read_text(encoding="utf-8"))
    except Exception:
        return {"name": "Kacper Szyller", "email": "kszyller9@gmail.com"}


def page_header(eyebrow, title, sub=""):
    st.markdown(f'<div class="sz-phead"><p class="eyebrow">{eyebrow}</p><h1>{title}</h1>'
                + (f'<p class="sub">{sub}</p>' if sub else "") + '</div>', unsafe_allow_html=True)


def html(s):
    st.markdown(s, unsafe_allow_html=True)



@st.cache_data(show_spinner=False)
def _model_base_case(path):
    try:
        from openpyxl import load_workbook
        p = Path(path)
        if not p.exists():
            return {}
        D = load_workbook(p, data_only=True, read_only=True)["DCF"]
        return {"base_g": D["D28"].value, "base_exit": D["F28"].value}
    except Exception:
        return {}


# --------------------------------------------------------------------- Research Library
@st.cache_data(show_spinner=False)
def _report_headline(path, mtime):
    """The report's page-1 headline (for runs saved before the headline was stored with the run)."""
    try:
        from docx import Document
        cell = Document(path).tables[0].rows[0].cells[0]
        ps = [p.text.strip() for p in cell.paragraphs if p.text.strip()]
        return ps[1] if len(ps) > 1 and len(ps[1]) < 180 and not ps[1].startswith("[") else None
    except Exception:
        return None


def library_runs(ai_only=False):
    """Latest completed analysis of each company in the outputs folder (with ai_only: latest with the written analysis)."""
    best = {}
    if not cfg.OUTPUTS.exists():
        return []
    for f in cfg.OUTPUTS.glob("Szyller_*_*/Szyller_*_Run_Summary_*.json"):
        try:
            d = json.loads(f.read_text(encoding="utf-8"))
        except Exception:
            continue
        if d.get("status") != "done" or not (d.get("summary") or {}).get("rating"):
            continue
        if ai_only and not (d.get("ai") or {}).get("model"):
            continue
        key = (d.get("ticker") or "").upper()
        if key not in best or f.stat().st_mtime > best[key][0]:
            best[key] = (f.stat().st_mtime, f, d)
    return sorted(best.values(), key=lambda x: x[0], reverse=True)


def _local(f_summary, p):
    """A run's file, found next to its summary even if the folder was moved or copied."""
    if not p:
        return None
    q = f_summary.parent / Path(str(p).replace("\\", "/")).name
    return q if q.exists() else (Path(p) if Path(p).exists() else None)


def page_library():
    page_header("Research Library", "Published research",
                "The latest analysis of each company, as delivered: rating, price target, the thesis in one line, and every file.")
    allruns = library_runs()
    runs = library_runs(ai_only=True)
    pub = {x[2]["ticker"] for x in runs}
    drafts = len([x for x in allruns if x[2]["ticker"] not in pub])
    if drafts and st.toggle(f"Include {drafts} draft{'s' if drafts > 1 else ''} without the written analysis (AI off)", value=False):
        runs = runs + [x for x in allruns if x[2]["ticker"] not in pub]
    if not runs:
        st.info("No published analyses yet. Run a company on the Research Platform with Claude connected and it appears here.")
        return
    c = st.columns(4)
    ratings = [d["summary"]["rating"] for _, _, d in runs]
    kpi(c[0], "Companies covered", str(len(runs)), "latest analysis of each")
    kpi(c[1], "Buy / Hold / Sell", f"{ratings.count('BUY')} / {ratings.count('HOLD')} / {ratings.count('SELL')}", "current ratings")
    checked = [((d.get("ai") or {}).get("fact_check") or {}) for _, _, d in runs]
    tot = sum(x.get("checked") or 0 for x in checked); ok = sum(x.get("supported") or 0 for x in checked)
    kpi(c[2], "Filing citations confirmed", f"{ok / tot:.0%}" if tot else "–", f"{ok} of {tot} by an independent model" if tot else "AI not run")
    kpi(c[3], "Deliverables per company", "5", "model · report · deck · sources · Power BI")
    st.write("")
    sort = st.radio("Order", ["Most recent", "Highest expected return", "Company name"], horizontal=True, label_visibility="collapsed",
                    key="lib_sort")
    if sort == "Highest expected return":
        runs = sorted(runs, key=lambda x: -(x[2]["summary"].get("total_return") or -9))
    elif sort == "Company name":
        runs = sorted(runs, key=lambda x: ((x[2].get("details") or {}).get("company") or {}).get("name") or x[2]["ticker"])
    cols = st.columns(3, gap="medium")
    for i, (mt, f, d) in enumerate(runs):
        s = d["summary"]
        det = d.get("details") or {}
        co = det.get("company") or {}
        files = d.get("files") or {}
        ai = d.get("ai") or {}
        rep = _local(f, files.get("report"))
        head = ai.get("headline") or (_report_headline(str(rep), rep.stat().st_mtime) if rep else None)
        date = Path(d.get("folder") or f.parent).name.rsplit("_", 1)[-1]
        try:
            _d = dt.date.fromisoformat(date)
            date = f"{_d:%b} {_d.day}, {_d.year}"  # (%-d is not supported on Windows)
        except Exception:
            pass
        rating = s.get("rating") or ""
        badge = {"BUY": "#1E6B45", "HOLD": "#8A6D2F", "SELL": "#A23B2A"}.get(rating, MUTED)
        fc = ai.get("fact_check") or {}
        meta = (f"{co.get('sector') or ''}" + (f" · {co.get('industry')}" if co.get("industry") else "")).strip(" ·")
        with cols[i % 3]:
            html(f'''<div class="sz-lib">
              <div class="top"><div><div class="nm">{co.get("name") or d["ticker"]}</div>
                <div class="tk">{d["ticker"]} · {meta}</div><div class="tk">Published {date}</div></div>
                <div class="bd" style="background:{badge}">{rating}</div></div>
              <div class="nums"><div><span>Price</span><b>{usd(s.get("price"))}</b></div>
                <div><span>12-month target</span><b>{usd(s.get("pt"))}</b></div>
                <div><span>Total return</span><b>{pct(s.get("total_return"))}</b></div></div>
              {f'<div class="hl">{head}</div>' if head else ''}
              <div class="ft">{(f"Confidence {s.get('confidence')} · " if s.get("confidence") else "")}{(f"{fc.get('supported')} of {fc.get('checked')} filing citations confirmed · " if fc.get("checked") else "")}{s.get("n_peers") or 0} peers · WACC {s.get("wacc", 0):.1%}</div>
            </div>''')
            b1, b2 = st.columns(2)
            with b1.popover("Download files", width="stretch"):
                for k_, lab, ic in FILE_LABELS:
                    q = _local(f, files.get(k_))
                    if q and q.suffix.lower() in (".xlsx", ".docx", ".pptx", ".png"):
                        st.download_button(f"{ic}  {lab}", q.read_bytes(), file_name=q.name, width="stretch", key=f"lib_{d['ticker']}_{k_}")

            def _open(d=d):
                st.session_state.result = d
                st.session_state.stage = "done"
            if b2.button("Open analysis", key=f"lib_open_{d['ticker']}", width="stretch", on_click=_open):
                st.switch_page(page_research_ref)
            st.write("")
    st.caption("Ratings are as of each analysis date and are not updated automatically. For educational purposes, not investment advice.")

# --------------------------------------------------------------------- Home
def page_home():
    html(f'''<div class="sz-hero home"><div class="row">
      {f'<img class="mono" src="data:image/png;base64,{MONO}"/>' if MONO else ''}
      <div><p class="eyebrow">{FIRM}</p>
      <h1>Equity research,<br/>engineered to be trusted.</h1>
      <p class="sub">Enter a ticker. About six minutes later you have a complete initiation of coverage: a formula-linked valuation
      model, a research report, a pitch deck and a sources dossier. Every number is traced to an SEC filing, every cited sentence is
      checked by a second AI, and every valuation is graded for how far it can be trusted.</p></div></div>
      <div class="cred"><span><b>Kacper Szyller</b></span><span>B.S. Mechanical Engineering ’27</span><span>B.A. Economics ’28</span>
      <span>University of Notre Dame</span></div></div>''')
    c1, c2, c3, c4 = st.columns([1.2, 1.2, 1.2, 1.4])
    c1.page_link(page_research_ref, label="Start an analysis  →", width="stretch")
    c2.page_link(page_library_ref, label="Browse the research", width="stretch")
    c3.page_link(page_method_ref, label="Read the methodology", width="stretch")

    _, bt_rows = latest_backtest()
    bt_kv = {r[0]: r[1] for r in bt_rows if r and r[1] is not None}
    n_bt = str(bt_kv.get("Valuations scored", "")).split(" ")[0] or "–"
    n_bt = f"{int(n_bt):,}" if n_bt.isdigit() else n_bt
    html(f'''<div class="sz-stats">
      <div><b>≈ 6 min</b><span>from ticker to a complete research package</span></div>
      <div><b>5</b><span>deliverables: model, report, deck, sources dossier, Power BI</span></div>
      <div><b>2</b><span>independent AI models: one writes, one from a different company checks every cited sentence</span></div>
      <div><b>{n_bt}</b><span>historical valuations backtested on data available at the time</span></div></div>''')

    section("Our principles")
    html('''<div class="sz-grid3">
      <div class="sz-pillar"><div class="num">I</div><h3>Rigor</h3><p>Financial statements come straight from SEC XBRL filings and are
      cross-checked against an independent data source. Every model is formula-linked and passes automated integrity tests before a
      single figure is reported.</p></div>
      <div class="sz-pillar"><div class="num">II</div><h3>Transparency</h3><p>Every number carries its source and date, and every written
      claim cites the filing it came from. The AI writes the research but can never change an input, a weight, a rating or a price
      target: the numbers belong to the model.</p></div>
      <div class="sz-pillar"><div class="num">III</div><h3>Candor</h3><p>Each valuation is graded High, Medium or Low confidence by
      automatic reasonableness checks, so the platform says when its own answer is shaky. Every rating is logged and scored against the
      stock's actual return, and the record is published in full.</p></div></div>''')

    section("The process")
    steps = [("Source", "SEC 10-K and 10-Q financials, market data, the 10-year Treasury yield (FRED) and Damodaran's implied equity risk premium."),
             ("Model", "Two DCF methods with a ten-year fade, growth- and margin-adjusted trading comparables, bear/base/bull scenarios and sensitivities."),
             ("Research", "Claude reads the latest 10-K and earnings release, selects true comparables and writes the initiation report and slides."),
             ("Verify", "Figures are matched to the model, the data is cross-checked against an independent source, a second AI checks every cited sentence, and the valuation is graded for confidence."),
             ("Deliver", "A formula-linked Excel model, Word report, PowerPoint pitch, sources dossier and Power BI dataset.")]
    html('<div class="sz-steps">' + "".join(f'<div class="st"><div class="n">{i}</div><h4>{t}</h4><p>{d}</p></div>'
                                             for i, (t, d) in enumerate(steps, 1)) + '</div>')

    section("What you receive")
    items = [("Valuation model", "Excel", "DCF (perpetuity and exit), comparables, scenarios, sensitivity tables, reverse DCF and integrity checks, all live formulas."),
             ("Initiation report", "Word", "Investment theses, business and industry analysis, forecasts, valuation, what the price implies, risks and ESG, fully cited."),
             ("Pitch deck", "PowerPoint", "A 24-slide investment-club pitch with charts from the model, including what today's price implies and the confidence grade."),
             ("Sources dossier", "Word", "Every source, every assumption and the results of the number audit and fact check."),
             ("Dashboard data", "Power BI", "A ready-to-refresh dataset and dashboard for every analysis you run.")]
    html('<div class="sz-deliv">' + "".join(f'<div><span class="fmt">{f}</span><h4>{t}</h4><p>{d}</p></div>' for t, f, d in items) + '</div>')

    html('''<div class="sz-quote"><p>“A price target is only as good as the inputs you can defend.”</p><span>Kacper Szyller</span></div>''')


# --------------------------------------------------------------------- About
def page_about():
    page_header("About", "Kacper Szyller", "Founder · B.S. Mechanical Engineering ’27 · B.A. Economics ’28 · University of Notre Dame")
    pr = profile()
    photo = _b64("kacper.png")
    left, right = st.columns([1, 2.1], gap="large")
    with left:
        if photo:
            html(f'<div class="sz-portrait"><img src="data:image/png;base64,{photo}"/></div>')
        links = []
        if pr.get("email"):
            links.append(f'<a href="mailto:{pr["email"]}">{pr["email"]}</a>')
        if pr.get("nd_email"):
            links.append(f'<a href="mailto:{pr["nd_email"]}">{pr["nd_email"]}</a>')
        if pr.get("linkedin"):
            links.append(f'<a href="{pr["linkedin"]}" target="_blank">LinkedIn ↗</a>')
        html('<div class="sz-contact"><p class="h">Contact</p>' + "".join(f"<p>{l}</p>" for l in links) + '</div>')
    with right:
        html('''<div class="sz-story">
        <p class="lead">An engineer by training, an investor by temperament.</p>
        <p>I study Mechanical Engineering and Economics at the University of Notre Dame. Engineering taught me a habit I now bring to
        markets: an answer is only as good as the assumptions underneath it, and every assumption should be traceable, tested and stated
        plainly. A valuation is a structure, and like any structure it fails at its weakest input.</p>
        <p>Szyller Research Group puts that habit into software. I built it with AI to do the full job of an equity research analyst
        (reading the filings, building the model, writing the report) and then to check its own work: every figure against its source,
        every cited sentence by a second model, every valuation for reasonableness. It began as my project for Notre Dame's
        <i>Generative AI in the Wild</i> course and grew into a research platform held to a professional standard.</p>
        <p>What I am proudest of is not that it produces a price target in six minutes. It is that it tells you when not to trust one.</p></div>''')
        html('''<div class="sz-facts">
          <div><span>Education</span><b>University of Notre Dame</b><i>B.S. Mechanical Engineering (2027) · B.A. Economics (2028)</i></div>
          <div><span>Focus</span><b>Equity research and valuation</b><i>Fundamental analysis, financial modeling, applied AI</i></div>
          <div><span>Built with</span><b>Python · Excel · Claude · Power BI</b><i>SEC EDGAR, FRED, Yahoo Finance and Damodaran data</i></div></div>''')


# --------------------------------------------------------------------- Track record
def latest_backtest():
    files = sorted(cfg.OUTPUTS.glob("Szyller_Backtest_*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True) if cfg.OUTPUTS.exists() else []
    for f in files:
        try:
            from openpyxl import load_workbook
            ws = load_workbook(f, data_only=True, read_only=True)["Summary"]
            rows = [r for r in ws.iter_rows(min_row=5, max_row=40, min_col=2, max_col=7, values_only=True) if r[0]]
            return f, rows
        except Exception:
            continue
    return None, []


def backtest_detail(f):
    try:
        from openpyxl import load_workbook
        ws = load_workbook(f, data_only=True, read_only=True)["Detail"]
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        hdr = [h for h in rows[0]]
        df = pd.DataFrame([r for r in rows[1:] if any(v is not None for v in r)], columns=hdr)
        return df.loc[:, [c for c in df.columns if c]]
    except Exception:
        return None


def backtest_charts(f):
    """Two pictures of the backtest: excess return by rating, and by fifth of predicted return (within each date)."""
    df = backtest_detail(f)
    need = {"As of", "Rating then", "Predicted total return", "Actual vs S&P 500"}
    if df is None or not need <= set(df.columns):
        return
    df = df.dropna(subset=["Predicted total return", "Actual vs S&P 500"])
    if len(df) < 20:
        return
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Average 12-month return vs the S&P 500, by rating**")
        g = (df.groupby("Rating then")["Actual vs S&P 500"].agg(["mean", "count"]).reindex(["BUY", "HOLD", "SELL"]).dropna().reset_index())
        g["label"] = g.apply(lambda r: f"{r['mean']:+.1%} (n={int(r['count'])})", axis=1)
        base = alt.Chart(g).encode(x=alt.X("Rating then:N", sort=["BUY", "HOLD", "SELL"], title=None, axis=alt.Axis(labelAngle=0)),
                                   y=alt.Y("mean:Q", title="Excess return", axis=alt.Axis(format="+.0%")))
        # a Buy should beat the market and a Sell should lag it: gold = the rating did its job on average, grey = it did not
        bars = base.mark_bar(size=56).encode(color=alt.condition(
            "(datum['Rating then'] == 'BUY' && datum.mean > 0) || (datum['Rating then'] == 'SELL' && datum.mean < 0) || "
            "(datum['Rating then'] == 'HOLD' && abs(datum.mean) <= 0.03)", alt.value(GOLD), alt.value("#9AA39D")))
        txt = (base.transform_filter("datum.mean >= 0").mark_text(dy=-10, fontSize=13, color=INK).encode(text="label:N")
               + base.transform_filter("datum.mean < 0").mark_text(dy=12, fontSize=13, color=INK).encode(text="label:N"))
        st.altair_chart((bars + txt).properties(height=280), width="stretch")
        st.caption("Gold: the rating did its job on average (Buy beat the S&P 500, Sell lagged it, Hold within 3 points of it).")
    with c2:
        st.markdown("**Ranked by the model's predicted return: lowest fifth to highest fifth**")
        df = df.copy()
        df["q"] = df.groupby("As of")["Predicted total return"].transform(
            lambda s: pd.qcut(s.rank(method="first"), 5, labels=False) if len(s) >= 10 else None)
        q = df.dropna(subset=["q"]).groupby("q")["Actual vs S&P 500"].agg(["mean", "count"]).reset_index()
        if len(q) == 5:
            q["Fifth"] = ["1 (lowest)", "2", "3", "4", "5 (highest)"]
            base = alt.Chart(q).encode(x=alt.X("Fifth:N", sort=list(q["Fifth"]), title="Predicted return", axis=alt.Axis(labelAngle=0)),
                                       y=alt.Y("mean:Q", title="Excess return", axis=alt.Axis(format="+.0%")))
            bars = base.mark_bar(size=48).encode(color=alt.condition("datum.mean >= 0", alt.value(GOLD), alt.value("#A23B2A")))
            txt = (base.transform_filter("datum.mean >= 0").mark_text(dy=-10, fontSize=13, color=INK).encode(text=alt.Text("mean:Q", format="+.1%"))
                   + base.transform_filter("datum.mean < 0").mark_text(dy=12, fontSize=13, color=INK).encode(text=alt.Text("mean:Q", format="+.1%")))
            st.altair_chart((bars + txt).properties(height=280), width="stretch")
    if "Confidence" in df.columns and "Actual total return" in df.columns and df["Confidence"].notna().sum() >= 30:
        st.markdown("**Does the confidence grade work?** Typical error of the 12-month forecast, by the grade the app gave at the time")
        rows_ = []
        for g_ in ("High", "Medium", "Low"):
            x = df[df["Confidence"] == g_]
            if len(x):
                e = (x["Predicted total return"] - x["Actual total return"]).abs()
                rows_.append({"Confidence": g_, "Valuations": len(x), "Share": len(x) / len(df),
                              "Typical error (median)": e.median(),
                              "Average bias": (x["Predicted total return"] - x["Actual total return"]).median()})
        cg = pd.DataFrame(rows_)
        st.dataframe(cg.pipe(Sty).format({"Share": "{:.0%}", "Typical error (median)": "{:.0%}", "Average bias": "{:+.0%}"}),
                     hide_index=True, width="stretch")
        st.caption("A High-confidence valuation has missed the actual 12-month return by far less than a Low-confidence one: "
                   "the grade tells you when to trust the number and when to dig deeper.")
    per = []
    for d, g in df.groupby("As of"):
        if len(g) >= 8:
            per.append({"As of": str(d)[:10], "ic": g["Predicted total return"].rank().corr(g["Actual vs S&P 500"].rank()), "n": len(g)})
    if len(per) >= 3:
        st.markdown("**Rank correlation at each valuation date** (predicted vs actual 12-month return relative to the S&P 500)")
        pc = pd.DataFrame(per)
        base = alt.Chart(pc).encode(x=alt.X("As of:N", title=None, axis=alt.Axis(labelAngle=0)),
                                    y=alt.Y("ic:Q", title="Rank correlation", scale=alt.Scale(domain=[-0.6, 0.6])))
        bars = base.mark_bar(size=40).encode(color=alt.condition("datum.ic >= 0", alt.value(NAVY), alt.value("#A23B2A")),
                                             tooltip=[alt.Tooltip("As of:N"), alt.Tooltip("ic:Q", format="+.2f", title="Rank correlation"),
                                                      alt.Tooltip("n:Q", title="Companies")])
        txt = (base.transform_filter("datum.ic >= 0").mark_text(dy=-9, fontSize=12, color=INK).encode(text=alt.Text("ic:Q", format="+.2f"))
               + base.transform_filter("datum.ic < 0").mark_text(dy=11, fontSize=12, color=INK).encode(text=alt.Text("ic:Q", format="+.2f")))
        st.altair_chart((bars + txt).properties(height=260), width="stretch")
        st.caption("A valuation discipline is a value strategy: it tends to pay when markets reward cheap, cash-generative companies "
                   "and to lag when a few richly valued growth stocks lead. Read the dates together, not one at a time.")


def page_track():
    page_header("Track Record", "Accountability, measured",
                "Two independent tests of whether the ratings are right: a point-in-time backtest, and a live record of every call made.")
    section("Live track record")
    track_record_view("page")
    section("Backtest")
    f, rows = latest_backtest()
    if not rows:
        st.caption("Run Szyller_Backtest.bat to produce a backtest; its summary appears here.")
        return
    kv = {r[0]: r[1] for r in rows if r[1] is not None and not str(r[0]).startswith(("Method", "Which", "How", "Ranking"))}
    meth = [r for r in rows if str(r[0]).startswith(("12-month target", "DCF:", "Relative valuation"))]
    det = backtest_detail(f)
    calib = None
    if det is not None and {"Predicted total return", "Actual total return"} <= set(det.columns):
        dd = det.dropna(subset=["Predicted total return", "Actual total return"])
        if len(dd) >= 20:
            calib = (dd["Predicted total return"].median(), dd["Actual total return"].median())
    c = st.columns(5)
    kpi(c[0], "Valuations scored", str(kv.get("Valuations scored", "–")).split(" (")[0].replace(" of ", " / "),
        str(kv.get("Valuations scored", "")).partition("(")[2].rstrip(")"))
    kpi(c[1], "Predicted vs actual", f"{calib[0]:+.1%}" if calib else "–",
        f"median predicted 12-month return; actual {calib[1]:+.1%}" if calib else "median 12-month return")
    kpi(c[2], "Buy ratings vs S&P 500", pct(kv.get("Average excess return of BUY ratings")), "average over the next 12 months")
    kpi(c[3], "Sell ratings vs S&P 500", pct(kv.get("Average excess return of SELL ratings")), "average over the next 12 months")
    top = next((m for m in meth if str(m[0]).startswith("12-month")), None)
    kpi(c[4], "Rank correlation", f"{top[2]:+.2f}" if top and isinstance(top[2], (int, float)) else "–", "predicted vs actual (+1 = perfect)")
    if meth:
        st.dataframe(pd.DataFrame([{"Method": m[0], "Valuations": m[1], "Rank correlation": m[2], "Top third minus bottom third": m[3],
                                    "Direction right": m[4], "Median bias": m[5]} for m in meth]).pipe(Sty).format(
            {"Rank correlation": "{:+.2f}", "Top third minus bottom third": "{:+.1%}", "Direction right": "{:.0%}", "Median bias": "{:+.1%}"}, na_rep="–"),
            hide_index=True, width="stretch")
    backtest_charts(f)
    st.caption(f"Each company valued as of past dates using only the filings and prices public then, and compared with its actual total "
               f"return over the following 12 months relative to the S&P 500. Source: {f.name}. Valuation signals are noisy over one year; "
               "the record is reported in full, not selectively.")


# --------------------------------------------------------------------- Methodology
def page_method():
    page_header("Methodology", "How the research is built",
                "Every step is deterministic and documented, except the written analysis, which is constrained and independently checked.")
    blocks = [
        ("Data", ["Financial statements from SEC XBRL company facts (10-K and 10-Q; 20-F/40-F for foreign companies reporting in U.S. GAAP), with automatic checks for missing tags, mis-scaled units and share counts, and the predecessor's history when a company has reorganized under a new holding company.",
                  "Market data from Financial Modeling Prep and Yahoo Finance; the 10-year Treasury yield from FRED; the implied equity risk premium from A. Damodaran (NYU Stern).",
                  "Analyst consensus estimates for the first two forecast years when available; every source is listed with its date and link."]),
        ("Valuation", ["Discounted cash flow with five forecast years plus a five-year fade to terminal growth; terminal value by both the perpetuity method (value-driver formula, NOPAT × (1 – g / RONIC)) and the exit-multiple method.",
                       "Cost of capital from CAPM with a bottom-up beta (median peer beta, relevered at the company's capital structure, adjusted toward 1.0 as Bloomberg does, with a 0.6 floor) and the market-implied equity risk premium; when Treasury yields are held far below normal (as in 2020-22) a normalized 3.5% risk-free rate is used, as valuation practitioners do.",
                       "Forecast margins average the last three years with the latest weighted most, leaving out a year distorted by a one-off charge; without analyst consensus, revenue growth starts from the multi-year trend blended with long-run nominal growth, because growth mean-reverts.",
                       "Trading comparables chosen from SEC registrants and reviewed by AI, with peer multiples adjusted for growth and margin differences and blended with the company's own history when stable.",
                       "A weighted fair value rolled forward at the cost of equity to a 12-month price target; Buy at 15% or more total return, Sell at –10% or less."]),
        ("AI research and safeguards", ["Claude reads the company's latest 10-K and earnings release and writes the narrative sections; it sees only the model's numbers and the filing text.",
                                         "A number audit matches every figure in the text to the model or the filings at the precision written; untraceable figures are corrected or flagged.",
                                         "An independent model from a different company checks every sentence that cites a filing; unsupported sentences are corrected once, then flagged if still unconfirmed.",
                                         "The AI cannot change any valuation input, weight, rating or price target."]),
        ("Evaluation", ["A point-in-time backtest values 120+ large U.S. companies at nine dates from December 2021 to December 2025 with only the filings and prices public at the time (prices restored to as-quoted levels before later stock splits; no analyst estimates, to avoid hindsight).",
                        "Every valuation carries a High, Medium or Low confidence grade from automatic reasonableness checks, including a cross-check of the share count and revenue against an independent source; in the backtest, High-confidence forecasts were far more accurate than Low-confidence ones (see Track Record).",
                  "A live track record logs every rating when issued and scores it against actual returns at 3, 6 and 12 months."]),
        ("Limitations", ["Free data plans limit estimates and history. Banks, insurers and REITs need different methods, and foreign companies reporting under IFRS or companies yet to file a first annual report cannot be modeled from SEC data; the app says so instead of guessing.",
                         "The backtest finds the 12-month targets unbiased on average, but not a reliable short-term stock-picking signal: ranking skill swung with the market regime (strong in 2022, when cheap stocks won; negative in 2023, when a few expensive growth stocks led). Valuation is a long-horizon discipline, and the record is shown in full.",
                         "This platform produces research for educational purposes. It is not investment advice."]),
    ]
    for t, pts in blocks:
        section(t)
        html('<div class="sz-mlist">' + "".join(f"<p>{p}</p>" for p in pts) + '</div>')



def page_research():
    page_header("Research Platform", "Equity research, end to end",
                "Enter any U.S.-listed company. The platform reads its SEC filings, builds a formula-linked valuation, writes the research "
                "and checks every figure and sentence before anything reaches you.")
    K, key_err = keys()
    with st.sidebar:
        st.markdown("### Analysis settings")
        author = profile().get("name") or "Kacper Szyller"
        credentials = profile().get("credentials") or "B.S. Mechanical Engineering (2027), B.A. Economics (2028), University of Notre Dame"
        purpose = st.selectbox("Purpose", ["Personal research", "Class project", "Investment club stock pitch", "Interview stock pitch",
                                           "Portfolio review", "Other"])
        if purpose == "Other":
            purpose = st.text_input("Describe the purpose", "Personal research")
        holds = st.checkbox("I hold a position in this stock (for the disclosure)", value=False)
        with st.expander("Advanced"):
            max_peers = st.slider("Maximum number of peers", 3, 12, 8)
            extra = st.text_input("Peers to include first (tickers, comma-separated)", "")
            use_ai = st.toggle("Claude writes the research (thesis, risks, industry) and reviews peers", value=bool((K.get("ANTHROPIC_API_KEY") or K.get("PORTKEY_API_KEY"))),
                               disabled=not (K.get("ANTHROPIC_API_KEY") or K.get("PORTKEY_API_KEY")), help="Needs ANTHROPIC_API_KEY or PORTKEY_API_KEY in Szyller_API_Keys.env. Adds about 1-3 minutes.")
            ai_model = st.selectbox("Claude model", ["claude-sonnet-5-5", "claude-haiku-5-5", "claude-opus-5-5"], index=0,
                                    format_func=lambda x: {"claude-sonnet-5-5": "Sonnet 5.5 · best value (about $0.50–1 per report)",
                                                           "claude-haiku-5-5": "Haiku 5.5 · cheapest, for testing",
                                                           "claude-opus-5-5": "Opus 5.5 · highest cost (ask Prof. Behrens first)"}[x],
                                    disabled=not (K.get("ANTHROPIC_API_KEY") or K.get("PORTKEY_API_KEY")),
                                    help="Runs through Notre Dame's Portkey gateway when PORTKEY_API_KEY is set. The class shares a weekly budget.")
            deck_style = st.radio("Pitch deck style", ["Szyller Research Group (green & gold)", "WBI (navy & blue)"], index=0,
                                  help="Same layout and fonts; only the color scheme changes.")
        runs = past_runs()
        if runs:
            st.divider()
            st.markdown("### Earlier analyses")
            labels = [f"{d['ticker']} · {Path(d['folder']).name.split('_')[-1]} · {d.get('summary', {}).get('rating', '')}" for _, d in runs]

            def _open_past():
                pick = st.session_state.past_pick
                if pick != "—":
                    st.session_state.result = runs[labels.index(pick)][1]
                    st.session_state.stage = "done"
            st.selectbox("Open an earlier analysis", ["—"] + labels, key="past_pick", on_change=_open_past)
        st.divider()
        st.markdown("### Connections")
        st.markdown(("✓" if K.get("FMP_API_KEY") else "✗") + " Financial Modeling Prep key")
        st.markdown(("✓" if K.get("FRED_API_KEY") else "✗") + " FRED key")
        st.markdown(("✓" if K.get("SEC_USER_AGENT") else "✗") + " SEC contact (user agent)")
        st.markdown(("✓ Claude connected: AI research on" if (K.get("ANTHROPIC_API_KEY") or K.get("PORTKEY_API_KEY"))
                     else "○ Claude key not added: written sections show placeholders"))

    if key_err:
        st.error(f"Setup problem: {key_err}. Put Szyller_API_Keys.env in the main Szyller Equity Research folder.")
        st.stop()

    if "stage" not in st.session_state:
        st.session_state.stage = "input"


    # ------------------------------------------------------------------ input with validation
    def start_run(ticker, title):
        st.session_state.pending = {"ticker": ticker, "title": title}
        st.session_state.stage = "running"
        st.session_state.pop("candidates", None)


    with st.form("ask", clear_on_submit=False):
        c1, c2 = st.columns([5, 1.3])
        query = c1.text_input("Company name or ticker", placeholder="e.g. CAT, Caterpillar, Apple, MSFT", label_visibility="collapsed",
                              key="query")
        go = c2.form_submit_button("Analyze  →", type="primary", width="stretch")

    if go:
        st.session_state.pop("result", None)
        if not query.strip():
            st.session_state.stage = "input"
            st.warning("Please type a company name or ticker first.")
        else:
            try:
                tick = sec_tickers(K.get("SEC_USER_AGENT", ""))
            except Exception as e:
                st.error(f"Couldn't reach the SEC company list ({e}). Check your internet connection and try again.")
                st.stop()
            res = L.search(tick, query)
            good = [r for r in res if r["score"] >= 60]
            if L.is_exact(res):
                start_run(res[0]["ticker"], res[0]["title"])
            elif good:
                st.session_state.candidates = good
                st.session_state.stage = "choose"
            else:
                st.session_state.stage = "input"
                sugg = ", ".join(f"{r['title'].title()} ({r['ticker']})" for r in res[:3])
                st.error(f"**“{query.strip()}” doesn't match any company listed with the SEC.** Please enter a real U.S.-listed "
                         f"company name or ticker, for example **CAT** or **Caterpillar**." + (f"  \nDid you mean: {sugg}?" if sugg else ""))


    if st.session_state.stage == "choose":
        cands = st.session_state.candidates
        with st.container(border=True):
            st.markdown("**Which company did you mean?** Pick one, then confirm.")
            opts = [f"{c['title'].title()}  ({c['ticker']})" for c in cands]
            choice = st.radio("Matches", opts, label_visibility="collapsed")
            b1, b2 = st.columns([1, 5])
            if b1.button("Confirm", type="primary"):
                c = cands[opts.index(choice)]
                start_run(c["ticker"], c["title"])
                st.rerun()
            if b2.button("None of these, let me retype"):
                st.session_state.stage = "input"
                st.rerun()

    # ------------------------------------------------------------------ run
    if st.session_state.stage == "running":
        import szyller_pipeline as PL
        pend = st.session_state.pending
        extra_peers = [x.strip().upper() for x in extra.split(",") if x.strip()]
        settings = {"author": author, "credentials": credentials, "purpose": purpose, "audience": purpose,
                    "deck_style": "wbi" if deck_style.startswith("WBI") else "firm",
                    "max_peers": max_peers, "extra_peers": extra_peers, "ai": use_ai, "ai_model": ai_model, "holds_position": holds}
        with st.status(f"Analyzing {pend['title'].title()} ({pend['ticker']})… this takes about 1–3 minutes", expanded=True) as box:
            bar = st.progress(0)
            line = st.empty()

            def progress(p, text):
                bar.progress(min(int(p), 100))
                line.markdown(f"**{int(p)}%** · {text}")
            try:
                result = PL.run(pend["ticker"], settings=settings, progress=progress)
            except Exception as e:
                result = {"status": "error", "message": str(e), "ticker": pend["ticker"]}
            if result.get("status") == "done":
                box.update(label=f"Done: {pend['title'].title()} ({pend['ticker']})", state="complete", expanded=False)
            else:
                box.update(label="The analysis stopped", state="error", expanded=False)
        st.session_state.result = result
        st.session_state.stage = "done"

    # ------------------------------------------------------------------ results
    if st.session_state.stage == "done" and st.session_state.get("result"):
        r = st.session_state.result
        if r.get("status") == "unsupported":
            st.warning(f"**{r.get('ticker')} can't be valued with this model.** {r.get('message', '')}  \n"
                       "Banks, insurers and REITs are valued on book value, dividends or FFO rather than enterprise-value cash flows. "
                       "Please enter a different (non-financial) company above.")
            st.stop()
        if r.get("status") != "done":
            msg = r.get("message", "") or ""
            net = any(k in msg for k in ("Connection", "connection", "timed out", "Max retries", "HTTP", "SSL", "proxy"))
            st.error(f"**{r.get('ticker', 'This company')} could not be analyzed.** {msg}" + (
                "  \nCheck your internet connection and try again; the full log is in the run folder." if net else ""))
            if r.get("folder"):
                st.caption(f"Run folder: {r['folder']}")
            st.stop()

        s, d = r.get("summary", {}), r.get("details", {})
        comp = d.get("company", {})
        rating = s.get("rating", "")
        head_l, head_r = st.columns([4, 1.2])
        head_l.markdown(f'<div class="sz-company">{comp.get("name", r["ticker"])} ({r["ticker"]})</div>'
                        f'<div class="sz-meta">{comp.get("exchange", "")} · {comp.get("sector", "") or ""} · {s.get("company_type", "")} · '
                        f'valuation date {comp.get("valuation_date", "")}</div>', unsafe_allow_html=True)
        q = r.get("quality") or {}
        conf = q.get("grade") or s.get("confidence")
        conf_html = (f'<div class="sz-conf sz-conf-{conf.lower()}">Confidence: {conf}</div>' if conf else "")
        head_r.markdown(f'<div style="text-align:right;margin-top:6px"><span class="sz-pill" style="background:'
                        f'{RATING_COLORS.get(rating, NAVY)}">{rating}</span>{conf_html}</div>', unsafe_allow_html=True)
        if q.get("checks"):
            lab = {"pass": "✓", "warn": "!", "fail": "✗"}
            with st.expander(f"Confidence {conf}: {q['passed']} of {q['total']} reasonableness checks passed"
                             + ("" if conf == "High" else " (see why)"), expanded=conf == "Low"):
                for c in sorted(q["checks"], key=lambda c: {"fail": 0, "warn": 1, "pass": 2}[c["status"]]):
                    st.markdown(f'<div class="sz-chk sz-chk-{c["status"]}"><b>{lab[c["status"]]} {c["name"]}</b>'
                                f'<span> · {"data cross-check" if c["kind"] == "data" else "valuation"}</span><br/>{c["detail"]}</div>',
                                unsafe_allow_html=True)
                st.caption("High: every check passed. Medium: one or two valuation warnings. Low: a data mismatch with an "
                           "independent source, three or more warnings, or methods more than 2.5x apart. Treat a Low-confidence "
                           "rating as a starting point for your own review, not a conclusion.")
        st.write("")
        k = st.columns(4)
        kpi(k[0], "Share price", usd(s.get("price")), "latest close")
        kpi(k[1], "12-month price target", usd(s.get("pt")), f"{pct((s.get('pt') or 0) / s['price'] - 1 if s.get('price') else None)} price upside")
        kpi(k[2], "Expected total return", pct(s.get("total_return")), "price change + dividends")
        kpi(k[3], "WACC", f"{s.get('wacc', 0):.2%}" if s.get("wacc") else "–", f"{s.get('n_peers', 0)} peers · {s.get('basis', '')} multiples")
        rv = dict((r.get("details") or {}).get("reverse") or {})
        if rv.get("base_exit") is None and (r.get("files") or {}).get("model"):  # runs saved before these were stored
            rv.update(_model_base_case((r.get("files") or {}).get("model")))
        imp_lead, imp_verdict = F.price_implies(rv.get("price") or s.get("price"), rv.get("implied_g"), rv.get("implied_exit"),
                                                rv.get("base_g"), rv.get("base_exit"))
        if imp_lead:
            html(f'<div class="sz-implied"><div class="sz-implied-k">What the price implies</div>'
                 f'<div class="sz-implied-t">{imp_lead}' + (f' <b>{imp_verdict}</b>' if imp_verdict else '') + '</div></div>')
        st.write("")
        files = r.get("files", {})
        short = {"model": "Excel model", "report": "Report", "deck": "Pitch deck", "sources": "Sources"}
        quick = [(k_, short[k_], ic) for k_, lab, ic in FILE_LABELS[:4] if files.get(k_) and Path(files[k_]).exists()]
        if quick:
            st.markdown('<div class="sz-dlhead">Download your files</div>', unsafe_allow_html=True)
            qc = st.columns(len(quick))
            for c_, (k_, lab, ic) in zip(qc, quick):
                c_.download_button(f"{ic}  {lab}", Path(files[k_]).read_bytes(), file_name=Path(files[k_]).name,
                                   width="stretch", type="primary", key=f"top_dl_{k_}")
            st.caption("More downloads (Power BI, chart, everything as a .zip) and the output folder are in the Files tab. "
                       "Click any tab below to switch views.")
        tabs = st.tabs(["Valuation", "What-if", "Financials", "Comparables", "Sources & Quality", "Files"])

        # ---------------- Valuation
        with tabs[0]:
            k = st.columns(4)
            kpi(k[0], "DCF · perpetuity growth", usd(s.get("dcf_pgm")), "10-year fade, Gordon Growth terminal value")
            kpi(k[1], "DCF · exit multiple", usd(s.get("dcf_exit")), "EV/EBITDA terminal value")
            kpi(k[2], "Relative valuation", usd(s.get("comps")), "peer multiples, blended with own history when stable")
            chk = s.get("checks", "–")
            chk_note = chk.split(" (")[1].rstrip(")") if " (" in chk else ("all passed" if chk.startswith("ALL OK") or chk == "OK" else "see the Checks tab")
            kpi(k[3], "Model checks", chk.split(" (")[0], chk_note + (" · Checks tab" if "Checks" not in chk_note else ""))
            st.write("")
            k = st.columns(4)
            rev = d.get("reverse") or {}
            cpt = s.get("consensus_pt")
            kpi(k[0], "Analyst consensus target", usd(cpt), (f"{(s.get('consensus_rating') or '').replace('_', ' ').title()} · "
                f"{int(s['consensus_n'])} analysts" if s.get("consensus_n") else "Financial Modeling Prep / Yahoo Finance"))
            kpi(k[1], "Our target vs consensus", pct((s.get("pt") or 0) / cpt - 1 if cpt and s.get("pt") else None),
                "independent view; sell-side targets lean optimistic")
            kpi(k[2], "Reverse DCF: implied growth", f"{rev['implied_g']:.1%}" if isinstance(rev.get("implied_g"), (int, float)) else "–",
                "perpetual FCF growth the price assumes")
            kpi(k[3], "Reverse DCF: implied exit multiple", f"{rev['implied_exit']:.1f}x" if isinstance(rev.get("implied_exit"), (int, float)) else "–",
                "EV/EBITDA in year 5 the price assumes")
            if d.get("method_text"):
                st.caption(f"Weighting rationale: {d['method_text']}")
                ro = d.get("ronic") or {}
                if isinstance(ro.get("ronic"), (int, float)):
                    hist = ro.get("roic")
                    st.caption(("Return on invested capital (3-year median): " + (f"{hist:.1%}" if isinstance(hist, (int, float)) and hist < 5 else
                                "not measurable (book equity reduced by buybacks)" if isinstance(hist, (int, float)) else "not available") +
                                f" · return on new capital used in the terminal value: {ro['ronic']:.1%} · steady-state reinvestment = growth ÷ that return"))
            ff = [x for x in d.get("football", []) if x.get("low") is not None and x.get("high") is not None and (x["low"] or x["high"])]
            if ff:
                section("Valuation football field")
                st.altair_chart(football_chart(ff, s.get("price"), s.get("pt")), width="stretch")
            c1, c2 = st.columns([1.15, 1])
            with c1:
                section("How the price target is built")
                pt = pd.DataFrame(d.get("pt_build", []))
                if not pt.empty:
                    pt = pt.rename(columns={"method": "Method", "value": "Value / share", "weight": "Weight", "contribution": "Contribution"})
                    st.dataframe(pt.pipe(Sty).format({"Value / share": "${:,.2f}", "Weight": "{:.0%}", "Contribution": "${:,.2f}"}, na_rep="–"),
                                 hide_index=True, width="stretch")
            with c2:
                section("Scenarios")
                sc = d.get("scenarios", {})
                if sc:
                    df = pd.DataFrame([{"Case": k_, "Revenue CAGR": v.get("rev_cagr"), "Price target": v.get("pt"),
                                        "Total return": v.get("total_return")} for k_, v in sc.items()])
                    st.dataframe(df.pipe(Sty).format({"Revenue CAGR": "{:.1%}", "Price target": "${:,.0f}", "Total return": "{:+.1%}"}, na_rep="–"),
                                 hide_index=True, width="stretch")

        # ---------------- What-if
        with tabs[1]:
            model = (r.get("files") or {}).get("model")
            if not model or not Path(model).exists():
                st.info("The Excel model for this run is not on this computer.")
            else:
                st.markdown("Change the key assumptions and recalculate. The Excel model does all the maths on a copy "
                            "(`…_WhatIf_Model_….xlsx`); your original model is never changed.")
                try:
                    import szyller_whatif as WI
                    base = st.session_state.get(f"wi_base_{model}") or WI.current_assumptions(model)
                    st.session_state[f"wi_base_{model}"] = base
                except Exception as e:
                    base = None
                    st.error(f"Could not read the model: {e}")
                if base:
                    gr = [x for x in base["growth"] if isinstance(x, (int, float))]
                    gmv = [x for x in base["gm"] if isinstance(x, (int, float))]
                    g0 = round(100 * sum(gr) / len(gr), 1) if gr else 5.0
                    m0 = round(100 * sum(gmv) / len(gmv), 1) if gmv else 40.0
                    w0 = round(100 * (base["wacc"] or 0.09), 2)
                    t0 = round(100 * (base["terminal"] or 0.025), 2)
                    e0 = round(base["exit"] or 10.0, 1)
                    kp = f"wi_{abs(hash(model))}_"
                    if st.button("↺ Reset to the model's values", key=kp + "reset"):
                        for k_ in ("g", "m", "w", "t", "e"):
                            st.session_state.pop(kp + k_, None)
                        st.session_state.pop(f"wi_res_{model}", None)
                    st.caption("Each slider starts at the value the model uses today. Move it to the value you want to test.")
                    a, b = st.columns(2)
                    g_new = a.slider("Average revenue growth, FY1–FY5 (%)", float(min(-20.0, g0 - 10)), float(max(40.0, g0 + 10)), g0, 0.1,
                                     key=kp + "g", help="Every forecast year moves by the same amount, so the year-by-year shape is kept")
                    gs = 0.0 if g_new == g0 else g_new / 100 - sum(gr) / len(gr) if gr else (g_new - g0) / 100
                    if gr:
                        a.caption("Year by year: " + " · ".join(f"FY{i + 1} {100 * (x + gs):.1f}%" for i, x in enumerate(base["growth"])
                                                               if isinstance(x, (int, float))) + f"  (model: average {g0:.1f}%)")
                    m_new = a.slider("Average gross margin, FY1–FY5 (%)", 0.0, 100.0, m0, 0.1, key=kp + "m",
                                     help="Every forecast year moves by the same amount")
                    ms = 0.0 if m_new == m0 else m_new / 100 - sum(gmv) / len(gmv) if gmv else (m_new - m0) / 100
                    a.caption(f"Model: {m0:.1f}%")
                    w_new = a.slider("WACC (discount rate, %)", float(max(3.0, w0 - 4)), float(w0 + 4), w0, 0.05, key=kp + "w")
                    wa = 0.0 if w_new == w0 else w_new / 100 - (base["wacc"] or 0.09)
                    a.caption(f"Model: {w0:.2f}% (CAPM cost of equity and after-tax cost of debt)")
                    t_new = b.slider("Terminal growth rate (%)", 0.0, 5.0, t0, 0.05, key=kp + "t")
                    tg = (base["terminal"] or 0.025) if t_new == t0 else t_new / 100
                    b.caption(f"Model: {t0:.2f}% (risk-free rate, capped at 4%). Must stay below WACC")
                    em = b.slider("Exit EV/EBITDA multiple (x)", 3.0, 60.0, e0, 0.5, key=kp + "e")
                    b.caption(f"Model: {e0:.1f}x (peer median, blended with own history when stable)")
                    b.markdown(f"**Model today:** target **{usd(base['pt'])}** · {base['rating']}")
                    if tg >= w_new / 100:
                        st.warning("Terminal growth must be below WACC, otherwise the perpetuity formula breaks. Lower growth or raise WACC.")
                    if st.button("Recalculate with these assumptions", type="primary", disabled=tg >= w_new / 100):
                        with st.spinner("Recalculating the model in Excel…"):
                            try:
                                out, mw = WI.run_whatif(model, gs, ms, tg, em, wa)
                                st.session_state[f"wi_res_{model}"] = (str(out), mw)
                            except Exception as e:
                                st.error(f"What-if failed: {e}")
                    res = st.session_state.get(f"wi_res_{model}")
                    if res:
                        out, mw = res
                        rc = mw["rec"]
                        k = st.columns(4)
                        kpi(k[0], "What-if price target", usd(rc["pt"]), f"was {usd(base['pt'])}")
                        kpi(k[1], "What-if rating", rc["rating"], f"was {base['rating']}")
                        kpi(k[2], "Expected total return", pct(rc["total_return"]), "price change + dividends")
                        kpi(k[3], "Model checks", mw["checks"]["status"], "Checks tab of the what-if model")
                        ffw = [x for x in mw["football"] if isinstance(x.get("low"), (int, float)) and isinstance(x.get("high"), (int, float))]
                        if ffw:
                            st.altair_chart(football_chart(ffw, rc["price"], rc["pt"]), width="stretch")
                        if Path(out).exists():
                            st.download_button("Download the what-if model", Path(out).read_bytes(), file_name=Path(out).name)

        # ---------------- Financials
        with tabs[2]:
            rev, yrs = d.get("revenue") or [], d.get("years") or []
            if rev and yrs:
                section("Revenue: five years reported, five years forecast ($mm)")
                df = pd.DataFrame({"Year": yrs[:len(rev)], "Revenue": rev[:len(yrs)],
                                   "Type": ["Reported" if y.endswith("A") else "Forecast" for y in yrs[:len(rev)]]})
                ch = alt.Chart(df).mark_bar(cornerRadiusTopLeft=3, cornerRadiusTopRight=3).encode(
                    x=alt.X("Year:N", sort=list(df["Year"]), title=None, axis=alt.Axis(labelAngle=0)),
                    y=alt.Y("Revenue:Q", title=None, axis=alt.Axis(format="$,.0f")),
                    color=alt.Color("Type:N", scale=alt.Scale(domain=["Reported", "Forecast"], range=[NAVY, GOLD]),
                                    legend=alt.Legend(orient="top", title=None)),
                    tooltip=["Year", alt.Tooltip("Revenue:Q", format="$,.0f"), "Type"])
                st.altair_chart(ch.properties(height=280), width="stretch")
                em_ = d.get("ebitda_margin") or []
                if em_:
                    section("EBITDA margin")
                    dm = pd.DataFrame({"Year": yrs[:len(em_)], "EBITDA margin": em_[:len(yrs)],
                                       "Type": ["Reported" if y.endswith("A") else "Forecast" for y in yrs[:len(em_)]]})
                    lc = alt.Chart(dm).mark_line(point=alt.OverlayMarkDef(color=GOLD, size=60, filled=True), color=NAVY, strokeWidth=2.5).encode(
                        x=alt.X("Year:N", sort=list(dm["Year"]), title=None, axis=alt.Axis(labelAngle=0)),
                        y=alt.Y("EBITDA margin:Q", title=None, axis=alt.Axis(format=".0%")),
                        tooltip=["Year", alt.Tooltip("EBITDA margin:Q", format=".1%"), "Type"])
                    st.altair_chart(lc.properties(height=220), width="stretch")
            else:
                st.info("No financial series stored for this run.")

        # ---------------- Comparables
        with tabs[3]:
            peers = d.get("peers") or []
            if peers:
                basis = (d.get("comps_basis") or "LTM").lower()
                rows = []
                for p_ in peers:
                    f_ = lambda k: p_.get(f"{k}_{basis}") if isinstance(p_.get(f"{k}_{basis}"), (int, float)) else None
                    rows.append({"Company": p_.get("name"), "Ticker": p_.get("ticker"),
                                 "Market cap ($bn)": (p_.get("market_cap") or 0) / 1000 if p_.get("market_cap") else None,
                                 f"EV / EBITDA ({basis.upper()})": f_("ev_ebitda"), f"P / E ({basis.upper()})": f_("pe"),
                                 f"EV / revenue ({basis.upper()})": f_("ev_rev"),
                                 "Revenue growth": p_.get("growth") if isinstance(p_.get("growth"), (int, float)) else None,
                                 "EBITDA margin": p_.get("margin") if isinstance(p_.get("margin"), (int, float)) else None})
                dfp = pd.DataFrame(rows)
                fm = {c: "{:.1f}x" for c in dfp.columns if "/" in c}
                fm.update({"Market cap ($bn)": "${:,.1f}", "Revenue growth": "{:.1%}", "EBITDA margin": "{:.1%}"})
                st.dataframe(fmt_df(dfp, fm, "NM"), hide_index=True, width="stretch")
                sc_ = dfp.dropna(subset=["Revenue growth", f"EV / EBITDA ({basis.upper()})"])
                if len(sc_) >= 3:
                    section("Peers: growth vs EV/EBITDA")
                    base_ = alt.Chart(sc_).encode(x=alt.X("Revenue growth:Q", axis=alt.Axis(format=".0%"), scale=alt.Scale(zero=False)),
                                                  y=alt.Y(f"EV / EBITDA ({basis.upper()}):Q", scale=alt.Scale(zero=False)),
                                                  tooltip=["Company", "Ticker", alt.Tooltip("Revenue growth:Q", format=".1%"),
                                                           alt.Tooltip(f"EV / EBITDA ({basis.upper()}):Q", format=".1f")])
                    st.altair_chart((base_.mark_circle(size=150, color=NAVY, stroke=GOLD, strokeWidth=1.5)
                                     + base_.mark_text(dx=10, align="left", fontSize=13, color=INK, font="EB Garamond").encode(text="Ticker:N"))
                                    .properties(height=320), width="stretch")
                st.caption("NM = not meaningful (negative, missing or an outlier above 60x EBITDA / 80x earnings / 30x revenue).")
                adj = [x for x in (d.get("comps_adj") or []) if isinstance(x.get("median"), (int, float))]
                if adj:
                    section("Peer multiples adjusted for growth and margin")
                    st.dataframe(pd.DataFrame([{"Multiple": x["multiple"], "Peer median": x["median"], "Adjustment": x.get("adj") or 0,
                                                "Applied multiple": x.get("adjusted")} for x in adj]).pipe(Sty).format(
                        {"Peer median": "{:.1f}x", "Adjustment": "{:+.1f}x", "Applied multiple": "{:.1f}x"}, na_rep="–"),
                        hide_index=True, width="stretch")
                    st.caption("A company growing faster (or with higher margins) than its peers deserves a higher multiple. The adjustment is the "
                               "slope of the peers' multiple against growth (EBITDA margin for EV/revenue), scaled by how well that line fits (R²), "
                               "and the result stays inside the peer range.")
            else:
                st.info("No peers were used in this run.")

        # ---------------- Sources & quality
        with tabs[4]:
            flags = r.get("flags", [])
            n_err = sum(f["severity"] == "ERROR" for f in flags)
            n_warn = sum(f["severity"] == "WARN" for f in flags)
            section("Review before you use it")
            st.markdown(f"**{n_err} errors · {n_warn} warnings · {len(flags) - n_err - n_warn} notes.** Warnings are judgement calls "
                        "the model made for you (and why). Each one is also listed in the Data_Quality tab of the Excel model.")
            for f in sorted(flags, key=lambda f: {"ERROR": 0, "WARN": 1, "INFO": 2}.get(f["severity"], 3)):
                st.markdown(f'<div class="sz-flag sz-{f["severity"]}"><b>{f["severity"]}</b> · {f.get("item", "")}: '
                            f'{f["message"]}</div>', unsafe_allow_html=True)
            srcs = r.get("sources") or []
            if srcs:
                section("Sources (click to open)")
                st.dataframe(fmt_df(pd.DataFrame([{"#": x.get("id"), "Source": x.get("title"), "Value": x.get("value"),
                                            "Used for": x.get("used_for"), "Link": x.get("link")} for x in srcs])),
                             hide_index=True, width="stretch",
                             column_config={"Link": st.column_config.LinkColumn("Link", display_text="open ↗")})
            ai = r.get("ai")
            if ai:
                section("AI research step")
                u = ai.get("usage") or {}
                st.markdown(f"Written by **{ai.get('model')}** from this run's model numbers and the company's SEC filings "
                            f"({u.get('calls', 0)} calls, {u.get('input_tokens', 0):,} input / {u.get('output_tokens', 0):,} output tokens).")
                if ai.get("untraced"):
                    st.warning("Number audit: these figures in the written sections could not be traced to the model or the filings. "
                               "Check them before sending: " + ", ".join(ai["untraced"]))
                else:
                    st.success("Number audit passed: every figure in the written sections traces to the model or the SEC filings.")
                fc = ai.get("fact_check")
                if fc:
                    bad = (fc.get("partly") or []) + (fc.get("unsupported") or [])
                    msg_ = (f"Independent fact check ({fc.get('model')}): {fc.get('supported')} of {fc.get('checked')} sentences citing the "
                            f"10-K or earnings release confirmed" + (" after one correction round" if fc.get("revised") else "") + ".")
                    (st.warning if bad else st.success)(msg_)
                    if bad:
                        st.dataframe(pd.DataFrame([{"Verdict": b_["verdict"], "Sentence": b_["text"], "What the filing says": b_["note"],
                                                    "Section": b_["path"]} for b_ in bad]), hide_index=True, width="stretch")
                pr = ai.get("peers")
                if pr:
                    st.markdown("**Peer review.** Kept: " + "; ".join(f"{k['ticker']} ({k['reason']})" for k in pr.get("kept", [])))
                    if pr.get("dropped"):
                        st.markdown("Dropped: " + "; ".join(f"{d['ticker']} ({d['reason']})" for d in pr["dropped"]))
            if not (K.get("ANTHROPIC_API_KEY") or K.get("PORTKEY_API_KEY")):
                st.info("**Waiting on the Claude API key.** The numbers, tables, charts and sources are complete. The written parts "
                        "(investment thesis, business and industry overview, catalysts, risks, ESG, management, peer selection "
                        "reasons) show clearly marked placeholders until the AI research step is switched on.")

        # ---------------- Files
        with tabs[5]:
            files = r.get("files", {})
            cols = st.columns(3)
            i = 0
            for key, label, icon in FILE_LABELS:
                p = files.get(key)
                if p and Path(p).exists():
                    cols[i % 3].download_button(f"{icon}  {label}", Path(p).read_bytes(), file_name=Path(p).name,
                                                width="stretch", key=f"dl_{key}")
                    i += 1
            folder = Path(r.get("folder", ""))
            if folder.exists():
                buf = io.BytesIO()
                with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                    for p in folder.rglob("*"):
                        if p.is_file():
                            z.write(p, p.relative_to(folder.parent))
                z1, z2, z3 = st.columns(3)
                z1.download_button("Download everything (.zip)", buf.getvalue(), file_name=f"{folder.name}.zip",
                                   width="stretch", type="primary")
                if os.name == "nt":
                    if z2.button("Open the output folder", width="stretch"):
                        os.startfile(folder)
                    pbip = files.get("powerbi_project")
                    if pbip and Path(pbip).exists() and z3.button("Open the Power BI dashboard", width="stretch"):
                        os.startfile(pbip)
                st.caption(f"Saved in: {folder}")



if (ASSETS / "wordmark.png").exists():
    st.logo(str(ASSETS / "wordmark.png"), size="large", icon_image=str(ASSETS / "wordmark.png"))
page_home_ref = st.Page(page_home, title="Home", default=True)
page_about_ref = st.Page(page_about, title="About", url_path="about")
page_research_ref = st.Page(page_research, title="Research Platform", url_path="research")
page_library_ref = st.Page(page_library, title="Research Library", url_path="library")
page_track_ref = st.Page(page_track, title="Track Record", url_path="track-record")
page_method_ref = st.Page(page_method, title="Methodology", url_path="methodology")
st.navigation([page_home_ref, page_about_ref, page_research_ref, page_library_ref, page_track_ref, page_method_ref], position="top").run()

st.markdown(f'<div class="sz-foot">' + (f'<img src="data:image/png;base64,{MONO}"/>' if MONO else '') + f'Szyller Research Group · Research platform v{APP_VERSION} · Created by Kacper Szyller using AI (Claude, by Anthropic) · '
            'Data: SEC EDGAR, Financial Modeling Prep, Yahoo Finance, FRED, A. Damodaran (NYU Stern) · For educational purposes, '
            'not investment advice.</div>', unsafe_allow_html=True)
