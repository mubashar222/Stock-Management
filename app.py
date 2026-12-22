
import sqlite3
import os
from pathlib import Path
import inventory_core as inv
import hashlib
import html
import io
import secrets
from datetime import date, datetime, timedelta
import time
import json
from urllib.parse import quote
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import altair as alt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

DB = str(Path(__file__).resolve().with_name("stock_management.db"))

st.set_page_config(
    page_title="Stock Management",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------- Styling ----------
st.markdown("""
<style>
    /* Global */
    .stApp {
        background: #F6F8FB;
    }
    [data-testid="stHeader"] {
        background: rgba(246,248,251,0.92);
    }

    /* Sidebar */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #111827 0%, #172033 100%);
        border-right: 1px solid #263247;
    }
    [data-testid="stSidebar"] * {
        color: #F9FAFB !important;
    }
    [data-testid="stSidebar"] .stRadio label {
        border-radius: 8px;
        padding: 6px 8px;
    }

    /* Keep non-dashboard pages readable regardless of the browser theme. */
    [data-testid="stMain"] { color: #172033; }
    [data-testid="stMain"] [data-testid="stMarkdownContainer"],
    [data-testid="stMain"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stMain"] [data-testid="stMarkdownContainer"] strong,
    [data-testid="stMain"] label,
    [data-testid="stMain"] [data-testid="stText"],
    [data-testid="stMain"] [data-testid="stCaptionContainer"] {
        color: #172033;
    }
    [data-testid="stMain"] input,
    [data-testid="stMain"] textarea {
        background: #FFFFFF !important;
        color: #172033 !important;
        -webkit-text-fill-color: #172033 !important;
    }
    [data-testid="stMain"] [data-baseweb="select"] > div {
        background: #FFFFFF !important;
        color: #172033 !important;
    }
    [data-testid="stMain"] [data-baseweb="select"] * {
        color: #172033 !important;
    }

    /* Page */
    .main-title {
        font-size: 31px;
        font-weight: 800;
        letter-spacing: -0.5px;
        margin-bottom: 2px;
        color: #111827;
    }
    .sub-title {
        color: #667085;
        margin-bottom: 24px;
        font-size: 14px;
    }
    .section {
        font-size: 19px;
        font-weight: 750;
        color: #172033;
        margin: 25px 0 10px;
    }

    /* KPI cards */
    .kpi {
        background: #FFFFFF;
        border: 1px solid #E7EAF0;
        border-radius: 16px;
        padding: 19px 20px;
        min-height: 108px;
        box-shadow: 0 5px 18px rgba(16,24,40,.045);
        transition: .2s ease;
    }
    .kpi:hover {
        transform: translateY(-2px);
        box-shadow: 0 9px 25px rgba(16,24,40,.08);
    }
    .kpi-label {
        color:#667085;
        font-size:13px;
        font-weight:600;
    }
    .kpi-value {
        color:#101828;
        font-size:27px;
        font-weight:800;
        margin-top:8px;
    }

    /* Cards around forms/tables */
    div[data-testid="stForm"] {
        background: #FFFFFF;
        border: 1px solid #E7EAF0;
        border-radius: 16px;
        padding: 18px;
        box-shadow: 0 4px 16px rgba(16,24,40,.035);
    }

    /* Buttons */
    div.stButton > button, div.stFormSubmitButton > button {
        border-radius: 9px;
        min-height: 42px;
        font-weight: 700;
        border: 0;
    }

    /* Inputs */
    input, textarea {
        border-radius: 9px !important;
    }

    /* Dataframes */
    [data-testid="stDataFrame"] {
        border: 1px solid #E7EAF0;
        border-radius: 12px;
        overflow: hidden;
        background: #FFFFFF;
    }

    /* Tabs */
    button[data-baseweb="tab"] {
        font-weight: 650;
    }

    /* Login */
    .login-card {
        background: #FFFFFF;
        border: 1px solid #E7EAF0;
        border-radius: 20px;
        padding: 32px;
        box-shadow: 0 14px 40px rgba(16,24,40,.08);
    }
    /* Compact, readable multiselects and less vertical whitespace */
    /* Calm blue warehouse chips (override Streamlit/BaseWeb red defaults) */
    [data-testid="stMultiSelect"] [data-baseweb="tag"],
    [data-testid="stMultiSelect"] div[data-baseweb="tag"] {
        background: #E8F0FE !important;
        border: 1px solid #B9D0F5 !important;
        border-radius: 7px !important;
        color: #17365D !important;
    }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] *,
    [data-testid="stMultiSelect"] [data-baseweb="tag"] span {
        color: #17365D !important;
        -webkit-text-fill-color: #17365D !important;
    }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] svg { fill: #45658A !important; }
    [data-testid="stMultiSelect"] [data-baseweb="select"] > div { background:#FFFFFF !important; }
    [data-testid="stExpander"] summary { background:#FFFFFF !important; color:#17365D !important; }
    [data-testid="stExpander"] summary * { color:#17365D !important; }
    [data-testid="stTabs"] button[role="tab"] { color:#24415F !important; }
    [data-testid="stTabs"] button[aria-selected="true"] { color:#1D4ED8 !important; }
    [data-testid="stMultiSelect"] [data-baseweb="select"] > div {
        background: #FFFFFF !important;
        border: 1px solid #D6DFEA !important;
        min-height: 42px;
    }
    [data-testid="stMainBlockContainer"] { padding-top: 1.2rem; padding-bottom: 1.5rem; }
    [data-testid="stVerticalBlock"] { gap: .65rem; }
    div[data-testid="stExpander"] { border-radius: 12px; border: 1px solid #DCE4EE; }
</style>
""", unsafe_allow_html=True)

# ---------- Professional UI polish ----------
# Visual-only styling: business rules, database schema and stock calculations remain unchanged.
st.markdown("""
<style>
    :root {
        --brand-navy: #14243A;
        --brand-blue: #2563EB;
        --brand-teal: #0F766E;
        --surface: #FFFFFF;
        --canvas: #F4F7FB;
        --line: #E4EAF2;
        --muted: #64748B;
        --ink: #172033;
    }

    .stApp { background: var(--canvas); }
    .block-container {
        max-width: 1500px;
        padding-top: 1.7rem;
        padding-bottom: 3rem;
    }
    [data-testid="stHeader"] { background: rgba(244,247,251,.92); }
    [data-testid="stToolbar"] { right: 1rem; }

    /* Sidebar navigation */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #14243A 0%, #1B304B 100%);
        border-right: 1px solid #263B56;
    }
    [data-testid="stSidebar"] > div:first-child { padding-top: 1.2rem; }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h2 {
        color: #FFFFFF !important;
        letter-spacing: .4px;
        font-size: 1.35rem;
    }
    [data-testid="stSidebar"] [data-testid="stCaptionContainer"] {
        color: #B9C8D9 !important;
    }
    [data-testid="stSidebar"] hr {
        border-color: rgba(255,255,255,.15);
        margin: .8rem 0;
    }
    [data-testid="stSidebar"] div[role="radiogroup"] {
        gap: .28rem;
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label {
        border-radius: 10px;
        padding: .48rem .65rem;
        transition: background .15s ease;
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        background: rgba(255,255,255,.10);
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label[data-checked="true"] {
        background: rgba(96,165,250,.22);
        border: 1px solid rgba(147,197,253,.28);
    }

    /* Page header and typography */
    .main-title {
        color: var(--ink);
        font-size: clamp(1.65rem, 2.5vw, 2.15rem);
        font-weight: 800;
        letter-spacing: -.7px;
        line-height: 1.15;
        margin: .1rem 0 .25rem;
    }
    .sub-title {
        color: var(--muted);
        font-size: .92rem;
        margin-bottom: 1.2rem;
    }
    .section {
        color: var(--ink);
        font-size: 1.12rem;
        font-weight: 750;
        letter-spacing: -.2px;
        margin: 1.65rem 0 .7rem;
    }
    h1, h2, h3 { color: var(--ink); letter-spacing: -.35px; }
    h3 { font-size: 1.2rem; }

    /* Cards, metrics and forms */
    [data-testid="stMetric"] {
        background: var(--surface);
        border: 1px solid var(--line);
        border-radius: 15px;
        padding: 1rem 1.05rem;
        box-shadow: 0 3px 12px rgba(15,23,42,.035);
    }
    [data-testid="stMetricLabel"] { color: var(--muted); font-weight: 650; }
    [data-testid="stMetricValue"] { color: var(--ink); font-weight: 800; }
    div[data-testid="stForm"] {
        background: var(--surface);
        border: 1px solid var(--line);
        border-radius: 15px;
        padding: 1.1rem 1.15rem;
        box-shadow: 0 3px 12px rgba(15,23,42,.035);
    }
    [data-testid="stVerticalBlockBorderWrapper"] {
        border-radius: 14px;
    }

    /* Inputs */
    input, textarea, [data-baseweb="select"] > div {
        border-radius: 9px !important;
    }
    [data-testid="stTextInput"] label,
    [data-testid="stNumberInput"] label,
    [data-testid="stSelectbox"] label,
    [data-testid="stDateInput"] label,
    [data-testid="stTextArea"] label {
        color: #344256;
        font-weight: 650;
    }
    input:focus, textarea:focus {
        border-color: #60A5FA !important;
        box-shadow: 0 0 0 2px rgba(37,99,235,.12) !important;
    }

    /* Buttons */
    .stButton > button, .stFormSubmitButton > button, .stDownloadButton > button {
        border-radius: 10px;
        min-height: 2.65rem;
        font-weight: 700;
        transition: transform .12s ease, box-shadow .12s ease;
    }
    .stButton > button:hover, .stFormSubmitButton > button:hover,
    .stDownloadButton > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 5px 14px rgba(37,99,235,.13);
    }

    /* Tables, alerts and tabs */
    [data-testid="stDataFrame"], [data-testid="stTable"] {
        border: 1px solid var(--line);
        border-radius: 12px;
        overflow: hidden;
        background: #FFFFFF;
    }
    [data-testid="stAlert"] {
        border-radius: 11px;
        border-width: 1px;
    }
    button[data-baseweb="tab"] { font-weight: 700; }
    [data-baseweb="tab-highlight"] { background: var(--brand-blue); }

    /* Keep content comfortable on smaller screens */
    @media (max-width: 768px) {
        .block-container { padding-left: 1rem; padding-right: 1rem; }
        .main-title { font-size: 1.55rem; }
        div[data-testid="stForm"] { padding: .8rem; }
    }
</style>
""", unsafe_allow_html=True)


# ---------- Animations & premium polish ----------
# Visual-only layer: CSS animations/transitions. No business logic touched.
st.markdown("""
<style>
    @keyframes fadeUp   { from {opacity:0; transform:translateY(14px);} to {opacity:1; transform:none;} }
    @keyframes fadeIn   { from {opacity:0;} to {opacity:1;} }
    @keyframes popIn    { 0% {opacity:0; transform:translateY(18px) scale(.95);} 100% {opacity:1; transform:none;} }
    @keyframes slideIn  { from {opacity:0; transform:translateX(-16px);} to {opacity:1; transform:none;} }
    @keyframes growBar  { from {width:0;} to {width:56px;} }
    @keyframes livePulse {
        0%   {box-shadow:0 0 0 0 rgba(48,206,161,.60);}
        70%  {box-shadow:0 0 0 9px rgba(48,206,161,0);}
        100% {box-shadow:0 0 0 0 rgba(48,206,161,0);}
    }

    /* ---- Page content entrance (staggered) ---- */
    .block-container [data-testid="stElementContainer"],
    .block-container [data-testid="element-container"] {
        animation: fadeUp .55s cubic-bezier(.2,.7,.2,1) backwards;
    }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(2)  { animation-delay:.04s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(3)  { animation-delay:.08s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(4)  { animation-delay:.12s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(5)  { animation-delay:.16s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(6)  { animation-delay:.20s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(7)  { animation-delay:.24s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(8)  { animation-delay:.28s; }
    .block-container [data-testid="stVerticalBlock"] > :nth-child(n+9){ animation-delay:.32s; }

    /* Tables / charts / alerts */
    [data-testid="stDataFrame"], [data-testid="stArrowVegaLiteChart"], .stVegaLiteChart {
        animation: fadeIn .8s ease .1s backwards;
        transition: box-shadow .25s ease, border-color .25s ease;
    }
    [data-testid="stDataFrame"]:hover {
        box-shadow: 0 10px 28px rgba(15,23,42,.10);
        border-color: #BFD0E6;
    }
    [data-testid="stAlert"] { animation: slideIn .45s ease backwards; }

    /* ---- Page title / section headings ---- */
    .main-title::after {
        content:""; display:block; height:3px; width:56px; margin-top:9px; border-radius:3px;
        background:linear-gradient(90deg,#2563EB,#30CEA1);
        animation: growBar .8s cubic-bezier(.2,.7,.2,1) .25s backwards;
    }
    .section { display:flex; align-items:center; gap:10px; }
    .section::before {
        content:""; width:4px; height:1.15em; border-radius:4px;
        background:linear-gradient(180deg,#2563EB,#30CEA1);
    }
    .stock-panel-heading { position:relative; padding-left:12px; }
    .stock-panel-heading::before {
        content:""; position:absolute; left:0; top:.2em; bottom:.2em; width:4px; border-radius:4px;
        background:linear-gradient(180deg,#30CEA1,#65A9EE);
    }

    /* ---- Sidebar ---- */
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h2 { animation: slideIn .6s ease backwards; }
    [data-testid="stSidebar"] div[role="radiogroup"] label {
        animation: slideIn .5s cubic-bezier(.2,.7,.2,1) backwards;
        transition: background .2s ease, transform .2s ease, box-shadow .2s ease;
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(1)  { animation-delay:.05s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(2)  { animation-delay:.09s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(3)  { animation-delay:.13s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(4)  { animation-delay:.17s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(5)  { animation-delay:.21s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(6)  { animation-delay:.25s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(7)  { animation-delay:.29s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(8)  { animation-delay:.33s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(9)  { animation-delay:.37s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(10) { animation-delay:.41s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:nth-child(n+11) { animation-delay:.45s; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:hover { transform: translateX(4px); }
    [data-testid="stSidebar"] div[role="radiogroup"] label[data-checked="true"],
    [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
        background: linear-gradient(90deg, rgba(96,165,250,.30), rgba(96,165,250,.08));
        box-shadow: inset 3px 0 0 #60A5FA;
    }

    /* ---- KPI / metric cards ---- */
    .kpi, .stock-kpi { animation: popIn .65s cubic-bezier(.2,.7,.2,1) backwards; }
    [data-testid="stMetric"] {
        animation: popIn .6s cubic-bezier(.2,.7,.2,1) backwards;
        transition: transform .22s ease, box-shadow .22s ease;
    }
    [data-testid="stMetric"]:hover { transform: translateY(-3px); box-shadow: 0 12px 26px rgba(15,23,42,.10); }

    .stock-kpi {
        position:relative; overflow:hidden;
        transition: transform .25s ease, box-shadow .25s ease, border-color .25s ease;
    }
    .stock-kpi::before {
        content:""; position:absolute; left:0; right:0; top:0; height:3px;
        background:linear-gradient(90deg, var(--accent,#30CEA1), transparent 85%);
    }
    .stock-kpi:hover {
        transform: translateY(-5px);
        border-color: var(--accent,#30CEA1) !important;
        box-shadow: 0 16px 34px rgba(5,15,25,.30);
    }
    .kpi-top { display:flex; justify-content:space-between; align-items:center; gap:10px; }
    .kpi-icon {
        width:34px; height:34px; border-radius:11px; display:grid; place-items:center;
        font-size:1rem; background:rgba(255,255,255,.07); border:1px solid rgba(255,255,255,.10);
        transition: transform .25s ease;
    }
    .stock-kpi:hover .kpi-icon { transform: scale(1.12) rotate(-6deg); }

    /* Stagger KPI cards by column */
    [data-testid="stColumn"]:nth-child(1) .stock-kpi, [data-testid="column"]:nth-child(1) .stock-kpi { animation-delay:.05s; }
    [data-testid="stColumn"]:nth-child(2) .stock-kpi, [data-testid="column"]:nth-child(2) .stock-kpi { animation-delay:.13s; }
    [data-testid="stColumn"]:nth-child(3) .stock-kpi, [data-testid="column"]:nth-child(3) .stock-kpi { animation-delay:.21s; }
    [data-testid="stColumn"]:nth-child(4) .stock-kpi, [data-testid="column"]:nth-child(4) .stock-kpi { animation-delay:.29s; }

    /* Dashboard hero "live" dot */
    .live-dot {
        display:inline-block; width:8px; height:8px; border-radius:50%; background:#30CEA1;
        margin-right:8px; vertical-align:middle; animation: livePulse 1.8s ease-out infinite;
    }

    /* ---- Buttons ---- */
    .stFormSubmitButton > button, .stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #1D4ED8 0%, #2563EB 55%, #0F766E 130%);
        color:#fff; border:0;
    }
    .stFormSubmitButton > button:hover, .stButton > button[kind="primary"]:hover {
        filter: brightness(1.08); transform: translateY(-2px);
        box-shadow: 0 10px 22px rgba(37,99,235,.30);
    }
    .stButton > button:active, .stFormSubmitButton > button:active, .stDownloadButton > button:active {
        transform: translateY(0) scale(.98);
    }

    /* ---- Inputs / tabs ---- */
    input, textarea, [data-baseweb="select"] > div { transition: box-shadow .2s ease, border-color .2s ease; }
    [data-baseweb="tab-highlight"] { transition: all .3s cubic-bezier(.2,.7,.2,1); }
    button[data-baseweb="tab"] { transition: color .2s ease, background .2s ease; }

    /* ---- Scrollbars ---- */
    ::-webkit-scrollbar { width:10px; height:10px; }
    ::-webkit-scrollbar-thumb { background:#C3CEDD; border-radius:10px; border:2px solid transparent; background-clip:content-box; }
    ::-webkit-scrollbar-thumb:hover { background:#9FB0C6; background-clip:content-box; border:2px solid transparent; }

    /* Respect users who prefer reduced motion */
    @media (prefers-reduced-motion: reduce) {
        *, *::before, *::after { animation: none !important; transition: none !important; }
    }
</style>
""", unsafe_allow_html=True)


# ---------- Premium ERP theme (visual layer only) ----------
# One consolidated design system for every page: plum sidebar, teal actions, light canvas.
# It loads after the earlier style blocks and only overrides colours, spacing and motion.
# No queries, business rules or widget behaviour are touched here.
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --plum-950:#241532; --plum-900:#2F1C40; --plum-800:#3D2552; --plum-700:#4F3068;
        --plum-100:#F1EAF6; --teal:#0E8A8C; --teal-600:#0B7274; --teal-300:#5FD3CF;
        --canvas:#F6F4F9; --surface:#FFFFFF; --line:#E7E1EE; --ink:#241B2E; --muted:#72697E;
        --good:#1E9E6A; --warn:#D98E04; --bad:#D6453D;
        --shadow-sm:0 1px 2px rgba(36,27,46,.05), 0 4px 14px rgba(36,27,46,.05);
        --shadow-md:0 2px 4px rgba(36,27,46,.06), 0 14px 32px rgba(36,27,46,.11);
        --brand-blue: var(--teal);
    }

    /* ---- Base ---- */
    .stApp { background: var(--canvas) !important; color: var(--ink); }
    .stApp, .stApp p, .stApp label, .stApp li, .stApp input, .stApp textarea, .stApp button,
    .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp td, .stApp th,
    .stApp [data-baseweb="select"] div {
        font-family: 'Plus Jakarta Sans', system-ui, -apple-system, 'Segoe UI', sans-serif;
    }
    [data-testid="stMetricValue"], [data-testid="stDataFrame"] { font-variant-numeric: tabular-nums; }
    [data-testid="stHeader"] { background: rgba(246,244,249,.85) !important; backdrop-filter: blur(8px); }
    [data-testid="stMainBlockContainer"] { padding-top: 1.1rem; }
    h3 { font-size: 1.15rem; font-weight: 800; color: var(--ink); }

    /* Loading: slim animated bar on top, calm fade on stale elements, pill status widget */
    @keyframes barSlide { to { background-position: 200% 0; } }
    [data-testid="stDecoration"] {
        height: 3px;
        background: linear-gradient(90deg, var(--plum-700), var(--teal), var(--plum-700));
        background-size: 200% 100%;
        animation: barSlide 3s linear infinite;
    }
    [data-testid="stStatusWidget"] {
        background: #fff; border: 1px solid var(--line); border-radius: 999px;
        box-shadow: var(--shadow-sm); padding: 2px 12px;
    }
    [data-stale="true"] { opacity: .55 !important; transition: opacity .2s ease; }
    .block-container [data-testid="stElementContainer"],
    .block-container [data-testid="element-container"] { animation-duration: .38s; }

    /* ---- Sidebar ---- */
    [data-testid="stSidebar"] {
        background: linear-gradient(185deg, var(--plum-800) 0%, var(--plum-950) 100%) !important;
        border-right: 1px solid rgba(255,255,255,.06);
    }
    .brand { display:flex; align-items:center; gap:12px; padding:.1rem .2rem .9rem; }
    .brand-mark {
        width:40px; height:40px; border-radius:12px; display:grid; place-items:center; flex:0 0 40px;
        background: linear-gradient(135deg, var(--teal), #2DB5A7);
        box-shadow: 0 8px 18px rgba(14,138,140,.38);
    }
    .brand-name { font-weight:800; font-size:1.02rem; letter-spacing:.03em; line-height:1.1; }
    [data-testid="stSidebar"] .brand-sub { color:#B9A9C8 !important; font-size:.74rem; margin-top:3px; }
    .user-chip {
        display:flex; align-items:center; gap:10px; padding:.6rem .7rem; margin-bottom:.9rem;
        border-radius:12px; background:rgba(255,255,255,.06); border:1px solid rgba(255,255,255,.09);
    }
    .avatar {
        width:32px; height:32px; border-radius:50%; display:grid; place-items:center; flex:0 0 32px;
        font-weight:800; font-size:.85rem; background:rgba(95,211,207,.22);
    }
    .u-name { font-weight:700; font-size:.88rem; line-height:1.15; }
    [data-testid="stSidebar"] .u-role { color:#B9A9C8 !important; font-size:.72rem; }

    [data-testid="stSidebar"] div[role="radiogroup"] { gap:.12rem; }
    [data-testid="stSidebar"] div[role="radiogroup"] label {
        display:flex !important; align-items:center; position:relative;
        padding:.58rem .75rem .58rem .65rem; border-radius:10px; border:1px solid transparent;
        transition: background .18s ease, transform .18s ease, border-color .18s ease;
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label > div:first-child { display:none; }
    [data-testid="stSidebar"] div[role="radiogroup"] label::before {
        content:""; display:block; width:18px; height:18px; flex:0 0 18px; margin-right:.72rem;
        background-color:#CBB9DB; transition: background-color .18s ease;
        -webkit-mask-size:contain; mask-size:contain; -webkit-mask-repeat:no-repeat; mask-repeat:no-repeat;
        -webkit-mask-position:center; mask-position:center;
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label p { color:#DCCFE8 !important; font-weight:600; font-size:.92rem; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:hover { background:rgba(255,255,255,.08); transform:translateX(3px); }
    [data-testid="stSidebar"] div[role="radiogroup"] label:hover::before { background-color:#fff; }
    [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
        background: linear-gradient(90deg, rgba(95,211,207,.20), rgba(95,211,207,.04));
        border-color: rgba(95,211,207,.22);
        box-shadow: inset 3px 0 0 var(--teal-300);
    }
    [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked)::before { background-color:var(--teal-300); }
    [data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) p { color:#fff !important; font-weight:700; }
    [data-testid="stSidebar"] .stButton > button {
        background: rgba(255,255,255,.08) !important; color:#fff !important;
        border: 1px solid rgba(255,255,255,.16) !important; box-shadow:none;
    }
    [data-testid="stSidebar"] .stButton > button:hover { background: rgba(255,255,255,.16) !important; }

    /* ---- Page header ---- */
    .page-head { display:flex; align-items:flex-end; justify-content:space-between; gap:1rem; margin-bottom:.85rem; }
    .main-title { font-size:1.5rem !important; font-weight:800; letter-spacing:-.02em; color:var(--ink) !important; margin:0 !important; }
    .main-title::after { display:none !important; }
    .crumb { color:var(--muted); font-weight:600; }
    .sub-title { color:var(--muted) !important; font-size:.88rem; margin:.15rem 0 0 !important; }
    .date-chip {
        background:#fff; border:1px solid var(--line); border-radius:999px; padding:.35rem .85rem;
        font-size:.8rem; font-weight:600; color:var(--muted); box-shadow:var(--shadow-sm); white-space:nowrap;
    }
    .section::before { background: linear-gradient(180deg, var(--plum-700), var(--teal)); }

    /* ---- Cards, metrics, forms ---- */
    [data-testid="stMetric"] {
        background:#fff; border:1px solid var(--line); border-radius:14px; padding:.85rem 1rem;
        box-shadow: var(--shadow-sm);
        transition: transform .25s cubic-bezier(.2,.7,.2,1), box-shadow .25s ease, border-color .25s ease;
    }
    [data-testid="stMetric"]:hover {
        transform: perspective(900px) translateY(-3px) rotateX(3deg);
        box-shadow: var(--shadow-md); border-color:#D5C8E2;
    }
    [data-testid="stMetricLabel"] { color:var(--muted); font-weight:600; }
    [data-testid="stMetricValue"] { color:var(--ink); font-weight:800; }
    div[data-testid="stForm"] { border-color:var(--line); box-shadow: var(--shadow-sm); border-radius:16px; }
    [data-testid="stVerticalBlockBorderWrapper"] { border-color: var(--line) !important; }
    [data-testid="stVerticalBlockBorderWrapper"]:has(.panel-title):not(:has([data-testid="stVerticalBlockBorderWrapper"])) {
        background:#fff; border-radius:16px; box-shadow: var(--shadow-sm);
        transition: box-shadow .25s ease, border-color .25s ease;
    }
    [data-testid="stVerticalBlockBorderWrapper"]:has(.panel-title):not(:has([data-testid="stVerticalBlockBorderWrapper"])):hover {
        box-shadow: var(--shadow-md); border-color:#D5C8E2 !important;
    }
    [data-testid="stDataFrame"], [data-testid="stTable"] {
        border-color:var(--line); border-radius:14px; box-shadow: var(--shadow-sm);
    }
    [data-testid="stDataFrame"]:hover { border-color:#D5C8E2; box-shadow: var(--shadow-md); }
    [data-testid="stAlert"] { border-radius:12px; }

    /* Dashboard notification bell: white surface, scoped to this one button */
    .st-key-dash_alerts_btn button,
    [class*="st-key-dash_alerts_btn"] button {
        background: #FFFFFF !important;
        color: #4F3068 !important;
        border: 1px solid #E7E1EE !important;
        box-shadow: 0 1px 2px rgba(36,27,46,.05), 0 4px 14px rgba(36,27,46,.05) !important;
    }
    .st-key-dash_alerts_btn button:hover,
    [class*="st-key-dash_alerts_btn"] button:hover {
        background: #F1EAF6 !important;
        color: #4F3068 !important;
        border-color: #D9C8E6 !important;
    }

    /* ---- Buttons ---- */
    .stButton > button, .stDownloadButton > button, .stFormSubmitButton > button {
        border-radius:10px; min-height:2.6rem; font-weight:700;
        background:#fff; color:var(--ink); border:1px solid var(--line); box-shadow: var(--shadow-sm);
        transition: transform .16s ease, box-shadow .2s ease, border-color .2s ease, filter .2s ease;
    }
    .stButton > button:hover, .stDownloadButton > button:hover, .stFormSubmitButton > button:hover {
        transform: perspective(500px) translateY(-2px) rotateX(4deg);
        border-color: var(--teal); color: var(--teal-600); box-shadow: 0 10px 22px rgba(14,138,140,.18);
    }
    .stButton > button[kind="primary"], .stFormSubmitButton > button,
    [data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"],
    [data-testid="stBaseButton-secondaryFormSubmit"] {
        background: linear-gradient(135deg, var(--plum-700) 0%, var(--teal) 130%) !important;
        color:#fff !important; border:0 !important;
    }
    .stButton > button[kind="primary"] p, .stFormSubmitButton > button p,
    [data-testid="stBaseButton-primary"] p, [data-testid="stBaseButton-primaryFormSubmit"] p,
    [data-testid="stBaseButton-secondaryFormSubmit"] p { color:#fff !important; }
    .stButton > button[kind="primary"]:hover, .stFormSubmitButton > button:hover,
    [data-testid="stBaseButton-primary"]:hover, [data-testid="stBaseButton-primaryFormSubmit"]:hover,
    [data-testid="stBaseButton-secondaryFormSubmit"]:hover {
        filter: brightness(1.08); color:#fff !important; box-shadow: 0 12px 24px rgba(79,48,104,.28);
    }

    /* ---- Inputs, tabs, chips, expanders ---- */
    input:focus, textarea:focus {
        border-color: var(--teal) !important; box-shadow: 0 0 0 3px rgba(14,138,140,.15) !important;
    }
    [data-testid="stTextInput"] label, [data-testid="stNumberInput"] label, [data-testid="stSelectbox"] label,
    [data-testid="stDateInput"] label, [data-testid="stTextArea"] label, [data-testid="stMultiSelect"] label {
        color:#3E3449; font-weight:650; font-size:.85rem;
    }
    [data-baseweb="tab-highlight"] { background: var(--teal) !important; }
    [data-testid="stTabs"] button[role="tab"] { color: var(--muted) !important; }
    [data-testid="stTabs"] button[aria-selected="true"] { color: var(--teal-600) !important; }
    [data-testid="stMultiSelect"] [data-baseweb="tag"], [data-testid="stMultiSelect"] div[data-baseweb="tag"] {
        background: var(--plum-100) !important; border: 1px solid #D9C8E6 !important;
    }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] *, [data-testid="stMultiSelect"] [data-baseweb="tag"] span {
        color: var(--plum-700) !important; -webkit-text-fill-color: var(--plum-700) !important;
    }
    [data-testid="stMultiSelect"] [data-baseweb="tag"] svg { fill: var(--plum-700) !important; }
    [data-testid="stExpander"] summary, [data-testid="stExpander"] summary * { color: var(--ink) !important; }
    div[data-testid="stExpander"] { border-color: var(--line); background:#fff; box-shadow: var(--shadow-sm); }
    [data-testid="stMain"] [data-testid="stDownloadButton"] button {
        background: linear-gradient(135deg, var(--plum-700) 0%, var(--teal) 130%) !important; border: 0 !important;
        color: #fff !important;
    }
    [data-testid="stMain"] [data-testid="stDownloadButton"] button p { color: #fff !important; }
    ::-webkit-scrollbar-thumb { background:#CFC4DB; background-clip:content-box; }
    ::-webkit-scrollbar-thumb:hover { background:#B2A3C2; background-clip:content-box; }

    /* ---- Dashboard components ---- */
    .panel-title {
        display:flex; align-items:baseline; justify-content:space-between; gap:.5rem;
        font-weight:700; font-size:.98rem; color:var(--ink); margin:.05rem 0 .45rem;
    }
    .panel-title span { font-size:.75rem; font-weight:600; color:var(--muted); }
    .scope-chip {
        display:flex; flex-direction:column; justify-content:center; height:2.85rem; margin-top:1.7rem;
        box-sizing:border-box; padding:0 .8rem; border-radius:10px; background:#fff; border:1px solid var(--line);
    }
    .scope-chip span { font-size:.68rem; color:var(--muted); font-weight:600; line-height:1; }
    .scope-chip b { font-size:.9rem; color:var(--ink); line-height:1.2; }
    .type-chips { display:flex; flex-wrap:wrap; gap:.4rem; margin-top:.1rem; }
    .type-chip {
        display:inline-flex; align-items:center; gap:.4rem; padding:.28rem .65rem; border-radius:999px;
        background:var(--canvas); border:1px solid var(--line); font-size:.78rem; font-weight:600; color:var(--muted);
    }
    .type-chip i { width:8px; height:8px; border-radius:50%; display:inline-block; }
    .type-chip b { color:var(--ink); font-variant-numeric: tabular-nums; }
    .list-row {
        display:flex; align-items:center; justify-content:space-between; gap:.75rem;
        padding:.55rem 0; border-bottom:1px solid #F0ECF4;
    }
    .list-row:last-child { border-bottom:0; }
    .list-main { min-width:0; flex:1; display:flex; flex-direction:column; }
    .list-main b { font-size:.88rem; color:var(--ink); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
    .list-main small, .list-side small { font-size:.74rem; color:var(--muted); }
    .list-side { display:flex; flex-direction:column; align-items:flex-end; flex:0 0 auto; }
    .list-side b { font-size:.88rem; color:var(--ink); font-variant-numeric: tabular-nums; }
    .pill { display:inline-block; padding:2px 9px; border-radius:999px; font-size:.7rem; font-weight:700; margin-top:2px; }
    .pill.low { background:#FFF1D0; color:#8A5A00; }
    .pill.out { background:#FDE4E2; color:#A8281F; }
    .act-ico {
        width:30px; height:30px; flex:0 0 30px; border-radius:9px; display:grid; place-items:center;
        font-weight:800; font-size:.95rem;
    }
    .act-ico.in { background:#DDF5EA; color:#14704A; }
    .act-ico.out { background:#FFEAD6; color:#A4510A; }
    .act-ico.adj { background:var(--plum-100); color:var(--plum-700); }
    .empty-note { color:var(--muted); font-size:.85rem; padding:.4rem 0; }

    @media (max-width: 768px) { .page-head { flex-direction:column; align-items:flex-start; } }
</style>
""", unsafe_allow_html=True)


# ---------- Database ----------
def conn():
    return sqlite3.connect(DB, check_same_thread=False)

def hash_password(password):
    """Create a salted PBKDF2 password hash for storage."""
    salt = secrets.token_hex(16)
    iterations = 260000
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), iterations)
    return f"pbkdf2_sha256${iterations}${salt}${digest.hex()}"

def verify_password(password, stored_hash):
    """Verify both new PBKDF2 hashes and legacy plaintext passwords."""
    if not stored_hash:
        return False
    if stored_hash.startswith("pbkdf2_sha256$"):
        try:
            _, iterations, salt, expected = stored_hash.split("$", 3)
            digest = hashlib.pbkdf2_hmac(
                "sha256", password.encode("utf-8"), salt.encode("utf-8"), int(iterations)
            ).hex()
            return secrets.compare_digest(digest, expected)
        except (ValueError, TypeError):
            return False
    # Legacy password migration path.
    return secrets.compare_digest(str(stored_hash), str(password))

def init_db():
    c = conn()
    cur = c.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS warehouses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        sku TEXT UNIQUE NOT NULL,
        product_type TEXT NOT NULL,
        unit TEXT NOT NULL DEFAULT 'PCS',
        min_stock REAL NOT NULL DEFAULT 0,
        unit_cost REAL NOT NULL DEFAULT 0,
        active INTEGER NOT NULL DEFAULT 1
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        role TEXT NOT NULL,
        warehouse_id INTEGER,
        active INTEGER NOT NULL DEFAULT 1
    )
    """)
    # Upgrade existing databases without changing or deleting business records.
    cur.execute("PRAGMA table_info(users)")
    user_columns = [r[1] for r in cur.fetchall()]
    if "active" not in user_columns:
        cur.execute("ALTER TABLE users ADD COLUMN active INTEGER NOT NULL DEFAULT 1")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS stock_transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tx_date TEXT NOT NULL,
        warehouse_id INTEGER NOT NULL,
        product_id INTEGER NOT NULL,
        tx_type TEXT NOT NULL,
        quantity REAL NOT NULL,
        unit TEXT,
        source_or_issued_to TEXT,
        reference_no TEXT,
        remarks TEXT
    )
    """)
    # Add unit to existing databases created by an older version.
    cur.execute("PRAGMA table_info(stock_transactions)")
    tx_columns = [r[1] for r in cur.fetchall()]
    if "unit" not in tx_columns:
        cur.execute("ALTER TABLE stock_transactions ADD COLUMN unit TEXT")

    # Keep an explicit warehouse-product association so a product remains selectable
    # for a warehouse even when its current stock is zero.
    cur.execute("""
    CREATE TABLE IF NOT EXISTS warehouse_products (
        warehouse_id INTEGER NOT NULL,
        product_id INTEGER NOT NULL,
        PRIMARY KEY (warehouse_id, product_id)
    )
    """)
    cur.execute("""
        INSERT OR IGNORE INTO warehouse_products (warehouse_id, product_id)
        SELECT DISTINCT warehouse_id, product_id FROM stock_transactions
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        expense_date TEXT NOT NULL,
        warehouse_id INTEGER NOT NULL,
        expense_head TEXT NOT NULL,
        amount REAL NOT NULL,
        payment_method TEXT NOT NULL,
        reference_no TEXT,
        description TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS customers (
        id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, phone TEXT,
        email TEXT, address TEXT, reference_no TEXT, active INTEGER NOT NULL DEFAULT 1
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS suppliers (
        id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, phone TEXT,
        email TEXT, address TEXT, reference_no TEXT, active INTEGER NOT NULL DEFAULT 1
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS stock_adjustments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tx_date TEXT NOT NULL,
        warehouse_id INTEGER NOT NULL,
        product_id INTEGER NOT NULL,
        adjustment_qty REAL NOT NULL,
        unit TEXT NOT NULL,
        reason TEXT NOT NULL,
        reference_no TEXT,
        remarks TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS stock_transfers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tx_date TEXT NOT NULL,
        from_warehouse_id INTEGER NOT NULL,
        to_warehouse_id INTEGER NOT NULL,
        product_id INTEGER NOT NULL,
        quantity REAL NOT NULL,
        unit TEXT NOT NULL,
        reference_no TEXT,
        remarks TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS audit_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        log_time TEXT NOT NULL,
        username TEXT NOT NULL,
        action TEXT NOT NULL,
        details TEXT
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS petty_cash (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tx_date TEXT NOT NULL,
        warehouse_id INTEGER NOT NULL,
        tx_type TEXT NOT NULL,
        amount REAL NOT NULL,
        reference_no TEXT,
        description TEXT,
        given_by TEXT,
        created_by TEXT
    )
    """)
    cur.execute("PRAGMA table_info(petty_cash)")
    petty_cash_columns = [r[1] for r in cur.fetchall()]
    if "given_by" not in petty_cash_columns:
        cur.execute("ALTER TABLE petty_cash ADD COLUMN given_by TEXT")
    if "expense_head" not in petty_cash_columns:
        cur.execute("ALTER TABLE petty_cash ADD COLUMN expense_head TEXT")

    # Product loan ledger: products lent to customers / borrowed from suppliers, and returns.
    # Every entry also posts a stock movement (OUT when we give, IN when we receive).
    cur.execute("""
    CREATE TABLE IF NOT EXISTS product_loans (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        loan_date TEXT NOT NULL,
        party_type TEXT NOT NULL,
        party_id INTEGER NOT NULL,
        product_id INTEGER NOT NULL,
        entry_type TEXT NOT NULL,
        quantity REAL NOT NULL,
        unit TEXT,
        reference_no TEXT,
        remarks TEXT,
        created_by TEXT
    )
    """)
    cur.execute("PRAGMA table_info(product_loans)")
    _pl_cols = [r[1] for r in cur.fetchall()]
    for _col, _ddl in (("warehouse_id", "INTEGER"), ("variant_id", "INTEGER"), ("lot_id", "INTEGER"),
                       ("lot_number", "TEXT"), ("stock_ref", "TEXT")):
        if _col not in _pl_cols:
            cur.execute(f"ALTER TABLE product_loans ADD COLUMN {_col} {_ddl}")
    # Entry types: GIVEN (we gave loan, stock out), RECEIVED (we received loan, stock in),
    # RETURN_IN (they returned what we gave, stock in), RETURN_OUT (we returned what we received, stock out).
    cur.execute("UPDATE product_loans SET entry_type='GIVEN' WHERE entry_type='LOAN' AND party_type='CUSTOMER'")
    cur.execute("UPDATE product_loans SET entry_type='RETURN_IN' WHERE entry_type='RETURN' AND party_type='CUSTOMER'")
    cur.execute("UPDATE product_loans SET entry_type='RECEIVED' WHERE entry_type='LOAN' AND party_type='SUPPLIER'")
    cur.execute("UPDATE product_loans SET entry_type='RETURN_OUT' WHERE entry_type='RETURN' AND party_type='SUPPLIER'")

    # Loan requests: a Warehouse User cannot post a loan entry directly. The entry is stored here as
    # PENDING (stock untouched) and only an Admin approval posts the stock movement + loan ledger row.
    cur.execute("""
    CREATE TABLE IF NOT EXISTS loan_requests (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        loan_date TEXT NOT NULL,
        party_type TEXT NOT NULL,
        party_id INTEGER NOT NULL,
        product_id INTEGER NOT NULL,
        entry_type TEXT NOT NULL,
        entry_label TEXT,
        quantity REAL NOT NULL,
        unit TEXT,
        warehouse_id INTEGER NOT NULL,
        variant_id INTEGER,
        lot_id INTEGER,
        lot_number TEXT,
        note TEXT,
        status TEXT NOT NULL DEFAULT 'PENDING',
        requested_by TEXT NOT NULL,
        requested_at TEXT NOT NULL,
        reviewed_by TEXT,
        reviewed_at TEXT,
        review_notes TEXT,
        reference_no TEXT
    )
    """)

    # Upgrade older product databases.
    cur.execute("PRAGMA table_info(products)")
    product_columns = [r[1] for r in cur.fetchall()]
    if "unit_cost" not in product_columns:
        cur.execute("ALTER TABLE products ADD COLUMN unit_cost REAL NOT NULL DEFAULT 0")

    for w in ["Lahore Warehouse", "Karachi Warehouse", "Faisalabad Warehouse"]:
        cur.execute("INSERT OR IGNORE INTO warehouses(name) VALUES (?)", (w,))

    cur.execute("SELECT id FROM warehouses WHERE name='Lahore Warehouse'")
    lahore_id = cur.fetchone()[0]

    # Legacy default users are not created automatically. Existing accounts remain
    # available until an administrator creates a replacement Admin account.

    cur.execute("""
        UPDATE stock_transactions
        SET unit = (SELECT unit FROM products WHERE products.id = stock_transactions.product_id)
        WHERE unit IS NULL OR unit=''
    """)

    # Migrate legacy plaintext passwords to salted PBKDF2 hashes once.
    cur.execute("SELECT id, password FROM users")
    for user_id, stored_password in cur.fetchall():
        if stored_password and not str(stored_password).startswith("pbkdf2_sha256$"):
            cur.execute(
                "UPDATE users SET password=? WHERE id=?",
                (hash_password(str(stored_password)), user_id)
            )

    c.commit()
    c.close()

init_db()
inv.schema(DB)

# Prevent accidental reuse of legacy product-level movements without lot IDs.
# Fresh, supplied database has no such movements.
_legacy = sqlite3.connect(DB)
_legacy_count = _legacy.execute("SELECT COUNT(*) FROM stock_transactions WHERE lot_id IS NULL").fetchone()[0]
_legacy.close()
if _legacy_count:
    st.error("This database contains old product-level stock movements without variant/lot IDs. Use the supplied fresh stock_management.db; keep your original as backup. No data has been deleted.")
    st.stop()

# ---------- Helpers ----------
def query(sql, params=(), fetch=True):
    c = conn()
    df = pd.read_sql_query(sql, c, params=params) if fetch else None
    c.close()
    return df

def _db_stamp():
    """Changes whenever the database file is written (by this app or by inventory_core)."""
    stamp = []
    for suffix in ("", "-wal"):
        try:
            s = os.stat(DB + suffix)
            stamp.append((s.st_mtime_ns, s.st_size))
        except OSError:
            stamp.append(None)
    return tuple(stamp)

@st.cache_data(show_spinner=False, max_entries=300)
def _cached_query(sql, params, stamp):
    c = conn()
    try:
        return pd.read_sql_query(sql, c, params=params)
    finally:
        c.close()

def cquery(sql, params=()):
    """Read-only query that is reused between reruns until the database file changes.
    Makes filter changes on the dashboard instant; results are always fresh after any write."""
    return _cached_query(sql, tuple(params), _db_stamp())

def execute(sql, params=()):
    c = conn()
    cur = c.cursor()
    cur.execute(sql, params)
    c.commit()
    c.close()


def reference_exists(reference_no):
    """Check stock movement references globally, ignoring case and surrounding spaces."""
    ref = str(reference_no or "").strip()
    if not ref:
        return False
    existing = query("""
        SELECT 1
        FROM stock_transactions
        WHERE TRIM(COALESCE(reference_no,'')) <> ''
          AND UPPER(TRIM(reference_no)) = UPPER(?)
        UNION ALL
        SELECT 1
        FROM stock_transfers
        WHERE TRIM(COALESCE(reference_no,'')) <> ''
          AND UPPER(TRIM(reference_no)) = UPPER(?)
        LIMIT 1
    """, (ref, ref))
    return not existing.empty

def stock_summary(warehouse_id=None):
    where = ""
    params = []
    if warehouse_id:
        where = " AND st.warehouse_id=? "
        params.append(warehouse_id)

    return query(f"""
        SELECT p.product_type, ROUND(COALESCE(SUM(
            CASE WHEN st.tx_type='IN' THEN st.quantity ELSE -st.quantity END
        ),0),0) AS qty
        FROM products p
        LEFT JOIN stock_transactions st ON st.product_id=p.id {where}
        WHERE p.active=1
        GROUP BY p.product_type
    """, params)

def current_stock(warehouse_id=None):
    where = ""
    params = []
    if warehouse_id:
        where = " AND st.warehouse_id=? "
        params.append(warehouse_id)

    return query(f"""
        SELECT p.id, p.name, p.sku, p.product_type, p.unit, p.min_stock,
               COALESCE(SUM(CASE WHEN st.tx_type='IN' THEN st.quantity
                                 ELSE -st.quantity END),0) AS current_stock
        FROM products p
        LEFT JOIN stock_transactions st ON st.product_id=p.id {where}
        WHERE p.active=1
        GROUP BY p.id
        ORDER BY p.name
    """, params)



def log_action(action, details=""):
    username = st.session_state.get("username", "system")
    execute(
        "INSERT INTO audit_log(log_time,username,action,details) VALUES (datetime('now','localtime'),?,?,?)",
        (username, action, details)
    )

def product_stock(product_id, warehouse_id):
    return int(round(float(query("""
        SELECT COALESCE(SUM(
            CASE WHEN tx_type='IN' THEN quantity ELSE -quantity END
        ),0) qty
        FROM stock_transactions
        WHERE product_id=? AND warehouse_id=?
    """, (product_id, warehouse_id)).iloc[0, 0])))

def stock_value(warehouse_id=None):
    if warehouse_id:
        return float(query("""
            SELECT COALESCE(SUM(
                (SELECT COALESCE(SUM(CASE WHEN st.tx_type='IN' THEN st.quantity ELSE -st.quantity END),0)
                 FROM stock_transactions st
                 WHERE st.product_id=p.id AND st.warehouse_id=?)
                * p.unit_cost
            ),0) value
            FROM products p WHERE p.active=1
        """, (warehouse_id,)).iloc[0,0])
    return float(query("""
        SELECT COALESCE(SUM(
            (SELECT COALESCE(SUM(CASE WHEN st.tx_type='IN' THEN st.quantity ELSE -st.quantity END),0)
             FROM stock_transactions st
             WHERE st.product_id=p.id)
            * p.unit_cost
        ),0) value
        FROM products p WHERE p.active=1
    """).iloc[0,0])



# ---------- Variant / Lot helpers ----------
def active_variants(product_id):
    return query("SELECT id,variant_code FROM product_variants WHERE product_id=? AND active=1 ORDER BY variant_code",(product_id,))


def warehouse_lots(warehouse_id, product_id, variant_id):
    return query("""SELECT l.id,l.lot_number,
        COALESCE(SUM(CASE WHEN t.tx_type='IN' THEN t.quantity WHEN t.tx_type='OUT' THEN -t.quantity ELSE 0 END),0) balance
        FROM inventory_lots l LEFT JOIN stock_transactions t ON t.lot_id=l.id
        WHERE l.warehouse_id=? AND l.product_id=? AND l.variant_id=?
        GROUP BY l.id ORDER BY l.lot_number""",(warehouse_id,product_id,variant_id))


def assigned_products(warehouse_id):
    return query("""SELECT p.id,p.name,p.sku,p.product_type,p.unit FROM products p
        JOIN warehouse_products wp ON wp.product_id=p.id
        WHERE p.active=1 AND wp.active=1 AND wp.warehouse_id=? ORDER BY p.name""",(warehouse_id,))


def product_variant_selector(product_id, key):
    variants=active_variants(product_id)
    if variants.empty:
        st.info('Create a variant for this product in Products first.')
        return None
    vmap={str(r['variant_code']):int(r['id']) for _,r in variants.iterrows()}
    selected=st.selectbox('Variant Number',list(vmap),key=key)
    return vmap[selected]


# ===== SHARED QUERIES BEGIN =====
# One source of truth for stock figures. Balance = IN - OUT for each exact lot,
# the same rule already used by warehouse_lots() and the Stock In/Out/Transfer screens.
# Every helper pins Warehouse Users to their own warehouse, whatever the caller passes.
_BAL = ("COALESCE(SUM(CASE WHEN t.tx_type='IN' THEN t.quantity "
        "WHEN t.tx_type='OUT' THEN -t.quantity ELSE 0 END),0)")


def _scope_wid(warehouse_id=None):
    """Return the warehouse a query may use. Non-admins are always their own warehouse."""
    if st.session_state.get("role") != "Admin":
        wid = st.session_state.get("warehouse_id")
        return int(wid) if wid is not None else -1   # -1 matches nothing (fail closed)
    return warehouse_id


def stock_status(qty, minimum):
    """Same thresholds as the original app: out at <= 0, low at <= minimum."""
    if qty <= 0:
        return "Out of Stock"
    return "Low Stock" if qty <= minimum else "In Stock"


def lot_stock(warehouse_id=None):
    """Stock per Warehouse -> Product -> Variant -> Lot (zero-stock lots included)."""
    wid = _scope_wid(warehouse_id)
    where = " AND w.id=?" if wid is not None else ""
    df = cquery(f"""
        SELECT w.id warehouse_id, w.name warehouse, p.id product_id, p.name product, p.sku,
               p.product_type type, p.unit, p.min_stock, p.unit_cost,
               v.id variant_id, v.variant_code variant, l.id lot_id, l.lot_number lot,
               {_BAL} qty
        FROM inventory_lots l
        JOIN warehouses w ON w.id=l.warehouse_id
        JOIN products p ON p.id=l.product_id
        JOIN product_variants v ON v.id=l.variant_id
        LEFT JOIN stock_transactions t ON t.lot_id=l.id
        WHERE p.active=1 {where}
        GROUP BY l.id
        ORDER BY w.name, p.name, v.variant_code, l.lot_number
    """, [wid] if wid is not None else ())
    df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0.0).astype(float)
    df["unit_cost"] = pd.to_numeric(df["unit_cost"], errors="coerce").fillna(0.0).astype(float)
    df["min_stock"] = pd.to_numeric(df["min_stock"], errors="coerce").fillna(0.0).astype(float)
    df["value"] = df["qty"] * df["unit_cost"]
    return df


def add_lot_status(lots):
    """Add a Status column. Lot qty <= 0 is Out of Stock; otherwise the product's total
    in that warehouse decides Low / In Stock (the minimum is a product-level setting)."""
    lots = lots.copy()
    if lots.empty:
        lots["status"] = pd.Series(dtype=str)
        return lots
    totals = (lots.groupby(["warehouse_id", "product_id"], as_index=False)["qty"].sum()
              .rename(columns={"qty": "product_qty"}))
    lots = lots.merge(totals, on=["warehouse_id", "product_id"], how="left")
    lots["status"] = [
        "Out of Stock" if q <= 0 else ("Low Stock" if pq <= m else "In Stock")
        for q, pq, m in zip(lots["qty"], lots["product_qty"], lots["min_stock"])
    ]
    return lots


def product_wh_stock(warehouse_id=None):
    """Product-level stock per warehouse for assigned products (drives low/out alerts)."""
    wid = _scope_wid(warehouse_id)
    where = " AND w.id=?" if wid is not None else ""
    df = cquery(f"""
        SELECT w.id warehouse_id, w.name warehouse, p.id product_id, p.name product, p.sku,
               p.product_type type, p.unit, p.min_stock, p.unit_cost,
               COALESCE((SELECT SUM(CASE WHEN t.tx_type='IN' THEN t.quantity
                                         WHEN t.tx_type='OUT' THEN -t.quantity ELSE 0 END)
                         FROM stock_transactions t
                         WHERE t.warehouse_id=w.id AND t.product_id=p.id),0) qty,
               (SELECT COUNT(*) FROM inventory_lots l
                WHERE l.warehouse_id=w.id AND l.product_id=p.id) lot_count
        FROM warehouse_products wp
        JOIN warehouses w ON w.id=wp.warehouse_id
        JOIN products p ON p.id=wp.product_id
        WHERE wp.active=1 AND p.active=1 {where}
        ORDER BY w.name, p.name
    """, [wid] if wid is not None else ())
    for col in ("qty", "min_stock", "unit_cost"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0).astype(float)
    df["value"] = df["qty"] * df["unit_cost"]
    df["status"] = [stock_status(q, m) for q, m in zip(df["qty"], df["min_stock"])]
    return df


def monitored(prod):
    """Only products that are tracked: a minimum is set, lots exist, or stock is non-zero.
    (Matches the original dashboard, which hid never-used, zero-minimum products.)"""
    if prod.empty:
        return prod
    return prod[(prod["min_stock"] > 0) | (prod["lot_count"] > 0) | (prod["qty"] != 0)]


def movement_rows(date_from=None, date_to=None, warehouse_id=None, product_id=None,
                  ptype=None, variant_code=None, movement=None, limit=None):
    """Stock movements with full Warehouse/Product/Variant/Lot detail. Parameterised SQL."""
    wid = _scope_wid(warehouse_id)
    where, params = ["1=1"], []
    if date_from:
        where.append("t.tx_date >= ?"); params.append(str(date_from))
    if date_to:
        where.append("t.tx_date <= ?"); params.append(str(date_to))
    if wid is not None:
        where.append("t.warehouse_id=?"); params.append(wid)
    if product_id is not None:
        where.append("t.product_id=?"); params.append(int(product_id))
    if ptype:
        where.append("p.product_type=?"); params.append(ptype)
    if variant_code:
        where.append("v.variant_code=?"); params.append(variant_code)
    if movement:
        where.append("t.tx_type=?"); params.append(movement)
    sql = f"""
        SELECT t.id ID, t.tx_date Date, w.name Warehouse, p.name Product, p.sku SKU,
               p.product_type Type, v.variant_code Variant, l.lot_number Lot,
               t.tx_type Movement, t.quantity Quantity, COALESCE(t.unit,p.unit) Unit,
               t.source_or_issued_to Party, t.reference_no Reference, t.remarks Remarks
        FROM stock_transactions t
        JOIN warehouses w ON w.id=t.warehouse_id
        JOIN products p ON p.id=t.product_id
        LEFT JOIN product_variants v ON v.id=t.variant_id
        LEFT JOIN inventory_lots l ON l.id=t.lot_id
        WHERE {' AND '.join(where)}
        ORDER BY t.tx_date DESC, t.id DESC
    """
    if limit:
        sql += " LIMIT ?"; params.append(int(limit))
    df = cquery(sql, params)
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce").fillna(0.0)
    return df


def transfer_rows(status=None, limit=None, warehouse_id=None, date_from=None, date_to=None):
    """Transfer requests. Warehouse Users only see transfers touching their warehouse."""
    wid = _scope_wid(warehouse_id)
    where, params = ["1=1"], []
    if status:
        where.append("tr.status=?"); params.append(status)
    if wid is not None:
        where.append("(tr.from_warehouse_id=? OR tr.to_warehouse_id=?)"); params += [wid, wid]
    if date_from:
        where.append("tr.tx_date >= ?"); params.append(str(date_from))
    if date_to:
        where.append("tr.tx_date <= ?"); params.append(str(date_to))
    sql = f"""
        SELECT tr.id ID, tr.tx_date Date, wf.name From_Warehouse, wt.name To_Warehouse,
               p.name Product, v.variant_code Variant, l.lot_number Lot,
               tr.quantity Quantity, tr.unit Unit, tr.status Status,
               tr.requested_by Requested_By, tr.reviewed_by Reviewed_By
        FROM stock_transfers tr
        JOIN warehouses wf ON wf.id=tr.from_warehouse_id
        JOIN warehouses wt ON wt.id=tr.to_warehouse_id
        JOIN products p ON p.id=tr.product_id
        LEFT JOIN product_variants v ON v.id=tr.variant_id
        LEFT JOIN inventory_lots l ON l.id=tr.from_lot_id
        WHERE {' AND '.join(where)}
        ORDER BY tr.id DESC
    """
    if limit:
        sql += " LIMIT ?"; params.append(int(limit))
    return query(sql, params)


def adjustment_rows(date_from=None, date_to=None, warehouse_id=None):
    """Read-only view of the stock_adjustments table. Returns an empty frame if the
    table has a different layout (this never blocks a page)."""
    wid = _scope_wid(warehouse_id)
    where, params = ["1=1"], []
    if date_from:
        where.append("a.tx_date >= ?"); params.append(str(date_from))
    if date_to:
        where.append("a.tx_date <= ?"); params.append(str(date_to))
    if wid is not None:
        where.append("a.warehouse_id=?"); params.append(wid)
    try:
        return query(f"""
            SELECT a.id ID, a.tx_date Date, w.name Warehouse, p.name Product, p.sku SKU,
                   a.adjustment_qty Quantity, a.unit Unit, a.reason Reason,
                   a.reference_no Reference, a.remarks Remarks
            FROM stock_adjustments a
            JOIN warehouses w ON w.id=a.warehouse_id
            JOIN products p ON p.id=a.product_id
            WHERE {' AND '.join(where)}
            ORDER BY a.tx_date DESC, a.id DESC
        """, params)
    except Exception:
        return pd.DataFrame(columns=["ID", "Date", "Warehouse", "Product", "SKU", "Quantity",
                                     "Unit", "Reason", "Reference", "Remarks"])


def new_reference(prefix):
    """Automatic, unique reference such as SI-20261119-153012."""
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    ref, n = f"{prefix}-{stamp}", 1
    while reference_exists(ref):
        n += 1
        ref = f"{prefix}-{stamp}-{n}"
    return ref


# ---------- Loan approval workflow ----------
LOAN_ENTRY_LABEL = {
    "GIVEN": "Loan given (stock out)", "RECEIVED": "Loan received (stock in)",
    "RETURN_IN": "Returned to us (stock in)", "RETURN_OUT": "Returned by us (stock out)",
}

def _nn(v):
    """Pandas/NumPy missing value -> None."""
    try:
        return None if pd.isna(v) else v
    except (TypeError, ValueError):
        return v

def loan_balance(party_type, party_id, product_id):
    """(still due from party, still payable to party) for one party + product, across warehouses."""
    r = query("""
        SELECT COALESCE(SUM(CASE WHEN entry_type='GIVEN' THEN quantity END),0) given,
               COALESCE(SUM(CASE WHEN entry_type='RETURN_IN' THEN quantity END),0) ret_in,
               COALESCE(SUM(CASE WHEN entry_type='RECEIVED' THEN quantity END),0) received,
               COALESCE(SUM(CASE WHEN entry_type='RETURN_OUT' THEN quantity END),0) ret_out
        FROM product_loans WHERE party_type=? AND party_id=? AND product_id=?
    """, (party_type, int(party_id), int(product_id))).iloc[0]
    return float(r["given"] - r["ret_in"]), float(r["received"] - r["ret_out"])

def post_loan_entry(rec, created_by, actor):
    """Validate and post one loan entry: stock movement + loan ledger row. Returns (reference, IN/OUT).
    Used directly for Admin entries and when an Admin approves a Warehouse User's request."""
    etype = str(rec["entry_type"])
    kind = "OUT" if etype in ("GIVEN", "RETURN_OUT") else "IN"
    qty = float(rec["quantity"])
    wid, pid = int(rec["warehouse_id"]), int(rec["product_id"])
    vid = _nn(rec.get("variant_id")); vid = int(vid) if vid is not None else None
    lid = _nn(rec.get("lot_id")); lid = int(lid) if lid is not None else None
    lot_no = _nn(rec.get("lot_number"))
    party_type, party_id = str(rec["party_type"]), int(rec["party_id"])

    if kind == "OUT":
        if lid is None:
            raise ValueError("No lot selected for a stock-out entry.")
        avail = inv.lot_balance(DB, lid)
        if qty > avail:
            raise ValueError(f"Not enough stock in the lot. Available: {avail:g}, requested: {qty:g}. Negative stock is not allowed.")
    due, payable = loan_balance(party_type, party_id, pid)
    if etype == "RETURN_IN" and qty > due + 0.004:
        raise ValueError(f"Return quantity ({qty:,.0f}) is more than the loan given and still due ({due:,.0f}).")
    if etype == "RETURN_OUT" and qty > payable + 0.004:
        raise ValueError(f"Return quantity ({qty:,.0f}) is more than the loan received and still payable ({payable:,.0f}).")

    tbl = "customers" if party_type == "CUSTOMER" else "suppliers"
    pn = query(f"SELECT name FROM {tbl} WHERE id=?", (party_id,))
    party_name = str(pn["name"].iloc[0]) if not pn.empty else "(deleted)"
    note = str(_nn(rec.get("note")) or "").strip()
    label = str(_nn(rec.get("entry_label")) or LOAN_ENTRY_LABEL.get(etype, etype))
    unit = str(_nn(rec.get("unit")) or "")

    ref_no = new_reference("LO" if kind == "OUT" else "LI")
    inv.movement(DB, warehouse_id=wid, product_id=pid, variant_id=vid, lot_number=lot_no, lot_id=lid,
                 kind=kind, quantity=qty, unit=unit, party=party_name, reference=ref_no,
                 remarks=f"Product loan: {label}" + (f" | {note}" if note else ""),
                 day=str(rec["loan_date"]), actor=actor)
    lot_row = query("SELECT id FROM inventory_lots WHERE warehouse_id=? AND product_id=? AND variant_id=? AND lot_number=?",
                    (wid, pid, vid, lot_no))
    lot_id_final = int(lot_row["id"].iloc[0]) if not lot_row.empty else lid
    execute("""INSERT INTO product_loans(loan_date,party_type,party_id,product_id,entry_type,quantity,unit,
                                         reference_no,remarks,created_by,warehouse_id,variant_id,lot_id,lot_number,stock_ref)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (str(rec["loan_date"]), party_type, party_id, pid, etype, qty, unit,
             ref_no, note, created_by, wid, vid, lot_id_final, lot_no, ref_no))
    return ref_no, kind

def submit_loan_request(rec, requested_by):
    """Store a Warehouse User's loan entry as PENDING. Stock is NOT changed."""
    c = conn()
    cur = c.cursor()
    cur.execute("""INSERT INTO loan_requests(loan_date,party_type,party_id,product_id,entry_type,entry_label,quantity,unit,
                                             warehouse_id,variant_id,lot_id,lot_number,note,status,requested_by,requested_at)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,'PENDING',?,datetime('now','localtime'))""",
                (rec["loan_date"], rec["party_type"], int(rec["party_id"]), int(rec["product_id"]), rec["entry_type"],
                 rec.get("entry_label"), float(rec["quantity"]), rec.get("unit"), int(rec["warehouse_id"]),
                 None if rec.get("variant_id") is None else int(rec["variant_id"]),
                 None if rec.get("lot_id") is None else int(rec["lot_id"]),
                 rec.get("lot_number"), rec.get("note"), requested_by))
    c.commit()
    rid = cur.lastrowid
    c.close()
    return rid

def approve_loan_request(request_id, admin_name):
    df = query("SELECT * FROM loan_requests WHERE id=?", (int(request_id),))
    if df.empty:
        raise ValueError("Request not found.")
    rec = df.iloc[0].to_dict()
    if rec["status"] != "PENDING":
        raise ValueError(f"This request is already {str(rec['status']).lower()}.")
    ref_no, kind = post_loan_entry(rec, created_by=str(rec["requested_by"]), actor=admin_name)
    execute("""UPDATE loan_requests SET status='APPROVED', reviewed_by=?, reviewed_at=datetime('now','localtime'),
               reference_no=? WHERE id=?""", (admin_name, ref_no, int(request_id)))
    log_action("Loan Request Approved", f"#{request_id} by {rec['requested_by']} | {rec['entry_type']} x {float(rec['quantity']):,.0f} | {ref_no}")
    return ref_no, kind

def reject_loan_request(request_id, admin_name, reason):
    df = query("SELECT status, requested_by FROM loan_requests WHERE id=?", (int(request_id),))
    if df.empty:
        raise ValueError("Request not found.")
    if df["status"].iloc[0] != "PENDING":
        raise ValueError(f"This request is already {str(df['status'].iloc[0]).lower()}.")
    execute("""UPDATE loan_requests SET status='REJECTED', reviewed_by=?, reviewed_at=datetime('now','localtime'),
               review_notes=? WHERE id=?""", (admin_name, reason.strip(), int(request_id)))
    log_action("Loan Request Rejected", f"#{request_id} by {df['requested_by'].iloc[0]} | {reason.strip()}")

def pending_loan_count(warehouse_id=None):
    return int(query("SELECT COUNT(*) n FROM loan_requests WHERE status='PENDING' AND (? IS NULL OR warehouse_id=?)",
                     (warehouse_id, warehouse_id)).iloc[0, 0])

def loan_request_rows(party_type=None, warehouse_id=None, status=None):
    return query("""
        SELECT r.id ID, r.loan_date Date, COALESCE(c.name, s.name, '(deleted)') Party,
               COALESCE(pr.name,'(deleted)') Product, COALESCE(w.name,'') Warehouse,
               COALESCE(v.variant_code,'') Variant, COALESCE(r.lot_number,'') Lot,
               CASE r.entry_type WHEN 'GIVEN' THEN 'Loan given (stock out)'
                    WHEN 'RECEIVED' THEN 'Loan received (stock in)'
                    WHEN 'RETURN_IN' THEN 'Returned to us (stock in)'
                    WHEN 'RETURN_OUT' THEN 'Returned by us (stock out)' ELSE r.entry_type END Entry,
               r.quantity Quantity, COALESCE(r.unit,'') Unit, r.status Status,
               r.requested_by Requested_By, r.requested_at Requested_At,
               COALESCE(r.reviewed_by,'') Reviewed_By, COALESCE(r.reviewed_at,'') Reviewed_At,
               COALESCE(r.review_notes,'') Review_Notes, COALESCE(r.reference_no,'') Reference,
               COALESCE(r.note,'') Remarks
        FROM loan_requests r
        LEFT JOIN customers c ON r.party_type='CUSTOMER' AND c.id=r.party_id
        LEFT JOIN suppliers s ON r.party_type='SUPPLIER' AND s.id=r.party_id
        LEFT JOIN products pr ON pr.id=r.product_id
        LEFT JOIN warehouses w ON w.id=r.warehouse_id
        LEFT JOIN product_variants v ON v.id=r.variant_id
        WHERE (? IS NULL OR r.party_type=?) AND (? IS NULL OR r.warehouse_id=?) AND (? IS NULL OR r.status=?)
        ORDER BY CASE r.status WHEN 'PENDING' THEN 0 ELSE 1 END, r.id DESC
    """, (party_type, party_type, warehouse_id, warehouse_id, status, status))


def calc_wavg_rate(db, product_id, in_qty, in_rate):
    """Moving weighted-average unit value of a product after receiving `in_qty` at `in_rate`.
    Stock value = quantity on hand x this rate, so receipts at different prices stay correct.
    `db` is an open sqlite3 connection (call BEFORE the receipt is posted)."""
    row = db.execute("""SELECT COALESCE(SUM(CASE WHEN tx_type='IN' THEN quantity
                                                 WHEN tx_type='OUT' THEN -quantity ELSE 0 END),0)
                        FROM stock_transactions WHERE product_id=?""", (int(product_id),)).fetchone()
    old_qty = float(row[0] or 0)
    r2 = db.execute("SELECT COALESCE(unit_cost,0) FROM products WHERE id=?", (int(product_id),)).fetchone()
    old_rate = float(r2[0] or 0) if r2 else 0.0
    if old_qty <= 0 or old_rate <= 0:
        return round(float(in_rate), 4)
    return round((old_qty * old_rate + float(in_qty) * float(in_rate)) / (old_qty + float(in_qty)), 4)


def _fmt_cell(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float):
        return f"{v:,.2f}".rstrip("0").rstrip(".") if v != int(v) else f"{int(v):,}"
    return str(v)


def print_html(title, df, note="", max_rows=1500):
    """Self-contained, print-friendly HTML table (used for preview and download)."""
    shown = df.head(max_rows)
    head = "".join(f"<th>{html.escape(str(c))}</th>" for c in shown.columns)
    body = "".join(
        "<tr>" + "".join(f"<td>{html.escape(_fmt_cell(v))}</td>" for v in row) + "</tr>"
        for row in shown.itertuples(index=False, name=None)
    )
    extra = (f"<p class='n'>Showing the first {max_rows:,} of {len(df):,} rows.</p>"
             if len(df) > max_rows else "")
    return f"""<!doctype html><html><head><meta charset="utf-8"><title>{html.escape(title)}</title>
<style>
 body{{font-family:'Segoe UI',Arial,sans-serif;color:#172033;margin:18px}}
 h1{{font-size:18px;margin:0 0 4px}} .n{{color:#667;font-size:12px;margin:2px 0 10px}}
 table{{border-collapse:collapse;width:100%;font-size:12px}}
 th{{background:#4F3068;color:#fff;text-align:left;padding:6px 8px}}
 td{{border-bottom:1px solid #E4E0EA;padding:5px 8px}} tr:nth-child(even) td{{background:#F8F6FB}}
 button{{background:#0E8A8C;color:#fff;border:0;padding:7px 16px;border-radius:6px;cursor:pointer;margin-bottom:10px}}
 @media print{{button{{display:none}} body{{margin:0}} th{{-webkit-print-color-adjust:exact;print-color-adjust:exact}}}}
</style></head><body>
<button onclick="window.print()">Print</button>
<h1>{html.escape(title)}</h1><p class="n">{html.escape(note)} Generated {datetime.now().strftime('%d %b %Y %H:%M')}.</p>
{extra}<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></body></html>"""


def report_downloads(df, base_name, key):
    """CSV + formatted Excel download buttons for any report frame."""
    a, b = st.columns(2)
    a.download_button("Download CSV", df.to_csv(index=False).encode("utf-8"),
                      f"{base_name}.csv", "text/csv", use_container_width=True, key=f"{key}_csv")
    b.download_button("Download Excel", excel_bytes(df), f"{base_name}.xlsx",
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                      use_container_width=True, key=f"{key}_xlsx")


def flash_rerun(message, kind="ok"):
    """Keep a success/error message visible across the rerun that refreshes the page."""
    st.session_state["_flash"] = (kind, message)
    st.rerun()


def stock_in_template_bytes():
    """Bulk existing-stock template. Product/SKU/Variant/Supplier can be new."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Stock Import"
    cols = [
        "Warehouse", "Product_Name", "Product_SKU", "Product_Type", "Unit",
        "Variant", "Lot_Number", "Quantity", "Rate_Per_Unit", "Date", "Minimum_Stock",
        "Supplier", "Remarks", "Total_Value"
    ]
    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4F3068")
        cell.alignment = Alignment(horizontal="center")
    ws["I1"].fill = PatternFill("solid", fgColor="0E8A8C")    # rate: you fill this
    ws["N1"].fill = PatternFill("solid", fgColor="667085")    # total value: automatic
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:N1"
    widths = [22, 24, 18, 16, 12, 14, 18, 14, 18, 14, 16, 24, 30, 18]
    for letter, width in zip("ABCDEFGHIJKLMN", widths):
        ws.column_dimensions[letter].width = width

    lists = wb.create_sheet("Lists")
    wh_sql = "SELECT name FROM warehouses ORDER BY name"
    wh_params = ()
    if st.session_state.get("role") != "Admin":
        wh_sql = "SELECT name FROM warehouses WHERE id=? ORDER BY name"
        wh_params = (_scope_wid(),)
    values = query(wh_sql, wh_params)["name"].tolist()
    lists["A1"] = "Warehouse"
    lists["A1"].font = Font(bold=True)
    for r, value in enumerate(values, start=2):
        lists.cell(row=r, column=1, value=value)
    if values:
        dv = DataValidation(
            type="list", formula1=f"=Lists!$A$2:$A${len(values)+1}",
            allow_blank=False, showErrorMessage=True,
            errorTitle="Unknown warehouse",
            error="Select a warehouse already registered in the app."
        )
        ws.add_data_validation(dv)
        dv.add("A2:A1000")

    type_dv = DataValidation(type="list", formula1='"IMPORT,TOOLING,LOCAL"',
                             allow_blank=False, showErrorMessage=True)
    unit_dv = DataValidation(type="list", formula1='"PCS,KG,BOX,SET,METER,OTHER"',
                             allow_blank=False, showErrorMessage=True)
    ws.add_data_validation(type_dv); type_dv.add("D2:D1000")
    ws.add_data_validation(unit_dv); unit_dv.add("E2:E1000")

    qty_dv = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                            showErrorMessage=True, errorTitle="Invalid quantity",
                            error="Quantity must be greater than zero.")
    min_dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                            showErrorMessage=True, errorTitle="Invalid minimum stock",
                            error="Minimum stock must be zero or greater.")
    date_dv = DataValidation(type="date", operator="greaterThan", formula1="DATE(2000,1,1)",
                             allow_blank=True, showErrorMessage=True, errorTitle="Invalid date",
                             error="Enter a valid date.")
    rate_dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                             allow_blank=True, showErrorMessage=True, errorTitle="Invalid rate",
                             error="Rate per unit must be zero or greater (PKR per KG / PCS / BOX ...).")
    ws.add_data_validation(qty_dv); qty_dv.add("H2:H1000")
    ws.add_data_validation(rate_dv); rate_dv.add("I2:I1000")
    ws.add_data_validation(date_dv); date_dv.add("J2:J1000")
    ws.add_data_validation(min_dv); min_dv.add("K2:K1000")
    for r in range(2, 1001):
        ws.cell(row=r, column=9).number_format = "#,##0.00"
        ws.cell(row=r, column=10).number_format = "yyyy-mm-dd"
        tv = ws.cell(row=r, column=14, value=f'=IF(AND(ISNUMBER(H{r}),ISNUMBER(I{r})),H{r}*I{r},"")')
        tv.number_format = "#,##0"
        tv.font = Font(bold=True, color="667085")

    guide = wb.create_sheet("Instructions")
    instructions = [
        "Enter one row for each Warehouse + Product + Variant + Lot combination.",
        "Product_Name and Product_SKU are both required. If the SKU already exists, its name must match.",
        "If the Product SKU is new, the app will create the product using Product_Name, Product_Type and Unit.",
        "If the Variant is new for that product, the app will create it automatically.",
        "Supplier is free text. If the supplier is new, the app will create the supplier automatically.",
        "Warehouse must already exist in the app. Warehouse names can be selected from the dropdown.",
        "Product_Type must be IMPORT, TOOLING or LOCAL. Unit must be PCS, KG, BOX, SET, METER or OTHER.",
        "Rate_Per_Unit = purchase price of ONE unit in PKR. If Unit is KG enter the price per KG, if PCS the price per piece, and so on.",
        "Total_Value (last column) is calculated automatically as Quantity x Rate_Per_Unit. Do not type in it.",
        "Rate_Per_Unit is optional. Leave it blank (or 0) to keep the product's current rate; stock is then valued at that rate.",
        "When a rate is given, the product's rate becomes the weighted average of the stock already on hand and this receipt.",
        "Date is optional; blank date defaults to today's date. Minimum_Stock is required and is a product-level value.",
        "Use the same Minimum_Stock for every row with the same Product_SKU.",
        "Import adds the listed quantities to stock. Do not upload the same file twice.",
        "The app previews and validates every row before saving anything.",
    ]
    for line in instructions:
        guide.append([line])
    guide.column_dimensions["A"].width = 120
    for cell in guide[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0E8A8C")

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()



def opening_balance_template_bytes():
    """Template for initial stock already physically present before using this app."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Opening Balance"
    cols = ["Warehouse", "Product_SKU", "Variant", "Lot_Number",
            "Opening_Quantity", "As_Of_Date", "Remarks"]
    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0E8A8C")
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:G1"
    for letter, width in zip("ABCDEFG", (24, 16, 14, 18, 18, 16, 32)):
        ws.column_dimensions[letter].width = width

    lists = wb.create_sheet("Lists")
    wh_sql = "SELECT name FROM warehouses ORDER BY name"
    wh_params = ()
    if st.session_state.get("role") != "Admin":
        wh_sql = "SELECT name FROM warehouses WHERE id=? ORDER BY name"
        wh_params = (_scope_wid(),)
    sources = [
        ("Warehouse", query(wh_sql, wh_params)["name"].tolist()),
        ("Product_SKU", query("SELECT sku FROM products WHERE active=1 ORDER BY sku")["sku"].tolist()),
    ]
    targets = {"Warehouse": "A", "Product_SKU": "B"}
    for idx, (header, values) in enumerate(sources, start=1):
        lists.cell(row=1, column=idx, value=header).font = Font(bold=True)
        for r, value in enumerate(values, start=2):
            lists.cell(row=r, column=idx, value=value)
        if values:
            letter = lists.cell(row=1, column=idx).column_letter
            dv = DataValidation(type="list", formula1=f"=Lists!${letter}$2:${letter}${len(values)+1}",
                                allow_blank=False, showErrorMessage=True,
                                errorTitle="Invalid value", error="Please select a value from the list.")
            ws.add_data_validation(dv)
            dv.add(f"{targets[header]}2:{targets[header]}1000")
    qty_dv = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                            showErrorMessage=True, errorTitle="Invalid quantity",
                            error="Opening quantity must be greater than zero.")
    ws.add_data_validation(qty_dv)
    qty_dv.add("E2:E1000")
    for row in range(2, 1001):
        ws.cell(row=row, column=6).number_format = "yyyy-mm-dd"

    notes = wb.create_sheet("Instructions")
    for line in [
        "Use this template only for stock that was already physically present before using this app.",
        "Enter one row for each Warehouse + Product SKU + Variant + Lot Number combination.",
        "Opening_Quantity must be greater than zero. As_Of_Date is optional and defaults to today.",
        "Product and Variant must already exist, and the product must be assigned to the selected warehouse.",
        "A lot with existing stock transactions cannot receive another opening balance.",
        "The complete file is validated first. If any row has an error, nothing is saved.",
        "Opening balances are recorded distinctly in remarks/audit, while contributing to available stock.",
    ]:
        notes.append([line])
    notes.column_dimensions["A"].width = 110
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def validate_opening_balance_df(df, scope_wid=None, is_admin=True):
    """Validate initial stock rows without writing anything to the database."""
    rows, errors, warnings, seen = [], [], [], set()
    c = conn()
    try:
        for i, r in df.iterrows():
            rn = i + 2
            wh = str(r["Warehouse"]).strip()
            sku = str(r["Product_SKU"]).strip()
            variant = str(r["Variant"]).strip()
            lot = str(r["Lot_Number"]).strip()
            remarks = str(r.get("Remarks", "")).strip()
            problems = []
            for label, value in (("Warehouse", wh), ("Product_SKU", sku),
                                 ("Variant", variant), ("Lot_Number", lot)):
                if not value:
                    problems.append((label, "Required value is missing."))

            qty = None
            try:
                qty = float(str(r["Opening_Quantity"]).strip())
                if not (0 < qty < 1e12):
                    problems.append(("Opening_Quantity", "Quantity must be greater than zero."))
            except Exception:
                problems.append(("Opening_Quantity", "Quantity is not a valid number."))

            raw_day = str(r.get("As_Of_Date", "")).strip()
            day = date.today().isoformat() if not raw_day else raw_day[:10]
            try:
                datetime.strptime(day, "%Y-%m-%d")
            except ValueError:
                problems.append(("As_Of_Date", "Date must look like YYYY-MM-DD."))

            wid = pid = vid = unit = None
            if wh:
                found = c.execute("SELECT id FROM warehouses WHERE name=? COLLATE NOCASE", (wh,)).fetchone()
                if not found:
                    problems.append(("Warehouse", f"Warehouse '{wh}' not found."))
                else:
                    wid = int(found[0])
                    if not is_admin and wid != scope_wid:
                        problems.append(("Warehouse", "Permission denied for this warehouse."))
            if sku:
                found = c.execute("SELECT id,unit FROM products WHERE sku=? AND active=1", (sku,)).fetchone()
                if not found:
                    problems.append(("Product_SKU", f"Active product with SKU '{sku}' not found."))
                else:
                    pid, unit = int(found[0]), found[1]
            if pid and wid:
                try:
                    inv._validated_product_warehouse(c, pid, wid)
                except Exception as ex:
                    problems.append(("Product_SKU", str(ex)))
            if pid and variant:
                found = c.execute(
                    "SELECT id FROM product_variants WHERE product_id=? AND variant_code=? COLLATE NOCASE AND active=1",
                    (pid, variant)
                ).fetchone()
                if not found:
                    problems.append(("Variant", f"Variant '{variant}' not found for this product."))
                else:
                    vid = int(found[0])

            key = (str(wid), str(pid), str(vid), lot.casefold())
            if key in seen:
                problems.append(("Row", "Duplicate Warehouse + Product + Variant + Lot combination in this file."))
            else:
                seen.add(key)

            if wid and pid and vid and lot:
                existing_lot = c.execute(
                    """SELECT id FROM inventory_lots
                       WHERE warehouse_id=? AND product_id=? AND variant_id=? AND lot_number=? COLLATE NOCASE""",
                    (wid, pid, vid, lot)
                ).fetchone()
                if existing_lot:
                    lot_id = int(existing_lot[0])
                    has_tx = c.execute(
                        "SELECT 1 FROM stock_transactions WHERE lot_id=? LIMIT 1", (lot_id,)
                    ).fetchone()
                    if has_tx:
                        problems.append(("Lot_Number", "This lot already has stock transactions. Opening balance is blocked to prevent double counting."))
                else:
                    lot_id = None
            else:
                lot_id = None

            for col, message in problems:
                errors.append({"Row": rn, "Column": col, "Problem": message})
            if problems:
                continue
            rows.append({
                "row": rn, "wid": wid, "pid": pid, "vid": vid, "lot": lot,
                "qty": qty, "unit": unit, "day": day, "remarks": remarks,
                "sku": sku, "variant": variant
            })
    finally:
        c.close()
    return rows, errors, warnings


def validate_stock_in_df(df, scope_wid=None, is_admin=True):
    """Validate a bulk stock sheet. New products, variants and suppliers are allowed."""
    rows, errors, warnings, seen = [], [], [], {}
    c = conn()
    c.row_factory = sqlite3.Row  # allow row["column"] access (fixes "tuple indices must be integers")
    try:
        for i, r in df.iterrows():
            rn = i + 2
            wh = str(r["Warehouse"]).strip()
            name = str(r["Product_Name"]).strip()
            sku = str(r["Product_SKU"]).strip()
            ptype = str(r["Product_Type"]).strip().upper()
            unit = str(r["Unit"]).strip().upper()
            variant = str(r["Variant"]).strip().upper()
            lot = str(r["Lot_Number"]).strip()
            supplier = str(r["Supplier"]).strip()
            remarks = str(r.get("Remarks", "")).strip()
            problems = []

            required = [
                ("Warehouse", wh), ("Product_Name", name), ("Product_SKU", sku),
                ("Product_Type", ptype), ("Unit", unit), ("Variant", variant),
                ("Lot_Number", lot), ("Supplier", supplier)
            ]
            for label, value in required:
                if not value:
                    problems.append((label, "Required value is missing."))

            if ptype and ptype not in ("IMPORT", "TOOLING", "LOCAL"):
                problems.append(("Product_Type", "Use IMPORT, TOOLING or LOCAL."))
            if unit and unit not in ("PCS", "KG", "BOX", "SET", "METER", "OTHER"):
                problems.append(("Unit", "Use PCS, KG, BOX, SET, METER or OTHER."))

            qty = minimum_stock = None
            try:
                qty = float(str(r["Quantity"]).strip())
                if not (0 < qty < 1e12):
                    problems.append(("Quantity", "Quantity must be greater than zero."))
            except Exception:
                problems.append(("Quantity", "Quantity is not a valid number."))
            try:
                minimum_stock = float(str(r["Minimum_Stock"]).strip())
                if not (0 <= minimum_stock < 1e12):
                    problems.append(("Minimum_Stock", "Minimum stock must be zero or greater."))
            except Exception:
                problems.append(("Minimum_Stock", "Minimum stock is not a valid number."))

            rate = None
            raw_rate = str(r.get("Rate_Per_Unit", "")).strip().replace(",", "")
            if raw_rate:
                try:
                    rate = float(raw_rate)
                    if not (0 <= rate < 1e12):
                        problems.append(("Rate_Per_Unit", "Rate must be zero or greater."))
                        rate = None
                    elif rate == 0:
                        rate = None          # 0 = no rate given; keep the product's current rate
                except Exception:
                    problems.append(("Rate_Per_Unit", "Rate is not a valid number."))

            raw_day = str(r["Date"]).strip()
            day = date.today().isoformat() if not raw_day else raw_day[:10]
            try:
                datetime.strptime(day, "%Y-%m-%d")
            except ValueError:
                problems.append(("Date", "Date must be YYYY-MM-DD or blank."))

            wid = pid = vid = None
            if wh:
                found = c.execute("SELECT id FROM warehouses WHERE name=? COLLATE NOCASE", (wh,)).fetchone()
                if not found:
                    problems.append(("Warehouse", f"Warehouse '{wh}' does not exist. Add the warehouse first."))
                else:
                    wid = int(found[0])
                    if not is_admin and wid != scope_wid:
                        problems.append(("Warehouse", "You do not have permission for this warehouse."))

            existing_product = None
            if sku:
                existing_product = c.execute(
                    "SELECT id,name,product_type,unit FROM products WHERE sku=? COLLATE NOCASE",
                    (sku,)
                ).fetchone()
                if existing_product:
                    pid = int(existing_product["id"])
                    if str(existing_product["name"]).strip().casefold() != name.casefold():
                        problems.append(("Product_Name", "This SKU already belongs to a different product name."))
                    if str(existing_product["product_type"]).upper() != ptype:
                        problems.append(("Product_Type", "Product type does not match the existing SKU."))
                    if str(existing_product["unit"]).upper() != unit:
                        problems.append(("Unit", "Unit does not match the existing SKU."))
                else:
                    name_match = c.execute(
                        "SELECT sku FROM products WHERE name=? COLLATE NOCASE AND active=1", (name,)
                    ).fetchone()
                    if name_match and str(name_match["sku"]).casefold() != sku.casefold():
                        problems.append(("Product_SKU", f"This product name already uses SKU '{name_match['sku']}'."))

            if pid and variant:
                existing_variant = c.execute(
                    "SELECT id FROM product_variants WHERE product_id=? AND variant_code=? COLLATE NOCASE",
                    (pid, variant)
                ).fetchone()
                if existing_variant:
                    vid = int(existing_variant["id"])

            # Same SKU must always have the same product-level minimum stock in this import.
            if sku and minimum_stock is not None:
                prior = next((x["min_stock"] for x in rows if x["sku"].casefold() == sku.casefold()), None)
                if prior is not None and prior != minimum_stock:
                    problems.append(("Minimum_Stock", "Use the same minimum stock on every row for this SKU."))

            key = (wh.casefold(), sku.casefold(), variant.casefold(), lot.casefold(),
                   supplier.casefold(), qty, day, remarks.casefold())
            if key in seen:
                problems.append(("Row", f"Duplicate of Excel row {seen[key]}."))
            else:
                seen[key] = rn

            if wid and pid and vid and lot:
                existing_lot = c.execute(
                    """SELECT id FROM inventory_lots
                       WHERE warehouse_id=? AND product_id=? AND variant_id=? AND lot_number=? COLLATE NOCASE""",
                    (wid, pid, vid, lot)
                ).fetchone()
                if existing_lot:
                    duplicate_tx = c.execute(
                        """SELECT 1 FROM stock_transactions
                           WHERE warehouse_id=? AND product_id=? AND variant_id=? AND lot_id=?
                             AND tx_type='IN' AND quantity=? AND tx_date=?
                             AND COALESCE(source_or_issued_to,'')=? LIMIT 1""",
                        (wid, pid, vid, int(existing_lot["id"]), qty, day, supplier)
                    ).fetchone()
                    if duplicate_tx:
                        warnings.append({"Row": rn, "Column": "Row",
                                         "Problem": "Same stock receipt appears to exist already."})

            if problems:
                errors.extend({"Row": rn, "Column": col, "Problem": msg} for col, msg in problems)
                continue

            rows.append({
                "row": rn, "wid": wid, "pid": pid, "vid": vid,
                "name": name, "sku": sku, "ptype": ptype, "unit": unit,
                "variant": variant, "lot": lot, "qty": qty,
                "min_stock": minimum_stock, "supplier": supplier, "rate": rate,
                "day": day, "remarks": remarks
            })
    finally:
        c.close()
    return rows, errors, warnings

# ===== SHARED QUERIES END =====

def excel_bytes(df):
    buffer=io.BytesIO()
    with pd.ExcelWriter(buffer,engine='openpyxl') as writer:
        df.to_excel(writer,index=False,sheet_name='Data')
        ws=writer.sheets['Data']
        ws.freeze_panes='A2'
        ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]:
            cell.font=Font(bold=True,color='FFFFFF')
            cell.fill=PatternFill('solid',fgColor='17324D')
        for col in ws.columns:
            letter=col[0].column_letter
            ws.column_dimensions[letter].width=min(45,max(16,max(len(str(c.value or '')) for c in list(col)[:150])+3))
    return buffer.getvalue()


def party_excel_tools(table, label):
    """Template, validated bulk import, and complete export for customers/suppliers."""
    cols = ['Name', 'Phone', 'Email', 'Address', 'NTN', 'STN']
    template = pd.DataFrame(columns=cols)
    st.markdown("""
    <style>
      /* High-contrast controls for the customer/supplier workspace */
      [data-testid="stMain"] [data-testid="stDownloadButton"] button {
        background: linear-gradient(135deg, #4F3068 0%, #0E8A8C 130%) !important; color: #FFFFFF !important;
        border: 0 !important; font-weight: 700 !important;
      }
      [data-testid="stMain"] [data-testid="stDownloadButton"] button p,
      [data-testid="stMain"] [data-testid="stDownloadButton"] button span {
        color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
      }
      [data-testid="stMain"] [data-testid="stFileUploader"] section {
        background: #FFFFFF !important; border: 1px dashed #93A4B8 !important;
        border-radius: 12px !important;
      }
      [data-testid="stMain"] [data-testid="stFileUploader"] section * {
        color: #243449 !important; -webkit-text-fill-color: #243449 !important;
      }
      [data-testid="stMain"] [data-testid="stTextInput"] input,
      [data-testid="stMain"] [data-testid="stTextArea"] textarea {
        background: #FFFFFF !important; color: #172033 !important;
        -webkit-text-fill-color: #172033 !important; border: 1px solid #CBD5E1 !important;
      }
      [data-testid="stMain"] .stFormSubmitButton button,
      [data-testid="stMain"] .stButton button {
        background: linear-gradient(135deg, #4F3068 0%, #0E8A8C 130%) !important; color: #FFFFFF !important;
        border: 0 !important; font-weight: 700 !important;
      }
      [data-testid="stMain"] .stFormSubmitButton button p,
      [data-testid="stMain"] .stButton button p {
        color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
      }
    </style>
    """, unsafe_allow_html=True)

    st.caption('Use the template to prepare records. Import adds new records; Export downloads all saved records, including archived entries.')
    a, b = st.columns(2, gap='medium')
    with a:
        st.download_button(
            f'Download {label} Excel Template', excel_bytes(template),
            f'{table}_template.xlsx',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True, key=f'{table}_template_download'
        )
    with b:
        existing = query(
            f"SELECT id ID,name Name,phone Phone,email Email,address Address,ntn NTN,stn STN,"
            f"CASE WHEN active=1 THEN 'Active' ELSE 'Archived' END Status "
            f"FROM {table} ORDER BY name"
        )
        st.download_button(
            f'Export All {label} Excel ({len(existing)})', excel_bytes(existing),
            f'{table}_all_records.xlsx',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            use_container_width=True, key=f'{table}_export_all'
        )

    st.markdown(f'**Import {label} from Excel**')
    uploaded = st.file_uploader(
        f'Choose {label} Excel file (.xlsx)', type=['xlsx'], key=f'{table}_upload'
    )
    if uploaded is not None:
        try:
            df = pd.read_excel(uploaded, dtype=str).fillna('')
            missing = [c for c in cols if c not in df.columns]
            if missing:
                st.error('Missing Excel columns: ' + ', '.join(missing))
            else:
                df = df[cols].copy()
                for col in cols:
                    df[col] = df[col].astype(str).str.strip()
                df = df[df['Name'] != ''].reset_index(drop=True)
                if df.empty:
                    st.warning('No valid rows found. Name is required.')
                else:
                    st.caption(f'{len(df)} records ready for validation and import.')
                    st.dataframe(df.head(25), hide_index=True, use_container_width=True)
                    if st.button(f'Import {len(df)} {label} Records', key=f'{table}_import_btn', type='primary', use_container_width=True):
                        c = conn()
                        try:
                            c.execute('BEGIN IMMEDIATE')
                            seen_names, seen_ntn, seen_stn = set(), set(), set()
                            for _, r in df.iterrows():
                                name, ntn, stn = r['Name'], r['NTN'], r['STN']
                                nk, tk, sk = name.casefold(), ntn.casefold(), stn.casefold()
                                if nk in seen_names:
                                    raise ValueError(f'Duplicate Name in Excel: {name}')
                                seen_names.add(nk)
                                if ntn:
                                    if tk in seen_ntn:
                                        raise ValueError(f'Duplicate NTN in Excel: {ntn}')
                                    seen_ntn.add(tk)
                                    if c.execute(f"SELECT 1 FROM {table} WHERE LOWER(TRIM(COALESCE(ntn, ''))) = LOWER(?) LIMIT 1", (ntn,)).fetchone():
                                        raise ValueError(f'NTN already exists: {ntn}')
                                if stn:
                                    if sk in seen_stn:
                                        raise ValueError(f'Duplicate STN in Excel: {stn}')
                                    seen_stn.add(sk)
                                    if c.execute(f"SELECT 1 FROM {table} WHERE LOWER(TRIM(COALESCE(stn, ''))) = LOWER(?) LIMIT 1", (stn,)).fetchone():
                                        raise ValueError(f'STN already exists: {stn}')
                                if c.execute(f'SELECT 1 FROM {table} WHERE LOWER(TRIM(name))=LOWER(?) LIMIT 1', (name,)).fetchone():
                                    raise ValueError(f'Name already exists: {name}')
                            for _, r in df.iterrows():
                                c.execute(
                                    f'INSERT INTO {table}(name,phone,email,address,ntn,stn) VALUES (?,?,?,?,?,?)',
                                    tuple(r[k] for k in cols)
                                )
                            c.commit()
                            log_action(f'{label} Bulk Imported', f'{len(df)} records imported from Excel')
                            st.success(f'Successfully imported {len(df)} {label} records.')
                            st.rerun()
                        except Exception as e:
                            c.rollback()
                            st.error(f'Import cancelled. No records were saved. Reason: {e}')
                        finally:
                            c.close()
        except Exception as e:
            st.error(f'Could not read Excel file: {e}')

# ---------- Login ----------
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False

if not st.session_state.logged_in:
    st.markdown("""
    <style>
        @keyframes bgShift { 0% {background-position:0% 50%;} 50% {background-position:100% 50%;} 100% {background-position:0% 50%;} }
        @keyframes orbA { 0%,100% {transform:translate(0,0) scale(1);} 50% {transform:translate(70px,50px) scale(1.15);} }
        @keyframes orbB { 0%,100% {transform:translate(0,0) scale(1);} 50% {transform:translate(-80px,-40px) scale(1.2);} }
        @keyframes floatLogo { 0%,100% {transform:translateY(0);} 50% {transform:translateY(-7px);} }
        @keyframes ring { 0% {box-shadow:0 0 0 0 rgba(45,181,167,.55);} 70% {box-shadow:0 0 0 20px rgba(45,181,167,0);} 100% {box-shadow:0 0 0 0 rgba(45,181,167,0);} }
        @keyframes cardIn { from {opacity:0; transform:translateY(30px) scale(.97);} to {opacity:1; transform:none;} }
        .stApp { background: linear-gradient(125deg,#1A0F26 0%,#2F1C40 40%,#0E4B52 70%,#1A0F26 100%) !important; background-size:300% 300% !important; animation:bgShift 18s ease infinite; }
        .stApp::before,.stApp::after { content:"";position:fixed;border-radius:50%;filter:blur(70px);opacity:.45;pointer-events:none;z-index:0; }
        .stApp::before { width:420px;height:420px;top:-120px;left:-100px;background:#6B4A8B;animation:orbA 14s ease-in-out infinite; }
        .stApp::after { width:380px;height:380px;bottom:-120px;right:-90px;background:#0E8A8C;animation:orbB 16s ease-in-out infinite; }
        [data-testid="stHeader"],[data-testid="stToolbar"] { display:none !important; }
        .block-container { padding-top:7vh !important;position:relative;z-index:1; }
        .login-brand { text-align:center;margin-bottom:22px; }
        .login-logo { width:78px;height:78px;margin:0 auto 16px;border-radius:22px;display:grid;place-items:center;font-size:2.2rem;background:linear-gradient(135deg,#0E8A8C,#2DB5A7);animation:floatLogo 4s ease-in-out infinite,ring 2.6s ease-out infinite; }
        .login-title { font-size:2rem;font-weight:800;letter-spacing:.06em;background:linear-gradient(90deg,#FFFFFF,#D9C8E6 60%,#5EEAD4);-webkit-background-clip:text;background-clip:text;-webkit-text-fill-color:transparent;color:transparent; }
        .login-sub { color:#9FB4CC;font-size:.95rem;margin-top:4px;letter-spacing:.04em; }
        div[data-testid="stForm"] { background:rgba(255,255,255,.96) !important;border:1px solid rgba(255,255,255,.35) !important;border-radius:22px !important;padding:1.6rem 1.5rem 1.4rem !important;box-shadow:0 30px 70px rgba(0,0,0,.45) !important;animation:cardIn .8s cubic-bezier(.2,.7,.2,1) .15s backwards; }
        [data-testid="stCaptionContainer"],[data-testid="stCaptionContainer"] p { color:#8FA6BF !important;text-align:center;font-size:.78rem; }
    </style>
    """, unsafe_allow_html=True)

    _, login_col, _ = st.columns([1, 1.15, 1])
    with login_col:
        st.markdown(
            "<div class='login-brand'><div class='login-logo'>🏢</div>"
            "<div class='login-title'>SHAFAY TEX</div>"
            "<div class='login-sub'>Stock Management System</div></div>",
            unsafe_allow_html=True,
        )

        user_count = int(query("SELECT COUNT(*) AS c FROM users").iloc[0]["c"])
        if user_count == 0:
            st.info("Initial setup: create your first Admin account. The old default login accounts are not used.")
            with st.form("first_admin_setup"):
                first_username = st.text_input("New Admin Username")
                first_password = st.text_input("New Admin Password", type="password")
                first_confirm = st.text_input("Confirm Password", type="password")
                create_first_admin = st.form_submit_button("Create Admin Account", use_container_width=True)
            if create_first_admin:
                clean_first_username = first_username.strip()
                if not clean_first_username or not first_password:
                    st.error("Username and password are required.")
                elif clean_first_username.lower() in ("admin", "lahore"):
                    st.error("Choose a new username, not one of the old default usernames.")
                elif len(first_password) < 8 or not any(ch.isalpha() for ch in first_password) or not any(ch.isdigit() for ch in first_password):
                    st.error("Password must be at least 8 characters and contain at least one letter and one number.")
                elif first_password != first_confirm:
                    st.error("Passwords do not match.")
                else:
                    try:
                        execute("INSERT INTO users(username,password,role,warehouse_id,active) VALUES (?,?,?,?,1)",
                                (clean_first_username, hash_password(first_password), "Admin", None))
                        st.session_state.logged_in = True
                        st.session_state.username = clean_first_username
                        st.session_state.role = "Admin"
                        st.session_state.warehouse_id = None
                        st.session_state.default_pw = False
                        st.success("Admin account created successfully.")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("That username already exists. Choose another username.")
        else:
            with st.form("login"):
                username = st.text_input("Username")
                password = st.text_input("Password", type="password")
                submitted = st.form_submit_button("Sign In", use_container_width=True)

            if submitted:
                clean_username = username.strip()
                u = query("SELECT * FROM users WHERE username=?", (clean_username,))
                if time.time() < st.session_state.get("login_locked_until", 0):
                    st.error("Too many failed attempts. Please wait a minute and try again.")
                elif not u.empty and verify_password(password, str(u.iloc[0]["password"])):
                    row = u.iloc[0]
                    if not int(row.get("active", 1)):
                        st.error("This account is inactive. Contact an Administrator.")
                    else:
                        st.session_state.logged_in = True
                        st.session_state.username = row["username"]
                        st.session_state.role = row["role"]
                        st.session_state.warehouse_id = None if pd.isna(row["warehouse_id"]) else int(row["warehouse_id"])
                        st.session_state.login_error_count = 0
                        st.session_state.default_pw = clean_username.lower() in ("admin", "lahore")
                        st.rerun()
                else:
                    st.session_state.login_error_count = st.session_state.get("login_error_count", 0) + 1
                    st.error("Invalid username or password.")
                    if st.session_state.login_error_count >= 5:
                        st.session_state.login_locked_until = time.time() + 60
                        st.session_state.login_error_count = 0

        st.caption("Secure access for authorised Shafay Tex team members. Contact your administrator if you need login assistance.")
    st.stop()

role = st.session_state.role
assigned_warehouse = st.session_state.warehouse_id

def valid_password(password):
    """Basic password policy for new/changed passwords."""
    return len(password) >= 8 and any(ch.isalpha() for ch in password) and any(ch.isdigit() for ch in password)

# ---------- Sidebar ----------
# Navigation values are unchanged; icons and grouping are added with CSS only.
def _goto(page):
    """Quick-action callback: jump to a page by updating the navigation radio."""
    st.session_state["nav_menu"] = page

_NAV_ICONS = {
    "Stock Report": "<path d='M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z'/><path d='M14 2v6h6'/><path d='M8 18v-4'/><path d='M12 18v-6'/><path d='M16 18v-2'/>",
    "Alerts": "<path d='M6 8a6 6 0 0 1 12 0c0 7 3 9 3 9H3s3-2 3-9'/><path d='M10.3 21a1.94 1.94 0 0 0 3.4 0'/>",
    "Dashboard": "<rect width='7' height='9' x='3' y='3' rx='1'/><rect width='7' height='5' x='14' y='3' rx='1'/><rect width='7' height='9' x='14' y='12' rx='1'/><rect width='7' height='5' x='3' y='16' rx='1'/>",
    "Stock In": "<path d='M12 17V3'/><path d='m6 11 6 6 6-6'/><path d='M19 21H5'/>",
    "Stock Out": "<path d='m18 9-6-6-6 6'/><path d='M12 3v14'/><path d='M5 21h14'/>",
    "Stock Transfer": "<path d='M8 3 4 7l4 4'/><path d='M4 7h16'/><path d='m16 21 4-4-4-4'/><path d='M20 17H4'/>",
    "Stock Adjustment": "<line x1='21' x2='14' y1='4' y2='4'/><line x1='10' x2='3' y1='4' y2='4'/><line x1='21' x2='12' y1='12' y2='12'/><line x1='8' x2='3' y1='12' y2='12'/><line x1='21' x2='16' y1='20' y2='20'/><line x1='12' x2='3' y1='20' y2='20'/><line x1='14' x2='14' y1='2' y2='6'/><line x1='8' x2='8' y1='10' y2='14'/><line x1='16' x2='16' y1='18' y2='22'/>",
    "Stock History": "<path d='M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8'/><path d='M3 3v5h5'/><path d='M12 7v5l4 2'/>",
    "Petty Cash": "<path d='M19 7V4a1 1 0 0 0-1-1H5a2 2 0 0 0 0 4h15a1 1 0 0 1 1 1v4h-3a2 2 0 0 0 0 4h3a1 1 0 0 0 1-1v-2a1 1 0 0 0-1-1'/><path d='M3 5v14a2 2 0 0 0 2 2h15a1 1 0 0 0 1-1v-4'/>",
    "Customers": "<path d='M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2'/><circle cx='9' cy='7' r='4'/><path d='M22 21v-2a4 4 0 0 0-3-3.87'/><path d='M16 3.13a4 4 0 0 1 0 7.75'/>",
    "Suppliers": "<path d='M14 18V6a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2v11a1 1 0 0 0 1 1h2'/><path d='M15 18H9'/><path d='M19 18h2a1 1 0 0 0 1-1v-3.65a1 1 0 0 0-.22-.624l-3.48-4.35A1 1 0 0 0 17.52 8H14'/><circle cx='17' cy='18' r='2'/><circle cx='7' cy='18' r='2'/>",
    "Reports": "<path d='M3 3v18h18'/><path d='M18 17V9'/><path d='M13 17V5'/><path d='M8 17v-3'/>",
    "Products": "<path d='m7.5 4.27 9 5.15'/><path d='M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z'/><path d='m3.3 7 8.7 5 8.7-5'/><path d='M12 22V12'/>",
    "Warehouses": "<path d='M22 8.35V20a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V8.35A2 2 0 0 1 3.26 6.5l8-3.2a2 2 0 0 1 1.48 0l8 3.2A2 2 0 0 1 22 8.35Z'/><path d='M6 18h12'/><path d='M6 14h12'/><rect width='12' height='12' x='6' y='10'/>",
    "Users": "<path d='M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2'/><circle cx='12' cy='7' r='4'/>",
    "Audit Log": "<path d='M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z'/><path d='m9 12 2 2 4-4'/>",
}
_NAV_GROUPS = {
    "Dashboard": 0,
    "Stock In": 1, "Stock Out": 1, "Stock Transfer": 1, "Stock Adjustment": 1, "Stock History": 1,
    "Stock Report": 2, "Alerts": 2, "Petty Cash": 2, "Customers": 2, "Suppliers": 2, "Reports": 2,
    "Products": 3, "Warehouses": 3, "Users": 3, "Audit Log": 3,
}

if role == "Admin":
    nav_items = ["Dashboard", "Stock In", "Stock Out", "Stock Transfer", "Stock Adjustment",
                 "Stock History", "Stock Report", "Petty Cash", "Customers", "Suppliers", "Reports",
                 "Products", "Warehouses", "Users", "Audit Log"]
else:
    nav_items = ["Dashboard", "Stock In", "Stock Out", "Stock Transfer",
                 "Stock History", "Stock Report", "Petty Cash", "Reports"]

_nav_css = []
for _i, _item in enumerate(nav_items, start=1):
    _svg = ("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' "
            "stroke-width='2' stroke-linecap='round' stroke-linejoin='round'>" + _NAV_ICONS[_item] + "</svg>")
    _uri = "data:image/svg+xml;utf8," + quote(_svg)
    _nav_css.append(
        f'[data-testid="stSidebar"] div[role="radiogroup"] label:nth-child({_i})::before'
        f'{{-webkit-mask-image:url("{_uri}");mask-image:url("{_uri}");}}'
    )
    if _i > 1 and _NAV_GROUPS[_item] != _NAV_GROUPS[nav_items[_i - 2]]:
        _nav_css.append(
            f'[data-testid="stSidebar"] div[role="radiogroup"] label:nth-child({_i}){{margin-top:.95rem;}}'
            f'[data-testid="stSidebar"] div[role="radiogroup"] label:nth-child({_i})::after'
            f'{{content:"";position:absolute;left:.65rem;right:.65rem;top:-.5rem;height:1px;background:rgba(255,255,255,.12);}}'
        )
st.markdown("<style>" + "".join(_nav_css) + "</style>", unsafe_allow_html=True)

_safe_user = html.escape(str(st.session_state.get("username", "User")))
_safe_role = html.escape(str(role))
_initial = html.escape((str(st.session_state.get("username", "U")).strip() or "U")[0].upper())
st.sidebar.markdown(
    f"""
    <div class="brand">
      <div class="brand-mark"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m7.5 4.27 9 5.15"/><path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/><path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/></svg></div>
      <div><div class="brand-name">SHAFAY TEX</div><div class="brand-sub">Stock Management</div></div>
    </div>
    <div class="user-chip">
      <div class="avatar">{_initial}</div>
      <div><div class="u-name">{_safe_user}</div><div class="u-role">{_safe_role}</div></div>
    </div>
    """,
    unsafe_allow_html=True,
)

menu = st.sidebar.radio("Navigation", nav_items, key="nav_menu", label_visibility="collapsed")

st.sidebar.divider()
if st.sidebar.button("Sign Out", use_container_width=True, key="sidebar_sign_out"):
    st.session_state.clear()
    st.rerun()


# ---------- Header ----------
warehouse_label = "All Warehouses" if role == "Admin" else query(
    "SELECT name FROM warehouses WHERE id=?", (assigned_warehouse,)
).iloc[0,0]

safe_username = html.escape(str(st.session_state.get("username", "User")))
safe_scope = html.escape(str(warehouse_label))
st.markdown(
    f"""
    <div class="page-head">
      <div>
        <div class="main-title">Stock Management <span class="crumb">/ {html.escape(menu)}</span></div>
        <div class="sub-title">Welcome back, <b>{safe_username}</b>. You are viewing {safe_scope}.</div>
      </div>
      <div class="date-chip">{date.today().strftime('%a, %d %b %Y')}</div>
    </div>
    """,
    unsafe_allow_html=True
)

_flash = st.session_state.pop("_flash", None)
if _flash:
    (st.success if _flash[0] == "ok" else st.error)(_flash[1])
if st.session_state.get("default_pw"):
    st.warning("This account still uses a default password. Ask an Administrator to change it on the Users page.")

# ---------- Dashboard Filters ----------
def filtered_date_range(label_prefix):
    c1, c2 = st.columns(2)
    start = c1.date_input(f"{label_prefix} From", value=date.today().replace(day=1), key=f"{label_prefix}_from")
    end = c2.date_input(f"{label_prefix} To", value=date.today(), key=f"{label_prefix}_to")
    return start, end


def style_status(df):
    """Colour the Status column (display only). Falls back to the plain table on any problem."""
    try:
        def _c(col):
            m = {
                "In Stock":     "background-color:rgba(30,158,106,.14);color:#14704A;font-weight:700",
                "Low Stock":    "background-color:rgba(224,160,48,.20);color:#8A5A00;font-weight:700",
                "Out of Stock": "background-color:rgba(214,69,61,.16);color:#A8281F;font-weight:700",
            }
            return [m.get(v, "") for v in col]
        fmt = {c: "{:,.0f}" for c in ["Current Stock", "Minimum Stock"] if c in df.columns}
        return df.style.apply(_c, subset=["Status"]).format(fmt)
    except Exception:
        return df

# ---------- Dashboard display helpers (visual only) ----------
TYPE_COLORS = {"IMPORT": "#0E8A8C", "TOOLING": "#E0A030", "LOCAL": "#6B4A8B"}

def type_color(name):
    return TYPE_COLORS.get(str(name).upper(), "#4F7CCB")

def legend_select(chart, field):
    """Click a legend entry to isolate that series. Needs Altair 5; silently skipped otherwise."""
    try:
        sel = alt.selection_point(fields=[field], bind="legend")
        return chart.add_params(sel).encode(opacity=alt.condition(sel, alt.value(1), alt.value(0.25)))
    except Exception:
        return chart

KPI_STRIP_TEMPLATE = r"""<!doctype html>
<html><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@500;600;700;800&display=swap">
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  html,body{background:transparent;font-family:'Plus Jakarta Sans',system-ui,-apple-system,'Segoe UI',sans-serif;color:#241B2E;overflow:hidden}
  .grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(176px,1fr));gap:14px;padding:6px 2px 20px}
  .card{position:relative;overflow:hidden;background:#fff;border:1px solid #E7E1EE;border-radius:16px;
    padding:14px 16px 13px;min-height:104px;
    box-shadow:0 1px 2px rgba(36,27,46,.05),0 8px 22px rgba(36,27,46,.06);
    transition:transform .16s ease-out,box-shadow .25s ease,border-color .25s ease;will-change:transform;
    animation:rise .55s cubic-bezier(.2,.7,.2,1) backwards;animation-delay:calc(var(--i)*70ms)}
  .card::before{content:"";position:absolute;left:0;right:0;top:0;height:3px;background:linear-gradient(90deg,var(--accent),transparent 85%)}
  .card::after{content:"";position:absolute;inset:0;pointer-events:none;opacity:0;transition:opacity .2s;
    background:radial-gradient(240px circle at var(--mx,50%) var(--my,0%),var(--tint),transparent 65%)}
  .card:hover{box-shadow:0 16px 34px rgba(36,27,46,.16);border-color:var(--accent)}
  .card:hover::after{opacity:1}
  .top{display:flex;align-items:center;justify-content:space-between;gap:8px}
  .label{font-size:.78rem;font-weight:600;color:#72697E}
  .ico{width:30px;height:30px;border-radius:9px;display:grid;place-items:center;background:var(--tint);color:var(--accent)}
  .val{font-size:1.72rem;font-weight:800;letter-spacing:-.02em;margin-top:9px;font-variant-numeric:tabular-nums}
  .note{font-size:.74rem;color:#8A8195;margin-top:3px}
  @keyframes rise{from{opacity:0;transform:translateY(14px) scale(.97)}to{opacity:1;transform:none}}
  @media (prefers-reduced-motion:reduce){.card{animation:none;transition:none}}
</style></head><body>
<div class="grid" id="grid"></div>
<script>
  const DATA = __DATA__;
  const COLS = __COLS__;
  const ICONS = {
    layers:'<path d="m12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83Z"/><path d="m22 17.65-9.17 4.16a2 2 0 0 1-1.66 0L2 17.65"/><path d="m22 12.65-9.17 4.16a2 2 0 0 1-1.66 0L2 12.65"/>',
    tag:'<path d="M4 9h16"/><path d="M4 15h16"/><path d="M10 3 8 21"/><path d="M16 3l-2 18"/>',
    warehouse:'<path d="M22 8.35V20a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V8.35A2 2 0 0 1 3.26 6.5l8-3.2a2 2 0 0 1 1.48 0l8 3.2A2 2 0 0 1 22 8.35Z"/><path d="M6 18h12"/><path d="M6 14h12"/><rect width="12" height="12" x="6" y="10"/>',
    box:'<path d="m7.5 4.27 9 5.15"/><path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/><path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/>',
    in:'<path d="M12 17V3"/><path d="m6 11 6 6 6-6"/><path d="M19 21H5"/>',
    out:'<path d="m18 9-6-6-6 6"/><path d="M12 3v14"/><path d="M5 21h14"/>',
    alert:'<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4"/><path d="M12 17h.01"/>',
    wallet:'<path d="M19 7V4a1 1 0 0 0-1-1H5a2 2 0 0 0 0 4h15a1 1 0 0 1 1 1v4h-3a2 2 0 0 0 0 4h3a1 1 0 0 0 1-1v-2a1 1 0 0 0-1-1"/><path d="M3 5v14a2 2 0 0 0 2 2h15a1 1 0 0 0 1-1v-4"/>'
  };
  const reduce = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const fine = window.matchMedia('(hover: hover) and (pointer: fine)').matches;
  const fmt = n => (n < 0 ? '-' : '') + Math.round(Math.abs(n)).toLocaleString('en-US');

  function countUp(el, target, prefix) {
    if (reduce || !target) { el.textContent = prefix + fmt(target); return; }
    const start = performance.now(), dur = 900;
    (function step(now) {
      const p = Math.min(1, (now - start) / dur), e = 1 - Math.pow(1 - p, 3);
      el.textContent = prefix + fmt(target * e);
      if (p < 1) requestAnimationFrame(step);
    })(start);
  }

  const grid = document.getElementById('grid');
  function layout() {
    grid.style.gridTemplateColumns = (COLS && window.innerWidth >= 820)
      ? 'repeat(' + COLS + ',minmax(0,1fr))' : 'repeat(auto-fit,minmax(176px,1fr))';
  }
  layout(); window.addEventListener('resize', layout);
  DATA.forEach((d, i) => {
    const card = document.createElement('div');
    card.className = 'card';
    card.style.setProperty('--i', i);
    card.style.setProperty('--accent', d.accent);
    card.style.setProperty('--tint', d.accent + '1F');

    const top = document.createElement('div'); top.className = 'top';
    const label = document.createElement('div'); label.className = 'label'; label.textContent = d.label;
    const ico = document.createElement('div'); ico.className = 'ico';
    ico.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' + (ICONS[d.icon] || '') + '</svg>';
    top.appendChild(label); top.appendChild(ico);

    const val = document.createElement('div'); val.className = 'val'; val.textContent = (d.prefix || '') + '0';
    const note = document.createElement('div'); note.className = 'note'; note.textContent = d.note || '';
    card.appendChild(top); card.appendChild(val); card.appendChild(note);
    grid.appendChild(card);

    setTimeout(() => countUp(val, Number(d.value) || 0, d.prefix || ''), reduce ? 0 : i * 70);

    if (fine && !reduce) {
      card.addEventListener('mousemove', e => {
        const r = card.getBoundingClientRect();
        const px = (e.clientX - r.left) / r.width, py = (e.clientY - r.top) / r.height;
        card.style.setProperty('--mx', (px * 100) + '%');
        card.style.setProperty('--my', (py * 100) + '%');
        card.style.transform = 'perspective(800px) translateY(-4px) rotateX(' + ((0.5 - py) * 9) + 'deg) rotateY(' + ((px - 0.5) * 11) + 'deg)';
      });
      card.addEventListener('mouseleave', () => { card.style.transform = ''; });
    }
  });

  function fit() {
    try {
      const f = window.frameElement;
      if (f) { f.style.height = (grid.offsetHeight + 4) + 'px'; }
    } catch (e) { /* cross-origin frame: keep the height set by Streamlit */ }
  }
  fit(); window.addEventListener('resize', fit); setTimeout(fit, 300);
</script></body></html>"""

def kpi_strip(items, height=140, cols=None):
    """Render the dashboard KPI row with animated counters and 3D hover tilt. Display only."""
    payload = json.dumps(items, default=float).replace("</", "<\\/")
    html_doc = KPI_STRIP_TEMPLATE.replace("__DATA__", payload).replace("__COLS__", str(int(cols) if cols else 0))
    components.html(html_doc, height=height)


# ---------- Chart helpers (display only) ----------
CHART_AXIS = dict(labelColor='#72697E', titleColor='#72697E', gridColor='#ECE7F1', domain=False, gridDash=[3, 3])


def bar_h(df, label, value, color="#0E8A8C", row_h=30, min_h=110):
    """Horizontal bar chart of `value` by `label`, largest first."""
    chart = alt.Chart(df).mark_bar(cornerRadiusEnd=5, size=16, color=color).encode(
        y=alt.Y(f"{label}:N", sort="-x", title=None, axis=alt.Axis(labelLimit=170)),
        x=alt.X(f"{value}:Q", title=None),
        tooltip=[alt.Tooltip(f"{label}:N", title="Name"), alt.Tooltip(f"{value}:Q", format=",.0f")],
    ).properties(height=max(min_h, row_h * len(df))).configure_view(stroke=None).configure_axis(**CHART_AXIS)
    st.altair_chart(chart, use_container_width=True)


def panel(title, note=""):
    """Open a bordered card with the standard panel heading."""
    box = st.container(border=True)
    span = f"<span>{html.escape(note)}</span>" if note else ""
    box.markdown(f"<div class='panel-title'>{html.escape(title)}{span}</div>", unsafe_allow_html=True)
    return box


def scope_chip(label, value):
    return (f"<div class='scope-chip'><span>{html.escape(label)}</span>"
            f"<b>{html.escape(str(value))}</b></div>")


# ---------- Dashboard ----------
if menu == "Dashboard":
    today = date.today()

    # ---- Alerts strip: always visible at the top of the first page (live from the database) ----
    _ap = monitored(product_wh_stock(None))
    _a_out = int((_ap["qty"] <= 0).sum())
    _a_low = int(((_ap["qty"] > 0) & (_ap["qty"] <= _ap["min_stock"])).sum())
    _a_pend = len(transfer_rows(status="PENDING"))
    _a_loan = pending_loan_count(None if role == "Admin" else assigned_warehouse)
    _accent = "#D6453D" if _a_out else ("#D9822B" if (_a_low or _a_pend) else "#1E9E6A")

    # Single notification bell. Details open directly on the Dashboard.
    _notification_count = _a_out + _a_low + _a_pend + _a_loan

    if "_show_dashboard_notifications" not in st.session_state:
        st.session_state["_show_dashboard_notifications"] = False

    def _toggle_dashboard_notifications():
        st.session_state["_show_dashboard_notifications"] = not st.session_state.get(
            "_show_dashboard_notifications", False
        )

    _notify_col = st.columns([1, 8])[0]
    _notify_col.button(
        f"🔔  {_notification_count}",
        help="Show or hide notifications",
        on_click=_toggle_dashboard_notifications,
        key="dash_alerts_btn",
        use_container_width=True
    )

    if st.session_state.get("_show_dashboard_notifications", False):
        st.markdown("### 🔔 Notifications")
        _notification_cols = st.columns(4)

        with _notification_cols[0]:
            with st.container(border=True):
                st.markdown(f"**Out of Stock ({_a_out})**")
                _out_details = _ap[_ap["qty"] <= 0]
                if _out_details.empty:
                    st.success("No out-of-stock items.")
                else:
                    st.dataframe(
                        _out_details[["warehouse", "product", "sku", "qty", "unit"]],
                        hide_index=True, use_container_width=True
                    )

        with _notification_cols[1]:
            with st.container(border=True):
                st.markdown(f"**Low Stock ({_a_low})**")
                _low_details = _ap[
                    (_ap["qty"] > 0) & (_ap["qty"] <= _ap["min_stock"])
                ]
                if _low_details.empty:
                    st.success("No low-stock items.")
                else:
                    st.dataframe(
                        _low_details[["warehouse", "product", "sku", "qty", "min_stock", "unit"]],
                        hide_index=True, use_container_width=True
                    )

        with _notification_cols[2]:
            with st.container(border=True):
                st.markdown(f"**Pending Transfers ({_a_pend})**")
                _pending_details = transfer_rows(status="PENDING")
                if _pending_details.empty:
                    st.success("No pending transfers.")
                else:
                    st.dataframe(
                        _pending_details, hide_index=True, use_container_width=True
                    )

        with _notification_cols[3]:
            with st.container(border=True):
                st.markdown(f"**Pending Loan Approvals ({_a_loan})**")
                if _a_loan == 0:
                    st.success("No pending loan requests.")
                else:
                    _lp = loan_request_rows(None, None if role == "Admin" else assigned_warehouse, "PENDING")
                    st.dataframe(_lp[["ID", "Date", "Party", "Product", "Entry", "Quantity", "Requested_By"]],
                                 hide_index=True, use_container_width=True)

    prod_df = query("SELECT id, name, sku, product_type FROM products WHERE active=1 ORDER BY name")
    var_df = query("SELECT product_id, variant_code FROM product_variants ORDER BY variant_code")

    st.markdown("""
    <style>
      [data-testid="stMain"] button[data-baseweb="tab"] { font-weight:700; font-size:.92rem; padding:.6rem 1.1rem; }
      .dash-note { color:#72697E; font-size:.8rem; margin:-.2rem 0 .6rem; }
      /* keep the page steady while filters refresh (no grey-out flash) */
      div[data-stale="true"], [data-testid="stMain"] [data-stale="true"] { opacity: 1 !important; transition: none !important; }
      .loan-total { display:inline-block; padding:.15rem .6rem; border-radius:999px; font-weight:800; font-size:.8rem; }
      .loan-total.recv { background:rgba(14,138,140,.12); color:#0A6567; }
      .loan-total.pay { background:rgba(217,130,43,.15); color:#9A5A12; }
    </style>
    """, unsafe_allow_html=True)

    # ---- Filters: Warehouse (Admin) / Month / Product ----
    def _reset_dash_filters():
        for _k in [k for k in st.session_state.keys() if str(k).startswith("dash_f_")]:
            del st.session_state[_k]

    month_opts = {"All Time": None}
    _y, _m = today.year, today.month
    for _ in range(12):
        month_opts[date(_y, _m, 1).strftime("%B %Y")] = date(_y, _m, 1)
        _m -= 1
        if _m == 0:
            _m, _y = 12, _y - 1

    sel_type, sel_var = "All Types", "All Variants"
    with st.container(border=True):
        if role == "Admin":
            f1, f2, f3, f4 = st.columns([1.25, 1.0, 1.7, 0.6])
            _whs = query("SELECT id, name FROM warehouses ORDER BY name")
            _wh_map = {str(r["name"]): int(r["id"]) for _, r in _whs.iterrows()}
            wh_pick = f1.selectbox("Warehouse", ["All Warehouses"] + list(_wh_map), key="dash_f_wh")
            dash_wid = None if wh_pick == "All Warehouses" else _wh_map[wh_pick]
        else:
            f2, f3, f4 = st.columns([1.0, 1.7, 0.6])
            f1 = None
            dash_wid = assigned_warehouse                # warehouse users stay pinned to their own
            wh_pick = warehouse_label
        mo_pick = f2.selectbox("Month", list(month_opts), index=1, key="dash_f_month")
        _plist = prod_df if dash_wid is None else assigned_products(dash_wid)
        pr_map = {"All Products": None}
        for _, r in _plist.iterrows():
            pr_map[f"{r['name']} | {r['sku']}"] = int(r["id"])
        pr_pick = f3.selectbox("Product", list(pr_map), key=f"dash_f_prod_{dash_wid}")
        dash_pid = pr_map[pr_pick]
        f4.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        f4.button("Reset", on_click=_reset_dash_filters, key="dash_reset_btn", use_container_width=True)

    _mo = month_opts[mo_pick]
    if _mo is None:
        _first = query("SELECT MIN(tx_date) d FROM stock_transactions").iloc[0, 0]
        try:
            d_from = datetime.strptime(str(_first)[:10], "%Y-%m-%d").date()
        except (ValueError, TypeError):
            d_from = today.replace(day=1)
        d_to, period_label = today, "All time"
    else:
        d_from = _mo
        d_to = (_mo.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
        period_label = mo_pick
    scope_name = "All warehouses" if dash_wid is None else str(wh_pick)
    wh_total = len(query("SELECT id FROM warehouses")) if role == "Admin" else 1

    # ---- Data (all from the database; Warehouse Users are pinned to their own warehouse) ----
    mv_type = None if sel_type == "All Types" else sel_type
    mv_var = None if sel_var == "All Variants" else sel_var
    lots = lot_stock(dash_wid)
    prod = monitored(product_wh_stock(dash_wid))
    if sel_type != "All Types":
        lots, prod = lots[lots["type"] == sel_type], prod[prod["type"] == sel_type]
    if dash_pid is not None:
        lots, prod = lots[lots["product_id"] == dash_pid], prod[prod["product_id"] == dash_pid]
    if mv_var:
        lots = lots[lots["variant"].astype(str) == mv_var]
    lots = add_lot_status(lots)

    period_mv = movement_rows(d_from.isoformat(), d_to.isoformat(), dash_wid, dash_pid, mv_type, mv_var)
    in_period = float(period_mv.loc[period_mv["Movement"] == "IN", "Quantity"].sum())
    out_period = float(period_mv.loc[period_mv["Movement"] == "OUT", "Quantity"].sum())
    low_df = prod[(prod["qty"] > 0) & (prod["qty"] <= prod["min_stock"])]
    out_df = prod[prod["qty"] <= 0]
    total_products = lots["product_id"].nunique() if mv_var else prod["product_id"].nunique()

    # ---- Product loan balances ----
    # Admin sees every warehouse; a Warehouse User only sees loan entries made in their own warehouse.
    # due     = loan we GAVE that is still to come back to us  (given - returned to us)
    # payable = loan we RECEIVED that we still have to return  (received - returned by us)
    loan_wid = dash_wid          # Admin: selected warehouse (or all); Warehouse User: own warehouse

    def loan_summary(party_type):
        tbl = "customers" if party_type == "CUSTOMER" else "suppliers"
        df = query(f"""
            SELECT p.id party_id, p.name Party, pr.id product_id, pr.name Product, pr.sku SKU, pr.unit Unit,
                   COALESCE(SUM(CASE WHEN l.entry_type='GIVEN' THEN l.quantity END),0) given,
                   COALESCE(SUM(CASE WHEN l.entry_type='RETURN_IN' THEN l.quantity END),0) ret_in,
                   COALESCE(SUM(CASE WHEN l.entry_type='RECEIVED' THEN l.quantity END),0) received,
                   COALESCE(SUM(CASE WHEN l.entry_type='RETURN_OUT' THEN l.quantity END),0) ret_out
            FROM product_loans l
            JOIN {tbl} p ON p.id=l.party_id
            JOIN products pr ON pr.id=l.product_id
            WHERE l.party_type=? AND (? IS NULL OR l.warehouse_id=?) AND (? IS NULL OR l.product_id=?)
            GROUP BY p.id, pr.id ORDER BY p.name, pr.name
        """, (party_type, loan_wid, loan_wid, dash_pid, dash_pid))
        df["due"] = df["given"] - df["ret_in"]
        df["payable"] = df["received"] - df["ret_out"]
        return df

    cust_loans, supp_loans = loan_summary("CUSTOMER"), loan_summary("SUPPLIER")
    to_receive = float(cust_loans["due"].sum() + supp_loans["due"].sum())
    to_pay = float(cust_loans["payable"].sum() + supp_loans["payable"].sum())
    n_recv = (cust_loans.loc[cust_loans["due"] > 0.004, "party_id"].nunique()
              + supp_loans.loc[supp_loans["due"] > 0.004, "party_id"].nunique())
    n_pay = (cust_loans.loc[cust_loans["payable"] > 0.004, "party_id"].nunique()
             + supp_loans.loc[supp_loans["payable"] > 0.004, "party_id"].nunique())
    total_stock_value = float(lots["value"].sum())       # quantity on hand x product unit value

    kpis = [
        {"label": "Total products", "value": total_products, "note": f"Active, {scope_name.lower()}", "accent": "#4F3068", "icon": "box"},
        {"label": "Total stock quantity", "value": lots["qty"].sum(), "note": "Units on hand", "accent": "#0E8A8C", "icon": "layers"},
        {"label": "Total Stock Value" if role == "Admin" else "Stock Value", "value": total_stock_value, "prefix": "PKR ",
         "note": f"{scope_name}, stock on hand",
         "accent": "#4F7CCB", "icon": "wallet"},
        {"label": "Stock in", "value": in_period, "note": f"Units received, {period_label}", "accent": "#1E9E6A", "icon": "in"},
        {"label": "Stock out", "value": out_period, "note": f"Units issued, {period_label}", "accent": "#D9822B", "icon": "out"},
        {"label": "Low stock items", "value": len(low_df), "note": "At/below minimum", "accent": "#E0A030", "icon": "alert"},
        {"label": "Out of stock items", "value": len(out_df), "note": "At or below zero", "accent": "#D6453D", "icon": "alert"},
        {"label": "Loan Given", "value": to_receive, "note": f"Units to get back ({n_recv} parties)", "accent": "#0E8A8C", "icon": "out"},
        {"label": "Loan Received", "value": to_pay, "note": f"Units to return ({n_pay} parties)", "accent": "#D9822B", "icon": "in"},
    ]
    # 9 cards: 5 on the first row, 4 on the second (same for Admin and Warehouse User).
    kpi_strip(kpis, height=285, cols=5)
    st.caption("Stock quantity, stock value, low/out-of-stock and loan balances show the current position. "
               "Stock in / out and the charts follow the selected month.")
    if mv_var:
        st.caption("Low / out-of-stock counts are product-level (the minimum level belongs to the product, not a variant).")

    _tabs = st.tabs(["Overview", "Customer Loan", "Supplier Loan", "Product List", "Stock Details"])
    t_over, t_cust, t_supp, t_prodlist, t_details = _tabs

    # =====================================================================
    # OVERVIEW
    # =====================================================================
    with t_over:
        c1, c2, c3 = st.columns([1.5, 1, 1], gap="medium")
        with c1:
            with panel("Stock in vs stock out", f"{d_from:%d %b} - {d_to:%d %b %Y}"):
                rng = movement_rows(d_from.isoformat(), d_to.isoformat(), dash_wid, dash_pid, mv_type, mv_var)
                rng = rng[rng["Movement"].isin(["IN", "OUT"])].copy()
                if rng.empty:
                    st.info("No stock movements in this date range.")
                else:
                    by_month = (d_to - d_from).days > 62
                    rng["Period"] = rng["Date"].astype(str).str[:7 if by_month else 10]
                    g = rng.groupby(["Period", "Movement"], as_index=False)["Quantity"].sum()
                    _ang = 0 if g["Period"].nunique() <= 6 else -45
                    enc = dict(
                        x=alt.X("Period:N", title=None, sort="ascending", axis=alt.Axis(labelAngle=_ang)),
                        y=alt.Y("Quantity:Q", title=None),
                        color=alt.Color("Movement:N", title=None, scale=alt.Scale(domain=["IN", "OUT"], range=["#0E8A8C", "#E08A2E"])),
                        tooltip=["Period:N", "Movement:N", alt.Tooltip("Quantity:Q", format=",.0f")],
                    )
                    try:
                        enc["xOffset"] = alt.XOffset("Movement:N")   # side-by-side bars (Altair 5)
                    except AttributeError:
                        pass
                    st.altair_chart(alt.Chart(g).mark_bar(cornerRadiusEnd=3).encode(**enc).properties(height=240)
                                    .configure_view(stroke=None).configure_axis(**CHART_AXIS)
                                    .configure_legend(orient="top", labelColor="#241B2E"), use_container_width=True)
        with c2:
            if role == "Admin":
                with panel("Warehouse-wise stock value", "Units and value (PKR)"):
                    all_wh = query("SELECT name warehouse FROM warehouses ORDER BY name")
                    gw = lots.groupby("warehouse", as_index=False).agg(Units=("qty", "sum"), Value=("value", "sum"))
                    wtab = all_wh.merge(gw, on="warehouse", how="left").fillna({"Units": 0.0, "Value": 0.0})
                    wtab = wtab.rename(columns={"warehouse": "Warehouse", "Value": "Stock Value (PKR)"})
                    wtab = pd.concat([wtab, pd.DataFrame([{"Warehouse": "Total", "Units": wtab["Units"].sum(),
                                                           "Stock Value (PKR)": wtab["Stock Value (PKR)"].sum()}])],
                                     ignore_index=True)
                    st.dataframe(wtab.style.format({"Units": "{:,.0f}", "Stock Value (PKR)": "{:,.0f}"}),
                                 use_container_width=True, hide_index=True, height=min(260, 45 + 36 * len(wtab)))
                    if total_stock_value <= 0 and lots["qty"].sum() > 0:
                        st.caption("Stock value is 0 because the products have no Unit Value (rate). Set it on the Products page.")
            else:
                with panel("Needs attention", "Low and out of stock"):
                    attn = pd.concat([out_df, low_df]).drop_duplicates(subset=["product_id"]) if (len(out_df) or len(low_df)) else out_df
                    if attn.empty:
                        st.markdown("<div class='empty-note'>All stock levels are healthy.</div>", unsafe_allow_html=True)
                    else:
                        attn = attn.assign(Status=[stock_status(q, m) for q, m in zip(attn["qty"], attn["min_stock"])])
                        attn = attn.rename(columns={"product": "Product", "qty": "Stock", "min_stock": "Min", "unit": "Unit"})
                        st.dataframe(style_status(attn[["Product", "Stock", "Min", "Unit", "Status"]]),
                                     use_container_width=True, hide_index=True, height=240)
        with c3:
            with panel("Product-wise stock", "Share of units"):
                by_prod = lots.groupby("product", as_index=False)["qty"].sum().sort_values("qty", ascending=False)
                by_prod = by_prod[by_prod["qty"] > 0]
                if by_prod.empty:
                    st.markdown("<div class='empty-note'>No stock on hand for these filters.</div>", unsafe_allow_html=True)
                else:
                    top = by_prod.head(6).copy()
                    rest = by_prod["qty"].iloc[6:].sum()
                    if rest > 0:
                        top = pd.concat([top, pd.DataFrame([{"product": "Others", "qty": rest}])], ignore_index=True)
                    donut = alt.Chart(top).mark_arc(innerRadius=48, outerRadius=82, cornerRadius=5, padAngle=0.02).encode(
                        theta=alt.Theta("qty:Q"),
                        color=alt.Color("product:N", legend=alt.Legend(orient="bottom", title=None, labelLimit=110, columns=2),
                                        scale=alt.Scale(range=["#4F3068", "#0E8A8C", "#E0A030", "#6B4A8B", "#4F7CCB", "#1E9E6A", "#9AA5B1"])),
                        tooltip=["product:N", alt.Tooltip("qty:Q", format=",.0f", title="Units")],
                    ).properties(height=250).configure_view(stroke=None)
                    st.altair_chart(donut, use_container_width=True)

        with st.expander("More charts (monthly movement, variants, top 10 products)"):
            c4, c5, c6 = st.columns([1.5, 1, 1], gap="medium")
            with c4:
                with panel("Monthly stock movement", "Last 12 months"):
                    m, y = today.month - 11, today.year
                    while m <= 0:
                        m, y = m + 12, y - 1
                    mon = movement_rows(date(y, m, 1).isoformat(), today.isoformat(), dash_wid, dash_pid, mv_type, mv_var)
                    mon = mon[mon["Movement"].isin(["IN", "OUT"])].copy()
                    if mon.empty:
                        st.info("No stock movements in the last 12 months.")
                    else:
                        mon["Month"] = mon["Date"].astype(str).str[:7]
                        g = mon.groupby(["Month", "Movement"], as_index=False)["Quantity"].sum()
                        line = alt.Chart(g).mark_line(point=alt.OverlayMarkDef(size=55, filled=True), strokeWidth=3, interpolate="monotone").encode(
                            x=alt.X("Month:N", title=None, sort="ascending"), y=alt.Y("Quantity:Q", title=None),
                            color=alt.Color("Movement:N", title=None, scale=alt.Scale(domain=["IN", "OUT"], range=["#0E8A8C", "#E08A2E"])),
                            tooltip=["Month:N", "Movement:N", alt.Tooltip("Quantity:Q", format=",.0f")],
                        ).properties(height=210)
                        st.altair_chart(legend_select(line, "Movement").configure_view(stroke=None).configure_axis(**CHART_AXIS)
                                        .configure_legend(orient="top", labelColor="#241B2E"), use_container_width=True)
            with c5:
                with panel("Variant-wise stock", "Top 8 variants"):
                    vv = lots.assign(Name=lots["product"] + " / " + lots["variant"].astype(str)).groupby("Name", as_index=False)["qty"].sum()
                    vv = vv[vv["qty"] > 0].sort_values("qty", ascending=False).head(8).rename(columns={"qty": "Units"})
                    if vv.empty:
                        st.markdown("<div class='empty-note'>No variant stock for these filters.</div>", unsafe_allow_html=True)
                    else:
                        bar_h(vv, "Name", "Units", color="#6B4A8B", row_h=26, min_h=100)
            with c6:
                with panel("Top 10 products", "By stock quantity"):
                    tp = by_prod.head(10).rename(columns={"product": "Name", "qty": "Units"}) if not by_prod.empty else by_prod
                    if tp.empty:
                        st.markdown("<div class='empty-note'>No stock on hand for these filters.</div>", unsafe_allow_html=True)
                    else:
                        bar_h(tp, "Name", "Units", color="#4F3068", row_h=22, min_h=100)

    # =====================================================================
    # LOANS (Admin only)
    # =====================================================================
    def render_loan_requests(p_key, ptype):
        pl = ptype.lower()
        reqs = loan_request_rows(p_key, None if role == "Admin" else assigned_warehouse)
        pend = reqs[reqs["Status"] == "PENDING"]
        done_reqs = reqs[reqs["Status"] != "PENDING"].head(50)
        title = (f"Pending {pl} loan approvals ({len(pend)})" if role == "Admin"
                 else f"Your {pl} loan requests ({len(pend)} pending)")
        with st.expander(title, expanded=len(pend) > 0):
            if pend.empty:
                st.success("No pending loan requests.")
            else:
                st.dataframe(pend[["ID", "Date", "Party", "Product", "Warehouse", "Variant", "Lot", "Entry", "Quantity",
                                   "Unit", "Requested_By", "Requested_At", "Remarks"]].style.format({"Quantity": "{:,.0f}"}),
                             hide_index=True, use_container_width=True)
            if role == "Admin" and not pend.empty:
                choices = {f"#{int(r['ID'])} | {r['Party']} | {r['Entry']} | {r['Product']} x {float(r['Quantity']):,.0f} | by {r['Requested_By']}": int(r["ID"])
                           for _, r in pend.iterrows()}
                chosen = st.selectbox("Select pending request", list(choices), key=f"lr_sel_{p_key}")
                rid = choices[chosen]
                reason = st.text_input("Rejection reason (required only when rejecting)", key=f"lr_reason_{p_key}_{rid}")
                ok = st.checkbox("I confirm this action on the selected request", key=f"lr_ok_{p_key}_{rid}")
                a, b = st.columns(2)
                if a.button("Approve & Post Stock", type="primary", use_container_width=True, key=f"lr_app_{p_key}_{rid}"):
                    if not ok:
                        st.error("Tick the confirmation box first.")
                    else:
                        try:
                            ref_no, k_ = approve_loan_request(rid, st.session_state.username)
                        except Exception as e:
                            st.error(str(e))
                        else:
                            flash_rerun(f"Approved. Stock {k_} posted. Reference: {ref_no}")
                if b.button("Reject Request", use_container_width=True, key=f"lr_rej_{p_key}_{rid}"):
                    if not ok:
                        st.error("Tick the confirmation box first.")
                    elif not reason.strip():
                        st.error("Please enter a rejection reason.")
                    else:
                        try:
                            reject_loan_request(rid, st.session_state.username, reason)
                        except Exception as e:
                            st.error(str(e))
                        else:
                            flash_rerun("Request rejected; stock unchanged.")
            if not done_reqs.empty:
                st.markdown("**Reviewed requests**")
                st.dataframe(done_reqs[["ID", "Date", "Party", "Product", "Entry", "Quantity", "Status", "Requested_By",
                                        "Reviewed_By", "Reviewed_At", "Review_Notes", "Reference"]],
                             hide_index=True, use_container_width=True, height=min(300, 60 + 35 * len(done_reqs)))

    def render_loan_tab(p_key):
        is_c = p_key == "CUSTOMER"
        ptype = "Customer" if is_c else "Supplier"
        pl = ptype.lower()
        summary = cust_loans if is_c else supp_loans

        st.markdown(
            f"<span class='loan-total recv'>Loan given - to get back: {summary['due'].sum():,.0f} units</span> &nbsp; "
            f"<span class='loan-total pay'>Loan received - to return: {summary['payable'].sum():,.0f} units</span>",
            unsafe_allow_html=True)

        with st.expander(f"New {pl} loan entry", expanded=False):
            if role == "Admin":
                st.caption("Stock updates automatically: product given out leaves your inventory, product received is added to it.")
            else:
                st.caption("Your entry is sent to Admin for approval. Stock does NOT change until the Admin approves it.")
            p_tbl = "customers" if is_c else "suppliers"
            parties = query(f"SELECT id, name FROM {p_tbl} WHERE active=1 ORDER BY name")
            loan_whs = (query("SELECT id, name FROM warehouses ORDER BY name") if role == "Admin"
                        else query("SELECT id, name FROM warehouses WHERE id=?", (assigned_warehouse,)))
            if parties.empty:
                st.info(f"No {pl}s found. Add one on the {ptype}s page first.")
            elif loan_whs.empty:
                st.info("Create a warehouse first.")
            else:
                entry_opts = {
                    f"We gave loan to {pl} (stock out)": "GIVEN",
                    f"We received loan from {pl} (stock in)": "RECEIVED",
                    f"{ptype} returned our loan (stock in)": "RETURN_IN",
                    f"We returned {pl}'s loan (stock out)": "RETURN_OUT",
                }
                what = st.selectbox("Entry", list(entry_opts), key=f"ln_entry_{p_key}")
                etype = entry_opts[what]
                kind = "OUT" if etype in ("GIVEN", "RETURN_OUT") else "IN"
                st.markdown(f"**Stock effect:** {'OUT - quantity is deducted from the selected lot' if kind == 'OUT' else 'IN - quantity is added to the selected lot'}")

                lw_map = {str(r["name"]): int(r["id"]) for _, r in loan_whs.iterrows()}
                if role == "Admin":
                    lw_name = st.selectbox("Warehouse", list(lw_map), key=f"ln_wh_{p_key}")
                else:
                    lw_name = list(lw_map)[0]
                    st.text_input("Warehouse", value=lw_name, disabled=True, key=f"ln_wh_locked_{p_key}")
                l_wid = lw_map[lw_name]
                l_prods = assigned_products(l_wid)
                if l_prods.empty:
                    st.info("No products assigned to this warehouse. Assign them in Products first.")
                else:
                    lp_map = {f"{r['name']} | {r['sku']} | {r['product_type']}": int(r["id"]) for _, r in l_prods.iterrows()}
                    lp_label = st.selectbox("Product", list(lp_map), key=f"ln_p_{p_key}_{l_wid}")
                    l_pid = lp_map[lp_label]
                    l_prow = l_prods[l_prods["id"] == l_pid].iloc[0]
                    l_vid = product_variant_selector(l_pid, f"ln_v_{p_key}_{l_wid}_{l_pid}")
                    if l_vid is not None:
                        l_lots = warehouse_lots(l_wid, l_pid, l_vid)
                        l_lid, l_lot_no = None, None
                        if kind == "IN":
                            opts = ["+ Create New Lot"] + [f"{r['lot_number']} - {float(r['balance']):g} {l_prow['unit']}" for _, r in l_lots.iterrows()]
                            ch = st.selectbox("Lot Number", opts, key=f"ln_lot_{p_key}_{kind}_{l_wid}_{l_pid}_{l_vid}")
                            if ch == "+ Create New Lot":
                                l_lot_no = st.text_input("New Lot Number *", placeholder="e.g. LOT-001", key=f"ln_newlot_{p_key}_{l_wid}_{l_pid}_{l_vid}")
                            else:
                                _row = l_lots.iloc[opts.index(ch) - 1]
                                l_lid, l_lot_no = int(_row["id"]), str(_row["lot_number"])
                        elif l_lots.empty:
                            st.info("No lots exist for this variant in this warehouse, so there is nothing to give out.")
                        else:
                            opts = {f"{r['lot_number']} - {float(r['balance']):g} {l_prow['unit']}": int(r["id"]) for _, r in l_lots.iterrows()}
                            ch = st.selectbox("Lot Number", list(opts), key=f"ln_lot_{p_key}_{kind}_{l_wid}_{l_pid}_{l_vid}")
                            l_lid = opts[ch]
                            l_lot_no = str(l_lots.loc[l_lots["id"] == l_lid, "lot_number"].iloc[0])
                        if kind == "IN" or l_lid is not None:
                            l_avail = inv.lot_balance(DB, l_lid) if l_lid is not None else 0
                            st.metric("Selected Lot Available", f"{l_avail:g} {l_prow['unit']}")
                            pmap_l = {f"{r['name']} | ID {int(r['id'])}": (int(r["id"]), str(r["name"])) for _, r in parties.iterrows()}
                            with st.form(f"loan_form_{p_key}_{etype}", clear_on_submit=True):
                                a, b = st.columns(2)
                                who = a.selectbox(ptype, list(pmap_l))
                                l_date = b.date_input("Date", value=today)
                                c, d = st.columns(2)
                                l_qty = c.number_input(f"Quantity ({l_prow['unit']})", min_value=1, step=1)
                                l_note = d.text_input("Remarks (optional)")
                                st.caption("A reference number is generated automatically when you save.")
                                l_ok = st.checkbox("I confirm the party, warehouse, product, variant, lot and quantity are correct")
                                l_save = st.form_submit_button("Save entry" if role == "Admin" else "Submit for Admin Approval",
                                                           use_container_width=True, type="primary")
                            if l_save:
                                pid_l, party_name = pmap_l[who]
                                row_l = summary[(summary["party_id"] == pid_l) & (summary["product_id"] == l_pid)]
                                due_now = float(row_l["due"].iloc[0]) if not row_l.empty else 0.0
                                payable_now = float(row_l["payable"].iloc[0]) if not row_l.empty else 0.0
                                if kind == "IN" and l_lid is None and not str(l_lot_no or "").strip():
                                    st.error("New Lot Number is required.")
                                elif not l_ok:
                                    st.error("Please tick the confirmation box before saving.")
                                elif kind == "OUT" and l_qty > l_avail:
                                    st.error(f"Not enough stock. Available in this lot: {l_avail:g} {l_prow['unit']}. Negative stock is not allowed.")
                                elif etype == "RETURN_IN" and l_qty > due_now + 0.004:
                                    st.error(f"Return quantity ({l_qty:,.0f}) is more than the loan given and still due ({due_now:,.0f}) for this product.")
                                elif etype == "RETURN_OUT" and l_qty > payable_now + 0.004:
                                    st.error(f"Return quantity ({l_qty:,.0f}) is more than the loan received and still payable ({payable_now:,.0f}) for this product.")
                                else:
                                    _rec = dict(loan_date=l_date.isoformat(), party_type=p_key, party_id=pid_l,
                                                product_id=l_pid, entry_type=etype, quantity=float(l_qty),
                                                unit=str(l_prow["unit"]), warehouse_id=l_wid, variant_id=l_vid,
                                                lot_id=l_lid, lot_number=l_lot_no, entry_label=what, note=l_note.strip())
                                    if role == "Admin":
                                        try:
                                            ref_no, _k = post_loan_entry(_rec, st.session_state.username, st.session_state.username)
                                            log_action("Product Loan Entry", f"{p_key} {party_name} {etype} {lp_label} x {l_qty:,.0f} ({kind}) {ref_no}")
                                        except Exception as e:
                                            st.error(str(e))
                                        else:
                                            flash_rerun(f"Product loan saved and stock {kind} posted. Reference: {ref_no}")
                                    else:
                                        try:
                                            req_id = submit_loan_request(_rec, st.session_state.username)
                                            log_action("Loan Request Submitted", f"#{req_id} {p_key} {party_name} {etype} {lp_label} x {l_qty:,.0f} ({kind})")
                                        except Exception as e:
                                            st.error(str(e))
                                        else:
                                            flash_rerun(f"Loan request #{req_id} sent to Admin for approval. Stock is unchanged until it is approved.")

        render_loan_requests(p_key, ptype)

        st.markdown(f"##### {ptype} loan ledger")
        ledger = query("""
            SELECT l.loan_date Date, COALESCE(c.name, s.name, '(deleted)') Party,
                   COALESCE(pr.name,'(deleted)') Product,
                   COALESCE(w.name,'') Warehouse, COALESCE(v.variant_code,'') Variant, COALESCE(l.lot_number,'') Lot,
                   CASE l.entry_type WHEN 'GIVEN' THEN 'Loan given (stock out)'
                        WHEN 'RECEIVED' THEN 'Loan received (stock in)'
                        WHEN 'RETURN_IN' THEN 'Returned to us (stock in)'
                        WHEN 'RETURN_OUT' THEN 'Returned by us (stock out)' ELSE l.entry_type END Entry,
                   l.quantity Quantity, COALESCE(l.unit,'') Unit,
                   COALESCE(l.stock_ref, l.reference_no, '') Reference, COALESCE(l.remarks,'') Remarks
            FROM product_loans l
            LEFT JOIN customers c ON l.party_type='CUSTOMER' AND c.id=l.party_id
            LEFT JOIN suppliers s ON l.party_type='SUPPLIER' AND s.id=l.party_id
            LEFT JOIN products pr ON pr.id=l.product_id
            LEFT JOIN warehouses w ON w.id=l.warehouse_id
            LEFT JOIN product_variants v ON v.id=l.variant_id
            WHERE l.party_type=? AND (? IS NULL OR l.warehouse_id=?) AND (? IS NULL OR l.product_id=?)
            ORDER BY l.loan_date DESC, l.id DESC
        """, (p_key, loan_wid, loan_wid, dash_pid, dash_pid))
        led_party = st.selectbox(f"Filter by {pl}", ["All"] + sorted(ledger["Party"].unique().tolist()),
                                 key=f"loan_led_party_{p_key}")
        if led_party != "All":
            ledger = ledger[ledger["Party"] == led_party]
            pb = summary[summary["Party"] == led_party]
            if not pb.empty:
                st.markdown(f"**{led_party} - balance by product**")
                pb = pb.rename(columns={"given": "Loan Given", "ret_in": "Returned to us", "due": "Still Due From Them",
                                        "received": "Loan Received", "ret_out": "Returned by us", "payable": "Still Payable By Us"})
                cols_pb = ["Product", "SKU", "Loan Given", "Returned to us", "Still Due From Them",
                           "Loan Received", "Returned by us", "Still Payable By Us", "Unit"]
                st.dataframe(pb[cols_pb].style.format({c: "{:,.0f}" for c in cols_pb[2:8]}),
                             use_container_width=True, hide_index=True, height=min(300, 60 + 35 * len(pb)))
        if ledger.empty:
            st.info("No entries yet.")
        else:
            st.dataframe(ledger.style.format({"Quantity": "{:,.0f}"}), use_container_width=True, hide_index=True, height=300)
            st.caption("Only approved entries appear in this ledger. To correct a wrong entry, post the opposite entry or use Stock Adjustment, so stock stays consistent.")

    with t_cust:
        render_loan_tab("CUSTOMER")
    with t_supp:
        render_loan_tab("SUPPLIER")

    # =====================================================================
    # PRODUCT LIST
    # =====================================================================
    with t_prodlist:
        plist = query("SELECT id product_id, name Product, sku SKU, product_type Type, unit Unit, min_stock, unit_cost "
                      "FROM products WHERE active=1 ORDER BY name")
        if dash_wid is not None:
            plist = plist[plist["product_id"].isin(product_wh_stock(dash_wid)["product_id"])]
        if sel_type != "All Types":
            plist = plist[plist["Type"] == sel_type]
        if dash_pid is not None:
            plist = plist[plist["product_id"] == dash_pid]
        agg = lots.groupby("product_id").agg(qty=("qty", "sum"), Variants=("variant_id", "nunique"),
                                             Lots=("lot_id", "nunique"), value=("value", "sum")).reset_index()
        plist = plist.merge(agg, on="product_id", how="left")
        for _c in ("qty", "Variants", "Lots", "value"):
            plist[_c] = plist[_c].fillna(0)
        plist["min_stock"] = pd.to_numeric(plist["min_stock"], errors="coerce").fillna(0.0)
        plist["Status"] = [stock_status(q, m) for q, m in zip(plist["qty"], plist["min_stock"])]
        plist = plist.rename(columns={"qty": "Current Stock", "min_stock": "Minimum Stock"})
        plist["Variants"], plist["Lots"] = plist["Variants"].astype(int), plist["Lots"].astype(int)
        plist["Stock Value (PKR)"] = plist["value"].round(0)
        plist = plist[["Product", "SKU", "Type", "Variants", "Lots", "Current Stock", "Unit", "Minimum Stock",
                       "Status", "Stock Value (PKR)"]]

        ps1, ps2 = st.columns([2, 1], gap="small")
        p_search = ps1.text_input("Search product", placeholder="Name, SKU or type", key="dash_plist_search",
                                  label_visibility="collapsed")
        ps2.markdown(f"<div class='dash-note' style='text-align:right;margin-top:.55rem'>"
                     f"<b>{len(plist)}</b> products in the list</div>", unsafe_allow_html=True)
        if p_search.strip():
            plist = plist[plist.astype(str).apply(lambda col: col.str.contains(p_search.strip(), case=False, na=False, regex=False)).any(axis=1)]
        if plist.empty:
            st.info("No products found.")
        else:
            try:
                styled = style_status(plist)
                if hasattr(styled, "format"):
                    styled = styled.format({"Stock Value (PKR)": "{:,.0f}"})
            except Exception:
                styled = plist
            st.dataframe(styled, use_container_width=True, hide_index=True, height=440)
            report_downloads(plist, "product_list", "dash_plist")

    # =====================================================================
    # STOCK DETAILS (existing detail tables, unchanged)
    # =====================================================================
    with t_details:
        t_stock, t_low, t_out, t_tx, t_tr, t_cash = st.tabs([
            f"Stock overview ({len(lots)})", f"Low stock ({len(low_df)})", f"Out of stock ({len(out_df)})",
            "Recent transactions", "Recent transfers", "Petty cash"])

        def _alert_table(df):
            view = df.rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU", "type": "Type",
                                      "qty": "Current Stock", "unit": "Unit", "min_stock": "Minimum Stock", "status": "Status"})
            return view[["Warehouse", "Product", "SKU", "Type", "Current Stock", "Unit", "Minimum Stock", "Status"]]

        with t_stock:
            if lots.empty:
                st.info("No lots found for the selected filters.")
            else:
                view = lots.rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU", "type": "Type",
                                            "variant": "Variant", "lot": "Lot", "qty": "Current Stock", "unit": "Unit",
                                            "min_stock": "Minimum Stock", "status": "Status"})
                st.dataframe(style_status(view[["Warehouse", "Product", "SKU", "Type", "Variant", "Lot", "Current Stock",
                                                "Unit", "Minimum Stock", "Status"]]),
                             use_container_width=True, hide_index=True, height=320)
        with t_low:
            if low_df.empty:
                st.success("No products are below their minimum stock level.")
            else:
                st.dataframe(style_status(_alert_table(low_df)), use_container_width=True, hide_index=True, height=300)
        with t_out:
            if out_df.empty:
                st.success("No products are out of stock.")
            else:
                st.dataframe(style_status(_alert_table(out_df)), use_container_width=True, hide_index=True, height=300)
        with t_tx:
            recent_tx = movement_rows(None, None, dash_wid, dash_pid, mv_type, mv_var, limit=40)
            if recent_tx.empty:
                st.info("No stock activity yet. Record a Stock In to see it here.")
            else:
                st.dataframe(recent_tx.drop(columns=["Remarks"]), use_container_width=True, hide_index=True, height=300)
        with t_tr:
            recent_tr = transfer_rows(limit=25, warehouse_id=dash_wid)
            if recent_tr.empty:
                st.info("No warehouse transfers yet.")
            else:
                st.dataframe(recent_tr, use_container_width=True, hide_index=True, height=300)
        with t_cash:
            petty_where, petty_params = "", []
            if dash_wid is not None:
                petty_where, petty_params = " WHERE pc.warehouse_id=?", [dash_wid]
            petty_summary = query(f"""
                SELECT w.name Warehouse,
                       COALESCE(SUM(CASE WHEN pc.tx_type='FUND' THEN pc.amount ELSE 0 END),0) Cash_Given,
                       COALESCE(SUM(CASE WHEN pc.tx_type='EXPENSE' THEN pc.amount ELSE 0 END),0) Cash_Used,
                       COALESCE(SUM(CASE WHEN pc.tx_type='FUND' THEN pc.amount ELSE -pc.amount END),0) Balance
                FROM warehouses w LEFT JOIN petty_cash pc ON pc.warehouse_id=w.id
                {petty_where} GROUP BY w.id ORDER BY w.name
            """, petty_params)
            if not petty_summary.empty:
                petty_summary = petty_summary.rename(columns={"Cash_Given": "Cash Given", "Cash_Used": "Cash Used", "Balance": "Remaining Balance"})
                for _c in ["Cash Given", "Cash Used", "Remaining Balance"]:
                    petty_summary[_c] = petty_summary[_c].map(lambda x: f"PKR {x:,.0f}")
                st.dataframe(petty_summary, use_container_width=True, hide_index=True)
            else:
                st.info("No petty cash records found.")


# ---------- Stock Report ----------
elif menu == "Stock Report":
    st.subheader("📊 Stock Report")
    st.caption("Available quantity for every Warehouse + Product + Variant + Lot. Variants and lots are never merged.")
    base = add_lot_status(lot_stock(None))
    if base.empty:
        st.info("No lots registered yet. Create a product with its first variant and lot, then record a Stock In.")
    else:
        with st.container(border=True):
            r1 = st.columns(4)
            if role == "Admin":
                f_wh = r1[0].selectbox("Warehouse", ["All Warehouses"] + sorted(base["warehouse"].unique().tolist()), key="sr_wh")
            else:
                f_wh = "All Warehouses"
                r1[0].markdown("<div style='height:1.7rem'></div>" + scope_chip("Warehouse", warehouse_label), unsafe_allow_html=True)
            f_prod = r1[1].selectbox("Product Name", ["All Products"] + sorted(base["product"].unique().tolist()), key="sr_prod")
            f_sku = r1[2].selectbox("Product SKU", ["All SKUs"] + sorted(base["sku"].astype(str).unique().tolist()), key="sr_sku")
            f_type = r1[3].selectbox("Product Type", ["All Types"] + sorted(base["type"].unique().tolist()), key="sr_type")
            r2 = st.columns(4)
            f_var = r2[0].selectbox("Variant Number", ["All Variants"] + sorted(base["variant"].astype(str).unique().tolist()), key="sr_var")
            f_lot = r2[1].selectbox("Lot Number", ["All Lots"] + sorted(base["lot"].astype(str).unique().tolist()), key="sr_lot")
            f_status = r2[2].selectbox("Stock Status", ["All", "In Stock", "Low Stock", "Out of Stock"], key="sr_status")
            f_search = r2[3].text_input("Search", placeholder="Product, SKU, variant, lot, warehouse...", key="sr_search")
            # Keep the useful zero-stock filter; remove manual sort and pagination controls.
            hide_zero = st.checkbox("Hide zero-stock lots", key="sr_hide0")

        df = base
        if f_wh != "All Warehouses":
            df = df[df["warehouse"] == f_wh]
        if f_prod != "All Products":
            df = df[df["product"] == f_prod]
        if f_sku != "All SKUs":
            df = df[df["sku"].astype(str) == f_sku]
        if f_type != "All Types":
            df = df[df["type"] == f_type]
        if f_var != "All Variants":
            df = df[df["variant"].astype(str) == f_var]
        if f_lot != "All Lots":
            df = df[df["lot"].astype(str) == f_lot]
        if f_status != "All":
            df = df[df["status"] == f_status]
        if hide_zero:
            df = df[df["qty"] > 0]
        if f_search.strip():
            hay = (df["product"].astype(str) + " " + df["sku"].astype(str) + " " + df["warehouse"].astype(str) + " "
                   + df["variant"].astype(str) + " " + df["lot"].astype(str)).str.lower()
            df = df[hay.str.contains(f_search.strip().lower(), regex=False)]

        disp = df.rename(columns={"product": "Product Name", "sku": "SKU", "warehouse": "Warehouse",
                                  "variant": "Variant Number", "lot": "Lot Number", "qty": "Available Quantity",
                                  "unit": "Unit", "status": "Status"})
        disp = disp[["Product Name", "SKU", "Warehouse", "Variant Number", "Lot Number",
                     "Available Quantity", "Unit", "Status"]]
        # Default report order: Product, Warehouse, Variant, then Lot.
        disp = disp.sort_values(
            ["Product Name", "Warehouse", "Variant Number", "Lot Number"],
            ascending=True,
            kind="mergesort"
        )

        m1, m2, m3 = st.columns(3)
        m1.metric("Lots shown", f"{len(disp):,}")
        m2.metric("Total quantity", f"{disp['Available Quantity'].sum():,.0f}")
        m3.metric("Out-of-stock lots", f"{int((disp['Status'] == 'Out of Stock').sum()):,}")

        if disp.empty:
            st.info("No lots match the selected filters.")
        else:
            st.dataframe(style_status(disp), use_container_width=True, hide_index=True,
                         column_config={"Available Quantity": st.column_config.NumberColumn(format="%.2f")})
            st.caption(f"Showing all {len(disp):,} rows matching the selected filters.")

            e1, e2, e3 = st.columns([1, 1.15, 1])
            e1.download_button("Export Excel", excel_bytes(disp), "stock_report.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True, key="sr_xlsx")

            # Simple bulk import for the stock already physically present in the warehouse.
            with e2.popover("Import Excel", use_container_width=True):
                st.caption(
                    "Upload your warehouse stock list. New Product SKUs, Product Names, Variants and Suppliers "
                    "will be created automatically if they do not already exist."
                )
                st.download_button(
                    "Download Stock Excel Template",
                    stock_in_template_bytes(),
                    "stock_import_template_v2.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="sr_stock_template"
                )
                st.divider()
                imported_stock_file = st.file_uploader(
                    "Choose your Stock Excel file",
                    type=["xlsx"],
                    key="sr_import_file",
                    help="Fill all required columns. New products, variants and suppliers are allowed."
                )

            printable = print_html("Stock Report", disp, f"{len(disp):,} lot(s).")
            e3.download_button("Download printable report", printable.encode("utf-8"), "stock_report_print.html",
                               "text/html", use_container_width=True, key="sr_print_dl")

            if imported_stock_file is not None:
                try:
                    import_df = pd.read_excel(imported_stock_file, dtype=str).fillna("")
                    import_required = [
                        "Warehouse", "Product_Name", "Product_SKU", "Product_Type", "Unit",
                        "Variant", "Lot_Number", "Quantity", "Date", "Minimum_Stock",
                        "Supplier", "Remarks"
                    ]
                    if "Rate_Per_Unit" not in import_df.columns:      # older template without a rate column
                        import_df["Rate_Per_Unit"] = ""
                    missing = sorted(set(import_required) - set(import_df.columns))
                    if missing:
                        st.error(
                            "Your Excel file is missing these required columns: "
                            + ", ".join(missing)
                            + ". Download the Stock Excel Template above and use that format."
                        )
                    else:
                        import_df = import_df[import_required + ["Rate_Per_Unit"]]
                        import_df = import_df[import_df["Product_SKU"].str.strip() != ""]
                        import_rows, import_errors, import_warnings = validate_stock_in_df(
                            import_df, scope_wid=assigned_warehouse, is_admin=(role == "Admin")
                        )
                        st.markdown("#### Import Preview")
                        st.dataframe(import_df.head(50), hide_index=True, use_container_width=True)
                        ic1, ic2, ic3, ic4 = st.columns(4)
                        ic1.metric("Rows in file", len(import_df))
                        ic2.metric("Valid rows", len(import_rows))
                        ic3.metric("Errors", len(import_errors))
                        ic4.metric("Value of this import",
                                   f"PKR {sum(x['qty'] * x['rate'] for x in import_rows if x.get('rate')):,.0f}")
                        if import_errors:
                            st.error("Import blocked. Fix all errors; no stock has been saved.")
                            st.dataframe(pd.DataFrame(import_errors), hide_index=True, use_container_width=True)
                        else:
                            proceed = True
                            if import_warnings:
                                st.warning("Possible duplicate stock rows found. Review before importing.")
                                st.dataframe(pd.DataFrame(import_warnings), hide_index=True, use_container_width=True)
                                proceed = st.checkbox(
                                    "I checked the duplicate warnings and still want to continue",
                                    key="sr_import_stockin_dups"
                                )
                            st.info(
                                "On confirmation, quantities will be added to the selected warehouse lots. "
                                "Supplier and Date will be saved in Stock History, and Minimum Stock will "
                                "be updated for each product. Where a Rate_Per_Unit is given, the product's "
                                "rate is updated (weighted average) so Stock Value stays correct."
                            )
                            if st.button(
                                f"Confirm Import: {len(import_rows)} rows",
                                disabled=(not import_rows or not proceed),
                                key="sr_confirm_stockin_import",
                                type="primary"
                            ):
                                db = conn()
                                try:
                                    db.execute("BEGIN IMMEDIATE")
                                    # Create missing products, variants and suppliers automatically.
                                    created_products = {}
                                    created_variants = {}
                                    for item in import_rows:
                                        if item["sku"].casefold() in created_products:
                                            item["pid"] = created_products[item["sku"].casefold()]
                                        elif item["pid"] is None:
                                            cur = db.execute(
                                                """INSERT INTO products
                                                   (name,sku,product_type,unit,min_stock,unit_cost,active)
                                                   VALUES (?,?,?,?,?,0,1)""",
                                                (item["name"], item["sku"], item["ptype"],
                                                 item["unit"], item["min_stock"])
                                            )
                                            item["pid"] = int(cur.lastrowid)
                                            created_products[item["sku"].casefold()] = item["pid"]
                                        else:
                                            db.execute(
                                                "UPDATE products SET min_stock=? WHERE id=?",
                                                (item["min_stock"], item["pid"])
                                            )
                                            created_products[item["sku"].casefold()] = item["pid"]

                                        db.execute(
                                            """INSERT OR IGNORE INTO warehouse_products
                                               (warehouse_id,product_id,active) VALUES (?,?,1)""",
                                            (item["wid"], item["pid"])
                                        )

                                        variant_key = (item["sku"].casefold(), item["variant"].casefold())
                                        if variant_key in created_variants:
                                            item["vid"] = created_variants[variant_key]
                                        elif item["vid"] is None:
                                            cur = db.execute(
                                                "INSERT INTO product_variants(product_id,variant_code) VALUES (?,?)",
                                                (item["pid"], item["variant"])
                                            )
                                            item["vid"] = int(cur.lastrowid)
                                            created_variants[variant_key] = item["vid"]
                                        else:
                                            created_variants[variant_key] = item["vid"]

                                        supplier_row = db.execute(
                                            "SELECT id FROM suppliers WHERE name=? COLLATE NOCASE AND active=1",
                                            (item["supplier"],)
                                        ).fetchone()
                                        if supplier_row is None:
                                            db.execute(
                                                "INSERT INTO suppliers(name,active) VALUES (?,1)",
                                                (item["supplier"],)
                                            )

                                    for item in import_rows:
                                        if item.get("rate"):
                                            db.execute("UPDATE products SET unit_cost=? WHERE id=?",
                                                       (calc_wavg_rate(db, item["pid"], item["qty"], item["rate"]), item["pid"]))
                                        lot_id = inv._get_or_create_lot(
                                            db, item["wid"], item["pid"], item["vid"], item["lot"]
                                        )
                                        inv._post(
                                            db, item["wid"], item["pid"], item["vid"], lot_id, "IN",
                                            item["qty"], item["unit"], item["supplier"], item["lot"],
                                            "Initial Stock Excel Import" + (
                                                f" | {item['remarks']}" if item["remarks"] else ""
                                            ),
                                            item["day"]
                                        )
                                        inv._audit(
                                            db, st.session_state.username, "Excel Initial Stock Import",
                                            f"Row {item['row']}; {item['sku']}/{item['variant']}/{item['lot']}; "
                                            f"Qty {item['qty']:g}; Rate {item['rate'] or 0:g}; Min {item['min_stock']:g}; Supplier {item['supplier']}"
                                        )
                                    db.commit()
                                    flash_rerun(
                                        f"Successfully imported {len(import_rows)} stock rows."
                                    )
                                except Exception as ex:
                                    db.rollback()
                                    st.error(f"Import cancelled; no rows saved: {ex}")
                                finally:
                                    db.close()
                except Exception as ex:
                    st.error(f"Could not read Excel file: {ex}")

            with st.expander("Print preview"):
                components.html(printable, height=520, scrolling=True)


# ---------- Alerts ----------
elif menu == "Alerts":
    st.subheader("🔔 Alerts")
    st.caption("Your notifications are listed below. Open a notification category to see its details.")
    a_prod = monitored(product_wh_stock(None))
    a_out = a_prod[a_prod["qty"] <= 0]
    a_low = a_prod[(a_prod["qty"] > 0) & (a_prod["qty"] <= a_prod["min_stock"])].copy()
    a_low["Shortfall"] = a_low["min_stock"] - a_low["qty"]
    a_pending = transfer_rows(status="PENDING")

    threshold = st.number_input("Flag stock adjustments of at least (units) as unusual", min_value=1.0, value=50.0,
                                step=10.0, key="alert_adj_threshold")
    adj_from = (date.today() - timedelta(days=60)).isoformat()
    adj = adjustment_rows(adj_from, date.today().isoformat())
    unusual = adj[pd.to_numeric(adj["Quantity"], errors="coerce").abs() >= threshold] if not adj.empty else adj

    a_loan_pending = loan_request_rows(None, None if role == "Admin" else assigned_warehouse, "PENDING")
    notification_total = len(a_out) + len(a_low) + len(a_pending) + len(unusual) + len(a_loan_pending)
    st.metric("Active Notifications", notification_total)
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Out of stock", len(a_out))
    k2.metric("Low / below minimum", len(a_low))
    k3.metric("Pending transfers", len(a_pending))
    k4.metric("Unusual adjustments", len(unusual))

    def _stock_alert_table(df, extra=()):
        view = df.rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU", "type": "Type",
                                  "qty": "Current Stock", "unit": "Unit", "min_stock": "Minimum Stock", "status": "Status"})
        return view[["Warehouse", "Product", "SKU", "Type", "Current Stock", "Unit", "Minimum Stock", *extra, "Status"]]

    with st.expander(f"Out of stock ({len(a_out)})", expanded=len(a_out) > 0):
        if a_out.empty:
            st.success("Nothing is out of stock.")
        else:
            st.dataframe(style_status(_stock_alert_table(a_out)), hide_index=True, use_container_width=True)
    with st.expander(f"Low stock / below minimum level ({len(a_low)})", expanded=len(a_low) > 0):
        if a_low.empty:
            st.success("All tracked products are above their minimum level.")
        else:
            st.dataframe(style_status(_stock_alert_table(a_low.sort_values("Shortfall", ascending=False), ("Shortfall",))),
                         hide_index=True, use_container_width=True)
    pend_title = "Pending transfer approvals" if role == "Admin" else "Your pending transfer requests"
    with st.expander(f"{pend_title} ({len(a_pending)})", expanded=len(a_pending) > 0):
        if a_pending.empty:
            st.success("No pending transfer requests.")
        else:
            a_pending = a_pending.copy()
            a_pending["Age (days)"] = (pd.Timestamp(date.today()) - pd.to_datetime(a_pending["Date"], errors="coerce")).dt.days
            st.dataframe(a_pending, hide_index=True, use_container_width=True)
            if role == "Admin":
                st.button("Open Stock Transfer to review", on_click=_goto, args=("Stock Transfer",), key="alert_goto_transfer")
    loan_pend_title = "Pending loan approvals" if role == "Admin" else "Your pending loan requests"
    with st.expander(f"{loan_pend_title} ({len(a_loan_pending)})", expanded=len(a_loan_pending) > 0):
        if a_loan_pending.empty:
            st.success("No pending loan requests.")
        else:
            st.dataframe(a_loan_pending[["ID", "Date", "Party", "Product", "Warehouse", "Entry", "Quantity", "Unit", "Requested_By", "Requested_At"]],
                         hide_index=True, use_container_width=True)
            if role == "Admin":
                st.button("Open Dashboard to review loans", on_click=_goto, args=("Dashboard",), key="alert_goto_loans")
    with st.expander(f"Unusual stock adjustments, last 60 days ({len(unusual)})", expanded=len(unusual) > 0):
        if unusual.empty:
            st.success("No adjustments at or above the threshold.")
        else:
            st.dataframe(unusual, hide_index=True, use_container_width=True)
    if role == "Admin":
        with st.expander("Recent adjustment audit entries"):
            aud = query("SELECT log_time Time, username User, action Action, details Details FROM audit_log "
                        "WHERE LOWER(action) LIKE '%adjust%' ORDER BY id DESC LIMIT 25")
            if aud.empty:
                st.caption("No adjustment entries in the audit log.")
            else:
                st.dataframe(aud, hide_index=True, use_container_width=True)


# ---------- Stock Transfer ----------
elif menu == "Stock Transfer":
    st.subheader('🔄 Stock Transfer Requests')
    st.caption('Requests do not change inventory. Only Admin approval posts Stock Out and Stock In together.')
    whs=query('SELECT id,name FROM warehouses ORDER BY name')
    wmap={str(r['name']):int(r['id']) for _,r in whs.iterrows()}
    if len(wmap)<2:
        st.warning('Create at least two warehouses.')
    else:
        if role=='Admin':
            src_name=st.selectbox('From Warehouse',list(wmap),key='transfer_src')
        else:
            src_name=warehouse_label
            st.text_input('From Warehouse',src_name,disabled=True)
        src=wmap[src_name]
        dst_name=st.selectbox('To Warehouse',[n for n in wmap if n!=src_name],key='transfer_dst')
        dst=wmap[dst_name]
        products=assigned_products(src)
        if products.empty:
            st.info('No products assigned to source warehouse.')
        else:
            pmap={f"{r['name']} | {r['sku']}":int(r['id']) for _,r in products.iterrows()}
            plabel=st.selectbox('Product',list(pmap),key=f'transfer_p_{src}')
            pid=pmap[plabel]
            prow=products[products['id']==pid].iloc[0]
            vid=product_variant_selector(pid,f'transfer_v_{src}_{pid}')
            if vid is not None:
                lots=warehouse_lots(src,pid,vid)
                if lots.empty:
                    st.info('No lots exist for this product and variant in the source warehouse.')
                else:
                    lmap={f"{r['lot_number']} — {float(r['balance']):g} {prow['unit']}":int(r['id']) for _,r in lots.iterrows()}
                    selected_lot=st.selectbox('Lot Number (zero-stock lots remain visible)',list(lmap),key=f'transfer_l_{src}_{pid}_{vid}')
                    lid=lmap[selected_lot]
                    available=inv.lot_balance(DB,lid)
                    st.info(f'Available in selected lot at {src_name}: **{available:g} {prow["unit"]}**')
                    with st.form('transfer_request_form',clear_on_submit=True):
                        qty=st.number_input('Transfer Quantity',min_value=1,step=1)
                        remarks=st.text_input('Remarks')
                        send=st.form_submit_button('Submit for Admin Approval',use_container_width=True)
                    if send:
                        try:
                            request_id=inv.request_transfer(DB,from_warehouse_id=src,to_warehouse_id=dst,
                                product_id=pid,variant_id=vid,lot_id=lid,quantity=qty,unit=str(prow['unit']),
                                reference=str(lots.loc[lots['id']==lid,'lot_number'].iloc[0]),remarks=remarks,actor=st.session_state.username)
                            flash_rerun(f'Transfer request #{request_id} submitted. Stock is unchanged until approval.')
                        except Exception as e: st.error(str(e))

    st.markdown('### Transfer Request History')
    where='' if role=='Admin' else ' WHERE tr.from_warehouse_id=? OR tr.to_warehouse_id=?'
    params=() if role=='Admin' else (assigned_warehouse,assigned_warehouse)
    requests=query(f"""SELECT tr.id ID,tr.tx_date Date,wf.name From_Warehouse,wt.name To_Warehouse,
        p.name Product,v.variant_code Variant,l.lot_number Lot,tr.quantity Quantity,tr.unit Unit,
        l.lot_number Lot_Number,tr.status Status,tr.requested_by Requested_By,
        tr.reviewed_by Reviewed_By,tr.reviewed_at Reviewed_At,tr.review_notes Review_Notes
        FROM stock_transfers tr JOIN warehouses wf ON wf.id=tr.from_warehouse_id
        JOIN warehouses wt ON wt.id=tr.to_warehouse_id JOIN products p ON p.id=tr.product_id
        LEFT JOIN product_variants v ON v.id=tr.variant_id
        LEFT JOIN inventory_lots l ON l.id=tr.from_lot_id
        {where} ORDER BY tr.id DESC""",params)
    st.dataframe(requests,hide_index=True,use_container_width=True)
    if role=='Admin':
        st.markdown('### Admin Approval Center')
        pending=query("""SELECT tr.id,tr.quantity,tr.unit,
            wf.name From_Warehouse,wt.name To_Warehouse,p.name Product,
            v.variant_code Variant,l.lot_number Lot,tr.requested_by Requested_By
            FROM stock_transfers tr JOIN warehouses wf ON wf.id=tr.from_warehouse_id
            JOIN warehouses wt ON wt.id=tr.to_warehouse_id JOIN products p ON p.id=tr.product_id
            JOIN product_variants v ON v.id=tr.variant_id JOIN inventory_lots l ON l.id=tr.from_lot_id
            WHERE tr.status='PENDING' ORDER BY tr.id""")
        if pending.empty:
            st.success('No pending transfer requests.')
        else:
            st.dataframe(pending,hide_index=True,use_container_width=True)
            choices={f"#{int(r['id'])} | {r['From_Warehouse']} → {r['To_Warehouse']} | {r['Product']} / {r['Variant']} / {r['Lot']}":int(r['id']) for _,r in pending.iterrows()}
            chosen=st.selectbox('Select Pending Request',list(choices))
            transfer_id=choices[chosen]
            reason=st.text_input('Rejection Reason (required only when rejecting)',key=f'reject_reason_{transfer_id}')
            confirm_ok=st.checkbox('I confirm this action on the selected request',key=f'transfer_confirm_{transfer_id}')
            a,b=st.columns(2)
            if a.button('Approve & Post Stock',type='primary',use_container_width=True):
                if not confirm_ok: st.error('Tick the confirmation box first.')
                else:
                    try:
                        inv.review_transfer(DB,transfer_id,approve=True,actor=st.session_state.username)
                        flash_rerun('Approved. Stock Out and Stock In posted atomically.')
                    except Exception as e: st.error(str(e))
            if b.button('Reject Request',use_container_width=True):
                if not confirm_ok: st.error('Tick the confirmation box first.')
                else:
                    try:
                        inv.review_transfer(DB,transfer_id,approve=False,actor=st.session_state.username,reason=reason)
                        flash_rerun('Request rejected; stock unchanged.')
                    except Exception as e: st.error(str(e))


# ---------- Stock In / Out ----------
elif menu in ['Stock In','Stock Out']:
    kind='IN' if menu=='Stock In' else 'OUT'
    st.subheader('📦 '+menu)
    st.caption('Stock is tracked by the exact Warehouse + Product + Variant + Lot Number combination.')
    whs=query('SELECT id,name FROM warehouses ORDER BY name')
    wmap={str(r['name']):int(r['id']) for _,r in whs.iterrows()}
    if not wmap: st.warning('Create a warehouse first.')
    else:
        if role=='Admin': wh_name=st.selectbox('Warehouse',list(wmap),key=f'{kind}_wh')
        else:
            wh_name=warehouse_label
            st.text_input('Warehouse',wh_name,disabled=True,key=f'{kind}_locked')
        wid=wmap[wh_name]
        products=assigned_products(wid)
        if products.empty: st.info('No products assigned to this warehouse. Assign them in Products first.')
        else:
            pmap={f"{r['name']} | {r['sku']} | {r['product_type']}":int(r['id']) for _,r in products.iterrows()}
            plabel=st.selectbox('Product',list(pmap),key=f'{kind}_p_{wid}')
            pid=pmap[plabel]
            prow=products[products['id']==pid].iloc[0]
            vid=product_variant_selector(pid,f'{kind}_v_{wid}_{pid}')
            if vid is not None:
                lots=warehouse_lots(wid,pid,vid)
                lid=None; lot_number=None
                if kind=='IN':
                    options=['+ Create New Lot']+[f"{r['lot_number']} — {float(r['balance']):g} {prow['unit']}" for _,r in lots.iterrows()]
                    choice=st.selectbox('Lot Number',options,key=f'{kind}_lot_{wid}_{pid}_{vid}')
                    if choice=='+ Create New Lot':
                        lot_number=st.text_input('New Lot Number *',placeholder='e.g. LOT-001',key=f'{kind}_new_lot_{wid}_{pid}_{vid}')
                    else:
                        selected_lot_row=lots.iloc[options.index(choice)-1]
                        lid=int(selected_lot_row['id'])
                        lot_number=str(selected_lot_row['lot_number'])
                else:
                    if lots.empty:
                        st.info('No historical lots exist for this variant in this warehouse.')
                        st.stop()
                    options={f"{r['lot_number']} — {float(r['balance']):g} {prow['unit']}":int(r['id']) for _,r in lots.iterrows()}
                    choice=st.selectbox('Lot Number (including zero-stock lots)',list(options),key=f'{kind}_lot_{wid}_{pid}_{vid}')
                    lid=options[choice]
                    lot_number=str(lots.loc[lots['id']==lid,'lot_number'].iloc[0])
                available=inv.lot_balance(DB,lid) if lid is not None else 0
                st.metric('Selected Lot Available',f"{available:g} {prow['unit']}")
                if not lots.empty:
                    with st.expander('All lots of this variant in this warehouse'):
                        st.dataframe(lots[['lot_number','balance']].rename(columns={'lot_number':'Lot Number','balance':f"Available ({prow['unit']})"}),
                                     hide_index=True,use_container_width=True)
                with st.form(f'{kind}_lot_form',clear_on_submit=True):
                    a,b=st.columns(2)
                    day=a.date_input('Date',date.today())
                    qty=b.number_input(f"Quantity ({prow['unit']})",min_value=1,step=1)
                    rate_in=0.0
                    if kind=='IN':
                        _cur_rate=float(query('SELECT COALESCE(unit_cost,0) r FROM products WHERE id=?',(pid,)).iloc[0,0])
                        rate_in=st.number_input(f"Rate per {prow['unit']} (PKR) - optional",min_value=0.0,step=1.0,value=0.0,
                                                help="Purchase price of ONE unit. Leave 0 to keep the current rate.")
                        st.caption(f"Current rate: PKR {_cur_rate:,.2f} per {prow['unit']}. If you enter a rate, the product rate becomes the weighted average of old stock and this receipt.")
                    party_df=query('SELECT name FROM suppliers WHERE active=1 ORDER BY name' if kind=='IN'
                                   else 'SELECT name FROM customers WHERE active=1 ORDER BY name')
                    party_type='Supplier' if kind=='IN' else 'Customer'
                    party=st.selectbox(party_type,['Select '+party_type]+party_df['name'].tolist())
                    remarks=st.text_input('Remarks')
                    st.caption('A reference number (SI-/SO- + date and time) is generated automatically when you save.')
                    confirm=st.checkbox('I confirm the warehouse, product, variant, lot and quantity are correct')
                    submit=st.form_submit_button('Save Stock '+kind,use_container_width=True)
                if submit:
                    if party.startswith('Select '): st.error('Please select a '+party_type.lower()+'.')
                    elif kind=='IN' and lid is None and not str(lot_number or '').strip(): st.error('New Lot Number is required.')
                    elif not confirm: st.error('Please tick the confirmation box before saving.')
                    elif kind=='OUT' and qty>available: st.error(f"Not enough stock. Available in this lot: {available:g} {prow['unit']}. Negative stock is not allowed.")
                    else:
                        try:
                            ref_no=new_reference('SI' if kind=='IN' else 'SO')
                            new_rate=None
                            if kind=='IN' and rate_in>0:
                                _rc=conn()
                                try: new_rate=calc_wavg_rate(_rc,pid,qty,rate_in)
                                finally: _rc.close()
                            inv.movement(DB,warehouse_id=wid,product_id=pid,variant_id=vid,
                                lot_number=lot_number,lot_id=lid,kind=kind,quantity=qty,unit=str(prow['unit']),
                                party=party,reference=ref_no,remarks=remarks,day=day.isoformat(),actor=st.session_state.username)
                            if new_rate is not None:
                                execute('UPDATE products SET unit_cost=? WHERE id=?',(new_rate,pid))
                                log_action('Product Rate Updated',f"{prow['name']} | stock in {qty:g} @ {rate_in:g} | new average rate {new_rate:g} | {ref_no}")
                            flash_rerun(f'Stock {kind} saved against the exact selected lot. Reference: {ref_no}')
                        except Exception as e: st.error(str(e))
                st.markdown('### Recent Lot Movements')
                recent=query("""SELECT t.tx_date Date,t.reference_no Reference,v.variant_code Variant,l.lot_number Lot,
                    t.tx_type Movement,t.quantity Quantity,t.unit Unit,t.source_or_issued_to Party,
                    t.remarks Remarks
                    FROM stock_transactions t JOIN product_variants v ON v.id=t.variant_id
                    JOIN inventory_lots l ON l.id=t.lot_id
                    WHERE t.warehouse_id=? AND t.product_id=? AND t.variant_id=?
                    ORDER BY t.id DESC LIMIT 30""",(wid,pid,vid))
                recent_q=st.text_input('Search these movements (lot, reference, party, remarks)',key=f'{kind}_recent_search')
                if recent_q.strip():
                    recent=recent[recent.astype(str).apply(lambda col:col.str.contains(recent_q.strip(),case=False,na=False,regex=False)).any(axis=1)]
                st.dataframe(recent,hide_index=True,use_container_width=True)


# ---------- Stock Adjustment ----------
elif menu=='Stock Adjustment':
    st.subheader('🛠️ Lot-wise Stock Adjustment')
    st.caption('Adjust only a selected existing lot. Negative adjustments cannot exceed available quantity.')
    whs=query('SELECT id,name FROM warehouses ORDER BY name')
    wmap={str(r['name']):int(r['id']) for _,r in whs.iterrows()}
    if role=='Admin': wh_name=st.selectbox('Warehouse',list(wmap),key='adj_wh')
    else:
        wh_name=warehouse_label
        st.text_input('Warehouse',wh_name,disabled=True)
    wid=wmap[wh_name]
    products=assigned_products(wid)
    if products.empty: st.info('No assigned products.')
    else:
        pmap={f"{r['name']} | {r['sku']}":int(r['id']) for _,r in products.iterrows()}
        plabel=st.selectbox('Product',list(pmap),key=f'adj_p_{wid}')
        pid=pmap[plabel]
        prow=products[products['id']==pid].iloc[0]
        vid=product_variant_selector(pid,f'adj_v_{wid}_{pid}')
        if vid is not None:
            lots=warehouse_lots(wid,pid,vid)
            if lots.empty: st.info('No lots available for adjustment.')
            else:
                options={f"{r['lot_number']} — {float(r['balance']):g} {prow['unit']}":int(r['id']) for _,r in lots.iterrows()}
                choice=st.selectbox('Lot Number',list(options),key=f'adj_l_{wid}_{pid}_{vid}')
                lid=options[choice]
                lot_number=str(lots.loc[lots['id']==lid,'lot_number'].iloc[0])
                balance=inv.lot_balance(DB,lid)
                st.info(f'Available: {balance:g} {prow["unit"]}')
                with st.form('lot_adjustment_form',clear_on_submit=True):
                    day=st.date_input('Date',date.today())
                    delta=st.number_input('Adjustment Quantity (+ to add, - to remove)',
                        min_value=float(-balance),value=0.0,step=1.0)
                    reason=st.selectbox('Reason',['Physical Count Difference','Damaged','Missing','Counting Error','Correction','Other'])
                    remarks=st.text_input('Remarks')
                    confirm_adj=st.checkbox('I confirm this adjustment is correct')
                    save=st.form_submit_button('Save Lot Adjustment',use_container_width=True)
                if save and not confirm_adj:
                    st.error('Please tick the confirmation box before saving.')
                elif save and delta==0:
                    st.error('Adjustment quantity cannot be zero.')
                elif save:
                    try:
                        inv.adjustment(DB,warehouse_id=wid,product_id=pid,variant_id=vid,
                            lot_id=lid,delta=delta,unit=str(prow['unit']),reason=reason,
                            reference=lot_number,remarks=remarks,actor=st.session_state.username,day=day.isoformat())
                        flash_rerun('Lot adjustment saved.')
                    except Exception as e: st.error(str(e))


# ---------- History ----------
elif menu == "Stock History":
    st.subheader("📋 Stock History")
    st.caption("Complete stock movement trail. Stock transactions are kept as an audit history.")

    hc1, hc2, hc3, hc4 = st.columns(4)
    movement_filter = hc1.selectbox("Movement", ["All", "IN", "OUT"])
    type_filter = hc2.selectbox("Product Type", ["All", "IMPORT", "TOOLING", "LOCAL"])
    search_text = hc3.text_input("Search Product / Lot Number")

    wh_filter = "All Warehouses"
    if role == "Admin":
        wh_names = query("SELECT id,name FROM warehouses ORDER BY name")
        wh_options = ["All Warehouses"] + wh_names["name"].tolist()
        wh_filter = hc4.selectbox("Warehouse", wh_options)
    else:
        hc4.write("Warehouse")
        hc4.info(query("SELECT name FROM warehouses WHERE id=?", (assigned_warehouse,)).iloc[0,0])

    if role == "Admin":
        history = query("""
            SELECT st.id ID, st.tx_date Date, w.name Warehouse, p.name Product,
                   p.product_type Type, v.variant_code Variant, l.lot_number Lot, st.tx_type Movement, st.quantity Quantity,
                   COALESCE(st.unit,p.unit) Unit, st.source_or_issued_to Source_or_Issued_To,
                   l.lot_number Lot_Number, st.remarks Remarks, st.reference_no Reference
            FROM stock_transactions st
            JOIN warehouses w ON w.id=st.warehouse_id
            JOIN products p ON p.id=st.product_id
            LEFT JOIN product_variants v ON v.id=st.variant_id
            LEFT JOIN inventory_lots l ON l.id=st.lot_id
            ORDER BY st.id DESC
        """)
        if wh_filter != "All Warehouses":
            history = history[history["Warehouse"] == wh_filter]
    else:
        history = query("""
            SELECT st.id ID, st.tx_date Date, p.name Product,
                   p.product_type Type, v.variant_code Variant, l.lot_number Lot,
                   st.tx_type Movement, st.quantity Quantity,
                   COALESCE(st.unit,p.unit) Unit, st.source_or_issued_to Source_or_Issued_To,
                   l.lot_number Lot_Number, st.remarks Remarks, st.reference_no Reference
            FROM stock_transactions st
            JOIN products p ON p.id=st.product_id
            LEFT JOIN product_variants v ON v.id=st.variant_id
            LEFT JOIN inventory_lots l ON l.id=st.lot_id
            WHERE st.warehouse_id=?
            ORDER BY st.id DESC
        """, (assigned_warehouse,))

    if movement_filter != "All":
        history = history[history["Movement"] == movement_filter]
    if type_filter != "All":
        history = history[history["Type"] == type_filter]
    if search_text.strip():
        stext = search_text.strip().lower()
        mask = history.astype(str).apply(lambda col: col.str.lower().str.contains(stext, na=False)).any(axis=1)
        history = history[mask]

    st.caption(f"{len(history)} transaction(s)")
    st.dataframe(history, use_container_width=True, hide_index=True)
    if not history.empty:
        st.download_button(
            "Download Stock History CSV",
            history.to_csv(index=False).encode("utf-8"),
            "stock_history.csv",
            "text/csv",
            use_container_width=True
        )


# ---------- Petty Cash ----------
elif menu == "Petty Cash":
    st.subheader("💵 Warehouse Petty Cash")

    expense_heads = [
        "Transport", "Loading / Unloading", "Fuel", "Labour",
        "Packing Material", "Electricity", "Rent", "Maintenance / Repair",
        "Office Expense", "Tea / Refreshment", "Stationery", "Cleaning",
        "Mobile / Internet", "Miscellaneous", "Other"
    ]

    wh_df = query("SELECT id,name FROM warehouses ORDER BY name")
    wh_map = {r["name"]: int(r["id"]) for _, r in wh_df.iterrows()}

    if role == "Admin":
        selected_wh_name = st.selectbox(
            "Warehouse", list(wh_map.keys()), key="petty_cash_admin_warehouse"
        )
        selected_wh_id = wh_map[selected_wh_name]
    else:
        selected_wh_id = assigned_warehouse
        selected_wh_name = query(
            "SELECT name FROM warehouses WHERE id=?", (assigned_warehouse,)
        ).iloc[0, 0]
        st.text_input("Warehouse", selected_wh_name, disabled=True)

    balance_row = query("""
        SELECT
            COALESCE(SUM(CASE WHEN tx_type='FUND' THEN amount ELSE 0 END),0) AS funds,
            COALESCE(SUM(CASE WHEN tx_type='EXPENSE' THEN amount ELSE 0 END),0) AS expenses
        FROM petty_cash
        WHERE warehouse_id=?
    """, (selected_wh_id,)).iloc[0]

    pc_funds = float(balance_row["funds"])
    pc_expenses = float(balance_row["expenses"])
    pc_balance = pc_funds - pc_expenses

    c1, c2, c3 = st.columns(3)
    c1.metric("Petty Cash Received", f"PKR {pc_funds:,.0f}")
    c2.metric("Total Expenses", f"PKR {pc_expenses:,.0f}")
    c3.metric("Remaining Balance", f"PKR {pc_balance:,.0f}")
    if pc_balance < 0:
        st.warning(
            f"Petty cash is overdrawn by PKR {abs(pc_balance):,.2f}. "
            "Add 'Cash Received' to bring the balance back to positive."
        )

    st.markdown("### Add Petty Cash Transaction")

    # Keep this selector OUTSIDE the form so the UI changes immediately.
    pc_type = st.selectbox(
        "Transaction Type",
        ["Cash Received", "Warehouse Expense"],
        key="petty_cash_transaction_type_live"
    )

    with st.form("petty_cash_form"):
        d1, d2 = st.columns(2)
        pc_date = d1.date_input("Date", value=date.today())
        pc_amount = d2.number_input(
            "Amount (PKR)",
            min_value=0.01,
            step=100.0,
            key="petty_cash_amount"
        )

        d3, d4 = st.columns(2)
        pc_ref = d3.text_input(
            "Reference / Voucher No.",
            key="petty_cash_reference"
        )

        if pc_type == "Cash Received":
            given_by = st.text_input(
                "Cash Given By",
                placeholder="e.g. Admin / Owner / Accounts Department",
                key="petty_cash_given_by_live"
            )
            expense_head = "Cash Received"
            expense_details = st.text_input(
                "Description",
                placeholder="e.g. Monthly petty cash issued",
                key="petty_cash_received_description_live"
            )
        else:
            given_by = ""
            expense_head = st.selectbox(
                "Expense Head",
                expense_heads,
                key="petty_cash_expense_head_live"
            )
            expense_details = st.text_input(
                "Expense Details",
                placeholder="e.g. Transport charges for stock delivery",
                key="petty_cash_expense_details_live"
            )

        save_pc = st.form_submit_button(
            "Save Transaction",
            use_container_width=True
        )

    if save_pc:
        tx_type = "FUND" if pc_type == "Cash Received" else "EXPENSE"

        if tx_type == "FUND" and not given_by.strip():
            st.error("Please enter who gave the petty cash.")
        elif tx_type == "EXPENSE" and not expense_details.strip():
            st.error("Please enter what the expense was for.")
        else:
            execute("""
                INSERT INTO petty_cash
                (tx_date, warehouse_id, tx_type, amount, reference_no,
                 description, given_by, expense_head, created_by)
                VALUES (?,?,?,?,?,?,?,?,?)
            """, (
                str(pc_date), selected_wh_id, tx_type, pc_amount,
                pc_ref.strip(), expense_details.strip(), given_by.strip(),
                expense_head, st.session_state.get("username", "system")
            ))
            log_action("Petty Cash Added", f"{selected_wh_name}; {pc_type}; PKR {pc_amount:,.2f}; ref {pc_ref.strip()}")
            flash_rerun("Transaction saved successfully.")

    st.markdown("### Expense Summary")
    expense_summary = query("""
        SELECT COALESCE(expense_head, 'Other') AS "Expense Head",
               COUNT(*) AS "Transactions",
               SUM(amount) AS "Total Amount"
        FROM petty_cash
        WHERE warehouse_id=? AND tx_type='EXPENSE'
        GROUP BY expense_head
        ORDER BY SUM(amount) DESC
    """, (selected_wh_id,))
    if not expense_summary.empty:
        st.dataframe(expense_summary, use_container_width=True, hide_index=True)

    st.markdown("### Petty Cash History")
    hc1, hc2 = st.columns(2)
    history_type = hc1.selectbox(
        "Transaction Filter", ["All", "Cash Received", "Warehouse Expense"],
        key="petty_history_type"
    )
    history_head = hc2.selectbox(
        "Expense Head Filter", ["All"] + expense_heads,
        key="petty_history_head"
    )

    history = query("""
        SELECT pc.id AS [ID],
               pc.tx_date AS [Date],
               CASE WHEN pc.tx_type='FUND'
                    THEN 'Cash Received' ELSE 'Warehouse Expense' END AS [Transaction],
               pc.expense_head AS [Expense Head],
               pc.amount AS [Amount],
               pc.given_by AS [Cash Given By],
               pc.reference_no AS [Reference / Voucher],
               pc.description AS [Expense Details],
               pc.created_by AS [Entered By]
        FROM petty_cash pc
        WHERE pc.warehouse_id=?
        ORDER BY pc.id DESC
    """, (selected_wh_id,))

    if history_type == "Cash Received":
        history = history[history["Transaction"] == "Cash Received"]
    elif history_type == "Warehouse Expense":
        history = history[history["Transaction"] == "Warehouse Expense"]
    if history_head != "All":
        history = history[history["Expense Head"] == history_head]

    st.dataframe(history.drop(columns=["ID"], errors="ignore"),
                 use_container_width=True, hide_index=True)

    # Edit/Delete a selected petty cash entry.
    if not history.empty:
        st.markdown("### Manage Petty Cash Entry")
        ids = history["ID"].tolist()
        labels = []
        for _, r in history.iterrows():
            labels.append(
                f"#{int(r['ID'])} | {r['Date']} | {r['Transaction']} | "
                f"{r['Expense Head']} | PKR {float(r['Amount']):,.2f}"
            )
        selected_label = st.selectbox(
            "Select Entry", labels, key="petty_manage_entry"
        )
        selected_id = int(ids[labels.index(selected_label)])
        selected_row = history[history["ID"] == selected_id].iloc[0]

        action_col1, action_col2 = st.columns(2)
        edit_clicked = action_col1.button(
            "✏️ Edit Entry", key=f"edit_pc_{selected_id}",
            use_container_width=True
        )
        delete_clicked = action_col2.button(
            "🗑️ Delete Entry", key=f"delete_pc_{selected_id}",
            use_container_width=True
        )

        if edit_clicked:
            st.session_state[f"pc_edit_open_{selected_id}"] = True

        if delete_clicked:
            st.session_state[f"pc_delete_open_{selected_id}"] = True

        if st.session_state.get(f"pc_delete_open_{selected_id}", False):
            st.warning(
                f"Delete petty cash entry #{selected_id}? "
                "This will permanently remove the transaction."
            )
            confirm_delete = st.checkbox(
                "I confirm this entry should be deleted.",
                key=f"pc_delete_confirm_{selected_id}"
            )
            if st.button(
                "Confirm Delete",
                key=f"pc_confirm_delete_{selected_id}",
                type="secondary"
            ):
                if confirm_delete:
                    execute(
                        "DELETE FROM petty_cash WHERE id=? AND warehouse_id=?",
                        (selected_id, selected_wh_id)
                    )
                    st.session_state[f"pc_delete_open_{selected_id}"] = False
                    log_action("Petty Cash Deleted", f"{selected_wh_name}; entry #{selected_id}; PKR {float(selected_row['Amount']):,.2f}")
                    flash_rerun("Petty cash entry deleted.")
                else:
                    st.error("Please confirm the deletion.")

        if st.session_state.get(f"pc_edit_open_{selected_id}", False):
            tx_is_fund = selected_row["Transaction"] == "Cash Received"
            st.markdown(f"**Edit Entry #{selected_id}**")

            with st.form(f"edit_pc_form_{selected_id}"):
                ed1, ed2 = st.columns(2)
                edit_date = ed1.date_input(
                    "Date",
                    value=date.fromisoformat(str(selected_row["Date"]))
                )
                edit_type = ed2.selectbox(
                    "Transaction Type",
                    ["Cash Received", "Warehouse Expense"],
                    index=0 if tx_is_fund else 1
                )

                ee1, ee2 = st.columns(2)
                edit_amount = ee1.number_input(
                    "Amount (PKR)",
                    min_value=0.01,
                    value=float(selected_row["Amount"]),
                    step=100.0
                )
                edit_ref = ee2.text_input(
                    "Reference / Voucher No.",
                    value=str(selected_row["Reference / Voucher"] or "")
                )

                if edit_type == "Cash Received":
                    edit_given_by = st.text_input(
                        "Cash Given By",
                        value=str(selected_row["Cash Given By"] or "")
                    )
                    edit_head = "Cash Received"
                    edit_details = st.text_input(
                        "Description",
                        value=str(selected_row["Expense Details"] or "")
                    )
                else:
                    edit_given_by = ""
                    current_head = str(selected_row["Expense Head"] or "Other")
                    edit_head = st.selectbox(
                        "Expense Head",
                        expense_heads,
                        index=expense_heads.index(current_head)
                        if current_head in expense_heads else len(expense_heads)-1
                    )
                    edit_details = st.text_input(
                        "What was the expense for?",
                        value=str(selected_row["Expense Details"] or "")
                    )

                save_edit_pc = st.form_submit_button(
                    "Save Changes", use_container_width=True
                )

            if save_edit_pc:
                new_tx_type = "FUND" if edit_type == "Cash Received" else "EXPENSE"

                if new_tx_type == "FUND" and not edit_given_by.strip():
                    st.error("Please enter who gave the petty cash.")
                elif new_tx_type == "EXPENSE" and not edit_details.strip():
                    st.error("Please enter what the expense was for.")
                else:
                    execute("""
                        UPDATE petty_cash
                        SET tx_date=?, tx_type=?, amount=?, reference_no=?,
                            description=?, given_by=?, expense_head=?
                        WHERE id=? AND warehouse_id=?
                    """, (
                        str(edit_date), new_tx_type, edit_amount,
                        edit_ref.strip(), edit_details.strip(),
                        edit_given_by.strip(), edit_head,
                        selected_id, selected_wh_id
                    ))
                    st.session_state[f"pc_edit_open_{selected_id}"] = False
                    log_action("Petty Cash Edited", f"{selected_wh_name}; entry #{selected_id}; now {new_tx_type} PKR {edit_amount:,.2f}")
                    flash_rerun("Petty cash entry updated.")

    if not history.empty:
        st.download_button(
            "Download Petty Cash & Expense CSV",
            history.drop(columns=["ID"], errors="ignore").to_csv(index=False).encode(),
            f"{selected_wh_name.replace(' ', '_')}_petty_cash.csv",
            "text/csv"
        )


# ---------- Customers ----------
elif menu in ['Customers','Suppliers']:
    table='customers' if menu=='Customers' else 'suppliers'
    singular='Customer' if table=='customers' else 'Supplier'
    st.subheader(('👥 ' if table=='customers' else '🏭 ')+menu)
    st.caption('NTN and STN are separate fields. Excel import and export are available below.')
    with st.form(f'{table}_add',clear_on_submit=True):
        a,b=st.columns(2)
        name=a.text_input(singular+' Name *')
        phone=b.text_input('Phone')
        c,d=st.columns(2)
        email=c.text_input('Email')
        address=d.text_input('Address')
        e,f=st.columns(2)
        ntn=e.text_input('NTN')
        stn=f.text_input('STN')
        save=st.form_submit_button('Add '+singular,use_container_width=True)
    if save:
        if not name.strip(): st.error('Name is required.')
        else:
            execute(f'INSERT INTO {table}(name,phone,email,address,ntn,stn) VALUES (?,?,?,?,?,?)',
                    (name.strip(),phone.strip(),email.strip(),address.strip(),ntn.strip(),stn.strip()))
            log_action(singular+' Added',name.strip())
            st.success(singular+' added.')
            st.rerun()
    st.markdown('### Excel Import / Export')
    party_excel_tools(table,menu)
    st.markdown('### Manage '+menu)
    rows=query(f'SELECT id ID,name Name,phone Phone,email Email,address Address,ntn NTN,stn STN FROM {table} WHERE active=1 ORDER BY name')
    search=st.text_input('Search '+singular,key=f'{table}_search')
    if search.strip():
        rows=rows[rows.astype(str).apply(lambda col:col.str.contains(search,case=False,na=False,regex=False)).any(axis=1)]
    st.dataframe(rows,hide_index=True,use_container_width=True)
    if not rows.empty:
        rmap={f"{r['Name']} | ID {int(r['ID'])}":int(r['ID']) for _,r in rows.iterrows()}
        chosen=st.selectbox('Select '+singular,list(rmap),key=f'{table}_selected')
        selected_id=rmap[chosen]
        original=query(f'SELECT * FROM {table} WHERE id=?',(selected_id,)).iloc[0]
        with st.expander('Edit '+singular):
            with st.form(f'{table}_edit_{selected_id}'):
                a,b=st.columns(2)
                ename=a.text_input('Name',value=str(original['name'] or ''))
                ephone=b.text_input('Phone',value=str(original['phone'] or ''))
                c,d=st.columns(2)
                eemail=c.text_input('Email',value=str(original['email'] or ''))
                eaddress=d.text_input('Address',value=str(original['address'] or ''))
                e,f=st.columns(2)
                entn=e.text_input('NTN',value=str(original['ntn'] or ''))
                estn=f.text_input('STN',value=str(original['stn'] or ''))
                update=st.form_submit_button('Save Changes',use_container_width=True)
            if update:
                if not ename.strip(): st.error('Name required.')
                else:
                    execute(f'UPDATE {table} SET name=?,phone=?,email=?,address=?,ntn=?,stn=? WHERE id=?',
                            (ename.strip(),ephone.strip(),eemail.strip(),eaddress.strip(),entn.strip(),estn.strip(),selected_id))
                    log_action(singular+' Updated',ename.strip())
                    st.rerun()
        with st.expander('Archive '+singular):
            confirm=st.checkbox('Confirm archive',key=f'{table}_confirm_{selected_id}')
            if st.button('Archive '+singular,key=f'{table}_archive_{selected_id}',disabled=not confirm):
                execute(f'UPDATE {table} SET active=0 WHERE id=?',(selected_id,))
                log_action(singular+' Archived',str(original['name']))
                st.rerun()

# ---------- Audit Log ----------
elif menu == "Audit Log":
    st.subheader("🔐 Audit Log")
    logs = query("""
        SELECT id ID, log_time Time, username User, action Action, details Details
        FROM audit_log
        ORDER BY id DESC
        LIMIT 500
    """)
    st.dataframe(logs, use_container_width=True, hide_index=True)
    if not logs.empty:
        st.download_button(
            "Download Audit Log",
            logs.to_csv(index=False).encode(),
            "audit_log.csv",
            "text/csv"
        )


# ---------- Reports ----------
elif menu == "Reports":
    st.subheader("📈 Reports")
    st.caption("Professional stock, movement, transfer and petty cash reporting.")

    # Report filters are local to Reports only.
    rc1, rc2, rc3 = st.columns(3)
    report_from = rc1.date_input(
        "From Date", value=date.today().replace(day=1), key="report_from"
    )
    report_to = rc2.date_input(
        "To Date", value=date.today(), key="report_to"
    )

    if report_from > report_to:
        st.error("From Date cannot be after To Date.")
        st.stop()

    warehouse_options = ["All Warehouses"]
    warehouse_map = {}
    if role == "Admin":
        wh_df = query("SELECT id, name FROM warehouses ORDER BY name")
        warehouse_map = {r["name"]: int(r["id"]) for _, r in wh_df.iterrows()}
        warehouse_options += wh_df["name"].tolist()
        selected_report_warehouse = rc3.selectbox(
            "Warehouse", warehouse_options, key="report_warehouse"
        )
    else:
        selected_report_warehouse = query(
            "SELECT name FROM warehouses WHERE id=?", (assigned_warehouse,)
        ).iloc[0, 0]
        rc3.text_input("Warehouse", value=selected_report_warehouse, disabled=True)

    from_s = report_from.isoformat()
    to_s = report_to.isoformat()

    if role == "Admin":
        warehouse_clause_tx = ""
        warehouse_params_tx = []
        warehouse_clause_pc = ""
        warehouse_params_pc = []
        if selected_report_warehouse != "All Warehouses":
            wid = warehouse_map[selected_report_warehouse]
            warehouse_clause_tx = " AND st.warehouse_id=?"
            warehouse_params_tx = [wid]
            warehouse_clause_pc = " AND pc.warehouse_id=?"
            warehouse_params_pc = [wid]
    else:
        warehouse_clause_tx = " AND st.warehouse_id=?"
        warehouse_params_tx = [assigned_warehouse]
        warehouse_clause_pc = " AND pc.warehouse_id=?"
        warehouse_params_pc = [assigned_warehouse]

    rep_wid = warehouse_map.get(selected_report_warehouse) if role == "Admin" else assigned_warehouse
    # One report view: pick any report from a single list.
    report_names = ["Current Stock", "Variant-wise", "Lot-wise", "Warehouse", "Stock In / Out",
                    "Transfers", "Adjustments", "Valuation", "Petty Cash"]
    rep_pick = st.selectbox("Report", report_names, key="report_pick")

    # ----- Current Stock (product level, same rules as the dashboard alerts) -----
    if rep_pick == "Current Stock":
        position = monitored(product_wh_stock(rep_wid))
        if position.empty:
            st.info("No stock data available.")
        else:
            out = position.rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU",
                                           "type": "Type", "unit": "Unit", "min_stock": "Minimum_Stock",
                                           "qty": "Current_Stock", "status": "Status"})
            out["Status"] = out["Status"].map({"Out of Stock": "OUT OF STOCK", "Low Stock": "LOW STOCK", "In Stock": "OK"})
            out = out[["Warehouse", "Product", "SKU", "Type", "Unit", "Minimum_Stock", "Current_Stock", "Status"]]
            st.dataframe(out, use_container_width=True, hide_index=True)
            c1, c2 = st.columns(2)
            c1.metric("Products", len(out))
            c2.metric("Low / Out of Stock", int((out["Status"] != "OK").sum()))
            report_downloads(out, "current_stock_report", "rep_cur")

    # ----- Variant-wise Stock -----
    if rep_pick == "Variant-wise":
        lv = lot_stock(rep_wid)
        if lv.empty:
            st.info("No lots registered yet.")
        else:
            vw = (lv.groupby(["warehouse", "product", "sku", "variant", "unit"], as_index=False)
                  .agg(lots=("lot_id", "count"), qty=("qty", "sum"), value=("value", "sum")))
            vw = vw.rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU", "variant": "Variant",
                                    "unit": "Unit", "lots": "Lots", "qty": "Available Quantity", "value": "Stock Value"})
            st.dataframe(vw, use_container_width=True, hide_index=True)
            report_downloads(vw, "variant_wise_stock_report", "rep_var")

    # ----- Lot-wise Stock -----
    if rep_pick == "Lot-wise":
        ll = add_lot_status(lot_stock(rep_wid))
        if ll.empty:
            st.info("No lots registered yet.")
        else:
            q = st.text_input("Search product / SKU / variant / lot", key="rep_lot_search")
            if q.strip():
                hay = (ll["product"] + " " + ll["sku"].astype(str) + " " + ll["variant"].astype(str) + " " + ll["lot"].astype(str)).str.lower()
                ll = ll[hay.str.contains(q.strip().lower(), regex=False)]
            lw = ll.rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU", "variant": "Variant",
                                    "lot": "Lot", "qty": "Available Quantity", "unit": "Unit", "value": "Stock Value",
                                    "status": "Status"})[["Warehouse", "Product", "SKU", "Variant", "Lot",
                                                          "Available Quantity", "Unit", "Stock Value", "Status"]]
            st.dataframe(style_status(lw), use_container_width=True, hide_index=True)
            report_downloads(lw, "lot_wise_stock_report", "rep_lot")

    # ----- Warehouse Stock -----
    if rep_pick == "Warehouse":
        lwh = lot_stock(rep_wid)
        if lwh.empty:
            st.info("No lots registered yet.")
        else:
            ww = (lwh.groupby("warehouse", as_index=False)
                  .agg(Products=("product_id", "nunique"), Variants=("variant_id", "nunique"),
                       Lots=("lot_id", "count"), Quantity=("qty", "sum"), Value=("value", "sum"))
                  .rename(columns={"warehouse": "Warehouse", "Value": "Stock Value"}))
            st.dataframe(ww, use_container_width=True, hide_index=True)
            report_downloads(ww, "warehouse_stock_report", "rep_wh")

    # ----- Stock Adjustments -----
    if rep_pick == "Adjustments":
        adj_rep = adjustment_rows(from_s, to_s, rep_wid)
        if adj_rep.empty:
            st.info("No stock adjustments found for the selected period.")
        else:
            st.metric("Adjustments", len(adj_rep))
            st.dataframe(adj_rep, use_container_width=True, hide_index=True)
            report_downloads(adj_rep, "stock_adjustment_report", "rep_adj")

    # ----- Stock Valuation -----
    if rep_pick == "Valuation":
        lval = lot_stock(rep_wid)
        if lval.empty:
            st.info("No lots registered yet.")
        else:
            vv = (lval.groupby(["warehouse", "product", "sku", "unit", "unit_cost"], as_index=False)
                  .agg(qty=("qty", "sum"), value=("value", "sum"))
                  .rename(columns={"warehouse": "Warehouse", "product": "Product", "sku": "SKU", "unit": "Unit",
                                   "unit_cost": "Unit Value (PKR)", "qty": "Quantity", "value": "Stock Value"}))
            st.metric("Total Stock Value", f"PKR {vv['Stock Value'].sum():,.0f}")
            st.dataframe(vv, use_container_width=True, hide_index=True)
            report_downloads(vv, "stock_valuation_report", "rep_val")


    # ----- Stock Movement -----
    if rep_pick == "Stock In / Out":
        movement = query(f"""
            SELECT st.id ID, st.tx_date Date, w.name Warehouse,
                   p.name Product, p.sku SKU, p.product_type Type,
                   v.variant_code Variant,l.lot_number Lot,st.tx_type Movement, st.quantity Quantity,
                   COALESCE(st.unit,p.unit) Unit,
                   st.source_or_issued_to Source_or_Issued_To,
                   l.lot_number Lot_Number, st.remarks Remarks, st.reference_no Reference
            FROM stock_transactions st
            JOIN warehouses w ON w.id=st.warehouse_id
            JOIN products p ON p.id=st.product_id
            LEFT JOIN product_variants v ON v.id=st.variant_id
            LEFT JOIN inventory_lots l ON l.id=st.lot_id
            WHERE st.tx_date BETWEEN ? AND ? {warehouse_clause_tx}
            ORDER BY st.tx_date DESC, st.id DESC
        """, [from_s, to_s] + warehouse_params_tx)

        mv_pick = st.radio("Show", ["All", "IN", "OUT"], horizontal=True, key="rep_mv_pick")
        if mv_pick != "All":
            movement = movement[movement["Movement"] == mv_pick]
        if movement.empty:
            st.info("No stock movements found for the selected period.")
        else:
            summary = movement.groupby("Movement", as_index=False)["Quantity"].sum()
            in_qty = float(summary.loc[summary["Movement"] == "IN", "Quantity"].sum())
            out_qty = float(summary.loc[summary["Movement"] == "OUT", "Quantity"].sum())
            a, b, c = st.columns(3)
            a.metric("Stock In", f"{in_qty:,.0f}")
            b.metric("Stock Out", f"{out_qty:,.0f}")
            c.metric("Net Movement", f"{in_qty - out_qty:,.0f}")
            st.dataframe(movement, use_container_width=True, hide_index=True)
            st.download_button(
                "Download Stock Movement CSV",
                movement.to_csv(index=False).encode("utf-8"),
                "stock_movement_report.csv",
                "text/csv",
                use_container_width=True
            )

    # ----- Transfers -----
    if rep_pick == "Transfers":
        transfer_sql = """
            SELECT tr.id ID, tr.tx_date Date,
                   wf.name From_Warehouse, wt.name To_Warehouse,
                   p.name Product, p.sku SKU, p.product_type Type,
                   tr.quantity Quantity, tr.unit Unit, tr.status Status,
                   v.variant_code Variant, l.lot_number Lot,
                   tr.reference_no Reference, tr.remarks Remarks
            FROM stock_transfers tr
            JOIN warehouses wf ON wf.id=tr.from_warehouse_id
            JOIN warehouses wt ON wt.id=tr.to_warehouse_id
            JOIN products p ON p.id=tr.product_id
            LEFT JOIN product_variants v ON v.id=tr.variant_id
            LEFT JOIN inventory_lots l ON l.id=tr.from_lot_id
            WHERE tr.tx_date BETWEEN ? AND ?
        """
        transfer_params = [from_s, to_s]
        if role == "Admin" and selected_report_warehouse != "All Warehouses":
            wid = warehouse_map[selected_report_warehouse]
            transfer_sql += " AND (tr.from_warehouse_id=? OR tr.to_warehouse_id=?)"
            transfer_params += [wid, wid]
        elif role!='Admin':
            transfer_sql += " AND (tr.from_warehouse_id=? OR tr.to_warehouse_id=?)"
            transfer_params += [assigned_warehouse, assigned_warehouse]
        transfer_sql += " ORDER BY tr.tx_date DESC, tr.id DESC"

        transfers = query(transfer_sql, transfer_params)
        if transfers.empty:
            st.info("No stock transfers found for the selected period.")
        else:
            st.metric("Total Transfers", len(transfers))
            st.dataframe(transfers, use_container_width=True, hide_index=True)
            st.download_button(
                "Download Transfer Report CSV",
                transfers.to_csv(index=False).encode("utf-8"),
                "stock_transfer_report.csv",
                "text/csv",
                use_container_width=True
            )

    # ----- Petty Cash -----
    if rep_pick == "Petty Cash":
        petty = query(f"""
            SELECT pc.id ID, pc.tx_date Date, w.name Warehouse,
                   pc.tx_type Type, pc.amount Amount,
                   pc.expense_head Expense_Head, pc.reference_no Reference,
                   pc.given_by Given_By, pc.created_by Entered_By,
                   pc.description Description
            FROM petty_cash pc
            JOIN warehouses w ON w.id=pc.warehouse_id
            WHERE pc.tx_date BETWEEN ? AND ? {warehouse_clause_pc}
            ORDER BY pc.tx_date DESC, pc.id DESC
        """, [from_s, to_s] + warehouse_params_pc)

        if petty.empty:
            st.info("No petty cash transactions found for the selected period.")
        else:
            funds = float(petty.loc[petty["Type"].isin(["FUND","CASH_RECEIVED"]), "Amount"].sum())
            expenses = float(petty.loc[petty["Type"] == "EXPENSE", "Amount"].sum())
            balance = funds - expenses
            a, b, c = st.columns(3)
            a.metric("Cash Received", f"PKR {funds:,.2f}")
            b.metric("Expenses", f"PKR {expenses:,.2f}")
            c.metric("Period Balance", f"PKR {balance:,.2f}")
            st.dataframe(petty, use_container_width=True, hide_index=True)
            st.download_button(
                "Download Petty Cash CSV",
                petty.to_csv(index=False).encode("utf-8"),
                "petty_cash_report.csv",
                "text/csv",
                use_container_width=True
            )


# ---------- Products ----------
elif menu=='Products':
    st.subheader('➕ Add Product')
    st.caption('Create a  product, its variant and the lot Numbers. Additional variants and lots can be added later.')
    whs=query('SELECT id,name FROM warehouses ORDER BY name')
    wmap={str(r['name']):int(r['id']) for _,r in whs.iterrows()}

    # ---------- Bulk Product Import (Excel) ----------
    st.markdown("### 📥 Bulk Add Products with Excel")
    st.caption("Download the template, enter one product per row, and upload it. This creates the product, first variant, first lot and warehouse assignments. It does NOT post stock quantity; use Stock In to receive stock.")
    product_cols = ["Product_Name","Product_SKU","Product_Type","Unit","Minimum_Stock","Unit_Value_PKR","Variant_Number","Lot_Number","Lot_Warehouse","Assigned_Warehouses"]
    template_buffer = io.BytesIO()
    with pd.ExcelWriter(template_buffer, engine="openpyxl") as writer:
        pd.DataFrame(columns=product_cols).to_excel(writer,index=False,sheet_name="Products")
        pd.DataFrame({
            "Column": product_cols,
            "Instructions": [
                "Required: full product name","Required: unique SKU/code",
                "IMPORT, TOOLING or LOCAL","PCS, KG, BOX, SET, METER or OTHER",
                "Optional: minimum stock number","Optional: unit value/rate in PKR",
                "Required: first variant code","Required: first lot/batch number",
                "Required: exact warehouse name for this lot",
                "Required: warehouse names separated by commas, using exact names from app"
            ]
        }).to_excel(writer,index=False,sheet_name="Instructions")
        ws=writer.sheets["Products"]; ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        # Dropdown selections for product type and unit (rows 2 to 1000)
        unit_dv = DataValidation(type="list", formula1='"PCS,KG,BOX,SET,METER,OTHER"', allow_blank=False)
        unit_dv.error = "Please select a unit from the dropdown list."
        unit_dv.errorTitle = "Invalid Unit"
        unit_dv.prompt = "Select the product unit."
        unit_dv.promptTitle = "Unit"
        unit_dv.showErrorMessage = True
        unit_dv.showInputMessage = True
        ws.add_data_validation(unit_dv); unit_dv.add("D2:D1000")
        type_dv = DataValidation(type="list", formula1='"IMPORT,TOOLING,LOCAL"', allow_blank=False)
        type_dv.error = "Please select IMPORT, TOOLING or LOCAL."
        type_dv.showErrorMessage = True
        ws.add_data_validation(type_dv); type_dv.add("C2:C1000")
        for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=24
        writer.sheets["Instructions"].column_dimensions["A"].width=25
        writer.sheets["Instructions"].column_dimensions["B"].width=90
    st.download_button("⬇️ Download Product Excel Template",template_buffer.getvalue(),
        "product_import_template.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="product_excel_template_download",use_container_width=True)

    product_upload=st.file_uploader("Upload completed Product Excel file",type=["xlsx"],key="bulk_product_excel_upload")
    if product_upload is not None:
        try:
            pdf=pd.read_excel(product_upload,sheet_name="Products",dtype=str).fillna("")
            missing=[x for x in product_cols if x not in pdf.columns]
            if missing:
                st.error("Missing Excel columns: "+", ".join(missing))
            else:
                pdf=pdf[product_cols]
                pdf=pdf[pdf["Product_SKU"].astype(str).str.strip().ne("")].copy()
                st.markdown("#### Import Preview")
                st.dataframe(pdf.head(100),hide_index=True,use_container_width=True)
                st.caption(f"{len(pdf)} product row(s) detected.")
                if pdf.empty:
                    st.info("Enter product data in the template before uploading.")
                elif st.button(f"Validate {len(pdf)} Product Row(s)",key="validate_bulk_products"):
                    prepared=[]; errors=[]; seen=set()
                    valid_types={"IMPORT","TOOLING","LOCAL"}
                    valid_units={"PCS","KG","BOX","SET","METER","OTHER"}
                    warehouse_names=list(wmap)
                    for excel_row,(_,r) in enumerate(pdf.iterrows(),start=2):
                        name=str(r["Product_Name"]).strip(); sku=str(r["Product_SKU"]).strip()
                        ptype=str(r["Product_Type"]).strip().upper(); unit=str(r["Unit"]).strip().upper()
                        variant=str(r["Variant_Number"]).strip().upper(); lot=str(r["Lot_Number"]).strip().upper()
                        lot_name=str(r["Lot_Warehouse"]).strip()
                        assigned_raw=str(r["Assigned_Warehouses"]).strip()
                        row_errors=[]
                        if not name: row_errors.append("Product_Name is required.")
                        if not sku: row_errors.append("Product_SKU is required.")
                        if ptype not in valid_types: row_errors.append("Product_Type must be IMPORT, TOOLING or LOCAL.")
                        if unit not in valid_units: row_errors.append("Unit must be PCS, KG, BOX, SET, METER or OTHER.")
                        if not variant: row_errors.append("Variant_Number is required.")
                        if not lot: row_errors.append("Lot_Number is required.")
                        assigned=[]
                        for raw in [x.strip() for x in assigned_raw.split(",") if x.strip()]:
                            match=next((n for n in warehouse_names if n.casefold()==raw.casefold()),None)
                            if match is None: row_errors.append(f"Unknown assigned warehouse: {raw}")
                            elif match not in assigned: assigned.append(match)
                        if not assigned: row_errors.append("Assigned_Warehouses is required.")
                        lot_wh=next((n for n in warehouse_names if n.casefold()==lot_name.casefold()),None)
                        if lot_wh is None: row_errors.append(f"Lot_Warehouse '{lot_name}' does not exist.")
                        elif lot_wh not in assigned: row_errors.append("Lot_Warehouse must also be in Assigned_Warehouses.")
                        try:
                            minimum=float(str(r["Minimum_Stock"]).strip() or 0)
                            if minimum<0: raise ValueError
                        except Exception:
                            minimum=0; row_errors.append("Minimum_Stock must be zero or a positive number.")
                        try:
                            unit_value=float(str(r["Unit_Value_PKR"]).replace(",","").strip() or 0)
                            if unit_value<0: raise ValueError
                        except Exception:
                            unit_value=0; row_errors.append("Unit_Value_PKR must be zero or a positive number.")
                        if sku.casefold() in seen: row_errors.append("Duplicate SKU in this Excel file.")
                        seen.add(sku.casefold())
                        if sku and not query("SELECT id FROM products WHERE sku=? COLLATE NOCASE",(sku,)).empty:
                            row_errors.append(f"SKU '{sku}' already exists in the app.")
                        prepared.append({"name":name,"sku":sku,"ptype":ptype,"unit":unit,
                            "variant":variant,"lot":lot,"lot_wh":lot_wh,"assigned":assigned,
                            "minimum":minimum,"unit_value":unit_value})
                        for e in row_errors: errors.append({"Excel Row":excel_row,"SKU":sku,"Error":e})
                    st.session_state["bulk_products_ready"]=prepared if not errors else []
                    st.session_state["bulk_products_errors"]=errors
                    st.session_state["bulk_products_upload_hash"]=hashlib.sha256(product_upload.getvalue()).hexdigest()
                    if errors:
                        st.error(f"Import blocked: {len(errors)} issue(s). Correct the Excel file and upload again.")
                        st.dataframe(pd.DataFrame(errors),hide_index=True,use_container_width=True)
                    else:
                        st.success(f"Validation successful. {len(prepared)} product(s) ready.")
        except Exception as ex:
            st.error(f"Could not read Excel file: {ex}")

    ready=st.session_state.get("bulk_products_ready",[])
    errors=st.session_state.get("bulk_products_errors",[])
    current_upload_hash = hashlib.sha256(product_upload.getvalue()).hexdigest() if product_upload is not None else ""
    if product_upload is not None and ready and not errors and st.session_state.get("bulk_products_upload_hash") == current_upload_hash:
        st.warning("Confirming creates product master records, first variants, lot numbers and warehouse assignments. It does not add stock quantity.")
        if st.button(f"✅ Confirm & Import {len(ready)} Product(s)",type="primary",key="confirm_bulk_products",use_container_width=True):
            db=conn()
            try:
                db.execute("BEGIN IMMEDIATE")
                for item in ready:
                    cur=db.execute("INSERT INTO products(name,sku,product_type,unit,min_stock,unit_cost,active) VALUES (?,?,?,?,?,?,1)",
                        (item["name"],item["sku"],item["ptype"],item["unit"],item["minimum"],item["unit_value"]))
                    pid=int(cur.lastrowid)
                    vcur=db.execute("INSERT INTO product_variants(product_id,variant_code) VALUES (?,?)",(pid,item["variant"]))
                    vid=int(vcur.lastrowid)
                    for wh_name in item["assigned"]:
                        db.execute("INSERT OR IGNORE INTO warehouse_products(warehouse_id,product_id,active) VALUES (?,?,1)",(wmap[wh_name],pid))
                    db.execute("INSERT INTO inventory_lots(warehouse_id,product_id,variant_id,lot_number) VALUES (?,?,?,?)",
                        (wmap[item["lot_wh"]],pid,vid,item["lot"]))
                db.commit()
                log_action("Bulk Products Imported",f"{len(ready)} products imported from Excel.")
                st.session_state.pop("bulk_products_ready",None); st.session_state.pop("bulk_products_errors",None)
                st.success(f"Successfully imported {len(ready)} product(s).")
                st.rerun()
            except Exception as ex:
                db.rollback(); st.error(f"Import failed; no products were saved: {ex}")
            finally:
                db.close()


    # Compact creation panel: product details, first variant and first lot in one short form.
    with st.container(border=True):
        with st.form('new_main_product',clear_on_submit=True):
            a,b=st.columns(2)
            name=a.text_input('Main Product Name *',placeholder='e.g. LPG')
            sku=b.text_input('Product SKU *',placeholder='e.g. 0290')
            c,d,e=st.columns(3)
            ptype=c.selectbox('Product Type',['IMPORT','TOOLING','LOCAL'])
            unit=d.selectbox('Unit',['PCS','KG','BOX','SET','METER','OTHER'])
            minimum=e.number_input('Minimum Stock',min_value=0,step=1)
            assigned=st.multiselect('Assign Product to Warehouses',list(wmap),default=list(wmap),key='new_product_warehouses')
            cost=st.number_input('Unit Value / Rate (PKR per unit) - used to calculate Stock Value',min_value=0.0,step=1.0,key='new_product_cost')
            f,g=st.columns(2)
            first_variant=f.text_input('Variant Number *',placeholder='e.g. L10')
            first_lot=g.text_input('Lot Number *',placeholder='e.g. LOT-001')
            lot_warehouse=st.selectbox('Warehouse receiving this lot',list(wmap),key='new_product_lot_warehouse') if wmap else None
            add=st.form_submit_button('Create Product',use_container_width=True,type='primary')
    if add:
        if not name.strip() or not sku.strip() or not first_variant.strip() or not first_lot.strip():
            st.error('Product Name, SKU, First Variant and First Lot Number are required.')
        elif not assigned:
            st.error('Assign at least one warehouse.')
        elif lot_warehouse not in assigned:
            st.error('The warehouse receiving the first lot must be included in the assigned warehouses.')
        else:
            c=conn()
            try:
                c.execute('BEGIN IMMEDIATE')
                cur=c.execute('INSERT INTO products(name,sku,product_type,unit,min_stock,unit_cost) VALUES (?,?,?,?,?,?)',
                              (name.strip(),sku.strip(),ptype,unit,minimum,cost))
                pid=cur.lastrowid
                vcur=c.execute('INSERT INTO product_variants(product_id,variant_code) VALUES (?,?)',(pid,first_variant.strip().upper()))
                vid=vcur.lastrowid
                for wh in assigned:
                    wid=wmap[wh]
                    c.execute('INSERT OR IGNORE INTO warehouse_products(warehouse_id,product_id,active) VALUES (?,?,1)',(wid,pid))
                # A lot belongs only to the warehouse where this consignment is received.
                c.execute('INSERT INTO inventory_lots(warehouse_id,product_id,variant_id,lot_number) VALUES (?,?,?,?)',
                          (wmap[lot_warehouse],pid,vid,first_lot.strip().upper()))
                c.commit()
                log_action('Product Created',f"{name.strip()} | SKU {sku.strip()} | variant {first_variant.strip().upper()} | lot {first_lot.strip().upper()}")
                flash_rerun('Product, first variant and lot number created. Enter received quantities through Stock In.')
            except Exception as ex:
                c.rollback(); st.error(str(ex))
            finally: c.close()

    st.markdown('### Product List')
    search=st.text_input('Search Product / SKU',placeholder='Type product name or SKU...')
    products=query('SELECT id,name,sku,product_type,unit,min_stock,unit_cost FROM products WHERE active=1 ORDER BY name')
    if search.strip():
        products=products[products.astype(str).apply(lambda col:col.str.contains(search,case=False,na=False,regex=False)).any(axis=1)]
    if products.empty:
        st.info('No products found. Create your first main product above.')
    else:
        st.caption(f'{len(products)} product(s) found. Select a product to view and manage all its details below.')
    for _,p in products.iterrows():
        pid=int(p['id'])
        variants=active_variants(pid)
        variant_count=len(variants)
        with st.expander(f"{p['name']}  |  SKU: {p['sku']}  |  {variant_count} variants",expanded=False):
            st.caption(f"{p['product_type']}  •  Unit: {p['unit']}  •  Minimum stock: {p['min_stock']}")
            overview=query("""SELECT COUNT(DISTINCT v.id) Variants, COUNT(DISTINCT l.id) Lots,
                COALESCE(SUM(CASE WHEN t.tx_type='IN' THEN t.quantity WHEN t.tx_type='OUT' THEN -t.quantity ELSE 0 END),0) Stock
                FROM product_variants v LEFT JOIN inventory_lots l ON l.variant_id=v.id
                LEFT JOIN stock_transactions t ON t.lot_id=l.id WHERE v.product_id=?""",(pid,))
            oa,ob,oc,od=st.columns(4)
            oa.metric('Variants',int(overview.iloc[0]['Variants'] or 0))
            ob.metric('Lots',int(overview.iloc[0]['Lots'] or 0))
            oc.metric('Total Stock',f"{float(overview.iloc[0]['Stock'] or 0):,.2f} {p['unit']}")
            od.metric('Stock Value',f"PKR {float(overview.iloc[0]['Stock'] or 0)*float(p['unit_cost'] or 0):,.0f}")
            overview_tab, variants_tab, warehouse_tab, details_tab = st.tabs(['Overview','Variants & Lots','Warehouses','Product Details'])
            with overview_tab:
                st.info('Stock remains separate for every Warehouse + Product + Variant + Lot Number combination.')
                summary=query("""SELECT w.name Warehouse,v.variant_code Variant,l.lot_number Lot,
                    COALESCE(SUM(CASE WHEN t.tx_type='IN' THEN t.quantity WHEN t.tx_type='OUT' THEN -t.quantity ELSE 0 END),0) Stock
                    FROM inventory_lots l JOIN warehouses w ON w.id=l.warehouse_id
                    JOIN product_variants v ON v.id=l.variant_id LEFT JOIN stock_transactions t ON t.lot_id=l.id
                    WHERE l.product_id=? GROUP BY l.id ORDER BY w.name,v.variant_code,l.lot_number""",(pid,))
                if summary.empty: st.caption('No lots registered yet. Add a lot below or during Stock In.')
                else: st.dataframe(summary,hide_index=True,use_container_width=True)
            with variants_tab:
                if variants.empty: st.info('No variants yet.')
                else: st.dataframe(variants.rename(columns={'variant_code':'Variant Number'}).drop(columns=['id']),hide_index=True,use_container_width=True)
                with st.form(f'add_variant_{pid}',clear_on_submit=True):
                    new_code=st.text_input('New Variant Number',placeholder='e.g. L20')
                    save_variant=st.form_submit_button('Add Variant')
                if save_variant:
                    if not new_code.strip(): st.error('Variant Number required.')
                    else:
                        try:
                            execute('INSERT INTO product_variants(product_id,variant_code) VALUES (?,?)',(pid,new_code.strip().upper()))
                            log_action('Variant Added',f"{p['name']} | {new_code.strip().upper()}")
                            flash_rerun('Variant added. Add its warehouse lot below or during Stock In.')
                        except sqlite3.IntegrityError: st.error('This variant already exists for this product.')
                st.markdown('#### Register Lot Number')
                active_v=active_variants(pid)
                if not active_v.empty and not whs.empty:
                    vopts={str(r['variant_code']):int(r['id']) for _,r in active_v.iterrows()}
                    with st.form(f'register_lot_{pid}',clear_on_submit=True):
                        x,y,z=st.columns([1,1,1])
                        lot_variant=x.selectbox('Variant',list(vopts),key=f'lotv_{pid}')
                        lot_wh=y.selectbox('Warehouse',list(wmap),key=f'lotw_{pid}')
                        lot_no=z.text_input('Lot Number',placeholder='e.g. LOT-002',key=f'lotn_{pid}')
                        register_lot=st.form_submit_button('Add Lot Number')
                    if register_lot:
                        if not lot_no.strip(): st.error('Lot Number is required.')
                        elif wmap[lot_wh] not in set(query('SELECT warehouse_id FROM warehouse_products WHERE product_id=? AND active=1',(pid,))['warehouse_id'].astype(int).tolist()):
                            st.error('This product is not assigned to the selected warehouse.')
                        else:
                            try:
                                execute('INSERT INTO inventory_lots(warehouse_id,product_id,variant_id,lot_number) VALUES (?,?,?,?)',
                                        (wmap[lot_wh],pid,vopts[lot_variant],lot_no.strip().upper()))
                                log_action('Lot Registered',f"{p['name']} | {lot_variant} | {lot_no.strip().upper()} | {lot_wh}")
                                flash_rerun('Lot number registered.')
                            except sqlite3.IntegrityError: st.error('This lot number already exists for this variant in this warehouse.')
                lot_list=query("""SELECT w.name Warehouse,v.variant_code Variant,l.lot_number Lot,
                    COALESCE(SUM(CASE WHEN t.tx_type='IN' THEN t.quantity WHEN t.tx_type='OUT' THEN -t.quantity ELSE 0 END),0) Stock
                    FROM inventory_lots l JOIN warehouses w ON w.id=l.warehouse_id JOIN product_variants v ON v.id=l.variant_id
                    LEFT JOIN stock_transactions t ON t.lot_id=l.id WHERE l.product_id=?
                    GROUP BY l.id ORDER BY w.name,v.variant_code,l.lot_number""",(pid,))
                if not lot_list.empty:
                    st.markdown('#### Registered Lots (including zero stock)')
                    st.dataframe(lot_list,hide_index=True,use_container_width=True)
            with warehouse_tab:
                associated=query('SELECT warehouse_id FROM warehouse_products WHERE product_id=? AND active=1',(pid,))
                ids=set(associated['warehouse_id'].astype(int).tolist()) if not associated.empty else set()
                with st.form(f'assign_wh_{pid}'):
                    chosen_wh=st.multiselect('Assigned Warehouses',list(wmap),default=[n for n,wid in wmap.items() if wid in ids],key=f'wh_compact_{pid}')
                    update_wh=st.form_submit_button('Update Warehouse Assignments')
                if update_wh:
                    c=conn()
                    try:
                        c.execute('BEGIN IMMEDIATE')
                        for n,wid in wmap.items():
                            if n in chosen_wh:
                                c.execute('INSERT OR IGNORE INTO warehouse_products(warehouse_id,product_id,active) VALUES (?,?,1)',(wid,pid))
                                c.execute('UPDATE warehouse_products SET active=1 WHERE warehouse_id=? AND product_id=?',(wid,pid))
                            else:
                                bal=c.execute("""SELECT COALESCE(SUM(CASE WHEN tx_type='IN' THEN quantity ELSE -quantity END),0)
                                    FROM stock_transactions WHERE warehouse_id=? AND product_id=?""",(wid,pid)).fetchone()[0]
                                if bal>0: raise ValueError(f'Cannot unassign {n}: positive stock exists.')
                                c.execute('UPDATE warehouse_products SET active=0 WHERE warehouse_id=? AND product_id=?',(wid,pid))
                        c.commit(); log_action('Warehouse Assignment Updated',f"{p['name']} -> {', '.join(chosen_wh) or 'none'}"); flash_rerun('Assignments updated.')
                    except Exception as ex: c.rollback(); st.error(str(ex))
                    finally: c.close()
            with details_tab:
                with st.form(f'edit_main_{pid}'):
                    a,b=st.columns(2)
                    new_name=a.text_input('Product Name',value=str(p['name']))
                    new_sku=b.text_input('SKU',value=str(p['sku']))
                    c,d,e2=st.columns(3)
                    type_opts=['IMPORT','TOOLING','LOCAL']
                    new_type=c.selectbox('Product Type',type_opts,index=type_opts.index(str(p['product_type'])) if str(p['product_type']) in type_opts else 0)
                    new_min=d.number_input('Minimum Stock',min_value=0.0,value=float(p['min_stock']),step=1.0)
                    new_cost=e2.number_input('Unit Value / Rate (PKR per unit)',min_value=0.0,value=float(p['unit_cost'] or 0),step=1.0)
                    st.caption(f"Unit: {p['unit']} (fixed once a product exists, so existing stock records stay consistent).")
                    update=st.form_submit_button('Update Product Details')
                if update:
                    if not new_name.strip() or not new_sku.strip(): st.error('Name and SKU required.')
                    else:
                        try:
                            execute('UPDATE products SET name=?,sku=?,min_stock=?,product_type=?,unit_cost=? WHERE id=?',(new_name.strip(),new_sku.strip(),new_min,new_type,new_cost,pid))
                            log_action('Product Updated',f"{new_name.strip()} | SKU {new_sku.strip()} | min {new_min:g} | rate {new_cost:g}")
                            flash_rerun('Product details updated.')
                        except Exception as ex: st.error(str(ex))
                archive_col, confirm_col = st.columns([2,1])
                archive=archive_col.checkbox('Archive this product',key=f'archive_p_confirm_{pid}')
                if archive and confirm_col.button('Confirm Archive',key=f'archive_p_{pid}'):
                    total=query("""SELECT COALESCE(SUM(CASE WHEN tx_type='IN' THEN quantity ELSE -quantity END),0) q
                                   FROM stock_transactions WHERE product_id=?""",(pid,)).iloc[0,0]
                    if abs(float(total))>1e-8: st.error('Cannot archive a product with remaining stock.')
                    else:
                        execute('UPDATE products SET active=0 WHERE id=?',(pid,))
                        log_action('Product Archived',f"{p['name']} | SKU {p['sku']}")
                        flash_rerun('Product archived.')


# ---------- Warehouses ----------
elif menu == "Warehouses":
    st.subheader("🏢 Warehouses")
    st.caption("Manage warehouse names and review warehouse-level stock and user assignments.")

    wh = query("SELECT id, name FROM warehouses ORDER BY name")
    if wh.empty:
        st.info("No warehouses found.")
    else:
        # Summary cards
        total_wh = len(wh)
        total_users = int(query("SELECT COUNT(*) c FROM users WHERE warehouse_id IS NOT NULL").iloc[0,0])
        total_products = int(query("SELECT COUNT(*) c FROM products WHERE active=1").iloc[0,0])
        a, b, c = st.columns(3)
        a.metric("Total Warehouses", total_wh)
        b.metric("Assigned Warehouse Users", total_users)
        c.metric("Active Products", total_products)

    st.markdown("### Add Warehouse")
    with st.form("warehouse_form"):
        c1, c2 = st.columns([3, 1])
        name = c1.text_input("Warehouse Name", placeholder="e.g. Islamabad")
        add = c2.form_submit_button("Add Warehouse", use_container_width=True)

    if add:
        clean_name = name.strip()
        if not clean_name:
            st.error("Warehouse Name is required.")
        else:
            try:
                execute("INSERT INTO warehouses(name) VALUES (?)", (clean_name,))
                log_action("Warehouse Added", clean_name)
                flash_rerun("Warehouse added successfully.")
            except sqlite3.IntegrityError:
                st.error("Warehouse already exists.")

    st.markdown("### Warehouse List")
    wh = query("""
        SELECT w.id ID,
               w.name Warehouse,
               COUNT(DISTINCT u.id) Assigned_Users
        FROM warehouses w
        LEFT JOIN users u ON u.warehouse_id=w.id
        GROUP BY w.id, w.name
        ORDER BY w.name
    """)

    for _, row in wh.iterrows():
        wid = int(row["ID"])
        with st.container(border=True):
            c1, c2, c3 = st.columns([3, 1.3, 1.2])
            c1.markdown(f"**{row['Warehouse']}**")
            c2.metric("Users", int(row["Assigned_Users"]))
            action = c3.selectbox(
                "Action", ["—", "Edit"],
                key=f"warehouse_action_{wid}",
                label_visibility="collapsed"
            )

            if action == "Edit":
                with st.form(f"edit_warehouse_{wid}"):
                    new_name = st.text_input("Warehouse Name", value=str(row["Warehouse"]))
                    save = st.form_submit_button("Save Warehouse Changes", use_container_width=True)

                if save:
                    clean_name = new_name.strip()
                    if not clean_name:
                        st.error("Warehouse Name is required.")
                    else:
                        try:
                            execute("UPDATE warehouses SET name=? WHERE id=?", (clean_name, wid))
                            log_action("Warehouse Renamed", f"#{wid}: {row['Warehouse']} -> {clean_name}")
                            flash_rerun("Warehouse updated successfully.")
                        except sqlite3.IntegrityError:
                            st.error("Warehouse name already exists.")

    st.markdown("### Warehouse Stock Overview")
    overview = query("""
        SELECT w.name Warehouse,
               COUNT(DISTINCT CASE WHEN p.active=1 AND
                   COALESCE((SELECT SUM(CASE WHEN st2.tx_type='IN' THEN st2.quantity
                                             WHEN st2.tx_type='OUT' THEN -st2.quantity ELSE 0 END)
                             FROM stock_transactions st2
                             WHERE st2.warehouse_id=w.id AND st2.product_id=p.id),0) > 0
                   THEN p.id END) Products_In_Stock,
               COALESCE(SUM(CASE WHEN st.tx_type='IN' THEN st.quantity
                                 WHEN st.tx_type='OUT' THEN -st.quantity ELSE 0 END),0) Total_Units
        FROM warehouses w
        LEFT JOIN stock_transactions st ON st.warehouse_id=w.id
        LEFT JOIN products p ON p.id=st.product_id AND p.active=1
        GROUP BY w.id, w.name
        ORDER BY w.name
    """)
    st.dataframe(overview, use_container_width=True, hide_index=True)


# ---------- Users ----------
elif menu == "Users":
    st.subheader("👤 Users")
    st.caption("Create and manage system access. Inactive users cannot sign in. Warehouse Users are restricted to their assigned warehouse.")

    wh = query("SELECT id,name FROM warehouses ORDER BY name")
    wmap = {r["name"]: int(r["id"]) for _, r in wh.iterrows()}

    st.markdown("### Create User")
    with st.form("user_form"):
        c1, c2 = st.columns(2)
        username = c1.text_input("Username")
        password = c2.text_input("Password", type="password")
        c3, c4 = st.columns(2)
        user_role = c3.selectbox("Role", ["Admin", "Warehouse User"])
        warehouse_name = c4.selectbox("Assigned Warehouse", ["All Warehouses"] + list(wmap.keys()))
        add = st.form_submit_button("Create User", use_container_width=True)

    if add:
        clean_username = username.strip()
        if not clean_username or not password:
            st.error("Username and Password are required.")
        elif not valid_password(password):
            st.error("Password must be at least 8 characters and contain at least one letter and one number.")
        elif user_role == "Warehouse User" and warehouse_name == "All Warehouses":
            st.error("Warehouse User must have an assigned warehouse.")
        elif user_role == "Admin" and clean_username.lower() in ("admin", "lahore"):
            st.error("Please create the replacement Admin with a new username, not an old default username.")
        else:
            wid = None if warehouse_name == "All Warehouses" else wmap[warehouse_name]
            try:
                execute("INSERT INTO users(username,password,role,warehouse_id,active) VALUES (?,?,?,?,1)",
                        (clean_username, hash_password(password), user_role, wid))
                log_action("User Created", f"{clean_username} | {user_role} | {warehouse_name}")
                # Once a replacement Admin is successfully created, remove only the
                # two known legacy default accounts. All other users and business data stay intact.
                if user_role == "Admin" and clean_username.lower() not in ("admin", "lahore"):
                    legacy = query("SELECT username FROM users WHERE LOWER(username) IN ('admin','lahore')")
                    if not legacy.empty:
                        execute("DELETE FROM users WHERE LOWER(username) IN ('admin','lahore')")
                        log_action("Legacy Default Accounts Removed", "Removed old default usernames: admin, lahore after replacement Admin creation")
                    st.session_state.username = clean_username
                    st.session_state.role = "Admin"
                    st.session_state.warehouse_id = None
                    st.session_state.default_pw = False
                    flash_rerun("New Admin created. Old default accounts (admin and lahore) have been removed.")
                flash_rerun("User created successfully.")
            except sqlite3.IntegrityError:
                st.error("Username already exists.")

    st.markdown("### User List")
    users = query("""
        SELECT u.id ID,u.username Username,u.role Role,
               COALESCE(w.name,'All Warehouses') Warehouse,
               COALESCE(u.active,1) Active
        FROM users u
        LEFT JOIN warehouses w ON w.id=u.warehouse_id
        ORDER BY u.username
    """)
    current_user_df = query("SELECT id FROM users WHERE username=?", (st.session_state.username,))
    current_uid = int(current_user_df.iloc[0]["id"]) if not current_user_df.empty else None

    for _, row in users.iterrows():
        uid = int(row["ID"])
        is_active = bool(int(row["Active"]))
        with st.container(border=True):
            c1, c2, c3, c4, c5 = st.columns([2.0, 1.35, 1.7, 1.0, 1.5])
            c1.markdown(f"**{row['Username']}**")
            c2.write(str(row["Role"]))
            c3.write(str(row["Warehouse"]))
            c4.markdown("🟢 Active" if is_active else "🔴 Inactive")
            action = c5.selectbox("Action", ["—", "Edit", "Deactivate" if is_active else "Activate", "Delete"],
                                  key=f"user_action_{uid}", label_visibility="collapsed")

            if action == "Edit":
                with st.form(f"edit_user_{uid}"):
                    e1, e2 = st.columns(2)
                    edit_username = e1.text_input("Username", value=str(row["Username"]))
                    new_password = e2.text_input("New Password", type="password", placeholder="Leave blank to keep current password")
                    e3, e4 = st.columns(2)
                    role_options = ["Admin", "Warehouse User"]
                    edit_role = e3.selectbox("Role", role_options, index=role_options.index(str(row["Role"])))
                    wh_options = ["All Warehouses"] + list(wmap.keys())
                    edit_wh = e4.selectbox("Assigned Warehouse", wh_options,
                                           index=wh_options.index(str(row["Warehouse"])) if str(row["Warehouse"]) in wh_options else 0)
                    save_user = st.form_submit_button("Save User Changes", use_container_width=True)
                if save_user:
                    clean_edit_username = edit_username.strip()
                    if not clean_edit_username:
                        st.error("Username is required.")
                    elif edit_role == "Warehouse User" and edit_wh == "All Warehouses":
                        st.error("Warehouse User must have an assigned warehouse.")
                    elif uid == current_uid and edit_role != "Admin":
                        st.error("You cannot remove Admin access from your current account.")
                    elif uid == current_uid and clean_edit_username != st.session_state.username:
                        st.error("You cannot rename the account currently signed in. Sign in with the replacement account first.")
                    elif new_password.strip() and not valid_password(new_password.strip()):
                        st.error("New password must be at least 8 characters and contain at least one letter and one number.")
                    elif clean_edit_username.lower() in ("admin", "lahore") and clean_edit_username.lower() != str(row["Username"]).lower():
                        st.error("The old default usernames are reserved for removal; choose a new username.")
                    else:
                        new_wid = None if edit_wh == "All Warehouses" else wmap[edit_wh]
                        try:
                            if new_password.strip():
                                execute("UPDATE users SET username=?,password=?,role=?,warehouse_id=? WHERE id=?",
                                        (clean_edit_username, hash_password(new_password.strip()), edit_role, new_wid, uid))
                            else:
                                execute("UPDATE users SET username=?,role=?,warehouse_id=? WHERE id=?",
                                        (clean_edit_username, edit_role, new_wid, uid))
                            log_action("User Updated", f"{clean_edit_username} | {edit_role} | {edit_wh}" + (" | password changed" if new_password.strip() else ""))
                            if uid == current_uid:
                                st.session_state.username = clean_edit_username
                                st.session_state.role = edit_role
                                st.session_state.warehouse_id = new_wid
                            flash_rerun("User updated successfully.")
                        except sqlite3.IntegrityError:
                            st.error("Username already exists.")

            elif action == "Deactivate":
                if uid == current_uid:
                    st.error("You cannot deactivate the account currently signed in.")
                elif str(row["Role"]) == "Admin":
                    active_admins = int(query("SELECT COUNT(*) c FROM users WHERE role='Admin' AND active=1").iloc[0]["c"])
                    if active_admins <= 1:
                        st.error("You cannot deactivate the last active Admin account.")
                    else:
                        if st.button(f"Confirm Deactivate {row['Username']}", key=f"confirm_deactivate_{uid}"):
                            execute("UPDATE users SET active=0 WHERE id=?", (uid,))
                            log_action("User Deactivated", str(row["Username"]))
                            flash_rerun("User deactivated. They can no longer sign in.")
                else:
                    if st.button(f"Confirm Deactivate {row['Username']}", key=f"confirm_deactivate_{uid}"):
                        execute("UPDATE users SET active=0 WHERE id=?", (uid,))
                        log_action("User Deactivated", str(row["Username"]))
                        flash_rerun("User deactivated. They can no longer sign in.")

            elif action == "Activate":
                if st.button(f"Confirm Activate {row['Username']}", key=f"confirm_activate_{uid}"):
                    execute("UPDATE users SET active=1 WHERE id=?", (uid,))
                    log_action("User Activated", str(row["Username"]))
                    flash_rerun("User activated successfully.")

            elif action == "Delete":
                if uid == current_uid:
                    st.error("You cannot delete the account currently signed in.")
                elif str(row["Role"]) == "Admin" and is_active:
                    active_admins = int(query("SELECT COUNT(*) c FROM users WHERE role='Admin' AND active=1").iloc[0]["c"])
                    if active_admins <= 1:
                        st.error("You cannot delete the last active Admin account.")
                    elif st.button(f"Confirm Delete {row['Username']}", key=f"confirm_delete_{uid}"):
                        execute("DELETE FROM users WHERE id=?", (uid,))
                        log_action("User Deleted", str(row["Username"]))
                        flash_rerun("User deleted successfully.")
                elif st.button(f"Confirm Delete {row['Username']}", key=f"confirm_delete_{uid}"):
                    execute("DELETE FROM users WHERE id=?", (uid,))
                    log_action("User Deleted", str(row["Username"]))
                    flash_rerun("User deleted successfully.")

    st.markdown("### Access Summary")
    access = query("""
        SELECT role Role,
               COUNT(*) Users,
               SUM(CASE WHEN warehouse_id IS NULL THEN 1 ELSE 0 END) All_Warehouses_Access,
               SUM(CASE WHEN active=1 THEN 1 ELSE 0 END) Active_Users,
               SUM(CASE WHEN active=0 THEN 1 ELSE 0 END) Inactive_Users
        FROM users
        GROUP BY role
        ORDER BY role
    """)
    st.dataframe(access, use_container_width=True, hide_index=True)
