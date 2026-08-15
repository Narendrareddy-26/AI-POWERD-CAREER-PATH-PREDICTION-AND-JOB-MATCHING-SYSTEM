"""
AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM
=======================================================
Run:  streamlit run app.py
"""

import streamlit as st
import pickle, io, re, os, html, importlib
import base64
import json
import time
import numpy as np
import pandas as pd
import plotly.graph_objects as go

try:
    from sqlalchemy import create_engine, text
    from urllib.parse import quote_plus
    SQL_DB_OK = True
except ImportError:
    SQL_DB_OK = False

try:
    import requests; REQUESTS_OK = True
except ImportError:
    REQUESTS_OK = False

_autorefresh_spec = importlib.util.find_spec("streamlit_autorefresh")
if _autorefresh_spec is not None:
    _autorefresh_mod = importlib.import_module("streamlit_autorefresh")
    st_autorefresh = _autorefresh_mod.st_autorefresh
    AUTOREFRESH_OK = True
else:
    AUTOREFRESH_OK = False

try:
    import pdfplumber; PDF_OK = True
except ImportError:
    PDF_OK = False
try:
    from docx import Document as DocxDoc; DOCX_OK = True
except ImportError:
    DOCX_OK = False

st.set_page_config(
    page_title="AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800;900&display=swap');
:root{
    --primary: #3B82F6;
    --primary-dark: #1E40AF;
    --secondary: #6366F1;
    --accent: #EC4899;
    --bg-main: #FFFFFF;
    --bg-secondary: #F8FAFC;
    --text-primary: #0F172A;
    --text-secondary: #475569;
    --text-muted: #64748B;
    --border-color: #E2E8F0;
}
html, body, [class*="css"]{
    font-family:'Inter',sans-serif;
    background-color:#FFFFFF!important;
    background-image:none!important;
}
/* Force light theme everywhere */
*{background-image:none!important;}
/* ===== UNIVERSAL HEADING STYLES ===== */
h1,h2,h3,h4,h5,h6{color:#0F172A!important;font-weight:700!important;letter-spacing:-.01em;}
h1{font-size:2rem!important;font-weight:800!important;}
h2{font-size:1.5rem!important;font-weight:800!important;}
h3{font-size:1.25rem!important;font-weight:700!important;}
h4{font-size:1rem!important;font-weight:700!important;color:#0F172A!important;}
h5{font-size:.9rem!important;font-weight:700!important;}
h6{font-size:.85rem!important;font-weight:600!important;}
p,span,a,label,li{color:#0F172A!important;}
strong,b{color:#0F172A!important;font-weight:700!important;}
[data-testid="stAppViewContainer"]{
    background: #FFFFFF!important;
}
[data-testid="stHeader"]{background:transparent!important;}
[data-testid="stToolbar"]{right:1rem;}
[data-testid="stSidebar"]{
    background:linear-gradient(180deg,#F8FAFC 0%,#FFFFFF 100%)!important;
    border-right:1px solid #DCE3EE;
}
[data-testid="stSidebar"] *{color:#0F172A!important;}
/* Override all Streamlit containers to light theme */
[data-testid="stMainBlockContainer"],[data-testid="stVerticalBlock"],[data-testid="stHorizontalBlock"]{background:#FFFFFF!important;}
div[data-testid="stColumn"]{background:#FFFFFF!important;}
div[role="document"]{background:#FFFFFF!important;}
/* Override all expandable sections */
[data-testid="stExpanderDetails"]{background:#FFFFFF!important;}
button[kind="secondary"]{background:#FFFFFF!important;}
/* Override metric/value boxes */
[data-testid="stMetricValue"]{color:#0F172A!important;}
[data-testid="stMetricLabel"]{color:#0F172A!important;}
/* Make all text in containers visible */
.stMarkdown{color:#0F172A!important;}
.stWrite{color:#0F172A!important;}
/* Override any dark theme remnants */
[class*="css-"]{background-color:transparent!important;}
/* Main content color */
.main{background-color:#FFFFFF!important;}
[data-testid="stSidebar"] *{color:#0F172A!important;}
[data-testid="stSidebar"] label{color:#0F172A!important;font-weight:600!important;}
[data-testid="stSidebar"] h1,[data-testid="stSidebar"] h2,[data-testid="stSidebar"] h3,[data-testid="stSidebar"] h4{color:#0F172A!important;font-weight:800!important;}
[data-testid="stSidebar"] .stRadio > div{
    display:flex;
    flex-direction:column;
    gap:7px;
}
[data-testid="stSidebar"] .stRadio label{
    padding:12px 14px;
    border-radius:10px;
    transition:all .18s ease;
    font-size:.92rem;
    display:block;
    margin:0;
    border:1px solid transparent;
    background:transparent;
    color:#0F172A!important;
    font-weight:600!important;
}
[data-testid="stSidebar"] .stRadio label p{
    margin:0!important;
    font-weight:600!important;
    letter-spacing:.01em;
}
[data-testid="stSidebar"] .stRadio [data-testid="stMarkdownContainer"],
[data-testid="stSidebar"] .stRadio [data-testid="stMarkdownContainer"] *,
[data-testid="stSidebar"] .stRadio label span,
[data-testid="stSidebar"] .stRadio label p{
    background:transparent!important;
}
[data-testid="stSidebar"] .stRadio label:hover{
    background:#EEF4FF;
    border-color:#C7DAFF;
    transform:translateX(2px);
    box-shadow:0 2px 8px rgba(59,130,246,.08);
}
[data-testid="stSidebar"] .stRadio label:has(input:checked){
    background:#E8F1FF;
    border-color:#3B82F6;
    box-shadow:inset 0 0 0 1px #3B82F6,0 3px 10px rgba(59,130,246,.16);
    color:#0F172A!important;
    font-weight:700!important;
}
[data-testid="stSidebar"] .stRadio label:has(input:checked) p{color:#1D4ED8!important;font-weight:700!important;}
[data-testid="stSidebar"] .stRadio [data-baseweb="radio"] > div:first-child{
    display:none!important;
}
[data-testid="stSidebar"] .stRadio [data-baseweb="radio"] div[aria-checked="true"]{
    box-shadow:0 0 0 2px #3B82F6;
    border-color:#3B82F6!important;
}
.sec-header{background:#3B82F6;color:#FFFFFF!important;padding:16px 24px;border-radius:14px;margin-bottom:28px;font-size:1.15rem;font-weight:800!important;box-shadow:0 4px 12px rgba(59,130,246,.15);}
.kpi{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:18px;padding:22px 24px;text-align:center;box-shadow:0 2px 8px rgba(0,0,0,.06);transition:all .2s;}
.kpi:hover{transform:translateY(-2px);box-shadow:0 4px 12px rgba(59,130,246,.12);}
.kpi .icon{font-size:1.9rem;margin-bottom:8px;}
.kpi .val{font-size:2.2rem;font-weight:900;margin:2px 0;color:#0F172A;}
.kpi .lbl{font-size:.75rem;color:#475569;text-transform:uppercase;letter-spacing:.04em;font-weight:700;}
.kpi.compact{
    padding:14px 16px;
    border-radius:14px;
    min-height:130px;
    display:flex;
    flex-direction:column;
    justify-content:center;
    background:#F8FAFC;
    border:1px solid #E2E8F0;
}
.kpi.compact .icon{font-size:1.45rem;margin-bottom:4px;line-height:1;}
.kpi.compact .val{font-size:1.7rem;margin:0;line-height:1.15;color:#0F172A;font-weight:800;}
.kpi.compact .lbl{font-size:.66rem;letter-spacing:.03em;color:#475569;font-weight:700;}
.form-card{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:14px;padding:12px 14px;margin:14px 0 10px;}
.form-card .form-title{display:inline-flex;align-items:center;gap:8px;background:#3B82F6;color:#FFFFFF;border:1px solid #3B82F6;border-radius:10px;padding:8px 12px;margin:0;font-size:.84rem;font-weight:700!important;letter-spacing:.02em;text-transform:none;}
.profile-side-card{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:14px;padding:14px 16px;margin-top:16px;max-width:300px;margin-left:auto;margin-right:auto;box-shadow:0 2px 8px rgba(0,0,0,.05);}
.profile-side-card .meta{font-size:.66rem;color:#475569;text-transform:uppercase;letter-spacing:.07em;margin:0 0 8px;font-weight:700;}
.profile-side-card .value{font-size:1.9rem;font-weight:800;line-height:1;color:#0F172A;margin:0 0 6px;}
.profile-side-card .label{font-size:.9rem;font-weight:700;margin:0 0 4px;color:#0F172A;}
.profile-side-card .note{font-size:.72rem;color:#475569;margin:0;line-height:1.4;font-weight:600;}
.profile-side-card .status-chip{display:inline-block;padding:4px 10px;border-radius:999px;font-size:.68rem;font-weight:700;letter-spacing:.02em;margin-bottom:8px;background:#3B82F6;color:#FFFFFF;}
.badge{display:inline-block;border-radius:20px;padding:4px 12px;font-size:.76rem;margin:3px;font-weight:600;}
.badge.has{background:#ECFDF5;color:#047857;border:1px solid #10B981;font-weight:700;}
.badge.miss{background:#FEF2F2;color:#991B1B;border:1px solid #DC2626;font-weight:700;}
.badge.neu{background:#EFF6FF;color:#3B82F6;border:1px solid #BFDBFE;font-weight:700;}
.pbar-wrap{background:#F8FAFC;border-radius:999px;height:34px;overflow:hidden;width:100%;border:1px solid #E2E8F0;}
.pbar-fill{height:100%;border-radius:999px;display:flex;align-items:center;padding-left:16px;color:#FFFFFF;font-weight:700;font-size:.9rem;background:#3B82F6;}
.result-box{border-radius:20px;padding:32px;text-align:center;margin:16px 0;background:#F0F4FF;border:2px solid #3B82F6;color:#0F172A;}
.result-box h3,.result-box h2{color:#0F172A!important;font-weight:800!important;}
.profile-hero{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:20px;padding:24px 26px;box-shadow:0 4px 12px rgba(0,0,0,.05);}
.profile-head{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;flex-wrap:wrap;margin-bottom:8px;}
.profile-name{color:#0F172A;margin:0;font-size:1.55rem;font-weight:800;letter-spacing:-.01em;}
.profile-role{display:inline-flex;align-items:center;background:#3B82F6;border:1px solid #3B82F6;border-radius:999px;padding:4px 10px;font-size:.7rem;color:#FFFFFF;text-transform:uppercase;letter-spacing:.05em;font-weight:700;}
.profile-meta{color:#475569;font-size:.82rem;margin:0 0 14px;line-height:1.5;font-weight:600;}
.stat-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin:14px 0 18px;}
.stat-item{background:#F8FAFC;border-radius:12px;padding:12px 10px;text-align:center;border:1px solid #E2E8F0;}
.stat-item .sv{font-size:1.35rem;font-weight:800;margin:0;color:#0F172A;}
.stat-item .sk{font-size:.68rem;color:#475569;margin:4px 0 0;text-transform:uppercase;letter-spacing:.05em;font-weight:700;}
.ctag{display:inline-flex;align-items:center;gap:6px;background:#EFF6FF;border:1px solid #BFDBFE;border-radius:8px;padding:6px 11px;font-size:.78rem;margin:3px;color:#3B82F6;font-weight:700;}
.profile-section{color:#0F172A;font-size:.78rem;margin:10px 0 6px;font-weight:800;text-transform:uppercase;letter-spacing:.06em;}
.pp-shell{display:grid;gap:14px;}
.pp-header{background:#FFFFFF;border:1px solid #D9E2EF;border-radius:16px;padding:16px 18px;box-shadow:0 4px 14px rgba(15,23,42,.05);}
.pp-title-row{display:flex;justify-content:space-between;align-items:flex-start;gap:12px;flex-wrap:wrap;}
.pp-title{margin:0;font-size:1.2rem;font-weight:800;color:#0F172A!important;letter-spacing:-.01em;}
.pp-sub{margin:6px 0 0;font-size:.84rem;color:#475569!important;font-weight:600;line-height:1.45;}
.pp-chip{display:inline-flex;align-items:center;gap:6px;background:#EFF6FF;border:1px solid #BFDBFE;color:#1D4ED8;border-radius:999px;padding:6px 10px;font-size:.72rem;font-weight:700;text-transform:uppercase;letter-spacing:.04em;}
.pp-steps{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;}
.pp-step{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:12px;padding:10px 12px;}
.pp-step-k{font-size:.66rem;color:#64748B;text-transform:uppercase;letter-spacing:.07em;font-weight:700;margin:0 0 4px;}
.pp-step-v{font-size:.84rem;color:#0F172A;font-weight:700;margin:0;}
.pp-grid{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:10px;align-items:stretch;}
.pp-kpi{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:12px;padding:12px 12px 11px;min-height:124px;display:flex;flex-direction:column;justify-content:flex-start;}
.pp-kpi-lbl{font-size:.7rem;color:#64748B;text-transform:uppercase;letter-spacing:.05em;font-weight:700;margin:0 0 8px;}
.pp-kpi-val{font-size:1.55rem;color:#0F172A;font-weight:800;margin:0;line-height:1.1;}
.pp-kpi-val--text{font-size:1.95rem;line-height:1.05;}
.pp-kpi-hint{font-size:.7rem;color:#475569;margin:7px 0 0;font-weight:600;}
.pp-cta-wrap{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:14px;padding:14px 15px;}
.pp-cta-note{margin:8px 0 0;color:#475569!important;font-size:.78rem;font-weight:600;}
.pp-result{background:#FFFFFF;border:1px solid #D6E0EE;border-radius:16px;padding:18px 18px 16px;box-shadow:0 4px 14px rgba(15,23,42,.05);}
.pp-result-top{display:flex;justify-content:space-between;gap:12px;align-items:flex-start;flex-wrap:wrap;}
.pp-result-title{margin:0;font-size:.9rem;color:#64748B;text-transform:uppercase;letter-spacing:.08em;font-weight:700;}
.pp-score{margin:6px 0 0;font-size:3rem;line-height:1;color:#0F172A;font-weight:900;}
.pp-band{margin:8px 0 0;display:inline-flex;align-items:center;padding:5px 10px;border-radius:999px;font-size:.72rem;font-weight:800;letter-spacing:.04em;text-transform:uppercase;}
.pp-msg{margin:0;color:#334155;font-size:.84rem;line-height:1.55;font-weight:600;max-width:520px;}
.pp-actions{display:grid;gap:10px;margin-top:10px;}
.pp-action{background:#F8FAFC;border:1px solid #E2E8F0;border-left:4px solid #94A3B8;border-radius:10px;padding:10px 12px;}
.pp-action h5{margin:0 0 4px;font-size:.83rem;color:#0F172A!important;font-weight:800!important;}
.pp-action p{margin:0;font-size:.78rem;color:#475569!important;line-height:1.5;font-weight:600;}
.cp-model-card{background:#FFFFFF;border:1px solid #D8E2EF;border-radius:14px;padding:16px 18px;margin:12px 0;box-shadow:0 2px 8px rgba(15,23,42,.05);}
.cp-model-title{margin:0 0 9px;color:#1D4ED8!important;font-size:.74rem;text-transform:uppercase;letter-spacing:.06em;font-weight:800!important;}
.cp-model-subtitle{margin:13px 0 8px;color:#334155!important;font-size:.72rem;text-transform:uppercase;letter-spacing:.05em;font-weight:700!important;}
.cp-model-vocab{margin:12px 0 0;color:#475569!important;font-size:.76rem;line-height:1.5;font-weight:600;}
.ra-suggestion{background:#FFFBEB;border:1px solid #FCD34D;border-left:4px solid #F59E0B;border-radius:10px;padding:10px 14px;margin-bottom:8px;color:#92400E;font-size:.85rem;font-weight:600;}
.ra-empty{background:#FFFFFF;border:1px dashed #CBD5E1;border-radius:16px;padding:40px;text-align:center;margin-top:20px;}
.ra-empty-title{color:#0F172A!important;margin:0 0 8px;font-size:1rem;font-weight:800!important;}
.ra-empty-sub{color:#64748B!important;font-size:.82rem;margin:0;font-weight:600;}
.lj-live-pill{display:inline-flex;align-items:center;gap:8px;background:#ECFDF5;border:1px solid #86EFAC;color:#166534;border-radius:999px;padding:6px 11px;font-size:.75rem;font-weight:800;letter-spacing:.02em;}
.lj-live-dot{width:8px;height:8px;border-radius:50%;background:#22C55E;box-shadow:0 0 0 5px rgba(34,197,94,.15);}
.lj-filter-cap{margin:6px 0 12px;color:#64748B!important;font-size:.79rem;font-weight:600;}
.lj-card{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:16px;padding:16px 18px;margin:0 0 12px;box-shadow:0 2px 8px rgba(15,23,42,.06);transition:all .18s ease;}
.lj-card:hover{transform:translateY(-2px);border-color:#BFDBFE;box-shadow:0 10px 22px rgba(59,130,246,.13);}
.lj-head{display:flex;justify-content:space-between;gap:14px;align-items:flex-start;}
.lj-main{display:flex;gap:12px;align-items:flex-start;min-width:0;}
.lj-logo{width:44px;height:44px;border-radius:12px;background:linear-gradient(135deg,#DBEAFE,#BFDBFE);border:1px solid #93C5FD;display:flex;align-items:center;justify-content:center;font-size:.88rem;font-weight:900;color:#1E3A8A;flex-shrink:0;}
.lj-title{margin:0;font-size:1.02rem;font-weight:800;color:#0F172A!important;line-height:1.25;}
.lj-meta{margin:4px 0 0;color:#475569!important;font-size:.8rem;font-weight:600;line-height:1.45;}
.lj-chips{display:flex;gap:7px;flex-wrap:wrap;margin-top:10px;}
.lj-chip{display:inline-flex;align-items:center;border-radius:999px;padding:4px 10px;font-size:.7rem;font-weight:700;border:1px solid #D1D5DB;background:#F8FAFC;color:#334155;}
.lj-chip-role{border-color:#BFDBFE;background:#EFF6FF;color:#1D4ED8;}
.lj-chip-dept{border-color:#C7D2FE;background:#EEF2FF;color:#4338CA;}
.lj-chip-work{border-color:#BBF7D0;background:#ECFDF5;color:#166534;}
.lj-chip-exp{border-color:#FDE68A;background:#FFFBEB;color:#92400E;}
.lj-score{display:inline-flex;align-items:center;gap:5px;padding:5px 9px;border-radius:999px;font-size:.72rem;font-weight:800;letter-spacing:.02em;}
.lj-score-high{background:#DCFCE7;color:#166534;border:1px solid #86EFAC;}
.lj-score-mid{background:#FEF3C7;color:#92400E;border:1px solid #FCD34D;}
.lj-score-low{background:#FEE2E2;color:#991B1B;border:1px solid #FCA5A5;}
.lj-posted{margin:8px 0 0;color:#64748B!important;font-size:.72rem;font-weight:700;text-align:right;}
.lj-actions{display:flex;align-items:center;gap:8px;margin-top:12px;}
.lj-btn{display:inline-flex;align-items:center;justify-content:center;border-radius:10px;padding:8px 12px;font-size:.76rem;font-weight:800;text-decoration:none!important;transition:all .15s ease;}
.lj-btn-primary{background:#3B82F6;color:#FFFFFF!important;border:1px solid #3B82F6;}
.lj-btn-primary:hover{background:#1E40AF;border-color:#1E40AF;}
.lj-btn-secondary{background:#FFFFFF;color:#1D4ED8!important;border:1px solid #BFDBFE;}
.lj-btn-secondary:hover{background:#EFF6FF;border-color:#60A5FA;}
.lj-bookmark{width:34px;height:34px;border-radius:10px;border:1px solid #E2E8F0;background:#FFFFFF;display:flex;align-items:center;justify-content:center;color:#64748B;font-size:.9rem;}
.lj-skeleton{background:linear-gradient(90deg,#F1F5F9 0%,#E2E8F0 50%,#F1F5F9 100%);background-size:200% 100%;animation:ljpulse 1.4s infinite;border-radius:10px;}
@keyframes ljpulse{0%{background-position:200% 0;}100%{background-position:-200% 0;}}
.dash-ad-shell{margin-top:20px;background:#FFFFFF;border:1px solid #E2E8F0;border-radius:18px;padding:14px 0 12px;overflow:hidden;box-shadow:0 8px 22px rgba(15,23,42,.06);}
.dash-ad-head{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:0 16px 12px;}
.dash-ad-title{margin:0;font-size:.86rem;font-weight:800;color:#0F172A!important;letter-spacing:.02em;text-transform:uppercase;}
.dash-ad-note{margin:0;font-size:.74rem;color:#64748B!important;font-weight:600;}
.dash-ad-track-wrap{overflow:hidden;position:relative;}
.dash-ad-track{display:flex;gap:12px;will-change:transform;animation:dashads 42s linear infinite;padding:2px 16px 10px;}
.dash-ad-card{display:flex;align-items:center;gap:10px;min-width:300px;background:#F8FAFC;border:1px solid #DCE5F3;border-radius:14px;padding:10px 12px;text-decoration:none!important;box-shadow:0 2px 7px rgba(15,23,42,.05);}
.dash-ad-logo-badge{width:48px;height:48px;border-radius:12px;background:#F3F4F6;display:flex;align-items:center;justify-content:center;font-size:.88rem;font-weight:900;color:#1F2937;flex-shrink:0;border:1px solid #E5E7EB;box-shadow:0 2px 6px rgba(0,0,0,.08);}
.dash-ad-logo{width:48px;height:48px;border-radius:12px;object-fit:contain;border:1px solid #E5E7EB;background:#F9FAFB;padding:6px;flex-shrink:0;}
.dash-ad-company{margin:0;font-size:.78rem;color:#0F172A!important;font-weight:800;line-height:1.25;}
.dash-ad-role{margin:2px 0 0;font-size:.72rem;color:#334155!important;font-weight:700;}
.dash-ad-meta{margin:3px 0 0;font-size:.68rem;color:#64748B!important;font-weight:600;}
@keyframes dashads{0%{transform:translateX(0);}100%{transform:translateX(-50%);}}
@media (max-width: 900px){
    .stat-grid{grid-template-columns:repeat(2,minmax(0,1fr));}
    .pp-grid{grid-template-columns:repeat(2,minmax(0,1fr));}
    .pp-steps{grid-template-columns:1fr;}
    .dash-ad-card{min-width:240px;}
}
.profile-dashboard{display:grid;gap:14px;}
.profile-panel{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:18px;padding:18px 20px;box-shadow:0 2px 8px rgba(0,0,0,.05);}
.pd-header{display:grid;grid-template-columns:78px 1fr;gap:14px;align-items:start;}
.pd-avatar{width:78px;height:78px;border-radius:50%;display:flex;align-items:center;justify-content:center;background:#3B82F6;color:#FFFFFF;font-size:1.35rem;font-weight:800;border:2px solid #BFDBFE;}
.pd-avatar{overflow:hidden;}
.pd-avatar-img{width:100%;height:100%;object-fit:cover;display:block;}
.pd-name{margin:0;color:#0F172A!important;font-size:1.55rem;font-weight:800;letter-spacing:-.01em;}
.pd-role{margin:3px 0 8px;color:#3B82F6!important;font-size:.86rem;font-weight:700;}
.pd-contact{margin:0;color:#0F172A!important;font-size:.83rem;line-height:1.5;font-weight:600;}
.pd-links{margin-top:10px;display:flex;align-items:center;gap:10px;flex-wrap:wrap;}
.pd-link{color:#3B82F6!important;text-decoration:none;font-size:.8rem;font-weight:600;}
.pd-link:hover{text-decoration:underline;}
.pd-resume-btn{display:inline-flex;align-items:center;justify-content:center;padding:7px 12px;border-radius:8px;background:#3B82F6;color:#FFFFFF;text-decoration:none;font-size:.78rem;font-weight:700;border:1px solid #3B82F6;}
.pd-resume-btn:hover{background:#1E40AF;}
.pd-stats{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;}
.pd-stat{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:12px;padding:12px;text-align:left;}
.pd-stat-top{display:flex;align-items:center;justify-content:space-between;color:#0F172A!important;font-size:.82rem;font-weight:800;margin-bottom:8px;}
.pd-stat-value{color:#0F172A!important;font-size:1.35rem;font-weight:800;line-height:1;}
.pd-grid-2{display:grid;grid-template-columns:1fr 1fr;gap:12px;}
.pd-section-card{background:#FFFFFF;border:1px solid #E2E8F0;border-radius:12px;padding:14px 14px 12px;}
.pd-section-title{margin:0 0 9px;color:#0F172A!important;font-size:.84rem;font-weight:800!important;text-transform:uppercase;letter-spacing:.06em;}
.pd-about{margin:0;color:#0F172A!important;font-size:.84rem;line-height:1.65;font-weight:600;}
.pd-chips{display:flex;flex-wrap:wrap;gap:8px;}
.pd-chip{background:#EFF6FF;border:1px solid #BFDBFE;color:#3B82F6;border-radius:999px;padding:5px 11px;font-size:.74rem;font-weight:600;}
.pd-projects{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;}
.pd-project-card{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:10px;padding:11px 12px;}
.pd-project-title{margin:0 0 5px;color:#0F172A!important;font-size:.86rem;font-weight:800!important;}
.pd-project-desc{margin:0 0 8px;color:#0F172A!important;font-size:.76rem;line-height:1.45;font-weight:600;}
.pd-project-meta{margin:0 0 8px;color:#475569!important;font-size:.73rem;font-weight:600;}
.pd-project-link{color:#3B82F6!important;text-decoration:none;font-size:.74rem;font-weight:700;}
.pd-project-link:hover{text-decoration:underline;}
.pd-certs{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;}
.pd-cert-card{background:#F8FAFC;border:1px solid #E2E8F0;border-radius:10px;padding:10px 11px;}
.pd-cert-name{margin:0;color:#0F172A!important;font-size:.78rem;font-weight:800!important;line-height:1.4;}
.pd-cert-platform{margin:3px 0 0;color:#3B82F6!important;font-size:.7rem;font-weight:600;text-transform:uppercase;letter-spacing:.05em;}
@media (max-width: 980px){
    .pd-stats{grid-template-columns:repeat(2,minmax(0,1fr));}
    .pd-grid-2{grid-template-columns:1fr;}
    .pd-projects,.pd-certs{grid-template-columns:1fr;}
}
@media (max-width: 640px){
    .pd-header{grid-template-columns:1fr;}
    .pd-avatar{width:64px;height:64px;font-size:1.1rem;}
}
.jcard{background:#FFFFFF;border:2px solid #E2E8F0;border-radius:16px;padding:20px 22px;margin-bottom:14px;transition:all .2s;box-shadow:0 2px 8px rgba(0,0,0,.05);}
.jcard:hover{border-color:#3B82F6;box-shadow:0 4px 12px rgba(59,130,246,.12);transform:translateY(-2px);}
.jcard h4{color:#0F172A!important;margin:0 0 6px;font-size:1.05rem;font-weight:800!important;letter-spacing:-.01em;}
.jcard h5{color:#0F172A!important;font-size:1rem;font-weight:700!important;}
.step-card{background:#EFF6FF;border-left:4px solid #3B82F6;border-radius:0 12px 12px 0;padding:16px 20px;margin-bottom:10px;}
.step-card h3,.step-card h4{color:#0F172A!important;font-weight:800!important;}
.alert-info{background:#EFF6FF;border:1px solid #BFDBFE;border-radius:12px;padding:14px 18px;margin:12px 0;color:#0F172A;font-size:.88rem;font-weight:700;}
.alert-success{background:#ECFDF5;border:1px solid #10B981;border-radius:12px;padding:14px 18px;margin:12px 0;color:#047857;font-size:.88rem;font-weight:700;}
.alert-warn{background:#FFFBEB;border:1px solid #F59E0B;border-radius:12px;padding:14px 18px;margin:12px 0;color:#92400E;font-size:.88rem;font-weight:700;}
hr{border-color:#E2E8F0!important;}
[data-testid="metric-container"]{background:#FFFFFF!important;border:1px solid #E2E8F0!important;border-radius:12px!important;padding:14px!important;color:#0F172A!important;}
/* Fix card containers */
div[data-testid*="Container"]{background:#FFFFFF!important;}
/* Button containers */
[data-testid="stButtonContainer"]{background:transparent!important;}
/* All text colors */
.stMarkdown h1, .stMarkdown h2, .stMarkdown h3, .stMarkdown h4, .stMarkdown h5, .stMarkdown h6{color:#0F172A!important;}
/* Fix expander */
[data-testid="stExpander"]{background:#FFFFFF!important;border:1px solid #E2E8F0!important;}
/* Radio buttons and checkboxes */
[data-testid="stRadio"]{background:transparent!important;}
[data-testid="stCheckbox"]{background:transparent!important;}
[data-testid="stTextInput"] input,
[data-testid="stNumberInput"] input,
[data-testid="stTextArea"] textarea{
    background:#FFFFFF!important;
    color:#0F172A!important;
    border:1px solid #CBD5E1!important;
    border-radius:10px!important;
    font-weight:600!important;
}
[data-testid="stNumberInput"] > div{
    background:#FFFFFF!important;
    border:1px solid #CBD5E1!important;
    border-radius:10px!important;
}
[data-testid="stTextInput"] input::placeholder,
[data-testid="stNumberInput"] input::placeholder,
[data-testid="stTextArea"] textarea::placeholder{
    color:#94A3B8!important;
    opacity:1!important;
}
[data-testid="stTextInput"] input:focus,
[data-testid="stNumberInput"] input:focus,
[data-testid="stTextArea"] textarea:focus{
    border-color:#3B82F6!important;
    box-shadow:0 0 0 3px rgba(59,130,246,.1)!important;
}
[data-testid="stSelectbox"] [data-baseweb="select"] > div,
[data-testid="stMultiSelect"] [data-baseweb="select"] > div{
    background:#FFFFFF!important;
    border:1px solid #CBD5E1!important;
    border-radius:10px!important;
    color:#0F172A!important;
    font-weight:600!important;
}
[data-testid="stSlider"] [data-baseweb="slider"]{
    padding-top:6px!important;
    padding-bottom:2px!important;
}
[data-testid="stSlider"] [data-baseweb="slider"] > div > div{
    height:6px!important;
    border-radius:999px!important;
}
[data-testid="stSlider"] [data-baseweb="slider"] > div > div:first-child{
    background:#CBD5E1!important;
}
[data-testid="stSlider"] [data-baseweb="slider"] > div > div:nth-child(2){
    background:#60A5FA!important;
}
[data-testid="stSlider"] [role="slider"]{
    background:#3B82F6!important;
    border:2px solid #FFFFFF!important;
    box-shadow:0 0 0 2px rgba(59,130,246,.25)!important;
}
[data-testid="stSlider"] [data-testid="stTickBar"]{
    color:#64748B!important;
}
[data-testid="stSelectbox"] [data-baseweb="select"] span,
[data-testid="stSelectbox"] [data-baseweb="select"] div,
[data-testid="stMultiSelect"] [data-baseweb="select"] span,
[data-testid="stMultiSelect"] [data-baseweb="select"] div{
    color:#0F172A!important;
    font-weight:600!important;
}
[data-testid="stSelectbox"] [data-baseweb="select"] svg,
[data-testid="stMultiSelect"] [data-baseweb="select"] svg{
    fill:#64748B!important;
}
[data-testid="stSelectbox"] [data-baseweb="select"] > div:focus-within,
[data-testid="stMultiSelect"] [data-baseweb="select"] > div:focus-within{
    border-color:#3B82F6!important;
    box-shadow:0 0 0 3px rgba(59,130,246,.1)!important;
}
div[role="listbox"]{
    background:#FFFFFF!important;
    border:1px solid #E2E8F0!important;
    border-radius:10px!important;
    box-shadow:0 4px 12px rgba(0,0,0,.1)!important;
}
div[role="option"]{
    background:#FFFFFF!important;
    color:#0F172A!important;
    font-weight:600!important;
    opacity:1!important;
    text-shadow:none!important;
    -webkit-font-smoothing:antialiased;
}
div[role="listbox"] [role="option"],
div[role="listbox"] [role="option"] *,
[data-baseweb="popover"] [role="option"],
[data-baseweb="popover"] [role="option"] *,
[data-baseweb="menu"] li,
[data-baseweb="menu"] li *,
[data-baseweb="select"] [role="option"],
[data-baseweb="select"] [role="option"] *{
    color:#0F172A!important;
    opacity:1!important;
    filter:none!important;
    text-shadow:none!important;
    font-weight:700!important;
    -webkit-text-fill-color:#0F172A!important;
    -webkit-font-smoothing:antialiased;
    text-rendering:optimizeLegibility;
}
div[role="option"]:hover{
    background:#F0F4FF!important;
}
div[role="option"][aria-selected="true"]{
    background:#EFF6FF!important;
    color:#3B82F6!important;
}
div[role="listbox"] [role="option"][aria-selected="true"],
div[role="listbox"] [role="option"][aria-selected="true"] *,
[data-baseweb="menu"] li[aria-selected="true"],
[data-baseweb="menu"] li[aria-selected="true"] *{
    color:#3B82F6!important;
    -webkit-text-fill-color:#3B82F6!important;
}
[data-testid="stMultiSelect"] [data-baseweb="tag"]{
    background:#EFF6FF!important;
    border:1px solid #BFDBFE!important;
    border-radius:8px!important;
    color:#3B82F6!important;
}
[data-testid="stMultiSelect"] [data-baseweb="tag"] span,
[data-testid="stMultiSelect"] [data-baseweb="tag"] div,
[data-testid="stMultiSelect"] [data-baseweb="tag"] svg{
    color:#3B82F6!important;
    fill:#3B82F6!important;
}
[data-testid="stMultiSelect"] [data-baseweb="tag"]:hover{
    background:#DBEAFE!important;
    border-color:#60A5FA!important;
}
[data-testid="stFormSubmitButton"] button{background:#3B82F6!important;color:#FFFFFF!important;border:1px solid #3B82F6!important;border-radius:12px!important;font-weight:700!important;letter-spacing:.01em;box-shadow:0 4px 12px rgba(59,130,246,.2);}
[data-testid="stFormSubmitButton"] button:hover{background:#1E40AF!important;border-color:#1E40AF!important;transform:translateY(-1px);}
[data-testid="stFormSubmitButton"] button *{
    color:#FFFFFF!important;
    background:transparent!important;
    -webkit-text-fill-color:#FFFFFF!important;
}
[data-testid="stButton"] button{
    background:#3B82F6!important;
    color:#FFFFFF!important;
    border:1px solid #3B82F6!important;
    border-radius:12px!important;
    font-weight:700!important;
    letter-spacing:.01em;
    box-shadow:0 4px 12px rgba(59,130,246,.2);
}
[data-testid="stButton"] button *{
    color:#FFFFFF!important;
    background:transparent!important;
    -webkit-text-fill-color:#FFFFFF!important;
}
[data-testid="stButton"] button:hover{
    background:#1E40AF!important;
    border-color:#1E40AF!important;
    transform:translateY(-1px);
}
[data-testid="stButton"] button:active{
    transform:translateY(0);
    box-shadow:0 2px 8px rgba(59,130,246,.15);
}
[data-testid="stMainBlockContainer"]{padding-top:1.1rem;}
</style>
""", unsafe_allow_html=True)

# ── Load models ───────────────────────────────────────────────────────────────
@st.cache_resource
def load_models():
    base = os.path.dirname(os.path.abspath(__file__))
    for fn in ["placement_model.pkl", "placement_encoders.pkl", "career_model.pkl"]:
        if not os.path.exists(os.path.join(base, fn)):
            st.error(f"❌ {fn} not found. Run `python train_models.py` first."); st.stop()
    with open(os.path.join(base, "placement_model.pkl"), "rb") as f: pm = pickle.load(f)
    with open(os.path.join(base, "placement_encoders.pkl"), "rb") as f: pe = pickle.load(f)
    with open(os.path.join(base, "career_model.pkl"), "rb") as f: ca = pickle.load(f)
    return pm, pe, ca

placement_model, placement_enc, career_arts = load_models()

@st.cache_data
def load_data():
    base = os.path.dirname(os.path.abspath(__file__))
    dp = pd.read_csv(os.path.join(base, "Job_Placement_Data.csv")) if os.path.exists(os.path.join(base, "Job_Placement_Data.csv")) else pd.DataFrame()
    dc = pd.read_csv(os.path.join(base, "career_path_data.csv")) if os.path.exists(os.path.join(base, "career_path_data.csv")) else pd.DataFrame()
    return dp, dc

df_place, df_career = load_data()

def predict_placement(gender, ssc_p, ssc_b, hsc_p, hsc_b, hsc_s, deg_p, deg_t, workex, etest_p, spec, mba_p):
    enc = placement_enc
    def se(le, v): return le.transform([v])[0] if v in le.classes_ else 0
    X = [[se(enc["gender"],gender),ssc_p,se(enc["ssc_board"],ssc_b),hsc_p,se(enc["hsc_board"],hsc_b),
          se(enc["hsc_subject"],hsc_s),deg_p,se(enc["undergrad_degree"],deg_t),
          se(enc["work_experience"],workex),etest_p,se(enc["specialisation"],spec),mba_p]]
    proba = placement_model.predict_proba(X)[0]
    classes = list(getattr(placement_model, "classes_", []))
    placed_idx = classes.index(1) if 1 in classes else (1 if len(proba) > 1 else 0)
    return float(proba[placed_idx] * 100), placement_model.predict(X)[0]

def predict_career(deg_type, spec, skills_list, mba_pct):
    m=career_arts["model"]; le_car=career_arts["label_encoder"]; mlb=career_arts["mlb"]
    le_deg=career_arts["le_degree"]; le_sp=career_arts["le_spec"]
    d_enc=le_deg.transform([deg_type])[0] if deg_type in le_deg.classes_ else 0
    s_enc=le_sp.transform([spec])[0] if spec in le_sp.classes_ else 0
    filt=[s for s in skills_list if s in set(career_arts["all_skills"])]
    sv=mlb.transform([filt])
    X=np.hstack([[d_enc,s_enc,mba_pct],sv[0]]).reshape(1,-1)
    proba=m.predict_proba(X)[0]
    return sorted(zip(le_car.classes_,proba*100),key=lambda x:x[1],reverse=True)

# ── Knowledge Base ─────────────────────────────────────────────────────────────
ROLE_DATA = {
    "Data Analyst":       {"skills":["Python","SQL","Excel","Statistics","Power BI","Tableau","Data Analysis"],"courses":["Google Data Analytics – Coursera (free)","SQL Mode Tutorial","Power BI – Microsoft Learn"],"demand":"High","salary":"₹4–12 LPA","trend":"📈 BFSI & e-commerce entry roles"},
    "Data Scientist":     {"skills":["Python","ML","Statistics","SQL","DL","NLP"],"courses":["IBM Data Science – Coursera","Fast.ai (free)","Kaggle Learn"],"demand":"Very High","salary":"₹8–22 LPA","trend":"🔥 LLM + RAG most demanded 2026"},
    "ML Engineer":        {"skills":["Python","ML","DL","Docker","AWS","APIs"],"courses":["DeepLearning.AI MLOps Specialization","Hugging Face Course (free)","AWS ML Cert"],"demand":"Very High","salary":"₹10–28 LPA","trend":"🚀 Top-paid fresher role India 2026"},
    "Software Engineer":  {"skills":["Python","Java","DSA","OOPS","SQL","Git"],"courses":["CS50 Harvard (free)","Java Masterclass – Udemy","LeetCode 150"],"demand":"Very High","salary":"₹6–18 LPA","trend":"🔥 Evergreen — GenAI skills added"},
    "Backend Developer":  {"skills":["Python","Django","APIs","SQL","Docker","Git"],"courses":["Django REST – Udemy","FastAPI Official Docs","PostgreSQL Tutorial"],"demand":"High","salary":"₹6–15 LPA","trend":"📈 API + microservices growing"},
    "Cloud Engineer":     {"skills":["AWS","Cloud","DevOps","Linux","Docker","Kubernetes"],"courses":["AWS Cloud Practitioner (free)","Google ACE","KodeKloud DevOps"],"demand":"Very High","salary":"₹7–20 LPA","trend":"☁️ Cloud-native up 40% YoY"},
    "Business Analyst":   {"skills":["Excel","SQL","Communication","Power BI","Finance"],"courses":["Business Analysis – Coursera","Excel Analytics","SQL Mode"],"demand":"High","salary":"₹5–12 LPA","trend":"📊 Bridge role: CS + communication"},
    "HR Executive":       {"skills":["Communication","HRMS","Management","Excel"],"courses":["HR Analytics – Coursera","People Analytics – Wharton"],"demand":"Medium","salary":"₹3–8 LPA","trend":"📋 Stable demand in corporates"},
    "Marketing Analyst":  {"skills":["Marketing","Sales","Strategy","Excel","Communication"],"courses":["Google Digital Marketing (free)","HubSpot Academy (free)"],"demand":"Medium","salary":"₹4–10 LPA","trend":"📣 D2C brand roles growing"},
    "Content Specialist": {"skills":["Writing","Communication","Content","Management"],"courses":["Content Writing – Udemy","SEO Fundamentals – Moz"],"demand":"Medium","salary":"₹3–8 LPA","trend":"✍️ Content + AI combo in demand"},
}
ATS_KW = {
    "Data Analyst":       ["sql","excel","python","power bi","tableau","statistics","data analysis","kpi"],
    "Data Scientist":     ["machine learning","deep learning","python","nlp","statistics","tensorflow","scikit-learn"],
    "ML Engineer":        ["mlops","pytorch","docker","kubernetes","aws","model deployment","feature engineering"],
    "Software Engineer":  ["python","java","algorithms","data structures","oop","system design","sql","git"],
    "Backend Developer":  ["python","django","rest api","postgresql","docker","git","microservices"],
    "Cloud Engineer":     ["aws","gcp","azure","docker","kubernetes","terraform","ci/cd","linux"],
    "Business Analyst":   ["sql","excel","requirements","agile","power bi","data analysis","kpi"],
    "HR Executive":       ["recruitment","hrms","onboarding","payroll","performance management","excel"],
    "Marketing Analyst":  ["digital marketing","seo","analytics","google ads","crm","campaign"],
    "Content Specialist": ["seo","content strategy","copywriting","cms","editorial","blog"],
}
TRENDING_2026 = [
    {"title":"AI/ML Engineer","demand":98,"yoe":"0-2 yrs","note":"LLM + RAG engineers most-hired. PyTorch + HuggingFace = must-have.","skills":["Python","ML","DL","Cloud","LLM"]},
    {"title":"Prompt / LLM Engineer","demand":96,"yoe":"Fresher","note":"Brand-new title exploding. LangChain + OpenAI API are entry points.","skills":["Python","LLM","Prompt Engg","LangChain","APIs"]},
    {"title":"Full Stack Dev (Next.js)","demand":94,"yoe":"0-2 yrs","note":"Next.js + TypeScript dominating product companies 2026.","skills":["React","Next.js","TypeScript","Node.js","SQL"]},
    {"title":"Cloud / DevOps Engineer","demand":91,"yoe":"0-3 yrs","note":"40% YoY growth. AWS + GCP certs open MNC doors.","skills":["AWS","Docker","Kubernetes","Linux","Terraform"]},
    {"title":"Data Analyst (BI)","demand":88,"yoe":"0-1 yr","note":"BFSI sector 12K+ roles Q1 2026. SQL + Power BI non-negotiable.","skills":["SQL","Power BI","Python","Excel","Statistics"]},
    {"title":"Cybersecurity Analyst","demand":85,"yoe":"0-2 yrs","note":"DPDP Act + RBI mandates driving massive demand.","skills":["Networking","Linux","Python","SIEM","Hacking"]},
    {"title":"Business Analyst","demand":80,"yoe":"0-1 yr","note":"Bridge between tech and business — high growth in BFSI.","skills":["SQL","Excel","Communication","Power BI","Agile"]},
    {"title":"Embedded / IoT Engineer","demand":78,"yoe":"0-2 yrs","note":"Semiconductor boom: TI, Qualcomm, Bosch hiring aggressively.","skills":["C/C++","Embedded C","RTOS","Protocols","Arduino"]},
]

TECH_TERMS = [
    "developer", "engineer", "data", "analyst", "scientist", "ml", "ai", "software", "backend",
    "frontend", "full stack", "devops", "cloud", "security", "cyber", "python", "java", "node"
]

LIVE_ROLE_KEYWORDS = {
    "Data Analyst": ["data analyst", "business analyst", "bi analyst"],
    "Data Scientist": ["data scientist", "ai scientist"],
    "ML Engineer": ["ml engineer", "machine learning engineer", "ai engineer", "llm engineer"],
    "Software Engineer": ["software engineer", "sde", "application engineer", "software developer"],
    "Backend Developer": ["backend", "back-end", "api developer"],
    "Cloud Engineer": ["cloud", "devops", "site reliability", "sre", "platform engineer"],
    "Cybersecurity Analyst": ["cyber", "security", "soc analyst", "security analyst"],
    "Full Stack Developer": ["full stack", "fullstack", "front end", "frontend", "react", "next.js"]
}

DEPARTMENT_FILTER_OPTIONS = [
    "All Departments",
    "CSE",
    "CSE Specializations (All)",
    "ECE",
    "EEE",
    "Civil",
    "Arts",
    "Remaining Departments"
]

DEPARTMENT_KEYWORDS = {
    "CSE": [
        "software", "developer", "sde", "programmer", "backend", "frontend", "full stack", "fullstack",
        "web", "app", "computer science", "api", "python", "java", "react", "node"
    ],
    "CSE Specializations (All)": [
        "ai", "ml", "machine learning", "data scientist", "data science", "analytics", "cyber", "security",
        "cloud", "devops", "llm", "prompt", "nlp", "computer vision", "iot", "blockchain"
    ],
    "ECE": [
        "ece", "electronics", "embedded", "vlsi", "fpga", "telecom", "communication", "signal",
        "semiconductor", "firmware", "rf"
    ],
    "EEE": [
        "eee", "electrical", "power systems", "power electronics", "substation", "plc", "control systems",
        "motor", "switchgear", "scada"
    ],
    "Civil": [
        "civil", "construction", "structural", "site engineer", "autocad", "geotechnical", "survey",
        "transportation", "highway", "quantity surveyor"
    ],
    "Arts": [
        "content", "writer", "editor", "marketing", "hr", "human resources", "sales", "social media",
        "communications", "branding"
    ]
}

LIVE_JOBS_CACHE_TTL_SEC = 120
LIVE_JOBS_AUTO_REFRESH_SEC = 60

def _is_tech_job(title, location):
    txt = f"{str(title).lower()} {str(location).lower()}"
    return any(term in txt for term in TECH_TERMS)

def _map_live_role(title):
    t = str(title).lower()
    for role, words in LIVE_ROLE_KEYWORDS.items():
        if any(w in t for w in words):
            return role
    return "Other Tech"

def _map_live_department(title, role):
    text = f"{str(title).lower()} {str(role).lower()}"
    for dept in ["CSE Specializations (All)", "ECE", "EEE", "Civil", "Arts", "CSE"]:
        if any(k in text for k in DEPARTMENT_KEYWORDS[dept]):
            return dept
    return "Remaining Departments"

@st.cache_data(ttl=LIVE_JOBS_CACHE_TTL_SEC)
def fetch_live_india_jobs(max_jobs=120):
    if not REQUESTS_OK:
        return [], "Live jobs unavailable: `requests` package missing.", None

    jobs = []
    india_jobs = []
    remote_jobs = []
    seen = set()
    errors = []

    # Source 1: Remotive (public API)
    try:
        rr = requests.get("https://remotive.com/api/remote-jobs", timeout=12)
        rr.raise_for_status()
        for j in rr.json().get("jobs", []):
            title = str(j.get("title", "")).strip()
            company = str(j.get("company_name", "")).strip() or "Unknown"
            location = str(j.get("candidate_required_location", "")).strip() or "Remote"
            url = str(j.get("url", "")).strip()
            posted = str(j.get("publication_date", "")).strip()
            if not title or not url:
                continue
            if not _is_tech_job(title, location):
                continue
            if url in seen:
                continue
            seen.add(url)
            job_item = {
                "title": title,
                "company": company,
                "location": location,
                "url": url,
                "posted": posted,
                "source": "Remotive",
                "role": _map_live_role(title)
            }
            job_item["department"] = _map_live_department(job_item["title"], job_item["role"])
            loc = location.lower()
            if "india" in loc:
                job_item["market_tag"] = "India"
                india_jobs.append(job_item)
            elif any(k in loc for k in ["remote", "anywhere", "worldwide", "global", "all countries"]):
                job_item["market_tag"] = "Global Remote"
                remote_jobs.append(job_item)
    except Exception as e:
        errors.append(f"Remotive: {e}")

    # Source 2: Arbeitnow (public API)
    for page_no in [1, 2, 3]:
        try:
            ar = requests.get(f"https://www.arbeitnow.com/api/job-board-api?page={page_no}", timeout=12)
            ar.raise_for_status()
            data = ar.json().get("data", [])
            if not data:
                break
            for j in data:
                title = str(j.get("title", "")).strip()
                company = str(j.get("company_name", "")).strip() or "Unknown"
                location = str(j.get("location", "")).strip() or "Remote"
                url = str(j.get("url", "")).strip()
                posted = str(j.get("created_at", "")).strip()
                if not title or not url:
                    continue
                if not _is_tech_job(title, location):
                    continue
                if url in seen:
                    continue
                seen.add(url)
                job_item = {
                    "title": title,
                    "company": company,
                    "location": location,
                    "url": url,
                    "posted": posted,
                    "source": "Arbeitnow",
                    "role": _map_live_role(title)
                }
                job_item["department"] = _map_live_department(job_item["title"], job_item["role"])
                loc = location.lower()
                if "india" in loc:
                    job_item["market_tag"] = "India"
                    india_jobs.append(job_item)
                elif any(k in loc for k in ["remote", "anywhere", "worldwide", "global", "all countries"]):
                    job_item["market_tag"] = "Global Remote"
                    remote_jobs.append(job_item)
        except Exception as e:
            errors.append(f"Arbeitnow p{page_no}: {e}")
            break

    india_jobs = sorted(india_jobs, key=lambda x: str(x.get("posted", "")), reverse=True)
    remote_jobs = sorted(remote_jobs, key=lambda x: str(x.get("posted", "")), reverse=True)
    if len(india_jobs) >= max_jobs:
        jobs = india_jobs[:max_jobs]
    else:
        jobs = india_jobs + remote_jobs[:max_jobs - len(india_jobs)]
    err_msg = " | ".join(errors) if errors else ""
    fetched_at = pd.Timestamp.now()
    return jobs[:max_jobs], err_msg, fetched_at

def get_live_job_role_counts(jobs, top_n=8):
    if not jobs:
        return []
    counts = {}
    for j in jobs:
        role = j.get("role", "Other Tech")
        counts[role] = counts.get(role, 0) + 1
    out = sorted(counts.items(), key=lambda x: x[1], reverse=True)
    return out[:top_n]

LEARNING_ROADMAP = {
    "Python":"Automate the Boring Stuff (free) → Python.org → LeetCode easy",
    "SQL":"SQLZoo (free) → Mode SQL Tutorial → Kaggle SQL",
    "ML":"Andrew Ng Coursera → Scikit-learn docs → Kaggle competitions",
    "DL":"fast.ai (free) → PyTorch tutorial → CNN project on GitHub",
    "Statistics":"Khan Academy → StatQuest YouTube → Think Stats (free)",
    "AWS":"AWS Skill Builder (free) → Cloud Practitioner cert",
    "Docker":"play-with-docker.com → TechWorld DevOps YouTube",
    "Kubernetes":"KodeKloud free → k8s.io official docs",
    "DSA":"Neetcode.io → LeetCode 75 → Striver A2Z Sheet",
    "Java":"MOOC Helsinki (free) → Effective Java book",
    "OOPS":"CS50P → OOP with Python/Java (Udemy)",
    "Django":"Django official tutorial → DRF Django REST Framework",
    "APIs":"REST API basics → FastAPI → Postman fundamentals",
    "PowerBI":"Microsoft PL-300 free → Guy in a Cube YouTube",
    "Excel":"ExcelJet.net → CFI Excel course (free)",
    "Communication":"Toastmasters → GD/PI practice → Mock interviews",
    "Marketing":"Google Digital Marketing (free) → HubSpot Academy",
    "Finance":"Khan Academy Finance → CFA intro → Zerodha Varsity",
    "Cloud":"Google ACE (free tier) → Cloud Guru",
    "DevOps":"KodeKloud DevOps → GitHub Actions docs",
    "Writing":"Coursera Technical Writing → UX Writing Hub",
    "Sales":"HubSpot Sales (free) → SPIN Selling book",
    "Content":"Coursera Content Strategy → Moz SEO beginner",
    "HRMS":"HR Analytics Coursera → SAP HR module basics",
    "Management":"Coursera Intro to Management → Google PM Certificate",
    "Accounting":"Accounting Basics – Khan Academy → Tally ERP practice",
}

COMPANY_PREP_DATA = {
    "TCS": {
        "rounds": ["Aptitude", "Technical MCQ", "Coding", "Technical Interview", "HR Interview"],
        "cutoff": "~60% academics, aptitude-heavy screening",
        "topics": ["Quantitative aptitude", "Basic DSA", "C/Java/Python basics", "SQL fundamentals", "Communication"],
        "mock_questions": [
            "Explain OOP pillars with a practical example.",
            "Write logic for finding second-largest number.",
            "How would you improve your communication in team calls?"
        ]
    },
    "Infosys": {
        "rounds": ["Online aptitude", "Coding", "Technical Interview", "HR Interview"],
        "cutoff": "~65% academics, coding + communication focus",
        "topics": ["Time and work", "Arrays/strings", "DBMS basics", "OS/process basics", "Project explanation"],
        "mock_questions": [
            "Difference between process and thread?",
            "Solve a string anagram detection problem.",
            "Walk through your major project architecture."
        ]
    },
    "Accenture": {
        "rounds": ["Aptitude", "Cognitive/Communication", "Technical Interview", "HR Interview"],
        "cutoff": "~60% academics, communication and logical ability priority",
        "topics": ["Logical reasoning", "English comprehension", "Pseudo code", "Cloud/API basics", "Behavioral answers"],
        "mock_questions": [
            "Describe a conflict in your project team and how you resolved it.",
            "What is REST API and why is it useful?",
            "How do you prioritize tasks under deadline pressure?"
        ]
    },
    "Amazon": {
        "rounds": ["Online coding assessment", "DSA rounds", "Bar raiser/LP round", "HR"],
        "cutoff": "Strong coding + projects; no fixed public cutoff",
        "topics": ["Arrays", "Hashing", "Trees/graphs", "System design basics", "Leadership principles"],
        "mock_questions": [
            "Find first non-repeating character in a stream.",
            "Design a URL shortener at high level.",
            "Tell me about a time you took ownership."
        ]
    },
}

INTERVIEW_Q_BANK = {
    "HR": [
        {"q": "Tell me about yourself.", "keywords": ["education", "skills", "projects", "goal"]},
        {"q": "Why should we hire you?", "keywords": ["strength", "impact", "role", "value"]},
        {"q": "Describe a challenge you solved.", "keywords": ["problem", "action", "result", "learning"]},
    ],
    "Technical": [
        {"q": "Explain one project end-to-end.", "keywords": ["architecture", "stack", "role", "result"]},
        {"q": "What is indexing in SQL and why is it useful?", "keywords": ["query", "performance", "lookup", "tradeoff"]},
        {"q": "Difference between list and tuple in Python?", "keywords": ["mutable", "immutable", "performance", "use case"]},
    ]
}

QUIZ_BANK = [
    {"topic": "Probability", "type": "Aptitude", "question": "A coin is tossed twice. Probability of exactly one head?", "options": ["1/4", "1/2", "3/4", "1"], "answer": "1/2", "explanation": "Outcomes with exactly one head are HT and TH => 2/4 = 1/2."},
    {"topic": "Time and Distance", "type": "Aptitude", "question": "A car travels 120 km in 2 hours. Speed?", "options": ["40", "50", "60", "70"], "answer": "60", "explanation": "Speed = distance/time = 120/2 = 60 km/h."},
    {"topic": "Arrays", "type": "Coding", "question": "Best time complexity to find max in unsorted array of n?", "options": ["O(1)", "O(log n)", "O(n)", "O(n log n)"], "answer": "O(n)", "explanation": "Need to inspect each element at least once."},
    {"topic": "SQL", "type": "Coding", "question": "Which SQL clause filters groups after aggregation?", "options": ["WHERE", "HAVING", "ORDER BY", "LIMIT"], "answer": "HAVING", "explanation": "HAVING works on grouped/aggregated result sets."},
    {"topic": "Time and Work", "type": "Aptitude", "question": "If A alone completes a task in 10 days, one-day work of A?", "options": ["1/10", "1/5", "10", "5"], "answer": "1/10", "explanation": "Work done per day = 1 / total days."},
]

PACKAGE_BANDS = ["3-6 LPA", "6-10 LPA", "10-15 LPA", "15+ LPA"]

ROLE_TO_PACKAGE = {
    "Data Analyst": "6-10 LPA",
    "Data Scientist": "10-15 LPA",
    "ML Engineer": "10-15 LPA",
    "Software Engineer": "6-10 LPA",
    "Backend Developer": "6-10 LPA",
    "Cloud Engineer": "10-15 LPA",
    "Business Analyst": "6-10 LPA",
    "HR Executive": "3-6 LPA",
    "Marketing Analyst": "3-6 LPA",
    "Content Specialist": "3-6 LPA",
    "Other Tech": "6-10 LPA",
    "Cybersecurity Analyst": "10-15 LPA",
    "Full Stack Developer": "10-15 LPA",
}

def generate_action_plan(days, target_role, have_skills, weak_topics):
    req = ROLE_DATA.get(target_role, {}).get("skills", [])
    missing = [s for s in req if s not in have_skills]
    tracks = [
        "Aptitude practice (45 min)",
        "DSA/Coding practice (60 min)",
        "Resume improvement (20 min)",
        "Project progress (60 min)",
        "Communication/interview practice (20 min)",
    ]

    if weak_topics:
        tracks[0] = f"Aptitude focus: {weak_topics[0]} (45 min)"

    plan = []
    for i in range(days):
        day = i + 1
        missing_focus = missing[i % len(missing)] if missing else "Interview revision"
        task_list = [
            tracks[i % len(tracks)],
            f"Skill focus: {missing_focus}",
            "Apply to 2 matching roles",
            "Update progress tracker",
        ]
        plan.append({"Day": f"Day {day}", "Tasks": task_list})
    return plan, missing

def score_interview_answer(answer, keywords):
    text_val = str(answer or "").strip().lower()
    words = text_val.split()
    wc = len(words)
    covered = sum(1 for k in keywords if k in text_val)
    keyword_score = int((covered / max(len(keywords), 1)) * 40)
    length_score = 0 if wc < 20 else (25 if wc < 50 else 35)
    structure_score = 15 if any(x in text_val for x in ["first", "second", "finally", "result", "because"]) else 7
    confidence_score = 10 if any(x in text_val for x in ["led", "built", "delivered", "improved", "owned"]) else 5
    total = min(keyword_score + length_score + structure_score + confidence_score, 100)

    feedback = []
    if wc < 20:
        feedback.append("Answer is too short; add context and outcome.")
    if covered < max(1, len(keywords)//2):
        feedback.append("Include more role-relevant keywords.")
    if structure_score < 10:
        feedback.append("Use a structured format like situation-action-result.")
    if confidence_score < 8:
        feedback.append("Use stronger action verbs (built, improved, delivered).")
    if not feedback:
        feedback.append("Strong answer with good structure and keyword relevance.")

    improved = (
        "I worked on a relevant project where I identified a problem, implemented a solution, and measured impact. "
        "I used {} and improved the result with clear outcomes."
    ).format(", ".join(keywords[:3]))
    return total, feedback, improved

def init_tracker_state():
    if "quiz_history" not in st.session_state:
        st.session_state["quiz_history"] = []
    if "resume_versions" not in st.session_state:
        st.session_state["resume_versions"] = []
    if "job_notifications" not in st.session_state:
        st.session_state["job_notifications"] = []

def classify_weak_topics(history):
    if not history:
        return []
    df = pd.DataFrame(history)
    if df.empty:
        return []
    weak = df.groupby("topic")["is_correct"].mean().sort_values().head(3)
    return [t for t, v in weak.items() if v < 0.7]
BRANCH_OPTIONS=["Computer Science Engineering (CSE)","Information Technology (IT)","CSE – AI & Machine Learning (CSE-AIML)","CSE – Data Science (CSE-DS)","CSE – Cyber Security","CSE – IoT","Electronics & Communication Engineering (ECE)","Electrical & Electronics Engineering (EEE)","Electrical Engineering (EE)","Mechanical Engineering (ME)","Civil Engineering (CE)","Aeronautical / Aerospace Engineering","Chemical Engineering","Biotechnology Engineering","Biomedical Engineering","Instrumentation & Control Engineering","Industrial Engineering","Petroleum Engineering","Mining Engineering","Agriculture Engineering","Food Technology","Textile Technology","Marine Engineering","Naval Architecture","Automobile Engineering","Production / Manufacturing Engineering","Metallurgical Engineering","Environmental Engineering","Other"]
UG_DEGREE_OPTIONS=["B.Tech – Engineering","B.E – Engineering","B.Sc – Science","BCA – Computer Applications","B.Com – Commerce","BBA – Business Administration","B.Arch – Architecture","Diploma – Engineering (3 year)","Polytechnic Diploma","B.Pharma","Other"]
SSC_BOARD=["State Board","CBSE (Central Board)","ICSE / ISC","NIOS (National Open School)","Other"]
HSC_BOARD=["State Board","CBSE (Central Board)","ICSE / ISC","NIOS (National Open School)","Other"]
HSC_STREAM=["Science (PCM – Physics, Chemistry, Maths)","Science (PCB – Physics, Chemistry, Biology)","Commerce","Arts / Humanities","Vocational","Diploma (Polytechnic – 3 year)"]
SPEC_OPTIONS=["Mkt&Fin","Mkt&HR","Comm&Mgmt","Not Applicable"]
CERT_OPTIONS=["AWS Cloud Practitioner","AWS Solutions Architect","Google Cloud ACE","Azure Fundamentals (AZ-900)","Google Data Analytics (Coursera)","IBM Data Science (Coursera)","DeepLearning.AI TensorFlow Developer","Meta Front-End Developer","Google UX Design","CompTIA Security+","NPTEL Python Programming","NPTEL Data Science","NPTEL Machine Learning","NPTEL Cloud Computing","Coursera Machine Learning (Andrew Ng)","Coursera Deep Learning Specialization","Cisco CyberOps Associate","Oracle Java SE Certification","Microsoft PL-300 (Power BI)","HubSpot Digital Marketing","Google Analytics Certification","Scrum Master (PSM I)","GATE Qualified","CAT Qualified","Other"]
INTERN_OPTIONS=["No internship experience","1-month internship","2-month internship","3-month internship (1 semester)","6-month internship","1 full year (industrial training)","Multiple internships (2+)","Research internship (IIT/NIT/Lab)","Startup internship","MNC internship (TCS/Infosys/Wipro etc.)","Product company internship","Government / PSU internship","Remote freelance project"]
PROJECT_TYPES=["Final Year / Major Project","Mini Project (Semester)","Capstone Project","Open Source Contribution","Hackathon Project","Personal GitHub Project","Research Paper / Publication","Industry-sponsored Project","College IEEE / Technical Fest Project","NPTEL / MOOC Project","Android / iOS App","Web Application","Machine Learning / AI Project","IoT / Embedded Project","Data Analytics / Dashboard Project"]
ALL_SKILLS=["Python","Java","C","C++","C#","JavaScript","TypeScript","R","MATLAB","Kotlin","Swift","SQL","MySQL","PostgreSQL","MongoDB","Excel","Power BI","Tableau","Data Analysis","Statistics","Machine Learning (ML)","Deep Learning (DL)","NLP","Computer Vision","HTML/CSS","React","Next.js","Angular","Vue.js","Node.js","Django","Flask","FastAPI","REST APIs","GraphQL","Spring Boot","AWS","Google Cloud (GCP)","Azure","Docker","Kubernetes","Terraform","Linux","Git","CI/CD","DevOps","Communication","Management","Marketing","Sales","Finance","Accounting","HRMS","Content Writing","SEO","Digital Marketing","Embedded C","RTOS","Arduino","Raspberry Pi","MATLAB/Simulink","PCB Design","Networking (CCNA)","Ethical Hacking","Cybersecurity"]
SKILL_MAP={"Python":"Python","SQL":"SQL","MySQL":"SQL","PostgreSQL":"SQL","Excel":"Excel","Power BI":"PowerBI","Data Analysis":"Python","Statistics":"Statistics","Machine Learning (ML)":"ML","Deep Learning (DL)":"DL","NLP":"ML","Java":"Java","C":"Java","C++":"Java","Django":"Django","REST APIs":"APIs","FastAPI":"APIs","AWS":"AWS","Google Cloud (GCP)":"Cloud","Azure":"Cloud","Docker":"Cloud","Kubernetes":"DevOps","Terraform":"DevOps","DevOps":"DevOps","Linux":"DevOps","Communication":"Communication","Management":"Management","Marketing":"Marketing","Sales":"Sales","Finance":"Finance","Accounting":"Accounting","HRMS":"HRMS","Content Writing":"Writing","SEO":"Content","Digital Marketing":"Marketing"}

def map_board(b): return "Central" if ("CBSE" in b or "Central" in b) else "Others"
def map_stream(s):
    if "Science" in s: return "Science"
    if "Commerce" in s: return "Commerce"
    return "Arts"
def map_ug_model(u):
    st_list=["B.Tech – Engineering","B.E – Engineering","B.Sc – Science","BCA – Computer Applications","B.Arch – Architecture","Diploma – Engineering (3 year)","Polytechnic Diploma"]
    return "Sci&Tech" if u in st_list else ("Comm&Mgmt" if u in ["B.Com – Commerce","BBA – Business Administration"] else "Others")
def map_ug_career(u):
    st_list=["B.Tech – Engineering","B.E – Engineering","B.Sc – Science","BCA – Computer Applications","B.Arch – Architecture","Diploma – Engineering (3 year)","Polytechnic Diploma"]
    return "Sci&Tech" if u in st_list else ("Commerce" if u in ["B.Com – Commerce","BBA – Business Administration"] else "Arts")
def sg(k,d=None): return st.session_state.get(k,d)

def build_db_url():
    if os.getenv("DATABASE_URL"):
        return os.getenv("DATABASE_URL")
    host = os.getenv("DB_HOST", "localhost")
    port = os.getenv("DB_PORT", "3306")
    user = os.getenv("DB_USER", "root")
    pwd = quote_plus(os.getenv("DB_PASSWORD", "Reddy@123"))
    name = os.getenv("DB_NAME", "ai_career_db")
    return f"mysql+pymysql://{user}:{pwd}@{host}:{port}/{name}?charset=utf8mb4"

def get_db_engine():
    if not SQL_DB_OK:
        return None, "Install SQLAlchemy and PyMySQL."
    try:
        engine = create_engine(build_db_url(), pool_pre_ping=True, pool_recycle=3600, future=True)
        with engine.begin() as conn:
            conn.execute(text("""
                CREATE TABLE IF NOT EXISTS student_profiles (
                    id INT AUTO_INCREMENT PRIMARY KEY,
                    email VARCHAR(255) NOT NULL,
                    full_name VARCHAR(255) NOT NULL,
                    phone VARCHAR(50),
                    gender VARCHAR(50),
                    branch VARCHAR(255),
                    grad_year INT,
                    ssc_percentage FLOAT,
                    hsc_percentage FLOAT,
                    degree_percentage FLOAT,
                    mba_percentage FLOAT,
                    aptitude_percentage FLOAT,
                    work_experience VARCHAR(20),
                    target_role VARCHAR(120),
                    communication_level VARCHAR(50),
                    skills_json JSON,
                    certifications_json JSON,
                    projects_json JSON,
                    profile_json LONGTEXT,
                    avatar_data_url LONGTEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    UNIQUE KEY uk_student_email (email)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """))
        return engine, ""
    except Exception as e:
        return None, str(e)

def _profile_state_payload():
    keys = [
        "p_name", "p_email", "p_phone", "p_gi", "p_bi", "p_yr", "p_ssc", "p_ssci", "p_hsc", "p_hsbi", "p_hssi",
        "p_dti", "p_deg", "p_spi", "p_et", "p_mba", "p_skills", "p_mapped_skills", "p_certs_list", "p_cert_count",
        "p_intern_idx", "p_intern_co", "p_intern_role", "p_proj_types", "p_proj_count", "p_proj_tech", "p_ci", "p_ri",
        "p_gender", "p_branch", "p_ssc_b", "p_hsc_b", "p_hsc_s", "p_deg_t", "p_career_deg", "p_workex", "p_spec",
        "p_role", "p_comm", "p_linkedin", "p_github", "p_ug_display", "p_avatar_data_url"
    ]
    return {k: st.session_state.get(k) for k in keys}

def save_profile_to_db(profile_payload):
    engine, err = get_db_engine()
    if engine is None:
        return False, f"Database unavailable: {err}"

    email = str(profile_payload.get("p_email", "")).strip().lower()
    if not email:
        return False, "Email is required to save/update profile in database."

    data = {
        "email": email,
        "full_name": str(profile_payload.get("p_name", "")).strip(),
        "phone": profile_payload.get("p_phone", ""),
        "gender": profile_payload.get("p_gender", ""),
        "branch": profile_payload.get("p_branch", ""),
        "grad_year": int(profile_payload.get("p_yr", 0) or 0),
        "ssc_percentage": float(profile_payload.get("p_ssc", 0) or 0),
        "hsc_percentage": float(profile_payload.get("p_hsc", 0) or 0),
        "degree_percentage": float(profile_payload.get("p_deg", 0) or 0),
        "mba_percentage": float(profile_payload.get("p_mba", 0) or 0),
        "aptitude_percentage": float(profile_payload.get("p_et", 0) or 0),
        "work_experience": profile_payload.get("p_workex", "No"),
        "target_role": profile_payload.get("p_role", ""),
        "communication_level": profile_payload.get("p_comm", ""),
        "skills_json": json.dumps(profile_payload.get("p_skills", []), ensure_ascii=True),
        "certifications_json": json.dumps(profile_payload.get("p_certs_list", []), ensure_ascii=True),
        "projects_json": json.dumps(profile_payload.get("p_proj_types", []), ensure_ascii=True),
        "profile_json": json.dumps(profile_payload, ensure_ascii=True),
        "avatar_data_url": profile_payload.get("p_avatar_data_url", "")
    }

    if not data["full_name"]:
        return False, "Full Name is required before saving profile in database."

    try:
        with engine.begin() as conn:
            conn.execute(text("""
                INSERT INTO student_profiles (
                    email, full_name, phone, gender, branch, grad_year,
                    ssc_percentage, hsc_percentage, degree_percentage, mba_percentage, aptitude_percentage,
                    work_experience, target_role, communication_level,
                    skills_json, certifications_json, projects_json, profile_json, avatar_data_url
                ) VALUES (
                    :email, :full_name, :phone, :gender, :branch, :grad_year,
                    :ssc_percentage, :hsc_percentage, :degree_percentage, :mba_percentage, :aptitude_percentage,
                    :work_experience, :target_role, :communication_level,
                    :skills_json, :certifications_json, :projects_json, :profile_json, :avatar_data_url
                )
                ON DUPLICATE KEY UPDATE
                    full_name = VALUES(full_name),
                    phone = VALUES(phone),
                    gender = VALUES(gender),
                    branch = VALUES(branch),
                    grad_year = VALUES(grad_year),
                    ssc_percentage = VALUES(ssc_percentage),
                    hsc_percentage = VALUES(hsc_percentage),
                    degree_percentage = VALUES(degree_percentage),
                    mba_percentage = VALUES(mba_percentage),
                    aptitude_percentage = VALUES(aptitude_percentage),
                    work_experience = VALUES(work_experience),
                    target_role = VALUES(target_role),
                    communication_level = VALUES(communication_level),
                    skills_json = VALUES(skills_json),
                    certifications_json = VALUES(certifications_json),
                    projects_json = VALUES(projects_json),
                    profile_json = VALUES(profile_json),
                    avatar_data_url = VALUES(avatar_data_url),
                    updated_at = CURRENT_TIMESTAMP
            """), data)
        return True, "Profile saved to database successfully."
    except Exception as e:
        return False, f"Save failed: {e}"

def load_profile_from_db(email):
    engine, err = get_db_engine()
    if engine is None:
        return None, f"Database unavailable: {err}"

    e = str(email or "").strip().lower()
    if not e:
        return None, "Enter email to load profile from database."

    try:
        with engine.begin() as conn:
            row = conn.execute(
                text("SELECT profile_json FROM student_profiles WHERE email = :email LIMIT 1"),
                {"email": e}
            ).mappings().first()
        if not row:
            return None, "No profile found in database for this email."
        payload = json.loads(row["profile_json"]) if row.get("profile_json") else {}
        if not payload:
            return None, "Stored profile exists, but payload is empty."
        return payload, "Profile loaded from database."
    except Exception as e:
        return None, f"Load failed: {e}"

def get_profile_record_from_db(email):
    engine, err = get_db_engine()
    if engine is None:
        return None, f"Database unavailable: {err}"

    e = str(email or "").strip().lower()
    if not e:
        return None, "Enter email to view saved profile details."

    try:
        with engine.begin() as conn:
            row = conn.execute(
                text("SELECT * FROM student_profiles WHERE email = :email LIMIT 1"),
                {"email": e}
            ).mappings().first()
        if not row:
            return None, "No profile found in database for this email."

        rec = dict(row)
        for k in ["skills_json", "certifications_json", "projects_json", "profile_json"]:
            val = rec.get(k)
            if isinstance(val, str):
                try:
                    rec[k] = json.loads(val)
                except Exception:
                    pass

        avatar_raw = rec.get("avatar_data_url") or ""
        rec["avatar_data_url"] = "<present>" if avatar_raw else "<empty>"
        rec["avatar_data_url_length"] = len(avatar_raw)
        return rec, "Saved student record fetched successfully."
    except Exception as e:
        return None, f"Fetch failed: {e}"

def profile_complete(): return bool(sg("p_name"))
def no_profile_banner():
    st.markdown("""<div class="alert-info">
        👈 <strong>Complete your Student Profile first!</strong><br>
        Go to <strong>👤 Student Profile</strong> in the sidebar, fill all details and click Save & Continue.
        All features use your profile data automatically — no repeated entry needed.
    </div>""", unsafe_allow_html=True); st.stop()

# ── Sidebar ─────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""<div style='text-align:center;padding:22px 0 12px;'>
        <div style='font-size:2.8rem;'>🎓</div>
        <h2 style='margin:8px 0 3px;font-size:1.05rem;font-weight:800;'>AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM</h2>
        <p style='font-size:.7rem;color:#475569;margin:0;'>B.Tech Career Intelligence · 2026</p>
    </div>""", unsafe_allow_html=True)
    st.markdown("---")
    nav = st.radio("Menu",[
        "Dashboard",
        "Student Profile",
        "Placement Prediction",
        "Career Path Prediction",
        "Resume Analyzer",
        "Skill Gap Analysis",
        "Trending Jobs 2026",
        "About"
    ],label_visibility="collapsed")
    st.markdown("---")
    st.markdown("---")

page = nav

# ═══════════════════════════════════════════════════════════════════════════════
# DASHBOARD
# ═══════════════════════════════════════════════════════════════════════════════
if page == "Dashboard":
    st.markdown('<div class="sec-header">🏠 Dashboard — AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM</div>', unsafe_allow_html=True)
    name_str = f", {sg('p_name','')}" if sg("p_name") else ""
    st.markdown(f"""<div style='background:linear-gradient(135deg,#1e293b,#0f172a);border:1px solid #334155;
         border-radius:22px;padding:30px 36px;margin-bottom:30px;'>
        <div style='display:flex;align-items:center;gap:22px;'>
            <div style='font-size:3.2rem;'>🎓</div>
            <div>
                <h2 style='color:#e2e8f0;margin:0 0 8px;font-size:1.5rem;font-weight:900;'>Welcome{name_str} to AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM!</h2>
                <p style='color:#64748b;margin:0;font-size:.92rem;line-height:1.6;'>
                    Your intelligent career planning assistant — powered by 2 real ML models trained on campus placement data.<br>
                    Start by filling your <strong style='color:#a78bfa;'>Student Profile</strong> to unlock all AI predictions.
                </p>
            </div>
        </div>
    </div>""", unsafe_allow_html=True)
    if not sg("p_name"):
        st.markdown("""<div class="alert-warn" style='margin-top:24px;'>
            ⚠️ <strong>Profile not set up yet!</strong>
            Go to <strong>👤 Student Profile</strong> and fill in your details.
            Career Path Prediction uses your profile skills — no manual re-entry needed.
        </div>""", unsafe_allow_html=True)

    sponsored_ads = [
        {"company": "TCS", "domain": "tcs.com", "role": "Full Stack Developer", "openings": "120+ openings", "location": "Hyderabad", "url": "https://www.tcs.com/careers"},
        {"company": "Infosys", "domain": "infosys.com", "role": "Software Engineer", "openings": "95+ openings", "location": "Bengaluru", "url": "https://www.infosys.com/careers"},
        {"company": "Wipro", "domain": "wipro.com", "role": "Cloud Engineer", "openings": "60+ openings", "location": "Pune", "url": "https://careers.wipro.com"},
        {"company": "Accenture", "domain": "accenture.com", "role": "Data Analyst", "openings": "80+ openings", "location": "Chennai", "url": "https://www.accenture.com/in-en/careers"},
        {"company": "Amazon", "domain": "amazon.com", "role": "SDE I", "openings": "70+ openings", "location": "Hyderabad", "url": "https://www.amazon.jobs"},
        {"company": "Google", "domain": "google.com", "role": "Associate Product Engineer", "openings": "40+ openings", "location": "Bengaluru", "url": "https://careers.google.com"},
        {"company": "Microsoft", "domain": "microsoft.com", "role": "Frontend Engineer", "openings": "35+ openings", "location": "Noida", "url": "https://careers.microsoft.com"},
        {"company": "Deloitte", "domain": "deloitte.com", "role": "Cyber Security Analyst", "openings": "45+ openings", "location": "Mumbai", "url": "https://www2.deloitte.com/global/en/careers.html"},
        {"company": "HCL", "domain": "hcl.com", "role": "Java Developer", "openings": "85+ openings", "location": "Noida", "url": "https://www.hcl.com/careers"},
        {"company": "Tech Mahindra", "domain": "techmahindra.com", "role": "QA Engineer", "openings": "75+ openings", "location": "Pune", "url": "https://www.techmahindra.com/careers"},
        {"company": "Cognizant", "domain": "cognizant.com", "role": "Systems Engineer", "openings": "100+ openings", "location": "Bengaluru", "url": "https://careers.cognizant.com"},
        {"company": "IBM", "domain": "ibm.com", "role": "Cloud Architect", "openings": "55+ openings", "location": "Mumbai", "url": "https://www.ibm.com/careers"},
        {"company": "Capgemini", "domain": "capgemini.com", "role": "DevOps Engineer", "openings": "65+ openings", "location": "Hyderabad", "url": "https://www.capgemini.com/careers"},
        {"company": "Oracle", "domain": "oracle.com", "role": "Database Admin", "openings": "42+ openings", "location": "Bengaluru", "url": "https://jobs.oracle.com"},
        {"company": "Salesforce", "domain": "salesforce.com", "role": "System Admin", "openings": "38+ openings", "location": "Hyderabad", "url": "https://salesforce.wd1.myworkdayjobs.com"},
        {"company": "PayPal", "domain": "paypal.com", "role": "Backend Engineer", "openings": "30+ openings", "location": "Bengaluru", "url": "https://www.paypal.com/careers"},
        {"company": "Adobe", "domain": "adobe.com", "role": "UX Designer", "openings": "28+ openings", "location": "Noida", "url": "https://www.adobe.com/careers.html"},
        {"company": "Flipkart", "domain": "flipkart.com", "role": "ML Engineer", "openings": "50+ openings", "location": "Bengaluru", "url": "https://www.flipkart.careers"},
        {"company": "Byju's", "domain": "byjus.com", "role": "Product Manager", "openings": "35+ openings", "location": "Bengaluru", "url": "https://byjus.com/careers"},
        {"company": "Swiggy", "domain": "swiggy.com", "role": "Data Engineer", "openings": "40+ openings", "location": "Bengaluru", "url": "https://www.swiggycareers.com"},
        {"company": "OYO", "domain": "oyorooms.com", "role": "Full Stack Engineer", "openings": "32+ openings", "location": "Gurugram", "url": "https://oyorooms.com/careers"},
        {"company": "PharmEasy", "domain": "pharmeasy.in", "role": "Android Developer", "openings": "28+ openings", "location": "Mumbai", "url": "https://www.pharmeasy.in/careers"},
        {"company": "Nykaa", "domain": "nykaa.com", "role": "Business Analyst", "openings": "22+ openings", "location": "Mumbai", "url": "https://www.nykaa.com/careers"},
        {"company": "Dream11", "domain": "dream11.com", "role": "iOS Developer", "openings": "18+ openings", "location": "Mumbai", "url": "https://www.dream11.com/careers"},
        {"company": "Razorpay", "domain": "razorpay.com", "role": "Golang Developer", "openings": "25+ openings", "location": "Bengaluru", "url": "https://razorpay.com/careers"},
        {"company": "Freshworks", "domain": "freshworks.com", "role": "Support Engineer", "openings": "35+ openings", "location": "Chennai", "url": "https://freshworks.com/careers"},
        {"company": "Unilever", "domain": "unilever.com", "role": "Supply Chain Analyst", "openings": "15+ openings", "location": "Mumbai", "url": "https://www.unilever.com/careers"},
        {"company": "Nestlé", "domain": "nestle.com", "role": "Operations Manager", "openings": "20+ openings", "location": "Gurugram", "url": "https://www.nestle.com/careers"},
    ]

    ad_cards = ""
    for ad in sponsored_ads:
        words = re.findall(r"[A-Za-z]+", ad["company"])
        initials = "".join([w[0] for w in words[:2]]).upper() if words else "CO"
        initials_svg = (
            f"<svg xmlns='http://www.w3.org/2000/svg' width='128' height='128' viewBox='0 0 128 128'>"
            f"<rect width='128' height='128' rx='20' fill='%233B82F6'/>"
            f"<text x='64' y='74' text-anchor='middle' font-family='Arial,sans-serif' font-size='46' font-weight='700' fill='white'>{initials}</text>"
            f"</svg>"
        )
        fallback_badge = "data:image/svg+xml;base64," + base64.b64encode(initials_svg.encode("utf-8")).decode("ascii")

        # Fast rendering path: one logo source + static fallback badge.
        logo_src = f"https://www.google.com/s2/favicons?sz=128&domain_url=https://{ad['domain']}"
        ad_cards += f"""<a class="dash-ad-card" href="{html.escape(ad['url'])}" target="_blank"><img class="dash-ad-logo" src="{html.escape(logo_src)}" alt="{html.escape(ad['company'])} logo" referrerpolicy="no-referrer" onerror="this.onerror=null;this.src='{fallback_badge}'" /><div><p class="dash-ad-company">{html.escape(ad['company'])}</p><p class="dash-ad-role">{html.escape(ad['role'])}</p><p class="dash-ad-meta">{html.escape(ad['openings'])} • {html.escape(ad['location'])}</p></div></a>"""

    st.markdown(f"""<div class="dash-ad-shell"><div class="dash-ad-head"><p class="dash-ad-title">Live Hiring Campaigns</p><p class="dash-ad-note">Sponsored company openings • scrolling ticker</p></div><div class="dash-ad-track-wrap"><div class="dash-ad-track">{ad_cards}{ad_cards}</div></div></div>""", unsafe_allow_html=True)
# ═══════════════════════════════════════════════════════════════════════════════
# STUDENT PROFILE
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Student Profile":
    st.markdown('<div class="sec-header">👤 Student Profile — Fill Once, Powers All Features</div>', unsafe_allow_html=True)
    st.markdown("""<div class="alert-info">
        ℹ️ <strong>How it works:</strong> Fill in all your details below and click Save & Continue.
        Your saved data automatically powers <strong>Placement Prediction</strong>, <strong>Career Path Prediction</strong>,
        <strong>Skill Gap Analysis</strong>.
    </div>""", unsafe_allow_html=True)

    d1, d2 = st.columns([3, 1])
    with d1:
        db_lookup_email = st.text_input(
            "Load profile by Email",
            value=sg("db_lookup_email", sg("p_email", "")),
            placeholder="student@example.com",
            key="db_lookup_email"
        )
    with d2:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        load_profile_btn = st.button("📁 Load Profile", type="primary", width="stretch")

    db_load_error_msg = st.session_state.pop("db_load_error_msg", None)
    if db_load_error_msg:
        st.warning(f"⚠️ {db_load_error_msg}")

    if load_profile_btn:
        payload, msg = load_profile_from_db(db_lookup_email)
        if payload:
            st.session_state.update(payload)
            st.success("✅ Existing profile loaded from database.")
            st.rerun()
        else:
            for key in _profile_state_payload().keys():
                st.session_state.pop(key, None)
            st.session_state["db_load_error_msg"] = msg
            st.rerun()

    with st.form("profile_form",clear_on_submit=False):
        st.markdown('<div class="form-card"><div class="form-title">PERSONAL INFORMATION</div>', unsafe_allow_html=True)
        p1,p2,p3=st.columns(3)
        with p1:
            name=st.text_input("Full Name *",placeholder="e.g. Arjun Mehta",value=sg("p_name",""))
            email=st.text_input("Email Address",placeholder="arjun@example.com",value=sg("p_email",""))
        with p2:
            phone=st.text_input("Phone Number",placeholder="+91 9876543210",value=sg("p_phone",""))
            gender=st.selectbox("Gender",["Male","Female","Other","Prefer not to say"],index=sg("p_gi",0))
        with p3:
            branch=st.selectbox("Engineering Branch *",BRANCH_OPTIONS,index=sg("p_bi",0))
            grad_yr=st.number_input("Expected Graduation Year",2020,2030,value=sg("p_yr",2025))
            avatar_file=st.file_uploader("Profile Photo (optional)",type=["png","jpg","jpeg","webp"],help="Used in Profile Summary avatar. If not uploaded, initials are shown.")
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">ACADEMIC SCORES</div>', unsafe_allow_html=True)
        a1,a2=st.columns(2)
        with a1:
            st.markdown("**10th Standard (SSC)**")
            ssc_p=st.slider("SSC / 10th %",40.0,100.0,sg("p_ssc",70.0),0.5)
            ssc_b=st.selectbox("SSC Board",SSC_BOARD,index=sg("p_ssci",0))
            st.markdown("**12th Standard (HSC / Diploma)**")
            hsc_p=st.slider("12th / HSC %",40.0,100.0,sg("p_hsc",72.0),0.5)
            hsc_b=st.selectbox("12th Board",HSC_BOARD,index=sg("p_hsbi",0))
            hsc_s=st.selectbox("12th Stream",HSC_STREAM,index=sg("p_hssi",0))
        with a2:
            st.markdown("**Under-Graduation (B.Tech / B.E / B.Sc / BCA)**")
            ug_degree=st.selectbox("UG Degree *",UG_DEGREE_OPTIONS,index=sg("p_dti",0))
            deg_p=st.slider("B.Tech / UG CGPA × 10 (e.g. 8.2 CGPA → 82.0)",40.0,100.0,sg("p_deg",72.0),0.5)
            st.markdown("**MBA / PG (if applicable)**")
            spec=st.selectbox("MBA / PG Specialisation",SPEC_OPTIONS,index=sg("p_spi",0))
            etest_p=st.slider("Aptitude / AMCAT Score (%)",40.0,100.0,sg("p_et",65.0),0.5)
            mba_p=st.slider("MBA / PG % (0 if not applicable)",0.0,100.0,sg("p_mba",0.0),0.5)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">TECHNICAL & SOFT SKILLS</div>', unsafe_allow_html=True)
        skills=st.multiselect("Select All Your Skills *",options=ALL_SKILLS,default=sg("p_skills",[]),help="Select every skill you are comfortable using")
        mapped_skills=list(set(SKILL_MAP.get(s,s) for s in skills))
        st.markdown("<p style='color:#64748b;font-size:.78rem;margin:6px 0 0;'>✅ Selected skills will be used for Career Path Prediction after you click <strong>Save & Continue</strong>.</p>", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">CERTIFICATIONS</div>', unsafe_allow_html=True)
        cc1,cc2=st.columns([2,1])
        with cc1:
            certs_sel=st.multiselect("Select Your Certifications",options=CERT_OPTIONS,default=sg("p_certs_list",[]))
        with cc2:
            cert_count=len(certs_sel)
            cert_label="Excellent Profile" if cert_count>=4 else "Good Progress" if cert_count>=2 else "Needs Improvement" if cert_count==1 else "No Certifications Yet"
            cert_color="#16a34a" if cert_count>=4 else "#0284c7" if cert_count>=2 else "#d97706" if cert_count==1 else "#dc2626"
            cert_chip_bg="#dcfce7" if cert_count>=4 else "#e0f2fe" if cert_count>=2 else "#ffedd5" if cert_count==1 else "#fee2e2"
            st.markdown(f"""<div class='profile-side-card'>
                <p class='meta'>Profile Snapshot</p>
                <span class='status-chip' style='background:{cert_chip_bg};color:{cert_color};'>CERTIFICATIONS</span>
                <p class='value' style='color:{cert_color};'>{cert_count}</p>
                <p class='label'>{cert_label}</p>
                <p class='note'>This value is used in placement and recommendation scoring.</p>
            </div>""", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">INTERNSHIP & WORK EXPERIENCE</div>', unsafe_allow_html=True)
        ic1,ic2=st.columns([2,1])
        with ic1:
            intern_type=st.selectbox("Internship / Work Experience *",options=INTERN_OPTIONS,index=sg("p_intern_idx",0))
            intern_co=st.text_input("Internship Company (optional)",placeholder="e.g. Infosys, IIT Madras Lab, Startup",value=sg("p_intern_co",""))
            intern_role=st.text_input("Internship Role (optional)",placeholder="e.g. Data Science Intern, Web Dev Intern",value=sg("p_intern_role",""))
        with ic2:
            workex_val="No" if intern_type=="No internship experience" else "Yes"
            ic="#16a34a" if workex_val=="Yes" else "#dc2626"
            exp_chip_bg="#dcfce7" if workex_val=="Yes" else "#fee2e2"
            exp_label="Has Experience" if workex_val=="Yes" else "No Experience"
            st.markdown(f"""<div class='profile-side-card'>
                <p class='meta'>Profile Snapshot</p>
                <span class='status-chip' style='background:{exp_chip_bg};color:{ic};'>WORK EXPERIENCE</span>
                <p class='value' style='color:{ic};'>{workex_val}</p>
                <p class='label'>{exp_label}</p>
                <p class='note'>Used directly in the ML placement prediction model.</p>
            </div>""", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">PROJECTS</div>', unsafe_allow_html=True)
        prj1,prj2=st.columns([2,1])
        with prj1:
            proj_types=st.multiselect("Types of Projects Completed",options=PROJECT_TYPES,default=sg("p_proj_types",[]))
            proj_tech=st.text_input("Key Technologies Used (optional)",placeholder="e.g. Python, TensorFlow, React",value=sg("p_proj_tech",""))
        with prj2:
            proj_count=len(proj_types)
            proj_label="Excellent Portfolio" if proj_count>=4 else "Good Progress" if proj_count>=2 else "Build More Projects" if proj_count==1 else "No Projects Added"
            proj_color="#16a34a" if proj_count>=4 else "#0284c7" if proj_count>=2 else "#d97706" if proj_count==1 else "#dc2626"
            proj_chip_bg="#dcfce7" if proj_count>=4 else "#e0f2fe" if proj_count>=2 else "#ffedd5" if proj_count==1 else "#fee2e2"
            st.markdown(f"""<div class='profile-side-card'>
                <p class='meta'>Profile Snapshot</p>
                <span class='status-chip' style='background:{proj_chip_bg};color:{proj_color};'>PROJECT TYPES</span>
                <p class='value' style='color:{proj_color};'>{proj_count}</p>
                <p class='label'>{proj_label}</p>
                <p class='note'>Projects improve career matching and readiness scoring.</p>
            </div>""", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">CAREER GOAL & ONLINE PRESENCE</div>', unsafe_allow_html=True)
        gc1,gc2=st.columns(2)
        with gc1:
            comm=st.selectbox("Communication Skill Level",["Beginner","Intermediate","Advanced","Fluent/Expert"],index=sg("p_ci",1))
            target_role=st.selectbox("Target Job Role",list(ROLE_DATA.keys()),index=sg("p_ri",0))
        with gc2:
            linkedin=st.text_input("LinkedIn URL (optional)",placeholder="https://linkedin.com/in/yourname",value=sg("p_linkedin",""))
            github=st.text_input("GitHub URL (optional)",placeholder="https://github.com/yourname",value=sg("p_github",""))
        st.markdown('</div>', unsafe_allow_html=True)
        s1, s2, s3 = st.columns([2, 1.2, 2])
        with s2:
            submitted=st.form_submit_button(" Save & Continue",type="primary",width="stretch")
    save_status_placeholder = st.empty()
    if submitted:
        if not name.strip():
            st.error("❌ Full Name is required.")
        else:
            avatar_data_url=sg("p_avatar_data_url","")
            if avatar_file is not None:
                avatar_bytes=avatar_file.getvalue()
                if avatar_bytes:
                    avatar_mime=avatar_file.type or "image/png"
                    avatar_b64=base64.b64encode(avatar_bytes).decode("utf-8")
                    avatar_data_url=f"data:{avatar_mime};base64,{avatar_b64}"
            st.session_state.update({
                "p_name":name.strip(),"p_email":email,"p_phone":phone,
                "p_gi":["Male","Female","Other","Prefer not to say"].index(gender),
                "p_bi":BRANCH_OPTIONS.index(branch),"p_yr":grad_yr,
                "p_ssc":ssc_p,"p_ssci":SSC_BOARD.index(ssc_b),
                "p_hsc":hsc_p,"p_hsbi":HSC_BOARD.index(hsc_b),"p_hssi":HSC_STREAM.index(hsc_s),
                "p_dti":UG_DEGREE_OPTIONS.index(ug_degree),"p_deg":deg_p,
                "p_spi":SPEC_OPTIONS.index(spec),"p_et":etest_p,"p_mba":mba_p,
                "p_skills":skills,"p_mapped_skills":mapped_skills,
                "p_certs_list":certs_sel,"p_cert_count":cert_count,
                "p_intern_idx":INTERN_OPTIONS.index(intern_type),
                "p_intern_co":intern_co,"p_intern_role":intern_role,
                "p_proj_types":proj_types,"p_proj_count":proj_count,"p_proj_tech":proj_tech,
                "p_ci":["Beginner","Intermediate","Advanced","Fluent/Expert"].index(comm),
                "p_ri":list(ROLE_DATA.keys()).index(target_role),
                "p_gender":gender,"p_branch":branch,
                "p_ssc_b":map_board(ssc_b),"p_hsc_b":map_board(hsc_b),"p_hsc_s":map_stream(hsc_s),
                "p_deg_t":map_ug_model(ug_degree),"p_career_deg":map_ug_career(ug_degree),
                "p_workex":workex_val,
                "p_spec":spec if spec in ["Mkt&Fin","Mkt&HR","Comm&Mgmt"] else "Mkt&Fin",
                "p_role":target_role,"p_comm":comm,"p_linkedin":linkedin,"p_github":github,
                "p_ug_display":ug_degree,
                "p_avatar_data_url":avatar_data_url,
            })
            profile_payload = _profile_state_payload()
            db_ok, db_msg = save_profile_to_db(profile_payload)
            if db_ok:
                save_status_placeholder.success("✅ Saved successfully")
                time.sleep(2)
                save_status_placeholder.empty()
            else:
                st.warning(f"⚠️ Profile saved locally in this session. {db_msg}")

    if sg("p_name"):
        st.markdown("---")
        st.subheader("Profile Summary")
        name = sg("p_name", "")
        parts = [p for p in name.split() if p]
        initials = "".join([p[0] for p in parts[:2]]).upper() if parts else "ST"
        avatar_data_url = sg("p_avatar_data_url", "")
        avatar_html = f"<img src='{avatar_data_url}' alt='Profile image' class='pd-avatar-img'/>" if avatar_data_url else initials
        branch_text = sg("p_branch", "CSE")
        m_branch = re.search(r"\(([^)]+)\)", branch_text)
        branch_short = m_branch.group(1) if m_branch else branch_text.split("–")[0].strip()
        role_line = f"{sg('p_role', 'Data Analyst')} | {branch_short} {sg('p_yr', 2025)}"
        linkedin = sg("p_linkedin", "")
        github = sg("p_github", "")
        workex_text = "Experienced" if sg("p_workex", "No") == "Yes" else "No Experience"

        skills = sg("p_skills", [])
        skill_chips = " ".join([f"<span class='pd-chip'>{s}</span>" for s in skills])
        skills_html = skill_chips if skill_chips else "<p class='pd-about'>No skills added yet.</p>"

        tech_items = [t.strip() for t in str(sg("p_proj_tech", "")).split(",") if t.strip()]
        if not tech_items:
            tech_items = skills[:4]
        tech_stack = ", ".join(tech_items[:4]) if tech_items else "Python, SQL"

        project_types = sg("p_proj_types", [])
        project_cards = ""
        for p in project_types:
            project_cards += (
                f"<div class='pd-project-card'>"
                f"<p class='pd-project-title'>{p}</p>"
                f"<p class='pd-project-desc'>Practical implementation project demonstrating applied engineering and problem-solving in real-world scenarios.</p>"
                f"<p class='pd-project-meta'><strong>Tech Stack:</strong> {tech_stack}</p>"
                f"</div>"
            )
        if not project_cards:
            project_cards = (
                "<div class='pd-project-card'>"
                "<p class='pd-project-title'>No Projects Added</p>"
                "<p class='pd-project-desc'>Add project types and technologies in Student Profile to build your portfolio summary.</p>"
                "<p class='pd-project-meta'><strong>Tech Stack:</strong> —</p>"
                "</div>"
            )

        cert_cards = ""
        for cert in sg("p_certs_list", []):
            mc = re.search(r"\(([^)]+)\)", cert)
            platform = mc.group(1) if mc else ("NPTEL" if "NPTEL" in cert else "Professional")
            cert_name = re.sub(r"\s*\([^)]+\)", "", cert).strip()
            cert_cards += (
                f"<div class='pd-cert-card'>"
                f"<p class='pd-cert-name'>{cert_name}</p>"
                f"<p class='pd-cert-platform'>{platform}</p>"
                f"</div>"
            )
        if not cert_cards:
            cert_cards = (
                "<div class='pd-cert-card'>"
                "<p class='pd-cert-name'>No Certifications Added</p>"
                "<p class='pd-cert-platform'>Professional</p>"
                "</div>"
            )

        top_skills = ", ".join(skills[:3]) if skills else "core technical skills"
        about_summary = (
            f"Aspiring {sg('p_role', 'technology professional')} with a {sg('p_deg', 0):.1f}% academic profile in {branch_text}. "
            f"Built {sg('p_proj_count', 0)} project type(s) and completed {sg('p_cert_count', 0)} certification(s). "
            f"Current focus areas include {top_skills}."
        )

        profile_card_html = (
            f"<div class='profile-dashboard'>"
            f"<div class='profile-panel pd-header'>"
            f"<div class='pd-avatar'>{avatar_html}</div>"
            f"<div>"
            f"<h2 class='pd-name'>{name}</h2>"
            f"<p class='pd-role'>{role_line}</p>"
            f"<p class='pd-contact'>{sg('p_email', '—')} &nbsp;·&nbsp; {sg('p_phone', '—')}</p>"
            f"<div class='pd-links'>"
            f"{f'<a class=\'pd-link\' href=\'{github}\' target=\'_blank\'>GitHub</a>' if github else ''}"
            f"{f'<a class=\'pd-link\' href=\'{linkedin}\' target=\'_blank\'>LinkedIn</a>' if linkedin else ''}"
            f"</div>"
            f"</div>"
            f"</div>"

            f"<div class='profile-panel pd-stats'>"
            f"<div class='pd-stat'><div class='pd-stat-top'><span>CGPA</span><span>📈</span></div><div class='pd-stat-value'>{sg('p_deg', 0):.1f}%</div></div>"
            f"<div class='pd-stat'><div class='pd-stat-top'><span>Projects</span><span>📁</span></div><div class='pd-stat-value'>{sg('p_proj_count', 0)}</div></div>"
            f"<div class='pd-stat'><div class='pd-stat-top'><span>Certifications</span><span>🏅</span></div><div class='pd-stat-value'>{sg('p_cert_count', 0)}</div></div>"
            f"<div class='pd-stat'><div class='pd-stat-top'><span>Experience</span><span>💼</span></div><div class='pd-stat-value'>{workex_text}</div></div>"
            f"</div>"

            f"<div class='pd-grid-2'>"
            f"<div class='pd-section-card'><p class='pd-section-title'>About</p><p class='pd-about'>{about_summary}</p></div>"
            f"<div class='pd-section-card'><p class='pd-section-title'>Skills</p><div class='pd-chips'>{skills_html}</div></div>"
            f"</div>"

            f"<div class='pd-section-card'><p class='pd-section-title'>Projects</p><div class='pd-projects'>{project_cards}</div></div>"
            f"<div class='pd-section-card'><p class='pd-section-title'>Certifications</p><div class='pd-certs'>{cert_cards}</div></div>"
            f"</div>"
        )
        st.markdown(profile_card_html, unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# PLACEMENT PREDICTION
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Placement Prediction":
    st.markdown('<div class="sec-header">Placement Prediction</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    st.markdown(f"""
    <div class="pp-shell">
        <div class="pp-header">
            <div class="pp-title-row">
                <div>
                    <h3 class="pp-title">Placement Readiness Overview</h3>
                    <p class="pp-sub">{sg("p_name","")} · {sg("p_branch","—")} · Class of {sg("p_yr",2025)}. This prediction uses your saved profile data.</p>
                </div>
                <span class="pp-chip">Model Accuracy: 83.7%</span>
            </div>
        </div>
        <div class="pp-steps">
            <div class="pp-step"><p class="pp-step-k">Step 1</p><p class="pp-step-v">Review profile snapshot</p></div>
            <div class="pp-step"><p class="pp-step-k">Step 2</p><p class="pp-step-v">Run AI prediction</p></div>
            <div class="pp-step"><p class="pp-step-k">Step 3</p><p class="pp-step-v">Follow personalized action plan</p></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    def _placement_hint(metric_name, metric_value):
        if metric_name in {"SSC", "HSC", "BTECH", "APT"}:
            if metric_value >= 75:
                return "Strong"
            if metric_value >= 60:
                return "Can improve"
            return "Needs attention"
        return "Relevant" if metric_value == "Yes" else "Optional"

    st.markdown(f"""
    <div class='pp-grid'>
        <div class='pp-kpi'><p class='pp-kpi-lbl'>SSC</p><p class='pp-kpi-val'>{sg('p_ssc',0):.1f}%</p><p class='pp-kpi-hint'>{_placement_hint('SSC', sg('p_ssc',0))}</p></div>
        <div class='pp-kpi'><p class='pp-kpi-lbl'>HSC</p><p class='pp-kpi-val'>{sg('p_hsc',0):.1f}%</p><p class='pp-kpi-hint'>{_placement_hint('HSC', sg('p_hsc',0))}</p></div>
        <div class='pp-kpi'><p class='pp-kpi-lbl'>B.Tech</p><p class='pp-kpi-val'>{sg('p_deg',0):.1f}%</p><p class='pp-kpi-hint'>{_placement_hint('BTECH', sg('p_deg',0))}</p></div>
        <div class='pp-kpi'><p class='pp-kpi-lbl'>Aptitude</p><p class='pp-kpi-val'>{sg('p_et',0):.1f}%</p><p class='pp-kpi-hint'>{_placement_hint('APT', sg('p_et',0))}</p></div>
        <div class='pp-kpi'><p class='pp-kpi-lbl'>Work Experience</p><p class='pp-kpi-val pp-kpi-val--text'>{sg('p_workex','No')}</p><p class='pp-kpi-hint'>{_placement_hint('WORK', sg('p_workex','No'))}</p></div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("<div class='pp-cta-wrap'>", unsafe_allow_html=True)
    run_prediction_clicked = st.button("Run AI Prediction", type="primary", width="stretch", key="run_placement_prediction")
    st.markdown("<p class='pp-cta-note'>Prediction uses your latest saved student profile.</p></div>", unsafe_allow_html=True)

    if run_prediction_clicked:
        mba_val=sg("p_mba",0.0) if sg("p_mba",0.0)>10 else sg("p_deg",70.0)
        prob,pred=predict_placement(sg("p_gender","Male"),sg("p_ssc",70.0),sg("p_ssc_b","Others"),sg("p_hsc",72.0),sg("p_hsc_b","Others"),sg("p_hsc_s","Science"),sg("p_deg",72.0),sg("p_deg_t","Sci&Tech"),sg("p_workex","No"),sg("p_et",65.0),sg("p_spec","Mkt&Fin"),mba_val)
        sk_n=len(sg("p_skills",[])); pr_n=sg("p_proj_count",0); ce_n=sg("p_cert_count",0)
        co_l=sg("p_comm","Beginner"); wi=sg("p_intern_idx",0)
        sk_b=min(sk_n*1.1,11); pr_b=min(pr_n*1.8,9); ce_b=min(ce_n*1.2,7)
        co_b={"Beginner":0,"Intermediate":2,"Advanced":3.5,"Fluent/Expert":5}[co_l]
        in_b=0 if wi==0 else (2 if wi<=2 else 4 if wi<=5 else 6)
        bonus_raw=sk_b+pr_b+ce_b+co_b+in_b
        max_bonus=38.0  # 11 + 9 + 7 + 5 + 6
        bonus_scale=min(max(bonus_raw/max_bonus,0),1)
        adj=prob+((100-prob)*bonus_scale*0.55)
        adj=min(max(adj,0),99.5)
        if adj>=70: col="#16A34A"; verdict="High Placement Probability"; msg="Strong profile alignment with placement expectations."
        elif adj>=40: col="#D97706"; verdict="Moderate Placement Probability"; msg="Your profile is promising and can be improved with targeted upgrades."
        else: col="#DC2626"; verdict="Low Placement Probability"; msg="Focus on fundamentals first, then re-run prediction after improvements."

        st.session_state["placement_prediction_payload"] = {
            "prob": prob,
            "adj": adj,
            "verdict": verdict,
            "col": col,
            "msg": msg,
            "sk_n": sk_n,
            "pr_n": pr_n,
            "ce_n": ce_n,
            "co_l": co_l,
            "wi": wi,
            "sk_b": sk_b,
            "pr_b": pr_b,
            "ce_b": ce_b,
            "co_b": co_b,
            "in_b": in_b,
        }

    prediction_payload = st.session_state.get("placement_prediction_payload")
    if prediction_payload:
        prob = prediction_payload["prob"]
        adj = prediction_payload["adj"]
        verdict = prediction_payload["verdict"]
        col = prediction_payload["col"]
        msg = prediction_payload["msg"]
        sk_n = prediction_payload["sk_n"]
        pr_n = prediction_payload["pr_n"]
        ce_n = prediction_payload["ce_n"]
        co_l = prediction_payload["co_l"]
        sk_b = prediction_payload["sk_b"]
        pr_b = prediction_payload["pr_b"]
        ce_b = prediction_payload["ce_b"]
        co_b = prediction_payload["co_b"]
        in_b = prediction_payload["in_b"]

        st.markdown(f"""<div class='pp-result'>
            <div class='pp-result-top'>
                <div>
                    <p class='pp-result-title'>Prediction Result</p>
                    <p class='pp-score'>{adj:.1f}%</p>
                    <span class='pp-band' style='background:{col}1A;border:1px solid {col};color:{col};'>{verdict}</span>
                </div>
                <p class='pp-msg'>{msg}</p>
            </div>
            <div class='pbar-wrap' style='margin-top:14px;'><div class='pbar-fill' style='width:{adj:.0f}%;background:{col};'>{adj:.1f}%</div></div>
        </div>""", unsafe_allow_html=True)

        st.subheader("Score Breakdown")
        bd={"📚 ML Academic Score (real model)":round(prob,1),"🛠 Skills Bonus":round(sk_b,1),"🔨 Projects Bonus":round(pr_b,1),"📜 Certifications Bonus":round(ce_b,1),"🗣 Communication Bonus":round(co_b,1),"💼 Internship Bonus":round(in_b,1)}
        fig=go.Figure(go.Bar(x=list(bd.values()),y=list(bd.keys()),orientation="h",marker_color=["#6366f1","#22c55e","#38bdf8","#fb923c","#a78bfa","#f59e0b"],text=[f"+{v}" for v in bd.values()],textposition="outside"))
        fig.update_layout(template="plotly_white",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",height=280,xaxis_range=[0,max(bd.values())*1.4+5],margin=dict(l=0,r=80,t=0,b=0),xaxis_title="Contribution",yaxis_title="")
        st.plotly_chart(fig, width="stretch")

        st.subheader("Personalized Action Plan")
        tips=[]
        if sg("p_deg",0)<70: tips.append(("🎓","CGPA Below 7.0","Focus on scoring above 7.5 CGPA. Solve previous year papers, attend extra classes.","#ef4444"))
        if sg("p_workex","No")=="No": tips.append(("💼","No Internship","Apply on Internshala, LinkedIn, WelFound. Even a 1-month internship significantly helps.","#f59e0b"))
        if sg("p_et",0)<65: tips.append(("📐","Low Aptitude Score","Practice on IndiaBix, TCS iON mocks. Target 75%+ in campus aptitude.","#f59e0b"))
        if sk_n<5: tips.append(("🛠","Few Technical Skills","Build at least 5–6 technical skills. Update your profile after learning.","#f59e0b"))
        if pr_n<2: tips.append(("🔨","Limited Projects","Complete 2+ projects and push them to GitHub with documentation.","#f59e0b"))
        if ce_n<2: tips.append(("📜","Few Certifications","Complete NPTEL/Google/AWS free certifications. 2–3 certs boost significantly.","#f59e0b"))
        if co_l=="Beginner": tips.append(("🗣","Weak Communication","Join GD/PI prep groups. Practice HR questions. Attend mock interviews.","#ef4444"))
        if not sg("p_github"): tips.append(("💻","No GitHub Profile","Create GitHub and push your projects. Most tech companies check GitHub.","#94a3b8"))
        if not tips:
            st.markdown('<div class="alert-success">🚀 Excellent profile! Focus on interview prep, company research, and DSA/system design practice.</div>', unsafe_allow_html=True)
        else:
            st.markdown("<div class='pp-actions'>", unsafe_allow_html=True)
            for ic2,title,desc,c in tips:
                st.markdown(f"""<div class='pp-action' style='border-left-color:{c};'>
                    <h5>{ic2} {title}</h5>
                    <p>{desc}</p>
                </div>""", unsafe_allow_html=True)
            st.markdown("</div>", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# CAREER PATH PREDICTION — AUTO from saved profile
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Career Path Prediction":
    st.markdown('<div class="sec-header">🎯 Career Path Prediction — RandomForest ML Model</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    if not sg("p_mapped_skills") and not sg("p_skills"):
        st.markdown("""<div class="alert-warn">
            ⚠️ <strong>No skills found in your profile!</strong><br>
            Go to <strong>👤 Student Profile</strong>, add your skills, and save. Career Path Prediction reads your skills from the saved profile.
        </div>""", unsafe_allow_html=True); st.stop()
    all_sk=list(career_arts["all_skills"]); kd=list(career_arts["le_degree"].classes_); ks=list(career_arts["le_spec"].classes_)
    profile_deg=sg("p_career_deg","Sci&Tech")
    profile_spec=sg("p_spec","Mkt&Fin")
    profile_mba=sg("p_mba",0.0) if sg("p_mba",0.0)>10 else sg("p_deg",72.0)
    profile_skills_raw=sg("p_mapped_skills",[])
    profile_skills_valid=[s for s in profile_skills_raw if s in all_sk]
    if not profile_skills_valid:
        profile_skills_valid=[s for s in sg("p_skills",[]) if s in all_sk]
    st.markdown(f"""<div class="alert-success">
        ✅ <strong>Profile data loaded automatically</strong> for <strong>{sg("p_name","")}</strong>.<br>
        The ML model runs on your saved degree, specialisation, skills, and academic scores. No manual input needed.
        Update your <strong>👤 Student Profile</strong> to change inputs.
    </div>""", unsafe_allow_html=True)
    st.markdown("---")
    st.subheader("📋 Profile Data Being Used by the ML Model")
    di1,di2,di3,di4=st.columns(4)
    di1.metric("Degree Type",profile_deg if profile_deg in kd else "Sci&Tech")
    di2.metric("Specialisation",profile_spec if profile_spec in ks else "Mkt&Fin")
    di3.metric("Degree %",f"{profile_mba:.1f}%")
    di4.metric("Skills Matched",f"{len(profile_skills_valid)} / {len(all_sk)}")
    if profile_skills_valid:
        sk_str=" ".join([f'<span class="badge has">{s}</span>' for s in profile_skills_valid])
    else:
        sk_str="<span style='color:#64748b;font-size:.8rem;'>No matching model skill tokens found. Add technical skills to your profile.</span>"
    miss_skills=[s for s in sg("p_mapped_skills",[]) if s not in all_sk]
    miss_str=" ".join([f'<span class="badge miss">{s}</span>' for s in miss_skills]) if miss_skills else ""
    miss_section=""
    if miss_str:
        miss_section=f"<p class='cp-model-subtitle'>Skills not in model vocabulary (ignored)</p>{miss_str}"
    skills_card_html=(
        "<div class='cp-model-card'>"
        "<p class='cp-model-title'>Model skill tokens found in your profile</p>"
        f"{sk_str}{miss_section}"
        f"<p class='cp-model-vocab'><strong>Model vocabulary:</strong> {', '.join(all_sk)}</p>"
        "</div>"
    )
    st.markdown(skills_card_html, unsafe_allow_html=True)
    if not profile_skills_valid:
        st.markdown(f"""<div class="alert-warn">
            ⚠️ None of your profile skills match the model's vocabulary.<br>
            The model was trained on: <strong>{", ".join(all_sk)}</strong>.<br>
            Update your Student Profile and add skills like Python, SQL, ML, Java, Communication, etc.
        </div>""", unsafe_allow_html=True); st.stop()
    st.markdown("---")
    deg_input=profile_deg if profile_deg in kd else kd[0]
    spec_input=profile_spec if profile_spec in ks else ks[0]
    results=predict_career(deg_input,spec_input,profile_skills_valid,profile_mba)
    labels=[r[0] for r in results]; probs=[round(r[1],1) for r in results]
    colors2=["#22c55e" if p>=30 else "#f59e0b" if p>=10 else "#64748b" for p in probs]
    st.subheader("🏆 Your Top 3 Career Paths")
    for i,(career,pct) in enumerate(results[:3]):
        rd=ROLE_DATA.get(career,{}); c=colors2[i]; medal=["🥇","🥈","🥉"][i]
        user_display=set(sg("p_skills",[])); req_display=set(rd.get("skills",[]))
        hb=" ".join([f'<span class="badge has">{s}</span>' for s in req_display&user_display])
        nb=" ".join([f'<span class="badge miss">{s}</span>' for s in req_display-user_display])
        cs="".join([f"<li style='color:#94a3b8;font-size:.8rem;margin-bottom:4px;'>📘 {x}</li>" for x in rd.get("courses",[])])
        st.markdown(f"""<div class="jcard" style='border-color:{c};'>
            <div style='display:flex;justify-content:space-between;align-items:center;'>
                <h4>{medal} {career}</h4>
                <span style='font-size:1.8rem;font-weight:900;color:{c};'>{pct:.1f}%</span>
            </div>
            <p style='color:#64748b;font-size:.8rem;margin:4px 0 10px;'>💰 {rd.get("salary","—")} &nbsp;·&nbsp; 📈 {rd.get("demand","—")} demand &nbsp;·&nbsp; {rd.get("trend","")}</p>
            <p style='color:#94a3b8;font-size:.75rem;margin:0 0 6px;font-weight:600;'>Your Skills ✅ / Missing Skills ❌:</p>
            {hb}{nb}
            <ul style='margin:12px 0 0;padding-left:16px;'>{cs}</ul>
        </div>""", unsafe_allow_html=True)
# ═══════════════════════════════════════════════════════════════════════════════
# RESUME ANALYZER
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Resume Analyzer":
    st.markdown('<div class="sec-header">📄 Resume Analyzer & ATS Score Checker</div>', unsafe_allow_html=True)
    st.markdown("""<div class="alert-info">
        📌 <strong>How it works:</strong> Upload your resume (PDF or DOCX), select your target job role,
        and get an instant ATS compatibility score + keyword gap analysis.
    </div>""", unsafe_allow_html=True)
    default_role = list(ATS_KW.keys())[0]
    role_options = ["Select role"] + list(ATS_KW.keys())
    col_r1,col_r2=st.columns([2,1])
    with col_r1:
        role=st.selectbox("🎯 Target Job Role", role_options, index=0)
    selected_role = default_role if role == "Select role" else role
    with col_r2:
        if role == "Select role":
            st.markdown(f"<p style='color:#64748b;font-size:.8rem;margin:32px 0 0;'>No role selected. Using {selected_role} keywords by default.</p>", unsafe_allow_html=True)
        else:
            st.markdown(f"<p style='color:#64748b;font-size:.8rem;margin:32px 0 0;'>Checking {len(ATS_KW[selected_role])} ATS keywords for {selected_role}</p>", unsafe_allow_html=True)
    upload=st.file_uploader("📂 Upload Resume (PDF or DOCX)",type=["pdf","docx"])
    if upload:
        text=""
        if upload.name.endswith(".pdf"):
            if PDF_OK:
                with pdfplumber.open(upload) as pdf:
                    for pg in pdf.pages: text+=(pg.extract_text() or "")+" "
            else: st.error("❌ pdfplumber not installed. Run: pip install pdfplumber")
        else:
            if DOCX_OK:
                doc=DocxDoc(io.BytesIO(upload.read())); text=" ".join(p.text for p in doc.paragraphs)
            else: st.error("❌ python-docx not installed. Run: pip install python-docx")
        if text.strip():
            tl=text.lower(); kws=ATS_KW[selected_role]
            found=[k for k in kws if k in tl]; miss=[k for k in kws if k not in tl]
            ats=int(len(found)/len(kws)*100); wc=len(text.split())
            has_em=bool(re.search(r'\b[\w.]+@[\w.]+\.\w+\b',text))
            has_ph=bool(re.search(r'[\+\d][\d\s\-\(\)]{8,}',text))
            has_li="linkedin" in tl; has_gh="github" in tl
            has_ed=any(w in tl for w in ["education","university","college","b.tech","bachelor"])
            has_ex=any(w in tl for w in ["experience","internship","worked","employment"])
            has_sk="skills" in tl; has_pr="project" in tl
            has_obj=any(w in tl for w in ["objective","summary","profile","about"])
            sec_score=sum([has_ed,has_ex,has_sk,has_pr,has_em,has_ph])/6*100
            final=int(ats*.5+sec_score*.3+min(wc/400*100,100)*.2)
            fc="#22c55e" if final>=70 else "#f59e0b" if final>=45 else "#ef4444"
            grade="Excellent ✅" if final>=70 else "Needs Improvement ⚠️" if final>=45 else "Poor ❌"
            m1,m2,m3,m4=st.columns(4)
            m1.markdown(f'<div class="kpi" style="border-color:{fc};"><div class="icon">📊</div><div class="val" style="color:{fc};">{final}%</div><div class="lbl">ATS Score — {grade}</div></div>', unsafe_allow_html=True)
            m2.markdown(f'<div class="kpi"><div class="icon">🔑</div><div class="val" style="color:#38bdf8;">{len(found)}/{len(kws)}</div><div class="lbl">Keywords Found</div></div>', unsafe_allow_html=True)
            m3.markdown(f'<div class="kpi"><div class="icon">📝</div><div class="val" style="color:#a78bfa;">{wc}</div><div class="lbl">Word Count</div></div>', unsafe_allow_html=True)
            m4.markdown(f'<div class="kpi"><div class="icon">📋</div><div class="val" style="color:#fb923c;">{int(sec_score)}%</div><div class="lbl">Section Coverage</div></div>', unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)
            fig_g=go.Figure(go.Indicator(mode="gauge+number+delta",value=final,title={"text":f"ATS Score — {selected_role}","font":{"color":"#0F172A","size":16}},gauge={"axis":{"range":[0,100],"tickcolor":"#64748b","tickfont":{"color":"#334155"}},"bar":{"color":fc},"steps":[{"range":[0,45],"color":"#FEE2E2"},{"range":[45,70],"color":"#FEF3C7"},{"range":[70,100],"color":"#DCFCE7"}],"threshold":{"line":{"color":"#334155","width":2},"thickness":0.75,"value":70}},number={"suffix":"%","font":{"color":"#0F172A","size":40}},delta={"reference":70,"increasing":{"color":"#16A34A"},"decreasing":{"color":"#DC2626"}}))
            fig_g.update_layout(paper_bgcolor="rgba(0,0,0,0)",font_color="#334155",height=300)
            st.plotly_chart(fig_g, width="stretch")
            cf,cm=st.columns(2)
            with cf:
                st.markdown("**✅ Found Keywords**")
                st.markdown(" ".join([f'<span class="badge has">{k}</span>' for k in found]) or "*None found*", unsafe_allow_html=True)
            with cm:
                st.markdown("**❌ Missing Keywords**")
                st.markdown(" ".join([f'<span class="badge miss">{k}</span>' for k in miss]) or "🎉 All keywords found!", unsafe_allow_html=True)
            st.markdown("---")
            st.subheader("📋 Resume Section Checklist")
            sections={"📧 Email":has_em,"📞 Phone":has_ph,"🎓 Education":has_ed,"💼 Experience":has_ex,"🛠 Skills":has_sk,"🔨 Projects":has_pr,"📝 Objective/Summary":has_obj,"🔗 LinkedIn":has_li,"💻 GitHub":has_gh}
            cols=st.columns(3)
            for i,(lbl,ok) in enumerate(sections.items()):
                color="#22c55e" if ok else "#ef4444"
                tick="✅" if ok else "❌"
                cols[i%3].markdown(f"<span style='color:{color};font-size:.88rem;'>{tick} {lbl}</span>", unsafe_allow_html=True)
            st.markdown("---")
            st.subheader("💡 Improvement Suggestions")
            sugs=[]
            if miss: sugs.append(f"🔑 Add missing keywords: **{', '.join(miss[:6])}**")
            if not has_li: sugs.append("🔗 Add your LinkedIn profile URL")
            if not has_gh: sugs.append("💻 Add your GitHub profile URL")
            if not has_pr: sugs.append("🔨 Add a 'Projects' section with descriptions")
            if not has_obj: sugs.append("📝 Add a career objective or professional summary")
            if wc<250: sugs.append("📝 Resume too short — expand to 300–500 words")
            if wc>800: sugs.append("✂️ Resume too long — trim under 700 words for freshers")
            if ats<60: sugs.append(f"⚡ ATS keyword match below 60% — add more {selected_role} terminology")
            if sugs:
                for s in sugs:
                    st.markdown(f"<div class='ra-suggestion'>{s}</div>", unsafe_allow_html=True)
            else:
                st.markdown('<div class="alert-success">🚀 Great resume! All key sections present and strong keyword coverage.</div>', unsafe_allow_html=True)
        else: st.warning("⚠️ Could not extract text. Try a text-based PDF or DOCX.")
    else:
        st.markdown("""<div class='ra-empty'>
            <div style='font-size:3rem;margin-bottom:12px;'>📂</div>
            <h3 class='ra-empty-title'>Upload your resume to get started</h3>
            <p class='ra-empty-sub'>Supported: PDF, DOCX</p>
        </div>""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# SKILL GAP ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Skill Gap Analysis":
    st.markdown('<div class="sec-header">🧩 Skill Gap Analysis & Learning Roadmap</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    st.markdown(f"""<div class="alert-info">
        ✅ Analysing skill gaps for <strong>{sg("p_name","")}</strong> from your saved profile. Select target role to see what you're missing.
    </div>""", unsafe_allow_html=True)
    all_role_skills=sorted({s for v in ROLE_DATA.values() for s in v["skills"]}|set(career_arts["all_skills"]))
    role=st.selectbox("🎯 Target Role for Gap Analysis",list(ROLE_DATA.keys()),index=sg("p_ri",0))
    valid_defaults=[s for s in sg("p_skills",[]) if s in all_role_skills]
    user_sk2=st.multiselect("Your Skills (auto-filled from profile)",all_role_skills,default=valid_defaults,help="Pre-filled from profile. Add/remove as needed.")
    req=set(ROLE_DATA[role]["skills"]); us=set(user_sk2)
    have=req&us; need=req-us; readiness=int(len(have)/len(req)*100) if req else 0
    g_color="#22c55e" if readiness>=70 else "#f59e0b" if readiness>=40 else "#ef4444"
    fig_g=go.Figure(go.Indicator(mode="gauge+number",value=readiness,title={"text":f"Skill Readiness for {role}","font":{"color":"#0f172a","size":20}},gauge={"axis":{"range":[0,100],"tickcolor":"#334155","tickfont":{"color":"#334155"}},"bar":{"color":g_color},"steps":[{"range":[0,40],"color":"#7f1d1d"},{"range":[40,70],"color":"#78350f"},{"range":[70,100],"color":"#14532d"}]},number={"suffix":"%","font":{"color":"#0f172a","size":54}}))
    fig_g.update_layout(paper_bgcolor="rgba(0,0,0,0)",font_color="#334155",height=290)
    st.plotly_chart(fig_g, width="stretch")
    ch2,cn2=st.columns(2)
    with ch2:
        st.markdown("**✅ Skills You Have**")
        st.markdown(" ".join([f'<span class="badge has">{s}</span>' for s in sorted(have)]) or "*None yet*", unsafe_allow_html=True)
    with cn2:
        st.markdown("**❌ Skills to Learn**")
        st.markdown(" ".join([f'<span class="badge miss">{s}</span>' for s in sorted(need)]) or "🎉 You have all required skills!", unsafe_allow_html=True)
    if need:
        st.markdown("---"); st.subheader("🗺 Personalised Learning Roadmap")
        st.markdown(f"<p style='color:#64748b;font-size:.85rem;'>You need <strong style='color:#e2e8f0;'>{len(need)}</strong> more skills for <strong style='color:#a78bfa;'>{role}</strong>:</p>", unsafe_allow_html=True)
        for sk in sorted(need):
            with st.expander(f"📘 {sk} — Step-by-step guide"):
                path=LEARNING_ROADMAP.get(sk,f"Search '{sk} tutorial for beginners' on YouTube → practice → build 1 project on GitHub.")
                steps_learn=[s.strip() for s in path.split("→")]
                for i,step in enumerate(steps_learn):
                    st.markdown(f"""<div class="step-card" style="border-left-color:#6366f1;">
                        <div style='display:flex;align-items:center;gap:12px;'>
                            <div style='background:#6366f1;color:#fff;border-radius:50%;width:26px;height:26px;
                                 display:flex;align-items:center;justify-content:center;font-weight:800;font-size:.8rem;flex-shrink:0;'>{i+1}</div>
                            <p style='color:#e2e8f0;margin:0;font-size:.86rem;'>{step}</p>
                        </div>
                    </div>""", unsafe_allow_html=True)
    else:
        st.markdown(f'<div class="alert-success">🚀 You have all required skills for <strong>{role}</strong>! Focus on projects and interview practice.</div>', unsafe_allow_html=True)
    st.markdown("---"); st.subheader("📊 Your Readiness Across All Roles")
    all_readiness={}
    for r in ROLE_DATA:
        rq=set(ROLE_DATA[r]["skills"]); all_readiness[r]=int(len(rq&us)/len(rq)*100) if rq else 0
    sorted_ready=sorted(all_readiness.items(),key=lambda x:x[1],reverse=True)
    fig_bar=go.Figure(go.Bar(x=[v for _,v in sorted_ready],y=[k for k,_ in sorted_ready],orientation="h",marker_color=["#22c55e" if v>=70 else "#f59e0b" if v>=40 else "#ef4444" for _,v in sorted_ready],text=[f"{v}%" for _,v in sorted_ready],textposition="outside"))
    fig_bar.update_layout(template="plotly_dark",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",height=360,xaxis_range=[0,115],margin=dict(l=0,r=60,t=10,b=0))
    st.plotly_chart(fig_bar, width="stretch")

# ═══════════════════════════════════════════════════════════════════════════════
# TRENDING JOBS 2026
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Trending Jobs 2026":
    st.markdown('<div class="sec-header">🔥 Live India Tech Jobs Stream</div>', unsafe_allow_html=True)

    def _humanize_posted(raw_posted):
        try:
            ts = pd.to_datetime(raw_posted, errors="coerce", utc=True)
            if pd.isna(ts):
                return "Recently"
            delta = pd.Timestamp.now(tz=ts.tz) - ts
            sec = int(delta.total_seconds())
            if sec < 3600:
                return f"{max(sec // 60, 1)} min ago"
            if sec < 86400:
                return f"{sec // 3600} hours ago"
            if sec < 604800:
                return f"{sec // 86400} days ago"
            return f"{max(sec // 604800, 1)} weeks ago"
        except Exception:
            return "Recently"

    def _exp_bucket(title_text, role_text):
        txt = f"{title_text} {role_text}".lower()
        if any(k in txt for k in ["intern", "fresher", "junior", "entry"]):
            return "0-2 yrs"
        if any(k in txt for k in ["senior", "lead", "principal", "manager", "architect"]):
            return "5+ yrs"
        return "2-5 yrs"

    def _work_type(market_tag):
        mt = str(market_tag).lower()
        if "remote" in mt:
            return "Remote"
        if "india" in mt:
            return "Onsite"
        return "Hybrid"

    def _match_score(job_role):
        user_sk = set(sg("p_skills", []))
        role_data = ROLE_DATA.get(str(job_role), {})
        req = set(role_data.get("skills", []))
        if req:
            return int(len(req & user_sk) / len(req) * 100)
        baseline = 55 + min(sg("p_proj_count", 0) * 2, 10) + min(sg("p_cert_count", 0) * 2, 10)
        return min(int(baseline), 92)

    def _score_class(score):
        if score >= 70:
            return "lj-score lj-score-high"
        if score >= 45:
            return "lj-score lj-score-mid"
        return "lj-score lj-score-low"

    live_jobs, live_err, fetched_at = fetch_live_india_jobs(max_jobs=220)

    sync_label = "just now"
    if fetched_at is not None:
        sync_label = _humanize_posted(fetched_at)
    st.markdown(f"""<div class='lj-live-pill'><span class='lj-live-dot'></span>Live Jobs • Updated {sync_label}</div>""", unsafe_allow_html=True)

    if live_jobs:
        india_count = sum(1 for j in live_jobs if j.get("market_tag") == "India")
        remote_count = sum(1 for j in live_jobs if j.get("market_tag") == "Global Remote")
        sync_time = fetched_at.strftime("%H:%M") if fetched_at is not None else pd.Timestamp.now().strftime("%H:%M")

        m1, m2, m3 = st.columns(3)
        m1.markdown(f'<div class="kpi compact"><div class="icon">🟢</div><div class="val" style="color:#22c55e;">{india_count}</div><div class="lbl">India Jobs</div></div>', unsafe_allow_html=True)
        m2.markdown(f'<div class="kpi compact"><div class="icon">🌍</div><div class="val" style="color:#0EA5E9;">{remote_count}</div><div class="lbl">Remote Jobs</div></div>', unsafe_allow_html=True)
        m3.markdown(f'<div class="kpi compact"><div class="icon">⏱</div><div class="val" style="color:#8B5CF6;font-size:1rem;">{sync_time}</div><div class="lbl">Last Sync</div></div>', unsafe_allow_html=True)

        st.markdown("<p class='lj-filter-cap'>Search by role/company and filter by department, location, work type, and experience.</p>", unsafe_allow_html=True)
        f1, f2, f3, f4, f5 = st.columns([1.7, 1.1, 1.1, 1, 1])
        with f1:
            search_query = st.text_input("Search by Role / Company", placeholder="e.g. Full Stack, Elece, Data Engineer")
        with f2:
            selected_department = st.selectbox("Department", DEPARTMENT_FILTER_OPTIONS, index=0)
        all_locations = sorted({str(j.get("location", "India")).strip() for j in live_jobs if str(j.get("location", "")).strip()})
        with f3:
            selected_location = st.selectbox("Location", ["All locations"] + all_locations, index=0)
        with f4:
            selected_job_type = st.selectbox("Work Type", ["Both", "Remote only", "Onsite only"], index=0)
        with f5:
            selected_experience = st.selectbox("Experience", ["All", "0-2 yrs", "2-5 yrs", "5+ yrs"], index=0)

        filtered_jobs = []
        for j in live_jobs:
            title_txt = str(j.get("title", "Tech Role"))
            company_txt = str(j.get("company", "Unknown"))
            location_txt = str(j.get("location", "India"))
            role_txt = str(j.get("role", "Other Tech"))
            dept_txt = str(j.get("department", "Remaining Departments"))
            work_type_txt = _work_type(j.get("market_tag", ""))
            exp_txt = _exp_bucket(title_txt, role_txt)

            if search_query:
                q = search_query.strip().lower()
                if q not in f"{title_txt} {company_txt} {role_txt}".lower():
                    continue
            if selected_department != "All Departments" and dept_txt != selected_department:
                continue
            if selected_location != "All locations" and selected_location.lower() not in location_txt.lower():
                continue
            if selected_job_type == "Remote only" and work_type_txt != "Remote":
                continue
            if selected_job_type == "Onsite only" and work_type_txt != "Onsite":
                continue
            if selected_experience != "All" and exp_txt != selected_experience:
                continue

            j["_exp_bucket"] = exp_txt
            j["_work_type"] = work_type_txt
            filtered_jobs.append(j)

        st.subheader(f"🟢 Live Openings — {selected_department}")
        st.caption(f"Showing {len(filtered_jobs)} jobs out of {len(live_jobs)} live openings.")

        for idx, job in enumerate(filtered_jobs[:30]):
            title = html.escape(str(job.get("title", "Tech Role")))
            company = html.escape(str(job.get("company", "Unknown")))
            location = html.escape(str(job.get("location", "India")))
            source = html.escape(str(job.get("source", "API")))
            posted = str(job.get("posted", ""))
            role = html.escape(str(job.get("role", "Other Tech")))
            department = html.escape(str(job.get("department", "Remaining Departments")))
            work_type = html.escape(str(job.get("_work_type", "Hybrid")))
            exp_bucket = html.escape(str(job.get("_exp_bucket", "2-5 yrs")))
            url = html.escape(str(job.get("url", "#")))
            posted_ago = _humanize_posted(posted)
            initials = "".join([p[0] for p in company.split() if p][:2]).upper() or "CO"
            score = _match_score(job.get("role", ""))
            score_class = _score_class(score)

            st.markdown(
                f"""<div class='lj-card'>
                    <div class='lj-head'>
                        <div class='lj-main'>
                            <div class='lj-logo'>{initials}</div>
                            <div style='min-width:0;'>
                                <h4 class='lj-title'>{title}</h4>
                                <p class='lj-meta'>{company} • {location}</p>
                                <div class='lj-chips'>
                                    <span class='lj-chip lj-chip-role'>Role: {role}</span>
                                    <span class='lj-chip lj-chip-dept'>Dept: {department}</span>
                                    <span class='lj-chip lj-chip-work'>{work_type}</span>
                                    <span class='lj-chip lj-chip-exp'>{exp_bucket}</span>
                                    <span class='{score_class}'>🎯 {score}% Match</span>
                                </div>
                            </div>
                        </div>
                        <div style='display:flex;flex-direction:column;align-items:flex-end;gap:8px;'>
                            <div class='lj-bookmark' title='Save Job'>★</div>
                            <p class='lj-posted'>{posted_ago}</p>
                        </div>
                    </div>
                    <div class='lj-actions'>
                        <a class='lj-btn lj-btn-primary' href='{url}' target='_blank'>Apply Now</a>
                        <a class='lj-btn lj-btn-secondary' href='{url}' target='_blank'>View Details</a>
                        <span style='color:#94A3B8;font-size:.72rem;font-weight:600;margin-left:auto;'>Source: {source}</span>
                    </div>
                </div>""",
                unsafe_allow_html=True,
            )

        if not filtered_jobs:
            st.markdown("""<div class="alert-warn">
                ⚠️ No openings found for this search/filter combination. Try broader filters.
            </div>""", unsafe_allow_html=True)

        if live_err:
            st.caption(f"Partial API info: {live_err}")
    else:
        st.markdown("""<div class="alert-warn">
            ⚠️ Could not fetch live India jobs right now. Showing fallback trend cards.
        </div>""", unsafe_allow_html=True)
        if live_err:
            st.caption(f"API info: {live_err}")

        sk1, sk2 = st.columns(2)
        sk1.markdown("<div class='lj-skeleton' style='height:86px; margin-bottom:10px;'></div>", unsafe_allow_html=True)
        sk2.markdown("<div class='lj-skeleton' style='height:86px; margin-bottom:10px;'></div>", unsafe_allow_html=True)
        st.markdown("<div class='lj-skeleton' style='height:86px; margin-bottom:12px;'></div>", unsafe_allow_html=True)

        for job in TRENDING_2026:
            dc="#22c55e" if job["demand"]>=90 else "#f59e0b" if job["demand"]>=80 else "#94a3b8"
            st.markdown(
                f"""<div class='jcard' style='border-color:{dc};'>
                    <h4>📈 {job['title']}</h4>
                    <p style='color:#475569;font-size:.84rem;margin:8px 0;'>💡 {job['note']}</p>
                    <p style='color:#64748b;font-size:.78rem;margin:0;'>Fallback demand score: {job['demand']}%</p>
                </div>""",
                unsafe_allow_html=True
            )

# ═══════════════════════════════════════════════════════════════════════════════
# ABOUT
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "About":
    st.markdown('<div class="sec-header">ℹ️ About This Platform</div>', unsafe_allow_html=True)
    st.markdown("""<div style='background:linear-gradient(135deg,#1e293b,#0f172a);border:1px solid #334155;border-radius:20px;padding:28px 32px;'>
        <h2 style='color:#a78bfa;margin:0 0 16px;font-size:1.3rem;font-weight:800;'>🎓 AI Career Guidance & Job Placement Prediction System</h2>
        <p style='color:#94a3b8;font-size:.88rem;line-height:1.7;margin:0;'>
            An industry-grade career intelligence platform for B.Tech students. Fill your profile once — the system automatically
            powers all AI features: placement prediction, career path prediction, skill gap analysis, and personalised recommendations.
        </p>
    </div>""", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    col_a,col_b=st.columns(2)
    with col_a:
        st.markdown("""<div class="form-card"><div class="form-title">🤖 Placement Model</div>
            <table style='width:100%;border-collapse:collapse;font-size:.84rem;'>
                <tr><td style='color:#64748b;padding:6px 0;'>Algorithm</td><td style='color:#e2e8f0;'>GradientBoostingClassifier</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Task</td><td style='color:#22c55e;'>Placed / Not Placed prediction</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Accuracy</td><td style='color:#e2e8f0;'><strong>83.7%</strong></td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Dataset</td><td style='color:#e2e8f0;'>Job_Placement_Data.csv (215 records)</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Features</td><td style='color:#e2e8f0;'>12 academic + experience features</td></tr>
            </table></div>""", unsafe_allow_html=True)
    with col_b:
        st.markdown("""<div class="form-card"><div class="form-title">🎯 Career Path Model</div>
            <table style='width:100%;border-collapse:collapse;font-size:.84rem;'>
                <tr><td style='color:#64748b;padding:6px 0;'>Algorithm</td><td style='color:#e2e8f0;'>RandomForestClassifier</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Task</td><td style='color:#22c55e;'>Career path prediction (10 paths)</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Dataset</td><td style='color:#e2e8f0;'>career_path_data.csv</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Input</td><td style='color:#e2e8f0;'>Degree + Spec + Skills + % from profile</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Output</td><td style='color:#e2e8f0;'>Probability for each career path</td></tr>
            </table></div>""", unsafe_allow_html=True)
    st.markdown("""<div class="form-card"><div class="form-title">🚀 How to Run</div>
        <pre style='background:#0f172a;border-radius:10px;padding:16px;color:#e2e8f0;font-size:.82rem;line-height:1.7;overflow-x:auto;'>
# 1. Install dependencies
pip install -r requirements.txt

# 2. Train ML models (generates .pkl files)
python train_models.py

# 3. Launch the app
streamlit run app.py
        </pre></div>""", unsafe_allow_html=True)
    st.markdown("""<div class="form-card"><div class="form-title">📋 All Features</div>
        <div style='display:grid;grid-template-columns:1fr 1fr;gap:10px;font-size:.84rem;'>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Student Profile (one-time fill)</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Placement ML Prediction from profile</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Career Path ML (auto from profile)</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Resume ATS Analyzer (PDF/DOCX)</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Skill Gap Analysis + Learning Roadmap</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Trending Jobs 2026 + Your Match %</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Interactive Plotly Charts & Radar</span></div>
        </div></div>""", unsafe_allow_html=True)

