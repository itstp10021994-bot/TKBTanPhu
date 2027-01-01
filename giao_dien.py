"""LỚP GIAO DIỆN — design system + component dùng lại cho toàn app.

Phong cách: Modern Enterprise + Apple Minimalist + Light Glassmorphism; nền sáng / tối theo Streamlit theme
(⋮ → Settings). Token 3 lớp: primitive (--p-*) → semantic (--s-*) → component (--c-*). Màu dùng `light-dark()`,
Streamlit đặt `color-scheme` trên .stApp nên mọi thứ đổi theo nền.

Chỉ chứa giao diện: không có quy tắc nghiệp vụ ở đây.
"""
from __future__ import annotations

import html
import io
import re
from contextlib import contextmanager

import pandas as pd
import streamlit as st

# ---------------------------------------------------------------------------------------------------------------
# TOKENS + CSS
# ---------------------------------------------------------------------------------------------------------------
CSS = r"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

/* ============ 1. PRIMITIVE ============ */
.stApp{
  --p-blue-500:#0071E3; --p-blue-400:#0A84FF; --p-green-600:#248A3D; --p-green-400:#30D158;
  --p-red-600:#D70015; --p-red-400:#FF453A; --p-orange-600:#C93400; --p-orange-400:#FF9F0A;
  --p-gray-0:#FFFFFF; --p-gray-50:#F5F5F7; --p-gray-100:#EDEDF2; --p-gray-500:#6E6E73; --p-gray-700:#424245;
  --p-gray-900:#1D1D1F; --p-dark-0:#000000; --p-dark-1:#1C1C1E; --p-dark-2:#2C2C2E; --p-dark-3:#3A3A3C;
  --p-radius-sm:8px; --p-radius-md:12px; --p-radius-lg:16px; --p-radius-xl:20px; --p-radius-pill:999px;
  --p-space-1:4px; --p-space-2:8px; --p-space-3:12px; --p-space-4:16px; --p-space-5:20px; --p-space-6:24px;
  --p-dur-fast:.15s; --p-dur:.22s; --p-ease:cubic-bezier(.2,.8,.2,1);

/* ============ 2. SEMANTIC (sáng | tối) ============ */
  --s-bg: light-dark(var(--p-gray-50), var(--p-dark-0));
  --s-surface: light-dark(rgba(255,255,255,.72), rgba(28,28,30,.62));        /* kính */
  --s-surface-2: light-dark(rgba(255,255,255,.52), rgba(44,44,46,.55));
  --s-solid: light-dark(var(--p-gray-0), var(--p-dark-1));
  --s-fill: light-dark(rgba(118,118,128,.12), rgba(118,118,128,.24));
  --s-border: light-dark(rgba(0,0,0,.08), rgba(255,255,255,.10));
  --s-border-2: light-dark(rgba(0,0,0,.05), rgba(255,255,255,.06));
  --s-text: light-dark(var(--p-gray-900), #F5F5F7);
  --s-text-2: light-dark(var(--p-gray-700), #D1D1D6);
  --s-muted: light-dark(var(--p-gray-500), #98989D);
  --s-accent: light-dark(var(--p-blue-500), var(--p-blue-400));
  --s-accent-soft: light-dark(rgba(0,113,227,.10), rgba(10,132,255,.18));
  --s-success: light-dark(var(--p-green-600), var(--p-green-400)); --s-success-soft: light-dark(rgba(52,199,89,.14), rgba(48,209,88,.18));
  --s-danger: light-dark(var(--p-red-600), var(--p-red-400));     --s-danger-soft: light-dark(rgba(255,59,48,.11), rgba(255,69,58,.18));
  --s-warning: light-dark(var(--p-orange-600), var(--p-orange-400)); --s-warning-soft: light-dark(rgba(255,149,0,.13), rgba(255,159,10,.18));
  --s-ink: light-dark(var(--p-gray-900), var(--p-dark-2));         /* nền đậm: đầu bảng */
  --s-shadow: 0 1px 1px light-dark(rgba(0,0,0,.04), rgba(0,0,0,.4)), 0 12px 32px -16px light-dark(rgba(0,0,0,.18), rgba(0,0,0,.8));
  --s-shadow-lift: 0 2px 4px light-dark(rgba(0,0,0,.05), rgba(0,0,0,.5)), 0 20px 40px -18px light-dark(rgba(0,113,227,.35), rgba(10,132,255,.45));
  --s-blur: saturate(180%) blur(22px);
  --s-ring: 0 0 0 2px var(--s-bg), 0 0 0 4px var(--s-accent);

/* ============ 3. COMPONENT ============ */
  --c-card-bg: var(--s-surface); --c-card-border: var(--s-border); --c-card-radius: var(--p-radius-xl);
  --c-card-pad: var(--p-space-4) var(--p-space-5) var(--p-space-3) var(--p-space-5);
  --c-btn-radius: var(--p-radius-md); --c-btn-primary-bg: var(--s-accent); --c-btn-bg: var(--s-surface);
  --c-tab-track: var(--s-fill); --c-tab-active: light-dark(#FFFFFF, #636366);
  --c-kpi-value: var(--s-text); --c-badge-bg: var(--s-accent);
  --c-table-head: var(--s-ink);
  /* bí danh cũ (HTML trong app dùng) */
  --text: var(--s-text); --text-2: var(--s-text-2); --muted: var(--s-muted); --line: var(--s-border); --line-2: var(--s-border-2);
  --card: var(--s-solid); --chinh: var(--s-accent); --chinh-d: var(--s-accent); --chinh-50: var(--s-accent-soft);
  --navy: var(--s-text); --shadow: var(--s-shadow);

  color: var(--s-text);
  background:
    radial-gradient(1100px 600px at 105% -10%, light-dark(rgba(0,113,227,.10), rgba(10,132,255,.16)), transparent 60%),
    radial-gradient(900px 520px at -10% 110%, light-dark(rgba(175,82,222,.08), rgba(191,90,242,.14)), transparent 60%),
    radial-gradient(700px 420px at 60% 120%, light-dark(rgba(52,199,89,.06), rgba(48,209,88,.08)), transparent 60%),
    var(--s-bg) !important;
  background-attachment: fixed !important;
}

/* ============ NỀN TẢNG ============ */
html{ font-size:14px; }
html, body, .stApp, .stApp button, .stApp input, .stApp textarea, .stApp select{
  font-family:-apple-system, BlinkMacSystemFont, "SF Pro Text", "SF Pro Display", "Inter", "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif !important;
  -webkit-font-smoothing:antialiased; -moz-osx-font-smoothing:grayscale; }
.stApp{ font-size:.93rem; line-height:1.45; }
.stApp h1, .stApp h2, .stApp h3, .stApp h4{ letter-spacing:-.022em; color:var(--s-text) !important; }
.stApp b, .stApp strong{ font-weight:650; color:var(--s-text); }
.stMarkdown p, .stMarkdown li{ font-size:.92rem; line-height:1.45; margin-bottom:.25rem; color:var(--s-text-2); }
a{ color:var(--s-accent) !important; }
[data-testid="stHeader"]{ height:2.4rem; background:transparent; }
[data-testid="stToolbarActions"], [data-testid="stDecoration"], [data-testid="stAppDeployButton"], .stAppDeployButton{ display:none !important; }
[data-testid="stMainBlockContainer"]{ padding:2.4rem 2rem 2rem 2rem; max-width:1440px; }
[data-testid="stVerticalBlock"], [data-testid="stHorizontalBlock"]{ gap:.7rem; }
.stApp hr, [data-testid="stDivider"] hr{ margin:.5rem 0 !important; border-color:var(--s-border) !important; }
*:focus-visible{ outline:none !important; box-shadow:var(--s-ring) !important; border-radius:var(--p-radius-sm); }

/* ============ TOPBAR ============ */
.topbar{ display:flex; align-items:center; gap:var(--p-space-4); flex-wrap:wrap; margin:0 0 var(--p-space-3) 0;
  padding:var(--p-space-3) var(--p-space-5); border-radius:var(--p-radius-xl); background:var(--c-card-bg);
  backdrop-filter:var(--s-blur); -webkit-backdrop-filter:var(--s-blur); border:1px solid var(--c-card-border); box-shadow:var(--s-shadow); }
.topbar .tb-chinh{ flex:1 1 360px; min-width:0; }
.topbar .tb-duong{ font-size:.72rem; font-weight:600; letter-spacing:.06em; text-transform:uppercase; color:var(--s-muted); }
.topbar h1{ font-size:1.25rem !important; font-weight:700 !important; margin:1px 0 0 0 !important; padding:0 !important; }
.topbar p{ margin:2px 0 0 0; font-size:.8rem; color:var(--s-muted); }
.topbar p b{ color:var(--s-text); }
.topbar .tb-chips{ display:flex; gap:6px; flex-wrap:wrap; align-items:center; }
.tb-chip{ font-size:.74rem; font-weight:600; padding:4px 10px; border-radius:var(--p-radius-pill); background:var(--s-fill); color:var(--s-text-2); white-space:nowrap; }
.tb-chip.nhan{ background:var(--s-accent); color:#fff; }
.tb-chip.ok{ background:var(--s-success-soft); color:var(--s-success); }
.tb-chip.loi{ background:var(--s-danger-soft); color:var(--s-danger); }
.tb-chip.cb{ background:var(--s-warning-soft); color:var(--s-warning); }
.tb-chip.user{ background:var(--s-solid); border:1px solid var(--s-border); }

/* ============ THẺ · NHÓM · TIÊU ĐỀ MỤC ============ */
[class*="st-key-the_"]{ background:var(--c-card-bg) !important; backdrop-filter:var(--s-blur); -webkit-backdrop-filter:var(--s-blur);
  border:1px solid var(--c-card-border) !important; border-radius:var(--c-card-radius) !important; box-shadow:var(--s-shadow) !important;
  padding:var(--c-card-pad) !important; }
[class*="st-key-nhom_"]{ background:var(--s-surface-2) !important; border:1px solid var(--s-border) !important;
  border-left:3px solid var(--s-accent) !important; border-radius:var(--p-radius-lg) !important; padding:12px 16px 8px 16px !important; margin-bottom:6px; }
[class*="st-key-nhom_dong"]{ border-left-color:var(--s-warning) !important; }
[class*="st-key-nhom_dong3"], [class*="st-key-nhom_xanh3"]{ background:var(--s-solid) !important; }
.nhom-dau{ display:flex; flex-wrap:wrap; align-items:center; gap:8px 10px; margin:0 0 6px 0; }
.nhom-chip{ font-weight:650; font-size:.9rem; padding:3px 12px; border-radius:var(--p-radius-sm); background:var(--s-accent-soft); color:var(--s-accent); }
.nhom-chip.dong1, .nhom-chip.dong2, .nhom-chip.dong3{ background:var(--s-warning-soft); color:var(--s-warning); }
.nhom-mo-ta{ color:var(--s-muted); font-size:.84rem; }
.nhom-mo-ta b{ color:var(--s-text); }
.section-title{ display:flex; align-items:center; gap:8px; margin:2px 0 4px 0; }
.section-badge{ background:var(--c-badge-bg); color:#fff; font-size:.72rem; font-weight:700; min-width:24px; height:24px; padding:0 6px;
  border-radius:var(--p-radius-sm); display:flex; align-items:center; justify-content:center; flex-shrink:0; }
.section-title h3{ margin:0 !important; padding:0 !important; font-size:1rem !important; font-weight:700 !important; }
.section-sub{ color:var(--s-muted); font-size:.8rem; margin:2px 0 8px 32px; line-height:1.45; }
.section-sub b{ color:var(--s-text); } .section-sub i{ color:var(--s-accent); }
.section-sub ul{ margin:0; padding-left:1.1rem; } .section-sub li{ margin:0 0 1px 0; font-size:.8rem; }
.result-title, .login-title{ font-size:1.2rem; font-weight:700; color:var(--s-text); margin:4px 0 10px 0; }
.login-title{ text-align:center; }
/* 2 cột thẻ cao bằng nhau */
[data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] > [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"] > [class*="st-key-the_"]){ align-items:stretch !important; }
[data-testid="stColumn"]:has(> [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"] > [class*="st-key-the_"]){ display:flex; flex-direction:column; }
[data-testid="stColumn"] > [data-testid="stVerticalBlock"]:has(> [data-testid="stLayoutWrapper"] > [class*="st-key-the_"]){ flex:1 1 auto; height:100%; }
[data-testid="stColumn"] > [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"]:last-child:has(> [class*="st-key-the_"]){ flex:1 1 auto; display:flex; flex-direction:column; }
[data-testid="stColumn"] > [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"]:last-child > [class*="st-key-the_"]{ flex:1 1 auto; }

/* ============ KPI ============ */
.o-so-lieu{ display:grid; grid-template-columns:repeat(auto-fit, minmax(150px, 1fr)); gap:10px; margin:0 0 10px 0; }
.o-sl{ display:grid; grid-template-columns:34px 1fr; column-gap:10px; align-items:center; padding:10px 12px; border-radius:var(--p-radius-lg);
  background:var(--c-card-bg); backdrop-filter:var(--s-blur); -webkit-backdrop-filter:var(--s-blur); border:1px solid var(--s-border);
  box-shadow:var(--s-shadow); color:var(--s-text); transition:transform var(--p-dur) var(--p-ease); }
.o-sl:hover{ transform:translateY(-2px); }
.o-sl .bieu-tuong{ grid-row:1 / span 3; width:34px; height:34px; border-radius:10px; display:flex; align-items:center; justify-content:center; font-size:.95rem; background:var(--s-accent-soft); }
.o-sl.mint .bieu-tuong{ background:var(--s-success-soft); } .o-sl.coral .bieu-tuong{ background:var(--s-danger-soft); }
.o-sl.yellow .bieu-tuong{ background:var(--s-warning-soft); } .o-sl.trang .bieu-tuong{ background:var(--s-fill); }
.o-sl .so{ font-size:1.28rem; font-weight:700; color:var(--c-kpi-value); letter-spacing:-.02em; line-height:1.1; }
.o-sl .nhan{ font-size:.75rem; font-weight:600; color:var(--s-text-2); }
.o-sl .phu{ font-size:.68rem; color:var(--s-muted); }

/* ============ THANH TIẾN ĐỘ ============ */
.thanh-buoc{ display:flex; align-items:center; margin:4px 0 12px 0; flex-wrap:wrap; gap:0; }
.thanh-buoc .buoc{ display:flex; align-items:center; gap:10px; padding:8px 12px; border-radius:var(--p-radius-lg); flex:1 1 170px; min-width:170px;
  background:var(--c-card-bg); backdrop-filter:var(--s-blur); border:1px solid var(--s-border); box-shadow:var(--s-shadow); }
.thanh-buoc .buoc .so{ width:28px; height:28px; flex:0 0 28px; border-radius:50%; display:flex; align-items:center; justify-content:center;
  font-weight:700; background:var(--s-fill); color:var(--s-muted); }
.thanh-buoc .buoc.xong .so{ background:var(--s-success); color:#fff; }
.thanh-buoc .buoc.loi .so{ background:var(--s-danger); color:#fff; } .thanh-buoc .buoc.loi{ border-color:var(--s-danger-soft); }
.thanh-buoc .buoc.dang .so{ background:var(--s-accent); color:#fff; }
.thanh-buoc .buoc .ten{ font-weight:650; font-size:.92rem; color:var(--s-text); }
.thanh-buoc .buoc .mo-ta{ font-size:.76rem; color:var(--s-muted); line-height:1.25; } .thanh-buoc .buoc .mo-ta b{ color:var(--s-danger); }
.thanh-buoc .noi{ width:14px; height:2px; background:var(--s-border); flex:0 0 14px; }
@media (max-width:900px){ .thanh-buoc .noi{ display:none; } .thanh-buoc{ gap:8px; } }

/* ============ TRẠNG THÁI (Empty · Error · Success · Info) ============ */
.trang-thai{ display:flex; gap:14px; align-items:flex-start; padding:16px 18px; border-radius:var(--p-radius-lg); margin:4px 0 10px 0;
  background:var(--s-surface-2); border:1px solid var(--s-border); }
.trang-thai .tt-icon{ width:40px; height:40px; flex:0 0 40px; border-radius:12px; display:flex; align-items:center; justify-content:center; font-size:1.2rem; background:var(--s-fill); }
.trang-thai .tt-ten{ font-weight:700; color:var(--s-text); font-size:.95rem; }
.trang-thai .tt-mo-ta{ color:var(--s-muted); font-size:.82rem; margin-top:2px; line-height:1.45; } .trang-thai .tt-mo-ta b{ color:var(--s-text); }
.trang-thai.trong{ border-style:dashed; }
.trang-thai.loi{ background:var(--s-danger-soft); border-color:transparent; } .trang-thai.loi .tt-icon{ background:var(--s-danger); color:#fff; }
.trang-thai.ok{ background:var(--s-success-soft); border-color:transparent; } .trang-thai.ok .tt-icon{ background:var(--s-success); color:#fff; }
.trang-thai.cb{ background:var(--s-warning-soft); border-color:transparent; } .trang-thai.cb .tt-icon{ background:var(--s-warning); color:#fff; }
.trang-thai.tin .tt-icon{ background:var(--s-accent-soft); }

/* ============ LỐI TẮT (Tổng quan) ============ */
[class*="st-key-loi_tat_"] button{ min-height:88px !important; height:auto !important; border-radius:var(--p-radius-lg) !important; text-align:left;
  background:var(--c-card-bg) !important; border:1px solid var(--s-border) !important; box-shadow:var(--s-shadow) !important;
  transition:transform var(--p-dur) var(--p-ease), box-shadow var(--p-dur) var(--p-ease) !important; }
[class*="st-key-loi_tat_"] button:hover{ transform:translateY(-3px); box-shadow:var(--s-shadow-lift) !important; border-color:var(--s-accent) !important; }
[class*="st-key-loi_tat_"] button > div{ justify-content:flex-start !important; }
[class*="st-key-loi_tat_"] button p{ white-space:normal !important; text-align:left; font-size:.76rem !important; color:var(--s-muted) !important; font-weight:500 !important; line-height:1.4; }
[class*="st-key-loi_tat_"] button p strong{ display:block; font-size:.95rem; color:var(--s-text) !important; font-weight:700; margin-bottom:2px; }

/* ============ NÚT ============ */
.stButton>button, .stDownloadButton>button, .stFormSubmitButton>button{ border-radius:var(--c-btn-radius) !important; font-weight:600 !important;
  min-height:2.05rem !important; padding:.2rem .8rem !important; background:var(--c-btn-bg) !important; backdrop-filter:var(--s-blur);
  border:1px solid var(--s-border) !important; color:var(--s-accent) !important; box-shadow:none !important;
  transition:background var(--p-dur-fast), border-color var(--p-dur-fast), transform var(--p-dur-fast) !important; }
.stButton>button p, .stDownloadButton>button p, .stFormSubmitButton>button p{ color:inherit !important; font-weight:600 !important; font-size:.86rem !important; }
.stButton>button:hover, .stDownloadButton>button:hover, .stFormSubmitButton>button:hover{ background:var(--s-accent-soft) !important; border-color:var(--s-accent) !important; }
.stButton>button:active, .stDownloadButton>button:active{ transform:scale(.98); }
.stButton>button[kind="primary"], .stDownloadButton>button[kind="primary"], .stFormSubmitButton>button[kind="primaryFormSubmit"]{
  background:var(--c-btn-primary-bg) !important; color:#fff !important; border:none !important;
  box-shadow:0 6px 16px -8px light-dark(rgba(0,113,227,.7), rgba(10,132,255,.8)) !important; }
.stButton>button[kind="primary"]:hover, .stDownloadButton>button[kind="primary"]:hover{ filter:brightness(1.08); color:#fff !important; }
.stButton>button:disabled, .stDownloadButton>button:disabled{ opacity:.5; }
[class*="st-key-cc_"] button, [class*="st-key-mo_"] button{ min-height:2.1rem !important; height:2.1rem; padding:.15rem .5rem !important; white-space:nowrap; }
[class*="st-key-cc_"] button p, [class*="st-key-mo_"] button p{ font-size:.82rem !important; overflow:hidden; text-overflow:ellipsis; }
[class*="st-key-cc_"] [data-testid="stHorizontalBlock"], [class*="st-key-cc_"] [data-testid="stVerticalBlock"]{ gap:.45rem; }
[class*="st-key-chan_"] button{ min-height:1.95rem !important; padding:.1rem .9rem !important; }

/* ============ FORM ============ */
[data-testid="stWidgetLabel"]{ min-height:0; margin-bottom:.1rem; }
[data-testid="stWidgetLabel"] p{ font-size:.82rem !important; font-weight:600 !important; color:var(--s-text-2) !important; }
[data-testid="stCaptionContainer"]{ margin-bottom:0 !important; }
[data-testid="stCaptionContainer"] p, .stCaption{ font-size:.78rem !important; line-height:1.4; color:var(--s-muted) !important; }
[data-testid="stCaptionContainer"] p b, [data-testid="stCaptionContainer"] p strong{ color:var(--s-text) !important; }
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="select"] > div, [data-baseweb="textarea"], [data-testid="stDateInput"] input{ border-radius:var(--p-radius-md) !important; min-height:2.15rem !important; }
[data-baseweb="input"] input, [data-baseweb="select"] input, [data-baseweb="select"] div{ font-size:.88rem; }
[data-baseweb="input"] input{ padding-top:.35rem !important; padding-bottom:.35rem !important; }
[data-testid="stNumberInputContainer"]{ height:2.15rem; } [data-testid="stNumberInput"] button{ width:1.9rem; }
[data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"]{ min-height:2.15rem; }
[data-testid="stTextInputRootElement"] input{ padding:.3rem .6rem !important; font-size:.88rem; }
[data-baseweb="tag"]{ height:1.5rem; font-size:.78rem; }
[data-testid="stFileUploaderDropzone"]{ padding:.2rem .5rem !important; min-height:0 !important; border-radius:var(--p-radius-md) !important; }
[data-testid="stFileUploaderDropzoneInstructions"]{ display:none !important; }
[data-testid="stFileUploaderDropzone"] button{ min-height:1.8rem; padding:.1rem .7rem; }
.stRadio [role="radiogroup"] label p, .stCheckbox label p, [data-testid="stToggle"] label p{ font-size:.86rem; }
[data-testid="stForm"]{ background:var(--c-card-bg) !important; border-color:var(--s-border) !important; border-radius:var(--p-radius-lg) !important; padding:.6rem .8rem; }

/* ============ TAB (segmented iOS) ============ */
.stTabs [data-baseweb="tab-list"], .stTabs [role="tablist"]{ background:var(--c-tab-track) !important; border:none !important; box-shadow:none !important;
  border-radius:11px !important; padding:3px !important; gap:2px !important; width:fit-content; max-width:100%; flex-wrap:wrap; }
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"]{ display:none; }
.stTabs [data-testid="stTab"]{ background:transparent; border-radius:8px !important; padding:4px 12px !important; font-weight:600; color:var(--s-text-2) !important; min-height:0; height:auto; }
.stTabs [data-testid="stTab"] p{ font-size:.82rem; }
.stTabs [data-testid="stTab"]:hover{ background:light-dark(rgba(255,255,255,.55), rgba(255,255,255,.06)) !important; color:var(--s-text) !important; }
.stTabs [data-testid="stTab"][aria-selected="true"]{ background:var(--c-tab-active) !important; box-shadow:0 3px 8px rgba(0,0,0,.12), 0 3px 1px rgba(0,0,0,.04) !important; }
.stTabs [data-testid="stTab"][aria-selected="true"] p{ color:var(--s-text) !important; font-weight:650 !important; }
.stTabs [data-baseweb="tab-panel"]{ padding-top:.6rem; }

/* ============ BẢNG · CHỈ SỐ · THÔNG BÁO · MỞ RỘNG ============ */
[data-testid="stDataFrame"], [data-testid="stDataEditor"]{ background:var(--s-solid) !important; border:1px solid var(--s-border) !important; border-radius:var(--p-radius-md) !important; overflow:hidden; }
[data-testid="stMetric"]{ background:var(--c-card-bg) !important; backdrop-filter:var(--s-blur); border:1px solid var(--s-border) !important; border-radius:var(--p-radius-md); padding:8px 12px; box-shadow:var(--s-shadow); }
[data-testid="stMetricLabel"] p{ color:var(--s-muted) !important; font-weight:600 !important; font-size:.75rem !important; }
[data-testid="stMetricValue"]{ color:var(--s-text) !important; font-weight:700 !important; font-size:1.25rem !important; letter-spacing:-.02em; }
[data-testid="stAlert"]{ border-radius:var(--p-radius-md) !important; padding:.55rem .8rem; } [data-testid="stAlert"] p{ font-size:.84rem; }
[data-testid="stAlertContainer"]{ padding:.5rem .8rem !important; }
[data-testid="stExpander"] details{ background:var(--c-card-bg) !important; backdrop-filter:var(--s-blur); border:1px solid var(--s-border) !important; border-radius:var(--p-radius-lg) !important; }
[data-testid="stExpander"] summary{ padding:.45rem .8rem; } [data-testid="stExpander"] summary p{ font-weight:600 !important; font-size:.86rem; color:var(--s-text) !important; }
[data-testid="stPopover"] button{ min-height:2.05rem; }
.stDialog{ backdrop-filter:blur(6px); }
[role="dialog"]{ background:var(--s-solid, #fff) !important; border-radius:var(--p-radius-xl) !important; animation:mo-3d .32s var(--p-ease); }
@keyframes mo-3d{ from{ opacity:0; transform:translateY(16px) scale(.97); } to{ opacity:1; transform:none; } }
[role="dialog"] h2{ font-weight:700 !important; font-size:1.15rem !important; color:var(--s-text, #1D1D1F) !important; }
.bang-dem{ font-size:.76rem; color:var(--s-muted); margin:-2px 0 2px 2px; } .bang-dem b{ color:var(--s-text); }

/* ============ THANH BÊN ============ */
section[data-testid="stSidebar"]{ width:236px !important; min-width:236px !important; background:light-dark(rgba(251,251,253,.78), rgba(14,14,16,.78)) !important;
  backdrop-filter:var(--s-blur); -webkit-backdrop-filter:var(--s-blur); border-right:1px solid var(--s-border) !important; box-shadow:none !important; }
section[data-testid="stSidebar"] [data-testid="stSidebarContent"]{ padding:0 !important; }
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"]{ padding:0 .7rem 1rem .7rem !important; }
section[data-testid="stSidebar"] [data-testid="stSidebarHeader"]{ height:2.2rem; min-height:2.2rem; padding:.4rem .6rem 0 .6rem !important; margin:0 !important; }
section[data-testid="stSidebar"] *{ color:var(--s-text); }
.sidebar-brand{ font-size:.86rem; font-weight:700; padding:8px 10px; margin-bottom:6px; border-radius:var(--p-radius-md); background:var(--s-surface); border:1px solid var(--s-border); color:var(--s-text) !important; }
.sidebar-brand .phien-ban{ display:inline-block; margin-left:6px; font-size:.66rem; font-weight:700; color:var(--s-accent) !important; background:var(--s-accent-soft); border-radius:var(--p-radius-pill); padding:1px 8px; vertical-align:middle; }
.nguoi-dung{ font-size:.86rem; line-height:1.35; margin:4px 0 6px 0; } .nguoi-dung span{ color:var(--s-muted); font-size:.78rem; }
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p{ font-size:.66rem !important; letter-spacing:.08em; text-transform:uppercase; color:var(--s-muted) !important; font-weight:700 !important; }
section[data-testid="stSidebar"] [role="radiogroup"]{ gap:2px; }
section[data-testid="stSidebar"] [role="radiogroup"] > div, section[data-testid="stSidebar"] [role="radiogroup"] > div > label{ width:100% !important; }
section[data-testid="stSidebar"] .stRadio, section[data-testid="stSidebar"] .stRadio [role="radiogroup"], section[data-testid="stSidebar"] [data-testid="stRadio"],
section[data-testid="stSidebar"] [data-testid="stRadio"] > div{ width:100% !important; }
section[data-testid="stSidebar"] [role="radiogroup"] > label, section[data-testid="stSidebar"] label[data-testid="stRadioOption"]{ display:flex !important; width:100% !important;
  box-sizing:border-box; padding:6px 10px !important; border-radius:var(--p-radius-md) !important; margin:0 !important; transition:background var(--p-dur-fast); }
section[data-testid="stSidebar"] [role="radiogroup"] label > div:first-child, section[data-testid="stSidebar"] label[data-testid="stRadioOption"] > div > div:first-child:not([data-testid]){ display:none !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:hover{ background:var(--s-fill) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label p{ font-size:.84rem; font-weight:500 !important; color:var(--s-text-2) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked), section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"]{ background:var(--s-accent) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p, section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"] p{ color:#fff !important; font-weight:600 !important; }
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"], section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] *{ color:var(--s-muted) !important; }
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p{ font-size:.74rem; }
section[data-testid="stSidebar"] button[kind="primary"], section[data-testid="stSidebar"] button[kind="primary"] *{ color:#fff !important; }
section[data-testid="stSidebar"] button[kind="secondary"] *{ color:var(--s-accent) !important; }
section[data-testid="stSidebar"] .stButton>button{ min-height:2rem; padding:.2rem .6rem; }
section[data-testid="stSidebar"] hr{ margin:.5rem 0 !important; }

/* ============ THỜI KHOÁ BIỂU · THỜI GIAN BIỂU ============ */
.tkb-khung{ overflow-x:auto; border-radius:var(--p-radius-lg); background:var(--s-solid); border:1px solid var(--s-border); box-shadow:var(--s-shadow); margin:6px 0 14px 0; }
table.tkb{ width:100%; border-collapse:collapse; table-layout:fixed; font-size:.8rem; }
table.tkb th, table.tkb td{ border-bottom:1px solid var(--s-border-2); border-right:1px solid var(--s-border-2); padding:5px 6px; vertical-align:top; color:var(--s-text); }
table.tkb thead th{ background:var(--c-table-head); color:#fff; font-weight:700; font-size:.76rem; text-align:center; padding:8px 4px; position:sticky; top:0; }
table.tkb th.tkb-nhan, table.tkb thead th.tkb-goc{ width:78px; }
table.tkb th.tkb-nhan{ background:var(--s-surface-2); color:var(--s-text); font-weight:700; text-align:left; white-space:nowrap; }
table.tkb tr.tkb-buoi td{ background:var(--s-accent-soft); color:var(--s-accent); font-weight:800; font-size:.74rem; letter-spacing:.5px; padding:5px 10px; }
td.tkb-tiet{ background:light-dark(linear-gradient(180deg, rgba(0,113,227,.06), #fff), linear-gradient(180deg, rgba(10,132,255,.14), #1C1C1E)); box-shadow:inset 3px 0 0 var(--s-accent); }
.tkb-mon{ font-weight:700; color:var(--s-text); line-height:1.3; } .tkb-phu{ color:var(--s-text-2); font-size:.72rem; line-height:1.3; margin-top:2px; }
.tkb-gio{ color:var(--s-warning); font-size:.68rem; font-weight:600; margin-top:3px; } td.tkb-chi-gio{ color:var(--s-muted); font-size:.74rem; }
td.tkb-nghi{ background:var(--s-surface-2); color:var(--s-muted); font-size:.74rem; text-align:center; }
hr.tkb-ngan{ border:none; border-top:1px dashed var(--s-border); margin:6px 0; }
.tgb-mau table{ width:100%; border-collapse:separate; border-spacing:0; font-size:.84rem; background:var(--s-solid); border:1px solid var(--s-border); border-radius:var(--p-radius-md); overflow:hidden; box-shadow:var(--s-shadow); }
.tgb-mau th{ background:var(--c-table-head); color:#fff; font-weight:700; padding:7px 10px; text-align:center; }
.tgb-mau td{ padding:5px 10px; border-top:1px solid var(--s-border-2); text-align:center; color:var(--s-text-2); }
.tgb-mau td:first-child{ text-align:left; font-weight:600; color:var(--s-text); } .tgb-mau td span{ color:var(--s-muted); font-weight:400; font-size:.76rem; }
.tgb-mau tr.buoi td{ background:var(--s-accent-soft); color:var(--s-accent); font-weight:800; font-size:.76rem; letter-spacing:.4px; text-align:left; }
.tgb-mau tr.nghi td{ background:var(--s-surface-2); color:var(--s-muted); font-size:.78rem; padding:3px 10px; } .tgb-mau tr.nghi td:first-child{ color:var(--s-muted); font-weight:500; }
.tgb-mau tr.ra-choi td, .tgb-mau tr.ra-choi td:first-child{ background:var(--s-warning-soft); color:var(--s-warning); font-weight:600; }
.tgb-ngay{ overflow-x:auto; } .tgb-ngay td, .tgb-ngay th{ white-space:nowrap; }
.tgb-ngay th span{ display:block; font-weight:500; font-size:.68rem; opacity:.85; }
.tgb-ngay th.khac{ background:var(--s-warning); } .tgb-ngay td.khac{ background:var(--s-warning-soft); }
.tgb-ngay td b{ font-weight:400; color:var(--s-muted); margin:0 2px; } .tgb-ngay td.trong{ color:var(--s-muted); opacity:.5; }
.tgb-ngay tr.nghi td{ padding:1px 6px; font-size:.7rem; } .tgb-ngay tr.nghi i.rc{ color:var(--s-warning); font-weight:700; font-style:normal; }
.tgb-luu-y{ margin-top:8px; font-size:.8rem; color:var(--s-text-2); background:var(--s-surface-2); border-left:3px solid var(--s-accent); border-radius:var(--p-radius-sm); padding:6px 10px; }
.tgb-luu-y ul{ margin:2px 0 0 0; padding-left:1.1rem; }
.tom-tat-ch{ display:grid; grid-template-columns:repeat(3, 1fr); gap:6px; margin:2px 0 4px 0; }
.tom-tat-ch > div{ background:var(--s-surface-2); border:1px solid var(--s-border); border-radius:10px; padding:6px 8px; }
.tom-tat-ch span{ display:block; font-size:.68rem; color:var(--s-muted); } .tom-tat-ch b{ font-size:.84rem; color:var(--s-text); }
.logo-chu{ font-size:.76rem; color:var(--s-text-2); line-height:1.35; flex:1; } .logo-chu b{ color:var(--s-text); font-size:.82rem; }
.st-key-cc_logo{ background:var(--s-surface-2); border:1px solid var(--s-border) !important; border-radius:var(--p-radius-md) !important; padding:8px 10px !important; min-height:74px; overflow:visible !important; }
.logo-trong{ width:52px; height:52px; border-radius:50%; display:flex; align-items:center; justify-content:center; background:var(--s-accent); font-size:1.15rem; }
.constraint-row{ background:var(--s-surface); border:1px solid var(--s-border); border-radius:10px; padding:6px 10px; margin-bottom:4px; font-size:.82rem; }
.constraint-row b{ color:var(--s-text); } .constraint-locked{ background:var(--s-accent-soft); color:var(--s-text-2); }
.chip-ca{ display:inline-block; margin:2px 8px 8px 0; padding:6px 12px; border-radius:var(--p-radius-pill); background:var(--s-surface); border:1px solid var(--s-border); border-left:4px solid var(--s-accent); }
.tt-chip{ display:inline-block; font-size:.78rem; font-weight:600; padding:2px 10px; margin:2px 4px 2px 0; border-radius:var(--p-radius-pill); background:var(--s-surface); border:1px solid var(--s-border); color:var(--s-text-2); }
.tt-chip.ok{ background:var(--s-success-soft); border-color:transparent; color:var(--s-success); }
.tt-chip.chua{ background:var(--s-danger-soft); border-color:transparent; color:var(--s-danger); }

/* ============ SƠ ĐỒ CHỖ NGỒI ============ */
.seating-chart{ margin:10px 0 20px 0; }
.board-label{ text-align:center; background:var(--c-table-head); color:#fff !important; padding:10px; border-radius:var(--p-radius-md); margin-bottom:16px; font-weight:800; letter-spacing:1.5px; font-size:.85rem; }
.seat-row{ display:flex; gap:10px; margin-bottom:10px; justify-content:center; flex-wrap:wrap; }
.seat{ width:92px; min-height:44px; border-radius:var(--p-radius-md); display:flex; flex-direction:column; align-items:center; justify-content:center; text-align:center; padding:6px; }
.seat.filled{ background:var(--s-accent-soft); border:1.5px solid var(--s-accent); } .seat.empty{ background:var(--s-surface-2); border:1.5px dashed var(--s-border); }
.seat.tn{ width:150px; } .seat-sbd{ font-weight:800; color:var(--s-text) !important; font-size:1rem; } .seat-sub{ font-size:.72rem; color:var(--s-text-2) !important; line-height:1.25; }

/* ============ CHÂN TRANG ============ */
.app-footer{ text-align:center; color:var(--s-muted); font-size:.82rem; font-weight:600; margin-top:36px; padding:16px 0 8px 0; border-top:1px dashed var(--s-border); }

/* ============ Ô 3D CHỌN NGUỒN DANH SÁCH PHÒNG (ghép điểm) ============ */
.st-key-gd_nguon, .st-key-gd_nguon [data-testid="stButtonGroup"]{ width:100% !important; }
.st-key-gd_nguon [role="toolbar"]{ display:grid !important; grid-template-columns:repeat(auto-fill, minmax(210px, 1fr)); gap:14px !important; width:100% !important; max-width:none !important; padding:4px 2px 10px 2px; perspective:900px; }
.st-key-gd_nguon button{ height:auto !important; min-height:104px; width:100%; margin:0 !important; padding:12px 14px !important; border-radius:var(--p-radius-lg) !important; text-align:left; position:relative;
  background:light-dark(linear-gradient(160deg, #FFFFFF 0%, #F2F4F8 100%), linear-gradient(160deg, #2C2C2E 0%, #1C1C1E 100%)) !important; border:1px solid var(--s-border) !important;
  box-shadow:inset 0 1px 0 light-dark(rgba(255,255,255,.95), rgba(255,255,255,.08)), 0 5px 0 light-dark(#D9DCE3, #0E0E10), 0 14px 22px -12px light-dark(rgba(0,0,0,.28), rgba(0,0,0,.9)) !important;
  transition:transform .16s ease, box-shadow .16s ease, border-color .16s ease !important; }
.st-key-gd_nguon button:hover{ transform:translateY(-3px) rotateX(5deg); border-color:var(--s-accent) !important;
  box-shadow:inset 0 1px 0 light-dark(rgba(255,255,255,.95), rgba(255,255,255,.08)), 0 8px 0 light-dark(#CBD5E1, #0A0A0C), 0 20px 28px -14px light-dark(rgba(0,113,227,.45), rgba(10,132,255,.55)) !important; }
.st-key-gd_nguon button:active{ transform:translateY(3px); box-shadow:inset 0 1px 0 rgba(255,255,255,.4), 0 1px 0 light-dark(#D9DCE3, #0E0E10), 0 4px 8px -6px rgba(0,0,0,.4) !important; }
.st-key-gd_nguon button[aria-pressed="true"]{ border:2px solid var(--s-accent) !important;
  background:light-dark(linear-gradient(160deg, #EAF3FF 0%, #D6E8FF 100%), linear-gradient(160deg, #0B2A4A 0%, #0A1F36 100%)) !important;
  box-shadow:inset 0 1px 0 rgba(255,255,255,.6), 0 5px 0 light-dark(#9CC3F5, #05213D), 0 16px 26px -12px light-dark(rgba(0,113,227,.55), rgba(10,132,255,.6)) !important; }
.st-key-gd_nguon button[aria-pressed="true"]::after{ content:"✓"; position:absolute; top:10px; right:12px; width:22px; height:22px; border-radius:50%; background:var(--s-accent); color:#fff; font-size:.78rem; font-weight:800; display:flex; align-items:center; justify-content:center; }
.st-key-gd_nguon button > div, .st-key-gd_nguon button > div > span{ display:flex !important; flex-direction:column !important; align-items:flex-start !important; gap:6px; width:100%; }
.st-key-gd_nguon [data-testid="stIconEmoji"]{ font-size:1.55rem !important; line-height:1; filter:drop-shadow(0 3px 3px rgba(0,0,0,.18)); }
.st-key-gd_nguon button p{ white-space:normal !important; text-align:left; font-size:.74rem !important; line-height:1.4; color:var(--s-muted) !important; font-weight:500 !important; margin:0 !important; padding-right:20px; }
.st-key-gd_nguon button p strong{ display:block; font-size:.92rem; font-weight:700; color:var(--s-text) !important; letter-spacing:-.01em; margin-bottom:2px; }
.st-key-gd_nguon button[aria-pressed="true"] p strong{ color:var(--s-accent) !important; }
/* ============ DETAIL PANEL ============ */
.chi-tiet{ background:var(--c-card-bg); backdrop-filter:var(--s-blur); -webkit-backdrop-filter:var(--s-blur); border:1px solid var(--s-border);
  border-radius:var(--p-radius-xl); box-shadow:var(--s-shadow); padding:14px 16px; position:sticky; top:3rem; }
.chi-tiet .ct-dau{ border-bottom:1px solid var(--s-border); padding-bottom:8px; margin-bottom:8px; }
.chi-tiet .ct-ten{ font-size:1.05rem; font-weight:700; color:var(--s-text); letter-spacing:-.01em; }
.chi-tiet .ct-phu{ font-size:.78rem; color:var(--s-muted); margin-top:2px; }
.chi-tiet .ct-nhom{ font-size:.66rem; font-weight:700; letter-spacing:.08em; text-transform:uppercase; color:var(--s-muted); margin:10px 0 4px 0; }
.chi-tiet .ct-luoi{ display:grid; grid-template-columns:repeat(2, minmax(0, 1fr)); gap:6px; }
.chi-tiet .ct-o{ background:var(--s-surface-2); border:1px solid var(--s-border-2); border-radius:10px; padding:6px 9px; min-width:0; }
.chi-tiet .ct-o span{ display:block; font-size:.68rem; color:var(--s-muted); }
.chi-tiet .ct-o b{ display:block; font-size:.86rem; color:var(--s-text); overflow-wrap:anywhere; }

/* ============ ĐIỆN THOẠI ============ */
@media (max-width:640px){
  [data-testid="stMainBlockContainer"]{ padding:2.6rem .8rem 1.5rem .8rem; }
  .topbar{ padding:10px 12px; gap:8px; } .topbar h1{ font-size:1.08rem !important; } .topbar .tb-chips{ width:100%; }
  .o-so-lieu{ grid-template-columns:repeat(2, minmax(0, 1fr)); gap:8px; }
  .o-sl{ padding:8px 10px; grid-template-columns:28px 1fr; } .o-sl .bieu-tuong{ width:28px; height:28px; } .o-sl .so{ font-size:1.05rem; }
  .thanh-buoc .buoc{ min-width:0; flex:1 1 calc(50% - 8px); padding:6px 8px; } .thanh-buoc .buoc .mo-ta{ display:none; }
  [class*="st-key-the_"]{ padding:12px 12px 8px 12px !important; border-radius:var(--p-radius-lg) !important; }
  .section-sub{ margin-left:0; }
  .st-key-gd_nguon [role="toolbar"]{ grid-template-columns:1fr; gap:10px !important; }
  .st-key-gd_nguon button{ min-height:76px; }
  .stTabs [data-testid="stTab"]{ padding:4px 8px !important; } .stTabs [data-testid="stTab"] p{ font-size:.76rem; }
  .chi-tiet{ position:static; } .chi-tiet .ct-luoi{ grid-template-columns:1fr 1fr; }
}
</style>
"""


def nap_css():
    """Gọi 1 lần ở đầu mỗi lần chạy trang: nạp CSS + đặt lại bộ đếm khoá thẻ (khoá ổn định giữa các lần chạy)."""
    _DEM["the"] = _DEM["nhom"] = 0
    st.markdown(CSS, unsafe_allow_html=True)


def css_nhom_thanh_ben(ds_module: list[str], nhom_cua: dict[str, str]):
    """Tiêu đề nhóm (THỜI KHOÁ BIỂU · THI CỬ…) chèn trước mục đầu mỗi nhóm trong radio thanh bên."""
    quy, truoc = [], None
    for i, m in enumerate(ds_module, 1):
        n = nhom_cua.get(m, "")
        if n and n != truoc:
            quy.append(f'section[data-testid="stSidebar"] [role="radiogroup"] > :nth-child({i})::before{{'
                       f'content:"{n}"; display:block; padding:{12 if i > 1 else 4}px 10px 3px 10px; font-size:.62rem; '
                       'font-weight:700; letter-spacing:.08em; color:var(--s-muted); }')
        truoc = n
    st.markdown("<style>" + "".join(quy) + "</style>", unsafe_allow_html=True)


# ---------------------------------------------------------------------------------------------------------------
# COMPONENT
# ---------------------------------------------------------------------------------------------------------------
_DEM = {"the": 0, "nhom": 0}


def the_khung():
    """Thẻ kính (card) cho 1 mục nội dung."""
    _DEM["the"] += 1
    return st.container(border=True, key=f"the_{_DEM['the']}")


def nhom(tieu_de: str, mo_ta: str = "", ton: str = "xanh", muc: int = 1):
    """Ô gom 1 nhóm nội dung: tông 'xanh' (nhấn xanh) / 'dong' (nhấn cam) · muc 1–3."""
    _DEM["nhom"] += 1
    muc = max(1, min(int(muc), 3))
    c = st.container(border=True, key=f"nhom_{ton}{muc}_{_DEM['nhom']}")
    c.markdown(f"<div class='nhom-dau'><span class='nhom-chip {ton}{muc}'>{tieu_de}</span>"
               + (f"<span class='nhom-mo-ta'>{mo_ta}</span>" if mo_ta else "") + "</div>", unsafe_allow_html=True)
    return c


def tieu_de_muc(so: str, ten: str, mo_ta: str = ""):
    """Tiêu đề mục trong thẻ: huy hiệu số · tên · dòng mô tả (HTML được)."""
    st.markdown(f'<div class="section-title"><div class="section-badge">{so}</div><h3>{ten}</h3></div>'
                + (f'<div class="section-sub">{mo_ta}</div>' if mo_ta else ""), unsafe_allow_html=True)


def topbar(duong: str, tieu_de: str, mo_ta: str = "", chip: list | None = None):
    """Thanh đầu trang: đường dẫn nhóm › module · tiêu đề · mô tả · chip trạng thái (chuỗi hoặc (chữ, kiểu))."""
    o = []
    for c in chip or []:
        if not c:
            continue
        chu, kieu = (c, "") if isinstance(c, str) else c
        o.append(f'<span class="tb-chip {kieu}">{html.escape(str(chu))}</span>')
    st.markdown('<div class="topbar"><div class="tb-chinh">'
                + (f'<div class="tb-duong">{html.escape(duong)}</div>' if duong else "")
                + f'<h1>{html.escape(tieu_de)}</h1>' + (f'<p>{mo_ta}</p>' if mo_ta else "")
                + f'</div><div class="tb-chips">{"".join(o)}</div></div>', unsafe_allow_html=True)


def o_so_lieu(o_list: list[tuple]):
    """Hàng ô KPI. Mỗi ô: (màu, biểu tượng, số, nhãn, dòng phụ); màu: mint | coral | yellow | navy | sky | trang."""
    st.markdown('<div class="o-so-lieu">' + "".join(
        f'<div class="o-sl {mau}"><div class="bieu-tuong">{bt}</div><div class="so">{html.escape(str(so))}</div>'
        f'<div class="nhan">{html.escape(nhan)}</div>' + (f'<div class="phu">{html.escape(phu)}</div>' if phu else "")
        + "</div>" for mau, bt, so, nhan, phu in o_list) + "</div>", unsafe_allow_html=True)


_TT = {"trong": "🗂️", "loi": "✕", "ok": "✓", "cb": "!", "tin": "ℹ️"}


def trang_thai(loai: str, tieu_de: str, mo_ta: str = "", bieu_tuong: str | None = None):
    """Trạng thái thống nhất: 'trong' (Empty) · 'loi' (Error) · 'ok' (Success) · 'cb' (cảnh báo) · 'tin' (Info)."""
    st.markdown(f'<div class="trang-thai {loai}"><div class="tt-icon">{bieu_tuong or _TT.get(loai, "•")}</div><div>'
                f'<div class="tt-ten">{tieu_de}</div>' + (f'<div class="tt-mo-ta">{mo_ta}</div>' if mo_ta else "")
                + "</div></div>", unsafe_allow_html=True)


@contextmanager
def dang_xu_ly(chu: str = "Đang xử lý…"):
    """Trạng thái Loading cho việc tốn thời gian."""
    with st.spinner(chu, show_time=True):
        yield


def _khop(df: pd.DataFrame, tu: str) -> pd.Series:
    tu = tu.strip().lower()
    if not tu:
        return pd.Series(True, index=df.index)
    chu = df.astype(str).apply(lambda c: c.str.lower())
    m = pd.Series(False, index=df.index)
    for c in chu.columns:
        m |= chu[c].str.contains(re.escape(tu), na=False)
    return m


def panel_chi_tiet(tieu_de: str, phu: str = "", truong: list | None = None, nhom: dict | None = None):
    """Detail Panel: thẻ chi tiết 1 bản ghi — tiêu đề · dòng phụ · lưới nhãn/giá trị · các nhóm (tên nhóm -> [(nhãn, giá trị)])."""
    def luoi(ds):
        return '<div class="ct-luoi">' + "".join(
            f'<div class="ct-o"><span>{html.escape(str(n))}</span><b>{html.escape(str(v)) if v not in (None, "") else "—"}</b></div>'
            for n, v in ds) + "</div>"
    o = f'<div class="chi-tiet"><div class="ct-dau"><div class="ct-ten">{html.escape(tieu_de)}</div>' \
        + (f'<div class="ct-phu">{html.escape(phu)}</div>' if phu else "") + "</div>" + (luoi(truong) if truong else "")
    for ten, ds in (nhom or {}).items():
        if ds:
            o += f'<div class="ct-nhom">{html.escape(ten)}</div>' + luoi(ds)
    st.markdown(o + "</div>", unsafe_allow_html=True)


def bang_du_lieu(df: pd.DataFrame, key: str, loc: list[str] | None = None, tai: str | None = None,
                 cao: int = 460, trong: str = "Không có dòng nào.", chi_tiet=None, chon_nhieu: bool = False,
                 **kw) -> pd.DataFrame:
    """Bảng dữ liệu chuẩn: 🔎 tìm nhanh trên mọi cột · lọc theo các cột `loc` · đếm dòng · 📥 tải Excel (nếu `tai` là
    tên file). `chi_tiet(dòng)`: bấm 1 dòng -> Detail Panel bên phải. `chon_nhieu`: tick nhiều dòng -> tải phần đã
    chọn (xử lý hàng loạt). Trả về bảng đã lọc."""
    if df is None or df.empty:
        trang_thai("trong", trong)
        return df
    cot = st.columns([2] + [1] * len(loc or []) + ([0.8] if tai else []), vertical_alignment="bottom")
    tu = cot[0].text_input("Tìm", key=f"{key}_tim", placeholder="🔎 Tìm nhanh (tên, lớp, mã…)",
                           label_visibility="collapsed")
    x = df[_khop(df, tu)] if tu else df
    for j, c in enumerate(loc or [], 1):
        if c in df.columns:
            gt = sorted({str(v) for v in df[c].dropna()}, key=lambda v: (len(v), v))
            chon = cot[j].multiselect(c, gt, key=f"{key}_loc_{j}", placeholder=f"Lọc {c}",
                                      label_visibility="collapsed")
            if chon:
                x = x[x[c].astype(str).isin(chon)]
    if tai:
        b = io.BytesIO()
        x.to_excel(b, index=False)
        cot[-1].download_button("📥 Excel", b.getvalue(), tai, key=f"{key}_tai", width="stretch",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                on_click="ignore")
    st.markdown(f'<div class="bang-dem"><b>{len(x):,}</b> / {len(df):,} dòng</div>'.replace(",", "."),
                unsafe_allow_html=True)
    if x.empty:
        trang_thai("trong", "Không có dòng nào khớp bộ lọc.", "Xoá ô tìm / bỏ bớt bộ lọc.")
        return x
    chon = chi_tiet is not None or chon_nhieu
    if not chon:
        st.dataframe(x, hide_index=True, width="stretch", height=min(35 * (len(x) + 1) + 3, cao), **kw)
        return x
    noi = st.columns([1.9, 1]) if chi_tiet is not None else [st.container()]
    with noi[0]:
        ev = st.dataframe(x, hide_index=True, width="stretch", height=min(35 * (len(x) + 1) + 3, cao),
                          on_select="rerun", selection_mode="multi-row" if chon_nhieu else "single-row",
                          key=f"{key}_chon", **kw)
    hang = [r for r in (getattr(getattr(ev, "selection", None), "rows", None) or []) if r < len(x)]
    sel = x.iloc[hang]
    if chon_nhieu:
        if len(sel):
            b = io.BytesIO()
            sel.to_excel(b, index=False)
            st.download_button(f"📥 Tải {len(sel)} dòng đã chọn (Excel)", b.getvalue(),
                               (tai or "da_chon.xlsx").replace(".xlsx", "_da_chon.xlsx"), key=f"{key}_tai_chon",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore")
        else:
            st.caption("☑️ Tick ô đầu dòng để chọn nhiều dòng → tải riêng phần đã chọn.")
    if chi_tiet is not None:
        with noi[1]:
            if len(sel):
                chi_tiet(sel.iloc[-1])
            else:
                trang_thai("tin", "Chọn 1 dòng", "Bấm vào ô đầu dòng để xem <b>chi tiết</b> ở đây.", "👆")
    return x
