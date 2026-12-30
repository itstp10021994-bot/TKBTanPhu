"""
Ứng dụng Streamlit: xếp thời khoá biểu tự động 100% theo ràng buộc.
Giao diện dạng BẢNG NHẬP LIỆU (giống Excel) — không cần biết JSON.

Chạy local:  streamlit run app.py
Deploy:      đẩy lên GitHub rồi deploy trên https://share.streamlit.io
"""

import hashlib
import base64
import contextlib
import functools
import html
import io
import json
import random
import re
import threading
import time as time_mod
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import requests

import importlib
import os
import sys

# Streamlit Cloud cập nhật code mới nhưng có thể giữ module cũ trong bộ nhớ (app.py mới gọi hàm
# chưa có trong module cũ -> AttributeError). Nạp lại module nội bộ khi file nguồn đã đổi.
_MODULE_NOI_BO = ("storage", "phien_ban", "auth", "teams", "scheduler", "exports", "phan_cong", "chan_doan",
                  "exam_rooms", "exam_tn", "exam_lop", "exam_lich", "ghep_diem", "vnedu_ck")
for _ten in _MODULE_NOI_BO:
    _m = sys.modules.get(_ten)
    try:
        if _m is not None and getattr(_m, "_tp_mtime", None) != os.path.getmtime(_m.__file__):
            importlib.reload(_m)
    except Exception:  # noqa: BLE001 - không nạp lại được thì dùng bản đang có
        pass

from models import (
    TimetableInput, ScheduleConfig, Department, Teacher, SchoolClass,
    Room, Activity, Slot, GradeDayCapacity, TeacherPref,
)
from scheduler import solve_timetable, SchedulerError
from exports import (
    df_to_excel_bytes, timetable_to_pdf_bytes, substitution_to_pdf_bytes,
)
import auth
import phien_ban
import phan_cong as pcg
import chan_doan as cdg
from phan_cong import ten_mon_chuan  # noqa: F401
import exam_rooms as er
import exam_tn as tn
import exam_lop as el
import ghep_diem as gd
import vnedu_ck
import exam_lich as lk
import storage
import teams
from models import TimetableResult

try:   # Streamlit mới cho nút tải nhận hàm -> file chỉ được tạo khi bấm tải (trang chạy lại nhanh)
    import streamlit.elements.widgets.button as _st_nut
    _TAI_THEO_YEU_CAU = "Callable" in repr(getattr(_st_nut, "DownloadButtonDataType", ""))
except Exception:  # noqa: BLE001
    _TAI_THEO_YEU_CAU = False


class _hoan:
    """Giá trị hoãn tính (VD trang in) — chỉ tính khi file thật sự được tạo."""
    def __init__(self, f, *a, **k):
        self.f, self.a, self.k = f, a, k

    def giai(self):
        g = lambda x: x.giai() if isinstance(x, _hoan) else x   # noqa: E731 — giải lồng nhau
        return self.f(*[g(x) for x in self.a], **{k: g(v) for k, v in self.k.items()})


def _luoi(f, *a, **k):
    """Dữ liệu cho st.download_button: Streamlit mới -> hàm (tạo file khi bấm tải); cũ -> tạo ngay."""
    def chay():
        a2 = [x.giai() if isinstance(x, _hoan) else x for x in a]
        k2 = {kk: (v.giai() if isinstance(v, _hoan) else v) for kk, v in k.items()}
        return f(*a2, **k2)
    return chay if _TAI_THEO_YEU_CAU else chay()


def _so_do_xao(trang):
    """Trang cho sơ đồ chỗ ngồi: MỖI MÔN 1 sơ đồ riêng (phòng thi nhiều môn tách theo môn); bật 'Xáo trộn chỗ
    ngồi' thì xáo từng môn một cách khác nhau (học sinh cùng lớp không ngồi cạnh nhau)."""
    ss = st.session_state
    trang = _hoan(el.tach_so_do_theo_mon, trang)
    if not ss.get("exam_xao", True):
        return trang
    return _hoan(el.xao_tron_cho_ngoi, trang, int(ss.get("exam_hat", 1) or 1), int(ss.get("tn_so_cot", 4) or 4))


def _sd_cfg() -> dict:
    """Số dãy bàn (cột) và số hàng của sơ đồ chỗ ngồi (cấu hình chung mọi tab)."""
    ss = st.session_state
    return {"so_cot": int(ss.get("tn_so_cot", 4) or 4), "so_hang": int(ss.get("tn_so_hang", 0) or 0)}


def ngay_thi_theo_mon() -> dict:
    """{(khối, khoá môn): 'dd/mm/yyyy'} theo lịch kiểm tra (buổi đầu tiên của môn ở khối đó)."""
    lich = st.session_state.get("lich_kt")
    ra = {}
    if not isinstance(lich, pd.DataFrame) or lich.empty or not {"Ngày", "Môn", "Khối thi"} <= set(lich.columns):
        return ra
    for _, r in lich.iterrows():
        m = re.search(r"\d{1,2}/\d{1,2}/\d{4}", str(r["Ngày"]))
        if not m:
            continue
        ks = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                          .replace("THPT (10–12)", "THPT"))
        for k in ks:
            ra.setdefault((int(k), el._km(_chuoi_o(r["Môn"]))), m.group(0))
    return ra


def _gan_ngay(trang: list[dict], ngay_map: dict, khoi: list | None = None) -> list[dict]:
    """Thêm ngày thi từng môn vào trang in (ô ký tên giám thị ghi 'Ngày … tháng … năm …')."""
    for t in trang:
        ks = [t["khoi"]] if t.get("khoi") is not None else list(khoi or [])
        cu = t.get("ngay") or {}
        t["ngay"] = {m: cu.get(m) or next((ngay_map[(int(k), el._km(m))] for k in ks
                                          if (int(k), el._km(m)) in ngay_map), "") for m in t["mon"]}
    return trang


def ds_phong_truong() -> list[str]:
    """Tên các phòng trong danh sách phòng của trường (theo thứ tự file)."""
    d = st.session_state.get("ds_phong_truong")
    if not isinstance(d, pd.DataFrame) or d.empty or "Tên phòng" not in d.columns:
        return []
    return list(dict.fromkeys(str(x).strip() for x in d["Tên phòng"] if str(x).strip() and str(x).lower() != "nan"))


def chon_phong(nhan: str, key: str, mac_dinh: list | None = None, help: str | None = None, cho=None) -> list[str] | None:
    """Ô tick chọn phòng từ danh sách phòng của trường (thứ tự chọn = thứ tự ưu tiên).
    Chưa có danh sách phòng -> None (nơi gọi dùng ô gõ tay như cũ)."""
    ss = st.session_state
    ds = ds_phong_truong()
    if not ds:
        return None
    if key not in ss:
        ss[key] = [x for x in (mac_dinh or []) if x]
    tuy_chon = list(dict.fromkeys(ds + [x for x in ss[key] if x not in ds]))   # giữ phòng cũ không có trong DS
    return (cho or st).multiselect(nhan, tuy_chon, key=key, help=help or "Chọn theo thứ tự ưu tiên (chọn trước dùng "
                                   "trước). Danh sách lấy từ 🏫 Danh sách phòng của trường.")


def khung_ds_phong_truong(boc: bool = True):
    """Upload 1 lần danh sách phòng của trường -> các module tick chọn phòng thay vì gõ tay."""
    ss = st.session_state
    if not isinstance(ss.get("ds_phong_truong"), pd.DataFrame):
        ss.ds_phong_truong = pd.DataFrame(columns=el.COT_PHONG_TRUONG)
    n = len(ds_phong_truong())
    with (st.expander(f"🏫 Danh sách phòng của trường — {n} phòng (dùng để tick chọn phòng ở mọi tab)" if n
                      else "🏫 Danh sách phòng của trường — chưa có (upload để tick chọn phòng ở mọi tab)", expanded=not n)
          if boc else contextlib.nullcontext()):
        c1, c2 = st.columns([1, 2], vertical_alignment="bottom")
        c1.download_button("📄 Tải file mẫu", _luoi(df_to_excel_bytes, pd.DataFrame(
            {"Tên phòng": ["101", "102", "103", "201"], "Lớp đang học": ["10A1", "10A2", "6.1, 10A3", ""]}),
            "Danh_sach_phong"),
            "mau_danh_sach_phong_truong.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch", key="dl_mau_phong_truong", on_click="ignore")
        up = c2.file_uploader("Upload danh sách phòng (.xlsx / .xls / .csv) — cột Tên phòng, Lớp đang học",
                              type=["xlsx", "xls", "csv"], key="up_phong_truong")
        if up is not None and ss.get("_phong_truong_da") != f"{up.name}:{up.size}":
            try:
                ss.ds_phong_truong = _doc_file_bang(up, el.doc_ds_phong_truong)
                ss["_phong_truong_da"] = f"{up.name}:{up.size}"
                ss.pop("editor_phong_truong", None)
                st.rerun()
            except Exception as e:  # noqa: BLE001
                st.error(f"Không đọc được file phòng: {e}")
        st.caption("*Lớp đang học*: lớp đang dùng phòng đó (nhiều lớp cách nhau dấu phẩy, VD '6.1, 10A1'). Xếp môn lựa "
                   "chọn ưu tiên phòng của các lớp học môn đó; thi tại lớp tự lấy phòng của lớp.")
        ss.ds_phong_truong = bang_nhap(ss.ds_phong_truong.reindex(columns=el.COT_PHONG_TRUONG).fillna("").astype(str),
                                       num_rows="dynamic", width="stretch", key="editor_phong_truong", height=230)


_DEM_NHOM = [0]


def nhom(tieu_de: str, mo_ta: str = "", ton: str = "xanh", muc: int = 1):
    """Ô gom 1 nhóm nội dung của 1 module nhỏ. 2 tông màu sang trọng — 'xanh' (xanh than) và 'dong' (vàng đồng) —
    module cạnh nhau khác tông; trong 1 module các ô cùng tông, đậm nhạt theo muc (1 nhạt · 2 vừa · 3 đậm = kết quả)."""
    _DEM_NHOM[0] += 1
    muc = max(1, min(int(muc), 3))
    c = st.container(border=True, key=f"nhom_{ton}{muc}_{_DEM_NHOM[0]}")
    c.markdown(f"<div class='nhom-dau'><span class='nhom-chip {ton}{muc}'>{tieu_de}</span>"
               + (f"<span class='nhom-mo-ta'>{mo_ta}</span>" if mo_ta else "") + "</div>", unsafe_allow_html=True)
    return c


def khung_thiet_lap_chung():
    """1 ô duy nhất đầu module Xếp phòng thi: tiêu đề in · dữ liệu dùng chung · sơ đồ & trộn phòng (3 tab con)."""
    ss = st.session_state
    n_hs = len(ss.tl_hoc_sinh) if isinstance(ss.get("tl_hoc_sinh"), pd.DataFrame) else 0
    n_p = len(ds_phong_truong())
    c_, h_ = int(ss.get("tn_so_cot", 4) or 4), int(ss.get("tn_so_hang", 0) or 0)
    chip = lambda t, ok=True: f"<span class='tt-chip {'ok' if ok else 'chua'}'>{t}</span>"   # noqa: E731
    with nhom("⚙️ Thiết lập chung cho cả kỳ kiểm tra",
              chip(f"🖨️ {html.escape(str(ss.get('exam_ten_ky_thi') or 'Chưa có tên kỳ thi'))}", bool(ss.get("exam_ten_ky_thi")))
              + chip(f"👩‍🎓 {n_hs} học sinh" if n_hs else "👩‍🎓 Chưa có DSHS", bool(n_hs))
              + chip(f"🏫 {n_p} phòng của trường" if n_p else "🏫 Chưa có DS phòng", bool(n_p))
              + chip(f"🪑 Sơ đồ {c_} dãy" + (f" × {h_} hàng" if h_ else "")), ton="dong", muc=2):
        t1, t2, t3, t4 = st.tabs(["🖨️ Tiêu đề in", "📥 DSHS + nhóm môn", f"🏫 Phòng của trường ({n_p})",
                                  "🪑 Sơ đồ & trộn phòng"])
        with t1:
            khung_tieu_de_in(boc=False)
        with t2:
            khung_nhap_dshs_nhom_mon(boc=False)
        with t3:
            khung_ds_phong_truong(boc=False)
        with t4:
            khung_xao_tron(boc=False)


_CACH_CHIA = {"deu": "⚖️ Chia đều", "day": "🧱 Lấp đầy sức chứa", "tay": "✍️ Thủ công"}


def khung_cach_chia(khoa: str, cho=None, vien: bool = True) -> dict:
    """Ô chọn 📐 cách chia học sinh vào phòng cho 1 module nhỏ (VD Toán – Văn khối 9). -> {kieu, ds} cho el.CACH_CHIA."""
    o = cho or st
    with o.container(border=vien):
        d1, d2 = st.columns([5, 3], vertical_alignment="bottom")
        kieu = d1.radio("📐 Cách chia học sinh vào phòng", list(_CACH_CHIA), horizontal=True, key=f"{khoa}_chia",
                        format_func=lambda k: _CACH_CHIA[k],
                        help="Chia đều: các phòng sĩ số gần bằng nhau (VD 50 em, sức chứa 24 → 17 · 17 · 16). "
                             "Lấp đầy: các phòng đầu đủ sức chứa, phần dư chia đều các phòng còn lại (→ 24 · 13 · 13; "
                             "100 em → 24 · 24 · 24 · 14 · 14). Thủ công: tự nhập sĩ số tối đa từng phòng theo thứ tự "
                             "(VD 24, 24, 20 — hết danh sách thì lặp số cuối). Áp dụng khi bấm Xếp.")
        tay = d2.text_input("Sĩ số từng phòng (thủ công)", key=f"{khoa}_tay", placeholder="VD: 24, 24, 24, 20",
                            disabled=kieu != "tay", help="Các số cách nhau dấu phẩy; phòng 1 lấy số thứ 1…")
        ds = [int(x) for x in re.findall(r"\d+", str(tay or "")) if int(x) > 0]
        if kieu == "tay" and not ds:
            st.caption("⚠️ Chưa nhập sĩ số — sẽ chia đều.")
    return {"kieu": kieu, "ds": ds}


def _xep_voi_cach_chia(cach: dict, f, *a, **k):
    """Chạy hàm xếp phòng với cách chia của module (đặt tạm el.CACH_CHIA rồi trả lại chia đều)."""
    el.CACH_CHIA.update(cach)
    try:
        return f(*a, **k)
    finally:
        el.CACH_CHIA.update({"kieu": "deu", "ds": []})


def khung_xao_tron(boc: bool = True):
    """Tuỳ chọn chung mọi tab thi: trộn lớp giữa các phòng + xáo trộn chỗ ngồi trên sơ đồ."""
    ss = st.session_state
    with (st.container(border=True) if boc else contextlib.nullcontext()):
        c1, c2, c3, c4 = st.columns([3, 3, 2, 2], vertical_alignment="center")
        c1.toggle("🔀 Trộn lớp giữa các phòng", value=True, key="exam_tron_lop",
                  help="Toán – Văn chung khối, môn lựa chọn: mỗi phòng có học sinh nhiều lớp (lấy xen kẽ từng lớp); "
                       "trong phòng danh sách vẫn theo SBD. Áp dụng khi bấm Xếp.")
        c2.toggle("🎲 Xáo trộn chỗ ngồi trên sơ đồ", value=True, key="exam_xao",
                  help="Sơ đồ chỗ ngồi mọi tab: xếp ngẫu nhiên, học sinh cùng lớp không ngồi cạnh nhau (trái/phải/"
                       "trước/sau). Danh sách phòng vẫn theo SBD.")
        if c3.button("🎲 Xáo lại", width="stretch", key="exam_xao_lai", disabled=not ss.get("exam_xao", True)):
            ss["exam_hat"] = int(ss.get("exam_hat", 1) or 1) + 1
        c4.caption(f"Mã xáo: **{int(ss.get('exam_hat', 1) or 1)}**")
        e1, e2, e3 = st.columns([2, 2, 4], vertical_alignment="center")
        e1.number_input("🪑 Số dãy bàn (cột)", 1, 8, step=1, key="tn_so_cot",
                        help="Số dãy bàn mỗi phòng trên sơ đồ chỗ ngồi (mọi tab).")
        e2.number_input("Số hàng (0 = tự động)", 0, 15, step=1, key="tn_so_hang",
                        help="Số hàng bàn của phòng. VD 4 dãy × 6 hàng = 24 chỗ: phòng 20 em vẫn vẽ đủ 24 chỗ (4 chỗ "
                             "trống). 0 = vừa đủ số học sinh. Phòng đông hơn số chỗ thì tự thêm hàng.")
        _c, _h = int(ss.get("tn_so_cot", 4) or 4), int(ss.get("tn_so_hang", 0) or 0)
        e3.caption(f"Sơ đồ: **{_c} dãy" + (f" × {_h} hàng = {_c * _h} chỗ**" if _h else "**, số hàng theo sĩ số") +
                   " · mỗi MÔN 1 sơ đồ riêng (phòng gộp 2 môn cùng giờ: 1 sơ đồ chung).")


def excel_nhieu_sheet(bang: dict) -> bytes:
    """{tên sheet: DataFrame} -> file Excel."""
    b_ = io.BytesIO()
    with pd.ExcelWriter(b_, engine="openpyxl") as w_:
        for ten_s, df_ in bang.items():
            df_.to_excel(w_, sheet_name=ten_s, index=False)
    return b_.getvalue()

for _ten in _MODULE_NOI_BO:
    try:
        sys.modules[_ten]._tp_mtime = os.path.getmtime(sys.modules[_ten].__file__)
    except Exception:  # noqa: BLE001
        pass

st.set_page_config(page_title="Thời khoá biểu — THPT Tân Phú", layout="wide", page_icon="🗓️",
                   initial_sidebar_state="auto")

DAY_NAMES = {1: "Thứ 2", 2: "Thứ 3", 3: "Thứ 4", 4: "Thứ 5", 5: "Thứ 6", 6: "Thứ 7", 7: "CN"}

# =======================================================================
# GIAO DIỆN — phong cách "Virtual School": chủ đạo xanh da trời + navy, phụ san hô / vàng / bạc hà
# =======================================================================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
:root{
    --navy:#0B3A5B; --navy-2:#0E4F7A; --chinh:#0EA5E9; --chinh-d:#0284C7; --chinh-50:#E0F2FE; --mint:#06B6D4;
    --coral:#F97362; --coral-50:#FEF0EE; --yellow:#7DD3FC; --yellow-50:#F0F9FF; --sky:#38BDF8; --sky-50:#E0F2FE;
    --pink:#BAE6FD; --peach:#E0F2FE;
    --page:#F3F8FD; --card:#FFFFFF; --line:#DCE9F5; --line-2:#EEF5FB;
    --text:#0F2537; --text-2:#3E566B; --muted:#7B8FA3;
    --shadow:0 1px 2px rgba(11,58,91,.06), 0 8px 24px -12px rgba(11,58,91,.22);
    --shadow-h:0 2px 4px rgba(11,58,91,.08), 0 18px 36px -14px rgba(2,132,199,.35);
}
html, body, .stApp, .stApp button, .stApp input, .stApp textarea{ font-family:"Be Vietnam Pro","Segoe UI","Helvetica Neue",Arial,sans-serif; color:var(--text); }
.stApp{ background:
    radial-gradient(420px 320px at 100% 0%, rgba(251,211,192,.75), transparent 70%),
    radial-gradient(380px 300px at 0% 100%, rgba(247,168,184,.45), transparent 70%),
    radial-gradient(300px 240px at 85% 100%, rgba(43,155,240,.16), transparent 70%),
    var(--page); background-attachment:fixed; }
[data-testid="stMainBlockContainer"]{ padding-top:1.6rem; max-width:1360px; }
[data-testid="stHeader"]{ background:transparent; }
a{ color:var(--chinh-d) !important; }

/* ---------- Băng tiêu đề navy (như thanh "Virtual School") ---------- */
.app-hero{ position:relative; overflow:hidden; background:linear-gradient(120deg, var(--navy) 0%, var(--navy-2) 100%);
    border-radius:18px; padding:14px 24px 14px 24px; margin:0 0 14px 0; box-shadow:0 12px 26px -18px rgba(34,56,94,.6); }
.app-hero::before{ content:""; position:absolute; right:-40px; top:-60px; width:220px; height:220px; border-radius:50%;
    background:radial-gradient(circle, rgba(43,155,240,.5), transparent 65%); }
.app-hero::after{ content:""; position:absolute; right:140px; bottom:-70px; width:160px; height:160px; border-radius:50%;
    background:radial-gradient(circle, rgba(244,132,107,.45), transparent 65%); }
.app-hero h1{ color:#fff !important; font-size:1.3rem !important; font-weight:900 !important; margin:0 !important;
    padding:0 !important; position:relative; z-index:1; letter-spacing:.2px; }
.app-hero p{ color:#C9D6EE; margin:4px 0 0 0; font-size:.85rem; line-height:1.45; max-width:960px; position:relative; z-index:1; }
.app-hero b{ color:#fff; }
.hero-chips{ display:flex; gap:8px; flex-wrap:wrap; margin-top:8px; position:relative; z-index:1; }
.hero-chip{ background:rgba(255,255,255,.12); border:1px solid rgba(255,255,255,.22); color:#fff;
    font-size:.8rem; font-weight:700; padding:4px 12px; border-radius:999px; }
.hero-chip:nth-child(1){ background:var(--yellow); color:var(--navy); border-color:var(--yellow); }

/* ---------- Ô số liệu (như "Your Classes") ---------- */
.o-so-lieu{ display:grid; grid-template-columns:repeat(auto-fit, minmax(170px, 1fr)); gap:14px; margin:0 0 18px 0; }
.thanh-buoc{ display:flex; align-items:center; gap:0; margin:4px 0 14px 0; flex-wrap:wrap; }
.thanh-buoc .buoc{ display:flex; align-items:center; gap:10px; padding:10px 14px; border-radius:16px; background:var(--card);
  box-shadow:var(--shadow); min-width:170px; flex:1 1 170px; }
.thanh-buoc .buoc .so{ width:34px; height:34px; border-radius:50%; display:flex; align-items:center; justify-content:center;
  font-weight:900; flex:0 0 34px; background:var(--line); color:var(--text-2); }
.thanh-buoc .buoc.xong .so{ background:var(--chinh); color:#fff; }
.thanh-buoc .buoc .ten{ font-weight:800; font-size:.95rem; color:var(--text); }
.thanh-buoc .buoc .mo-ta{ font-size:.78rem; color:var(--muted); line-height:1.25; }
.thanh-buoc .buoc.xong{ border:1.5px solid var(--chinh-50); }
.thanh-buoc .noi{ width:14px; height:3px; background:var(--line); flex:0 0 14px; }
@media (max-width: 900px){ .thanh-buoc .noi{ display:none; } .thanh-buoc{ gap:8px; } }
.chip-ca{ display:inline-block; margin:2px 8px 8px 0; padding:8px 14px; border-radius:999px; background:var(--card); box-shadow:var(--shadow); border-left:5px solid #2B9BF0; }
.o-sl{ border-radius:20px; padding:16px 18px; background:var(--card); box-shadow:var(--shadow); position:relative; overflow:hidden; }
.o-sl .bieu-tuong{ width:42px; height:42px; border-radius:50%; display:flex; align-items:center; justify-content:center;
    font-size:1.25rem; margin-bottom:10px; background:rgba(255,255,255,.85); }
.o-sl .so{ font-size:1.9rem; font-weight:900; line-height:1.05; }
.o-sl .nhan{ font-size:.85rem; font-weight:700; margin-top:2px; opacity:.85; }
.o-sl .phu{ font-size:.75rem; margin-top:4px; opacity:.75; }
.o-sl.mint{ background:var(--mint); color:#fff; } .o-sl.coral{ background:var(--coral); color:#fff; }
.o-sl.navy{ background:var(--navy); color:#fff; } .o-sl.yellow{ background:var(--yellow); color:var(--navy); }
.o-sl.sky{ background:var(--chinh); color:#fff; } .o-sl.trang{ background:#fff; color:var(--text); }
.o-sl::after{ content:""; position:absolute; right:-24px; bottom:-24px; width:90px; height:90px; border-radius:50%;
    background:rgba(255,255,255,.16); }

/* ---------- Thẻ nội dung ---------- */
[class*="st-key-the_"]{ background:var(--card) !important; border:none !important; border-radius:22px !important;
    box-shadow:var(--shadow); padding:20px 22px 14px 22px !important; transition:box-shadow .15s ease; }
[class*="st-key-the_"]:hover{ box-shadow:var(--shadow-h); }
.section-title{ display:flex; align-items:center; gap:10px; margin:2px 0 2px 0; }
.section-badge{ background:var(--chinh); color:#fff; font-size:.8rem; font-weight:900; min-width:30px; height:30px;
    padding:0 6px; border-radius:50%; display:flex; align-items:center; justify-content:center; flex-shrink:0;
    box-shadow:0 4px 10px -3px rgba(43,155,240,.55); }
.section-title h3{ margin:0 !important; padding:0 !important; color:var(--navy); font-size:1.08rem !important; font-weight:900 !important; }
.section-sub{ color:var(--muted); font-size:.87rem; margin:4px 0 12px 40px; line-height:1.55; }
.result-title{ font-size:1.25rem; font-weight:900; color:var(--navy); margin:4px 0 10px 0; }
.login-title{ font-size:1.25rem; font-weight:900; color:var(--navy); margin:6px 0 10px 0; text-align:center; }

/* ---------- Nút: chính = bạc hà, phụ = trắng viền ---------- */
.stButton>button, .stDownloadButton>button, .stFormSubmitButton>button{
    border-radius:12px !important; font-weight:800 !important; border:1.5px solid var(--line) !important;
    background:#fff !important; color:var(--navy) !important; box-shadow:0 2px 6px -3px rgba(34,56,94,.2) !important;
    transition:transform .12s ease, box-shadow .12s ease, background .12s ease !important; }
.stButton>button:hover, .stDownloadButton>button:hover, .stFormSubmitButton>button:hover{
    transform:translateY(-1px); border-color:var(--chinh) !important; color:var(--chinh-d) !important;
    box-shadow:0 8px 16px -8px rgba(43,155,240,.5) !important; }
.stButton>button p, .stDownloadButton>button p, .stFormSubmitButton>button p{ color:inherit !important; font-weight:800 !important; }
.stButton>button[kind="primary"], .stDownloadButton>button[kind="primary"], .stFormSubmitButton>button[kind="primaryFormSubmit"]{
    background:linear-gradient(135deg, var(--chinh), var(--chinh-d)) !important; color:#fff !important; border:none !important;
    box-shadow:0 10px 20px -10px rgba(26,127,214,.8) !important; }
.stButton>button[kind="primary"]:hover, .stDownloadButton>button[kind="primary"]:hover,
.stFormSubmitButton>button[kind="primaryFormSubmit"]:hover{ color:#fff !important; filter:brightness(1.05); }
.stButton>button:disabled{ opacity:.5; }

/* ---------- Ô nhập ---------- */
[data-baseweb="input"], [data-baseweb="select"]>div, [data-baseweb="textarea"]{ border-radius:12px !important; }

/* ---------- Tab dạng viên thuốc ---------- */
.stTabs [data-baseweb="tab-list"], .stTabs [role="tablist"]{ gap:8px; border-bottom:none; background:#fff; padding:6px;
    border-radius:16px; box-shadow:var(--shadow); width:fit-content; max-width:100%; flex-wrap:wrap; }
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"]{ display:none; }
.stTabs [data-testid="stTab"]{ background:transparent; border-radius:12px; padding:8px 16px !important; font-weight:800; color:var(--text-2); }
.stTabs [data-testid="stTab"]:hover{ background:var(--chinh-50); color:var(--chinh-d); }
.stTabs [data-testid="stTab"][aria-selected="true"]{ background:var(--navy); color:#fff; }
.stTabs [data-testid="stTab"][aria-selected="true"] p{ color:#fff !important; }
.stTabs [data-testid="stTab"] p{ font-size:.92rem; font-weight:inherit; }

/* ---------- Thẻ số liệu Streamlit ---------- */
[data-testid="stMetric"]{ background:#fff; border:none; border-radius:18px; padding:14px 18px; box-shadow:var(--shadow); }
[data-testid="stMetricLabel"] p{ color:var(--muted) !important; font-weight:800; font-size:.82rem; }
[data-testid="stMetricValue"]{ color:var(--navy); font-weight:900; }

/* ---------- Bảng, thông báo ---------- */
[data-testid="stDataFrame"], [data-testid="stDataEditor"]{ border-radius:14px; overflow:hidden; }
[data-testid="stExpander"] details{ border-radius:16px !important; border-color:var(--line) !important; background:#fff; }
[data-testid="stExpander"] summary p{ font-weight:800; color:var(--navy); }
[data-testid="stAlert"]{ border-radius:14px; }
[data-testid="stForm"]{ background:#fff; border-radius:18px !important; border-color:var(--line) !important; }

/* ---------- Ràng buộc luôn bật ---------- */
.constraint-row{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:10px 14px; margin-bottom:8px; }
.constraint-row b{ color:var(--navy); }
.constraint-locked{ background:var(--chinh-50); border-color:#C6E2FB; color:var(--text-2); }

/* ---------- Sơ đồ chỗ ngồi ---------- */
.seating-chart{ margin:10px 0 20px 0; }
.board-label{ text-align:center; background:var(--navy); color:#fff !important;
    padding:10px; border-radius:12px; margin-bottom:16px; font-weight:900; letter-spacing:1.5px; font-size:.85rem; }
.seat-row{ display:flex; gap:10px; margin-bottom:10px; justify-content:center; flex-wrap:wrap; }
.seat{ width:104px; min-height:54px; border-radius:12px; display:flex; flex-direction:column; align-items:center;
    justify-content:center; text-align:center; padding:6px; }
.seat.filled{ background:var(--chinh-50); border:1.5px solid var(--chinh); }
.seat.empty{ background:var(--line-2); border:1.5px dashed var(--line); }
.seat-sbd{ font-weight:900; color:var(--navy) !important; font-size:1.02rem; letter-spacing:.3px; }
.seat-sub{ font-size:.72rem; color:var(--text-2) !important; line-height:1.25; }
.seat.tn{ width:150px; }

/* ---------- Thanh bên: trắng, mục chọn = viên bạc hà ---------- */
section[data-testid="stSidebar"]{ background:#fff; border-right:none; box-shadow:4px 0 24px -16px rgba(34,56,94,.35); }
section[data-testid="stSidebar"] *{ color:var(--text); }
.sidebar-brand .phien-ban{ display:inline-block; margin-left:8px; font-size:.68rem; font-weight:800; color:var(--chinh);
    background:var(--chinh-50); border-radius:999px; padding:1px 8px; vertical-align:middle; }
.nguoi-dung{ font-size:.88rem; line-height:1.35; margin:4px 0 6px 0; }
.nguoi-dung span{ color:var(--muted); font-size:.8rem; }
.sidebar-brand{ font-size:1.05rem; font-weight:900; color:var(--navy) !important; line-height:1.35;
    padding:12px 14px; margin-bottom:10px; border-radius:16px; background:linear-gradient(135deg, var(--yellow-50), var(--chinh-50)); }
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p{ font-size:.74rem !important; letter-spacing:.8px;
    text-transform:uppercase; color:var(--muted) !important; font-weight:800; }
section[data-testid="stSidebar"] [role="radiogroup"]{ gap:4px; }
section[data-testid="stSidebar"] [role="radiogroup"] label{ padding:10px 14px !important; border-radius:14px !important;
    margin:0 !important; width:100%; transition:background .15s ease; }
section[data-testid="stSidebar"] [role="radiogroup"] label > div:first-child{ display:none; }
section[data-testid="stSidebar"] [role="radiogroup"] label:hover{ background:var(--chinh-50) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label p{ font-weight:700; color:var(--text-2) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked),
section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"]{
    background:linear-gradient(135deg, var(--chinh), var(--chinh-d)) !important; box-shadow:0 8px 16px -10px rgba(26,127,214,.85); }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p,
section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"] p{ font-weight:900; color:#fff !important; }
section[data-testid="stSidebar"] label[data-testid="stRadioOption"] > div > div:first-child:not([data-testid]){ display:none !important; }
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"], section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] *{
    color:var(--muted) !important; }
section[data-testid="stSidebar"] button[kind="primary"], section[data-testid="stSidebar"] button[kind="primary"] *{ color:#fff !important; }
section[data-testid="stSidebar"] button[kind="secondary"] *{ color:var(--navy) !important; }
section[data-testid="stSidebar"] .stElementContainer:has(.stRadio), section[data-testid="stSidebar"] .stRadio,
section[data-testid="stSidebar"] .stRadio [role="radiogroup"]{ width:100% !important; }
section[data-testid="stSidebar"] .stRadio > div{ align-items:stretch !important; }
section[data-testid="stSidebar"] .stRadio > div > div:has(label){ width:100% !important; align-items:stretch !important; }
section[data-testid="stSidebar"] [role="radiogroup"] > label, section[data-testid="stSidebar"] label[data-testid="stRadioOption"]{
    display:flex !important; width:100% !important; box-sizing:border-box; }
section[data-testid="stSidebar"] [data-testid="stRadio"], section[data-testid="stSidebar"] [data-testid="stRadio"] > div{ width:100%; }
section[data-testid="stSidebar"] hr{ border-color:var(--line) !important; }

/* ---------- Chân trang ---------- */
.app-footer{ text-align:center; color:var(--muted); font-size:.85rem; font-weight:700; margin-top:36px;
    padding:16px 0 8px 0; border-top:1px dashed var(--line); }

/* ---------- Bảng thời khoá biểu ---------- */
.tkb-khung{ overflow-x:auto; border:none; border-radius:18px; background:#fff; box-shadow:var(--shadow); margin:6px 0 14px 0; }
table.tkb{ width:100%; border-collapse:collapse; table-layout:fixed; font-size:.85rem; }
table.tkb th, table.tkb td{ border-bottom:1px solid var(--line-2); border-right:1px solid var(--line-2); padding:8px 8px; vertical-align:top; }
table.tkb thead th{ background:var(--navy); color:#fff; font-weight:800; font-size:.82rem; text-align:center; padding:12px 6px; position:sticky; top:0; }
table.tkb thead th.tkb-goc{ width:92px; }
table.tkb th.tkb-nhan{ background:#FAFBFD; color:var(--navy); font-weight:800; text-align:left; width:92px; white-space:nowrap; }
table.tkb tr.tkb-buoi td{ background:var(--yellow-50); color:var(--navy); font-weight:900; font-size:.76rem; letter-spacing:.6px; padding:6px 10px; }
td.tkb-tiet{ background:linear-gradient(180deg, var(--chinh-50), #fff); box-shadow:inset 3px 0 0 var(--chinh); }
.tkb-mon{ font-weight:800; color:var(--navy); line-height:1.3; }
.tkb-phu{ color:var(--text-2); font-size:.76rem; line-height:1.3; margin-top:2px; }
.tkb-gio{ color:var(--coral); font-size:.72rem; font-weight:700; margin-top:3px; }
td.tkb-chi-gio{ color:var(--muted); font-size:.74rem; }
td.tkb-nghi{ background:repeating-linear-gradient(135deg,#FAFBFD,#FAFBFD 6px,#F1F4F8 6px,#F1F4F8 12px); color:var(--muted); font-size:.74rem; text-align:center; }
hr.tkb-ngan{ border:none; border-top:1px dashed var(--line); margin:6px 0; }

/* =================== GIAO DIỆN 2.5: xanh da trời · gọn · 3D =================== */
.stApp{ background:
    radial-gradient(900px 420px at 100% -10%, rgba(56,189,248,.18), transparent 60%),
    radial-gradient(700px 380px at -10% 110%, rgba(14,165,233,.10), transparent 60%),
    linear-gradient(180deg, #F5FAFF 0%, var(--page) 100%); background-attachment:fixed; }
.stApp h1, .stApp h2, .stApp h3, .stApp h4{ letter-spacing:-.2px; }
/* thanh trên cùng: thấp, trong suốt, ẩn nút Deploy */
[data-testid="stHeader"]{ height:2.4rem; background:transparent; }
[data-testid="stToolbarActions"], [data-testid="stDecoration"]{ display:none !important; }
[data-testid="stMainBlockContainer"]{ padding-top:2.6rem; padding-left:2rem; padding-right:2rem; max-width:1440px; }

/* băng tiêu đề: 1 dòng gọn */
.app-hero{ background:linear-gradient(115deg, #0369A1 0%, #0284C7 45%, #38BDF8 100%); border-radius:16px;
    padding:12px 20px; margin:0 0 12px 0; display:flex; align-items:center; gap:14px; flex-wrap:wrap;
    box-shadow:0 14px 30px -18px rgba(2,132,199,.75), inset 0 1px 0 rgba(255,255,255,.25); }
.app-hero::before{ right:-60px; top:-90px; background:radial-gradient(circle, rgba(255,255,255,.28), transparent 65%); }
.app-hero::after{ right:220px; bottom:-90px; background:radial-gradient(circle, rgba(125,211,252,.45), transparent 65%); }
.app-hero h1{ font-size:1.12rem !important; font-weight:800 !important; }
.app-hero p{ color:#E0F2FE; font-size:.8rem; margin:0; flex:1 1 320px; }
.hero-chips{ margin-top:0; }
.hero-chip{ background:rgba(255,255,255,.16); font-size:.74rem; font-weight:600; padding:3px 10px; backdrop-filter:blur(4px); }
.hero-chip:nth-child(1){ background:#fff; color:var(--chinh-d); border-color:#fff; }

/* ô số liệu: gọn, ngang, cùng tông xanh, nổi 3D khi rê chuột */
.o-so-lieu{ grid-template-columns:repeat(auto-fit, minmax(190px, 1fr)); gap:12px; margin:0 0 14px 0; perspective:900px; }
.o-sl{ border-radius:16px; padding:12px 14px; display:grid; grid-template-columns:40px 1fr; column-gap:12px; align-items:center;
    background:var(--card) !important; color:var(--text) !important; border:1px solid var(--line);
    box-shadow:var(--shadow); transition:transform .25s ease, box-shadow .25s ease; transform-style:preserve-3d; }
.o-sl:hover{ transform:translateY(-3px) rotateX(4deg); box-shadow:var(--shadow-h); }
.o-sl .bieu-tuong{ grid-row:1 / span 3; width:40px; height:40px; margin:0; font-size:1.1rem; border-radius:12px;
    background:linear-gradient(135deg, var(--chinh-50), #fff); box-shadow:inset 0 0 0 1px var(--line); }
.o-sl .so{ font-size:1.05rem; font-weight:800; color:var(--navy); }
.o-sl .bieu-tuong{ color:#fff; font-weight:800; }
.o-sl .nhan{ font-size:.78rem; font-weight:600; color:var(--text-2); opacity:1; margin:0; }
.o-sl .phu{ font-size:.7rem; color:var(--muted); opacity:1; margin:0; }
.o-sl::after{ display:none; }
.o-sl.sky .bieu-tuong, .o-sl.navy .bieu-tuong{ background:linear-gradient(135deg, #38BDF8, #0284C7); }
.o-sl.mint .bieu-tuong{ background:linear-gradient(135deg, #67E8F9, #06B6D4); }
.o-sl.coral .bieu-tuong{ background:linear-gradient(135deg, #BAE6FD, #7DD3FC); }
.o-sl.yellow .bieu-tuong{ background:linear-gradient(135deg, #E0F2FE, #BAE6FD); }

/* ô nhóm (gom 1 module nhỏ): 2 tông — xanh than (xanh) · vàng đồng (dong); 1 nhạt · 2 vừa · 3 đậm */
[class*="st-key-nhom_"]{ border-radius:14px !important; padding:12px 16px 8px 16px !important;
    border:1px solid #E5E7EB !important; border-left-width:5px !important; margin-bottom:6px;
    box-shadow:0 1px 2px rgba(15,23,42,.04); }
[class*="st-key-nhom_xanh1"]{ background:#F7F9FC !important; border-left-color:#8FA3BF !important; }
[class*="st-key-nhom_xanh2"]{ background:#EEF2F8 !important; border-left-color:#4E6A8F !important; }
[class*="st-key-nhom_xanh3"]{ background:#E4EAF3 !important; border-left-color:#1E3A5F !important; border-color:#C9D4E3 !important; }
[class*="st-key-nhom_dong1"]{ background:#FBF9F4 !important; border-left-color:#CDB98A !important; }
[class*="st-key-nhom_dong2"]{ background:#F6F1E6 !important; border-left-color:#A8874A !important; }
[class*="st-key-nhom_dong3"]{ background:#EFE7D6 !important; border-left-color:#7A5C24 !important; border-color:#E0D3B8 !important; }
.nhom-dau{ display:flex; flex-wrap:wrap; align-items:center; gap:8px 10px; margin:0 0 6px 0; }
.nhom-chip{ font-weight:700; font-size:.92rem; padding:3px 12px; border-radius:8px; letter-spacing:.2px; }
.nhom-chip.xanh1{ background:#E3E9F2; color:#1E3A5F; } .nhom-chip.xanh2{ background:#4E6A8F; color:#fff; }
.nhom-chip.xanh3{ background:#1E3A5F; color:#fff; }
.nhom-chip.dong1{ background:#F1E9D6; color:#6B4F1D; } .nhom-chip.dong2{ background:#A8874A; color:#fff; }
.nhom-chip.dong3{ background:#7A5C24; color:#fff; }
.nhom-mo-ta{ color:#475569; font-size:.84rem; }
.tt-chip{ display:inline-block; font-size:.78rem; font-weight:600; padding:2px 10px; margin:2px 4px 2px 0;
    border-radius:999px; background:#fff; border:1px solid #CBD5E1; color:#334155; }
.tt-chip.ok{ border-color:#D9C9A3; background:#FFFDF8; color:#5B4520; }
.tt-chip.chua{ border-color:#FCA5A5; background:#FEF2F2; color:#991B1B; }

/* thẻ nội dung: kính mờ + nổi 3D nhẹ */
[class*="st-key-the_"]{ border-radius:18px !important; border:1px solid rgba(220,233,245,.9) !important;
    background:rgba(255,255,255,.92) !important; backdrop-filter:blur(6px); padding:18px 20px 12px 20px !important;
    transition:box-shadow .2s ease, transform .2s ease; }
[class*="st-key-the_"]:hover{ transform:translateY(-1px); }
.section-badge{ border-radius:10px; min-width:28px; height:28px; font-weight:800;
    background:linear-gradient(135deg, var(--chinh), var(--chinh-d)); }
.section-title h3{ font-weight:800 !important; font-size:1.02rem !important; }
.section-sub{ font-size:.83rem; margin:2px 0 10px 38px; }

/* thanh tab ngang: nhỏ, dính trên cùng khi cuộn, kính mờ */
.stTabs [data-baseweb="tab-list"], .stTabs [role="tablist"]{ gap:4px; padding:4px; border-radius:12px;
    background:rgba(255,255,255,.85); backdrop-filter:blur(10px); border:1px solid var(--line);
 }
.stTabs [data-testid="stTab"]{ padding:5px 12px !important; border-radius:9px; font-weight:600; min-height:0; height:auto; }
.stTabs [data-testid="stTab"] p{ font-size:.84rem; }
.stTabs [data-testid="stTab"][aria-selected="true"]{ background:linear-gradient(135deg, var(--chinh), var(--chinh-d));
    box-shadow:0 6px 14px -8px rgba(2,132,199,.9); }

/* nút */
.stButton>button, .stDownloadButton>button, .stFormSubmitButton>button{ border-radius:10px !important; font-weight:600 !important;
    min-height:2.3rem; }
.stButton>button p, .stDownloadButton>button p, .stFormSubmitButton>button p{ font-weight:600 !important; }

/* thanh bên dọc: hẹp, gọn */
section[data-testid="stSidebar"]{ width:236px !important; min-width:236px !important;
    background:linear-gradient(180deg, #FFFFFF 0%, #F5FAFF 100%); }
section[data-testid="stSidebar"] [data-testid="stSidebarContent"]{ padding:0 !important; }
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"]{ padding:0 .7rem 1rem .7rem !important; }
section[data-testid="stSidebar"] [data-testid="stSidebarHeader"]{ height:2.2rem; min-height:2.2rem; padding:.4rem .6rem 0 .6rem !important; margin:0 !important; }
[data-testid="stAppDeployButton"], .stAppDeployButton{ display:none !important; }
.sidebar-brand{ font-size:.92rem; font-weight:800; padding:10px 12px; margin-bottom:6px; border-radius:12px;
    background:linear-gradient(135deg, #0284C7, #38BDF8); color:#fff !important; box-shadow:0 10px 20px -14px rgba(2,132,199,.9); }
.sidebar-brand *{ color:#fff !important; }
.sidebar-brand .phien-ban{ background:rgba(255,255,255,.22); color:#fff !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label{ padding:7px 10px !important; border-radius:10px !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label p{ font-size:.85rem; font-weight:600; }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p,
section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"] p{ font-weight:700; }
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p{ font-size:.74rem; line-height:1.35; }
section[data-testid="stSidebar"] hr{ margin:.5rem 0 !important; }
section[data-testid="stSidebar"] .stButton>button{ min-height:2rem; padding:.2rem .6rem; }

/* bảng TKB, chỉ số */
table.tkb thead th{ background:linear-gradient(180deg, #0369A1, #0284C7); }
table.tkb tr.tkb-buoi td{ background:var(--chinh-50); color:var(--chinh-d); }
[data-testid="stMetric"]{ border:1px solid var(--line); border-radius:14px; padding:10px 14px; }
[data-testid="stMetricValue"]{ font-weight:800; font-size:1.6rem !important; }
[data-testid="stExpander"] details{ border-radius:12px !important; }
[data-testid="stExpander"] summary p{ font-weight:700; }

/* ===== cửa sổ phân hệ: nổi 3D, nền phía sau làm mờ ===== */
.stDialog{ backdrop-filter:blur(6px); }
[role="dialog"]{ background:#fff !important; border-radius:20px !important; border:1px solid rgba(255,255,255,.7);
    box-shadow:0 40px 80px -30px rgba(11,58,91,.55), 0 0 0 1px rgba(14,165,233,.08) !important;
    animation:mo-3d .38s cubic-bezier(.2,.9,.25,1.15); transform-origin:50% 0%; }
@keyframes mo-3d{ from{ opacity:0; transform:perspective(1100px) rotateX(-14deg) translateY(24px) scale(.96); }
                  to{ opacity:1; transform:perspective(1100px) rotateX(0) translateY(0) scale(1); } }
[role="dialog"] h2{ font-weight:800 !important; color:var(--navy) !important; }

/* thẻ mở phân hệ (nút lớn) */
/* nút công cụ (hàng nút cạnh tiêu đề, nút mở cửa sổ): cùng 1 kiểu, cùng cỡ, nổi 3D */
[class*="st-key-cc_"] button, [class*="st-key-mo_"] button{
    background:linear-gradient(180deg, #FFFFFF 0%, #EFF8FF 100%) !important; border:1px solid #BAE6FD !important;
    color:var(--chinh-d) !important; min-height:2.1rem !important; height:2.1rem; padding:.15rem .5rem !important;
    box-shadow:0 2px 0 #D6ECFB, 0 8px 14px -10px rgba(2,132,199,.55) !important; white-space:nowrap; }
[class*="st-key-cc_"] button p, [class*="st-key-mo_"] button p{ color:var(--chinh-d) !important; font-weight:600 !important;
    font-size:.82rem !important; overflow:hidden; text-overflow:ellipsis; }
[class*="st-key-cc_"] button:hover, [class*="st-key-mo_"] button:hover{ transform:translateY(-2px);
    box-shadow:0 4px 0 #BAE6FD, 0 12px 18px -10px rgba(2,132,199,.6) !important; }
[class*="st-key-cc_"] [data-testid="stHorizontalBlock"]{ gap:.45rem; }
[class*="st-key-cc_"] button[kind="primary"]{ background:linear-gradient(135deg, var(--chinh), var(--chinh-d)) !important;
    border:none !important; box-shadow:0 2px 0 #0369A1, 0 10px 18px -10px rgba(2,132,199,.9) !important; }
[class*="st-key-cc_"] button[kind="primary"] p{ color:#fff !important; }
/* 2 cột thẻ: đầu và đuôi bằng nhau (thẻ cuối mỗi cột giãn tới đáy hàng) */
[data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] > [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"] > [class*="st-key-the_"]){
    align-items:stretch !important; }
[data-testid="stColumn"]:has(> [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"] > [class*="st-key-the_"]){
    display:flex; flex-direction:column; }
[data-testid="stColumn"] > [data-testid="stVerticalBlock"]:has(> [data-testid="stLayoutWrapper"] > [class*="st-key-the_"]){
    flex:1 1 auto; height:100%; }
[data-testid="stColumn"] > [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"]:last-child:has(> [class*="st-key-the_"]){
    flex:1 1 auto; display:flex; flex-direction:column; }
[data-testid="stColumn"] > [data-testid="stVerticalBlock"] > [data-testid="stLayoutWrapper"]:last-child > [class*="st-key-the_"]{
    flex:1 1 auto; }
.tgb-mau table{ width:100%; border-collapse:separate; border-spacing:0; font-size:.84rem; background:#fff;
    border:1px solid #CFE3F4; border-radius:12px; overflow:hidden;
    box-shadow:0 2px 3px rgba(11,58,91,.06), 0 10px 22px -14px rgba(2,132,199,.45); }
.tgb-mau th{ background:linear-gradient(180deg, #0369A1, #0284C7); color:#fff; font-weight:700; padding:7px 10px; text-align:center; }
.tgb-mau td{ padding:5px 10px; border-top:1px solid #EAF2FA; text-align:center; color:var(--text); }
.tgb-mau td:first-child{ text-align:left; font-weight:600; color:var(--navy); }
.tgb-mau td span{ color:var(--muted); font-weight:400; font-size:.76rem; }
.tgb-mau tr.buoi td{ background:var(--chinh-50); color:var(--chinh-d); font-weight:800; font-size:.76rem; letter-spacing:.4px; text-align:left; }
.tgb-mau tr.nghi td{ background:#FAFCFE; color:var(--muted); font-size:.78rem; padding:3px 10px; }
.tgb-mau tr.nghi td:first-child{ color:var(--muted); font-weight:500; }
.tgb-mau tr.ra-choi td{ background:#FFF7ED; color:#C2410C; }
.tgb-mau tr.ra-choi td:first-child{ color:#C2410C; font-weight:700; }
.tgb-ngay th span{ display:block; font-weight:500; font-size:.68rem; opacity:.85; }
.tgb-ngay th.khac{ background:linear-gradient(180deg, #B45309, #D97706); }
.tgb-ngay td.khac{ background:#FFFBEB; }
.tgb-ngay td b{ font-weight:400; color:var(--muted); margin:0 2px; }
.tgb-ngay td.trong{ color:#CBD5E1; }
.tgb-ngay tr.nghi td{ padding:1px 6px; font-size:.7rem; }
.tgb-ngay tr.nghi i.rc{ color:#C2410C; font-weight:700; font-style:normal; }
.tgb-ngay td, .tgb-ngay th{ white-space:nowrap; }
.tgb-ngay{ overflow-x:auto; }
.tgb-luu-y{ margin-top:8px; font-size:.8rem; color:var(--text-2); background:#F0F9FF; border-left:3px solid var(--chinh);
    border-radius:8px; padding:6px 10px; }
.tgb-luu-y ul{ margin:2px 0 0 0; padding-left:1.1rem; }
.tom-tat-ch{ display:grid; grid-template-columns:repeat(3, 1fr); gap:6px; margin:2px 0 4px 0; }
.tom-tat-ch > div{ background:linear-gradient(180deg, #F0F9FF, #fff); border:1px solid #D6ECFB; border-radius:10px;
    padding:6px 8px; box-shadow:0 2px 0 #E0F2FE; }
.tom-tat-ch span{ display:block; font-size:.68rem; color:var(--muted); }
.tom-tat-ch b{ font-size:.84rem; color:var(--navy); }
.logo-chu{ font-size:.76rem; color:var(--text-2); line-height:1.35; flex:1; }
.logo-chu b{ color:var(--navy); font-size:.82rem; }
.st-key-cc_logo{ background:linear-gradient(180deg, #F0F9FF, #fff); border-color:#D6ECFB !important; border-radius:12px !important;
    padding:8px 10px !important; min-height:74px; overflow:visible !important; }
.logo-trong{ width:52px; height:52px; border-radius:50%; display:flex; align-items:center; justify-content:center;
    background:linear-gradient(135deg, #38BDF8, #0284C7); font-size:1.15rem; box-shadow:0 4px 10px -4px rgba(2,132,199,.7); }
[class*="st-key-chan_"] button{ min-height:1.95rem !important; padding:.1rem .9rem !important; }
[class*="st-key-cc_"] [data-testid="stVerticalBlock"]{ gap:.45rem; }

/* =================== MẬT ĐỘ GỌN (2.5.1): chữ nhỏ, khoảng cách hẹp, ô vừa =================== */
html{ font-size:14px; }
.stApp{ font-size:.93rem; line-height:1.45; }
.stMarkdown p, .stMarkdown li{ font-size:.92rem; line-height:1.45; margin-bottom:.25rem; }
[data-testid="stVerticalBlock"]{ gap:.7rem; }
.section-title{ margin-bottom:4px !important; }
[data-testid="stHorizontalBlock"]{ gap:.7rem; }
[data-testid="stMainBlockContainer"]{ padding-top:2.4rem; padding-bottom:2rem; }
[data-testid="stWidgetLabel"]{ min-height:0; margin-bottom:.1rem; }
[data-testid="stWidgetLabel"] p{ font-size:.82rem !important; font-weight:600; color:var(--text-2); }
[data-testid="stCaptionContainer"] p, .stCaption{ font-size:.78rem !important; line-height:1.4; }
/* ô nhập / chọn thấp hơn */
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="select"] > div, [data-testid="stDateInput"] input{
    min-height:2.15rem !important; }
[data-baseweb="input"] input, [data-baseweb="select"] input, [data-baseweb="select"] div{ font-size:.88rem; }
[data-baseweb="input"] input{ padding-top:.35rem !important; padding-bottom:.35rem !important; }
[data-testid="stNumberInputContainer"]{ height:2.15rem; }
[data-testid="stNumberInput"] button{ width:1.9rem; }
[data-baseweb="tag"]{ height:1.5rem; font-size:.78rem; }
[data-testid="stSlider"]{ padding-bottom:0; }
[data-testid="stFileUploaderDropzone"]{ padding:.2rem .5rem !important; min-height:0 !important; }
[data-testid="stFileUploaderDropzoneInstructions"]{ display:none !important; }
[data-testid="stFileUploaderDropzone"] button{ min-height:1.8rem; padding:.1rem .7rem; }
[data-testid="stFileUploaderDropzone"] small, [data-testid="stFileUploaderDropzoneInstructions"] span{ font-size:.76rem; }
/* nút */
.stButton>button, .stDownloadButton>button, .stFormSubmitButton>button{ min-height:2.05rem !important; padding:.2rem .8rem !important; }
.stButton>button p, .stDownloadButton>button p, .stFormSubmitButton>button p{ font-size:.86rem !important; }
/* thẻ, tiêu đề mục */
[class*="st-key-the_"]{ padding:14px 16px 10px 16px !important; border-radius:14px !important; }
.section-title{ gap:8px; }
.section-badge{ min-width:24px; height:24px; font-size:.72rem; border-radius:8px; }
.section-title h3{ font-size:.98rem !important; }
.section-sub{ font-size:.8rem; margin:2px 0 8px 32px; line-height:1.45; }
.app-hero{ padding:9px 16px; border-radius:14px; margin-bottom:10px; }
.app-hero h1{ font-size:1rem !important; }
.app-hero p{ font-size:.76rem; }
.o-so-lieu{ gap:10px; margin-bottom:10px; }
.o-sl{ padding:9px 12px; border-radius:13px; grid-template-columns:34px 1fr; column-gap:10px; }
.o-sl .bieu-tuong{ width:34px; height:34px; font-size:.95rem; border-radius:10px; }
.o-sl .so{ font-size:.95rem; } .o-sl .nhan{ font-size:.74rem; } .o-sl .phu{ font-size:.68rem; }
.stTabs [data-testid="stTab"]{ padding:4px 10px !important; }
.stTabs [data-testid="stTab"] p{ font-size:.8rem; }
.stTabs [data-baseweb="tab-panel"]{ padding-top:.6rem; }
[data-testid="stMetric"]{ padding:8px 12px; border-radius:12px; }
[data-testid="stMetricLabel"] p{ font-size:.75rem !important; }
[data-testid="stMetricValue"]{ font-size:1.25rem !important; }
[data-testid="stExpander"] summary{ padding:.45rem .8rem; }
[data-testid="stExpander"] summary p{ font-size:.86rem; }
[data-testid="stAlert"]{ padding:.55rem .8rem; }
[data-testid="stAlert"] p{ font-size:.84rem; }
[data-testid="stForm"]{ padding:.6rem .8rem; }
.stRadio [role="radiogroup"] label p, .stCheckbox label p, [data-testid="stToggle"] label p{ font-size:.86rem; }
/* thanh bên */
.sidebar-brand{ font-size:.86rem; padding:8px 10px; }
section[data-testid="stSidebar"] [role="radiogroup"] label{ padding:6px 9px !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label p{ font-size:.82rem; }
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p{ font-size:.66rem !important; }
/* bảng TKB, sơ đồ */
table.tkb{ font-size:.8rem; }
table.tkb th, table.tkb td{ padding:5px 6px; }
table.tkb thead th{ padding:8px 4px; font-size:.76rem; }
table.tkb th.tkb-nhan, table.tkb thead th.tkb-goc{ width:78px; }
.tkb-phu{ font-size:.72rem; } .tkb-gio{ font-size:.68rem; }
.seat{ width:92px; min-height:44px; }
[role="dialog"] h2{ font-size:1.15rem !important; }
[data-testid="stCaptionContainer"]{ margin-bottom:0 !important; }
[data-testid="stAlertContainer"]{ padding:.5rem .8rem !important; }
[data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"]{ min-height:2.15rem; }
[data-testid="stTextInputRootElement"] input{ padding:.3rem .6rem !important; font-size:.88rem; }
.section-sub ul{ margin:0; padding-left:1.1rem; }
.section-sub li{ margin:0 0 1px 0; font-size:.8rem; line-height:1.45; }
.section-sub i{ color:var(--chinh-d); }
/* bảng: viền nổi 3D */
[data-testid="stDataFrame"], [data-testid="stDataEditor"]{ border:1px solid #CFE3F4; border-radius:12px !important;
    box-shadow:0 1px 0 #fff inset, 0 2px 3px rgba(11,58,91,.06), 0 10px 22px -14px rgba(2,132,199,.45);
    background:#fff; overflow:hidden; }
[data-testid="stPopover"] button{ min-height:2.05rem; }
.constraint-row{ padding:6px 10px; margin-bottom:4px; border-radius:10px; font-size:.82rem; }
.stApp hr, [data-testid="stDivider"] hr{ margin:.5rem 0 !important; }
/* =================== GIAO DIỆN 3.0 — kiểu Apple: kính mờ · SF / Inter · Sáng / Tối =================== */
.stApp{
  --g-bg: light-dark(#F5F5F7, #000000);
  --g-card: light-dark(rgba(255,255,255,.72), rgba(28,28,30,.62));
  --g-card-2: light-dark(rgba(255,255,255,.55), rgba(44,44,46,.55));
  --g-solid: light-dark(#FFFFFF, #1C1C1E);
  --g-line: light-dark(rgba(0,0,0,.08), rgba(255,255,255,.10));
  --g-line-2: light-dark(rgba(0,0,0,.05), rgba(255,255,255,.06));
  --g-text: light-dark(#1D1D1F, #F5F5F7);
  --g-text-2: light-dark(#424245, #D1D1D6);
  --g-muted: light-dark(#6E6E73, #98989D);
  --g-accent: light-dark(#0071E3, #0A84FF);
  --g-accent-50: light-dark(rgba(0,113,227,.10), rgba(10,132,255,.18));
  --g-green: light-dark(#248A3D, #30D158); --g-green-50: light-dark(rgba(52,199,89,.14), rgba(48,209,88,.18));
  --g-red: light-dark(#D70015, #FF453A);   --g-red-50: light-dark(rgba(255,59,48,.12), rgba(255,69,58,.18));
  --g-orange: light-dark(#C93400, #FF9F0A); --g-orange-50: light-dark(rgba(255,149,0,.14), rgba(255,159,10,.18));
  --g-fill: light-dark(rgba(118,118,128,.12), rgba(118,118,128,.24));
  --g-shadow: light-dark(0 1px 1px rgba(0,0,0,.04), 0 1px 1px rgba(0,0,0,.4)),
              light-dark(0 12px 32px -16px rgba(0,0,0,.18), 0 18px 40px -18px rgba(0,0,0,.8));
  --g-blur: saturate(180%) blur(22px);
  /* biến cũ -> theo chế độ sáng / tối */
  --text: var(--g-text); --text-2: var(--g-text-2); --muted: var(--g-muted); --line: var(--g-line); --line-2: var(--g-line-2);
  --card: var(--g-solid); --chinh: var(--g-accent); --chinh-d: var(--g-accent); --chinh-50: var(--g-accent-50);
  --shadow: var(--g-shadow); --shadow-h: var(--g-shadow);
  color: var(--g-text);
  background:
    radial-gradient(1100px 600px at 105% -10%, light-dark(rgba(0,113,227,.10), rgba(10,132,255,.16)), transparent 60%),
    radial-gradient(900px 520px at -10% 110%, light-dark(rgba(175,82,222,.08), rgba(191,90,242,.14)), transparent 60%),
    radial-gradient(700px 420px at 60% 120%, light-dark(rgba(52,199,89,.06), rgba(48,209,88,.08)), transparent 60%),
    var(--g-bg) !important;
  background-attachment: fixed !important;
}
html, body, .stApp, .stApp button, .stApp input, .stApp textarea, .stApp select{
  font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "SF Pro Display", "Inter", "Segoe UI", Roboto,
               "Helvetica Neue", Arial, sans-serif !important;
  -webkit-font-smoothing: antialiased; -moz-osx-font-smoothing: grayscale; }
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .section-title h3, .app-hero h1{ letter-spacing: -.022em !important;
  color: var(--g-text) !important; }
.stApp b, .stApp strong{ font-weight: 650; color: var(--g-text); }
.stMarkdown p, .stMarkdown li{ color: var(--g-text-2); }
a{ color: var(--g-accent) !important; }

/* băng tiêu đề: thẻ kính, chữ lớn đậm */
.app-hero{ background: var(--g-card) !important; backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: 1px solid var(--g-line); box-shadow: var(--g-shadow) !important; border-radius: 18px !important; padding: 12px 18px !important; }
.app-hero::before, .app-hero::after{ display: none; }
.app-hero h1{ font-size: 1.22rem !important; font-weight: 700 !important; }
.app-hero p{ color: var(--g-muted) !important; font-size: .8rem !important; }
.app-hero b{ color: var(--g-text) !important; }
.hero-chip{ background: var(--g-fill) !important; border: none !important; color: var(--g-text-2) !important;
  font-weight: 600 !important; backdrop-filter: none; }
.hero-chip:nth-child(1){ background: var(--g-accent) !important; color: #fff !important; }

/* thẻ nội dung · nhóm · biểu mẫu · mở rộng: kính mờ */
[class*="st-key-the_"]{ background: var(--g-card) !important; backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: 1px solid var(--g-line) !important; box-shadow: var(--g-shadow) !important; border-radius: 18px !important; }
[class*="st-key-the_"]:hover{ transform: none; }
[class*="st-key-nhom_"]{ background: var(--g-card-2) !important; border: 1px solid var(--g-line) !important;
  border-left: 3px solid var(--g-accent) !important; border-radius: 14px !important; box-shadow: none !important; }
[class*="st-key-nhom_dong"]{ border-left-color: var(--g-orange) !important; }
.nhom-chip{ background: var(--g-accent-50) !important; color: var(--g-accent) !important; font-weight: 650; border-radius: 8px; }
[class*="st-key-nhom_dong"] .nhom-chip, .nhom-chip.dong1, .nhom-chip.dong2, .nhom-chip.dong3{ background: var(--g-orange-50) !important;
  color: var(--g-orange) !important; }
.nhom-mo-ta{ color: var(--g-muted) !important; }
[data-testid="stExpander"] details{ background: var(--g-card) !important; backdrop-filter: var(--g-blur);
  border: 1px solid var(--g-line) !important; border-radius: 14px !important; }
[data-testid="stExpander"] summary p{ color: var(--g-text) !important; font-weight: 600 !important; }
[data-testid="stForm"]{ background: var(--g-card) !important; border-color: var(--g-line) !important; }
.section-badge{ background: var(--g-accent) !important; color: #fff !important; box-shadow: none !important; border-radius: 8px !important;
  font-weight: 700 !important; }
.section-title h3{ font-weight: 700 !important; font-size: 1.02rem !important; }
.section-sub{ color: var(--g-muted) !important; }
.section-sub b{ color: var(--g-text) !important; }

/* ô số liệu */
.o-sl{ background: var(--g-card) !important; backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: 1px solid var(--g-line) !important; box-shadow: var(--g-shadow) !important; color: var(--g-text) !important; border-radius: 16px !important; }
.o-sl:hover{ transform: translateY(-2px); }
.o-sl .so{ color: var(--g-text) !important; font-size: 1.28rem !important; font-weight: 700 !important; letter-spacing: -.02em; }
.o-sl .nhan{ color: var(--g-text-2) !important; font-weight: 600 !important; }
.o-sl .phu{ color: var(--g-muted) !important; }
.o-sl .bieu-tuong{ box-shadow: none !important; border-radius: 10px !important; }
.o-sl.sky .bieu-tuong, .o-sl.navy .bieu-tuong{ background: var(--g-accent-50) !important; }
.o-sl.mint .bieu-tuong{ background: var(--g-green-50) !important; }
.o-sl.coral .bieu-tuong{ background: var(--g-red-50) !important; }
.o-sl.yellow .bieu-tuong{ background: var(--g-orange-50) !important; }

.o-so-lieu{ grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)) !important; }
/* thanh tiến độ các bước */
.thanh-buoc .buoc{ background: var(--g-card) !important; backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur);
  border: 1px solid var(--g-line) !important; box-shadow: var(--g-shadow) !important; border-radius: 14px !important; padding: 8px 12px !important; }
.thanh-buoc .buoc .so{ background: var(--g-fill) !important; color: var(--g-muted) !important; font-weight: 700 !important;
  width: 28px !important; height: 28px !important; flex: 0 0 28px !important; }
.thanh-buoc .buoc.xong .so{ background: var(--g-green) !important; color: #fff !important; }
.thanh-buoc .buoc.loi .so{ background: var(--g-red) !important; color: #fff !important; }
.thanh-buoc .buoc.dang .so{ background: var(--g-accent) !important; color: #fff !important; }
.thanh-buoc .buoc.loi{ border-color: var(--g-red-50) !important; }
.thanh-buoc .buoc .ten{ color: var(--g-text) !important; font-weight: 650 !important; }
.thanh-buoc .buoc .mo-ta{ color: var(--g-muted) !important; }
.thanh-buoc .buoc .mo-ta b{ color: var(--g-red); }
.thanh-buoc .noi{ background: var(--g-line) !important; }

/* tab: dạng segmented control iOS */
.stTabs [data-baseweb="tab-list"], .stTabs [role="tablist"]{ background: var(--g-fill) !important; border: none !important;
  backdrop-filter: none !important; box-shadow: none !important; border-radius: 11px !important; padding: 3px !important; gap: 2px !important; }
.stTabs [data-testid="stTab"]{ color: var(--g-text-2) !important; border-radius: 8px !important; font-weight: 600 !important; }
.stTabs [data-testid="stTab"]:hover{ background: light-dark(rgba(255,255,255,.5), rgba(255,255,255,.06)) !important; color: var(--g-text) !important; }
.stTabs [data-testid="stTab"][aria-selected="true"]{ background: light-dark(#FFFFFF, #636366) !important;
  box-shadow: 0 3px 8px rgba(0,0,0,.12), 0 3px 1px rgba(0,0,0,.04) !important; }
.stTabs [data-testid="stTab"][aria-selected="true"] p{ color: var(--g-text) !important; font-weight: 650 !important; }

/* nút */
.stButton>button, .stDownloadButton>button, .stFormSubmitButton>button{ background: var(--g-card) !important;
  backdrop-filter: var(--g-blur); border: 1px solid var(--g-line) !important; color: var(--g-accent) !important;
  box-shadow: none !important; border-radius: 12px !important; font-weight: 600 !important; }
.stButton>button:hover, .stDownloadButton>button:hover, .stFormSubmitButton>button:hover{ background: var(--g-accent-50) !important;
  border-color: var(--g-accent) !important; color: var(--g-accent) !important; transform: none !important; box-shadow: none !important; }
.stButton>button[kind="primary"], .stDownloadButton>button[kind="primary"], .stFormSubmitButton>button[kind="primaryFormSubmit"]{
  background: var(--g-accent) !important; color: #fff !important; border: none !important;
  box-shadow: 0 6px 16px -8px light-dark(rgba(0,113,227,.7), rgba(10,132,255,.8)) !important; }
.stButton>button[kind="primary"] p, .stDownloadButton>button[kind="primary"] p{ color: #fff !important; }
.stButton>button[kind="primary"]:hover, .stDownloadButton>button[kind="primary"]:hover{ filter: brightness(1.08); color: #fff !important; }
[class*="st-key-cc_"] button, [class*="st-key-mo_"] button{ background: var(--g-card) !important; border: 1px solid var(--g-line) !important;
  box-shadow: none !important; }
[class*="st-key-cc_"] button p, [class*="st-key-mo_"] button p{ color: var(--g-accent) !important; }
[class*="st-key-cc_"] button[kind="primary"]{ background: var(--g-accent) !important; }
[class*="st-key-cc_"] button[kind="primary"] p{ color: #fff !important; }

/* chỉ số, bảng, thông báo */
[data-testid="stMetric"]{ background: var(--g-card) !important; backdrop-filter: var(--g-blur); border: 1px solid var(--g-line) !important;
  box-shadow: var(--g-shadow) !important; }
[data-testid="stMetricValue"]{ color: var(--g-text) !important; font-weight: 700 !important; letter-spacing: -.02em; }
[data-testid="stMetricLabel"] p{ color: var(--g-muted) !important; font-weight: 600 !important; }
[data-testid="stDataFrame"], [data-testid="stDataEditor"]{ background: var(--g-solid) !important; border: 1px solid var(--g-line) !important;
  box-shadow: none !important; border-radius: 12px !important; }
[data-testid="stAlert"]{ border-radius: 12px !important; backdrop-filter: var(--g-blur); }
[data-testid="stWidgetLabel"] p{ color: var(--g-text-2) !important; font-weight: 600 !important; }
[data-testid="stCaptionContainer"] p{ color: var(--g-muted) !important; }
[data-testid="stCaptionContainer"] p b, [data-testid="stCaptionContainer"] p strong{ color: var(--g-text) !important; }
.constraint-row{ background: var(--g-card) !important; border-color: var(--g-line) !important; }
.constraint-row b{ color: var(--g-text) !important; }
.tt-chip{ background: var(--g-card) !important; border-color: var(--g-line) !important; color: var(--g-text-2) !important; }

/* thanh bên: kính mờ, mục chọn = viên xanh Apple */
section[data-testid="stSidebar"]{ background: light-dark(rgba(251,251,253,.78), rgba(14,14,16,.78)) !important;
  backdrop-filter: var(--g-blur); -webkit-backdrop-filter: var(--g-blur); border-right: 1px solid var(--g-line) !important; box-shadow: none !important; }
section[data-testid="stSidebar"] *{ color: var(--g-text); }
.sidebar-brand{ background: var(--g-card) !important; border: 1px solid var(--g-line); box-shadow: none !important; color: var(--g-text) !important; }
.sidebar-brand *{ color: var(--g-text) !important; }
.sidebar-brand .phien-ban{ background: var(--g-accent-50) !important; color: var(--g-accent) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label p{ color: var(--g-text-2) !important; font-weight: 500 !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:hover{ background: var(--g-fill) !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked),
section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"]{ background: var(--g-accent) !important; box-shadow: none !important; }
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p,
section[data-testid="stSidebar"] label[data-testid="stRadioOption"][data-selected="true"] p{ color: #fff !important; font-weight: 600 !important; }
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p{ color: var(--g-muted) !important; }
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"], section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] *{ color: var(--g-muted) !important; }
section[data-testid="stSidebar"] button[kind="secondary"] *{ color: var(--g-accent) !important; }
section[data-testid="stSidebar"] button[kind="primary"], section[data-testid="stSidebar"] button[kind="primary"] *{ color: #fff !important; }

/* bảng thời khoá biểu & thời gian biểu */
.tkb-khung, .tgb-mau table{ background: var(--g-solid) !important; border-color: var(--g-line) !important; box-shadow: var(--g-shadow) !important; }
table.tkb th, table.tkb td{ border-color: var(--g-line-2) !important; color: var(--g-text); }
table.tkb thead th, .tgb-mau th{ background: light-dark(#1D1D1F, #2C2C2E) !important; color: #fff !important; }
table.tkb th.tkb-nhan{ background: var(--g-card-2) !important; color: var(--g-text) !important; }
table.tkb tr.tkb-buoi td, .tgb-mau tr.buoi td{ background: var(--g-accent-50) !important; color: var(--g-accent) !important; }
td.tkb-tiet{ background: light-dark(linear-gradient(180deg, rgba(0,113,227,.06), #fff), linear-gradient(180deg, rgba(10,132,255,.14), #1C1C1E)) !important;
  box-shadow: inset 3px 0 0 var(--g-accent) !important; }
.tkb-mon, .tgb-mau td:first-child, .tom-tat-ch b, .logo-chu b, .seat-sbd{ color: var(--g-text) !important; }
.tkb-phu, .tgb-mau td, .logo-chu{ color: var(--g-text-2) !important; }
.tgb-mau td{ border-color: var(--g-line-2) !important; }
.tgb-mau tr.nghi td{ background: var(--g-card-2) !important; color: var(--g-muted) !important; }
.tgb-mau tr.ra-choi td, .tgb-mau tr.ra-choi td:first-child{ background: var(--g-orange-50) !important; color: var(--g-orange) !important; }
td.tkb-nghi{ background: var(--g-card-2) !important; }
.tom-tat-ch > div, .st-key-cc_logo, .tgb-luu-y{ background: var(--g-card-2) !important; border-color: var(--g-line) !important; box-shadow: none !important; }
.board-label{ background: light-dark(#1D1D1F, #2C2C2E) !important; }
.seat.filled{ background: var(--g-accent-50) !important; border-color: var(--g-accent) !important; }
.seat.empty{ background: var(--g-card-2) !important; border-color: var(--g-line) !important; }
.app-footer{ color: var(--g-muted) !important; border-color: var(--g-line) !important; }
[role="dialog"]{ background: var(--g-solid, #fff) !important; }
[role="dialog"] h2{ color: var(--g-text, #1D1D1F) !important; }

/* ô chọn nguồn danh sách phòng thi: lưới ma trận, mỗi ô nổi 3D, chữ nằm trong ô */
.st-key-gd_nguon, .st-key-gd_nguon [data-testid="stButtonGroup"]{ width: 100% !important; }
.st-key-gd_nguon [role="toolbar"]{ display: grid !important; grid-template-columns: repeat(auto-fill, minmax(210px, 1fr));
  gap: 14px !important; width: 100% !important; max-width: none !important; padding: 4px 2px 10px 2px; perspective: 900px; }
.st-key-gd_nguon button{ height: auto !important; min-height: 104px; width: 100%; margin: 0 !important; padding: 12px 14px !important;
  border-radius: 16px !important; text-align: left; position: relative; transform-style: preserve-3d;
  background: light-dark(linear-gradient(160deg, #FFFFFF 0%, #F2F4F8 100%), linear-gradient(160deg, #2C2C2E 0%, #1C1C1E 100%)) !important;
  border: 1px solid var(--g-line) !important;
  box-shadow: inset 0 1px 0 light-dark(rgba(255,255,255,.95), rgba(255,255,255,.08)),
              0 5px 0 light-dark(#D9DCE3, #0E0E10), 0 14px 22px -12px light-dark(rgba(0,0,0,.28), rgba(0,0,0,.9)) !important;
  transition: transform .16s ease, box-shadow .16s ease, border-color .16s ease !important; }
.st-key-gd_nguon button:hover{ transform: translateY(-3px) rotateX(5deg); border-color: var(--g-accent) !important;
  box-shadow: inset 0 1px 0 light-dark(rgba(255,255,255,.95), rgba(255,255,255,.08)),
              0 8px 0 light-dark(#CBD5E1, #0A0A0C), 0 20px 28px -14px light-dark(rgba(0,113,227,.45), rgba(10,132,255,.55)) !important; }
.st-key-gd_nguon button:active{ transform: translateY(3px); box-shadow: inset 0 1px 0 rgba(255,255,255,.4),
  0 1px 0 light-dark(#D9DCE3, #0E0E10), 0 4px 8px -6px rgba(0,0,0,.4) !important; }
.st-key-gd_nguon button[aria-pressed="true"]{ border: 2px solid var(--g-accent) !important;
  background: light-dark(linear-gradient(160deg, #EAF3FF 0%, #D6E8FF 100%), linear-gradient(160deg, #0B2A4A 0%, #0A1F36 100%)) !important;
  box-shadow: inset 0 1px 0 rgba(255,255,255,.6), 0 5px 0 light-dark(#9CC3F5, #05213D),
              0 16px 26px -12px light-dark(rgba(0,113,227,.55), rgba(10,132,255,.6)) !important; }
.st-key-gd_nguon button[aria-pressed="true"]::after{ content: "✓"; position: absolute; top: 10px; right: 12px; width: 22px; height: 22px;
  border-radius: 50%; background: var(--g-accent); color: #fff; font-size: .78rem; font-weight: 800;
  display: flex; align-items: center; justify-content: center; }
.st-key-gd_nguon button > div, .st-key-gd_nguon button > div > span{ display: flex !important; flex-direction: column !important;
  align-items: flex-start !important; gap: 6px; width: 100%; }
.st-key-gd_nguon [data-testid="stIconEmoji"]{ font-size: 1.55rem !important; line-height: 1; filter: drop-shadow(0 3px 3px rgba(0,0,0,.18)); }
.st-key-gd_nguon button p{ white-space: normal !important; text-align: left; font-size: .74rem !important; line-height: 1.4;
  color: var(--g-muted) !important; font-weight: 500 !important; margin: 0 !important; padding-right: 20px; }
.st-key-gd_nguon button p strong{ display: block; font-size: .92rem; font-weight: 700; color: var(--g-text) !important;
  letter-spacing: -.01em; margin-bottom: 2px; }
.st-key-gd_nguon button[aria-pressed="true"] p strong{ color: var(--g-accent) !important; }
</style>
""", unsafe_allow_html=True)

CHAN_TRANG = ("Ứng dụng được phát triển bởi Chuyên viên Quản lý hệ thống - "
              "Trường TH, THCS và THPT Tân Phú.")


def hien_hero(tieu_de: str, mo_ta: str = "", nhan: list[str] | None = None):
    """Băng tiêu đề đầu trang (đổi theo từng module)."""
    the_nhan = "".join(f'<span class="hero-chip">{html.escape(n)}</span>' for n in (nhan or []) if n)
    st.markdown(
        f'<div class="app-hero"><h1>{html.escape(tieu_de)}</h1>'
        + (f'<p>{mo_ta}</p>' if mo_ta else "")
        + (f'<div class="hero-chips">{the_nhan}</div>' if the_nhan else "")
        + '</div>',
        unsafe_allow_html=True,
    )


def hien_o_so_lieu(o_list: list[tuple]):
    """Hàng ô số liệu nhiều màu (kiểu dashboard). Mỗi ô: (màu, biểu tượng, số, nhãn, dòng phụ);
    màu: mint | coral | yellow | navy | sky | trang."""
    o_html = "".join(
        f'<div class="o-sl {mau}"><div class="bieu-tuong">{bt}</div>'
        f'<div class="so">{html.escape(str(so))}</div><div class="nhan">{html.escape(nhan)}</div>'
        + (f'<div class="phu">{html.escape(phu)}</div>' if phu else "") + "</div>"
        for mau, bt, so, nhan, phu in o_list
    )
    st.markdown(f'<div class="o-so-lieu">{o_html}</div>', unsafe_allow_html=True)


def _so_dong(df, cot: str) -> int:
    try:
        return int(df[cot].map(lambda v: not _o_trong(v)).sum())
    except Exception:
        return 0


def goi_y_khi_khong_xep_duoc(trang_thai: str) -> list[str]:
    """Chẩn đoán nhanh khi bộ giải không tìm được lịch: GV quá tải, ràng buộc 'lệch giờ' với GV
    dạy nhiều khối, thời gian giải quá ngắn."""
    ss = st.session_state
    goi_y = []
    so_o = int(ss.get("cfg_num_days", 6)) * int(ss.get("cfg_periods_per_day", 5))
    act = ss.activities
    tai, nhom_cua_gv = {}, {}
    nhom_lop = {str(r["Tên lớp"]).strip(): r.get("Nhóm thứ tự") for _, r in ss.classes.iterrows()}
    for _, r in act.iterrows():
        so = pd.to_numeric(r.get("Số tiết/tuần"), errors="coerce")
        if pd.isna(so):
            continue
        for t in [_chuoi_o(r.get("GV chính"))] + pcg.tach_gv(_chuoi_o(r.get("GV phụ (đồng giảng)"))):
            if t:
                tai[t] = tai.get(t, 0) + int(so)
                for l in str(r.get("Lớp", "")).split(","):
                    if l.strip() in nhom_lop:
                        nhom_cua_gv.setdefault(t, set()).add(nhom_lop[l.strip()])
    qua_tai = sorted(((t, n) for t, n in tai.items() if n > so_o), key=lambda x: -x[1])
    sat = sorted(((t, n) for t, n in tai.items() if 0.85 * so_o < n <= so_o), key=lambda x: -x[1])
    if qua_tai:
        goi_y.append("**GV bị giao nhiều tiết hơn số ô trong tuần** (" + str(so_o) + " ô = số ngày × số tiết/ngày): "
                     + ", ".join(f"{t} ({n} tiết)" for t, n in qua_tai)
                     + " — tăng số ngày / số tiết mỗi ngày, hoặc chia bớt tiết cho GV khác.")
    if sat:
        goi_y.append("GV gần kín lịch (trên 85% số ô): " + ", ".join(f"{t} ({n}/{so_o})" for t, n in sat[:6])
                     + " — rất khó xếp nếu thêm ràng buộc.")
    nhieu_khoi = [t for t, g in nhom_cua_gv.items() if len(g) >= 2 and tai.get(t, 0) > 0.6 * so_o]
    if ss.get("ct_order_group") and nhieu_khoi:
        goi_y.append("**Tắt ràng buộc “Lệch giờ giữa các khối khi 1 GV dạy toàn trường”** — các GV dạy nhiều nhóm "
                     "khối với số tiết lớn (" + ", ".join(nhieu_khoi[:5]) + ") khiến ràng buộc này gần như không thể "
                     "thoả mãn.")
    if trang_thai == "ERROR":
        goi_y.append(f"Bộ giải hết thời gian ({ss.get('cfg_max_seconds', 30)} giây) mà chưa tìm ra lịch — tăng "
                     "“Thời gian tối đa cho solver” (tab ⚙️ Cấu hình chung) lên 120–180 giây.")
    goi_y.append("Kiểm tra số tiết/tuần so với số ngày, số tiết có sẵn (Thời gian biểu theo khối/nhóm), và các giờ "
                 "cố định trước có chồng nhau không. Có thể tắt bớt ràng buộc tuỳ chọn ở trên rồi xếp lại.")
    return goi_y


def hien_chan_trang():
    st.markdown(f'<div class="app-footer">🏫 {html.escape(CHAN_TRANG)}</div>', unsafe_allow_html=True)


_DEM_KHUNG = [0]


def the_khung():
    """Khung (thẻ) có viền cho 1 mục nội dung — gắn key riêng để CSS tạo kiểu thẻ."""
    _DEM_KHUNG[0] += 1
    return st.container(border=True, key=f"the_{_DEM_KHUNG[0]}")


COT_XOA = "🗑 Xoá"
COT_CO_DINH = "Cố định trước (Thứ:Tiết,...)"
DONG_TONG = "∑ TỔNG tiết/tuần"   # dòng cộng cuối bảng số tiết (chỉ để xem)
O_TRONG = "—"   # giá trị hiển thị của ô chọn bỏ trống trong bảng nhập


def doc_co_dinh(raw) -> list[tuple[int, int]]:
    """Cột 'Cố định trước' -> [(ngày, tiết)] (ngày 1 = Thứ 2 ... 6 = Thứ 7, 7 = CN).
    Nhận 'T2:1', 'Thứ 2:1', 'CN:3' (ghi đúng thứ) và dạng cũ '1:1' (số ngày: 1 = Thứ 2).
    Sai định dạng -> ValueError."""
    kq = []
    for cap in re.split(r"[,;]", _chuoi_o(raw)):
        if not cap.strip():
            continue
        ngay, tiet = cap.rsplit(":", 1)
        k = storage.khoa_cot(ngay)
        if k == "cn":
            d = 7
        elif re.fullmatch(r"(t|thu)[2-7]", k):
            d = int(k[-1]) - 1
        elif k.isdigit():
            d = int(k)
        else:
            raise ValueError(cap)
        kq.append((d, int(tiet.strip())))
    return kq


COT_UU_TIEN = ["Giáo viên", "Thứ tự ưu tiên", "Không dạy", "Muốn dạy", "Dạy gọn"]


def doc_o_lich(raw, days: list[int], periods: list[int], so_tiet_sang: int) -> set[tuple[int, int]]:
    """'T2; T3 chiều; T5:1-3; sáng' -> tập (ngày, tiết). Mỗi mục: [Thứ] [sáng|chiều] [:tiết hoặc :a-b].
    Thiếu Thứ = mọi ngày; chỉ ghi Thứ = cả ngày đó. Sai định dạng -> ValueError(mục sai)."""
    kq = set()
    for muc in re.split(r"[;,]", _chuoi_o(raw)):
        if not muc.strip():
            continue
        tiet_m = re.search(r":\s*(\d{1,2})(?:\s*-\s*(\d{1,2}))?\s*$", muc)
        dau = muc[:tiet_m.start()] if tiet_m else muc
        m = re.fullmatch(r"(?:(?:thu|t)([2-7])|(cn))?(sang|chieu)?", storage.khoa_cot(dau))
        if not m or not (m.group(1) or m.group(2) or m.group(3) or tiet_m):
            raise ValueError(muc.strip())
        ngay = [int(m.group(1)) - 1] if m.group(1) else ([7] if m.group(2) else list(days))
        if tiet_m:
            a_, b_ = int(tiet_m.group(1)), int(tiet_m.group(2) or tiet_m.group(1))
            tiet = list(range(min(a_, b_), max(a_, b_) + 1))
        elif m.group(3) == "sang":
            tiet = [p for p in periods if p <= so_tiet_sang]
        elif m.group(3) == "chieu":
            tiet = [p for p in periods if p > so_tiet_sang]
        else:
            tiet = list(periods)
        kq |= {(d, p) for d in ngay for p in tiet if d in days and p in periods}
    return kq


def ghi_co_dinh(slots) -> str:
    """[(ngày, tiết)] -> 'T2:1, T4:3' (ghi đúng thứ, dễ đọc)."""
    return ", ".join(f"{'CN' if d == 7 else f'T{d + 1}'}:{p}" for d, p in sorted(set(slots)))


def bang_nhap(df: pd.DataFrame, key: str, nut: str = "💾 Lưu thay đổi", **kw) -> pd.DataFrame:
    """Bảng nhập liệu trong FORM: sửa / thêm / xoá dòng thoải mái, app KHÔNG chạy lại sau mỗi ô —
    chỉ cập nhật 1 lần khi bấm Lưu. -> bảng đã lưu (chưa bấm Lưu: bảng cũ)."""
    ss = st.session_state
    # Sau mỗi lần xoá dòng, bảng dùng khoá widget MỚI (key__vN) để không áp lại thay đổi / nút cũ.
    # ss[key] giữ số phiên bản làm dấu: nơi khác ss.pop(key) (VD vừa nhập Excel) -> tạo bảng mới.
    ver = ss.get(f"_bang_ver_{key}", 0)
    if ss.pop(f"_bang_vua_xoa_{key}", False):
        ss[key] = ver
    elif ver and ss.get(key) != ver:
        ver += 1
        ss[f"_bang_ver_{key}"] = ss[key] = ver
    wkey = f"{key}__v{ver}" if ver else key
    lam_moi = ss.setdefault("_bang_lam_moi", set())
    if key in lam_moi:   # lần trước vừa Lưu: bỏ thay đổi cũ của bảng sửa để không áp lại lần 2
        lam_moi.discard(key)
        ss.pop(wkey, None)
    sau_xoa = ss.pop(f"_bang_kq_{key}", None)   # vừa xoá dòng -> hiện bảng mới
    if sau_xoa is not None:
        df, thong_bao = sau_xoa
        st.toast(thong_bao, icon="✅")
    co_xoa = kw.get("num_rows") == "dynamic" and COT_XOA not in df.columns
    if co_xoa:   # cột tick 🗑 để xoá dòng — dễ thấy hơn biểu tượng thùng rác ẩn của bảng
        df_sua = df.copy()
        for _c in df_sua.columns:   # ô chữ trống hiện rỗng (không hiện chữ None)
            if not pd.api.types.is_numeric_dtype(df_sua[_c]) and not pd.api.types.is_bool_dtype(df_sua[_c]):
                df_sua[_c] = df_sua[_c].astype(object).where(df_sua[_c].notna(), "")
        df_sua.insert(0, COT_XOA, False)
        kw["column_config"] = {**(kw.get("column_config") or {}), COT_XOA: st.column_config.CheckboxColumn(
            "Xoá", help="Tick các dòng cần xoá rồi bấm '🗑️ Xoá dòng đã đánh dấu' (hoặc Lưu).",
            default=False, width=52)}
        if kw.get("column_order"):
            kw["column_order"] = [COT_XOA, *kw["column_order"]]
    else:
        df_sua = df
    cfg_cot = dict(kw.get("column_config") or {})
    cot_chon = []   # cột chọn: ô trống hiện "—" (bảng Streamlit vẽ ô chọn trống thành chữ None)
    for _ten, _cc in list(cfg_cot.items()):
        _tc = _cc.get("type_config") if isinstance(_cc, dict) else None
        if isinstance(_tc, dict) and _tc.get("type") == "selectbox" and _tc.get("options") is not None \
                and _ten in df.columns and not any(isinstance(o, dict) for o in _tc["options"]):
            _tc["options"] = [O_TRONG] + [o for o in _tc["options"] if o not in ("", None, O_TRONG)]
            cot_chon.append(_ten)
    if cot_chon:
        if df_sua is df:
            df_sua = df.copy()
        for _c in cot_chon:
            df_sua[_c] = df_sua[_c].astype(object).map(lambda v: O_TRONG if _o_trong(v) else v)
    for _c in df.columns:   # độ rộng cột theo nội dung: cột ngắn hẹp, cột dài rộng
        _cc = cfg_cot.get(_c)
        if _cc is None:
            cfg_cot[_c] = _cc = {}
        if isinstance(_cc, dict) and not _cc.get("width"):
            _mau = df[_c].head(300).map(lambda v: "" if _o_trong(v) else str(v))
            _dai = max([len(str(_cc.get("label") or _c))] + [len(x) for x in _mau])
            _cc["width"] = int(min(max(_dai * 7.4 + 30, 58), 340))
            _cc["_tu_dong"] = True
    if cfg_cot:
        kw["column_config"] = cfg_cot
    _tu_dong = [c for c in df.columns if isinstance(cfg_cot.get(c), dict) and cfg_cot[c].get("_tu_dong")]
    if _tu_dong:   # cột chữ rộng nhất: không đặt độ rộng -> tự giãn lấp đầy khung, các cột khác giữ cố định
        _rong_nhat = max(_tu_dong, key=lambda c: cfg_cot[c]["width"])
        if len(df.columns) <= 2:   # bảng 1–2 cột (VD Tổ): cột chữ rộng cố định, bảng không kéo giãn cột tick
            cfg_cot[_rong_nhat]["width"] = 360
            kw["width"] = "content"
        elif not pd.api.types.is_numeric_dtype(df[_rong_nhat]):
            cfg_cot[_rong_nhat]["width"] = None
    for _cc in cfg_cot.values():
        if isinstance(_cc, dict):
            _cc.pop("_tu_dong", None)
    kw.setdefault("row_height", 30)
    with st.form(f"form_{wkey}", border=False, enter_to_submit=False):
        moi = st.data_editor(df_sua, key=wkey, **kw)
        with st.container(key=f"chan_{key}", horizontal=True, gap="small"):
            luu = st.form_submit_button(nut, type="primary", width="content",
                                        help="Sửa ô hoặc thêm dòng cuối bảng rồi bấm Lưu — bảng chỉ cập nhật khi bấm.")
            xoa = st.form_submit_button("🗑️ Xoá dòng đã tick", width="content",
                                        help="Tick cột Xoá ở đầu các dòng cần xoá rồi bấm.") if co_xoa else False
    if not (luu or xoa):
        return df
    for _c in cot_chon:
        if _c in moi.columns:
            moi[_c] = moi[_c].map(lambda v: "" if _o_trong(v) or v == O_TRONG else v)
    lam_moi.add(key)
    if co_xoa:   # (nhánh xoá dòng chạy lại app ở dưới)
        danh_dau = moi[COT_XOA].fillna(False).astype(bool)
        so_xoa = int(danh_dau.sum())
        moi = moi[~danh_dau].drop(columns=[COT_XOA]).reset_index(drop=True)
        if xoa and not so_xoa:
            st.toast("Chưa tick dòng nào ở cột 🗑 Xoá — đã lưu các thay đổi khác", icon="⚠️")
        elif so_xoa:
            ss[f"_bang_kq_{key}"] = (moi, f"Đã xoá {so_xoa} dòng và lưu bảng")
            ss[f"_bang_ver_{key}"] = ver + 1
            ss[f"_bang_vua_xoa_{key}"] = True
            lam_moi.discard(key)
            st.rerun()
        else:
            st.toast("Đã lưu bảng", icon="✅")
    else:
        st.toast("Đã lưu bảng", icon="✅")
    return moi


def slugify(text: str, prefix: str = "") -> str:
    """Tự sinh mã (id) ngắn gọn từ tên tiếng Việt, VD 'Cô Lan (Toán)' -> 'co_lan_toan'."""
    text = (text or "").replace("đ", "d").replace("Đ", "D")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_").lower()
    return f"{prefix}{text}" if text else f"{prefix}x"


def dedupe_ids(raw_ids: list[str]) -> list[str]:
    """Nếu 2 dòng tạo ra cùng 1 id (trùng tên), tự thêm số phân biệt."""
    seen: dict[str, int] = {}
    result = []
    for rid in raw_ids:
        if rid not in seen:
            seen[rid] = 0
            result.append(rid)
        else:
            seen[rid] += 1
            result.append(f"{rid}_{seen[rid]}")
    return result


def section_header(number: str, title: str, subtitle: str = ""):
    sub_html = f'<div class="section-sub">{subtitle}</div>' if subtitle else ""
    st.markdown(f"""
    <div class="section-title"><div class="section-badge">{number}</div><h3>{title}</h3></div>
    {sub_html}
    """, unsafe_allow_html=True)


def hien_chan_doan(tu_kiem_tra: bool = False):
    """Bảng chẩn đoán: lớp / giáo viên thiếu hay dư chỗ, hoạt động không đủ chỗ, tiết cố định trùng,
    và nút thử nới từng ràng buộc tuỳ chọn."""
    ss = st.session_state
    cd = ss.get("_chan_doan")
    if not cd:
        return
    with st.container(border=True, key="the_chan_doan"):
        st.markdown("#### 🔍 Chẩn đoán dữ liệu")
        if cd["tom_tat"]:
            st.markdown("\n".join(f"- **{x}**" for x in cd["tom_tat"]))
        else:
            st.success("Số tiết của mọi lớp và giáo viên đều vừa với thời gian biểu, không có tiết cố định trùng. "
                       + ("Có thể bấm Xếp." if tu_kiem_tra else
                          "Nguyên nhân nằm ở các ràng buộc tuỳ chọn — bấm **🧪 Thử nới từng ràng buộc** để tìm."))
        c1, c2 = st.columns(2)
        lop = pd.DataFrame(cd["lop"])
        gv = pd.DataFrame(cd["gv"])
        with c1:
            if not lop.empty:
                loi = lop[lop["Chênh lệch"] <= 0]
                st.markdown(f"**🏫 Lớp** — *Cần xếp* = tổng tiết/tuần · *Có thể học* = số tiết theo thời gian biểu "
                            f"({len(loi)} lớp thiếu / vừa khít)")
                st.dataframe(loi if not loi.empty else lop.head(8), hide_index=True, width="stretch",
                             height=min(35 * (len(loi) if not loi.empty else 8) + 40, 320))
                with st.expander(f"Xem tất cả {len(lop)} lớp"):
                    st.dataframe(lop, hide_index=True, width="stretch")
        with c2:
            if not gv.empty:
                loi = gv[gv["Chênh lệch"] <= 1]
                st.markdown(f"**👩‍🏫 Giáo viên** — *Ô có thể dạy* = số tiết các lớp của GV cùng học "
                            f"({sum(gv['Chênh lệch'] < 0)} GV quá tải)")
                st.dataframe(loi if not loi.empty else gv.head(8), hide_index=True, width="stretch",
                             height=min(35 * (len(loi) if not loi.empty else 8) + 40, 320))
                with st.expander(f"Xem tất cả {len(gv)} giáo viên"):
                    st.dataframe(gv, hide_index=True, width="stretch")
        if cd["co_dinh"]:
            st.markdown(f"**📌 Tiết cố định bị lỗi ({len(cd['co_dinh'])})**")
            st.markdown("\n".join(f"- {x}" for x in cd["co_dinh"][:60]))
        if cd["hd"]:
            st.markdown(f"**📚 Hoạt động / nhóm không đủ chỗ ({len(cd['hd'])})**")
            st.markdown("\n".join(f"- {x}" for x in cd["hd"][:60]))
        du_lieu = ss.get("_cd_du_lieu")
        if du_lieu and st.button("🧪 Thử nới từng ràng buộc (mất khoảng 1–2 phút)", key="thu_noi",
                                 help="Tắt lần lượt từng ràng buộc tuỳ chọn và thử xếp lại để biết ràng buộc nào gây vướng."):
            with st.spinner("Đang thử tắt từng ràng buộc…"):
                ss["_cd_noi"] = cdg.thu_noi_rang_buoc(du_lieu[0], du_lieu[1], giay=20)
        if ss.get("_cd_noi"):
            st.markdown("**🧪 Kết quả thử nới ràng buộc**")
            st.dataframe(pd.DataFrame(ss["_cd_noi"], columns=["Ràng buộc tắt thử", "Kết quả"]),
                         hide_index=True, width="stretch")


def dau_muc(number: str, title: str, subtitle: str = "", so_nut: int = 2, khoa: str = "", hep: bool = False) -> list:
    """Tiêu đề mục bên trái, ô nút bên phải (lưới 2 cột, các nút cùng cỡ) -> danh sách ô để đặt nút.
    hep=True (khung hẹp): tiêu đề trên, các nút xếp 1 hàng ngay dưới (không bị cắt chữ)."""
    if hep:
        section_header(number, title, subtitle)
        with st.container(key=f"cc_{khoa or number}"):
            return list(st.columns(so_nut))
    trai, phai = st.columns([2.2, 1], vertical_alignment="center")
    with trai:
        section_header(number, title, subtitle)
    o = []
    with phai.container(key=f"cc_{khoa or number}"):
        for _ in range((so_nut + 1) // 2):
            o.extend(st.columns(2))
    return o[:so_nut]


def ds_phong_hoc() -> list[str]:
    """Tên phòng cụ thể và loại phòng ở bảng Phòng đặc biệt (dùng cho cột Phòng của phân công)."""
    r = st.session_state.get("rooms")
    if r is None or r.empty:
        return []
    ra = [_chuoi_o(x) for x in r.get("Tên phòng", [])] + [_chuoi_o(x) for x in r.get("Loại phòng", [])]
    return list(dict.fromkeys(x for x in ra if x))


def cot_hd_tiet(lesson, cot: str) -> str:
    """Giá trị 1 cột của hoạt động ứng với tiết đã xếp (VD 'Loại phòng cần', 'Môn cụ thể')."""
    acts = st.session_state.get("activities")
    if acts is None or cot not in acts.columns:
        return ""
    khoa = (id(acts), len(acts), cot)
    bo = st.session_state.get(f"_cot_hd_cache_{cot}")
    if not bo or bo[0] != khoa:
        bo = st.session_state[f"_cot_hd_cache_{cot}"] = (khoa, {_chuoi_o(t): _chuoi_o(p) for t, p in
                                                                zip(acts["Tên hoạt động"], acts[cot])})
    if str(getattr(lesson, "activity_id", "")).endswith("::khung"):   # tiết khung không GV (lớp chờ trong khung)
        return ""
    return bo[1].get(lesson.activity_name, "")


def phong_tiet(lesson) -> str:
    """Phòng của 1 tiết đã xếp (theo cột Loại phòng cần / Phòng của hoạt động)."""
    return cot_hd_tiet(lesson, "Loại phòng cần")


def mon_lua_chon_theo_lop(pc: pd.DataFrame | None) -> pd.DataFrame:
    """Bảng xem: dòng = lớp, cột = môn lựa chọn (Môn LC 1, Môn TN1…), ô = các môn cụ thể lớp đó học (VD 'Vật lí, Tiếng anh')."""
    if pc is None or pc.empty or "Môn cụ thể" not in pc.columns:
        return pd.DataFrame()
    bang: dict = {}
    mons = []
    for _, r in pc.iterrows():
        ct, mon = _chuoi_o(r.get("Môn cụ thể")), _chuoi_o(r.get("Môn"))
        if not ct or not mon:
            continue
        mons.append(mon)
        for l in pcg.tach_lop(r.get("Lớp")):
            bang.setdefault(l, {}).setdefault(mon, [])
            if ct not in bang[l][mon]:
                bang[l][mon].append(ct)
    if not bang:
        return pd.DataFrame()
    mons = list(dict.fromkeys(sorted(mons, key=pcg.khoa_mon)))
    return pd.DataFrame([{"Lớp": l, **{m: ", ".join(bang[l].get(m, [])) for m in mons}}
                         for l in pcg.thu_tu_lop(list(bang))])


def pdf_gv_tham_so(kq, classes, ds_tid: list, ten_gv: dict) -> dict:
    """Dữ liệu in TKB giáo viên đẹp: mỗi GV 1 trang; ô = môn (đậm, màu theo môn) + lớp (+ phòng) + giờ;
    tiêu đề ghi tổ, số tiết, số buổi; chú thích lớp dạy. -> kwargs cho timetable_to_pdf_bytes."""
    lop_ten = {c.id: c.name for c in classes}
    to_cua = {}
    gv_df = st.session_state.get("teachers")
    if gv_df is not None and {"Tên giáo viên", "Tổ chuyên môn"} <= set(gv_df.columns):
        to_cua = {_chuoi_o(t): _chuoi_o(d) for t, d in zip(gv_df["Tên giáo viên"], gv_df["Tổ chuyên môn"])}
    lop_gv, bai, phu, thong, lop_day = [], [], {}, {}, {}
    for tid in ds_tid:
        ma, ten = f"gv::{tid}", ten_gv.get(tid, tid)
        ls = [l for l in kq.lessons if tid in l.teacher_ids]
        lop_gv.append(SchoolClass(id=ma, name=ten, grade=0))
        dem_lop, chung = Counter(), [0]
        for l in ls:
            bai.append(l.model_copy(update={"class_ids": [ma], "teacher_ids": [], "activity_name": ten_mon_gv(l)}))
            lops = pcg.thu_tu_lop([lop_ten.get(c, c) for c in l.class_ids])
            ph = phong_tiet(l)
            if len(lops) == 1:
                dem_lop.update(lops)
                nhan = f"Lớp {lops[0]}"
            else:
                chung[0] += 1
                khoi_ = sorted({pcg.khoi_cua(x) for x in lops if pcg.khoi_cua(x)})
                nhan = ", ".join(lops) if len(lops) <= 3 else "Khối " + ", ".join(map(str, khoi_))
            phu[(ma, l.day, l.period)] = nhan + (f" – {ph}" if ph else "")
        buoi = len({(l.day, l.period in kq_cfg_sang()) for l in ls})
        thong[ma] = " · ".join(x for x in [to_cua.get(ten, ""), f"{len({(l.day, l.period) for l in ls})} tiết/tuần",
                                         f"{buoi} buổi"] if x)
        lop_day[ma] = " · ".join([f"{l} ({n})" for l, n in sorted(dem_lop.items(), key=lambda x: pcg.khoa_lop_sx(x[0]))]
                                 + ([f"học chung nhiều lớp ({chung[0]})"] if chung[0] else []))
    return dict(lop_gv=lop_gv, bai=bai, phu_theo_o=phu, thong_tin_by_class=thong, lop_day_by_class=lop_day)


def kq_cfg_sang() -> set:
    cfg = st.session_state.get("result_config")
    return set(cfg.morning_periods) if cfg is not None else set(range(1, 6))


def ten_mon_gv(lesson) -> str:
    """Tên môn trên TKB của GV: môn chuẩn + môn cụ thể nếu là khung chạy lớp (VD 'Môn LC 1 · Vật lí')."""
    ct = mon_cu_the_tiet(lesson)
    return ten_mon_tiet(lesson) + (f" · {ct}" if ct else "")


def mon_cu_the_tiet(lesson) -> str:
    """Môn cụ thể GV dạy trong khung chạy lớp (VD 'Vật lí' của Môn LC 1)."""
    return cot_hd_tiet(lesson, "Môn cụ thể")


def tham_so_in() -> dict:
    """Thông tin in trên mẫu TKB: ngày áp dụng, GVCN từng lớp, logo trường."""
    ss = st.session_state
    gvcn = {}
    gv = ss.get("teachers")
    if gv is not None and {"Tên giáo viên", "Lớp chủ nhiệm"} <= set(gv.columns):
        for ten, lops in zip(gv["Tên giáo viên"], gv["Lớp chủ nhiệm"]):
            for l in pcg.tach_lop(lops):
                gvcn.setdefault(l, _chuoi_o(ten))
    lop_id = {c.id: c.name for c in (ss.get("result_classes") or [])}
    gvcn.update({cid: gvcn[ten] for cid, ten in lop_id.items() if ten in gvcn})
    logo = None
    if ss.get("cfg_logo"):
        try:
            logo = base64.b64decode(ss["cfg_logo"])
        except Exception:
            logo = None
    d = ss.get("tuan_bat_dau")
    return dict(ap_dung_tu=d.strftime("%d/%m/%Y") if d else "", gvcn_by_class=gvcn, logo=logo, nen=anh_nen_in(),
                phong=phong_tiet, mon_cu_the=mon_cu_the_tiet)


NEN_MAC_DINH = Path(__file__).parent / "assets" / "nen_truong.jpg"


def anh_nen_in() -> bytes | None:
    """Ảnh nền mờ in dưới thời khoá biểu: ảnh đã tải lên (cfg_nen) hoặc ảnh trường mặc định; None nếu tắt."""
    ss = st.session_state
    if not ss.get("cfg_in_nen", True):
        return None
    if ss.get("cfg_nen"):
        try:
            return base64.b64decode(ss["cfg_nen"])
        except Exception:  # noqa: BLE001
            pass
    try:
        return NEN_MAC_DINH.read_bytes()
    except OSError:
        return None


def lam_sach_bang_nhap(df: pd.DataFrame) -> pd.DataFrame:
    """Bảng đọc từ Excel: bỏ dòng trống hẳn; cột chữ (hoặc cột bỏ trống toàn bộ — pandas đọc
    thành số NaN) đổi ô trống thành "" để bảng sửa được và không lỗi khi xếp lịch."""
    df = df.dropna(how="all").reset_index(drop=True)
    for c in df.columns:
        if not pd.api.types.is_numeric_dtype(df[c]) or df[c].isna().all():  # object / str (pandas mới)
            df[c] = df[c].apply(lambda v: "" if _o_trong(v) else str(v).strip())
    return df


def ten_mon_tiet(lesson, ten_lop: dict | None = None) -> str:
    """Tên môn chuẩn của 1 tiết đã xếp (không tên GV, không tên lớp) — dùng ở mọi chỗ hiển thị / xuất file."""
    ss = st.session_state
    acts = ss.get("activities")
    khoa = (id(acts), 0 if acts is None else len(acts))
    bo = ss.get("_ma_mon_cache")
    if not bo or bo[0] != khoa:
        ma = ({_chuoi_o(t): _chuoi_o(m) for t, m in zip(acts["Tên hoạt động"], acts["Môn"])}
              if acts is not None and {"Tên hoạt động", "Môn"} <= set(acts.columns) else {})
        bo = ss["_ma_mon_cache"] = (khoa, ma)
    if ten_lop is None:
        ten_lop = {c.id: c.name for c in (ss.get("result_classes") or [])}
    return _ten_mon_nho(lesson.activity_name, tuple(ten_lop.get(x, x) for x in lesson.class_ids),
                        bo[1].get(lesson.activity_name, ""))


def _so_sang_chu(df: pd.DataFrame, cot: list[str]) -> pd.DataFrame:
    """Cột số -> chữ để bảng nhập hiện ô trống thật (bảng Streamlit vẽ số rỗng thành chữ None)."""
    df = df.copy()
    for c in cot:
        n = pd.to_numeric(df[c], errors="coerce")
        df[c] = n.map(lambda v: "" if pd.isna(v) or v == 0 else str(int(v))).astype(object)
    return df


def dong_bo_phan_cong():
    """Sinh bảng hoạt động (dùng để xếp lịch) từ 2 bảng Số tiết + Phân công giảng dạy.
    Lần đầu (dữ liệu cũ chỉ có bảng hoạt động) -> tự lập 2 bảng từ bảng hoạt động."""
    ss = st.session_state
    lop = [str(c) for c in ss.classes["Tên lớp"].dropna() if str(c).strip()] if "classes" in ss else []
    if ss.get("phan_cong") is None or ss.get("so_tiet") is None:
        ss["phan_cong"], ss["so_tiet"] = pcg.tu_hoat_dong(ss.get("activities"), lop)
    ss["so_tiet"] = pcg.can_lop(ss["so_tiet"], lop)
    ss["phan_cong"] = pcg.chuan_pc(ss["phan_cong"])
    hd, cb = pcg.tao_hoat_dong(ss["phan_cong"], ss["so_tiet"], ss.get("activities"))
    cu = ss.get("activities")
    if cu is None or not hd.reset_index(drop=True).astype(str).equals(
            cu.reindex(columns=hd.columns).reset_index(drop=True).fillna("").astype(str)):
        ss["activities"] = hd
    ss["_pc_canh_bao"] = cb


@functools.lru_cache(maxsize=8192)
def _ten_mon_nho(ten_hd: str, lop: tuple, ma_mon: str) -> str:
    return ten_mon_chuan(ten_hd, list(lop), ma_mon)


def khung_co_dinh_tiet():
    """Chọn nhanh tiết cố định cho môn lựa chọn / CLB / sinh hoạt... -> ghi vào cột 'Cố định trước'."""
    ss = st.session_state
    df = ss.activities
    if df is None or df.empty or "Tên hoạt động" not in df.columns:
        return
    if COT_CO_DINH not in df.columns:
        df = df.assign(**{COT_CO_DINH: ""})
    ten = [t for t in df["Tên hoạt động"].map(_chuoi_o) if t]
    if not ten:
        return
    hang = {t: r for t, (_, r) in zip(df["Tên hoạt động"].map(_chuoi_o), df.iterrows()) if t}
    nhieu_lop = lambda t: "," in _chuoi_o(hang[t].get("Lớp")) or bool(_chuoi_o(hang[t].get("Mã đồng bộ (CLB/tự chọn)")))
    ten = sorted(dict.fromkeys(ten), key=lambda t: (not nhieu_lop(t), t))   # môn liên lớp / CLB lên đầu
    so_ngay, so_tiet = int(ss.get("cfg_num_days", 6)), int(ss.get("cfg_periods_per_day", 5))
    o_chon = [(d, p) for d in range(1, so_ngay + 1) for p in range(1, so_tiet + 1)]
    nhan = lambda o: f"{DAY_NAMES[o[0]]} · Tiết {o[1]}"
    for tb in ss.pop("_cd_tb", []):
        st.toast(tb.lstrip("✅ "), icon="✅" if tb.startswith("✅") else "⚠️")
    @st.dialog("📌 Cố định tiết — môn lựa chọn, câu lạc bộ, sinh hoạt", width="large")
    def _dlg_co_dinh():
        st.caption("Chọn 1 hay nhiều hoạt động (VD tất cả các dòng Môn lựa chọn của khối 10), chọn Thứ – Tiết rồi bấm "
                   "Lưu. Số tiết chọn phải bằng Số tiết/tuần của hoạt động. Hoạt động nhiều lớp / có mã đồng bộ "
                   "được xếp lên đầu danh sách.")
        chon = st.multiselect("Hoạt động", ten, key="cd_hd",
                              format_func=lambda t: f"{t} · {_chuoi_o(hang[t].get('Số tiết/tuần'))} tiết")
        if chon:
            try:
                hien_tai = doc_co_dinh(hang[chon[0]].get(COT_CO_DINH))
            except Exception:
                hien_tai = []
            khoa = "cd_o_" + str(abs(hash(tuple(chon))))
            o = st.multiselect("Thứ – tiết cố định", o_chon, key=khoa, format_func=nhan,
                               default=[x for x in hien_tai if x in o_chon])
            can = {t: int(pd.to_numeric(hang[t].get("Số tiết/tuần"), errors="coerce") or 0) for t in chon}
            sai = [t for t, n in can.items() if o and n != len(o)]
            if sai:
                st.warning(f"Đang chọn {len(o)} tiết nhưng {', '.join(f'{t} cần {can[t]}' for t in sai)} tiết/tuần "
                           "(đổi số tiết ở bảng Số tiết / Phân công).")
            b1, b2 = st.columns(2)
            luu = b1.button("📌 Lưu tiết cố định", type="primary", width="stretch", disabled=bool(not o or sai))
            bo = b2.button("🧹 Bỏ cố định các hoạt động đã chọn", width="stretch")
            if luu or bo:
                moi = df.copy()
                dong = moi["Tên hoạt động"].map(_chuoi_o).isin(chon)
                moi[COT_CO_DINH] = moi[COT_CO_DINH].map(_chuoi_o)
                moi.loc[dong, COT_CO_DINH] = "" if bo else ghi_co_dinh(o)
                ss.activities = moi
                ss.pop("editor_activities", None)
                ss["_cd_tb"] = [f"✅ Đã bỏ cố định {int(dong.sum())} hoạt động." if bo else
                                f"✅ Đã cố định {int(dong.sum())} hoạt động vào {ghi_co_dinh(o)}."]
                st.rerun()
        co = df[df[COT_CO_DINH].map(_chuoi_o) != ""]
        if not co.empty:
            def _dep(v):
                try:
                    return ", ".join(nhan(x) for x in doc_co_dinh(v))
                except Exception:
                    return f"⚠️ sai định dạng: {v}"
            st.markdown(f"**Đang cố định {len(co)} hoạt động:**")
            st.dataframe(pd.DataFrame({"Hoạt động": co["Tên hoạt động"], "Lớp": co["Lớp"],
                                       "Tiết cố định": co[COT_CO_DINH].map(_dep)}),
                         hide_index=True, width="stretch", height=min(35 * len(co) + 40, 320))
    if st.button("📌 Cố định tiết…", key="mo_co_dinh", width="stretch",
                 help="Cố định giờ cho môn lựa chọn, câu lạc bộ, sinh hoạt…"):
        _dlg_co_dinh()


TEN_BANG = {"Thoi_gian_bieu": "Thời gian biểu", "To_chuyen_mon": "Tổ chuyên môn", "Giao_vien": "Giáo viên",
            "Lop_hoc": "Lớp học", "Phong_dac_biet": "Phòng đặc biệt", "So_tiet_mon": "Số tiết từng môn",
            "Phan_cong_GV": "Phân công giảng dạy", "Uu_tien_GV": "Ưu tiên giáo viên", "Hoat_dong": "Danh sách hoạt động",
            "Danh_sach_phong_thi": "Danh sách phòng thi", "Mon_thi": "Môn thi"}


def excel_io_row(state_key: str, label: str, transform=None, sau_nhap=None, cot=None):
    """Thanh công cụ gọn: 📥 Xuất Excel (tải ngay) · 📤 Nhập Excel (mở cửa sổ nổi để chọn file).
    transform: chuẩn hoá bảng vừa đọc; sau_nhap(df): việc làm thêm sau khi nhập (tuỳ chọn);
    cot: đặt nút vào các cột cho sẵn (2 cột) thay vì tạo hàng mới."""
    df_now = st.session_state[state_key]
    c1, c2 = cot if cot else st.columns([1.1, 1.1, 5])[:2]
    c1.download_button(
        "📥 Xuất Excel", data=_luoi(df_to_excel_bytes, df_now, label), file_name=f"{state_key}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
        key=f"dl_{state_key}", help="Tải bảng hiện tại về máy (Excel).", on_click="ignore")

    ten_bang = TEN_BANG.get(label, label.replace("_", " "))

    @st.dialog(f"📤 Nhập từ Excel — {ten_bang}", width="medium")
    def _dlg_nhap():
        st.markdown("- Chọn file **.xlsx** có cùng các cột như bảng (tải mẫu bằng nút 📥 Xuất Excel).\n"
                    "- *Toàn bộ bảng hiện tại sẽ được thay bằng nội dung file.*")
        uploaded = st.file_uploader("Chọn file Excel", type=["xlsx"], key=f"up_{state_key}",
                                    label_visibility="collapsed")
        if uploaded is not None:
            marker = f"{uploaded.name}:{uploaded.size}"
            if st.session_state.get(f"_imported_{state_key}") != marker:
                try:
                    new_df = lam_sach_bang_nhap(gd.doc_excel(uploaded))
                    if transform is not None:
                        new_df = transform(new_df)
                    st.session_state[state_key] = new_df
                    st.session_state[f"_imported_{state_key}"] = marker
                    st.session_state.pop(f"editor_{state_key}", None)
                    if sau_nhap is not None:
                        sau_nhap(new_df)
                    st.session_state["_tb_nhap"] = f"✅ Đã nhập {len(new_df)} dòng vào mục '{ten_bang}'."
                    st.rerun()
                except Exception as e:
                    st.error(f"Không đọc được file Excel: {e}")

    if c2.button("📤 Nhập Excel…", key=f"mo_nhap_{state_key}", width="stretch",
                 help="Mở cửa sổ chọn file Excel để thay bảng."):
        _dlg_nhap()
    tb = st.session_state.pop("_tb_nhap", None)
    if tb:
        st.toast(tb, icon="✅")


# ---------------------------------------------------------------------
# LẤY DANH SÁCH HỌC SINH & LỚP TỪ SHAREPOINT KHÁC (VD List data_nhaphoc của
# app tuyển sinh) — cấu hình mục [nguon_hoc_sinh] trong Secrets.
# ---------------------------------------------------------------------
KHONG_DUNG = "(không dùng)"
KHONG_LOC = "(không lọc)"


def _doan_cot(cot_list: list[str], mau: list[str]) -> str | None:
    """Đoán cột theo tên (bỏ dấu, chữ thường), VD mau ['lop'] khớp 'Lớp', 'Lớp học'."""
    for m in mau:
        for c in cot_list:
            if storage.khoa_cot(c).startswith(m):
                return c
    return None


def khoi_tu_ten_lop(ten: str) -> int | None:
    """'10A1' -> 10, '6.1' -> 6, '6 ESL' -> 6; không có số đầu -> None."""
    m = re.match(r"\s*(\d{1,2})", str(ten))
    return int(m.group(1)) if m and 1 <= int(m.group(1)) <= 12 else None


def chuan_nam_hoc(v) -> str:
    """'2026-2027' / '2026 – 2027' / '26-27' / 'NH 2026-2027' / '2026' -> '2026 - 2027'; không có năm -> ''."""
    so = [int(x) for x in re.findall(r"\d{2,4}", str(v or ""))]
    bon_so = [x for x in so if 2000 <= x <= 2100]  # ưu tiên năm 4 chữ số (bỏ qua 'K12', 'lớp 10'...)
    so = bon_so or [x + 2000 for x in so if x < 100]
    if not so:
        return ""
    if len(so) >= 2 and so[1] == so[0] + 1:
        return f"{so[0]} - {so[1]}"
    return f"{so[0]} - {so[0] + 1}"


def nam_hoc_hien_tai() -> str:
    """Năm học chứa 'Ngày bắt đầu áp dụng TKB' (năm học bắt đầu từ tháng 8)."""
    d = st.session_state.get("tuan_bat_dau") or date.today()
    nam = d.year if d.month >= 8 else d.year - 1
    return f"{nam} - {nam + 1}"


KHOA_NAM_HOC = "nguon_hs_nam_hoc"   # năm học đã chọn — lưu cùng cấu hình
_KHONG_CON_HOC = ("khong", "rut", "nghi", "thoi", "chuyen", "baoluu", "bohoc", "huy", "xoa", "ratruong",
                  "totnghiep")


def gia_tri_dang_hoc(gia_tri: list[str]) -> list[str]:
    """Các giá trị Trạng thái được coi là 'đang học'. Có giá trị 'Đang học' -> chỉ lấy giá trị đó;
    nếu không -> lấy TẤT CẢ trừ các giá trị không còn học (Không học tiếp, Rút hồ sơ, Nghỉ học,
    Thôi học, Chuyển trường, Bảo lưu...). VD List tuyển sinh cột 'Tình trạng hồ sơ'."""
    khoa = {v: storage.khoa_cot(v) for v in gia_tri}
    dang = [v for v, k in khoa.items() if ("danghoc" in k or "dangtheohoc" in k or k in ("active", "studying"))
            and not any(x in k.replace("danghoc", "") for x in _KHONG_CON_HOC)]
    return dang or [v for v, k in khoa.items() if not any(x in k for x in _KHONG_CON_HOC)]


def khung_nguon_hoc_sinh(khoa: str):
    """Khung (thu gọn) đọc List học sinh từ SharePoint tuyển sinh, chọn cột Lớp / Họ tên / Mã HS,
    lọc tuỳ chọn, rồi đưa vào bảng học sinh dự thi và/hoặc bổ sung bảng Lớp học."""
    for tb in st.session_state.pop(f"_{khoa}_tb", []):
        st.toast(tb.lstrip("✅⚠️ "), icon="⚠️" if tb.startswith("⚠️") else "✅")

    @st.dialog("☁️ Lấy học sinh & lớp từ SharePoint tuyển sinh", width="large")
    def _dlg_nguon_hs():
        try:
            nguon = storage.ket_noi_nguon_hoc_sinh(st.secrets)
        except storage.LoiLuuTru as e:
            st.error(str(e))
            return
        if nguon is None:
            st.info(
                "Chưa cấu hình nguồn học sinh. Thêm mục **[nguon_hoc_sinh]** vào Secrets (sp_url của 1 flow "
                "Power Automate trỏ tới site tuyển sinh, list = \"data_nhaphoc\") — xem "
                "HUONG_DAN_SHAREPOINT.md, mục *Lấy danh sách học sinh từ app tuyển sinh*."
            )
            return
        kn, ten_list = nguon
        if st.button(f"⬇️ Đọc List '{ten_list}'", key=f"{khoa}_doc"):
            try:
                with st.spinner(f"Đang đọc List '{ten_list}'..."):
                    st.session_state["_nguon_hs_df"] = kn.doc_bang_tho(ten_list)
            except (storage.LoiLuuTru, requests.RequestException) as e:
                st.error(f"Không đọc được List '{ten_list}': {e}")
        df = st.session_state.get("_nguon_hs_df")
        if df is None:
            return
        if df.empty:
            st.warning(f"List '{ten_list}' không có dòng nào.")
            return
        cot = list(df.columns)
        st.caption(f"Đã đọc {len(df)} dòng · {len(cot)} cột: {', '.join(cot)}")
        c1, c2, c3 = st.columns(3)
        mac_dinh_lop = _doan_cot(cot, ["lop", "class"]) or cot[0]
        with c1:
            cot_lop = st.selectbox("Cột LỚP", cot, index=cot.index(mac_dinh_lop), key=f"{khoa}_cot_lop")
        tuy_chon = [KHONG_DUNG] + cot
        g_ten = _doan_cot(cot, ["hovaten", "hoten", "tenhocsinh", "tenhs"])
        g_ma = _doan_cot(cot, ["mahocsinh", "mahs", "mshs", "madinhdanh", "sbd", "mssv"])
        with c2:
            cot_ten = st.selectbox("Cột HỌ TÊN", tuy_chon, index=tuy_chon.index(g_ten) if g_ten else 0,
                                   key=f"{khoa}_cot_ten")
        with c3:
            cot_ma = st.selectbox("Cột MÃ HS → SBD", tuy_chon, index=tuy_chon.index(g_ma) if g_ma else 0,
                                  key=f"{khoa}_cot_ma", help="Để (không dùng) thì SBD tự sinh khi xếp phòng thi.")
        # --- Năm học: tự tìm cột, mặc định năm học hiện tại (theo ngày bắt đầu áp dụng TKB) ---
        n1, n2 = st.columns([1, 2])
        g_nam = _doan_cot(cot, ["namhoc", "nienkhoa", "namnhaphoc", "namtuyensinh", "khoatuyensinh", "nam"])
        with n1:
            ds_cot_nam = [KHONG_LOC] + cot
            cot_nam = st.selectbox("Cột NĂM HỌC", ds_cot_nam, index=ds_cot_nam.index(g_nam) if g_nam else 0,
                                   key=f"{khoa}_cot_nam",
                                   help="Cột ghi năm học / niên khoá của học sinh trong List tuyển sinh.")
        nam_chon = ""
        if cot_nam != KHONG_LOC:
            nam_list = sorted({chuan_nam_hoc(v) for v in df[cot_nam]} - {""}, reverse=True)
            if nam_list:
                hien_tai = nam_hoc_hien_tai()
                if st.session_state.get(KHOA_NAM_HOC) not in nam_list:
                    st.session_state[KHOA_NAM_HOC] = hien_tai if hien_tai in nam_list else nam_list[0]
                with n2:
                    nam_chon = st.selectbox(
                        "Năm học", nam_list, key=KHOA_NAM_HOC,
                        help=f"Mặc định năm học hiện tại ({hien_tai}, theo ngày bắt đầu áp dụng TKB).")
                if nam_chon != hien_tai:
                    st.caption(f"⚠️ Đang chọn {nam_chon}, khác năm học hiện tại {hien_tai}.")
            else:
                with n2:
                    st.warning(f"Cột '{cot_nam}' không có giá trị năm học nào (VD 2026 - 2027).")
        # --- Trạng thái: mặc định CHỈ lấy học sinh đang học ---
        t1, t2 = st.columns([1, 2])
        g_tt = _doan_cot(cot, ["tinhtranghoso", "trangthaihoc", "tinhtranghoc", "trangthai", "tinhtrang", "status"])
        with t1:
            ds_cot_tt = [KHONG_LOC] + cot
            cot_tt = st.selectbox("Cột TRẠNG THÁI", ds_cot_tt, index=ds_cot_tt.index(g_tt) if g_tt else 0,
                                  key=f"{khoa}_cot_tt",
                                  help="Cột ghi tình trạng học sinh (Đang học / Nghỉ học / Chuyển trường...).")
        gt_tt = []
        if cot_tt != KHONG_LOC:
            ds_tt = sorted({_chuoi_o(v) for v in df[cot_tt]})
            mac_dinh_tt = gia_tri_dang_hoc(ds_tt)
            khoa_gt = f"{khoa}_gt_tt"
            if st.session_state.get(f"{khoa_gt}_cot") != cot_tt or any(
                    v not in ds_tt for v in st.session_state.get(khoa_gt, [])):
                st.session_state[khoa_gt] = mac_dinh_tt   # đổi cột / dữ liệu mới -> chọn lại 'đang học'
                st.session_state[f"{khoa_gt}_cot"] = cot_tt
            with t2:
                gt_tt = st.multiselect("Chỉ lấy học sinh có trạng thái", ds_tt, key=khoa_gt,
                                       format_func=lambda v: v or "(trống)",
                                       help="Mặc định: lấy tất cả TRỪ Không học tiếp, Rút hồ sơ, Nghỉ/Thôi học, Chuyển trường... Bỏ trống = lấy tất cả.")
            if not mac_dinh_tt:
                st.caption(f"⚠️ Cột '{cot_tt}' không có giá trị nào còn học — chọn tay trạng thái cần lấy.")
        elif _doan_cot(cot, ["trangthai", "tinhtrang"]) is None:
            st.caption("⚠️ List không có cột Trạng thái — đang lấy TẤT CẢ học sinh (kể cả đã nghỉ / chuyển đi).")
        l1, l2 = st.columns([1, 2])
        with l1:
            cot_loc = st.selectbox("Lọc thêm theo cột", [KHONG_LOC] + cot, key=f"{khoa}_cot_loc",
                                   help="Lọc thêm theo 1 cột bất kỳ (VD Hệ đào tạo, Cơ sở...).")
        gia_tri_loc = []
        if cot_loc != KHONG_LOC:
            with l2:
                gia_tri_loc = st.multiselect("Giữ các dòng có giá trị", sorted(df[cot_loc].astype(str).unique()),
                                             key=f"{khoa}_gt_loc")
        chon = df[df[cot_lop].astype(str).str.strip() != ""]
        if nam_chon:
            chon = chon[chon[cot_nam].map(chuan_nam_hoc) == nam_chon]
        if cot_tt != KHONG_LOC and gt_tt:
            chon = chon[chon[cot_tt].map(_chuoi_o).isin(gt_tt)]
        if cot_loc != KHONG_LOC and gia_tri_loc:
            chon = chon[chon[cot_loc].astype(str).isin(gia_tri_loc)]
        # --- Học sinh bị nhập TRÙNG trong List (cùng mã HS, hoặc cùng họ tên + ngày sinh + lớp) ---
        g_ns = _doan_cot(cot, ["ngaysinh", "ngaythangnamsinh", "dob"])
        if cot_ma != KHONG_DUNG:
            khoa_trung = chon[cot_ma].map(lambda v: storage.khoa_cot(_chuoi_o(v)))
            khoa_trung = khoa_trung.where(khoa_trung != "")   # mã trống -> không tính trùng
        elif cot_ten != KHONG_DUNG:
            khoa_trung = (chon[cot_ten].map(lambda v: storage.khoa_cot(_chuoi_o(v))) + "|"
                          + (chon[g_ns].map(_chuoi_o) if g_ns else "") + "|"
                          + chon[cot_lop].map(lambda v: storage.khoa_cot(_chuoi_o(v))))
        else:
            khoa_trung = None
        if khoa_trung is not None:
            trung = khoa_trung.notna() & khoa_trung.duplicated(keep=False)
            if trung.any():
                so_du = int(trung.sum() - khoa_trung[trung].nunique())
                theo = (f"cùng {cot_ma}" if cot_ma != KHONG_DUNG
                        else "cùng họ tên" + (f", {g_ns}" if g_ns else "") + " và lớp")
                with st.expander(f"⚠️ {so_du} dòng bị nhập TRÙNG trong List ({theo})", expanded=True):
                    hien = [c for c in (cot_ma, cot_ten, g_ns, cot_lop, cot_tt, cot_nam)
                            if c and c not in (KHONG_DUNG, KHONG_LOC)]
                    st.dataframe(chon[trung].sort_values(by=hien[0])[list(dict.fromkeys(hien))],
                                 hide_index=True, width="stretch")
                    if st.checkbox("Bỏ các dòng trùng (giữ 1 dòng cho mỗi học sinh)", value=True,
                                   key=f"{khoa}_bo_trung"):
                        chon = chon[~(khoa_trung.notna() & khoa_trung.duplicated(keep="first"))]
        if cot_tt != KHONG_LOC:
            dem_tt = df[df[cot_lop].astype(str).str.strip() != ""]
            if nam_chon:
                dem_tt = dem_tt[dem_tt[cot_nam].map(chuan_nam_hoc) == nam_chon]
            dem_tt = dem_tt[cot_tt].map(lambda v: _chuoi_o(v) or "(trống)").value_counts()
            st.caption("Số dòng theo trạng thái (có lớp" + (f", năm học {nam_chon}" if nam_chon else "") + "): "
                       + " · ".join(f"{k}: {v}" for k, v in dem_tt.items()))
        so_lop = chon[cot_lop].astype(str).str.strip().value_counts()
        st.markdown(f"**{len(chon)} học sinh · {len(so_lop)} lớp**"
                    + (f" năm học **{nam_chon}**" if nam_chon else "")
                    + (f" · trạng thái **{', '.join(v or '(trống)' for v in gt_tt)}**" if gt_tt else "")
                    + " sau khi lọc (bỏ dòng không có lớp).")
        if len(so_lop):
            st.dataframe(
                pd.DataFrame({"Lớp": so_lop.index, "Số học sinh": so_lop.values}).sort_values(
                    "Lớp", key=lambda s: s.map(lambda v: (khoi_tu_ten_lop(v) or 99, v))),
                hide_index=True, width="stretch", height=min(35 * len(so_lop) + 40, 300),
            )
        b1, b2 = st.columns(2)
        with b1:
            dua_hs = st.button("📋 Đưa vào danh sách học sinh dự thi (thay bảng)", key=f"{khoa}_dua_hs",
                               width="stretch", disabled=chon.empty)
        with b2:
            dua_lop = st.button("🏫 Bổ sung lớp mới vào bảng Lớp học", key=f"{khoa}_dua_lop",
                                width="stretch", disabled=chon.empty)
        if dua_hs:
            st.session_state.exam_students = pd.DataFrame({
                er.COT_SBD: chon[cot_ma].map(_chuoi_o) if cot_ma != KHONG_DUNG else "",
                er.COT_HO_TEN: chon[cot_ten].map(_chuoi_o) if cot_ten != KHONG_DUNG else "",
                er.COT_LOP: chon[cot_lop].map(_chuoi_o),
                er.COT_MON: "",
            }, columns=er.COT_CHUAN).reset_index(drop=True)
            st.session_state.pop("editor_exam_students", None)
            st.session_state.exam_results = {}
            st.session_state[f"_{khoa}_tb"] = [
                f"✅ Đã đưa {len(chon)} học sinh từ List '{ten_list}' vào danh sách học sinh dự thi. Cột Môn "
                "thi để trống = thi theo 'Lớp áp dụng' ở bảng Môn thi (hoặc điền môn cho từng học sinh)."]
            st.rerun()
        if dua_lop:
            bang = chuan_hoa_bang_lop(st.session_state.classes)
            da_co = {str(t).strip() for t in bang["Tên lớp"].dropna()}
            moi, loi = [], []
            for ten in sorted(set(chon[cot_lop].map(_chuoi_o)) - da_co - {""},
                              key=lambda v: (khoi_tu_ten_lop(v) or 99, v)):
                k = khoi_tu_ten_lop(ten)
                if k is None:
                    loi.append(ten)
                    continue
                moi.append({"Tên lớp": ten, "Khối": k, "Phân hệ": _doan_phan_he(ten), "Nhóm thứ tự": 1})
            if moi:
                st.session_state.classes = pd.concat([bang, pd.DataFrame(moi)], ignore_index=True)
                st.session_state.pop("editor_classes", None)
            tb = [f"✅ Đã thêm {len(moi)} lớp mới: {', '.join(m['Tên lớp'] for m in moi)}." if moi
                  else "✅ Bảng Lớp học đã có đủ các lớp — không thêm lớp nào."]
            if loi:
                tb.append(f"⚠️ Không đoán được khối của: {', '.join(loi)} — thêm tay vào bảng Lớp học.")
            st.session_state[f"_{khoa}_tb"] = tb
            st.rerun()
    if st.button("☁️ Lấy từ SharePoint…", key=f"mo_nguon_hs_{khoa}", width="stretch",
                 help="Lấy danh sách học sinh & lớp từ SharePoint tuyển sinh"):
        _dlg_nguon_hs()


# ---------------------------------------------------------------------
# THỜI GIAN BIỂU THEO TỪNG KHỐI, TỪNG NGÀY
# Bảng st.session_state.grade_times: Khối | Thứ | Tiết | Giờ bắt đầu | Giờ kết thúc
#   - Thứ = "Tất cả các ngày": áp dụng cho mọi ngày của khối đó, TRỪ những
#     ngày đã khai báo riêng (dòng Thứ cụ thể luôn được ưu tiên).
#   - Tiết = 0: khối đó NGHỈ cả ngày hôm đó.
#   - Khối nào có khai báo thì ngày đó CHỈ được xếp vào đúng các tiết đã khai
#     báo (ràng buộc thật cho bộ giải). Khối không khai báo dòng nào thì học
#     đủ "Số tiết/ngày tối đa", nhãn hiển thị mặc định là 'Tiết N'.
# ---------------------------------------------------------------------
THU_TAT_CA = "Tất cả các ngày"
DAY_OPTIONS = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6", "Thứ 7", "CN"]
NAME_TO_DAY = {v: k for k, v in DAY_NAMES.items()}
GRADE_TIME_COLUMNS = ["Khối", "Thứ", "Tiết", "Giờ bắt đầu", "Giờ kết thúc"]


def _o_trong(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("", "nan", "none", "nat")


def _chuoi_o(v) -> str:
    """Giá trị 1 ô bảng -> chuỗi đã bỏ khoảng trắng; ô trống / NaN -> ""."""
    return "" if _o_trong(v) else str(v).strip()


def khoa_khoi(v):
    """Giá trị cột 'Khối' của thời gian biểu -> số khối (int) hoặc tên nhóm giờ học (str), None nếu trống."""
    if _o_trong(v):
        return None
    so = pd.to_numeric(v, errors="coerce")
    if pd.notna(so) and float(so).is_integer():
        return int(so)
    return " ".join(str(v).split())


def khoa_gio_lop(c):
    """Khoá tra thời gian biểu của 1 lớp: nhóm giờ học (nếu có) hoặc số khối."""
    return getattr(c, "time_group", None) or c.grade


def ten_khoa_khoi(k) -> str:
    return f"Khối {k}" if isinstance(k, int) else f"Nhóm {k}"


def _thu_tu_khoa(k):
    return (0, k, "") if isinstance(k, int) else (1, 0, str(k))


COT_LOP = ["Tên lớp", "Khối", "Phân hệ", "Nhóm thứ tự"]
PHAN_HE = ["IEP", "ESL"]


def _doan_phan_he(*gia_tri) -> str:
    """'ESL' nếu 1 trong các giá trị có chữ ESL (VD Nhóm giờ học '6 ESL', tên lớp '6 ESL'), ngược lại 'IEP'."""
    for v in gia_tri:
        k = storage.khoa_cot(_chuoi_o(v))
        if "esl" in k:
            return "ESL"
        if "iep" in k:
            return "IEP"
    return "IEP"


def chuan_hoa_bang_lop(df: pd.DataFrame) -> pd.DataFrame:
    """Bảng lớp: cột Phân hệ (IEP / ESL, mặc định IEP). Bảng cũ có cột 'Nhóm giờ học' -> tự đổi sang Phân hệ."""
    df = df.copy()
    cu = df["Nhóm giờ học"] if "Nhóm giờ học" in df.columns else pd.Series([""] * len(df), index=df.index)
    ph = df["Phân hệ"] if "Phân hệ" in df.columns else pd.Series([""] * len(df), index=df.index)
    ten = df["Tên lớp"] if "Tên lớp" in df.columns else pd.Series([""] * len(df), index=df.index)
    df["Phân hệ"] = [p_.upper() if _chuoi_o(p_).upper() in PHAN_HE else _doan_phan_he(c_, t_)
                     for p_, c_, t_ in zip(ph.map(_chuoi_o), cu, ten)]
    df = df.drop(columns=["Nhóm giờ học"], errors="ignore")
    return df[[c for c in COT_LOP if c in df.columns] + [c for c in df.columns if c not in COT_LOP]]


def chuan_hoa_bang_gio(df: pd.DataFrame) -> pd.DataFrame:
    """Đảm bảo bảng giờ học có đủ cột (tương thích file Excel cũ chưa có cột
    'Thứ' — khi đó coi như áp dụng cho tất cả các ngày)."""
    df = df.copy() if df is not None else pd.DataFrame(columns=GRADE_TIME_COLUMNS)
    if "Thứ" not in df.columns:
        df.insert(1 if "Khối" in df.columns else 0, "Thứ", THU_TAT_CA)
    for col in GRADE_TIME_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df["Thứ"] = df["Thứ"].apply(lambda v: THU_TAT_CA if _o_trong(v) else str(v).strip())
    df["Khối"] = df["Khối"].apply(lambda v: "" if khoa_khoi(v) is None else str(khoa_khoi(v)))
    for col in ("Giờ bắt đầu", "Giờ kết thúc"):
        df[col] = df[col].apply(lambda v: "" if _o_trong(v) else str(v).strip()[:5])
    return df[GRADE_TIME_COLUMNS + [c for c in df.columns if c not in GRADE_TIME_COLUMNS]]


def lich_hoc_theo_khoi_ngay(df: pd.DataFrame, days: list[int]):
    """Đọc bảng giờ học -> ({(khoi, day): {tiet: "07:15–08:00" | ""}}, errors).
    khoi = số khối (int) hoặc tên nhóm giờ học (str, VD "6 ESL").
    Có key (khoi, day) nghĩa là khối đó ngày đó CHỈ học các tiết trong dict
    (dict rỗng = nghỉ cả ngày)."""
    errors: list[str] = []
    rieng: dict[tuple[int, int], dict[int, str]] = {}
    chung: dict[int, dict[int, str]] = {}
    if df is None or df.empty:
        return {}, errors
    df = chuan_hoa_bang_gio(df)
    for i, row in df.iterrows():
        khoi = khoa_khoi(row["Khối"])
        tiet = pd.to_numeric(row["Tiết"], errors="coerce")
        if khoi is None and pd.isna(tiet):
            continue  # dòng trống
        if khoi is None or pd.isna(tiet):
            errors.append(f"Thời gian biểu dòng {i + 1}: thiếu Khối hoặc Tiết.")
            continue
        tiet = int(tiet)
        bd, kt = row["Giờ bắt đầu"], row["Giờ kết thúc"]
        gio = f"{bd}–{kt}" if bd and kt else bd
        thu = row["Thứ"]
        if thu == THU_TAT_CA:
            dich = chung.setdefault(khoi, {})
        elif thu in NAME_TO_DAY:
            d = NAME_TO_DAY[thu]
            if d not in days:
                continue  # ngày không nằm trong số ngày học/tuần đã chọn
            dich = rieng.setdefault((khoi, d), {})
        else:
            errors.append(f"Thời gian biểu dòng {i + 1}: giá trị Thứ '{thu}' không hợp lệ.")
            continue
        if tiet > 0:
            dich[tiet] = gio

    lich = dict(rieng)
    for khoi, tiet_dict in chung.items():
        for d in days:
            lich.setdefault((khoi, d), dict(tiet_dict))
    return lich, errors


def _phut(hhmm: str) -> int | None:
    m = re.match(r"\s*(\d{1,2}):(\d{2})", str(hhmm or ""))
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None


def nhom_thoi_gian_bieu(lich: dict, days: list[int]) -> list[dict]:
    """Gom các khối / nhóm có CÙNG giờ học cả tuần thành 1 nhóm (giống thông báo: '6 IEP, khối 7, 8, 9').
    -> [{"nhan", "khoa": [...], "mau": {tiết: giờ} (ngày phổ biến nhất), "ngoai_le": {ngày: {tiết: giờ}}}]."""
    khoa = sorted({k for k, _ in lich}, key=_thu_tu_khoa)
    theo_chu_ky = {}
    for k in khoa:
        chu_ky = tuple(tuple(sorted((lich.get((k, d)) or {}).items())) for d in days)
        theo_chu_ky.setdefault(chu_ky, []).append(k)
    co_esl = {k.split()[0] for k in khoa if isinstance(k, str) and k.upper().endswith("ESL")}
    ra = []
    for chu_ky, ds in theo_chu_ky.items():
        dem = Counter(chu_ky)
        mau = dict(dem.most_common(1)[0][0])
        ngoai_le = {d: dict(c) for d, c in zip(days, chu_ky) if c != dem.most_common(1)[0][0]}
        so = [k for k in ds if isinstance(k, int)]
        chu = [k for k in ds if not isinstance(k, int)]
        nhan = []
        if so:
            nhan.append("Khối " + " · ".join(f"{k} IEP" if str(k) in co_esl else str(k) for k in so))
        nhan += [f"Lớp {k}" if re.match(r"^\d+[.A-Za-z]", str(k)) and not str(k).upper().endswith(("ESL", "IEP")) else str(k)
                 for k in chu]
        ra.append({"nhan": " · ".join(nhan), "khoa": ds, "mau": mau, "ngoai_le": ngoai_le})
    return sorted(ra, key=lambda n: _thu_tu_khoa(n["khoa"][0]))


def bang_tgb_mau_html(nhom: dict, so_tiet_sang: int, days: list[int] | None = None) -> str:
    """Bảng giờ học THEO TỪNG NGÀY: cột = Thứ, dòng = Tiết; giữa 2 tiết là dòng ra chơi / nghỉ giữa tiết
    của từng ngày. Ngày có giờ sáng khác ngày thường (VD học 5 tiết sáng) được tô màu."""
    days = days or sorted(nhom.get("ngay") or [])
    theo_ngay = {d: (nhom["ngoai_le"].get(d, nhom["mau"]) if d in nhom["ngoai_le"] else nhom["mau"]) for d in days}
    if not any(theo_ngay.values()):
        return "<div class='tgb-mau'><table><tbody><tr><td><i>Nghỉ cả tuần</i></td></tr></tbody></table></div>"

    def _gio(g):
        bd, _, kt = str(g).partition("–")
        return bd.strip(), kt.strip()

    sang_ngay = {d: tuple(sorted((p, g) for p, g in t.items() if p <= so_tiet_sang)) for d, t in theo_ngay.items()}
    pho_bien = Counter(v for v in sang_ngay.values() if v).most_common(1)
    sang_chuan = pho_bien[0][0] if pho_bien else ()
    khac = {d for d, v in sang_ngay.items() if v and v != sang_chuan}

    def _lop(d):
        return " class='khac'" if d in khac else ""

    dau = "".join(
        f"<th{_lop(d)}>{DAY_NAMES.get(d, d)}<span>"
        + (f"{sum(1 for p in theo_ngay[d] if p <= so_tiet_sang)} tiết sáng" if theo_ngay[d] else "nghỉ")
        + "</span></th>" for d in days)
    h = [f"<thead><tr><th>Tiết</th>{dau}</tr></thead><tbody>"]

    def _buoi(ten, chon, dau_so):
        ps = sorted({p for t in theo_ngay.values() for p in t if chon(p)})
        if not ps:
            return
        h.append(f"<tr class='buoi'><td colspan='{len(days) + 1}'>{ten}</td></tr>")
        for i, p in enumerate(ps):
            if i:   # dòng nghỉ giữa tiết trước và tiết này, từng ngày
                o, co = [], False
                for d in days:
                    t = theo_ngay[d]
                    if ps[i - 1] in t and p in t:
                        kt, bd = _gio(t[ps[i - 1]])[1], _gio(t[p])[0]
                        n = (_phut(bd) or 0) - (_phut(kt) or 0)
                        if n > 0:
                            co = True
                            o.append(f"<td{_lop(d)}><i class='{'rc' if n >= 15 else ''}'>"
                                     f"{'Ra chơi' if n >= 15 else 'Nghỉ'} {n}′</i></td>")
                            continue
                    o.append(f"<td{_lop(d)}></td>")
                if co:
                    h.append(f"<tr class='nghi'><td></td>{''.join(o)}</tr>")
            o = []
            for d in days:
                g = theo_ngay[d].get(p)
                if g:
                    bd, kt = _gio(g)
                    o.append(f"<td{_lop(d)}>{bd}<b>–</b>{kt}</td>" if kt else f"<td{_lop(d)}>{bd}</td>")
                else:
                    o.append(f"<td class='trong{' khac' if d in khac else ''}'>—</td>")
            h.append(f"<tr><td>Tiết {p - dau_so + 1}" + (f" <span>({p})</span>" if dau_so > 1 else "")
                     + f"</td>{''.join(o)}</tr>")

    _buoi("☀ Buổi sáng", lambda p: p <= so_tiet_sang, 1)
    _buoi("☾ Buổi chiều", lambda p: p > so_tiet_sang, so_tiet_sang + 1)
    h.append("</tbody>")
    chu = ""
    if khac:
        chu = ("<div class='tgb-luu-y'>Cột tô màu: ngày có giờ buổi sáng khác các ngày còn lại "
               "(VD ngày học 5 tiết sáng dùng giờ khối 12).</div>")
    return f"<div class='tgb-mau tgb-ngay'><table>{''.join(h)}</table>{chu}</div>"


def tao_bang_gio_tu_dong(
    khoi_list, thu_list, so_tiet_sang: int, gio_sang, so_tiet_chieu: int, gio_chieu,
    tiet_dau_chieu: int, thoi_luong: int, nghi_giua_tiet: int, ra_choi_sau: int, ra_choi_phut: int,
) -> list[dict]:
    """Sinh các dòng thời gian biểu cho mọi cặp (khối, thứ) đã chọn. Tiết buổi
    chiều được đánh số từ `tiet_dau_chieu` (= số tiết buổi sáng của toàn
    trường + 1) để khớp với số tiết chung mà bộ giải dùng."""
    def _sinh(so_tiet, bat_dau, tiet_dau):
        rows, t = [], datetime.combine(date.today(), bat_dau)
        for k in range(so_tiet):
            ket_thuc = t + timedelta(minutes=thoi_luong)
            rows.append((tiet_dau + k, t.strftime("%H:%M"), ket_thuc.strftime("%H:%M")))
            nghi = ra_choi_phut if (ra_choi_sau and k + 1 == ra_choi_sau) else nghi_giua_tiet
            t = ket_thuc + timedelta(minutes=nghi)
        return rows

    tiet_trong_ngay = _sinh(so_tiet_sang, gio_sang, 1) + _sinh(so_tiet_chieu, gio_chieu, tiet_dau_chieu)
    out = []
    for khoi in khoi_list:
        for thu in thu_list:
            if not tiet_trong_ngay:
                out.append({"Khối": str(khoa_khoi(khoi)), "Thứ": thu, "Tiết": 0,
                            "Giờ bắt đầu": "Nghỉ", "Giờ kết thúc": ""})
            for tiet, bd, kt in tiet_trong_ngay:
                out.append({"Khối": str(khoa_khoi(khoi)), "Thứ": thu, "Tiết": tiet,
                            "Giờ bắt đầu": bd, "Giờ kết thúc": kt})
    return out


def ve_so_do_tn_html(trang_phong: dict, so_cot: int, hien_ten: bool = False) -> str:
    """Sơ đồ chỗ ngồi 1 phòng thi tốt nghiệp (theo SBD) — mỗi ô CHỈ ghi số báo danh."""
    hang_html = []
    for hang in tn.luoi_cho_ngoi(trang_phong["hs"], so_cot):
        o_html = [('<div class="seat empty"></div>' if o is None else
                   f'<div class="seat filled"><div class="seat-sbd">{html.escape(str(o[0]))}</div></div>')
                  for o in hang]
        hang_html.append(f'<div class="seat-row">{"".join(o_html)}</div>')
    return ('<div class="seating-chart"><div class="board-label">BẢNG · BÀN GIÁM THỊ</div>'
            + "".join(hang_html) + "</div>")


def _xem_phong_tn(kq: dict, trang: list[dict], khoa: str):
    """Chọn 1 phòng: tab Danh sách + tab Sơ đồ chỗ ngồi; '(tất cả)': danh sách toàn bộ."""
    ss = st.session_state
    hs = kq["hoc_sinh"].rename(columns={"Môn 1": "Môn 1 (ca 1)", "Môn 2": "Môn 2 (ca 2)"})
    phong = kq["phong"]
    p_chon = st.selectbox("Xem phòng", ["(tất cả)"] + phong["Phòng"].tolist(), key=khoa)
    if p_chon == "(tất cả)":
        st.dataframe(hs, width="stretch", hide_index=True, height=360)
        st.caption("Chọn 1 phòng để xem sơ đồ chỗ ngồi.")
        return
    t_ds, t_sd = st.tabs(["📋 Danh sách", "🪑 Sơ đồ chỗ ngồi"])
    with t_ds:
        st.dataframe(hs[hs["Phòng"] == p_chon], width="stretch", hide_index=True, height=360)
    with t_sd:
        tp = next((t for t in trang if t["phong"] == p_chon), None)
        if tp:
            st.markdown(ve_so_do_tn_html(tp, int(ss.get("tn_so_cot", 4))),
                        unsafe_allow_html=True)
            st.caption("Xếp theo số báo danh, trái → phải, hàng gần bảng trước. Đổi số dãy bàn ở "
                       "bước ②; in ở bước ⑤.")


def ngay_dau_tuan_mac_dinh() -> date:
    """Thứ 2 của tuần hiện tại (hoặc hôm nay nếu hôm nay là Thứ 2)."""
    today = date.today()
    return today - timedelta(days=today.weekday())


def nhan_ngay_thuc_te(d: int, ngay_thu2: date) -> str:
    """VD d=1 (Thứ 2), ngay_thu2=09/09 -> 'Thứ 2 (09/09)'."""
    ten = DAY_NAMES.get(d, f"Ngày {d}")
    thuc_te = ngay_thu2 + timedelta(days=d - 1)
    return f"{ten} ({thuc_te.strftime('%d/%m')})"


def buoi_cua_tiet(p: int, config) -> str:
    if p in config.morning_periods:
        return "morning"
    if p in config.afternoon_periods:
        return "afternoon"
    return "other"


def thu_tu_tiet_co_ngan_buoi(config) -> list:
    """Trả về danh sách các 'dòng' để hiển thị: số tiết (int) hoặc chuỗi
    nhãn phân cách buổi (str) chèn giữa buổi sáng và buổi chiều."""
    periods = list(range(1, config.periods_per_day + 1))
    morning = [p for p in periods if buoi_cua_tiet(p, config) == "morning"]
    afternoon = [p for p in periods if buoi_cua_tiet(p, config) == "afternoon"]
    other = [p for p in periods if buoi_cua_tiet(p, config) == "other"]
    rows = []
    if morning:
        rows.append("☀️ BUỔI SÁNG")
        rows.extend(morning)
    if afternoon:
        rows.append("🌙 BUỔI CHIỀU")
        rows.extend(afternoon)
    if other:
        rows.extend(other)
    return rows


# ---------------------------------------------------------------------
# Bảng giáo viên: thêm Email (để gắn tài khoản đăng nhập), Lớp chủ nhiệm, Quyền
# ---------------------------------------------------------------------
COT_GIAO_VIEN = ["Tên giáo viên", "Tổ chuyên môn", "Email", "Lớp chủ nhiệm", "Quyền"]


def chuan_hoa_bang_gv(df: pd.DataFrame) -> pd.DataFrame:
    """Thêm các cột mới nếu bảng cũ / file Excel cũ chưa có."""
    df = df.copy()
    for c in COT_GIAO_VIEN:
        if c not in df.columns:
            df[c] = "user" if c == "Quyền" else ""
    df["Quyền"] = df["Quyền"].apply(lambda v: str(v).strip().lower() if str(v).strip().lower() in auth.VAI_TRO
                                    else "user")
    df["Email"] = df["Email"].apply(lambda v: "" if _o_trong(v) else str(v).strip().lower())
    return df[COT_GIAO_VIEN + [c for c in df.columns if c not in COT_GIAO_VIEN]]


def gv_theo_email(teachers_df: pd.DataFrame | None) -> dict[str, dict]:
    """{email: {"ten", "quyen", "lop_cn"}} từ bảng Giáo viên."""
    if teachers_df is None or teachers_df.empty or "Email" not in teachers_df.columns:
        return {}
    ket_qua = {}
    for _, r in teachers_df.iterrows():
        email = "" if _o_trong(r.get("Email")) else str(r["Email"]).strip().lower()
        ten = "" if _o_trong(r.get("Tên giáo viên")) else str(r["Tên giáo viên"]).strip()
        if email and ten:
            ket_qua[email] = {
                "ten": ten,
                "quyen": (str(r.get("Quyền", "")).strip().lower()
                          if str(r.get("Quyền", "")).strip().lower() in auth.VAI_TRO else "user"),
                "lop_cn": "" if _o_trong(r.get("Lớp chủ nhiệm")) else str(r["Lớp chủ nhiệm"]).strip(),
            }
    return ket_qua


def luoi_tkb(result, classes, config, loc, noi_dung, grade_times_df, tuan_bat_dau):
    """Lưới thời khoá biểu (dòng = tiết, cột = ngày thực tế) cho các tiết thoả
    `loc(lesson)`; ô ghi `noi_dung(lesson)` kèm giờ học của khối lớp đó.
    -> (DataFrame, {(ngày, tiết): giờ})."""
    khoi_cua = {c.id: khoa_gio_lop(c) for c in classes}
    lich, _ = lich_hoc_theo_khoi_ngay(grade_times_df, config.days)
    cot = {d: nhan_ngay_thuc_te(d, tuan_bat_dau) for d in config.days}
    dong = [x if isinstance(x, str) else f"Tiết {x}" for x in thu_tu_tiet_co_ngan_buoi(config)]
    luoi = pd.DataFrame("", index=dong, columns=list(cot.values()))
    gio_o = {}
    for l in result.lessons:
        if not loc(l):
            continue
        khoi = khoi_cua.get(l.class_ids[0]) if l.class_ids else None
        gio = (lich.get((khoi, l.day)) or {}).get(l.period, "")
        r, c = f"Tiết {l.period}", cot.get(l.day)
        if r in luoi.index and c in luoi.columns:
            chu = noi_dung(l) + (f" · {gio}" if gio else "")
            if chu not in str(luoi.loc[r, c]).split(" / "):   # môn chạy lớp: nhiều GV cùng giờ -> ghi 1 lần
                luoi.loc[r, c] = f"{luoi.loc[r, c]} / {chu}" if luoi.loc[r, c] else chu
        if gio:
            gio_o[(l.day, l.period)] = gio
    return luoi, gio_o


def _tach_mon_phu(chu: str) -> tuple[str, str | None]:
    """'Toán 10A1 — 10A1' -> ('Toán 10A1', '10A1'); 'Tiếng Anh (10A1) (Mr. John (GVNN))'
    -> ('Tiếng Anh (10A1)', 'Mr. John (GVNN)') — lấy cặp ngoặc CUỐI làm phần phụ."""
    if " — " in chu:
        ten, phu = chu.split(" — ", 1)
        return ten, phu
    if chu.endswith(")"):
        sau = 0
        for i in range(len(chu) - 1, -1, -1):
            sau += {")": 1, "(": -1}.get(chu[i], 0)
            if sau == 0:
                if i > 0 and chu[i - 1] == " ":
                    return chu[:i - 1], chu[i + 1:-1]
                break
    return chu, None


def bang_tkb_html(luoi: pd.DataFrame) -> str:
    """Vẽ lưới thời khoá biểu thành bảng HTML: chữ tự xuống dòng, tên môn in đậm,
    giáo viên / lớp và giờ học in nhỏ bên dưới, ô không học tô xám."""
    def _o(v: str) -> str:
        if not v:
            return '<td class="tkb-trong"></td>'
        if v.startswith("✕"):
            return '<td class="tkb-nghi">không học</td>'
        if v.startswith("🕘"):
            return f'<td class="tkb-chi-gio">{html.escape(v[1:].strip())}</td>'
        phan = []
        for muc in v.split(" / "):
            chinh, _, gio = muc.partition(" · ")
            ten, phu = _tach_mon_phu(chinh)
            phan.append(
                f'<div class="tkb-mon">{html.escape(ten)}</div>'
                + (f'<div class="tkb-phu">{html.escape(phu)}</div>' if phu else "")
                + (f'<div class="tkb-gio">{html.escape(gio)}</div>' if gio else "")
            )
        return '<td class="tkb-tiet">' + '<hr class="tkb-ngan">'.join(phan) + "</td>"

    dau = "".join(f"<th>{html.escape(str(c))}</th>" for c in luoi.columns)
    dong = []
    for chi_so, hang in luoi.iterrows():
        nhan = str(chi_so)
        if nhan.startswith(("☀️", "🌙")):
            dong.append(f'<tr class="tkb-buoi"><td colspan="{len(luoi.columns) + 1}">{html.escape(nhan)}</td></tr>')
            continue
        tiet, _, gio = nhan.partition(" (")
        nhan_html = html.escape(tiet) + (f'<div class="tkb-gio">{html.escape(gio.rstrip(")"))}</div>' if gio else "")
        dong.append(f'<tr><th class="tkb-nhan">{nhan_html}</th>'
                    + "".join(_o(str(v or "")) for v in hang) + "</tr>")
    return (f'<div class="tkb-khung"><table class="tkb"><thead><tr><th class="tkb-goc">Tiết</th>{dau}</tr></thead>'
            f'<tbody>{"".join(dong)}</tbody></table></div>')


def _excel_nhieu_sheet(bang: dict[str, pd.DataFrame]) -> bytes:
    """Nhiều bảng -> 1 file Excel, mỗi bảng 1 sheet (tên sheet hợp lệ, không trùng)."""
    buf, da_dung = io.BytesIO(), set()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for ten, df in bang.items():
            goc = re.sub(r"[\[\]:*?/\\]", "_", str(ten))[:28] or "Sheet"
            ten_sheet, i = goc, 1
            while ten_sheet.lower() in da_dung:
                i += 1
                ten_sheet = f"{goc[:26]}_{i}"
            da_dung.add(ten_sheet.lower())
            df.to_excel(writer, sheet_name=ten_sheet)
    return buf.getvalue()


def tao_tep_dang_teams(ss, ten_truong: str, moc) -> tuple[list[tuple[str, bytes]], list[str]]:
    """Tạo các tệp đăng Teams từ dữ liệu trong phiên: TKB các lớp (PDF + Excel),
    TKB từng giáo viên (PDF + Excel), lịch coi thi (Excel). -> (tệp, ghi chú)."""
    tep, ghi_chu = [], []
    hau_to = moc.strftime("%Y-%m-%d_%Hh%M")
    kq, cfg = ss.get("result"), ss.get("result_config")
    classes = ss.get("result_classes") or []
    if kq is not None and kq.status not in ("INFEASIBLE", "ERROR") and cfg is not None:
        gt, tuan = ss.get("grade_times"), ss["tuan_bat_dau"]
        ngay = {d: nhan_ngay_thuc_te(d, tuan) for d in cfg.days}
        ten_gv = {slugify(n, "gv_"): n for n in ss["teachers"]["Tên giáo viên"].dropna().astype(str) if n.strip()}
        lop_ten = {c.id: c.name for c in classes}
        ds_gv = lambda l: ", ".join(ten_gv.get(t, t) for t in l.teacher_ids)
        ds_lop = lambda l: ", ".join(lop_ten.get(c, c) for c in l.class_ids)

        gio_lop, sheet_lop = {}, {}
        for c in classes:
            luoi, gio = luoi_tkb(kq, classes, cfg, lambda l, cid=c.id: cid in l.class_ids,
                                 lambda l: f"{ten_mon_tiet(l)} ({ds_gv(l)})", gt, tuan)
            gio_lop[c.id], sheet_lop[c.name] = gio, luoi
        tep.append((f"TKB_Lop_{hau_to}.pdf", timetable_to_pdf_bytes(
            classes, cfg, kq.lessons, ngay, ten_gv, school_name=ten_truong, cell_times_by_class=gio_lop,
            ten_mon=ten_mon_tiet, **tham_so_in())))
        tep.append((f"TKB_Lop_{hau_to}.xlsx", _excel_nhieu_sheet(sheet_lop)))

        gio_gv, sheet_gv = {}, {}
        ds_tid = sorted({t for l in kq.lessons for t in l.teacher_ids}, key=lambda t: pcg.khoa_gv(ten_gv.get(t, t)))
        for tid in ds_tid:
            ma, ten = f"gv::{tid}", ten_gv.get(tid, tid)
            luoi, gio = luoi_tkb(kq, classes, cfg, lambda l, t=tid: t in l.teacher_ids,
                                 lambda l: f"{ten_mon_gv(l)} — {ds_lop(l)}", gt, tuan)
            gio_gv[ma], sheet_gv[ten] = gio, luoi
        if ds_tid:
            ts_ = pdf_gv_tham_so(kq, classes, ds_tid, ten_gv)
            tep.append((f"TKB_GiaoVien_{hau_to}.pdf", timetable_to_pdf_bytes(
                ts_["lop_gv"], cfg, ts_["bai"], ngay, {}, school_name=ten_truong, cell_times_by_class=gio_gv,
                tien_to_tieu_de="Thời khoá biểu GV", phu_theo_o=ts_["phu_theo_o"],
                thong_tin_by_class=ts_["thong_tin_by_class"], lop_day_by_class=ts_["lop_day_by_class"],
                **tham_so_in())))
            tep.append((f"TKB_GiaoVien_{hau_to}.xlsx", _excel_nhieu_sheet(sheet_gv)))
    else:
        ghi_chu.append("Chưa có thời khoá biểu xếp thành công — không đăng tệp thời khoá biểu.")
    ct = ss.get("exam_proctors")
    if ct is not None and not ct.empty:
        tep.append((f"Lich_coi_thi_{hau_to}.xlsx", df_to_excel_bytes(ct, "Lich_coi_thi")))
    return tep, ghi_chu


def anh_tkb_lop(ss, ds_ten_lop: list[str], ten_truong: str) -> list[tuple[str, bytes]]:
    """Ảnh PNG thời khoá biểu của các lớp được chọn (để nhúng vào bài đăng Teams)."""
    kq, cfg = ss.get("result"), ss.get("result_config")
    classes = ss.get("result_classes") or []
    if kq is None or cfg is None:
        return []
    gt, tuan = ss.get("grade_times"), ss["tuan_bat_dau"]
    ngay = {d: nhan_ngay_thuc_te(d, tuan) for d in cfg.days}
    ten_gv = {slugify(n, "gv_"): n for n in ss["teachers"]["Tên giáo viên"].dropna().astype(str) if n.strip()}
    anh = []
    for c in classes:
        if c.name not in ds_ten_lop:
            continue
        _, gio = luoi_tkb(kq, classes, cfg, lambda l, cid=c.id: cid in l.class_ids, lambda l: "", gt, tuan)
        pdf = timetable_to_pdf_bytes([c], cfg, kq.lessons, ngay, ten_gv, school_name=ten_truong,
                                     cell_times_by_class={c.id: gio}, ten_mon=ten_mon_tiet, **tham_so_in())
        png = teams.pdf_sang_png(pdf)
        if png:
            anh.append((f"Lớp {c.name}", png))
    return anh


# ---------------------------------------------------------------------
# Dữ liệu mẫu ban đầu (dạng bảng thân thiện) để người dùng có ví dụ sẵn
# ---------------------------------------------------------------------
SAMPLE_DEPARTMENTS = pd.DataFrame([
    {"Tên tổ": "Tổ Toán"},
    {"Tên tổ": "Tổ Văn"},
    {"Tên tổ": "Tổ Ngoại ngữ"},
])

SAMPLE_TEACHERS = pd.DataFrame([
    {"Tên giáo viên": "Cô Lan (Toán)", "Tổ chuyên môn": "Tổ Toán", "Email": "lan.toan@truong.edu.vn", "Lớp chủ nhiệm": "10A1", "Quyền": "user"},
    {"Tên giáo viên": "Thầy Minh (Toán)", "Tổ chuyên môn": "Tổ Toán", "Email": "minh.toan@truong.edu.vn", "Lớp chủ nhiệm": "11A1", "Quyền": "user"},
    {"Tên giáo viên": "Cô Hoa (Văn - dạy toàn trường)", "Tổ chuyên môn": "Tổ Văn", "Email": "hoa.van@truong.edu.vn", "Lớp chủ nhiệm": "6A1", "Quyền": "user"},
    {"Tên giáo viên": "Thầy Nam (Tiếng Anh)", "Tổ chuyên môn": "Tổ Ngoại ngữ", "Email": "nam.anh@truong.edu.vn", "Lớp chủ nhiệm": "7A1", "Quyền": "user"},
    {"Tên giáo viên": "Cô Mai (Tiếng Anh + CLB Debate)", "Tổ chuyên môn": "Tổ Ngoại ngữ", "Email": "mai.anh@truong.edu.vn", "Lớp chủ nhiệm": "12A1", "Quyền": "user"},
    {"Tên giáo viên": "Thầy Đức (Tin học)", "Tổ chuyên môn": "", "Email": "duc.tin@truong.edu.vn", "Lớp chủ nhiệm": "", "Quyền": "user"},
    {"Tên giáo viên": "Mr. John (GVNN)", "Tổ chuyên môn": "Tổ Ngoại ngữ", "Email": "", "Lớp chủ nhiệm": "", "Quyền": "user"},
    {"Tên giáo viên": "Cô Thu (GVTG - Kỹ năng sống)", "Tổ chuyên môn": "", "Email": "", "Lớp chủ nhiệm": "", "Quyền": "user"},
    {"Tên giáo viên": "Thầy Hùng (trợ giảng Toán)", "Tổ chuyên môn": "Tổ Toán", "Email": "", "Lớp chủ nhiệm": "", "Quyền": "user"},
], columns=COT_GIAO_VIEN)

SAMPLE_CLASSES = pd.DataFrame([
    {"Tên lớp": "10A1", "Khối": 10, "Nhóm thứ tự": 1},
    {"Tên lớp": "11A1", "Khối": 11, "Nhóm thứ tự": 1},
    {"Tên lớp": "6 ESL", "Khối": 6, "Nhóm thứ tự": 1},
    {"Tên lớp": "12A1", "Khối": 12, "Nhóm thứ tự": 2},
    {"Tên lớp": "6A1", "Khối": 6, "Nhóm thứ tự": 3},
    {"Tên lớp": "7A1", "Khối": 7, "Nhóm thứ tự": 3},
], columns=[c for c in COT_LOP if c != "Phân hệ"]).assign(
    **{"Phân hệ": lambda d: d["Tên lớp"].map(lambda t: "ESL" if "ESL" in str(t) else "IEP")})[COT_LOP]

SAMPLE_ROOMS = pd.DataFrame([
    {"Tên phòng": "Phòng máy 1", "Loại phòng": "computer_lab", "Số phòng cùng loại": 1},
])

SAMPLE_ACTIVITIES = pd.DataFrame([
    {"Tên hoạt động": "Toán 10A1", "Môn": "toan", "Số tiết/tuần": 3, "Lớp": "10A1",
     "GV chính": "Cô Lan (Toán)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Toán 11A1", "Môn": "toan", "Số tiết/tuần": 3, "Lớp": "11A1",
     "GV chính": "Thầy Minh (Toán)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Văn 10A1", "Môn": "van", "Số tiết/tuần": 4, "Lớp": "10A1",
     "GV chính": "Cô Hoa (Văn - dạy toàn trường)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Văn 11A1", "Môn": "van", "Số tiết/tuần": 4, "Lớp": "11A1",
     "GV chính": "Cô Hoa (Văn - dạy toàn trường)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Văn 6ESL", "Môn": "van", "Số tiết/tuần": 4, "Lớp": "6 ESL",
     "GV chính": "Cô Hoa (Văn - dạy toàn trường)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Văn 12A1", "Môn": "van", "Số tiết/tuần": 4, "Lớp": "12A1",
     "GV chính": "Cô Hoa (Văn - dạy toàn trường)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Văn 6A1", "Môn": "van", "Số tiết/tuần": 4, "Lớp": "6A1",
     "GV chính": "Cô Hoa (Văn - dạy toàn trường)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Toán 6A1 (đồng giảng)", "Môn": "toan", "Số tiết/tuần": 3, "Lớp": "6A1",
     "GV chính": "Cô Lan (Toán)", "GV phụ (đồng giảng)": "Thầy Hùng (trợ giảng Toán)",
     "Loại phòng cần": "", "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "CLB Thể thao", "Môn": "clb", "Số tiết/tuần": 1, "Lớp": "10A1,11A1",
     "GV chính": "Thầy Minh (Toán)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "clb_khoi_10_11", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "CLB Debate", "Môn": "clb", "Số tiết/tuần": 1, "Lớp": "10A1,11A1",
     "GV chính": "Cô Mai (Tiếng Anh + CLB Debate)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "clb_khoi_10_11", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Tiếng Anh với GVNN (10A1)", "Môn": "tieng_anh", "Số tiết/tuần": 1, "Lớp": "10A1",
     "GV chính": "Mr. John (GVNN)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": "2:2"},
    {"Tên hoạt động": "Kỹ năng sống (11A1)", "Môn": "ky_nang_song", "Số tiết/tuần": 1, "Lớp": "11A1",
     "GV chính": "Cô Thu (GVTG - Kỹ năng sống)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": "4:4"},
    {"Tên hoạt động": "Tin học 10A1", "Môn": "tin_hoc", "Số tiết/tuần": 2, "Lớp": "10A1",
     "GV chính": "Thầy Đức (Tin học)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "computer_lab",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Tin học 11A1", "Môn": "tin_hoc", "Số tiết/tuần": 2, "Lớp": "11A1",
     "GV chính": "Thầy Đức (Tin học)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "computer_lab",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Tiếng Anh 6A1", "Môn": "tieng_anh", "Số tiết/tuần": 3, "Lớp": "6A1",
     "GV chính": "Thầy Nam (Tiếng Anh)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Tiếng Anh 7A1", "Môn": "tieng_anh", "Số tiết/tuần": 3, "Lớp": "7A1",
     "GV chính": "Thầy Nam (Tiếng Anh)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
    {"Tên hoạt động": "Tiếng Anh 12A1", "Môn": "tieng_anh", "Số tiết/tuần": 3, "Lớp": "12A1",
     "GV chính": "Cô Mai (Tiếng Anh + CLB Debate)", "GV phụ (đồng giảng)": "", "Loại phòng cần": "",
     "Mã đồng bộ (CLB/tự chọn)": "", "Cố định trước (Thứ:Tiết,...)": ""},
])

def _mau_gio(khoi, thu_list, so_sang, gio_sang, so_chieu, gio_chieu):
    return tao_bang_gio_tu_dong(
        [khoi], thu_list, so_sang, gio_sang, so_chieu, gio_chieu,
        tiet_dau_chieu=4, thoi_luong=45, nghi_giua_tiet=5, ra_choi_sau=2, ra_choi_phut=20,
    )


# Mẫu: khối 6 cấu hình RIÊNG từng ngày; khối 7 & 10 dùng chung "Tất cả các
# ngày", riêng khối 10 Thứ 7 chỉ học buổi sáng (dòng riêng được ưu tiên).
SAMPLE_GRADE_TIMES = pd.DataFrame(
    _mau_gio(6, ["Thứ 2", "Thứ 4", "Thứ 6"], 3, time(7, 15), 1, time(13, 30))
    + _mau_gio(6, ["Thứ 3", "Thứ 5"], 3, time(7, 15), 2, time(13, 30))
    + _mau_gio(6, ["Thứ 7"], 3, time(7, 15), 0, time(13, 30))
    + _mau_gio(7, [THU_TAT_CA], 3, time(7, 30), 2, time(13, 45))
    + _mau_gio(10, [THU_TAT_CA], 3, time(7, 0), 2, time(13, 15))
    + _mau_gio(10, ["Thứ 7"], 3, time(7, 0), 0, time(13, 15)),
    columns=GRADE_TIME_COLUMNS,
)

# Danh sách học sinh dự thi: KHÔNG cần họ tên, chỉ cần SBD (để trống thì hệ
# thống tự sinh), Lớp và các môn thi của học sinh đó (cách nhau dấu phẩy) —
# vì cùng 1 lớp, mỗi học sinh có thể chọn các môn lựa chọn khác nhau.
EXAM_STUDENT_COLUMNS = ["SBD", "Họ và tên (không bắt buộc)", "Lớp", "Môn thi"]
SAMPLE_EXAM_STUDENTS = pd.DataFrame([
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "10A1", "Môn thi": "Toán, Ngữ văn, Vật lí, Hoá học"},
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "10A1", "Môn thi": "Toán, Ngữ văn, Địa lí, GDKT&PL"},
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "10A1", "Môn thi": "Toán, Ngữ văn, Vật lí, Tin học"},
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "10A1", "Môn thi": "Toán, Ngữ văn, Địa lí, Hoá học"},
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "11A1", "Môn thi": "Toán, Ngữ văn, Vật lí, Hoá học"},
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "11A1", "Môn thi": "Toán, Ngữ văn, Địa lí, GDKT&PL"},
    {"SBD": "", "Họ và tên (không bắt buộc)": "", "Lớp": "11A1", "Môn thi": "Toán, Ngữ văn, Tin học, GDKT&PL"},
], columns=EXAM_STUDENT_COLUMNS)

SAMPLE_EXAM_ROOMS = pd.DataFrame([
    {"Tên phòng": "P101", "Sức chứa": 24, "Số cột bàn": 4},
    {"Tên phòng": "P102", "Sức chứa": 24, "Số cột bàn": 4},
    {"Tên phòng": "P103", "Sức chứa": 24, "Số cột bàn": 4},
])

EXAM_SUBJECT_COLUMNS = ["Môn thi", "Lớp áp dụng (không bắt buộc)", "Ngày thi", "Ca thi", "Chế độ xếp"]
SAMPLE_EXAM_SUBJECTS = pd.DataFrame([
    {"Môn thi": "Toán", "Lớp áp dụng (không bắt buộc)": "", "Ngày thi": "15/09/2026", "Ca thi": "Sáng",
     "Chế độ xếp": "Trộn theo khối (xáo giữa các lớp)"},
    {"Môn thi": "Ngữ văn", "Lớp áp dụng (không bắt buộc)": "", "Ngày thi": "15/09/2026", "Ca thi": "Chiều",
     "Chế độ xếp": "Trộn theo khối (xáo giữa các lớp)"},
    {"Môn thi": "Vật lí", "Lớp áp dụng (không bắt buộc)": "", "Ngày thi": "16/09/2026", "Ca thi": "Sáng",
     "Chế độ xếp": "Theo lớp (giữ nguyên lớp)"},
    {"Môn thi": "Địa lí", "Lớp áp dụng (không bắt buộc)": "", "Ngày thi": "16/09/2026", "Ca thi": "Sáng",
     "Chế độ xếp": "Theo lớp (giữ nguyên lớp)"},
], columns=EXAM_SUBJECT_COLUMNS)

DEFAULTS = dict(
    departments=SAMPLE_DEPARTMENTS, teachers=SAMPLE_TEACHERS, classes=SAMPLE_CLASSES,
    rooms=SAMPLE_ROOMS, activities=SAMPLE_ACTIVITIES, grade_times=SAMPLE_GRADE_TIMES,
    phan_cong=None, so_tiet=None,
    exam_students=SAMPLE_EXAM_STUDENTS, exam_rooms=SAMPLE_EXAM_ROOMS,
    exam_subjects=SAMPLE_EXAM_SUBJECTS,
    free_depts=["Tổ Ngoại ngữ"],
    mon_tiet_doi=["Tin học"],
    uu_tien_gv=pd.DataFrame(columns=COT_UU_TIEN),
    ut_xep_truoc=False,
    tn_hoc_sinh=pd.DataFrame(columns=tn.COT_CHUAN),
    tn_phong=pd.DataFrame(columns=[tn.COT_TEN_PHONG, tn.COT_SUC_CHUA]),
)

DEFAULT_CONSTRAINT_TOGGLES = dict(
    ct_period_spread=True,
    ct_room_capacity=True,
    ct_order_group=True,
    ct_dept_free_session=True,
    ct_no_gap=True,
    ct_class_compact=True,
    ct_move_gap=True,
    cfg_phut_chuyen=5,
)

for key, default in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = default.copy() if hasattr(default, "copy") else default

for key, default in DEFAULT_CONSTRAINT_TOGGLES.items():
    if key not in st.session_state:
        st.session_state[key] = default

if "result" not in st.session_state:
    st.session_state.result = None
if "solutions_history" not in st.session_state:
    st.session_state.solutions_history = []  # list[dict]: result/classes/config/signature
if "selected_solution_idx" not in st.session_state:
    st.session_state.selected_solution_idx = 0
if "tuan_bat_dau" not in st.session_state:
    st.session_state.tuan_bat_dau = ngay_dau_tuan_mac_dinh()
if "exam_results" not in st.session_state:
    st.session_state.exam_results = {}  # {ten_mon: {"rooms": [...], "thieu": [...], "ngay":..., "ca":...}}

# =======================================================================
# GIÁ TRỊ DÙNG CHUNG NHIỀU MODULE — đọc từ session_state với giá trị mặc
# định, để module nào cũng dùng được kể cả khi chưa mở tab "Cấu hình
# chung" trong phiên làm việc này (do giờ có sidebar chọn module, không
# phải lúc nào tab đó cũng được render).
# =======================================================================
if "substitutions" not in st.session_state:
    st.session_state.substitutions = {}  # {(ngay_thu, tiet, lop_key): {...}}

# =======================================================================
# BẢN CÔNG BỐ — dữ liệu + kết quả admin công bố, dùng CHUNG cho mọi người.
# Lưu 3 nơi: bộ nhớ máy chủ (mọi phiên dùng chung), file du_lieu/cong_bo.json
# (còn đến khi app khởi động lại), và SharePoint (file hoặc List TKB_CongBo)
# để không mất khi Streamlit Cloud khởi động lại app.
# =======================================================================
# 2 loại bản lưu dùng chung cơ chế:
#   - "cong_bo" : bản CÔNG BỐ cho giáo viên (user xem);
#   - "ban_nhap": bản NHÁP của admin (cấu hình + dữ liệu đang làm) — nút 💾 Lưu.
LOAI_BAN = {
    "cong_bo": {"file": Path(__file__).parent / "du_lieu" / "cong_bo.json", "ten_sp": "CongBo_TKB"},
    "ban_nhap": {"file": Path(__file__).parent / "du_lieu" / "ban_nhap.json", "ten_sp": "BanNhap_TKB"},
    # tài khoản & phân quyền tạo trên app (mật khẩu chỉ lưu mã băm) — KHÔNG nằm trong bản công bố
    "tai_khoan": {"file": Path(__file__).parent / "du_lieu" / "tai_khoan.json", "ten_sp": "TaiKhoan_TKB"},
}
FILE_CONG_BO = LOAI_BAN["cong_bo"]["file"]
TEN_FILE_CONG_BO = LOAI_BAN["cong_bo"]["ten_sp"]


@st.cache_resource
def _kho_ban_chung() -> dict:
    """Bộ nhớ chung mọi phiên cho từng loại bản."""
    return {}


def _kho_ban() -> dict:
    """Như trên, tự thêm loại bản mới (VD 'tai_khoan') khi app cập nhật mà máy chủ còn giữ bộ nhớ cũ."""
    kho = _kho_ban_chung()
    for loai in LOAI_BAN:
        kho.setdefault(loai, {"goi": None, "da_thu_nap": False, "loi_nap": "", "lan_thu": 0.0})
    return kho


def _kho_cong_bo() -> dict:
    return _kho_ban()["cong_bo"]


def _ds_ket_noi_luu_tru() -> list:
    try:
        ds = storage.tao_ket_noi(st.secrets)
    except Exception:
        ds = []
    ket_noi = []
    for _, cfg, lop in ds:
        try:
            ket_noi.append(lop(cfg))
        except storage.LoiLuuTru:
            pass
    return ket_noi


def _cach_luu(kn) -> str | None:
    """Lưu & đọc lại ở CÙNG 1 chỗ: file (khi đọc lại được file) hoặc List TKB_CongBo.
    Flow chỉ có save_url mà thiếu list_url/load_url thì KHÔNG lưu file (vì không đọc lại được)."""
    if kn.co_luu_file and (not isinstance(kn, storage.PowerAutomate) or kn.co_the_tai()):
        return "file"
    if kn.co_dong_bo_list:
        return "list"
    return None


def _tai_ban_tu(kn, loai: str) -> dict | None:
    cach = _cach_luu(kn)
    if cach == "file":
        return kn.tai(LOAI_BAN[loai]["ten_sp"])
    if cach == "list":
        return kn.tai_goi_list(loai)
    return None


def _luu_ban_len(kn, loai: str, goi: dict) -> str | None:
    cach = _cach_luu(kn)
    if cach == "file":
        return "SharePoint: " + kn.luu(LOAI_BAN[loai]["ten_sp"], goi)
    if cach == "list":
        return "SharePoint: " + kn.luu_goi_list(goi, loai)
    return None


def nap_ban(loai: str, bat_buoc: bool = False) -> dict | None:
    """Bản lưu mới nhất của 1 loại (bộ nhớ -> file cục bộ -> SharePoint)."""
    kho = _kho_ban()[loai]
    if kho["goi"] is not None and not bat_buoc:
        return kho["goi"]
    if kho["da_thu_nap"] and not bat_buoc:
        # lần trước đọc SharePoint lỗi -> 60 giây sau thử lại (không chờ tới khi app khởi động lại)
        if not (kho["loi_nap"] and time_mod.time() - kho.get("lan_thu", 0) > 60):
            return None
    kho["da_thu_nap"], kho["loi_nap"], kho["lan_thu"] = True, "", time_mod.time()
    goi = None
    if not bat_buoc:
        try:
            if LOAI_BAN[loai]["file"].exists():
                goi = json.loads(LOAI_BAN[loai]["file"].read_text(encoding="utf-8"))
        except (OSError, ValueError):
            goi = None
    if goi is None:
        for kn in _ds_ket_noi_luu_tru():
            try:
                goi = _tai_ban_tu(kn, loai)
            except Exception as e:  # lúc mở app tuyệt đối không được sập vì SharePoint
                kho["loi_nap"] = f"{kn.ten_hien_thi}: {e}"
                goi = None
            if goi:
                break
    if goi:
        kho["goi"], kho["loi_nap"] = goi, ""
    if not kho["loi_nap"]:   # đọc SharePoint được (có bản hoặc chưa có bản nào) -> lại được ghi lên SharePoint
        kho["chi_cuc_bo"] = False
    return kho["goi"]


def luu_ban(loai: str, goi: dict, noi_may_chu: str) -> tuple[list[str], list[str]]:
    """Lưu 1 bản: bộ nhớ chung + file cục bộ + SharePoint. -> (đã lưu, lỗi)."""
    da_luu, loi = [noi_may_chu], []
    kho = _kho_ban()[loai]
    kho["goi"], kho["da_thu_nap"] = goi, True
    try:
        LOAI_BAN[loai]["file"].parent.mkdir(parents=True, exist_ok=True)
        LOAI_BAN[loai]["file"].write_text(json.dumps(goi, ensure_ascii=False), encoding="utf-8")
    except OSError as e:
        loi.append(f"Không ghi được file cục bộ: {e}")
    for kn in _ds_ket_noi_luu_tru():
        try:
            noi = _luu_ban_len(kn, loai, goi)
            if noi:
                da_luu.append(noi)
        except (storage.LoiLuuTru, requests.RequestException) as e:
            loi.append(f"{kn.ten_hien_thi}: {e}")
    return da_luu, loi


def nap_ban_cong_bo(bat_buoc: bool = False) -> dict | None:
    return nap_ban("cong_bo", bat_buoc)


def cong_bo(goi: dict) -> tuple[list[str], list[str]]:
    """Công bố cho giáo viên (đồng thời lưu làm bản nháp mới nhất của admin)."""
    ket_qua = luu_ban("cong_bo", goi, "Máy chủ ứng dụng (mọi người dùng thấy ngay)")
    luu_ban("ban_nhap", goi, "")
    return ket_qua


def luu_ban_nhap(goi: dict) -> tuple[list[str], list[str]]:
    """Nút 💾: lưu cấu hình + dữ liệu admin đang làm (giáo viên không thấy)."""
    return luu_ban("ban_nhap", goi, "Máy chủ ứng dụng")


# ---------------------------------------------------------------------
# TỰ ĐỘNG LƯU: mỗi khi admin thay đổi dữ liệu / cấu hình, bản nháp được lưu
# ngay vào bộ nhớ + file cục bộ, và lên SharePoint ở LUỒNG NỀN (không làm chậm
# giao diện; nhiều lần sửa liên tiếp được gộp, chỉ gửi bản mới nhất).
# ---------------------------------------------------------------------
@st.cache_resource
def _bo_tu_luu() -> dict:
    return {"khoa": threading.Lock(), "cho": None, "dang_chay": False,
            "trang_thai": {"luc": "", "phien": "", "ok": [], "loi": []}}


def van_tay_goi(goi: dict) -> str:
    """Dấu vân tay nội dung (bỏ thời gian lưu / người lưu) để biết dữ liệu có đổi không."""
    g = {k: v for k, v in goi.items() if k not in ("thoi_gian_luu", "nguoi_luu")}
    return hashlib.sha1(json.dumps(g, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()


def _chay_tu_luu(bo: dict):
    while True:
        with bo["khoa"]:
            viec, bo["cho"] = bo["cho"], None
            if viec is None:
                bo["dang_chay"] = False
                return
        goi, ket_noi = viec
        ok, loi = [], []
        for kn in ket_noi:
            try:
                noi = _luu_ban_len(kn, "ban_nhap", goi)
                if noi:
                    ok.append(noi)
            except Exception as e:  # luồng nền: ghi lỗi lại để thanh bên hiển thị
                loi.append(f"{kn.ten_hien_thi}: {e}")
        bo["trang_thai"] = {"luc": datetime.now(storage.GIO_VN).strftime("%H:%M:%S %d/%m/%Y"),
                            "phien": goi.get("thoi_gian_luu", ""), "ok": ok, "loi": loi}


def tu_dong_luu(goi: dict):
    kho = _kho_ban()["ban_nhap"]
    kho["goi"], kho["da_thu_nap"] = goi, True
    try:
        LOAI_BAN["ban_nhap"]["file"].parent.mkdir(parents=True, exist_ok=True)
        LOAI_BAN["ban_nhap"]["file"].write_text(json.dumps(goi, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass
    ket_noi = _ds_ket_noi_luu_tru()
    if not ket_noi:
        return
    bo = _bo_tu_luu()
    with bo["khoa"]:
        bo["cho"] = (goi, ket_noi)
        if bo["dang_chay"]:
            return
        bo["dang_chay"] = True
    threading.Thread(target=_chay_tu_luu, args=(bo,), daemon=True).start()


def nap_sharepoint_loi() -> str:
    """Lỗi đọc bản nháp từ SharePoint (và chưa có bản nào đọc được) -> KHÔNG đẩy lên SharePoint
    để không ghi đè dữ liệu tốt trên đó; vẫn giữ bản tạm trên máy chủ (luu_tam_cuc_bo)."""
    kho = _kho_ban()["ban_nhap"]
    return kho["loi_nap"] if (kho["loi_nap"] and (kho["goi"] is None or kho.get("chi_cuc_bo"))) else ""


def luu_tam_cuc_bo(goi: dict):
    """SharePoint đang lỗi đọc: vẫn giữ bản nháp trong bộ nhớ + file trên máy chủ -> tải lại trang (F5)
    không mất dữ liệu (chỉ mất khi app khởi động lại). Không ghi lên SharePoint."""
    kho = _kho_ban()["ban_nhap"]
    kho["goi"], kho["chi_cuc_bo"] = goi, True
    try:
        LOAI_BAN["ban_nhap"]["file"].parent.mkdir(parents=True, exist_ok=True)
        LOAI_BAN["ban_nhap"]["file"].write_text(json.dumps(goi, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


# =======================================================================
# ĐĂNG NHẬP & PHÂN QUYỀN
#   - admin: toàn quyền (nhập liệu, xếp lịch, xếp phòng thi, dạy thay,
#            SharePoint, công bố).
#   - user : chỉ XEM & tải về thời khoá biểu / phòng thi / dạy thay mà admin
#            đã CÔNG BỐ.
# Tài khoản khai báo trong Secrets ([auth.users.<tên>]) — xem auth.py.
# =======================================================================
TAI_KHOAN_SECRETS = auth.doc_tai_khoan(st.secrets)
_GOI_TAI_KHOAN = nap_ban("tai_khoan")
# Không đọc được danh sách tài khoản trên SharePoint (và không có bản trên máy chủ): không cho SỬA danh sách
# (tránh ghi đè). Muốn app luôn bắt đăng nhập kể cả khi SharePoint lỗi: thêm 1 admin dự phòng trong Secrets.
TAI_KHOAN_LOI = _kho_ban()["tai_khoan"]["loi_nap"] if _GOI_TAI_KHOAN is None else ""
TAI_KHOAN = {**auth.tai_khoan_tu_goi(_GOI_TAI_KHOAN), **TAI_KHOAN_SECRETS}   # trùng tên: Secrets thắng
EMAIL_QUYEN = auth.email_quyen_tu_goi(_GOI_TAI_KHOAN)
PHAN_QUYEN = auth.doc_phan_quyen(st.secrets)
CAU_HINH_TEAMS = teams.doc_cau_hinh(st.secrets)
DANG_NHAP_MS = auth.dang_nhap_microsoft_bat(st.secrets)
DANG_NHAP_OTP = bool(PHAN_QUYEN["otp_url"])
BAT_DANG_NHAP = bool(TAI_KHOAN) or DANG_NHAP_MS or DANG_NHAP_OTP
TEN_VAI_TRO = auth.TEN_VAI_TRO


def _gv_cong_bo_theo_email() -> dict[str, dict]:
    """Email -> giáo viên theo bảng Giáo viên trong BẢN CÔNG BỐ."""
    goi = nap_ban_cong_bo()
    try:
        return gv_theo_email(storage._json_sang_df(goi["bang"]["teachers"])) if goi else {}
    except (KeyError, TypeError, ValueError):
        return {}


def xac_dinh_vai_tro(email: str) -> str | None:
    """admin: email trong admin_emails (Secrets) HOẶC cột Quyền = admin trong bảng
    Giáo viên đã công bố. user: email thuộc tên miền trường / user_emails, hoặc
    có trong cột Email của bảng Giáo viên đã công bố. Khác: None (từ chối)."""
    email = (email or "").strip().lower()
    if email in EMAIL_QUYEN:   # phân quyền theo email tạo trên app (module 👥) — ưu tiên
        return EMAIL_QUYEN[email]["vai_tro"]
    vai_tro = auth.vai_tro_theo_email(email, PHAN_QUYEN)
    gv = _gv_cong_bo_theo_email().get(email)
    if gv and gv["quyen"] in auth.VAI_TRO_BIEN_TAP:   # cột Quyền trong bảng Giáo viên (admin / tkb / thi)
        return gv["quyen"]
    return vai_tro or ("user" if gv else None)


def _ten_hien_thi(email: str, mac_dinh: str) -> str:
    if EMAIL_QUYEN.get((email or "").lower(), {}).get("ten"):
        return EMAIL_QUYEN[(email or "").lower()]["ten"]
    gv = _gv_cong_bo_theo_email().get((email or "").lower())
    return gv["ten"] if gv else mac_dinh

# ---------------------------------------------------------------------
# QUẢN LÝ TÀI KHOẢN & PHÂN QUYỀN NGAY TRÊN APP (module 👥, chỉ admin)
# Lưu ở bản 'tai_khoan' (SharePoint + máy chủ), mật khẩu chỉ lưu mã băm PBKDF2.
# ---------------------------------------------------------------------
def _con_duong_admin(ds_tk: list[dict], ds_email: list[dict]) -> bool:
    """Sau khi đổi, còn ít nhất 1 cách đăng nhập với quyền admin không."""
    if any(t["vai_tro"] == "admin" for t in TAI_KHOAN_SECRETS.values()) or PHAN_QUYEN["admin_emails"]:
        return True
    if any(t.get("vai_tro") == "admin" and not t.get("khoa") for t in ds_tk):
        return True
    return (DANG_NHAP_MS or DANG_NHAP_OTP) and any(e.get("vai_tro") == "admin" for e in ds_email)


def _luu_tai_khoan(ds_tk: list[dict], ds_email: list[dict]) -> str | None:
    """Kiểm tra an toàn rồi lưu. -> lỗi (None nếu đã lưu)."""
    bat_dn_moi = (any(not t.get("khoa") for t in ds_tk) or bool(TAI_KHOAN_SECRETS) or DANG_NHAP_MS
                  or DANG_NHAP_OTP)
    if bat_dn_moi and not _con_duong_admin(ds_tk, ds_email):
        return ("Phải còn ít nhất 1 tài khoản / email có vai trò **Quản trị (admin)** đang hoạt động — nếu không sẽ "
                "không ai vào được phần quản trị.")
    toi = NGUOI_DUNG.get("ten_dn")
    if NGUOI_DUNG.get("nguon") == "noi_bo" and toi and toi not in TAI_KHOAN_SECRETS:
        cua_toi = next((t for t in ds_tk if t["ten_dn"] == toi), None)
        if cua_toi is None or cua_toi.get("khoa") or cua_toi.get("vai_tro") != "admin":
            return "Không thể xoá, khoá hay hạ quyền chính tài khoản admin bạn đang đăng nhập."
    goi = {"thoi_gian_luu": datetime.now(storage.GIO_VN).replace(tzinfo=None).isoformat(timespec="seconds"),
           "nguoi_luu": NGUOI_DUNG.get("ten", ""), "tai_khoan": ds_tk, "email_quyen": ds_email}
    _, loi = luu_ban("tai_khoan", goi, "Máy chủ ứng dụng")
    for e in loi:
        st.warning(f"Đã lưu trên máy chủ nhưng chưa lưu lên SharePoint: {e}")
    return None


def quan_ly_tai_khoan():
    ss = st.session_state
    if TAI_KHOAN_LOI:
        st.error(f"Chưa đọc được danh sách tài khoản đã lưu ({TAI_KHOAN_LOI}) — tạm khoá sửa để không ghi đè. "
                 "Sửa kết nối SharePoint rồi tải lại trang.")
        return
    goi = _kho_ban()["tai_khoan"]["goi"] or {}
    ds_tk = [dict(x) for x in goi.get("tai_khoan", []) or []]
    ds_email = [dict(x) for x in goi.get("email_quyen", []) or []]
    ten_vt = auth.TEN_VAI_TRO
    vt_tu_ten = {v: k for k, v in ten_vt.items()}
    for tb in ss.pop("_tk_thong_bao", []):
        st.success(tb)
    if ds_tk and not any(t["vai_tro"] == "admin" for t in TAI_KHOAN_SECRETS.values()):
        st.caption("💡 Nên thêm 1 tài khoản admin dự phòng trong Secrets (mục 3): nếu SharePoint lỗi lúc app khởi "
                   "động, tài khoản trên app tạm không đọc được — admin dự phòng vẫn đăng nhập được.")

    tab_tk, tab_email = st.tabs(["🔐 Tài khoản đăng nhập (tên + mật khẩu)", "📧 Phân quyền theo email trường"])
    with tab_tk:
        if ds_tk:
            df = pd.DataFrame([{"Tên đăng nhập": t["ten_dn"], "Tên hiển thị": t.get("ten", ""),
                                "Vai trò": ten_vt.get(t.get("vai_tro"), ten_vt["user"]),
                                "Khoá": bool(t.get("khoa")), "Xoá": False} for t in ds_tk])
            sua = st.data_editor(
                df, key="editor_tk_app", hide_index=True, width="stretch", num_rows="fixed",
                disabled=["Tên đăng nhập"],
                column_config={
                    "Vai trò": st.column_config.SelectboxColumn(options=list(ten_vt.values()), required=True),
                    "Khoá": st.column_config.CheckboxColumn(help="Tạm khoá: không đăng nhập được, giữ tài khoản."),
                    "Xoá": st.column_config.CheckboxColumn(help="Tick rồi bấm Lưu để xoá hẳn."),
                })
            if st.button("💾 Lưu thay đổi tài khoản", type="primary"):
                cu = {t["ten_dn"]: t for t in ds_tk}
                moi = []
                for _, r in sua.iterrows():
                    if r["Xoá"]:
                        continue
                    t = dict(cu[r["Tên đăng nhập"]])
                    t.update(ten=str(r["Tên hiển thị"] or t["ten_dn"]).strip(),
                             vai_tro=vt_tu_ten.get(r["Vai trò"], "user"), khoa=bool(r["Khoá"]))
                    moi.append(t)
                loi = _luu_tai_khoan(moi, ds_email)
                if loi:
                    st.error(loi)
                else:
                    ss["_tk_thong_bao"] = [f"✅ Đã lưu {len(moi)} tài khoản."]
                    ss.pop("editor_tk_app", None)
                    st.rerun()
        else:
            st.info("Chưa có tài khoản nào tạo trên app. Thêm tài khoản bên dưới — tài khoản ĐẦU TIÊN phải là "
                    "Quản trị (admin); từ đó app yêu cầu đăng nhập.")
        if TAI_KHOAN_SECRETS:
            st.caption("Tài khoản khai báo trong Secrets (chỉ xem, sửa ở Secrets): " + ", ".join(
                f"{t['ten_dn']} ({ten_vt.get(t['vai_tro'], t['vai_tro'])})" for t in TAI_KHOAN_SECRETS.values()))

        c1, c2 = st.columns(2)
        with c1, st.form("form_them_tk", clear_on_submit=True):
            st.markdown("**➕ Thêm tài khoản**")
            ten_dn = st.text_input("Tên đăng nhập", placeholder="vd: nguyenvana")
            ten = st.text_input("Tên hiển thị", placeholder="vd: Nguyễn Văn A")
            vai_tro = st.selectbox("Vai trò", list(ten_vt.values()),
                                   index=0 if not (ds_tk or TAI_KHOAN_SECRETS) else 3)
            mk1 = st.text_input("Mật khẩu (≥ 8 ký tự)", type="password")
            mk2 = st.text_input("Nhập lại mật khẩu", type="password")
            them = st.form_submit_button("Thêm tài khoản", type="primary", width="stretch")
        if them:
            ten_dn = (ten_dn or "").strip().lower()
            loi = (auth.kiem_tra_ten_dn(ten_dn)
                   or ("Tên đăng nhập đã tồn tại." if ten_dn in TAI_KHOAN or any(t["ten_dn"] == ten_dn for t in ds_tk)
                       else "")
                   or ("Mật khẩu cần ít nhất 8 ký tự." if len(mk1 or "") < 8 else "")
                   or ("Hai lần nhập mật khẩu không khớp." if mk1 != mk2 else ""))
            if loi:
                st.error(loi)
            else:
                moi = ds_tk + [{"ten_dn": ten_dn, "ten": (ten or ten_dn).strip(), "vai_tro": vt_tu_ten[vai_tro],
                                "password_hash": auth.bam_mat_khau(mk1), "khoa": False,
                                "tao_luc": datetime.now(storage.GIO_VN).strftime("%d/%m/%Y %H:%M")}]
                loi = _luu_tai_khoan(moi, ds_email)
                if loi:
                    st.error(loi)
                else:
                    ss["_tk_thong_bao"] = [f"✅ Đã thêm tài khoản **{ten_dn}** ({vai_tro})."]
                    if not BAT_DANG_NHAP and vt_tu_ten[vai_tro] == "admin":
                        # app trước đó chưa bật đăng nhập: đăng nhập luôn bằng admin vừa tạo để không bị đẩy ra
                        ss.nguoi_dung = {"ten_dn": ten_dn, "ten": (ten or ten_dn).strip(), "vai_tro": "admin",
                                         "nguon": "noi_bo"}
                        ss["_tk_thong_bao"].append("🔐 Từ giờ app YÊU CẦU ĐĂNG NHẬP — bạn đang đăng nhập bằng "
                                                   f"**{ten_dn}**. Nhớ mật khẩu này!")
                    ss.pop("editor_tk_app", None)
                    st.rerun()
        with c2, st.form("form_doi_mk", clear_on_submit=True):
            st.markdown("**🔑 Đặt lại mật khẩu**")
            chon = st.selectbox("Tài khoản", [t["ten_dn"] for t in ds_tk] or ["(chưa có)"])
            mk1 = st.text_input("Mật khẩu mới (≥ 8 ký tự)", type="password")
            mk2 = st.text_input("Nhập lại mật khẩu mới", type="password")
            doi = st.form_submit_button("Đặt lại mật khẩu", width="stretch", disabled=not ds_tk)
        if doi:
            if len(mk1 or "") < 8:
                st.error("Mật khẩu cần ít nhất 8 ký tự.")
            elif mk1 != mk2:
                st.error("Hai lần nhập mật khẩu không khớp.")
            else:
                moi = [dict(t, password_hash=auth.bam_mat_khau(mk1)) if t["ten_dn"] == chon else t for t in ds_tk]
                loi = _luu_tai_khoan(moi, ds_email)
                if loi:
                    st.error(loi)
                else:
                    ss["_tk_thong_bao"] = [f"✅ Đã đặt lại mật khẩu cho **{chon}**."]
                    st.rerun()

    with tab_email:
        if not (DANG_NHAP_MS or DANG_NHAP_OTP):
            st.info("Phân quyền theo email chỉ có tác dụng khi đã bật đăng nhập bằng tài khoản Microsoft hoặc mã gửi "
                    "qua email (xem mục 3 bên dưới). Vẫn có thể khai báo trước.")
        st.caption("Gán vai trò cho từng email trường (ưu tiên hơn quy tắc trong Secrets). Email không có trong bảng: "
                   "theo quy tắc tên miền / bảng Giáo viên như cũ.")
        df_e = pd.DataFrame([{"Email": e["email"], "Họ tên": e.get("ten", ""),
                              "Vai trò": ten_vt.get(e.get("vai_tro"), ten_vt["user"])} for e in ds_email],
                            columns=["Email", "Họ tên", "Vai trò"])
        sua_e = st.data_editor(
            df_e, key="editor_email_quyen", hide_index=True, width="stretch", num_rows="dynamic",
            column_config={"Email": st.column_config.TextColumn(required=True),
                           "Vai trò": st.column_config.SelectboxColumn(options=list(ten_vt.values()), required=True,
                                                                       default=ten_vt["user"])})
        if st.button("💾 Lưu phân quyền theo email", type="primary"):
            moi, sai = [], []
            for _, r in sua_e.iterrows():
                email = str(r["Email"] or "").strip().lower()
                if not email:
                    continue
                if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", email):
                    sai.append(email)
                    continue
                moi.append({"email": email, "ten": str(r["Họ tên"] or "").strip(),
                            "vai_tro": vt_tu_ten.get(r["Vai trò"], "user")})
            if sai:
                st.error("Email không hợp lệ: " + ", ".join(sai))
            else:
                loi = _luu_tai_khoan(ds_tk, moi)
                if loi:
                    st.error(loi)
                else:
                    ss["_tk_thong_bao"] = [f"✅ Đã lưu phân quyền cho {len(moi)} email."]
                    ss.pop("editor_email_quyen", None)
                    st.rerun()


# ---- Ghi nhớ đăng nhập (cookie có chữ ký) — không phải nhập mã lại khi tải lại trang ----
KHOA_KY_TOKEN = auth.khoa_ky_token(st.secrets)
try:
    SO_NGAY_GHI_NHO = max(int(dict(st.secrets.get("phan_quyen", {})).get("nho_dang_nhap_ngay", 30)), 0)
except Exception:
    SO_NGAY_GHI_NHO = 30
CO_GHI_NHO = bool(KHOA_KY_TOKEN) and SO_NGAY_GHI_NHO > 0


def _chay_js(js: str):
    """Chạy 1 đoạn JavaScript trên trang app (không hiện gì). Lưu ý: KHÔNG dùng ký tự '<'
    trong js — st.html lọc bằng DOMPurify sẽ bỏ cả thẻ script nếu gặp '<' + chữ/số."""
    assert "<" not in js, "JavaScript chèn qua st.html không được chứa ký tự '<'"
    try:
        # Streamlit mới: chạy JavaScript thẳng trên trang app
        st.html(f"<script>{js}</script>", unsafe_allow_javascript=True)
    except TypeError:
        # Streamlit cũ: dùng iframe components (cùng nguồn với app)
        components.html(f"<script>{js}</script>", height=0)


def _js_cookie(gia_tri: str, max_age: int):
    """Ghi / xoá token ghi nhớ đăng nhập trên trình duyệt: cookie + localStorage."""
    ten = auth.TEN_COOKIE
    _chay_js(
        f"var c='{ten}={gia_tri}; path=/; max-age={max_age}; SameSite=Lax'"
        "+(location.protocol==='https:'?'; Secure':'');"
        "document.cookie=c; try{if(window.parent!==window){window.parent.document.cookie=c;}}catch(e){}"
        f"try{{if({max_age}>0){{localStorage.setItem('{ten}','{gia_tri}');}}"
        f"else{{localStorage.removeItem('{ten}');}}}}catch(e){{}}"
    )


def _js_khoi_phuc_dang_nhap():
    """Mở app bằng địa chỉ gốc (không có ?dn=): nếu trình duyệt còn token ghi nhớ
    (localStorage / cookie) thì tự thêm ?dn=<token> vào địa chỉ để app đăng nhập —
    dùng được cả khi máy chủ không nhận được cookie (VD Streamlit Cloud).
    Chặn lặp: mỗi tab chỉ tự chuyển 1 lần trong 15 giây."""
    ten = auth.TEN_COOKIE
    _chay_js(
        "(function(){try{"
        f"var t=localStorage.getItem('{ten}');"
        f"if(!t){{var m=document.cookie.match(/(?:^|;\\s*){ten}=([^;]+)/);if(m){{t=decodeURIComponent(m[1]);}}}}"
        "if(!t){return;}"
        "var u=new URL(location.href);"
        f"if(u.searchParams.get('{THAM_SO_URL}')){{return;}}"
        "var g=+(sessionStorage.getItem('tkb_khoi_phuc')||0);"
        "if(15000>Date.now()-g){return;}"
        "sessionStorage.setItem('tkb_khoi_phuc',String(Date.now()));"
        f"u.searchParams.set('{THAM_SO_URL}',t);location.replace(u.toString());"
        "}catch(e){}})();"
    )


def _ghi_nho(nguon: str, dinh_danh: str):
    """Đánh dấu cần ghi cookie ở lần chạy kế tiếp (sau st.rerun)."""
    if CO_GHI_NHO and st.session_state.get("_muon_ghi_nho", True):
        st.session_state["_cookie_can_ghi"] = auth.tao_token(
            KHOA_KY_TOKEN, nguon, dinh_danh, SO_NGAY_GHI_NHO, time_mod.time())


THAM_SO_URL = "dn"  # ?dn=<token> trên địa chỉ trang — kênh ghi nhớ thứ 2, không cần cookie


def _doc_cookie() -> str:
    try:
        return str(st.context.cookies.get(auth.TEN_COOKIE) or "")
    except Exception:
        return ""


def _doc_tham_so_url() -> str:
    try:
        return str(st.query_params.get(THAM_SO_URL) or "")
    except Exception:
        return ""


def _xoa_tham_so_url():
    try:
        if THAM_SO_URL in st.query_params:
            del st.query_params[THAM_SO_URL]
    except Exception:
        pass


def _nguoi_dung_tu_token(nguon: str, dinh_danh: str) -> dict | None:
    if nguon == "email":
        vai_tro = xac_dinh_vai_tro(dinh_danh)
        if vai_tro:
            return {"ten_dn": dinh_danh, "ten": _ten_hien_thi(dinh_danh, dinh_danh.split("@")[0]),
                    "vai_tro": vai_tro, "nguon": "email"}
    elif nguon == "noi_bo" and dinh_danh in TAI_KHOAN:
        tk = TAI_KHOAN[dinh_danh]
        return {"ten_dn": tk["ten_dn"], "ten": tk["ten"], "vai_tro": tk["vai_tro"], "nguon": "noi_bo"}
    return None


def _chan_doan_ghi_nho() -> list[tuple[str, str]]:
    """Trạng thái 2 kênh ghi nhớ (cookie, địa chỉ trang) — để hiện khi không tự đăng nhập được."""
    ket_qua = []
    for ten_kenh, token in (("Cookie trình duyệt", _doc_cookie()), ("Mã trên địa chỉ trang (?dn=)", _doc_tham_so_url())):
        kq, ly_do = auth.kiem_tra_token(KHOA_KY_TOKEN, token, time_mod.time())
        if kq and not _nguoi_dung_tu_token(*kq):
            ly_do = f"hợp lệ nhưng {kq[1]} không còn quyền"
        ket_qua.append((ten_kenh, "✅ hợp lệ" if kq and not ly_do else f"❌ {ly_do}"))
    return ket_qua


def _dang_nhap_tu_cookie():
    """Tự đăng nhập bằng cookie hoặc ?dn= trên địa chỉ trang (còn hạn) — quyền được
    kiểm tra lại theo dữ liệu hiện tại."""
    if not CO_GHI_NHO or st.session_state.get("_da_dang_xuat"):
        return
    for token in (_doc_cookie(), _doc_tham_so_url()):
        kq = auth.doc_token(KHOA_KY_TOKEN, token, time_mod.time())
        nguoi_dung = _nguoi_dung_tu_token(*kq) if kq else None
        if nguoi_dung:
            st.session_state.nguoi_dung = nguoi_dung
            # đảm bảo cả 2 kênh đều có token cho lần tải lại sau
            st.session_state["_cookie_can_ghi"] = token
            return
    if _doc_tham_so_url() or _doc_cookie():
        # có token nhưng không dùng được (hết hạn / sai / mất quyền) -> xoá ở trình duyệt,
        # tránh việc tự khôi phục chuyển trang lặp lại
        _xoa_tham_so_url()
        st.session_state["_cookie_can_xoa"] = True


def _o_ghi_nho(key: str):
    if CO_GHI_NHO:
        st.session_state["_muon_ghi_nho"] = st.checkbox(
            f"Ghi nhớ đăng nhập trên máy này ({SO_NGAY_GHI_NHO} ngày)", value=True, key=key,
            help="Bỏ chọn nếu đang dùng máy tính chung.")


@st.cache_resource
def _dem_dang_nhap_sai() -> dict:
    """Đếm số lần sai mật khẩu theo tên đăng nhập, dùng chung mọi phiên."""
    return {}


def _email_microsoft() -> str:
    """Email của người đã đăng nhập Microsoft (st.user), '' nếu chưa."""
    try:
        if not st.user.is_logged_in:
            return ""
        return str(st.user.get("email") or st.user.get("preferred_username")
                   or st.user.get("upn") or "").strip().lower()
    except Exception:
        return ""


def _form_tai_khoan_noi_bo():
    with st.form("form_dang_nhap"):
        ten_dn = st.text_input("Tên đăng nhập")
        mat_khau = st.text_input("Mật khẩu", type="password")
        _o_ghi_nho("ghi_nho_noi_bo")
        dang_nhap = st.form_submit_button("Đăng nhập", width="stretch",
                                          type="secondary" if DANG_NHAP_MS else "primary")
    if dang_nhap:
        dem = _dem_dang_nhap_sai()
        khoa = (ten_dn or "").strip().lower()
        so_lan, khoa_den = dem.get(khoa, (0, 0.0))
        if time_mod.time() < khoa_den:
            st.error(f"Sai mật khẩu quá nhiều lần — thử lại sau {int(khoa_den - time_mod.time()) + 1} giây.")
            return
        nguoi_dung = auth.xac_thuc(TAI_KHOAN, ten_dn, mat_khau)
        if nguoi_dung:
            dem.pop(khoa, None)
            st.session_state.nguoi_dung = {**nguoi_dung, "nguon": "noi_bo"}
            _ghi_nho("noi_bo", nguoi_dung["ten_dn"])
            st.rerun()
        so_lan += 1
        dem[khoa] = (0, time_mod.time() + 60) if so_lan >= 5 else (so_lan, 0.0)
        st.error("Sai tên đăng nhập hoặc mật khẩu.")


@st.cache_resource
def _kho_otp() -> auth.KhoMaOTP:
    return auth.KhoMaOTP()


def _form_ma_email():
    """Đăng nhập bằng mã 6 số gửi vào email trường (qua flow Power Automate)."""
    email_cho = st.session_state.get("_otp_email")
    if not email_cho:
        with st.form("form_otp_email"):
            email = st.text_input("Email của trường", placeholder="ten.giaovien@truong.edu.vn")
            gui = st.form_submit_button("📨 Gửi mã đăng nhập", type="primary", width="stretch")
        if gui:
            email = (email or "").strip().lower()
            if not xac_dinh_vai_tro(email):
                st.error("Email này không thuộc trường hoặc chưa được cấp quyền.")
                return
            ma, ly_do = _kho_otp().tao_ma(email, time_mod.time())
            if not ma:
                st.error(ly_do)
                return
            try:
                r = requests.post(PHAN_QUYEN["otp_url"], timeout=60, json={
                    "email": email, "ma": ma, "het_han_phut": auth.KhoMaOTP.HAN_PHUT,
                    "ten_truong": st.session_state.get("cfg_school_name") or "",
                })
                if r.status_code >= 300:
                    raise requests.RequestException(f"flow trả lỗi {r.status_code}: {r.text[:200]}")
            except requests.RequestException as e:
                _kho_otp().huy_ma(email)
                st.error(f"Không gửi được email chứa mã: {e}")
                return
            st.session_state["_otp_email"] = email
            st.rerun()
        return

    st.info(f"Đã gửi mã 6 số tới **{email_cho}** — kiểm tra hộp thư Outlook "
            f"(cả mục Thư rác/Other). Mã có hiệu lực {auth.KhoMaOTP.HAN_PHUT} phút.")
    with st.form("form_otp_ma"):
        ma = st.text_input("Mã đăng nhập", max_chars=6)
        _o_ghi_nho("ghi_nho_otp")
        xac_nhan = st.form_submit_button("Đăng nhập", type="primary", width="stretch")
    if xac_nhan:
        dung, ly_do = _kho_otp().kiem_tra(email_cho, ma, time_mod.time())
        if dung:
            st.session_state.pop("_otp_email", None)
            st.session_state.nguoi_dung = {
                "ten_dn": email_cho, "ten": _ten_hien_thi(email_cho, email_cho.split("@")[0]),
                "vai_tro": xac_dinh_vai_tro(email_cho) or "user", "nguon": "email",
            }
            _ghi_nho("email", email_cho)
            st.rerun()
        st.error(ly_do)
    if st.button("↩ Đổi email / gửi lại mã", width="stretch"):
        st.session_state.pop("_otp_email", None)
        st.rerun()


def _o_chan_doan():
    if CO_GHI_NHO and not st.session_state.get("_da_dang_xuat"):
        with st.expander("🔧 Đã tick ghi nhớ mà vẫn phải đăng nhập lại?"):
            for ten_kenh, trang_thai in _chan_doan_ghi_nho():
                st.markdown(f"- **{ten_kenh}**: {trang_thai}")
            st.caption("Trình duyệt còn lưu đăng nhập thì mở địa chỉ gốc app sẽ tự chuyển sang địa chỉ có "
                       "'?dn=...' và đăng nhập. Nếu cả 2 kênh đều 'không có': trình duyệt đã xoá dữ liệu "
                       "trang (chế độ ẩn danh, xoá lịch sử, hoặc chưa tick ghi nhớ).")


def man_hinh_dang_nhap():
    hien_hero("🏫 Hệ thống Quản lý Trường học",
              "Thời khoá biểu · Phòng thi · Coi thi · Dạy thay — đăng nhập để xem lịch của bạn.")
    _, giua, _ = st.columns([1, 1.3, 1])
    with giua:
        st.markdown('<div class="login-title">🔐 Đăng nhập</div>', unsafe_allow_html=True)
        if TAI_KHOAN_LOI:
            st.error(f"Chưa đọc được danh sách tài khoản đã lưu ({TAI_KHOAN_LOI}). Để an toàn, chỉ tài khoản khai "
                     "báo trong Secrets / email đăng nhập được cho tới khi đọc lại được.")
            if st.button("🔄 Đọc lại danh sách tài khoản", width="stretch"):
                nap_ban("tai_khoan", bat_buoc=True)
                st.rerun()
        if DANG_NHAP_OTP:
            st.caption("Nhập email của trường, hệ thống gửi mã đăng nhập vào hộp thư Outlook của bạn.")
            _form_ma_email()
            if TAI_KHOAN:
                with st.expander("Đăng nhập bằng tài khoản nội bộ"):
                    _form_tai_khoan_noi_bo()
        elif DANG_NHAP_MS:
            st.caption("Giáo viên đăng nhập bằng tài khoản email Outlook (Microsoft 365) của trường.")
            if st.button("🟦 Đăng nhập bằng tài khoản Microsoft của trường", type="primary",
                         width="stretch"):
                st.login()
            if TAI_KHOAN:
                with st.expander("Đăng nhập bằng tài khoản nội bộ"):
                    _form_tai_khoan_noi_bo()
        else:
            _form_tai_khoan_noi_bo()
        _o_chan_doan()


if BAT_DANG_NHAP and not st.session_state.get("nguoi_dung"):
    _dang_nhap_tu_cookie()

if BAT_DANG_NHAP and not st.session_state.get("nguoi_dung") and DANG_NHAP_MS:
    _email = _email_microsoft()
    if _email:
        _vai_tro = xac_dinh_vai_tro(_email)
        if _vai_tro:
            st.session_state.nguoi_dung = {
                "ten_dn": _email, "ten": _ten_hien_thi(_email, str(st.user.get("name") or _email)),
                "vai_tro": _vai_tro, "nguon": "microsoft",
            }
        else:
            _, giua, _ = st.columns([1, 1.3, 1])
            with giua:
                st.error(f"Tài khoản **{_email}** chưa được cấp quyền sử dụng ứng dụng. "
                         "Liên hệ quản trị viên, hoặc đăng nhập bằng email của trường.")
                if st.button("🔄 Đăng nhập bằng tài khoản khác", width="stretch"):
                    st.logout()
            hien_chan_trang()
            st.stop()

if BAT_DANG_NHAP and not st.session_state.get("nguoi_dung"):
    if st.session_state.pop("_cookie_can_xoa", False):
        _js_cookie("", 0)
    elif CO_GHI_NHO and not st.session_state.get("_da_dang_xuat"):
        _js_khoi_phuc_dang_nhap()
    man_hinh_dang_nhap()
    hien_chan_trang()
    st.stop()

if st.session_state.get("_cookie_can_ghi"):
    _token_ghi = st.session_state.pop("_cookie_can_ghi")
    if _doc_cookie() != _token_ghi:
        _js_cookie(_token_ghi, SO_NGAY_GHI_NHO * 86400)
    if _doc_tham_so_url() != _token_ghi:
        try:
            st.query_params[THAM_SO_URL] = _token_ghi
        except Exception:
            pass

NGUOI_DUNG = st.session_state.get("nguoi_dung") or {
    "ten_dn": "", "ten": "Chưa bật đăng nhập", "vai_tro": "admin",
}
LA_QUAN_TRI = NGUOI_DUNG["vai_tro"] == "admin"            # toàn quyền (SharePoint, tài khoản, công bố)
LA_ADMIN = NGUOI_DUNG["vai_tro"] in auth.VAI_TRO_BIEN_TAP   # được nhập liệu / chỉnh sửa (trong module của mình)

# Nạp dữ liệu vào phiên: user luôn theo bản CÔNG BỐ mới nhất; admin nạp 1 lần
# lúc mở app bản mới hơn giữa BẢN NHÁP (nút 💾 Lưu) và bản công bố — không đè
# dữ liệu admin đang chỉnh sửa trong phiên.
_goi_cong_bo = nap_ban_cong_bo()
if LA_ADMIN and st.session_state.get("_ban_cong_bo_da_nap") is None:
    _goi_nhap = nap_ban("ban_nhap")
    if _goi_nhap and (not _goi_cong_bo
                      or str(_goi_nhap.get("thoi_gian_luu", "")) >= str(_goi_cong_bo.get("thoi_gian_luu", ""))):
        _goi_cong_bo = _goi_nhap
if _goi_cong_bo:
    _phien_cb = _goi_cong_bo.get("thoi_gian_luu")
    _da_nap = st.session_state.get("_ban_cong_bo_da_nap")
    if _da_nap is None or (not LA_ADMIN and _da_nap != _phien_cb):
        try:
            storage.giai_nen(_goi_cong_bo, st.session_state, TimetableResult, SchoolClass, ScheduleConfig)
            st.session_state["_ban_cong_bo_da_nap"] = _phien_cb
        except (storage.LoiLuuTru, ValueError, KeyError) as e:
            st.session_state["_ban_cong_bo_da_nap"] = _phien_cb
            if LA_ADMIN:
                st.warning(f"Không nạp được bản công bố: {e}")

if not set(COT_GIAO_VIEN).issubset(st.session_state.teachers.columns):
    st.session_state.teachers = chuan_hoa_bang_gv(st.session_state.teachers)
    st.session_state.pop("editor_teachers", None)

# Giá trị cấu hình gắn với widget: khởi tạo mặc định 1 lần, và gán lại mỗi
# lần chạy để Streamlit KHÔNG xoá mất khi người dùng chuyển sang module khác
# (widget không được hiển thị thì Streamlit dọn state của nó).
CFG_DEFAULTS = dict(
    cfg_num_days=6, cfg_periods_per_day=5, cfg_morning_count=3, cfg_max_seconds=30,
    cfg_school_name="",
    tn_suc_chua=24, tn_si_so_min=12, tn_tien_to="", tn_so_bat_dau=1, tn_ten_phong="", tn_toi_uu=True,
    tn_sbd_chung=True, tn_chia_deu=True, tn_ten_truong="TRƯỜNG TH, THCS VÀ THPT TÂN PHÚ",
    tn_ten_ky_thi="THI THỬ TỐT NGHIỆP THPT", tn_don_vi="SỞ GIÁO DỤC VÀ ĐÀO TẠO THÀNH PHỐ HỒ CHÍ MINH",
    tn_mon_tieu_de=False, tn_so_cot=4, tn_so_hang=0, tn_tach_1_mon=True, tn_ghep_1_mon=True, tn_so_do_ten=False, tn_uu_tien_mon="🚪 Ít phòng nhất, rồi gom môn chỉ thi 1 lần tối đa",
    tn_cach_ca1="⚡ Tự động tối ưu", tn_ca1_cap="", tn_ghep_mon1=True, tn_max_mon2=2, tn_max_mon_ca=0, tn_max_cung_lop=0,
)
for key, default in CFG_DEFAULTS.items():
    st.session_state[key] = st.session_state.get(key, default)
# tuỳ chọn các tab xếp phòng thi (được tự lưu): gán lại mỗi lần chạy để không mất khi chuyển module
for key in [k for k in list(st.session_state.keys()) if storage.la_khoa_cau_hinh(k) and k not in CFG_DEFAULTS]:
    try:
        st.session_state[key] = st.session_state[key]
    except Exception:
        pass


def _loc_chon(key: str, tuy_chon: list):
    """Giá trị đã lưu của ô chọn nhiều: bỏ mục không còn trong danh sách (tránh lỗi khi dữ liệu đổi)."""
    if isinstance(st.session_state.get(key), list):
        st.session_state[key] = [x for x in st.session_state[key] if x in tuy_chon]

num_days = st.session_state.get("cfg_num_days", 6)
periods_per_day = st.session_state.get("cfg_periods_per_day", 5)
morning_count = st.session_state.get("cfg_morning_count", 3)
max_seconds = st.session_state.get("cfg_max_seconds", 30)
school_name = st.session_state.get("cfg_school_name", "")

dept_names = [d for d in st.session_state.departments["Tên tổ"].dropna().tolist() if str(d).strip()]
teacher_names = [t for t in st.session_state.teachers["Tên giáo viên"].dropna().tolist() if str(t).strip()]
class_names = [c for c in st.session_state.classes["Tên lớp"].dropna().tolist() if str(c).strip()]
room_types = [r for r in st.session_state.rooms["Loại phòng"].dropna().tolist() if str(r).strip()]
class_to_grade = {
    row["Tên lớp"]: row["Khối"]
    for _, row in st.session_state.classes.dropna(subset=["Tên lớp", "Khối"]).iterrows()
}
teacher_to_dept = {
    row["Tên giáo viên"]: (row.get("Tổ chuyên môn") or "")
    for _, row in st.session_state.teachers.dropna(subset=["Tên giáo viên"]).iterrows()
}

# =======================================================================
# SIDEBAR — thanh dọc chuyển giữa 3 module lớn
# =======================================================================
with st.sidebar:
    st.markdown(
        '<div class="sidebar-brand">🏫 Quản lý Trường học'
        f'<span class="phien-ban">v{phien_ban.PHIEN_BAN}</span></div>',
        unsafe_allow_html=True,
    )
    MODULE_ADMIN = [
        "📅 Xếp Thời Khoá Biểu",
        "🪑 Xếp Phòng Thi",
        "🔐 Ghép điểm mã phách",
        "🔄 Phân Công Dạy Thay",
        "☁️ Lưu trữ SharePoint",
        "👥 Tài khoản & Công bố",
        "👤 Lịch của tôi",
    ]
    MODULE_USER = ["👤 Lịch của tôi"]
    TEN_MODULE_USER = {
        "📅 Xếp Thời Khoá Biểu": "📅 Thời khoá biểu",
        "🪑 Xếp Phòng Thi": "🪑 Phòng thi",
        "🔄 Phân Công Dạy Thay": "🔄 Lịch dạy thay",
    }
    ds_module = (MODULE_ADMIN if LA_QUAN_TRI else
                 auth.MODULE_THEO_VAI_TRO.get(NGUOI_DUNG["vai_tro"], MODULE_USER))
    if st.session_state.get("active_module") not in ds_module:
        st.session_state.pop("active_module", None)
    module = st.radio(
        "CHỌN MODULE", ds_module, key="active_module", label_visibility="visible",
        format_func=lambda m: m if LA_ADMIN else TEN_MODULE_USER.get(m, m),
    )
    st.divider()
    # ---- trạng thái lưu: 1 dòng gọn ----
    if LA_ADMIN:
        _loi_nap_sp = nap_sharepoint_loi()
        _bo = _bo_tu_luu()
        _tt = _bo["trang_thai"]
        _goi_nhap_hien = _kho_ban()["ban_nhap"]["goi"]
        if _loi_nap_sp:
            st.error(f"⚠️ Chưa đọc được dữ liệu trên SharePoint ({_loi_nap_sp}). Tạm KHÔNG ghi lên SharePoint để "
                     "không ghi đè; thay đổi được giữ tạm trên máy chủ.")
            if st.button("🔄 Đọc lại từ SharePoint", width="stretch"):
                nap_ban("ban_nhap", bat_buoc=True)
                st.session_state["_ban_cong_bo_da_nap"] = None
                st.session_state.pop("_van_tay_da_luu", None)
                st.rerun()
        elif _ds_ket_noi_luu_tru() and _tt["loi"]:
            st.error("⚠️ Lưu lên SharePoint lỗi: " + " | ".join(_tt["loi"])[:600])
            _site_url = re.search(r"site: (https?://[^\s|]+?)\.?(?:\s|$)", " | ".join(_tt["loi"]))
            if _site_url:
                st.link_button("🌐 Mở site SharePoint của app", _site_url.group(1), width="stretch")
        else:
            if not _ds_ket_noi_luu_tru():
                _dong = "⚠️ Chưa nối SharePoint — dữ liệu mất khi app khởi động lại"
            elif _bo["dang_chay"] or _bo["cho"]:
                _dong = "☁️ Đang lưu lên SharePoint…"
            elif _tt["luc"]:
                _dong = f"☁️ Đã tự động lưu lên SharePoint lúc {_tt['luc'][:5]}"
            elif _goi_nhap_hien:
                _dong = ("☁️ Đã lưu lên SharePoint lúc "
                         + str(_goi_nhap_hien.get("thoi_gian_luu", "")).replace("T", " ")[11:16])
            else:
                _dong = "☁️ Tự động lưu lên SharePoint khi có thay đổi"
            st.caption(_dong)
        if st.button("💾 Lưu ngay", type="primary", width="stretch",
                     help="Lưu toàn bộ cấu hình, bảng dữ liệu và kết quả ngay (bình thường app tự lưu sau mỗi thay "
                          "đổi). Giáo viên KHÔNG thấy bản này — muốn giáo viên thấy: 📢 Công bố."):
            _goi_luu = storage.dong_goi(st.session_state)
            _goi_luu["nguoi_luu"] = NGUOI_DUNG["ten"]
            _da_luu, _loi_luu = luu_ban_nhap(_goi_luu)
            st.session_state["_ban_cong_bo_da_nap"] = _goi_luu["thoi_gian_luu"]
            st.session_state["_van_tay_da_luu"] = van_tay_goi(_goi_luu)
            if not _loi_luu:
                _bo_tu_luu()["trang_thai"] = {"luc": datetime.now(storage.GIO_VN).strftime("%H:%M:%S %d/%m/%Y"),
                                              "phien": _goi_luu["thoi_gian_luu"], "ok": _da_luu, "loi": []}
            st.toast("Đã lưu cấu hình & dữ liệu", icon="💾")
            for _e in _loi_luu:
                st.warning(_e)

    # ---- người dùng ----
    if BAT_DANG_NHAP:
        st.markdown(f"<div class='nguoi-dung'>👤 <b>{html.escape(NGUOI_DUNG['ten'])}</b><br/>"
                    f"<span>{html.escape(TEN_VAI_TRO[NGUOI_DUNG['vai_tro']])}</span></div>", unsafe_allow_html=True)
        if st.button("🚪 Đăng xuất", width="stretch"):
            dang_xuat_ms = NGUOI_DUNG.get("nguon") == "microsoft"
            for k in list(st.session_state.keys()):
                del st.session_state[k]
            # không tự đăng nhập lại từ cookie trong phiên này, và xoá cookie ghi nhớ
            st.session_state["_da_dang_xuat"] = True
            st.session_state["_cookie_can_xoa"] = True
            _xoa_tham_so_url()
            if dang_xuat_ms:
                st.logout()  # xoá cookie đăng nhập Microsoft
            st.rerun()
    else:
        st.caption("🔓 Chưa bật đăng nhập (module 👥)")
    _goi_hien_tai = _kho_cong_bo()["goi"]
    st.caption(f"📆 TKB áp dụng từ **{st.session_state.tuan_bat_dau.strftime('%d/%m/%Y')}**"
               + (f" · 📢 công bố {str(_goi_hien_tai.get('thoi_gian_luu', '')).replace('T', ' ')[:16]}"
                  if _goi_hien_tai else ""))
    if LA_QUAN_TRI:
        with st.expander("⚙️ Nâng cao"):
            if LA_QUAN_TRI and st.button("↺ Khôi phục dữ liệu mẫu (toàn bộ)", width="stretch"):
                st.session_state["_xac_nhan_mau"] = True
            _xac_nhan_mau = False
            if st.session_state.get("_xac_nhan_mau"):
                st.warning("Thay TOÀN BỘ dữ liệu & cấu hình hiện tại bằng dữ liệu mẫu? Bản đã lưu trên SharePoint "
                           "cũng sẽ bị ghi đè.")
                _x1, _x2 = st.columns(2)
                if _x1.button("Xoá & dùng mẫu", type="primary", width="stretch"):
                    st.session_state.pop("_xac_nhan_mau", None)
                    _xac_nhan_mau = True
                if _x2.button("Huỷ", width="stretch"):
                    st.session_state.pop("_xac_nhan_mau", None)
                    st.rerun()
            if _xac_nhan_mau:
                for key, default in DEFAULTS.items():
                    st.session_state[key] = default.copy() if hasattr(default, "copy") else default
                for key, default in DEFAULT_CONSTRAINT_TOGGLES.items():
                    st.session_state[key] = default
                st.session_state.result = None
                st.session_state.solutions_history = []
                st.session_state.selected_solution_idx = 0
                st.session_state.exam_results = {}
                st.session_state.exam_all_students = []
                st.session_state.substitutions = {}
                st.session_state.pop("exam_proctors", None)
                for k in ("editor_grade_times", "editor_exam_students", "editor_exam_subjects",
                          "editor_teachers", "editor_exam_proctors"):
                    st.session_state.pop(k, None)
                st.rerun()
    st.caption("🌗 **Nền sáng / tối:** bấm **⋮** (góc phải trên) → **Settings** → *Choose app theme* → Light / Dark / "
               "System.")
    with st.popover(f"🆕 Phiên bản {phien_ban.PHIEN_BAN} · {phien_ban.NGAY_PHAT_HANH}", width="stretch"):
        for _pb, _ngay, _muc in phien_ban.LICH_SU[:6]:
            st.markdown(f"**{_pb}** — {_ngay}\n" + "\n".join(f"- {m}" for m in _muc))

MO_TA_MODULE = {   # 1 câu ngắn dưới tiêu đề mỗi module
    "📅 Xếp Thời Khoá Biểu": ("📅 Xếp thời khoá biểu",
        "Nhập dữ liệu ở các tab ① ② ③ → tab <b>④ Xếp lịch & Kết quả</b> → xuất file, 📢 công bố."),
    "🪑 Xếp Phòng Thi": ("🪑 Xếp phòng thi & coi thi", "Thi tại lớp theo khối · môn lựa chọn · môn lựa chọn + thi tốt nghiệp khối 12."),
    "🔐 Ghép điểm mã phách": ("🔐 Ghép điểm theo mã phách",
        "<b>① Dữ liệu vào → ② Kiểm tra → ③ Xuất điểm → ④ Đưa điểm lên vnEdu</b> — điểm thi theo mã phách về từng học sinh, từng lớp."),
    "🔄 Phân Công Dạy Thay": ("🔄 Phân công dạy thay",
        "Chọn ngày và giáo viên nghỉ — app gợi ý giáo viên trống tiết, ưu tiên cùng môn."),
    "☁️ Lưu trữ SharePoint": ("☁️ Lưu trữ SharePoint", "Kết nối, đồng bộ List và sao lưu dữ liệu."),
    "👥 Tài khoản & Công bố": ("👥 Tài khoản & Công bố", "Công bố cho giáo viên, tài khoản và phân quyền."),
    "👤 Lịch của tôi": ("👤 Lịch của tôi",
        f"Xin chào <b>{html.escape(NGUOI_DUNG.get('ten') or '')}</b> — TKB, lớp chủ nhiệm, coi thi, dạy thay."),
}
_tieu_de_mod, _mo_ta_mod = MO_TA_MODULE.get(module, (module, ""))
if LA_ADMIN:
    dong_bo_phan_cong()
_nhan_hero = [school_name, f"📆 Áp dụng từ {st.session_state.tuan_bat_dau.strftime('%d/%m/%Y')}"]
if LA_ADMIN and module == "📅 Xếp Thời Khoá Biểu":   # 4 bước gọn trong băng tiêu đề (không lặp lại hàng ô lớn)
    _ss = st.session_state
    _kq = _ss.get("result")
    _da_xep = _kq is not None and _kq.status not in ("INFEASIBLE", "ERROR")
    _n_lop, _n_gv = _so_dong(_ss.classes, "Tên lớp"), _so_dong(_ss.teachers, "Tên giáo viên")
    _tong_tiet = int(pd.to_numeric(_ss.activities.get("Số tiết/tuần"), errors="coerce").fillna(0).sum())
    _mo_ta_mod = ""
    _nhan_hero = [_nhan_hero[1],
                  f"① {_ss.get('cfg_num_days', 6)} ngày · {_ss.get('cfg_periods_per_day', 5)} tiết",
                  f"② {_n_lop} lớp · {_n_gv} GV",
                  f"③ {_so_dong(_ss.activities, 'Tên hoạt động')} phân công · {_tong_tiet} tiết",
                  f"④ {'✓ ' + str(len(_kq.lessons)) + ' tiết đã xếp' if _da_xep else 'chưa xếp'}"]
hien_hero(_tieu_de_mod, _mo_ta_mod, _nhan_hero)

# ---------------------------------------------------------------------
# PHÂN HỆ XẾP PHÒNG THI TỐT NGHIỆP (khối 12) — tab trong module Xếp phòng thi
# ---------------------------------------------------------------------
TRUONG_MAC_DINH = "TRƯỜNG TH, THCS VÀ THPT TÂN PHÚ"
DON_VI_MAC_DINH = "SỞ GIÁO DỤC VÀ ĐÀO TẠO THÀNH PHỐ HỒ CHÍ MINH"


def _tieu_de_mau(thi_thu_tn: bool = False) -> tuple:
    """(tên trường, tên kỳ thi, đơn vị chủ quản, ghi môn vào tiêu đề) cho mẫu in danh sách phòng / sơ đồ / Excel.
    Kỳ kiểm tra (mọi tab trừ thi thử TN): lấy ô 🖨️ Tiêu đề in trên file; thi thử TN: thiết lập riêng của tab đó.
    Ô để trống -> dùng giá trị mặc định, không in thiếu dòng tên trường."""
    ss = st.session_state
    p = "tn_" if thi_thu_tn else "exam_"
    lay = lambda k: str(ss.get(p + k) or ss.get("tn_" + k) or "").strip().upper()   # noqa: E731
    return (lay("ten_truong") or TRUONG_MAC_DINH,
            str(ss.get(p + "ten_ky_thi") or "").strip().upper(),
            lay("don_vi") or DON_VI_MAC_DINH,
            bool(ss.get("tn_mon_tieu_de")))


def khung_tieu_de_in(boc: bool = True):
    """Tiêu đề in trên mọi file xuất của kỳ kiểm tra (mẫu in phòng, sơ đồ, tổng hợp, báo cáo…)."""
    ss = st.session_state
    if not ss.get("exam_ten_ky_thi"):
        lich = ss.get("lich_kt")
        d0 = next((lk.ngay_cua(v) for v in lich["Ngày"] if lk.ngay_cua(v)), None) \
            if isinstance(lich, pd.DataFrame) and not lich.empty else None
        nam = (f" - NĂM HỌC {d0.year}-{d0.year + 1}" if d0.month >= 8 else f" - NĂM HỌC {d0.year - 1}-{d0.year}") \
            if d0 else ""
        ss["exam_ten_ky_thi"] = f"KIỂM TRA CUỐI HỌC KÌ I{nam}"
    if not ss.get("exam_ten_truong"):
        ss["exam_ten_truong"] = str(ss.get("tn_ten_truong") or TRUONG_MAC_DINH)
    if not ss.get("exam_don_vi"):
        ss["exam_don_vi"] = str(ss.get("tn_don_vi") or DON_VI_MAC_DINH)
    with (st.container(border=True) if boc else contextlib.nullcontext()):
        st.markdown("**🖨️ Tiêu đề in trên file** — dùng cho mọi file xuất của kỳ kiểm tra (danh sách phòng, sơ đồ, "
                    "tổng hợp, báo cáo)")
        c1, c2, c3 = st.columns([3, 2, 2])
        c1.text_input("Tên kỳ thi", key="exam_ten_ky_thi", help="VD: KIỂM TRA CUỐI HỌC KÌ I - NĂM HỌC 2026-2027")
        c2.text_input("Tên trường", key="exam_ten_truong")
        c3.text_input("Đơn vị chủ quản", key="exam_don_vi")


def _the_toan_van(ds_phong, kq_tc=None):
    """Kết quả xếp phòng Toán – Ngữ văn: dùng SBD của phòng môn tự chọn (nếu có), chia đều các phòng."""
    ss = st.session_state
    sbd_tc = (kq_tc or {}).get("sbd_theo_dong") or None
    st.toggle("⚖️ Chia đều sĩ số các phòng (khuyến nghị)", key="tn_chia_deu",
              help="Bật: sĩ số đều nhau, không phòng nào quá đông — có danh sách phòng thì dùng hết các phòng (theo "
                   "mức ưu tiên). Tắt: xếp kín lần lượt từng phòng (ít phòng nhất).")
    kq = tn.xep_phong_abc(ss.tn_hoc_sinh, suc_chua=int(ss.tn_suc_chua), tien_to_sbd=str(ss.tn_tien_to or "").strip(),
                          so_bat_dau=int(ss.tn_so_bat_dau), phong_thi=ds_phong, chia_deu=bool(ss.tn_chia_deu),
                          uu_tien_phong=tn.uu_tien_tu_bang(ss.tn_phong) or None,
                          sbd_cho=sbd_tc)
    phong, hs = kq["phong"], kq["hoc_sinh"]
    if phong.empty:
        st.warning("Chưa có học sinh.")
        return kq
    hien_o_so_lieu([
        ("sky", "🧑‍🎓", len(hs), "Học sinh dự thi", "Toán & Ngữ văn"),
        ("mint", "🚪", len(phong), "Phòng thi", f"Tổng {int(phong['Sức chứa'].sum())} chỗ"),
        ("yellow", "🔤", f"{hs['SBD'].iloc[0]} → {hs['SBD'].iloc[-1]}", "Số báo danh",
         "Lấy từ phòng môn tự chọn" if sbd_tc else "Theo vần ABC"),
        ("coral", "⚖️", f"{int(phong['Sĩ số'].min())} – {int(phong['Sĩ số'].max())}", "Sĩ số mỗi phòng",
         "Chia đều" if ss.tn_chia_deu else "Xếp kín lần lượt"),
    ])
    for cb in kq["canh_bao"]:
        st.warning(cb)
    with the_khung():
        section_header("4a", "Phòng thi Toán – Ngữ văn",
                       ("Mỗi em giữ <b>đúng SBD</b> của phòng môn tự chọn; học sinh xếp theo thứ tự SBD"
                        if sbd_tc else "Học sinh sắp theo <b>tên</b>, rồi <b>họ đệm</b> (thứ tự chữ cái tiếng Việt)")
                       + (" và <b>chia đều</b> sĩ số các phòng (có danh sách phòng thì dùng hết các phòng đã nhập)."
                          if ss.tn_chia_deu else ", xếp kín lần lượt từng phòng."))
        st.dataframe(phong, width="stretch", hide_index=True)
        if kq["phong_trong"]:
            st.caption("🚪 Phòng không dùng tới: " + ", ".join(f"{t} ({c} chỗ)" for t, c in kq["phong_trong"]))
        _xem_phong_tn(kq, tn.trang_toan_van(kq), "tn_tv_xem_phong")
    return kq


UU_TIEN_TC = {"🚪 Ít phòng nhất, rồi gom môn chỉ thi 1 lần tối đa": tn.UU_TIEN_PHONG,
              "🎯 Gom môn chỉ thi 1 lần trước (có thể thêm phòng)": tn.UU_TIEN_MON}


CACH_CA1 = ["⚡ Tự động tối ưu", "✍️ Tự chọn môn thi ca 1 theo cặp môn"]


@st.cache_data(show_spinner="⚡ Đang tối ưu xếp phòng… (tối đa khoảng 20 giây)", max_entries=24)
def _xep_tc(df, mon1_theo_cap=None, **kw):
    """xep_phong có nhớ kết quả (bộ giải mất vài giây) — chỉ giải lại khi dữ liệu / tuỳ chọn đổi."""
    pa = {frozenset(k.split("|")): v for k, v in (mon1_theo_cap or {}).items()} or None
    ghep_1 = kw.pop("ghep_1_mon", True)
    lap_1 = kw.pop("lap_day_1_mon", False)
    dien_1 = kw.pop("dien_truoc_1_mon", False)
    if kw.pop("tach_1_mon", False):   # thí sinh thi 1 môn: ngồi chung phòng riêng theo môn / lấp đầy chỗ trống
        return tn.xep_phong_tach_1_mon(df, ghep_2_mon=ghep_1, lap_day=lap_1, dien_truoc=dien_1, mon1_theo_cap=pa, **kw)
    return tn.xep_phong(df, mon1_theo_cap=pa, **kw)


def _xep_tc_pa(df, pa, **kw):
    return _xep_tc(df, mon1_theo_cap={"|".join(sorted(k)): v for k, v in pa.items()} if pa else None, **kw)


def _phuong_an_tu_chon(tham_so: dict, sbd_chung) -> dict:
    """Bảng cặp môn để thầy/cô chọn môn thi số 1 (ca 1) -> {frozenset(cặp): môn thi số 1}."""
    ss = st.session_state
    if st.button("⚡ Tự động xếp (điền bảng theo phương án tối ưu)", key="tn_dien_tu_dong", type="primary",
                 help="App tìm phương án tốt nhất theo các ràng buộc ở trên (mỗi phòng 1 môn thi số 1, tối đa N môn "
                      "thi số 2, ít phòng nhất…), mỗi cặp môn 1 hướng, rồi điền vào bảng để thầy/cô sửa tiếp."):
        tu_dong = _xep_tc(ss.tn_hoc_sinh, khong_tach_cap=True, **tham_so)
        dem = defaultdict(Counter)
        for _, r in tu_dong["hoc_sinh"].iterrows():
            if r["Môn 2"] and " + " not in r["Môn 2"]:
                dem[frozenset((r["Môn 1"], r["Môn 2"]))][r["Môn 1"]] += 1
        ss.tn_ca1_cap = tn.phuong_an_sang_chuoi({k: c.most_common(1)[0][0] for k, c in dem.items()})
        ss.pop("editor_tn_ca1", None)
    bang = tn.cap_mon(ss.tn_hoc_sinh, tn.phuong_an_tu_chuoi(ss.get("tn_ca1_cap", "")))
    mon_ds = sorted({m for c in bang["Cặp môn"] for m in c.split(" – ")})
    sua = bang_nhap(
        bang, key="editor_tn_ca1", hide_index=True, width="stretch", disabled=["Cặp môn", "Số HS"],
        column_config={"Môn thi số 1": st.column_config.SelectboxColumn(
            "Môn thi số 1 (ca 1)", options=mon_ds, required=True,
            help="Chọn 1 trong 2 môn của cặp; môn còn lại thi ca 2.")},
    )
    sai = [r["Cặp môn"] for _, r in sua.iterrows() if r["Môn thi số 1"] not in r["Cặp môn"].split(" – ")]
    if sai:
        st.warning("Môn thi số 1 phải là 1 trong 2 môn của cặp — đang dùng môn đông hơn cho: " + ", ".join(sai))
    pa = tn.phuong_an_tu_bang(sua)
    ss.tn_ca1_cap = tn.phuong_an_sang_chuoi(pa)
    return pa


def _buoc_thi_html(cac_buoc: list[tuple]) -> str:
    """Thanh tiến trình các bước: [(số, tên, mô tả trạng thái, xong?)]."""
    o = []
    for so, ten, mo_ta, xong in cac_buoc:
        o.append(f"<div class='buoc {'xong' if xong else 'cho'}'><div class='so'>{'✓' if xong else so}</div>"
                 f"<div><div class='ten'>{html.escape(ten)}</div><div class='mo-ta'>{html.escape(mo_ta)}</div></div></div>")
    return "<div class='thanh-buoc'>" + "<div class='noi'></div>".join(o) + "</div>"


def _gop_cac_sheet(xl: dict) -> pd.DataFrame:
    """File nhiều sheet cùng mẫu (VD DSHS vnEdu: mỗi lớp 1 sheet có dòng tiêu đề 'Họ và tên' · 'Lớp') -> 1 bảng:
    tiêu đề của sheet đầu + dòng dữ liệu mọi sheet (khớp cột theo tên tiêu đề). Chỉ 1 sheet hợp lệ -> sheet đầu."""
    def _dau(df):
        for i in range(min(len(df), 25)):
            k = [gd._bo_dau(gd._gon(v)).lower() for v in df.iloc[i]]
            if any(x in ("ho va ten", "ho ten") for x in k) and any(x.startswith("lop") for x in k):
                return i
        return None
    hop = [(df, _dau(df)) for df in xl.values()]
    hop = [(df, i) for df, i in hop if i is not None]
    if len(hop) < 2:
        return next(iter(xl.values()))
    df0, i0 = hop[0]
    tieu0 = [gd._bo_dau(gd._gon(v)).lower() for v in df0.iloc[i0]]
    phan = [df0.iloc[:i0 + 1]]
    for df, i in hop:
        tieu = [gd._bo_dau(gd._gon(v)).lower() for v in df.iloc[i]]
        vt = {t: j for j, t in reversed(list(enumerate(tieu))) if t}
        du = df.iloc[i + 1:]
        cot = [du.iloc[:, vt[t]] if t and t in vt else pd.Series([None] * len(du), index=du.index) for t in tieu0]
        phan.append(pd.DataFrame(dict(zip(range(len(tieu0)), cot))))
    phan[0].columns = range(phan[0].shape[1])
    return pd.concat(phan, ignore_index=True)


def _doc_file_bang(up, ham_doc):
    if up.name.lower().endswith(".csv"):
        raw = pd.read_csv(up, header=None, dtype=str, encoding="utf-8-sig", sep=None, engine="python")
    else:
        raw = _gop_cac_sheet(gd.doc_excel(up, header=None, dtype=str, sheet_name=None))
    return ham_doc(raw)


def _chuan_bang_phong():
    ss = st.session_state
    if not isinstance(ss.get("tn_phong"), pd.DataFrame):
        ss.tn_phong = pd.DataFrame(columns=[tn.COT_TEN_PHONG, tn.COT_SUC_CHUA, tn.COT_UU_TIEN])
    _bp = ss.tn_phong.reindex(columns=[tn.COT_TEN_PHONG, tn.COT_SUC_CHUA, tn.COT_UU_TIEN])
    ss.tn_phong = pd.DataFrame({  # kiểu cột ổn định cho bảng sửa (bảng rỗng / nạp lại từ bản lưu)
        tn.COT_TEN_PHONG: _bp[tn.COT_TEN_PHONG].map(lambda v: "" if _o_trong(v) else str(v)).astype(object),
        tn.COT_SUC_CHUA: pd.to_numeric(_bp[tn.COT_SUC_CHUA], errors="coerce").astype("float64"),
        tn.COT_UU_TIEN: _bp[tn.COT_UU_TIEN].map(lambda v: tn.MUC_UU_TIEN[tn.muc_uu_tien(v)]).astype(object),
    })


def _buoc_du_lieu():
    """Bước 1: danh sách học sinh + danh sách phòng."""
    ss = st.session_state
    with the_khung():
        section_header("1a", "Học sinh lớp 12 & môn thi tự chọn",
                       "File Excel / CSV có cột <b>Lớp</b>, <b>Họ và tên</b>, <b>Mã HS</b> và <b>Môn thi TN</b> "
                       "(2 môn tự chọn, VD <i>Lý - Anh</i>); thêm cột <b>Môn lựa chọn</b> (VD <i>Lý, Hóa</i>) nếu "
                       "muốn xếp môn lựa chọn không thi TN (bước ⑤). App tự tìm dòng tiêu đề, hiểu cách viết tắt (Lý, "
                       "Anh, Địa, Sử, Hóa, Sinh, GDKTPL, Tin…).")
        st.download_button("📄 Tải file mẫu — DS nhóm môn & thi TN khối 12", _luoi(el.file_mau_dshs, "khoi12"),
                           "mau_DS_nhom_mon_thi_TN_khoi_12.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="dl_mau_tn_hs", on_click="ignore",
                           help="STT · Lớp · Họ và tên · Mã Vnedu · Môn lựa chọn (tổ hợp thi TN, VD Lý - Anh).")
        up = st.file_uploader("📤 Upload danh sách học sinh (thay bảng hiện tại)", type=["xlsx", "xls", "csv"],
                              key="up_tn")
        if up is not None and ss.get("_imported_tn") != f"{up.name}:{up.size}":
            try:
                df_moi, ghi_chu = _doc_file_bang(up, tn.doc_danh_sach)
                ss.tn_hoc_sinh = df_moi
                ss["_imported_tn"] = f"{up.name}:{up.size}"
                ss.pop("editor_tn_hoc_sinh", None)
                ss["_tn_ghi_chu"] = [f"✅ Đã nhập {len(df_moi)} học sinh từ '{up.name}'."] + ghi_chu
                st.rerun()
            except Exception as e:
                st.error(f"Không đọc được file: {e}")
        for gc in ss.pop("_tn_ghi_chu", []):
            (st.success if gc.startswith("✅") else st.warning if gc.startswith("⚠️") else st.caption)(gc)
        hs = ss.tn_hoc_sinh
        if not hs.empty:
            mon = hs[tn.COT_MON].map(tn.tach_mon)
            hien_o_so_lieu([
                ("sky", "🧑‍🎓", len(hs), "Học sinh", f"{hs[tn.COT_LOP].nunique()} lớp"),
                ("mint", "📚", len({m for ms in mon for m in ms}), "Môn tự chọn", "trong danh sách"),
                ("coral" if (mon.map(len) != 2).any() else "yellow", "⚠️" if (mon.map(len) != 2).any() else "✅",
                 int((mon.map(len) != 2).sum()), "Em chưa đủ 2 môn", "kiểm tra cột Môn thi"),
            ])
        with st.expander(f"✏️ Xem / sửa danh sách học sinh ({len(hs)} em)", expanded=hs.empty):
            ss.tn_hoc_sinh = bang_nhap(
                ss.tn_hoc_sinh, num_rows="dynamic", width="stretch", key="editor_tn_hoc_sinh", height=320,
                column_config={tn.COT_MON: st.column_config.TextColumn(
                    width="medium", help="2 môn tự chọn, cách nhau dấu '-' hoặc ',' — VD: Lý - Anh")},
            )

    with the_khung():
        section_header("1b", "Phòng thi (tên, sức chứa, mức ưu tiên)",
                       "Phòng dùng theo thứ tự trong bảng. <b>Ưu tiên</b>: <b>Cao</b> = dùng trước & xếp kín · "
                       "<b>Bình thường</b> = chia đều · <b>Thấp</b> = chỉ dùng khi thiếu chỗ. Để trống bảng: app tự tạo "
                       "Phòng 01, 02… theo sức chứa mặc định (bước ②); thiếu chỗ thì app tự thêm phòng.")
        p1, p2 = st.columns([1, 2])
        with p1:
            st.download_button(
                "📄 Tải file mẫu danh sách phòng", width="stretch", key="dl_mau_phong_tn",
                data=_luoi(df_to_excel_bytes, pd.DataFrame({tn.COT_TEN_PHONG: ["P.101", "P.102", "P.103"],
                                                     tn.COT_SUC_CHUA: [24, 24, 20],
                                                     tn.COT_UU_TIEN: ["Cao", "Bình thường", "Thấp"]}), "Phong_thi_TN"),
                file_name="mau_phong_thi_tot_nghiep.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore"
            )
            if ds_phong_truong() and st.button("🏫 Lấy từ danh sách phòng của trường", width="stretch",
                                               key="tn_lay_phong_truong"):
                d_ = ss.ds_phong_truong
                ss.tn_phong = pd.DataFrame({tn.COT_TEN_PHONG: d_["Tên phòng"].astype(str),
                                            tn.COT_SUC_CHUA: int(ss.get("tn_suc_chua", 24) or 24),
                                            tn.COT_UU_TIEN: tn.MUC_UU_TIEN[1]})
                ss.pop("editor_tn_phong", None)
                st.rerun()
        with p2:
            up_p = st.file_uploader("📤 Upload danh sách phòng (thay bảng)", type=["xlsx", "xls", "csv"],
                                    key="up_tn_phong")
        if up_p is not None and ss.get("_imported_tn_phong") != f"{up_p.name}:{up_p.size}":
            try:
                bang_p, ghi_chu = _doc_file_bang(up_p, tn.doc_danh_sach_phong)
                ss.tn_phong = bang_p
                ss["_imported_tn_phong"] = f"{up_p.name}:{up_p.size}"
                ss.pop("editor_tn_phong", None)
                ss["_tn_phong_ghi_chu"] = [f"✅ Đã nhập {len(bang_p)} phòng, tổng {int(bang_p[tn.COT_SUC_CHUA].sum())} "
                                           f"chỗ từ '{up_p.name}'."] + ghi_chu
                st.rerun()
            except Exception as e:
                st.error(f"Không đọc được file phòng: {e}")
        _chuan_bang_phong()
        for gc in ss.pop("_tn_phong_ghi_chu", []):
            (st.success if gc.startswith("✅") else st.warning if gc.startswith("⚠️") else st.caption)(gc)
        ss.tn_phong = bang_nhap(
            ss.tn_phong, num_rows="dynamic", width="stretch", key="editor_tn_phong", height=260,
            column_config={
                tn.COT_TEN_PHONG: st.column_config.TextColumn(required=True),
                tn.COT_SUC_CHUA: st.column_config.NumberColumn(min_value=1, max_value=200, step=1, format="%d",
                                                               required=True),
                tn.COT_UU_TIEN: st.column_config.SelectboxColumn(
                    options=tn.MUC_UU_TIEN, default="Bình thường",
                    help="Cao: dùng trước, xếp KÍN chỗ. Bình thường: chia đều. Thấp: chỉ dùng khi thiếu chỗ, xếp "
                         "ít (có thể bỏ trống). Áp dụng cho cả môn tự chọn và Toán – Văn."),
            },
        )
        ds_phong = tn.phong_tu_bang(ss.tn_phong)
        if ds_phong:
            tong_cho, so_hs = sum(c for _, c in ds_phong), len(ss.tn_hoc_sinh)
            (st.caption if tong_cho >= so_hs else st.warning)(
                f"🚪 {len(ds_phong)} phòng · tổng {tong_cho} chỗ · {so_hs} học sinh"
                + ("" if tong_cho >= so_hs else f" — THIẾU {so_hs - tong_cho} chỗ, app sẽ tự thêm phòng."))
        else:
            st.caption(f"Chưa nhập phòng — app tự tạo phòng {int(ss.tn_suc_chua)} chỗ (đổi ở bước ②).")


def _buoc_thiet_lap():
    """Bước 2: số báo danh, phòng mặc định, tiêu ngữ in."""
    ss = st.session_state
    c1, c2 = st.columns(2)
    with c1:
        with the_khung():
            section_header("2a", "Số báo danh", "SBD RIÊNG của kỳ thi thử TN (không dùng chung, không ảnh hưởng SBD "
                                                "các tab kiểm tra khác) — Toán – Văn dùng lại đúng SBD của môn tự chọn.")
            a, b = st.columns(2)
            with a:
                st.text_input("Tiền tố SBD", key="tn_tien_to", help="VD 79000 → 79000001. Để trống: 001, 002…")
            with b:
                st.number_input("SBD bắt đầu từ", 1, 99999, step=1, key="tn_so_bat_dau")
            st.toggle("🔢 Đánh SBD theo vần ABC cả khối", key="tn_sbd_chung",
                      help="Bật: SBD theo vần ABC toàn khối. Tắt: SBD liên tục theo từng phòng môn tự chọn.")
            rong = max(3, len(str(int(ss.tn_so_bat_dau) + len(ss.tn_hoc_sinh))))
            st.caption(f"Ví dụ: **{str(ss.tn_tien_to or '').strip()}{str(int(ss.tn_so_bat_dau)).zfill(rong)}**")
        with the_khung():
            section_header("2b", "Phòng tự tạo", "Dùng khi chưa nhập danh sách phòng hoặc danh sách thiếu chỗ.")
            st.number_input("Sức chứa 1 phòng (khi tự tạo phòng)", 1, 60, step=1, key="tn_suc_chua")
        with the_khung():
            section_header("2d", "Sơ đồ chỗ ngồi", "Học sinh ngồi theo số báo danh, trái → phải, hàng gần bảng trước.")
            st.caption("Số dãy bàn (cột) và số hàng: chỉnh ở khung 🪑 Sơ đồ chỗ ngồi đầu trang (dùng chung mọi tab).")
    with c2:
        with the_khung():
            section_header("2c", "Tiêu ngữ trên danh sách in",
                           "Góc trái: đơn vị chủ quản + tên trường · góc phải: Quốc hiệu, tiêu ngữ (app tự in).")
            for _k, _md in (("tn_ten_truong", TRUONG_MAC_DINH), ("tn_don_vi", DON_VI_MAC_DINH)):
                if not str(ss.get(_k) or "").strip():   # cấu hình cũ để trống -> điền sẵn để thấy rõ cái sẽ in
                    ss[_k] = _md
            st.text_input("Đơn vị chủ quản", key="tn_don_vi")
            st.text_input("Tên trường", key="tn_ten_truong")
            st.text_input("Tên kỳ thi", key="tn_ten_ky_thi", help="VD: KỲ KIỂM TRA GIỮA HỌC KÌ I - NĂM HỌC 2026-2027")
            st.checkbox("Ghi tên môn vào dòng tên kỳ thi (VD “… - MÔN LÝ - HÓA”)", key="tn_mon_tieu_de")
        with the_khung():
            section_header("2e", "Ngày thi (in trên danh sách phòng)",
                           "Ô ký của cán bộ coi thi từng môn ghi sẵn ngày thi. Để trống = chừa chấm để ghi tay.")
            n1, n2, n3 = st.columns(3)
            n1.text_input("Ngữ văn", key="tn_ngay_van", placeholder="dd/mm/yyyy")
            n2.text_input("Toán", key="tn_ngay_toan", placeholder="dd/mm/yyyy")
            n3.text_input("Môn tự chọn / lựa chọn", key="tn_ngay_tc", placeholder="dd/mm/yyyy")


def _tn_gan_ngay(trang: list[dict], ngay: dict) -> list[dict]:
    """Thi thử TN: ngày thi từng môn (Ngữ văn / Toán / môn tự chọn) cho ô ký cán bộ coi thi."""
    for t in trang:
        t["ngay"] = {m: (ngay["van"] if tn.khoa(m) == tn.khoa("Ngữ văn") else ngay["toan"] if tn.khoa(m) == tn.khoa("Toán")
                         else ngay["tc"]) for m in t["mon"]}
    return trang


def _tn_ngay() -> dict:
    ss = st.session_state
    return {k: str(ss.get(f"tn_ngay_{k}") or "").strip() for k in ("van", "toan", "tc")}


def _buoc_xuat(kq_tc, kq_tv):
    """Bước 5: tải các file in / tổng hợp."""
    ss = st.session_state
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    with the_khung():
        section_header("5a", "Danh sách thí sinh phòng thi (in)",
                       "Mỗi phòng 1 trang A4: DANH SÁCH THÍ SINH DỰ THI, phòng thi; mỗi môn 2 cột (M.đề, Ký tên), môn "
                       "không thi gạch chéo; cuối trang: số thí sinh dự thi / vắng / SBD vắng và ô ký 2 cán bộ coi thi "
                       "từng môn (ghi ca, ngày thi ở bước ② · 2e).")
        x1, x2 = st.columns(2)
        with x1:
            ok = kq_tc is not None and not kq_tc["phong"].empty
            st.download_button(
                f"🧪 Môn tự chọn — {len(kq_tc['phong']) if ok else 0} phòng", type="primary", width="stretch",
                data=_luoi(tn.xuat_mau_phong, _hoan(_tn_gan_ngay, _hoan(tn.trang_tu_chon, kq_tc), _tn_ngay()), *_tieu_de_mau(True), ngang=True, tn_mau=True) if ok else b"",
                disabled=not ok,
                file_name="danh_sach_phong_thi_mon_tu_chon.xlsx", key="dl_tn_mau", mime=xlsx, on_click="ignore")
        with x2:
            ok_tv = kq_tv is not None and not kq_tv["phong"].empty
            st.download_button(
                f"📘 Toán – Ngữ văn — {len(kq_tv['phong']) if ok_tv else 0} phòng", type="primary", width="stretch",
                data=_luoi(tn.xuat_mau_phong, _hoan(_tn_gan_ngay, _hoan(tn.trang_toan_van, kq_tv), _tn_ngay()), *_tieu_de_mau(True), tn_mau=True) if ok_tv else b"",
                disabled=not ok_tv, file_name="danh_sach_phong_thi_toan_van.xlsx", key="dl_tn_tv_mau", mime=xlsx, on_click="ignore")
    with the_khung():
        section_header("5d", "Danh sách theo lớp: SBD & phòng thi cả 4 môn",
                       "Mỗi học sinh 1 dòng: SBD (dùng chung cả kỳ thi), phòng Ngữ văn, phòng Toán, môn & phòng 2 môn "
                       "tự chọn. File Excel có sheet toàn trường + mỗi lớp 1 sheet (gửi GVCN, dán bảng tin).")
        b4 = tn.bang_4_mon(kq_tc, kq_tv)
        if b4.empty:
            st.info("Chưa có kết quả xếp phòng.")
        else:
            l1, l2 = st.columns([1, 2])
            with l1:
                lop_xem = st.selectbox("Xem lớp", ["(tất cả)"] + sorted(b4["Lớp"].unique().tolist()), key="tn_4mon_lop")
            with l2:
                _td4 = _tieu_de_mau(True)
                st.download_button("📋 Tải danh sách theo lớp (Excel)", type="primary", width="stretch",
                                   data=_luoi(tn.xuat_4_mon, b4, ten_truong=_td4[0], ten_ky_thi=_td4[1], don_vi=_td4[2]),
                                   file_name="danh_sach_sbd_phong_thi_theo_lop.xlsx", key="dl_tn_4mon", mime=xlsx, on_click="ignore")
            st.dataframe(b4 if lop_xem == "(tất cả)" else b4[b4["Lớp"] == lop_xem], width="stretch",
                         hide_index=True, height=360)
    with the_khung():
        section_header("5c", "Sơ đồ chỗ ngồi (in)",
                       "Mỗi MÔN 1 trang A4 (ghi ca 1 / ca 2): bảng, bàn giám thị, cửa, lưới chỗ ngồi theo SBD. "
                       "Số dãy / số hàng chỉnh ở khung 🪑 đầu trang.")
        z1, z2 = st.columns(2)
        _sd = _sd_cfg()
        _td = _tieu_de_mau(True)
        _td = dict(ten_truong=_td[0], ten_ky_thi=_td[1], don_vi=_td[2])
        with z1:
            ok = kq_tc is not None and not kq_tc["phong"].empty
            st.download_button("🪑 Sơ đồ — Môn tự chọn", width="stretch", disabled=not ok,
                               data=_luoi(tn.xuat_so_do, _so_do_xao(_hoan(tn.trang_tu_chon, kq_tc)), **_sd, **_td) if ok else b"",
                               file_name="so_do_cho_ngoi_mon_tu_chon.xlsx", key="dl_tn_sodo_tc", mime=xlsx, on_click="ignore")
        with z2:
            ok_tv = kq_tv is not None and not kq_tv["phong"].empty
            st.download_button("🪑 Sơ đồ — Toán – Ngữ văn", width="stretch", disabled=not ok_tv,
                               data=_luoi(tn.xuat_so_do, _so_do_xao(_hoan(tn.trang_toan_van, kq_tv)), **_sd, **_td) if ok_tv else b"",
                               file_name="so_do_cho_ngoi_toan_van.xlsx", key="dl_tn_sodo_tv", mime=xlsx, on_click="ignore")
    with the_khung():
        section_header("5b", "Bảng tổng hợp (Excel)", "Danh sách theo phòng, theo lớp, thống kê môn — để kiểm tra, "
                                                        "tra cứu, gửi giáo viên chủ nhiệm.")
        y1, y2 = st.columns(2)
        with y1:
            ok = kq_tc is not None and not kq_tc["phong"].empty
            st.download_button("📊 Tổng hợp môn tự chọn", width="stretch", disabled=not ok,
                               data=_luoi(tn.xuat_excel, kq_tc) if ok else b"", file_name="xep_phong_thi_tot_nghiep.xlsx",
                               key="dl_tn", mime=xlsx, on_click="ignore")
        with y2:
            ok_tv = kq_tv is not None and not kq_tv["phong"].empty
            st.download_button("📊 Tổng hợp Toán – Ngữ văn", width="stretch", disabled=not ok_tv,
                               data=_luoi(tn.xuat_excel, kq_tv) if ok_tv else b"", file_name="xep_phong_thi_toan_van.xlsx",
                               key="dl_tn_tv", mime=xlsx, on_click="ignore")
    st.caption("💾 Danh sách học sinh, phòng và mọi thiết lập được tự động lưu (SharePoint nếu đã cấu hình) — mở lại "
               "app sẽ xếp lại ra đúng kết quả này.")


def _phong_app_xep(r) -> list[str] | None:
    """Phòng app đã xếp (tab Thi tại lớp) cho 1 buổi thi của lịch: môn thi chung khối -> phòng chung; khối thi tại
    lớp -> phòng các lớp. None nếu có khối chưa xếp (VD môn lựa chọn / khối 12 ở tab khác)."""
    ss = st.session_state
    kq = ss.get("tl_kq")
    mon_k = tn.khoa(r["Môn"])
    ds_k_ = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                         .replace("THPT (10–12)", "THPT"))
    ra_tv, khoi_tv = [], set()
    for g_ in (ss.get("tv_kq") or {}).values():   # môn thi chung khối đã xếp ở tab 🔀 (mỗi khối 1 mục)
        if set(g_["khoi"]) & set(ds_k_) and any(tn.khoa(tn.chuan_mon(m)) == tn.khoa(tn.chuan_mon(r["Môn"]))
                                               for m in g_["mon"]):
            p_ = g_["kq"]["phong"]
            ra_tv += p_[p_["Khối"].isin(ds_k_)]["Phòng"].tolist()
            khoi_tv |= set(g_["khoi"]) & set(ds_k_)
    if khoi_tv:
        return ra_tv if khoi_tv == set(ds_k_) else None
    if not kq:
        return None
    ph, ph_chung = kq["phong"], kq.get("phong_chung")
    ra = []
    for k in lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                          .replace("THPT (10–12)", "THPT")):
        if ph_chung is not None and not ph_chung.empty:
            pc = ph_chung[(ph_chung["Khối"] == k) & ph_chung["Môn"].map(
                lambda s: any(tn.khoa(m) == mon_k for m in str(s).split(", ")))]
            if not pc.empty:
                ra += pc["Phòng"].tolist()
                continue
        pk = ph[ph["Khối"] == k]
        if pk.empty:
            return None
        ra += pk["Phòng"].tolist()
    return ra


def hinh_thuc_buoi_thi(r) -> str:
    """Đoán hình thức 1 buổi thi: 'Chung khối' (môn có trong cột thi chung của kế hoạch ở mọi khối của buổi),
    'Tại lớp' (số phòng >= số lớp các khối), 'Môn lựa chọn' (ít phòng hơn số lớp: học sinh chọn môn)."""
    ss = st.session_state
    ds_k = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                        .replace("THPT (10–12)", "THPT"))
    kh = ss.get("tl_ke_hoach")
    chung = {}
    if isinstance(kh, pd.DataFrame):
        chung = {int(x["Khối"]): {tn.khoa(m) for m in el.tach_ds_mon(x["Môn thi chung toàn khối"])}
                 for _, x in kh.iterrows() if str(x["Khối"]).strip().isdigit()}
    if ds_k and any(tn.khoa(r["Môn"]) in chung.get(k, set()) for k in ds_k):   # 1 khối chung -> cả buổi chung
        return "Chung khối"
    hs = ss.get("tl_hoc_sinh")
    lop = (hs[el.COT_LOP].astype(str).unique().tolist() if isinstance(hs, pd.DataFrame) and not hs.empty
           else ss.classes["Tên lớp"].astype(str).tolist() if isinstance(ss.get("classes"), pd.DataFrame) else [])
    n_lop = sum(1 for l in lop if el.khoi_cua(l) in ds_k)
    so = pd.to_numeric(r["Số phòng"], errors="coerce")
    if n_lop and pd.notna(so) and int(so) < n_lop:
        return "Môn lựa chọn"
    return "Tại lớp"


def ke_hoach_tu_lich(lich: pd.DataFrame) -> pd.DataFrame:
    """Kế hoạch thi theo khối lấy MÔN THEO FILE LỊCH: mỗi khối các môn trong lịch — môn đã đặt 'thi chung toàn khối'
    giữ ở cột chung, môn lựa chọn (ít phòng hơn số lớp) ghi chú sang tab 📚, còn lại là môn thi tại lớp."""
    ss = st.session_state
    cu = ss.get("tl_ke_hoach")
    chung_cu = {}
    if isinstance(cu, pd.DataFrame):
        chung_cu = {int(x["Khối"]): {tn.khoa(tn.chuan_mon(m)) for m in el.tach_ds_mon(x["Môn thi chung toàn khối"])}
                    for _, x in cu.iterrows() if str(x["Khối"]).strip().isdigit()}
    ds_khoi = sorted({k for v in lich["Khối thi"] for k in lk.tach_khoi(
        str(v).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS").replace("THPT (10–12)", "THPT"))})
    dong = []
    for k in ds_khoi:
        tai_lop, chung, lc = [], [], []
        for _, r in lk.lich_theo_khoi(lich, k).iterrows():
            ten = str(r["Môn"]).strip()
            ds_buoi = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                                   .replace("THPT (10–12)", "THPT"))
            if any(tn.khoa(tn.chuan_mon(ten)) in chung_cu.get(kk, set()) for kk in ds_buoi):
                chung.append(ten)
            elif hinh_thuc_buoi_thi(r) == "Môn lựa chọn":
                lc.append(ten)
            else:
                tai_lop.append(ten)
        gc = []
        if lc:
            gc.append("Môn lựa chọn (tab 📚): " + ", ".join(dict.fromkeys(lc)))
        if chung:
            gc.append("Thi chung toàn khối: " + ", ".join(dict.fromkeys(chung)))
        dong.append({"Khối": k, "Môn thi tại lớp": ", ".join(dict.fromkeys(tai_lop)),
                     "Môn thi chung toàn khối": ", ".join(dict.fromkeys(chung)), "Ghi chú": "; ".join(gc)})
    return pd.DataFrame(dong, columns=el.COT_KE_HOACH)


def khung_nhap_dshs_nhom_mon(boc: bool = True):
    """1 file DSHS toàn trường + nhóm môn -> điền cả 3 tab (tại lớp, môn lựa chọn, thi tốt nghiệp)."""
    ss = st.session_state
    with (st.expander("📥 Nhập 1 file DSHS + nhóm môn cho cả 3 tab", expanded=False) if boc
          else contextlib.nullcontext()):
        st.markdown("- File toàn trường: **Lớp** (năm học mới), **Họ và tên**, các cột môn lựa chọn (**Địa, GDKTPL, "
                    "Hóa, Sinh…** — ô có chữ = học môn đó), **Môn thi TN** (khối 12).\n"
                    "- Điền: tab 🏫 *tất cả học sinh* · tab 📚 *học sinh có môn lựa chọn* · tab 🎓 *khối 12 + môn TN + "
                    "môn lựa chọn*. *Thay danh sách hiện có ở các tab đó.*")
        m1, m2 = st.columns(2)
        m1.download_button("📄 Tải file mẫu — DSHS toàn trường + nhóm môn", _luoi(el.file_mau_dshs, "toan_truong"),
                           "mau_DSHS_toan_truong_nhom_mon.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                           key="dl_mau_dshs_tt", on_click="ignore",
                           help="Lớp · Họ và tên · Mã Vnedu · các cột môn học lựa chọn · Môn thi TN (khối 12).")
        m2.download_button("📄 Tải file mẫu — DS nhóm môn & thi TN khối 12", _luoi(el.file_mau_dshs, "khoi12"),
                           "mau_DS_nhom_mon_thi_TN_khoi_12.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                           key="dl_mau_dshs_12", on_click="ignore",
                           help="Lớp · Họ và tên · Mã Vnedu · Môn lựa chọn (tổ hợp thi TN, VD Lý - Anh). File chỉ khối 12 "
                                "thì chỉ thay khối 12, giữ các khối khác.")
        up = st.file_uploader("File DSHS nhóm môn", type=["xlsx", "xls", "csv"], key="up_dshs_nm",
                              label_visibility="collapsed")
        if up is not None and ss.get("_dshs_nm_da") != f"{up.name}:{up.size}":
            try:
                kq = _doc_file_bang(up, el.doc_dshs_nhom_mon)
                khoi_f = set(kq.get("khoi") or [])
                cu_tl = ss.get("tl_hoc_sinh")
                if (khoi_f and isinstance(cu_tl, pd.DataFrame) and not cu_tl.empty
                        and set(cu_tl[el.COT_LOP].map(el.khoi_cua).dropna().astype(int)) - khoi_f):
                    # file chỉ có 1 phần khối (VD DS nhóm môn khối 12): thay các khối đó, GIỮ các khối khác
                    giu = ~cu_tl[el.COT_LOP].map(el.khoi_cua).isin(khoi_f)
                    ss.tl_hoc_sinh = pd.concat([cu_tl[giu], kq["tat_ca"]], ignore_index=True)
                    cu_lc = ss.get("exam_students")
                    if kq.get("co_cot_lc") or not isinstance(cu_lc, pd.DataFrame):
                        giu_lc = (~cu_lc["Lớp"].map(el.khoi_cua).isin(khoi_f)) if isinstance(cu_lc, pd.DataFrame) \
                            and "Lớp" in cu_lc.columns else None
                        ss.exam_students = pd.concat(([cu_lc[giu_lc]] if giu_lc is not None else []) + [kq["lua_chon"]],
                                                     ignore_index=True)
                    kq["ghi_chu"][0] += f" Đã thay khối {', '.join(map(str, sorted(khoi_f)))}, giữ nguyên các khối khác."
                else:
                    ss.tl_hoc_sinh = kq["tat_ca"]
                    ss.exam_students = kq["lua_chon"]
                tn_moi = kq["tot_nghiep"]
                cu_tn = ss.get("tn_hoc_sinh")
                if not kq.get("co_cot_lc") and isinstance(cu_tn, pd.DataFrame) and tn.COT_LC in cu_tn.columns:
                    # file không có cột môn học lựa chọn: giữ môn lựa chọn đã có của từng em (theo họ tên + lớp)
                    lc_cu = {el.khoa_hs(r[tn.COT_TEN], r[tn.COT_LOP]): r[tn.COT_LC] for _, r in cu_tn.iterrows()}
                    tn_moi[tn.COT_LC] = [lc_cu.get(el.khoa_hs(r[tn.COT_TEN], r[tn.COT_LOP]), "") or ""
                                         for _, r in tn_moi.iterrows()]
                if (isinstance(cu_tn, pd.DataFrame) and not cu_tn.empty and not tn_moi.empty
                        and not tn_moi[tn.COT_MON].astype(str).str.strip().ne("").any()):
                    # file không có cột môn thi TN (VD DSHS vnEdu): GIỮ môn thi TN đã có của từng em, chỉ cập nhật mã
                    mon_cu = {el.khoa_hs(r[tn.COT_TEN], r[tn.COT_LOP]): r[tn.COT_MON] for _, r in cu_tn.iterrows()}
                    tn_moi[tn.COT_MON] = [mon_cu.get(el.khoa_hs(r[tn.COT_TEN], r[tn.COT_LOP]), "") or ""
                                          for _, r in tn_moi.iterrows()]
                    if not tn_moi[tn.COT_MON].astype(str).str.strip().ne("").any():
                        tn_moi = cu_tn
                ss.tn_hoc_sinh = tn_moi
                for k_ in ("editor_tn_hoc_sinh", "editor_exam_students", "tl_kq"):
                    ss.pop(k_, None)
                ss["_dshs_nm_da"] = f"{up.name}:{up.size}"
                ss["_dshs_nm_gc"] = kq["ghi_chu"][0]
                st.rerun()
            except ValueError as e_:
                st.error(str(e_))
        if ss.get("_dshs_nm_gc"):
            st.success("✅ " + ss["_dshs_nm_gc"])


_GIO_TIET_MAC_DINH = {1: "07:35–08:20", 2: "08:25–09:10", 3: "09:30–10:15", 4: "10:20–11:05", 5: "11:10–11:55",
                      6: "13:25–14:10", 7: "14:10–14:55", 8: "15:15–16:00", 9: "16:05–16:50", 10: "16:55–17:40"}
_THU_VN = ["THỨ HAI", "THỨ BA", "THỨ TƯ", "THỨ NĂM", "THỨ SÁU", "THỨ BẢY", "CHỦ NHẬT"]
_THU_EN = ["MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY", "SATURDAY", "SUNDAY"]


def trang_lich_lop(ds_lop: list[str], ngay_dac_biet: dict | None = None, mon_2_tiet: list | None = None) -> list[dict]:
    """Lịch kiểm tra gọn từng lớp: mỗi buổi thi của lớp = thứ + giờ làm bài + môn (môn lựa chọn chỉ khi lớp học môn
    đó; các môn thi cùng giờ gộp 1 thẻ); môn phụ lấy từ lịch thi môn phụ (nếu có); không ghi chú cuối trang."""
    import datetime as _dt
    ss = st.session_state
    lich = ss.get("lich_kt")
    tl = ss.get("lich_kt_tai_lop")
    if not isinstance(lich, pd.DataFrame) or lich.empty:
        return []

    def k_mon(m):
        return tn.khoa(tn.chuan_mon(m)).replace("_", "")
    # môn lựa chọn của từng lớp: theo phân công (Môn cụ thể), thiếu thì theo danh sách HS nhóm môn
    lc_lop: dict = {}
    bang_lc = mon_lua_chon_theo_lop(ss.get("phan_cong"))
    if not bang_lc.empty:
        for _, r in bang_lc.iterrows():
            lc_lop[str(r["Lớp"]).strip()] = {k_mon(m) for c in bang_lc.columns[1:] for m in
                                             str(r[c] or "").split(",") if m.strip()}
    hs_lc = ss.get("exam_students")
    if isinstance(hs_lc, pd.DataFrame) and not hs_lc.empty:
        tu_hs: dict = {}
        for _, h in hs_lc.iterrows():
            tu_hs.setdefault(str(h["Lớp"]).strip(), set()).update(k_mon(m) for m in tn.tach_mon(h["Môn thi"]))
        for l, s_ in tu_hs.items():
            lc_lop.setdefault(l, s_)
    lc_khoi: dict = {}   # môn lựa chọn của cả khối (có trong lựa chọn của ít nhất 1 lớp)
    for l, s_ in lc_lop.items():
        lc_khoi.setdefault(el.khoi_cua(l), set()).update(s_)
    # ghi chú: môn kiểm tra tại lớp theo TKB (như file lịch)
    ghi = []
    kt_ngay = set()
    if isinstance(tl, pd.DataFrame) and not tl.empty:
        for _, r in tl.iterrows():
            ngay = lk.khoang_ngay(r.iloc[0])
            kt_ngay |= set(ngay)
            tg = (f"từ ngày {ngay[0]:%d/%m} đến ngày {ngay[-1]:%d/%m/%Y}" if len(ngay) > 1
                  else f"ngày {ngay[0]:%d/%m/%Y}" if ngay else str(r.iloc[0]))
            pass   # bỏ ghi chú cuối trang (môn phụ có lịch riêng)
    buoi = []
    for _, r in lich.iterrows():
        d = lk.ngay_cua(r["Ngày"])
        if d:
            buoi.append((d, r, lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace(
                "THCS (6–9)", "THCS").replace("THPT (10–12)", "THPT")), hinh_thuc_buoi_thi(r)))
    # các tuần có ngày thi / ngày đặc biệt: mỗi tuần Thứ 2 → Thứ 6, các tuần xếp trên / dưới
    import datetime as _dt
    ndb = {d: v for d, v in (ngay_dac_biet or {}).items() if d}
    # lịch thi MÔN PHỤ (chỉ dùng cho lịch từng lớp): [(ngày, [lớp khoá], [khối], môn, có mặt, bắt đầu, kết thúc)]
    nam_ = next((d.year for d, *_ in buoi), _dt.date.today().year)
    phu = []
    lmp = ss.get("lich_mon_phu")
    if isinstance(lmp, pd.DataFrame) and not lmp.empty:
        for _, r in lmp.iterrows():
            s_ = _chuoi_o(r["Ngày"])
            d = lk.ngay_cua(s_) or lk.ngay_cua(re.sub(r"(\d{1,2}/\d{1,2})(?!/)", rf"\1/{nam_}", s_))
            if not d:
                continue
            lops_ = [tn.khoa(x) for x in re.split(r"[,;\n]", _chuoi_o(r["Lớp"])) if x.strip()]
            khois_ = lk.tach_khoi(_chuoi_o(r["Khối"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                                  .replace("THPT (10–12)", "THPT")) if _chuoi_o(r["Khối"]) else []
            phu.append((d, lops_, khois_, _chuoi_o(r["Môn"]), lk.gio(r["Có mặt"]) if _chuoi_o(r["Có mặt"]) else "",
                        lk.gio(r["Bắt đầu"]) if _chuoi_o(r["Bắt đầu"]) else "",
                        lk.gio(r["Kết thúc"]) if _chuoi_o(r["Kết thúc"]) else "",
                        int(pd.to_numeric(r.get("Tiết", ""), errors="coerce")) if pd.notna(
                            pd.to_numeric(r.get("Tiết", ""), errors="coerce")) else None))
    # giờ từng tiết theo thời gian biểu của lớp (môn phụ ghi theo tiết)
    lich_gio = {}
    if phu and isinstance(ss.get("grade_times"), pd.DataFrame) and not ss.grade_times.empty:
        lich_gio, _ = lich_hoc_theo_khoi_ngay(ss.grade_times, list(range(1, 8)))
    ph_he = ({str(r["Tên lớp"]).strip(): _chuoi_o(r["Phân hệ"]) for _, r in ss.classes.iterrows()}
             if isinstance(ss.get("classes"), pd.DataFrame) and "Phân hệ" in ss.classes.columns else {})

    so_tiet_sang = int(ss.get("cfg_morning_count", 5) or 5)

    def gio_tiet(lop_, khoi_, d_, tiet_):
        for k_ in (lop_, f"{khoi_} {ph_he.get(lop_, 'IEP')}", khoi_):
            g_ = (lich_gio.get((k_, d_.isoweekday())) or {}).get(tiet_)
            if g_:
                return g_
        return _GIO_TIET_MAC_DINH.get(tiet_, "")
    moc = {d for d, *_ in buoi} | set(ndb) | {p[0] for p in phu}
    tuan_ds = sorted({d - _dt.timedelta(days=d.weekday()) for d in moc})
    trang = []
    for lop in ds_lop:
        khoi = el.khoi_cua(lop)
        gop: dict = {}
        for d, r, ks, ht in buoi:
            if khoi not in ks:
                continue
            km = k_mon(r["Môn"])
            if lop in lc_lop:   # môn lựa chọn của khối mà lớp không học -> lớp không thi môn này
                if km in lc_khoi.get(khoi, set()) and km not in lc_lop[lop]:
                    continue
            elif ht == "Môn lựa chọn":
                continue
            bd, kt = _chuoi_o(r["Bắt đầu"]) or _chuoi_o(r["Có mặt"]), _chuoi_o(r["Kết thúc"])
            k_ = (d, bd, kt)
            mon = _chuoi_o(r["Môn"])
            if k_ in gop:
                gop[k_]["mon"] += f" / {mon}"
            else:
                gop[k_] = {"gio": f"{bd} – {kt}", "mon": mon, "co_mat": _chuoi_o(r["Có mặt"]), "_d": d,
                           "_bd": lk.phut(bd) or 0}
        for d, lops_, khois_, mon, cm, bd, kt, tiet in phu:   # môn phụ của lớp / khối
            if (lops_ and tn.khoa(lop) not in lops_) or (not lops_ and khois_ and khoi not in khois_):
                continue
            theo_tiet = bool(tiet) and not (bd and kt)   # thi theo tiết: chỉ ghi "Tiết N", không ghi giờ
            k_ = (d, bd, kt, tiet)
            if k_ in gop:
                gop[k_]["mon"] += f" / {mon}"
            elif theo_tiet:
                g_ = gio_tiet(lop, khoi, d, tiet)   # để xếp thứ tự + biết buổi (không in giờ)
                p_bd = lk.phut(str(g_)[:5])
                hai = any(tn.khoa(x) and tn.khoa(x) in tn.khoa(mon) for x in (mon_2_tiet or []))
                gop[k_] = {"gio": f"Tiết {tiet}, {tiet + 1}" if hai else f"Tiết {tiet}", "mon": mon, "co_mat": "", "_d": d, "phu": True, "ghi": "",
                           "_bd": p_bd or tiet * 45 + 420,
                           "sang": (p_bd < 12 * 60) if p_bd is not None else tiet <= so_tiet_sang}
            else:
                gop[k_] = {"gio": f"{bd} – {kt}".strip(" –"), "mon": mon, "co_mat": cm, "_d": d,
                           "_bd": lk.phut(bd) or 0, "phu": True, "ghi": ""}
        if not gop and not ndb:
            continue
        dai = []
        for t2 in tuan_ds:
            cot = []
            for d in (t2 + _dt.timedelta(days=i) for i in range(5)):
                the = [{"gio": v["gio"], "mon": v["mon"], "co_mat": v["co_mat"], "phu": v.get("phu", False),
                        "ghi": v.get("ghi", ""), **({"sang": v["sang"]} if "sang" in v else {})}
                       for v in sorted(gop.values(), key=lambda v: v["_bd"]) if v["_d"] == d]
                cot.append({"thu": _THU_VN[d.weekday()], "thu_en": _THU_EN[d.weekday()], "ngay": f"{d:%d/%m}",
                            "the": the, "nghi": ndb.get(d, ""),
                            "trong": "KT tại lớp theo TKB" if (d in kt_ngay and not phu) else "Học theo TKB"})
            dai.append(cot)
        trang.append({"lop": lop, "dai": dai, "ghi_chu": []})
    return trang


def module_lich_kiem_tra():
    """Lịch kiểm tra theo khối + khung giờ: nhập file lịch của trường, xem theo ngày / khối, đối chiếu số phòng,
    phân công giám thị theo đúng giờ (không coi 2 buổi chồng giờ)."""
    ss = st.session_state
    if not isinstance(ss.get("lich_kt"), pd.DataFrame):
        ss.lich_kt = pd.DataFrame(columns=lk.COT_LICH)
    if not isinstance(ss.get("tl_ke_hoach"), pd.DataFrame) or ss.tl_ke_hoach.empty:   # cần cho đoán hình thức
        ss.tl_ke_hoach = el.ke_hoach_mac_dinh([6, 7, 8, 9, 10, 11, 12])
    if not isinstance(ss.get("lich_kt_tai_lop"), pd.DataFrame):
        ss.lich_kt_tai_lop = pd.DataFrame(columns=["Thời gian", "Khối", "Môn kiểm tra tại lớp (theo TKB)"])
    with the_khung():
        o_ = dau_muc("1", "Lịch kiểm tra",
                     "<ul><li>Upload file lịch của trường (<b>.xls / .xlsx</b>): Ngày thi · Buổi · Môn · Khối thi · "
                     "Số phòng · Thời gian · Giờ có mặt · Tính giờ làm bài · Giờ kết thúc · Ghi chú.</li>"
                     "<li><i>Khối ghi kiểu 10, 11, 12 · K9, 12 · K.THCS · K.THPT · T.Tr đều hiểu.</i></li></ul>",
                     so_nut=2, khoa="lich_kt")
        o_[0].download_button("📥 Xuất Excel", _luoi(df_to_excel_bytes, ss.lich_kt, "Lich_kiem_tra"), "lich_kiem_tra.xlsx",
                              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                              key="dl_lich_kt", on_click="ignore")
        up = st.file_uploader("Upload lịch kiểm tra", type=["xls", "xlsx"], key="up_lich_kt", label_visibility="collapsed")
        if up is not None and ss.get("_lich_kt_da") != f"{up.name}:{up.size}":
            try:
                bang = gd.doc_excel(up, sheet_name=None, header=None, dtype=object)
                tot = None
                for ten_sh, raw in bang.items():   # sheet đầu tiên có dòng tiêu đề lịch
                    try:
                        tot = lk.doc_lich(raw)
                        break
                    except ValueError:
                        continue
                if tot is None:
                    raise ValueError("Không tìm thấy bảng lịch (dòng tiêu đề 'NGÀY THI … MÔN …') trong file.")
                ss.lich_kt, ss.lich_kt_tai_lop = tot[0], tot[1]
                ss.tl_ke_hoach = ke_hoach_tu_lich(tot[0])   # môn thi từng khối theo file lịch
                ss.pop("editor_tl_ke_hoach", None)
                ss["_lich_kt_da"] = f"{up.name}:{up.size}"
                ss.pop("editor_lich_kt", None)
                st.toast(tot[2][0], icon="✅")
                st.rerun()
            except ImportError:
                st.error("Máy chủ chưa đọc được file .xls — mở file bằng Excel, lưu thành .xlsx rồi upload lại.")
            except ValueError as e_:
                st.error(str(e_))
        hien = ss.lich_kt.copy()
        hien["Số phòng"] = pd.to_numeric(hien["Số phòng"], errors="coerce")
        hien = _so_sang_chu(hien, ["Số phòng"])
        for c_ in lk.COT_LICH:
            if c_ != "Số phòng":
                hien[c_] = hien[c_].map(_chuoi_o)
        moi = bang_nhap(hien, num_rows="dynamic", width="stretch", key="editor_lich_kt",
                        column_config={"Số phòng": st.column_config.TextColumn(width=70),
                                       "Buổi": st.column_config.SelectboxColumn(options=["Sáng", "Chiều"], width=70),
                                       "Ghi chú": st.column_config.TextColumn(width="large")})
        if moi is not hien:
            ss.lich_kt = moi
        if not ss.lich_kt_tai_lop.empty:
            st.markdown("**Kiểm tra tại lớp theo thời khoá biểu:** " + " · ".join(
                f"*{r.iloc[0]}* ({r.iloc[1]}): {r.iloc[-1]}" for _, r in ss.lich_kt_tai_lop.iterrows()))
    lich = ss.lich_kt
    if lich.empty:
        return
    # đối chiếu số phòng (tính trước để ghi số ⚠️ lên tab)
    dc = []
    for _, r in lich.iterrows():
        ht = hinh_thuc_buoi_thi(r)
        ph_ = None if ht == "Môn lựa chọn" else _phong_app_xep(r)
        lcl_ = ss.get("lcl_kq")
        if ht == "Môn lựa chọn" and lcl_ and not lcl_["phong"].empty:   # đã xếp theo lịch từng khối
            m_ = re.search(r"\d{1,2}/\d{1,2}/\d{4}", str(r["Ngày"]))
            p_ = lcl_["phong"]
            p_ = p_[(p_["Môn"] == str(r["Môn"]).strip()) & (p_["Ngày"] == (m_.group(0) if m_ else str(r["Ngày"])))
                    & (p_["Ca"] == f"{r['Buổi']} {r['Có mặt']}".strip())]
            ph_ = p_["Phòng"].tolist() if not p_.empty else None
        so = pd.to_numeric(r["Số phòng"], errors="coerce")
        dc.append({"Ngày": re.sub(r"/\d{4}$", "", str(r["Ngày"])),
                   "Môn": r["Môn"], "Khối": r["Khối thi"], "Hình thức": ht, "Lịch": None if pd.isna(so) else int(so),
                   "App xếp": None if ph_ is None else len(ph_),
                   "": "tab 📚" if ht == "Môn lựa chọn" and ph_ is None else ("" if ph_ is None or pd.isna(so)
                                                             else ("✅" if len(ph_) == int(so) else "⚠️"))})
    n_lech = sum(1 for d in dc if d[""] == "⚠️")
    with the_khung():
        section_header("2", "Lịch theo khối & đối chiếu số phòng",
                       "<i>Mỗi khối các buổi thi, giờ có mặt – làm bài – kết thúc · so số phòng trong lịch với số phòng "
                       "app đã xếp.</i>")
        ds_khoi = sorted({k for v in lich["Khối thi"] for k in lk.tach_khoi(
            str(v).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS").replace("THPT (10–12)", "THPT"))})
        t_lich, t_dc = st.tabs(["📅 Lịch theo khối", f"🔎 Đối chiếu số phòng" + (f" · {n_lech} ⚠️" if n_lech else " · ✅")])
        with t_lich:
            if ds_khoi:
                k1_, k2_ = st.columns([4, 1.3], vertical_alignment="center")
                k_chon = k1_.radio("Khối", ds_khoi, horizontal=True, key="lkt_khoi_xem",
                                   format_func=lambda k: f"Khối {k}", label_visibility="collapsed")
                _td = _tieu_de_mau()
                k2_.download_button("📅 Xuất lịch từng khối (Excel)",
                                    _luoi(lk.xuat_lich_khoi, lich, ss.lich_kt_tai_lop, ds_khoi, _td[0], _td[1]),
                                    "lich_kiem_tra_theo_khoi.xlsx",
                                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    type="primary", width="stretch", key="dl_lich_khoi", on_click="ignore",
                                    help="Mỗi khối 1 sheet.")
                lk_k = lk.lich_theo_khoi(lich, k_chon)
                st.dataframe(lk_k[["Ngày", "Buổi", "Môn", "Thời gian", "Có mặt", "Bắt đầu", "Kết thúc", "Ghi chú"]],
                             hide_index=True, width="stretch", height=min(35 * len(lk_k) + 40, 460))
        with t_dc:
            st.markdown("<span style='color:#64748B;font-size:.85rem'>Số phòng app đã xếp ở tab 🏫 / 🔀 / 📚. "
                        "<i>Môn lựa chọn chưa xếp: ghi 'tab 📚'.</i></span>", unsafe_allow_html=True)
            st.dataframe(_so_sang_chu(pd.DataFrame(dc), ["Lịch", "App xếp"]), hide_index=True, width="stretch",
                         height=min(35 * len(dc) + 40, 460))
            st.caption("⚠️ = số phòng khác lịch: phòng chung khối → đổi *Sức chứa phòng thi chung*; tại lớp → "
                       "*Sức chứa phòng tại lớp* (tách lớp đông) ở tab 🏫.")
    with the_khung():
        section_header("3", "Phân công giám thị theo lịch",
                       "<ul><li>Mỗi phòng của mỗi buổi thi đủ số giám thị; <b>không coi 2 buổi chồng giờ</b> "
                       "(theo giờ có mặt – kết thúc), tránh coi môn mình dạy nếu đủ người, chia đều số lượt.</li>"
                       "<li><i>Tên phòng lấy từ tab Thi tại lớp nếu đã xếp, không thì Phòng 01, 02…</i></li></ul>")
        ds_gv = [t for t in ss.teachers["Tên giáo viên"].dropna().astype(str) if t.strip()]
        p1, p2, p3 = st.columns([1, 2.4, 1])
        so_gt = p1.number_input("Giám thị / phòng", 1, 4, 2, key="lk_so_gt")
        loai = p2.multiselect("Giáo viên KHÔNG coi thi", ds_gv, key="lk_loai_tru")
        tranh = p3.checkbox("Không coi môn mình dạy", value=True, key="lk_tranh_mon")
        if st.button("🎲 Phân công giám thị", type="primary", key="lk_phan_cong"):
            mon_gv: dict = {}
            for _, a_ in ss.activities.iterrows():
                for g in [a_.get("GV chính")] + pcg.tach_gv(a_.get("GV phụ (đồng giảng)")):
                    if not _o_trong(g):
                        mon_gv.setdefault(str(g), set()).add(str(a_.get("Môn") or ""))
            phong_b = {}
            for i, r in lich.reset_index(drop=True).iterrows():
                ph_ = None if hinh_thuc_buoi_thi(r) == "Môn lựa chọn" else _phong_app_xep(r)
                so = pd.to_numeric(r["Số phòng"], errors="coerce")
                if ph_ and (pd.isna(so) or len(ph_) == int(so)):
                    phong_b[i] = ph_
            ss.lich_coi_thi, ss["_lk_cb"] = lk.phan_cong_coi_thi(
                lich, [g for g in ds_gv if g not in loai], int(so_gt), mon_gv, tranh, phong_b)
        kq_ct = ss.get("lich_coi_thi")
        if isinstance(kq_ct, pd.DataFrame) and not kq_ct.empty:
            for x_ in (ss.get("_lk_cb") or [])[:10]:
                st.warning(x_)
            cot_gt = [c for c in kq_ct.columns if c.startswith("Giám thị")]
            luot = pd.Series([g for c in cot_gt for g in kq_ct[c] if g]).value_counts()
            st.caption(f"{len(kq_ct)} lượt phòng · {len(luot)} giáo viên · mỗi GV {luot.min()}–{luot.max()} lượt")
            st.dataframe(kq_ct, hide_index=True, width="stretch", height=420)
            theo_gv = pd.DataFrame([{"Giáo viên": g, "Ngày": r["Ngày"], "Giờ": r["Giờ"], "Môn": r["Môn"],
                                     "Khối": r["Khối thi"], "Phòng": r["Phòng"]}
                                    for _, r in kq_ct.iterrows() for c in cot_gt for g in [r[c]] if g])
            theo_gv = theo_gv.sort_values(["Giáo viên", "Ngày", "Giờ"], key=lambda s: s.map(str))
            st.download_button("📊 Xuất Excel phân công giám thị (theo buổi + theo GV)",
                               _luoi(excel_nhieu_sheet, {"Theo_buoi_thi": kq_ct, "Theo_giao_vien": theo_gv}),
                               "phan_cong_giam_thi.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                               key="dl_lk_ct", on_click="ignore")
    with the_khung():
        section_header("4", "In lịch kiểm tra từng lớp (mẫu bảng đen của trường)",
                       "<ul><li>Mỗi lớp 1 trang, 2 tuần trên / dưới (VD Thứ 5 → Thứ 4 tuần sau, không chia tuần): mỗi ngày ghi <b>giờ làm bài + môn</b> lớp đó kiểm tra. Môn lựa "
                       "chọn chỉ hiện ở lớp học môn đó (theo <b>Môn cụ thể</b> trong phân công, chưa có thì theo danh sách "
                       "học sinh nhóm môn); các môn thi cùng giờ gộp 1 thẻ.</li><li><i>Các môn kiểm tra tại lớp theo TKB "
                       "(Tin học, Công nghệ…) ghi ở phần ghi chú cuối trang.</i></li></ul>")
        hs_ = ss.get("tl_hoc_sinh")
        ds_lop_all = pcg.thu_tu_lop(hs_[el.COT_LOP].astype(str).unique().tolist() if isinstance(hs_, pd.DataFrame)
                                    and not hs_.empty else ss.classes["Tên lớp"].astype(str).tolist())
        _d0 = next((lk.ngay_cua(v) for v in lich["Ngày"] if lk.ngay_cua(v)), None)
        _nam = (f"{_d0.year} - {_d0.year + 1}" if _d0 and _d0.month >= 8 else f"{_d0.year - 1} - {_d0.year}") if _d0 else ""
        with st.container(border=True):
            st.markdown("**📥 Lịch thi môn phụ** (Tin học, Công nghệ… — *chỉ dùng cho lịch kiểm tra từng lớp, không "
                        "xếp phòng*). File cùng mẫu lịch chính, hoặc bảng: Ngày · Lớp hoặc Khối · Môn · Giờ (07:30-08:15) "
                        "/ Bắt đầu · Kết thúc.")
            up_p = st.file_uploader("Upload lịch thi môn phụ", type=["xls", "xlsx"], key="lkl_up_phu",
                                    label_visibility="collapsed")
            if up_p is not None and ss.get("_lkl_phu_da") != f"{up_p.name}:{up_p.size}":
                try:
                    bang_p = gd.doc_excel(up_p, sheet_name=None, header=None, dtype=object)
                    kq_p, loi_p = None, ""
                    for raw_p in bang_p.values():
                        try:
                            kq_p = lk.doc_lich_mon_phu(raw_p)
                            if not kq_p.empty:
                                break
                        except ValueError as e_:
                            loi_p = str(e_)
                    if kq_p is None or kq_p.empty:
                        st.error("Không đọc được lịch môn phụ. " + loi_p)
                    else:
                        ss.lich_mon_phu = kq_p
                        ss["_lkl_phu_da"] = f"{up_p.name}:{up_p.size}"
                        st.rerun()
                except ImportError:
                    st.error("Máy chủ chưa đọc được file .xls — mở bằng Excel, lưu thành .xlsx rồi upload lại.")
            lmp_ = ss.get("lich_mon_phu")
            if isinstance(lmp_, pd.DataFrame) and not lmp_.empty:
                p1, p2 = st.columns([4, 1])
                p1.caption(f"Đã có {len(lmp_)} buổi thi môn phụ: " + ", ".join(dict.fromkeys(lmp_["Môn"].astype(str))))
                if p2.button("🗑️ Bỏ lịch môn phụ", key="lkl_bo_phu", width="stretch"):
                    ss.lich_mon_phu = pd.DataFrame(columns=lk.COT_MON_PHU)
                    ss.pop("_lkl_phu_da", None)
                    st.rerun()
                ss.lich_mon_phu = bang_nhap(lmp_.fillna("").astype(str), num_rows="dynamic", width="stretch",
                                            key="editor_lich_mon_phu")
            st.text_input("Môn thi 2 tiết liền (ghi 'Tiết 4' sẽ in 'Tiết 4, 5') — cách nhau dấu phẩy",
                          "Trải nghiệm hướng nghiệp", key="lkl_mon_2_tiet")
        i1, i2, i3 = st.columns([2, 1, 3])
        tieu = i1.text_input("Tiêu đề", "LỊCH KIỂM TRA CUỐI HKI", key="lkl_tieu_de")
        nam = i2.text_input("Năm học", _nam, key="lkl_nam")
        _loc_chon("lkl_lop", ds_lop_all)
        chon = i3.multiselect("Lớp (để trống = tất cả)", ds_lop_all, key="lkl_lop")
        _d_cuoi = max((lk.ngay_cua(v) for v in lich["Ngày"] if lk.ngay_cua(v)), default=None)
        _mac_dinh = ""
        if _d_cuoi:   # mặc định: thứ 6 tuần thi cuối = HS nghỉ, GV chấm bài (nếu sau ngày thi cuối)
            import datetime as _dt
            _t6 = _d_cuoi - _dt.timedelta(days=_d_cuoi.weekday()) + _dt.timedelta(days=4)
            _mac_dinh = f"{_t6:%d/%m/%Y}: Học sinh nghỉ – Giáo viên chấm bài thi" if _t6 > _d_cuoi else ""
        ndb_txt = st.text_area("Ngày đặc biệt (mỗi dòng 'ngày: nội dung') — ghi 1 thẻ thay cho cả ngày",
                               _mac_dinh, key="lkl_ndb", height=68)
        ndb = {}
        for dong_ in (ndb_txt or "").splitlines():
            if ":" in dong_:
                ng_, nd_ = dong_.split(":", 1)
                d_ = lk.ngay_cua(ng_.strip()) or (lk.ngay_cua(f"{ng_.strip()}/{_d_cuoi.year}") if _d_cuoi else None)
                if d_ and nd_.strip():
                    ndb[d_] = nd_.strip()
        if st.button("🖨️ Tạo lịch kiểm tra từng lớp", type="primary", width="stretch", key="lkl_tao"):
            with st.spinner("Đang vẽ lịch từng lớp..."):
                tr_ = trang_lich_lop(chon or ds_lop_all, ndb, [x.strip() for x in str(
                    ss.get("lkl_mon_2_tiet", "Trải nghiệm hướng nghiệp")).split(",") if x.strip()])
                goc = Path(__file__).parent / "assets"
                ss["_lkl_pdf"] = lk.pdf_lich_lop(tr_, str(goc / "mau_lich_kiem_tra.pdf"), str(goc / "DejaVuSans.ttf"),
                                                 str(goc / "DejaVuSans-Bold.ttf"), tieu, nam,
                                                 logo_mac_dinh=str(goc / "logo_truong.png")) if tr_ else b""
                ss["_lkl_so"] = len(tr_)
                ss["_lkl_ten"] = [t["lop"] for t in tr_]
                ss["_lkl_anh"] = {}
                if ss["_lkl_pdf"] and not _TAI_THEO_YEU_CAU:   # Streamlit cũ: tạo sẵn ảnh
                    for dd_ in ("PNG", "JPG"):
                        ss["_lkl_anh"][dd_] = lk.anh_tu_pdf(ss["_lkl_pdf"], ss["_lkl_ten"], dd_)[0]
        if ss.get("_lkl_pdf"):
            pdf_, ten_ds, n_ = ss["_lkl_pdf"], ss.get("_lkl_ten", []), ss.get("_lkl_so", 0)
            d1, d2, d3 = st.columns(3)
            d1.download_button(f"⬇️ PDF ({n_} trang)", pdf_, "lich_kiem_tra_tung_lop.pdf", "application/pdf",
                               width="stretch", key="lkl_tai", on_click="ignore")
            for cot_, dd_, mime_ in ((d2, "PNG", "image/png"), (d3, "JPG", "image/jpeg")):
                duoi = dd_.lower()
                ten1 = re.sub(r"[^\w.-]+", "_", ten_ds[0]) if ten_ds else "lop"
                ten_f = f"lich_kiem_tra_{ten1}.{duoi}" if n_ == 1 else f"lich_kiem_tra_tung_lop_{duoi}.zip"
                du = (ss["_lkl_anh"].get(dd_) if not _TAI_THEO_YEU_CAU else
                      (lambda p=pdf_, t=tuple(ten_ds), d=dd_: lk.anh_tu_pdf(p, list(t), d)[0]))
                cot_.download_button(f"🖼️ Ảnh {dd_} ({n_} lớp{', .zip' if n_ > 1 else ''})", du, ten_f,
                                     mime_ if n_ == 1 else "application/zip", width="stretch", key=f"lkl_tai_{duoi}",
                                     help="Mỗi lớp 1 ảnh ≈2900×2060, đặt tên theo lớp; nhiều lớp gom 1 file .zip.", on_click="ignore")
        elif ss.get("_lkl_so") == 0:
            st.warning("Không có lớp nào có buổi kiểm tra trong lịch.")


def sbd_chung_ky_thi() -> dict:
    """SBD DUY NHẤT của mỗi học sinh cho cả kỳ thi, đánh theo thiết lập ở tab 🏫 trên TOÀN BỘ học sinh
    (mọi khối) -> {(họ tên, lớp): SBD}. Tab 📚 dùng lại, không tự sinh số khác (thi thử TN có SBD riêng). Rỗng nếu tab 🏫 chưa có DS."""
    ss = st.session_state
    hs = ss.get("tl_hoc_sinh")
    if not isinstance(hs, pd.DataFrame) or hs.empty:
        return {}
    kh = ss.get("tl_ke_hoach")
    mon_chung = ({int(r["Khối"]): el.tach_ds_mon(r["Môn thi chung toàn khối"]) for _, r in kh.iterrows()
                  if str(r["Khối"]).strip().isdigit()} if isinstance(kh, pd.DataFrame) else {})
    tham = ("khoi" if str(ss.get("tl_sbd_theo", "Liên tục")).startswith("Mỗi") else "truong",
            "lop" if str(ss.get("tl_thu_tu", "Theo lớp")).startswith("Theo lớp") else "abc",
            str(ss.get("tl_tien_to") or ""), int(ss.get("tl_so_bd", 1) or 1))
    khoa = (len(hs), pd.util.hash_pandas_object(hs.astype(str), index=False).sum(), tham, str(sorted(mon_chung.items())))
    bo = ss.get("_sbd_chung")
    if not bo or bo[0] != khoa:
        bo = ss["_sbd_chung"] = (khoa, el.sbd_toan_truong(hs, *tham, mon_chung=mon_chung))
    return bo[1]


def nhom_thi_chung() -> list[dict]:
    """Các nhóm khối thi CHUNG cùng lúc (theo kế hoạch + lịch): [{"khoi": [9, 12], "mon": [...], "buoi": [dòng lịch],
    "so_phong": số phòng lịch}]. Không có lịch: 1 nhóm gồm mọi khối có môn thi chung."""
    ss = st.session_state
    kh = ss.get("tl_ke_hoach")
    chung = ({int(r["Khối"]): el.tach_ds_mon(r["Môn thi chung toàn khối"]) for _, r in kh.iterrows()
              if str(r["Khối"]).strip().isdigit() and el.tach_ds_mon(r["Môn thi chung toàn khối"])}
             if isinstance(kh, pd.DataFrame) else {})
    if not chung:
        return []
    lich = ss.get("lich_kt")
    nhom: dict = {}
    if isinstance(lich, pd.DataFrame) and not lich.empty:
        for _, r in lich.iterrows():
            ds_buoi = tuple(lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace(
                "THCS (6–9)", "THCS").replace("THPT (10–12)", "THPT")))
            mon_r = tn.khoa(tn.chuan_mon(r["Môn"]))
            # buổi thi có ít nhất 1 khối thi CHUNG môn này -> cả các khối trong buổi (cùng giờ, chung số phòng) vào nhóm
            ds_k = ds_buoi if any(mon_r in {tn.khoa(tn.chuan_mon(m)) for m in chung.get(k, [])} for k in ds_buoi) else ()
            if ds_k:
                g = nhom.setdefault(ds_k, {"khoi": list(ds_k), "mon": [], "buoi": [], "so_phong": 0})
                g["mon"].append(str(r["Môn"]).strip())
                g["buoi"].append(r)
                so = pd.to_numeric(r["Số phòng"], errors="coerce")
                g["so_phong"] = max(g["so_phong"], int(so) if pd.notna(so) else 0)
    # MỖI KHỐI THI RIÊNG (Toán – Văn khối 9 riêng, khối 12 riêng); các khối thi cùng giờ chia số phòng của lịch
    # theo tỉ lệ học sinh và đánh số phòng nối tiếp để không trùng phòng.
    hs = ss.get("tl_hoc_sinh")
    dem = (hs[el.COT_LOP].map(el.khoi_cua).value_counts().to_dict() if isinstance(hs, pd.DataFrame) and not hs.empty
           else {})
    ra = []
    for ds_k, g in nhom.items():
        chia = el.chia_phong_theo_ti_le({k: int(dem.get(k, 0)) for k in ds_k}, g["so_phong"])
        dau = 1
        for k in sorted(ds_k):
            ra.append({"khoi": [k], "mon": list(dict.fromkeys(g["mon"])), "buoi": g["buoi"],
                       "so_phong": int(chia.get(k, 0)), "so_dau": dau,
                       "cung_gio": [x for x in sorted(ds_k) if x != k], "so_phong_lich": g["so_phong"]})
            dau += int(chia.get(k, 0)) or 0
    con = [k for k in chung if not any(k in x["khoi"] for x in ra)]
    for k in con:
        ra.append({"khoi": [k], "mon": list(chung[k]), "buoi": [], "so_phong": 0, "so_dau": 1, "cung_gio": [],
                   "so_phong_lich": 0})
    return sorted(ra, key=lambda x: x["khoi"][0])


def module_thi_chung_khoi():
    """Toán – Văn (môn thi chung toàn khối): các khối thi cùng giờ gộp chung dãy phòng, đúng số phòng theo lịch,
    trộn lớp trong khối, theo SBD chung cả kỳ thi."""
    ss = st.session_state
    hs = ss.get("tl_hoc_sinh")
    if not isinstance(hs, pd.DataFrame) or hs.empty:
        st.info("Chưa có danh sách học sinh — nhập ở ô 📥 phía trên hoặc tab 🏫.")
        return
    ds_nhom = nhom_thi_chung()
    if not ds_nhom:
        st.info("Kế hoạch thi (tab 🏫) chưa có khối nào ghi **Môn thi chung toàn khối** (VD khối 9, 12: Toán, Ngữ văn).")
        return
    if not isinstance(ss.get("tv_kq"), dict):
        ss.tv_kq = {}
    sbd = sbd_chung_ky_thi()
    _td = _tieu_de_mau()
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    for i_g, g in enumerate(ds_nhom):
        ton_g = "xanh" if i_g % 2 == 0 else "dong"   # nhóm khối cạnh nhau khác tông
        khoa_g = ",".join(map(str, g["khoi"]))
        with the_khung():
            n_hs = int(hs[el.COT_LOP].map(el.khoi_cua).isin(g["khoi"]).sum())
            section_header("🔀", f"Khối {', '.join(map(str, g['khoi']))} — {', '.join(dict.fromkeys(g['mon']))}",
                           f"<ul><li>{n_hs} học sinh khối {khoa_g} thi chung (trộn lớp trong khối, theo SBD).</li>"
                           + (f"<li><i>Thi cùng giờ với khối {', '.join(map(str, g['cung_gio']))}: lịch {g['so_phong_lich']} "
                              f"phòng cho cả {len(g['cung_gio']) + 1} khối → khối {khoa_g} {g['so_phong']} phòng, đánh số "
                              f"từ {g['so_dau']} để không trùng phòng.</i></li>" if g.get("cung_gio") else "")
                           + ("<li>Lịch: " + " · ".join(f"<b>{html.escape(str(r['Môn']))}</b> {html.escape(str(r['Ngày']))} "
                                                         f"{r['Có mặt']}–{r['Kết thúc']} ({r['Số phòng']} phòng)"
                                                         for r in g["buoi"]) + "</li>" if g["buoi"] else "")
                           + "</ul>")
            with nhom("🏫 Phòng thi & cách chia", "số phòng · sức chứa · tên / phòng thật · cách chia học sinh", ton=ton_g, muc=1):
                c1, c2, c3, c4 = st.columns(4)
                so_phong = c1.number_input("Số phòng (theo lịch; 0 = theo sức chứa)", 0, 200, int(g["so_phong"]),
                                           key=f"tv_sp_{khoa_g}")
                cap = c2.number_input("Sức chứa (khi số phòng = 0)", 10, 60, 24, key=f"tv_cap_{khoa_g}")
                ten_p = c3.text_input("Tên phòng", "Phòng", key=f"tv_ten_{khoa_g}")
                so_dau = c4.number_input("Đánh số phòng từ", 1, 999, int(g.get("so_dau", 1)), key=f"tv_dau_{khoa_g}")
                _chon = chon_phong(f"Phòng thi thật (tick theo thứ tự phòng 1, 2, 3…; cần {int(so_phong) or '…'} phòng; để "
                                   "trống = Phòng 01, 02…)", f"tv_ten_chon_{khoa_g}",
                                   [x.strip() for x in re.split(r"[\n;]", ss.get(f"tv_ds_ten_{khoa_g}", "") or "") if x.strip()])
                if _chon is not None:
                    ten_list = list(_chon)
                else:
                    ds_ten = st.text_area(
                        "Tên phòng thật (tuỳ chọn) — mỗi dòng 1 tên, theo thứ tự phòng 1, 2, 3…; để trống = Phòng 01, 02…",
                        key=f"tv_ds_ten_{khoa_g}", height=90, placeholder="P.201\nP.202\nP.203\n…")
                    ten_list = [x.strip() for x in re.split(r"[\n;]", ds_ten or "") if x.strip()]
                cach_tv = khung_cach_chia("tv_" + khoa_g.replace(",", "_"), vien=False)
            x1_, x2_ = st.columns([2, 1])
            if x1_.button(f"🔀 Xếp phòng Toán – Văn khối {khoa_g}", type="primary", width="stretch", key=f"tv_xep_{khoa_g}"):
                ss.tv_kq[khoa_g] = {"kq": el.doi_ten_phong(
                    _xep_voi_cach_chia(cach_tv, el.xep_chung_khoi, hs, sbd, g["khoi"], int(so_phong), int(cap), ten_p,
                                       int(so_dau), tron_lop=bool(ss.get("exam_tron_lop", True))), ten_list),
                    "mon": list(dict.fromkeys(g["mon"])), "khoi": g["khoi"]}
            if x2_.button("✏️ Áp dụng tên phòng", width="stretch", key=f"tv_ten_ap_{khoa_g}",
                          disabled=not ss.tv_kq.get(khoa_g),
                          help="Đổi tên phòng của kết quả đã xếp theo danh sách bên trái, không xếp lại."):
                ss.tv_kq[khoa_g]["kq"] = el.doi_ten_phong(ss.tv_kq[khoa_g]["kq"], ten_list, theo_goc=True)
            kq_g = ss.tv_kq.get(khoa_g)
            if not kq_g or kq_g["kq"]["phong"].empty:
                continue
            ph = kq_g["kq"]["phong"]
            with nhom(f"✅ Kết quả — {len(ph)} phòng · {int(ph['Sĩ số'].sum())} học sinh", "tải file in · xem từng phòng", ton=ton_g, muc=3):
                tk = ph.groupby("Khối").agg(**{"Số phòng": ("Phòng", "size"), "Số HS": ("Sĩ số", "sum"),
                                               "Phòng": ("Phòng", lambda s: f"{s.iloc[0]} → {s.iloc[-1]}")}).reset_index()
                st.dataframe(tk, hide_index=True, width="stretch")
                d1, d2, d3 = st.columns(3)
                d1.download_button("🧾 Danh sách phòng (mẫu in)", _luoi(tn.xuat_mau_phong, _hoan(_gan_ngay, _hoan(el.trang_in_chung_khoi, kq_g["kq"], kq_g["mon"]), ngay_thi_theo_mon(), kq_g.get("khoi")), *_td), f"phong_thi_chung_khoi_{khoa_g}.xlsx", xlsx,
                    type="primary", width="stretch", key=f"tv_dl_mau_{khoa_g}", on_click="ignore")
                d2.download_button("🪑 Sơ đồ chỗ ngồi", _luoi(tn.xuat_so_do, _so_do_xao(_hoan(el.trang_in_chung_khoi, kq_g["kq"], kq_g["mon"])), **_sd_cfg(), ten_truong=_td[0], ten_ky_thi=_td[1], don_vi=_td[2]), f"so_do_chung_khoi_{khoa_g}.xlsx", xlsx, width="stretch",
                    key=f"tv_dl_sd_{khoa_g}", on_click="ignore")
                d3.download_button("📊 Excel phòng + học sinh",
                                   _luoi(excel_nhieu_sheet, {"Phong": ph, "Hoc_sinh": kq_g["kq"]["hoc_sinh"]}), f"chung_khoi_{khoa_g}.xlsx", xlsx,
                                   width="stretch", key=f"tv_dl_xls_{khoa_g}", on_click="ignore")
                p1, p2 = st.columns([1.25, 1.75])
                with p1:   # bảng phòng gọn: bỏ cột Khối / Phòng gốc (đã ghi ở tiêu đề), cột vừa chữ
                    ph_x = ph[[c for c in ["Phòng", "Sĩ số", "SBD từ", "SBD đến"] if c in ph.columns]]
                    st.markdown("**Danh sách phòng**")
                    st.dataframe(ph_x, hide_index=True, width="stretch", height=min(35 * len(ph_x) + 40, 520),
                                 column_config={"Phòng": st.column_config.TextColumn(width="medium"),
                                                "Sĩ số": st.column_config.NumberColumn(width="small")})
                with p2:
                    p_chon = st.selectbox("Xem phòng", ph["Phòng"].tolist(), key=f"tv_xem_{khoa_g}")
                    hs_p = kq_g["kq"]["hoc_sinh"]
                    hs_p = hs_p[hs_p["Phòng"] == p_chon][["STT", "SBD", "Họ và tên", "Lớp"]]
                    st.dataframe(hs_p, hide_index=True, width="stretch", height=min(35 * len(hs_p) + 40, 470))


def chi_tiet_phong_thi(bo_lc_khoi: int | None = None, co_lc: bool = True) -> list[dict]:
    """Mọi lượt dùng phòng theo lịch (từ 🏫 Thi tại lớp, 🔀 Toán – Văn chung khối, 📚 Môn lựa chọn):
    [{Ngày, _bd, _kt (phút có mặt / kết thúc), Có mặt, Giờ làm bài, Môn, Khối, Hình thức, Nhóm, Phòng, Sĩ số,
    SBD từ, SBD đến}] — bỏ môn lựa chọn khối bo_lc_khoi (khối đang xếp lại)."""
    ss = st.session_state
    lich = ss.get("lich_kt")
    if not isinstance(lich, pd.DataFrame) or lich.empty:
        return []
    buoi = []
    for _, r in lich.iterrows():
        m = re.search(r"\d{1,2}/\d{1,2}/\d{4}", str(r["Ngày"]))
        cm, bdl, ktl = _chuoi_o(r["Có mặt"]), _chuoi_o(r["Bắt đầu"]), _chuoi_o(r["Kết thúc"])
        bd, kt = lk.phut(cm or bdl), lk.phut(ktl)
        if not m or bd is None or kt is None:
            continue
        ks = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                          .replace("THPT (10–12)", "THPT"))
        buoi.append({"ngay": m.group(0), "bd": bd, "kt": kt, "mon": _chuoi_o(r["Môn"]), "ks": ks, "co_mat": cm,
                     "gio": f"{bdl or cm}–{ktl}", "lc": hinh_thuc_buoi_thi(r) == "Môn lựa chọn"})

    def dong(b, mon, k, ht, phong, si_so="", tu="", den="", nhom=""):
        return {"Ngày": b["ngay"], "_bd": b["bd"], "_kt": b["kt"], "Có mặt": b["co_mat"], "Giờ làm bài": b["gio"],
                "Môn": mon, "Khối": k, "Hình thức": ht, "Nhóm": nhom, "Phòng": str(phong), "Sĩ số": si_so,
                "SBD từ": tu, "SBD đến": den}
    ra = []
    tv = ss.get("tv_kq") or {}
    khoi_tv = {k for g in tv.values() if g for k in g.get("khoi", [])}
    tl = ss.get("tl_kq")
    if tl and isinstance(tl.get("phong"), pd.DataFrame) and not tl["phong"].empty:
        kh = ss.get("tl_ke_hoach")
        chung = ({int(r["Khối"]): el.tach_ds_mon(r["Môn thi chung toàn khối"]) for _, r in kh.iterrows()
                  if str(r["Khối"]).strip().isdigit()} if isinstance(kh, pd.DataFrame) else {})
        mon_tl = {int(k): v for k, v in (ss.get("tl_kq_mon") or {}).items()}
        pc = tl.get("phong_chung")
        for b in buoi:
            if b["lc"]:   # buổi môn lựa chọn do tab 📚 xếp — không tính phòng lớp là đang thi tại lớp
                continue
            for k in b["ks"]:
                if k == 12 and el._km(b["mon"]) in {el._km(m) for m in (ss.get("lcl_toan_khoi_12") or [])}:
                    continue   # môn thi toàn khối 12 đã xếp phòng ở tab 📚 (chia nhóm thi TN)
                if any(el._km(x) == el._km(b["mon"]) for x in mon_tl.get(k, [])):
                    for _, p in tl["phong"][tl["phong"]["Khối"] == k].iterrows():
                        ra.append(dong(b, b["mon"], k, "Tại lớp", p["Phòng"], p.get("Sĩ số", ""), p.get("SBD từ", ""),
                                       p.get("SBD đến", "")))
                elif (k not in khoi_tv and isinstance(pc, pd.DataFrame) and not pc.empty
                      and any(el._km(x) == el._km(b["mon"]) for x in chung.get(k, []))):
                    for _, p in pc[(pc["Khối"] == k) & (pc["Môn"].map(el._km) == el._km(b["mon"]))].iterrows() \
                            if "Môn" in pc.columns else pc[pc["Khối"] == k].iterrows():
                        ra.append(dong(b, b["mon"], k, "Chung khối", p["Phòng"], p.get("Sĩ số", ""),
                                       p.get("SBD từ", ""), p.get("SBD đến", "")))
    for g in tv.values():
        if not g or not isinstance(g.get("kq", {}).get("phong"), pd.DataFrame):
            continue
        ph = g["kq"]["phong"]
        for b in buoi:
            if any(el._km(x) == el._km(b["mon"]) for x in g["mon"]):
                for _, p in ph[ph["Khối"].isin(b["ks"])].iterrows():
                    ra.append(dong(b, b["mon"], int(p["Khối"]), "Chung khối (Toán – Văn)", p["Phòng"], p.get("Sĩ số", ""),
                                   p.get("SBD từ", ""), p.get("SBD đến", "")))
    lc = ss.get("lcl_kq")
    if co_lc and lc and not lc["phong"].empty:
        gio = {(b["ngay"], el._km(b["mon"]), k): b for b in buoi for k in b["ks"]}
        for _, p in lc["phong"].iterrows():
            if bo_lc_khoi is not None and int(p["Khối"]) == int(bo_lc_khoi):
                continue
            b = gio.get((str(p["Ngày"]), el._km(str(p["Môn"]).split(" + ")[0]), int(p["Khối"])))
            if b:
                ra.append(dong(b, p["Môn"], int(p["Khối"]), "Môn lựa chọn", p["Phòng"], p.get("Sĩ số", ""),
                               p.get("SBD từ", ""), p.get("SBD đến", ""), str(p.get("Nhóm", "") or "")))
    return ra


def phong_ban_theo_gio(bo_lc_khoi: int | None = None, co_lc: bool = True) -> list[tuple]:
    """[(ngày dd/mm/yyyy, phút có mặt, phút kết thúc, phòng, môn, nguồn)] — dùng tránh / kiểm tra trùng phòng."""
    return [(r["Ngày"], r["_bd"], r["_kt"], r["Phòng"], r["Môn"], f"{r['Hình thức']} K{r['Khối']}")
            for r in chi_tiet_phong_thi(bo_lc_khoi, co_lc)]


def bao_cao_ky_thi(bang_hs: pd.DataFrame, mon_theo_khoi: dict) -> dict:
    """Báo cáo tổng quát: số HS, lượt thi theo môn, thi lựa chọn, lựa chọn không phải môn TN, lịch thi chính
    (giờ, phòng, sĩ số), bảng phòng × buổi. -> {"tong": DataFrame, "mon": …, "lc": …, "lc_khong_tn": …,
    "lich": …, "phong": …, "chi_tiet": …}."""
    ss = st.session_state
    hs = ss.get("tl_hoc_sinh")
    ct = pd.DataFrame(chi_tiet_phong_thi())
    # 1. số học sinh / lượt thi theo khối
    tong = []
    if isinstance(hs, pd.DataFrame) and not hs.empty:
        k_ = hs["Lớp"].map(el.khoi_cua)
        for k in sorted(k_.dropna().unique()):
            d_ = bang_hs[bang_hs["Khối"] == k] if "Khối" in bang_hs.columns else pd.DataFrame()
            cot = [n for n, _ in mon_theo_khoi.get(k, []) if n in d_.columns]
            luot = int(((d_[cot] != "") & (d_[cot] != el.KHONG_THI)).sum().sum()) if cot else 0
            tong.append({"Khối": int(k), "Số lớp": int(hs[k_ == k]["Lớp"].nunique()), "Số học sinh": int((k_ == k).sum()),
                         "Số môn thi": len(cot), "Lượt thi đã có phòng": luot})
    tong = pd.DataFrame(tong)
    if not tong.empty:
        tong = pd.concat([tong.astype(object), pd.DataFrame([{
            "Khối": "Tổng", "Số lớp": int(tong["Số lớp"].sum()), "Số học sinh": int(tong["Số học sinh"].sum()),
            "Số môn thi": "", "Lượt thi đã có phòng": int(tong["Lượt thi đã có phòng"].sum())}])], ignore_index=True)
    # 2. môn thi theo khối: số HS thi
    mon = []
    for k, ds in sorted(mon_theo_khoi.items()):
        d_ = bang_hs[bang_hs["Khối"] == k] if "Khối" in bang_hs.columns else pd.DataFrame()
        for nhan, m in ds:
            if nhan in d_.columns:
                mon.append({"Khối": k, "Môn": m, "Ngày · giờ": nhan[len(m):].strip(" ()"),
                            "Số HS thi": int(((d_[nhan] != "") & (d_[nhan] != el.KHONG_THI)).sum()),
                            "Không thi (môn lựa chọn)": int((d_[nhan] == el.KHONG_THI).sum()),
                            "Chưa xếp phòng": int((d_[nhan] == "").sum())})
    mon = pd.DataFrame(mon)
    # 3. thi lựa chọn (theo DSHS nhóm môn) & lựa chọn không phải môn thi TN (khối 12)
    hs_lc, hs_tn = ss.get("exam_students"), ss.get("tn_hoc_sinh")
    lc, lc_ktn = [], []
    if isinstance(hs_lc, pd.DataFrame) and not hs_lc.empty:
        dem = Counter()
        for _, h in hs_lc.iterrows():
            for m in tn.tach_mon(h["Môn thi"]):
                dem[(el.khoi_cua(h["Lớp"]), m)] += 1
        lc = [{"Khối": k, "Môn lựa chọn": m, "Số HS": n} for (k, m), n in sorted(dem.items(), key=lambda x: (x[0][0] or 0, x[0][1]))]
    if isinstance(hs_tn, pd.DataFrame) and not hs_tn.empty and tn.COT_LC in hs_tn.columns:
        dem, so_em = Counter(), 0
        for _, h in hs_tn.iterrows():
            tn_ = {el._km(m) for m in tn.tach_mon(h[tn.COT_MON])}
            khac = [m for m in tn.tach_mon(h[tn.COT_LC]) if el._km(m) not in tn_]
            so_em += bool(khac)
            for m in khac:
                dem[m] += 1
        lc_ktn = [{"Môn lựa chọn (không phải môn thi TN)": m, "Số HS khối 12": n} for m, n in dem.most_common()]
        if lc_ktn:
            lc_ktn.append({"Môn lựa chọn (không phải môn thi TN)": f"Tổng số em có ít nhất 1 môn", "Số HS khối 12": so_em})
    # 4. lịch thi chính: mỗi buổi — giờ, môn, khối, hình thức, phòng, sĩ số
    lich = pd.DataFrame()
    phong = pd.DataFrame()
    if not ct.empty:
        ct["Sĩ số"] = pd.to_numeric(ct["Sĩ số"], errors="coerce").fillna(0).astype(int)
        ct["_ngay"] = pd.to_datetime(ct["Ngày"], format="%d/%m/%Y", errors="coerce")
        ct = ct.sort_values(["_ngay", "_bd", "Khối", "Môn", "Phòng"], key=lambda s: s.map(
            lambda v: (0, v) if not isinstance(v, str) else (1, v))).reset_index(drop=True)
        lich = ct.groupby(["Ngày", "Có mặt", "Giờ làm bài", "Môn", "Khối", "Hình thức", "Nhóm"], sort=False).agg(
            **{"Số phòng": ("Phòng", "size"), "Số HS": ("Sĩ số", "sum"),
               "Phòng": ("Phòng", lambda s: ", ".join(map(str, s)))}).reset_index()
        # bảng phòng × buổi thi
        ct["Buổi"] = ct["Ngày"].str[:5] + " · " + ct["Giờ làm bài"]
        ct["Ô"] = ct.apply(lambda r: f"{r['Môn']} · K{r['Khối']} ({r['Sĩ số']})", axis=1)
        thu_tu_buoi = list(dict.fromkeys(ct["Buổi"]))
        phong = ct.pivot_table(index="Phòng", columns="Buổi", values="Ô", aggfunc=lambda s: " | ".join(s)).reindex(
            columns=thu_tu_buoi).fillna("")
        phong.insert(0, "Số buổi dùng", (phong != "").sum(axis=1))
        phong = phong.reset_index()
        import re as _re
        phong["_k"] = phong["Phòng"].map(lambda p: [int(x) if x.isdigit() else x for x in _re.split(r"(\d+)", str(p))])
        phong = phong.sort_values("_k").drop(columns="_k").reset_index(drop=True)
    chi = ct.drop(columns=[c for c in ("_bd", "_kt", "_ngay", "Buổi", "Ô") if c in ct.columns]) if not ct.empty else ct
    return {"tong": tong, "mon": mon, "lc": pd.DataFrame(lc), "lc_khong_tn": pd.DataFrame(lc_ktn), "lich": lich,
            "phong": phong, "chi_tiet": chi}


def _ds_phong_tu_xep_phong(giu_nhom: bool = False) -> pd.DataFrame:
    """① Danh sách phòng thi chuẩn lấy THẲNG từ kết quả module 🪑 Xếp phòng thi — STT đúng như danh sách in:
    🏫 thi tại lớp (STT trong phòng lớp; môn thi chung khối của tab này theo Phòng chung), 🔀 Toán – Văn,
    📚 môn lựa chọn (2+ môn thi chung phòng cùng buổi: STT THEO PHÒNG — 1 danh sách liền nhau)."""
    ss = st.session_state
    cot = ["Môn", "Phòng", "STT", "SBD", "Mã HS", "Họ và tên", "Lớp", "Nguồn"]
    phan = []
    tl, mon_tl = ss.get("tl_kq"), {int(k): v for k, v in (ss.get("tl_kq_mon") or {}).items()}
    if isinstance(tl, dict) and isinstance(tl.get("hoc_sinh"), pd.DataFrame) and not tl["hoc_sinh"].empty:
        h = tl["hoc_sinh"]
        lc_k = gd.mon_lua_chon_theo_khoi((ss.get("lcl_kq") or {}).get("hoc_sinh"), ss.get("exam_students"))
        for k, ms in mon_tl.items():
            for m in ms:
                if m and gd.nhom_mon(gd.khoa_mon(m)) not in lc_k.get(k, set()):   # môn lựa chọn: không thi tại lớp
                    phan.append(h[h["Khối"] == k].assign(Môn=m, Nguồn="Thi tại lớp"))
        kh = ss.get("tl_ke_hoach")
        chung = ({int(r["Khối"]): el.tach_ds_mon(r["Môn thi chung toàn khối"]) for _, r in kh.iterrows()
                  if str(r["Khối"]).strip().isdigit()} if isinstance(kh, pd.DataFrame) else {})
        if "Phòng chung" in h.columns:
            for k, ms in chung.items():
                hc = h[(h["Khối"] == k) & (h["Phòng chung"].astype(str).str.strip() != "")].copy()
                if hc.empty:
                    continue
                hc["STT"] = hc.groupby("Phòng chung").cumcount() + 1   # như trang in phòng chung (thứ tự danh sách)
                hc["Phòng"] = hc["Phòng chung"]
                for m in ms:
                    phan.append(hc.assign(Môn=m, Nguồn="Thi tại lớp (phòng chung khối)"))
    for k, v in (ss.get("tv_kq") or {}).items():
        if v and isinstance(v.get("kq", {}).get("hoc_sinh"), pd.DataFrame) and not v["kq"]["hoc_sinh"].empty:
            for m in v["mon"]:
                phan.append(v["kq"]["hoc_sinh"].assign(Môn=m, Nguồn=f"Toán – Văn khối {k}"))
    lc = ss.get("lcl_kq")
    if isinstance(lc, dict) and isinstance(lc.get("hoc_sinh"), pd.DataFrame) and not lc["hoc_sinh"].empty:
        d = gd.ds_tu_mon_lua_chon(lc)
        if not d.empty:
            co = d["_nhom"].fillna("") != ""
            d["STT"] = d["STT"].astype("Int64")
            if not giu_nhom:
                d.loc[co, "STT"] = d.loc[co, "_stt_chung"].astype(int).values   # 2+ môn chung phòng: STT theo phòng
            phan.append(d.assign(Nguồn="Môn lựa chọn"))
    if not phan:
        return pd.DataFrame(columns=cot)
    cot_ = cot + (["_nhom", "_stt_chung", "_stt_nguoc"] if giu_nhom else [])
    out = pd.concat([x.reindex(columns=cot_) for x in phan], ignore_index=True)
    for c in ("Môn", "Phòng", "SBD", "Mã HS", "Họ và tên", "Lớp"):
        out[c] = out[c].map(gd._gon)
    out["STT"] = pd.to_numeric(out["STT"], errors="coerce").astype("Int64")
    return out


def _khoa_ds(df: pd.DataFrame) -> set:
    return set(zip(df["Môn"].map(gd._gon), df["Phòng"].map(gd._gon), pd.to_numeric(df["STT"], errors="coerce"),
                   df["SBD"].map(gd._gon), df["Họ và tên"].map(gd._gon)))


def _khung_chot_ds_in(ds_xp: pd.DataFrame):
    """📌 Chốt danh sách phòng ĐÃ IN: lưu cố định bản danh sách lúc in (STT như bản in) để ghép điểm mã phách sau
    này — sửa / xếp lại phòng sau đó không làm đổi bản đã chốt."""
    ss = st.session_state
    chot = ss.get("ds_da_in")
    with nhom("📌 Chốt danh sách phòng ĐÃ IN (dùng để ghép điểm mã phách)",
              "bấm khi in danh sách phòng phát cho giám thị", ton="dong", muc=2):
        c1, c2 = st.columns([3, 1], vertical_alignment="center")
        if isinstance(chot, dict) and isinstance(chot.get("ds"), pd.DataFrame):
            dc = chot["ds"]
            c1.markdown(f"✅ Đã chốt lúc **{chot.get('thoi_gian', '?')}**: {dc['Phòng'].nunique()} phòng · "
                        f"{len(dc)} lượt thi. Module 🔐 Ghép điểm mã phách dùng bản này.")
            hien = _ds_phong_tu_xep_phong(giu_nhom=True)
            if not hien.empty:
                a, b = _khoa_ds(dc), _khoa_ds(hien)
                if a != b:
                    lech = sorted({(m, p) for m, p, *_ in (a ^ b)})
                    c1.warning(f"⚠️ Kết quả xếp phòng HIỆN TẠI khác bản đã chốt ở {len(lech)} phòng-môn (VD "
                               + ", ".join(f"{p} – {m}" for m, p in lech[:6]) + ("…" if len(lech) > 6 else "")
                               + "). Ghép điểm vẫn dùng bản đã chốt. Nếu đã IN LẠI danh sách mới thì chốt lại.")
        else:
            c1.markdown("Chưa chốt. **Khi in danh sách phòng** (thi tại lớp, Toán – Văn, môn lựa chọn) hãy bấm "
                        "📌 Chốt để app lưu đúng STT lúc thi — sau này đổi môn / xếp lại phòng không ảnh hưởng ghép điểm.")
        if c2.button("📌 Chốt danh sách này" if not chot else "📌 Chốt lại", key="th_chot", width="stretch",
                     type="primary" if not chot else "secondary", disabled=ds_xp.empty):
            ss.ds_da_in = {"thoi_gian": datetime.now(storage.GIO_VN).strftime("%d/%m/%Y %H:%M"),
                           "ds": _ds_phong_tu_xep_phong(giu_nhom=True)}
            st.rerun()


def module_tong_hop_thi():
    """Bảng tổng quát sau khi xếp xong: mỗi học sinh — SBD, lớp và phòng thi của TỪNG môn (theo lịch), gom từ
    🏫 Thi tại lớp, 🔀 Toán – Văn chung khối, 📚 Môn lựa chọn."""
    ss = st.session_state
    hs = ss.get("tl_hoc_sinh")
    lich = ss.get("lich_kt")
    with the_khung():
        section_header("📋", "Bảng tổng hợp SBD & phòng thi của từng lớp",
                       "<ul><li>Mỗi học sinh 1 dòng: <b>SBD · họ tên · lớp</b>, mỗi môn thi (theo lịch) 1 cột = "
                       "<b>phòng thi</b>; tiêu đề cột ghi <b>ngày · giờ làm bài</b> (VD Ngữ văn (21/12 · 07:30–09:00))."
                       "</li><li><i>Ô <b>//////</b>: môn lựa chọn học sinh không học (không thi). Ô trống: môn chưa "
                       "được xếp. Môn kiểm tra tại lớp theo TKB (Tin học, Công nghệ…) không có phòng riêng.</i>"
                       "</li></ul>")
        if not isinstance(hs, pd.DataFrame) or hs.empty or not isinstance(lich, pd.DataFrame) or lich.empty:
            st.info("Cần danh sách học sinh (ô 📥) và lịch kiểm tra (tab 📅), rồi xếp phòng ở các tab.")
            return
        # môn từng khối theo thứ tự lịch
        mon_theo_khoi: dict = {}
        dong_l = []
        for _, r in lich.iterrows():
            d = lk.ngay_cua(r["Ngày"])
            dong_l.append((d or pd.Timestamp.max.date(), lk.phut(_chuoi_o(r["Bắt đầu"]) or _chuoi_o(r["Có mặt"])) or 0, r))
        for d, _, r in sorted(dong_l, key=lambda x: (x[0], x[1])):
            ks = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                              .replace("THPT (10–12)", "THPT"))
            mon = _chuoi_o(r["Môn"])
            gio_ = f"{_chuoi_o(r['Bắt đầu']) or _chuoi_o(r['Có mặt'])}–{_chuoi_o(r['Kết thúc'])}".strip("–")
            nhan = (f"{mon} ({d:%d/%m} · {gio_})" if d and d != pd.Timestamp.max.date() else f"{mon} ({gio_})")
            for k in ks:
                ds = mon_theo_khoi.setdefault(k, [])
                if mon and all(el._km(m) != el._km(mon) for _, m in ds):
                    ds.append((nhan, mon))
        nguon, trang_thai = [], []
        tl = ss.get("tl_kq")
        if tl and isinstance(tl.get("hoc_sinh"), pd.DataFrame) and not tl["hoc_sinh"].empty:
            h_ = tl["hoc_sinh"]
            kh = ss.get("tl_ke_hoach")
            chung = ({int(r["Khối"]): el.tach_ds_mon(r["Môn thi chung toàn khối"]) for _, r in kh.iterrows()
                      if str(r["Khối"]).strip().isdigit()} if isinstance(kh, pd.DataFrame) else {})
            for k, mons in (ss.get("tl_kq_mon") or {}).items():
                nguon.append({"hoc_sinh": h_[h_["Khối"] == int(k)], "mon": mons})
            if "Phòng chung" in h_.columns:
                for k, mons in chung.items():
                    nguon.append({"hoc_sinh": h_[h_["Khối"] == k], "mon": mons, "cot_phong": "Phòng chung"})
            trang_thai.append(f"✅ Thi tại lớp ({len(tl['phong'])} phòng)")
        else:
            trang_thai.append("⬜ Thi tại lớp: chưa xếp")
        tv = ss.get("tv_kq") or {}
        for g in tv.values():
            if g and isinstance(g.get("kq", {}).get("hoc_sinh"), pd.DataFrame):
                nguon.append({"hoc_sinh": g["kq"]["hoc_sinh"], "mon": g["mon"]})
        trang_thai.append(f"✅ Toán – Văn chung khối ({', '.join('khối ' + str(k) for k in tv)})" if tv
                          else "⬜ Toán – Văn chung khối: chưa xếp")
        lc = ss.get("lcl_kq")
        if lc and not lc["hoc_sinh"].empty:
            nguon.append({"hoc_sinh": lc["hoc_sinh"], "mon": None})
            trang_thai.append(f"✅ Môn lựa chọn (khối {', '.join(map(str, sorted(lc['phong']['Khối'].unique())))})")
        else:
            trang_thai.append("⬜ Môn lựa chọn: chưa xếp")
        st.markdown(" · ".join(trang_thai))
        trung = el.kiem_tra_trung_phong(phong_ban_theo_gio())
        if trung.empty:
            st.success("✅ Không có phòng nào bị 2 môn thi trùng giờ.")
        else:
            st.error(f"⛔ {len(trung)} trường hợp 1 phòng có 2 môn thi TRÙNG GIỜ — đổi tên phòng / xếp lại ở tab tương "
                     "ứng (môn lựa chọn xếp lại sẽ tự tránh các phòng đang bận):")
            st.dataframe(trung, hide_index=True, width="stretch")
        # môn lựa chọn: HS không học môn đó -> ô '//////'
        lc_hs, lc_khoi = {}, {}
        hs_lc = ss.get("exam_students")
        if isinstance(hs_lc, pd.DataFrame) and not hs_lc.empty:
            c_ten = "Họ và tên (không bắt buộc)" if "Họ và tên (không bắt buộc)" in hs_lc.columns else el.COT_TEN
            for _, h in hs_lc.iterrows():
                mons = {el._km(m) for m in tn.tach_mon(h["Môn thi"])}
                k_ = el.khoa_hs(h[c_ten], h["Lớp"])
                lc_hs[k_] = lc_hs.get(k_, set()) | mons
                lc_khoi.setdefault(el.khoi_cua(h["Lớp"]), set()).update(mons)
        bang = el.tong_hop_phong_thi(hs, sbd_chung_ky_thi(), mon_theo_khoi, nguon, lc_hs, lc_khoi)
        if bang.empty:
            st.info("Chưa có học sinh.")
            return
        ds_lop = pcg.thu_tu_lop(bang["Lớp"].astype(str).unique().tolist())
        c1, c2 = st.columns([1, 2])
        chon = c1.selectbox("Xem lớp", ["Tất cả"] + ds_lop, key="th_lop")
        if chon == "Tất cả":
            xem = bang
        else:
            k = el.khoi_cua(chon)
            xem = bang[bang["Lớp"] == chon][["STT", "SBD", "Họ và tên", "Lớp"]
                                             + [n for n, _ in mon_theo_khoi.get(k, []) if n in bang.columns]]
        cot_mon = [c for c in xem.columns if c not in ("STT", "SBD", "Họ và tên", "Lớp", "Khối")]
        o_co = int(((xem[cot_mon] != "") & (xem[cot_mon] != el.KHONG_THI)).sum().sum()) if cot_mon else 0
        c2.caption(f"{len(xem)} học sinh · {len(cot_mon)} môn · {o_co} lượt thi đã có phòng")
        st.dataframe(xem.fillna(""), hide_index=True, width="stretch", height=520)
        _td = _tieu_de_mau()
        st.download_button("📊 Tải Excel tổng hợp (toàn trường + mỗi lớp 1 sheet, in A4 ngang)",
                           _luoi(el.xuat_tong_hop, bang.fillna(""), mon_theo_khoi, _td[0], _td[1]),
                           "tong_hop_sbd_phong_thi.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary",
                           width="stretch", key="th_xls", on_click="ignore")
        ds_xp = _ds_phong_tu_xep_phong()
        dshs_xp = _gd_dshs_app()
        st.download_button(f"① Tải DS phòng thi CHUẨN có STT ({len(ds_xp)} lượt thi) — dùng cho 🔐 Ghép điểm mã phách",
                           _luoi(gd.xuat_ds_phong_chuan, ds_xp, dshs_xp), "1_DS_phong_thi.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                           key="th_ds_chuan", on_click="ignore", disabled=ds_xp.empty,
                           help="Mỗi dòng 1 học sinh thi 1 môn: Môn · Khối · Phòng · STT · SBD · Mã HS · Họ và tên · Lớp. STT "
                                "lấy từ kết quả xếp phòng = đúng danh sách in (2 môn thi chung phòng: STT theo phòng). "
                                "Xếp lại phòng sau khi in thì STT sẽ khác bản đã in.")
        _khung_chot_ds_in(ds_xp)
    # ---------------- báo cáo tổng quát + lịch thi chính + bảng phòng bao quát ----------------
    bc = bao_cao_ky_thi(bang.fillna(""), mon_theo_khoi)
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    with the_khung():
        section_header("📊", "Báo cáo tổng quát kỳ thi",
                       "<ul><li>Số học sinh, lượt thi theo khối và theo môn; thi môn lựa chọn; môn lựa chọn "
                       "<b>không phải môn thi tốt nghiệp</b> (khối 12).</li></ul>")
        tg = bc["tong"]
        if not tg.empty:
            dong_t = tg[tg["Khối"] == "Tổng"]
            n_lc = int(bc["lc"]["Số HS"].sum()) if not bc["lc"].empty else 0
            n_ktn = (int(bc["lc_khong_tn"].iloc[-1]["Số HS khối 12"]) if not bc["lc_khong_tn"].empty else 0)
            hien_o_so_lieu([
                ("sky", "🧑‍🎓", int(dong_t["Số học sinh"].iloc[0]) if not dong_t.empty else 0, "Học sinh dự thi",
                 f"{int(dong_t['Số lớp'].iloc[0]) if not dong_t.empty else 0} lớp"),
                ("mint", "📝", int(dong_t["Lượt thi đã có phòng"].iloc[0]) if not dong_t.empty else 0,
                 "Lượt thi đã có phòng", ""),
                ("coral", "📚", n_lc, "Lượt thi môn lựa chọn", "theo DSHS nhóm môn"),
                ("yellow", "🎓", n_ktn, "HS 12 có môn LC không thi TN", ""),
            ])
        b1, b2 = st.columns([2, 3])
        with b1:
            st.markdown("**Theo khối**")
            st.dataframe(tg, hide_index=True, width="stretch")
            if not bc["lc_khong_tn"].empty:
                st.markdown("**Khối 12 — môn lựa chọn KHÔNG phải môn thi TN**")
                st.dataframe(bc["lc_khong_tn"], hide_index=True, width="stretch")
        with b2:
            st.markdown("**Theo môn (số học sinh thi)**")
            st.dataframe(bc["mon"], hide_index=True, width="stretch", height=300)
            if not bc["lc"].empty:
                st.markdown("**Thi môn lựa chọn**")
                st.dataframe(bc["lc"].pivot_table(index="Môn lựa chọn", columns="Khối", values="Số HS",
                                                  aggfunc="sum", fill_value=0).reset_index(),
                             hide_index=True, width="stretch")
    with the_khung():
        section_header("🗓️", "Lịch thi chính — giờ nào, phòng nào",
                       "<ul><li>Mỗi buổi thi: ngày · giờ có mặt · giờ làm bài · môn · khối · hình thức · số phòng · "
                       "số học sinh · danh sách phòng.</li></ul>")
        if bc["lich"].empty:
            st.info("Chưa có phòng nào được xếp.")
        else:
            st.dataframe(bc["lich"], hide_index=True, width="stretch", height=420)
    with the_khung():
        section_header("🏫", "Bảng phòng thi bao quát (phòng × buổi thi)",
                       "<ul><li>Mỗi dòng 1 phòng, mỗi cột 1 buổi thi; ô ghi <b>môn · khối (sĩ số)</b>. Ô trống: phòng "
                       "trống buổi đó.</li></ul>")
        if not bc["phong"].empty:
            st.dataframe(bc["phong"], hide_index=True, width="stretch", height=460)
        st.download_button(
            "📑 Tải báo cáo tổng hợp kỳ thi (Excel: tổng quát · lịch thi chính · phòng × buổi · chi tiết phòng)",
            _luoi(el.xuat_bao_cao, [
                ("Bao_cao_tong_quat", "BÁO CÁO TỔNG QUÁT KỲ THI",
                 [("1. Theo khối", bc["tong"]), ("2. Theo môn", bc["mon"]), ("3. Thi môn lựa chọn", bc["lc"]),
                  ("4. Khối 12 — môn lựa chọn không phải môn thi tốt nghiệp", bc["lc_khong_tn"])]),
                ("Lich_thi_chinh", "LỊCH THI CHÍNH — GIỜ & PHÒNG THI", bc["lich"]),
                ("Phong_x_buoi", "BẢNG PHÒNG THI BAO QUÁT (PHÒNG × BUỔI)", bc["phong"]),
                ("Chi_tiet_phong", "CHI TIẾT TỪNG PHÒNG THI", bc["chi_tiet"])], _td[0], _td[1]),
            "bao_cao_tong_hop_ky_thi.xlsx", xlsx, type="primary", width="stretch", key="th_bc_xls",
            on_click="ignore")


def module_lc_theo_lich():
    """Môn lựa chọn thi THEO TỪNG KHỐI theo lịch kiểm tra: số phòng lịch chia cho các khối theo số học sinh, các buổi
    cùng giờ không trùng phòng, SBD chung cả kỳ thi; mỗi khối danh sách / mẫu in / sơ đồ riêng."""
    ss = st.session_state
    lich = ss.get("lich_kt")
    hs_lc = ss.get("exam_students")
    buoi = []
    if isinstance(lich, pd.DataFrame) and not lich.empty:
        for _, r in lich.iterrows():
            if hinh_thuc_buoi_thi(r) != "Môn lựa chọn":
                continue
            m = re.search(r"\d{1,2}/\d{1,2}/\d{4}", str(r["Ngày"]))
            so = pd.to_numeric(r["Số phòng"], errors="coerce")
            buoi.append({"mon": str(r["Môn"]).strip(), "ngay": m.group(0) if m else str(r["Ngày"]),
                         "ca": f"{r['Buổi']} {r['Có mặt']}".strip(), "gio": f"{r['Có mặt']}–{r['Kết thúc']}",
                         "khoi": lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace(
                             "THCS (6–9)", "THCS").replace("THPT (10–12)", "THPT")),
                         "so_phong": int(so) if pd.notna(so) else 0,
                         "bd": lk.phut(_chuoi_o(r["Có mặt"]) or _chuoi_o(r["Bắt đầu"])),
                         "kt": lk.phut(_chuoi_o(r["Kết thúc"]))})
    # khối 12: môn thi TOÀN KHỐI (VD Tiếng Anh, Vật lí, Lịch sử) xếp phòng chia theo nhóm thi TN
    buoi_12 = []
    if isinstance(lich, pd.DataFrame) and not lich.empty:
        kh_ = ss.get("tl_ke_hoach")
        chung_12 = set()
        if isinstance(kh_, pd.DataFrame) and "Môn thi chung toàn khối" in kh_.columns:
            for _, r in kh_.iterrows():
                if str(r["Khối"]).strip() == "12":
                    chung_12 = {el._km(m) for m in el.tach_ds_mon(r["Môn thi chung toàn khối"])}
        chung_12 = chung_12 or {el._km("Toán"), el._km("Ngữ văn")}
        for _, r in lich.iterrows():
            ks_ = lk.tach_khoi(str(r["Khối thi"]).replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                               .replace("THPT (10–12)", "THPT"))
            if 12 not in ks_ or hinh_thuc_buoi_thi(r) == "Môn lựa chọn" or el._km(r["Môn"]) in chung_12:
                continue
            m = re.search(r"\d{1,2}/\d{1,2}/\d{4}", str(r["Ngày"]))
            buoi_12.append({"mon": str(r["Môn"]).strip(), "ngay": m.group(0) if m else str(r["Ngày"]),
                            "ca": f"{r['Buổi']} {r['Có mặt']}".strip(), "gio": f"{r['Có mặt']}–{r['Kết thúc']}",
                            "khoi": [12], "so_phong": 0,
                            "bd": lk.phut(_chuoi_o(r["Có mặt"]) or _chuoi_o(r["Bắt đầu"])),
                            "kt": lk.phut(_chuoi_o(r["Kết thúc"]))})
    with the_khung():
        section_header("📅", "Xếp môn lựa chọn theo lịch — 3 module riêng khối 10 · 11 · 12",
                       "<ul><li>Mỗi khối 1 thẻ riêng: xếp, xem, in riêng; phòng khối khác đã dùng cùng giờ được bỏ qua."
                       "</li><li>Ưu tiên <b>phòng của các lớp học môn đó</b> (VD Lý: 12C1, 12C2, 12C3 → P.301, P.302…)."
                       "</li><li>Khối 12: môn lựa chọn <b>trùng môn thi TN</b> → chung nhóm phòng; <b>khác</b> → phòng "
                       "riêng.</li>"
                       "<li><i>Cần: lịch kiểm tra (tab 📅) và DSHS nhóm môn (ô 📥)."
                       "</i></li></ul>")
        if not buoi or not isinstance(hs_lc, pd.DataFrame) or hs_lc.empty:
            st.info("Chưa có lịch kiểm tra có môn lựa chọn hoặc chưa có danh sách học sinh môn lựa chọn.")
            return
        with st.expander("✏️ Đổi tên phòng tạm (tuỳ chọn)"):
            ds_ten = st.text_area("Đổi tên phòng tạm (tuỳ chọn) — mỗi dòng 'Phòng 01 = P.201' hoặc tên theo thứ tự",
                                  key="lcl_ten", height=80, placeholder="P.201\nP.202\n…")
        dong_ten = [x.strip() for x in re.split(r"[\n;]", ds_ten or "") if x.strip()]
        ten_map = {}
        for i, x in enumerate(dong_ten):
            if "=" in x:
                k_, v_ = [y.strip() for y in x.split("=", 1)]
                ten_map[k_] = v_
            else:
                ten_map[f"Phòng {i + 1:02d}"] = x
        # phòng ưu tiên (thêm) từng khối — lưu chung bảng lcl_phong_uu
        ds_khoi_lc = sorted({k for b in buoi for k in b["khoi"]
                             if (hs_lc["Lớp"].map(el.khoi_cua) == k).any()})
        uu_cu = ss.get("lcl_phong_uu")
        uu_dict = ({str(r["Khối"]): _chuoi_o(r["Phòng ưu tiên"]) for _, r in uu_cu.iterrows()}
                   if isinstance(uu_cu, pd.DataFrame) and "Khối" in uu_cu.columns else {})
        pl = ss.get("tl_phong_lop")
        phong_lop = el.phong_cua_lop(ss.get("ds_phong_truong"))   # 'Lớp đang học' trong danh sách phòng trường
        if isinstance(pl, pd.DataFrame) and {"Lớp", "Phòng thi"} <= set(pl.columns):
            phong_lop.update({str(r["Lớp"]).strip(): _chuoi_o(r["Phòng thi"]) for _, r in pl.iterrows()
                              if _chuoi_o(r["Phòng thi"])})
        hs_tn = ss.get("tn_hoc_sinh")
        tn_map = {}
        if isinstance(hs_tn, pd.DataFrame) and not hs_tn.empty and tn.COT_MON in hs_tn.columns:
            tn_map = {el.khoa_hs(r[tn.COT_TEN], r[tn.COT_LOP]): {tn.khoa(tn.chuan_mon(m)).replace("_", "")
                                                                  for m in tn.tach_mon(r[tn.COT_MON])}
                      for _, r in hs_tn.iterrows()}
        if not isinstance(ss.get("lcl_kq_khoi"), dict):
            ss.lcl_kq_khoi = {}
        _td = _tieu_de_mau()
        xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        for t_, k in zip(st.tabs([f"🎓 Khối {k}" if k == 12 else f"📚 Khối {k}" for k in ds_khoi_lc]), ds_khoi_lc):
            with t_:
                buoi_k = [b for b in buoi if k in b["khoi"]]
                ton_k = "xanh" if k % 2 == 0 else "dong"   # khối cạnh nhau khác tông
                st.caption("Buổi thi môn lựa chọn của khối: " + " · ".join(f"{b['mon']} ({b['ngay']}, {b['gio']})"
                                                                            for b in buoi_k))
                with nhom("🏫 Phòng thi", "sức chứa · ưu tiên phòng của lớp học môn đó · phòng thêm", ton=ton_k, muc=1):
                    c1, c2 = st.columns([1, 2])
                    cap = c1.number_input("Sức chứa tối đa / phòng", 10, 60, int(ss.get("lcl_cap", 24) or 24),
                                          key=f"lcl_cap_{k}")
                    theo_lop = c2.toggle("🏫 Ưu tiên phòng của các lớp HỌC môn đó", value=True, key=f"lcl_theo_lop_{k}",
                                         help="VD môn Lý có 12C1, 12C2, 12C3 học → học sinh thi Lý ngồi ở phòng của 3 lớp "
                                              "này (phòng của lớp lấy từ cột 'Lớp đang học' trong 🏫 Danh sách phòng của "
                                              "trường, hoặc bảng 'Phòng thi của từng lớp'; chưa có thì ghi 'Lớp 12C1'). "
                                              "Lớp có nhiều em thi môn đó được dùng trước.")
                    _chon = chon_phong("Phòng ưu tiên thêm của khối (dùng khi hết phòng lớp) — tick chọn theo thứ tự",
                                       f"lcl_uu_chon_{k}", [x.strip() for x in re.split(r"[,;\n]", uu_dict.get(str(k), ""))
                                                            if x.strip()])
                    uu_txt = (", ".join(_chon) if _chon is not None else st.text_input(
                        "Phòng ưu tiên thêm của khối (dùng khi hết phòng lớp), cách nhau dấu phẩy",
                        uu_dict.get(str(k), ""), key=f"lcl_uu_{k}", placeholder="VD: P.101, P.102"))
                with nhom("⚙️ Cách xếp", "gom phòng · gộp môn cùng giờ · cách chia" + (" · nhóm thi TN khối 12" if k == 12 else ""), ton=ton_k, muc=2):
                    tach_tn = False
                    if k == 12:
                        tach_tn = st.toggle("🎓 Môn lựa chọn trùng môn thi TN → chung phòng riêng; khác → phòng riêng khác",
                                            value=True, key="lcl_tach_tn", disabled=not tn_map,
                                            help="Mỗi môn: học sinh có thi tốt nghiệp môn đó ngồi chung các phòng của "
                                                 "nhóm 'Thi TN môn này'; học sinh chỉ học môn đó (không thi TN) xếp "
                                                 "phòng riêng. Cần cột Môn thi TN trong DSHS nhóm môn.")
                        if not tn_map:
                            st.caption("⚠️ Chưa có môn thi TN của học sinh khối 12 (cột *Môn thi TN* trong DSHS nhóm môn).")
                        mon_12 = list(dict.fromkeys(b["mon"] for b in buoi_12))
                        if mon_12:
                            tn_tat_ca = {m for s_ in tn_map.values() for m in s_}
                            if "lcl_toan_khoi_12" not in ss:
                                ss["lcl_toan_khoi_12"] = [m for m in mon_12 if el._km(m) in tn_tat_ca]
                            _loc_chon("lcl_toan_khoi_12", mon_12)
                            st.multiselect("📌 Môn thi TOÀN KHỐI 12 xếp phòng chia theo nhóm thi TN (cả khối cùng thi; "
                                           "em thi TN môn đó ngồi chung, em không thi TN môn đó ngồi phòng khác)",
                                           mon_12, key="lcl_toan_khoi_12",
                                           help="Mặc định: các môn trong lịch của khối 12 có trong môn thi TN (VD Tiếng "
                                                "Anh, Vật lí, Lịch sử). Các môn này không còn tính thi tại lớp.")
                    gom = st.toggle("🧲 Gom ít phòng nhất (đủ sức chứa thì gom 1 phòng)", value=True, key=f"lcl_gom_{k}",
                                    help="VD sức chứa 40, nhóm 37 em → 1 phòng (không chia 18 + 19 theo số phòng ghi "
                                         "trong lịch). Tắt: chia theo số phòng của lịch.")
                    gop2 = st.toggle("🔗 Cho phép gộp 2 môn thi CÙNG GIỜ vào 1 phòng (khi bớt được phòng)", value=False,
                                     key=f"lcl_gop_{k}",
                                     help="VD Địa lí 30 em + Sinh học 9 em thi cùng giờ: thay vì 3 phòng, gộp thành phòng "
                                          "'Địa lí + Sinh học'. Mỗi phòng tối đa 2 môn; chỉ gộp khi tiết kiệm được phòng. "
                                          "Khối 12 có tách nhóm TN thì chỉ gộp các môn cùng nhóm.")
                    cach_lc = khung_cach_chia(f"lcl_{k}", vien=False)
                if uu_txt != uu_dict.get(str(k), ""):
                    uu_dict[str(k)] = uu_txt
                    ss.lcl_phong_uu = pd.DataFrame([{"Khối": kk, "Phòng ưu tiên": v} for kk, v in uu_dict.items()])
                if st.button(f"📅 Xếp môn lựa chọn khối {k}", type="primary", width="stretch", key=f"lcl_xep_{k}"):
                    da_dung = {}   # phòng các khối khác đã dùng cùng giờ -> không trùng
                    for kk, kq_ in ss.lcl_kq_khoi.items():
                        if kk != k and kq_ is not None:
                            for _, p in kq_["phong"].iterrows():
                                da_dung.setdefault((p["Ngày"], p["Ca"]), set()).add(p.get("Phòng gốc", p["Phòng"]))
                    hs_x, buoi_x = hs_lc, buoi
                    mon_tk = [m for m in (ss.get("lcl_toan_khoi_12") or []) if k == 12]
                    hs_all_ = ss.get("tl_hoc_sinh")
                    if mon_tk and isinstance(hs_all_, pd.DataFrame) and not hs_all_.empty:
                        buoi_x = buoi + [b for b in buoi_12 if b["mon"] in mon_tk]
                        c_ten_ = "Họ và tên (không bắt buộc)" if "Họ và tên (không bắt buộc)" in hs_lc.columns \
                            else el.COT_TEN
                        co_ = {}   # khoá HS -> các dòng (2 em trùng họ tên cùng lớp: ghép theo thứ tự)
                        for i, r in hs_lc.iterrows():
                            co_.setdefault(el.khoa_hs(r[c_ten_], r["Lớp"]), []).append(i)
                        hs_x = hs_lc.copy()
                        moi_ = []
                        for _, r in hs_all_[hs_all_[el.COT_LOP].map(el.khoi_cua) == 12].iterrows():
                            kk_ = el.khoa_hs(r[el.COT_TEN], r[el.COT_LOP])
                            if co_.get(kk_):
                                i_ = co_[kk_].pop(0)
                                hs_x.at[i_, "Môn thi"] = ", ".join(dict.fromkeys(
                                    tn.tach_mon(hs_x.at[i_, "Môn thi"]) + mon_tk))
                            else:
                                moi_.append({"SBD": r.get(el.COT_MA, ""), c_ten_: r[el.COT_TEN],
                                             "Lớp": r[el.COT_LOP], "Môn thi": ", ".join(mon_tk)})
                        if moi_:
                            hs_x = pd.concat([hs_x, pd.DataFrame(moi_)], ignore_index=True)
                    ss.lcl_kq_khoi[k] = _xep_voi_cach_chia(
                        cach_lc, el.xep_lc_theo_lich, hs_x, sbd_chung_ky_thi(), buoi_x, int(cap),
                        phong_uu_tien={k: list(dict.fromkeys(   # phòng đã chọn trước, hết thì phòng trống của trường
                            [x.strip() for x in re.split(r"[,;\n]", uu_txt) if x.strip()] + ds_phong_truong()))},
                        khoi_chi=[k], phong_lop=phong_lop if theo_lop else None,
                        tn_map=tn_map if tach_tn else None, da_dung_ngoai=da_dung,
                        ban_ngoai=[x[:4] for x in phong_ban_theo_gio(bo_lc_khoi=k)], gop_2_mon=gop2,
                        tron_lop=bool(ss.get("exam_tron_lop", True)), gom_toi_thieu=gom)
                    ds_kq = [v for v in ss.lcl_kq_khoi.values() if v is not None]
                    ss.lcl_kq = el.doi_ten_phong_lc({"phong": pd.concat([v["phong"] for v in ds_kq], ignore_index=True),
                                                     "hoc_sinh": pd.concat([v["hoc_sinh"] for v in ds_kq],
                                                                           ignore_index=True)}, ten_map)
                kq = ss.get("lcl_kq")
                if not kq or kq["phong"].empty or not (kq["phong"]["Khối"] == k).any():
                    st.info(f"Bấm **Xếp môn lựa chọn khối {k}**.")
                    continue
                # phòng ưu tiên không dùng được vì đang bận cùng giờ -> báo lý do
                uu_k = [x.strip() for x in re.split(r"[,;\n]", uu_txt) if x.strip()]
                if theo_lop:
                    uu_k = list(dict.fromkeys([phong_lop.get(l) or f"Lớp {l}" for l in pcg.thu_tu_lop(
                        hs_lc[hs_lc["Lớp"].map(el.khoi_cua) == k]["Lớp"].astype(str).unique().tolist())] + uu_k))
                ban_k = phong_ban_theo_gio(bo_lc_khoi=k)
                ly_do = []
                for _, p_ in kq["phong"][kq["phong"]["Khối"] == k].drop_duplicates(["Ngày", "Ca"]).iterrows():
                    b_ = next((b for b in buoi_k if b["ngay"] == p_["Ngày"] and b["ca"] == p_["Ca"]), None)
                    if not b_ or b_.get("bd") is None:
                        continue
                    da_dung_k = set(kq["phong"][(kq["phong"]["Khối"] == k) & (kq["phong"]["Ngày"] == p_["Ngày"])
                                                & (kq["phong"]["Ca"] == p_["Ca"])]["Phòng"].astype(str))
                    for ph_ in uu_k:
                        if ph_ in da_dung_k:
                            continue
                        bi = [x for x in ban_k if x[0] == b_["ngay"] and str(x[3]).strip() == ph_
                              and x[1] < b_["kt"] and b_["bd"] < x[2]]
                        if bi:
                            ly_do.append({"Ngày": p_["Ngày"], "Ca": p_["Ca"], "Phòng ưu tiên": ph_,
                                          "Đang bận bởi": "; ".join(dict.fromkeys(f"{x[4]} ({x[5]})" for x in bi))})
                if ly_do:
                    with st.expander(f"ℹ️ {len(ly_do)} lượt phòng ưu tiên không dùng được vì đã có môn khác CÙNG GIỜ "
                                     "(1 phòng 1 môn) — xem lý do", expanded=any(
                                         str(p).startswith("Phòng ") for p in kq["phong"][kq["phong"]["Khối"] == k]["Phòng"])):
                        st.dataframe(pd.DataFrame(ly_do), hide_index=True, width="stretch")
                        st.caption("Muốn khối này dùng các phòng đó: xếp khối này TRƯỚC, hoặc đổi phòng ưu tiên của khối "
                                   "kia; hoặc bật 🔗 gộp 2 môn cùng giờ nếu là cùng khối.")
                with nhom(f"✅ Kết quả khối {k}", "thống kê theo môn · tải file in · xem từng phòng", ton=ton_k, muc=3):
                    ph_k = kq["phong"][kq["phong"]["Khối"] == k]
                    hs_k = kq["hoc_sinh"][kq["hoc_sinh"]["Khối"] == k]
                    nhom_cot = ["Môn", "Nhóm", "Ngày", "Ca"] if "Nhóm" in ph_k.columns else ["Môn", "Ngày", "Ca"]
                    tk = ph_k.groupby(nhom_cot, sort=False).agg(
                        **{"Số HS": ("Sĩ số", "sum"), "Số phòng": ("Phòng", "size"),
                           "Phòng": ("Phòng", lambda s: ", ".join(map(str, s)))}).reset_index()
                    st.dataframe(tk, hide_index=True, width="stretch")
                    d1, d2, d3 = st.columns(3)
                    d1.download_button(f"🧾 Mẫu in phòng thi khối {k}", _luoi(tn.xuat_mau_phong, _hoan(el.trang_in_lc, kq, k), *_td),
                                       f"mon_lua_chon_khoi_{k}_mau_in.xlsx", xlsx, type="primary", width="stretch",
                                       key=f"lcl_mau_{k}", on_click="ignore")
                    d2.download_button(f"🪑 Sơ đồ chỗ ngồi khối {k}", _luoi(tn.xuat_so_do, _so_do_xao(_hoan(el.trang_in_lc, kq, k)), **_sd_cfg(), ten_truong=_td[0], ten_ky_thi=_td[1], don_vi=_td[2]), f"mon_lua_chon_khoi_{k}_so_do.xlsx", xlsx, width="stretch", key=f"lcl_sd_{k}", on_click="ignore")
                    d3.download_button(f"📊 Danh sách khối {k} (Excel)",
                                       _luoi(excel_nhieu_sheet, {"Phong": ph_k, "Hoc_sinh": hs_k.sort_values(
                                           ["Môn", "Phòng", "SBD"])}), f"mon_lua_chon_khoi_{k}.xlsx", xlsx,
                                       width="stretch", key=f"lcl_xls_{k}", on_click="ignore")
                    lua = [f"{r['Môn']} · {r['Phòng']}" for _, r in ph_k.iterrows()]
                    chon = st.selectbox("Xem phòng", lua, key=f"lcl_xem_{k}")
                    mon_c, ph_c = chon.split(" · ", 1)
                    st.dataframe(hs_k[(hs_k["Môn"].isin([x.strip() for x in mon_c.split(" + ")])) & (hs_k["Phòng"] == ph_c)][
                        [c for c in ["STT", "SBD", "Họ và tên", "Lớp", "Môn", "Nhóm"] if c in hs_k.columns]],
                        hide_index=True, width="stretch", height=380)
        if st.button("✏️ Áp dụng tên phòng (đổi tên tạm ở trên)", key="lcl_ten_ap", disabled=not ss.get("lcl_kq")):
            ss.lcl_kq = el.doi_ten_phong_lc(ss.lcl_kq, ten_map)
            st.rerun()


def module_thi_tai_lop():
    """Thi TẠI LỚP theo khối: mỗi lớp thi tại phòng của lớp (lớp đông thì tách phòng), SBD theo khối."""
    ss = st.session_state
    if not isinstance(ss.get("tl_hoc_sinh"), pd.DataFrame):
        ss.tl_hoc_sinh = pd.DataFrame(columns=el.COT_CHUAN)
    if not isinstance(ss.get("tl_phong_lop"), pd.DataFrame):
        ss.tl_phong_lop = pd.DataFrame(columns=el.COT_PHONG_LOP)
    hs = ss.tl_hoc_sinh
    c_trai, c_phai = st.columns([1, 1])
    with c_trai:
        with the_khung():
            o_ = dau_muc("1", "Học sinh dự thi",
                         "<ul><li>File <b>Excel / CSV</b> có cột <b>Lớp</b>, <b>Họ và tên</b> (Mã HS nếu có) — "
                         "<i>không cần môn thi</i>.</li><li>Hoặc lấy lại danh sách đã có ở 2 tab bên cạnh.</li></ul>",
                         so_nut=2, khoa="tl_hs", hep=True)
            if o_[0].button("📋 Lấy từ DS môn lựa chọn", width="stretch", key="tl_lay_hk",
                            help="Danh sách học sinh ở tab Môn lựa chọn (không thi TN)."):
                src = ss.get("exam_students")
                if isinstance(src, pd.DataFrame) and not src.empty:
                    ss.tl_hoc_sinh = pd.DataFrame({el.COT_MA: src.get(er.COT_SBD, ""), el.COT_TEN: src.get(er.COT_HO_TEN, ""),
                                                   el.COT_LOP: src.get(er.COT_LOP, "")}).fillna("")
                    st.rerun()
                st.warning("Tab Môn lựa chọn chưa có danh sách học sinh.")
            if o_[1].button("🎓 Lấy từ DS thi TN", width="stretch", key="tl_lay_tn"):
                src = ss.get("tn_hoc_sinh")
                if isinstance(src, pd.DataFrame) and not src.empty:
                    ss.tl_hoc_sinh = src[[tn.COT_MA, tn.COT_TEN, tn.COT_LOP]].rename(
                        columns={tn.COT_MA: el.COT_MA, tn.COT_TEN: el.COT_TEN, tn.COT_LOP: el.COT_LOP}).fillna("")
                    st.rerun()
                st.warning("Tab thi tốt nghiệp chưa có danh sách học sinh.")
            up = st.file_uploader("Tải danh sách học sinh", type=["xlsx", "xls", "csv"], key="tl_up",
                                  label_visibility="collapsed")
            if up is not None and ss.get("_tl_up_da") != f"{up.name}:{up.size}":
                try:
                    df_, gc_ = _doc_file_bang(up, el.doc_danh_sach)
                    ss.tl_hoc_sinh, ss["_tl_up_da"] = df_, f"{up.name}:{up.size}"
                    st.toast(gc_[0], icon="✅")
                    st.rerun()
                except ValueError as e_:
                    st.error(str(e_))
            hs = ss.tl_hoc_sinh
            if not hs.empty:
                tk = hs.assign(Khối=hs[el.COT_LOP].map(el.khoi_cua)).dropna(subset=["Khối"])
                tk = tk.groupby("Khối").agg(**{"Số lớp": (el.COT_LOP, "nunique"), "Số HS": (el.COT_LOP, "size")}).reset_index()
                tk["Khối"] = tk["Khối"].astype(int)
                st.dataframe(tk, hide_index=True, width="stretch", height=min(35 * len(tk) + 40, 300))
        with nhom("🔢 Số báo danh", "dùng chung cả kỳ kiểm tra (môn lựa chọn, Toán – Văn, tổng hợp)", ton="xanh", muc=2):
            k2, k3 = st.columns([1, 2])
            so_bd = k2.number_input("SBD bắt đầu từ", 1, 99999, 1, key="tl_so_bd")
            tien_to = k3.text_input("Tiền tố SBD", key="tl_tien_to", placeholder="VD HK1-")
            sbd_theo = st.radio("Đánh SBD", ["Liên tục toàn trường", "Mỗi khối đánh lại (tiền tố + khối + số)"],
                                horizontal=True, key="tl_sbd_theo")
            thu_tu = st.radio("Thứ tự SBD", ["Theo lớp, trong lớp theo ABC", "Theo vần ABC cả khối"],
                              horizontal=True, key="tl_thu_tu")
    with c_phai:
        with the_khung():
            section_header("2", "Thiết lập", "<i>Mỗi lớp thi tại phòng của lớp; lớp đông hơn sức chứa thì tách phòng.</i>")
            ds_khoi = sorted({int(k) for k in hs[el.COT_LOP].map(el.khoi_cua).dropna()}) if not hs.empty else []
            with nhom("🏫 Khối & phòng thi", "khối thi · sức chứa · cách chia · tên phòng", ton="xanh", muc=1):
                _loc_chon("tl_khoi", ds_khoi)
                khoi_chon = st.multiselect("Khối thi", ds_khoi, default=[k for k in ds_khoi if k != 12], key="tl_khoi",
                                           help="Khối 12 thường xếp ở tab 🎓 (Toán – Văn chung khối, môn TN, môn lựa chọn).")
                k1, k5 = st.columns(2)
                suc_chua = k1.number_input("Sức chứa phòng tại lớp (0 = không tách)", 0, 60, 0, key="tl_suc_chua")
                suc_chua_chung = k5.number_input("Sức chứa phòng thi chung khối", 10, 60, 24, key="tl_suc_chua_chung")
                cach_tl = khung_cach_chia("tl", vien=False)
                with st.expander("🚪 Tên phòng thi của từng lớp (tuỳ chọn)"):
                    st.markdown("- *Để trống = phòng mang tên lớp (VD Lớp 10A1).*")
                    if st.button("Điền danh sách lớp", key="tl_dien_lop") and not hs.empty:
                        cu = {**el.phong_cua_lop(ss.get("ds_phong_truong")),
                              **{str(r["Lớp"]): r["Phòng thi"] for _, r in ss.tl_phong_lop.iterrows() if _chuoi_o(r["Phòng thi"])}}
                        ss.tl_phong_lop = pd.DataFrame([{"Lớp": l, "Phòng thi": _chuoi_o(cu.get(l, ""))}
                                                        for l in pcg.thu_tu_lop(list(hs[el.COT_LOP].unique()))])
                        st.rerun()
                    _ds_p = ds_phong_truong()
                    moi_pl = bang_nhap(ss.tl_phong_lop.fillna("").astype(str), num_rows="dynamic", width="stretch",
                                       key="editor_tl_phong", column_config={"Phòng thi": st.column_config.SelectboxColumn(
                                           options=list(dict.fromkeys(_ds_p + [x for x in ss.tl_phong_lop["Phòng thi"]
                                                                               .fillna("").astype(str) if x])),
                                           help="Chọn từ danh sách phòng của trường")} if _ds_p else None)
                    if moi_pl is not ss.tl_phong_lop:
                        ss.tl_phong_lop = moi_pl
            with nhom("📋 Kế hoạch thi theo khối", "môn cách nhau dấu phẩy; khối có môn thi chung thì SBD đánh theo "
                      "vần ABC cả khối để phòng chung liền số", ton="xanh", muc=1):
                # kế hoạch thi theo khối: môn tại lớp / môn chung toàn khối
                if not isinstance(ss.get("tl_ke_hoach"), pd.DataFrame) or ss.tl_ke_hoach.empty:
                    ss.tl_ke_hoach = el.ke_hoach_mac_dinh(ds_khoi or [6, 7, 8, 9, 10, 11, 12])
                b1_, b2_ = st.columns(2)
                if b1_.button("↩️ Điền theo quy định của trường", key="tl_kh_md", width="stretch"):
                    ss.tl_ke_hoach = el.ke_hoach_mac_dinh(ds_khoi or [6, 7, 8, 9, 10, 11, 12])
                    st.rerun()
                _lich = ss.get("lich_kt")
                if b2_.button("📅 Lấy môn theo lịch kiểm tra", key="tl_kh_lich", width="stretch", type="primary",
                              disabled=not (isinstance(_lich, pd.DataFrame) and not _lich.empty),
                              help="Môn từng khối lấy đúng tên trong file lịch (tab 📅); môn lựa chọn ghi chú sang tab 📚."):
                    ss.tl_ke_hoach = ke_hoach_tu_lich(_lich)
                    ss.pop("editor_tl_ke_hoach", None)
                    st.rerun()
                kh_hien = ss.tl_ke_hoach.copy()
                kh_hien["Khối"] = kh_hien["Khối"].map(lambda v: str(int(v)) if str(v).strip().isdigit() else _chuoi_o(v))
                for c_ in el.COT_KE_HOACH[1:]:
                    kh_hien[c_] = kh_hien[c_].map(_chuoi_o)
                moi_kh = bang_nhap(kh_hien, num_rows="dynamic", width="stretch", key="editor_tl_ke_hoach",
                                   column_config={"Khối": st.column_config.TextColumn(width=60)})
                if moi_kh is not kh_hien:
                    ss.tl_ke_hoach = moi_kh
            ke_hoach = {int(r["Khối"]): r for _, r in ss.tl_ke_hoach.iterrows() if str(r["Khối"]).strip().isdigit()}
    if st.button("🏫 Xếp phòng thi tại lớp", type="primary", width="stretch", key="tl_xep",
                 disabled=hs.empty or not khoi_chon):
        ss.tl_kq = _xep_voi_cach_chia(
            cach_tl, el.xep_tai_lop, hs, khoi_chon, int(suc_chua), "khoi" if sbd_theo.startswith("Mỗi") else "truong",
            "lop" if thu_tu.startswith("Theo lớp") else "abc", tien_to, int(so_bd),
            {**el.phong_cua_lop(ss.get("ds_phong_truong")),
             **{str(r["Lớp"]): str(r["Phòng thi"]) for _, r in ss.tl_phong_lop.iterrows()
                if _chuoi_o(r["Phòng thi"])}},
            mon_chung={k: el.tach_ds_mon(r["Môn thi chung toàn khối"]) for k, r in ke_hoach.items()
                       if k in khoi_chon},
            suc_chua_chung=int(suc_chua_chung), sbd_cho=sbd_chung_ky_thi())
        ss.tl_kq_mon = {k: el.tach_ds_mon(r["Môn thi tại lớp"]) for k, r in ke_hoach.items()}
        st.rerun()   # để tab Lịch kiểm tra (vẽ trước) đối chiếu ngay với phòng vừa xếp
    kq = ss.get("tl_kq")
    if not kq or kq["phong"].empty:
        return
    ph = kq["phong"]
    with nhom(f"✅ Kết quả — {len(ph)} phòng · {int(ph['Sĩ số'].sum())} học sinh",
              "tải file in ở hàng nút · xem từng khối / từng phòng bên dưới", ton="xanh", muc=3):
        _td = _tieu_de_mau()
        mon_in = ss.get("tl_kq_mon") or {}
        if isinstance(mon_in, list):
            mon_in = {int(k): mon_in for k in ph["Khối"].unique()}
        ph_chung = kq.get("phong_chung")
        co_chung = ph_chung is not None and not ph_chung.empty
        d1, d2, d3 = st.columns(3)
        xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        d1.download_button("📊 Excel tổng hợp", _luoi(el.xuat_excel, kq), "thi_tai_lop_tong_hop.xlsx", xlsx,
                           width="stretch", key="tl_dl_xls", on_click="ignore")
        d2.download_button("🧾 Danh sách phòng tại lớp", _luoi(tn.xuat_mau_phong, _hoan(_gan_ngay, _hoan(el.trang_in, kq, mon_in), ngay_thi_theo_mon()), *_td, ngang=max([len(v) for v in mon_in.values()] + [0]) > 2, a3=True),
                           "danh_sach_phong_thi_tai_lop.xlsx", xlsx, type="primary", width="stretch", key="tl_dl_mau", on_click="ignore")
        d3.download_button("🪑 Sơ đồ chỗ ngồi", _luoi(tn.xuat_so_do, _so_do_xao(_hoan(el.trang_in, kq, mon_in)), **_sd_cfg(), ten_truong=_td[0], ten_ky_thi=_td[1], don_vi=_td[2]),
                           "so_do_thi_tai_lop.xlsx", xlsx, width="stretch", key="tl_dl_sd", on_click="ignore")
        if co_chung:
            st.info("🔀 Môn thi chung toàn khối (VD Toán, Ngữ văn khối 9, 12) xếp ở tab **🔀 Toán – Văn (thi chung khối)** "
                    "— gộp các khối thi cùng giờ, đúng số phòng trong lịch.")
        tabs_k = st.tabs([f"Khối {k} ({int((ph['Khối'] == k).sum())} phòng)" for k in sorted(ph["Khối"].unique())])
        for tab, k in zip(tabs_k, sorted(ph["Khối"].unique())):
            with tab:
                st.markdown(f"**🏫 Thi tại lớp** — *{', '.join(mon_in.get(int(k), [])) or 'chưa ghi môn'}*")
                st.dataframe(ph[ph["Khối"] == k].drop(columns=["Khối"]), hide_index=True, width="stretch")
                if co_chung and (ph_chung["Khối"] == k).any():
                    st.caption(f"🔀 {ph_chung[ph_chung['Khối'] == k]['Môn'].iloc[0]}: thi chung toàn khối — xem tab 🔀.")
                p_chon = st.selectbox("Xem danh sách phòng", ph[ph["Khối"] == k]["Phòng"].tolist(), key=f"tl_xem_{k}")
                hs_p = kq["hoc_sinh"][kq["hoc_sinh"]["Phòng"] == p_chon][["STT", "SBD", "Họ và tên", "Lớp"]]
                st.dataframe(hs_p, hide_index=True, width="stretch", height=min(35 * len(hs_p) + 40, 420))


def _the_lc_rieng(sbd_chung):
    """Khối 12: môn lựa chọn TRÙNG môn thi TN -> thi chung (đã ở phòng thi TN); KHÁC -> xếp phòng thi riêng."""
    ss = st.session_state
    hs = ss.tn_hoc_sinh
    with the_khung():
        section_header("5", "Môn lựa chọn không thi tốt nghiệp — thi riêng",
                       "<ul><li>Môn lựa chọn <b>trùng</b> môn thi TN: <i>thi chung</i> với môn TN (không xếp thêm).</li>"
                       "<li>Môn lựa chọn <b>không</b> thi TN: xếp phòng riêng theo từng môn, dùng SBD của kỳ thi.</li></ul>")
        if tn.COT_LC not in hs.columns or not hs[tn.COT_LC].astype(str).str.strip().any():
            st.info("Danh sách học sinh (bước ①) chưa có cột **Môn lựa chọn** — thêm cột này vào file (VD *Lý, Hóa*) "
                    "rồi upload lại.")
            return
        cap = st.number_input("Sức chứa mỗi phòng", 10, 60, int(ss.get("tn_suc_chua", 24) or 24), key="tn_lc_suc_chua")
        kq = tn.xep_lc_rieng(hs, sbd_chung, int(cap), str(ss.get("tn_tien_to") or "").strip(),
                             int(ss.get("tn_so_bat_dau", 1) or 1))
        lich_ = ss.get("lich_kt")
        if isinstance(lich_, pd.DataFrame) and not lich_.empty:   # tên môn theo file lịch thi (VD GDKTPL)
            ten_lich = {tn.khoa(tn.chuan_mon(m)): str(m).strip() for m in lich_["Môn"]}
            doi = lambda m: ten_lich.get(tn.khoa(tn.chuan_mon(m)), m)
            kq["phong"]["Phòng"] = [str(p).replace(m, doi(m), 1) for p, m in zip(kq["phong"]["Phòng"], kq["phong"]["Môn"])]
            kq["hoc_sinh"]["Phòng"] = [str(p).replace(m, doi(m), 1) for p, m in zip(kq["hoc_sinh"]["Phòng"], kq["hoc_sinh"]["Môn"])]
            kq["phong"]["Môn"] = kq["phong"]["Môn"].map(doi)
            kq["hoc_sinh"]["Môn"] = kq["hoc_sinh"]["Môn"].map(doi)
        dc = kq["doi_chieu"]
        m1, m2, m3 = st.columns(3)
        m1.metric("Học sinh có môn lựa chọn", int((dc[tn.COT_LC] != "").sum()))
        m2.metric("Lượt thi chung với TN", sum(len(tn.tach_mon(v)) for v in dc["Thi chung với TN"]))
        m3.metric("Lượt thi riêng", len(kq["hoc_sinh"]))
        if kq["phong"].empty:
            st.success("Mọi môn lựa chọn đều trùng môn thi TN — không cần xếp phòng riêng.")
        else:
            tk = kq["hoc_sinh"].groupby("Môn").size().rename("Số HS").reset_index()
            tk["Số phòng"] = tk["Môn"].map(kq["phong"].groupby("Môn").size())
            c1, c2 = st.columns([1, 2])
            c1.dataframe(tk, hide_index=True, width="stretch")
            c2.dataframe(kq["phong"], hide_index=True, width="stretch", height=min(35 * len(kq["phong"]) + 40, 360))
            _td = _tieu_de_mau(True)
            xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            x1, x2 = st.columns(2)
            x1.download_button("🧾 Danh sách phòng — môn lựa chọn thi riêng", _luoi(tn.xuat_mau_phong, _hoan(_tn_gan_ngay, _hoan(tn.trang_lc_rieng, kq), _tn_ngay()), *_td, tn_mau=True),
                               "danh_sach_phong_mon_lua_chon_rieng.xlsx", xlsx, type="primary", width="stretch",
                               key="dl_tn_lc_mau", on_click="ignore")
            x2.download_button("🪑 Sơ đồ chỗ ngồi — môn lựa chọn", _luoi(tn.xuat_so_do, _so_do_xao(_hoan(tn.trang_lc_rieng, kq)), **_sd_cfg(), ten_truong=_td[0], ten_ky_thi=_td[1], don_vi=_td[2]), "so_do_mon_lua_chon_rieng.xlsx", xlsx, width="stretch", key="dl_tn_lc_sd", on_click="ignore")
        with st.expander(f"Đối chiếu từng học sinh ({len(dc)})"):
            st.dataframe(dc, hide_index=True, width="stretch", height=360)


def module_thi_tot_nghiep():
    ss = st.session_state
    if not isinstance(ss.get("tn_hoc_sinh"), pd.DataFrame):
        ss.tn_hoc_sinh = pd.DataFrame(columns=tn.COT_CHUAN)
    _chuan_bang_phong()
    thanh_buoc = st.empty()
    tb1, tb2, tb3, tb4, tb_lc, tb5 = st.tabs(["① Dữ liệu", "② Thiết lập", "③ Môn tự chọn", "④ Toán – Ngữ văn",
                                              "⑤ Môn lựa chọn thi riêng", "⑥ In & xuất file"])
    with tb1:
        _buoc_du_lieu()
    with tb2:
        _buoc_thiet_lap()
    hs, ds_phong = ss.tn_hoc_sinh, tn.phong_tu_bang(ss.tn_phong)
    kq_tc = kq_tv = None
    if hs.empty:
        for t in (tb3, tb4, tb_lc, tb5):
            with t:
                st.info("👈 Làm bước ① trước: upload danh sách học sinh lớp 12 kèm môn thi tự chọn.")
    else:
        sbd_chung = tn.sbd_theo_abc(hs, str(ss.tn_tien_to or "").strip(), int(ss.tn_so_bat_dau)) \
            if ss.tn_sbd_chung else None
        # Thi thử TN: SBD RIÊNG theo thiết lập ② của tab này (không lấy SBD của kỳ kiểm tra ở các tab khác,
        # và không ảnh hưởng tới chúng)
        with tb3:
            kq_tc = _the_tu_chon(ds_phong, sbd_chung)
        with tb4:
            kq_tv = _the_toan_van(ds_phong, kq_tc)
        with tb_lc:
            _the_lc_rieng(sbd_chung)
        with tb5:
            _buoc_xuat(kq_tc, kq_tv)
    co_tc = kq_tc is not None and not kq_tc["phong"].empty
    co_tv = kq_tv is not None and not kq_tv["phong"].empty
    thanh_buoc.markdown(_buoc_thi_html([
        ("1", "Dữ liệu", f"{len(hs)} học sinh · {len(ds_phong) or 'tự tạo'} phòng" if not hs.empty
         else "Chưa có học sinh", not hs.empty),
        ("2", "Thiết lập", f"SBD {str(ss.tn_tien_to or '').strip()}{int(ss.tn_so_bat_dau):03d}…", not hs.empty),
        ("3", "Môn tự chọn", f"{len(kq_tc['phong'])} phòng · ca 1: {len(kq_tc['mon_ca'][1])} môn, ca 2: "
                             f"{len(kq_tc['mon_ca'][2])} môn" if co_tc else "Chưa xếp", co_tc),
        ("4", "Toán – Ngữ văn", f"{len(kq_tv['phong'])} phòng · {int(kq_tv['phong']['Sĩ số'].min())}–"
                                f"{int(kq_tv['phong']['Sĩ số'].max())} em/phòng" if co_tv else "Chưa xếp", co_tv),
        ("5", "In & xuất file", "Sẵn sàng tải về" if co_tc and co_tv else "Chờ các bước trên", co_tc and co_tv),
    ]), unsafe_allow_html=True)


_KIEU_CA1 = {"auto": "⚡ Tự động tối ưu (khuyến nghị)", "dong": "📊 Môn đông người hơn thi ca 1",
             "tay": "✍️ Tự chọn theo từng cặp môn"}
_CACH_1_MON = {"lapday": "📦 Phòng riêng kín chỗ, số dư sang phòng 2 môn (khuyến nghị)",
               "dien": "🧲 Điền chỗ trống phòng 2 môn trước, còn lại xếp kín", "ghep": "🔗 Phòng riêng · ghép phần lẻ 2 môn", "rieng": "🧩 Phòng riêng · mỗi phòng 1 môn",
               "xen": "🔀 Ngồi xen với nhóm thi 2 môn"}
_RB_MAC_DINH = {"tn_kieu_ca1": "auto", "tn_uu_tien_mon": "🚪 Ít phòng nhất, rồi gom môn chỉ thi 1 lần tối đa",
                "tn_cach_1_mon": "lapday", "tn_rb_mon2": True, "tn_max_mon2": 2, "tn_rb_mon_ca": False,
                "tn_max_mon_ca": 5, "tn_rb_cung_lop": False, "tn_max_cung_lop": 8, "tn_rb_si_so": True,
                "tn_si_so_min": 12, "tn_ghep_mon1": True}


def _rb_mac_dinh():
    """Khởi tạo khoá ràng buộc mới từ thiết lập cũ (bản lưu trước) — 1 lần."""
    ss = st.session_state
    if "tn_kieu_ca1" not in ss:
        ss.tn_kieu_ca1 = "tay" if ss.get("tn_cach_ca1") == CACH_CA1[1] else ("auto" if ss.get("tn_toi_uu", True) else "dong")
    if "tn_cach_1_mon" not in ss:
        ss.tn_cach_1_mon = ("xen" if not ss.get("tn_tach_1_mon", True) else
                            "ghep" if ss.get("tn_ghep_1_mon", True) else "rieng")
    if int(ss.get("tn_rb_phien", 0) or 0) < 3:
        # bản 2.48.3 — Phương án A (tối ưu nhất cho phương án phòng riêng kín chỗ): thí sinh 1 môn phòng riêng kín
        # chỗ, dư sang phòng 2 môn · cho phép 1 phòng 2 môn thi số 1 · ≤ 2 môn thi số 2 · sĩ số ≥ 12 · ít phòng nhất
        ss.tn_cach_1_mon, ss.tn_ghep_mon1 = "lapday", True
        ss.tn_rb_mon2, ss.tn_max_mon2, ss.tn_rb_si_so, ss.tn_si_so_min = True, 2, True, 12
        ss.tn_kieu_ca1, ss.tn_uu_tien_mon = "auto", next(iter(UU_TIEN_TC))
        ss.tn_rb_phien = 3
    for k_, cu in (("tn_rb_mon2", True), ("tn_rb_mon_ca", int(ss.get("tn_max_mon_ca", 0) or 0) > 0),
                   ("tn_rb_cung_lop", int(ss.get("tn_max_cung_lop", 0) or 0) > 0),
                   ("tn_rb_si_so", int(ss.get("tn_si_so_min", 0) or 0) > 0)):
        if k_ not in ss:
            ss[k_] = cu
    for k_, md in (("tn_max_mon_ca", 5), ("tn_max_cung_lop", 8), ("tn_si_so_min", 12)):
        if not int(ss.get(k_, 0) or 0):
            ss[k_] = md


def _tom_tat_rang_buoc_html() -> str:
    """Bảng tóm tắt các ràng buộc đang dùng (✓ bật · — tắt)."""
    ss = st.session_state
    dong = [
        (True, "Môn thi số 1 (ca 1)", _KIEU_CA1[ss.tn_kieu_ca1]
         + (f" · mục tiêu: {ss.tn_uu_tien_mon}" if ss.tn_kieu_ca1 == "auto" else "")),
        (True, "Thí sinh thi 1 môn", _CACH_1_MON[ss.tn_cach_1_mon]),
        (ss.tn_rb_mon2, "Tối đa môn thi số 2 / phòng", f"{int(ss.tn_max_mon2)} môn"),
        (ss.tn_rb_mon_ca, "Tối đa số môn mỗi ca", f"{int(ss.tn_max_mon_ca)} môn"),
        (ss.tn_rb_cung_lop, "Tối đa em cùng lớp / phòng", f"{int(ss.tn_max_cung_lop)} em"),
        (ss.tn_rb_si_so, "Sĩ số tối thiểu 1 phòng", f"{int(ss.tn_si_so_min)} em"),
        (ss.tn_ghep_mon1, "1 phòng có 2 môn thi số 1", "cho phép khi bớt được phòng"),
    ]
    o = "".join(f"<div class='rb-dong {'bat' if b else 'tat'}'><span class='rb-dau'>{'✓' if b else '—'}</span>"
                f"<span class='rb-ten'>{html.escape(t)}</span><span class='rb-gt'>{html.escape(v) if b else 'không dùng'}"
                "</span></div>" for b, t, v in dong)
    return ("<style>.rb-bang{border:1px solid #E2E8F0;border-radius:12px;overflow:hidden;margin:6px 0 4px 0}"
            ".rb-dong{display:flex;gap:10px;align-items:center;padding:7px 12px;border-bottom:1px solid #EEF2F7;"
            "font-size:.88rem}.rb-dong:last-child{border-bottom:none}.rb-dau{width:18px;font-weight:800;color:#1E3A5F}"
            ".rb-dong.tat .rb-dau,.rb-dong.tat .rb-gt{color:#94A3B8}.rb-ten{min-width:230px;font-weight:600;color:#1E293B}"
            ".rb-gt{color:#334155}.rb-dong.bat{background:#F7F9FC}</style><div class='rb-bang'>" + o + "</div>")


@st.dialog("⚙️ Ràng buộc xếp phòng môn tự chọn", width="large")
def _dlg_rang_buoc_tn():
    ss = st.session_state
    st.caption("Tick để BẬT ràng buộc · các lựa chọn trái ngược nhau gom trong 1 nhóm, chỉ chọn được 1 · bấm "
               "🏠 Lưu & về trang chính để xếp lại.")
    with nhom("① Chọn môn thi số 1 (ca 1)", "chỉ 1 trong 3 cách", ton="xanh", muc=1):
        st.radio("Cách chọn", list(_KIEU_CA1), key="tn_kieu_ca1", format_func=lambda k: _KIEU_CA1[k],
                 label_visibility="collapsed",
                 captions=["App tự chọn môn ca 1 / ca 2 của từng em để ít phòng nhất.",
                           "Môn có nhiều thí sinh hơn luôn thi ca 1 — nhanh, dễ hiểu, có thể tốn phòng hơn.",
                           "Thầy/cô quyết định mỗi cặp môn (VD Anh – Lý: Anh ca 1) ở bảng bên ngoài."])
        st.radio("Mục tiêu khi tự động tối ưu (chỉ 1)", list(UU_TIEN_TC), key="tn_uu_tien_mon",
                 disabled=ss.tn_kieu_ca1 != "auto",
                 captions=["Giữ số phòng ÍT NHẤT, trong đó cố để mỗi môn chỉ thi ở 1 ca.",
                           "Ưu tiên mỗi môn chỉ thi ở 1 ca (ít đề phải chia 2 ca), chấp nhận thêm phòng."])
    with nhom("② Thí sinh chỉ thi 1 môn tự chọn", "chỉ 1 trong 5 cách", ton="dong", muc=1):
        st.radio("Cách xếp", list(_CACH_1_MON), key="tn_cach_1_mon", format_func=lambda k: _CACH_1_MON[k],
                 label_visibility="collapsed",
                 captions=["Các em thi 1 môn ngồi phòng riêng, mỗi phòng KÍN sức chứa (VD 100 em → 4 phòng × 24); chỉ SỐ "
                           "DƯ (4 em) điền vào chỗ trống phòng thi 2 môn có cùng môn.",
                           "Điền các em vào MỌI chỗ trống của phòng thi 2 môn có cùng môn trước, số còn lại xếp kín phòng "
                           "riêng — ít phòng nhất.","Mỗi môn lấp đầy phòng; số em lẻ của 2 môn (VD Lý 18 + Anh 6) ngồi chung 1 phòng nếu vừa.",
                           "Mỗi phòng đúng 1 môn — dễ coi thi nhất, có thể thêm phòng.",
                           "Không tách riêng: ngồi cùng nhóm thi 2 môn có cùng môn thi số 1 — ít phòng nhất."])
    with nhom("③ Ràng buộc phòng thi", "tick để bật · nhập giới hạn", ton="xanh", muc=2):
        for k_rb, k_so, ten, mo_ta, lo, hi in (
                ("tn_rb_mon2", "tn_max_mon2", "Giới hạn số môn thi số 2 trong 1 phòng",
                 "Mỗi phòng 1 môn thi số 1 và không quá N môn thi số 2 (ít đề ca 2 trong phòng).", 1, 4),
                ("tn_rb_mon_ca", "tn_max_mon_ca", "Giới hạn số môn khác nhau mỗi ca",
                 "Số đề phải phát trong 1 ca ≤ N. Không xếp được thì app báo và dùng số môn ít nhất có thể.", 1, 12),
                ("tn_rb_cung_lop", "tn_max_cung_lop", "Giới hạn số em CÙNG LỚP trong 1 phòng",
                 "Không dồn học sinh 1 lớp vào 1 phòng (có thể tốn thêm phòng). Tắt: app vẫn tự trộn lớp.", 1, 60),
                ("tn_rb_si_so", "tn_si_so_min", "Sĩ số tối thiểu 1 phòng",
                 "Không để phòng quá ít thí sinh; các em được ghép sang phòng khác. Không được thì app bỏ ràng buộc.",
                 1, 60)):
            c1, c2 = st.columns([3, 1], vertical_alignment="center")
            c1.checkbox(ten, key=k_rb, help=mo_ta)
            c1.caption(mo_ta)
            c2.number_input("N", lo, hi, step=1, key=k_so, disabled=not ss[k_rb], label_visibility="collapsed")
        st.checkbox("Cho phép 1 phòng có 2 môn thi số 1 (chỉ khi bớt được phòng)", key="tn_ghep_mon1")
        st.caption("VD Lý 18 em + GDKTPL 7 em chung 1 phòng → bớt 1 phòng; phòng đó có 2 đề ở ca 1.")
    if ss.tn_rb_si_so and ss.tn_ghep_mon1 is False and ss.tn_cach_1_mon == "rieng":
        st.info("ℹ️ Sĩ số tối thiểu không áp cho phòng thí sinh thi 1 môn (các phòng này xếp riêng theo môn).")
    if st.button("🏠 Lưu & về trang chính", type="primary", width="stretch", key="tn_rb_ve"):
        st.rerun()


@st.dialog("💡 Gợi ý: sau khi xếp thí sinh thi 1 môn", width="large")
def _dlg_goi_y_1_mon(g: dict, cap: int):
    st.markdown("<style>div[data-testid='stDialog']{backdrop-filter:blur(5px);-webkit-backdrop-filter:blur(5px)}"
                "</style>", unsafe_allow_html=True)
    n1, nr, nd = sum(g["mot"].values()), sum(g["rieng"].values()), sum(g["du"].values())
    with nhom("① Thí sinh chỉ thi 1 môn", f"{n1} em · sức chứa {cap} chỗ / phòng", ton="dong", muc=1):
        st.markdown(" ".join(f"<span class='chip-ca'><b>{html.escape(m)}</b>: {v} em</span>"
                             for m, v in g["mot"].items()), unsafe_allow_html=True)
        st.markdown(f"→ **{nr} em** ngồi kín **{g['so_phong_rieng']} phòng riêng**"
                    + (f" · còn **{nd} em dư** chuyển sang phòng thi 2 môn: "
                       + ", ".join(f"{m} {v} em" for m, v in g["du"].items()) if nd else " · không còn em dư."))
    with nhom("② Còn lại xếp vào phòng thi 2 môn", f"{g['con']} em = {g['hai']} em thi 2 môn + {nd} em thi 1 môn dư",
              ton="xanh", muc=1):
        c1, c2 = st.columns([1, 1.25])
        with c1:
            st.caption("Theo tổ hợp môn")
            st.dataframe(g["to_hop"], hide_index=True, width="stretch",
                         height=min(35 * (len(g["to_hop"]) + 1) + 3, 460))
        with c2:
            st.caption("Theo từng môn (ca 1 = môn thi số 1, ca 2 = môn thi số 2)")
            st.dataframe(g["theo_mon"], hide_index=True, width="stretch",
                         height=min(35 * (len(g["theo_mon"]) + 1) + 3, 460))
    with nhom("③ Số phòng thi 2 môn", "so với mức tối thiểu", ton="xanh", muc=2):
        a, b, c = st.columns(3)
        a.metric("Tối thiểu cần", f"{g['toi_thieu']} phòng", help=f"{g['con']} em ÷ {cap} chỗ, làm tròn lên.")
        b.metric("Đang xếp", f"{g['phong_2']} phòng",
                 delta=(f"+{g['phong_2'] - g['toi_thieu']} so với tối thiểu" if g["phong_2"] > g["toi_thieu"]
                        else "đạt tối thiểu"), delta_color="inverse" if g["phong_2"] > g["toi_thieu"] else "normal")
        c.metric("Chỗ còn trống", f"{g['cho_trong']} chỗ")
        if g["phong_2"] > g["toi_thieu"]:
            st.info("Muốn bớt phòng: ⚙️ Chỉnh ràng buộc → tick **Cho phép 1 phòng có 2 môn thi số 1**, hoặc tăng "
                    "*Giới hạn số môn thi số 2 trong 1 phòng*.")
    if st.button("🏠 Đóng", width="stretch", key="tn_gy_dong"):
        st.rerun()


def _the_tu_chon(ds_phong, sbd_chung):
    """Môn tự chọn: xếp phòng tối ưu + kết quả. -> kết quả xep_phong (SBD dùng lại cho Toán – Văn)."""
    ss = st.session_state
    if ss.get("tn_uu_tien_mon") not in UU_TIEN_TC:
        ss.tn_uu_tien_mon = next(iter(UU_TIEN_TC))
    if ss.get("tn_cach_ca1") not in CACH_CA1:
        ss.tn_cach_ca1 = CACH_CA1[0]
    _rb_mac_dinh()
    khung_cach = the_khung()
    khung_cach.__enter__()
    dm = dau_muc("3a", "Cách xếp phòng môn tự chọn",
                 "Mỗi em thi 2 môn trong <b>cùng 1 phòng</b>: môn thi số 1 (ca 1) rồi môn thi số 2 (ca 2). App tự tìm "
                 "cách xếp <b>ít phòng nhất</b> theo các ràng buộc đang bật bên dưới.", so_nut=2, khoa="tn_rb", hep=True)
    if dm[0].button("⚙️ Chỉnh ràng buộc xếp phòng…", key="mo_tn_rb", type="primary", width="stretch"):
        _dlg_rang_buoc_tn()
    if dm[1].button("↩️ Khôi phục mặc định", key="tn_rb_md", width="stretch",
                    help="Đưa mọi ràng buộc về mặc định khuyến nghị."):
        for k_, v_ in _RB_MAC_DINH.items():
            ss[k_] = v_
        st.rerun()
    st.markdown(_tom_tat_rang_buoc_html(), unsafe_allow_html=True)
    tu_chon = ss.tn_kieu_ca1 == "tay"
    ss.tn_cach_ca1 = CACH_CA1[1] if tu_chon else CACH_CA1[0]
    ss.tn_toi_uu = ss.tn_kieu_ca1 == "auto"
    ss.tn_tach_1_mon = ss.tn_cach_1_mon != "xen"
    ss.tn_ghep_1_mon = ss.tn_cach_1_mon in ("ghep", "lapday", "dien")
    _tham_so = dict(suc_chua=int(ss.tn_suc_chua), tien_to_sbd=str(ss.tn_tien_to or "").strip(),
                    so_bat_dau=int(ss.tn_so_bat_dau), phong_thi=ds_phong, gioi_han_giay=12,
                    uu_tien_phong=tn.uu_tien_tu_bang(ss.tn_phong) or None,
                    uu_tien=UU_TIEN_TC[ss.tn_uu_tien_mon],
                    max_mon2=int(ss.tn_max_mon2) if ss.tn_rb_mon2 else 8,
                    max_mon_ca=int(ss.tn_max_mon_ca) if ss.tn_rb_mon_ca else 0,
                    max_cung_lop=int(ss.tn_max_cung_lop) if ss.tn_rb_cung_lop else 0,
                    si_so_toi_thieu=int(ss.tn_si_so_min) if ss.tn_rb_si_so else 0,
                    ghep_mon1=bool(ss.tn_ghep_mon1), tach_1_mon=bool(ss.tn_tach_1_mon),
                    ghep_1_mon=bool(ss.tn_ghep_1_mon), lap_day_1_mon=ss.tn_cach_1_mon in ("lapday", "dien"),
                    dien_truoc_1_mon=ss.tn_cach_1_mon == "dien")
    pa = _phuong_an_tu_chon(_tham_so, sbd_chung) if tu_chon else None
    khung_cach.__exit__(None, None, None)
    kq = _xep_tc_pa(ss.tn_hoc_sinh, pa, toi_uu=bool(ss.tn_toi_uu), sbd_cho=sbd_chung, **_tham_so)
    if tu_chon:
        tu_dong = _xep_tc(ss.tn_hoc_sinh, **_tham_so)
        st.info(f"✍️ Phương án tự chọn: **{len(kq['phong'])} phòng**, {len(kq['mon_tach'])} môn chia 2 ca, "
                f"{kq['hs_lech']} em lệch ca. So sánh — phương án tự động: **{len(tu_dong['phong'])} phòng**, "
                f"{len(tu_dong['mon_tach'])} môn chia 2 ca, {tu_dong['hs_lech']} em lệch ca.")
    phong, tk, hs = kq["phong"], kq["thong_ke"], kq["hoc_sinh"]
    if phong.empty:
        st.warning("Chưa có học sinh nào có môn thi hợp lệ.")
        return kq
    so_thuan = int((phong["Loại phòng"] == "Cùng môn 1 & môn 2").sum())
    _it = phong[(~phong["Loại phòng"].astype(str).str.startswith("Thi 1")) & (phong["Sĩ số"] < phong["Sức chứa"] * 0.6)]
    if len(_it) and not ss.tn_ghep_mon1:
        st.warning(f"ℹ️ {len(_it)} phòng thi 2 môn còn ít người ({', '.join(f'{p_}: {int(n_)} em' for p_, n_ in zip(_it['Phòng'], _it['Sĩ số']))})"
                   " — do ràng buộc *mỗi phòng 1 môn thi số 1*. Muốn gom kín hơn: ⚙️ Chỉnh ràng buộc → tick **Cho phép 1 "
                   "phòng có 2 môn thi số 1**, hoặc tăng *Giới hạn số môn thi số 2 trong 1 phòng*.")
    hien_o_so_lieu([
        ("sky", "🧑‍🎓", len(hs), "Học sinh dự thi", f"{len(tk)} môn tự chọn"),
        ("mint", "🚪", len(phong), "Phòng thi", f"Tổng {int(phong['Sức chứa'].sum())} chỗ"),
        ("coral", "🎯", so_thuan, "Phòng cùng môn 1 & 2",
         f"{int((phong['Loại phòng'] == 'Cùng môn 1').sum())} phòng cùng môn 1"),
        ("yellow", "🥇", tk.iloc[0]["Môn"], "Môn 1 đông nhất", f"{int(tk.iloc[0]['Số HS thi'])} học sinh"),
    ])
    if kq.get("so_phong_1_mon"):
        if st.button("💡 Gợi ý: sau khi xếp thí sinh thi 1 môn còn bao nhiêu em, thi tổ hợp / môn nào?",
                     key="mo_tn_goi_y", width="stretch"):
            _dlg_goi_y_1_mon(tn.goi_y_sau_1_mon(ss.tn_hoc_sinh, kq, int(ss.tn_suc_chua)), int(ss.tn_suc_chua))
    if kq["toi_uu"]:
        st.success(f"⚡ Phương án tối ưu: **{len(phong)} phòng**"
                   + (f" — {kq['so_doi_mon1']} học sinh thi môn ít người hơn trong 2 môn của em ở ca 1."
                      if kq["so_doi_mon1"] else "."))
    st.markdown(" ".join(
        f"<span class='chip-ca'><b>Ca {c}: {len(kq['mon_ca'][c])} môn</b> — {html.escape(', '.join(kq['mon_ca'][c]))}"
        "</span>" for c in (1, 2)) + (
        f" <span class='chip-ca'><b>Trộn lớp:</b> nhiều nhất {int(hs.groupby(['Phòng', 'Lớp']).size().max())} em "
        f"cùng lớp / phòng · trung bình {phong['Số lớp'].mean():.1f} lớp / phòng</span>"
        if not hs.empty and "Số lớp" in phong else ""), unsafe_allow_html=True)
    gon = len(tk) - len(kq["mon_tach"])
    (st.info if kq["mon_tach"] else st.success)(
        f"🗓️ **{gon}/{len(tk)} môn chỉ thi 1 lần**"
        + (" — " + "; ".join(f"{r['Môn']}: {r['Thi ở'].lower()}" for _, r in tk.iterrows()
                             if r["Thi ở"] != "Cả 2 lần") + ".")
        + (" Môn phải chia 2 lần: " + "; ".join(
            f"{r['Môn']} ({int(r['Là môn 1 của'])} em lần 1 / {int(r['Là môn 2 của'])} em lần 2)"
            for _, r in tk.iterrows() if r["Thi ở"] == "Cả 2 lần")
           + f" — tổng {kq['hs_lech']} học sinh thi ở lần ít người hơn"
           " — do các cặp môn của học sinh đan chéo nhau (VD có em Anh + Lí, em Anh + Địa, em Lí + Địa) nên "
           "không thể để mọi môn chỉ 1 lần; app đã chọn cách tách ít nhất." if kq["mon_tach"] else ""))
    for cb in kq["canh_bao"][:10]:
        st.warning(cb)

    with the_khung():
        section_header("3b", "Thống kê môn thi", "Cột <b>Thi ở</b>: môn đó là môn thi số 1 hay số 2 (thi ở lần nào).")
        t1, t2 = st.columns([3, 2])
        with t1:
            st.dataframe(tk, width="stretch", hide_index=True)
        with t2:
            import altair as alt
            st.altair_chart(
                alt.Chart(tk).mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, color="#2B9BF0").encode(
                    x=alt.X("Môn:N", sort=None, title=None, axis=alt.Axis(labelAngle=-35, labelOverlap=False)),
                    y=alt.Y("Số HS thi:Q", title="Số HS thi"),
                    tooltip=["Môn", "Số HS thi", "Là môn 1 của", "Là môn 2 của"],
                ).properties(height=260),
                width="stretch",
            )

    with the_khung():
        section_header("3c", "Danh sách phòng môn tự chọn",
                       ("SBD theo vần ABC cả khối." if sbd_chung else "SBD liên tục theo thứ tự phòng.")
                       + " Tải file in ở bước ⑤.")
        st.dataframe(phong, width="stretch", hide_index=True)
        if kq["phong_trong"]:
            st.caption("🚪 Phòng không dùng tới: " + ", ".join(f"{t} ({c} chỗ)" for t, c in kq["phong_trong"]))
        _xem_phong_tn(kq, tn.trang_tu_chon(kq), "tn_xem_phong")
    return kq


def _gd_dshs_app() -> pd.DataFrame | None:
    """DSHS toàn trường đã nạp trong app (có Mã HS) — thứ tự như file đã nạp."""
    h = st.session_state.get("tl_hoc_sinh")
    if isinstance(h, pd.DataFrame) and not h.empty and el.COT_MA in h.columns \
            and h[el.COT_MA].astype(str).str.strip().ne("").any():
        return h.rename(columns={el.COT_MA: "Mã HS"})[["Lớp", "Mã HS", "Họ và tên"]].fillna("").astype(str)
    return None


def _gd_nguon_phong() -> tuple[pd.DataFrame, str]:
    """Danh sách phòng thi DẠNG DÀI (Môn · Phòng · STT · Họ và tên · Lớp · SBD · Mã HS) để ghép điểm: kết quả xếp
    phòng trong app (Toán – Văn, môn lựa chọn, thi tại lớp — tuỳ chọn) hoặc file tải lên."""
    ss = st.session_state
    cot = ["Môn", "Phòng", "STT", "Họ và tên", "Lớp", "SBD", "Mã HS", "Nguồn", "Buổi"]
    nguon: dict = {}
    for k, v in (ss.get("tv_kq") or {}).items():   # Toán – Văn thi chung khối: mỗi em thi mọi môn của nhóm
        if v and not v["kq"]["hoc_sinh"].empty:
            h = v["kq"]["hoc_sinh"]
            nguon[f"tv:{k}"] = (f"🔀 Toán – Văn khối {k} ({len(v['kq']['phong'])} phòng)",
                                pd.concat([h.assign(Môn=m) for m in v["mon"]], ignore_index=True)
                                .assign(Nguồn=f"Toán – Văn khối {k}"))
    tl, mon_tl = ss.get("tl_kq"), {int(k): v for k, v in (ss.get("tl_kq_mon") or {}).items()}
    if isinstance(tl, dict) and not tl["hoc_sinh"].empty and mon_tl:   # thi tại lớp (tuỳ chọn, mặc định không chọn)
        h = tl["hoc_sinh"]
        lc_k = gd.mon_lua_chon_theo_khoi((ss.get("lcl_kq") or {}).get("hoc_sinh"), ss.get("exam_students"))
        ms_k = {k: [m for m in ms if m and gd.nhom_mon(gd.khoa_mon(m)) not in lc_k.get(k, set())]   # bỏ môn lựa chọn
                for k, ms in mon_tl.items()}
        h = pd.concat([h[h["Khối"] == k].assign(Môn=m) for k, ms in ms_k.items() for m in ms] or [h.iloc[:0]],
                      ignore_index=True)
        if not h.empty:   # STT như trang in thi tại lớp (theo thứ tự danh sách từng phòng)
            nguon["tl"] = (f"🏫 Thi tại lớp ({h['Phòng'].nunique()} phòng)", h.assign(Nguồn="Thi tại lớp"))
    lc = ss.get("lcl_kq")
    if isinstance(lc, dict) and not lc["hoc_sinh"].empty:   # môn lựa chọn: mỗi (môn, phòng) 1 danh sách
        nguon["lc"] = (f"📚 Môn lựa chọn ({lc['phong']['Phòng'].nunique()} phòng)", gd.ds_tu_mon_lua_chon(lc))   # STT như trang in
    chot = ss.get("ds_da_in")
    co_chot = isinstance(chot, dict) and isinstance(chot.get("ds"), pd.DataFrame) and not chot["ds"].empty
    lua = (["chot"] if co_chot else []) + ["in"] + list(nguon) + ["th", "file"]
    ten = {**{k: v[0].replace(")", " — dữ liệu HIỆN TẠI, có thể khác bản in)") for k, v in nguon.items()},
           "chot": f"📌 Danh sách đã chốt lúc in ({chot.get('thoi_gian', '')})" if co_chot else "",
           "in": "🖨️ Tải file danh sách phòng ĐÃ IN",
           "th": "📋 File tổng hợp SBD & phòng thi",
           "file": "📤 Tải file danh sách phòng thi (Excel)"}
    if ss.get("gd_nguon") and not set(ss.gd_nguon) <= set(lua):
        ss.gd_nguon = [x for x in ss.gd_nguon if x in lua]
    if "gd_nguon" not in ss:
        ss.gd_nguon = ["chot"] if co_chot else ["in"]   # mặc định: danh sách ĐÃ IN lúc thi
    def _o_nguon(x):   # nhãn ô 3D: biểu tượng · **tên** · dòng mô tả
        if x in nguon:
            bt, phan = nguon[x][0].split(" ", 1)
            ten_o, so = (phan.rsplit(" (", 1) + [""])[:2]
            return f"{bt} **{ten_o}** {so.rstrip(')')} · dữ liệu HIỆN TẠI, có thể khác bản in"
        return {"chot": f"📌 **Danh sách đã chốt lúc in** ⭐ khuyên dùng · chốt {chot.get('thoi_gian', '')}"
                        if co_chot else "",
                "in": "🖨️ **File danh sách phòng ĐÃ IN** ⭐ khuyên dùng · file xuất từ app để in, STT đúng bản in",
                "th": "📋 **File tổng hợp SBD & phòng** dự phòng · STT suy ra theo SBD",
                "file": "📤 **File danh sách phòng (Excel)** mẫu chuẩn ① · Phòng · STT · Họ tên · Lớp"}[x]
    chon = st.pills("Lấy danh sách phòng thi từ — bấm chọn 1 hoặc nhiều ô", lua, key="gd_nguon", selection_mode="multi",
                    format_func=_o_nguon)
    phan = [nguon[x][1].reindex(columns=cot) for x in chon or [] if x in nguon]
    if "chot" in (chon or []) and co_chot:   # bản chốt lúc in: STT như bản in (giữ thông tin trang gộp 2 môn)
        dc = chot["ds"].reindex(columns=cot + [c for c in ("_nhom", "_stt_chung", "_stt_nguoc") if c in chot["ds"].columns])
        dc["STT"] = pd.to_numeric(dc["STT"], errors="coerce").astype("Int64")
        dc["Buổi"] = dc["Buổi"].fillna("")
        dc["Nguồn"] = "Danh sách in (đã chốt " + str(chot.get("thoi_gian", "")) + ")"
        phan.append(dc)
    if "in" in (chon or []):
        f_in = st.file_uploader("🖨️ File danh sách phòng ĐÃ IN (xuất từ app: thi tại lớp, môn lựa chọn khối 10 · 11 · 12, "
                                "Toán – Văn… — mỗi phòng 1 sheet) — chọn được nhiều file; STT lấy đúng như bản in",
                                type=["xlsx"], key="gd_up_in", accept_multiple_files=True)
        sig_in = tuple((f_.name, f_.size) for f_ in f_in or [])
        if sig_in and ss.get("gd_in_ten") != sig_in:
            try:
                cac, cb_in = [], []
                for f_ in f_in:
                    d_, c_ = gd.doc_danh_sach_in(f_.getvalue(), f_.name)
                    cac.append(d_)
                    cb_in += c_
                ss.gd_in, ss.gd_in_cb, ss.gd_in_ten = pd.concat(cac, ignore_index=True), cb_in, sig_in
            except Exception as e:  # noqa: BLE001
                st.error(f"Không đọc được danh sách in: {e}")
        if isinstance(ss.get("gd_in"), pd.DataFrame):
            phan.append(ss.gd_in)
            st.caption(f"✅ {len(ss.gd_in_ten)} file danh sách in: {ss.gd_in['Phòng'].nunique()} phòng · "
                       f"{ss.gd_in.drop_duplicates(['Lớp', 'Họ và tên', 'SBD']).shape[0]} học sinh · {len(ss.gd_in)} lượt thi.")
    if "th" in (chon or []):
        f_th = st.file_uploader("File 📋 Tổng hợp SBD & phòng thi (xuất từ tab 📋 của app) — STT trong phòng app SUY RA theo "
                                "SBD như danh sách in; phòng nào sĩ số khác file điểm sẽ báo ❌", type=["xlsx", "xls"],
                                key="gd_up_th")
        if f_th is not None and ss.get("gd_th_ten") != (f_th.name, f_th.size):
            try:
                ss.gd_th, ss.gd_th_cb = gd.doc_tong_hop_phong(f_th.getvalue(), f_th.name)
                ss.gd_th_ten = (f_th.name, f_th.size)
            except Exception as e:  # noqa: BLE001
                st.error(f"Không đọc được file tổng hợp: {e}")
        if isinstance(ss.get("gd_th"), pd.DataFrame):
            phan.append(ss.gd_th)
            st.caption(f"✅ {ss.gd_th_ten[0]}: {ss.gd_th['SBD'].nunique()} học sinh · {len(ss.gd_th)} lượt thi.")
    if "file" in (chon or []):
        c1, c2 = st.columns([3, 1], vertical_alignment="bottom")
        f = c1.file_uploader("File danh sách phòng: cột Phòng · STT · Họ và tên · Lớp (· Môn · SBD · Mã HS) — không có "
                             "cột Môn = dùng cho mọi môn của phòng",
                             type=["xlsx", "xls"], key="gd_up_ds")
        c2.download_button("📄 Tải file mẫu", _luoi(gd.file_mau_ds_phong), "mau_DS_phong_thi.xlsx",
                           key="gd_mau_ds", width="stretch", on_click="ignore")
        if f is not None:
            try:
                raw = gd.doc_excel(f, header=None, dtype=object)
                d_, loi = gd.doc_ds_phong(raw)
                if loi:
                    st.error("File danh sách phòng: " + " ".join(loi))
                else:
                    ss.gd_ds_file = d_
            except Exception as e:  # noqa: BLE001
                st.error(f"Không đọc được file danh sách phòng: {e}")
        if isinstance(ss.get("gd_ds_file"), pd.DataFrame):
            d_f = ss.gd_ds_file.reindex(columns=cot)
            d_f["Nguồn"] = d_f["Nguồn"].map(lambda x: gd._gon(x) or "File danh sách phòng")   # giữ 'STT suy ra' nếu có
            phan.append(d_f)
    if not phan:
        return pd.DataFrame(columns=cot), ""
    ds = pd.concat(phan, ignore_index=True)
    ds["Phòng"] = ds["Phòng"].map(gd._gon)
    for c in ("Môn", "SBD", "Mã HS", "Họ và tên", "Lớp", "Nguồn", "Buổi"):
        ds[c] = ds[c].map(gd._gon)
    ds["STT"] = pd.to_numeric(ds["STT"], errors="coerce").astype("Int64")
    return ds, " + ".join(ten[x].split(" (")[0] for x in chon)


def _gd_tien_do(buoc: list[tuple]):
    """Thanh tiến độ 4 bước: (số, tên, mô tả, trạng thái 'xong' | 'loi' | 'dang' | '')."""
    o = '<div class="thanh-buoc">' + '<div class="noi"></div>'.join(
        f'<div class="buoc {tt}"><div class="so">{"✓" if tt == "xong" else "!" if tt == "loi" else so}</div>'
        f'<div><div class="ten">{html.escape(ten)}</div><div class="mo-ta">{mo_ta}</div></div></div>'
        for so, ten, mo_ta, tt in buoc) + "</div>"
    st.markdown(o, unsafe_allow_html=True)


def _gd_tab_du_lieu():
    """Tab ① — 3 nguồn dữ liệu + ghép phòng. -> (ds, mp, diem, cb_d, dshs) khi đủ dữ liệu, ngược lại None."""
    ss = st.session_state
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    with the_khung():
        section_header("1", "Danh sách phòng thi",
                       "<b>STT của học sinh phải đúng như danh sách phòng ĐÃ IN</b> cho giám thị. Mặc định dùng 📌 bản đã "
                       "chốt lúc in hoặc 🖨️ file danh sách đã in.")
        ds, ten_nguon = _gd_nguon_phong()
        if ds.empty:
            st.info("Chưa có danh sách phòng: bấm ô **🖨️ File danh sách phòng ĐÃ IN** ở trên rồi tải file lên, hoặc xếp "
                    "phòng ở 🪑 Xếp Phòng Thi.")
        else:
            st.markdown(f"✅ **{ds['Phòng'].nunique()} phòng · {ds.drop_duplicates(['Lớp', 'Họ và tên', 'SBD']).shape[0]} "
                        f"học sinh · {len(ds)} lượt thi** — nguồn: {ten_nguon}.")
        with nhom("📋 DSHS toàn trường (vnEdu)", "thứ tự lớp & <b>mã học sinh</b> cho bảng điểm", ton="dong", muc=1):
            f_hs = st.file_uploader("DSHS theo lớp (file xuất từ vnEdu, mỗi lớp 1 sheet) — .xls / .xlsx",
                                    type=["xls", "xlsx"], key="gd_up_dshs")
            if f_hs is not None and ss.get("gd_dshs_ten") != (f_hs.name, f_hs.size):
                try:
                    ss.gd_dshs, gc_ = gd.doc_dshs(f_hs.getvalue(), f_hs.name)
                    ss.gd_dshs_ten, ss.gd_dshs_gc = (f_hs.name, f_hs.size), gc_
                except Exception as e:  # noqa: BLE001
                    st.error(f"Không đọc được DSHS: {e}")
            if isinstance(ss.get("gd_dshs"), pd.DataFrame):
                st.caption(f"✅ {ss.gd_dshs_ten[0]}: " + " · ".join(ss.get("gd_dshs_gc") or []))
            elif _gd_dshs_app() is not None:
                st.caption(f"✅ Dùng DSHS đã nạp trong app (⚙️ Thiết lập chung → 📥 DSHS): {len(_gd_dshs_app())} học sinh.")
            else:
                st.caption("Chưa tải: bảng điểm xếp theo lớp rồi theo tên (vần ABC), không có cột mã học sinh.")
    with the_khung():
        section_header("2", "File mã phách & file điểm",
                       "Mã phách: mỗi phòng 1 mã cho mỗi môn. File điểm: mỗi cột 1 mã phách, mỗi dòng = STT trong phòng; "
                       "ô trống / <i>Vắng</i> = vắng thi.")
        c1, c2 = st.columns(2)
        with c1:
            with nhom("🔐 File mã phách", "Word / Excel — chọn được nhiều file", ton="dong", muc=1):
                f_mp = st.file_uploader("Mã phách (.docx / .xlsx / .xls)", type=["docx", "xlsx", "xls"], key="gd_up_mp",
                                        accept_multiple_files=True)
                sig_mp = tuple((f_.name, f_.size) for f_ in f_mp or [])
                if sig_mp and ss.get("gd_mp_ten") != sig_mp:
                    try:
                        cac, cb = [], []
                        for f_ in f_mp:
                            m_, c_ = gd.doc_ma_phach(f_.getvalue(), f_.name)
                            cac.append(m_)
                            cb += [(x, f"{f_.name}: {y}") for x, y in c_]
                        mp, c_ = gd.gop_ma_phach(cac) if len(cac) > 1 else (cac[0], [])
                        ss.gd_mp, ss.gd_mp_cb, ss.gd_mp_ten = mp, cb + c_, sig_mp
                        ss.pop("gd_ghep", None)
                    except Exception as e:  # noqa: BLE001
                        st.error(f"Không đọc được file mã phách: {e}")
                mp = ss.get("gd_mp")
                if isinstance(mp, pd.DataFrame) and not mp.empty:
                    st.caption(f"✅ **{len(mp)} phòng** · sửa trực tiếp nếu cần:")
                    mp = st.data_editor(mp, hide_index=True, width="stretch", num_rows="dynamic",
                                        key=f"gd_mp_ed_{abs(hash(str(ss.get('gd_mp_ten')))) % 10 ** 8}",
                                        height=min(35 * (len(mp) + 1) + 3, 320))
                for m_, n_ in ss.get("gd_mp_cb") or []:
                    st.error(f"{m_}: {n_}")
        with c2:
            with nhom("📝 File điểm theo mã phách", "hàng tiêu đề = mã phách · cột STT", ton="xanh", muc=1):
                f_d = st.file_uploader("File điểm (.xlsx / .xls)", type=["xlsx", "xls"], key="gd_up_diem")
                if f_d is not None:
                    ss.gd_diem_file = (f_d.name, f_d.getvalue())
                if ss.get("gd_diem_file"):
                    st.caption(f"✅ 📄 **{ss.gd_diem_file[0]}**")
    with st.expander("📦 Mẫu 3 file chuẩn & quy trình rải điểm", expanded=False):
        st.markdown(
            "1. **① DS phòng thi** — *Môn · Khối · Phòng · STT · SBD · Mã HS · Họ và tên · Lớp*; **STT = thứ tự trong danh "
            "sách ĐÃ IN** (2 môn chung phòng: STT theo phòng).\n"
            "2. **② Mã phách** — mỗi dòng 1 phòng của 1 khối: *Khối · Phòng · mỗi môn 1 cột*.\n"
            "3. **③ Điểm theo mã phách** — mỗi môn 1 sheet: dòng mã phách, cột STT; vắng = bỏ trống / *Vắng*.\n\n"
            "Quy trình: **① Dữ liệu vào → ② Kiểm tra (hết ❌) → ③ Xuất điểm → ④ Đưa điểm lên vnEdu.**")
        m1, m2, m3 = st.columns(3)
        m1.download_button("① Mẫu DS phòng thi", _luoi(gd.xuat_ds_phong_chuan, None), "1_DS_phong_thi_mau.xlsx", xlsx,
                           key="gd_mau1", width="stretch", on_click="ignore")
        m2.download_button("② Mẫu mã phách", _luoi(gd.xuat_ma_phach_chuan, None), "2_Ma_phach_mau.xlsx", xlsx,
                           key="gd_mau2", width="stretch", on_click="ignore")
        m3.download_button("③ Mẫu điểm theo mã phách", _luoi(gd.xuat_diem_chuan, None), "3_Diem_theo_ma_phach_mau.xlsx",
                           xlsx, key="gd_mau3", width="stretch", on_click="ignore")
    mp = mp if isinstance(mp, pd.DataFrame) else pd.DataFrame()
    if ds.empty or mp.empty or not ss.get("gd_diem_file"):
        return None
    mp = mp[mp["Phòng"].map(gd._gon) != ""].copy()
    mp["Phòng"] = mp["Phòng"].map(gd._gon)
    mon = [c for c in mp.columns if c not in ("Khối", "Phòng")]
    biet = {gd.chuan_ma(v) for m in mon for v in mp[m] if gd._gon(v)}
    try:
        diem, cb_d = gd.doc_file_diem(ss.gd_diem_file[1], ss.gd_diem_file[0], biet)
    except Exception as e:  # noqa: BLE001
        st.error(f"Không đọc được file điểm: {e}")
        return None
    phong_ds = list(dict.fromkeys(ds["Phòng"]))
    ten_mp = list(dict.fromkeys(mp["Phòng"]))
    tu_dong = gd.tu_dong_ghep_phong(ten_mp, phong_ds)
    with the_khung():
        section_header("3", "Ghép phòng mã phách ↔ danh sách phòng", "App tự ghép theo tên phòng; chỉ cần sửa khi sai.")
        bang = pd.DataFrame([{"Khối": ", ".join(dict.fromkeys(gd._gon(k) for k in mp.loc[mp["Phòng"] == p_, "Khối"])),
                              "Phòng (mã phách)": p_, "Phòng trong danh sách": tu_dong.get(p_) or ""} for p_ in ten_mp])
        sig = abs(hash((tuple(ten_mp), tuple(phong_ds)))) % 10 ** 8
        n_tu = sum(1 for p_ in ten_mp if tu_dong.get(p_))
        st.markdown(f"✅ **{n_tu}/{len(ten_mp)} phòng tự ghép**" + (f" · ⏭️ {len(ten_mp) - n_tu} phòng không có trong "
                                                                     "danh sách → bỏ qua" if n_tu < len(ten_mp) else ""))
        with st.expander("✏️ Xem / sửa bảng ghép phòng", expanded=False):
            sua = st.data_editor(
                bang, hide_index=True, width="stretch", key=f"gd_ghep_ed_{sig}", disabled=["Khối", "Phòng (mã phách)"],
                column_config={"Phòng trong danh sách": st.column_config.SelectboxColumn(options=[""] + phong_ds)},
                height=min(35 * (len(bang) + 1) + 3, 460))
        ss.gd_ghep = {r["Phòng (mã phách)"]: (r["Phòng trong danh sách"] or None) for _, r in sua.iterrows()}
        chua = [p for p, v in ss.gd_ghep.items() if not v]
        if chua:
            st.caption("Bỏ qua (không ghép điểm): " + ", ".join(chua))
    st.success("✅ **Đủ dữ liệu** — xem kết quả ở tab **② Kiểm tra**.")
    dshs_g = ss.gd_dshs if isinstance(ss.get("gd_dshs"), pd.DataFrame) else _gd_dshs_app()
    return ds, mp, diem, cb_d, dshs_g


def _gd_khoi_phuc():
    """Phiên mới: nạp lại dữ liệu ghép điểm đã lưu (danh sách phòng đã in, DSHS, mã phách, file điểm, ghép phòng, gán
    mã) -> mở module là có kết quả ghép, tab ④ tự lấy điểm."""
    ss = st.session_state
    v = ss.get("gd_luu_vao")
    if ss.get("_gd_da_khoi_phuc") or not isinstance(v, dict):
        return
    ss._gd_da_khoi_phuc = True
    bo = lambda x: tuple(tuple(y) if isinstance(y, list) else y for y in (x or []))   # noqa: E731
    try:
        for k in ("gd_mp", "gd_in", "gd_dshs", "gd_th", "gd_ds_file"):
            if k not in ss and isinstance(v.get(k), pd.DataFrame):
                ss[k] = v[k]
                if k in ("gd_in", "gd_th", "gd_ds_file") and "STT" in ss[k].columns:
                    ss[k]["STT"] = pd.to_numeric(ss[k]["STT"], errors="coerce").astype("Int64")
        for k in ("gd_mp_ten", "gd_in_ten"):
            if k not in ss and v.get(k):
                ss[k] = bo(v[k])
        for k in ("gd_dshs_ten", "gd_th_ten"):
            if k not in ss and v.get(k):
                ss[k] = tuple(v[k])
        for k in ("gd_mp_cb", "gd_in_cb", "gd_th_cb"):
            if k not in ss and v.get(k) is not None:
                ss[k] = [tuple(x) for x in v[k]]
        if "gd_dshs_gc" not in ss and v.get("gd_dshs_gc") is not None:
            ss.gd_dshs_gc = list(v["gd_dshs_gc"])
        if "gd_diem_file" not in ss and v.get("diem_b64"):
            ss.gd_diem_file = (v.get("diem_ten") or "diem.xlsx", base64.b64decode(v["diem_b64"]))
        if "gd_nguon" not in ss and v.get("gd_nguon"):
            ss.gd_nguon = list(v["gd_nguon"])
        if "gd_ghep" not in ss and isinstance(v.get("gd_ghep"), dict):
            ss.gd_ghep = dict(v["gd_ghep"])
        if "gd_gan_ma" not in ss and v.get("gd_gan_ma"):
            ss.gd_gan_ma = {(a_, b_, c_): d_ for a_, b_, c_, d_ in v["gd_gan_ma"]}
    except Exception:  # noqa: BLE001  (bản lưu hỏng không được làm sập module)
        pass


def _gd_luu_vao():
    """Gói dữ liệu đầu vào ghép điểm để lưu cùng bản nháp (máy chủ / SharePoint). Chỉ ghi lại khi có thay đổi."""
    ss = st.session_state
    v = {k: ss.get(k) for k in ("gd_mp", "gd_mp_ten", "gd_mp_cb", "gd_in", "gd_in_ten", "gd_in_cb", "gd_dshs",
                                "gd_dshs_ten", "gd_dshs_gc", "gd_th", "gd_th_ten", "gd_th_cb", "gd_ds_file", "gd_nguon",
                                "gd_ghep") if ss.get(k) is not None}
    if ss.get("gd_diem_file"):
        v["diem_ten"], v["diem_b64"] = ss.gd_diem_file[0], base64.b64encode(ss.gd_diem_file[1]).decode()
    if ss.get("gd_gan_ma"):
        v["gd_gan_ma"] = [list(k) + [m] for k, m in ss.gd_gan_ma.items()]
    if not v:
        return
    h = hashlib.md5()
    for k in sorted(v):
        x = v[k]
        h.update(k.encode())
        h.update((x.to_json() if isinstance(x, pd.DataFrame) else repr(x)).encode())
    ky = h.hexdigest()
    if (ss.get("gd_luu_vao") or {}).get("ky") != ky:
        v["ky"] = ky
        ss.gd_luu_vao = v


def module_ghep_diem():
    ss = st.session_state
    _gd_khoi_phuc()
    thanh = st.empty()
    t1, t2, t3, t4 = st.tabs(["① Dữ liệu vào", "② Kiểm tra", "③ Xuất điểm", "④ Đưa điểm lên vnEdu"])
    with t1:
        vao = _gd_tab_du_lieu()
    _gd_luu_vao()
    kq = tk = None
    n_loi = n_cb = 0
    if vao:
        ds, mp, diem, cb_d, dshs_g = vao
        kq = gd.ghep(mp, diem, ds, ss.gd_ghep, dshs_g, ss.get("gd_gan_ma") or {})
        kt = cb_d + ((ss.get("gd_th_cb") or []) if "th" in (ss.get("gd_nguon") or []) else []) \
            + ((ss.get("gd_in_cb") or []) if "in" in (ss.get("gd_nguon") or []) else []) + kq["kiem_tra"]
        kq["kiem_tra"] = sorted(dict.fromkeys(kt), key=lambda x: {gd.LOI: 0, gd.CANH_BAO: 1, gd.LUU_Y: 2}[x[0]])
        n_loi = sum(1 for m_, _ in kq["kiem_tra"] if m_ == gd.LOI)
        n_cb = sum(1 for m_, _ in kq["kiem_tra"] if m_ == gd.CANH_BAO)
        _bang = kq["hoc_sinh"].drop(columns=["_nghi"], errors="ignore")
        _ky = hash(_bang.to_json())
        if not kq["hoc_sinh"].empty and (ss.get("gd_bang_luu") or {}).get("ky") != _ky:
            ss.gd_bang_luu = {"hs": _bang, "ky": _ky, "so_loi": n_loi,
                              "thoi_gian": datetime.now(storage.GIO_VN).strftime("%d/%m/%Y %H:%M")}
        try:
            tk = gd.tu_kiem_tra(kq, diem, mp)
        except Exception as e:  # noqa: BLE001
            st.warning(f"Không chạy được tự kiểm tra: {e}")
    with thanh.container():
        _gd_tien_do([
            ("1", "Dữ liệu vào", "DS phòng · mã phách · điểm", "xong" if vao else "dang"),
            ("2", "Kiểm tra", (f"<b>{n_loi} lỗi</b> · {n_cb} cảnh báo" if vao else "chờ dữ liệu"),
             ("loi" if n_loi else "xong") if vao else ""),
            ("3", "Xuất điểm", "theo lớp · theo môn", ("xong" if not n_loi else "") if vao else ""),
            ("4", "Đưa lên vnEdu", "điền cột ĐĐGck", ""),
        ])
    with t2:
        if kq is None:
            st.info("Tải đủ **danh sách phòng · mã phách · file điểm** ở tab **① Dữ liệu vào**.")
        else:
            _gd_tab_kiem_tra(kq, tk, n_loi, n_cb, dshs_g)
    with t3:
        if kq is None:
            st.info("Tải đủ **danh sách phòng · mã phách · file điểm** ở tab **① Dữ liệu vào**.")
        else:
            _gd_tab_xuat(kq, mp, diem, n_loi, dshs_g)
    with t4:
        _gd_tab_vnedu(kq, n_loi, dshs_g if vao else None)


def _gd_khung_gan_ma(kq: dict, dshs_g, key: str):
    """👥 Chọn mã học sinh (vnEdu) cho các em TRÙNG TÊN trong lớp — dùng ở tab ② và tab ④ (cùng 1 dữ liệu gd_gan_ma)."""
    ss = st.session_state
    tt_ = gd.hs_trung_ten(kq, dshs_g)
    if tt_.empty:
        return
    tt_ = tt_.fillna("")
    chua = int((tt_["Mã học sinh"].map(gd._gon) == "").sum())
    with nhom("👥 Chọn mã vnEdu cho học sinh TRÙNG TÊN" + (f" — còn {chua} em chưa chọn" if chua else " — ✅ đã chọn đủ"),
              "DSHS có 2+ em cùng tên trong lớp: chọn <b>mã học sinh</b> đúng với từng SBD (xem ngày sinh)",
              ton="dong", muc=2 if chua else 1):
        ma_chon = sorted({x.split(" – ")[0] for v in tt_["Ứng viên"] for x in v.split(" | ")})
        sua_ = st.data_editor(tt_, hide_index=True, width="stretch", key=key,
                              disabled=["Lớp", "Họ và tên", "SBD", "Ứng viên"],
                              column_config={"Mã học sinh": st.column_config.SelectboxColumn(
                                  options=[""] + ma_chon, help="Chọn mã đúng với em có SBD này")})
        moi = {(gd._k_lop(r["Lớp"]), gd._k_ten(r["Họ và tên"]), gd._gon(r["SBD"])): gd._gon(r["Mã học sinh"])
               for _, r in sua_.iterrows() if gd._gon(r["Mã học sinh"])}
        trung = [m for m in moi.values() if list(moi.values()).count(m) > 1]
        if trung:
            st.error(f"❌ Mã {', '.join(sorted(set(trung)))} đang gán cho 2 em — mỗi em 1 mã khác nhau.")
        elif moi != (ss.get("gd_gan_ma") or {}):
            ss.gd_gan_ma = moi
            for k_ in ("gd_gan_ma_ed", "ck_gan_ma_ed"):   # 2 bảng (tab ② · ④) cùng dữ liệu: làm mới cả hai
                ss.pop(k_, None)
            st.rerun()


def _gd_tab_kiem_tra(kq: dict, tk: dict | None, n_loi: int, n_cb: int, dshs_g):
    import altair as alt
    ss = st.session_state
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    hs, kt = kq["hoc_sinh"], kq["kiem_tra"]
    if n_loi:
        st.error(f"❌ **Có {n_loi} lỗi — chưa dùng được bảng điểm.** Sửa file mã phách / file điểm / ghép phòng rồi tải lại.")
    elif n_cb:
        st.warning(f"⚠️ **Không có lỗi** · {n_cb} cảnh báo (vắng thi…) — đối chiếu biên bản coi thi trước khi dùng.")
    else:
        st.success("✅ **Khớp 100%**: mọi phòng, mọi mã phách, mọi học sinh đều có điểm.")
    t = (tk or {}).get("tong") or {}
    hien_o_so_lieu([
        ("sky", "🧑‍🎓", len(hs), "Học sinh đã ghép", f"{hs['Lớp'].nunique() if not hs.empty else 0} lớp · "
                                                     f"{len(kq['mon'])} môn"),
        ("mint", "🎯", f"{(t['khop'] / t['luot'] * 100 if t.get('luot') else 0):.2f}%".replace(".", ","),
         "Ô điểm đối chiếu khớp", f"{t.get('khop', 0):,} / {t.get('luot', 0):,} lượt".replace(",", ".")),
        ("coral", "❌", n_loi, "Lỗi", "phải sửa"),
        ("yellow", "⚠️", n_cb, "Cảnh báo", "đối chiếu biên bản"),
        ("navy", "🕳️", t.get("thieu", 0), "Thiếu điểm", "có thi, chưa có điểm"),
        ("coral", "🚩", t.get("bat_loi", 0) + t.get("bat_cb", 0), "Điểm bất thường",
         f"{t.get('bat_loi', 0)} ❌ · {t.get('bat_cb', 0)} ⚠️"),
    ])
    if t.get("lech"):
        st.error(f"❌ **{t['lech']} ô điểm KHÔNG khớp** khi đối chiếu lại — xem sheet 'O lech' trong báo cáo.")
    _gd_khung_gan_ma(kq, dshs_g, "gd_gan_ma_ed")
    c1, c2 = st.columns([1.15, 1])
    with c1:
        with the_khung():
            section_header("✓", "9 hạng mục tự kiểm tra", "Đối chiếu lại <b>từng ô điểm</b> với file gốc và độ khớp các file.")
            if tk:
                st.dataframe(tk["hang_muc"], hide_index=True, width="stretch",
                             column_config={"Trạng thái": st.column_config.TextColumn(width="small"),
                                            "Chi tiết": st.column_config.TextColumn(width="large")})
                td = _tieu_de_mau()
                st.download_button("📥 Tải báo cáo tự kiểm tra (Excel)", _luoi(gd.xuat_bao_cao_kiem_tra, tk, td[0], td[1]),
                                   "Bao_cao_tu_kiem_tra_ghep_diem.xlsx", xlsx, key="gd_tai_kt", width="stretch",
                                   on_click="ignore")
    with c2:
        with the_khung():
            section_header("!", f"Lỗi & cảnh báo ({len(kt)})", "❌ phải sửa · ⚠️ đối chiếu · ℹ️ để biết.")
            if kt:
                muc = st.pills("Lọc", [gd.LOI, gd.CANH_BAO, gd.LUU_Y], selection_mode="multi", key="gd_kt_loc",
                               default=[x for x in (gd.LOI, gd.CANH_BAO) if any(m_ == x for m_, _ in kt)] or None)
                x_ = [r for r in kt if not muc or r[0] in muc]
                st.dataframe(pd.DataFrame(x_, columns=["Mức", "Nội dung"]), hide_index=True, width="stretch",
                             height=min(35 * (len(x_) + 1) + 3, 360),
                             column_config={"Mức": st.column_config.TextColumn(width="small")})
            else:
                st.success("Không có lỗi / cảnh báo.")
    th_ = kq.get("thieu")
    with st.expander(f"🕳️ Học sinh CÓ THI nhưng THIẾU ĐIỂM ({0 if th_ is None else len(th_)} lượt)",
                     expanded=bool(th_ is not None and len(th_))):
        if th_ is None or th_.empty:
            st.success("✅ Mọi học sinh có tên trong danh sách phòng đều đã có điểm.")
        else:
            st.caption("Có tên trong danh sách phòng thi nhưng: ô điểm bỏ trống · ghi Vắng · điểm không hợp lệ · file điểm "
                       "chưa có cột mã phách — gửi giáo viên bộ môn / đối chiếu biên bản coi thi.")
            t1_, t2_ = st.columns([1, 3], vertical_alignment="bottom")
            ly_ = t1_.multiselect("Lọc lý do", sorted(th_["Lý do"].map(lambda x: x.split(":")[0]).unique()),
                                  key="gd_thieu_ly")
            td = _tieu_de_mau()
            t2_.download_button("📥 Tải danh sách thiếu điểm (tổng + mỗi lớp 1 sheet)",
                                _luoi(gd.xuat_thieu_diem, kq, td[0], td[1]), "Hoc_sinh_thieu_diem.xlsx", xlsx,
                                key="gd_tai_thieu", width="stretch", on_click="ignore")
            x_ = th_[th_["Lý do"].map(lambda x: x.split(":")[0]).isin(ly_)] if ly_ else th_
            st.dataframe(x_, hide_index=True, width="stretch", height=min(35 * (len(x_) + 1) + 3, 420))
    if not tk:
        return
    with the_khung():
        section_header("📊", "Dashboard", "Trạng thái phòng – môn · phân bố điểm · điểm TB từng phòng · điểm bất thường.")
        tb1, tb2, tb3, tb4, tb5 = st.tabs(["📊 Trạng thái phòng – môn", "📈 Phân bố điểm", "🏫 Điểm TB từng phòng",
                                           f"🚩 Điểm bất thường ({len(tk['bat_thuong'])})", "📋 Đối soát phòng & môn"])
        pm = tk["phong_mon"]
        with tb1:
            if not pm.empty:
                x = pm.assign(Nhóm=pm["Trạng thái"].map(lambda v: "✅ Đủ điểm" if v.startswith("✅") else "⚠️ Có vắng"
                                                        if v.startswith("⚠️") else "❌ Lỗi" if v.startswith("❌")
                                                        else "— Bỏ qua"),
                              Khối=pm["Khối"].astype(str))
                st.altair_chart(alt.Chart(x).mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6).encode(
                    x=alt.X("Khối:N", title="Khối"), y=alt.Y("count():Q", title="Số phòng – môn"),
                    color=alt.Color("Nhóm:N", scale=alt.Scale(domain=["✅ Đủ điểm", "⚠️ Có vắng", "❌ Lỗi", "— Bỏ qua"],
                                                               range=["#34C759", "#FF9F0A", "#FF3B30", "#8E8E93"])),
                    tooltip=["Khối", "Nhóm", "count()"]).properties(height=280), width="stretch")
                st.dataframe(pm, hide_index=True, width="stretch", height=280)
        dd = tk["diem_dai"]
        ds_mon = sorted(dd["Môn"].unique()) if not dd.empty else []
        with tb2:
            if ds_mon:
                m_ = st.selectbox("Môn", ds_mon, key="gd_kt_mon")
                g = dd[dd["Môn"] == m_]
                c1, c2, c3 = st.columns(3)
                c1.metric("Số bài", len(g))
                c2.metric("Điểm TB", f"{g['Điểm'].mean():.2f}")
                c3.metric("Dưới 5", f"{int((g['Điểm'] < 5).sum())} ({(g['Điểm'] < 5).mean() * 100:.0f}%)")
                st.altair_chart(alt.Chart(g).mark_bar(color="#0A84FF", cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
                                .encode(x=alt.X("Điểm:Q", bin=alt.Bin(step=0.5, extent=[0, 10.5]), title="Điểm"),
                                        y=alt.Y("count():Q", title="Số bài"), tooltip=["count()"])
                                .properties(height=280), width="stretch")
        with tb3:
            tp = tk["tb_phong"]
            if not tp.empty:
                m2 = st.selectbox("Môn", sorted(tp["Môn"].unique()), key="gd_kt_mon2")
                g = tp[tp["Môn"] == m2].assign(Nhãn=lambda x: x["Phòng"].astype(str) + " (" + x["Khối"].astype(str) + ")")
                st.altair_chart(alt.Chart(g).mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4).encode(
                    x=alt.X("Nhãn:N", sort=None, title="Phòng (khối)"), y=alt.Y("Điểm TB:Q", scale=alt.Scale(domain=[0, 10])),
                    color=alt.condition(alt.datum["Lệch nhiều"], alt.value("#FF3B30"), alt.value("#0A84FF")),
                    tooltip=["Phòng", "Khối", "Mã phách", alt.Tooltip("Điểm TB:Q", format=".2f"), "Số bài"])
                    .properties(height=300), width="stretch")
                st.caption("Cột **đỏ**: điểm TB phòng lệch nhiều so với cả môn (> 2 độ lệch chuẩn và > 1 điểm) — xem lại mã "
                           "phách / thang điểm.")
        with tb4:
            bt = tk["bat_thuong"]
            if bt.empty:
                st.success("✅ Không có điểm bất hợp lý.")
            else:
                muc = st.multiselect("Mức", ["❌", "⚠️", "ℹ️"], default=["❌", "⚠️"], key="gd_kt_muc")
                st.dataframe(bt[bt["Mức"].isin(muc)] if muc else bt, hide_index=True, width="stretch", height=360)
        with tb5:
            st.dataframe(kq["doi_soat"], hide_index=True, width="stretch")


def _gd_tab_xuat(kq: dict, mp: pd.DataFrame, diem: dict, n_loi: int, dshs_g):
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    hs, mon = kq["hoc_sinh"], kq["mon"]
    if hs.empty:
        st.info("Chưa có học sinh nào được ghép điểm.")
        return
    cho_tai = True
    if n_loi:
        st.error(f"❌ **Còn {n_loi} lỗi** ở tab ② Kiểm tra — sửa trước khi dùng điểm.")
        cho_tai = st.checkbox("Vẫn tải khi còn lỗi (chỉ để rà soát)", key="gd_tai_loi")
    td = _tieu_de_mau()
    c1, c2 = st.columns(2)
    with c1:
        with the_khung():
            section_header("1", "Bảng điểm theo LỚP", "1 file: sheet tổng hợp + <b>mỗi lớp 1 sheet</b> (đúng thứ tự DSHS) · "
                           "đối soát · kiểm tra.")
            st.download_button("📥 Tải bảng điểm theo lớp", _luoi(gd.xuat_excel, kq, td[0], td[1]),
                               "Diem_theo_lop_ma_phach.xlsx", xlsx, key="gd_tai", type="primary", width="stretch",
                               disabled=not cho_tai, on_click="ignore")
            st.caption(f"**{len(hs)} học sinh · {hs['Lớp'].nunique()} lớp · {len(mon)} môn.**")
    with c2:
        with the_khung():
            section_header("2", "Bảng điểm theo MÔN — toàn trường", "<b>Mỗi môn 1 file</b>: sheet toàn trường + mỗi lớp 1 "
                           "sheet; em thiếu điểm tô vàng.")
            st.download_button("📦 Tải tất cả các môn (.zip)", _luoi(gd.zip_theo_mon, kq, td[0], td[1]),
                               "Diem_theo_mon_toan_truong.zip", "application/zip", key="gd_mon_zip", type="primary",
                               width="stretch", disabled=not cho_tai, on_click="ignore")
            cm_ = st.columns(3)
            for j_, m_ in enumerate(mon):
                n_ = int(hs[m_].map(lambda v: not (v is None or (isinstance(v, float) and pd.isna(v)))).sum())
                slug_ = re.sub(r"[^A-Za-z0-9]+", "_", gd._bo_dau(m_)).strip("_")
                cm_[j_ % 3].download_button(
                    f"{m_} · {n_}", _luoi(lambda m_=m_: gd.xuat_theo_mon(kq, td[0], td[1], [m_])[m_][1]),
                    f"Diem_{slug_}_toan_truong.xlsx", xlsx, key=f"gd_mon_{slug_}", width="stretch",
                    disabled=not cho_tai, on_click="ignore", help=f"Tải file môn {m_} ({n_} bài)")
    with the_khung():
        section_header("3", "Xem điểm", "Lọc theo lớp.")
        lop = sorted(hs["Lớp"].unique(), key=gd._khoa_lop)
        chon = st.selectbox("Lớp", ["Tất cả"] + lop, key="gd_lop")
        xem = (hs if chon == "Tất cả" else hs[hs["Lớp"] == chon]).reset_index(drop=True).drop(
            columns=["_nghi"], errors="ignore").copy()
        for m_ in mon:
            xem[m_] = xem[m_].map(lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v))
                                  else f"{v:g}" if isinstance(v, float) else str(v))
        st.dataframe(xem, hide_index=True, width="stretch", height=min(35 * (len(xem) + 1) + 3, 560))
    with st.expander("🗂️ Lưu bộ 3 file chuẩn (để lưu trữ / chỉnh rồi dùng lại)", expanded=False):
        st.caption("Chuyển dữ liệu đang tải (file tổng hợp, mã phách Word, file điểm cũ…) sang 3 mẫu chuẩn. Dòng tô đỏ ở file "
                   "① là phòng chưa khớp file điểm.")
        x1, x2, x3 = st.columns(3)
        x1.download_button("① DS phòng thi (chuẩn)", _luoi(gd.xuat_ds_phong_chuan, kq["ds"], dshs_g), "1_DS_phong_thi.xlsx",
                           xlsx, key="gd_x1", width="stretch", on_click="ignore")
        x2.download_button("② Mã phách (chuẩn)", _luoi(gd.xuat_ma_phach_chuan, mp), "2_Ma_phach.xlsx", xlsx,
                           key="gd_x2", width="stretch", on_click="ignore")
        x3.download_button("③ Điểm theo mã phách (chuẩn)", _luoi(gd.xuat_diem_chuan, mp, diem),
                           "3_Diem_theo_ma_phach.xlsx", xlsx, key="gd_x3", width="stretch", on_click="ignore")


def _gd_tab_vnedu(kq: dict | None, n_loi: int, dshs_g=None):
    """Tab ④ — điền điểm thi vào cột ĐĐGck của file sổ điểm xuất từ vnEdu, giữ nguyên mọi điểm khác."""
    ss = st.session_state
    xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    st.markdown("Tải **file sổ điểm xuất từ vnEdu** → app điền điểm thi vào **cột ĐĐGck** theo **Mã học sinh** → tải file "
                "về và **nhập lại vnEdu**. 🔒 Chỉ ghi ô ĐĐGck còn trống — điểm TX, GK, nhận xét và bố cục giữ nguyên; cột "
                "ĐTB để trống (vnEdu tự tính).")
    luu = ss.get("gd_bang_luu") if isinstance((ss.get("gd_bang_luu") or {}).get("hs"), pd.DataFrame) else None
    bang = None
    with the_khung():
        section_header("1", "Điểm thi", "App <b>tự lấy</b> điểm đã ghép ở tab ① — không cần tải gì thêm.")
        if kq is not None and not kq["hoc_sinh"].empty:
            bang = kq["hoc_sinh"]
            st.markdown(f"✅ **Tự lấy từ kết quả ghép điểm** — **{len(bang)} học sinh · {bang['Lớp'].nunique()} lớp** · "
                        "môn: " + ", ".join(vnedu_ck.cot_mon(bang).values()))
            if n_loi:
                st.warning(f"⚠️ Kết quả ghép còn **{n_loi} lỗi** (tab ②) — điểm của các phòng lỗi có thể thiếu.")
            _gd_khung_gan_ma(kq, dshs_g, "ck_gan_ma_ed")
        elif luu is not None:
            bang = luu["hs"]
            st.markdown(f"✅ **Tự lấy bảng điểm đã ghép lúc {luu.get('thoi_gian', '')}** — **{len(bang)} học sinh · "
                        f"{bang['Lớp'].nunique()} lớp** · môn: " + ", ".join(vnedu_ck.cot_mon(bang).values()))
            if luu.get("so_loi"):
                st.warning(f"⚠️ Lần ghép đó còn **{luu['so_loi']} lỗi** — điểm của các phòng lỗi có thể thiếu.")
        else:
            st.warning("⚠️ **Chưa có điểm đã ghép trong app** — tải danh sách phòng, mã phách, file điểm ở tab **① Dữ "
                       "liệu vào** (app lưu lại, lần sau tự lấy).")
        with st.expander("🔁 Dùng file bảng điểm khác (không bắt buộc)", expanded=False):
            f = st.file_uploader("File 📥 Bảng điểm theo lớp đã xuất từ app (Diem_theo_lop_ma_phach.xlsx)",
                                 type=["xlsx", "xls"], key="ck_bang")
            if f is not None:
                try:
                    bang = vnedu_ck.doc_bang_diem(f.getvalue())
                    st.caption(f"✅ Dùng file **{f.name}**: {len(bang)} học sinh · {bang['Lớp'].nunique()} lớp.")
                except Exception as e:  # noqa: BLE001
                    if vnedu_ck.la_so_diem_vnedu(f.getvalue()):
                        st.error(f"❌ **{f.name} là file sổ điểm vnEdu** — tải file này vào ô **② File sổ điểm vnEdu** bên "
                                 "dưới.")
                    else:
                        st.error(f"Không đọc được bảng điểm: {e}")
    with the_khung():
        section_header("2", "File sổ điểm vnEdu", "Mỗi lớp 1 sheet: STT · Mã học sinh · Họ và tên · ĐĐGtx · ĐĐGgk · "
                       "<b>ĐĐGck</b>… — tải được nhiều file (nhiều môn / khối) một lần.")
        fs = st.file_uploader("File sổ điểm vnEdu (.xls / .xlsx)", type=["xls", "xlsx"], accept_multiple_files=True,
                              key="ck_vnedu")
        ghi_de = st.toggle("Ghi đè nếu ô ĐĐGck đã có điểm khác", value=False, key="ck_ghi_de",
                           help="Mặc định KHÔNG ghi đè: ô ĐĐGck đã có điểm được giữ nguyên và báo ⚠️ để kiểm tra.")
    if not fs:
        return
    if bang is None:
        st.info("Chưa có điểm thi — ghép điểm ở tab **① Dữ liệu vào** trước.")
        return
    kq_all, bc_all = [], []
    for f in fs:
        try:
            r = vnedu_ck.dien_ck(f.getvalue(), bang, ghi_de=ghi_de, ten_file=f.name)
        except Exception as e:  # noqa: BLE001
            st.error(f"❌ {f.name}: {e}")
            continue
        kq_all.append((f.name, r))
        bc = r["bao_cao"].copy()
        bc.insert(0, "File", f.name)
        bc_all.append(bc)
    if not kq_all:
        return
    bc = pd.concat(bc_all, ignore_index=True)
    with the_khung():
        section_header("3", "Kết quả & tải file", "Tải file đã điền rồi <b>nhập (import) lại lên vnEdu</b>.")
        n_ok = int(bc["Kết quả"].str.startswith(("✅", "🔁")).sum())
        n_cb = int(bc["Kết quả"].str.startswith("⚠️").sum())
        n_loi_ = int(bc["Kết quả"].str.startswith("❌").sum())
        n_kt = int(bc["Kết quả"].str.startswith("ℹ️").sum())
        n_dien = sum(x[4] for _, r in kq_all for x in r["sheet"])
        hien_o_so_lieu([("navy", "📄", f"{len(kq_all)} · {sum(len(r['sheet']) for _, r in kq_all)}", "File · lớp", ""),
                        ("mint", "✍️", n_dien, "Ô CK vừa điền", ""), ("sky", "✅", n_ok, "Học sinh có điểm", ""),
                        ("trang", "ℹ️", n_kt, "Không thi môn này", "môn lựa chọn — để trống"),
                        ("yellow", "⚠️", n_cb, "Cần xem", "vắng / chưa có điểm / ô đã có điểm"),
                        ("coral", "❌", n_loi_, "Lỗi", "thiếu môn / thiếu tên")])
        if len(kq_all) > 1:
            import zipfile
            z = io.BytesIO()
            with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
                for ten, r in kq_all:
                    zf.writestr(vnedu_ck.ten_file_ra(ten), r["file"])
            st.download_button("📦 Tải tất cả file đã điền (.zip)", z.getvalue(), "So_diem_da_dien_CK.zip",
                               "application/zip", key="ck_tai_zip", type="primary", on_click="ignore")
        for ten, r in kq_all:
            c1, c2 = st.columns([3, 2], vertical_alignment="center")
            c1.markdown(f"**{html.escape(ten)}** — " + "; ".join(
                f"{lop} ({mon}): **{n_d}/{n_hs}**" for _, lop, mon, n_hs, n_d in r["sheet"]))
            c2.download_button(f"📥 {vnedu_ck.ten_file_ra(ten)}", r["file"], vnedu_ck.ten_file_ra(ten), xlsx,
                               key=f"ck_tai_{ten}", width="stretch", on_click="ignore",
                               type="primary" if len(kq_all) == 1 else "secondary")
            if r["xls"]:
                c1.caption("File gốc .xls → xuất .xlsx (giữ giá trị, ô gộp, định dạng). Nếu vnEdu chỉ nhận .xls: mở bằng "
                           "Excel → Lưu thành → Excel 97-2003 (.xls).")
        loc = st.segmented_control("Xem", ["Cần xem (⚠️ ❌)", "Tất cả"], default="Cần xem (⚠️ ❌)", key="ck_loc")
        xem = bc if loc == "Tất cả" else bc[bc["Kết quả"].str.startswith(("⚠️", "❌"))]
        if xem.empty:
            st.success("✅ Mọi học sinh trong file vnEdu đều đã có điểm CK.")
        else:
            st.dataframe(xem, hide_index=True, width="stretch", height=min(35 * (len(xem) + 1) + 3, 520))
        st.download_button("📥 Tải báo cáo điền điểm (Excel)", _luoi(excel_nhieu_sheet, {"Bao cao": bc}),
                           "Bao_cao_dien_diem_CK.xlsx", xlsx, key="ck_tai_bc", on_click="ignore")


if module == "📅 Xếp Thời Khoá Biểu":
    generate = regenerate = kiem_tra = False
    if LA_ADMIN:
        tab_cfg, tab_data, tab_activities, tab_uu_tien, tab_constraints = st.tabs([
            "① Cấu hình chung",
            "② Tổ / GV / Lớp / Phòng",
            "③ Môn học & phân công",
            "④ Ưu tiên GV",
            "⑤ Xếp lịch & Kết quả",
        ])
        # kết quả hiện ngay bên dưới nút "Xếp thời khoá biểu" (cùng tab)
        tab_result = tab_constraints
    else:
        # người dùng thường: chỉ xem thời khoá biểu đã được công bố
        (tab_result,) = st.tabs(["📅 Thời khoá biểu"])


    if LA_ADMIN:
        # ---------------------------------------------------------------------
        # TAB 1 — Cấu hình chung + giờ học theo khối
        # ---------------------------------------------------------------------
        with tab_cfg:
          _cot_cfg = st.columns([1, 2.2])   # cấu hình bên trái, thời gian biểu bên phải (không bỏ trống)
          with _cot_cfg[0]:
            with the_khung():
                section_header("1", "Cấu hình lịch học",
                               "<ul><li><i>Tên trường, ngày áp dụng và logo được in trên mẫu TKB.</i></li></ul>")

                @st.dialog("🖼️ Logo & ảnh nền (in trên thời khoá biểu)", width="medium")
                def _dlg_logo():
                    st.markdown("- Ảnh **PNG / JPG**, nên là ảnh vuông, nền trong suốt.\n- *Ảnh được thu nhỏ còn 300 px.*")
                    if st.session_state.get("cfg_logo"):
                        st.image(base64.b64decode(st.session_state["cfg_logo"]), width=120)
                    f_logo = st.file_uploader("Chọn ảnh logo", type=["png", "jpg", "jpeg"], key="up_logo",
                                              label_visibility="collapsed")
                    l1, l2 = st.columns(2)
                    if f_logo is not None and l1.button("💾 Dùng ảnh này", type="primary", width="stretch"):
                        from PIL import Image
                        anh = Image.open(f_logo).convert("RGBA")
                        anh.thumbnail((300, 300))
                        b_ = io.BytesIO(); anh.save(b_, format="PNG")
                        st.session_state["cfg_logo"] = base64.b64encode(b_.getvalue()).decode()
                        st.rerun()
                    if st.session_state.get("cfg_logo") and l2.button("🗑️ Bỏ logo", width="stretch"):
                        st.session_state["cfg_logo"] = ""
                        st.rerun()
                    st.markdown("---\n**🏫 Ảnh nền mờ** *(in chìm dưới bảng thời khoá biểu)*")
                    st.session_state["cfg_in_nen"] = st.toggle(
                        "In ảnh nền", value=bool(st.session_state.get("cfg_in_nen", True)), key="tg_in_nen")
                    if st.session_state["cfg_in_nen"]:
                        _nen = anh_nen_in()
                        if _nen:
                            st.image(_nen, width=260, caption="Ảnh tải lên" if st.session_state.get("cfg_nen")
                                     else "Ảnh trường (mặc định)")
                        f_nen = st.file_uploader("Đổi ảnh nền", type=["png", "jpg", "jpeg"], key="up_nen")
                        n1, n2 = st.columns(2)
                        if f_nen is not None and n1.button("💾 Dùng ảnh nền này", type="primary", width="stretch"):
                            from PIL import Image
                            anh = Image.open(f_nen).convert("RGB")
                            anh.thumbnail((1800, 1800))
                            b_ = io.BytesIO(); anh.save(b_, format="JPEG", quality=78)
                            st.session_state["cfg_nen"] = base64.b64encode(b_.getvalue()).decode()
                            st.rerun()
                        if st.session_state.get("cfg_nen") and n2.button("↩️ Ảnh trường mặc định", width="stretch"):
                            st.session_state["cfg_nen"] = ""
                            st.rerun()

                o_ch = None
                c1, c2 = st.columns(2)
                with c1:
                    num_days = st.selectbox("Số ngày học/tuần", [5, 6], key="cfg_num_days")
                with c2:
                    periods_per_day = st.number_input(
                        "Số tiết/ngày tối đa", min_value=1, max_value=15,
                        help="Số tiết của ngày học DÀI NHẤT trong tuần (tính trên toàn trường). "
                             "Nếu 1 số khối có ít tiết hơn vào 1 số ngày, khai báo ở mục '2. Thời gian "
                             "biểu theo từng khối, từng ngày' bên dưới — không cần đổi số này xuống thấp.",
                        key="cfg_periods_per_day",
                    )
                c3, c3b = st.columns(2)
                with c3:
                    # số tiết buổi sáng không được vượt số tiết/ngày vừa chọn
                    st.session_state.cfg_morning_count = min(
                        int(st.session_state.cfg_morning_count), int(periods_per_day)
                    )
                    morning_count = st.number_input(
                        "Số tiết buổi sáng", min_value=1, help="Các tiết còn lại là buổi chiều.",
                        max_value=int(periods_per_day),
                        key="cfg_morning_count",
                    )
                max_seconds = c3b.number_input(
                    "Thời gian giải tối đa (giây)", 5, 300, step=5, key="cfg_max_seconds",
                    help="Bộ xếp lịch dừng sau thời gian này và lấy phương án tốt nhất đã tìm được.")
                school_name = st.text_input(
                    "Tên trường (in trên mẫu TKB)",
                    key="cfg_school_name",
                )
                st.session_state.tuan_bat_dau = st.date_input(
                    "📆 Ngày bắt đầu áp dụng (Thứ 2 tuần đầu)",
                    value=st.session_state.tuan_bat_dau,
                    help="Ngày này vừa là mốc TKB bắt đầu có hiệu lực, vừa dùng để hiện ngày thực tế "
                         "(VD 'Thứ 2 (08/09)') trên thời khoá biểu, phòng thi và phân công dạy thay.",
                )
                _ms, _ps = int(morning_count), int(periods_per_day)
                st.markdown(
                    f"<div class='tom-tat-ch'><div><span>☀ Buổi sáng</span><b>Tiết 1–{_ms}</b></div>"
                    f"<div><span>☾ Buổi chiều</span><b>{'Tiết ' + str(_ms + 1) + '–' + str(_ps) if _ps > _ms else 'Không'}</b></div>"
                    f"<div><span>Tối đa / tuần</span><b>{_ps * int(num_days)} tiết</b></div></div>",
                    unsafe_allow_html=True)
                with st.container(key="cc_logo", horizontal=True, vertical_alignment="center", border=True, wrap=False):
                    if st.session_state.get("cfg_logo"):
                        st.image(base64.b64decode(st.session_state["cfg_logo"]), width=52)
                    else:
                        st.markdown("<div class='logo-trong'>🏫</div>", unsafe_allow_html=True)
                    st.markdown("<div class='logo-chu'><b>Logo trên mẫu TKB</b><br/>"
                                + ("Đã tải logo của trường" if st.session_state.get("cfg_logo")
                                   else "<i>Chưa có — đang dùng biểu tượng mặc định</i>") + "</div>",
                                unsafe_allow_html=True)
                    if st.button("🖼️ Đổi…", key="mo_logo", width="content",
                                 help="Tải logo trường (PNG/JPG) để in trên mẫu TKB."):
                        _dlg_logo()

          with _cot_cfg[1]:

            with the_khung():
                o_tg = dau_muc(
                    "2", "Thời gian biểu theo từng khối",
                    "<ul><li>Mỗi khối, mỗi ngày học những tiết nào, giờ nào. <i>Khối chưa khai báo = học đủ các tiết.</i></li>"
                    f"<li>Buổi chiều đánh số tiếp buổi sáng: tiết {int(morning_count) + 1} là tiết 1 buổi chiều.</li>"
                    "<li>Giờ riêng: cột Khối ghi <b>khối + phân hệ</b> (VD <i>6 ESL</i>) hoặc <b>tên lớp</b> (VD <i>6.1</i>).</li></ul>", so_nut=4, khoa="tgb",
                )
                st.session_state.grade_times = chuan_hoa_bang_gio(st.session_state.grade_times)

                grades_known = sorted({
                    int(g) for g in pd.to_numeric(st.session_state.classes["Khối"], errors="coerce").dropna()
                }) or list(range(1, 13))
                _lop_ph = chuan_hoa_bang_lop(st.session_state.classes)
                grades_known += sorted({   # nhóm giờ theo phân hệ, VD '6 ESL' (khối có lớp ESL)
                    f"{int(k)} ESL" for k, p_ in zip(pd.to_numeric(_lop_ph["Khối"], errors="coerce"), _lop_ph["Phân hệ"])
                    if p_ == "ESL" and pd.notna(k)
                })
                thu_hien_co = DAY_OPTIONS[:int(num_days)]
                so_tiet_chieu_toi_da = max(int(periods_per_day) - int(morning_count), 0)

                @st.dialog("⚡ Tạo nhanh thời gian biểu", width="large")
                def _dlg_tao_tgb():
                    with st.form("form_tao_gio_hoc"):
                        g1, g2 = st.columns(2)
                        with g1:
                            tg_khoi = st.multiselect("Khối / nhóm giờ học áp dụng", grades_known,
                                                     default=grades_known[:1], format_func=ten_khoa_khoi)
                        with g2:
                            tg_thu = st.multiselect(
                                "Ngày áp dụng", [THU_TAT_CA] + thu_hien_co, default=[THU_TAT_CA],
                                help="Chọn 'Tất cả các ngày' để dùng chung cho cả tuần, hoặc chọn từng ngày "
                                     "cụ thể để cấu hình riêng.",
                            )
                        g3, g4, g5, g6 = st.columns(4)
                        with g3:
                            tg_so_sang = st.number_input(
                                "Số tiết buổi sáng", 0, int(morning_count), int(morning_count), step=1)
                        with g4:
                            tg_gio_sang = st.time_input("Giờ vào học buổi sáng", time(7, 0), step=300)
                        with g5:
                            tg_so_chieu = st.number_input(
                                "Số tiết buổi chiều", 0, so_tiet_chieu_toi_da, so_tiet_chieu_toi_da, step=1)
                        with g6:
                            tg_gio_chieu = st.time_input("Giờ vào học buổi chiều", time(13, 30), step=300)
                        g7, g8, g9, g10 = st.columns(4)
                        with g7:
                            tg_thoi_luong = st.number_input("Thời lượng 1 tiết (phút)", 20, 120, 45, step=5)
                        with g8:
                            tg_nghi = st.number_input("Nghỉ giữa 2 tiết (phút)", 0, 60, 5, step=5)
                        with g9:
                            tg_ra_choi_sau = st.number_input(
                                "Ra chơi sau tiết thứ (của mỗi buổi)", 0, 10, 2, step=1,
                                help="Để 0 nếu không có giờ ra chơi dài.")
                        with g10:
                            tg_ra_choi = st.number_input("Thời gian ra chơi (phút)", 0, 60, 20, step=5)
                        tao_btn = st.form_submit_button(
                            "⚡ Tạo / ghi đè thời gian biểu cho các khối & ngày đã chọn",
                            type="primary", width="stretch",
                        )
                    if tao_btn:
                        if not tg_khoi or not tg_thu:
                            st.error("Chọn ít nhất 1 khối và 1 ngày.")
                        else:
                            moi = tao_bang_gio_tu_dong(
                                tg_khoi, tg_thu, int(tg_so_sang), tg_gio_sang, int(tg_so_chieu), tg_gio_chieu,
                                tiet_dau_chieu=int(morning_count) + 1, thoi_luong=int(tg_thoi_luong),
                                nghi_giua_tiet=int(tg_nghi), ra_choi_sau=int(tg_ra_choi_sau),
                                ra_choi_phut=int(tg_ra_choi),
                            )
                            cu = st.session_state.grade_times
                            khoi_cu = cu["Khối"].map(khoa_khoi)
                            giu_lai = cu[~(khoi_cu.isin(tg_khoi) & cu["Thứ"].isin(tg_thu))]
                            st.session_state.grade_times = pd.concat(
                                [giu_lai, pd.DataFrame(moi, columns=GRADE_TIME_COLUMNS)], ignore_index=True,
                            ).sort_values(
                                ["Khối", "Thứ", "Tiết"],
                                key=lambda col: col.map(
                                    lambda v: ([THU_TAT_CA] + DAY_OPTIONS).index(v)
                                    if v in ([THU_TAT_CA] + DAY_OPTIONS) else 99
                                ) if col.name == "Thứ" else (
                                    col.map(lambda v: _thu_tu_khoa(khoa_khoi(v)) if khoa_khoi(v) is not None
                                            else (2, 0, "")) if col.name == "Khối"
                                    else pd.to_numeric(col, errors="coerce")),
                            ).reset_index(drop=True)
                            st.session_state.pop("editor_grade_times", None)
                            st.rerun()
                @st.dialog("✏️ Sửa thời gian biểu (bảng chi tiết)", width="large")
                def _dlg_sua_tgb():
                    st.markdown("- **Thứ** = *Tất cả các ngày* dùng chung cả tuần; dòng của ngày cụ thể được ưu tiên.\n"
                                "- **Tiết = 0**: khối nghỉ cả ngày hôm đó.")
                    moi_tg = bang_nhap(
                    st.session_state.grade_times, num_rows="dynamic", width="stretch",
                    key="editor_grade_times",
                    column_config={
                        "Khối": st.column_config.TextColumn(
                            required=True,
                            help="Số khối (VD 10) — mọi lớp của khối; KHỐI + PHÂN HỆ (VD 6 ESL) — các lớp ESL của khối; TÊN LỚP (VD 6.1) — chỉ lớp đó."),
                        "Thứ": st.column_config.SelectboxColumn(
                            options=[THU_TAT_CA] + DAY_OPTIONS, required=True,
                            help="'Tất cả các ngày' = dùng chung cả tuần; dòng của ngày cụ thể được ưu tiên.",
                        ),
                        "Tiết": st.column_config.NumberColumn(
                            min_value=0, max_value=15, step=1, required=True,
                            help="Số thứ tự tiết trong ngày. Nhập 0 nếu khối đó NGHỈ cả ngày hôm đó.",
                        ),
                        "Giờ bắt đầu": st.column_config.TextColumn(help="Định dạng HH:MM, VD 07:15"),
                        "Giờ kết thúc": st.column_config.TextColumn(help="Định dạng HH:MM, VD 08:00"),
                    },
                    )
                    if moi_tg is not st.session_state.grade_times:
                        st.session_state.grade_times = moi_tg
                        st.rerun()

                q1, q2, q3, q4 = o_tg
                if q1.button("⚡ Tạo nhanh…", key="mo_tao_tgb", width="stretch",
                             help="Sinh giờ học cho nhiều khối / nhiều ngày một lần."):
                    _dlg_tao_tgb()
                if q2.button("✏️ Sửa bảng…", key="mo_sua_tgb", width="stretch"):
                    _dlg_sua_tgb()
                excel_io_row("grade_times", "Thoi_gian_bieu", transform=chuan_hoa_bang_gio, cot=(q3, q4))

                # Xem lại dạng lưới cho từng khối: dòng = Tiết, cột = Thứ
                lich_xem, loi_xem = lich_hoc_theo_khoi_ngay(
                    st.session_state.grade_times, list(range(1, int(num_days) + 1))
                )
                for e in loi_xem:
                    st.warning(e)
                nhom_tgb = nhom_thoi_gian_bieu(lich_xem, list(range(1, int(num_days) + 1)))
                if nhom_tgb:
                    tab_tg = st.tabs([n["nhan"] for n in nhom_tgb])
                    for tab, n in zip(tab_tg, nhom_tgb):
                        with tab:
                            st.markdown(bang_tgb_mau_html(n, int(morning_count), list(range(1, int(num_days) + 1))),
                                        unsafe_allow_html=True)

        # ---------------------------------------------------------------------
        # TAB 2 — Tổ chuyên môn / Giáo viên / Lớp học / Phòng đặc biệt
        # ---------------------------------------------------------------------
        with tab_data:
            _cot_dl = st.columns([1.2, 1])   # Lớp bên trái, Tổ + Phòng bên phải
            with _cot_dl[0]:
                with the_khung():
                    o_lop = dau_muc(
                        "1", "Lớp học",
                        "<ul><li><b>Nhóm thứ tự</b>: GV dạy nhiều nhóm thì dạy nhóm số nhỏ trước trong ngày. "
                        "<i>Không cần thì để tất cả = 1.</i></li>"
                        "<li><b>Phân hệ</b>: <b>IEP</b> hoặc <b>ESL</b>. Lớp ESL dùng giờ của dòng <i>“6 ESL”</i> (khối + ESL) ở Thời gian biểu nếu có.</li></ul>", so_nut=3, khoa="lop", hep=True)
                    excel_io_row("classes", "Lop_hoc", transform=chuan_hoa_bang_lop, cot=o_lop[:2])
                    with o_lop[2]:
                        khung_nguon_hoc_sinh("nguon_hs_lop")
                    st.session_state.classes = chuan_hoa_bang_lop(st.session_state.classes)
                    st.session_state.classes = bang_nhap(
                        st.session_state.classes, num_rows="dynamic", width="stretch",
                        key="editor_classes", height=470,
                        column_config={
                            "Tên lớp": st.column_config.TextColumn(required=True),
                            "Khối": st.column_config.NumberColumn(min_value=1, max_value=12, step=1, required=True),
                            "Nhóm thứ tự": st.column_config.NumberColumn(min_value=0, max_value=9, step=1, required=True),
                            "Phân hệ": st.column_config.SelectboxColumn(
                                options=PHAN_HE, required=True, width=90,
                                help="IEP hoặc ESL. Giờ học lớp ESL: dòng 'khối + ESL' (VD 6 ESL) ở Thời gian biểu; "
                                     "chưa khai báo thì theo giờ của khối."),
                        },
                    )
                class_names = [c for c in st.session_state.classes["Tên lớp"].dropna().tolist() if c.strip()]
            with _cot_dl[1]:
                with the_khung():
                    excel_io_row("departments", "To_chuyen_mon", cot=dau_muc("2", "Tổ chuyên môn", khoa="to", hep=True))
                    st.session_state.departments = bang_nhap(
                        st.session_state.departments, num_rows="dynamic", width="stretch",
                        key="editor_departments",
                        column_config={"Tên tổ": st.column_config.TextColumn(required=True)},
                    )
                dept_names = [d for d in st.session_state.departments["Tên tổ"].dropna().tolist() if d.strip()]
                with the_khung():
                    o_ph = dau_muc(
                        "3", "Phòng đặc biệt (không bắt buộc)",
                        "<ul><li>Chỉ khai báo phòng có giới hạn, VD <i>1 phòng máy → không xếp 2 lớp Tin cùng lúc</i>.</li></ul>", khoa="phong", hep=True)
                    excel_io_row("rooms", "Phong_dac_biet", cot=o_ph)
                    st.session_state.rooms = bang_nhap(
                        st.session_state.rooms, num_rows="dynamic", width="stretch",
                        key="editor_rooms",
                        column_config={
                            "Tên phòng": st.column_config.TextColumn(),
                            "Loại phòng": st.column_config.TextColumn(help="Mã loại phòng, VD: computer_lab"),
                            "Số phòng cùng loại": st.column_config.NumberColumn(min_value=1, step=1),
                        },
                    )
                room_types = [r for r in st.session_state.rooms["Loại phòng"].dropna().tolist() if r.strip()]
            with the_khung():
                o_gv = dau_muc(
                    "4", "Giáo viên",
                    "<ul><li><b>Email</b>: email trường — GV đăng nhập, xem lịch của mình.</li>"
                    "<li><b>Lớp chủ nhiệm</b>: GV xem thêm TKB lớp này. <b>Quyền</b>: <i>có hiệu lực sau khi 📢 Công bố</i>.</li></ul>", khoa="gv")
                excel_io_row("teachers", "Giao_vien", transform=chuan_hoa_bang_gv, cot=o_gv)
                st.session_state.teachers = bang_nhap(
                    st.session_state.teachers, num_rows="dynamic", width="stretch",
                    key="editor_teachers",
                    column_config={
                        "Tên giáo viên": st.column_config.TextColumn(required=True),
                        "Tổ chuyên môn": st.column_config.SelectboxColumn(options=[""] + dept_names),
                        "Email": st.column_config.TextColumn(
                            help="Email trường của GV — dùng để đăng nhập và xem 'Lịch của tôi'."),
                        "Lớp chủ nhiệm": st.column_config.SelectboxColumn(options=[""] + class_names),
                        "Quyền": st.column_config.SelectboxColumn(
                            options=["user", "tkb", "thi", "admin"], required=True,
                            help="user = giáo viên, chỉ xem lịch của mình · tkb = quản lý TKB & dạy thay · thi = quản lý "
                                 "phòng thi · admin = toàn quyền (có hiệu lực sau khi 📢 Công bố)."),
                    },
                )
            teacher_names = [t for t in st.session_state.teachers["Tên giáo viên"].dropna().tolist() if t.strip()]

        # ---------------------------------------------------------------------
        # TAB 3 — Môn học / phân công giảng dạy (Activities)
        # ---------------------------------------------------------------------
        with tab_activities:
            dong_bo_phan_cong()
            ss_ = st.session_state
            ds_mon = [m for m in ss_.so_tiet["Môn"].map(_chuoi_o) if m]
            lop_cot = [c for c in ss_.so_tiet.columns if c != "Môn"]

            # ---------- A. Số tiết từng môn ----------
            with the_khung():
                o_so = dau_muc(
                    "5", "Số tiết từng môn theo lớp",
                    "<ul><li>Mỗi dòng 1 môn, mỗi cột 1 lớp; ô = <b>số tiết/tuần</b>. Ô trống = lớp không học môn đó.</li>"
                    "<li><i>Điền nhanh cho cả khối</i> bằng nút ⚡; dòng <b>TỔNG</b> cuối bảng tự cộng.</li></ul>",
                    so_nut=3, khoa="sotiet")
                t_lop, t_khoi = st.tabs(["✏️ Theo lớp", "📊 Theo khối"])
                with t_lop:
                    b1, b2, b3 = o_so

                    @st.dialog("⚡ Điền nhanh số tiết cho cả khối", width="medium")
                    def _dlg_dien_khoi():
                        st.markdown("- *Chọn môn (hoặc gõ môn mới), khối và số tiết — áp dụng cho mọi lớp của khối.*")
                        mon = st.selectbox("Môn", ds_mon, index=None, accept_new_options=True,
                                           placeholder="Chọn hoặc gõ tên môn…", key="dk_mon")
                        cc1, cc2 = st.columns(2)
                        khoi_co = sorted({k for k in (pcg.khoi_cua(l) for l in lop_cot) if k})
                        khoi = cc1.selectbox("Khối", khoi_co, key="dk_khoi")
                        n = cc2.number_input("Số tiết/tuần (0 = xoá)", 0, 20, 2, key="dk_n")
                        if st.button("⚡ Điền", type="primary", width="stretch", disabled=not (mon and khoi)):
                            ss_.so_tiet = pcg.dien_theo_khoi(ss_.so_tiet, str(mon).strip(), int(khoi), int(n))
                            ss_.pop("editor_so_tiet", None)
                            st.rerun()

                    if b1.button("⚡ Điền theo khối…", key="mo_dien_khoi", width="stretch"):
                        _dlg_dien_khoi()
                    excel_io_row("so_tiet", "So_tiet_mon", cot=(b2, b3))
                    cfg_so = {"Môn": st.column_config.TextColumn("Môn", required=True, pinned=True, width=170)}
                    cfg_so.update({l: st.column_config.TextColumn(l, width=52, validate=r"^\s*\d{0,2}\s*$",
                                                                  help=f"Số tiết/tuần của lớp {l}")
                                   for l in lop_cot})
                    hien_so = _so_sang_chu(ss_.so_tiet, lop_cot)
                    tong = pcg.tong_theo_lop(ss_.so_tiet)   # dòng TỔNG cuối bảng (như hàm SUM), tự tính lại khi lưu
                    hien_so = pd.concat([hien_so, pd.DataFrame([{"Môn": DONG_TONG, **{l: str(int(tong.get(l, 0)))
                                                                                    for l in lop_cot}}])],
                                        ignore_index=True)
                    moi_so = bang_nhap(hien_so, num_rows="dynamic", width="stretch", key="editor_so_tiet",
                                       column_config=cfg_so)
                    if moi_so is not hien_so:
                        moi_so = moi_so[moi_so["Môn"].map(_chuoi_o) != DONG_TONG]
                        ss_.so_tiet = pcg.can_lop(moi_so, lop_cot)
                        dong_bo_phan_cong()
                with t_khoi:
                    st.dataframe(pcg.theo_khoi(ss_.so_tiet), hide_index=True, width="stretch",
                                 height=min(32 * (len(ss_.so_tiet) + 2) + 10, 720))
                    st.caption("*a–b: các lớp trong khối có số tiết khác nhau.*")

            # ---------- B. Phân công giảng dạy ----------
            with the_khung():
                o_pc = dau_muc(
                    "6", "Phân công giảng dạy của giáo viên",
                    "<ul><li>Mỗi dòng: <b>giáo viên</b> dạy <b>môn</b> cho các <b>lớp</b> (cách nhau dấu phẩy).</li>"
                    "<li><b>Số tiết</b> để trống = dạy trọn môn theo bảng trên; chỉ điền khi nhiều GV chia nhau 1 môn.</li>"
                    "<li><b>Học chung</b> ✔ = các lớp học cùng giờ như 1 nhóm (môn lựa chọn, CLB, năng khiếu).</li>"
                    "<li><i>📌 Cố định tiết: giữ giờ cho môn lựa chọn, CLB, sinh hoạt · ⚙️ Nâng cao: GV phụ, loại phòng, mã đồng bộ.</i></li></ul>",
                    so_nut=4, khoa="pc")
                excel_io_row("phan_cong", "Phan_cong_GV", cot=o_pc[:2])
                with o_pc[2]:
                    khung_co_dinh_tiet()

                @st.dialog("⚙️ Danh sách hoạt động sẽ xếp lịch (nâng cao)", width="large")
                def _dlg_hoat_dong():
                    st.markdown("- *Tự sinh từ 2 bảng Số tiết + Phân công — chỉ sửa được 4 cột cuối.*\n"
                                "- **Mã đồng bộ**: các dòng cùng mã luôn học cùng giờ.")
                    t1, t2, _ = st.columns([1.1, 1.1, 4])
                    excel_io_row("activities", "Hoat_dong", cot=(t1, t2), sau_nhap=lambda d: (
                        ss_.__setitem__("phan_cong", None), ss_.__setitem__("so_tiet", None)))
                    khoa_cot = ["Tên hoạt động", "Môn", "Số tiết/tuần", "Lớp", "GV chính"]
                    moi = bang_nhap(
                        ss_.activities, num_rows="fixed", width="stretch", key="editor_activities",
                        column_config={
                            **{c: st.column_config.TextColumn(c, disabled=True) for c in khoa_cot},
                            "Số tiết/tuần": st.column_config.NumberColumn(disabled=True),
                            "GV phụ (đồng giảng)": st.column_config.SelectboxColumn(
                                options=teacher_names + sorted({g for g in ss_.activities.get(
                                    "GV phụ (đồng giảng)", pd.Series(dtype=str)).fillna("").astype(str)
                                    if ";" in g} - set(teacher_names))),
                            "Loại phòng cần": st.column_config.SelectboxColumn(options=room_types),
                            "Mã đồng bộ (CLB/tự chọn)": st.column_config.TextColumn(),
                            COT_CO_DINH: st.column_config.TextColumn(help="VD T2:1, T4:3 = Thứ 2 tiết 1, Thứ 4 tiết 3."),
                        })
                    if moi is not ss_.activities:
                        ss_.activities = moi
                        st.rerun()

                if o_pc[3].button("⚙️ Nâng cao…", key="mo_hoat_dong", width="stretch",
                                  help=f"Danh sách {len(ss_.activities)} hoạt động sẽ xếp lịch: GV phụ, loại phòng, mã đồng bộ."):
                    _dlg_hoat_dong()
                n_truoc = len(ss_.phan_cong)
                _thu_tu_gv = [str(x) for x in ss_.teachers.get("Tên giáo viên", pd.Series(dtype=str)).dropna()]
                _gon = pcg.gon_phan_cong(ss_.phan_cong, _thu_tu_gv)
                _can_gon = not _gon.map(str).equals(pcg.chuan_pc(ss_.phan_cong).reset_index(drop=True).map(str))
                g1, g2 = st.columns([1.3, 4], vertical_alignment="center")
                if g1.button("🔃 Sắp xếp & gộp dòng", key="pc_gon", width="stretch", disabled=not _can_gon,
                             help="Sắp theo giáo viên (thứ tự bảng Giáo viên) → môn → lớp; gộp các dòng cùng GV + môn "
                                  "dạy trọn môn thành 1 dòng nhiều lớp (VD Tiếng anh: 6.1, 7.1, 12C5). Không đổi kết quả xếp."):
                    ss_.phan_cong = _gon
                    ss_.pop("editor_phan_cong", None)
                    dong_bo_phan_cong()
                    st.toast(f"Đã sắp xếp: {n_truoc} → {len(_gon)} dòng", icon="🔃")
                    st.rerun()
                g2.caption(f"{n_truoc} dòng · " + ("bảng đã gọn." if not _can_gon else
                           f"bấm 🔃 để sắp theo giáo viên và gộp còn {len(_gon)} dòng."))
                hien_pc = _so_sang_chu(ss_.phan_cong, ["Số tiết"])
                hien_pc = hien_pc[[c for c in ["Giáo viên", "Môn", "Lớp", "Số tiết", "Học chung", "Môn cụ thể", "Phòng"]
                                   if c in hien_pc.columns] + [c for c in hien_pc.columns if c not in pcg.COT_PC]]
                moi_pc = bang_nhap(
                    hien_pc, num_rows="dynamic", width="stretch", key="editor_phan_cong",
                    column_config={
                        "Giáo viên": st.column_config.SelectboxColumn(
                            options=teacher_names + sorted({g for g in ss_.phan_cong["Giáo viên"].astype(str)
                                                            if ";" in g} - set(teacher_names)), required=True, width=220,
                            pinned=True, help="Nhiều GV cùng dạy: ghi 'GV chính; GV 2; ...' (nhập qua Excel)."),
                        "Môn": st.column_config.SelectboxColumn(options=ds_mon, required=True, width=170),
                        "Môn cụ thể": st.column_config.TextColumn(
                            width=110, help="Môn GV dạy trong khung chạy lớp — VD Môn LC 1 → Vật lí. "
                                            "Để trống với môn thường."),
                        "Lớp": st.column_config.TextColumn(required=True, width="large", help="VD: 10A1, 10A2, 10A3"),
                        "Số tiết": st.column_config.TextColumn(width=64, validate=r"^\s*\d{0,2}\s*$",
                                                               help="Để trống = trọn số tiết của môn ở lớp đó."),
                        "Học chung": st.column_config.CheckboxColumn(width=82,
                                                                     help="Các lớp học cùng giờ như 1 nhóm."),
                        "Phòng": st.column_config.SelectboxColumn(
                            options=ds_phong_hoc(), width=120,
                            help="Phòng cố định cho dòng này (VD Phòng máy 1). Khai báo phòng ở mục Phòng đặc biệt."),
                    })
                if moi_pc is not hien_pc:
                    ss_.phan_cong = pcg.chuan_pc(moi_pc)
                    dong_bo_phan_cong()
                cb = ss_.get("_pc_canh_bao") or []
                hd_ = ss_.activities
                tiet_gv = (hd_.assign(n=pd.to_numeric(hd_["Số tiết/tuần"], errors="coerce").fillna(0),
                                      gv=[[_chuoi_o(c)] + pcg.tach_gv(_chuoi_o(f)) for c, f in
                                          zip(hd_["GV chính"], hd_.get("GV phụ (đồng giảng)", [""] * len(hd_)))])
                           .explode("gv").query("gv != ''").groupby("gv")["n"].sum().astype(int)
                           .sort_values(ascending=False) if not hd_.empty else pd.Series(dtype=int))
                k_ = st.container(horizontal=True, vertical_alignment="center", gap="small")
                k1 = k2 = k_
                with k1.popover(f"👩‍🏫 Tổng tiết từng giáo viên ({len(tiet_gv)} GV)", width="content"):
                    st.dataframe(tiet_gv.rename("Tiết/tuần").rename_axis("Giáo viên").reset_index(),
                                 hide_index=True, width="stretch", height=min(35 * len(tiet_gv) + 40, 520))
                bang_lop = pcg.bang_theo_lop(hd_, ss_.phan_cong)
                if not bang_lop.empty:
                    @st.dialog("🏫 Phân công theo lớp", width="large")
                    def _dlg_theo_lop():
                        st.markdown("*Mỗi dòng 1 lớp, mỗi cột 1 môn — ô là giáo viên dạy (môn chạy lớp ghi 'Môn cụ thể: GV'). "
                                    "Ô trống = lớp chưa có GV môn đó. Kéo ngang / dọc để xem hết.*")
                        loc = st.multiselect("Chỉ xem các lớp (để trống = tất cả)", bang_lop["Lớp"].tolist(), key="pc_lop_xem")
                        b_ = bang_lop[bang_lop["Lớp"].isin(loc)] if loc else bang_lop
                        b_ = b_.loc[:, ["Lớp"] + [c for c in b_.columns[1:] if (b_[c] != "").any()]]
                        # ô phân môn (môn chạy lớp: 'Hóa học: GV') -> mỗi phân môn 1 dòng; ô thường -> tên nối tiếp
                        o_ = lambda v: ("<br>" if ": " in str(v) else "; ").join(   # noqa: E731
                            (f"<b>{html.escape(x.split(': ', 1)[0])}</b>: {html.escape(x.split(': ', 1)[1])}"
                             if ": " in x else html.escape(x)) for x in str(v).split(" · ") if x)
                        def _rong(c):   # cột nhiều GV (học chung) rộng hơn -> tối đa ~2 dòng, hàng không bị cao
                            phan = any(": " in str(v) for v in b_[c])   # cột phân môn: mỗi phân môn 1 dòng
                            n = max([len(str(c))] + [len(x) if phan else len(str(v)) // 2
                                                     for v in b_[c] for x in str(v).split(" · ")])
                            return max(110, min(560, int(n * 7.4) + 20))
                        dau = "".join(f"<th style='min-width:{_rong(c) if j else 56}px;max-width:{_rong(c) if j else 70}px'>"
                                      f"{html.escape(str(c))}</th>" for j, c in enumerate(b_.columns))
                        than = "".join("<tr>" + "".join((f"<th>{html.escape(str(v))}</th>" if j == 0 else f"<td>{o_(v)}</td>")
                                                        for j, v in enumerate(r)) + "</tr>" for r in b_.itertuples(index=False))
                        st.html(
                            "<style>.pcl{max-height:68vh;overflow:auto;border:1px solid #dbe4ef;border-radius:8px}"
                            ".pcl table{border-collapse:separate;border-spacing:0;font-size:13px!important;line-height:1.35;"
                            "height:auto!important;width:max-content;margin:0}"
                            ".pcl tr{height:auto!important}"
                            ".pcl th,.pcl td{border-bottom:1px solid #e5ecf4;border-right:1px solid #e5ecf4;padding:6px 8px;"
                            "vertical-align:top;text-align:left;white-space:normal;height:auto!important;"
                            "font-size:13px!important}"
                            ".pcl thead th{position:sticky;top:0;background:#eef4fb;z-index:2;font-weight:600}"
                            ".pcl tbody th{position:sticky;left:0;background:#f7fafd;min-width:56px;z-index:1;font-weight:600}"
                            ".pcl thead th:first-child{left:0;z-index:3;min-width:56px}"
                            ".pcl tbody tr:nth-child(even) td{background:#fbfdff}</style>"
                            f"<div class='pcl'><table><thead><tr>{dau}</tr></thead><tbody>{than}</tbody></table></div>")
                        st.download_button("📥 Tải Excel phân công theo lớp", excel_nhieu_sheet({"Theo_lop": b_}),
                                           "phan_cong_theo_lop.xlsx", width="stretch", on_click="ignore",
                                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    if k1.button(f"🏫 Xem phân công theo lớp ({len(bang_lop)} lớp)", key="mo_pc_lop"):
                        _dlg_theo_lop()
                bang_lc = mon_lua_chon_theo_lop(ss_.phan_cong)
                if not bang_lc.empty:
                    with k1.popover(f"📚 Môn lựa chọn theo lớp ({len(bang_lc)} lớp)", width="content"):
                        st.markdown("*Mỗi ô: các môn cụ thể lớp học trong khung — lấy từ cột Lớp của các dòng có Môn cụ thể.*")
                        st.dataframe(bang_lc, hide_index=True, width="stretch",
                                     height=min(35 * len(bang_lc) + 40, 520))
                if cb:
                    with k2.popover(f"⚠️ {len(cb)} điểm cần kiểm tra", width="content"):
                        st.markdown("\n".join(f"- {html.escape(x)}" for x in cb[:200]))
                else:
                    k2.markdown("<span style='color:#16A34A;font-weight:600;font-size:.84rem'>✅ Phân công khớp bảng số tiết</span>",
                                unsafe_allow_html=True)

        # ---------------------------------------------------------------------
        # TAB 4 — Ưu tiên giáo viên
        # ---------------------------------------------------------------------
        with tab_uu_tien:
            with the_khung():
                o_ut = dau_muc(
                    "⭐", "Ưu tiên xếp lịch giáo viên",
                    "<ul><li><b>Không dạy</b>: ô GV bận — <b>bắt buộc</b> tránh.</li>"
                    "<li><b>Muốn dạy</b>, <b>Dạy gọn</b> (dồn vào ít buổi): <i>đáp ứng hết mức có thể, "
                    "thứ tự 1 được ưu tiên nhất.</i></li>"
                    "<li>Cách ghi: <code>T2</code> (cả ngày) · <code>T3 chiều</code> · <code>T5:1-3</code> (tiết 1–3) · "
                    "<code>sáng</code> (mọi ngày) — cách nhau bằng dấu <code>;</code>. Tiết chiều đánh số tiếp "
                    "buổi sáng (VD tiết 6 = tiết 1 chiều).</li></ul>", so_nut=2, khoa="uu_tien")
                excel_io_row("uu_tien_gv", "Uu_tien_GV", cot=o_ut[:2])
                ss_ = st.session_state
                ut = ss_.uu_tien_gv.copy()
                for c_ in COT_UU_TIEN:
                    if c_ not in ut.columns:
                        ut[c_] = False if c_ == "Dạy gọn" else ""
                ut["Dạy gọn"] = ut["Dạy gọn"].map(lambda v: str(v).strip().lower() in ("true", "1", "x", "có", "yes"))
                hien_ut = _so_sang_chu(ut[COT_UU_TIEN], ["Thứ tự ưu tiên"])
                for c_ in ("Giáo viên", "Không dạy", "Muốn dạy"):
                    hien_ut[c_] = hien_ut[c_].map(_chuoi_o)
                moi_ut = bang_nhap(
                    hien_ut, num_rows="dynamic", width="stretch", key="editor_uu_tien",
                    column_config={
                        "Giáo viên": st.column_config.SelectboxColumn(options=teacher_names, required=True),
                        "Thứ tự ưu tiên": st.column_config.TextColumn(width=110, validate=r"^\s*\d{0,2}\s*$",
                                                                     help="1 = ưu tiên nhất; để trống = 1."),
                        "Không dạy": st.column_config.TextColumn(help="Bắt buộc tránh. VD: T2; T6 chiều; T4:1-2"),
                        "Muốn dạy": st.column_config.TextColumn(help="Ưu tiên xếp vào đây. VD: sáng hoặc T3; T5"),
                        "Dạy gọn": st.column_config.CheckboxColumn(width=80, help="Dồn tiết vào ít buổi / ít ngày."),
                    })
                if moi_ut is not hien_ut:
                    ss_.uu_tien_gv = moi_ut
                ss_.ut_xep_truoc = st.toggle(
                    "Xếp GV ưu tiên TRƯỚC (2 bước)", value=bool(ss_.ut_xep_truoc),
                    help="Bước 1: xếp toàn trường nhưng chỉ tối ưu lịch của GV trong bảng này; giữ cố định các tiết của họ. "
                         "Bước 2: xếp các GV còn lại vào chỗ trống. Mỗi bước dùng 1/2 thời gian giải.")
                _d = list(range(1, int(ss_.get("cfg_num_days", 5)) + 1))
                _p = list(range(1, int(ss_.get("cfg_periods_per_day", 10)) + 1))
                _loi = []
                for _, r_ in ss_.uu_tien_gv.iterrows():
                    for c_ in ("Không dạy", "Muốn dạy"):
                        try:
                            doc_o_lich(r_.get(c_), _d, _p, int(ss_.get("cfg_morning_count", 5)))
                        except ValueError as e_:
                            _loi.append(f"{_chuoi_o(r_.get('Giáo viên'))} — cột {c_}: không hiểu '{e_}'")
                for x_ in _loi:
                    st.warning(x_)
                if not ss_.uu_tien_gv.empty and not _loi:
                    st.caption(f"✅ {len(ss_.uu_tien_gv)} giáo viên được ưu tiên — áp dụng khi bấm Xếp ở tab ⑤.")

        # ---------------------------------------------------------------------
        # TAB 5 — Ràng buộc + nút xếp lịch
        # ---------------------------------------------------------------------
        with tab_constraints:
            with the_khung():
                o_x = dau_muc("⚖", "Ràng buộc & xếp lịch",
                              "<ul><li>Ràng buộc <b>cốt lõi</b> luôn bật; <i>ràng buộc tuỳ chọn tắt được nếu không xếp được.</i></li></ul>",
                              so_nut=3, khoa="xep")
                generate = o_x[0].button("🗓️ Xếp thời khoá biểu", type="primary", width="stretch")
                kiem_tra = o_x[2].button("🔍 Kiểm tra dữ liệu", width="stretch",
                                         help="Đối chiếu số tiết từng lớp / giáo viên với thời gian biểu, tìm tiết cố định trùng — "
                                              "không cần xếp lịch.")
                regenerate = o_x[1].button(
                    "🔀 Phương án khác", width="stretch",
                    disabled=not st.session_state.solutions_history,
                    help="Dùng sau khi đã xếp thành công: giữ nguyên dữ liệu, tìm 1 cách xếp KHÁC các phương án trước.",
                )
                st.markdown(
                    '<div class="constraint-row constraint-locked">🔒 <b>Luôn bật:</b> không trùng giờ giáo viên · '
                    'không trùng giờ lớp · đồng bộ tiết chung (mã đồng bộ) · giờ cố định trước / đồng giảng</div>',
                    unsafe_allow_html=True)
                opt_c1, opt_c2, opt_c3 = st.columns(3)
                with opt_c1:
                    st.session_state.ct_period_spread = st.checkbox(
                        "Không dồn tiết trong ngày", value=st.session_state.ct_period_spread,
                        help="3–4 tiết/tuần: tối đa 2 tiết/ngày; từ 5 tiết/tuần: tối đa 3 tiết/ngày.")
                    st.session_state.ct_no_gap = st.checkbox(
                        "Tiết cùng môn trong ngày phải liền nhau", value=st.session_state.ct_no_gap,
                        help="Không xếp kiểu Toán → môn khác → lại Toán trong cùng 1 ngày.")
                with opt_c2:
                    st.session_state.ct_class_compact = st.checkbox(
                        "Lớp không có tiết trống giữa buổi", value=st.session_state.ct_class_compact,
                        help="Học liền từ tiết đầu buổi, ưu tiên buổi sáng. Tắt nếu không xếp được lịch.")
                    st.session_state.ct_order_group = st.checkbox(
                        "Lệch giờ giữa các khối (Nhóm thứ tự)", value=st.session_state.ct_order_group,
                        help="GV dạy nhiều nhóm lớp thì dạy nhóm số nhỏ trước trong ngày.")
                with opt_c3:
                    st.session_state.ct_room_capacity = st.checkbox(
                        "Giới hạn phòng đặc biệt", value=st.session_state.ct_room_capacity,
                        help="VD chỉ 1 phòng máy → không xếp 2 lớp Tin cùng lúc.")
                    st.session_state.ct_dept_free_session = st.checkbox(
                        "Buổi trống chung theo tổ", value=st.session_state.ct_dept_free_session)
                    st.session_state.ct_move_gap = st.checkbox(
                        f"GV chuyển khối: nghỉ ≥ {int(st.session_state.cfg_phut_chuyen)} phút",
                        value=st.session_state.ct_move_gap,
                        help="GV dạy 2 lớp có giờ học khác nhau (khác khối / ESL) trong ngày: tiết sau phải bắt đầu "
                             "sau khi tiết trước kết thúc ít nhất số phút này — không trùng giờ kết thúc và bắt đầu, "
                             "không chồng giờ. Cùng khối khác nhóm giờ (VD 6 ESL và 6) chỉ cấm chồng giờ. "
                             "Cần điền giờ ở Thời gian biểu.")
                    if st.session_state.ct_move_gap:
                        st.session_state.cfg_phut_chuyen = st.number_input(
                            "Số phút tối thiểu để chuyển lớp", 0, 30, int(st.session_state.cfg_phut_chuyen), step=1,
                            key="ni_phut_chuyen")
                _ds_mon_hd = sorted({_chuoi_o(m) for m in st.session_state.activities.get("Môn", [])} - {""})
                st.session_state.mon_tiet_doi = st.multiselect(
                    "Môn học tiết đôi (2 tiết liền nhau cùng buổi)", options=sorted(set(_ds_mon_hd) | set(st.session_state.mon_tiet_doi)),
                    default=list(st.session_state.mon_tiet_doi),
                    help="VD Tin học: 2 tiết/tuần của mỗi lớp xếp liền nhau trong 1 buổi (số tiết lẻ thì dư 1 tiết đơn).")
                st.session_state.free_depts = st.multiselect(
                    "Tổ cần 1 buổi trống chung/tuần", options=dept_names,
                    default=[d for d in st.session_state.free_depts if d in dept_names],
                    disabled=not st.session_state.ct_dept_free_session,
                )


    def uu_tien_gv_tu_bang(ten_sang_id: dict, errors: list) -> list:
        """Bảng Ưu tiên GV -> [TeacherPref]."""
        ss_ = st.session_state
        bang = ss_.get("uu_tien_gv")
        if bang is None or bang.empty:
            return []
        _d = list(range(1, int(num_days) + 1)); _p = list(range(1, int(periods_per_day) + 1))
        ra = []
        for _, r_ in bang.iterrows():
            ten = _chuoi_o(r_.get("Giáo viên"))
            if not ten:
                continue
            if ten not in ten_sang_id:
                errors.append(f"Ưu tiên GV: '{ten}' chưa có ở bảng Giáo viên.")
                continue
            try:
                ban = doc_o_lich(r_.get("Không dạy"), _d, _p, int(morning_count))
                muon = doc_o_lich(r_.get("Muốn dạy"), _d, _p, int(morning_count))
            except ValueError as e_:
                errors.append(f"Ưu tiên GV '{ten}': không hiểu '{e_}' (VD đúng: T2; T3 chiều; T5:1-3).")
                continue
            muc = pd.to_numeric(r_.get("Thứ tự ưu tiên"), errors="coerce")
            ra.append(TeacherPref(
                teacher_id=ten_sang_id[ten], priority=int(muc) if pd.notna(muc) and muc >= 1 else 1,
                busy=[Slot(day=d, period=p) for d, p in sorted(ban)],
                preferred=[Slot(day=d, period=p) for d, p in sorted(muon - ban)],
                compact=str(r_.get("Dạy gọn")).strip().lower() in ("true", "1", "x", "có", "yes")))
        return ra

    def xep_co_uu_tien(data, flags):
        """Xếp lịch; nếu bật 'Xếp GV ưu tiên TRƯỚC': bước 1 chỉ tối ưu GV ưu tiên rồi giữ cố định tiết của họ,
        bước 2 xếp phần còn lại. Mỗi bước 1/2 thời gian."""
        hat = random.randint(1, 10_000_000)
        if not (st.session_state.get("ut_xep_truoc") and data.teacher_prefs):
            return solve_timetable(data, enabled=flags, random_seed=hat)
        nua = data.model_copy(deep=True)
        nua.config.max_solver_seconds = max(10.0, data.config.max_solver_seconds / 2)
        b1 = solve_timetable(nua, enabled=flags, random_seed=hat, chi_uu_tien=True)
        if b1.status in ("INFEASIBLE", "ERROR"):
            return b1
        gv_ut = {pf.teacher_id for pf in data.teacher_prefs}
        o_cua = defaultdict(set)
        for l in b1.lessons:
            o_cua[l.activity_id].add((l.day, l.period))
        for a_ in nua.activities:
            if set(a_.teachers) & gv_ut and not a_.fixed_slots and len(o_cua[a_.id]) == a_.periods_per_week:
                a_.fixed_slots = [Slot(day=d, period=p) for d, p in sorted(o_cua[a_.id])]
        b2 = solve_timetable(nua, enabled=flags, random_seed=hat)
        if b2.status in ("INFEASIBLE", "ERROR"):
            return b1   # bước 2 không cải thiện được -> dùng lịch bước 1 (đã đủ mọi ràng buộc)
        b2.message = (b2.message or "") + " Đã xếp GV ưu tiên trước."
        return b2

    def build_input_from_tables():
        errors = []

        dept_df = st.session_state.departments.dropna(subset=["Tên tổ"])
        dept_df = dept_df[dept_df["Tên tổ"].str.strip() != ""]
        dept_ids = dedupe_ids([slugify(n, "to_") for n in dept_df["Tên tổ"]])
        dept_name_to_id = dict(zip(dept_df["Tên tổ"], dept_ids))
        departments = [Department(id=i, name=n) for i, n in zip(dept_ids, dept_df["Tên tổ"])]

        teacher_df = st.session_state.teachers.dropna(subset=["Tên giáo viên"])
        teacher_df = teacher_df[teacher_df["Tên giáo viên"].str.strip() != ""]
        teacher_ids = dedupe_ids([slugify(n, "gv_") for n in teacher_df["Tên giáo viên"]])
        teacher_name_to_id = dict(zip(teacher_df["Tên giáo viên"], teacher_ids))
        teachers = [
            Teacher(id=tid, name=name, department_id=dept_name_to_id.get(dept) or None)
            for tid, name, dept in zip(teacher_ids, teacher_df["Tên giáo viên"], teacher_df["Tổ chuyên môn"])
        ]

        class_df = chuan_hoa_bang_lop(st.session_state.classes).dropna(subset=["Tên lớp"])
        class_df = class_df[class_df["Tên lớp"].astype(str).str.strip() != ""]
        class_ids = dedupe_ids([slugify(n, "lop_") for n in class_df["Tên lớp"]])
        class_name_to_id = dict(zip(class_df["Tên lớp"], class_ids))
        classes = [
            SchoolClass(id=cid, name=name, grade=int(grade), order_group=int(og), time_group=None)
            for cid, name, grade, og in zip(class_ids, class_df["Tên lớp"], class_df["Khối"], class_df["Nhóm thứ tự"])
        ]
        phan_he_lop = dict(zip(class_ids, class_df["Phân hệ"]))

        room_df = st.session_state.rooms.dropna(subset=["Loại phòng"])
        room_df = room_df[room_df["Loại phòng"].astype(str).str.strip() != ""]
        rooms = [
            Room(id=slugify(_chuoi_o(name) or rt, "room_"), name=(_chuoi_o(name) or str(rt).strip()),
                 room_type=str(rt).strip(), capacity=int(cap) if pd.notna(cap) else 1)
            for name, rt, cap in zip(room_df.get("Tên phòng", [""] * len(room_df)), room_df["Loại phòng"],
                                     room_df["Số phòng cùng loại"])
        ]

        activities = []
        act_df = st.session_state.activities.dropna(subset=["Tên hoạt động"])
        act_df = act_df[act_df["Tên hoạt động"].str.strip() != ""]
        act_ids = dedupe_ids([slugify(n, "act_") for n in act_df["Tên hoạt động"]])
        for act_id, (_, row) in zip(act_ids, act_df.iterrows()):
            class_names_raw = [c.strip() for c in str(row["Lớp"]).split(",") if c.strip()]
            teacher_main = row["GV chính"]
            missing_classes = [c for c in class_names_raw if c not in class_name_to_id]
            if missing_classes:
                errors.append(
                    f"Hoạt động '{row['Tên hoạt động']}': lớp {missing_classes} chưa khai báo ở "
                    f"bảng Lớp học."
                )
                continue
            if not class_names_raw:
                errors.append(f"Hoạt động '{row['Tên hoạt động']}': chưa điền cột Lớp.")
                continue
            if teacher_main not in teacher_name_to_id:
                errors.append(f"Hoạt động '{row['Tên hoạt động']}': GV '{teacher_main}' chưa khai báo ở bảng Giáo viên.")
                continue
            blocked_class_ids = [class_name_to_id[c] for c in class_names_raw]
            teacher_ids_for_act = [teacher_name_to_id[teacher_main]]
            gv_phu = pcg.tach_gv(_chuoi_o(row.get("GV phụ (đồng giảng)")))
            thieu_phu = [t for t in gv_phu if t not in teacher_name_to_id]
            if thieu_phu:
                errors.append(f"Hoạt động '{row['Tên hoạt động']}': GV phụ {', '.join(thieu_phu)} chưa khai báo.")
                continue
            teacher_ids_for_act += [teacher_name_to_id[t] for t in gv_phu if teacher_name_to_id[t] not in teacher_ids_for_act]

            room_type = None if pd.isna(row.get("Loại phòng cần")) else str(row.get("Loại phòng cần")).strip() or None
            sync_key = _chuoi_o(row.get("Mã đồng bộ (CLB/tự chọn)")) or None

            fixed_slots = []
            raw_fixed = _chuoi_o(row.get(COT_CO_DINH))
            if raw_fixed:
                try:
                    fixed_slots = [Slot(day=d, period=p) for d, p in doc_co_dinh(raw_fixed)]
                except Exception:
                    errors.append(
                        f"Hoạt động '{row['Tên hoạt động']}': cột 'Cố định trước' sai định dạng "
                        f"'{raw_fixed}' — cần dạng Thứ:Tiết, VD T2:1, T4:3 (Thứ 2 tiết 1, Thứ 4 tiết 3)"
                    )
                    continue

            activities.append(Activity(
                id=act_id, name=row["Tên hoạt động"], subject_id=(row.get("Môn") or act_id),
                periods_per_week=int(row["Số tiết/tuần"]),
                blocked_classes=blocked_class_ids,
                teachers=teacher_ids_for_act,
                room_type=room_type, sync_key=sync_key, fixed_slots=fixed_slots,
                consecutive=_chuoi_o(row.get("Môn")) in set(st.session_state.get("mon_tiet_doi") or []),
            ))

        free_dept_ids = (
            [dept_name_to_id[d] for d in st.session_state.free_depts if d in dept_name_to_id]
            if st.session_state.ct_dept_free_session else []
        )

        # Thời gian biểu theo (khối, ngày) -> tập tiết được phép học
        lich_hoc, loi_lich = lich_hoc_theo_khoi_ngay(
            st.session_state.grade_times, list(range(1, num_days + 1))
        )
        errors.extend(loi_lich)
        nhom_co_gio = {k for k, _ in lich_hoc}
        for c in classes:   # giờ học của lớp: dòng TÊN LỚP (VD 6.1) > dòng khối + phân hệ (VD 6 ESL) > khối
            ten = " ".join(str(c.name).split())
            nhom_ph = f"{c.grade} {phan_he_lop.get(c.id, 'IEP')}"
            if ten in nhom_co_gio:
                c.time_group = ten
            elif nhom_ph in nhom_co_gio:
                c.time_group = nhom_ph
        grade_day_periods = []
        for (khoi, d), tiet_dict in sorted(lich_hoc.items(), key=lambda x: (_thu_tu_khoa(x[0][0]), x[0][1])):
            vuot = [t for t in tiet_dict if t > int(periods_per_day)]
            if vuot:
                errors.append(
                    f"Thời gian biểu: {ten_khoa_khoi(khoi)} - {DAY_NAMES[d]} có Tiết {vuot}, vượt quá "
                    f"'Số tiết/ngày tối đa' ({int(periods_per_day)}) ở mục 1 — tăng số đó lên trước."
                )
                continue
            _gio_thuc = {}
            for _t, _g in tiet_dict.items():
                _bd, _, _kt = str(_g).partition("–")
                if _phut(_bd) is not None and _phut(_kt) is not None:
                    _gio_thuc[_t] = [_phut(_bd), _phut(_kt)]
            grade_day_periods.append(
                GradeDayCapacity(grade=khoi, day=d, allowed_periods=sorted(tiet_dict), period_times=_gio_thuc or None)
            )

        if not classes:
            errors.append("Chưa khai báo lớp học nào.")
        if not teachers:
            errors.append("Chưa khai báo giáo viên nào.")
        if not activities:
            errors.append("Chưa khai báo hoạt động (môn học/phân công) nào.")

        if errors:
            for e in errors:
                st.error(e)
            return None

        config = ScheduleConfig(
            days=list(range(1, num_days + 1)),
            periods_per_day=int(periods_per_day),
            morning_periods=list(range(1, int(morning_count) + 1)),
            afternoon_periods=list(range(int(morning_count) + 1, int(periods_per_day) + 1)),
            max_solver_seconds=float(max_seconds),
            min_move_minutes=int(st.session_state.get("cfg_phut_chuyen", 5) or 0),
        )

        return TimetableInput(
            config=config, departments=departments, teachers=teachers, classes=classes,
            rooms=rooms, activities=activities, departments_needing_free_session=free_dept_ids,
            teacher_prefs=uu_tien_gv_tu_bang(teacher_name_to_id, errors),
            grade_day_periods=grade_day_periods,
        )


    constraint_flags = {
        "period_spread": st.session_state.ct_period_spread,
        "room_capacity": st.session_state.ct_room_capacity,
        "order_group": st.session_state.ct_order_group,
        "dept_free_session": st.session_state.ct_dept_free_session,
        "no_gap": st.session_state.ct_no_gap,
        "class_compact": st.session_state.ct_class_compact,
        "move_gap": st.session_state.ct_move_gap,
    }

    with (tab_constraints if LA_ADMIN else st.container()):
        if generate:
            data = build_input_from_tables()
            _cd_truoc = cdg.chan_doan(data, constraint_flags) if data is not None else None
            if _cd_truoc and _cd_truoc["tom_tat"]:   # lỗi số tiết / cố định thấy ngay -> báo luôn, không chạy bộ xếp
                st.session_state.result = TimetableResult(status="INFEASIBLE", message="Dữ liệu chưa hợp lệ.")
                st.session_state.solutions_history = []
                st.session_state["_chan_doan"] = _cd_truoc
                st.session_state["_cd_du_lieu"] = (data, dict(constraint_flags)); st.session_state.pop("_cd_noi", None)
                data = None
            if data is not None:
                with st.spinner("Đang xếp lịch bằng CP-SAT..."):
                    try:
                        result = xep_co_uu_tien(data, constraint_flags)
                        if result.status in ("INFEASIBLE", "ERROR"):
                            st.session_state.result = result
                            st.session_state.solutions_history = []
                            st.session_state["_chan_doan"] = cdg.chan_doan(data, constraint_flags)
                            st.session_state["_cd_du_lieu"] = (data, dict(constraint_flags)); st.session_state.pop("_cd_noi", None)
                        else:
                            st.session_state.solutions_history = [{
                                "result": result, "classes": data.classes, "config": data.config,
                            }]
                            st.session_state.selected_solution_idx = 0
                            st.session_state.result = result
                            st.session_state.result_classes = data.classes
                            st.session_state.result_config = data.config
                    except SchedulerError as e:
                        st.error(f"Lỗi ràng buộc dữ liệu: {e}")
                        st.session_state.result = None
                        st.session_state.solutions_history = []
                        st.session_state["_chan_doan"] = cdg.chan_doan(data, constraint_flags)
                        st.session_state["_cd_du_lieu"] = (data, dict(constraint_flags)); st.session_state.pop("_cd_noi", None)
                        hien_chan_doan()

        if LA_ADMIN and kiem_tra:
            data = build_input_from_tables()
            if data is not None:
                st.session_state["_chan_doan"] = cdg.chan_doan(data, constraint_flags)
                st.session_state["_cd_du_lieu"] = (data, dict(constraint_flags)); st.session_state.pop("_cd_noi", None)
                hien_chan_doan(tu_kiem_tra=True)

        if regenerate and st.session_state.solutions_history:
            data = build_input_from_tables()
            if data is not None:
                with st.spinner("Đang tìm phương án khác..."):
                    try:
                        prev_signatures = [
                            h["result"].solution_signature for h in st.session_state.solutions_history
                        ]
                        result = solve_timetable(
                            data, enabled=constraint_flags,
                            forbid_signatures=prev_signatures,
                            random_seed=random.randint(1, 10_000_000),
                        )
                        if result.status in ("INFEASIBLE", "ERROR"):
                            st.warning(
                                "Không tìm được phương án nào khác nữa với cùng dữ liệu/ràng buộc này "
                                "(đã hết lựa chọn khả thi, hoặc solver hết thời gian). Các phương án cũ "
                                "vẫn còn nguyên, bạn có thể xem lại ở dưới."
                            )
                        else:
                            st.session_state.solutions_history.append({
                                "result": result, "classes": data.classes, "config": data.config,
                            })
                            st.session_state.selected_solution_idx = len(st.session_state.solutions_history) - 1
                            st.session_state.result = result
                            st.session_state.result_classes = data.classes
                            st.session_state.result_config = data.config
                    except SchedulerError as e:
                        st.error(f"Lỗi ràng buộc dữ liệu: {e}")

    # ---------------------------------------------------------------------
    # KẾT QUẢ — hiện ngay bên dưới nút xếp (cùng tab "Xếp lịch & Kết quả")
    # ---------------------------------------------------------------------
    with tab_result:
        result = st.session_state.result

        if result is None:
            if LA_ADMIN:
                st.info("👆 Chọn ràng buộc rồi bấm **🗓️ Xếp thời khoá biểu** — kết quả sẽ hiện ngay tại đây.")
            else:
                st.info("Chưa có thời khoá biểu nào được công bố.")
        elif result.status in ("INFEASIBLE", "ERROR"):
            if result.status == "INFEASIBLE":
                st.error("❌ **Không thể xếp được** — dữ liệu hiện tại mâu thuẫn (đã kiểm chứng: không có lịch nào thoả "
                         "mọi ràng buộc). Xem chẩn đoán bên dưới để biết lớp / giáo viên / tiết nào gây vướng.")
            else:
                st.error("⏳ **Hết thời gian mà chưa tìm ra lịch.** Có thể do dữ liệu quá chặt, hoặc cần thêm thời gian: "
                         "tăng *Thời gian giải tối đa* ở tab ① rồi xếp lại. Xem chẩn đoán bên dưới.")
            if LA_ADMIN:
                hien_chan_doan()
            with st.expander("💡 Gợi ý chung"):
                st.markdown("\n".join(f"- {g}" for g in goi_y_khi_khong_xep_duoc(result.status)))
        else:
            history = st.session_state.solutions_history
            if len(history) > 1:
                options = list(range(len(history)))
                chosen = st.selectbox(
                    "📋 Chọn phương án để xem",
                    options=options,
                    index=st.session_state.selected_solution_idx,
                    format_func=lambda i: f"Phương án {i + 1}"
                    + (" (mới nhất)" if i == len(history) - 1 else ""),
                )
                st.session_state.selected_solution_idx = chosen
                entry = history[chosen]
                result = entry["result"]
                st.session_state.result_classes = entry["classes"]
                st.session_state.result_config = entry["config"]
                st.caption(
                    f"Đang xem Phương án {chosen + 1}/{len(history)}. Bấm \"🔀 Xếp phương án khác\" "
                    f"ở trên để có thêm lựa chọn."
                )

            if st.session_state.pop("_vua_xep_xong", False):
                st.toast("Xếp thời khoá biểu thành công!", icon="🎉")
            st.divider()
            st.markdown('<div class="result-title">📅 Kết quả thời khoá biểu</div>', unsafe_allow_html=True)
            _gv_co_tiet = {t for l in result.lessons for t in l.teacher_ids}
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Trạng thái", "Tối ưu" if result.status == "OPTIMAL" else "Khả thi")
            m2.metric("Số lớp", len(st.session_state.result_classes))
            m3.metric("Giáo viên có tiết", len(_gv_co_tiet))
            m4.metric("Tổng số tiết đã xếp", len(result.lessons))

            if result.department_free_sessions:
                ten_to = {slugify(n, "to_"): n for n in st.session_state.departments["Tên tổ"].dropna().astype(str)}
                st.info("🗓️ **Buổi trống chung theo tổ:** " + " · ".join(
                    f"{ten_to.get(dept, dept)}: {when}" for dept, when in result.department_free_sessions.items()))

            classes = st.session_state.result_classes
            config = st.session_state.result_config
            periods = list(range(1, config.periods_per_day + 1))
            days = config.days
            tuan_bat_dau = st.session_state.tuan_bat_dau
            lich_hoc, _ = lich_hoc_theo_khoi_ngay(st.session_state.get("grade_times"), days)

            # map teacher_id -> tên hiển thị (để hiện tên GV thay vì mã nội bộ)
            teacher_id_to_name = {
                slugify(n, "gv_"): n for n in st.session_state.teachers["Tên giáo viên"].dropna()
            }

            # Nhãn dòng "Tiết N (giờ-giờ)" theo khối của từng lớp. Nếu giờ của 1
            # tiết KHÁC NHAU giữa các ngày (thời gian biểu cấu hình riêng từng
            # ngày) thì nhãn dòng chỉ ghi "Tiết N", giờ được ghi trong từng ô.
            period_labels_by_class, cell_times_by_class, off_slots_by_class = {}, {}, {}
            for c in classes:
                labels, cell_times, off = {}, {}, set()
                for p in periods:
                    gio_cac_ngay = {}
                    for d in days:
                        tiet_dict = lich_hoc.get((khoa_gio_lop(c), d))
                        if tiet_dict is None:
                            continue
                        if p in tiet_dict:
                            gio_cac_ngay[d] = tiet_dict[p]
                        else:
                            off.add((d, p))
                    gio_khac_nhau = {g for g in gio_cac_ngay.values() if g}
                    if len(gio_khac_nhau) == 1:
                        labels[p] = f"Tiết {p} ({gio_khac_nhau.pop()})"
                    else:
                        labels[p] = f"Tiết {p}"
                        cell_times.update({(d, p): g for d, g in gio_cac_ngay.items() if g})
                period_labels_by_class[c.id] = labels
                cell_times_by_class[c.id] = cell_times
                off_slots_by_class[c.id] = off

            # cột ngày dùng NGÀY THỰC TẾ theo lịch, VD "Thứ 2 (08/09)"
            day_col_labels = {d: nhan_ngay_thuc_te(d, tuan_bat_dau) for d in days}

            # thứ tự dòng hiển thị: chèn dòng ngăn "BUỔI SÁNG"/"BUỔI CHIỀU"
            hang_hien_thi = thu_tu_tiet_co_ngan_buoi(config)

            _ten_lop_id = {c.id: c.name for c in classes}

            def mon_cua(lesson) -> str:
                """Tên môn chuẩn của 1 tiết (không tên GV, không tên lớp)."""
                return ten_mon_tiet(lesson, _ten_lop_id)

            def xay_grid_cho_lop(c, chi_mon: bool = False):
                row_labels = [
                    (item if isinstance(item, str) else period_labels_by_class[c.id][item])
                    for item in hang_hien_thi
                ]
                grid = pd.DataFrame(
                    "", index=row_labels, columns=[day_col_labels[d] for d in days],
                )
                for p in periods:
                    for d in days:
                        if (d, p) in off_slots_by_class[c.id]:
                            grid.loc[period_labels_by_class[c.id][p], day_col_labels[d]] = "✕ không học"
                        elif (d, p) in cell_times_by_class[c.id]:
                            grid.loc[period_labels_by_class[c.id][p], day_col_labels[d]] = (
                                f"🕘 {cell_times_by_class[c.id][(d, p)]}"
                            )
                o_tiet = {}   # (ngày, tiết) -> {môn: [(GV, môn cụ thể, phòng)]} — khung chạy lớp có nhiều GV cùng giờ
                for lesson in result.lessons:
                    if c.id in lesson.class_ids:
                        gv_ = ", ".join(teacher_id_to_name.get(tid, tid) for tid in lesson.teacher_ids)
                        o_tiet.setdefault((lesson.day, lesson.period), {}).setdefault(mon_cua(lesson), []).append(
                            (gv_, mon_cu_the_tiet(lesson), phong_tiet(lesson)))
                for (d_, p_), theo_mon in o_tiet.items():
                    row_label = period_labels_by_class[c.id].get(p_)
                    col_label = day_col_labels.get(d_)
                    if row_label not in grid.index or col_label not in grid.columns:
                        continue
                    cac = []
                    for mon_, ds_ in theo_mon.items():
                        ct_ = list(dict.fromkeys(x[1] for x in ds_ if x[1]))
                        if chi_mon:
                            cac.append(mon_ + (f": {', '.join(ct_)}" if ct_ else ""))
                        else:
                            phan_ = [f"{g}{': ' + ct if ct else ''}{' – ' + ph if ph else ''}" for g, ct, ph in ds_
                                     if g or ct or ph]
                            phan_ = list(dict.fromkeys(phan_))
                            cac.append(f"{mon_} ({'; '.join(phan_)})" if phan_ else mon_)
                    text = " / ".join(cac)
                    gio = cell_times_by_class[c.id].get((d_, p_))
                    grid.loc[row_label, col_label] = f"{text} · {gio}" if gio else text
                return grid

            def xay_luoi_toan_truong():
                """Toàn trường: dòng = Thứ · Tiết, cột = lớp, ô = tên môn chuẩn (không GV)."""
                luoi = pd.DataFrame("", columns=[c.name for c in classes],
                                    index=pd.MultiIndex.from_tuples(
                                        [(DAY_NAMES[d], f"Tiết {p}") for d in days for p in periods],
                                        names=["Thứ", "Tiết"]))
                for lesson in result.lessons:
                    for cid in lesson.class_ids:
                        if cid in _ten_lop_id and lesson.day in days and lesson.period in periods:
                            luoi.loc[(DAY_NAMES[lesson.day], f"Tiết {lesson.period}"), _ten_lop_id[cid]] = mon_cua(lesson)
                return luoi[(luoi != "").any(axis=1)]

            # ---------------- Xuất kết quả: PDF & Excel ----------------
            # Hiển thị + xuất: 1 công tắc 'Hiện tên giáo viên' dùng chung cho xem theo lớp và file xuất
            x1, x2, x4, x3 = st.columns([1.3, 1, 1, 1], vertical_alignment="center")
            co_gv = x1.toggle("👤 Hiện tên giáo viên trong ô", value=False, key="tkb_hien_gv",
                              help="Tắt: mỗi ô chỉ ghi tên môn chuẩn. Áp dụng cho xem theo lớp, PDF và Excel.")
            with x2:
                st.download_button(
                    "📄 Xuất PDF TKB lớp",
                    data=timetable_to_pdf_bytes(classes, config, result.lessons, day_col_labels, teacher_id_to_name, dept_free_sessions=result.department_free_sessions if co_gv else None, school_name=school_name, period_labels_by_class=period_labels_by_class, cell_times_by_class=cell_times_by_class, off_slots_by_class=off_slots_by_class, ten_hien_thi=None if co_gv else mon_cua, ten_mon=mon_cua, **tham_so_in()),
                    file_name="thoi_khoa_bieu_lop.pdf", mime="application/pdf", type="primary", width="stretch",
                    help="Mỗi lớp 1 trang ngang.", on_click="ignore")
            with x4:
                _khoa_pdf_gv = (id(result), len(result.lessons), bool(st.session_state.get("cfg_in_nen", True)))
                _pdf_gv = st.session_state.get("_pdf_gv")
                if _pdf_gv and _pdf_gv[0] == _khoa_pdf_gv:
                    st.download_button("⬇️ Tải PDF TKB giáo viên", data=_pdf_gv[1], file_name="thoi_khoa_bieu_giao_vien.pdf",
                                       mime="application/pdf", width="stretch", key="tai_pdf_gv", on_click="ignore")
                elif st.button("👩‍🏫 Tạo PDF TKB giáo viên", width="stretch", key="tao_pdf_gv",
                               help="Mỗi giáo viên 1 trang ngang: môn, lớp, phòng, giờ; tổ, số tiết, số buổi."):
                    with st.spinner("Đang tạo PDF cho từng giáo viên..."):
                        _ten_gv = {slugify(n, "gv_"): n for n in st.session_state.teachers["Tên giáo viên"].dropna().astype(str)
                                   if n.strip()}
                        _ten_gv.update(teacher_id_to_name)
                        _lop_ten = {c.id: c.name for c in classes}
                        _ds = sorted({t for l in result.lessons for t in l.teacher_ids},
                                     key=lambda t: pcg.khoa_gv(_ten_gv.get(t, t)))
                        _gio = {}
                        for _t in _ds:
                            _, _gio[f"gv::{_t}"] = luoi_tkb(
                                result, classes, config, lambda l, t=_t: t in l.teacher_ids,
                                lambda l: ten_mon_gv(l), st.session_state.get("grade_times"), tuan_bat_dau)
                        _ts = pdf_gv_tham_so(result, classes, _ds, _ten_gv)
                        st.session_state["_pdf_gv"] = (_khoa_pdf_gv, timetable_to_pdf_bytes(
                            _ts["lop_gv"], config, _ts["bai"], day_col_labels, {}, school_name=school_name,
                            cell_times_by_class=_gio, tien_to_tieu_de="Thời khoá biểu GV",
                            phu_theo_o=_ts["phu_theo_o"], thong_tin_by_class=_ts["thong_tin_by_class"],
                            lop_day_by_class=_ts["lop_day_by_class"], **tham_so_in()))
                    st.rerun()
            with x3:
                xls_buf = io.BytesIO()
                with pd.ExcelWriter(xls_buf, engine="openpyxl") as writer:
                    xay_luoi_toan_truong().to_excel(writer, sheet_name="Toàn trường")
                    for c in classes:
                        xay_grid_cho_lop(c, chi_mon=not co_gv).to_excel(writer, sheet_name=c.name[:31])
                st.download_button(
                    "📊 Xuất Excel TKB", data=xls_buf.getvalue(), file_name="thoi_khoa_bieu.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                    help="Sheet 'Toàn trường' (dòng = Thứ · Tiết, cột = lớp) + mỗi lớp 1 sheet.", on_click="ignore")

            che_do_xem = st.radio(
                "Xem theo", ["🏫 Theo lớp", "🗂️ Toàn trường", "👤 Theo giáo viên"], horizontal=True,
                key="tkb_xem", label_visibility="collapsed")
            if che_do_xem == "🏫 Theo lớp":
                ten_lop_chon = st.selectbox("Chọn lớp", [c.name for c in classes], key="tkb_chon_lop")
                c = next(x for x in classes if x.name == ten_lop_chon)
                st.markdown(bang_tkb_html(xay_grid_cho_lop(c, chi_mon=not co_gv)), unsafe_allow_html=True)
            elif che_do_xem == "🗂️ Toàn trường":
                st.dataframe(xay_luoi_toan_truong(), width="stretch", height=min(35 * 60, 900))
            else:
                ds_tid = sorted(_gv_co_tiet, key=lambda t: teacher_id_to_name.get(t, t))
                tid_chon = st.selectbox("Chọn giáo viên", ds_tid, key="tkb_chon_gv",
                                        format_func=lambda t: teacher_id_to_name.get(t, t))
                if tid_chon:
                    lop_ten = {c.id: c.name for c in classes}
                    luoi_gv, _ = luoi_tkb(
                        result, classes, config, lambda l: tid_chon in l.teacher_ids,
                        lambda l: f"{mon_cua(l)}{' · ' + mon_cu_the_tiet(l) if mon_cu_the_tiet(l) else ''}"
                                  f" — {', '.join(lop_ten.get(x, x) for x in l.class_ids)}"
                                  + (f" · {phong_tiet(l)}" if phong_tiet(l) else ""),
                        st.session_state.get("grade_times"), tuan_bat_dau,
                    )
                    st.caption(f"{sum(1 for l in result.lessons if tid_chon in l.teacher_ids)} tiết/tuần")
                    st.markdown(bang_tkb_html(luoi_gv), unsafe_allow_html=True)

# ---------------------------------------------------------------------
# TAB 6 — Phòng thi (xếp SBD + phòng thi theo môn)
# ---------------------------------------------------------------------
elif module == "🪑 Xếp Phòng Thi":
    class_to_grade = {
        str(row["Tên lớp"]).strip(): int(row["Khối"])
        for _, row in st.session_state.classes.dropna(subset=["Tên lớp", "Khối"]).iterrows()
    }

    def khoi_cua_lop(lop: str) -> int:
        """Ưu tiên khối khai báo ở bảng Lớp học (module TKB); lớp không có ở
        đó thì đoán từ tên lớp, VD '10A1' -> 10."""
        return class_to_grade.get(lop) or er.khoi_tu_ten_lop(lop)

    def chuan_hoa_bang_mon_thi(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        if "Lớp áp dụng" in df.columns and "Lớp áp dụng (không bắt buộc)" not in df.columns:
            df = df.rename(columns={"Lớp áp dụng": "Lớp áp dụng (không bắt buộc)"})
        for col in EXAM_SUBJECT_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[EXAM_SUBJECT_COLUMNS]

    def chuan_hoa_bang_hoc_sinh(df: pd.DataFrame) -> pd.DataFrame:
        if list(df.columns) == er.COT_CHUAN:
            return df
        df_moi, _ = er.chuan_hoa_danh_sach_hoc_sinh(df)
        return df_moi

    if LA_ADMIN:
        khung_thiet_lap_chung()
        _tab_lich, _tab_tai_lop, _tab_chung, _tab_thi_ky, _tab_th, _tab_tn = st.tabs([
            "📅 Lịch kiểm tra", "🏫 Thi tại lớp (theo khối)", "🔀 Toán – Văn (thi chung khối)",
            "📚 Môn lựa chọn (khối 10 · 11 · 12)", "📋 Tổng hợp SBD & phòng", "🎓 Thi thử tốt nghiệp (khối 12)"])
        with _tab_chung:
            module_thi_chung_khoi()
        with _tab_lich:
            module_lich_kiem_tra()
        with _tab_tai_lop:
            module_thi_tai_lop()
        with _tab_tn:
            module_thi_tot_nghiep()
    else:
        _tab_thi_ky = st.container()
    with _tab_thi_ky:
        if LA_ADMIN:
            module_lc_theo_lich()
        else:
            st.info("Kết quả xếp phòng thi môn lựa chọn do quản trị viên công bố.")
    if LA_ADMIN:   # vẽ SAU các tab xếp phòng để bảng tổng hợp có kết quả mới nhất
        with _tab_th:
            module_tong_hop_thi()


elif module == "🔐 Ghép điểm mã phách":
    if LA_ADMIN:
        module_ghep_diem()
    else:
        st.info("Chỉ quản trị viên / cán bộ phụ trách thi dùng được module này.")

# ---------------------------------------------------------------------
# MODULE 3 — Phân công dạy thay
# ---------------------------------------------------------------------
elif module == "🔄 Phân Công Dạy Thay":
    if LA_ADMIN:
        section_header(
            "1", "Phân công dạy thay",
            "Dựa trên thời khoá biểu đã xếp ở module 📅 để tìm giáo viên còn TRỐNG TIẾT đúng "
            "khung giờ giáo viên nghỉ dạy, gợi ý người dạy thay phù hợp.",
        )

        ket_qua_tkb = st.session_state.get("result")
        if not ket_qua_tkb or ket_qua_tkb.status in ("INFEASIBLE", "ERROR"):
            st.info(
                "⚠️ Chưa có thời khoá biểu nào được xếp thành công. Sang module "
                "\"📅 Xếp Thời Khoá Biểu\" → tab \"④ Xếp lịch & Kết quả\" → bấm "
                "\"🗓️ Xếp thời khoá biểu\" trước, rồi quay lại đây."
            )
        else:
            cfg_tkb = st.session_state.result_config
            classes_tkb = st.session_state.result_classes
            class_id_to_name = {c.id: c.name for c in classes_tkb}
            teacher_id_to_name_sub = {slugify(n, "gv_"): n for n in teacher_names}
            teacher_name_to_id_sub = {v: k for k, v in teacher_id_to_name_sub.items()}

            # GV nào dạy môn nào (subject_id) -> để ưu tiên gợi ý GV cùng chuyên môn
            teacher_subjects: dict[str, set] = {}
            for lesson in ket_qua_tkb.lessons:
                for tid in lesson.teacher_ids:
                    teacher_subjects.setdefault(tid, set()).add(lesson.subject_id)

            c1, c2 = st.columns(2)
            with c1:
                ngay_chon = st.selectbox(
                    "Ngày cần phân công dạy thay",
                    options=cfg_tkb.days,
                    format_func=lambda d: nhan_ngay_thuc_te(d, st.session_state.tuan_bat_dau),
                    key="sub_ngay_chon",
                )
            with c2:
                gv_nghi_ten = st.selectbox("Giáo viên nghỉ dạy", options=teacher_names, key="sub_gv_nghi")

            gv_nghi_id = teacher_name_to_id_sub.get(gv_nghi_ten)

            tiet_cua_gv = sorted(
                [
                    lesson for lesson in ket_qua_tkb.lessons
                    if gv_nghi_id in lesson.teacher_ids and lesson.day == ngay_chon
                ],
                key=lambda l: l.period,
            )

            if not tiet_cua_gv:
                st.success(
                    f"🎉 {gv_nghi_ten} không có tiết dạy nào vào "
                    f"{nhan_ngay_thuc_te(ngay_chon, st.session_state.tuan_bat_dau)} — không cần dạy thay."
                )
            else:
                st.caption(
                    f"{gv_nghi_ten} có {len(tiet_cua_gv)} tiết vào "
                    f"{nhan_ngay_thuc_te(ngay_chon, st.session_state.tuan_bat_dau)}. Chọn GV dạy thay "
                    f"cho từng tiết cần thiết bên dưới (bỏ trống nếu không cần thay, VD tiết trống/sinh hoạt)."
                )

                # GV bận tại (ngay, tiet) -> để tính GV rảnh
                ban_tai: dict[int, set] = {}
                for lesson in ket_qua_tkb.lessons:
                    if lesson.day == ngay_chon:
                        ban_tai.setdefault(lesson.period, set()).update(lesson.teacher_ids)

                phan_cong_tam = []

                with st.form("form_phan_cong_day_thay"):
                    for lesson in tiet_cua_gv:
                        lop_ten = ", ".join(class_id_to_name.get(cid, cid) for cid in lesson.class_ids)
                        st.markdown(
                            f'<div class="constraint-row"><b>Tiết {lesson.period}</b> — Lớp {lop_ten} '
                            f'— Môn: {html.escape(ten_mon_tiet(lesson))}</div>',
                            unsafe_allow_html=True,
                        )

                        ban_tiet_nay = ban_tai.get(lesson.period, set()) | {gv_nghi_id}
                        ung_vien_ids = [tid for tid in teacher_id_to_name_sub if tid not in ban_tiet_nay]

                        # Ưu tiên GV cùng môn (subject_id trùng), sau đó theo tên
                        mon_can_thay = lesson.subject_id
                        ung_vien_ids.sort(
                            key=lambda tid: (
                                0 if mon_can_thay in teacher_subjects.get(tid, set()) else 1,
                                teacher_id_to_name_sub[tid],
                            )
                        )
                        nhan_ung_vien = ["— Không phân công —"] + [
                            teacher_id_to_name_sub[tid]
                            + (" ⭐ cùng môn" if mon_can_thay in teacher_subjects.get(tid, set()) else "")
                            for tid in ung_vien_ids
                        ]
                        lua_chon = st.selectbox(
                            f"GV dạy thay cho Tiết {lesson.period} ({lop_ten})",
                            options=nhan_ung_vien,
                            key=f"sub_chon_{ngay_chon}_{lesson.period}_{'_'.join(lesson.class_ids)}",
                            label_visibility="collapsed",
                        )
                        gv_thay_ten = None
                        if lua_chon != "— Không phân công —":
                            gv_thay_ten = lua_chon.split(" ⭐")[0]

                        phan_cong_tam.append({
                            "tiet": lesson.period, "lop": lop_ten, "mon": ten_mon_tiet(lesson),
                            "gv_nghi": gv_nghi_ten, "gv_thay": gv_thay_ten,
                        })

                    luu_btn = st.form_submit_button(
                        "💾 Lưu phân công dạy thay cho ngày này", type="primary", width="stretch",
                    )

                    if luu_btn:
                        ngay_key = f"{ngay_chon}_{gv_nghi_ten}"
                        st.session_state.substitutions[ngay_key] = {
                            "ngay": ngay_chon,
                            "ngay_hien_thi": nhan_ngay_thuc_te(ngay_chon, st.session_state.tuan_bat_dau),
                            "gv_nghi": gv_nghi_ten,
                            "phan_cong": phan_cong_tam,
                        }
                        st.success("✅ Đã lưu phân công dạy thay!")


            if st.session_state.substitutions:
                with the_khung():
                    section_header("2", "Các phân công đã lưu")

                    for key_luu, ban_ghi in list(st.session_state.substitutions.items()):
                        with st.expander(
                            f"{ban_ghi['ngay_hien_thi']} — GV nghỉ: {ban_ghi['gv_nghi']} "
                            f"({len(ban_ghi['phan_cong'])} tiết)"
                        ):
                            df_xem = pd.DataFrame(ban_ghi["phan_cong"])[["tiet", "lop", "mon", "gv_thay"]]
                            df_xem.columns = ["Tiết", "Lớp", "Môn", "GV dạy thay"]
                            df_xem["GV dạy thay"] = df_xem["GV dạy thay"].fillna("— chưa phân công —")
                            st.dataframe(df_xem, width="stretch", hide_index=True)

                            bc1, bc2, bc3 = st.columns([1, 1, 2])
                            with bc1:
                                pdf_sub = substitution_to_pdf_bytes(
                                    ban_ghi["ngay_hien_thi"], ban_ghi["phan_cong"], school_name=school_name,
                                )
                                st.download_button(
                                    "📄 Xuất PDF", data=pdf_sub,
                                    file_name=f"day_thay_{slugify(ban_ghi['gv_nghi'])}.pdf",
                                    mime="application/pdf", width="stretch", key=f"pdf_sub_{key_luu}", on_click="ignore"
                                )
                            with bc2:
                                if st.button("🗑️ Xoá", width="stretch", key=f"del_sub_{key_luu}"):
                                    del st.session_state.substitutions[key_luu]
                                    st.rerun()


    else:
        # người dùng thường: chỉ xem các phân công dạy thay đã được công bố
        with the_khung():
            section_header("1", "Lịch dạy thay")
            if not st.session_state.substitutions:
                st.info("Chưa có phân công dạy thay nào được công bố.")
            for key_luu, ban_ghi in st.session_state.substitutions.items():
                with st.expander(
                    f"{ban_ghi['ngay_hien_thi']} — GV nghỉ: {ban_ghi['gv_nghi']} ({len(ban_ghi['phan_cong'])} tiết)"
                ):
                    df_xem = pd.DataFrame(ban_ghi["phan_cong"])[["tiet", "lop", "mon", "gv_thay"]]
                    df_xem.columns = ["Tiết", "Lớp", "Môn", "GV dạy thay"]
                    df_xem["GV dạy thay"] = df_xem["GV dạy thay"].fillna("— chưa phân công —")
                    st.dataframe(df_xem, width="stretch", hide_index=True)
                    st.download_button(
                        "📄 Xuất PDF",
                        data=_luoi(substitution_to_pdf_bytes, ban_ghi["ngay_hien_thi"], ban_ghi["phan_cong"], school_name=school_name),
                        file_name=f"day_thay_{slugify(ban_ghi['gv_nghi'])}.pdf",
                        mime="application/pdf", key=f"pdf_sub_user_{key_luu}", on_click="ignore"
                    )

# ---------------------------------------------------------------------
# MODULE 4 — Lưu trữ dữ liệu lên SharePoint (Graph API / Power Automate)
# ---------------------------------------------------------------------
elif module == "☁️ Lưu trữ SharePoint":
    try:
        ds_ket_noi = storage.tao_ket_noi(st.secrets)
    except Exception:
        ds_ket_noi = []

    with the_khung():
        section_header(
            "1", "Kết nối SharePoint",
            "Lưu TOÀN BỘ dữ liệu (các bảng nhập liệu, cấu hình, thời gian biểu, kết quả thời khoá biểu, "
            "phòng thi, dạy thay) lên thư viện tài liệu SharePoint của trường. Mỗi lần lưu tạo 2 file "
            "cùng tên: <b>.json</b> (để tải lại vào ứng dụng) và <b>.xlsx</b> (mở xem trực tiếp trên "
            "SharePoint). Có 2 cách kết nối: gọi thẳng Microsoft Graph, hoặc qua flow Power Automate.",
        )
        ket_noi = None
        if not ds_ket_noi:
            st.warning(
                "Chưa cấu hình kết nối SharePoint. Quản trị viên cần thêm mục **[sharepoint]** hoặc "
                "**[power_automate]** vào Secrets của ứng dụng (Streamlit Cloud: *Manage app → Settings "
                "→ Secrets*; chạy trên máy: file `.streamlit/secrets.toml`). Hướng dẫn từng bước trong "
                "file `HUONG_DAN_SHAREPOINT.md` của repo. Trong lúc chờ, bạn vẫn dùng được mục 3 "
                "(sao lưu trên máy)."
            )
        else:
            if len(ds_ket_noi) > 1:
                chon = st.radio(
                    "Chọn cách kết nối", [k for k, _, _ in ds_ket_noi], horizontal=True,
                    format_func=lambda k: {"sharepoint": "Microsoft Graph", "power_automate": "Power Automate"}[k],
                    key="storage_backend",
                )
            else:
                chon = ds_ket_noi[0][0]
            khoa, cfg, lop = next(x for x in ds_ket_noi if x[0] == chon)
            try:
                ket_noi = lop(cfg)
                st.success(f"✅ Đã cấu hình: **{ket_noi.ten_hien_thi}**")
            except storage.LoiLuuTru as e:
                st.error(str(e))

    if ket_noi is not None and ket_noi.co_luu_file:
        with the_khung():
            section_header("2", "Lưu & tải file sao lưu trên SharePoint")
            l1, l2 = st.columns([3, 1])
            with l1:
                ten_ban_luu = st.text_input(
                    "Tên bản lưu", value=f"TKB_{date.today().strftime('%Y-%m-%d')}", key="storage_ten",
                    help="Trùng tên với bản đã có thì bản cũ bị ghi đè (SharePoint vẫn giữ lịch sử "
                         "phiên bản của file).",
                )
            with l2:
                st.write("")
                st.write("")
                luu_btn = st.button("💾 Lưu lên SharePoint", type="primary", width="stretch")
            if luu_btn:
                try:
                    with st.spinner("Đang lưu lên SharePoint..."):
                        duong_dan = ket_noi.luu(ten_ban_luu, storage.dong_goi(st.session_state))
                    st.success(f"✅ Đã lưu: `{duong_dan}` (kèm bản .xlsx cùng tên).")
                    st.session_state.pop("storage_ds", None)
                except (storage.LoiLuuTru, requests.RequestException) as e:
                    st.error(f"Lưu thất bại: {e}")

            st.divider()
            if isinstance(ket_noi, storage.PowerAutomate) and not ket_noi.co_the_tai():
                st.info("Để tải dữ liệu ngược từ SharePoint về, cấu hình thêm list_url và load_url "
                        "trong mục [power_automate] (xem hướng dẫn).")
            else:
                if st.button("🔄 Xem các bản đã lưu") or "storage_ds" in st.session_state:
                    try:
                        if "storage_ds" not in st.session_state:
                            with st.spinner("Đang đọc danh sách..."):
                                st.session_state.storage_ds = ket_noi.danh_sach()
                        ds = st.session_state.storage_ds
                        if not ds:
                            st.info("Chưa có bản lưu nào trên SharePoint.")
                        else:
                            t1, t2 = st.columns([3, 1])
                            with t1:
                                ban_chon = st.selectbox(
                                    "Chọn bản lưu", [x["ten"] for x in ds], key="storage_chon",
                                    format_func=lambda t: t + next(
                                        (f"  —  sửa lúc {x['sua_luc'][:16].replace('T', ' ')}"
                                         for x in ds if x["ten"] == t and x["sua_luc"]), ""),
                                )
                            with t2:
                                st.write("")
                                st.write("")
                                tai_btn = st.button("📂 Tải vào ứng dụng", width="stretch")
                            st.caption("⚠️ Tải bản lưu sẽ THAY THẾ toàn bộ dữ liệu đang có trong ứng dụng.")
                            if tai_btn:
                                with st.spinner("Đang tải..."):
                                    goi = ket_noi.tai(ban_chon)
                                st.session_state["_ghi_chu_storage"] = [f"✅ Đã tải bản lưu '{ban_chon}'."] + \
                                    storage.giai_nen(goi, st.session_state, TimetableResult, SchoolClass, ScheduleConfig)
                                st.rerun()
                    except (storage.LoiLuuTru, requests.RequestException, ValueError) as e:
                        st.error(f"Không đọc được dữ liệu từ SharePoint: {e}")

    # ------------------------------------------------------------------
    # Đồng bộ trực tiếp từng bảng <-> SharePoint List
    # ------------------------------------------------------------------
    TEN_BANG_VN = {
        "departments": "Tổ chuyên môn", "teachers": "Giáo viên", "classes": "Lớp học",
        "rooms": "Phòng đặc biệt", "activities": "Môn học & phân công",
        "grade_times": "Thời gian biểu theo khối/ngày", "exam_students": "Học sinh dự thi",
        "exam_rooms": "Phòng thi", "exam_subjects": "Môn thi",
    }
    st.session_state.grade_times = chuan_hoa_bang_gio(st.session_state.grade_times)
    ds_bang = [b for b in storage.LIST_MAC_DINH if b in st.session_state]
    cot_cua_bang = {b: [str(c) for c in st.session_state[b].columns] for b in ds_bang}
    ket_noi_list = ket_noi if (ket_noi is not None and ket_noi.co_dong_bo_list) else None
    ten_list_cua = {
        b: (ket_noi_list.ten_list(b) if ket_noi_list else storage.LIST_MAC_DINH[b]) for b in ds_bang
    }

    with the_khung():
        section_header(
            "2b", "Đồng bộ trực tiếp với SharePoint Lists",
            "Mỗi bảng nhập liệu tương ứng 1 List trên SharePoint, mỗi dòng = 1 mục (item). Cột của List "
            "được khớp theo <b>tên hiển thị</b> — không phân biệt dấu, hoa/thường, bỏ qua phần trong "
            "ngoặc (VD cột <i>Họ và tên</i> hay <i>Ho va ten</i> đều khớp <i>Họ và tên (không bắt buộc)</i>). "
            "Cột <i>Tiêu đề</i> mặc định của List không cần dùng — ứng dụng tự điền. Cách nhanh nhất để "
            "tạo đúng các List: tải file Excel mẫu bên dưới, rồi trong Microsoft Lists chọn "
            "<b>+ Danh sách mới → Từ Excel</b> cho từng sheet.",
        )
        st.dataframe(pd.DataFrame([
            {"Bảng trong ứng dụng": TEN_BANG_VN.get(b, b), "Tên List": ten_list_cua[b],
             "Các cột cần có": " | ".join(cot_cua_bang[b])}
            for b in ds_bang
        ]), width="stretch", hide_index=True)
        st.download_button(
            "📄 Tải file Excel mẫu để tạo List (mỗi List 1 sheet, kèm dữ liệu hiện tại)",
            data=_luoi(storage.mau_excel_tao_list, {b: st.session_state[b] for b in ds_bang}, ten_list_cua),
            file_name="mau_tao_sharepoint_lists.xlsx", width="stretch",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore"
        )

        if ket_noi_list is None:
            st.info(
                "Để đồng bộ với List, cấu hình 1 trong 2: **sp_url** trong mục [power_automate] (1 flow "
                "Power Automate chạy bằng tài khoản của bạn — dùng được với *Danh sách của tôi*, không "
                "cần admin), hoặc mục [sharepoint] (Microsoft Graph). Xem HUONG_DAN_SHAREPOINT.md."
            )
        else:
            bang_chon = st.multiselect(
                "Chọn bảng cần đồng bộ", ds_bang, default=ds_bang, key="list_bang_chon",
                format_func=lambda b: f"{TEN_BANG_VN.get(b, b)} ⇄ {ten_list_cua[b]}",
            )
            k1, k4, k2, k3 = st.columns(4)
            with k1:
                kiem_tra_btn = st.button("🔍 Kiểm tra List & cột", width="stretch")
            with k4:
                sua_ct_btn = st.button("🛠️ Tự tạo cột thiếu", width="stretch",
                                       help="Tạo các cột app cần mà List chưa có; đổi cột kiểu Số sang Một dòng "
                                            "văn bản nếu dữ liệu có chữ (VD Khối = 6 ESL). Khi ghi lên List app "
                                            "cũng tự làm việc này.")
            with k2:
                ghi_list_btn = st.button("⬆️ Ghi các bảng lên List", type="primary", width="stretch")
            with k3:
                doc_list_btn = st.button("⬇️ Đọc từ List vào ứng dụng", width="stretch")
            dong_y_ghi = st.checkbox(
                "Tôi hiểu: khi ghi, TOÀN BỘ mục cũ trong các List đã chọn sẽ bị thay bằng dữ liệu hiện tại "
                "của ứng dụng.", key="list_dong_y_ghi",
            )
            try:
                if kiem_tra_btn:
                    with st.spinner("Đang kiểm tra các List..."):
                        kq_kt = ket_noi_list.kiem_tra_list({b: cot_cua_bang[b] for b in bang_chon})
                        try:
                            _site = ket_noi_list.dia_chi_site()
                        except Exception:
                            _site = None
                    if _site and _site[0]:
                        st.info(f"🌐 Site SharePoint app đang dùng: **{_site[1] or 'site'}** — [{_site[0]}]({_site[0]}) "
                                "(các List như LopHoc, GiaoVien, TKB_CongBo đều nằm ở site này).")
                    st.dataframe(pd.DataFrame([
                        {"Bảng": TEN_BANG_VN.get(x["bang"], x["bang"]), "List": x["list"],
                         "Trạng thái": ("✅ Đủ cột" if not x["thieu"] else "⚠️ Thiếu cột") if x["co_list"]
                         else "❌ Không tìm thấy List",
                         "Cột thiếu": ", ".join(x["thieu"]) if x["co_list"] else "",
                         "Cột đã khớp": "; ".join(x["khop"])}
                        for x in kq_kt
                    ]), width="stretch", hide_index=True)
                if sua_ct_btn:
                    with st.spinner("Đang sửa cấu trúc các List..."):
                        for b in bang_chon:
                            try:
                                lam, loi = ket_noi_list.sua_cau_truc_bang(b, st.session_state[b])
                            except storage.LoiLuuTru as e:
                                lam, loi = [], [str(e)]
                            ten_b = f"{TEN_BANG_VN.get(b, b)} → List '{ten_list_cua[b]}'"
                            if lam:
                                st.success(f"✅ {ten_b}: đã {'; '.join(lam)}.")
                            for e in loi:
                                st.error(e)
                            if not lam and not loi:
                                st.info(f"✔️ {ten_b}: đã đủ cột, đúng kiểu.")
                if ghi_list_btn:
                    if not dong_y_ghi:
                        st.warning("Tick ô xác nhận bên dưới các nút trước khi ghi lên List.")
                    else:
                        tien_do = st.progress(0.0, text="Đang ghi lên SharePoint Lists...")
                        for n, b in enumerate(bang_chon, start=1):
                            so_dong, cb = ket_noi_list.ghi_list(b, st.session_state[b])
                            st.success(f"✅ {TEN_BANG_VN.get(b, b)} → List '{ten_list_cua[b]}': {so_dong} dòng.")
                            for c in cb:
                                (st.info if c.startswith("🛠️") else st.warning)(c)
                            tien_do.progress(n / max(len(bang_chon), 1))
                if doc_list_btn:
                    ghi_chu = []
                    with st.spinner("Đang đọc các List..."):
                        for b in bang_chon:
                            df_moi, cb = ket_noi_list.doc_list(b, cot_cua_bang[b])
                            if b == "grade_times":
                                df_moi = chuan_hoa_bang_gio(df_moi)
                            st.session_state[b] = df_moi
                            st.session_state.pop(f"editor_{b}", None)
                            ghi_chu.append(f"✅ Đã đọc {len(df_moi)} dòng từ List '{ten_list_cua[b]}' "
                                           f"vào bảng {TEN_BANG_VN.get(b, b)}.")
                            ghi_chu += [f"⚠️ {c}" for c in cb]
                    st.session_state["_ghi_chu_storage"] = ghi_chu
                    st.rerun()
            except (storage.LoiLuuTru, requests.RequestException) as e:
                st.error(f"Lỗi đồng bộ List: {e}")

    for gc in st.session_state.pop("_ghi_chu_storage", []):
        (st.warning if gc.startswith("⚠️") else st.success)(gc)

    with the_khung():
        section_header(
            "3", "Sao lưu trên máy (không cần SharePoint)",
            "Tải toàn bộ dữ liệu về máy dưới dạng file .json, hoặc khôi phục lại từ file đó.",
        )
        b1, b2 = st.columns(2)
        with b1:
            goi_may = storage.dong_goi(st.session_state)
            st.download_button(
                "📥 Tải file sao lưu (.json)",
                data=json.dumps(goi_may, ensure_ascii=False, indent=1).encode("utf-8"),
                file_name=f"{storage.ten_file_an_toan(st.session_state.get('storage_ten', 'TKB'))}.json",
                mime="application/json", width="stretch", on_click="ignore"
            )
            st.download_button(
                "📊 Tải bản Excel (mỗi bảng 1 sheet)", data=_luoi(storage.sang_excel, goi_may),
                file_name="du_lieu_tkb.xlsx", width="stretch",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore"
            )
        with b2:
            file_sao_luu = st.file_uploader("📤 Khôi phục từ file sao lưu (.json)", type=["json"],
                                            key="up_sao_luu")
            if file_sao_luu is not None:
                marker = f"{file_sao_luu.name}:{file_sao_luu.size}"
                if st.session_state.get("_imported_sao_luu") != marker:
                    try:
                        goi = json.loads(file_sao_luu.getvalue().decode("utf-8-sig"))
                        ghi_chu = storage.giai_nen(goi, st.session_state, TimetableResult, SchoolClass, ScheduleConfig)
                        st.session_state["_imported_sao_luu"] = marker
                        st.session_state["_ghi_chu_storage"] = [f"✅ Đã khôi phục từ '{file_sao_luu.name}'."] + ghi_chu
                        st.rerun()
                    except (ValueError, storage.LoiLuuTru) as e:
                        st.error(f"Không khôi phục được: {e}")

# ---------------------------------------------------------------------
# MODULE 5 — Tài khoản & Công bố (chỉ admin)
# ---------------------------------------------------------------------
elif module == "👥 Tài khoản & Công bố":
    with the_khung():
        section_header(
            "1", "Công bố cho người dùng",
            "Người dùng (user) chỉ xem được dữ liệu admin đã <b>công bố</b>: thời khoá biểu, kết quả "
            "phòng thi, lịch dạy thay (kèm các bảng dữ liệu). Mỗi lần công bố thay bản cũ; người dùng "
            "đang mở app sẽ thấy bản mới ở lần thao tác kế tiếp.",
        )
        kho = _kho_cong_bo()
        goi_cb = kho["goi"]
        if goi_cb:
            kq_cb = goi_cb.get("ket_qua", {})
            st.success(
                f"📢 Đang công bố bản lúc **{str(goi_cb.get('thoi_gian_luu', '')).replace('T', ' ')[:16]}**"
                + (f" — bởi {goi_cb['nguoi_cong_bo']}" if goi_cb.get("nguoi_cong_bo") else "")
                + f" · TKB: {'có' if kq_cb.get('tkb') else 'chưa có'}"
                + f" · Phòng thi: {len(kq_cb.get('phong_thi', {}))} môn"
                + f" · Dạy thay: {len(kq_cb.get('day_thay', {}))} ngày"
            )
        else:
            st.info("Chưa có bản công bố nào — người dùng đang không xem được dữ liệu.")
            if kho.get("loi_nap"):
                st.caption(f"Lần nạp từ SharePoint gần nhất bị lỗi: {kho['loi_nap']}")

        ket_qua_hien_tai = st.session_state.get("result")
        if not ket_qua_hien_tai or ket_qua_hien_tai.status in ("INFEASIBLE", "ERROR"):
            st.warning("Phiên của bạn chưa có thời khoá biểu xếp thành công — công bố lúc này người dùng "
                       "sẽ không thấy thời khoá biểu.")
        if not _ds_ket_noi_luu_tru():
            st.warning("Chưa cấu hình SharePoint: bản công bố chỉ nằm trên máy chủ ứng dụng và sẽ MẤT khi "
                       "Streamlit khởi động lại app. Nên cấu hình SharePoint (module ☁️) để lưu bền.")
        elif not any(kn.co_luu_file for kn in _ds_ket_noi_luu_tru()):
            st.caption(f"Bản công bố sẽ lưu vào SharePoint List **{storage.LIST_MAC_DINH['cong_bo']}** "
                       "(cần 1 cột 'NoiDung' kiểu Nhiều dòng văn bản).")

        def _dang_len_teams():
            """Tạo tệp TKB / coi thi rồi gửi flow Teams; hiện kết quả."""
            moc = teams.bay_gio_vn()
            with st.spinner("Đang tạo tệp và đăng lên Teams..."):
                tep, ghi_chu = tao_tep_dang_teams(st.session_state, school_name, moc)
                for g in ghi_chu:
                    st.warning(g)
                if not tep:
                    st.error("Không có tệp nào để đăng lên Teams.")
                    return
                thong_diep = teams.tao_thong_diep(
                    f"📅 {school_name + ' — ' if school_name else ''}Thời khoá biểu / lịch mới đã được công bố",
                    [f"Áp dụng từ: {st.session_state.tuan_bat_dau.strftime('%d/%m/%Y')}",
                     f"Công bố bởi {NGUOI_DUNG['ten']} lúc {moc.strftime('%H:%M %d/%m/%Y')}"],
                    [t for t, _ in tep], CAU_HINH_TEAMS["thu_muc"], CAU_HINH_TEAMS["app_url"],
                )
                try:
                    if CAU_HINH_TEAMS["che_do"] == "graph":
                        # bài đăng kiểu Teams: ảnh TKB nhúng + thẻ tệp
                        tep_da_luu = teams.luu_tep(CAU_HINH_TEAMS, tep)
                        anh = anh_tkb_lop(st.session_state, st.session_state.get("teams_lop_anh", []), school_name)
                        bai = teams.tao_bai_dang(
                            f"📅 {school_name + ' — ' if school_name else ''}Thời khoá biểu mới",
                            [f"Áp dụng từ: {st.session_state.tuan_bat_dau.strftime('%d/%m/%Y')} — công bố bởi "
                             f"{NGUOI_DUNG['ten']} lúc {moc.strftime('%H:%M %d/%m/%Y')}"],
                            anh, tep_da_luu, CAU_HINH_TEAMS["app_url"],
                        )
                        teams.dang_tin(CAU_HINH_TEAMS, bai)
                        so_the = len(bai.get("attachments", []))
                        st.success(f"📤 Đã lưu {len(tep)} tệp vào thư mục '{CAU_HINH_TEAMS['thu_muc']}' và đăng bài "
                                   f"lên kênh Teams ({len(anh)} ảnh TKB, {so_the} thẻ tệp).")
                        if so_the < len(tep):
                            st.warning("Một số tệp không hiện dạng thẻ (flow chưa trả về ETag) — bài đăng dùng đường "
                                       "link thay thế. Xem bước 'Append to array variable' trong TEAMS.md.")
                    else:
                        teams.gui(CAU_HINH_TEAMS, tep, thong_diep)
                        st.success(f"📤 Đã đăng {len(tep)} tệp lên Teams (thư mục '{CAU_HINH_TEAMS['thu_muc']}') "
                                   "và gửi thông báo vào kênh.")
                except storage.LoiLuuTru as e:
                    st.error(f"Đăng Teams thất bại: {e}")

        dang_teams = False
        if CAU_HINH_TEAMS:
            if CAU_HINH_TEAMS.get("loi_cau_hinh"):
                st.warning(f"Cấu hình [teams] chưa đúng: {CAU_HINH_TEAMS['loi_cau_hinh']} — đang dùng chế độ đơn giản.")
            dang_teams = st.checkbox(
                f"📤 Đồng thời đăng lên Microsoft Teams (thư mục '{CAU_HINH_TEAMS['thu_muc']}' + "
                + ("bài đăng có ảnh TKB và thẻ tệp)" if CAU_HINH_TEAMS["che_do"] == "graph" else "tin nhắn thông báo)"),
                value=True, key="cb_dang_teams",
            )
            if CAU_HINH_TEAMS["che_do"] == "graph":
                ds_lop_anh = [c.name for c in (st.session_state.get("result_classes") or [])]
                st.multiselect(
                    "🖼️ Lớp hiện ảnh thời khoá biểu ngay trong bài đăng (nên chọn ít, VD 1–4 lớp)",
                    ds_lop_anh, default=ds_lop_anh[:2], key="teams_lop_anh",
                    help="Toàn bộ các lớp vẫn nằm trong tệp PDF/Excel đính kèm.",
                )
        else:
            st.caption("📤 Muốn tự đăng thời khoá biểu lên Teams khi công bố: xem hướng dẫn TEAMS.md (mục [teams] trong Secrets).")

        cb1, cb2, cb3 = st.columns(3)
        with cb1:
            if st.button("📢 Công bố dữ liệu hiện tại", type="primary", width="stretch"):
                goi_moi = storage.dong_goi(st.session_state)
                goi_moi["nguoi_cong_bo"] = NGUOI_DUNG["ten"]
                with st.spinner("Đang công bố..."):
                    da_luu, loi = cong_bo(goi_moi)
                st.session_state["_ban_cong_bo_da_nap"] = goi_moi["thoi_gian_luu"]
                st.success("✅ Đã công bố. Đã lưu: " + " · ".join(da_luu))
                for e in loi:
                    st.warning(e)
                if dang_teams:
                    _dang_len_teams()
        with cb2:
            if st.button("📥 Nạp bản công bố vào phiên của tôi", width="stretch",
                         disabled=not goi_cb,
                         help="Thay dữ liệu đang sửa trong phiên của bạn bằng bản đang công bố."):
                storage.giai_nen(goi_cb, st.session_state, TimetableResult, SchoolClass, ScheduleConfig)
                st.session_state["_ban_cong_bo_da_nap"] = goi_cb.get("thoi_gian_luu")
                st.rerun()
        with cb3:
            if st.button("🔄 Nạp lại từ SharePoint", width="stretch",
                         help="Đọc lại bản công bố đang lưu trên SharePoint (VD sau khi app khởi động lại)."):
                with st.spinner("Đang đọc SharePoint..."):
                    goi_sp = nap_ban_cong_bo(bat_buoc=True)
                if goi_sp:
                    st.success("✅ Đã nạp bản công bố từ SharePoint.")
                else:
                    st.error("Không đọc được bản công bố từ SharePoint. " + (kho.get("loi_nap") or ""))
        if CAU_HINH_TEAMS and st.button("📤 Chỉ đăng lên Teams (không công bố lại)",
                                        help="VD khi lần đăng trước bị lỗi."):
            _dang_len_teams()

    with the_khung():
        section_header(
            "2", "Tài khoản & phân quyền",
            "Thêm / khoá / xoá tài khoản, đặt lại mật khẩu và gán vai trò ngay trên app. Lưu trên SharePoint cùng "
            "dữ liệu (mật khẩu chỉ lưu <b>mã băm</b>, không ai xem được). Giáo viên không thấy phần này.",
        )
        st.dataframe(pd.DataFrame([
            {"Chức năng": "📅 Thời khoá biểu", "Quản trị": "✏️ Toàn quyền", "Quản lý TKB & dạy thay": "✏️ Sửa, xếp lịch",
             "Quản lý phòng thi": "—", "Giáo viên": "👁️ Xem lịch của mình"},
            {"Chức năng": "🔄 Dạy thay", "Quản trị": "✏️ Toàn quyền", "Quản lý TKB & dạy thay": "✏️ Phân công",
             "Quản lý phòng thi": "—", "Giáo viên": "👁️ Xem"},
            {"Chức năng": "🪑 Phòng thi (kể cả thi tốt nghiệp)", "Quản trị": "✏️ Toàn quyền",
             "Quản lý TKB & dạy thay": "—", "Quản lý phòng thi": "✏️ Nhập liệu, xếp phòng, in", "Giáo viên": "👁️ Xem lịch coi thi"},
            {"Chức năng": "☁️ SharePoint · 👥 Tài khoản & Công bố", "Quản trị": "✏️ Toàn quyền",
             "Quản lý TKB & dạy thay": "—", "Quản lý phòng thi": "—", "Giáo viên": "—"},
        ]), width="stretch", hide_index=True)
        quan_ly_tai_khoan()

    with the_khung():
        section_header(
            "3", "Đăng nhập nâng cao (Secrets)",
            "Đăng nhập bằng tài khoản Microsoft / mã gửi qua email, và tài khoản dự phòng khai báo trong <b>Secrets</b> "
            "(Streamlit Cloud: Manage app → Settings → Secrets).",
        )

        st.markdown("**🟦 Đăng nhập bằng tài khoản Microsoft (email Outlook của trường)**")
        if DANG_NHAP_MS:
            st.success("Đã bật — giáo viên bấm 'Đăng nhập bằng tài khoản Microsoft của trường'.")
            st.dataframe(pd.DataFrame([
                {"Quy tắc": "Email là admin", "Giá trị": ", ".join(sorted(PHAN_QUYEN["admin_emails"])) or "— (chưa có!)"},
                {"Quy tắc": "Tên miền là user", "Giá trị": ", ".join(sorted(PHAN_QUYEN["domains"])) or "—"},
                {"Quy tắc": "Email user thêm", "Giá trị": ", ".join(sorted(PHAN_QUYEN["user_emails"])) or "—"},
            ]), width="stretch", hide_index=True)
            if not PHAN_QUYEN["domains"] and not PHAN_QUYEN["user_emails"]:
                st.warning("Chưa giới hạn tên miền: MỌI tài khoản Microsoft đăng nhập được đều thành user. "
                           "Nên khai báo domains = [\"tenmien-truong.edu.vn\"] trong mục [phan_quyen].")
            if not PHAN_QUYEN["admin_emails"] and not any(t["vai_tro"] == "admin" for t in TAI_KHOAN.values()):
                st.error("Chưa có admin nào: khai báo admin_emails trong mục [phan_quyen].")
        else:
            st.info("Chưa bật. Cách bật: xem file PHAN_QUYEN.md (tạo App Registration trên Microsoft Entra, "
                    "rồi dán mục [auth] và [phan_quyen] vào Secrets).")
            if st.button("🎲 Tạo cookie_secret ngẫu nhiên"):
                import secrets as _sec
                st.code(f'cookie_secret = "{_sec.token_urlsafe(32)}"', language="toml")

        st.markdown("**📨 Đăng nhập bằng mã gửi qua email trường** (không cần quyền admin Microsoft)")
        if DANG_NHAP_OTP:
            st.success("Đã bật — giáo viên nhập email trường, nhận mã 6 số trong Outlook để đăng nhập. "
                       "Quyền admin/user theo quy tắc email dưới đây.")
            st.dataframe(pd.DataFrame([
                {"Quy tắc": "Email là admin", "Giá trị": ", ".join(sorted(PHAN_QUYEN["admin_emails"])) or "— (chưa có!)"},
                {"Quy tắc": "Tên miền là user", "Giá trị": ", ".join(sorted(PHAN_QUYEN["domains"])) or "—"},
                {"Quy tắc": "Email user thêm", "Giá trị": ", ".join(sorted(PHAN_QUYEN["user_emails"])) or "—"},
            ]), width="stretch", hide_index=True)
            if not PHAN_QUYEN["admin_emails"] and not any(t["vai_tro"] == "admin" for t in TAI_KHOAN.values()):
                st.error("Chưa có admin nào: khai báo admin_emails trong mục [phan_quyen].")
            if not PHAN_QUYEN["domains"] and not PHAN_QUYEN["user_emails"]:
                st.warning("Chưa giới hạn tên miền: email bất kỳ cũng nhận được mã và thành user. "
                           "Khai báo domains = [\"tenmien-truong.edu.vn\"] trong mục [phan_quyen].")
        else:
            st.info("Chưa bật. Tạo flow gửi mã (xem PHAN_QUYEN.md, mục C) rồi thêm otp_url vào [phan_quyen].")

        st.markdown("**🔐 Tài khoản trong Secrets** — không bắt buộc, dùng làm admin dự phòng (luôn đăng nhập được, "
                    "kể cả khi SharePoint lỗi)")
        if TAI_KHOAN_SECRETS:
            st.dataframe(pd.DataFrame([
                {"Tên đăng nhập": tk["ten_dn"], "Tên hiển thị": tk["ten"], "Vai trò": TEN_VAI_TRO[tk["vai_tro"]],
                 "Mật khẩu": "mã băm ✅" if tk.get("password_hash") else "chữ thường ⚠️"}
                for tk in TAI_KHOAN_SECRETS.values()
            ]), width="stretch", hide_index=True)
        else:
            st.caption("Chưa có. Mẫu khai báo trong Secrets:")
            st.code(
                '[phan_quyen.users.admin]\nname = "Quản trị viên"\nrole = "admin"\npassword_hash = "..."',
                language="toml",
            )

        st.markdown("**🔑 Tạo mã băm mật khẩu** (dán vào `password_hash` trong Secrets):")
        with st.form("form_bam_mat_khau", clear_on_submit=True):
            mk_moi = st.text_input("Mật khẩu mới", type="password")
            mk_lai = st.text_input("Nhập lại mật khẩu", type="password")
            tao_bam = st.form_submit_button("Tạo mã băm")
        if tao_bam:
            if len(mk_moi) < 8:
                st.error("Mật khẩu cần ít nhất 8 ký tự.")
            elif mk_moi != mk_lai:
                st.error("Hai lần nhập không khớp.")
            else:
                st.code(f'password_hash = "{auth.bam_mat_khau(mk_moi)}"', language="toml")
                st.caption("Mật khẩu không được lưu ở đâu cả — chỉ mã băm này được dùng để kiểm tra.")

# ---------------------------------------------------------------------
# MODULE — Lịch của tôi (giáo viên): TKB cá nhân, TKB lớp chủ nhiệm,
# lịch coi thi, lịch dạy thay liên quan. User chỉ thấy module này.
# ---------------------------------------------------------------------
elif module == "👤 Lịch của tôi":
    gv_df = st.session_state.teachers
    ds_ten_gv = [t for t in gv_df["Tên giáo viên"].dropna().astype(str).tolist() if t.strip()]
    ban_do_email = gv_theo_email(gv_df)
    thong_tin = ban_do_email.get(NGUOI_DUNG.get("ten_dn", ""), {})

    if LA_ADMIN:
        mac_dinh = ds_ten_gv.index(thong_tin["ten"]) if thong_tin.get("ten") in ds_ten_gv else 0
        ten_gv = st.selectbox("👁️ (Admin) Xem lịch của giáo viên", ds_ten_gv, index=mac_dinh,
                              key="cuatoi_chon_gv") if ds_ten_gv else ""
        dong_gv = gv_df[gv_df["Tên giáo viên"].astype(str) == ten_gv]
        lop_cn = "" if dong_gv.empty or _o_trong(dong_gv.iloc[0].get("Lớp chủ nhiệm")) \
            else str(dong_gv.iloc[0]["Lớp chủ nhiệm"]).strip()
    else:
        ten_gv, lop_cn = thong_tin.get("ten", ""), thong_tin.get("lop_cn", "")

    if not ten_gv:
        st.warning(
            f"Email **{NGUOI_DUNG.get('ten_dn', '')}** chưa được gắn với giáo viên nào trong dữ liệu đã "
            "công bố. Nhờ admin điền email này vào cột **Email** của bảng Giáo viên rồi công bố lại."
        )
    else:
        st.markdown(
            f'<div class="section-title"><h3>👤 {html.escape(ten_gv)}'
            + (f' — Chủ nhiệm lớp {html.escape(lop_cn)}' if lop_cn else "") + '</h3></div>',
            unsafe_allow_html=True,
        )
        kq = st.session_state.get("result")
        co_tkb = kq is not None and kq.status not in ("INFEASIBLE", "ERROR") \
            and st.session_state.get("result_config") is not None
        tid = slugify(ten_gv, "gv_")
        gt_df = st.session_state.get("grade_times")
        tuan = st.session_state.tuan_bat_dau
        tab_toi, tab_cn, tab_thi, tab_thay = st.tabs([
            "📅 TKB của tôi", f"🏫 Lớp chủ nhiệm{': ' + lop_cn if lop_cn else ''}",
            "🪑 Lịch coi thi", "🔄 Dạy thay",
        ])

        with tab_toi:
            if not co_tkb:
                st.info("Chưa có thời khoá biểu được công bố.")
            else:
                lop_ten = {c.id: c.name for c in st.session_state.result_classes}
                luoi, gio_o = luoi_tkb(
                    kq, st.session_state.result_classes, st.session_state.result_config,
                    lambda l: tid in l.teacher_ids,
                    lambda l: f"{ten_mon_gv(l)} — {', '.join(lop_ten.get(c, c) for c in l.class_ids)}",
                    gt_df, tuan,
                )
                so_tiet = sum(1 for l in kq.lessons if tid in l.teacher_ids)
                st.caption(f"Tổng số tiết/tuần: **{so_tiet}**")
                st.markdown(bang_tkb_html(luoi), unsafe_allow_html=True)
                cfg_kq = st.session_state.result_config
                d1, d2, _ = st.columns([1, 1, 2])
                with d1:
                    st.download_button(
                        "📄 PDF", width="stretch", mime="application/pdf",
                        file_name=f"tkb_{slugify(ten_gv)}.pdf", key="pdf_tkb_toi",
                        data=(lambda ts_: timetable_to_pdf_bytes(
                            ts_["lop_gv"], cfg_kq, ts_["bai"],
                            {d: nhan_ngay_thuc_te(d, tuan) for d in cfg_kq.days}, {},
                            school_name=school_name, cell_times_by_class={f"gv::{tid}": gio_o},
                            tien_to_tieu_de="Thời khoá biểu GV", phu_theo_o=ts_["phu_theo_o"],
                            thong_tin_by_class=ts_["thong_tin_by_class"], lop_day_by_class=ts_["lop_day_by_class"],
                            **tham_so_in(),
                        ))(pdf_gv_tham_so(kq, st.session_state.result_classes, [tid], {tid: ten_gv})), on_click="ignore"
                    )
                with d2:
                    st.download_button(
                        "📊 Excel", width="stretch", key="xls_tkb_toi",
                        data=_luoi(df_to_excel_bytes, luoi.reset_index().rename(columns={"index": "Tiết"}), "TKB"),
                        file_name=f"tkb_{slugify(ten_gv)}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore"
                    )

        with tab_cn:
            lop_obj = next((c for c in (st.session_state.get("result_classes") or []) if c.name == lop_cn), None)
            if not lop_cn:
                st.info("Bạn chưa được phân công chủ nhiệm lớp nào (cột Lớp chủ nhiệm trong bảng Giáo viên).")
            elif not co_tkb or lop_obj is None:
                st.info(f"Chưa có thời khoá biểu được công bố cho lớp {lop_cn}.")
            else:
                ten_gv_theo_id = {slugify(n, "gv_"): n for n in ds_ten_gv}
                luoi, gio_o = luoi_tkb(
                    kq, st.session_state.result_classes, st.session_state.result_config,
                    lambda l: lop_obj.id in l.class_ids,
                    lambda l: f"{ten_mon_tiet(l)} ({', '.join(ten_gv_theo_id.get(t, t) for t in l.teacher_ids)})",
                    gt_df, tuan,
                )
                st.markdown(bang_tkb_html(luoi), unsafe_allow_html=True)
                cfg_kq = st.session_state.result_config
                st.download_button(
                    "📄 PDF lớp chủ nhiệm", mime="application/pdf", key="pdf_tkb_cn",
                    file_name=f"tkb_lop_{slugify(lop_cn)}.pdf",
                    data=timetable_to_pdf_bytes([lop_obj], cfg_kq, kq.lessons, {d: nhan_ngay_thuc_te(d, tuan) for d in cfg_kq.days}, ten_gv_theo_id, school_name=school_name, cell_times_by_class={lop_obj.id: gio_o}, ten_mon=ten_mon_tiet, **tham_so_in()), on_click="ignore"
                )

        with tab_thi:
            ct_df = st.session_state.get("exam_proctors")
            if ct_df is None or ct_df.empty:
                st.info("Chưa có lịch coi thi được công bố.")
            else:
                cot_gt = [c for c in ct_df.columns if str(c).startswith("Giám thị")]
                dong = []
                for _, r in ct_df.iterrows():
                    ten_gt = [str(r[c]).strip() for c in cot_gt if not _o_trong(r[c])]
                    if ten_gv in ten_gt:
                        dong.append({
                            "Ngày thi": r.get("Ngày thi", ""), "Ca thi": r.get("Ca thi", ""),
                            "Môn thi": r.get("Môn thi", ""), "Phòng": r.get("Phòng", ""),
                            "Coi cùng": ", ".join(t for t in ten_gt if t != ten_gv),
                        })
                if not dong:
                    st.success("Bạn không có lịch coi thi.")
                else:
                    dong.sort(key=lambda x: er._khoa_ngay_ca(x["Ngày thi"], x["Ca thi"]))
                    df_thi = pd.DataFrame(dong)
                    st.caption(f"Số buổi coi thi: **{len(dong)}**")
                    st.dataframe(df_thi, width="stretch", hide_index=True)
                    st.download_button(
                        "📊 Excel lịch coi thi", key="xls_coi_thi_toi",
                        data=_luoi(df_to_excel_bytes, df_thi, "Lich_coi_thi"),
                        file_name=f"coi_thi_{slugify(ten_gv)}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore"
                    )

        with tab_thay:
            dong = []
            for ban_ghi in st.session_state.get("substitutions", {}).values():
                for pc in ban_ghi.get("phan_cong", []):
                    if pc.get("gv_thay") == ten_gv or ban_ghi.get("gv_nghi") == ten_gv:
                        dong.append({
                            "Ngày": ban_ghi.get("ngay_hien_thi", ""), "Tiết": pc.get("tiet"),
                            "Lớp": pc.get("lop"), "Môn": pc.get("mon"),
                            "Vai trò": "Dạy thay" if pc.get("gv_thay") == ten_gv else "Nghỉ (có người dạy thay)",
                            "GV nghỉ / GV dạy thay": ban_ghi.get("gv_nghi") if pc.get("gv_thay") == ten_gv
                            else (pc.get("gv_thay") or "— chưa phân công —"),
                        })
            if dong:
                st.dataframe(pd.DataFrame(dong), width="stretch", hide_index=True)
            else:
                st.success("Không có lịch dạy thay liên quan đến bạn.")

hien_chan_trang()

# ---------------------------------------------------------------------
# TỰ ĐỘNG LƯU (cuối mỗi lần chạy): dữ liệu/cấu hình của admin đổi so với lần
# lưu trước -> lưu bản nháp (bộ nhớ + file ngay, SharePoint ở luồng nền).
# Lần chạy đầu của phiên chỉ ghi nhận mốc, không lưu.
# ---------------------------------------------------------------------
if LA_ADMIN:
    try:
        _goi_tl = storage.dong_goi(st.session_state)
        _vt_tl = van_tay_goi(_goi_tl)
        if "_van_tay_da_luu" not in st.session_state:
            st.session_state["_van_tay_da_luu"] = _vt_tl
        elif _vt_tl != st.session_state["_van_tay_da_luu"]:
            _goi_tl["nguoi_luu"] = NGUOI_DUNG["ten"]
            if nap_sharepoint_loi():   # SharePoint chưa đọc được: chỉ giữ bản tạm trên máy chủ
                luu_tam_cuc_bo(_goi_tl)
            else:
                tu_dong_luu(_goi_tl)
            st.session_state["_van_tay_da_luu"] = _vt_tl
            st.session_state["_ban_cong_bo_da_nap"] = _goi_tl["thoi_gian_luu"]
    except Exception as _e_tl:  # tự động lưu lỗi không được làm sập trang
        st.caption(f"⚠️ Tự động lưu lỗi: {_e_tl}")
