"""ĐỢT THI — mỗi kỳ thi (VD Cuối kì I 2026-2027) là 1 đợt: lưu trọn dữ liệu kỳ thi để sau này mở lại xem lịch sử,
ghép điểm, tra cứu.

Dữ liệu của 1 đợt = các bảng kỳ thi + cài đặt xếp phòng + kết quả (phòng đã xếp, danh sách chốt lúc in, dữ liệu ghép
điểm, bảng điểm, mã gán). Dữ liệu chung của trường (TKB, GV, lớp, phòng của trường) KHÔNG thuộc đợt.
Không chứa streamlit (lớp nghiệp vụ / dữ liệu).
"""
from __future__ import annotations

import hashlib
import json
import re
from datetime import datetime

import pandas as pd

import storage

# bảng nhập liệu thuộc kỳ thi
BANG_DOT = ["exam_students", "exam_rooms", "exam_subjects", "exam_proctors", "tn_hoc_sinh", "tn_phong", "tl_hoc_sinh",
            "tl_phong_lop", "tl_ke_hoach", "lich_kt", "lich_kt_tai_lop", "lich_coi_thi", "lcl_phong_uu", "lich_mon_phu"]
# danh sách học sinh — giữ lại khi tạo đợt mới "trống"
BANG_GIU_KHI_MOI = ["exam_students", "tn_hoc_sinh", "tl_hoc_sinh"]
KET_QUA_DOT = list(storage.KET_QUA_PHIEN) + ["exam_results", "exam_all_students"]
_TIEN_TO_CH = ("exam_", "tn_", "tl_", "lkl_", "lcl_", "tv_")
LOAI_DOT = ["Giữa kì I", "Cuối kì I", "Giữa kì II", "Cuối kì II", "Thi thử tốt nghiệp", "Khác"]
PHIEN_BAN_KHO = 1


def _la_cau_hinh_dot(k) -> bool:
    return isinstance(k, str) and k.startswith(_TIEN_TO_CH) and storage.la_khoa_cau_hinh(k)


def chup(ss) -> dict:
    """Ảnh chụp dữ liệu kỳ thi đang làm (JSON được)."""
    snap = {"bang": {k: storage._ma_hoa(ss[k]) for k in BANG_DOT if isinstance(ss.get(k), pd.DataFrame)},
            "cau_hinh": {k: ss[k] for k in list(ss.keys()) if _la_cau_hinh_dot(k)},
            "ket_qua": {k: storage._ma_hoa(ss[k]) for k in KET_QUA_DOT if ss.get(k) not in (None, {}, [])}}
    return json.loads(json.dumps(snap, default=storage._mac_dinh_json, ensure_ascii=False))


def _bo_ky(x):
    """Bỏ các trường 'ky' (mã nhận diện nội bộ, tính lại sau mỗi lần nạp) khi so dữ liệu."""
    if isinstance(x, dict):   # 'ky' = mã nội bộ · 'kieu' = kiểu cột (int64/Int64/float chỉ khác cách lưu, giá trị như nhau)
        return {k: _bo_ky(v) for k, v in x.items() if k not in ("ky", "kieu")}
    if isinstance(x, list):
        return [_bo_ky(v) for v in x]
    if isinstance(x, float) and x.is_integer():
        return int(x)
    return x


def van_tay(snap: dict) -> str:
    return hashlib.md5(json.dumps(_bo_ky(snap), sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def tom_tat(ss) -> dict:
    """Vài con số nhận diện đợt (hiện ở danh sách đợt)."""
    def n(df, cot=None):
        return int(len(df)) if isinstance(df, pd.DataFrame) else 0
    tl, lc = ss.get("tl_kq"), ss.get("lcl_kq")
    phong = set()
    for kq in (tl, lc):
        if isinstance(kq, dict) and isinstance(kq.get("phong"), pd.DataFrame) and "Phòng" in kq["phong"].columns:
            phong |= set(kq["phong"]["Phòng"].astype(str))
    bd = ss.get("gd_bang_luu") if isinstance((ss.get("gd_bang_luu") or {}).get("hs"), pd.DataFrame) else None
    chot = ss.get("ds_da_in") if isinstance(ss.get("ds_da_in"), dict) else None
    return {"hoc_sinh": max(n(ss.get("tl_hoc_sinh")), n(ss.get("exam_students")), n(ss.get("tn_hoc_sinh"))),
            "lich": n(ss.get("lich_kt")), "phong": len(phong),
            "chot_in": (chot or {}).get("thoi_gian", ""),
            "ghep_diem": len(bd["hs"]) if bd is not None else 0, "loi_ghep": (bd or {}).get("so_loi", 0) if bd is not None else 0}


def xoa_du_lieu_dot(ss, giu: list[str] | None = None):
    """Xoá dữ liệu kỳ thi khỏi phiên (trước khi mở đợt khác / tạo đợt trống). `giu`: bảng giữ lại."""
    giu = set(giu or [])
    for k in BANG_DOT:
        if k not in giu:
            ss.pop(k, None)
    for k in KET_QUA_DOT:
        ss.pop(k, None)
    for k in [k for k in list(ss.keys()) if _la_cau_hinh_dot(k)]:
        ss.pop(k, None)
    # dữ liệu ghép điểm đang nạp + trạng thái bảng sửa / bộ nhớ kiểm tra mẫu
    for k in [k for k in list(ss.keys()) if isinstance(k, str) and (
            k.startswith(("gd_", "ck_", "editor_tn_", "editor_tl_", "editor_exam_", "editor_lich", "editor_lcl",
                          "_imported_tn", "_gd_", "_tl_up", "_dshs_nm", "_mau_kiem", "th_"))
            or k in [f"editor_{b}" for b in BANG_DOT])]:
        if k in ("gd_nguon",):
            ss.pop(k, None)
        elif not k.startswith(("gd_kt_", "gd_tai")):
            ss.pop(k, None)
    for k in giu:   # bảng giữ lại: bỏ trạng thái bảng sửa cũ để hiện đúng dữ liệu
        ss.pop(f"editor_{k}", None)


def khoi_phuc(ss, snap: dict):
    """Nạp 1 đợt vào phiên (thay toàn bộ dữ liệu kỳ thi đang làm)."""
    xoa_du_lieu_dot(ss)
    for k, v in (snap.get("bang") or {}).items():
        if k in BANG_DOT:
            ss[k] = storage._giai_ma(v)
    for k, v in (snap.get("cau_hinh") or {}).items():
        if _la_cau_hinh_dot(k):
            ss[k] = v
    for k, v in (snap.get("ket_qua") or {}).items():
        if k in KET_QUA_DOT:
            try:
                ss[k] = storage._giai_ma(v)
            except (ValueError, TypeError, KeyError):
                pass


def ma_dot(ten: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", storage.khoa_cot(ten) if hasattr(storage, "khoa_cot") else ten.lower()).strip("_")
    return f"{s or 'dot'}_{datetime.now(storage.GIO_VN).strftime('%Y%m%d%H%M%S')}"


def kho_trong() -> dict:
    return {"phien_ban": PHIEN_BAN_KHO, "thoi_gian_luu": "", "dot": {}}


def luu_vao_kho(kho: dict, ma: str, meta: dict, snap: dict) -> dict:
    """Ghi (đè) 1 đợt vào kho. -> kho mới (không sửa kho cũ)."""
    moi = json.loads(json.dumps(kho or kho_trong()))
    bay_gio = datetime.now(storage.GIO_VN).strftime("%d/%m/%Y %H:%M")
    cu = moi["dot"].get(ma, {}).get("meta", {})
    moi["dot"][ma] = {"meta": {**cu, **meta, "luu_luc": bay_gio, "van_tay": van_tay(snap)}, "du_lieu": snap}
    moi["thoi_gian_luu"] = datetime.now(storage.GIO_VN).replace(tzinfo=None).isoformat(timespec="seconds")
    return moi


def xoa_khoi_kho(kho: dict, ma: str) -> dict:
    moi = json.loads(json.dumps(kho or kho_trong()))
    moi["dot"].pop(ma, None)
    moi["thoi_gian_luu"] = datetime.now(storage.GIO_VN).replace(tzinfo=None).isoformat(timespec="seconds")
    return moi


def bang_dot(kho: dict, hien_tai: str | None) -> pd.DataFrame:
    """Danh sách đợt (mới nhất trước) để hiển thị."""
    dong = []
    for ma, d in (kho or {}).get("dot", {}).items():
        m = d.get("meta", {})
        t = m.get("tom_tat", {})
        dong.append({"Đợt thi": m.get("ten", ma), "Năm học": m.get("nam_hoc", ""), "Loại": m.get("loai", ""),
                     "Trạng thái": ("▶️ Đang mở · " if ma == hien_tai else "") + ("🔒 Đã khoá" if m.get("khoa") else "✏️ Đang làm"),
                     "Học sinh": t.get("hoc_sinh", 0), "Phòng": t.get("phong", 0),
                     "Chốt in": t.get("chot_in", "") or "—",
                     "Ghép điểm": (f"{t.get('ghep_diem', 0)} HS" + (f" · {t.get('loi_ghep')} lỗi" if t.get("loi_ghep") else ""))
                     if t.get("ghep_diem") else "—",
                     "Tạo lúc": m.get("tao_luc", ""), "Lưu lúc": m.get("luu_luc", ""), "_ma": ma})
    df = pd.DataFrame(dong, columns=["Đợt thi", "Năm học", "Loại", "Trạng thái", "Học sinh", "Phòng", "Chốt in",
                                     "Ghép điểm", "Tạo lúc", "Lưu lúc", "_ma"])
    if not df.empty:
        df["_sx"] = pd.to_datetime(df["Tạo lúc"], format="%d/%m/%Y %H:%M", errors="coerce")
        df = df.sort_values("_sx", ascending=False).drop(columns="_sx").reset_index(drop=True)
    return df
