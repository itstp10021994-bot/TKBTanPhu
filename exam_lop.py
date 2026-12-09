"""Xếp phòng thi TẠI LỚP theo khối: mỗi lớp thi tại phòng của lớp mình (lớp đông hơn sức chứa thì tách 2–3 phòng),
đánh số báo danh theo khối / toàn trường, theo vần ABC hoặc theo lớp. Kết quả dùng chung mẫu in của phần thi tốt nghiệp."""
from __future__ import annotations

import math
import re

import pandas as pd

import exam_tn as tn

COT_MA, COT_TEN, COT_LOP = "Mã HS", "Họ và tên", "Lớp"
COT_CHUAN = [COT_MA, COT_TEN, COT_LOP]
COT_PHONG_LOP = ["Lớp", "Phòng thi"]   # bảng tuỳ chọn: lớp -> tên phòng (VD 10A1 -> P.201)


def khoi_cua(lop: str) -> int | None:
    m = re.match(r"\s*(\d{1,2})", str(lop or ""))
    return int(m.group(1)) if m else None


def _khoa_lop(lop: str):
    return (khoi_cua(lop) or 99, str(lop))


def doc_danh_sach(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """Bảng upload (Excel/CSV) -> 3 cột chuẩn Mã HS · Họ và tên · Lớp (tự tìm dòng tiêu đề, tên cột gần đúng)."""
    df = df.dropna(how="all").dropna(axis=1, how="all")
    if not tn._tim_cot([str(c) for c in df.columns], ["hovaten", "hoten", "lop"]):
        for i in range(min(len(df), 15)):
            hang = [str(v) for v in df.iloc[i].tolist()]
            if tn._tim_cot(hang, ["hovaten", "hoten"]) or tn._tim_cot(hang, ["lop"], tranh=("tuchon",)):
                df = df.iloc[i + 1:].copy()
                df.columns = [" ".join(h.split()) for h in hang]
                break
    cot = [str(c) for c in df.columns]
    c_lop = tn._tim_cot(cot, ["lop"], tranh=("tuchon",))
    c_ten = tn._tim_cot(cot, ["hovaten", "hoten", "tenhocsinh"])
    c_ma = tn._tim_cot(cot, ["mavnedu", "mahocsinh", "mahs", "madinhdanh", "sbd", "mshs", "ma"], tranh=("mon",))
    if not c_lop:
        raise ValueError("Không tìm thấy cột 'Lớp' trong file.")
    ra = pd.DataFrame({
        COT_MA: df[c_ma].map(lambda v: "" if tn._o_trong(v) else str(v).strip()) if c_ma else "",
        COT_TEN: df[c_ten].map(lambda v: "" if tn._o_trong(v) else " ".join(str(v).split())) if c_ten else "",
        COT_LOP: df[c_lop].map(lambda v: "" if tn._o_trong(v) else str(v).strip()),
    })
    ra = ra[ra[COT_LOP] != ""].reset_index(drop=True)
    return ra, [f"Cột dùng: Lớp = '{c_lop}', Họ tên = '{c_ten}', Mã = '{c_ma}' — {len(ra)} học sinh."]


def xep_tai_lop(hs: pd.DataFrame, khoi_chon: list[int] | None = None, suc_chua: int = 0,
                sbd_theo: str = "khoi", thu_tu: str = "abc", tien_to: str = "", so_bat_dau: int = 1,
                phong_theo_lop: dict | None = None) -> dict:
    """-> {"phong": DataFrame(Khối, Phòng, Lớp, Sĩ số, SBD từ, SBD đến), "hoc_sinh": DataFrame(SBD, Họ và tên, Lớp,
    Khối, Phòng, STT)}.
    sbd_theo: 'khoi' (mỗi khối đánh lại, SBD = tiền tố + khối + số) | 'truong' (liên tục toàn trường).
    thu_tu: 'abc' (trong khối theo vần ABC tên) | 'lop' (theo lớp, trong lớp theo ABC).
    suc_chua > 0: lớp đông hơn thì tách đều thành nhiều phòng (VD 10A1 (1), 10A1 (2))."""
    hs = hs.copy()
    for c in COT_CHUAN:
        if c not in hs.columns:
            hs[c] = ""
    hs[COT_LOP] = hs[COT_LOP].map(lambda v: "" if tn._o_trong(v) else str(v).strip())
    hs["Khối"] = hs[COT_LOP].map(khoi_cua)
    hs = hs[hs["Khối"].notna() & (hs[COT_LOP] != "")]
    if khoi_chon:
        hs = hs[hs["Khối"].isin([int(k) for k in khoi_chon])]
    phong_theo_lop = {str(k).strip(): str(v).strip() for k, v in (phong_theo_lop or {}).items() if str(v).strip()}
    dong_phong, dong_hs = [], []
    so = int(so_bat_dau)
    for khoi in sorted(hs["Khối"].dropna().unique().astype(int)):
        hk = hs[hs["Khối"] == khoi]
        if sbd_theo == "khoi":
            so = int(so_bat_dau)
        # thứ tự đánh SBD trong khối
        if thu_tu == "lop":
            ds = sorted(hk.iterrows(), key=lambda x: (_khoa_lop(x[1][COT_LOP]), tn.khoa_ten_vn(x[1][COT_TEN]),
                                                       str(x[1][COT_MA])))
        else:
            ds = sorted(hk.iterrows(), key=lambda x: (tn.khoa_ten_vn(x[1][COT_TEN]), _khoa_lop(x[1][COT_LOP]),
                                                       str(x[1][COT_MA])))
        do_dai = max(3, len(str(int(so_bat_dau) + len(hs))))
        sbd = {}
        for i, r in ds:
            sbd[i] = f"{tien_to}{khoi if sbd_theo == 'khoi' else ''}{str(so).zfill(do_dai)}"
            so += 1
        # phòng = lớp (tách nếu quá sức chứa); trong phòng xếp theo SBD
        for lop in sorted(hk[COT_LOP].unique(), key=_khoa_lop):
            idx = sorted(hk.index[hk[COT_LOP] == lop], key=lambda i: sbd[i])
            n_phong = max(1, math.ceil(len(idx) / suc_chua)) if suc_chua and suc_chua > 0 else 1
            co = [len(idx) // n_phong + (1 if k < len(idx) % n_phong else 0) for k in range(n_phong)]
            dau = 0
            ten_goc = phong_theo_lop.get(lop) or f"Lớp {lop}"
            for k, n in enumerate(co):
                phan = idx[dau:dau + n]
                dau += n
                ten = ten_goc if n_phong == 1 else f"{ten_goc} ({k + 1})"
                dong_phong.append({"Khối": int(khoi), "Phòng": ten, "Lớp": lop, "Sĩ số": len(phan),
                                   "SBD từ": sbd[phan[0]] if phan else "", "SBD đến": sbd[phan[-1]] if phan else ""})
                for stt, i in enumerate(phan, 1):
                    r = hs.loc[i]
                    dong_hs.append({"SBD": sbd[i], "Họ và tên": r[COT_TEN], "Lớp": lop, "Khối": int(khoi),
                                    "Phòng": ten, "STT": stt, "Mã HS": r[COT_MA]})
    return {"phong": pd.DataFrame(dong_phong, columns=["Khối", "Phòng", "Lớp", "Sĩ số", "SBD từ", "SBD đến"]),
            "hoc_sinh": pd.DataFrame(dong_hs, columns=["SBD", "Họ và tên", "Lớp", "Khối", "Phòng", "STT", "Mã HS"])}


def trang_in(kq: dict, mon: list[str], khoi: int | None = None) -> list[dict]:
    """Kết quả -> các trang in (mẫu danh sách phòng / sơ đồ chỗ ngồi của phần thi tốt nghiệp)."""
    hs, ph = kq["hoc_sinh"], kq["phong"]
    if khoi is not None:
        ph = ph[ph["Khối"] == khoi]
    mon = [m for m in mon if m] or ["Môn thi"]
    trang = []
    for _, p in ph.iterrows():
        dong = [(h["SBD"], h["Họ và tên"], h["Lớp"], set(mon)) for _, h in hs[hs["Phòng"] == p["Phòng"]].iterrows()]
        trang.append({"phong": p["Phòng"], "mon": list(mon), "hs": dong})
    return trang


def xuat_excel(kq: dict) -> bytes:
    """Excel tổng hợp: sheet Phòng (danh sách phòng), sheet Học sinh (SBD, phòng)."""
    import io
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        kq["phong"].to_excel(w, sheet_name="Phong_thi", index=False)
        kq["hoc_sinh"].to_excel(w, sheet_name="Hoc_sinh", index=False)
    return b.getvalue()
