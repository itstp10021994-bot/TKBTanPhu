"""Xếp phòng thi TẠI LỚP theo khối: mỗi lớp thi tại phòng của lớp mình (lớp đông hơn sức chứa thì tách 2–3 phòng),
đánh số báo danh theo khối / toàn trường, theo vần ABC hoặc theo lớp. Kết quả dùng chung mẫu in của phần thi tốt nghiệp."""
from __future__ import annotations

import math
import re

import pandas as pd

import exam_tn as tn

COT_MA, COT_TEN, COT_LOP = "Mã HS", "Họ và tên", "Lớp"
COT_CHUAN = [COT_MA, COT_TEN, COT_LOP]
COT_PHONG_LOP = ["Lớp", "Phòng thi"]
COT_KE_HOACH = ["Khối", "Môn thi tại lớp", "Môn thi chung toàn khối", "Ghi chú"]


def ke_hoach_mac_dinh(ds_khoi: list[int]) -> pd.DataFrame:
    """Kế hoạch mặc định theo quy định của trường: 6–8 tại lớp hết; 9 Toán, Văn chung khối; 10–11 tại lớp
    (môn lựa chọn thi ở tab Môn lựa chọn); 12 Toán, Văn chung khối + môn TN / lựa chọn ở tab thi tốt nghiệp."""
    dong = []
    for k in ds_khoi:
        if k <= 8:
            dong.append({"Khối": k, "Môn thi tại lớp": "Toán, Ngữ văn, Tiếng anh", "Môn thi chung toàn khối": "",
                         "Ghi chú": "Tất cả các môn thi tại lớp, cùng giờ"})
        elif k == 9:
            dong.append({"Khối": k, "Môn thi tại lớp": "Tiếng anh", "Môn thi chung toàn khối": "Toán, Ngữ văn",
                         "Ghi chú": "Toán, Văn thi chung toàn khối; môn khác tại lớp"})
        elif k in (10, 11):
            dong.append({"Khối": k, "Môn thi tại lớp": "Toán, Ngữ văn, Tiếng anh", "Môn thi chung toàn khối": "",
                         "Ghi chú": "Môn lựa chọn thi ở tab 📚 Môn lựa chọn"})
        else:
            dong.append({"Khối": k, "Môn thi tại lớp": "", "Môn thi chung toàn khối": "Toán, Ngữ văn",
                         "Ghi chú": "Môn TN / lựa chọn ở tab 🎓 (Toán – Văn cũng có thể xếp ở đó)"})
    return pd.DataFrame(dong, columns=COT_KE_HOACH)


def tach_ds_mon(v) -> list[str]:
    return [m.strip() for m in re.split(r"[,;]", "" if tn._o_trong(v) else str(v)) if m.strip()]   # bảng tuỳ chọn: lớp -> tên phòng (VD 10A1 -> P.201)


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
                phong_theo_lop: dict | None = None, mon_chung: dict | None = None,
                suc_chua_chung: int = 24) -> dict:
    """-> {"phong": DataFrame(Khối, Phòng, Lớp, Sĩ số, SBD từ, SBD đến), "hoc_sinh": DataFrame(SBD, Họ và tên, Lớp,
    Khối, Phòng, STT)}.
    sbd_theo: 'khoi' (mỗi khối đánh lại, SBD = tiền tố + khối + số) | 'truong' (liên tục toàn trường).
    thu_tu: 'abc' (trong khối theo vần ABC tên) | 'lop' (theo lớp, trong lớp theo ABC).
    suc_chua > 0: lớp đông hơn thì tách đều thành nhiều phòng (VD 10A1 (1), 10A1 (2)).
    mon_chung: {khối: [môn]} — các môn thi CHUNG toàn khối (trộn lớp, theo SBD, mỗi phòng tối đa suc_chua_chung);
    thêm "phong_chung" và cột "Phòng chung" ở danh sách học sinh."""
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
    dong_phong, dong_hs, dong_chung = [], [], []
    mon_chung = {int(k): [m for m in v if m] for k, v in (mon_chung or {}).items() if v}
    so = int(so_bat_dau)
    for khoi in sorted(hs["Khối"].dropna().unique().astype(int)):
        hk = hs[hs["Khối"] == khoi]
        if sbd_theo == "khoi":
            so = int(so_bat_dau)
        # thứ tự đánh SBD trong khối
        if thu_tu == "lop" and khoi not in mon_chung:   # khối có môn thi chung: SBD theo ABC cả khối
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
    hs_df = pd.DataFrame(dong_hs, columns=["SBD", "Họ và tên", "Lớp", "Khối", "Phòng", "STT", "Mã HS"])
    hs_df["Phòng chung"] = ""
    for khoi, mons in mon_chung.items():   # môn thi chung toàn khối: trộn lớp theo SBD, chia đều các phòng
        idx = sorted(hs_df.index[hs_df["Khối"] == khoi], key=lambda i: hs_df.at[i, "SBD"])
        if not idx:
            continue
        cap = max(int(suc_chua_chung or 24), 1)
        n_phong = math.ceil(len(idx) / cap)
        co = [len(idx) // n_phong + (1 if k < len(idx) % n_phong else 0) for k in range(n_phong)]
        dau = 0
        for k, n in enumerate(co):
            ten = f"Khối {khoi} – Phòng {k + 1:02d}"
            phan = idx[dau:dau + n]
            dau += n
            hs_df.loc[phan, "Phòng chung"] = ten
            dong_chung.append({"Khối": khoi, "Phòng": ten, "Môn": ", ".join(mons), "Sĩ số": len(phan),
                               "SBD từ": hs_df.at[phan[0], "SBD"], "SBD đến": hs_df.at[phan[-1], "SBD"]})
    return {"phong": pd.DataFrame(dong_phong, columns=["Khối", "Phòng", "Lớp", "Sĩ số", "SBD từ", "SBD đến"]),
            "phong_chung": pd.DataFrame(dong_chung, columns=["Khối", "Phòng", "Môn", "Sĩ số", "SBD từ", "SBD đến"]),
            "hoc_sinh": hs_df}


def trang_in(kq: dict, mon_tai_lop: dict | list, khoi: int | None = None) -> list[dict]:
    """Trang in phòng thi TẠI LỚP. mon_tai_lop: {khối: [môn]} hoặc 1 danh sách dùng chung."""
    hs, ph = kq["hoc_sinh"], kq["phong"]
    if khoi is not None:
        ph = ph[ph["Khối"] == khoi]
    trang = []
    for _, p_ in ph.iterrows():
        mon = (mon_tai_lop.get(int(p_["Khối"])) if isinstance(mon_tai_lop, dict) else mon_tai_lop) or ["Môn thi"]
        dong = [(h["SBD"], h["Họ và tên"], h["Lớp"], set(mon)) for _, h in hs[hs["Phòng"] == p_["Phòng"]].iterrows()]
        trang.append({"phong": p_["Phòng"], "mon": list(mon), "hs": dong})
    return trang


def trang_in_chung(kq: dict) -> list[dict]:
    """Trang in phòng thi CHUNG toàn khối (VD Toán, Ngữ văn khối 9)."""
    hs, ph = kq["hoc_sinh"], kq.get("phong_chung")
    if ph is None or ph.empty:
        return []
    trang = []
    for _, p_ in ph.iterrows():
        mon = [m for m in str(p_["Môn"]).split(", ") if m]
        dong = [(h["SBD"], h["Họ và tên"], h["Lớp"], set(mon)) for _, h in hs[hs["Phòng chung"] == p_["Phòng"]].iterrows()]
        trang.append({"phong": p_["Phòng"], "mon": mon, "hs": dong})
    return trang


def xuat_excel(kq: dict) -> bytes:
    """Excel tổng hợp: sheet Phòng (danh sách phòng), sheet Học sinh (SBD, phòng)."""
    import io
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        kq["phong"].to_excel(w, sheet_name="Phong_tai_lop", index=False)
        if kq.get("phong_chung") is not None and not kq["phong_chung"].empty:
            kq["phong_chung"].to_excel(w, sheet_name="Phong_chung_khoi", index=False)
        kq["hoc_sinh"].to_excel(w, sheet_name="Hoc_sinh", index=False)
    return b.getvalue()
