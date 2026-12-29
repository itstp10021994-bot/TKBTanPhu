"""Xếp phòng thi TẠI LỚP theo khối: mỗi lớp thi tại phòng của lớp mình (lớp đông hơn sức chứa thì tách 2–3 phòng),
đánh số báo danh theo khối / toàn trường, theo vần ABC hoặc theo lớp. Kết quả dùng chung mẫu in của phần thi tốt nghiệp."""
from __future__ import annotations

import math
from collections import Counter
import re

import pandas as pd

import exam_tn as tn

COT_MA, COT_TEN, COT_LOP = "Mã HS", "Họ và tên", "Lớp"
COT_CHUAN = [COT_MA, COT_TEN, COT_LOP]
COT_PHONG_LOP = ["Lớp", "Phòng thi"]
COT_KE_HOACH = ["Khối", "Môn thi tại lớp", "Môn thi chung toàn khối", "Ghi chú"]


# Cách chia học sinh vào các phòng (app đặt trước khi xếp):
#   "deu" — chia đều số phòng; "day" — lấp đầy từng phòng đủ sức chứa, phần dư chia đều các phòng còn lại
#           (phần dư ít hơn nửa phòng thì chia đều với phòng đầy cuối: 50 em / 24 -> 24 · 13 · 13);
#   "tay" — sĩ số từng phòng theo danh sách nhập tay (VD [24, 24, 20]; hết danh sách thì lặp số cuối).
CACH_CHIA: dict = {"kieu": "deu", "ds": []}


def chia_si_so(n: int, so_phong: int, suc_chua: int) -> list[int]:
    """Sĩ số từng phòng cho n học sinh (so_phong: số phòng dự kiến; suc_chua: tối đa mỗi phòng) theo CACH_CHIA.
    Có thể trả về số phòng khác so_phong (thủ công / lấp đầy bỏ phòng rỗng)."""
    n, np_, cap = int(n), max(int(so_phong or 1), 1), max(int(suc_chua or 0), 0)
    if n <= 0:
        return [0] * np_
    kieu = CACH_CHIA.get("kieu", "deu")
    if kieu == "tay":
        ds = [int(x) for x in CACH_CHIA.get("ds") or [] if int(x) > 0]
        if ds:
            co, con = [], n
            while con > 0:
                x = min(ds[min(len(co), len(ds) - 1)], con)
                co.append(x)
                con -= x
            return co
    if kieu == "day" and cap > 0 and np_ * cap >= n:
        f = min(n // cap, np_)
        con, du = n - f * cap, np_ - f
        if con == 0 or du == 0:
            return [cap] * f
        if du == 1 and f >= 1 and con < cap / 2:   # phòng cuối quá ít: lấy lại 1 phòng đầy, chia đều 2 phòng cuối
            f, con, du = f - 1, con + cap, 2
        return [cap] * f + [con // du + (1 if j < con % du else 0) for j in range(du) if con // du + (1 if j < con % du else 0)]
    return [n // np_ + (1 if k < n % np_ else 0) for k in range(np_)]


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


def khoa_hs(ten, lop) -> tuple:
    """Khoá nhận ra 1 học sinh ở mọi danh sách: (họ tên, lớp) chuẩn hoá."""
    return (tn.khoa(ten), tn.khoa(lop))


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
                suc_chua_chung: int = 24, sbd_cho: dict | None = None) -> dict:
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
    sbd_goc = gan_sbd_theo_thu_tu([(i, khoa_hs(hs.at[i, COT_TEN], hs.at[i, COT_LOP])) for i in sorted(hs.index)],
                                  sbd_cho) if sbd_cho else {}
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
            if sbd_goc.get(i):   # SBD chung toàn trường đã đánh trước (1 học sinh 1 số cho mọi môn, mọi tab)
                sbd[i] = sbd_goc[i]
        # phòng = lớp (tách nếu quá sức chứa); trong phòng xếp theo SBD
        for lop in sorted(hk[COT_LOP].unique(), key=_khoa_lop):
            idx = sorted(hk.index[hk[COT_LOP] == lop], key=lambda i: sbd[i])
            n_phong = max(1, math.ceil(len(idx) / suc_chua)) if suc_chua and suc_chua > 0 else 1
            co = chia_si_so(len(idx), n_phong, suc_chua) if suc_chua and suc_chua > 0 else [len(idx)]
            n_phong = len(co)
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
                                    "Phòng": ten, "STT": stt, "Mã HS": r[COT_MA], "_i": i})
    hs_df = pd.DataFrame(dong_hs, columns=["SBD", "Họ và tên", "Lớp", "Khối", "Phòng", "STT", "Mã HS", "_i"])
    hs_df["Phòng chung"] = ""
    for khoi, mons in mon_chung.items():   # môn thi chung toàn khối: trộn lớp theo SBD, chia đều các phòng
        idx = sorted(hs_df.index[hs_df["Khối"] == khoi], key=lambda i: hs_df.at[i, "SBD"])
        if not idx:
            continue
        cap = max(int(suc_chua_chung or 24), 1)
        n_phong = math.ceil(len(idx) / cap)
        co = chia_si_so(len(idx), n_phong, cap)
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
        trang.append({"phong": p_["Phòng"], "mon": list(mon), "hs": dong, "khoi": int(p_["Khối"])})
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
        trang.append({"phong": p_["Phòng"], "mon": mon, "hs": dong, "khoi": int(p_["Khối"])})
    return trang


def xuat_excel(kq: dict) -> bytes:
    """Excel tổng hợp: sheet Phòng (danh sách phòng), sheet Học sinh (SBD, phòng)."""
    import io
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        kq["phong"].to_excel(w, sheet_name="Phong_tai_lop", index=False)
        if kq.get("phong_chung") is not None and not kq["phong_chung"].empty:
            kq["phong_chung"].to_excel(w, sheet_name="Phong_chung_khoi", index=False)
        kq["hoc_sinh"].drop(columns=["_i"], errors="ignore").to_excel(w, sheet_name="Hoc_sinh", index=False)
    return b.getvalue()


def doc_dshs_nhom_mon(raw: pd.DataFrame) -> dict:
    """File DSHS toàn trường kèm nhóm môn (VD DSHS_NHÓM_MÔN.xlsx): Lớp (năm học mới) · Họ và tên · các cột môn lựa
    chọn (Địa, GDKTPL, Hóa, Sinh… — ô có chữ = học môn đó) · Môn thi TN (khối 12, VD 'Lý - Anh').
    -> {"tat_ca": (Mã HS, Họ và tên, Lớp), "lua_chon": (SBD, Họ và tên (không bắt buộc), Lớp, Môn thi),
        "tot_nghiep": (Mã HS, Họ và tên, Lớp, Môn thi, Môn lựa chọn), "ghi_chu": [...]}"""
    raw = raw.dropna(how="all").dropna(axis=1, how="all")
    raw.columns = range(raw.shape[1])
    dau = None
    for i in range(min(len(raw), 20)):
        hang = [tn.khoa(x) for x in raw.iloc[i].tolist()]
        if any(h in ("hovaten", "hoten") for h in hang) and any(h.startswith("lop") for h in hang):
            dau = i
            break
    if dau is None:
        raise ValueError("Không tìm thấy dòng tiêu đề có 'Họ và tên' và 'Lớp'.")
    tieu = [" ".join(str(x).split()) if not tn._o_trong(x) else "" for x in raw.iloc[dau].tolist()]
    k = [tn.khoa(t) for t in tieu]
    c_ten = next(j for j, h in enumerate(k) if h in ("hovaten", "hoten"))
    ung_lop = [j for j, h in enumerate(k) if h.startswith("lop") and "cu" not in h.replace("lop", "", 1)[:3]]
    ung_lop = ung_lop or [j for j, h in enumerate(k) if h.startswith("lop")]
    c_lop = ung_lop[-1]
    c_tn = next((j for j, h in enumerate(k) if "thitn" in h or "totnghiep" in h), None)
    c_ma = next((j for j, h in enumerate(k) if h in ("mahs", "mahocsinh", "madinhdanh", "mavnedu", "mshs")), None)
    mon_biet = set(tn._TEN_MON.values())
    c_mon = {j: tn.chuan_mon(t) for j, t in enumerate(tieu)
             if t and j not in (c_ten, c_lop, c_tn, c_ma) and tn.chuan_mon(t) in mon_biet}
    # mẫu khối 12 (VD 'DS NHÓM MÔN HỌC TỰ CHỌN VÀ THI TỐT NGHIỆP'): không có cột từng môn / cột thi TN riêng,
    # chỉ 1 cột 'Môn lựa chọn' / 'Nhóm môn' ghi tổ hợp 'Lý - Anh' -> đó là môn thi TN tự chọn của em
    tn_tu_cot_gop = False
    if c_tn is None and not c_mon:
        c_tn = next((j for j, h in enumerate(k) if j not in (c_ten, c_lop, c_ma)
                     and any(x in h for x in ("monluachon", "montuchon", "nhommon", "tohop"))), None)
        tn_tu_cot_gop = c_tn is not None

    def _lop(v):
        if tn._o_trong(v):
            return ""
        if isinstance(v, float):
            return f"{v:g}"
        return str(v).strip()
    tat_ca, lua_chon, tot_nghiep = [], [], []
    for i in range(dau + 1, len(raw)):
        r = raw.iloc[i]
        ten, lop = ("" if tn._o_trong(r[c_ten]) else " ".join(str(r[c_ten]).split())), _lop(r[c_lop])
        if not ten or not lop or khoi_cua(lop) is None:
            continue
        ma = "" if c_ma is None or tn._o_trong(r[c_ma]) else str(r[c_ma]).strip()
        lc = [m for j, m in c_mon.items() if not tn._o_trong(r[j]) and str(r[j]).strip()]
        tat_ca.append({COT_MA: ma, COT_TEN: ten, COT_LOP: lop})
        if lc:
            lua_chon.append({"SBD": ma, "Họ và tên (không bắt buộc)": ten, "Lớp": lop, "Môn thi": ", ".join(lc)})
        if khoi_cua(lop) == 12:
            mon_tn = tn.tach_mon(r[c_tn]) if c_tn is not None else []
            tot_nghiep.append({tn.COT_MA: ma, tn.COT_TEN: ten, tn.COT_LOP: lop, tn.COT_MON: ", ".join(mon_tn),
                               tn.COT_LC: ", ".join(lc)})
    mot_mon = sum(1 for t in tot_nghiep if len(tn.tach_mon(t[tn.COT_MON])) == 1)
    gc = [f"{len(tat_ca)} học sinh · {len(lua_chon)} em có môn lựa chọn ({', '.join(c_mon.values()) or 'không thấy cột môn'})"
          f" · {len(tot_nghiep)} em khối 12" + (f" (cột thi TN: '{tieu[c_tn]}')" if c_tn is not None else "") +
          f" · cột lớp dùng: '{tieu[c_lop]}'." + (f" ⚠️ {mot_mon} em chỉ ghi 1 môn tự chọn thi TN." if mot_mon else "")]
    return {"tat_ca": pd.DataFrame(tat_ca, columns=COT_CHUAN),
            "lua_chon": pd.DataFrame(lua_chon, columns=["SBD", "Họ và tên (không bắt buộc)", "Lớp", "Môn thi"]),
            "tot_nghiep": pd.DataFrame(tot_nghiep, columns=tn.COT_CHUAN + [tn.COT_LC]), "ghi_chu": gc,
            "khoi": sorted({khoi_cua(t[COT_LOP]) for t in tat_ca}), "co_cot_lc": bool(c_mon), "tn_tu_cot_gop": tn_tu_cot_gop}


def sbd_toan_truong(hs: pd.DataFrame, sbd_theo: str = "khoi", thu_tu: str = "lop", tien_to: str = "",
                    so_bat_dau: int = 1, mon_chung: dict | None = None) -> dict:
    """SBD DUY NHẤT của mỗi học sinh cho cả kỳ thi (mọi khối, mọi hình thức thi) -> {(họ tên, lớp): [SBD…]}
    — danh sách theo thứ tự xuất hiện trong file (2 em trùng họ tên cùng lớp vẫn 2 số khác nhau)."""
    if hs is None or hs.empty:
        return {}
    kq = xep_tai_lop(hs, None, 0, sbd_theo, thu_tu, tien_to, so_bat_dau, {}, mon_chung or {}, 24)
    ra: dict = {}
    for _, r in kq["hoc_sinh"].sort_values("_i").iterrows():
        ra.setdefault(khoa_hs(r["Họ và tên"], r["Lớp"]), []).append(r["SBD"])
    return ra


def gan_sbd_theo_thu_tu(ds: list, sbd_map: dict) -> dict:
    """ds: [(mã dòng, khoá học sinh)] theo thứ tự trong danh sách -> {mã dòng: SBD} (em trùng tên lấy lần lượt)."""
    dem: dict = {}
    ra = {}
    for ma, k in ds:
        n = dem.get(k, 0)
        dem[k] = n + 1
        v = sbd_map.get(k) or []
        if isinstance(v, str):
            v = [v]
        if n < len(v):
            ra[ma] = v[n]
    return ra


def tron_lop_thu_tu(ds: list, lop_cua) -> list:
    """Xếp xen kẽ các lớp (lấy lần lượt 1 em mỗi lớp, giữ thứ tự trong lớp) -> chia phòng liên tiếp thì mỗi phòng
    có nhiều lớp."""
    theo: dict = {}
    for x in ds:
        theo.setdefault(lop_cua(x), []).append(x)
    nhom = sorted(theo.values(), key=len, reverse=True)
    ra = []
    for j in range(max((len(g) for g in nhom), default=0)):
        ra += [g[j] for g in nhom if j < len(g)]
    return ra


def xep_chung_khoi(hs: pd.DataFrame, sbd_map: dict, ds_khoi: list[int], so_phong: int = 0, suc_chua: int = 24,
                   ten_phong: str = "Phòng", so_dau: int = 1, tron_lop: bool = False) -> dict:
    """Môn thi CHUNG toàn khối (VD Toán, Ngữ văn khối 9 + 12 cùng giờ): trộn lớp trong khối, theo SBD; các khối thi
    cùng lúc dùng dãy phòng nối tiếp (không trùng phòng).
    so_phong > 0: tổng số phòng theo lịch, chia cho các khối theo tỉ lệ học sinh; = 0: theo sức chứa.
    -> {"phong": (Phòng, Khối, Sĩ số, SBD từ, SBD đến), "hoc_sinh": (SBD, Họ và tên, Lớp, Khối, Phòng, STT)}."""
    hs = hs.copy()
    hs["Khối"] = hs[COT_LOP].map(khoi_cua)
    hs = hs[hs["Khối"].isin(ds_khoi)]
    gan = gan_sbd_theo_thu_tu([(i, khoa_hs(hs.at[i, COT_TEN], hs.at[i, COT_LOP])) for i in sorted(hs.index)], sbd_map)
    n_k = {k: int((hs["Khối"] == k).sum()) for k in ds_khoi if (hs["Khối"] == k).any()}
    if not n_k:
        return {"phong": pd.DataFrame(columns=["Phòng", "Khối", "Sĩ số", "SBD từ", "SBD đến"]),
                "hoc_sinh": pd.DataFrame(columns=["SBD", "Họ và tên", "Lớp", "Khối", "Phòng", "STT"])}
    tong = sum(n_k.values())
    if so_phong and so_phong >= len(n_k):   # chia số phòng theo tỉ lệ học sinh (dư lớn nhất), mỗi khối >= 1
        tho = {k: so_phong * n / tong for k, n in n_k.items()}
        phong_k = {k: max(1, int(v)) for k, v in tho.items()}
        while sum(phong_k.values()) < so_phong:
            k = max(tho, key=lambda x: tho[x] - phong_k[x])
            phong_k[k] += 1
        while sum(phong_k.values()) > so_phong:
            k = max((x for x in phong_k if phong_k[x] > 1), key=lambda x: phong_k[x] - tho[x])
            phong_k[k] -= 1
    else:
        phong_k = {k: max(1, math.ceil(n / max(int(suc_chua), 1))) for k, n in n_k.items()}
    dong_p, dong_h = [], []
    so = int(so_dau)
    rong = max(2, len(str(int(so_dau) + sum(phong_k.values()))))
    for k in sorted(n_k):
        idx = sorted(hs.index[hs["Khối"] == k], key=lambda i: str(gan.get(i, "")))
        if tron_lop:   # mỗi phòng nhiều lớp (trong phòng vẫn theo SBD)
            idx = tron_lop_thu_tu(idx, lambda i: hs.at[i, COT_LOP])
        np_ = phong_k[k]
        co = chia_si_so(len(idx), np_, suc_chua)
        dau = 0
        for n in co:
            ten = f"{ten_phong} {str(so).zfill(rong)}"
            so += 1
            phan = sorted(idx[dau:dau + n], key=lambda i: str(gan.get(i, "")))
            dau += n
            dong_p.append({"Phòng": ten, "Khối": k, "Sĩ số": n, "SBD từ": gan.get(phan[0], "") if phan else "",
                           "SBD đến": gan.get(phan[-1], "") if phan else ""})
            for stt, i in enumerate(phan, 1):
                dong_h.append({"SBD": gan.get(i, ""), "Họ và tên": hs.at[i, COT_TEN], "Lớp": hs.at[i, COT_LOP],
                               "Khối": k, "Phòng": ten, "STT": stt,
                               COT_MA: ("" if COT_MA not in hs.columns or tn._o_trong(hs.at[i, COT_MA])
                                        else str(hs.at[i, COT_MA]).strip())})
    return {"phong": pd.DataFrame(dong_p), "hoc_sinh": pd.DataFrame(dong_h)}


def trang_in_chung_khoi(kq: dict, mon: list[str]) -> list[dict]:
    hs = kq["hoc_sinh"]
    return [{"phong": p["Phòng"], "mon": list(mon),
             "hs": [(h["SBD"], h["Họ và tên"], h["Lớp"], set(mon)) for _, h in hs[hs["Phòng"] == p["Phòng"]].iterrows()]}
            for _, p in kq["phong"].iterrows()]


def doi_ten_phong(kq: dict, ten_moi: list[str], theo_goc: bool = False) -> dict:
    """Đổi tên phòng theo thứ tự (phòng 1 -> tên 1…); thiếu tên thì giữ tên cũ. Giữ 'Phòng gốc' để đổi lại được."""
    ph, hs = kq["phong"].copy(), kq["hoc_sinh"].copy()
    if ph.empty:
        return kq
    if "Phòng gốc" not in ph.columns:
        ph["Phòng gốc"] = ph["Phòng"]
    goc = ph["Phòng gốc"].tolist()
    moi = [ten_moi[i] if i < len(ten_moi) and ten_moi[i] else g for i, g in enumerate(goc)]
    cu = dict(zip(ph["Phòng"], moi))
    ph["Phòng"] = moi
    hs["Phòng"] = hs["Phòng"].map(lambda p: cu.get(p, p))
    return {**kq, "phong": ph, "hoc_sinh": hs}


def chia_phong_theo_ti_le(n_k: dict, so_phong: int) -> dict:
    """{khối: số HS} + tổng số phòng -> {khối: số phòng} theo tỉ lệ (dư lớn nhất), mỗi khối >= 1."""
    n_k = {k: n for k, n in n_k.items() if n}
    if not n_k:
        return {}
    tong = sum(n_k.values())
    if not so_phong or so_phong < len(n_k):
        return {k: 0 for k in n_k}
    tho = {k: so_phong * n / tong for k, n in n_k.items()}
    ra = {k: max(1, int(v)) for k, v in tho.items()}
    while sum(ra.values()) < so_phong:
        k = max(tho, key=lambda x: tho[x] - ra[x])
        ra[k] += 1
    while sum(ra.values()) > so_phong:
        k = max((x for x in ra if ra[x] > 1), key=lambda x: ra[x] - tho[x])
        ra[k] -= 1
    return ra


def xep_lc_theo_lich(hs_lc: pd.DataFrame, sbd_map: dict, ds_buoi: list[dict], suc_chua: int = 24,
                     ten_phong: str = "Phòng", phong_uu_tien: dict | None = None, khoi_chi: list | None = None,
                     phong_lop: dict | None = None, tn_map: dict | None = None, da_dung_ngoai: dict | None = None,
                     ban_ngoai: list | None = None, gop_2_mon: bool = False, tron_lop: bool = False,
                     gom_toi_thieu: bool = False) -> dict:
    """Môn lựa chọn thi THEO TỪNG KHỐI theo lịch. hs_lc: (Họ và tên, Lớp, Môn thi 'Địa lí, Hóa học').
    ds_buoi: [{"mon", "ngay", "ca", "khoi": [10, 11, 12], "so_phong": N (0 = theo sức chứa)}].
    Mỗi buổi: học sinh từng khối thi môn đó -> phòng riêng của khối (số phòng lịch chia theo tỉ lệ HS của các khối
    thi cùng buổi); các buổi cùng ngày + ca không trùng phòng. SBD theo sbd_map (SBD chung cả kỳ thi).
    - khoi_chi: chỉ xếp các khối này (xếp riêng từng khối); da_dung_ngoai {(ngày, ca): {phòng}} = phòng khối khác
      đã dùng cùng giờ -> bỏ qua.
    - phong_lop {lớp: tên phòng}: ƯU TIÊN phòng của các lớp HỌC môn đó (lớp có nhiều HS thi môn đó trước),
      rồi tới phong_uu_tien {khối: [tên phòng]}, hết thì tên tạm 'Phòng 01…'.
    - ban_ngoai [(ngày, phút bắt đầu, phút kết thúc, phòng)]: phòng đang bận (nguồn khác) — buổi có "bd", "kt"
      (phút) thì phòng bận TRÙNG GIỜ bị bỏ qua: 1 phòng trong cùng khung giờ chỉ 1 môn.
    - gom_toi_thieu: số phòng = ⌈số HS / sức chứa⌉ (đủ chỗ thì gom 1 phòng), không chia theo số phòng của lịch.
    - gop_2_mon: các môn thi CÙNG GIỜ của 1 khối gộp từng cặp vào chung phòng (khi bớt được phòng) — phòng ghi
      'Địa lí + Sinh học', mỗi HS vẫn giữ môn của mình.
    - tn_map {khoa_hs: {môn TN (khoá)}}: (khối 12) HS thi TN đúng môn này và HS không thi TN môn này -> phòng riêng.
    -> {"phong": (Khối, Môn, Nhóm, Ngày, Ca, Phòng, Sĩ số, SBD từ, SBD đến), "hoc_sinh": (SBD, Họ và tên, Lớp,
        Khối, Môn, Nhóm, Ngày, Ca, Phòng, STT)}."""
    cot_ten = COT_TEN if COT_TEN in hs_lc.columns else "Họ và tên (không bắt buộc)"
    hs = hs_lc.reset_index(drop=True).copy()
    hs["_khoi"] = hs["Lớp"].map(khoi_cua)
    hs["_mon"] = hs["Môn thi"].map(lambda v: {tn.khoa(tn.chuan_mon(m)).replace("_", "") for m in tn.tach_mon(v)})
    gan = gan_sbd_theo_thu_tu([(i, khoa_hs(hs.at[i, cot_ten], hs.at[i, "Lớp"])) for i in hs.index], sbd_map or {})
    da_dung: dict = {k: set(v) for k, v in (da_dung_ngoai or {}).items()}   # (ngày, ca) -> phòng đã dùng
    uu = {int(k): [str(x).strip() for x in v if str(x).strip()] for k, v in (phong_uu_tien or {}).items()}
    theo_lop = phong_lop is not None   # bật ưu tiên phòng của lớp học môn đó
    phong_lop = {str(k).strip(): str(v).strip() for k, v in (phong_lop or {}).items() if str(v).strip()}

    ban = [tuple(x) for x in (ban_ngoai or [])]

    def _lay_phong(ds_uu, ngay, ca, bd=None, kt=None):
        dung = da_dung.setdefault((ngay, ca), set())
        if bd is not None and kt is not None:   # phòng bận trùng giờ (mọi nguồn, mọi khối)
            dung = dung | {p for n_, s_, e_, p in ban if n_ == ngay and s_ < kt and bd < e_}
            goc = da_dung[(ngay, ca)]

            def _chon(t):
                goc.add(t)
                ban.append((ngay, bd, kt, t))
                return t
        else:
            def _chon(t):
                dung.add(t)
                return t
        for t in ds_uu:
            if t not in dung:
                return _chon(t)
        n = 1
        while f"{ten_phong} {n:02d}" in dung:
            n += 1
        return _chon(f"{ten_phong} {n:02d}")
    dong_p, dong_h = [], []
    don_vi = []   # mỗi (buổi, khối, nhóm): danh sách HS cần phòng
    for b in ds_buoi:
        mk = tn.khoa(tn.chuan_mon(b["mon"])).replace("_", "")
        theo_k = {k: [i for i in hs.index if hs.at[i, "_khoi"] == k and mk in hs.at[i, "_mon"]] for k in b["khoi"]}
        theo_k = {k: v for k, v in theo_k.items() if v}
        chia = chia_phong_theo_ti_le({k: len(v) for k, v in theo_k.items()}, int(b.get("so_phong") or 0))
        for k in sorted(theo_k):
            if khoi_chi and k not in khoi_chi:
                continue
            idx = sorted(theo_k[k], key=lambda i: str(gan.get(i, "")))
            # nhóm: khối có tn_map -> thi TN môn này / không thi TN môn này (phòng riêng)
            if tn_map and k == 12:
                co_tn = [i for i in idx if mk in tn_map.get(khoa_hs(hs.at[i, cot_ten], hs.at[i, "Lớp"]), set())]
                khong = [i for i in idx if i not in set(co_tn)]
                nhom = [(g, ds) for g, ds in (("Thi TN môn này", co_tn), ("Không thi TN môn này", khong)) if ds]
            else:
                nhom = [("", idx)]
            np_k = chia.get(k) or max(1, math.ceil(len(idx) / max(int(suc_chua), 1)))
            # chia số phòng của khối cho các nhóm theo tỉ lệ (mỗi nhóm ≥ 1, đủ sức chứa)
            np_nhom = chia_phong_theo_ti_le({g: len(ds) for g, ds in nhom}, max(np_k, len(nhom)))
            for g, ds in nhom:
                np_ = max(np_nhom.get(g) or 1, math.ceil(len(ds) / max(int(suc_chua), 1)))   # luôn đủ sức chứa
                if gom_toi_thieu:   # đủ sức chứa thì gom: ít phòng nhất
                    np_ = max(1, math.ceil(len(ds) / max(int(suc_chua), 1)))
                don_vi.append({"k": k, "b": b, "g": g, "hs": [(i, b["mon"]) for i in ds], "np": min(np_, len(ds)),
                               "mon": b["mon"]})
    if gop_2_mon:   # các môn thi CÙNG GIỜ của 1 khối (cùng nhóm) gộp từng cặp vào chung phòng nếu bớt được phòng
        cap_ = max(int(suc_chua), 1)
        theo_gio: dict = {}
        for dv in don_vi:
            b = dv["b"]
            theo_gio.setdefault((dv["k"], b["ngay"], b.get("bd"), b.get("kt"), b["ca"], dv["g"]), []).append(dv)
        moi = []
        for ds in theo_gio.values():
            ds = sorted(ds, key=lambda d: len(d["hs"]))
            while ds:
                x = ds.pop(0)
                ghep = next((y for y in ds if math.ceil((len(x["hs"]) + len(y["hs"])) / cap_)
                             < math.ceil(len(x["hs"]) / cap_) + math.ceil(len(y["hs"]) / cap_)), None)
                if ghep is None:
                    moi.append(x)
                    continue
                ds.remove(ghep)
                tong = x["hs"] + ghep["hs"]
                moi.append({**x, "hs": tong, "np": max(1, math.ceil(len(tong) / cap_)),
                            "mon": f"{x['mon']} + {ghep['mon']}"})
        don_vi = moi
    for dv in don_vi:
        k, b, g, ds, np_ = dv["k"], dv["b"], dv["g"], dv["hs"], dv["np"]
        # phòng ưu tiên: phòng các lớp có HS của nhóm thi môn này (lớp đông trước), rồi DS phòng của khối
        dem = Counter(str(hs.at[i, "Lớp"]) for i, _ in ds)
        ds_uu = [phong_lop.get(l) or f"Lớp {l}" for l, _ in sorted(dem.items(), key=lambda x: (-x[1], x[0]))]
        ds_uu = list(dict.fromkeys(ds_uu + uu.get(k, [])))
        co = chia_si_so(len(ds), np_, suc_chua)
        np_ = len(co)
        ten_ds = [_lay_phong(ds_uu if theo_lop else uu.get(k, []), b["ngay"], b["ca"], b.get("bd"), b.get("kt"))
                  for _ in range(np_)]
        if tron_lop and np_ > 1:   # mỗi phòng nhiều lớp (gộp 2 môn thì vẫn giữ từng môn liền nhau)
            ds = [x for m_ in dict.fromkeys(m for _, m in ds)
                  for x in tron_lop_thu_tu([y for y in ds if y[1] == m_], lambda y: hs.at[y[0], "Lớp"])]
        dau = 0
        for ten, n in zip(ten_ds, co):
            phan = sorted(ds[dau:dau + n], key=lambda y: (y[1], str(gan.get(y[0], ""))))
            dau += n
            mon_p = " + ".join(dict.fromkeys(m for _, m in phan))
            dong_p.append({"Khối": k, "Môn": mon_p, "Nhóm": g, "Ngày": b["ngay"], "Ca": b["ca"], "Phòng": ten,
                           "Sĩ số": n, "SBD từ": gan.get(phan[0][0], ""), "SBD đến": gan.get(phan[-1][0], "")})
            for stt, (i, m) in enumerate(phan, 1):
                dong_h.append({"SBD": gan.get(i, ""), "Họ và tên": hs.at[i, cot_ten], "Lớp": hs.at[i, "Lớp"],
                               "Khối": k, "Môn": m, "Nhóm": g, "Ngày": b["ngay"], "Ca": b["ca"],
                               "Phòng": ten, "STT": stt,
                               "Mã HS": "" if "Mã HS" not in hs.columns or tn._o_trong(hs.at[i, "Mã HS"])
                               else str(hs.at[i, "Mã HS"]).strip()})
    return {"phong": pd.DataFrame(dong_p, columns=["Khối", "Môn", "Nhóm", "Ngày", "Ca", "Phòng", "Sĩ số", "SBD từ",
                                                   "SBD đến"]),
            "hoc_sinh": pd.DataFrame(dong_h, columns=["SBD", "Họ và tên", "Lớp", "Khối", "Môn", "Nhóm", "Ngày", "Ca",
                                                      "Phòng", "STT", "Mã HS"])}


def trang_in_lc(kq: dict, khoi: int) -> list[dict]:
    """Trang in phòng thi môn lựa chọn của 1 khối: mỗi (môn, phòng) 1 trang."""
    ph, hs = kq["phong"], kq["hoc_sinh"]
    ph = ph[ph["Khối"] == khoi]
    ra = []
    for _, p in ph.iterrows():
        mons_ = [m.strip() for m in str(p["Môn"]).split(" + ")]
        h_ = hs[(hs["Khối"] == khoi) & (hs["Môn"].isin(mons_)) & (hs["Phòng"] == p["Phòng"]) & (hs["Ngày"] == p["Ngày"])]
        nh = str(p.get("Nhóm") or "")
        khong_tn = nh.lower().startswith("không")
        # phòng gộp 2 môn thi CÙNG GIỜ: 1 sơ đồ chung (không tách theo môn)   # nhóm khối 12: không thi TN môn này -> đánh dấu *
        ra.append({"phong": f"{p['Phòng']} — {p['Môn']}" + (" *" if khong_tn else ""), "mon": mons_,
                   "hs": [(h["SBD"], h["Họ và tên"], h["Lớp"], {h["Môn"]}) for _, h in h_.iterrows()],
                   "khoi": khoi, "ngay": {m: str(p["Ngày"]) for m in mons_}, "cung_gio": len(mons_) > 1,
                   **({"ghi_chu": "(*) Học sinh không thi tốt nghiệp môn này"} if khong_tn else {})})
    return ra


def doi_ten_phong_lc(kq: dict, ten_theo_so: dict) -> dict:
    """Đổi tên phòng theo bảng {'Phòng 01': 'P.201', …} (áp cho mọi buổi thi)."""
    ph, hs = kq["phong"].copy(), kq["hoc_sinh"].copy()
    if "Phòng gốc" not in ph.columns:
        ph["Phòng gốc"] = ph["Phòng"]
        hs["Phòng gốc"] = hs["Phòng"]
    ph["Phòng"] = ph["Phòng gốc"].map(lambda p: ten_theo_so.get(p) or p)
    hs["Phòng"] = hs["Phòng gốc"].map(lambda p: ten_theo_so.get(p) or p)
    return {**kq, "phong": ph, "hoc_sinh": hs}


def _km(m) -> str:
    return tn.khoa(tn.chuan_mon(m)).replace("_", "")


KHONG_THI = "//////"


def tong_hop_phong_thi(hs_all: pd.DataFrame, sbd_map: dict, mon_theo_khoi: dict, nguon: list[dict],
                       lc_hs: dict | None = None, lc_khoi: dict | None = None) -> pd.DataFrame:
    """Bảng tổng quát cả kỳ thi: mỗi học sinh 1 dòng (STT, SBD, Họ và tên, Lớp, Khối) + mỗi môn thi 1 cột = phòng thi.
    mon_theo_khoi {khối: [(nhãn cột, môn)]} theo thứ tự lịch. nguon: [{"hoc_sinh": DataFrame(SBD, Lớp, Phòng[, Môn]),
    "mon": [môn] (áp cho mọi dòng) hoặc None (lấy cột Môn), "cot_phong": "Phòng"}] — nguồn sau ghi đè nguồn trước.
    lc_hs {khoa_hs: {môn LC (khoá)}}, lc_khoi {khối: {môn LC (khoá)}}: môn lựa chọn của khối mà học sinh KHÔNG
    học -> ô ghi '//////' (không thi). Ô trống: môn chưa xếp phòng."""
    hs = hs_all.reset_index(drop=True)
    gan = gan_sbd_theo_thu_tu([(i, khoa_hs(hs.at[i, COT_TEN], hs.at[i, COT_LOP])) for i in hs.index], sbd_map or {})
    phong: dict = {}   # (SBD, khoá môn) -> phòng
    for ng in nguon:
        d = ng.get("hoc_sinh")
        if not isinstance(d, pd.DataFrame) or d.empty:
            continue
        cot = ng.get("cot_phong", "Phòng")
        if cot not in d.columns:
            continue
        for _, r in d.iterrows():
            p = str(r[cot] or "").strip()
            if not p or p.lower() == "nan":
                continue
            ds_m = ng["mon"] if ng.get("mon") is not None else [r.get("Môn", "")]
            for m in ds_m:
                phong[(str(r["SBD"]), _km(m))] = p
    dong = []
    for i in hs.index:
        lop, k = hs.at[i, COT_LOP], khoi_cua(hs.at[i, COT_LOP])
        sbd = str(gan.get(i, ""))
        rec = {"SBD": sbd, "Họ và tên": hs.at[i, COT_TEN], "Lớp": lop, "Khối": k}
        lc_k = (lc_khoi or {}).get(k, set())
        cua_em = (lc_hs or {}).get(khoa_hs(hs.at[i, COT_TEN], lop), set())
        for nhan, m in mon_theo_khoi.get(k, []):
            km = _km(m)
            rec[nhan] = KHONG_THI if (km in lc_k and km not in cua_em) else phong.get((sbd, km), "")
        dong.append(rec)
    ra = pd.DataFrame(dong)
    if ra.empty:
        return ra
    ra["_lop"] = ra["Lớp"].map(lambda l: (khoi_cua(l) or 0, str(l)))
    ra = ra.sort_values(["_lop", "SBD"]).drop(columns="_lop").reset_index(drop=True)
    ra.insert(0, "STT", ra.groupby("Lớp").cumcount() + 1)
    return ra


def xuat_tong_hop(bang: pd.DataFrame, mon_theo_khoi: dict, ten_truong: str = "", ky_thi: str = "") -> bytes:
    """Excel in: sheet 'Toan_truong' + mỗi lớp 1 sheet (chỉ các cột môn của khối), khung kẻ, tiêu đề, ngang A4."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    mong = Side(style="thin", color="7F8FA6")
    ke = Border(left=mong, right=mong, top=mong, bottom=mong)
    nen_dau = PatternFill("solid", fgColor="DCEBFA")
    giua = Alignment(horizontal="center", vertical="center", wrap_text=True)

    def _sheet(ws, df, tieu):
        n = len(df.columns)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n)
        ws.cell(1, 1, (ten_truong or "").upper()).font = Font(bold=True, size=11)
        ws.cell(2, 1, tieu).font = Font(bold=True, size=14, color="1F3A8A")
        ws.cell(2, 1).alignment = Alignment(horizontal="center")
        for j, c in enumerate(df.columns, 1):
            c_ = str(c)
            o = ws.cell(4, j, c_[:-1].replace(" (", "\n", 1).replace(" · ", "\n") if c_.endswith(")") and " (" in c_ else c_)
            o.font, o.fill, o.alignment, o.border = Font(bold=True), nen_dau, giua, ke
        for i, r in enumerate(df.itertuples(index=False), 5):
            for j, v in enumerate(r, 1):
                o = ws.cell(i, j, "" if v is None or v == KHONG_THI or (isinstance(v, float) and pd.isna(v)) else v)
                o.border = ke
                o.alignment = Alignment(horizontal="left" if df.columns[j - 1] == "Họ và tên" else "center",
                                        vertical="center")
                if v == KHONG_THI:   # không thi: ô trống gạch chéo (như mẫu in phòng thi)
                    o.fill = PatternFill(fill_type="lightUp", fgColor="FF808080", bgColor="FFFFFFFF")
        for j, c in enumerate(df.columns, 1):
            rong = {"STT": 5, "SBD": 9, "Họ và tên": 28, "Lớp": 8, "Khối": 6}.get(c, 14)
            ws.column_dimensions[get_column_letter(j)].width = rong
        ws.row_dimensions[4].height = 50
        ws.freeze_panes = "E5" if "Họ và tên" in df.columns else None
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "4:4"
    ws = wb.active
    ws.title = "Toan_truong"
    _sheet(ws, bang, f"BẢNG TỔNG HỢP SBD & PHÒNG THI — {ky_thi}".strip(" —"))
    for lop, d in bang.groupby("Lớp", sort=False):
        k = khoi_cua(lop)
        cot = ["STT", "SBD", "Họ và tên", "Lớp"] + [n for n, _ in mon_theo_khoi.get(k, []) if n in d.columns]
        ten = re.sub(r"[\\/*?:\[\]]", "_", str(lop))[:31]
        _sheet(wb.create_sheet(ten), d[cot], f"LỚP {lop} — SBD & PHÒNG THI {ky_thi}".strip(" —"))
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def kiem_tra_trung_phong(ban: list[tuple]) -> pd.DataFrame:
    """ban: [(ngày, phút bắt đầu, phút kết thúc, phòng, môn, nguồn)] -> các cặp TRÙNG GIỜ cùng phòng nhưng KHÁC môn
    (1 phòng trong cùng khung giờ chỉ được 1 môn thi)."""
    dong = []
    theo: dict = {}
    for x in ban:
        theo.setdefault((x[0], str(x[3]).strip()), []).append(x)
    for (ngay, phong), ds in theo.items():
        ds = sorted(ds, key=lambda x: x[1])
        for i in range(len(ds)):
            for j in range(i + 1, len(ds)):
                a_, b_ = ds[i], ds[j]
                if b_[1] >= a_[2]:
                    break
                if _km(a_[4]) != _km(b_[4]):
                    g = lambda m: f"{m // 60:02d}:{m % 60:02d}"
                    dong.append({"Ngày": ngay, "Phòng": phong,
                                 "Môn 1": f"{a_[4]} ({g(a_[1])}–{g(a_[2])}, {a_[5]})",
                                 "Môn 2": f"{b_[4]} ({g(b_[1])}–{g(b_[2])}, {b_[5]})"})
    return pd.DataFrame(dong, columns=["Ngày", "Phòng", "Môn 1", "Môn 2"]).drop_duplicates()


def tach_so_do_theo_mon(trang: list[dict]) -> list[dict]:
    """Sơ đồ chỗ ngồi MỖI MÔN 1 trang: phòng thi nhiều môn (các buổi khác nhau) tách thành từng môn, mỗi trang chỉ
    học sinh thi môn đó. Phòng gộp môn thi cùng giờ ('cung_gio') giữ 1 sơ đồ chung."""
    ra = []
    for t in trang:
        mons = list(t.get("mon") or [])
        if len(mons) <= 1 or t.get("cung_gio"):
            ra.append(t)
            continue
        ca = t.get("ca") or {}
        if ca and len(set(ca.get(m, "") for m in mons)) < len(mons):
            # thi thử TN: các môn CÙNG CA (VD phòng ghép Địa + Sử thi 1 môn) ngồi cùng lúc -> 1 sơ đồ / ca
            for c_ in dict.fromkeys(ca.get(m, "") for m in mons):
                ms = [m for m in mons if ca.get(m, "") == c_]
                hs = [h for h in t.get("hs", []) if not h[3] or set(ms) & set(h[3])]
                if hs:
                    ra.append({**t, "mon": ms, "hs": hs, "ngay": {m: (t.get("ngay") or {}).get(m) for m in ms}})
            continue
        for m in mons:
            hs = [h for h in t.get("hs", []) if not h[3] or m in h[3]]
            if hs:
                ra.append({**t, "mon": [m], "hs": hs, "ngay": {m: (t.get("ngay") or {}).get(m)}})
    return ra


def xao_tron_cho_ngoi(trang: list[dict], hat_giong: int = 1, so_cot: int = 4) -> list[dict]:
    """Sơ đồ XÁO TRỘN: mỗi phòng xếp ngẫu nhiên (theo hạt giống — bấm xáo lại thì đổi) sao cho học sinh CÙNG LỚP
    hạn chế ngồi cạnh nhau (trái / phải / trước / sau). Danh sách phòng vẫn theo SBD; chỉ đổi thứ tự trên sơ đồ."""
    import random
    so_cot = max(int(so_cot), 1)
    ra = []
    for i_p, t in enumerate(trang):
        # hạt giống theo phòng + môn: mỗi môn 1 cách ngồi khác nhau, xuất lại vẫn giữ nguyên (cùng mã xáo)
        rng = random.Random(f"{int(hat_giong)}|{t.get('phong')}|{'+'.join(map(str, t.get('mon') or []))}|{i_p}")
        theo: dict = {}
        for h in t.get("hs", []):
            theo.setdefault(str(h[2]), []).append(h)
        for g in theo.values():
            rng.shuffle(g)
        cho = []
        while any(theo.values()):
            vi = len(cho)
            trai = cho[vi - 1][2] if vi % so_cot and cho else None   # noqa: E501
            truoc = cho[vi - so_cot][2] if vi >= so_cot else None
            con = [l for l, g in theo.items() if g]
            tot = [l for l in con if l != str(trai) and l != str(truoc)] or [l for l in con if l != str(trai)] or con
            lon = max(len(theo[l]) for l in tot)
            l_ = rng.choice([l for l in tot if len(theo[l]) >= lon - 1])
            cho.append(theo[l_].pop())
        ra.append({**t, "hs": cho, "xao_tron": True})
    return ra


def xuat_bao_cao(cac_bang: list[tuple], ten_truong: str = "", ky_thi: str = "") -> bytes:
    """cac_bang: [(tên sheet, tiêu đề, DataFrame | [(tiêu đề mục, DataFrame)])] -> Excel in A4 ngang, kẻ khung,
    tiêu đề đậm; 1 sheet có thể gồm nhiều bảng nhỏ xếp dọc."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    wb.remove(wb.active)
    mong = Side(style="thin", color="7F8FA6")
    ke = Border(left=mong, right=mong, top=mong, bottom=mong)
    nen_dau = PatternFill("solid", fgColor="DCEBFA")
    for ten_s, tieu, bang in cac_bang:
        ws = wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "_", ten_s)[:31])
        muc = bang if isinstance(bang, list) else [("", bang)]
        rong_max = max([len(d.columns) for _, d in muc if isinstance(d, pd.DataFrame)] + [1])
        ws.cell(1, 1, (ten_truong or "").upper()).font = Font(bold=True, size=11)
        ws.cell(2, 1, f"{tieu} — {ky_thi}".strip(" —")).font = Font(bold=True, size=14, color="1F3A8A")
        r = 4
        rong_cot: dict = {}
        for tieu_muc, df in muc:
            if not isinstance(df, pd.DataFrame) or df.empty:
                continue
            if tieu_muc:
                ws.cell(r, 1, tieu_muc).font = Font(bold=True, size=12, color="0B5394")
                r += 1
            for j, c in enumerate(df.columns, 1):
                o = ws.cell(r, j, str(c))
                o.font, o.fill, o.border = Font(bold=True), nen_dau, ke
                o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                rong_cot[j] = max(rong_cot.get(j, 6), min(len(str(c)) + 2, 18))
            ws.row_dimensions[r].height = 32
            trai = {j for j, c in enumerate(df.columns, 1)   # cột chữ dài -> canh trái cả cột
                    if df[c].astype(str).str.len().max() > 14}
            for i, row in enumerate(df.itertuples(index=False), r + 1):
                for j, v in enumerate(row, 1):
                    v = "" if v is None or (isinstance(v, float) and pd.isna(v)) else v
                    o = ws.cell(i, j, v)
                    o.border = ke
                    o.alignment = Alignment(horizontal="left" if j in trai else "center", vertical="center",
                                            wrap_text=True)
                    rong_cot[j] = max(rong_cot.get(j, 6), min(len(str(v)) + 2, 48))
            r += len(df) + 3
        for j, w in rong_cot.items():
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        _ = rong_max
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


COT_PHONG_TRUONG = ["Tên phòng", "Lớp đang học"]


def doc_ds_phong_truong(raw: pd.DataFrame) -> pd.DataFrame:
    """Danh sách phòng của trường (Excel/CSV): Tên phòng (bắt buộc) · Lớp đang học (lớp dùng phòng đó, có thể nhiều
    lớp cách nhau dấu phẩy VD '6.1, 10A1'). Không thấy tiêu đề thì cột đầu = tên phòng."""
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    raw.columns = range(raw.shape[1])
    dau, c_ten, c_lop = None, 0, None
    for i in range(min(len(raw), 15)):
        h = [tn.khoa(x) for x in raw.iloc[i].tolist()]
        j = next((j for j, x in enumerate(h) if x.startswith(("tenphong", "phong"))), None)
        if j is not None:
            dau, c_ten = i, j
            c_lop = next((j for j, x in enumerate(h) if x.startswith("lop")), None)
            break
    if dau is None and raw.shape[1] > 1:
        c_lop = 1
    ds = raw.iloc[(dau + 1) if dau is not None else 0:]

    def _o_(v):
        if tn._o_trong(v):
            return ""
        if isinstance(v, float) and float(v).is_integer():
            return str(int(v))
        return " ".join(str(v).split())
    ra = [{"Tên phòng": _o_(r[c_ten]), "Lớp đang học": _o_(r[c_lop]) if c_lop is not None else ""}
          for _, r in ds.iterrows() if _o_(r[c_ten])]
    return pd.DataFrame(ra, columns=COT_PHONG_TRUONG).drop_duplicates("Tên phòng").reset_index(drop=True)


def phong_cua_lop(ds_phong: pd.DataFrame | None) -> dict:
    """Danh sách phòng của trường -> {lớp: tên phòng} theo cột 'Lớp đang học'."""
    if not isinstance(ds_phong, pd.DataFrame) or ds_phong.empty or "Lớp đang học" not in ds_phong.columns:
        return {}
    ra = {}
    for _, r in ds_phong.iterrows():
        for l in re.split(r"[,;/\n]", str(r["Lớp đang học"] or "")):
            l = l.strip()
            if l and l.lower() != "nan":
                ra.setdefault(l, str(r["Tên phòng"]).strip())
    return ra


def file_mau_dshs(loai: str = "toan_truong") -> bytes:
    """File mẫu để upload đúng:
    - 'toan_truong': DSHS toàn trường + nhóm môn — STT · Lớp · Họ và tên · Mã Vnedu · các cột môn học lựa chọn
      (ô có chữ = học môn đó) · Môn thi TN (khối 12, VD 'Lý - Anh').
    - 'khoi12': DS nhóm môn học tự chọn và thi tốt nghiệp khối 12 — STT · Lớp · Họ và tên · Mã Vnedu · Môn lựa chọn
      (tổ hợp môn thi TN tự chọn, VD 'Lý - Anh'; 1 môn thì ghi 1 môn).
    Có sheet 'Huong_dan' ghi cách viết tên môn."""
    import io
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as cot

    wb = Workbook()
    ws = wb.active
    mong = Side(style="thin", color="FF94A3B8")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    dam = Font(name="Times New Roman", size=12, bold=True)
    thuong = Font(name="Times New Roman", size=12)
    giua = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if loai == "khoi12":
        ws.title = "Khối 12"
        tieu = "DANH SÁCH NHÓM MÔN HỌC TỰ CHỌN VÀ THI TỐT NGHIỆP - KHỐI 12"
        cot_ = ["STT", "Lớp \n2026-2027", "Họ và tên", "Mã Vnedu", "Môn lựa chọn"]
        rong = [6, 12, 30, 16, 22]
        mau = [("12C1", "Nguyễn Văn An", "2302215001", "Lý - Anh"),
               ("12C1", "Trần Thị Bình", "2302215002", "Sử - GDKTPL"),
               ("12C2", "Lê Minh Châu", "2302215003", "Lý - Hóa"),
               ("12C2", "Phạm Gia Huy", "2302215004", "Địa")]
        dong = [[i + 1, *r] for i, r in enumerate(mau)]
    else:
        ws.title = "DSHS"
        tieu = "DSHS TOÀN TRƯỜNG NĂM HỌC 2026-2027"
        cot_ = ["STT", "Lớp \n2026-2027", "Họ và tên", "Mã Vnedu", "Địa", "GDKTPL", "Hóa", "Sinh", "Lý", "Tin",
                "Môn thi TN"]
        rong = [6, 12, 30, 16, 8, 10, 8, 8, 8, 8, 16]
        mau = [("6.1", "Nguyễn Thiên Ân", "2502500001", "", "", "", "", "", "", ""),
               ("10A1", "Trần Bảo Ngọc", "2502500002", "Địa", "GDKTPL", "", "", "", "", ""),
               ("11B1", "Lê Gia Hân", "2502500003", "", "", "Hóa", "Sinh", "Lý", "", ""),
               ("12C1", "Phạm Minh Khôi", "2502500004", "Địa", "GDKTPL", "", "", "", "", "Sử - Anh"),
               ("12C2", "Võ Thảo My", "2502500005", "", "", "Hóa", "", "Lý", "", "Lý - Hóa")]
        dong = [[i + 1, *r] for i, r in enumerate(mau)]
    n = len(cot_)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    ws.cell(1, 1, tieu).font = Font(name="Times New Roman", size=13, bold=True)
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n)
    ws.cell(2, 1, "Giữ nguyên dòng tiêu đề cột (dòng 4); nhập từ dòng 5. Xoá các dòng ví dụ trước khi upload."
            ).font = Font(name="Times New Roman", size=10, italic=True, color="FF64748B")
    hd = 4
    for j, (c, w) in enumerate(zip(cot_, rong), start=1):
        x = ws.cell(hd, j, c)
        x.font, x.alignment, x.border = dam, giua, vien
        x.fill = PatternFill("solid", fgColor="FFE4EAF3")
        ws.column_dimensions[cot(j)].width = w
    ws.row_dimensions[hd].height = 32
    for i, r in enumerate(dong, start=hd + 1):
        for j, v in enumerate(r, start=1):
            x = ws.cell(i, j, v if v != "" else None)
            x.font, x.border = thuong, vien
            x.alignment = Alignment(horizontal="left" if j == 3 else "center", vertical="center")
            if j in (2, 4):
                x.number_format = "@"   # lớp '6.1', mã Vnedu giữ dạng chữ
    ws.freeze_panes = ws.cell(hd + 1, 1)
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.page_setup.orientation = "landscape" if n > 6 else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    h = wb.create_sheet("Huong_dan")
    huong = [
        ("Cột", "Cách ghi"),
        ("Lớp", "Tên lớp năm học mới, VD 6.1, 10A1, 12C3 (định dạng chữ để 6.1 không thành 6,1)."),
        ("Họ và tên", "Đầy đủ họ tên học sinh."),
        ("Mã Vnedu", "Mã định danh / mã Vnedu (không bắt buộc) — dùng làm Mã HS."),
    ] + ([("Môn lựa chọn", "Tổ hợp môn thi TN tự chọn, cách nhau dấu '-' hoặc ',' — VD: Lý - Anh · Sử - GDKTPL · "
                           "Lý - Hóa. Em thi 1 môn thì ghi 1 môn (VD Địa).")] if loai == "khoi12" else [
          ("Các cột môn (Địa, GDKTPL, Hóa, Sinh, Lý, Tin…)", "Ô có chữ (VD ghi lại tên môn hoặc x) = học môn lựa chọn "
           "đó; để trống = không học. Thêm / bớt cột môn tuỳ trường."),
          ("Môn thi TN", "Chỉ khối 12: 2 môn tự chọn thi tốt nghiệp, VD Lý - Anh.")]) + [
        ("Tên môn viết tắt app hiểu", "Lý, Hóa, Sinh, Sử, Địa, Anh, GDKTPL (GDKT&PL), Tin, Công nghệ… (viết đủ cũng được)."),
    ]
    for i, (a, b) in enumerate(huong, start=1):
        h.cell(i, 1, a).font = dam if i == 1 else Font(name="Times New Roman", size=12, bold=True)
        h.cell(i, 2, b).font = dam if i == 1 else thuong
        h.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
    h.column_dimensions["A"].width, h.column_dimensions["B"].width = 34, 90
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
