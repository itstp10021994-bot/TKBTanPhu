"""
Xếp phòng thi TỐT NGHIỆP THPT theo môn tự chọn (khối 12).

Mỗi học sinh thi 2 môn tự chọn (VD "Lý - Anh"). Cách xếp:
  1. Đếm số học sinh thi từng môn trên toàn khối. Với mỗi học sinh, môn có
     NHIỀU học sinh thi hơn là MÔN 1, môn còn lại là MÔN 2 (cùng số thì theo
     tên môn) -> "Lý - Anh" và "Anh - Lý" là cùng 1 cặp.
  2. Gom học sinh theo môn 1. Trong mỗi nhóm môn 1, học sinh cùng cặp
     (môn 1, môn 2) được xếp kín từng phòng trước (phòng thuần 1 cặp môn);
     phần lẻ của các cặp được ghép tiếp vào phòng chung môn 1, cặp đông
     trước -> số phòng ít nhất và nhiều phòng thi chung cả môn 1 lẫn môn 2.
  3. MỖI PHÒNG CHỈ CÓ 1 MÔN 1 (bắt buộc) — chỉ môn 2 được ghép. Nhóm môn 1 ít
     học sinh vẫn có phòng riêng.
  4. SBD đánh liên tục theo thứ tự phòng.

Độc lập với Streamlit để dễ kiểm thử.
"""

from __future__ import annotations

import io
import re
import time
import unicodedata
from collections import Counter, defaultdict

import pandas as pd

COT_MA, COT_TEN, COT_LOP, COT_MON = "Mã HS", "Họ và tên", "Lớp", "Môn thi"
COT_CHUAN = [COT_MA, COT_TEN, COT_LOP, COT_MON]
COT_LC = "Môn lựa chọn"   # tuỳ chọn: môn lựa chọn học ở trường (VD Lý, Hóa) — trùng môn TN thì thi chung, khác thì thi riêng

# Tên viết tắt / cách ghi thường gặp -> tên môn chuẩn
_TEN_MON = {
    "ly": "Vật lí", "vatly": "Vật lí", "vatli": "Vật lí", "li": "Vật lí",
    "anh": "Tiếng Anh", "tienganh": "Tiếng Anh", "av": "Tiếng Anh", "nn": "Tiếng Anh", "ngoaingu": "Tiếng Anh",
    "dia": "Địa lí", "diali": "Địa lí", "dialy": "Địa lí",
    "su": "Lịch sử", "lichsu": "Lịch sử",
    "hoa": "Hóa học", "hoahoc": "Hóa học",
    "sinh": "Sinh học", "sinhhoc": "Sinh học",
    "gdktpl": "GDKT&PL", "gdkt": "GDKT&PL", "kinhtephapluat": "GDKT&PL", "giaoduckinhtevaphapluat": "GDKT&PL",
    "tin": "Tin học", "tinhoc": "Tin học",
    "congnghe": "Công nghệ", "cn": "Công nghệ",
    "cncn": "Công nghệ công nghiệp", "congnghecongnghiep": "Công nghệ công nghiệp",
    "cnnn": "Công nghệ nông nghiệp", "congnghenongnghiep": "Công nghệ nông nghiệp",
    "phap": "Tiếng Pháp", "tiengphap": "Tiếng Pháp", "nhat": "Tiếng Nhật", "tiengnhat": "Tiếng Nhật",
    "trung": "Tiếng Trung", "tiengtrung": "Tiếng Trung", "han": "Tiếng Hàn", "tienghan": "Tiếng Hàn",
}
_TACH = re.compile(r"\s*[-–—,;+/|&]\s*|\s+và\s+")


def khoa(text) -> str:
    t = str(text or "").replace("đ", "d").replace("Đ", "D")
    t = "".join(c for c in unicodedata.normalize("NFKD", t) if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]", "", t.lower())


def _o_trong(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in ("", "nan", "none")


def chuan_mon(ten: str) -> str:
    return _TEN_MON.get(khoa(ten), " ".join(str(ten).split()))


def tach_mon(o) -> list[str]:
    """'Lý - Anh ' -> ['Vật lí', 'Tiếng Anh'] ; 'GDKTPL-Địa' -> ['GDKT&PL', 'Địa lí']."""
    if _o_trong(o):
        return []
    text = str(o).replace("GDKT&PL", "GDKTPL").replace("GDKT-PL", "GDKTPL")
    ds = []
    for p in _TACH.split(text):
        if p.strip():
            m = chuan_mon(p)
            if m not in ds:
                ds.append(m)
    return ds


def _tim_cot(cot: list[str], mau: list[str], tranh: tuple = ()) -> str | None:
    for m in mau:
        for c in cot:
            k = khoa(c)
            if m in k and not any(t in k for t in tranh):
                return c
    return None


def doc_danh_sach(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """Bảng học sinh upload lên (tự tìm dòng tiêu đề và các cột) -> 4 cột chuẩn."""
    ghi_chu = []
    df = df.dropna(how="all").dropna(axis=1, how="all")
    # dòng tiêu đề có thể nằm dưới vài dòng trống / tiêu đề trường
    if not _tim_cot([str(c) for c in df.columns], ["hovaten", "hoten"]):
        for i in range(min(len(df), 15)):
            hang = [str(v) for v in df.iloc[i].tolist()]
            if _tim_cot(hang, ["hovaten", "hoten"]):
                df = df.iloc[i + 1:].copy()
                df.columns = [" ".join(h.split()) for h in hang]
                break
    cot = [str(c) for c in df.columns]
    c_mon = _tim_cot(cot, ["monthitn", "monthitotnghiep", "thitn", "thitotnghiep", "monthi", "monduthi"])
    c_lop = _tim_cot(cot, ["lop"], tranh=("tuchon",))
    c_ten = _tim_cot(cot, ["hovaten", "hoten", "tenhocsinh"])
    c_ma = _tim_cot(cot, ["mavnedu", "mahocsinh", "mahs", "madinhdanh", "sbd", "mshs", "ma"], tranh=("mon",))
    c_lc = _tim_cot(cot, ["monluachon", "luachon", "monhocluachon"])
    if c_lc == c_mon:
        c_lc = None
    if not c_mon and c_lc:   # mẫu khối 12 chỉ có 1 cột 'Môn lựa chọn' ghi tổ hợp (VD 'Lý - Anh') = môn thi TN tự chọn
        c_mon, c_lc = c_lc, None
        ghi_chu.append("Cột 'Môn lựa chọn' ghi tổ hợp môn (VD Lý - Anh) → dùng làm môn thi TN tự chọn.")
    if not c_mon or not c_lop:
        raise ValueError("Không tìm thấy cột 'Lớp' và cột 'Môn thi TN' (VD: Lý - Anh) trong file.")
    ra = pd.DataFrame({
        COT_MA: df[c_ma].map(lambda v: "" if _o_trong(v) else str(v).strip()) if c_ma else "",
        COT_TEN: df[c_ten].map(lambda v: "" if _o_trong(v) else " ".join(str(v).split())) if c_ten else "",
        COT_LOP: df[c_lop].map(lambda v: "" if _o_trong(v) else str(v).strip()),
        COT_MON: df[c_mon].map(lambda v: ", ".join(tach_mon(v))),
    })
    if c_lc:
        ra[COT_LC] = df[c_lc].map(lambda v: ", ".join(tach_mon(v)))
    ra = ra[(ra[COT_LOP] != "") | (ra[COT_TEN] != "")].reset_index(drop=True)
    ghi_chu.append(f"Cột dùng: Lớp = '{c_lop}', Họ tên = '{c_ten}', Mã = '{c_ma}', Môn thi = '{c_mon}'"
                   + (f", Môn lựa chọn = '{c_lc}'." if c_lc else "."))
    mot = int((ra[COT_MON].map(lambda v: len(tach_mon(v))) == 1).sum())
    if mot:
        ghi_chu.append(f"⚠️ {mot} thí sinh chỉ ghi 1 môn tự chọn — vẫn xếp phòng cho môn đó.")
    thieu = int((ra[COT_MON] == "").sum())
    if thieu:
        ghi_chu.append(f"⚠️ {thieu} học sinh chưa có môn thi — sẽ không được xếp phòng.")
    return ra, ghi_chu


COT_TEN_PHONG, COT_SUC_CHUA = "Tên phòng", "Sức chứa"
COT_UU_TIEN = "Ưu tiên"   # Cao / Bình thường / Thấp: phòng ưu tiên cao dùng trước, xếp đông; thấp xếp ít / không dùng
MUC_UU_TIEN = ["Cao", "Bình thường", "Thấp"]


def muc_uu_tien(v) -> int:
    """'Cao'/1 -> 0, 'Thấp'/3 -> 2, còn lại (trống, 'Bình thường', 2) -> 1."""
    k = khoa(str(v)) if not _o_trong(v) else ""
    if k in ("cao", "1", "10", "uutien", "uutiencao") or k.startswith("cao"):
        return 0
    if k in ("thap", "3", "30") or k.startswith("thap"):
        return 2
    return 1


def chia_si_so(phong: list[tuple[int, int]], n: int) -> list[int]:
    """phong: [(sức chứa, mức ưu tiên 0/1/2)] -> sĩ số từng phòng. Mức ưu tiên cao xếp KÍN trước; trong cùng
    1 mức chia đều (phòng nhỏ tính trước, không vượt sức chứa); mức thấp chỉ nhận phần còn lại (có thể 0)."""
    si_so, con = [0] * len(phong), int(n)
    for muc in sorted({m for _, m in phong}):
        nhom = [j for j, (_, m) in enumerate(phong) if m == muc]
        if con >= sum(phong[j][0] for j in nhom):
            for j in nhom:
                si_so[j] = phong[j][0]
            con -= sum(phong[j][0] for j in nhom)
            continue
        for k, j in enumerate(sorted(nhom, key=lambda j: (phong[j][0], j))):
            si_so[j] = min(phong[j][0], -(-con // (len(nhom) - k)))
            con -= si_so[j]
        con = 0
    return si_so


def doc_danh_sach_phong(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """File danh sách phòng (tự tìm dòng tiêu đề) -> 2 cột: Tên phòng, Sức chứa."""
    df = df.dropna(how="all").dropna(axis=1, how="all")
    mau_ten, mau_so = ["tenphong", "phongthi", "phong", "ten"], ["succhua", "soluong", "socho", "siso", "sl", "sohs"]
    if not (_tim_cot([str(c) for c in df.columns], mau_ten, tranh=("succhua",))
            and _tim_cot([str(c) for c in df.columns], mau_so)):
        for i in range(min(len(df), 15)):
            hang = [str(v) for v in df.iloc[i].tolist()]
            if _tim_cot(hang, mau_so) and _tim_cot(hang, mau_ten, tranh=("succhua",)):
                df = df.iloc[i + 1:].copy()
                df.columns = [" ".join(h.split()) for h in hang]
                break
    cot = [str(c) for c in df.columns]
    c_so = _tim_cot(cot, mau_so)
    c_ten = _tim_cot([c for c in cot if c != c_so], mau_ten)
    if not c_ten or not c_so:
        raise ValueError("Không tìm thấy cột 'Tên phòng' và cột 'Sức chứa' (hoặc 'Số lượng') trong file.")
    c_ut = _tim_cot([c for c in cot if c not in (c_so, c_ten)], ["uutien", "mucuutien", "thutu"])
    ra = pd.DataFrame({
        COT_TEN_PHONG: df[c_ten].map(lambda v: "" if _o_trong(v) else " ".join(str(v).split())),
        COT_SUC_CHUA: pd.to_numeric(df[c_so], errors="coerce"),
        COT_UU_TIEN: (df[c_ut].map(lambda v: MUC_UU_TIEN[muc_uu_tien(v)]) if c_ut else MUC_UU_TIEN[1]),
    })
    ra = ra[ra[COT_TEN_PHONG] != ""]
    loi = ra[ra[COT_SUC_CHUA].isna() | (ra[COT_SUC_CHUA] <= 0)]
    ra = ra.drop(loi.index)
    ra[COT_SUC_CHUA] = ra[COT_SUC_CHUA].astype(int)
    ghi_chu = [f"Cột dùng: Tên phòng = '{c_ten}', Sức chứa = '{c_so}'."]
    if len(loi):
        ghi_chu.append(f"⚠️ Bỏ {len(loi)} phòng không có sức chứa hợp lệ: {', '.join(loi[COT_TEN_PHONG])}.")
    return ra.reset_index(drop=True), ghi_chu


def uu_tien_tu_bang(df: pd.DataFrame | None) -> dict:
    """Bảng phòng -> {tên phòng: mức ưu tiên 0/1/2} (thiếu cột -> rỗng = mọi phòng bình thường)."""
    if df is None or df.empty or COT_UU_TIEN not in df.columns:
        return {}
    return {" ".join(str(r[COT_TEN_PHONG]).split()): muc_uu_tien(r[COT_UU_TIEN])
            for _, r in df.iterrows() if not _o_trong(r.get(COT_TEN_PHONG))}


def _sap_uu_tien(phong_thi, uu_tien_phong):
    """Danh sách phòng xếp lại: ưu tiên cao trước (giữ thứ tự trong cùng mức)."""
    if not phong_thi or not uu_tien_phong:
        return list(phong_thi or [])
    return sorted(phong_thi, key=lambda p: uu_tien_phong.get(p[0], 1))


def phong_tu_bang(df: pd.DataFrame | None) -> list[tuple[str, int]]:
    """Bảng phòng (đã sửa trên app) -> [(tên, sức chứa)] hợp lệ, giữ thứ tự."""
    if df is None or df.empty:
        return []
    ra = []
    for _, r in df.iterrows():
        ten, so = r.get(COT_TEN_PHONG), pd.to_numeric(r.get(COT_SUC_CHUA), errors="coerce")
        if not _o_trong(ten) and pd.notna(so) and so > 0:
            ra.append((" ".join(str(ten).split()), int(so)))
    return ra


def _xep_vao_phong(nhom_le: list[list], cho: list[int]) -> list[list]:
    """Xếp các nhóm (mỗi nhóm cùng cặp môn) vào các phòng có sức chứa `cho`: nhóm lớn vào trước, nhóm vừa
    chỗ trống thì đặt NGUYÊN vào phòng vừa khít nhất; nhóm không vừa chỗ nào mới bị tách, phần tách vào
    phòng còn trống nhiều nhất -> mỗi phòng ít cặp môn nhất có thể."""
    phong = [[] for _ in cho]
    for g in sorted(nhom_le, key=lambda g: -len(g)):
        vua = [i for i in range(len(cho)) if cho[i] - len(phong[i]) >= len(g)]
        if vua:
            phong[min(vua, key=lambda i: cho[i] - len(phong[i]) - len(g))].extend(g)
            continue
        con = list(g)
        while con:
            i = max(range(len(cho)), key=lambda i: cho[i] - len(phong[i]))
            trong = cho[i] - len(phong[i])
            phong[i].extend(con[:trong]); con = con[trong:]
    return phong


UU_TIEN_MON, UU_TIEN_PHONG = "mon", "phong"
KHONG_KHA_THI = "INFEASIBLE"   # bộ giải chứng minh không có lời giải (khác với hết giờ)


def _toi_uu_theo_phong(hs: list[dict], hang: dict, phong_ds: list[tuple], suc_chua: int, co_ds_phong: bool,
                       gioi_han_giay: float = 10.0, uu_tien: str = UU_TIEN_PHONG, max_mon2: int = 2,
                       max_mon1: int = 1, huong: dict | None = None, khong_tach_cap: bool = False,
                       max_mon_ca: int = 0, max_cung_lop: int = 0, si_so_min: int = 0,
                       uu_tien_phong: dict | None = None):
    """Xếp đến TỪNG PHÒNG bằng OR-Tools CP-SAT. Mỗi phòng thuộc 1 "mẫu" (môn thi số 1 ⊆ A, môn thi số 2 ⊆ S):
    |A| <= max_mon1, |S| <= max_mon2. Chọn môn thi số 1 của từng em (hoặc theo `huong` = {frozenset(cặp): môn 1}
    cố định) và số phòng mỗi mẫu/sức chứa, ưu tiên (giảm dần):
      "phong": [tự thêm phòng] → ít phòng → ít môn thi cả 2 lần → ít môn ở ca đông môn hơn → trộn lớp
               → ít phòng ghép 2 môn 1 → ít HS lệch → ít chỗ trống
      "mon":   [tự thêm phòng] → ít môn thi cả 2 lần → ít môn ở ca đông môn hơn → ít HS lệch → ít phòng
               → ít phòng ghép → ít chỗ trống
    khong_tach_cap=True: cả cặp môn cùng 1 hướng (để điền được vào bảng tự chọn).
    Trộn lớp: cực tiểu số em CÙNG LỚP nhiều nhất trong 1 phòng (sau số phòng / số môn mỗi ca);
    max_cung_lop > 0: thêm ràng buộc cứng mỗi phòng tối đa chừng ấy em cùng lớp.
    -> ([(tên | None, sức chứa, [hs])], phòng danh sách không dùng, số phòng tự thêm) | None. Gán h["mon1"], h["mon2"]."""
    from itertools import combinations
    from ortools.sat.python import cp_model

    def _k(h):
        return tuple(sorted(h["mon"], key=lambda m: hang[m])[:2])
    nhom = defaultdict(list)
    for h in hs:
        nhom[_k(h)].append(h)
    # theo vần ABC (không theo lớp) -> khi 1 cặp môn chia 2 hướng / nhiều mẫu phòng, các lớp được trộn đều
    cap = {k: sorted(v, key=lambda h: (khoa_ten_vn(h["ten"]), h["lop"])) for k, v in nhom.items() if len(k) == 2}
    don = {k[0]: v for k, v in nhom.items() if len(k) == 1}
    mon = sorted({m for h in hs for m in h["mon"]}, key=lambda m: hang[m])
    huong = huong or {}
    cho_phep = {}   # (cặp, môn thi số 1) có được không
    for p in cap:
        chon = huong.get(frozenset(p))
        for x in p:
            cho_phep[(p, x)] = chon is None or chon == x
    ban = defaultdict(set)   # môn thi số 1 -> các môn thi số 2 có thể
    for p in cap:
        for x in p:
            if cho_phep[(p, x)]:
                ban[x].add(p[1] if x == p[0] else p[0])
    mau = []
    nhom_A = [(a,) for a in mon] + (list(combinations(mon, 2)) if max_mon1 >= 2 else [])
    for A in nhom_A:
        if not all(ban[a] or a in don for a in A):
            continue
        doi = sorted(set().union(*(ban[a] for a in A)), key=lambda m: hang[m])
        # chỉ giữ mẫu có ĐỦ max_mon2 môn 2 (mẫu ít môn hơn bị mẫu chứa nó bao trùm -> thừa)
        for S in combinations(doi, min(max_mon2, len(doi))):
            if len(A) == 2 and not all(a in don or ban[a] & set(S) for a in A):
                continue
            mau.append((A, S))
    n = len(hs)
    them = -(-n // suc_chua) + len(mon)
    kho = list(phong_ds) + [(None, suc_chua)] * them
    loai = defaultdict(list)   # (sức chứa, tự thêm?, mức ưu tiên) -> chỉ số phòng
    uu = uu_tien_phong or {}
    for r, (t, c) in enumerate(kho):
        loai[(c, t is None, 2 if t is None else uu.get(t, 1))].append(r)

    m = cp_model.CpModel()
    y = {}
    for p, ds in cap.items():
        if not cho_phep[(p, p[1])]:
            y[p] = len(ds)
        elif not cho_phep[(p, p[0])]:
            y[p] = 0
        elif khong_tach_cap:
            t = m.NewBoolVar("")
            y[p] = len(ds) * t
        else:
            y[p] = m.NewIntVar(0, len(ds), "")
    f = defaultdict(list)   # (cặp, môn 1) -> [(mẫu, biến)]
    g = defaultdict(list)   # môn (HS 1 môn) -> [(mẫu, biến)]
    vao = defaultdict(list)   # mẫu -> biến số HS
    for i, (A, S) in enumerate(mau):
        for p, ds in cap.items():
            for x in p:
                khac = p[1] if x == p[0] else p[0]
                if cho_phep[(p, x)] and x in A and khac in S:
                    v = m.NewIntVar(0, len(ds), "")
                    f[(p, x)].append((i, v)); vao[i].append(v)
        for a in A:
            if a in don:
                v = m.NewIntVar(0, len(don[a]), "")
                g[a].append((i, v)); vao[i].append(v)
    for p, ds in cap.items():
        m.Add(sum(v for _, v in f[(p, p[0])]) == y[p])
        m.Add(sum(v for _, v in f[(p, p[1])]) == len(ds) - y[p])
    for a, ds in don.items():
        m.Add(sum(v for _, v in g[a]) == len(ds))
    r = {(i, k): m.NewIntVar(0, len(rs), "") for i in range(len(mau)) for k, rs in loai.items()}
    fc = {}   # (cặp, môn 1, lớp, mẫu) -> số HS
    cung_lop = 0   # số em cùng lớp nhiều nhất trong 1 phòng (cực tiểu sau các mục tiêu chính)
    if True:
        L = int(max_cung_lop) if max_cung_lop and int(max_cung_lop) > 0 else max(k[0] for k in loai)
        lop_cap = {p: Counter(h["lop"] for h in ds) for p, ds in cap.items()}
        lop_don = {a: Counter(h["lop"] for h in ds) for a, ds in don.items()}
        theo_lop = defaultdict(list)   # (mẫu, lớp) -> biến
        for p in cap:
            for x in p:
                for i, v in f[(p, x)]:
                    vs = []
                    for c, sl in lop_cap[p].items():
                        fc[(p, x, c, i)] = w = m.NewIntVar(0, sl, "")
                        vs.append(w); theo_lop[(i, c)].append(w)
                    m.Add(sum(vs) == v)
            for c, sl in lop_cap[p].items():
                m.Add(sum(w for (pp, _, cc, _), w in fc.items() if pp == p and cc == c) == sl)
        for a in don:
            for i, v in g[a]:
                vs = []
                for c, sl in lop_don[a].items():
                    fc[(a, a, c, i)] = w = m.NewIntVar(0, sl, "")
                    vs.append(w); theo_lop[(i, c)].append(w)
                m.Add(sum(vs) == v)
            for c, sl in lop_don[a].items():
                m.Add(sum(w for (pp, _, cc, _), w in fc.items() if pp == a and cc == c) == sl)
        # mỗi phòng của mẫu i có tối đa cung_lop em lớp c:  Σ(lớp c vào mẫu i) <= cung_lop × số phòng mẫu i
        cung_lop = m.NewIntVar(1, L, "")
        tong_phong = sum(len(rs) for rs in loai.values())
        for i in sorted({i for (i, _) in theo_lop}):
            so_i = m.NewIntVar(0, tong_phong, "")
            m.Add(so_i == sum(r[(i, k)] for k in loai))
            tran = m.NewIntVar(0, L * tong_phong, "")
            m.AddMultiplicationEquality(tran, [cung_lop, so_i])
            for c in sorted({c for (ii, c) in theo_lop if ii == i}):
                m.Add(sum(theo_lop[(i, c)]) <= tran)
    for i in range(len(mau)):
        m.Add(sum(vao[i]) <= sum(k[0] * r[(i, k)] for k in loai))
        if si_so_min and int(si_so_min) > 0:   # không có phòng quá ít học sinh (chia đều trong các phòng cùng mẫu)
            m.Add(sum(vao[i]) >= int(si_so_min) * sum(r[(i, k)] for k in loai))
    for k, rs in loai.items():
        m.Add(sum(r[(i, k)] for i in range(len(mau))) <= len(rs))
    tong = Counter(x for h in hs for x in _k(h))
    co, lech, co1, co2 = [], [], [], []
    for a in mon:
        n1 = sum(y[p] for p in cap if p[0] == a) + sum(len(cap[p]) - y[p] for p in cap if p[1] == a) \
            + len(don.get(a, []))
        c1, c2, tren = m.NewBoolVar(""), m.NewBoolVar(""), m.NewBoolVar("")
        m.Add(n1 <= tong[a] * c1)
        m.Add(tong[a] - n1 <= tong[a] * c2)
        l = m.NewIntVar(0, tong[a], "")
        m.Add(l >= n1 - tong[a] * tren)
        m.Add(l >= tong[a] - n1 - tong[a] * (1 - tren))
        co += [c1, c2]; co1.append(c1); co2.append(c2); lech.append(l)
    so_phong = sum(r.values())
    tu_them = sum(v for (i, k), v in r.items() if k[1])
    ghep = sum(v for (i, k), v in r.items() if len(mau[i][0]) > 1)
    cho = sum(k[0] * v for (i, k), v in r.items())
    tach, hs_lech = sum(co), sum(lech)
    # số môn của ca đông môn hơn (càng nhỏ càng cân bằng 2 ca: VD ca 1 có 5 môn, ca 2 có 5 môn)
    mon_ca_max = m.NewIntVar(0, len(mon), "")
    m.Add(mon_ca_max >= sum(co1))
    m.Add(mon_ca_max >= sum(co2))
    if max_mon_ca and int(max_mon_ca) > 0:   # ràng buộc cứng: mỗi ca tối đa N môn
        m.Add(mon_ca_max <= int(max_mon_ca))
    phong_uu = sum(k[2] * v for (i, k), v in r.items())   # dùng phòng ưu tiên cao trước
    bac = ([so_phong, tach, mon_ca_max, cung_lop, ghep, hs_lech, phong_uu, cho] if uu_tien == UU_TIEN_PHONG
           else [tach, mon_ca_max, hs_lech, so_phong, cung_lop, ghep, phong_uu, cho])
    if co_ds_phong:
        bac.insert(0, tu_them)
    bien = [v for v in y.values() if not isinstance(v, int) and hasattr(v, "Index")] + list(r.values())
    giai = None
    het_gio = time.monotonic() + max(float(gioi_han_giay), 2.0)   # giới hạn THỜI GIAN THỰC cho cả lần giải
    for so_bac, muc_tieu in enumerate(bac):   # giải lần lượt từng bậc ưu tiên; seed cố định -> kết quả tất định
        m.Minimize(muc_tieu)
        sv = cp_model.CpSolver()
        # 1 luồng: máy chủ Streamlit miễn phí chỉ ~2 nhân CPU, nhiều luồng sẽ bị giới hạn CPU (throttle);
        # thử nghiệm: kết quả gần như nhau mà tốn CPU ít hơn 3–4 lần
        sv.parameters.num_workers = 1
        sv.parameters.random_seed = 2026
        sv.parameters.max_deterministic_time = max(1.0, gioi_han_giay / len(bac))
        con_lai = het_gio - time.monotonic()
        if giai is not None and con_lai <= 0.2:
            break   # hết giờ: giữ kết quả các bậc đã giải
        # bậc đầu (tìm phương án khả thi) được nhiều thời gian hơn; máy chậm vẫn không treo lâu
        sv.parameters.max_time_in_seconds = max(0.5, con_lai * (0.4 if so_bac == 0 else 1 / (len(bac) - so_bac)))
        st = sv.Solve(m)
        if st not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            if giai is None:
                return KHONG_KHA_THI if st == cp_model.INFEASIBLE else None
            break
        giai = sv
        m.ClearHints()
        for v in bien:
            m.AddHint(v, sv.Value(v))
        m.Add(muc_tieu <= int(round(sv.ObjectiveValue())))
    gt = lambda v: v if isinstance(v, int) else giai.Value(v)   # noqa: E731

    # gán môn thi số 1 và mẫu phòng cho từng học sinh
    hs_mau = defaultdict(list)
    if fc:   # có giới hạn số em cùng lớp: chia theo từng lớp
        for p, ds in list(cap.items()) + [((a,), ds) for a, ds in don.items()]:
            khoa_p = p if len(p) == 2 else p[0]
            for c in sorted({h["lop"] for h in ds}):
                con = [h for h in ds if h["lop"] == c]
                for x in (p if len(p) == 2 else (p[0],)):
                    for (pp, xx, cc, i), w in fc.items():
                        if pp == khoa_p and xx == x and cc == c:
                            so = giai.Value(w)
                            for h in con[:so]:
                                h["mon1"] = x
                                h["mon2"] = " + ".join(t for t in sorted(h["mon"], key=lambda t: hang[t]) if t != x)
                            hs_mau[i] += con[:so]; con = con[so:]
    for p, ds in ([] if fc else cap.items()):
        k1 = gt(y[p])
        for x, phan in ((p[0], ds[:k1]), (p[1], ds[k1:])):
            vt = 0
            for i, v in f[(p, x)]:
                so = giai.Value(v)
                hs_mau[i] += phan[vt:vt + so]; vt += so
            for h in phan:
                h["mon1"] = x
                h["mon2"] = " + ".join(t for t in sorted(h["mon"], key=lambda t: hang[t]) if t != x)
    for a, ds in ([] if fc else don.items()):
        vt = 0
        for i, v in g[a]:
            so = giai.Value(v)
            hs_mau[i] += ds[vt:vt + so]; vt += so
    # cấp phòng thật: mẫu có môn 1 đông trước lấy phòng đầu danh sách
    con = {k: list(rs) for k, rs in loai.items()}
    phong_mau = []
    for i in sorted(range(len(mau)), key=lambda i: (tuple(hang[a] for a in mau[i][0]), -len(hs_mau[i]), i)):
        rs = []
        for k in loai:
            so = giai.Value(r[(i, k)])
            rs += con[k][:so]; con[k] = con[k][so:]
        if rs and hs_mau[i]:
            phong_mau.append((i, sorted(rs)))
    phong, dung, mau_phong = [], set(), []
    for i, rs in phong_mau:
        ds = sorted(hs_mau[i], key=lambda h: (h["lop"], khoa_ten_vn(h["ten"])))
        # chia đều trong cùng mức ưu tiên; phòng ưu tiên cao xếp kín trước
        si_so = dict(zip(rs, chia_si_so([(kho[rr][1], 2 if kho[rr][0] is None else uu.get(kho[rr][0], 1))
                                          for rr in rs], len(ds))))
        # XÁO TRỘN LỚP: chia lần lượt (vòng tròn) từng em, đã sắp theo lớp, vào các phòng cùng mẫu
        # -> mỗi lớp rải đều ra các phòng, không dồn 1 lớp vào 1 phòng (mọi phòng cùng mẫu đều đúng ràng buộc môn)
        rs = [rr for rr in rs if si_so[rr]]
        noi = {rr: [] for rr in rs}
        j = 0
        for h in ds:
            while len(noi[rs[j % len(rs)]]) >= si_so[rs[j % len(rs)]]:
                j += 1
            noi[rs[j % len(rs)]].append(h); j += 1
        for rr in rs:
            phong.append((kho[rr][0], kho[rr][1], noi[rr])); dung.add(rr); mau_phong.append(mau[i])
    phong = _tron_lop(phong, mau_phong, _k)
    if uu:   # các phòng CÙNG sức chứa: phòng ưu tiên cao nhận nhóm đông hơn (chỉ đổi tên phòng, ràng buộc giữ nguyên)
        theo_cho = defaultdict(list)
        for j, (t, c, _) in enumerate(phong):
            if t is not None:
                theo_cho[c].append(j)
        for c, js in theo_cho.items():
            ten = sorted((phong[j][0] for j in js), key=lambda t: (uu.get(t, 1), [x for x, _ in phong_ds].index(t)))
            for t, j in zip(ten, sorted(js, key=lambda j: (-len(phong[j][2]), j))):
                phong[j] = (t, c, phong[j][2])
    phong_trong = [kho[i] for i in range(len(phong_ds)) if i not in dung]
    return phong, phong_trong, sum(1 for i in dung if kho[i][0] is None)


def _tron_lop(phong: list, mau_phong: list, _k) -> list:
    """Đổi chỗ học sinh giữa các phòng (giữ nguyên sĩ số và ràng buộc môn của từng phòng) để học sinh MỘT LỚP
    không dồn vào 1 phòng: cực tiểu số em cùng lớp nhiều nhất trong 1 phòng, rồi rải đều (tổng bình phương)."""
    from ortools.sat.python import cp_model

    nhom = defaultdict(list)   # (lớp, môn 1, môn còn lại) -> HS
    for _, _, ds in phong:
        for h in ds:
            khac = tuple(t for t in _k(h) if t != h["mon1"])
            nhom[(h["lop"], h["mon1"], khac)].append(h)
    m = cp_model.CpModel()
    x = {}
    for g, ds in nhom.items():
        for r, (A, S) in enumerate(mau_phong):
            if g[1] in A and all(t in S for t in g[2]):
                x[(g, r)] = m.NewIntVar(0, min(len(ds), phong[r][1]), "")
        m.Add(sum(v for (gg, _), v in x.items() if gg == g) == len(ds))
    for r, (_, _, ds) in enumerate(phong):
        m.Add(sum(v for (_, rr), v in x.items() if rr == r) == len(ds))
    lop = sorted({g[0] for g in nhom})
    dem = {}
    for c in lop:
        for r in range(len(phong)):
            vs = [v for (g, rr), v in x.items() if rr == r and g[0] == c]
            if vs:
                d = m.NewIntVar(0, len(phong[r][2]), "")
                m.Add(d == sum(vs)); dem[(c, r)] = d
    cao = m.NewIntVar(0, max(len(p[2]) for p in phong), "")
    for d in dem.values():
        m.Add(cao >= d)
    # rải đều: phạt phần vượt "mức chia đều" của mỗi lớp trong từng nhóm phòng cùng môn thi số 1
    vuot = []
    tong_lop = Counter((g[0], g[1]) for g, ds in nhom.items() for _ in ds)
    so_phong_mon1 = Counter(a for A, _ in mau_phong for a in A)
    for (c, r), d in dem.items():
        muc = max(-(-tong_lop[(c, a)] // so_phong_mon1[a]) for a in mau_phong[r][0] if (c, a) in tong_lop) \
            if any((c, a) in tong_lop for a in mau_phong[r][0]) else 0
        e = m.NewIntVar(0, len(phong[r][2]), "")
        m.Add(e >= d - muc); vuot.append(e)
    for (g, r), v in x.items():   # gợi ý: cách chia hiện tại
        m.AddHint(v, sum(1 for h in phong[r][2] if (h["lop"], h["mon1"], tuple(t for t in _k(h) if t != h["mon1"])) == g))
    giai = None
    for muc_tieu in (cao, sum(vuot)):
        m.Minimize(muc_tieu)
        sv = cp_model.CpSolver()
        sv.parameters.num_workers = 1
        sv.parameters.random_seed = 2026
        sv.parameters.max_deterministic_time = 2.0
        sv.parameters.max_time_in_seconds = 2.0
        if sv.Solve(m) not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
            break
        giai = sv
        m.ClearHints()
        for v in x.values():
            m.AddHint(v, sv.Value(v))
        m.Add(muc_tieu <= int(round(sv.ObjectiveValue())))
    if giai is None:
        return phong
    moi = [[] for _ in phong]
    for g, ds in nhom.items():
        ds = sorted(ds, key=lambda h: khoa_ten_vn(h["ten"]))
        vt = 0
        for r in range(len(phong)):
            so = giai.Value(x[(g, r)]) if (g, r) in x else 0
            moi[r] += ds[vt:vt + so]; vt += so
    return [(t, c, moi[r]) for r, (t, c, _) in enumerate(phong)]


def xep_phong(df: pd.DataFrame, suc_chua: int = 24, si_so_toi_thieu: int = 0, tien_to_sbd: str = "",
              so_bat_dau: int = 1, phong_thi: list[tuple[str, int]] | None = None, toi_uu: bool = True,
              gioi_han_giay: float = 10.0, sbd_cho: dict | None = None, uu_tien: str = UU_TIEN_MON,
              mon1_theo_cap: dict | None = None, ghep_mon1: bool = False, max_mon2: int = 2,
              khong_tach_cap: bool = False, max_mon_ca: int = 0, max_cung_lop: int = 0,
              uu_tien_phong: dict | None = None) -> dict:
    """uu_tien (khi tối ưu): "mon" = mỗi môn chỉ thi ở 1 lần (luôn là môn thi số 1 hoặc số 2) trước, rồi ít phòng;
    "phong" = ít phòng trước.
    mon1_theo_cap: {frozenset({môn a, môn b}): môn thi số 1} — phương án tự chọn (bỏ qua tối ưu tự động).
    ghep_mon1: cho phép 1 phòng có 2 môn thi số 1. max_mon2: tối đa số môn thi số 2 trong 1 phòng.
    khong_tach_cap: (tối ưu) mỗi cặp môn chỉ 1 hướng. phong_thi: [(tên phòng, sức chứa)] theo thứ tự dùng; None/rỗng -> tự tạo phòng 'Phòng 01'... sức chứa
    `suc_chua`. Thiếu chỗ thì tự thêm phòng. -> {"hoc_sinh", "phong", "thong_ke", "canh_bao", "phong_trong"}."""
    suc_chua = max(int(suc_chua), 1)
    phong_thi = _sap_uu_tien(phong_thi, uu_tien_phong)
    hs, canh_bao = [], []
    for idx, r in df.iterrows():
        mon = tach_mon(r.get(COT_MON))
        rec = {"ma": str(r.get(COT_MA) or "").strip(), "ten": str(r.get(COT_TEN) or "").strip(),
               "lop": str(r.get(COT_LOP) or "").strip(), "mon": mon, "idx": idx}
        if _o_trong(rec["lop"]) and _o_trong(rec["ten"]):
            continue
        if not mon:
            canh_bao.append(f"{rec['ten'] or rec['ma']} ({rec['lop']}): chưa có môn thi — không xếp.")
            continue
        if len(mon) > 2:
            canh_bao.append(f"{rec['ten'] or rec['ma']} ({rec['lop']}): có {len(mon)} môn ({', '.join(mon)}) "
                            "— môn thứ 3 trở đi ghi vào Môn 2.")
        hs.append(rec)

    dem = Counter(m for h in hs for m in h["mon"])
    hang = {m: i for i, (m, _) in enumerate(sorted(dem.items(), key=lambda x: (-x[1], x[0])), start=1)}
    for h in hs:
        ms = sorted(h["mon"], key=lambda m: hang[m])
        h["mon1"], h["mon2"], h["mon1_tu_nhien"] = ms[0], " + ".join(ms[1:]), ms[0]

    if mon1_theo_cap:
        for h in hs:
            chon = mon1_theo_cap.get(frozenset(h["mon"])) if len(h["mon"]) == 2 else None
            if chon in h["mon"]:
                h["mon1"] = chon
                h["mon2"] = " + ".join(m for m in sorted(h["mon"], key=lambda m: hang[m]) if m != chon)
    hang_doi = list(phong_thi or [])
    co_ds_phong, so_tu_dong = bool(hang_doi), [0]
    phong, da_toi_uu = None, False
    if hs:   # tắt tối ưu: môn đông hơn là môn thi số 1, nhưng vẫn xếp phòng theo đúng các ràng buộc
        huong = mon1_theo_cap or (None if toi_uu else
                                  {frozenset(h["mon"]): h["mon1"] for h in hs if len(h["mon"]) == 2})
        smin = [int(si_so_toi_thieu or 0)]

        def _giai(mmc, mcl):
            return _toi_uu_theo_phong(hs, hang, list(phong_thi or []), suc_chua, bool(phong_thi), gioi_han_giay,
                                      uu_tien, max(int(max_mon2), 1), 2 if ghep_mon1 else 1, huong,
                                      khong_tach_cap, mmc, mcl, smin[0], uu_tien_phong)
        kq_tu = _giai(max_mon_ca, max_cung_lop)
        if kq_tu in (None, KHONG_KHA_THI) and smin[0]:   # sĩ số tối thiểu quá chặt với các ràng buộc khác
            smin[0] = 0
            kq_tu = _giai(max_mon_ca, max_cung_lop)
            if kq_tu not in (None, KHONG_KHA_THI):
                canh_bao.append(f"Không xếp được để mọi phòng có từ {int(si_so_toi_thieu)} học sinh trở lên (cùng "
                                "các ràng buộc khác) — đã bỏ ràng buộc này. Thử bật “cho phép 1 phòng có 2 môn thi "
                                "số 1”, hoặc giảm sĩ số tối thiểu.")
        if kq_tu in (None, KHONG_KHA_THI) and max_cung_lop:   # giới hạn số em cùng lớp quá chặt
            kq_tu = _giai(max_mon_ca, 0)
            if kq_tu not in (None, KHONG_KHA_THI):
                canh_bao.append(f"Không xếp được với giới hạn tối đa {int(max_cung_lop)} em cùng lớp / phòng (cùng "
                                "các ràng buộc môn) — đã bỏ giới hạn này, app vẫn trộn lớp nhiều nhất có thể. "
                                "Hãy tăng giới hạn hoặc cho thêm phòng.")
        if kq_tu in (None, KHONG_KHA_THI) and max_mon_ca:   # giới hạn môn/ca quá chặt: giải lại không giới hạn
            kq_tu = _giai(0, 0)
            if kq_tu not in (None, KHONG_KHA_THI):
                canh_bao.append(f"Không xếp được với giới hạn mỗi ca tối đa {int(max_mon_ca)} môn — đã xếp với số "
                                "môn mỗi ca ít nhất có thể (xem dòng Ca 1 / Ca 2).")
        if kq_tu in (None, KHONG_KHA_THI):
            canh_bao.append(
                ("Không có cách xếp thoả mọi ràng buộc" if kq_tu == KHONG_KHA_THI else
                 "Không tìm được phương án trong thời gian cho phép")
                + " — dùng cách xếp thường (KHÔNG đảm bảo các ràng buộc). Hãy nới ràng buộc hoặc thêm phòng.")
            kq_tu = None
        else:
            phong, hang_doi, so_tu_dong[0] = kq_tu
            da_toi_uu = bool(toi_uu and not mon1_theo_cap)
    if phong is None:   # xếp thường (không tối ưu / bộ giải không ra kết quả)
        # nhóm theo môn 1 — BẮT BUỘC mỗi phòng 1 môn 1 (không ghép các môn 1 với nhau, kể cả nhóm nhỏ)
        theo_mon1 = defaultdict(list)
        for h in hs:
            theo_mon1[h["mon1"]].append(h)
        nhom = [(m1, theo_mon1[m1]) for m1 in sorted(theo_mon1, key=lambda m: (-len(theo_mon1[m]), hang[m]))]
        nhom_ghep = set()
        if ghep_mon1:   # gom từng đôi nhóm nhỏ (mỗi nhóm chưa đủ 1 phòng) vào 1 phòng vừa chỗ
            cho_max = max([c for _, c in (phong_thi or [])] or [suc_chua])
            lon = [g for g in nhom if len(g[1]) >= cho_max]
            nho = sorted([g for g in nhom if len(g[1]) < cho_max], key=lambda g: -len(g[1]))
            while nho:
                m1, ds = nho.pop(0)
                j = next((j for j, (_, d2) in enumerate(nho) if len(ds) + len(d2) <= cho_max), None)
                if j is not None:
                    m2, d2 = nho.pop(j)
                    m1, ds = f"{m1} + {m2}", ds + d2
                    nhom_ghep.add(m1)
                lon.append((m1, ds))
            nhom = lon

        def _sap(ds):
            return sorted(ds, key=lambda h: (h["lop"], khoa(h["ten"].split(" ")[-1] if h["ten"] else ""), khoa(h["ten"])))

        def _lay_phong():
            if hang_doi:
                return hang_doi.pop(0)
            so_tu_dong[0] += 1
            return (None, suc_chua)

        phong = []   # [(tên | None, sức chứa, [hs])]
        for m1, ds in nhom:
            lay = []
            vua = next((i for i, (_, c) in enumerate(hang_doi) if c >= len(ds)), None) if m1 in nhom_ghep else None
            if vua is not None:   # nhóm ghép: lấy 1 phòng đủ chỗ cho cả nhóm
                lay.append(hang_doi.pop(vua))
            while sum(c for _, c in lay) < len(ds):   # lấy ít phòng nhất (theo thứ tự danh sách) đủ chỗ cho nhóm
                lay.append(_lay_phong())
            cap = defaultdict(list)
            for h in ds:
                cap[(h["mon1"], h["mon2"])].append(h)
            nhom_cap = [_sap(cap[k]) for k in sorted(cap, key=lambda k: (-len(cap[k]), hang[k[0]], k[1]))]
            noi_dung = [None] * len(lay)
            for i, (_, c) in enumerate(lay):          # 1) phòng thuần 1 cặp môn: cặp đông đủ kín phòng
                lon = max(range(len(nhom_cap)), key=lambda j: len(nhom_cap[j]), default=None)
                if lon is not None and len(nhom_cap[lon]) >= c:
                    noi_dung[i], nhom_cap[lon] = nhom_cap[lon][:c], nhom_cap[lon][c:]
            con = [i for i in range(len(lay)) if noi_dung[i] is None]   # 2) phần lẻ
            for i, p in zip(con, _xep_vao_phong([g for g in nhom_cap if g], [lay[i][1] for i in con])):
                noi_dung[i] = p
            thua = []
            for i, (t, c) in enumerate(lay):
                if noi_dung[i]:
                    phong.append((t, c, noi_dung[i]))
                elif t is not None:
                    thua.append((t, c))
            hang_doi[:0] = thua   # phòng không dùng tới trả lại đầu hàng đợi (giữ thứ tự)

    if co_ds_phong and so_tu_dong[0]:
        canh_bao.insert(0, f"Tổng sức chứa các phòng đã nhập ÍT hơn số học sinh — đã tự thêm {so_tu_dong[0]} "
                           f"phòng ({suc_chua} chỗ/phòng). Bổ sung phòng vào danh sách.")
    dem_tu_dong = 0
    ds_phong = []
    for t, c, p in phong:
        if t is None:
            dem_tu_dong += 1
            t = f"Phòng thêm {dem_tu_dong:02d}" if co_ds_phong else f"Phòng {dem_tu_dong:02d}"
        ds_phong.append((t, c, p))

    so, dong_hs, dong_phong, sbd_theo_dong = int(so_bat_dau), [], [], {}
    rong = max(3, len(str(int(so_bat_dau) + len(hs))))
    for tp, suc, p in ds_phong:
        cap_p = Counter((h["mon1"], h["mon2"]) for h in p)
        m1s = {h["mon1"] for h in p}
        loai = ("Cùng môn 1 & môn 2" if len(cap_p) == 1 else "Cùng môn 1" if len(m1s) == 1 else "Ghép nhiều môn 1")
        dong_phong.append({
            "Phòng": tp, "Sức chứa": suc, "Sĩ số": len(p), "Còn trống": suc - len(p), "Môn 1": ", ".join(sorted(m1s, key=lambda m: hang[m])),
            "Môn 2": ", ".join(sorted({t for h in p for t in h["mon2"].split(" + ") if t}, key=lambda t: hang[t])),
            "Cặp môn (môn 1 – môn 2: số HS)": "; ".join(f"{a} – {b}: {n}" for (a, b), n in cap_p.most_common()),
            "Loại phòng": loai,
            "Số lớp": len({h["lop"] for h in p}),
            "Nhiều nhất 1 lớp": "{1} em ({0})".format(*Counter(h["lop"] for h in p).most_common(1)[0]) if p else "",
            "SBD": (f"{tien_to_sbd}{str(so).zfill(rong)} → {tien_to_sbd}{str(so + len(p) - 1).zfill(rong)}"
                    if not sbd_cho else "SBD chung (theo vần ABC)"),
        })
        if sbd_cho:   # SBD chung cả kỳ thi: trong phòng xếp theo SBD
            p = sorted(p, key=lambda h: sbd_cho.get(h["idx"], ""))
        else:   # trong phòng xếp theo vần ABC -> các lớp ngồi xen kẽ
            p = sorted(p, key=lambda h: (khoa_ten_vn(h["ten"]), h["lop"]))
        for stt, h in enumerate(p, start=1):
            sbd_theo_dong[h["idx"]] = sbd_cho.get(h["idx"], "") if sbd_cho else f"{tien_to_sbd}{str(so).zfill(rong)}"
            dong_hs.append({"SBD": sbd_theo_dong[h["idx"]],
                            "Phòng": tp, "STT trong phòng": stt,
                            "Họ và tên": h["ten"], "Lớp": h["lop"], "Mã HS": h["ma"],
                            "Môn 1": h["mon1"], "Môn 2": h["mon2"]})
            so += 1
    thong_ke = pd.DataFrame([
        {"Thứ hạng": hang[m], "Môn": m, "Số HS thi": n,
         "Là môn 1 của": sum(1 for h in hs if h["mon1"] == m), "Là môn 2 của": sum(1 for h in hs if m in h["mon2"])}
        for m, n in sorted(dem.items(), key=lambda x: hang[x[0]])
    ])
    so_doi = sum(1 for h in hs if h["mon1"] != h["mon1_tu_nhien"])
    mon_tach, hs_lech = [], 0
    lan = []
    for m, n in sorted(dem.items(), key=lambda x: hang[x[0]]):
        a = sum(1 for h in hs if h["mon1"] == m)
        if a and n - a:
            mon_tach.append(m); hs_lech += min(a, n - a)
        lan.append("Cả 2 lần" if a and n - a else ("Môn thi số 1" if a else "Môn thi số 2"))
    thong_ke.insert(2, "Thi ở", lan)
    mon_ca = {1: [m for m, l in zip(thong_ke["Môn"], lan) if l != "Môn thi số 2"],
              2: [m for m, l in zip(thong_ke["Môn"], lan) if l != "Môn thi số 1"]}
    return {"hoc_sinh": pd.DataFrame(dong_hs), "phong": pd.DataFrame(dong_phong), "thong_ke": thong_ke,
            "canh_bao": canh_bao, "phong_trong": list(hang_doi), "so_doi_mon1": so_doi, "sbd_theo_dong": sbd_theo_dong,
            "toi_uu": da_toi_uu, "mon_tach": mon_tach, "hs_lech": hs_lech,
            "mon_ca": mon_ca}


def _xep_1_mon(mot: pd.DataFrame, phong_trong: list, suc_chua: int, so_bat_dau: int, tien_to_sbd: str,
               sbd_cho: dict | None, so_tu_dong: int, co_ds_phong: bool, ghep_2_mon: bool,
               lap_day: bool = False) -> tuple[list, list, dict, list]:
    """Thí sinh thi 1 môn: mỗi môn lấp đầy phòng; phần lẻ của 2 môn ghép chung 1 phòng nếu vừa (VD Lý 18 + Anh 6).
    -> (dòng phòng, dòng học sinh, sbd theo dòng, phòng còn trống)."""
    theo: dict = defaultdict(list)
    for idx, r in mot.iterrows():
        m = tach_mon(r.get(COT_MON))
        if m:
            theo[m[0]].append({"idx": idx, "ma": str(r.get(COT_MA) or "").strip(), "ten": str(r.get(COT_TEN) or "").strip(),
                               "lop": str(r.get(COT_LOP) or "").strip(), "mon": m[0]})
    hang_doi = list(phong_trong)
    tu = [so_tu_dong]

    def cho():   # sức chứa phòng kế tiếp (phòng trong danh sách trước, hết thì phòng tự tạo)
        return hang_doi[0][1] if hang_doi else suc_chua

    def lay():
        if hang_doi:
            return hang_doi.pop(0)
        tu[0] += 1
        return (f"Phòng thêm {tu[0]:02d}" if co_ds_phong else f"Phòng {tu[0]:02d}", suc_chua)
    sap = lambda ds: sorted(ds, key=lambda h: (khoa_ten_vn(h["ten"]), h["lop"]))   # noqa: E731
    phong, le = [], []
    if lap_day:   # LẤP ĐẦY: xếp kín từng phòng theo thứ tự môn (môn đông trước, môn liền nhau), phòng cuối ít quá thì
        ds = [h for m in sorted(theo, key=lambda m: -len(theo[m])) for h in sap(theo[m])]   # chia đều với phòng trước
        while ds:
            t, c = lay()
            phong.append([t, c, ds[:c]])
            ds = ds[c:]
        if len(phong) >= 2 and len(phong[-1][2]) < phong[-1][1] / 2:
            gop = phong[-2][2] + phong[-1][2]
            k = -(-len(gop) // 2)
            phong[-2][2], phong[-1][2] = gop[:k], gop[k:]
        theo = {}
    for m in sorted(theo, key=lambda m: -len(theo[m])):
        ds = sap(theo[m])
        while len(ds) >= cho():
            t, c = lay()
            phong.append((t, c, ds[:c]))
            ds = ds[c:]
        if ds:
            le.append(ds)
    le.sort(key=len, reverse=True)
    while le:
        a = le.pop(0)
        c_ = cho()
        j = next((j for j, b in enumerate(le) if len(a) + len(b) <= c_), None) if ghep_2_mon else None
        t, c = lay()
        if j is not None:
            phong.append((t, c, a + le.pop(j)))
        else:
            phong.append((t, c, a))
    so, dong_p, dong_h, sbd = int(so_bat_dau), [], [], {}
    rong = max(3, len(str(int(so_bat_dau) + len(mot))))
    for t, c, p in phong:
        mons = list(dict.fromkeys(h["mon"] for h in p))
        dong_p.append({"Phòng": t, "Sức chứa": c, "Sĩ số": len(p), "Còn trống": c - len(p), "Môn 1": ", ".join(mons),
                       "Môn 2": "", "Cặp môn (môn 1 – môn 2: số HS)": "; ".join(
                           f"{m} – : {sum(1 for h in p if h['mon'] == m)}" for m in mons),
                       "Loại phòng": "Thi 1 môn" + (f" (ghép {len(mons)} môn)" if len(mons) > 1 else ""),
                       "Số lớp": len({h["lop"] for h in p}),
                       "Nhiều nhất 1 lớp": "{1} em ({0})".format(*Counter(h["lop"] for h in p).most_common(1)[0]),
                       "SBD": (f"{tien_to_sbd}{str(so).zfill(rong)} → {tien_to_sbd}{str(so + len(p) - 1).zfill(rong)}"
                               if not sbd_cho else "SBD chung (theo vần ABC)")})
        p = sorted(p, key=lambda h: (mons.index(h["mon"]), sbd_cho.get(h["idx"], "") if sbd_cho else
                                     (khoa_ten_vn(h["ten"]), h["lop"])))
        for stt, h in enumerate(p, start=1):
            sbd[h["idx"]] = sbd_cho.get(h["idx"], "") if sbd_cho else f"{tien_to_sbd}{str(so).zfill(rong)}"
            dong_h.append({"SBD": sbd[h["idx"]], "Phòng": t, "STT trong phòng": stt, "Họ và tên": h["ten"],
                           "Lớp": h["lop"], "Mã HS": h["ma"], "Môn 1": h["mon"], "Môn 2": ""})
            so += 1
    return dong_p, dong_h, sbd, hang_doi


def _dien_cho_trong(r1: dict, mot: pd.DataFrame, so_bat_dau: int, tien_to_sbd: str, sbd_cho: dict | None,
                    toi_da: int | None = None) -> pd.DataFrame:
    """Điền thí sinh thi 1 môn vào CHỖ TRỐNG của phòng thi 2 môn có môn đó (môn thi số 1 trước — thi ca 1, rồi môn
    thi số 2 — thi ca 2). Sửa r1 tại chỗ; -> các thí sinh 1 môn còn lại."""
    ph, hs = r1["phong"], r1["hoc_sinh"]
    if ph.empty:
        return mot
    con = {idx: tach_mon(r.get(COT_MON))[0] for idx, r in mot.iterrows()}
    thu_tu = sorted(con, key=lambda i: (khoa_ten_vn(str(mot.at[i, COT_TEN] or "")), str(mot.at[i, COT_LOP] or "")))
    so = int(so_bat_dau)
    rong = max(3, len(str(int(so_bat_dau) + len(mot))))
    moi = []
    con_lai = len(mot) if toi_da is None else int(toi_da)   # tối đa số em được điền sang phòng thi 2 môn
    for i_p, p in ph.iterrows():
        trong = min(int(p["Sức chứa"]) - int(p["Sĩ số"]), con_lai)
        if trong <= 0:
            continue
        m1 = [m for m in str(p["Môn 1"] or "").split(", ") if m]
        m2 = [m for m in str(p["Môn 2"] or "").split(", ") if m]
        lay = [i for i in thu_tu if i in con and con[i] in m1][:trong]
        lay += [i for i in thu_tu if i in con and con[i] in m2 and i not in lay][:trong - len(lay)]
        if not lay:
            continue
        con_lai -= len(lay)
        stt0 = int((hs["Phòng"] == p["Phòng"]).sum())
        sbd_dau = None
        for k, i in enumerate(lay, start=1):
            m = con.pop(i)
            ma = sbd_cho.get(i, "") if sbd_cho else f"{tien_to_sbd}{str(so).zfill(rong)}"
            sbd_dau = sbd_dau or ma
            r1["sbd_theo_dong"][i] = ma
            moi.append({"SBD": ma, "Phòng": p["Phòng"], "STT trong phòng": stt0 + k,
                        "Họ và tên": str(mot.at[i, COT_TEN] or "").strip(), "Lớp": str(mot.at[i, COT_LOP] or "").strip(),
                        "Mã HS": str(mot.at[i, COT_MA] or "").strip() if COT_MA in mot.columns else "",
                        "Môn 1": m if m in m1 else "", "Môn 2": "" if m in m1 else m})
            so += 1
        ph.at[i_p, "Sĩ số"] = int(p["Sĩ số"]) + len(lay)
        ph.at[i_p, "Còn trống"] = int(p["Sức chứa"]) - int(p["Sĩ số"]) - len(lay)
        ph.at[i_p, "Cặp môn (môn 1 – môn 2: số HS)"] = (str(p["Cặp môn (môn 1 – môn 2: số HS)"]) + "; " + "; ".join(
            f"{m} (thi 1 môn): {n}" for m, n in Counter(x["Môn 1"] or x["Môn 2"] for x in moi[-len(lay):]).items()))
        if not sbd_cho:
            ph.at[i_p, "SBD"] = f"{p['SBD']} + {sbd_dau} → {moi[-1]['SBD']}"
    if moi:
        r1["hoc_sinh"] = pd.concat([hs, pd.DataFrame(moi)], ignore_index=True)
    return mot.loc[[i for i in mot.index if i in con]]


def xep_phong_tach_1_mon(df: pd.DataFrame, ghep_2_mon: bool = True, lap_day: bool = False, dien_truoc: bool = False,
                         **kw) -> dict:
    """Như xep_phong nhưng thí sinh CHỈ THI 1 MÔN tự chọn ngồi phòng riêng (cùng môn chung 1 phòng; phần lẻ của 2
    môn ghép chung 1 phòng nếu vừa — VD Lý + Anh), xếp SAU nhóm thi 2 môn — phòng còn lại, số phòng / SBD nối tiếp."""
    import re as _re
    dem = df[COT_MON].map(lambda v: len(tach_mon(v))) if COT_MON in df.columns else pd.Series(0, index=df.index)
    mot, hai = df[dem == 1], df[dem != 1]
    if mot.empty or hai.empty or not (dem >= 2).any():
        return xep_phong(df, **kw)
    r1 = xep_phong(hai, **kw)
    mot_con = mot
    if lap_day:
        # LẤP ĐẦY: thí sinh 1 môn xếp kín phòng riêng (VD 100 em / 24 = 4 phòng × 24); chỉ SỐ DƯ (4 em) điền vào chỗ
        # trống của phòng thi 2 môn có cùng môn. Không đủ chỗ trống thì số còn lại thêm 1 phòng riêng.
        cap1 = int((kw.get("phong_thi") and r1["phong_trong"] and r1["phong_trong"][0][1])
                   or max(int(kw.get("suc_chua", 24) or 24), 1))
        du = None if dien_truoc else (len(mot) % cap1 if len(mot) >= cap1 else len(mot))
        if du is None or du:   # dien_truoc: điền HẾT chỗ trống phòng 2 môn trước (ít phòng nhất)
            mot_con = _dien_cho_trong(r1, mot, int(kw.get("so_bat_dau", 1) or 1) + len(r1["hoc_sinh"]),
                                      str(kw.get("tien_to_sbd") or ""), kw.get("sbd_cho"), toi_da=du)
    so_tu = sum(1 for t in r1["phong"]["Phòng"] if _re.fullmatch(r"Phòng (thêm )?\d+", str(t))) if not r1["phong"].empty else 0
    dong_p, dong_h, sbd, con = _xep_1_mon(
        mot_con, list(r1["phong_trong"]), max(int(kw.get("suc_chua", 24) or 24), 1),
        int(kw.get("so_bat_dau", 1) or 1) + len(r1["hoc_sinh"]), str(kw.get("tien_to_sbd") or ""), kw.get("sbd_cho"),
        so_tu, bool(kw.get("phong_thi")), ghep_2_mon, lap_day=lap_day)
    tk = r1["thong_ke"].copy()
    for m, n in Counter(tach_mon(v)[0] for v in mot[COT_MON]).items():
        if m in set(tk["Môn"]):
            i = tk.index[tk["Môn"] == m][0]
            tk.loc[i, "Số HS thi"] += n
            tk.loc[i, "Là môn 1 của"] += n
            if tk.loc[i, "Thi ở"] == "Môn thi số 2":
                tk.loc[i, "Thi ở"] = "Cả 2 lần"
        else:
            tk = pd.concat([tk, pd.DataFrame([{"Thứ hạng": 0, "Môn": m, "Thi ở": "Môn thi số 1", "Số HS thi": n,
                                               "Là môn 1 của": n, "Là môn 2 của": 0}])], ignore_index=True)
    tk = tk.sort_values("Số HS thi", ascending=False).reset_index(drop=True)
    tk["Thứ hạng"] = range(1, len(tk) + 1)
    mon_1 = list(dict.fromkeys(r1["mon_ca"][1] + [tach_mon(v)[0] for v in mot[COT_MON]]))
    return {"hoc_sinh": pd.concat([r1["hoc_sinh"], pd.DataFrame(dong_h)], ignore_index=True),
            "phong": pd.concat([r1["phong"], pd.DataFrame(dong_p)], ignore_index=True), "thong_ke": tk,
            "canh_bao": r1["canh_bao"], "phong_trong": con, "so_doi_mon1": r1["so_doi_mon1"],
            "sbd_theo_dong": {**r1["sbd_theo_dong"], **sbd}, "toi_uu": r1["toi_uu"], "mon_tach": r1["mon_tach"],
            "hs_lech": r1["hs_lech"], "mon_ca": {1: mon_1, 2: r1["mon_ca"][2]}, "so_phong_1_mon": len(dong_p)}


def goi_y_sau_1_mon(df: pd.DataFrame, kq: dict, suc_chua: int = 24) -> dict:
    """Gợi ý: sau khi xếp thí sinh CHỈ THI 1 MÔN vào phòng riêng thì còn bao nhiêu em, thi tổ hợp / môn nào.
    -> {mot: {môn: số em}, rieng: {môn: số em ngồi phòng riêng}, so_phong_rieng, du: {môn: số em sang phòng 2 môn},
        con: tổng em xếp phòng 2 môn, hai: số em thi 2 môn, to_hop: DataFrame, theo_mon: DataFrame,
        phong_2: số phòng 2 môn, cho_trong, toi_thieu}."""
    cap = max(int(suc_chua or 24), 1)
    dem = df[COT_MON].map(lambda v: len(tach_mon(v))) if COT_MON in df.columns else pd.Series(0, index=df.index)
    mot = Counter(tach_mon(v)[0] for v in df.loc[dem == 1, COT_MON])
    hai = int((dem >= 2).sum())
    phong, hs = kq.get("phong", pd.DataFrame()), kq.get("hoc_sinh", pd.DataFrame())
    if phong.empty or hs.empty:
        return {}
    la_rieng = phong["Loại phòng"].astype(str).str.startswith("Thi 1")
    p_rieng = set(phong.loc[la_rieng, "Phòng"])
    _c = lambda c: hs[c].fillna("").astype(str).str.strip()   # noqa: E731
    m1, m2 = _c("Môn 1"), _c("Môn 2")
    la_don = (m1 == "") | (m2 == "")
    mon_don = m1.where(m1 != "", m2)
    o_rieng = hs["Phòng"].isin(p_rieng)
    rieng = Counter(mon_don[la_don & o_rieng])
    du = Counter(mon_don[la_don & ~o_rieng])
    giu = ~o_rieng
    th: Counter = Counter()
    mon: dict = defaultdict(lambda: [0, 0, 0])
    for a, b in zip(m1[giu], m2[giu]):
        if a and b:
            th[" + ".join(sorted([a, b]))] += 1
            mon[a][0] += 1
            mon[b][1] += 1
        elif a or b:
            th[f"{a or b} (chỉ thi 1 môn)"] += 1
            mon[a or b][0 if a else 1] += 1
            mon[a or b][2] += 1
    to_hop = pd.DataFrame([{"Tổ hợp môn": k, "Số em": v} for k, v in th.most_common()])
    theo_mon = pd.DataFrame([{"Môn": m, "Tổng số em": v[0] + v[1], "Thi ca 1": v[0], "Thi ca 2": v[1],
                              "Trong đó thi 1 môn": v[2]} for m, v in mon.items()])
    if not theo_mon.empty:
        theo_mon = theo_mon.sort_values("Tổng số em", ascending=False).reset_index(drop=True)
    con = int(giu.sum())
    ph2 = phong[~la_rieng]
    return {"mot": dict(mot.most_common()), "rieng": dict(rieng), "so_phong_rieng": int(la_rieng.sum()),
            "du": dict(du.most_common()), "con": con, "hai": hai, "to_hop": to_hop, "theo_mon": theo_mon,
            "phong_2": len(ph2), "cho_trong": int(ph2["Còn trống"].sum()) if len(ph2) else 0,
            "toi_thieu": -(-con // cap) if con else 0}


# ---------------------------------------------------------------------
# TOÁN – NGỮ VĂN: xếp phòng theo vần ABC (tên, rồi họ đệm) — đúng thứ tự chữ cái tiếng Việt
# ---------------------------------------------------------------------
_CHU_VN = "a ă â b c d đ e ê f g h i j k l m n o ô ơ p q r s t u ư v w x y z".split()
_HANG_CHU = {c: i for i, c in enumerate(_CHU_VN)}
_DAU_THANH = {"\u0300": 1, "\u0309": 2, "\u0303": 3, "\u0301": 4, "\u0323": 5}   # huyền hỏi ngã sắc nặng
_DAU_CHU = {"\u0306": "ă", "\u0302": "^", "\u031b": "+"}   # trăng (ă), mũ (â ê ô), móc (ơ ư)


def _khoa_chu_vn(chu: str) -> tuple:
    """Khoá so sánh 1 từ theo thứ tự chữ cái tiếng Việt: (thứ tự chữ..., dấu thanh...)."""
    chu_cai, thanh = [], []
    for c in unicodedata.normalize("NFD", chu.lower()):
        if c in _DAU_THANH:
            if thanh:
                thanh[-1] = _DAU_THANH[c]
            continue
        if c in _DAU_CHU and chu_cai:
            goc = _CHU_VN[chu_cai[-1]] if chu_cai[-1] < len(_CHU_VN) else ""
            moi = {"aă": "ă", "a^": "â", "e^": "ê", "o^": "ô", "o+": "ơ", "u+": "ư"}.get(goc + _DAU_CHU[c])
            if moi:
                chu_cai[-1] = _HANG_CHU[moi]
            continue
        if unicodedata.combining(c):
            continue
        chu_cai.append(_HANG_CHU.get(c, 100 + ord(c)))
        thanh.append(0)
    return tuple(chu_cai), tuple(thanh)


def khoa_ten_vn(ho_ten: str) -> tuple:
    """Sắp theo TÊN (từ cuối), rồi họ đệm — mỗi phần theo thứ tự chữ cái tiếng Việt."""
    tu = str(ho_ten or "").split()
    if not tu:
        return ((), ()), ((), ())
    ten, ho_dem = tu[-1], " ".join(tu[:-1])
    a, b = _khoa_chu_vn(ten), _khoa_chu_vn(ho_dem.replace(" ", "\u0000"))
    return (a[0], a[1], b[0], b[1])   # tên (chữ cái, rồi dấu) trước, sau đó họ đệm


def sap_abc(df: pd.DataFrame) -> list:
    """Chỉ số các dòng học sinh (có tên hoặc lớp) theo vần ABC; trùng họ tên thì theo lớp, mã."""
    dong = [(i, r) for i, r in df.iterrows() if not (_o_trong(r.get(COT_TEN)) and _o_trong(r.get(COT_LOP)))]
    dong.sort(key=lambda x: (khoa_ten_vn(x[1].get(COT_TEN)), str(x[1].get(COT_LOP) or ""), str(x[1].get(COT_MA) or "")))
    return [i for i, _ in dong]


def sbd_theo_abc(df: pd.DataFrame, tien_to_sbd: str = "", so_bat_dau: int = 1) -> dict:
    """{chỉ số dòng: SBD} đánh theo vần ABC — dùng chung cho cả kỳ thi."""
    thu_tu = sap_abc(df)
    rong = max(3, len(str(int(so_bat_dau) + len(thu_tu))))
    return {i: f"{tien_to_sbd}{str(int(so_bat_dau) + k).zfill(rong)}" for k, i in enumerate(thu_tu)}


def xep_phong_abc(df: pd.DataFrame, suc_chua: int = 24, tien_to_sbd: str = "", so_bat_dau: int = 1,
                  phong_thi: list[tuple[str, int]] | None = None, chia_deu: bool = False,
                  sbd_cho: dict | None = None, uu_tien_phong: dict | None = None) -> dict:
    """Toán – Ngữ văn: toàn bộ học sinh theo vần ABC, lần lượt kín từng phòng (theo thứ tự danh sách phòng).
    chia_deu=True: chia sĩ số đều nhau — có danh sách phòng thì dùng hết các phòng đã nhập (phòng thưa nhất),
    không có thì dùng ít phòng nhất. sbd_cho: dùng SBD của phòng môn tự chọn (xếp theo thứ tự SBD)."""
    suc_chua = max(int(suc_chua), 1)
    phong_thi = _sap_uu_tien(phong_thi, uu_tien_phong)
    uu = uu_tien_phong or {}
    thu_tu = sap_abc(df)
    sbd = sbd_theo_abc(df, tien_to_sbd, so_bat_dau)
    if sbd_cho:   # dùng SBD của phòng môn tự chọn, xếp theo thứ tự SBD
        sbd = {i: sbd_cho.get(i, sbd[i]) for i in thu_tu}
        thu_tu = sorted(thu_tu, key=lambda i: (i not in sbd_cho, str(sbd[i])))
    n, canh_bao = len(thu_tu), []
    ds = list(phong_thi or [])
    phong, tong = [], 0
    if chia_deu and ds and sum(c for _, c in ds) >= n:   # chia đều: dùng TẤT CẢ phòng đã nhập -> phòng thưa nhất
        phong, ds, tong = list(ds), [], sum(c for _, c in ds)
    while tong < n:   # ít phòng nhất theo thứ tự danh sách; thiếu thì tự thêm
        if ds:
            phong.append(ds.pop(0))
        else:
            phong.append((None, suc_chua))
        tong += phong[-1][1]
    so_them = sum(1 for t, _ in phong if t is None)
    if phong_thi and so_them:
        canh_bao.append(f"Tổng sức chứa các phòng đã nhập ÍT hơn số học sinh — đã tự thêm {so_them} phòng "
                        f"({suc_chua} chỗ/phòng). Bổ sung phòng vào danh sách.")
    if chia_deu and phong:   # chia đều trong cùng mức ưu tiên; phòng ưu tiên cao xếp kín trước
        si_so = chia_si_so([(c, 2 if t is None else uu.get(t, 1)) for t, c in phong], n)
    else:
        si_so, con = [], n
        for _, c in phong:
            si_so.append(min(c, con)); con -= si_so[-1]
    dong_hs, dong_phong, vt, dem = [], [], 0, 0
    for (t, c), k in zip(phong, si_so):
        if t is None:
            dem += 1
            t = f"Phòng thêm {dem:02d}" if phong_thi else f"Phòng {dem:02d}"
        nhom = thu_tu[vt:vt + k]; vt += k
        if not nhom:
            if t in {x for x, _ in (phong_thi or [])}:
                ds.append((t, c))   # phòng không dùng tới (VD ưu tiên thấp)
            continue
        ten_dau, ten_cuoi = (str(df.at[nhom[0], COT_TEN] or ""), str(df.at[nhom[-1], COT_TEN] or ""))
        dong_phong.append({"Phòng": t, "Sức chứa": c, "Sĩ số": len(nhom), "Còn trống": c - len(nhom),
                           "SBD": f"{sbd[nhom[0]]} → {sbd[nhom[-1]]}",
                           "Từ tên → đến tên": f"{ten_dau.split()[-1] if ten_dau.split() else ''} → "
                                               f"{ten_cuoi.split()[-1] if ten_cuoi.split() else ''}"})
        for stt, i in enumerate(nhom, start=1):
            r = df.loc[i]
            dong_hs.append({"SBD": sbd[i], "Phòng": t, "STT trong phòng": stt,
                            "Họ và tên": str(r.get(COT_TEN) or ""), "Lớp": str(r.get(COT_LOP) or ""),
                            "Mã HS": str(r.get(COT_MA) or ""), "Môn tự chọn": str(r.get(COT_MON) or "")})
    return {"hoc_sinh": pd.DataFrame(dong_hs), "phong": pd.DataFrame(dong_phong), "canh_bao": canh_bao,
            "phong_trong": ds, "theo_sbd_tu_chon": bool(sbd_cho)}


def xuat_excel(kq: dict) -> bytes:
    """Danh sách theo phòng (in được), tổng hợp phòng, thống kê môn."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        kq["hoc_sinh"].to_excel(w, sheet_name="Danh_sach_theo_phong", index=False)
        kq["phong"].to_excel(w, sheet_name="Tong_hop_phong", index=False)
        if "thong_ke" in kq:
            kq["thong_ke"].to_excel(w, sheet_name="Thong_ke_mon", index=False)
        hs = kq["hoc_sinh"]
        if not hs.empty:
            hs.sort_values(["Lớp", "Họ và tên"]).to_excel(w, sheet_name="Danh_sach_theo_lop", index=False)
        for ws in w.book.worksheets:
            for cot in ws.columns:
                ws.column_dimensions[cot[0].column_letter].width = min(
                    max(len(str(c.value or "")) for c in cot) + 2, 60)
            ws.freeze_panes = "A2"
    return buf.getvalue()



def cap_mon(df: pd.DataFrame, mon1_theo_cap: dict | None = None) -> pd.DataFrame:
    """Bảng cặp môn tự chọn: Cặp môn | Số HS | Môn thi số 1 (mặc định: môn đông hơn, hoặc theo phương án đã chọn)."""
    dem_cap, dem_mon = Counter(), Counter()
    for _, r in df.iterrows():
        ms = tach_mon(r.get(COT_MON))
        dem_mon.update(ms)
        if len(ms) == 2:
            dem_cap[frozenset(ms)] += 1
    dong = []
    for k, n in dem_cap.items():
        a, b = sorted(k, key=lambda m: (-dem_mon[m], m))
        chon = (mon1_theo_cap or {}).get(k)
        dong.append({"Cặp môn": f"{a} – {b}", "Số HS": n, "Môn thi số 1": chon if chon in k else a})
    return pd.DataFrame(dong, columns=["Cặp môn", "Số HS", "Môn thi số 1"]).sort_values(
        "Số HS", ascending=False, kind="stable").reset_index(drop=True)


def phuong_an_tu_bang(bang: pd.DataFrame | None) -> dict:
    """Bảng cặp môn (đã sửa) -> {frozenset(cặp): môn thi số 1}."""
    ra = {}
    if bang is None or bang.empty:
        return ra
    for _, r in bang.iterrows():
        cap = [chuan_mon(x) for x in str(r.get("Cặp môn") or "").split(" – ")]
        chon = chuan_mon(str(r.get("Môn thi số 1") or ""))
        if len(cap) == 2 and chon in cap:
            ra[frozenset(cap)] = chon
    return ra


def phuong_an_sang_chuoi(pa: dict) -> str:
    return "; ".join(f"{'|'.join(sorted(k))}>{v}" for k, v in sorted(pa.items(), key=lambda x: sorted(x[0])))


def phuong_an_tu_chuoi(chuoi: str) -> dict:
    ra = {}
    for muc in str(chuoi or "").split(";"):
        if ">" in muc:
            cap, chon = muc.strip().split(">", 1)
            cap = cap.split("|")
            if len(cap) == 2 and chon in cap:
                ra[frozenset(cap)] = chon
    return ra


# ---------------------------------------------------------------------
# XUẤT DANH SÁCH PHÒNG THI THEO MẪU IN (mỗi phòng 1 trang)
# ---------------------------------------------------------------------
_TEN_NGAN = {"Vật lí": "LÝ", "Hóa học": "HÓA", "Sinh học": "SINH", "Tiếng Anh": "ANH", "Địa lí": "ĐỊA",
             "Lịch sử": "SỬ", "GDKT&PL": "GDKT&PL", "Tin học": "TIN", "Toán": "TOÁN", "Ngữ văn": "VĂN"}


def trang_tu_chon(kq: dict) -> list[dict]:
    """Kết quả xep_phong -> các trang in: mỗi phòng các cột môn (môn thi số 1 trước, rồi môn thi số 2)."""
    hs = kq["hoc_sinh"]
    trang = []
    for _, p in kq["phong"].iterrows():
        mon = [m for m in str(p.get("Môn 1") or "").split(", ") if m]
        mon += [m for m in str(p.get("Môn 2") or "").split(", ") if m and m not in mon]
        dong = []
        for _, h in hs[hs["Phòng"] == p["Phòng"]].iterrows():
            thi = {h["Môn 1"]} | {m for m in str(h["Môn 2"] or "").split(" + ") if m}
            dong.append((h["SBD"], h["Họ và tên"], h["Lớp"], thi, (h["Môn 1"], str(h["Môn 2"] or ""))))
        mon1 = {m for m in str(p.get("Môn 1") or "").split(", ") if m}
        mon2 = {m for m in str(p.get("Môn 2") or "").split(", ") if m}
        ca = {m: ("ca 1, 2" if m in mon1 and m in mon2 else "ca 1" if m in mon1 else "ca 2") for m in mon}
        trang.append({"phong": p["Phòng"], "mon": mon, "hs": dong, "ca": ca})
    return trang


def trang_toan_van(kq: dict) -> list[dict]:
    hs = kq["hoc_sinh"]
    return [{"phong": p, "mon": ["Toán", "Ngữ văn"],
             "hs": [(h["SBD"], h["Họ và tên"], h["Lớp"], {"Toán", "Ngữ văn"}) for _, h in hs[hs["Phòng"] == p].iterrows()]}
            for p in kq["phong"]["Phòng"]]


QUOC_HIEU, TIEU_NGU = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc"


# Thông số lấy NGUYÊN từ mẫu của trường (M_UA.xlsx): font mặc định Times New Roman 12, độ rộng cột, dòng 20,1,
# dòng tiêu ngữ 51, lề, tỉ lệ in 90 %, mỗi phòng 1 trang 39 dòng, 2 đường kẻ ngắn dưới tên trường / tiêu ngữ.
_RONG_COT_MAU = [4.796875, 11, 21.69921875, 9.3984375, 8.3984375]          # A..E
_RONG_MON_MAU = [(8.69921875, 14.796875), (11.19921875, 14.09765625)]      # (M.đề, Ký tên) môn 1, môn 2, …
_DUONG_KE_MAU = [   # (cột từ, lệch từ, cột đến, lệch đến, lệch dòng) — EMU, đúng như file mẫu
    (2, 504825, 2, 1533525, 514350),    # dưới "TRƯỜNG TH, THCS VÀ THPT TÂN PHÚ"
    (6, 314325, 8, 66675, 504825),      # dưới "Độc lập - Tự do - Hạnh phúc"
]
_DONG_MOI_TRANG = 39


def _ti_le_in(ws, so_cot: int, khoi: list[tuple[int, int]], ngang: bool, le: tuple) -> int:
    """Tỉ lệ in CỐ ĐỊNH (%) để mỗi khối dòng (1 phòng) vừa 1 trang và đủ chiều ngang. Không dùng 'Fit to'
    vì khi bật Fit to, Excel BỎ QUA dấu ngắt trang -> các phòng dồn nối nhau qua trang."""
    from openpyxl.utils import get_column_letter as cot
    rong = 0.0
    for j in range(1, so_cot + 1):
        k = cot(j)
        w = ws.column_dimensions[k].width if k in ws.column_dimensions and ws.column_dimensions[k].width else 8.43
        rong += (w * 7.5 + 5) * 0.75          # font mặc định Times New Roman 12 (mẫu trường in 90 % vừa trang)
    mac_dinh = ws.sheet_format.defaultRowHeight or 15
    cao = max([sum((ws.row_dimensions[x].height if x in ws.row_dimensions and ws.row_dimensions[x].height
                    else mac_dinh) for x in range(a, b + 1)) for a, b in khoi] or [1])
    trang_w, trang_h = (842, 595) if ngang else (595, 842)   # A4, điểm
    trang_w -= (le[0] + le[1]) * 72
    trang_h -= (le[2] + le[3]) * 72
    return max(10, min(100, int(min(trang_w / rong, trang_h / cao) * 100 * 0.95)))


def _rong_cot(ws, j: int) -> float:
    from openpyxl.utils import get_column_letter as cot
    k = cot(j)
    return ws.column_dimensions[k].width if k in ws.column_dimensions and ws.column_dimensions[k].width else 8.43


def _ke_duoi_khoi(ws, c1: int, c2: int, dai: int = 1900000) -> tuple:
    """Đường kẻ ngắn dưới "Độc lập - Tự do - Hạnh phúc" CANH GIỮA khối cột c1..c2 (1-based), dài như mẫu.
    Trả về (cột 0-based, lệch EMU, cột 0-based, lệch EMU)."""
    emu = lambda w: int(w * 8 + 5) * 9525          # noqa: E731  — độ rộng cột (ký tự, TNR 12) -> EMU
    rong = [emu(_rong_cot(ws, j)) for j in range(c1, c2 + 1)]
    giua = sum(rong) / 2

    def vi_tri(x):
        for i, w in enumerate(rong):
            if x <= w or i == len(rong) - 1:
                return c1 - 1 + i, int(max(0, min(x, w)))
            x -= w
    a, b = vi_tri(giua - dai / 2), vi_tri(giua + dai / 2)
    return a[0], a[1], b[0], b[1]


def _in_a3(ws, so_cot: int, khoi: tuple[int, int], dong_hs: tuple[int, int], ngang: bool, le: tuple, b0: int,
           a3: bool = True):
    """Sheet 1 phòng, khổ A3 (a3=False: A4), PHỦ KÍN trang: dựng bảng đúng tỉ lệ trang giấy (giãn cột Họ tên + Ký tên cho đủ
    rộng, chỉnh chiều cao dòng học sinh cho đủ cao) rồi bật Fit to 1×1 trang — Excel / LibreOffice tự co vừa khít
    (phòng quá đông thì co nhỏ lại, vẫn đúng 1 trang)."""
    from openpyxl.utils import get_column_letter as cot
    from openpyxl.worksheet.properties import PageSetupProperties
    pt = lambda w: (w * 8 + 5) * 0.75              # noqa: E731  — TNR 12: ~8 px/ký tự
    mac_dinh = ws.sheet_format.defaultRowHeight or 15
    cao_o = lambda x: (ws.row_dimensions[x].height if x in ws.row_dimensions and ws.row_dimensions[x].height  # noqa: E731
                       else mac_dinh)
    dai, ngan = (1191, 842) if a3 else (842, 595)              # A3 / A4, điểm
    trang_w, trang_h = (dai, ngan) if ngang else (ngan, dai)
    trang_w -= (le[0] + le[1]) * 72 + 6
    trang_h -= (le[2] + le[3]) * 72 + 10
    h1, h2 = dong_hs
    n = max(h2 - h1 + 1, 1)
    co_dinh = sum(cao_o(x) for x in range(khoi[0], khoi[1] + 1) if not (h1 <= x <= h2))
    rong = sum(pt(_rong_cot(ws, j)) for j in range(1, so_cot + 1))
    k = max(1.0, rong / trang_w, (co_dinh + 16 * n) / trang_h)   # kích thước dựng = trang × k (k > 1: co lại khi in)
    du = trang_w * 0.98 * k - rong
    if du > 0:                                     # giãn cột Họ tên + các cột Ký tên cho bảng rộng đúng trang
        gian = [3] + [j for j in range(b0 + 1, so_cot + 1, 2)]
        tong = sum(_rong_cot(ws, j) for j in gian)
        for j in gian:
            w = _rong_cot(ws, j)
            ws.column_dimensions[cot(j)].width = round(w + du * w / tong / 0.75 / 8, 2)
    h = max(16.0, min(80.0, (trang_h * k - co_dinh) / n))
    for x in range(h1, h2 + 1):
        ws.row_dimensions[x].height = round(h - 0.05, 1)
    ws.page_setup.orientation = "landscape" if ngang else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3 if a3 else ws.PAPERSIZE_A4
    ws.page_margins.left, ws.page_margins.right, ws.page_margins.top, ws.page_margins.bottom = le
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    ws.page_setup.scale = max(10, min(100, int(100 / k)))
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A{khoi[0]}:{cot(so_cot)}{khoi[1]}"


def _ve_duong_ke_nhieu(du_lieu: bytes, ve: dict) -> bytes:
    """Như _ve_duong_ke nhưng cho NHIỀU sheet: ve = {số thứ tự sheet: [(dòng đầu, kẻ trái, kẻ phải)]}."""
    import zipfile
    dau = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.'
           'org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">')
    ve_xml = {}
    for so_sheet, ds in ve.items():
        neo, so = [], 2
        for r0, ke_trai, ke_phai in ds:
            for (c1, o1, c2, o2), (_, _, _, _, dy) in zip((ke_trai, ke_phai), _DUONG_KE_MAU):
                neo.append(
                    f'<xdr:twoCellAnchor><xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>{o1}</xdr:colOff>'
                    f'<xdr:row>{r0 - 1}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c2}</xdr:col>'
                    f'<xdr:colOff>{o2}</xdr:colOff><xdr:row>{r0 - 1}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:to>'
                    f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{so}" name="Straight Connector {so - 1}"/>'
                    '<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
                    '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>'
                    '</xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>')
                so += 1
        ve_xml[so_sheet] = dau + "".join(neo) + "</xdr:wsDr>"
    quan_he = ('<Relationship Id="rIdKe1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
               'drawing" Target="../drawings/drawing{}.xml"/>')
    vao, ra = zipfile.ZipFile(io.BytesIO(du_lieu)), io.BytesIO()
    with zipfile.ZipFile(ra, "w", zipfile.ZIP_DEFLATED) as z:
        ten = vao.namelist()
        for nm in ten:
            d = vao.read(nm)
            m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", nm)
            m2 = re.fullmatch(r"xl/worksheets/_rels/sheet(\d+)\.xml\.rels", nm)
            if nm == "[Content_Types].xml":
                d = d.decode().replace("</Types>", "".join(
                    f'<Override PartName="/xl/drawings/drawing{i}.xml" ContentType="application/vnd.openxmlformats-'
                    'officedocument.drawing+xml"/>' for i in ve_xml) + "</Types>").encode()
            elif m and int(m.group(1)) in ve_xml:
                x = d.decode()
                vt = min([x.find(t) for t in ("<legacyDrawing", "<tableParts", "<extLst") if x.find(t) >= 0]
                         or [x.rfind("</worksheet>")])
                d = (x[:vt] + '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                     'r:id="rIdKe1"/>' + x[vt:]).encode()
            elif m2 and int(m2.group(1)) in ve_xml:
                d = d.decode().replace("</Relationships>", quan_he.format(m2.group(1)) + "</Relationships>").encode()
            z.writestr(nm, d)
        for i, x in ve_xml.items():
            if f"xl/worksheets/_rels/sheet{i}.xml.rels" not in ten:
                z.writestr(f"xl/worksheets/_rels/sheet{i}.xml.rels",
                           '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://'
                           'schemas.openxmlformats.org/package/2006/relationships">' + quan_he.format(i)
                           + "</Relationships>")
            z.writestr(f"xl/drawings/drawing{i}.xml", x)
    return ra.getvalue()


def _ve_duong_ke(du_lieu: bytes, dong_dau: list[int], lech_phai: int = 0, ke_phai: list | None = None,
                 ke_trai: tuple | None = None) -> bytes:
    """Chèn các đường kẻ (connector) của mẫu vào đầu mỗi trang (openpyxl không tự vẽ được hình).
    ke_phai: (nếu có) vị trí (cột, lệch, cột, lệch) của đường kẻ dưới tiêu ngữ bên phải cho TỪNG trang."""
    import zipfile

    neo, so = [], 2
    for i, r0 in enumerate(dong_dau):
        for j, (c1, o1, c2, o2, dy) in enumerate(_DUONG_KE_MAU):
            if j == 0 and ke_trai:
                c1, o1, c2, o2 = ke_trai
            elif j == 1 and ke_phai:
                c1, o1, c2, o2 = ke_phai[i]
            elif j == 1:   # đường kẻ dưới tiêu ngữ bên phải dời theo khối bên phải
                c1, c2 = c1 + lech_phai, c2 + lech_phai
            neo.append(
                f'<xdr:twoCellAnchor><xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>{o1}</xdr:colOff>'
                f'<xdr:row>{r0 - 1}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c2}</xdr:col>'
                f'<xdr:colOff>{o2}</xdr:colOff><xdr:row>{r0 - 1}</xdr:row><xdr:rowOff>{dy}</xdr:rowOff></xdr:to>'
                f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{so}" name="Straight Connector {so - 1}"/>'
                '<xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
                '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>'
                '</xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>')
            so += 1
    ve = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/'
          'drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
          + "".join(neo) + "</xdr:wsDr>")
    vao, ra = zipfile.ZipFile(io.BytesIO(du_lieu)), io.BytesIO()
    with zipfile.ZipFile(ra, "w", zipfile.ZIP_DEFLATED) as z:
        ten = vao.namelist()
        for n in ten:
            d = vao.read(n)
            if n == "[Content_Types].xml":
                d = d.decode().replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType='
                                       '"application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>').encode()
            elif n == "xl/worksheets/sheet1.xml":
                the = ('<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                       'r:id="rIdKe1"/>')
                x = d.decode()
                vt = min([x.find(t) for t in ("<legacyDrawing", "<tableParts", "<extLst") if x.find(t) >= 0]
                         or [x.rfind("</worksheet>")])
                d = (x[:vt] + the + x[vt:]).encode()
            elif n == "xl/worksheets/_rels/sheet1.xml.rels":
                d = d.decode().replace("</Relationships>", '<Relationship Id="rIdKe1" Type="http://schemas.'
                                       'openxmlformats.org/officeDocument/2006/relationships/drawing" '
                                       'Target="../drawings/drawing1.xml"/></Relationships>').encode()
            z.writestr(n, d)
        if "xl/worksheets/_rels/sheet1.xml.rels" not in ten:
            z.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.'
                       'openxmlformats.org/package/2006/relationships"><Relationship Id="rIdKe1" Type="http://schemas.'
                       'openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
                       '</Relationships>')
        z.writestr("xl/drawings/drawing1.xml", ve)
    return ra.getvalue()


def _ngay_ky(ngay) -> str:
    """'15/12/2026' (hoặc chuỗi có chứa ngày) -> 'Ngày 15 tháng 12 năm 2026'; không có -> chừa chấm để ghi tay."""
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(ngay or ""))
    return f"Ngày {int(m[1]):02d} tháng {int(m[2]):02d} năm {m[3]}" if m else "Ngày……Tháng……Năm……"


def xuat_mau_phong(trang: list[dict], ten_truong: str = "", ten_ky_thi: str = "", don_vi: str = "",
                   ghi_mon_tieu_de: bool = False, ngang: bool = False, a3: bool = False,
                   vua_trang: bool = True, tn_mau: bool = False) -> bytes:
    """Mẫu in danh sách phòng thi GIỐNG mẫu của trường: mỗi phòng 1 trang — tiêu ngữ (trái: đơn vị chủ quản +
    tên trường, phải: Quốc hiệu + "Độc lập - Tự do - Hạnh phúc", có đường kẻ ngắn bên dưới), tên kỳ thi
    (+ môn nếu ghi_mon_tieu_de), PHÒNG …; bảng STT | SBD | Họ và tên | tên | Lớp | mỗi môn 2 cột (M.đề, Ký tên),
    em không thi môn nào thì ô môn đó gạch chéo; cuối trang: số học sinh, dòng vắng, tổng bài/tờ, chữ ký giám thị.
    vua_trang (mặc định): mỗi phòng 1 sheet, PHỦ KÍN 1 trang (A4, hoặc A3 khi a3=True), Quốc hiệu sát lề phải, dòng cao hơn, cột giãn để mỗi phòng vừa khít 1 trang cả ngang lẫn dọc."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as cot
    from openpyxl.utils.indexed_list import IndexedList
    from openpyxl.worksheet.pagebreak import Break

    wb = Workbook()
    wb._fonts = IndexedList([Font(name="Times New Roman", size=12)])   # font mặc định như mẫu -> cột rộng như mẫu
    ws = wb.active
    ws.title = "Danh_sach_phong"
    # khổ ngang: dòng thấp hơn để mỗi phòng vẫn vừa 1 trang A4 ngang
    tach = a3 or vua_trang           # mỗi phòng 1 sheet, phủ kín 1 trang
    cao_dong = (24.0 if a3 else 20.1) if tach else (15.5 if ngang else 20.1)
    ws.sheet_format.defaultRowHeight, ws.sheet_format.customHeight = cao_dong, True
    mong, manh = Side(style="thin"), Side(style="hair")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    gach = PatternFill(fill_type="lightUp", fgColor="FF808080", bgColor="FFFFFFFF")
    tnr = lambda sz=12, b=False, i=False: Font(name="Times New Roman", size=sz, bold=b, italic=i)   # noqa: E731
    giua = Alignment(horizontal="center", vertical="center", wrap_text=True)
    trai = Alignment(horizontal="left", vertical="center")
    so_mon_max = max([len(t["mon"]) for t in trang] or [2])
    # môn tự chọn: thêm 2 cột "Môn 1 (ca 1)", "Môn 2 (ca 2)" sau cột Lớp -> cột môn bắt đầu từ cột H
    co_ca = any(len(h) > 4 for t in trang for h in t["hs"])
    b0 = 8 if co_ca else 6

    def _dat_cot(ws):
        for j, w in enumerate(_RONG_COT_MAU, start=1):
            ws.column_dimensions[cot(j)].width = w
        if co_ca:
            ws.column_dimensions["F"].width = ws.column_dimensions["G"].width = 11.5
        for k in range(max(so_mon_max, 2)):
            w1, w2 = _RONG_MON_MAU[min(k, 1)]
            ws.column_dimensions[cot(b0 + 2 * k)].width, ws.column_dimensions[cot(b0 + 1 + 2 * k)].width = w1, w2
    _dat_cot(ws)
    le = (0.2362204724409449, 0.17) + ((0.35, 0.25) if ngang else (0.5118110236220472, 0.2362204724409449))
    ve_a3, ten_sheet = {}, set()

    def _o(rr, c, v=None, font=None, can=None, bien=None):
        x = ws.cell(rr, c) if v is None else ws.cell(rr, c, v)
        if font is not None:
            x.font = font
        if can is not None:
            x.alignment = can
        if bien is not None:
            x.border = bien
        return x

    r, dong_dau, khoi, so_cot_max, khoi_qh = 1, [], [], 9, []
    for i_t, t in enumerate(trang):
        if tach:   # MỖI phòng 1 sheet riêng -> "vừa 1 trang" (Fit to page) áp riêng cho từng phòng
            if i_t:
                ws = wb.create_sheet()
                ws.sheet_format.defaultRowHeight, ws.sheet_format.customHeight = cao_dong, True
                _dat_cot(ws)
            ten = re.sub(r"[\\/*?:\[\]]", "-", str(t["phong"]))[:28] or "Phong"
            while ten in ten_sheet:
                ten += "_"
            ten_sheet.add(ten)
            ws.title = ten
            r, khoi_qh[:] = 1, []
        so_mon = max(len(t["mon"]), 1)
        cuoi = b0 - 1 + 2 * so_mon       # cột cuối của bảng
        rong = max(cuoi, b0 + 3)         # tiêu đề trải tối thiểu tới hết khối tiêu ngữ bên phải
        dong_dau.append(r)
        # --- tiêu ngữ (dòng cao 51) ---
        ws.row_dimensions[r].height = 51
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        _o(r, 1, f"{don_vi}\n{ten_truong}", tnr(12, True), giua)
        qh = rong - 3 if tach else b0      # A3: khối Quốc hiệu sát lề phải của trang
        ws.merge_cells(start_row=r, start_column=qh, end_row=r, end_column=qh + 3)
        _o(r, qh, f"{QUOC_HIEU}\n{TIEU_NGU}", tnr(12, True), giua)
        khoi_qh.append((qh, qh + 3))
        tieu_de = ten_ky_thi + (" - MÔN " + " - ".join(_TEN_NGAN.get(m, m.upper()) for m in t["mon"])
                                if ghi_mon_tieu_de else "")
        phong_ten = str(t["phong"]).upper()
        ten_p = phong_ten if phong_ten.startswith("PHÒNG") else f"PHÒNG {phong_ten}"
        if tn_mau:   # mẫu thi thử TN: DANH SÁCH THÍ SINH + kỳ thi trên 1 dòng, phòng thi
            tieu_de = f"DANH SÁCH THÍ SINH DỰ THI — {tieu_de}"
            ten_p = ten_p.replace("PHÒNG", "PHÒNG THI", 1)
        for k, v in ((1, tieu_de), (2, ten_p)):
            ws.merge_cells(start_row=r + k, start_column=1, end_row=r + k, end_column=rong)
            _o(r + k, 1, v, tnr(12, True), giua)
        # --- tiêu đề bảng ---
        h1, h2 = r + 4, r + 5
        for c1, c2, chu in ((1, 1, "STT"), (2, 2, "SBD"), (3, 4, "Họ và tên thí sinh" if tn_mau else "Họ và tên học sinh"), (5, 5, "Lớp")) + (
                ((6, 6, "Môn 1\n(ca 1)"), (7, 7, "Môn 2\n(ca 2)")) if co_ca else ()):
            ws.merge_cells(start_row=h1, start_column=c1, end_row=h2, end_column=c2)
            _o(h1, c1, chu)
        for k, m in enumerate(t["mon"]):
            c = b0 + 2 * k
            ws.merge_cells(start_row=h1, start_column=c, end_row=h1, end_column=c + 1)
            _o(h1, c, f"{m} ({t['ca'][m]})" if t.get("ca", {}).get(m) else m)
            _o(h2, c, "M.đề"); _o(h2, c + 1, "Ký tên")
        for rr in (h1, h2):
            for c in range(1, cuoi + 1):
                _o(rr, c, None, tnr(10, True), giua, vien)
        # --- học sinh ---
        for stt, h in enumerate(t["hs"], start=1):
            sbd, ten, lop, thi = h[:4]
            rr = h2 + stt
            sbd_o = int(sbd) if str(sbd).isdigit() and not str(sbd).startswith("0") else sbd
            for c, v in ((1, stt), (2, sbd_o), (3, ten), (5, lop)):   # họ và tên 1 ô (bỏ cột tên riêng)
                _o(rr, c, v, tnr(12), trai if c == 3 else giua, vien)
            _o(rr, 4, None, bien=vien)
            ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
            if co_ca:
                m1, m2 = h[4] if len(h) > 4 else ("", "")
                _o(rr, 6, m1, tnr(12, True), giua, vien)
                _o(rr, 7, m2, tnr(12), giua, vien)
            for k, m in enumerate(t["mon"]):
                for c in (b0 + 2 * k, b0 + 1 + 2 * k):
                    x = _o(rr, c, None, tnr(12), giua, vien)
                    if m not in thi:   # không thi môn này -> gạch chéo
                        x.fill = gach
        rr = h2 + len(t["hs"]) + 1      # 1 dòng trống có kẻ như mẫu
        for c in range(1, cuoi + 1):
            _o(rr, c, None, bien=Border(left=mong, right=mong, top=manh, bottom=mong))
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
        # --- cuối trang: ô "Danh sách này có N học sinh" + mỗi môn 1 ô cho 2 giám thị ghi ngày, số bài / số tờ, ký ---
        f0 = rr + 1
        ws.row_dimensions[f0].height = 132 if tn_mau else 100
        ws.merge_cells(start_row=f0, start_column=1, end_row=f0, end_column=b0 - 1)
        if tn_mau:   # thi thử TN: số thí sinh + dòng ghi dự thi / vắng / SBD vắng (cán bộ coi thi ghi)
            _o(f0, 1, f"Danh sách này có {len(t['hs'])} thí sinh\nSố thí sinh dự thi: ………  Vắng: ………\n"
                      "SBD vắng: …………………………………", tnr(12, True), giua)
        else:
            _o(f0, 1, f"Danh sách này có {len(t['hs'])} học sinh", tnr(12, True), giua)
        tren = Alignment(horizontal="center", vertical="top", wrap_text=True)
        for k, m in enumerate(t["mon"]):
            c = b0 + 2 * k
            ws.merge_cells(start_row=f0, start_column=c, end_row=f0, end_column=c + 1)
            if tn_mau:
                ca_m = (t.get("ca") or {}).get(m)
                _o(f0, c, (f"{str(ca_m).upper()} · " if ca_m else "") + f"{_ngay_ky((t.get('ngay') or {}).get(m))}"
                          "\nSố bài:……\\Số tờ:……\nCán bộ coi thi 1:\n\n\nCán bộ coi thi 2:", tnr(10, True), tren)
            else:
                _o(f0, c, f"{_ngay_ky((t.get('ngay') or {}).get(m))}\nSố bài:……\\Số tờ:……\nChữ ký giám thị", tnr(10, True), tren)
        for c in range(1, cuoi + 1):
            _o(f0, c, None, bien=vien)
        het = f0
        if t.get("ghi_chu"):
            het = f0 + 1
            ws.merge_cells(start_row=het, start_column=1, end_row=het, end_column=rong)
            _o(het, 1, t["ghi_chu"], tnr(11, i=True), Alignment(horizontal="left", vertical="center"))
        if not tach:   # mỗi phòng 1 trang (khổ dọc: 39 dòng như mẫu; khổ ngang: vừa đủ nội dung)
            het = het if ngang else max(r + _DONG_MOI_TRANG - 1, het + 1)
        if tach:
            _in_a3(ws, rong, (r, het), (h2 + 1, rr), ngang, le, b0, a3)
            ve_a3[i_t + 1] = [(1, _ke_duoi_khoi(ws, 1, 5, 1028700), _ke_duoi_khoi(ws, *khoi_qh[0]))]
            continue
        ws.row_breaks.append(Break(id=het))
        khoi.append((r, f0 + 1 if t.get("ghi_chu") else f0))
        so_cot_max = max(so_cot_max, rong)
        r = het + 1
    if tach:
        buf = io.BytesIO()
        wb.save(buf)
        return _ve_duong_ke_nhieu(buf.getvalue(), ve_a3)
    ws.page_setup.orientation = "landscape" if ngang else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_margins.left, ws.page_margins.right, ws.page_margins.top, ws.page_margins.bottom = le
    ti_le = _ti_le_in(ws, so_cot_max, khoi, ngang, le)
    ws.page_setup.scale = ti_le if (ngang or so_mon_max > 2) else min(90, ti_le)   # mẫu dọc: 90 %
    ws.print_options.horizontalCentered = True
    buf = io.BytesIO()
    wb.save(buf)
    return _ve_duong_ke(buf.getvalue(), dong_dau, b0 - 6)


# ---------------------------------------------------------------------
# SƠ ĐỒ CHỖ NGỒI (thi tốt nghiệp): xếp theo SBD, trái → phải, hàng gần bảng trước
# ---------------------------------------------------------------------
def luoi_cho_ngoi(hs: list, so_cot: int, giu_thu_tu: bool = False, so_hang: int = 0) -> list[list]:
    """hs: [(sbd, họ tên, lớp, {môn thi})] -> các hàng ghế (mỗi ô 1 học sinh hoặc None = chỗ trống).
    giu_thu_tu: giữ thứ tự đã xáo trộn (không sắp theo SBD). so_hang > 0: phòng có đúng số hàng đó (thiếu học sinh
    thì chỗ trống; đông hơn số chỗ thì tự thêm hàng)."""
    so_cot = max(int(so_cot), 1)
    ds = list(hs) if giu_thu_tu else sorted(hs, key=lambda h: str(h[0]))
    n_hang = max(int(so_hang or 0), -(-len(ds) // so_cot))
    ds += [None] * (n_hang * so_cot - len(ds))
    return [list(ds[i:i + so_cot]) for i in range(0, len(ds), so_cot)]


_ANH_SO_DO: dict = {}


def _anh_so_do(loai: str) -> bytes:
    """Hình vẽ cho sơ đồ chỗ ngồi (PNG nhỏ, tạo 1 lần): 'ban' bàn + ghế học sinh (nhìn từ trên), 'gv' bàn giám
    thị, 'cua' cửa ra vào."""
    if loai in _ANH_SO_DO:
        return _ANH_SO_DO[loai]
    from PIL import Image, ImageDraw
    k = 4   # vẽ to rồi thu nhỏ cho mịn
    if loai == "ban":
        w, h = 160, 96
        im = Image.new("RGBA", (w * k, h * k), (255, 255, 255, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((52 * k, 60 * k, 108 * k, 92 * k), 8 * k, fill=(148, 163, 184), outline=(71, 85, 105),
                            width=3 * k)                                    # ghế
        d.rounded_rectangle((60 * k, 82 * k, 100 * k, 92 * k), 4 * k, fill=(100, 116, 139))
        d.rounded_rectangle((6 * k, 6 * k, 154 * k, 62 * k), 7 * k, fill=(214, 168, 112), outline=(120, 72, 32),
                            width=4 * k)                                    # mặt bàn gỗ
        for y in (20, 34, 48):
            d.line((16 * k, y * k, 144 * k, y * k), fill=(196, 146, 90), width=2 * k)
    elif loai == "gv":
        w, h = 200, 110
        im = Image.new("RGBA", (w * k, h * k), (255, 255, 255, 0))
        d = ImageDraw.Draw(im)
        d.rounded_rectangle((70 * k, 4 * k, 130 * k, 34 * k), 8 * k, fill=(30, 64, 175), outline=(23, 37, 84),
                            width=3 * k)                                    # ghế giám thị (phía sau bàn)
        d.rounded_rectangle((6 * k, 26 * k, 194 * k, 104 * k), 9 * k, fill=(146, 94, 48), outline=(84, 48, 20),
                            width=4 * k)
        d.rounded_rectangle((20 * k, 40 * k, 84 * k, 72 * k), 3 * k, fill=(255, 255, 255), outline=(203, 213, 225),
                            width=2 * k)                                    # tập đề / giấy
        d.rounded_rectangle((120 * k, 44 * k, 176 * k, 88 * k), 4 * k, fill=(254, 243, 199), outline=(217, 119, 6),
                            width=2 * k)
    else:   # cửa ra vào: khung + cánh cửa mở (nhìn từ trên) + tay nắm
        w, h = 120, 120
        im = Image.new("RGBA", (w * k, h * k), (255, 255, 255, 0))
        d = ImageDraw.Draw(im)
        d.rectangle((6 * k, 4 * k, 114 * k, 14 * k), fill=(71, 85, 105))      # tường
        d.arc((-96 * k, -92 * k, 112 * k, 112 * k), 0, 90, fill=(148, 163, 184), width=2 * k)   # cung mở cửa
        d.rectangle((6 * k, 10 * k, 20 * k, 112 * k), fill=(180, 110, 50), outline=(120, 72, 32), width=2 * k)
        d.ellipse((12 * k, 58 * k, 20 * k, 66 * k), fill=(250, 204, 21))
        d.polygon([(64 * k, 60 * k), (96 * k, 60 * k), (96 * k, 50 * k), (112 * k, 68 * k), (96 * k, 86 * k),
                   (96 * k, 76 * k), (64 * k, 76 * k)], fill=(22, 163, 74))  # mũi tên ra / vào
    im = im.resize((w, h), Image.LANCZOS).quantize(48, method=Image.FASTOCTREE)   # ít màu -> file nhẹ
    buf = io.BytesIO()
    im.save(buf, "PNG", optimize=True)
    _ANH_SO_DO[loai] = buf.getvalue()
    return _ANH_SO_DO[loai]


def xuat_so_do(trang: list[dict], so_cot: int = 4, ten_truong: str = "", ten_ky_thi: str = "", don_vi: str = "",
               hien_ten: bool = False, so_hang: int = 0) -> bytes:
    """Sơ đồ chỗ ngồi để in: mỗi phòng 1 trang A4 — tiêu ngữ, SƠ ĐỒ CHỖ NGỒI, kỳ thi, phòng, môn; dải BẢNG;
    BÀN GIÁM THỊ góc trái trên, CỬA RA VÀO góc phải; mỗi chỗ ngồi 1 ô chữ nhật ghi số báo danh,
    theo thứ tự SBD (hàng gần bảng trước). Mỗi phòng phủ kín 1 trang. hien_ten: không dùng."""
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as AnhXL
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as cot
    from openpyxl.utils.indexed_list import IndexedList
    from openpyxl.worksheet.pagebreak import Break

    so_cot = max(int(so_cot), 1)
    wb = Workbook()
    wb._fonts = IndexedList([Font(name="Times New Roman", size=12)])
    ws = wb.active
    ws.title = "So_do_cho_ngoi"
    tnr = lambda sz=12, b=False, i=False, mau=None: Font(name="Times New Roman", size=sz, bold=b, italic=i,   # noqa
                                                         color=mau)
    giua = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # cột: lề | ghế | lối đi | ghế | … (ghế rộng, lối đi hẹp)
    rong_ghe = max(10.0, min(22.0, 100.0 / so_cot))
    ws.column_dimensions["A"].width = 2
    for k in range(so_cot):
        ws.column_dimensions[cot(2 + 2 * k)].width = rong_ghe
        ws.column_dimensions[cot(3 + 2 * k)].width = 2.5
    cuoi = 1 + 2 * so_cot
    vien_ghe = Border(*(Side(style="medium", color="FF334155"),) * 4)
    nen_ghe = PatternFill("solid", fgColor="FFF1F5F9")
    vien_trong = Border(*(Side(style="dashed", color="FFB6C2D2"),) * 4)
    px_cot = lambda c: int((ws.column_dimensions[cot(c)].width or 8.43) * 8 + 5)   # noqa: E731
    EMU = 9525

    def _hinh(loai, c, r0, r1=None, le_x=0.08, le_y=3):
        """Đặt hình vào ô (cột c, dòng r0..r1), co giãn theo ô (2 góc neo), chừa lề."""
        r1 = r0 if r1 is None else r1
        a = AnhXL(io.BytesIO(_anh_so_do(loai)))
        dx = int(px_cot(c) * le_x)
        a.anchor = TwoCellAnchor(editAs="twoCell",
                                 _from=AnchorMarker(col=c - 1, colOff=dx * EMU, row=r0 - 1, rowOff=le_y * EMU),
                                 to=AnchorMarker(col=c - 1, colOff=(px_cot(c) - dx) * EMU, row=r1, rowOff=0))
        # góc dưới neo ở đầu dòng kế tiếp -> hình cao theo dòng khi dòng được giãn cho phủ kín trang
        ws.add_image(a)

    r, khoi, gian = 1, [], []
    for t in trang:
        nua = max(2, cuoi // 2)
        ws.row_dimensions[r].height = 36
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=nua)
        ws.cell(r, 1, f"{don_vi}\n{ten_truong}").font = tnr(10, True)
        ws.merge_cells(start_row=r, start_column=nua + 1, end_row=r, end_column=cuoi)
        ws.cell(r, nua + 1, f"{QUOC_HIEU}\n{TIEU_NGU}").font = tnr(10, True)
        for c in (1, nua + 1):
            ws.cell(r, c).alignment = giua
        phong_ten = str(t["phong"]).upper()
        for k, (v, f) in enumerate((("SƠ ĐỒ CHỖ NGỒI", tnr(15, True)), (ten_ky_thi, tnr(12, True)),
                                    ((phong_ten if phong_ten.startswith("PHÒNG") else f"PHÒNG {phong_ten}")
                                     + " · MÔN " + " - ".join(_TEN_NGAN.get(m, m.upper())
                                                              + (f" ({str(t['ca'][m]).upper()})" if (t.get("ca") or {}).get(m) else "")
                                                              for m in t["mon"]),
                                     tnr(12, True))), start=2):
            ws.merge_cells(start_row=r + k - 1, start_column=1, end_row=r + k - 1, end_column=cuoi)
            x = ws.cell(r + k - 1, 1, v)
            x.font, x.alignment = f, giua
            ws.row_dimensions[r + k - 1].height = 22
        rb = r + 5   # dải BẢNG
        ws.merge_cells(start_row=rb, start_column=2, end_row=rb, end_column=cuoi - 1)
        x = ws.cell(rb, 2, "BẢNG")
        x.font, x.alignment = tnr(11, True, mau="FFFFFFFF"), giua
        x.fill = PatternFill("solid", fgColor="FF22385E")
        ws.row_dimensions[rb].height = 18
        # bàn giám thị (góc trái trên) — cửa ra vào (góc phải)
        rg = rb + 1
        ws.row_dimensions[rg].height = 50
        ws.row_dimensions[rg + 1].height = 16
        _hinh("gv", 2, rg, le_x=0.04)
        _hinh("cua", cuoi - 1, rg, le_x=0.22)
        for c, chu in ((2, "BÀN GIÁM THỊ"), (cuoi - 1, "CỬA RA VÀO")):
            x = ws.cell(rg + 1, c, chu)
            x.font, x.alignment = tnr(9, True, mau="FF334155"), giua
        rr = rg + 3
        ws.row_dimensions[rg + 2].height = 6
        gian.append([])
        for hang in luoi_cho_ngoi(t["hs"], so_cot, giu_thu_tu=bool(t.get("xao_tron")), so_hang=so_hang):
            ws.row_dimensions[rr].height = 40
            ws.row_dimensions[rr + 1].height = 10   # lối đi giữa các hàng (giãn cho phủ kín trang)
            for k, o in enumerate(hang):   # mỗi chỗ: ô chữ nhật ghi SBD; chỗ trống: ô viền nét đứt
                x = ws.cell(rr, 2 + 2 * k, str(o[0]) if o else None)
                x.alignment, x.font = giua, tnr(16, True)
                x.border, x.fill = (vien_ghe, nen_ghe) if o else (vien_trong, PatternFill())
            gian[-1].append((rr, rr + 1))
            rr += 2
        ws.cell(rr, 2, f"Tổng: {len(t['hs'])} thí sinh  ·  " + (
            "chỗ ngồi xáo trộn (học sinh cùng lớp không ngồi cạnh nhau), hàng gần bảng trước" if t.get("xao_tron")
            else "xếp theo số báo danh, từ trái sang phải, hàng gần bảng trước")).font = tnr(10, i=True)
        ws.row_breaks.append(Break(id=rr + 1))
        khoi.append((r, rr + 1))
        r = rr + 2
    ws.page_setup.orientation, ws.page_setup.paperSize = "portrait", ws.PAPERSIZE_A4
    le = (0.3, 0.3, 0.5, 0.4)
    ws.page_margins.left, ws.page_margins.right, ws.page_margins.top, ws.page_margins.bottom = le
    # mỗi phòng PHỦ KÍN 1 trang: tỉ lệ theo chiều ngang, phần cao còn dư chia cho các lối đi giữa hàng ghế
    rong = sum((_rong_cot(ws, j) * 8 + 5) * 0.75 for j in range(1, cuoi + 1))
    trang_w, trang_h = 595 - (le[0] + le[1]) * 72 - 6, 842 - (le[2] + le[3]) * 72 - 12
    ti_le = max(10, min(100, int(trang_w / rong * 100)))
    mac_dinh = ws.sheet_format.defaultRowHeight or 15
    cao = lambda x: ws.row_dimensions[x].height or mac_dinh   # noqa: E731
    for (a, b), ds in zip(khoi, gian):
        tong = sum(cao(x) for x in range(a, b + 1))
        if tong * ti_le / 100 > trang_h:   # phòng rất đông: thu nhỏ tỉ lệ cho vừa trang
            ti_le = max(10, int(trang_h * 100 / tong))
    for (a, b), ds in zip(khoi, gian):
        if ds:
            du = trang_h * 100 / ti_le - sum(cao(x) for x in range(a, b + 1)) - 1
            if du > 0:   # dư chiều cao: hình bàn cao thêm (tối đa +32, đỡ bẹp) rồi tới lối đi giữa hàng
                them_ban = min(30.0, du / len(ds) * 0.5)
                for x_ban, x_loi in ds:
                    ws.row_dimensions[x_ban].height = 40 + them_ban
                    ws.row_dimensions[x_loi].height = round(min(220.0, 8 + du / len(ds) - them_ban) - 0.05, 1)
    ws.page_setup.scale = ti_le   # không dùng Fit to (Excel sẽ bỏ qua ngắt trang)
    ws.print_options.horizontalCentered = True
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------
# DANH SÁCH THEO LỚP: SBD + môn + phòng của cả 4 môn (Văn, Toán, 2 môn tự chọn)
# ---------------------------------------------------------------------
COT_4_MON = ["SBD", "Họ và tên", "Lớp", "Ngữ văn – Phòng", "Toán – Phòng",
             "Môn tự chọn 1 (ca 1)", "Phòng môn 1", "Môn tự chọn 2 (ca 2)", "Phòng môn 2"]


def bang_4_mon(kq_tc: dict | None, kq_tv: dict | None) -> pd.DataFrame:
    """Mỗi học sinh 1 dòng: SBD (chung cả kỳ thi), họ tên, lớp, phòng Văn / Toán, môn & phòng 2 môn tự chọn.
    Sắp theo lớp, rồi vần ABC."""
    tv = kq_tv["hoc_sinh"] if kq_tv is not None and not kq_tv["hoc_sinh"].empty else pd.DataFrame()
    tc = kq_tc["hoc_sinh"] if kq_tc is not None and not kq_tc["hoc_sinh"].empty else pd.DataFrame()
    theo_sbd = {str(r["SBD"]): r for _, r in tc.iterrows()} if not tc.empty else {}
    dong, da_co = [], set()
    nguon = tv if not tv.empty else tc
    for _, r in nguon.iterrows():
        sbd = str(r["SBD"])
        t = theo_sbd.get(sbd)
        da_co.add(sbd)
        dong.append({"SBD": sbd, "Họ và tên": r["Họ và tên"], "Lớp": r["Lớp"],
                     "Ngữ văn – Phòng": r["Phòng"] if not tv.empty else "",
                     "Toán – Phòng": r["Phòng"] if not tv.empty else "",
                     "Môn tự chọn 1 (ca 1)": t["Môn 1"] if t is not None else "",
                     "Phòng môn 1": t["Phòng"] if t is not None else "",
                     "Môn tự chọn 2 (ca 2)": t["Môn 2"] if t is not None else "",
                     "Phòng môn 2": t["Phòng"] if t is not None else ""})
    for sbd, t in theo_sbd.items():   # có môn tự chọn nhưng không có trong danh sách Toán – Văn
        if sbd not in da_co:
            dong.append({"SBD": sbd, "Họ và tên": t["Họ và tên"], "Lớp": t["Lớp"], "Ngữ văn – Phòng": "",
                         "Toán – Phòng": "", "Môn tự chọn 1 (ca 1)": t["Môn 1"], "Phòng môn 1": t["Phòng"],
                         "Môn tự chọn 2 (ca 2)": t["Môn 2"], "Phòng môn 2": t["Phòng"]})
    df = pd.DataFrame(dong, columns=COT_4_MON)
    if df.empty:
        return df
    df["_k"] = df["Họ và tên"].map(khoa_ten_vn)
    return df.sort_values(["Lớp", "_k", "SBD"], kind="stable").drop(columns="_k").reset_index(drop=True)


def xuat_4_mon(df: pd.DataFrame, ten_truong: str = "", ten_ky_thi: str = "", don_vi: str = "") -> bytes:
    """Excel: sheet 'Toan_truong' + mỗi lớp 1 sheet. Mỗi sheet: tiêu ngữ, tiêu đề, bảng 2 tầng tiêu đề
    (Ngữ văn | Toán | Môn tự chọn 1 | Môn tự chọn 2), cột STT; in A4 ngang vừa 1 trang."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as cot
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    wb._fonts = IndexedList([Font(name="Times New Roman", size=12)])
    wb.remove(wb.active)
    mong = Side(style="thin")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    tnr = lambda sz=12, b=False, i=False: Font(name="Times New Roman", size=sz, bold=b, italic=i)   # noqa: E731
    giua = Alignment(horizontal="center", vertical="center", wrap_text=True)
    trai = Alignment(horizontal="left", vertical="center")
    nen = PatternFill("solid", fgColor="FFE7F3FE")
    # STT | SBD | Họ và tên | Lớp | Văn: Phòng | Toán: Phòng | TC1: Môn, Phòng | TC2: Môn, Phòng
    rong = [5, 11, 28, 8, 10, 10, 14, 10, 14, 10]

    def _sheet(ten_sheet: str, tieu_de: str, d: pd.DataFrame):
        ws = wb.create_sheet(ten_sheet[:31])
        for j, w in enumerate(rong, start=1):
            ws.column_dimensions[cot(j)].width = w
        cuoi = len(rong)
        ws.row_dimensions[1].height = 36
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
        ws.cell(1, 1, f"{don_vi}\n{ten_truong}").font = tnr(11, True)
        ws.merge_cells(start_row=1, start_column=5, end_row=1, end_column=cuoi)
        ws.cell(1, 5, f"{QUOC_HIEU}\n{TIEU_NGU}").font = tnr(11, True)
        for c in (1, 5):
            ws.cell(1, c).alignment = giua
        for r, (v, f) in enumerate(((tieu_de, tnr(14, True)), (ten_ky_thi, tnr(12, True))), start=3):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=cuoi)
            x = ws.cell(r, 1, v)
            x.font, x.alignment = f, giua
        h1, h2 = 6, 7
        nhom = [(1, 1, "STT"), (2, 2, "SBD"), (3, 3, "Họ và tên"), (4, 4, "Lớp")]
        for c1, c2, chu in nhom:
            ws.merge_cells(start_row=h1, start_column=c1, end_row=h2, end_column=c2)
            ws.cell(h1, c1, chu)
        for c1, c2, chu, con in ((5, 5, "Ngữ văn", ["Phòng"]), (6, 6, "Toán", ["Phòng"]),
                                 (7, 8, "Môn tự chọn 1 (ca 1)", ["Môn", "Phòng"]),
                                 (9, 10, "Môn tự chọn 2 (ca 2)", ["Môn", "Phòng"])):
            if c2 > c1:
                ws.merge_cells(start_row=h1, start_column=c1, end_row=h1, end_column=c2)
            ws.cell(h1, c1, chu)
            for k, chu2 in enumerate(con):
                ws.cell(h2, c1 + k, chu2)
        for rr in (h1, h2):
            ws.row_dimensions[rr].height = 20
            for c in range(1, cuoi + 1):
                x = ws.cell(rr, c)
                x.font, x.alignment, x.border, x.fill = tnr(11, True), giua, vien, nen
        for i, (_, r) in enumerate(d.iterrows(), start=1):
            rr = h2 + i
            sbd = r["SBD"]
            gia_tri = [i, int(sbd) if str(sbd).isdigit() and not str(sbd).startswith("0") else sbd, r["Họ và tên"],
                       r["Lớp"], r["Ngữ văn – Phòng"], r["Toán – Phòng"], r["Môn tự chọn 1 (ca 1)"],
                       r["Phòng môn 1"], r["Môn tự chọn 2 (ca 2)"], r["Phòng môn 2"]]
            for c, v in enumerate(gia_tri, start=1):
                x = ws.cell(rr, c, v)
                x.font, x.border = tnr(12), vien
                x.alignment = trai if c == 3 else giua
        ws.cell(h2 + len(d) + 2, 1, f"Danh sách có {len(d)} học sinh.").font = tnr(11, i=True)
        ws.print_title_rows = f"{h1}:{h2}"
        ws.freeze_panes = ws.cell(h2 + 1, 4)
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.3
        ws.print_options.horizontalCentered = True

    _sheet("Toan_truong", "DANH SÁCH SỐ BÁO DANH VÀ PHÒNG THI", df)
    for lop, d in df.groupby("Lớp", sort=True):
        _sheet(re.sub(r"[\[\]:*?/\\]", "-", str(lop) or "Khac"),
               f"DANH SÁCH SỐ BÁO DANH VÀ PHÒNG THI — LỚP {str(lop).upper()}", d)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Môn lựa chọn của khối 12: trùng môn thi TN -> thi chung (đã nằm trong phòng thi TN); khác -> thi RIÊNG
# ---------------------------------------------------------------------------
def doi_chieu_lc(df: pd.DataFrame) -> pd.DataFrame:
    """Mỗi học sinh: môn lựa chọn, môn TN, môn thi chung (trùng) và môn thi riêng (lựa chọn nhưng không thi TN)."""
    dong = []
    for i, r in df.iterrows():
        lc, tn_ = tach_mon(r.get(COT_LC)), tach_mon(r.get(COT_MON))
        dong.append({"_i": i, COT_MA: r.get(COT_MA, ""), COT_TEN: r.get(COT_TEN, ""), COT_LOP: r.get(COT_LOP, ""),
                     COT_LC: ", ".join(lc), COT_MON: ", ".join(tn_),
                     "Thi chung với TN": ", ".join(m for m in lc if m in tn_),
                     "Thi riêng": ", ".join(m for m in lc if m not in tn_)})
    return pd.DataFrame(dong)


def xep_lc_rieng(df: pd.DataFrame, sbd: dict | None = None, suc_chua: int = 24, tien_to_sbd: str = "",
                 so_bat_dau: int = 1) -> dict:
    """Phòng thi các môn lựa chọn KHÔNG thi TN: mỗi môn chia phòng riêng theo SBD (dùng SBD chung của kỳ thi nếu có).
    -> {"phong": (Phòng, Môn, Sĩ số, SBD từ, SBD đến), "hoc_sinh": (SBD, Họ và tên, Lớp, Môn, Phòng), "doi_chieu"}."""
    import math
    dc = doi_chieu_lc(df)
    sbd = sbd or sbd_theo_abc(df, tien_to_sbd, so_bat_dau)
    theo_mon: dict = {}
    for _, r in dc.iterrows():
        for m in tach_mon(r["Thi riêng"]):
            theo_mon.setdefault(m, []).append(r)
    dong_p, dong_h = [], []
    cap = max(int(suc_chua), 1)
    for m in sorted(theo_mon, key=lambda x: (-len(theo_mon[x]), x)):
        ds = sorted(theo_mon[m], key=lambda r: str(sbd.get(r["_i"], "")))
        n_phong = math.ceil(len(ds) / cap)
        co = [len(ds) // n_phong + (1 if k < len(ds) % n_phong else 0) for k in range(n_phong)]
        dau = 0
        for k, n in enumerate(co):
            ten = f"{m} – Phòng {k + 1:02d}"
            phan = ds[dau:dau + n]
            dau += n
            dong_p.append({"Phòng": ten, "Môn": m, "Sĩ số": n, "SBD từ": sbd.get(phan[0]["_i"], ""),
                           "SBD đến": sbd.get(phan[-1]["_i"], "")})
            for r in phan:
                dong_h.append({"SBD": sbd.get(r["_i"], ""), "Họ và tên": r[COT_TEN], "Lớp": r[COT_LOP], "Môn": m,
                               "Phòng": ten})
    return {"phong": pd.DataFrame(dong_p, columns=["Phòng", "Môn", "Sĩ số", "SBD từ", "SBD đến"]),
            "hoc_sinh": pd.DataFrame(dong_h, columns=["SBD", "Họ và tên", "Lớp", "Môn", "Phòng"]),
            "doi_chieu": dc.drop(columns=["_i"]) if not dc.empty else dc}


def trang_lc_rieng(kq: dict) -> list[dict]:
    hs = kq["hoc_sinh"]
    return [{"phong": p["Phòng"], "mon": [p["Môn"]],
             "hs": [(h["SBD"], h["Họ và tên"], h["Lớp"], {p["Môn"]}) for _, h in hs[hs["Phòng"] == p["Phòng"]].iterrows()]}
            for _, p in kq["phong"].iterrows()]
