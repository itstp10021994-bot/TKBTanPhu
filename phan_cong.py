"""Phân công giảng dạy theo 2 bảng dễ nhập, sinh ra bảng hoạt động (activities) cho bộ xếp TKB.

- Bảng SỐ TIẾT (so_tiet): dòng = môn, cột = lớp, ô = số tiết/tuần của môn đó ở lớp đó.
- Bảng PHÂN CÔNG (phan_cong): mỗi dòng = 1 giáo viên dạy 1 môn cho 1 hay nhiều lớp.
  * Số tiết để trống = lấy theo bảng số tiết (dùng khi 1 GV dạy trọn môn của lớp).
  * Học chung = các lớp trong dòng học CÙNG GIỜ như 1 nhóm (môn lựa chọn, CLB, năng khiếu...).
- Bảng hoạt động được sinh lại từ 2 bảng trên; các thiết lập riêng (GV phụ, loại phòng, mã đồng bộ,
  tiết cố định) được giữ lại theo khoá (môn, lớp, giáo viên).
"""
from __future__ import annotations

import re

import pandas as pd

import storage

COT_PC = ["Giáo viên", "Môn", "Môn cụ thể", "Lớp", "Số tiết", "Học chung", "Phòng"]
COT_HD = ["Tên hoạt động", "Môn", "Số tiết/tuần", "Lớp", "GV chính", "GV phụ (đồng giảng)", "Loại phòng cần",
          "Mã đồng bộ (CLB/tự chọn)", "Cố định trước (Thứ:Tiết,...)", "Môn cụ thể"]
COT_GIU = ["GV phụ (đồng giảng)", "Loại phòng cần", "Mã đồng bộ (CLB/tự chọn)", "Cố định trước (Thứ:Tiết,...)"]

MON_CHUAN = {   # mã môn -> tên môn chuẩn (dùng khi tên hoạt động không tách được tên môn)
    "to": "Toán", "toan": "Toán", "va": "Ngữ văn", "van": "Ngữ văn", "nguvan": "Ngữ văn",
    "av": "Tiếng Anh", "tienganh": "Tiếng Anh", "ac": "Tiếng Anh tăng cường", "th": "Tin học", "tin": "Tin học",
    "vl": "Vật lí", "ly": "Vật lí", "hh": "Hóa học", "hoa": "Hóa học", "sv": "Sinh học", "sinh": "Sinh học",
    "tn": "KHTN", "khtn": "KHTN", "su": "Lịch sử", "dl": "Địa lí", "sd": "Lịch sử - Địa lí", "pl": "GDKT&PL",
    "cd": "GDCD", "dp": "GDĐP", "cn": "Công nghệ", "qp": "GDQP&AN", "tc": "GDTC", "an": "Âm nhạc",
    "mt": "Mỹ thuật", "sh": "Sinh hoạt lớp", "hn": "HĐTN - Hướng nghiệp", "clb": "Câu lạc bộ",
}


THU_TU_MON = ["Toán", "Ngữ văn", "Tiếng Anh", "Tiếng Anh tăng cường", "Vật lí", "Hóa học", "Sinh học", "KHTN",
              "Lịch sử", "Địa lí", "Lịch sử - Địa lí", "GDKT&PL", "GDCD", "Tin học", "Tin học Quốc tế", "Công nghệ",
              "GDTC", "GDQP&AN", "Âm nhạc", "Mỹ thuật", "GDĐP", "HĐTN - Hướng nghiệp", "Sinh hoạt lớp"]


def khoa_mon(mon: str):
    """Thứ tự môn: theo danh sách chuẩn, môn khác xếp sau theo ABC."""
    try:
        return (0, THU_TU_MON.index(mon), "")
    except ValueError:
        return (1, 0, storage.khoa_cot(mon))


def khoa_gv(ten: str):
    """Sắp tên người Việt theo TÊN (từ cuối) rồi họ đệm."""
    ten = str(ten).split(";")[0].strip()
    p = ten.split()
    return (str(ten).startswith(("GV ", "GVCN ")), storage.khoa_cot(p[-1]) if p else "", storage.khoa_cot(ten))


def _o(v) -> str:
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip().lower() in (
        "", "nan", "none", "nat") else str(v).strip()


def tach_gv(v) -> list[str]:
    """'Cô A; Mr.B' -> ['Cô A', 'Mr.B'] (nhiều GV cùng dạy 1 dòng: người đầu là GV chính, còn lại đồng giảng)."""
    return list(dict.fromkeys(x.strip() for x in re.split(r"[;,]", _o(v)) if x.strip()))


def noi_gv(ds) -> str:
    return "; ".join(ds)


def tach_lop(v) -> list[str]:
    return [x.strip() for x in re.split(r"[,;]", _o(v)) if x.strip()]


def ten_mon_chuan(ten_hd: str, lop: list[str], ma_mon: str = "") -> str:
    """'Toán 10A1' -> 'Toán'; 'Tiếng Anh 6.1 (C.Như)' -> 'Tiếng Anh'; 'Môn lựa chọn 1 khối 10' ->
    'Môn lựa chọn 1': bỏ tên lớp, phần trong ngoặc, 'khối N'. Không còn gì -> tra MON_CHUAN theo mã môn."""
    t = re.sub(r"\(.*?\)", " ", str(ten_hd or ""))
    t = re.sub(r"\s+–\s+.*$", "", t)   # 'Môn LC 1 – Vật lí 10A1' -> phần sau ' – ' là môn cụ thể, bỏ
    for l in sorted({str(x) for x in lop} | {str(x).replace(" ", "") for x in lop}, key=len, reverse=True):
        t = re.sub(rf"(?<![\w.]){re.escape(str(l))}(?![\w.])", " ", t)
    t = re.sub(r"\b(khối|khoi|lớp|lop)\s*\d+(\s*[-–,]\s*\d+)*\b", " ", t, flags=re.I)
    t = " ".join(t.split()).strip(" -–,")
    return t or MON_CHUAN.get(storage.khoa_cot(ma_mon), str(ma_mon or ten_hd))


def _so(v) -> int | None:
    n = pd.to_numeric(v, errors="coerce")
    return None if pd.isna(n) else int(n)


def khoa_lop_sx(t: str):
    m = re.match(r"\s*(\d{1,2})", str(t))
    return (int(m.group(1)) if m else 99, str(t))


def thu_tu_lop(ds: list[str]) -> list[str]:
    def k(t):
        m = re.match(r"\s*(\d{1,2})", t)
        return (int(m.group(1)) if m else 99, t)
    return sorted(dict.fromkeys(ds), key=k)


def khoi_cua(lop: str) -> int | None:
    m = re.match(r"\s*(\d{1,2})", str(lop))
    return int(m.group(1)) if m else None


# ---------------------------------------------------------------------------
# Hoạt động cũ -> 2 bảng (dùng 1 lần khi chuyển dữ liệu, hoặc khi nhập file Hoạt động)
# ---------------------------------------------------------------------------
def tu_hoat_dong(hd: pd.DataFrame, lop_ds: list[str] | None = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Bảng hoạt động -> (phan_cong, so_tiet)."""
    dong, tiet = [], {}
    for _, r in (hd if hd is not None else pd.DataFrame()).iterrows():
        lops, n = tach_lop(r.get("Lớp")), _so(r.get("Số tiết/tuần")) or 0
        gv = noi_gv([_o(r.get("GV chính"))] + tach_gv(r.get("GV phụ (đồng giảng)")))
        if not lops or not _o(r.get("Tên hoạt động")):
            continue
        mon = ten_mon_chuan(_o(r.get("Tên hoạt động")), lops, _o(r.get("Môn")))
        dong.append({"Giáo viên": gv, "Môn": mon, "Lớp": lops, "Số tiết": n, "Học chung": len(lops) > 1,
                     "Phòng": _o(r.get("Loại phòng cần")), "Môn cụ thể": _o(r.get("Môn cụ thể"))})
        for l in lops:
            tiet.setdefault(mon, {})
            tiet[mon][l] = tiet[mon].get(l, 0) + n
    # số tiết = trọn môn của lớp -> để trống; gom các lớp của cùng GV + môn vào 1 dòng
    gom, rieng = {}, []
    for d in dong:
        tron = not d["Học chung"] and tiet[d["Môn"]][d["Lớp"][0]] == d["Số tiết"] and not d["Môn cụ thể"]
        if tron:
            gom.setdefault((d["Giáo viên"], d["Môn"], d["Phòng"]), []).extend(d["Lớp"])
        else:
            rieng.append({**d, "Lớp": ", ".join(d["Lớp"])})
    pc = [{"Giáo viên": gv, "Môn": mon, "Lớp": ", ".join(thu_tu_lop(ls)), "Số tiết": None, "Học chung": False,
           "Phòng": phong} for (gv, mon, phong), ls in gom.items()] + rieng
    pc_df = pd.DataFrame(pc, columns=COT_PC)
    if not pc_df.empty:
        pc_df = pc_df.iloc[sorted(range(len(pc_df)), key=lambda i: (
            khoa_gv(pc_df.at[i, "Giáo viên"]), khoa_mon(pc_df.at[i, "Môn"])))].reset_index(drop=True)
    lop_cot = thu_tu_lop(list(lop_ds or []) + [l for m in tiet.values() for l in m])
    st_df = pd.DataFrame([{"Môn": mon, **{l: tiet[mon].get(l) for l in lop_cot}}
                          for mon in sorted(tiet, key=khoa_mon)], columns=["Môn"] + lop_cot)
    return chuan_pc(pc_df), st_df


# ---------------------------------------------------------------------------
# 2 bảng -> hoạt động
# ---------------------------------------------------------------------------
def _khoa(mon: str, lops, gv: str) -> tuple:
    return (storage.khoa_cot(mon), tuple(sorted(lops)), gv.strip())


def tao_hoat_dong(pc: pd.DataFrame, so_tiet: pd.DataFrame, cu: pd.DataFrame | None = None
                  ) -> tuple[pd.DataFrame, list[str]]:
    """-> (bảng hoạt động, cảnh báo). Giữ GV phụ / loại phòng / mã đồng bộ / tiết cố định của hoạt động cũ."""
    canh_bao = []
    bang = {}
    if so_tiet is not None and not so_tiet.empty and "Môn" in so_tiet.columns:
        for _, r in so_tiet.iterrows():
            mon = _o(r.get("Môn"))
            if mon:
                bang[mon] = {c: _so(r[c]) for c in so_tiet.columns if c != "Môn"}
    giu = {}
    if cu is not None and not cu.empty:
        for _, r in cu.iterrows():
            lops = tach_lop(r.get("Lớp"))
            mon = ten_mon_chuan(_o(r.get("Tên hoạt động")), lops, _o(r.get("Môn")))
            gc = [_o(r.get("GV chính"))] + tach_gv(r.get("GV phụ (đồng giảng)"))
            for k in {noi_gv(gc), gc[0]}:   # khớp cả dòng ghi đủ GV lẫn dòng chỉ ghi GV chính
                giu.setdefault(_khoa(mon, lops, k), {c: _o(r.get(c)) for c in COT_GIU})
    hd = []
    for i, r in (pc if pc is not None else pd.DataFrame(columns=COT_PC)).iterrows():
        ds_gv, mon, lops = tach_gv(r.get("Giáo viên")), _o(r.get("Môn")), tach_lop(r.get("Lớp"))
        gv = noi_gv(ds_gv)
        if not (gv or mon or lops):
            continue
        if not (gv and mon and lops):
            canh_bao.append(f"Phân công dòng {i + 1}: thiếu Giáo viên, Môn hoặc Lớp.")
            continue
        chung = bool(r.get("Học chung")) and not pd.isna(r.get("Học chung")) and len(lops) > 1
        n_rieng = _so(r.get("Số tiết"))
        for nhom in ([lops] if chung else [[l] for l in lops]):
            n = n_rieng if n_rieng is not None else (bang.get(mon, {}).get(nhom[0]) or 0)
            if n <= 0:
                canh_bao.append(f"{mon} {', '.join(nhom)} ({gv}): chưa có số tiết — điền ở bảng Số tiết "
                                "hoặc cột Số tiết của phân công.")
                continue
            ten = f"{mon}{' – ' + _o(r.get('Môn cụ thể')) if _o(r.get('Môn cụ thể')) else ''} {', '.join(nhom)}"
            them = dict(giu.get(_khoa(mon, nhom, gv)) or {c: "" for c in COT_GIU})
            if len(ds_gv) > 1:   # nhiều GV ghi trong 1 dòng -> GV phụ theo dòng phân công
                them["GV phụ (đồng giảng)"] = noi_gv(ds_gv[1:])
            them["Môn cụ thể"] = _o(r.get("Môn cụ thể"))   # môn GV dạy trong khung chạy lớp (VD Vật lí của Môn LC 1)
            if _o(r.get("Phòng")):   # phòng ghi ở phân công (VD Phòng máy 1) -> phòng của hoạt động
                them["Loại phòng cần"] = _o(r.get("Phòng"))
            hd.append({"Tên hoạt động": ten, "Môn": mon, "Số tiết/tuần": n, "Lớp": ",".join(nhom),
                       "GV chính": ds_gv[0], **them})
    # MÔN CHẠY LỚP: các dòng cùng môn (VD Môn TN1) là 'Học chung' nhiều lớp hoặc có 'Môn cụ thể', lớp đan xen nhau
    # (VD Vật lí: 12C1, 12C2 · Tiếng anh: 12C1, 12C3) -> 1 khung giờ chung của các lớp đó: gán chung mã đồng bộ.
    # Dòng nhiều tiết nhất là khung; dòng ít tiết hơn nằm trong khung.
    theo_mon = {}
    for h in hd:
        if "," in h["Lớp"] or _o(h.get("Môn cụ thể")):
            theo_mon.setdefault(storage.khoa_cot(h["Môn"]), []).append(h)
    for ds in theo_mon.values():
        cha = list(range(len(ds)))

        def goc(i):
            while cha[i] != i:
                cha[i] = cha[cha[i]]
                i = cha[i]
            return i
        for i in range(len(ds)):
            for j in range(i + 1, len(ds)):
                if set(tach_lop(ds[i]["Lớp"])) & set(tach_lop(ds[j]["Lớp"])):
                    cha[goc(i)] = goc(j)
        nhom = {}
        for i, h in enumerate(ds):
            nhom.setdefault(goc(i), []).append(h)
        for g in nhom.values():
            if len(g) < 2 or any(_o(h.get("Mã đồng bộ (CLB/tự chọn)")) for h in g):
                continue
            lops = thu_tu_lop(sorted({l for h in g for l in tach_lop(h["Lớp"])}))
            for h in g:
                h["Mã đồng bộ (CLB/tự chọn)"] = f"{g[0]['Môn']} {','.join(lops)}"
    # số tiết đã phân công của mỗi (môn, lớp): nhóm cùng mã đồng bộ tính 1 lần = khung (dòng nhiều tiết nhất),
    # áp cho MỌI lớp trong nhóm (lớp chỉ có ở dòng ít tiết vẫn bận cả khung)
    da_xep, khung, lop_khung = {}, {}, {}
    for h in hd:
        ma = _o(h.get("Mã đồng bộ (CLB/tự chọn)"))
        if ma:
            k = (h["Môn"], ma)
            khung[k] = max(khung.get(k, 0), h["Số tiết/tuần"])
            lop_khung.setdefault(k, set()).update(tach_lop(h["Lớp"]))
        else:
            for l in tach_lop(h["Lớp"]):
                da_xep[(h["Môn"], l)] = da_xep.get((h["Môn"], l), 0) + h["Số tiết/tuần"]
    for k, n_ in khung.items():
        for l in lop_khung[k]:
            da_xep[(k[0], l)] = da_xep.get((k[0], l), 0) + n_
    # tên trùng (nhiều GV cùng dạy 1 môn của 1 lớp) -> thêm tên GV trong ngoặc
    dem = {}
    for h in hd:
        dem[h["Tên hoạt động"]] = dem.get(h["Tên hoạt động"], 0) + 1
    for h in hd:
        if dem[h["Tên hoạt động"]] > 1:
            h["Tên hoạt động"] += f" ({h['GV chính']})"
    thu = {}
    for h in hd:   # vẫn trùng (1 GV chính ở nhiều nhóm GV khác nhau) -> đánh số
        t = h["Tên hoạt động"]
        thu[t] = thu.get(t, 0) + 1
        if thu[t] > 1:
            h["Tên hoạt động"] = f"{t} #{thu[t]}"
    # đối chiếu với bảng số tiết
    for mon, theo_lop in bang.items():
        for l, n in theo_lop.items():
            co = da_xep.get((mon, l), 0)
            if n and co == 0:
                canh_bao.append(f"{mon} lớp {l}: {n} tiết/tuần chưa phân công giáo viên.")
            elif n and co != n:
                canh_bao.append(f"{mon} lớp {l}: bảng số tiết {n} tiết, phân công {co} tiết.")
    return pd.DataFrame(hd, columns=COT_HD), canh_bao


def tong_theo_lop(so_tiet: pd.DataFrame) -> pd.Series:
    if so_tiet is None or so_tiet.empty:
        return pd.Series(dtype=int)
    return so_tiet.drop(columns=["Môn"]).apply(pd.to_numeric, errors="coerce").fillna(0).sum().astype(int)


def theo_khoi(so_tiet: pd.DataFrame) -> pd.DataFrame:
    """Bảng xem: dòng = môn, cột = khối; ô = số tiết (hoặc 'a–b' nếu các lớp trong khối khác nhau)."""
    if so_tiet is None or so_tiet.empty:
        return pd.DataFrame()
    lop = [c for c in so_tiet.columns if c != "Môn"]
    khoi = sorted({k for k in (khoi_cua(l) for l in lop) if k})
    ra = []
    for _, r in so_tiet.iterrows():
        d = {"Môn": r["Môn"]}
        for k in khoi:
            lk = [l for l in lop if khoi_cua(l) == k]
            v = sorted({_so(r[l]) for l in lk if _so(r[l])})
            co = sum(1 for l in lk if _so(r[l]))
            o = "" if not v else (str(v[0]) if len(v) == 1 else f"{v[0]}–{v[-1]}")
            d[f"Khối {k}"] = o + (f" ({co}/{len(lk)} lớp)" if v and co < len(lk) else "")
        ra.append(d)
    tong = tong_theo_lop(so_tiet)
    d = {"Môn": "TỔNG"}
    for k in khoi:
        v = sorted({int(tong[l]) for l in lop if khoi_cua(l) == k})
        d[f"Khối {k}"] = str(v[0]) if len(v) == 1 else f"{v[0]}–{v[-1]}"
    return pd.DataFrame(ra + [d])


def dien_theo_khoi(so_tiet: pd.DataFrame, mon: str, khoi: int, n: int | None) -> pd.DataFrame:
    """Điền số tiết của 1 môn cho mọi lớp thuộc khối (n=None/0 -> xoá)."""
    df = so_tiet.copy()
    if mon not in set(df["Môn"].map(_o)):
        df = pd.concat([df, pd.DataFrame([{"Môn": mon}])], ignore_index=True)
    i = df.index[df["Môn"].map(_o) == mon][0]
    for l in df.columns:
        if l != "Môn" and khoi_cua(l) == khoi:
            df.at[i, l] = n or None
    return df


def chuan_pc(pc: pd.DataFrame | None) -> pd.DataFrame:
    """Bảng phân công: đủ cột, Số tiết là số (ô trống = NaN), Học chung là đúng/sai."""
    df = pd.DataFrame(columns=COT_PC) if pc is None else pc.copy()
    for c in COT_PC:
        if c not in df.columns:
            df[c] = None
    df["Số tiết"] = pd.to_numeric(df["Số tiết"], errors="coerce")
    df["Học chung"] = df["Học chung"].map(lambda v: str(v).strip().lower() in ("true", "1", "x", "có", "yes"))
    for c in ("Môn", "Môn cụ thể", "Lớp", "Phòng"):
        df[c] = df[c].map(_o)
    df["Giáo viên"] = df["Giáo viên"].map(lambda v: noi_gv(tach_gv(v)))
    return df[COT_PC + [c for c in df.columns if c not in COT_PC]]


def can_lop(so_tiet: pd.DataFrame, lop_ds: list[str]) -> pd.DataFrame:
    """Đảm bảo cột của bảng số tiết đúng danh sách lớp hiện có (thêm lớp mới, bỏ lớp đã xoá)."""
    lop_ds = thu_tu_lop([str(l) for l in lop_ds if _o(l)])
    if so_tiet is None or so_tiet.empty or "Môn" not in so_tiet.columns:
        return pd.DataFrame(columns=["Môn"] + lop_ds)
    df = so_tiet.copy()
    df.columns = [str(c) for c in df.columns]
    for l in lop_ds:
        if l not in df.columns:
            df[l] = None
    df = df[["Môn"] + lop_ds]
    for l in lop_ds:   # số tiết là số (ô trống = NaN -> bảng hiện ô rỗng, không hiện None)
        df[l] = pd.to_numeric(df[l], errors="coerce")
    df["Môn"] = df["Môn"].map(_o)
    return df


def gon_phan_cong(pc: pd.DataFrame, thu_tu_gv: list[str] | None = None) -> pd.DataFrame:
    """Sắp xếp + gộp bảng phân công cho dễ đọc:
    - Gộp các dòng 'thường' cùng GV + môn (+ phòng) — không Số tiết, không Học chung, không Môn cụ thể —
      thành 1 dòng nhiều lớp (VD Tiếng anh: 6.1, 7.1, 12C5, 12C7). Nghĩa không đổi: mỗi lớp vẫn học riêng, trọn môn.
    - Sắp theo giáo viên (thứ tự bảng giáo viên, không có thì theo tên), rồi môn, rồi lớp."""
    df = chuan_pc(pc)
    if df.empty:
        return df
    thuong = df["Số tiết"].isna() & ~df["Học chung"] & (df["Môn cụ thể"] == "")
    khac = [c for c in df.columns if c not in ("Lớp",)]
    gop = (df[thuong].assign(_k=df[thuong][khac].apply(lambda r: "|".join(map(str, r)), axis=1))
           .groupby("_k", sort=False).agg({**{c: "first" for c in khac},
                                           "Lớp": lambda s: ", ".join(thu_tu_lop([l for v in s for l in tach_lop(v)]))})
           .reset_index(drop=True)) if thuong.any() else df.iloc[0:0]
    ra = pd.concat([gop, df[~thuong]], ignore_index=True)[df.columns]
    ra["Lớp"] = ra["Lớp"].map(lambda v: ", ".join(thu_tu_lop(tach_lop(v))))
    vi_tri = {storage.khoa_cot(g): i for i, g in enumerate(thu_tu_gv or [])}

    def k_gv(g):
        chinh = tach_gv(g)[0] if tach_gv(g) else ""
        return (0, vi_tri[storage.khoa_cot(chinh)], ()) if storage.khoa_cot(chinh) in vi_tri else (1, 0, khoa_gv(g))
    ra = ra.assign(_g=ra["Giáo viên"].map(k_gv), _m=ra["Môn"].map(khoa_mon),
                   _l=ra["Lớp"].map(lambda v: khoa_lop_sx(tach_lop(v)[0]) if tach_lop(v) else (99, "")))
    return ra.sort_values(["_g", "_m", "_l"], kind="stable").drop(columns=["_g", "_m", "_l"]).reset_index(drop=True)


def bang_theo_lop(hd: pd.DataFrame, pc: pd.DataFrame | None = None) -> pd.DataFrame:
    """Bảng xem nhanh: mỗi lớp 1 dòng, mỗi môn 1 cột, ô = giáo viên dạy.
    Môn chạy lớp (Môn LC 1, Môn TN1…): lấy theo bảng phân công -> từng phân môn 'Hóa học: GV' (cách nhau ' · ')."""
    if hd is None or hd.empty:
        return pd.DataFrame()
    o: dict = {}
    for _, r in hd.iterrows():
        mon = _o(r.get("Môn"))
        gv = _o(r.get("GV chính"))
        phu = tach_gv(r.get("GV phụ (đồng giảng)"))
        ten = " + ".join([gv] + phu) if gv else " + ".join(phu)
        cu_the = _o(r.get("Môn cụ thể"))
        nhan = f"{cu_the}: {ten}" if cu_the else ten
        for l in tach_lop(r.get("Lớp")):
            ds = o.setdefault(l, {}).setdefault(mon, [])
            if nhan and nhan not in ds:
                ds.append(nhan)
    if pc is not None and not pc.empty and "Môn cụ thể" in pc.columns:
        phan: dict = {}
        for _, r in pc.iterrows():
            ct, mon = _o(r.get("Môn cụ thể")), _o(r.get("Môn"))
            if not ct or not mon:
                continue
            gv = " + ".join(tach_gv(r.get("Giáo viên")))
            for l in tach_lop(r.get("Lớp")):
                ds = phan.setdefault((l, mon), {}).setdefault(ct, [])
                if gv and gv not in ds:
                    ds.append(gv)
        for (l, mon), theo in phan.items():   # thay ô gộp 'GV1 + GV2 + …' bằng từng phân môn
            o.setdefault(l, {})[mon] = [f"{ct}: {', '.join(g)}" for ct, g in sorted(theo.items(), key=lambda x: khoa_mon(x[0]))]
    mons = sorted({m for v in o.values() for m in v}, key=khoa_mon)
    return pd.DataFrame([{"Lớp": l, **{m: " · ".join(o[l].get(m, [])) for m in mons}} for l in thu_tu_lop(list(o))])
