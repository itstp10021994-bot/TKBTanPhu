"""Ghép điểm theo MÃ PHÁCH về lớp.

File mã phách: mỗi phòng thi 1 mã cho mỗi môn (VD phòng 204: Toán Ma7, Văn Le2).
File điểm: mỗi cột 1 mã phách, mỗi dòng = SỐ THỨ TỰ của học sinh trong phòng thi (STT trên danh sách phòng).
Danh sách phòng thi: (Phòng, STT, Họ và tên, Lớp, SBD).
-> điểm từng học sinh theo lớp + bảng kiểm tra sai sót (Lỗi phải sửa hết mới dùng được)."""
from __future__ import annotations

import io
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET

import pandas as pd

LOI, CANH_BAO, LUU_Y = "❌ Lỗi", "⚠️ Cảnh báo", "ℹ️ Lưu ý"
VANG = "Vắng"
_TU_VANG = {"v", "vang", "vắng", "vt", "vắng thi", "vang thi", "k", "kt", "bỏ thi", "bo thi", "-", "x"}


def _bo_dau(s: str) -> str:
    s = unicodedata.normalize("NFD", str(s or "")).replace("đ", "d").replace("Đ", "D")
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


def _gon(s) -> str:
    """Chuỗi gọn: NFC, bỏ khoảng trắng thừa (kể cả xuống dòng)."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    if isinstance(s, float) and s.is_integer():
        s = int(s)
    return re.sub(r"\s+", " ", unicodedata.normalize("NFC", str(s))).strip()


def chuan_ma(ma) -> str:
    """Khoá so khớp mã phách: bỏ khoảng trắng, không phân biệt hoa thường."""
    return re.sub(r"\s+", "", _gon(ma)).lower()


def chuan_phong(ten) -> str:
    """Khoá so khớp tên phòng: không phân biệt hoa thường, bỏ chữ 'Phòng' / 'P.' ở đầu, số 0 đầu."""
    s = _gon(ten).lower()
    s = re.sub(r"^(phòng|phong|p\.|p)\s*", "", s).strip(" .:-")
    s = re.sub(r"\b0+(\d)", r"\1", s)
    return s


def chuan_mon(ten) -> str:
    s = _gon(ten)
    k = _bo_dau(s).lower()
    k = re.sub(r"^(ma bai|ma phach|ma)\s*(mon)?\s*", "", k).strip()
    k = re.sub(r"^mon\s*", "", k).strip()
    if k in ("van", "ngu van", "nv"):
        return "Ngữ văn"
    if k in ("toan", "t"):
        return "Toán"
    if k in ("anh", "tieng anh", "ta"):
        return "Tiếng Anh"
    return s


def _khoa_mon(ten) -> str:
    return _bo_dau(chuan_mon(ten)).lower()


def _khoi(lop) -> int | None:
    m = re.match(r"\s*(\d{1,2})", str(lop or ""))
    return int(m.group(1)) if m else None


def doc_excel(src, **kw):
    """pd.read_excel an toàn cho mọi file Excel tải lên (bytes hoặc file Streamlit).
    File .xls cũ (VD xuất từ vnEdu) đôi khi bị xlrd báo 'Workbook corruption: seen[2] == 4' dù dữ liệu vẫn đúng
    -> đọc lại với ignore_workbook_corruption."""
    if isinstance(src, (bytes, bytearray)):
        data = bytes(src)
    elif hasattr(src, "getvalue"):
        data = src.getvalue()
    else:
        data = src.read()
    kw.pop("engine", None)
    if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":   # file .xls (OLE2)
        try:
            return pd.read_excel(io.BytesIO(data), engine="xlrd", **kw)
        except Exception as e:  # noqa: BLE001
            if "corrupt" not in str(e).lower():
                raise
            try:
                return pd.read_excel(io.BytesIO(data), engine="xlrd",
                                     engine_kwargs={"ignore_workbook_corruption": True}, **kw)
            except Exception as e2:  # noqa: BLE001
                raise ValueError(f"File .xls bị lỗi cấu trúc ({e2}). Mở file bằng Excel → File → Save As → chọn "
                                 "'Excel Workbook (*.xlsx)' rồi tải file .xlsx lên.") from e2
    return pd.read_excel(io.BytesIO(data), **kw)


# ---------------------------------------------------------------------
# Đọc file mã phách (.docx bảng Word, hoặc .xlsx / .xls)
# ---------------------------------------------------------------------
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _bang_docx(data: bytes) -> list[list[list[str]]]:
    goc = ET.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))
    bang = []
    for tbl in goc.iter(_W + "tbl"):
        dong = []
        for tr in tbl.findall(_W + "tr"):
            o = []
            for tc in tr.findall(_W + "tc"):
                doan = ["".join(t.text or "" for t in p.iter(_W + "t")) for p in tc.findall(".//" + _W + "p")]
                o.append(_gon(" ".join(doan)))
            dong.append(o)
        bang.append(dong)
    return bang


def _bang_excel(data: bytes, ten: str) -> list[list[list[str]]]:
    xl = doc_excel(data, header=None, sheet_name=None, dtype=object)
    return [[[_gon(v) for v in r] for r in df.itertuples(index=False)] for df in xl.values()]


def doc_ma_phach(data: bytes, ten: str) -> tuple[pd.DataFrame, list[tuple]]:
    """-> (bảng Khối · Phòng · <môn>…, danh sách (mức, nội dung))."""
    cb: list[tuple] = []
    bang = _bang_docx(data) if ten.lower().endswith(".docx") else _bang_excel(data, ten)
    for b in bang:
        dau = next((i for i, r in enumerate(b) if any("phong" in _bo_dau(c).lower() for c in r[:2])), None)
        if dau is None:
            continue
        tieu = b[dau]
        cot_mon = [(j, chuan_mon(c)) for j, c in enumerate(tieu) if j > 0 and c and not
                   re.search(r"ghi ch|stt|^tt$", _bo_dau(c).lower())]
        if not cot_mon:
            continue
        dong, khoi = [], None
        for i, r in enumerate(b[dau + 1:], dau + 2):
            o = [c for c in r if c]
            if not o:
                continue
            mk = next((re.search(r"khoi\s*(\d{1,2})", _bo_dau(c).lower()) for c in o
                       if re.search(r"khoi\s*\d", _bo_dau(c).lower())), None)
            if mk and (len(o) == 1 or not (r[0] if r else "")):
                khoi = int(mk.group(1))
                continue
            phong = r[0] if r else ""
            ma = {m: (r[j] if j < len(r) else "") for j, m in cot_mon}
            if not phong:
                if any(ma.values()):
                    cb.append((LOI, f"Mã phách dòng {i}: có mã {', '.join(v for v in ma.values() if v)} nhưng KHÔNG ghi phòng."))
                continue
            dong.append({"Khối": khoi, "Phòng": phong, **ma})
        if dong:
            df = pd.DataFrame(dong)
            df["Khối"] = df["Khối"].astype("Int64")
            return df, cb
    cb.append((LOI, "Không tìm thấy bảng mã phách (cần 1 bảng có cột Phòng và cột mỗi môn, VD Toán · Văn)."))
    return pd.DataFrame(columns=["Khối", "Phòng"]), cb


# ---------------------------------------------------------------------
# Đọc file điểm theo mã phách (.xlsx / .xls): hàng tiêu đề mã phách, cột STT
# ---------------------------------------------------------------------
def _luoi_xlsx(data: bytes) -> dict[str, list[list]]:
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    out = {}
    for ws in wb.worksheets:
        g = [[c for c in r] for r in ws.iter_rows(values_only=True)]
        for mr in ws.merged_cells.ranges:   # ô gộp: mọi ô mang giá trị ô đầu (tiêu đề môn, STT)
            v = ws.cell(mr.min_row, mr.min_col).value
            for rr in range(mr.min_row, mr.max_row + 1):
                for cc in range(mr.min_col, mr.max_col + 1):
                    if rr - 1 < len(g) and cc - 1 < len(g[rr - 1]):
                        g[rr - 1][cc - 1] = v
        out[ws.title] = g
    return out


def _luoi_xls(data: bytes) -> dict[str, list[list]]:
    xl = doc_excel(data, header=None, sheet_name=None, dtype=object)
    return {k: [[None if pd.isna(v) else v for v in r] for r in df.itertuples(index=False)] for k, df in xl.items()}


def _ten_cot(j: int) -> str:
    s = ""
    j += 1
    while j:
        j, r = divmod(j - 1, 26)
        s = chr(65 + r) + s
    return s


def doc_gia_tri(v) -> tuple:
    """-> ('diem', số) | ('vang', None) | ('trong', None) | ('loi', chuỗi gốc) ; kèm ghi chú (VD đổi dấu phẩy)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "trong", None, ""
    if isinstance(v, bool):
        return "loi", str(v), ""
    if isinstance(v, (int, float)):
        return "diem", float(v), ""
    s = _gon(v)
    if not s:
        return "trong", None, ""
    if _bo_dau(s).lower() in {_bo_dau(x) for x in _TU_VANG} or s.lower() in _TU_VANG:
        return "vang", None, ""
    s2 = s.replace(" ", "")
    if re.fullmatch(r"\d+([.,]\d+)?", s2):
        return "diem", float(s2.replace(",", ".")), ""
    return "loi", s, ""


def doc_file_diem(data: bytes, ten: str, ma_biet: set[str]) -> tuple[dict, list[tuple]]:
    """ma_biet: các mã (chuẩn hoá) trong file mã phách — để tìm hàng tiêu đề.
    -> ({mã chuẩn: {ma, sheet, cot, mon_tieu_de, diem: {stt: (loại, giá trị, ô)}}}, cảnh báo)."""
    cb: list[tuple] = []
    luoi = _luoi_xls(data) if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" else _luoi_xlsx(data)
    cot_ma: dict = {}
    for sh, g in luoi.items():
        if not g:
            continue
        diem_hang = [(sum(1 for v in r if chuan_ma(v) in ma_biet), i) for i, r in enumerate(g)]
        so, h = max(diem_hang)
        if so == 0:
            continue
        hang = g[h]
        # cột STT: ô ghi "STT" ở hàng mã hoặc các hàng trên (ô gộp)
        j_stt = next((j for j in range(len(hang)) for i in range(max(0, h - 3), h + 1)
                      if j < len(g[i]) and re.fullmatch(r"(stt|tt|so tt|so thu tu)", _bo_dau(_gon(g[i][j])).lower())), None)
        if j_stt is None:
            cb.append((LOI, f"File điểm, sheet {sh}: không thấy cột STT — cần cột STT (số thứ tự trong phòng)."))
            continue
        cac_cot = []
        for j, v in enumerate(hang):
            if j == j_stt or not _gon(v):
                continue
            tieu = ""
            for i in range(h - 1, max(-1, h - 4), -1):   # tiêu đề môn phía trên (VD "MÃ BÀI MÔN TOÁN")
                if j < len(g[i]) and _gon(g[i][j]):
                    tieu = _gon(g[i][j])
                    break
            k = chuan_ma(v)
            if k in cot_ma:
                cb.append((LOI, f"File điểm: mã {_gon(v)} xuất hiện 2 lần (cột {cot_ma[k]['cot']} và {_ten_cot(j)}"
                                f"{', sheet ' + sh if len(luoi) > 1 else ''})."))
                continue
            cot_ma[k] = {"ma": _gon(v), "sheet": sh, "cot": _ten_cot(j), "j": j, "mon_tieu_de": tieu, "diem": {}}
            cac_cot.append(k)
        stt_da: dict = {}
        for i in range(h + 1, len(g)):
            r = g[i]
            st_raw = r[j_stt] if j_stt < len(r) else None
            co_gt = [k for k in cac_cot if cot_ma[k]["j"] < len(r) and doc_gia_tri(r[cot_ma[k]["j"]])[0] != "trong"]
            if _gon(st_raw) == "":
                if co_gt:
                    cb.append((LOI, f"File điểm dòng {i + 1}: có điểm ({', '.join(cot_ma[k]['ma'] for k in co_gt)}) "
                                    "nhưng KHÔNG có STT."))
                continue
            try:
                stt = int(float(str(st_raw).strip()))
                if float(str(st_raw).strip()) != stt or stt <= 0:
                    raise ValueError
            except ValueError:
                if co_gt:
                    cb.append((LOI, f"File điểm dòng {i + 1}: STT '{_gon(st_raw)}' không phải số nguyên dương."))
                continue
            if stt in stt_da:
                cb.append((LOI, f"File điểm: STT {stt} lặp lại (dòng {stt_da[stt]} và {i + 1})."))
                continue
            stt_da[stt] = i + 1
            for k in cac_cot:
                j = cot_ma[k]["j"]
                loai, gt, _ = doc_gia_tri(r[j] if j < len(r) else None)
                if loai != "trong":
                    cot_ma[k]["diem"][stt] = (loai, gt, f"{cot_ma[k]['cot']}{i + 1}", r[j])
        ds = sorted(stt_da)
        if ds and ds != list(range(1, ds[-1] + 1)):
            thieu = sorted(set(range(1, ds[-1] + 1)) - set(ds))
            cb.append((CANH_BAO, f"File điểm sheet {sh}: cột STT không liên tục (thiếu {', '.join(map(str, thieu[:10]))})."))
    if not cot_ma:
        cb.append((LOI, "File điểm: không tìm thấy hàng tiêu đề nào có mã phách trùng với file mã phách."))
    return cot_ma, cb


# ---------------------------------------------------------------------
# Danh sách phòng thi tải lên (Phòng · STT · Họ và tên · Lớp · SBD)
# ---------------------------------------------------------------------
def doc_ds_phong(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    loi = []
    g = df.copy()
    dau = 0
    for i in range(min(15, len(g))):
        r = [_bo_dau(_gon(v)).lower() for v in g.iloc[i]]
        if any("phong" in v for v in r) and any("ten" in v for v in r):
            dau = i
            break
    tieu = [_bo_dau(_gon(v)).lower() for v in g.iloc[dau]]
    g = g.iloc[dau + 1:].reset_index(drop=True)

    def tim(*mau, tranh=()):
        for m in mau:
            for j, t in enumerate(tieu):
                if re.search(m, t) and not any(re.search(x, t) for x in tranh):
                    return j
        return None
    c = {"Phòng": tim(r"^phong", r"phong thi", r"phong"), "STT": tim(r"^stt", r"so thu tu", r"^tt$"),
         "Họ và tên": tim(r"ho va ten", r"ho ten", r"^ten", tranh=(r"lop",)), "Lớp": tim(r"^lop"),
         "SBD": tim(r"sbd", r"so bao danh"), "Mã HS": tim(r"ma hs", r"ma hoc sinh", r"ma dinh danh", r"vnedu")}
    for k in ("Phòng", "STT", "Họ và tên", "Lớp"):
        if c[k] is None:
            loi.append(f"Không thấy cột {k}.")
    if loi:
        return pd.DataFrame(), loi
    out = pd.DataFrame({k: g.iloc[:, j].map(_gon) for k, j in c.items() if j is not None})
    out = out[(out["Họ và tên"] != "") | (out["Phòng"] != "")]
    out["Phòng"] = out["Phòng"].replace("", pd.NA).ffill().fillna("")
    out["STT"] = pd.to_numeric(out["STT"], errors="coerce").astype("Int64")
    return out.reset_index(drop=True), []


# ---------------------------------------------------------------------
# Ghép & kiểm tra
# ---------------------------------------------------------------------
def tu_dong_ghep_phong(phong_mp: list[str], phong_ds: list[str]) -> dict:
    """Phòng trong file mã phách -> phòng trong danh sách (so tên đã chuẩn hoá; rồi bỏ dấu)."""
    theo = {chuan_phong(p): p for p in phong_ds}
    theo2 = {_bo_dau(chuan_phong(p)): p for p in phong_ds}
    return {p: theo.get(chuan_phong(p)) or theo2.get(_bo_dau(chuan_phong(p))) for p in phong_mp}


def ghep(ma_phach: pd.DataFrame, diem: dict, ds: pd.DataFrame, ghep_phong: dict,
         dshs: pd.DataFrame | None = None) -> dict:
    """ma_phach: Khối · Phòng · <môn>… ; diem: kết quả doc_file_diem ; ds: Phòng · STT · Họ và tên · Lớp (· SBD · Mã HS);
    ghep_phong: phòng mã phách -> phòng danh sách.
    -> {"hoc_sinh": bảng điểm từng em, "doi_soat": theo phòng & môn, "kiem_tra": [(mức, nội dung)], "mon": [...]}."""
    kt: list[tuple] = []
    mon = [c for c in ma_phach.columns if c not in ("Khối", "Phòng")]
    # 1) file mã phách: phòng trùng, mã trùng, ô trống
    pk = ma_phach["Phòng"].map(chuan_phong)
    for p in sorted(set(pk[pk.duplicated()])):
        kt.append((LOI, f"Mã phách: phòng {p} ghi 2 lần."))
    ma_cua: dict = {}
    for _, r in ma_phach.iterrows():
        for m in mon:
            v = _gon(r.get(m))
            if not v:
                kt.append((CANH_BAO, f"Mã phách: phòng {r['Phòng']} chưa có mã môn {m}."))
                continue
            k = chuan_ma(v)
            if k in ma_cua:
                kt.append((LOI, f"Mã phách: mã {v} dùng cho 2 bài ({ma_cua[k][0]} – {ma_cua[k][1]} và {r['Phòng']} – {m})."))
                continue
            ma_cua[k] = (r["Phòng"], m, v, r.get("Khối"))
    # 2) file điểm: mã lạ, khác hoa thường, sai môn
    for k, c in diem.items():
        if k not in ma_cua:
            kt.append((LOI, f"File điểm: cột {c['cot']} mã {c['ma']} KHÔNG có trong file mã phách — điểm cột này chưa ghép."))
            continue
        p, m, v, _ = ma_cua[k]
        if c["ma"] != v:
            kt.append((LUU_Y, f"Mã {c['ma']} (file điểm) và {v} (mã phách) khác chữ hoa / thường — đã coi là 1 mã "
                              f"(phòng {p}, môn {m})."))
        t = _bo_dau(c.get("mon_tieu_de") or "").lower()
        if t:
            khac = [m2 for m2 in mon if m2 != m and _khoa_mon(m2).split()[-1] in t]
            if khac and _khoa_mon(m).split()[-1] not in t:
                kt.append((LOI, f"File điểm: mã {c['ma']} (cột {c['cot']}) nằm dưới tiêu đề '{c['mon_tieu_de']}' nhưng "
                                f"theo mã phách là môn {m} phòng {p} — kiểm tra lại cột."))
    for k, (p, m, v, _) in ma_cua.items():
        if k not in diem:
            kt.append((LOI, f"File điểm: chưa có cột mã {v} (môn {m}, phòng {p}) — cả phòng chưa có điểm môn này."))
    # 3) danh sách phòng
    ds = ds.copy()
    ds["_p"] = ds["Phòng"].map(_gon)
    theo_phong = {p: g.sort_values("STT") for p, g in ds.groupby("_p", sort=False)}
    for p, g in theo_phong.items():
        st_ = g["STT"].dropna().astype(int).tolist()
        if g["STT"].isna().any():
            kt.append((LOI, f"Danh sách phòng {p}: có học sinh chưa có STT."))
        if len(set(st_)) != len(st_):
            kt.append((LOI, f"Danh sách phòng {p}: STT bị trùng."))
        elif st_ and sorted(st_) != list(range(1, len(st_) + 1)):
            kt.append((CANH_BAO, f"Danh sách phòng {p}: STT không liên tục 1 → {len(st_)}."))
    dung = {v for v in ghep_phong.values() if v}
    for p in theo_phong:
        if p not in dung:
            kt.append((CANH_BAO, f"Phòng {p} ({len(theo_phong[p])} em) có trong danh sách nhưng KHÔNG có trong file mã phách."))
    da_gan: dict = {}
    for pm, pd_ in ghep_phong.items():
        if pd_ and pd_ in da_gan:
            kt.append((LOI, f"2 phòng mã phách ({da_gan[pd_]} và {pm}) cùng ghép vào phòng {pd_} của danh sách."))
        elif pd_:
            da_gan[pd_] = pm
    # 4) ghép từng phòng × môn
    diem_hs: dict = {}   # (phòng ds, stt) -> {môn: giá trị}
    doi_soat = []
    for _, r in ma_phach.iterrows():
        pm = r["Phòng"]
        pd_ = ghep_phong.get(pm)
        if not pd_ or pd_ not in theo_phong:
            kt.append((LOI, f"Phòng {pm} (mã phách) chưa ghép được với phòng nào trong danh sách phòng thi."))
            continue
        g = theo_phong[pd_]
        khoi_mp = r.get("Khối")
        khoi_hs = sorted({k for k in g["Lớp"].map(_khoi) if k})
        if pd.notna(khoi_mp) and khoi_mp and khoi_hs and khoi_hs != [int(khoi_mp)]:
            kt.append((LOI, f"Phòng {pm}: file mã phách ghi khối {int(khoi_mp)} nhưng danh sách phòng {pd_} là học sinh "
                            f"khối {', '.join(map(str, khoi_hs))} — kiểm tra lại phòng / buổi thi."))
        si_so = len(g)
        stt_co = set(g["STT"].dropna().astype(int))
        ten_stt = dict(zip(g["STT"].dropna().astype(int), g["Họ và tên"]))
        for m in mon:
            v = _gon(r.get(m))
            k = chuan_ma(v)
            c = diem.get(k) if v else None
            dong = {"Phòng": pm, "Khối": khoi_mp, "Sĩ số": si_so, "Môn": m, "Mã phách": v,
                    "Có điểm": 0, "Vắng": 0, "Điểm thừa": 0, "Lỗi ô": 0, "Trạng thái": ""}
            if c is None:
                dong["Trạng thái"] = "Chưa có điểm"
                doi_soat.append(dong)
                continue
            vang, trong = [], []
            for stt in sorted(stt_co):
                o = c["diem"].get(stt)
                if o is None:
                    diem_hs.setdefault((pd_, stt), {})[m] = VANG
                    trong.append(stt)
                    continue
                loai, gt, o_ten, goc = o
                if loai == "vang":
                    diem_hs.setdefault((pd_, stt), {})[m] = VANG
                    vang.append(stt)
                elif loai == "loi":
                    kt.append((LOI, f"Ô {o_ten} (mã {c['ma']}, phòng {pm}, STT {stt} – {ten_stt.get(stt)}): giá trị "
                                    f"'{gt}' không phải điểm."))
                    diem_hs.setdefault((pd_, stt), {})[m] = None
                    dong["Lỗi ô"] += 1
                elif not 0 <= gt <= 10:
                    kt.append((LOI, f"Ô {o_ten} (mã {c['ma']}, phòng {pm}, STT {stt} – {ten_stt.get(stt)}): điểm {gt:g} "
                                    "ngoài thang 0 – 10."))
                    diem_hs.setdefault((pd_, stt), {})[m] = None
                    dong["Lỗi ô"] += 1
                else:
                    if abs(gt * 100 - round(gt * 100)) > 1e-6:
                        kt.append((CANH_BAO, f"Ô {o_ten} (mã {c['ma']}, phòng {pm}, STT {stt}): điểm {gt} có hơn 2 chữ số "
                                             "thập phân — kiểm tra lại."))
                    if isinstance(goc, str):
                        kt.append((LUU_Y, f"Ô {o_ten} (mã {c['ma']}): điểm ghi dạng chữ '{goc}' — đã đọc là {gt:g}."))
                    diem_hs.setdefault((pd_, stt), {})[m] = round(gt, 2)
                    dong["Có điểm"] += 1
            thua = sorted(s for s in c["diem"] if s not in stt_co)
            for s in thua:
                loai, gt, o_ten, _ = c["diem"][s]
                kt.append((LOI, f"Ô {o_ten} (mã {c['ma']}, phòng {pm}): có điểm ở STT {s} nhưng phòng chỉ có {si_so} em "
                                f"(STT 1 → {max(stt_co) if stt_co else 0}) — bài thừa / sai STT / sai phòng."))
            dong["Điểm thừa"] = len(thua)
            dong["Vắng"] = len(vang) + len(trong)
            for ds_, cach in ((trong, "ô điểm BỎ TRỐNG (theo quy ước = vắng)"), (vang, "ghi Vắng")):
                if ds_:
                    kt.append((CANH_BAO, f"Phòng {pm} – {m} (mã {c['ma']}): {len(ds_)} em {cach}: "
                                         + "; ".join(f"STT {s} {ten_stt.get(s, '')}" for s in ds_)
                                         + " — đối chiếu biên bản coi thi" + (", tránh sót điểm." if ds_ is trong else ".")))
            vang = vang + trong
            if dong["Có điểm"] == 0 and si_so:
                kt.append((LOI, f"Phòng {pm} – {m} (mã {c['ma']}): không có điểm nào — có thể ghép nhầm mã."))
            dong["Trạng thái"] = ("❌ Lỗi" if thua or dong["Lỗi ô"] or not dong["Có điểm"] else
                                  "⚠️ Có vắng" if vang else "✅ Đủ điểm")
            doi_soat.append(dong)
    # 5) bảng từng học sinh
    phong_da = {v for v in ghep_phong.values() if v}
    hs = ds[ds["_p"].isin(phong_da)].copy()
    mp_nguoc = {v: k for k, v in ghep_phong.items() if v}
    for m in mon:
        hs[m] = [diem_hs.get((p, int(s)) if pd.notna(s) else None, {}).get(m) for p, s in zip(hs["_p"], hs["STT"])]
    ghi = []
    for _, r in hs.iterrows():
        v = [m for m in mon if r[m] == VANG]
        ghi.append(("Vắng " + ", ".join(v)) if v else "")
    hs["Ghi chú"] = ghi
    hs["Phòng"] = hs["_p"].map(lambda p: mp_nguoc.get(p, p))
    if dshs is not None and not dshs.empty:   # thứ tự & mã học sinh theo DSHS (VD vnEdu)
        hs = _theo_dshs(hs, dshs, mon, kt)
    else:
        from exam_tn import khoa_ten_vn
        hs = hs.assign(_k=hs["Họ và tên"].map(khoa_ten_vn)).sort_values(
            ["Lớp", "_k"], key=lambda s: s if s.name == "_k" else s.map(_khoa_lop)).drop(columns="_k").reset_index(drop=True)
    if "Mã HS" in hs.columns and not hs["Mã HS"].map(_gon).ne("").any():
        hs = hs.drop(columns="Mã HS")
    if "Ngày sinh" in hs.columns and not hs["Ngày sinh"].map(_gon).ne("").any():
        hs = hs.drop(columns="Ngày sinh")
    cot = ["Lớp"] + [c for c in ("Mã HS",) if c in hs.columns] + ["Họ và tên"] \
        + [c for c in ("Ngày sinh", "SBD") if c in hs.columns] \
        + ["Phòng", "STT"] + mon + ["Ghi chú"]
    hs = hs[cot].rename(columns={"Mã HS": "Mã học sinh", "STT": "STT phòng"})
    hs["STT phòng"] = pd.to_numeric(hs["STT phòng"], errors="coerce").astype("Int64")
    thu_tu = {LOI: 0, CANH_BAO: 1, LUU_Y: 2}
    kt = sorted(dict.fromkeys(kt), key=lambda x: thu_tu[x[0]])
    return {"hoc_sinh": hs, "doi_soat": pd.DataFrame(doi_soat), "kiem_tra": kt, "mon": mon}


def _khoa_lop(lop):
    m = re.match(r"\s*(\d+)\s*(.*)", str(lop or ""))
    return (int(m.group(1)), m.group(2)) if m else (999, str(lop))


# ---------------------------------------------------------------------
# DSHS toàn trường (VD xuất từ vnEdu: mỗi lớp 1 sheet) — THỨ TỰ & MÃ HỌC SINH cho bảng điểm
# ---------------------------------------------------------------------
def _k_lop(v) -> str:
    return re.sub(r"[\s./\\_-]", "", _gon(v).lower())


def _k_ten(v) -> str:
    return _gon(v).lower()


def doc_dshs(data: bytes, ten: str) -> tuple[pd.DataFrame, list[str]]:
    """Đọc DSHS theo đúng thứ tự trong file (các sheet lớp lần lượt, trong sheet theo dòng).
    Chỉ lấy Lớp · Mã HS · Họ và tên · Ngày sinh. -> (bảng, ghi chú)."""
    xl = doc_excel(data, header=None, sheet_name=None, dtype=object)
    dong, gc, bo_qua = [], [], []
    for sh, df in xl.items():
        dau = None
        for i in range(min(len(df), 25)):
            k = [_bo_dau(_gon(v)).lower() for v in df.iloc[i]]
            if any(x in ("ho va ten", "ho ten") for x in k) and any(x.startswith("lop") for x in k):
                dau = i
                break
        if dau is None:
            bo_qua.append(str(sh))
            continue
        k = [_bo_dau(_gon(v)).lower() for v in df.iloc[dau]]
        c_ten = next(j for j, x in enumerate(k) if x in ("ho va ten", "ho ten"))
        c_lop = next(j for j, x in enumerate(k) if x.startswith("lop"))
        c_ma = next((j for j, x in enumerate(k) if x in ("ma hoc sinh", "ma hs", "ma vnedu", "ma dinh danh", "mshs")), None)
        c_ns = next((j for j, x in enumerate(k) if x.startswith("ngay sinh")), None)
        n0 = len(dong)
        for i in range(dau + 1, len(df)):
            r = df.iloc[i]
            t, lop = _gon(r.iloc[c_ten]), _gon(r.iloc[c_lop])
            if not t or not lop or _khoi(lop) is None:
                continue
            ns = r.iloc[c_ns] if c_ns is not None else ""
            if hasattr(ns, "strftime"):
                ns = ns.strftime("%d/%m/%Y")
            elif re.fullmatch(r"\d{4}-\d{2}-\d{2}( 00:00:00)?", _gon(ns)):
                y_, m_, d_ = _gon(ns)[:10].split("-")
                ns = f"{d_}/{m_}/{y_}"
            dong.append({"Lớp": lop, "Mã HS": _gon(r.iloc[c_ma]) if c_ma is not None else "", "Họ và tên": t,
                         "Ngày sinh": _gon(ns)})
        if len(dong) == n0:
            bo_qua.append(str(sh))
    out = pd.DataFrame(dong, columns=["Lớp", "Mã HS", "Họ và tên", "Ngày sinh"])
    if out.empty:
        raise ValueError("Không tìm thấy học sinh (cần dòng tiêu đề có 'Họ và tên' và 'Lớp').")
    gc.append(f"{len(out)} học sinh · {out['Lớp'].nunique()} lớp"
              + (f" · {int((out['Mã HS'] == '').sum())} em chưa có mã" if (out["Mã HS"] == "").any() else ""))
    trung = out[(out["Mã HS"] != "") & out["Mã HS"].duplicated(keep=False)]
    if len(trung):
        gc.append(f"⚠️ Mã học sinh trùng: {', '.join(sorted(set(trung['Mã HS'])))}")
    return out, gc


def _theo_dshs(hs: pd.DataFrame, dshs: pd.DataFrame, mon: list[str], kt: list) -> pd.DataFrame:
    """Gắn Mã HS + xếp theo thứ tự DSHS; thêm học sinh của lớp có trong DSHS mà không có trong danh sách phòng."""
    d = dshs.reset_index(drop=True)
    theo_ma = {m: i for i, m in enumerate(d["Mã HS"]) if m}
    theo_ten: dict = {}
    for i, (l_, t_) in enumerate(zip(d["Lớp"], d["Họ và tên"])):
        theo_ten.setdefault((_k_lop(l_), _k_ten(t_)), []).append(i)
    vi_tri, da, mo_ho = [], {}, set()
    hs = hs.copy()
    for j, r in hs.iterrows():
        ma = _gon(r.get("Mã HS")) if "Mã HS" in hs.columns else ""
        i = theo_ma.get(ma) if ma else None
        if i is not None and _k_ten(d.at[i, "Họ và tên"]) != _k_ten(r["Họ và tên"]):
            kt.append((CANH_BAO, f"Mã {ma}: danh sách phòng ghi '{r['Họ và tên']}', DSHS ghi '{d.at[i, 'Họ và tên']}'."))
        if i is None:
            ung = theo_ten.get((_k_lop(r["Lớp"]), _k_ten(r["Họ và tên"])), [])
            if len(ung) == 1:
                i = ung[0]
            elif len(ung) > 1:
                mo_ho.update(ung)
                hs.at[j, "Ghi chú"] = ((_gon(hs.at[j, "Ghi chú"]) + " · ") if _gon(hs.at[j, "Ghi chú"]) else "") \
                    + "Trùng tên trong lớp — chưa xác định mã"
                ai = "; ".join(f"mã {d.at[u, 'Mã HS'] or '?'}"
                               + (f", sinh {d.at[u, 'Ngày sinh']}" if "Ngày sinh" in d.columns and d.at[u, "Ngày sinh"] else "")
                               for u in ung)
                kt.append((LOI, f"{r['Họ và tên']} ({r['Lớp']}, phòng {r['Phòng']}, STT {r['STT']}): DSHS có {len(ung)} em "
                                f"cùng tên trong lớp ({ai}) — không xác định được em nào (dùng danh sách phòng có cột Mã HS)."))
            else:
                kt.append((LOI, f"{r['Họ và tên']} ({r['Lớp']}, phòng {r['Phòng']}, STT {r['STT']}): KHÔNG có trong DSHS "
                                "— kiểm tra họ tên / lớp."))
        if i is not None and i in da:
            kt.append((LOI, f"{r['Họ và tên']} ({r['Lớp']}): 2 dòng trong danh sách phòng cùng ứng với 1 học sinh DSHS "
                            f"(phòng {hs.at[da[i], 'Phòng']} và {r['Phòng']})."))
        if i is not None:
            da.setdefault(i, j)
        vi_tri.append(i)
    ten_vt = {(_k_lop(d.at[i, "Lớp"]), _k_ten(d.at[i, "Họ và tên"])): i for i in sorted(mo_ho, reverse=True)}
    hs["_tt"] = [(ten_vt.get((_k_lop(r["Lớp"]), _k_ten(r["Họ và tên"])), len(d) + j) - 0.5 if i is None else i)
                 for j, (i, (_, r)) in enumerate(zip(vi_tri, hs.iterrows()))]
    hs["Mã HS"] = [d.at[i, "Mã HS"] if i is not None else (_gon(hs.at[j, "Mã HS"]) if "Mã HS" in hs.columns else "")
                   for j, i in zip(hs.index, vi_tri)]
    hs["Lớp"] = [d.at[i, "Lớp"] if i is not None else hs.at[j, "Lớp"] for j, i in zip(hs.index, vi_tri)]
    if "Ngày sinh" in d.columns:   # để phân biệt học sinh trùng tên
        hs["Ngày sinh"] = [d.at[i, "Ngày sinh"] if i is not None else "" for i in vi_tri]
    lop_thi = {_k_lop(l_) for l_ in hs["Lớp"]}
    thieu = [i for i in range(len(d)) if i not in da and i not in mo_ho and _k_lop(d.at[i, "Lớp"]) in lop_thi]
    if thieu:
        them = pd.DataFrame([{"Lớp": d.at[i, "Lớp"], "Mã HS": d.at[i, "Mã HS"], "Họ và tên": d.at[i, "Họ và tên"],
                              **({"Ngày sinh": d.at[i, "Ngày sinh"]} if "Ngày sinh" in d.columns else {}),
                              "Ghi chú": "Không có trong danh sách phòng thi", "_tt": i, **{m: None for m in mon}}
                             for i in thieu])
        hs = pd.concat([hs, them], ignore_index=True)
        theo_lop: dict = {}
        for i in thieu:
            theo_lop.setdefault(d.at[i, "Lớp"], []).append(d.at[i, "Họ và tên"])
        for l_, ds_ in theo_lop.items():
            kt.append((CANH_BAO, f"Lớp {l_}: {len(ds_)} em có trong DSHS nhưng KHÔNG có trong danh sách phòng thi (chưa có "
                                 f"điểm): {', '.join(ds_)}."))
    return hs.sort_values("_tt", kind="stable").drop(columns="_tt").reset_index(drop=True)


# ---------------------------------------------------------------------
# Xuất Excel: tổng hợp + mỗi lớp 1 sheet + kiểm tra + đối soát
# ---------------------------------------------------------------------
def xuat_excel(kq: dict, ten_truong: str = "", ky_thi: str = "") -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    mong = Side(style="thin", color="94A3B8")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    nen = PatternFill("solid", fgColor="1E3A5F")
    vang_nen = PatternFill("solid", fgColor="FEF3C7")
    mon = kq["mon"]

    def bang(ws, df, tieu, dong_dau=4, rong=None):
        ws["A1"] = ten_truong
        ws["A1"].font = Font(bold=True, size=11)
        ws["A2"] = tieu
        ws["A2"].font = Font(bold=True, size=13, color="1E3A5F")
        for j, c in enumerate(df.columns, 1):
            o = ws.cell(dong_dau, j, c)
            o.font, o.fill, o.border = Font(bold=True, color="FFFFFF"), nen, vien
            o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(df.itertuples(index=False), dong_dau + 1):
            for j, v in enumerate(r, 1):
                o = ws.cell(i, j, None if (v is None or (isinstance(v, float) and pd.isna(v))) else v)
                o.border = vien
                if df.columns[j - 1] in mon:
                    o.alignment = Alignment(horizontal="center")
                    if isinstance(v, float):
                        o.number_format = "0.0#"
                    elif v == VANG:
                        o.fill = vang_nen
        for j, c in enumerate(df.columns, 1):
            w = (rong or {}).get(c) or max([len(str(c))] + [len(str(x)) for x in df[c].head(300)]) + 2
            ws.column_dimensions[get_column_letter(j)].width = min(max(w, 6), 70)
        ws.freeze_panes = ws.cell(dong_dau + 1, 1)
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0

    hs = kq["hoc_sinh"]
    ws = wb.active
    ws.title = "Tong hop"
    bang(ws, hs, f"BẢNG ĐIỂM THEO MÃ PHÁCH {('— ' + ky_thi) if ky_thi else ''}".strip())
    for lop, g in hs.groupby("Lớp", sort=False):
        w = wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "_", str(lop))[:31] or "Lop")
        g = g.drop(columns=["Lớp"]).reset_index(drop=True)
        g.insert(0, "TT", range(1, len(g) + 1))
        bang(w, g, f"BẢNG ĐIỂM LỚP {lop} {('— ' + ky_thi) if ky_thi else ''}".strip())
    w = wb.create_sheet("Doi soat phong")
    bang(w, kq["doi_soat"], "ĐỐI SOÁT THEO PHÒNG & MÔN")
    w = wb.create_sheet("Kiem tra")
    bang(w, pd.DataFrame(kq["kiem_tra"] or [("✅", "Không có sai sót.")], columns=["Mức", "Nội dung"]),
         "KẾT QUẢ KIỂM TRA SAI SÓT", rong={"Nội dung": 110})
    for r in w.iter_rows(min_row=5, min_col=2, max_col=2):
        for o in r:
            o.alignment = Alignment(wrap_text=True, vertical="top")
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def file_mau_ds_phong() -> bytes:
    df = pd.DataFrame([{"Phòng": "204", "STT": 1, "Họ và tên": "Nguyễn Văn An", "Lớp": "9A1", "SBD": "001"},
                       {"Phòng": "204", "STT": 2, "Họ và tên": "Trần Thị Bình", "Lớp": "9A2", "SBD": "002"},
                       {"Phòng": "205", "STT": 1, "Họ và tên": "Lê Minh Châu", "Lớp": "9A1", "SBD": "025"}])
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="DS_phong")
    return b.getvalue()
