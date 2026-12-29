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
    s = re.sub(r"^(nghệ thuật|nghe thuat)\s*", "nt", s)     # 'Nghệ Thuật 1' = 'NT1'
    s = re.sub(r"^(tin học|tin hoc|tin)\s*", "tin", s)        # 'Tin học 1' = 'Tin 1'
    s = re.sub(r"^(thư viện|thu vien)\s*", "tv", s)
    return re.sub(r"\s+", "", s) if re.match(r"^(nt|tin|tv)", s) else s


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


# khoá môn (so khớp tên môn giữa file mã phách, file điểm và kết quả xếp phòng của app)
_BI_DANH_MON = {"van": "nguvan", "nguvan": "nguvan", "anh": "tienganh", "tienganh": "tienganh",
                "khoahoctunhien": "khtn", "lichsuvadiali": "lsdl", "lichsudiali": "lsdl", "lsvdl": "lsdl",
                "giaoduccongdan": "gdcd", "gdktvpl": "gdktpl", "giaoduckinhtevaphapluat": "gdktpl",
                "li": "vatli", "ly": "vatli", "vatly": "vatli", "hoa": "hoahoc", "sinh": "sinhhoc", "su": "lichsu",
                "dia": "diali", "dialy": "diali", "tin": "tinhoc"}
_TEN_MON_HIEN = {"toan": "Toán", "nguvan": "Ngữ văn", "tienganh": "Tiếng Anh", "vatli": "Vật lí", "hoahoc": "Hóa học",
                 "sinhhoc": "Sinh học", "lichsu": "Lịch sử", "diali": "Địa lí", "khtn": "KHTN", "lsdl": "LSĐL",
                 "gdcd": "GDCD", "gdktpl": "GDKT&PL", "tinhoc": "Tin học", "congnghe": "Công nghệ"}


def khoa_mon(ten) -> str:
    """'Lí' / 'Vật lí' / 'Lý' -> 'vatli' ; 'Văn' / 'Ngữ văn' -> 'nguvan' ; 'GDKTPL' -> 'gdktpl'."""
    import exam_tn as tn
    s = _bo_dau(_gon(ten)).lower()
    s = re.sub(r"^(ma bai|ma phach|ma)\s*(mon)?\s*", "", s).strip()
    s = re.sub(r"^mon\s*", "", s).strip()
    k = re.sub(r"[^a-z0-9]", "", _bo_dau(tn.chuan_mon(s) if s else "").lower())
    return _BI_DANH_MON.get(k, k)


def cac_khoa_mon(tieu_de) -> list[str]:
    """Tiêu đề cột mã phách có thể ghi nhiều môn: 'GDCD/ GDKTPL' -> ['gdcd', 'gdktpl']."""
    return [k for k in (khoa_mon(x) for x in re.split(r"/", _gon(tieu_de))) if k]


def ten_mon_hien(k: str, goc: str = "") -> str:
    return _TEN_MON_HIEN.get(k) or _gon(goc) or k


def _nhan_khoi(o: str) -> str | None:
    """'KHỐI 10' -> '10' ; 'KHỐI THCS' -> 'THCS' ; không phải dòng khối -> None."""
    m = re.search(r"khoi\s*(\d{1,2}|thcs|thpt|th)\b", _bo_dau(o).lower())
    return (m.group(1).upper() if m else None)


def khoi_hop_le(nhan, khoi: int | None) -> bool:
    if nhan is None or (isinstance(nhan, float) and pd.isna(nhan)) or not _gon(nhan) or khoi is None:
        return True
    n = _gon(nhan).upper()
    if n.isdigit():
        return int(n) == khoi
    return {"THCS": range(6, 10), "THPT": range(10, 13), "TH": range(1, 6)}.get(n, range(0, 99)).__contains__(khoi)


def _la_ma(v: str) -> bool:
    return bool(v) and bool(re.fullmatch(r"[\w.\-]{1,12}", v))


def doc_ma_phach(data: bytes, ten: str) -> tuple[pd.DataFrame, list[tuple]]:
    """Đọc MỌI bảng mã phách trong file (Word: mọi bảng; Excel: mọi sheet) rồi gộp theo phòng.
    Tiêu đề có thể 2 dòng (VD 'MÔN /' trên, 'PHÒNG' dưới); dòng 'KHỐI 10' / 'KHỐI THCS' chia nhóm.
    -> (bảng Khối · Phòng · <môn>…, danh sách (mức, nội dung))."""
    cb: list[tuple] = []
    bang = _bang_docx(data) if ten.lower().endswith(".docx") else _bang_excel(data, ten)
    gop: dict = {}     # khoá phòng -> {"Khối", "Phòng", cột môn...}
    cot_ten: dict = {}  # khoá môn (tuple) -> tên cột hiển thị
    nguon: dict = {}
    for so_b, b in enumerate(bang, 1):
        dau = next((i for i, r in enumerate(b) if any("phong" in _bo_dau(c).lower() and len(c) <= 20 for c in r[:2])), None)
        if dau is None:
            continue
        rong = max(len(r) for r in b[max(0, dau - 2):dau + 1])
        tieu0 = [_bo_dau(c).lower().strip(" /") for c in b[dau]]
        c_phong = next(j for j, c in enumerate(tieu0[:2]) if "phong" in c and len(c) <= 20)
        c_khoi = next((j for j, c in enumerate(tieu0[:3]) if c in ("khoi", "khoi lop")), None)   # mẫu chuẩn: cột Khối
        cot_mon = []
        for j in range(0, rong):
            if j in (c_phong, c_khoi) or (j == 0 and c_phong == 1 and c_khoi is None):
                continue
            t = ""
            for i in (dau, dau - 1, dau - 2):   # tiêu đề môn ở dòng 'Phòng' hoặc 1–2 dòng trên (ô gộp)
                if i >= 0 and j < len(b[i]) and b[i][j]:
                    t = b[i][j]
                    break
            if not t or re.search(r"ghi ch|^stt$|^tt$", _bo_dau(t).lower()):
                continue
            k = tuple(cac_khoa_mon(t))
            if not k:
                continue
            cot_ten.setdefault(k, re.sub(r"\s*/\s*", "/", _gon(t)))
            cot_mon.append((j, k))
        if not cot_mon:
            continue
        khoi = None
        for i, r in enumerate(b[dau + 1:], dau + 2):
            o = [c for c in r if c]
            if not o:
                continue
            nk = next((_nhan_khoi(c) for c in o[:2] if _nhan_khoi(c)), None)
            if nk and (len(o) == 1 or not (r[c_phong] if c_phong < len(r) else "")):
                khoi = nk
                continue
            phong = r[c_phong] if c_phong < len(r) else ""
            if c_khoi is not None and c_khoi < len(r) and r[c_khoi]:
                khoi = _nhan_khoi("khoi " + r[c_khoi]) or r[c_khoi].upper()
            ma = {k: (r[j] if j < len(r) else "") for j, k in cot_mon}
            ma = {k: v for k, v in ma.items() if _la_ma(v)}
            if not phong:
                if ma:
                    cb.append((LOI, f"Mã phách (bảng {so_b}) dòng {i}: có mã {', '.join(ma.values())} nhưng KHÔNG ghi phòng."))
                continue
            kp = (khoi or "", chuan_phong(phong))   # cùng phòng nhưng khác khối (khác buổi) -> mã khác nhau
            d = gop.setdefault(kp, {"Khối": khoi, "Phòng": phong})
            for k, v in ma.items():
                cu = d.get(k)
                if cu and chuan_ma(cu) != chuan_ma(v):
                    cb.append((LOI, f"Mã phách: phòng {phong} (khối {khoi}) môn {cot_ten[k]} có 2 mã khác nhau: {cu} ({nguon[(kp, k)]}) "
                                    f"và {v} (bảng {so_b}, dòng {i})."))
                    continue
                d[k] = v
                nguon.setdefault((kp, k), f"bảng {so_b}, dòng {i}")
    if not gop:
        cb.append((LOI, "Không tìm thấy bảng mã phách (cần 1 bảng có cột Phòng và cột mỗi môn, VD Toán · Văn)."))
        return pd.DataFrame(columns=["Khối", "Phòng"]), cb
    df = pd.DataFrame([{"Khối": d["Khối"] or "", "Phòng": d["Phòng"],
                        **{cot_ten[k]: d.get(k, "") for k in cot_ten}} for d in gop.values()])
    return df, cb


def gop_ma_phach(ds_bang: list[pd.DataFrame]) -> tuple[pd.DataFrame, list[tuple]]:
    """Gộp bảng mã phách của nhiều file (VD file Toán – Văn khối 9, 12 + file các môn còn lại)."""
    cb: list[tuple] = []
    gop: dict = {}
    cot: dict = {}
    for df in ds_bang:
        for c in df.columns:
            if c not in ("Khối", "Phòng"):
                cot.setdefault(tuple(cac_khoa_mon(c)), c)
        for _, r in df.iterrows():
            kp = (_gon(r.get("Khối")).upper(), chuan_phong(r["Phòng"]))
            d = gop.setdefault(kp, {"Khối": _gon(r.get("Khối")), "Phòng": _gon(r["Phòng"])})
            for c in df.columns:
                if c in ("Khối", "Phòng") or not _gon(r[c]):
                    continue
                k = tuple(cac_khoa_mon(c))
                if d.get(k) and chuan_ma(d[k]) != chuan_ma(r[c]):
                    cb.append((LOI, f"Mã phách: phòng {r['Phòng']} (khối {d['Khối']}) môn {cot[k]} có 2 mã khác nhau ở 2 file: "
                                    f"{d[k]} và {r[c]}."))
                    continue
                d[k] = _gon(r[c])
    return pd.DataFrame([{"Khối": d["Khối"], "Phòng": d["Phòng"], **{cot[k]: d.get(k, "") for k in cot}}
                         for d in gop.values()]), cb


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
         "SBD": tim(r"sbd", r"so bao danh"), "Mã HS": tim(r"ma hs", r"ma hoc sinh", r"ma dinh danh", r"vnedu"),
         "Môn": tim(r"^mon thi$", r"^mon$", r"^mon"), "Nguồn": tim(r"^nguon")}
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
         dshs: pd.DataFrame | None = None, gan_ma: dict | None = None) -> dict:
    """ma_phach: Khối · Phòng · <môn>… (1 dòng / khối + phòng) ; diem: kết quả doc_file_diem ;
    ds: danh sách phòng DẠNG DÀI — Môn (trống / '*' = mọi môn) · Phòng · STT · Họ và tên · Lớp (· SBD · Mã HS) ;
    ghep_phong: tên phòng mã phách -> tên phòng danh sách ; dshs: DSHS toàn trường (thứ tự & mã).
    -> {"hoc_sinh": bảng điểm từng em, "doi_soat": theo phòng & môn, "kiem_tra": [(mức, nội dung)], "mon": [...]}."""
    kt: list[tuple] = []
    cot_mon = [c for c in ma_phach.columns if c not in ("Khối", "Phòng")]
    khoa_cot = {c: cac_khoa_mon(c) for c in cot_mon}
    # 1) mã phách: mã trùng
    ma_cua: dict = {}
    for _, r in ma_phach.iterrows():
        for c in cot_mon:
            v = _gon(r.get(c))
            if not v:
                continue
            k = chuan_ma(v)
            if k in ma_cua:
                p0, c0, _, k0 = ma_cua[k]
                kt.append((LOI, f"Mã phách: mã {v} dùng cho 2 bài (phòng {p0} khối {k0} – {c0} và phòng {r['Phòng']} khối "
                                f"{_gon(r.get('Khối'))} – {c})."))
                continue
            ma_cua[k] = (_gon(r["Phòng"]), c, v, _gon(r.get("Khối")))
    # 2) file điểm: mã lạ, khác hoa thường, sai môn theo tiêu đề
    moi_khoa = {k for ks in khoa_cot.values() for k in ks}
    sheet_biet = {c["sheet"] for k, c in diem.items() if k in ma_cua}
    bo_sheet: dict = {}
    for k, c in diem.items():
        if k not in ma_cua:
            if c["sheet"] not in sheet_biet:   # cả sheet là môn KHÔNG có trong mã phách -> không xuất điểm
                bo_sheet.setdefault(c["sheet"], []).append(c["ma"])
                continue
            kt.append((LOI, f"File điểm: sheet {c['sheet']} cột {c['cot']} mã {c['ma']} KHÔNG có trong file mã phách — "
                            "điểm cột này chưa ghép (gõ sai mã?)."))
            continue
        p, m, v, _ = ma_cua[k]
        if c["ma"] != v:
            kt.append((LUU_Y, f"Mã {c['ma']} (file điểm) và {v} (mã phách) khác chữ hoa / thường — đã coi là 1 mã "
                              f"(phòng {p}, môn {m})."))
        km_t = khoa_mon(c.get("mon_tieu_de") or "")
        if km_t in moi_khoa and km_t not in khoa_cot[m]:
            kt.append((LOI, f"File điểm: mã {c['ma']} (sheet {c['sheet']}, cột {c['cot']}) nằm dưới tiêu đề "
                            f"'{c['mon_tieu_de']}' nhưng theo mã phách là môn {m} phòng {p} — kiểm tra lại cột."))
    for sh, ms in bo_sheet.items():
        kt.append((CANH_BAO, f"File điểm: bỏ qua sheet {sh} ({len(ms)} mã: {', '.join(ms[:6])}{'…' if len(ms) > 6 else ''}) — "
                             "các mã này không có trong file mã phách nên không xuất điểm."))
    # 3) danh sách phòng (dạng dài)
    ds = ds.copy()
    if "Môn" not in ds.columns:
        ds["Môn"] = ""
    for c in ("SBD", "Mã HS"):
        if c not in ds.columns:
            ds[c] = ""
    ds["_p"] = ds["Phòng"].map(_gon)
    ds["_km"] = ds["Môn"].map(lambda m: khoa_mon(m) if _gon(m) and _gon(m) != "*" else "*")
    ds["_k"] = ds["Lớp"].map(_khoi)
    if "_nhom" in ds.columns and ds["_nhom"].fillna("").ne("").any():
        ds = _chon_cach_in(ds, ma_phach, cot_mon, khoa_cot, diem, ghep_phong, kt)
    ds = ds.drop_duplicates(subset=["_p", "_km", "STT", "Họ và tên", "Lớp"]).reset_index(drop=True)
    for c in ("Nguồn", "Buổi"):
        if c not in ds.columns:
            ds[c] = "File danh sách phòng" if c == "Nguồn" else ""
        ds[c] = ds[c].map(_gon)
    ds["_hang"] = [_hang_nguon(n_, km) for n_, km in zip(ds["Nguồn"], ds["_km"])]
    if ds["STT"].isna().any():
        for p in sorted(set(ds.loc[ds["STT"].isna(), "_p"])):
            kt.append((LOI, f"Danh sách phòng {p}: có học sinh chưa có STT."))
    da_gan: dict = {}
    for pm, pd_ in ghep_phong.items():
        if pd_ and pd_ in da_gan and chuan_phong(da_gan[pd_]) != chuan_phong(pm):
            kt.append((LOI, f"2 phòng mã phách ({da_gan[pd_]} và {pm}) cùng ghép vào phòng {pd_} của danh sách."))
        elif pd_:
            da_gan[pd_] = pm
    # khoá học sinh: mã HS; không có mã thì (lớp, họ tên)
    ma_theo_ten: dict = {}
    for m_, l_, t_ in zip(ds["Mã HS"].map(_gon), ds["Lớp"], ds["Họ và tên"]):
        if m_:
            ma_theo_ten.setdefault((_k_lop(l_), _k_ten(t_)), set()).add(m_)
    ds["_hs"] = [m_ if m_ else ("ma:" + next(iter(ma_theo_ten[(_k_lop(l_), _k_ten(t_))]))
                                if len(ma_theo_ten.get((_k_lop(l_), _k_ten(t_)), ())) == 1
                                else f"t:{_k_lop(l_)}|{_k_ten(t_)}|{sb_}")   # SBD tách 2 em trùng tên
                 for m_, l_, t_, sb_ in zip(ds["Mã HS"].map(_gon), ds["Lớp"], ds["Họ và tên"], ds["SBD"].map(_gon))]
    ds["_hs"] = ds["_hs"].map(lambda x: x if str(x).startswith(("t:", "ma:")) else "ma:" + str(x))
    # 4) ghép từng (khối, phòng) × môn
    diem_hs: dict = {}   # khoá học sinh -> {môn hiển thị: giá trị}
    noi_thi: dict = {}   # khoá học sinh -> [(môn, phòng, stt)]
    thu_tu_mon: list = []
    dung_ds = set()
    doi_soat = []
    bo_qua: dict = {}
    bo_qua_mon: dict = {}
    nghi: dict = {}   # khoá học sinh -> {môn: lý do} — điểm thuộc phòng ❌ (có thể lệch dòng)
    nguon_diem: dict = {}   # (học sinh, môn) -> (điểm, phòng, STT, nguồn, mã) lần ghép đầu
    thieu: list = []   # (học sinh, môn, phòng, khối, STT, mã, lý do, ô) — có tên dự thi nhưng chưa có điểm
    luot_ghep: list = []   # (lớp, tên, SBD, môn, phòng, khối, STT, mã, nguồn) — mọi lượt đã ghép (để tự kiểm tra)
    for _, r in ma_phach.iterrows():
        pm, nhan = _gon(r["Phòng"]), _gon(r.get("Khối"))
        pd_ = ghep_phong.get(pm)
        co_ma = [c for c in cot_mon if _gon(r.get(c))]
        if not co_ma:
            continue
        if not pd_:   # phòng không có trong danh sách nào (VD thi tại lớp — không ghép điểm) -> bỏ qua, báo gộp
            bo_qua.setdefault(nhan or "?", []).append(pm)
            continue
        for c in co_ma:
            v = _gon(r.get(c))
            kd = diem.get(chuan_ma(v))
            alt = khoa_cot[c]
            g = ds[(ds["_p"] == pd_) & (ds["_km"].isin(alt) | (ds["_km"] == "*"))
                   & ds["_k"].map(lambda k: khoi_hop_le(nhan, k))]
            g = g[g["STT"].notna()].sort_values("STT")
            dung_ds.update(g.index)
            if g["Nguồn"].nunique() > 1:   # cùng (khối, phòng, môn) có ở nhiều nguồn -> dùng danh sách RIÊNG của môn
                tom = {n_: len(x) for n_, x in g.groupby("Nguồn", sort=False)}

                def _hop(x):   # nguồn KHỚP file điểm trước (mọi STT có điểm đều có học sinh, STT cuối trùng), rồi ưu tiên
                    co = set(x["STT"].astype(int))
                    sd = set(kd["diem"]) if kd and kd["diem"] else set()
                    return (not sd <= co, not (sd and max(sd) == max(co)), int(x["_hang"].min()))
                tot = min(((n_, _hop(x)) for n_, x in g.groupby("Nguồn", sort=False)), key=lambda t: t[1])[0]
                g = g[g["Nguồn"] == tot]
                so_bai = f" · file điểm: {len(kd['diem'])} bài, STT tối đa {max(kd['diem'])}" if kd and kd["diem"] else ""
                kt.append((CANH_BAO, f"Phòng {pm} khối {nhan} – {c}: có {len(tom)} danh sách ("
                                     + "; ".join(f"{n_}: {x} em" for n_, x in tom.items())
                                     + f"){so_bai} → dùng danh sách {tot} ({len(g)} em, khớp file điểm nhất). Nếu sai: bỏ chọn nguồn kia ở bước ①."))
            if g["Buổi"].nunique() > 1:
                kt.append((LOI, f"Phòng {pm} khối {nhan} – {c} (mã {v}): nguồn {g['Nguồn'].iloc[0]} có {g['Buổi'].nunique()} "
                                "buổi thi môn này cùng phòng (" + "; ".join(f"{b_ or '?'}: {len(x)} em" for b_, x in g.groupby("Buổi"))
                                + ") nhưng mã phách chỉ có 1 mã — không biết điểm thuộc buổi nào. Tách mã phách theo buổi "
                                "hoặc dùng file danh sách phòng."))
                doi_soat.append({"Khối": nhan, "Phòng": pm, "Môn": c, "Mã phách": v, "Sĩ số": len(g),
                                 "Trạng thái": "❌ Nhiều buổi"})
                continue
            trung = g[g.duplicated("STT", keep=False)]
            if len(trung):
                for s_, x in trung.groupby("STT"):
                    kt.append((LOI, f"Danh sách phòng {pd_} khối {nhan} – {c} ({x['Nguồn'].iloc[0]}): STT {s_} có {len(x)} "
                                    f"học sinh ({', '.join(x['Họ và tên'])}) — danh sách bị trùng STT."))
                doi_soat.append({"Khối": nhan, "Phòng": pm, "Môn": c, "Mã phách": v, "Sĩ số": len(g),
                                 "Trạng thái": "❌ Trùng STT"})
                continue
            dong = {"Khối": nhan, "Phòng": pm, "Môn": c, "Mã phách": v, "Sĩ số": len(g), "Có điểm": 0, "Vắng": 0,
                    "Điểm thừa": 0, "Lỗi ô": 0, "Trạng thái": ""}
            if g.empty:
                khac_khoi = ds[(ds["_p"] == pd_) & (ds["_km"].isin(alt) | (ds["_km"] == "*"))]
                if len(khac_khoi):   # có danh sách môn này nhưng KHÁC khối -> sai phòng / buổi
                    kt.append((LOI, f"Phòng {pm} khối {nhan} – {c} (mã {v}): danh sách phòng {pd_} môn này chỉ có học sinh "
                                    f"khối {', '.join(map(str, sorted(set(khac_khoi['_k'].dropna().astype(int)))))} — kiểm "
                                    "tra danh sách / ghép phòng."))
                    dong["Trạng thái"] = "❌ Sai khối"
                elif kd is not None and kd["diem"]:   # không có danh sách môn này (VD thi tại lớp) -> bỏ qua
                    bo_qua_mon.setdefault((pm, nhan), []).append(c)
                    dong["Trạng thái"] = "⏭️ Bỏ qua (không có danh sách)"
                else:
                    dong["Trạng thái"] = "— Chưa có điểm & danh sách"
                doi_soat.append(dong)
                continue
            if kd is None:
                kt.append((LOI, f"File điểm: chưa có cột mã {v} (phòng {pm} khối {nhan}, môn {c}, {len(g)} em) — cả phòng "
                                "chưa có điểm môn này."))
                for _, h in g.iterrows():
                    mh = ten_mon_hien(h["_km"], c) if h["_km"] != "*" else ten_mon_hien(alt[0] if len(alt) == 1 else "", c)
                    thieu.append((h["_hs"], mh, pm, nhan, int(h["STT"]), v, "File điểm CHƯA CÓ cột mã này", ""))
                dong["Trạng thái"] = "❌ Chưa có điểm"
                doi_soat.append(dong)
                continue
            stt_co = set(g["STT"].astype(int))
            ten_stt = dict(zip(g["STT"].astype(int), g["Họ và tên"]))
            vang, trong, luot = [], [], []
            for _, h in g.iterrows():
                stt = int(h["STT"])
                mh = ten_mon_hien(h["_km"], c) if h["_km"] != "*" else ten_mon_hien(alt[0] if len(alt) == 1 else "", c)
                if mh not in thu_tu_mon:
                    thu_tu_mon.append(mh)
                noi_thi.setdefault(h["_hs"], []).append((mh, pm, stt))
                luot.append((h["_hs"], mh))
                luot_ghep.append((_k_lop(h["Lớp"]), _k_ten(h["Họ và tên"]), _gon(h.get("SBD")), mh, pm, nhan, stt,
                                  kd["ma"], _gon(h.get("Nguồn"))))
                o = kd["diem"].get(stt)
                if o is None:
                    gt_ = VANG
                    trong.append(stt)
                    thieu.append((h["_hs"], mh, pm, nhan, stt, kd["ma"], "Ô điểm BỎ TRỐNG", ""))
                else:
                    loai, gt, o_ten, goc = o
                    if loai == "vang":
                        gt_ = VANG
                        vang.append(stt)
                        thieu.append((h["_hs"], mh, pm, nhan, stt, kd["ma"], "Ghi Vắng", f"{kd['sheet']} {o_ten}"))
                    elif loai == "loi" or not 0 <= gt <= 10:
                        kt.append((LOI, f"Sheet {kd['sheet']} ô {o_ten} (mã {kd['ma']}, phòng {pm}, STT {stt} – "
                                        f"{ten_stt.get(stt)}): '{goc}' " + ("không phải điểm." if loai == "loi" else
                                                                           "ngoài thang 0 – 10.")))
                        gt_ = None
                        dong["Lỗi ô"] += 1
                        thieu.append((h["_hs"], mh, pm, nhan, stt, kd["ma"],
                                      "Điểm KHÔNG HỢP LỆ: " + str(goc), f"{kd['sheet']} {o_ten}"))
                    else:
                        if abs(gt * 100 - round(gt * 100)) > 1e-6:
                            kt.append((CANH_BAO, f"Sheet {kd['sheet']} ô {o_ten} (mã {kd['ma']}): điểm {gt} có hơn 2 chữ số "
                                                 "thập phân — kiểm tra lại."))
                        if isinstance(goc, str):
                            kt.append((LUU_Y, f"Sheet {kd['sheet']} ô {o_ten} (mã {kd['ma']}): điểm ghi dạng chữ '{goc}' — "
                                              f"đã đọc là {gt:g}."))
                        gt_ = round(gt, 2)
                        dong["Có điểm"] += 1
                cu = diem_hs.setdefault(h["_hs"], {}).get(mh)
                nay = (gt_, pm, stt, _gon(h.get("Nguồn")), kd["ma"])
                if cu is not None and (cu != gt_ or (pm, stt) != nguon_diem.get((h["_hs"], mh), nay)[1:3]):
                    t_ = nguon_diem.get((h["_hs"], mh))
                    ta = lambda x: f"{x[0]} (phòng {x[1]}, STT {x[2]}, mã {x[4]}, nguồn {x[3]})"   # noqa: E731
                    kt.append((LOI, f"{h['Họ và tên']} ({h['Lớp']}): môn {mh} có tên ở 2 danh sách phòng — điểm "
                                    + (f"{ta(t_)} và " if t_ else f"{cu} và ") + ta(nay)
                                    + ". Đối chiếu biên bản / danh sách đã in xem em thi ở phòng nào; bỏ chọn nguồn sai ở "
                                      "bước ① hoặc tải file danh sách phòng đúng."))
                diem_hs[h["_hs"]][mh] = gt_
                nguon_diem.setdefault((h["_hs"], mh), nay)
            thua = sorted(s_ for s_ in kd["diem"] if s_ not in stt_co)
            if thua:
                goi_y = ""
                d0 = min(kd["diem"])
                if d0 > 1:   # điểm bắt đầu từ STT > 1: có thể thi CHUNG PHÒNG với môn khác (môn kia đứng trước)
                    for c2 in cot_mon:
                        v2 = _gon(r.get(c2))
                        kd2 = diem.get(chuan_ma(v2)) if v2 and c2 != c else None
                        if kd2 and kd2["diem"] and max(kd2["diem"]) == d0 - 1:
                            goi_y = (f" Điểm môn này bắt đầu từ STT {d0} — có thể thi CHUNG PHÒNG với {c2} (mã {kd2['ma']}, "
                                     f"STT 1–{d0 - 1}) nhưng danh sách {c2} phòng {pd_} không có trong nguồn "
                                     f"{g['Nguồn'].iloc[0]} → chọn thêm / đổi nguồn ở bước ① (VD 📋 File tổng hợp).")
                            break
                kt.append((LOI, f"Sheet {kd['sheet']} mã {kd['ma']} (phòng {pm} khối {nhan}, {c}): có điểm ở STT "
                                f"{', '.join(map(str, thua[:12]))}{'…' if len(thua) > 12 else ''} ({len(thua)} bài, ô "
                                f"{kd['diem'][thua[0]][2]}…) nhưng danh sách ({g['Nguồn'].iloc[0]}) chỉ có STT "
                                f"{min(stt_co)}…{max(stt_co)} ({len(stt_co)} em) — bài thừa / sai STT / sai phòng." + goi_y))
            dong["Điểm thừa"], dong["Vắng"] = len(thua), len(vang) + len(trong)
            if "suy ra" in str(g["Nguồn"].iloc[0]) and (thua or (trong and max(trong) > max(kd["diem"], default=0))):
                cuoi = [s_ for s_ in trong if s_ > max(kd["diem"], default=0)]
                kt.append((LOI, f"Phòng {pm} khối {nhan} – {c} (mã {kd['ma']}): STT suy ra từ file tổng hợp có {len(g)} em "
                                f"nhưng file điểm có bài đến STT {max(kd['diem'], default=0)}"
                                + (f" (thiếu bài STT {', '.join(map(str, cuoi))} ở cuối)" if cuoi else "")
                                + " — file tổng hợp KHÁC danh sách đã in (xếp lại phòng / thêm bớt học sinh?) → điểm phòng "
                                  "này có thể lệch dòng. Dùng danh sách phòng đã in (có STT)."))
                dong["Trạng thái"] = "❌ Lệch sĩ số"
            for ds_, cach in ((trong, "ô điểm BỎ TRỐNG (theo quy ước = vắng)"), (vang, "ghi Vắng")):
                if ds_:
                    kt.append((CANH_BAO, f"Phòng {pm} – {c} (mã {kd['ma']}): {len(ds_)} em {cach}: "
                                         + "; ".join(f"STT {s_} {ten_stt.get(s_, '')}" for s_ in ds_)
                                         + " — đối chiếu biên bản coi thi" + (", tránh sót điểm." if ds_ is trong else ".")))
            if dong["Có điểm"] == 0:
                kt.append((LOI, f"Phòng {pm} – {c} (mã {kd['ma']}): không có điểm nào — có thể ghép nhầm mã."))
            if not dong["Trạng thái"]:
                dong["Trạng thái"] = ("❌ Lỗi" if thua or dong["Lỗi ô"] or not dong["Có điểm"] else
                                      "⚠️ Có vắng" if dong["Vắng"] else "✅ Đủ điểm")
            if dong["Trạng thái"].startswith("❌"):
                ds.loc[g.index, "Kiểm tra"] = f"{dong['Trạng thái']} ({c}, mã {kd['ma']})"
            if dong["Trạng thái"].startswith("❌") and (thua or dong["Trạng thái"] != "❌ Lỗi"):
                for x in luot:   # cả phòng có thể lệch dòng -> đánh dấu điểm CHƯA CHẮC
                    nghi.setdefault(x[0], {})[x[1]] = f"{pm}: {dong['Trạng thái'][2:].lower()}"
            doi_soat.append(dong)
    for nhan_, ps in bo_qua.items():
        kt.append((CANH_BAO, f"Bỏ qua {len(ps)} phòng khối {nhan_} trong file mã phách vì KHÔNG có trong danh sách phòng thi "
                             f"đã chọn (VD phòng thi tại lớp — không ghép điểm): {', '.join(ps)}. Nếu phòng nào cần ghép: "
                             "chọn phòng tương ứng ở bước ③ hoặc thêm nguồn danh sách ở bước ①."))
    if bo_qua_mon:
        kt.append((CANH_BAO, f"Bỏ qua {sum(map(len, bo_qua_mon.values()))} bài ở {len(bo_qua_mon)} phòng: file điểm có điểm "
                             "nhưng danh sách phòng đã chọn KHÔNG có học sinh thi môn đó (VD môn thi tại lớp — không ghép "
                             "điểm): " + "; ".join(f"{p_} (khối {k_}): {', '.join(ms)}" for (p_, k_), ms in bo_qua_mon.items())
                             + "."))
    chua_dung = ds[~ds.index.isin(dung_ds)]
    for (p, km), g in chua_dung.groupby(["_p", "_km"]):
        kt.append((CANH_BAO, f"Danh sách phòng {p}" + (f" môn {ten_mon_hien(km, km)}" if km != "*" else "")
                             + f" ({len(g)} em) không ứng với mã phách nào — chưa ghép điểm."))
    # 5) bảng từng học sinh
    dong_hs = []
    for k, ds_mon in diem_hs.items():
        g = ds[ds["_hs"] == k].iloc[0]
        nt = noi_thi.get(k, [])
        dong_hs.append({"Lớp": g["Lớp"], "Họ và tên": g["Họ và tên"], "Mã HS": _gon(g["Mã HS"]) if not k.startswith("t:")
                        else "", "SBD": next((_gon(x) for x in ds.loc[ds["_hs"] == k, "SBD"] if _gon(x)), ""),
                        "_nt": nt, "_nghi": nghi.get(k, {}), **ds_mon})
    hs = pd.DataFrame(dong_hs)
    if hs.empty:
        return {"hoc_sinh": pd.DataFrame(columns=["Lớp", "Họ và tên"] + thu_tu_mon + ["Ghi chú"]),
                "doi_soat": pd.DataFrame(doi_soat), "kiem_tra": _sap_kt(kt), "mon": thu_tu_mon}
    hs["Mã HS"] = hs["Mã HS"].map(lambda x: x[3:] if str(x).startswith("ma:") else x)
    mon = [m for m in thu_tu_mon if m in hs.columns]
    mot_cho = all(len({(p, s_) for _, p, s_ in nt}) <= 1 for nt in hs["_nt"])
    hs["Phòng"] = [" · ".join(dict.fromkeys(p for _, p, _ in nt)) for nt in hs["_nt"]]
    hs["STT"] = [(str(nt[0][2]) if mot_cho and nt else "; ".join(f"{m}: {p}/{s_}" for m, p, s_ in nt)) for nt in hs["_nt"]]
    hs["Ghi chú"] = [" · ".join(x for x in (
        ("Vắng " + ", ".join(m for m in mon if r.get(m) == VANG)) if any(r.get(m) == VANG for m in mon) else "",
        ("⚠ CHƯA CHẮC " + "; ".join(f"{m} ({ly})" for m, ly in r["_nghi"].items())) if r["_nghi"] else "") if x)
        for _, r in hs.iterrows()]
    hs = hs.drop(columns="_nt")
    if dshs is not None and not dshs.empty:   # thứ tự & mã học sinh theo DSHS (VD vnEdu)
        hs = _theo_dshs(hs, dshs, mon, kt, gan_ma)
    else:
        from exam_tn import khoa_ten_vn
        hs = hs.assign(_k=hs["Họ và tên"].map(khoa_ten_vn)).sort_values(
            ["Lớp", "_k"], key=lambda s: s if s.name == "_k" else s.map(_khoa_lop)).drop(columns="_k").reset_index(drop=True)
    if "Mã HS" in hs.columns and not hs["Mã HS"].map(_gon).ne("").any():
        hs = hs.drop(columns="Mã HS")
    if "Ngày sinh" in hs.columns and not hs["Ngày sinh"].map(_gon).ne("").any():
        hs = hs.drop(columns="Ngày sinh")
    if "SBD" in hs.columns and not hs["SBD"].map(_gon).ne("").any():
        hs = hs.drop(columns="SBD")
    cot = ["Lớp"] + [c for c in ("Mã HS",) if c in hs.columns] + ["Họ và tên"] \
        + [c for c in ("Ngày sinh", "SBD") if c in hs.columns] + ["Phòng", "STT"] + mon + ["Ghi chú"]
    hs["_nghi"] = hs["_nghi"].map(lambda x: x if isinstance(x, dict) else {})
    hs = hs[cot + ["_nghi"]].rename(columns={"Mã HS": "Mã học sinh", "STT": "STT phòng" if mot_cho else "Phòng / STT theo môn"})
    if mot_cho:
        hs["STT phòng"] = pd.to_numeric(hs["STT phòng"], errors="coerce").astype("Int64")
    thong_tin = {k: ds[ds["_hs"] == k].iloc[0] for k in {x[0] for x in thieu}}
    ma_dshs: dict = {}
    if dshs is not None and not dshs.empty:
        for l_, t_, m_, ns_ in zip(dshs["Lớp"], dshs["Họ và tên"], dshs["Mã HS"],
                                   dshs.get("Ngày sinh", pd.Series([""] * len(dshs)))):
            ma_dshs.setdefault((_k_lop(l_), _k_ten(t_)), []).append((m_, ns_))
    dong_t = []
    for k, mh, pm, nhan, stt, ma, ly, o_ in thieu:
        r = thong_tin[k]
        m_ = _gon(r.get("Mã HS"))
        ung = ma_dshs.get((_k_lop(r["Lớp"]), _k_ten(r["Họ và tên"])), [])
        ma_, ns_ = (m_, "") if m_ else (ung[0] if len(ung) == 1 else ("", ""))
        dong_t.append({"Lớp": r["Lớp"], "Mã học sinh": ma_, "Họ và tên": r["Họ và tên"], "Ngày sinh": ns_,
                       "SBD": _gon(r.get("SBD")), "Môn": mh, "Khối": nhan, "Phòng": pm, "STT": stt, "Mã phách": ma,
                       "Lý do": ly, "Ô trong file điểm": o_})
    thieu_df = pd.DataFrame(dong_t, columns=["Lớp", "Mã học sinh", "Họ và tên", "Ngày sinh", "SBD", "Môn", "Khối", "Phòng",
                                             "STT", "Mã phách", "Lý do", "Ô trong file điểm"])
    if not thieu_df.empty:
        thieu_df = thieu_df.sort_values(["Lớp", "Họ và tên", "Môn"], key=lambda x: x.map(_khoa_lop) if x.name == "Lớp"
                                        else x.map(str)).reset_index(drop=True)
    return {"hoc_sinh": hs, "doi_soat": pd.DataFrame(doi_soat), "kiem_tra": _sap_kt(kt), "mon": mon, "ds": ds,
            "thieu": thieu_df, "luot": luot_ghep}


def ds_tu_mon_lua_chon(kq: dict) -> pd.DataFrame:
    """Danh sách phòng môn lựa chọn với STT ĐÚNG NHƯ TRANG IN (exam_lop.trang_in_lc): mỗi trang = (khối, phòng, ngày,
    các môn của dòng phòng). Các môn thi CÙNG phòng, cùng ngày, cùng ca (in chung hay riêng trang) được đánh dấu nhóm:
    giáo viên có thể đánh STT riêng từng môn hoặc chung 1 trang -> lưu cả 3 cách, ghép() chọn cách khớp file điểm."""
    ph, hs = kq["phong"], kq["hoc_sinh"]
    dong, da = [], set()
    for _, p in ph.iterrows():
        mons_ = [m.strip() for m in str(p["Môn"]).split(" + ")]
        h_ = hs[(hs["Khối"] == p["Khối"]) & (hs["Môn"].isin(mons_)) & (hs["Phòng"] == p["Phòng"])
                & (hs["Ngày"] == p["Ngày"])]
        khoa = (p["Khối"], p["Phòng"], p["Ngày"], tuple(mons_))
        if khoa in da:   # nhiều dòng phòng ra cùng 1 trang in
            continue
        da.add(khoa)
        for stt, (_, h) in enumerate(h_.iterrows(), 1):
            dong.append({"Môn": h["Môn"], "Phòng": h["Phòng"], "STT": stt, "Họ và tên": h["Họ và tên"], "Lớp": h["Lớp"],
                         "SBD": h.get("SBD", ""), "Mã HS": h.get("Mã HS", ""), "Nguồn": "Môn lựa chọn",
                         "Buổi": " ".join(_gon(x) for x in (p.get("Ngày"), h.get("Ca")) if _gon(x))
                                 + f" · trang {p['Phòng']} — " + " + ".join(mons_),
                         "_g": (p["Khối"], p["Phòng"], _gon(p.get("Ngày")), _gon(h.get("Ca"))), "_tt": len(dong)})
    out = pd.DataFrame(dong)
    if out.empty:
        return out
    out["_nhom"], out["_stt_chung"], out["_stt_nguoc"] = "", None, None
    for gk, g in out.groupby("_g", sort=False):
        mon_co = sorted(g["Môn"].unique(), key=str)   # app in chung trang: từng môn liền nhau theo tên môn
        if len(mon_co) < 2:
            continue
        nh = f"{gk[0]}|{gk[1]}|{gk[2]}|{gk[3] or ' + '.join(mon_co)}"
        rieng, chung, nguoc = {}, {}, {}
        for m in mon_co:
            for i_, idx in enumerate(g[g["Môn"] == m].sort_values("_tt").index, 1):
                rieng[idx] = i_
        for thu_tu, dich in ((mon_co, chung), (mon_co[::-1], nguoc)):
            n_ = 0
            for m in thu_tu:
                for idx in g[g["Môn"] == m].sort_values("_tt").index:
                    n_ += 1
                    dich[idx] = n_
        out.loc[g.index, "_nhom"] = nh
        out.loc[g.index, "_stt_goc"] = g["STT"]
        out.loc[g.index, "STT"] = [rieng[i] for i in g.index]
        out.loc[g.index, "_stt_chung"] = [chung[i] for i in g.index]
        out.loc[g.index, "_stt_nguoc"] = [nguoc[i] for i in g.index]
    return out.drop(columns=["_g", "_tt"])


def doc_tong_hop_phong(data: bytes, ten: str = "") -> tuple[pd.DataFrame, list[tuple]]:
    """File 📋 Tổng hợp SBD & phòng thi (xuất từ app): mỗi em 1 dòng, mỗi cột = 1 buổi thi ('Môn\nngày\ngiờ'), ô = phòng.
    KHÔNG có STT trong phòng -> suy ra như danh sách in của app: mỗi (khối, phòng, ngày, giờ) 1 danh sách; 2 môn thi
    cùng giờ chung phòng in chung 1 trang (từng môn liền nhau theo tên môn); trong mỗi môn theo SBD.
    -> (danh sách dạng dài Môn · Phòng · STT · Họ và tên · Lớp · SBD · Nguồn · Buổi, cảnh báo)."""
    cb: list[tuple] = []
    xl = doc_excel(data, header=None, sheet_name=None, dtype=object)
    sh = next((k for k in xl if _bo_dau(str(k)).lower().startswith("toan")), next(iter(xl)))
    raw = xl[sh]
    dau = next((i for i in range(min(15, len(raw))) if any(_bo_dau(_gon(v)).lower() == "sbd" for v in raw.iloc[i])), None)
    if dau is None:
        raise ValueError("Không thấy dòng tiêu đề có cột SBD trong file tổng hợp.")
    tieu = [str(v) if not (isinstance(v, float) and pd.isna(v)) else "" for v in raw.iloc[dau]]
    k_ = [_bo_dau(_gon(t)).lower() for t in tieu]
    c_sbd = k_.index("sbd")
    c_ten = next(j for j, t in enumerate(k_) if t in ("ho va ten", "ho ten"))
    c_lop = next(j for j, t in enumerate(k_) if t.startswith("lop"))
    cot = []
    for j, t in enumerate(tieu):
        if j in (c_sbd, c_ten, c_lop) or not t.strip() or k_[j] in ("stt", "khoi", "tt"):
            continue
        p_ = [x.strip() for x in re.split(r"\n", t) if x.strip()]
        cot.append((j, p_[0], p_[1] if len(p_) > 1 else "", p_[2] if len(p_) > 2 else ""))
    dong = []
    for _, r in raw.iloc[dau + 1:].iterrows():
        t, lop, sbd = _gon(r.iloc[c_ten]), _gon(r.iloc[c_lop]), _gon(r.iloc[c_sbd])
        if not t or _khoi(lop) is None:
            continue
        for j, m, ng, gio in cot:
            ph = _gon(r.iloc[j])
            if ph and not re.fullmatch(r"[/\-—–\s]+", ph):
                dong.append({"Môn": m, "Phòng": ph, "Họ và tên": t, "Lớp": lop, "SBD": sbd, "Ngày": ng, "Giờ": gio,
                             "_k": _khoi(lop)})
    L = pd.DataFrame(dong)
    if L.empty:
        raise ValueError("File tổng hợp không có học sinh nào có phòng thi.")
    out = []
    for (k, ph, ng, gio), g in L.groupby(["_k", "Phòng", "Ngày", "Giờ"], sort=False):
        mons = sorted(g["Môn"].unique(), key=str)
        nhom = f"{k}|{ph}|{ng}|{gio}" if len(mons) > 1 else ""
        # 2+ môn cùng giờ cùng phòng: app có thể in RIÊNG từng môn hoặc CHUNG 1 trang -> lưu cả 3 cách, ghép() chọn
        # cách khớp với file điểm
        rieng, chung, nguoc = {}, {}, {}
        for m in mons:
            for stt, i in enumerate(g[g["Môn"] == m].sort_values("SBD", key=lambda x: x.map(str)).index, 1):
                rieng[i] = stt
        for thu_tu, dich in ((mons, chung), (mons[::-1], nguoc)):
            n_ = 0
            for m in thu_tu:
                for i in g[g["Môn"] == m].sort_values("SBD", key=lambda x: x.map(str)).index:
                    n_ += 1
                    dich[i] = n_
        for i, h in g.iterrows():
            out.append({"Môn": h["Môn"], "Phòng": ph, "STT": rieng[i], "Họ và tên": h["Họ và tên"], "Lớp": h["Lớp"],
                        "SBD": h["SBD"], "Mã HS": "", "Nguồn": "File tổng hợp (STT suy ra)", "Buổi": f"{ng} {gio}",
                        "_nhom": nhom, "_stt_chung": chung.get(i), "_stt_nguoc": nguoc.get(i)})
    out = pd.DataFrame(out)
    # 1 môn cùng phòng cùng khối ở 2 giờ khác nhau trong 1 ngày -> app in chung 1 trang, không suy được STT
    x = L.groupby(["_k", "Phòng", "Ngày", "Môn"])["Giờ"].nunique()
    for (k, ph, ng, m), n in x[x > 1].items():
        cb.append((LOI, f"File tổng hợp: phòng {ph} khối {k} môn {m} ngày {ng} có {n} giờ thi — không suy ra được STT "
                        "như danh sách in; dùng danh sách phòng có STT."))
    cb.append((LUU_Y, f"File tổng hợp: {L['SBD'].nunique()} học sinh · {len(out)} lượt thi · STT trong phòng do app SUY "
                      "RA theo SBD (như danh sách in) — phòng nào sĩ số khác số bài trong file điểm sẽ báo ❌."))
    return out, cb


def _chon_cach_in(ds, ma_phach, cot_mon, khoa_cot, diem, ghep_phong, kt) -> pd.DataFrame:
    """Nhóm 2+ môn cùng giờ cùng phòng (file tổng hợp): thử in RIÊNG / CHUNG (2 thứ tự môn), giữ cách mà mọi STT có điểm
    trong file điểm đều có học sinh (và STT cuối khớp nhất)."""
    ds = ds.copy()
    nguoc_phong: dict = {}
    for pm, pd_ in ghep_phong.items():
        if pd_:
            nguoc_phong.setdefault(pd_, []).append(pm)
    for nh, g in ds[ds["_nhom"].fillna("") != ""].groupby("_nhom"):
        k = int(g["_k"].iloc[0]) if pd.notna(g["_k"].iloc[0]) else None
        p_ds = g["_p"].iloc[0]
        ma_mon: dict = {}
        for _, r in ma_phach[ma_phach["Phòng"].map(_gon).isin(nguoc_phong.get(p_ds, []))].iterrows():
            if not khoi_hop_le(r.get("Khối"), k):
                continue
            for c in cot_mon:
                v = _gon(r.get(c))
                if v and chuan_ma(v) in diem:
                    for km in khoa_cot[c]:
                        ma_mon[km] = diem[chuan_ma(v)]
        # quy tắc: 2+ môn thi chung 1 phòng -> STT THEO PHÒNG (1 danh sách liền nhau). Chỉ khi file điểm không khớp
        # cách đó mới thử STT riêng từng môn (báo cảnh báo).
        thu = (("theo phòng (chung 1 danh sách)", "_stt_chung"), ("theo phòng (thứ tự môn ngược)", "_stt_nguoc"),
               ("riêng từng môn", "STT"))
        hop_le = []
        for cach, cot in thu:
            hop, khop_cuoi = True, 0
            for km, x in g.groupby("_km"):
                kd = ma_mon.get(km)
                if kd is None or not kd["diem"]:
                    continue
                co = set(x[cot].astype(int))
                if not set(kd["diem"]) <= co:
                    hop = False
                    break
                khop_cuoi += int(max(kd["diem"]) == max(co))
            if hop:
                hop_le.append((cach, cot, khop_cuoi))
        ten = (f"phòng {p_ds} khối {k} — trang in {nh.split('|')[2]}" if nh.endswith("|in") else
               f"phòng {p_ds} khối {k} ngày {nh.split('|')[2]} ({', '.join(dict.fromkeys(g['Môn']))})")
        if not hop_le:
            kt.append((LOI, f"{g['Nguồn'].iloc[0]} — {ten}: thi chung phòng nhưng STT trong file điểm không khớp cả cách "
                            "theo phòng lẫn riêng từng môn → danh sách khác bản đã in."))
            continue
        tot = max(x[2] for x in hop_le)
        cach, cot, _ = next(x for x in hop_le if x[2] == tot)   # ưu tiên theo phòng
        ds.loc[g.index, "STT"] = g[cot].astype(int).values
        ds.loc[g.index, "Buổi"] = g["Buổi"] + f" · STT {cach}"
        if cot == "STT":
            kt.append((CANH_BAO, f"{g['Nguồn'].iloc[0]} — {ten}: {len(set(g['Môn']))} môn thi chung phòng nhưng file điểm "
                                 "đánh STT RIÊNG từng môn (mỗi môn bắt đầu từ 1), không theo phòng → app ghép theo STT riêng. "
                                 "Kiểm tra lại: 2 môn có thật thi chung phòng không / giáo viên đánh STT thế nào."))
        else:
            kt.append((LUU_Y, f"{g['Nguồn'].iloc[0]} — {ten}: {len(set(g['Môn']))} môn thi chung phòng → STT {cach}."))
    return ds


def doc_danh_sach_in(data: bytes, ten: str = "") -> tuple[pd.DataFrame, list[tuple]]:
    """File DANH SÁCH PHÒNG ĐÃ IN (xuất từ app: mỗi phòng 1 sheet — 'PHÒNG 107 — Sinh học + Địa lí'; bảng STT · SBD ·
    Họ và tên · Lớp · mỗi môn 2 cột M.đề / Ký tên). STT lấy ĐÚNG như bản in. Trang gộp nhiều môn: ô của môn em KHÔNG
    thi được tô xám (hoặc ghi //////) -> biết em thi môn nào.
    -> (danh sách dạng dài Môn · Phòng · STT · SBD · Họ và tên · Lớp · Nguồn · Buổi, cảnh báo)."""
    import openpyxl
    cb: list[tuple] = []
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    dong = []
    for ws in wb.worksheets:
        g = [[c for c in r] for r in ws.iter_rows()]
        i_td = next((i for i, r in enumerate(g[:8]) for c in r[:3]
                     if isinstance(c.value, str) and _bo_dau(c.value).upper().strip().startswith("PHONG ")), None)
        i_h = next((i for i, r in enumerate(g[:12]) if r and _bo_dau(_gon(r[0].value)).lower() == "stt"), None)
        if i_td is None or i_h is None:
            continue
        td = next(_gon(c.value) for c in g[i_td][:3] if isinstance(c.value, str) and _gon(c.value))
        phong = re.split(r"\s+[—–-]\s+", re.sub(r"^ph[oò]ng\s+", "", td, flags=re.I), maxsplit=1)[0].strip(" *-")
        hd = [_gon(c.value) for c in g[i_h]]
        duoi = [_bo_dau(_gon(c.value)).lower() for c in g[i_h + 1]] if i_h + 1 < len(g) else []
        k_ = [_bo_dau(x).lower() for x in hd]
        c_sbd = next((j for j, x in enumerate(k_) if x == "sbd"), 1)
        c_ten = next((j for j, x in enumerate(k_) if x.startswith("ho va ten")), 2)
        c_lop = next((j for j, x in enumerate(k_) if x == "lop"), 4)
        mon = [(j, hd[j]) for j in range(c_lop + 1, len(hd)) if hd[j] and (j < len(duoi) and duoi[j].startswith("m.de"))]
        if not mon:
            cb.append((CANH_BAO, f"Danh sách in {ten} sheet {ws.title}: không thấy cột môn (M.đề) — bỏ qua."))
            continue
        for r in g[i_h + 2:]:
            v = r[0].value if r else None
            try:
                stt = int(v)
            except (TypeError, ValueError):
                if isinstance(v, str) and v.strip().lower().startswith("danh sách"):
                    break
                continue
            ten_hs, lop = _gon(r[c_ten].value), _gon(r[c_lop].value)
            if not ten_hs:
                continue
            for j, m in mon:
                o = r[j] if j < len(r) else None
                xam = bool(o is not None and o.fill is not None and o.fill.fill_type   # ô gạch / tô xám = không thi
                           and str(o.fill.fgColor.rgb or "").upper()[-6:] in ("808080", "A6A6A6", "BFBFBF", "D9D9D9", "C0C0C0"))
                if xam or (o is not None and isinstance(o.value, str) and set(o.value.strip()) == {"/"}):
                    continue   # em không thi môn này
                dong.append({"Môn": m, "Phòng": phong, "STT": stt, "SBD": _gon(r[c_sbd].value), "Mã HS": "",
                             "Họ và tên": ten_hs, "Lớp": lop, "Nguồn": "Danh sách in", "Buổi": f"{ten} · {ws.title}"})
    out = pd.DataFrame(dong)
    if out.empty:
        raise ValueError("Không đọc được danh sách in (cần sheet có dòng 'PHÒNG …' và bảng STT · SBD · Họ và tên · Lớp).")
    # trang gộp 2+ môn: STT in = theo phòng; giáo viên có thể đánh lại STT riêng từng môn (giữ thứ tự trên trang)
    out["_nhom"], out["_stt_chung"], out["_stt_nguoc"] = "", None, None
    for b_, g in out.groupby("Buổi", sort=False):
        if g["Môn"].nunique() < 2:
            continue
        if (g.groupby("STT")["Môn"].nunique() == g["Môn"].nunique()).all():
            continue   # mọi em thi đủ các môn trên trang (VD thi tại lớp) -> STT các môn như nhau, không phải trang gộp
        k = _khoi(g["Lớp"].iloc[0])
        out.loc[g.index, "_nhom"] = f"{k}|{g['Phòng'].iloc[0]}|{b_}|in"
        out.loc[g.index, "_stt_chung"] = g["STT"].astype(int).values
        out.loc[g.index, "_stt_nguoc"] = g["STT"].astype(int).values
        out.loc[g.index, "STT"] = g.groupby("Môn")["STT"].rank(method="first").astype(int).values
    return out, cb


def nhom_mon(km: str) -> str:
    """GDCD (THCS) và GDKT&PL (THPT) cùng 1 nhóm môn khi so môn thi tại lớp với môn lựa chọn."""
    return "gdcd" if km in ("gdcd", "gdktpl") else km


def mon_lua_chon_theo_khoi(*bang) -> dict:
    """{khối: {nhóm môn}} — môn lựa chọn của từng khối, từ kết quả xếp phòng môn lựa chọn / danh sách nhóm môn."""
    out: dict = {}
    for b in bang:
        if not isinstance(b, pd.DataFrame) or b.empty:
            continue
        c_mon = "Môn" if "Môn" in b.columns else ("Môn thi" if "Môn thi" in b.columns else None)
        if c_mon is None or "Lớp" not in b.columns:
            continue
        for lop, m in zip(b["Lớp"], b[c_mon]):
            k = _khoi(lop)
            if k is None:
                continue
            import exam_tn as tn
            for x in (tn.tach_mon(m) if c_mon == "Môn thi" else [m]):
                km = khoa_mon(x)
                if km:
                    out.setdefault(k, set()).add(nhom_mon(km))
    return out


def hs_trung_ten(kq: dict, dshs: pd.DataFrame | None) -> pd.DataFrame:
    """Học sinh trên danh sách phòng chưa xác định được mã vì DSHS có 2+ em cùng tên trong lớp ->
    bảng để thầy/cô chọn mã theo SBD: Lớp · Họ và tên · SBD · Mã học sinh (đang gán) · Ứng viên (mã – ngày sinh)."""
    if dshs is None or dshs.empty or not isinstance(kq.get("hoc_sinh"), pd.DataFrame):
        return pd.DataFrame(columns=["Lớp", "Họ và tên", "SBD", "Ứng viên"])
    hs = kq["hoc_sinh"]
    nhom: dict = {}
    for l_, t_, m_, ns_ in zip(dshs["Lớp"], dshs["Họ và tên"], dshs["Mã HS"],
                               dshs["Ngày sinh"] if "Ngày sinh" in dshs.columns else [""] * len(dshs)):
        nhom.setdefault((_k_lop(l_), _k_ten(t_)), []).append(f"{m_} – sinh {ns_}" if _gon(ns_) else str(m_))
    dong = []
    for _, r in hs.iterrows():
        ung = nhom.get((_k_lop(r["Lớp"]), _k_ten(r["Họ và tên"])), [])
        if len(ung) > 1 and _gon(r.get("SBD")):
            dong.append({"Lớp": r["Lớp"], "Họ và tên": r["Họ và tên"], "SBD": _gon(r.get("SBD")),
                         "Mã học sinh": _gon(r.get("Mã học sinh")), "Ứng viên": " | ".join(ung)})
    return pd.DataFrame(dong, columns=["Lớp", "Họ và tên", "SBD", "Mã học sinh", "Ứng viên"]).drop_duplicates()


def _hang_nguon(nguon: str, km: str) -> int:
    """Thứ tự ưu tiên khi 1 (khối, phòng, môn) có ở nhiều nguồn: danh sách riêng của môn trước."""
    n = _bo_dau(nguon).lower()
    if n.startswith("danh sach in"):   # danh sách phòng ĐÃ IN -> đúng nhất
        return -1
    if "tong hop" in n:   # STT suy ra -> ưu tiên thấp nhất
        return 6
    if n.startswith("file"):
        return 0 if km != "*" else 5
    if "lua chon" in n:
        return 1
    if "toan" in n:
        return 2
    if "tai lop" in n:
        return 3
    return 4


def _sap_kt(kt: list) -> list:
    thu_tu = {LOI: 0, CANH_BAO: 1, LUU_Y: 2}
    return sorted(dict.fromkeys(kt), key=lambda x: thu_tu[x[0]])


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


def _theo_dshs(hs: pd.DataFrame, dshs: pd.DataFrame, mon: list[str], kt: list, gan_ma: dict | None = None) -> pd.DataFrame:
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
        if not ma and gan_ma:   # thầy/cô gán mã tay (VD 2 em trùng tên: chọn mã theo SBD)
            ma = _gon(gan_ma.get((_k_lop(r["Lớp"]), _k_ten(r["Họ và tên"]), _gon(r.get("SBD")))))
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
# 3 FILE CHUẨN: danh sách phòng thi · mã phách · điểm theo mã phách
# ---------------------------------------------------------------------
_HD_CHUNG = ["QUY TRÌNH RẢI ĐIỂM VỀ LỚP (module 🔐 Ghép điểm mã phách):",
             "① DS_phong_thi.xlsx — mỗi dòng = 1 học sinh thi 1 môn: Môn · Khối · Phòng · STT · SBD · Mã HS · Họ và tên · Lớp.",
             "    STT = số thứ tự của em trong DANH SÁCH PHÒNG ĐÃ IN cho giám thị (2 môn thi chung phòng: STT theo phòng).",
             "    Cột Nguồn ghi 'STT suy ra' = STT app tính từ file tổng hợp → app kiểm tra chặt (lệch sĩ số = ❌). Sửa STT phòng nào",
             "    theo bản đã in xong thì XOÁ chữ 'suy ra' ở cột Nguồn các dòng đó. Dòng tô đỏ = phòng chưa khớp file điểm.",
             "② Ma_phach.xlsx — mỗi dòng = 1 phòng của 1 khối: Khối · Phòng · mỗi môn 1 cột ghi mã phách.",
             "③ Diem_theo_ma_phach.xlsx — mỗi môn 1 sheet; mỗi cột = 1 mã phách, mỗi dòng = STT trong phòng; ô trống / 'Vắng' = vắng.",
             "④ App: tải ① (bước 1 · 📤 file danh sách phòng) + DSHS vnEdu + ② + ③ → kiểm tra → 📥 bảng điểm theo lớp.",
             "Quy tắc: điểm 0 – 10, dấu chấm thập phân (7.5); không sửa mã phách, không thêm / bớt dòng STT."]


def _ghi_sheet(ws, df, tieu: str, ghi_chu: str = "", to_do: set | None = None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    mong = Side(style="thin", color="94A3B8")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    ws["A1"] = tieu
    ws["A1"].font = Font(bold=True, size=13, color="1E3A5F")
    if ghi_chu:
        ws["A2"] = ghi_chu
        ws["A2"].font = Font(italic=True, size=10, color="475569")
    for j, c in enumerate(df.columns, 1):
        o = ws.cell(4, j, c)
        o.font, o.border = Font(bold=True, color="FFFFFF"), vien
        o.fill = PatternFill("solid", fgColor="1E3A5F")
        o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    do = PatternFill("solid", fgColor="FECACA")
    for i, r in enumerate(df.itertuples(index=False), 5):
        for j, v in enumerate(r, 1):
            o = ws.cell(i, j, None if v is None or (isinstance(v, float) and pd.isna(v)) or v == "" else v)
            o.border = vien
            if to_do and (i - 5) in to_do:
                o.fill = do
    for j, c in enumerate(df.columns, 1):
        w = max([len(str(c))] + [len(str(x)) for x in df[c].head(400)]) + 2
        ws.column_dimensions[get_column_letter(j)].width = min(max(w, 6), 45)
    ws.freeze_panes = "A5"


def _sheet_hd(wb, them: list[str] = ()):
    ws = wb.create_sheet("Huong_dan")
    for i, d in enumerate(list(_HD_CHUNG) + [""] + list(them), 1):
        ws.cell(i, 1, d)
    ws.column_dimensions["A"].width = 130


def xuat_thieu_diem(kq: dict, ten_truong: str = "", ky_thi: str = "") -> bytes:
    """Danh sách học sinh CÓ TÊN DỰ THI nhưng THIẾU ĐIỂM: 1 sheet tổng + mỗi lớp 1 sheet."""
    from openpyxl import Workbook
    t = kq.get("thieu") if isinstance(kq.get("thieu"), pd.DataFrame) else pd.DataFrame()
    wb = Workbook()
    ws = wb.active
    ws.title = "Thieu diem"
    _ghi_sheet(ws, t if not t.empty else pd.DataFrame([{"Kết quả": "Không có học sinh nào thiếu điểm."}]),
               f"HỌC SINH CÓ THI NHƯNG THIẾU ĐIỂM — {ky_thi}".strip(" —"),
               f"{ten_truong} · {len(t)} lượt thi · Lý do: ô điểm bỏ trống / ghi Vắng / điểm không hợp lệ / chưa có cột mã")
    if not t.empty:
        tk = t.groupby(["Môn", "Lý do"]).size().reset_index(name="Số lượt")
        _ghi_sheet(wb.create_sheet("Theo mon"), tk, "THỐNG KÊ THEO MÔN")
        for lop, g in t.groupby("Lớp", sort=False):
            _ghi_sheet(wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "_", str(lop))[:31] or "Lop"),
                       g.drop(columns=["Lớp"]).reset_index(drop=True), f"LỚP {lop} — THIẾU ĐIỂM ({len(g)} lượt)")
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def xuat_ds_phong_chuan(ds: pd.DataFrame | None, dshs: pd.DataFrame | None = None) -> bytes:
    """① Danh sách phòng thi chuẩn (dạng dài). ds: danh sách đã ghép (kq['ds']) hoặc None = mẫu trống."""
    from openpyxl import Workbook
    cot = ["Môn", "Khối", "Phòng", "STT", "SBD", "Mã HS", "Họ và tên", "Lớp", "Nguồn", "Kiểm tra"]
    if ds is None or ds.empty:
        d = pd.DataFrame([["Toán", 10, "103", 1, "79000001", "2601000001", "Nguyễn Văn An", "10A1", "", ""],
                          ["Toán", 10, "103", 2, "79000002", "2601000002", "Trần Thị Bình", "10A1", "", ""],
                          ["Địa lí", 11, "201", 10, "79000310", "2601000310", "Lê Minh Châu", "11B2", "", ""]], columns=cot)
    else:
        d = ds.copy()
        d["Khối"] = d["Lớp"].map(_khoi)
        if dshs is not None and not dshs.empty:   # bổ sung Mã HS theo DSHS (họ tên + lớp, chỉ khi duy nhất)
            m = {}
            for l_, t_, ma in zip(dshs["Lớp"], dshs["Họ và tên"], dshs["Mã HS"]):
                m.setdefault((_k_lop(l_), _k_ten(t_)), []).append(ma)
            d["Mã HS"] = [mh if _gon(mh) else (m.get((_k_lop(l_), _k_ten(t_)), [""])[0]
                                              if len(m.get((_k_lop(l_), _k_ten(t_)), [])) == 1 else "")
                          for mh, l_, t_ in zip(d["Mã HS"].fillna(""), d["Lớp"], d["Họ và tên"])]
        for c in cot:
            if c not in d.columns:
                d[c] = ""
        d = d[cot].sort_values(["Khối", "Phòng", "Môn", "STT"], key=lambda x: x.map(str) if x.name != "STT" else x)
        d = d.reset_index(drop=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "DS_phong_thi"
    do = {i for i, v in enumerate(d["Kiểm tra"].fillna("")) if _gon(v)}
    _ghi_sheet(ws, d, "① DANH SÁCH PHÒNG THI (chuẩn)", "STT = thứ tự trong danh sách phòng ĐÃ IN. Dòng tô đỏ: phòng chưa "
               "khớp file điểm — sửa STT / học sinh theo bản đã in.", do)
    _sheet_hd(wb, ["Cột Kiểm tra chỉ để tham khảo (app bỏ qua khi đọc lại); cột Nguồn app CÓ đọc (xem dòng ①)."])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def xuat_ma_phach_chuan(mp: pd.DataFrame | None) -> bytes:
    """② Mã phách chuẩn: Khối · Phòng · mỗi môn 1 cột."""
    from openpyxl import Workbook
    if mp is None or mp.empty:
        mp = pd.DataFrame([["THCS", "101", "T27", "V27", "N60"], ["10", "103", "T14", "V14", "N75"],
                           ["12", "301", "", "", "N85"]], columns=["Khối", "Phòng", "Toán", "Văn", "Anh"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Ma_phach"
    _ghi_sheet(ws, mp.fillna(""), "② MÃ PHÁCH (chuẩn)", "Khối: 6…12 hoặc THCS / THPT. Cùng phòng thi 2 khối khác buổi -> 2 dòng.")
    _sheet_hd(wb)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def xuat_diem_chuan(mp: pd.DataFrame | None, diem: dict | None = None, so_dong: int = 40) -> bytes:
    """③ Điểm theo mã phách chuẩn: mỗi môn 1 sheet — dòng 3: tiêu đề môn, dòng 4: STT · mã phách…; dòng 5+: điểm."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    mong = Side(style="thin", color="94A3B8")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    if mp is None or mp.empty:
        mp = pd.DataFrame([["10", "103", "T14"], ["10", "104", "T13"]], columns=["Khối", "Phòng", "Toán"])
    diem = diem or {}
    wb = Workbook()
    wb.remove(wb.active)
    for c in [x for x in mp.columns if x not in ("Khối", "Phòng")]:
        cot = [(r["Khối"], r["Phòng"], _gon(r[c])) for _, r in mp.iterrows() if _gon(r[c])]
        if not cot:
            continue
        ws = wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "_", c)[:31])
        ws["A1"] = f"③ ĐIỂM THEO MÃ PHÁCH — MÔN {c.upper()}"
        ws["A1"].font = Font(bold=True, size=13, color="1E3A5F")
        ws["A2"] = "Dấu chấm thập phân (7.5) · vắng: bỏ trống hoặc ghi Vắng · không sửa dòng mã phách / cột STT."
        ws["A2"].font = Font(italic=True, size=10, color="475569")
        ws.cell(3, 1, "STT")
        ws.cell(4, 1, "STT")
        n_max = so_dong
        for j, (k, p, ma) in enumerate(cot, 2):
            ws.cell(3, j, f"MÃ BÀI MÔN {c.upper()}")
            ws.cell(4, j, ma)
            x = diem.get(chuan_ma(ma))
            if x and x["diem"]:
                n_max = max(n_max, max(x["diem"]))
        ws.merge_cells(start_row=3, start_column=1, end_row=4, end_column=1)
        if len(cot) > 1:
            ws.merge_cells(start_row=3, start_column=2, end_row=3, end_column=len(cot) + 1)
        for j in range(1, len(cot) + 2):
            for i in (3, 4):
                o = ws.cell(i, j)
                o.font, o.border = Font(bold=True, color="FFFFFF"), vien
                o.fill = PatternFill("solid", fgColor="1E3A5F")
                o.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(j)].width = 9
        for s_ in range(1, n_max + 1):
            ws.cell(4 + s_, 1, s_).border = vien
            for j, (k, p, ma) in enumerate(cot, 2):
                x = diem.get(chuan_ma(ma))
                o = x["diem"].get(s_) if x else None
                v = None if o is None else (VANG if o[0] == "vang" else o[3] if o[0] == "loi" else o[1])
                cel = ws.cell(4 + s_, j, v)
                cel.border = vien
                cel.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "B5"
    if not wb.worksheets:
        wb.create_sheet("Diem")
    _sheet_hd(wb, ["Mỗi sheet 1 môn. Dòng 4 = mã phách (theo file ②), cột A = STT trong phòng (theo file ①)."])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


# ---------------------------------------------------------------------
# ⑥ TỰ KIỂM TRA sau khi ghép: đối chiếu lại từng ô + các file khớp nhau + điểm bất hợp lý
# ---------------------------------------------------------------------
def tu_kiem_tra(kq: dict, diem: dict, ma_phach: pd.DataFrame) -> dict:
    """-> {"tong": {chỉ số}, "hang_muc": DataFrame(Hạng mục · Kết quả · Chi tiết · Trạng thái), "bat_thuong": DataFrame,
           "phong_mon": DataFrame (sĩ số, số bài, TB…), "diem_dai": DataFrame (Môn · Khối · Phòng · Điểm) cho biểu đồ}."""
    import statistics as tk_
    hs = kq["hoc_sinh"]
    mon = kq["mon"]
    cot_ma = "Mã học sinh" if "Mã học sinh" in hs.columns else None
    # 1) đối chiếu lại TỪNG Ô: điểm trong bảng theo lớp = điểm đọc thẳng từ file điểm (mã phách + STT)
    tra: dict = {}
    for _, r in hs.iterrows():
        tra[(_k_lop(r["Lớp"]), _k_ten(r["Họ và tên"]), _gon(r.get("SBD")))] = r
    khop, lech = 0, []
    for lop, ten, sbd, mh, pm, nhan, stt, ma, ng in kq.get("luot", []):
        o = (diem.get(chuan_ma(ma)) or {"diem": {}})["diem"].get(stt)
        mong = VANG if o is None or o[0] == "vang" else (None if o[0] == "loi" or not 0 <= o[1] <= 10 else round(o[1], 2))
        r = tra.get((lop, ten, sbd))
        if r is None:   # bảng theo lớp đã đổi lớp theo DSHS / bỏ SBD -> tìm theo tên + lớp
            r = next((x for k_, x in tra.items() if k_[1] == ten and k_[0] == lop), None)
        co = None if r is None else r.get(mh)
        co = None if co is None or (isinstance(co, float) and pd.isna(co)) else co
        if co == mong or (isinstance(co, float) and isinstance(mong, float) and abs(co - mong) < 1e-9):
            khop += 1
        else:
            lech.append((lop, ten, mh, pm, stt, ma, mong, co))
    tong_luot = len(kq.get("luot", []))
    # 2) mã phách ↔ file điểm
    ma_mp = {chuan_ma(v): (r["Phòng"], c, _gon(r.get("Khối"))) for _, r in ma_phach.iterrows()
             for c in ma_phach.columns if c not in ("Khối", "Phòng") and _gon(r.get(c)) for v in [_gon(r.get(c))]}
    mp_khong_diem = [v for k, v in ((k, ma_mp[k]) for k in ma_mp) if k not in diem]
    diem_khong_mp = [c["ma"] for k, c in diem.items() if k not in ma_mp]
    # 3) sĩ số ↔ số bài (từ đối soát)
    ds_ = kq["doi_soat"].copy() if isinstance(kq.get("doi_soat"), pd.DataFrame) else pd.DataFrame()
    if not ds_.empty:
        ds_["STT có điểm lớn nhất"] = ds_["Mã phách"].map(lambda m: max((diem.get(chuan_ma(m)) or {"diem": {0: 0}})["diem"]
                                                                       or [0]))
    # 4) điểm bất hợp lý
    bt = []
    diem_dai = []
    mon_cua = {}
    for k, c in diem.items():
        if k not in ma_mp:
            continue
        ph, m_cot, kh = ma_mp[k]
        mon_cua[k] = m_cot
        seq = []
        for s_, (loai, gt, o_ten, goc) in sorted(c["diem"].items()):
            if loai == "loi":
                bt.append(("❌", c["ma"], ph, m_cot, s_, str(goc), "Không phải điểm", f"{c['sheet']} {o_ten}"))
            elif loai == "diem" and not 0 <= gt <= 10:
                bt.append(("❌", c["ma"], ph, m_cot, s_, f"{gt:g}", "Ngoài thang 0 – 10", f"{c['sheet']} {o_ten}"))
            elif loai == "diem":
                if isinstance(goc, str):
                    bt.append(("ℹ️", c["ma"], ph, m_cot, s_, repr(goc), "Điểm ghi dạng CHỮ (đã đọc là số)",
                               f"{c['sheet']} {o_ten}"))
                diem_dai.append({"Môn": m_cot, "Khối": kh, "Phòng": ph, "Mã phách": c["ma"], "Điểm": gt})
            seq.append(gt if loai == "diem" else None)
        dai, chay = 1, 1
        for a, b in zip(seq, seq[1:]):
            chay = chay + 1 if a is not None and a == b else 1
            dai = max(dai, chay)
        if dai >= 6:
            bt.append(("⚠️", c["ma"], ph, m_cot, "", f"{dai} điểm liên tiếp giống nhau", "Có thể kéo / chép nhầm",
                       c["sheet"]))
    dd = pd.DataFrame(diem_dai, columns=["Môn", "Khối", "Phòng", "Mã phách", "Điểm"])
    tb_phong = pd.DataFrame()
    if not dd.empty:
        tb_phong = dd.groupby(["Môn", "Khối", "Phòng", "Mã phách"])["Điểm"].agg(["mean", "count"]).reset_index()
        tb_phong.columns = ["Môn", "Khối", "Phòng", "Mã phách", "Điểm TB", "Số bài"]
        tb_phong["Lệch nhiều"] = False
        for m_, g in tb_phong.groupby("Môn"):
            if len(g) < 3:
                continue
            mu, sd = g["Điểm TB"].mean(), g["Điểm TB"].std(ddof=0) or 1
            lech_ = g[((g["Điểm TB"] - mu).abs() > 2 * sd) & ((g["Điểm TB"] - mu).abs() > 1) & (g["Số bài"] >= 5)]
            tb_phong.loc[lech_.index, "Lệch nhiều"] = True
            for _, r in lech_.iterrows():
                bt.append(("⚠️", r["Mã phách"], r["Phòng"], m_, "", f"TB {r['Điểm TB']:.2f} (cả môn {mu:.2f})",
                           "Điểm TB phòng lệch nhiều so với cả môn — đúng thực lực hay nhầm mã / thang?", ""))
        # phần lẻ khác cách làm tròn chủ đạo của môn (VD môn làm tròn .25/.3/.8 mà có 6.4)
        dd["_le"] = (dd["Điểm"] * 100).round().astype(int) % 100
        for m_, g in dd.groupby("Môn"):
            chu_dao = {x for x, n in g["_le"].value_counts().items() if n >= 0.05 * len(g)}
            hiem = g[~g["_le"].isin(chu_dao)]
            if len(hiem) and len(hiem) <= 0.05 * len(g):
                for _, r in hiem.iterrows():
                    bt.append(("ℹ️", r["Mã phách"], r["Phòng"], m_, "", f"{r['Điểm']:g}",
                               "Phần lẻ khác cách làm tròn thường gặp của môn — kiểm tra nhanh", ""))
        dd = dd.drop(columns="_le")
    bat = pd.DataFrame(bt, columns=["Mức", "Mã phách", "Phòng", "Môn", "STT", "Giá trị", "Nhận xét", "Ô / sheet"])
    # 5) học sinh
    thieu = kq.get("thieu") if isinstance(kq.get("thieu"), pd.DataFrame) else pd.DataFrame()
    kt = kq.get("kiem_tra", [])
    khong_dshs = [n for m, n in kt if "KHÔNG có trong DSHS" in n]
    trung_ten = [n for m, n in kt if "cùng tên trong lớp" in n]
    hai_phong = [n for m, n in kt if "có tên ở 2 danh sách phòng" in n]
    gop = [n for m, n in kt if "thi chung phòng" in n]
    gop_rieng = [n for m, n in kt if "thi chung phòng" in n and "RIÊNG" in n]
    bo_sheet = [n for m, n in kt if n.startswith("File điểm: bỏ qua sheet")]
    so = (ds_["Trạng thái"].value_counts().to_dict() if not ds_.empty else {})
    n_ok = sum(v for k, v in so.items() if k.startswith("✅"))
    n_vang = sum(v for k, v in so.items() if k.startswith("⚠️"))
    n_loi = sum(v for k, v in so.items() if k.startswith("❌"))
    lech_siso = ds_[(ds_["Sĩ số"] > 0) & (ds_["STT có điểm lớn nhất"] != ds_["Sĩ số"])] if not ds_.empty else ds_
    tt = lambda dk_loi, dk_cb=False: "❌" if dk_loi else ("⚠️" if dk_cb else "✅")   # noqa: E731
    hm = [
        ("Đối chiếu lại từng ô điểm", f"{khop:,} / {tong_luot:,} lượt khớp".replace(",", "."),
         "; ".join(f"{x[1]} ({x[2]}): file điểm {x[6]} ≠ bảng {x[7]}" for x in lech[:5]), tt(False, bool(lech))),
        ("Phòng – môn ghép được", f"{n_ok} ✅ · {n_vang} ⚠️ có vắng · {n_loi} ❌", "", tt(n_loi > 0, n_vang > 0)),
        ("Mã phách ↔ file điểm", f"{len(ma_mp)} mã · {len(mp_khong_diem)} mã chưa có cột điểm · "
                                 f"{len(diem_khong_mp)} cột điểm không có mã phách",
         "; ".join(bo_sheet)[:300], tt(bool(mp_khong_diem), bool(diem_khong_mp))),
        ("Sĩ số danh sách ↔ số bài", f"{len(lech_siso)} phòng – môn: STT có điểm lớn nhất ≠ sĩ số",
         "; ".join(f"{r['Phòng']} {r['Môn']}: {r['Sĩ số']} em / đến STT {r['STT có điểm lớn nhất']}"
                   for _, r in lech_siso.head(6).iterrows()), tt(False, len(lech_siso) > 0)),
        ("Trang 2 môn thi chung phòng", f"{len(gop)} trang · {len(gop_rieng)} trang file điểm đánh STT riêng",
         "; ".join(x[:110] for x in gop_rieng[:3]), tt(False, bool(gop_rieng))),
        ("Học sinh ↔ DSHS", f"{len(khong_dshs)} em không có trong DSHS · {len(trung_ten)} lượt trùng tên chưa rõ mã",
         "; ".join(x[:90] for x in (khong_dshs + trung_ten)[:3]), tt(bool(khong_dshs or trung_ten))),
        ("1 em – 1 môn ở 2 phòng", f"{len(hai_phong)} trường hợp", "; ".join(x[:120] for x in hai_phong[:3]),
         tt(bool(hai_phong))),
        ("Có thi nhưng thiếu điểm", f"{len(thieu)} lượt", ", ".join(f"{k}: {v}" for k, v in
                                                                    (thieu["Lý do"].map(lambda x: x.split(":")[0])
                                                                     .value_counts().items() if len(thieu) else [])),
         tt(False, len(thieu) > 0)),
        ("Điểm bất hợp lý", f"{int((bat['Mức'] == '❌').sum())} ❌ · {int((bat['Mức'] == '⚠️').sum())} ⚠️ · "
                            f"{int((bat['Mức'] == 'ℹ️').sum())} ℹ️", "Xem bảng Điểm bất thường",
         tt((bat["Mức"] == "❌").any(), (bat["Mức"] == "⚠️").any())),
    ]
    hang_muc = pd.DataFrame(hm, columns=["Hạng mục", "Kết quả", "Chi tiết", "Trạng thái"])
    tong = {"luot": tong_luot, "khop": khop, "lech": len(lech), "ok": n_ok, "vang": n_vang, "loi": n_loi,
            "thieu": len(thieu), "bat_loi": int((bat["Mức"] == "❌").sum()), "bat_cb": int((bat["Mức"] == "⚠️").sum())}
    return {"tong": tong, "hang_muc": hang_muc, "bat_thuong": bat, "phong_mon": ds_, "diem_dai": dd,
            "tb_phong": tb_phong, "lech_o": pd.DataFrame(lech, columns=["Lớp", "Họ và tên", "Môn", "Phòng", "STT", "Mã",
                                                                         "Điểm file", "Điểm bảng"])}


def xuat_bao_cao_kiem_tra(tk: dict, ten_truong: str = "", ky_thi: str = "") -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Tong quan"
    _ghi_sheet(ws, tk["hang_muc"], f"TỰ KIỂM TRA GHÉP ĐIỂM — {ky_thi}".strip(" —"), ten_truong)
    for ten, df, td in (("Diem bat thuong", tk["bat_thuong"], "ĐIỂM BẤT HỢP LÝ / CẦN XEM LẠI"),
                        ("Phong - mon", tk["phong_mon"], "SĨ SỐ – SỐ BÀI TỪNG PHÒNG – MÔN"),
                        ("TB tung phong", tk["tb_phong"], "ĐIỂM TRUNG BÌNH TỪNG PHÒNG – MÔN"),
                        ("O lech", tk["lech_o"], "Ô ĐIỂM KHÔNG KHỚP KHI ĐỐI CHIẾU LẠI")):
        if isinstance(df, pd.DataFrame) and not df.empty:
            _ghi_sheet(wb.create_sheet(ten), df.round(2) if ten == "TB tung phong" else df, td)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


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

    do_nen = PatternFill("solid", fgColor="FECACA")

    def bang(ws, df, tieu, dong_dau=4, rong=None):
        nghi_ = df["_nghi"].tolist() if "_nghi" in df.columns else None
        df = df.drop(columns=["_nghi"], errors="ignore")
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
                    if isinstance(v, float) and not pd.isna(v):
                        o.number_format = "0.0#"
                    elif v == VANG:
                        o.fill = vang_nen
                    if nghi_ and df.columns[j - 1] in (nghi_[i - dong_dau - 1] or {}):
                        o.fill = do_nen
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
    if isinstance(kq.get("thieu"), pd.DataFrame) and not kq["thieu"].empty:
        w = wb.create_sheet("Thieu diem")
        bang(w, kq["thieu"], f"HỌC SINH CÓ THI NHƯNG THIẾU ĐIỂM ({len(kq['thieu'])} lượt)")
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


def xuat_theo_mon(kq: dict, ten_truong: str = "", ky_thi: str = "", chi_mon: list | None = None) -> dict:
    """Mỗi môn 1 file toàn trường -> {môn: (tên file, bytes, số học sinh)}.
    File: sheet 'Toan truong' (mọi lớp, theo thứ tự lớp – DSHS) + mỗi lớp 1 sheet; cột TT · Lớp · Mã học sinh · Họ và tên ·
    Ngày sinh · SBD · Phòng · STT · Điểm. Gồm em có điểm và em có thi nhưng thiếu điểm / vắng."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    hs = kq["hoc_sinh"]
    if hs is None or hs.empty:
        return {}
    th = kq.get("thieu")
    cot_pst = "Phòng / STT theo môn" if "Phòng / STT theo môn" in hs.columns else None
    mong = Side(style="thin", color="94A3B8")
    vien = Border(left=mong, right=mong, top=mong, bottom=mong)
    nen = PatternFill("solid", fgColor="1E3A5F")
    vang = PatternFill("solid", fgColor="FEF3C7")

    def _phong_stt(r, m):
        if cot_pst:
            g = re.search(rf"(?:^|;\s*){re.escape(m)}:\s*([^/;]+)/([^;]+)", _gon(r.get(cot_pst)))
            return (g.group(1).strip(), g.group(2).strip()) if g else ("", "")
        return (_gon(r.get("Phòng")), _gon(r.get("STT phòng")))

    ra = {}
    for m in (chi_mon or kq["mon"]):
        thieu_k = set()
        if isinstance(th, pd.DataFrame) and not th.empty and "Môn" in th.columns:
            for _, t in th[th["Môn"] == m].iterrows():
                thieu_k.add((_gon(t.get("Lớp")), _gon(t.get("Họ và tên"))))
        dong = []
        for _, r in hs.iterrows():
            v = r.get(m)
            co = not (v is None or (isinstance(v, float) and pd.isna(v)) or _gon(v) == "")
            p, s = _phong_stt(r, m)
            if not (co or p or (_gon(r["Lớp"]), _gon(r["Họ và tên"])) in thieu_k):
                continue
            try:
                s = int(s)
            except (TypeError, ValueError):
                pass
            dong.append({"Lớp": r["Lớp"], "Mã học sinh": r.get("Mã học sinh", ""), "Họ và tên": r["Họ và tên"],
                         "Ngày sinh": r.get("Ngày sinh", ""), "SBD": r.get("SBD", ""), "Phòng": p, "STT": s,
                         "Điểm": v if co else None, "Ghi chú": "" if co else "Thiếu điểm"})
        if not dong:
            continue
        df = pd.DataFrame(dong)
        df = df[[c for c in df.columns if c in ("Lớp", "Họ và tên", "Điểm", "Ghi chú")
                 or df[c].map(_gon).ne("").any()]]
        wb = Workbook()

        def bang(ws, d, tieu):
            ws["A1"], ws["A1"].font = ten_truong, Font(bold=True, size=11)
            ws["A2"], ws["A2"].font = tieu, Font(bold=True, size=13, color="1E3A5F")
            d = d.reset_index(drop=True)
            d.insert(0, "TT", range(1, len(d) + 1))
            for j, c in enumerate(d.columns, 1):
                o = ws.cell(4, j, c)
                o.font, o.fill, o.border = Font(bold=True, color="FFFFFF"), nen, vien
                o.alignment = Alignment(horizontal="center", vertical="center")
            for i, rr in enumerate(d.itertuples(index=False), 5):
                for j, x in enumerate(rr, 1):
                    o = ws.cell(i, j, None if x is None or (isinstance(x, float) and pd.isna(x)) else x)
                    o.border = vien
                    if d.columns[j - 1] == "Điểm":
                        o.alignment = Alignment(horizontal="center")
                        if isinstance(x, float) and not pd.isna(x):
                            o.number_format = "0.0#"
                        elif x is None or _gon(x) in ("", VANG):
                            o.fill = vang
            for j, c in enumerate(d.columns, 1):
                w = max([len(str(c))] + [len(str(x)) for x in d[c].head(300)]) + 2
                ws.column_dimensions[get_column_letter(j)].width = min(max(w, 6), 40)
            ws.freeze_panes = "A5"

        ws = wb.active
        ws.title = "Toan truong"
        tieu = f"ĐIỂM MÔN {m.upper()}{(' — ' + ky_thi) if ky_thi else ''}"
        bang(ws, df, f"{tieu} — TOÀN TRƯỜNG ({len(df)} học sinh)")
        for lop, g in df.groupby("Lớp", sort=False):
            bang(wb.create_sheet(re.sub(r"[\\/*?:\[\]]", "_", str(lop))[:31] or "Lop"), g.drop(columns=["Lớp"]),
                 f"{tieu} — LỚP {lop}")
        b = io.BytesIO()
        wb.save(b)
        slug = re.sub(r"[^A-Za-z0-9]+", "_", _bo_dau(m)).strip("_")
        ra[m] = (f"Diem_{slug}_toan_truong.xlsx", b.getvalue(), len(df))
    return ra


def zip_theo_mon(kq: dict, ten_truong: str = "", ky_thi: str = "") -> bytes:
    import zipfile
    z = io.BytesIO()
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        for tf, dl, _ in xuat_theo_mon(kq, ten_truong, ky_thi).values():
            zf.writestr(tf, dl)
    return z.getvalue()
