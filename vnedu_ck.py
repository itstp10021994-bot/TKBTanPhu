"""Điền điểm cuối kì (ĐĐGck) vào file sổ điểm xuất từ vnEdu để tải ngược lên vnEdu.

File vnEdu: mỗi lớp 1 sheet (VD toan_hoc_6.1), tiêu đề 'BẢNG ĐIỂM CHI TIẾT - MÔN TOÁN HỌC - …', 'Khối 6 - Lớp 6.1',
dòng tiêu đề STT · Mã học sinh · Họ và tên · Ngày sinh · ĐĐGtx (TX1…TX5) · ĐĐGgk · ĐĐGck · ĐTB mhk · Nhận xét.
Chỉ ghi vào ô ĐĐGck của từng học sinh — mọi ô khác (điểm TX, GK, công thức, định dạng) giữ nguyên.
"""
from __future__ import annotations

import io
import re

import pandas as pd

import ghep_diem as gd

OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_BI_DANH = {"toanhoc": "toan", "ngoaingu1": "tienganh", "ngoaingu": "tienganh", "giaoduccongdan": "gdcd",
            "khoahoctunhien": "khtn", "lichsuvadiali": "lsdl", "giaoduckinhtevaphapluat": "gdktpl"}


def khoa_mon(ten) -> str:
    k = gd.khoa_mon(ten)
    return _BI_DANH.get(k, k)


def _k(v) -> str:
    return re.sub(r"\s+", " ", gd._bo_dau(gd._gon(v)).lower()).strip()


def _ma(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", "", str(v)).removesuffix(".0")


def _lop(v) -> str:
    return re.sub(r"\s+", "", _k(v))


def _ngay(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%d/%m/%Y")
    m = re.match(r"\s*(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", str(v))
    return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{m.group(3)}" if m else str(v).strip()


def _so(v):
    """Giá trị ô -> float nếu là điểm số, ngược lại None."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return None if pd.isna(v) else float(v)
    s = str(v).strip().replace(",", ".")
    return float(s) if re.fullmatch(r"\d+(\.\d+)?", s) else None


def _trong(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip()) or (isinstance(v, float) and pd.isna(v))


# ---------------------------------------------------------------------
# Mở file: .xlsx giữ nguyên (công thức, định dạng); .xls chuyển sang .xlsx (giữ giá trị, ô gộp, độ rộng, định dạng)
# ---------------------------------------------------------------------
def _xls_sang_openpyxl(data: bytes):
    import xlrd
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side
    from openpyxl.utils import get_column_letter
    try:
        bk = xlrd.open_workbook(file_contents=data, formatting_info=True, ignore_workbook_corruption=True)
    except Exception:  # noqa: BLE001  (một số file không đọc được định dạng)
        bk = xlrd.open_workbook(file_contents=data, ignore_workbook_corruption=True)
    co_dd = bool(getattr(bk, "xf_list", None))
    wb = Workbook()
    wb.remove(wb.active)
    ngang = {1: "left", 2: "center", 3: "right", 5: "justify"}
    doc = {0: "top", 1: "center", 2: "bottom"}
    for sh in bk.sheets():
        ws = wb.create_sheet(sh.name[:31])
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                t, v = sh.cell_type(r, c), sh.cell_value(r, c)
                if t in (0, 6):   # rỗng
                    val = None
                elif t == 2:
                    val = int(v) if float(v).is_integer() else v
                elif t == 3:
                    try:
                        val = xlrd.xldate.xldate_as_datetime(v, bk.datemode)
                    except Exception:  # noqa: BLE001
                        val = v
                elif t == 4:
                    val = bool(v)
                elif t == 5:
                    val = None
                else:
                    val = v
                o = ws.cell(r + 1, c + 1, val)
                if not co_dd:
                    continue
                try:
                    xf = bk.xf_list[sh.cell_xf_index(r, c)]
                    f = bk.font_list[xf.font_index]
                    o.font = Font(name=f.name, size=max(f.height / 20, 1), bold=bool(f.bold), italic=bool(f.italic))
                    a = xf.alignment
                    o.alignment = Alignment(horizontal=ngang.get(a.hor_align), vertical=doc.get(a.vert_align),
                                            wrap_text=bool(a.text_wrapped))
                    b = xf.border
                    s = lambda kieu: Side(style="medium" if kieu in (2, 5) else "thin") if kieu else Side()  # noqa: E731
                    o.border = Border(left=s(b.left_line_style), right=s(b.right_line_style),
                                      top=s(b.top_line_style), bottom=s(b.bottom_line_style))
                    fmt = bk.format_map.get(xf.format_key)
                    if fmt and fmt.format_str and fmt.format_str != "General":
                        o.number_format = fmt.format_str
                except Exception:  # noqa: BLE001
                    pass
        for rlo, rhi, clo, chi in getattr(sh, "merged_cells", []) or []:
            if rhi - rlo > 1 or chi - clo > 1:
                ws.merge_cells(start_row=rlo + 1, end_row=rhi, start_column=clo + 1, end_column=chi)
        for c, ci in (getattr(sh, "colinfo_map", {}) or {}).items():
            try:
                ws.column_dimensions[get_column_letter(c + 1)].width = ci.width / 256
            except Exception:  # noqa: BLE001
                pass
        for r, ri in (getattr(sh, "rowinfo_map", {}) or {}).items():
            try:
                ws.row_dimensions[r + 1].height = ri.height / 20
            except Exception:  # noqa: BLE001
                pass
    return wb


def mo_so_diem(data: bytes):
    """-> (workbook openpyxl, là_file_xls)."""
    from openpyxl import load_workbook
    if data[:8] == OLE:
        return _xls_sang_openpyxl(data), True
    return load_workbook(io.BytesIO(data)), False


# ---------------------------------------------------------------------
# Nhận dạng 1 sheet sổ điểm vnEdu
# ---------------------------------------------------------------------
def doc_sheet(ws) -> dict | None:
    """-> {mon, khoa, lop, dong_tieu_de, cot:{stt,ma,ho,ten,ngay,ck,gk,tx,dtb}, hs:[{dong,stt,ma,ten,ngay}]} hoặc None."""
    max_c = min(ws.max_column, 60)
    mon = lop = None
    dong_td = None
    for r in range(1, min(ws.max_row, 20) + 1):
        for c in range(1, max_c + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str):
                continue
            k, g = _k(v), gd._gon(v)
            if mon is None and "bang diem" in k:
                m = re.search(r"\bMÔN\s*[:\-]?\s*(.+?)\s*(?:-\s*HỌC K|-\s*HK|-\s*NĂM HỌC|$)", g, re.I)
                if m:
                    mon = m.group(1).strip()
            if lop is None and r < 12:
                m = re.search(r"\bLớp\s*[:\-]?\s*(\S+)\s*$", g, re.I)
                if m:
                    lop = m.group(1)
            if dong_td is None and k in ("ma hoc sinh", "ma hs"):
                dong_td = r
    if dong_td is None:
        return None
    cot = {"tx": []}
    for c in range(1, max_c + 1):
        k = _k(ws.cell(dong_td, c).value)
        k2 = _k(ws.cell(dong_td + 1, c).value)
        kk = k.replace(" ", "")
        if kk == "stt" and "stt" not in cot:
            cot["stt"] = c
        elif kk in ("mahocsinh", "mahs"):
            cot["ma"] = c
        elif kk in ("hovaten", "hoten") and "ho" not in cot:
            cot["ho"] = c
        elif kk in ("ngaysinh",):
            cot["ngay"] = c
        elif re.fullmatch(r"(ddg|diem|dg)?ck|.*cuoik[iy].*", kk):
            cot["ck"] = c
        elif re.fullmatch(r"(ddg|diem|dg)?gk|.*giuak[iy].*", kk):
            cot["gk"] = c
        elif kk.startswith("dtb"):
            cot["dtb"] = c
        if re.fullmatch(r"tx\d*", k2.replace(" ", "")):
            cot["tx"].append(c)
    if "ck" not in cot or "ho" not in cot:
        return None
    # 'Họ và tên' gộp 2 cột (họ đệm · tên)
    for rg in ws.merged_cells.ranges:
        if rg.min_row <= dong_td <= rg.max_row and rg.min_col == cot["ho"] and rg.max_col > rg.min_col:
            cot["ten"] = rg.min_col + 1
    if mon is None:
        mon = re.sub(r"_?\d+[._]\d+.*$|_[^_]*$", "", ws.title).replace("_", " ")
    if lop is None:
        lop = ws.title.rsplit("_", 1)[-1]
    hs = []
    for r in range(dong_td + 1, ws.max_row + 1):
        stt = _so(ws.cell(r, cot.get("stt", 1)).value)
        if stt is None or not float(stt).is_integer():
            continue
        ho = gd._gon(ws.cell(r, cot["ho"]).value)
        ten = gd._gon(ws.cell(r, cot["ten"]).value) if "ten" in cot else ""
        ten_day = gd._gon(f"{ho} {ten}")
        ma = _ma(ws.cell(r, cot["ma"]).value) if "ma" in cot else ""
        if not ten_day and not ma:
            continue
        hs.append({"dong": r, "stt": int(stt), "ma": ma, "ten": ten_day,
                   "ngay": _ngay(ws.cell(r, cot["ngay"]).value) if "ngay" in cot else ""})
    return {"mon": mon, "khoa": khoa_mon(mon), "lop": gd._gon(lop), "dong_tieu_de": dong_td, "cot": cot, "hs": hs}


# ---------------------------------------------------------------------
# Bảng điểm nguồn (kết quả ghép mã phách)
# ---------------------------------------------------------------------
_COT_CO_DINH = {"lớp", "tt", "stt", "mã học sinh", "mã hs", "họ và tên", "ngày sinh", "sbd", "phòng",
                "phòng / stt theo môn", "ghi chú", "_nghi"}


def cot_mon(df: pd.DataFrame) -> dict:
    """{khoá môn: tên cột} của bảng điểm theo lớp."""
    return {khoa_mon(c): c for c in df.columns if str(c).strip().lower() not in _COT_CO_DINH and khoa_mon(c)}


def doc_bang_diem(data: bytes) -> pd.DataFrame:
    """Đọc file 'Bảng điểm theo lớp' xuất từ module ghép điểm (sheet Tong hop) hoặc bảng có Lớp · Mã HS · Họ và tên · môn."""
    raw = gd.doc_excel(data, header=None, sheet_name=None, dtype=object)
    ten_sh = next((s for s in raw if _k(s) == "tong hop"), None)
    ds_sh = [ten_sh] if ten_sh else list(raw)
    for s in ds_sh:
        d = raw[s]
        for i in range(min(len(d), 15)):
            hang = [_k(x) for x in d.iloc[i].tolist()]
            if "lop" in hang and ("ho va ten" in hang or "ma hoc sinh" in hang):
                df = d.iloc[i + 1:].copy()
                df.columns = [gd._gon(x) or f"_c{j}" for j, x in enumerate(d.iloc[i].tolist())]
                df = df[df["Lớp"].map(lambda v: not _trong(v))]
                return df.reset_index(drop=True)
    raise ValueError("Không thấy bảng điểm (cần dòng tiêu đề có 'Lớp' và 'Họ và tên' / 'Mã học sinh').")


# ---------------------------------------------------------------------
# Điền điểm
# ---------------------------------------------------------------------
def dien_ck(data: bytes, bang: pd.DataFrame, ghi_de: bool = False, ten_file: str = "") -> dict:
    """Điền ĐĐGck cho mọi sheet của 1 file vnEdu.
    -> {"file": bytes xlsx, "bao_cao": DataFrame, "sheet": [(sheet, lớp, môn, số em, số ô điền)], "xls": bool}."""
    wb, la_xls = mo_so_diem(data)
    cmon = cot_mon(bang)
    b = bang.copy()
    b["_ma"] = b.get("Mã học sinh", pd.Series([""] * len(b))).map(_ma)
    b["_lop"] = b["Lớp"].map(_lop)
    b["_ten"] = b["Họ và tên"].map(_k)
    b["_ngay"] = b.get("Ngày sinh", pd.Series([""] * len(b))).map(_ngay)
    theo_ma = {m: i for m, i in zip(b["_ma"], b.index) if m}
    theo_ten = {}
    for i, k in zip(b.index, zip(b["_lop"], b["_ten"])):
        theo_ten.setdefault(k, []).append(i)
    bc, tom = [], []
    for ws in wb.worksheets:
        sh = doc_sheet(ws)
        if sh is None:
            continue
        cot_d = cmon.get(sh["khoa"])
        dung = set()
        n_dien = 0
        if cot_d is None:
            bc.append(dict(Sheet=ws.title, Lớp=sh["lop"], Môn=sh["mon"], STT=None, **{"Mã học sinh": "",
                           "Họ và tên": "", "Điểm CK": None, "Kết quả": "❌ Bảng điểm không có môn này (chưa có mã phách "
                           "/ chưa ghép) — sheet giữ nguyên"}))
            tom.append((ws.title, sh["lop"], sh["mon"], len(sh["hs"]), 0))
            continue
        for h in sh["hs"]:
            i = theo_ma.get(h["ma"]) if h["ma"] else None
            cach = "mã HS"
            if i is None:
                ung = theo_ten.get((_lop(sh["lop"]), _k(h["ten"])), [])
                if len(ung) > 1 and h["ngay"]:
                    ung = [j for j in ung if b.at[j, "_ngay"] == h["ngay"]]
                i = ung[0] if len(ung) == 1 else None
                cach = "tên + lớp" if i is not None else ""
                if len(ung) > 1:
                    cach = "trùng"
            o = ws.cell(h["dong"], sh["cot"]["ck"])
            cu = o.value
            dong = dict(Sheet=ws.title, Lớp=sh["lop"], Môn=sh["mon"], STT=h["stt"],
                        **{"Mã học sinh": h["ma"], "Họ và tên": h["ten"], "Điểm CK": None, "Kết quả": ""})
            if i is None:
                dong["Kết quả"] = ("⚠️ Trùng tên trong lớp, không có mã HS khớp — chưa điền" if cach == "trùng"
                                   else "⚠️ Không có trong bảng điểm — chưa điền")
                bc.append(dong)
                continue
            dung.add(i)
            v = b.at[i, cot_d]
            d = _so(v)
            if d is None:
                dong["Kết quả"] = ("⚠️ Vắng thi — để trống" if gd._gon(v) == gd.VANG else
                                   "⚠️ Không có điểm thi — để trống" if _trong(v) else f"⚠️ Điểm không hợp lệ '{v}' — để trống")
                bc.append(dong)
                continue
            d = int(d) if d.is_integer() else round(d, 2)
            dong["Điểm CK"] = d
            cu_s = _so(cu)
            if _trong(cu):
                o.value = d
                n_dien += 1
                dong["Kết quả"] = "✅ Đã điền" + (" (khớp theo tên)" if cach != "mã HS" else "")
            elif cu_s is not None and abs(cu_s - d) < 1e-9:
                dong["Kết quả"] = "✅ Đã có sẵn, trùng điểm"
            elif ghi_de:
                o.value = d
                n_dien += 1
                dong["Kết quả"] = f"🔁 Ghi đè (điểm cũ {cu})"
            else:
                dong["Kết quả"] = f"⚠️ Ô CK đã có điểm khác ({cu}) — giữ nguyên"
            if cach == "mã HS" and b.at[i, "_lop"] != _lop(sh["lop"]):
                dong["Kết quả"] += f" · ⚠️ bảng điểm ghi lớp {b.at[i, 'Lớp']}"
            if round(d, 1) != d:
                dong["Kết quả"] += " · ℹ️ điểm có 2 chữ số thập phân"
            bc.append(dong)
        # Cột ĐTB môn học kì: để trống (vnEdu tự tính) — file chỉ mang điểm CK, không kèm TBM
        if "dtb" in sh["cot"]:
            for h in sh["hs"]:
                ws.cell(h["dong"], sh["cot"]["dtb"]).value = None
        # học sinh có điểm trong bảng nhưng không có trong sheet vnEdu
        lop_k = _lop(sh["lop"])
        for i in b.index[(b["_lop"] == lop_k) & ~b.index.isin(list(dung))]:
            if _so(b.at[i, cot_d]) is not None:
                bc.append(dict(Sheet=ws.title, Lớp=sh["lop"], Môn=sh["mon"], STT=None,
                               **{"Mã học sinh": b.at[i, "_ma"], "Họ và tên": b.at[i, "Họ và tên"],
                                  "Điểm CK": _so(b.at[i, cot_d]),
                                  "Kết quả": "❌ Có điểm thi nhưng không có tên trong file vnEdu — chưa điền"}))
        tom.append((ws.title, sh["lop"], sh["mon"], len(sh["hs"]), n_dien))
    if not tom:
        raise ValueError(f"{ten_file or 'File'}: không thấy sheet sổ điểm vnEdu (cần dòng tiêu đề 'Mã học sinh' · "
                         "'Họ và tên' · 'ĐĐGck').")
    out = io.BytesIO()
    wb.save(out)
    bc = pd.DataFrame(bc)
    if not bc.empty:
        bc["STT"] = pd.to_numeric(bc["STT"], errors="coerce").astype("Int64")
    return {"file": out.getvalue(), "bao_cao": bc, "sheet": tom, "xls": la_xls}


def ten_file_ra(ten: str) -> str:
    goc = re.sub(r"\.(xlsx|xls|xlsm)$", "", ten or "so_diem", flags=re.I)
    return f"{goc}_da_dien_CK.xlsx"


# ---------------------------------------------------------------------
# Gộp theo môn: 1 file / môn cho toàn trường (mỗi lớp 1 sheet)
# ---------------------------------------------------------------------
def _thu_tu_lop(lop: str):
    so = [int(x) for x in re.findall(r"\d+", str(lop))]
    return (so[0] if so else 99, re.sub(r"\d+", "", str(lop)), so[1:] if len(so) > 1 else [])


def _chep_sheet(src, dst):
    from copy import copy
    for row in src.iter_rows():
        for o in row:
            if o.__class__.__name__ == "MergedCell":
                continue
            n = dst.cell(o.row, o.column, o.value)
            if o.has_style:
                n.font, n.border, n.fill = copy(o.font), copy(o.border), copy(o.fill)
                n.number_format, n.alignment, n.protection = o.number_format, copy(o.alignment), copy(o.protection)
    for rg in src.merged_cells.ranges:
        dst.merge_cells(str(rg))
    for k, d in src.column_dimensions.items():
        dst.column_dimensions[k].width = d.width
        dst.column_dimensions[k].hidden = d.hidden
    for k, d in src.row_dimensions.items():
        if d.height:
            dst.row_dimensions[k].height = d.height
    dst.sheet_format = copy(src.sheet_format)
    dst.page_setup.orientation = src.page_setup.orientation
    dst.freeze_panes = src.freeze_panes


def gop_theo_mon(ket_qua: list[tuple[str, dict]]) -> dict:
    """ket_qua: [(tên file, kết quả dien_ck)] -> {tên môn: (tên file ra, bytes, [lớp])}.
    Mỗi môn 1 file, mỗi lớp 1 sheet (giữ nguyên tên sheet vnEdu), sắp theo khối – lớp."""
    from openpyxl import Workbook, load_workbook
    nhom: dict[str, list] = {}
    for _, r in ket_qua:
        wb = load_workbook(io.BytesIO(r["file"]))
        for ws_name, lop, mon, _n, _d in r["sheet"]:
            k = khoa_mon(mon)
            nhom.setdefault(k, []).append((lop, mon, wb[ws_name]))
    ra = {}
    for k, ds in nhom.items():
        ds.sort(key=lambda x: _thu_tu_lop(x[0]))
        wb = Workbook()
        wb.remove(wb.active)
        da = set()
        lop_ds = []
        for lop, mon, ws in ds:
            ten = ws.title[:31]
            i = 2
            while ten in da:
                ten = f"{ws.title[:28]}_{i}"
                i += 1
            da.add(ten)
            _chep_sheet(ws, wb.create_sheet(ten))
            lop_ds.append(lop)
        ten_mon = gd.ten_mon_hien(k, ds[0][1].title())
        slug = re.sub(r"[^A-Za-z0-9]+", "_", gd._bo_dau(ten_mon)).strip("_") or k
        out = io.BytesIO()
        wb.save(out)
        ra[ten_mon] = (f"Diem_CK_{slug}_toan_truong.xlsx", out.getvalue(), lop_ds)
    return ra
