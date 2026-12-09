"""Lịch kiểm tra theo khối + khung giờ (đọc từ file lịch của trường, VD LICH_KIEM_TRA_CUOI_KI_1.xls).

Mỗi buổi thi: Ngày · Buổi · Môn · Khối thi · Số phòng · Thời gian · Giờ có mặt · Giờ bắt đầu · Giờ kết thúc · Ghi chú.
Phần 'kiểm tra tại lớp theo thời khoá biểu' (VD Công nghệ, Tin học…) giữ riêng để in kèm."""
from __future__ import annotations

import io
import re

import pandas as pd

import exam_tn as tn

COT_LICH = ["Ngày", "Buổi", "Môn", "Khối thi", "Số phòng", "Thời gian", "Có mặt", "Bắt đầu", "Kết thúc", "Ghi chú"]
THCS, THPT = [6, 7, 8, 9], [10, 11, 12]


def _o(v) -> str:
    return "" if tn._o_trong(v) else " ".join(str(v).split())


def gio(v) -> str:
    """'7g30' / '7h30' / '07:30' / 0.3125 (Excel) -> '07:30'."""
    if isinstance(v, (int, float)) and not tn._o_trong(v) and 0 <= float(v) < 1:
        phut = round(float(v) * 24 * 60)
        return f"{phut // 60:02d}:{phut % 60:02d}"
    s = _o(v).lower()
    m = re.search(r"(\d{1,2})\s*[gh:]\s*(\d{0,2})", s)
    return f"{int(m.group(1)):02d}:{int(m.group(2) or 0):02d}" if m else s


def phut(hhmm: str) -> int | None:
    m = re.match(r"(\d{1,2}):(\d{2})", str(hhmm or ""))
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None


def tach_khoi(v) -> list[int]:
    """'10, 11, 12' · 'K9, 12' · 'K.THCS' · 'K.THPT' · 'T.Tr' (toàn trường) -> [khối]."""
    s = tn.khoa(_o(v))
    if not s:
        return []
    if "ttr" in s or "toantruong" in s:
        return THCS + THPT
    ra = []
    if "thcs" in s:
        ra += THCS
    if "thpt" in s:
        ra += THPT
    ra += [int(x) for x in re.findall(r"\d{1,2}", _o(v)) if 6 <= int(x) <= 12]
    return sorted(set(ra))


def ghi_khoi(ds: list[int]) -> str:
    ds = sorted(set(ds))
    if ds == THCS + THPT:
        return "Toàn trường"
    if ds == THCS:
        return "THCS (6–9)"
    if ds == THPT:
        return "THPT (10–12)"
    return ", ".join(str(k) for k in ds)


def doc_lich(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """Bảng đọc từ file (header=None) -> (lịch chung, kiểm tra tại lớp theo TKB, ghi chú).
    Tự tìm dòng tiêu đề 'NGÀY THI … MÔN …', điền tiếp ô gộp (ngày, buổi), dừng ở mục II."""
    raw = raw.copy()
    raw.columns = range(raw.shape[1])
    dau = None
    for i in range(min(len(raw), 30)):
        hang = [tn.khoa(_o(x)) for x in raw.iloc[i].tolist()]
        if any("ngay" in h for h in hang) and any(h.startswith("mon") for h in hang):
            dau = i
            break
    if dau is None:
        raise ValueError("Không tìm thấy dòng tiêu đề có 'NGÀY THI' và 'MÔN' trong file.")
    tieu_de = [tn.khoa(_o(x)) for x in raw.iloc[dau].tolist()]

    def cot(*mau, tranh=()):
        for j, h in enumerate(tieu_de):
            if any(m in h for m in mau) and not any(t in h for t in tranh):
                return j
        return None
    c = {"Ngày": cot("ngay"), "Buổi": cot("buoi"), "Môn": cot("mon"), "Khối thi": cot("khoi"),
         "Số phòng": cot("sophong", "phong"), "Thời gian": cot("thoigian", "thoiluong"),
         "Có mặt": cot("comat"), "Bắt đầu": cot("tinhgio", "batdau", "phatde"), "Kết thúc": cot("ketthuc"),
         "Ghi chú": cot("ghichu")}
    lich, tai_lop, ngay, buoi = [], [], "", ""
    muc_ii = False
    for i in range(dau + 1, len(raw)):
        hang = raw.iloc[i].tolist()
        dau_hang = tn.khoa(_o(hang[0]))
        if re.match(r"^(ii|2)\b", _o(hang[0]).lower()) or dau_hang.startswith("ii"):
            muc_ii = True
            continue
        if dau_hang.startswith("luuy"):
            break
        gt = {k: (hang[j] if j is not None and j < len(hang) else None) for k, j in c.items()}
        if muc_ii:
            o_ = [_o(x) for x in hang if _o(x)]
            if len(o_) >= 2:
                tai_lop.append({"Thời gian": o_[0], "Khối": ghi_khoi(tach_khoi(o_[1])) if tach_khoi(o_[1]) else o_[1],
                                "Môn kiểm tra tại lớp (theo TKB)": o_[-1]})
            continue
        if _o(gt["Ngày"]):
            ngay = _o(gt["Ngày"]).replace(" / ", " ").replace("/ ", " ")
        if _o(gt["Buổi"]):
            buoi = _o(gt["Buổi"])
        mon = _o(gt["Môn"])
        if not mon:
            continue
        so = pd.to_numeric(_o(gt["Số phòng"]), errors="coerce")
        lich.append({"Ngày": ngay, "Buổi": buoi, "Môn": mon, "Khối thi": ghi_khoi(tach_khoi(gt["Khối thi"])),
                     "Số phòng": int(so) if pd.notna(so) else None,
                     "Thời gian": _o(gt["Thời gian"]).replace("'", " phút").replace("  ", " ").strip(),
                     "Có mặt": gio(gt["Có mặt"]), "Bắt đầu": gio(gt["Bắt đầu"]), "Kết thúc": gio(gt["Kết thúc"]),
                     "Ghi chú": _o(gt["Ghi chú"])})
    df = pd.DataFrame(lich, columns=COT_LICH)
    tl = pd.DataFrame(tai_lop, columns=["Thời gian", "Khối", "Môn kiểm tra tại lớp (theo TKB)"])
    return df, tl, [f"Đọc được {len(df)} buổi thi theo lịch chung, {len(tl)} dòng kiểm tra tại lớp theo TKB."]


def lich_theo_khoi(lich: pd.DataFrame, khoi: int) -> pd.DataFrame:
    """Các buổi thi của 1 khối (theo thứ tự ngày, giờ)."""
    if lich is None or lich.empty:
        return pd.DataFrame(columns=COT_LICH)
    m = lich["Khối thi"].map(lambda v: khoi in tach_khoi(v.replace("Toàn trường", "T.Tr").replace("THCS (6–9)", "THCS")
                                                         .replace("THPT (10–12)", "THPT")))
    return lich[m].reset_index(drop=True)


def ca_thi(r) -> str:
    """Khoá 'ca' để phân công coi thi: ngày + giờ có mặt (2 buổi thi khác giờ trong cùng buổi là 2 ca)."""
    return f"{_o(r.get('Buổi'))} {_o(r.get('Có mặt')) or _o(r.get('Bắt đầu'))}".strip()


def chong_gio(a, b) -> bool:
    """2 buổi thi cùng ngày có chồng giờ (từ có mặt đến kết thúc) không."""
    if _o(a.get("Ngày")) != _o(b.get("Ngày")):
        return False
    a1, a2 = phut(a.get("Có mặt") or a.get("Bắt đầu")), phut(a.get("Kết thúc"))
    b1, b2 = phut(b.get("Có mặt") or b.get("Bắt đầu")), phut(b.get("Kết thúc"))
    if None in (a1, a2, b1, b2):
        return _o(a.get("Buổi")) == _o(b.get("Buổi"))
    return a1 < b2 and b1 < a2


def phan_cong_coi_thi(lich: pd.DataFrame, ds_gv: list[str], so_gt: int = 2, mon_gv: dict | None = None,
                      tranh_mon: bool = True, phong_theo_buoi: dict | None = None) -> tuple[pd.DataFrame, list[str]]:
    """Giám thị cho từng phòng của từng buổi thi trong lịch: không coi 2 buổi CHỒNG GIỜ, tránh môn mình dạy
    (nếu đủ người), chia đều số lượt. phong_theo_buoi: {chỉ số buổi: [tên phòng]} (mặc định Phòng 01…N)."""
    mon_gv = mon_gv or {}
    dem = {g: 0 for g in ds_gv}
    ban: dict = {g: [] for g in ds_gv}
    dong, canh_bao = [], []
    for i, r in lich.reset_index(drop=True).iterrows():
        so = int(r["Số phòng"]) if not tn._o_trong(r.get("Số phòng")) else 0
        phong = (phong_theo_buoi or {}).get(i) or [f"Phòng {k + 1:02d}" for k in range(so)]
        mon_k = tn.khoa(r["Môn"])
        for p in phong:
            chon = []
            for _ in range(so_gt):
                ung = [g for g in ds_gv if g not in chon and not any(chong_gio(r, x) for x in ban[g])]
                tot = [g for g in ung if not (tranh_mon and any(mon_k and (mon_k in tn.khoa(m) or tn.khoa(m) in mon_k)
                                                                for m in mon_gv.get(g, ()) if tn.khoa(m)))]
                ung = tot or ung
                if not ung:
                    canh_bao.append(f"{r['Ngày']} {r['Môn']} ({r['Khối thi']}) {p}: không đủ giám thị.")
                    break
                g = min(ung, key=lambda x: (dem[x], x))
                chon.append(g)
                dem[g] += 1
                ban[g].append(r)
            dong.append({"Ngày": r["Ngày"], "Buổi": r["Buổi"], "Giờ": f"{r['Có mặt']}–{r['Kết thúc']}",
                         "Môn": r["Môn"], "Khối thi": r["Khối thi"], "Phòng": p,
                         **{f"Giám thị {k + 1}": (chon[k] if k < len(chon) else "") for k in range(so_gt)}})
    return pd.DataFrame(dong), canh_bao


def xuat_lich_khoi(lich: pd.DataFrame, tai_lop: pd.DataFrame | None, ds_khoi: list[int], ten_truong: str = "",
                   ten_ky_thi: str = "") -> bytes:
    """Excel: mỗi khối 1 sheet lịch kiểm tra (ngày, buổi, môn, giờ có mặt / làm bài / kết thúc, ghi chú)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    b = io.BytesIO()
    mong = Side(style="thin", color="94A3B8")
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        for k in ds_khoi:
            df = lich_theo_khoi(lich, k)[["Ngày", "Buổi", "Môn", "Thời gian", "Có mặt", "Bắt đầu", "Kết thúc", "Ghi chú"]]
            df = df.rename(columns={"Có mặt": "Có mặt tại phòng", "Bắt đầu": "Tính giờ làm bài", "Kết thúc": "Kết thúc"})
            ten = f"Khoi_{k}"
            df.to_excel(w, sheet_name=ten, index=False, startrow=3)
            ws = w.sheets[ten]
            ws["A1"] = (ten_truong or "").upper()
            ws["A2"] = f"LỊCH KIỂM TRA {('— ' + ten_ky_thi.upper()) if ten_ky_thi else ''} — KHỐI {k}".replace("  ", " ")
            ws["A1"].font = Font(bold=True, size=11)
            ws["A2"].font = Font(bold=True, size=14, color="0369A1")
            for c in ws[4]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="0369A1")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
                for c in row:
                    c.border = Border(left=mong, right=mong, top=mong, bottom=mong)
                    if c.row > 4:
                        c.alignment = Alignment(vertical="center", wrap_text=True,
                                                horizontal="left" if c.column in (1, 3, 8) else "center")
            for col, rong in zip("ABCDEFGH", (18, 8, 18, 10, 12, 12, 10, 44)):
                ws.column_dimensions[col].width = rong
            if tai_lop is not None and not tai_lop.empty:
                r0 = ws.max_row + 2
                ws.cell(r0, 1, "Kiểm tra tại lớp theo thời khoá biểu:").font = Font(bold=True)
                for j, (_, t) in enumerate(tai_lop.iterrows(), 1):
                    ws.cell(r0 + j, 1, t.iloc[0])
                    ws.cell(r0 + j, 3, t.iloc[-1])
    return b.getvalue()
