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


# ---------------------------------------------------------------------------
# In LỊCH KIỂM TRA TỪNG LỚP theo mẫu bảng đen của trường (assets/mau_lich_kiem_tra.pdf):
# mỗi lớp mỗi tuần 1 trang, cột Thứ 2 → Thứ 6, dòng Tiết 1–9; ô thi (gộp nhiều tiết) tô màu, ô ghi chú, môn học
# bình thường theo thời khoá biểu.
# ---------------------------------------------------------------------------
_MAU_COT = [(274, 423), (444, 593), (618, 768), (788, 937), (962, 1111)]
_MAU_DONG = {1: (273, 302), 2: (314, 343), 3: (357, 386), 4: (399, 428), 5: (442, 471),
             6: (529, 558), 7: (567, 596), 8: (605, 634), 9: (643, 672)}
_MAU_TAG = (1031, 31, 1153, 68)
_MAU_TIEU_DE = (404, 8, 909, 72)
MAU_KIEU = {   # loại ô -> (màu nền, màu viền, màu chữ)
    "thi": ((1.0, 0.93, 0.62), (0.85, 0.55, 0.0), (0.05, 0.10, 0.35)),
    "chung": ((1.0, 0.84, 0.70), (0.85, 0.35, 0.05), (0.05, 0.10, 0.35)),
    "lc": ((0.86, 0.95, 0.82), (0.20, 0.55, 0.20), (0.05, 0.10, 0.35)),
    "ktlop": ((0.88, 0.90, 1.0), (0.30, 0.35, 0.85), (0.05, 0.10, 0.35)),
    "ghi": ((0.80, 0.93, 0.99), (0.25, 0.55, 0.78), (0.08, 0.22, 0.40)),
    "tkb": ((0.97, 0.98, 1.0), (0.62, 0.70, 0.86), (0.20, 0.26, 0.40)),
}


def pdf_lich_lop(trang: list[dict], nen: str, font: str, font_dam: str, tieu_de: str = "LỊCH KIỂM TRA CUỐI HKI",
                 nam_hoc: str = "") -> bytes:
    """trang: [{"lop", "ngay": [5 nhãn 'dd.mm' Thứ 2..6], "khoi": {cột: [{"tu", "den", "chinh", "phu", "loai"}]},
    "ghi_chu": [str]}] -> PDF (mỗi phần tử 1 trang)."""
    import pymupdf
    nen_doc = pymupdf.open(nen)
    f_t, f_d = pymupdf.Font(fontfile=font), pymupdf.Font(fontfile=font_dam)
    ra = pymupdf.open()

    def _vua(txt, f, co, rong):
        while co > 6 and f.text_length(txt, fontsize=co) > rong:
            co -= 0.5
        return co

    def _giua(pg, rect, dong, mau):
        """dong: [(chữ, font_name, font_obj, cỡ)] -> vẽ giữa rect theo chiều dọc."""
        tong = sum(c * 1.18 for *_, c in dong)
        y = (rect[1] + rect[3]) / 2 - tong / 2
        for txt, ten_f, f, co in dong:
            y += co * 1.0
            w = f.text_length(txt, fontsize=co)
            pg.insert_text(((rect[0] + rect[2]) / 2 - w / 2, y), txt, fontname=ten_f, fontsize=co, color=mau)
            y += co * 0.18
    def _toi(m, k):
        return tuple(max(0.0, min(1.0, x * k)) for x in m)

    def hop3d(pg, r, nen_m, vien_m=None, bo=0.22, noi=3.0):
        """Ô nổi 3D: bóng đổ + gờ đáy đậm + mặt ô + vệt sáng nửa trên."""
        sh = pg.new_shape()
        sh.draw_rect(r + (3, 4, 3, 4), radius=bo)
        sh.finish(fill=(0, 0, 0), color=None, fill_opacity=0.35)
        sh.draw_rect(r + (0, noi, 0, noi), radius=bo)
        sh.finish(fill=_toi(nen_m, 0.68), color=None)
        sh.draw_rect(r, radius=bo)
        sh.finish(fill=nen_m, color=vien_m or _toi(nen_m, 0.8), width=0.9)
        sh.draw_rect(pymupdf.Rect(r.x0 + 2.5, r.y0 + 1.6, r.x1 - 2.5, r.y0 + r.height * 0.46), radius=bo)
        sh.finish(fill=(1, 1, 1), color=None, fill_opacity=0.42)
        sh.commit()

    def o_trong(pg, r):
        sh = pg.new_shape()
        sh.draw_rect(r, radius=0.22)
        sh.finish(fill=(1, 1, 1), color=(1, 1, 1), width=0.6, fill_opacity=0.07, stroke_opacity=0.35, dashes="[3 3] 0")
        sh.commit()
    for t in trang:
        pg = ra.new_page(width=nen_doc[0].rect.width, height=nen_doc[0].rect.height)
        pg.show_pdf_page(pg.rect, nen_doc, 0)
        pg.insert_font(fontname="vn", fontfile=font)
        pg.insert_font(fontname="vnb", fontfile=font_dam)
        # tiêu đề (bóng xanh + chữ trắng), năm học, tên lớp
        x0, y0, x1, y1 = _MAU_TIEU_DE
        co = _vua(tieu_de, f_d, 34, x1 - x0)
        w = f_d.text_length(tieu_de, fontsize=co)
        xt = (x0 + x1) / 2 - w / 2
        pg.insert_text((xt + 2, 58 + 3), tieu_de, fontname="vnb", fontsize=co, color=(0.17, 0.50, 0.68))
        pg.insert_text((xt, 58), tieu_de, fontname="vnb", fontsize=co, color=(1, 1, 1))
        if nam_hoc:
            w = f_d.text_length(nam_hoc, fontsize=19)
            pg.insert_text(((x0 + x1) / 2 - w / 2, 93), nam_hoc, fontname="vnb", fontsize=19, color=(1, 0.79, 0.02))
        ten = f"LỚP {t['lop']}"
        co = _vua(ten, f_d, 17, _MAU_TAG[2] - _MAU_TAG[0] - 8)
        _giua(pg, _MAU_TAG, [(ten, "vnb", f_d, co)], (0.07, 0.14, 0.42))
        for j, nhan in enumerate(t["ngay"][:5]):
            cx = sum(_MAU_COT[j]) / 2
            w = f_d.text_length(nhan, fontsize=15)
            pg.insert_text((cx - w / 2, 248), nhan, fontname="vnb", fontsize=15, color=(1, 1, 1))
        truc = {int(k): v for k, v in (t.get("gio") or {}).items() if v}
        co_tiet = set(truc) | {p for v in t["khoi"].values() for b in v for p in range(b["tu"], b["den"] + 1)}
        # cột thời gian (thay cho "Tiết n") + nhãn buổi
        for p, (ry0, ry1) in _MAU_DONG.items():
            if p not in co_tiet:
                continue
            r = pymupdf.Rect(150, ry0, 258, ry1)
            hop3d(pg, r, (1.0, 0.82, 0.30), (0.80, 0.55, 0.05), bo=0.45, noi=2.5)
            nhan = truc.get(p, "").replace("–", " – ") or f"Tiết {p}"
            _giua(pg, r, [(nhan, "vnb", f_d, _vua(nhan, f_d, 12, r.width - 10))], (0.07, 0.14, 0.42))
        for nhan, (a_, b_) in (("SÁNG", (1, 5)), ("CHIỀU", (6, 9))):
            ds = [p for p in range(a_, b_ + 1) if p in co_tiet]
            if not ds:
                continue
            y_a, y_b = _MAU_DONG[ds[0]][0], _MAU_DONG[ds[-1]][1]
            pg.draw_line((138, y_a + 2), (138, y_b - 2), color=(1, 1, 1), width=1.2, stroke_opacity=0.6)
            co = _vua(nhan, f_d, 14, 48)
            w = f_d.text_length(nhan, fontsize=co)
            pg.insert_text((112 - w / 2, (y_a + y_b) / 2 + 5), nhan, fontname="vnb", fontsize=co, color=(1, 1, 1))
        # nghỉ trưa
        r = pymupdf.Rect(_MAU_COT[0][0], 486, _MAU_COT[-1][1], 515)
        hop3d(pg, r, (0.98, 0.99, 1.0), (0.55, 0.65, 0.85), bo=0.4)
        nt = "NGHỈ TRƯA"
        if truc.get(5) and truc.get(6):
            nt += f"   {truc[5].split('–')[-1].strip()} – {truc[6].split('–')[0].strip()}"
        _giua(pg, r, [(nt, "vnb", f_d, 15)], (0.07, 0.14, 0.42))
        # ô từng ngày
        for j in range(5):
            cx0, cx1 = _MAU_COT[j]
            khoi_ds = t["khoi"].get(j, [])
            da_co = {p for b in khoi_ds for p in range(b["tu"], b["den"] + 1)}
            for p in sorted(co_tiet - da_co):
                o_trong(pg, pymupdf.Rect(cx0, *_MAU_DONG[p][:1], cx1, _MAU_DONG[p][1]))
            for b in khoi_ds:
                tu, den = max(1, b["tu"]), min(9, b["den"])
                if tu > den:
                    continue
                if tu <= 5 < den:   # không gộp qua giờ nghỉ trưa
                    den = 5
                ry0, ry1 = _MAU_DONG[tu][0], _MAU_DONG[den][1]
                loai = b.get("loai", "tkb")
                nen_m, vien_m, chu_m = MAU_KIEU.get(loai, MAU_KIEU["tkb"])
                r = pymupdf.Rect(cx0, ry0, cx1, ry1)
                hop3d(pg, r, nen_m, vien_m, bo=0.16 if den > tu else 0.3)
                cao = ry1 - ry0
                gio_o = str(b.get("gio") or "")
                lech = gio_o and gio_o != truc.get(tu)   # ngày này giờ khác cột thời gian
                if cao > 35:
                    dong = [(b["chinh"], "vnb", f_d, _vua(b["chinh"], f_d, 12.5, cx1 - cx0 - 8))]
                    for p_ in str(b.get("phu") or "").split("\n")[: max(1, int((cao - 18) // 12))]:
                        if p_:
                            dong.append((p_, "vn", f_t, _vua(p_, f_t, 9, cx1 - cx0 - 8)))
                else:
                    phu = re.sub(r"\s*\(có mặt[^)]*\)", "", str(b.get("phu") or "").split("\n")[0]).strip()
                    if loai == "tkb" or not phu:
                        phu = gio_o.replace("–", " – ") if lech else ""
                    txt = f"{b['chinh']} · {phu}" if phu else b["chinh"]
                    dong = [(txt, "vnb", f_d, _vua(txt, f_d, 10.5 if not phu else 9.5, cx1 - cx0 - 8))]
                _giua(pg, (cx0, ry0, cx1, ry1), dong, chu_m)
        # ghi chú dưới bảng
        y = 700
        for g in t.get("ghi_chu", [])[:5]:
            co = _vua(g, f_t, 10, 1111 - 110)
            pg.insert_text((110, y), g, fontname="vn", fontsize=co, color=(1, 1, 1))
            y += co + 4
    try:
        ra.subset_fonts()   # chỉ nhúng các chữ đã dùng -> file nhẹ
    except Exception:  # noqa: BLE001
        pass
    return ra.tobytes(garbage=3, deflate=True)



def ngay_cua(v):
    """'Thứ 5 17/12/2026' -> date | None."""
    import datetime as _dt
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(v or ""))
    return _dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None


def khoang_ngay(v) -> list:
    """'16-19/12/2026' -> [date 16, 17, 18, 19]."""
    import datetime as _dt
    m = re.search(r"(\d{1,2})\s*[-–]\s*(\d{1,2})/(\d{1,2})/(\d{4})", str(v or ""))
    if not m:
        d = ngay_cua(v)
        return [d] if d else []
    a, b, th, nam = map(int, m.groups())
    return [_dt.date(nam, th, x) for x in range(a, b + 1)]


def tach_ghi_chu(text: str) -> list[tuple[str, list[int], str]]:
    """'K.10+lớp 12C1 tiết 3.4.5 học bình thường' -> [(phạm vi, [3, 4, 5], 'học bình thường')]."""
    s = _o(text)
    ms = list(re.finditer(r"[Tt]iết\s*((?:\d\s*[,.]?\s*)+)", s))
    ra = []
    for i, m in enumerate(ms):
        pham_vi = s[(ms[i - 1].end() if i else 0):m.start()]
        if i:   # phạm vi là phần sau câu trước (sau dấu chấm / phẩy cuối)
            pham_vi = re.split(r"[.;]\s", pham_vi)[-1] if re.search(r"[.;]\s", pham_vi) else ""
        viec = s[m.end():(ms[i + 1].start() if i + 1 < len(ms) else len(s))].strip(" .;:,")
        viec = re.split(r"\.\s", viec)[0].strip(" .")
        tiet = [int(x) for x in re.findall(r"\d+", m.group(1)) if 1 <= int(x) <= 10]
        ra.append((pham_vi.strip(" .;:,"), tiet, viec))
    return ra


def ap_dung_cho(pham_vi: str, lop: str, khoi: int, khoi_buoi: list[int]) -> bool:
    """Phạm vi ghi chú ('K.10+lớp 12C1', 'K.THCS, K11 và lớp 10A5', '') có áp cho lớp này không."""
    pv = _o(pham_vi)
    if not pv:
        return khoi in khoi_buoi
    lop_ds = re.findall(r"(\d{1,2}[A-Za-z]\d{1,2}|\d{1,2}\.\d{1,2})", pv)
    if any(tn.khoa(l) == tn.khoa(lop) for l in lop_ds):
        return True
    con = pv
    for l in lop_ds:
        con = con.replace(l, " ")
    return khoi in tach_khoi(con)
