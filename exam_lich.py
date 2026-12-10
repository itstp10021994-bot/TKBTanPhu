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
_MAU_TAG = (1031, 31, 1153, 68)
_VUNG = (98, 1132)
_CO_GHI = 14.5   # cỡ chữ ghi chú
_GHI_RONG = 890   # bề rộng dòng ghi chú (tránh phấn + sách góc phải)   # chiều ngang vùng thẻ trên bảng đen
_MAU_TIEU_DE = (300, 8, 1010, 72)


_MAU_LOGO = (20, 21, 270, 73)   # ô logo + tên trường trên nền mẫu (đã xoá bản mờ trong ảnh nền)


def pdf_lich_lop(trang: list[dict], nen: str, font: str, font_dam: str, tieu_de: str = "LỊCH KIỂM TRA CUỐI HKI",
                 nam_hoc: str = "", logo: bytes | None = None, logo_mac_dinh: str | None = None) -> bytes:
    """Lịch kiểm tra gọn từng lớp trên nền bảng đen: mỗi ngày thi 1 cột, mỗi buổi thi 1 thẻ nổi 3D
    (giờ làm bài + môn), các ngày thi liên tiếp (tối đa 5 cột / dải). trang: [{"lop", "dai": [[{"thu", "ngay",
    "the": [{"gio", "mon", "co_mat"}]}]], "ghi_chu": [str]}] -> PDF (mỗi lớp 1 trang)."""
    import pymupdf
    nen_doc = pymupdf.open(nen)
    f_t, f_d = pymupdf.Font(fontfile=font), pymupdf.Font(fontfile=font_dam)
    ra = pymupdf.open()
    navy = (0.07, 0.14, 0.42)

    def _vua(txt, f, co, rong):
        while co > 6 and f.text_length(txt, fontsize=co) > rong:
            co -= 0.5
        return co

    def _giua(pg, rect, dong, mau):
        """dong: [(chữ, font_name, font_obj, cỡ, màu?)] -> vẽ giữa rect theo chiều dọc."""
        tong = sum(d_[3] * 1.22 for d_ in dong)
        y = (rect[1] + rect[3]) / 2 - tong / 2
        for d_ in dong:
            txt, ten_f, f, co = d_[:4]
            y += co * 1.0
            w = f.text_length(txt, fontsize=co)
            pg.insert_text(((rect[0] + rect[2]) / 2 - w / 2, y), txt, fontname=ten_f, fontsize=co,
                           color=d_[4] if len(d_) > 4 else mau)
            y += co * 0.22

    def _toi(m, k):
        return tuple(max(0.0, min(1.0, x * k)) for x in m)

    def hop3d(pg, r, nen_m, vien_m=None, bo=0.22, noi=3.0):
        """Thẻ nổi 3D: bóng đổ + gờ đáy đậm + mặt thẻ + vệt sáng nửa trên."""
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
        sh.draw_rect(r, radius=0.2)
        sh.finish(fill=(1, 1, 1), color=(1, 1, 1), width=0.6, fill_opacity=0.06, stroke_opacity=0.3, dashes="[3 3] 0")
        sh.commit()
    def _xuong_dong(txt, f, co, rong_, toi_da=2):
        """Chia chữ thành ≤ toi_da dòng vừa bề rộng ở cỡ co; không vừa -> None."""
        tu, dong, cur = str(txt).split(), [], ""
        for w_ in tu:
            thu_ = f"{cur} {w_}".strip()
            if f.text_length(thu_, fontsize=co) <= rong_ or not cur:
                cur = thu_
            else:
                dong.append(cur)
                cur = w_
        dong.append(cur)
        if len(dong) > toi_da or any(f.text_length(d_, fontsize=co) > rong_ for d_ in dong):
            return None
        return dong

    # CỠ CHỮ: mọi ô trong 1 trang (1 lớp) cùng cỡ; vừa bề ngang (tên dài xuống 2 dòng) và vừa thẻ thấp nhất trang
    _rong_the = (_VUNG[1] - (_VUNG[0] + 74) - 14 * 4) / 5 - 12

    def _la_sang(b):
        if "sang" in b:
            return bool(b["sang"])
        return (phut(str(b["gio"]).split("–")[0]) or 0) < 12 * 60

    def _co_trang(t):
        the_ = [b for da in t.get("dai", []) for c in da for b in c.get("the", [])]
        dai_ = t.get("dai", [])[:3]
        cao_min = 78.0
        for da in dai_:
            tong = sum(max([sum(1 for b in c["the"] if _la_sang(b) == s_) for c in da if not c.get("nghi")] + [1])
                       for s_ in (True, False))
            cao_min = min(cao_min, ((732 - 242) / len(dai_) - 8 - 30 - 16 - 8 * (tong - 2)) / tong)
        co_gio, co_mon = 11.0, 12.5
        for b in the_:
            while co_gio > 7 and f_d.text_length(str(b["gio"]), fontsize=co_gio) > _rong_the:
                co_gio -= 0.5
            while co_mon > 7 and _xuong_dong(b["mon"], f_d, co_mon, _rong_the) is None:
                co_mon -= 0.5
        while co_mon > 7:
            so_dong = max([len(_xuong_dong(b["mon"], f_d, co_mon, _rong_the) or [1]) for b in the_] + [1])
            if (co_gio + so_dong * co_mon) * 1.22 + 6 <= cao_min:
                break
            co_mon -= 0.5
            co_gio = max(7.0, min(co_gio, co_mon - 1))
        co_trong = 9.5
        for da in t.get("dai", []):
            for c in da:
                txt = c.get("trong") or "Học theo TKB"
                while co_trong > 7 and f_t.text_length(txt, fontsize=co_trong) > _rong_the + 2:
                    co_trong -= 0.5
        return co_gio, co_mon, min(8.5, co_gio - 2), co_trong
    for t in trang:
        CO_GIO, CO_MON, CO_PHU, CO_TRONG = _co_trang(t)
        pg = ra.new_page(width=nen_doc[0].rect.width, height=nen_doc[0].rect.height)
        pg.show_pdf_page(pg.rect, nen_doc, 0)
        pg.insert_font(fontname="vn", fontfile=font)
        pg.insert_font(fontname="vnb", fontfile=font_dam)
        # logo: logo trường tải lên (giữ tỉ lệ, canh giữa ô) hoặc logo gốc của mẫu
        try:
            if logo:
                pg.insert_image(pymupdf.Rect(12, 12, 108, 82), stream=logo, keep_proportion=True)
            elif logo_mac_dinh:   # logo vector/PNG nét: giữ tỉ lệ, canh trái trong ô
                lg = pymupdf.Pixmap(logo_mac_dinh)
                cao = _MAU_LOGO[3] - _MAU_LOGO[1]
                rong = min(_MAU_LOGO[2] - _MAU_LOGO[0], cao * lg.width / max(lg.height, 1))
                pg.insert_image(pymupdf.Rect(_MAU_LOGO[0], _MAU_LOGO[1], _MAU_LOGO[0] + rong, _MAU_LOGO[3]),
                                filename=logo_mac_dinh)
        except Exception:  # noqa: BLE001 - ảnh hỏng thì bỏ qua
            pass
        x0, y0, x1, y1 = _MAU_TIEU_DE
        co = _vua(tieu_de, f_d, 30, x1 - x0)
        w = f_d.text_length(tieu_de, fontsize=co)
        xt = (x0 + x1) / 2 - w / 2
        pg.insert_text((xt + 2, 47 + 2.5), tieu_de, fontname="vnb", fontsize=co, color=(0.02, 0.10, 0.35))
        pg.insert_text((xt, 47), tieu_de, fontname="vnb", fontsize=co, color=(1, 1, 1))
        if nam_hoc:
            w = f_d.text_length(nam_hoc, fontsize=16)
            pg.insert_text(((x0 + x1) / 2 - w / 2, 73), nam_hoc, fontname="vnb", fontsize=16, color=(1, 0.80, 0.10))
        ten = f"LỚP {t['lop']}"
        _giua(pg, _MAU_TAG, [(ten, "vnb", f_d, _vua(ten, f_d, 17, _MAU_TAG[2] - _MAU_TAG[0] - 8))], navy)
        dai = t.get("dai", [])[:3]
        # ghi chú (chữ to, tự xuống dòng, tránh góc phấn / sách bên phải)
        dong_ghi = []
        for g in t.get("ghi_chu", [])[:4]:
            dam = g.startswith("Ghi chú")
            f_g = f_d if dam else f_t
            # xuống dòng theo cụm (sau dấu ':' ',') để không tách "thời khoá biểu", "16/12"…
            tu_, cur = [c_ for c_ in re.split(r"(?<=[:,])\s+", str(g)) if c_], ""
            for w_ in tu_:
                thu_ = f"{cur} {w_}".strip()
                if f_g.text_length(thu_, fontsize=_CO_GHI) > _GHI_RONG and cur:
                    dong_ghi.append((cur, dam))
                    cur = w_
                else:
                    cur = thu_
            if cur:
                dong_ghi.append((cur, dam))
        dong_ghi = dong_ghi[:5]
        y_het = 732 - (_CO_GHI + 6) * len(dong_ghi)   # đáy vùng thẻ
        mau_thu = [(0.96, 0.75, 0.28), (0.65, 1.0, 0.76), (1.0, 0.45, 0.45), (1.0, 0.97, 0.48), (1.0, 0.67, 0.49)]
        gap = 14
        x_trai = _VUNG[0] + 74   # chừa cột nhãn SÁNG / CHIỀU
        rong = (_VUNG[1] - x_trai - gap * 4) / 5
        x_cot = [x_trai + j * (rong + gap) for j in range(5)]

        def _sang(b):
            if "sang" in b:   # thẻ thi theo tiết: buổi theo số tiết
                return bool(b["sang"])
            return (phut(str(b["gio"]).split("–")[0]) or 0) < 12 * 60
        # tiêu đề thứ (1 lần, song ngữ) — các tuần xếp trên / dưới, cột thẳng hàng Thứ 2 → Thứ 6
        thu_vn = ["THỨ HAI", "THỨ BA", "THỨ TƯ", "THỨ NĂM", "THỨ SÁU"]
        thu_en = ["MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY"]
        for j in range(5):
            cx = x_cot[j] + rong / 2
            co = _vua(thu_vn[j], f_d, 21, rong)
            w = f_d.text_length(thu_vn[j], fontsize=co)
            pg.insert_text((cx - w / 2 + 1.5, 218 + 2), thu_vn[j], fontname="vnb", fontsize=co, color=(0, 0, 0))
            pg.insert_text((cx - w / 2, 218), thu_vn[j], fontname="vnb", fontsize=co, color=mau_thu[j])
            w = f_d.text_length(thu_en[j], fontsize=10.5)
            pg.insert_text((cx - w / 2, 233), thu_en[j], fontname="vnb", fontsize=10.5, color=mau_thu[j],
                           fill_opacity=0.85)
        y_dau = 242
        cao_dai = (y_het - y_dau) / max(1, len(dai))
        for i, da in enumerate(dai):
            by0, by1 = y_dau + i * cao_dai + (4 if i else 0), y_dau + (i + 1) * cao_dai - 8
            if i:   # đường nét đứt phân cách 2 tuần (đậm hơn vạch sáng / chiều)
                pg.draw_line((_VUNG[0] - 6, by0 - 3), (_VUNG[1] + 6, by0 - 3), color=(1, 0.82, 0.30), width=1.6,
                             stroke_opacity=0.9, dashes="[9 5] 0")
            # dải tuần: nhãn tuần + ngày từng cột
            r = pymupdf.Rect(_VUNG[0], by0 + 2, _VUNG[1], by0 + 22)
            sh = pg.new_shape()
            sh.draw_rect(r, radius=0.5)
            sh.finish(fill=(1, 1, 1), color=None, fill_opacity=0.10)
            sh.commit()
            nhan_t = f"TUẦN {i + 1}"
            pg.insert_text((_VUNG[0] + 8, by0 + 16.5), nhan_t, fontname="vnb", fontsize=11, color=(1, 0.82, 0.30))
            for j, c in enumerate(da[:5]):
                cx = x_cot[j] + rong / 2
                w = f_d.text_length(c["ngay"], fontsize=13)
                pg.insert_text((cx - w / 2, by0 + 17), c["ngay"], fontname="vnb", fontsize=13, color=(1, 1, 1))
            hang = []
            for nhan, la_sang in (("SÁNG", True), ("CHIỀU", False)):
                k = max([sum(1 for b in c["the"] if _sang(b) == la_sang) for c in da if not c.get("nghi")] + [1])
                hang.append((nhan, la_sang, k))
            the_y0 = by0 + 30
            tong_k = sum(k for *_, k in hang)
            cao = min(78.0, (by1 - the_y0 - 16 - 8 * (tong_k - 2)) / tong_k)
            y = the_y0
            vung_hang = []
            for h_i, (nhan, la_sang, k) in enumerate(hang):
                hy0, hy1 = y, y + k * cao + (k - 1) * 8
                vung_hang.append((hy0, hy1))
                if h_i:   # vạch ngăn sáng / chiều
                    pg.draw_line((_VUNG[0], hy0 - 8), (_VUNG[1], hy0 - 8), color=(1, 1, 1), width=0.7,
                                 stroke_opacity=0.3, dashes="[5 4] 0")
                r = pymupdf.Rect(_VUNG[0], hy0, _VUNG[0] + 60, hy1)
                hop3d(pg, r, (1.0, 0.82, 0.30), (0.80, 0.55, 0.05), bo=0.25, noi=2.5)
                _giua(pg, r, [(nhan, "vnb", f_d, _vua(nhan, f_d, 12, 54)),
                              ("MORNING" if la_sang else "AFTERNOON", "vnb", f_d, _vua("AFTERNOON", f_d, 7, 54),
                               (0.45, 0.30, 0.05))], navy)
                y = hy1 + 16
            for j, c in enumerate(da[:5]):
                cx0, cx1 = x_cot[j], x_cot[j] + rong
                if c.get("nghi"):   # ngày đặc biệt (VD HS nghỉ, GV chấm bài): 1 thẻ cao cả sáng + chiều
                    r = pymupdf.Rect(cx0, vung_hang[0][0], cx1, vung_hang[-1][1])
                    hop3d(pg, r, (1.0, 1.0, 1.0), (0.85, 0.12, 0.12), bo=0.12)   # thẻ trắng, viền + chữ đỏ
                    phan = [x.strip() for x in re.split(r"[–\-|;\n]", str(c["nghi"]), maxsplit=1) if x.strip()]
                    dong = [(phan[0].upper(), "vnb", f_d, _vua(phan[0].upper(), f_d, 15, rong - 12), (0.82, 0.08, 0.08))]
                    for p_ in phan[1:]:
                        dong.append((p_, "vnb", f_d, _vua(p_, f_d, 11, rong - 12), navy))
                    _giua(pg, r, dong, navy)
                    continue
                for (hy0, hy1), (nhan, la_sang, k) in zip(vung_hang, hang):
                    ds = [b for b in c["the"] if _sang(b) == la_sang]
                    if not ds:
                        r = pymupdf.Rect(cx0, hy0, cx1, hy0 + min(cao, 40))
                        o_trong(pg, r)
                        txt = c.get("trong") or "Học theo TKB"
                        _giua(pg, r, [(txt, "vn", f_t, CO_TRONG)], (0.85, 0.92, 0.95))
                        continue
                    for kk, b in enumerate(ds):
                        r = pymupdf.Rect(cx0, hy0 + kk * (cao + 8), cx1, hy0 + kk * (cao + 8) + cao)
                        if b.get("phu"):   # môn phụ: thẻ xanh nhạt
                            hop3d(pg, r, (0.82, 0.93, 1.0), (0.25, 0.50, 0.85), bo=0.16)
                        else:
                            hop3d(pg, r, (1.0, 0.95, 0.70), (0.85, 0.55, 0.0), bo=0.16)
                        dong = [(b["gio"], "vnb", f_d, CO_GIO, (0.70, 0.25, 0.0))]
                        dong += [(d_, "vnb", f_d, CO_MON) for d_ in (_xuong_dong(b["mon"], f_d, CO_MON, _rong_the)
                                                                      or [b["mon"]])]
                        con_cho = cao - sum(x[3] * 1.22 for x in dong) - 6
                        if b.get("ghi") and con_cho >= CO_PHU * 1.22:   # môn phụ theo tiết: ghi "Tiết 7"
                            dong.append((b["ghi"], "vn", f_t, CO_PHU, (0.20, 0.35, 0.60)))
                        elif b.get("co_mat") and con_cho >= CO_PHU * 1.22:
                            dong.append((f"có mặt {b['co_mat']}", "vn", f_t, CO_PHU, (0.30, 0.36, 0.45)))
                        _giua(pg, r, dong, navy)
        if dong_ghi:   # ghi chú canh giữa bảng, có vạch ngăn phía trên
            cx_g = (_VUNG[0] + _VUNG[1]) / 2
            pg.draw_line((cx_g - 300, y_het - 2), (cx_g + 300, y_het - 2), color=(1, 0.88, 0.45), width=0.8,
                         stroke_opacity=0.5, dashes="[6 4] 0")
        y = y_het + _CO_GHI + 6
        for txt, dam in dong_ghi:
            f_g = f_d if dam else f_t
            w = f_g.text_length(txt, fontsize=_CO_GHI)
            pg.insert_text(((_VUNG[0] + _VUNG[1]) / 2 - w / 2, y), txt, fontname="vnb" if dam else "vn",
                           fontsize=_CO_GHI, color=(1, 0.88, 0.45) if dam else (1, 1, 1))
            y += _CO_GHI + 6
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


def anh_tu_pdf(pdf: bytes, ten_lop: list[str], dinh_dang: str = "PNG", dpi: int = 150) -> tuple[bytes, str, str]:
    """PDF lịch từng lớp -> ảnh mỗi trang 1 lớp (≈2550×1820). 1 lớp -> 1 file ảnh; nhiều lớp -> file .zip.
    Vẽ trang bằng PyMuPDF, nén ảnh bằng Pillow (nhanh hơn nhiều) song song nhiều luồng. Trả (dữ liệu, tên file, mime)."""
    import io
    import zipfile
    from concurrent.futures import ThreadPoolExecutor
    import pymupdf
    from PIL import Image
    duoi = "png" if dinh_dang.upper() == "PNG" else "jpg"
    doc = pymupdf.open(stream=pdf, filetype="pdf")

    def _nen(pix_info):
        w, h, mau = pix_info
        im = Image.frombytes("RGB", (w, h), mau)
        b = io.BytesIO()
        if duoi == "png":
            im.save(b, "PNG", compress_level=1)
        else:
            im.save(b, "JPEG", quality=90, optimize=False)
        return b.getvalue()
    thong_tin = []
    for pg in doc:
        pix = pg.get_pixmap(dpi=dpi, alpha=False)
        thong_tin.append((pix.width, pix.height, bytes(pix.samples)))
    with ThreadPoolExecutor(max_workers=4) as ex:
        du_lieu = list(ex.map(_nen, thong_tin))
    anh = []
    for i, b in enumerate(du_lieu):
        ten = re.sub(r"[^\w.-]+", "_", str(ten_lop[i] if i < len(ten_lop) else i + 1))
        anh.append((f"lich_kiem_tra_{ten}.{duoi}", b))
    if len(anh) == 1:
        return anh[0][1], anh[0][0], "image/png" if duoi == "png" else "image/jpeg"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as z:
        for ten, b in anh:
            z.writestr(ten, b)
    return buf.getvalue(), f"lich_kiem_tra_tung_lop_{duoi}.zip", "application/zip"


COT_MON_PHU = ["Ngày", "Lớp", "Khối", "Môn", "Tiết", "Có mặt", "Bắt đầu", "Kết thúc"]


def _doc_ma_tran_tiet(raw: pd.DataFrame) -> pd.DataFrame:
    """Dạng ma trận (VD Thoi_gian_cac_mon_hoc_kiem_tra_tai_lop.xlsx): cột đầu 'Lớp', mỗi cột sau 1 môn, ô ghi
    'Tiết 7 (18/12)' -> mỗi ô 1 buổi (giờ tính sau theo thời gian biểu của lớp)."""
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    raw.columns = range(raw.shape[1])
    dau = None
    for i in range(min(len(raw), 15)):
        if tn.khoa(raw.iat[i, 0]).startswith("lop"):
            dau = i
            break
    if dau is None:
        return pd.DataFrame(columns=COT_MON_PHU)
    mon = {j: _o(raw.iat[dau, j]) for j in range(1, raw.shape[1]) if _o(raw.iat[dau, j])}
    ra = []
    for i in range(dau + 1, len(raw)):
        lop = _o(raw.iat[i, 0])
        if not lop:
            continue
        for j, m in mon.items():
            for t_, d_ in re.findall(r"[Tt]i[ếe]t\s*(\d{1,2})\s*\(?\s*(\d{1,2}/\d{1,2}(?:/\d{4})?)", _o(raw.iat[i, j])):
                ra.append({"Ngày": d_, "Lớp": lop, "Khối": "", "Môn": m, "Tiết": str(int(t_)), "Có mặt": "",
                           "Bắt đầu": "", "Kết thúc": ""})
    return pd.DataFrame(ra, columns=COT_MON_PHU)


def doc_lich_mon_phu(raw: pd.DataFrame) -> pd.DataFrame:
    """Lịch thi MÔN PHỤ (Tin học, Công nghệ…) — chỉ dùng in lịch kiểm tra từng lớp.
    Đọc được: (1) cùng mẫu file lịch chính (theo khối); (2) bảng có tiêu đề: Ngày · Lớp hoặc Khối · Môn ·
    Giờ ('07:30-08:15') hoặc Bắt đầu / Kết thúc (· Có mặt). -> DataFrame(COT_MON_PHU), Lớp/Khối ghi danh sách."""
    ma_tran = _doc_ma_tran_tiet(raw)   # dạng Lớp × Môn, ô 'Tiết 7 (18/12)'
    if len(ma_tran) >= 3:
        return ma_tran

    def _du_gio(df):
        return isinstance(df, pd.DataFrame) and not df.empty and (
            (df["Bắt đầu"].astype(str).str.len() > 0) & (df["Kết thúc"].astype(str).str.len() > 0)).mean() >= 0.5
    try:
        bang = _doc_bang_mon_phu(raw)
    except ValueError:
        bang = pd.DataFrame(columns=COT_MON_PHU)
    if _du_gio(bang):
        return bang
    try:
        lich, _, _ = doc_lich(raw)
    except Exception:  # noqa: BLE001
        lich = pd.DataFrame()
    if isinstance(lich, pd.DataFrame) and not lich.empty:
        ra = pd.DataFrame([{"Ngày": r["Ngày"], "Lớp": "", "Khối": str(r["Khối thi"]), "Môn": r["Môn"],
                            "Có mặt": r["Có mặt"], "Bắt đầu": r["Bắt đầu"], "Kết thúc": r["Kết thúc"]}
                           for _, r in lich.iterrows()], columns=COT_MON_PHU)
        if _du_gio(ra):
            return ra
    if not bang.empty:
        return bang
    raise ValueError("Không đọc được giờ thi — cần cột Giờ (VD 07:30 - 08:15) hoặc Bắt đầu / Kết thúc.")


def _doc_bang_mon_phu(raw: pd.DataFrame) -> pd.DataFrame:
    """Dạng bảng: Ngày · Lớp / Khối · Môn · Giờ hoặc Bắt đầu / Kết thúc (· Có mặt)."""
    raw = raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    raw.columns = range(raw.shape[1])
    dau = None
    for i in range(min(len(raw), 25)):
        h = [tn.khoa(x) for x in raw.iloc[i].tolist()]
        if any(x.startswith("ngay") for x in h) and any(x.startswith("mon") for x in h):
            dau = i
            break
    if dau is None:
        raise ValueError("Không thấy dòng tiêu đề có 'Ngày' và 'Môn'.")
    h = [tn.khoa(x) for x in raw.iloc[dau].tolist()]

    def cot(*ten):
        return next((j for j, x in enumerate(h) if any(x.startswith(t) for t in ten)), None)
    c_ngay, c_mon, c_lop, c_khoi = cot("ngay"), cot("mon"), cot("lop"), cot("khoi")
    c_bd, c_kt, c_cm, c_gio = cot("batdau", "giobatdau", "tinhgio"), cot("ketthuc", "gioketthuc"), cot("comat", "giocomat"), \
        cot("gio", "thoigian", "khunggio")
    ra, ngay_cu = [], ""
    for i in range(dau + 1, len(raw)):
        r = raw.iloc[i]
        mon = _o(r[c_mon]) if c_mon is not None else ""
        if not mon:
            continue
        ngay = _o(r[c_ngay]) if c_ngay is not None else ""
        if hasattr(r[c_ngay], "strftime"):
            ngay = r[c_ngay].strftime("%d/%m/%Y")
        ngay = ngay or ngay_cu
        ngay_cu = ngay
        bd = gio(r[c_bd]) if c_bd is not None else ""
        kt = gio(r[c_kt]) if c_kt is not None else ""
        if (not bd or not kt) and c_gio is not None:
            g = re.findall(r"\d{1,2}\s*[gh:]\s*\d{0,2}", _o(r[c_gio]).lower())
            if len(g) >= 2:
                bd, kt = gio(g[0]), gio(g[1])
        ra.append({"Ngày": ngay, "Lớp": _o(r[c_lop]) if c_lop is not None else "",
                   "Khối": _o(r[c_khoi]) if c_khoi is not None else "", "Môn": mon,
                   "Có mặt": gio(r[c_cm]) if c_cm is not None else "", "Bắt đầu": bd, "Kết thúc": kt})
    return pd.DataFrame(ra, columns=COT_MON_PHU)
