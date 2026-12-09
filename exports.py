"""
Tiện ích xuất/nhập dữ liệu:
  - Excel (.xlsx) cho từng bảng nhập liệu (đọc/ghi qua pandas + openpyxl).
  - PDF cho thời khoá biểu kết quả (qua reportlab, font DejaVu Sans hỗ trợ
    đầy đủ dấu tiếng Việt, nhúng sẵn trong assets/ để chạy được cả khi
    deploy lên Streamlit Cloud).
"""

from __future__ import annotations

import io
import os

import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle,
)

ASSETS_DIR = os.path.join(os.path.dirname(__file__), "assets")

# Tông màu chủ đạo: xanh đậm (navy) + xám — dùng chung cho Excel lẫn PDF.
NAVY = "12294B"
NAVY_HEX = colors.HexColor(f"#{NAVY}")
ACCENT_HEX = colors.HexColor("#2C5282")
LIGHT_GRAY_HEX = colors.HexColor("#F2F4F7")
MID_GRAY_HEX = colors.HexColor("#D9DEE4")
TEXT_GRAY_HEX = colors.HexColor("#33404F")

_FONTS_READY = False


def _ensure_fonts():
    global _FONTS_READY
    if _FONTS_READY:
        return
    pdfmetrics.registerFont(TTFont("VN", os.path.join(ASSETS_DIR, "DejaVuSans.ttf")))
    pdfmetrics.registerFont(TTFont("VN-Bold", os.path.join(ASSETS_DIR, "DejaVuSans-Bold.ttf")))
    _FONTS_READY = True


# ---------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------
def df_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Data") -> bytes:
    """Xuất 1 DataFrame ra bytes .xlsx, có style header xanh đậm/chữ trắng."""
    safe_sheet = (sheet_name or "Data")[:31]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=safe_sheet)
        ws = writer.sheets[safe_sheet]
        header_fill = PatternFill("solid", fgColor=NAVY)
        header_font = Font(color="FFFFFF", bold=True)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        for col_cells in ws.columns:
            length = max(
                (len(str(c.value)) if c.value is not None else 0 for c in col_cells),
                default=8,
            )
            ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 3, 12), 48)
    return buf.getvalue()


# ---------------------------------------------------------------------
# PDF — thời khoá biểu kết quả
# ---------------------------------------------------------------------
from xml.sax.saxutils import escape as _xml_escape


BANG_MAU_MON = ["#E0F2FE", "#DCFCE7", "#FEF3C7", "#FCE7F3", "#EDE9FE", "#FFE4E6", "#CCFBF1", "#FEF9C3",
                "#E0E7FF", "#FFEDD5", "#ECFCCB", "#F3E8FF", "#CFFAFE", "#FAE8FF", "#E2E8F0", "#D1FAE5"]
VIEN_MAU_MON = ["#0284C7", "#16A34A", "#D97706", "#DB2777", "#7C3AED", "#E11D48", "#0D9488", "#CA8A04",
                "#4F46E5", "#EA580C", "#65A30D", "#9333EA", "#0891B2", "#C026D3", "#475569", "#059669"]


def _mau_mon(ten: str, bang: dict) -> int:
    """Mỗi môn 1 màu cố định trong trang (theo thứ tự gặp)."""
    if ten not in bang:
        bang[ten] = len(bang) % len(BANG_MAU_MON)
    return bang[ten]


def _ve_logo(c, x, y, r, logo: bytes | None):
    """Logo trường (ảnh tải lên) hoặc biểu tượng mặc định: huy hiệu tròn hình mái trường + quyển sách."""
    from reportlab.lib.utils import ImageReader
    if logo:
        try:
            c.saveState()
            c.setFillColor(colors.white)
            c.circle(x, y, r + 3, stroke=0, fill=1)
            c.drawImage(ImageReader(io.BytesIO(logo)), x - r, y - r, 2 * r, 2 * r, mask="auto",
                        preserveAspectRatio=True, anchor="c")
            c.restoreState()
            return
        except Exception:
            pass
    c.saveState()
    c.setFillColor(colors.white)
    c.circle(x, y, r, stroke=0, fill=1)
    c.setFillColor(colors.HexColor("#0284C7"))
    c.circle(x, y, r * 0.84, stroke=0, fill=1)
    c.setFillColor(colors.white)   # mái trường
    p = c.beginPath()
    p.moveTo(x - r * 0.55, y + r * 0.05); p.lineTo(x, y + r * 0.5); p.lineTo(x + r * 0.55, y + r * 0.05); p.close()
    c.drawPath(p, stroke=0, fill=1)
    c.rect(x - r * 0.42, y - r * 0.45, r * 0.84, r * 0.5, stroke=0, fill=1)
    c.setFillColor(colors.HexColor("#0284C7"))
    c.rect(x - r * 0.1, y - r * 0.45, r * 0.2, r * 0.3, stroke=0, fill=1)   # cửa
    c.circle(x, y + r * 0.2, r * 0.09, stroke=0, fill=1)
    c.restoreState()


def _chu_vua(c, text, font, size, max_w, min_size=6):
    while size > min_size and c.stringWidth(text, font, size) > max_w:
        size -= 0.5
    return size


def _xuong_dong(c, text, font, size, max_w, max_dong=3):
    from reportlab.lib.utils import simpleSplit
    dong = simpleSplit(text, font, size, max_w)
    if len(dong) > max_dong:
        dong = dong[:max_dong]
        dong[-1] = dong[-1].rstrip() + "…"
    return dong


from reportlab.lib.utils import ImageReader  # noqa: E402

_NEN_CACHE: dict = {}


def nen_mo(anh: bytes | None, W: float, H: float, do_dam: float = 0.32):
    """Ảnh nền 'chìm': cắt vừa khổ trang, pha trắng (do_dam = độ đậm còn lại) -> ImageReader (cache)."""
    if not anh:
        return None
    khoa = (hash(anh), round(W), round(H), do_dam)
    if khoa not in _NEN_CACHE:
        try:
            from PIL import Image
            im = Image.open(io.BytesIO(anh)).convert("RGB")
            ti_le = W / H
            w, h = im.size
            if w / h > ti_le:   # cắt 2 bên
                nw = int(h * ti_le); im = im.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
            else:               # cắt trên dưới (giữ phần giữa-trên: toà nhà)
                nh = int(w / ti_le); y0 = max(0, (h - nh) // 3); im = im.crop((0, y0, w, y0 + nh))
            im = im.resize((1600, int(1600 / ti_le)))
            im = Image.blend(Image.new("RGB", im.size, (255, 255, 255)), im, do_dam)
            b = io.BytesIO(); im.save(b, "JPEG", quality=80)
            _NEN_CACHE[khoa] = ImageReader(io.BytesIO(b.getvalue()))
        except Exception:  # noqa: BLE001 - ảnh lỗi thì in không nền
            _NEN_CACHE[khoa] = None
    return _NEN_CACHE[khoa]


def timetable_to_pdf_bytes(
    classes, config, lessons, day_names, teacher_id_to_name,
    dept_free_sessions=None, school_name: str = "",
    period_labels_by_class: dict | None = None,
    cell_times_by_class: dict | None = None,
    off_slots_by_class: dict | None = None,
    tien_to_tieu_de: str = "Lớp",
    ten_hien_thi=None,
    ten_mon=None,
    ap_dung_tu: str = "",
    gvcn_by_class: dict | None = None,
    logo: bytes | None = None,
    nen: bytes | None = None,
    phong=None,
    mon_cu_the=None,
    phu_theo_o: dict | None = None,
    thong_tin_by_class: dict | None = None,
    lop_day_by_class: dict | None = None,
) -> bytes:
    """Mỗi lớp (hoặc GV) 1 trang A4 ngang: băng tiêu đề có logo, bảng nổi 3D, màu theo môn, chú thích môn.
    ten_hien_thi(lesson): chỉ ghi chuỗi này (không tên GV); ten_mon(lesson): tên môn chuẩn (kèm tên GV bên dưới).
    cell_times_by_class / off_slots_by_class: giờ ghi trong ô / ô khối không học."""
    from reportlab.pdfgen import canvas as _cv
    _ensure_fonts()
    buf = io.BytesIO()
    W, H = landscape(A4)
    c = _cv.Canvas(buf, pagesize=(W, H))
    c.setTitle(("Thời khoá biểu " + (school_name or "")).strip())
    M = 1.0 * cm
    XANH, XANH_D, NAVY_ = colors.HexColor("#0EA5E9"), colors.HexColor("#0369A1"), colors.HexColor("#0B3A5B")
    days = list(config.days)
    periods = list(range(1, config.periods_per_day + 1))
    sang = [p for p in periods if p in config.morning_periods]
    chieu = [p for p in periods if p in config.afternoon_periods]
    khac = [p for p in periods if p not in sang and p not in chieu]
    la_lop = tien_to_tieu_de.strip().lower() == "lớp"
    anh_nen = nen_mo(nen, W, H)
    trong = 0.45 if anh_nen else 1.0   # có ảnh nền: bảng / ô hơi trong để ảnh hiện mờ phía dưới

    def _m(hex_, a=1.0):
        m_ = colors.HexColor(hex_)
        return colors.Color(m_.red, m_.green, m_.blue, alpha=a) if a < 1 else m_

    for c_obj in classes:
        if anh_nen is not None:
            c.drawImage(anh_nen, 0, 0, W, H)
        labels = (period_labels_by_class or {}).get(c_obj.id, {})
        times = (cell_times_by_class or {}).get(c_obj.id, {})
        off = (off_slots_by_class or {}).get(c_obj.id, set())
        o = {}
        for l in lessons:
            if c_obj.id in l.class_ids and l.day in days and l.period in periods:
                if ten_hien_thi is not None:
                    phu = (mon_cu_the(l) if mon_cu_the else "") or (phong(l) if phong else "") or ""
                    cu = o.get((l.day, l.period))
                    if cu and cu[0] == str(ten_hien_thi(l)):   # khung chạy lớp: gộp các môn cụ thể của lớp
                        phu = ", ".join(dict.fromkeys(x for x in (cu[1].split(", ") + [phu]) if x))
                    o[(l.day, l.period)] = (str(ten_hien_thi(l)), phu)
                else:
                    mon = str(ten_mon(l) if ten_mon else l.activity_name)
                    gv = ", ".join(teacher_id_to_name.get(t, t) for t in l.teacher_ids)
                    ct = mon_cu_the(l) if mon_cu_the else ""
                    if ct:   # môn chạy lớp: ghi môn cụ thể của GV (VD Bùi Công Dũng: Vật lí)
                        gv = f"{gv}: {ct}" if gv else ct
                    ph = phong(l) if phong else ""
                    if ph:
                        gv = f"{gv} · {ph}" if gv else ph
                    cu = o.get((l.day, l.period))
                    if cu and cu[0] == mon:   # môn chạy lớp: nhiều GV cùng giờ -> gộp "GV: môn cụ thể"
                        gv = "; ".join(dict.fromkeys([x for x in (cu[1].split("; ") + [gv]) if x]))
                    o[(l.day, l.period)] = (mon, gv)
        if phu_theo_o:   # TKB giáo viên: dòng phụ = lớp dạy (+ phòng) thay cho tên GV
            for (d, p) in list(o):
                if (c_obj.id, d, p) in phu_theo_o:
                    o[(d, p)] = (o[(d, p)][0], phu_theo_o[(c_obj.id, d, p)])
        # hàng bỏ trống hoàn toàn (không tiết, không giờ, không học) -> bỏ để bảng gọn
        def _co_dung(p):
            return any((d, p) in o or (d, p) in times or (d, p) not in off for d in days)
        hang = []
        for nhan, ds in (("BUỔI SÁNG", sang), ("BUỔI CHIỀU", chieu), ("", khac)):
            ds = [p for p in ds if _co_dung(p)]
            if ds:
                if nhan:
                    hang.append(("ngan", nhan))
                hang.extend(("tiet", p) for p in ds)

        # ---------- băng tiêu đề ----------
        hb = 2.55 * cm
        top = H - M
        c.setFillColor(colors.Color(0.04, 0.23, 0.36, alpha=0.18))   # bóng dưới băng
        c.roundRect(M + 2, top - hb - 3, W - 2 * M, hb, 14, stroke=0, fill=1)
        c.saveState()
        pb = c.beginPath(); pb.roundRect(M, top - hb, W - 2 * M, hb, 14); c.clipPath(pb, stroke=0)
        for i in range(24):   # nền chuyển màu xanh da trời
            t = i / 23
            c.setFillColor(colors.Color(0.012 + 0.21 * t, 0.41 + 0.33 * t, 0.63 + 0.31 * t))
            c.rect(M + (W - 2 * M) * i / 24, top - hb, (W - 2 * M) / 24 + 0.5, hb, stroke=0, fill=1)
        c.setFillColor(colors.Color(1, 1, 1, alpha=0.13))
        c.circle(W - M - 2.2 * cm, top + 0.2 * cm, 2.4 * cm, stroke=0, fill=1)
        c.circle(W - M - 9.5 * cm, top - hb - 0.5 * cm, 1.4 * cm, stroke=0, fill=1)
        c.setFillColor(colors.Color(1, 1, 1, alpha=0.10))
        c.rect(M, top - hb * 0.42, W - 2 * M, hb * 0.42, stroke=0, fill=1)
        c.restoreState()
        _ve_logo(c, M + 1.25 * cm, top - hb / 2, 0.85 * cm, logo)
        c.setFillColor(colors.white)
        c.setFont("VN-Bold", 21)
        c.drawString(M + 2.45 * cm, top - 1.05 * cm, "THỜI KHOÁ BIỂU" if la_lop else "THỜI KHOÁ BIỂU GIÁO VIÊN")
        c.setFont("VN", 10)
        dong2 = " · ".join(x for x in [school_name, f"Áp dụng từ {ap_dung_tu}" if ap_dung_tu else ""] if x)
        c.drawString(M + 2.47 * cm, top - 1.6 * cm, dong2 or "Năm học hiện hành")
        gvcn = (gvcn_by_class or {}).get(c_obj.id) or (gvcn_by_class or {}).get(c_obj.name) if la_lop else None
        tt_gv = (thong_tin_by_class or {}).get(c_obj.id)
        if tt_gv:
            c.setFont("VN", 9)
            c.setFillColor(colors.HexColor("#E0F2FE"))
            c.drawString(M + 2.47 * cm, top - 2.12 * cm, tt_gv)
        if gvcn:
            c.setFont("VN", 9)
            c.setFillColor(colors.HexColor("#E0F2FE"))
            c.drawString(M + 2.47 * cm, top - 2.12 * cm, f"Giáo viên chủ nhiệm: {gvcn}")
        # huy hiệu tên lớp / GV (thẻ trắng nổi)
        nhan_lon = f"LỚP {c_obj.name}" if la_lop else str(c_obj.name)
        bw = 6.2 * cm
        bx, by, bh = W - M - bw - 0.5 * cm, top - hb + 0.42 * cm, hb - 0.84 * cm
        c.setFillColor(colors.Color(0, 0.2, 0.35, alpha=0.25))
        c.roundRect(bx + 2, by - 3, bw, bh, 10, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.roundRect(bx, by, bw, bh, 10, stroke=0, fill=1)
        c.setFillColor(XANH_D)
        if not la_lop:
            c.setFont("VN", 7.5)
            c.drawCentredString(bx + bw / 2, by + bh - 0.42 * cm,
                                "GIÁO VIÊN" if "gv" in tien_to_tieu_de.lower() else tien_to_tieu_de.upper())
        fs = _chu_vua(c, nhan_lon, "VN-Bold", 20 if la_lop else 14, bw - 0.6 * cm)
        c.setFont("VN-Bold", fs)
        c.drawCentredString(bx + bw / 2, by + bh / 2 - fs / 3 - (2 if not la_lop else 0), nhan_lon)

        # ---------- bảng ----------
        y0 = top - hb - 0.45 * cm
        chan = 1.55 * cm + (0.45 * cm if (lop_day_by_class or {}).get(c_obj.id) else 0)   # chú thích + chân trang
        rong_tiet = 2.3 * cm
        x0 = M
        rong = W - 2 * M
        rong_ngay = (rong - rong_tiet) / max(len(days), 1)
        cao_dau, cao_ngan = 0.78 * cm, 0.5 * cm
        so_tiet = sum(1 for h in hang if h[0] == "tiet")
        so_ngan = len(hang) - so_tiet
        cao_o = max(min((y0 - M - chan - cao_dau - so_ngan * cao_ngan) / max(so_tiet, 1), 1.55 * cm), 0.62 * cm)
        cao_bang = cao_dau + so_ngan * cao_ngan + so_tiet * cao_o
        # bóng đổ 3D (nhiều lớp mờ dần) + khung bo góc
        for k, a in ((7, .05), (5, .07), (3, .10), (1.5, .14)):
            c.setFillColor(colors.Color(0.04, 0.23, 0.36, alpha=a))
            c.roundRect(x0 + k * 0.6, y0 - cao_bang - k, rong, cao_bang, 12, stroke=0, fill=1)
        c.setFillColor(colors.Color(1, 1, 1, alpha=trong))
        c.roundRect(x0, y0 - cao_bang, rong, cao_bang, 12, stroke=0, fill=1)
        # hàng tiêu đề ngày
        c.saveState()
        p_ = c.beginPath(); p_.roundRect(x0, y0 - cao_bang, rong, cao_bang, 12); c.clipPath(p_, stroke=0)
        c.setFillColor(XANH_D)
        c.rect(x0, y0 - cao_dau, rong, cao_dau, stroke=0, fill=1)
        c.setFillColor(colors.Color(1, 1, 1, alpha=0.12))
        c.rect(x0, y0 - cao_dau * 0.45, rong, cao_dau * 0.45, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.setFont("VN-Bold", 9.5)
        c.drawCentredString(x0 + rong_tiet / 2, y0 - cao_dau / 2 - 3.3, "Tiết")
        for j, d in enumerate(days):
            cx = x0 + rong_tiet + rong_ngay * (j + 0.5)
            ten_ngay = str(day_names.get(d, d))
            c.setFont("VN-Bold", _chu_vua(c, ten_ngay, "VN-Bold", 10, rong_ngay - 6))
            c.drawCentredString(cx, y0 - cao_dau / 2 - 3.4, ten_ngay)
        y = y0 - cao_dau
        mau = {}
        dem_mon = {}
        for loai, v in hang:
            if loai == "ngan":
                c.setFillColor(colors.HexColor("#E0F2FE"))
                c.rect(x0, y - cao_ngan, rong, cao_ngan, stroke=0, fill=1)
                c.setFillColor(XANH_D)
                c.setFont("VN-Bold", 7.5)
                c.drawString(x0 + 0.35 * cm, y - cao_ngan / 2 - 2.6, ("☀  " if "SÁNG" in v else "☾  ") + v)
                y -= cao_ngan
                continue
            p = v
            # cột tiết: số tiết trong vòng tròn + giờ
            c.setFillColor(_m("#F5FAFF", trong))
            c.rect(x0, y - cao_o, rong_tiet, cao_o, stroke=0, fill=1)
            nhan_t = labels.get(p, f"Tiết {p}")
            gio_t = nhan_t.split("(", 1)[1].rstrip(")") if "(" in nhan_t else ""
            c.setFillColor(XANH)
            c.circle(x0 + 0.5 * cm, y - cao_o / 2, 0.27 * cm, stroke=0, fill=1)
            c.setFillColor(colors.white)
            c.setFont("VN-Bold", 9)
            c.drawCentredString(x0 + 0.5 * cm, y - cao_o / 2 - 3.2, str(p))
            c.setFillColor(NAVY_)
            c.setFont("VN-Bold", 8)
            c.drawString(x0 + 0.9 * cm, y - cao_o / 2 + (1 if gio_t else -3), f"Tiết {p}")
            if gio_t:
                c.setFont("VN", 6.6)
                c.setFillColor(colors.HexColor("#E11D48"))
                c.drawString(x0 + 0.9 * cm, y - cao_o / 2 - 7, gio_t.replace("–", "-"))
            for j, d in enumerate(days):
                cx = x0 + rong_tiet + rong_ngay * j
                pad = 2.2
                if (d, p) in o:
                    mon, gv = o[(d, p)]
                    k = _mau_mon(mon, mau)
                    dem_mon[mon] = dem_mon.get(mon, 0) + 1
                    c.setFillColor(_m("#D4E3F0", 0.45 if anh_nen else 1))   # bóng ô (nổi nhẹ)
                    c.roundRect(cx + pad + 0.8, y - cao_o + pad - 1.2, rong_ngay - 2 * pad, cao_o - 2 * pad, 5, stroke=0, fill=1)
                    c.setFillColor(_m(BANG_MAU_MON[k], 0.8 if anh_nen else 1))
                    c.roundRect(cx + pad, y - cao_o + pad, rong_ngay - 2 * pad, cao_o - 2 * pad, 5, stroke=0, fill=1)
                    c.setFillColor(colors.HexColor(VIEN_MAU_MON[k]))
                    c.roundRect(cx + pad, y - cao_o + pad, 2.6, cao_o - 2 * pad, 1.3, stroke=0, fill=1)
                    gio = times.get((d, p), "")
                    fs = 9.5 if cao_o > 1.0 * cm else 8.2
                    dong = _xuong_dong(c, mon, "VN-Bold", fs, rong_ngay - 12, 2)
                    phu = [x for x in (gv, gio) if x]
                    tong_cao = len(dong) * (fs + 1) + len(phu) * 8
                    ty = y - cao_o / 2 + tong_cao / 2 - fs + 1
                    c.setFillColor(NAVY_)
                    c.setFont("VN-Bold", fs)
                    for dd in dong:
                        c.drawCentredString(cx + rong_ngay / 2 + 1, ty, dd)
                        ty -= fs + 1
                    for i_, (x_, mau_x) in enumerate(zip(phu, ["#475569", "#E11D48"] if gv else ["#E11D48"])):
                        lop_dam = (not la_lop) and gv and i_ == 0   # TKB GV: dòng lớp in đậm theo màu môn
                        f_, s_ = ("VN-Bold", 7.4) if lop_dam else ("VN", 6.8)
                        c.setFont(f_, s_)
                        c.setFillColor(colors.HexColor(VIEN_MAU_MON[k] if lop_dam else mau_x))
                        c.drawCentredString(cx + rong_ngay / 2 + 1, ty + 1,
                                            _xuong_dong(c, x_, f_, s_, rong_ngay - 10, 1)[0])
                        ty -= 8
                elif (d, p) in off:
                    c.setFillColor(_m("#F8FAFC", 0.55 if anh_nen else 1))
                    c.rect(cx, y - cao_o, rong_ngay, cao_o, stroke=0, fill=1)
                    c.setStrokeColor(colors.HexColor("#E2E8F0")); c.setLineWidth(0.5)
                    for t in range(-int(cao_o), int(rong_ngay), 9):
                        x1, y1 = cx + max(t, 0), y - cao_o + max(-t, 0)
                        x2 = cx + min(t + cao_o, rong_ngay)
                        c.line(x1, y1, x2, y1 + (x2 - x1))
                elif (d, p) in times:
                    c.setFont("VN", 6.8)
                    c.setFillColor(colors.HexColor("#94A3B8"))
                    c.drawCentredString(cx + rong_ngay / 2, y - cao_o / 2 - 2, times[(d, p)])
            c.setStrokeColor(colors.HexColor("#E2ECF5")); c.setLineWidth(0.6)
            c.line(x0, y - cao_o, x0 + rong, y - cao_o)
            y -= cao_o
        c.setStrokeColor(colors.HexColor("#E2ECF5")); c.setLineWidth(0.6)
        for j in range(len(days) + 1):
            xx = x0 + rong_tiet + rong_ngay * j
            c.line(xx, y0 - cao_dau, xx, y0 - cao_bang)
        c.restoreState()
        c.setStrokeColor(colors.HexColor("#BAE6FD")); c.setLineWidth(1)
        c.roundRect(x0, y0 - cao_bang, rong, cao_bang, 12, stroke=1, fill=0)

        # ---------- chú thích môn + chân trang ----------
        yc = y0 - cao_bang - 0.55 * cm
        xc = M
        c.setFont("VN-Bold", 8)
        c.setFillColor(NAVY_)
        tong = sum(dem_mon.values())
        c.drawString(xc, yc, f"Tổng: {tong} tiết/tuần")
        xc += c.stringWidth(f"Tổng: {tong} tiết/tuần", "VN-Bold", 8) + 12
        for mon in sorted(dem_mon, key=lambda m: -dem_mon[m]):
            nhan = f"{mon} ({dem_mon[mon]})"
            w = c.stringWidth(nhan, "VN", 7.4) + 16
            if xc + w > W - M:
                yc -= 0.42 * cm
                xc = M
            k = _mau_mon(mon, mau)
            c.setFillColor(colors.HexColor(BANG_MAU_MON[k]))
            c.roundRect(xc, yc - 3, w, 11, 5, stroke=0, fill=1)
            c.setFillColor(colors.HexColor(VIEN_MAU_MON[k]))
            c.circle(xc + 6, yc + 2.5, 2.4, stroke=0, fill=1)
            c.setFillColor(NAVY_)
            c.setFont("VN", 7.4)
            c.drawString(xc + 11, yc, nhan)
            xc += w + 5
        lop_day = (lop_day_by_class or {}).get(c_obj.id)
        if lop_day:   # TKB GV: các lớp dạy + số tiết từng lớp
            yc -= 0.45 * cm
            c.setFont("VN-Bold", 7.6)
            c.setFillColor(NAVY_)
            c.drawString(M, yc, "Lớp dạy:")
            c.setFont("VN", 7.4)
            c.setFillColor(colors.HexColor("#334155"))
            c.drawString(M + c.stringWidth("Lớp dạy: ", "VN-Bold", 7.6) + 2, yc,
                         _xuong_dong(c, lop_day, "VN", 7.4, W - 2 * M - 2 * cm, 1)[0])
        c.setFont("VN", 6.8)
        c.setFillColor(colors.HexColor("#94A3B8"))
        chan_trai = "Hệ thống Quản lý Trường học" + (" · " + school_name if school_name else "")
        c.drawString(M, M * 0.55, chan_trai[:180])
        c.drawRightString(W - M, M * 0.55, "In từ app Thời khoá biểu")
        c.showPage()
    if not classes:
        c.setFont("VN", 12)
        c.drawString(M, H / 2, "Không có dữ liệu thời khoá biểu.")
        c.showPage()
    c.save()
    return buf.getvalue()


# ---------------------------------------------------------------------
# Excel — kết quả xếp phòng thi
# ---------------------------------------------------------------------
def exam_rooms_to_excel_bytes(
    mon_thi: str, ngay_thi: str, ca_thi: str, ket_qua: list[dict], hien_ho_ten: bool = False,
) -> bytes:
    """ket_qua: list[dict] {"ten_phong", "hoc_sinh": [{"sbd","ho_ten","lop"}, ...]}
    Mỗi phòng 1 sheet, cộng thêm 1 sheet 'Tong_hop' gộp toàn bộ. Mặc định chỉ
    ghi SBD + Lớp (không ghi họ tên), bật hien_ho_ten nếu cần."""
    def _dong(stt, hs):
        dong = {"STT": stt, "SBD": hs["sbd"]}
        if hien_ho_ten:
            dong["Họ và tên"] = hs.get("ho_ten", "")
        dong.update({"Lớp": hs["lop"], "Môn thi": mon_thi})
        return dong

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        header_fill = PatternFill("solid", fgColor=NAVY)
        header_font = Font(color="FFFFFF", bold=True)

        def _dinh_dang(ws, header_row):
            for cell in ws[header_row]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")
            for col_cells in ws.iter_cols(min_row=header_row):
                ten = str(col_cells[0].value or "")
                ws.column_dimensions[col_cells[0].column_letter].width = (
                    28 if ten == "Họ và tên" else 8 if ten == "STT" else 16
                )

        tong_hop_rows = []
        for phong in ket_qua:
            df = pd.DataFrame([_dong(i + 1, hs) for i, hs in enumerate(phong["hoc_sinh"])])
            sheet_name = str(phong["ten_phong"])[:31]
            df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=2)
            ws = writer.sheets[sheet_name]
            ws["A1"] = (
                f"Môn thi: {mon_thi}    Ngày thi: {ngay_thi}    Ca thi: {ca_thi}    "
                f"Phòng: {phong['ten_phong']}    Sĩ số: {len(phong['hoc_sinh'])}"
            )
            ws["A1"].font = Font(bold=True, color=NAVY)
            _dinh_dang(ws, 3)
            for hs in phong["hoc_sinh"]:
                tong_hop_rows.append({"Phòng thi": phong["ten_phong"], **_dong(len(tong_hop_rows) + 1, hs)})

        if tong_hop_rows:
            df_tong = pd.DataFrame(tong_hop_rows)
            df_tong.to_excel(writer, index=False, sheet_name="Tong_hop")
            _dinh_dang(writer.sheets["Tong_hop"], 1)
    return buf.getvalue()


# ---------------------------------------------------------------------
# PDF — danh sách theo phòng thi + thẻ báo danh
# ---------------------------------------------------------------------
def _sap_xep_luoi(hoc_sinh_trong_phong: list[dict], so_cot: int) -> list[list]:
    """Bản sao nhỏ gọn của exam_rooms.sap_xep_so_do_cho_ngoi — tách riêng ở
    đây để exports.py không cần phụ thuộc chéo vào module exam_rooms."""
    so_cot = max(int(so_cot), 1)
    hang_ghe = []
    for i in range(0, len(hoc_sinh_trong_phong), so_cot):
        nhom = list(hoc_sinh_trong_phong[i:i + so_cot])
        while len(nhom) < so_cot:
            nhom.append(None)
        hang_ghe.append(nhom)
    return hang_ghe


def exam_rooms_to_pdf_bytes(
    mon_thi: str, ngay_thi: str, ca_thi: str, ket_qua: list[dict], school_name: str = "",
    hien_ho_ten: bool = False,
) -> bytes:
    """Danh sách phòng thi (STT, SBD, Lớp, Ký tên — thêm Họ tên nếu
    hien_ho_ten), sơ đồ chỗ ngồi CHỈ ghi SBD, và thẻ báo danh."""
    _ensure_fonts()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=1.4 * cm, bottomMargin=1.4 * cm,
    )
    usable_width = doc.width

    base_styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleVN2", parent=base_styles["Title"], fontName="VN-Bold",
        fontSize=17, textColor=NAVY_HEX, spaceAfter=2, alignment=1,
    )
    sub_style = ParagraphStyle(
        "SubVN2", parent=base_styles["Normal"], fontName="VN",
        fontSize=10.5, textColor=TEXT_GRAY_HEX, spaceAfter=4, alignment=1,
    )
    room_title_style = ParagraphStyle(
        "RoomVN", parent=base_styles["Heading2"], fontName="VN-Bold",
        fontSize=13, textColor=colors.white, backColor=NAVY_HEX,
        spaceAfter=8, spaceBefore=2, leftIndent=6, borderPadding=(6, 6, 6, 6),
    )
    cell_style = ParagraphStyle(
        "CellVN2", parent=base_styles["Normal"], fontName="VN",
        fontSize=9.5, leading=12, textColor=TEXT_GRAY_HEX,
    )
    header_cell_style = ParagraphStyle(
        "HeaderCellVN2", parent=cell_style, fontName="VN-Bold",
        textColor=colors.white, alignment=1,
    )
    card_style = ParagraphStyle(
        "CardVN", parent=base_styles["Normal"], fontName="VN",
        fontSize=9, leading=13, textColor=TEXT_GRAY_HEX,
    )
    card_sbd_style = ParagraphStyle(
        "CardSbdVN", parent=card_style, fontName="VN-Bold", fontSize=15, textColor=NAVY_HEX,
    )

    elements = []
    header_title = (f"{school_name}" if school_name else "") 
    if header_title:
        elements.append(Paragraph(header_title, sub_style))
    elements.append(Paragraph(f"DANH SÁCH PHÒNG THI — {mon_thi}", title_style))
    elements.append(Paragraph(f"Ngày thi: {ngay_thi}  ·  Ca thi: {ca_thi}", sub_style))
    elements.append(Spacer(1, 10))

    # ---------------- Trang 1..N: danh sách theo từng phòng ----------------
    for idx, phong in enumerate(ket_qua):
        elements.append(Paragraph(f"Phòng thi: {phong['ten_phong']}  (Sĩ số: {len(phong['hoc_sinh'])})", room_title_style))
        tieu_de = ["STT", "SBD"] + (["Họ và tên"] if hien_ho_ten else []) + ["Lớp", "Ký tên"]
        header_row = [Paragraph(t, header_cell_style) for t in tieu_de]
        data_rows = [header_row]
        for stt, hs in enumerate(phong["hoc_sinh"], start=1):
            dong = [Paragraph(str(stt), cell_style), Paragraph(str(hs["sbd"]), cell_style)]
            if hien_ho_ten:
                dong.append(Paragraph(str(hs.get("ho_ten") or ""), cell_style))
            dong += [Paragraph(str(hs["lop"]), cell_style), Paragraph("", cell_style)]
            data_rows.append(dong)
        ti_le = [0.08, 0.22, 0.36, 0.14, 0.20] if hien_ho_ten else [0.10, 0.34, 0.24, 0.32]
        col_widths = [usable_width * t for t in ti_le]
        table = Table(data_rows, colWidths=col_widths, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), NAVY_HEX),
            ("GRID", (0, 0), (-1, -1), 0.6, MID_GRAY_HEX),
            ("BOX", (0, 0), (-1, -1), 1.0, NAVY_HEX),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT_GRAY_HEX]),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]))
        elements.append(table)

        # ---------------- Sơ đồ chỗ ngồi ----------------
        so_cot = int(phong.get("so_cot") or 4)
        hs_cho_so_do = phong.get("hoc_sinh_cho_ngoi") or phong["hoc_sinh"]
        hang_ghe = _sap_xep_luoi(hs_cho_so_do, so_cot)
        if hang_ghe:
            elements.append(Spacer(1, 12))
            elements.append(Paragraph("Sơ đồ chỗ ngồi (xếp ngẫu nhiên theo SBD)", room_title_style))

            board_style = ParagraphStyle(
                "BoardVN", parent=base_styles["Normal"], fontName="VN-Bold",
                fontSize=10, textColor=colors.white, alignment=1,
            )
            seat_sbd_style = ParagraphStyle(
                "SeatSbdVN", parent=base_styles["Normal"], fontName="VN-Bold",
                fontSize=13, leading=16, textColor=NAVY_HEX, alignment=1,
            )
            seat_name_style = ParagraphStyle(
                "SeatNameVN", parent=base_styles["Normal"], fontName="VN",
                fontSize=7.5, textColor=TEXT_GRAY_HEX, alignment=1, leading=9,
            )

            board_row = [Paragraph("BẢNG / BỤC GIẢNG", board_style)]
            seat_rows = [board_row]
            for hang in hang_ghe:
                row_cells = []
                for o in hang:
                    if o is None:
                        row_cells.append(Paragraph("", seat_name_style))
                    else:
                        # sơ đồ chỗ ngồi chỉ ghi SỐ BÁO DANH
                        row_cells.append(Paragraph(f'<b>{o["sbd"]}</b>', seat_sbd_style))
                seat_rows.append(row_cells)

            seat_col_w = usable_width / so_cot
            seat_table = Table(
                seat_rows, colWidths=[seat_col_w] * so_cot,
                rowHeights=[0.8 * cm] + [1.35 * cm] * len(hang_ghe),
            )
            seat_style_cmds = [
                ("SPAN", (0, 0), (-1, 0)),
                ("BACKGROUND", (0, 0), (-1, 0), NAVY_HEX),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BOX", (0, 1), (-1, -1), 1.0, NAVY_HEX),
                ("INNERGRID", (0, 1), (-1, -1), 0.75, MID_GRAY_HEX),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
            seat_table.setStyle(TableStyle(seat_style_cmds))
            elements.append(seat_table)

        if idx < len(ket_qua) - 1:
            elements.append(PageBreak())

    # ---------------- Trang thẻ báo danh (lưới 2x4 mỗi trang) ----------------
    elements.append(PageBreak())
    elements.append(Paragraph("THẺ BÁO DANH", title_style))
    elements.append(Spacer(1, 8))

    the_bao_danh = []
    for phong in ket_qua:
        for hs in phong["hoc_sinh"]:
            noi_dung = (
                f'<font name="VN-Bold" size=8 color="#69758A">SỐ BÁO DANH</font><br/>'
                f'<font name="VN-Bold" size=17 color="#12294B">{hs["sbd"]}</font><br/>'
                + (f'<font name="VN-Bold" size=10.5>{hs["ho_ten"]}</font><br/>'
                   if hien_ho_ten and hs.get("ho_ten") else "") +
                f'Lớp: {hs["lop"]}<br/>'
                f'Phòng thi: <b>{phong["ten_phong"]}</b><br/>'
                f'Môn: {mon_thi}<br/>'
                f'Ngày thi: {ngay_thi} — Ca {ca_thi}'
            )
            the_bao_danh.append(Paragraph(noi_dung, card_style))

    SO_COT = 2
    hang = []
    card_w = usable_width / SO_COT
    for i in range(0, len(the_bao_danh), SO_COT):
        hang_hien_tai = the_bao_danh[i:i + SO_COT]
        while len(hang_hien_tai) < SO_COT:
            hang_hien_tai.append(Paragraph("", card_style))
        hang.append(hang_hien_tai)

    if hang:
        card_table = Table(hang, colWidths=[card_w] * SO_COT)
        card_table.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.8, MID_GRAY_HEX),
            ("INNERGRID", (0, 0), (-1, -1), 0.8, MID_GRAY_HEX),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("TOPPADDING", (0, 0), (-1, -1), 12),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
        ]))
        elements.append(card_table)

    doc.build(elements)
    return buf.getvalue()


# ---------------------------------------------------------------------
# PDF — bảng phân công dạy thay
# ---------------------------------------------------------------------
def substitution_to_pdf_bytes(
    ngay_hien_thi: str, ds_phan_cong: list[dict], school_name: str = "",
) -> bytes:
    """ds_phan_cong: list[dict] {"tiet", "lop", "mon", "gv_nghi", "gv_thay"}"""
    _ensure_fonts()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=1.4 * cm, bottomMargin=1.4 * cm,
    )
    usable_width = doc.width
    base_styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "TitleVN3", parent=base_styles["Title"], fontName="VN-Bold",
        fontSize=17, textColor=NAVY_HEX, spaceAfter=2, alignment=1,
    )
    sub_style = ParagraphStyle(
        "SubVN3", parent=base_styles["Normal"], fontName="VN",
        fontSize=10.5, textColor=TEXT_GRAY_HEX, spaceAfter=10, alignment=1,
    )
    cell_style = ParagraphStyle(
        "CellVN3", parent=base_styles["Normal"], fontName="VN",
        fontSize=9.5, leading=12, textColor=TEXT_GRAY_HEX,
    )
    header_cell_style = ParagraphStyle(
        "HeaderCellVN3", parent=cell_style, fontName="VN-Bold",
        textColor=colors.white, alignment=1,
    )

    elements = []
    if school_name:
        elements.append(Paragraph(school_name, sub_style))
    elements.append(Paragraph("BẢNG PHÂN CÔNG DẠY THAY", title_style))
    elements.append(Paragraph(f"Ngày: {ngay_hien_thi}", sub_style))

    header_row = [
        Paragraph("Tiết", header_cell_style),
        Paragraph("Lớp", header_cell_style),
        Paragraph("Môn", header_cell_style),
        Paragraph("GV nghỉ", header_cell_style),
        Paragraph("GV dạy thay", header_cell_style),
    ]
    data_rows = [header_row]
    for pc in ds_phan_cong:
        data_rows.append([
            Paragraph(str(pc["tiet"]), cell_style),
            Paragraph(pc["lop"], cell_style),
            Paragraph(pc["mon"], cell_style),
            Paragraph(pc["gv_nghi"], cell_style),
            Paragraph(pc.get("gv_thay") or "— (chưa phân công) —", cell_style),
        ])

    col_widths = [
        usable_width * 0.10, usable_width * 0.16, usable_width * 0.20,
        usable_width * 0.27, usable_width * 0.27,
    ]
    table = Table(data_rows, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), NAVY_HEX),
        ("GRID", (0, 0), (-1, -1), 0.6, MID_GRAY_HEX),
        ("BOX", (0, 0), (-1, -1), 1.0, NAVY_HEX),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT_GRAY_HEX]),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elements.append(table)

    doc.build(elements)
    return buf.getvalue()
