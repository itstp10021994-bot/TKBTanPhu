"""BỘ MẪU FILE NHẬP LIỆU — 1 nơi khai báo mọi file được tải lên app: mã mẫu, cột bắt buộc, file mẫu, cách kiểm tra.

3 nhóm:
- "mau"   : mẫu của app (người dùng tự điền) — KIỂM TRA CHẶT dòng tiêu đề: thiếu cột bắt buộc -> không nhập.
- "vnedu" : file xuất từ vnEdu (khuôn do vnEdu quy định) — kiểm tra đúng cấu trúc vnEdu.
- "app"   : file do chính app xuất ra (danh sách in, tổng hợp, bảng điểm) — kiểm tra đúng cấu trúc app xuất.
Không chứa streamlit (lớp nghiệp vụ / dữ liệu).
"""
from __future__ import annotations

import io
import re

import pandas as pd

import exam_lop as el
import exam_tn as tn
import ghep_diem as gd


def _k(v) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip().lower()


def _doc_tho(data: bytes, ten: str) -> dict:
    """{sheet: DataFrame không tiêu đề} cho .xlsx / .xls / .csv."""
    if ten.lower().endswith(".csv"):
        return {"csv": pd.read_csv(io.BytesIO(data), header=None, dtype=str, encoding="utf-8-sig", sep=None,
                                   engine="python")}
    return {k: v for k, v in gd.doc_excel(data, header=None, dtype=str, sheet_name=None).items()
            if _k(k) not in ("huong_dan", "hướng dẫn", "huong dan")}


def _co_cot(o: str, can: str) -> bool:
    """Ô tiêu đề khớp tên cột chuẩn (không phân biệt hoa thường / xuống dòng; cho phép ghi thêm sau, VD 'Lớp 2026-2027')."""
    return o == can or o.startswith(can + " ") or o.startswith(can + "(")


def kiem_tieu_de(data: bytes, ten: str, bat_buoc: list[str], it_nhat_them: int = 0) -> list[str]:
    """Tìm trong 15 dòng đầu mỗi sheet 1 dòng tiêu đề có ĐỦ cột bắt buộc. -> [] nếu đúng mẫu, ngược lại danh sách lỗi."""
    try:
        bang = _doc_tho(data, ten)
    except Exception as e:  # noqa: BLE001
        return [f"không mở được file ({e})"]
    can = [_k(c) for c in bat_buoc]
    tot = None   # dòng khớp nhiều cột nhất (để báo thiếu gì)
    for sh, df in bang.items():
        for i in range(min(len(df), 15)):
            o = [_k(x) for x in df.iloc[i].tolist() if _k(x) and _k(x) != "nan"]
            co = [c for c in can if any(_co_cot(x, c) for x in o)]
            if len(co) == len(can) and len(o) - len(co) >= it_nhat_them:
                return []
            if tot is None or len(co) > len(tot[1]):
                tot = (sh, co, i)
    if not tot or not tot[1]:
        return ["không thấy dòng tiêu đề cột của mẫu (cần: " + " · ".join(bat_buoc) + ")"]
    thieu = [b for b, c in zip(bat_buoc, can) if c not in tot[1]]
    if thieu:
        return [f"sheet '{tot[0]}' dòng {tot[2] + 1} thiếu cột: " + ", ".join(thieu)]
    return [f"cần thêm ít nhất {it_nhat_them} cột (VD mỗi môn 1 cột)"]


def _bang_mau(ma: str, ten: str, huong_dan: str, cot: list[tuple], vi_du: list[list]) -> bytes:
    """Mẫu chuẩn thống nhất: dòng 1 tên mẫu · dòng 2 hướng dẫn · dòng 4 tiêu đề cột (đỏ = bắt buộc) · từ dòng 5 ví dụ ·
    sheet Huong_dan mô tả từng cột."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Du_lieu"
    for j, (c, bb, _mt, _vd) in enumerate(cot, 1):   # dòng 1 = tiêu đề cột (đỏ = bắt buộc), từ dòng 2 = dữ liệu
        o = ws.cell(1, j, c)
        o.font = Font(bold=True, color="FFFFFF")
        o.fill = PatternFill("solid", fgColor="D70015" if bb else "0071E3")
        o.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = max(14, len(c) + 4)
    for i, r in enumerate(vi_du, 2):
        for j, v in enumerate(r, 1):
            o = ws.cell(i, j, v)
            o.number_format = "@"
            o.font = Font(color="8E8E93")
    ws.freeze_panes = "A2"
    h = wb.create_sheet("Huong_dan")
    h["A1"] = f"MẪU {ma} — {ten.upper()}"
    h["A1"].font = Font(bold=True, size=13)
    h["A2"] = huong_dan + " Giữ nguyên dòng tiêu đề (dòng 1 sheet Du_lieu), xoá dòng ví dụ màu xám trước khi tải lên."
    for j, t in enumerate(["Cột", "Bắt buộc", "Cách ghi", "Ví dụ"], 1):
        h.cell(4, j, t).font = Font(bold=True)
    for i, (c, bb, mt, vd) in enumerate(cot, 5):
        h.cell(i, 1, c)
        h.cell(i, 2, "✔ bắt buộc" if bb else "không bắt buộc")
        h.cell(i, 3, mt)
        h.cell(i, 4, vd)
    for j, w in enumerate([24, 16, 80, 20], 1):
        h.column_dimensions[get_column_letter(j)].width = w
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


# ---------------------------------------------------------------------------------------------------------------
# ĐĂNG KÝ MẪU
# ---------------------------------------------------------------------------------------------------------------
_C_PHONG = [("Tên phòng", True, "Tên / số phòng như biển phòng, VD 101, P.204, Phòng máy 1.", "101"),
            ("Lớp đang học", False, "Lớp học ở phòng đó (để xếp thi tại lớp).", "6.1")]
_C_HS = [("Mã HS", False, "Mã học sinh / mã vnEdu (nên có — ghép đúng em trùng tên).", "2601012246"),
         ("Họ và tên", True, "Đầy đủ họ tên.", "Nguyễn Văn An"),
         ("Lớp", True, "Tên lớp, VD 6.1, 10A1 (định dạng chữ để 6.1 không thành 6,1).", "10A1")]
_C_PHONG_TN = [("Tên phòng", True, "Tên phòng thi.", "P.101"),
               ("Sức chứa", True, "Số chỗ ngồi (số nguyên).", "24"),
               ("Ưu tiên", False, "Cao / Bình thường / Thấp — Thấp chỉ dùng khi thiếu chỗ.", "Bình thường")]

MAU: dict[str, dict] = {
    "M01": {"ten": "Danh sách phòng của trường", "nhom": "mau", "file": "M01_Phong_cua_truong.xlsx",
            "dung_o": "⚙️ Thiết lập chung → 🏫 Phòng của trường", "bat_buoc": ["Tên phòng"],
            "tao": lambda: _bang_mau("M01", "Danh sách phòng của trường", "Mỗi dòng 1 phòng.", _C_PHONG,
                                     [["101", "6.1"], ["102", "6.2"], ["Phòng máy 1", ""]])},
    "M02": {"ten": "DSHS toàn trường + nhóm môn", "nhom": "mau", "file": "M02_DSHS_toan_truong_nhom_mon.xlsx",
            "dung_o": "⚙️ Thiết lập chung → 📥 DSHS + nhóm môn", "bat_buoc": ["Lớp", "Họ và tên"],
            "tao": lambda: el.file_mau_dshs("toan_truong")},
    "M03": {"ten": "Nhóm môn & môn thi TN khối 12", "nhom": "mau", "file": "M03_Nhom_mon_thi_TN_khoi_12.xlsx",
            "dung_o": "🪑 Thi thử tốt nghiệp → ① Dữ liệu · 📥 DSHS + nhóm môn",
            "bat_buoc": ["Lớp", "Họ và tên", "Môn lựa chọn"], "tao": lambda: el.file_mau_dshs("khoi12")},
    "M04": {"ten": "Danh sách phòng thi tốt nghiệp", "nhom": "mau", "file": "M04_Phong_thi_tot_nghiep.xlsx",
            "dung_o": "🪑 Thi thử tốt nghiệp → ① Dữ liệu → phòng", "bat_buoc": ["Tên phòng", "Sức chứa"],
            "tao": lambda: _bang_mau("M04", "Danh sách phòng thi tốt nghiệp", "Mỗi dòng 1 phòng thi.", _C_PHONG_TN,
                                     [["P.101", "24", "Cao"], ["P.102", "24", "Bình thường"], ["P.103", "20", "Thấp"]])},
    "M05": {"ten": "Danh sách học sinh (thi tại lớp)", "nhom": "mau", "file": "M05_DS_hoc_sinh.xlsx",
            "dung_o": "🪑 Thi tại lớp → danh sách học sinh", "bat_buoc": ["Họ và tên", "Lớp"],
            "tao": lambda: _bang_mau("M05", "Danh sách học sinh", "Mỗi dòng 1 học sinh, xếp theo lớp.", _C_HS,
                                     [["2601012246", "Nguyễn Văn An", "10A1"], ["2601012306", "Trần Thị Bình", "10A1"]])},
    "M06": {"ten": "① Danh sách phòng thi (ghép điểm)", "nhom": "mau", "file": "M06_DS_phong_thi.xlsx",
            "dung_o": "🔐 Ghép điểm → ① → 📤 File danh sách phòng (Excel)",
            "bat_buoc": ["Phòng", "STT", "Họ và tên", "Lớp"], "tao": lambda: gd.xuat_ds_phong_chuan(None)},
    "M07": {"ten": "② Mã phách", "nhom": "mau", "file": "M07_Ma_phach.xlsx",
            "dung_o": "🔐 Ghép điểm → ① → 🔐 File mã phách", "bat_buoc": ["Khối", "Phòng"], "them": 1,
            "tao": lambda: gd.xuat_ma_phach_chuan(None)},
    "M08": {"ten": "③ Điểm theo mã phách", "nhom": "mau", "file": "M08_Diem_theo_ma_phach.xlsx",
            "dung_o": "🔐 Ghép điểm → ① → 📝 File điểm", "bat_buoc": ["STT"],
            "tao": lambda: gd.xuat_diem_chuan(None)},
    "V01": {"ten": "DSHS xuất từ vnEdu", "nhom": "vnedu", "file": "",
            "dung_o": "🔐 Ghép điểm → ① → 📋 DSHS toàn trường (vnEdu)",
            "cach_lay": "vnEdu → Học sinh → Danh sách học sinh → Xuất Excel (mỗi lớp 1 sheet, có Mã học sinh)"},
    "V02": {"ten": "Sổ điểm môn xuất từ vnEdu", "nhom": "vnedu", "file": "",
            "dung_o": "🔐 Ghép điểm → ④ Đưa điểm lên vnEdu",
            "cach_lay": "vnEdu → Sổ điểm → chọn môn / khối → Xuất Excel (mỗi lớp 1 sheet, cột ĐĐGck)"},
    "A01": {"ten": "Danh sách phòng ĐÃ IN", "nhom": "app", "file": "",
            "dung_o": "🔐 Ghép điểm → ① → 🖨️ File danh sách phòng ĐÃ IN",
            "cach_lay": "🪑 Xếp phòng thi → nút 🧾 Danh sách phòng (mẫu in) — đúng file đã in cho giám thị"},
    "A02": {"ten": "Tổng hợp SBD & phòng thi", "nhom": "app", "file": "",
            "dung_o": "🔐 Ghép điểm → ① → 📋 File tổng hợp SBD & phòng",
            "cach_lay": "🪑 Xếp phòng thi → 📋 Tổng hợp SBD & phòng → 📊 Tải Excel tổng hợp"},
    "A03": {"ten": "Bảng điểm theo lớp", "nhom": "app", "file": "",
            "dung_o": "🔐 Ghép điểm → ④ → 🔁 Dùng file bảng điểm khác",
            "cach_lay": "🔐 Ghép điểm → ③ Xuất điểm → 📥 Tải bảng điểm theo lớp"},
    "L01": {"ten": "Lịch kiểm tra", "nhom": "app", "file": "",
            "dung_o": "🪑 Xếp phòng thi → 📅 Lịch kiểm tra",
            "cach_lay": "Bảng lịch kiểm tra của trường (mẫu assets/mau_lich_kiem_tra.pdf) — app đọc ngày · buổi · giờ · môn · khối"},
}
NHOM = {"mau": "📄 Mẫu của app (tự điền)", "vnedu": "🏛️ File xuất từ vnEdu", "app": "🔁 File do app xuất ra"}


def tao_mau(ma: str) -> bytes:
    return MAU[ma]["tao"]()


def kiem_tra(ma: str, data: bytes, ten: str) -> list[str]:
    """[] nếu file đúng mẫu `ma`, ngược lại danh sách lỗi (ngắn gọn, nói rõ thiếu gì)."""
    m = MAU[ma]
    if m["nhom"] == "mau":
        if ma in ("M07",) and ten.lower().endswith(".docx"):
            return ["file Word (.docx) không phải mẫu ② — chuyển sang mẫu chuẩn ở 📄 Mẫu file nhập liệu → 🔁 Chuyển file cũ"]
        return kiem_tieu_de(data, ten, m["bat_buoc"], m.get("them", 0))
    try:
        if ma == "V01":
            d, _ = gd.doc_dshs(data, ten)
            return [] if len(d) else ["không thấy danh sách học sinh theo lớp của vnEdu"]
        if ma == "V02":
            import vnedu_ck
            return [] if vnedu_ck.la_so_diem_vnedu(data) else [
                "không thấy sheet sổ điểm vnEdu (cần dòng tiêu đề Mã học sinh · Họ và tên · ĐĐGck)"]
        if ma == "A01":
            d, _ = gd.doc_danh_sach_in(data, ten)
            return [] if len(d) else ["không thấy trang danh sách phòng nào (file phải xuất từ app: 🧾 mẫu in)"]
        if ma == "A02":
            d, _ = gd.doc_tong_hop_phong(data, ten)
            return [] if len(d) else ["không thấy bảng tổng hợp SBD & phòng"]
        if ma == "A03":
            import vnedu_ck
            vnedu_ck.doc_bang_diem(data)
            return []
    except Exception as e:  # noqa: BLE001
        return [str(e)]
    return []


def thong_bao(ma: str, ten_file: str, loi: list[str]) -> str:
    m = MAU[ma]
    goi_y = (f"tải **mẫu {ma}** (nút 📄 bên cạnh / 📄 Mẫu file nhập liệu), điền đúng cột rồi tải lại" if m["nhom"] == "mau"
             else f"lấy đúng file: {m.get('cach_lay', '')}")
    return f"❌ **{ten_file}** không đúng mẫu **{ma} — {m['ten']}**: " + "; ".join(loi) + f". → {goi_y}."


def chuyen_ma_phach(data: bytes, ten: str) -> bytes:
    """File mã phách cũ (Word / Excel nhiều bảng) -> mẫu M07 (② chuẩn)."""
    mp, _ = gd.doc_ma_phach(data, ten)
    return gd.xuat_ma_phach_chuan(mp)


def chuyen_ds_phong(data: bytes, ten: str) -> bytes:
    """File danh sách phòng cũ (cột Phòng · STT · Họ và tên · Lớp theo bất kỳ thứ tự / tên gần đúng) -> mẫu M06."""
    d, loi = gd.doc_ds_phong(gd.doc_excel(data, header=None, dtype=object))
    if loi:
        raise ValueError(" ".join(loi))
    return gd.xuat_ds_phong_chuan(d, None)


def chuyen_diem(data_diem: bytes, ten_diem: str, data_mp: bytes, ten_mp: str) -> bytes:
    """File điểm cũ (theo mã phách, bất kỳ bố cục app đọc được) + file mã phách -> mẫu M08 (③ chuẩn)."""
    mp, _ = gd.doc_ma_phach(data_mp, ten_mp)
    mon = [c for c in mp.columns if c not in ("Khối", "Phòng")]
    biet = {gd.chuan_ma(v) for m in mon for v in mp[m] if gd._gon(v)}
    diem, _ = gd.doc_file_diem(data_diem, ten_diem, biet)
    return gd.xuat_diem_chuan(mp, diem)
