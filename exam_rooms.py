"""
Xếp phòng thi: chia học sinh đăng ký thi 1 môn vào các phòng thi theo sức
chứa, sinh số báo danh (SBD) nếu chưa có sẵn.

Độc lập hoàn toàn với bộ xếp thời khoá biểu (scheduler.py) — đây chỉ là
thuật toán chia đơn giản + round-robin để trộn lớp, không dùng CP-SAT.
"""

from __future__ import annotations

import random
import re
import unicodedata

import pandas as pd

# Cột chuẩn của bảng danh sách học sinh dự thi
COT_SBD = "SBD"
COT_HO_TEN = "Họ và tên (không bắt buộc)"
COT_LOP = "Lớp"
COT_MON = "Môn thi"
COT_CHUAN = [COT_SBD, COT_HO_TEN, COT_LOP, COT_MON]

# Ký tự ngăn cách các môn trong 1 ô, VD "Toán, Văn; Lý"
_TACH_MON = re.compile(r"[,;\n|]+")
# Giá trị đánh dấu "có thi môn này" ở file dạng mỗi môn 1 cột
_DANH_DAU_CO = {"x", "1", "co", "v", "yes", "y", "true", "dk", "dang_ky", "✓", "✔", "☑"}


def khoa(text) -> str:
    """Chuẩn hoá chuỗi để so khớp: bỏ dấu, chữ thường, gộp ký tự đặc biệt.
    VD 'Vật lí' -> 'vat_li', 'GDKT & PL' -> 'gdkt_pl'."""
    text = "" if text is None else str(text)
    text = text.replace("đ", "d").replace("Đ", "D")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(c for c in text if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def _o_trong(v) -> bool:
    if v is None:
        return True
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    return str(v).strip().lower() in ("", "nan", "none", "nat")


def _chuoi(v) -> str:
    """Giá trị ô -> chuỗi gọn; số nguyên đọc từ Excel (VD 100001.0) giữ
    nguyên dạng '100001'."""
    if _o_trong(v):
        return ""
    if hasattr(v, "strftime"):  # ngày thi đọc từ Excel dạng ngày tháng
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def tach_mon(o_mon) -> list[str]:
    """'Toán, Ngữ văn; Vật lí' -> ['Toán', 'Ngữ văn', 'Vật lí'] (bỏ trùng)."""
    ket_qua, da_co = [], set()
    for m in _TACH_MON.split(_chuoi(o_mon)):
        m = m.strip()
        if m and khoa(m) not in da_co:
            da_co.add(khoa(m))
            ket_qua.append(m)
    return ket_qua


def khoi_tu_ten_lop(ten_lop: str) -> int:
    """'10A1' -> 10, '6 ESL' -> 6, không đoán được -> 0."""
    m = re.match(r"\s*(\d{1,2})", str(ten_lop or ""))
    return int(m.group(1)) if m else 0


def _nhan_dien_cot(ten_cot) -> str | None:
    k = khoa(ten_cot)
    if not k:
        return None
    if k in ("sbd", "so_bao_danh", "ma_hs", "ma_hoc_sinh", "ma_so", "ma_so_hs", "ma_so_bao_danh",
             "ma_dinh_danh", "mshs", "ma") or k.startswith(("sbd", "so_bao_danh", "ma_hs", "ma_hoc_sinh")):
        return COT_SBD
    if k.startswith(("ho_va_ten", "ho_ten", "hoten", "ten_hoc_sinh", "ten_hs", "ho_ten_hs")) or k == "ten":
        return COT_HO_TEN
    if k in ("lop", "ten_lop", "lop_hoc") or k.startswith("lop_"):
        return COT_LOP
    if k.startswith(("mon", "cac_mon", "to_hop")):
        return COT_MON
    if k in ("stt", "tt", "so_thu_tu"):
        return "__bo_qua__"
    return None


def chuan_hoa_danh_sach_hoc_sinh(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """Đọc bảng học sinh upload lên (Excel/CSV) theo nhiều kiểu trình bày và
    đưa về 1 dòng / học sinh với 4 cột chuẩn COT_CHUAN.

    Hỗ trợ:
      1. Mỗi học sinh 1 dòng, cột 'Môn thi' ghi nhiều môn cách nhau dấu phẩy.
      2. Mỗi (học sinh, môn) 1 dòng — các dòng cùng SBD (hoặc cùng Họ tên +
         Lớp) được gộp lại thành 1 học sinh.
      3. Mỗi môn 1 cột (tiêu đề cột = tên môn), đánh dấu x / 1 / có vào ô
         nếu học sinh thi môn đó.
    Trả về (df_chuan, ghi_chu) — ghi_chu là các thông báo cho người dùng.
    """
    ghi_chu: list[str] = []
    if df is None or df.empty:
        return pd.DataFrame(columns=COT_CHUAN), ["File không có dòng dữ liệu nào."]

    df = df.dropna(how="all")
    anh_xa: dict[str, str] = {}
    cot_mon_rieng: list[str] = []
    ten_mon_cot: dict[str, str] = {}
    for cot in df.columns:
        loai = _nhan_dien_cot(cot)
        if loai == "__bo_qua__":
            continue
        if loai in (COT_SBD, COT_HO_TEN, COT_LOP):
            if loai not in anh_xa.values():
                anh_xa[cot] = loai
            continue
        gia_tri = {khoa(v) for v in df[cot] if not _o_trong(v)}
        if gia_tri and gia_tri <= _DANH_DAU_CO:
            # cột đánh dấu x cho 1 môn: "Toán" hoặc "Môn Toán" -> môn "Toán"
            cot_mon_rieng.append(cot)
            ten_mon_cot[cot] = re.sub(r"^\s*m[oôố]n\s+", "", str(cot).strip(), flags=re.IGNORECASE) or str(cot)
        elif loai == COT_MON and COT_MON not in anh_xa.values():
            anh_xa[cot] = loai

    if COT_LOP not in anh_xa.values():
        raise ValueError(
            "Không tìm thấy cột 'Lớp' trong file. Tiêu đề cột cần có: SBD (hoặc Mã HS), "
            "Lớp, Môn thi — hoặc mỗi môn 1 cột đánh dấu x."
        )
    if COT_MON not in anh_xa.values() and not cot_mon_rieng:
        ghi_chu.append(
            "⚠️ File không có cột 'Môn thi' (hoặc cột môn đánh dấu x) — học sinh sẽ thi theo "
            "'Lớp áp dụng' khai báo ở bảng Môn thi."
        )
    if cot_mon_rieng:
        ghi_chu.append(
            f"Nhận diện {len(cot_mon_rieng)} cột môn đánh dấu: "
            f"{', '.join(ten_mon_cot[c] for c in cot_mon_rieng)}."
        )

    nguoc = {v: k for k, v in anh_xa.items()}
    hoc_sinh: dict[tuple, dict] = {}
    thu_tu: list[tuple] = []
    for i, row in df.iterrows():
        sbd = _chuoi(row[nguoc[COT_SBD]]) if COT_SBD in nguoc else ""
        ho_ten = _chuoi(row[nguoc[COT_HO_TEN]]) if COT_HO_TEN in nguoc else ""
        lop = _chuoi(row[nguoc[COT_LOP]])
        if not lop and not sbd and not ho_ten:
            continue
        mon = tach_mon(row[nguoc[COT_MON]]) if COT_MON in nguoc else []
        mon += [ten_mon_cot[c] for c in cot_mon_rieng if not _o_trong(row[c])]

        # khoá gộp: SBD nếu có, không thì (Họ tên, Lớp); không có gì -> mỗi dòng 1 HS
        if sbd:
            k = ("sbd", sbd)
        elif ho_ten:
            k = ("ten", khoa(ho_ten), lop)
        else:
            k = ("dong", i)
        if k not in hoc_sinh:
            hoc_sinh[k] = {COT_SBD: sbd, COT_HO_TEN: ho_ten, COT_LOP: lop, "_mon": []}
            thu_tu.append(k)
        hs = hoc_sinh[k]
        if not hs[COT_LOP] and lop:
            hs[COT_LOP] = lop
        for m in mon:
            if khoa(m) not in {khoa(x) for x in hs["_mon"]}:
                hs["_mon"].append(m)

    rows = [
        {COT_SBD: hs[COT_SBD], COT_HO_TEN: hs[COT_HO_TEN], COT_LOP: hs[COT_LOP],
         COT_MON: ", ".join(hs["_mon"])}
        for hs in (hoc_sinh[k] for k in thu_tu)
    ]
    so_dong_goc = len(df)
    if len(rows) < so_dong_goc:
        ghi_chu.append(f"Đã gộp {so_dong_goc} dòng thành {len(rows)} học sinh (cùng SBD / cùng tên + lớp).")
    return pd.DataFrame(rows, columns=COT_CHUAN), ghi_chu


def xao_tron_cho_ngoi(hoc_sinh_trong_phong: list[dict]) -> list[dict]:
    """Trả về 1 bản SAO đã xáo trộn ngẫu nhiên thứ tự học sinh trong 1
    phòng — dùng riêng cho SƠ ĐỒ CHỖ NGỒI, không ảnh hưởng danh sách phòng
    thi gốc (danh sách vẫn giữ thứ tự ổn định để dễ dò tên/ký tên)."""
    ban_sao = list(hoc_sinh_trong_phong)
    random.shuffle(ban_sao)
    return ban_sao


# ---------------------------------------------------------------------
# Phân công giáo viên coi thi (giám thị)
# ---------------------------------------------------------------------
_THU_TU_CA = {"sang": 0, "chieu": 1, "toi": 2}


def _khoa_ngay_ca(ngay: str, ca: str):
    """Sắp các buổi thi theo thời gian: ngày dạng dd/mm/yyyy, ca Sáng/Chiều/Tối."""
    so = re.findall(r"\d+", str(ngay or ""))
    if len(so) >= 3:
        khoa_ngay = (int(so[2]), int(so[1]), int(so[0]))
    elif len(so) == 2:
        khoa_ngay = (0, int(so[1]), int(so[0]))
    else:
        khoa_ngay = (9999, 0, 0)
    return khoa_ngay, _THU_TU_CA.get(khoa(ca), 9), str(ngay)


def _cung_mon(mon_thi: str, cac_mon_day: set[str]) -> bool:
    """Môn thi có trùng môn giáo viên dạy không (so khớp mềm: 'Ngữ văn' ~ 'van')."""
    k = khoa(mon_thi).replace("_", "")
    return any(m and (m in k or k in m) for m in (x.replace("_", "") for x in cac_mon_day))


def phan_cong_coi_thi(
    buoi_thi: list[dict], ds_giao_vien: list[str], so_giam_thi: int = 2,
    mon_gv_day: dict[str, set[str]] | None = None, tranh_mon_minh_day: bool = True,
    seed: int | None = None,
) -> tuple[list[dict], list[str]]:
    """buoi_thi: [{"mon", "ngay", "ca", "phong"}] — mỗi phòng thi của mỗi môn.

    Chia đều: ưu tiên GV đang có ít buổi coi nhất; 1 GV không coi 2 phòng
    trong cùng (ngày, ca); nếu tranh_mon_minh_day thì tránh xếp GV coi môn
    mình dạy (thiếu người mới nới điều kiện này).
    Trả về (danh sách {..., "giam_thi": [tên,...]}, cảnh báo)."""
    rng = random.Random(seed)
    mon_gv_day = {gv: {khoa(m) for m in ms} for gv, ms in (mon_gv_day or {}).items()}
    so_buoi = {gv: 0 for gv in ds_giao_vien}
    canh_bao: list[str] = []
    theo_buoi: dict[tuple, list[dict]] = {}
    for b in buoi_thi:
        theo_buoi.setdefault((b["ngay"], b["ca"]), []).append(b)

    ket_qua = []
    for (ngay, ca) in sorted(theo_buoi, key=lambda k: _khoa_ngay_ca(*k)):
        da_dung: set[str] = set()
        for b in theo_buoi[(ngay, ca)]:
            chon: list[str] = []
            for nghiem_ngat in ((True, False) if tranh_mon_minh_day else (False,)):
                ung_vien = [
                    gv for gv in ds_giao_vien
                    if gv not in da_dung and gv not in chon
                    and not (nghiem_ngat and _cung_mon(b["mon"], mon_gv_day.get(gv, set())))
                ]
                rng.shuffle(ung_vien)
                ung_vien.sort(key=lambda gv: so_buoi[gv])
                chon += ung_vien[:so_giam_thi - len(chon)]
                if len(chon) >= so_giam_thi:
                    break
            for gv in chon:
                da_dung.add(gv)
                so_buoi[gv] += 1
            if len(chon) < so_giam_thi:
                canh_bao.append(
                    f"{b['mon']} — {ngay} ca {ca} — phòng {b['phong']}: chỉ đủ {len(chon)}/{so_giam_thi} "
                    "giám thị (không đủ giáo viên rảnh trong buổi này)."
                )
            ket_qua.append({**b, "giam_thi": chon})
    return ket_qua, canh_bao
