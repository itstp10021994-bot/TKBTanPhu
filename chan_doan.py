"""Chẩn đoán vì sao không xếp được thời khoá biểu: lớp / giáo viên / hoạt động thiếu chỗ,
tiết cố định trùng nhau, và thử nới từng ràng buộc tuỳ chọn để tìm ràng buộc gây vướng."""
from __future__ import annotations

import math
from collections import defaultdict

from models import TimetableInput

TEN_RANG_BUOC = {
    "period_spread": "Không dồn tiết trong ngày",
    "no_gap": "Tiết cùng môn trong ngày phải liền nhau",
    "class_compact": "Lớp không có tiết trống giữa buổi",
    "order_group": "Lệch giờ giữa các khối (Nhóm thứ tự)",
    "dept_free_session": "Buổi trống chung theo tổ",
    "room_capacity": "Giới hạn phòng đặc biệt",
    "move_gap": "GV chuyển khối: nghỉ ≥ N phút",
}
TEN_NGAY = {1: "T2", 2: "T3", 3: "T4", 4: "T5", 5: "T6", 6: "T7", 7: "CN"}


def _o_lop(data: TimetableInput) -> dict[str, set]:
    """Các ô (ngày, tiết) mỗi lớp được học — đúng như bộ xếp lịch (thời gian biểu theo khối / nhóm giờ)."""
    cfg = data.config
    tiet = range(1, cfg.periods_per_day + 1)
    gd = {(g.grade, g.day): (set(g.allowed_periods) if g.allowed_periods is not None
                             else set(range(1, g.periods_count + 1))) for g in data.grade_day_periods}
    ra = {}
    for c in data.classes:
        k = c.time_group or c.grade
        ra[c.id] = {(d, p) for d in cfg.days for p in tiet if p in gd.get((k, d), set(tiet))}
    return ra


def _nhan(o) -> str:
    return f"{TEN_NGAY.get(o[0], o[0])} tiết {o[1]}"


def chan_doan(data: TimetableInput, flags: dict | None = None) -> dict:
    """-> {"lop": [...], "gv": [...], "hd": [...], "co_dinh": [...], "tom_tat": [...]}.
    Mỗi dòng lớp / GV: số tiết cần xếp, số tiết có thể xếp, chênh lệch (âm = thiếu chỗ)."""
    flags = flags or {}
    o_lop = _o_lop(data)
    ten_lop = {c.id: c.name for c in data.classes}
    ten_gv = {t.id: t.name for t in data.teachers}
    tat_ca = {(d, p) for d in data.config.days for p in range(1, data.config.periods_per_day + 1)}

    # đơn vị xếp: hoạt động thường, hoặc cả nhóm cùng mã đồng bộ (tính 1 lần cho mỗi lớp)
    nhom = defaultdict(list)
    for a in data.activities:
        nhom[a.sync_key or f"__{a.id}"].append(a)

    def o_hd(a) -> set:
        s = set(tat_ca)
        for cid in a.blocked_classes:
            s &= o_lop.get(cid, tat_ca)
        return s

    can_lop = defaultdict(int)
    can_gv = defaultdict(int)
    o_gv = defaultdict(set)
    hd_loi, co_dinh = [], []
    chiem_lop = defaultdict(list)   # (lớp, ô cố định) -> các đơn vị
    chiem_gv = defaultdict(list)
    for khoa, ds in nhom.items():
        n = max(a.periods_per_week for a in ds)
        lop_nhom = {cid for a in ds for cid in a.blocked_classes}
        o_chung = set(tat_ca)
        for a in ds:
            o_chung &= o_hd(a)
        ten_nhom = ds[0].name if len(ds) == 1 else f"nhóm đồng bộ '{khoa}' ({len(ds)} hoạt động)"
        for cid in lop_nhom:
            can_lop[cid] += n
        gv_nhom = {}
        for a in ds:   # môn chạy lớp: GV chỉ dạy số tiết của hoạt động mình (nằm trong khung n tiết)
            for t in a.teachers:
                gv_nhom[t] = max(gv_nhom.get(t, 0), a.periods_per_week)
        for t, n_gv in gv_nhom.items():
            can_gv[t] += n_gv
            o_gv[t] |= o_chung
        if len(o_chung) < n:
            hd_loi.append(f"**{ten_nhom}** cần {n} tiết nhưng các lớp "
                          f"({', '.join(ten_lop.get(c, c) for c in sorted(lop_nhom))}) chỉ cùng học {len(o_chung)} tiết/tuần.")
        if flags.get("period_spread"):
            cap = 2 if n in (3, 4) else 3 if n >= 5 else None
            ngay = {d for d, _ in o_chung}
            if cap and len(ngay) * cap < n:
                hd_loi.append(f"**{ten_nhom}**: {n} tiết, tối đa {cap} tiết/ngày nhưng chỉ học được {len(ngay)} ngày "
                              "(tắt 'Không dồn tiết trong ngày' hoặc giảm số tiết).")
        for a in ds:
            for s_ in a.fixed_slots:
                o = (s_.day, s_.period)
                if o not in o_hd(a):
                    co_dinh.append(f"**{a.name}** cố định {_nhan(o)} nhưng lớp không học giờ này theo thời gian biểu.")
                for cid in a.blocked_classes:
                    chiem_lop[(cid, o)].append((khoa, a.name))
                for t in a.teachers:
                    chiem_gv[(t, o)].append((khoa, a.name))
    for (cid, o), ds in chiem_lop.items():
        if len({k for k, _ in ds}) > 1:
            co_dinh.append(f"Lớp **{ten_lop.get(cid, cid)}** {_nhan(o)}: cố định trùng giữa "
                           + ", ".join(sorted({t for _, t in ds})) + ".")
    for (t, o), ds in chiem_gv.items():
        if len({k for k, _ in ds}) > 1:
            co_dinh.append(f"GV **{ten_gv.get(t, t)}** {_nhan(o)}: cố định 2 nơi cùng lúc — "
                           + ", ".join(sorted({x for _, x in ds})) + ".")

    for pf in getattr(data, "teacher_prefs", []) or []:   # lịch bận của GV ưu tiên -> bớt ô có thể dạy
        if pf.busy and pf.teacher_id in o_gv:
            o_gv[pf.teacher_id] -= {(s_.day, s_.period) for s_ in pf.busy}
    lop, tom_tat_them = [], []
    khoa_tgb = {g.grade for g in data.grade_day_periods}
    for c in data.classes:
        co = len(o_lop.get(c.id, set()))
        can = can_lop.get(c.id, 0)
        k = c.time_group or c.grade
        tt = "❌ Thiếu chỗ" if can > co else ("⚠️ Vừa khít" if can == co else "✅")
        # lớp đang theo giờ khối chung trong khi thời gian biểu có dòng riêng cùng khối (VD '6 ESL') chưa lớp nào dùng
        khac = sorted(str(x) for x in khoa_tgb if isinstance(x, str) and x != k and str(x).split()[0] == str(c.grade)
                      and not any((o.time_group or o.grade) == x for o in data.classes))
        if can > co and khac:
            tt += f" — TGB có dòng {', '.join(repr(x) for x in khac)} chưa lớp nào dùng: kiểm tra cột Phân hệ"
            tom_tat_them.append(f"Lớp {c.name} đang theo giờ {k if isinstance(k, str) else 'Khối ' + str(k)}; "
                                f"thời gian biểu có dòng {', '.join(repr(x) for x in khac)} chưa lớp nào dùng — "
                                f"nếu {c.name} là lớp ESL, sửa cột Phân hệ = ESL ở bảng Lớp học.")
        lop.append({"Lớp": c.name, "Giờ học theo": k if isinstance(k, str) else f"Khối {k}", "Cần xếp": can,
                    "Có thể học": co, "Chênh lệch": co - can, "Tình trạng": tt})
    gv = []
    for t in data.teachers:
        can = can_gv.get(t.id, 0)
        if not can:
            continue
        co = len(o_gv.get(t.id, set()))
        gv.append({"Giáo viên": t.name, "Số tiết dạy": can, "Ô có thể dạy": co, "Chênh lệch": co - can,
                   "Tình trạng": "❌ Quá tải" if can > co else ("⚠️ Vừa khít" if can >= co - 1 else "✅")})
    lop.sort(key=lambda r: r["Chênh lệch"])
    gv.sort(key=lambda r: r["Chênh lệch"])
    so_lop = sum(1 for r in lop if r["Chênh lệch"] < 0)
    so_gv = sum(1 for r in gv if r["Chênh lệch"] < 0)
    tom_tat = []
    if so_lop:
        tom_tat.append(f"{so_lop} lớp có số tiết cần xếp NHIỀU HƠN số tiết được học theo thời gian biểu.")
        tom_tat += tom_tat_them
    if so_gv:
        tom_tat.append(f"{so_gv} giáo viên có số tiết dạy NHIỀU HƠN số ô có thể dạy.")
    if hd_loi:
        tom_tat.append(f"{len(hd_loi)} hoạt động / nhóm không đủ chỗ.")
    if co_dinh:
        tom_tat.append(f"{len(co_dinh)} lỗi tiết cố định.")
    return {"lop": lop, "gv": gv, "hd": hd_loi, "co_dinh": co_dinh, "tom_tat": tom_tat}


def thu_noi_rang_buoc(data: TimetableInput, flags: dict, giay: float = 20.0) -> list[tuple[str, str]]:
    """Tắt lần lượt từng ràng buộc tuỳ chọn đang bật, giải lại -> [(tên ràng buộc, kết quả)]."""
    from scheduler import solve_timetable, SchedulerError
    d2 = data.model_copy(deep=True)
    d2.config.max_solver_seconds = giay
    ra = []
    bat = [k for k, v in flags.items() if v and k in TEN_RANG_BUOC]
    for k in bat:
        f2 = {**flags, k: False}
        try:
            kq = solve_timetable(d2, enabled=f2)
            ok = kq.status in ("OPTIMAL", "FEASIBLE")
            ra.append((TEN_RANG_BUOC[k], "✅ Tắt ràng buộc này thì XẾP ĐƯỢC" if ok else
                       ("❌ Vẫn không xếp được" if kq.status == "INFEASIBLE" else f"⏳ Chưa tìm ra trong {int(giay)} giây")))
        except SchedulerError as e:
            ra.append((TEN_RANG_BUOC[k], f"⚠️ {e}"))
    if len(bat) > 1:
        try:
            kq = solve_timetable(d2, enabled={**flags, **{k: False for k in bat}})
            ok = kq.status in ("OPTIMAL", "FEASIBLE")
            ra.append(("Tắt TẤT CẢ ràng buộc tuỳ chọn", "✅ Xếp được" if ok else
                       "❌ Vẫn không xếp được → lỗi nằm ở dữ liệu (số tiết, giáo viên, tiết cố định, thời gian biểu)"
                       if kq.status == "INFEASIBLE" else f"⏳ Chưa tìm ra trong {int(giay)} giây"))
        except SchedulerError as e:
            ra.append(("Tắt TẤT CẢ ràng buộc tuỳ chọn", f"⚠️ {e}"))
    return ra
