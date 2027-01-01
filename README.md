# Quản lý Trường học — TH, THCS và THPT Tân Phú

Ứng dụng web (Streamlit) cho nhà trường: xếp thời khoá biểu tự động (Google OR-Tools CP-SAT), xếp phòng thi,
ghép điểm theo mã phách và đưa điểm lên vnEdu, phân công dạy thay, tài khoản – công bố lịch cho giáo viên.

Bản đang chạy: https://tkbtanphu.streamlit.app/ · lịch sử phiên bản: `phien_ban.py` (mục 🆕 ở thanh bên).

## Các module (thanh bên trái)

| Module | Việc chính |
|---|---|
| 🏠 **Tổng quan** | (quản trị) chỉ số toàn hệ thống, việc cần làm tự gợi ý, đi nhanh 1 chạm. |
| 📅 **Xếp Thời Khoá Biểu** | ① Cấu hình chung (ngày học, tiết, thời gian biểu từng khối) → ② Tổ / GV / Lớp / Phòng → ③ Môn học & phân công → ④ Ưu tiên GV → ⑤ Xếp lịch & kết quả (PDF / Excel, xếp phương án khác, 📢 công bố). |
| 🗂️ **Đợt thi** | Mỗi kỳ thi 1 đợt: tạo · 💾 lưu · 🔒 khoá · lịch sử · 📂 mở lại để xem / ghép điểm / tra cứu. |
| 🪑 **Xếp Phòng Thi** | Lịch kiểm tra · thi tại lớp theo khối · Toán – Văn thi chung khối · môn lựa chọn khối 10–12 · 📋 tổng hợp SBD & phòng (📌 chốt danh sách đã in, ① DS phòng thi chuẩn) · thi thử tốt nghiệp khối 12. |
| 🔐 **Ghép điểm mã phách** | ① Dữ liệu vào (danh sách phòng đã in, DSHS vnEdu, mã phách, file điểm) → ② Kiểm tra (9 hạng mục tự kiểm tra, lỗi / cảnh báo, gán mã trùng tên, dashboard) → ③ Xuất điểm (theo lớp, theo môn toàn trường) → ④ Đưa điểm lên vnEdu (điền cột ĐĐGck của file sổ điểm vnEdu, giữ nguyên điểm đang có). |
| 🔄 **Phân Công Dạy Thay** | Chọn ngày + giáo viên nghỉ → gợi ý giáo viên trống tiết, ưu tiên cùng môn. |
| ☁️ **Lưu trữ SharePoint** | Lưu / tải toàn bộ dữ liệu (file .json + .xlsx), đồng bộ bảng ⇄ SharePoint List — xem `HUONG_DAN_SHAREPOINT.md`. |
| 👥 **Tài khoản & Công bố** | Tài khoản đăng nhập, phân quyền theo email trường, công bố & đăng Teams — xem `PHAN_QUYEN.md`, `TEAMS.md`. |
| 👤 **Lịch của tôi** | Giáo viên xem TKB cá nhân, lớp chủ nhiệm, lịch coi thi, dạy thay đã công bố. |

Vai trò: `admin` (toàn quyền) · `tkb` (TKB & dạy thay) · `thi` (phòng thi & ghép điểm) · `user` (xem lịch) — `auth.py`.

Giao diện kiểu Apple (kính mờ). **Nền sáng / tối:** ⋮ (góc phải trên) → Settings → *Choose app theme*
(cấu hình `[theme.light]` / `[theme.dark]` trong `.streamlit/config.toml`).

## Cấu trúc mã nguồn

```
app.py           điều hướng + màn hình từng module
giao_dien.py     LỚP GIAO DIỆN: design tokens, CSS, component dùng lại (topbar, thẻ, KPI, bảng dữ liệu, trạng thái)
models.py        kiểu dữ liệu (pydantic) cho bộ xếp TKB
scheduler.py     bộ giải CP-SAT — nơi encode các ràng buộc TKB
chan_doan.py     chẩn đoán khi không xếp được TKB
phan_cong.py     chuẩn hoá phân công / tên môn
exports.py       xuất PDF / Excel thời khoá biểu, dạy thay
exam_rooms.py    đọc & chuẩn hoá danh sách học sinh thi
exam_lop.py      thi tại lớp, môn lựa chọn theo lịch
exam_lich.py     lịch kiểm tra
exam_tn.py       thi thử tốt nghiệp, Toán – Văn thi chung khối, in danh sách phòng
ghep_diem.py     ghép điểm theo mã phách, tự kiểm tra, xuất bảng điểm
vnedu_ck.py      điền điểm cuối kì vào file sổ điểm vnEdu
mau_file.py      bộ mẫu file nhập liệu M01–M08 + kiểm tra đúng mẫu + chuyển file cũ
dot_thi.py       đợt thi: chụp / khôi phục dữ liệu 1 kỳ thi, kho lịch sử đợt
storage.py       lưu nháp, sao lưu / khôi phục, SharePoint
auth.py · teams.py · phien_ban.py
assets/          font tiếng Việt cho PDF, logo
docs/THIET_KE_HE_THONG.md   phân tích nghiệp vụ, user flow, kiến trúc, design system, kiểm thử
```

## Chạy trên máy

```bash
python3 -m venv venv && source venv/bin/activate   # Windows: venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Deploy Streamlit Cloud: Main file path = `app.py`; khoá bí mật (đăng nhập, SharePoint, Power Automate) đặt trong
**Secrets** của app (mẫu: `.streamlit/secrets.toml.example`) — không đưa vào kho mã.

## Ràng buộc xếp thời khoá biểu

1. Lệch giờ giữa các khối khi 1 GV dạy toàn trường (K10/11/6-ESL → K12 → K6-9).
2. Đồng giờ trên khối (tiết CLB / môn tự chọn, chia lớp nhỏ theo GV).
3. 2 giáo viên cùng dạy 1 lớp (đồng giảng); 1 giáo viên dạy 2–3 phân môn.
4. Buổi trống chung cho từng tổ chuyên môn (1 buổi/tuần).
5. Giờ phòng máy / GVNN / GVTG cố định trước.
6. Môn 3–4 tiết/tuần tối đa 2 tiết/ngày; môn ≥ 5 tiết/tuần tối đa 3 tiết/ngày; các tiết cùng môn trong ngày liền nhau.
7. Số tiết thực tế theo (khối, ngày) từ thời gian biểu từng khối.

Mỗi khối cần xếp là 1 **Activity**: `periods_per_week` (số tiết/tuần), `blocked_classes` (lớp bị chiếm chỗ),
`teachers` (1 hoặc 2 GV), `sync_key` (các activity phải học cùng giờ), `room_type` + `Room.capacity` (phòng giới
hạn), `fixed_slots` (giờ cố định trước). Lệch giờ theo khối dựa vào `SchoolClass.order_group`.
