# Thiết kế hệ thống — Quản lý Trường học Tân Phú

Tài liệu phân tích trước khi thay đổi giao diện / kiến trúc (v4). Nguyên tắc số 1: **không đổi nghiệp vụ đang chạy** —
mọi thay đổi là giao diện, cách tổ chức và hiệu năng; quy tắc xử lý dữ liệu giữ nguyên, có bài kiểm tra hồi quy.

## 1. Người dùng & vai trò

| Vai trò | Ai | Việc thường làm | Module thấy |
|---|---|---|---|
| `admin` | Chuyên viên quản lý hệ thống, BGH | mọi việc, công bố, tài khoản | tất cả + 🏠 Tổng quan |
| `tkb` | Cán bộ xếp TKB | nhập phân công → xếp → công bố; dạy thay hằng ngày | TKB, Dạy thay, Lịch của tôi |
| `thi` | Cán bộ phụ trách thi | xếp phòng, in danh sách, ghép điểm, đưa điểm lên vnEdu | Xếp phòng thi, Ghép điểm, Lịch của tôi |
| `user` | Giáo viên | xem TKB, lịch coi thi, dạy thay đã công bố | Lịch của tôi |

Phân quyền kiểm tra ở 2 lớp: thanh bên chỉ liệt kê module của vai trò (`auth.MODULE_THEO_VAI_TRO`) **và** mỗi module tự
kiểm tra `LA_ADMIN` trước khi cho nhập liệu (không dựa vào việc ẩn menu).

## 2. Kiến trúc thông tin (thanh bên)

```
🏠 Tổng quan                      (admin) trạng thái toàn hệ thống + lối tắt 1 chạm
THỜI KHOÁ BIỂU   📅 Xếp Thời Khoá Biểu · 🔄 Phân Công Dạy Thay
THI CỬ           🪑 Xếp Phòng Thi · 🔐 Ghép điểm mã phách
HỆ THỐNG         ☁️ Lưu trữ SharePoint · 👥 Tài khoản & Công bố
CÁ NHÂN          👤 Lịch của tôi
```
Nhóm theo **miền nghiệp vụ** (TKB ↔ dạy thay dùng chung dữ liệu GV/TKB; xếp phòng ↔ ghép điểm dùng chung danh sách phòng).

## 3. Luồng nghiệp vụ chính (user flow)

### 3.1 Xếp thời khoá biểu
① Cấu hình (ngày, tiết, thời gian biểu khối) → ② Tổ / GV / Lớp / Phòng → ③ Môn học & phân công → ④ Ưu tiên GV →
⑤ Xếp lịch (CP-SAT) → xem / xuất PDF-Excel → 📢 Công bố → giáo viên thấy ở 👤 Lịch của tôi.
- Ngoại lệ: không xếp được → chẩn đoán ràng buộc (`chan_doan.py`), gợi ý nới ràng buộc.

### 3.2 Xếp phòng thi → in → 📌 chốt
Lịch kiểm tra → xếp (thi tại lớp / Toán – Văn / môn lựa chọn / thi thử TN) → 📋 Tổng hợp SBD & phòng → in danh sách →
**📌 Chốt danh sách đã in** (STT cố định như bản in).

### 3.3 Ghép điểm mã phách → vnEdu
① Dữ liệu vào: danh sách phòng ĐÃ IN (📌 bản chốt / 🖨️ file in) · DSHS vnEdu · mã phách · file điểm → app tự ghép phòng
→ ② Kiểm tra (9 hạng mục, lỗi / cảnh báo, 👥 gán mã trùng tên) → ③ Xuất điểm theo lớp / theo môn →
④ Đưa điểm lên vnEdu: **điểm tự lấy** từ kết quả ghép, chỉ tải file sổ điểm vnEdu → tải file đã điền → nhập vnEdu.
- Dữ liệu đầu vào + bảng điểm + mã gán **được lưu** (`gd_luu_vao`, `gd_bang_luu`) → phiên sau không phải tải lại.

### 3.4 Dạy thay (hằng ngày)
Chọn ngày + GV nghỉ → app gợi ý GV trống tiết (ưu tiên cùng môn) → lưu → giáo viên thấy ở Lịch của tôi.

## 4. Quy tắc nghiệp vụ & kiểm tra trùng / ngoại lệ (giữ nguyên)

| Miền | Quy tắc | Xử lý ngoại lệ |
|---|---|---|
| Ghép điểm | STT = thứ tự trên danh sách ĐÃ IN; 2 môn chung phòng: STT theo phòng, không khớp mới thử STT riêng (⚠️) | không cách nào khớp → ❌ |
| Ghép điểm | 1 em – 1 môn chỉ ở 1 phòng | 2 phòng → ❌ kèm chi tiết từng điểm |
| Ghép điểm | mã phách ↔ file điểm: sheet toàn mã lạ → bỏ qua (môn chưa làm phách) | mã có trong phách nhưng không có cột điểm → ❌ |
| Ghép điểm | điểm hợp lệ 0–10; chữ / ngoài thang → ❌; chuỗi lặp, TB phòng lệch > 2σ → ⚠️ | tự kiểm tra đối chiếu lại từng ô |
| Ghép điểm | học sinh ↔ DSHS theo (lớp, tên); trùng tên → gán mã theo SBD (1 mã không gán 2 em) | không có trong DSHS → ❌ |
| Thi tại lớp | bỏ môn lựa chọn khỏi danh sách thi tại lớp (GDCD ≈ GDKT&PL) | — |
| vnEdu | chỉ ghi ô ĐĐGck còn trống; ô đã có điểm khác → giữ, ⚠️ (tuỳ chọn ghi đè); ĐTB để trống | vắng / không thi môn → để trống (không ghi 0) |
| vnEdu | khớp theo Mã học sinh; dự phòng tên + lớp + ngày sinh, không lấy em trùng tên đã có mã khác | trùng tên chưa gán → ⚠️, không điền |
| Lưu trữ | chỉ tự lưu khi dữ liệu đổi (vân tay); SharePoint đọc lỗi → không ghi đè, giữ bản tạm máy chủ | — |

## 5. Kiến trúc phần mềm

```
giao_dien.py   LỚP GIAO DIỆN — design tokens (primitive → semantic → component), CSS, component dùng lại:
               topbar · thẻ · tiêu đề mục · ô KPI · nhóm · bảng dữ liệu (tìm / lọc / tải) · trạng thái
               (trống / lỗi / thành công / đang xử lý) · thanh tiến độ · lối tắt
app.py         điều hướng + màn hình từng module (gọi giao_dien + lớp nghiệp vụ)
ghep_diem.py · vnedu_ck.py · exam_*.py · scheduler.py · phan_cong.py · chan_doan.py   LỚP NGHIỆP VỤ (không import streamlit)
storage.py · auth.py · teams.py   LỚP DỮ LIỆU / TÍCH HỢP (lưu trữ, SharePoint, đăng nhập, Teams)
```
- Lớp nghiệp vụ thuần Python, kiểm thử độc lập được; giao diện chỉ gọi hàm, không tự tính nghiệp vụ.
- Hiệu năng: kết quả ghép điểm / tự kiểm tra **lưu tạm** (`st.cache_data`, khoá theo nội dung đầu vào) → bấm chuyển
  tab, lọc bảng không ghép lại.
- Bảo mật: khoá bí mật chỉ ở Secrets; file tải lên đọc trong bộ nhớ; phân quyền 2 lớp (mục 1).

## 6. Design system

**Phong cách:** Modern Enterprise + Apple Minimalist + Light Glassmorphism; nền sáng mặc định, có nền tối
(⋮ → Settings). Chữ: SF Pro / Inter. Màu nhấn duy nhất: xanh Apple. Trạng thái: xanh lá / cam / đỏ hệ iOS.

| Lớp token | Ví dụ |
|---|---|
| Primitive | `--p-blue-500 #0071E3`, `--p-gray-50 #F5F5F7`, `--p-radius-lg 18px`, `--p-space-4 16px` |
| Semantic | `--s-bg`, `--s-surface` (kính), `--s-text`, `--s-text-muted`, `--s-accent`, `--s-success`, `--s-danger`, `--s-border` |
| Component | `--c-card-bg`, `--c-card-radius`, `--c-btn-primary-bg`, `--c-tab-active-bg`, `--c-kpi-value` |

Trạng thái component: default · hover (nổi nhẹ) · active (ấn xuống) · focus (vòng xanh 2px) · disabled (mờ 50%) ·
loading (spinner). Thông báo: Empty (xám, gợi ý bước tiếp) · Error (đỏ, nói cách sửa) · Success (xanh) · Info.

## 7. Giảm số lần nhấp

- 🏠 Tổng quan: thấy ngay trạng thái mọi module + nút đi thẳng tới việc cần làm (1 chạm).
- Ghép điểm: dữ liệu lưu qua phiên; tab ④ tự lấy điểm; gán mã trùng tên ngay tại tab ④.
- Bảng dữ liệu: ô tìm + lọc + đếm + tải ngay trên bảng (không phải mở mục khác).

## 8. Bảng dữ liệu, chi tiết, hàng loạt (v4.1)

| Nơi | Tìm / lọc | Chi tiết (bấm 1 dòng) | Hàng loạt (tick nhiều dòng) |
|---|---|---|---|
| 🔐 Ghép điểm → Xem điểm | tên · mã · SBD · lọc lớp | điểm + phòng/STT từng môn | tải phần đã chọn |
| 🔐 Lỗi & cảnh báo · thiếu điểm · bất thường · đối soát | có | — | tải Excel |
| 🪑 Tổng hợp SBD & phòng | có | phòng thi từng môn | tải phần đã chọn |
| 🪑 Thi tại lớp · lịch thi chính · phòng × buổi | có (lọc phòng / lớp / khối / môn) | — | tải Excel |
| 🔄 Tra cứu dạy thay | lọc ngày · GV nghỉ · GV dạy thay | — | tải phần đã chọn |

**Bảng nhập liệu** (TKB, phân công, phòng, tài khoản) **giữ nguyên** `data_editor`: lọc trên bảng đang sửa dễ làm lệch / mất
dòng khi lưu — quyết định có chủ đích để không mất dữ liệu.

## 9. Chuẩn hoá file nhập (v4.2)

Mọi ô tải file đi qua `mau_file.py` (1 nguồn): **chỉ file đúng mẫu mới được nhập**.

| Mã | File | Cột bắt buộc | Nhóm |
|---|---|---|---|
| M01 | Phòng của trường | Tên phòng | mẫu app |
| M02 | DSHS toàn trường + nhóm môn | Lớp · Họ và tên | mẫu app |
| M03 | Nhóm môn & thi TN khối 12 | Lớp · Họ và tên · Môn lựa chọn | mẫu app |
| M04 | Phòng thi tốt nghiệp | Tên phòng · Sức chứa | mẫu app |
| M05 | DS học sinh (thi tại lớp) | Họ và tên · Lớp | mẫu app |
| M06 | ① DS phòng thi | Phòng · STT · Họ và tên · Lớp | mẫu app |
| M07 | ② Mã phách | Khối · Phòng + ≥ 1 cột môn | mẫu app |
| M08 | ③ Điểm theo mã phách | STT (+ hàng mã phách) | mẫu app |
| V01 / V02 | DSHS / sổ điểm xuất từ vnEdu | cấu trúc vnEdu | vnEdu |
| A01 / A02 / A03 / L01 | DS phòng đã in · tổng hợp SBD · bảng điểm · lịch kiểm tra | cấu trúc app xuất | app |
| Bảng TKB | Tổ · GV · Lớp · Phòng · phân công… | đủ các cột như bảng hiện tại | mẫu = 📥 Xuất Excel |

Quy tắc: tìm trong 15 dòng đầu mỗi sheet 1 dòng có đủ cột bắt buộc (không phân biệt hoa thường / xuống dòng;
cho phép ghi thêm sau tên cột, VD "Lớp 2026-2027"). Sai → không nhập, báo sheet · dòng · cột thiếu. File cũ → 🔁 chuyển
sang mẫu chuẩn (đã kiểm: mã phách HK1 29 phòng, 5.436 ô điểm đọc lại giống hệt).

## 10. Đợt thi (v4.3)

**User flow:** 🗂️ Đợt thi → ➕ Tạo đợt (loại · năm học · trống / chép) → 🪑 xếp phòng · in · 📌 chốt → 🔐 ghép điểm →
💾 Lưu đợt (thanh đợt ở đầu 2 module, 1 chạm) → 🔒 Khoá khi xong. Sau này: Lịch sử đợt → bấm đợt → 📂 Mở đợt này.

| Thuộc đợt | Không thuộc đợt |
|---|---|
| bảng HS dự thi · HS thi TN · HS thi tại lớp · phòng thi · môn thi · giám thị · lịch kiểm tra · lịch môn phụ | TKB, GV, lớp, phân công, phòng của trường |
| cài đặt exam_* · tn_* · tl_* · lkl_* · lcl_* · tv_* | tài khoản, công bố |
| kết quả xếp phòng, 📌 chốt in, gd_luu_vao (đầu vào ghép + mã gán), gd_bang_luu (bảng điểm) | |

**Quy tắc:**
- Mở / tạo đợt khác → **tự lưu** đợt đang làm (trừ đợt 🔒), rồi mới nạp; tên đợt không trùng.
- 🔒 Đợt khoá: không ghi đè; thay đổi trên màn hình không vào đợt (có cảnh báo).
- Đổi đợt → tăng "vòng nạp" → mọi ô tải file đổi khoá (file đợt trước không ghi đè dữ liệu đợt vừa mở).
- So "có thay đổi chưa lưu" bằng vân tay nội dung (bỏ mã nội bộ, chuẩn hoá kiểu số).
- Kho `dot_thi` (máy chủ + SharePoint DotThi_TKB) chỉ ghi khi Lưu / Tạo / Mở / Khoá / Xoá — bản nháp tự động vẫn nhẹ.

## 11. Kiểm thử

- Hồi quy nghiệp vụ (dữ liệu HK1 thật): 5.448/5.448 ô điểm khớp; 4 lỗi dữ liệu thật giữ nguyên; điền CK vnEdu đúng
  từng em (kể cả trùng tên); khôi phục dữ liệu qua phiên; xếp TKB mẫu OPTIMAL.
- Giao diện: chụp màn hình từng module ở nền sáng / tối, khổ 1400px và điện thoại.
- Lỗi thao tác: tải nhầm file, thiếu file, file hỏng, chưa đủ dữ liệu → có trạng thái rõ ràng, không sập trang.
