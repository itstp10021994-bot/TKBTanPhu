"""Phiên bản ứng dụng — TĂNG mỗi lần cập nhật (x.y.z: x đổi lớn, y thêm tính năng, z sửa lỗi)
và ghi 1 dòng vào LICH_SU (mới nhất ở đầu). Hiện ở cuối thanh bên + mục "Có gì mới"."""

PHIEN_BAN = "2.34.0"
NGAY_PHAT_HANH = "09/12/2026"

LICH_SU = [
    ("2.34.0", "10/12/2026", ["Xếp phòng thi: khung tuỳ chọn chung mọi tab — 🔀 Trộn lớp giữa các phòng (Toán – Văn chung khối, môn lựa chọn: mỗi phòng nhiều lớp, trong phòng vẫn theo SBD) và 🎲 Xáo trộn chỗ ngồi trên sơ đồ (mọi nút sơ đồ: thi tại lớp, Toán – Văn, môn lựa chọn, thi thử TN — học sinh cùng lớp không ngồi cạnh nhau; nút Xáo lại đổi phương án). Lưu cùng dữ liệu."]),
    ("2.33.2", "10/12/2026", ["Lịch kiểm tra từng lớp: đường nét đứt vàng phân cách tuần 1 và tuần 2."]),
    ("2.33.1", "10/12/2026", ["Lịch kiểm tra từng lớp: thẻ ngày đặc biệt (Học sinh nghỉ – Giáo viên chấm bài thi) đổi sang nền trắng, viền và chữ đỏ."]),
    ("2.33.0", "10/12/2026", ["Lịch kiểm tra từng lớp: ô 📥 Lịch thi môn phụ (Tin học, Công nghệ, GDTC…) — chỉ dùng để in lịch từng lớp, không xếp phòng; đọc được file cùng mẫu lịch chính hoặc bảng Ngày · Lớp / Khối · Môn · Giờ; thẻ môn phụ màu xanh nhạt; sửa được trực tiếp, lưu cùng dữ liệu. Bỏ phần ghi chú cuối trang."]),
    ("2.32.2", "10/12/2026", ["Tổng hợp SBD & phòng (Excel): ô môn lựa chọn không thi để trống, gạch chéo xám giống mẫu in phòng thi."]),
    ("2.32.1", "10/12/2026", ["Tổng hợp SBD & phòng: môn lựa chọn học sinh không học (không thi) ghi '//////' (Excel: chữ xám, nền gạch chéo); ô trống chỉ còn nghĩa là môn chưa xếp phòng."]),
    ("2.32.0", "10/12/2026", ["Lịch kiểm tra từng lớp dạng 2 tuần trên / dưới (Thứ 2 → Thứ 6, VD 14–18/12 và 21–25/12), tiêu đề thứ song ngữ 1 lần, mỗi tuần chia Sáng / Chiều; ô 'Ngày đặc biệt' (mặc định Thứ 6 tuần cuối: Học sinh nghỉ – Giáo viên chấm bài thi) ghi 1 thẻ cho cả ngày; ngày kiểm tra theo TKB ghi 'KT tại lớp theo TKB'.",
                              "Môn lựa chọn: tick 🔗 cho phép gộp 2 môn thi cùng giờ vào 1 phòng (chỉ khi bớt được phòng; phòng ghi 'Địa lí + Sinh học', mỗi học sinh giữ môn của mình)."]),
    ("2.31.2", "10/12/2026", ["Tab 📋 Tổng hợp: mỗi cột môn ghi kèm ngày · giờ làm bài (VD Ngữ văn (21/12 · 07:30–09:00)); Excel in tiêu đề 3 dòng gọn: môn / ngày / giờ."]),
    ("2.31.1", "10/12/2026", ["Ràng buộc: trùng giờ thì 1 phòng chỉ 1 môn thi — xếp môn lựa chọn tự tránh mọi phòng đang bận TRÙNG GIỜ (thi tại lớp, Toán – Văn, môn lựa chọn khối khác; xét theo giờ có mặt → kết thúc, không chỉ cùng ca); tab 📋 Tổng hợp kiểm tra và liệt kê các phòng bị 2 môn trùng giờ."]),
    ("2.31.0", "10/12/2026", ["Tab mới 📋 Tổng hợp SBD & phòng (Xếp phòng thi): mỗi học sinh 1 dòng — SBD, họ tên, lớp và phòng thi của TỪNG môn theo lịch, gom từ Thi tại lớp, Toán – Văn chung khối, Môn lựa chọn; xem theo lớp; tải Excel in A4 ngang (toàn trường + mỗi lớp 1 sheet)."]),
    ("2.30.3", "09/12/2026", ["Mẫu lịch kiểm tra từng lớp: thay cả cụm logo + tên trường (bản mờ trong ảnh nền) bằng logo gốc nét của trường; bỏ phần tải logo lên."]),
    ("2.30.2", "09/12/2026", ["Tab 📚 Môn lựa chọn chỉ còn 3 module khối 10 · 11 · 12: bỏ phần xếp thủ công chung mọi khối (DS học sinh / môn thi / phòng thi cũ), bỏ bảng buổi thi gộp khối và 2 nút điền môn / tạo phòng cũ ở ô nhập DSHS."]),
    ("2.30.1", "09/12/2026", ["Tăng tốc: các file tải về (mẫu in, sơ đồ chỗ ngồi, Excel…) chỉ tạo khi bấm tải thay vì tạo sẵn mỗi lần trang chạy lại — trang Xếp phòng thi chạy lại 5 s → ~1,5 s; ảnh lịch kiểm tra nén nhanh hơn (40 lớp: JPG 13 s → 3 s, PNG 10 s → 4 s); bấm tải không làm trang chạy lại."]),
    ("2.30.0", "09/12/2026", ["Tab 📚 Môn lựa chọn chia 3 module riêng khối 10 · 11 · 12 (xếp / xem / in riêng, phòng khối khác cùng giờ tự bỏ qua). Ưu tiên phòng của các lớp HỌC môn đó (VD Lý: 12C1, 12C2, 12C3 → phòng của 3 lớp), luôn đủ sức chứa. Khối 12: môn lựa chọn trùng môn thi TN → nhóm phòng 'Thi TN môn này', khác → phòng riêng.",
                              "Lịch kiểm tra từng lớp: tải logo trường lên app để thay logo trên mẫu (dùng chung logo mẫu TKB); không tải thì giữ logo gốc."]),
    ("2.29.2", "09/12/2026", ["Lịch kiểm tra từng lớp: bỏ ô chọn định dạng — tạo xong hiện luôn 3 nút tải PDF · Ảnh PNG · Ảnh JPG (ảnh chỉ tạo khi bấm tải, nhiều lớp gom .zip)."]),
    ("2.29.1", "09/12/2026", ["Sửa lỗi AttributeError khi xuất ảnh lịch kiểm tra trên Streamlit Cloud: module exam_lich / exam_lop cũ còn trong bộ nhớ nay được tự nạp lại khi code cập nhật."]),
    ("2.29.0", "09/12/2026", ["Lịch kiểm tra từng lớp: chọn xuất PDF / Ảnh PNG / Ảnh JPG — ảnh nét (≈2900×2060), mỗi lớp 1 ảnh đặt tên theo lớp; nhiều lớp gom 1 file .zip."]),
    ("2.28.2", "09/12/2026", ["Lịch kiểm tra từng lớp: ghi chú canh giữa bảng, có vạch ngăn phía trên."]),
    ("2.28.1", "09/12/2026", ["Lịch kiểm tra từng lớp: ghi chú xuống dòng theo cụm (sau dấu “:” “,”), không còn tách chữ “thời khoá biểu” sang 2 dòng."]),
    ("2.28.0", "09/12/2026", ["Lịch kiểm tra từng lớp dùng nền mẫu mới của trường (bảng đen khung vàng): chữ thứ in sẵn đã xoá để ghi thứ song ngữ theo lịch, chữ chân trang gõ lại bằng chữ thật cho nét; tiêu đề gọn trong dải đầu trang; thẻ thi to hơn; ghi chú chữ to, tự xuống dòng."]),
    ("2.27.2", "09/12/2026", ["Lịch kiểm tra từng lớp: thứ song ngữ (THỨ NĂM / THURSDAY), chia 2 hàng SÁNG / CHIỀU (Morning / Afternoon), bỏ dòng thời gian ra về."]),
    ("2.27.1", "09/12/2026", ["Lịch kiểm tra từng lớp: các ngày thi xếp liên tiếp, không chia tuần (VD Thứ Năm 17/12 → Thứ Tư 23/12), tiêu đề thứ + ngày tự vẽ theo lịch, thẻ rộng hơn."]),
    ("2.27.0", "09/12/2026", ["Lịch kiểm tra từng lớp dạng gọn: mỗi lớp 1 trang, từng tuần / từng thứ chỉ ghi giờ làm bài + môn lớp đó kiểm tra (thẻ nổi 3D, có giờ có mặt), ngày không thi ghi “Học theo TKB”; ghi chú cuối trang: Môn Công nghệ, Tin học…: kiểm tra tại lớp theo thời khoá biểu từ ngày … đến ngày …"]),
    ("2.26.2", "09/12/2026", ["Lịch kiểm tra từng lớp: ô thi chỉ ghi môn + giờ (bỏ chữ thi chung / tại lớp / lựa chọn); môn lựa chọn theo đúng môn lớp học (Môn cụ thể trong phân công, chưa có thì theo DSHS nhóm môn), môn thi cùng giờ gộp 1 ô (VD Địa lí / Sinh học); không ghi các ghi chú tự học… vào tiết; chú thích cuối trang các môn kiểm tra tại lớp theo TKB (Công nghệ, Tin học…) như file lịch."]),
    ("2.26.1", "09/12/2026", ["Lịch kiểm tra từng lớp: cột trái ghi khung giờ học thật của lớp thay cho “Tiết n” (ngày nào giờ khác thì ghi giờ ngay trong ô), nghỉ trưa có giờ; chỉ giữ nền bảng đen của mẫu, các ô vẽ lại dạng nổi 3D (bóng đổ, gờ, vệt sáng)."]),
    ("2.26.0", "09/12/2026", ["Tab 📅 mục 5: 🖨️ In lịch kiểm tra từng lớp theo mẫu bảng đen của trường — mỗi lớp mỗi tuần 1 trang; môn thi đặt đúng các tiết trùng giờ làm bài (theo thời gian biểu của lớp, có giờ có mặt), phân màu thi tại lớp / chung khối / môn lựa chọn (chỉ lớp có HS đăng ký) / kiểm tra theo TKB; ghi chú của lịch (tự học, học bình thường, đi ăn sớm…) vào đúng tiết; tiết còn lại ghi môn theo thời khoá biểu thực tế."]),
    ("2.25.1", "09/12/2026", ["Môn lựa chọn theo lịch: bảng 🚪 Phòng ưu tiên từng khối (VD khối 10: P.101, P.102…) — khối dùng lần lượt các phòng đã chọn, phòng đã có buổi khác cùng giờ thì bỏ qua; nút điền nhanh phòng của các lớp trong khối; lưu cùng dữ liệu."]),
    ("2.25.0", "09/12/2026", ["Tab 📚 có mục 📅 Xếp môn lựa chọn theo lịch — từng khối: mỗi buổi thi trong lịch chia số phòng cho từng khối theo số học sinh, buổi cùng giờ đánh số phòng nối tiếp, SBD chung cả kỳ thi; mỗi khối mẫu in / sơ đồ / Excel riêng; tên phòng thật sửa được; tab 📅 đối chiếu số phòng môn lựa chọn."]),
    ("2.24.2", "09/12/2026", ["Toán – Văn thi chung: MỖI KHỐI một mục riêng (khối 9 thi khối 9, khối 12 thi khối 12) — phòng, danh sách, mẫu in riêng; khối thi cùng giờ chia số phòng của lịch theo số học sinh và đánh số phòng nối tiếp để không trùng."]),
    ("2.24.1", "09/12/2026", ["Toán – Văn thi chung: buổi thi trong lịch có 1 khối thi chung thì mọi khối cùng buổi vào chung nhóm (VD khối 9 + 12) dù kế hoạch chưa ghi; ô nhập tên phòng thật (mỗi dòng 1 tên) + nút ✏️ Áp dụng tên phòng không cần xếp lại."]),
    ("2.24.0", "09/12/2026", ["Tab mới 🔀 Toán – Văn (thi chung khối): các khối không thi tại lớp (VD khối 9 + 12) thi chung cùng giờ — gộp dãy phòng nối tiếp đúng số phòng trong lịch, chia phòng theo tỉ lệ học sinh từng khối, trộn lớp theo SBD chung; xuất danh sách phòng (mẫu in), sơ đồ chỗ ngồi, Excel; đối chiếu số phòng với lịch."]),
    ("2.23.1", "09/12/2026", ["SBD mặc định chạy liên tục toàn trường (khối 6 → khối 12), vẫn chọn được kiểu mỗi khối đánh lại."]),
    ("2.23.0", "09/12/2026", ["SBD duy nhất cho cả kỳ thi: tab 🏫 đánh SBD toàn trường (mọi khối), tab 📚 môn lựa chọn và tab 🎓 thi TN / Toán–Văn / môn lựa chọn thi riêng dùng lại đúng số đó; 2 em trùng họ tên cùng lớp vẫn 2 số khác nhau."]),
    ("2.22.0", "09/12/2026", ["Môn thi theo đúng file lịch kiểm tra: kế hoạch thi từng khối tự lấy môn trong lịch (tại lớp / chung khối / môn lựa chọn), nút 📅 Lấy môn theo lịch kiểm tra; tên môn ở tab 📚 và bước ⑤ thi TN giữ như lịch (VD GDKTPL), vẫn khớp với môn của học sinh."]),
    ("2.21.0", "09/12/2026", ["Môn lựa chọn thi CHUNG TRONG TỪNG KHỐI: lịch ghi khối 10, 11, 12 thì tách mỗi khối 1 buổi thi (phòng, danh sách riêng, VD GDKT&PL (Khối 10)); các buổi thi cùng ngày + ca không dùng trùng phòng; tạo phòng theo lúc đông nhất; xuất danh sách và mẫu in phòng thi theo từng khối."]),
    ("2.20.0", "09/12/2026", ["Xếp phòng thi: nhập 1 file DSHS + nhóm môn (Lớp, Họ tên, các cột Địa / GDKTPL / Hóa / Sinh, Môn thi TN) điền cả 3 tab; nút điền môn thi tab 📚 từ lịch kiểm tra (môn, lớp áp dụng, ngày, ca theo giờ) và tạo đủ phòng; 1 môn thi 2 buổi (VD Hóa học K10 và K11–12) không còn đè kết quả."]),
    ("2.19.0", "09/12/2026", ["Xếp phòng thi có tab 📅 Lịch kiểm tra: nhập file lịch của trường (.xls/.xlsx, hiểu ô gộp ngày/buổi, khối kiểu K9, 12 · K.THCS · T.Tr), xem / xuất lịch từng khối kèm giờ có mặt – làm bài – kết thúc, đối chiếu số phòng với phòng đã xếp (tự nhận ra môn thi tại lớp / chung khối / môn lựa chọn), phân công giám thị theo đúng khung giờ (không coi 2 buổi chồng giờ)."]),
    ("2.18.0", "09/12/2026", ["Thi tại lớp: bảng Kế hoạch thi theo khối (môn tại lớp / môn thi chung toàn khối) — mặc định theo quy định trường: 6–8 tại lớp hết, 9 Toán–Văn chung khối, 10–11 tại lớp (môn lựa chọn ở tab 📚), 12 ở tab 🎓; phòng thi chung trộn lớp theo SBD. Thi tốt nghiệp: cột Môn lựa chọn + bước ⑤ — môn lựa chọn trùng môn TN thi chung, không trùng xếp phòng thi riêng."]),
    ("2.17.0", "09/12/2026", ["Xếp phòng thi chia 3 chế độ: 🏫 Thi tại lớp theo khối (mới — mỗi lớp thi tại phòng của lớp, lớp đông tự tách phòng, SBD theo khối / toàn trường, in danh sách phòng + sơ đồ chỗ ngồi theo mẫu trường); 📚 Môn lựa chọn (không thi TN); 🎓 Môn lựa chọn + thi tốt nghiệp khối 12."]),
    ("2.16.0", "09/12/2026", ["Mẫu PDF thời khoá biểu GIÁO VIÊN mới: tiêu đề 'Thời khoá biểu giáo viên' + tổ, số tiết, số buổi; ô ghi môn (đậm, màu theo môn), lớp + phòng, giờ thực; học chung ghi theo khối; chú thích môn và lớp dạy. Nút 👩‍🏫 Tạo PDF TKB giáo viên ở tab kết quả (mỗi GV 1 trang)."]),
    ("2.15.0", "09/12/2026", ["Môn lựa chọn theo lớp: mỗi dòng GV ghi đúng các lớp học môn cụ thể của mình (VD Vật lí: 12C1, 12C2 · Hóa học: 12C2); các dòng cùng môn có lớp đan xen tự gom thành 1 khung giờ chung. TKB lớp ghi 'Môn TN1: Vật lí, Tiếng anh'; bảng 📚 Môn lựa chọn theo lớp ở mục Phân công."]),
    ("2.14.0", "09/12/2026", ["Phân công có cột 'Môn cụ thể': ghi GV dạy môn gì trong khung chạy lớp (VD Bùi Công Dũng — Môn LC 1 — Vật lí). TKB lớp vẫn ghi 'Môn LC 1'; TKB giáo viên ghi 'Môn LC 1 · Vật lí'; khi hiện tên GV và trong PDF ghi 'GV: Vật lí'."]),
    ("2.13.0", "09/12/2026", ["Tab ④ Ưu tiên GV: lịch bận (bắt buộc tránh), buổi / ngày muốn dạy, dạy gọn ít buổi — đáp ứng theo thứ tự ưu tiên; tuỳ chọn xếp GV ưu tiên TRƯỚC (2 bước: tối ưu lịch GV ưu tiên rồi giữ cố định, xếp phần còn lại). Chẩn đoán tính cả lịch bận."]),
    ("2.12.0", "09/12/2026", ["Môn học tiết đôi (mặc định Tin học): các tiết của mỗi lớp xếp theo cặp 2 tiết liền nhau trong cùng buổi; chọn thêm môn ở mục ràng buộc."]),
    ("2.11.0", "09/12/2026", ["Phân công có cột Phòng: gắn phòng cố định cho GV + môn (VD Tin học của thầy Cường ở Phòng máy 1); mỗi phòng chỉ 1 lớp mỗi tiết, phòng cụ thể vẫn tính vào số phòng cùng loại; TKB lớp / GV và PDF ghi tên phòng."]),
    ("2.10.0", "09/12/2026", ["Ràng buộc mới 'GV chuyển khối: nghỉ ≥ 5 phút': tính theo GIỜ THỰC ở Thời gian biểu, GV dạy 2 lớp khác khối trong ngày thì tiết sau bắt đầu sau khi tiết trước kết thúc ít nhất 5 phút (đổi được số phút), không trùng giờ kết thúc – bắt đầu, không chồng giờ; cùng khối khác nhóm giờ (6 ESL – 6) chỉ cấm chồng giờ."]),
    ("2.9.1", "09/12/2026", ["PDF thời khoá biểu (lớp / giáo viên) in ảnh trường chìm phía dưới bảng; đổi ảnh hoặc tắt ở nút Logo & ảnh nền (tab Cấu hình)."]),
    ("2.9.0", "09/12/2026", ["Môn chạy lớp (Môn TN1/TN2, Môn LC1/LC2, Năng khiếu, CLB thể thao): mỗi GV 1 dòng phân công 'Học chung' cùng môn + cùng nhóm lớp -> tự gom thành 1 khung giờ chung của khối; GV dạy ít tiết hơn khung thì xếp trong khung đó. Lưới TKB lớp ghi tên môn 1 lần, PDF gộp tên các GV."]),
    ("2.8.3", "09/12/2026", ["Chẩn đoán lớp: thêm cột 'Giờ học theo' (Khối 6 / 6 ESL / tên lớp); lớp thiếu chỗ trong khi thời gian biểu có dòng riêng cùng khối chưa lớp nào dùng (VD '6 ESL') -> nhắc sửa cột Phân hệ."]),
    ("2.8.2", "09/12/2026", ["Thời gian biểu từng khối hiện theo TỪNG NGÀY (cột Thứ 2 … Thứ 6): giờ từng tiết, ra chơi / nghỉ giữa tiết của mỗi ngày; ngày có giờ sáng khác (VD 5 tiết sáng theo giờ khối 12) được tô màu."]),
    ("2.8.1", "09/12/2026", ["Sửa lỗi AttributeError sau khi cập nhật: app tự nạp lại các module đã đổi thay vì dùng bản cũ còn trong bộ nhớ."]),
    ("2.8.0", "09/12/2026", ["Phân công: 1 dòng ghi được nhiều giáo viên cùng dạy (VD 'Cô A; Mr.B' — người đầu là GV chính, còn lại đồng giảng), dùng cho tiết tăng cường có GV nước ngoài, câu lạc bộ, năng khiếu, môn tự chọn; tổng tiết từng GV tính cả tiết đồng giảng."]),
    ("2.7.0", "09/12/2026", ["Chẩn đoán khi không xếp được TKB: lớp nào thiếu chỗ (cần xếp / có thể học), giáo viên nào quá tải, hoạt động không đủ chỗ, tiết cố định trùng; thử nới từng ràng buộc để tìm ràng buộc gây vướng; nút 🔍 Kiểm tra dữ liệu trước khi xếp."]),
    ("2.6.5", "09/12/2026", ["Thời gian biểu hiển thị theo mẫu thông báo của trường: gộp các khối cùng giờ (VD Khối 6 IEP · 7 · 8 · 9), có dòng ra chơi / nghỉ giữa tiết và lưu ý ngày khác giờ."]),
    ("2.6.4", "08/12/2026", ["Bảng Lớp học: cột Phân hệ (IEP / ESL) thay cho Nhóm giờ học; lớp ESL dùng giờ dòng 'khối + ESL' (VD 6 ESL) ở Thời gian biểu, dữ liệu cũ tự chuyển."]),
    ("2.6.3", "08/12/2026", ["Các khung đặt 2 cột bằng nhau đầu và đuôi; thanh tab không còn dính đè lên tiêu đề khi cuộn; khung Cấu hình thêm tóm tắt buổi học + ô logo; bảng Lớp cao vừa khung."]),
    ("2.6.2", "08/12/2026", ["Bố cục gọn: Cấu hình + Thời gian biểu cạnh nhau; Lớp bên trái, Tổ + Phòng bên phải; 4 bước thành nhãn trong băng tiêu đề; nút Xếp TKB cạnh tiêu đề; gộp Cố định tiết / Nâng cao vào hàng nút Phân công; nút Lưu / Xoá gọn, bỏ dòng hướng dẫn lặp."]),
    ("2.6.1", "08/12/2026", ["Mẫu TKB in mới: mỗi lớp 1 trang A4, băng tiêu đề có logo trường, GVCN, bảng nổi 3D, màu theo môn, chú thích số tiết; tải logo ở Cấu hình chung.", "Nút công cụ cùng kiểu, xếp cạnh tiêu đề mục; dòng TỔNG cuối bảng số tiết (tự cộng); cột bảng giữ đúng độ rộng."]),
    ("2.6.0", "08/12/2026", ["Phân công mới: bảng Số tiết từng môn theo lớp (xem theo khối, tổng tiết) + bảng Phân công giảng dạy của GV; danh sách xếp lịch tự sinh, giữ tiết cố định.", "Thời gian biểu: chỉ hiện bảng theo khối; Tạo nhanh / Sửa bảng / Nhập Excel mở trong cửa sổ nổi.", "Nút 📤 Nhập Excel mở cửa sổ nổi (mọi bảng); cột bảng rộng theo nội dung, viền nổi 3D; diễn giải ngắn gọn, gạch đầu dòng."]),
    ("2.5.1", "08/12/2026", ["Giao diện gọn hơn: chữ nhỏ lại, khoảng cách hẹp, ô nhập / nút / dòng bảng thấp hơn; ô Nhập Excel gọn 1 dòng.", "Bảng nhập: cột 🗑 hẹp, ô chọn bỏ trống hiện '—' (không còn None), cột vừa khung; gom 4 dòng ràng buộc luôn bật thành 1 dòng."]),
    ("2.5.0", "08/12/2026", ["Giao diện mới: tông xanh da trời, font Be Vietnam Pro, thanh bên và thanh tab gọn (tab dính khi cuộn), thẻ nổi 3D.", "Phân hệ con (Cố định tiết, Lấy học sinh từ SharePoint, Tạo nhanh thời gian biểu) mở trong cửa sổ nổi 3D, nền mờ.", "Tên môn chuẩn, không kèm tên GV ở mọi nơi (xem, PDF, Excel, Teams, Lịch của tôi, dạy thay); gom xem/xuất kết quả: 1 công tắc Hiện tên GV, 2 nút xuất, 3 chế độ xem.", "Module Xếp TKB: 4 bước đánh số ① ② ③ ④, ô tổng quan theo từng bước; bảng nhập không còn hiện chữ None."]),
    ("2.4.0", "08/12/2026", ["Xem / xuất TKB theo lớp CHỈ tên môn chuẩn (không tên GV): xem từng lớp, xem toàn trường, PDF và Excel."]),
    ("2.3.9", "08/12/2026", ["Khung 📌 Cố định tiết: chọn Thứ – Tiết cố định cho môn lựa chọn, CLB, sinh hoạt (nhiều hoạt động 1 lần).", "Cột Cố định trước ghi đúng thứ: T2:1, T4:3 (dạng cũ 1:1 vẫn dùng được)."]),
    ("2.3.8", "08/12/2026", ["Bảng nhập liệu: thêm cột 🗑 Xoá và nút 'Xoá dòng đã đánh dấu' (dễ xoá dòng hơn)."]),
    ("2.3.7", "08/12/2026", ["Lấy học sinh từ SharePoint: phát hiện & bỏ học sinh nhập trùng trong List, hiện số dòng theo từng trạng thái để đối chiếu."]),
    ("2.3.6", "08/12/2026", ["Lấy học sinh từ SharePoint: nhận cột 'Tình trạng hồ sơ', lấy tất cả trừ Không học tiếp / Rút hồ sơ."]),
    ("2.3.5", "08/12/2026", ["Lấy học sinh từ SharePoint tuyển sinh: mặc định CHỈ lấy học sinh đang học (tự nhận cột Trạng thái)."]),
    ("2.3.4", "08/12/2026", ["Thời gian biểu: cột Khối ghi được TÊN LỚP (VD 6.1) để lớp đó có giờ học riêng."]),
    ("2.3.3", "09/11/2026", ["Sơ đồ chỗ ngồi thi tốt nghiệp chỉ ghi số báo danh (app + file in)."]),
    ("2.3.2", "09/11/2026", ["Sửa in: mỗi phòng đúng 1 trang trong Excel (danh sách phòng ngang / dọc, sơ đồ "
                             "chỗ ngồi) — dùng tỉ lệ in cố định thay cho 'Fit to' (Excel bỏ qua ngắt trang)."]),
    ("2.3.1", "09/11/2026", ["Danh sách phòng môn tự chọn in khổ A4 NGANG, mỗi phòng 1 trang."]),
    ("2.3.0", "09/11/2026", [
        "Thi tốt nghiệp — danh sách phòng môn tự chọn ghi rõ từng em: cột Môn 1 (ca 1), Môn 2 (ca 2); tiêu đề "
        "cột môn ghi kèm ca; sơ đồ chỗ ngồi ghi 'Ca 1: …  Ca 2: …'.",
    ]),
    ("2.2.0", "09/11/2026", [
        "Thi tốt nghiệp: danh sách theo lớp — SBD và phòng thi cả 4 môn (Ngữ văn, Toán, 2 môn tự chọn); "
        "xem theo lớp trên app, Excel có sheet toàn trường + mỗi lớp 1 sheet.",
    ]),
    ("2.1.0", "07/11/2026", [
        "Thi tốt nghiệp: sơ đồ chỗ ngồi từng phòng (xem trên app + in Excel mỗi phòng 1 trang) cho môn tự chọn "
        "và Toán – Ngữ văn; chỉnh số dãy bàn, hiện / ẩn họ tên.",
    ]),
    ("2.0.0", "07/11/2026", [
        "Nhập liệu bằng form: sửa / thêm / xoá nhiều dòng rồi bấm Lưu 1 lần — app không còn nhảy sau mỗi ô.",
        "Lưu SharePoint nhanh hơn: dữ liệu được nén trước khi gửi, mỗi mục chứa nhiều hơn → ít lượt ghi / đọc.",
        "Thanh bên gọn: 1 ô trạng thái lưu, số phiên bản, mục Có gì mới; tiêu đề module gọn hơn.",
        "Xếp phòng thi: hết giờ tối ưu thì tự nới ràng buộc rồi xếp lại (không rơi về cách xếp thường).",
    ]),
    ("1.9.0", "07/11/2026", [
        "Thi tốt nghiệp chia 5 bước có thanh tiến trình; tài khoản & phân quyền (admin / quản lý TKB / "
        "quản lý phòng thi / giáo viên) ngay trên app.",
    ]),
    ("1.8.0", "06/11/2026", [
        "Thi tốt nghiệp: xuất danh sách phòng đúng mẫu của trường (tiêu ngữ, kẻ dòng, gạch chéo môn không thi); "
        "Toán – Văn dùng SBD môn tự chọn, chia đều phòng; mức ưu tiên phòng; trộn lớp; sĩ số tối thiểu.",
    ]),
    ("1.7.0", "06/11/2026", [
        "Thi tốt nghiệp: tối ưu môn thi số 1 / số 2 (mỗi môn gọn 1 ca), ≤ 2 môn số 2 mỗi phòng, số môn mỗi ca.",
    ]),
    ("1.6.0", "05/11/2026", [
        "Tự động lưu lên SharePoint, tự tạo List / cột còn thiếu, nạp lại khi mở app.",
    ]),
]
