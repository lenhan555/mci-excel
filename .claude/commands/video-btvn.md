---
description: Làm video hướng dẫn bài tập về nhà một buổi (lời đọc → giọng → quay → dựng → rà khung hình)
argument-hint: B<n> [v<k>]   ví dụ: B1 v9
---

Làm video hướng dẫn BTVN cho **$ARGUMENTS** (buổi, rồi số phiên bản; không có phiên bản thì dùng số kế tiếp trong `Exports/`). Thư mục làm việc: `1_Sessions/B<n>_…/Homework/Video_mau/`. Đọc trước: `Ke_hoach_Video_*_BTVN.md` trong thư mục đó và ghi chú trí nhớ về video BTVN.

Làm lần lượt, mỗi bước xong mới sang bước sau:

1. **Lời đọc.** Viết hoặc sửa `Script/loi_doc.txt` (dòng `id|lời đọc|chữ phụ đề`, LF) theo `giong-leo-mci` và `viet-van-phong-mci`. Gọi subagent `script-reviewer` (nêu thư mục video, file đáp án `_Answer`); sửa theo báo cáo, tối đa 2 vòng.
2. **DỪNG: nhờ người dùng duyệt lời đọc.** Chưa tạo giọng khi chưa có "duyệt".
3. **Tạo giọng** bằng skill `giong-leo-mci` (chạy nền). Khi xong chạy `python .claude/hooks/kiem_audio.py <Video_mau>`: phải đủ file wav.
4. **Quay** bằng skill `quay-excel-video`: làm đủ phần "Trước khi quay", nhắc người dùng để yên máy khoảng 15 phút, chạy, kiểm log và số `Kiem_tra`, rồi chạy `Script/ghi_dialog.py`.
5. **Dựng** bằng skill `dung-video-edit-map`: lint `edit_map.json`, soi lại các spot sau khi quay, dựng ra `Exports/<tên>_v<k>.mp4`. Xác nhận file thật sự có trong `Exports/`.
6. **Rà khung hình.** Gọi subagent `frame-qa` cho **từng clip n1…n8 trong cùng một lượt (song song)**, mỗi lần nêu tên clip, video vừa dựng, mốc bắt đầu clip. Gom bảng lỗi, sửa `edit_map.json`, dựng lại; tối đa 2 vòng.
7. **Báo người dùng:** đường dẫn video, `.srt`, chapters; số lỗi QA đã sửa; những gì **chưa kiểm** (chủ yếu nghe thử phát âm tiếng Anh, "tiền tố tbl", "dd/mm/yyyy"). Cập nhật ghi chú trí nhớ.

Quy tắc cứng: không ghi đè phiên bản đã xuất (luôn `v<k+1>`); không xóa clip cũ (chuyển vào `Raw_cu/`); nếu Excel đang mở thì dừng và nhờ người dùng đóng; `script-reviewer` và `frame-qa` chỉ đọc, mọi sửa do phiên chính làm.
