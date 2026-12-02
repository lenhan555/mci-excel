---
description: Chỉ rà khung hình một bản video đã dựng (frame-qa song song theo clip)
argument-hint: B<n> v<k>   ví dụ: B1 v9
---

Rà khung hình bản **$ARGUMENTS** (buổi, phiên bản). Thư mục: `1_Sessions/B<n>_…/Homework/Video_mau/`, video `Exports/B<n>_BTVN_HuongDan_v<k>.mp4`.

1. Chạy `python Script/lint_edit_map.py` trước; có lỗi thì báo, chưa cần rà ảnh.
2. Xác định mốc bắt đầu từng clip trong video (từ `Working/dung_v<k>.log` hoặc `Working/ghep/`).
3. Gọi subagent `frame-qa` cho từng clip n1…n8 **trong cùng một lượt (song song)**.
4. Gom thành một bảng: clip · thời điểm · loại lỗi · ảnh · sửa ở đâu. Chưa sửa gì trừ khi người dùng bảo; nếu họ muốn, sửa `edit_map.json`, lint lại, dựng bản `v<k+1>`.
