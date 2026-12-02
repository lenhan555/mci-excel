---
name: dung-video-edit-map
description: Chỉnh edit_map.json và dựng video hướng dẫn BTVN MCI Excel (dung_video.py, ffmpeg zoompan, lớp phủ Playwright, nhạc, phụ đề). Dùng khi người dùng nói "dựng video", "build video", "sửa zoom", "khoanh sai chỗ", "chỉnh edit_map", hoặc sau khi quay xong và cần dựng bản mới. Gồm cách đọc cấu trúc edit_map, lint trước khi dựng, và cách soi khung bằng ảnh thật.
---

# Dựng video và chỉnh edit_map

Thư mục: `1_Sessions/B<n>_…/Homework/Video_mau/`. Mỗi lần dựng khoảng 5 phút. Xuất ra `Exports/<tên>.mp4`, `.srt`, `_chapters.txt`, `_mo_ta.txt`.

## Cấu trúc `Script/edit_map.json`
- `clips.<n1…n8>.zooms[]`: `{from, to, view:[x,y,w], spot:[x0,y0,x1,y1]}`.
  - Mọi toạ độ **chuẩn hóa 0..1 theo khung gốc 3840×2088**. Chiều cao view `h = w·9/16·3840/2088 ≈ w·1,034`.
  - `from`/`to` là mốc: id `Say` của clip (`s3d`), cộng trừ giây (`s3d+0.8`), `clip.start`, `clip.end-0.4`, hoặc `s3c.end+1.5`.
  - `spot` là khung xanh (mint) khoanh thứ đang nói tới; chỉ hiện khi zoom kéo dài từ 1,3 giây và không đang nới khung cho hộp thoại.
- `clips.<c>.dialogs`: các khoảng giờ gốc (giây) hộp thoại đang mở, do `Script/ghi_dialog.py` dò. `dialog_rect` (toàn cục): vùng chứa mọi hộp thoại. Zoom trùng lúc hộp mở thì khung tự nới phủ `dialog_rect`.
- `graphics[]`: thẻ lớp phủ (chapter, công thức, phương trình). Các khóa khác xem `dung_video.py`.

## Quy trình
1. Sửa `edit_map.json` (sao lưu trước: `cp edit_map.json edit_map_truoc_<lý do>.json`).
2. **Lint:** `python Script/lint_edit_map.py` phải ra "sạch" (view không vượt mép, spot nằm trong view). Lỗi dải đen đều là view vượt mép. Bước dựng cũng tự kẹp view trong khung, nhưng vẫn sửa trong file cho khớp ý định.
3. Dựng: `PYTHONIOENCODING=utf-8 python Script/dung_video.py --ten B1_BTVN_HuongDan_v<k> > Working/dung_v<k>.log 2>&1`. Chạy nền nếu cần, kiểm `Exports/` có đủ file mới là xong (đừng tin log một mình; lần dựng bị ngắt giữa chừng không ra file).
4. **Soi khung bằng ảnh thật:** `python Script/soi_zoom.py n3,n4 <thư_mục_ảnh>` vẽ view (vàng) và spot (mint) lên khung giữa mỗi zoom. Ảnh này vẽ view/spot thô trên khung gốc; muốn thấy cảnh sau khi nới khung cho hộp thoại thì trích khung từ video đã dựng.
5. Đo âm lượng: `ffmpeg -nostats -i Exports/<tên>.mp4 -af ebur128 -f null -` → Integrated khoảng −16,4 đến −16,6 LUFS.

## Bài học
- Toạ độ spot đo trên clip cũ; **quay lại thì phải soi lại spot**, nhất là sau khi đổi kịch bản quay (đổi ô Go To, đổi thứ tự thao tác).
- Tab sheet đổi bề rộng khi đổi tên sheet; thanh trạng thái ở đáy (y ≈ 0,97–1,0) cần view sát đáy, nhớ `y ≤ 1 − h`.
- Giữ nguyên phiên bản đã xuất; dựng bản mới đặt tên `v<k+1>`, đừng ghi đè bản người dùng đang xem.
