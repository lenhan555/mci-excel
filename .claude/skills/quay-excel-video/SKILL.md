---
name: quay-excel-video
description: Quay clip thao tác Excel thật cho video hướng dẫn bài tập về nhà MCI Excel (PowerShell điều khiển Excel, ffmpeg quay màn hình 3840x2088, đồng bộ với giọng đọc). Dùng khi người dùng nói "quay clip", "quay lại video", "re-record", hoặc sau khi tạo giọng xong và cần quay lại các clip n1…n8 của video BTVN một buổi. Không dùng để dựng (xem dung-video-edit-map) hay tạo giọng (xem giong-leo-mci).
---

# Quay clip Excel cho video BTVN

Thư mục làm việc: `1_Sessions/B<n>_…/Homework/Video_mau/` (mẫu: B1). Script nằm trong `Script/`. Quay chạy trên **máy Windows thật, điều khiển Excel thật**; không song song được, mỗi lần khoảng 13–15 phút cho 8 clip.

## Cấu trúc
- `Script/nhap_lib.ps1`: hàm dùng chung. `Start-Rec "<tên clip>"` bắt đầu ffmpeg gdigrab; `Say <id>` ghi mốc vào `Raw/<clip>.marks.csv` và **không chờ** (thao tác chạy song song với giọng); `Hold` chờ giọng đọc xong cộng 0,6 giây; `Key`, `Typ` gõ phím.
- `Script/nhap_s<k>.ps1`: kịch bản quay từng việc (một file một clip). `nhap_tat_ca.ps1` chạy khôi phục file rồi n1…n8.
- `Script/chay_quay.ps1`: tắt UniKey, thu nhỏ mọi cửa sổ, chạy `nhap_tat_ca.ps1`, bật lại UniKey.
- Kết quả: `Raw/n<k>_<tên>.mp4` và `.marks.csv`. Lời đọc và id `Say` lấy từ `Script/loi_doc.txt` (cột 1).

## Trước khi quay (kiểm đủ, thiếu thì dừng)
1. Giọng đã tạo xong: đủ file `Audio/*.wav` theo số id trong `loi_doc.txt`. Độ dài mỗi đoạn quyết định `Hold`.
2. **Excel đã đóng hẳn** (`Get-Process excel` không có). Nếu PowerPoint đang mở file khác thì không sao.
3. Chuyển clip cũ vào lưu: `mkdir Raw_cu/v<k>` rồi di chuyển `Raw/n*_*`. Không xóa.
4. **Tắt thông báo hệ thống** (Focus assist / Do Not Disturb). Đã có lần thông báo của Claude hiện vào clip n1.
5. Báo người dùng để yên máy khoảng 15 phút, không chạm chuột và bàn phím.

## Chạy
Chạy nền, ghi log (đường dẫn có dấu cách nên phải bọc nháy kép, nếu không PowerShell báo "does not have a .ps1 extension"):
```powershell
$d='L:\OneDrive\MCI Excel\1_Sessions\B1_Nen_tang_Excel_Du_lieu\Homework\Video_mau\Script'
Start-Process powershell -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File',('"'+$d+'\chay_quay.ps1"') -RedirectStandardOutput "$d\nhap_tat_ca.log" -RedirectStandardError "$d\nhap_tat_ca.err" -WindowStyle Minimized
```
Sau 30 giây log phải có dòng `== n1 …` và có tiến trình `EXCEL`, `ffmpeg`. Không thấy thì lần chạy hỏng: đọc `nhap_tat_ca.err`, không chờ.

## Kiểm sau khi quay (đọc `Script/nhap_tat_ca.log`)
- Cuối log có `HOAN TAT`.
- n2: `text con lai=0 ngoai thang 4=0`; n5: bốn ô `Kiem_tra`; n7: `Kiem_tra: 296965000 | 1919 | 3448 | 1` (số của B1; buổi khác lấy từ file `_Answer`).
- Đủ 8 file `.mp4` và 8 `.marks.csv` trong `Raw/`.
- Sau khi quay xong: chạy `python Script/ghi_dialog.py` để dò lại khoảng thời gian hộp thoại (nó ghi vào `edit_map.json`).

## Lỗi hay gặp
- **Go To (F5)** để ô đích nằm **sát đáy** cửa sổ → zoom phải neo theo đáy cửa sổ.
- **Bật/tắt Filter** làm bảng cuộn một dòng → ô khoanh có thể lệch một dòng.
- Hộp thoại Go To, Data Validation, AutoFilter mở ở khoảng x 0,40–0,58 giữa màn hình; zoom trùng lúc đó phải nới khung (`dialog_rect`).
- `SendKeys` coi `~` là Enter; muốn gõ dấu `~` viết `{~}`.
- File `loi_doc.txt` giữ dòng kết thúc LF; script PowerShell lưu UTF-8 có BOM.
- UniKey phải tắt khi quay (gõ tiếng Việt chen vào lệnh); `chay_quay.ps1` đã lo, nhưng quay tay thì phải tự tắt.
