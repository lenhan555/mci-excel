# Ảnh minh họa Buổi 7 (deck + handout)

**Tình trạng 26/10/2026:** đủ cả 8 ảnh deck (S14a, S14b, S16, S19a, S19b, S22, S23, S24) và 4 ảnh handout (H01–H04) trong thư mục này; không còn khung [CHỤP]. `S17_dashboard.png` có nhưng không dùng (xem dưới).

Chụp trên Excel 365 **Windows**, zoom 100%, trên đúng file, sheet và cửa sổ ghi dưới đây (đường dẫn tính từ `1_Sessions/B7_Capstone/`). Lưu thành **PNG** vào thư mục này, **đúng tên file**. Ảnh được script tự chèn vào khung [CHỤP]; không chèn tay vào `.pptx` / `.docx` (bị ghi đè khi dựng lại).

Ảnh S14a, S19b chụp trên **bản sao** của file khởi đầu `B7_KhoiDau_HatViet.xlsx` (dựng lại 18/10: chỉ có Power Query và Calendar); S14b (Diagram View đủ 7 quan hệ) chụp trên `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx`; S19b cần thả `GiangVien/New_Month/Sales_2025-12.csv` vào thư mục `Sales` của bản sao rồi Refresh All, chụp xong **gỡ file tháng 12 ra** để thư mục `Du_lieu_Capstone/Sales/` phát cho học viên vẫn là 12 file. Ảnh S16, S22, S23, S24 chụp trên bản mẫu giảng viên `GiangVien/B7_Mau_GiangVien.xlsx` (đã dựng; sheet và vùng chụp ghi trong bảng dưới; Dashboard không đặt mật khẩu). Chụp xong đóng file **không lưu**.

Máy chụp: Excel 365 Windows, region English (US), nên số trên ảnh có dạng 236,751,800 · 86.6% · 116,127 (kịch bản viết 236.751.800 · 86,6% · 116.127).

Sau khi thêm ảnh, chạy trong `2_Dataset/`:

```bash
python3 _generator/build_slides_b7.py           # in ra các khung còn thiếu ảnh
```

## Deck `Slide_B7.pptx` (S = số slide)

Bảng này trùng với bảng "Danh sách ảnh cần chụp" trong `Slide_Script_B7.md`.

| Tên file | Nội dung cần chụp | File · sheet · vùng | Slide |
|---|---|---|---|
| S14a_applied_steps_sales.png | Applied Steps query `Sales` đủ các bước, có bước thêm `Order_Date` (bước thêm Order_Date đã đặt tên rõ) | Bản sao `B7_KhoiDau_HatViet.xlsx` · Power Query Editor · query Sales | 14 |
| S14b_star_schema.png | Diagram View đủ 7 quan hệ, hai fact dùng chung `tblBranch` và `Calendar` | `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` · Power Pivot · Diagram View | 14 |
| S16_kpi_card.png | Tên measure và cột đối soát (measure · tính tay · chênh · khớp) của 11 thẻ, tỉ lệ khoảng 4:3 | Bản sao `GiangVien/B7_Mau_GiangVien.xlsx` · KPI_Cards · A4:K15 khi đã ẩn tạm cột B:G, thu hẹp cột (A vừa tên measure, H:I rộng 13, J:K rộng 7), dòng tiêu đề 4 xuống dòng cao 30, dòng 5:15 cao 20,25, canh giữa theo chiều dọc; chụp không kèm tiêu đề cột/số dòng, đóng không lưu | 16 |
| S19a_folder_sales.png | Thư mục `Du_lieu_Capstone\Sales\` có 13 file, `Sales_2025-12.csv` tô viền | Windows Explorer · bản sao thư mục `Du_lieu_Capstone\Sales\` | 19 |
| S19b_refresh_116127.png | Queries & Connections sau Refresh: `Sales` **116.127 rows loaded** | Bản sao file khởi đầu sau Refresh · Queries & Connections | 19 |
| S22_target_lap.png | Pivot `Product_Name` × `Total Target`: mọi dòng 3.167.400.000 | `GiangVien/B7_Mau_GiangVien.xlsx` · Pivot_Target · A5:C20 | 22 |
| S23_measure.png | Hộp thoại Measure của `Net GM %`: Table name Sales, công thức DAX, Formatting Options Number · Percentage · 1 chữ số thập phân; tỉ lệ khoảng 4:3 | Bản sao `GiangVien/B7_Mau_GiangVien.xlsx` · Excel: Power Pivot → Measures → Manage Measures → chọn `Net GM %` → Edit; chụp nguyên hộp Measure, Cancel, Close, đóng không lưu. (Excel 365: chuột phải measure trong Calculation Area của cửa sổ Power Pivot chỉ có Format…/Description…, không còn Edit Measure) | 23 |
| S24_protect_sheet.png | Hộp Protect Sheet, tick Use PivotTable & PivotChart | `GiangVien/B7_Mau_GiangVien.xlsx` · Dashboard · Review → Unprotect Sheet (không mật khẩu) → Protect Sheet, chụp hộp, Cancel, đóng không lưu | 24 |

"File khởi đầu" = `B7_KhoiDau_HatViet.xlsx`; "Bản mẫu" = `GiangVien/B7_Mau_GiangVien.xlsx`.

Ảnh `S17_dashboard.png` giữ làm tư liệu giảng viên sau khi nộp bài, **không dùng trong deck** và không cần chụp lại. Slide 17 dùng sơ đồ khái niệm KPI → Trend → Detail, không có số hoặc kết luận.

## Handout `B7_Handout.docx` (H = số thứ tự mục)

Ảnh handout chụp trên file học viên nhận (`B7_KhoiDau_HatViet.xlsx`); **H02 (Diagram View đủ 7 quan hệ) chụp trên `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx`** vì file học viên nhận chưa có quan hệ; H04 chụp trên bản mẫu giảng viên vì file học viên chưa có Dashboard.

| Tên file | Nội dung cần chụp | File · sheet · vùng | Mục |
|---|---|---|---|
| H01_applied_steps_sales.png | Applied Steps của query `Sales` | File khởi đầu · Power Query | Phiếu lý lịch query `Sales` |
| H02_star_schema.png | Diagram View của Data Model, đủ 7 quan hệ | `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` · Power Pivot · Diagram View | Phiếu lý lịch query `Sales` |
| H03_refresh_116127.png | Queries & Connections sau Refresh: `Sales` 116.127 rows loaded | File khởi đầu sau Refresh | Bài kiểm tra Refresh |
| H04_protect_sheet.png | Hộp Protect Sheet, tick Use PivotTable & PivotChart | Bản mẫu · Review | Phát hành dashboard |
