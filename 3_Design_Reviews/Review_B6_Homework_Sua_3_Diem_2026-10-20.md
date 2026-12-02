# Homework B6: kết quả sửa ba điểm

Ngày hoàn tất: 20/10/2026. Phạm vi: lời giải lộ trước, công thức Pct_Share lỗi và ngưỡng RAG trong nguồn dựng. Không phải kết luận rà toàn bộ Buổi 6.

## Đã sửa

| Điểm | Thay đổi | Kết quả kiểm |
|---|---|---|
| Lời giải lộ trước | De_bai!A15 chỉ yêu cầu đối chiếu và ghi chênh lệch; mục homework trong handout và lời giao bài ở notes slide 41 bỏ giải thích nguyên nhân, không kể sẵn năm loại lỗi. | Rà độc lập XLSX, DOCX, PDF và notes đã đạt. Lời giải vẫn có trong Nhat_ky_doi_soat!E5 của đáp án. Giữ các số tự kiểm 670 khách, target 700 và số theo phân khúc. |
| 6.187 ô #REF! | Sửa Sales!L2:L6188 ở cả đề và đáp án thành Revenue chia SUM(tblSales[Revenue]); đồng thời cập nhật giá trị đã tính lưu trong file. Macro dựng cũng có công thức sửa để lần dựng sau không tái phát. | Kiểm từng dòng, tổng tỷ trọng xấp xỉ 100%; không còn ô cached-error trong các worksheet của hai workbook. |
| RAG trong nguồn | Sửa b6hw_template.bas.txt, sinh lại vba/B6HW1.bas: ngưỡng cảnh báo 0.9 và chú thích 90%. | Khớp Cai_dat!C11 = 0.9 và chú thích dashboard trong đáp án hiện hành. Không thay ngưỡng ở workbook vì giá trị này vốn đã đúng. |

## Bảo toàn workbook

Hai workbook được cập nhật bằng `2_Dataset/_generator/repair_b6_homework.py`, không lưu lại toàn bộ file bằng openpyxl và không mở Data Model bằng Excel Mac.

Rà độc lập so với bản sao lưu xác nhận chỉ thay các ô Sales!L2:L6188 và De_bai!A15. Mọi ô, định dạng và cấu trúc khác trong hai worksheet giữ nguyên theo XML canonical; mọi thành phần ZIP khác giữ nguyên từng byte, gồm Data Model, Power Query, Pivot và Slicer. Bảng Kiem_tra của đáp án vẫn 10/10 ✔.

Lệnh kiểm chỉ đọc, có thể chạy lại:

```text
python 2_Dataset/_generator/repair_b6_homework.py --check
```

## Tài liệu liên quan

- Hai deck đã dựng lại: 41 slide, đủ ảnh. Bản học viên không notes, shape Answer/Dim hoặc [CHỤP]. Notes slide 41 đã khớp lời giao bài mới.
- Handout DOCX và PDF đã dựng lại: PDF 13 trang, đủ 7 ảnh, không [CHỤP]. Đã xem từng trang ở kích thước 1600 px, không thấy cắt hoặc chồng chữ/ảnh. PDF dùng LibreOffice dự phòng vì hệ điều hành chặn việc tạo thư mục xuất trong vùng dữ liệu của Word.
- Infographic dựng lại từ HTML nguồn, đã kiểm bố cục và ngưỡng RAG 90%; phần homework chỉ giao việc chung.
- Ba bản demo _HocVien vốn được chân slide tham chiếu nhưng thiếu trên đĩa đã phục hồi bằng build_b6_demos.py trong thư mục tạm, sau đó chỉ chép ba file _HocVien về Demo/. Ba demo giảng viên giữ nguyên hash. Bảy chân ảnh của deck học viên nay trỏ tới file và sheet có thật.
- Giữ nội dung hiển thị của deck giảng viên như bản sao lưu. Bản học viên slide 6 được đồng bộ hai bước với bản giảng viên; hoạt động đổi cặp vẫn nằm trong notes. Notes slide 9 đồng bộ với nguồn hiện hành, dùng “một ví dụ” thay “một con số”. Không sửa yêu cầu capstone B7 trong lượt này.

## Bản sao lưu

- Workbook: `1_Sessions/B6_Dashboard/Homework/_backup/repair_20261020_125223_494492/` (thư mục đã xóa).
- Deck, handout và infographic: `1_Sessions/B6_Dashboard/_capture/backup_sua_homework/20261020_125319/`.

Không dùng các thư mục sao lưu để phát cho học viên. File đề hiện hành là `1_Sessions/B6_Dashboard/Homework/B6_BTVN_MCI_Mart_Dashboard_Marketing.xlsx`; file _Answer chỉ dành cho giảng viên/trợ giảng.

## Giới hạn xác minh

Đã hoàn tất và kiểm độc lập ba điểm được yêu cầu. Chưa tính lại workbook hoặc thử thao tác Slicer trực tiếp trong Excel Windows; chưa rà lại toàn bộ nội dung và hành vi của Buổi 6.
