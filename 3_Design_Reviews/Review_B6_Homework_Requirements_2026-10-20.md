# Homework B6: requirements theo mẫu B5

Ngày kiểm: 20/10/2026. Phạm vi: bảng yêu cầu trong file đề và đáp án B6; đối chiếu trực tiếp với homework B5.

## Kết quả

`De_bai!A5:E9` có năm cột đúng mẫu B5: `#` · `Việc cần làm` · `Yêu cầu` · `Kết quả kỳ vọng` · `Tự kiểm tra nhanh`. Giữ bốn nhiệm vụ của B6: đối soát, viết brief, dựng dashboard một trang, viết insight. Mỗi nhiệm vụ đã có đầu ra và bước tự kiểm riêng.

Nguồn `b6hw_template.bas.txt`, bản VBA sinh ra và cả 25 ô của bảng trong hai workbook khớp nhau. Không đưa lại số 713 hoặc giải thích nguyên nhân lỗi cộng khách theo miền vào đề.

Agent consistency-checker đã rà độc lập, không phát hiện lỗi trong phần thay đổi. So với bản sao lưu lượt này, mỗi workbook chỉ đổi XML của sheet `De_bai`; mọi thành phần khác giữ nguyên từng byte, gồm Data Model, Power Query, Pivot và Slicer. Mỗi file giữ 6.187 công thức tỷ trọng đúng, giá trị lưu khớp phép tính và tổng xấp xỉ 100%. Đáp án giữ `Kiem_tra` 10/10 ✔.

Đã xem bản PDF kiểm bố cục, dựng từ bản tạm chỉ chứa sheet `De_bai`: đủ năm cột, không thấy cắt hoặc chồng chữ. Bản tạm phục vụ kiểm tra, không dùng làm file phát học viên và không ghi lại workbook gốc bằng LibreOffice/openpyxl.

## Giới hạn

Chưa mở bảng trực tiếp trong Excel Windows, chưa thử Slicer hoặc tính lại workbook trên Windows. Kết quả này xác nhận phần requirements vừa sửa; không thay cho rà toàn bộ Buổi 6.

## Bản sao lưu và kiểm lại

Bản sao trước sửa: `1_Sessions/B6_Dashboard/Homework/_backup/repair_20261020_131805_346285/` (thư mục đã xóa).

Lệnh chỉ kiểm, không ghi file: `python 2_Dataset/_generator/repair_b6_homework.py --check`.
