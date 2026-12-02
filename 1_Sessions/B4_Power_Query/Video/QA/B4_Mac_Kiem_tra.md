# Kiểm tra Excel Mac cho video thử B4

Ngày: 15/10/2026.

## Đã xác nhận trên giao diện thật

- Đã tạo workbook trắng Book1 riêng, zoom 100%; chưa lưu workbook.
- Tab Data có Get Data (Power Query).
- Hộp Choose data source có Text/CSV, Excel workbook, XML, JSON, Blank table và Blank query.
- Đã tạo bản sao CSV tại `../Working/Sales_2025-01.csv`; không sửa file Practice gốc.

## Điểm bị chặn

Sau khi nhấn Text/CSV bằng tọa độ trên ảnh chụp thật, công cụ trả AXError.cannotComplete. Lần đọc ảnh tiếp theo và lần kết nối lại Excel đều trả timeoutReached. Chưa xác nhận file được nhập; không kết luận Excel đã treo hoặc Mac thiếu Using Locale.

## Chưa kiểm được

- Power Query Editor, Using Locale cho Order_Date và Unit_Price.
- Kết quả ngày, đơn giá và 2.726 dòng trong Excel.
- Quay thử 10 giây, độ nét và quyền ghi màn hình.

Cần người dùng kiểm tra hộp thoại Excel đang hiện và chọn bản sao CSV nếu hộp chọn file đã mở. Không force quit Excel hoặc thay đổi file gốc để vượt lỗi. Sau khi giao diện phản hồi, tiếp tục kiểm Using Locale rồi mới quay.

## Cập nhật sau khi kết nối lại

Đã điều khiển được Excel trở lại. Hộp hiện tại trước khi chọn lại là nguồn Excel workbook; đã Back và chọn đúng Text/CSV bằng phần tử giao diện. Đã chọn bản sao Working/Sales_2025-01.csv, Next và Transform data thành công. Power Query Editor đã mở với query Sales_2025-01 và các bước Source, Promoted headers, Changed column type. Bản preview CSV có 8 cột, UTF-8, dấu phẩy; Unit_Price dòng đầu bị tự đoán thành 19. Preview chỉ có 100 dòng, không phải tổng số dòng của file. Chưa kiểm Using Locale và chưa quay.

## Kết quả chạy và lưu workbook

Đã mở Using locale qua menu Data type trên cột Order_Date, chọn Date và Vietnamese (Vietnam). Sau khi hoàn tất, công thức trên giao diện chứa Order_Date kiểu date và các cột còn lại (bao gồm Unit_Price Int64.Type) với locale vi-VN. Chưa xác định nguyên nhân bước được bổ sung các cột còn lại; khi quay cần làm lại để kiểm chứng thao tác từng cột đúng kịch bản.

Đã đặt query Sales_T1, Close & load và lưu bằng Excel vào `../Working/B4_Video_Locale_Mac_Test.xlsx`. Sheet Sales_T1 có vùng A1:H2727. Đọc XML của file đã lưu, không ghi lại bằng thư viện: 2.726 dòng, không có ô lỗi; đối chiếu toàn bộ ngày và đơn giá theo thứ tự CSV khớp 2.726/2.726 dòng. Chi tiết máy đọc: B4_Mac_Ket_qua.json.

## Kiểm quay màn hình

- OBS không mở được: NSOSStatusErrorDomain -10669.
- QuickTime mở được nhưng File > New Screen Recording bị disabled.
- Phím tắt macOS Command+Shift+5 không xác nhận được thanh ghi hình; gọi ứng dụng com.apple.screencaptureui trả timeoutReached.
- Chưa có footage, chưa xuất MP4. Chưa đạt điều kiện quay thử 10 giây của kế hoạch. Không kết luận thiếu quyền Screen Recording vì chưa thấy hộp quyền hoặc trạng thái quyền. Cần người dùng kiểm tra khả năng mở công cụ quay màn hình trên máy; không force quit ứng dụng hoặc đổi quyền hệ thống.
