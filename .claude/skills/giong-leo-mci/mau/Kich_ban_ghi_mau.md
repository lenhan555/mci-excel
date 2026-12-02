# Kịch bản ghi 3 mẫu giọng Leo (mỗi mẫu 20–30 giây)

Cách ghi: cùng một micro, phòng yên tĩnh, cách miệng một gang tay, đọc bằng giọng giảng thật của bạn (không đọc kiểu tin tức). Đọc **đúng từng chữ** vì lời này là `ref_text`. Đọc liền một hơi, không dừng giữa chừng. Cuối mẫu đừng tắt máy ngay: giữ im lặng thêm khoảng 1 giây để không bị cụt âm cuối.
Lưu file: `Leo_am.wav`, `Leo_giang.wav`, `Leo_nhan.wav` vào thư mục `Audio_thu/Leo/`.

## 1. Leo_am — ấm áp, mời gọi (cho lời chào và lời kết)
Giọng cười nhẹ, tốc độ vừa, như đang chào người quen.

> Chào các bạn, mình là Leo. Hôm nay mình sẽ cùng các bạn làm bài tập về nhà buổi một, từng bước một, thật chậm rãi. Bạn cứ yên tâm, nếu lỡ lệch một chỗ nào thì mình sẽ chỉ cho bạn cách tìm ra ngay. Mình tin là sau video này, bạn sẽ thấy dữ liệu bẩn không còn đáng sợ nữa. Mình bắt đầu thôi nhé.

## 2. Leo_giang — giảng giải, chậm rãi, rõ từng bước (cho thao tác)
Chậm hơn bình thường, ngắt rõ sau mỗi thao tác, nhả chữ phím tắt rõ ràng.

> Bây giờ mình chọn cột Quantity, vào thẻ Data, chọn Text to Columns. Bấm Next hai lần, rồi chọn định dạng General và bấm Finish. Tiếp theo, mình mở sheet Sales, bấm Ctrl T để tạo Excel Table. Hộp thoại hiện ra, bạn nhớ tích vào My table has headers, rồi bấm OK. Cuối cùng, ở ô Table Name, mình gõ tblSales_T4.

## 3. Leo_nhan — nhấn mạnh, hào hứng (cho con số, phát hiện, kết quả khớp)
Lên giọng ở các con số, hơi nhanh và sáng hơn, như vừa tìm ra điều bất ngờ.

> Nhìn này! Số dòng dữ liệu là một nghìn chín trăm mười chín, đúng y như đề bài. Tổng Pct_Share ra đúng một trăm phần trăm. Còn tổng doanh thu, sau khi sửa bảy ô sai, là hai trăm chín mươi sáu triệu chín trăm sáu mươi lăm nghìn đồng. Khớp rồi! Mười ba dòng cộng lẫn trong Quantity chính là thủ phạm làm tổng lệch.

## Sau khi ghi xong
Báo mình, mình tạo 3 profile clone trong VoiceStudio tên `Leo_am`, `Leo_giang`, `Leo_nhan` (ref_text lấy đúng lời ở trên), rồi viết `Script/tao_giong_v6.py` và nghe thử vài đoạn trước khi tạo đủ 58 đoạn.
