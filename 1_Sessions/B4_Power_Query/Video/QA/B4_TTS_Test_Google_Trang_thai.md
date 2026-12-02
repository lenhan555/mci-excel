# Thử giọng Google cho video B4

Ngày: 15/10/2026. Trạng thái: đã tạo và tải mẫu âm thanh; chờ nghe đánh giá phát âm và nhịp đọc.

## Kết quả thực tế

- Trang: https://aistudio.google.com/generate-speech
- Tài khoản hiển thị Pro; model hiển thị `gemini-3.8-flash-tts`, giọng Fola, Clear and friendly, Medium pitch.
- Nguồn lời đọc: `../Script/B4_TTS_Test_Google.txt`.
- Âm thanh: `../Audio/B4_TTS_Google_Fola_Test.wav`.
- Kiểm file bằng Python wave: 25,16 giây; PCM 16-bit, mono, 24.000 Hz; 1.207.724 byte.
- Nhấn Run khi giao diện hiển thị No API key selected đã tạo âm thanh thành công. Không liên kết API key trả phí, bật billing hoặc mua credit. Không suy ra mọi lần tạo sau đều miễn phí hoặc quyền này chỉ có nhờ Pro.
- Hộp chọn API key có dòng Link a paid API key, nhưng không bắt buộc liên kết để chạy mẫu này. Đã đóng hộp và chạy trực tiếp.

## Kiểm chất lượng còn lại

- [ ] Nghe toàn bộ file để đánh giá độ rõ và tốc độ; việc giao diện phát âm thanh không chứng minh agent đã nghe và kiểm nội dung.
- [ ] Kiểm phát âm Power Query, Order_Date, Using Locale, Unit_Price, Whole Number.
- [ ] Kiểm ngày hai tháng một và mười chín nghìn đồng; không bị mất từ hoặc ngắt sai.
- [ ] Người dùng duyệt giọng trước khi tạo lời đọc cho toàn video.

## Phạm vi video

Đây là mẫu thử giọng, chưa phải video hướng dẫn hoàn chỉnh. Chưa quay Excel Mac hoặc xuất MP4. Tiếp tục kiểm Power Query trên Mac, quay thử và dựng theo `../Ke_hoach_Video_Thu_B4.md` sau khi đánh giá mẫu.

## Mẫu người dùng chọn

Người dùng đánh giá bản `../Audio/Generated Audio October 15, 2026 - 9_49PM.wav` tốt hơn mẫu Fola đầu tiên. Chọn bản này làm mẫu tham chiếu giọng đọc cho video B4; giữ nguyên cả hai file để đối chiếu.

Thời lượng file được chọn: 24.48 giây. Chưa xác định tên giọng, model và chỉ dẫn tạo bản này; không gán cấu hình Fola của mẫu trước cho bản được chọn. Lựa chọn này xác nhận sở thích giọng của người dùng, chưa thay thế kiểm tra đầy đủ thuật ngữ và nội dung khi ghép video.

## Cấu hình trên AI Studio được xác nhận sau khi người dùng gửi link

Quan sát trực tiếp Brave ngày 15/10/2026: Run settings đang chọn **Gemini 2.5 Pro Preview TTS** (`gemini-2.5-pro-preview-tts`); khối lời đọc hiển thị **Speaker 1 - Kira**. Scene và Sample Context trống. Tài khoản hiển thị PRO; No API key selected. Player có âm thanh khoảng 24 giây. Không đổi model vì Pro đã được chọn.

Đây là cấu hình hiện tại dùng làm tham chiếu cho các đoạn tiếp theo; thời lượng và lời đọc phù hợp mẫu người dùng chọn, nhưng chưa có metadata trong WAV chứng minh cấu hình lúc tạo file.
