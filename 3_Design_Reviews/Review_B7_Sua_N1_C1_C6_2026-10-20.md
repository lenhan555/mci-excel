# B7: kết quả sửa N1 và C-1–C-6

Ngày hoàn tất: 20/10/2026. Phạm vi: các lỗi đã được xác nhận ở slide 17, Slicer, thuật ngữ KPI, logic trợ giúp, đối soát, tham chiếu file và trạng thái tài liệu. Không phải báo cáo kiểm toàn bộ chương trình.

## Kết quả

| Mục | Đã sửa | Bằng chứng kiểm tra |
|---|---|---|
| N1 | Slide 17 bỏ ảnh dashboard chứa lời giải, thay sơ đồ khái niệm KPI → Trend → Detail. Bản mẫu giảng viên giữ nguyên để chữa bài sau khi nộp. | Cả hai deck 31 slide; slide 17 không có picture. SHA256 của ảnh S17 cũ không trùng bất kỳ media nào trong hai deck. Nguồn dựng có assert chặn ảnh và cụm lời giải quay lại. Đã xem bản render slide 17. |
| C-1 | Rubric, brief, handout, infographic thống nhất visual cần lọc theo chiều đó; Pivot qua Report Connections, CUBEVALUE qua tên Slicer. | Đọc nguồn, chữ trong PPTX/DOCX/PDF và xem infographic mới. |
| C-2 | Brief bổ sung Net GM %, Revenue YoY %, Revenue LFL YoY %, công thức và quy tắc kỳ so sánh. | Có trong DOCX và PDF 6 trang. Định nghĩa LFL không gọi tên chi nhánh chứa câu chuyện ẩn. |
| C-3 | Nêu Revenue PY, Revenue LFL, Revenue LFL PY, Target Guard là logic trợ giúp; được tách measure hoặc viết trực tiếp. | Slide 16, notes và brief đã có hướng dẫn. Rubric C4 L4 vẫn yêu cầu xây measure theo tầng. |
| C-4 | Dùng số nguồn tháng 1 trong Kiem_tra_KhoiDau; tự tính AOV và GM %. Phép thử danh mục bằng Pivot chỉ kiểm logic tỷ lệ. | Không còn yêu cầu dùng SUMIFS trên worksheet Sales không tồn tại. AOV = Revenue ÷ Orders; GM % = (Revenue − COGS) ÷ Revenue. |
| C-5 | Bỏ tham chiếu file đáp án B5 không dùng ở slide 5 khỏi bảng file. | Đối chiếu bảng file với slide 5. |
| C-6 | Cập nhật Course Plan, hai README và kịch bản; phân biệt phần đã làm với việc còn chờ. | Handout PDF cuối 9 trang, đủ 4 ảnh. Phiếu lý lịch có 9 bước cộng hàng tiêu đề nên len(lyl) == 10 được giữ nguyên. |

## Sản phẩm đã dựng và kiểm

- `1_Sessions/B7_Capstone/Slide_B7.pptx` và `Slide_B7_HocVien.pptx`: 31 slide; đủ 8 ảnh đang dùng, không còn [CHỤP]. Bản học viên không notesSlide, shape Answer/Dim. Rà độc lập xác nhận notes của cả 31 slide giảng viên khớp lời giảng nguồn.
- `Brief/Capstone_Brief_HatViet.docx` và `.pdf`: đã dựng lại, PDF 6 trang.
- `Handout/B7_Handout.docx` và `.pdf`: đã dựng lại, PDF 9 trang, đủ 4 ảnh. Chỉnh độ rộng bảng trang 2 để CALCULATE và CUBEVALUE không bị ngắt giữa từ.
- `Handout/B7_Infographic_TomTat.png`: dựng lại từ HTML nguồn hiện hành; chỉ phát sau buổi.
- Đã xem render slide 16, 17, 24, montage deck; kiểm từng trang của hai PDF và infographic. Sau chỉnh độ rộng bảng, kiểm lại bản handout cuối.
- Hai PDF lượt này xuất bằng LibreOffice đi kèm môi trường, sau khi Word bị lỗi tham chiếu và hết thời gian chờ tại hộp Grant File Access. Không ghi nhận là đã xuất bằng Word. Bản tạm mở trong Word đã đóng, không lưu sửa vào DOCX nguồn.
- Ba workbook khởi đầu/hỗ trợ/bản mẫu không thay đổi, đã so SHA256 trước và sau. Không chạy lại generator Excel hoặc Refresh.

Bản sao 7 sản phẩm trước sửa nằm ở `1_Sessions/B7_Capstone/_capture/backup_truoc_khi_chen_anh/2026-10-20_0620/`. Không dùng thư mục sao lưu để phát tài liệu.

## Việc còn chờ ngoài phạm vi các lỗi đã sửa

- Xác minh và hoàn tất Mark as Date Table trên hai file giảng viên bằng Excel Windows; cờ trong mô hình nhị phân chưa kiểm được trong lượt này.
- Giảng viên chốt cách chấm C3 cho học viên dùng file hỗ trợ, ngày gửi nhận xét và hạn nộp lại.
- Đồng bộ phần giao bài cuối B6 với yêu cầu dựng mô hình ở nhà, tạo phiếu chấm và thử quy trình đọc/chấm Data Model trên bài thật.

Không còn lỗi chưa xử lý trong phạm vi N1 và C-1–C-6 sau các lượt kiểm trên. Chưa tuyên bố hoàn tất các việc chờ vận hành hoặc xác minh hành vi Excel.
