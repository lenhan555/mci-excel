# Kịch bản video B7 (demo Excel thật)

Sinh từ `video_b7_voice.py` và `demo_b7_rec.py`.


## s01_mo_dau

- Slide mở chặng: s01_mo_dau

- Đoạn quay: None

> Chào các bạn. Video này đi qua bài capstone buổi bảy, từ lúc mở file đến lúc nộp bài. Khách hàng là Lan Phương, Giám đốc Vận hành của Hạt Việt Coffee. Việc cần làm là một dashboard cho Ban điều hành, và mỗi tháng chỉ cần bấm Refresh All. Bài có sáu chặng, mỗi chặng kết thúc ở một số khóa. Ra đúng số thì đi tiếp, ra khác thì tìm nguyên nhân, đừng sửa số cho khớp.


## am_mot

- Slide mở chặng: s02_am_mot

- Đoạn quay: am_mot

> Chặng âm một, làm ở nhà. Mở Power Pivot, vào Diagram View, rồi kéo từng cột khóa từ bảng nhiều sang bảng một. Sales SKU sang tblProduct. Branch_Code sang tblBranch. Channel_Code sang tblChannel. Customer_ID sang tblCustomer. Order_Date sang cột Date của Calendar. Rồi hai quan hệ của bảng Target. Đủ bảy quan hệ. Nhớ đánh dấu Calendar là Date Table và viết sáu measure cơ sở.


## chang0

- Slide mở chặng: s03_chang0

- Đoạn quay: chang0

> Chặng không, kiểm nhanh mô hình. Mở sheet Kiem_tra_KhoiDau, cột Khớp phải là dấu tích ở cả mười lăm dòng. Số dòng Sales là một trăm mười nghìn không trăm hai mươi tám, tổng doanh thu năm tỷ bảy trăm ba mươi ba triệu năm trăm linh tám nghìn đồng. Dòng nào còn dấu x là chỉ thẳng vào quan hệ còn thiếu.


## chang1

- Slide mở chặng: s04_chang1

- Đoạn quay: chang1

> Chặng một, viết brief. Sheet Brief gồm người xem, tần suất refresh và quyết định mà dashboard hỗ trợ. Rồi bốn câu hỏi, mỗi câu đủ chỉ số, chiều, thời gian và mốc so sánh. Cuối cùng là mục dữ liệu chưa trả lời được, ví dụ gần hai phần ba dòng bán không có mã khách.


## chang2

- Slide mở chặng: s05_chang2

- Đoạn quay: chang2

> Chặng hai, measure dẫn xuất. Từ năm measure cơ sở, viết sáu measure: AOV, GM phần trăm, Net GM phần trăm, Revenue vs Target, Revenue YoY và Revenue LFL YoY. Công thức nằm ở sheet Ghi_chu_DAX, tỷ lệ luôn là tổng chia tổng. Sheet KPI_Cards đối chiếu tháng một: doanh thu hai trăm ba mươi sáu triệu bảy trăm năm mươi mốt nghìn tám trăm, hai nghìn bảy trăm bảy mươi hai đơn, AOV tám mươi lăm nghìn bốn trăm linh tám, GM sáu mươi sáu phẩy chín phần trăm. Lệch ở đâu thì khoanh ở đó, đừng sửa số cho khớp.


## chang3

- Slide mở chặng: s06_chang3

- Đoạn quay: chang3

> Chặng ba, dashboard. Bố cục đi từ thẻ KPI, xu hướng đến chi tiết. Bấm xóa bộ lọc ở Slicer Chi nhánh để xem toàn chuỗi. Tháng một: doanh thu hai trăm ba mươi sáu triệu bảy trăm năm mươi mốt nghìn tám trăm, đạt tám mươi sáu phẩy sáu phần trăm target, dấu x. Chọn tháng hai: một trăm linh năm phẩy bốn phần trăm, dấu tích. Tháng ba: chín mươi bảy phẩy chín phần trăm, tam giác. Mọi biểu đồ đổi theo Slicer, vì Slicer được nối với mọi visual cần lọc.


## chang4

- Slide mở chặng: s07_chang4

- Đoạn quay: chang4

> Chặng bốn, insight theo khung S, C, R. Mỗi câu chuyện có con số kèm mốc so sánh, nguyên nhân đã kiểm chứng bằng cách lọc trên dashboard, và đề xuất gửi đúng người. Phép thử là câu: vậy thì sao?


## chang5

- Slide mở chặng: s08_chang5a

- Đoạn quay: chang5

> Chặng năm, kiểm tra Refresh. Cột C của sheet Doi_soat đọc thẳng từ Data Model nên sẽ đổi sau Refresh, vì vậy ghi ngay số trước vào cột D: một trăm mười nghìn không trăm hai mươi tám dòng và năm tỷ bảy trăm ba mươi ba triệu năm trăm linh tám nghìn đồng. Giảng viên đưa file Sales tháng mười hai. Thả vào thư mục Sales, mười hai file thành mười ba. Bấm Data, Refresh All, không mở Power Query, không sửa bước nào. Sau Refresh, Sales có một trăm mười sáu nghìn một trăm hai mươi bảy dòng, doanh thu sáu tỷ không trăm bảy mươi mốt triệu năm trăm tám mươi chín nghìn năm trăm đồng. Ghi vào cột E. Sheet Kiem_tra_KhoiDau lúc này có các dòng tổng chuyển sang dấu x. Đúng như vậy, vì đáp án ở đó là số trước tháng mười hai.


## s10_tu_kiem

- Slide mở chặng: s10_tu_kiem

- Đoạn quay: None

> Trước khi nộp, tự hỏi ba câu. Thả thêm một file rồi bấm Refresh, pipeline có chạy sạch không? Nhìn dashboard năm giây, có thấy ngay điều cần quyết định không? Mỗi insight có trả lời được câu vậy thì sao không? Chặng nào chưa xong thì nộp phần đã có. Chúc các bạn làm bài tốt.
