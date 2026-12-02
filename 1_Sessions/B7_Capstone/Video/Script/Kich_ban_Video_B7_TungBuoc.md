# Kịch bản video B7 (demo Excel thật)

Sinh từ `video_b7_voice.py` và `demo_b7_rec.py`.


## v2_s01_mo_dau

- Slide mở chặng: s01_mo_dau

- Đoạn quay: None

> Chào các bạn. Video này làm từng bước bài capstone buổi bảy, từ file khởi đầu đã có mô hình đến bản mẫu hoàn chỉnh. Mình làm trên Excel thật, các bạn làm theo được từng thao tác. Khách hàng là Lan Phương, Giám đốc Vận hành của Hạt Việt Coffee, cần một dashboard cho Ban điều hành và mỗi tháng chỉ bấm Refresh All.


## v2_am_mot

- Slide mở chặng: None

- Đoạn quay: am_mot

> Bước một, dựng mô hình. Mở Power Pivot, vào Diagram View, rồi kéo từng cột khóa từ bảng nhiều sang bảng một: SKU sang tblProduct, Branch_Code sang tblBranch, Channel_Code sang tblChannel, Customer_ID sang tblCustomer, Order_Date sang Calendar. Rồi hai quan hệ của bảng Target. Đủ bảy quan hệ.


## v2_q1

- Slide mở chặng: None

- Đoạn quay: q1_measures

> Bây giờ viết các measure dẫn xuất. Trong Power Pivot, bật Calculation Area, bấm vào một ô trống, gõ tên measure, dấu hai chấm bằng, rồi công thức DAX. AOV là doanh thu chia số đơn. GM phần trăm là doanh thu trừ giá vốn, chia doanh thu. Net GM phần trăm trừ thêm hoa hồng. Revenue PY lấy cùng kỳ năm trước, từ đó có Revenue YoY. Revenue LFL loại chi nhánh mới, rồi LFL cùng kỳ năm trước và LFL YoY. Target Guard chặn target khi lọc theo chiều không có target. Cuối cùng là Revenue vs Target phần trăm.


## v2_q2

- Slide mở chặng: None

- Đoạn quay: q2_format

> Định dạng measure: chọn ô measure, dùng nhóm Formatting trên tab Home. Các tỷ lệ chọn phần trăm rồi giảm một chữ số thập phân. Các measure số chọn dấu phân cách hàng nghìn.


## v2_q2b

- Slide mở chặng: None

- Đoạn quay: q2b_datetable

> Cuối phần mô hình, đánh dấu Calendar là bảng ngày. Chọn bảng Calendar, một ô trong cột Date, vào Design, Mark as Date Table, chọn cột Date và bấm OK. Nhờ vậy các hàm thời gian như SAMEPERIODLASTYEAR chạy đúng.


## v2_q3

- Slide mở chặng: None

- Đoạn quay: q3_brief

> Bước hai, sheet Brief. Tạo sheet mới bằng Shift F11, đổi tên bằng Alt H O R. Dán người xem, tần suất refresh và quyết định mà dashboard hỗ trợ, rồi bốn câu hỏi, mỗi câu đủ chỉ số, chiều, thời gian và mốc so sánh, và mục dữ liệu chưa trả lời được.


## v2_q4

- Slide mở chặng: None

- Đoạn quay: q4_kpi

> Bước ba, sheet KPI_Cards. Gõ tên measure ở cột A. Công thức CUBEVALUE có sẵn ở sheet Kiem_tra_KhoiDau: copy ô C chín, dán vào sáu ô, rồi sửa tên measure trong từng công thức. Excel sẽ hỏi vài hộp cảnh báo bảo mật, chọn Enable và Paste everything. Định dạng ba thẻ tỷ lệ bằng Ctrl Shift 5. Số khóa tháng một: doanh thu hai trăm ba mươi sáu triệu bảy trăm năm mươi mốt nghìn tám trăm, hai nghìn bảy trăm bảy mươi hai đơn, AOV tám mươi lăm nghìn bốn trăm linh tám, GM sáu mươi sáu phẩy chín phần trăm, sau hoa hồng sáu mươi bốn phẩy không phần trăm, đạt target tám mươi sáu phẩy sáu phần trăm.


## v2_q5

- Slide mở chặng: None

- Đoạn quay: q5_pivot

> Bước bốn, PivotTable từ Data Model. Tạo sheet Pivot_Nguon, Insert, PivotTable, From Data Model. Trong danh sách field, gõ tên vào ô Search rồi tick: Thang, Total Revenue, Total Target. Thang đang nằm ở Columns, bấm mũi tên cạnh Thang và chọn Move to Row Labels.


## v2_q6

- Slide mở chặng: None

- Đoạn quay: q6_chart_slicer

> Bước năm, biểu đồ và Slicer. Chọn một ô trong PivotTable, Insert, PivotChart. Rồi PivotTable Analyze, Insert Slicer, tick Thang. Slicer thứ hai: sang tab All, mở bảng tblBranch, tick Branch_Name.


## v2_q7

- Slide mở chặng: None

- Đoạn quay: q7_layout

> Hai Slicer đang chồng lên biểu đồ. Bấm chọn Slicer, giữ phím mũi tên để dời ra. Bấm tháng ba: PivotTable và biểu đồ chỉ còn tháng ba.


## v2_q8

- Slide mở chặng: None

- Đoạn quay: q8_insight

> Bước sáu, sheet Insight. Mỗi câu chuyện đủ ba phần: Situation là con số có mốc so sánh, Complication là nguyên nhân đã kiểm chứng, Resolution là đề xuất gửi đúng người. Ví dụ: kênh giao hàng tăng nhanh, hoa hồng kéo biên xuống. Phép thử là câu: vậy thì sao?


## v2_q9

- Slide mở chặng: None

- Đoạn quay: q9_refresh

> Bước cuối, bài kiểm tra Refresh. Cột C của Doi_soat đọc thẳng Data Model nên sẽ đổi sau Refresh, vì vậy ghi ngay số trước vào cột D: một trăm mười nghìn không trăm hai mươi tám dòng và năm tỷ bảy trăm ba mươi ba triệu năm trăm linh tám nghìn đồng. Thả file Sales tháng mười hai vào thư mục Sales, mười hai file thành mười ba. Bấm Data, Refresh All, không sửa gì. Sau Refresh có một trăm mười sáu nghìn một trăm hai mươi bảy dòng và sáu tỷ không trăm bảy mươi mốt triệu năm trăm tám mươi chín nghìn năm trăm đồng. Ghi vào cột E.


## s10_tu_kiem

- Slide mở chặng: s10_tu_kiem

- Đoạn quay: None

> Trước khi nộp, tự hỏi ba câu. Thả thêm một file rồi bấm Refresh, pipeline có chạy sạch không? Nhìn dashboard năm giây, có thấy ngay điều cần quyết định không? Mỗi insight có trả lời được câu vậy thì sao không? Chặng nào chưa xong thì nộp phần đã có. Chúc các bạn làm bài tốt.
