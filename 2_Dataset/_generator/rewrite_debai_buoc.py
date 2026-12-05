"""Chia nhỏ bảng yêu cầu trong sheet De_bai của đề bài tập về nhà B4, B5, B6: mỗi việc thành các bước 1.1, 1.2…,
mỗi bước một dòng (Bước · Yêu cầu · Kết quả kỳ vọng · Tự kiểm tra nhanh), cùng bố cục với đề B2 (build_b2.py).
Đề B3 đã viết theo Câu / Bước ở b3_debai.py nên không nằm trong script này.

CHỈ WINDOWS (cần Excel và pywin32). Script sửa file đề đã dựng bằng chính Excel, vì file B5, B6 có Data Model
(openpyxl ghi lại sẽ làm hỏng). Chỉ đụng tới bảng yêu cầu của De_bai; các dòng phía dưới (Tự kiểm tra trước khi nộp,
Gợi ý) được đẩy xuống nguyên trạng.

Chạy SAU khi dựng lại đề (build_b4_homework.py, build_b5_homework.py, repair_b6_homework.py), đóng file trong Excel trước:
    python 2_Dataset\\_generator\\rewrite_debai_buoc.py B4 B5 B6
    python 2_Dataset\\_generator\\rewrite_debai_buoc.py B5 --dry      # chỉ kiểm nội dung, không ghi

Hai chốt an toàn:
- Tên từng việc phải trùng tên việc đang có trong file (đề đổi cấu trúc thì script dừng).
- Mọi con số trong các bước phải có sẵn trong De_bai hiện tại (số do script dựng tính ra), không gõ số mới.
"""
import os, re, shutil, sys, time

ROOT = os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
FILES = {
    "B4": "1_Sessions/B4_Power_Query/Homework/B4_BTVN_MCI_Mart_T4_2025.xlsx",
    "B5": "1_Sessions/B5_Data_Model_DAX/Homework/B5_BTVN_MCI_Mart_KPI_T1_T4_2025.xlsx",
    "B6": "1_Sessions/B6_Dashboard/Homework/B6_BTVN_MCI_Mart_Dashboard_Marketing.xlsx",
}

# (tên việc như trong file, [(bước, yêu cầu, kết quả kỳ vọng, tự kiểm tra nhanh), …])
CONTENT = {
"B4": [
    ("Kết nối cả thư mục", [
        ("Lấy dữ liệu từ thư mục", "Data → Get Data → From File → From Folder → chọn thư mục B4_BTVN_Du_lieu\\Cua_hang. Chưa đụng tới thư mục Bo_sung.",
         "Hộp thoại liệt kê các file CSV của thư mục Cua_hang.", "Danh sách có đúng 12 file."),
        ("Gộp các file", "Bấm Combine & Transform Data (file mẫu: file đầu tiên).",
         "Query gộp 12 file của thư mục Cua_hang: cột Source.Name cùng 7 cột dữ liệu từ Order_ID đến Unit_Price. Chưa làm sạch gì, chưa có Store_Code.",
         "Transform → Count Rows ra 1.873 dòng. Source.Name có 12 giá trị khác nhau."),
        ("Đặt tên query", "Đổi tên query thành Sales_T4.", "Query gộp mang tên Sales_T4.", "Khung Queries bên trái hiện tên Sales_T4."),
    ]),
    ("Store_Code lấy từ tên file", [
        ("Tách mã từ tên file", "Các file không có cột Store_Code: mã cửa hàng nằm trong tên file (ST01_2025-04.csv). Giữ cột Source.Name → Transform → Extract → Text Before Delimiter, dấu \"_\".",
         "Cột chỉ còn mã cửa hàng: đúng 12 giá trị, từ ST01 đến ST12, mỗi giá trị khớp tên một file.",
         "Column distribution: 12 distinct, mỗi giá trị 4 ký tự."),
        ("Đổi tên cột", "Đổi tên cột thành Store_Code.", "Có cột Store_Code. Không còn cột Source.Name.", "Tiêu đề cột ghi Store_Code."),
    ]),
    ("Làm sạch", [
        ("Xóa Changed Type", "Xóa bước Changed Type tự động.", "Kiểu dữ liệu từng cột do bạn tự đặt ở các bước sau.", "Applied Steps không còn dòng Changed Type."),
        ("Kiểu ngày", "Order_Date → Using Locale: Date, Vietnamese (Vietnam).", "Order_Date trải trong tháng 4/2025. Không ô nào báo Error.",
         "Column profile: Order_Date nhỏ nhất 01/04/2025, lớn nhất 30/04/2025."),
        ("Kiểu số", "Unit_Price → Using Locale: Whole Number, Vietnamese (Vietnam); Line_No, Quantity → Whole Number.",
         "Unit_Price là số nguyên đầy đủ (19000, không phải 19).", "Column profile: Unit_Price từ 10.000 đến 650.000."),
        ("Bỏ dòng tổng", "Đếm dòng trước (Transform → Count Rows, đọc số rồi xóa bước đếm). Bỏ dòng \"Tổng cộng\" cuối mỗi file, đếm lại. Ghi hai số ra giấy hoặc Notepad; mọi số ghi trong lúc làm đều để ở đó, đến bước 7.2 mới chép vào sheet Insight.", "Không còn dòng \"Tổng cộng\". Bạn đã ghi số dòng trước và sau.", "Trước 1.873 dòng, sau 1.861 dòng; lọc thử không còn giá trị \"Tổng cộng\"."),
        ("Cột Revenue", "Thêm cột Revenue = Quantity × Unit_Price. Chưa sửa Product_Code và chưa Remove Duplicates (làm ở việc 4).", "Revenue bằng Quantity × Unit_Price ở mọi dòng.", "Column profile: Error = 0, Empty = 0."),
    ]),
    ("Kiểm tra mã sản phẩm và dòng trùng", [
        ("Nạp bảng Product", "Nạp sheet Product (Data → From Table/Range).", "Có thêm query Product.", "Query Product hiện trong khung Queries."),
        ("Merge Left Anti", "Merge Queries as New: Sales_T4 × Product theo Product_Code, Join Kind = Left Anti. Ghi số dòng của query Merge (lần 1).",
         "Query Merge ra số dòng lớn hơn 0: đây là các mã sai dạng chưa sửa.", "Transform → Count Rows của query Merge = 8."),
        ("Trim rồi ghi số dòng", "Quay lại Sales_T4: Product_Code → Transform → Format → Trim. Mở query Merge, ghi số dòng (lần 2).",
         "Số dòng nhỏ hơn lần 1: còn các mã viết thường.", "Count Rows của query Merge = 4."),
        ("UPPERCASE rồi ghi số dòng", "Sales_T4: Product_Code → Format → UPPERCASE. Mở query Merge, ghi số dòng (lần 3).",
         "Query Merge ra 0 dòng. Product_Code chỉ còn dạng P001 đến P040 viết hoa.", "Count Rows của query Merge = 0; Product_Code dài đúng 4 ký tự."),
        ("Bỏ dòng trùng", "Sales_T4: đếm dòng (Count Rows, rồi xóa bước đếm), chọn tất cả các cột → Remove Duplicates, đếm lại. Ghi hai số.", "Không còn dòng trùng. Bạn đã ghi số dòng trước và sau.", "Trước 1.861 dòng, sau 1.858 dòng."),
    ]),
    ("Đối soát với hệ thống", [
        ("Group By theo cửa hàng", "Tạo query Reference từ Sales_T4 → Group By Store_Code: So_dong = Count Rows, Tong_SL = Sum Quantity, Doanh_thu = Sum Revenue.",
         "Bảng Group By có 12 dòng, 4 cột Store_Code | So_dong | Tong_SL | Doanh_thu.", "Bảng có đúng 12 dòng, mỗi cửa hàng một dòng."),
        ("So với số hệ thống", "So từng cửa hàng với sheet So_lieu_he_thong. Cửa hàng nào lệch, vì sao?",
         "Bạn chỉ ra được cửa hàng lệch và số chênh.", "Cửa hàng nào lệch thì ghi lại tên và số chênh trước khi sửa."),
        ("Xử lý chênh lệch", "Xử lý bằng thư mục Bo_sung (không gõ tay số liệu), Refresh All đến khi khớp cả 12 cửa hàng.",
         "Cả 3 cột khớp So_lieu_he_thong ở 12/12 cửa hàng; dòng tổng: 1.919 dòng · 3.448 · 296.965.000 VNĐ.",
         "Hiệu số với So_lieu_he_thong bằng 0 ở mọi ô."),
    ]),
    ("% đạt target tháng 4", [
        ("Nạp Target_2025", "Nạp Target_2025 (From Table/Range, vùng A3:N15).", "Có thêm query Target_2025.", "Vùng nạp đúng A3:N15."),
        ("Unpivot và lọc tháng 4", "Unpivot về Store_Code | Thang | Target, Thang là số, lọc Thang = 4.",
         "Không cửa hàng nào thiếu Target. Tổng Target tháng 4 là 288.000.000 VNĐ.", "Sau khi lọc còn 12 dòng, mỗi cửa hàng một dòng."),
        ("Merge và tính Pct_Dat", "Merge bảng Group By (việc 5) với Target theo Store_Code, thêm cột Pct_Dat = Doanh_thu / Target.",
         "Bảng có 6 cột Store_Code | So_dong | Tong_SL | Doanh_thu | Target | Pct_Dat, Pct_Dat định dạng phần trăm.",
         "Cả chuỗi (tổng doanh thu ÷ tổng Target) đạt 103,1%; ST07 đạt 97,4%."),
        ("Đặt tên query", "Đặt tên query KetQua_T4.", "KetQua_T4 có 12 dòng.", "Khung Queries hiện tên KetQua_T4."),
    ]),
    ("Load và insight", [
        ("Close & Load", "Close & Load: Sales_T4 và KetQua_T4 ra sheet (Table); các query còn lại Only Create Connection.",
         "Workbook có hai sheet mới Sales_T4 và KetQua_T4 dạng Table; các query còn lại ở trạng thái Connection only.",
         "Sales_T4 1.919 dòng, KetQua_T4 12 dòng. Refresh All không báo lỗi."),
        ("Ghi các lỗi đã sửa", "Sau khi Close & Load, mở sheet Insight: chép các số đã ghi ở bước 3.4, 4.2–4.5 và 5.2, rồi liệt kê các lỗi đã sửa (loại lỗi, số dòng, cách sửa).",
         "Sheet Insight liệt kê ít nhất 3 lỗi (loại lỗi · số dòng · cách sửa), trong đó có lỗi phát hiện nhờ đối soát ở việc 5.",
         "Mỗi lỗi có đủ loại lỗi, số dòng và cách sửa; các số đã ghi trong lúc làm đều có trên sheet."),
        ("Viết insight", "Sheet Insight: viết 1 câu insight có con số so sánh, nguyên nhân khả dĩ, hàm ý.",
         "1 câu insight đủ ba phần.", "Con số trong câu khớp bảng KetQua_T4."),
    ]),
],
"B5": [
    ("Đối soát", [
        ("So từng ô", "So từng chỉ tiêu, từng tháng của BaoCao_KinhDoanh với So_lieu_Tai_chinh: doanh thu, số đơn, AOV, GM%, % đạt target.",
         "Doanh thu khớp Tài chính ở cả 4 tháng. Lỗi nhỏ nhất chỉ lệch dưới nửa điểm phần trăm, nên phải so từng ô mới thấy.",
         "Tháng 4: báo cáo cũ ghi đạt 8,1% target, Tài chính ghi 103,1%. Doanh thu cả 4 tháng không lệch."),
        ("Ghi nhật ký", "Mỗi lỗi gốc ghi một dòng vào Nhat_ky_doi_soat: chỉ tiêu, số báo cáo cũ, số Tài chính, chênh lệch, nguyên nhân, cách sửa.",
         "Nhat_ky_doi_soat có đúng 4 dòng, mỗi dòng một lỗi gốc.", "Không ô nào trống ở cột nguyên nhân và cách sửa."),
        ("Chỉ tiêu bị kéo theo", "Chỉ tiêu bị kéo theo (ví dụ AOV kéo theo số đơn) ghi chung dòng với lỗi gốc.",
         "Mỗi dòng nêu các chỉ tiêu bị ảnh hưởng.", "Chỉ tiêu bị kéo theo không đứng thành dòng riêng."),
    ]),
    ("Sửa mô hình thành hình ngôi sao", [
        ("Nối Target với Calendar", "Power Pivot → Diagram View. Kéo Target[Ngay_Dau_Thang] thả lên Calendar[Date].",
         "Diagram View là hình ngôi sao: hai bảng fact Sales và Target cùng nối Store và Calendar.", "6 bảng, 6 relationship."),
        ("Ẩn cột khóa và cột ngày", "Ẩn khỏi Client Tools các cột khóa và cột ngày của hai bảng fact (Sales: Nam, Thang, Order_Date, Store_Code, Product_Code, Customer_ID; Target: Store_Code, Thang, Ngay_Dau_Thang).",
         "Danh sách trường của Pivot không còn các cột đã ẩn.", "Mở danh sách trường của một Pivot: không thấy các cột vừa ẩn."),
        ("Mark as Date Table", "Calendar → Design → Mark as Date Table, chọn cột Date.", "Calendar là bảng ngày của mô hình.", "Calendar hiện biểu tượng bảng ngày."),
        ("Chụp Diagram View", "Chụp Diagram View, dán vào sheet Brief_Insight (bên dưới dòng 3).",
         "Sheet Brief_Insight có ảnh mô hình hình ngôi sao.", "Ảnh Diagram View nằm trên sheet Brief_Insight."),
    ]),
    ("Viết lại KPI bằng explicit measure", [
        ("Measure cơ sở", "Viết measure theo tầng (measure cơ sở → measure dẫn xuất). Trước hết các measure cơ sở: Total Revenue, Total Orders (DISTINCTCOUNT của Order_ID, không đếm dòng), Active Customers, Total Target.",
         "Có 4 measure cơ sở; Total Orders đếm đơn, không đếm dòng.", "Tháng 4/2025: Total Orders = 966."),
        ("Giá vốn", "File này chưa có giá vốn: thêm cột tính COGS vào bảng Sales = Sales[Quantity] * RELATED(Product[Unit_Cost]) và measure phụ Total COGS = SUM(Sales[COGS]), làm như Slide 15 và 17.",
         "Bảng Sales có cột COGS; mô hình có measure Total COGS.", "Total COGS ra số, không báo lỗi."),
        ("Measure dẫn xuất", "Viết các measure dẫn xuất: Avg Order Value, Gross Margin % (tổng ÷ tổng), Revenue YoY %, Revenue vs Target %, Variance.",
         "Mỗi measure dẫn xuất gọi measure cơ sở bằng [tên], không gõ lại công thức.", "Tháng 4/2025: Gross Margin % = 33,8%."),
        ("Like-for-like", "Thêm like-for-like (chỉ cửa hàng mở trước 01/01/2024): Revenue LFL = CALCULATE([Total Revenue], Store[Open_Date] < DATE(2024, 1, 1)), Revenue LFL LY, YoY LFL %.",
         "Mô hình có đủ 12 measure KPI (chưa kể Total COGS) nêu ở cột Yêu cầu.", "Tháng 4/2025: Revenue LFL = 280.658.000."),
        ("Xóa measure KD", "Cuối cùng xóa 6 measure KD.", "Mô hình không còn measure KD.", "Danh sách measure không còn tên nào bắt đầu bằng KD."),
    ]),
    ("Dựng lại báo cáo", [
        ("Pivot chính", "Sheet BaoCao_KinhDoanh: xóa Pivot cũ, dựng Pivot mới từ measure của bạn. Rows = Calendar[Thang], Filters = Calendar[Nam] chọn 2025, tháng 1–4. Cột: Total Revenue, Total Target, Revenue vs Target %, Total Orders, Avg Order Value, Gross Margin %.",
         "Pivot mới có 4 dòng tháng, lấy số từ measure của bạn.", "Pivot không còn cột nào mang tên KD."),
        ("Pivot cửa hàng × tháng", "Thêm một Pivot cửa hàng × tháng cho Revenue vs Target % (bên dưới Pivot chính) để tìm cửa hàng dưới 80% target.",
         "Bạn chỉ ra được cửa hàng dưới 80% target ở từng tháng.", "Cửa hàng dưới 80% target: T2 có 5, T3 có 5, T4 có 2."),
        ("Sheet BaoCao_LFL", "Tạo sheet mới BaoCao_LFL: Revenue YoY % và YoY LFL % theo tháng.",
         "BaoCao_LFL có 4 dòng tháng và dòng Grand Total.", "BaoCao_LFL, Grand Total: YoY cả chuỗi +21,0%, like-for-like +13,3%."),
        ("Đối soát lại", "Đối soát lại với So_lieu_Tai_chinh.",
         "BaoCao_KinhDoanh khớp So_lieu_Tai_chinh ở 4 tháng × 5 chỉ tiêu, chênh lệch bằng 0.", "Tháng 4 đạt 103,1% target, không còn 8,1%."),
    ]),
    ("KPI_Dictionary", [
        ("Mỗi measure một dòng", "Mỗi measure ở việc 3 một dòng: định nghĩa, công thức DAX, grain, dimensions, owner, target, ngưỡng Warning / Critical.",
         "KPI_Dictionary có 12 dòng, không ô nào trống ở cột DAX.", "Công thức DAX trong từ điển giống hệt measure trong mô hình."),
        ("Cột Giới hạn", "Cột Giới hạn nói rõ khi nào KPI dễ hiểu sai: Revenue vs Target % không theo ngành hàng; Gross Margin % dùng một bảng giá vốn cho mọi năm; YoY cả chuỗi gồm ST12 chưa có kỳ gốc.",
         "Không ô nào trống ở cột Giới hạn. Giới hạn của ba KPI nêu trên viết bằng lời của bạn.", "Ba KPI nêu ở cột Yêu cầu đều có giới hạn riêng."),
    ]),
    ("Brief_Insight", [
        ("3 câu hỏi đo lường được", "Viết 3 câu hỏi đo lường được cho Sales Director. Mỗi câu có đủ chỉ số · chiều · thời gian · mốc so sánh. Ví dụ: \"Doanh thu theo vùng, tháng 4/2025, vùng nào tăng dưới 10% so với tháng 4/2024?\".",
         "Brief_Insight có 3 câu hỏi, mỗi câu đủ 4 thành phần.", "Mỗi câu chỉ ra được chỉ số, chiều, thời gian và mốc so sánh."),
        ("Sheet trả lời", "Mỗi câu hỏi ghi tên sheet chứa Pivot trả lời.", "Mỗi câu ghi tên sheet Pivot.", "Tên sheet ghi trong câu hỏi có thật trong file."),
        ("1 câu insight", "Sau đó viết 1 câu insight gồm con số có so sánh · nguyên nhân khả dĩ · hàm ý.",
         "1 câu insight đủ 3 phần; con số trong insight khớp Pivot.", "Insight có đủ ba vế (so sánh, nguyên nhân, hàm ý), không dừng ở việc đọc lại con số."),
    ]),
],
"B6": [
    ("Đối soát", [
        ("Đối soát con số", "Đối soát từng con số của Dashboard_Cu với measure trong Data Model. (D2: số trông hợp lý chưa chắc đúng.)",
         "Bạn biết con số nào trên Dashboard_Cu lệch measure.", "Đã so cả số tổng lẫn số theo từng nhóm."),
        ("Đối soát biểu đồ", "Đối soát từng biểu đồ của Dashboard_Cu với measure trong Data Model.",
         "Bạn biết biểu đồ nào thể hiện sai hoặc dễ gây hiểu sai.", "Đã xem hết các biểu đồ và Slicer của Dashboard_Cu."),
        ("Ghi nhật ký", "Ghi vào Nhat_ky_doi_soat mọi điểm sai: vị trí · số hoặc trạng thái cũ · số hoặc trạng thái đúng · nguyên nhân · cách sửa. Có 5 lỗi; mỗi lỗi một dòng.",
         "Nhat_ky_doi_soat có 5 dòng lỗi, mỗi dòng đủ thông tin để người khác kiểm lại trên Dashboard_Cu và Data Model.",
         "Đủ 5 lỗi; mỗi lỗi nêu rõ ở đâu, cũ/đúng, nguyên nhân và cách sửa."),
    ]),
    ("Viết brief", [
        ("Người xem và quyết định", "Sheet Brief: viết brief cho Marketing Director. Ghi người xem và quyết định mà dashboard hỗ trợ. (C1 Brief)",
         "Brief xác định rõ người xem và quyết định cần hỗ trợ.", "Quyết định phù hợp với vai trò Marketing Director."),
        ("Câu hỏi đo lường được", "Viết 3–5 câu hỏi đo lường được (chỉ số · chiều · thời gian · mốc so sánh). Không dùng câu hỏi dạng chủ đề như \"Xem khách hàng\".",
         "Brief có 3–5 câu hỏi có thể trả lời bằng dữ liệu.", "Mỗi câu hỏi đủ 4 thành phần."),
        ("Tần suất refresh", "Ghi tần suất refresh của dashboard.", "Brief có lịch refresh.", "Brief ghi rõ bao lâu refresh một lần."),
    ]),
    ("Dựng dashboard 1 trang", [
        ("Khung một trang", "Sheet Dashboard (tạo mới): tối đa 8 visual. (C5 Dashboard)",
         "Dashboard một trang trả lời các câu hỏi trong Brief.", "Đếm visual trên trang: không quá 8."),
        ("Thẻ KPI", "Thẻ KPI lấy bằng CUBEVALUE, có target và RAG kèm biểu tượng và nhãn chữ. Target khách hoạt động: 700 mỗi tháng.",
         "Thẻ KPI có target và tín hiệu RAG dễ đọc.", "Tháng 4/2025: 670/700 = 95,7%."),
        ("Slicer Tháng", "Slicer Tháng nối các Pivot của dashboard cần lọc.",
         "Các thẻ KPI và biểu đồ dùng cùng bộ lọc tháng của năm 2025.",
         "Đổi tháng 3 rồi 4: thẻ KPI và biểu đồ cần lọc cùng đổi; kiểm tên bộ lọc trong CUBEVALUE và Report Connections."),
        ("Biểu đồ", "Mọi chart có alt text; tiêu đề chart là kết luận.", "Mỗi chart có alt text và tiêu đề nêu kết luận.", "Chỉ đọc tiêu đề chart đã nắm được ý chính."),
    ]),
    ("Viết insight", [
        ("Situation", "Sheet Insight: viết 3 câu theo khung SCR (Situation · Complication · Resolution). Câu 1 nêu tình hình có số liệu; con số phải có mốc so sánh. (C6 Insight)",
         "Câu 1: tình hình có số liệu.", "Số liệu khớp dashboard và có mốc so sánh."),
        ("Complication", "Câu 2 nêu vấn đề cần xử lý.", "Câu 2: vấn đề cần xử lý.", "Vấn đề đi ra từ số liệu ở câu 1."),
        ("Resolution", "Câu 3 nêu một hành động cụ thể cho Marketing Director.", "Câu 3: một hành động cụ thể cho Marketing Director.",
         "Đủ S, C, R; hành động trả lời vấn đề đã nêu."),
    ]),
],
}

NUM = re.compile(r"\d+(?:[.,/]\d+)*%?")
num_tokens = lambda s: {t for t in NUM.findall(re.sub(r"(?:việc|bước|câu) \d+(?:\.\d+)?(?:(?:, |–| và )\d+(?:\.\d+)?)*", "", s, flags=re.I)) if len(t) > 1}


def flat_rows(tasks):
    """[(là dòng tiêu đề việc?, [#, Bước, Yêu cầu, Kết quả kỳ vọng, Tự kiểm tra nhanh])]"""
    rows = []
    for i, (title, steps) in enumerate(tasks, start=1):
        rows.append((True, [str(i), title, "", "", ""]))
        for k, st in enumerate(steps, start=1):
            rows.append((False, [f"{i}.{k}"] + list(st)))
    return rows


def wait_ready(xl, secs=300):
    """File có Data Model / CUBEVALUE: Excel còn bận tính sau khi mở, lệnh COM bị từ chối. Chờ tới khi rảnh."""
    for _ in range(secs):
        try:
            if xl.Ready and xl.CalculationState == 0: return
        except Exception: pass
        time.sleep(1)
    raise RuntimeError("Excel bận quá lâu")


def rewrite(xl, key, dry):
    path = os.path.normpath(os.path.join(ROOT, FILES[key]))
    tasks = CONTENT[key]; rows = flat_rows(tasks)
    wb = xl.Workbooks.Open(path, 0, dry)
    try:
        wait_ready(xl)
        ok = 0   # Ready có thể báo rảnh khi Data Model vẫn đang nạp: chờ tới khi 20 lần đọc liên tiếp (20 giây) đều thành công
        for _ in range(600):
            try: ws = wb.Worksheets("De_bai"); used = ws.UsedRange.Value2; ws.Cells(1, 1).Value2; ok += 1
            except Exception: ok = 0
            if ok >= 20: break
            time.sleep(1)
        else: raise RuntimeError("Excel từ chối lệnh quá lâu")
        h = next(r for r in range(1, 12) if ws.Cells(r, 1).Value2 == "#")
        if ws.Cells(h, 2).Value2 == "Bước":
            print(key, "đã chia bước rồi, bỏ qua."); return
        n_old = 0
        while ws.Cells(h + 1 + n_old, 1).Value2 not in (None, ""): n_old += 1
        old_titles = [ws.Cells(h + 1 + i, 2).Value2 for i in range(n_old)]
        assert old_titles == [t for t, _ in tasks], (key, old_titles)
        old_text = " ".join(str(v) for row in used for v in row if isinstance(v, str))
        new_text = " ".join(v for _, row in rows for v in row[1:])
        extra = num_tokens(new_text) - num_tokens(old_text)
        assert not extra, f"{key}: số không có trong De_bai hiện tại: {sorted(extra)}"
        print(f"{key}: {n_old} việc → {len(rows) - n_old} bước ({len(rows)} dòng). Số liệu khớp De_bai hiện tại.")
        if dry: return
        font = ws.Cells(h + 1, 3).Font; fname, fsize = font.Name, font.Size
        m = len(rows)
        ws.Rows(f"{h + 1 + n_old}:{h + m}").Insert()
        reg = ws.Range(f"A{h + 1}:E{h + m}")
        reg.Clear()
        reg.Font.Name = fname; reg.Font.Size = fsize
        reg.Columns(1).NumberFormat = "@"
        reg.Value2 = [r for _, r in rows]
        reg.WrapText = True; reg.VerticalAlignment = -4160; reg.HorizontalAlignment = -4131   # xlTop, xlLeft
        for i, (is_group, _) in enumerate(rows):
            if is_group:
                g = ws.Range(f"A{h + 1 + i}:E{h + 1 + i}")
                g.Font.Bold = True; g.Interior.Color = 0xF3E2D9; g.WrapText = False               # D9E2F3
        ws.Cells(h, 2).Value2 = "Bước"
        reg.Rows.AutoFit()
        back = reg.Value2
        assert [list(r) for r in back] == [[v if v != "" else None for v in r] for _, r in rows], f"{key}: đọc lại không khớp"
        wait_ready(xl); wb.Save()
        print("   đã ghi:", path)
    finally:
        wait_ready(xl); wb.Close(False)


def main():
    keys = [a.upper() for a in sys.argv[1:] if not a.startswith("--")] or list(FILES)
    dry = "--dry" in sys.argv
    import win32com.client
    for k in keys:
        # Mỗi file một phiên Excel riêng (DispatchEx): không đụng file người dùng đang mở, và file có Data Model không vướng nhau.
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False; xl.DisplayAlerts = False; xl.AutomationSecurity = 3
        bak = os.path.join(ROOT, FILES[k]) + ".bak"
        try:
            if not dry: shutil.copyfile(os.path.join(ROOT, FILES[k]), bak)
            rewrite(xl, k, dry)
            if not dry: os.remove(bak)                         # lỗi giữa chừng thì .bak còn lại để khôi phục
        finally:
            wait_ready(xl); xl.Quit(); del xl


if __name__ == "__main__":
    main()
