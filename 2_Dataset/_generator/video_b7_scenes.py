"""Nội dung video hướng dẫn Capstone B7: một nguồn duy nhất cho lời đọc, chữ trên khung và ảnh.

Lời đọc viết số bằng {n:110028} (số nguyên) và {p:86,6} (phần trăm); build_video_b7.py đổi thành chữ
để giọng đọc không đọc nhầm dấu chấm ngăn cách.
Chữ trong [[...]] là tên công cụ/hàm (tô đỏ, đậm). ✔ ▲ ✘ → được vẽ bằng font ký hiệu.
Nguồn số khóa: Slide_Script_B7.md slide 13-19. Không dùng S17_dashboard.png (chứa lời giải).
"""

IMG = "Materials/B7/Images/"

SCENES = [
    dict(
        id="s01_mo_dau", tag="MỞ ĐẦU",
        title="Capstone B7: dashboard cho Hạt Việt Coffee",
        bullets=[
            "Khách hàng: Lan Phương, Giám đốc Vận hành, 10 chi nhánh",
            "Sản phẩm: dashboard một trang cho Ban điều hành",
            "Mỗi tháng chỉ một thao tác: [[Refresh All]]",
            "70 phút · 6 chặng · 1 file · mỗi chặng một số khóa",
        ],
        voice=(
            "Chào các bạn. Video này đi qua bài capstone buổi bảy, từ lúc mở file đến lúc nộp bài. "
            "Khách hàng của các bạn là Lan Phương, Giám đốc Vận hành của Hạt Việt Coffee, mười chi nhánh. "
            "Email của Lan Phương khá mơ hồ: doanh thu hình như cao hơn năm ngoái, nhưng chưa chắc lợi nhuận đi theo, "
            "lại có thêm một chi nhánh mới và vài thay đổi trong menu. "
            "Việc cần làm là một dashboard một trang cho Ban điều hành, và mỗi tháng chỉ cần bấm Refresh All. "
            "Bài làm trong bảy mươi phút, sáu chặng, trên một file duy nhất. "
            "Mỗi chặng kết thúc ở một số khóa. Các bạn phải ra đúng con số đó mới đi tiếp, "
            "nếu ra khác thì quay lại tìm nguyên nhân, đừng sửa số cho khớp."
        ),
    ),
    dict(
        id="s02_am_mot", tag="CHẶNG ÂM MỘT · LÀM Ở NHÀ",
        title="Dựng Data Model trước buổi học",
        bullets=[
            "Lưu file khởi đầu thành [[B7_HoTen.xlsx]]",
            "Tham số [[DataFolder]] trỏ tới Du_lieu_Capstone, có dấu \\ ở cuối, chưa Refresh",
            "Diagram View: dựng đủ 7 quan hệ 1-* ",
            "Calendar: [[Mark as Date Table]]",
            "6 measure cơ sở: Total Revenue · Total COGS · Total Commission · Orders · Total Target · Sales Rows",
        ],
        lock="Sheet Kiem_tra_KhoiDau: 15/15 ✔",
        image=IMG + "S14b_star_schema.png",
        foot="Ảnh: Diagram View sau khi dựng đủ 7 quan hệ (hai bảng fact dùng chung tblBranch và Calendar)",
        voice=(
            "Chặng âm một làm ở nhà, trước buổi học. Các bạn lưu file khởi đầu thành B7 gạch dưới họ tên. "
            "File này đã có sẵn Power Query và bảng Calendar. Các bạn đặt tham số DataFolder trỏ tới thư mục Du_lieu_Capstone, "
            "nhớ dấu gạch chéo ngược ở cuối, và chưa bấm Refresh. "
            "Rồi vào Diagram View dựng bảy quan hệ một nhiều, như hình bên phải. "
            "Đánh dấu Calendar là Date Table. Cuối cùng viết sáu measure cơ sở: Total Revenue, Total COGS, Total Commission, "
            "Orders, Total Target, và Sales Rows chỉ để đếm dòng đối soát. "
            "Làm xong, sheet Kiem_tra_KhoiDau phải báo mười lăm trên mười lăm dấu tích. "
            "Mỗi quan hệ có một dòng kiểm, nên dòng nào còn dấu x là chỉ thẳng vào quan hệ còn thiếu."
        ),
    ),
    dict(
        id="s03_chang0", tag="CHẶNG 0 · 2,5 PHÚT · TIÊU CHÍ C3",
        title="Kiểm nhanh mô hình đã dựng",
        bullets=[
            "[[Kiem_tra_KhoiDau]] đủ 15 dòng ✔",
            "Diagram View có 7 quan hệ; Calendar đã đánh dấu Date Table",
            "[[DataFolder]] có dấu \\ ở cuối; chưa bấm Refresh",
            "Query [[Sales]] có sẵn 9 bước làm sạch (học ở B4 và B5): Trim, UPPERCASE, Remove Duplicates, cột Order_Date...",
            "Chưa xong hoặc còn ✘: nhận file đã có mô hình, lưu thành tên mình, làm tiếp",
        ],
        lock="15/15 ✔ · 110.028 dòng · 5.733.508.000 VNĐ",
        image=IMG + "S14a_applied_steps_sales.png",
        foot="Ảnh: Applied Steps của query Sales trong file khởi đầu",
        voice=(
            "Chặng không, hai phút rưỡi, chỉ để kiểm lại mô hình. Ba điều cần thấy. "
            "Sheet Kiem_tra_KhoiDau đủ mười lăm dòng dấu tích. Diagram View có bảy quan hệ và Calendar đã là Date Table. "
            "Tham số DataFolder có dấu gạch chéo ở cuối, và các bạn chưa bấm Refresh. "
            "Query Sales trong file đã có sẵn chín bước làm sạch, như hình bên phải, học ở buổi bốn và buổi năm. "
            "Trim mã chi nhánh, viết hoa mã sản phẩm, bỏ dòng trùng, và thêm cột Order_Date để nối được sang Calendar. "
            "Các bạn không phải làm lại các bước này, nhưng nếu lát nữa số ra lạ thì quay lại đây dò. "
            "Số khóa của chặng: {n:110028} dòng và {n:5733508000} đồng. "
            "Bạn nào chưa xong mô hình thì nhận file đã có mô hình, lưu thành tên mình và làm tiếp cùng lớp."
        ),
    ),
    dict(
        id="s04_chang1", tag="CHẶNG 1 · 10 PHÚT · TIÊU CHÍ C1",
        title="Viết brief: đổi cảm nhận thành câu hỏi",
        bullets=[
            "Đọc thư khách hàng: Brief/Capstone_Brief_HatViet.pdf",
            "Tạo sheet [[Brief]]: người xem · 4-5 câu hỏi · tần suất refresh · quyết định dashboard hỗ trợ",
            "Mỗi câu hỏi đủ 4 phần: chỉ số · chiều · thời gian · mốc so sánh",
            "Thêm mục \"Dữ liệu chưa trả lời được\" (C1 Level 4)",
            "Đổi cặp với bạn bên cạnh; câu nào còn là chủ đề thì gạch và viết lại",
        ],
        lock="Không câu nào bắt đầu bằng \"Xem...\" hoặc \"Phân tích...\"",
        voice=(
            "Chặng một, mười phút, tiêu chí C1. Thư của khách là cảm nhận, không có con số nào cần đo. "
            "Việc của các bạn là đổi nó thành câu hỏi. Tạo sheet Brief gồm người xem, bốn đến năm câu hỏi, "
            "tần suất refresh, và quyết định mà dashboard hỗ trợ. "
            "Mỗi câu hỏi phải đủ bốn phần: chỉ số, chiều, thời gian và mốc so sánh. "
            "Câu nào thiếu mốc so sánh thì mới là Level hai. "
            "Đừng bắt đầu câu bằng chữ xem hay phân tích, vì đó là chủ đề chứ chưa phải câu hỏi. "
            "Thêm một mục dữ liệu chưa trả lời được. Ví dụ, gần hai phần ba dòng bán hàng không có mã khách. "
            "Cuối chặng, đổi cặp với bạn bên cạnh, câu nào còn là chủ đề thì gạch và viết lại."
        ),
    ),
    dict(
        id="s05_chang2", tag="CHẶNG 2 · 17 PHÚT · TIÊU CHÍ C4",
        title="Measure dẫn xuất và KPI Card",
        bullets=[
            "Viết 6 measure từ 5 measure cơ sở: [[AOV]] · [[GM %]] · [[Net GM %]] · [[Revenue vs Target %]] · [[Revenue YoY %]] · [[Revenue LFL YoY %]]",
            "Tỷ lệ luôn là tổng chia tổng",
            "Revenue lấy từ Sales[Unit_Price], không lấy giá ở lookup; đừng quên hoa hồng theo kênh",
            "Sheet [[KPI_Cards]]: mỗi KPI một thẻ (công thức · grain · dimensions · target)",
            "Tính tay AOV và GM % rồi so với measure; lệch thì khoanh, đừng sửa số cho khớp",
        ],
        lock="Tháng 1/2025: 236.751.800 · 2.772 đơn · AOV 85.408 · GM 66,9% · sau hoa hồng 64,0% · 86,6% target ✘",
        image=IMG + "S16_kpi_card.png",
        foot="Ảnh: sheet KPI_Cards của bản mẫu (số theo định dạng Mỹ: 236,751,800 = 236.751.800)",
        voice=(
            "Chặng hai, mười bảy phút, tiêu chí C4. Từ năm measure KPI cơ sở, các bạn viết sáu measure dẫn xuất: "
            "AOV, GM phần trăm, Net GM phần trăm, Revenue vs Target phần trăm, Revenue YoY, và Revenue LFL YoY. "
            "Quy tắc: tỷ lệ luôn là tổng chia tổng. Revenue lấy từ cột Unit_Price trong Sales, không lấy giá ở bảng lookup. "
            "Rồi tạo sheet KPI_Cards, mỗi KPI một thẻ, như hình bên phải. "
            "Trước hết đối chiếu tháng một năm hai nghìn không trăm hai mươi lăm. "
            "Doanh thu {n:236751800} đồng. {n:2772} đơn. AOV {n:85408} đồng. GM {p:66,9}. "
            "GM sau hoa hồng {p:64,0}. Và Revenue vs Target chỉ đạt {p:86,6}, dưới chín mươi phần trăm nên là dấu x. "
            "Hai chỗ hay lệch: dùng giá ở lookup thay vì Unit_Price, và quên cộng hoa hồng theo kênh. "
            "Lệch ở đâu thì khoanh ở đó, đừng sửa số cho khớp."
        ),
    ),
    dict(
        id="s06_chang3", tag="CHẶNG 3 · 20 PHÚT · TIÊU CHÍ C5",
        title="Dashboard cho Ban điều hành",
        bullets=[
            "Bố cục KPI → Trend → Detail; 5-8 visual, mỗi visual trả lời đúng một câu của brief",
            "Thẻ KPI dùng [[CUBEVALUE]]; chart dùng PivotChart",
            "RAG luôn kèm biểu tượng và chữ: ✔ từ 100% · ▲ từ 90% đến dưới 100% · ✘ dưới 90%",
            "Tối thiểu 2 [[Slicer]] (Tháng và Kênh hoặc Chi nhánh), nối mọi visual cần lọc",
            "Tiêu đề chart là câu kết luận. Nếu hết giờ: nộp hàng thẻ KPI và một chart xu hướng",
        ],
        lock="Chọn tháng 1: 86,6% ✘ · tháng 2: 105,4% ✔ · tháng 3: 97,9% ▲",
        diagram="layout",
        voice=(
            "Chặng ba, hai mươi phút, tiêu chí C5. Bố cục đi theo ba vùng: KPI ở trên, xu hướng ở giữa, chi tiết ở dưới. "
            "Năm đến tám visual, và mỗi visual phải trả lời đúng một câu trong brief. Visual nào không trả lời câu nào thì bỏ. "
            "Thẻ KPI dùng hàm CUBEVALUE, các chart dùng PivotChart. "
            "Màu RAG luôn đi kèm biểu tượng và chữ: dấu tích từ một trăm phần trăm, tam giác từ chín mươi đến dưới một trăm, dấu x dưới chín mươi. "
            "Tối thiểu hai Slicer, tháng và một chiều khác. Hãy bấm thử: Slicer phải lọc mọi visual cần lọc. "
            "Tiêu đề chart là câu kết luận. Làm hàng thẻ KPI trước, đẹp sau. "
            "Số khóa để kiểm: chọn tháng một thì Revenue vs Target là {p:86,6} dấu x. "
            "Tháng hai là {p:105,4} dấu tích. Tháng ba là {p:97,9} tam giác. "
            "Hết giờ thì nộp hàng thẻ KPI và một chart xu hướng."
        ),
    ),
    dict(
        id="s07_chang4", tag="CHẶNG 4 · 10 PHÚT · TIÊU CHÍ C6",
        title="Insight theo khung SCR",
        bullets=[
            "Viết 2 insight vào sheet [[Insight]], xếp theo tác động kinh doanh ước lượng",
            "Tối thiểu để nộp: 1 insight đủ S-C-R",
            "Gợi ý: thư khách nhắc \"một chi nhánh mới và vài thay đổi trong menu\"",
            "Hỏi: chi nhánh nào dưới 90% target, và vì sao?",
        ],
        diagram="scr",
        voice=(
            "Chặng bốn, mười phút, tiêu chí C6. Viết hai insight vào sheet Insight, mỗi insight có ba phần. "
            "Situation: một con số có mốc so sánh. "
            "Complication: nguyên nhân mà các bạn đã kiểm chứng bằng thao tác trên dashboard, lọc hoặc drill-down, không phải đoán. "
            "Resolution: một đề xuất gửi đúng người, ví dụ Ban điều hành hoặc Giám đốc Vận hành. "
            "Phép thử là câu vậy thì sao. Nếu sau câu đó bạn chỉ nói lại con số thì insight mới là Level hai. "
            "Mình không nói trước dữ liệu có những câu chuyện gì. Thư khách có nhắc một chi nhánh mới và vài thay đổi trong menu. "
            "Hãy chọn một chi nhánh hoặc một kênh, lọc, và xem điều gì thay đổi. "
            "Hết giờ thì nộp ít nhất một insight đủ ba phần."
        ),
    ),
    dict(
        id="s08_chang5a", tag="CHẶNG 5 · 10 PHÚT · TIÊU CHÍ C2",
        title="Refresh (1/2): ghi số, thả file mới",
        bullets=[
            "Sheet [[Doi_soat]]: cột C đọc thẳng Data Model, tự đổi sau Refresh",
            "Bước 1: chép số hiện tại sang cột D \"TRƯỚC Refresh\"",
            "Bước 2: giảng viên đưa file [[Sales_2025-12.csv]], tháng chưa ai từng thấy",
            "Bước 3: thả vào Du_lieu_Capstone\\Sales\\ (thư mục có 12 file, thành 13)",
        ],
        lock="Ghi vào cột D: 110.028 dòng · 5.733.508.000 VNĐ",
        image=IMG + "S19a_folder_sales.png",
        foot="Ảnh: thư mục Du_lieu_Capstone\\Sales\\ sau khi thả Sales_2025-12.csv (tô viền)",
        voice=(
            "Chặng năm kiểm tra điều quan trọng nhất của một pipeline: có chạy lại được khi có dữ liệu tháng mới hay không. "
            "Bước một, ghi số trước. Sheet Doi_soat có cột C đọc thẳng từ Data Model, nên nó sẽ tự đổi sau Refresh. "
            "Vì vậy chép ngay số hiện tại sang cột D, trước Refresh: {n:110028} dòng và {n:5733508000} đồng. "
            "Bước hai, giảng viên đưa file Sales gạch dưới hai nghìn không trăm hai mươi lăm gạch mười hai chấm csv, dữ liệu tháng mười hai các bạn chưa từng thấy. "
            "Bước ba, thả file vào thư mục Sales nằm trong Du_lieu_Capstone, như hình bên phải. Thư mục từ mười hai file thành mười ba file."
        ),
    ),
    dict(
        id="s09_chang5b", tag="CHẶNG 5 · 10 PHÚT · TIÊU CHÍ C2",
        title="Refresh (2/2): chạy, đối soát, nộp",
        bullets=[
            "Bước 4: [[Data → Refresh All]]. Không mở Power Query Editor, không sửa bước nào",
            "Bước 5: ghi số mới vào cột E \"SAU Refresh\"",
            "Bước 6: lưu và nộp [[B7_HoTen.xlsx]] tại hocvien.mcivietnam.com",
            "Chạy sạch, số khớp, không sửa tay → C2 Level 3; phải sửa tay một bước → Level 2",
            "Sau Refresh, các dòng tổng không lọc tháng ở Kiem_tra_KhoiDau chuyển ✘: đúng như vậy",
        ],
        lock="Cột E: 116.127 dòng · 6.071.589.500 VNĐ",
        image=IMG + "S19b_refresh_116127.png",
        foot="Ảnh: Queries & Connections sau Refresh (số theo định dạng Mỹ: 116,127 = 116.127)",
        voice=(
            "Bước bốn, Data, Refresh All, rồi ngồi yên. Không mở Power Query Editor, không sửa bước nào. "
            "Bước năm, ghi số mới vào cột E. Kết quả đúng là {n:116127} dòng và {n:6071589500} đồng, "
            "như hình bên phải: Sales hiện một trăm mười sáu nghìn một trăm hai mươi bảy rows loaded. "
            "Nếu ra một trăm mười sáu nghìn một trăm ba mươi tám thì mười một dòng trùng chưa bị loại, quay lại phiếu lý lịch ở chặng không. "
            "File tháng mười hai có cùng ba lỗi như các file cũ: mã chi nhánh dính dấu cách, mã sản phẩm viết thường, và một dòng trùng. "
            "Pipeline đúng thì không cần ai nhắc, vì Trim, UPPERCASE và Remove Duplicates đã nằm sẵn trong query. "
            "Một điều để không hoảng: sau Refresh, các dòng tổng không lọc tháng trong Kiem_tra_KhoiDau chuyển sang dấu x. "
            "Đúng như vậy, vì đáp án ở sheet đó là số trước tháng mười hai. "
            "Cuối cùng lưu file và nộp tại hocvien chấm mcivietnam chấm com. Chạy sạch, số khớp, không sửa tay là Level ba của C2."
        ),
    ),
    dict(
        id="s10_tu_kiem", tag="TRƯỚC KHI NỘP",
        title="Ba câu tự kiểm",
        bullets=[
            "C2: thả thêm một file rồi bấm [[Refresh]]. Pipeline có chạy sạch không?",
            "C5: kiểm tra 5 giây: nhìn dashboard 5 giây, Ban điều hành có thấy ngay điều cần quyết định?",
            "C6: mỗi insight trả lời được \"vậy thì sao?\"",
            "Chưa xong chặng nào: nộp phần đã có còn hơn không nộp",
        ],
        voice=(
            "Trước khi nộp, tự hỏi ba câu. "
            "Một, về pipeline: nếu thả thêm một file rồi bấm Refresh, mọi thứ có chạy sạch không? "
            "Hai, về dashboard: nhìn năm giây, Ban điều hành có thấy ngay điều cần quyết định không? "
            "Ba, về insight: mỗi câu có trả lời được câu vậy thì sao không? "
            "Chặng nào chưa xong thì cứ nộp phần đã có, còn hơn không nộp. "
            "Chúc các bạn làm bài tốt."
        ),
    ),
]
