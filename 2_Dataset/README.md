# Dataset MCI Mart & file dữ liệu theo buổi

Dữ liệu **giả lập**, sinh bằng mã có seed cố định (2025), nên chạy lại luôn ra đúng cùng một bộ số liệu. Mọi tên người, cửa hàng và sản phẩm đều là hư cấu.

## Vị trí các file

Đường dẫn tính từ thư mục gốc của khóa học.

| Thư mục / file | Nội dung | Dùng ở |
|---|---|---|
| `2_Dataset/MCI_Mart_Master.xlsx` | Bản gốc cho giảng viên, gồm các sheet README, Sales (30.247 dòng, 01/2024–04/2025), Product (40), Store (12), Customer (1.500), Target_2025 | Tham chiếu, soạn đáp án |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx` | File "bẩn" dạng báo cáo Quý 1/2025: 6.187 dòng, cài sẵn 9 loại lỗi (cấu trúc và giá trị) + định dạng thừa (không tính là lỗi dữ liệu) | B1: phát cho học viên |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` | Đáp án B1: tblSales + Revenue + Pct_Share + Validation; sheet `Kiem_tra` đối soát (8/8 ✔); sheet `Dap_an_loi` | B1: chữa bài; **file khởi đầu B2** |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Homework/B1_BTVN_MCI_Mart_T4_2025.xlsx` | Bài tập về nhà bắt buộc: báo cáo tháng 4/2025 theo cửa hàng (1.919 dòng), cài 9 loại lỗi, chỉ dùng thao tác đã dạy ở B1 (bỏ lỗi Product_Code và việc insight từ 10/12/2026); sheet `De_bai` | B1: phát cuối buổi, nộp trước B2 |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Homework/B1_BTVN_MCI_Mart_T4_2025_Answer.xlsx` | Đáp án: tblSales_T4 + Revenue + Pct_Share + Validation; `Kiem_tra` (9/9 ✔), `Dap_an_loi` (9 loại lỗi) | Chấm bài (chỉ giảng viên / trợ giảng) |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Demo/B1_Demo_PctShare.xlsx` | Bảng % đóng góp 3 miền: bản sai (không `$`, ra #DIV/0!), bản đúng, ô IFERROR; sheet `Huong_dan` | B1: demo slide 20, 23, 24 (bản `_HocVien` phát học viên) |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Demo/B1_Demo_Table_Validation.xlsx` | Dữ liệu Q1 đã tidy nhưng chưa là Table, còn 5 ô sai (3 ST3, 2 Quantity âm) để tìm bằng nút lọc và COUNTIF; sheet `Them_dong` (5 dòng T4/2025) để dán thử; sheet `Huong_dan` | B1: demo slide 30, 33 (bản `_HocVien` phát học viên) |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Practice/B1_Bai_Nhanh.xlsx` | Bài nhanh B1 (bản học viên, `Huong_dan` đứng đầu): BN1 phím tắt (Sales sạch 6.187 dòng), BN2 % đạt target T1–T3, BN3 tham chiếu trộn (dự phóng 3 miền × 6 tháng), BN4 sửa báo cáo hỏng (#REF!, #VALUE!, #NAME?, #DIV/0!, ######, quên `$`), BN5 hồ sơ hai cột của file Dirty, mở rộng Flash Fill. Ô làm bài nền xanh nhạt, ô tự kiểm nền vàng. BN6–BN8 làm trên file Dirty. Dựng bằng `_generator/build_b1_bai_nhanh.py` (số tự kiểm ở `build_b1_bai_nhanh_meta.json`); đã kiểm bằng Excel 365: gõ đúng `Huong_dan` thì khớp đáp án từng ô | B1: slide 15, 19, 21, 25, 28 |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Practice/B1_Bai_Nhanh_Answer.xlsx` | Đáp án bài nhanh B1, 16/16 ô tự kiểm ✔ | Chỉ giảng viên / trợ giảng |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Handout/B1_Handout.docx` / `.pdf` | Handout tự học B1 (11 mục) | B1: phát sau buổi |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Handout/B1_Checklist_KiemTraMay.docx` / `.pdf` | Checklist kiểm tra Power Query / Power Pivot / 64-bit; học viên tự làm, không đạt thì liên hệ trợ giảng trong Buổi 1 | Gửi học viên trước B1; slide 7 |
| `1_Sessions/B1_Nen_tang_Excel_Du_lieu/Handout/B1_Infographic_TomTat.png` | Infographic tóm tắt B1, 1 trang A4 dọc (2480 × 3508 px): câu hỏi mở buổi, quy trình BI, 6 nội dung chính, số tự đối chiếu, câu hỏi cuối buổi, việc trước B2. Nguồn `_generator/infographic_b1.html` | B1: phát sau buổi, cùng handout |
| `1_Sessions/B2_Ham_va_KPI/Practice/B2_Product_DuplicateKey.xlsx` | Danh mục sản phẩm 41 dòng, P021 trùng khóa (dòng 22 là bản ghi cũ, Unit_Cost 62.000, đứng trước). Không còn ghi chú giảng viên, phát thẳng | B2: slide 23, Thực hành 1 |
| `1_Sessions/B2_Ham_va_KPI/Practice/B2_MCI_Mart_Q1_2025_Answer.xlsx` | Đáp án B2: tblSales làm giàu (Category, Unit_Cost, COGS, Gross_Margin, Thang, Quy, Thu, Phan_khuc), tblProduct sạch, `KPI_SUMIFS` (Miền × Tháng: doanh thu, số đơn, AOV, GM%), `KPI_Card` (3 card), `Kiem_tra` (10/10 ✔). Đã lưu bằng Excel | B2: chữa bài; **file khởi đầu B3** |
| `1_Sessions/B2_Ham_va_KPI/Slide_B2.pptx` | Deck B2 (41 slide) dựng từ `Slide_Script_B2.md`; bản học viên bỏ notes và đáp án quiz | B2 |
| `1_Sessions/B2_Ham_va_KPI/Demo/B2_Demo_Logic.xlsx` | 40 sản phẩm + 2 sản phẩm chưa có giá: IF, IFS, AND/OR/NOT, IFERROR; sheet `Quy_tac` (6 quy tắc kinh doanh, vd. biên ≥ 35% = "Biên cao", cột Số SP tự đếm); cột M, N ghép quy tắc; sheet `Huong_dan` | B2: demo slide 7, 8, 9 (bản `_HocVien` phát học viên, **ô công thức để trống nền xanh nhạt**, mọi file Demo B2 đều vậy; dựng bằng `build_b2.py --demo-only`) |
| `1_Sessions/B2_Ham_va_KPI/Demo/B2_Demo_ThongKe.xlsx` | 3.144 đơn Q1/2025 (giá trị đơn): mean/median, STDEV, SKEW, outlier IQR; sheet `Demo_RANK` 12 cửa hàng | B2: demo slide 11, 12, 13 |
| `1_Sessions/B2_Ham_va_KPI/Demo/B2_Demo_SUMIFS.xlsx` | tblSales Q1 có cột Thang, COGS; SUMIFS/COUNTIFS/AVERAGEIFS, bảng Miền × Tháng, GM% trung bình của trung bình; sheet `Demo_DynamicArray` (PRO TIP) | B2: demo slide 15, 16, 17 |
| `1_Sessions/B2_Ham_va_KPI/Demo/B2_Demo_Lookup.xlsx` | Product có P021 trùng; VLOOKUP khớp gần đúng, INDEX/MATCH, XLOOKUP, khóa trùng (143 dòng P021), khóa khác kiểu (TRIM/VALUE) | B2: demo slide 20–24 |
| `1_Sessions/B2_Ham_va_KPI/Demo/B2_Demo_Text_Date.xlsx` | LEFT/MID/RIGHT, TRIM, &, TEXT; EOMONTH, WEEKDAY, NETWORKDAYS có ngày lễ Tết 2025 | B2: demo slide 26, 27 |
| `1_Sessions/B2_Ham_va_KPI/Homework/B2_BTVN_MCI_Mart_T4_2025.xlsx` | Bài tập về nhà bắt buộc, luyện hàm Buổi 2 (6 việc, 25 bước: tra cứu · text/date · logic · SUMIFS/COUNTIFS/AVERAGEIFS + đối soát · thống kê + RANK.EQ · insight): tblSales_T4 (1.919 dòng) cài 2 lỗi — 4 Product_Code dính dấu cách cuối, 3 ô Quantity dạng chữ (lộ ra khi đối soát với `So_lieu_he_thong`); Store, Product; khung `CuaHang`, `KPI` (ô cần viết để trống, nền xanh nhạt), `Insight`; sheet `De_bai` | B2: phát cuối buổi, nộp trước B3 (dựng bằng `build_b2.py --hw-only`) |
| `1_Sessions/B2_Ham_va_KPI/Homework/B2_BTVN_MCI_Mart_T4_2025_Answer.xlsx` | Đáp án: 13 cột thêm vào tblSales_T4 (XLOOKUP, INDEX/MATCH, &, TEXT, WEEKDAY, IF/IFS/AND/OR), `CuaHang` (đối soát = 0, RANK.EQ, thống kê, cảnh báo), `KPI` (3 bảng); `Kiem_tra` (22/22 ✔), `Dap_an_loi` (9 mục), `Insight_mau`. Đã lưu bằng Excel | Chấm bài (chỉ giảng viên / trợ giảng) |
| `1_Sessions/B2_Ham_va_KPI/Handout/B2_Handout.docx` / `.pdf` | Handout tự học B2 (10 mục: hàm bổ sung, PRO TIP Dynamic Arrays, bài về nhà, checklist trước B3); đủ 7 ảnh chụp thật (`Materials/B2/Images/`), không còn khung [CHỤP] | B2: phát sau buổi |
| `1_Sessions/B2_Ham_va_KPI/Handout/B2_Infographic_TomTat.png` | Infographic tóm tắt B2, nguồn `_generator/infographic_b2.html`, số liệu từ `build_b2_meta.json` | B2: phát sau buổi |
| `1_Sessions/B2_Ham_va_KPI/Handout/B2_KPI_Definition_Card.docx` / `.pdf` | Mẫu KPI Definition Card 1 trang (10 trường) | B2: in 3 tờ / học viên; slide 5, 30 |
| `1_Sessions/B3_PivotTable/Practice/B3_MCI_Mart_Q1_2025_Answer.xlsx` | Đáp án B3: cấu trúc đáp án B2 + cột So_don; 6 sheet Pivot (PV_MienThang có khối đối soát GETPIVOTDATA ↔ KPI_SUMIFS, PV_NganhHang % of Column Total, PV_Thang MoM / lũy kế / AOV / GM% bằng Calculated Field, PV_Ngay, PV_Thu, PV_CuaHang); Slicer Store_Code nối 3 Pivot, Timeline Order_Date, 3 PivotChart; ST07_T3_ChiTiet (kết quả Show Details); `Kiem_tra` (14/14 ✔). Đã lưu bằng Excel | B3: chữa bài; **file khởi đầu B4** |
| `1_Sessions/B3_PivotTable/Slide_B3.pptx` | Deck B3 (42 slide) dựng từ `Slide_Script_B3.md`; bản học viên bỏ notes và đáp án quiz. Đủ 24 ảnh chụp thật (`Materials/B3/Images/`) | B3 |
| `1_Sessions/B3_PivotTable/Demo/B3_Demo_Pivot.xlsx` | tblSales Q1 giống file khởi đầu (20 cột), KPI_SUMIFS (doanh thu, số đơn), Product, Store; dựng mọi Pivot trực tiếp theo sheet `Huong_dan` | B3: demo slide 9–29 (bản `_HocVien` phát học viên) |
| `1_Sessions/B3_PivotTable/Demo/B3_Demo_Refresh.xlsx` | Cùng dữ liệu dạng vùng thường (Sales_Vung) và Table (Sales_Table), Pivot dựng sẵn PV_Vung / PV_Table, 10 dòng tháng 4 để dán (Them_dong) | B3: demo slide 12; handout mục 6 (Subtotal) |
| `1_Sessions/B3_PivotTable/Demo/B3_Demo_Loi_Du_lieu.xlsx` | tblSalesLoi: Revenue có 2 ô chữ + 1 ô trống (Pivot mặc định Count, Sum thiếu 974.000), Order_Date có 3 ô ngày dạng chữ (Cannot group that selection) | B3: demo slide 19, 23 |
| `1_Sessions/B3_PivotTable/Homework/B3_BTVN_MCI_Mart_T1_T4_2025.xlsx` | Bài tập về nhà bắt buộc: tblSales4T tháng 1–4/2025 (8.106 dòng) đã làm giàu, cài sẵn 6 ô Quantity tháng 4 dạng chữ; `So_lieu_he_thong` để đối soát; Store; `De_bai` | B3: phát cuối buổi, nộp trước B4 |
| `1_Sessions/B3_PivotTable/Homework/B3_BTVN_MCI_Mart_T1_T4_2025_Answer.xlsx` | Đáp án: 7 Pivot, Slicer Region nối 5 Pivot, 3 PivotChart; `CT_ST07_T3`, `CT_ST07_T4`, `So_sanh` (ST07, AOV, tỷ trọng), `Kiem_tra` 17 chỉ tiêu số liệu, `Huong_dan_cham` đủ Câu 1–7, `Dap_an_loi`, `Insight_mau`. Bổ sung ngày 06/10/2026; chưa thử Refresh lại trong Excel sau lần bổ sung này | Chấm bài (chỉ giảng viên / trợ giảng) |
| `1_Sessions/B3_PivotTable/Handout/B3_Handout.docx` / `.pdf` | Handout tự học B3 (10 mục: Show Values As mở rộng, Calculated Item, Report Filter Pages, Subtotal, PRO TIP, GETPIVOTDATA, bài về nhà, checklist trước B4); đủ 8 ảnh chụp thật (`Materials/B3/Images/`) | B3: phát sau buổi |
| `1_Sessions/B3_PivotTable/Handout/B3_Infographic_TomTat.png` | Infographic tóm tắt B3, nguồn `_generator/infographic_b3.html`, số liệu từ `build_b3_meta.json` | B3: phát sau buổi |
| `1_Sessions/B4_Power_Query/Practice/Data_Sales/Sales_2024.csv` | 22.141 dòng, doanh thu 3.198.430.500; ngày dd/mm/yyyy, giá không có dấu ngăn nghìn, không trùng, không khoảng trắng | B4: nguồn From Folder |
| `1_Sessions/B4_Power_Query/Practice/Data_Sales/Sales_2025-01/02/03.csv` | Có lỗi cài sẵn: giá dạng "19.000" (dấu chấm ngăn nghìn kiểu Việt Nam), ngày dd/mm/yyyy, 25 dòng Store_Code dính khoảng trắng thừa, 1 dòng trùng tuyệt đối mỗi file. Sau khi làm sạch: 2.725 / 1.595 / 1.867 dòng, doanh thu 425.850.000 / 245.996.000 / 269.608.000 (Quý 1: 6.187 dòng, 941.454.000, khớp B2/B3). Thư mục `Data_Sales/` phát cho học viên có **đúng 4 file** (chưa có tháng 4) | B4: query tập `Sales_T1` (file tháng 1), From Folder, Using Locale, Trim, Remove Duplicates |
| `1_Sessions/B4_Power_Query/Practice/New_Month/Sales_2025-04.csv` | File tháng mới, cùng dạng lỗi 3 file trên; 1.920 dòng thô → 1.919 dòng sạch, doanh thu 296.965.000 (khớp đáp án bài về nhà B2) | B4: demo Refresh (thả vào `Data_Sales/` giữa buổi) |
| `1_Sessions/B4_Power_Query/Practice/B4_Lookups.xlsx` | Bảng (Excel Table) Product (41 dòng: 40 sản phẩm + P015 trùng 1 dòng; Merge khi chưa bỏ trùng: 28.328 → 29.408 dòng), Store (12), Customer (1.500) | B4: Remove Duplicates, Merge minh họa, load riêng (Only Create Connection + Data Model) |
| `1_Sessions/B4_Power_Query/Practice/B4_Target_2025.xlsx` | Target dạng cột Tháng 1…12, tiêu đề ở dòng 3, 12 cửa hàng | B4: Unpivot → 144 dòng (Store_Code, Thang, Target, Ngay_Dau_Thang); B5: fact thứ hai |
| `1_Sessions/B4_Power_Query/Slide_Script_B4.md` | Kịch bản 42 slide, 150 phút (bản 1.5, 10/10/2026): tham số `DataFolder` trong bài chính (slide 21), lý lịch 17 bước của query Sales (slide 23), dựng `PV_Refresh` (slide 30), dải dòng chảy ở chân slide 9–32. Dạy trên các file `Practice/` ở trên và một file demo `Demo/B4_Demo_Refresh.xlsx` (slide 23, 30, 31) | B4: kịch bản giảng dạy |
| `1_Sessions/B4_Power_Query/Practice/B4_MCI_Mart_Answer.xlsx` | Đáp án B4, dựng bằng Power Query thật (Excel COM trên Windows, `_generator/build_b4.py`): tham số `DataFolder`; Sales = From Folder `Data_Sales` → Combine, kèm 4 query trợ giúp như trên giao diện (nhóm `Transform File from Data_Sales`; `DataFolder` dùng ở cả Sales và Sample File) (bỏ Source.Name, Trim, Using Locale vi-VN, Remove Duplicates, Revenue/Nam/Thang), load Table `Sales` (sheet `Sales_PQ`) + Data Model, tắt background refresh; Product (bỏ P015 trùng), Store, Customer, Target (Unpivot, Thang số, Ngay_Dau_Thang), Calendar 01/01/2024–31/12/2025 (731 dòng): Only Create Connection + Data Model; Pivot `PV_Refresh` (Nam × Thang: số dòng, doanh thu; lọc Store_Code); `Kiem_tra_B4` (10 dòng). Trạng thái sau khi thả tháng 4: Sales 30.247 dòng, 4.436.849.500. Giữ nguyên mọi sheet đáp án B3. `DataFolder` dùng ở Sales, Sample File, Product, Store, Customer, Target. Mở trên máy khác: Manage Parameters → sửa DataFolder. Dựng lại trên Windows 01/10/2026 (query trợ giúp của Combine, Calendar theo Add Column → Date): `Kiem_tra_B4` 10/10 ✔ | B4: chữa bài; **file khởi đầu B5** |
| `1_Sessions/B4_Power_Query/Practice/B4_Checklist_ThucHanh1.docx` / `.pdf` | Checklist Thực hành 1 có ảnh, dựng bằng `_generator/build_checklist_b4.py` (PDF xuất bằng Word): 25 bước trên `B4_<HoTen>.xlsx`, từ Save As file khởi đầu (slide 3) tới đối soát sau Refresh tháng 4 (slide 32); bước 10–17 theo phiếu lý lịch 17 Applied Steps của query Sales (slide 23); số tự kiểm từ `build_b4_meta.json`; khung đầu trang chỉ cách dùng file mốc `Demo/B4_Demo_Refresh_HocVien.xlsx`. Ảnh: 9 ảnh deck + 17 ảnh `C…` trong `Materials/B4/Images/`, đủ, không còn khung [CHỤP]. Bản trên đĩa dựng 10/10/2026 (25 bước, tên file `B4_<HoTen>.xlsx`, có `DataFolder`) | B4: slide 31–32 (dò ngược khi số lệch) |
| `1_Sessions/B4_Power_Query/Demo/B4_Demo_Refresh.xlsx` (+ `_HocVien`) | File demo, dựng bằng `build_b4.py --demo` (Windows, Power Query thật): bản sao đáp án B3 + đủ query như đáp án B4 (tham số `DataFolder`, Sales 17 bước, 5 bảng Connection Only + Data Model), ở trạng thái **chưa có tháng 4**: `PV_Refresh` 28.328 dòng · 4.139.884.500. Sheet `Huong_dan` (bảng 5 cột # · Bước · Yêu cầu · Kết quả kỳ vọng · Tự kiểm tra nhanh, dựng 17/11/2026 + bảng tự kiểm "Chưa có tháng 4" / "Đã có tháng 4"): bản giảng viên mở ở `PV_Refresh`, `Huong_dan` để cuối; bản `_HocVien` mở ở `Huong_dan`, tiêu đề "VÍ DỤ". Thả `Practice/New_Month/Sales_2025-04.csv` vào `Data_Sales` + Refresh All → 30.247 · 4.436.849.500. Bản `_HocVien` đồng thời là **file mốc** (thay `Practice/B4_MCI_Mart_Moc_ThucHanh.xlsx`, đã bỏ): học viên có file lỗi hoặc chưa làm kịp tới slide 30 Save As thành `B4_<HoTen>.xlsx`, làm nhóm 1 (Chuẩn bị file) của `Huong_dan` rồi làm Thực hành 1. Dựng 10/10/2026 (28.328 · 4.139.884.500, Data_Sales đúng 4 file); ảnh S23, S30 chưa chụp | B4: demo slide 23, 30, 31; ảnh S23, S30; file mốc (slide 31) |
| `1_Sessions/B4_Power_Query/Slide_B4.pptx` | Deck B4 dựng từ `Slide_Script_B4.md` bằng `_generator/build_slides_b4.py`. | B4 |
| `1_Sessions/B4_Power_Query/Homework/B4_BTVN_Du_lieu/` | `Cua_hang/`: 12 CSV tháng 4/2025, mỗi cửa hàng một file (`ST01_2025-04.csv`…), không có cột Store_Code (nằm trong tên file); cài sẵn 12 dòng "Tổng cộng" cuối file, 8 Product_Code sai dạng (4 viết thường, 4 dính dấu cách), 3 dòng trùng; ngày dd/mm/yyyy, giá "19.000". File ST07 chỉ có ngày 1–15; `Bo_sung/ST07_2025-04_phan2.csv` chứa ngày 16–30 (61 dòng, 8.611.000) — phát hiện qua đối soát | B4: bài tập về nhà (phát cả thư mục) |
| `1_Sessions/B4_Power_Query/Homework/B4_BTVN_MCI_Mart_T4_2025.xlsx` | Đề bài tập về nhà bắt buộc: `De_bai` (7 việc), `So_lieu_he_thong` (12 cửa hàng: số dòng, Quantity, doanh thu), `Product` (40 dòng, Table), `Target_2025` (dạng cột tháng), `Insight` | B4: phát cuối buổi, nộp trước B5 |
| `1_Sessions/B4_Power_Query/Homework/B4_BTVN_MCI_Mart_T4_2025_Answer.xlsx` | Đáp án: bảng kết quả của các query (`Sales_T4` 1.919 dòng, 296.965.000; `KetQua_T4` % đạt target theo cửa hàng — ST07 54,3% khi thiếu file, 97,4% khi đủ; cả chuỗi 103,1%), `Dap_an_M` (mã M), `Kiem_tra` (11/11 ✔), `Dap_an_loi`, `Insight_mau`. Đã lưu bằng Excel | Chấm bài (chỉ giảng viên / trợ giảng) |
| `1_Sessions/B4_Power_Query/Handout/B4_Handout.docx` / `.pdf` | Handout tự học B4 (11 mục: Locale, đối soát trong Power Query, Index Column, công cụ cột số, Pivot Column / Transpose, quản lý query, Source.Name và Transform Sample File, tham số `DataFolder` (nhắc lại slide 21) / PRO TIP Rolling Calendar, Formula.Firewall và privacy levels, bài về nhà, checklist trước B5); đủ 9 ảnh chụp thật (`Materials/B4/Images/`) | B4: phát sau buổi |
| `1_Sessions/B4_Power_Query/Handout/B4_Infographic_TomTat.png` | Infographic tóm tắt B4, nguồn `_generator/infographic_b4.html`, số liệu từ `build_b4_meta.json` | B4: phát sau buổi |
| `1_Sessions/B5_Data_Model_DAX/Slide_Script_B5.md` | Kịch bản 39 slide, 150 phút (bản nháp 1.0, chờ duyệt; cập nhật 03/10/2026); dạy trên file demo `Demo/B5_Demo_Model.xlsx`, `Demo/B5_Demo_DAX.xlsx` (theo mẫu B3, dựng 02/10/2026 bằng `build_b5_demos.py`) và file khởi đầu `B4_MCI_Mart_Answer.xlsx`. Số liệu từ `_generator/build_b5_meta.py` → `build_b5_meta.json`, đối soát 64/64 ô với `KPI_SUMIFS`. Deck `Slide_B5.pptx` (+ `_HocVien`) dựng bằng `_generator/build_slides_b5.py`, 19/19 ảnh đã chèn, không còn khung [CHỤP]. Đáp án `Practice/B5_MCI_Mart_Answer.xlsx` (dựng 02/10/2026, 24/24 ✔) và infographic đã dựng; bài tập về nhà (đề + đáp án), Demo và handout (`Handout/B5_Handout.docx` / `.pdf`, 8 trang, 9 mục, 5 ảnh, dựng bằng `_generator/build_docs_b5.py`, PDF xuất bằng Word 03/10/2026) đã dựng | B5: kịch bản giảng dạy |
| `1_Sessions/B5_Data_Model_DAX/Demo/B5_Demo_Model.xlsx` (+ `_HocVien`) | Data Model 6 bảng (Sales 30.247 · Product 40 · Store 12 · Customer 1.500 · Target 144 · Calendar 731), 0 relationship, 0 measure; sheet Sales, Product, Store, KPI_SUMIFS, Sales_PQ, Huong_dan (bảng 5 cột). Dựng bằng `build_b5_demos.py` (chỉ Windows) | B5: demo slide 5–12 (Diagram View, relationship, Target lặp) |
| `1_Sessions/B5_Data_Model_DAX/Demo/B5_Demo_DAX.xlsx` (+ `_HocVien`) | Cùng 6 bảng, 6 relationship, 0 measure, chưa cột COGS, chưa Mark as Date Table; sheet Huong_dan bảng 5 cột (31 dòng: 7 nhóm, 24 bước) | B5: demo slide 15–30 (calculated column, measure, CALCULATE, Target, YTD/YoY) |
| `1_Sessions/B5_Data_Model_DAX/Homework/B5_BTVN_MCI_Mart_KPI_T1_T4_2025.xlsx` | Bài tập về nhà bắt buộc: Data Model của "phòng Kinh doanh" (Target chưa nối Calendar, 6 measure KD sai định nghĩa), BaoCao_KinhDoanh T1–T4/2025 lấy tháng từ Sales[Thang], So_lieu_Tai_chinh, De_bai, mẫu Nhat_ky_doi_soat / KPI_Dictionary / Brief_Insight. 4 lỗi cài sẵn (C3, C4; D2) | B5: dựng bằng `build_b5_homework.py` (chỉ Windows) |
| `1_Sessions/B5_Data_Model_DAX/Homework/B5_BTVN_MCI_Mart_KPI_T1_T4_2025_Answer.xlsx` | Đáp án: 6 relationship, 17 measure (14 của lớp + 3 like-for-like), BaoCao_KinhDoanh / BaoCao_LFL dựng lại, Kiem_tra 24/24 ✔, Dap_an_loi, Insight_mau. Chỉ giảng viên / trợ giảng | B5: chấm bài (agent `homework-grader`) |
| `1_Sessions/B6_Dashboard/Slide_Script_B6.md` | Kịch bản 41 slide, 150 phút (bản 1.2, 17/10/2026; file xuất phát B5 Answer, 29/10/2026 bỏ Template). Dạy trên file khởi đầu `B5_MCI_Mart_Answer.xlsx` (dashboard dựng ngay trong file; chạy được nguyên trạng) và 3 file demo đã dựng 03/10/2026 bằng `build_b6_demos.py` (Mac, không cần Data Model): `Demo/B6_Demo_DashboardXau.xlsx`, `B6_Demo_Chart.xlsx`, `B6_Demo_DuBao.xlsx` (+ `_HocVien`, sheet Huong_dan; đã mở bằng Excel kiểm số). Số liệu từ `_generator/build_b6_meta.py` → `build_b6_meta.json`. Deck `Slide_B6.pptx` (+ `_HocVien`) dựng bằng `_generator/build_slides_b6.py`, đủ 16 ảnh. Handout `Handout/B6_Handout.docx` (PDF hiện hành 13 trang, dựng bằng `_generator/build_docs_b6.py`, đủ 7 ảnh H01–H07 (không còn khung [CHỤP]), PDF xuất bằng Word) và infographic `Handout/B6_Infographic_TomTat.png` (nguồn `_generator/infographic_b6.html`) đã dựng 04/10/2026. Practice và Homework đã dựng 04/10/2026 (hai dòng ngay dưới) | B6: kịch bản giảng dạy |
| `1_Sessions/B6_Dashboard/Practice/B6_MCI_Mart_Dashboard_Answer.xlsx` | Đáp án B6: file khởi đầu (đáp án B5) + `Dashboard` (6 thẻ KPI bằng CUBEVALUE, RAG ✔ ▲ ✘ có nhãn chữ, Slicer Tháng nối mọi Pivot), `Data_Dash`, `Cai_dat`, `Brief`, `Du_bao` (ETS, kiểm chứng ngược −5,7%), `Kiem_tra_B6` 35/35 ✔. Dựng bằng macro VBA (`gen_b6_vba.py`) trong Excel Windows | B6: phát cho học viên chưa kịp; chấm chéo  Sheet `Dashboard` đã Protect Sheet (không mật khẩu; Slicer mở khóa, cho dùng PivotTable); hoàn thiện bằng `_generator/vba/B6Polish.bas`. |
| `1_Sessions/B6_Dashboard/Homework/B6_BTVN_MCI_Mart_Dashboard_Marketing.xlsx` | Đề bài về nhà bắt buộc: `De_bai`, `Dashboard_Cu` (5 lỗi cài sẵn: 713 cộng tay, thẻ không target/RAG, pie 3D + trục cắt khúc, Slicer nối một Pivot, câu hỏi dạng chủ đề), `Brief` / `Nhat_ky_doi_soat` / `Insight` mẫu rỗng. Sửa 20/10/2026: bỏ lời giải khỏi `De_bai!A15`, sửa 6.187 công thức `Sales[Pct_Share]`; không còn ô lỗi cached. Model/PQ/Pivot/Slicer giữ nguyên từng byte | B6: phát cuối buổi, nộp trước B7 |
| `1_Sessions/B6_Dashboard/Homework/B6_BTVN_MCI_Mart_Dashboard_Marketing_Answer.xlsx` | Đáp án: `Dashboard` làm lại (Slicer Tháng điều khiển 3 thẻ + 3 biểu đồ), `Brief`, `Nhat_ky_doi_soat`, `Insight_mau` điền sẵn, `Cai_dat` (ngưỡng RAG 100% · 90% theo KPI Dictionary), `Data_Dash`, `Kiem_tra` 10/10 ✔. Sửa 20/10/2026 cùng file đề; nguồn VBA đã đồng bộ ngưỡng 90% | Chấm bài (chỉ giảng viên / trợ giảng)  Sheet `Dashboard` đã Protect Sheet (không mật khẩu; Slicer mở khóa, cho dùng PivotTable); hoàn thiện bằng `_generator/vba/B6Polish.bas`. |
| `1_Sessions/B7_Capstone/Du_lieu_Capstone/` | Dataset capstone **Hạt Việt Coffee** (công ty khác với MCI Mart): `Sales/Sales_2024.csv` + `Sales_2025-01…11.csv` (110.028 dòng, doanh thu 5.733.508.000 VND), `HatViet_Lookups.xlsx` (tblProduct, tblBranch, tblChannel, tblCustomer), `HatViet_Target_2025.xlsx` (target theo chi nhánh × tháng, tổng 3.167.400.000, khác grain với Sales). Lỗi dữ liệu cài sẵn và 4 câu chuyện ẩn; sinh bằng `_generator/gen_capstone.py` (seed 2026), số liệu đối soát ở `build_capstone_meta.json` | B7: phát cuối B6 |
| `1_Sessions/B7_Capstone/Brief/Capstone_Brief_HatViet.docx` | Brief học viên (thư khách hàng cố ý mơ hồ, sản phẩm phải nộp, lịch B7, quy tắc, mô tả cột, thuật ngữ, số tự đối chiếu, rubric Student-Friendly, checklist). Dựng bằng `_generator/build_brief_b7.py`; bản sửa 20/10/2026 bổ sung Net GM %, Revenue YoY %, Revenue LFL YoY %, logic trợ giúp và đối soát tháng 1; PDF 6 trang xuất bằng LibreOffice dự phòng do Word bị kẹt quyền truy cập, đã kiểm từng trang. Nội dung ngày 18/10/2026: việc làm ở nhà (đổi tên file, đổi `DataFolder`, dựng Data Model theo `Huong_dan`, tự kiểm `Kiem_tra_KhoiDau`), "4–5 câu hỏi", giới thiệu file khởi đầu, không còn nhắc `Rubric_B7_Capstone.md` (học viên chỉ có bản Student-Friendly trong brief). **Brief và file khởi đầu phải phát lại cuối B6** (học viên đã nhận bản cũ) | B7: phát cuối B6 |
| `1_Sessions/B7_Capstone/B7_KhoiDau_HatViet.xlsx` (bản học viên) | **File khởi đầu**, phát cuối B6 cùng brief: tham số `DataFolder`, query `Sales` (7 bước làm sạch; cùng `tblProduct`, `Target` là 9 bước trong phiếu lý lịch Slide 14), lookup, `Target_2025`, `Calendar` đã nạp vào Data Model; **chưa có quan hệ và measure** (học viên dựng ở nhà). Sheet `Huong_dan`, `Kiem_tra_KhoiDau` (15 dòng), `Doi_soat`. Dựng bằng `_generator/build_b7_khoidau.py --hoc-vien` (CHỈ WINDOWS, Excel COM) | B7: phát cuối B6 |
| `1_Sessions/B7_Capstone/GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` | Như file khởi đầu nhưng **đủ 7 quan hệ và 6 measure cơ sở** (`Kiem_tra_KhoiDau` 15/15 ✔). Đưa cho bạn chưa dựng xong ở nhà (điểm C3 ghi là đề xuất, chờ giảng viên chốt); ảnh S14b, H02 chụp trên file này. Dựng bằng `build_b7_khoidau.py` (không có `--hoc-vien`, CHỈ WINDOWS) | B7: chặng 0 |
| `1_Sessions/B7_Capstone/GiangVien/B7_Mau_GiangVien.xlsx` | Bản mẫu giảng viên (Brief, KPI_Cards, Pivot_Target, Dashboard, Insight, Doi_soat, Kiem_tra_Mau). **Đã có**, bảng tự kiểm lưu 38/38 ✔; dựng bằng `_generator/build_b7_mau.py` (CHỈ WINDOWS). Giữ riêng cho giảng viên sửa bài sau nộp; ảnh Dashboard không dùng trước khi học viên làm bài | B7: sửa bài |
| `1_Sessions/B7_Capstone/Slide_B7.pptx` | Deck 31 slide (`_generator/build_slides_b7.py`); đã dựng lại 20/10/2026: slide 17 thay ảnh dashboard có lời giải bằng sơ đồ khái niệm; chỉ một deck (không có `_HocVien`), có notes và lời giải (shape `Answer …` hiện khi bấm ở slide 8–12, 21, 25, 26) | B7: chiếu trên lớp; **không phát `.pptx` trước buổi** |
| `1_Sessions/B7_Capstone/Handout/B7_Handout.docx` (+ `.pdf`) và `B7_Infographic_TomTat.png` | Handout đã dựng lại 20/10/2026, PDF 9 trang (ba chuỗi xương sống, 3 điều cần nhớ B1–B6, thang 5 tầng, file khởi đầu và việc dựng Data Model ở nhà, phiếu lý lịch các query `Sales`, `tblProduct`, `Target` (9 bước), bài kiểm tra Refresh, 6 tiêu chí + rubric Student-Friendly, nhận xét và nộp lại, lộ trình) dựng bằng `_generator/build_docs_b7.py`, đủ 4 ảnh H01–H04, không còn khung [CHỤP] (danh sách ở `Materials/B7/Images/_DANH_SACH_ANH.md`); infographic nguồn `_generator/infographic_b7.html`; số liệu từ `_generator/build_b7_meta.py` → `build_b7_meta.json`. Đã sửa N1 và C-1–C-6, dựng lại và rà phạm vi sửa ngày 20/10/2026. PDF handout xuất bằng LibreOffice dự phòng do Word bị kẹt quyền truy cập; đã kiểm bố cục cả 9 trang. **Infographic in bốn câu chuyện ẩn nên chỉ phát sau Buổi 7**, không phát cùng brief hay trước phần làm bài | B7: phát sau buổi (infographic phát riêng) |
| `1_Sessions/B7_Capstone/GiangVien/` | Chỉ dành giảng viên: `New_Month/Sales_2025-12.csv` (6.099 dòng, 338.081.500 VND, dùng cho bài kiểm tra Refresh C2; sau khi thêm là 116.127 dòng) và `Dap_an_Capstone_HatViet.xlsx` (đáp án 4 câu chuyện) | B7: chấm bài |
| `2_Dataset/_generator/` | Mã sinh dữ liệu và dựng file (Python) | Tái tạo hoặc chỉnh dataset |

## Từ điển dữ liệu

**Sales** (grain: 1 dòng = 1 sản phẩm trong 1 đơn hàng):

| Cột | Mô tả |
|---|---|
| `Order_ID` | Mã đơn, dạng `HDyymm-nnnnn` |
| `Line_No` | Số thứ tự dòng trong đơn |
| `Order_Date` | Ngày bán |
| `Store_Code` | Mã cửa hàng |
| `Customer_ID` | Mã khách hàng |
| `Product_Code` | Mã sản phẩm |
| `Quantity` | Số lượng |
| `Unit_Price` | Giá bán thực tế tại thời điểm giao dịch; giá 2024 thấp hơn 2025 khoảng 4% |

File B1 có thêm `Region` và `Product_Name` (dạng báo cáo phẳng). File CSV ở B4 không có hai cột này; đó là dạng chuẩn hóa để dùng ở B5.

**Các bảng khác:**

| Bảng | Các cột |
|---|---|
| Product | `Product_Code`, `Product_Name`, `Category` (6 ngành), `Unit_Price` (niêm yết 2025), `Unit_Cost` |
| Store | `Store_Code`, `Store_Name`, `City`, `Region` (Bắc/Trung/Nam), `Store_Type` (Mall/Street), `Open_Date` |
| Customer | `Customer_ID`, `Full_Name`, `Gender`, `Birth_Year`, `Segment` (Thường/Thân thiết/VIP), `Join_Date`, `Home_Store_Code` |
| Target_2025 | `Store_Code`, `Store_Name`, 12 cột tháng. Giá trị = doanh thu cùng tháng 2024 × 110%, làm tròn triệu. ST12 dùng trung bình T9–T12/2024. |

## Số liệu tham chiếu

| Tháng | Doanh thu (VNĐ) | Số đơn | Target |
|---|---|---|---|
| 01/2025 | 425.850.000 | 1.398 | 353.000.000 |
| 02/2025 | 245.996.000 | 823 | 298.000.000 |
| 03/2025 | 269.608.000 | 923 | 285.000.000 |
| 04/2025 | 296.965.000 | 966 | 288.000.000 |

**Quý 1/2025:** 6.187 dòng · 3.144 đơn · doanh thu 941.454.000 · AOV khoảng 299.000.

| Miền | Doanh thu Quý 1/2025 |
|---|---|
| Bắc | 323.978.000 |
| Trung | 189.813.000 |
| Nam | 427.663.000 |

## "Câu chuyện" cài sẵn trong dữ liệu (để khai thác insight ở B3–B7)

1. **Tết:** doanh thu tăng khoảng 3 tuần trước Tết (29/01/2025; 10/02/2024) và giảm sâu trong kỳ nghỉ. Bánh kẹo tăng tỷ trọng (50,8% doanh thu 20 ngày trước Tết 2025, so với 27,9% ngày thường); Đồ uống bán gấp khoảng 1,8 lần mỗi ngày nhưng tỷ trọng gần như không đổi (11,7% so với 11,5%).
2. **ST07 Nha Trang** cải tạo từ 10 đến 31/03/2025: tháng 3 chỉ đạt khoảng 45% target.
3. **ST12 Biên Hòa** khai trương 01/06/2024 và tăng dần trong 3 tháng đầu. Không có dữ liệu cùng kỳ cho T1–T5, nên YoY trống.
4. **Target lệch mùa Tết:** target lập theo cùng tháng 2024, nên T1/2025 vượt target (~121%) và T2/2025 hụt (~83%).
5. **Biên lợi nhuận gộp** 2025 (khoảng 33–35%) cao hơn 2024 (khoảng 31%), do giá bán tăng trong khi dataset dùng một bảng giá vốn duy nhất (giả định của dataset).
6. **Cuối tuần** doanh thu cao hơn khoảng 25%.

## Tái tạo dữ liệu

Chạy trong thư mục `2_Dataset/`. Các script ghi thẳng file vào đúng thư mục buổi ở trên.

```bash
python3 -m venv venv && venv/bin/pip install openpyxl pandas numpy python-docx python-pptx
venv/bin/python _generator/gen_dataset.py     # sinh dữ liệu (thư mục build/ cạnh script)
venv/bin/python _generator/build_files.py     # dựng các file .xlsx / .csv
venv/bin/python _generator/build_docs.py      # dựng handout và checklist .docx
venv/bin/python _generator/build_demos.py     # dựng file demo, bản giảng viên + bản _HocVien (đọc file Answer/Dirty/Master đã có)
venv/bin/python _generator/build_homework.py  # dựng bài tập về nhà: đề + đáp án (đọc MCI_Mart_Master.xlsx)
venv/bin/python _generator/build_b1_bai_nhanh.py # Practice/B1_Bai_Nhanh.xlsx + _Answer (đọc file Answer, Dirty B1 và MCI_Mart_Master.xlsx)
python3 _generator/build_slides_b1.py             # Slide_B1.pptx (45 slide, khuôn Materials/Design/MCI_Deck_Khuon.pptx, notes từ Slide_Script_B1.md; cần python-pptx); in ra các khung [CHỤP] còn thiếu ảnh
python3 _generator/build_infographic.py B1   # infographic_b<n>.html → Handout/B<n>_Infographic_TomTat.png (Chrome headless, không cần venv); mỗi buổi một file. Con số viết `{{khóa|n}}` / `{{khóa|pct}}` được điền từ `build_b<n>_meta.json`
# Buổi 2 (đọc MCI_Mart_Master.xlsx và file Answer B1, không cần build/)
venv/bin/python _generator/build_b2.py            # Practice (Answer, Product trùng khóa), Demo (+ _HocVien), Homework; số liệu in ra và lưu build_b2_meta.json
venv/bin/python _generator/build_b2.py --de-only  # chỉ ghi lại file đề B2_BTVN_MCI_Mart_T4_2025.xlsx (sửa chữ sheet De_bai), không đè Practice, Demo, _Answer
venv/bin/python _generator/build_slides_b2.py     # Slide_B2.pptx: khuôn Materials/Design/MCI_Deck_Khuon.pptx, notes lấy nguyên văn từ Slide_Script_B2.md (cần python-pptx)
venv/bin/python _generator/build_docs_b2.py       # B2_Handout.docx, B2_KPI_Definition_Card.docx
# Buổi 3 (đọc MCI_Mart_Master.xlsx và file Answer B1; cần Microsoft Excel trên Mac hoặc Windows để bước lưu lại chạy được)
# Phần bổ sung Homework dùng Artifact Tool trong runtime Codex. Nếu runtime không ở đường dẫn mặc định,
# đặt MCI_ARTIFACT_NODE (file thực thi Node) và MCI_ARTIFACT_MODULES (thư mục node_modules của runtime).
venv/bin/python _generator/build_b3.py            # Practice, Demo (+ _HocVien), Homework; Pivot/Slicer/Timeline/PivotChart ghi bằng pivot_xml.py,
                                                  # rồi tự mở từng file bằng Excel (Mac: AppleScript; Windows: COM qua PowerShell), Refresh All, lưu,
                                                  # và kiểm tra sheet Kiem_tra; số liệu lưu build_b3_meta.json. Đường dẫn tự lấy theo vị trí script.
                                                  # Windows, từ thư mục MCI Excel: python 2_Dataset\_generator\build_b3.py (đóng các file B3 đang mở trước khi chạy)
venv/bin/python _generator/complete_b3_homework.py # Chỉ bổ sung/sửa Homework B3; không dựng Practice/Demo; sao lưu vào Homework/_backup/.
venv/bin/python _generator/build_slides_b3.py     # Slide_B3.pptx (cần python-pptx)
venv/bin/python _generator/build_docs_b3.py       # B3_Handout.docx
python3 _generator/build_infographic.py B3
# Buổi 4 (đọc các file Practice/ của B4; không cần build/)
venv/bin/python _generator/build_b4_homework.py   # số liệu build_b4_meta.json + bài tập về nhà (thư mục CSV, đề, đáp án); tự mở đề và đáp án bằng Excel để lưu giá trị,
                                                  # kiểm tra Kiem_tra 11/11 ✔ (--no-excel để bỏ bước này). Chạy được trên Mac và Windows
python 2_Dataset\_generator\build_b4.py          # CHỈ WINDOWS, từ thư mục MCI Excel: Practice/B4_MCI_Mart_Answer.xlsx với Power Query thật (Excel qua COM,
                                                  # powerquery_com.py); chép tạm file tháng 4 vào Data_Sales rồi xóa lại; Kiem_tra_B4 phải 10/10 ✔. --print-m: chỉ in mã M
python 2_Dataset\_generator\build_b4.py --demo   # CHỈ WINDOWS: Demo/B4_Demo_Refresh.xlsx + _HocVien (chưa có tháng 4; Data_Sales phải đúng 4 file);
                                                  # bảng tự kiểm ở Huong_dan phải toàn "Chưa có tháng 4". Mở bằng Excel thử thả tháng 4 + Refresh All, rồi dọn lại.
                                                  # Bản _HocVien là file mốc của slide 31. --moc: tên gọi khác của --demo (file mốc riêng đã bỏ)
venv/bin/python _generator/build_slides_b4.py     # Slide_B4.pptx (cần python-pptx)
venv/bin/python _generator/build_docs_b4.py       # B4_Handout.docx (rồi xuất PDF bằng Word)
venv/bin/python _generator/build_checklist_b4.py  # Practice/B4_Checklist_ThucHanh1.docx (rồi xuất PDF bằng Word); in các khung [CHỤP] còn thiếu
python3 _generator/build_infographic.py B4
# Buổi 5 (đọc file khởi đầu B4_MCI_Mart_Answer.xlsx: sheet Sales_PQ, KPI_SUMIFS; B4_Lookups.xlsx, B4_Target_2025.xlsx; đối chiếu MCI_Mart_Master.xlsx)
/Users/leopham/anaconda3/bin/python _generator/build_b5_meta.py   # chỉ tính số liệu → build_b5_meta.json (measure tính lại bằng pandas, đối soát 64 ô KPI_SUMIFS); không ghi file nào trong thư mục buổi
                                                  # Windows: python 2_Dataset\_generator\build_b5_meta.py. Đáp án có Data Model: build_b5.py, chỉ chạy được trên Windows
python 2_Dataset\_generator\build_b5.py           # CHỈ WINDOWS, từ thư mục MCI Excel: Practice/B5_MCI_Mart_Answer.xlsx từ đáp án B4 — 6 relationship, 14 measure,
                                                  # 7 Pivot From Data Model, DoiSoat_B2 (CUBEVALUE), KPI_Dictionary, Kiem_tra_B5 (24 dòng) qua datamodel_com.py. Không Refresh query.
                                                  # Sau đó làm tay Mark as Date Table + Hide from Client Tools, rồi --check. --print-ps: chỉ in mã PowerShell
python 2_Dataset\_generator\build_b5_demos.py     # CHỈ WINDOWS: Demo/B5_Demo_Model.xlsx, B5_Demo_DAX.xlsx (+ _HocVien), sheet Huong_dan (~2 phút); --check in bảng/relationship/measure/sheet
python 2_Dataset\_generator\build_b5_homework.py  # CHỈ WINDOWS: Homework/ đề + _Answer (~2 phút), Kiem_tra 24/24; cần B5_MCI_Mart_Answer.xlsx đã dựng. Đóng B4/B5 Answer trong Excel trước khi chạy
python3 _generator/build_slides_b5.py             # Slide_B5.pptx (cần python-pptx); in ra các khung [CHỤP] còn thiếu ảnh
python3 _generator/build_docs_b5.py                # Handout/B5_Handout.docx (cần python-docx); PDF xuất bằng Word
# Buổi 6 (đọc cùng nguồn B5: B4_MCI_Mart_Answer.xlsx + lookup + target B4, đối chiếu build_b5_meta.json)
/Users/leopham/anaconda3/bin/python _generator/build_b6_meta.py   # chỉ tính số liệu → build_b6_meta.json (KPI card, RAG, waterfall, Top 5, phân phối, scatter, Trendline; ETS ước lượng bằng statsmodels — phải đo lại trên Excel)
/Users/leopham/anaconda3/bin/python _generator/build_b6_demos.py   # Demo/B6_Demo_*.xlsx (+ _HocVien); Mac, openpyxl; nạp dữ liệu qua b6_data.py; sau khi dựng mở bằng Excel kiểm số
python3 _generator/build_slides_b6.py              # Slide_B6.pptx (cần python-pptx); in ra các khung [CHỤP] còn thiếu ảnh
python3 _generator/build_docs_b6.py                # Handout/B6_Handout.docx (python-docx); ảnh Materials/B6/Images/H<nn>_*.png tự chèn, thiếu thì để khung [CHỤP]; PDF xuất bằng Word
python3 _generator/build_infographic.py B6         # infographic_b6.html → Handout/B6_Infographic_TomTat.png
python3 _generator/gen_b6_vba.py B6Build           # vba/B6Build.bas (đọc build_b6_meta.json; ASCII, tiếng Việt qua ChrW). CHỈ WINDOWS: mở B5_MCI_Mart_Answer.xlsx, Save As Practice/B6_MCI_Mart_Dashboard_Answer.xlsx, nhập .bas vào một workbook trống khác (VBE, Ctrl+M), chạy B6Build.RunAll từ Immediate; nhật ký %TEMP%\b6_build_log.txt
python3 _generator/gen_b6_hw_vba.py B6HW1          # vba/B6HW1.bas (từ b6hw_template.bas.txt). CHỈ WINDOWS: Save As B5 Answer thành Homework/…Marketing.xlsx rồi chạy B6HW1.BuildDe; Save As …_Marketing_Answer.xlsx rồi chạy B6HW1.BuildAnswer; nhật ký %TEMP%\b6_hw_log.txt
python _generator/repair_b6_homework.py            # Sửa đề và đáp án B6 hiện có, sao lưu trước khi ghi: requirements 5 cột theo B5, bỏ lời giải ở De_bai!A15, sửa công thức tblSales[Pct_Share] và kiểm tra RAG 90%; giữ Data Model/Pivot/Slicer. Thêm --check để chỉ kiểm, không ghi file. Chạy từ 2_Dataset.
python _generator/rewrite_debai_buoc.py B4 B5 B6   # CHỈ WINDOWS (Excel + pywin32): chia bảng yêu cầu ở De_bai của đề B4, B5, B6 thành bước nhỏ 1.1, 1.2… (mỗi bước một dòng, như đề B2); chạy SAU khi dựng lại đề (build_b4_homework.py, build_b5_homework.py, repair_b6_homework.py), đóng file trong Excel trước; --dry để chỉ kiểm. Sau bước này `repair_b6_homework.py --check` không còn khớp bố cục De_bai của đề B6.
# Capstone B7 (độc lập với MCI Mart; seed cố định, chạy lại ra đúng số)
python3 _generator/gen_capstone.py                 # Du_lieu_Capstone/ (Sales CSV, Lookups, Target), GiangVien/New_Month, GiangVien/Dap_an_Capstone_HatViet.xlsx, build_capstone_meta.json
python3 _generator/build_brief_b7.py               # Brief/Capstone_Brief_HatViet.docx (đọc rubric Student-Friendly từ Rubric_B7_Capstone.md và số đối chiếu từ meta); PDF xuất bằng Word
python _generator/build_b7_khoidau.py --hoc-vien   # CHỈ WINDOWS: B7_KhoiDau_HatViet.xlsx (bản học viên, chưa quan hệ/measure); bỏ --hoc-vien thì ra GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx (đủ mô hình)
python _generator/build_b7_mau.py                  # CHỈ WINDOWS: dựng bản mẫu giảng viên từ file đã có mô hình; sao lưu trước khi dựng lại
python3 _generator/build_b7_meta.py                # gộp build_capstone_meta.json + build_b7_khoidau_meta.json + tỷ lệ tháng 1 → build_b7_meta.json (handout và infographic đọc file này)
python3 _generator/build_docs_b7.py                # Handout/B7_Handout.docx (python-docx); bảng 3 điều cần nhớ, phiếu lý lịch, lộ trình đọc từ Slide_Script_B7.md, rubric từ Rubric_B7_Capstone.md; ảnh Materials/B7/Images/H<nn>_*.png tự chèn, thiếu thì khung [CHỤP]; PDF xuất bằng Word
python3 _generator/build_infographic.py B7         # infographic_b7.html → Handout/B7_Infographic_TomTat.png
```

Sau khi dựng lại, mở `B1_MCI_Mart_Q1_2025_Answer.xlsx` bằng Excel và lưu lại một lần, để các ô công thức có sẵn giá trị khi xem trước. Với B2 làm như vậy cho `B2_MCI_Mart_Q1_2025_Answer.xlsx` và `B2_BTVN_MCI_Mart_T4_2025_Answer.xlsx`. Buổi 3 không cần bước này: `build_b3.py` tự mở và lưu từng file bằng Excel. Lý do: openpyxl không tạo được PivotTable, nên `pivot_xml.py` chỉ ghi phần khai báo (cache rỗng, refresh khi mở) và Excel dựng lại Pivot khi mở file; file được chép vào thư mục sandbox của Excel (`~/Library/Containers/com.microsoft.Excel/Data/Documents`) rồi mới mở, tránh Excel lấy bản cũ trên OneDrive. Bản PDF của handout xuất bằng Microsoft Word (Save As PDF).

## Nhận xét bài tập về nhà (PDF + khung ảnh)

`python 2_Dataset/_generator/build_nhanxet_pdf.py [B1 B2 ...]` (Windows, cần Edge) dựng `Homework/Cham_bai/<Tên>/<Tên>_NhanXet.pdf` từ file `.md` và ghi `Homework/Cham_bai/_DANH_SACH_ANH_NX.md`. Ảnh lưu vào `Cham_bai/<Tên>/Images/` đúng tên trong khung `[CHỤP]` của file `.md`, rồi chạy lại script để ảnh tự vào PDF.

### Lượt sửa homework B6 ngày 20/10/2026

Đã sửa file đề và đáp án bằng `repair_b6_homework.py`; kiểm bằng `repair_b6_homework.py --check`. Bản sao trước sửa từng ở `1_Sessions/B6_Dashboard/Homework/_backup/repair_20261020_125223_494492/` (thư mục đã xóa). Handout PDF lượt này xuất bằng LibreOffice dự phòng vì hệ điều hành chặn truy cập thư mục của Word; đã kiểm bố cục từng trang. Không chạy Refresh hoặc thử Slicer trực tiếp trên Excel Windows trong lượt sửa.

Phần requirements trong `De_bai!A5:E9` đã theo mẫu homework B5: `#` · `Việc cần làm` · `Yêu cầu` · `Kết quả kỳ vọng` · `Tự kiểm tra nhanh`. Giữ bốn nhiệm vụ của B6; đồng bộ file đề, đáp án, nguồn VBA và bản VBA sinh ra. Bản sao trước lượt đổi bảng từng nằm ở `1_Sessions/B6_Dashboard/Homework/_backup/repair_20261020_131805_346285/` (thư mục đã xóa).

### Sửa `=@IFS` ở cột Phan_khuc B2–B6 ngày 07/12/2026

- **Gốc lỗi:** `build_b2.py` và `build_b3.py` ghi `_xlfn.IFS(...)` bằng openpyxl theo kiểu công thức cũ (không có `cm="1"` và `xl/metadata.xml`), nên Excel 365 hiện `=@IFS(...)`. B4–B6 sao từ file B3/B4 nên mang theo lỗi.
- **Generator:** thêm `pivot_xml.dynamic_array(path)`, gọi ngay sau `wb.save` ở `build_b2.py` (`save_both`, Practice Answer, Homework Answer) và `build_b3.py` (`save_both`, `ANS`). Hàm đánh dấu ô `_xlfn.IFS` là mảng động một ô như Excel tự lưu; file không có IFS thì giữ nguyên. Đã thử trên bản sao `B2_MCI_Mart_Q1_2025_Answer.xlsx` và `B2_Demo_Logic.xlsx`: Excel đọc ra `=IFS(...)`, không có `@`.
- **File đã có:** ghi lại bằng Excel COM (`DispatchEx`, `ListColumns("Phan_khuc").DataBodyRange.Formula2`; không dùng openpyxl vì có Data Model), giá trị cả workbook không đổi từng ô, Data Model còn nguyên: `Practice/B2_MCI_Mart_Q1_2025_Answer.xlsx`, `Demo/B3_Demo_Pivot.xlsx`, `Demo/B4_Demo_Refresh_HocVien.xlsx`, `Practice/B4_MCI_Mart_Answer.xlsx`, `Practice/B5_MCI_Mart_Answer.xlsx`, `Practice/B6_MCI_Mart_Dashboard_Answer.xlsx`. Mở lại bằng Excel: 0 ô có `@` trước tên hàm. Homework B6 đã sửa ở lượt trên.
- **Lượt 2:** 9 file trên đĩa khác HEAD (bản cũ OneDrive đồng bộ về; `B2_Demo_Logic.xlsx` trên đĩa Excel không mở được). Theo quyết định của người dùng, khôi phục về HEAD rồi sửa cùng cách trên, kết quả giống: `B2_Demo_Logic.xlsx` (126 ô thường), `B2_BTVN_MCI_Mart_T4_2025_Answer.xlsx` (cột `tblSales_T4[Phan_khuc]`, 1.919 ô), `B3_Demo_Pivot_HocVien.xlsx`, `B3_MCI_Mart_Q1_2025_Answer.xlsx`, `B4_Demo_Refresh.xlsx`, `B5_Demo_DAX`/`B5_Demo_Model` (cả `_HocVien`). Giá trị không đổi, 0 ô có `@`; quét zip B2–B6: không còn ô `_xlfn.IFS` thiếu `cm`.
