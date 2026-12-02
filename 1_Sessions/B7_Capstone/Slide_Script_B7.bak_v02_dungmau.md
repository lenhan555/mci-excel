# Kịch bản slide: Buổi 7, Ôn tập & Thu hoạch (Capstone): "Dựng cả dự án trên lớp, nộp bài ở nhà"

> **Phiên bản 0.2 (2026-10-12), bản nháp chờ duyệt.** Soạn theo `Course_Plan.md` (mục Buổi 7, Phụ lục B, Phụ lục F), `Rubric_B7_Capstone.md` và khuôn mẫu `Slide_Script_B6.md`. **Khác Course_Plan:** bỏ phần thuyết trình 70 phút; giảng viên **dựng mẫu cả dự án trên lớp**, học viên làm cùng rồi hoàn thiện và **nộp bài sau buổi**; bài nộp chấm bằng Cowork (xem "Ghi chú so với Course Plan"). Số liệu của Hạt Việt Coffee kiểm lại từ `Du_lieu_Capstone/Sales/*.csv`, `GiangVien/New_Month/Sales_2025-12.csv` và `GiangVien/Dap_an_Capstone_HatViet.xlsx` (12 file Sales sau bỏ trùng: 110.028 dòng, 5.733.508.000 VNĐ). Số liệu MCI Mart lấy từ `build_b6_meta.json` và `Course_Plan.md` Phụ lục F.
> **Trạng thái:** mới có kịch bản. Chưa có deck (`build_slides_b7.py`), handout, infographic, file mẫu giảng viên, phiếu chấm; brief, rubric và Course_Plan chưa sửa theo mô hình mới (xem "Việc còn lại"). Bản trước (80 phút, không có dựng mẫu) lưu ở `Slide_Script_B7.bak_80phut.md`.

## Cách dùng kịch bản

- **Lời giảng** là lời nói mẫu; nói theo giọng của giảng viên nhưng giữ đủ **ý chính** và **câu hỏi cho lớp** (in đậm).
- Dòng *(→ …)* là chỉ dẫn hành động. Đường dẫn file tính từ thư mục buổi này (`1_Sessions/B7_Capstone/`).
- **B7 khác B1–B6:** không có file khởi đầu phát chung. Học viên bắt đầu từ `Du_lieu_Capstone/` (đã nhận cuối B6) và một file Excel mới `B7_<HoTen>.xlsx`; giảng viên dựng cùng một dự án từ đầu trên màn hình chiếu. Dữ liệu nguồn của phần dựng mẫu là các file đã có trong `Du_lieu_Capstone/`, nên theo `CLAUDE.md` không cần thư mục `Demo/` riêng.
- **Giảng viên dựng sẵn một bản đầy đủ trước buổi** (`GiangVien/B7_Mau_GiangVien.xlsx`, chưa có): dùng để tập trước, làm đáp án tham chiếu khi chấm, và dự phòng khi một bước chạy chậm. Trên lớp vẫn dựng từ đầu.
- **Nhịp phần dựng mẫu:** mỗi bước kết thúc bằng một **số khóa** (bảng ở Slide 13). Học viên so số của mình với số khóa trước khi sang bước sau. Bước nào chậm thì giảng viên dừng ở số khóa, không chạy tiếp.
- **Hai trong bốn câu chuyện ẩn** của Hạt Việt (#1 kênh giao hàng, #3 HV10 khai trương) được khai thác trên lớp. Hai câu còn lại (#2 bão miền Trung, #4 Cold Brew) **không nói**; học viên tự tìm trong bài nộp, đáp án nằm ở phụ lục để trả nhận xét.
- **Máy:** Excel 365 Windows có Power Pivot (đã yêu cầu từ B4). Map và Internet không cần cho buổi này.
- **Không dùng** `Sales_2025-12.csv` trước Slide 28; học viên **không** có file này. Giảng viên đưa ở Slide 28.

## Quy ước

Loại slide: BÌA · CHIA PHẦN · KHÁI NIỆM · CÔNG CỤ · THỰC HÀNH · QUIZ · TỔNG KẾT. **[CHỤP]** ảnh chụp Excel 365 Windows; **[VẼ]** sơ đồ khái niệm. Nguồn PDF chỉ để trong kịch bản, không ghi lên slide.

**File dùng trong buổi** (đường dẫn từ `1_Sessions/B7_Capstone/`):

| File | Công dụng | Slide |
|---|---|---|
| `Brief/Capstone_Brief_HatViet.pdf` (+ `.docx`) | Brief học viên đã nhận cuối B6: thư khách hàng, sản phẩm phải nộp, số đối soát, rubric Student-Friendly, checklist | 2, 14, 30, 31 |
| `Du_lieu_Capstone/Sales/` (12 CSV) | Nguồn của query `Sales` (From Folder): Sales_2024.csv và Sales_2025-01…11.csv | 16, 17, 19, 28 |
| `Du_lieu_Capstone/HatViet_Lookups.xlsx` (tblProduct, tblBranch, tblChannel, tblCustomer) | Bốn lookup nạp vào Data Model | 18, 20, 21 |
| `Du_lieu_Capstone/HatViet_Target_2025.xlsx` | Target theo chi nhánh × tháng (Unpivot), fact thứ hai khác grain | 18, 21 |
| `GiangVien/New_Month/Sales_2025-12.csv` | File tháng mới cho bài kiểm tra Refresh (C2). Chỉ giảng viên giữ, đưa ở Slide 28 | 28 |
| `GiangVien/B7_Mau_GiangVien.xlsx` (**chưa có**) | Bản dựng mẫu đầy đủ của giảng viên: tập trước, dự phòng, đáp án tham chiếu khi chấm | 16–28 |
| `GiangVien/Dap_an_Capstone_HatViet.xlsx` (sheet `Doi_soat`, `Loi_cai_san`, `Cau_chuyen`, `KPI_Tham_chieu`) | Số đối soát, bảng lỗi cài sẵn, 4 câu chuyện ẩn, KPI tham chiếu theo tháng. Chỉ giảng viên | 9–12, 19, 23, 27 |
| `Rubric_B7_Capstone.md` | Rubric đầy đủ (giảng viên). Học viên dùng bản Student-Friendly trong brief | 31 |
| `../B5_Data_Model_DAX/Practice/B5_MCI_Mart_Answer.xlsx` (sheet `KPI_Dictionary`) | Sản phẩm của B5, nhắc ở Slide 5 và 23 để so với KPI Definition Card | 5, 23 |

**Số liệu dùng trong buổi:**

| Chỉ tiêu | Giá trị |
|---|---|
| Hạt Việt, 12 file Sales | Thô **110.039** dòng, **11** dòng trùng tuyệt đối (1 dòng mỗi file 2025-01…11), sạch **110.028** dòng, doanh thu **5.733.508.000** VNĐ |
| Lỗi cài sẵn mỗi file 2025 | 18 dòng `Branch_Code` dính dấu cách cuối (thô có 20 mã cho 10 chi nhánh), 5 dòng `SKU` viết thường, 1 dòng trùng |
| Định dạng nguồn | `Order_Time` dạng chữ `dd/mm/yyyy hh:mm`; `Unit_Price` có dấu chấm ngăn nghìn kiểu Việt Nam (`"45.000"`) |
| `tblProduct` | `BK03` trùng khóa: dòng cũ giá vốn 23.000 (Updated_At 01/11/2023), dòng hiện hành 25.000 (01/06/2024) |
| Target 2025 | Tổng **3.167.400.000**; tiêu đề ở dòng 3, dòng TỔNG CỘNG cuối, tháng dạng cột, HV10 trống tháng 1–8 |
| File tháng mới `Sales_2025-12.csv` | 6.100 dòng thô, **6.099** sau bỏ trùng (cùng 3 lỗi như các file 2025), doanh thu **338.081.500** VNĐ |
| **Sau khi thêm tháng 12 và Refresh** | **116.127** dòng, **6.071.589.500** VNĐ |
| Quy tắc RAG của brief | ✔ Đạt ≥ 100% · ▲ Cảnh báo 90% đến dưới 100% · ✘ Không đạt dưới 90% |
| Câu chuyện ẩn #1 kênh giao hàng | Tỷ trọng doanh thu kênh giao hàng T1/2025 **11,8%** → T11 **34,0%**; GM% trước hoa hồng 66,9% → 69,0%, **sau hoa hồng 64,0% → 60,8%** |
| Câu chuyện ẩn #2 bão miền Trung 07–20/10/2025 | Đạt target tháng 10: HV04 **73,9%**, HV05 **86,1%**, HV06 **75,5%**; chi nhánh còn lại 107,4%. Tháng 11: 106,2% · 107,6% · 100,9% |
| Câu chuyện ẩn #3 HV10 Cần Thơ khai trương 01/09/2025 | YoY toàn chuỗi vs like-for-like: T9 **21,3% vs 15,5%** · T10 **15,7% vs 7,4%** · T11 **26,9% vs 16,4%**. HV10 đạt target T9 64,8% · T10 94,4% · T11 113,5% |
| Câu chuyện ẩn #4 Cold Brew ra mắt 01/06/2025 | Tỷ trọng trong doanh thu Cà phê T6 **7,0%** → T11 **22,0%**; CF02 30,8% (T5) → 19,5% (T11); GM% nhóm Cà phê 71,7% (T6) → 73,6% (T11) |
| 6 câu chuyện MCI Mart (Phụ lục F) | #1 Tết · #2 ST07 cải tạo · #3 ST12 khai trương · #4 Target lệch mùa Tết (T1 ~121%, T2 ~83%) · #5 GM% 2025 cao hơn 2024 · #6 cuối tuần cao hơn |

**Tổng:** 33 slide, 150 phút (20 ôn tập + 100 dựng mẫu + 10 Refresh + 20 tổng kết). Course_Plan: 20 + 40 + 70 + 20; phần 70 phút thuyết trình đã đổi thành dựng mẫu cùng lớp.

---

## Phần 0 — Mở đầu (2 phút · slide 1–2)

### Slide 1 · BÌA · 0.5'
- **Trên slide:** MCI / Consulting & Analytics / **Excel for Business Intelligence Analyst** / Buổi 7: Ôn tập & Thu hoạch (Capstone) / "Mở sẵn: thư mục Du_lieu_Capstone/ và một file Excel mới"
- **Ảnh:** [VẼ] nền theo Style spec.

**Lời giảng:**
> Chào cả lớp, chào mừng đến buổi cuối. Sáu buổi qua các bạn học từng viên gạch. Hôm nay là buổi **ghép chúng lại thành một dự án**. Mình nhắc: mở sẵn thư mục `Du_lieu_Capstone/` các bạn đã nhận cuối Buổi 6, và một file Excel mới, đặt tên `B7_<HoTen>.xlsx`. Hôm nay mình dựng cả dự án trên lớp, các bạn làm cùng; bài nộp các bạn hoàn thiện ở nhà.

### Slide 2 · KHÁI NIỆM · Câu hỏi mở buổi và lịch 150 phút · 1.5'
- **Trên slide:** *"Một chuỗi cà phê gửi bạn 12 file CSV và một lá thư mơ hồ. Bao lâu thì bạn đưa được cho Ban điều hành một trang để họ ra quyết định?"* · nhãn Tầng 1–5 trên bộ dữ liệu mới.
- **Lịch:**

| Phút | Việc | Học viên làm |
|---|---|---|
| 20 | Ôn tập: 3 chuỗi xương sống, "3 điều cần nhớ" mỗi buổi, xếp câu chuyện vào 5 tầng, quiz | Trả lời, xếp tầng |
| 100 | **Dựng dự án mẫu Hạt Việt, 6 bước**: Brief → Power Query → Data Model → Measure → Dashboard → Insight | **Làm cùng giảng viên** trên file của mình |
| 10 | **Bài kiểm tra Refresh** với file tháng 12 trên chính file vừa dựng | Làm cùng |
| 20 | Tổng kết, giao bài nộp, lộ trình tiếp theo | Nghe, hỏi |

- **Hẹn trước (cuối buổi dùng gì):** (1) cuối phần dựng mẫu, giảng viên đưa **file tháng mới** `Sales_2025-12.csv` để cả lớp Refresh trên file vừa dựng; (2) trong dữ liệu Hạt Việt có **bốn câu chuyện** cài sẵn, giảng viên khai thác **hai**, hai câu còn lại để các bạn **tự tìm** trong bài nộp; (3) bài nộp hoàn thiện ở nhà, chấm theo rubric ở Slide 31.
- **Ảnh:** [VẼ] bốn khối thời gian.
- **Chân slide:** Brief: Brief/Capstone_Brief_HatViet.pdf (thư khách hàng, mục "Dữ liệu được cung cấp")

**Lời giảng:**
> **Câu hỏi cho lớp: nhận một lá thư kiểu "doanh thu có vẻ nhỉnh hơn nhưng không chắc lợi nhuận có tăng", việc đầu tiên bạn làm là gì?** *(→ chờ 2–3 câu trả lời)* Nhiều người mở dữ liệu ra ngay. Hôm nay mình làm theo thứ tự khác: viết câu hỏi trước, rồi mới đụng tới dữ liệu.
>
> Buổi này khác sáu buổi trước. Mình dựng **cả dự án** trên lớp, theo sáu bước của brief, và các bạn làm cùng trên file của mình. Ba điều mình hẹn trước. **Một:** gần cuối mình thả một file tháng mới vào folder và bấm Refresh trên file vừa dựng, đây là cách mình chấm tiêu chí C2. **Hai:** trong dữ liệu Hạt Việt có bốn câu chuyện cài sẵn. Mình chỉ khai thác hai, hai câu còn lại là của các bạn. **Ba:** bài nộp làm ở nhà, mình chấm theo rubric các bạn đã có.

---

## Phần 1 — Ôn tập (18 phút · slide 3–12)

### Slide 3 · CHIA PHẦN · 0.3'
- **Trên slide:** MCI / **1. Ôn tập: ba chuỗi, ba điều mỗi buổi, năm tầng**

**Lời giảng:**
> Phần 1, mười tám phút. Mình không dạy lại. Mình đặt sáu buổi lên một trang để các bạn thấy chúng là **một đường**, rồi kiểm xem đường đó có vững không.

### Slide 4 · KHÁI NIỆM · Bản đồ 7 viên gạch và ba chuỗi xương sống · 3'
- **Trên slide:**

```
B1 Dữ liệu tidy (Table) ─▶ B2 Bảng làm giàu + KPI bằng SUMIFS ─▶ B3 Báo cáo Pivot
 ─▶ B4 Pipeline Power Query tự refresh ─▶ B5 Star schema + KPI dictionary
 ─▶ B6 Dashboard có target/RAG ─▶ B7 Dự án BI end-to-end
```

| Chuỗi | B1 | B2 | B3 | B4 | B5 | B6 |
|---|---|---|---|---|---|---|
| **A. Cấu trúc dữ liệu** | Tidy + Table | Dimension / Measure / Grain | Pivot | Unpivot | Star schema: fact vs lookup | |
| **B. Nối bảng** | `$` | XLOOKUP, khóa duy nhất | | Merge | Relationship, 1-* | |
| **C. Tổng hợp có lọc** | | SUMIFS | Ô Pivot | | Filter context, CALCULATE | KPI card, CUBEVALUE |

- **Ảnh:** [VẼ] dải 7 viên gạch (B1–B6 đã xong, B7 sáng lên) và bảng ba chuỗi.

**Lời giảng:**
> Hàng trên là bảy viên gạch. Mỗi buổi để lộ giới hạn của công cụ vừa học, và giới hạn đó là lý do có buổi sau: SUMIFS phải viết lại cho từng chiều nên cần Pivot; dữ liệu bẩn, nhiều file nên cần Power Query; gộp một bảng phẳng thì nặng và trùng lặp nên cần Data Model; bảng số khó đọc nên cần dashboard.
>
> Bảng bên dưới là ba chuỗi xương sống chạy xuyên khóa. **A** là hình dạng của dữ liệu, **B** là cách nối bảng, **C** là cách tổng hợp có lọc. Cái nào các bạn thấy yếu nhất? *(→ giơ tay nhanh)* Dự án của các bạn đã đi qua cả ba, vì vậy phần còn lại của buổi chỉ là kiểm xem mắt xích nào đứt.

### Slide 5 · KHÁI NIỆM · Một con số, bốn công cụ (chuỗi C) · 2.5'
- **Trên slide:** Cùng một ô kết quả: **Doanh thu tháng 3/2025 của MCI Mart = 269.608.000**.

| Buổi | Công cụ | Gọi tên bộ lọc là |
|---|---|---|
| B2 | `SUMIFS` | tiêu chí (criteria) |
| B3 | Ô Pivot | tọa độ hàng/cột |
| B5 | Measure `Total Revenue` | filter context |
| B6 | `CUBEVALUE` | thành viên và Slicer truyền vào |

- **Hình xương sống:** một ô kết quả ← [Tháng = 3] [Năm = 2025] ← phép tổng.
- **Ảnh:** [VẼ] hình xương sống chuỗi C, bốn nhãn bên cạnh.

**Lời giảng:**
> Cùng một con số, 269.608.000 đồng doanh thu tháng 3 của MCI Mart, các bạn đã gặp bốn lần. Lần đầu là tiêu chí của SUMIFS. Lần hai là tọa độ của một ô Pivot. Lần ba là filter context của measure. Lần bốn là đối số của CUBEVALUE trên thẻ KPI. **Cùng một khái niệm, bốn tên.**
>
> Vì sao nhắc lại ở buổi này? Vì hai câu hỏi mình dùng để chấm bài nộp là câu hỏi của chuỗi C: *"ô này đang bị lọc bởi những gì?"* và *"số này khớp với cách tính thứ hai không?"*. Nếu giải thích được một ô bất kỳ trên dashboard của mình, các bạn đã đạt đúng điều tiêu chí C4 muốn kiểm.

### Slide 6 · KHÁI NIỆM · Ba điều cần nhớ mỗi buổi · 4'
- **Trên slide:** (rút gọn từ "5 điều cần nhớ" ở slide tổng kết của từng buổi)

| Buổi | Ba điều cần nhớ |
|---|---|
| **B1** | (1) Tidy data + Table là nền móng · (2) `$` cho phép tái sử dụng công thức · (3) Validation chặn lỗi từ gốc; lỗi là tín hiệu |
| **B2** | (1) Định nghĩa KPI trước, công thức sau · (2) Biết grain: 6.187 dòng ≠ 3.144 đơn · (3) Mỗi tiêu chí SUMIFS là một bộ lọc; KPI tỷ lệ luôn tổng ÷ tổng |
| **B3** | (1) Mỗi ô Pivot = một SUMIFS · (2) Con số bất thường thì drill-down trước khi kết luận · (3) Chọn chart theo câu hỏi, tiêu đề là câu kết luận |
| **B4** | (1) Applied Steps tự chạy lại khi Refresh · (2) Ngày và số Việt Nam đổi kiểu bằng **Using Locale**; Remove Duplicates ở lookup trước khi Merge · (3) Đối soát số dòng và tổng sau mỗi bước |
| **B5** | (1) Star schema: fact giữa, lookup quanh, quan hệ 1-\* · (2) Measure tính từng ô; KPI tỷ lệ và đếm phân biệt luôn là measure; CALCULATE đổi bộ lọc · (3) KPI dictionary, đối soát với nguồn trước khi dùng |
| **B6** | (1) Brief trước, chart sau; thứ bậc KPI → Trend → Detail · (2) Mọi số từ measure, KPI có mốc so sánh và RAG có biểu tượng · (3) Insight theo SCR đã kiểm chứng; dự báo luôn kèm dải tin cậy |

- **Ảnh:** [VẼ] bảng.

**Lời giảng:**
> Mỗi buổi mình rút còn ba điều. *(→ đọc lướt từng hàng, dừng 20 giây ở mỗi buổi)* **Câu hỏi cho lớp: nếu chỉ được mang một điều đi từ mỗi buổi, bạn chọn điều nào, và vì sao?** *(→ gọi 2 bạn)*
>
> Mình để ý một điều: ba điều của buổi nào cũng có một vế về **đối soát** hoặc **định nghĩa trước**. Đó không phải ngẫu nhiên. Khóa này không dạy các bạn bấm nút nhanh hơn; nó dạy các bạn **không tin con số khi chưa kiểm**. Đây là năng lực D2, và hôm nay bài kiểm tra Refresh chính là D2 thử bằng thao tác thật.

### Slide 7 · THỰC HÀNH · Xếp câu chuyện vào thang 5 tầng · 3'
- **Trên slide:** Thang 5 tầng: **1** Chuyện gì đã xảy ra? · **2** Ở đâu, khi nào, nhóm nào? · **3** Vì sao? · **4** Vậy thì sao, nên làm gì? · **5** Sắp tới sẽ thế nào?
- **Việc làm (theo cặp, 3 phút):** với mỗi câu chuyện của MCI Mart, ghi **công cụ đã làm lộ ra nó** và **tầng cao nhất mà bạn đã đưa nó lên**.

| # | Câu chuyện MCI Mart |
|---|---|
| 1 | Tết: doanh thu tăng khoảng 3 tuần trước Tết, giảm sâu trong kỳ nghỉ |
| 2 | ST07 Nha Trang cải tạo 10–31/03/2025: tháng 3 chỉ đạt 44,9% target |
| 3 | ST12 Biên Hòa khai trương 01/06/2024: YoY tháng 1–5 trống |
| 4 | Target lập theo cùng tháng 2024 nên lệch mùa Tết: T1 ~121%, T2 ~83% |
| 5 | GM% 2025 (33–35%) cao hơn 2024 (31%) do dataset dùng một bảng giá vốn |
| 6 | Cuối tuần cao hơn: Chủ nhật hơn thứ Hai 25,1% |

- **Ảnh:** [VẼ] thang 5 tầng bên trái, bảng 6 câu chuyện bên phải.

**Lời giảng (giao bài):**
> *(→ học viên làm theo cặp 3 phút, giảng viên đi vòng)* Mỗi cặp lấy sáu câu chuyện này. Với từng câu: bạn dùng công cụ nào để thấy nó, và bạn đưa nó lên **tầng mấy**? Tầng 4 chỉ có khi có người ra quyết định, nên nếu bạn chưa nói được "nên làm gì cho ai" thì chưa lên Tầng 4.

### Slide 8 · KHÁI NIỆM · Đáp án: câu chuyện, công cụ, tầng · 1.5'
- **Trên slide:** (shape tên `Answer …`, ẩn ở bản học viên)

| # | Công cụ làm lộ ra | Tầng | Hàm ý hành động (Tầng 4) |
|---|---|---|---|
| 1 Tết | SUMIFS theo tháng → Pivot nhóm theo ngày, % of total | 1 → 2 | Dự phòng hàng và nhân sự trước Tết |
| 2 ST07 | Pivot Cửa hàng × Tháng, Show Details → Revenue vs Target % | 2 → 3 | Ghi nhận sự kiện, không kết luận cửa hàng kém |
| 3 ST12 | Đối soát số dòng Cửa hàng × Tháng → YoY trống, like-for-like | 2 → 3 | Báo cáo hai số: toàn chuỗi và like-for-like |
| 4 Target lệch Tết | Calendar 2 năm → measure vs Target → combo Actual vs Target | 3 → 4 | Lập target 2026 theo lịch âm cho các tháng quanh Tết |
| 5 GM% | Measure GM% theo năm; kiểm tra giả định (D2) | 3 | Không kết luận hiệu quả khi chưa kiểm giả định giá vốn |
| 6 Cuối tuần | Pivot theo Thứ → seasonality 7 trong Forecast Sheet | 2 → 5 | Xếp ca và đặt hàng theo nhịp tuần; dự báo kèm dải tin cậy |

- **Ảnh:** [VẼ] bảng.

**Lời giảng:**
> *(→ hiện đáp án, đối chiếu nhanh với 1–2 cặp)* Có hai điều mình muốn các bạn thấy. **Một:** gần như mọi câu chuyện đều bắt đầu ở Tầng 1 hoặc 2 và phải đi qua một **công cụ khác** để lên tầng sau. Pivot cho thấy chuyện gì xảy ra ở đâu, Calendar và measure mới giải thích vì sao. **Hai:** chỉ một vài câu chuyện lên được Tầng 4, vì Tầng 4 cần **một người nhận khuyến nghị**. Dự án của các bạn có người đó: Ban điều hành Hạt Việt.
>
> Nhớ một câu: nếu sau "vậy thì sao?" các bạn chỉ nói lại con số, thì câu chuyện của bạn chưa rời Tầng 1.

### Slide 9 · QUIZ · Question 1: khóa trùng ở bảng lookup · 0.9'
- `tblProduct` của Hạt Việt có hai dòng cùng `SKU = BK03` (giá vốn 23.000, `Updated_At` 01/11/2023 và 25.000, `Updated_At` 01/06/2024). Bạn nối 1-\* với Sales. Làm gì trước khi nạp vào Data Model?
  - A) Để nguyên, Excel tự chọn dòng mới
  - **B)** (shape `Answer B`) Sort giảm dần theo `Updated_At`, rồi Remove Duplicates trên cột `SKU`, giữ dòng hiện hành
  - C) Xóa tay dòng cũ trên sheet
  - D) Lấy trung bình hai giá vốn

**Lời giảng:**
> B. Khóa của lookup phải duy nhất; không có dòng trùng thì mới có quan hệ 1-nhiều. Xóa tay ở sheet là vi phạm quy tắc "mọi bước làm sạch nằm trong Applied Steps": lần Refresh sau bản gốc quay lại.

### Slide 10 · QUIZ · Question 2: KPI tỷ lệ · 0.9'
- Dashboard của một học viên: lọc danh mục Bánh ngọt, Gross Margin % là 0,4 điểm phần trăm lệch so với cách tính tay (Doanh thu − COGS) ÷ Doanh thu của danh mục đó. Measure được viết là `AVERAGE` của cột biên từng dòng. C4 ở level nào, và sửa thế nào?
  - A) Level 3, vì số lệch rất nhỏ
  - **B)** (shape `Answer B`) Level 2: tỷ lệ phải là tổng chia tổng, `DIVIDE([Gross Profit],[Total Revenue])`
  - C) Level 4, vì có dùng measure
  - D) Level 1, vì không dùng Sum

**Lời giảng:**
> B. Trung bình của biên từng dòng không bằng biên của tổng. Rubric C4 viết rõ: lọc một danh mục và so với tính tay; **lệch là Level 2 kể cả khi mọi KPI dạng tổng đều đúng**. Các bạn sẽ gặp đúng phép thử này ở Slide 23.

### Slide 11 · QUIZ · Question 3: Target khác grain · 0.9'
- Trong mô hình Hạt Việt, Target ở grain **Chi nhánh × Tháng**. Bạn kéo `Product_Name` vào hàng của Pivot cùng measure `Target`. Điều gì xảy ra, và vì sao?
  - A) Target tự chia theo sản phẩm theo tỷ trọng doanh thu
  - **B)** (shape `Answer B`) Mọi sản phẩm hiện cùng một giá trị Target: bảng Target không nối với Product, chỉ nối qua Branch và Calendar
  - C) Pivot báo lỗi relationship
  - D) Target bằng 0 cho mọi sản phẩm

**Lời giảng:**
> B. Bộ lọc chảy từ lookup xuống fact. Product lọc được Sales, nhưng không có đường nào sang Target. Đây chính là câu "vì sao không lọc được Target theo Product" mà rubric C3 Level 4 yêu cầu bạn giải thích được.

### Slide 12 · QUIZ · Question 4: số đối soát · 0.9'
- Tổng 12 file Sales thô có **110.039** dòng; brief ghi số sạch phải ra **110.028**. Chênh 11 dòng. Cách xử lý đúng nhất?
  - A) Xóa 11 dòng trùng trên sheet sau khi nạp
  - **B)** (shape `Answer B`) Remove Duplicates trong query (sau Trim và UPPERCASE), và ghi vào nhật ký đối soát: "11 dòng trùng tuyệt đối, mỗi file 2025 một dòng"
  - C) Bỏ qua, chênh 0,01% là nhỏ
  - D) Giữ nguyên số 110.039, vì đó là số của nguồn

**Lời giảng:**
> B. Làm trong query để tháng sau file mới vẫn bỏ trùng, và **ghi lý do** để người đọc biết 11 dòng đó là gì. Rubric C2 Level 4 gọi đúng việc này: dòng bị loại được ghi chú kèm lý do. Đúng thứ tự: Trim và UPPERCASE trước rồi mới Remove Duplicates, vì hai dòng chỉ khác dấu cách cuối mới là trùng thật.

---

## Phần 2 — Dựng dự án mẫu cùng lớp (110 phút · slide 13–28)

### Slide 13 · CHIA PHẦN · Sáu bước, sáu số khóa · 0.5'
- **Trên slide:** MCI / **2. Dựng dự án mẫu: 6 bước, cùng làm**

| Bước | Việc | Tiêu chí | Phút | **Số khóa** (so trước khi sang bước sau) |
|---|---|---|---|---|
| 1 | Đọc thư, viết brief | C1 | 10 | 4–5 câu hỏi, mỗi câu đủ chỉ số · chiều · thời gian · mốc so sánh |
| 2 | Power Query: nạp, làm sạch, đối soát | C2 | 25 | **110.028** dòng · **5.733.508.000** VNĐ |
| 3 | Data Model: star schema, Calendar | C3 | 15 | Lọc theo chi nhánh đúng số; Target tổng **3.167.400.000** |
| 4 | Measure và KPI Definition Card | C4 | 20 | Tháng 1/2025: **236.751.800** · **2.772** đơn · AOV **85.408** · GM **66,9%** |
| 5 | Dashboard, RAG, phát hành | C5 | 20 | Thẻ Doanh thu tháng 1: **86,6% target** ✘ |
| 6 | Insight SCR | C6 | 10 | 2 câu SCR, mỗi câu có con số, nguyên nhân kiểm chứng, đề xuất |

- **Dải dòng chảy [VẼ]** (xuất hiện ở chân slide 16–28, đậm vị trí đang làm): `Brief ▶ Folder Sales + Lookups + Target ▶ Query ▶ Data Model ▶ Measure ▶ Dashboard ▶ Insight ▶ (tháng mới) Refresh`.
- **Ảnh:** [VẼ] dải sáu bước.

**Lời giảng:**
> Phần dài nhất của buổi, một trăm mười phút. Sáu bước, đúng thứ tự trong brief. Mỗi bước mình dừng ở một **số khóa**: con số này các bạn phải ra giống mình trước khi sang bước sau. Ra số khác thì dừng và hỏi, đừng chạy tiếp: lỗi ở bước hai sẽ làm sai cả bước năm.
>
> Mình nhắc lại cách chia: mình khai thác **hai** trong bốn câu chuyện của dữ liệu này, hai câu còn lại để dành cho bài nộp của các bạn.

### Slide 14 · KHÁI NIỆM · Từ lá thư mơ hồ đến brief đo lường được · 5'
- **Trên slide:**
  - **Thư của khách hàng (trích):** "doanh thu năm nay có vẻ nhỉnh hơn năm ngoái, nhưng tôi không chắc lợi nhuận có tăng theo"; "một chi nhánh mới và vài thay đổi trong menu và cách bán hàng"; "chỉ cần bấm Refresh là xong".
  - **Brief mẫu (4 mục):**

| Mục | Hạt Việt Coffee |
|---|---|
| Người xem | Lan Phương, Giám đốc Vận hành, và Ban điều hành họp cuối năm |
| Câu hỏi (đủ chỉ số · chiều · thời gian · mốc so sánh) | **Q1** Doanh thu tháng 11/2025 đạt bao nhiêu % target, so với tháng 10 và cùng kỳ 2024? · **Q2** Chi nhánh nào dưới 90% target trong tháng 10 và 11/2025? · **Q3** Biên lợi nhuận gộp **sau hoa hồng** theo kênh bán thay đổi thế nào từ tháng 1 đến tháng 11/2025? · **Q4** Tăng trưởng YoY tháng 9–11/2025 của chuỗi là bao nhiêu, và còn bao nhiêu nếu bỏ chi nhánh khai trương trong năm? |
| Tần suất refresh | Hằng tháng, khi phòng Vận hành xuất file POS mới |
| Quyết định | Chi nhánh và kênh nào cần can thiệp; điều chỉnh target 2026; chính sách kênh giao hàng |

  - **Dữ liệu chưa trả lời được** (C1 Level 4): gần hai phần ba dòng bán không có `Customer_ID` (khách không dùng thẻ thành viên), nên không biết khách ngoài thẻ là ai.
- **Ảnh:** [VẼ] bảng brief.
- **Chân slide:** Thư khách hàng: Brief/Capstone_Brief_HatViet.pdf (trang 1)

**Lời giảng:**
> Thư của khách là một lá thư thật: vài cảm nhận, không có con số nào cần đo. Việc đầu tiên của một BI consultant là đổi nó thành câu hỏi. *(→ chỉ từng câu trích)* "Doanh thu nhỉnh hơn nhưng lợi nhuận không chắc": đó là Q1 và Q3, doanh thu so với target, và biên **sau hoa hồng**. "Một chi nhánh mới": đó là Q4. "Bấm Refresh là xong": đó là C2, và là bài kiểm tra cuối phần dựng.
>
> Mình để ý ô cuối: **dữ liệu chưa trả lời được**. Một brief tốt nói luôn điều nó không làm. Gần hai phần ba dòng bán không có mã khách, nên mọi câu hỏi về "khách hàng nào" mình ghi thẳng là ngoài phạm vi.

### Slide 15 · THỰC HÀNH · Viết brief của bạn · 5'
- **Trên slide:**
  1. Tạo sheet **Brief** trong `B7_<HoTen>.xlsx`.
  2. Chép bảng 4 mục, rồi **viết lại Q1–Q4 theo cách của bạn**, và thêm một câu hỏi Q5 của riêng bạn (đủ chỉ số · chiều · thời gian · mốc so sánh).
  3. Đổi cặp: câu nào còn là chủ đề thì gạch và viết lại.
- **Kiểm tra:** mỗi câu có mốc so sánh; không câu nào bắt đầu bằng "Xem…" hoặc "Phân tích…".

**Lời giảng (giao bài):**
> *(→ làm 4 phút, giảng viên đi vòng)* Năm phút. Chép bảng, viết lại, thêm một câu của riêng bạn. Brief này là C1 của bài nộp: câu nào thiếu mốc so sánh thì chỉ là Level 2. *(→ gọi 1–2 bạn đọc câu hỏi; hỏi "mốc so sánh ở đâu?")*

### Slide 16 · CÔNG CỤ · From Folder và tham số đường dẫn · 7'
- **Tên (đỏ):** **Data → Get Data → From File → From Folder** · **Manage Parameters → New Parameter**
- **Mục đích:** Gom 12 file Sales thành một query; đổi máy hoặc thêm file tháng mới không phải sửa query.
- **Trên slide:**
  - Folder `Du_lieu_Capstone/Sales/`: `Sales_2024.csv` + `Sales_2025-01…11.csv`. **Combine & Transform**.
  - Đường dẫn folder đặt thành **Parameter** `DataFolder`.
  - **Số khóa:** sau Combine, query `Sales` có **110.039** dòng thô (12 file).
- **TIP:** Xóa bước Changed Type tự động; đổi kiểu cột ở bước riêng (Slide 17).
- **Ảnh:** [CHỤP] S16a: hộp Combine Files; S16b: hộp Manage Parameters với `DataFolder`.
- **Chân slide:** Nguồn: Du_lieu_Capstone/Sales/ · Ảnh: file mẫu giảng viên (Power Query Editor)

**Lời giảng:**
> *(→ Data → Get Data → From File → From Folder, chọn `Du_lieu_Capstone/Sales`)* Mười hai file, một query. Các bạn đã làm đúng thao tác này ở Buổi 4 với MCI Mart. Khác ở đây: mình **đặt đường dẫn thành tham số** ngay từ đầu. *(→ tạo Parameter DataFolder, thay vào bước Source)* Lý do rất thực tế: khi Ban điều hành mở file trên máy khác, mình đổi một ô, không sửa query.
>
> Số khóa của bước này: **110.039** dòng thô. Con số đó chưa phải số cuối. Nó là điểm xuất phát để đối soát ở Slide 19.

### Slide 17 · CÔNG CỤ · Làm sạch Sales: Using Locale, Trim, UPPERCASE, Remove Duplicates · 8'
- **Tên (đỏ):** **Transform → Data Type → Using Locale** · **Transform → Format → Trim / UPPERCASE** · **Home → Remove Rows → Remove Duplicates**
- **Mục đích:** Đưa dữ liệu thô của POS về dạng dùng được, mỗi lỗi một bước, thứ tự đúng.
- **Trên slide (theo thứ tự):**

| # | Bước | Cột | Vì sao |
|---|---|---|---|
| 1 | Using Locale **vi-VN**, kiểu Date/Time | `Order_Time` (`dd/mm/yyyy hh:mm`) | Ngày dạng chữ kiểu Việt Nam |
| 2 | Using Locale **vi-VN**, kiểu Number | `Unit_Price` (`"45.000"`) | Dấu chấm ngăn nghìn |
| 3 | **Trim** | `Branch_Code` | 18 dòng/file 2025 dính dấu cách cuối; thô có 20 mã cho 10 chi nhánh |
| 4 | **UPPERCASE** | `SKU` | 5 dòng/file 2025 viết thường |
| 5 | **Remove Duplicates** (sau bước 3, 4) | cả dòng | 1 dòng trùng tuyệt đối mỗi file 2025 |

  - **Số khóa:** `Branch_Code` đếm đúng **10** giá trị; số dòng **110.028** (11 dòng trùng).
- **Ảnh:** [CHỤP] S17: Column distribution của `Branch_Code` trước (20 giá trị) và sau Trim (10 giá trị).
- **Chân slide:** Lỗi cài sẵn: GiangVien/Dap_an_Capstone_HatViet.xlsx, sheet Loi_cai_san (chỉ giảng viên) · Ảnh: file mẫu giảng viên

**Lời giảng:**
> *(→ làm từng bước, nhìn Column distribution sau mỗi bước)* Mình làm sạch theo thứ tự đã học: **ngày và số trước, mã sau, trùng cuối**. *(→ Branch_Code: bật Column distribution)* Hai mươi giá trị cho mười chi nhánh. Hai mã trông giống hệt nhau trên màn hình, chỉ khác một dấu cách. Trim xong còn đúng mười.
>
> **Câu hỏi cho lớp: vì sao Remove Duplicates phải đứng sau Trim và UPPERCASE?** *(→ chờ)* Hai dòng chỉ khác nhau ở dấu cách cuối hay chữ hoa chữ thường thì chưa bị coi là trùng nếu mình xóa trùng trước. Đứng sau, thì mười một dòng trùng mới lộ ra: một dòng mỗi file 2025.

### Slide 18 · CÔNG CỤ · Lookups và Target · 7'
- **Tên (đỏ):** **Sort → Remove Duplicates** (lookup) · **Transform → Unpivot Columns** (Target) · **Close & Load To → Only Create Connection + Data Model**
- **Mục đích:** Đưa bốn lookup và bảng Target về dạng tidy, mỗi lookup khóa duy nhất, rồi nạp vào Data Model.
- **Trên slide:**
  - **`tblProduct`:** `BK03` trùng khóa: dòng cũ giá vốn **23.000** (`Updated_At` 01/11/2023), dòng hiện hành **25.000** (01/06/2024). Sort giảm dần theo `Updated_At`, rồi Remove Duplicates trên `SKU`.
  - **`Target_2025`:** tiêu đề ở dòng 3, dòng TỔNG CỘNG cuối, tháng dạng cột, HV10 trống tháng 1–8. Bỏ dòng tổng, Promote Headers, **Unpivot** tháng, bỏ null.
  - Lookup và Target: load **Only Create Connection + Add to Data Model**.
  - **Số khóa:** Target sau Unpivot tổng **3.167.400.000**.
- **Ảnh:** [CHỤP] S18: Applied Steps của query Target (Unpivot).
- **Chân slide:** Nguồn: Du_lieu_Capstone/HatViet_Lookups.xlsx · Du_lieu_Capstone/HatViet_Target_2025.xlsx

**Lời giảng:**
> Hai nhóm. Lookup: `tblProduct` có **hai dòng cho BK03**, giá vốn cũ 23.000 và hiện hành 25.000. Nếu để nguyên thì không tạo được quan hệ 1-nhiều. Cách làm của Buổi 4: sort giảm dần theo ngày cập nhật rồi Remove Duplicates, giữ dòng mới nhất.
>
> Target thì khác: tháng nằm trên cột, có dòng tổng ở cuối. Unpivot đưa về một cột Tháng, một cột Target. **Câu hỏi cho lớp: nếu quên bỏ dòng TỔNG CỘNG trước khi Unpivot thì sao?** *(→ chờ)* Target bị tính đôi. Tổng đúng là 3.167.400.000, và đó là số khóa.

### Slide 19 · KHÁI NIỆM · Đối soát và phiếu lý lịch query `Sales` · 3'
- **Trên slide:**
  - **Nhật ký đối soát:** nguồn **110.039** dòng thô → **110.028** sau Remove Duplicates (**11** dòng trùng tuyệt đối, mỗi file 2025 một dòng); doanh thu **5.733.508.000** VNĐ. Khớp số của brief.
  - **Phiếu lý lịch** (bước · học ở · vì sao có · nếu thiếu, sau Refresh thấy gì):

| # | Bước | Học ở | Vì sao có | Nếu thiếu |
|---|---|---|---|---|
| 1 | From Folder, Combine, **tham số** `DataFolder` | B4 | Gom 12 file; đổi máy không sửa query | Lỗi không tìm thấy nguồn khi đổi máy |
| 2 | Using Locale `Order_Time` | B4 | Ngày dạng chữ Việt Nam | Ngày đảo tháng/ngày hoặc lỗi |
| 3 | Using Locale `Unit_Price` | B4 | `"45.000"` | Giá thành 45 thay vì 45.000 |
| 4 | **Trim** `Branch_Code` | B4 | 18 dòng/file dính dấu cách | 20 mã chi nhánh; Merge không khớp |
| 5 | **UPPERCASE** `SKU` | B4 | 5 dòng/file viết thường | Dòng bán không nối được `tblProduct` |
| 6 | **Remove Duplicates** (sau 4, 5) | B4 | 1 dòng trùng/file 2025 | Dòng và doanh thu đếm đôi |
| 7 | `tblProduct`: giữ `Updated_At` mới nhất | B4, B5 | `BK03` trùng khóa | Không tạo được quan hệ 1-\*; giá vốn sai |
| 8 | Target: bỏ dòng tổng, **Unpivot** | B4 | Dòng 3 là tiêu đề, tháng dạng cột | Target gấp đôi hoặc không nối Calendar |

- **Ảnh:** [CHỤP] S19: khung Applied Steps của query `Sales` đủ các bước, đổi tên bước cho đọc được.
- **Chân slide:** Ảnh: file mẫu giảng viên · Số đối soát: Brief/Capstone_Brief_HatViet.pdf (mục "Số tự đối chiếu")

**Lời giảng:**
> Đây là **phiếu lý lịch** của query `Sales`, đủ tám bước, và tất cả đều từ Buổi 4. Cột cuối là cột hữu ích nhất: khi Refresh ra số lạ, các bạn nhìn triệu chứng rồi đối chiếu lên bước. Hai mươi mã chi nhánh thay vì mười: Trim đã bị bỏ, hoặc nằm sau Remove Duplicates.
>
> Phần chốt của bước hai: **ghi nhật ký đối soát vào file**, 110.039 xuống 110.028, mười một dòng trùng, kèm lý do. Đây là điều rubric C2 Level 4 gọi là "dòng bị loại được ghi chú kèm lý do". Lát nữa bài kiểm tra Refresh sẽ cần chính con số này.

### Slide 20 · CÔNG CỤ · Nạp vào Data Model, tạo Calendar · 7'
- **Tên (đỏ):** **Power Pivot → Manage → Diagram View** · **Calendar**: bảng ngày liên tục, đánh dấu **Mark as Date Table**
- **Mục đích:** Có đủ bảng trong Data Model và một Calendar phủ hết dải thời gian, kể cả tháng sắp thêm.
- **Trên slide:**
  - Bảng trong Data Model: `Sales` (fact), `tblProduct`, `tblBranch`, `tblChannel`, `tblCustomer`, `Target_2025` (fact thứ hai), `Calendar`.
  - **Calendar liên tục từ 01/01/2024 đến 31/12/2025:** phủ cả tháng 12/2025 để file tháng mới vào không ra ngoài Calendar (Slide 28).
  - `Sales` có thêm cột **ngày** (bỏ giờ của `Order_Time`) để nối Calendar.
- **Ảnh:** [CHỤP] S20: Diagram View với 7 bảng chưa nối.
- **Chân slide:** Ảnh: file mẫu giảng viên (Power Pivot, Diagram View)

**Lời giảng:**
> *(→ nạp lookup và Target vào Data Model; tạo Calendar)* Bảy bảng. Hai fact: `Sales` ở grain từng dòng bán, `Target_2025` ở grain chi nhánh theo tháng. Mình đặt Calendar phủ hết năm 2025, không dừng ở tháng 11: nếu dừng ở tháng 11, tháng 12 sẽ lọt ra ngoài và Refresh ra số thiếu mà không báo lỗi. Đó là cái bẫy rất khó thấy.

### Slide 21 · KHÁI NIỆM · Star schema của Hạt Việt · 8'
- **Trên slide:** Quan hệ (đều 1-\*, bộ lọc chảy từ lookup xuống fact):

| Từ (lookup, duy nhất) | Đến (fact) | Cột nối |
|---|---|---|
| `tblProduct` | `Sales` | `SKU` |
| `tblBranch` | `Sales` và `Target_2025` | `Branch_Code` |
| `tblChannel` | `Sales` | `Channel_Code` |
| `tblCustomer` | `Sales` | `Customer_ID` |
| `Calendar` | `Sales` (ngày) và `Target_2025` (ngày đầu tháng) | Ngày |

  - **`Target_2025` chỉ nối qua `tblBranch` và `Calendar`**, nên không lọc được theo Product (C3 Level 4).
  - **Ẩn khỏi client tools:** các cột khóa, cột kỹ thuật.
  - **`Customer_ID` trống** = khách không dùng thẻ: giữ nguyên, nối vào `tblCustomer` thành dòng (Blank), không phải lỗi.
  - **Số khóa:** Pivot Chi nhánh × Doanh thu, tổng bằng **5.733.508.000**; Pivot Chi nhánh × Target, tổng **3.167.400.000**; kéo `Product_Name` vào cùng Target thì mọi sản phẩm cùng một giá trị.
- **Ảnh:** [VẼ] sơ đồ ngôi sao với hai fact; [CHỤP] S21: Diagram View sau khi nối.
- **Chân slide:** Ảnh: file mẫu giảng viên (Diagram View)

**Lời giảng:**
> *(→ kéo từng quan hệ trong Diagram View)* Năm quan hệ, đều từ lookup xuống fact. Điều khác Buổi 5: **hai fact dùng chung lookup**, và `Target_2025` chỉ có hai đường nối. *(→ kiểm bằng Pivot: kéo Product_Name cùng Target)* Mọi sản phẩm hiện cùng một con số. Không phải lỗi: bảng Target không biết sản phẩm là gì. Đây là câu mà rubric C3 Level 4 muốn các bạn giải thích được.

### Slide 22 · CÔNG CỤ · Measure theo tầng · 10'
- **Tên (đỏ):** **Power Pivot → Calculation Area** · **Measures → New Measure** (cú pháp DAX: `SUMX`, `DISTINCTCOUNT`, `CALCULATE`, `DIVIDE`, `RELATED`)
- **Mục đích:** Viết KPI một lần, tái sử dụng ở mọi chiều; KPI tỷ lệ luôn là tổng chia tổng.
- **Trên slide (theo định nghĩa của khách trong brief):**

| Tầng | Measure | Định nghĩa |
|---|---|---|
| Cơ sở | `Total Revenue` | `Qty × Unit_Price × (1 − Discount_Pct/100)`, **Unit_Price lấy từ Sales** |
| Cơ sở | `Total COGS` | `Qty × Unit_Cost` (từ `tblProduct`) |
| Cơ sở | `Total Commission` | Doanh thu của đơn × `Commission_Rate` của kênh |
| Cơ sở | `Orders` | Đếm `Order_ID` khác nhau |
| Cơ sở | `Total Target` | Tổng `Target_2025` |
| Dẫn xuất | `AOV` | `Total Revenue ÷ Orders` |
| Dẫn xuất | `GM %` | `(Revenue − COGS) ÷ Revenue` |
| Dẫn xuất | `Net GM %` | `(Revenue − COGS − Commission) ÷ Revenue` |
| Dẫn xuất | `Revenue vs Target %` | `Total Revenue ÷ Total Target` |
| So sánh | `Revenue YoY %` | `CALCULATE` với cùng kỳ năm trước |
| So sánh | `Revenue LFL YoY %` | Như YoY nhưng bỏ chi nhánh khai trương trong năm |

- **Ảnh:** [CHỤP] S22: Calculation Area với các measure (hoặc hộp Measure Settings của `Net GM %`).
- **Chân slide:** Định nghĩa: Brief/Capstone_Brief_HatViet.pdf (mục "Thuật ngữ nghiệp vụ")

**Lời giảng:**
> *(→ viết từng measure; bắt đầu từ cơ sở)* Hai quy tắc dẫn đường. **Một:** Revenue tính từ `Unit_Price` trong bảng Sales, không lấy giá ở lookup. Giá thực tế lúc bán khác giá niêm yết hiện hành, nhất là sau khi cà phê tăng giá 5% từ 01/07/2025. **Hai:** mọi tỷ lệ là tổng chia tổng. `Net GM %` là biên sau hoa hồng nền tảng, đây là KPI mà thư khách hàng thực sự hỏi khi nói "lợi nhuận có tăng theo không".
>
> **Câu hỏi cho lớp: vì sao `AOV` không viết `AVERAGE` của giá trị đơn?** *(→ chờ)* Trung bình của trung bình bị lệch, còn đơn nhiều dòng thì AVERAGE trên dòng không bằng AOV theo đơn.

### Slide 23 · THỰC HÀNH · KPI Definition Card và đối soát bằng cách tính thứ hai · 10'
- **Trên slide:**
  1. Tạo sheet **KPI_Cards**: mỗi KPI một thẻ (công thức · grain · dimensions · target).
  2. **Đối soát tháng 1/2025** với cách tính thứ hai (SUMIFS hoặc số nguồn):

| Chỉ tiêu tháng 1/2025 | Số khóa |
|---|---|
| Doanh thu | **236.751.800** |
| Số đơn | **2.772** |
| AOV | **85.408** |
| COGS | **78.462.000** |
| GM % | **66,9%** (0,6686) |
| Hoa hồng | **6.758.295** |
| GM % sau hoa hồng | **64,0%** (0,6400) |
| Target | **273.400.000** |
| Revenue vs Target % | **86,6%** ✘ (dưới 90%) |

  3. **Phép thử của giảng viên:** lọc một danh mục, tính tay AOV hoặc GM% (tổng doanh thu ÷ tổng số đơn của danh mục đó) để so với measure.
- **Kiểm tra:** ít nhất một KPI khớp với cách tính thứ hai; mỗi KPI có thẻ khớp với measure.
- **Ảnh:** [CHỤP] S23: sheet `KPI_Cards` có một thẻ và ô đối soát.
- **Chân slide:** Số khóa: GiangVien/Dap_an_Capstone_HatViet.xlsx (sheet KPI_Tham_chieu; chỉ giảng viên)

**Lời giảng (giao bài):**
> *(→ giảng viên làm một thẻ mẫu cho `Net GM %`, học viên làm các thẻ còn lại)* Mười phút. Mỗi KPI một thẻ, rồi đối soát tháng 1. Số khóa nằm trên slide. **Lệch ở đâu thì khoanh ở đó, đừng sửa số.** Hai chỗ hay lệch: dùng giá ở lookup thay vì `Unit_Price` trong Sales, và quên cộng hoa hồng theo kênh.
>
> Phép thử C4 mình sẽ làm với bài nộp của các bạn. Mình làm mẫu ngay bây giờ: lọc một danh mục, lấy tổng doanh thu chia số đơn tính tay, so với AOV của measure. Lệch là Level 2, kể cả khi mọi KPI dạng tổng đều đúng.

### Slide 24 · KHÁI NIỆM · Bố cục cho Ban điều hành và quy tắc RAG · 5'
- **Trên slide:** Thứ bậc **KPI → Trend → Detail**, 5–8 visual, mỗi visual trả lời đúng một câu của brief.

| # | Visual | Nguồn | Trả lời |
|---|---|---|---|
| 1 | Hàng thẻ KPI (Doanh thu · Đơn · AOV · GM % · Net GM %) kèm mốc target, RAG | `CUBEVALUE` | Q1 |
| 2 | Combo: Actual (cột) vs Target (đường nét đứt) theo tháng | PivotChart | Q1, Q2 |
| 3 | Bar: Revenue vs Target % theo chi nhánh, màu RAG | PivotChart | Q2 |
| 4 | Line: GM % trước và sau hoa hồng theo kênh, theo tháng | PivotChart | Q3 |
| 5 | Cột: YoY toàn chuỗi so với like-for-like, T9–T11 | `CUBEVALUE` | Q4 |

- **Quy tắc RAG:** ✔ Đạt ≥ 100% · ▲ Cảnh báo 90% đến dưới 100% · ✘ Không đạt dưới 90%. Luôn kèm biểu tượng và chữ, không dùng màu đơn độc.
- **Ảnh:** [VẼ] phác bố cục năm khối.

**Lời giảng:**
> Trước khi bấm gì, mình phác bố cục. Hàng trên cùng là thẻ KPI, để năm giây là đủ biết đạt hay chưa. Dưới là xu hướng, dưới nữa là chi tiết. Năm visual, năm câu hỏi: **không visual nào mồ côi, không câu hỏi nào thiếu visual**. Visual nào không trả lời câu nào của brief thì bỏ.

### Slide 25 · CÔNG CỤ · Dựng dashboard: Pivot, Slicer, CUBEVALUE · 10'
- **Tên (đỏ):** **Insert → PivotChart (Data Model)** · **Insert → Slicer / Timeline** · **Report Connections** · hàm `CUBEVALUE`
- **Mục đích:** Một trang chạy theo một Slicer; mọi con số lấy từ measure, không có công thức KPI ở tầng hiển thị.
- **Trên slide:**
  - Slicer **Tháng** và **Chi nhánh**; nối vào mọi Pivot qua **Report Connections**.
  - Thẻ KPI: `CUBEVALUE("ThisWorkbookDataModel","[Measures].[Total Revenue]", …Slicer…)`; mức đạt = giá trị ÷ target; nhãn bằng `IF`.
  - Gridline tắt, tiêu đề chart là **câu kết luận**.
  - **Số khóa:** chọn tháng 1/2025: thẻ Doanh thu **236.751.800**, **86,6%** ✘; chọn tháng 3/2025: **97,9%** ▲.
- **Ảnh:** [CHỤP] S25: dashboard đang dựng với hàng thẻ KPI và Slicer.
- **Chân slide:** Ảnh: file mẫu giảng viên (sheet Dashboard)

**Lời giảng:**
> *(→ dựng từng khối theo thứ tự trên slide)* Thao tác này các bạn đã làm ở Buổi 6 với MCI Mart, nên mình đi nhanh. Chỗ cần dừng: **Report Connections**. Slicer chỉ nối với Pivot nào bạn tích; Pivot không tích sẽ đứng yên khi lọc và người xem không biết. Kiểm bằng cách chọn tháng 3: các thẻ phải đổi cùng lúc.
>
> *(→ chỉ số khóa)* Tháng 1 đạt 86,6%, thẻ đỏ có dấu ✘. Tháng 3 đạt 97,9%, thẻ vàng có dấu ▲. Tháng 2 đạt 105,4%, thẻ xanh có dấu ✔. Ba tháng liền nhau, ba trạng thái. Nhớ con số này, lát nữa mình hỏi vì sao.

### Slide 26 · CÔNG CỤ · Phát hành: ẩn, khóa, tự refresh · 5'
- **Tên (đỏ):** **Right-click sheet → Hide** · **Review → Protect Sheet** (bỏ *Locked* của Slicer; tick *Use PivotTable & PivotChart*) · **Connection Properties → Refresh data when opening the file**
- **Mục đích:** Dashboard sẵn sàng gửi đi (C5 Level 4): người xem không phải hiểu cách dựng.
- **Trên slide:** Ẩn sheet kỹ thuật (query, Data Model, `KPI_Cards` nếu cần) · Protect Sheet cho `Dashboard` · bật refresh on open · **alt text** cho chart.
- **Ảnh:** [CHỤP] S26: hộp Protect Sheet, tick Use PivotTable & PivotChart.
- **Chân slide:** Ảnh: file mẫu giảng viên · Review → Protect Sheet

**Lời giảng:**
> Ba việc cuối trước khi gửi. Ẩn sheet kỹ thuật. Protect Sheet, nhưng nhớ mở khóa Slicer, nếu không người xem không bấm được gì. Bật Refresh on open. Lưu ý: Excel **không tự refresh theo lịch**; nếu Ban điều hành cần dữ liệu tự cập nhật hằng ngày thì đó là lúc cần Power BI.

### Slide 27 · THỰC HÀNH · Insight SCR từ dashboard (hai câu chuyện làm mẫu) · 9.5'
- **Trên slide:** Mỗi insight: **S**ituation (con số có mốc) → **C**omplication (nguyên nhân đã kiểm chứng bằng thao tác trên dashboard) → **R**esolution (đề xuất cho đúng người xem). Trả lời "vậy thì sao?".
  - **Mẫu 1, kênh giao hàng (Q3):**
    - S: Tỷ trọng doanh thu kênh giao hàng tăng từ **11,8%** (T1/2025) lên **34,0%** (T11/2025).
    - C: GM % trước hoa hồng tăng từ **66,9%** lên **69,0%**, nhưng sau hoa hồng (22–25%) giảm từ **64,0%** xuống **60,8%**. AOV tháng 11: GRAB **106.030**, SHOPEE **105.413**, DINE **87.483**, TAKE **81.580**.
    - R: Đàm phán hoa hồng, giá menu riêng cho app, giới hạn voucher; theo dõi biên **sau** hoa hồng, không chỉ doanh thu. Gửi Giám đốc Vận hành.
  - **Mẫu 2, HV10 khai trương (Q4):**
    - S: YoY toàn chuỗi tháng 11 là **26,9%**, nhưng bỏ HV10 chỉ còn **16,4%**.
    - C: HV10 Cần Thơ khai trương 01/09/2025 nên không có cùng kỳ; đạt target T9 **64,8%** · T10 **94,4%** · T11 **113,5%**. YoY toàn chuỗi T9 **21,3%** vs like-for-like **15,5%**; T10 **15,7%** vs **7,4%**.
    - R: Báo cáo hai số (toàn chuỗi và like-for-like); theo dõi HV10 theo đường tăng dần, không so với chi nhánh trưởng thành.
  - **Hai câu chuyện khác nằm trong dữ liệu.** Mình không nói. Gợi ý từ thư khách hàng: "vài thay đổi trong menu", và hỏi "chi nhánh nào dưới 90% target, và vì sao?".
- **Ảnh:** [VẼ] khung SCR hai cột.

**Lời giảng:**
> *(→ thao tác trên dashboard khi nói, không đọc slide)* Mẫu một. Tỷ trọng kênh giao hàng từ 11,8% lên 34%: đó mới chỉ là con số. **"Vậy thì sao?"** *(→ chọn kênh trong Slicer, mở Net GM %)* Biên trước hoa hồng tăng, biên sau hoa hồng giảm. Doanh thu đẹp hơn mà lợi nhuận mỏng hơn: đúng nỗi lo trong thư của khách. Đề xuất gửi đúng người: Giám đốc Vận hành.
>
> Mẫu hai. YoY 26,9% nghe rất tốt, cho đến khi bỏ HV10. *(→ chọn bỏ HV10 trên Slicer Chi nhánh)* 16,4%. Gần mười điểm phần trăm là do chi nhánh mới. Nên báo hai số.
>
> Điều mình để lại cho các bạn: dữ liệu này còn **hai câu chuyện nữa** mà mình không đụng. Mỗi bạn tự tìm khi làm bài nộp. Câu insight giỏi là câu bạn đã kiểm chứng bằng thao tác trên dashboard, không phải câu mình đưa.

### Slide 28 · THỰC HÀNH · Bài kiểm tra Refresh (chấm C2) · 10'
- **Mục đích:** Chứng minh pipeline chạy lại không cần sửa tay khi có dữ liệu tháng mới.
- **Trên slide (6 bước):**
  1. **Ghi trước** số hiện tại của query `Sales`: **110.028** dòng, **5.733.508.000** VNĐ.
  2. Giảng viên đưa file **`Sales_2025-12.csv`** (tháng 12/2025, chưa ai từng thấy).
  3. Thả vào **đúng folder Sales** mà tham số `DataFolder` đang trỏ tới.
  4. **Data → Refresh All.** Không mở Power Query Editor, không sửa bước nào.
  5. Ghi lại số dòng và tổng doanh thu mới. Kết quả đúng: **116.127 dòng**, **6.071.589.500 VNĐ** (tháng 12 thêm 6.099 dòng, 338.081.500 VNĐ).
  6. Báo một trong ba: **chạy sạch và số khớp** · **báo lỗi** · **chạy nhưng số khác**.
- **Chấm:** chạy sạch, số khớp, không sửa tay → **C2 Level 3**. Cần sửa tay dù một bước → **Level 2**. Có tham số và nhật ký đối soát → hướng tới Level 4.
- **Dải dòng chảy [VẼ]:** `Folder Sales (12 CSV) ▶ [Sales_2025-12.csv] ▶ Query Sales ▶ Data Model ▶ Measure ▶ Dashboard` (đậm "Query Sales").
- **Ảnh:** [CHỤP] S28a: folder `Sales` có 13 file, `Sales_2025-12.csv` tô viền; S28b: Queries & Connections sau Refresh, `Sales` hiện **116.127 rows loaded**.
- **Chân slide:** File giảng viên: GiangVien/New_Month/Sales_2025-12.csv · Nguồn chuẩn: Du_lieu_Capstone/Sales/

**Lời giảng:**
> Bài kiểm tra này cố ý đơn giản. Bước một, **ghi số trước**: nếu không ghi, lát nữa các bạn không biết Refresh đã làm gì. *(→ đưa file Sales_2025-12.csv cho lớp)* Đây là dữ liệu tháng 12, các bạn chưa thấy. Thả vào folder, Refresh All, ngồi yên. *(→ đi vòng, không giúp; ghi kết quả từng người)*
>
> **Câu hỏi cho lớp sau khi mọi người xong: file tháng 12 có cùng ba lỗi như các file cũ không?** *(→ chờ)* Có: 18 dòng mã chi nhánh dính dấu cách, 5 dòng mã sản phẩm viết thường, 1 dòng trùng. Pipeline đúng thì không cần ai nhắc, vì Trim, UPPERCASE, Remove Duplicates đã nằm sẵn trong query. Đây là điều "tự động hóa" (D3) nghĩa là gì.
>
> *(→ ai báo lỗi: đọc thông báo, đối chiếu phiếu lý lịch ở Slide 19, sửa **trong query**, không sửa trên sheet; ai ra 116.138 thì 11 dòng trùng chưa bị loại)* Còn một việc cuối: các bạn **ghi số trước và sau vào nhật ký đối soát** của bài nộp. Đó là bằng chứng C2 mà mình chấm.

---

## Phần 3 — Tổng kết và giao bài nộp (20 phút · slide 29–33)

### Slide 29 · CHIA PHẦN · 0.3'
- **Trên slide:** MCI / **3. Giao bài nộp, cách chấm và lộ trình tiếp theo**

**Lời giảng:**
> Phần cuối. Các bạn đã thấy cả dự án chạy một vòng. Giờ mình nói rõ các bạn nộp gì, chấm thế nào, và đi tiếp đâu.

### Slide 30 · KHÁI NIỆM · Bài nộp và checklist tự kiểm · 6.7'
- **Trên slide:**
  - **Nộp:** `B7_<HoTen>.xlsx`, làm cá nhân, hoàn thiện ở nhà từ phần đã dựng cùng lớp. Nộp tại hocvien.mcivietnam.com. **Hạn nộp: giảng viên báo cuối buổi.**
  - **Trong file:** sheet `Brief` · các query Power Query · Data Model và explicit measure · `KPI_Cards` (thẻ định nghĩa từng KPI) · ghi chú đối soát (số dòng, tổng doanh thu, số trước và sau Refresh) · `Dashboard` 5–8 visual · sheet `Insight` (SCR kèm đề xuất).
  - **Checklist tự kiểm (6 phép thử):**

| Tiêu chí | Phép thử 1 phút | Level 3 khi |
|---|---|---|
| **C1** | Mỗi câu hỏi có chỉ số · chiều · thời gian · mốc so sánh; mỗi visual trả lời một câu | Không visual nào mồ côi |
| **C2** | Thả thêm một file, Refresh | Không lỗi; số khớp nguồn |
| **C3** | Lọc theo Branch, Channel, Product: số đúng không? | Star schema, 1-\*, Calendar liên tục |
| **C4** | Lọc một danh mục, tính tay AOV hoặc GM% | Khớp measure; mỗi KPI có thẻ |
| **C5** | Bài kiểm tra 5 giây | KPI chính, RAG có biểu tượng, Slicer lọc mọi visual |
| **C6** | Mỗi insight tự hỏi "vậy thì sao?" | Con số có mốc → nguyên nhân đã kiểm chứng → đề xuất |

  - **Hai câu chuyện còn lại:** tìm bằng Pivot và measure đã có; không cần công cụ mới.
- **Ảnh:** [VẼ] danh sách sheet của file nộp.
- **Chân slide:** Rubric tự đánh giá: Brief/Capstone_Brief_HatViet.pdf (mục "Rubric tự đánh giá")

**Lời giảng:**
> Một file duy nhất, các bạn đã nộp kiểu này ở các buổi trước. Mình nhấn hai điều. **Một:** phần nào của bài nằm trong Power Query, Data Model hay measure, mình cần thấy được bằng chữ ở đâu đó: sheet `KPI_Cards` ghi tên measure và định nghĩa, sheet ghi chú đối soát ghi số. Mình chấm trên những gì có thể đọc ra. **Hai:** insight viết trong sheet `Insight` hoặc text box đều được, nhưng phải có đề xuất cho đúng người.
>
> Bảng sáu phép thử là rubric các bạn đã có, viết lại thành hành động. Ưu tiên của các bạn: C2 và C5 là điều kiện bắt buộc để hoàn thành khóa. Làm hai tiêu chí đó chắc trước.

### Slide 31 · KHÁI NIỆM · Cách chấm: D1–D4, Level và nộp lại · 5'
- **Trên slide:**

| Năng lực | Qua sản phẩm | Chấm ở |
|---|---|---|
| **D1** Bắt đầu từ câu hỏi | Brief có câu hỏi đo lường được | C1 |
| **D2** Hoài nghi và đối soát | Số dòng, tổng, tính tay, số trước/sau Refresh | C2, C4 |
| **D3** Tự động hóa | Query, tham số, Refresh không sửa tay | C2 |
| **D4** Truyền đạt insight | SCR, kiểm chứng, đề xuất | C6 |

  - **Hoàn thành khóa, Level 3 Builder:** không tiêu chí nào Level 1, **C2 ≥ 3**, **C5 ≥ 3**.
  - **Level 4 Modeler:** đạt Builder, **C3 = 4**, **C4 = 4**.
  - **Chưa hoàn thành:** được **nộp lại một lần** sau khi nhận phản hồi.
  - **Trọng số:** C1 10% · C2 20% · C3 15% · C4 20% · C5 20% · C6 15%.
- **Ảnh:** [VẼ] bốn năng lực, ba mức kết quả.

**Lời giảng:**
> Bốn năng lực này là thứ khóa học muốn để lại, không phải các nút bấm. Nút bấm đổi theo phiên bản Excel; thói quen hỏi và đối soát thì không.
>
> Mình chấm **sản phẩm, không chấm xuất phát điểm**. Bạn mới học Excel mà đạt Level 3 ở mọi tiêu chí thì hoàn thành khóa ngang bạn đã có kinh nghiệm. Ai chưa đạt thì nộp lại một lần sau phản hồi, nên đừng coi bài nộp là kỳ thi một lần. *(→ báo thời hạn nhận kết quả và thời hạn nộp lại theo lịch giảng viên chốt)*

### Slide 32 · KHÁI NIỆM · Lộ trình tiếp theo · 4'
- **Trên slide:**

| Hướng | Nội dung | Từ khóa này đi tiếp thế nào |
|---|---|---|
| **Power BI** | Workspace, gateway, **scheduled refresh**, row-level security, bookmarks, drillthrough, Copilot | Power Query, Data Model, DAX **chuyển thẳng** sang Power BI |
| **Thống kê suy luận** | Phân phối chuẩn, CLT, khoảng tin cậy, kiểm định giả thuyết; hồi quy tuyến tính | Mean, Median, StDev (B2), Histogram, Correlation, Trendline (B6) |
| **Analytics nâng cao** | Goal Seek, Scenario Manager, Solver, Monte Carlo, phát hiện outlier | Forecast Sheet và giới hạn của dự báo (B6) |
| **Power Query / DAX nâng cao** | Dữ liệu bán cấu trúc (JSON), semi-additive measure | B4, B5 |

- **Khi Excel hết đường:** Excel **không tự refresh theo lịch**; nhiều người xem, dữ liệu lớn, phân quyền theo dòng thì cần Power BI.
- **Chứng chỉ:** MO-211 (Excel Expert) cần tự học thêm macro, hàm tài chính, Consolidate, quản lý phiên bản workbook. PL-300 cần Power BI Desktop/Service.
- **Ảnh:** [VẼ] sơ đồ lộ trình.

**Lời giảng:**
> Khóa này dạy Excel **cho BI**, không phải toàn bộ Excel. Nếu các bạn muốn đi tiếp, **Power BI** là bước tự nhiên nhất: Power Query, Data Model và DAX hôm nay chuyển sang gần như nguyên vẹn. Phần phải học thêm là phần Excel không có: refresh theo lịch, chia sẻ, phân quyền theo dòng. Nếu thích phần dự báo, **thống kê suy luận** là hướng thứ hai, vì để hiểu dải tin cậy các bạn cần khoảng tin cậy và kiểm định. Còn nếu nhắm chứng chỉ: MO-211 cần tự học thêm macro và vài hàm tài chính; PL-300 cần Power BI Service.

### Slide 33 · TỔNG KẾT · Một điều bạn sẽ làm khác từ tuần sau · 4'
- **Trên slide:** *"Từ tuần sau, ở công việc của mình, việc đầu tiên tôi sẽ làm khác là ___."* (1 câu, 1 phút, rồi đọc nhanh)
- **Ba điều mang theo:** **Câu hỏi trước, công cụ sau** · **Đối soát trước khi tin** · **"Vậy thì sao?" trước khi kết luận**
- **Ảnh:** [VẼ] khung điền câu.

**Lời giảng:**
> Viết một câu, một phút: từ tuần sau ở chỗ làm, việc đầu tiên bạn làm khác là gì? *(→ chờ; gọi 3–4 bạn đọc; ghi lại các câu để dùng cho khóa sau)* Mình chốt bằng ba điều mà nếu quên hết kỹ thuật các bạn vẫn nên giữ: câu hỏi trước, công cụ sau; đối soát trước khi tin; và hỏi "vậy thì sao?" trước khi kết luận. Cảm ơn các bạn đã đi hết bảy buổi. Hẹn gặp ở bài nộp.

---

## Phụ lục kịch bản

### Kiểm tra thời lượng

| Phần | Slide | Phút | Timetable B7 (đề xuất) |
|---|---|---|---|
| 0 Mở đầu | 1–2 | 2 | (nằm trong 20 phút ôn tập) |
| 1 Ôn tập | 3–12 | 18 | 20 (cùng Phần 0) |
| 2 Dựng mẫu cùng lớp + Refresh | 13–28 | 110 | 100 dựng mẫu + 10 Refresh |
| 3 Tổng kết, giao bài nộp | 29–33 | 20 | 20 |
| **Tổng** | **33** | **150** | **150** |

Chi tiết Phần 1: 0.3 + 3 + 2.5 + 4 + 3 + 1.5 + 4 × 0.9 = 18,0. Phần 2: 0.5 + 5 + 5 + 7 + 8 + 7 + 3 + 7 + 8 + 10 + 10 + 5 + 10 + 5 + 9.5 = **100**, cộng Slide 28 là 10 = 110. Phần 3: 0.3 + 6.7 + 5 + 4 + 4 = 20.

**Chỗ dễ lố giờ:** Slide 17 (làm sạch), Slide 22 (viết 11 measure), Slide 25 (dựng dashboard). Lớp chậm: bỏ visual 4–5 ở Slide 24–25 (giữ 3 visual), viết sẵn nửa số measure dẫn xuất ở Slide 22, hoặc dừng ở số khóa rồi tiếp từ bản dựng sẵn. Phần 1 rút gọn được 3 phút (gộp Slide 7–8, bỏ Question 2–3).

### Lỗi thường gặp → cách xử lý

| Lỗi | Dấu hiệu | Xử lý | Slide |
|---|---|---|---|
| Đường dẫn folder gõ cứng trong query | Refresh báo không tìm thấy nguồn khi mở trên máy khác | Dùng Parameter `DataFolder` | 16, 28 |
| Using Locale chưa đặt | Ngày đảo, giá 45 thay vì 45.000 | Đổi kiểu cột bằng Using Locale vi-VN | 17 |
| Trim hoặc UPPERCASE nằm sau Remove Duplicates | Số dòng cao hơn 110.028 (hoặc 116.127 sau Refresh) | Đổi thứ tự bước | 17, 19 |
| Còn bước Changed Type tự động | Refresh lỗi khi tên cột đổi | Xóa bước Changed Type tự động | 16 |
| Lookup `BK03` trùng khóa | Không tạo được quan hệ 1-\* | Sort giảm dần `Updated_At` + Remove Duplicates | 9, 18 |
| Quên bỏ dòng TỔNG CỘNG của Target | Target tổng ra gấp đôi | Bỏ dòng tổng trước khi Unpivot | 18 |
| Calendar dừng ở tháng 11 | Tháng 12 mới vào không có trong Calendar, số thiếu mà không báo lỗi | Calendar phủ đến 31/12/2025 | 20, 28 |
| Dùng giá ở lookup thay vì `Unit_Price` của Sales | Doanh thu lệch số khóa | Revenue tính từ `Sales[Unit_Price]` | 22, 23 |
| KPI tỷ lệ dùng AVERAGE | AOV hoặc GM% lệch so với tính tay | Viết lại tổng ÷ tổng bằng `DIVIDE` | 10, 22 |
| Target kéo theo Product ra số lặp | Mọi sản phẩm cùng một giá trị | Giải thích grain; chỉ lọc Target theo Branch, Calendar | 11, 21 |
| Slicer không nối mọi Pivot | Một phần dashboard không đổi khi lọc | Report Connections | 25 |
| Slicer bị khóa sau Protect Sheet | Người xem không bấm được | Bỏ *Locked* của Slicer; tick *Use PivotTable & PivotChart* | 26 |
| Insight chỉ mô tả | "Doanh thu tháng 11 là 4,3 tỷ" | Hỏi "vậy thì sao?"; yêu cầu thao tác kiểm chứng | 27 |
| Bài nộp không đọc được bằng chữ | Measure, bước Power Query chỉ nằm trong Data Model | Ghi vào `KPI_Cards` và ghi chú đối soát | 30 |

### Ghi chú chấm (hiệu chuẩn, theo `Rubric_B7_Capstone.md`)

- **C2:** chấm theo kết quả Refresh thật (Slide 28) và số trước/sau ghi trong nhật ký đối soát, không theo lời kể.
- **C4:** lọc một danh mục, tính tay AOV hoặc GM% để so. **C3 và C4 chấm độc lập**, không trừ hai lần một lỗi gốc.
- **C6:** hỏi "vậy thì sao?". Nguyên nhân chưa kiểm chứng trên dashboard vẫn chỉ Level 2. Hai câu chuyện **đã làm mẫu trên lớp** (#1 kênh giao hàng, #3 HV10) chấm theo chất lượng SCR; hai câu **chừa lại** (#2, #4) mới chấm việc tự phát hiện.
- **C1 thường bị chấm cao:** câu hỏi chưa có mốc so sánh là Level 2.
- **C5 Level 4** cần dấu hiệu chủ đích (chú thích điểm bất thường, sẵn sàng phát hành); nhiều màu và hiệu ứng **không** phải Level 4.
- **Lớp trình độ hỗn hợp:** chấm sản phẩm, không chấm xuất phát điểm hay công sức.
- **Chấm bằng Cowork:** theo `CLAUDE.md`, Cowork đọc được cả text box nên chấm cả số liệu lẫn insight. **Chưa kiểm** Cowork có đọc được Data Model, công thức measure và Applied Steps trong file hay không; nếu không, C2/C3/C4 chỉ chấm được trên phần bài nộp ghi bằng chữ (Slide 30). Thử trên một file thật trước khi dựa vào.

### Hai câu chuyện chừa lại: đáp án để trả nhận xét

Không chiếu trên lớp. Dùng khi chấm C6 và trả nhận xét (nguồn: `GiangVien/Dap_an_Capstone_HatViet.xlsx`, sheet `Cau_chuyen`).

| # | Câu chuyện | Bằng chứng | Công cụ phát hiện | Tầng gợi ý | Đề xuất hợp lý |
|---|---|---|---|---|---|
| 2 | **Bão miền Trung 07–20/10/2025**: HV04, HV05, HV06 đóng cửa 07–09/10, hạn chế đến 20/10 | Đạt target tháng 10: HV04 73,9% · HV05 86,1% · HV06 75,5%; còn lại 107,4%. Tháng 11: 106,2% · 107,6% · 100,9% | Pivot Chi nhánh × Tháng, drill xuống ngày; Revenue vs Target % theo Region | 2 → 3 | Không kết luận chi nhánh kém; ghi nhận sự kiện, cân nhắc điều chỉnh target, kế hoạch dự phòng mùa bão |
| 4 | **Cold Brew ra mắt 01/06/2025** ăn một phần vào Cà phê sữa đá | Tỷ trọng trong Cà phê T6 7,0% → T11 22,0%; CF02 30,8% (T5) → 19,5% (T11); GM% nhóm Cà phê 71,7% (T6) → 73,6% (T11) | Pivot Sản phẩm × Tháng, % of Column Total; measure GM% theo nhóm | 3 → 4 | Đẩy mạnh Cold Brew (biên cao); cân nhắc cannibalization khi định giá và khuyến mãi |

**Hai câu chuyện đã làm mẫu** (#1 kênh giao hàng, #3 HV10) nằm ở Slide 27. **Hiệu ứng nền (không phải câu chuyện chính):** Tết 10/02/2024 và 29/01/2025 (target lập theo cùng tháng 2024 nên lệch mùa); cà phê tăng giá 5% từ 01/07/2025; cuối tuần cao hơn. Cột "Tầng gợi ý" là gợi ý của người soạn theo Phụ lục F, cần giảng viên duyệt.

### Sổ lần đầu xuất hiện (đối tượng nào dùng ở slide nào, đã được giới thiệu ở đâu)

| Đối tượng | Sinh ra / giới thiệu ở | Dùng ở B7 | Câu giới thiệu đứng trước |
|---|---|---|---|
| `Du_lieu_Capstone/` (Sales, Lookups, Target) | Phát cuối B6; brief | 1, 16–21 | Slide 1: "mở sẵn thư mục Du_lieu_Capstone/" |
| `B7_<HoTen>.xlsx` | **Tạo mới ở Slide 1** (file Excel mới) | 15, 16–30 | Slide 1 |
| `Capstone_Brief_HatViet.pdf` (thư khách, rubric Student-Friendly) | Phát cuối B6 | 2, 14, 30, 31 | Slide 2 chân slide |
| `Sales_2025-12.csv` | **Giới thiệu mới ở Slide 2** (hẹn), đưa ở Slide 28 | 28 | Slide 2: "gần cuối mình thả một file tháng mới" |
| Tham số `DataFolder`, query `Sales` | B4 (From Folder, Parameter); **tạo lại ở Slide 16** | 16–19, 28 | Slide 16: "các bạn đã làm đúng thao tác này ở Buổi 4" |
| Phiếu lý lịch query `Sales` | B4 (từng bước); **tổng hợp ở Slide 19** | 19, 28 | Slide 19: "đây là phiếu lý lịch" |
| Số khóa mỗi bước (110.028, 3.167.400.000, KPI T1…) | **Hẹn ở Slide 13**, trả ở Slide 16–25 | 13, 16–25 | Slide 13 bảng sáu bước |
| `KPI_Cards`, ghi chú đối soát, `Insight`, `Brief` | **Tạo ở Slide 15, 19, 23, 27**; liệt kê ở Slide 30 | 15, 19, 23, 27, 30 | Slide 13 (bảng bước), Slide 30 |
| Hai câu chuyện làm mẫu (#1, #3) | **Hẹn ở Slide 2**, làm ở Slide 27 | 14, 22, 27 | Slide 2 và 13 |
| Hai câu chuyện chừa lại (#2, #4) | **Hẹn ở Slide 2** là "của các bạn" | 27, 30 | Slide 2, 27 |
| 6 câu chuyện MCI Mart | B2–B6 (Phụ lục F) | 7, 8 | Slide 3, 7 |

### Danh sách ảnh cần chụp [CHỤP] (Excel 365 Windows, zoom 100%)

**Chưa chụp.** Toàn bộ ảnh cần **file mẫu của giảng viên** (`GiangVien/B7_Mau_GiangVien.xlsx`, chưa có). Lưu vào `Materials/B7/Images/`.

| Tên file | Nội dung cần chụp | File · sheet · vùng | Slide |
|---|---|---|---|
| S16a_combine_files.png | Hộp Combine Files của folder Sales | File mẫu · Power Query | 16 |
| S16b_parameter.png | Hộp Manage Parameters với `DataFolder` | File mẫu · Power Query | 16 |
| S17_branch_distribution.png | Column distribution `Branch_Code` trước (20 giá trị) và sau Trim (10 giá trị) | File mẫu · Power Query | 17 |
| S18_target_unpivot.png | Applied Steps query Target: bỏ dòng tổng, Promote Headers, Unpivot | File mẫu · Power Query | 18 |
| S19_applied_steps_sales.png | Applied Steps query `Sales` đủ các bước (đổi tên bước cho đọc được) | File mẫu · Power Query | 19 |
| S20_diagram_chua_noi.png | Diagram View 7 bảng chưa nối | File mẫu · Power Pivot | 20 |
| S21_star_schema.png | Diagram View sau khi nối, hai fact | File mẫu · Power Pivot | 21 |
| S22_measures.png | Calculation Area hoặc Measure Settings của `Net GM %` | File mẫu · Power Pivot | 22 |
| S23_kpi_card.png | Sheet `KPI_Cards` có một thẻ và ô đối soát | File mẫu · KPI_Cards | 23 |
| S25_dashboard_dang_dung.png | Dashboard hàng thẻ KPI và Slicer | File mẫu · Dashboard | 25 |
| S26_protect_sheet.png | Hộp Protect Sheet, tick Use PivotTable & PivotChart | File mẫu · Review | 26 |
| S28a_folder_sales.png | Folder `Sales` có 13 file, `Sales_2025-12.csv` tô viền | Windows Explorer | 28 |
| S28b_refresh_116127.png | Queries & Connections sau Refresh: `Sales` **116.127 rows loaded** | File mẫu · Queries & Connections | 28 |

### File chưa có, cần dựng

| File | Công dụng | Ghi chú |
|---|---|---|
| `GiangVien/B7_Mau_GiangVien.xlsx` (tên đề xuất) | Bản dựng mẫu đầy đủ: tập trước, dự phòng, đáp án tham chiếu khi chấm, nguồn chụp ảnh | **Chưa có.** Dựng bằng Excel (macro VBA như B6, theo `CLAUDE.md`); `Dap_an_Capstone_HatViet.xlsx` chỉ có số đối soát, lỗi cài sẵn, câu chuyện và KPI tham chiếu |
| Bản dựng sẵn từng bước (tùy chọn) | Học viên chậm lấy bản cuối mỗi bước để theo kịp số khóa kế | Chưa có; chỉ cần nếu lớp chậm |
| `GiangVien/Phieu_cham_B7.xlsx` hoặc `.docx` (tên đề xuất) | Phiếu chấm 6 tiêu chí cho từng học viên (Course_Plan, mục Hướng dẫn giảng dạy B7) | **Chưa có** |
| Thư mục `Homework/Bai_nop/` và `Cham_bai/` cho B7 | Chỗ tải bài nộp và ghi nhận xét (theo `CLAUDE.md`, mục Chấm bài) | Chưa có; chấm bằng Cowork, không cần `grade_b7.py` |

### Việc còn lại (theo thứ tự)

1. **Duyệt kịch bản** (nhất là Ghi chú so với Course Plan bên dưới).
2. **Dựng file mẫu giảng viên** và **phiếu chấm**. Hai thứ này chặn việc chụp ảnh Slide 16–28 và chặn việc tập trước.
3. **Sửa các tài liệu còn ghi mô hình cũ (thuyết trình, nộp trước Buổi 7):** `Course_Plan.md` (mục Buổi 7, bảng thời lượng, Hướng dẫn giảng dạy B7, Bản đồ Brick), `Rubric_B7_Capstone.md` (C6 "Insight & Thuyết trình", Calibration Notes mục 8 về Q&A, "Cách dùng"), `Brief/Capstone_Brief_HatViet.docx` và `build_brief_b7.py` (sản phẩm số 2 "Thuyết trình", hạn nộp "trước Buổi 7", lịch Buổi 7), rồi xuất lại PDF. **Brief đã phát cuối B6**: cần phát lại bản mới và báo học viên.
4. Soạn `build_slides_b7.py` theo kịch bản này (agent `script-writer`); đặt tên shape đáp án quiz theo quy ước `Answer …` để `build_student_slides.py` xóa ở bản học viên.
5. `session-builder` chế độ `khung` → `screenshot-capturer` (13 ảnh) → `chot`.
6. **Handout B7:** ba chuỗi xương sống (một trang), bảng "3 điều cần nhớ" B1–B6, thang 5 tầng, phiếu lý lịch query `Sales`, checklist 6 tiêu chí, lộ trình Power BI / thống kê. Dựng `build_docs_b7.py`.
7. **Infographic B7** (`infographic_b7.html` → `B7_Infographic_TomTat.png`), theo khuôn `infographic_b1.html`; thay "việc trước buổi sau" bằng "bài nộp và lộ trình tiếp theo".
8. Cập nhật `2_Dataset/README.md` (bảng file B7) và mục "Việc cần chốt" của `Course_Plan.md` (infographic B7).
9. `consistency-checker`, rồi **mới phát** bản `_HocVien` và handout PDF.

### Ghi chú so với Course Plan

- **Mô hình buổi khác Course_Plan (quyết định ngày 12–13/10/2026).** Course_Plan: học viên làm ở nhà trước, B7 có 40 phút hoàn thiện, 70 phút thuyết trình 5–7 phút, 20 phút ôn tập, 20 phút tổng kết. Kịch bản này: ôn tập 20 + **dựng mẫu cùng lớp 100** + Refresh 10 + tổng kết 20, **không thuyết trình**, bài nộp **sau buổi**. Hệ quả: capstone không còn là bài "làm trước, trình bày sau" mà là bài "làm cùng, nộp sau".
- **Rubric C6 và Calibration Notes mục 8** (Q&A: filter context và phản biện) mất chỗ chấm trực tiếp. Kịch bản chuyển sang chấm trên bài nộp: C6 theo sheet `Insight`; câu hỏi filter context (C4) chấm qua phép thử tính tay và thẻ `KPI_Cards`. Cần quyết nếu vẫn muốn một buổi hỏi đáp một–một.
- **Phát hiện câu chuyện ẩn (C6).** Giảng viên làm mẫu 2 trong 4 câu chuyện nên việc "tự phát hiện" chỉ còn chấm trên 2 câu còn lại (#2 bão miền Trung, #4 Cold Brew). Đây là lựa chọn của người soạn (ghi ở Slide 27); có thể đổi hai câu làm mẫu sang cặp khác.
- **Hạn nộp chưa có ngày.** Brief hiện ghi "trước Buổi 7"; kịch bản ghi "giảng viên báo cuối buổi" (Slide 30). Cần chốt ngày.
- **C2 chấm ở đâu.** Refresh thật chạy trên lớp (Slide 28), trên file đang dựng của từng học viên. Học viên chưa dựng kịp Slide 16–21 sẽ không chạy được bài kiểm tra: dùng bản dựng sẵn hoặc chấm C2 qua nhật ký số trước/sau trong bài nộp.
- **Không có nghỉ giải lao.** 150 phút liền, Phần 2 dài 110 phút. Đề xuất nghỉ 5–10 phút giữa Slide 21 và 22 (sau Data Model), lấy từ Slide 25.
- **Cowork chưa kiểm.** Chưa biết Cowork đọc Data Model, measure, Applied Steps đến đâu; kịch bản buộc học viên ghi bằng chữ (Slide 30) để chấm được dù Cowork không đọc được.
- **"3 điều cần nhớ".** Course Plan viết "3 điều cần nhớ" mỗi buổi, nhưng slide tổng kết B1–B6 đang ghi **5 điều**. Slide 6 rút gọn còn 3; nếu muốn đồng bộ lâu dài, đổi nhãn ở slide tổng kết các buổi thành "5 điều cần nhớ, 3 điều nên mang theo".
- **Brief nói "xếp các câu chuyện dữ liệu vào thang 5 tầng".** Course Plan nói "6 câu chuyện MCI Mart". Kịch bản làm phần MCI Mart ở Slide 7–8 (ôn tập); bốn câu chuyện Hạt Việt không còn slide xếp tầng riêng vì hai câu được giữ kín. Cột "Tầng gợi ý" ở phụ lục cần giảng viên duyệt.
- **Bảng lỗi Slide 19 (8 bước)** lấy từ sheet `Loi_cai_san` của `Dap_an_Capstone_HatViet.xlsx` và Course Plan B4. Thứ tự bước trong query của học viên có thể khác; slide dùng làm bảng dò, không phải đáp án duy nhất.
- **Công thức measure chưa kiểm trên máy.** Slide 22 chỉ ghi định nghĩa (theo brief), không ghi DAX đầy đủ, vì chưa có file mẫu để chạy và kiểm các `Commission_Rate` ở thang nào (tỷ lệ hay phần trăm).
- **Rubric chấm "RAG có biểu tượng".** Brief Hạt Việt dùng ✔ ▲ ✘ như B6; ngưỡng 90% theo KPI Dictionary. Nhất quán với B6.
