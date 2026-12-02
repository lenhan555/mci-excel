# Kịch bản slide: Buổi 7, Ôn tập & Thu hoạch (Capstone): "Từ con số đến quyết định"

> **Phiên bản 0.1 (2026-10-12), bản nháp chờ duyệt.** Soạn theo `Course_Plan.md` (mục Buổi 7 và Hướng dẫn giảng dạy B7, Phụ lục B, Phụ lục F), `Rubric_B7_Capstone.md` và khuôn mẫu `Slide_Script_B6.md`. Số liệu của Hạt Việt Coffee kiểm lại từ `Du_lieu_Capstone/Sales/*.csv`, `GiangVien/New_Month/Sales_2025-12.csv` và `GiangVien/Dap_an_Capstone_HatViet.xlsx` (12 file Sales sau bỏ trùng: 110.028 dòng, 5.733.508.000 VNĐ). Số liệu MCI Mart lấy từ `build_b6_meta.json` và `Course_Plan.md` Phụ lục F.
> **Trạng thái:** mới có kịch bản. Chưa có deck (`build_slides_b7.py`), handout, infographic, file mẫu chạy Refresh và phiếu chấm (xem "Việc còn lại").

## Cách dùng kịch bản

- **Lời giảng** là lời nói mẫu; nói theo giọng của giảng viên nhưng giữ đủ **ý chính** và **câu hỏi cho lớp** (in đậm).
- Dòng *(→ …)* là chỉ dẫn hành động. Đường dẫn file tính từ thư mục buổi này (`1_Sessions/B7_Capstone/`).
- **B7 khác B1–B6:** học viên làm trên **file của chính mình** (`B7_<HoTen>.xlsx`), không có file khởi đầu phát chung. Giảng viên không dựng demo trước lớp; việc "demo" của buổi là học viên tự chạy bài kiểm tra Refresh. Vì vậy không có thư mục `Demo/` cho B7.
- **Buổi này có hai nhịp:** Phần 1 và 3 giảng viên nói (slide). Phần 2 học viên làm trên file của mình (slide chỉ giữ giờ, giữ quy tắc).
- **Đã bỏ phần thuyết trình (12/10/2026).** Course_Plan còn khung 70 phút thuyết trình; kịch bản này chỉ còn 80 phút. Xem "Ghi chú so với Course Plan".
- **Máy:** Excel 365 Windows có Power Pivot (đã yêu cầu từ B4). Mỗi học viên mang `B7_<HoTen>.xlsx` đã nộp và thư mục `Du_lieu_Capstone/` trên máy.
- **Bài kiểm tra Refresh (Slide 15)** cần giảng viên giữ `GiangVien/New_Month/Sales_2025-12.csv` và đưa cho lớp **đúng lúc**, không trước. Học viên **không** có file này.

## Quy ước

Loại slide: BÌA · CHIA PHẦN · KHÁI NIỆM · CÔNG CỤ · THỰC HÀNH · QUIZ · TỔNG KẾT. **[CHỤP]** ảnh chụp Excel 365 Windows; **[VẼ]** sơ đồ khái niệm. Nguồn PDF chỉ để trong kịch bản, không ghi lên slide.

**File dùng trong buổi** (đường dẫn từ `1_Sessions/B7_Capstone/`):

| File | Công dụng | Slide |
|---|---|---|
| `Brief/Capstone_Brief_HatViet.pdf` (+ `.docx`) | Brief học viên đã nhận cuối B6: thư khách hàng, sản phẩm phải nộp, số đối soát, rubric Student-Friendly, checklist | 2, 14 |
| `Du_lieu_Capstone/Sales/` (12 CSV) · `HatViet_Lookups.xlsx` · `HatViet_Target_2025.xlsx` | Dữ liệu học viên đã nhận cuối B6; nguồn của query `Sales`, lookup và Target | 15, 16 |
| `GiangVien/New_Month/Sales_2025-12.csv` | File tháng mới cho bài kiểm tra Refresh (chấm C2). Chỉ giảng viên giữ, đưa ở Slide 15 | 15, 16 |
| `Rubric_B7_Capstone.md` | Rubric đầy đủ (giảng viên). Học viên dùng bản Student-Friendly nằm trong brief | 14, 21 |
| `GiangVien/Dap_an_Capstone_HatViet.xlsx` | Đối soát số, bảng lỗi cài sẵn, 4 câu chuyện ẩn, KPI tham chiếu theo tháng. Chỉ giảng viên | 9–12, 16, 20 |
| `../B5_Data_Model_DAX/Practice/B5_MCI_Mart_Answer.xlsx` (sheet `KPI_Dictionary`) | Sản phẩm của B5, chỉ nhắc ở Slide 5 để so với Definition Card của học viên | 5 |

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

**Tổng:** 23 slide, 80 phút (20 + 40 + 20). Course_Plan còn 150 phút vì có 70 phút thuyết trình đã bỏ khỏi kịch bản này.

---

## Phần 0 — Mở đầu (2 phút · slide 1–2)

### Slide 1 · BÌA · 0.5'
- **Trên slide:** MCI / Consulting & Analytics / **Excel for Business Intelligence Analyst** / Buổi 7: Ôn tập & Thu hoạch (Capstone) / "Mở sẵn: B7_<HoTen>.xlsx đã nộp"
- **Ảnh:** [VẼ] nền theo Style spec.

**Lời giảng:**
> Chào cả lớp, chào mừng đến buổi cuối. Sáu buổi qua các bạn học từng viên gạch. Hôm nay là buổi các bạn **ghép chúng lại và kiểm tra**. Mình nhắc: mở sẵn file `B7_<HoTen>.xlsx` các bạn đã nộp.

### Slide 2 · KHÁI NIỆM · Câu hỏi mở buổi và lịch 80 phút · 1.5'
- **Trên slide:** *"Bạn có 5 phút để Ban điều hành Hạt Việt ra một quyết định. Bạn nói gì?"* · nhãn Tầng 1–5 trên bộ dữ liệu mới.
- **Lịch:**

| Phút | Việc | Học viên làm |
|---|---|---|
| 20 | Ôn tập: 3 chuỗi xương sống, "3 điều cần nhớ" mỗi buổi, xếp câu chuyện vào 5 tầng, quiz | Trả lời, xếp tầng |
| 40 | Hoàn thiện dự án, **bài kiểm tra Refresh**, hỏi đáp | Làm trên file của mình |
| 20 | Tổng kết khóa, lộ trình tiếp theo | Nghe, trả lời |

- **Hẹn trước (cuối buổi dùng gì):** giữa buổi giảng viên đưa **một file tháng mới** (`Sales_2025-12.csv`) để các bạn Refresh; cuối buổi mình mở **bốn câu chuyện** cài sẵn trong dữ liệu Hạt Việt để đối chiếu với những gì các bạn đã tự tìm.
- **Ảnh:** [VẼ] bốn khối thời gian.
- **Chân slide:** Brief: Brief/Capstone_Brief_HatViet.pdf (mục "Lịch Buổi 7"; brief còn ghi 70 phút thuyết trình, cần sửa)

**Lời giảng:**
> **Câu hỏi cho lớp: nếu bạn chỉ có năm phút trước Ban điều hành, bạn nói gì đầu tiên?** *(→ chờ 2–3 câu trả lời)* Thường là một con số có mốc so sánh, rồi lý do, rồi việc cần làm. Đó cũng là cấu trúc của câu insight các bạn viết cuối mỗi buổi.
>
> Lịch hôm nay gồm ba khối. Hai điều mình hẹn trước để không ai bất ngờ. **Một:** giữa buổi mình đưa một file dữ liệu tháng mới, các bạn thả vào folder và bấm Refresh trên file của mình. Đây là cách mình chấm tiêu chí C2, không chấm bằng lời kể. **Hai:** cuối buổi mình mở ra bốn câu chuyện đã cài sẵn trong dữ liệu Hạt Việt, để các bạn so xem mình đã tự tìm thấy bao nhiêu.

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
> Vì sao nhắc lại ở buổi này? Vì hai câu hỏi các bạn sẽ gặp lúc hỏi đáp là câu hỏi của chuỗi C: *"ô này đang bị lọc bởi những gì?"* và *"số này khớp với cách tính thứ hai không?"*. Nếu trả lời được cho một ô bất kỳ trên dashboard của mình, các bạn đã đạt đúng điều tiêu chí C4 muốn kiểm.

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
> B. Trung bình của biên từng dòng không bằng biên của tổng. Rubric C4 viết rõ: lọc một danh mục và so với tính tay; **lệch là Level 2 kể cả khi mọi KPI dạng tổng đều đúng**. Phiên bản này các bạn sẽ gặp lại lúc hỏi đáp.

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

## Phần 2 — Hoàn thiện dự án và bài kiểm tra Refresh (40 phút · slide 13–18)

### Slide 13 · CHIA PHẦN · 0.5'
- **Trên slide:** MCI / **2. Hoàn thiện dự án: kiểm Refresh, kiểm KPI, kiểm brief**

**Lời giảng:**
> Phần 2, bốn mươi phút. Các bạn có trong tay file đã nộp. Mình dùng bốn mươi phút này để các bạn **tự kiểm bằng thao tác**, theo đúng cách mình sẽ chấm. Ai phát hiện lỗi hôm nay thì sửa hôm nay, trước khi nộp bản cuối.

### Slide 14 · KHÁI NIỆM · Sáu tiêu chí: tự kiểm bằng hành động · 5'
- **Trên slide:** (từ rubric Student-Friendly; mỗi dòng một phép thử, không phải một nhận định)

| Tiêu chí | Phép thử 1 phút | Level 3 khi |
|---|---|---|
| **C1** Brief | Đọc từng câu hỏi: có chỉ số, chiều, thời gian, mốc so sánh? Mỗi visual trả lời câu nào? | Mỗi câu đủ 4 thành phần; không visual nào mồ côi |
| **C2** Dữ liệu | Thả thêm một file, Refresh | Không lỗi; số dòng, tổng doanh thu khớp nguồn |
| **C3** Mô hình | Lọc theo Branch, Channel, Product: số có đúng không? | Star schema, 1-\*, khóa lookup duy nhất, Calendar liên tục |
| **C4** KPI | Lọc một danh mục, tính tay AOV hoặc GM% | Khớp với measure; mỗi KPI có Definition Card |
| **C5** Dashboard | Bài kiểm tra 5 giây: KPI chính, đạt hay chưa, slicer lọc mọi visual | Thấy ngay KPI, RAG có biểu tượng, 5–8 visual |
| **C6** Insight | Với mỗi insight tự hỏi "vậy thì sao?" | Con số có mốc → nguyên nhân đã kiểm chứng → đề xuất cho Ban điều hành |

- **Điều kiện hoàn thành khóa (Level 3 Builder):** không tiêu chí nào ở Level 1, **C2 ≥ 3**, **C5 ≥ 3**.
- **Ảnh:** [VẼ] bảng.
- **Chân slide:** Rubric tự đánh giá: Brief/Capstone_Brief_HatViet.pdf (mục "Rubric tự đánh giá")

**Lời giảng:**
> Bảng này là rubric các bạn đã có, viết lại thành sáu phép thử. Điểm khác là mỗi dòng bắt đầu bằng một **hành động**, không phải một cảm giác "mình làm khá rồi".
>
> Hai tiêu chí **C2 và C5 là điều kiện bắt buộc** để hoàn thành khóa ở Level 3. Vì vậy ưu tiên của các bạn trong bốn mươi phút này: bài kiểm tra Refresh trước, rồi bài kiểm tra năm giây cho dashboard, rồi mới đến phần còn lại. Ai chưa đạt vẫn được nộp lại một lần sau khi nhận phản hồi, nên đây không phải kỳ thi sống còn; nó là phép thử để biết mình đang đứng ở đâu.

### Slide 15 · THỰC HÀNH · Bài kiểm tra Refresh (chấm C2) · 13'
- **Mục đích:** chứng minh pipeline chạy lại không cần sửa tay khi có dữ liệu tháng mới.
- **Trên slide (6 bước):**
  1. **Ghi trước** số hiện tại của file bạn: số dòng và tổng doanh thu của query `Sales` (đối chiếu với **110.028** dòng, **5.733.508.000** VNĐ).
  2. Giảng viên đưa file **`Sales_2025-12.csv`** (tháng 12/2025, chưa ai từng thấy).
  3. Thả file vào **đúng folder Sales** mà tham số đường dẫn (Parameter) của bạn đang trỏ tới.
  4. **Data → Refresh All.** Không mở Power Query Editor, không sửa bước nào.
  5. Ghi lại số dòng và tổng doanh thu mới. Kết quả đúng: **116.127 dòng** và **6.071.589.500 VNĐ** (tháng 12 thêm 6.099 dòng, 338.081.500 VNĐ).
  6. Báo giảng viên một trong ba kết quả: **chạy sạch và số khớp** · **báo lỗi** · **chạy nhưng số khác**.
- **Chấm:** chạy sạch, số khớp, không sửa tay → **C2 Level 3**. Cần sửa tay dù một bước → **Level 2**. Có tham số và nhật ký đối soát → hướng tới Level 4.
- **Dải dòng chảy [VẼ]:** `Folder Sales (12 CSV) ▶ [Sales_2025-12.csv] ▶ Query Sales ▶ Data Model ▶ Measure ▶ Dashboard` (đậm "Query Sales").
- **Ảnh:** [CHỤP] S15a: folder `Sales` có 13 file, file `Sales_2025-12.csv` được tô viền; S15b: hộp Queries & Connections sau Refresh, query `Sales` hiện **116.127 rows loaded**. Xem "Danh sách ảnh cần chụp".
- **Chân slide:** File giảng viên: GiangVien/New_Month/Sales_2025-12.csv · Nguồn chuẩn: Du_lieu_Capstone/Sales/

**Lời giảng:**
> Bài kiểm tra này cố ý đơn giản và không ân hạn. Bước một, **ghi số trước**: nếu không ghi, lát nữa các bạn không biết Refresh đã làm gì. *(→ đưa file Sales_2025-12.csv cho lớp)* Đây là dữ liệu tháng 12, các bạn chưa thấy nó bao giờ. Thả vào folder, bấm Refresh All, ngồi yên.
>
> *(→ đi vòng, không giúp; ghi kết quả từng người)* Mình ghi lại ai chạy sạch, ai báo lỗi. **Lưu ý cho những ai báo lỗi:** đừng vội sửa. Hãy đọc thông báo, nhìn xem lỗi nằm ở bước nào của Applied Steps, rồi sang Slide 16. Sửa **trong query**, không sửa trên sheet.
>
> **Câu hỏi cho lớp sau khi mọi người xong: file tháng 12 có cùng ba lỗi như các file cũ không?** *(→ chờ)* Có: 18 dòng mã chi nhánh dính dấu cách, 5 dòng mã sản phẩm viết thường, 1 dòng trùng. Pipeline đúng thì không cần ai nhắc, vì các bước Trim, UPPERCASE, Remove Duplicates đã nằm sẵn trong query. Đây là điều "tự động hóa" (D3) nghĩa là gì.

### Slide 16 · KHÁI NIỆM · Nếu Refresh lỗi hoặc ra số khác: phiếu lý lịch query `Sales` · 3'
- **Trên slide:** (phiếu lý lịch: mỗi bước, học ở buổi nào, vì sao có; bảng này cũng là danh sách để dò khi Refresh trả số lạ)

| # | Bước trong query `Sales` | Học ở | Vì sao có | Nếu thiếu, sau Refresh thấy gì |
|---|---|---|---|---|
| 1 | From Folder, Combine, **tham số đường dẫn** | B4 | Gom 12 file một lần; đổi máy không sửa query | Lỗi không tìm thấy nguồn khi đổi máy |
| 2 | Đổi kiểu `Order_Time` bằng **Using Locale vi-VN** | B4 | Ngày dạng chữ `dd/mm/yyyy hh:mm` | Ngày bị đảo tháng/ngày hoặc lỗi |
| 3 | Đổi kiểu `Unit_Price` bằng **Using Locale vi-VN** | B4 | `"45.000"` dùng dấu chấm ngăn nghìn | Giá thành 45 thay vì 45.000 |
| 4 | **Trim** `Branch_Code` | B4 | 18 dòng/file dính dấu cách | 20 mã chi nhánh thay vì 10; Merge không khớp |
| 5 | **UPPERCASE** `SKU` | B4 | 5 dòng/file viết thường | Dòng bán không nối được `tblProduct` |
| 6 | **Remove Duplicates** (sau bước 4, 5) | B4 | 1 dòng trùng tuyệt đối/file 2025 | Dòng và doanh thu bị đếm đôi |
| 7 | Lookup: giữ dòng `Updated_At` mới nhất rồi Remove Duplicates (`tblProduct`) | B4, B5 | `BK03` trùng khóa | Không tạo được quan hệ 1-\*, giá vốn sai |
| 8 | Target: bỏ dòng TỔNG, Promote Headers, **Unpivot** tháng | B4 | Tiêu đề dòng 3, dòng tổng cuối, tháng dạng cột | Target gấp đôi, hoặc không nối được Calendar |

- **Ảnh:** [CHỤP] S16: khung Applied Steps của query `Sales` trên file học viên mẫu (xem Danh sách ảnh).
- **Chân slide:** Bảng lỗi cài sẵn: GiangVien/Dap_an_Capstone_HatViet.xlsx (sheet Loi_cai_san, chỉ giảng viên). Ảnh Applied Steps: chụp trên file mẫu của giảng viên.

**Lời giảng:**
> Đây là **phiếu lý lịch** của query Sales, đủ tám bước. Cột thứ ba các bạn nhận ra: tất cả đều học ở Buổi 4, hai bước cuối chạm sang Buổi 5. Cột cuối là cột hữu ích nhất khi Refresh trả số lạ: nhìn triệu chứng, đối chiếu lên bước.
>
> Ví dụ nếu sau Refresh các bạn đếm được hai mươi mã chi nhánh thay vì mười, thì bước Trim đã bị bỏ hoặc nằm **sau** bước Remove Duplicates. Thứ tự là chuyện sống còn: Trim, UPPERCASE rồi mới Remove Duplicates.
>
> *(→ chỉ cột cuối)* Còn nếu bạn chạy sạch nhưng số dòng ra 116.138? *(→ chờ; 116.127 + 11 = 116.138)* Đúng, 11 dòng trùng chưa bị loại. Đối soát bằng chính số của brief.

### Slide 17 · KHÁI NIỆM · Hỏi đáp khi chấm: hai câu bạn sẽ gặp · 5'
- **Trên slide:**
  - **Câu hỏi filter context (C4):** *"Ô này trên dashboard của bạn đang bị lọc bởi những gì?"* Cách trả lời: kể từng bộ lọc: Slicer đang chọn, tọa độ hàng/cột, bộ lọc trong measure (CALCULATE, ALL).
  - **Câu hỏi phản biện (C6):** *"Bạn nói nguyên nhân là X. Chứng minh bằng dashboard."* Cách trả lời: **thao tác** (lọc, drill-down) cho thấy; không trả lời bằng lời đoán.
  - **Phép thử C4 giảng viên sẽ làm:** lọc một danh mục, so AOV hoặc GM% với tính tay (tổng doanh thu ÷ tổng số đơn của danh mục đó).
- **Ảnh:** [VẼ] hai bong bóng hỏi-đáp.

**Lời giảng:**
> Khi mình chấm bài, mỗi bạn sẽ gặp ít nhất hai câu hỏi. Câu **filter context**: "ô này đang bị lọc bởi những gì?". Cách trả lời tốt là các bạn **đếm bộ lọc**: Slicer chọn tháng nào, hàng này là chi nhánh nào, và measure có tự thêm bộ lọc không. Nếu measure có ALL thì nói rõ nó **bỏ** bộ lọc nào.
>
> Câu **phản biện** thì khác. Mình hỏi: "Bạn nói bão làm ba chi nhánh miền Trung hụt target. Làm sao biết không phải do yếu tố khác?". Câu trả lời tốt là **thao tác**: chọn ba chi nhánh, nhìn theo ngày, đối chiếu với các chi nhánh còn lại cùng tháng. Nguyên nhân chỉ phỏng đoán mà chưa kiểm chứng trên dashboard thì vẫn là C6 Level 2, đúng như rubric. Một phút tập trả lời với bạn bên cạnh bây giờ.
>
> *(→ 1 phút tập theo cặp)*

### Slide 18 · THỰC HÀNH · Hoàn thiện bài nộp · 13.5'
- **Trên slide:** Chọn **một** việc theo kết quả bài kiểm tra của bạn:
  1. **Refresh lỗi hoặc số khác:** dò phiếu lý lịch (Slide 16), sửa trong query, chạy lại, ghi số mới.
  2. **Refresh sạch:** làm bài kiểm tra 5 giây trên dashboard (Slide 14, C5); kiểm KPI tỷ lệ bằng tính tay (C4).
  3. **Cả hai đã xong:** viết lại insight theo SCR cho insight quan trọng nhất, mỗi insight một câu "vậy thì sao?".
- **Bản cuối cần có:** một insight đi từ con số có mốc → nguyên nhân đã kiểm chứng → đề xuất cho Ban điều hành.
- **Ảnh:** không cần.

**Lời giảng (giao bài):**
> *(→ đi vòng, ghi lại bạn nào còn lỗi Refresh; ưu tiên giúp nhóm này; hỏi nhóm khác "vậy thì sao?" trên insight)* Mười ba phút rưỡi. Ai Refresh chưa sạch, ưu tiên đó trước, vì C2 là điều kiện bắt buộc. Ai xong rồi thì đừng vẽ thêm visual: bớt đi thường tốt hơn.

---

## Phần 3 — Tổng kết khóa học (20 phút · slide 19–23)

### Slide 19 · CHIA PHẦN · 0.3'
- **Trên slide:** MCI / **3. Tổng kết và lộ trình tiếp theo**

**Lời giảng:**
> Phần 3, phần cuối: mình mở những gì cài sẵn trong dữ liệu, nhìn lại hành trình, rồi chỉ đường tiếp.

### Slide 20 · KHÁI NIỆM · Bốn câu chuyện ẩn trong dữ liệu Hạt Việt · 5'
- **Trên slide:** (shape tên `Answer …`, ẩn ở bản học viên; mở **sau** khi lớp đã nộp bài và kiểm Refresh xong)

| # | Câu chuyện | Bằng chứng | Công cụ | Tầng | Đề xuất hợp lý |
|---|---|---|---|---|---|
| 1 | **Kênh giao hàng tăng nhanh, hoa hồng kéo biên xuống** | Tỷ trọng T1/2025 11,8% → T11 34,0%; GM% sau hoa hồng 64,0% → 60,8% (trước hoa hồng 66,9% → 69,0%) | Pivot Kênh × Tháng; measure Net GM % dùng `Commission_Rate` | 3 → 4 | Giá menu riêng cho app, giới hạn voucher, đàm phán hoa hồng; theo dõi biên **sau** hoa hồng |
| 2 | **Bão miền Trung 07–20/10/2025** | Tháng 10 đạt target: HV04 73,9% · HV05 86,1% · HV06 75,5%; còn lại 107,4%. Tháng 11 hồi phục 106,2% · 107,6% · 100,9% | Pivot Chi nhánh × Tháng, drill xuống ngày; Revenue vs Target % theo Region | 2 → 3 | Không kết luận chi nhánh kém; ghi nhận sự kiện, cân nhắc điều chỉnh target, kế hoạch dự phòng mùa bão |
| 3 | **HV10 Cần Thơ khai trương 01/09/2025: tăng trưởng chuỗi bị thổi phồng** | YoY toàn chuỗi vs like-for-like: T9 21,3% vs 15,5%; T10 15,7% vs 7,4%; T11 26,9% vs 16,4% | Đối soát số dòng Chi nhánh × Tháng; measure YoY và like-for-like | 3 → 4 | Báo cáo hai số: toàn chuỗi và LFL; theo dõi HV10 theo đường tăng dần, không so với chi nhánh trưởng thành |
| 4 | **Cold Brew ra mắt 01/06/2025 ăn vào Cà phê sữa đá** | Tỷ trọng trong Cà phê T6 7,0% → T11 22,0%; CF02 30,8% (T5) → 19,5% (T11); GM% nhóm Cà phê 71,7% → 73,6% | Pivot Sản phẩm × Tháng, % of Column Total; measure GM% theo nhóm | 3 → 4 | Đẩy mạnh Cold Brew (biên cao); cân nhắc cannibalization khi định giá và khuyến mãi |

- **Hiệu ứng nền (không phải câu chuyện chính):** Tết 10/02/2024 và 29/01/2025 (target lập theo cùng tháng 2024 nên lệch mùa); Cà phê tăng giá 5% từ 01/07/2025; cuối tuần cao hơn.
- **Ảnh:** [VẼ] bảng.

**Lời giảng:**
> Mình không nói trước vì sao: câu insight giỏi là câu các bạn tự gọi tên, không phải câu mình đưa. Bây giờ mình mở ra. *(→ đi từng hàng, mời bạn đã tìm thấy câu chuyện nào đó nói trước)*
>
> **Câu hỏi cho lớp: câu chuyện nào các bạn tự tìm thấy, và câu chuyện nào đi qua mà không để ý?** *(→ giơ tay)* Đừng lo nếu chưa thấy hết. Hai điều mình muốn các bạn mang đi. Một: **số trên dashboard luôn có nguyên nhân bên ngoài dashboard**: bão, khai trương, sản phẩm mới. Phải hỏi "vì sao" thì mới thấy. Hai: câu trả lời đúng hiếm khi là "chi nhánh X kém". Nó thường là "chi nhánh X gặp sự kiện Y, và việc nên làm là Z".
>
> Nhìn lại câu chuyện số hai: cả ba chi nhánh đều dưới 90% target tháng 10, nhưng tháng 11 đều trở lại trên 100%. Bài học cho C6: **ghi nhận sự kiện trước khi ra lời khuyên**.

### Slide 21 · KHÁI NIỆM · Hành trình bảy buổi: bốn năng lực D1–D4 và kết quả · 4'
- **Trên slide:**

| Năng lực | Mức bạn đã luyện | Chấm ở |
|---|---|---|
| **D1** Bắt đầu từ câu hỏi | Câu hỏi đo lường được: chỉ số, chiều, thời gian, mốc so sánh | C1 |
| **D2** Hoài nghi và đối soát | Số dòng, tổng, tính tay, so với nguồn sau mỗi bước | C2, C4 |
| **D3** Tự động hóa | Query, tham số, Refresh không sửa tay | C2 |
| **D4** Truyền đạt insight | SCR, kiểm chứng bằng drill-down, đề xuất cho đúng người | C6 |

- **Kết quả (theo rubric):**
  - **Hoàn thành khóa, Level 3 Builder:** không tiêu chí nào Level 1, C2 ≥ 3, C5 ≥ 3.
  - **Level 4 Modeler:** đạt Builder, C3 = 4, C4 = 4.
  - **Chưa hoàn thành:** được **nộp lại một lần** sau khi nhận phản hồi.
- **Trọng số:** C1 10% · C2 20% · C3 15% · C4 20% · C5 20% · C6 15%.
- **Ảnh:** [VẼ] bốn năng lực và ba mức kết quả.

**Lời giảng:**
> Bốn năng lực này là thứ khóa học muốn để lại, không phải các nút bấm. Nút bấm thay đổi theo phiên bản Excel; **thói quen hỏi và đối soát** thì không.
>
> Về kết quả, mình nói đúng như rubric. Hoàn thành khóa ở Level 3 khi không có tiêu chí nào ở Level 1, và C2 cùng C5 đạt ít nhất Level 3. Level 4 cần thêm C3 và C4 ở mức cao nhất. Ai chưa đạt thì nộp lại một lần sau phản hồi. Mình chấm **sản phẩm, không chấm xuất phát điểm**: bạn mới học Excel mà đạt Level 3 ở mọi tiêu chí thì hoàn thành khóa ngang bạn đã có kinh nghiệm.
>
> *(→ báo thời hạn nhận kết quả và thời hạn nộp lại theo lịch giảng viên chốt)*

### Slide 22 · KHÁI NIỆM · Lộ trình tiếp theo · 4'
- **Trên slide:**

| Hướng | Nội dung | Từ khóa này đi tiếp thế nào |
|---|---|---|
| **Power BI** | Workspace, gateway, **scheduled refresh**, row-level security, bookmarks, drillthrough, Copilot | Power Query, Data Model, DAX của khóa này **chuyển thẳng** sang Power BI |
| **Thống kê suy luận** | Phân phối chuẩn, CLT, khoảng tin cậy, kiểm định giả thuyết; hồi quy tuyến tính | Mean, Median, StDev (B2), Histogram, Correlation, Trendline (B6) |
| **Analytics nâng cao** | Goal Seek, Scenario Manager, Solver, Monte Carlo, phát hiện outlier | Forecast Sheet và giới hạn của dự báo (B6) |
| **Power Query / DAX nâng cao** | Dữ liệu bán cấu trúc (JSON), semi-additive measure | B4, B5 |

- **Khi Excel hết đường:** Excel **không tự refresh theo lịch**; nhiều người xem, dữ liệu lớn, phân quyền theo dòng thì cần Power BI.
- **Chứng chỉ:** MO-211 (Excel Expert) cần tự học thêm macro, hàm tài chính, Consolidate, quản lý phiên bản workbook. PL-300 cần Power BI Desktop/Service.
- **Ảnh:** [VẼ] sơ đồ lộ trình.

**Lời giảng:**
> Khóa này dạy Excel **cho BI**, không phải toàn bộ Excel. Nếu các bạn muốn đi tiếp: **Power BI** là bước tự nhiên nhất, vì Power Query, Data Model và DAX các bạn làm hôm nay chuyển sang Power BI gần như nguyên vẹn. Phần các bạn sẽ phải học thêm là phần Excel không có: refresh theo lịch, chia sẻ, phân quyền theo dòng.
>
> Nếu các bạn thấy phần dự báo và thống kê hấp dẫn, **thống kê suy luận** là hướng thứ hai. Mình đã nói trong B6: dự báo luôn kèm dải tin cậy, và để *hiểu* dải đó các bạn cần khoảng tin cậy và kiểm định.
>
> Còn nếu các bạn nhắm chứng chỉ, mình nói thẳng, như đã nói ở B1: MO-211 cần tự học thêm macro và vài hàm tài chính; PL-300 cần Power BI Service.

### Slide 23 · TỔNG KẾT · Một điều bạn sẽ làm khác từ tuần sau · 6.7'
- **Trên slide:** *"Từ tuần sau, ở công việc của mình, việc đầu tiên tôi sẽ làm khác là ___."* (viết 1 câu, 1 phút, rồi đọc nhanh)
- **Ba điều mang theo:** **Câu hỏi trước, công cụ sau** · **Đối soát trước khi tin** · **"Vậy thì sao?" trước khi kết luận**
- **Ảnh:** [VẼ] khung điền câu.

**Lời giảng:**
> Viết một câu, một phút: từ tuần sau ở chỗ làm, việc đầu tiên bạn làm khác là gì? *(→ chờ; gọi 4–5 bạn đọc; ghi lại các câu để dùng cho vòng khóa sau)*
>
> Mình chốt bằng ba điều mà nếu quên hết kỹ thuật các bạn vẫn nên giữ: câu hỏi trước, công cụ sau; đối soát trước khi tin; và hỏi "vậy thì sao?" trước khi kết luận. Cảm ơn các bạn đã đi hết bảy buổi.
>
> *(→ thu phản hồi khóa học theo hình thức giảng viên chốt; ảnh nhóm nếu lớp muốn)*

---

## Phụ lục kịch bản

### Kiểm tra thời lượng

| Phần | Slide | Phút | Timetable B7 |
|---|---|---|---|
| 0 Mở đầu | 1–2 | 2 | (nằm trong 20 phút ôn tập) |
| 1 Ôn tập | 3–12 | 18 | 20 (cùng Phần 0) |
| 2 Hoàn thiện, kiểm Refresh | 13–18 | 40 | 40 |
| 3 Tổng kết | 19–23 | 20 | 20 |
| **Tổng** | **23** | **80** | 150 (còn 70 phút thuyết trình đã bỏ) |

Chi tiết Phần 1: 0.3 + 3 + 2.5 + 4 + 3 + 1.5 + 4 × 0.9 = 18,0. Phần 2: 0.5 + 5 + 13 + 3 + 5 + 13.5 = 40. Phần 3: 0.3 + 5 + 4 + 4 + 6.7 = 20.

**Chỗ dễ lố giờ:** Slide 15 (nếu nhiều người Refresh lỗi). Lớp chậm: gộp Slide 7–8 thành một bảng đã điền sẵn để chỉ đọc (tiết kiệm 3 phút); bỏ Question 2–3 của quiz.

### Ghi chú chấm (hiệu chuẩn, chuyển từ phần thuyết trình đã bỏ)

Theo `Rubric_B7_Capstone.md`:
- **C2:** chấm theo Refresh thật ở Slide 15, không theo lời kể.
- **C4:** lọc một danh mục, tính tay AOV hoặc GM% để so. **C3 và C4 chấm độc lập**, không trừ hai lần một lỗi gốc.
- **C6:** hỏi "vậy thì sao?". Nguyên nhân chưa kiểm chứng trên dashboard vẫn chỉ Level 2.
- **C1 thường bị chấm cao:** câu hỏi chưa có mốc so sánh là Level 2.
- **C5 Level 4** cần dấu hiệu chủ đích (chú thích điểm bất thường, sẵn sàng phát hành); nhiều màu và hiệu ứng **không** phải Level 4.
- **Lớp trình độ hỗn hợp:** chấm sản phẩm, không chấm xuất phát điểm hay công sức.

### Lỗi thường gặp → cách xử lý

| Lỗi | Dấu hiệu | Xử lý | Slide |
|---|---|---|---|
| Đường dẫn folder gõ cứng trong query | Refresh báo không tìm thấy nguồn khi mở trên máy khác | Dùng Parameter cho đường dẫn; sửa trỏ về folder `Sales` | 15, 16 |
| Using Locale chưa đặt | Ngày đảo, giá 45 thay vì 45.000 | Đổi kiểu cột bằng Using Locale vi-VN | 16 |
| Trim hoặc UPPERCASE nằm sau Remove Duplicates | Số dòng cao hơn 110.028 / 116.127 | Đổi thứ tự bước | 16 |
| Còn bước Changed Type tự động ở cuối | Refresh lỗi khi tên cột đổi | Xóa bước Changed Type tự động | 16 |
| Lookup `BK03` trùng khóa | Không tạo được quan hệ 1-\* | Sort giảm dần `Updated_At` + Remove Duplicates | 9, 16 |
| KPI tỷ lệ dùng AVERAGE | AOV hoặc GM% lệch so với tính tay | Viết lại dạng tổng ÷ tổng bằng `DIVIDE` | 10 |
| Target kéo theo Product ra số lặp | Mọi sản phẩm cùng một giá trị | Giải thích grain; chỉ lọc Target theo Branch, Calendar | 11 |
| Dashboard có công thức KPI ở tầng hiển thị | Số không đổi khi lọc | Chuyển sang measure, lấy qua CUBEVALUE hoặc Pivot | 14 |
| Insight chỉ mô tả | "Doanh thu tháng 11 là 4,3 tỷ" | Hỏi "vậy thì sao?"; yêu cầu thao tác kiểm chứng | 17, 18 |

### Sổ lần đầu xuất hiện (đối tượng nào dùng ở slide nào, đã được giới thiệu ở đâu)

| Đối tượng | Sinh ra / giới thiệu ở | Dùng ở B7 | Câu giới thiệu đứng trước |
|---|---|---|---|
| `B7_<HoTen>.xlsx` | Nộp trước buổi (brief cuối B6) | 1, 15–18, 21 | Slide 1: "mở sẵn file đã nộp" |
| `Capstone_Brief_HatViet.pdf` (rubric Student-Friendly) | Phát cuối B6 | 2, 14 | Slide 2 chân slide, Slide 14 chân slide |
| `Sales_2025-12.csv` | **Giới thiệu mới ở Slide 2** (hẹn), đưa ở Slide 15 | 15, 16 | Slide 2: "giữa buổi giảng viên đưa một file dữ liệu tháng mới" |
| Folder `Sales`, tham số đường dẫn | B4 (From Folder, Parameter); brief | 15, 16 | Slide 15 bước 3 và Slide 16 bước 1 |
| Query `Sales`, phiếu lý lịch 8 bước | B4 (từng bước); **tổng hợp ở Slide 16** | 15, 16 | Slide 16: "đây là phiếu lý lịch" |
| Bốn câu chuyện ẩn Hạt Việt | **Hẹn ở Slide 2**, mở ở Slide 20 | 20 | Slide 2: "cuối buổi mình mở bốn câu chuyện" |
| 6 câu chuyện MCI Mart | B2–B6 (Phụ lục F) | 7, 8 | Slide 3, 7 |
| Số đối soát 110.028 / 5.733.508.000 | Brief Hạt Việt | 12, 15, 16 | Slide 12, 15 bước 1 |

### Danh sách ảnh cần chụp [CHỤP] (Excel 365 Windows, zoom 100%)

**Chưa chụp.** Toàn bộ ảnh dưới đây cần **file mẫu của giảng viên**: một `B7_<GiangVien>.xlsx` đã dựng đủ query, Data Model, measure, dashboard (hiện chưa có; xem "Việc còn lại"). Lưu vào `Materials/B7/Images/`.

| Tên file | Nội dung cần chụp | File · sheet · vùng | Slide |
|---|---|---|---|
| S15a_folder_sales.png | Folder `Sales` có 13 file; `Sales_2025-12.csv` tô viền | Windows Explorer, `Du_lieu_Capstone/Sales/` + thả file tháng 12 | 15 |
| S15b_refresh_116127.png | Hộp Queries & Connections sau Refresh: `Sales` **116.127 rows loaded** | File mẫu giảng viên · Queries & Connections | 15 |
| S16_applied_steps_sales.png | Khung Applied Steps query `Sales` đủ 8 bước (đổi tên bước cho đọc được) | File mẫu giảng viên · Power Query Editor | 16 |

### File chưa có, cần dựng

| File | Công dụng | Ghi chú |
|---|---|---|
| `GiangVien/B7_Mau_GiangVien.xlsx` (tên đề xuất) | File mẫu chạy được: query Sales (có tham số), lookup, Target, Data Model, measure, dashboard. Dùng để hiệu chuẩn C2/C4, kiểm 116.127 / 6.071.589.500, chụp ảnh Slide 15–16 | **Chưa có**; hiện `Dap_an_Capstone_HatViet.xlsx` chỉ có số đối soát, lỗi cài sẵn, 4 câu chuyện và KPI tham chiếu |
| `GiangVien/Phieu_cham_B7.xlsx` hoặc `.docx` (tên đề xuất) | Phiếu chấm 6 tiêu chí cho từng học viên (Course_Plan, mục Hướng dẫn giảng dạy B7) | **Chưa có** |
| 2 bài mẫu hiệu chuẩn (một khoảng Level 2, một khoảng Level 3) | Chỉ cần khi có từ hai người chấm | **Chưa có** |

### Việc còn lại (theo thứ tự)

1. **Duyệt kịch bản** (nhất là Ghi chú so với Course Plan bên dưới).
2. **Dựng file mẫu giảng viên** và **phiếu chấm** (bảng trên). Hai thứ này chặn việc chụp ảnh Slide 15–16.
3. Soạn `build_slides_b7.py` theo kịch bản này (agent `script-writer`); đặt tên shape đáp án quiz và Slide 8, 24 theo quy ước `Answer …` để `build_student_slides.py` xóa ở bản học viên.
4. `session-builder` chế độ `khung` → `screenshot-capturer` (3 ảnh) → `chot`.
5. **Handout B7:** mục lục đề xuất: ba chuỗi xương sống (A4 một trang), bảng "3 điều cần nhớ" B1–B6, thang 5 tầng, phiếu lý lịch query Sales, checklist 6 tiêu chí tự kiểm, lộ trình Power BI / thống kê. Dựng `build_docs_b7.py`.
6. **Infographic B7** (`_generator/infographic_b7.html` → `B7_Infographic_TomTat.png`): theo khuôn `infographic_b1.html`; không có "việc trước buổi sau" nên thay bằng "lộ trình tiếp theo".
7. Cập nhật `2_Dataset/README.md` (bảng file B7: thêm kịch bản, deck, handout) và mục "Việc cần chốt" của `Course_Plan.md` (infographic B7).
8. `consistency-checker`, rồi **mới phát** bản `_HocVien` và handout PDF.

### Ghi chú so với Course Plan

- **Đã bỏ phần thuyết trình (theo yêu cầu 12/10/2026).** Buổi còn 80 phút thay vì 150. Chưa quyết 70 phút kia dùng làm gì (rút buổi, hay chuyển sang việc khác). Các chỗ liên quan còn nguyên trong tài liệu khác và **chưa sửa**: `Course_Plan.md` (bảng 150 phút, "Thuyết trình 5–7 phút", "Q&A"), `Rubric_B7_Capstone.md` (C6 "Insight & Thuyết trình", Calibration Notes 8 về Q&A), `Brief/Capstone_Brief_HatViet.docx` (sản phẩm số 2 "Thuyết trình", lịch Buổi 7), `build_brief_b7.py`.
- **Không còn nơi để chấm C6 "trả lời phản biện" và C4 "giải thích filter context".** Kịch bản (Slide 17) chuyển hai câu hỏi sang lúc giảng viên chấm bài một–một; cần chốt hình thức chấm (hỏi đáp riêng, hay chấm chỉ trên file nộp).
- **Không có nghỉ giải lao.** 80 phút liền, có hai khối học viên tự làm; không cần nghỉ nếu giữ 80 phút.
- **"3 điều cần nhớ".** Course Plan viết "3 điều cần nhớ" mỗi buổi, nhưng slide tổng kết B1–B6 đang ghi **5 điều**. Slide 6 rút gọn còn 3; nếu muốn đồng bộ lâu dài, nên đổi nhãn ở slide tổng kết các buổi thành "5 điều cần nhớ, 3 điều nên mang theo".
- **Brief nói "xếp các câu chuyện dữ liệu vào thang 5 tầng".** Course Plan nói "6 câu chuyện MCI Mart". Kịch bản làm cả hai: Slide 7–8 (MCI Mart, ôn tập) và Slide 20 (Hạt Việt, thu hoạch). Cột "Tầng" ở Slide 20 là **gợi ý của người soạn** theo cách gán Phụ lục F, cần giảng viên duyệt.
- **Câu hỏi "Level 2/3" cho C2 phụ thuộc cách đưa file.** Course Plan viết "giảng viên đưa một file dữ liệu mới". Kịch bản giả định giảng viên đưa file qua kênh lớp đang dùng; nếu học viên chạy trên máy cá nhân, cần thử trước rằng thả file vào folder và Refresh chạy ở **cả** máy có folder khác đường dẫn tham số (đúng điều C2 Level 4 muốn kiểm).
- **Bảng lỗi Slide 16 (8 bước)** lấy từ sheet 2 của `Dap_an_Capstone_HatViet.xlsx` (8 lỗi cài sẵn) và Course Plan B4. Thứ tự bước trong query của học viên có thể khác; slide dùng làm bảng dò, không phải đáp án duy nhất.
- **Rubric chấm "RAG có biểu tượng".** Brief Hạt Việt dùng ✔ ▲ ✘ như B6; ngưỡng 90% theo KPI Dictionary. Nhất quán với B6.
