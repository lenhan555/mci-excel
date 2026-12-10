# Phác bài nhanh B1, B2 (bản nháp, 10/12/2026)

Mục tiêu: giảm thời gian KPI Definition Card, thang 5 tầng câu hỏi, viết insight; thay bằng bài nhanh 5–10 phút sau mỗi mục công cụ, học viên tự làm và tự đối chiếu.

Quy ước chung cho bài nhanh:
- Mỗi buổi một file `Practice/B<n>_Bai_Nhanh.xlsx` (mỗi bài một sheet `BN<số>_<chủ_đề>`) và `Practice/B<n>_Bai_Nhanh_Answer.xlsx`. Không gộp vào file Dirty/Answer (file Answer là file khởi đầu buổi sau).
- Dựng bằng `_generator/`, số liệu tính từ dataset MCI Mart. Không dùng lại file hay dữ liệu của bộ reference (tài liệu thương mại), chỉ lấy ý dạng bài.
- Mỗi sheet có: đề 2–4 dòng, ô làm bài nền xanh nhạt `E2EFDA`, ô **Tự kiểm** (COUNTIF/tổng/đối soát = 0) cho ra ✔ khi đúng.
- Hai loại bài: **[Tách]** = tách từ phần thực hành cuối buổi hiện có; **[Mới]** = bài mới, cần dựng sheet riêng.
- Số tự kiểm ghi "(script tính)" là chưa có trong meta, sẽ lấy khi dựng; không gõ tay. Số đã ghi lấy từ `2_Dataset/README.md` hoặc `Dap_an_loi`.
- Cột "Ý từ" chỉ sheet trong `4_Reference/Excel+Demo+Workbooks/` mà bài lấy ý.

---

## B1: Nền tảng Excel & dữ liệu có cấu trúc

### Cắt giảm
| Phần | Hiện tại | Sau |
|---|---|---|
| Quy trình BI 5 bước + bản đồ Brick | 10' | 5': một slide quy trình, bỏ bản đồ Brick khỏi lời giảng |
| Câu hỏi mở buổi gắn "Tầng 1 — Descriptive" | có | giữ câu hỏi, bỏ nhãn tầng |
| Quiz + insight cuối buổi | 10' | 5': quiz + một câu nói miệng "file này giờ dùng được chưa, vì sao" |
| Thực hành 35' dồn cuối buổi | 35' | rải thành BN6–BN8 |
| Circle Invalid Data | có | bỏ (chốt 10/12/2026) |

### Bài nhanh
| # | Sau mục | Bài | Loại | Ý từ | Dữ liệu | Phút | Tự kiểm |
|---|---|---|---|---|---|---|---|
| BN1 | Phím tắt | **Đi nhanh trong 6.000 dòng:** Ctrl+↓ tới dòng cuối, Ctrl+Shift+↓ chọn cột, đọc Count/Sum trên Status Bar; Ctrl+Home; Alt Key Tips mở Filter | [Mới] | S2 `Shortcuts` | Bản sạch Sales Q1 | 5 | Dòng cuối = 6188; Sum Quantity (script tính) |
| BN2 | Cú pháp công thức | **Công thức đầu tiên:** bảng 3 tháng có Doanh thu và Target → gõ Chênh lệch = Doanh thu − Target, % đạt = Doanh thu / Target | [Mới] | S2 `Simple Programming` | Số tháng T1–T3/2025 + `Target_2025` | 5 | % đạt T1 = 120,6%, T2 = 82,5%, T3 = 94,6% |
| BN3 | Tham chiếu & F4 | **Dự phóng doanh thu:** 3 miền × 6 tháng, mỗi miền một tốc độ tăng ở cột B; một công thức duy nhất kéo ra cả bảng (`$B4` cố định cột, `C$3` cố định dòng) | [Mới] | S2 `Reference Types` | Doanh thu T3/2025 theo miền | 7 | Tổng bảng (script tính); ô kiểm "kéo sang phải không trôi" |
| BN4 | Lỗi & Auditing | **Sửa báo cáo hỏng:** bảng tính chi phí mở cửa hàng có 6 ô lỗi cài sẵn (#DIV/0!, #N/A, #REF!, #VALUE!, #NAME?, một ô quên `$`); dùng Trace Precedents, Evaluate Formula, Watch Window | [Mới] | S2 `Auditing Tools` | Bảng giả định cửa hàng | 7 | `=SUMPRODUCT(--ISERROR(vùng))` = 0 và tổng = số đúng (script tính) |
| BN5 | Trước Tidy data | **Hồ sơ chất lượng cột:** trên file Dirty, với Quantity và Order_Date tính COUNTA, COUNT, COUNTBLANK; số ô "không phải số" = COUNTA − COUNT | [Mới] | S4 `Data Profiling` | `B1_MCI_Mart_Q1_2025_Dirty.xlsx` | 5 | Quantity dạng chữ = 15, Order_Date dạng chữ = 20 (cần kiểm: dòng tổng có thể làm lệch phép đếm) |
| BN6 | Tidy data + Table | **Làm phẳng báo cáo:** xử lý lỗi 1–5 (tiêu đề, ô gộp, dòng tổng, dòng trống) → Ctrl+T, đặt tên `tblSales` | [Tách] | — | File Dirty | 10 | Table 6.187 dòng (Status Bar Count) |
| BN7 | Structured reference | **Revenue và Pct_Share:** thêm 2 cột tính, Pct_Share dùng `$`/tổng cố định | [Tách] | — | `tblSales` | 5 | Tổng Revenue 941.454.000; tổng Pct_Share = 100% |
| BN8 | Data Validation | **Tìm và chặn lỗi nhập liệu:** dùng Filter tìm Store_Code lạ và Quantity ≤ 0 → sửa; đặt Validation Store_Code (List từ Store) và Quantity (Whole > 0), gõ thử giá trị sai để thấy Excel chặn | [Tách] | — | `tblSales` | 7 | `COUNTIF(Store_Code,"ST3")` = 0 và `COUNTIF(Quantity,"<=0")` = 0 (trước khi sửa: 3 và 2) |
| BN+ | (học viên khá) | Flash Fill tách tên SP và quy cách ("Nước suối" / "500ml") | [Mới] | — | Product | — | Số dòng tách đúng (script tính) |

### Thời lượng (150')
Giới thiệu 5 · phiên bản 10 · giao diện 10 · phím tắt 10 + BN1 5 · nghỉ 10 · cú pháp 5 + BN2 5 · tham chiếu 10 + BN3 7 · lỗi & Auditing 8 + BN4 7 · BN5 5 · tidy & Table 8 + BN6 10 · BN7 5 · Validation 7 + BN8 7 · quiz 5 = **139'**, dư khoảng 10'.

---

## B2: Hàm cho phân tích

### Cắt giảm
| Phần | Hiện tại | Sau |
|---|---|---|
| Recap + KPI Definition Card + Dimension/Measure/Grain | 10' | 5': Dimension/Measure/Grain giữ 1 slide; KPI Card chỉ phát mẫu làm tài liệu tra cứu, bỏ yêu cầu "đủ 3 card" |
| Sheet `KPI_Card` trong file Answer | có | giữ làm ví dụ đọc, không bắt điền |
| Câu hỏi mở gắn "Tầng 1" | có | bỏ nhãn tầng |
| Quiz + insight | 10' | 5': quiz; câu "T1 gần gấp đôi T2" nói miệng, để mở cho B3 |
| Thực hành tổng hợp 30' | 30' | 15': các bước đã luyện ở bài nhanh, giờ chỉ ráp vào case |
| Lý thuyết lookup 25', text & date 15' | 40' | 18' và 10', bù cho bài nhanh |

### Bài nhanh
| # | Sau mục | Bài | Loại | Ý từ | Dữ liệu | Phút | Tự kiểm |
|---|---|---|---|---|---|---|---|
| BN1 | IF/IFS/AND/OR | **Gắn cờ cho sản phẩm** (nhiều cột cờ từ một bảng): IFS phân hạng giá (Cao/Trung/Thấp); AND đánh dấu "Biên mỏng" khi biên < 20% và giá ≥ 100.000; OR + ISBLANK đánh dấu "Thiếu giá vốn" (bài cài sẵn 3 ô trống); IFERROR cho cột biên | [Mới] | S3 `Weather Data` (Freeze/Climate/Missing Data) | Product (40 SP) | 7 | COUNTIF từng nhãn (script tính); "Thiếu giá vốn" = 3 |
| BN2 | Thống kê mô tả | **Đơn hàng điển hình trông thế nào:** nối tiếp `Demo_ThongKe` (đã có COUNT, AVERAGE, MEDIAN): thêm MODE.SNGL, PERCENTILE.INC 25% và 75%, LARGE thứ 10, SMALL thứ 10 | [Mới] | S4 `Basic Stats Functions` | Giá trị 3.144 đơn Q1 | 6 | COUNT = 3.144; P25 ≤ Median ≤ P75 (số: script tính) |
| BN3 | SUMIFS/COUNTIFS/AVERAGEIFS | **Bảng theo dõi một cửa hàng:** chọn Store_Code ở ô dropdown → Doanh thu, Số dòng, TB/dòng theo T1, T2, T3 | [Mới] | S4 `Team Salary Dashboard` | `tblSales` + Store | 8 | Cộng 12 cửa hàng = 941.454.000; T1 cả công ty = 425.850.000 |
| BN4 | XLOOKUP, Laws of Lookups | **Tra giá vốn và bắt khóa trùng:** XLOOKUP Unit_Cost cho 10 mã; COUNTIF tìm mã xuất hiện > 1 lần | [Tách + Mới] | — | `B2_Product_DuplicateKey` | 7 | Đúng 1 mã trùng (P021) |
| BN5 | INDEX/MATCH | **Tra target theo 2 chiều:** hai ô dropdown (Cửa hàng, Tháng) → target bằng `INDEX(…, MATCH(cửa hàng), MATCH(tháng))`; làm lại bằng XLOOKUP lồng | [Mới] | S8 `Price Checker Example` | `Target_2025` | 5 | ST01 × 2025-01 = 36.000.000; tổng cột 2025-01 = 353.000.000 |
| BN6 | Lookup xấp xỉ | **Bậc chiết khấu theo giá trị dòng:** bảng bậc 0 / 200.000 / 500.000 / 1.000.000 → XLOOKUP `match_mode` −1. Nội dung mới, cần thêm 1 slide | [Mới] | S5 `Fuzzy Match Lookup`, `GDP Category` | `tblSales` | 5 | COUNTIF số dòng mỗi bậc (script tính), tổng = 6.187 |
| BN7 | Text | **Làm sạch tên khách hàng:** danh sách 30 KH bị viết hoa/thường lẫn lộn, thừa dấu cách → TRIM + PROPER; tách Tên (chữ cuối) bằng TEXTAFTER hoặc RIGHT/SUBSTITUTE; LEN kiểm dấu cách thừa | [Mới] (thay bài MID mã đơn, trùng `Demo_Text`) | S6 `Raw Data`, S2 `Formula Syntax` | Customer (30 dòng làm bẩn) | 5 | Số dòng LEN(gốc) ≠ LEN(đã sửa) (script tính); 0 ô còn dấu cách đôi. Cần kiểm PROPER với chữ có dấu trên Excel thật |
| BN8 | Date | **Thẻ thâm niên cửa hàng:** từ Open_Date tính số tháng hoạt động đến 31/03/2025 (DATEDIF "m"), thứ khai trương (TEXT "dddd"), ngày cuối tháng khai trương (EOMONTH), số ngày làm việc tháng 3/2025 (NETWORKDAYS). Dùng ngày cố định, không dùng TODAY, để số tự kiểm không đổi | [Mới] | S7 `Date_Time Functions` | Store (12 cửa hàng) | 5 | ST12 = 9 tháng; NETWORKDAYS tháng 3/2025 = 21 |
| BN9 | Thực hành tổng hợp | Ráp vào case: Category, Unit_Cost, COGS, Gross Margin, Tháng/Quý/Thứ, Phân khúc; bảng KPI Vùng × Tháng bằng SUMIFS | [Tách] (rút 30' → 15') | — | `tblSales` | 15 | Sheet `Kiem_tra` hiện có |

### Bài mở rộng (BN+, cho học viên làm xong sớm; không chiếu, không bắt buộc)
| Bài | Ý từ | Dữ liệu | Tự kiểm |
|---|---|---|---|
| Doanh thu bằng một công thức `SUMPRODUCT(Quantity, Unit_Price)` | S4 `SUMPRODUCT` | `tblSales` | = 941.454.000 |
| So hai danh sách: SP có trong Product nhưng ST07 không bán trong tháng 3 (COUNTIFS = 0) | S4 `COUNTIF & SUMPRODUCT` | Product + `tblSales` | Số SP (script tính) |
| Phân phối giá trị đơn theo khoảng 100.000 bằng FREQUENCY | S9 `FREQUENCY` | 3.144 đơn | Tổng tần suất = 3.144 |
| Top 5 SP theo doanh thu của một miền: SORT + FILTER (+ TAKE hoặc SEQUENCE) | S9 `SORT`, `SEQUENCE`, `Combining…` | `tblSales` | Top 1 (script tính) |
| Tô cả dòng của cửa hàng đang chọn trong bảng xếp hạng (định dạng có điều kiện bằng công thức `=$A2=$H$1`) | S5 `XLOOKUP` (scorecard), S8 | Bảng RANK 12 cửa hàng | Đúng 1 dòng được tô |
| Theo dõi tiến độ: ngày 20/03, ST07 đã qua bao nhiêu % tháng và đạt bao nhiêu % target | S7 `Monthly Budget Pacing Tool` | `tblSales` + `Target_2025` | Số % (script tính) |

### Thời lượng (150')
Recap & D/M/G 5 · IF 12 + BN1 7 · thống kê 10 + BN2 6 · SUMIFS 15 + BN3 8 · nghỉ 10 · lookup 18 + BN4 7 + BN5 5 + BN6 5 · text & date 10 + BN7 5 + BN8 5 · BN9 15 · quiz 5 = **148'**. Lớp chậm: bỏ BN6 hoặc BN8 trước (giao về nhà).

---

## Đối chiếu đầy đủ bộ reference (9 file, 41 sheet)

| File | Sheet | Dùng ở | Lý do nếu không dùng |
|---|---|---|---|
| S2 Formulas101 | Formula Syntax | B2 BN7 (một phần) | — |
| | Reference Types | B1 BN3 | — |
| | Auditing Tools | B1 BN4 | — |
| | Shortcuts | B1 BN1 | — |
| | Simple Programming | B1 BN2 | — |
| | Complex Programming (roulette) | — | Trò chơi, xa mục tiêu |
| S3 Logical | Weather Data | B2 BN1 | — |
| S4 Statistical | Team Salary Dashboard | B2 BN3 | — |
| | Basic Stats Functions | B2 BN2 | — |
| | Salary Data | — | Dữ liệu nguồn của 2 sheet trên |
| | SUMPRODUCT | B2 BN+ | — |
| | COUNTIF & SUMPRODUCT | B2 BN+ | — |
| | Data Profiling | B1 BN5 | — |
| S5 Lookup | Hitting / Fielding Data | — | Dữ liệu nguồn |
| | Price Checker Example | B2 BN5 | — |
| | ScrollChart | — | Form control + chart động, hợp B6 hơn; khóa chưa dạy form control |
| | Fuzzy Match Lookup | B2 BN6 | — |
| | XLOOKUP (scorecard) | B2 BN+ (tô dòng) | Phần scorecard trùng ý BN3 |
| | GDP Category | B2 BN6 | — |
| | CHOOSE | — | CHOOSE đã ở handout; bài chọn phép tính kém thực tế |
| S6 Text | Raw Data | B2 BN7 | — |
| S7 Date | Date_Time Functions | B2 BN8 | — |
| | Monthly Budget Pacing Tool | B2 BN+ | — |
| | Sample Data | — | Dữ liệu nguồn |
| S8 Formatting | Price Checker Example | B2 BN5 | — |
| | State Data | B2 BN+ (định dạng có điều kiện) | — |
| S9 Dynamic Array | Intro, SORT, SORTBY, FILTER, UNIQUE, Combining, SEQUENCE, FREQUENCY | B2 BN+ | `Demo_DynamicArray` đã có UNIQUE/FILTER; chỉ đưa vào mở rộng |
| | RANDARRAY, TRANSPOSE, CHOOSE & LET | — | Không cần cho mạch khóa; LET để handout |
| S10 Bonus | Sales Data (chọn năm) | — | Trùng ý BN3 |
| | Weather API, NEW Weather API, API key | — | Cần API key, không chạy trên Mac; file reference còn chứa API key, không phát |
| | Pick a Door, Door1–3 | — | Trò chơi |

Đã đọc: nội dung ô, công thức, định dạng có điều kiện, Data Validation, text box (chỉ S10 có một ghi chú về API key) bằng openpyxl. Chưa mở bằng Excel thật; các drawing ở S2, S4, S5, S7 là biểu đồ, chưa xem hình.

---

## Việc kéo theo nếu chốt
- Course_Plan → v4: sửa Nguyên tắc 1 (bỏ "đóng bằng một câu insight"), bỏ Nguyên tắc 9 (thang 5 tầng), bảng thời lượng B1, B2.
- Kịch bản và deck B1, B2: thêm slide THỰC HÀNH cho mỗi bài nhanh (công thức tách dòng theo quy ước), bỏ slide KPI Card chi tiết, bỏ nhãn tầng; B2 thêm 1 slide lookup xấp xỉ (BN6).
- `build_demos.py` hoặc script mới: dựng `B<n>_Bai_Nhanh.xlsx` + `_Answer` (BN1 B2 cần làm trống 3 ô giá vốn; BN7 B2 cần làm bẩn 30 tên KH); kiểm bằng Excel thật, nhất là PROPER với tiếng Việt có dấu.
- Handout, infographic B1, B2; `2_Dataset/README.md`.
- Rubric B7: quyết định C6 (Insight) thành điểm cộng hay gộp vào C5.
- Bỏ Circle Invalid Data (chốt 10/12/2026): còn ở Course_Plan, `Slide_Script_B1.md` (9 chỗ), BTVN B1 và `build_homework.py`, `grade_b1.py`, `build_demos.py`, `build_docs.py`, `build_files.py`, `infographic_b1.html`, agent `consistency-checker` / `homework-grader`, từ vựng `viet-van-phong-mci`. BTVN B1 đổi thành: tìm lỗi bằng Filter/COUNTIF rồi đặt Validation.
