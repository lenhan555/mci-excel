# Kịch bản slide: Buổi 7, Ôn tập & Thu hoạch (Capstone): "Tự làm trên lớp, sửa bài ngay tại lớp"

> **Phiên bản 0.6 (2026-10-26), bản nháp chờ duyệt.** Soạn theo `Course_Plan.md` (mục Buổi 7, Phụ lục B, Phụ lục F), `Rubric_B7_Capstone.md` và khuôn mẫu `Slide_Script_B6.md`. Mô hình buổi theo quyết định 18/10/2026 (xem "Ghi chú so với Course Plan"): học viên **dựng Data Model ở nhà** trên file khởi đầu nhận cuối B6, **làm bài tại lớp 70 phút** trên chính file đó, rồi giảng viên **sửa bài chung tại lớp**; nhận xét chi tiết **gửi riêng từng học viên sau buổi** (chấm bằng Cowork). Không có phần thuyết trình. Số liệu Hạt Việt Coffee kiểm lại từ `Du_lieu_Capstone/Sales/*.csv`, `GiangVien/New_Month/Sales_2025-12.csv`, `GiangVien/Dap_an_Capstone_HatViet.xlsx` (12 file Sales sau bỏ trùng: 110.028 dòng, 5.733.508.000 VNĐ). Số liệu MCI Mart từ `build_b6_meta.json` và `Course_Plan.md` Phụ lục F.
> **Trạng thái 07/12/2026:** mỗi buổi chỉ một deck `Slide_B7.pptx` (không dựng `_HocVien`); deck có notes (kể cả đường dẫn `GiangVien/…`) và lời giải, nên **không phát `.pptx` cho học viên trước buổi**. Shape `Answer …` ở slide 8–12, 21, 25, 26 hiện khi bấm. Sửa theo rà soát 07/12: số 116.139 / 12 dòng trùng (Slide 19), phiếu lý lịch ghi rõ ba query và nối với 14 dòng Applied Steps (Slide 14), bỏ chỉ dẫn `Ghi_chu_DAX` khỏi chữ trên Slide 23; dựng lại deck, handout, PDF bằng Word.
>
> **Trạng thái 26/10/2026:** đủ 8 ảnh deck và 4 ảnh handout trong `Materials/B7/Images/` (khớp `_DANH_SACH_ANH.md`), không còn khung [CHỤP]. Lượt 26/10 sửa nguồn: bỏ lời nhắc nội bộ khỏi chữ trên slide 20, 21, 22, 29 (bản `_HocVien` giữ các shape này), đưa ba video hướng dẫn vào bảng "File dùng trong buổi" và việc ở nhà, gom việc làm tay bằng Excel vào mục "Việc tay trước khi phát"; **chưa dựng lại deck**. Hai file giảng viên còn chờ Mark as Date Table (làm tay). Trạng thái 20/10/2026: có kịch bản, deck (`Slide_B7.pptx` + `_HocVien`, `build_slides_b7.py`), **file khởi đầu `B7_KhoiDau_HatViet.xlsx`** (dựng lại 18/10: chỉ có Power Query và Calendar nạp vào Data Model, chưa có quan hệ và measure) và **`GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx`** (đủ 7 quan hệ và 6 measure cơ sở, `Kiem_tra_KhoiDau` 15/15 ✔). Bản mẫu giảng viên `GiangVien/B7_Mau_GiangVien.xlsx` đã dựng (`Kiem_tra_Mau` 38/38 ✔); kịch bản đã khớp sheet và ô của bản mẫu. Brief, rubric, handout và infographic đã có nguồn theo quyết định 18/10. Đã sửa N1 và C-1–C-6, dựng lại hai deck, brief, handout và infographic; đã rà phạm vi sửa. Hai deck 31 slide, không còn ảnh S17; bản học viên không notes, shape đáp án hoặc [CHỤP]. Brief PDF 6 trang; handout PDF 9 trang, đủ 4 ảnh. Hai PDF lượt này xuất bằng LibreOffice dự phòng do Word bị kẹt hộp quyền truy cập; đã kiểm bố cục từng trang. Các bản trước: `Slide_Script_B7.bak_80phut.md` (không có dựng mẫu), `Slide_Script_B7.bak_v02_dungmau.md` (giảng viên dựng mẫu 100 phút).

## Cách dùng kịch bản

- **Lời giảng** là lời nói mẫu; nói theo giọng của giảng viên nhưng giữ đủ **ý chính** và **câu hỏi cho lớp** (in đậm).
- Dòng *(→ …)* là chỉ dẫn hành động. Đường dẫn file tính từ thư mục buổi này (`1_Sessions/B7_Capstone/`).
- **B7 khác B1–B6:** học viên làm **trên file của chính mình** từ đầu khối làm bài; giảng viên **không** dựng mẫu trước lớp. Giảng viên đi vòng, ghi lỗi thường gặp (mẫu ghi ở "Phiếu đi vòng" cuối kịch bản) để sửa chung.
- **Vì 70 phút không đủ cho 6–8 giờ của brief**, phần việc chia hai:
  - **Ở nhà, trước Buổi 7:** học viên nhận **file khởi đầu** `B7_KhoiDau_HatViet.xlsx` cuối B6 cùng brief. File đã có Power Query (tham số `DataFolder`, query `Sales`, lookup, Target Unpivot) và Calendar, đã nạp vào Data Model, **chưa có quan hệ và measure**. Theo sheet `Huong_dan`, học viên lưu thành `B7_<HoTen>.xlsx`, đổi `DataFolder`, tạo 7 quan hệ, Mark as Date Table, tạo 6 measure cơ sở (5 measure KPI `Total Revenue`, `Total COGS`, `Total Commission`, `Orders`, `Total Target`, cộng `Sales Rows` chỉ để đếm dòng đối soát), rồi tự kiểm bằng sheet `Kiem_tra_KhoiDau` (15 dòng ✔). Kèm file khởi đầu, học viên nhận **ba video hướng dẫn** trong `Video/` (xem bảng "File dùng trong buổi") để xem trước khi dựng.
  - **Tại lớp, 70 phút:** trên chính `B7_<HoTen>.xlsx`, học viên làm **C1 Brief, C4 Measure dẫn xuất và KPI Card, C5 Dashboard, C6 Insight** và **bài kiểm tra Refresh (C2)**. **C3** chấm trên Data Model trong file nộp cuối buổi.
  - **Chưa dựng xong ở nhà:** giảng viên đưa `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` (file khởi đầu đã đủ quan hệ và measure) ngay đầu Phần 2 để theo kịp. Điểm C3 của những bạn này **ghi là đề xuất, chờ giảng viên chốt**.
- **Nhịp khối làm bài:** mỗi chặng kết thúc bằng một **số khóa** để học viên tự đối chiếu. Chặng nào chưa xong khi hết giờ thì **nộp phần đã có**, không kéo dài.
- **Feedback cá nhân:** sau buổi, Cowork chấm bài nộp theo rubric; nhận xét từng học viên có ảnh đối chiếu "bài của bạn / đáp án" (theo `CLAUDE.md`, mục Chấm bài), điểm làm tròn số nguyên.
- **Máy:** Excel 365 Windows có Power Pivot (đã yêu cầu từ B4). Không cần Internet.
- **Không dùng** `Sales_2025-12.csv` trước Slide 19; học viên **không** có file này.

## Quy ước

Loại slide: BÌA · CHIA PHẦN · KHÁI NIỆM · CÔNG CỤ · THỰC HÀNH · QUIZ · TỔNG KẾT. **[CHỤP]** ảnh chụp Excel 365 Windows; **[VẼ]** sơ đồ khái niệm. Nguồn PDF chỉ để trong kịch bản, không ghi lên slide.

**File dùng trong buổi** (đường dẫn từ `1_Sessions/B7_Capstone/`):

| File | Công dụng | Slide |
|---|---|---|
| `Brief/Capstone_Brief_HatViet.pdf` (+ `.docx`) | Brief đã phát cuối B6: thư khách hàng, thuật ngữ, số đối soát, rubric Student-Friendly | 2, 15, 23, 28 |
| `Du_lieu_Capstone/` | Thư mục mà tham số `DataFolder` trỏ tới (đường dẫn **có dấu `\` ở cuối**, ví dụ `D:\Capstone\Du_lieu_Capstone\`). Query `Sales` đọc thư mục con `Du_lieu_Capstone\Sales\` (12 CSV); lookup và Target đọc hai file Excel cùng cấp | 1, 14, 19, 22 |
| `Du_lieu_Capstone/HatViet_Lookups.xlsx` · `HatViet_Target_2025.xlsx` | Nguồn của lookup và Target (đã nạp vào file khởi đầu) | 14, 22 |
| `B7_KhoiDau_HatViet.xlsx` (thư mục buổi; dựng lại 18/10/2026) | **File khởi đầu**, phát cuối B6 cùng brief: Power Query + Calendar đã nạp vào Data Model, **chưa có quan hệ và measure**. Sheet `Huong_dan` (các bước dựng Data Model ở nhà), `Kiem_tra_KhoiDau` (15 dòng CUBEVALUE tự kiểm mô hình), `Doi_soat` (số trước/sau Refresh). Học viên lưu thành `B7_<HoTen>.xlsx`, dựng Data Model ở nhà, mang đến lớp | 1, 2, 13, 14–19, 22 |
| `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` (đã dựng, `Kiem_tra_KhoiDau` 15/15 ✔) | File khởi đầu **đã đủ** 7 quan hệ và 6 measure cơ sở. Giảng viên đưa đầu Phần 2 cho bạn chưa dựng xong mô hình ở nhà; C3 của bạn đó ghi là đề xuất chờ giảng viên chốt | 13, 14, 22 |
| `GiangVien/New_Month/Sales_2025-12.csv` | File tháng mới cho bài kiểm tra Refresh. Chỉ giảng viên giữ, đưa ở Slide 19; học viên thả vào `Du_lieu_Capstone\Sales\` | 19 |
| `GiangVien/B7_Mau_GiangVien.xlsx` (đã dựng 18/10/2026, `Kiem_tra_Mau` 38/38 ✔) | Bản mẫu giảng viên: `Dashboard` (ô B6 thẻ Doanh thu, D7 target, D8 % target, B9 RAG, D10 YoY; bảng RAG chi nhánh M32:P42; 3 Slicer ở cột R: Tháng, Kênh bán, Chi nhánh; Protect Sheet không mật khẩu, Slicer mở khóa), `Brief` (A8:H13 bốn câu hỏi, A15:B19 dữ liệu chưa trả lời được), `KPI_Cards` (A5:K15 11 thẻ; cột H measure, cột I tính tay từ B26:B33; B37:B43 phép thử C4), `Pivot_Target` (A5, F5), `Insight` (A5:I8), `Doi_soat` (D5:E6, A9:C12), `Ghi_chu_DAX` (D5:D20), `Kiem_tra_Mau`. Dùng để sửa bài và làm đáp án tham chiếu | 16, 21–26 |
| `GiangVien/Dap_an_Capstone_HatViet.xlsx` (sheet `Doi_soat`, `Loi_cai_san`, `Cau_chuyen`, `KPI_Tham_chieu`) | Số đối soát, lỗi cài sẵn, 4 câu chuyện, KPI tham chiếu. Chỉ giảng viên | 9–12, 14, 16, 23, 25, 26 |
| `Rubric_B7_Capstone.md` | Rubric đầy đủ (giảng viên). Học viên dùng bản Student-Friendly trong brief | 28 |
| `Video/B7_Video_HuongDan.mp4` (+ `.srt`, 9 phút 49 giây; lời đọc: `Video/Script/Kich_ban_Video_B7.md`) | **Phát cho học viên** cùng file khởi đầu và brief cuối B6, xem ở nhà trước B7. Slide và giọng đọc đi qua chặng âm một (dựng Data Model ở nhà) và sáu chặng làm bài, mỗi chặng kèm số khóa; ảnh lấy từ deck (S14a, S14b, S16, S19a, S19b). Để học viên biết trước luật chơi 70 phút và tự dựng mô hình ở nhà | 13–19 (cùng nội dung) |
| `Video/B7_Video_HuongDan_Demo.mp4` (+ `.srt`, 6 phút 22 giây; `Video/Script/Kich_ban_Video_B7_Demo.md`) | **Phát cho học viên**, cùng lúc với video trên. Thao tác Excel thật: kéo 7 quan hệ trên bản sao file khởi đầu (chặng âm một), kiểm `Kiem_tra_KhoiDau` trên `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx`, rồi đi qua bản mẫu giảng viên (Brief, KPI_Cards, Ghi_chu_DAX, Dashboard) và bài Refresh. Xem "Ghi chú so với Course Plan", mục Video | 13–19 |
| `Video/B7_Video_HuongDan_TungBuoc.mp4` (+ `.srt`, 12 phút 48 giây; `Video/Script/Kich_ban_Video_B7_TungBuoc.md`) | **Phát cho học viên**, cùng lúc với hai video trên. Dựng từng bước trên Excel thật từ `B7_KhoiDau_DaCoMoHinh.xlsx`: 7 quan hệ, 10 measure dẫn xuất và trợ giúp, định dạng, Mark as Date Table, sheet Brief, KPI_Cards, Pivot và chart từ Data Model, 2 Slicer, sheet Insight, bài Refresh. Xem "Ghi chú so với Course Plan", mục Video | 13–19 |
| `Handout/B7_Handout.docx` / `.pdf` | Handout tự học sau buổi (`_generator/build_docs_b7.py`, PDF xuất bằng Word) | 31 |
| `Handout/B7_Infographic_TomTat.png` | Infographic tóm tắt buổi (nguồn `_generator/infographic_b7.html`), phát riêng | 31 |
| `GiangVien/B7_Mau_GiangVien_Quay.xlsx` | **File nội bộ, không phát.** Sản phẩm của lần quay video từng bước (`2_Dataset/_generator/demo_b7_rec.py`): dựng từ `B7_KhoiDau_DaCoMoHinh.xlsx`, trạng thái sau bước Insight, chưa Refresh tháng 12. Không video nào bảo học viên mở file này. Đáp án tham chiếu khi sửa bài vẫn là `GiangVien/B7_Mau_GiangVien.xlsx` | (không dùng trên lớp) |

**Số liệu dùng trong buổi:**

| Chỉ tiêu | Giá trị |
|---|---|
| Hạt Việt, 12 file Sales | Thô **110.039** dòng, **11** dòng trùng tuyệt đối (1 dòng mỗi file 2025-01…11), sạch **110.028** dòng, doanh thu **5.733.508.000** VNĐ |
| Lỗi cài sẵn mỗi file 2025 | 18 dòng `Branch_Code` dính dấu cách cuối (thô có 20 mã cho 10 chi nhánh), 5 dòng `SKU` viết thường, 1 dòng trùng |
| Định dạng nguồn | `Order_Time` dạng chữ `dd/mm/yyyy hh:mm`; `Unit_Price` có dấu chấm ngăn nghìn kiểu Việt Nam (`"45.000"`) |
| `tblProduct` | `BK03` trùng khóa: dòng cũ giá vốn 23.000 (Updated_At 01/11/2023), dòng hiện hành 25.000 (01/06/2024) |
| Target 2025 | Tổng **3.167.400.000**; tiêu đề ở dòng 3, dòng TỔNG CỘNG cuối, tháng dạng cột, HV10 trống tháng 1–8. Target T1/2025 **273.400.000** |
| `Kiem_tra_KhoiDau` (15 dòng) | Số dòng 110.028 · doanh thu 5.733.508.000 · 69.045 đơn · Target 3.167.400.000 · T1/2025: doanh thu 236.751.800, 2.772 đơn, COGS 78.462.000, hoa hồng 6.758.295, Target 273.400.000 · GRAB 700.341.700 · miền Trung T10 doanh thu 51.979.900, Target 66.700.000 · Cà phê 1.999.229.100 · Silver 378.718.100 · Target HV10 84.100.000 |
| File tháng mới `Sales_2025-12.csv` | 6.100 dòng thô, **6.099** sau bỏ trùng (cùng 3 lỗi như các file 2025), doanh thu **338.081.500** VNĐ |
| **Sau khi thêm tháng 12 và Refresh** | **116.127** dòng, **6.071.589.500** VNĐ |
| Quy tắc RAG của brief | ✔ Đạt ≥ 100% · ▲ Cảnh báo 90% đến dưới 100% · ✘ Không đạt dưới 90% |
| Câu chuyện ẩn #1 kênh giao hàng | Tỷ trọng doanh thu kênh giao hàng T1/2025 **11,8%** → T11 **34,0%**; GM% toàn chuỗi trước hoa hồng 66,9% → 69,0%, **sau hoa hồng 64,0% → 60,8%** |
| Câu chuyện ẩn #2 bão miền Trung 07–20/10/2025 | Đạt target tháng 10: HV04 **73,9%**, HV05 **86,1%**, HV06 **75,5%**; 6 chi nhánh còn lại (không tính HV10) 107,4%. Tháng 11: 106,2% · 107,6% · 100,9% |
| Câu chuyện ẩn #3 HV10 Cần Thơ khai trương 01/09/2025 | YoY toàn chuỗi vs like-for-like: T9 **21,3% vs 15,5%** · T10 **15,7% vs 7,4%** · T11 **26,9% vs 16,4%**. HV10 đạt target T9 64,8% · T10 94,4% · T11 113,5% |
| Câu chuyện ẩn #4 Cold Brew ra mắt 01/06/2025 | Tỷ trọng trong doanh thu Cà phê T6 **7,0%** → T11 **22,0%**; CF02 30,8% (T5) → 19,5% (T11); GM% nhóm Cà phê 71,7% (T6) → 73,6% (T11) |
| 6 câu chuyện MCI Mart (Phụ lục F) | #1 Tết · #2 ST07 cải tạo · #3 ST12 khai trương · #4 Target lệch mùa Tết (T1 ~121%, T2 ~83%) · #5 GM% 2025 cao hơn 2024 · #6 cuối tuần cao hơn |

**Tổng:** 31 slide, 150 phút (20 ôn tập + 70 làm bài + 40 sửa bài + 20 tổng kết), đúng khung Course_Plan; 70 phút thuyết trình được thay bằng làm bài và sửa bài tại lớp.

---

## Phần 0 — Mở đầu (2 phút · slide 1–2)

### Slide 1 · BÌA · 0.5'
- **Trên slide:** MCI / Consulting & Analytics / **Excel for Business Intelligence Analyst** / Buổi 7: Ôn tập & Thu hoạch (Capstone) / "Mở sẵn: B7_<HoTen>.xlsx (Data Model đã dựng ở nhà) và thư mục Du_lieu_Capstone/"
- **Ảnh:** [VẼ] nền theo Style spec.

**Lời giảng:**
> Chào cả lớp, chào mừng đến buổi cuối. Sáu buổi qua các bạn học từng viên gạch. Hôm nay là buổi **ghép chúng lại thành một dự án và sửa bài ngay tại lớp**. Mình nhắc: mở sẵn hai thứ các bạn nhận cuối Buổi 6. Một là thư mục `Du_lieu_Capstone/`. Hai là file `B7_<HoTen>.xlsx`, tức file khởi đầu `B7_KhoiDau_HatViet.xlsx` các bạn đã lưu tên mình và dựng Data Model ở nhà. Hôm nay các bạn **tự làm phần còn lại của dự án ngay trên lớp**, mình sửa bài chung ngay sau đó.

### Slide 2 · KHÁI NIỆM · Câu hỏi mở buổi và lịch 150 phút · 1.5'
- **Trên slide:** *"Một chuỗi cà phê gửi bạn 12 file CSV và một lá thư mơ hồ. Trong 70 phút, bạn đưa được gì cho Ban điều hành?"* · nhãn Tầng 1–5 trên bộ dữ liệu mới.
- **Lịch:**

| Phút | Việc | Học viên làm |
|---|---|---|
| 20 | Ôn tập: 3 chuỗi xương sống, "3 điều cần nhớ" mỗi buổi, xếp câu chuyện vào 5 tầng, quiz | Trả lời, xếp tầng |
| 70 | **Làm bài tại lớp**: kiểm nhanh Data Model đã dựng ở nhà, Brief → Measure → Dashboard → Insight, rồi bài kiểm tra Refresh; nộp file cuối khối | **Tự làm**; giảng viên đi vòng |
| 40 | **Sửa bài chung** theo từng tiêu chí C1–C6, mở bốn câu chuyện ẩn | Đối chiếu bài của mình |
| 20 | Tổng kết, cách nhận feedback cá nhân, nộp lại, lộ trình tiếp theo | Nghe, hỏi |

- **Hẹn trước (cuối buổi dùng gì):** (1) đầu phần làm bài, kiểm nhanh **Data Model các bạn dựng ở nhà** trong `B7_<HoTen>.xlsx` (từ file khởi đầu `B7_KhoiDau_HatViet.xlsx` nhận cuối B6); mọi chặng sau làm trên file này; (2) cuối phần làm bài, giảng viên đưa **file tháng mới** `Sales_2025-12.csv` để Refresh trên chính file của các bạn; (3) trong dữ liệu Hạt Việt có **bốn câu chuyện** cài sẵn, các bạn tự tìm, đến phần sửa bài mình mở cả bốn; (4) **nhận xét chi tiết** gửi riêng từng bạn sau buổi.
- **Ảnh:** [VẼ] bốn khối thời gian.
- **Chân slide:** Brief: Brief/Capstone_Brief_HatViet.pdf (thư khách hàng, mục "Dữ liệu được cung cấp")

**Lời giảng:**
> **Câu hỏi cho lớp: nhận một lá thư kiểu "doanh thu có vẻ nhỉnh hơn nhưng không chắc lợi nhuận có tăng", việc đầu tiên bạn làm là gì?** *(→ chờ 2–3 câu trả lời)* Nhiều người mở dữ liệu ra ngay. Hôm nay mình đổi thứ tự: viết câu hỏi trước, rồi mới đụng tới dữ liệu.
>
> Buổi này khác sáu buổi trước ở chỗ **các bạn làm cả dự án trong bảy mươi phút**, rồi mình sửa bài ngay trên lớp. Bốn điều mình hẹn trước. **Một:** đầu phần làm bài, mình kiểm nhanh Data Model các bạn đã dựng ở nhà trên file khởi đầu, vì bảy mươi phút trên lớp không đủ để dựng cả mô hình. Bạn nào chưa dựng xong, mình đưa một file đã có mô hình để theo kịp. **Hai:** cuối phần làm bài, mình đưa một file tháng mới để các bạn Refresh trên file của mình. **Ba:** trong dữ liệu có bốn câu chuyện cài sẵn, mình không nói trước; đến phần sửa bài mình mở cả bốn để các bạn đối chiếu với điều mình đã tìm. **Bốn:** nhận xét chi tiết từng bạn mình gửi riêng, không đọc trên lớp.

---

## Phần 1 — Ôn tập (18 phút · slide 3–12)

### Slide 3 · CHIA PHẦN · 0.4'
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

### Slide 8 · KHÁI NIỆM · Lời giải: câu chuyện, công cụ, tầng · 1.5'
- **Trên slide:** khung đề (cột `#` có tên câu chuyện, ba cột còn lại để trống) để học viên tự điền; bảng lời giải dưới đây đè lên khung, hiện khi bấm (shape tên `Answer …`, bản học viên chỉ còn khung đề).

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
> B. Trung bình của biên từng dòng không bằng biên của tổng. Rubric C4 viết rõ: so tỷ lệ với phép tính tay từ các tổng cùng bộ lọc; **lệch là Level 2 kể cả khi mọi KPI dạng tổng đều đúng**. Các bạn sẽ gặp đúng phép thử này ở Slide 16 và 23.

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

## Phần 2 — Làm bài tại lớp (70 phút · slide 13–19)

### Slide 13 · CHIA PHẦN · Luật chơi 70 phút · 0.5'
- **Trên slide:** MCI / **2. Làm bài tại lớp: 6 chặng, 1 file, 70 phút**

| Chặng | Việc | Tiêu chí | Phút | **Số khóa** |
|---|---|---|---|---|
| 0 | Kiểm nhanh Data Model đã dựng ở nhà | C3 (nền) | 2,5 | `Kiem_tra_KhoiDau` 15/15 ✔ · 110.028 dòng · 5.733.508.000 |
| 1 | Brief | C1 | 10 | 4–5 câu hỏi, mỗi câu đủ chỉ số · chiều · thời gian · mốc so sánh |
| 2 | Measure dẫn xuất và KPI Card | C4 | 17 | Tháng 1/2025: 236.751.800 · 2.772 đơn · AOV 85.408 · GM 66,9% |
| 3 | Dashboard | C5 | 20 | Thẻ Doanh thu tháng 1 **86,6% target ✘** |
| 4 | Insight SCR | C6 | 10 | 2 câu SCR có con số, kiểm chứng, đề xuất |
| 5 | Bài kiểm tra Refresh, nộp file | C2 | 10 | **116.127** dòng · **6.071.589.500** VNĐ |

- **Việc trước buổi (đã giao cuối B6):** xem video hướng dẫn B7, dựng Data Model trên `B7_KhoiDau_HatViet.xlsx` theo sheet `Huong_dan`, lưu thành `B7_<HoTen>.xlsx`. Chưa xong thì giơ tay ở chặng 0, nhận file đã có mô hình.
- **Dải dòng chảy [VẼ]** (chân slide 14–19, đậm vị trí đang làm): `Mô hình dựng ở nhà ▶ Brief ▶ Measure ▶ Dashboard ▶ Insight ▶ (tháng mới) Refresh ▶ Nộp`.
- **Ảnh:** [VẼ] dải sáu chặng.

**Lời giảng:**
> Bảy mươi phút, sáu chặng, một file: chính file `B7_<HoTen>.xlsx` các bạn đã dựng Data Model ở nhà. Việc trước buổi đó là chặng "âm một" của bài; chặng 0 hôm nay chỉ là hai phút kiểm lại nó bằng sheet `Kiem_tra_KhoiDau` các bạn đã dùng ở nhà. Mỗi chặng kết thúc ở một **số khóa**: con số này các bạn phải ra giống mình, nếu ra khác thì quay lại tìm nguyên nhân thay vì chạy tiếp. Hết giờ chặng nào thì chuyển chặng đó, **nộp phần đã có** còn hơn không nộp. Mình sẽ đi vòng, không giúp làm hộ nhưng sẽ hỏi.

### Slide 14 · KHÁI NIỆM · Chặng 0: kiểm nhanh Data Model đã dựng ở nhà · 2.5'
- **Trên slide:**
  - **`B7_<HoTen>.xlsx`:** là file khởi đầu `B7_KhoiDau_HatViet.xlsx` nhận cuối B6 (Power Query theo kỹ thuật **B4** + Calendar, đã nạp vào Data Model), các bạn đã dựng thêm Data Model ở nhà (kỹ thuật **B5**). Mọi chặng hôm nay làm và nộp trên file này.
  - **Ba sheet có sẵn:** `Huong_dan` (các bước làm ở nhà) · `Kiem_tra_KhoiDau` (15 dòng tự kiểm mô hình, mỗi quan hệ một dòng) · `Doi_soat` (đọc thẳng Data Model, dùng ở Chặng 5).
  - **Kiểm trong 2,5 phút:** `Kiem_tra_KhoiDau` **15/15 ✔** · **7 quan hệ** 1-\* · Calendar đã **Mark as Date Table** · `DataFolder` = thư mục `Du_lieu_Capstone`, **có dấu `\` ở cuối**; **chưa Refresh**.
  - **6 measure cơ sở:** 5 KPI (`Total Revenue` · `Total COGS` · `Total Commission` · `Orders` · `Total Target`) + `Sales Rows` (đếm dòng đối soát).
  - **Còn ✘ hoặc chưa dựng xong:** nhận `B7_KhoiDau_DaCoMoHinh.xlsx`, lưu thành tên mình, làm tiếp.
- **Phiếu lý lịch các query (`Sales`, `tblProduct`, `Target`)** (bước · học ở · vì sao có · nếu thiếu, sau Refresh thấy gì). Các bước này đã nằm sẵn trong file khởi đầu, không ai phải làm lại. Bước 1–7 thuộc query `Sales`, bước 8 thuộc `tblProduct`, bước 9 thuộc `Target`. Applied Steps của `Sales` (ảnh S14a) có 14 dòng: 7 dòng đầu, từ `Source` đến `Removed Columns`, do From Folder tự sinh, gom thành bước 1; ba dòng `Changed Type` là bước 2–3; bốn dòng cuối là bước 4–7.

| # | Bước | Học ở | Vì sao có | Nếu thiếu |
|---|---|---|---|---|
| 1 | From Folder, Combine, **tham số** `DataFolder` | B4 | Gom 12 file; đổi máy không sửa query | Lỗi không tìm thấy nguồn khi đổi máy |
| 2 | Using Locale `Order_Time` | B4 | Ngày dạng chữ Việt Nam | Ngày đảo tháng/ngày hoặc lỗi |
| 3 | Using Locale `Unit_Price` | B4 | `"45.000"` | Giá thành 45 thay vì 45.000 |
| 4 | **Trim** `Branch_Code` | B4 | 18 dòng/file dính dấu cách; thô có 20 mã cho 10 chi nhánh | 20 mã chi nhánh; Merge không khớp |
| 5 | **UPPERCASE** `SKU` | B4 | 5 dòng/file viết thường | Dòng bán không nối được `tblProduct` |
| 6 | **Remove Duplicates** (sau 4, 5) | B4 | 1 dòng trùng/file 2025 (11 dòng) | Dòng và doanh thu đếm đôi |
| 7 | Thêm cột **`Order_Date`** (ngày của `Order_Time`) | B4, B5 | Quan hệ với `Calendar[Date]` cần cột ngày không có giờ | Không nối được Calendar; số theo tháng ra một giá trị lặp |
| 8 | `tblProduct`: giữ `Updated_At` mới nhất | B4, B5 | `BK03` trùng khóa (giá vốn 23.000 và 25.000) | Không tạo được quan hệ 1-\* |
| 9 | Target: bỏ dòng tổng, **Unpivot** tháng | B4 | Dòng 3 là tiêu đề, tháng dạng cột | Target gấp đôi hoặc không nối Calendar |

- **Ảnh:** [CHỤP] S14a: Applied Steps của query `Sales` trong file khởi đầu; S14b: Diagram View đủ 7 quan hệ (hai fact dùng chung `tblBranch` và `Calendar`).
- **Chân slide:** Ảnh: B7_KhoiDau_HatViet.xlsx (Power Query Editor, query Sales) · Diagram View sau khi dựng đủ 7 quan hệ

**Lời giảng:**
> *(→ học viên mở `B7_<HoTen>.xlsx` đã dựng ở nhà, sheet Kiem_tra_KhoiDau; giảng viên chiếu slide)* Chặng 0, hai phút rưỡi. File các bạn đang mở là file khởi đầu nhận cuối buổi 6, đã lưu tên mình và dựng thêm Data Model ở nhà. Kiểm ba điều. Sheet `Kiem_tra_KhoiDau` đủ mười lăm dòng ✔: mỗi quan hệ có một dòng chỉ đúng khi đã nối, nên dòng nào ✘ là chỉ thẳng vào quan hệ còn thiếu. Diagram View có bảy quan hệ. Calendar đã Mark as Date Table. Tham số `DataFolder` trỏ tới thư mục `Du_lieu_Capstone` trên máy các bạn, nhớ dấu gạch chéo ở cuối. **Chưa bấm Refresh.** Ba sheet này có sẵn trong file khởi đầu: `Huong_dan` là các bước các bạn đã làm ở nhà, quay lại khi cần dò bước nào sót; `Kiem_tra_KhoiDau` là bảng tự kiểm vừa nói; `Doi_soat` có hai ô đọc thẳng Data Model, mình dùng ở Chặng 5 để ghi số trước và sau Refresh.
>
> *(→ đi vòng nhanh; ai còn ✘ hoặc chưa dựng thì đưa `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx`, ghi tên vào phiếu đi vòng, chặng 0)* Bạn nào chưa xong, nhận file đã có mô hình, lưu thành tên mình và làm tiếp cùng lớp. Phần C3 của bạn mình ghi riêng, giảng viên chốt sau.
>
> Sáu measure cơ sở: năm measure KPI, cộng `Sales Rows` chỉ để đếm dòng đối soát. Còn phiếu lý lịch bên dưới là chín bước làm sạch có sẵn trong file, **đều học ở buổi 4 và 5**: bước 1 đến 7 thuộc query `Sales`, bước 8 thuộc `tblProduct`, bước 9 thuộc `Target`. Ảnh Applied Steps của `Sales` có mười bốn dòng: bảy dòng đầu, từ `Source` đến `Removed Columns`, do From Folder tự sinh, phiếu gom thành bước 1; ba dòng `Changed Type` là bước 2 và 3; bốn dòng cuối là bước 4 đến 7. Nhiều cột các bạn vừa nối là kết quả của các bước này: `Order_Date` mà các bạn nối sang `Calendar[Date]` không có trong CSV, nó do bước 7 sinh ra; `Branch_Code` nối được `tblBranch` nhờ bước 4. Cột cuối là chỗ quay lại nếu lát nữa bài kiểm tra Refresh ra số lạ.

### Slide 15 · THỰC HÀNH · Chặng 1: viết brief (chấm C1) · 10'
- **Trên slide:**
  1. Đọc lại thư khách hàng trong `Brief/Capstone_Brief_HatViet.pdf`.
  2. Tạo sheet **Brief** trong `B7_<HoTen>.xlsx`: **người xem**, **4–5 câu hỏi** (mỗi câu đủ chỉ số · chiều · thời gian · mốc so sánh), **tần suất refresh**, **quyết định** dashboard hỗ trợ.
  3. Thêm một mục **"Dữ liệu chưa trả lời được"** (C1 Level 4).
  4. Đổi cặp với bạn bên cạnh: câu nào còn là chủ đề thì gạch và viết lại.
- **Kiểm tra:** không câu nào bắt đầu bằng "Xem..." hoặc "Phân tích..."; mỗi câu có mốc so sánh.
- **Ảnh:** [VẼ] bảng brief 4 mục.
- **Chân slide:** Thư khách hàng: Brief/Capstone_Brief_HatViet.pdf (trang 1)

**Lời giảng (giao bài):**
> *(→ làm 8 phút, đi vòng, ghi lỗi vào phiếu đi vòng)* Mười phút. Thư của khách là cảm nhận, không có con số nào cần đo. Việc của các bạn là đổi nó thành câu hỏi. Nhớ bốn thành phần: chỉ số, chiều, thời gian, mốc so sánh. Câu nào thiếu mốc so sánh thì chỉ là Level 2 của C1. Và hãy nói luôn điều dữ liệu **chưa** trả lời được: mình đã thấy gần hai phần ba dòng bán không có mã khách.

### Slide 16 · THỰC HÀNH · Chặng 2: measure dẫn xuất và KPI Card (chấm C4) · 17'
- **Trên slide:**
  1. Trong Data Model, viết các measure **dẫn xuất** từ 5 measure KPI cơ sở bạn dựng ở nhà (`Sales Rows` chỉ để đối soát): `AOV` · `GM %` · `Net GM %` · `Revenue vs Target %` · `Revenue YoY %` · `Revenue LFL YoY %`.
  2. Logic trợ giúp: `Revenue PY` · `Revenue LFL` · `Revenue LFL PY` · `Target Guard`; có thể tách measure hoặc viết ngay trong measure dẫn xuất. Tạo sheet **KPI_Cards**: mỗi KPI một thẻ (công thức · grain · dimensions · target).
  3. **Đối soát tháng 1/2025:** so measure với cột số nguồn trong `Kiem_tra_KhoiDau`; tính tay AOV = Revenue ÷ Orders, GM % = (Revenue − COGS) ÷ Revenue:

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

- **Quy tắc:** tỷ lệ luôn là tổng chia tổng; Revenue lấy từ `Sales[Unit_Price]`, **không** lấy giá ở lookup.
- **Ảnh:** [CHỤP] S16 (tỉ lệ khoảng 4:3): sheet `KPI_Cards`, tên measure và cột đối soát (measure · tính tay · chênh · khớp), chụp trên `GiangVien/B7_Mau_GiangVien.xlsx`, sheet KPI_Cards, vùng A4:A15 và H4:K15 (ẩn tạm cột B:G, đóng không lưu).
- **Chân slide:** Ảnh: sheet KPI_Cards của bản mẫu · Số trên ảnh theo định dạng Mỹ (236,751,800 = 236.751.800)

**Lời giảng (giao bài):**
> *(→ chiếu ảnh trên slide, chụp từ `GiangVien/B7_Mau_GiangVien.xlsx`, sheet KPI_Cards, vùng A4:A15 và H4:K15; không mở file mẫu khi học viên đang làm. Số khóa đối chiếu: `GiangVien/Dap_an_Capstone_HatViet.xlsx`, sheet KPI_Tham_chieu, dòng 2025-01. Làm 15 phút, đi vòng, ghi lỗi)* Mười bảy phút. Các bạn đã có sáu measure cơ sở dựng ở nhà: năm measure KPI, cộng `Sales Rows` chỉ để đếm dòng. Hôm nay viết sáu measure dẫn xuất từ năm measure KPI. Bốn logic trợ giúp là `Revenue PY`, `Revenue LFL`, `Revenue LFL PY`, `Target Guard`: có thể tách measure hoặc viết ngay trong measure dẫn xuất, không bắt buộc cùng cấu trúc bản mẫu. Thuật ngữ và quy tắc like-for-like ở brief, mục "Thuật ngữ nghiệp vụ". Trước hết so các tổng tháng 1 với cột số nguồn trong `Kiem_tra_KhoiDau`, rồi tự tính AOV và GM % từ số nguồn; không dùng SUMIFS vì Sales chỉ nằm trong Data Model. Ảnh trên slide là một thẻ trong bản mẫu của mình; đến phần sửa bài mình mở bản mẫu này để các bạn đối chiếu. Ưu tiên theo thứ tự trên slide: nếu hết giờ thì nộp đến chỗ làm được. **Lệch ở đâu thì khoanh ở đó, đừng sửa số cho khớp.** Hai chỗ hay lệch: dùng giá ở lookup thay vì `Unit_Price` trong Sales, và quên cộng hoa hồng theo kênh. `Net GM %` là KPI mà thư khách hàng thực sự hỏi khi nói "lợi nhuận có tăng theo không".

**Ghi chú giảng viên (không đưa lên slide):** Kiểm thêm khi có thời gian: lọc **một danh mục** trong Pivot, lấy `Total Revenue`, `Orders`, `Total COGS` cùng bộ lọc rồi tính lại AOV = Revenue ÷ Orders và GM % = (Revenue − COGS) ÷ Revenue. Đây là kiểm logic tỷ lệ, không phải đối soát nguồn độc lập.

### Slide 17 · THỰC HÀNH · Chặng 3: dashboard cho Ban điều hành (chấm C5) · 20'
- **Trên slide:**
  - **Bố cục KPI → Trend → Detail**, 5–8 visual, mỗi visual trả lời đúng một câu của brief:

| # | Visual | Nguồn | Trả lời |
|---|---|---|---|
| 1 | Hàng thẻ KPI (Doanh thu · Đơn · AOV · GM % · Net GM %) kèm mốc target và RAG | `CUBEVALUE` | Q1 |
| 2 | Combo: Actual (cột) vs Target (đường nét đứt) theo tháng | PivotChart | Q1, Q2 |
| 3 | Bar: Revenue vs Target % theo chi nhánh, màu RAG | PivotChart | Q2 |
| 4 | Line: GM % trước và sau hoa hồng theo kênh, theo tháng | PivotChart | Q3 |
| 5 | Cột: YoY toàn chuỗi so với like-for-like, T9–T11 | `CUBEVALUE` | Q4 |

  - **RAG:** ✔ Đạt ≥ 100% · ▲ Cảnh báo 90% đến dưới 100% · ✘ Không đạt dưới 90%. Luôn kèm biểu tượng và chữ.
  - **Slicer:** tối thiểu 2, **Tháng** và một chiều khác (Kênh hoặc Chi nhánh); bản mẫu có 3 (Tháng, Kênh bán, Chi nhánh). Slicer nối mọi visual **cần** lọc theo chiều đó: Pivot qua **Report Connections**, thẻ CUBEVALUE qua tên Slicer trong công thức. Tiêu đề chart là **câu kết luận**.
  - **Số khóa:** chọn tháng 1/2025: thẻ Doanh thu **236.751.800**, **86,6%** ✘; tháng 2: **105,4%** ✔; tháng 3: **97,9%** ▲.
  - **Tối thiểu để nộp:** hàng thẻ KPI (visual 1) và một chart xu hướng.
- **Hình:** [VẼ] sơ đồ bố cục khái niệm gồm ba vùng KPI → Trend → Detail; chỉ ghi vai trò mỗi vùng, không mô phỏng lưới Excel, không có số liệu hoặc kết luận. Không dùng ảnh `S17_dashboard.png` trong cả hai deck vì ảnh chứa lời giải.
- **Chân slide:** Sơ đồ bố cục khái niệm · Chọn visual theo câu hỏi của brief

**Lời giảng (giao bài):**
> *(→ chiếu sơ đồ KPI → Trend → Detail; không mở file mẫu hoặc ảnh dashboard khi học viên đang làm. Làm 18 phút; đi vòng, bấm thử Slicer trên máy học viên, hỏi "visual này trả lời câu nào?")* Hai mươi phút. Các bạn đã dựng dashboard ở buổi 6, nên mình không hướng dẫn thao tác. Tối thiểu hai Slicer: Tháng và một chiều khác. Hai điều mình sẽ kiểm: **Slicer có lọc mọi visual cần lọc không**, và **mỗi visual có trả lời một câu trong brief không**. Visual nào không trả lời câu nào thì bỏ. Làm hàng thẻ KPI trước, đẹp sau.

### Slide 18 · THỰC HÀNH · Chặng 4: insight SCR (chấm C6) · 10'
- **Trên slide:** Mỗi insight gồm ba phần:
  - **S**ituation: con số **có mốc so sánh**.
  - **C**omplication: nguyên nhân bạn **đã kiểm chứng bằng thao tác** trên dashboard (lọc, drill-down), không phải đoán.
  - **R**esolution: đề xuất **cho đúng người** (Ban điều hành, Giám đốc Vận hành).
  - Viết **2 insight** vào sheet **Insight**, xếp theo tác động kinh doanh ước lượng (C6 Level 4).
- **Gợi ý tìm:** thư khách hàng nhắc "một chi nhánh mới và vài thay đổi trong menu và cách bán hàng". Hỏi "chi nhánh nào dưới 90% target, và vì sao?".
- **Tối thiểu để nộp:** 1 insight có đủ S–C–R.
- **Ảnh:** [VẼ] khung SCR ba ô.

**Lời giảng (giao bài):**
> *(→ làm 9 phút; đi vòng, hỏi "vậy thì sao?" từng bạn)* Mười phút. Một câu insight tốt trả lời được "vậy thì sao?". Nếu sau câu hỏi đó bạn chỉ nói lại con số, thì câu của bạn mới là Level 2. Nguyên nhân chưa kiểm chứng bằng dashboard cũng vẫn Level 2. Mình không nói trước dữ liệu này có những câu chuyện gì. Hãy chọn một chi nhánh hoặc một kênh, lọc, và xem điều gì thay đổi.

### Slide 19 · THỰC HÀNH · Chặng 5: bài kiểm tra Refresh và nộp file (chấm C2) · 10'
- **Mục đích:** Chứng minh pipeline chạy lại không cần sửa tay khi có dữ liệu tháng mới.
- **Trên slide (6 bước):**
  1. **Ghi trước** số hiện tại của query `Sales`: **110.028** dòng, **5.733.508.000** VNĐ, vào sheet **Doi_soat** (cột C đọc thẳng Data Model; chép số sang cột D "TRƯỚC Refresh").
  2. Giảng viên đưa file **`Sales_2025-12.csv`** (tháng 12/2025, chưa ai từng thấy).
  3. Thả vào thư mục **`Du_lieu_Capstone\Sales\`** (`DataFolder` trỏ tới `Du_lieu_Capstone\`, query `Sales` đọc thư mục con `Sales`).
  4. **Data → Refresh All.** Không mở Power Query Editor, không sửa bước nào.
  5. Ghi số mới vào cột E "SAU Refresh". Kết quả đúng: **116.127 dòng**, **6.071.589.500 VNĐ** (tháng 12 thêm 6.099 dòng, 338.081.500 VNĐ).
  6. **Lưu file và nộp** `B7_<HoTen>.xlsx` tại hocvien.mcivietnam.com.
- **Chấm:** chạy sạch, số khớp, không sửa tay → **C2 Level 3**. Phải sửa tay một bước → **Level 2**.
- **Ảnh:** [CHỤP] S19a: thư mục `Du_lieu_Capstone\Sales\` có 13 file, `Sales_2025-12.csv` tô viền; S19b: Queries & Connections sau Refresh, `Sales` hiện **116.127 rows loaded**.
- **Chân slide:** Ảnh: Du_lieu_Capstone/Sales/ (Windows Explorer) · file khởi đầu sau Refresh (Queries & Connections)

**Lời giảng:**
> Bài kiểm tra này cố ý đơn giản. Bước một: **ghi số trước**, nếu không ghi thì lát nữa các bạn không biết Refresh đã làm gì. Cột C của `Doi_soat` đọc thẳng Data Model nên sẽ tự đổi sau Refresh; vì vậy chép số của nó sang cột D ngay bây giờ. *(→ đưa file `GiangVien/New_Month/Sales_2025-12.csv` cho lớp)* Đây là dữ liệu tháng 12, các bạn chưa thấy. Thả vào thư mục `Sales` nằm trong `Du_lieu_Capstone`, Refresh All, ngồi yên. *(→ đi vòng, không giúp; ghi kết quả từng người vào phiếu đi vòng)*
>
> **Câu hỏi cho lớp sau khi mọi người xong: file tháng 12 có cùng ba lỗi như các file cũ không?** *(→ chờ)* Có: 18 dòng mã chi nhánh dính dấu cách, 5 dòng mã sản phẩm viết thường, 1 dòng trùng. Pipeline đúng thì không cần ai nhắc, vì Trim, UPPERCASE, Remove Duplicates đã nằm sẵn trong query, và cột `Order_Date` của tháng 12 cũng được bước 7 sinh ra rồi nối vào Calendar các bạn đã đánh dấu. Đây là điều "tự động hóa" (D3) nghĩa là gì. Ai ra 116.139 thì 12 dòng trùng chưa bị loại (11 dòng của các file cũ và 1 dòng của tháng 12); ai báo lỗi thì đối chiếu phiếu lý lịch ở Slide 14.
>
> Một điều để không hoảng: sau Refresh, các dòng tổng không lọc tháng trong `Kiem_tra_KhoiDau` (số dòng, doanh thu, số đơn, GRAB, Cà phê, Silver) chuyển ✘. Đúng như vậy: đáp án ở sheet đó là số trước tháng 12. Số để so sau Refresh là 116.127 và 6.071.589.500 ở `Doi_soat`.
>
> Cuối cùng **lưu và nộp file**. Từ giờ đến hết phần sửa bài, các bạn không chỉnh bài nộp nữa; phần sửa bài là để đối chiếu.

---

## Phần 3 — Sửa bài chung (40 phút · slide 20–26)

### Slide 20 · CHIA PHẦN · 0.5'
- **Trên slide:** MCI / **3. Sửa bài chung: lỗi hay gặp, cách làm đúng**
- **Cầu nối (chữ trên slide):** Phần làm bài để lại trong tay bạn một file đã nộp. Phần này đi qua lỗi hay gặp theo từng tiêu chí C1–C6, để bạn đối chiếu bài của mình.
- Phiếu đi vòng của giảng viên là nguồn của phần sửa bài, nhưng chỉ đọc miệng, không đưa lên slide.

**Lời giảng:**
> Phần 3, bốn mươi phút. Mình không chấm điểm trên lớp và không gọi tên ai. Mình đi theo từng tiêu chí: lỗi mình thấy nhiều nhất, và cách làm đúng trên bản mẫu của mình. Các bạn đối chiếu với bài của mình. Nhận xét chi tiết từng bạn mình gửi riêng sau buổi.

### Slide 21 · KHÁI NIỆM · Sửa C1: brief tốt và brief còn là chủ đề · 4.5'
- **Trên slide:**
  - **Brief mẫu (4 mục)**, lấy từ `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Brief. Bảng mẫu là shape `Answer …`, đè lên khung "Mục · Brief của bạn" (cột phải để trống); bản học viên chỉ còn khung để tự đối chiếu.

| Mục | Hạt Việt Coffee |
|---|---|
| Người xem | Lan Phương, Giám đốc Vận hành, và Ban điều hành họp cuối năm |
| Câu hỏi | **Q1** Doanh thu tháng 11/2025 đạt bao nhiêu % target, so với tháng 10 và cùng kỳ 2024? · **Q2** Chi nhánh nào dưới 90% target trong tháng 10 và 11/2025? · **Q3** Biên lợi nhuận gộp **sau hoa hồng** theo kênh bán thay đổi thế nào từ tháng 1 đến tháng 11/2025? · **Q4** Tăng trưởng YoY tháng 9–11/2025 của chuỗi là bao nhiêu, và còn bao nhiêu nếu bỏ chi nhánh khai trương trong năm? |
| Tần suất refresh | Hằng tháng, khi phòng Vận hành xuất file POS mới |
| Quyết định | Chi nhánh và kênh nào cần can thiệp; điều chỉnh target 2026; chính sách kênh giao hàng |
| **Dữ liệu chưa trả lời được** | Gần hai phần ba dòng bán không có `Customer_ID`, nên không biết khách ngoài thẻ là ai |

  - **Ô "Lỗi hay gặp lúc đi vòng"** (trên slide chỉ ghi ví dụ: "câu hỏi chỉ là chủ đề" · "thiếu mốc so sánh" · "visual không trả lời câu nào"). [ĐIỀN] lỗi thật: giảng viên đọc miệng từ phiếu đi vòng, không ghi lên slide.
- **Ảnh:** [VẼ] bảng brief mẫu.

**Lời giảng:**
> *(→ mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Brief: vùng A8:H13 là bốn câu hỏi, có cột "Visual trả lời"; vùng A15:B19 là bốn điều dữ liệu chưa trả lời được)* Đây là brief của mình. Chú ý Q3 và Q4: chúng không nằm trong thư, mình **suy ra** từ hai câu "lợi nhuận có tăng theo không" và "có một chi nhánh mới". Việc đọc thư để rút câu hỏi là D1. Lỗi mình gặp nhiều nhất lúc đi vòng là *(→ đọc phiếu đi vòng)*. Một brief tốt cũng nói luôn điều dữ liệu chưa trả lời được; mục cuối của bảng là chỗ đó.
>
> Q1 hỏi tháng 11, còn dashboard của mình mở mặc định ở tháng 1 để khớp số khóa các bạn đã đối chiếu. *(→ sheet Dashboard, Slicer Tháng ở cột R chọn 11: ô B6 ra 284.890.200, ô D8 108,2%, ô B9 ✔, ô D10 YoY 26,9%; xong chọn lại tháng 1)* Một câu hỏi tốt chỉ ra đúng visual và đúng lát cắt để trả lời nó.

### Slide 22 · KHÁI NIỆM · Sửa C2 và C3: mô hình các bạn dựng ở nhà · 8'
- **Trên slide:**
  - **C2 (Refresh):** bài của bạn ở Slide 19 thuộc nhóm nào: chạy sạch · báo lỗi · ra số khác? Lỗi phổ biến: `DataFolder` thiếu dấu `\` ở cuối hoặc trỏ vào `Sales` thay vì `Du_lieu_Capstone` (báo không tìm thấy nguồn); thả file tháng 12 sai thư mục (số không đổi). [ĐIỀN] số bạn mỗi nhóm: giảng viên đọc miệng từ phiếu đi vòng, không ghi lên slide.
  - **C3 (Star schema):** 7 quan hệ đều 1-\*, bộ lọc chảy từ lookup xuống fact.

| Từ (lookup, duy nhất) | Đến (fact) | Cột nối |
|---|---|---|
| `tblProduct` | `Sales` | `SKU` |
| `tblBranch` | `Sales` và `Target_2025` | `Branch_Code` |
| `tblChannel` | `Sales` | `Channel_Code` |
| `tblCustomer` | `Sales` | `Customer_ID` |
| `Calendar` (01/01/2024–31/12/2025, Mark as Date Table) | `Sales` và `Target_2025` | `Order_Date` · `Ngay_Dau_Thang` → `Date` |

  - **Lỗi hay gặp ở mô hình** (giảng viên bổ sung miệng từ phiếu đi vòng):
    - **Grain Target:** `Target_2025` chỉ nối `tblBranch` và `Calendar`. Quên nối `Calendar` thì Target tháng 1 ra cả năm 3.167.400.000 (dòng "Target T1/2025" của `Kiem_tra_KhoiDau` ✘). Kéo `Product_Name` cùng `Total Target` thì mọi sản phẩm cùng một số: Target không có chiều sản phẩm (C3 Level 4).
    - **Calendar thiếu tháng 12:** Calendar có sẵn phủ đến 31/12/2025. Ai thay bằng bảng ngày tự dựng dừng ở 30/11/2025 thì sau Refresh doanh thu tháng 12 không thuộc tháng nào, số thiếu mà không báo lỗi.
    - **BK03:** tạo quan hệ `Sales`–`tblProduct` báo trùng giá trị khi nối nhầm cột, hoặc khi đã sửa query `tblProduct` làm mất bước giữ `Updated_At` mới nhất (bước 8 phiếu lý lịch).
  - **`Customer_ID` trống** = khách không dùng thẻ: giữ nguyên, nối vào `tblCustomer` thành (Blank).
- **Ảnh:** [CHỤP] S22: Pivot `Product_Name` × `Total Target` cho thấy giá trị lặp, chụp trên `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Pivot_Target, vùng A5:C20.
- **Chân slide:** Ảnh: sheet Pivot_Target của bản mẫu (Product_Name × Total Target)

**Lời giảng:**
> Hai tiêu chí này giờ chấm trên chính file các bạn nộp: C2 qua bài Refresh và sheet `Doi_soat`, C3 qua Data Model các bạn dựng ở nhà. C2 trước. *(→ đọc kết quả Refresh từ phiếu đi vòng; mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Doi_soat: ô D5:E6 là 110.028 → 116.127 dòng và 5.733.508.000 → 6.071.589.500; vùng A9:C12 ghi dòng bị loại và lý do, là việc C2 Level 4 cần)* Bạn nào báo không tìm thấy nguồn, gần như chắc chắn `DataFolder` thiếu dấu gạch chéo ở cuối, hoặc trỏ vào thư mục `Sales` chứ không phải `Du_lieu_Capstone`. Query ghép đường dẫn `DataFolder & "Sales"`, nên thiếu một ký tự là hỏng cả chuỗi.
>
> C3: bảy bảng, hai fact, bảy quan hệ. Ba lỗi mình hay gặp ở mô hình. **Một, grain của Target.** *(→ mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Pivot_Target: Pivot ở ô A5, Product_Name × Total Target, mọi dòng 3.167.400.000; Pivot ở ô F5, Branch_Name × Total Target, mỗi chi nhánh một số)* Mọi sản phẩm cùng một con số Target, còn theo chi nhánh thì mỗi dòng một số. Không phải lỗi: bảng Target không biết sản phẩm là gì. Đây là câu mà rubric C3 Level 4 muốn các bạn giải thích được. Còn nếu quên nối Target với Calendar, Target tháng 1 sẽ ra cả năm; `Kiem_tra_KhoiDau` có một dòng bắt đúng lỗi này. **Hai, Calendar phải phủ hết năm 2025.** Calendar trong file khởi đầu đã đủ; ai tự thay bằng bảng ngày dừng ở tháng 11 thì tháng 12 lọt ra ngoài và Refresh ra số thiếu mà không báo lỗi, một cái bẫy rất khó thấy. **Ba, BK03:** nếu tạo quan hệ với `tblProduct` báo trùng, kiểm cột nối và bước giữ dòng mới nhất trong query.
>
> Bạn nào dùng file có mô hình mình đưa ở chặng 0: phần C3 của các bạn mình ghi là đề xuất, giảng viên chốt sau.

### Slide 23 · KHÁI NIỆM · Sửa C4: measure theo tầng và phép thử tính tay · 10'
- **Trên slide:**

| Tầng | Measure | Định nghĩa |
|---|---|---|
| Cơ sở | `Total Revenue` | `Qty × Unit_Price × (1 − Discount_Pct/100)`, **Unit_Price từ Sales** |
| Cơ sở | `Total COGS` | `Qty × Unit_Cost` (từ `tblProduct`) |
| Cơ sở | `Total Commission` | Doanh thu dòng × `Commission_Rate` (tỷ lệ: 0,25 = 25%) |
| Cơ sở | `Orders` | Đếm `Order_ID` khác nhau |
| Cơ sở | `Total Target` | Tổng `Target_2025` |
| Đối soát | `Sales Rows` | Đếm dòng `Sales` (110.028); không phải KPI |
| Trợ giúp | `Target Guard` | `Total Target`; **BLANK** khi lọc Kênh, Sản phẩm, Khách |
| Dẫn xuất | `AOV` | `Total Revenue ÷ Orders` |
| Dẫn xuất | `GM %` | `(Revenue − COGS) ÷ Revenue` |
| Dẫn xuất | `Net GM %` | `(Revenue − COGS − Commission) ÷ Revenue` |
| Dẫn xuất | `Revenue vs Target %` | `Total Revenue ÷ Target Guard` |
| So sánh | `Revenue YoY %` | `(Revenue − PY) ÷ PY`; PY: `SAMEPERIODLASTYEAR` |
| So sánh | `Revenue LFL YoY %` | Như YoY, chỉ chi nhánh mở trước 2025 (bỏ HV10) |

  - **Ô "Lỗi hay gặp lúc đi vòng"** (trên slide chỉ ghi ví dụ: "dùng AVERAGE cho AOV" · "quên hoa hồng" · "giá ở lookup"). [ĐIỀN] lỗi thật: đọc miệng từ phiếu đi vòng.
  - **Phép thử C4 trên bản mẫu:** lọc một danh mục, tổng doanh thu ÷ số đơn tính tay, so với `AOV`. Lệch là Level 2, kể cả khi mọi KPI dạng tổng đều đúng.
- **Ảnh:** [CHỤP] S23 (tỉ lệ khoảng 4:3): hộp thoại Measure của `Net GM %`, chụp trên `GiangVien/B7_Mau_GiangVien.xlsx`: ribbon Power Pivot → Measures → Manage Measures → chọn `Net GM %` → Edit.
- **Chân slide:** Ảnh: Power Pivot, hộp Measure của Net GM % · Định nghĩa: brief, mục "Thuật ngữ nghiệp vụ"

**Lời giảng:**
> Năm hàng đầu là năm measure KPI các bạn đã dựng ở nhà; `Sales Rows` chỉ để đối soát số dòng. Hai quy tắc dẫn đường. **Một:** Revenue tính từ `Unit_Price` trong bảng Sales, không lấy giá ở lookup, vì giá thực tế lúc bán khác giá niêm yết hiện hành, nhất là sau khi cà phê tăng giá 5% từ 01/07/2025. **Hai:** mọi tỷ lệ là tổng chia tổng. *(→ mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet KPI_Cards, vùng B37:B42: danh mục Cà phê tháng 1/2025, doanh thu 77.476.500 chia 1.508 đơn ra 51.377, bằng AOV measure ở ô B40)* Khớp. Nếu lệch, mình sẽ hỏi: có lấy trung bình của trung bình không? Đây đúng là phép thử mình dùng để chấm C4.
>
> **Câu hỏi cho lớp: vì sao `AOV` không viết `AVERAGE` của giá trị đơn?** *(→ chờ; chỉ ô B43 của sheet KPI_Cards)* Đơn nhiều dòng thì AVERAGE trên dòng không bằng AOV theo đơn: cùng danh mục Cà phê tháng 1, AVERAGE trên 1.792 dòng ra 43.235, còn AOV theo 1.508 đơn là 51.377.
>
> Một measure trợ giúp nữa: `Target Guard`. *(→ mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Ghi_chu_DAX, ô D14 và D18; chỉ chiếu, file này không phát cho học viên)* Target không có chiều kênh, sản phẩm hay khách. Nếu chia thẳng cho `Total Target` rồi lọc một kênh, doanh thu co lại còn Target vẫn là của cả chuỗi, nên tỷ lệ ra thấp giả. `Target Guard` trả BLANK trong trường hợp đó, và thẻ trên dashboard ghi "Target không có chiều Kênh". Ai viết `DIVIDE([Total Revenue],[Total Target])` theo định nghĩa trong brief vẫn đúng khi chỉ lọc chi nhánh và tháng; có chốt là cách làm của Level 4. Đủ DAX của mười sáu measure nằm ở bản mẫu của mình, sheet Ghi_chu_DAX, ô D5:D20, mình chiếu lên để các bạn so; các bạn viết theo định nghĩa trong brief, mục "Thuật ngữ nghiệp vụ". Lưu ý thang đo: `Commission_Rate` ở thang tỷ lệ nên nhân thẳng, còn `Discount_Pct` ở thang phần trăm nên chia 100.

### Slide 24 · KHÁI NIỆM · Sửa C5: thứ bậc, RAG, Slicer và phát hành · 8'
- **Trên slide:**
  - **Bài kiểm tra 5 giây:** thấy KPI chính, biết đạt hay chưa, lọc được bằng Slicer.
  - **Thứ bậc** KPI → Trend → Detail; 5–8 visual; mỗi visual một câu của brief.
  - **RAG:** ✔ ≥ 100% · ▲ 90% đến dưới 100% · ✘ dưới 90%; luôn kèm biểu tượng và chữ.
  - **Slicer nối đúng visual:** Pivot qua Report Connections, thẻ CUBEVALUE qua tên Slicer trong công thức. Bản mẫu: Slicer Tháng chỉ nối `PT_Kenh` (thẻ KPI, cột YoY, bảng RAG đọc Tháng qua CUBEVALUE); hai chart xu hướng theo tháng chỉ nối Kênh và Chi nhánh vì trục đã là tháng; cột RAG chi nhánh nghe Tháng và Kênh, không nghe Chi nhánh vì mỗi cột đã là một chi nhánh. **Lỗi** là visual cần lọc mà không nối, không phải mọi Pivot đều phải tích.
  - **Phát hành (C5 Level 4):** ẩn sheet kỹ thuật · **Protect Sheet** (bỏ *Locked* của Slicer, tick *Use PivotTable & PivotChart*) · bật **Refresh on open** · alt text cho chart.
  - **Ô "Lỗi hay gặp lúc đi vòng"** (trên slide chỉ ghi ví dụ: "thẻ KPI không có target" · "Slicer không lọc thẻ KPI" · "pie 3D"). [ĐIỀN] lỗi thật: đọc miệng từ phiếu đi vòng.
- **Ảnh:** [CHỤP] S24: hộp Protect Sheet, tick Use PivotTable & PivotChart, chụp trên `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Dashboard: Review → Unprotect Sheet (không mật khẩu), rồi Review → Protect Sheet để mở hộp; chụp hộp thoại, Cancel, đóng file không lưu.
- **Chân slide:** Ảnh: bản mẫu, sheet Dashboard · Review → Protect Sheet

**Lời giảng:**
> *(→ mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Dashboard; Slicer Tháng ở cột R chọn 1, 2, 3; nhìn ô D8 và ô B9)* Tháng 1 đạt 86,6%, thẻ đỏ có dấu ✘. Tháng 2 đạt 105,4%, thẻ xanh có dấu ✔. Tháng 3 đạt 97,9%, thẻ vàng có dấu ▲. Ba tháng liền nhau, ba trạng thái, và người xem không cần ai giải thích. Đó là bài kiểm tra năm giây.
>
> Giờ đến Slicer. *(→ Review → Unprotect Sheet; chuột phải Slicer Tháng → Report Connections: chỉ tích `PT_Kenh`; Cancel; Protect Sheet lại)* Slicer Tháng chỉ tích một Pivot, mà thẻ KPI, cột YoY và bảng RAG chi nhánh ở ô M32:P42 vẫn đổi theo tháng, vì các ô đó là CUBEVALUE nhận tên Slicer trong công thức. Hai chart xu hướng theo tháng không nối Slicer Tháng là có chủ đích: trục của chúng đã là tháng, lọc một tháng thì chart chỉ còn một cột. Cột RAG theo chi nhánh cũng không nghe Slicer Chi nhánh, vì mỗi cột đã là một chi nhánh. Vậy bài học là **visual nào cần đổi theo chiều đó thì phải nối**, không cần tích mọi Pivot. *(→ Slicer Kênh chọn GrabFood: thẻ target ghi "Target không có chiều Kênh")* Còn đây là `Target Guard` ở Slide 23 hiện ra trên dashboard.
>
> Lỗi mình gặp nhiều nhất lúc đi vòng là *(→ đọc phiếu đi vòng)*. Ba việc cuối trước khi gửi: ẩn sheet kỹ thuật, Protect Sheet nhưng nhớ mở khóa Slicer, bật Refresh on open. Lưu ý: Excel **không tự refresh theo lịch**. Nếu Ban điều hành cần dữ liệu tự cập nhật hằng ngày thì đó là lúc cần Power BI.

### Slide 25 · KHÁI NIỆM · Sửa C6 (1): insight theo SCR, hai câu chuyện mẫu · 4.5'
- **Trên slide:** khung "Insight 1 / Insight 2 của bạn" (S · C · R để trống); hai mẫu dưới đây là shape `Answer …` đè lên khung, bản học viên chỉ còn khung.
  - **Mẫu 1, kênh giao hàng (Q3):**
    - S: Tỷ trọng doanh thu kênh giao hàng tăng từ **11,8%** (T1/2025) lên **34,0%** (T11/2025).
    - C: GM % toàn chuỗi trước hoa hồng tăng từ **66,9%** lên **69,0%**, nhưng sau hoa hồng (22–25%) giảm từ **64,0%** xuống **60,8%**. AOV tháng 11: GRAB **106.030**, SHOPEE **105.413**, DINE **87.483**, TAKE **81.580**.
    - R: Đàm phán hoa hồng, giá menu riêng cho app, giới hạn voucher; theo dõi biên **sau** hoa hồng, không chỉ doanh thu. Gửi Giám đốc Vận hành.
  - **Mẫu 2, HV10 khai trương (Q4):**
    - S: YoY toàn chuỗi tháng 11 là **26,9%**, nhưng bỏ HV10 chỉ còn **16,4%**.
    - C: HV10 Cần Thơ khai trương 01/09/2025 nên không có cùng kỳ; đạt target T9 **64,8%** · T10 **94,4%** · T11 **113,5%**. YoY toàn chuỗi T9 **21,3%** vs like-for-like **15,5%**; T10 **15,7%** vs **7,4%**.
    - R: Báo cáo hai số (toàn chuỗi và like-for-like); theo dõi HV10 theo đường tăng dần, không so với chi nhánh trưởng thành.
- **Ảnh:** [VẼ] khung SCR hai cột.
- **Chân slide:** Thao tác kiểm chứng trên sheet Dashboard của bản mẫu: Slicer Kênh (mẫu 1), Slicer Chi nhánh (mẫu 2)

**Lời giảng:**
> *(→ mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Dashboard; thao tác khi nói, không đọc slide)* Mẫu một dùng Slicer Kênh, mẫu hai dùng Slicer Chi nhánh. Tỷ trọng kênh giao hàng từ 11,8% lên 34%: đó mới chỉ là con số. **"Vậy thì sao?"** *(→ Slicer Kênh ở cột R chọn lần lượt ShopeeFood, GrabFood rồi Tại quán; nhìn line GM % và Net GM % theo tháng và thẻ Net GM % ở ô N6; Slicer Tháng chọn 1 rồi 11)* Biên trước hoa hồng tăng, biên sau hoa hồng giảm. Doanh thu đẹp hơn mà lợi nhuận mỏng hơn: đúng nỗi lo trong thư của khách.
>
> Mẫu hai. YoY 26,9% nghe rất tốt, cho đến khi bỏ HV10. *(→ Slicer Kênh bỏ lọc; Slicer Tháng chọn 11: ô D10 YoY 26,9%; Slicer Chi nhánh bỏ chọn HV10: ô D10 còn 16,4%, bằng cột like-for-like của chart YoY)* 16,4%. Gần mười điểm phần trăm là do chi nhánh mới. Nên báo hai số. *(→ mở sheet Insight của bản mẫu, dòng 5 (câu #1) và dòng 8 (câu #3), vùng A5:I8, để lớp thấy câu SCR viết đầy đủ kèm cột "Thao tác kiểm chứng")*

### Slide 26 · KHÁI NIỆM · Sửa C6 (2): hai câu chuyện còn lại · 4.5'
- **Trên slide:** (mở **sau** khi lớp đã nộp bài) khung đề (hàng #2, #4, các ô để trống); bảng dưới đây là shape `Answer …` đè lên khung, bản học viên chỉ còn khung.

| # | Câu chuyện | Bằng chứng | Công cụ phát hiện | Tầng gợi ý | Đề xuất hợp lý |
|---|---|---|---|---|---|
| 2 | **Bão miền Trung 07–20/10/2025**: HV04, HV05, HV06 đóng cửa 07–09/10, hạn chế đến 20/10 | Đạt target tháng 10: HV04 **73,9%** · HV05 **86,1%** · HV06 **75,5%**; 6 chi nhánh còn lại (không tính HV10) **107,4%**. Tháng 11: **106,2%** · **107,6%** · **100,9%** | Pivot Chi nhánh × Tháng, drill xuống ngày; Revenue vs Target % theo Region | 2 → 3 | Không kết luận chi nhánh kém; ghi nhận sự kiện, cân nhắc điều chỉnh target, kế hoạch dự phòng mùa bão |
| 4 | **Cold Brew ra mắt 01/06/2025** ăn một phần vào Cà phê sữa đá | Tỷ trọng trong Cà phê T6 **7,0%** → T11 **22,0%**; CF02 **30,8%** (T5) → **19,5%** (T11); GM% nhóm Cà phê **71,7%** (T6) → **73,6%** (T11) | Pivot Sản phẩm × Tháng, % of Column Total; measure GM% theo nhóm | 3 → 4 | Đẩy mạnh Cold Brew (biên cao); cân nhắc cannibalization khi định giá và khuyến mãi |

- **Hiệu ứng nền (không phải câu chuyện chính):** Tết 10/02/2024 và 29/01/2025 (target lập theo cùng tháng 2024 nên lệch mùa); cà phê tăng giá 5% từ 01/07/2025; cuối tuần cao hơn.
- **Câu hỏi cho lớp:** câu chuyện nào các bạn tự tìm thấy, câu nào đi qua mà không để ý?
- **Ảnh:** [VẼ] bảng.

**Lời giảng:**
> Bốn câu chuyện, mình đã làm hai ở Slide 25. Đây là hai câu còn lại. *(→ đi từng hàng, mời bạn nào đã tìm thấy nói trước; không nêu tên người khác. Câu bão: mở `GiangVien/B7_Mau_GiangVien.xlsx`, sheet Dashboard, Slicer Tháng chọn 10, đọc bảng RAG chi nhánh ở ô M32:P42 (HV04 73,9%, HV05 86,1%, HV06 75,5%), rồi Slicer Chi nhánh chọn HV04, HV05, HV06 và Slicer Tháng chọn 11. Câu Cold Brew: sheet Insight, dòng 7 (A7:I7); số gốc ở `GiangVien/Dap_an_Capstone_HatViet.xlsx`, sheet Cau_chuyen, dòng #4)* **Câu hỏi cho lớp: câu chuyện nào các bạn tự tìm thấy, và câu chuyện nào đi qua mà không để ý?** *(→ giơ tay)* Đừng lo nếu chưa thấy hết. Hai điều mình muốn các bạn mang đi. Một: số trên dashboard luôn có nguyên nhân bên ngoài dashboard: bão, khai trương, sản phẩm mới. Phải hỏi "vì sao" mới thấy. Hai: câu trả lời đúng hiếm khi là "chi nhánh X kém"; nó thường là "chi nhánh X gặp sự kiện Y, và việc nên làm là Z".

---

## Phần 4 — Tổng kết và nhận feedback (20 phút · slide 27–31)

### Slide 27 · CHIA PHẦN · 0.3'
- **Trên slide:** MCI / **4. Cách chấm, nhận feedback và lộ trình tiếp theo**

**Lời giảng:**
> Phần cuối. Các bạn đã đi một vòng cả dự án. Giờ mình nói rõ chấm thế nào và các bạn nhận gì.

### Slide 28 · KHÁI NIỆM · Cách chấm: D1–D4, Level và nộp lại · 5'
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
  - **C2 và C3 chấm trên chính file bạn nộp:** C2 qua bài kiểm tra Refresh và sheet `Doi_soat`; C3 qua Data Model bạn dựng ở nhà.
- **Ảnh:** [VẼ] bốn năng lực, ba mức kết quả.
- **Chân slide:** Rubric tự đánh giá: Brief/Capstone_Brief_HatViet.pdf (mục "Rubric tự đánh giá")

**Lời giảng:**
> Bốn năng lực này là thứ khóa học muốn để lại, không phải các nút bấm. Nút bấm đổi theo phiên bản Excel; thói quen hỏi và đối soát thì không.
>
> C2 và C3 chấm trên chính file các bạn nộp: C2 là bài Refresh vừa làm, C3 là Data Model các bạn dựng ở nhà. Mình chấm **sản phẩm, không chấm xuất phát điểm**. Bạn mới học Excel mà đạt Level 3 ở mọi tiêu chí thì hoàn thành khóa ngang bạn đã có kinh nghiệm.

### Slide 29 · KHÁI NIỆM · Feedback cá nhân và nộp lại · 4'
- **Trên slide:**
  - **Bạn nhận:** nhận xét riêng theo C1–C6, kèm **ảnh đối chiếu** "bài của bạn" và "đáp án" cho từng lỗi chính; điểm làm tròn số nguyên.
  - **Nhận khi nào:** giảng viên báo ngày gửi nhận xét và **hạn nộp lại**.
  - **Nộp lại một lần** nếu có tiêu chí Level 1 hoặc C2 < 3 hoặc C5 < 3.
  - **Dùng file có mô hình ở chặng 0:** C3 chấm riêng; giảng viên báo cách chấm khi gửi nhận xét.
  - **Việc nên làm trước khi nhận nhận xét:** tự chấm bài của mình bằng bảng 6 phép thử:

| Tiêu chí | Phép thử 1 phút | Level 3 khi |
|---|---|---|
| **C1** | Mỗi câu hỏi có chỉ số · chiều · thời gian · mốc so sánh; mỗi visual trả lời một câu | Không visual nào mồ côi |
| **C2** | Thả thêm một file, Refresh | Không lỗi; số khớp nguồn |
| **C3** | `Kiem_tra_KhoiDau` 15/15 ✔; lọc theo Branch, Channel, Product: số đúng không? | Star schema 7 quan hệ 1-\*, Calendar liên tục, đã Mark as Date Table |
| **C4** | So số nguồn tháng 1/2025, tính tay AOV hoặc GM % | Khớp measure; mỗi KPI có thẻ |
| **C5** | Bài kiểm tra 5 giây | KPI chính, RAG có biểu tượng, Slicer lọc mọi visual cần lọc |
| **C6** | Mỗi insight tự hỏi "vậy thì sao?" | Con số có mốc → nguyên nhân đã kiểm chứng → đề xuất |

- **Ảnh:** [VẼ] hộp thư nhận xét với hai ảnh cạnh nhau.

**Lời giảng:**
> Nhận xét của các bạn không đọc trên lớp. Mỗi bạn nhận một bản riêng, mỗi lỗi chính có hai ảnh cạnh nhau: bài của bạn và đáp án, cùng một vùng, để so được ngay. Nếu chưa đạt, các bạn nộp lại một lần sau khi đọc nhận xét. Bạn nào dùng file có mô hình ở chặng 0, phần C3 mình ghi là đề xuất và báo riêng khi giảng viên chốt. Ngày gửi và hạn nộp lại mình sẽ báo sau buổi này. *(→ báo ngày theo lịch giảng viên chốt)*

### Slide 30 · KHÁI NIỆM · Lộ trình tiếp theo · 4'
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

### Slide 31 · TỔNG KẾT · Một điều bạn sẽ làm khác từ tuần sau · 6.7'
- **Trên slide:** *"Từ tuần sau, ở công việc của mình, việc đầu tiên tôi sẽ làm khác là ___."* (1 câu, 1 phút, rồi đọc nhanh)
- **Ba điều mang theo:** **Câu hỏi trước, công cụ sau** · **Đối soát trước khi tin** · **"Vậy thì sao?" trước khi kết luận**
- **Ảnh:** [VẼ] khung điền câu.

**Lời giảng:**
> Viết một câu, một phút: từ tuần sau ở chỗ làm, việc đầu tiên bạn làm khác là gì? *(→ chờ; gọi 3–4 bạn đọc; ghi lại các câu để dùng cho khóa sau)* Mình chốt bằng ba điều mà nếu quên hết kỹ thuật các bạn vẫn nên giữ: câu hỏi trước, công cụ sau; đối soát trước khi tin; và hỏi "vậy thì sao?" trước khi kết luận. Cảm ơn các bạn đã đi hết bảy buổi.

---

## Phụ lục kịch bản

### Kiểm tra thời lượng

| Phần | Slide | Phút | Timetable B7 (Course_Plan) |
|---|---|---|---|
| 0 Mở đầu | 1–2 | 2 | (nằm trong 20 phút ôn tập) |
| 1 Ôn tập | 3–12 | 18 | 20 (cùng Phần 0) |
| 2 Làm bài tại lớp | 13–19 | 70 | 70 (thay "40 hoàn thiện" + một phần thuyết trình) |
| 3 Sửa bài chung | 20–26 | 40 | 40 |
| 4 Tổng kết | 27–31 | 20 | 20 |
| **Tổng** | **31** | **150** | **150** |

Chi tiết Phần 1: 0.4 + 3 + 2.5 + 4 + 3 + 1.5 + 4 × 0.9 = **18**. Phần 2: 0.5 + 2.5 + 10 + 17 + 20 + 10 + 10 = **70**. Phần 3: 0.5 + 4.5 + 8 + 10 + 8 + 4.5 + 4.5 = **40**. Phần 4: 0.3 + 5 + 4 + 4 + 6.7 = **20**. Tổng 2 + 18 + 70 + 40 + 20 = **150**.

**Chỗ dễ lố giờ:** Slide 24 (thêm phần Report Connections, 8 phút), Slide 14 (nếu nhiều bạn chưa dựng xong mô hình), Slide 16 (6 measure trong 17 phút), Slide 17 (dashboard 20 phút). Quá nửa lớp chưa dựng xong mô hình: phát `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` cho cả lớp ngay Slide 14, **không** dựng mô hình trên lớp. Lớp chậm: giảm xuống 3 visual (thẻ KPI, combo, bar chi nhánh); cho chép DAX của 3 trong 6 measure dẫn xuất (`AOV`, `GM %`, `Revenue vs Target %`) từ bản mẫu, sheet Ghi_chu_DAX, ô D15:D18; Phần 1 rút gọn được 3 phút (gộp Slide 7–8, bỏ Question 2–3).

### Phiếu đi vòng (giảng viên ghi trong Phần 2, dùng ở Phần 3)

| Chặng | Lỗi nhiều nhất | Số bạn gặp | Dùng ở slide |
|---|---|---|---|
| 0 Mô hình ở nhà (C3): xong · còn ✘ · nhận file có mô hình (ghi tên) | | | 22, 29 |
| 1 Brief (C1) | | | 21 |
| 2 Measure (C4) | | | 23 |
| 3 Dashboard (C5) | | | 24 |
| 4 Insight (C6) | | | 25–26 |
| 5 Refresh (C2): sạch / lỗi / số khác | | | 22 |

### Lỗi thường gặp → cách xử lý

| Lỗi | Dấu hiệu | Xử lý | Slide |
|---|---|---|---|
| `DataFolder` trỏ sai: còn máy khác, trỏ vào `Sales` thay vì `Du_lieu_Capstone`, hoặc thiếu dấu `\` ở cuối | Refresh báo không tìm thấy nguồn | Đặt `DataFolder` = thư mục `Du_lieu_Capstone` trên máy mình, có `\` ở cuối, trước khi Refresh (query ghép `DataFolder & "Sales"`) | 14, 19, 22 |
| Thiếu quan hệ hoặc nối nhầm cột khi dựng ở nhà | Dòng tương ứng trong `Kiem_tra_KhoiDau` ✘ | Diagram View, đối chiếu 7 quan hệ ở sheet `Huong_dan`; chưa kịp thì nhận `B7_KhoiDau_DaCoMoHinh.xlsx` | 14, 22 |
| `Target_2025` không nối `Calendar` | Target tháng 1 ra 3.167.400.000 (cả năm) | Nối `Target_2025[Ngay_Dau_Thang]` → `Calendar[Date]` | 22 |
| Thả file tháng 12 sai thư mục | Số sau Refresh không đổi | Thả vào `Du_lieu_Capstone\Sales\` | 19 |
| Thấy `Kiem_tra_KhoiDau` ✘ sau Refresh | Các dòng tổng không lọc tháng chuyển ✘ | Đúng như vậy (đáp án ở đó là số trước tháng 12); so với `Doi_soat` | 19 |
| Trim hoặc UPPERCASE nằm sau Remove Duplicates | Số dòng cao hơn 110.028 (hoặc 116.127 sau Refresh) | Đổi thứ tự bước (file khởi đầu đã đúng; chỉ gặp khi tự sửa) | 14, 19 |
| Calendar dừng ở tháng 11 (chỉ khi tự thay Calendar có sẵn) | Tháng 12 mới vào không có trong Calendar, số thiếu mà không báo lỗi | Dùng Calendar có sẵn (đến 31/12/2025) | 22 |
| Tạo quan hệ với `tblProduct` báo trùng (`BK03`) | Không tạo được quan hệ 1-\* | Kiểm cột nối là `SKU`; query `tblProduct` còn bước sắp giảm dần `Updated_At` + Remove Duplicates | 9, 14, 22 |
| Dùng giá ở lookup thay vì `Unit_Price` của Sales | Doanh thu lệch số khóa | Revenue tính từ `Sales[Unit_Price]` | 16, 23 |
| KPI tỷ lệ dùng AVERAGE | AOV hoặc GM% lệch so với tính tay | Viết lại tổng ÷ tổng bằng `DIVIDE` | 10, 23 |
| Target kéo theo Product ra số lặp | Mọi sản phẩm cùng một giá trị | Giải thích grain; chỉ lọc Target theo Branch, Calendar | 11, 22 |
| Slicer không nối visual cần lọc | Thẻ hoặc chart lẽ ra đổi theo chiều đó mà đứng yên | Pivot: Report Connections; thẻ CUBEVALUE: đưa tên Slicer vào công thức. Visual có trục đã là chiều đó thì không cần nối | 17, 24 |
| Slicer bị khóa sau Protect Sheet | Người xem không bấm được | Bỏ *Locked* của Slicer; tick *Use PivotTable & PivotChart* | 24 |
| Insight chỉ mô tả | "Doanh thu tháng 11 là 4,3 tỷ" | Hỏi "vậy thì sao?"; yêu cầu thao tác kiểm chứng | 18, 25 |
| Bài nộp không đọc được bằng chữ | Measure chỉ nằm trong Data Model | Ghi vào `KPI_Cards` và `Doi_soat` | 16, 19 |

### Ghi chú chấm (hiệu chuẩn, theo `Rubric_B7_Capstone.md`)

- **C2:** chấm theo kết quả Refresh thật (Slide 19) và số trước/sau ghi trong `Doi_soat`, không theo lời kể.
- **C3:** chấm trên Data Model trong file nộp: 7 quan hệ 1-\* (Diagram View), Calendar đã Mark as Date Table, kết quả `Kiem_tra_KhoiDau`, và câu giải thích grain Target nếu có (Level 4). Sau Refresh, các dòng tổng không lọc tháng của `Kiem_tra_KhoiDau` ✘ là bình thường; xét các dòng có lọc tháng, kênh, miền, hạng khách. **Bạn dùng `B7_KhoiDau_DaCoMoHinh.xlsx`:** ghi điểm C3 là **đề xuất, chờ giảng viên chốt**. Nhận biết qua phiếu đi vòng (chặng 0), hoặc sheet `Huong_dan` ô A2 bắt đầu bằng "File đã có sẵn phần Power Query và Data Model" (file khởi đầu thường: "File đã có Power Query (kỹ thuật Buổi 4) và bảng Calendar…").
- **C4:** so số nguồn tháng 1/2025 trong `Kiem_tra_KhoiDau`, tự tính AOV = Revenue ÷ Orders hoặc GM % = (Revenue − COGS) ÷ Revenue. Phép thử danh mục từ ba tổng trong Pivot chỉ kiểm logic tỷ lệ. **C3 và C4 chấm độc lập**, không trừ hai lần một lỗi gốc.
- **C6:** hỏi "vậy thì sao?". Nguyên nhân chưa kiểm chứng trên dashboard vẫn chỉ Level 2. Hai câu chuyện **đã làm mẫu** (#1, #3) ở Slide 25 chỉ mở **sau** khi nộp bài; học viên tự tìm trước đó, nên cả bốn câu chuyện đều chấm được việc tự phát hiện.
- **C1 thường bị chấm cao:** câu hỏi chưa có mốc so sánh là Level 2.
- **C5 Level 4** cần dấu hiệu chủ đích (chú thích điểm bất thường, sẵn sàng phát hành); nhiều màu và hiệu ứng **không** phải Level 4.
- **Lớp trình độ hỗn hợp:** chấm sản phẩm, không chấm xuất phát điểm hay công sức.
- **Chấm bằng Cowork:** theo `CLAUDE.md`, Cowork đọc được cả text box. **Chưa kiểm** Cowork đọc được Data Model, công thức measure và Applied Steps đến đâu. C3 giờ dựa vào Data Model nên càng cần thử: nếu Cowork không đọc được, C3 dựa vào giá trị đã tính trong `Kiem_tra_KhoiDau` và giảng viên mở file bằng Excel để xem Diagram View. Thử trên một file thật trước khi dựa vào.

### Sổ lần đầu xuất hiện (đối tượng nào dùng ở slide nào, đã được giới thiệu ở đâu)

| Đối tượng | Sinh ra / giới thiệu ở | Dùng ở B7 | Câu giới thiệu đứng trước |
|---|---|---|---|
| `Du_lieu_Capstone/` (Sales, Lookups, Target) | Phát cuối B6 (B6 Slide 41); brief | 1, 14, 19, 22 | Slide 1 |
| `B7_KhoiDau_HatViet.xlsx` | Phát cuối B6 cùng brief (B6 Slide 41, cần sửa lời dẫn, xem "Ghi chú so với Course Plan") | 1, 2, 13, 14 | Slide 1, 2; Slide 14 trả lời "là gì · từ đâu ra · để làm gì" |
| `B7_<HoTen>.xlsx` (Data Model dựng ở nhà) | Tạo ở nhà theo sheet `Huong_dan` | 13–19, 22, 28 | Slide 1 ("file khởi đầu đã lưu tên mình và dựng Data Model ở nhà"); Slide 14 |
| Sheet `Huong_dan`, `Kiem_tra_KhoiDau`, `Doi_soat` | Có sẵn trong file khởi đầu; **giới thiệu ở Slide 14** | 14, 19, 22, 29 | Slide 14 ("Ba sheet có sẵn") |
| 7 quan hệ, Mark as Date Table, 6 measure cơ sở (gồm `Sales Rows`) | Học viên dựng ở nhà; kiểm ở Slide 14 | 14, 16, 19, 22, 23 | Slide 14 |
| `B7_KhoiDau_DaCoMoHinh.xlsx` | **Hẹn ở Slide 2** ("file đã có mô hình"), nhắc Slide 13, đưa ở Slide 14 | 14, 22, 29 | Slide 2 |
| Tham số `DataFolder`, query `Sales`, phiếu lý lịch | B4; **tổng hợp ở Slide 14** | 14, 19, 22 | Slide 14: "chín bước … đều học ở buổi 4 và 5" |
| Cột `Order_Date` | Bước 7 phiếu lý lịch (query `Sales`) | 14 (nối `Calendar[Date]`), 19, 22 | Slide 14 |
| Số khóa mỗi chặng | **Hẹn ở Slide 13**, trả ở Slide 14–19 | 13–19 | Slide 13 |
| `Sales_2025-12.csv` | **Hẹn ở Slide 2**, đưa ở Slide 19 | 19 | Slide 2 |
| Sheet `Brief`, `KPI_Cards`, `Insight` | **Tạo ở Slide 15, 16, 18** | 15–18, 21–25 | Slide 13 (bảng chặng) |
| 4 câu chuyện Hạt Việt | **Hẹn ở Slide 2**; gợi ý ở Slide 18; mở ở Slide 25–26 | 18, 25, 26 | Slide 2 |
| Bản mẫu giảng viên `GiangVien/B7_Mau_GiangVien.xlsx` (sheet Brief, KPI_Cards, Pivot_Target, Dashboard, Insight) | Ảnh ở Slide 16; mở ở phần sửa bài | 16, 21–26 | Slide 16: "ảnh trên slide là thẻ trong bản mẫu của mình"; Slide 20 |
| 6 câu chuyện MCI Mart | B2–B6 (Phụ lục F) | 7, 8 | Slide 3, 7 |
| Ba video hướng dẫn B7 (`Video/B7_Video_HuongDan.mp4`, `…_Demo.mp4`, `…_TungBuoc.mp4`) | Phát cuối B6 cùng file khởi đầu, xem ở nhà | Trước buổi; nhắc ở Slide 13 ("Việc trước buổi") | Bảng "File dùng trong buổi"; **B6 Slide 41 chưa có lời dẫn** (xem "Việc tay trước khi phát") |
| `GiangVien/B7_Mau_GiangVien_Quay.xlsx` | Sản phẩm lần quay video từng bước; nội bộ | Không dùng trên lớp, không phát | Không cần (học viên không mở) |

### Danh sách ảnh cần chụp [CHỤP] (Excel 365 Windows, zoom 100%)

**Tình trạng 26/10/2026: đủ 8 ảnh deck đang dùng và 4 ảnh handout** trong `Materials/B7/Images/` (đã đối chiếu `_DANH_SACH_ANH.md`); không còn khung [CHỤP]. Bảng dưới trùng bảng Deck của `_DANH_SACH_ANH.md`. Ảnh `S17_dashboard.png` đã chụp nhưng không dùng trong deck; chỉ giữ làm tư liệu giảng viên sau khi học viên nộp bài.

| Tên file | Nội dung cần chụp | File · sheet · vùng | Slide |
|---|---|---|---|
| S14a_applied_steps_sales.png | Applied Steps query `Sales` đủ các bước, có bước thêm `Order_Date` (bước thêm Order_Date đã đặt tên rõ) | Bản sao `B7_KhoiDau_HatViet.xlsx` · Power Query Editor · query Sales | 14 |
| S14b_star_schema.png | Diagram View đủ 7 quan hệ, hai fact dùng chung `tblBranch` và `Calendar` | `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` · Power Pivot · Diagram View | 14 |
| S16_kpi_card.png | Tên measure và cột đối soát (measure · tính tay · chênh · khớp) của 11 thẻ, tỉ lệ khoảng 4:3 | Bản sao `GiangVien/B7_Mau_GiangVien.xlsx` · KPI_Cards · A4:K15 khi đã ẩn tạm cột B:G, thu hẹp cột (A vừa tên measure, H:I rộng 13, J:K rộng 7), dòng tiêu đề 4 xuống dòng cao 30, dòng 5:15 cao 20,25, canh giữa theo chiều dọc; chụp không kèm tiêu đề cột/số dòng, đóng không lưu | 16 |
| S19a_folder_sales.png | Thư mục `Du_lieu_Capstone\Sales\` có 13 file, `Sales_2025-12.csv` tô viền | Windows Explorer · bản sao thư mục `Du_lieu_Capstone\Sales\` | 19 |
| S19b_refresh_116127.png | Queries & Connections sau Refresh: `Sales` **116.127 rows loaded** | Bản sao file khởi đầu sau Refresh · Queries & Connections | 19 |
| S22_target_lap.png | Pivot `Product_Name` × `Total Target`: mọi dòng 3.167.400.000 | `GiangVien/B7_Mau_GiangVien.xlsx` · Pivot_Target · A5:C20 | 22 |
| S23_measure.png | Hộp thoại Measure của `Net GM %`: Table name Sales, công thức DAX, Formatting Options Number · Percentage · 1 chữ số thập phân; tỉ lệ khoảng 4:3 | Bản sao `GiangVien/B7_Mau_GiangVien.xlsx` · Excel: Power Pivot → Measures → Manage Measures → chọn `Net GM %` → Edit; chụp nguyên hộp Measure, Cancel, Close, đóng không lưu. (Excel 365: chuột phải measure trong Calculation Area của cửa sổ Power Pivot chỉ có Format…/Description…, không còn Edit Measure) | 23 |
| S24_protect_sheet.png | Hộp Protect Sheet, tick Use PivotTable & PivotChart | `GiangVien/B7_Mau_GiangVien.xlsx` · Dashboard · Review → Unprotect Sheet (không mật khẩu) → Protect Sheet, chụp hộp, Cancel, đóng không lưu | 24 |

### File chưa có, cần dựng

| File | Công dụng | Ghi chú |
|---|---|---|
| `GiangVien/Phieu_cham_B7.xlsx` hoặc `.docx` (tên đề xuất) | Phiếu chấm 6 tiêu chí cho từng học viên | **Chưa có** |

### Việc tay trước khi phát

Việc 1–2 sửa workbook đã lưu bằng Excel, nên làm tay trong Excel (openpyxl làm mất Data Validation trong `extLst`, xem `CLAUDE.md`). Làm xong thì đánh dấu ở đây và báo lại để rà kịch bản.

| # | Việc | File | Cách làm và kiểm | Vì sao |
|---|---|---|---|---|
| 1 | **Mark as Date Table** cho `Calendar` | `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` (phát cho bạn chưa dựng xong ở chặng 0) | Power Pivot → chọn bảng Calendar → Design → Mark as Date Table, cột `Date` → OK; lưu bằng Excel. Kiểm lại `Kiem_tra_KhoiDau` vẫn 15/15 ✔ | Slide 14 và phép thử C3 (Slide 29) bảo học viên kiểm "Calendar đã Mark as Date Table"; file phát ra không được thiếu đúng điều slide yêu cầu |
| 2 | **Mark as Date Table** cho `Calendar` | `GiangVien/B7_Mau_GiangVien.xlsx` (bản mẫu sửa bài) | Như trên; sau đó sửa ghi chú ở sheet `Ghi_chu_DAX` ô B27 (đang ghi bản mẫu **chưa** đánh dấu Calendar). Kiểm lại `Kiem_tra_Mau` vẫn 38/38 ✔ | Bản mẫu là đáp án tham chiếu khi sửa C3; video từng bước đã làm bước này nên bản mẫu cũng phải có |
| 3 | Lời dẫn video và việc dựng Data Model ở nhà | B6: `Slide_Script_B6.md` Slide 41, bảng "File dùng trong buổi" và mục giao bài cuối B6 | Thêm ba video B7 và yêu cầu dựng Data Model ở nhà vào chỗ giao việc cuối B6 (việc của `script-writer` cho B6, rồi dựng lại deck B6). Nếu lớp đã học xong B6: gửi thông báo bổ sung kèm file khởi đầu và video | Học viên chỉ biết có video qua lời giao bài cuối B6 |

### Trạng thái sau sửa và việc còn lại

**26/10/2026 (sửa nguồn, chưa dựng lại):** bỏ lời nhắc nội bộ khỏi chữ trên slide của bản học viên (Slide 20 cầu nối viết cho người học; Slide 21 bỏ "(giảng viên đọc từ phiếu đi vòng)"; Slide 22 bỏ ô `___` kết quả cả lớp và "(điền thêm từ phiếu đi vòng)"; Slide 29 bỏ "ghi là đề xuất; giảng viên chốt cách chấm"); `build_slides_b7.py` có assert chặn các cụm này quay lại. Thêm ba video và file nội bộ `B7_Mau_GiangVien_Quay.xlsx` vào bảng "File dùng trong buổi" và việc ở nhà (Slide 13). Đồng bộ bảng ảnh với `_DANH_SACH_ANH.md`. Cần dựng lại deck → `_HocVien`.

Đã hoàn tất N1 và C-1–C-6 ngày 20/10/2026: dựng lại deck → `_HocVien`, brief và handout → PDF, infographic; rà nguồn, nội dung xuất và bố cục. Ảnh S17 không còn trong cả hai gói deck; không cần chụp lại S17 hoặc dựng lại bản mẫu để xử lý N1. Phiếu lý lịch có 9 bước cộng hàng tiêu đề; `len(lyl) == 10` đúng. Handout 9 trang, đủ 4 ảnh. Báo cáo: `../../3_Design_Reviews/Review_B7_Sua_N1_C1_C6_2026-10-20.md`.

1. Chốt cách chấm C3 cho bạn dùng file có mô hình; chốt ngày gửi nhận xét và hạn nộp lại.
2. **B6:** đồng bộ phần giao bài cuối B6 với yêu cầu dựng Data Model ở nhà; dựng lại deck nếu nguồn B6 được sửa.
3. Tạo phiếu chấm; thử đọc/chấm Data Model trên 1–2 bài nộp. Xác minh Mark as Date Table trên hai file giảng viên bằng Excel thật (đã chuyển thành việc 1–2 ở mục "Việc tay trước khi phát"). Lượt sửa này không thay đổi workbook hoặc chạy Refresh.
4. Chốt thời điểm phát video `…_Demo` và `…_TungBuoc` (xem "Ghi chú so với Course Plan", mục Video).

### Ghi chú so với Course Plan

- **Mô hình buổi (quyết định 13/10/2026, sửa ngày 18/10/2026).** Course_Plan gốc: làm ở nhà, B7 có 40 phút hoàn thiện và 70 phút thuyết trình. Ngày 13/10: làm 70 phút tại lớp từ file đã có Query và Data Model, sửa bài chung 40 phút, không thuyết trình. **Ngày 18/10:** giữ rubric gốc, C2 và C3 chấm bằng việc học viên tự làm. File khởi đầu chỉ có Power Query và Calendar nạp vào Data Model; **Data Model (7 quan hệ, Mark as Date Table, 6 measure cơ sở) làm ở nhà trước Buổi 7**, tự kiểm bằng `Kiem_tra_KhoiDau`. Tại lớp: C1, C4, C5, C6 và bài kiểm tra Refresh (C2); C3 chấm trên Data Model trong file nộp. Khung 150 phút giữ nguyên (20 + 70 + 40 + 20). Phần 2 giữ 70 phút: Slide 14 rút từ 4,5 xuống 2,5 phút (bỏ phần giải thích file dựng sẵn, chỉ còn kiểm nhanh), bù 2 phút cho Chặng 2 (15 → 17 phút).
- **Bạn chưa dựng xong mô hình ở nhà** nhận `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` ở chặng 0. Điểm C3 của những bạn này **ghi là đề xuất, chờ giảng viên chốt**. Chưa quyết: chấm C3 tối đa ở Level nào, cho nộp lại phần mô hình, hay lấy điểm bài về nhà B5. Điều kiện Level 4 Modeler cần C3 = 4 nên quyết định này ảnh hưởng trực tiếp.
- **Việc ở nhà tăng:** ngoài đọc brief, học viên phải dựng Data Model. B6 Slide 41 hiện chỉ giao đọc brief và mở thử dữ liệu; nếu lớp đã học xong B6, cần thông báo bổ sung kèm file khởi đầu và sheet `Huong_dan`.
- **"4–5 câu hỏi"** là chuẩn đã khớp trong kịch bản (Slide 13, 15), Brief và Rubric. Brief mẫu ở Slide 21 có 4 câu.
- **Brief, rubric, handout, infographic:** đã theo quyết định 18/10 và sửa N1, C-1–C-6 ngày 20/10; sản phẩm đã dựng lại, rà nội dung và kiểm bố cục. PDF xuất bằng LibreOffice dự phòng trong lượt này.
- **Rubric C6 và Calibration Notes mục 8** (Q&A: filter context và phản biện) mất chỗ chấm trực tiếp. Kịch bản chấm trên bài nộp: C6 theo sheet `Insight`; filter context (C4) qua phép thử tính tay và `KPI_Cards`. Cần quyết nếu vẫn muốn một buổi hỏi đáp một–một.
- **Bốn câu chuyện:** không còn chừa lại hai câu. Học viên tự tìm cả bốn trong phần làm bài; giảng viên làm mẫu hai (Slide 25), mở hai câu còn lại (Slide 26) **sau** khi nộp bài.
- **Slicer:** bản mẫu có 3 Slicer (Tháng, Kênh bán, Chi nhánh); học viên cần tối thiểu 2 (Tháng và một chiều khác). Bản mẫu cố ý không nối mọi Pivot với mọi Slicer (Slicer Tháng chỉ nối `PT_Kenh`; hai chart xu hướng không nghe Tháng; cột RAG chi nhánh không nghe Chi nhánh). Rubric C5 Level 3, brief, handout và infographic đã thống nhất "mọi visual cần lọc theo chiều đó".
- **Bản học viên không có lời giải:** bảng lời giải Slide 8, brief mẫu Slide 21, hai mẫu SCR Slide 25 và bảng câu chuyện Slide 26 là shape `Answer …`; các shape này hiện khi bấm (fade), trước đó chỉ thấy khung đề để học viên tự điền. Chỉ có một deck, không có bản `_HocVien`.
- **Hạn nộp lại và ngày gửi nhận xét chưa có.** Slide 29 để "giảng viên báo".
- **Sửa bài khi chưa chấm xong:** phần sửa dùng lỗi ghi từ lúc đi vòng (phiếu đi vòng), không dùng điểm Cowork. Slide 21–24 có ô `[ĐIỀN]` cho phần này. Nếu muốn chiếu bài ẩn danh thì cần Cowork chấm nhanh trong lúc nghỉ; chưa đưa vào kịch bản.
- **Không có nghỉ giải lao.** 150 phút liền; đề xuất nghỉ 5–10 phút giữa Slide 19 và 20 (đang là lúc học viên vừa nộp bài).
- **"3 điều cần nhớ".** Course Plan viết "3 điều cần nhớ" mỗi buổi, nhưng slide tổng kết B1–B6 đang ghi **5 điều**. Slide 6 rút gọn còn 3; nếu muốn đồng bộ lâu dài, đổi nhãn ở slide tổng kết các buổi thành "5 điều cần nhớ, 3 điều nên mang theo".
- **Brief nói "xếp các câu chuyện dữ liệu vào thang 5 tầng".** Course Plan nói "6 câu chuyện MCI Mart". Kịch bản làm phần MCI Mart ở Slide 7–8; cột "Tầng gợi ý" của hai câu Hạt Việt ở Slide 26 là gợi ý của người soạn, cần giảng viên duyệt.
- **Measure đã kiểm trên bản mẫu** (`KPI_Cards` cột H khớp cột I; DAX đủ ở `Ghi_chu_DAX` D5:D20). `Commission_Rate` thang tỷ lệ, `Discount_Pct` thang phần trăm. `Revenue vs Target %` trong bản mẫu chia cho `Target Guard`, khác định nghĩa trong brief (`Total Target`); hai cách cùng kết quả khi chỉ lọc chi nhánh và tháng. Khi chấm C4, không trừ điểm bạn chia thẳng cho `Total Target`; brief đã nêu rõ giới hạn này.
- **Mark as Date Table:** `Ghi_chu_DAX` ô B27 ghi bản mẫu **chưa** đánh dấu Calendar (Excel không có API, phải làm tay), và các measure YoY vẫn ra đúng. Slide 14 bảo học viên kiểm "Calendar đã Mark as Date Table"; cần làm tay trên `GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx` (và bản mẫu) trước khi phát, để file phát cho bạn chưa xong không thiếu đúng điều slide yêu cầu. Đã đưa thành việc 1–2 ở mục "Việc tay trước khi phát".
- **Video phát trước buổi (cần quyết).** Ba video đều phát cho học viên trước B7 (quyết định của người dùng). Hai video làm lộ lời giải trước giờ làm bài: `B7_Video_HuongDan_TungBuoc.mp4` gõ đủ DAX của 10 measure dẫn xuất và trợ giúp (gồm `Revenue LFL`, `Target Guard`), dựng Pivot/Slicer và viết sẵn insight câu chuyện #1 (kênh giao hàng 11,8% → 34,0%, Net GM % 64,0% → 60,8%); `B7_Video_HuongDan_Demo.mp4` đi qua dashboard của bản mẫu và nói "công thức nằm ở sheet Ghi_chu_DAX", sheet học viên không có. Điều này ngược với Slide 18 ("không nói trước dữ liệu có những câu chuyện gì"), Slide 25 (mẫu #1 chỉ mở sau khi nộp) và Ghi chú chấm C6, và làm C4 thành chép công thức. Hướng xử lý cần chọn: (a) phát `B7_Video_HuongDan.mp4` trước buổi, phát `…_Demo` và `…_TungBuoc` **sau** khi nộp bài (kèm nhận xét, cho lượt nộp lại); hoặc (b) giữ phát trước buổi và hạ trọng tâm chấm C4, C6 sang phép thử tính tay và câu chuyện #2–#4. Kịch bản hiện ghi "phát cùng lúc" theo quyết định, chưa đổi chấm.
- **Rubric chấm "RAG có biểu tượng".** Brief Hạt Việt dùng ✔ ▲ ✘ như B6; ngưỡng 90% theo KPI Dictionary. Nhất quán với B6.
