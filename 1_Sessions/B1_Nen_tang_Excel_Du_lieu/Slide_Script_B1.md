# Kịch bản slide — Buổi 1: Giới thiệu Excel, Nền tảng công thức & Dữ liệu có cấu trúc

> **Phiên bản 4 (2026-12-10):** đồng bộ với `Course_Plan.md` v4.0. Giảm phần "business" (bỏ thang 5 tầng, bỏ viết insight trên lớp), thêm **bài nhanh BN1–BN8** sau mỗi mục công cụ, bỏ Circle Invalid Data (xem bảng "Thay đổi 2026-12-10" ở cuối file). Lời giảng viết thành **văn nói đầy đủ**, số liệu lấy từ dataset thật.
> Căn cứ: `Course_Plan.md` v4.0 (Yêu cầu đầu vào, B1: timetable 150 phút, Hướng dẫn giảng dạy B1, Nguyên tắc 1/10/12, Style spec). Dữ liệu: `2_Dataset/` (xem `2_Dataset/README.md`). Bài nhanh: `Practice/B1_Bai_Nhanh.xlsx`, dựng bằng `2_Dataset/_generator/build_b1_bai_nhanh.py` (số tự kiểm ở `build_b1_bai_nhanh_meta.json`).

## Cách dùng kịch bản

- **Lời giảng** là lời nói mẫu. Giảng viên không cần đọc nguyên văn; nên nói theo giọng của mình nhưng giữ đủ **ý chính** và **câu hỏi cho lớp** (in đậm).
- Dòng *(→ …)* trong lời giảng là **chỉ dẫn hành động**: bấm, chuyển màn hình, chờ lớp làm.
- Mỗi slide có thời lượng dự kiến. Nếu lớp chậm, cắt ở những chỗ đánh dấu **[có thể rút gọn]**.
- Slide THỰC HÀNH BN1–BN8: học viên tự làm, tự đối chiếu bằng ô tự kiểm (✔). Giảng viên và trợ giảng đi vòng; chỉ chữa trước lớp lỗi nhiều bạn cùng gặp.

### Điều chỉnh cho lớp đã biết Excel sơ bộ

Theo Course Plan: rút Giao diện + Phím tắt từ 20 xuống 11 phút (giữ nguyên BN1), dồn 9 phút vào Auditing và tidy data. Tổng vẫn 150 phút.

| Slide | Bản chuẩn | Lớp đã biết Excel | Cách rút / cách dùng thêm |
|---|---|---|---|
| 8–10 Giao diện | 10' | 5' | Slide 9 chỉ giữ Name Box và Status Bar; Slide 10 chỉ nêu quy tắc "việc X → tab Y", bỏ câu hỏi nhanh |
| 11–14 Phím tắt | 10' | 6' | Slide 12 giữ Ctrl + ↓ (phát hiện dòng trống); Slide 13 giữ F4; Slide 14 chỉ nêu 3 tổ hợp Alt. BN1 (slide 15) giữ nguyên 5' |
| 22–25 Lỗi, Auditing + BN4 | 15' | 19' | Demo Evaluate Formula trên một công thức lồng (ví dụ `=IFERROR(B2/$B$5,0)`); cả lớp tự đặt 2–3 ô vào Watch Window; ở BN4 yêu cầu dùng Evaluate Formula cho từng ô lỗi |
| 28–30 BN5, Tidy data & Table | 13.5' | 18.5' | Lớp tự liệt kê hết lỗi tidy của file Dirty theo nhóm 2 người trước khi giảng viên chữa; demo Table tự mở rộng bằng cách dán thêm dữ liệu |

## Quy ước

**Loại slide** (theo Style spec):

| Loại | Ý nghĩa |
|---|---|
| BÌA | Slide bìa |
| CHIA PHẦN | Slide mở một phần mới |
| KHÁI NIỆM | Slide giải thích khái niệm |
| CÔNG CỤ | Slide dạy công cụ: tên đỏ → mục đích → ảnh → TIP / PRO TIP |
| THỰC HÀNH | Bài làm tại lớp ("THỰC HÀNH BN<số> / <bài> / (<n> phút)") |
| QUIZ | Câu hỏi trắc nghiệm |
| TỔNG KẾT | Chốt kiến thức cuối buổi |

**Nguồn ảnh:**

| Ký hiệu | Ý nghĩa |
|---|---|
| **[CHỤP]** | Tự chụp Excel 365 Windows trên file case |
| **[PDF pX]** | Tham khảo trang X của PDF nguồn |
| **[VẼ]** | Sơ đồ vẽ bằng shape |

**Dải dòng chảy** (slide 28–35, chân slide, [VẼ]): chuỗi việc biến file Dirty thành viên gạch B1, đậm ô đang làm:
`File Dirty: hồ sơ cột (BN5)` → `Bảng phẳng, tblSales (BN6)` → `Revenue, Pct_Share (BN7)` → `Sửa lỗi, Validation (BN8)` → `File khởi đầu B2`.

**File dùng trong buổi** (trong thư mục buổi này: `Practice/`, `Handout/`, `Demo/` và `Homework/`; bản phát cho học viên có hậu tố `_HocVien`):

| File | Công dụng |
|---|---|
| `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx` | File "bẩn" phát cho học viên. Giới thiệu ở slide 2 và 4; Ctrl + ↓ ở slide 12; học viên làm BN6 (slide 31), BN7 (slide 32), BN8 (slide 34) trên chính file này |
| `Practice/B1_Bai_Nhanh.xlsx` | Bài nhanh phát cho học viên, giới thiệu ở slide 4: sheet `Huong_dan` (đứng đầu), `BN1_PhimTat` (slide 15), `BN2_CongThuc` (slide 19), `BN3_ThamChieu` (slide 21), `BN4_SuaLoi` (slide 25), `BN5_HoSoCot` (slide 28), `BN_MoRong` (Flash Fill, cho bạn xong sớm, slide 34). Ô làm bài nền xanh nhạt, ô tự kiểm nền vàng hiện ✔ |
| `Practice/B1_Bai_Nhanh_Answer.xlsx` | Đáp án bài nhanh (đủ công thức và số; `Huong_dan` để cuối). Chỉ giảng viên / trợ giảng |
| `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` | Đáp án; đồng thời là file khởi đầu B2. Demo Status Bar ở slide 9; chữa bài ở slide 35 (sheet `Kiem_tra`) |
| `Handout/B1_Checklist_KiemTraMay.docx` | Checklist kiểm tra máy: gửi qua nhóm chat của lớp trước khóa học để học viên tự làm; không đạt thì liên hệ trợ giảng trong lớp |
| `Homework/B1_BTVN_MCI_Mart_T4_2025.xlsx` | Bài tập về nhà bắt buộc (đề), phát cuối buổi (slide 45), nộp trước Buổi 2 tại hocvien.mcivietnam.com (tài khoản = email đăng ký MCI); tập dượt tiêu chí C2 của capstone |
| `Homework/B1_BTVN_MCI_Mart_T4_2025_Answer.xlsx` | Đáp án bài tập về nhà (sheet Kiem_tra, Dap_an_loi). Chỉ giảng viên / trợ giảng |
| `Demo/B1_Demo_PctShare.xlsx` | Demo slide 20 (tham chiếu `$`), 23 (Trace), 24 (Evaluate Formula, Watch Window). Chỉ giảng viên |
| `Demo/B1_Demo_Table_Validation.xlsx` | Demo slide 30 (Ctrl + T, Table tự mở rộng), 33 (Data Validation; nút lọc tìm 5 ô sai có sẵn; COUNTIF kiểm lại). Chỉ giảng viên |
| `Handout/B1_Handout.docx` | Handout tự học |
| `Handout/B1_Infographic_TomTat.png` | Infographic tóm tắt buổi, phát riêng (không chèn vào handout) |

**Số liệu đáp án B1** (dùng khi chữa bài):

| Chỉ tiêu | Giá trị |
|---|---|
| Số dòng dữ liệu sạch | **6.187 dòng** |
| Số đơn hàng | **3.144 đơn** |
| Tổng số lượng | **10.990** (10.984 trước khi sửa 2 ô âm ở BN8) |
| Tổng doanh thu Q1/2025 | **941.454.000 VNĐ** (941.314.000 trước khi sửa 2 ô âm ở BN8) |

| Miền | Số dòng | Doanh thu |
|---|---|---|
| Bắc | 2.114 | 323.978.000 |
| Trung | 1.228 | 189.813.000 |
| Nam | 2.845 | 427.663.000 |

**Số tự kiểm của bài nhanh** (từ `build_b1_bai_nhanh_meta.json` và file Dirty):

| Bài | Ô tự kiểm | Số |
|---|---|---|
| BN1 | N2:N5 | Dòng cuối 6188 · Count Order_ID 6.187 · Sum Quantity 10.990 · lọc ST07 309 dòng |
| BN2 | G5:G8 | % đạt T1 120,6% · T2 82,5% · T3 94,6% · Quý 1 100,6% |
| BN3 | C11, C12 | Tổng D5:I7 = 1.815.378.952 · I7 = 163.780.363 |
| BN4 | H4:H6 | LN ròng 5.594.676/tháng · hoàn vốn 8,9 tháng (doanh thu dự kiến 37.411.333, biên LN gộp 34,2%) |
| BN5 | H5, H9 | 6.192 ô mỗi cột · Order_Date 20 ô chữ · Quantity 15 ô chữ |
| BN6 | Status Bar | Count 6.187 · Sum Quantity 10.984 |
| BN7 | Status Bar, Kiem_tra!C5 | Tổng Pct_Share 100% · C5 = 941.314.000 |
| BN8 | Hai ô COUNTIF | 0 và 0 (trước khi sửa 3 và 2) · C5 = 941.454.000 · Sum Quantity 10.990 |

**Tổng:** 45 slide, 150 phút (144 phút nội dung + 6 phút dự phòng).

---

## Phần 0 — Mở đầu (5 phút · slide 1–4)

### Slide 1 · BÌA · 0.5'
- **Trên slide:** MCI / Consulting & Analytics / **Excel for Business Intelligence Analyst** / Buổi 1
  - Dòng nhỏ cuối slide: *Yêu cầu máy: Excel 365 (hoặc 2016+) trên **Windows**. Dùng Mac? Báo giảng viên ngay hôm nay.*
- **Ảnh:** [VẼ] nền theo Style spec.
- **Ghi chú giảng viên:** yêu cầu này đã được gửi trong email trước khóa học (Course Plan, "Yêu cầu đầu vào"). Nhắc lại ở đây để ai chưa đọc email cũng biết ngay từ phút đầu.

**Lời giảng:**
> Chào cả lớp, chào mừng các bạn đến với khóa Excel for Business Intelligence Analyst của MCI.
>
> Trước khi vào bài, một thông tin quan trọng về máy tính, dù email trước khóa học đã nhắc: **khóa này cần Excel trên Windows.** Bạn nào đang dùng Mac thì chú ý: chút nữa ở Phần 1 mình sẽ nói kỹ vì sao và cách chuẩn bị.
>
> Và thêm một điều để các bạn khỏi bất ngờ: buổi hôm nay chúng ta **chưa làm phân tích gì cả**. Hôm nay mình học một kỹ năng mà người làm BI dùng mỗi ngày nhưng ít ai dạy, đó là *nhìn vào một file dữ liệu và biết nó có dùng được hay không*.

### Slide 2 · KHÁI NIỆM · Câu hỏi mở buổi · 1'
- **Trên slide:** *"Công ty có một file bán hàng. Trước khi phân tích, làm sao biết file này dùng được?"*
- **Ảnh:** [CHỤP] `B1_MCI_Mart_Q1_2025_Dirty.xlsx`, phần đầu file có:
  - tiêu đề báo cáo và dòng "Xuất từ hệ thống POS";
  - tiêu đề 2 tầng tô vàng;
  - cột Vùng bị gộp ô;
  - màu nền theo miền.

**Lời giảng:**
> Đây là file bán hàng Quý 1 năm 2025 của MCI Mart, một chuỗi bán lẻ mà các bạn sẽ đồng hành suốt khóa học. File này được xuất thẳng từ hệ thống bán hàng, đúng kiểu file mà sếp hay chuyển tiếp cho các bạn kèm một dòng: "Em xem giúp anh doanh thu từng miền."
>
> Mình cho các bạn 30 giây. **Nhìn vào file này, bạn thấy có điều gì có thể làm mình tính sai không?**
>
> *(→ chờ 30 giây, gọi 2–3 bạn, ghi ý của các bạn lên bảng, KHÔNG nhận xét đúng sai)*
>
> Cảm ơn các bạn. Mình giữ các ý này trên bảng. Hiện file này có **ít nhất 9 loại vấn đề** được cài sẵn. Ở Phần 5, chính các bạn sẽ sửa hết chúng trong ba bài nhanh BN6, BN7, BN8, biến file này thành một bảng tên `tblSales`, rồi đối chiếu: đúng 6.187 dòng, tổng doanh thu đúng 941.454.000 đồng.

### Slide 3 · KHÁI NIỆM · Quy trình BI 5 bước & 7 viên gạch · 2'
- **Trên slide:**
  - Hàng trên: Hỏi → Thu thập → Làm sạch → Phân tích → Trình bày. Dưới mỗi bước là công cụ Excel tương ứng: *Câu hỏi kinh doanh / Get Data / Power Query / Pivot–DAX / Dashboard*.
  - Hàng dưới: 7 viên gạch

| Buổi | Viên gạch (brick output) |
|---|---|
| B1 | Dữ liệu gốc tidy (Excel Table) |
| B2 | Bảng làm giàu + bảng KPI bằng SUMIFS |
| B3 | Báo cáo Pivot |
| B4 | Pipeline Power Query tự refresh |
| B5 | Star schema + KPI dictionary |
| B6 | Dashboard có target / RAG |
| B7 | Dự án BI end-to-end, làm và sửa bài tại lớp (bộ dữ liệu mới) |

- **Ảnh:** [VẼ] 5 khối mũi tên, bước "Hỏi" tô navy đậm, các bước còn lại tô nhạt (đỏ chỉ dành cho tên công cụ); bên dưới 7 viên gạch xếp chồng, B1 ở dưới cùng và tô đậm.

**Lời giảng:**
> Trước khi vào Excel, mình muốn các bạn nhìn thấy bức tranh lớn. Làm BI, dù bằng Excel, Power BI hay bất kỳ công cụ nào, luôn đi qua 5 bước: **Hỏi** câu hỏi kinh doanh gì, **Thu thập** dữ liệu từ đâu, **Làm sạch** những lỗi như trong file vừa rồi, **Phân tích** để tính toán, so sánh, và **Trình bày** thành thông điệp mà người ra quyết định hiểu được.
>
> Mình tô đậm bước đầu tiên. Người mới làm BI thường nhảy thẳng vào bước 4: mở file là kéo Pivot ngay. Nhưng câu hỏi sai hoặc mơ hồ thì phân tích đẹp đến đâu cũng vô ích. Vì vậy mỗi buổi của khóa đều mở bằng một câu hỏi kinh doanh, rồi cả buổi dùng Excel để trả lời nó.
>
> Hàng dưới là 7 buổi, mỗi buổi một viên gạch. Viên gạch hôm nay nằm dưới cùng: một file dữ liệu tidy, dạng Excel Table. **Sản phẩm hôm nay là nguyên liệu của buổi sau:** Buổi 2 tính KPI trên chính bảng đó, Buổi 3 dựng Pivot, rồi đến Power Query, mô hình dữ liệu và dashboard. Nếu file hôm nay còn dòng tổng lẫn trong dữ liệu, tổng số lượng ở Buổi 2 sẽ bị cộng gần gấp ba mà các bạn không hề biết.
>
> Nếu vì lý do gì đó bạn chưa làm xong, đầu buổi sau lớp sẽ phát **file khởi đầu**, tức là đáp án của buổi trước, để bạn theo tiếp. Không ai bị bỏ lại vì lỡ một viên gạch.

### Slide 4 · KHÁI NIỆM · Case MCI Mart & hai file của buổi · 1.5'
- **Trên slide:**
  - MCI Mart: **12 cửa hàng, 3 miền** (Bắc 4, Trung 3, Nam 5), **40 sản phẩm, 6 ngành hàng**, **1.500 khách hàng** thành viên.
  - Người dùng báo cáo: **Giám đốc bán hàng**.
  - Dữ liệu: 01/2024 – 04/2025. Các bảng: Sales · Product · Store · Customer · Target.
  - **Hai file mở trong buổi** (thư mục `Practice/`):
    - `B1_MCI_Mart_Q1_2025_Dirty.xlsx`: file bán hàng Quý 1 vừa xem. Phần 5 làm sạch thành bảng `tblSales`, nguyên liệu Buổi 2.
    - `B1_Bai_Nhanh.xlsx`: bài nhanh 5–10 phút sau mỗi phần, mỗi bài một sheet (BN1–BN5). Ô nền xanh nhạt để làm; ô nền vàng tự kiểm, hiện ✔ khi đúng.
- **Ảnh:** [VẼ] 5 hộp bảng, chưa nối quan hệ; bên phải hai biểu tượng file.

**Lời giảng:**
> Giới thiệu nhanh công ty của chúng ta. MCI Mart có 12 cửa hàng trải khắp 3 miền, từ Cầu Giấy, Hoàn Kiếm ngoài Hà Nội, qua Đà Nẵng, Huế, Nha Trang, vào tới Quận 1, Thủ Đức và Cần Thơ. Công ty bán 40 sản phẩm thuộc 6 ngành hàng. Người dùng báo cáo của chúng ta là **Giám đốc bán hàng**; mỗi buổi anh ấy hỏi một câu và chúng ta phải trả lời. Dữ liệu giả lập nhưng làm rất giống thật: có mùa Tết, có cửa hàng mới mở, có cửa hàng gặp sự cố. Các buổi sau, chính công cụ của buổi đó sẽ làm lộ ra những chuyện này.
>
> Hôm nay các bạn làm việc trên hai file, cả hai nằm trong thư mục Practice. File thứ nhất là file Dirty vừa xem: đến Phần 5, các bạn sẽ làm sạch nó thành bảng tên `tblSales`, và bảng đó là nguyên liệu của Buổi 2.
>
> File thứ hai là **B1_Bai_Nhanh**. *(→ mở `Practice/B1_Bai_Nhanh.xlsx`, sheet Huong_dan, lướt qua các tab BN1_PhimTat đến BN5_HoSoCot)* Sau mỗi phần mình giảng, các bạn có 5 đến 10 phút tự làm một bài nhanh trong file này, mỗi bài một sheet. Ô nền xanh nhạt là chỗ các bạn gõ; ô nền vàng bên cạnh tự kiểm và hiện dấu tick xanh khi đúng, nên không cần chờ mình chữa. Sheet Huong_dan đứng đầu file ghi từng bước, gõ vào ô nào, kéo tới đâu.

---

## Phần 1 — Phiên bản Excel & kiểm tra máy (10 phút · slide 5–7)

### Slide 5 · CHIA PHẦN · 0.5'
- **Trên slide:** MAGIC CODE INSTITUTE / MCI / **1. Excel dùng cho BI: phiên bản & chuẩn bị máy**

**Lời giảng:**
> Phần đầu tiên rất thực tế: đảm bảo máy của các bạn học được hết khóa này.

### Slide 6 · KHÁI NIỆM · So sánh phiên bản · 6'
- **Trên slide:**

| | Excel 2016+ (Windows) | Microsoft 365 (Windows) | Excel Online | Excel cho Mac |
|---|---|---|---|---|
| Power Query | Có | Có | Hạn chế | Có, thiếu một số connector |
| Power Pivot / Data Model | Chỉ một số bản | Có | **Không** | **Không** |
| Dynamic Arrays (FILTER, XLOOKUP…) | Không (2016/2019) | Có | Có | Có (365) |
| **Học được khóa này?** | Được nếu có Power Pivot | **Khuyến nghị** | Không (từ B4) | Không (từ B4) |

- **TIP:** Bạn dùng Mac? Nên cài máy ảo Windows (Parallels Desktop hoặc VMware Fusion) và báo giảng viên **ngay hôm nay**. **Nên có máy từ Buổi 2**; hạn chót trước Buổi 4.

**Lời giảng:**
> Có nhiều phiên bản Excel, và với người làm BI chúng khác nhau rất nhiều. Mình không so giá, vì giá thay đổi liên tục. Mình chỉ so những thứ ảnh hưởng tới khóa học.
>
> Các bạn nhìn dòng thứ hai: **Power Pivot**, hay Data Model. Đây là công cụ dựng mô hình dữ liệu. Buổi 4 chúng ta bắt đầu load dữ liệu vào Data Model, và từ Buổi 5 đến Buổi 7 mọi thứ xoay quanh nó. Nó chỉ có trên Excel cho Windows, và không phải bản Windows nào cũng có. **Excel trên Mac và Excel Online không có Power Pivot.** Microsoft ghi rõ điều này trong tài liệu của họ.
>
> *(→ hỏi lớp)* **Ai đang dùng Mac, giơ tay cho mình biết nhé?** Cảm ơn các bạn. Từ Buổi 4 các bạn bắt buộc phải có Excel chạy trên Windows. Cách mình khuyến nghị là cài phần mềm máy ảo như **Parallels Desktop hoặc VMware Fusion** để chạy Windows và Excel bản Windows ngay trên máy Mac; nếu không cài được thì các bạn chuẩn bị một laptop Windows khác để mang theo. Máy móc là phần các bạn tự chuẩn bị, lớp không có máy cho mượn. Nhưng mình khuyên đừng đợi đến Buổi 4: hãy chuẩn bị xong **trước Buổi 2**. Giao diện, phím tắt và một số menu trên Mac khác Windows. Nếu Buổi 2 và Buổi 3 các bạn đã quen với Windows, thì đến Buổi 4, khi bài khó hơn hẳn, các bạn chỉ phải tập trung vào nội dung chứ không phải vừa học Power Query vừa làm quen máy mới.
>
> Hôm nay vẫn học được trên Mac; handout có bảng phím tắt tương đương để các bạn tạm dùng.
>
> Dòng thứ ba là Dynamic Arrays, gồm các hàm mới như XLOOKUP, FILTER. Excel 2016 và 2019 không có. Nếu đang dùng bản cũ, bạn vẫn học được nhưng sẽ cần cách làm thay thế mà mình sẽ chỉ ở Buổi 2.
>
> Tóm lại: **khuyến nghị Microsoft 365 trên Windows.**

### Slide 7 · CÔNG CỤ · Xác nhận kiểm tra máy · 3.5'
Học viên đã tự làm 3 bước theo `B1_Checklist_KiemTraMay` (gửi qua nhóm chat của lớp trước khóa học). Slide này chỉ nhắc lại 3 bước và xác nhận ai chưa đạt. Ba công cụ trên một slide, ngăn bằng đường kẻ dọc:

| # | Tên (đỏ) | Mục đích | Ảnh [CHỤP] | TIP |
|---|---|---|---|---|
| 1 | **Get Data** | Có Power Query không? | Tab Data → Get Data | |
| 2 | **COM Add-ins** | Có Power Pivot không? | File → Options → Add-ins → Manage: COM Add-ins → Go → tick *Microsoft Power Pivot for Excel* | Tick xong, Ribbon có tab **Power Pivot** |
| 3 | **About Excel** | 32-bit hay 64-bit? | File → Account → About Excel | **PRO TIP:** 64-bit xử lý mô hình lớn tốt hơn |

- **Chân slide:** Checklist đã gửi trong nhóm chat trước buổi học. Chưa đạt hoặc chưa làm được: báo trợ giảng ngay.

**Lời giảng:**
> Trước buổi học, các bạn đã nhận checklist kiểm tra máy trong nhóm chat của lớp. Đây là 3 bước trong checklist: **Get Data** để biết máy có Power Query, **COM Add-ins** để bật Power Pivot, và **About Excel** để xem máy là bản 32-bit hay 64-bit.
>
> *(→ hỏi lớp)* **Bạn nào đã làm đủ 3 bước và thấy tab Power Pivot trên Ribbon, giơ tay giúp mình.** Cảm ơn các bạn. **Còn bạn nào chưa làm kịp, hoặc có bước không đạt?** Cứ giơ tay, trợ giảng sẽ tới làm cùng bạn ngay.
>
> *(→ trợ giảng đi vòng; bạn chưa làm thì làm bước 2 cùng trợ giảng. Giảng viên không chờ, chuyển sang Phần 2)*
>
> Bạn nào **không thấy** dòng Power Pivot trong danh sách thì đừng lo. Thường là do phiên bản Office không kèm Power Pivot. Các bạn chuẩn bị phương án máy (máy ảo Windows hoặc một laptop Windows khác) trước Buổi 2; cần hỏi thêm thì nhắn trợ giảng trong nhóm chat của lớp.
>
> Các bạn để ý: kiểm tra máy trước khi học chính là **đối soát**, tức là kiểm tra trước chứ không giả định. Trong BI, giả định "chắc là đúng" là nguồn gốc của rất nhiều sai sót. Đây là thói quen đầu tiên mình muốn các bạn mang theo.

---

## Phần 2 — Giao diện rút gọn (10 phút · slide 8–10)

### Slide 8 · CHIA PHẦN · 0.5'
- **Trên slide:** MCI / **2. Giao diện Excel: những gì người làm BI dùng hằng ngày**

**Lời giảng:**
> Máy đã sẵn sàng, giờ mình nhìn vào màn hình. Phần này nhiều bạn đã biết rồi; mình đi nhanh và chỉ dừng ở những chỗ người làm BI dùng nhiều nhất.

### Slide 9 · CÔNG CỤ · Giao diện chính · 5'
- **Trên slide:** ảnh giao diện có 7 chú thích:
  - ① Ribbon
  - ② Name Box
  - ③ Formula Bar
  - ④ Ô / Dòng / Cột
  - ⑤ Sheet tabs
  - ⑥ **Status Bar**
  - ⑦ Workbook = file, Sheet = trang tính
- **Ảnh:** [CHỤP] Excel 365 mở file Answer, chọn cột Revenue; Status Bar hiện Sum = 941.454.000.
- **TIP:** Chọn một cột số, **Status Bar hiện ngay Sum / Average / Count**. Đây là cách đối soát nhanh nhất trong Excel.

**Lời giảng:**
> Mình đi nhanh qua màn hình chính. **Số 1** là Ribbon, dải lệnh phía trên. **Số 2** là Name Box: nó cho biết bạn đang đứng ở ô nào, và bạn có thể gõ địa chỉ vào đó để nhảy tới. Thử gõ A5000 rồi Enter xem. **Số 3** là Formula Bar: ô đang chứa công thức gì sẽ hiện ở đây. **Số 4** là lưới ô, dòng, cột. **Số 5** là các tab sheet ở dưới cùng.
>
> Giờ mình muốn các bạn dừng lại ở **số 6: Status Bar**, dải nhỏ ở đáy màn hình mà ít ai để ý. Bôi đen một cột số bất kỳ, Status Bar hiện ngay tổng, trung bình và số ô được đếm, không cần viết công thức nào.
>
> *(→ demo: mở `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx`, sheet Sales, chọn cột Revenue; Status Bar hiện Sum 941.454.000)* File mình đang mở là **file đáp án** của buổi hôm nay, tức là file Dirty sau khi đã làm sạch. Mình mượn nó để demo; cuối buổi các bạn tự làm ra một file giống thế.
>
> Vì sao mình nhấn mạnh Status Bar? Vì mỗi lần dựng xong một báo cáo, các bạn sẽ bôi đen dữ liệu gốc, nhìn Status Bar và so với tổng trên báo cáo. Khớp thì yên tâm; lệch là có vấn đề. Lát nữa, bài nhanh đầu tiên dùng đúng thao tác này.
>
> Cuối cùng, **số 7:** Workbook là cả file, còn Sheet là từng trang tính bên trong. Hai từ này sẽ xuất hiện liên tục.

### Slide 10 · KHÁI NIỆM · 8 tab Ribbon: tab nào dùng ở buổi nào · 4.5'
- **Trên slide:**

| Tab | Dùng ở |
|---|---|
| Home | Mọi buổi |
| Insert | B1 (Table), B3 (Pivot), B6 (Chart) |
| Page Layout | B6 |
| Formulas | B1 (Auditing), B2 |
| Data | B1 (Filter, Validation), B3 (Refresh All), B4 (Get Data) |
| Review | B6 (Protect Sheet) |
| View | B1 (Freeze Panes), B6 (ẩn gridline) |
| Power Pivot | B5–B6 (bật ở B1, dùng từ B5) |

- **Ảnh:** [CHỤP] dải Ribbon, mỗi tab đóng khung và đánh số.

**Lời giảng:**
> Excel có hàng trăm nút lệnh. Mình sẽ **không** đi qua từng nút, vì tour chi tiết từng tab đã có trong handout, các bạn đọc ở nhà. Hôm nay các bạn chỉ cần nhớ một quy tắc: **"cần làm việc X thì vào tab Y."**
>
> Muốn định dạng, tô màu: tab **Home**. Muốn tạo bảng, Pivot, biểu đồ: tab **Insert**. Muốn viết hàm hay dò lỗi công thức: tab **Formulas**. Muốn lấy dữ liệu, lọc, kiểm soát nhập liệu: tab **Data**. Muốn khóa file trước khi gửi sếp: tab **Review**. Muốn cố định dòng tiêu đề: tab **View**.
>
> Cột bên phải cho biết mỗi tab được dùng nhiều ở buổi nào. Ví dụ tab Data: hôm nay dùng cho Filter và Data Validation, đến Buổi 4 thì nó trở thành "cửa chính" của Power Query.
>
> **[có thể rút gọn]** *(→ hỏi nhanh)* **Muốn tìm nút Freeze Panes, bạn vào tab nào?** Đúng rồi, View.

---

## Phần 3 — Phím tắt năng suất (15 phút · slide 11–15)

### Slide 11 · CHIA PHẦN · 0.5'
- **Trên slide:** MCI / **3. Phím tắt: làm việc với dữ liệu lớn không cần chuột**

**Lời giảng:**
> Các bạn đã biết mỗi lệnh nằm ở đâu; giờ mình học cách đi tới đó không cần chuột. File quý 1 của chúng ta có hơn 6.000 dòng, cả năm sẽ là hơn 20.000 dòng. Kéo chuột qua từng đó dòng là không khả thi. Cuối phần có bài nhanh BN1 để các bạn luyện ngay.

### Slide 12 · CÔNG CỤ · Ctrl Shortcuts · 3.5'

| Tên (đỏ) | Mục đích |
|---|---|
| **Ctrl + Arrow** | Nhảy tới ô cuối vùng dữ liệu theo hướng mũi tên |
| **Ctrl + Shift + Arrow** | Chọn tới ô cuối vùng dữ liệu |
| **Ctrl + Home / End** | Về ô đầu / ô cuối có dữ liệu |

- **Ảnh:** [PDF p11] bố cục; [CHỤP] file Dirty: đứng ở dòng dữ liệu đầu tiên, nhấn Ctrl + ↓ và dừng ngay trước dòng trống giữa khối Miền Trung.
- **TIP:** Ctrl + PgUp / PgDn để chuyển sheet.

**Lời giảng:**
> Phím tắt quan trọng nhất với dữ liệu lớn là **Ctrl + mũi tên**. Các bạn mở file `B1_MCI_Mart_Q1_2025_Dirty.xlsx` *(→ `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx`)*, đứng ở ô B6 (dòng dữ liệu đầu tiên) rồi nhấn **Ctrl + mũi tên xuống**.
>
> *(→ chờ lớp làm)*
>
> Bạn nào thấy con trỏ dừng lại **giữa chừng** chứ không xuống tới cuối file? Dừng ở khoảng dòng 2.700 phải không? Nhìn kỹ xem, ngay bên dưới là gì? **Một dòng trống.**
>
> Đây là điều mình muốn các bạn nhớ: Ctrl + mũi tên không chỉ để di chuyển nhanh, nó còn là **công cụ phát hiện lỗi**. Dữ liệu sạch thì Ctrl + ↓ chạy một mạch xuống dòng cuối. Nếu nó dừng giữa chừng, dữ liệu có lỗ hổng. Mình ghi lỗi này lên bảng; các bạn sẽ sửa nó ở bài nhanh BN6 trong Phần 5.
>
> Thêm **Shift** thành **Ctrl + Shift + ↓** thì Excel bôi đen từ ô hiện tại xuống cuối vùng. **Ctrl + Home** đưa bạn về ô A1, còn **Ctrl + End** đưa tới ô cuối cùng có dữ liệu.

### Slide 13 · CÔNG CỤ · Fn Shortcuts · 3'

| Tên (đỏ) | Mục đích |
|---|---|
| **F2** | Sửa ô đang chọn; tô màu các ô công thức tham chiếu |
| **F4** | Khi đang sửa công thức: đổi A1 → $A$1 → A$1 → $A1. Khi không sửa: lặp lại thao tác cuối |
| **F9** | Tính giá trị phần công thức đang bôi đen |

- **Ảnh:** [PDF p12]; [CHỤP] ô công thức đang F2, vùng tham chiếu có màu; [VẼ] vòng 4 trạng thái của F4.
- **TIP:** Dùng F9 trên Formula Bar xong, nhấn **Esc** để không ghi đè công thức.

**Lời giảng:**
> Ba phím chức năng người làm BI dùng nhiều nhất.
>
> **F2** để sửa ô. Điều hay hơn là khi bạn F2 vào một ô công thức, Excel **tô màu** các ô mà công thức đang dùng. Đây là cách nhanh nhất để trả lời câu hỏi "công thức này đang lấy số ở đâu?".
>
> **F4** là phím mình sẽ dùng rất nhiều ngay trong Phần 4. Khi đang sửa công thức, mỗi lần nhấn F4 là tham chiếu đổi dạng: A1, rồi đô-la A đô-la 1, rồi A đô-la 1, rồi đô-la A 1, rồi quay về A1. Tạm thời các bạn chỉ cần nhớ phím này; ý nghĩa của dấu đô-la mình giải thích ngay sau giờ nghỉ.
>
> **F9** là mẹo cho người thích "mổ xẻ" công thức: bôi đen một phần công thức trên Formula Bar, nhấn F9, Excel cho bạn biết phần đó bằng bao nhiêu. Nhớ nhấn **Esc** để thoát; nếu lỡ nhấn Enter, phần đó bị thay bằng con số cứng.

### Slide 14 · CÔNG CỤ · Alt Key Tips & Quick Access Toolbar · 3'

| Tên (đỏ) | Mục đích |
|---|---|
| **Alt Key Tips** | Nhấn rồi thả Alt, Ribbon hiện chữ cái; gõ lần lượt để đi sâu vào menu |
| **Quick Access Toolbar** | Ghim lệnh hay dùng lên thanh trên cùng |

- **Ảnh:** [PDF p14]; [CHỤP] Ribbon hiện Key Tips; [CHỤP] QAT có nút Refresh All.
- **PRO TIP:** 3 tổ hợp đáng nhớ nhất:
  - **Alt H V V:** dán giá trị (Paste Values)
  - **Alt A T:** bật/tắt Filter
  - **Alt M V:** Evaluate Formula

**Lời giảng:**
> Các bạn thử nhấn phím **Alt** rồi **thả ra**, đừng giữ. Thấy các chữ cái nhỏ hiện trên Ribbon chưa? Đó là Key Tips: mỗi chữ cái đưa bạn vào một tab, gõ tiếp thì vào sâu hơn.
>
> Không ai thuộc hết. Mình chỉ đề nghị ba tổ hợp. **Alt, H, V, V** để dán giá trị: bạn sẽ dùng nó mỗi khi muốn "đóng băng" kết quả công thức thành số. **Alt, A, T** để bật tắt bộ lọc; bài nhanh ngay sau đây dùng nó. **Alt, M, V** để mở Evaluate Formula, công cụ các bạn gặp ở Phần 4.
>
> Còn **Quick Access Toolbar** là thanh nhỏ trên cùng. Bạn chuột phải vào bất kỳ nút nào và chọn "Add to Quick Access Toolbar" là ghim được. Mình khuyên ghim ngay nút **Refresh All**, vì từ Buổi 3 các bạn sẽ bấm nó liên tục.
>
> Lời khuyên của mình: mỗi buổi chọn **một** phím tắt và ép mình dùng nó đến khi thành phản xạ.

### Slide 15 · THỰC HÀNH · BN1 Đi nhanh trong 6.187 dòng · 5'
- **Trên slide:** THỰC HÀNH BN1 / Đi nhanh trong 6.187 dòng / (5 phút). File `Practice/B1_Bai_Nhanh.xlsx`, sheet `BN1_PhimTat`. Không dùng chuột, ghi số vào cột M:
  1. Bấm A1 → Ctrl + ↓. Đọc số dòng ở Name Box, ghi vào M2.
  2. Bấm B2 → Ctrl + Shift + ↓. Đọc Count trên Status Bar, ghi vào M3.
  3. Bấm I2 → Ctrl + Shift + ↓. Đọc Sum, ghi vào M4. Ctrl + Home để về A1.
  4. Alt, A, T bật Filter → lọc Store_Code = ST07 → đọc số bản ghi ở góc trái Status Bar, ghi vào M5. Alt, A, T lần nữa để tắt.
- **Tự kiểm:** N2:N5 hiện ✔.

**Lời giảng (giao bài):**
> Giờ đến bài nhanh đầu tiên. *(→ mở `Practice/B1_Bai_Nhanh.xlsx`, sheet BN1_PhimTat)* Sheet này chứa 6.187 dòng bán hàng Quý 1 **đã làm sạch**, tức là hình dạng mà file Dirty sẽ có sau khi các bạn sửa xong ở Phần 5. Bốn câu hỏi nằm ở cột L, các bạn ghi số vào cột M, cột N tự hiện tick xanh khi đúng. Không chuột, chỉ phím tắt. 5 phút.
>
> Để ý câu 1: trên file sạch, Ctrl + ↓ chạy một mạch xuống dòng cuối, khác hẳn file Dirty lúc nãy dừng ở dòng trống. Câu 2: bấm ô B2 chứ đừng bấm chữ B trên đầu cột; bấm cả cột thì Excel đếm luôn ô tiêu đề và ra 6.188.

**Ghi chú giảng viên:**
- Đáp án: M2 = 6188 · M3 = 6.187 · M4 = 10.990 · M5 = 309.
- Lỗi hay gặp: chọn cả cột nên Count ra 6.188; ở câu 3 đọc Count thay vì Sum; quên tắt Filter nên Ctrl + ↓ ở câu sau nhảy sai.
- Ai xong sớm: thử Ctrl + End, Ctrl + PgDn trên cùng sheet.

---

### Slide 16 · NGHỈ · 10'
- **Trên slide:** Nghỉ 10 phút. Trước khi quay lại: mở sẵn `Practice/B1_Bai_Nhanh.xlsx`, sheet `BN2_CongThuc`.

**Lời giảng:**
> Mình nghỉ 10 phút. Ai chưa xong BN1 thì làm nốt trong giờ nghỉ. Khi quay lại, các bạn mở sẵn file Bai_Nhanh ở sheet BN2 nhé. Phần tiếp theo là phần quan trọng nhất hôm nay.
>
> *(→ trong giờ nghỉ: trợ giảng hỗ trợ tiếp các bạn chưa bật được Power Pivot)*

---

## Phần 4 — Công thức: cú pháp, tham chiếu, lỗi, kiểm tra (42 phút · slide 17–26)

### Slide 17 · CHIA PHẦN · 0.5'
- **Trên slide:** MCI / **4. Công thức: viết đúng, sao chép đúng, tìm lỗi nhanh**

**Lời giảng:**
> Phần 3 cho các bạn đôi tay đi nhanh trên 6.000 dòng; Phần 4 dùng nó để viết công thức. Có ba ý: viết công thức đúng cú pháp, sao chép công thức mà không bị sai, và khi có lỗi thì tìm ra nguyên nhân thay vì đoán. Mỗi ý có một bài nhanh: BN2, BN3, BN4.

### Slide 18 · KHÁI NIỆM · Formula Syntax · 4'
- **Trên slide:** `= MATCH(lookup_value, lookup_array, [match_type])`, có 4 chú thích:
  - ① luôn bắt đầu bằng `=`
  - ② tên hàm (khoảng 500 hàm, không phân biệt hoa thường)
  - ③ đối số trong ngoặc tròn, ngăn bằng **dấu phẩy hoặc chấm phẩy tùy cài đặt vùng**
  - ④ đối số trong `[ ]` là tùy chọn
- **Ảnh:** [PDF p5]; [CHỤP] ScreenTip khi gõ `=XLOOKUP(`.
- **PRO TIP:** Đọc ScreenTip khi gõ hàm; nó hướng dẫn từng đối số.

**Lời giảng:**
> Mọi công thức trong Excel đều có cùng một khung. Luôn bắt đầu bằng **dấu bằng**. Tiếp theo là **tên hàm**; Excel có khoảng 500 hàm và gõ hoa hay thường đều được. Sau đó là **các đối số** trong ngoặc tròn. Đối số nào nằm trong **ngoặc vuông** là không bắt buộc.
>
> Giờ đến một chi tiết mà người Việt hay vấp. *(→ hỏi lớp)* **Các bạn thử gõ `=SUM(1,2)` rồi Enter xem máy báo gì?**
>
> *(→ chờ)*
>
> Có máy ra 3, có máy báo lỗi, đúng không? Máy cài vùng Việt Nam dùng **dấu chấm phẩy** để ngăn đối số, máy cài vùng Mỹ dùng **dấu phẩy**. Tài liệu tiếng Anh, kể cả slide khóa này, viết theo dấu phẩy. Máy bạn dùng chấm phẩy thì khi chép công thức cứ đổi dấu, không có gì sai.
>
> Mẹo cuối: khi gõ tên hàm và mở ngoặc, Excel hiện một **dòng gợi ý** ngay bên dưới. Đối số đang in đậm là đối số bạn đang nhập. Hãy tập đọc dòng gợi ý này; nó là người hướng dẫn miễn phí tốt nhất.

### Slide 19 · THỰC HÀNH · BN2 Công thức đầu tiên: doanh thu so với target · 5'
- **Trên slide:** THỰC HÀNH BN2 / Công thức đầu tiên / (5 phút). File `Practice/B1_Bai_Nhanh.xlsx`, sheet `BN2_CongThuc`:
  1. Ô D5, gõ rồi kéo xuống D8:
     - **Chênh lệch** `=B5-C5`
  2. Ô E5, gõ rồi kéo xuống E8:
     - **% đạt** `=B5/C5`
- **Tự kiểm:** cột G hiện ✔ cả 4 dòng. % đạt: T1 120,6% · T2 82,5% · T3 94,6% · Quý 1 100,6%.

**Lời giảng (giao bài):**
> *(→ mở `Practice/B1_Bai_Nhanh.xlsx`, sheet BN2_CongThuc)* Công thức đầu tiên của khóa, chưa cần hàm nào: chỉ dấu bằng, địa chỉ ô và phép tính. Cột B là doanh thu từng tháng Quý 1, cộng từ chính dữ liệu bán hàng đã làm sạch mà các bạn vừa đi qua ở BN1; ở BN6 các bạn sẽ tự làm sạch dữ liệu này và đặt tên bảng là `tblSales`. Cột C là target của cả công ty, cộng 12 cửa hàng từ bảng Target giới thiệu ở slide 4. Gõ chênh lệch và % đạt ở dòng tháng 1, rồi kéo xuống tới dòng Quý 1. 5 phút.
>
> *(→ sau 4 phút)* Nhìn cột % đạt: tháng 1 vượt target, tháng 2 hụt khá sâu. Vì sao lại thế, mình để dành; vài buổi nữa dữ liệu sẽ tự trả lời.
>
> Một câu hỏi nhỏ: dòng Quý 1 ra 100,6%. **Có phải trung bình cộng của ba tháng không?** Không. Nó là tổng doanh thu chia tổng target. Lấy trung bình ba con số phần trăm sẽ ra khoảng 99,3%, lệch đi. Tỷ lệ của cả kỳ luôn tính bằng tổng chia tổng.

**Ghi chú giảng viên:**
- B5:C7 là số gõ sẵn (tính từ dataset bằng script); B8, C8 là SUM có sẵn. Bài không có dấu phân cách đối số nên máy dùng chấm phẩy không bị ảnh hưởng.
- Lỗi hay gặp: E5 gõ `=D5/C5` (chia chênh lệch cho target); quên định dạng % nên E5 hiện 1,206.

### Slide 20 · CÔNG CỤ · Reference Types · 9.5'
- **Trên slide:** 4 ô minh họa:
  - Relative `A1`
  - Fixed row `A$1`
  - Fixed column `$A1`
  - Fixed both `$A$1`

  Mũi tên cho thấy tham chiếu thay đổi thế nào khi kéo công thức.
- **Ảnh:** [PDF p6]; [CHỤP] cột **% đóng góp**: phiên bản sai (không có `$`) và phiên bản đúng (có `$`).
- **PRO TIP:** Vững 4 kiểu tham chiếu là việc đầu tiên cần làm để viết công thức không lỗi.

**Lời giảng:**
> Ở BN2 các bạn kéo công thức xuống và mọi thứ đều trôi theo đúng ý. Không phải lúc nào cũng may như vậy. Đây là slide quan trọng nhất của Phần 4. Mình sẽ không giải thích lý thuyết trước; các bạn làm cùng mình trước đã.
>
> *(→ demo: mở `Demo/B1_Demo_PctShare.xlsx`, sheet Demo_PctShare (các bước ở sheet Huong_dan): 3 dòng doanh thu theo miền Bắc 323.978.000, Trung 189.813.000, Nam 427.663.000, ô tổng 941.454.000 ở B5)*
>
> Câu hỏi của Giám đốc: **"Mỗi miền đóng góp bao nhiêu phần trăm doanh thu?"** Dễ thôi: doanh thu miền chia cho tổng. Ở dòng Bắc, mình lấy ô Bắc chia ô tổng, Enter: ra 34,4%. Giờ mình kéo công thức xuống cho Trung và Nam.
>
> *(→ cột C: gõ =B2/B5 ở C2, kéo xuống C4; Trung và Nam ra #DIV/0!)*
>
> Ơ, Trung ra lỗi chia cho 0. **Tại sao?** Các bạn bấm vào ô đó và nhấn F2.
>
> *(→ chờ lớp nhìn)*
>
> Thấy chưa: tử số đúng là ô Trung, nhưng mẫu số đã **trôi xuống** một ô, trỏ vào ô trống bên dưới ô tổng. Khi kéo công thức, Excel mặc định dịch **mọi** tham chiếu theo. Kiểu tham chiếu mặc định này gọi là **tương đối**. Với tử số thì dịch là đúng, vì mỗi dòng một miền. Nhưng mẫu số phải **đứng yên** ở ô tổng.
>
> Cách sửa: quay lại công thức đầu tiên, đặt con trỏ vào ô tổng trong công thức và nhấn **F4**. Ô tổng giờ có đô-la ở cả cột và dòng, tức là **khóa cứng**. Kéo lại xuống: Bắc 34,4%, Trung 20,2%, Nam 45,4%, cộng lại 100%.
>
> Bốn kiểu trên slide chỉ là bốn cách khóa: **không khóa gì**, **khóa dòng**, **khóa cột**, **khóa cả hai**. Dấu đô-la đứng trước phần nào thì phần đó bị khóa. Bài nhanh tiếp theo cần cả ba kiểu khóa trong cùng một công thức.
>
> Vì sao mình gọi đây là "mẹo số 1"? Buổi sau các bạn sẽ viết SUMIFS và XLOOKUP: gần như mọi công thức đều có một vùng cần khóa. **Không vững dấu đô-la hôm nay thì Buổi 2 sẽ rất vất vả.**

### Slide 21 · THỰC HÀNH · BN3 Một công thức cho cả bảng · 7'
- **Trên slide:** THỰC HÀNH BN3 / Dự phóng doanh thu 3 miền × 6 tháng / (7 phút). File `Practice/B1_Bai_Nhanh.xlsx`, sheet `BN3_ThamChieu`:
  1. Ô D5, gõ (dùng F4 để đặt `$`):
     - **T4, Bắc** `=$C5*(1+$B5)^D$3`
  2. Kéo D5 sang I5, rồi kéo cả D5:I5 xuống dòng 7.
  3. Bấm I7, nhấn F2: xem ba vùng màu.
- **Tự kiểm:** C11 và C12 hiện ✔. I7 = 163.780.363.

**Lời giảng (giao bài):**
> *(→ mở `Practice/B1_Bai_Nhanh.xlsx`, sheet BN3_ThamChieu)* Giám đốc hỏi: nếu mỗi miền giữ đà tăng hiện tại thì từ tháng 4 đến tháng 9 doanh thu mỗi miền khoảng bao nhiêu? Cột C là doanh thu thật tháng 3 của từng miền: Bắc 90.210.000, Trung 49.960.000, Nam 129.438.000. Cột B là tốc độ tăng mỗi tháng mình giả định: Bắc 3%, Trung 2%, Nam 4%. Dòng 3 là số tháng tính từ tháng 3, từ 1 đến 6.
>
> Công thức ở D5 đọc là: doanh thu tháng 3, nhân với một cộng tốc độ tăng, lũy thừa số tháng. Dấu mũ là phép lũy thừa. Yêu cầu của bài: **chỉ gõ một công thức ở D5**, kéo ra đủ 18 ô mà không sửa thêm gì.
>
> Muốn vậy, mỗi tham chiếu phải khóa đúng chỗ. Doanh thu tháng 3 luôn nằm ở cột C, nên khóa cột: đô-la C 5. Tốc độ tăng luôn ở cột B: đô-la B 5. Số tháng luôn ở dòng 3, nên khóa dòng: D đô-la 3. Dùng F4 để chuyển kiểu, đừng gõ tay dấu đô-la. 7 phút.
>
> *(→ sau 5 phút)* Bấm ô I7, nhấn F2. Ba khung màu phải nằm đúng ở ô C7, ô B7 và ô I3. Khung nào trôi sang chỗ khác là tham chiếu đó đang khóa sai.

**Ghi chú giảng viên:**
- Tổng D5:I7 = 1.815.378.952 (ô C11 kiểm); I7 = 163.780.363 (ô C12 kiểm).
- Lỗi hay gặp: khóa cả hai `$C$5`, kéo xuống thì Trung, Nam vẫn dùng doanh thu Bắc, không báo lỗi; quên khóa dòng 3 nên kéo xuống số mũ trôi sang ô trống.

### Slide 22 · KHÁI NIỆM · Common Errors · 3'
- **Trên slide:**

| Lỗi | Nghĩa | Cách sửa |
|---|---|---|
| `######` | Cột quá hẹp | Kéo hoặc double-click mép cột |
| `#NAME?` | Excel không nhận ra tên trong công thức | Kiểm tra chính tả tên hàm, dấu ngoặc kép |
| `#VALUE!` | Sai kiểu đối số | Kiểm tra phép tính trên text / số dạng text |
| `#DIV/0!` | Chia cho 0 hoặc ô trống | Kiểm tra mẫu số; IF / IFERROR |
| `#REF!` | Tham chiếu tới ô đã bị xóa | Không xóa ô đang được tham chiếu |
| `#N/A` | Không tìm thấy giá trị | Kiểm tra giá trị tra cứu có tồn tại |

**Lời giảng:**
> Viết công thức xong thì sớm muộn cũng gặp lỗi. Sáu lỗi này các bạn sẽ gặp suốt khóa học. Mình đi nhanh.
>
> **Dấu thăng liên tiếp** không phải lỗi thật; cột quá hẹp thôi, double-click vào mép cột là xong. **#NAME?** nghĩa là Excel không hiểu bạn viết gì, thường là gõ sai tên hàm. **#VALUE!** là sai kiểu dữ liệu, ví dụ đem một ô chữ nhân với số. Lỗi này hay gặp khi **số bị lưu dạng chữ**; file Dirty có 15 ô như vậy, lát nữa ở BN5 các bạn sẽ tự đếm ra. **#DIV/0!** chính là lỗi vừa rồi. **#REF!** xuất hiện khi bạn xóa một ô đang được công thức khác dùng. **#N/A** là "không tìm thấy", các bạn sẽ gặp nó rất nhiều khi học XLOOKUP ở buổi sau.
>
> Mình muốn các bạn đổi cách nhìn: **lỗi không phải kẻ thù, lỗi là tín hiệu.** Một ô báo lỗi đang cố nói với bạn rằng dữ liệu hoặc logic có vấn đề. Điều đáng sợ hơn nhiều là những con số **sai mà không báo lỗi**. Bài nhanh BN4 có đủ cả hai loại.

### Slide 23 · CÔNG CỤ · Auditing Tools (1) · 2.5'

| Tên (đỏ) | Mục đích |
|---|---|
| **Trace Precedents** | Mũi tên từ các ô *ảnh hưởng tới* ô đang chọn |
| **Trace Dependents** | Mũi tên tới các ô *bị ảnh hưởng bởi* ô đang chọn |
| **Show Formulas** | Hiện toàn bộ công thức thay cho kết quả (Ctrl + `) |

- **Ảnh:** [PDF p8]; [CHỤP] trên bảng % đóng góp.
- **TIP:** Ctrl + G → Special → Formulas để chọn mọi ô chứa công thức.

**Lời giảng:**
> *(→ demo trên `Demo/B1_Demo_PctShare.xlsx`, sheet Demo_PctShare: D2 → Trace Precedents; B5 → Trace Dependents)* Khi một file có hàng trăm công thức, làm sao biết ô nào phụ thuộc vào ô nào? Vào tab **Formulas**, nhóm **Formula Auditing**.
>
> Chọn ô % của miền Bắc, bấm **Trace Precedents**: mũi tên xanh chỉ từ các ô "nuôi" nó, là ô doanh thu Bắc và ô tổng. Ngược lại, chọn ô tổng rồi bấm **Trace Dependents**: mũi tên chỉ tới mọi ô phần trăm đang dùng ô tổng, tức là nếu ô tổng sai thì tất cả các ô này sai theo.
>
> **Show Formulas**, hay Ctrl + dấu huyền (phím cạnh số 1), cho hiện toàn bộ công thức thay vì kết quả. Rất tiện khi nhận một file lạ và muốn biết ô nào là số gõ tay, ô nào là công thức.

### Slide 24 · CÔNG CỤ · Auditing Tools (2) · 2.5'

| Tên (đỏ) | Mục đích |
|---|---|
| **Evaluate Formula** | Chạy công thức từng bước |
| **Error Checking** | Quét sheet tìm lỗi |
| **Watch Window** | Theo dõi giá trị các ô quan trọng khi đang làm ở chỗ khác |

- **Ảnh:** [PDF p9], [PDF p10]; [CHỤP] Watch Window chứa ô Tổng doanh thu.
- **PRO TIP:** Evaluate Formula là công cụ số 1 để hiểu một công thức lạ.

**Lời giảng:**
> *(→ demo trên `Demo/B1_Demo_PctShare.xlsx`, sheet Demo_PctShare: Evaluate Formula ở ô E2; Watch Window thêm ô B5)* Ba công cụ nữa. **Evaluate Formula** cho bạn chạy công thức từng bước một, giống xem phim quay chậm. Với công thức dài lồng nhiều hàm, đây là cách nhanh nhất để biết nó hỏng ở đâu.
>
> **Error Checking** quét cả sheet và dẫn bạn tới từng ô lỗi. Ngay bài nhanh sau, các bạn dùng nó để đi qua từng ô lỗi của một bảng dự toán.
>
> Còn **Watch Window** thì mình dùng gần như mọi lần làm BI. Bạn đặt ô **Tổng doanh thu** vào cửa sổ này. Sau đó dù bạn đang sửa dữ liệu ở đâu, cửa sổ vẫn hiện con số tổng. Xóa nhầm một dòng là thấy tổng nhảy ngay. Ở bài nhanh BN7, các bạn sẽ đặt ô tổng doanh thu của chính file mình vào Watch Window, rồi nhìn nó thay đổi khi sửa lỗi ở BN8.

### Slide 25 · THỰC HÀNH · BN4 Sửa báo cáo hỏng · 7'
- **Trên slide:** THỰC HÀNH BN4 / Sửa báo cáo hỏng: dự toán mở cửa hàng mới / (7 phút). File `Practice/B1_Bai_Nhanh.xlsx`, sheet `BN4_SuaLoi`:
  1. Formulas → Error Checking; ở từng ô lỗi trong B13:B18, dùng Trace Precedents hoặc Evaluate Formula tìm nguyên nhân.
  2. Sửa nguyên nhân cho hết lỗi ở B13:B18 và cột E (sửa công thức, không gõ số đè lên ô công thức). Gợi ý: sheet `Huong_dan`, bước 4.2.
  3. Lỗi không báo: bấm E6 → Trace Precedents. Công thức đang cộng ô nào? Sửa E5 rồi kéo xuống E15.
- **Tự kiểm:** H4, H5, H6 hiện ✔.

**Lời giảng (giao bài):**
> *(→ mở `Practice/B1_Bai_Nhanh.xlsx`, sheet BN4_SuaLoi)* Đây là bảng dự toán mở một cửa hàng MCI Mart mới mà một đồng nghiệp gửi sang: bên trái là giả định, bên dưới là kết quả, bên phải là lợi nhuận ròng cộng dồn 12 tháng. Doanh thu dự kiến lấy bằng doanh thu bình quân mỗi tháng của cửa hàng ST01 trong Quý 1; các chi phí là giả định. File đang hỏng ở nhiều chỗ.
>
> Việc của các bạn: dùng đúng bộ công cụ vừa học, Error Checking, Trace Precedents, Evaluate Formula, tìm **nguyên nhân** của từng ô lỗi rồi sửa. Đừng gõ đè con số cho hết lỗi. Ba ô tự kiểm ở cột H chuyển sang tick xanh khi xong. 7 phút.
>
> *(→ sau 5 phút, chữa nhanh)* Ô B13 báo #REF! vì nó từng trỏ tới một ô đã bị xóa; sửa lại thành B4 nhân B5. Ô B14 báo #VALUE! nhưng lỗi không nằm ở B14: Trace Precedents chỉ về ô B7, nơi lương bị gõ thành chữ "4.000.000đ"; gõ lại số 4000000 là B14 hết lỗi. Ô B15 báo #NAME? vì công thức cộng một cái tên là DienNuoc, mà file chưa hề đặt tên này; thay DienNuoc bằng ô B8 là xong. Ô B18 báo #DIV/0! vì đang chia cho ô B19 trống; số tháng hoàn vốn phải là vốn đầu tư ở ô B11 chia lợi nhuận ròng ở ô B17. Cột E hiện dấu thăng chỉ vì cột hẹp.
>
> Còn một lỗi **không báo gì**. Bấm ô E6, Trace Precedents: mũi tên chỉ về ô B18, tức là số tháng hoàn vốn, chứ không phải lợi nhuận ròng. Lý do: ô E5 viết E4 cộng B17 mà quên khóa, kéo xuống thì B17 trôi thành B18, B19. Sửa E5 thành E4 cộng đô-la B đô-la 17, kéo lại xuống E15. Kết quả: lợi nhuận ròng khoảng 5,6 triệu mỗi tháng, hoàn vốn sau 8,9 tháng. Ô lỗi thì Excel báo cho bạn; ô sai mà không lỗi thì chỉ thói quen kiểm tra mới bắt được.

**Ghi chú giảng viên:**
- Cách sửa: B13 `=B4*B5` · B7 gõ số 4000000 · B15 `=SUM(B13,B14,B8)` · B18 `=B11/B17` · nới cột E · E5 `=E4+$B$17`, kéo xuống E15.
- Sau khi sửa: lợi nhuận ròng 5.594.676/tháng (ô B17), hoàn vốn 8,9 tháng (ô B18); doanh thu dự kiến 37.411.333/tháng, biên lợi nhuận gộp 34,2%.
- Lỗi hay gặp: gõ đè số vào B14 cho hết #VALUE! (ô H4 vẫn ✔ nhưng B14 mất công thức; hỏi lại học viên); sửa E5 mà không kéo lại xuống E15 (ô H5 còn ✘).

### Slide 26 · KHÁI NIỆM · Chốt Phần 4 · 1'
- **Trên slide:**
  - `$` quyết định công thức có tái sử dụng được không.
  - Lỗi là tín hiệu.
  - Auditing giúp tìm nguyên nhân thay vì đoán.

**Lời giảng:**
> Chốt lại Phần 4 bằng ba câu: **Dấu đô-la** quyết định công thức có sao chép được hay không. **Lỗi là tín hiệu**, đừng vội giấu nó đi. Và khi có vấn đề, **dùng Auditing để tìm nguyên nhân** thay vì ngồi đoán.
>
> Phần 5 mang cả ba thứ này quay lại file Dirty đầu buổi.

---

## Phần 5 — Dữ liệu có cấu trúc: hồ sơ cột, Tidy data & Excel Table (29 phút · slide 27–32)

### Slide 27 · CHIA PHẦN · 0.5'
- **Trên slide:** MCI / **5. Dữ liệu "sạch về cấu trúc": nền móng của mọi phân tích**

**Lời giảng:**
> Giờ mình quay lại câu hỏi đầu buổi: làm sao biết file này dùng được? Việc đầu tiên không phải là sửa, mà là **đếm**.

### Slide 28 · THỰC HÀNH · BN5 Hồ sơ chất lượng cột · 5'
- **Trên slide:** THỰC HÀNH BN5 / Hồ sơ chất lượng cột / (5 phút). File `Practice/B1_Bai_Nhanh.xlsx`, sheet `BN5_HoSoCot` (cột A, B chép nguyên Order_Date, Quantity của file Dirty):
  1. Cột E (Order_Date), từ E5 xuống E8, gõ lần lượt:
     - **Số ô** `=ROWS(A5:A6196)`
     - **Có dữ liệu** `=COUNTA(A5:A6196)`
     - **Là số / ngày** `=COUNT(A5:A6196)`
     - **Ô trống** `=COUNTBLANK(A5:A6196)`
  2. Cột F (Quantity): làm tương tự với vùng B5:B6196.
  3. Ô không phải số:
     - **E9** `=E6-E7`
     - **F9** `=F6-F7`
- **Tự kiểm:** H5 và H9 hiện ✔.
- **Dải dòng chảy** [VẼ] (chân slide): **File Dirty: hồ sơ cột (BN5)** → Bảng phẳng, tblSales (BN6) → Revenue, Pct_Share (BN7) → Sửa lỗi, Validation (BN8) → File khởi đầu B2.

**Lời giảng (giao bài):**
> Trước khi sửa một file, người làm dữ liệu **đếm** trước. *(→ mở `Practice/B1_Bai_Nhanh.xlsx`, sheet BN5_HoSoCot)* Cột A và B của sheet này là hai cột Order_Date và Quantity chép nguyên từ file Dirty, từ dòng dữ liệu đầu tiên tới hết file, kể cả dòng tổng và dòng trống.
>
> Bốn hàm mới, rất dễ, mỗi hàm một đối số là vùng cần đếm: **ROWS** đếm số ô của vùng, **COUNTA** đếm ô có gì đó, **COUNT** chỉ đếm ô là số (ngày trong Excel cũng là số), **COUNTBLANK** đếm ô trống. Lấy COUNTA trừ COUNT là ra số ô có dữ liệu nhưng **không phải số**, tức là số hoặc ngày đang bị lưu dạng chữ. 5 phút.
>
> *(→ sau 4 phút)* Order_Date có 20 ô ngày dạng chữ, Quantity có 15 ô số dạng chữ: đúng 15 ô mình nhắc ở slide lỗi #VALUE!. Nhìn thêm một chi tiết: Quantity có 6.191 ô có dữ liệu, trong khi file chỉ có 6.187 dòng giao dịch. **Bốn ô thừa ra là gì?** Giữ câu hỏi đó, slide sau trả lời.

**Ghi chú giảng viên:**
- Đáp án: E5 6.192 · E6 6.187 · E7 6.167 · E8 5 · E9 20; F5 6.192 · F6 6.191 · F7 6.176 · F8 1 · F9 15.
- Bốn ô thừa ở Quantity là 4 dòng tổng (dòng tổng có số ở Quantity nhưng trống ở Order_Date). 5 ô Order_Date trống = 4 dòng tổng + 1 dòng trống.
- Lỗi hay gặp: quên đổi vùng sang cột B ở cột F; gõ vùng `A:A` cả cột nên đếm cả ô tiêu đề.

### Slide 29 · KHÁI NIỆM · Good vs Bad Data Structure · 4'
- **Trên slide:**

| GOOD | BAD |
|---|---|
| Hình chữ nhật: biến là cột, bản ghi là dòng | Đảo chiều, biến nằm theo dòng |
| Không định dạng thừa | Ô gộp, tô màu thừa |
| Chỉ gồm dimension & measure | Cột tính toán lẫn vào |
| Tiêu đề cột rõ ràng, 1 dòng | Tiêu đề 2 tầng |
| Không dòng tổng, không tiêu đề phụ | Có dòng tổng, subtotal giữa dữ liệu |

- **Ảnh:** [CHỤP] đặt cạnh nhau: file Dirty và sheet Sales của file Answer. [PDF Pivot p5] bố cục GOOD/BAD.
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → **Bảng phẳng, tblSales (BN6)** → Revenue, Pct_Share (BN7) → Sửa lỗi, Validation (BN8) → File khởi đầu B2.

**Lời giảng:**
> Người làm dữ liệu gọi dữ liệu "sạch về cấu trúc" là **tidy data**. Quy tắc gói gọn trong một câu: **mỗi dòng là một bản ghi, mỗi cột là một trường thông tin.** Với file bán hàng, một dòng là một sản phẩm trong một đơn hàng.
>
> Giờ đối chiếu với những gì các bạn ghi trên bảng lúc đầu buổi. *(→ đọc lại các ý trên bảng, tick từng ý)* Ô gộp ở cột Vùng, tiêu đề hai tầng, màu nền: các bạn đã thấy đủ.
>
> Nhưng có một lỗi nguy hiểm nhất mà ít người để ý, và nó chính là bốn ô thừa ở BN5. *(→ mở `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx`, cuộn tới dòng "Tổng Miền Bắc", dòng 2120)* **Dòng này.** File có 3 dòng tổng miền và 1 dòng tổng cộng nằm ngay trong dữ liệu. Nếu các bạn cộng cả cột Quantity, **mỗi sản phẩm bị đếm tới ba lần**: một lần ở dòng chi tiết, một lần ở dòng tổng miền, một lần ở dòng tổng cộng. Tổng số lượng thật là 10.990, nhưng SUM cả cột sẽ ra **32.931**. Và Excel **không báo lỗi gì cả**; nó chỉ lặng lẽ cho bạn một con số sai gần gấp ba.
>
> Vì sao file lại có dạng này? Vì nó được thiết kế để **người đọc**, không phải để **máy tính**. Đẹp để in ra, nhưng không dùng để phân tích được. Việc đầu tiên của người làm BI luôn là chuyển file "để đọc" thành file "để tính".

### Slide 30 · CÔNG CỤ · Excel Table · 4.5'

| Tên (đỏ) | Mục đích |
|---|---|
| **Ctrl + T (Format as Table)** | Biến vùng tidy thành Table |
| **Table Name** | Đặt tên bảng có nghĩa: `tblSales` |
| **Structured Reference** | Công thức theo tên cột: `=[@Quantity]*[@Unit_Price]`, tự điền cả cột |

- **Ảnh:** [CHỤP] hộp Create Table; Table Design → Table Name; cột Revenue tự điền.
- **PRO TIP:** Table **tự mở rộng** khi thêm dòng, nên công thức, Pivot (B3) và Power Query (B4) tự nhận dữ liệu mới.
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → **Bảng phẳng, tblSales (BN6)** → Revenue, Pct_Share (BN7) → Sửa lỗi, Validation (BN8) → File khởi đầu B2.

**Lời giảng:**
> *(→ demo: mở `Demo/B1_Demo_Table_Validation.xlsx`, sheet Sales; các bước ở sheet Huong_dan)* Khi dữ liệu đã tidy, việc tiếp theo là biến nó thành **Excel Table**. Đứng trong vùng dữ liệu, nhấn **Ctrl + T**, tick "My table has headers", OK. Sau đó vào tab **Table Design** và đặt tên bảng. Chúng ta đặt là **tblSales**: "tbl" để biết đây là bảng, "Sales" để biết nội dung.
>
> Table có hai điểm lợi lớn. Thứ nhất, công thức đọc được bằng tên cột. Thay vì `=I2*J2`, bạn viết `=[@Quantity]*[@Unit_Price]`, đọc là "số lượng của dòng này nhân đơn giá của dòng này". Gõ ở một ô, Excel tự điền cả 6.187 dòng.
>
> Thứ hai, và đây là điều quan trọng nhất: **Table tự mở rộng.** *(→ demo: copy 5 dòng ở sheet Them_dong, dán ngay dưới bảng trong sheet Sales)* Thấy chưa, dòng mới tự thuộc về bảng, cột Revenue tự tính. Đến Buổi 3, Pivot dựng trên Table sẽ tự nhận dữ liệu mới; đến Buổi 4, Power Query cũng vậy.
>
> Đây là bước đầu của **tư duy tự động hóa**: làm một lần, dùng lại nhiều lần. Hai bài nhanh tiếp theo, các bạn làm đúng các bước này trên file Dirty của mình.

### Slide 31 · THỰC HÀNH · BN6 Làm phẳng file case · 10'
- **Trên slide:** THỰC HÀNH BN6 / Làm phẳng file case thành tblSales / (10 phút). File `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx`, sheet `BaoCao_Q1_2025`:
  1. Xóa dòng tiêu đề báo cáo và dòng nhóm; tiêu đề chỉ còn 1 dòng; cột A đặt tên `Region`.
  2. Bỏ gộp ô cột Region và điền đầy giá trị (Bắc / Trung / Nam).
  3. Xóa dòng trống (Ctrl + ↓ dừng ngay trên nó). Rồi xóa 4 dòng "Tổng…" bằng nút lọc: Ctrl + Shift + L → cột Order_ID → Text Filters → Contains "Tổng" → chọn các dòng đang hiện → chuột phải → Delete Row → Clear Filter.
  4. Chuyển 15 ô Quantity và 20 ô Order_Date dạng chữ (đã đếm ở BN5) thành số và ngày: Quantity dùng Error Checking → Convert to Number; Order_Date dùng Data → Text to Columns, định dạng DMY.
  5. Ctrl + T, đặt tên `tblSales`.
- **Tự kiểm:** Ctrl + ↓ chạy thẳng tới dòng cuối. Chọn ô Order_ID đầu tiên → Ctrl + Shift + ↓: Count = **6.187**. Chọn ô Quantity đầu tiên → Ctrl + Shift + ↓: Sum = **10.984** (còn 2 ô âm, sửa ở BN8).
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → **Bảng phẳng, tblSales (BN6)** → Revenue, Pct_Share (BN7) → Sửa lỗi, Validation (BN8) → File khởi đầu B2.

**Lời giảng (giao bài):**
> Giờ đến lượt file của các bạn. *(→ mở `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx`, sheet BaoCao_Q1_2025)* Làm theo 5 bước trên slide, 10 phút. Bước 4 các bạn đã biết chính xác có bao nhiêu ô phải sửa, nhờ BN5.
>
> Mình gợi ý hai chỗ khó. **Bước 2**, điền lại cột Region sau khi bỏ gộp ô: bỏ gộp xong chỉ ô đầu mỗi khối có giá trị, còn lại trống. Các bạn chọn cả cột, nhấn **Ctrl + G → Special → Blanks**, gõ dấu bằng rồi trỏ vào ô ngay trên, sau đó nhấn **Ctrl + Enter**. Cuối cùng copy và dán giá trị (Alt H V V) để bỏ công thức. Nhớ đổi "Miền Bắc" thành "Bắc" cho gọn.
>
> **Bước 3**, xóa dòng rác bằng nút lọc. Xóa dòng trống trước, vì nút lọc chỉ phủ tới dòng trống đầu tiên. Rồi Ctrl + Shift + L bật nút lọc, mở nút lọc cột Order_ID, chọn **Text Filters → Contains**, gõ "Tổng". Excel chỉ còn hiện 4 dòng tổng, kể cả dòng "TỔNG CỘNG" vì bộ lọc không phân biệt chữ hoa. Chọn 4 dòng đó, chuột phải, **Delete Row**, rồi Clear Filter. Ở file này chỉ có 4 dòng nên xóa tay cũng được, nhưng file nào có vài chục dòng rác rải rác thì cách lọc này nhanh và không sót; bài tập về nhà sẽ cần đến nó.
>
> **Bước 4**, số dạng text: ô có tam giác xanh ở góc là dấu hiệu. Dùng **Error Checking → Convert to Number**. Với ngày dạng text, dùng **Text to Columns** với định dạng **DMY**, hoặc hàm DATEVALUE.
>
> Làm xong, tự kiểm như dòng cuối slide. Count phải là 6.187; nếu bấm chữ cái trên đầu cột thì Excel đếm cả ô tiêu đề và ra 6.188. Sum Quantity ra 10.984 là đúng ở bước này: file còn hai ô số lượng âm, bài BN8 mới sửa. Ra nhỏ hơn nữa là còn ô Quantity dạng chữ chưa chuyển.

**Ghi chú giảng viên:**
- Đi vòng lớp.
- **Ba lỗi hay gặp nhất:**
  - quên dòng "TỔNG CỘNG" ở cuối file (Count ra 6.188 khi đã chọn đúng vùng không gồm tiêu đề; nếu học viên chọn cả cột thì 6.188 là bình thường, hỏi lại cách chọn trước);
  - quên dòng trống giữa khối Miền Trung;
  - để lại chữ "Miền" trong Region.
- Lớp chậm: bước 4 có thể làm sau BN7; Revenue vẫn tính đúng vì phép nhân tự đổi số dạng chữ, nhưng Sum Quantity sẽ thiếu.

### Slide 32 · THỰC HÀNH · BN7 Revenue, Pct_Share và Watch Window · 5'
- **Trên slide:** THỰC HÀNH BN7 / Revenue, Pct_Share và Watch Window / (5 phút). Trên `tblSales` của file Dirty vừa làm:
  1. Thêm cột cuối bảng:
     - **Revenue** `=[@Quantity]*[@Unit_Price]`
  2. Thêm sheet `Kiem_tra`, ô C5 là tổng doanh thu:
     - **C5** `=SUM(tblSales[Revenue])`
  3. Thêm cột cuối bảng (khóa ô tổng bằng F4):
     - **Pct_Share** `=[@Revenue]/Kiem_tra!$C$5`
  4. Formulas → Watch Window → Add Watch: ô Kiem_tra!C5.
- **Tự kiểm:** tổng cột Pct_Share = **100%**. Kiem_tra!C5 lúc này = **941.314.000**.
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → Bảng phẳng, tblSales (BN6) → **Revenue, Pct_Share (BN7)** → Sửa lỗi, Validation (BN8) → File khởi đầu B2.

**Lời giảng (giao bài):**
> Bài này ráp ba thứ vừa học: Table, dấu đô-la và Watch Window. Revenue gõ một lần, Table tự điền 6.187 dòng. Ô tổng doanh thu đặt ở ô C5 của một sheet mới tên Kiem_tra, giống file đáp án. Pct_Share chính là bài % đóng góp ở slide 20, chỉ khác là mẫu số nằm ở sheet khác: khi gõ, bấm sang sheet Kiem_tra, chọn ô C5 rồi nhấn F4 để khóa. 5 phút.
>
> Tự kiểm: tổng cột Pct_Share phải là 100%. Còn ô tổng doanh thu sẽ ra **941.314.000**, thấp hơn con số chốt của Quý 1 là 941.454.000 đúng 140 nghìn đồng. Không phải các bạn làm sai: file vẫn còn hai ô số lượng âm, bài sau mới sửa. Cứ để ô tổng trong Watch Window; lát nữa các bạn sẽ thấy nó nhảy lên khi sửa xong.

**Ghi chú giảng viên:**
- Cột Revenue và Pct_Share không có trong file POS gốc; hai cột này do bài này sinh ra và đi tiếp sang Buổi 2.
- Lỗi hay gặp: Pct_Share không khóa ô tổng (với structured reference, Excel giữ nguyên `Kiem_tra!C5` cho mọi dòng nên vẫn đúng, nhưng nhắc học viên dùng `$` để quen tay); gõ ô tổng ngay cạnh bảng làm Table nuốt mất cột đó.

---

## Phần 6 — Data Validation: chặn lỗi mới, tìm lỗi cũ (14 phút · slide 33–34)

### Slide 33 · CÔNG CỤ · Data Validation · 7'
- **Tên (đỏ):** **Data Validation**
- **Mục đích:** Giới hạn giá trị được phép nhập: Whole/Decimal, khoảng giá trị, **List**, Date, Text length, Custom.
- **Ảnh:**
  - [PDF p15]
  - [CHỤP] Data → Data Validation: cột `Store_Code`, List = `=Store!$A$2:$A$13`
  - [CHỤP] cột `Quantity`: Whole number > 0
  - [CHỤP] tab Error Alert có câu tiếng Việt
  - [CHỤP] nút lọc cột `Store_Code` mở ra, mã `ST3` nằm cuối danh sách, sau ST12
- **TIP:** Tab **Error Alert** cho phép tự viết thông báo lỗi bằng tiếng Việt.
- **PRO TIP:** Validation chỉ chặn dữ liệu **nhập mới**; ô sai có sẵn vẫn nằm im. Tìm chúng bằng **nút lọc** của cột, sửa, rồi đếm lại bằng `COUNTIF` cho tới khi bằng 0.
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → Bảng phẳng, tblSales (BN6) → Revenue, Pct_Share (BN7) → **Sửa lỗi, Validation (BN8)** → File khởi đầu B2.

**Lời giảng:**
> File đã phẳng, đã là Table. Câu hỏi tiếp theo: làm sao giữ nó sạch? Dọn dữ liệu bẩn tốn thời gian. Cách rẻ nhất là **đừng để dữ liệu bẩn lọt vào ngay từ đầu.** Đó là việc của **Data Validation**.
>
> *(→ demo tiếp trên `Demo/B1_Demo_Table_Validation.xlsx`, sheet Sales)* Ví dụ cột Store_Code: MCI Mart chỉ có 12 cửa hàng, từ ST01 đến ST12. Mình chọn cả cột, vào **Data → Data Validation**, phần Allow chọn **List**, phần Source trỏ tới danh sách 12 mã trong sheet Store. Từ giờ ô đó có một mũi tên xổ xuống, và gõ sai mã là Excel chặn lại.
>
> Với Quantity, mình chọn **Whole number**, **greater than 0**: chỉ nhận số nguyên dương.
>
> Mẹo nhỏ: sang tab **Error Alert** và tự viết thông báo, ví dụ "Chỉ nhập mã có trong danh sách cửa hàng ST01–ST12". Người nhập liệu đọc là hiểu phải sửa gì, thay vì một thông báo tiếng Anh khó hiểu.
>
> Nhưng có một điều ít người để ý: Data Validation **chỉ chặn dữ liệu nhập mới.** Những ô đã sai từ trước vẫn nằm im, không báo gì. Vậy tìm chúng thế nào? *(→ demo: bấm nút lọc ở tiêu đề Store_Code)* Cách nhanh nhất là nút lọc của cột: danh sách mã hiện ra, và giữa ST01 đến ST12 có một mã lạ, **ST3**. Tick riêng nó: 3 dòng, cả ba ở Miền Bắc. *(→ Clear Filter; nút lọc Quantity → Number Filters → Less Than Or Equal To → 0)* Với Quantity, chọn Number Filters, Less Than Or Equal To, gõ 0: 2 dòng số lượng âm.
>
> **Theo các bạn, "ST3" nên sửa thành gì?** Đúng, ST03. Cả ba dòng đều thuộc Miền Bắc, và ST03 là Hải Phòng, cũng ở Miền Bắc. Còn số lượng âm thì nhiều khả năng là lỗi gõ dấu, nên sửa thành số dương.
>
> Sửa xong, làm sao chắc là đã hết? Mình đếm bằng **COUNTIF**, hàm đếm số ô thỏa một điều kiện: đối số đầu là vùng, đối số sau là điều kiện. *(→ demo: ô N2 gõ COUNTIF cột Store_Code với điều kiện "ST3", ô N3 gõ COUNTIF cột Quantity với điều kiện "<=0"; ra 3 và 2, sửa xong về 0)* Trước khi sửa, hai ô này ra 3 và 2; sửa xong phải về 0. Buổi 2 các bạn học kỹ họ hàm này; hôm nay mình chỉ dùng nó làm ô tự kiểm.
>
> Các bạn thấy không: đặt quy tắc để chặn lỗi mới, rồi tìm và đếm lại lỗi cũ. Đây là tinh thần của người làm BI: **không tin số liệu cho đến khi đã kiểm tra.**

### Slide 34 · THỰC HÀNH · BN8 Tìm lỗi có sẵn, chặn lỗi mới · 7'
- **Trên slide:** THỰC HÀNH BN8 / Tìm lỗi có sẵn, chặn lỗi mới / (7 phút). Trên `tblSales` của file Dirty:
  1. Ở sheet `Kiem_tra`, đếm lỗi có sẵn:
     - **C7** `=COUNTIF(tblSales[Store_Code],"ST3")`
     - **C8** `=COUNTIF(tblSales[Quantity],"<=0")`
  2. Dùng nút lọc tìm từng dòng sai và sửa:
     - **Store_Code:** mã ngoài ST01–ST12 → sửa thành mã đúng cùng miền
     - **Quantity:** Number Filters → Less Than Or Equal To 0 → sửa thành số dương
  3. Đặt Data Validation:
     - **Store_Code** List, Source `=Store!$A$2:$A$13`
     - **Quantity** Whole number, greater than 0
  4. Gõ thử ST99 và -1: Excel phải chặn; bấm Cancel.
- **Tự kiểm:** C7 và C8 = **0** (trước khi sửa là 3 và 2). Watch Window: Kiem_tra!C5 = **941.454.000**. Sum Quantity = **10.990**.
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → Bảng phẳng, tblSales (BN6) → Revenue, Pct_Share (BN7) → **Sửa lỗi, Validation (BN8)** → File khởi đầu B2.

**Lời giảng (giao bài):**
> Bài cuối của chuỗi, làm đúng thứ tự mình vừa demo. Trước khi sửa, các bạn **đếm** lỗi: hai công thức COUNTIF ở sheet Kiem_tra sẽ ra 3 và 2. Sau đó dùng nút lọc tìm từng dòng, sửa, và nhìn hai ô COUNTIF về 0. Cùng lúc, nhìn Watch Window: ô tổng doanh thu nhảy từ 941.314.000 lên **941.454.000**, đúng con số chốt của Quý 1. Cuối cùng mới đặt Validation để từ nay không ai gõ sai được nữa. 7 phút.

**Ghi chú giảng viên:**
- Đáp án: 3 ô ST3 (dòng 425, 775, 909 của file Dirty gốc) sửa thành ST03; 2 ô Quantity âm (-1 ở dòng 401, -2 ở dòng 5344 của file Dirty gốc) sửa thành 1 và 2.
- Máy dùng dấu chấm phẩy: `=COUNTIF(tblSales[Store_Code];"ST3")`.
- Ai xong sớm: sheet `BN_MoRong` của `Practice/B1_Bai_Nhanh.xlsx` (Flash Fill, Ctrl + E; đọc thêm mục 7 handout).

---

## Phần 7 — Chữa bài nhanh (3 phút · slide 35)

### Slide 35 · KHÁI NIỆM · Chữa bài nhanh & lý lịch tblSales · 3'
- **Trên slide:** bên trái là checklist brick output B1:
  - [ ] Table `tblSales`, 6.187 dòng
  - [ ] Không ô gộp, không dòng tổng, không dòng trống
  - [ ] Có Validation; hai ô COUNTIF đếm ô sai (ST3, Quantity ≤ 0) bằng 0
  - [ ] Không còn lỗi công thức
  - [ ] Tổng doanh thu = 941.454.000; tổng Pct_Share = 100%

  Bên phải là **lý lịch tblSales**:

| Bước | Làm ở | Vì sao |
|---|---|---|
| Tiêu đề 1 dòng, bỏ gộp ô, điền Region | BN6 (slide 31) | Tiêu đề 2 tầng, ô gộp làm Filter, Sort chạy sai |
| Xóa dòng trống, lọc Contains "Tổng" xóa 4 dòng tổng | BN6 (slide 31) | SUM cả cột cộng gần gấp ba |
| Chuyển 15 ô Quantity, 20 ô Order_Date dạng chữ | BN6, đếm ở BN5 (slide 28) | COUNT, SUM bỏ sót ô chữ |
| Ctrl + T, tên `tblSales` | BN6 (học ở slide 30) | Tự mở rộng, công thức theo tên cột |
| Cột Revenue, Pct_Share; ô Kiem_tra!C5 | BN7 (slide 32) | Không có trong file gốc; Pct_Share cần `$` (slide 20) |
| Sửa 3 ô ST3, 2 ô Quantity âm | BN8 (slide 34) | Tổng từ 941.314.000 lên 941.454.000 |
| Validation Store_Code, Quantity | BN8 (học ở slide 33) | Chặn nhập sai từ nay |

- **Ảnh:** [CHỤP] sheet Kiem_tra của file đáp án, 8 dòng ✔.
- **Chân slide:** Ảnh: `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx`, sheet Kiem_tra (8 dòng đối soát). File này là file khởi đầu Buổi 2.
- **Dải dòng chảy** [VẼ] (chân slide): File Dirty: hồ sơ cột (BN5) → Bảng phẳng, tblSales (BN6) → Revenue, Pct_Share (BN7) → Sửa lỗi, Validation (BN8) → **File khởi đầu B2**.

**Lời giảng:**
> Các bạn tự tick checklist bên trái. *(→ mở `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx`, sheet Kiem_tra)* Đây là file đáp án. Sheet Kiem_tra có 8 dòng đối soát, mỗi dòng so kết quả công thức với đáp án và hiện dấu tick xanh khi khớp. Các bạn sẽ được nhận file này làm **file khởi đầu Buổi 2**.
>
> Bảng bên phải là **lý lịch** của tblSales: mỗi dòng là một bước, làm ở bài nào và vì sao phải làm. Hai cột Revenue và Pct_Share không có trong file POS gốc; chúng do BN7 sinh ra. Con số 941.454.000 chỉ đúng sau khi BN8 sửa hai ô âm. Buổi 2 dùng chính bảng này, nên khi một con số ở Buổi 2 lệch, các bạn lần ngược theo lý lịch để biết bước nào chưa làm.
>
> *(→ hỏi lớp)* **Bạn nào tick đủ 5 ô?** Tuyệt vời. Bạn nào còn thiếu cũng không sao; buổi sau các bạn bắt đầu từ file đáp án. Nhưng hãy mở file đáp án ra so với file của mình để biết mình sót gì. Đó là cách học nhanh nhất.

**Ghi chú giảng viên (kiểm tra cuối buổi, theo Course Plan):**
- File của học viên đã là Table, không ô gộp, không dòng tổng, có Data Validation.
- Năng lực **D2** (hoài nghi và đối soát) mong đợi ở mức **Developing**: học viên phát hiện được lỗi dữ liệu khi được nhắc.

---

## Phần 8 — Quiz, tổng kết, preview (6 phút · slide 36–45)

Quiz kiểu hỏi nhanh: khoảng 25 giây mỗi câu 1–5, gần 1 phút mỗi câu 6–7; cả lớp giơ tay A/B/C/D hoặc dùng Kahoot/Mentimeter. **Câu 6–7 là câu tình huống.**

### Slide 36 · QUIZ · EXCEL QUIZ CHALLENGE · 0.2'

**Lời giảng:**
> Trước khi về, 7 câu hỏi nhanh. Câu 6 và 7 là tình huống thực tế, các bạn phải suy luận.

### Slide 37 · QUESTION 1: CELL REFERENCES · 0.4'
- Ký hiệu dùng để tạo tham chiếu tuyệt đối? A) # · **B) $** · C) @ · D) !

**Lời giảng:**
> Đáp án B, dấu đô-la. Dễ đúng không?

### Slide 38 · QUESTION 2: CELL REFERENCES · 0.4'
- Tham chiếu nào cố định **dòng** nhưng để cột tương đối? A) $A$1 · B) A1 · **C) A$1** · D) $A1

**Lời giảng:**
> Đáp án C. Nhớ quy tắc: **đô-la đứng trước phần nào thì phần đó bị khóa.** Ở đây đô-la đứng trước số 1, nên khóa dòng, giống D đô-la 3 trong bài dự phóng BN3.

### Slide 39 · QUESTION 3: SHORTCUTS · 0.4'
- Tổ hợp nào dán giá trị? **A) Alt H V V** · B) Ctrl V · C) Ctrl Alt V · D) Alt V V

**Lời giảng:**
> A. Còn Ctrl + Alt + V mở hộp Paste Special; cũng dán được giá trị, nhưng phải thêm bước chọn.

### Slide 40 · QUESTION 4: AUDITING · 0.4'
- Công cụ nào vẽ mũi tên tới các ô **bị ảnh hưởng** bởi ô đang chọn? A) Error Checking · B) Trace Precedents · **C) Trace Dependents** · D) Evaluate Formula

**Lời giảng:**
> C. Mẹo nhớ: **Dependents** là "những ô phụ thuộc vào tôi", **Precedents** là "những ô đứng trước tôi".

### Slide 41 · QUESTION 5: COMMON ERRORS · 0.4'
- Lỡ xóa một ô đang được công thức tham chiếu, lỗi nào xuất hiện? A) #NAME? · B) #N/A · C) #VALUE! · **D) #REF!**

**Lời giảng:**
> D, #REF!, viết tắt của *reference*: tham chiếu đã mất. Các bạn vừa gặp nó ở ô B13 của BN4.

### Slide 42 · QUESTION 6: TÌNH HUỐNG — DATA STRUCTURE · 0.9'
- Sếp gửi file bán hàng có ô gộp theo vùng và dòng "Tổng" sau mỗi vùng, nhờ tính doanh thu từng vùng. Việc **đầu tiên** nên làm là gì?
  - A) Viết SUM cho từng vùng ngay
  - **B) Đưa về dạng tidy rồi chuyển thành Table**
  - C) Tô màu từng vùng
  - D) Chụp màn hình gửi lại sếp

**Lời giảng:**
> Đáp án B. Nhưng mình muốn hỏi thêm: **nếu làm A thì chuyện gì xảy ra?**
>
> *(→ chờ 1 bạn trả lời)*
>
> Đúng rồi: SUM cả cột sẽ cộng luôn dòng tổng, nên doanh thu bị **nhân đôi**, và Excel không báo lỗi gì. Đó là lý do việc đầu tiên luôn là sửa cấu trúc.

### Slide 43 · QUESTION 7: TÌNH HUỐNG — AUTOMATION · 0.9'
- Mỗi tháng bạn dán thêm dữ liệu mới vào cuối bảng và muốn cột Revenue **tự tính**. Nên dùng gì? A) Data Validation · **B) Excel Table** · C) Freeze Panes · D) Show Formulas

**Lời giảng:**
> B. Table tự mở rộng và tự điền công thức cho dòng mới. Đây là bước đầu của tự động hóa; Buổi 4 các bạn sẽ thấy Power Query dùng đúng tính năng này.

### Slide 44 · TỔNG KẾT · 1'
- **Trên slide:**
  - **Điểm chính cần nhớ:**
    - (1) Kiểm tra máy trước.
    - (2) `$` cho phép tái sử dụng công thức.
    - (3) Lỗi là tín hiệu.
    - (4) Tidy data + Table là nền móng.
    - (5) Validation chặn lỗi mới; nút lọc và COUNTIF tìm lỗi cũ.
  - **Câu hỏi cuối buổi (trả lời miệng):** File này giờ dùng được chưa, vì sao?

**Lời giảng:**
> Tổng kết 5 điều cần nhớ hôm nay *(→ đọc lướt 5 ý trên slide)*.
>
> Và quay lại câu hỏi đầu buổi. *(→ hỏi lớp, gọi 1–2 bạn trả lời miệng)* **File này giờ dùng được chưa, vì sao?**
>
> *(→ chờ)* Câu trả lời mình mong nghe có con số đi kèm: dùng được, vì giờ nó là một Table 6.187 dòng, mỗi dòng một bản ghi, không còn dòng tổng; tổng doanh thu khớp 941.454.000; ô sai đã sửa và Validation chặn lỗi mới. Câu trả lời có số để kiểm thì người nghe tin được; "chắc là ổn rồi" thì không.

### Slide 45 · PREVIEW B2 · 1'
- **Trên slide:**
  - *Buổi sau:* "Doanh thu, số đơn, biên lợi nhuận của từng miền tháng này là bao nhiêu?"
  - Nguyên liệu: `tblSales` hôm nay + bảng `Product`.
  - Công cụ: Dimension / Measure / Grain, SUMIFS, XLOOKUP.
  - *Về nhà:* làm nốt bài nhanh chưa xong (`B1_Bai_Nhanh.xlsx`) · đọc handout B1 · ôn dấu `$` · làm **Bài tập về nhà (bắt buộc)**: file `B1_BTVN_MCI_Mart_T4_2025.xlsx` · nộp trước Buổi 2 tại hocvien.mcivietnam.com, tên file `B1_BTVN_<HoTen>.xlsx` · tick "Checklist trước Buổi 2" (mục 11 handout).
  - *Dùng Mac:* báo giảng viên và chốt phương án máy Windows **trước Buổi 2**.
- **Ảnh:** [VẼ] viên gạch B1 (đã xong) → viên gạch B2 (sáng lên).

**Lời giảng:**
> Buổi sau, Giám đốc bán hàng hỏi: "Doanh thu, số đơn và biên lợi nhuận của từng miền tháng này là bao nhiêu?" Chúng ta sẽ trả lời bằng hàm, trên chính bảng tblSales các bạn vừa làm sạch, cộng thêm bảng sản phẩm.
>
> Về nhà các bạn có bốn việc. Một, **làm nốt bài nhanh** nào chưa xong và **đọc handout Buổi 1**, nhất là phần tour Ribbon mà hôm nay mình đã lướt qua. Hai, **ôn lại dấu đô-la**, buổi sau sẽ cần nó rất nhiều. Ba, làm **bài tập về nhà**, đây là bài **bắt buộc**. File đề là báo cáo bán hàng tháng 4 xuất theo từng cửa hàng; các bạn làm lại đúng quy trình hôm nay: làm sạch, chuyển thành Table, thêm Revenue và Pct_Share, dùng nút lọc tìm và sửa ô sai có sẵn, đặt Validation. Mọi thao tác trong đề đều là thao tác hôm nay đã làm trên lớp. Yêu cầu và con số tự kiểm tra có ở mục 10 handout. Các bạn nộp trước Buổi 2 trên hocvien.mcivietnam.com, đăng nhập bằng email đã đăng ký với MCI, đặt tên file là B1_BTVN kèm họ tên. Bốn, tick **Checklist trước Buổi 2** ở mục 11 handout; nếu file của bạn chưa khớp 941.454.000 thì đừng lo, đầu buổi sau lớp phát file khởi đầu.
>
> Và nhắc lại lần cuối: bạn nào dùng Mac, hãy **báo mình và chốt máy Windows trước Buổi 2**, để buổi sau các bạn làm bài trên đúng môi trường của cả khóa.
>
> Cảm ơn cả lớp, hẹn gặp lại Buổi 2!

---

## Phụ lục kịch bản

### Kiểm tra thời lượng

| Phần | Slide | Phút | Timetable B1 (Course Plan v4.0) |
|---|---|---|---|
| 0 Mở đầu | 1–4 | 5 | 5 |
| 1 Phiên bản & kiểm tra máy | 5–7 | 10 | 10 |
| 2 Giao diện | 8–10 | 10 | 10 |
| 3 Phím tắt + BN1 | 11–15 | 15 | 15 |
| Nghỉ | 16 | 10 | 10 |
| 4a Cú pháp, tham chiếu + BN2, BN3 | 17–21 | 26 | 26 |
| 4b Lỗi, Auditing + BN4 | 22–26 | 16 | 16 |
| 5 Hồ sơ cột, Tidy data, Table + BN5, BN6, BN7 | 27–32 | 29 | 29 |
| 6 Data Validation + BN8 | 33–34 | 14 | 14 |
| 7 Chữa bài nhanh | 35 | 3 | 3 |
| 8 Quiz, tổng kết, preview | 36–45 | 6 | 6 |
| Dự phòng | | 6 | 6 |
| **Tổng** | **45** | **150** | **150** |

Phần 8 cộng từng slide đúng 6 phút (slide 36: 0,2'; câu 1–5: 0,4' mỗi câu; câu 6–7: 0,9' mỗi câu; slide 44: 1'; slide 45: 1'). Bài nhanh chiếm 51 phút (BN1 5 · BN2 5 · BN3 7 · BN4 7 · BN5 5 · BN6 10 · BN7 5 · BN8 7). Lớp chậm: dùng 6 phút dự phòng cho BN6 trước, rồi đến BN4.

### Sổ lần đầu xuất hiện (mạch xuyên suốt)

| Đối tượng | Giới thiệu ở | Dùng ở |
|---|---|---|
| `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx` | Slide 2 (ảnh), slide 4 (là gì, dùng để làm gì) | 12, 29, 31, 32, 34 |
| `Practice/B1_Bai_Nhanh.xlsx` | Slide 4 (mở sheet Huong_dan) | 15, 16, 19, 21, 25, 28, 34 (BN_MoRong) |
| Sheet `BN1_PhimTat` (bản sạch của file Dirty) | Slide 15 | 19 (cột Doanh thu của BN2 cộng từ đây) |
| Bảng Target | Slide 4 | 19 |
| Tên `tblSales` | Slide 2 (hẹn), slide 4 | 19 (nhắc trước), 30, 31–35 |
| `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` | Slide 9 (file đáp án, mượn để demo) | 35 |
| `Demo/B1_Demo_PctShare.xlsx` | Slide 20 | 23, 24 |
| `Demo/B1_Demo_Table_Validation.xlsx` | Slide 30 | 33 |
| F4, `$` | Slide 13, 20 | 21, 25, 32 |
| Error Checking, Trace, Evaluate Formula | Slide 23, 24 | 25, 31 |
| Watch Window | Slide 24 | 32, 34 |
| ROWS, COUNTA, COUNT, COUNTBLANK | Slide 28 | 28 |
| 15 ô Quantity, 20 ô Order_Date dạng chữ | Slide 22 (hẹn), 28 (đếm) | 31 |
| Bốn dòng tổng | Slide 28 (bốn ô thừa) | 29, 31 |
| Cột Revenue, Pct_Share, sheet `Kiem_tra`, ô C5 | Slide 30 (Revenue), 20 (% đóng góp), 32 | 34, 35 |
| Nút lọc tìm ô sai có sẵn; COUNTIF | Slide 33 | 34, 35, BTVN |
| Lý lịch `tblSales` | Slide 35 | Buổi 2 (file khởi đầu) |
| Sheet `BN_MoRong` | Slide 34 (ghi chú) | Tự làm |

### Danh sách ảnh cần chụp [CHỤP] (Excel 365 Windows)

| # | Nội dung ảnh | Tên file (`Materials/B1/Images/`) | Slide |
|---|---|---|---|
| 1 | File Dirty: phần đầu và dòng "Tổng Miền Bắc" | S02_file_dirty.png; dòng Tổng nằm trong S29_dirty_vs_answer.png | 2, 29 |
| 2 | Data → Get Data; COM Add-ins có Power Pivot; About Excel 64-bit | S07a_get_data.png, S07b_power_pivot.png, S07c_64bit.png | 7 |
| 3 | Giao diện có 7 chú thích; Status Bar Sum = 941.454.000 khi chọn cột Revenue (file Answer) | S09_giao_dien.png | 9 |
| 4 | Dải Ribbon 8 tab và tab Power Pivot | S10_ribbon.png | 10 |
| 5 | Ctrl + ↓ trên file Dirty dừng trước dòng trống ở khối Miền Trung | S12_ctrl_mui_ten.png (ảnh hiện có chụp Ctrl + Shift + mũi tên trên file Answer) | 12 |
| 6 | F2 tô màu vùng tham chiếu; F9 trên Formula Bar | S13a_f2.png, S13b_f4.png (nội dung là F9) | 13 |
| 7 | Alt Key Tips; QAT có Refresh All | S14a_key_tips.png, S14b_qat.png | 14 |
| 8 | ScreenTip khi gõ `=XLOOKUP(` | S18_screentip.png (ảnh hiện có là `=MATCH(`, khớp ví dụ trên slide) | 18 |
| 9 | Bảng % đóng góp 3 miền: sai (không `$`, ra #DIV/0!) và đúng (34,4% / 20,2% / 45,4%) | S20_pct_share.png | 20 |
| 10 | Trace Precedents / Dependents, Show Formulas trên bảng % đóng góp | S23a_trace_precedents.png, S23b_trace_dependents.png, S23c_show_formulas.png | 23 |
| 11 | Evaluate Formula, Error Checking, Watch Window chứa ô Tổng doanh thu | S24a_evaluate.png, S24b_error_checking.png, S24c_watch_window.png | 24 |
| 12 | Dirty và sheet Sales của Answer đặt cạnh nhau | S29_dirty_vs_answer.png | 29 |
| 13 | Hộp Create Table; Table Name `tblSales`; cột Revenue tự điền | S30a_create_table.png, S30b_table_name.png, S30c_revenue.png | 30 |
| 14 | Validation List cho Store_Code; Whole number > 0 cho Quantity; Error Alert tiếng Việt | S33a_list.png, S33b_quantity.png, S33c_error_alert.png | 33 |
| 15 | **Mới.** Nút lọc cột Store_Code mở ra, `ST3` nằm cuối danh sách, sau ST12: `Demo/B1_Demo_Table_Validation.xlsx`, sheet Sales, sau bước Ctrl + T ở slide 30 | S33d_loc_st3.png (**chưa có**) | 33 |
| 16 | **Mới.** Sheet Kiem_tra, 8 dòng ✔: `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx`, sheet Kiem_tra, vùng A4:E12 | S35_kiem_tra.png (**chưa có**) | 35 |

Ảnh 1–14 đã có, đặt tên theo số slide mới trong `Materials/B1/Images/` (danh sách đầy đủ: `_DANH_SACH_ANH.md`, bảng Deck). Ảnh Circle Invalid Data cũ (slide 28 cũ) bỏ cùng slide. Slide THỰC HÀNH BN1–BN8 không bắt buộc ảnh.

### Tài nguyên đã có (thư mục `Practice/` và `Handout/` của buổi này)
- `B1_MCI_Mart_Q1_2025_Dirty.xlsx`: 6.187 dòng dữ liệu, cài sẵn 9 loại lỗi + định dạng thừa (sheet `Dap_an_loi` trong file Answer liệt kê chi tiết).
- `B1_MCI_Mart_Q1_2025_Answer.xlsx`: gồm các sheet `Sales` (tblSales + Revenue + Pct_Share + Validation), `Store`, `Kiem_tra` (8 dòng đối soát, tất cả ✔) và `Dap_an_loi`. Đây cũng là **file khởi đầu B2**.
- `B1_Bai_Nhanh.xlsx` và `B1_Bai_Nhanh_Answer.xlsx` (2026-12-10): BN1–BN5 và BN_MoRong, dựng bằng `2_Dataset/_generator/build_b1_bai_nhanh.py`; BN6–BN8 làm trên file Dirty.
- `Handout/B1_Checklist_KiemTraMay.docx` / `.pdf` (gửi học viên trước Buổi 1)
- `Handout/B1_Handout.docx` / `.pdf` (cập nhật 2026-09-27: chèn đủ 7 ảnh; mục 10 là bài tập về nhà bắt buộc)
- `Handout/B1_Infographic_TomTat.png` (2026-09-27): infographic tóm tắt buổi, phát riêng (không chèn vào handout); sửa nội dung ở `2_Dataset/_generator/infographic_b1.html` rồi chạy `build_infographic.py B1`

### Còn cần làm trước khi dạy
- ~~Chụp 15 ảnh [CHỤP] ở bảng trên, thay vào slide và handout.~~ Đã xong cả 16 ảnh; ảnh 15 (S33d) và 16 (S35) chụp ngày 10/12/2026.
- Deck `Slide_B1.pptx` nay dựng bằng `2_Dataset/_generator/build_slides_b1.py` (khuôn `Materials/Design/MCI_Deck_Khuon.pptx`, 45 slide, notes lấy nguyên văn từ kịch bản này); bản dựng tay cũ sao lưu ở `_backup_deck_20261210/`. Chạy script để dựng lại; còn khung [CHỤP] cho ảnh 15, 16.
- Dựng lại handout, bài tập về nhà, file demo, infographic B1 (các script đã sửa chữ ngày 2026-12-10).

### Thay đổi 2026-12-10 (phiên bản 4, đồng bộ Course Plan v4.0)

| Slide (số mới) | Thay đổi | Căn cứ |
|---|---|---|
| 1–4 | Phần 0 từ 10' còn 5'. Bỏ nhãn "Tầng 1 — Descriptive" ở slide 2; gộp slide 3 (Quy trình BI) và 4 (Bản đồ Brick) cũ thành slide 3, bỏ cột và lời giảng thang 5 tầng, bỏ câu "mỗi buổi kết thúc bằng một câu insight các bạn tự viết". Slide 4 (case cũ là slide 5) giới thiệu thêm hai file của buổi: file Dirty và `B1_Bai_Nhanh.xlsx`. Slide 2 hẹn trước BN6–BN8 | Course Plan v4.0, Nguyên tắc 1, 9, 12 |
| 8–14 | Giao diện 15' → 10', Phím tắt 15' → 10' (rút thời lượng từng slide, lời giảng gần như giữ nguyên) | Timetable B1 v4.0 |
| 15, 19, 21, 25, 28 | Thêm slide THỰC HÀNH BN1 (sau Phím tắt), BN2 (sau Formula Syntax), BN3 (sau Reference Types), BN4 (sau Auditing), BN5 (trước Good vs Bad) | Nguyên tắc 12; bản phác `3_Design_Reviews/Phac_Bai_Nhanh_B1_B2_2026-12-10.md` |
| 31, 32, 34 | Thực hành 1 và 2 cũ (slide 29, 30; 30 phút) tách thành BN6 (làm phẳng + Ctrl + T, 10'), BN7 (Revenue, Pct_Share, Watch Window, 5'), BN8 (nút lọc tìm lỗi có sẵn, COUNTIF, Validation, 7'). Ghi rõ số trung gian: Sum Quantity 10.984 và tổng doanh thu 941.314.000 trước khi BN8 sửa 2 ô âm | Như trên |
| 33 | Bỏ slide Circle Invalid Data (slide 28 cũ). Slide Data Validation thêm PRO TIP và demo: Validation chỉ chặn nhập mới, lỗi có sẵn tìm bằng nút lọc rồi đếm lại bằng COUNTIF. Thêm ảnh 15 | Quyết định người dùng 10/12/2026 |
| 35 | Chữa bài nhanh 5' → 3'; ý "không còn ô bị khoanh" đổi thành "hai ô COUNTIF bằng 0"; thêm bảng lý lịch tblSales và ảnh 16 | Mạch xuyên suốt (CLAUDE.md) |
| 28–35 | Dải dòng chảy [VẼ] ở chân slide | Mạch xuyên suốt (CLAUDE.md) |
| 44 | Bỏ phần viết insight 1 phút và câu mẫu; thay bằng câu hỏi nói miệng "File này giờ dùng được chưa, vì sao?"; bỏ nhắc "Tầng 1". 2' → 1' | Nguyên tắc 1 v4.0 |
| 45 | Bỏ "KPI Definition Card" khỏi công cụ Buổi 2; bỏ "Tầng 1"; bài tập về nhà bỏ Circle Invalid Data, nêu insight là phần cộng điểm, không bắt buộc; thêm việc làm nốt bài nhanh | Nguyên tắc 1 v4.0; cách chấm hiện hành |
| 31, 45 + BTVN | (sửa sau rà soát) BN6 dạy xóa dòng rác bằng nút lọc Contains, ghi cách chuyển chữ → số/ngày lên slide. Bài tập về nhà chỉ dùng thao tác đã dạy: bỏ lỗi Product_Code, Validation Product_Code, việc insight, yêu cầu định dạng ngày và đổi tên sheet | Người dùng chốt 10/12/2026 |
| 36–43 | Quiz giữ 7 câu, rút thời gian mỗi câu; lời giảng câu 2 và 5 nhắc lại BN3, BN4 | Timetable B1 v4.0 |

Tổng: 41 → 45 slide; 150 phút (144 nội dung + 6 dự phòng).

### Thay đổi so với phiên bản 2 (2026-09-24, đồng bộ Course Plan v3.2)

Số slide trong bảng này là số **trước** phiên bản 4.

| Slide | Thay đổi | Căn cứ trong Course Plan |
|---|---|---|
| Đầu file | Thêm bảng "Điều chỉnh cho lớp đã biết Excel sơ bộ" | Hướng dẫn giảng dạy B1 (v3.1) |
| 2 | Gắn nhãn Tầng 1 — Descriptive cho câu hỏi mở buổi | Nguyên tắc 9 |
| 4 | Nhãn brick theo Bản đồ Brick; thêm cột thang 5 tầng; sửa "Pivot dựng trên bảng KPI" thành "trên cùng bảng dữ liệu"; B7 là dự án end-to-end, làm cá nhân. 3' → 3.5' | Bản đồ Brick, Nguyên tắc 9, Buổi 7 |
| 5 | Câu chuyện dữ liệu mở khóa từ B2; nhắc bảng Calendar tạo ở B4. 2' → 1.5' | Nguyên tắc 5, 10; Phụ lục F |
| 1, 3 | Nhắc yêu cầu Windows ngay phút đầu (dòng nhỏ trên bìa + 1 câu lời giảng). Slide 1: 0.5' → 1'; Slide 3: 3' → 2.5' | Yêu cầu đầu vào (v3.2): thông báo sớm |
| 7 | Mac / Online: "Không (từ B4)"; Data Model bắt đầu từ B4, trọng tâm B5–B7; học viên Mac nên có máy Windows **từ B2**, hạn chót trước B4 | Yêu cầu đầu vào (v3.2) |
| 8 | Học viên chưa đạt được liên hệ ngay sau buổi, có phương án trước B2 | Yêu cầu đầu vào (v3.2) |
| 11 | Tab Data thêm B3 (Refresh All); Power Pivot B5–B6 | B3, B5, B6 |
| 31 | Ghi chú kiểm tra cuối buổi: danh sách máy chưa đạt, D2 mức Developing | Kiểm tra cuối buổi B1 |
| 40 | Insight đủ 3 thành phần: con số, nguyên nhân, hàm ý | Nguyên tắc 1 |
| 41 | Preview thêm Dimension / Measure / Grain; bài về nhà khớp handout (Checklist trước B2) | Mục tiêu B2; Handout B1 |

Tổng thời lượng và số slide không đổi (41 slide, 150 phút).

### Thay đổi 2026-09-27 (đồng bộ Course Plan v3.3)

Số slide trong bảng này là số **trước** phiên bản 4.

| Slide | Thay đổi | Căn cứ trong Course Plan |
|---|---|---|
| 8 | Học viên tự kiểm tra máy trước buổi theo checklist gửi qua nhóm chat; slide chỉ còn xác nhận, trợ giảng ghi phiếu. 8.5' → 3.5' | Yêu cầu đầu vào (v3.3) |
| 29 | Thực hành 1: 15 → 20 phút (nhận 5 phút từ slide 8) | Timetable B1 (v3.3) |
| 41 | "Bài tự luyện A/B" thay bằng **Bài tập về nhà bắt buộc** (`Homework/B1_BTVN_MCI_Mart_T4_2025.xlsx`), nộp trước Buổi 2 | Bài tập về nhà (v3.3) |
| 3, 4 | Slide 3: bước "Hỏi" tô navy đậm (đỏ chỉ dành cho tên công cụ). Slide 4: Buổi 7 làm cá nhân | Style spec; Hình thức B7 (v3.3) |

Tổng vẫn 41 slide, 150 phút.

### Thay đổi 2026-09-28

Số slide trong bảng này là số **trước** phiên bản 4.

| Slide | Thay đổi | Căn cứ trong Course Plan |
|---|---|---|
| 7, 8, 16, 31 | Bỏ phiếu ghi nhận kiểm tra máy và danh sách gửi sau buổi. Học viên tự chuẩn bị máy (máy ảo hoặc laptop Windows khác); lớp không có máy cho mượn. Không dùng chữ "ban tổ chức" | Yêu cầu đầu vào (v3.3) |
