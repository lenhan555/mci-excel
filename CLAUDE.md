# Quy tắc cho Claude — dự án MCI Excel

Cấu trúc thư mục và quy ước chung: xem `README.md`. Tài liệu gốc: `Course_Plan.md`.

## Mỗi demo trong kịch bản slide phải có file demo

- Mọi thao tác giảng viên làm mẫu trong `Slide_Script_B<n>.md` — dòng *(→ demo …)*, *(→ kéo xuống…)*, *(→ cuộn tới…)*, hoặc lời giảng "các bạn làm cùng mình" trên một bảng số liệu cụ thể — phải có file Excel để mở ra làm ngay.
- Được dùng lại file đã có (`Practice/…Dirty`, `Practice/…Answer`) **nếu demo chạy được nguyên trạng trên file đó**. Demo cần dữ liệu riêng (bảng nhỏ tự gõ, dữ liệu còn giữ lỗi, dòng để dán thêm…) thì tạo file trong `1_Sessions/B<n>_…/Demo/`.
- Tên file: `B<n>_Demo_<Chủ_đề>.xlsx`. Mỗi file có sheet `Huong_dan`: slide · thao tác · kết quả mong đợi.
- File demo dựng bằng `2_Dataset/_generator/build_demos.py`, số liệu tính từ dataset, không gõ tay. Sau khi dựng, mở bằng Excel để kiểm tra kết quả mong đợi (ví dụ đúng số ô ra lỗi, đúng tổng).
- **Không** gộp sheet demo vào file `Practice/`: file Answer của buổi trước là file khởi đầu phát cho học viên buổi sau.
- Khi viết hoặc sửa kịch bản: liệt kê file demo trong bảng "File dùng trong buổi" (ghi rõ slide nào), và cập nhật `2_Dataset/README.md`.
- **Ghi rõ file trong lời giảng và speaker notes.** Mỗi chỉ dẫn demo phải nêu đường dẫn file tính từ thư mục buổi, kèm sheet (và ô, nếu cần), ví dụ: *(→ demo: mở `Demo/B1_Demo_PctShare.xlsx`, sheet Demo_PctShare)*. Không viết chung chung như "file đáp án", "file case", "(→ demo)". Kịch bản và notes trong `.pptx` phải khớp nhau.
- Khi review kịch bản hoặc deck: đối chiếu từng demo với file demo; con số nói trong lời giảng phải ra đúng khi làm trên file đó.

## Mạch xuyên suốt: không để học viên mở thứ chưa được giới thiệu

- Mọi file, sheet, query, bảng, Pivot, tên đã đặt mà kịch bản, practice, homework, checklist hay handout bảo học viên mở hoặc dùng phải **đã được giới thiệu trước** trong buổi (nó là gì · từ đâu ra · để làm gì tiếp), hoặc ghi rõ là sản phẩm của buổi trước kèm tên file.
- Thứ dùng ở phần chốt của buổi (demo cuối, đối soát, thực hành) phải được **hẹn ở slide mở buổi**.
- Query/bảng đi qua nhiều slide và trở thành nguồn của thứ khác phải có **phiếu lý lịch** (bước · học ở slide nào · vì sao có, kèm ảnh Applied Steps thật) và lời giảng nói cột/số nào do bước nào sinh ra. Bản tập và bản chính (ví dụ `Sales_T1` và `Sales`) phải được nói rõ quan hệ.
- Chuỗi nhiều slide có **dải dòng chảy** [VẼ] ở chân slide, đậm vị trí đang học.
- Quy tắc đầy đủ: `.claude/agents/script-writer.md` (agent soạn kịch bản và `build_slides_b<n>.py`); `consistency-checker` kiểm ở mục L.

## Bản giảng viên và bản học viên

- File nào phát cho học viên thì phải có bản riêng hậu tố `_HocVien`, dựng lại bằng script mỗi khi bản giảng viên đổi:
  - **Slide:** mỗi buổi chỉ một deck `Slide_B<n>.pptx`, không dựng bản `_HocVien`.
  - **Demo:** `Demo/…_HocVien.xlsx` không có câu chỉ dẫn dành cho giảng viên ("làm lại trước lớp", "demo cho lớp xem"…), vì học viên đọc thấy sẽ nghĩ giảng viên đang được người khác hướng dẫn. Viết thành bước làm cho người học. Tiêu đề "DEMO" đổi thành "VÍ DỤ".
  - **Practice:** không cần bản riêng; file đề (Dirty) và đáp án (Answer) đã tách sẵn.
- Bản giảng viên của file demo mở ra ở sheet làm việc, sheet `Huong_dan` để cuối, để khi chiếu lên màn hình học viên không thấy hướng dẫn.

### Ô công thức trong file demo: học viên tự viết trong lớp (chốt ở B2, áp dụng mọi buổi)
- **Bản giảng viên** = trạng thái **sau khi** áp dụng hàm: đủ công thức và kết quả. Ảnh chụp cho slide lấy từ bản này.
- **Bản `_HocVien`** = trạng thái **trước khi** áp dụng: ô công thức dùng hàm/kỹ năng được dạy trong slide để **trống, nền xanh nhạt `E2EFDA`**. Giữ nguyên: dữ liệu nguồn, cột chuẩn bị không phải nội dung slide (vd. Margin_% để dạy IF), ô tính kiểm (COUNTIF, tổng, đối soát = 0) để học viên tự đối chiếu, ô ôn lại kỹ năng buổi trước mà slide chỉ bảo "đọc".
- Dựng bằng tham số `blank=[(sheet Demo_*, "vùng"), …]` của `save_both` trong script `_generator/`; script assert mỗi ô bị xóa đúng là công thức.
- **`Huong_dan` khớp bản học viên:** mỗi bước ghi rõ **ô nào gõ công thức gì, kéo tới đâu**; không viết "xem cột…", "so sánh…", "xóa … rồi gõ lại" cho ô đã trống. Một bộ bước dùng chung cho hai bản; ô A2 ghi chú: bản giảng viên "công thức đã có sẵn… khi làm mẫu, xóa vùng ô rồi gõ lại"; bản học viên "các ô nền xanh nhạt đang để trống…".
- **Kiểm:** gõ đúng công thức trong `Huong_dan` vào bản `_HocVien` (Excel thật, trên bản sao) → kết quả phải giống bản giảng viên từng ô; số trong "Kết quả mong đợi" viết kiểu Việt (dấu chấm ngăn nghìn, phẩy thập phân).
- **Bố cục `Huong_dan` (chốt sau B2, áp dụng demo B1–B6):** bảng 5 cột giống đề bài tập về nhà B2: `#` · `Bước` · `Yêu cầu` · `Kết quả kỳ vọng` · `Tự kiểm tra nhanh`. Dòng nhóm (1, 2…; ghi slide trong tên nhóm) và dòng bước (1.1, 1.2…). Dựng bằng `2_Dataset/_generator/guide_table.py` (`guide_table(g, title, [(tên nhóm, [(bước, yêu cầu, kết quả, tự kiểm), …]), …])`); không dùng lại `guide()` cũ 3 cột (Slide · Thao tác · Kết quả). Cột "Tự kiểm tra nhanh" luôn có, học viên tự đối chiếu được (số đếm, COUNTIF, Status Bar…), không có chữ dành cho giảng viên.
- **Quy tắc kinh doanh:** demo phân loại theo ngưỡng (IF/IFS…) có sheet `Quy_tac`: quy tắc bằng tiếng Việt · điều kiện · kết quả · cột · hàm · "Số SP" tự đếm. Phần mở rộng chỉ có trong file demo (không có trong lời giảng) thì giảng viên tự dẫn dắt; không thêm vào kịch bản trừ khi dựng lại deck (notes lấy nguyên văn từ kịch bản).
- Buổi dạy công cụ không phải công thức (Pivot, Power Query, Data Model, chart): file demo không dựng sẵn thứ được dạy (Pivot, query, measure, chart cần tạo), chỉ dựng sẵn thứ dùng làm "vật" minh họa.
- Bài tập về nhà là **bắt buộc** (không dùng chữ "tự luyện"); mỗi bài có file đề trong `Homework/` và file `_Answer` có sheet `Kiem_tra` để chấm.
- Bài tập về nhà là **bước tập dượt cho capstone B7** (`Course_Plan.md`, Nguyên tắc 11): đặt trong một tình huống công việc, có lỗi cài sẵn chỉ lộ ra khi đối soát, gắn với tiêu chí rubric B7 (`1_Sessions/B7_Capstone/Rubric_B7_Capstone.md`). Khi soạn bài mới, ghi rõ bài tập dượt tiêu chí nào.
- Trước khi sửa `.pptx`, kiểm tra PowerPoint không đang mở file đó; nếu đang mở, nhờ người dùng lưu và đóng trước, tránh bị ghi đè.

## Công thức trên slide: tách khỏi câu hướng dẫn

- Trên slide (nhất là slide THỰC HÀNH), **không viết công thức lẫn trong câu**. Câu hướng dẫn chỉ nói việc cần làm và kết thúc bằng dấu hai chấm ("Trong tblSales, thêm 4 cột:"); mỗi công thức đặt ở **một dòng riêng, lùi vào** bên dưới.
- Dòng công thức: tên cột in đậm màu NAVY, rồi công thức font **Consolas** màu RED, cỡ nhỏ hơn chữ thường 1 pt. Công thức ghi đủ, gõ được ngay (không dùng `…`, có dấu `=`).
- Công thức quá dài cho một dòng: ngắt ở dấu phẩy giữa các cặp đối số, hoặc mô tả bằng lời trên dòng lùi đó (ví dụ "XLOOKUP theo Product_Code", "IFS theo Unit_Price: Cao ≥ 100.000 · Trung ≥ 30.000 · Thấp").
- Mục "Trên slide" của kịch bản viết cùng cấu trúc: bước đánh số, các dòng con `-` cho công thức trong backtick.
- Trong `build_slides_b<n>.py` dùng helper `step()` / `fxl()` và tùy chọn `font` của `tb()` (đã có ở B2, B3, B5, B6; mẫu: `build_slides_b2.py`, slide 29–30); `numbered()` nhận dòng `fxl()` mà không đánh số. Buổi chưa có helper thì chép sang (`fx()` là thanh công thức, không nhầm). Dựng xong, xuất slide ra ảnh để kiểm chữ không tràn khung.

## Công thức: không thêm `@` trước tên hàm

- Không viết `@` trước tên hàm ở bất kỳ đâu: file Excel, script dựng, kịch bản, slide, handout, nhận xét bài. Sai: `=@RANK.EQ(F12,$F$5:$F$16,0)`. Đúng: `=RANK.EQ(F12,$F$5:$F$16,0)`.
- `@` trong tham chiếu cột của Table (`[@Quantity]`, `[@[Unit_Price]]`) là cú pháp đúng, giữ nguyên.
- openpyxl: hàm mới ghi kèm tiền tố `_xlfn.` (`_xlfn.RANK.EQ`, `_xlfn.XLOOKUP`, `_xlfn.IFS`, `_xlfn.STDEV.S`…). Ghi qua COM thì dùng `Range.Formula2`, không dùng `Range.Formula`.
- Ô chữ hướng dẫn (ví dụ cột "Cách sửa") không bắt đầu bằng `=`, nếu không Excel coi là công thức và có thể tự thêm `@` (`=WEEKDAY(ngày,2)` hiện thành `=WEEKDAY(@ngày,2)`). Viết "Thêm kiểu 2: WEEKDAY(ngày,2)".
- Dựng hoặc sửa file xong, mở bằng Excel và kiểm: không ô nào có `@` đứng trước tên hàm, không có lỗi `#NAME?`.

## Ảnh minh họa: ưu tiên ảnh chụp thật

- Minh họa thao tác, hàm, kết quả trong Excel (slide, handout) **ưu tiên ảnh chụp thật** Excel 365 Windows trên chính file dataset / demo / practice của khóa (theo Design System: zoom 100%, dữ liệu MCI Mart). Không tự dựng lưới mô phỏng Excel bằng shape thay cho ảnh chụp.
- **[VẼ]** chỉ dùng cho sơ đồ khái niệm không có trên màn hình Excel: quy trình, hình xương sống Chuỗi C, viên gạch, trục số thống kê, thẻ số KPI.
- Chưa chụp được thì để khung chờ ảnh ghi rõ **[CHỤP]**: nội dung, file, sheet, ô; liệt kê trong bảng "Danh sách ảnh cần chụp" của kịch bản. Không lặng lẽ thay bằng hình vẽ.

**Buổi nào cũng phải có ảnh minh họa** (Course Plan, nguyên tắc 2 và 3):
- Mỗi slide **CÔNG CỤ** có ít nhất một ảnh chụp (hoặc khung [CHỤP] khi chưa có ảnh). Slide KHÁI NIỆM có demo trên Excel nên có ảnh; slide BÌA, CHIA PHẦN, QUIZ, THỰC HÀNH không bắt buộc.
- Mỗi mục công cụ trong handout có ít nhất một ảnh ở những chỗ giao diện hoặc kết quả trên màn hình giúp hiểu hơn bảng chữ (hộp thoại, vùng tràn, định dạng có điều kiện, kết quả trên dữ liệu case…).
- Khi soạn một buổi mới, lập danh sách ảnh ngay từ đầu, cùng lúc với kịch bản, không để đến cuối.

**Quy ước chèn ảnh:**
- Thư mục: `Materials/B<n>/Images/`. Tên file: `S<số slide 2 chữ số>_<chủ_đề>.png` cho slide (nhiều ảnh cùng slide thì thêm a, b: `S07a_…`), `H<số thứ tự 2 chữ số>_<chủ_đề>.png` cho handout. PNG, chụp Excel 365 Windows, zoom 100%.
- `_DANH_SACH_ANH.md` trong thư mục đó có hai bảng Deck và Handout, cột: Tên file · Nội dung cần chụp · File · sheet · vùng · Slide/Mục. Bảng Deck trùng với bảng "Danh sách ảnh cần chụp" trong kịch bản. Ảnh cho handout chụp trên bản `_HocVien` của file Demo để tên sheet khớp file học viên nhận.
- Script dựng slide (`build_slides_b<n>.py`) và handout (`build_docs…py`) **tự chèn** ảnh có trong thư mục vào đúng khung: giữ tỉ lệ, canh giữa khung, viền hairline, không bo góc. Thiếu ảnh thì giữ khung [CHỤP] ghi tên file cần lưu, và script in ra danh sách khung còn thiếu.
- **Chân slide:** ghi file demo chứa ảnh, dạng "Ảnh: Demo/B2_Demo_Lookup.xlsx, sheet Demo_XLOOKUP (cột B)", kèm ghi chú nội dung nếu cần. **Không** ghi trích dẫn tài liệu PDF nguồn ("Formulas PDF p…", "Statistics PDF p…") trên slide; số trang PDF chỉ để trong kịch bản (`[PDF p…]`) cho người soạn. Không để nhãn sản xuất như [VẼ], [CHỤP] trên slide đã có ảnh; vùng chụp chi tiết (file · sheet · vùng → tên file ảnh) nằm trong khung [CHỤP], biến mất khi ảnh đã chèn.
- Không chèn hay sửa ảnh bằng tay trong `.pptx` / `.docx`: lần dựng lại sau sẽ ghi đè.
- Thêm ảnh xong: chạy lại script dựng slide → script handout → xuất PDF bằng Word.
- Trước khi phát tài liệu cho học viên: deck và handout PDF **không còn khung [CHỤP]**. Còn thì báo người dùng danh sách ảnh thiếu thay vì phát.
- Deck B1 dựng bằng `build_slides_b1.py` từ 10/12/2026, ảnh slide theo tên `S<số>_…` như các buổi khác; ảnh handout B1 giữ tên cũ `H01…H07`. Khuôn chung của deck B1–B7 là `Materials/Design/MCI_Deck_Khuon.pptx` (bản chép deck B1 cũ), không dựng lại từ `Slide_B1.pptx`.

## Infographic tóm tắt buổi

- Buổi nào cũng xuất một infographic tóm tắt: `Handout/B<n>_Infographic_TomTat.png` (A4 dọc, in được). Phát **riêng**, không chèn vào handout.
- Nguồn: `2_Dataset/_generator/infographic_b<n>.html`, dựng bằng `python3 _generator/build_infographic.py B<n>`. Sửa HTML rồi dựng lại, không sửa ảnh PNG. Lấy `infographic_b1.html` làm khuôn (Design System, cùng bố cục).
- Nội dung: câu hỏi mở buổi, vị trí buổi trong quy trình BI và 7 viên gạch, các mục công cụ chính (tên công cụ, phím tắt, lỗi hay gặp), khối số liệu để học viên tự đối chiếu file, câu insight cuối buổi, việc trước buổi sau (bài tập về nhà bắt buộc) và câu hỏi buổi sau.
- Số liệu trên infographic lấy từ file Answer / meta của buổi, không gõ tay; phải khớp kịch bản và handout. Buổi có `_generator/build_b<n>_meta.json` thì HTML viết `{{khóa|n}}` (số) hoặc `{{khóa|pct}}` (phần trăm), script tự điền (xem `infographic_b2.html`).
- Làm sau khi kịch bản và handout đã chốt; mỗi lần sửa kịch bản hay handout thì rà lại infographic và dựng lại. Liệt kê trong bảng "File dùng trong buổi" của kịch bản.

## Sửa file Excel đã lưu bằng Excel

File đã được mở và lưu bằng Excel (ví dụ file Answer) có Data Validation trỏ sang sheet khác, lưu trong `extLst`. openpyxl sẽ **xóa** phần này khi ghi lại. Muốn sửa thì dùng chính Excel (AppleScript), hoặc dựng lại file bằng script trong `_generator/`.

## Dựng tài liệu một buổi (Mac ↔ Windows)

Mac chạy mọi script dựng; Windows chỉ chụp ảnh (và chạy lệnh ghi "CHỈ WINDOWS" trong `2_Dataset/README.md`, ví dụ `build_b4.py`). Ảnh vào khung bằng cách chạy lại script dựng, không dán tay. Phiên chính điều phối các agent theo thứ tự:

0. `script-writer` (`.claude/agents/script-writer.md`) khi soạn hoặc sửa kịch bản và `build_slides_b<n>.py`; chạy trước mọi bước dưới đây.
1. `session-builder` chế độ `khung` (`.claude/agents/session-builder.md`): dựng dữ liệu, deck, handout; trả về danh sách khung [CHỤP] còn thiếu, nhóm theo file nguồn.
2. `screenshot-capturer` (`.claude/agents/screenshot-capturer.md`): người dùng bật `_capture/watcher.ps1` trên Windows trước; agent chụp, cắt, tự kiểm, lưu PNG vào `Materials/B<n>/Images/`. Ảnh cần mở hộp thoại hay Query Editor thì agent trả hướng dẫn để người dùng dựng trạng thái, rồi gọi lại agent để chụp.
3. `session-builder` chế độ `chot`: sao lưu, dựng lại deck, handout → PDF, infographic; kiểm tra không còn [CHỤP].
4. `consistency-checker` (mục dưới).

Quy trình đầy đủ cả buổi (rà mạch, soạn, dựng file bằng Excel, kiểm số bằng Cowork, chụp, chốt, rà): skill `.claude/skills/soan-buoi-mci/SKILL.md`.

Bước 2 và 3 làm được theo từng đợt ảnh. Trước khi agent ghi `.pptx` / `.docx`, hỏi người dùng đã đóng các file đó trên cả Mac và Windows chưa.

## Chấm bài tập về nhà

Bài học viên nộp tải về `1_Sessions/B<n>_…/Homework/Bai_nop/`, rồi gọi agent `homework-grader` (`.claude/agents/homework-grader.md`). Agent chấm theo De_bai và file `_Answer` bằng script `2_Dataset/_generator/grade_b<n>.py`, ghi nhận xét từng học viên, `Tong_hop_B<n>.csv` và `Bao_cao_lop_B<n>.md` vào `Homework/Cham_bai/`. Không sửa file học viên nộp.
- **Điểm số làm tròn thành số nguyên** (integer) ở mọi nơi: nhận xét, `Tong_hop_B<n>.csv`, báo cáo lớp.
- **Phần viết insight là optional, tính điểm cộng:** không viết không bị trừ; có viết +0,5; đủ ba thành phần và số khớp +1. Điểm chính (thang 10) chỉ tính việc bắt buộc; tổng không quá 10, cộng xong mới làm tròn.
- **Nhận xét có ảnh minh họa đối chiếu bài nộp với đáp án.** Mỗi lỗi chính nêu trong nhận xét kèm một cặp ảnh chụp Excel 365 Windows (zoom 100%): ảnh "bài của bạn" chụp từ file trong `Bai_nop/`, ảnh "đáp án" chụp từ file `_Answer`, cùng sheet và vùng để học viên so được ngay. Ô cần nhấn mạnh tô viền trên **bản sao** của file, không sửa file gốc của học viên. Lỗi chỉ có một phía (ví dụ bài thiếu sheet) thì chụp phía có và ghi rõ. Ảnh lưu `Cham_bai/<Học viên>/Images/NX<số thứ tự 2 chữ số>[a|b]_<chủ_đề>.png` (a = bài nộp, b = đáp án); chưa chụp được thì liệt kê trong `Cham_bai/_DANH_SACH_ANH_NX.md`, không bỏ qua. Dựng PDF bằng `python 2_Dataset/_generator/build_nhanxet_pdf.py B<n>`; PDF phát cho học viên không còn khung chờ ảnh.

- **Khuyến khích chấm bằng Claude Cowork.** Học viên viết insight trong text box (shape nổi trên sheet), mà script Python (openpyxl) chỉ đọc được ô, không đọc được text box, nên phần insight bị bỏ sót. Cowork đọc được cả text box. Nên để Cowork chấm cả bài (số liệu lẫn insight), đối chiếu với De_bai và file `_Answer`; không chấm riêng bằng script.

## Văn phong tiếng Việt

Skill dùng chung: `.claude/skills/viet-van-phong-mci/SKILL.md` (kèm `references/`). Ba agent đọc nó trước khi viết hoặc kiểm chữ:
- `homework-grader` viết nhận xét học viên (sắc thái đào tạo, xưng "bạn") và báo cáo lớp (nội bộ, khách quan), hai lượt.
- `consistency-checker` kiểm văn phong ở mục K, chỉ báo cáo.
- `session-builder` viết báo cáo cuối theo skill và quét tell trên deck và PDF vừa dựng, chỉ báo.

Quy ước đã chốt: giữ ký hiệu `→` trong `(→ demo …)` và `·` trong chân slide, không coi là tell; không đụng công thức, tên hàm, địa chỉ ô, tên file/sheet, mã dữ liệu; không dùng "tay nghề" (dùng "cách làm", "tư duy làm"). Sửa văn phong trong kịch bản thì dựng lại deck → handout theo quy trình ở mục trên.

## Rà soát tính nhất quán

Trước khi phát tài liệu của một buổi, hoặc sau khi sửa nhiều file, gọi agent `consistency-checker` (`.claude/agents/consistency-checker.md`) để đối chiếu Course_Plan, kịch bản, deck, handout, demo, practice và homework. Agent chỉ báo cáo, không sửa file.

<!-- claude-reflect: learned rules (saved from the band; edit freely) -->
## Team làm video hướng dẫn BTVN

Video hướng dẫn bài tập về nhà (`1_Sessions/B<n>_…/Homework/Video_mau/`) làm bằng **phiên chính điều phối + 2 subagent chỉ đọc**; giọng, quay, dựng là script, không phải agent.
- `script-reviewer` (`.claude/agents/`): rà `loi_doc.txt` bằng ngữ cảnh mới, đối chiếu file Excel đáp án và `nhap_s*.ps1`; tối đa 2 vòng, **trước** khi tạo giọng. Báo cáo kết thúc bằng dòng `KẾT QUẢ:`.
- `frame-qa`: rà khung hình **một clip** sau khi dựng; chạy song song n1…n8. Bảng lỗi: thời điểm · loại lỗi (dai_den, khoanh_lech, hop_thoai_cat, cua_so_la, chu_sai) · ảnh · chỗ sửa trong `edit_map.json`.
- Phiên chính viết lời đọc, chạy tạo giọng, quay, dựng và sửa theo báo cáo. Skill: `giong-leo-mci`, `quay-excel-video`, `dung-video-edit-map`, `viet-van-phong-mci`.
- Lệnh: `/video-btvn B<n> [v<k>]` chạy cả dây chuyền (dừng chờ người dùng duyệt lời đọc); `/video-qa B<n> v<k>` chỉ rà khung hình bản đã dựng.
- Hook (`.claude/hooks/`, tự kiểm bằng `python .claude/hooks/test_hooks.py`): chặn quay khi Excel đang mở hoặc `Raw/` còn clip cũ; lint `edit_map.json` sau khi sửa; `loi_doc.txt` phải LF; đủ wav sau khi tạo giọng; báo cáo agent phải có dòng `KẾT QUẢ:`.
- Hai cổng người duyệt: lời đọc (trước khi tạo giọng) và xem lần cuối cả video (nghe phát âm tiếng Anh).
- Không ghi đè bản đã xuất (đặt `v<k+1>`); clip cũ chuyển vào `Raw_cu/`, không xóa.

## Learned rules
- When making student slides, create only one slide per session.
- For this project's slides, put each formula on its own indented line: bold blue column name, red Consolas formula text, and split long formulas across lines.
- Do not add an @ prefix before Excel function names; write formulas like =RANK.EQ(F12,$F$5:$F$16,0).
- In homework grading reports, show the scale-to-10 conversion calculation explicitly next to the raw score, so students don't misread the total.
- Present homework grades as plain points in score tables; do not add weighting or scale-to-10 conversion rows.
<!-- end claude-reflect -->
