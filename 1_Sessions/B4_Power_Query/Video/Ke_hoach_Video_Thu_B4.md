# Kế hoạch video thử B4: sửa kiểu dữ liệu bằng Using Locale

Ngày lập: 15/10/2026. Trạng thái: kế hoạch để duyệt, chưa quay hoặc dựng video.

## 1. Mục tiêu và phạm vi

Làm một video thử khoảng 2–3 phút: học viên xem và làm lại được thao tác nhập CSV, sửa kiểu ngày và đơn giá bằng Using Locale. Bản thử dùng Excel trên Mac theo đề xuất của người dùng, ghi rõ nền tảng ở đầu video. Thời lượng là mục tiêu biên tập, được tăng nếu cần giữ đủ bước.

Chưa chốt làm toàn bộ thực hành hay bài tập về nhà B4. Đoạn thử dùng dữ liệu thực hành để đánh giá cách trình bày; không đồng nghĩa đã chọn phạm vi toàn bài. Bản chính thức theo chương trình Windows cần quay lại các cảnh khác giao diện và kiểm thử toàn luồng, đặc biệt From Folder, Data Model và Refresh Pivot.

Phạm vi đã được giao trong lượt này: cài hai skill ECC và viết kế hoạch. Chưa cài công cụ dựng, mở workbook, ghi màn hình, tạo giọng đọc, gọi dịch vụ trả phí hoặc phát tài liệu.

## 2. Skill và công cụ theo từng việc

| Việc | Skill | Cách dùng trong dự án |
|---|---|---|
| Kiểm dữ liệu và viết lời đọc | `viet-van-phong-mci` | Dựa trên kịch bản hiện hành; giữ nguyên tên công cụ, cột và số liệu. Lời đọc ngắn, nói cùng người học. |
| Lập danh sách cảnh, cắt bản quay | `video-editing` từ ECC | Dùng footage thật, lập danh sách đoạn giữ/cắt có mốc thời gian, giữ bản quay gốc. |
| Dựng lớp chú thích và phụ đề | `remotion-video-creation` từ ECC | Tạo mẫu có số bước, tiêu đề công cụ, vùng nhấn, phụ đề và lời đọc; dựng lại được từ nguồn. |
| Ảnh đối chiếu khi làm bản Windows | `mci-screenshot-capturer` | Chụp Excel Windows thật khi cần bằng chứng tĩnh; không dùng skill này như công cụ quay video hoặc chụp Mac. |
| Rà nội dung trước khi phát | `mci-consistency-checker` | Đối chiếu kịch bản video với nguồn khóa học; phiên chính xem và nghe MP4 để kiểm phần hình/âm thanh. |

Hai skill ECC đã cài tại `~/.codex/skills/video-editing/` và `~/.codex/skills/remotion-video-creation/`, gồm các file hỗ trợ đi kèm. Skill là hướng dẫn, không tự cài ứng dụng hay cấp khả năng điều khiển Excel.

Công cụ dự kiến: OBS đã có trên Mac để quay; FFmpeg để cắt chính xác; Remotion để ghép footage, chú thích và âm thanh; CapCut đã có để tinh chỉnh nếu thực sự cần. FFmpeg/Remotion phải kiểm tra môi trường trước khi triển khai. Không cài toàn bộ chuỗi dịch vụ mà skill tham khảo nhắc đến. Chưa cần VideoDB, fal.ai, Manim hoặc tự động hóa Windows cho bản thử.

Trước khi viết code Remotion, đọc các rule tương ứng: `assets`, `videos`, `sequencing`, `trimming`, `audio`, `fonts`, `measuring-text`, `import-srt-captions`. Kiểm API theo phiên bản thực tế lúc triển khai.

## 3. Dữ liệu và nguồn đối chiếu

Đường dẫn trong bảng tính từ `1_Sessions/B4_Power_Query/`.

| Nguồn | Vai trò |
|---|---|
| `Practice/Data_Sales/Sales_2025-01.csv` | CSV thô của đoạn thử. |
| `Slide_Script_B4.md`, slide 9, 11, 12 | Thứ tự nhập dữ liệu, nhận diện lỗi và Using Locale. |
| `../../2_Dataset/_generator/build_b4_meta.json`, mục `files.Sales_2025-01.csv` | Mốc số liệu để đối chiếu. |
| `../../Course_Plan.md`, phần Buổi 4 | Mục tiêu học và yêu cầu đối soát. |
| `../../Materials/Design/MCI_Excel_BI_Design_System.md` | Font, màu, bố cục chú thích. |

Kiểm trực tiếp bằng Python `csv` ngày 15/10/2026, chỉ đọc file:

| Chỉ tiêu | Kết quả từ CSV | Ý nghĩa khi quay |
|---|---:|---|
| Dòng dữ liệu, không tính tiêu đề | 2.726 | Đoạn thử chưa Remove Duplicates nên vẫn giữ số này. |
| Ngày có phần ngày từ 13 trở đi | 1.735 | Dự kiến lỗi nếu ép Date theo English (United States); phải xác nhận trên Excel. |
| Dòng có Unit_Price = `19.000` | 409 | Có đủ dữ liệu minh họa giá đúng là 19.000 đồng. |
| Dòng có Order_Date = `02/01/2025` | 65 | Dùng để phân biệt ngày 2 tháng 1 với ngày 1 tháng 2. |

Số trên chỉ xác minh nội dung CSV, chưa chứng minh Excel Mac đã chạy đúng thao tác. Không đưa 2.725 dòng hoặc doanh thu 425.850.000 vào kết quả đoạn thử: các mốc đó thuộc chặng làm sạch tiếp theo.

## 4. Chặng thực hiện và điều kiện chuyển bước

| Chặng | Công việc | Đầu ra / điều kiện đạt |
|---|---|---|
| A. Duyệt kế hoạch | Chốt bản thử, cách thu lời đọc và nhịp trình bày | Người dùng đồng ý chuyển sang sản xuất. |
| B. Kiểm tra Mac | Kiểm phiên bản Excel, Power Query Editor, Using Locale, khả năng điều khiển GUI và quyền ghi màn hình | Nhập CSV và sửa ngày/giá được trên bản sao; quay thử 10 giây, mở lại thấy đúng cửa sổ và con trỏ. |
| C. Soạn và chạy thử | Hoàn thiện kịch bản từng click dựa trên UI thật; làm lại từ đầu một lượt | Có thao tác và trạng thái trước/sau cho từng cảnh; không bỏ qua hộp thoại. |
| D. Quay từng cảnh | Quay 6 cảnh ở mục 5, giữ phần đầu/cuối mỗi take để cắt | Video gốc đọc được chữ, đúng dữ liệu; không dùng hình mô phỏng Excel. |
| E. Dựng thô | Lập danh sách đoạn giữ/cắt; cắt footage; ghép đúng thứ tự | Luồng liền mạch từ dữ liệu thô tới kết quả; khoảng chờ xử lý dài được rút gọn và ghi chú. |
| F. Chú thích và âm thanh | Dựng mẫu Remotion, lời đọc, phụ đề; căn thời gian theo footage đã chọn | Các lớp không che menu/ô đang dùng; nghe rõ tên công cụ và đơn vị. |
| G. Kiểm và duyệt mẫu | Chạy theo video từ đầu; xem/nghe toàn MP4; ghi điểm chưa đạt | Bạn đánh giá chữ, tốc độ, giọng đọc và khả năng làm theo. |

Nếu chặng B không đạt: ghi rõ bước bị chặn. Ưu tiên chuyển phần quay sang Windows, hoặc người dùng thực hiện thao tác còn công cụ ghi hình. Không biến footage thành mô phỏng click, không thay Power Query bằng thao tác khác rồi gọi là cùng bài. Không hứa tự động quay toàn bộ trước khi kiểm chứng GUI.

## 5. Bản phân cảnh đề xuất

Mốc thời gian dự kiến, chưa phải mốc cắt thật. Tên menu cần đối chiếu trên Excel Mac trước khi chốt lời đọc. Dùng query tập `Sales_T1` trên workbook riêng.

| Cảnh | Thời gian | Thao tác/hình cần quay | Lời đọc mẫu | Mốc kiểm |
|---|---|---|---|---|
| 01. Mục tiêu | 00:00–00:12 | Tiêu đề và CSV nguồn; nhãn “Bản thử trên Excel Mac” | “Mình sẽ nhập file bán hàng tháng 1 và đổi kiểu ngày, đơn giá theo cách viết của dữ liệu Việt Nam.” | Hiện tên file; không giới thiệu đây là bài B4 đầy đủ. |
| 02. Nhập CSV | 00:12–00:40 | Get Data, chọn CSV tháng 1, Transform Data, đổi tên query thành Sales_T1 | “Bạn chọn file tháng 1 rồi mở Transform Data. Mình đặt tên query là Sales_T1 để phân biệt với query gộp cả thư mục ở phần sau.” | Tiêu đề cột đúng, dữ liệu phân cột đúng; xác nhận 2.726 dòng khi chạy thử. |
| 03. Bỏ kiểu tự đoán | 00:40–00:58 | Applied Steps; xóa Changed Type tự động nếu có, giữ Source và Promoted Headers | “Nếu có bước Changed Type tự động, mình xóa bước đó trước. Sau đó mình chọn kiểu dữ liệu và locale rõ ràng cho từng cột.” | Không giả định máy nào cũng xuất hiện lỗi ngay khi nhập. |
| 04. Sửa ngày | 00:58–01:45 | Order_Date: Using Locale, Date, English (United States) để minh họa; xóa bước sai; đổi lại Date, Vietnamese (Vietnam) | “Đọc tháng trước sẽ làm các ngày từ 13 trở đi báo lỗi. Mình xóa bước đổi kiểu sai, rồi chọn Date và Vietnamese (Vietnam). Ngày 02/01 phải được hiểu là ngày 2 tháng 1.” | Khi thống kê đủ tập dữ liệu: dự kiến 1.735 lỗi ở trạng thái sai; trạng thái đúng không lỗi. Giữ đủ thời gian đọc hộp thoại. |
| 05. Sửa đơn giá | 01:45–02:25 | Unit_Price: Using Locale, Whole Number, Vietnamese (Vietnam); chọn dòng có giá gốc 19.000 | “Cột Unit_Price dùng dấu chấm để ngăn hàng nghìn. Bạn chọn Whole Number và Vietnamese (Vietnam). Giá này phải có giá trị mười chín nghìn đồng.” | Giá trị số 19000; cách hiển thị dấu ngăn nghìn tùy máy. Không đọc thành 19 đồng. |
| 06. Kiểm và dừng làm theo | 02:25–02:50 | Khung Applied Steps, cột ngày và giá, ba tiêu chí tự kiểm | “Bạn dừng video và kiểm lại: ngày đúng ý nghĩa, đơn giá đúng giá trị, số dòng vẫn giữ nguyên. Mình mới sửa kiểu dữ liệu, chưa xóa dòng trùng.” | Không còn lỗi ở hai cột; giữ 2.726 dòng; cho người học điểm dừng. |

Nếu cần đếm lỗi bằng Count Rows hoặc dùng bộ lọc để chỉ ra một dòng, thực hiện trên nhánh kiểm riêng hoặc xóa bước kiểm sau khi xem. Bật thống kê toàn bộ dữ liệu nếu dùng Column quality để phát biểu số lỗi; không suy từ 1.000 dòng xem trước. Nếu Mac thiếu một nút, ghi nhận trước khi sửa phân cảnh.

## 6. Thiết kế và lời đọc

- Đầu ra dự kiến: MP4 16:9, 1920 x 1080, 30 fps; phụ đề tiếng Việt SRT riêng và bản có phụ đề hiển thị. Đây là cấu hình đề xuất, chưa có file render.
- Arial, navy `#203864`; tên công cụ đỏ `#C00000`; vùng nhấn xanh `#3398DA`, theo Design System. Khung ảnh vuông, viền mảnh. Chữ có dấu tiếng Việt phải kiểm trong file xuất.
- Nhãn bước cố định, phụ đề tối đa hai dòng. Dành vùng phụ đề riêng nếu vùng dưới Excel đang có thông tin cần đọc.
- Ghi hình ở zoom 100% khi có thể; phóng vùng cần xem ở khâu dựng từ footage đủ nét. Trước khi crop, giữ cảnh toàn cửa sổ để người học biết vị trí menu.
- Không tăng tốc thao tác chọn menu, nhập giá trị hoặc xác nhận hộp thoại. Khoảng dừng để học viên nhìn kết quả không tự động bị cắt như khoảng lặng thừa.
- Ưu tiên lời đọc tiếng Việt, không nhạc nền cho bản thử. Chưa chọn người đọc hoặc dịch vụ TTS. Nếu chọn giọng tổng hợp, thử một đoạn ngắn với “Using Locale”, “Sales_T1” và “mười chín nghìn” trước.
- Có thể dựng bản thô chỉ có chú thích trước; không coi bản này là bản hoàn chỉnh có thuyết minh. Chỉ căn phụ đề cuối sau khi có âm thanh thực tế.

## 7. Tổ chức file khi được duyệt sản xuất

Hiện chỉ tạo file kế hoạch này. Các vị trí dưới đây là dự kiến:

| Vị trí trong Video/ | Nội dung |
|---|---|
| `Script/B4_Locale_Kich_ban.md` | Kịch bản đã đối chiếu UI và lời đọc. |
| `Working/` | Bản sao CSV và workbook dùng quay; không ghi đè Practice hoặc Answer. |
| `Raw/` | Footage gốc, đặt tên theo cảnh và lần quay. |
| `Audio/` | Lời đọc gốc và bản đã xử lý. |
| `Edit/cuts.csv` | File nguồn, thời điểm vào/ra và lý do giữ/cắt. |
| `Remotion/` | Nguồn dựng, cấu hình cảnh, phụ đề và liên kết media. |
| `Exports/` | Bản xem thử theo phiên bản; MP4, SRT. |
| `QA/` | Ảnh kiểm, số liệu trước/sau, lỗi cần sửa và kết quả duyệt. |

Nếu sau này tạo workbook demo để phát hoặc tái sử dụng trong buổi, dựng bằng generator của dự án và theo quy ước Demo/_HocVien. Workbook trong Working chỉ phục vụ sản xuất, không phát học viên.

## 8. Điều kiện nghiệm thu

- [ ] Thao tác được chạy lại từ CSV gốc trên đúng nền tảng ghi ở video.
- [ ] Ngày và giá đúng ý nghĩa; số dòng khớp phạm vi đã thực hiện.
- [ ] Không có bước bấm hoặc nhập giá trị quan trọng bị cắt mất.
- [ ] Chữ đọc được ở mức xem thông thường; chú thích không che thao tác.
- [ ] Phụ đề khớp lời đọc, không sai tên công cụ hoặc đơn vị; âm thanh không mất đoạn hay méo.
- [ ] Xem/nghe toàn bộ đúng MP4 xuất cuối, không chỉ preview trong trình dựng.
- [ ] Nguồn dựng và media liên kết còn đủ; có thể render lại.
- [ ] File khóa học gốc không bị thay đổi; không có đường dẫn cá nhân hoặc cửa sổ ngoài bài lọt vào bản phát.
- [ ] Rà nhất quán nội dung trước khi phát; bạn duyệt bản thử.

## 9. Quyết định còn mở

1. Giọng đọc: người dùng thu, hay thử giọng tổng hợp sau khi chọn dịch vụ.
2. Quay trên Mac sau kiểm tra môi trường, hay chuyển sang Windows nếu thao tác không phù hợp.
3. Sau bản thử: làm toàn bộ thực hành, bài tập về nhà, hoặc cả hai. Nếu làm thực hành, giữ mạch bản sao đáp án B3, dựng query, PV_Refresh và thêm tháng 4; không bắt đầu bằng đáp án B4 đã có tháng 4.

Bước tiếp theo sau khi bạn duyệt: kiểm tra Excel Mac và quay thử 10 giây để xác nhận khả năng thao tác, độ nét và quyền ghi màn hình. Chưa triển khai bước này trong lượt cài skill và lập kế hoạch.
