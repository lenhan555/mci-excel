---
name: soan-buoi-mci
description: Quy trình soạn hoặc sửa một buổi của khóa MCI Excel từ đầu đến khi phát tài liệu: rà mạch, viết kịch bản, dựng file demo/đáp án bằng Excel, kiểm số bằng Cowork, chụp ảnh, chốt deck/handout, rà nhất quán. Dùng khi người dùng nói "soạn buổi B<n>", "sửa buổi B<n>", "nối mạch B<n>", "quy trình soạn bài", hoặc khi một buổi cần sửa nhiều loại file cùng lúc.
---

# Quy trình soạn một buổi (MCI Excel)

Phiên chính **điều phối**, không tự làm thay agent. Mỗi giai đoạn có đầu ra rõ; không sang giai đoạn sau khi giai đoạn trước còn việc treo. Nguyên tắc gốc: học viên không được gặp thứ chưa từng được giới thiệu (xem `AGENTS.md`, mục "Mạch xuyên suốt").

## Ai làm việc gì

| Việc | Ai | Lý do |
|---|---|---|
| Viết kịch bản, `build_slides_b<n>.py`, handout, README | `script-writer` | file văn bản/script, phải đồng bộ cả repo |
| Dựng `.pptx`/`.docx`/PDF, infographic, `_HocVien` | `session-builder` | chạy script có sẵn |
| Dựng file có Power Query/Pivot/Data Model (`build_b<n>.py`, COM) | người dùng chạy trên Windows | cần Excel thật |
| Đọc Applied Steps/mã M/Pivot/text box, chạy Refresh thật, kiểm số, dọn query thừa, chấm bài | **Cowork / add-in Excel** | Codex không đọc được PQ và text box |
| Chụp ảnh | `screenshot-capturer` (+ người dùng dựng trạng thái hộp thoại) | cần `watcher.ps1` |
| Rà nhất quán | `consistency-checker` | chỉ đọc, báo cáo |

## Các giai đoạn

**0. Mở đầu: lấy sự thật từ file thật**
- Nếu buổi đã có file Answer/demo: nhờ Cowork đọc Applied Steps, Pivot, số liệu thật (prompt mẫu: liệt kê Applied Steps của query chính, ba cột đầu của Pivot, số dòng). Dán kết quả cho phiên chính. Kịch bản viết theo file thật, không theo trí nhớ.
- Hỏi người dùng các quyết định còn mở trước khi viết (ví dụ: dạy tham số hay không, dùng file nào làm mốc).

**1. Rà mạch (`consistency-checker`)**
- Gọi trước khi sửa lớn để có danh sách chỗ đứt mạch: đối tượng dùng mà chưa giới thiệu, hẹn đầu buổi thiếu, file practice/homework lạ, lệch giữa kịch bản và deck.
- Đưa người dùng đọc, chốt hướng sửa.

**2. Soạn (`script-writer`)**
- Giao kèm: báo cáo giai đoạn 0 và 1, các quyết định đã chốt.
- Đầu ra: kịch bản, `build_slides_b<n>.py`, `build_docs_b<n>.py`, script dựng demo/đáp án, README, Course_Plan (nếu được phép) đã sửa và khớp nhau; sổ "lần đầu xuất hiện"; danh sách ảnh cần chụp; danh sách việc phải làm trên Windows/Excel.
- Agent không dựng file Office.

**3. Dựng file cần Excel (Windows)**
- Người dùng chạy lệnh ghi "CHỈ WINDOWS" trong `2_Dataset/README.md` (ví dụ `python 2_Dataset\_generator\build_b4.py --demo`). Đóng file Excel liên quan trước khi chạy.
- Đáp án có query/sheet thừa: dựng lại bằng script, hoặc nhờ Cowork xóa tay trong Excel (sao lưu trước, không dùng openpyxl).

**4. Kiểm số bằng Cowork**
- Cowork mở bản chép của file demo/đáp án, chạy Refresh thật, đối chiếu số trong lời giảng, Huong_dan, `Kiem_tra`, rồi dọn lại trạng thái ban đầu.
- Lệch (tên bước, thứ tự, số): quay về giai đoạn 2 sửa kịch bản hoặc script dựng, không sửa tay file đầu ra.

**5. Chụp ảnh (`screenshot-capturer`)**
- Người dùng bật `_capture/watcher.ps1` trên Windows. Ảnh cần hộp thoại hoặc Query Editor thì người dùng dựng trạng thái rồi gọi lại.
- Chụp trên file demo/đáp án đã kiểm ở giai đoạn 4.

**6. Chốt (`session-builder` chế độ `khung` rồi `chot`)**
- Trước khi ghi: người dùng xác nhận đã đóng `.pptx`/`.docx` và file Excel liên quan trên cả Mac và Windows.
- Dựng deck, handout → PDF, infographic; không còn khung [CHỤP]. Xem bằng mắt các slide dày chữ (bảng nhiều dòng).

**7. Rà lần cuối (`consistency-checker`) và phát**
- Không còn lỗi **Nghiêm trọng**. Lỗi **Cần sửa** thì nêu cho người dùng quyết.
- Bài tập về nhà: sau buổi, chấm bằng Cowork (đọc cả text box) theo `AGENTS.md`.

## Quy tắc điều phối

- Mỗi lần giao agent, nêu: mục tiêu, báo cáo trước đó, quyết định đã chốt, điều **không** được làm (ví dụ không dựng `.pptx`).
- Agent báo "việc còn lại" thì phiên chính chuyển nó cho đúng người (Windows, Cowork, người dùng) kèm prompt hoặc lệnh cụ thể. Không để việc nằm lại trong báo cáo.
- Quyết định sư phạm (thêm/tách slide, đổi file mốc, bỏ/sửa file lạ) hỏi người dùng, kèm khuyến nghị.
- Mỗi lần kịch bản đổi, nhớ cả chuỗi phụ thuộc: deck, handout, demo, practice, homework, infographic, README, bảng thời lượng.
