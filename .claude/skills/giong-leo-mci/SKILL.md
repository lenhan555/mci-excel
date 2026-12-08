---
name: giong-leo-mci
description: Tạo giọng đọc AI "Leo" (giọng thật của giảng viên, clone trong VoiceStudio cục bộ) cho video hướng dẫn bài tập về nhà và video khác của khóa MCI Excel. Gồm 3 sắc thái (ấm áp, giảng giải, nhấn mạnh), quy tắc viết lời đọc để đọc đúng tên riêng và tên sheet, script tạo giọng theo từng đoạn, và cách đo giọng AI so với giọng thật. Dùng khi người dùng nói "tạo giọng", "lồng tiếng", "giọng Leo", "voice", "đọc lời video", "tạo audio cho video B<n>", hoặc khi làm video BTVN của một buổi mới.
---

# Giọng Leo cho video khóa MCI Excel

Đã chốt ngày 13/11/2026 trên video BTVN B1 (`1_Sessions/B1_Nen_tang_Excel_Du_lieu/Homework/Video_mau/`). Pipeline dựng video (quay, zoom, phụ đề, nhạc) nằm ở thư mục đó (`Script/dung_video.py`); skill này chỉ lo **giọng**.

## 1. Thành phần

| Thứ | Ở đâu |
|---|---|
| VoiceStudio cục bộ | `http://127.0.0.1:3900`, engine `omnivoice`, GPU GTX 1650. Phải đang mở app. |
| 3 profile clone | `Leo_am` (599358d4), `Leo_giang` (5053c6e4), `Leo_nhan` (0b15db66). Tìm theo **tên** qua `GET /profiles`, đừng ghi cứng mã. |
| Mẫu ghi âm gốc + lời mẫu | `mau/Leo_*.m4a` (gốc), `mau/cat/Leo_*.wav` (**đã cắt lặng hai đầu, là audio đang nạp trong profile**), `mau/ref_text_3_mau.json`, kịch bản ghi `mau/Kich_ban_ghi_mau.md` |
| Script tạo giọng | `scripts/tao_giong.py` |
| Script đo giọng | `scripts/do_giong.py` |

**Sắc thái** (đã đo trên mẫu thật):
- `am`: ấm áp, mời gọi. Dùng cho lời chào và lời kết.
- `giang`: giảng giải, chậm, rõ từng bước. Dùng cho thao tác (phần lớn các đoạn).
- `nhan`: nhấn mạnh, hào hứng. Dùng cho con số, phát hiện, kết quả khớp, câu "vì sao".

Profile cũ (`Leo (ghi âm sạch)`, `Leo (giọng thật)` v1–v3, `Nam Đọc Tin`) đọc kiểu tin tức, nghe robot và cụt âm cuối. Không dùng.

## 2. Đầu vào của một video

Trong thư mục `Video_mau/` của buổi:
- `Script/loi_doc.txt`: mỗi dòng `id|lời đọc|phụ đề`. **Cột 2 là chữ để giọng đọc**, cột 3 là phụ đề hiện trên hình. `dung_video.py` lấy cột cuối làm phụ đề, nên không đổi định dạng này.
- `Script/kieu_doc.json`: `{"kieu": {"s0": "am", "s1a": "nhan", …}}`. Đoạn thiếu trong file sẽ dùng `giang`.

Tạo `kieu_doc.json` bằng một đoạn Python từ danh sách id: `am` cho đoạn đầu và cuối, `nhan` cho đoạn mở mỗi việc ("Việc n: …"), đoạn kiểm tra ra số, đoạn giải thích vì sao; còn lại là `giang`.

## 3. Quy tắc viết lời đọc (cột 2)

Giọng đọc đúng chữ được viết. Viết theo **cách giảng viên nói**, còn phụ đề (cột 3) giữ tên thật:

| Loại | Viết ở cột 2 | Ví dụ |
|---|---|---|
| Số | Bằng chữ | `1.919` → "một nghìn chín trăm mười chín"; `HD2504` → "hát đê hai năm không bốn" |
| Chữ viết tắt đọc từng chữ cái | Phiên âm, tách âm | `MCI` → "Em Xi Ai"; `BTVN` → "bê tê vê en"; `DMY` (tên lựa chọn tiếng Anh trên màn hình) → "đi em oai", đọc kiểu Anh, không lai "đê em uai"; `HD` → "hát đê" |
| Tên sheet tiếng Việt không dấu | Đọc thành tiếng Việt có dấu, **thêm chữ "sheet"** khi đứng một mình để không bị hiểu là động từ | `De_bai` → "sheet đề bài"; `Kiem_tra` → "sheet kiểm tra"; `BaoCao_T4_2025` → "sheet báo cáo tháng tư" |
| Tên file dài | Nói ý, đừng đọc nguyên tên; tên thật để ở phụ đề | `B1_BTVN_MCI_Mart_T4_2025` → "file bài tập về nhà Em Xi Ai Mart tháng tư" |
| Tên bảng | Nói "bảng" + tên không tiền tố `tbl`, phần kỳ bằng tiếng Việt. Engine đọc "tblSales" mỗi lần một kiểu ("TPL sales", "TBL CLS"; B3, 28/11/2026) | `tblSales4T` → "bảng Sales bốn tháng" (người dùng duyệt 28/11/2026; B1 trước đó dùng "tblSales tháng tư") |
| Hàm lồng nhau | Gọi tên hàm chữ thường, nói quan hệ lồng | `=COUNTA(UNIQUE(…))` → "hàm count a, bọc ngoài hàm unique" (viết "Count A của UNIQUE" thì engine đọc "account A của eWinix") |
| Viết tắt tiếng Anh có sẵn cách đọc | Viết nguyên chữ in hoa, để engine `auto` đọc | `AOV` → "AOV" (viết "ây ô vi" thì có câu thành "IOV"; "A O V" thành "ALV") |
| Tên cột, nút, menu Excel | Giữ nguyên tiếng Anh, vì học viên thấy đúng chữ đó trên màn hình; **thay `_` bằng khoảng trắng** ở cột 2. Tạo giọng với `--lang auto` (mặc định), không ép `vi`: engine tự nhận từ tiếng Anh nên đọc chuẩn hơn (người dùng nghe so 4 cách và chọn, 15/11/2026) | `Order_Date` → "Order Date"; `Text to Columns`, `OK` |
| Phím tắt | Đọc từng phím bằng chữ | `Ctrl + −` → "Ctrl dấu trừ"; `Ctrl + Shift + ~` → "Ctrl Shift dấu ngã" |
| Địa chỉ ô, vùng | Đọc bằng chữ | `A1:A3` → "A1 hai chấm A3"; `$C$5` → "đô la C đô la năm" |

Trước khi tạo giọng, quét cột 2 tìm từ có `_` hoặc chữ in hoa liền nhau, rồi hỏi người dùng các chỗ chưa có trong bảng trên:
```python
re.findall(r'\b\w*_\w*\b|\b[A-Z]{2,}\w*\b', text)
```
Sửa cột 2 bằng Python, chỉ thay trong cột 2, và lưu bản trước khi sửa (`loi_doc_truoc_sua_<…>.txt`). Có quy tắc phiên âm mới thì thêm vào bảng này.

## 4. Tạo giọng

```bash
PYTHONIOENCODING=utf-8 python .claude/skills/giong-leo-mci/scripts/tao_giong.py --root "<Video_mau>" --only s0,s2b,s8d --out Audio_thu/Leo/thu
```
- Thông số mặc định của script: `num_step=32`, `seed=42`, đọc **từng câu**, tốc độ `am=1.0, giang=1.0, nhan=0.9`, `--pause 0.45`, `--gap-max 0.6`, `--gap-to 0.5`.
  **Nhịp Tuyết** (người dùng chốt 08/12/2026 sau khi nghe thử B5 s0, s1a, s2b ở `Audio_thu/Leo/tuyet2`): đọc chậm, nghỉ dài như giọng Tuyết của Vibi trong video B7 (4,0 âm tiết/s, 5 lần nghỉ/10 s, nghỉ 0,49 s). Thông số cũ: `am=1.2, giang=1.2, nhan=1.05`, `--pause 0.25`, `--gap-max 0.45`, `--gap-to 0.35`; các buổi B1–B5 đã tạo giọng bằng thông số cũ.
- **Hậu xử lý mỗi câu (hàm `trim`), không tắt được:**
  - bỏ âm lạ đầu câu ("i i");
  - rút mọi chỗ ngừng giữa câu dài hơn `--gap-max` xuống `--gap-to` (engine hay ngừng 0,8–1,2 giây ở dấu phẩy, nghe như "đang nói thì dừng");
  - giữ `--pause` giây tiếng nền của chính câu sau làm khoảng nghỉ và 0,12 giây đuôi câu trước (mặc định tổng khoảng 0,57 giây).
  **Không chèn số 0** giữa câu: tiếng nền tắt phụt nghe như bị đứt.
- **Chuẩn âm lượng:** sau khi nối, script nâng mỗi đoạn lên `--lufs -15` (đo ebur128, `volume` + `alimiter`; ra khoảng −16,4 LUFS). Engine trả giọng chỉ khoảng −21 LUFS, trong khi `dung_video.py` để nhạc nền cố định `volume=0.22`. Thiếu bước này, video B1 v6 bản đầu chỉ đạt −21,9 LUFS (video mẫu đã duyệt: −14,2) và nhạc lấn giọng. Bước này không đổi thời lượng đoạn, nên không phải quay lại.
- Audio thô của engine lưu ở `<out>/_tho/<id>_<số câu>.wav`. Muốn đổi cách nối thì xóa `<out>/<id>.wav` rồi chạy lại: script dùng lại audio thô, mất vài giây thay vì vài phút.
- Script bỏ qua đoạn đã có file. Muốn tạo lại một đoạn thì xóa `<id>.wav` của đoạn đó trước.
- **Chậm:** mỗi đoạn mất 2–8 phút, 59 đoạn khoảng 4–5 giờ. Luôn chạy bằng `run_in_background` và chờ thông báo, không poll. Log ở `<out>/tao_giong_v6.log`.
- **Luôn tạo thử 3 đoạn** (một đoạn mỗi sắc thái), gửi file nối để người dùng nghe trước. Chỉ tạo đủ khi người dùng đã duyệt.
- Tạo đủ thì ghi vào `Audio/`, sau khi chuyển bản cũ sang `Audio_cu/<phiên bản>/`. Thời lượng giọng quyết định thời gian quay, nên **tạo giọng trước rồi mới quay**.

## 5. Đo giọng (Claude không nghe được)

```bash
python .claude/skills/giong-leo-mci/scripts/do_giong.py --loi "<Video_mau>/Script/loi_doc.txt" --ids s0,s2b,s8d "<thư mục A>" "<thư mục B>"
```
Script so với 3 mẫu thật:

| Chỉ số | Giọng thật (am / giang / nhan) | Ý nghĩa |
|---|---|---|
| Âm tiết/giây (chỉ tính lúc nói) | 4,9 / 3,7 / 4,5 | Thấp hơn nhiều thì nghe lê thê |
| Độ lên xuống (5–95%) | 6,4 / 6,6 / 12,1 bán cung | Thấp (dưới khoảng 9 ở đoạn nhấn) thì nghe đều đều, giống robot |
| Nghỉ / 10 giây · nghỉ trung bình | 9,4 / 7,1 / 5,5 · 0,38 s | Ít và ngắn (Leo cũ: 1,7 · 0,17 s) là đọc liền, giống robot |
| 50 ms cuối (sau khi bỏ phần đệm) | dưới khoảng −50 dB | Cao hơn khoảng −25 dB là **cụt âm cuối** |
| Khoảng lặng dài nhất trong đoạn (ngưỡng −38 dB) | khoảng 0,4 giây | Trên 0,5 giây là "đang nói thì dừng" |

Nhịp Tuyết (08/12/2026, thông số mặc định hiện tại, B5): ấm 4,6 · giảng 3,9 · nhấn 4,8 âm tiết/giây; nghỉ 0,32–0,42 s. Giọng Tuyết B7 đo cùng script: 4,0 âm tiết/s, lên xuống 7,3 bán cung, 5,0 lần nghỉ/10 s, nghỉ 0,49 s.

Bản thử v6b (13/11/2026, thông số cũ): ấm 4,1 · giảng 3,2 · nhấn 4,4 âm tiết/giây; nghỉ 0,32–0,51 s; âm cuối khoảng −60 dB.

Số đo chỉ để chỉnh thông số, không thay được tai người. Khi cần chắc, đề nghị **nghe mù**: trộn 2–3 câu thu thật với 2–3 câu AI, nhờ 2–3 người chấm từ 1 đến 5 và đoán câu nào là AI.

## 6. Lỗi đã gặp

- **Công cụ MCP `voicestudio` không nhận đường dẫn file** (`OMNIVOICE_MCP_BASE_PATH is not set`). Gọi thẳng HTTP:
  - tạo profile: `POST /profiles` multipart (`name`, `ref_audio`, `ref_text`, `language=vi`, `kind=clone`);
  - tạo giọng: `POST /v1/audio/speech` JSON (`model, input, voice=<id profile>, language, seed, num_step, speed, response_format`);
  - chép lời: `POST /v1/audio/transcriptions` multipart (`file`, `model=whisperx`, `language=vi`).
- **Chỉ dẫn cảm xúc không có tác dụng với giọng clone:** `instruct` báo lỗi 500, `instructions` không đổi gì. Sắc thái chỉ đến từ mẫu ghi âm, vì vậy mới có 3 profile.
- **`ref_text` phải đúng lời đã nói trong mẫu**, không phải kịch bản ghi. Chép bằng whisperx rồi sửa tay chỗ whisper nghe nhầm; số viết bằng chữ. Chỗ nào không chắc thì hỏi người dùng.
- **Whisper bịa câu** ("Hãy subscribe cho kênh…") với đoạn ngắn, và đổi số thành chữ số. Đừng dùng tỉ lệ sai chữ (WER) của whisper để chấm giọng.
- **Python trên Windows in ra cp1252:** chạy với `PYTHONIOENCODING=utf-8`, nếu không, chữ tiếng Việt làm script dừng.
- **Tiếng "i i" ở đầu mỗi đoạn:** do mẫu ghi có 1–2,6 giây lặng kèm tiếng tách ở đầu và cuối. Giọng clone nối tiếp phần cuối của mẫu, nên đầu mỗi câu sinh ra một tiếng ngắn khoảng 0,3 giây, rồi lặng, rồi mới vào lời. Cách sửa: cắt mẫu chỉ còn 0,15 giây trước lời đầu và 0,3 giây sau lời cuối, fade 20 ms, rồi `PUT /profiles/{id}/audio` (multipart `ref_audio`, `ref_text`, `language`). Kiểm: đường năng lượng 50 ms của một câu thử không được có cụm âm → lặng → lời trong 0,6 giây đầu.
- **"Đang nói thì dừng":** có hai nguyên nhân, đều đã sửa trong `trim`. (1) Engine tự ngừng 0,8–1,2 giây ở dấu phẩy ("Nếu lệch, …"); khoảng ngừng đó vẫn có hơi thở hoặc tiếng nền khoảng −39 dB, nên phải dò bằng ngưỡng −36 dB, không phải −40. (2) Bản cũ chèn số 0 giữa câu, cộng với đầu và đuôi lặng của engine, thành khoảng nghỉ 0,5–1 giây và tiếng nền tắt phụt.
- **Âm lạ "i i" vẫn có thể xuất hiện ngẫu nhiên** dù mẫu đã cắt (`preprocess_prompt`, `denoise` hay đổi seed đều không hết). `trim` bỏ cụm âm ≤ 0,2 giây nằm trong 0,5 giây đầu câu khi sau nó lặng ≥ 0,25 giây. Mốc thời gian từng từ của whisperx không dùng được để cắt, vì báo sai độ dài audio.
- Mẫu ghi mới: 20–35 giây, cùng micro, giữ im lặng khoảng 1 giây ở cuối khi ghi (để không cụt), nhưng **cắt bớt trước khi nạp vào profile** (xem lỗi "i i"); m4a 16 kHz mono dùng được, đổi sang wav 24 kHz trước khi tải lên.
