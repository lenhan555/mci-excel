# Việc cần sửa: PivotTable Auto Refresh

Ghi ngày 01/12/2026. **Chưa sửa tài liệu nào của khóa**, file này chỉ liệt kê chỗ cần sửa.

## Thông tin nền

- Giảng viên dùng Microsoft 365 Apps for enterprise và thấy Auto Refresh bật sẵn khi tạo PivotTable mới.
- Chưa biết phiên bản và kênh cập nhật (File → Account). Chưa chắc máy học viên có tính năng này.
- Theo Microsoft Insider Blog: áp dụng cho nguồn là dữ liệu trong workbook, bật/tắt theo nguồn dữ liệu.
  https://techcommunity.microsoft.com/blog/microsoft365insiderblog/keep-data-updated-with-pivottable-auto-refresh-in-excel/4436409

## Thử trên Excel trước khi sửa

- [ ] Ghi lại phiên bản và kênh cập nhật.
- [ ] `Demo/B3_Demo_Refresh.xlsx` (Pivot dựng sẵn bằng script): Auto Refresh đang bật hay tắt? Sửa ô G2 ở Sales_Table thì PV_Table có tự đổi không?
- [ ] Pivot mới tạo tay trên Table: sửa ô, dán thêm dòng. Vùng thường: dán thêm dòng.
- [ ] B4: Pivot mới trên bảng `Sales` do Power Query nạp ra, sau khi refresh query có tự đổi không? Còn cần bỏ Enable background refresh không?
- [ ] B5: Pivot từ Data Model có Auto Refresh không?

## Hướng sửa đề xuất

Vẫn dạy Refresh / Refresh All làm cách chính. Thêm một TIP: "Một số bản Microsoft 365 có Auto Refresh; máy không có nút này thì dùng Data → Refresh All". Ở demo cache, tắt Auto Refresh trước khi sửa dữ liệu.

## B3 (ảnh hưởng chính)

Số dòng là của `Slide_Script_B3.md` tại ngày ghi.

- [ ] Slide 12, dòng 233–247: TIP "sửa dữ liệu xong phải Refresh" và thí nghiệm 1 "Pivot có đổi không? Không." Thêm bước tắt Auto Refresh.
- [ ] Quiz, dòng 588–591: thêm điều kiện "Auto Refresh đang tắt".
- [ ] Dòng 404 (lỗi Count) và 447 (cột So_don): rà lại bước Refresh.
- [ ] Dòng 635: ý tóm tắt "Pivot đọc cache → Refresh".
- [ ] `build_slides_b3.py` dòng 456–462, 686–687, 703.
- [ ] `build_b3.py`: Huong_dan của demo Refresh (từ dòng 620), dòng 572, bảng lỗi dòng 828–831.
- [ ] `b3_debai.py` dòng 58–59 (đề bài tập về nhà).
- [ ] `build_docs_b3.py` dòng 134–141, 245–247, 258.
- [ ] `infographic_b3.html` (khối phím tắt quanh dòng 219).
- [ ] Ảnh S12 (PV_Table và PV_Vung sau Refresh All): chụp lại nếu giao diện hoặc số thay đổi.

## Buổi khác (rà sau khi thử)

- [ ] B4: slide 29–31 và phần lỗi thường gặp (Slide_Script_B4.md dòng 543–610, 788); `build_slides_b4.py` dòng 665–699; `build_docs_b4.py` dòng 255, 311; `build_checklist_b4.py` dòng 238–255. File CSV mới vẫn cần Refresh All để query đọc.
- [ ] B6: TIP Autofit column widths khi Refresh (`Slide_Script_B6.md` dòng 430). Chỉ cần kiểm Auto Refresh có làm vỡ bố cục không.

Danh sách lấy từ tìm theo từ khóa trong kịch bản và script dựng; chưa rà nội dung file .pptx, .docx, .xlsx.

## Sau khi sửa

Dựng lại deck → handout → PDF → infographic, rồi chạy `consistency-checker` cho B3 (và B4 nếu có sửa).
