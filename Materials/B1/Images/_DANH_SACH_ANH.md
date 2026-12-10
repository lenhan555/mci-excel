# Ảnh minh họa Buổi 1

Chụp trên Excel 365 **Windows**, zoom 100%. Lưu thành **PNG** vào thư mục này, **đúng tên file** dưới đây. Script dựng tự chèn ảnh vào khung; thiếu ảnh thì giữ khung [CHỤP] ghi tên file cần lưu.

## Deck (`Slide_B1.pptx`, dựng bằng `2_Dataset/_generator/build_slides_b1.py`)

Trùng với bảng "Danh sách ảnh cần chụp" trong `Slide_Script_B1.md` (phiên bản 4, 45 slide). Tên a/b/c/d theo thứ tự trái → phải trên slide.

| Tên file | Nội dung cần chụp | File · sheet · vùng | Slide |
|---|---|---|---|
| S02_file_dirty.png | Phần đầu file Dirty: tiêu đề báo cáo, tiêu đề 2 tầng tô vàng, cột Vùng gộp ô, màu nền theo miền | `Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx` · BaoCao_Q1_2025 · dòng 1–38 | 2 |
| S07a_get_data.png | Data → Get Data mở menu | Excel 365 (file Answer đang mở) · tab Data | 7 |
| S07b_power_pivot.png | Hộp COM Add-ins, tick Microsoft Power Pivot for Excel | Excel 365 · File → Options → Add-ins → COM Add-ins | 7 |
| S07c_64bit.png | About Excel, dòng 64-bit | Excel 365 · File → Account → About Excel | 7 |
| S09_giao_dien.png | Giao diện có 7 chú thích; chọn cột Revenue, Status Bar Sum = 941.454.000 | `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` · Sales · cột Revenue | 9 |
| S10_ribbon.png | Dải Ribbon, 8 tab đóng khung và đánh số (có tab Power Pivot) | Excel 365 · Ribbon | 10 |
| S12_ctrl_mui_ten.png | Ctrl + Shift + mũi tên chọn tới cuối vùng (ảnh hiện có chụp trên file Answer; kịch bản muốn file Dirty dừng trước dòng trống khối Miền Trung, xem ghi chú dưới) | `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` · Sales | 12 |
| S13a_f2.png | F2 trên ô Revenue: vùng tham chiếu tô màu | `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` · Sales · cột Revenue | 13 |
| S13b_f4.png | **F9** (tên file giữ từ đợt chụp cũ): bôi đen phần công thức, nhấn F9 | `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` · Sales | 13 |
| S14a_key_tips.png | Ribbon hiện Key Tips (Alt → H → V) | `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` | 14 |
| S14b_qat.png | Quick Access Toolbar có nút Refresh All | Excel 365 · Quick Access Toolbar | 14 |
| S18_screentip.png | ScreenTip khi gõ `=MATCH(` | Excel 365 · ô trống | 18 |
| S20_pct_share.png | % đóng góp 3 miền: cột C sai (không `$`, #DIV/0!), cột D đúng (34,4% / 20,2% / 45,4%) | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare · A1:D5 | 20 |
| S23a_trace_precedents.png | Trace Precedents ở ô D2 | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare | 23 |
| S23b_trace_dependents.png | Trace Dependents ở ô B5 | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare | 23 |
| S23c_show_formulas.png | Show Formulas | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare | 23 |
| S24a_evaluate.png | Evaluate Formula ở ô E2 | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare | 24 |
| S24b_error_checking.png | Error Checking dừng ở ô C3 | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare | 24 |
| S24c_watch_window.png | Watch Window chứa ô B5 (941.454.000) | `Demo/B1_Demo_PctShare.xlsx` · Demo_PctShare | 24 |
| S29_dirty_vs_answer.png | File Dirty (dòng "Tổng Miền Bắc") đặt cạnh sheet Sales của file Answer | Dirty · BaoCao_Q1_2025 · dòng 2117–2122 / Answer · Sales | 29 |
| S30a_create_table.png | Hộp Create Table, tick My table has headers | `Demo/B1_Demo_Table_Validation.xlsx` · Sales | 30 |
| S30b_table_name.png | Table Design → Table Name = tblSales | `Demo/B1_Demo_Table_Validation.xlsx` · Sales | 30 |
| S30c_revenue.png | Cột Revenue tự điền `=[@Quantity]*[@Unit_Price]` | `Demo/B1_Demo_Table_Validation.xlsx` · Sales | 30 |
| S33a_list.png | Data Validation, List, Source `=Store!$A$2:$A$13` | `Demo/B1_Demo_Table_Validation.xlsx` · Sales · cột Store_Code | 33 |
| S33b_quantity.png | Data Validation, Whole number, greater than 0 | `Demo/B1_Demo_Table_Validation.xlsx` · Sales · cột Quantity | 33 |
| S33c_error_alert.png | Tab Error Alert, câu tiếng Việt | `Demo/B1_Demo_Table_Validation.xlsx` · Sales | 33 |
| S33d_loc_st3.png | Nút lọc cột Store_Code mở ra, `ST3` nằm cuối danh sách, sau ST12 | `Demo/B1_Demo_Table_Validation.xlsx` · Sales, sau bước Ctrl + T ở slide 30 | 33 |
| S35_kiem_tra.png | Sheet Kiem_tra, 8 dòng ✔ | `Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx` · Kiem_tra · A4:E12 | 35 |

Ghi chú: S12 và S18 lệch mô tả trong kịch bản (kịch bản muốn S12 chụp file Dirty dừng trước dòng trống, S18 chụp ScreenTip `=XLOOKUP(`). Ảnh hiện có vẫn đúng nội dung slide (slide 18 dùng ví dụ MATCH); chụp lại nếu muốn khớp kịch bản.

## Handout (`Handout/B1_Handout.docx`)

Chụp bằng file `B1_MCI_Mart_Q1_2025_Answer.xlsx`.

| Tên file | Nội dung cần chụp | Mục trong handout |
|---|---|---|
| H01_ribbon.png | Dải Ribbon đủ 8 tab và tab Power Pivot | 1. Các tab Ribbon |
| H02_qat.png | Quick Access Toolbar có Refresh All, Paste Values, Freeze Panes | 3. Quick Access Toolbar |
| H03_freeze_panes.png | Bảng đã cuộn xuống giữa file, dòng tiêu đề vẫn hiện | 4. Freeze Panes |
| H04_getpivotdata.png | File → Options → Formulas, ô "Use GetPivotData functions…" bỏ chọn | 5. GETPIVOTDATA |
| H05_flash_fill.png | Cột mới được Flash Fill điền 2501, 2502, 2503 cạnh cột Order_ID | 7. Flash Fill |
| H06_fill_series.png | Hộp thoại Series: Type = Date, Date unit = Month | 8. Fill Series |
| H07_external_ref.png | Công thức chứa `B1_MCI_Mart_Q1_2025_Answer.xlsx!tblSales` và hộp Workbook Links | 9. Tham chiếu workbook khác |

Cả 7 ảnh handout đã có (10/12/2026). Ảnh nào thiếu thì handout giữ khung "[ẢNH MINH HỌA — cần chụp …]".
