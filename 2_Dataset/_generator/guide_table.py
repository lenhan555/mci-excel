"""Sheet Huong_dan của file demo B1–B6 theo bố cục bài tập về nhà B2:
   # · Bước · Yêu cầu · Kết quả kỳ vọng · Tự kiểm tra nhanh.

Dòng nhóm (số nguyên, ghi slide) và dòng bước (1.1, 1.2…). Dùng chung cho build_demos.py, build_b2.py,
build_b3.py, build_b6_demos.py. Bản giảng viên và bản _HocVien dùng cùng một bộ bước.

groups = [(tên nhóm kèm slide, [(bước, yêu cầu, kết quả kỳ vọng, tự kiểm tra nhanh), ...]), ...]
"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

F = "Arial"
HDR_FONT = Font(name=F, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="203864")
GRP_FILL = PatternFill("solid", fgColor="DDEBF7")
GRP_FONT = Font(name=F, size=10, bold=True, color="203864")
TITLE = Font(name=F, size=14, bold=True, color="203864")
BODY = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
HAIR = Side(style="thin", color="BFBFBF")
BORDER = Border(left=HAIR, right=HAIR, top=HAIR, bottom=HAIR)
HEADERS = ["#", "Bước", "Yêu cầu", "Kết quả kỳ vọng", "Tự kiểm tra nhanh"]
WIDTHS = [6, 24, 62, 46, 40]
WRAP = Alignment(wrap_text=True, vertical="top")


def guide_table(ws, title, groups):
    ws["A1"] = title; ws["A1"].font = TITLE
    for j, h in enumerate(HEADERS, start=1):
        c = ws.cell(row=3, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
        c.alignment = Alignment(vertical="center"); c.border = BORDER
    r = 4
    for gi, (gname, steps) in enumerate(groups, start=1):
        ws.cell(row=r, column=1, value=str(gi)); ws.cell(row=r, column=2, value=gname)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        for j in range(1, 6):
            c = ws.cell(row=r, column=j); c.fill = GRP_FILL; c.font = GRP_FONT; c.border = BORDER
            c.alignment = WRAP
        r += 1
        for si, (buoc, yeu_cau, ket_qua, tu_kiem) in enumerate(steps, start=1):
            for j, v in enumerate((f"{gi}.{si}", buoc, yeu_cau, ket_qua, tu_kiem), start=1):
                c = ws.cell(row=r, column=j, value=v); c.font = BOLD if j == 2 else BODY
                c.alignment = WRAP; c.border = BORDER
            r += 1
    for i, w in enumerate(WIDTHS):
        ws.column_dimensions[chr(ord("A") + i)].width = w
    ws.freeze_panes = "A4"
