"""Build PDF cho 4 học viên B2 đã sửa nhận xét."""
import pathlib
import subprocess
import sys

# Add UTF-8 encoding for Windows console
if sys.platform == 'win32':
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')

from build_nhanxet_pdf import convert, to_pdf

ROOT = pathlib.Path(__file__).resolve().parents[2]
CHAM_BAI = ROOT / "1_Sessions" / "B2_Ham_va_KPI" / "Homework" / "Cham_bai"

STUDENTS = [
    "LeLamTuyen",
    "NguyenThiBichTram",
    "PhamNhuTam",
    "VuThiThanhThuy"
]

for student in STUDENTS:
    md_path = CHAM_BAI / student / f"{student}_NhanXet.md"
    if not md_path.exists():
        print(f"Không tìm thấy: {md_path}")
        continue

    body, missing = convert(md_path)
    pdf = to_pdf(md_path, body)
    print(f"OK: {student} - PDF {pdf.name} - thiếu {len(missing)} ảnh")

print("\nHoàn thành rebuild PDF cho 4 học viên B2")
