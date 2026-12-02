@echo off
cd /d "%~dp0"
python 2_Dataset\_generator\build_b5_demos.py
echo.
echo ===== KIEM TRA =====
python 2_Dataset\_generator\build_b5_demos.py --check
pause
