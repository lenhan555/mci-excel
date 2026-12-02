@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "D:\Onedrive\MCI Excel"
set LOG=1_Sessions\B5_Data_Model_DAX\_capture\b5_demos_log.txt
echo START %date% %time% > %LOG%
python 2_Dataset\_generator\build_b5_demos.py >> %LOG% 2>&1
echo EXIT_BUILD=%errorlevel% >> %LOG%
python 2_Dataset\_generator\build_b5_demos.py --check >> %LOG% 2>&1
echo EXIT_CHECK=%errorlevel% >> %LOG%
echo DONE >> %LOG%
