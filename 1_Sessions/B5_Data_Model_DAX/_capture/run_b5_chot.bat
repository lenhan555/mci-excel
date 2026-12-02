@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "D:\Onedrive\MCI Excel"
set LOG=1_Sessions\B5_Data_Model_DAX\_capture\b5_chot_log.txt
echo START %date% %time% > %LOG%
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $src='D:\Onedrive\MCI Excel\1_Sessions\B5_Data_Model_DAX\Handout\B5_Handout.docx'; $dst=$src -replace '\.docx$','.pdf'; $w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0; try { $d=$w.Documents.Open($src,$false,$true); $d.ExportAsFixedFormat($dst,17); $n=$d.ComputeStatistics(2); $d.Close(0); Write-Output ('PDF ok, so trang: ' + $n) } finally { $w.Quit() }" >> %LOG% 2>&1
echo EXIT_PDF=%errorlevel% >> %LOG%
python 2_Dataset\_generator\build_infographic.py B5 >> %LOG% 2>&1
echo EXIT_INFO=%errorlevel% >> %LOG%
echo DONE >> %LOG%
