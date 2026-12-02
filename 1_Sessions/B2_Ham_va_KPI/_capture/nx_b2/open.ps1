param([string]$file)
# Mở bản sao trong Excel, đặt cửa sổ cách mép màn hình (tránh quầng sáng của app nền ở ~140 px sát mép)
$p = Join-Path 'L:\OneDrive\MCI Excel\1_Sessions\B2_Ham_va_KPI\_capture\nx_b2' $file
try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { $xl = New-Object -ComObject Excel.Application }
$xl.Visible = $true
foreach ($b in @($xl.Workbooks)) { $b.Close($false) }
$wb = $xl.Workbooks.Open($p); try { $wb.AutoSaveOn = $false } catch {}
$xl.WindowState = -4143   # xlNormal
$xl.Left = 150; $xl.Top = 120; $xl.Width = 1620; $xl.Height = 870
$xl.ActiveWindow.WindowState = -4137  # cửa sổ workbook phóng to trong Excel
"opened $($wb.Name) at L=$($xl.Left) T=$($xl.Top) W=$($xl.Width) H=$($xl.Height)"
