param([string]$file)
# Má»Ÿ báº£n sao trong Excel, Ä‘áº·t cá»­a sá»• cÃ¡ch mÃ©p mÃ n hÃ¬nh (trÃ¡nh quáº§ng sÃ¡ng cá»§a app ná»n á»Ÿ ~140 px sÃ¡t mÃ©p)
$p = Join-Path 'L:\OneDrive\MCI Excel\1_Sessions\B3_PivotTable\_capture\nx_b3' $file
try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { $xl = New-Object -ComObject Excel.Application }
$xl.Visible = $true
foreach ($b in @($xl.Workbooks)) { $b.Close($false) }
$wb = $xl.Workbooks.Open($p); try { $wb.AutoSaveOn = $false } catch {}
$xl.WindowState = -4143   # xlNormal
$xl.Left = 150; $xl.Top = 120; $xl.Width = 1620; $xl.Height = 870
$xl.ActiveWindow.WindowState = -4137  # cá»­a sá»• workbook phÃ³ng to trong Excel
"opened $($wb.Name) at L=$($xl.Left) T=$($xl.Top) W=$($xl.Width) H=$($xl.Height)"

