param([string]$code)
$xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$wb = $xl.ActiveWorkbook
$w = $xl.ActiveWindow
$sb = [scriptblock]::Create($code)
& $sb
"ok: $($wb.Name) / $($xl.ActiveSheet.Name)"
