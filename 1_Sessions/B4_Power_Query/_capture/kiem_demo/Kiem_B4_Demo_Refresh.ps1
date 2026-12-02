# Script kiểm tra demo B4_Demo_Refresh.xlsx
# Chạy bằng cách: .\Kiem_B4_Demo_Refresh.ps1

# Đường dẫn
$BASE = "D:\Onedrive\MCI Excel\1_Sessions\B4_Power_Query"
$DEMO_FILE = "$BASE\Demo\B4_Demo_Refresh.xlsx"
$DEMO_HV = "$BASE\Demo\B4_Demo_Refresh_HocVien.xlsx"
$KIEM_DIR = "$BASE\_capture\kiem_demo"
$KIEM_FILE = "$KIEM_DIR\B4_Demo_Refresh_kiem.xlsx"
$DATA_SALES = "$BASE\Practice\Data_Sales"

# Tạo thư mục và chép file
if (-not (Test-Path $KIEM_DIR)) {
    New-Item -ItemType Directory -Path $KIEM_DIR | Out-Null
}

Write-Host "=" -NoNewline -ForegroundColor Cyan
Write-Host ("=" * 79) -ForegroundColor Cyan
Write-Host "KIỂM TRA DEMO B4_DEMO_REFRESH" -ForegroundColor Yellow
Write-Host "=" -NoNewline -ForegroundColor Cyan
Write-Host ("=" * 79) -ForegroundColor Cyan
Write-Host ""

# Chép file
Write-Host "Đang chép file gốc..." -ForegroundColor Gray
Copy-Item $DEMO_FILE $KIEM_FILE -Force
Write-Host "✓ Đã chép $([System.IO.Path]::GetFileName($KIEM_FILE))" -ForegroundColor Green
Write-Host ""

# Kết quả
$results = @()

function Add-Result {
    param($Muc, $KyVong, $ThucTe, $Dat = $null)

    if ($null -eq $Dat) {
        $Dat = ($KyVong -eq $ThucTe)
    }

    $script:results += [PSCustomObject]@{
        Muc = $Muc
        KyVong = $KyVong
        ThucTe = $ThucTe
        Dat = if ($Dat) { "✓ Đạt" } else { "✗ Không đạt" }
    }
}

# Khởi động Excel
Write-Host "Đang khởi động Excel..." -ForegroundColor Gray
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    Write-Host ""
    Write-Host "=" -NoNewline -ForegroundColor Cyan
    Write-Host ("=" * 79) -ForegroundColor Cyan
    Write-Host "PHẦN A: TRẠNG THÁI BAN ĐẦU" -ForegroundColor Yellow
    Write-Host "=" -NoNewline -ForegroundColor Cyan
    Write-Host ("=" * 79) -ForegroundColor Cyan

    # Mở workbook
    Write-Host ""
    Write-Host "→ Đang mở $([System.IO.Path]::GetFileName($KIEM_FILE))..." -ForegroundColor Gray
    $wb = $excel.Workbooks.Open($KIEM_FILE)

    # A1: Applied Steps của query Sales
    Write-Host ""
    Write-Host ("-" * 60) -ForegroundColor DarkGray
    Write-Host "A1. APPLIED STEPS CỦA QUERY SALES" -ForegroundColor Cyan
    Write-Host ("-" * 60) -ForegroundColor DarkGray

    try {
        $queries = $wb.Queries
        $salesQuery = $null

        foreach ($q in $queries) {
            if ($q.Name -eq "Sales") {
                $salesQuery = $q
                break
            }
        }

        if ($salesQuery) {
            $formula = $salesQuery.Formula

            # Đếm số bước từ M code
            $lines = $formula -split "`n"
            $steps = @()

            foreach ($line in $lines) {
                $line = $line.Trim()
                if ($line -and $line -match "^\s*(\w+)\s*=" -and $line -notmatch "^\s*let\s" -and $line -notmatch "^\s*in\s") {
                    $stepName = $Matches[1]
                    if ($stepName) {
                        $steps += $stepName
                    }
                }
            }

            $numSteps = $steps.Count
            Write-Host "   Số bước: $numSteps" -ForegroundColor White
            Write-Host "   Các bước:" -ForegroundColor Gray
            for ($i = 0; $i -lt $steps.Count; $i++) {
                Write-Host "      $($i+1). $($steps[$i])" -ForegroundColor Gray
            }

            Add-Result "A1. Số Applied Steps" "17" $numSteps ($numSteps -eq 17)

            if ($numSteps -eq 17) {
                Write-Host ""
                Write-Host "   → Số bước đúng (17)" -ForegroundColor Green
            } else {
                Write-Host ""
                Write-Host "   ✗ Số bước sai: $numSteps (kỳ vọng 17)" -ForegroundColor Red
            }

            # Kiểm tra Source và DataFolder
            Write-Host ""
            Write-Host ("-" * 60) -ForegroundColor DarkGray
            Write-Host "A2. SOURCE VÀ DATAFOLDER PARAMETER" -ForegroundColor Cyan
            Write-Host ("-" * 60) -ForegroundColor DarkGray

            if ($formula -match "DataFolder" -and $formula -match "Data_Sales") {
                Write-Host "   ✓ Source có dùng DataFolder & `"Data_Sales`"" -ForegroundColor Green
                Add-Result "A2. Source dùng DataFolder" "Có" "Có" $true
            } else {
                Write-Host "   ✗ Source không dùng DataFolder hoặc Data_Sales" -ForegroundColor Red
                Add-Result "A2. Source dùng DataFolder" "Có" "Không" $false
            }

            Write-Host "   → Cần kiểm tra giá trị DataFolder trong Power Query Editor" -ForegroundColor Gray

        } else {
            Write-Host "   ✗ Không tìm thấy query 'Sales'" -ForegroundColor Red
            Add-Result "A1. Tìm query Sales" "Có" "Không" $false
        }

    } catch {
        Write-Host "   ⚠ Không đọc được Power Query: $_" -ForegroundColor Yellow
        Write-Host "   → Cần kiểm tra thủ công trong Power Query Editor" -ForegroundColor Gray
    }

    # A3: Sheet PV_Refresh
    Write-Host ""
    Write-Host ("-" * 60) -ForegroundColor DarkGray
    Write-Host "A3. SHEET PV_REFRESH - PIVOT TABLE" -ForegroundColor Cyan
    Write-Host ("-" * 60) -ForegroundColor DarkGray

    try {
        $ws = $wb.Worksheets.Item("PV_Refresh")
        Write-Host "   ✓ Tìm thấy sheet PV_Refresh" -ForegroundColor Green

        # Tìm PivotTable
        if ($ws.PivotTables().Count -gt 0) {
            $pt = $ws.PivotTables(1)
            Write-Host "   ✓ Tìm thấy Pivot Table: $($pt.Name)" -ForegroundColor Green

            # Tìm Grand Total
            $usedRange = $ws.UsedRange
            $maxRow = $usedRange.Rows.Count

            $foundGrandTotal = $false
            for ($row = $maxRow; $row -ge [Math]::Max(1, $maxRow - 50); $row--) {
                $cellVal = $ws.Cells.Item($row, 1).Value2
                if ($cellVal -and $cellVal -match "Grand Total") {
                    $countVal = $ws.Cells.Item($row, 2).Value2
                    $sumVal = $ws.Cells.Item($row, 3).Value2

                    Write-Host ""
                    Write-Host "   Grand Total (dòng $row):" -ForegroundColor White
                    Write-Host "      Count: $countVal" -ForegroundColor Gray
                    Write-Host "      Sum: $sumVal" -ForegroundColor Gray

                    $countOK = ($countVal -eq 28328)
                    $sumOK = ($sumVal -eq 4139884500)

                    Add-Result "A3. Grand Total Count" "28.328" $countVal $countOK
                    Add-Result "A3. Grand Total Sum" "4.139.884.500" $sumVal $sumOK

                    $foundGrandTotal = $true
                    break
                }
            }

            if (-not $foundGrandTotal) {
                Write-Host "   ✗ Không tìm thấy Grand Total" -ForegroundColor Red
            }

            # Kiểm tra năm 2025
            Write-Host ""
            Write-Host "   Tìm năm 2025:" -ForegroundColor White
            $months2025 = @()

            for ($row = 1; $row -le [Math]::Min($maxRow, 200); $row++) {
                $cellVal = $ws.Cells.Item($row, 1).Value2
                if ($cellVal -and $cellVal -match "2025") {
                    $countVal = $ws.Cells.Item($row, 2).Value2
                    $sumVal = $ws.Cells.Item($row, 3).Value2
                    Write-Host "      $cellVal : $countVal | $sumVal" -ForegroundColor Gray
                    $months2025 += $cellVal
                }
            }

            # Kiểm tra chưa có tháng 4
            $hasMonth4 = $false
            foreach ($m in $months2025) {
                $mStr = [string]$m
                if ($mStr -like "*04*" -or $mStr -like "*/4") {
                    $hasMonth4 = $true
                    break
                }
            }

            Add-Result "A3. Năm 2025 chưa có tháng 4" "Chưa có" $(if ($hasMonth4) { "Đã có" } else { "Chưa có" }) (-not $hasMonth4)

            Write-Host ""
            Write-Host "   ⚠ CẤU TRÚC CHI TIẾT PIVOT (Rows/Values/Filters):" -ForegroundColor Yellow
            Write-Host "      → Cần kiểm tra thủ công trong Excel" -ForegroundColor Gray

        } else {
            Write-Host "   ✗ Không tìm thấy Pivot Table" -ForegroundColor Red
            Add-Result "A3. Tìm Pivot Table" "Có" "Không" $false
        }

    } catch {
        Write-Host "   ✗ Lỗi khi đọc sheet PV_Refresh: $_" -ForegroundColor Red
        Add-Result "A3. Đọc sheet PV_Refresh" "Được" "Lỗi" $false
    }

    # A4: Store_Code filter
    Write-Host ""
    Write-Host ("-" * 60) -ForegroundColor DarkGray
    Write-Host "A4. STORE_CODE FILTER" -ForegroundColor Cyan
    Write-Host ("-" * 60) -ForegroundColor DarkGray

    try {
        if ($ws.PivotTables().Count -gt 0) {
            $pt = $ws.PivotTables(1)
            $pageFields = $pt.PageFields()
            $foundFilter = $false

            for ($i = 1; $i -le $pageFields.Count; $i++) {
                $pf = $pageFields.Item($i)
                if ($pf.Name -match "Store" -and $pf.Name -match "Code") {
                    Write-Host "   ✓ Tìm thấy filter: $($pf.Name)" -ForegroundColor Green

                    try {
                        $numItems = $pf.PivotItems().Count
                        Write-Host "   → Số mã Store_Code: $numItems" -ForegroundColor White
                        Add-Result "A4. Số mã Store_Code" "12" $numItems ($numItems -eq 12)
                    } catch {
                        Write-Host "   ⚠ Không đếm được số mã" -ForegroundColor Yellow
                    }

                    $foundFilter = $true
                    break
                }
            }

            if (-not $foundFilter) {
                Write-Host "   ⚠ Không tìm thấy filter Store_Code" -ForegroundColor Yellow
                Add-Result "A4. Tìm filter Store_Code" "Có" "Không" $false
            }
        }
    } catch {
        Write-Host "   ⚠ Lỗi: $_" -ForegroundColor Yellow
    }

    # A5: Sheet Huong_dan
    Write-Host ""
    Write-Host ("-" * 60) -ForegroundColor DarkGray
    Write-Host "A5. SHEET HUONG_DAN" -ForegroundColor Cyan
    Write-Host ("-" * 60) -ForegroundColor DarkGray

    try {
        $wsHD = $wb.Worksheets.Item("Huong_dan")
        Write-Host "   ✓ Tìm thấy sheet Huong_dan" -ForegroundColor Green

        # Kiểm tra vị trí
        $sheetCount = $wb.Worksheets.Count
        $hdIndex = $wsHD.Index

        Write-Host "   → Vị trí: $hdIndex/$sheetCount" -ForegroundColor White
        $isLast = ($hdIndex -eq $sheetCount)
        Add-Result "A5. Huong_dan ở cuối" "Cuối" $(if ($isLast) { "Cuối" } else { "Vị trí $hdIndex" }) $isLast

        # Tìm cột Trạng thái
        Write-Host ""
        Write-Host "   Tìm cột 'Trạng thái':" -ForegroundColor White
        $statusCol = 0

        for ($col = 1; $col -le 20; $col++) {
            $header = $wsHD.Cells.Item(1, $col).Value2
            if ($header -and $header -match "trạng" -and $header -match "thái") {
                $statusCol = $col
                Write-Host "   ✓ Tìm thấy cột: $header (cột $col)" -ForegroundColor Green

                Write-Host "   → Giá trị trong cột:" -ForegroundColor Gray
                for ($row = 2; $row -le 20; $row++) {
                    $val = $wsHD.Cells.Item($row, $col).Value2
                    if ($val) {
                        Write-Host "      Dòng ${row}: $val" -ForegroundColor Gray

                        $isCorrect = ($val -match "chưa" -and $val -match "tháng 4")
                        Add-Result "A5. Cột Trạng thái" "Chưa có tháng 4" $val $isCorrect
                        break
                    }
                }
                break
            }
        }

        if ($statusCol -eq 0) {
            Write-Host "   ✗ Không tìm thấy cột 'Trạng thái'" -ForegroundColor Red
            Add-Result "A5. Tìm cột Trạng thái" "Có" "Không" $false
        }

    } catch {
        Write-Host "   ✗ Không tìm thấy sheet Huong_dan: $_" -ForegroundColor Red
        Add-Result "A5. Tìm sheet Huong_dan" "Có" "Không" $false
    }

    # Đóng workbook
    $wb.Close($false)

    # PHẦN B: Hướng dẫn Refresh
    Write-Host ""
    Write-Host ""
    Write-Host "=" -NoNewline -ForegroundColor Cyan
    Write-Host ("=" * 79) -ForegroundColor Cyan
    Write-Host "PHẦN B: CHẠY REFRESH (THỦ CÔNG)" -ForegroundColor Yellow
    Write-Host "=" -NoNewline -ForegroundColor Cyan
    Write-Host ("=" * 79) -ForegroundColor Cyan
    Write-Host ""
    Write-Host "⚠ Phần này cần thực hiện thủ công vì:" -ForegroundColor Yellow
    Write-Host "  - Cần chép file Sales_2025-04.csv" -ForegroundColor Gray
    Write-Host "  - Chạy Data → Refresh All" -ForegroundColor Gray
    Write-Host "  - Kiểm tra kết quả sau refresh" -ForegroundColor Gray
    Write-Host "  - Dọn dẹp file và đóng không lưu" -ForegroundColor Gray

    # PHẦN D: Kiểm tra file học viên
    Write-Host ""
    Write-Host ""
    Write-Host "=" -NoNewline -ForegroundColor Cyan
    Write-Host ("=" * 79) -ForegroundColor Cyan
    Write-Host "PHẦN D: FILE HỌC VIÊN" -ForegroundColor Yellow
    Write-Host "=" -NoNewline -ForegroundColor Cyan
    Write-Host ("=" * 79) -ForegroundColor Cyan

    if (Test-Path $DEMO_HV) {
        Write-Host ""
        Write-Host "→ Đang mở $([System.IO.Path]::GetFileName($DEMO_HV))..." -ForegroundColor Gray
        $wbHV = $excel.Workbooks.Open($DEMO_HV)

        # D1: Sheet mở đầu tiên
        $activeSheet = $wbHV.ActiveSheet
        Write-Host ""
        Write-Host "D1. Sheet mở đầu tiên: $($activeSheet.Name)" -ForegroundColor White
        $isCorrect = ($activeSheet.Name -ne "Huong_dan")
        Add-Result "D1. File mở ở sheet" "Không phải Huong_dan" $activeSheet.Name $isCorrect

        # D2-D3: Kiểm tra Huong_dan
        try {
            $wsHDHV = $wbHV.Worksheets.Item("Huong_dan")

            # D2: Tiêu đề
            Write-Host ""
            Write-Host "D2. Tiêu đề:" -ForegroundColor White
            $foundTitle = $false

            for ($row = 1; $row -le 10; $row++) {
                for ($col = 1; $col -le 5; $col++) {
                    $val = $wsHDHV.Cells.Item($row, $col).Value2
                    if ($val -and ($val -match "DEMO" -or $val -match "VÍ DỤ")) {
                        Write-Host "   Dòng $row, cột ${col}: '$val'" -ForegroundColor Gray
                        $foundTitle = $true

                        $hasViDu = ($val -match "VÍ DỤ")
                        Add-Result "D2. Tiêu đề là VÍ DỤ" "VÍ DỤ" $val $hasViDu
                        break
                    }
                }
                if ($foundTitle) { break }
            }

            # D3: Câu dành cho giảng viên
            Write-Host ""
            Write-Host "D3. Tìm câu cho giảng viên:" -ForegroundColor White
            $phrases = @("làm lại trước lớp", "demo cho lớp xem", "giảng viên", "trước lớp")
            $foundInstructor = $false

            $usedRange = $wsHDHV.UsedRange
            for ($row = 1; $row -le $usedRange.Rows.Count; $row++) {
                for ($col = 1; $col -le $usedRange.Columns.Count; $col++) {
                    $val = $wsHDHV.Cells.Item($row, $col).Value2
                    if ($val) {
                        $valLower = $val.ToString().ToLower()
                        foreach ($phrase in $phrases) {
                            if ($valLower -match $phrase) {
                                Write-Host "   ✗ Tìm thấy: dòng $row, cột $col" -ForegroundColor Red
                                Write-Host "      '$val'" -ForegroundColor Gray
                                $foundInstructor = $true
                                break
                            }
                        }
                    }
                    if ($foundInstructor) { break }
                }
                if ($foundInstructor) { break }
            }

            Add-Result "D3. Không có câu cho GV" "Không có" $(if ($foundInstructor) { "Có" } else { "Không có" }) (-not $foundInstructor)

            if (-not $foundInstructor) {
                Write-Host "   ✓ Không có câu dành cho giảng viên (đúng)" -ForegroundColor Green
            }

        } catch {
            Write-Host "   ✗ Không đọc được sheet Huong_dan: $_" -ForegroundColor Red
        }

        $wbHV.Close($false)
    } else {
        Write-Host ""
        Write-Host "✗ Không tìm thấy file học viên: $DEMO_HV" -ForegroundColor Red
        Add-Result "D. File học viên tồn tại" "Có" "Không" $false
    }

} finally {
    # Đóng Excel
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# In bảng kết quả
Write-Host ""
Write-Host ""
Write-Host "=" -NoNewline -ForegroundColor Cyan
Write-Host ("=" * 79) -ForegroundColor Cyan
Write-Host "BẢNG TỔNG HỢP KẾT QUẢ" -ForegroundColor Yellow
Write-Host "=" -NoNewline -ForegroundColor Cyan
Write-Host ("=" * 79) -ForegroundColor Cyan
Write-Host ""

$results | Format-Table -Property @{
    Label = "MỤC KIỂM TRA"; Expression = { $_.Muc }; Width = 40
}, @{
    Label = "KỲ VỌNG"; Expression = { $_.KyVong }; Width = 20
}, @{
    Label = "THỰC TẾ"; Expression = { $_.ThucTe }; Width = 25
}, @{
    Label = "KẾT QUẢ"; Expression = { $_.Dat }; Width = 15
} -AutoSize

# Tổng kết
$total = $results.Count
$passed = ($results | Where-Object { $_.Dat -eq "✓ Đạt" }).Count
$percentage = [Math]::Round(($passed / $total) * 100)

Write-Host ("-" * 100) -ForegroundColor DarkGray
Write-Host "TỔNG: $passed/$total mục đạt ($percentage%)" -ForegroundColor $(if ($percentage -ge 80) { "Green" } elseif ($percentage -ge 50) { "Yellow" } else { "Red" })
Write-Host ""
Write-Host "✓ Kiểm tra hoàn tất" -ForegroundColor Green
Write-Host ""
Write-Host "File kiểm tra: $KIEM_FILE" -ForegroundColor Gray
