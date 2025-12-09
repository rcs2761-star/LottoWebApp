
# Set UTF-8 encoding for output
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$folderPath = "c:\Users\LENOVO\OneDrive\바탕 화면\로또 예측\LottoWebApp"
$files = Get-ChildItem -Path $folderPath -Filter "*당첨번호*.xlsx"

if ($files.Count -eq 0) {
    Write-Error "No matching Excel file found."
    exit
}

$targetFile = $files[0]
Write-Host "Found File: $($targetFile.FullName)"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Open($targetFile.FullName)
    $sheet = $workbook.Sheets.Item(1)

    # Find headers row (sometimes it's row 1, sometimes row 2 or 3)
    # We'll look for "회차" or "Round" in first 5 rows
    $headerRowIndex = 0
    $colMap = @{} # Name -> Index

    for ($r = 1; $r -le 5; $r++) {
        for ($c = 1; $c -le 20; $c++) {
            $val = $sheet.Cells.Item($r, $c).Text
            if ($val -match "회차") { 
                $headerRowIndex = $r 
                break
            }
        }
        if ($headerRowIndex -gt 0) { break }
    }

    if ($headerRowIndex -eq 0) {
        Write-Host "Could not find header '회차'. Assuming Row 1."
        $headerRowIndex = 1
    }

    # Map columns
    for ($c = 1; $c -le 20; $c++) {
        $val = $sheet.Cells.Item($headerRowIndex, $c).Text
        if (-not [string]::IsNullOrWhiteSpace($val)) {
            $colMap[$val] = $c
        }
    }
    
    Write-Host "Header Row: $headerRowIndex"
    Write-Host "Columns: $($colMap.Keys -join ', ')"

    # Extract Data
    $data = @()
    $row = $headerRowIndex + 1
    
    # We need to find which columns correspond to what.
    # Usually: '년도', '회차', '추첨일', '1', '2', '3', '4', '5', '6', '보너스'
    # Flexible matching
    $roundCol = $null
    $dateCol = $null
    $numCols = @()
    $bonusCol = $null

    foreach ($key in $colMap.Keys) {
        if ($key -match "회차") { $roundCol = $colMap[$key] }
        elseif ($key -match "추첨일" -or $key -match "날짜") { $dateCol = $colMap[$key] }
        elseif ($key -match "보너스") { $bonusCol = $colMap[$key] }
        elseif ($key -match "^[0-9]+$" -or $key -match "No") { 
            # Often numbers are headers "1","2","3"... or "No1","No2"...
            # Let's simple check if we can identify 6 number columns.
            # Actually, standard Lotto excel structure is tricky.
        }
    }

    # If simple matching fails, let's look at raw column indices if typical structure
    if (-not $roundCol) { $roundCol = 2 } # Often col 2
    if (-not $dateCol) { $dateCol = 3 }   # Often col 3
    
    # Numbers are usually consecutive. Let's inspect known values to deduce.
    # We will grab all available columns for the first data row to debug if mapping fails.
    
    while ($true) {
        $roundVal = $sheet.Cells.Item($row, $roundCol).Text
        if ([string]::IsNullOrWhiteSpace($roundVal)) { break }
        
        # Parse Round
        try {
            $roundInt = [int]($roundVal -replace "[^0-9]", "")
        }
        catch {
            $row++
            continue
        }

        # Date
        $dateVal = $sheet.Cells.Item($row, $dateCol).Text
        
        # Numbers - Let's try to extract 7 numbers (6 + bonus) starting from after date usually
        # Standard Korean Lotto File:
        # Col 1: 년도
        # Col 2: 회차
        # Col 3: 추첨일
        # Col 4~9: 당첨결과 (1~6)
        # Col 10: 보너스
        # Col 11...
        
        $n1 = [int]$sheet.Cells.Item($row, 14).Text # Adjusting based on standard format assumption if needed?
        # WAIT, let's look at the headers output from previous failures if possible? No.
        
        # Let's grab specific columns based on standard official Excel
        # Official Excel: B(2)=회차, C(3)=추첨일, N(14)=1, O(15)=2, P(16)=3, Q(17)=4, R(18)=5, S(19)=6, T(20)=Bonus
        # Wait, usually numbers are M~S? 
        # Let's grab ranges.
        
        # Let's try to detect columns by content type in the first row of data
        # We will iterate row by row.
        
        # For this script, I will DUMP the first 5 rows of data as JSON first, so I can see column indices.
        # Then I will write a second script to Process it correctly. 
        # Writing "inspection_json" now.
        
        $rowData = @{}
        for ($c = 1; $c -le 20; $c++) {
            $rowData["Col_$c"] = $sheet.Cells.Item($row, $c).Text
        }
        $data += $rowData
        
        if ($data.Count -ge 5) { break }
        $row++
    }
    
    $json = $data | ConvertTo-Json -Depth 2
    $json | Set-Content "c:\Users\LENOVO\OneDrive\바탕 화면\로또 예측\LottoWebApp\preview_data.json" -Encoding UTF8

    $workbook.Close($false)
    $excel.Quit()
}
catch {
    Write-Error $_.Exception.Message
}
finally {
    if ($excel) {
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
