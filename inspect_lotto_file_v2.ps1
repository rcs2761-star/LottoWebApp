try {
    $fileName = "당첨번호.xls.xlsx"
    $folderPath = "c:\Users\LENOVO\OneDrive\바탕 화면\로또 예측\LottoWebApp"
    $fullPath = Join-Path $folderPath $fileName
    
    # Resolve absolute path to handle potential encoding weirdness or relative path issues
    $resolvedPath = (Get-Item $fullPath).FullName
    Write-Host "Resolved Path: $resolvedPath"

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $workbook = $excel.Workbooks.Open($resolvedPath)
    $sheet = $workbook.Sheets.Item(1)

    $headers = @()
    for ($i = 1; $i -le 20; $i++) {
        $val = $sheet.Cells.Item(1, $i).Text
        if ([string]::IsNullOrWhiteSpace($val)) { break }
        $headers += $val
    }

    Write-Host "Headers: $($headers -join ', ')"
    
    # Read first 3 rows of data to see structure
    for ($r = 2; $r -le 4; $r++) {
        $row = @()
        for ($i = 1; $i -le $headers.Count; $i++) {
            $row += $sheet.Cells.Item($r, $i).Text
        }
        Write-Host "Row $r: $($row -join ', ')"
    }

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
