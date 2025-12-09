
# ASCII ONLY SCRIPT
# output encoding utf8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$folder = "c:\Users\LENOVO\OneDrive\바탕 화면\로또 예측\LottoWebApp"
$files = Get-ChildItem -Path $folder -Filter "*.xlsx"

if ($files.Count -eq 0) {
    Write-Host "No xlsx found"
    exit
}

$target = $files[0].FullName
Write-Host "Target: $target"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($target)
    $sh = $wb.Sheets.Item(1)

    $output = @()
    
    # Read rows 1 to 5
    for ($r = 1; $r -le 5; $r++) {
        $rowObj = @{}
        for ($c = 1; $c -le 20; $c++) {
            $val = $sh.Cells.Item($r, $c).Text
            $rowObj["Col_$c"] = $val
        }
        $output += $rowObj
    }
    
    $jsonPath = Join-Path $folder "preview.json"
    $output | ConvertTo-Json -Depth 2 | Set-Content $jsonPath -Encoding UTF8
    
    Write-Host "Done"
    $wb.Close($false)
    $excel.Quit()
}
catch {
    Write-Host "Error: $_"
}
finally {
    if ($excel) {
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}
