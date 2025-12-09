$path = "c:\Users\LENOVO\OneDrive\바탕 화면\로또 예측\LottoWebApp\당첨번호.xls.xlsx"
$excel = New-Object -ComObject Excel.Application
$workbook = $excel.Workbooks.Open($path)
$sheet = $workbook.Sheets.Item(1)

$headers = @()
for ($i = 1; $i -le 20; $i++) {
    $val = $sheet.Cells.Item(1, $i).Text
    if ([string]::IsNullOrWhiteSpace($val)) { break }
    $headers += $val
}

Write-Host "Headers: $($headers -join ', ')"

# Also read first row of data to check format
$firstRow = @()
for ($i = 1; $i -le $headers.Count; $i++) {
    $firstRow += $sheet.Cells.Item(2, $i).Text
}
Write-Host "First Row: $($firstRow -join ', ')"

$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
