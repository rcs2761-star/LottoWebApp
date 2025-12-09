
# ASCII ONLY SCRIPT
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# Rely on CWD being set correctly by the tool execution
$files = Get-ChildItem -Filter "*.xlsx"

if ($files.Count -eq 0) {
    Write-Host "No xlsx found in CWD"
    Write-Host "CWD is: $((Get-Location).Path)"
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
    
    # Save to preview.json in CWD
    $output | ConvertTo-Json -Depth 2 | Set-Content "preview.json" -Encoding UTF8
    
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
