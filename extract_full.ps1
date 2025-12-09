
# ASCII ONLY SCRIPT
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$files = Get-ChildItem -Filter "*.xlsx"
if ($files.Count -eq 0) { exit }
$target = $files[0].FullName
Write-Host "Target: $target"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($target)
    $sh = $wb.Sheets.Item(1)

    $output = @()
    $r = 3

    while ($true) {
        $roundStr = $sh.Cells.Item($r, 1).Text
        if ([string]::IsNullOrWhiteSpace($roundStr)) { break }
        
        # Parse Round (remove non-digits just in case)
        $round = [int]($roundStr -replace "[^0-9]", "")
        $date = $sh.Cells.Item($r, 2).Text
        
        # Numbers Col 3 to 8
        $nums = @()
        for ($c = 3; $c -le 8; $c++) {
            $n = $sh.Cells.Item($r, $c).Text
            if (-not [string]::IsNullOrWhiteSpace($n)) {
                $nums += [int]($n -replace "[^0-9]", "")
            }
        }
        
        # Bonus Col 9
        $bonusStr = $sh.Cells.Item($r, 9).Text
        $bonus = 0
        if (-not [string]::IsNullOrWhiteSpace($bonusStr)) {
            $bonus = [int]($bonusStr -replace "[^0-9]", "")
        }
        else {
            # Fallback if bonus is missing or separate?
            # Based on inspection, it is Col 9.
        }

        $obj = @{
            round   = $round
            date    = $date
            numbers = $nums
            bonus   = $bonus
        }
        $output += $obj
        
        if ($r % 100 -eq 0) { Write-Host "Processed Row $r..." }
        $r++
    }
    
    $output | ConvertTo-Json -Depth 3 | Set-Content "lotto_data.json" -Encoding UTF8
    
    Write-Host "Done. Total Rows: $($output.Count)"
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
