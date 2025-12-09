
$jsonContent = Get-Content "lotto_data.json" -Raw -Encoding UTF8
$jsContent = "const LOADED_DATA = " + $jsonContent + ";"
Set-Content "lotto_data.js" -Value $jsContent -Encoding UTF8
Write-Host "lotto_data.js created."
