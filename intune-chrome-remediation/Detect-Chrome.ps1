$exe = "C:\Program Files\Google\Chrome\Application\chrome.exe"
if (Test-Path $exe) { Write-Output "Chrome present"; exit 0 }
else { Write-Output "Chrome missing"; exit 1 }
