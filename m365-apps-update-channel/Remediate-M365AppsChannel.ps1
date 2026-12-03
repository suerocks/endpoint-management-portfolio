$c2r = @(
 "$env:ProgramFiles\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe",
 "${env:ProgramFiles(x86)}\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
& $c2r /changesetting Channel=MonthlyEnterprise
schtasks /Run /TN "\Microsoft\Office\Office Automatic Updates 2.0"
