$c2r = @(
 "$env:ProgramFiles\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe",
 "${env:ProgramFiles(x86)}\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $c2r -or -not (Test-Path $c2r)) {
    Write-Output "Microsoft 365 Apps / Click-to-Run is not installed."
    exit 1
}
& $c2r /changesetting Channel=MonthlyEnterprise
schtasks /Run /TN "\Microsoft\Office\Office Automatic Updates 2.0"
