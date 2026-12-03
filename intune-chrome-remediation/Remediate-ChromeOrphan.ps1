Start-Transcript "C:\Windows\Temp\ChromeOrphanCleanup.log" -Append
$keys = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
       "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
Get-ItemProperty $keys -ErrorAction SilentlyContinue |
 Where-Object { $_.DisplayName -like "*Google Chrome*" } | ForEach-Object {
   $code = $_.PSChildName
   if ($code -match '^\{.*\}$') {
       Start-Process msiexec.exe -ArgumentList "/x $code /qn /norestart" -Wait
   }
   Remove-Item $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
}
# Trigger an MDM sync
Get-ScheduledTask -TaskPath "\Microsoft\Windows\EnterpriseMgmt\*" -TaskName "Schedule #3 created by enrollment client" -ErrorAction SilentlyContinue | Start-ScheduledTask
Stop-Transcript
exit 0
