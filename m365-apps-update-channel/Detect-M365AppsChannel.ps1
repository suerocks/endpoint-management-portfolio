$cfg = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$cdn = (Get-ItemProperty $cfg -ErrorAction SilentlyContinue).UpdateChannel
if ($cdn -like '*55336b82-a18d-4dd6-b5f6-9e5095c314a6*') { exit 0 }
exit 1
