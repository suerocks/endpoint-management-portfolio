<#
  Detect-ACE2007.ps1  (Intune Remediations - detection)
  Checks that the Access Database Engine 2007 OLE DB provider (Microsoft.ACE.OLEDB.12.0)
  is registered and its DLL exists. ACE 2007 is 32-bit only, so the 32-bit registry view is checked.
  Exit 0 = healthy, Exit 1 = broken/missing (runs remediation).
#>
$ProgId = 'Microsoft.ACE.OLEDB.12.0'
$Roots  = @('HKLM:\SOFTWARE\WOW6432Node\Classes', 'HKLM:\SOFTWARE\Classes')

foreach ($Root in $Roots) {
    $ClsidKey = Join-Path $Root "$ProgId\CLSID"
    if (-not (Test-Path $ClsidKey)) { continue }
    $Clsid = (Get-ItemProperty $ClsidKey).'(default)'
    if (-not $Clsid) { continue }
    $Inproc = Join-Path $Root "CLSID\$Clsid\InprocServer32"
    if (Test-Path $Inproc) {
        $Dll = [Environment]::ExpandEnvironmentVariables((Get-ItemProperty $Inproc).'(default)')
        if ($Dll -and (Test-Path $Dll)) {
            Write-Output "Healthy: $ProgId registered ($Dll)"
            exit 0
        }
    }
}
Write-Output "Broken: $ProgId not registered or DLL missing"
exit 1
