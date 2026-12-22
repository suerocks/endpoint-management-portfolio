<#
  Remediate-ACE2007.ps1  (Intune Remediations - remediation, runs as SYSTEM)
  1. If ACE 2007 is still installed, repairs it with msiexec (rewrites registry + files).
  2. If it isn't installed, runs the installer silently from $InstallerPath.
  3. Re-checks the provider and exits 0 (fixed) or 1 (still broken).
  Log: C:\ProgramData\Microsoft\IntuneManagementExtension\Logs\ACE2007-Remediation.log

  $InstallerPath can be a local cache folder (for example, copied there by a Win32 app)
  or a UNC share that the computer account can read, e.g. \\fileserver\software\ACE2007\AccessDatabaseEngine.exe
#>
param(
    [string]$InstallerPath = 'C:\ProgramData\ACE2007\AccessDatabaseEngine.exe'
)
$Installer = $InstallerPath

$Log = 'C:\ProgramData\Microsoft\IntuneManagementExtension\Logs\ACE2007-Remediation.log'
function Write-Log($Msg) { "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $Msg" | Out-File $Log -Append -Encoding utf8; Write-Output $Msg }

function Test-Ace {
    $ProgId = 'Microsoft.ACE.OLEDB.12.0'
    foreach ($Root in 'HKLM:\SOFTWARE\WOW6432Node\Classes','HKLM:\SOFTWARE\Classes') {
        $ClsidKey = Join-Path $Root "$ProgId\CLSID"
        if (-not (Test-Path $ClsidKey)) { continue }
        $Clsid  = (Get-ItemProperty $ClsidKey).'(default)'
        $Inproc = Join-Path $Root "CLSID\$Clsid\InprocServer32"
        if ($Clsid -and (Test-Path $Inproc)) {
            $Dll = [Environment]::ExpandEnvironmentVariables((Get-ItemProperty $Inproc).'(default)')
            if ($Dll -and (Test-Path $Dll)) { return $true }
        }
    }
    return $false
}

Write-Log '--- Remediation started ---'

# Find the installed ACE 2007 product (32-bit uninstall key)
$Product = Get-ItemProperty 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
                            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*' -ErrorAction SilentlyContinue |
           Where-Object { $_.DisplayName -like '*Access database engine 2007*' -and $_.PSChildName -match '^\{.+\}$' } |
           Select-Object -First 1

try {
    if ($Product) {
        Write-Log "Installed: $($Product.DisplayName) $($Product.PSChildName). Repairing."
        $p = Start-Process msiexec.exe -ArgumentList "/fam $($Product.PSChildName) /qn REBOOT=ReallySuppress" -Wait -PassThru
        Write-Log "msiexec repair exit code: $($p.ExitCode)"
    }

    if (-not (Test-Ace)) {
        if (-not (Test-Path $Installer)) { Write-Log "Installer not found: $Installer"; exit 1 }
        Write-Log "Running installer: $Installer /quiet"
        $p = Start-Process $Installer -ArgumentList '/quiet' -Wait -PassThru
        Write-Log "Installer exit code: $($p.ExitCode)"
    }
}
catch { Write-Log "Error: $($_.Exception.Message)"; exit 1 }

if (Test-Ace) { Write-Log 'Fixed: Microsoft.ACE.OLEDB.12.0 registered.'; exit 0 }
Write-Log 'Still broken after remediation.'
exit 1
