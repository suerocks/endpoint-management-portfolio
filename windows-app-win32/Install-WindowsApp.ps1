$ErrorActionPreference = 'Stop'
$log = 'C:\Windows\Temp\Install-WindowsApp.log'
Start-Transcript -Path $log -Force
try {
    $here = Split-Path -Parent $MyInvocation.MyCommand.Path
    $app = Get-ChildItem "$here\MicrosoftCorporationII.Windows365*.msix" | Select-Object -First 1
    $lic = Get-ChildItem "$here\*License*.xml" | Select-Object -First 1
    if (-not $app) { throw 'Main .msix not found' }
    if (-not $lic) { throw 'License XML not found' }
    Write-Output "Package: $($app.Name)"
    $vclibs = Get-ChildItem "$here\Dependencies\Microsoft.VCLibs.140.00_*.appx" -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notmatch 'UWPDesktop' } | Select-Object -First 1
    $vclibsDt = Get-ChildItem "$here\Dependencies\Microsoft.VCLibs.140.00.UWPDesktop_*.appx" -ErrorAction SilentlyContinue |
        Select-Object -First 1
    $war = Get-ChildItem "$here\Dependencies\Microsoft.WindowsAppRuntime*.msix" -ErrorAction SilentlyContinue |
        Select-Object -First 1
    $deps = @($vclibs, $vclibsDt, $war) | Where-Object { $_ } | ForEach-Object { $_.FullName }
    if ($deps.Count -gt 0) {
        Write-Output "Dependencies: $($deps -join ', ')"
        Add-AppxProvisionedPackage -Online -PackagePath $app.FullName `
            -DependencyPackagePath $deps -LicensePath $lic.FullName
    } else {
        Write-Output 'No bundled dependencies; installing main package only'
        Add-AppxProvisionedPackage -Online -PackagePath $app.FullName `
            -LicensePath $lic.FullName
    }
    $pkg = Get-AppxProvisionedPackage -Online |
        Where-Object { $_.DisplayName -eq 'MicrosoftCorporationII.Windows365' }
    if (-not $pkg) { throw 'Not provisioned after install' }
    Write-Output "Provisioned version: $($pkg.Version)"
    Stop-Transcript
    exit 0
}
catch {
    Write-Output $_.Exception.ToString()
    Stop-Transcript
    exit 1
}