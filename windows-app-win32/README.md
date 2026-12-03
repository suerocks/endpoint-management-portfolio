# Windows App Intune Win32 install

`Install-WindowsApp.ps1` provisions the Windows App (`MicrosoftCorporationII.Windows365`) for all users from an MSIX stored next to the script.

It looks for a matching MSIX, a licence XML, and optional dependencies (VCLibs and Windows App Runtime). It uses `Add-AppxProvisionedPackage`, then confirms the package is provisioned.

Exit 0 means provisioned. Exit 1 means a required file was missing or provisioning failed. The transcript is `C:\Windows\Temp\Install-WindowsApp.log`.

Run it as System, which is the usual Intune Win32 install behaviour. The MSIX, licence and dependencies are not included here.
