# Intune remediation: Access Database Engine 2007 (ACE OLE DB)

An Intune Remediations (Proactive Remediations) detection and remediation pair that finds and repairs a broken **Microsoft Access Database Engine 2007** OLE DB provider (`Microsoft.ACE.OLEDB.12.0`).

## Problem

Older line-of-business tools and Access/Excel data connections use the 32-bit ACE 2007 OLE DB provider. After monthly Microsoft 365 Apps updates, the provider can stop working: the registration is removed or damaged, or the provider DLL goes missing. Users then see connection errors in apps that read Access databases or spreadsheets through OLE DB, and each case needs a manual repair or reinstall.

## Root cause

- ACE 2007 is **32-bit only**, so its registration lives in the 32-bit registry view (`WOW6432Node`).
- Updates to Microsoft 365 Apps and newer ACE components can overwrite or remove the 2007 provider's COM registration or files.
- A simple "is the product installed" check is not enough, because the product can still be listed while the provider no longer works.

## Detection logic: [`Detect-ACE2007.ps1`](Detect-ACE2007.ps1)

1. Looks up the ProgID `Microsoft.ACE.OLEDB.12.0` and reads its CLSID, checking the 32-bit view first, then the 64-bit view.
2. Follows the CLSID to `InprocServer32` and expands any environment variables in the DLL path.
3. Exits **0** (healthy) only if the provider is registered **and** the DLL exists. Otherwise exits **1**, which triggers remediation.

## Remediation logic: [`Remediate-ACE2007.ps1`](Remediate-ACE2007.ps1)

1. Finds the installed "Access database engine 2007" product in the uninstall keys and repairs it with `msiexec /fam <ProductCode> /qn REBOOT=ReallySuppress`, which rewrites the registration and files.
2. If the provider is still broken (or the product is not installed), runs the ACE 2007 installer silently (`/quiet`) from `-InstallerPath`.
3. Re-checks the provider and exits **0** if fixed or **1** if still broken.

`-InstallerPath` defaults to a local cache folder, `C:\ProgramData\ACE2007\AccessDatabaseEngine.exe`, which a Win32 app can populate. It can also point to a file share the computer account can read, for example `\\fileserver\software\ACE2007\AccessDatabaseEngine.exe`.

## Logging

The remediation writes a timestamped log to:

```
C:\ProgramData\Microsoft\IntuneManagementExtension\Logs\ACE2007-Remediation.log
```

This sits next to the Intune Management Extension logs, so it is easy to collect with device diagnostics. The log records the product found, `msiexec` and installer exit codes, and the final result. Detection output ("Healthy" or "Broken", with the DLL path) appears in the remediation's pre/post detection output in Intune.

## Deployment and testing

1. In Intune, go to **Devices > Scripts and remediations** (Remediations) and create a script package.
2. Upload `Detect-ACE2007.ps1` and `Remediate-ACE2007.ps1`.
3. Set **Run this script using the logged-on credentials** to **No** (runs as SYSTEM), and run it in **64-bit PowerShell** so the `WOW6432Node` view is consistent.
4. Make sure the installer is available at `-InstallerPath` on targeted devices, or pass a different path.
5. Schedule it to run after monthly Microsoft 365 Apps updates.
6. Test on a pilot device: confirm a healthy device reports "Without issues", break the provider registration on a test device to confirm remediation runs and restores it, then check the log and the provider with a test connection from the dependent app.
7. Roll out to the affected device group.

## Notes

- Newer ACE redistributables (2010/2016) are 64-bit capable but are not always drop-in replacements for apps that require the 32-bit 2007 provider. This remediation keeps the 2007 provider working for those apps.
- The installer is not included in this repository.
