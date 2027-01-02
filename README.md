# endpoint-management-portfolio

Sanitized scripts, remediations, and runbooks from endpoint, identity, and Microsoft 365 Apps work. Paths, usernames, and internal names have been replaced with generic values. Nothing here is tied to a specific organization.

Each project folder has its own README.

## Projects

Listed in showcase order.

### 1. [Entra & AD stale device lifecycle](entra-stale-device-cleanup/)

A quarterly, approval-gated lifecycle for devices inactive for 6+ months: a read-only report cross-checked against Intune, Autopilot, and Active Directory, an approval-based disable with undo, and a guarded permanent delete. Safety controls include `-WhatIf`, typed `DISABLE`/`DELETE` confirmations, a deadline guard, live re-checks, undo and audit logs, and Autopilot `[ZTDID]` protection. Includes a sanitized quarterly runbook.

### 2. [Intune Chrome orphan remediation](intune-chrome-remediation/)

Detection and remediation for a broken Chrome install. A Win32 detection rule that only checks the Chrome folder can report the app as installed when `chrome.exe` is missing. Detection here checks for `chrome.exe`. The remediation removes the leftover MSI registration and starts an MDM sync so Intune can reinstall Chrome.

### 3. [Autopilot pre-provisioning: Microsoft 365 Apps interrupted by restarts](autopilot-preprovisioning-m365-apps/)

Troubleshooting case study. The built-in Microsoft 365 Apps install was killed by the hybrid join restart and the Reseal shutdown (Event 1074), failing with Click-to-Run error 1115, and the ESP timed out in the user flow. The fix is to package Office as a Win32 app with the Office Deployment Tool and put it on the ESP blocking list.

### 4. [Windows App (Windows 365) Win32 packaging](windows-app-win32/)

Provisions the Windows App (Windows 365) for all users from an MSIX stored next to the script, including optional dependencies and a licence file. It confirms the package is provisioned and exits 0 or 1. The MSIX, licence, and dependencies are not included.

### 5. [Intune ACE 2007 OLE DB remediation](intune-ace2007-remediation/)

Detection and remediation pair for the 32-bit Access Database Engine 2007 OLE DB provider (`Microsoft.ACE.OLEDB.12.0`) breaking after monthly Microsoft 365 Apps updates. Detection confirms the provider is registered and its DLL exists. Remediation repairs the product with `msiexec`, reinstalls if needed, and re-checks.

### 6. [Microsoft 365 Apps update channel](m365-apps-update-channel/)

An Intune detection and remediation pair for the Click-to-Run update channel. Detection reads `UpdateChannel` and treats the Monthly Enterprise Channel as compliant. Remediation sets the channel to Monthly Enterprise and starts Office Automatic Updates. The detection variable is named `$cdn`, but it reads `UpdateChannel`, not `CDNBaseUrl`.

### 7. [BYOD exclude-group bulk add](byod-exclude-group/)

Two Active Directory scripts. The first looks up SamAccountName and UPN from a CSV of display names. The second bulk-adds the found accounts to an AD group. The group name in the script is a placeholder.

### 8. [SCCM user Temp cleanup](sccm-temp-cleanup/)

Clears each user profile's local Temp folder and writes a log. It was used from an SCCM task sequence to free disk space before a Windows 11 upgrade.

## Supporting sample

[bitlocker-enable](bitlocker-enable/) adds a TPM protector and turns on BitLocker for C:. It does not add a recovery-password protector, so it is not one of the main showcases.

## Before you run anything

Read the README in each folder. Several scripts change devices or Active Directory. Test on one device first, and use `-WhatIf` where it is supported.

## Contact

Open to Cloud & Identity and endpoint engineering conversations. Connect with me on [LinkedIn](https://www.linkedin.com/in/ag-sue).
