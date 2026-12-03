# endpoint-management-portfolio

Sanitised scripts from endpoint, identity and Microsoft 365 Apps work. Paths, usernames and internal group names have been replaced with generic values. Nothing here is tied to a specific organisation.

Each project folder has its own README.

## Projects

Listed in showcase order.

### 1. [Entra stale device cleanup](entra-stale-device-cleanup/)

A read-only report of devices that have not signed in for 6 months, cross-checked against Intune, Autopilot and Active Directory, plus an approval-based disable script. The disable script supports WhatIf, confirms before a live run, and writes an Excel log that can be used to re-enable. Nothing is deleted. Autopilot-owned Entra objects are marked for review, because they can look stale while the hardware is still in use.

### 2. [Intune Chrome remediation](intune-chrome-remediation/)

Detection and remediation for a broken Chrome install. A Win32 detection rule that only checks the Chrome folder can report the app as installed when `chrome.exe` is missing. Detection here checks for `chrome.exe`. The remediation removes the leftover MSI registration and starts an MDM sync so Intune can reinstall Chrome.

### 3. [Windows App Win32 packaging](windows-app-win32/)

Provisions the Windows App (Windows 365) for all users from an MSIX stored next to the script, including optional dependencies and a licence file. It confirms the package is provisioned and exits 0 or 1. The MSIX, licence and dependencies are not included.

### 4. [Microsoft 365 Apps update channel](m365-apps-update-channel/)

An Intune detection and remediation pair for the Click-to-Run update channel. Detection reads `UpdateChannel` and treats the Monthly Enterprise Channel as compliant. Remediation sets the channel to Monthly Enterprise and starts Office Automatic Updates. The detection variable is named `$cdn`, but it reads `UpdateChannel`, not `CDNBaseUrl`.

### 5. [BYOD exclude-group bulk add](byod-exclude-group/)

Two Active Directory scripts. The first looks up SamAccountName and UPN from a CSV of display names. The second bulk-adds the found accounts to an AD group. The group name in the script is a placeholder.

### 6. [SCCM user Temp cleanup](sccm-temp-cleanup/)

Clears each user profile's local Temp folder and writes a log. It was used from an SCCM task sequence to free disk space before a Windows 11 upgrade.

## Supporting sample

[bitlocker-enable](bitlocker-enable/) adds a TPM protector and turns on BitLocker for C:. It does not add a recovery-password protector, so it is not one of the main showcases.

## Before you run anything

Read the README in each folder. Several scripts change devices or Active Directory. Test on one device first.
