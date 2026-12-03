# Intune Chrome remediation

Use this when Intune shows Google Chrome as installed, but `chrome.exe` is missing.

A Win32 detection rule that only checks for the folder `C:\Program Files\Google\Chrome\Application` keeps passing after Chrome is partly removed. Intune then never reinstalls it.

- `Detect-Chrome.ps1` checks for `chrome.exe`. Exit 0 means present. Exit 1 means missing, so the remediation runs.
- `Remediate-ChromeOrphan.ps1` finds Google Chrome uninstall entries, uninstalls an MSI product code if one is registered, removes the leftover uninstall key, and starts an MDM sync so Intune can reinstall Chrome.

The remediation always exits 0. Check `C:\Windows\Temp\ChromeOrphanCleanup.log` if Chrome does not come back.
