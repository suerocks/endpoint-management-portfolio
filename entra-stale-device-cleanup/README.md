# Entra stale device cleanup

Two scripts for a monthly review of devices that have not signed in for 6 months.

- `StaleDevicesList2.ps1` is read-only. It lists stale Entra devices and cross-checks Intune, Autopilot and Active Directory. Autopilot is matched by ZTDID, then Entra device ID, then serial number. It writes Excel reports and an approval workbook with a Yes/No column.
- `Disable-StaleDevices.ps1` reads that approval workbook and disables only rows marked Yes. Hybrid devices are disabled in Active Directory. Cloud-only devices are disabled in Entra. It supports `-WhatIf`, asks you to type DISABLE before a live run, and writes an Excel log that can be used to re-enable.

Autopilot-owned Entra objects (a `[ZTDID]` in PhysicalIds) can look stale even when the hardware is still in use. The report marks those for review instead of treating them as candidates.

Nothing is deleted.

Requires Microsoft Graph PowerShell, ImportExcel, and the Active Directory module for hybrid checks.
