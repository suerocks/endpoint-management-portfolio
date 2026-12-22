# Entra & AD stale device lifecycle

A quarterly, approval-gated process that finds devices inactive for 6 months or more, disables them, and permanently deletes them only after a grace period. It covers Microsoft Entra ID, Intune, Windows Autopilot, and on-premises Active Directory (hybrid join).

## The problem

Device objects build up in Entra ID and AD after hardware is retired, replaced, or reimaged. Deleting them on the strength of one "last sign-in" date is risky:

- A device can look stale in Entra ID but still be active in Intune or AD.
- Autopilot objects (a `[ZTDID]` in PhysicalIds) can look stale while the hardware is still in use or waiting to be deployed.
- Hybrid devices should be removed at the source (AD), or they come back on the next sync.

## The solution: Report, Disable, Delete

| Stage | Script | What it does |
|---|---|---|
| 1. Report | [`List-StaleDevices.ps1`](List-StaleDevices.ps1) | Read-only. Lists stale Entra devices and cross-checks Intune last sync, AD last logon, and Autopilot last contact (matched by ZTDID, then Entra device ID, then serial number). Labels each device Keep, Review, or Candidate. Writes per-join-type workbooks, an Autopilot check, a PDF summary, and an approval workbook with a Yes/No column. |
| 2. Disable | [`Disable-StaleDevices.ps1`](Disable-StaleDevices.ps1) | Disables only rows marked Approve = Yes. Hybrid devices are disabled in AD (with a dated note in the Description); cloud and Other devices are disabled in Entra ID. Includes an undo mode (`-ReEnableLog`). |
| 3. Delete | [`Delete-StaleDevices.ps1`](Delete-StaleDevices.ps1) | After the grace period, permanently deletes approved devices that are still disabled. Hybrid computers are deleted from AD (recursively if they have child objects such as BitLocker recovery items); the Entra object clears on the next sync. Cloud devices are deleted in Entra ID. |

The full operating procedure is in [docs/Quarterly-Cleanup-Runbook.md](docs/Quarterly-Cleanup-Runbook.md). Preview synthetic sample output in [samples/README.md](samples/README.md).

```mermaid
flowchart LR
  A[Report: read-only cross-check] --> B[Stakeholder approval workbook]
  B --> C[Disable -WhatIf, then live]
  C --> D[Grace period 10-14 days]
  D -->|Device needed| E[Re-enable from disable log]
  D -->|Still disabled| F[Delete -WhatIf, then live]
  F --> G[Archive audit logs]
```

## Safety controls

- **Approval gate:** only rows explicitly marked Yes are acted on. Reviewer sheets are protected, with a Yes/No dropdown.
- **`-WhatIf`:** every change script can be previewed, and the preview writes its own log.
- **Typed confirmation:** a live disable requires typing `DISABLE`; a live delete requires typing `DELETE`.
- **Deadline guard:** `Delete-StaleDevices.ps1 -EarliestLiveDate <date>` refuses live deletions before the day after the re-enable deadline.
- **Live re-checks:** before each change, the scripts re-read Entra ID and AD and skip devices that signed in again, were re-enabled, changed join type, no longer exist, or match more than one AD object.
- **Autopilot `[ZTDID]` protection:** Autopilot objects go to a Review sheet that defaults to No. The delete script never removes an Autopilot device unless the row is flagged `Retired = Yes`, and then removes the Autopilot identity first.
- **Undo and audit logs:** the disable log doubles as the re-enable list. The delete log records name, join type, IDs, AD distinguished name, AD GUID/SID, timestamp, and result for every action, written as it happens.
- **Scope control:** `-DisableLog` limits deletion to devices the disable run actually disabled, and `-ReEnableLog` excludes devices that were rolled back.

## Usage

```powershell
# 1. Report (read-only)
.\List-StaleDevices.ps1
.\List-StaleDevices.ps1 -MonthsStale 6 -OutputFolder "C:\Reports\StaleDevices"

# 2. Disable approved devices
.\Disable-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-yyyy-MM-dd.xlsx" -WhatIf
.\Disable-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-yyyy-MM-dd.xlsx"

# Undo a disable run
.\Disable-StaleDevices.ps1 -ReEnableLog "C:\Reports\StaleDevices\Disable-Log-yyyy-MM-dd-HHmm-Live.xlsx"

# 3. Delete after the grace period
.\Delete-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-yyyy-MM-dd.xlsx" `
  -DisableLog "C:\Reports\StaleDevices\Disable-Log-yyyy-MM-dd-HHmm-Live.xlsx" `
  -EarliestLiveDate yyyy-MM-dd -WhatIf
```

## Impact

- Replaced ad hoc, manual stale-device checks with a repeatable quarterly cycle that has a clear approval step and audit trail.
- Reduced the risk of removing active devices by cross-checking four sources and re-checking each device live before any change.
- Kept Autopilot hardware protected by default, so devices waiting for deployment are not deleted by mistake.
- Made rollback simple during the grace period: a device can be re-enabled individually or a whole disable run can be undone from its log.

## Requirements

- Microsoft Graph PowerShell (`Microsoft.Graph.Identity.DirectoryManagement`, `Microsoft.Graph.DeviceManagement`, `Microsoft.Graph.DeviceManagement.Enrollment`), ImportExcel, and RSAT ActiveDirectory for hybrid checks.
- Microsoft Edge for the PDF summary.
- Roles: Cloud Device Administrator, delegated AD rights to disable and delete computer objects, and Autopilot/Intune device admin rights only when removing retired Autopilot identities.

## Notes

- ConfigMgr and Intune device records are not removed by the delete script. Clean those up separately if needed.
- Test with `-WhatIf` first and review the logs before any live run.
