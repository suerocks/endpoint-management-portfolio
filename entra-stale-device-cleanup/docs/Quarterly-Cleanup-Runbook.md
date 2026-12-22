# Quarterly Stale Device Cleanup Runbook

Repeatable quarterly procedure for finding, reviewing, disabling, and permanently removing stale device objects (no activity for 6 months or more) across Microsoft Entra ID and on-premises Active Directory (AD). A phased 2–3 week window with a mandatory disable grace period protects active devices from accidental deletion while keeping directory hygiene and licensing accurate.

> Sanitized portfolio version. Internal links, document-control fields, and storage locations have been removed. Contoso is used for examples only.

## 1. Schedule and timeline

Run the discovery report on the last Friday of the third month of each quarter. Allow about one week for stakeholder review and a 10–14 day grace period after disabling before permanent deletion.

| Phase | Timing | Objective | Output |
|---|---|---|---|
| 1. Discover | Day 0 (last Friday of month 3) | Run the read-only report across Entra ID, Intune, Autopilot, and AD. | Approval workbook, PDF summary, Autopilot check |
| 2. Review | Week 1 (days 1–5) | Stakeholders review candidates and set exceptions to Approve = No. | Signed-off `Approval-StaleDevices-YYYY-MM-DD.xlsx` |
| 3. Disable | Week 2 (days 7–10) | Run `-WhatIf`, then live disable. Start the 10–14 day grace period. | `Disable-Log-*-Live.xlsx` (also the undo list) |
| 4. Delete | Week 3 (days 14–21, at least 10–14 days after disable) | Run `-WhatIf`, audit the log, then permanently delete confirmed stale devices. | `Delete-Log-*-Live.xlsx` |
| 5. Close out | Same day as phase 4 | Archive the audit trail and clean up working files. | Archived cycle folder |

Adjust around holidays. For example, move the review window or run the report earlier if the grace period would overlap a holiday period.

## 2. Prerequisites

- **Shell:** PowerShell 7 (`pwsh.exe`) run as Administrator on a domain-joined admin workstation that can reach a domain controller.
- **Entra role:** Cloud Device Administrator. Autopilot/Intune device admin rights are only needed to remove retired Autopilot identities.
- **Graph scopes:** discovery uses `Device.Read.All`, `DeviceManagementManagedDevices.Read.All`, and `DeviceManagementServiceConfig.ReadWrite.All`. Disable uses `Device.ReadWrite.All`; delete uses `Device.ReadWrite.All` and `DeviceManagementServiceConfig.ReadWrite.All` (for retired Autopilot identity removal).
- **AD rights:** delegated rights to disable computer objects, update the Description attribute, and delete computer objects, including child objects such as BitLocker recovery information.
- **Modules:** RSAT ActiveDirectory, `Microsoft.Graph.Identity.DirectoryManagement`, `Microsoft.Graph.DeviceManagement`, `Microsoft.Graph.DeviceManagement.Enrollment`, ImportExcel. Microsoft Edge is used for the headless PDF summary.
- **Working folder:** `C:\Reports\StaleDevices\` (created by the scripts if missing).

**Sign-in tip:** sign in to Windows with your admin account, then open PowerShell 7 as Administrator. Using "Run as different user" with admin credentials from a standard session often causes WAM `InteractiveBrowserCredential` errors during `Connect-MgGraph`.

| Script | Phase | Purpose |
|---|---|---|
| [`List-StaleDevices.ps1`](../List-StaleDevices.ps1) | 1. Report (read-only) | Finds devices inactive for 6+ months, cross-checks Intune, Autopilot, and AD, and builds the approval workbook and PDF summary. |
| [`Disable-StaleDevices.ps1`](../Disable-StaleDevices.ps1) | 3. Disable | Disables approved devices in AD (hybrid) or Entra ID (cloud). Supports `-WhatIf` and `-ReEnableLog` undo. |
| [`Delete-StaleDevices.ps1`](../Delete-StaleDevices.ps1) | 4. Delete | Permanently deletes confirmed stale, disabled devices after the grace period. Supports `-WhatIf`, a deadline guard, and live safety checks. |

## 3. Step-by-step

### Phase 1: Discovery report (read-only)

```powershell
Set-Location C:\Reports\StaleDevices
.\List-StaleDevices.ps1
```

Check that these files were created in `C:\Reports\StaleDevices\`:

- `Approval-StaleDevices-YYYY-MM-DD.xlsx`: review workbook with Instructions, Hybrid-Candidates, Cloud-Candidates, Autopilot-Review, and Other-Candidates tabs.
- `StaleDevices-Summary-YYYY-MM-DD.pdf`: summary by join type with Keep / Review / Candidate counts and Autopilot status (HTML if Edge is unavailable).
- `Autopilot-Check-YYYY-MM-DD.xlsx`: hardware status for Autopilot devices, matched by ZTDID, device ID, or serial number.
- Per-join-type workbooks: `EntraHybridJoined-`, `EntraJoined-`, `EntraRegistered-`, and `Other-Stale-YYYY-MM-DD.xlsx`.

Before sending the workbook out, open the PDF summary, confirm the AD check ran (no "AD module missing" warning), and compare stale counts with the previous quarter.

### Phase 2: Stakeholder review

Send the approval workbook and PDF summary to IT stakeholders and system owners.

- Each candidate sheet is protected. Reviewers can sort and filter, and edit only columns A–C: **Approve** (Yes/No), **ReviewedBy**, and **Comments**. Rows set to No are highlighted.
- Hybrid, Cloud, and Other candidate sheets default to Yes. Autopilot-Review defaults to No.
- Set Approve = No for servers, directory sync servers, domain infrastructure, Autopilot hardware still in stock or awaiting redeployment, recently imaged devices, and seasonal or spare devices.
- Save the finalized workbook and record the sign-off date.

### Phase 3: Disable approved devices

The disable script acts only on rows with Approve = Yes. It re-checks each device live and skips anything that has become active again. Hybrid computers are disabled in AD, with a dated note in the Description, and sync to Entra ID. Cloud and Other devices are disabled in Entra ID.

Dry run:

```powershell
.\Disable-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-YYYY-MM-DD.xlsx" -WhatIf
```

Review `Disable-Log-*-WhatIf.xlsx`, then run live:

```powershell
.\Disable-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-YYYY-MM-DD.xlsx"
```

Type `DISABLE` (exact uppercase) when prompted. Review the Summary tab (Done, Skipped, Failed) and investigate any Failed rows.

**Grace period ("scream test"):** wait at least 7–10 business days (10–14 calendar days recommended). If a device turns out to be needed, re-enable it individually or undo the run:

```powershell
.\Disable-StaleDevices.ps1 -ReEnableLog "C:\Reports\StaleDevices\Disable-Log-YYYY-MM-DD-HHmm-Live.xlsx"
```

### Phase 4: Permanently delete confirmed stale devices

> **Warning:** deletion cannot be undone. Wait at least 10–14 days after disabling. Pass `-EarliestLiveDate` set to the day after the re-enable deadline so live runs are blocked until the grace period has passed. `-WhatIf` is always allowed. Autopilot devices (`[ZTDID]`) are skipped unless the row has `Retired = Yes`.

Two modes:

- **Standard (no `-DisableLog`):** evaluates all approved rows with live AD/Entra checks, and skips anything enabled, re-enabled, active since the report, or already deleted.
- **Restricted (with `-DisableLog`):** limits deletion to devices the disable run actually disabled (Result = Done). Add `-ReEnableLog` to exclude devices that were rolled back.

Dry run:

```powershell
.\Delete-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-YYYY-MM-DD.xlsx" `
  -DisableLog "C:\Reports\StaleDevices\Disable-Log-YYYY-MM-DD-HHmm-Live.xlsx" `
  -EarliestLiveDate YYYY-MM-DD -WhatIf
```

Review `Delete-Log-*-WhatIf.xlsx` (Summary counts, skip reasons, Failed rows), then run the same command without `-WhatIf`. Type `DELETE` (exact uppercase) when prompted.

- The script signs in to Graph with device code and writes each action to CSV immediately, then builds the Excel log.
- Hybrid AD computer objects are deleted from AD (recursively if they have child objects such as BitLocker recovery keys). Their Entra objects are removed on the next sync.
- ConfigMgr and Intune device records are not removed by this script. Clean those up separately if needed.

### Phase 5: Archive and clean up

Archive to your team's documentation library, in a folder for the cycle (for example, `Contoso-IT-Docs/Reports-and-Logs/<Month-Year>/`):

| Keep | File | Why |
|---|---|---|
| Yes | `StaleDevices-Summary-YYYY-MM-DD.pdf` | Initial stale counts and recommendations |
| Yes | `Approval-StaleDevices-YYYY-MM-DD.xlsx` | Signed-off decisions and comments |
| Yes | `Disable-Log-*-Live.xlsx` (+ any `-ReEnable.xlsx`) | Record of disable and undo actions |
| Yes | `Delete-Log-*-Live.xlsx` | Record of deletions, AD distinguished names, and skips |
| Optional | `Autopilot-Check-YYYY-MM-DD.xlsx` | If Autopilot retirements were reviewed |

Delete locally: `*-WhatIf` logs, CSV duplicates, per-join-type exports, superseded runs, lock files, console captures, and screenshots.

After the next sync, spot-check 2–3 deleted hybrid devices in Entra ID to confirm they were removed, and run any separate Intune or ConfigMgr cleanup.

## 4. Troubleshooting

| Symptom | Likely cause | Resolution |
|---|---|---|
| WAM `InteractiveBrowserCredential` error on `Connect-MgGraph` | PowerShell was elevated with other credentials from a standard session. | Sign in to Windows with the admin account, then open `pwsh.exe` as Administrator. |
| "Live run refused: live deletion is not allowed before ..." | `-EarliestLiveDate` is in the future. | Wait until the grace period has passed, or correct the date. |
| Failed rows in a Disable or Delete log | AD connectivity or rights, protected or child objects, or a transient Graph error. | Read the Detail column. Check AD rights and connectivity to a domain controller, then re-run for the affected rows. |
| "Cannot replace" error in the report script | A same-day output file is open in Excel or locked by sync. | Close the workbook, wait for sync to finish, and re-run. |
| "ActiveDirectory module not found" | RSAT AD PowerShell is not installed. | Install RSAT AD tools or run from an admin workstation. |
| Autopilot device skipped during delete | The device has a `[ZTDID]` and is protected by default. | Only if the hardware is retired: add `Retired = Yes` on that row and re-run. |

## 5. Quarterly checklist

- [ ] Working folder is clear of the previous quarter's files.
- [ ] Report run; AD and Graph checks completed without warnings.
- [ ] PDF summary reviewed and approval workbook generated.
- [ ] Approval workbook and PDF sent for review.
- [ ] Exceptions (servers, sync servers, Autopilot stock, seasonal devices) set to Approve = No.
- [ ] Stakeholder sign-off received.
- [ ] Disable `-WhatIf` run and reviewed.
- [ ] Disable live run completed (typed `DISABLE`); Failed rows checked.
- [ ] 10–14 day grace period completed; re-enable requests handled.
- [ ] `-EarliestLiveDate` matches this quarter's deadline.
- [ ] Delete `-WhatIf` run; Summary and Failed rows reviewed.
- [ ] Delete live run completed (typed `DELETE`); final counts verified.
- [ ] Deleted hybrid devices spot-checked in Entra ID after sync.
- [ ] Final PDF, approval workbook, and live logs archived.
- [ ] Temporary and `-WhatIf` files removed locally.
- [ ] Separate Intune / ConfigMgr cleanup logged if applicable.
