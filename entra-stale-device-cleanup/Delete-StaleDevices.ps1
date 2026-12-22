<#
.SYNOPSIS
 Delete Stale Devices (PERMANENT - run with -WhatIf first)

.DESCRIPTION
 This script permanently deletes the devices that Disable-StaleDevices.ps1 disabled, so a
 live run must wait until the re-enable grace period has passed. Set -EarliestLiveDate to
 the day after your re-enable deadline. A runtime guard then refuses live runs before that
 date. -WhatIf is always allowed.

 Which rows are acted on (same approval workbook as Disable-StaleDevices.ps1):
   - If a sheet has a "Delete" column: only rows with Delete = Yes.
   - Otherwise: rows with Approve = Yes (the rows the disable run acted on),
     minus any device listed as re-enabled in the -ReEnableLog file(s),
     minus anything that is currently enabled (re-checked live, see below).
   - If -DisableLog is supplied, only devices the disable run actually disabled (Result = Done) are kept.

 What it does:
   - Hybrid joined (TrustType ServerAd): deletes the on-prem AD computer object (Remove-ADComputer,
     or Remove-ADObject -Recursive if it has child objects such as BitLocker recovery items).
     The Entra object is removed by the next Entra Connect sync. The AD object must exist and still be disabled.
   - Entra joined (AzureAd), registered (Workplace) and Other: deletes the device in Entra ID (Graph).
   - Autopilot (physicalIds contains [ZTDID]): never deleted unless the row has Retired = Yes.
     Retired rows have the Autopilot identity removed first, then the device.

 Re-check before each action. A device is skipped and logged if it:
   - signed in after the report date, or within the stale window (Entra or AD),
   - was re-enabled (Entra AccountEnabled = true, or AD Enabled = true),
   - no longer exists (AD for hybrid, Entra for the others),
   - is an Autopilot (ZTDID) device and is not flagged Retired.

 Safety:
   - Supports -WhatIf. Live runs require typing DELETE exactly, otherwise nothing changes.
   - Every action is written to a CSV log as it happens. The log doubles as the undo reference
     (name, join type, IDs, AD distinguished name, AD GUID/SID, timestamp, result).
   - Not covered: ConfigMgr and Intune records for these devices. Remove those separately if needed.

.PARAMETER ApprovalFile
 The approval workbook, for example Approval-StaleDevices-yyyy-MM-dd.xlsx.
.PARAMETER DisableLog
 Optional. Live Disable-Log-*.xlsx file(s) from the disable run. Restricts deletion to devices it disabled.
.PARAMETER ReEnableLog
 Optional. Disable-Log-*-ReEnable.xlsx file(s). Devices re-enabled there are excluded.
.PARAMETER ReportDate
 Optional. Defaults to the "Report date" on the workbook's Instructions sheet, then the date in the file name.
.PARAMETER MonthsStale
 Stale window in months (default 6, same as the report).
.PARAMETER OutputFolder
 Log folder (default C:\Reports\StaleDevices).
.PARAMETER EarliestLiveDate
 Optional deadline guard. Live runs are refused before this date; set it to the day after
 your re-enable deadline for the current cycle. -WhatIf is always allowed.

.EXAMPLE
 .\Delete-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-yyyy-MM-dd.xlsx" -DisableLog "C:\Reports\StaleDevices\Disable-Log-yyyy-MM-dd-HHmm-Live.xlsx" -WhatIf
.EXAMPLE
 .\Delete-StaleDevices.ps1 -ApprovalFile "...xlsx" -DisableLog "...-Live.xlsx" -ReEnableLog "...-ReEnable.xlsx"

 Requires: Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.DeviceManagement.Enrollment,
           ImportExcel, RSAT ActiveDirectory
 Roles: Cloud Device Administrator (Entra), Autopilot/Intune device admin (only for Retired rows),
        and rights to delete computer objects in AD
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$ApprovalFile,
    [string[]]$DisableLog,
    [string[]]$ReEnableLog,
    [datetime]$ReportDate,
    [int]$MonthsStale = 6,
    [string]$OutputFolder = "C:\Reports\StaleDevices",
    [Nullable[datetime]]$EarliestLiveDate
)

# ================= Setup =================
$ErrorActionPreference = 'Stop'
$Now      = Get-Date
$Mode     = if ($WhatIfPreference) { 'WhatIf' } else { 'Live' }
$EarliestLive = $EarliestLiveDate              # day after your re-enable deadline

# Runtime guard: no live deletions before the deadline has passed
if ($Mode -eq 'Live' -and $EarliestLive -and $Now -lt $EarliestLive) {
    throw ("Live run refused: live deletion is not allowed before {0}. Use -WhatIf to preview." -f $EarliestLive.ToString('MMMM d, yyyy'))
}
if ($Mode -eq 'Live' -and -not $EarliestLive) {
    Write-Warning "No -EarliestLiveDate supplied. Make sure the re-enable grace period has passed before deleting."
}

Import-Module Microsoft.Graph.Identity.DirectoryManagement
Import-Module Microsoft.Graph.DeviceManagement.Enrollment
Import-Module ImportExcel
$HasAD = [bool](Get-Module -ListAvailable -Name ActiveDirectory)
if ($HasAD) { Import-Module ActiveDirectory } else { Write-Warning "ActiveDirectory module not found - hybrid devices will be skipped." }

if (-not (Test-Path $OutputFolder)) { New-Item -Path $OutputFolder -ItemType Directory | Out-Null }
$logFile  = Join-Path $OutputFolder ("Delete-Log-{0}-{1}.csv" -f $Now.ToString('yyyyMMdd-HHmm'), $Mode)
$outcomes = [System.Collections.Generic.List[object]]::new()   # one final outcome per device (for the summary)
$curr     = $null                                              # the row being processed

# Appends one row to the CSV log straight away, so a crash never loses the trail
function Write-Log($row, $joinType, $adDn, $action, $result, $reason, $detail) {
    $o = [PSCustomObject]@{
        DeviceName          = $row.DisplayName
        JoinType            = $joinType
        ObjectId            = $row.ObjectId
        DeviceId            = $row.DeviceId
        ADDistinguishedName = $adDn
        Timestamp           = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        Mode                = $Mode
        Action              = $action
        Result              = $result
        Reason              = $reason
        Detail              = $detail
        Sheet               = $row.Sheet
    }
    $o | Export-Csv -Path $logFile -Append -Encoding UTF8 -WhatIf:$false
}

# Records the final outcome of a device for the end-of-run summary
function Set-Outcome($result, $reason) {
    $outcomes.Add([PSCustomObject]@{ Result = $result; Reason = $reason })
}

# Logs a skip and records it. Reason is a fixed label so the summary can group by it.
function Skip-Device($row, $joinType, $adDn, $reason, $detail) {
    Write-Log $row $joinType $adDn 'Check' 'Skipped' $reason $detail
    Set-Outcome 'Skipped' $reason
}

function Get-JoinLabel($trust) {
    switch ($trust) { 'ServerAd' {'Hybrid'} 'AzureAd' {'EntraJoined'} 'Workplace' {'EntraRegistered'} default {'Other'} }
}

# ================= Read the approval workbook =================
if (-not (Test-Path $ApprovalFile)) { throw "Approval file not found: $ApprovalFile" }

# Report date: parameter, then Instructions sheet, then the date in the file name
$Report = $null
if ($PSBoundParameters.ContainsKey('ReportDate')) { $Report = $ReportDate }
else {
    try {
        $info = Import-Excel -Path $ApprovalFile -WorksheetName 'Instructions'
        $v = ($info | Where-Object { $_.Item -eq 'Report date' } | Select-Object -First 1).Value
        if ($v) { $Report = [datetime]::ParseExact(([string]$v).Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
    } catch { }
    if (-not $Report -and (Split-Path $ApprovalFile -Leaf) -match '(\d{4}-\d{2}-\d{2})') {
        $Report = [datetime]::ParseExact($Matches[1], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    }
    if (-not $Report) { throw "Could not work out the report date. Supply -ReportDate yyyy-MM-dd." }
}
$StaleThreshold = $Report.AddMonths(-$MonthsStale)   # anything with activity on or after this was not stale at report time

$sheets = (Get-ExcelSheetInfo -Path $ApprovalFile).Name | Where-Object { $_ -ne 'Instructions' }
$candidates = [System.Collections.Generic.List[object]]::new()
$notMarked  = 0
foreach ($s in $sheets) {
    foreach ($r in @(Import-Excel -Path $ApprovalFile -WorksheetName $s)) {
        $r | Add-Member -NotePropertyName Sheet -NotePropertyValue $s -Force
        $hasDelete = $r.PSObject.Properties.Name -contains 'Delete'
        $flag = if ($hasDelete) { [string]$r.Delete } else { [string]$r.Approve }
        if ($flag.Trim() -eq 'Yes') { $candidates.Add($r) } else { $notMarked++ }
    }
}
# One entry per Entra object, even if it appears on more than one sheet
$rows = @($candidates | Group-Object { if ($_.ObjectId) { [string]$_.ObjectId } else { [string]$_.DisplayName } } | ForEach-Object { $_.Group[0] })

# Disable run: keep only devices it actually disabled (optional but recommended)
$notDisabled = 0
if ($DisableLog) {
    $disabled = @()
    foreach ($f in $DisableLog) {
        if (-not (Test-Path $f)) { throw "Disable log not found: $f" }
        $disabled += Import-Excel -Path $f -WorksheetName 'Log' | Where-Object { $_.Result -eq 'Done' -and $_.Action -like 'Disable*' }
    }
    $disabledKeys = @($disabled | ForEach-Object { [string]$_.ObjectId; [string]$_.DeviceId } | Where-Object { $_ })
    $keep = @($rows | Where-Object { $disabledKeys -contains [string]$_.ObjectId -or $disabledKeys -contains [string]$_.DeviceId })
    $notDisabled = $rows.Count - $keep.Count
    $rows = $keep
} else {
    Write-Warning "No -DisableLog supplied. Relying on the live 'still disabled' check for each device."
}

# Re-enable log(s): drop anything that was re-enabled
$reEnabled = 0
if ($ReEnableLog) {
    $enabledRows = @()
    foreach ($f in $ReEnableLog) {
        if (-not (Test-Path $f)) { throw "Re-enable log not found: $f" }
        $enabledRows += Import-Excel -Path $f -WorksheetName 'Log' | Where-Object { $_.Result -eq 'Done' -and $_.Action -like 'Enable*' }
    }
    $enabledKeys = @($enabledRows | ForEach-Object { [string]$_.ObjectId; [string]$_.DeviceId } | Where-Object { $_ })
    $keep = @($rows | Where-Object { -not ($enabledKeys -contains [string]$_.ObjectId -or $enabledKeys -contains [string]$_.DeviceId) })
    $reEnabled = $rows.Count - $keep.Count
    $rows = $keep
}

Write-Host "Approval file : $ApprovalFile"
Write-Host "Report date   : $($Report.ToString('yyyy-MM-dd'))   Stale window starts before: $($StaleThreshold.ToString('yyyy-MM-dd'))"
Write-Host "Marked for deletion: $($candidates.Count)   Not marked: $notMarked   Not disabled by the disable run: $notDisabled   Re-enabled (excluded): $reEnabled"
Write-Host "To process    : $($rows.Count)   Mode: $Mode`n"
if (-not $rows.Count) { Write-Host "Nothing to do."; return }

# ================= Confirmation =================
if ($Mode -eq 'Live') {
    $confirm = Read-Host "Type DELETE to permanently delete up to $($rows.Count) devices"
    if ($confirm -cne 'DELETE') { Write-Host "Cancelled. No changes made."; return }
}

Connect-MgGraph -Scopes "Device.ReadWrite.All","DeviceManagementServiceConfig.ReadWrite.All" -UseDeviceCode -NoWelcome

$apAll = $null   # Autopilot identities, loaded only if a Retired row needs them

# ================= Process =================
foreach ($row in $rows) {
    $join = Get-JoinLabel $row.TrustType
    $adDn = $null
    try {
        if (-not $row.ObjectId) { Skip-Device $row $join $null 'Missing ObjectId in workbook' ''; continue }

        # ---- Re-check Entra state ----
        $dev = $null
        try {
            $dev = Get-MgDevice -DeviceId $row.ObjectId -Property Id,DeviceId,DisplayName,AccountEnabled,ApproximateLastSignInDateTime,TrustType,PhysicalIds -ErrorAction Stop
        } catch {
            if ($_.Exception.Message -match 'NotFound|does not exist|not found') { $dev = $null } else { throw }
        }

        $isHybrid = ($row.TrustType -eq 'ServerAd')
        if (-not $dev -and -not $isHybrid) { Skip-Device $row $join $null 'No longer exists' 'Not found in Entra'; continue }

        $entraNote = ''
        if ($dev) {
            if ($row.TrustType -and $dev.TrustType -and $dev.TrustType -ne $row.TrustType) {
                Skip-Device $row $join $null 'Join type changed since report' "Now $($dev.TrustType)"; continue
            }
            $last = $dev.ApproximateLastSignInDateTime
            if ($last -and $last -gt $Report) { Skip-Device $row $join $null 'Signed in since report' "Last sign-in $last"; continue }
            if ($last -and $last -ge $StaleThreshold) { Skip-Device $row $join $null 'Active within stale window' "Last sign-in $last"; continue }
        } else {
            $entraNote = 'Entra object not found (AD checks only). '
        }

        # ---- Autopilot (ZTDID) handling ----
        $ztdid = $null
        if ($dev) {
            $z = $dev.PhysicalIds | Where-Object { $_ -match '^\[ZTDID\]:' } | Select-Object -First 1
            if ($z) { $ztdid = ($z -replace '^\[ZTDID\]:','').Trim() }
        }
        $retired = (([string]$row.Retired).Trim() -eq 'Yes')
        if ($ztdid -and -not $retired) {
            Skip-Device $row $join $null 'Autopilot device (not flagged Retired)' 'Set Retired = Yes on the row only if the hardware is retired'; continue
        }

        # ---- Hybrid joined: delete the AD computer object ----
        if ($isHybrid) {
            if (-not $HasAD) { Skip-Device $row $join $null 'No AD module' ''; continue }
            $name = [string]$row.DisplayName
            $found = @(Get-ADComputer -Filter { Name -eq $name } -Properties Enabled,lastLogonTimestamp,DistinguishedName,Description)
            if ($found.Count -eq 0) { Skip-Device $row $join $null 'No longer exists' 'Not found in AD'; continue }
            if ($found.Count -gt 1) { Skip-Device $row $join $null 'More than one AD match' "$($found.Count) objects named like this"; continue }
            $c = $found[0]
            $adDn = $c.DistinguishedName
            if ($c.Enabled) { Skip-Device $row $join $adDn 'Re-enabled' 'AD computer is enabled'; continue }
            $adLast = if ($c.lastLogonTimestamp) { [datetime]::FromFileTime($c.lastLogonTimestamp) } else { $null }
            if ($adLast -and $adLast -gt $Report)     { Skip-Device $row $join $adDn 'Signed in since report' "AD logon $adLast"; continue }
            if ($adLast -and $adLast -ge $StaleThreshold) { Skip-Device $row $join $adDn 'Active within stale window' "AD logon $adLast"; continue }

            # Child objects (for example BitLocker recovery items) block Remove-ADComputer
            $kids = @(Get-ADObject -SearchBase $c.DistinguishedName -SearchScope OneLevel -Filter *)
            $undo = "{0}AD GUID {1}; SID {2}; Description '{3}'; Children {4}" -f $entraNote, $c.ObjectGUID, $c.SID, $c.Description, $kids.Count

            # Autopilot first, if the row is flagged Retired
            if ($ztdid) {
                if (-not $WhatIfPreference) {
                    if (-not $apAll) { $apAll = @(Get-MgDeviceManagementWindowsAutopilotDeviceIdentity -All) }
                    $ap = $apAll | Where-Object { $_.Id -eq $ztdid -or ($dev.DeviceId -and $_.AzureActiveDirectoryDeviceId -eq $dev.DeviceId) } | Select-Object -First 1
                    if ($ap) {
                        Remove-MgDeviceManagementWindowsAutopilotDeviceIdentity -WindowsAutopilotDeviceIdentityId $ap.Id -Confirm:$false
                        Write-Log $row $join $adDn 'Remove Autopilot identity' 'Deleted' 'Flagged Retired' "Autopilot ID $($ap.Id); Serial $($ap.SerialNumber); GroupTag $($ap.GroupTag)"
                    } else {
                        Write-Log $row $join $adDn 'Remove Autopilot identity' 'Skipped' 'Autopilot record not found' "ZTDID $ztdid"
                    }
                } else { Write-Log $row $join $adDn 'Remove Autopilot identity' 'WhatIf' 'Flagged Retired' "ZTDID $ztdid" }
            }

            if (-not $WhatIfPreference) {
                if ($kids.Count -gt 0) {
                    Remove-ADObject -Identity $c.DistinguishedName -Recursive -Confirm:$false
                    $kidInfo = ($kids | ForEach-Object { $_.ObjectClass }) -join ','
                    Write-Log $row $join $adDn 'Delete AD computer (recursive)' 'Deleted' 'Still disabled' "$undo [$kidInfo]"
                } else {
                    Remove-ADComputer -Identity $c.DistinguishedName -Confirm:$false
                    Write-Log $row $join $adDn 'Delete AD computer' 'Deleted' 'Still disabled' $undo
                }
                Set-Outcome 'Deleted' ''
            } else {
                Write-Log $row $join $adDn 'Delete AD computer' 'WhatIf' 'Still disabled' $undo
                Set-Outcome 'WhatIf' ''
            }
            continue
        }

        # ---- Entra joined / registered / Other: delete in Entra ----
        if ($dev.AccountEnabled) { Skip-Device $row $join $null 'Re-enabled' 'Entra device is enabled'; continue }
        $undo = "Entra DeviceId $($dev.DeviceId); TrustType '$($dev.TrustType)'; Last sign-in $($dev.ApproximateLastSignInDateTime)"

        if ($ztdid) {
            if (-not $WhatIfPreference) {
                if (-not $apAll) { $apAll = @(Get-MgDeviceManagementWindowsAutopilotDeviceIdentity -All) }
                $ap = $apAll | Where-Object { $_.Id -eq $ztdid -or ($dev.DeviceId -and $_.AzureActiveDirectoryDeviceId -eq $dev.DeviceId) } | Select-Object -First 1
                if ($ap) {
                    Remove-MgDeviceManagementWindowsAutopilotDeviceIdentity -WindowsAutopilotDeviceIdentityId $ap.Id -Confirm:$false
                    Write-Log $row $join $null 'Remove Autopilot identity' 'Deleted' 'Flagged Retired' "Autopilot ID $($ap.Id); Serial $($ap.SerialNumber); GroupTag $($ap.GroupTag)"
                } else {
                    Write-Log $row $join $null 'Remove Autopilot identity' 'Skipped' 'Autopilot record not found' "ZTDID $ztdid"
                }
            } else { Write-Log $row $join $null 'Remove Autopilot identity' 'WhatIf' 'Flagged Retired' "ZTDID $ztdid" }
        }

        if (-not $WhatIfPreference) {
            Remove-MgDevice -DeviceId $row.ObjectId -Confirm:$false
            Write-Log $row $join $null 'Delete Entra device' 'Deleted' 'Still disabled' $undo
            Set-Outcome 'Deleted' ''
        } else {
            Write-Log $row $join $null 'Delete Entra device' 'WhatIf' 'Still disabled' $undo
            Set-Outcome 'WhatIf' ''
        }
    }
    catch {
        Write-Log $row $join $adDn 'Delete' 'Failed' 'Error' $_.Exception.Message
        Set-Outcome 'Failed' $_.Exception.Message
    }
}

# ================= Summary =================
Write-Host "`n===== Summary ($Mode) ====="
$deleted = @($outcomes | Where-Object Result -eq 'Deleted').Count
$whatif  = @($outcomes | Where-Object Result -eq 'WhatIf').Count
$failed  = @($outcomes | Where-Object Result -eq 'Failed').Count
$skipped = @($outcomes | Where-Object Result -eq 'Skipped')
Write-Host ("Deleted : {0}" -f $deleted)
Write-Host ("WhatIf  : {0}" -f $whatif)
Write-Host ("Failed  : {0}" -f $failed)
Write-Host ("Skipped : {0}" -f $skipped.Count)
$skipped | Group-Object Reason | Sort-Object Count -Descending | ForEach-Object { Write-Host ("    {0,-45} {1}" -f $_.Name, $_.Count) }
$xlsxFile = [IO.Path]::ChangeExtension($logFile, '.xlsx')
if (Test-Path $logFile) {
    $logRows = Import-Csv $logFile
    $sum = $outcomes | Group-Object Result, Reason | ForEach-Object {
        [PSCustomObject]@{ Result = $_.Group[0].Result; Reason = $_.Group[0].Reason; Count = $_.Count }
    } | Sort-Object Result, Reason
    $sum     | Export-Excel -Path $xlsxFile -WorksheetName 'Summary' -TableName 'Summary' -AutoSize -ClearSheet
    $logRows | Export-Excel -Path $xlsxFile -WorksheetName 'Log'     -TableName 'Log'     -AutoSize -ClearSheet
    Write-Host "Excel: $xlsxFile"
}
Write-Host "Log: $logFile"
if ($Mode -eq 'Live') { Write-Host "Hybrid devices: the Entra objects are removed by the next Entra Connect sync. Remove any ConfigMgr or Intune records separately." }

Disconnect-MgGraph | Out-Null
