<#
.SYNOPSIS
 Disable Stale Devices (CHANGES DEVICES - run with -WhatIf first)

.DESCRIPTION
 Reads the approval workbook and disables ONLY rows where Approve = Yes.
   - Hybrid joined (ServerAd): disables the computer in AD (Entra follows on next sync)
   - Entra joined / registered / Other: disables the device in Entra
 Before each change it re-checks the device; anything active again since the report is skipped.
 Every action is logged to Excel (the log is also the re-enable list).
 Nothing is deleted.

.PARAMETER ApprovalFile
 The approval workbook, for example Approval-StaleDevices-yyyy-MM-dd.xlsx.
.PARAMETER ReEnableLog
 Live Disable-Log-yyyy-MM-dd-HHmm-Live.xlsx file from a disable run. Re-enables devices that run disabled.
.PARAMETER MonthsStale
 Stale window in months (default 6, same as the report). Used when re-checking last sign-in.
.PARAMETER OutputFolder
 Log folder (default C:\Reports\StaleDevices).

.EXAMPLE
 .\Disable-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-yyyy-MM-dd.xlsx" -WhatIf
.EXAMPLE
 .\Disable-StaleDevices.ps1 -ApprovalFile "C:\Reports\StaleDevices\Approval-StaleDevices-yyyy-MM-dd.xlsx"
.EXAMPLE
 .\Disable-StaleDevices.ps1 -ReEnableLog "C:\Reports\StaleDevices\Disable-Log-yyyy-MM-dd-HHmm-Live.xlsx"

 Requires: Microsoft.Graph.Identity.DirectoryManagement, ImportExcel, RSAT ActiveDirectory
 Roles: Cloud Device Administrator (Entra) and rights to disable computer objects in AD
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Disable')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Disable')][string]$ApprovalFile,
    [Parameter(Mandatory, ParameterSetName = 'ReEnable')][string]$ReEnableLog,
    [int]$MonthsStale = 6,
    [string]$OutputFolder = "C:\Reports\StaleDevices"
)

# ================= Setup =================
$ErrorActionPreference = 'Stop'
$Cutoff = (Get-Date).AddMonths(-$MonthsStale)
$Now    = Get-Date
$Mode   = if ($WhatIfPreference) { 'WhatIf' } else { 'Live' }

Import-Module Microsoft.Graph.Identity.DirectoryManagement
Import-Module ImportExcel
$HasAD = [bool](Get-Module -ListAvailable -Name ActiveDirectory)
if ($HasAD) { Import-Module ActiveDirectory } else { Write-Warning "ActiveDirectory module not found - hybrid devices will be skipped." }

if (-not (Test-Path $OutputFolder)) { New-Item -Path $OutputFolder -ItemType Directory | Out-Null }
$logFile = Join-Path $OutputFolder ("Disable-Log-{0}-{1}{2}.xlsx" -f $Now.ToString('yyyy-MM-dd-HHmm'), $Mode, $(if ($PSCmdlet.ParameterSetName -eq 'ReEnable') { '-ReEnable' }))
$log = [System.Collections.Generic.List[object]]::new()

function Write-Log($row, $target, $action, $result, $detail) {
    $log.Add([PSCustomObject]@{
        Time        = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
        Mode        = $Mode
        Sheet       = $row.Sheet
        DisplayName = $row.DisplayName
        DeviceId    = $row.DeviceId
        ObjectId    = $row.ObjectId
        TrustType   = $row.TrustType
        Target      = $target
        Action      = $action
        Result      = $result
        Detail      = $detail
        ReviewedBy  = $row.ReviewedBy
        Comments    = $row.Comments
    })
    $color = switch -Wildcard ($result) { 'Done' {'Green'} 'WhatIf' {'Cyan'} 'Skipped*' {'Yellow'} default {'Red'} }
    Write-Host ("[{0}] {1} - {2} - {3}" -f $result, $row.DisplayName, $action, $detail) -ForegroundColor $color
}

function Save-Log {
    if (-not $log.Count) { return }
    if (Test-Path $logFile) { Remove-Item $logFile -Force }
    $pkg = $log | Export-Excel -Path $logFile -WorksheetName 'Log' -TableName 'DisableLog' -AutoSize -FreezeTopRow -PassThru
    $ws  = $pkg.Workbook.Worksheets['Log']
    $rng = "J2:J$($log.Count + 1)"   # J = Result column
    Add-ConditionalFormatting -Worksheet $ws -Range $rng -RuleType Equal       -ConditionValue '"Done"'   -BackgroundColor LightGreen
    Add-ConditionalFormatting -Worksheet $ws -Range $rng -RuleType Equal       -ConditionValue '"WhatIf"' -BackgroundColor LightBlue
    Add-ConditionalFormatting -Worksheet $ws -Range $rng -RuleType BeginsWith  -ConditionValue 'Skipped'  -BackgroundColor LightYellow
    Add-ConditionalFormatting -Worksheet $ws -Range $rng -RuleType Equal       -ConditionValue '"Failed"' -BackgroundColor LightPink
    $sum = $log | Group-Object Result | Select-Object @{n='Result';e={$_.Name}}, Count
    Close-ExcelPackage $pkg
    $sum | Export-Excel -Path $logFile -WorksheetName 'Summary' -TableName 'Summary' -AutoSize -MoveToStart
}

Connect-MgGraph -Scopes "Device.ReadWrite.All" -NoWelcome

# ================= Re-enable mode (undo) =================
if ($PSCmdlet.ParameterSetName -eq 'ReEnable') {
    $rows = Import-Excel -Path $ReEnableLog -WorksheetName 'Log' | Where-Object { $_.Result -eq 'Done' -and $_.Action -like 'Disable*' }
    foreach ($r in $rows) {
        try {
            if ($r.Target -eq 'AD') {
                if ($PSCmdlet.ShouldProcess($r.DisplayName, 'Enable AD computer')) {
                    Enable-ADAccount -Identity (Get-ADComputer -Identity $r.DisplayName)
                    Write-Log $r 'AD' 'Enable AD computer' 'Done' ''
                } else { Write-Log $r 'AD' 'Enable AD computer' 'WhatIf' '' }
            } else {
                if ($PSCmdlet.ShouldProcess($r.DisplayName, 'Enable Entra device')) {
                    Update-MgDevice -DeviceId $r.ObjectId -AccountEnabled:$true
                    Write-Log $r 'Entra' 'Enable Entra device' 'Done' ''
                } else { Write-Log $r 'Entra' 'Enable Entra device' 'WhatIf' '' }
            }
        } catch { Write-Log $r $r.Target 'Enable' 'Failed' $_.Exception.Message }
    }
    Save-Log
    Disconnect-MgGraph | Out-Null
    Write-Host "`nRe-enable complete. Log: $logFile"
    return
}

# ================= Read approved rows =================
if (-not (Test-Path $ApprovalFile)) { throw "Approval file not found: $ApprovalFile" }
$sheets = (Get-ExcelSheetInfo -Path $ApprovalFile).Name | Where-Object { $_ -ne 'Instructions' }

$approved = foreach ($s in $sheets) {
    Import-Excel -Path $ApprovalFile -WorksheetName $s |
        Where-Object { ([string]$_.Approve).Trim() -eq 'Yes' } |
        ForEach-Object { $_ | Add-Member -NotePropertyName Sheet -NotePropertyValue $s -PassThru }
}
$approved = @($approved)
$noCount  = @(foreach ($s in $sheets) { Import-Excel -Path $ApprovalFile -WorksheetName $s | Where-Object { ([string]$_.Approve).Trim() -ne 'Yes' } }).Count

Write-Host "Approval file: $ApprovalFile"
Write-Host "Approved (Yes): $($approved.Count)   Not approved: $noCount   Mode: $Mode`n"
if (-not $approved.Count) { Write-Host "Nothing to do."; Disconnect-MgGraph | Out-Null; return }

if ($Mode -eq 'Live') {
    $confirm = Read-Host "Type DISABLE to disable $($approved.Count) devices"
    if ($confirm -cne 'DISABLE') { Write-Host "Cancelled. No changes made."; Disconnect-MgGraph | Out-Null; return }
}

# ================= Process =================
foreach ($row in $approved) {
    try {
        # Re-check current Entra state
        $dev = Get-MgDevice -DeviceId $row.ObjectId -Property Id,DisplayName,AccountEnabled,ApproximateLastSignInDateTime,TrustType -ErrorAction SilentlyContinue
        if (-not $dev) { Write-Log $row '-' 'Check' 'Skipped - not found in Entra' 'Already removed?'; continue }
        if ($dev.ApproximateLastSignInDateTime -and $dev.ApproximateLastSignInDateTime -ge $Cutoff) {
            Write-Log $row '-' 'Check' 'Skipped - active again' "Last sign-in $($dev.ApproximateLastSignInDateTime)"; continue
        }

        if ($row.TrustType -eq 'ServerAd') {
            # Hybrid: disable at the source (AD)
            if (-not $HasAD) { Write-Log $row 'AD' 'Disable AD computer' 'Skipped - no AD module' ''; continue }
            $c = Get-ADComputer -Identity $row.DisplayName -Properties Enabled,lastLogonTimestamp,Description -ErrorAction SilentlyContinue
            if (-not $c) { Write-Log $row 'AD' 'Disable AD computer' 'Skipped - not in AD' 'Should clear from Entra on sync'; continue }
            $adLast = if ($c.lastLogonTimestamp) { [datetime]::FromFileTime($c.lastLogonTimestamp) } else { $null }
            if ($adLast -and $adLast -ge $Cutoff) { Write-Log $row 'AD' 'Disable AD computer' 'Skipped - active again' "AD logon $adLast"; continue }
            if (-not $c.Enabled) { Write-Log $row 'AD' 'Disable AD computer' 'Skipped - already disabled' ''; continue }

            if ($PSCmdlet.ShouldProcess($row.DisplayName, 'Disable AD computer')) {
                Disable-ADAccount -Identity $c
                Set-ADComputer -Identity $c -Description ("Disabled by stale cleanup {0}. Prev: {1}" -f $Now.ToString('yyyy-MM-dd'), $c.Description)
                Write-Log $row 'AD' 'Disable AD computer' 'Done' ''
            } else { Write-Log $row 'AD' 'Disable AD computer' 'WhatIf' '' }
        }
        else {
            # Entra joined / registered / Other: disable in Entra
            if (-not $dev.AccountEnabled) { Write-Log $row 'Entra' 'Disable Entra device' 'Skipped - already disabled' ''; continue }
            if ($PSCmdlet.ShouldProcess($row.DisplayName, 'Disable Entra device')) {
                Update-MgDevice -DeviceId $row.ObjectId -AccountEnabled:$false
                Write-Log $row 'Entra' 'Disable Entra device' 'Done' ''
            } else { Write-Log $row 'Entra' 'Disable Entra device' 'WhatIf' '' }
        }
    }
    catch { Write-Log $row '-' 'Disable' 'Failed' $_.Exception.Message }
}

# ================= Summary =================
Save-Log
Write-Host "`n===== Summary ($Mode) ====="
$log | Group-Object Result | Select-Object @{n='Result';e={$_.Name}}, Count | Format-Table -AutoSize
Write-Host "Log: $logFile"
if ($Mode -eq 'Live') { Write-Host "Hold period starts today. Re-enable with: -ReEnableLog `"$logFile`"" }

Disconnect-MgGraph | Out-Null
