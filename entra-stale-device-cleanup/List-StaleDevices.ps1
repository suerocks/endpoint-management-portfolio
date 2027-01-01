<#
.SYNOPSIS
 Stale Device Report (READ ONLY - no changes, no deletions)

.DESCRIPTION
 Lists Entra devices with no sign-in activity for the stale window (default 6 months)
 and cross-checks Intune last sync, AD last logon (hybrid), and Autopilot last contact
 (matched by ZTDID, then Entra device ID, then serial number). Each device is labelled
 Keep, Review, or Candidate.

 Steps:
   1. Stale Entra devices
   2. AD cross-check (hybrid)
   3. Intune cross-check (all stale)
   4. Autopilot check (ZTDID, Device ID or serial match)
   5. "Other" breakdown
   6. Approval workbook (Yes/No)

 Output: Excel per join type, Autopilot Excel, approval workbook, and PDF summary.
 Safe to re-run: existing output files for the same date are replaced.

.PARAMETER MonthsStale
 Stale window in months (default 6).

.PARAMETER OutputFolder
 Folder for the Excel workbooks and PDF summary (default C:\Reports\StaleDevices).

.EXAMPLE
 .\List-StaleDevices.ps1 -MonthsStale 6 -OutputFolder "C:\Reports\StaleDevices"

 Requires: Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.DeviceManagement,
           Microsoft.Graph.DeviceManagement.Enrollment, ImportExcel, RSAT ActiveDirectory,
           Microsoft Edge (PDF)
#>
[CmdletBinding()]
param(
    [int]$MonthsStale = 6,
    [string]$OutputFolder = "C:\Reports\StaleDevices"
)

# ================= Settings =================
$Cutoff       = (Get-Date).AddMonths(-$MonthsStale)
$Stamp        = Get-Date -Format "yyyy-MM-dd"
$EmptyGuid    = '00000000-0000-0000-0000-000000000000'

# ================= Modules =================
$mods = 'Microsoft.Graph.Identity.DirectoryManagement','Microsoft.Graph.DeviceManagement',
        'Microsoft.Graph.DeviceManagement.Enrollment','ImportExcel'
$missing = @($mods | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
if ($missing.Count) {
    $names = $missing -join ', '
    throw "Missing required module(s): $names. Install with: Install-Module $names -Scope CurrentUser"
}
foreach ($m in $mods) { Import-Module $m }
$HasAD = [bool](Get-Module -ListAvailable -Name ActiveDirectory)
if ($HasAD) { Import-Module ActiveDirectory } else { Write-Warning "ActiveDirectory module not found - AD check skipped." }

if (-not (Test-Path $OutputFolder)) { New-Item -Path $OutputFolder -ItemType Directory | Out-Null }

# ================= Helpers =================
function Get-Days($date) { if ($date) { [int]((Get-Date) - [datetime]$date).TotalDays } else { 'Never' } }

function Reset-OutputFile($path) {
    if (Test-Path $path) {
        try { Remove-Item -Path $path -Force -ErrorAction Stop }
        catch { throw "Cannot replace '$path'. Close it in Excel (and let OneDrive finish syncing), then run again." }
    }
}

function Get-ZtdId($device) {
    $z = $device.PhysicalIds | Where-Object { $_ -match '^\[ZTDID\]:' } | Select-Object -First 1
    if ($z) { ($z -replace '^\[ZTDID\]:','').Trim() } else { $null }
}

# Finds the Autopilot record for an Entra device: 1) ZTDID  2) Entra Device ID  3) Intune serial number
function Find-Autopilot($device, $intuneRec) {
    $z = Get-ZtdId $device
    if ($z -and $apById.ContainsKey($z))                 { return @{ Rec = $apById[$z]; By = 'ZTDID' } }
    if ($apByEntra.ContainsKey([string]$device.DeviceId)) { return @{ Rec = $apByEntra[[string]$device.DeviceId]; By = 'DeviceId' } }
    if ($intuneRec -and $intuneRec.SerialNumber) {
        $s = $intuneRec.SerialNumber.Trim().ToUpper()
        if ($apBySerial.ContainsKey($s))                  { return @{ Rec = $apBySerial[$s]; By = 'Serial' } }
    }
    return $null
}

# ================= Connect =================
Connect-MgGraph -Scopes "Device.Read.All","DeviceManagementManagedDevices.Read.All",
                        "DeviceManagementServiceConfig.Read.All" -NoWelcome

# ================= STEP 1: Stale Entra devices =================
Write-Host "Step 1: Retrieving Entra devices..."
$allDevices = Get-MgDevice -All -Property Id,DeviceId,DisplayName,TrustType,OperatingSystem,OperatingSystemVersion,
    AccountEnabled,ApproximateLastSignInDateTime,RegistrationDateTime,ManagementType,ProfileType,PhysicalIds,IsManaged
$staleRaw = @($allDevices | Where-Object {
    -not $_.ApproximateLastSignInDateTime -or $_.ApproximateLastSignInDateTime -lt $Cutoff })
Write-Host "  Total devices: $($allDevices.Count)  Stale: $($staleRaw.Count)"

# ================= STEP 3 data: Intune =================
Write-Host "Step 3: Retrieving Intune devices..."
$intune = @{}
foreach ($i in @(Get-MgDeviceManagementManagedDevice -All -Property Id,AzureAdDeviceId,DeviceName,LastSyncDateTime,SerialNumber)) {
    if ($i.AzureAdDeviceId -and $i.AzureAdDeviceId -ne $EmptyGuid) { $intune[$i.AzureAdDeviceId] = $i }
}
Write-Host "  Intune devices: $($intune.Count)"

# ================= STEP 4 data: Autopilot =================
Write-Host "Step 4: Retrieving Autopilot records..."
$apById = @{}; $apByEntra = @{}; $apBySerial = @{}
foreach ($a in @(Get-MgDeviceManagementWindowsAutopilotDeviceIdentity -All)) {
    $apById[$a.Id] = $a
    if ($a.AzureActiveDirectoryDeviceId -and $a.AzureActiveDirectoryDeviceId -ne $EmptyGuid) { $apByEntra[$a.AzureActiveDirectoryDeviceId] = $a }
    if ($a.SerialNumber) { $apBySerial[$a.SerialNumber.Trim().ToUpper()] = $a }
}
Write-Host "  Autopilot records: $($apById.Count)"

# ================= Cross-check loop (Steps 2-4) =================
Write-Host "Cross-checking stale devices against Intune, AD and Autopilot..."
$results = foreach ($d in $staleRaw) {
    $isAP = [bool](Get-ZtdId $d)
    $it   = $intune[[string]$d.DeviceId]

    $m    = Find-Autopilot $d $it
    $ap   = if ($m) { $m.Rec } else { $null }
    $apBy = if ($m) { $m.By }  else { $null }
    $apIntune = [bool]($ap -and $ap.ManagedDeviceId -and $ap.ManagedDeviceId -ne $EmptyGuid)

    # AD check (hybrid only)
    $adFound = $null; $adEnabled = $null; $adLast = $null; $adOU = $null
    if ($d.TrustType -eq 'ServerAd' -and $HasAD) {
        try {
            $c = Get-ADComputer -Identity $d.DisplayName -Properties lastLogonTimestamp,Enabled,DistinguishedName -ErrorAction Stop
            $adFound   = $true
            $adEnabled = $c.Enabled
            if ($c.lastLogonTimestamp) { $adLast = [datetime]::FromFileTime($c.lastLogonTimestamp) }
            $adOU      = ($c.DistinguishedName -split ',', 2)[1]
        } catch { $adFound = $false }
    }

    $active = @()
    if ($it -and $it.LastSyncDateTime -ge $Cutoff)      { $active += 'Intune' }
    if ($adLast -and $adLast -ge $Cutoff)               { $active += 'AD' }
    if ($ap -and $ap.LastContactedDateTime -ge $Cutoff) { $active += 'Autopilot' }
    if ($apIntune)                                      { $active += 'Autopilot-Intune' }

    $rec = if ($isAP -and -not $ap)    { 'Review - ZTDID but no Autopilot record' }
           elseif ($isAP -and $active) { 'Keep - Autopilot hardware active' }
           elseif ($isAP)              { 'Review - Autopilot hardware may be retired' }
           elseif ($active)            { "Keep - active in $($active -join ', ')" }
           elseif ($d.TrustType -eq 'ServerAd' -and $adFound -eq $false) { 'Candidate - not in AD (should clear on sync)' }
           else                        { 'Candidate' }

    [PSCustomObject]@{
        DisplayName        = $d.DisplayName
        DeviceId           = $d.DeviceId
        ObjectId           = $d.Id
        TrustType          = $d.TrustType
        OS                 = $d.OperatingSystem
        OSVersion          = $d.OperatingSystemVersion
        EntraEnabled       = $d.AccountEnabled
        EntraLastActivity  = $d.ApproximateLastSignInDateTime
        EntraDaysInactive  = Get-Days $d.ApproximateLastSignInDateTime
        Registered         = $d.RegistrationDateTime
        MDM                = $d.ManagementType
        ProfileType        = $d.ProfileType
        AutopilotObject    = $isAP
        AutopilotMatchedBy = $apBy
        AutopilotSerial    = if ($ap) { $ap.SerialNumber } else { $null }
        AutopilotLastSeen  = if ($ap) { $ap.LastContactedDateTime } else { $null }
        AutopilotInIntune  = $apIntune
        InIntune           = [bool]$it
        IntuneLastSync     = if ($it) { $it.LastSyncDateTime } else { $null }
        IntuneDaysInactive = if ($it) { Get-Days $it.LastSyncDateTime } else { $null }
        InAD               = $adFound
        ADEnabled          = $adEnabled
        ADLastLogon        = $adLast
        ADDaysInactive     = if ($adLast) { Get-Days $adLast } else { $null }
        ADOU               = $adOU
        Recommendation     = $rec
    }
}
$results = @($results)

# ================= Export by join type =================
$groups = [ordered]@{
    'EntraHybridJoined' = @($results | Where-Object TrustType -eq 'ServerAd')
    'EntraJoined'       = @($results | Where-Object TrustType -eq 'AzureAd')
    'EntraRegistered'   = @($results | Where-Object TrustType -eq 'Workplace')
    'Other'             = @($results | Where-Object { $_.TrustType -notin 'ServerAd','AzureAd','Workplace' })
}
foreach ($name in $groups.Keys) {
    $file = Join-Path $OutputFolder "$name-Stale-$Stamp.xlsx"
    Reset-OutputFile $file
    if ($groups[$name].Count) {
        $groups[$name] | Sort-Object Recommendation, DisplayName |
            Export-Excel -Path $file -WorksheetName $name -TableName $name -AutoSize -FreezeTopRow
    }
}

# ================= STEP 4: Autopilot export =================
$apRows = foreach ($r in ($results | Where-Object AutopilotObject)) {
    $a = if ($r.AutopilotSerial -or $r.AutopilotMatchedBy) {
        $src = $staleRaw | Where-Object DeviceId -eq $r.DeviceId | Select-Object -First 1
        (Find-Autopilot $src $intune[[string]$r.DeviceId]).Rec
    } else { $null }
    $status = if (-not $a) { 'Orphaned - no Autopilot record' }
              elseif ($a.LastContactedDateTime -ge $Cutoff -or $r.AutopilotInIntune) { 'Active' }
              else { 'Possibly retired' }
    [PSCustomObject]@{
        EntraDisplayName = $r.DisplayName
        EntraDeviceId    = $r.DeviceId
        TrustType        = $r.TrustType
        AutopilotRecord  = [bool]$a
        MatchedBy        = $r.AutopilotMatchedBy
        SerialNumber     = if ($a) { $a.SerialNumber } else { $null }
        Model            = if ($a) { $a.Model } else { $null }
        GroupTag         = if ($a) { $a.GroupTag } else { $null }
        EnrollmentState  = if ($a) { $a.EnrollmentState } else { $null }
        LastContacted    = if ($a) { $a.LastContactedDateTime } else { $null }
        DaysSinceContact = if ($a) { Get-Days $a.LastContactedDateTime } else { $null }
        HasIntuneDevice  = $r.AutopilotInIntune
        HardwareStatus   = $status
    }
}
$apRows  = @($apRows)
$apFile  = Join-Path $OutputFolder "Autopilot-Check-$Stamp.xlsx"
Reset-OutputFile $apFile
if ($apRows.Count) {
    $apRows | Sort-Object HardwareStatus, EntraDisplayName |
        Export-Excel -Path $apFile -WorksheetName 'Autopilot' -TableName 'Autopilot' -AutoSize -FreezeTopRow
}

# ================= STEP 5: Other breakdown =================
$otherBreakdown = @($groups['Other'] | Group-Object OS, MDM | Sort-Object Count -Descending |
    Select-Object @{n='OS, MDM';e={$_.Name}}, Count)

# ================= STEP 6: Approval workbook =================
# One sheet per category. Approve defaults to Yes; reviewers change to No where needed.
$approvalFile = Join-Path $OutputFolder "Approval-StaleDevices-$Stamp.xlsx"
Reset-OutputFile $approvalFile

$sheets = [ordered]@{
    'Hybrid-Candidates'    = @($groups['EntraHybridJoined'] | Where-Object Recommendation -like 'Candidate*')
    'Cloud-Candidates'     = @(($groups['EntraJoined'] + $groups['EntraRegistered']) | Where-Object Recommendation -like 'Candidate*')
    'Autopilot-Review'     = @($results | Where-Object Recommendation -like 'Review*')
    'Other-Candidates'     = @($groups['Other'] | Where-Object Recommendation -like 'Candidate*')
}

foreach ($sheet in $sheets.Keys) {
    $rows = $sheets[$sheet]
    if (-not $rows.Count) { continue }
    $default = if ($sheet -eq 'Autopilot-Review') { 'No' } else { 'Yes' }
    $data = $rows | Sort-Object DisplayName | ForEach-Object {
        [PSCustomObject]@{
            Approve           = $default
            ReviewedBy        = ''
            Comments          = ''
            DisplayName       = $_.DisplayName
            DeviceId          = $_.DeviceId
            ObjectId          = $_.ObjectId
            TrustType         = $_.TrustType
            OS                = $_.OS
            EntraDaysInactive = $_.EntraDaysInactive
            IntuneDaysInactive= $_.IntuneDaysInactive
            InAD              = $_.InAD
            ADDaysInactive    = $_.ADDaysInactive
            ADOU              = $_.ADOU
            AutopilotSerial   = $_.AutopilotSerial
            Recommendation    = $_.Recommendation
        }
    }
    $tbl = ($sheet -replace '-','')
    $pkg = $data | Export-Excel -Path $approvalFile -WorksheetName $sheet -TableName $tbl -AutoSize -FreezeTopRow -PassThru
    $ws  = $pkg.Workbook.Worksheets[$sheet]
    $last = $data.Count + 1

    # Yes/No dropdown on Approve (column A)
    $dv = $ws.DataValidations.AddListValidation("A2:A$last")
    $dv.Formula.Values.Add('Yes'); $dv.Formula.Values.Add('No')
    $dv.ShowErrorMessage = $true; $dv.ErrorTitle = 'Invalid value'; $dv.Error = 'Choose Yes or No.'

    # Highlight No rows
    Add-ConditionalFormatting -Worksheet $ws -Range "A2:A$last" -RuleType Equal -ConditionValue '"No"' -BackgroundColor LightPink

    # Lock everything except Approve, ReviewedBy, Comments (A:C); allow filter and sort
    $ws.Cells["A2:C$last"].Style.Locked = $false
    $ws.Column(3).Width = 40
    $ws.Protection.AllowAutoFilter = $true
    $ws.Protection.AllowSort       = $true
    $ws.Protection.IsProtected     = $true
    Close-ExcelPackage $pkg
}

# Instructions sheet
$info = @(
    [PSCustomObject]@{ Item='Report date';  Value=$Stamp }
    [PSCustomObject]@{ Item='Stale cutoff'; Value=$Cutoff.ToString('yyyy-MM-dd') }
    [PSCustomObject]@{ Item='How to review'; Value='Set Approve to No for any device that must stay. Add your name in ReviewedBy and a reason in Comments.' }
    [PSCustomObject]@{ Item='Defaults';     Value='Candidate sheets default to Yes. Autopilot-Review defaults to No (confirm hardware is retired before changing to Yes).' }
    [PSCustomObject]@{ Item='Next step';    Value='Only rows marked Yes will be disabled. Nothing is changed by this workbook.' }
)
foreach ($sheet in $sheets.Keys) { $info += [PSCustomObject]@{ Item="$sheet devices"; Value=$sheets[$sheet].Count } }
$info | Export-Excel -Path $approvalFile -WorksheetName 'Instructions' -AutoSize -MoveToStart
Write-Host "Approval workbook saved: $approvalFile"

# ================= Console summary =================
$summary = foreach ($name in $groups.Keys) {
    $g = $groups[$name]
    [PSCustomObject]@{
        JoinType   = $name
        Stale      = $g.Count
        Autopilot  = @($g | Where-Object AutopilotObject).Count
        Never      = @($g | Where-Object EntraDaysInactive -eq 'Never').Count
        Keep       = @($g | Where-Object Recommendation -like 'Keep*').Count
        Review     = @($g | Where-Object Recommendation -like 'Review*').Count
        Candidates = @($g | Where-Object Recommendation -like 'Candidate*').Count
    }
}
$summary = @($summary)
$apSummary = @($apRows | Group-Object HardwareStatus | Select-Object @{n='Status';e={$_.Name}}, Count)
$matchSummary = @($results | Where-Object AutopilotMatchedBy | Group-Object AutopilotMatchedBy |
    Select-Object @{n='Matched by';e={$_.Name}}, Count)

Write-Host "`nTotal devices: $($allDevices.Count)   Stale: $($staleRaw.Count)   Cutoff: $($Cutoff.ToString('yyyy-MM-dd'))"
$summary      | Format-Table -AutoSize
$apSummary    | Format-Table -AutoSize
$matchSummary | Format-Table -AutoSize
$otherBreakdown | Format-Table -AutoSize

# ================= PDF summary =================
$rows1 = $summary | ForEach-Object { "<tr><td>$($_.JoinType)</td><td>$($_.Stale)</td><td>$($_.Autopilot)</td><td>$($_.Never)</td><td>$($_.Keep)</td><td>$($_.Review)</td><td>$($_.Candidates)</td></tr>" }
$tot = "<tr class='tot'><td>Total</td><td>$(($summary|Measure-Object Stale -Sum).Sum)</td><td>$(($summary|Measure-Object Autopilot -Sum).Sum)</td><td>$(($summary|Measure-Object Never -Sum).Sum)</td><td>$(($summary|Measure-Object Keep -Sum).Sum)</td><td>$(($summary|Measure-Object Review -Sum).Sum)</td><td>$(($summary|Measure-Object Candidates -Sum).Sum)</td></tr>"
$rows2 = $apSummary    | ForEach-Object { "<tr><td>$($_.Status)</td><td>$($_.Count)</td></tr>" }
$rows2b = $matchSummary | ForEach-Object { "<tr><td>$($_.'Matched by')</td><td>$($_.Count)</td></tr>" }
$rows3 = $otherBreakdown | ForEach-Object { "<tr><td>$($_.'OS, MDM')</td><td>$($_.Count)</td></tr>" }

$html = @"
<html><head><meta charset='utf-8'><style>
body{font-family:Segoe UI,Arial;font-size:11pt;margin:30px}
h1{font-size:16pt} h2{font-size:13pt;margin-top:24px}
table{border-collapse:collapse;margin-top:6px} th,td{border:1px solid #999;padding:4px 10px;text-align:left}
th{background:#e8eef7} tr.tot td{font-weight:bold;background:#f3f3f3} .note{font-size:9pt;color:#444;margin-top:20px}
</style></head><body>
<h1>Stale Device Report - $Stamp</h1>
<p>Stale = no Entra activity since $($Cutoff.ToString('yyyy-MM-dd')) ($MonthsStale months).<br>
Total devices: $($allDevices.Count) &nbsp; Stale: $($staleRaw.Count)<br>
Checks: Intune, Autopilot (ZTDID, Device ID, serial), AD$(if(-not $HasAD){' (skipped - module missing)'})</p>

<h2>1-3 Stale devices by join type</h2>
<table><tr><th>Join type</th><th>Stale</th><th>Autopilot</th><th>Never signed in</th><th>Keep</th><th>Review</th><th>Candidates</th></tr>
$($rows1 -join "`n")
$tot
</table>

<h2>4 Autopilot status</h2>
<table><tr><th>Hardware status</th><th>Devices</th></tr>
$($rows2 -join "`n")
</table>
<table><tr><th>Autopilot matched by</th><th>Devices</th></tr>
$($rows2b -join "`n")
</table>

<h2>5 Other (no join type)</h2>
<table><tr><th>OS, MDM</th><th>Devices</th></tr>
$($rows3 -join "`n")
</table>

<p class='note'>
<b>Keep:</b> stale in Entra but active in Intune, AD or Autopilot. Do not remove.<br>
<b>Review:</b> Autopilot object whose hardware shows no recent activity, or has no Autopilot record. Confirm before removal.<br>
<b>Candidate:</b> no recent activity in any checked system. Proceeds to team approval.<br>
Hybrid joined devices are removed at the source (AD). ConfigMgr and Intune records are not removed by these scripts; clean those up separately if needed.<br>
Approval workbook: Approval-StaleDevices-$Stamp.xlsx (Approve Yes/No per device).<br>
This report is read only. No devices were changed or deleted.
</p>
</body></html>
"@

$htmlFile = Join-Path $OutputFolder "StaleDevices-Summary-$Stamp.html"
$pdfFile  = Join-Path $OutputFolder "StaleDevices-Summary-$Stamp.pdf"
Reset-OutputFile $htmlFile
Reset-OutputFile $pdfFile
$html | Out-File -FilePath $htmlFile -Encoding utf8

$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
          "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") |
        Where-Object { Test-Path $_ } | Select-Object -First 1
if ($edge) {
    Start-Process -FilePath $edge -ArgumentList "--headless","--disable-gpu",
        "--no-pdf-header-footer","--print-to-pdf=`"$pdfFile`"","`"$htmlFile`"" -Wait
    Remove-Item $htmlFile -ErrorAction SilentlyContinue
    Write-Host "Summary saved: $pdfFile"
} else { Write-Host "Edge not found - summary saved as HTML: $htmlFile" }

Disconnect-MgGraph | Out-Null
Write-Host "Done. Files are in $OutputFolder"
