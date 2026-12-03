Import-Module ActiveDirectory
$users = Import-Csv (Join-Path $PSScriptRoot 'SAM_Bulk.csv')
# Replace with the target AD group name before running.
$group = "BYOD-Excluded-Users"
foreach ($user in $users) {
    Add-ADGroupMember -Identity $group -Members $user.SamAccountName
}
