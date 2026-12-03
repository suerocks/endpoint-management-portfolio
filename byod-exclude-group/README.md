# BYOD exclude-group bulk add

Two Active Directory scripts used together.

1. `Get-ADUserInfo.ps1` reads a CSV with a `Name` column and looks up each display name in AD. It writes SamAccountName, UserPrincipalName and a Found / Not Found status.
2. `Add-ADGroupMember.ps1` adds the SamAccountName values from a CSV to an AD group.

The input and output files are expected next to the scripts:

- `Active_MDM_Devices.csv`
- `Active_MDM_Devices_SAM.csv`
- `SAM_Bulk.csv`

`$group` is a placeholder, `BYOD-Excluded-Users`. Set it to the real group before running. These scripts change group membership. Review the CSV first.

Display-name lookup can match more than one account, or none. Check the Status column before the bulk add.
