# Import the Active Directory module
Import-Module ActiveDirectory

# CSV paths are relative to this script. Override them if the files live elsewhere.
$csvPath = Join-Path $PSScriptRoot 'Active_MDM_Devices.csv'
$outputPath = Join-Path $PSScriptRoot 'Active_MDM_Devices_SAM.csv'

# Read the CSV file
$users = Import-Csv -Path $csvPath

# Create an array to store results
$results = @()

# Process each user
foreach ($user in $users) {
    $name = $user.Name
    try {
        # Search for the user in AD by their display name
        $adUser = Get-ADUser -Filter "DisplayName -eq '$($name -replace "'","''")'" -Properties SamAccountName, UserPrincipalName -ErrorAction Stop
        
        if ($adUser) {
            $results += [PSCustomObject]@{
                Name             = $name
                SamAccountName   = $adUser.SamAccountName
                UserPrincipalName = $adUser.UserPrincipalName
                Status           = "Found"
            }
        } else {
            $results += [PSCustomObject]@{
                Name             = $name
                SamAccountName   = "Not Found"
                UserPrincipalName = "Not Found"
                Status           = "Not Found"
            }
        }
    }
    catch {
        $results += [PSCustomObject]@{
            Name             = $name
            SamAccountName   = "Error"
            UserPrincipalName = "Error"
            Status           = "Error: $($_.Exception.Message)"
        }
    }
}

# Export results to a new CSV file
$results | Export-Csv -Path $outputPath -NoTypeInformation

Write-Host "Processing complete. Results saved to $outputPath"
