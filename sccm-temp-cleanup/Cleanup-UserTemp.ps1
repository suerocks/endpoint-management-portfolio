# Define the path to user profiles
$UserProfiles = Get-ChildItem -Path "C:\Users" -Directory -ErrorAction SilentlyContinue

# Log file for tracking
$LogFile = "C:\Temp\Cleanup-UserTemp-$((Get-Date -Format 'ddMMyyyy')).log"
if (!(Test-Path "C:\Temp")) { New-Item -Path "C:\Temp" -ItemType Directory -Force }
Add-Content -Path $LogFile -Value "Starting Temp folder cleanup at $(Get-Date)"

foreach ($Profile in $UserProfiles) {
    $TempPath = Join-Path -Path $Profile.FullName -Path "AppData\Local\Temp"
    
    if (Test-Path $TempPath) {
        try {
            # Delete all files and subfolders in the Temp folder
            Get-ChildItem -Path $TempPath -Recurse -Force -ErrorAction SilentlyContinue | 
                Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
            Add-Content -Path $LogFile -Value "Successfully cleaned $TempPath"
        }
        catch {
            Add-Content -Path $LogFile -Value "Error cleaning $TempPath : $_"
        }
    }
    else {
        Add-Content -Path $LogFile -Value "Temp folder not found: $TempPath"
    }
}

Add-Content -Path $LogFile -Value "Cleanup completed at $(Get-Date)"
# Return 0 for compliance
Write-Output 0
