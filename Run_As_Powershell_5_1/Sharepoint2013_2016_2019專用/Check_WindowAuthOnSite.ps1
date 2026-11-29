# Define Input and Output file paths
$InputFile = ".\Site List.txt"
$OutputFile = ".\SitePermissionsReport.csv"

# Validate that the input file exists
if (-not (Test-Path $InputFile)) {
    Write-Error "Input file '$InputFile' not found. Please create it and add your site URLs."
    return
}

# Read site URLs, ignoring any empty lines
$SiteUrls = Get-Content -Path $InputFile | Where-Object { $_.Trim() -ne "" }
$Report = @()

Write-Host "Starting permission check for $($SiteUrls.Count) site(s) using current Windows credentials..." -ForegroundColor Cyan

foreach ($Url in $SiteUrls) {
    $Url = $Url.Trim()
    Write-Host "Checking site: $Url" -ForegroundColor Yellow

    try {
        # Connect to the SharePoint site using current Windows Authentication
        Connect-PnPOnline -Url $Url -CurrentCredentials -ErrorAction Stop

        # Retrieve the Web object and the current User context
        $Web = Get-PnPWeb -Includes EffectiveBasePermissions
        $CurrentUser = Get-PnPUser -Current -Includes IsSiteAdmin, LoginName -ErrorAction Stop

        $PermissionLevel = "No Access"

        # Evaluate the highest permission level based on Effective Base Permissions
        if ($CurrentUser.IsSiteAdmin) {
            $PermissionLevel = "Site Collection Administrator"
        }
        elseif ($Web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::ManageWeb)) {
            $PermissionLevel = "Site Owner (Full Control)"
        }
        elseif ($Web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::EditListItems)) {
            $PermissionLevel = "Site Member (Edit / Contribute)"
        }
        elseif ($Web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::ViewPages)) {
            $PermissionLevel = "Site Visitor (Read)"
        }

        # Append successful result to the report array
        $Report += [PSCustomObject]@{
            SiteURL         = $Url
            UserLogin       = $CurrentUser.LoginName
            PermissionLevel = $PermissionLevel
            Status          = "Success"
        }
        
        # Disconnect session to ensure a clean state for the next URL
        Disconnect-PnPOnline
    }
    catch {
        Write-Host "Error accessing $Url : $($_.Exception.Message)" -ForegroundColor Red
        
        # Append failure result to the report array
        $Report += [PSCustomObject]@{
            SiteURL         = $Url
            UserLogin       = "$env:USERDOMAIN\$env:USERNAME"
            PermissionLevel = "N/A"
            Status          = "Failed / Access Denied: $($_.Exception.Message)"
        }
    }
}

# Export the collected data to a CSV file
$Report | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8
Write-Host "Process completed. Report saved to: $OutputFile" -ForegroundColor Green