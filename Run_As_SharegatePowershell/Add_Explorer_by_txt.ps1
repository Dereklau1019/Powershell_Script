# Path to the txt file
$sitesFile = "C:\Scripts\sites.txt"

# Read each line from txt file
$sites = Get-Content -Path $sitesFile

# Loop through each site and add to ShareGate Explorer
foreach ($site in $sites) {
    if (![string]::IsNullOrWhiteSpace($site)) {
        Write-Host "Adding $site to ShareGate Explorer..." -ForegroundColor Cyan
        Add-ExplorerConnection -Url $site
    }
}
