# Load ShareGate PowerShell module
Import-Module ShareGate
$startTime = Get-Date -Format "yyyyMMdd_HHmmss"
Write-Host "Migration started at $($startTime)" -ForegroundColor Green

# === 設定參數 ===
$csvFilePath = "\\TWDISHA102V\Shared\Latest Script\Run_As_Powershell_5_1\Sharegate Powershell Script\20251107\TESTUAT.csv"
$logFolderPath = "\\TWDISHA102V\Shared\Latest Script\Run_As_Powershell_5_1\Sharegate Powershell Script\20251107\Report"
$connectionUrl = "https://mtrchk.sharepoint.com/sites/CW_UAT1"
$mappings = New-MappingSettings # Create a new mapping settings object
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "\\TWDISHA102V\Shared\Latest Script\UserMapping\SP2013_to_SPO_iShare_UserMapping_ID_to_DisplayName_20251031.sgum"


$propertyTemplate = New-PropertyTemplate  `
    -AuthorsAndTimestamps  `
    -VersionLimit 5  `
    -Permissions `
    -CheckInAs Publish  `
    -ContentApproval SameAsCurrent `
    
$copyOverwriteSettings = New-CopySettings `
    -OnWarning Continue `
    -OnError Skip `
    -OnSiteObjectExists Merge `
    -OnContentItemExists Overwrite
    
$logFile = Join-Path $logFolderPath ("ShareGate_Migration_Log_{0}.csv" -f $startTime)
function Update-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    Write-Host "$timestamp [$level] $message" -ForegroundColor $color
    
    $logEntry = [PSCustomObject]@{
        Timestamp = $timestamp
        Level     = $level
        Message   = $message
    }
    $logEntry | Export-Csv -Path $logFile -Append -NoTypeInformation -Encoding UTF8
}

#Load migration table
$table = Import-Csv $csvFilePath -Delimiter ","
Update-Message "CSV loaded. Rows to process: $($table.Count)" "INFO" "GREEN"

if (-not (Test-Path $logFolderPath)) {
    New-Item -Path $logFolderPath -ItemType Directory | Out-Null
}

$spo_connection = $null
$allSessionIdResults = @()

foreach ($row in $table) {
    if (-not $spo_connection) {
        try {
            $spo_connection = Connect-Site -Url $connectionUrl -Browser
        }
        catch {
            Write-Host "Connectin Failed..." -ForegroundColor Red
            $spo_connection = Connect-Site -Url $connectionUrl -Browser
        }
    }
    try {
        $sourceSiteUrl = $row.SourceSiteUrl
        $destinationSite = $row.DestinationSiteUrl
        $libName = $row.ListTitle
        $sourcefilePath = $row.FilePath

        # ========== Site connections ==========
        Update-Message "Source site [$sourceSiteUrl] connection..." "INFO" "YELLOW"
        $sourceSiteConnect = Connect-Site -Url $sourceSiteUrl
        Update-Message "Source site [$sourceSiteUrl] connection successful" "INFO" "GREEN"

        Update-Message "Destination site [$destinationSite] connection..." "INFO" "YELLOW"
        $destinationSiteConnect = Connect-Site -Url $destinationSite -UseCredentialsFrom $spo_connection
        Update-Message "Destination site [$destinationSite] connection successful" "INFO" "GREEN"

        # Get source document library
        Update-Message "Get-List source list:[$sourceSiteUrl] & Document Library:[$libName] connection ..." "INFO" "YELLOW"
        $sourceListToCopy = Get-List -Site $sourceSiteConnect -Name $libName
        Update-Message "Get-List source list [$sourceSiteUrl] & Document Library:[$libName] successful" "INFO" "GREEN"

        # Get destination document library
        Update-Message "Get-List destination list:[$destinationSiteUrl] & Document Library:[$libName] connection ..." "INFO" "YELLOW"
        $destinationListToCopy = Get-List -Site $destinationSiteConnect -Name $libName
        Update-Message "Get-List destination list [$destinationSiteUrl] & Document Library:[$libName] successful" "INFO" "GREEN"

        if (-not $sourceListToCopy) {
            Update-Message "Source document library not found: [$libName] , Skipped" "ERROR" "RED"
            continue
        }

        Update-Message "Successfully retrieved source document library: [$libName]" "SUCCESS" "GREEN"

        # ========== Perform full library skeleton migration ==========
        Update-Message "Starting List copy-content migration..." "INFO" "YELLOW"

        try {        
            $sw = [Diagnostics.Stopwatch]::StartNew()
            $result = Copy-Content `
                -SourceList  $sourceListToCopy `
                -DestinationList $destinationListToCopy `
                -SourceFilePath $sourcefilePath  `
                -MappingSettings $mappings `
                -Template $propertyTemplate  `
                -CopySettings $copyOverwriteSettings

            $sw.Stop()
            Update-Message "Finished Session - ID : [$($result.SessionId)]..." "INFO" "GREEN"
            $allSessionIdResults += $result.SessionId
            Update-Message "Migration completed successfully for [$libName] & [$sourcefilePath] to [$libName] & [$destinationfilePath]!" "SUCCESS" "GREEN"
            Update-Message "Document library copy content incremental update migration completed successfully!" "SUCCESS" "GREEN"
        }
        catch {
            Update-Message "SourceSiteUrl:[$sourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Migration failed message: $($_.Exception.Message)" "ERROR" "RED"
            Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
        }
    }
    catch {
        Update-Message "SourceSiteUrl:[$sourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Migration failed message: $($_.Exception.Message)" "ERROR" "RED"
        Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
    }
}
Update-Message "Export Sharegate report . . ." "INFO" "YELLOW"
#Export-Report -SessionId $allSessionIdResults -Path "$reportFolderPath\$reportName"
Update-Message "Export Sharegate report finished." "INFO" "GREEN"