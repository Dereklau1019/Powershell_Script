# Load ShareGate PowerShell module
Import-Module ShareGate
$startTime = Get-Date -Format "yyyyMMdd_HHmmss"
Write-Host "Migration started at $($startTime)" -ForegroundColor Green

# === 設定參數 ===
$csvFilePath = "C:\Users\User\Desktop\Project\BSOL SPFx\powershellScript\SharegateVersion\SharegatePowershellScript\MigrationCsv.csv"
$logFolderPath = "C:\Users\User\Desktop\Report"
$connectionUrl = "https://mtrchk.sharepoint.com/sites/CW_UAT1"
$mappings = New-MappingSettings # Create a new mapping settings object
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\MyMappings\MyUserAndGroupMappingsFileName.sgum"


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
        $SourceSiteUrl = $row.SourceSiteUrl
        $destinationSite = $row.DestinationSiteURL 
        $libName = $row.ListTitle
        $sourcefilePath = $row.SourceFilePath
        $destinationfilePath = $row.DestinationFilePath

        # ========== Site connections ==========
        Update-Message "Source site [$SourceSiteUrl] connection..." "INFO" "YELLOW"
        $SourceSiteUrl = Connect-Site -Url $SourceSiteUrl
        Update-Message "Source site [$SourceSiteUrl] connection successful" "INFO" "GREEN"

        Update-Message "Destination site [$destinationSite] connection..." "INFO" "YELLOW"
        $destinationSiteUrl = Connect-Site -Url $destinationSite -UseCredentialsFrom $spo_connection
        Update-Message "Destination site [$destinationSite] connection successful" "INFO" "GREEN"

        # Get source document library
        Update-Message "Get-List source list:[$SourceSiteUrl] & Document Library:[$libName] connection ..." "INFO" "YELLOW"
        $sourceListToCopy = Get-List -Site $SourceSiteUrl -Name $libName
        Update-Message "Get-List source list [$SourceSiteUrl] & Document Library:[$libName] successful" "INFO" "GREEN"

        # Get destination document library
        Update-Message "Get-List destination list:[$destinationSiteUrl] & Document Library:[$libName] connection ..." "INFO" "YELLOW"
        $destinationListToCopy = Get-List -Site $destinationSiteUrl -Name $libName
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
                -DestinationFolder $destinationfilePath `
                -MappingSettings $mappings `
                -Template $propertyTemplate  `
                -CopySettings $copyIncrementalUpdateSettings

            $sw.Stop()
            Update-Message "Finished Session - ID : [$($result.SessionId)]..." "INFO" "GREEN"
            $allSessionIdResults += $result.SessionId
            Update-Message "Migration completed successfully for [$libName] & [$sourcefilePath] to [$libName] & [$destinationfilePath]!" "SUCCESS" "GREEN"
            Update-Message "Document library copy content incremental update migration completed successfully!" "SUCCESS" "GREEN"
        }
        catch {
            Update-Message "SourceSiteUrl:[$SourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Migration failed message: $($_.Exception.Message)" "ERROR" "RED"
            Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
        }
    }
    catch {
        Update-Message "SourceSiteUrl:[$SourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Migration failed message: $($_.Exception.Message)" "ERROR" "RED"
        Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
    }
}
Update-Message "Export Sharegate report . . ." "INFO" "YELLOW"
Export-Report -SessionId $allSessionIdResults -Path "$reportFolderPath\$reportName"
Update-Message "Export Sharegate report finished." "INFO" "GREEN"