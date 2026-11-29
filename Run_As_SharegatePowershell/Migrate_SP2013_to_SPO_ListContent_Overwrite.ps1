# Load ShareGate PowerShell module
Import-Module ShareGate
$startTime = Get-Date -Format "yyyyMMdd_HHmmss"
Write-Host "Migration started at $($startTime)" -ForegroundColor Green

# === 設定參數 ===
$csvFilePath = "C:\Users\User\Desktop\Project\BSOL SPFx\powershellScript\SharegateVersion\SharegatePowershellScript\MigrationCsv.csv"
$logFolderPath = "C:\Users\User\Desktop\Report"

$connectionUrl = "https://mtrchk.sharepoint.com/sites/CW_UAT1"

$copySettings = New-CopySettings `
    -OnWarning Continue `
    -OnError Skip `
    -OnSiteObjectExists Merge `
    -OnContentItemExists Overwrite
    
$logFile = Join-Path $logFolderPath ("ShareGate_Migration_Log_{0}.csv" -f $startTime)
function Log-Message($message, $level = "INFO", $color = "White") {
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
Log-Message "CSV loaded. Rows to process: $($table.Count)" "INFO" "GREEN"

if (-not (Test-Path $logFolderPath)) {
    New-Item -Path $logFolderPath -ItemType Directory | Out-Null
}

$spo_connection = $null
foreach ($row in $table) {
    if (-not $spo_connection) {
        try {
            $spo_connection = Connect-Site -Url $connectionUrl -Browser
        }
        catch {
            Write-Host "連線失敗，重新嘗試..." -ForegroundColor Yellow
            $spo_connection = Connect-Site -Url $connectionUrl -Browser
        }
    }
    try {
        $sourceSite = $row.SiteURL
        $libName = $row.ListTitle
        $destinationSite = $row.DestinationSiteURL

        # ========== Site connections ==========
        Log-Message "Source site [$sourceSite] connection..." "INFO" "YELLOW"
        $sourceSiteUrl = Connect-Site -Url $sourceSite
        Log-Message "Source site [$sourceSite] connection successful" "INFO" "GREEN"

        Log-Message "Destination site [$destinationSite] connection..." "INFO" "YELLOW"
        $destinationSiteUrl = Connect-Site -Url $destinationSite -UseCredentialsFrom $spo_connection
        Log-Message "Destination site [$destinationSite] connection successful" "INFO" "GREEN"

        # Get source document library
        Log-Message "Get-List source list:[$sourceSiteUrl] & Document Library:[$libName] connection ..." "INFO" "YELLOW"
        $sourceListToCopy = Get-List -Site $sourceSiteUrl -Name $libName
        Log-Message "Get-List source list [$sourceSiteUrl] & Document Library:[$libName] successful" "INFO" "GREEN"

        if (-not $sourceListToCopy) {
            Log-Message "Source document library not found: [$libName] , Skipped" "ERROR" "RED"
            continue
        }

        Log-Message "Successfully retrieved source document library: [$libName]" "SUCCESS" "GREEN"

        # ========== Perform full library skeleton migration ==========
        Log-Message "Starting document library skeleton migration..." "INFO" "YELLOW"

        try {        
            $sw = [Diagnostics.Stopwatch]::StartNew()
            Copy-List `
                -SourceSite $sourceSiteUrl `
                -DestinationSite $destinationSiteUrl `
                -Name $libName `
                -VersionLimit 5 `
                -ForceNewListExperience `
                -CopySettings $copySettings

            Log-Message "Document library skeleton migration completed successfully!" "SUCCESS" "GREEN"
            $sw.Stop()
            Log-Message "SourceSite:[$sourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Completed in $($sw.Elapsed.TotalMinutes) minutes" "INFO" "GREEN"
        }
        catch {
            Log-Message "SourceSite:[$sourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Migration failed message: $($_.Exception.Message)" "ERROR" "RED"
            Log-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
        }
    }
    catch {
        Log-Message "SourceSite:[$sourceSiteUrl] DestinationSite:[$destinationSiteUrl] DocumentLibrary:[$libName] Migration failed message: $($_.Exception.Message)" "ERROR" "RED"
        Log-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
    }
}