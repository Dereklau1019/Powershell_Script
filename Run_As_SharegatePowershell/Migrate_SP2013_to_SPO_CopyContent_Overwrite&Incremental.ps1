# Load ShareGate module
Import-Module ShareGate

# === 設定參數 ===
$csvFilePath = "C:\Users\User\Desktop\Project\BSOL SPFx\powershellScript\SharegateVersion\SharegatePowershellScript\MigrationCsv.csv"
$logFolderPath = "C:\Users\User\Desktop\Report"
$reportFolderPath = "C:\Users\User\Desktop\Report"
$connectionUrl = "https://mtrchk.sharepoint.com/sites/CW"
# Create a new mapping settings object
$mappings = New-MappingSettings

# Import user and group mappings from an external file
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\MyMappings
\MyUserAndGroupMappingsFileName.sgum"


$propertyTemplate = New-PropertyTemplate `
    -AuthorsAndTimestamps `
    -VersionLimit 5 `
    -Permissions `
    -CheckInAs Publish `
    -ContentApproval SameAsCurrent

$OverwriteSettings = New-CopySettings `
    -OnWarning Continue `
    -OnError Skip `
    -OnSiteObjectExists Merge `
    -OnContentItemExists Overwrite

$IncrementalSettings = New-CopySettings `
    -OnWarning Continue `
    -OnError Skip `
    -OnSiteObjectExists Merge `
    -OnContentItemExists IncrementalUpdate

# === 建立日誌資料夾與檔案 ===
if (-not (Test-Path $logFolderPath)) {
    New-Item -Path $logFolderPath -ItemType Directory | Out-Null
}
$startTime = Get-Date -Format "yyyyMMdd_HHmmss"
$logFile = Join-Path $logFolderPath ("ShareGate_Migration_Log_{0}.csv" -f $startTime)

# === 日誌函數 ===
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
# === 倒數函數 ===
function Start-Countdown {
    param (
        [double]$hours,
        [int]$intervalMinutes = 1,   # 預設每分鐘輸出一次
        [string]$message = "Time left"
    )

    $totalSeconds = [math]::Round($hours * 3600)
    $interval = $intervalMinutes * 60
    $elapsed = 0

    while ($elapsed -lt $totalSeconds) {
        $remaining = $totalSeconds - $elapsed
        $timeLeft = [TimeSpan]::FromSeconds($remaining).ToString("hh\:mm\:ss")

        Update-Message "[$message]: $timeLeft" "INFO" "YELLOW"

        # 避免超過剩餘時間
        $sleepTime = [math]::Min($interval, $remaining)
        Start-Sleep -Seconds $sleepTime
        $elapsed += $sleepTime
    }

    # 完成後輸出 SUCCESS 訊息
    Update-Message "Document library copy content incremental update migration completed successfully!" "SUCCESS" "GREEN"
}


# === Site 連線函數（含重試） ===
function Connect-SiteSafe($url, $useConnection = $null) {
    try {
        if ($useConnection) {
            return Connect-Site -Url $url -UseCredentialsFrom $useConnection
        }
        else {
            return Connect-Site -Url $url -Browser
        }
    }
    catch {
        Write-Host "Connection failed for $url. Retrying..." -ForegroundColor Red
        if ($useConnection) {
            return Connect-Site -Url $url -UseCredentialsFrom $useConnection
        }
        else {
            return Connect-Site -Url $url -Browser
        }
    }
}

# === CSV 讀取 ===
$table = Import-Csv $csvFilePath -Delimiter ","
Update-Message "CSV loaded. Rows to process: $($table.Count)" "INFO" "GREEN"

# === 移植函數（含進度百分比） ===
function Start-Migration($table, $copySettings, $spo_connection, $reportName) {
    $total = $table.Count
    $allSessionIdResults = @()
    $index = 0;
    foreach ($row in $table) {


        try {
            $result = $null
            $sourceSiteUrl = $row.SourceSiteUrl
            $destinationSiteUrl = $row.DestinationSiteUrl
            $libName = $row.ListTitle

            $index += 1;
            # 計算百分比
            $percent = [math]::Round((($index) / $total) * 100, 1)
            Update-Message "Progress: $percent% ($index/$total) - Processing [$libName]" "INFO" "CYAN"

            Update-Message "Connecting to source site [$sourceSiteUrl]..." "INFO" "YELLOW"
            $sourceSiteData = Connect-Site -Url $sourceSiteUrl
            Update-Message "Source site [$sourceSiteUrl] connected." "INFO" "GREEN"

            Update-Message "Connecting to destination site [$destinationSiteUrl]..." "INFO" "YELLOW"
            $destinationSiteData = Connect-SiteSafe $destinationSiteUrl $spo_connection
            Update-Message "Destination site [$destinationSiteUrl] connected." "INFO" "GREEN"

            Update-Message "Retrieving source list [$libName]..." "INFO" "YELLOW"
            $sourceListToCopy = Get-List -Site $sourceSiteData -Name $libName
            Update-Message "Source list [$libName] retrieved." "INFO" "GREEN"

            Update-Message "Retrieving destination list [$libName]..." "INFO" "YELLOW"
            $destinationListToCopy = Get-List -Site $destinationSiteData -Name $libName
            Update-Message "Destination list [$libName] retrieved." "INFO" "GREEN"

            if (-not $sourceListToCopy) {
                Update-Message "Source document library not found: [$libName], skipped." "ERROR" "RED"
                continue
            }

            Update-Message "Starting copy-content migration for [$libName]..." "INFO" "YELLOW"
            $result = Copy-Content -SourceList $sourceListToCopy -DestinationList $destinationListToCopy -MappingSettings $mappings -Template $propertyTemplate -CopySettings $copySettings
            Update-Message "Finished Session - ID : [$($result.SessionId)]..." "INFO" "GREEN"
            $allSessionIdResults += $result.SessionId
            Update-Message "Migration completed successfully for [$libName]!" "SUCCESS" "GREEN"

        }
        catch {
            Update-Message "Migration failed for Source:[$sourceSite] Destination:[$destinationSite] List:[$libName]. Message: $($_.Exception.Message)" "ERROR" "RED"
            Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
        }
    }
    Update-Message "Export Sharegate report . . ." "INFO" "YELLOW"
    Export-Report -SessionId $allSessionIdResults -Path "$reportFolderPath\$reportName"
    Update-Message "Export Sharegate report finished." "INFO" "GREEN"
}

# === 開始遷移 ===
Update-Message "Start Overwrite Update!" "INFO" "GREEN"
$spo_connection = Connect-SiteSafe $connectionUrl
$timestamp = Get-Date -Format "ddMMyyyy HH-mm-ss"
Start-Migration $table $OverwriteSettings $spo_connection "Sharegate Overwrite Migration Report_$timestamp.xlsx"

# === 暫停倒數 ===
Start-Countdown -hours 0.5 -intervalMinutes 1 -message "Waiting before incremental update"

# === 開始增量更新遷移 ===
Update-Message "Start Incremental Update!" "INFO" "GREEN"
$timestamp = Get-Date -Format "ddMMyyyy HH-mm-ss"
Start-Migration $table $IncrementalSettings $spo_connection "Sharegate Incremental Migration Report_$timestamp.xlsx"

Update-Message "Finished all copy content." "INFO" "GREEN"