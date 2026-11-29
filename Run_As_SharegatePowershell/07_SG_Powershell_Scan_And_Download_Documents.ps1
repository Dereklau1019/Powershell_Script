# Load ShareGate module
Import-Module ShareGate
Add-Type -AssemblyName System.Web

# === 設定參數 ===
$csvFilePath = "Z:\SIT_Sites.csv"
$logFolderPath = "Z:\Report\Log"
$downloadedPath = "Z:\SIT_s_cop_arch"
$useSourceUrl = $true
$useWindowAuth = $true

$taskName = ""

# === 建立SPO Connection Auth===
$connectionUrl = "https://mtrchk.sharepoint.com/sites/CW_UAT1"

# === 建立日誌資料夾與檔案 ===
if (-not (Test-Path $logFolderPath)) {
    New-Item -Path $logFolderPath -ItemType Directory | Out-Null
}

$startTime = Get-Date -Format "yyyyMMdd_HHmmss"
$logFile = Join-Path $logFolderPath ("Export_ShareGate_List_Content_Log_{0}.csv" -f $startTime)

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
$spo_connection = Connect-SiteSafe $connectionUrl
# === CSV 讀取 ===
$table = Import-Csv $csvFilePath -Delimiter ","
Update-Message "CSV loaded. Rows to process: $($table.Count)" "INFO" "GREEN"

# === 移植函數（含進度百分比） ===
    foreach ($row in $table) {
        try {
            $result = $null
            $sourceSiteUrl = $row.SourceSiteUrl
            $destinationSiteUrl = $row.DestinationSiteUrl
            $libName = $row.ListTitle

            $targetSiteUrl = $null
            if($useSourceUrl -eq $true){
                $targetSiteUrl = $sourceSiteUrl
            }else{
                $targetSiteUrl = $destinationSiteUrl
            }

            $targetSite = $null
            if($useWindowAuth -eq $true){
                $targetSite = Connect-Site -Url $targetSiteUrl
            }else{
                $targetSite = Connect-SiteSafe $targetSiteUrl $spo_connection
            }
             
            $currentTime = Get-Date -Format "yyyyMMdd_HHmmss"

            $encoded = [System.Web.HttpUtility]::UrlEncode($libName)
            Export-List `
            -SourceSite $targetSite `
            -Name $encoded `
            -DestinationFolder $downloadedPath `
            -TaskName "Export - List content - $($libName) - $($taskName)_$($currentTime)"
            #-All `
            #[-NoVersionHistory <SwitchParameter>]
            #[-VersionLimit <Int32>]
            #[-FlattenFolders <SwitchParameter>]
        
            Update-Message "Export List content completed [$targetSiteUrl] [$libName]!" "SUCCESS" "GREEN"

        }
        catch {
            Update-Message "Export List content failed for Source:[$sourceSiteUrl] List:[$libName]. Message: $($_.Exception.Message)" "ERROR" "RED"
            Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
        }
    }

# === 開始掃瞄 ===
Update-Message "Export List content Update!" "INFO" "GREEN"