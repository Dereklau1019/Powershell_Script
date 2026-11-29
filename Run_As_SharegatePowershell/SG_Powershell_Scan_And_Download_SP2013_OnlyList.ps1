# ==========================================
# ShareGate Export Script (ID-Based Loop)
# ==========================================

# 1. 載入 ShareGate 與必要組件
Import-Module ShareGate
Add-Type -AssemblyName System.Web
Add-Type -AssemblyName System.Windows.Forms

# 2. 整合 CSOM 載入
$csomPath = "\\TWDISHA102V\Shared\Latest Script\ISAPI_DLL"
try {
    Add-Type -Path "$csomPath\Microsoft.SharePoint.Client.dll"
    Add-Type -Path "$csomPath\Microsoft.SharePoint.Client.Runtime.dll"
}
catch {
    [System.Windows.Forms.MessageBox]::Show("找不到 SharePoint CSOM 組件。路徑: $csomPath")
    exit
}

# === 設定參數 ===
$logFolderPath = "\\10.247.16.139\poccwp\Insight Testing"
$downloadedPath = "\\10.247.16.139\poccwp\Insight Testing\s\cop\arch"
$sourceSiteUrl = "http://ishare02.mtr.com.hk/s/cop/arch"
$connectionUrl = "https://mtrchk.sharepoint.com/sites/CW_UAT1"

$useSourceUrl = $true
$useWindowAuth = $true

# === 建立日誌資料夾 ===
if (-not (Test-Path $logFolderPath)) {
    New-Item -Path $logFolderPath -ItemType Directory | Out-Null
}
$startTime = Get-Date -Format "yyyyMMdd_HHmmss"
$logFile = Join-Path $logFolderPath ("Export_ShareGate_List_Content_Log_{0}.csv" -f $startTime)

# === 日誌函數 ===
function Update-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    Write-Host "$timestamp [$level] $message" -ForegroundColor $color
    [PSCustomObject]@{
        Timestamp = $timestamp
        Level     = $level
        Message   = $message
    } | Export-Csv -Path $logFile -Append -NoTypeInformation -Encoding UTF8
}

# === CSOM 獲取清單資料 (回傳 Id 與 Title) ===
function Get-NonDocLists($siteUrl) {
    try {
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
        if ($useWindowAuth) {
            $ctx.Credentials = [System.Net.CredentialCache]::DefaultCredentials
        }
        
        $web = $ctx.Web
        $lists = $web.Lists
        $ctx.Load($lists)
        $ctx.ExecuteQuery()

        # 篩選非文件庫 (BaseType 1) 且非隱藏的清單
        # 同時抓取 Id 與 Title
        $filteredLists = $lists | Where-Object { $_.BaseType -ne 1 } | Select-Object Title, Id
        #$filteredLists = $lists | Where-Object { $_.BaseType -ne 1 -and $_.Hidden -eq $false } | Select-Object Title, Id
        return $filteredLists
    }
    catch {
        Update-Message "CSOM Error: $($_.Exception.Message)" "ERROR" "RED"
        return $null
    }
}

# === Site 連線函數 ===
function Connect-SiteSafe($url, $useConnection = $null) {
    try {
        if ($useConnection) {
            return Connect-Site -Url $url -UseCredentialsFrom $useConnection
        }
        return Connect-Site -Url $url -Browser
    }
    catch {
        Update-Message "Connection failed for $url. Retrying..." "WARNING" "Yellow"
        return Connect-Site -Url $url -Browser
    }
}

# === 主程序執行 ===
try {
    # 1. 決定目標 URL
    $targetSiteUrl = if ($useSourceUrl) { $sourceSiteUrl } else { $connectionUrl }
    Update-Message "Starting process for Site: [$targetSiteUrl]" "INFO" "Cyan"

    # 2. 找出所有非 Document 的 List 物件
    $listsToProcess = Get-NonDocLists $targetSiteUrl
    
    if ($null -eq $listsToProcess -or $listsToProcess.Count -eq 0) {
        Update-Message "No non-document lists found in site. Task aborted." "WARNING" "Yellow"
        exit
    }
    Update-Message "Total lists to export: $($listsToProcess.Count)" "INFO" "Gray"

    # 3. ShareGate 連線
    $spo_connection = if (-not $useWindowAuth) { Connect-SiteSafe $connectionUrl } else { $null }
    $targetSite = if ($useWindowAuth) { Connect-Site -Url $targetSiteUrl } else { Connect-SiteSafe $targetSiteUrl $spo_connection }
    
    # 4. 循環執行匯出
    $counter = 1
    foreach ($listInfo in $listsToProcess) {
        $listTitle = $listInfo.Title
        $listId = $listInfo.Id.ToString() # 轉成字串格式以供 ShareGate 使用
        $currentTime = Get-Date -Format "yyyyMMdd_HHmmss"

        Update-Message "($counter/$($listsToProcess.Count)) Exporting List: [$listTitle] (ID: $listId)..." "INFO" "White"
        
        try {
            # --- 核心改動：使用 Id 取得清單物件 ---
            $srcListObj = Get-List -Site $targetSite -Id $listId 

            if ($null -ne $srcListObj) {
                # 執行匯出
                $result = Export-List `
                    -List $srcListObj `
                    -DestinationFolder $downloadedPath `
                    -NoVersionHistory `
                    -TaskName "Export_$($listTitle)_$($currentTime)"
                
                # 判斷結果：新版改用 Successes, Errors, Warnings
                if ($result.Status -eq "Completed") {
                    Update-Message "Successfully exported: [$listTitle]. Successes: $($result.Successes), Errors: $($result.Errors)" "SUCCESS" "GREEN"
                }
                else {
                    Update-Message "Export finished with Status: $($result.Status) for [$listTitle]" "WARNING" "Yellow"
                }
            }
            else {
                Update-Message "Could not retrieve list object via ID: [$listId] for [$listTitle]." "ERROR" "RED"
            }
        }
        catch {
            Update-Message "Failed to export [$listTitle]. Error: $($_.Exception.Message)" "ERROR" "RED"
        }
        $counter++
    }

    Update-Message "All tasks processed." "SUCCESS" "GREEN"
}
catch {
    Update-Message "Critical Error: $($_.Exception.Message)" "ERROR" "RED"
    Update-Message $_.ScriptStackTrace "DEBUG" "DARKGRAY"
}

Update-Message "Process Finished." "INFO" "GREEN"