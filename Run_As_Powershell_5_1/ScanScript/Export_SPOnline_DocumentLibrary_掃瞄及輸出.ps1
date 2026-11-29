# ==================================================================================
# 腳本名稱：ExportDocumentLibrary_SPO_Optimized.ps1
# 版本：2.1.0 (2026 現代化優化版)
# 功能說明：針對 SharePoint Online 環境導出文件庫元數據與歷史版本。
# 優化項目：防節流延遲、自動 DLL 載入、PnP 現代化連線支援。
# ==================================================================================

# === 1. 環境檢查與 DLL 載入 ===
# 自動尋找 PnP 模組路徑下的 DLL，避免手動指定路徑失敗
$pnpModule = Get-Module -ListAvailable SharePointPnPPowerShellOnline | Select-Object -First 1
if ($null -eq $pnpModule) {
    Write-Error "找不到 SharePoint PnP 模組。請執行: Install-Module -Name SharePointPnPPowerShellOnline"
    exit 1
}

$dllPath = Join-Path $pnpModule.ModuleBase "Microsoft.SharePoint.Client.dll"
$runtimeDllPath = Join-Path $pnpModule.ModuleBase "Microsoft.SharePoint.Client.Runtime.dll"
Add-Type -Path $dllPath
Add-Type -Path $runtimeDllPath

# === 2. 參數設定 ===
$siteUrls = @("https://yourtenant.sharepoint.com/sites/YourSite")
$outputFolder = "C:\SPO_Export_Report"
$adminUsername = "admin@yourtenant.onmicrosoft.com"
$adminPassword = "YourAppPassword" # 建議使用「應用程式密碼」

$batchSize = 500         # SPO 建議批次不要太大，以避免 Timeout
$maxRetries = 5          # 雲端環境建議增加重試次數
$IncludeVersions = $true
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"

# === 3. 工具函數 ===

# [日誌記錄]
function Log-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formattedMessage = "[$timestamp] : [$level] : $message"
    Write-Host $formattedMessage -ForegroundColor $color
    if ($script:logFile) { Add-Content -Path $script:logFile -Value $formattedMessage -Encoding UTF8 }
}

# [CSV 轉義處理]
function Escape-CsvValue($value) {
    if ($null -eq $value) { return "" }
    $escaped = $value.ToString().Replace('"', '""')
    return if ($escaped -match '[,"\r\n]') { '"' + $escaped + '"' } else { $escaped }
}

# [欄位值轉換 - 針對 SPO 優化]
function Convert-SPOFieldValue($val) {
    if ($null -eq $val) { return "" }
    $type = $val.GetType().FullName
    switch ($type) {
        "Microsoft.SharePoint.Client.FieldUserValue" { return $val.Email }
        "Microsoft.SharePoint.Client.FieldUserValue[]" { return ($val | ForEach-Object { $_.Email }) -join "; " }
        "Microsoft.SharePoint.Client.FieldLookupValue" { return $val.LookupValue }
        "Microsoft.SharePoint.Client.FieldLookupValue[]" { return ($val | ForEach-Object { $_.LookupValue }) -join "; " }
        "Microsoft.SharePoint.Client.FieldUrlValue" { return $val.Url }
        "Microsoft.SharePoint.Client.Taxonomy.TaxonomyFieldValue" { return $val.Label }
        "System.DateTime" { return $val.ToString("yyyy/MM/dd HH:mm:ss") }
        default { return $val.ToString() }
    }
}

# [重試機制 - 增加指數退避演算法處理節流]
function Invoke-SPOQueryWithRetry($ctx) {
    $retryCount = 0
    while ($retryCount -lt $maxRetries) {
        try {
            $ctx.ExecuteQuery()
            return
        }
        catch {
            if ($_.Exception.Message -match "429" -or $_.Exception.Message -match "503") {
                $retryCount++
                $waitSec = [math]::Pow(2, $retryCount) # 指數退避: 2, 4, 8, 16...
                Log-Message "偵測到 SPO 節流限制 (429/503)。暫停 $waitSec 秒後重試..." "WARNING" "Yellow"
                Start-Sleep -Seconds $waitSec
            }
            else {
                throw $_
            }
        }
    }
}

# === 4. 核心匯出邏輯 ===
function Export-SPOLibrary($ctx, $library, $siteUrl) {
    Log-Message "🚀 正在提取文件庫: $($library.Title)" "INFO" "Magenta"

    # 取得欄位
    $ctx.Load($library.Fields)
    Invoke-SPOQueryWithRetry $ctx
    $fieldNames = $library.Fields | Where-Object { -not $_.Hidden } | Select-Object -ExpandProperty InternalName

    # 建立目錄
    $siteName = if ($siteUrl -match "/sites/([^/]+)") { $Matches[1] } else { "root" }
    $workPath = Join-Path $outputFolder $siteName
    if (!(Test-Path $workPath)) { New-Item $workPath -ItemType Directory -Force | Out-Null }
    
    $safeTitle = $library.Title -replace '[\\\/:*?"<>|]', '_'
    $csvPath = Join-Path $workPath "Report_${safeTitle}_${dateSuffix}.csv"

    # 寫入 CSV 標頭
    $header = @("ExportTime", "ItemID", "VersionLabel") + $fieldNames
    Set-Content -Path $csvPath -Value ($header -join ",") -Encoding UTF8

    $position = $null
    $totalExported = 0

    do {
        $query = New-Object Microsoft.SharePoint.Client.CamlQuery
        $query.ViewXml = "<View Scope='RecursiveAll'><RowLimit>$batchSize</RowLimit></View>"
        $query.ListItemCollectionPosition = $position

        $items = $library.GetItems($query)
        if ($IncludeVersions) {
            $ctx.Load($items, "Include(Id, File, File.Versions, FileSystemObjectType, FieldValues)")
        }
        else {
            $ctx.Load($items, "Include(Id, File, FileSystemObjectType, FieldValues)")
        }
        
        Invoke-SPOQueryWithRetry $ctx
        $position = $items.ListItemCollectionPosition
        
        $csvBuilder = New-Object System.Text.StringBuilder
        $now = Get-Date -Format "yyyy/MM/dd HH:mm:ss"

        foreach ($item in $items) {
            $totalExported++
            # 1. 處理當前版本
            $row = @($now, $item.Id, "Current")
            foreach ($f in $fieldNames) { $row += Escape-CsvValue (Convert-SPOFieldValue $item[$f]) }
            [void]$csvBuilder.AppendLine(($row -join ","))

            # 2. 處理歷史版本
            if ($IncludeVersions -and $item.FileSystemObjectType -eq "File") {
                foreach ($ver in $item.File.Versions) {
                    $vRow = @($now, $item.Id, $ver.VersionLabel)
                    foreach ($f in $fieldNames) {
                        $vVal = if ($ver.FieldValues.ContainsKey($f)) { $ver[$f] } else { $item[$f] }
                        $vRow += Escape-CsvValue (Convert-SPOFieldValue $vVal)
                    }
                    [void]$csvBuilder.AppendLine(($vRow -join ","))
                }
            }
        }

        # 寫入檔案
        Add-Content -Path $csvPath -Value $csvBuilder.ToString().TrimEnd("`r`n") -Encoding UTF8
        Log-Message "已處理批次，目前總計匯出: $totalExported" "INFO" "Gray"
        
        # 批次間微小延遲防止節流
        Start-Sleep -Milliseconds 300

    } while ($null -ne $position)

    Log-Message "✅ 完成: $($library.Title) (共 $totalExported 筆)" "SUCCESS" "Cyan"
}

# === 5. 主程序執行 ===
if (!(Test-Path $outputFolder)) { New-Item $outputFolder -ItemType Directory -Force | Out-Null }

foreach ($url in $siteUrls) {
    $script:logFile = Join-Path $outputFolder "SPO_Export_$(Get-Date -Format 'yyyyMMdd').log"
    Log-Message "--- 連接至 SPO 網站: $url ---" "INFO" "Cyan"

    try {
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($url)
        # 使用 SPO 專用認證物件
        $securePass = ConvertTo-SecureString $adminPassword -AsPlainText -Force
        $ctx.Credentials = New-Object Microsoft.SharePoint.Client.SharePointOnlineCredentials($adminUsername, $securePass)

        $lists = $ctx.Web.Lists
        $ctx.Load($lists, "Include(Title, BaseTemplate, Hidden)")
        Invoke-SPOQueryWithRetry $ctx

        $libs = $lists | Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden }

        foreach ($lib in $libs) {
            Export-SPOLibrary -ctx $ctx -library $lib -siteUrl $url
        }
    }
    catch {
        Log-Message "❌ 網站處理出錯: $($_.Exception.Message)" "ERROR" "Red"
    }
    finally {
        if ($ctx) { $ctx.Dispose() }
    }
}

Log-Message "🏁 程序結束。" "SUCCESS" "Green"