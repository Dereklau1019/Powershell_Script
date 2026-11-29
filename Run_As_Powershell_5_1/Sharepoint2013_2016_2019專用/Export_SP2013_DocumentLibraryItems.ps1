# ==================================================================================
# 腳本名稱：ExportDocumentLibrary.ps1 (可成功在Powershell 5.1執行)
# 功能說明：自動遍歷指定的 SharePoint Site，抓取文件庫所有項目及歷史版本元數據。
# 優化項目：批量載入 (Eager Loading)、記憶體寫入優化、強化異常處理。
# ==================================================================================

# === 載入 CSOM 組件 (請確保路徑正確) ===
Add-Type -Path "\\TWDISHA102V\Shared\Insight Migration Document\ISAPI\Microsoft.SharePoint.Client.dll"
Add-Type -Path "\\TWDISHA102V\Shared\Insight Migration Document\ISAPI\Microsoft.SharePoint.Client.Runtime.dll"

# === 參數設定 ===
$siteUrls = @("http://ishare02.mtr.com.hk/s/pt")
$outputFolder = "\\TWDISHA102V\Shared\Insight Migration Document\iShare_SP2013_SIT"
$batchSize = 1000        # 每批次處理的項目數量
$maxRetries = 3          # 失敗重試次數
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"
$IncludeVersions = $true # 是否包含歷史版本 (開啟後會顯著影響效能)
$VersionsLimit = 5       # 每個檔案匯出的最大歷史版本數
$targetLibraryNames = $null # 指定文件庫名稱（如 @("LibA", "LibB")），$null 則處理全部

# === 工具函數 ===

# 1. 日誌記錄函數
function Log-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formattedMessage = "[$timestamp] : [$level] : $message"
    Write-Host $formattedMessage -ForegroundColor $color
    if ($script:logFile) {
        Add-Content -Path $script:logFile -Value $formattedMessage -Encoding UTF8
    }
}

# 2. CSV 值轉義 (處理逗號與引號)
function Escape-CsvValue($value) {
    if ($null -eq $value) { return "" }
    $escaped = $value.ToString().Replace('"', '""')
    if ($escaped -match '[,"\r\n]') {
        return '"' + $escaped + '"'
    }
    return $escaped
}

# 3. SharePoint 特殊欄位轉純文字
function Convert-SPFieldValue($val) {
    if ($null -eq $val) { return "" }
    $type = $val.GetType().FullName
    switch ($type) {
        "Microsoft.SharePoint.Client.FieldUserValue" { return $val.LookupValue }
        "Microsoft.SharePoint.Client.FieldUserValue[]" { return ($val | ForEach-Object { $_.LookupValue }) -join "; " }
        "Microsoft.SharePoint.Client.FieldLookupValue" { return $val.LookupValue }
        "Microsoft.SharePoint.Client.FieldLookupValue[]" { return ($val | ForEach-Object { $_.LookupValue }) -join "; " }
        "Microsoft.SharePoint.Client.FieldUrlValue" { return $val.Url }
        "System.DateTime" { return $val.ToString("yyyy/MM/dd HH:mm:ss") }
        default { return $val.ToString() }
    }
}

# 4. 重試機制封裝
function Invoke-WithRetry($scriptBlock) {
    for ($i = 1; $i -le $maxRetries; $i++) {
        try { return & $scriptBlock }
        catch {
            Log-Message "重試第 $i 次失敗: $($_.Exception.Message)" "WARNING" "Yellow"
            if ($i -eq $maxRetries) { throw $_ }
            Start-Sleep -Seconds (2 * $i)
        }
    }
}

# 5. 取得網站辨識碼 (作為資料夾名稱)
function Get-SiteIdentifier($path) {
    $trimmedUrl = $path.TrimEnd("/") -replace "^https?://", ""
    $parts = $trimmedUrl -split "/"
    $id = if ($parts.Count -ge 2) { $parts[-2] + "_" + $parts[-1] } else { $parts[0] }
    return $id -replace "[^a-zA-Z0-9]", "_"
}

# === 核心匯出邏輯 ===
function Export-DocumentLibrary($ctx, $library, $siteUrl) {
    Log-Message "🚀 正在處理文件庫: $($library.Title)" "INFO" "Magenta"

    # 預載入欄位資訊
    $ctx.Load($library.Fields)
    Invoke-WithRetry { $ctx.ExecuteQuery() }
    $fieldNames = $library.Fields | Where-Object { -not $_.Hidden } | Select-Object -ExpandProperty InternalName

    # 建立輸出目錄與檔案路徑
    $folderPath = Join-Path $outputFolder (Get-SiteIdentifier $siteUrl)
    if (-not (Test-Path $folderPath)) { New-Item -ItemType Directory -Path $folderPath | Out-Null }
    
    $safeTitle = $library.Title -replace '[\\\/:*?"<>|]', '_'
    $siteName = ($siteUrl.TrimEnd('/') -split "/")[-1]
    $csvPath = Join-Path $folderPath "Report_${siteName}_${safeTitle}_$dateSuffix.csv"

    # 寫入 CSV 標頭
    $header = @("ExportTime", "ItemID", "VersionLabel") + $fieldNames
    Set-Content -Path $csvPath -Value ($header -join ",") -Encoding UTF8

    $position = $null
    $totalCount = 0
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    do {
        $query = New-Object Microsoft.SharePoint.Client.CamlQuery
        $query.ViewXml = "<View Scope='RecursiveAll'><RowLimit>$batchSize</RowLimit></View>"
        $query.ListItemCollectionPosition = $position

        $items = $library.GetItems($query)
        
        # 關鍵優化：批量預載入檔案屬性與版本資訊 (減少逐一呼叫的次數)
        if ($IncludeVersions) {
            $ctx.Load($items, "Include(Id, FileSystemObjectType, File, File.Versions, FieldValues)")
        }
        else {
            $ctx.Load($items, "Include(Id, FileSystemObjectType, File, FieldValues)")
        }
        
        Invoke-WithRetry { $ctx.ExecuteQuery() }
        $position = $items.ListItemCollectionPosition
        Log-Message "已從 $($library.Title) 讀取 $($items.Count) 個項目" "INFO" "Green"

        # 使用 StringBuilder 提升大規模字串拼接效能
        $csvContent = New-Object System.Text.StringBuilder

        foreach ($item in $items) {
            $totalCount++
            $itemType = $item.FileSystemObjectType.ToString()
            $now = Get-Date -Format "yyyy/MM/dd HH:mm:ss"

            # 處理當前版本 (Current)
            $rowValues = @($now, $item.Id, "Current")
            foreach ($f in $fieldNames) {
                $val = ""
                try { $val = Convert-SPFieldValue $item[$f] } catch {}
                $rowValues += Escape-CsvValue $val
            }
            [void]$csvContent.AppendLine(($rowValues -join ","))

            # 處理歷史版本 (Versions)
            if ($IncludeVersions -and $itemType -eq "File") {
                $vCount = 0
                foreach ($ver in $item.File.Versions) {
                    if ($null -ne $VersionsLimit -and $vCount -ge $VersionsLimit) { break }
                    $vCount++

                    $vRow = @($now, $item.Id, $ver.VersionLabel)
                    foreach ($f in $fieldNames) {
                        $vVal = ""
                        try {
                            # 優先從版本快照找，找不到回填當前值
                            $vVal = if ($ver.FieldValues.ContainsKey($f)) { Convert-SPFieldValue $ver[$f] } else { Convert-SPFieldValue $item[$f] }
                        }
                        catch { $vVal = Convert-SPFieldValue $item[$f] }
                        $vRow += Escape-CsvValue $vVal
                    }
                    [void]$csvContent.AppendLine(($vRow -join ","))
                }
            }
        }

        # 將批次結果寫入磁碟
        if ($csvContent.Length -gt 0) {
            Add-Content -Path $csvPath -Value $csvContent.ToString().TrimEnd("`r`n") -Encoding UTF8
        }

    } while ($null -ne $position)

    $stopwatch.Stop()
    $elapsed = [math]::Round($stopwatch.Elapsed.TotalMinutes, 2)
    Log-Message "✅ 完成匯出 $($library.Title): 共 $totalCount 筆, 耗時 $elapsed 分鐘, 檔案: $csvPath" "SUCCESS" "Cyan"
}

# === 主程序執行迴圈 ===
foreach ($siteUrl in $siteUrls) {
    try {
        $script:logFile = Join-Path $outputFolder "Log_$(Get-Date -Format 'yyyyMMdd')_$dateSuffix.log"
        Log-Message "=== 正在開始掃描網站: $siteUrl ===" "INFO" "Cyan"

        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

        $lists = $ctx.Web.Lists
        $ctx.Load($lists)
        Invoke-WithRetry { $ctx.ExecuteQuery() }

        # 過濾目標文件庫 (BaseTemplate 101 為文件庫)
        $targetLibraries = $lists | Where-Object { 
            $_.BaseTemplate -eq 101 -and -not $_.Hidden -and 
            ($null -eq $targetLibraryNames -or $targetLibraryNames -contains $_.Title) 
        }

        foreach ($lib in $targetLibraries) {
            try { Export-DocumentLibrary -ctx $ctx -library $lib -siteUrl $siteUrl }
            catch { Log-Message "❌ 文件庫 [$($lib.Title)] 導出失敗: $($_.Exception.Message)" "ERROR" "Red" }
        }
    }
    catch {
        Log-Message "❌ 網站 [$siteUrl] 處理失敗: $($_.Exception.Message)" "ERROR" "Red"
    }
}

Log-Message "🏁 所有網站處理完成！" "SUCCESS" "Green"