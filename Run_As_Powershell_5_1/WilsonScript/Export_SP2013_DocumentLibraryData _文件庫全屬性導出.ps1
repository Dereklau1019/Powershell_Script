# ==================================================================================
# 腳本名稱：SharePoint 2013 高階文件庫全屬性導出工具 (含版本記錄)
# 優化項目：採用批量加載、記憶體優化寫入、增強型異常處理
# ==================================================================================

# === CSOM 載入 ===
$dllPaths = @(
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.dll",
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.Runtime.dll"
)
foreach ($path in $dllPaths) { if (Test-Path $path) { Add-Type -Path $path } }

# === 參數設定 ===
$siteUrls = @("http://ishare03.mtr.com.hk/s/arch")
$outputFolder = "E:\iShare_UAT_sharepoint2013_SiteDocumentLibraryData\s_arch"
$batchSize = 2000     # 建議 2000-3000 以平衡記憶體與效能
$IncludeVersions = $true 
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"

# === 核心工具函數 ===
function Log-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formattedMessage = "[$timestamp] : [$level] : $message"
    Write-Host $formattedMessage -ForegroundColor $color
    if ($script:logFile) { Add-Content -Path $script:logFile -Value $formattedMessage }
}

function Escape-CsvValue($value) {
    if ($null -eq $value) { return "" }
    # 處理 SharePoint 特殊對象 (Lookup, User, URL)
    if ($value -is [Microsoft.SharePoint.Client.FieldLookupValue]) { $value = $value.LookupValue }
    elseif ($value -is [Microsoft.SharePoint.Client.FieldUserValue]) { $value = $value.LookupValue }
    elseif ($value -is [Microsoft.SharePoint.Client.FieldUrlValue]) { $value = $value.Url }
    
    $escaped = $value.ToString().Replace('"', '""')
    return if ($escaped -match '[,"\r\n]') { '"' + $escaped + '"' } else { $escaped }
}

# === 導出邏輯 ===
function Export-DocumentLibrary($ctx, $library, $siteUrl) {
    Log-Message "🚀 處理開始: $($library.Title)" "INFO" "Magenta"
    
    # 預載入欄位資訊
    $ctx.Load($library.Fields)
    $ctx.ExecuteQuery()
    $fieldNames = $library.Fields | Where-Object { -not $_.Hidden } | Select-Object -ExpandProperty InternalName

    # 準備輸出路徑
    $siteName = ($siteUrl.TrimEnd('/') -split "/")[-1]
    $safeTitle = $library.Title -replace '[\\\/:*?"<>|]', '_'
    $folderPath = Join-Path $outputFolder $siteName
    if (!(Test-Path $folderPath)) { New-Item $folderPath -ItemType Directory | Out-Null }
    $csvPath = Join-Path $folderPath "Report_${siteName}_${safeTitle}_$dateSuffix.csv"

    # 寫入表頭
    $header = @("ItemID", "VersionLabel", "ItemType") + $fieldNames
    Set-Content -Path $csvPath -Value ($header -join ",") -Encoding UTF8

    $position = $null
    $totalCount = 0

    do {
        $query = New-Object Microsoft.SharePoint.Client.CamlQuery
        $query.ViewXml = "<View Scope='RecursiveAll'><RowLimit>$batchSize</RowLimit></View>"
        $query.ListItemCollectionPosition = $position
        $items = $library.GetItems($query)
        
        # 關鍵優化：在一次 Request 中加載所有 Item 的 File 與 Versions
        if ($IncludeVersions) {
            $ctx.Load($items, "Include(Id, File, File.Versions, File.Versions.Include(VersionLabel, FieldValues), FileSystemObjectType, FieldValues)")
        }
        else {
            $ctx.Load($items, "Include(Id, File, FileSystemObjectType, FieldValues)")
        }
        
        $ctx.ExecuteQuery()
        $position = $items.ListItemCollectionPosition
        
        # 使用 StringBuilder 提升大字符串拼接效能
        $sb = New-Object System.Text.StringBuilder
        
        foreach ($item in $items) {
            $totalCount++
            $type = $item.FileSystemObjectType.ToString()
            
            # 1. 處理當前版本 (Current)
            $line = New-Object System.Collections.Generic.List[string]
            $null = $line.Add($item.Id)
            $null = $line.Add("Current")
            $null = $line.Add($type)
            foreach ($f in $fieldNames) { $null = $line.Add((Escape-CsvValue $item[$f])) }
            $null = $sb.AppendLine(($line -join ","))

            # 2. 處理歷史版本 (Versions)
            if ($IncludeVersions -and $type -eq "File" -and $item.File.Versions.Count -gt 0) {
                foreach ($ver in $item.File.Versions) {
                    $vLine = New-Object System.Collections.Generic.List[string]
                    $null = $vLine.Add($item.Id)
                    $null = $vLine.Add($ver.VersionLabel)
                    $null = $vLine.Add("History")
                    foreach ($f in $fieldNames) {
                        # 優先從版本快照找，找不到回填當前值 (某些系統欄位不在版本中)
                        $vVal = if ($ver.FieldValues.ContainsKey($f)) { $ver[$f] } else { $item[$f] }
                        $null = $vLine.Add((Escape-CsvValue $vVal))
                    }
                    $null = $sb.AppendLine(($vLine -join ","))
                }
            }
        }

        # 寫入磁碟並清空緩衝
        if ($sb.Length -gt 0) {
            Add-Content -Path $csvPath -Value $sb.ToString().TrimEnd("`r`n") -Encoding UTF8
        }
        Log-Message "已處理批次，累積項目: $totalCount" "INFO" "Gray"

    } while ($null -ne $position)

    Log-Message "✅ 導出完成: $($library.Title) 共 $totalCount 個主項目" "SUCCESS" "Cyan"
}

# === 主程序 ===
try {
    foreach ($siteUrl in $siteUrls) {
        $script:logFile = Join-Path $outputFolder "Log_$(Get-Date -Format 'yyyyMMdd').log"
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

        $lists = $ctx.Web.Lists
        $ctx.Load($lists)
        $ctx.ExecuteQuery()

        $targetLibraries = $lists | Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden }
        
        foreach ($lib in $targetLibraries) {
            Export-DocumentLibrary -ctx $ctx -library $lib -siteUrl $siteUrl
        }
    }
}
finally {
    if ($ctx) { $ctx.Dispose() }
}