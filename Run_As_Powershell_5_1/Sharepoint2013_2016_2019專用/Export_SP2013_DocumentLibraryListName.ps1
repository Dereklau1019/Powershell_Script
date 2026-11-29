# ==================================================================================
# 腳本名稱：ExportAllLists_Optimized.ps1 (可成功在Powershell 5.1執行)
# 功能說明：自動掃描多個網站，導出所有非系統內建之清單與文件庫清冊。
# 優化項目：採用 List 對象提升效能、加入項目數與最後修改時間資訊、增加資源回收。
# ==================================================================================

# === 載入 SharePoint CSOM 組件 ===
$dllPaths = @(
    "\\TWDISHA102V\Shared\Insight Migration Document\ISAPI\Microsoft.SharePoint.Client.dll",
    "\\TWDISHA102V\Shared\Insight Migration Document\ISAPI\Microsoft.SharePoint.Client.Runtime.dll"
)
foreach ($path in $dllPaths) {
    if (Test-Path $path) { Add-Type -Path $path }
}

# === 參數設定 ===
$siteUrls = @(
    "http://ishare02.mtr.com.hk/s/pt",
    "http://ishare02.mtr.com.hk/s/abc"
)
$outputFolder = "\\TWDISHA102V\Shared\Insight Migration Document\iShare_SP2013_SIT"
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"

# === 初始化輸出與日誌 ===
if (!(Test-Path $outputFolder)) { New-Item -Path $outputFolder -ItemType Directory | Out-Null }
$logFile = Join-Path $outputFolder ("Audit_Log_$dateSuffix.log")

function Log-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formattedMessage = "[$timestamp] : [$level] : $message"
    Write-Host $formattedMessage -ForegroundColor $color
    Add-Content -Path $logFile -Value $formattedMessage -Encoding UTF8
}

# === 核心掃描循環 ===
foreach ($siteUrl in $siteUrls) {
    Log-Message "🚀 正在連線並掃描網站: $siteUrl" "INFO" "Cyan"

    try {
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

        # 預加載所有清單並包含關鍵屬性（提升效能，減少來回查詢）
        $lists = $ctx.Web.Lists
        $ctx.Load($lists, "Include(Title, Hidden, IsCatalog, BaseTemplate, BaseType, ItemCount, LastItemModifiedDate, Id)")
        $ctx.ExecuteQuery()

        # 使用 Generic.List 以提升大數據量下的運算效能
        $listInventory = New-Object System.Collections.Generic.List[PSObject]

        foreach ($list in $lists) {
            # 過濾條件：隱藏清單、特定類別或系統模板 (544:MicroFeed, 850:PageLib 等)
            if ($list.Hidden -or $list.IsCatalog -or ($list.BaseTemplate -in @(544, 545, 546, 548, 850, 115))) {
                continue
            }

            $listInventory.Add([PSCustomObject]@{
                    ScanTime        = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                    SiteURL         = $siteUrl
                    ListTitle       = $list.Title
                    ListID          = $list.Id
                    BaseType        = $list.BaseType
                    Template        = $list.BaseTemplate
                    ItemCount       = $list.ItemCount
                    LastModified    = $list.LastItemModifiedDate.ToString("yyyy-MM-dd HH:mm:ss")
                    MigrationStatus = "Pending"  # 供後續遷移規劃標註使用
                })
        }

        # 導出單獨的網站報表
        if ($listInventory.Count -gt 0) {
            $safeName = ($siteUrl -replace 'https?://', '' -replace '[^a-zA-Z0-9]', '_').Trim('_')
            $reportPath = Join-Path $outputFolder ("Report_Inventory_${safeName}_$dateSuffix.csv")
            
            $listInventory | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
            Log-Message "✅ 成功匯出 $($listInventory.Count) 個業務清單: $reportPath" "SUCCESS" "Green"
        }
        else {
            Log-Message "⚠️ 該網站未發現符合條件的業務清單。" "WARNING" "Yellow"
        }

    }
    catch {
        Log-Message "❌ 無法處理網站 $siteUrl : $($_.Exception.Message)" "ERROR" "Red"
    }
    finally {
        if ($ctx) { $ctx.Dispose() } # 釋放連線資源
    }
}

Log-Message "🏁 所有網站掃描完成。" "INFO" "White"