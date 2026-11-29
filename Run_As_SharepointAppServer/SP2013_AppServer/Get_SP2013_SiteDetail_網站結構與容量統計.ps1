# ==================================================================================
# 腳本名稱：SharePoint 2013 網站結構與容量統計報告 (SSOM 版)
# 功能說明：統計指定 Site Collection 及其所有子網站的項目數與儲存空間。
# 注意事項：須在 SharePoint 伺服器上以管理員權限執行。
# ==================================================================================

# 確保加載 SharePoint PowerShell 模組
if ((Get-PSSnapin -Name Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue) -eq $null) {
    Add-PSSnapin Microsoft.SharePoint.PowerShell
}

# === 設定參數 ===
$logFolder = "D:\20250725"
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"
$logFile = Join-Path $logFolder "SP2013_Structure_Log_$dateSuffix.log"
$csvFile = Join-Path $logFolder "SP2013_Structure_Report_$dateSuffix.csv"

$siteUrls = @(
    "http://ishare02.mtr.com.hk/sites/arch",
    "http://ishare02.mtr.com.hk/sites/hr"
)


if (!(Test-Path $logFolder)) { New-Item -Path $logFolder -ItemType Directory -Force | Out-Null }

# === 功能函數 ===
function Log-Message {
    param ([string]$Message, [string]$Level = "INFO", [string]$Color = "White")
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $formatted = "[$timestamp] : [$Level] : $Message"
    Write-Host $formatted -ForegroundColor $Color
    $formatted | Out-File -FilePath $logFile -Append -Encoding UTF8
}

# 遞迴取得所有子網站資訊
function Get-WebDataRecursive {
    param (
        [Microsoft.SharePoint.SPSite]$siteCollection,
        [Microsoft.SharePoint.SPWeb]$currentWeb,
        [int]$level = 0,
        [string]$parentUrl = "N/A"
    )

    try {
        # 統計該 Web 下所有 List 的項目總數
        $totalItems = 0
        foreach ($list in $currentWeb.Lists) {
            if (-not $list.Hidden) { $totalItems += $list.ItemCount }
        }

        # 取得 Site Collection 層級的儲存空間 (注意：Storage 是 Site 層級屬性)
        $sizeInMB = [math]::Round($siteCollection.Usage.Storage / 1MB, 2)

        # 封裝物件
        $data = [pscustomobject]@{
            SiteUrl     = $currentWeb.Url
            SiteTitle   = $currentWeb.Title
            Level       = $level
            ParentUrl   = $parentUrl
            ItemCount   = $totalItems
            TotalSizeMB = $sizeInMB
            Created     = $currentWeb.Created
        }

        # 輸出到 CSV
        $data | Export-Csv -Path $csvFile -NoTypeInformation -Append -Encoding UTF8

        Log-Message "層級[$level] 處理完成: $($currentWeb.Url) (項目: $totalItems)" "INFO" "Gray"

        # 處理子網站 (Sub-webs)
        # 注意：使用 $currentWeb.Webs 會將所有子網站加載到內存，大型環境需謹慎
        $subWebs = $currentWeb.Webs
        foreach ($subWeb in $subWebs) {
            Get-WebDataRecursive -siteCollection $siteCollection -web $subWeb -level ($level + 1) -parentUrl $currentWeb.Url
            $subWeb.Dispose() # 釋放子網站物件，防止 Memory Leak
        }
    }
    catch {
        Log-Message "無法處理網站 $($currentWeb.Url): $($_.Exception.Message)" "ERROR" "Red"
    }
}

# === 主程序 ===
Log-Message "🚀 開始生成網站結構報表..." "INFO" "Cyan"

# 初始化 CSV 標題
$headers = "SiteUrl,SiteTitle,Level,ParentUrl,ItemCount,TotalSizeMB,Created"
$headers | Out-File -FilePath $csvFile -Encoding UTF8

foreach ($url in $siteUrls) {
    $site = $null
    try {
        $site = Get-SPSite $url -ErrorAction Stop
        $rootWeb = $site.RootWeb
        
        Log-Message "正在掃描 Site Collection: $($site.Url)" "INFO" "Yellow"
        
        Get-WebDataRecursive -siteCollection $site -currentWeb $rootWeb -level 0 -parentUrl "Root"
        
        $rootWeb.Dispose()
        Log-Message "✅ 成功完成: $url" "SUCCESS" "Green"
    }
    catch {
        Log-Message "❌ 掃描失敗: $url | 原因: $($_.Exception.Message)" "ERROR" "Red"
    }
    finally {
        if ($site) { $site.Dispose() }
    }
}

Log-Message "🏁 所有任務已完成！報表位置: $csvFile" "SUCCESS" "Cyan"