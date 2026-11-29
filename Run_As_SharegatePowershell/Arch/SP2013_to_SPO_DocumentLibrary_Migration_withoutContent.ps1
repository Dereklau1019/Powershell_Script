# 載入 ShareGate PowerShell 模組
Import-Module ShareGate

# ========== 設定路徑與參數 ==========
$SourceSiteUrl = "https://pg6t.sharepoint.com/sites/CWMTblog"
$DestinationSiteUrl = "https://pg6t.sharepoint.com/sites/wearecapitalworks"
$SourceLibrary = "TestMigration"
$copysettings = New-CopySettings -OnWarning Continue -OnError Skip -OnSiteObjectExists Skip -OnContentItemExists IncrementalUpdate

# ========== 建立連線 ==========
Write-Host "🔗 正在建立網站連線..." -ForegroundColor Cyan
$SourceSite = Connect-Site -Url $SourceSiteUrl -Browser
$DestinationSite = Connect-Site -Url $DestinationSiteUrl -Browser

# ========== 取得來源與目標文件庫 ==========
Write-Host "📦 正在取得文件庫資訊..." -ForegroundColor Cyan

# 取得來源文件庫
$sourceListToCopy = Get-List -Site $SourceSite -Name $SourceLibrary
if (-not $sourceListToCopy) {
    Write-Host "❌ 找不到來源文件庫：$SourceLibrary" -ForegroundColor Red
    return
}

Write-Host "✅ 成功取得來源文件庫：$SourceLibrary" -ForegroundColor Green

# ========== 執行整個文件庫遷移 ==========
Write-Host "🚚 開始執行文件庫骨架遷移..." -ForegroundColor Cyan

# 使用 Copy-List 直接遷移整個文件庫
$result = Copy-List `
    -SourceSite $SourceSite `
    -DestinationSite $DestinationSite `
    -Name $SourceLibrary `
    -VersionLimit 5 `
    -ForceNewListExperience `
    -NoContent `
    -CopySettings $copysettings

Write-Host "✅ 文件庫骨架遷移成功完成！" -ForegroundColor Green
#=========== 完成了文件庫骨架遷移 =====================
        