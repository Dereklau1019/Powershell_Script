# 2. 連接到 SharePoint Online 管理中心
$adminUrl = "https://pg6t-admin.sharepoint.com/"
$siteUrl = "https://pg6t.sharepoint.com/sites/Smartbox-Premium-Demo-SPSE"

Write-Host "正在連接到 SharePoint Online 管理中心..." -ForegroundColor Yellow
Connect-SPOService -Url $adminUrl

# 3. 為 site collection 啟用 App Catalog
Write-Host "正在為 site collection 啟用 App Catalog..." -ForegroundColor Yellow
try {
    Add-SPOSiteCollectionAppCatalog -Site $siteUrl
    Write-Host "✅ App Catalog 已成功啟用!" -ForegroundColor Green
} catch {
    Write-Host "❌ 啟用 App Catalog 時發生錯誤: $($_.Exception.Message)" -ForegroundColor Red
}

# 4. 中斷連接
Disconnect-SPOService
Write-Host "已中斷 SharePoint Online 連接" -ForegroundColor Gray