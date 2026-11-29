# ==================================================================================
# 腳本名稱：關聯 SharePoint Hub Site 並保留原站主題
# 功能說明：將指定網站關聯至 Hub Site，但透過參數防止其繼承 Hub 的顏色主題。
# 使用模組：PnP.PowerShell
# ==================================================================================

# --- 1. 參數設定區 ---
$HubSiteUrl = "https://pg6t.sharepoint.com/sites/MTR-iShare-Dev"
$TargetSiteUrl = "https://pg6t.sharepoint.com/sites/MTR-iShare-CommunicationSite"

# 認證資訊 (建議 SPO 環境使用 -Interactive 獲取 MFA 支援，以下保留你的憑據模式)
$SpoAccount = "testing1@pg6t.onmicrosoft.com"
$PlainPassword = "YourPasswordHere" # 請替換為真實密碼
$SecurePassword = $PlainPassword | ConvertTo-SecureString -AsPlainText -Force
$Cred = New-Object System.Management.Automation.PSCredential($SpoAccount, $SecurePassword)

try {
    # --- 2. 連線至目標網站 ---
    Write-Host "正在連線至目標網站: $TargetSiteUrl ..." -ForegroundColor Cyan
    Connect-PnPOnline -Url $TargetSiteUrl -Credentials $Cred -ErrorAction Stop

    # --- 3. 執行關聯動作 ---
    # 說明：
    # -HubSite: 填入中心網站的 URL。
    # -UseHubSiteTheme:$false: 這是核心關鍵！設定為 $false 表示「不要」套用中心網站的主題顏色。
    
    Write-Host "正在建立 Hub Site 關聯 (保留原站主題)..." -ForegroundColor Yellow
    
    # 注意：在某些 PnP 版本中，Add-PnPHubSiteAssociation 建議使用 URL 或 ID
    Add-PnPHubSiteAssociation -Site $TargetSiteUrl `
        -HubSite $HubSiteUrl `
        -UseHubSiteTheme:$false `
        -ErrorAction Stop

    Write-Host "✅ 成功！網站已關聯至中心網站，且成功保留原始主題色彩。" -ForegroundColor Green
}
catch {
    Write-Host "❌ 發生錯誤: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    # 中斷連線釋放資源
    Disconnect-PnPOnline
}