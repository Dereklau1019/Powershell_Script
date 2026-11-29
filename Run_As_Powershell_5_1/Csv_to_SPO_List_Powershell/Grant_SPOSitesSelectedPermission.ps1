# ==================================================================================
# 腳本名稱：Grant-SPOSitesSelectedPermission.ps1
# 功能說明：使用 Microsoft Graph API 為指定的應用程式授予「Sites.Selected」權限。
# 運作邏輯：
#   1. 使用具備高權限的「管理員 App」取得 Access Token。
#   2. 透過網站 URL 查詢 SharePoint Site ID。
#   3. 將「目標 App」加入該網站的權限清單中，並設定角色（Read/Write）。
# ==================================================================================

# === 1. 配置設定 - 請更新以下值 ===
$TenantId = "你的-Tenant-ID"

# [管理員 App] - 必須具備 Microsoft Graph 的 "Sites.FullControl.All" 應用程式權限
$Admin_ClientId = "管理員-App-的-Client-ID"
$Admin_ClientSecret = "管理員-App-的-密鑰"

# [目標 App] - 即將被授予權限存取 SharePoint 的那個 App
$Target_AppId = "目標-App-的-Client-ID"
$Target_AppDisplayName = "目標-App-的顯示名稱"

# [目標網站資訊]
# 格式範例: tenant.sharepoint.com:/sites/YourSitePath
$Target_SiteUrl = "pg6t.sharepoint.com:/sites/MTR-iShare-Dev" 
$PermissionRole = "owner"  # 選項: "read", "write", "owner" , "manage" (依需求選擇適當的權限角色)

# --- 步驟 1: 取得管理員 Access Token ---
Write-Host "--- 正在取得管理員 Access Token ---" -ForegroundColor Cyan

$TokenRequestParams = @{
    grant_type    = "client_credentials"
    client_id     = $Admin_ClientId
    client_secret = $Admin_ClientSecret
    scope         = "https://graph.microsoft.com/.default"
}

$LoginUrl = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"

try {
    $TokenResponse = Invoke-RestMethod -Method Post -Uri $LoginUrl -Body $TokenRequestParams -ContentType "application/x-www-form-urlencoded"
    $AccessToken = $TokenResponse.access_token
    Write-Host "[✓] 成功取得 Access Token" -ForegroundColor Green
}
catch {
    Write-Host "[✗] 取得 Token 失敗，請檢查 Client ID 或 Secret" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit
}

# --- 步驟 2: 查詢 SharePoint 網站的 Site ID ---
Write-Host "`n--- 正在查詢目標網站 ID: $Target_SiteUrl ---" -ForegroundColor Cyan

$Headers = @{
    Authorization  = "Bearer $AccessToken"
    "Content-Type" = "application/json"
}

$SiteLookupUrl = "https://graph.microsoft.com/v1.0/sites/$Target_SiteUrl"

try {
    $SiteInfo = Invoke-RestMethod -Method Get -Uri $SiteLookupUrl -Headers $Headers
    $SiteId = $SiteInfo.id
    Write-Host "[✓] 成功取得 Site ID: $SiteId" -ForegroundColor Green
}
catch {
    Write-Host "[✗] 取得 Site ID 失敗。請確認 URL 格式正確且管理員 App 有權存取該網站。" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Write-Host "提示: URL 格式應為 'domain.sharepoint.com:/sites/sitename'" -ForegroundColor Yellow
    exit
}

# --- 步驟 3: 為目標 App 授予權限 (Sites.Selected) ---
Write-Host "`n--- 正在授予 '$PermissionRole' 權限給目標 App ---" -ForegroundColor Cyan

$PermissionPayload = @{
    roles               = @($PermissionRole)
    grantedToIdentities = @(
        @{
            application = @{
                id          = $Target_AppId
                displayName = $Target_AppDisplayName
            }
        }
    )
} | ConvertTo-Json -Depth 10

$GrantPermissionUrl = "https://graph.microsoft.com/v1.0/sites/$SiteId/permissions"

try {
    $GrantResponse = Invoke-RestMethod -Method Post -Uri $GrantPermissionUrl -Headers $Headers -Body $PermissionPayload
    Write-Host "[✓] 權限授予成功！" -ForegroundColor Green
    Write-Host "`n權限詳情:" -ForegroundColor Cyan
    Write-Host "  權限記錄 ID: $($GrantResponse.id)"
    Write-Host "  賦予角色: $($GrantResponse.roles -join ', ')"
    Write-Host "  目標 App ID: $Target_AppId"
}
catch {
    Write-Host "[✗] 權限授予失敗" -ForegroundColor Red
    if ($_.Exception.Response) {
        $Reader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
        $ErrorDetails = $Reader.ReadToEnd()
        Write-Host "錯誤詳情: $ErrorDetails" -ForegroundColor Red
    }
    exit
}

# --- 步驟 4: 驗證權限狀態 ---
Write-Host "`n--- 正在驗證該網站目前的權限清單 ---" -ForegroundColor Cyan

try {
    $ListPermissionsUrl = "https://graph.microsoft.com/v1.0/sites/$SiteId/permissions"
    $PermissionsList = Invoke-RestMethod -Method Get -Uri $ListPermissionsUrl -Headers $Headers
    
    Write-Host "[✓] 該網站目前的應用程式權限分配:" -ForegroundColor Green
    foreach ($Perm in $PermissionsList.value) {
        if ($Perm.grantedToIdentities) {
            foreach ($Identity in $Perm.grantedToIdentities) {
                if ($Identity.application) {
                    Write-Host "  - App 名稱: $($Identity.application.displayName) | 角色: $($Perm.roles -join ', ')" -ForegroundColor Gray
                }
            }
        }
    }
}
catch {
    Write-Host "⚠️ 無法讀取權限清單進行驗證 (此為選填步驟)。" -ForegroundColor Yellow
}

Write-Host "`n[✓] 全部完成！目標 App 現在可以透過 Sites.Selected 存取該網站。" -ForegroundColor Green