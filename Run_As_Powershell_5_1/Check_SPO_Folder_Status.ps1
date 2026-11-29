# ==================================================================================
# 腳本名稱：SharePoint 資料夾存在性輪詢檢查工具
# 功能說明：連線至 SPO 並重複檢查特定資料夾是否存在，直到超時或找到為止。
# ==================================================================================

# --- 1. 設定參數區 ---
$siteUrl = "https://pg6t.sharepoint.com/sites/CWMTblog"
$folderServerRelativeUrl = "TestMigration/MyFolder" # 資料夾相對路徑

$maxRetries = 20      # 最大重試次數
$retryInterval = 2    # 每次重試間隔 (秒)
$retryCount = 0       # 初始化計數器

# 認證資訊
$account = "testing1@pg6t.onmicrosoft.com"
$password = ConvertTo-SecureString 'P@ssw0rd' -AsPlainText -Force
$cred = New-Object System.Management.Automation.PSCredential ($account, $password)

# --- 2. 建立連線 (優化：移出迴圈，避免重複登入) ---
try {
    Write-Host "正在連線至 SharePoint Online..." -ForegroundColor Cyan
    # 如果是 SPO 環境且有 MFA，建議改用 Connect-PnPOnline -Url $siteUrl -Interactive
    Connect-PnPOnline -Url $siteUrl -Credentials $cred -ErrorAction Stop
    Write-Host "✅ 連線成功" -ForegroundColor Green
}
catch {
    Write-Warning "❌ 連線失敗：$($_.Exception.Message)"
    exit
}

# --- 3. 進入輪詢檢查迴圈 ---
$folderFound = $false

while ($retryCount -lt $maxRetries) {
    # 嘗試獲取資料夾物件
    $folder = Get-PnPFolder -Url $folderServerRelativeUrl -ErrorAction SilentlyContinue

    if ($null -ne $folder) {
        Write-Host "`n✅ 資料夾已確認存在：$folderServerRelativeUrl" -ForegroundColor Green
        $folderFound = $true
        break # 找到資料夾，跳出迴圈
    } 
    else {
        $retryCount++
        Write-Host "⏳ [第 $retryCount/$maxRetries 次] 資料夾尚未出現，等待 $retryInterval 秒..." -ForegroundColor Yellow
        Start-Sleep -Seconds $retryInterval
    }
}

# --- 4. 最終結果處理 ---
if (-not $folderFound) {
    Write-Host "`n❌ 達到最大重試次數 ($maxRetries)，資料夾仍未出現，請檢查遷移狀態。" -ForegroundColor Red
}

# 斷開連線
Disconnect-PnPOnline