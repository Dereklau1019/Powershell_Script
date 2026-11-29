# ==================================================================================
# 腳本名稱：Graph API CSV to SharePoint List 遷移工具 (正式優化版) 2026-03-18
# 描述：使用 Microsoft Graph API 將 CSV 數據遷移到 SharePoint Online 清單，包含自動欄位建立與批次寫入功能。
# 優化重點：
#   1. 強化系統保留字檢查 (Reserved Fields)
#   2. 修正內部名稱與 CSV 標頭匹配邏輯
#   3. 實施「完成步驟才記錄」日誌機制
# ==================================================================================

# --- 1. 初始化與讀取設定檔 ---
$configPath = "C:\Users\User\Desktop\Project\BSOL SPFx\Run_As_Powershell\Script\Run_As_Powershell_5_1\Sharepoint_Online_Script\Csv_to_SPO_List_PS7_1\config.json"

if (-not (Test-Path $configPath)) { throw "❌ 找不到設定檔 config.json" }

try {
    $config = Get-Content -Raw $configPath -ErrorAction Stop | ConvertFrom-Json
}
catch {
    throw "❌ 無法解析 config.json: $($_.Exception.Message)"
}

$tenantId = $config.SharePoint.TenantId
$clientId = $config.SharePoint.ClientId
$clientSecret = $config.SharePoint.ClientSecret
$siteUrl = $config.SharePoint.SiteUrl 
$listName = $config.SharePoint.ListName
$csvPath = $config.Data.CsvPath
$logFolder = $config.Data.LogPath

# --- 2. 日誌系統 ---
if (-not (Test-Path $logFolder)) { New-Item -ItemType Directory -Path $logFolder -Force }
$logPath = Join-Path $logFolder ("Graph_Migration_Log_{0}.txt" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

function Write-Log {
    param([string]$Message, [string]$Color = "White")
    $timestamp = Get-Date -Format "HH:mm:ss"
    $logEntry = "[$timestamp] $Message"
    Write-Host $logEntry -ForegroundColor $Color
    try { Add-Content -Path $logPath -Value $logEntry -Encoding utf8 } catch {}
}

# --- 3. 獲取 Microsoft Graph 存取令牌 ---
Write-Log "正在連線至 Microsoft Graph..." "Cyan"
$authBody = @{
    client_id     = $clientId
    scope         = "https://graph.microsoft.com/.default"
    client_secret = $clientSecret
    grant_type    = "client_credentials"
}

try {
    $tokenResponse = Invoke-RestMethod -Uri "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token" -Method Post -Body $authBody -TimeoutSec 30
    $headers = @{ 
        "Authorization" = "Bearer $($tokenResponse.access_token)"
        "Content-Type"  = "application/json" 
    }
    Write-Log "✅ 驗證完成，存取令牌已獲取。" "Green"
}
catch {
    Write-Log "❌ 身份驗證失敗: $($_.Exception.Message)" "Red"
    return
}

# 取得 Site ID
$uri = New-Object System.Uri($siteUrl)
$siteApiUrl = "https://graph.microsoft.com/v1.0/sites/$($uri.Host):$($uri.AbsolutePath.TrimEnd('/'))"
$siteId = (Invoke-RestMethod -Uri $siteApiUrl -Headers $headers).id
Write-Log "✅ 已成功定位站點 ID: $siteId" "Green"

# --- 4. 驗證清單與 CSV ---
$csvData = Import-Csv -Path $csvPath
$csvHeaders = $csvData[0].PSObject.Properties.Name

$listCheckUrl = "https://graph.microsoft.com/v1.0/sites/$siteId/lists?`$filter=displayName eq '$listName'"
$searchResult = Invoke-RestMethod -Uri $listCheckUrl -Headers $headers

if ($searchResult.value.Count -eq 0) {
    Write-Log "❌ 錯誤: 找不到清單 [$listName]。" "Red"
    return 
}
$targetList = $searchResult.value[0]
Write-Log "✅ 目標清單 [$listName] 驗證通過。" "Green"

# --- 5. 系統保留字定義 ---
# $reservedFields: 建立欄位階段時排除。
# $systemReservedFields: 寫入數據階段時排除（包含唯讀欄位）。
$reservedFields = @("Author", "Editor", "Created", "Modified", "ID", "GUID", "UniqueId", "Title", "Attachments")
$systemReservedFields = @(
    "_UIVersionString",
    "FolderChildCount",
    "FolderItemCount",
    "ItemChildCount",
    "Author", 
    "Editor",
    "Created", 
    "Modified", 
    "ID", 
    "GUID", 
    "UniqueId", 
    "Title", 
    "Attachments", 
    "ContentType", 
    "FileRef", 
    "FileDirRef", 
    "FileLeafRef", 
    "FileSizeDisplay", 
    "FileSystemObjectType")

# --- 6. 自動建立缺失欄位 ---
Write-Log "--- 開始檢查 CSV 欄位與目標清單配置 ---" "Cyan"
$colsUrl = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$($targetList.id)/columns"
$existingCols = (Invoke-RestMethod -Uri $colsUrl -Headers $headers).value.name

foreach ($col in $csvHeaders) {
    # 名稱清理與截斷
    $tempName = $col -replace 'Author', 'FileCreatedBy'
    $internalName = "pgSQL_" + $tempName
    if ($internalName.Length -gt 32) { $internalName = $internalName.Substring(0, 32) }
    
    # 檢查排除條件
    if ($col -eq "Title" -or ($existingCols -contains $internalName) -or ($reservedFields -contains $col)) {
        continue 
    }

    Write-Log "發現新欄位，正在建立: $col ($internalName)" "Yellow"
    $newColBody = @{
        name        = $internalName; 
        displayName = $col; 
        text        = @{ allowMultipleLines = $true }
    } | ConvertTo-Json

    try {
        Invoke-RestMethod -Uri $colsUrl -Method Post -Headers $headers -Body $newColBody | Out-Null
        Write-Log "✅ 步驟完成：欄位 [$col] 已同步。" "Green"
        Start-Sleep -Milliseconds 600
    }
    catch {
        Write-Log "⚠️ 警告：建立欄位 $col 失敗: $($_.Exception.Message)" "Red"
    }
}

# --- 7. 資料批次寫入 ---
$spColumns = (Invoke-RestMethod -Uri $colsUrl -Headers $headers).value.name
$counter = 0
$batchRequests = @()

Write-Log "🚀 開始批次數據遷移 (Batch Size: 20)..." "Cyan"

foreach ($row in $csvData) {
    $fields = @{}
    foreach ($prop in $row.PSObject.Properties) {
        $csvColName = $prop.Name
        $csvValue = $prop.Value

        # 1. 基本排除
        if ($systemReservedFields -contains $csvColName -or [string]::IsNullOrWhiteSpace($csvValue)) { continue }

        # 2. 匹配內部名稱
        $tempClean = $csvColName
        $pgName = "pgSQL_" + $tempClean
        if ($pgName.Length -gt 32) { $pgName = $pgName.Substring(0, 32) }

        $internalKey = if ($spColumns -contains $csvColName) { $csvColName } 
        elseif ($spColumns -contains $pgName) { $pgName } 
        else { $null }

        # 3. 雙重檢查確保 internalKey 不在系統保留名單中
        if ($internalKey -and -not ($systemReservedFields -contains $internalKey)) {
            $fields.$internalKey = $csvValue
        }
    }

    if ($fields.Count -eq 0) { continue }

    $batchRequests += @{
        id      = [guid]::NewGuid().ToString()
        method  = "POST"
        url     = "sites/$siteId/lists/$($targetList.id)/items"
        body    = @{ fields = $fields }
        headers = @{ "Content-Type" = "application/json" }
    }
    $counter++

    if ($batchRequests.Count -eq 20 -or $counter -eq $csvData.Count) {
        $batchPayload = @{ requests = $batchRequests } | ConvertTo-Json -Depth 10
        try {
            $batchResponse = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/`$batch" -Method Post -Headers $headers -Body $batchPayload -ErrorAction Stop
            
            $errors = $batchResponse.responses | Where-Object { $_.status -ge 400 }
            if ($errors) {
                foreach ($err in $errors) { Write-Log "❌ 子項目錯誤: $($err.body.error.message)" "Red" }
            }
            elseif ($counter % 100 -eq 0 -or $counter -eq $csvData.Count) {
                $percent = [Math]::Round(($counter / $csvData.Count) * 100, 1)
                Write-Log "📈 遷移進度: $counter / $($csvData.Count) ($percent%)" "Magenta"
            }
        }
        catch {
            Write-Log "❌ 批次提交崩潰：$($_.Exception.Message)" "Red"
        }
        $batchRequests = @()
    }
}

Write-Log "🎉 遷移作業全部完成！" "Green"