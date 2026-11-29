# ==================================================================================
# Graph API CSV to SharePoint List 遷移工具 (進階優化版)
# 新增功能：
# 1. List 不存在自動建立
# 2. 使用前300筆資料推斷欄位型別
# ==================================================================================

# --- 1. 初始化 ---
$configPath = "C:\Users\User\Desktop\Project\...\config.json"

if (-not (Test-Path $configPath)) { throw "❌ 找不到設定檔 config.json" }

$config = Get-Content -Raw $configPath | ConvertFrom-Json

$tenantId = $config.SharePoint.TenantId
$clientId = $config.SharePoint.ClientId
$clientSecret = $config.SharePoint.ClientSecret
$siteUrl = $config.SharePoint.SiteUrl 
$listName = $config.SharePoint.ListName
$csvPath = $config.Data.CsvPath
$logFolder = $config.Data.LogPath

# --- 2. Log ---
if (-not (Test-Path $logFolder)) { New-Item -ItemType Directory -Path $logFolder -Force }
$logPath = Join-Path $logFolder ("Log_{0}.txt" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

function Write-Log {
    param([string]$Message, [string]$Color = "White")
    $time = Get-Date -Format "HH:mm:ss"
    $msg = "[$time] $Message"
    Write-Host $msg -ForegroundColor $Color
    Add-Content -Path $logPath -Value $msg -Encoding utf8
}

# --- 3. Auth ---
Write-Log "連線 Graph..." "Cyan"

$token = Invoke-RestMethod -Uri "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token" `
    -Method Post `
    -Body @{
    client_id     = $clientId
    scope         = "https://graph.microsoft.com/.default"
    client_secret = $clientSecret
    grant_type    = "client_credentials"
}

$headers = @{
    Authorization  = "Bearer $($token.access_token)"
    "Content-Type" = "application/json"
}

# --- 4. Site ---
$uri = New-Object System.Uri($siteUrl)
$siteId = (Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/sites/$($uri.Host):$($uri.AbsolutePath)" -Headers $headers).id

Write-Log "Site ID: $siteId" "Green"

# --- 5. CSV ---
$csvData = Import-Csv $csvPath
$csvHeaders = $csvData[0].PSObject.Properties.Name

# --- 6. List Check / Create ---
$listUrl = "https://graph.microsoft.com/v1.0/sites/$siteId/lists?`$filter=displayName eq '$listName'"
$listResult = Invoke-RestMethod -Uri $listUrl -Headers $headers

if ($listResult.value.Count -eq 0) {

    Write-Log "⚠️ List 不存在，建立中..." "Yellow"

    $createBody = @{
        displayName = $listName
        list        = @{ template = "genericList" }
    } | ConvertTo-Json -Depth 5

    $targetList = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/lists" `
        -Method Post -Headers $headers -Body $createBody

    Write-Log "✅ List 已建立" "Green"
}
else {
    $targetList = $listResult.value[0]
    Write-Log "✅ List 已存在" "Green"
}

# --- 7. 型別推斷 ---
function Detect-ColumnType {
    param($values)

    $sample = $values | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 300

    if ($sample.Count -eq 0) { return "text" }

    $numCount = 0
    $dateCount = 0
    $boolCount = 0

    foreach ($v in $sample) {

        # Number
        if ($v -match '^-?\d+(\.\d+)?$') { $numCount++ }

        # Date（修正 TryParse 問題）
        $parsedDate = New-Object datetime
        if ([datetime]::TryParse($v, [ref]$parsedDate)) {
            $dateCount++
        }

        # Boolean
        if ($v.ToString().ToLower() -in @("true", "false", "0", "1", "yes", "no")) {
            $boolCount++
        }
    }

    $threshold = [math]::Ceiling($sample.Count * 0.8)

    if ($numCount -ge $threshold) { return "number" }
    if ($dateCount -ge $threshold) { return "dateTime" }
    if ($boolCount -ge $threshold) { return "boolean" }

    return "text"
}

# --- 8. 建立欄位 ---
$colsUrl = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$($targetList.id)/columns"
$existingCols = (Invoke-RestMethod -Uri $colsUrl -Headers $headers).value.name

foreach ($col in $csvHeaders) {

    if ($col -eq "Title") { continue }

    $internalName = "pgSQL_" + $col
    if ($internalName.Length -gt 32) { $internalName = $internalName.Substring(0, 32) }

    if ($existingCols -contains $internalName) { continue }

    $values = $csvData | Select-Object -ExpandProperty $col
    $type = Detect-ColumnType $values

    Write-Log "建立欄位: $col ($type)" "Yellow"

    switch ($type) {
        "number" {
            $body = @{
                name        = $internalName
                displayName = $col
                number      = @{}
            }
        }
        "dateTime" {
            $body = @{
                name        = $internalName
                displayName = $col
                dateTime    = @{ displayAs = "default" }
            }
        }
        "boolean" {
            $body = @{
                name        = $internalName
                displayName = $col
                boolean     = @{}
            }
        }
        default {
            $body = @{
                name        = $internalName
                displayName = $col
                text        = @{ allowMultipleLines = $true }
            }
        }
    }

    Invoke-RestMethod -Uri $colsUrl -Method Post -Headers $headers -Body ($body | ConvertTo-Json -Depth 5)
}

# --- 9. 批次寫入（修正版） ---
$spColumns = (Invoke-RestMethod -Uri $colsUrl -Headers $headers).value

# 建立欄位型別對照表
$columnTypeMap = @{}
foreach ($col in $spColumns) {
    if ($col.text) { $columnTypeMap[$col.name] = "text" }
    elseif ($col.number) { $columnTypeMap[$col.name] = "number" }
    elseif ($col.dateTime) { $columnTypeMap[$col.name] = "dateTime" }
    elseif ($col.boolean) { $columnTypeMap[$col.name] = "boolean" }
}

$batch = @()
$count = 0

function Send-Batch {
    param($batchData)

    if ($batchData.Count -eq 0) { return }

    $payload = @{ requests = $batchData } | ConvertTo-Json -Depth 10

    try {
        $res = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/`$batch" `
            -Method Post -Headers $headers -Body $payload

        $errors = $res.responses | Where-Object { $_.status -ge 400 }
        if ($errors) {
            foreach ($e in $errors) {
                Write-Log "❌ 寫入錯誤: $($e.body.error.message)" "Red"
            }
        }
    }
    catch {
        Write-Log "❌ Batch 失敗: $($_.Exception.Message)" "Red"
    }
}

foreach ($row in $csvData) {

    $fields = @{}

    foreach ($p in $row.PSObject.Properties) {

        if ([string]::IsNullOrWhiteSpace($p.Value)) { continue }

        $name = "pgSQL_" + $p.Name
        if ($name.Length -gt 32) { $name = $name.Substring(0, 32) }

        if (-not $columnTypeMap.ContainsKey($name)) { continue }

        $type = $columnTypeMap[$name]
        $value = $p.Value

        # 🔥 型別轉換（關鍵）
        switch ($type) {

            "number" {
                if ($value -match '^-?\d+(\.\d+)?$') {
                    $fields[$name] = [double]$value
                }
            }

            "boolean" {
                $fields[$name] = $value.ToLower() -in @("true", "1", "yes")
            }

            "dateTime" {
                $parsed = New-Object datetime
                if ([datetime]::TryParse($value, [ref]$parsed)) {
                    $fields[$name] = $parsed.ToString("o") # ISO 8601
                }
            }

            default {
                $fields[$name] = $value
            }
        }
    }

    # 👉 Title fallback（避免失敗）
    if (-not $fields.ContainsKey("Title")) {
        $fields["Title"] = "Item $count"
    }

    if ($fields.Count -eq 0) { continue }

    $batch += @{
        id      = [guid]::NewGuid().ToString()
        method  = "POST"
        url     = "/sites/$siteId/lists/$($targetList.id)/items"   # ✅ 修正
        headers = @{ "Content-Type" = "application/json" }
        body    = @{ fields = $fields }
    }

    $count++

    if ($batch.Count -eq 20) {
        Send-Batch $batch
        $batch = @()
        Write-Log "已寫入 $count 筆" "Magenta"
    }
}

# ✅ 最後補送（關鍵）
Send-Batch $batch

Write-Log "🎉 完成 (總筆數: $count)" "Green"