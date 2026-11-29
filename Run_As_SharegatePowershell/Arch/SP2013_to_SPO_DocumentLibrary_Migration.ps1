# 載入 ShareGate PowerShell 模組
Import-Module ShareGate

# ========== 設定路徑與參數 ==========
$SourceSiteUrl = "https://pg6t.sharepoint.com/sites/CWMTblog"
$DestinationSiteUrl = "https://pg6t.sharepoint.com/sites/wearecapitalworks"

$SourceLibrary = "TestMigration"

$copysettings = New-CopySettings -OnWarning Continue -OnError Skip -OnSiteObjectExists Skip -OnContentItemExists IncrementalUpdate

# 建立 Migration Log 資料夾（如果不存在）
$logFolder = "C:\Users\User\Desktop\Report"
if (-not (Test-Path -Path $logFolder)) {
    New-Item -ItemType Directory -Path $logFolder -Force | Out-Null
    Write-Host "📁 文件夾不存在，已建立資料夾：$logFolder" -ForegroundColor Green
}

# 建立 Running History Log CSV 檔案路徑與變數
$timestamp = Get-Date -Format "yyyyMMdd"
$logPath = "$logFolder\migration_log_$timestamp.csv"
$sessionLogPath = "$logFolder\session_log_$timestamp.xml"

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
Write-Host "🚚 開始執行整個文件庫遷移..." -ForegroundColor Cyan

$maxRetries = 3
$attempt = 0
$success = $false
$lastError = ""

while (-not $success -and $attempt -lt $maxRetries) {
    try {
        $attempt++
        Write-Host "🔄 [第 $attempt 次嘗試] 執行文件庫遷移..." -ForegroundColor Cyan

        # 使用 Copy-List 直接遷移整個文件庫
        $result = Copy-List -SourceSite $SourceSite -DestinationSite $DestinationSite -Name $SourceLibrary -VersionLimit 5 -ForceNewListExperience -CopySettings $copysettings
        $success = $true

        Write-Host "✅ 文件庫遷移成功完成！" -ForegroundColor Green
        
        # 顯示遷移結果摘要
        if ($result) {
            Write-Host "📊 遷移結果摘要：" -ForegroundColor Yellow
            Write-Host "   • 來源文件庫：$($sourceListToCopy.Title)" -ForegroundColor Gray
            Write-Host "   • 目標文件庫：$($destinationList.Title)" -ForegroundColor Gray
            Write-Host "   • 遷移狀態：成功" -ForegroundColor Green
        }

    }
    catch {
        $lastError = $_.Exception.Message
        Write-Host "⚠️ 遷移失敗 (第 $attempt 次)：$lastError" -ForegroundColor Yellow
        
        if ($attempt -lt $maxRetries) {
            Write-Host "⏳ 等待 10 秒後重試..." -ForegroundColor Gray
            Start-Sleep -Seconds 10
        }
    }
}

# ========== 處理遷移結果 ==========
if ($success) {
    # 成功紀錄
    $logEntry = [PSCustomObject]@{
        Timestamp = (Get-Date).ToString("s")
        SourceSite = $SourceSiteUrl
        DestinationSite = $DestinationSiteUrl
        SourceLibrary = $SourceLibrary
        DestinationLibrary = $SourceLibrary
        Status = "Success"
        Attempts = $attempt
        ErrorMessage = ""
        MigrationMethod = "Copy-List (Bulk)"
    }
    
    Write-Host "🎉 整個文件庫遷移成功完成！" -ForegroundColor Green
} else {
    # 失敗紀錄
    $logEntry = [PSCustomObject]@{
        Timestamp = (Get-Date).ToString("s")
        SourceSite = $SourceSiteUrl
        DestinationSite = $DestinationSiteUrl
        SourceLibrary = $SourceLibrary
        DestinationLibrary = $SourceLibrary
        Status = "Failed"
        Attempts = $attempt
        ErrorMessage = $lastError
        MigrationMethod = "Copy-List (Bulk)"
    }
    
    Write-Host "❌ 文件庫遷移最終失敗：$lastError" -ForegroundColor Red
}

# ========== 寫入 Log ==========
$logEntry | Export-Csv -Path $logPath -NoTypeInformation -Encoding UTF8
Write-Host "📝 遷移歷史記錄已儲存到：$logPath" -ForegroundColor Yellow

# ========== 取得並顯示遷移統計 ==========
try {
     Write-Host "📊 遷移統計：" -ForegroundColor Yellow
    Write-Host "   • 目標文件庫項目數量：$itemCount" -ForegroundColor Gray
    Write-Host "   • 遷移方法：整個文件庫遷移 (Copy-List)" -ForegroundColor Gray
    Write-Host "   • 完成時間：$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Gray
}
catch {
    Write-Host "⚠️ 無法取得遷移統計：$($_.Exception.Message)" -ForegroundColor Yellow
}

Write-Host "🏁 腳本執行完成！" -ForegroundColor Green