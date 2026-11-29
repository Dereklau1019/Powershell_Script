# ==================================================================================
# 腳本名稱：SharePoint 資料夾內容掃描工具 (PnP 版)
# 功能說明：連線至指定 SPO 網站，遞迴列出特定資料夾路徑下的所有檔案與子目錄。
# ==================================================================================

# --- 1. 定義參數 ---
$siteUrl = "https://pg6t.sharepoint.com/sites/Hayco"
$folderPath = "Shared Documents/PT Activities"

try {
    # --- 2. 連線至 SharePoint Online ---
    # 建議使用 -Interactive 模式，可支援 MFA 並自動處理登入快取
    Write-Host "正在連線至: $siteUrl ..." -ForegroundColor Cyan
    Connect-PnPOnline -Url $siteUrl -Interactive -ErrorAction Stop

    # --- 3. 取得目標資料夾 ---
    # 注意：Get-PnPFolder 建議使用 Site Relative URL
    $targetFolder = Get-PnPFolder -Url $folderPath -ErrorAction SilentlyContinue

    if ($null -eq $targetFolder) {
        Write-Error "❌ 錯誤：找不到資料夾 '$folderPath'，請檢查路徑名稱是否正確。"
        exit
    }

    Write-Host "✅ 成功進入資料夾: $($targetFolder.Name)" -ForegroundColor Green
    Write-Host "----------------------------------------------------------"

    # --- 4. 取得內容 (檔案與子資料夾) ---
    # 使用 Get-PnPFolderItem 獲取當前層級內容
    $items = Get-PnPFolderItem -FolderSiteRelativeUrl $folderPath

    $files = $items | Where-Object { $_.TypedObject -match "File" }
    $subFolders = $items | Where-Object { $_.TypedObject -match "Folder" }

    # --- 5. 顯示結果 ---
    
    # 檔案部分
    Write-Host "`n[檔案清單] (數量: $($files.Count))" -ForegroundColor Yellow
    if ($files.Count -gt 0) {
        foreach ($file in $files) {
            Write-Host " 📄 名稱: $($file.Name)" -ForegroundColor Gray
            Write-Host "    URL : $($file.ServerRelativeUrl)" -ForegroundColor DarkGray
        }
    }
    else {
        Write-Host " - 無檔案" -ForegroundColor DarkGray
    }

    # 子資料夾部分
    Write-Host "`n[子資料夾清單] (數量: $($subFolders.Count))" -ForegroundColor Yellow
    if ($subFolders.Count -gt 0) {
        foreach ($sub in $subFolders) {
            Write-Host " 📁 名稱: $($sub.Name)" -ForegroundColor Gray
            Write-Host "    URL : $($sub.ServerRelativeUrl)" -ForegroundColor DarkGray
        }
    }
    else {
        Write-Host " - 無子資料夾" -ForegroundColor DarkGray
    }

}
catch {
    Write-Host "❌ 執行過程中發生錯誤: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    # --- 6. 斷開連線 ---
    Disconnect-PnPOnline
    Write-Host "`n--- 程序結束 ---" -ForegroundColor Cyan
}