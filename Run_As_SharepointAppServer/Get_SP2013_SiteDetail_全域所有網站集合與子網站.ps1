# ==================================================================================
# 腳本名稱：Scan_SP2013_AllSiteList.ps1
# 功能說明：掃描 SharePoint 全域所有網站集合與子網站，產出詳細清單報表。
# 優化項目：採用 List 對象提升處理速度、強化記憶體管理、修正容量讀取邏輯。
# ==================================================================================

# 確保載入 SharePoint PowerShell 模組
if ((Get-PSSnapin -Name Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue) -eq $null) {
    Add-PSSnapin Microsoft.SharePoint.PowerShell
}

# --- 參數設定 ---
$csvPath = "C:\SP2013_SiteInventory_Report_$(Get-Date -Format 'yyyyMMdd').csv"

# 使用 Generic List 以獲得比普通陣列更快的處理效能
$results = New-Object System.Collections.Generic.List[PSCustomObject]

Write-Host "🚀 開始掃描所有網站集合，請稍候..." -ForegroundColor Cyan

# --- 開始遍歷所有 Site Collection ---
# 使用 SPAssignment 管理記憶體釋放，防止 Server 資源耗盡
$spAssignment = Start-SPAssignment

try {
    # 遍歷 Farm 中所有的 Site Collections
    foreach ($site in Get-SPSite -Limit All -AssignmentCollection $spAssignment) {
        
        # 1. 計算 Site Collection 總大小 (MB)
        $sizeMB = [math]::Round($site.Usage.Storage / 1MB, 2)

        # 2. 獲取主要擁有者 (Primary Owner)
        $primaryOwner = "$($site.Owner.DisplayName) ($($site.Owner.LoginName))"

        # 3. 獲取根網站 (Root Web) 資料
        $rootWeb = $site.RootWeb
        
        # 將 Site Collection 資訊存入清單
        $results.Add([PSCustomObject]@{
                "網址 (Url)"         = $site.Url
                "標題 (Title)"       = $rootWeb.Title
                "層級 (Level)"       = "網站集合 (Site Collection)"
                "擁有者 (Owner)"      = $primaryOwner
                "建立時間 (Created)"   = $rootWeb.Created
                "容量 (TotalSizeMB)" = $sizeMB
                "父網站網址"            = "N/A (Root)"
            })

        # 4. 遍歷該網站集合內的所有子網站 (Subsites)
        foreach ($web in $site.AllWebs) {
            # 排除根網站，因為上面已經記錄過了
            if ($web.IsRootWeb -eq $false) {
                
                # 獲取子網站的擁有者群組名稱 (若無則顯示 N/A)
                $ownerGroup = $web.AssociatedOwnerGroup
                $ownerDisplayName = if ($ownerGroup -ne $null) { $ownerGroup.Name } else { "繼承或未設定" }

                # 將子網站資訊存入清單
                $results.Add([PSCustomObject]@{
                        "網址 (Url)"         = $web.Url
                        "標題 (Title)"       = $web.Title
                        "層級 (Level)"       = "子網站 (Subsite)"
                        "擁有者 (Owner)"      = $ownerDisplayName
                        "建立時間 (Created)"   = $web.Created
                        "容量 (TotalSizeMB)" = "N/A (計算於 Site 層級)"
                        "父網站網址"            = $web.ParentWeb.Url
                    })
            }
            
            # 手動釋放子網站物件，避免大型 Site Collection 導致內存溢出
            $web.Dispose()
        }
        
        Write-Host "已處理: $($site.Url)" -ForegroundColor Gray
    }

    # --- 匯出資料 ---
    if ($results.Count -gt 0) {
        # 依網址排序並導出 CSV
        $results | Sort-Object "網址 (Url)" | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
        Write-Host "`n✅ 掃描完成！報告已匯出至: $csvPath" -ForegroundColor Green
    }
    else {
        Write-Host "`n⚠️ 未發現任何站點資料。" -ForegroundColor Yellow
    }

}
catch {
    Write-Host "`n❌ 發生嚴重錯誤: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    # 釋放所有被追蹤的物件
    Stop-SPAssignment $spAssignment
}