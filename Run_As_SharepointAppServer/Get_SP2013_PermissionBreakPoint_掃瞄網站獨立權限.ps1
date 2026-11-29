# ==================================================================================
# 腳本名稱：SharePoint 多網站集合權限獨立物件審計工具
# 功能描述：遍歷指定的 Site Collections，找出所有打破繼承 (Unique Permissions) 的
#           網站、列表、資料夾及項目，並匯出 CSV 報表。
# 執行環境：SharePoint Server 本機 PowerShell (管理員權限)
# ==================================================================================

# 確保載入 SharePoint 指令集
Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue

# === 1. 參數與路徑設定 ===
$siteUrls = @(
    "https://yoursharepointsite1",
    "https://yoursharepointsite2"
)

# 使用 Generic List 提升大數據量下的陣列處理效能 (避免 += 造成的記憶體複製)
$allResults = New-Object System.Collections.Generic.List[PSCustomObject]
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$outputCsv = "PermissionAudit_Unique_${timestamp}.csv"
$logFile = "AuditLog_${timestamp}.log"

# === 2. 工具函數：日誌記錄 ===
function Write-Log($msg, $color = "White") {
    $time = Get-Date -Format 'HH:mm:ss'
    $formattedMsg = "[$time] $msg"
    Write-Host $formattedMsg -ForegroundColor $color
    $formattedMsg | Out-File -FilePath $logFile -Append -Encoding UTF8
}

# === 3. 核心掃描邏輯 ===
foreach ($siteUrl in $siteUrls) {
    Write-Log "========== 開始掃描網站集合: $siteUrl ==========" "Magenta"
    
    # 使用 Start-SPAssignment 確保物件被正確釋放，避免記憶體溢出
    $spAssignment = Start-SPAssignment
    try {
        $site = Get-SPSite -Identity $siteUrl -AssignmentCollection $spAssignment
        
        # 遍歷網站集合內的所有子網站 (AllWebs)
        foreach ($web in $site.AllWebs) {
            try {
                Write-Log "正在檢查網站路徑: $($web.Url)" "Cyan"
                
                # --- A. 檢查網站層級 (Web Level) ---
                if ($web.HasUniqueRoleAssignments) {
                    $allResults.Add([PSCustomObject]@{
                            SiteCollection = $site.Url
                            Url            = $web.Url
                            ObjectType     = "網站 (Web)"
                            Title          = $web.Title
                            ParentInfo     = "N/A (Root)"
                        })
                }

                # --- B. 檢查列表與文件庫 (List Level) ---
                foreach ($list in $web.Lists) {
                    # 跳過系統隱藏的列表 (如樣板、系統目錄)
                    if ($list.Hidden) { continue }

                    if ($list.HasUniqueRoleAssignments) {
                        $allResults.Add([PSCustomObject]@{
                                SiteCollection = $site.Url
                                Url            = "$($web.Url)/$($list.RootFolder.Url)"
                                ObjectType     = "列表/文件庫 (List)"
                                Title          = $list.Title
                                ParentInfo     = "網站: $($web.Title)"
                            })
                    }

                    # --- C. 檢查內容項目 (Folder & Item Level) ---
                    # 只有當列表內有項目時才進行深度遞迴，以節省時間
                    if ($list.ItemCount -gt 0) {
                        # 警告：若項目數量極大 (如超過 5000)，此循環可能耗時較長
                        foreach ($item in $list.Items) {
                            if ($item.HasUniqueRoleAssignments) {
                                # 判斷是資料夾還是單一檔案/項目
                                $type = if ($item.Folder -ne $null) { "資料夾 (Folder)" } else { "項目 (Item)" }
                                
                                $allResults.Add([PSCustomObject]@{
                                        SiteCollection = $site.Url
                                        Url            = "$($web.Url)/$($item.Url)"
                                        ObjectType     = $type
                                        Title          = $item.Name
                                        ParentInfo     = "列表: $($list.Title)"
                                    })
                            }
                        }
                    }
                }
            }
            catch {
                Write-Log "檢查 Web 時出錯 [$($web.Url)]: $($_.Exception.Message)" "Red"
            }
            finally {
                # 顯式釋放 Web 物件，這在處理大批量 AllWebs 時至關重要
                $web.Dispose()
            }
        }
    }
    catch {
        Write-Log "無法連線或處理網站集合 [$siteUrl]: $($_.Exception.Message)" "Red"
    }
    finally {
        # 停止賦值追蹤並釋放所有由 SPAssignment 管理的物件
        Stop-SPAssignment -AssignmentCollection $spAssignment
    }
}

# === 4. 產出報告 ===
Write-Log "掃描程序結束，正在匯出報表..." "Green"
if ($allResults.Count -gt 0) {
    $allResults | Export-Csv -Path $outputCsv -NoTypeInformation -Encoding UTF8
    Write-Log "報表已成功儲存至: $outputCsv" "SUCCESS" "Green"
    Write-Log "總計發現 $($allResults.Count) 個獨立權限物件。" "Cyan"
}
else {
    Write-Log "掃描完成：未發現任何打破繼承的物件。" "Yellow"
}