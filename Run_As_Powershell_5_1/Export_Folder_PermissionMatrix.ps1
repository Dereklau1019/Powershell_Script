# ==================================================================================
# 腳本名稱：NTFS 權限掃描工具 (無須 RSAT 版)
# 功能說明：掃描目標路徑，抓取所有「非繼承 (Explicit)」的權限設定，並查閱 AD 顯示名稱。
# 適用環境：PowerShell 5.1+, 網域環境 (無須安裝 Active Directory 模組)
# ==================================================================================

# --- 1. 設定區 ---
$TargetFolder = "C:\Your\Target\Folder"          # 欲掃描的目標資料夾路徑
$OutputFile = "C:\Temp\Permissions_Report.csv"  # CSV 報告輸出的完整路徑

# --- 2. 初始化區 ---
$Results = New-Object System.Collections.Generic.List[PSObject]
$NameCache = @{} # 用於快取 AD 查詢結果，避免對同一個帳號重複查詢
$ErrorLog = New-Object System.Collections.Generic.List[string]

# 檢查輸出資料夾是否存在，若不存在則建立
$OutputDirectory = Split-Path -Path $OutputFile
if (!(Test-Path $OutputDirectory)) {
    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
}

Write-Host "--- 權限掃描開始 (模式: 無須 RSAT) ---" -ForegroundColor Cyan
Write-Host "目標路徑: $TargetFolder" -ForegroundColor Gray

# 取得目標資料夾及其所有子項 (Recurse: 遞迴掃描)
try {
    # 結合資料夾本身與子項
    $FileSystemItems = Get-ChildItem -Path $TargetFolder -Recurse -Force -ErrorAction Stop
    $FileSystemItems += Get-Item -Path $TargetFolder
}
catch {
    Write-Error "無法讀取路徑 '$TargetFolder'，請檢查權限或路徑正確性。"
    return
}

# --- 3. 核心處理區 ---
foreach ($Item in $FileSystemItems) {
    try {
        # 取得項目的 ACL (存取控制清單)
        $Acl = Get-Acl -Path $Item.FullName -ErrorAction Stop
        
        foreach ($Access in $Acl.Access) {
            # 關鍵過濾：僅處理「非繼承」的權限 (即直接在該項目上設定的權限)
            if (-not $Access.IsInherited) {
                
                $RawIdentity = $Access.IdentityReference.Value
                $DisplayName = "N/A"
                $ObjectType = "Unknown"

                # 排除系統內建帳號 (如 SYSTEM, Administrators 等本地帳號)
                if ($RawIdentity -notmatch "NT AUTHORITY|BUILTIN") {
                    
                    # 檢查快取是否有資料
                    if ($NameCache.ContainsKey($RawIdentity)) {
                        $DisplayName = $NameCache[$RawIdentity].Name
                        $ObjectType = $NameCache[$RawIdentity].Type
                    }
                    else {
                        try {
                            # 取得帳號名稱 (移除網域前綴)
                            $AccountName = if ($RawIdentity -like "*\*") { $RawIdentity.Split('\')[-1] } else { $RawIdentity }
                            
                            # 使用 [adsisearcher] 進行 LDAP 查詢 (效能優化版)
                            $Searcher = [adsisearcher]"(sAMAccountName=$AccountName)"
                            $null = $Searcher.PropertiesToLoad.Add("displayname")
                            $null = $Searcher.PropertiesToLoad.Add("objectclass")
                            $null = $Searcher.PropertiesToLoad.Add("name")
                            
                            $SearchResult = $Searcher.FindOne()
                            
                            if ($SearchResult) {
                                $AdProps = $SearchResult.Properties
                                # 優先選取 DisplayName，若無則選取 Name
                                $DisplayName = if ($AdProps.displayname) { $AdProps.displayname[0] } else { $AdProps.name[0] }
                                
                                # 判斷物件類型：User 或 Group
                                $ObjectType = if ($AdProps.objectclass -contains "group") { "Group" } else { "User" }

                                # 寫入快取
                                $NameCache[$RawIdentity] = @{ Name = $DisplayName; Type = $ObjectType }
                            }
                            else {
                                $DisplayName = "Not Found in AD"
                                $ObjectType = "External/Deleted"
                            }
                        }
                        catch {
                            $DisplayName = "AD Query Error"
                        }
                    }
                }
                else {
                    $DisplayName = "System/Local Account"
                    $ObjectType = "System"
                }

                # 建立輸出物件 (Ordered 可確保 CSV 欄位順序固定)
                $Results.Add([PSCustomObject]@{
                        '掃描時間'     = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                        '檔案/資料夾路徑' = $Item.FullName
                        '項目類型'     = if ($Item.PSIsContainer) { "Folder" } else { "File" }
                        '帳號名稱'     = $RawIdentity
                        'AD顯示名稱'   = $DisplayName
                        '物件類型'     = $ObjectType
                        '存取控制類型'   = $Access.AccessControlType
                        '權限內容'     = $Access.FileSystemRights
                    })
            }
        }
    }
    catch {
        Write-Warning "存取拒絕或無法讀取: $($Item.FullName)"
        $ErrorLog.Add($Item.FullName)
    }
}

# --- 4. 匯出結果 ---
if ($Results.Count -gt 0) {
    $Results | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8
    Write-Host "`n✅ 完成！共有 $($Results.Count) 筆非繼承權限紀錄。" -ForegroundColor Green
    Write-Host "報告路徑: $OutputFile" -ForegroundColor Cyan
}
else {
    Write-Host "`n掃描完成，但在該路徑下未發現任何自訂權限。" -ForegroundColor Yellow
}

if ($ErrorLog.Count -gt 0) {
    Write-Host "提示：掃描期間共有 $($ErrorLog.Count) 個項目無法讀取。" -ForegroundColor DarkYellow
}