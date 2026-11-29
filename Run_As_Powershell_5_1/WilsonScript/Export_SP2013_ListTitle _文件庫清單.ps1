# ==================================================================================
# 腳本名稱：SharePoint 2013 文件庫清單導出工具 (分批處理版)
# 功能說明：自動遍歷指定網站內所有非隱藏的文件庫 (BaseTemplate 101)，
#           並分批 (Batching) 提取所有項目屬性匯出至個別 CSV 檔案。
# ==================================================================================

# 1. 載入 SharePoint CSOM 組件
$dllPaths = @(
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.dll",
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.Runtime.dll"
)

foreach ($path in $dllPaths) {
    if (Test-Path $path) { Add-Type -Path $path } 
    else { Write-Error "找不到 DLL: $path"; return }
}

# 2. 設定參數
$siteUrl = "http://ishare02.mtr.com.hk/partner/pj"
$outputFolder = "D:\PI2023036\Report"
$batchSize = 500  # 每批讀取的數量，減少伺服器負擔
$dateSuffix = (Get-Date -Format "ddMMyyyy")

if (!(Test-Path $outputFolder)) { New-Item -ItemType Directory -Path $outputFolder | Out-Null }

# 3. 初始化連線
$ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
$ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

try {
    # 取得所有 List 並篩選文件庫
    $lists = $ctx.Web.Lists
    $ctx.Load($lists)
    $ctx.ExecuteQuery()

    # 過濾：Document Libraries (101) 且非隱藏
    $documentLibraries = $lists | Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden }

    foreach ($library in $documentLibraries) {
        Write-Host "`n🚀 正在處理文件庫: $($library.Title)" -ForegroundColor Cyan

        # 取得該文件庫的所有欄位名稱
        $fields = $library.Fields
        $ctx.Load($fields)
        $ctx.ExecuteQuery()

        # 這裡建議過濾掉部分系統欄位以縮減長度，或維持原樣獲取所有內部名稱
        $fieldNames = $fields | Select-Object -ExpandProperty InternalName
        
        if (-not $fieldNames) {
            Write-Warning "文件庫 $($library.Title) 中找不到任何欄位，略過。"
            continue
        }

        # 建立存檔路徑 (過濾非法檔名符號)
        $safeTitle = $library.Title -replace '[\\\/:\*\?"<>\|]', '_'
        $csvPath = Join-Path $outputFolder "Report_SP2013_Items_${safeTitle}_$dateSuffix.csv"

        # 4. CAML 分批讀取邏輯
        $position = $null
        $totalExported = 0

        do {
            $query = New-Object Microsoft.SharePoint.Client.CamlQuery
            # Scope='RecursiveAll' 確保抓取到所有子資料夾下的檔案
            $query.ViewXml = "<View Scope='RecursiveAll'><RowLimit>$batchSize</RowLimit></View>"
            $query.ListItemCollectionPosition = $position

            $items = $library.GetItems($query)
            $ctx.Load($items)
            $ctx.ExecuteQuery()
            
            # 更新下一批次起點
            $position = $items.ListItemCollectionPosition
            
            $batchData = New-Object System.Collections.Generic.List[PSObject]

            foreach ($item in $items) {
                $row = [ordered]@{ "ItemID" = $item.Id }
                foreach ($fName in $fieldNames) {
                    $val = ""
                    try {
                        $raw = $item[$fName]
                        # 處理特殊欄位類型（如用戶、Lookup 等）
                        if ($null -eq $raw) { $val = "" }
                        elseif ($raw -is [Microsoft.SharePoint.Client.FieldLookupValue]) { $val = $raw.LookupValue }
                        elseif ($raw -is [Microsoft.SharePoint.Client.FieldUserValue]) { $val = $raw.LookupValue }
                        elseif ($raw -is [Microsoft.SharePoint.Client.FieldUrlValue]) { $val = $raw.Url }
                        else { $val = $raw.ToString() }
                    }
                    catch { $val = "" }
                    
                    $row[$fName] = $val
                }
                $batchData.Add([PSCustomObject]$row)
            }

            # 5. 寫入 CSV (Append 模式)
            if ($batchData.Count -gt 0) {
                # 第一次寫入時包含 Header，之後僅附加資料
                $includeHeader = -not (Test-Path $csvPath)
                $batchData | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Append
                
                $totalExported += $batchData.Count
                Write-Host "已匯出 $totalExported 個項目..." -ForegroundColor Gray
            }

        } while ($position -ne $null)

        Write-Host "✅ 完成匯出: $($library.Title) (總計: $totalExported)" -ForegroundColor Green
    }
}
catch {
    Write-Error "發生嚴重錯誤: $($_.Exception.Message)"
}
finally {
    if ($ctx) { $ctx.Dispose() }
    Write-Host "`n🏁 所有程序已完成！" -ForegroundColor Green
}