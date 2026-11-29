# ==================================================================================
# 腳本名稱：Style - SharePoint 全清單元數據導出工具 (PnP 版)
# 優化項目：增強複雜欄位解析 (URL, Lookup, User)、優化大型清單分頁處理、加入 utf8BOM 確保 Excel 兼容。
# ==================================================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName Microsoft.VisualBasic

# 設定 AWS 風格顏色
$AWS_Orange = "Yellow" 
$AWS_Blue = "Cyan"    

Clear-Host
Write-Host "==========================================================" -ForegroundColor $AWS_Orange
Write-Host "     SHAREPOINT ALL LIST METADATA EXTRACTOR   " -ForegroundColor $AWS_Blue -BackgroundColor Black
Write-Host "==========================================================" -ForegroundColor $AWS_Orange

# 1. 輸入與驗證 URL
$SiteUrl = [Microsoft.VisualBasic.Interaction]::InputBox("請輸入 SharePoint Site URL:", "AWS Connector", "https://your-domain.sharepoint.com/sites/YourSite")
if ([string]::IsNullOrWhiteSpace($SiteUrl)) { Write-Host "程序已取消。" -ForegroundColor Red; exit }

# 解析 URL 作為檔名前綴
$formattedUrl = ($SiteUrl -replace "https?://", "" -replace "/$", "" -replace "\.", "-" -replace "/", "_")

# 2. 選擇輸出資料夾
$folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
if ($folderBrowser.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { exit }
$ExportPath = $folderBrowser.SelectedPath

try {
    Write-Host "`n[連線] 正在驗證認證並連線至: $SiteUrl" -ForegroundColor $AWS_Blue
    # 注意：如果是在 SPO (Cloud) 環境，建議移除 -TransformationOnPrem
    Connect-PnPOnline -Url $SiteUrl -Interactive 
    
    $allLists = Get-PnPList | Where-Object { -not $_.Hidden }

    foreach ($list in $allLists) {
        Write-Host "`n----------------------------------------------------------" -ForegroundColor Gray
        Write-Host "[處理] 清單: $($list.Title)" -ForegroundColor $AWS_Orange
        
        # 使用 -PageSize 處理大數據，使用 -Recursive 確保抓取所有資料夾內的項目
        $items = Get-PnPListItem -List $list -PageSize 1000

        $report = New-Object System.Collections.Generic.List[PSObject]
        
        foreach ($item in $items) {
            $exportObj = [Ordered]@{
                "ID"   = $item.Id
                "項目類型" = $item.FileSystemObjectType
            }
            
            $fValues = $item.FieldValues
            foreach ($key in $fValues.Keys) {
                if ($exportObj.Contains($key)) { continue }
                
                $val = $fValues[$key]
                # --- 進階欄位類型解析 ---
                if ($null -eq $val) { $val = "" }
                elseif ($val -is [Microsoft.SharePoint.Client.FieldLookupValue]) { $val = $val.LookupValue }
                elseif ($val -is [Microsoft.SharePoint.Client.FieldUserValue]) { $val = "$($val.Email) ($($val.LookupValue))" }
                elseif ($val -is [Microsoft.SharePoint.Client.FieldUrlValue]) { $val = $val.Url }
                elseif ($val -is [Microsoft.SharePoint.Client.Taxonomy.TaxonomyFieldValue]) { $val = $val.Label }
                elseif ($val -is [System.DateTime]) { $val = $val.ToString("yyyy-MM-dd HH:mm:ss") }
                elseif ($val -is [System.Collections.Generic.IEnumerable[object]]) { 
                    $val = ($val | ForEach-Object { 
                            if ($_ -is [Microsoft.SharePoint.Client.FieldLookupValue]) { $_.LookupValue } else { $_.ToString() }
                        }) -join "; " 
                }
                else { $val = $val.ToString() }

                $exportObj.Add($key, $val)
            }
            $report.Add([PSCustomObject]$exportObj)
        }

        # 3. 匯出 CSV (加入安全檔名處理)
        $safeTitle = $list.Title -replace '[\\/:*?"<>|]', '_'
        $fullPath = Join-Path $ExportPath "$($formattedUrl)_$($safeTitle).csv"
        
        $report | Export-Csv -LiteralPath $fullPath -NoTypeInformation -Encoding utf8BOM
        Write-Host "[成功] 已產生: $fullPath" -ForegroundColor Green
    }
}
catch {
    Write-Host "`n[錯誤] 發生異常: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    Disconnect-PnPOnline
    Write-Host "`n任務結束。按任意鍵關閉視窗..."
    $null = [System.Console]::ReadKey()
}