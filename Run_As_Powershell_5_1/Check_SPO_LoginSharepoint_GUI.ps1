# ==================================================================================
# 腳本名稱：SharePoint Online GUI 探索工具
# 功能說明：提供圖形介面，讓使用者連線至 SPO 並以樹狀圖 (TreeView) 瀏覽文檔庫與列表。
# ==================================================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# 1. 檢查並安裝 PnP PowerShell 模組 (確保環境就緒)
if (!(Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Write-Host "正在安裝 PnP.PowerShell 模組，請稍候..." -ForegroundColor Cyan
    Install-Module -Name PnP.PowerShell -Force -Scope CurrentUser -AllowClobber
}

# 2. 初始化表單界面
$form = New-Object System.Windows.Forms.Form
$form.Text = "SharePoint Online 探索工具 (PnP PowerShell)"
$form.Size = New-Object System.Drawing.Size(850, 650)
$form.StartPosition = "CenterScreen"
$form.BackColor = "#F3F3F3" # 淺灰色背景

# 建立 UI 標籤與輸入框
$urlLabel = New-Object System.Windows.Forms.Label
$urlLabel.Text = "網站 URL:"
$urlLabel.Location = New-Object System.Drawing.Point(20, 25)
$urlLabel.AutoSize = $true
$form.Controls.Add($urlLabel)

$urlTextBox = New-Object System.Windows.Forms.TextBox
$urlTextBox.Text = "https://yourtenant.sharepoint.com/sites/YourSite"
$urlTextBox.Location = New-Object System.Drawing.Point(100, 22)
$urlTextBox.Size = New-Object System.Drawing.Size(550, 25)
$form.Controls.Add($urlTextBox)

# 認證按鈕
$authButton = New-Object System.Windows.Forms.Button
$authButton.Text = "開始載入"
$authButton.Location = New-Object System.Drawing.Point(660, 20)
$authButton.Size = New-Object System.Drawing.Size(120, 30)
$authButton.BackColor = "#0078D4" # Microsoft Blue
$authButton.ForeColor = "White"
$authButton.FlatStyle = "Flat"
$form.Controls.Add($authButton)

# 狀態條
$statusStrip = New-Object System.Windows.Forms.StatusStrip
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.Text = "準備就緒"
$statusStrip.Items.Add($statusLabel) | Out-Null
$form.Controls.Add($statusStrip)

# 建立 TreeView 來顯示站點結構
$treeView = New-Object System.Windows.Forms.TreeView
$treeView.Location = New-Object System.Drawing.Point(20, 70)
$treeView.Size = New-Object System.Drawing.Size(790, 480)
$treeView.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$treeView.BorderStyle = "FixedSingle"
$form.Controls.Add($treeView)

# 3. 核心邏輯：認證與數據抓取
$authButton.Add_Click({
        $url = $urlTextBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($url)) {
            [System.Windows.Forms.MessageBox]::Show("請輸入有效的 SharePoint URL", "提示", "OK", "Information")
            return
        }

        $authButton.Enabled = $false
        $statusLabel.Text = "正在連線並抓取資料 (請完成彈出的認證視窗)..."
        $treeView.Nodes.Clear()

        # 建立 PowerShell 異步工作空間 (防止 UI 在連線時凍結)
        $ps = [PowerShell]::Create()
        $null = $ps.AddScript({
                param($siteUrl)
                Import-Module PnP.PowerShell
                try {
                    # 使用互動式登入
                    Connect-PnPOnline -Url $siteUrl -Interactive -ErrorAction Stop
            
                    # 一次性獲取 Web, Lists 資訊
                    $web = Get-PnPWeb -Includes Title
                    $lists = Get-PnPList | Where-Object { -not $_.Hidden }
            
                    $siteStructure = @()
                    foreach ($list in $lists) {
                        # 為提高效能，僅獲取各清單前 20 個項目作為範例
                        $items = Get-PnPListItem -List $list -PageSize 20 -ErrorAction SilentlyContinue
                        $fileNames = $items | ForEach-Object { $_.FieldValues.FileLeafRef -or $_.FieldValues.Title }
                
                        $siteStructure += @{
                            Title        = $list.Title
                            BaseTemplate = $list.BaseTemplate
                            Items        = $fileNames
                        }
                    }

                    return @{ 
                        Success  = $true; 
                        WebTitle = $web.Title; 
                        Data     = $siteStructure 
                    }
                }
                catch {
                    return @{ Success = $false; Message = $_.Exception.Message }
                }
            }).AddArgument($url)

        $asyncResult = $ps.BeginInvoke()

        # 建立定時器來監控背景任務進度
        $timer = New-Object System.Windows.Forms.Timer
        $timer.Interval = 200
        $timer.Add_Tick({
                if ($asyncResult.IsCompleted) {
                    $timer.Stop()
                    $result = $ps.EndInvoke($asyncResult)
                    $ps.Dispose()

                    if ($result.Success) {
                        $rootNode = $treeView.Nodes.Add($result.WebTitle)
                
                        # 分類顯示：文檔庫 vs 一般清單
                        $docNode = $rootNode.Nodes.Add("📁 文檔庫 (Document Libraries)")
                        $listNode = $rootNode.Nodes.Add("📝 一般清單 (Lists)")

                        foreach ($entry in $result.Data) {
                            $parentNode = if ($entry.BaseTemplate -eq 101) { $docNode } else { $listNode }
                            $child = $parentNode.Nodes.Add($entry.Title)
                    
                            # 加入該清單下的項目名稱
                            foreach ($itemName in $entry.Items) {
                                $null = $child.Nodes.Add($itemName)
                            }
                        }

                        $rootNode.Expand()
                        $statusLabel.Text = "載入完成 - $($result.WebTitle)"
                    }
                    else {
                        $statusLabel.Text = "錯誤: 認證或讀取失敗"
                        [System.Windows.Forms.MessageBox]::Show("錯誤內容: $($result.Message)", "連線失敗", "OK", "Error")
                    }
                    $authButton.Enabled = $true
                }
            })
        $timer.Start()
    })

# 顯示表單
[void]$form.ShowDialog()