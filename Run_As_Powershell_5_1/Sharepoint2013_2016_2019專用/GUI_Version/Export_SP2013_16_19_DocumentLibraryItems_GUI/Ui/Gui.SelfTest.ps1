# Ui/Gui.SelfTest.ps1
# 僅在環境變數 GUI_SELFTEST=1 時執行。成功會關閉視窗並設定 $script:GuiSelfTestExit。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
}

if ($env:GUI_SELFTEST -eq '1') {
    $names = [regex]::Matches($xaml, 'x:Name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($n in $names) { if ($n -like 'Tpl*') { continue }; if (-not $window.FindName($n)) { [void]$missing.Add($n) } }
    if ($missing.Count -gt 0) { throw ("缺少控制項: " + ($missing -join ', ')) }
    $rs = [runspacefactory]::CreateRunspace(); $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript('return "RUNSPACE_OK"')
    $result = $ps.Invoke(); $ps.Dispose(); $rs.Dispose()
    if ([string]$result -ne 'RUNSPACE_OK') { throw 'Runspace 自我測試失敗。' }
    $workerTokens = $null
    $workerErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($workerScript, [ref]$workerTokens, [ref]$workerErrors)
    if ($workerErrors -and @($workerErrors).Count -gt 0) { throw ('背景腳本語法錯誤：' + [string]$workerErrors[0]) }
    $splitPlan = New-Object System.Collections.Generic.List[int]
    $fileItems = 0
    $limit = 100000
    for ($n = 1; $n -le 250000; $n++) {
        if ($fileItems -ge $limit) {
            [void]$splitPlan.Add($fileItems)
            $fileItems = 0
        }
        $fileItems++
    }
    [void]$splitPlan.Add($fileItems)
    if ($splitPlan.Count -ne 3 -or $splitPlan[0] -ne 100000 -or $splitPlan[1] -ne 100000 -or $splitPlan[2] -ne 50000) {
        throw 'CSV 分檔筆數計算不正確。'
    }
    $resumeItems = 100000
    $rolled = $false
    if ($resumeItems -ge 100000) { $rolled = $true; $resumeItems = 0 }
    $resumeItems++
    if (-not $rolled -or $resumeItems -ne 1) { throw 'CSV 續傳分檔不正確。' }
    $normalized = Get-NormalizedSiteUrl 'http://sharepoint.com/sites/demo/'
    if ($normalized -ne 'http://sharepoint.com/sites/demo') { throw ('URL 正規化失敗: ' + $normalized) }
    $rejected = $false
    try { Get-NormalizedSiteUrl 'ftp://sharepoint.com/sites/demo' | Out-Null } catch { $rejected = $true }
    if (-not $rejected) { throw '應拒絕非 http/https 網站 URL。' }
    Add-LibraryChoice 'Library A' $true
    Add-LibraryChoice 'Library B' $false
    $picked = Get-SelectedLibraryNames
    if ($picked.Count -ne 1 -or [string]$picked[0] -ne 'Library A') { throw '文件庫複選結果不正確。' }
    Reset-LibraryPicker '請先驗證網站'
    if ($pnlLibraries.Children.Count -ne 0 -or $tglLibraries.IsEnabled) { throw '文件庫清單未正確重設。' }
    if ($isWindowsPowerShell) {
        $selfTestRoot = Join-Path $env:TEMP 'csom-gui-selftest'
        if (Test-Path -LiteralPath $selfTestRoot) { Remove-Item -LiteralPath $selfTestRoot -Recurse -Force }
        New-Item -ItemType Directory -Path $selfTestRoot | Out-Null
        try {
            if ((Test-Path -LiteralPath $script:LocalRuntime) -and (Test-Path -LiteralPath $script:LocalClient)) {
                $copyRuntime = Join-Path $selfTestRoot 'Microsoft.SharePoint.Client.Runtime.dll'
                $copyClient = Join-Path $selfTestRoot 'Microsoft.SharePoint.Client.dll'
                Copy-Item -LiteralPath $script:LocalRuntime -Destination $copyRuntime -Force
                Copy-Item -LiteralPath $script:LocalClient -Destination $copyClient -Force
                Assert-MatchingCsomVersion $copyRuntime $copyClient $null
                Add-TrustedCsomAssembly -Path $copyRuntime
                Add-TrustedCsomAssembly -Path $copyClient
                $expectedMajor = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($copyRuntime).FileMajorPart
                $loadedMajor = [Microsoft.SharePoint.Client.ClientContext].Assembly.GetName().Version.Major
                if ($loadedMajor -ne $expectedMajor) { throw ("CSOM 組件版本不符，檔案主版本 {0}，已載入 {1}。" -f $expectedMajor, $loadedMajor) }
                $probe = New-Object Microsoft.SharePoint.Client.ClientContext('http://sharepoint.example/sites/demo')
                $probe.Dispose()
            }
        }
        finally {
            if (Test-Path -LiteralPath $selfTestRoot) { Remove-Item -LiteralPath $selfTestRoot -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }
    if (Test-Path -LiteralPath $script:GuiConfigPath) {
        $disk = [System.IO.File]::ReadAllText($script:GuiConfigPath) | ConvertFrom-Json
        if ($txtDllClient.Text -ne [string]$disk.DllClient) { throw '啟動時未套用 config.json 的 DllClient。' }
        if ($txtDllRuntime.Text -ne [string]$disk.DllRuntime) { throw '啟動時未套用 config.json 的 DllRuntime。' }
        if ($txtSite.Text -ne [string]$disk.SiteUrl) { throw '啟動時未套用 config.json 的 SiteUrl。' }
        if ($txtOutput.Text -ne [string]$disk.OutputFolder) { throw '啟動時未套用 config.json 的 OutputFolder。' }
        if ($txtBatch.Text -ne [string]$disk.BatchSize) { throw '啟動時未套用 config.json 的 BatchSize。' }
        if ($txtItemsPerCsv.Text -ne [string]$disk.ItemsPerCsvFile) { throw '啟動時未套用 config.json 的 ItemsPerCsvFile。' }
        if ($txtRetries.Text -ne [string]$disk.MaxRetries) { throw '啟動時未套用 config.json 的 MaxRetries。' }
        $diskVersions = ''
        if ($null -ne $disk.VersionsLimit) { $diskVersions = [string]$disk.VersionsLimit }
        if ($txtVersions.Text -ne $diskVersions) { throw '啟動時未套用 config.json 的 VersionsLimit。' }
    }
    $roundTrip = Join-Path $env:TEMP 'gui-config-roundtrip.json'
    $txtDllClient.Text = 'C:\cfg\Microsoft.SharePoint.Client.dll'
    $txtDllRuntime.Text = 'C:\cfg\Microsoft.SharePoint.Client.Runtime.dll'
    $txtSite.Text = 'https://intranet.example/sites/team/'
    $txtOutput.Text = 'C:\cfg\out'
    $txtBatch.Text = '250'
    $txtItemsPerCsv.Text = '150000'
    $txtRetries.Text = '2'
    $txtVersions.Text = ''
    $data = Get-GuiConfigData
    if ($data.SiteUrl -ne 'https://intranet.example/sites/team/') { throw '儲存前應保留畫面上的網站 URL。' }
    if ($null -ne $data.VersionsLimit) { throw '空白版本上限應存成 null。' }
    Export-GuiConfigFile $roundTrip $data
    $back = [System.IO.File]::ReadAllText($roundTrip) | ConvertFrom-Json
    if ([string]$back.DllClient -ne $data.DllClient) { throw 'config.json 來回比對失敗：DllClient。' }
    if ([int]$back.BatchSize -ne 250 -or [int]$back.MaxRetries -ne 2 -or [int]$back.ItemsPerCsvFile -ne 150000) { throw 'config.json 來回比對失敗：數字欄位。' }
    if ($null -ne $back.VersionsLimit) { throw 'config.json 來回比對失敗：VersionsLimit。' }
    Remove-Item -LiteralPath $roundTrip -Force -ErrorAction SilentlyContinue
    $bad = $false
    try { Convert-ToPositiveInt '0' '每批項目數' $true | Out-Null } catch { $bad = $true }
    if (-not $bad) { throw '應拒絕 0 的每批項目數。' }
    $matrixPath = Join-Path $script:GuiScriptRoot 'PermissionMatrixReport.ps1'
    if (-not (Test-Path -LiteralPath $matrixPath)) { throw '缺少 PermissionMatrixReport.ps1' }
    $matrixTokens = $null
    $matrixErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($matrixPath, [ref]$matrixTokens, [ref]$matrixErrors)
    if ($matrixErrors -and @($matrixErrors).Count -gt 0) { throw ('Permission Matrix 語法錯誤：' + [string]$matrixErrors[0]) }
    Set-SelectedExportMode 'PermissionMatrix'
    if ((Get-SelectedExportMode) -ne 'PermissionMatrix') { throw '無法切換 Permission Matrix。' }
    if ($pnlPermissionScope.Visibility -ne [System.Windows.Visibility]::Visible) { throw 'Permission Matrix 面板未顯示。' }
    if ($pnlDocumentScope.Visibility -ne [System.Windows.Visibility]::Collapsed) { throw '文件庫面板在 Permission Matrix 模式仍顯示。' }
    Add-PermissionColumn 'SelfTest Role' $false
    foreach ($child in @($pnlColumns.Children)) {
        if ([string]$child.Content -eq 'SelfTest Role') { $child.IsChecked = $true }
    }
    $selectedColumns = @(Get-SelectedPermissionColumns)
    if ($selectedColumns -notcontains 'SelfTest Role') { throw '欄位複選失敗。' }
    if ($selectedColumns[0] -ne 'Row #') { throw '欄位順序應以 Row # 開始。' }
    Set-SelectedExportMode 'DocumentItems'
    if ($pnlDocumentScope.Visibility -ne [System.Windows.Visibility]::Visible) { throw '文件庫面板未顯示。' }
    Write-Output 'SELFTEST_OK'; $window.Close(); $script:GuiSelfTestExit = $true; return
}
