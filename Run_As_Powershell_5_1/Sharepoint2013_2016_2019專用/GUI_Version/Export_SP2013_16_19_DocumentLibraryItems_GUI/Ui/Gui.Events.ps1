# Ui/Gui.Events.ps1
# 按鈕、下拉、計時器與視窗生命週期。必須在其他 UI 函式載入之後 dot-source。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
}

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(150)
$timer.Add_Tick({
        Update-LogView
        $status = [string]$syncHash.StatusMessage
        if ($status -ne $script:LastStatus) { $txtStatus.Text = $status; $script:LastStatus = $status }
        $indeterminate = [bool]$syncHash.ProgressIndeterminate
        $mode = 'D'; if ($indeterminate) { $mode = 'I' }
        if ($mode -ne $script:LastProgressMode) { $prgMain.IsIndeterminate = $indeterminate; $script:LastProgressMode = $mode }
        if (-not $indeterminate) { $prgMain.Value = [double]$syncHash.ProgressValue }
        Complete-WorkerIfFinished; Update-LogView
        if ($script:WatchWorker -and $syncHash.WorkerState -ne 'Running' -and $syncHash.WorkerState -ne 'Idle') {
            $script:WatchWorker = $false; Show-WorkerResult
        }
        if ($script:WatchAuth) { Complete-AuthIfFinished }
        if ($script:WatchAuth -and $script:AuthEnded -and [string]$syncHash.AuthState -ne 'Running') {
            $script:WatchAuth = $false
            Show-AuthResult
        }
    })
$btnBrowseDllClient.Add_Click({ $p = Select-Dll '選擇 Microsoft.SharePoint.Client.dll'; if ($p) { $txtDllClient.Text = $p } })
$btnBrowseDllRuntime.Add_Click({ $p = Select-Dll '選擇 Microsoft.SharePoint.Client.Runtime.dll'; if ($p) { $txtDllRuntime.Text = $p } })
$btnUseLocalIsapi.Add_Click({ $txtDllClient.Text = $script:LocalClient; $txtDllRuntime.Text = $script:LocalRuntime })
$btnUseOriginalIsapi.Add_Click({ $txtDllClient.Text = $script:OriginalClient; $txtDllRuntime.Text = $script:OriginalRuntime })
$btnBrowseOutput.Add_Click({ $p = Select-Folder '選擇報表輸出資料夾' $txtOutput.Text; if ($p) { $txtOutput.Text = $p } })
$btnClearLog.Add_Click({ $txtLog.Clear() })
$btnSaveConfig.Add_Click({
    try { Save-GuiConfig }
    catch {
        Write-LocalLog ('儲存設定失敗：' + $_.Exception.Message) 'ERROR'
        [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法儲存設定', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
    }
})
$btnReloadConfig.Add_Click({
    Import-GuiConfigIntoUi
    $txtStatus.Text = '已重新載入設定'
    $script:LastStatus = '已重新載入設定'
})

$btnCancel.Add_Click({
        if ($script:WatchAuth -and $syncHash.WorkerState -ne 'Running') {
            $syncHash.AuthCancelRequested = $true
            $syncHash.StatusMessage = '正在取消驗證...'
            $txtStatus.Text = '正在取消驗證...'
            $script:LastStatus = '正在取消驗證...'
            $btnCancel.IsEnabled = $false
            if ($script:AuthPs) { try { $script:AuthPs.Stop() } catch {} }
            return
        }
        $syncHash.CancelRequested = $true
        $syncHash.StatusMessage = '正在取消，會在目前的批次查詢結束後停止...'
        $txtStatus.Text = [string]$syncHash.StatusMessage
        $btnCancel.IsEnabled = $false
        Write-LocalLog '已送出取消要求。' 'WARNING'
    })
$txtSite.Add_TextChanged({
        if (-not $script:AuthVerified) { return }
        $current = ''
        try { $current = Get-NormalizedSiteUrl $txtSite.Text } catch { $current = $txtSite.Text.Trim() }
        if ($current -eq $script:AuthSiteUrl) { return }
        $script:AuthVerified = $false
        $script:AuthSiteUrl = ''
        Reset-LibraryPicker '請先驗證網站'
        $txtAuthResult.Text = '網站 URL 已變更，請重新驗證。'
        $txtAuthResult.Foreground = [System.Windows.Media.Brushes]::DarkGoldenrod
    })
$btnAuthSite.Add_Click({ Start-SiteAuth })
$btnLibSelectAll.Add_Click({ Set-LibraryChecks $true })
$btnLibSelectNone.Add_Click({ Set-LibraryChecks $false })
$tglLibraries.Add_Checked({
        if (-not $tglLibraries.IsEnabled) { $tglLibraries.IsChecked = $false; return }
        if (-not $popLibraries.IsOpen) { Open-LibraryPopup }
    })
$tglLibraries.Add_Unchecked({ if ($popLibraries.IsOpen) { $popLibraries.IsOpen = $false } })
$popLibraries.Add_Closed({ if ($tglLibraries.IsChecked) { $tglLibraries.IsChecked = $false } })
$btnColSelectAll.Add_Click({ Set-PermissionColumnChecks $true })
$btnColSelectNone.Add_Click({ Set-PermissionColumnChecks $false })
$tglColumns.Add_Checked({ if (-not $popColumns.IsOpen) { Open-ColumnPopup } })
$tglColumns.Add_Unchecked({ if ($popColumns.IsOpen) { $popColumns.IsOpen = $false } })
$popColumns.Add_Closed({ if ($tglColumns.IsChecked) { $tglColumns.IsChecked = $false } })
$cmbExportMode.Add_SelectionChanged({ Update-ExportModeUi })
$window.Add_PreviewMouseDown({
        $source = $_.OriginalSource -as [System.Windows.DependencyObject]
        if ($popLibraries.IsOpen) {
            $insideLib = $false
            if ($source -and (Test-VisualInside $source $bdLibraryPopup)) { $insideLib = $true }
            if ($source -and (Test-VisualInside $source $tglLibraries)) { $insideLib = $true }
            if (-not $insideLib) { $popLibraries.IsOpen = $false; $tglLibraries.IsChecked = $false }
        }
        if ($popColumns.IsOpen) {
            $insideCol = $false
            if ($source -and (Test-VisualInside $source $bdColumnPopup)) { $insideCol = $true }
            if ($source -and (Test-VisualInside $source $tglColumns)) { $insideCol = $true }
            if (-not $insideCol) { $popColumns.IsOpen = $false; $tglColumns.IsChecked = $false }
        }
    })
$window.Add_PreviewKeyDown({
        if ($_.Key -eq 'Escape' -and ($popLibraries.IsOpen -or $popColumns.IsOpen)) {
            $popLibraries.IsOpen = $false
            $tglLibraries.IsChecked = $false
            $popColumns.IsOpen = $false
            $tglColumns.IsChecked = $false
            $_.Handled = $true
        }
    })
$btnStart.Add_Click({
        try {
            if ($script:WatchAuth -or [string]$syncHash.AuthState -eq 'Running') { throw '網站驗證仍在進行，請稍候。' }
            $siteUrl = Get-NormalizedSiteUrl $txtSite.Text
            if (-not $script:AuthVerified -or $script:AuthSiteUrl -ne $siteUrl) { throw '請先按「驗證連線」，確認目前 Windows 帳戶可以連接此網站。' }
            $exportMode = Get-SelectedExportMode
            $picked = Get-SelectedLibraryNames
            $permColumns = @()
            if ($exportMode -eq 'PermissionMatrix') {
                $permColumns = @(Get-SelectedPermissionColumns)
                if ($permColumns.Count -eq 0) { throw '請至少選擇一個 Permission Matrix 欄位。' }
            }
            elseif ($picked.Count -eq 0) { throw '請至少選擇一個文件庫。' }
            $batch = Convert-ToPositiveInt $txtBatch.Text '每批項目數' $true
            $perCsv = Convert-ToPositiveInt $txtItemsPerCsv.Text '每個 CSV 項目數' $true
            $retries = Convert-ToPositiveInt $txtRetries.Text '失敗重試次數' $true
            $verLimit = Convert-ToPositiveInt $txtVersions.Text '版本上限' $false
            if ([string]::IsNullOrWhiteSpace($txtOutput.Text) -or [string]::IsNullOrWhiteSpace($txtDllClient.Text) -or [string]::IsNullOrWhiteSpace($txtDllRuntime.Text)) {
                throw '請填寫兩份 CSOM DLL，以及輸出資料夾。'
            }
            $popLibraries.IsOpen = $false
            $tglLibraries.IsChecked = $false
            $popColumns.IsOpen = $false
            $tglColumns.IsChecked = $false
            $targetLibs = @()
            if ($null -ne $picked) { $targetLibs = $picked.ToArray() }
            $syncHash.CancelRequested = $false
            $syncHash.WorkerState = 'Running'
            $syncHash.WorkerMessage = ''
            $syncHash.ProgressValue = 0
            $syncHash.ProgressIndeterminate = $true
            $syncHash.StatusMessage = '準備開始...'
            $syncHash.Config = @{
                DllClient = $txtDllClient.Text.Trim(); DllRuntime = $txtDllRuntime.Text.Trim()
                SiteUrls = @($script:AuthSiteUrl); OutputFolder = $txtOutput.Text.Trim()
                BatchSize = $batch; ItemsPerCsvFile = $perCsv; MaxRetries = $retries
                IncludeVersions = [bool]$chkVersions.IsChecked
                VersionsLimit = $verLimit; TargetLibraryNames = $targetLibs
                ExportFields = @($script:GuiExportFields)
                ExportMode = $exportMode
                ScriptRoot = $script:GuiScriptRoot
                PermissionColumns = $permColumns
                IncludeSubsites = [bool]$chkPermSubsites.IsChecked
                IncludeHiddenLists = [bool]$chkPermHidden.IsChecked
                IncludeSiteAdmins = [bool]$chkPermAdmins.IsChecked
                ExpandGroupMembers = [bool]$chkPermExpand.IsChecked
                IncludeInheritedItems = [bool]$chkPermInheritedItems.IsChecked
            }
            $formRoot.IsEnabled = $false; $btnStart.IsEnabled = $false; $btnCancel.IsEnabled = $true
            $script:WatchWorker = $true; $prgMain.Value = 0
            if ($exportMode -eq 'PermissionMatrix') { Write-LocalLog '開始匯出 Permission Matrix Report。' 'INFO' } else { Write-LocalLog '開始匯出文件庫項目。' 'INFO' }
            Start-BackgroundWorker
        }
        catch {
            $script:WatchWorker = $false
            $formRoot.IsEnabled = $true; $btnStart.IsEnabled = $true; $btnCancel.IsEnabled = $false
            $syncHash.WorkerState = 'Idle'; $syncHash.ProgressIndeterminate = $false
            [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法開始', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        }
    })
$window.Add_Closed({
        try { $timer.Stop() } catch {}
        $syncHash.CancelRequested = $true
        $script:WatchAuth = $false
        if ($script:CurrentPs) { try { $script:CurrentPs.Stop() } catch {}; try { $script:CurrentPs.Dispose() } catch {} }
        if ($script:CurrentRs) { try { $script:CurrentRs.Close() } catch {}; try { $script:CurrentRs.Dispose() } catch {} }
        if ($script:AuthPs) { try { $script:AuthPs.Stop() } catch {}; try { $script:AuthPs.Dispose() } catch {} }
        if ($script:AuthRs) { try { $script:AuthRs.Close() } catch {}; try { $script:AuthRs.Dispose() } catch {} }
    })
