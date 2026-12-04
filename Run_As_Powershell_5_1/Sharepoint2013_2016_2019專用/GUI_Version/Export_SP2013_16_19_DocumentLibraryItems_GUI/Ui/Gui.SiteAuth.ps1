# Ui/Gui.SiteAuth.ps1
# 網站驗證的畫面流程。實際連線在 Runspace/SiteAuthWorker.ps1。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
}

function Complete-AuthIfFinished {
    if ($script:AuthEnded -or -not $script:AuthPs) { return }
    $state = $script:AuthPs.InvocationStateInfo.State
    if ($state -eq 'Running' -or $state -eq 'NotStarted') { return }
    if ([string]$syncHash.AuthState -eq 'Running') {
        $errText = ''
        try { $errText = (($script:AuthPs.Streams.Error | ForEach-Object { $_.ToString() }) -join ' ').Trim() } catch {}
        if ([string]::IsNullOrWhiteSpace($errText)) { $errText = '驗證作業意外結束。' }
        $syncHash.AuthState = 'Failed'
        $syncHash.AuthMessage = $errText
        $syncHash.StatusMessage = '驗證失敗'
        $syncHash.ProgressIndeterminate = $false
    }
    try { $script:AuthPs.EndInvoke($script:AuthAsync) | Out-Null } catch {}
    try { $script:AuthPs.Dispose() } catch {}
    try { $script:AuthRs.Close(); $script:AuthRs.Dispose() } catch {}
    $script:AuthPs = $null; $script:AuthRs = $null; $script:AuthAsync = $null; $script:AuthEnded = $true
}
function Show-AuthResult {
    $formRoot.IsEnabled = $true
    $btnStart.IsEnabled = $true
    $btnCancel.IsEnabled = $false
    $btnAuthSite.Content = '驗證連線'
    $prgMain.IsIndeterminate = $false
    $script:LastProgressMode = 'D'
    $syncHash.ProgressIndeterminate = $false
    if ($syncHash.AuthCancelRequested) {
        $syncHash.AuthCancelRequested = $false
        $script:AuthVerified = $false
        $script:AuthSiteUrl = ''
        Reset-LibraryPicker '請先驗證網站'
        $txtAuthResult.Text = '已取消網站驗證。'
        $txtAuthResult.Foreground = [System.Windows.Media.Brushes]::DarkGoldenrod
        $txtStatus.Text = '已取消驗證'
        $script:LastStatus = '已取消驗證'
        $syncHash.StatusMessage = '已取消驗證'
        return
    }
    if ([string]$syncHash.AuthState -eq 'Succeeded' -and $syncHash.AuthResult -and $syncHash.AuthResult.Ok) {
        $result = $syncHash.AuthResult
        $pnlLibraries.Children.Clear()
        $remoteNames = $result.Libraries
        if ($remoteNames) {
            foreach ($name in @($remoteNames)) {
                if (-not [string]::IsNullOrWhiteSpace([string]$name)) { Add-LibraryChoice ([string]$name) $true }
            }
        }
        $count = @($pnlLibraries.Children).Count
        $script:AuthVerified = $true
        $script:AuthSiteUrl = [string]$result.SiteUrl
        $tglLibraries.IsEnabled = ($count -gt 0)
        Update-LibrarySummary
        if ($result.RoleDefinitions) { Add-DiscoveredPermissionRoles $result.RoleDefinitions }
        $accountText = ''
        if (-not [string]::IsNullOrWhiteSpace([string]$result.Account)) { $accountText = '；帳戶 ' + [string]$result.Account }
        $txtAuthResult.Text = '驗證成功：' + [string]$result.SiteTitle + $accountText + '。可複選 ' + $count + ' 個文件庫。'
        $txtAuthResult.Foreground = [System.Windows.Media.Brushes]::ForestGreen
        $txtStatus.Text = '驗證成功'
        $script:LastStatus = '驗證成功'
        if ($count -eq 0) {
            $txtLibrarySummary.Text = '此網站沒有可匯出的文件庫'
            if ((Get-SelectedExportMode) -eq 'PermissionMatrix') { return }
            [System.Windows.MessageBox]::Show($window, '已連接網站，但沒有可匯出的文件庫（文件庫範本且未隱藏）。', '驗證成功', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        }
        return
    }
    $script:AuthVerified = $false
    $script:AuthSiteUrl = ''
    Reset-LibraryPicker '請先驗證網站'
    $message = [string]$syncHash.AuthMessage
    if ([string]::IsNullOrWhiteSpace($message)) { $message = '無法連接網站。' }
    $short = $message
    if ($short.Length -gt 300) { $short = $short.Substring(0, 300) + '...' }
    $txtAuthResult.Text = '驗證失敗：' + $short
    $txtAuthResult.Foreground = [System.Windows.Media.Brushes]::Firebrick
    $txtStatus.Text = '驗證失敗'
    $script:LastStatus = '驗證失敗'
    $dialogText = $message
    if ($dialogText.Length -gt 1200) { $dialogText = $dialogText.Substring(0, 1200) + '...' }
    [System.Windows.MessageBox]::Show($window, $dialogText, '驗證失敗', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
}
function Start-SiteAuth {
    if ($syncHash.WorkerState -eq 'Running') {
        [System.Windows.MessageBox]::Show($window, '匯出進行中，請先等待或取消。', '無法驗證', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }
    if ($script:WatchAuth) { return }
    try {
        $url = Get-NormalizedSiteUrl $txtSite.Text
        $dllClient = $txtDllClient.Text.Trim()
        $dllRuntime = $txtDllRuntime.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($dllClient) -or [string]::IsNullOrWhiteSpace($dllRuntime)) { throw '請先指定兩份 SharePoint CSOM DLL。' }
        if (-not (Test-Path -LiteralPath $dllClient)) { throw "找不到 DLL：$dllClient" }
        if (-not (Test-Path -LiteralPath $dllRuntime)) { throw "找不到 DLL：$dllRuntime" }
    }
    catch {
        [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法驗證', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }
    Reset-LibraryPicker '正在載入文件庫...'
    $script:AuthVerified = $false
    $script:AuthSiteUrl = ''
    $txtAuthResult.Text = '正在使用目前 Windows 帳戶驗證...'
    $txtAuthResult.Foreground = [System.Windows.Media.Brushes]::DimGray
    $btnAuthSite.Content = '驗證中...'
    $formRoot.IsEnabled = $false
    $btnStart.IsEnabled = $false
    $syncHash.AuthResult = $null
    $syncHash.AuthMessage = ''
    $syncHash.AuthCancelRequested = $false
    $syncHash.AuthState = 'Running'
    $btnCancel.IsEnabled = $true
    $syncHash.StatusMessage = '正在驗證網站連線...'
    $syncHash.ProgressIndeterminate = $true
    $txtStatus.Text = '正在驗證網站連線...'
    $script:LastStatus = '正在驗證網站連線...'
    if ($script:AuthPs) { try { $script:AuthPs.Stop() } catch {}; try { $script:AuthPs.Dispose() } catch {} }
    if ($script:AuthRs) { try { $script:AuthRs.Close(); $script:AuthRs.Dispose() } catch {} }
    $script:AuthEnded = $false
    $script:WatchAuth = $false
    $rs = $null
    $ps = $null
    try {
        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
        $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $rs.Open()
        $rs.SessionStateProxy.SetVariable('syncHash', $syncHash)
        $rs.SessionStateProxy.SetVariable('authSiteUrl', $url)
        $rs.SessionStateProxy.SetVariable('authDllClient', $dllClient)
        $rs.SessionStateProxy.SetVariable('authDllRuntime', $dllRuntime)
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript($authScript)
        $script:AuthPs = $ps
        $script:AuthRs = $rs
        $script:AuthAsync = $ps.BeginInvoke()
        $script:WatchAuth = $true
    }
    catch {
        $script:WatchAuth = $false
        $script:AuthEnded = $true
        $syncHash.AuthState = 'Failed'
        $syncHash.ProgressIndeterminate = $false
        if ($ps) { try { $ps.Dispose() } catch {} }
        if ($rs) { try { $rs.Close(); $rs.Dispose() } catch {} }
        $script:AuthPs = $null; $script:AuthRs = $null; $script:AuthAsync = $null
        $formRoot.IsEnabled = $true
        $btnStart.IsEnabled = $true
        $btnCancel.IsEnabled = $false
        $btnAuthSite.Content = '驗證連線'
        Reset-LibraryPicker '請先驗證網站'
        [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法驗證', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
}
