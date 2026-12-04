# Ui/Gui.WorkerUi.ps1
# 把背景 Runspace 的日誌與進度拉回畫面，並提供資料夾、DLL 與網站 URL 檢查。
# Start-BackgroundWorker 執行的是入口組成的 $workerScript，不是這個檔案本身。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
}

function Update-LogView {
    if ($syncHash.LogLines.Count -le 0) { return }
    $batch = $null
    $root = $syncHash.LogLines.SyncRoot
    [System.Threading.Monitor]::Enter($root)
    try { $batch = $syncHash.LogLines.ToArray(); $syncHash.LogLines.Clear() }
    finally { [System.Threading.Monitor]::Exit($root) }
    if ($batch -and @($batch).Count -gt 0) {
        $txtLog.AppendText((@($batch) -join [Environment]::NewLine) + [Environment]::NewLine)
        $txtLog.ScrollToEnd()
    }
}
function Complete-WorkerIfFinished {
    if ($script:AsyncEnded -or -not $script:CurrentPs) { return }
    $state = $script:CurrentPs.InvocationStateInfo.State
    if ($state -eq 'Running' -or $state -eq 'NotStarted') { return }
    if ($syncHash.WorkerState -eq 'Running') {
        $errText = ''
        try { $errText = (($script:CurrentPs.Streams.Error | ForEach-Object { $_.ToString() }) -join [Environment]::NewLine).Trim() } catch {}
        if (-not $errText) { $errText = '背景作業意外結束。' }
        if ($syncHash.CancelRequested) { $syncHash.WorkerState = 'Cancelled'; $syncHash.WorkerMessage = '作業已取消。'; $syncHash.StatusMessage = '已取消' }
        else { $syncHash.WorkerState = 'Failed'; $syncHash.WorkerMessage = $errText; $syncHash.StatusMessage = '發生錯誤' }
    }
    try { $script:CurrentPs.EndInvoke($script:AsyncResult) | Out-Null } catch {}
    try { $script:CurrentPs.Dispose() } catch {}
    try { $script:CurrentRs.Close(); $script:CurrentRs.Dispose() } catch {}
    $script:CurrentPs = $null; $script:CurrentRs = $null; $script:AsyncEnded = $true
}
function Start-BackgroundWorker {
    if ($script:CurrentPs) { try { $script:CurrentPs.Stop() } catch {}; try { $script:CurrentPs.Dispose() } catch {} }
    if ($script:CurrentRs) { try { $script:CurrentRs.Close(); $script:CurrentRs.Dispose() } catch {} }
    $script:AsyncEnded = $false
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('syncHash', $syncHash)
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($workerScript)
    $script:CurrentPs = $ps; $script:CurrentRs = $rs; $script:AsyncResult = $ps.BeginInvoke()
}
function Show-WorkerResult {
    $formRoot.IsEnabled = $true; $btnStart.IsEnabled = $true; $btnCancel.IsEnabled = $false
    $prgMain.IsIndeterminate = $false; $script:LastProgressMode = 'D'
    $finalState = [string]$syncHash.WorkerState; $finalMessage = [string]$syncHash.WorkerMessage
    if ($finalState -eq 'Completed') {
        $prgMain.Value = 100; $txtStatus.Text = '完成'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '完成', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
    }
    elseif ($finalState -eq 'Cancelled') {
        $txtStatus.Text = '已取消'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '已取消', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
    }
    else {
        $txtStatus.Text = '發生錯誤'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '發生錯誤', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
}
function Select-Folder([string]$Description, [string]$Current) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $Description; $dlg.ShowNewFolderButton = $true
    if ($Current -and ($Current -notmatch '^\\\\') -and (Test-Path -LiteralPath $Current)) { $dlg.SelectedPath = $Current }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
    return $null
}
function Select-Dll([string]$Title) {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = 'DLL (*.dll)|*.dll|所有檔案 (*.*)|*.*'; $dlg.CheckFileExists = $true; $dlg.Title = $Title
    if ($dlg.ShowDialog() -eq $true) { return $dlg.FileName }
    return $null
}
function Get-NormalizedSiteUrl([string]$Text) {
    if ([string]::IsNullOrWhiteSpace($Text)) { throw '請輸入一個 SharePoint 網站 URL。' }
    $value = $Text.Trim()
    $uri = $null
    if (-not [System.Uri]::TryCreate($value, [System.UriKind]::Absolute, [ref]$uri)) {
        throw '網站 URL 格式不正確，請輸入完整的 http 或 https 網址。'
    }
    if ($uri.Scheme -ne 'http' -and $uri.Scheme -ne 'https') { throw '網站 URL 必須是 http 或 https。' }
    return $uri.AbsoluteUri.TrimEnd('/')
}
