#Requires -Version 5.1
<#
.SYNOPSIS
  Check_WindowAuthOnSite 的 WPF GUI 版本（Windows PowerShell 5.1）。
.DESCRIPTION
  架構對應：
  - 原始 $InputFile（網站清單，每行一個 URL） -> TxtInputFile +「瀏覽...」
  - 原始 $OutputFile（CSV 報表）               -> TxtOutputFile +「瀏覽...」
  - Connect-PnPOnline -CurrentCredentials 的權限判斷與 CSV 欄位保持不變
  - 連線與逐站檢查在背景 Runspace（MTA）執行
  - UI 執行緒只以 DispatcherTimer 讀取同步雜湊表，避免凍結與死結
.NOTES
  建議執行：
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\Check_WindowAuthOnSite_GUI.ps1"
  若不是 Windows PowerShell 5.1 的 STA 模式，腳本會自動重新開啟。
  不需要本機系統管理員；請用對目標網站具有 Windows 整合驗證權限的帳戶執行。
  需要支援 -CurrentCredentials 的 PnP 模組（SharePointPnPPowerShell2013/2016/2019 或傳統 Online 模組）。
#>

$winPs = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$isWindowsPowerShell = ($PSVersionTable.PSEdition -eq 'Desktop') -or ($PSVersionTable.PSVersion.Major -le 5)
$isSta = [System.Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA'
if ($env:GUI_SELFTEST -ne '1' -and ((-not $isWindowsPowerShell) -or (-not $isSta))) {
    if (-not (Test-Path -LiteralPath $winPs)) {
        Write-Error '找不到 Windows PowerShell 5.1，無法啟動 WPF 介面。'
        return
    }
    $argLine = '-NoProfile -ExecutionPolicy Bypass -STA -File "' + $PSCommandPath + '"'
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $winPs
    $psi.Arguments = $argLine
    $psi.WorkingDirectory = Split-Path -Parent $PSCommandPath
    $psi.UseShellExecute = $true
    [void][System.Diagnostics.Process]::Start($psi)
    if ($MyInvocation.InvocationName -ne '.') { exit 0 }
    return
}

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="SharePoint 網站權限檢查（Windows 認證）"
        Height="760" Width="960" MinHeight="640" MinWidth="860"
        WindowStartupLocation="CenterScreen" Background="#F3F3F3"
        FontFamily="Microsoft JhengHei UI" FontSize="13"
        UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <Style x:Key="PrimaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="Background" Value="#0067C0"/>
      <Setter Property="Padding" Value="18,8"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="MinWidth" Value="120"/>
      <Setter Property="FontSize" Value="14"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="TplBd" Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplBd" Property="Background" Value="#005A9E"/></Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="TplBd" Property="Background" Value="#B4B4B4"/>
                <Setter Property="Foreground" Value="#F7F7F7"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="SecondaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="#1A1A1A"/>
      <Setter Property="Background" Value="#F7F7F7"/>
      <Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Padding" Value="12,6"/>
      <Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="MinWidth" Value="90"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="TplBd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplBd" Property="Background" Value="#EAEAEA"/></Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="TplBd" Property="Background" Value="#F0F0F0"/>
                <Setter Property="Foreground" Value="#9A9A9A"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="8,5"/>
      <Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="FontSize" Value="13"/>
    </Style>
  </Window.Resources>
  <Grid Margin="20">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
    </Grid.RowDefinitions>
    <StackPanel Grid.Row="0" Margin="0,0,0,12">
      <TextBlock Text="SharePoint 網站權限檢查" FontSize="22" FontWeight="SemiBold" Foreground="#1A1A1A"/>
      <TextBlock TextWrapping="Wrap" Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12"
                 Text="使用目前 Windows 帳戶連線每個網站，判斷網站集合管理員、擁有者、成員或訪客權限，並匯出 CSV。長時間工作在背景執行，視窗不會凍結。"/>
    </StackPanel>
    <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" MaxHeight="280" Margin="0,0,0,12">
      <Border x:Name="FormRoot" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="16">
        <StackPanel>
          <TextBlock Text="網站清單檔案" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <TextBlock TextWrapping="Wrap" Foreground="#666666" FontSize="12" Margin="0,0,0,6" Text="文字檔，每行一個網站 URL。空白行會略過。預設指向原始腳本資料夾，而不是目前工作目錄。"/>
          <Grid Margin="0,0,0,12">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="TxtInputFile" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseInput" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <TextBlock Text="報表輸出檔案" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="TxtOutputFile" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseOutput" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
        </StackPanel>
      </Border>
    </ScrollViewer>
    <Grid Grid.Row="2" Margin="0,0,0,12">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>
      <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="0,0,0,8">
        <Button x:Name="BtnStart" Content="開始執行" Style="{StaticResource PrimaryButton}"/>
        <Button x:Name="BtnCancel" Content="取消" Style="{StaticResource SecondaryButton}" IsEnabled="False"/>
        <Button x:Name="BtnClearLog" Content="清除日誌" Style="{StaticResource SecondaryButton}"/>
      </StackPanel>
      <ProgressBar x:Name="PrgMain" Grid.Row="1" Height="8" Minimum="0" Maximum="100" Foreground="#0067C0" Background="#E5E5E5" BorderThickness="0" Margin="0,0,0,6"/>
      <TextBlock x:Name="TxtStatus" Grid.Row="2" Foreground="#5F5F5F" Text="就緒"/>
    </Grid>
    <Border Grid.Row="3" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="12">
      <DockPanel>
        <TextBlock DockPanel.Dock="Top" Text="執行日誌" FontWeight="SemiBold" Margin="0,0,0,8"/>
        <TextBox x:Name="TxtLog" IsReadOnly="True" FontFamily="Consolas" FontSize="12" BorderBrush="#E5E5E5" BorderThickness="1"
                 Background="#FFFFFF" Foreground="#1A1A1A" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                 TextWrapping="NoWrap" AcceptsReturn="True" IsUndoEnabled="False" VerticalContentAlignment="Top"/>
      </DockPanel>
    </Border>
  </Grid>
</Window>
"@

$stringReader = New-Object System.IO.StringReader $xaml
$xmlReader = [System.Xml.XmlReader]::Create($stringReader)
try {
    $window = [Windows.Markup.XamlReader]::Load($xmlReader)
}
catch {
    Write-Error ("無法載入介面： " + $_.Exception.Message)
    return
}
finally {
    $xmlReader.Close()
    $stringReader.Dispose()
}

function Get-Ctrl([string]$Name) {
    $ctrl = $window.FindName($Name)
    if (-not $ctrl) { throw "找不到控制項：$Name" }
    return $ctrl
}

$formRoot = Get-Ctrl 'FormRoot'
$txtInput = Get-Ctrl 'TxtInputFile'
$txtOutput = Get-Ctrl 'TxtOutputFile'
$btnBrowseInput = Get-Ctrl 'BtnBrowseInput'
$btnBrowseOutput = Get-Ctrl 'BtnBrowseOutput'
$btnStart = Get-Ctrl 'BtnStart'
$btnCancel = Get-Ctrl 'BtnCancel'
$btnClearLog = Get-Ctrl 'BtnClearLog'
$prgMain = Get-Ctrl 'PrgMain'
$txtStatus = Get-Ctrl 'TxtStatus'
$txtLog = Get-Ctrl 'TxtLog'

$originRoot = Split-Path -Parent $PSScriptRoot
$txtInput.Text = Join-Path $originRoot 'Site List.txt'
$txtOutput.Text = Join-Path $originRoot 'SitePermissionsReport.csv'

$syncHash = [hashtable]::Synchronized(@{
    LogLines = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
    WorkerState = 'Idle'
    WorkerMessage = ''
    ProgressValue = 0
    ProgressIndeterminate = $false
    StatusMessage = '就緒'
    CancelRequested = $false
    Config = $null
})

$script:CurrentPs = $null
$script:CurrentRs = $null
$script:AsyncResult = $null
$script:AsyncEnded = $true
$script:WatchWorker = $false
$script:LastProgressMode = ''
$script:LastStatus = ''

function Write-LocalLog([string]$Message, [string]$Level) {
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $txtLog.AppendText($line + [Environment]::NewLine)
    $txtLog.ScrollToEnd()
}

$workerScript = @'
$ErrorActionPreference = 'Continue'
function Write-UiLog {
    param([string]$Message, [string]$Level)
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    [void]$syncHash.LogLines.Add($line)
}
function Test-Cancelled {
    return [bool]$syncHash.CancelRequested
}
try {
    $cfg = $syncHash.Config
    $inputFile = [string]$cfg.InputFile
    $outputFile = [string]$cfg.OutputFile
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '正在載入 PnP 模組...'
    Write-UiLog '正在載入 PnP 模組...' 'INFO'

    $moduleCandidates = @(
        'SharePointPnPPowerShell2013',
        'SharePointPnPPowerShell2016',
        'SharePointPnPPowerShell2019',
        'SharePointPnPPowerShellOnline',
        'PnP.PowerShell'
    )
    foreach ($mod in $moduleCandidates) {
        if (Get-Module -ListAvailable -Name $mod) {
            Import-Module -Name $mod -ErrorAction Stop -DisableNameChecking
            break
        }
    }
    $cmd = Get-Command -Name Connect-PnPOnline -ErrorAction SilentlyContinue
    if (-not $cmd) {
        throw '找不到 Connect-PnPOnline。請先為 Windows PowerShell 5.1 安裝 SharePointPnPPowerShell2013、2016、2019 或傳統 Online 模組。'
    }
    if ($cmd.Parameters.Keys -notcontains 'CurrentCredentials') {
        throw ("模組 {0} 的 Connect-PnPOnline 不支援 -CurrentCredentials。請改用 SharePoint 2013/2016/2019 傳統 PnP 模組。" -f $cmd.ModuleName)
    }
    Write-UiLog ("已載入模組：{0}" -f $cmd.ModuleName) 'INFO'

    if (-not (Test-Path -LiteralPath $inputFile)) {
        throw "找不到網站清單檔案：$inputFile"
    }
    $siteUrls = @(Get-Content -LiteralPath $inputFile | Where-Object { $_.Trim() -ne '' })
    if ($siteUrls.Count -eq 0) {
        throw '網站清單沒有任何 URL。'
    }

    Write-UiLog ("開始檢查 {0} 個網站（使用目前 Windows 認證）..." -f $siteUrls.Count) 'INFO'
    $report = New-Object System.Collections.Generic.List[object]
    $index = 0
    $failCount = 0
    foreach ($rawUrl in $siteUrls) {
        if (Test-Cancelled) {
            $syncHash.WorkerState = 'Cancelled'
            $syncHash.WorkerMessage = '作業已取消。已完成的網站不會寫入尚未結束的這次報表。'
            $syncHash.StatusMessage = '已取消'
            $syncHash.ProgressIndeterminate = $false
            Write-UiLog '使用者已取消作業。' 'WARNING'
            return
        }
        $index++
        $url = $rawUrl.Trim()
        $syncHash.ProgressIndeterminate = $false
        $syncHash.ProgressValue = [math]::Round(($index / $siteUrls.Count) * 100, 0)
        $syncHash.StatusMessage = "正在檢查 ($index/$($siteUrls.Count)) $url"
        Write-UiLog "正在檢查網站：$url" 'INFO'
        try {
            Connect-PnPOnline -Url $url -CurrentCredentials -ErrorAction Stop
            $web = Get-PnPWeb -Includes EffectiveBasePermissions
            $currentUser = Get-PnPUser -Current -Includes IsSiteAdmin, LoginName -ErrorAction Stop
            $permissionLevel = 'No Access'
            if ($currentUser.IsSiteAdmin) {
                $permissionLevel = 'Site Collection Administrator'
            }
            elseif ($web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::ManageWeb)) {
                $permissionLevel = 'Site Owner (Full Control)'
            }
            elseif ($web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::EditListItems)) {
                $permissionLevel = 'Site Member (Edit / Contribute)'
            }
            elseif ($web.EffectiveBasePermissions.Has([Microsoft.SharePoint.Client.PermissionKind]::ViewPages)) {
                $permissionLevel = 'Site Visitor (Read)'
            }
            $report.Add([PSCustomObject]@{
                SiteURL         = $url
                UserLogin       = $currentUser.LoginName
                PermissionLevel = $permissionLevel
                Status          = 'Success'
            })
            Write-UiLog ("成功：{0} -> {1} ({2})" -f $url, $permissionLevel, $currentUser.LoginName) 'SUCCESS'
            try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
        }
        catch {
            $failCount++
            $message = $_.Exception.Message
            Write-UiLog "無法存取 ${url}：$message" 'ERROR'
            $report.Add([PSCustomObject]@{
                SiteURL         = $url
                UserLogin       = "$env:USERDOMAIN\$env:USERNAME"
                PermissionLevel = 'N/A'
                Status          = "Failed / Access Denied: $message"
            })
            try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
        }
    }

    $outDir = Split-Path -Parent $outputFile
    if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir | Out-Null
    }
    $report | Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8
    $okCount = $siteUrls.Count - $failCount
    $done = "處理完成。成功 $okCount 個，失敗 $failCount 個。報表已儲存至：$outputFile"
    Write-UiLog $done 'SUCCESS'
    $syncHash.ProgressValue = 100
    $syncHash.ProgressIndeterminate = $false
    $syncHash.StatusMessage = '完成'
    $syncHash.WorkerMessage = $done
    $syncHash.WorkerState = 'Completed'
}
catch {
    $syncHash.ProgressIndeterminate = $false
    if ($syncHash.CancelRequested) {
        $syncHash.WorkerState = 'Cancelled'
        $syncHash.WorkerMessage = '作業已取消。'
        $syncHash.StatusMessage = '已取消'
        Write-UiLog '作業已取消。' 'WARNING'
    }
    else {
        $syncHash.WorkerState = 'Failed'
        $syncHash.WorkerMessage = $_.Exception.Message
        $syncHash.StatusMessage = '發生錯誤'
        Write-UiLog $_.Exception.Message 'ERROR'
    }
}
'@
function Update-LogView {
    if ($syncHash.LogLines.Count -le 0) { return }
    $batch = $null
    $root = $syncHash.LogLines.SyncRoot
    [System.Threading.Monitor]::Enter($root)
    try {
        $batch = $syncHash.LogLines.ToArray()
        $syncHash.LogLines.Clear()
    }
    finally {
        [System.Threading.Monitor]::Exit($root)
    }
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
        try {
            $errText = (($script:CurrentPs.Streams.Error | ForEach-Object { $_.ToString() }) -join [Environment]::NewLine).Trim()
        } catch {}
        if (-not $errText) { $errText = '背景作業意外結束。' }
        if ($syncHash.CancelRequested) {
            $syncHash.WorkerState = 'Cancelled'
            $syncHash.WorkerMessage = '作業已取消。'
            $syncHash.StatusMessage = '已取消'
        }
        else {
            $syncHash.WorkerState = 'Failed'
            $syncHash.WorkerMessage = $errText
            $syncHash.StatusMessage = '發生錯誤'
        }
    }
    try { $script:CurrentPs.EndInvoke($script:AsyncResult) | Out-Null } catch {}
    try { $script:CurrentPs.Dispose() } catch {}
    try { $script:CurrentRs.Close(); $script:CurrentRs.Dispose() } catch {}
    $script:CurrentPs = $null
    $script:CurrentRs = $null
    $script:AsyncEnded = $true
}

function Start-BackgroundWorker {
    if ($script:CurrentPs) {
        try { $script:CurrentPs.Stop() } catch {}
        try { $script:CurrentPs.Dispose() } catch {}
    }
    if ($script:CurrentRs) {
        try { $script:CurrentRs.Close(); $script:CurrentRs.Dispose() } catch {}
    }
    $script:AsyncEnded = $false
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::MTA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()
    $rs.SessionStateProxy.SetVariable('syncHash', $syncHash)
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($workerScript)
    $script:CurrentPs = $ps
    $script:CurrentRs = $rs
    $script:AsyncResult = $ps.BeginInvoke()
}

function Show-WorkerResult {
    $formRoot.IsEnabled = $true
    $btnStart.IsEnabled = $true
    $btnCancel.IsEnabled = $false
    $prgMain.IsIndeterminate = $false
    $script:LastProgressMode = 'D'
    $finalState = [string]$syncHash.WorkerState
    $finalMessage = [string]$syncHash.WorkerMessage
    if ($finalState -eq 'Completed') {
        $prgMain.Value = 100
        $txtStatus.Text = '完成'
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

$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(150)
$timer.Add_Tick({
    Update-LogView
    $status = [string]$syncHash.StatusMessage
    if ($status -ne $script:LastStatus) {
        $txtStatus.Text = $status
        $script:LastStatus = $status
    }
    $indeterminate = [bool]$syncHash.ProgressIndeterminate
    $mode = 'D'
    if ($indeterminate) { $mode = 'I' }
    if ($mode -ne $script:LastProgressMode) {
        $prgMain.IsIndeterminate = $indeterminate
        $script:LastProgressMode = $mode
    }
    if (-not $indeterminate) {
        $prgMain.Value = [double]$syncHash.ProgressValue
    }
    Complete-WorkerIfFinished
    Update-LogView
    if ($script:WatchWorker -and $syncHash.WorkerState -ne 'Running' -and $syncHash.WorkerState -ne 'Idle') {
        $script:WatchWorker = $false
        Show-WorkerResult
    }
})

$btnBrowseInput.Add_Click({
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = '文字檔 (*.txt)|*.txt|所有檔案 (*.*)|*.*'
    $dlg.CheckFileExists = $true
    $dlg.Title = '選擇網站清單'
    if ($dlg.ShowDialog() -eq $true) { $txtInput.Text = $dlg.FileName }
})
$btnBrowseOutput.Add_Click({
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv|所有檔案 (*.*)|*.*'
    $dlg.FileName = 'SitePermissionsReport.csv'
    $dlg.Title = '儲存權限報表'
    $dlg.OverwritePrompt = $true
    if ($dlg.ShowDialog() -eq $true) { $txtOutput.Text = $dlg.FileName }
})
$btnClearLog.Add_Click({ $txtLog.Clear() })
$btnCancel.Add_Click({
    $syncHash.CancelRequested = $true
    $syncHash.StatusMessage = '正在取消，會在目前的網站呼叫結束後停止...'
    $txtStatus.Text = [string]$syncHash.StatusMessage
    $btnCancel.IsEnabled = $false
    Write-LocalLog '已送出取消要求。' 'WARNING'
})
$btnStart.Add_Click({
    $inputFile = $txtInput.Text.Trim()
    $outputFile = $txtOutput.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($inputFile) -or [string]::IsNullOrWhiteSpace($outputFile)) {
        [System.Windows.MessageBox]::Show($window, '請指定網站清單與報表輸出路徑。', '資料不完整', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }
    $syncHash.CancelRequested = $false
    $syncHash.WorkerState = 'Running'
    $syncHash.WorkerMessage = ''
    $syncHash.ProgressValue = 0
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '準備開始...'
    $syncHash.Config = @{
        InputFile  = $inputFile
        OutputFile = $outputFile
    }
    $formRoot.IsEnabled = $false
    $btnStart.IsEnabled = $false
    $btnCancel.IsEnabled = $true
    $script:WatchWorker = $true
    $prgMain.Value = 0
    Write-LocalLog '開始執行網站權限檢查。' 'INFO'
    try {
        Start-BackgroundWorker
    }
    catch {
        $script:WatchWorker = $false
        $formRoot.IsEnabled = $true
        $btnStart.IsEnabled = $true
        $btnCancel.IsEnabled = $false
        $syncHash.WorkerState = 'Failed'
        $syncHash.ProgressIndeterminate = $false
        [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法啟動', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
})

$window.Add_Closed({
    try { $timer.Stop() } catch {}
    $syncHash.CancelRequested = $true
    if ($script:CurrentPs) {
        try { $script:CurrentPs.Stop() } catch {}
        try { $script:CurrentPs.Dispose() } catch {}
    }
    if ($script:CurrentRs) {
        try { $script:CurrentRs.Close() } catch {}
        try { $script:CurrentRs.Dispose() } catch {}
    }
})

if ($env:GUI_SELFTEST -eq '1') {
    $names = [regex]::Matches($xaml, 'x:Name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($n in $names) {
        if ($n -like 'Tpl*') { continue }
        if (-not $window.FindName($n)) { [void]$missing.Add($n) }
    }
    if ($missing.Count -gt 0) { throw ("缺少控制項: " + ($missing -join ', ')) }
    $rs = [runspacefactory]::CreateRunspace()
    $rs.Open()
    $ps = [powershell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript('return "RUNSPACE_OK"')
    $result = $ps.Invoke()
    $ps.Dispose()
    $rs.Dispose()
    if ([string]$result -ne 'RUNSPACE_OK') { throw 'Runspace 自我測試失敗。' }
    Write-Output 'SELFTEST_OK'
    $window.Close()
    return
}

$timer.Start()
$null = $window.ShowDialog()