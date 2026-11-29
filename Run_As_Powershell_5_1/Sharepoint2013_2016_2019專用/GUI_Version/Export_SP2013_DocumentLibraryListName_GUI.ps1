#Requires -Version 5.1
<#
.SYNOPSIS
  Export_SP2013_DocumentLibraryListName 的 WPF GUI 版本（Windows PowerShell 5.1）。
.DESCRIPTION
  架構對應：
  - 兩份 CSOM DLL 路徑 -> TxtDllClient / TxtDllRuntime，可瀏覽，或一鍵改用同目錄 ISAPI、還原原始 UNC 路徑
  - $siteUrls            -> TxtSites（多行，每行一個 URL）
  - $outputFolder        -> TxtOutputFolder +「瀏覽...」
  - 清單過濾、CSV 欄位與日誌檔格式與原腳本相同
  - CSOM 查詢在背景 Runspace 執行；UI 以 DispatcherTimer 更新日誌與進度
.NOTES
  建議執行：
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\Export_SP2013_DocumentLibraryListName_掃瞄及輸出_GUI.ps1"
  非 Windows PowerShell 5.1 STA 時會自動重新開啟。
  不需要本機系統管理員；執行帳戶需能以 Windows 整合驗證讀取 SharePoint，並可寫入輸出資料夾。
  GUI 本身只用 .NET Framework 內建 WPF。SharePoint CSOM DLL 是原業務邏輯的執行依賴，不是介面套件。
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
        Title="匯出 SP2013 清單與文件庫清冊"
        Height="820" Width="980" MinHeight="680" MinWidth="880"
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
      <TextBlock Text="匯出清單與文件庫清冊" FontSize="22" FontWeight="SemiBold" Foreground="#1A1A1A"/>
      <TextBlock TextWrapping="Wrap" Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12"
                 Text="掃描多個 SharePoint 2013 網站，匯出非系統內建的清單與文件庫（含項目數與最後修改時間）。查詢在背景執行。"/>
    </StackPanel>
    <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" MaxHeight="340" Margin="0,0,0,12">
      <Border x:Name="FormRoot" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="16">
        <StackPanel>
          <TextBlock Text="SharePoint CSOM 組件" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <TextBlock TextWrapping="Wrap" Foreground="#666666" FontSize="12" Margin="0,0,0,6" Text="預設為原始腳本的 UNC 路徑。若這台電腦連不到該分享，可改用與本程式同目錄的 ISAPI。"/>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDllClient" Grid.Column="0" Margin="0,0,8,0" ToolTip="Microsoft.SharePoint.Client.dll"/>
            <Button x:Name="BtnBrowseDllClient" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDllRuntime" Grid.Column="0" Margin="0,0,8,0" ToolTip="Microsoft.SharePoint.Client.Runtime.dll"/>
            <Button x:Name="BtnBrowseDllRuntime" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
            <Button x:Name="BtnUseLocalIsapi" Content="改用同目錄 ISAPI" Style="{StaticResource SecondaryButton}"/>
            <Button x:Name="BtnUseOriginalIsapi" Content="還原原始路徑" Style="{StaticResource SecondaryButton}"/>
          </StackPanel>
          <TextBlock Text="網站 URL（每行一個）" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <TextBox x:Name="TxtSites" Height="88" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" VerticalContentAlignment="Top" TextWrapping="NoWrap"/>
          <TextBlock Text="輸出資料夾" FontWeight="SemiBold" Margin="0,12,0,4"/>
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBox x:Name="TxtOutputFolder" Grid.Column="0" Margin="0,0,8,0"/>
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
try { $window = [Windows.Markup.XamlReader]::Load($xmlReader) }
catch { Write-Error ("無法載入介面： " + $_.Exception.Message); return }
finally { $xmlReader.Close(); $stringReader.Dispose() }

function Get-Ctrl([string]$Name) {
    $ctrl = $window.FindName($Name)
    if (-not $ctrl) { throw "找不到控制項：$Name" }
    return $ctrl
}

$formRoot = Get-Ctrl 'FormRoot'
$txtDllClient = Get-Ctrl 'TxtDllClient'
$txtDllRuntime = Get-Ctrl 'TxtDllRuntime'
$txtSites = Get-Ctrl 'TxtSites'
$txtOutput = Get-Ctrl 'TxtOutputFolder'
$btnBrowseDllClient = Get-Ctrl 'BtnBrowseDllClient'
$btnBrowseDllRuntime = Get-Ctrl 'BtnBrowseDllRuntime'
$btnUseLocalIsapi = Get-Ctrl 'BtnUseLocalIsapi'
$btnUseOriginalIsapi = Get-Ctrl 'BtnUseOriginalIsapi'
$btnBrowseOutput = Get-Ctrl 'BtnBrowseOutput'
$btnStart = Get-Ctrl 'BtnStart'
$btnCancel = Get-Ctrl 'BtnCancel'
$btnClearLog = Get-Ctrl 'BtnClearLog'
$prgMain = Get-Ctrl 'PrgMain'
$txtStatus = Get-Ctrl 'TxtStatus'
$txtLog = Get-Ctrl 'TxtLog'

$script:OriginalClient = '\\TWDISHA102V\Shared\Insight Migration Document\ISAPI\Microsoft.SharePoint.Client.dll'
$script:OriginalRuntime = '\\TWDISHA102V\Shared\Insight Migration Document\ISAPI\Microsoft.SharePoint.Client.Runtime.dll'
$script:LocalClient = Join-Path (Join-Path $PSScriptRoot 'ISAPI') 'Microsoft.SharePoint.Client.dll'
$script:LocalRuntime = Join-Path (Join-Path $PSScriptRoot 'ISAPI') 'Microsoft.SharePoint.Client.Runtime.dll'
$txtDllClient.Text = $script:OriginalClient
$txtDllRuntime.Text = $script:OriginalRuntime
$txtSites.Text = "http://ishare02.mtr.com.hk/s/pt`r`nhttp://ishare02.mtr.com.hk/s/abc"
$txtOutput.Text = '\\TWDISHA102V\Shared\Insight Migration Document\iShare_SP2013_SIT'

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
function Get-SiteLines([string]$Text) {
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($Text -split "`r`n|`n|`r")) {
        $trim = $line.Trim()
        if ($trim.Length -gt 0 -and -not $trim.StartsWith('#')) { [void]$list.Add($trim) }
    }
    return ,$list.ToArray()
}

$workerScript = @'
$ErrorActionPreference = 'Continue'
function Write-UiLog {
    param([string]$Message, [string]$Level)
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    [void]$syncHash.LogLines.Add($line)
}
function Log-Message($message, $level, $color) {
    if (-not $level) { $level = 'INFO' }
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formattedMessage = "[$timestamp] : [$level] : $message"
    $uiLevel = 'INFO'
    if ($level -eq 'ERROR') { $uiLevel = 'ERROR' }
    elseif ($level -eq 'WARNING') { $uiLevel = 'WARNING' }
    elseif ($level -eq 'SUCCESS') { $uiLevel = 'SUCCESS' }
    Write-UiLog $formattedMessage $uiLevel
    if ($script:logFile) {
        Add-Content -Path $script:logFile -Value $formattedMessage -Encoding UTF8
    }
}
function Add-CsomAssembly([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { throw "找不到 DLL：$path" }
    $full = [System.IO.Path]::GetFullPath($path)
    foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) {
        try {
            if ($asm.Location -and ([string]::Compare($asm.Location, $full, $true) -eq 0)) {
                Write-UiLog "組件已載入，略過：$full" 'INFO'
                return
            }
        } catch {}
    }
    Add-Type -Path $full
    Write-UiLog "已載入：$full" 'INFO'
}
try {
    $cfg = $syncHash.Config
    $siteUrls = @($cfg.SiteUrls)
    $outputFolder = [string]$cfg.OutputFolder
    $dateSuffix = Get-Date -Format 'yyyyMMdd_HHmmss'
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '正在載入 SharePoint CSOM...'
    Add-CsomAssembly ([string]$cfg.DllRuntime)
    Add-CsomAssembly ([string]$cfg.DllClient)
    if (-not (Test-Path -LiteralPath $outputFolder)) {
        New-Item -ItemType Directory -Path $outputFolder | Out-Null
        Write-UiLog "已建立輸出資料夾：$outputFolder" 'INFO'
    }
    $script:logFile = Join-Path $outputFolder ("Audit_Log_$dateSuffix.log")
    $index = 0
    $okSites = 0
    $badSites = 0
    foreach ($siteUrl in $siteUrls) {
        if ($syncHash.CancelRequested) {
            $syncHash.WorkerState = 'Cancelled'
            $syncHash.WorkerMessage = '作業已取消。已完成的網站報表會保留。'
            $syncHash.StatusMessage = '已取消'
            $syncHash.ProgressIndeterminate = $false
            Log-Message '使用者已取消作業。' 'WARNING' 'Yellow'
            return
        }
        $index++
        $syncHash.ProgressIndeterminate = $false
        $syncHash.ProgressValue = [math]::Round((($index - 1) / $siteUrls.Count) * 100, 0)
        $syncHash.StatusMessage = "正在掃描 ($index/$($siteUrls.Count)) $siteUrl"
        Log-Message "正在連線並掃描網站: $siteUrl" 'INFO' 'Cyan'
        $ctx = $null
        try {
            $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
            $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
            $lists = $ctx.Web.Lists
            $ctx.Load($lists, 'Include(Title, Hidden, IsCatalog, BaseTemplate, BaseType, ItemCount, LastItemModifiedDate, Id)')
            $ctx.ExecuteQuery()
            $listInventory = New-Object System.Collections.Generic.List[PSObject]
            foreach ($list in $lists) {
                if ($list.Hidden -or $list.IsCatalog -or ($list.BaseTemplate -in @(544, 545, 546, 548, 850, 115))) { continue }
                $listInventory.Add([PSCustomObject]@{
                    ScanTime        = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
                    SiteURL         = $siteUrl
                    ListTitle       = $list.Title
                    ListID          = $list.Id
                    BaseType        = $list.BaseType
                    Template        = $list.BaseTemplate
                    ItemCount       = $list.ItemCount
                    LastModified    = $list.LastItemModifiedDate.ToString('yyyy-MM-dd HH:mm:ss')
                    MigrationStatus = 'Pending'
                })
            }
            if ($listInventory.Count -gt 0) {
                $safeName = ($siteUrl -replace 'https?://', '' -replace '[^a-zA-Z0-9]', '_').Trim('_')
                $reportPath = Join-Path $outputFolder ("Report_Inventory_${safeName}_$dateSuffix.csv")
                $listInventory | Export-Csv -Path $reportPath -NoTypeInformation -Encoding UTF8
                Log-Message "成功匯出 $($listInventory.Count) 個業務清單: $reportPath" 'SUCCESS' 'Green'
                $okSites++
            }
            else {
                Log-Message '該網站未發現符合條件的業務清單。' 'WARNING' 'Yellow'
                $okSites++
            }
        }
        catch {
            $badSites++
            Log-Message "無法處理網站 $siteUrl : $($_.Exception.Message)" 'ERROR' 'Red'
        }
        finally {
            if ($ctx) { $ctx.Dispose() }
        }
        $syncHash.ProgressValue = [math]::Round(($index / $siteUrls.Count) * 100, 0)
    }
    Log-Message '所有網站掃描完成。' 'INFO' 'White'
    $summary = "掃描結束。網站成功或無符合清單 $okSites 個，失敗 $badSites 個。日誌：$script:logFile"
    Write-UiLog $summary 'INFO'
    $syncHash.ProgressIndeterminate = $false
    $syncHash.ProgressValue = 100
    if ($badSites -gt 0 -and $okSites -eq 0) {
        $syncHash.StatusMessage = '發生錯誤'
        $syncHash.WorkerState = 'Failed'
        $syncHash.WorkerMessage = $summary
    }
    else {
        $syncHash.StatusMessage = '完成'
        $syncHash.WorkerState = 'Completed'
        $syncHash.WorkerMessage = $summary
    }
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
        if ($syncHash.CancelRequested) {
            $syncHash.WorkerState = 'Cancelled'; $syncHash.WorkerMessage = '作業已取消。'; $syncHash.StatusMessage = '已取消'
        } else {
            $syncHash.WorkerState = 'Failed'; $syncHash.WorkerMessage = $errText; $syncHash.StatusMessage = '發生錯誤'
        }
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
    } elseif ($finalState -eq 'Cancelled') {
        $txtStatus.Text = '已取消'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '已取消', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
    } else {
        $txtStatus.Text = '發生錯誤'
        [System.Windows.MessageBox]::Show($window, $finalMessage, '發生錯誤', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Error) | Out-Null
    }
}
function Select-Folder([string]$Description, [string]$Current) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $Description
    $dlg.ShowNewFolderButton = $true
    if ($Current -and ($Current -notmatch '^\\\\') -and (Test-Path -LiteralPath $Current)) { $dlg.SelectedPath = $Current }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
    return $null
}
function Select-Dll([string]$Title) {
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Filter = 'DLL (*.dll)|*.dll|所有檔案 (*.*)|*.*'
    $dlg.CheckFileExists = $true
    $dlg.Title = $Title
    if ($dlg.ShowDialog() -eq $true) { return $dlg.FileName }
    return $null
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
    Complete-WorkerIfFinished
    Update-LogView
    if ($script:WatchWorker -and $syncHash.WorkerState -ne 'Running' -and $syncHash.WorkerState -ne 'Idle') {
        $script:WatchWorker = $false
        Show-WorkerResult
    }
})

$btnBrowseDllClient.Add_Click({ $p = Select-Dll '選擇 Microsoft.SharePoint.Client.dll'; if ($p) { $txtDllClient.Text = $p } })
$btnBrowseDllRuntime.Add_Click({ $p = Select-Dll '選擇 Microsoft.SharePoint.Client.Runtime.dll'; if ($p) { $txtDllRuntime.Text = $p } })
$btnUseLocalIsapi.Add_Click({ $txtDllClient.Text = $script:LocalClient; $txtDllRuntime.Text = $script:LocalRuntime })
$btnUseOriginalIsapi.Add_Click({ $txtDllClient.Text = $script:OriginalClient; $txtDllRuntime.Text = $script:OriginalRuntime })
$btnBrowseOutput.Add_Click({ $p = Select-Folder '選擇報表輸出資料夾' $txtOutput.Text; if ($p) { $txtOutput.Text = $p } })
$btnClearLog.Add_Click({ $txtLog.Clear() })
$btnCancel.Add_Click({
    $syncHash.CancelRequested = $true
    $syncHash.StatusMessage = '正在取消，會在目前的網站呼叫結束後停止...'
    $txtStatus.Text = [string]$syncHash.StatusMessage
    $btnCancel.IsEnabled = $false
    Write-LocalLog '已送出取消要求。' 'WARNING'
})
$btnStart.Add_Click({
    $sites = @(Get-SiteLines $txtSites.Text)
    if ($sites.Count -eq 0 -or [string]::IsNullOrWhiteSpace($txtOutput.Text) -or [string]::IsNullOrWhiteSpace($txtDllClient.Text) -or [string]::IsNullOrWhiteSpace($txtDllRuntime.Text)) {
        [System.Windows.MessageBox]::Show($window, '請填寫兩份 CSOM DLL、至少一個網站 URL，以及輸出資料夾。', '資料不完整', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
        return
    }
    $syncHash.CancelRequested = $false
    $syncHash.WorkerState = 'Running'
    $syncHash.WorkerMessage = ''
    $syncHash.ProgressValue = 0
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '準備開始...'
    $syncHash.Config = @{
        DllClient    = $txtDllClient.Text.Trim()
        DllRuntime   = $txtDllRuntime.Text.Trim()
        SiteUrls     = $sites
        OutputFolder = $txtOutput.Text.Trim()
    }
    $formRoot.IsEnabled = $false
    $btnStart.IsEnabled = $false
    $btnCancel.IsEnabled = $true
    $script:WatchWorker = $true
    $prgMain.Value = 0
    Write-LocalLog '開始掃描清單與文件庫。' 'INFO'
    try { Start-BackgroundWorker }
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
    if ($script:CurrentPs) { try { $script:CurrentPs.Stop() } catch {}; try { $script:CurrentPs.Dispose() } catch {} }
    if ($script:CurrentRs) { try { $script:CurrentRs.Close() } catch {}; try { $script:CurrentRs.Dispose() } catch {} }
})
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
    Write-Output 'SELFTEST_OK'
    $window.Close()
    return
}
$timer.Start()
$null = $window.ShowDialog()