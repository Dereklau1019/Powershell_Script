#Requires -Version 5.1
<#
.SYNOPSIS
  Sync_SP2013_List_Permission_to_NAS 的 WPF GUI 版本（Windows PowerShell 5.1）。
.DESCRIPTION
  架構對應：
  - $defaultSP2013Url -> TxtSiteUrl
  - $defaultNASPath   -> TxtNasPath +「瀏覽...」
  - $csomPath         -> TxtCsomFolder（資料夾內需有 Client.dll 與 Runtime.dll）
  - $ADGroupPrefix    -> TxtPrefix
  - $SyncModeConfig   -> CmbSyncMode（全部 / 僅文件庫 / 僅清單，預設僅清單）
  - 權限對應、SharePoint 群組加前綴、只新增 ACL、CSV 欄位維持原邏輯
  - 同步在背景 Runspace 執行；開始前會再確認一次，因為這會修改 NAS ACL
.NOTES
  建議執行：
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\Sync_SP2013_List_Permission_to_NAS_同步SP2013權限到NAS_GUI.ps1"
  非 Windows PowerShell 5.1 STA 時會自動重新開啟。
  不強制本機系統管理員。執行帳戶必須能讀取 SharePoint，並且對目的 NAS 具有變更 ACL 的權限。
  此程式只新增允許規則，不會移除 NAS 上既有的 ACL。
#>
$winPs = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$isWindowsPowerShell = ($PSVersionTable.PSEdition -eq 'Desktop') -or ($PSVersionTable.PSVersion.Major -le 5)
$isSta = [System.Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA'
if ($env:GUI_SELFTEST -ne '1' -and ((-not $isWindowsPowerShell) -or (-not $isSta))) {
    if (-not (Test-Path -LiteralPath $winPs)) { Write-Error '找不到 Windows PowerShell 5.1，無法啟動 WPF 介面。'; return }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $winPs
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -File "' + $PSCommandPath + '"'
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
        Title="同步 SP2013 清單權限到 NAS"
        Height="840" Width="1000" MinHeight="680" MinWidth="900"
        WindowStartupLocation="CenterScreen" Background="#F3F3F3"
        FontFamily="Microsoft JhengHei UI" FontSize="13"
        UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <Style x:Key="PrimaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="White"/><Setter Property="Background" Value="#0067C0"/>
      <Setter Property="Padding" Value="18,8"/><Setter Property="Margin" Value="0,0,8,0"/>
      <Setter Property="MinWidth" Value="120"/><Setter Property="FontSize" Value="14"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="TplBd" Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplBd" Property="Background" Value="#005A9E"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="TplBd" Property="Background" Value="#B4B4B4"/><Setter Property="Foreground" Value="#F7F7F7"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="SecondaryButton" TargetType="Button">
      <Setter Property="Foreground" Value="#1A1A1A"/><Setter Property="Background" Value="#F7F7F7"/><Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Padding" Value="12,6"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="MinWidth" Value="90"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="TplBd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplBd" Property="Background" Value="#EAEAEA"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="TplBd" Property="Background" Value="#F0F0F0"/><Setter Property="Foreground" Value="#9A9A9A"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="TextBox">
      <Setter Property="Padding" Value="8,5"/><Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Background" Value="#FFFFFF"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="FontSize" Value="13"/>
    </Style>
  </Window.Resources>
  <Grid Margin="20">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/>
    </Grid.RowDefinitions>
    <StackPanel Grid.Row="0" Margin="0,0,0,12">
      <TextBlock Text="同步 SharePoint 權限到 NAS" FontSize="22" FontWeight="SemiBold" Foreground="#1A1A1A"/>
      <TextBlock TextWrapping="Wrap" Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12" Text="依 SharePoint 清單或文件庫的直接權限，在對應的 NAS 資料夾新增 NTFS 允許規則。不會刪除既有權限。"/>
    </StackPanel>
    <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" MaxHeight="360" Margin="0,0,0,12">
      <Border x:Name="FormRoot" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="16">
        <StackPanel>
          <TextBlock TextWrapping="Wrap" Margin="0,0,0,12" Foreground="#8A4B08" FontSize="12" Text="注意：按下開始並確認後，會修改 NAS 資料夾 ACL。請先核對網站、NAS 路徑與同步範圍。"/>
          <TextBlock Text="SharePoint 網站 URL" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <TextBox x:Name="TxtSiteUrl" Margin="0,0,0,10"/>
          <TextBlock Text="NAS 目標資料夾" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Grid Margin="0,0,0,10">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtNasPath" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseNas" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <TextBlock Text="CSOM 組件資料夾" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtCsomFolder" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseCsom" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <StackPanel Orientation="Horizontal" Margin="0,0,0,10">
            <Button x:Name="BtnUseLocalIsapi" Content="改用同目錄 ISAPI" Style="{StaticResource SecondaryButton}"/>
            <Button x:Name="BtnUseOriginalIsapi" Content="還原原始路徑" Style="{StaticResource SecondaryButton}"/>
          </StackPanel>
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
            <StackPanel Grid.Column="0">
              <TextBlock Text="AD 群組前綴" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtPrefix"/>
            </StackPanel>
            <StackPanel Grid.Column="2">
              <TextBlock Text="同步範圍" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <ComboBox x:Name="CmbSyncMode" SelectedIndex="2">
                <ComboBoxItem Content="全部（All）" Tag="All"/>
                <ComboBoxItem Content="僅文件庫（Library）" Tag="Library"/>
                <ComboBoxItem Content="僅清單（List）" Tag="List"/>
              </ComboBox>
            </StackPanel>
          </Grid>
        </StackPanel>
      </Border>
    </ScrollViewer>
    <Grid Grid.Row="2" Margin="0,0,0,12">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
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
$txtSite = Get-Ctrl 'TxtSiteUrl'
$txtNas = Get-Ctrl 'TxtNasPath'
$txtCsom = Get-Ctrl 'TxtCsomFolder'
$txtPrefix = Get-Ctrl 'TxtPrefix'
$cmbMode = Get-Ctrl 'CmbSyncMode'
$btnBrowseNas = Get-Ctrl 'BtnBrowseNas'
$btnBrowseCsom = Get-Ctrl 'BtnBrowseCsom'
$btnUseLocalIsapi = Get-Ctrl 'BtnUseLocalIsapi'
$btnUseOriginalIsapi = Get-Ctrl 'BtnUseOriginalIsapi'
$btnStart = Get-Ctrl 'BtnStart'
$btnCancel = Get-Ctrl 'BtnCancel'
$btnClearLog = Get-Ctrl 'BtnClearLog'
$prgMain = Get-Ctrl 'PrgMain'
$txtStatus = Get-Ctrl 'TxtStatus'
$txtLog = Get-Ctrl 'TxtLog'
$script:OriginalCsom = '\\TWDISHA102V\Shared\Latest Script\ISAPI_DLL'
$script:LocalCsom = Join-Path $PSScriptRoot 'ISAPI'
$txtSite.Text = 'http://ishare02.mtr.com.hk/s/cop/arch'
$txtNas.Text = '\\10.247.16.139\poccwp\Insight Testing\s\cop\arch_Sync_Test'
$txtCsom.Text = $script:OriginalCsom
$txtPrefix.Text = 'CWP_s_cop_env_'
$syncHash = [hashtable]::Synchronized(@{
    LogLines = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
    WorkerState = 'Idle'; WorkerMessage = ''; ProgressValue = 0; ProgressIndeterminate = $false
    StatusMessage = '就緒'; CancelRequested = $false; Config = $null
})
$script:CurrentPs = $null; $script:CurrentRs = $null; $script:AsyncResult = $null
$script:AsyncEnded = $true; $script:WatchWorker = $false; $script:LastProgressMode = ''; $script:LastStatus = ''
function Write-LocalLog([string]$Message, [string]$Level) {
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $txtLog.AppendText($line + [Environment]::NewLine); $txtLog.ScrollToEnd()
}
$workerScript = @'
$ErrorActionPreference = 'Continue'
function Write-UiLog {
    param([string]$Message, [string]$Level)
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    [void]$syncHash.LogLines.Add($line)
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
function Write-Log {
    param($Action, $TargetName, $Status, $Message, $AccountName = '', $PermissionLevel = '')
    $entry = [PSCustomObject]@{
        Time = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Action = $Action
        Target = $TargetName
        Status = $Status
        Account = $AccountName
        Perm = $PermissionLevel
        Message = $Message
    }
    [void]$script:LogData.Add($entry)
    $line = '[{0}] {1} | {2}' -f $Status, $TargetName, $Message
    if ($AccountName) { $line += " ($AccountName)" }
    $level = 'INFO'
    $prefix = '訊息'
    if ($Status -eq 'Error' -or $Status -eq 'Failed') { $level = 'ERROR'; $prefix = '錯誤' }
    elseif ($Status -eq 'Warning') { $level = 'WARNING'; $prefix = '警告' }
    elseif ($Status -eq 'Success' -or $Status -eq 'Complete') { $level = 'SUCCESS'; $prefix = '成功' }
    Write-UiLog ("{0}：{1}" -f $prefix, $line) $level
}
function Get-SPPermissionMapping {
    param($RoleBindings)
    $roles = @($RoleBindings | ForEach-Object { $_.Name })
    if ($roles -contains 'Full Control') { return 'FullControl' }
    if ($roles -contains 'Design' -or $roles -contains 'Edit' -or $roles -contains 'Manage Hierarchy') { return 'Modify' }
    if ($roles -contains 'Read' -or $roles -contains 'View Only') { return 'ReadAndExecute' }
    return 'ReadAndExecute'
}
function Sync-AclIncremental {
    param($objectName, $sharePointObject, $targetPath, $context)
    try {
        if (-not (Test-Path -LiteralPath $targetPath)) {
            Write-Log 'Skip' $objectName 'Warning' 'NAS path does not exist'
            return
        }
        $acl = Get-Acl -LiteralPath $targetPath
        $modified = $false
        $context.Load($sharePointObject.RoleAssignments)
        $context.ExecuteQuery()
        foreach ($ra in $sharePointObject.RoleAssignments) {
            if ($syncHash.CancelRequested) { return }
            $context.Load($ra.Member)
            $context.Load($ra.RoleDefinitionBindings)
            $context.ExecuteQuery()
            $loginName = $ra.Member.LoginName
            $rawAccount = if ($loginName.Contains('|')) { $loginName.Split('|')[-1] } else { $loginName }
            $account = $rawAccount
            if ($ra.Member.PrincipalType -eq [Microsoft.SharePoint.Client.Utilities.PrincipalType]::SharePointGroup) {
                if ($rawAccount -notlike "$ADGroupPrefix*") { $account = "$ADGroupPrefix$rawAccount" }
            }
            $fsRights = Get-SPPermissionMapping $ra.RoleDefinitionBindings
            try {
                $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
                    $account, $fsRights, 'ContainerInherit,ObjectInherit', 'None', 'Allow')
                $acl.AddAccessRule($rule)
                $modified = $true
                Write-Log 'Add' $objectName 'Success' 'Permission applied' $account $fsRights
            } catch {
                Write-Log 'Fail' $objectName 'Error' 'ACL apply failed (Check AD)' $account
            }
        }
        if ($modified) {
            if ($syncHash.CancelRequested) { return }
            Set-Acl -LiteralPath $targetPath -AclObject $acl
            Write-Log 'Update' $objectName 'Complete' 'ACL written to NAS'
        }
    } catch {
        Write-Log 'Error' $objectName 'Failed' $_.Exception.Message
    }
}
try {
    $cfg = $syncHash.Config
    $siteUrl = [string]$cfg.SiteUrl
    $nasPath = [string]$cfg.NasPath
    $csomFolder = [string]$cfg.CsomFolder
    $ADGroupPrefix = [string]$cfg.ADGroupPrefix
    $SyncModeConfig = [string]$cfg.SyncMode
    $sType = 0
    if ($SyncModeConfig -eq 'Library') { $sType = 1 }
    elseif ($SyncModeConfig -eq 'List') { $sType = -1 }
    $script:LogData = New-Object System.Collections.Generic.List[PSObject]
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '正在載入 SharePoint CSOM...'
    Add-CsomAssembly (Join-Path $csomFolder 'Microsoft.SharePoint.Client.Runtime.dll')
    Add-CsomAssembly (Join-Path $csomFolder 'Microsoft.SharePoint.Client.dll')
    Write-UiLog ("開始同步。網站：{0}" -f $siteUrl) 'INFO'
    Write-UiLog ("NAS：{0}" -f $nasPath) 'INFO'
    Write-UiLog ("模式：{0}" -f $SyncModeConfig) 'INFO'
    $ctx = $null
    try {
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
        # 原命令列版沒有設定 Credentials。GUI 補上目前 Windows 帳戶，與同資料夾其他 CSOM 腳本一致。
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
        $web = $ctx.Web
        $ctx.Load($web)
        $ctx.Load($web.Lists)
        $ctx.ExecuteQuery()
        Write-Log 'System' $web.Title 'Connect' 'Connected to SharePoint'
        $targetLists = @($web.Lists | Where-Object {
            (-not $_.Hidden) -and (
                $sType -eq 0 -or
                ($sType -eq 1 -and (@(0, 2, 3, 4, 5) -notcontains $_.BaseType)) -or
                ($sType -eq -1 -and (@(0, 2, 3, 4, 5) -contains $_.BaseType))
            )
        })
        $total = $targetLists.Count
        $i = 0
        if ($total -eq 0) {
            Write-Log 'System' $web.Title 'Warning' 'No list matched the selected sync mode'
            Write-UiLog '沒有符合同步範圍的清單或文件庫。' 'WARNING'
        }
        foreach ($list in $targetLists) {
            if ($syncHash.CancelRequested) { break }
            $i++
            $syncHash.ProgressIndeterminate = $false
            $syncHash.ProgressValue = [math]::Round(($i / $total) * 100, 0)
            $syncHash.StatusMessage = "同步中 ($i/$total) $($list.Title)"
            $safeTitle = $list.Title -replace '[\\\/:\*\?"<>|]', '_'
            $targetFolder = Join-Path $nasPath $safeTitle
            Write-Log 'Process' $list.Title 'Running' "Syncing item $i of $total"
            Sync-AclIncremental $list.Title $list $targetFolder $ctx
        }
    } finally {
        if ($ctx) { $ctx.Dispose() }
    }
    $logFile = $null
    if ($script:LogData.Count -gt 0 -and (Test-Path -LiteralPath $nasPath)) {
        $logFile = Join-Path $nasPath ("Sync_Report_$(Get-Date -Format 'yyyyMMdd_HHmm').csv")
        $script:LogData | Export-Csv -Path $logFile -NoTypeInformation -Encoding UTF8
        Write-UiLog "稽核報表已儲存：$logFile" 'SUCCESS'
    } elseif ($script:LogData.Count -gt 0) {
        Write-UiLog 'NAS 路徑不存在，無法寫入稽核 CSV。' 'WARNING'
    }
    $syncHash.ProgressIndeterminate = $false
    if ($syncHash.CancelRequested) {
        $syncHash.WorkerState = 'Cancelled'
        $syncHash.StatusMessage = '已取消'
        $msg = '作業已取消。已經寫入 NAS 的 ACL 不會自動還原。'
        if ($logFile) { $msg += " 報表：$logFile" }
        $syncHash.WorkerMessage = $msg
        Write-UiLog $msg 'WARNING'
        return
    }
    $done = '同步完成。'
    if ($logFile) { $done += " 報表：$logFile" }
    $syncHash.ProgressValue = 100
    $syncHash.StatusMessage = '完成'
    $syncHash.WorkerMessage = $done
    $syncHash.WorkerState = 'Completed'
    Write-UiLog $done 'SUCCESS'
} catch {
    $syncHash.ProgressIndeterminate = $false
    if ($syncHash.CancelRequested) {
        $syncHash.WorkerState = 'Cancelled'
        $syncHash.WorkerMessage = '作業已取消。已經寫入 NAS 的 ACL 不會自動還原。'
        $syncHash.StatusMessage = '已取消'
        Write-UiLog $syncHash.WorkerMessage 'WARNING'
    } else {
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
        if ($syncHash.CancelRequested) { $syncHash.WorkerState = 'Cancelled'; $syncHash.WorkerMessage = '作業已取消。已經寫入 NAS 的 ACL 不會自動還原。'; $syncHash.StatusMessage = '已取消' }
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
    $dlg.Description = $Description; $dlg.ShowNewFolderButton = $true
    if ($Current -and ($Current -notmatch '^\\\\') -and (Test-Path -LiteralPath $Current)) { $dlg.SelectedPath = $Current }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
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
    Complete-WorkerIfFinished; Update-LogView
    if ($script:WatchWorker -and $syncHash.WorkerState -ne 'Running' -and $syncHash.WorkerState -ne 'Idle') {
        $script:WatchWorker = $false; Show-WorkerResult
    }
})
$btnBrowseNas.Add_Click({ $p = Select-Folder '選擇 NAS 目標資料夾' $txtNas.Text; if ($p) { $txtNas.Text = $p } })
$btnBrowseCsom.Add_Click({ $p = Select-Folder '選擇 CSOM 組件資料夾' $txtCsom.Text; if ($p) { $txtCsom.Text = $p } })
$btnUseLocalIsapi.Add_Click({ $txtCsom.Text = $script:LocalCsom })
$btnUseOriginalIsapi.Add_Click({ $txtCsom.Text = $script:OriginalCsom })
$btnClearLog.Add_Click({ $txtLog.Clear() })
$btnCancel.Add_Click({
    $syncHash.CancelRequested = $true
    $syncHash.StatusMessage = '正在取消，會在目前的清單處理結束後停止...'
    $txtStatus.Text = [string]$syncHash.StatusMessage
    $btnCancel.IsEnabled = $false
    Write-LocalLog '已送出取消要求。已寫入的 ACL 不會自動還原。' 'WARNING'
})
$btnStart.Add_Click({
    try {
        $site = $txtSite.Text.Trim()
        $nas = $txtNas.Text.Trim()
        $csom = $txtCsom.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($site) -or [string]::IsNullOrWhiteSpace($nas) -or [string]::IsNullOrWhiteSpace($csom)) {
            throw '請填寫網站 URL、NAS 路徑與 CSOM 資料夾。'
        }
        $mode = 'List'
        if ($cmbMode.SelectedItem -and $cmbMode.SelectedItem.Tag) { $mode = [string]$cmbMode.SelectedItem.Tag }
        $confirm = "即將把 SharePoint 權限新增到 NAS ACL（不會移除既有權限）。`r`n`r`n網站：$site`r`nNAS：$nas`r`n範圍：$mode`r`n`r`n確定要繼續嗎？"
        $answer = [System.Windows.MessageBox]::Show($window, $confirm, '確認變更 NAS 權限', [System.Windows.MessageBoxButton]::OKCancel, [System.Windows.MessageBoxImage]::Warning)
        if ($answer -ne [System.Windows.MessageBoxResult]::OK) { return }
        $syncHash.CancelRequested = $false
        $syncHash.WorkerState = 'Running'
        $syncHash.WorkerMessage = ''
        $syncHash.ProgressValue = 0
        $syncHash.ProgressIndeterminate = $true
        $syncHash.StatusMessage = '準備開始...'
        $syncHash.Config = @{
            SiteUrl = $site; NasPath = $nas; CsomFolder = $csom
            ADGroupPrefix = $txtPrefix.Text; SyncMode = $mode
        }
        $formRoot.IsEnabled = $false; $btnStart.IsEnabled = $false; $btnCancel.IsEnabled = $true
        $script:WatchWorker = $true; $prgMain.Value = 0
        Write-LocalLog '開始同步 SharePoint 權限到 NAS。' 'INFO'
        Start-BackgroundWorker
    } catch {
        $script:WatchWorker = $false
        $formRoot.IsEnabled = $true; $btnStart.IsEnabled = $true; $btnCancel.IsEnabled = $false
        $syncHash.WorkerState = 'Idle'; $syncHash.ProgressIndeterminate = $false
        [System.Windows.MessageBox]::Show($window, $_.Exception.Message, '無法開始', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Warning) | Out-Null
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
    if ([string]$cmbMode.SelectedItem.Tag -ne 'List') { throw '預設同步範圍應為 List。' }
    $rs = [runspacefactory]::CreateRunspace(); $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript('return "RUNSPACE_OK"')
    $result = $ps.Invoke(); $ps.Dispose(); $rs.Dispose()
    if ([string]$result -ne 'RUNSPACE_OK') { throw 'Runspace 自我測試失敗。' }
    Write-Output 'SELFTEST_OK'; $window.Close(); return
}
$timer.Start(); $null = $window.ShowDialog()
