#Requires -Version 5.1
<#
.SYNOPSIS
  Export_SP2013_DocumentLibraryItems 的 WPF GUI 版本（Windows PowerShell 5.1）。
.DESCRIPTION
  架構對應：
  - CSOM DLL 路徑            -> TxtDllClient / TxtDllRuntime（可瀏覽；同目錄優先 ISAPI_16）
  - config.json              -> 預設載入 DLL、網站 URL、輸出資料夾、每批項目數、每個 CSV 項目數、失敗重試次數、版本上限；畫面可改後儲存
  - $siteUrls                -> TxtSite（單一網站；需先以目前 Windows 帳戶驗證連線）
  - $outputFolder            -> TxtOutputFolder
  - $batchSize               -> TxtBatchSize
  - $itemsPerCsvFile         -> TxtItemsPerCsv（掃瞄項目每達此數另存新的 CSV，預設 100000）
  - $maxRetries              -> TxtMaxRetries
  - $IncludeVersions         -> ChkIncludeVersions
  - $VersionsLimit           -> TxtVersionsLimit（空白代表不限制）
  - $targetLibraryNames      -> 文件庫複選下拉（驗證通過後載入，預設全選）
  - 匯出類型                -> 文件庫項目，或 Sharegate 格式的 Permission Matrix Report
  - Permission Matrix       -> 欄位可複選；輸出 Permissions matrix report_網站_時間.xlsx
  - 匯出欄位            -> config.json 的 ExportFields；未指定時只輸出路徑、類型、大小、修改時間
  - 兩百萬筆            -> 依 ID 索引分頁、ViewFields 限縮、StreamWriter 串流寫入、每 N 筆分檔、checkpoint 續傳
  - 分頁查詢在背景 Runspace 執行，UI 只更新日誌與進度
.NOTES
  建議執行：
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\Export_SP2013_DocumentLibraryItems_掃瞄及輸出_GUI.ps1"
  非 Windows PowerShell 5.1 STA 時會自動重新開啟。
  不需要本機系統管理員；帳戶需能讀取 SharePoint 文件庫，並可寫入輸出資料夾。
  從網際網路或 ZIP 複製的 CSOM DLL 若仍有 Zone.Identifier，Windows PowerShell 5.1 會以
  HRESULT 0x80131515 拒絕載入。腳本會先解除封鎖；若 DLL 在網路路徑或無法解除封鎖，改從本機快取載入。
  同目錄 DLL 優先使用 ISAPI_16，其次 ISAPI、ISAPI_15。
  紅框設定預設讀取腳本同目錄 config.json。畫面仍可修改，按「儲存設定」寫回；「重新載入」會捨棄未儲存的修改。
  開啟歷史版本會明顯變慢。歷史版本必須先載入 ListItem.Versions，否則會出現 collection has not been initialized。
  取消會在目前這一批 ExecuteQuery 結束後停止，已寫入的 CSV（含已完成的分檔）會保留。
#>
# $PSScriptRoot / $PSCommandPath 在 -File 以外的啟動方式（例如 Invoke-Expression）會是空字串。
# Join-Path 不接受空的 Path，因此先解析腳本位置，再組合同目錄 ISAPI 與 STA 重新啟動參數。
function Resolve-GuiScriptLocation {
    param(
        [string]$CommandPath,
        [string]$ScriptRoot,
        $Invocation
    )

    function Test-ExistingFilePath {
        param([string]$LiteralPath)
        if ([string]::IsNullOrWhiteSpace($LiteralPath)) { return $false }
        try { return [bool](Test-Path -LiteralPath $LiteralPath -PathType Leaf) }
        catch { return $false }
    }

    $path = $CommandPath
    if ([string]::IsNullOrWhiteSpace($path) -and $null -ne $Invocation) {
        $path = [string]$Invocation.MyCommand.Path
        if ([string]::IsNullOrWhiteSpace($path)) {
            $definedPath = [string]$Invocation.MyCommand.Definition
            if (Test-ExistingFilePath $definedPath) { $path = $definedPath }
        }
    }

    if (-not (Test-ExistingFilePath $path)) {
        $path = $null
        $argList = @([Environment]::GetCommandLineArgs())
        for ($i = 0; $i -lt $argList.Count; $i++) {
            if ([string]$argList[$i] -notmatch '^(?i)[-/]File$') { continue }
            if (($i + 1) -ge $argList.Count) { break }
            $candidate = ([string]$argList[$i + 1]).Trim().Trim('"')
            if (Test-ExistingFilePath $candidate) { $path = $candidate }
            break
        }
    }

    if (-not (Test-ExistingFilePath $path)) {
        $path = $null
        foreach ($arg in @([Environment]::GetCommandLineArgs())) {
            $candidate = ([string]$arg).Trim().Trim('"')
            if ($candidate -notmatch '(?i)\.ps1$') { continue }
            if (Test-ExistingFilePath $candidate) { $path = $candidate; break }
        }
    }

    if (-not (Test-ExistingFilePath $path)) {
        $path = $null
        $match = [regex]::Match([Environment]::CommandLine, '(?i)(?<path>(?:[A-Za-z]:\\|\\\\)[^"''<>|\r\n]*?\.ps1)')
        if ($match.Success -and (Test-ExistingFilePath $match.Groups['path'].Value)) {
            $path = $match.Groups['path'].Value
        }
    }

    $root = $null
    if (Test-ExistingFilePath $path) {
        $path = (Resolve-Path -LiteralPath $path).Path
        $root = Split-Path -Parent -Path $path
    }
    elseif (-not [string]::IsNullOrWhiteSpace($ScriptRoot)) {
        $root = $ScriptRoot
        $path = $null
    }
    else {
        try {
            $location = Get-Location
            if ($location.Provider.Name -eq 'FileSystem' -and -not [string]::IsNullOrWhiteSpace($location.ProviderPath)) {
                $root = $location.ProviderPath
            }
        }
        catch { }
        $path = $null
    }

    return [pscustomobject]@{
        Path = $path
        Root = $root
    }
}

$resolvedLocation = Resolve-GuiScriptLocation -CommandPath $PSCommandPath -ScriptRoot $PSScriptRoot -Invocation $MyInvocation
$script:GuiScriptPath = [string]$resolvedLocation.Path
$script:GuiScriptRoot = [string]$resolvedLocation.Root
Remove-Variable resolvedLocation
if ([string]::IsNullOrWhiteSpace($script:GuiScriptRoot)) {
    Write-Error '無法判斷腳本所在目錄。請改用 powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File 執行此腳本。'
    return
}
$winPs = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$isWindowsPowerShell = ($PSVersionTable.PSEdition -eq 'Desktop') -or ($PSVersionTable.PSVersion.Major -le 5)
$isSta = [System.Threading.Thread]::CurrentThread.GetApartmentState() -eq 'STA'
if ($env:GUI_SELFTEST -ne '1' -and ((-not $isWindowsPowerShell) -or (-not $isSta))) {
    if (-not (Test-Path -LiteralPath $winPs)) { Write-Error '找不到 Windows PowerShell 5.1，無法啟動 WPF 介面。'; return }
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $winPs
    if ([string]::IsNullOrWhiteSpace($script:GuiScriptPath)) {
        Write-Error '無法判斷腳本路徑，無法以 Windows PowerShell 5.1 STA 重新啟動。請改用 powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File 執行此腳本。'
        return
    }
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -File "' + $script:GuiScriptPath + '"'
    $psi.WorkingDirectory = $script:GuiScriptRoot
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
        Title="匯出 SP2013 文件庫項目與 Permission Matrix"
        Height="980" Width="1080" MinHeight="700" MinWidth="900"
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
    <Style x:Key="DropDownToggle" TargetType="ToggleButton">
      <Setter Property="Foreground" Value="#1A1A1A"/>
      <Setter Property="Background" Value="#FFFFFF"/>
      <Setter Property="BorderBrush" Value="#D0D0D0"/>
      <Setter Property="Padding" Value="8,6"/>
      <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
      <Setter Property="HorizontalAlignment" Value="Stretch"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
        <Border x:Name="TplDropBd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <DockPanel LastChildFill="True">
            <TextBlock x:Name="TplDropArrow" DockPanel.Dock="Right" Text="&#x25BC;" Margin="12,0,0,0" VerticalAlignment="Center" Foreground="#5F5F5F" FontSize="10"/>
            <ContentPresenter VerticalAlignment="Center" HorizontalAlignment="Stretch"/>
          </DockPanel>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="TplDropBd" Property="BorderBrush" Value="#0067C0"/></Trigger>
          <Trigger Property="IsChecked" Value="True"><Setter TargetName="TplDropBd" Property="BorderBrush" Value="#0067C0"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="TplDropBd" Property="Background" Value="#F7F7F7"/><Setter Property="Foreground" Value="#9A9A9A"/></Trigger>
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
      <TextBlock Text="匯出文件庫項目或 Permission Matrix" FontSize="22" FontWeight="SemiBold" Foreground="#1A1A1A"/>
      <TextBlock TextWrapping="Wrap" Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12" Text="先以目前 Windows 帳戶驗證一個 SharePoint 網站。匯出類型可選文件庫項目，或 Sharegate 格式的 Permission Matrix Report。大量資料會在背景執行，視窗保持可回應。"/>
    </StackPanel>
    <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" MaxHeight="640" Margin="0,0,0,12">
      <Border x:Name="FormRoot" Background="#FFFFFF" BorderBrush="#E5E5E5" BorderThickness="1" CornerRadius="8" Padding="16">
        <StackPanel>
          <TextBlock Text="SharePoint CSOM 組件" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDllClient" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseDllClient" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtDllRuntime" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseDllRuntime" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <StackPanel Orientation="Horizontal" Margin="0,0,0,12">
            <Button x:Name="BtnUseLocalIsapi" Content="改用同目錄 ISAPI" Style="{StaticResource SecondaryButton}"/>
            <Button x:Name="BtnUseOriginalIsapi" Content="還原原始路徑" Style="{StaticResource SecondaryButton}"/>
          </StackPanel>
          <TextBlock Text="SharePoint 網站 URL" FontWeight="SemiBold" Margin="0,0,0,4"/>
          <Grid Margin="0,0,0,4">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtSite" Grid.Column="0" Margin="0,0,8,0" ToolTip="只接受一個 SharePoint 網站，例如 http://server/sites/team"/>
            <Button x:Name="BtnAuthSite" Grid.Column="1" Content="驗證連線" Margin="0" MinWidth="110" Style="{StaticResource SecondaryButton}" ToolTip="使用目前 Windows 帳戶連接網站，成功後載入文件庫"/>
          </Grid>
          <TextBlock x:Name="TxtAuthResult" TextWrapping="Wrap" Foreground="#5F5F5F" FontSize="12" Text="尚未驗證。將使用目前 Windows 帳戶連線。"/>
          <TextBlock Text="匯出類型" FontWeight="SemiBold" Margin="0,12,0,4"/>
          <ComboBox x:Name="CmbExportMode" SelectedIndex="0" Height="32">
            <ComboBoxItem Content="文件庫項目" Tag="DocumentItems"/>
            <ComboBoxItem Content="Permission Matrix Report" Tag="PermissionMatrix"/>
          </ComboBox>
          <TextBlock Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12" TextWrapping="Wrap" Text="Permission Matrix 的欄位與列結構對照 Sharegate Permissions matrix report。繼承中的清單與文件庫只留一列；資料夾、文件與清單項目只輸出打破繼承的物件，權限等級以 X 表示。"/>
          <StackPanel x:Name="PnlPermissionScope" Visibility="Collapsed">
            <TextBlock Text="Permission Matrix 欄位（可複選）" FontWeight="SemiBold" Margin="0,12,0,4"/>
            <Grid>
              <ToggleButton x:Name="TglColumns" Style="{StaticResource DropDownToggle}">
                <TextBlock x:Name="TxtColumnSummary" Text="已選全部欄位" TextTrimming="CharacterEllipsis"/>
              </ToggleButton>
              <Popup x:Name="PopColumns" Placement="Bottom" PlacementTarget="{Binding ElementName=TglColumns}" StaysOpen="True" AllowsTransparency="True" PopupAnimation="Fade">
                <Border x:Name="BdColumnPopup" Background="#FFFFFF" BorderBrush="#D0D0D0" BorderThickness="1" CornerRadius="4" Padding="8" MaxHeight="320">
                  <DockPanel>
                    <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,0,0,6">
                      <Button x:Name="BtnColSelectAll" Content="全選" MinWidth="72" Style="{StaticResource SecondaryButton}"/>
                      <Button x:Name="BtnColSelectNone" Content="全不選" MinWidth="72" Margin="0" Style="{StaticResource SecondaryButton}"/>
                      <TextBlock x:Name="TxtColCount" VerticalAlignment="Center" Margin="8,0,0,0" Foreground="#5F5F5F"/>
                    </StackPanel>
                    <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" MaxHeight="240">
                      <StackPanel x:Name="PnlColumns"/>
                    </ScrollViewer>
                  </DockPanel>
                </Border>
              </Popup>
            </Grid>
            <TextBlock Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12" TextWrapping="Wrap" Text="預設欄位與提供的 Sharegate Excel 相同。驗證網站後，會把該網站其他權限等級加進清單。"/>
            <CheckBox x:Name="ChkPermSubsites" Content="包含子網站" IsChecked="True" Margin="0,8,0,0"/>
            <CheckBox x:Name="ChkPermHidden" Content="包含隱藏與系統清單／文件庫（對照 Sharegate 範例）" IsChecked="True" Margin="0,4,0,0"/>
            <CheckBox x:Name="ChkPermAdmins" Content="包含網站集合管理員（Principal type = Site collection administrator）" IsChecked="True" Margin="0,4,0,0"/>
            <CheckBox x:Name="ChkPermExpand" Content="展開群組成員（SharePoint 群組，以及本機能查到的 AD 群組；Given through 顯示來源群組）" IsChecked="False" Margin="0,4,0,0"/>
            <CheckBox x:Name="ChkPermInheritedItems" Content="也輸出仍繼承權限的資料夾與檔案（預設關閉，與 Sharegate 相同）" IsChecked="False" Margin="0,4,0,0"/>
          </StackPanel>
          <StackPanel x:Name="PnlDocumentScope">
          <TextBlock Text="文件庫（可複選）" FontWeight="SemiBold" Margin="0,12,0,4"/>
          <Grid>
            <ToggleButton x:Name="TglLibraries" Style="{StaticResource DropDownToggle}" IsEnabled="False">
              <TextBlock x:Name="TxtLibrarySummary" Text="請先驗證網站" TextTrimming="CharacterEllipsis"/>
            </ToggleButton>
            <Popup x:Name="PopLibraries" Placement="Bottom" PlacementTarget="{Binding ElementName=TglLibraries}" StaysOpen="True" AllowsTransparency="True" PopupAnimation="Fade">
              <Border x:Name="BdLibraryPopup" Background="#FFFFFF" BorderBrush="#D0D0D0" BorderThickness="1" CornerRadius="4" Padding="8" MaxHeight="280">
                <DockPanel>
                  <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,0,0,6">
                    <Button x:Name="BtnLibSelectAll" Content="全選" MinWidth="72" Style="{StaticResource SecondaryButton}"/>
                    <Button x:Name="BtnLibSelectNone" Content="全不選" MinWidth="72" Margin="0" Style="{StaticResource SecondaryButton}"/>
                    <TextBlock x:Name="TxtLibCount" VerticalAlignment="Center" Margin="8,0,0,0" Foreground="#5F5F5F"/>
                  </StackPanel>
                  <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" MaxHeight="210">
                    <StackPanel x:Name="PnlLibraries"/>
                  </ScrollViewer>
                </DockPanel>
              </Border>
            </Popup>
          </Grid>
          <TextBlock Margin="0,4,0,0" Foreground="#5F5F5F" FontSize="12" Text="驗證通過後才可複選，預設全選。變更網站 URL 後需要重新驗證。"/>
          </StackPanel>
          <TextBlock Text="輸出資料夾" FontWeight="SemiBold" Margin="0,12,0,4"/>
          <Grid Margin="0,0,0,12">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <TextBox x:Name="TxtOutputFolder" Grid.Column="0" Margin="0,0,8,0"/>
            <Button x:Name="BtnBrowseOutput" Grid.Column="1" Content="瀏覽..." Style="{StaticResource SecondaryButton}"/>
          </Grid>
          <Grid Margin="0,0,0,8">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/><ColumnDefinition Width="16"/><ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <Grid.RowDefinitions>
              <RowDefinition Height="Auto"/>
              <RowDefinition Height="Auto"/>
            </Grid.RowDefinitions>
            <StackPanel Grid.Row="0" Grid.Column="0">
              <TextBlock Text="每批項目數" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtBatchSize" Text="2000" ToolTip="大型文件庫請用 2000 到 4000。程式會自動限制在這個範圍，以避開 5000 筆清單檢視閾值。"/>
            </StackPanel>
            <StackPanel Grid.Row="0" Grid.Column="2">
              <TextBlock Text="失敗重試次數" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtMaxRetries" Text="3"/>
            </StackPanel>
            <StackPanel Grid.Row="0" Grid.Column="4">
              <TextBlock Text="每個檔案的版本上限" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtVersionsLimit" Text="5"/>
            </StackPanel>
            <StackPanel Grid.Row="1" Grid.Column="0" Margin="0,8,0,0">
              <TextBlock Text="每個 CSV 項目數" FontWeight="SemiBold" Margin="0,0,0,4"/>
              <TextBox x:Name="TxtItemsPerCsv" Text="100000" ToolTip="對應 config.json 的 ItemsPerCsvFile。掃瞄項目每達這個數量就另存新的 CSV。歷史版本跟所屬項目留在同一檔，不另計筆數。預設 100000。"/>
            </StackPanel>
            <TextBlock Grid.Row="1" Grid.Column="2" Grid.ColumnSpan="3" Margin="0,8,0,6" VerticalAlignment="Bottom" Foreground="#5F5F5F" FontSize="12" TextWrapping="Wrap"
                       Text="掃瞄項目每達這個數量就另存新的 CSV（_part001、_part002）。歷史版本跟所屬項目留在同一檔，不另計筆數。"/>
          </Grid>
          <CheckBox x:Name="ChkIncludeVersions" Content="匯出歷史版本（百萬筆不建議開啟）" IsChecked="False" Margin="0,4,0,0" ToolTip="開啟後每一頁會多一次版本查詢。兩百萬筆時回應會變得非常大。"/>
        </StackPanel>
      </Border>
    </ScrollViewer>
    <Grid Grid.Row="2" Margin="0,0,0,12">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <StackPanel Grid.Row="0" Orientation="Horizontal" Margin="0,0,0,8">
        <Button x:Name="BtnStart" Content="開始執行" Style="{StaticResource PrimaryButton}"/>
        <Button x:Name="BtnCancel" Content="取消" Style="{StaticResource SecondaryButton}" IsEnabled="False"/>
        <Button x:Name="BtnClearLog" Content="清除日誌" Style="{StaticResource SecondaryButton}"/>
        <Button x:Name="BtnSaveConfig" Content="儲存設定" Style="{StaticResource SecondaryButton}" ToolTip="把 DLL、網站 URL、輸出資料夾、每批項目數、每個 CSV 項目數、失敗重試次數與版本上限寫入同目錄 config.json"/>
        <Button x:Name="BtnReloadConfig" Content="重新載入" Style="{StaticResource SecondaryButton}" ToolTip="重新讀取 config.json，未儲存的修改會被覆蓋"/>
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
$txtSite = Get-Ctrl 'TxtSite'
$btnAuthSite = Get-Ctrl 'BtnAuthSite'
$txtAuthResult = Get-Ctrl 'TxtAuthResult'
$tglLibraries = Get-Ctrl 'TglLibraries'
$popLibraries = Get-Ctrl 'PopLibraries'
$bdLibraryPopup = Get-Ctrl 'BdLibraryPopup'
$btnLibSelectAll = Get-Ctrl 'BtnLibSelectAll'
$btnLibSelectNone = Get-Ctrl 'BtnLibSelectNone'
$txtLibCount = Get-Ctrl 'TxtLibCount'
$txtLibrarySummary = Get-Ctrl 'TxtLibrarySummary'
$pnlLibraries = Get-Ctrl 'PnlLibraries'
$txtOutput = Get-Ctrl 'TxtOutputFolder'
$txtBatch = Get-Ctrl 'TxtBatchSize'
$txtItemsPerCsv = Get-Ctrl 'TxtItemsPerCsv'
$txtRetries = Get-Ctrl 'TxtMaxRetries'
$txtVersions = Get-Ctrl 'TxtVersionsLimit'
$chkVersions = Get-Ctrl 'ChkIncludeVersions'
$cmbExportMode = Get-Ctrl 'CmbExportMode'
$pnlPermissionScope = Get-Ctrl 'PnlPermissionScope'
$pnlDocumentScope = Get-Ctrl 'PnlDocumentScope'
$tglColumns = Get-Ctrl 'TglColumns'
$txtColumnSummary = Get-Ctrl 'TxtColumnSummary'
$popColumns = Get-Ctrl 'PopColumns'
$bdColumnPopup = Get-Ctrl 'BdColumnPopup'
$btnColSelectAll = Get-Ctrl 'BtnColSelectAll'
$btnColSelectNone = Get-Ctrl 'BtnColSelectNone'
$txtColCount = Get-Ctrl 'TxtColCount'
$pnlColumns = Get-Ctrl 'PnlColumns'
$chkPermSubsites = Get-Ctrl 'ChkPermSubsites'
$chkPermHidden = Get-Ctrl 'ChkPermHidden'
$chkPermAdmins = Get-Ctrl 'ChkPermAdmins'
$chkPermExpand = Get-Ctrl 'ChkPermExpand'
$chkPermInheritedItems = Get-Ctrl 'ChkPermInheritedItems'
$script:PermissionColumnDefaults = @(
    'Row #', 'Type', 'Name', 'URL', 'Item path', 'Inheritance', 'Details', 'User/group', 'Principal type', 'Account name', 'Given through',
    'Full Control', 'Design', 'Contribute', 'Edit', 'Read', 'Manage Hierarchy', 'Approve', 'Restricted Read', 'Restricted Interfaces for Translation',
    'List Only', 'WebPart Editor', 'View Only', 'Documents Upload', 'Documents upload and edit', 'Read_Update', 'Document Upload and Edit and Approve'
)
$script:LastDiscoveredRoles = @()
$script:PermissionColumnsWereSaved = $false
$script:PendingPermissionConfig = $null
$btnBrowseDllClient = Get-Ctrl 'BtnBrowseDllClient'
$btnBrowseDllRuntime = Get-Ctrl 'BtnBrowseDllRuntime'
$btnUseLocalIsapi = Get-Ctrl 'BtnUseLocalIsapi'
$btnUseOriginalIsapi = Get-Ctrl 'BtnUseOriginalIsapi'
$btnBrowseOutput = Get-Ctrl 'BtnBrowseOutput'
$btnStart = Get-Ctrl 'BtnStart'
$btnCancel = Get-Ctrl 'BtnCancel'
$btnClearLog = Get-Ctrl 'BtnClearLog'
$btnSaveConfig = Get-Ctrl 'BtnSaveConfig'
$btnReloadConfig = Get-Ctrl 'BtnReloadConfig'
$script:GuiConfigPath = Join-Path $script:GuiScriptRoot 'config.json'
$script:GuiExportFields = @('FileLeafRef', 'FileRef', 'FSObjType', 'File_x0020_Size', 'Modified')
$script:SavedExportFields = @($script:GuiExportFields)
$prgMain = Get-Ctrl 'PrgMain'
$txtStatus = Get-Ctrl 'TxtStatus'
$txtLog = Get-Ctrl 'TxtLog'
function Resolve-BundledCsomPath([string]$Root) {
    foreach ($name in @('ISAPI_16', 'ISAPI', 'ISAPI_15')) {
        $dir = Join-Path $Root $name
        $client = Join-Path $dir 'Microsoft.SharePoint.Client.dll'
        $runtime = Join-Path $dir 'Microsoft.SharePoint.Client.Runtime.dll'
        if ((Test-Path -LiteralPath $client) -and (Test-Path -LiteralPath $runtime)) {
            return [pscustomobject]@{ Name = $name; Client = $client; Runtime = $runtime; Exists = $true }
        }
    }
    $dir = Join-Path $Root 'ISAPI_16'
    return [pscustomobject]@{
        Name    = 'ISAPI_16'
        Client  = (Join-Path $dir 'Microsoft.SharePoint.Client.dll')
        Runtime = (Join-Path $dir 'Microsoft.SharePoint.Client.Runtime.dll')
        Exists  = $false
    }
}
$script:OriginalClient = '\\ISAPI\Microsoft.SharePoint.Client.dll'
$script:OriginalRuntime = '\\ISAPI\Microsoft.SharePoint.Client.Runtime.dll'
$bundledCsom = Resolve-BundledCsomPath $script:GuiScriptRoot
$script:LocalClient = [string]$bundledCsom.Client
$script:LocalRuntime = [string]$bundledCsom.Runtime
$script:LocalIsapiName = [string]$bundledCsom.Name
$btnUseLocalIsapi.Content = '改用同目錄 ' + $script:LocalIsapiName
if ($bundledCsom.Exists) {
    $txtDllClient.Text = $script:LocalClient
    $txtDllRuntime.Text = $script:LocalRuntime
    try {
        $bundledVersion = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($script:LocalRuntime).FileVersion
        $btnUseLocalIsapi.ToolTip = "使用腳本同目錄的 $($script:LocalIsapiName)（Runtime $bundledVersion）"
    }
    catch { }
}
else {
    $txtDllClient.Text = $script:OriginalClient
    $txtDllRuntime.Text = $script:OriginalRuntime
}
$txtSite.Text = 'http://sharepoint.com/sites/demo'
$txtOutput.Text = 'C:\Users\User\Desktop\'
$syncHash = [hashtable]::Synchronized(@{
        LogLines = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
        WorkerState = 'Idle'; WorkerMessage = ''; ProgressValue = 0; ProgressIndeterminate = $false
        StatusMessage = '就緒'; CancelRequested = $false; Config = $null
        AuthState = 'Idle'; AuthMessage = ''; AuthResult = $null; AuthCancelRequested = $false
    })
$script:CurrentPs = $null; $script:CurrentRs = $null; $script:AsyncResult = $null
$script:AsyncEnded = $true; $script:WatchWorker = $false; $script:LastProgressMode = ''; $script:LastStatus = ''
$script:AuthPs = $null; $script:AuthRs = $null; $script:AuthAsync = $null
$script:AuthEnded = $true; $script:WatchAuth = $false
$script:AuthVerified = $false; $script:AuthSiteUrl = ''
function Write-LocalLog([string]$Message, [string]$Level) {
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $txtLog.AppendText($line + [Environment]::NewLine); $txtLog.ScrollToEnd()
}
function Convert-ToPositiveInt([string]$Text, [string]$Label, [bool]$Required) {
    if ([string]::IsNullOrWhiteSpace($Text)) {
        if ($Required) { throw "$Label 必須是大於 0 的整數。" }
        return $null
    }
    $n = 0
    if (-not [int]::TryParse($Text.Trim(), [ref]$n) -or $n -le 0) { throw "$Label 必須是大於 0 的整數。" }
    return $n
}

function Set-ConfigTextBox($Box, $Config, [string]$Name) {
    if ($null -eq $Config) { return }
    $prop = $Config.PSObject.Properties[$Name]
    if ($null -eq $prop) { return }
    if ($null -eq $prop.Value) { $Box.Text = ''; return }
    $Box.Text = [string]$prop.Value
}
function Import-GuiConfigIntoUi {
    if ([string]::IsNullOrWhiteSpace($script:GuiConfigPath)) {
        $script:GuiConfigPath = Join-Path $script:GuiScriptRoot 'config.json'
    }
    if (-not (Test-Path -LiteralPath $script:GuiConfigPath)) {
        Write-LocalLog ("找不到 config.json，使用內建預設值。預期路徑：" + $script:GuiConfigPath) 'WARNING'
        return
    }
    try {
        $raw = [System.IO.File]::ReadAllText($script:GuiConfigPath)
        if ([string]::IsNullOrWhiteSpace($raw)) { throw 'config.json 是空的。' }
        $cfg = $raw | ConvertFrom-Json
    }
    catch {
        Write-LocalLog ("config.json 無法讀取，使用內建預設值：" + $_.Exception.Message) 'WARNING'
        return
    }
    $beforeBatch = $txtBatch.Text
    $beforePerCsv = $txtItemsPerCsv.Text
    $beforeRetries = $txtRetries.Text
    $beforeVersions = $txtVersions.Text
    Set-ConfigTextBox $txtDllClient $cfg 'DllClient'
    Set-ConfigTextBox $txtDllRuntime $cfg 'DllRuntime'
    Set-ConfigTextBox $txtSite $cfg 'SiteUrl'
    Set-ConfigTextBox $txtOutput $cfg 'OutputFolder'
    Set-ConfigTextBox $txtBatch $cfg 'BatchSize'
    Set-ConfigTextBox $txtItemsPerCsv $cfg 'ItemsPerCsvFile'
    Set-ConfigTextBox $txtRetries $cfg 'MaxRetries'
    Set-ConfigTextBox $txtVersions $cfg 'VersionsLimit'
    foreach ($pair in @(
            @{ Box = $txtBatch; Label = '每批項目數'; Required = $true; Fallback = $beforeBatch },
            @{ Box = $txtItemsPerCsv; Label = '每個 CSV 項目數'; Required = $true; Fallback = $beforePerCsv },
            @{ Box = $txtRetries; Label = '失敗重試次數'; Required = $true; Fallback = $beforeRetries },
            @{ Box = $txtVersions; Label = '版本上限'; Required = $false; Fallback = $beforeVersions }
        )) {
        try { [void](Convert-ToPositiveInt $pair.Box.Text $pair.Label ([bool]$pair.Required)) }
        catch {
            $pair.Box.Text = [string]$pair.Fallback
            Write-LocalLog ("config.json 的「{0}」無效，已改用預設值：{1}" -f $pair.Label, $_.Exception.Message) 'WARNING'
        }
    }
    $fieldProp = $cfg.PSObject.Properties['ExportFields']
    if ($null -ne $fieldProp -and $null -ne $fieldProp.Value) { $script:GuiExportFields = @($fieldProp.Value) }
    $script:PendingPermissionConfig = $cfg
    if (Test-Path function:Update-PermissionUiFromConfig) { Update-PermissionUiFromConfig }
    Write-LocalLog ("已載入設定：" + $script:GuiConfigPath) 'INFO'
}
function Get-GuiConfigData {
    $batch = Convert-ToPositiveInt $txtBatch.Text '每批項目數' $true
    $perCsv = Convert-ToPositiveInt $txtItemsPerCsv.Text '每個 CSV 項目數' $true
    $retries = Convert-ToPositiveInt $txtRetries.Text '失敗重試次數' $true
    $verLimit = Convert-ToPositiveInt $txtVersions.Text '版本上限' $false
    $site = $txtSite.Text.Trim()
    if (-not [string]::IsNullOrWhiteSpace($site)) { [void](Get-NormalizedSiteUrl $site) }
    if ([string]::IsNullOrWhiteSpace($txtDllClient.Text)) { throw '請先填寫 Microsoft.SharePoint.Client.dll 路徑。' }
    if ([string]::IsNullOrWhiteSpace($txtDllRuntime.Text)) { throw '請先填寫 Microsoft.SharePoint.Client.Runtime.dll 路徑。' }
    if ([string]::IsNullOrWhiteSpace($txtOutput.Text)) { throw '請先填寫輸出資料夾。' }
    return [ordered]@{
        DllClient = $txtDllClient.Text.Trim()
        DllRuntime = $txtDllRuntime.Text.Trim()
        SiteUrl = $site
        OutputFolder = $txtOutput.Text.Trim()
        BatchSize = $batch
        ItemsPerCsvFile = $perCsv
        MaxRetries = $retries
        VersionsLimit = $verLimit
        ExportFields = @($script:GuiExportFields)
        ExportMode = (Get-SelectedExportMode)
        PermissionColumns = @((Get-SelectedPermissionColumns))
        PermissionIncludeSubsites = [bool]$chkPermSubsites.IsChecked
        PermissionIncludeHiddenLists = [bool]$chkPermHidden.IsChecked
        PermissionIncludeSiteAdmins = [bool]$chkPermAdmins.IsChecked
        PermissionExpandGroupMembers = [bool]$chkPermExpand.IsChecked
        PermissionIncludeInheritedItems = [bool]$chkPermInheritedItems.IsChecked
    }
}
function Export-GuiConfigFile([string]$Path, $Data) {
    $json = ($Data | ConvertTo-Json -Depth 4).Trim() + [Environment]::NewLine
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($Path, $json, $utf8)
}
function Save-GuiConfig {
    $data = Get-GuiConfigData
    Export-GuiConfigFile $script:GuiConfigPath $data
    Write-LocalLog ("已儲存設定：" + $script:GuiConfigPath) 'SUCCESS'
    $txtStatus.Text = '已儲存設定'
    $script:LastStatus = '已儲存設定'
    [System.Windows.MessageBox]::Show($window, ("已儲存至" + [Environment]::NewLine + $script:GuiConfigPath), '儲存設定', [System.Windows.MessageBoxButton]::OK, [System.Windows.MessageBoxImage]::Information) | Out-Null
}
Import-GuiConfigIntoUi
$script:CsomLoaderSource = @'
# 載入 SharePoint CSOM。DLL 若來自網際網路或 ZIP，會帶 Zone.Identifier。
# Windows PowerShell 5.1 / .NET Framework 會因此擲回 HRESULT 0x80131515，
# 而且同一個 AppDomain 在 Add-Type 失敗後不能再重試該組件，所以必須先解除封鎖。
# UNC、網路磁碟，或無法解除封鎖時，改以不含封鎖標記的位元組複製到本機快取再載入。
function Test-NetworkAssemblyPath([string]$FullPath) {
    if ([string]::IsNullOrWhiteSpace($FullPath)) { return $false }
    if ($FullPath.StartsWith('\\')) { return $true }
    try {
        $root = [System.IO.Path]::GetPathRoot($FullPath)
        if ([string]::IsNullOrWhiteSpace($root)) { return $false }
        $drive = New-Object System.IO.DriveInfo($root)
        return ($drive.DriveType -eq [System.IO.DriveType]::Network)
    } catch {
        return $false
    }
}
function Test-AssemblyZoneIdentifier([string]$LiteralPath) {
    try {
        $content = @(Get-Content -LiteralPath $LiteralPath -Stream Zone.Identifier -ErrorAction Stop)
        return ($content.Count -gt 0)
    } catch {
        return $false
    }
}
function Clear-CsomDirectoryZone([string]$DirectoryPath) {
    $removed = New-Object System.Collections.Generic.List[string]
    $blocked = New-Object System.Collections.Generic.List[string]
    $dlls = @(Get-ChildItem -LiteralPath $DirectoryPath -Filter *.dll -File -ErrorAction SilentlyContinue)
    foreach ($dll in $dlls) {
        if (-not (Test-AssemblyZoneIdentifier $dll.FullName)) { continue }
        try { Unblock-File -LiteralPath $dll.FullName -ErrorAction Stop } catch { }
        if (Test-AssemblyZoneIdentifier $dll.FullName) {
            try { Remove-Item -LiteralPath $dll.FullName -Stream Zone.Identifier -ErrorAction Stop } catch { }
        }
        if (Test-AssemblyZoneIdentifier $dll.FullName) { [void]$blocked.Add($dll.Name) }
        else { [void]$removed.Add($dll.Name) }
    }
    return [pscustomobject]@{ Removed = $removed; Blocked = $blocked }
}
function New-CsomCacheDirectory([string]$HashName) {
    $roots = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) { [void]$roots.Add((Join-Path $env:LOCALAPPDATA 'SharePointCsomCache')) }
    if (-not [string]::IsNullOrWhiteSpace($env:TEMP)) { [void]$roots.Add((Join-Path $env:TEMP 'SharePointCsomCache')) }
    $errors = New-Object System.Collections.Generic.List[string]
    foreach ($root in $roots) {
        $cacheDir = Join-Path $root $HashName
        try {
            if (-not (Test-Path -LiteralPath $cacheDir)) {
                New-Item -ItemType Directory -Path $cacheDir -Force -ErrorAction Stop | Out-Null
            }
            $probe = Join-Path $cacheDir '.write-probe'
            [System.IO.File]::WriteAllText($probe, 'ok')
            Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
            return $cacheDir
        } catch {
            [void]$errors.Add($_.Exception.Message)
        }
    }
    throw ("無法建立本機 DLL 快取目錄。{0}" -f ($errors -join ' '))
}
function Copy-CsomDirectoryToLocalCache([string]$SourceFile) {
    $folder = [System.IO.Path]::GetDirectoryName($SourceFile)
    $dlls = @(Get-ChildItem -LiteralPath $folder -Filter *.dll -File | Sort-Object Name)
    if ($dlls.Count -eq 0) { throw "資料夾內沒有 DLL：$folder" }
    $signature = New-Object System.Text.StringBuilder
    [void]$signature.AppendLine($folder.ToLowerInvariant())
    foreach ($dll in $dlls) {
        [void]$signature.AppendLine(('{0}|{1}|{2}' -f $dll.Name.ToLowerInvariant(), $dll.Length, $dll.LastWriteTimeUtc.Ticks))
    }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($signature.ToString()))
        $hash = ([System.BitConverter]::ToString($hashBytes)).Replace('-', '').Substring(0, 16).ToLowerInvariant()
    } finally {
        $sha.Dispose()
    }
    $cacheDir = New-CsomCacheDirectory $hash
    foreach ($dll in $dlls) {
        $dest = Join-Path $cacheDir $dll.Name
        $needsCopy = -not (Test-Path -LiteralPath $dest)
        if (-not $needsCopy) {
            $existing = Get-Item -LiteralPath $dest
            if ($existing.Length -ne $dll.Length) { $needsCopy = $true }
        }
        if ($needsCopy) {
            [System.IO.File]::WriteAllBytes($dest, [System.IO.File]::ReadAllBytes($dll.FullName))
        }
        try { Unblock-File -LiteralPath $dest -ErrorAction SilentlyContinue } catch { }
        if (Test-AssemblyZoneIdentifier $dest) {
            try { Remove-Item -LiteralPath $dest -Stream Zone.Identifier -ErrorAction Stop } catch { }
        }
        if (Test-AssemblyZoneIdentifier $dest) {
            throw "本機快取仍被標示為網路來源，無法安全載入：$dest"
        }
    }
    return (Join-Path $cacheDir ([System.IO.Path]::GetFileName($SourceFile)))
}
function Test-RemoteAssemblyLoadError($ErrorRecord) {
    $ex = $null
    if ($ErrorRecord -and $ErrorRecord.Exception) { $ex = $ErrorRecord.Exception }
    while ($null -ne $ex) {
        $text = [string]$ex.Message
        if ($text -match '80131515|loadFromRemoteSources|network location') { return $true }
        $ex = $ex.InnerException
    }
    return $false
}
function Add-TrustedCsomAssembly([string]$Path, [string]$LogCommand) {
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { throw "找不到 DLL：$Path" }
    $full = [System.IO.Path]::GetFullPath($Path)
    $assemblyName = [System.IO.Path]::GetFileNameWithoutExtension($full)
    foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) {
        try {
            if ($asm.GetName().Name -eq $assemblyName) {
                if ($LogCommand) { & $LogCommand ("組件已載入，略過：{0}（{1}）" -f $assemblyName, $asm.GetName().Version) 'INFO' }
                return
            }
        } catch { }
    }
    $folder = [System.IO.Path]::GetDirectoryName($full)
    $zoneState = Clear-CsomDirectoryZone $folder
    if ($zoneState.Removed.Count -gt 0 -and $LogCommand) {
        & $LogCommand ("已解除 DLL 的網際網路封鎖標記，以避免 0x80131515：{0}" -f $folder) 'INFO'
    }
    $loadPath = $full
    $stillRemote = (Test-NetworkAssemblyPath $full) -or ($zoneState.Blocked.Count -gt 0) -or (Test-AssemblyZoneIdentifier $full)
    if ($zoneState.Blocked.Count -gt 0 -and $LogCommand) {
        & $LogCommand ("以下 DLL 無法解除網路封鎖，將改走本機快取：{0}" -f ($zoneState.Blocked -join ", ")) "WARNING"
    }
    if ($stillRemote) {
        $loadPath = Copy-CsomDirectoryToLocalCache $full
        if ($LogCommand) { & $LogCommand ("DLL 位於網路路徑或無法解除封鎖，已改從本機快取載入：{0}" -f $loadPath) 'INFO' }
    }
    try {
        Add-Type -Path $loadPath -ErrorAction Stop
    } catch {
        if (Test-RemoteAssemblyLoadError $_) {
            throw ("無法載入 SharePoint DLL（HRESULT 0x80131515）。.NET Framework 拒絕載入被標示為網路來源的組件。請將 DLL 複製到本機磁碟，或確認可以解除檔案封鎖。路徑：{0}。{1}" -f $loadPath, $_.Exception.Message)
        }
        throw
    }
    $fileVersion = ''
    try { $fileVersion = [string]([System.Diagnostics.FileVersionInfo]::GetVersionInfo($loadPath).FileVersion) } catch { $fileVersion = '' }
    if ($LogCommand) {
        if ($fileVersion) { & $LogCommand ("已載入：{0}（檔案版本 {1}）" -f $loadPath, $fileVersion) 'INFO' }
        else { & $LogCommand ("已載入：{0}" -f $loadPath) 'INFO' }
    }
}
function Assert-MatchingCsomVersion([string]$RuntimePath, [string]$ClientPath, [string]$LogCommand) {
    $runtimeInfo = $null
    $clientInfo = $null
    try { $runtimeInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($RuntimePath) } catch { return }
    try { $clientInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($ClientPath) } catch { return }
    if ($runtimeInfo.FileMajorPart -le 0 -or $clientInfo.FileMajorPart -le 0) { return }
    if ($runtimeInfo.FileMajorPart -ne $clientInfo.FileMajorPart) {
        throw ("CSOM DLL 主版本不一致：Runtime {0}，Client {1}。請改用同一套 ISAPI（例如全部使用 ISAPI_16）。" -f $runtimeInfo.FileVersion, $clientInfo.FileVersion)
    }
    if ($runtimeInfo.FileVersion -ne $clientInfo.FileVersion -and $LogCommand) {
        & $LogCommand ("CSOM 檔案版本不同：Runtime {0}，Client {1}。建議使用同一套 ISAPI。" -f $runtimeInfo.FileVersion, $clientInfo.FileVersion) 'WARNING'
    }
}
'@
. ([scriptblock]::Create($script:CsomLoaderSource))
$workerScript = $script:CsomLoaderSource + "`n" + @'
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
    if ($script:logFile) { Add-Content -Path $script:logFile -Value $formattedMessage -Encoding UTF8 }
}
function Add-CsomAssembly([string]$path) {
    Add-TrustedCsomAssembly -Path $path -LogCommand 'Write-UiLog'
}
function Escape-CsvValue($value) {
    if ($null -eq $value) { return '' }
    $text = [string]$value
    if ($text.Length -eq 0) { return '' }
    if ($text.IndexOfAny($script:CsvSpecialChars) -lt 0) { return $text }
    return '"' + $text.Replace('"', '""') + '"'
}
function Convert-SPFieldValue($val) {
    if ($null -eq $val) { return '' }
    $type = $val.GetType().FullName
    switch ($type) {
        'Microsoft.SharePoint.Client.FieldUserValue' { return $val.LookupValue }
        'Microsoft.SharePoint.Client.FieldUserValue[]' { return ($val | ForEach-Object { $_.LookupValue }) -join '; ' }
        'Microsoft.SharePoint.Client.FieldLookupValue' { return $val.LookupValue }
        'Microsoft.SharePoint.Client.FieldLookupValue[]' { return ($val | ForEach-Object { $_.LookupValue }) -join '; ' }
        'Microsoft.SharePoint.Client.FieldUrlValue' { return $val.Url }
        'System.DateTime' { return $val.ToString('yyyy/MM/dd HH:mm:ss') }
        default { return $val.ToString() }
    }
}
function Invoke-WithRetry($scriptBlock) {
    for ($i = 1; $i -le $maxRetries; $i++) {
        try { return & $scriptBlock }
        catch {
            Log-Message "重試第 $i 次失敗: $($_.Exception.Message)" 'WARNING' 'Yellow'
            if ($i -eq $maxRetries) { throw $_ }
            Start-Sleep -Seconds (2 * $i)
        }
    }
}
function Get-SiteIdentifier($path) {
    $trimmedUrl = $path.TrimEnd('/') -replace '^https?://', ''
    $parts = $trimmedUrl -split '/'
    $id = if ($parts.Count -ge 2) { $parts[-2] + '_' + $parts[-1] } else { $parts[0] }
    return $id -replace '[^a-zA-Z0-9]', '_'
}
function ConvertTo-FileLength($value) {
    if ($null -eq $value) { return $null }
    $text = ([string]$value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    $styles = [System.Globalization.NumberStyles]::Integer
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $whole = 0L
    if ([long]::TryParse($text, $styles, $culture, [ref]$whole)) {
        if ($whole -ge 0) { return $whole }
        return $null
    }
    $number = 0.0
    $floatStyles = [System.Globalization.NumberStyles]::Float
    if ([double]::TryParse($text, $floatStyles, $culture, [ref]$number)) {
        if ($number -ge 0 -and $number -le [long]::MaxValue) { return [long][math]::Round($number) }
    }
    return $null
}
function Format-FileSizeDisplay($bytes) {
    $size = ConvertTo-FileLength $bytes
    if ($null -eq $size) { return '' }
    if ($size -lt 1024) {
        if ($size -le 0) { return '0 KB' }
        return '1 KB'
    }
    if ($size -lt 1MB) { return ('{0:N0} KB' -f ($size / 1KB)) }
    if ($size -lt 1GB) { return ('{0:N1} MB' -f ($size / 1MB)) }
    if ($size -lt 1TB) { return ('{0:N2} GB' -f ($size / 1GB)) }
    return ('{0:N2} TB' -f ($size / 1TB))
}
function Get-StoredFileLength($source) {
    try { return (ConvertTo-FileLength $source['File_x0020_Size']) } catch { return $null }
}
function Get-ExportColumnSet($configured) {
    $names = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    foreach ($required in @('FileLeafRef', 'FileRef', 'FSObjType', 'File_x0020_Size', 'Modified')) {
        [void]$names.Add($required)
        $seen[$required] = $true
    }
    foreach ($raw in @($configured)) {
        if ($null -eq $raw) { continue }
        $name = ([string]$raw).Trim()
        if ($name.Length -eq 0 -or $name -eq 'ID' -or $name -eq 'FileSizeDisplay') { continue }
        if ($name -notmatch '^[A-Za-z_][A-Za-z0-9_]*$') { continue }
        if ($seen.ContainsKey($name)) { continue }
        [void]$names.Add($name)
        $seen[$name] = $true
    }
    return $names.ToArray()
}
function New-IndexedPageQuery([int]$afterId, [int]$rowLimit, $viewFields) {
    $sb = New-Object System.Text.StringBuilder 512
    [void]$sb.Append("<View Scope='RecursiveAll'><Query><Where><Gt><FieldRef Name='ID'/><Value Type='Counter'>")
    [void]$sb.Append($afterId)
    [void]$sb.Append("</Value></Gt></Where><OrderBy Override='TRUE'><FieldRef Name='ID' Ascending='TRUE'/></OrderBy></Query><ViewFields><FieldRef Name='ID'/>")
    foreach ($field in $viewFields) {
        if ($field -eq 'ID') { continue }
        [void]$sb.Append("<FieldRef Name='")
        [void]$sb.Append($field)
        [void]$sb.Append("'/>")
    }
    [void]$sb.Append("</ViewFields><RowLimit Paged='TRUE'>")
    [void]$sb.Append($rowLimit)
    [void]$sb.Append('</RowLimit></View>')
    $query = New-Object Microsoft.SharePoint.Client.CamlQuery
    $query.ViewXml = $sb.ToString()
    return $query
}
function Initialize-CsomTransport {
    [System.Net.ServicePointManager]::DefaultConnectionLimit = 64
    [System.Net.ServicePointManager]::Expect100Continue = $false
    [System.Net.ServicePointManager]::UseNagleAlgorithm = $false
    try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12 } catch { }
}
function Register-CsomWebRequest($context) {
    $context.RequestTimeout = 300000
    $context.add_ExecutingWebRequest({
        param($sender, $eventArgs)
        try {
            $request = $eventArgs.WebRequestExecutor.WebRequest
            $request.KeepAlive = $true
            $request.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
        } catch { }
    })
}
function Read-ExportCheckpoint([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try { return ([System.IO.File]::ReadAllText($Path) | ConvertFrom-Json) } catch { return $null }
}
function Save-ExportCheckpoint([string]$Path, [string]$SiteUrl, [string]$Library, [int]$LastId, [int]$ItemsWritten, [string]$CsvPath, [int]$FileIndex, [int]$FileItemCount, [string]$CsvBaseName, [int]$ItemsPerCsvFile) {
    $payload = [ordered]@{
        SiteUrl = $SiteUrl
        Library = $Library
        LastId = $LastId
        ItemsWritten = $ItemsWritten
        CsvPath = $CsvPath
        FileIndex = $FileIndex
        FileItemCount = $FileItemCount
        CsvBaseName = $CsvBaseName
        ItemsPerCsvFile = $ItemsPerCsvFile
        UpdatedUtc = [DateTime]::UtcNow.ToString('o')
    }
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($Path, (($payload | ConvertTo-Json -Depth 3) + [Environment]::NewLine), $utf8)
}
function Open-CsvWriter([string]$Path, [bool]$Append) {
    $folder = [System.IO.Path]::GetDirectoryName($Path)
    if (-not [string]::IsNullOrEmpty($folder) -and -not [System.IO.Directory]::Exists($folder)) {
        [void][System.IO.Directory]::CreateDirectory($folder)
    }
    $writeBom = -not ($Append -and [System.IO.File]::Exists($Path))
    $encoding = New-Object System.Text.UTF8Encoding $writeBom
    return New-Object System.IO.StreamWriter($Path, $Append, $encoding, 65536)
}
function Write-CsvExportHeader($TargetWriter, $ColumnNames) {
    $header = New-Object System.Text.StringBuilder 256
    [void]$header.Append('ExportTime,ItemID,VersionLabel')
    foreach ($field in $ColumnNames) {
        [void]$header.Append(',')
        [void]$header.Append($field)
        if ($field -eq 'File_x0020_Size') { [void]$header.Append(',FileSizeDisplay') }
    }
    $TargetWriter.WriteLine($header.ToString())
    $TargetWriter.Flush()
}
function Get-CsvPartPath([string]$Folder, [string]$BaseName, [int]$PartIndex) {
    if ($PartIndex -lt 1) { $PartIndex = 1 }
    return (Join-Path $Folder ('{0}_part{1:D3}.csv' -f $BaseName, $PartIndex))
}
function Get-CsvBaseNameFromPath([string]$Path) {
    $leaf = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    return [regex]::Replace($leaf, '_part\d+$', '')
}
function Get-CsvPartIndexFromPath([string]$Path) {
    $leaf = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $match = [regex]::Match($leaf, '_part(?<index>\d+)$')
    if (-not $match.Success) { return 0 }
    $parsed = 0
    if ([int]::TryParse($match.Groups['index'].Value, [ref]$parsed) -and $parsed -gt 0) { return $parsed }
    return 0
}
function Write-CsvChunk($TargetWriter, $Builder) {
    if ($null -eq $TargetWriter -or $null -eq $Builder -or $Builder.Length -le 0) { return }
    $TargetWriter.Write($Builder.ToString())
    $TargetWriter.Flush()
    $Builder.Length = 0
}
function Append-CsvItemRow($builder, $fields, [string]$stamp, $id, [string]$label, $source, $fileLength) {
    [void]$builder.Append((Escape-CsvValue $stamp))
    [void]$builder.Append(',')
    [void]$builder.Append([string]$id)
    [void]$builder.Append(',')
    [void]$builder.Append((Escape-CsvValue $label))
    foreach ($field in $fields) {
        [void]$builder.Append(',')
        $text = ''
        try { $text = Convert-SPFieldValue $source[$field] } catch { $text = '' }
        if ($field -eq 'File_x0020_Size' -and [string]::IsNullOrWhiteSpace([string]$text) -and $null -ne $fileLength) {
            $text = [string]$fileLength
        }
        [void]$builder.Append((Escape-CsvValue $text))
        if ($field -eq 'File_x0020_Size') {
            [void]$builder.Append(',')
            [void]$builder.Append((Escape-CsvValue (Format-FileSizeDisplay $fileLength)))
        }
    }
    [void]$builder.AppendLine()
}
function Convert-VersionFieldValue($version, [string]$fieldName) {
    try {
        $values = $version.FieldValues
        if ($null -ne $values -and $values.ContainsKey($fieldName)) { return (Convert-SPFieldValue $version[$fieldName]) }
    } catch { }
    try { return (Convert-SPFieldValue $version[$fieldName]) } catch { return $null }
}
function Get-HistoricalVersions($item) {
    try {
        if ($null -eq $item.Versions -or -not $item.Versions.AreItemsAvailable) { return @() }
        $history = New-Object System.Collections.Generic.List[object]
        foreach ($ver in $item.Versions) {
            $isCurrent = $false
            try { $isCurrent = [bool]$ver.IsCurrentVersion } catch { $isCurrent = $false }
            if ($isCurrent) { continue }
            [void]$history.Add($ver)
        }
        if ($history.Count -le 1) { return $history.ToArray() }
        $ordered = @($history.ToArray() | Sort-Object -Property @{ Expression = { try { [int]$_.VersionId } catch { 0 } }; Descending = $true })
        $limit = 0
        if ($null -ne $VersionsLimit -and [int]::TryParse([string]$VersionsLimit, [ref]$limit) -and $limit -gt 0 -and $ordered.Count -gt $limit) {
            $trimmed = New-Object System.Collections.Generic.List[object]
            for ($i = 0; $i -lt $limit; $i++) { [void]$trimmed.Add($ordered[$i]) }
            return $trimmed.ToArray()
        }
        return $ordered
    } catch {
        return @()
    }
}
function Export-DocumentLibrary($ctx, $library, $siteUrl) {
    if ($syncHash.CancelRequested) { return $false }
    $requestedBatch = [int]$batchSize
    $pageSize = $requestedBatch
    if ($pageSize -lt 2000) { $pageSize = 2000 }
    elseif ($pageSize -gt 4000) { $pageSize = 4000 }
    if ($pageSize -ne $requestedBatch) {
        Log-Message ("每批項目數 {0} 已調整為 {1}。兩百萬筆請維持 2000 到 4000，且必須小於 5000 筆清單檢視閾值。" -f $requestedBatch, $pageSize) 'WARNING' 'Yellow'
    }
    $splitLimit = 100000
    $parsedSplit = 0
    if ($null -ne $itemsPerCsvFile -and [int]::TryParse([string]$itemsPerCsvFile, [ref]$parsedSplit) -and $parsedSplit -gt 0) {
        $splitLimit = $parsedSplit
    }
    $columns = @(Get-ExportColumnSet $exportFields)
    $libraryTotal = 0
    try { $libraryTotal = [int]$library.ItemCount } catch { $libraryTotal = 0 }
    Log-Message ("正在處理文件庫: {0}（約 {1} 個項目，每批 {2}，每 {3} 筆一個 CSV）" -f $library.Title, $libraryTotal, $pageSize, $splitLimit) 'INFO' 'Magenta'
    if ($IncludeVersions) {
        Log-Message '已啟用歷史版本。每一頁只會多一次批次查詢，但兩百萬筆的回應會大幅變大。若不需要版本，請取消勾選。' 'WARNING' 'Yellow'
    }
    $syncHash.StatusMessage = "正在處理文件庫：$($library.Title)"
    $folderPath = Join-Path $outputFolder (Get-SiteIdentifier $siteUrl)
    if (-not (Test-Path -LiteralPath $folderPath)) { New-Item -ItemType Directory -Path $folderPath | Out-Null }
    $safeTitle = $library.Title -replace '[\\\/:*?"<>|]', '_'
    $siteName = ($siteUrl.TrimEnd('/') -split '/')[-1]
    $checkpointPath = Join-Path $folderPath ("Checkpoint_{0}_{1}.json" -f $siteName, $safeTitle)
    $csvBaseName = 'Report_{0}_{1}_{2}' -f $siteName, $safeTitle, $dateSuffix
    $fileIndex = 1
    $fileItemCount = 0
    $csvPath = Get-CsvPartPath $folderPath $csvBaseName $fileIndex
    $append = $false
    $lastId = 0
    $totalCount = 0
    $saved = Read-ExportCheckpoint $checkpointPath
    if ($null -ne $saved -and [string]$saved.SiteUrl -eq $siteUrl -and [string]$saved.Library -eq [string]$library.Title -and -not [string]::IsNullOrWhiteSpace([string]$saved.CsvPath) -and (Test-Path -LiteralPath ([string]$saved.CsvPath))) {
        $csvPath = [string]$saved.CsvPath
        $lastId = [int]$saved.LastId
        $totalCount = [int]$saved.ItemsWritten
        $append = $true
        $baseProp = $saved.PSObject.Properties['CsvBaseName']
        if ($null -ne $baseProp -and -not [string]::IsNullOrWhiteSpace([string]$baseProp.Value)) {
            $csvBaseName = [string]$baseProp.Value
        }
        else {
            $csvBaseName = Get-CsvBaseNameFromPath $csvPath
        }
        $indexProp = $saved.PSObject.Properties['FileIndex']
        $indexValue = 0
        if ($null -ne $indexProp -and [int]::TryParse([string]$indexProp.Value, [ref]$indexValue) -and $indexValue -gt 0) {
            $fileIndex = $indexValue
        }
        else {
            $indexFromName = Get-CsvPartIndexFromPath $csvPath
            if ($indexFromName -gt 0) { $fileIndex = $indexFromName } else { $fileIndex = 1 }
        }
        $countProp = $saved.PSObject.Properties['FileItemCount']
        $countValue = 0
        if ($null -ne $countProp -and [int]::TryParse([string]$countProp.Value, [ref]$countValue) -and $countValue -ge 0) {
            $fileItemCount = $countValue
        }
        else {
            $fileItemCount = $totalCount
        }
        $savedSplitProp = $saved.PSObject.Properties['ItemsPerCsvFile']
        $savedSplit = 0
        if ($null -ne $savedSplitProp -and [int]::TryParse([string]$savedSplitProp.Value, [ref]$savedSplit) -and $savedSplit -gt 0 -and $savedSplit -ne $splitLimit) {
            Log-Message ("每個 CSV 項目數已由 {0} 改為 {1}。目前檔案會沿用新的上限。" -f $savedSplit, $splitLimit) 'WARNING' 'Yellow'
        }
        Log-Message ("續傳：從項目 ID {0} 之後繼續，已完成 {1} 筆，目前 part {2:D3} 已有 {3} 筆。檔案：{4}" -f $lastId, $totalCount, $fileIndex, $fileItemCount, $csvPath) 'WARNING' 'Yellow'
    }
    else {
        Log-Message ("CSV 分檔：每 {0} 個掃描項目另存新檔。第一個檔案：{1}" -f $splitLimit, $csvPath) 'INFO' 'White'
    }
    $writer = $null
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $sessionCount = 0
    $gcBucket = [int]($totalCount / 50000)
    $csvBuilder = New-Object System.Text.StringBuilder 1048576
    try {
        $writer = Open-CsvWriter $csvPath $append
        if (-not $append) { Write-CsvExportHeader $writer $columns }
        while (-not $syncHash.CancelRequested) {
            $query = New-IndexedPageQuery $lastId $pageSize $columns
            $items = $library.GetItems($query)
            $ctx.Load($items)
            Invoke-WithRetry { $ctx.ExecuteQuery() }
            $count = 0
            try { $count = [int]$items.Count } catch { $count = 0 }
            if ($count -le 0) { break }
            if ($IncludeVersions) {
                foreach ($item in $items) {
                    $fsType = 1
                    try { $fsType = [int]$item['FSObjType'] } catch { $fsType = 1 }
                    if ($fsType -eq 0) { $ctx.Load($item.Versions) }
                }
                Invoke-WithRetry { $ctx.ExecuteQuery() }
            }
            $pageStartId = $lastId
            $pendingMaxId = $lastId
            $pendingItems = 0
            $versionRows = 0
            $stamp = Get-Date -Format 'yyyy/MM/dd HH:mm:ss'
            foreach ($item in $items) {
                # 本檔已達上限時，先把已掃描的項目落盤，再另開下一個 CSV。
                # 檢查放在寫入新項目之前，歷史版本會跟所屬項目留在同一個檔案。
                if ($fileItemCount -ge $splitLimit) {
                    Write-CsvChunk $writer $csvBuilder
                    if ($pendingItems -gt 0) {
                        $lastId = $pendingMaxId
                        $totalCount += $pendingItems
                        $sessionCount += $pendingItems
                        $pendingItems = 0
                    }
                    Save-ExportCheckpoint $checkpointPath $siteUrl ([string]$library.Title) $lastId $totalCount $csvPath $fileIndex $fileItemCount $csvBaseName $splitLimit
                    if ($null -ne $writer) {
                        try { $writer.Flush() } catch { }
                        $writer.Dispose()
                        $writer = $null
                    }
                    $fileIndex++
                    $fileItemCount = 0
                    $csvPath = Get-CsvPartPath $folderPath $csvBaseName $fileIndex
                    $writer = Open-CsvWriter $csvPath $false
                    Write-CsvExportHeader $writer $columns
                    Save-ExportCheckpoint $checkpointPath $siteUrl ([string]$library.Title) $lastId $totalCount $csvPath $fileIndex $fileItemCount $csvBaseName $splitLimit
                    Log-Message ("已達每個 CSV {0} 個項目，改寫 part {1:D3}：{2}" -f $splitLimit, $fileIndex, $csvPath) 'INFO' 'Green'
                }
                $id = 0
                try { $id = [int]$item.Id } catch { $id = 0 }
                if ($id -gt $pendingMaxId) { $pendingMaxId = $id }
                $fsType = 1
                try { $fsType = [int]$item['FSObjType'] } catch { $fsType = 1 }
                $fileLength = Get-StoredFileLength $item
                Append-CsvItemRow $csvBuilder $columns $stamp $id 'Current' $item $fileLength
                if ($IncludeVersions -and $fsType -eq 0) {
                    foreach ($ver in (Get-HistoricalVersions $item)) {
                        $versionRows++
                        $label = ''
                        try { $label = [string]$ver.VersionLabel } catch { $label = '' }
                        $versionLength = Get-StoredFileLength $ver
                        Append-CsvItemRow $csvBuilder $columns $stamp $id $label $ver $versionLength
                    }
                }
                $fileItemCount++
                $pendingItems++
            }
            if ($count -gt 0 -and $pendingMaxId -le $pageStartId) {
                throw ("分頁沒有前進，已停止以避免重複讀取。最後 ID：{0}" -f $pageStartId)
            }
            Write-CsvChunk $writer $csvBuilder
            if ($pendingItems -gt 0) {
                $lastId = $pendingMaxId
                $totalCount += $pendingItems
                $sessionCount += $pendingItems
                $pendingItems = 0
            }
            Save-ExportCheckpoint $checkpointPath $siteUrl ([string]$library.Title) $lastId $totalCount $csvPath $fileIndex $fileItemCount $csvBaseName $splitLimit
            $elapsed = $stopwatch.Elapsed.TotalSeconds
            $rate = 0
            if ($elapsed -gt 0) { $rate = [math]::Round($sessionCount / $elapsed, 1) }
            Log-Message ("已寫入 CSV：本批 {0} 個項目，歷史版本 {1} 列，累計 {2} 個項目，本檔 {3} 筆，速率 {4} 筆/秒。檔案：{5}" -f $count, $versionRows, $totalCount, $fileItemCount, $rate, $csvPath) 'INFO' 'Green'
            if ($libraryTotal -gt 0) {
                $syncHash.ProgressValue = [math]::Min(99, [math]::Round(($totalCount / $libraryTotal) * 100, 1))
            }
            $syncHash.StatusMessage = ("{0}：已寫入 {1} 個項目，本檔 {2}，{3} 筆/秒" -f $library.Title, $totalCount, $fileItemCount, $rate)
            $items = $null
            $query = $null
            $nextBucket = [int]($totalCount / 50000)
            if ($nextBucket -gt $gcBucket) {
                $gcBucket = $nextBucket
                [GC]::Collect()
                [GC]::WaitForPendingFinalizers()
            }
        }
        if ($syncHash.CancelRequested) {
            Log-Message ("已取消，已寫入的資料保留。下次執行會從 ID {0} 續傳。檔案：{1}" -f $lastId, $csvPath) 'WARNING' 'Yellow'
            return $false
        }
        if (Test-Path -LiteralPath $checkpointPath) { Remove-Item -LiteralPath $checkpointPath -Force }
        $stopwatch.Stop()
        $elapsedMin = [math]::Round($stopwatch.Elapsed.TotalMinutes, 2)
        Log-Message ("完成匯出 {0}: 本次掃描累計 {1} 筆, 耗時 {2} 分鐘, 每 {3} 筆一個 CSV, 最後檔案: {4}" -f $library.Title, $totalCount, $elapsedMin, $splitLimit, $csvPath) 'SUCCESS' 'Cyan'
        return $true
    } finally {
        if ($null -ne $writer) {
            try { $writer.Flush() } catch { }
            $writer.Dispose()
        }
        $csvBuilder = $null
    }
}
try {
    $cfg = $syncHash.Config
    $siteUrls = @($cfg.SiteUrls)
    $outputFolder = [string]$cfg.OutputFolder
    $batchSize = [int]$cfg.BatchSize
    $itemsPerCsvFile = 100000
    $parsedItemsPerCsv = 0
    if ($null -ne $cfg.ItemsPerCsvFile -and [int]::TryParse([string]$cfg.ItemsPerCsvFile, [ref]$parsedItemsPerCsv) -and $parsedItemsPerCsv -gt 0) {
        $itemsPerCsvFile = $parsedItemsPerCsv
    }
    $maxRetries = [int]$cfg.MaxRetries
    $IncludeVersions = [bool]$cfg.IncludeVersions
    $VersionsLimit = $cfg.VersionsLimit
    $targetLibraryNames = $cfg.TargetLibraryNames
    $dateSuffix = Get-Date -Format 'yyyyMMdd_HHmmss'
    $syncHash.ProgressIndeterminate = $true
    $syncHash.StatusMessage = '正在載入 SharePoint CSOM...'
    Assert-MatchingCsomVersion ([string]$cfg.DllRuntime) ([string]$cfg.DllClient) 'Write-UiLog'
    Add-CsomAssembly ([string]$cfg.DllRuntime)
    Add-CsomAssembly ([string]$cfg.DllClient)
    Initialize-CsomTransport
    $script:CsvSpecialChars = [char[]]@([char]',', [char]'"', [char]"`r", [char]"`n")
    $exportFields = @(Get-ExportColumnSet @($cfg.ExportFields))
    if (-not (Test-Path -LiteralPath $outputFolder)) {
        New-Item -ItemType Directory -Path $outputFolder | Out-Null
        Write-UiLog "已建立輸出資料夾：$outputFolder" 'INFO'
    }
    $script:logFile = Join-Path $outputFolder ("Log_$(Get-Date -Format 'yyyyMMdd')_$dateSuffix.log")
    $exportMode = 'DocumentItems'
    if ($null -ne $cfg.ExportMode -and -not [string]::IsNullOrWhiteSpace([string]$cfg.ExportMode)) { $exportMode = [string]$cfg.ExportMode }
    if ($exportMode -eq 'PermissionMatrix') {
        $matrixScript = Join-Path ([string]$cfg.ScriptRoot) 'PermissionMatrixReport.ps1'
        if (-not (Test-Path -LiteralPath $matrixScript)) { throw "找不到 Permission Matrix 腳本：$matrixScript" }
        . $matrixScript
        Export-PermissionMatrixReport
        return
    }
    Log-Message ("CSV 分檔上限：每 {0} 個掃描項目另存一個新檔。" -f $itemsPerCsvFile) 'INFO' 'White'
    if ($itemsPerCsvFile -lt 1000) {
        Log-Message ("每個 CSV 項目數 {0} 小於 1000，大量文件庫會產生很多檔案。" -f $itemsPerCsvFile) 'WARNING' 'Yellow'
    }
    $siteIndex = 0
    $failedLibs = 0
    $cancelled = $false
    foreach ($siteUrl in $siteUrls) {
        if ($syncHash.CancelRequested) { $cancelled = $true; break }
        $siteIndex++
        $syncHash.ProgressIndeterminate = $false
        $syncHash.ProgressValue = [math]::Round((($siteIndex - 1) / $siteUrls.Count) * 100, 0)
        $syncHash.StatusMessage = "正在掃描網站 ($siteIndex/$($siteUrls.Count)) $siteUrl"
        $ctx = $null
        try {
            Log-Message "=== 正在開始掃描網站: $siteUrl ===" 'INFO' 'Cyan'
            $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
            $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
            Register-CsomWebRequest $ctx
            $lists = $ctx.Web.Lists
            $ctx.Load($lists)
            Invoke-WithRetry { $ctx.ExecuteQuery() }
            $targetLibraries = New-Object System.Collections.Generic.List[object]
            foreach ($candidate in $lists) {
                $template = 0
                $hidden = $false
                try { $template = [int]$candidate.BaseTemplate } catch { $template = 0 }
                try { $hidden = [bool]$candidate.Hidden } catch { $hidden = $false }
                if ($template -ne 101 -or $hidden) { continue }
                if ($null -ne $targetLibraryNames -and @($targetLibraryNames) -notcontains [string]$candidate.Title) { continue }
                [void]$targetLibraries.Add($candidate)
            }
            Log-Message "網站 $siteUrl 符合條件的文件庫：$($targetLibraries.Count) 個" 'INFO' 'White'
            $libIndex = 0
            foreach ($lib in $targetLibraries) {
                if ($syncHash.CancelRequested) { $cancelled = $true; break }
                $libIndex++
                $syncHash.StatusMessage = "網站 $siteIndex/$($siteUrls.Count)，文件庫 $libIndex/$($targetLibraries.Count)：$($lib.Title)"
                try {
                    $continued = Export-DocumentLibrary -ctx $ctx -library $lib -siteUrl $siteUrl
                    if (-not $continued) { $cancelled = $true; break }
                } catch {
                    $failedLibs++
                    Log-Message "文件庫 [$($lib.Title)] 匯出失敗: $($_.Exception.Message)" 'ERROR' 'Red'
                }
            }
        } catch {
            $failedLibs++
            Log-Message "網站 [$siteUrl] 處理失敗: $($_.Exception.Message)" 'ERROR' 'Red'
        } finally {
            if ($ctx) { $ctx.Dispose() }
        }
        if ($cancelled) { break }
    }
    $syncHash.ProgressIndeterminate = $false
    if ($cancelled -or $syncHash.CancelRequested) {
        $syncHash.WorkerState = 'Cancelled'
        $syncHash.StatusMessage = '已取消'
        $syncHash.WorkerMessage = "作業已取消。已寫入的 CSV 會保留。日誌：$script:logFile"
        Log-Message '使用者已取消作業。' 'WARNING' 'Yellow'
        return
    }
    $done = "所有網站處理完成。失敗的網站或文件庫：$failedLibs。日誌：$script:logFile"
    Log-Message '所有網站處理完成。' 'SUCCESS' 'Green'
    Write-UiLog $done 'SUCCESS'
    $syncHash.ProgressValue = 100
    $syncHash.StatusMessage = '完成'
    $syncHash.WorkerMessage = $done
    $syncHash.WorkerState = 'Completed'
}
catch {
    $syncHash.ProgressIndeterminate = $false
    if ($syncHash.CancelRequested) {
        $syncHash.WorkerState = 'Cancelled'
        $syncHash.WorkerMessage = '作業已取消。已寫入的 CSV 會保留。'
        $syncHash.StatusMessage = '已取消'
        Write-UiLog '作業已取消。' 'WARNING'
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
function Reset-LibraryPicker([string]$Summary) {
    $pnlLibraries.Children.Clear()
    $popLibraries.IsOpen = $false
    $tglLibraries.IsChecked = $false
    $tglLibraries.IsEnabled = $false
    if ([string]::IsNullOrWhiteSpace($Summary)) { $Summary = '請先驗證網站' }
    $txtLibrarySummary.Text = $Summary
    $txtLibCount.Text = ''
}
function Update-LibrarySummary {
    $selected = New-Object System.Collections.Generic.List[string]
    $total = 0
    foreach ($child in @($pnlLibraries.Children)) {
        if ($child -isnot [System.Windows.Controls.CheckBox]) { continue }
        $total++
        if ($child.IsChecked -eq $true) {
            $name = [string]$child.Content
            if (-not [string]::IsNullOrWhiteSpace($name)) { [void]$selected.Add($name) }
        }
    }
    if ($total -eq 0) { $txtLibCount.Text = '' } else { $txtLibCount.Text = ('已選 {0} / {1}' -f $selected.Count, $total) }
    if ($total -eq 0) { $txtLibrarySummary.Text = '請先驗證網站'; return }
    if ($selected.Count -eq 0) { $txtLibrarySummary.Text = '尚未選擇文件庫'; return }
    if ($selected.Count -eq $total) { $txtLibrarySummary.Text = ('已選全部 {0} 個文件庫' -f $total); return }
    $preview = @($selected | Select-Object -First 3) -join '、'
    if ($selected.Count -gt 3) { $preview = $preview + '...' }
    $txtLibrarySummary.Text = ('已選 {0} 個：{1}' -f $selected.Count, $preview)
}
function Add-LibraryChoice([string]$Title, [bool]$Selected) {
    $checkBox = New-Object System.Windows.Controls.CheckBox
    $checkBox.Content = $Title
    $checkBox.IsChecked = $Selected
    $checkBox.Margin = New-Object System.Windows.Thickness(2, 3, 2, 3)
    $checkBox.FontSize = 13
    $checkBox.Cursor = [System.Windows.Input.Cursors]::Hand
    $checkBox.Add_Checked({ Update-LibrarySummary })
    $checkBox.Add_Unchecked({ Update-LibrarySummary })
    [void]$pnlLibraries.Children.Add($checkBox)
}
function Get-SelectedLibraryNames {
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($child in @($pnlLibraries.Children)) {
        if ($child -isnot [System.Windows.Controls.CheckBox] -or $child.IsChecked -ne $true) { continue }
        $name = [string]$child.Content
        if (-not [string]::IsNullOrWhiteSpace($name)) { [void]$names.Add($name) }
    }
    return , $names
}
function Test-VisualInside($Source, $Parent) {
    $node = $Source
    while ($null -ne $node) {
        if ($node -eq $Parent) { return $true }
        if (($node -is [System.Windows.Media.Visual]) -or ($node -is [System.Windows.Media.Media3D.Visual3D])) {
            $node = [System.Windows.Media.VisualTreeHelper]::GetParent($node)
        }
        else {
            $node = [System.Windows.LogicalTreeHelper]::GetParent($node)
        }
    }
    return $false
}
function Open-LibraryPopup {
    if (-not $tglLibraries.IsEnabled) { return }
    if ($popColumns.IsOpen) { $popColumns.IsOpen = $false; $tglColumns.IsChecked = $false }
    $width = [double]$tglLibraries.ActualWidth
    if ($width -lt 280) { $width = 420 }
    $popLibraries.Width = $width
    $popLibraries.IsOpen = $true
}
function Get-ConfigBool($Config, [string]$Name, [bool]$Default) {
    if ($null -eq $Config) { return $Default }
    $prop = $Config.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) { return $Default }
    $value = $prop.Value
    if ($value -is [bool]) { return $value }
    $parsed = $false
    if ([bool]::TryParse([string]$value, [ref]$parsed)) { return $parsed }
    return $Default
}
function Get-SelectedExportMode {
    $item = $cmbExportMode.SelectedItem
    if ($null -ne $item -and $null -ne $item.Tag) { return [string]$item.Tag }
    return 'DocumentItems'
}
function Set-SelectedExportMode([string]$Mode) {
    foreach ($item in @($cmbExportMode.Items)) {
        if ([string]$item.Tag -eq $Mode) { $cmbExportMode.SelectedItem = $item; return }
    }
    $cmbExportMode.SelectedIndex = 0
}
function Update-ExportModeUi {
    $matrix = (Get-SelectedExportMode) -eq 'PermissionMatrix'
    if ($matrix) {
        $pnlDocumentScope.Visibility = [System.Windows.Visibility]::Collapsed
        $pnlPermissionScope.Visibility = [System.Windows.Visibility]::Visible
        $chkVersions.Visibility = [System.Windows.Visibility]::Collapsed
    }
    else {
        $pnlDocumentScope.Visibility = [System.Windows.Visibility]::Visible
        $pnlPermissionScope.Visibility = [System.Windows.Visibility]::Collapsed
        $chkVersions.Visibility = [System.Windows.Visibility]::Visible
    }
}
function Update-ColumnSummary {
    $selected = New-Object System.Collections.Generic.List[string]
    $total = 0
    foreach ($child in @($pnlColumns.Children)) {
        if ($child -isnot [System.Windows.Controls.CheckBox]) { continue }
        $total++
        if ($child.IsChecked -eq $true) {
            $name = [string]$child.Content
            if (-not [string]::IsNullOrWhiteSpace($name)) { [void]$selected.Add($name) }
        }
    }
    if ($total -eq 0) { $txtColCount.Text = '' } else { $txtColCount.Text = ('已選 {0} / {1}' -f $selected.Count, $total) }
    if ($total -eq 0) { $txtColumnSummary.Text = '沒有欄位'; return }
    if ($selected.Count -eq 0) { $txtColumnSummary.Text = '尚未選擇欄位'; return }
    if ($selected.Count -eq $total) { $txtColumnSummary.Text = ('已選全部 {0} 個欄位' -f $total); return }
    $preview = @($selected | Select-Object -First 3) -join '、'
    if ($selected.Count -gt 3) { $preview = $preview + '...' }
    $txtColumnSummary.Text = ('已選 {0} 個：{1}' -f $selected.Count, $preview)
}
function Add-PermissionColumn([string]$Title, [bool]$Selected) {
    foreach ($child in @($pnlColumns.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox] -and [string]$child.Content -eq $Title) { return }
    }
    $checkBox = New-Object System.Windows.Controls.CheckBox
    $checkBox.Content = $Title
    $checkBox.IsChecked = $Selected
    $checkBox.Margin = New-Object System.Windows.Thickness(2, 3, 2, 3)
    $checkBox.FontSize = 13
    $checkBox.Cursor = [System.Windows.Input.Cursors]::Hand
    $checkBox.Add_Checked({ Update-ColumnSummary })
    $checkBox.Add_Unchecked({ Update-ColumnSummary })
    [void]$pnlColumns.Children.Add($checkBox)
}
function Get-SelectedPermissionColumns {
    foreach ($child in @($pnlColumns.Children)) {
        if ($child -isnot [System.Windows.Controls.CheckBox] -or $child.IsChecked -ne $true) { continue }
        $name = [string]$child.Content
        if (-not [string]::IsNullOrWhiteSpace($name)) { $name }
    }
}
function Set-PermissionColumnChecks([bool]$Selected) {
    foreach ($child in @($pnlColumns.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox]) { $child.IsChecked = $Selected }
    }
    Update-ColumnSummary
}
function Open-ColumnPopup {
    if ($popLibraries.IsOpen) { $popLibraries.IsOpen = $false; $tglLibraries.IsChecked = $false }
    $width = [double]$tglColumns.ActualWidth
    if ($width -lt 280) { $width = 520 }
    $popColumns.Width = $width
    $popColumns.IsOpen = $true
}
function Update-PermissionUiFromConfig {
    $cfg = $script:PendingPermissionConfig
    $saved = @{}
    $hasSaved = $false
    if ($null -ne $cfg) {
        $modeProp = $cfg.PSObject.Properties['ExportMode']
        if ($null -ne $modeProp -and -not [string]::IsNullOrWhiteSpace([string]$modeProp.Value)) { Set-SelectedExportMode ([string]$modeProp.Value) }
        $chkPermSubsites.IsChecked = Get-ConfigBool $cfg 'PermissionIncludeSubsites' $true
        $chkPermHidden.IsChecked = Get-ConfigBool $cfg 'PermissionIncludeHiddenLists' $true
        $chkPermAdmins.IsChecked = Get-ConfigBool $cfg 'PermissionIncludeSiteAdmins' $true
        $chkPermExpand.IsChecked = Get-ConfigBool $cfg 'PermissionExpandGroupMembers' $false
        $chkPermInheritedItems.IsChecked = Get-ConfigBool $cfg 'PermissionIncludeInheritedItems' $false
        $prop = $cfg.PSObject.Properties['PermissionColumns']
        if ($null -ne $prop -and $null -ne $prop.Value) {
            $hasSaved = $true
            foreach ($name in @($prop.Value)) {
                $text = ([string]$name).Trim()
                if (-not [string]::IsNullOrWhiteSpace($text)) { $saved[$text] = $true }
            }
        }
    }
    $script:PermissionColumnsWereSaved = $hasSaved
    $pnlColumns.Children.Clear()
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($name in @($script:PermissionColumnDefaults)) { [void]$names.Add([string]$name) }
    foreach ($name in @($saved.Keys)) { if (-not $names.Contains([string]$name)) { [void]$names.Add([string]$name) } }
    foreach ($name in @($script:LastDiscoveredRoles)) {
        $text = ([string]$name).Trim()
        if (-not [string]::IsNullOrWhiteSpace($text) -and -not $names.Contains($text)) { [void]$names.Add($text) }
    }
    foreach ($name in @($names)) {
        $checked = $true
        if ($hasSaved) { $checked = [bool]$saved.ContainsKey([string]$name) }
        Add-PermissionColumn ([string]$name) $checked
    }
    Update-ColumnSummary
    Update-ExportModeUi
}
function Add-DiscoveredPermissionRoles($Names) {
    $script:LastDiscoveredRoles = @($Names)
    $existing = @{}
    foreach ($child in @($pnlColumns.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox]) { $existing[[string]$child.Content] = $true }
    }
    $added = 0
    foreach ($name in @($Names)) {
        $text = ([string]$name).Trim()
        if ([string]::IsNullOrWhiteSpace($text) -or $text.StartsWith('System.') -or $existing.ContainsKey($text)) { continue }
        Add-PermissionColumn $text (-not [bool]$script:PermissionColumnsWereSaved)
        $existing[$text] = $true
        $added++
    }
    if ($added -gt 0) {
        Update-ColumnSummary
        Write-LocalLog ("已加入網站上的其他權限等級 {0} 個。可在欄位下拉清單取消不要輸出的欄。" -f $added) 'INFO'
    }
}
Update-PermissionUiFromConfig
function Set-LibraryChecks([bool]$Selected) {
    foreach ($child in @($pnlLibraries.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox]) { $child.IsChecked = $Selected }
    }
    Update-LibrarySummary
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
$authScript = $script:CsomLoaderSource + "`n" + @'
$ErrorActionPreference = 'Stop'
function Write-AuthLog([string]$Message, [string]$Level) {
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    [void]$syncHash.LogLines.Add($line)
}
function Get-ErrorChain($errorRecord) {
    $parts = New-Object System.Collections.Generic.List[string]
    $ex = $null
    if ($errorRecord -and $errorRecord.Exception) { $ex = $errorRecord.Exception }
    while ($null -ne $ex) {
        $text = [string]$ex.Message
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $trim = $text.Trim()
            if (-not $parts.Contains($trim)) { [void]$parts.Add($trim) }
        }
        $ex = $ex.InnerException
    }
    if ($parts.Count -eq 0) { return '無法連接網站。' }
    return ($parts -join ' ')
}
function Import-CsomAssembly([string]$Path) {
    Add-TrustedCsomAssembly -Path $Path -LogCommand 'Write-AuthLog'
}
$ctx = $null
try {
    $syncHash.StatusMessage = '正在驗證網站連線...'
    $syncHash.ProgressIndeterminate = $true
    Write-AuthLog ("開始驗證：" + $authSiteUrl + "（目前 Windows 帳戶）") 'INFO'
    Assert-MatchingCsomVersion $authDllRuntime $authDllClient 'Write-AuthLog'
    Import-CsomAssembly $authDllRuntime
    Import-CsomAssembly $authDllClient
    $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($authSiteUrl)
    $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    $ctx.RequestTimeout = 120000
    $web = $ctx.Web
    $ctx.Load($web)
    $ctx.Load($web.Lists)
    $ctx.Load($web.RoleDefinitions)
    $ctx.ExecuteQuery()
    $account = ''
    try {
        $ctx.Load($web.CurrentUser)
        $ctx.ExecuteQuery()
        $account = [string]$web.CurrentUser.LoginName
    } catch { $account = '' }
    $titles = New-Object System.Collections.Generic.List[string]
    foreach ($list in $web.Lists) {
        $template = 0
        try { $template = [int]$list.BaseTemplate } catch { $template = 0 }
        $hidden = $false
        try { $hidden = [bool]$list.Hidden } catch { $hidden = $false }
        if ($template -ne 101 -or $hidden) { continue }
        $name = [string]$list.Title
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        [void]$titles.Add($name.Trim())
    }
    $ordered = New-Object System.Collections.Generic.List[string]
    foreach ($name in @($titles | Sort-Object -Unique)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$name)) { [void]$ordered.Add([string]$name) }
    }
    $roles = New-Object System.Collections.Generic.List[string]
    foreach ($definition in $web.RoleDefinitions) {
        $roleName = ''
        try { $roleName = [string]$definition.Name } catch { $roleName = '' }
        if ([string]::IsNullOrWhiteSpace($roleName)) { continue }
        if ($roleName.StartsWith('System.')) { continue }
        [void]$roles.Add($roleName.Trim())
    }
    $siteTitle = [string]$web.Title
    if ([string]::IsNullOrWhiteSpace($siteTitle)) { $siteTitle = [string]$authSiteUrl }
    $syncHash.AuthResult = @{
        Ok = $true
        SiteUrl = [string]$authSiteUrl
        SiteTitle = $siteTitle
        Account = $account
        Libraries = $ordered
        RoleDefinitions = $roles
    }
    $syncHash.AuthMessage = '驗證成功'
    $syncHash.AuthState = 'Succeeded'
    $syncHash.StatusMessage = '驗證成功'
    $syncHash.ProgressIndeterminate = $false
    Write-AuthLog ("驗證成功：" + $siteTitle + "；帳戶：" + $account + "；文件庫：" + $ordered.Count) 'SUCCESS'
}
catch {
    $message = Get-ErrorChain $_
    $syncHash.AuthResult = @{ Ok = $false; SiteUrl = [string]$authSiteUrl; Libraries = (New-Object System.Collections.Generic.List[string]) }
    $syncHash.AuthMessage = $message
    $syncHash.AuthState = 'Failed'
    $syncHash.StatusMessage = '驗證失敗'
    $syncHash.ProgressIndeterminate = $false
    Write-AuthLog ("驗證失敗：" + $message) 'ERROR'
}
finally {
    if ($ctx) { try { $ctx.Dispose() } catch {} }
}
'@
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
    Write-Output 'SELFTEST_OK'; $window.Close(); return
}
$timer.Start(); $null = $window.ShowDialog()
