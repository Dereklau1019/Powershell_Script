# Ui/Gui.Config.ps1
# config.json 的讀取、驗證與儲存。畫面控制項由 Gui.Controls.ps1 建立。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
}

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
