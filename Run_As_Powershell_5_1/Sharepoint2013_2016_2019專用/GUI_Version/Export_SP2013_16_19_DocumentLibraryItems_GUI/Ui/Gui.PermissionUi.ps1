# Ui/Gui.PermissionUi.ps1
# 匯出模式切換，以及 Permission Matrix 欄位複選。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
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
