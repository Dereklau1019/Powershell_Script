# Ui/Gui.LibraryPicker.ps1
# 文件庫複選下拉。驗證成功後才填入清單。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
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

function Set-LibraryChecks([bool]$Selected) {
    foreach ($child in @($pnlLibraries.Children)) {
        if ($child -is [System.Windows.Controls.CheckBox]) { $child.IsChecked = $Selected }
    }
    Update-LibrarySummary
}
