# Ui/Gui.Controls.ps1
# 找出 WPF 控制項，並建立 UI 與背景作業共用的狀態。
# 由入口腳本 dot-source，變數會留在入口腳本範圍。
if ($MyInvocation.InvocationName -ne '.') {
    Write-Error '這個檔案必須由 Export_SP2013_DocumentLibraryItems_GUI.ps1 dot-source，不能直接執行。'
    return
}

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
