#Requires -Version 5.1
<#
.SYNOPSIS
  Export_SP2013_DocumentLibraryItems 的 WPF GUI 版本（Windows PowerShell 5.1）。
.DESCRIPTION
  入口腳本只負責啟動、組介面，以及依序載入元件。業務程式已依職責拆開：

  Ui/MainWindow.xaml                  畫面版面
  Ui/Gui.Controls.ps1                 控制項與執行狀態（dot-source）
  Ui/Gui.Config.ps1                   config.json 讀寫與數字驗證（dot-source）
  Ui/Gui.WorkerUi.ps1                 日誌、進度、匯出 Runspace、檔案對話框（dot-source）
  Ui/Gui.LibraryPicker.ps1            文件庫複選（dot-source）
  Ui/Gui.PermissionUi.ps1             匯出模式與 Permission Matrix 欄位（dot-source）
  Ui/Gui.SiteAuth.ps1                 網站驗證的畫面流程（dot-source）
  Ui/Gui.Events.ps1                   按鈕、計時器與視窗事件（dot-source）
  Ui/Gui.SelfTest.ps1                 GUI_SELFTEST=1 的啟動自我檢查（dot-source）
  Lib/CsomAssemblyLoader.ps1          CSOM DLL 解除封鎖、本機快取與版本檢查
  Runspace/ExportWorker.Common.ps1    匯出 Runspace 的 CSV 與欄位函式
  Runspace/ExportWorker.Library.ps1   單一文件庫分頁匯出
  Runspace/ExportWorker.Main.ps1      匯出作業進入點
  Runspace/SiteAuthWorker.ps1         網站驗證 Runspace
  PermissionMatrixReport.ps1          Permission Matrix。由匯出 Runspace 在執行時載入

  背景 Runspace 是另一個 PowerShell 工作階段，看不到 UI 行程裡的函式。
  因此 CSOM 載入器與匯出、驗證程式是以腳本文字送進 Runspace，不是只在 UI dot-source 一次。
  修改 Lib/CsomAssemblyLoader.ps1 後，UI、匯出與驗證會一起用到新版本。

  行為對應：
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
  - 匯出類型                 -> 文件庫項目，或 Sharegate 格式的 Permission Matrix Report
  - Permission Matrix        -> 欄位可複選；輸出 Permissions matrix report_網站_時間.xlsx
  - 匯出欄位                 -> config.json 的 ExportFields；未指定時只輸出路徑、類型、大小、修改時間
  - 兩百萬筆                 -> 依 ID 索引分頁、ViewFields 限縮、StreamWriter 串流寫入、每 N 筆分檔、checkpoint 續傳
  - 分頁查詢在背景 Runspace 執行，UI 只更新日誌與進度
.NOTES
  建議執行：
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ".\Export_SP2013_DocumentLibraryItems_GUI.ps1"
  非 Windows PowerShell 5.1 STA 時會自動重新開啟。
  不需要本機系統管理員；帳戶需能讀取 SharePoint 文件庫，並可寫入輸出資料夾。
  從網際網路或 ZIP 複製的 CSOM DLL 若仍有 Zone.Identifier，Windows PowerShell 5.1 會以
  HRESULT 0x80131515 拒絕載入。腳本會先解除封鎖；若 DLL 在網路路徑或無法解除封鎖，改從本機快取載入。
  同目錄 DLL 優先使用 ISAPI_16，其次 ISAPI、ISAPI_15。
  紅框設定預設讀取腳本同目錄 config.json。畫面仍可修改，按「儲存設定」寫回；「重新載入」會捨棄未儲存的修改。
  開啟歷史版本會明顯變慢。歷史版本必須先載入 ListItem.Versions，否則會出現 collection has not been initialized。
  取消會在目前這一批 ExecuteQuery 結束後停止，已寫入的 CSV（含已完成的分檔）會保留。
  Ui 底下的 ps1 只能由本檔 dot-source。Runspace 底下的 ps1 不可單獨執行，也不可引用畫面控制項。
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

function Resolve-GuiComponentPath {
    param([Parameter(Mandatory)][string]$RelativePath)
    $path = Join-Path $script:GuiScriptRoot $RelativePath
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "找不到腳本元件：$path"
    }
    return $path
}
function Read-GuiComponentText {
    param([Parameter(Mandatory)][string]$RelativePath)
    $text = [System.IO.File]::ReadAllText((Resolve-GuiComponentPath $RelativePath))
    return $text.TrimStart([char]0xFEFF).TrimEnd()
}
# Dot-source 必須寫在腳本最外層。若包進函式，函式結束後新定義的函式與控制項變數會一起消失。

# --- 畫面 ---
$xaml = Read-GuiComponentText 'Ui\MainWindow.xaml'
$stringReader = New-Object System.IO.StringReader $xaml
$xmlReader = [System.Xml.XmlReader]::Create($stringReader)
try { $window = [Windows.Markup.XamlReader]::Load($xmlReader) }
catch { Write-Error ("無法載入介面： " + $_.Exception.Message); return }
finally { $xmlReader.Close(); $stringReader.Dispose() }

# --- 控制項、設定，以及要送進 Runspace 的腳本文字 ---
. (Resolve-GuiComponentPath 'Ui\Gui.Controls.ps1')
. (Resolve-GuiComponentPath 'Ui\Gui.Config.ps1')
Import-GuiConfigIntoUi

$script:CsomLoaderSource = Read-GuiComponentText 'Lib\CsomAssemblyLoader.ps1'
. ([scriptblock]::Create($script:CsomLoaderSource))
$workerScript = @(
    $script:CsomLoaderSource
    (Read-GuiComponentText 'Runspace\ExportWorker.Common.ps1')
    (Read-GuiComponentText 'Runspace\ExportWorker.Library.ps1')
    (Read-GuiComponentText 'Runspace\ExportWorker.Main.ps1')
) -join "`n"
$workerScript += "`n"
$authScript = @(
    $script:CsomLoaderSource
    (Read-GuiComponentText 'Runspace\SiteAuthWorker.ps1')
) -join "`n"
$authScript += "`n"

# --- 畫面行為。Permission 函式必須晚於第一次 Import-GuiConfigIntoUi，以保留原本的載入順序。 ---
. (Resolve-GuiComponentPath 'Ui\Gui.WorkerUi.ps1')
. (Resolve-GuiComponentPath 'Ui\Gui.LibraryPicker.ps1')
. (Resolve-GuiComponentPath 'Ui\Gui.PermissionUi.ps1')
Update-PermissionUiFromConfig
. (Resolve-GuiComponentPath 'Ui\Gui.SiteAuth.ps1')
. (Resolve-GuiComponentPath 'Ui\Gui.Events.ps1')
. (Resolve-GuiComponentPath 'Ui\Gui.SelfTest.ps1')
if ($script:GuiSelfTestExit) { return }
$timer.Start(); $null = $window.ShowDialog()
