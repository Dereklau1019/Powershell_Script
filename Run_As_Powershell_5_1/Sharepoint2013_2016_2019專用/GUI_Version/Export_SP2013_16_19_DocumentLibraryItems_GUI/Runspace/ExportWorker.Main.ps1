# Runspace/ExportWorker.Main.ps1
# 匯出作業進入點。DocumentItems 走 CSV；PermissionMatrix 會 dot-source 同目錄的 PermissionMatrixReport.ps1。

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
