# Runspace/ExportWorker.Library.ps1
# 單一文件庫的分頁查詢、checkpoint 續傳與 CSV 分檔。
# 必須排在 ExportWorker.Common.ps1 之後、ExportWorker.Main.ps1 之前。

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
