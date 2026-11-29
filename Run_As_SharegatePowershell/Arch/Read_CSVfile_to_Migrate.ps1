# ✅ Start timer
Import-Module ShareGate
$startTime = Get-Date
Write-Host "🚀 Migration started at $($startTime.ToString("yyyy-MM-dd HH:mm:ss"))" -ForegroundColor Cyan

# ✅ Setup
$today = Get-Date -Format "yyyyMMdd"
$reportOutputPath = "C:\Users\User\Desktop\Report\Result_$today.csv"
$csvFilePath = "C:\Users\User\Desktop\Project\BSOL SPFx\powershellScript\SharegateVersion\SharegatePowershellScript\MigrationCsv.csv"

# ✅ Credentials
$account = "testing1@pg6t.onmicrosoft.com"
$password = ConvertTo-SecureString 'P@ssw0rd' -AsPlainText -Force
$cred = New-Object System.Management.Automation.PSCredential ($account, $password)

# ✅ Copy settings
$copysettings = New-CopySettings -OnWarning Continue -OnError Skip -OnSiteObjectExists Merge -OnContentItemExists IncrementalUpdate

# ✅ Load migration table
$table = Import-Csv $csvFilePath -Delimiter ","
Write-Host "✅ CSV loaded. Rows to process: $($table.Count)" -ForegroundColor Green

# ✅ Init counters
$successCount = 0
$failedCount = 0
$previousRow = $null

foreach ($row in $table) {
    try {
        $sourceSiteUrl = $row.SourceSiteUrl
        $sourceDocumentLibraryName = $row.SourceDocumentLibraryName
        $sourceFolderPath = $row.SourceFolderPath
        $destinationSiteUrl = $row.DestinationSiteUrl
        
        Connect-PnPOnline -Url $destinationSiteUrl -Credentials $cred
        Write-Host "Migrating: [$sourceSiteUrl/$sourceDocumentLibraryName/$sourceFolderPath] → [$destinationSiteUrl/$sourceDocumentLibraryName/$sourceFolderPath]" -ForegroundColor Cyan

        # ✅ Check previous folder
        if ($null -ne $previousRow) {
            $maxRetries = 10
            $retryInterval = 5
            $retryCount = 0
            while ($retryCount -lt $maxRetries) {
                Connect-PnPOnline -Url $previousRow.DestinationSiteUrl -Credentials $cred
                $checkPath = "$($previousRow.SourceDocumentLibraryName)/$($previousRow.SourceFolderPath)"
                $folder = Get-PnPFolder $checkPath -ErrorAction SilentlyContinue

                if ($folder) {
                    Write-Host "✅ 上一筆資料夾已存在" -ForegroundColor Green
                    break
                }
                else {
                    Write-Host "⏳ 等待上一筆資料夾出現（第 $($retryCount + 1)/$maxRetries 次）..." -ForegroundColor Yellow
                    Start-Sleep -Seconds $retryInterval
                    $retryCount++
                }
            }
            if (-not $folder) {
                Write-Host "❌ 超過最大等待次數，上一筆資料夾未出現" -ForegroundColor Red
            }
        }

        # ✅ Check if current folder exists
        $folders = $sourceFolderPath -split "/" #將路徑切成一層層
        $currentPath = ""
        
        foreach ($folder in $folders) {
            # 組合目前要檢查的完整路徑
            $currentPath = if ($currentPath -eq "") { $folder } else { "$currentPath/$folder" }

            # 檢查目前層級的資料夾是否存在
            $existingFolder = Get-PnPFolder -Url "$sourceDocumentLibraryName/$currentPath" -ErrorAction SilentlyContinue

            if (-not $existingFolder) {
                Write-Host "Creating folder: $currentPath"
                Add-PnPFolder -Name $folder -Folder "$sourceDocumentLibraryName/$(Split-Path -Path $currentPath -Parent)" 
            }
            else {
                Write-Host "Folder exists: $currentPath"
            }
        }

        # ✅ Start migration
        $sourceSite = Connect-Site -Url $sourceSiteUrl -Username $account -Password $password
        $destinationSite = Connect-Site -Url $destinationSiteUrl -Username $account -Password $password

        $sourceList = Get-List -Name $sourceDocumentLibraryName -Site $sourceSite
        $destinationList = Get-List -Name $sourceDocumentLibraryName -Site $destinationSite

        Write-Host "✅ Start migration . . ." -ForegroundColor Green
        $result = Copy-Content -NoContent -SourceList $sourceList -DestinationList $destinationList -SourceFolder $sourceFolderPath -DestinationFolder $sourceFolderPath -CopySettings $copysettings

        if ($result) {
            Write-Host "✅ 遷移成功！" -ForegroundColor Green
            Write-Host "📂 來源：$($sourceList.Title)" -ForegroundColor Gray
            Write-Host "📥 目標：$($destinationList.Title)" -ForegroundColor Gray
        }

        $data = [PSCustomObject]@{
            SourceSiteUrl             = $sourceSiteUrl
            SourceDocumentLibraryName = $sourceDocumentLibraryName
            Status                    = "Success"
            Message                   = "N/A"
            TimeStamp                 = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        }

        $successCount++

        # ✅ Write log
        if (-not (Test-Path $reportOutputPath)) {
            $data | Export-Csv -Path $reportOutputPath -NoTypeInformation -Encoding UTF8
        }
        else {
            $data | Export-Csv -Path $reportOutputPath -NoTypeInformation -Append -Encoding UTF8
        }

        $previousRow = $row
    }
    catch {
        $lastError = $_.Exception.Message
        Write-Host "❌ 發生錯誤: $_" -ForegroundColor Red

        $data = [PSCustomObject]@{
            SourceSiteUrl             = $row.SourceSiteUrl
            SourceDocumentLibraryName = $row.SourceDocumentLibraryName
            Status                    = "Failed"
            Message                   = $lastError
            TimeStamp                 = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        }

        $data | Export-Csv -Path $reportOutputPath -NoTypeInformation -Append -Encoding UTF8
        $failedCount++
    }
}

# ✅ End timer
$endTime = Get-Date
$duration = $endTime - $startTime

Write-Host "`n✅ Migration completed at $($endTime.ToString("yyyy-MM-dd HH:mm:ss"))" -ForegroundColor Green
Write-Host "⏱️ Total time: $($duration.Hours)h $($duration.Minutes)m $($duration.Seconds)s" -ForegroundColor Cyan
Write-Host "📊 Summary: Success = $successCount | Failed = $failedCount" -ForegroundColor Yellow
