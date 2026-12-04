# Runspace/ExportWorker.Common.ps1
# 文件庫匯出的共用函式。只存在於匯出 Runspace，入口會把它接在 CsomAssemblyLoader 後面。
# 依賴：$syncHash，以及 CSOM 載入器裡的 Add-TrustedCsomAssembly / Assert-MatchingCsomVersion。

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
