#Requires -Version 5.1
<#
.SYNOPSIS
    Export SharePoint document library items to CSV with CSOM.

.DESCRIPTION
    Walks the configured SharePoint sites, reads every non-hidden document
    library (BaseTemplate 101), and writes one UTF-8 CSV per library.
    Written for Windows PowerShell 5.1 and a SharePoint 2019 document library.
    The same export also works against SharePoint 2013 and 2016.

    Run:
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Export_SP2013_DocumentLibraryItems.ps1

    Do not run this script in PowerShell 7. These CSOM assemblies target
    .NET Framework.

.NOTES
    HRESULT 0x80131515
        Add-Type fails with "Operation is not supported (Exception from
        HRESULT: 0x80131515)" when Microsoft.SharePoint.Client*.dll still has
        a Zone.Identifier mark, or when the DLL is opened straight from a UNC
        path. .NET Framework refuses the load, so ClientContext does not exist.
        The old script caught that later and still printed success.
        This script writes the two DLLs to a local temp folder without the
        zone mark, loads Runtime.dll before Client.dll, and stops the run if
        ClientContext is still missing.

    CSOM calls from Windows PowerShell
        ClientContext.Load on these assemblies has no string overload. Calls
        such as Load($items, "Include(FieldValues)") throw "Cannot find an
        overload for Load". Use Load() for scalar properties, and Retrieve()
        or RetrieveItems().Retrieve() when only some properties are needed.

    SharePoint 2019
        Prefer GUI_Version\ISAPI_16 next to this script, or the 16.0 assemblies
        from "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\16\ISAPI".
        GUI_Version\ISAPI_15 is the SharePoint 2013 client and is used only when
        16.0 is not available. FileVersion.Size is still a 32-bit integer in both
        builds, so a previous version larger than 2 GB is not reported correctly.
        The current item's File_x0020_Size value is not affected.

    Version history
        CSOM 16 exposes ListItem.Versions, including the column values of each
        older version. Those values are written on History rows.
        CSOM 15 can read file-version label, time, author, size, url, and
        check-in comment only. Its History rows leave library columns blank.
        The current item is never copied onto an old version.
        VersionsLimit only limits the CSV. The server still returns every
        version of each requested file.

    List view threshold
        The fast path pages the whole library by the indexed ID column.
        If SharePoint rejects that query, the script reads one folder at a
        time. A single folder that itself contains more than 5,000 items can
        still be rejected; that limit is enforced by SharePoint.

    Other behavior
        Minor versions are returned only when this account is allowed to see
        drafts. CSV cells are quoted, values longer than 32,000 characters are
        truncated, and values that Excel would treat as formulas are prefixed.
        Dates use invariant yyyy-MM-dd HH:mm:ss and are the CSOM timestamps
        (client local time), not converted to UTC.
#>

# =============================================================================
# Configuration
# =============================================================================

# Site collection or web URLs to scan.
$siteUrls = @("http://ishare02.mtr.com.hk/s/pt")

# Folder for the CSV files and the run log. It is created when missing.
$outputFolder = "\\TWDISHA102V\Shared\Insight Migration Document\iShare_SP2013_SIT"

# Folder that contains Microsoft.SharePoint.Client.dll and
# Microsoft.SharePoint.Client.Runtime.dll.
# Leave $null to search, in order:
#   1. GUI_Version\ISAPI_16 next to this script (SharePoint 2019 / 2016 client)
#   2. SharePoint 2019 / 2016 hive (16\ISAPI), when it is installed
#   3. GUI_Version\ISAPI (older folder layout)
#   4. GUI_Version\ISAPI_15 (SharePoint 2013 client)
#   5. SharePoint 2013 hive (15\ISAPI)
#   6. The legacy migration share
# Set this when the 16.0 DLLs live somewhere else.
$csomDirectory = $null

# Items requested per round trip. Must stay at or below 5,000.
# Use 1000-2000 when $IncludeVersions is $false. Lower it if a page times out.
$batchSize = 500

# Files whose version history is requested together. CSOM 16 returns every
# column of every version, so keep this small. The script splits a failed chunk.
$versionBatchSize = 15

# Retries for a dropped connection, a timeout, or a busy server.
# Access denied and list-view threshold errors are not retried.
$maxRetries = 3

# ClientContext.RequestTimeout, in milliseconds.
$requestTimeoutMs = 300000

# Also write previous file versions. This is the expensive switch.
# CSOM 16 writes the old column values. CSOM 15 writes version metadata only.
$IncludeVersions = $true

# Previous versions kept per file. 0 keeps every version the server returns.
# The current item is always written as its own row.
$VersionsLimit = 5

# Library titles to export, for example @("Publish", "Contracts").
# $null or an empty list exports every non-hidden document library.
$targetLibraryNames = $null

# =============================================================================
# Run state
# =============================================================================

$script:ScriptRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($script:ScriptRoot)) {
    $commandPath = $MyInvocation.MyCommand.Path
    if (-not [string]::IsNullOrWhiteSpace($commandPath)) {
        $script:ScriptRoot = Split-Path -Parent $commandPath
    }
}
if ([string]::IsNullOrWhiteSpace($script:ScriptRoot)) {
    $script:ScriptRoot = (Get-Location).ProviderPath
}

$script:LogWriter = $null
$script:LogPath = $null
$script:RunStamp = $null
$script:FailureCount = 0
$script:SuccessCount = 0
$script:ReportedVersionSizeLimit = $false
$script:SupportsItemVersions = $null

# =============================================================================
# Logging
# =============================================================================

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet("INFO", "WARNING", "ERROR", "SUCCESS")][string]$Level = "INFO"
    )

    $color = "Gray"
    if ($Level -eq "WARNING") { $color = "Yellow" }
    elseif ($Level -eq "ERROR") { $color = "Red" }
    elseif ($Level -eq "SUCCESS") { $color = "Green" }

    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Level, $Message
    Write-Host $line -ForegroundColor $color
    if ($null -ne $script:LogWriter) {
        try { $script:LogWriter.WriteLine($line) } catch { }
    }
}

function Initialize-RunLog {
    if ([string]::IsNullOrWhiteSpace($outputFolder)) {
        throw "Set `$outputFolder at the top of the script before running it."
    }
    if (-not (Test-Path -LiteralPath $outputFolder)) {
        New-Item -ItemType Directory -Path $outputFolder -Force | Out-Null
    }

    $script:RunStamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $script:LogPath = Join-Path $outputFolder ("Export_DocumentLibrary_{0}.log" -f $script:RunStamp)
    $utf8Bom = New-Object System.Text.UTF8Encoding $true
    $script:LogWriter = New-Object System.IO.StreamWriter($script:LogPath, $true, $utf8Bom)
    $script:LogWriter.AutoFlush = $true
    Write-Log "Log file: $($script:LogPath)"
}

function Close-RunLog {
    if ($null -ne $script:LogWriter) {
        try {
            $script:LogWriter.Flush()
            $script:LogWriter.Dispose()
        }
        catch { }
        $script:LogWriter = $null
    }
}

# =============================================================================
# Text conversion
# =============================================================================

function ConvertTo-InvariantTimestamp {
    param($Value)
    if ($null -eq $Value -or $Value -isnot [datetime]) { return "" }
    $timestamp = [datetime]$Value
    $text = $timestamp.ToString("yyyy-MM-dd HH:mm:ss", [System.Globalization.CultureInfo]::InvariantCulture)
    if ($timestamp.Kind -eq [DateTimeKind]::Utc) { return $text + "Z" }
    return $text
}

function ConvertTo-FieldText {
    param($Value)

    if ($null -eq $Value -or $Value -is [System.DBNull]) { return "" }
    if ($Value -is [string]) { return $Value }
    if ($Value -is [datetime]) { return (ConvertTo-InvariantTimestamp $Value) }
    if ($Value -is [bool]) { return $Value.ToString() }
    if ($Value -is [double] -or $Value -is [single] -or $Value -is [decimal]) {
        return $Value.ToString([System.Globalization.CultureInfo]::InvariantCulture)
    }

    $typeName = $Value.GetType().FullName
    if ($typeName -eq "Microsoft.SharePoint.Client.FieldUserValue" -or
        $typeName -eq "Microsoft.SharePoint.Client.FieldLookupValue") {
        if ($null -eq $Value.LookupValue) { return "" }
        return [string]$Value.LookupValue
    }
    if ($typeName -eq "Microsoft.SharePoint.Client.FieldUrlValue") {
        $url = [string]$Value.Url
        $description = [string]$Value.Description
        if (-not [string]::IsNullOrWhiteSpace($description) -and -not [string]::IsNullOrWhiteSpace($url)) {
            return ($description + "|" + $url)
        }
        return $url
    }
    if ($typeName -eq "Microsoft.SharePoint.Client.FieldGeolocationValue") {
        $culture = [System.Globalization.CultureInfo]::InvariantCulture
        return ("{0},{1}" -f ([double]$Value.Latitude).ToString($culture), ([double]$Value.Longitude).ToString($culture))
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        $parts = New-Object "System.Collections.Generic.List[string]"
        foreach ($entry in $Value) {
            $parts.Add((ConvertTo-FieldText $entry))
        }
        return ($parts -join "; ")
    }
    return $Value.ToString()
}

function ConvertTo-CsvField {
    param($Value)

    if ($null -eq $Value) { return "" }
    $text = [string]$Value
    if ($text.Length -gt 32000) {
        $text = $text.Substring(0, 32000) + "...[truncated]"
    }

    # Excel evaluates a leading =, +, @, or tab as a formula. Leave real negative numbers alone.
    $formula = $text.StartsWith("=") -or $text.StartsWith("+") -or $text.StartsWith("@") -or $text.StartsWith([string][char]9)
    if (-not $formula -and $text.StartsWith("-") -and $text.Length -gt 1 -and -not [char]::IsDigit($text[1])) {
        $formula = $true
    }
    if ($formula) { $text = "'" + $text }

    $needsQuotes = $false
    foreach ($char in $text.ToCharArray()) {
        if ($char -eq '"' -or $char -eq ',' -or $char -eq "`r" -or $char -eq "`n") {
            $needsQuotes = $true
            break
        }
    }
    if ($needsQuotes) { return '"' + $text.Replace('"', '""') + '"' }
    return $text
}

function Write-CsvRow {
    param(
        [Parameter(Mandatory = $true)]$Writer,
        [Parameter(Mandatory = $true)]$Cells
    )

    $encoded = New-Object "System.Collections.Generic.List[string]"
    foreach ($cell in $Cells) {
        $encoded.Add((ConvertTo-CsvField $cell))
    }
    $Writer.WriteLine([string]::Join(",", $encoded.ToArray()))
}

function Get-ClientProperty {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    try {
        if (-not $Object.IsPropertyAvailable($Name)) { return $null }
        return $Object.$Name
    }
    catch {
        return $null
    }
}

function Get-ItemFieldText {
    param($Item, [string]$FieldName)
    try {
        if ($null -eq $Item.FieldValues -or -not $Item.FieldValues.ContainsKey($FieldName)) { return "" }
        return (ConvertTo-FieldText $Item.FieldValues[$FieldName])
    }
    catch {
        return ""
    }
}

function Get-UserText {
    param($User)
    if ($null -eq $User) { return "" }
    $title = ""
    $login = ""
    try { if ($User.IsPropertyAvailable("Title")) { $title = [string]$User.Title } } catch { $title = "" }
    try { if ($User.IsPropertyAvailable("LoginName")) { $login = [string]$User.LoginName } } catch { $login = "" }
    if (-not [string]::IsNullOrWhiteSpace($title) -and -not [string]::IsNullOrWhiteSpace($login)) {
        return ($title + " <" + $login + ">")
    }
    if (-not [string]::IsNullOrWhiteSpace($title)) { return $title }
    return $login
}

function Get-SafeFileToken {
    param([string]$Value, [string]$Fallback, [int]$MaxLength = 80)
    $token = ""
    if (-not [string]::IsNullOrWhiteSpace($Value)) {
        $token = [regex]::Replace($Value, '[\\/:*?"<>|]', "_").Trim()
        while ($token.Length -gt 0 -and ($token.EndsWith(".") -or $token.EndsWith(" "))) {
            $token = $token.Substring(0, $token.Length - 1).Trim()
        }
    }
    if ([string]::IsNullOrWhiteSpace($token)) { $token = $Fallback }
    if ($token.Length -gt $MaxLength) { $token = $token.Substring(0, $MaxLength).Trim() }
    return $token
}

function Get-SiteFolderName {
    param([string]$SiteUrl)
    $trimmed = $SiteUrl.Trim().TrimEnd("/") -replace "^https?://", ""
    $parts = @($trimmed -split "/")
    if ($parts.Count -ge 2) {
        $raw = $parts[$parts.Count - 2] + "_" + $parts[$parts.Count - 1]
    }
    elseif ($parts.Count -eq 1) {
        $raw = [string]$parts[0]
    }
    else {
        $raw = "site"
    }
    $raw = [regex]::Replace($raw, "[^a-zA-Z0-9._-]", "_")
    return (Get-SafeFileToken -Value $raw -Fallback "site" -MaxLength 60)
}

# =============================================================================
# CSOM startup
# =============================================================================

function Enable-StrongTls {
    $names = [enum]::GetNames([System.Net.SecurityProtocolType])
    $protocols = [System.Net.SecurityProtocolType]::Tls12
    if ($names -contains "Tls13") { $protocols = $protocols -bor [System.Net.SecurityProtocolType]::Tls13 }
    if ($names -contains "Tls11") { $protocols = $protocols -bor [System.Net.SecurityProtocolType]::Tls11 }
    if ($names -contains "Tls") { $protocols = $protocols -bor [System.Net.SecurityProtocolType]::Tls }
    [System.Net.ServicePointManager]::SecurityProtocol = $protocols
    [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
}
function Resolve-CsomDirectory {
    $candidates = New-Object "System.Collections.Generic.List[string]"
    if (-not [string]::IsNullOrWhiteSpace($csomDirectory)) {
        $candidates.Add($csomDirectory.Trim())
    }
    else {
        $commonFiles = ${env:CommonProgramFiles}
        if ([string]::IsNullOrWhiteSpace($commonFiles)) { $commonFiles = "C:\Program Files\Common Files" }
        # Bundled 16.0 matches SharePoint 2019. The 15.0 folder remains as a fallback.
        $candidates.Add((Join-Path $script:ScriptRoot "GUI_Version\ISAPI_16"))
        $candidates.Add((Join-Path $commonFiles "Microsoft Shared\Web Server Extensions\16\ISAPI"))
        $candidates.Add((Join-Path $script:ScriptRoot "GUI_Version\ISAPI"))
        $candidates.Add((Join-Path $script:ScriptRoot "GUI_Version\ISAPI_15"))
        $candidates.Add((Join-Path $commonFiles "Microsoft Shared\Web Server Extensions\15\ISAPI"))
        $candidates.Add("\\TWDISHA102V\Shared\Insight Migration Document\ISAPI")
    }

    $checked = New-Object "System.Collections.Generic.List[string]"
    foreach ($dir in $candidates) {
        $checked.Add($dir)
        if (Test-CsomDirectory $dir) { return $dir }
    }

    $searched = [string]::Join("; ", $checked.ToArray())
    throw "Could not find Microsoft.SharePoint.Client.dll and Microsoft.SharePoint.Client.Runtime.dll. Set `$csomDirectory to the folder that contains both files. For SharePoint 2019, use GUI_Version\ISAPI_16 or the 16.0 files in 'C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\16\ISAPI'. Searched: $searched"
}

function Test-CsomDirectory {
    param([string]$Directory)
    if ([string]::IsNullOrWhiteSpace($Directory)) { return $false }
    try {
        $runtime = Join-Path $Directory "Microsoft.SharePoint.Client.Runtime.dll"
        $client = Join-Path $Directory "Microsoft.SharePoint.Client.dll"
        # File.Exists returns false for a missing path or an unreachable share.
        # Test-Path throws Access Denied on some UNC paths and would abort the search.
        return ([System.IO.File]::Exists($runtime) -and [System.IO.File]::Exists($client))
    }
    catch {
        return $false
    }
}


function Copy-UnblockedFile {
    param([string]$SourcePath, [string]$DestinationPath)

    $sourceItem = Get-Item -LiteralPath $SourcePath
    $shouldCopy = -not (Test-Path -LiteralPath $DestinationPath)
    if (-not $shouldCopy) {
        $destinationItem = Get-Item -LiteralPath $DestinationPath
        $shouldCopy = ($sourceItem.Length -ne $destinationItem.Length) -or ($sourceItem.LastWriteTimeUtc -gt $destinationItem.LastWriteTimeUtc.AddSeconds(2))
    }
    if ($shouldCopy) {
        # WriteAllBytes creates a new file and does not copy the Zone.Identifier stream.
        # Copy-Item would keep that stream, and Add-Type would fail with 0x80131515 again.
        try {
            $bytes = [System.IO.File]::ReadAllBytes($SourcePath)
            [System.IO.File]::WriteAllBytes($DestinationPath, $bytes)
        }
        catch {
            throw "Could not copy '$SourcePath' to '$DestinationPath'. Close other PowerShell sessions that have these assemblies loaded, then run the script again. $($_.Exception.Message)"
        }
    }
    try { Unblock-File -LiteralPath $DestinationPath -ErrorAction Stop } catch { }
}

function Import-SharePointClientAssemblies {
    if ($PSVersionTable.PSEdition -ne "Desktop") {
        throw "Run this script in Windows PowerShell 5.1. PowerShell 7 cannot load the .NET Framework SharePoint CSOM assemblies."
    }
    if ("Microsoft.SharePoint.Client.ClientContext" -as [type]) {
        $loadedVersion = [Microsoft.SharePoint.Client.ClientContext].Assembly.GetName().Version
        Write-Log "CSOM is already loaded in this PowerShell session: $loadedVersion. Open a new session to switch DLL folders."
        return
    }

    $sourceDir = Resolve-CsomDirectory
    $runtimeSource = Join-Path $sourceDir "Microsoft.SharePoint.Client.Runtime.dll"
    $clientSource = Join-Path $sourceDir "Microsoft.SharePoint.Client.dll"
    $loadDir = Join-Path $env:TEMP "SharePointCsomLoad"
    if (-not (Test-Path -LiteralPath $loadDir)) {
        New-Item -ItemType Directory -Path $loadDir -Force | Out-Null
    }

    $runtimeLocal = Join-Path $loadDir "Microsoft.SharePoint.Client.Runtime.dll"
    $clientLocal = Join-Path $loadDir "Microsoft.SharePoint.Client.dll"
    Copy-UnblockedFile -SourcePath $runtimeSource -DestinationPath $runtimeLocal
    Copy-UnblockedFile -SourcePath $clientSource -DestinationPath $clientLocal

    # Client.dll depends on Runtime.dll. Load Runtime first.
    try {
        [void][System.Reflection.Assembly]::LoadFrom($runtimeLocal)
        [void][System.Reflection.Assembly]::LoadFrom($clientLocal)
    }
    catch {
        throw "Failed to load the SharePoint client assemblies from '$loadDir'. If the message contains HRESULT 0x80131515, unblock the DLLs or run this script so it can rebuild the local copy. $($_.Exception.Message)"
    }

    if (-not ("Microsoft.SharePoint.Client.ClientContext" -as [type])) {
        throw "The CSOM files were loaded from '$loadDir', but Microsoft.SharePoint.Client.ClientContext is not available. The run will stop instead of reporting success."
    }

    $clientVersion = [Microsoft.SharePoint.Client.ClientContext].Assembly.GetName().Version
    Write-Log "Loaded CSOM $clientVersion from $sourceDir"
    if ($clientVersion.Major -lt 16) {
        Write-Log "The loaded client is CSOM 15.0. It can export a SharePoint 2019 document library, but previous versions will not include column values. Put the 16.0 DLLs in GUI_Version\ISAPI_16 or set `$csomDirectory. FileVersion.Size is a 32-bit value and is wrong above 2 GB." "WARNING"
    }
    else {
        Write-Log "CSOM 16 is loaded. Previous versions will include list-item column values."
    }
}

function New-SharePointContext {
    param([Parameter(Mandatory = $true)][string]$SiteUrl)

    $context = New-Object Microsoft.SharePoint.Client.ClientContext($SiteUrl)
    $context.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    $context.RequestTimeout = $requestTimeoutMs
    # A claims web application should use Windows auth instead of a forms login page.
    $context.add_ExecutingWebRequest({
        param($Sender, $EventArgs)
        $executor = $EventArgs.WebRequestExecutor
        if ($null -ne $executor -and $null -ne $executor.RequestHeaders) {
            $executor.RequestHeaders["X-FORMS_BASED_AUTH_ACCEPTED"] = "f"
        }
    })
    return $context
}

function Test-TransientSharePointError {
    param($ErrorRecord)
    $text = $ErrorRecord.Exception.ToString()
    if ($text -match "threshold|throttl|unauthorized|\(401\)|\(403\)|Access is denied|Access denied|\(404\)|does not exist") {
        return $false
    }
    if ($text -match "timeout|timed out|temporarily unavailable|server is busy|\(429\)|\(503\)|connection was aborted|connection was closed|forcibly closed|Unable to connect|could not be resolved|request was aborted|underlying connection was closed") {
        return $true
    }

    $inner = $ErrorRecord.Exception
    while ($null -ne $inner -and -not ($inner -is [System.Net.WebException])) {
        $inner = $inner.InnerException
    }
    if ($inner -is [System.Net.WebException]) {
        $status = $inner.Status.ToString()
        if ($status -match "Timeout|ConnectFailure|ConnectionClosed|ReceiveFailure|SendFailure|NameResolution|RequestCanceled|KeepAliveFailure|PipelineFailure") {
            return $true
        }
    }
    return $false
}

function Test-ThresholdError {
    param($ErrorRecord)
    return ($ErrorRecord.Exception.ToString() -match "threshold|SPQueryThrottled")
}

function Invoke-CsomRetry {
    param(
        [Parameter(Mandatory = $true)][scriptblock]$Action,
        [string]$Description = "SharePoint request",
        [int]$Retries = $maxRetries
    )

    if ($Retries -lt 1) { $Retries = 1 }
    for ($attempt = 1; $attempt -le $Retries; $attempt++) {
        try {
            & $Action
            return
        }
        catch {
            $canRetry = (Test-TransientSharePointError $_) -and ($attempt -lt $Retries)
            if (-not $canRetry) { throw }
            $delay = [Math]::Min(30, 2 * $attempt)
            Write-Log "$Description failed on attempt $attempt of $Retries. $($_.Exception.Message) Retrying in $delay seconds." "WARNING"
            Start-Sleep -Seconds $delay
        }
    }
}

# =============================================================================
# SharePoint reads
# =============================================================================

function Test-LibrarySelected {
    param([string]$Title)
    if ($null -eq $targetLibraryNames) { return $true }
    $names = @($targetLibraryNames | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    if ($names.Count -eq 0) { return $true }
    foreach ($name in $names) {
        if ([string]$name -eq $Title) { return $true }
    }
    return $false
}

function Get-ExportFieldNames {
    param($Library)
    $names = New-Object "System.Collections.Generic.List[string]"
    $seen = @{}
    foreach ($field in $Library.Fields) {
        $internalName = [string](Get-ClientProperty -Object $field -Name "InternalName")
        if ([string]::IsNullOrWhiteSpace($internalName)) { continue }
        $hidden = Get-ClientProperty -Object $field -Name "Hidden"
        if ($hidden -eq $true) { continue }
        # MetaInfo is a large property bag. It makes the CSV unusable.
        if ($internalName -eq "MetaInfo" -or $internalName.StartsWith("MetaInfo_")) { continue }
        if ($seen.ContainsKey($internalName)) { continue }
        $seen[$internalName] = $true
        $names.Add($internalName)
    }
    return ,$names
}

function Read-LibraryPage {
    param(
        $Context,
        $Library,
        $Position,
        [string]$FolderServerRelativeUrl
    )

    $pageSize = [int]$batchSize
    if ($pageSize -lt 1) { $pageSize = 500 }
    if ($pageSize -gt 5000) { $pageSize = 5000 }
    $bucket = @{ Items = $null; Position = $null }

    Invoke-CsomRetry -Description "Read items from '$($Library.Title)'" -Action {
        $query = New-Object Microsoft.SharePoint.Client.CamlQuery
        if (-not [string]::IsNullOrWhiteSpace($FolderServerRelativeUrl)) {
            # Default scope is this folder only. RecursiveAll is what trips the threshold.
            $query.FolderServerRelativeUrl = $FolderServerRelativeUrl
            $query.ViewXml = "<View><Query><OrderBy Override='TRUE'><FieldRef Name='ID' Ascending='TRUE' /></OrderBy></Query><RowLimit Paged='TRUE'>$pageSize</RowLimit></View>"
        }
        else {
            $query.ViewXml = "<View Scope='RecursiveAll'><Query><OrderBy Override='TRUE'><FieldRef Name='ID' Ascending='TRUE' /></OrderBy></Query><RowLimit Paged='TRUE'>$pageSize</RowLimit></View>"
        }
        $query.ListItemCollectionPosition = $Position

        # Bare Load is required. These assemblies cannot accept a string Include() expression.
        # A list item load returns FieldValues; File and Versions stay unloaded until requested.
        $page = $Library.GetItems($query)
        $Context.Load($page)
        $Context.ExecuteQuery()
        $bucket.Items = $page
        $bucket.Position = $page.ListItemCollectionPosition
    }
    return ,$bucket
}
function Test-ItemVersionHistory {
    if ($null -ne $script:SupportsItemVersions) { return [bool]$script:SupportsItemVersions }
    $property = [Microsoft.SharePoint.Client.ListItem].GetProperty("Versions")
    $script:SupportsItemVersions = $null -ne $property
    return [bool]$script:SupportsItemVersions
}

function Get-VersionNumber {
    param($Version)
    $value = Get-ClientProperty -Object $Version -Name "VersionId"
    if ($null -eq $value) { $value = Get-ClientProperty -Object $Version -Name "ID" }
    if ($null -eq $value -or $value -eq "") { return 0 }
    return [int]$value
}

function Get-SelectedVersions {
    param($VersionCollection, [string]$CurrentLabel)
    $history = New-Object "System.Collections.Generic.List[object]"
    if ($null -eq $VersionCollection) { return ,$history }
    foreach ($version in $VersionCollection) {
        $isCurrent = $false
        try { $isCurrent = [bool](Get-ClientProperty -Object $version -Name "IsCurrentVersion") } catch { $isCurrent = $false }
        if ($isCurrent) { continue }
        $label = [string](Get-ClientProperty -Object $version -Name "VersionLabel")
        if (-not [string]::IsNullOrWhiteSpace($CurrentLabel) -and $label -eq $CurrentLabel) { continue }
        $history.Add($version)
    }
    if ($history.Count -eq 0) { return ,$history }

    $ordered = @($history.ToArray() | Sort-Object { Get-VersionNumber $_ })
    $keep = $ordered.Count
    if ($VersionsLimit -gt 0 -and $keep -gt $VersionsLimit) { $keep = $VersionsLimit }
    $start = $ordered.Count - $keep
    $chosen = New-Object "System.Collections.Generic.List[object]"
    for ($index = $start; $index -lt $ordered.Count; $index++) {
        $chosen.Add($ordered[$index])
    }
    return ,$chosen
}

function Import-FileVersionChunk {
    param(
        $Context,
        $FileItems,
        $ReadyIds,
        [int]$Retries
    )

    $items = @($FileItems)
    if ($items.Count -eq 0) { return }
    $useItemVersions = Test-ItemVersionHistory

    try {
        Invoke-CsomRetry -Description "Load version history for $($items.Count) file(s)" -Retries $Retries -Action {
            foreach ($fileItem in $items) {
                if ($useItemVersions) { $Context.Load($fileItem.Versions) }
                else { $Context.Load($fileItem.File.Versions) }
            }
            $Context.ExecuteQuery()
        }

        $selectedById = @{}
        $authors = New-Object "System.Collections.Generic.List[object]"
        foreach ($fileItem in $items) {
            $collection = $null
            if ($useItemVersions) { $collection = $fileItem.Versions }
            else { $collection = $fileItem.File.Versions }
            $currentLabel = Get-ItemFieldText -Item $fileItem -FieldName "_UIVersionString"
            $selected = Get-SelectedVersions -VersionCollection $collection -CurrentLabel $currentLabel
            $selectedById[[string]$fileItem.Id] = $selected
            foreach ($version in $selected) { $authors.Add($version) }
        }

        if ($authors.Count -gt 0) {
            try {
                Invoke-CsomRetry -Description "Load version authors" -Retries 1 -Action {
                    foreach ($version in $authors) {
                        $Context.Load($version.CreatedBy)
                        # ListItemVersion.FileVersion carries the check-in comment and the version URL.
                        # FileVersion objects from CSOM 15 do not have this navigation property.
                        $fileVersionProperty = $version.GetType().GetProperty("FileVersion")
                        if ($null -ne $fileVersionProperty) { $Context.Load($version.FileVersion) }
                    }
                    $Context.ExecuteQuery()
                }
            }
            catch {
                Write-Log "Version author names were not loaded for this chunk: $($_.Exception.Message)" "WARNING"
            }
        }

        foreach ($fileItem in $items) {
            $key = [string]$fileItem.Id
            $fileItem.Tag = $selectedById[$key]
            $ReadyIds[$key] = $true
        }
    }
    catch {
        if ($items.Count -le 1) {
            Write-Log "Skipped version history for item $($items[0].Id): $($_.Exception.Message)" "WARNING"
            return
        }
        if ($_.Exception.ToString() -match "\(401\)|\(403\)|unauthorized|Access is denied") { throw }
        $middle = [int][Math]::Floor($items.Count / 2)
        $left = @($items[0..($middle - 1)])
        $right = @($items[$middle..($items.Count - 1)])
        Import-FileVersionChunk -Context $Context -FileItems $left -ReadyIds $ReadyIds -Retries 1
        Import-FileVersionChunk -Context $Context -FileItems $right -ReadyIds $ReadyIds -Retries 1
    }
}


function Add-CurrentRow {
    param($Writer, $Item, [string]$SiteUrl, [string]$LibraryTitle, $FieldNames, [string]$ExportedAt)

    $fileType = "Item"
    try { $fileType = $Item.FileSystemObjectType.ToString() } catch { $fileType = "Item" }
    $rowType = "Current"
    if ($fileType -eq "Folder") { $rowType = "Folder" }
    elseif ($fileType -ne "File") { $rowType = $fileType }

    $cells = New-Object "System.Collections.Generic.List[string]"
    $cells.Add($ExportedAt)
    $cells.Add($SiteUrl)
    $cells.Add($LibraryTitle)
    $cells.Add([string]$Item.Id)
    $cells.Add($rowType)
    $cells.Add((Get-ItemFieldText -Item $Item -FieldName "_UIVersionString"))
    $cells.Add((Get-ItemFieldText -Item $Item -FieldName "_UIVersion"))
    $cells.Add((Get-ItemFieldText -Item $Item -FieldName "Modified"))
    $cells.Add((Get-ItemFieldText -Item $Item -FieldName "Editor"))
    $cells.Add((Get-ItemFieldText -Item $Item -FieldName "File_x0020_Size"))
    $cells.Add("")
    $cells.Add((Get-ItemFieldText -Item $Item -FieldName "FileRef"))
    foreach ($fieldName in $FieldNames) {
        $cells.Add((Get-ItemFieldText -Item $Item -FieldName $fieldName))
    }
    Write-CsvRow -Writer $Writer -Cells $cells
}
function Get-VersionFieldText {
    param($Version, [string]$FieldName)
    if ($null -eq $Version) { return "" }
    $property = $Version.GetType().GetProperty("FieldValues")
    if ($null -eq $property) { return "" }
    try {
        $values = $property.GetValue($Version, $null)
        if ($null -eq $values -or -not $values.ContainsKey($FieldName)) { return "" }
        return (ConvertTo-FieldText $values[$FieldName])
    }
    catch {
        return ""
    }
}

function Get-NestedFileVersionProperty {
    param($Version, [string]$Name)
    if ($null -eq $Version) { return $null }
    if ($null -eq $Version.GetType().GetProperty("FileVersion")) { return $null }
    try {
        if (-not $Version.IsObjectPropertyInstantiated("FileVersion")) { return $null }
        $fileVersion = $Version.FileVersion
        if ($null -eq $fileVersion) { return $null }
        if (-not $fileVersion.IsPropertyAvailable($Name)) { return $null }
        return (Get-ClientProperty -Object $fileVersion -Name $Name)
    }
    catch {
        return $null
    }
}

function Add-HistoryRow {
    param($Writer, $Item, $Version, [string]$SiteUrl, [string]$LibraryTitle, [int]$FieldCount, [string]$ExportedAt, $FieldNames)

    $sizeText = Get-VersionFieldText -Version $Version -FieldName "File_x0020_Size"
    if ([string]::IsNullOrWhiteSpace($sizeText)) {
        $rawSize = Get-ClientProperty -Object $Version -Name "Size"
        if ($null -eq $rawSize) { $rawSize = Get-NestedFileVersionProperty -Version $Version -Name "Size" }
        if ($null -ne $rawSize -and $rawSize -ne "") {
            $signed = [int]$rawSize
            if ($signed -lt 0) {
                $sizeText = [string]([uint32]$signed)
                if (-not $script:ReportedVersionSizeLimit) {
                    $script:ReportedVersionSizeLimit = $true
                    Write-Log "A previous version reported a negative size. This CSOM build stores FileVersion.Size as a 32-bit integer, so a version above 2 GB is unreliable and a version above 4 GB cannot be recovered. Current-item size is not affected." "WARNING"
                }
            }
            else {
                $sizeText = [string]$signed
            }
        }
    }

    $label = [string](Get-ClientProperty -Object $Version -Name "VersionLabel")
    $versionId = Get-VersionNumber -Version $Version
    $comment = Get-VersionFieldText -Version $Version -FieldName "_CheckinComment"
    if ([string]::IsNullOrWhiteSpace($comment)) {
        $directComment = Get-ClientProperty -Object $Version -Name "CheckInComment"
        if ($null -ne $directComment) { $comment = [string]$directComment }
    }
    if ([string]::IsNullOrWhiteSpace($comment)) {
        $nestedComment = Get-NestedFileVersionProperty -Version $Version -Name "CheckInComment"
        if ($null -ne $nestedComment) { $comment = [string]$nestedComment }
    }

    $url = Get-NestedFileVersionProperty -Version $Version -Name "Url"
    if ($null -eq $url -or [string]::IsNullOrWhiteSpace([string]$url)) {
        $directUrl = Get-ClientProperty -Object $Version -Name "Url"
        if ($null -ne $directUrl) { $url = [string]$directUrl }
    }
    if ($null -eq $url -or [string]::IsNullOrWhiteSpace([string]$url)) {
        $url = Get-VersionFieldText -Version $Version -FieldName "FileRef"
    }

    $createdBy = $null
    try { $createdBy = $Version.CreatedBy } catch { $createdBy = $null }

    $cells = New-Object "System.Collections.Generic.List[string]"
    $cells.Add($ExportedAt)
    $cells.Add($SiteUrl)
    $cells.Add($LibraryTitle)
    $cells.Add([string]$Item.Id)
    $cells.Add("History")
    $cells.Add($label)
    $cells.Add([string]$versionId)
    $cells.Add((ConvertTo-InvariantTimestamp (Get-ClientProperty -Object $Version -Name "Created")))
    $cells.Add((Get-UserText -User $createdBy))
    $cells.Add([string]$sizeText)
    $cells.Add([string]$comment)
    $cells.Add([string]$url)
    foreach ($fieldName in $FieldNames) {
        $cells.Add((Get-VersionFieldText -Version $Version -FieldName $fieldName))
    }
    Write-CsvRow -Writer $Writer -Cells $cells
}


function Write-ItemPage {
    param($Writer, $Context, $Items, [string]$SiteUrl, [string]$LibraryTitle, $FieldNames, [bool]$LoadVersions)

    $itemCount = 0
    $rowCount = 0
    $fileItems = New-Object "System.Collections.Generic.List[object]"
    foreach ($item in $Items) {
        $kind = ""
        try { $kind = $item.FileSystemObjectType.ToString() } catch { $kind = "" }
        if ($kind -eq "File") { $fileItems.Add($item) }
    }

    $readyIds = @{}
    if ($LoadVersions -and $fileItems.Count -gt 0) {
        $chunkSize = [int]$versionBatchSize
        if ($chunkSize -lt 1) { $chunkSize = 1 }
        for ($offset = 0; $offset -lt $fileItems.Count; $offset += $chunkSize) {
            $take = [Math]::Min($chunkSize, $fileItems.Count - $offset)
            $chunk = $fileItems.GetRange($offset, $take)
            Import-FileVersionChunk -Context $Context -FileItems $chunk -ReadyIds $readyIds -Retries $maxRetries
        }
    }

    $exportedAt = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    foreach ($item in $Items) {
        $itemCount++
        Add-CurrentRow -Writer $Writer -Item $item -SiteUrl $SiteUrl -LibraryTitle $LibraryTitle -FieldNames $FieldNames -ExportedAt $exportedAt
        $rowCount++

        $itemKey = [string]$item.Id
        if (-not $LoadVersions -or -not $readyIds.ContainsKey($itemKey)) { continue }
        $history = $item.Tag
        if ($null -eq $history) { continue }
        foreach ($version in $history) {
            Add-HistoryRow -Writer $Writer -Item $item -Version $version -SiteUrl $SiteUrl -LibraryTitle $LibraryTitle -FieldNames $FieldNames -ExportedAt $exportedAt
            $rowCount++
        }
    }

    return (New-Object psobject -Property @{ ItemCount = $itemCount; RowCount = $rowCount })
}

function Export-FolderPages {
    param($Context, $Library, $Writer, [string]$SiteUrl, $FieldNames, [bool]$LoadVersions, [string]$FolderUrl, $Visited, $Totals)

    if ([string]::IsNullOrWhiteSpace($FolderUrl)) { return }
    if ($Visited.ContainsKey($FolderUrl)) { return }
    $Visited[$FolderUrl] = $true

    $position = $null
    $childFolders = New-Object "System.Collections.Generic.List[string]"
    do {
        $packet = Read-LibraryPage -Context $Context -Library $Library -Position $position -FolderServerRelativeUrl $FolderUrl
        $page = $packet.Items
        $position = $packet.Position
        if ($null -eq $page -or $page.Count -eq 0) { break }

        foreach ($item in $page) {
            $kind = ""
            try { $kind = $item.FileSystemObjectType.ToString() } catch { $kind = "" }
            if ($kind -ne "Folder") { continue }
            $childUrl = Get-ItemFieldText -Item $item -FieldName "FileRef"
            if (-not [string]::IsNullOrWhiteSpace($childUrl)) { $childFolders.Add($childUrl) }
        }

        $counts = Write-ItemPage -Writer $Writer -Context $Context -Items $page -SiteUrl $SiteUrl -LibraryTitle $Library.Title -FieldNames $FieldNames -LoadVersions $LoadVersions
        $Totals.Items += $counts.ItemCount
        $Totals.Rows += $counts.RowCount
        Write-Log ("'{0}': folder '{1}' returned {2} item(s); {3} item(s) so far." -f $Library.Title, $FolderUrl, $page.Count, $Totals.Items)
        $Writer.Flush()
    } while ($null -ne $position)

    foreach ($childUrl in $childFolders) {
        Export-FolderPages -Context $Context -Library $Library -Writer $Writer -SiteUrl $SiteUrl -FieldNames $FieldNames -LoadVersions $LoadVersions -FolderUrl $childUrl -Visited $Visited -Totals $Totals
    }
}

function Export-DocumentLibrary {
    param($Context, $Library, [string]$SiteUrl)

    $fieldNames = Get-ExportFieldNames -Library $Library
    $versioning = Get-ClientProperty -Object $Library -Name "EnableVersioning"
    $loadVersions = $false
    if ($IncludeVersions) {
        if ($versioning -eq $false) {
            Write-Log "Versioning is disabled on '$($Library.Title)'. Only current rows will be exported." "WARNING"
        }
        else {
            $loadVersions = $true
            if ($null -eq $versioning) {
                Write-Log "Could not read EnableVersioning for '$($Library.Title)'. Version history will still be requested." "WARNING"
            }
        }
    }

    $visibility = Get-ClientProperty -Object $Library -Name "DraftVersionVisibility"
    if ($loadVersions -and $null -ne $visibility -and $visibility.ToString() -ne "Reader") {
        Write-Log "Draft items in '$($Library.Title)' are visible to '$visibility' rather than every reader. This account may not receive minor versions." "WARNING"
    }

    $siteFolder = Join-Path $outputFolder (Get-SiteFolderName $SiteUrl)
    if (-not (Test-Path -LiteralPath $siteFolder)) {
        New-Item -ItemType Directory -Path $siteFolder -Force | Out-Null
    }

    $siteToken = Get-SafeFileToken -Value (($SiteUrl.TrimEnd("/") -split "/")[-1]) -Fallback "site"
    $libraryToken = Get-SafeFileToken -Value ([string](Get-ClientProperty -Object $Library -Name "Title")) -Fallback ("Library_" + $Library.Id)
    $csvPath = Join-Path $siteFolder ("Report_{0}_{1}_{2}.csv" -f $siteToken, $libraryToken, $script:RunStamp)

    $fixedColumns = @(
        "ExportTime", "SiteUrl", "LibraryTitle", "ItemId", "RowType",
        "VersionLabel", "VersionId", "VersionCreated", "VersionCreatedBy",
        "VersionSizeBytes", "CheckInComment", "VersionUrl"
    )
    $header = New-Object "System.Collections.Generic.List[string]"
    $usedNames = @{}
    foreach ($column in $fixedColumns) {
        $header.Add($column)
        $usedNames[$column] = $true
    }
    foreach ($fieldName in $fieldNames) {
        $columnName = [string]$fieldName
        if ($usedNames.ContainsKey($columnName)) { $columnName = "Field_" + $columnName }
        $usedNames[$columnName] = $true
        $header.Add($columnName)
    }

    $utf8Bom = New-Object System.Text.UTF8Encoding $true
    $writer = $null
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $totals = @{ Items = 0; Rows = 0 }
    try {
        $writer = New-Object System.IO.StreamWriter($csvPath, $false, $utf8Bom)
        Write-CsvRow -Writer $writer -Cells $header

        $itemCountText = "unknown"
        $reportedCount = Get-ClientProperty -Object $Library -Name "ItemCount"
        if ($null -ne $reportedCount) { $itemCountText = [string]$reportedCount }
        $versionNote = "off"
        if ($loadVersions) {
            if ($VersionsLimit -gt 0) { $versionNote = "on, keeping $VersionsLimit previous version(s) per file" }
            else { $versionNote = "on, keeping every previous version" }
        }
        Write-Log ("Library '{0}': about {1} item(s), {2} column(s), version history {3}." -f $Library.Title, $itemCountText, $fieldNames.Count, $versionNote)

        $useFolders = $false
        $position = $null
        $sawPage = $false
        while (-not $useFolders) {
            try {
                $packet = Read-LibraryPage -Context $Context -Library $Library -Position $position -FolderServerRelativeUrl ""
            }
            catch {
                if (-not $sawPage -and (Test-ThresholdError $_)) {
                    Write-Log "SharePoint rejected a recursive read of '$($Library.Title)' because of the list view threshold. Switching to one folder at a time." "WARNING"
                    $useFolders = $true
                    break
                }
                if (Test-ThresholdError $_) {
                    throw "The list view threshold stopped '$($Library.Title)' after $($totals.Items) item(s) were written. Lower `$batchSize, or ask a farm administrator about this library. $($_.Exception.Message)"
                }
                throw
            }

            $sawPage = $true
            $page = $packet.Items
            $position = $packet.Position
            if ($null -eq $page -or $page.Count -eq 0) { break }
            $counts = Write-ItemPage -Writer $writer -Context $Context -Items $page -SiteUrl $SiteUrl -LibraryTitle $Library.Title -FieldNames $fieldNames -LoadVersions $loadVersions
            $totals.Items += $counts.ItemCount
            $totals.Rows += $counts.RowCount
            Write-Log ("'{0}': read {1} item(s) in this page ({2} item(s) so far)." -f $Library.Title, $page.Count, $totals.Items)
            $writer.Flush()
            if ($null -eq $position) { break }
        }

        if ($useFolders) {
            try {
                Invoke-CsomRetry -Description "Read the root folder of '$($Library.Title)'" -Action {
                    $Context.Load($Library.RootFolder)
                    $Context.ExecuteQuery()
                }
                $rootUrl = [string]$Library.RootFolder.ServerRelativeUrl
                if ([string]::IsNullOrWhiteSpace($rootUrl)) {
                    throw "The list view threshold blocked '$($Library.Title)', and its root folder URL was empty."
                }
                $visited = @{}
                Export-FolderPages -Context $Context -Library $Library -Writer $writer -SiteUrl $SiteUrl -FieldNames $fieldNames -LoadVersions $loadVersions -FolderUrl $rootUrl -Visited $visited -Totals $totals
            }
            catch {
                if (Test-ThresholdError $_) {
                    throw "Folder-by-folder read still hit the list view threshold in '$($Library.Title)'. One folder contains more than 5,000 items. Split that folder or ask a farm administrator to raise the threshold for this run. $($_.Exception.Message)"
                }
                throw
            }
        }
    }
    finally {
        if ($null -ne $writer) {
            $writer.Flush()
            $writer.Dispose()
        }
        $timer.Stop()
    }

    $minutes = [Math]::Round($timer.Elapsed.TotalMinutes, 2)
    Write-Log ("Exported '{0}': {1} item(s), {2} CSV row(s), {3} minute(s). File: {4}" -f $Library.Title, $totals.Items, $totals.Rows, $minutes, $csvPath) "SUCCESS"
}

function Export-Site {
    param([Parameter(Mandatory = $true)][string]$SiteUrl)

    Write-Log "Connecting to $SiteUrl"
    $context = $null
    try {
        $context = New-SharePointContext -SiteUrl $SiteUrl
        Invoke-CsomRetry -Description "Connect to $SiteUrl" -Action {
            $context.Load($context.Web)
            $context.Web.Retrieve("Title", "ServerRelativeUrl")
            $lists = $context.Web.Lists
            $context.Load($lists)
            # Keep this payload small. A bare list load would also download SchemaXml for every list.
            $lists.RetrieveItems().Retrieve(
                "Title",
                "Id",
                "Hidden",
                "BaseTemplate",
                "ItemCount",
                "EnableVersioning",
                "DraftVersionVisibility"
            )
            $context.ExecuteQuery()
        }

        $serverVersion = $context.ServerLibraryVersion
        $clientVersion = [Microsoft.SharePoint.Client.ClientContext].Assembly.GetName().Version
        $webTitle = [string](Get-ClientProperty -Object $context.Web -Name "Title")
        Write-Log ("Connected to '{0}'. Server library version {1}. CSOM client {2}." -f $webTitle, $serverVersion, $clientVersion)
        if ($null -ne $serverVersion -and $serverVersion.Major -ge 16 -and $clientVersion.Major -lt 16) {
            Write-Log "This web is SharePoint 2016 or 2019, but the script loaded CSOM 15. Document-library export still works. Use GUI_Version\ISAPI_16 for previous-version column values." "WARNING"
        }

        $documentLibraries = @($context.Web.Lists | Where-Object {
            (Get-ClientProperty -Object $_ -Name "BaseTemplate") -eq 101 -and
            (Get-ClientProperty -Object $_ -Name "Hidden") -ne $true
        })
        $selected = @($documentLibraries | Where-Object { Test-LibrarySelected -Title ([string](Get-ClientProperty -Object $_ -Name "Title")) })
        Write-Log ("Document libraries selected: {0} of {1}." -f $selected.Count, $documentLibraries.Count)
        if ($selected.Count -eq 0) {
            Write-Log "No document library matched the filter on $SiteUrl. Check `$targetLibraryNames." "WARNING"
            return
        }

        foreach ($library in $selected) {
            $libraryTitle = [string](Get-ClientProperty -Object $library -Name "Title")
            try {
                Invoke-CsomRetry -Description "Read columns for '$libraryTitle'" -Action {
                    $context.Load($library.Fields)
                    $library.Fields.RetrieveItems().Retrieve("InternalName", "Hidden", "Title", "ReadOnlyField")
                    $context.ExecuteQuery()
                }
                Export-DocumentLibrary -Context $context -Library $library -SiteUrl $SiteUrl
                $script:SuccessCount++
            }
            catch {
                $script:FailureCount++
                Write-Log "Library '$libraryTitle' failed: $($_.Exception.Message)" "ERROR"
            }
        }
    }
    finally {
        if ($null -ne $context) { $context.Dispose() }
    }
}

function Start-DocumentLibraryExport {
    $ErrorActionPreference = "Stop"
    $script:FailureCount = 0
    $script:SuccessCount = 0
    $script:ReportedVersionSizeLimit = $false
    $script:SupportsItemVersions = $null

    try {
        if ($batchSize -lt 1 -or $batchSize -gt 5000) {
            throw "`$batchSize must be from 1 through 5000 so a single page stays under the SharePoint list view threshold."
        }
        Enable-StrongTls
        Initialize-RunLog
        Write-Log "Export started. PowerShell $($PSVersionTable.PSVersion). User $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)."
        Import-SharePointClientAssemblies

        $urls = @($siteUrls | ForEach-Object { if ($null -ne $_) { $_.ToString().Trim() } } | Where-Object { $_ })
        if ($urls.Count -eq 0) {
            throw "No site URLs are configured. Set `$siteUrls at the top of the script."
        }

        foreach ($siteUrl in $urls) {
            if ($siteUrl -notmatch "^https?://") {
                $script:FailureCount++
                Write-Log "Skipped invalid site URL '$siteUrl'. A URL must start with http:// or https://." "ERROR"
                continue
            }
            try {
                Export-Site -SiteUrl $siteUrl
            }
            catch {
                $script:FailureCount++
                Write-Log "Site '$siteUrl' failed: $($_.Exception.Message)" "ERROR"
            }
        }

        if ($script:FailureCount -gt 0) {
            Write-Log "Run finished with $($script:SuccessCount) library export(s) and $($script:FailureCount) failure(s). See $($script:LogPath)." "ERROR"
        }
        else {
            Write-Log "Run finished. All $($script:SuccessCount) library export(s) completed." "SUCCESS"
        }
    }
    catch {
        $script:FailureCount++
        Write-Log $_.Exception.Message "ERROR"
        Write-Log "Run stopped during setup. Success is not reported for this run." "ERROR"
    }
    finally {
        Close-RunLog
    }

    # Task Scheduler can see the failure. ISE stays open.
    if ($script:FailureCount -gt 0 -and $Host.Name -ne "Windows PowerShell ISE Host") {
        exit 1
    }
}

$isDotSourced = $MyInvocation.InvocationName -eq "."
if (-not $isDotSourced) {
    Start-DocumentLibraryExport
}
