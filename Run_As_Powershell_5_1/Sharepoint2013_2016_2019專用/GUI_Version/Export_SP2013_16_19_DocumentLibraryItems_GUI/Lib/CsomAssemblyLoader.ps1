# Lib/CsomAssemblyLoader.ps1
# SharePoint CSOM 載入器。UI 行程會執行這份文字；匯出與驗證 Runspace 也會各自再執行一次。
# 不要引用 WPF 控制項。同一個 AppDomain 載入失敗後不能重試，所以必須先處理 Zone.Identifier。

# 載入 SharePoint CSOM。DLL 若來自網際網路或 ZIP，會帶 Zone.Identifier。
# Windows PowerShell 5.1 / .NET Framework 會因此擲回 HRESULT 0x80131515，
# 而且同一個 AppDomain 在 Add-Type 失敗後不能再重試該組件，所以必須先解除封鎖。
# UNC、網路磁碟，或無法解除封鎖時，改以不含封鎖標記的位元組複製到本機快取再載入。
function Test-NetworkAssemblyPath([string]$FullPath) {
    if ([string]::IsNullOrWhiteSpace($FullPath)) { return $false }
    if ($FullPath.StartsWith('\\')) { return $true }
    try {
        $root = [System.IO.Path]::GetPathRoot($FullPath)
        if ([string]::IsNullOrWhiteSpace($root)) { return $false }
        $drive = New-Object System.IO.DriveInfo($root)
        return ($drive.DriveType -eq [System.IO.DriveType]::Network)
    } catch {
        return $false
    }
}
function Test-AssemblyZoneIdentifier([string]$LiteralPath) {
    try {
        $content = @(Get-Content -LiteralPath $LiteralPath -Stream Zone.Identifier -ErrorAction Stop)
        return ($content.Count -gt 0)
    } catch {
        return $false
    }
}
function Clear-CsomDirectoryZone([string]$DirectoryPath) {
    $removed = New-Object System.Collections.Generic.List[string]
    $blocked = New-Object System.Collections.Generic.List[string]
    $dlls = @(Get-ChildItem -LiteralPath $DirectoryPath -Filter *.dll -File -ErrorAction SilentlyContinue)
    foreach ($dll in $dlls) {
        if (-not (Test-AssemblyZoneIdentifier $dll.FullName)) { continue }
        try { Unblock-File -LiteralPath $dll.FullName -ErrorAction Stop } catch { }
        if (Test-AssemblyZoneIdentifier $dll.FullName) {
            try { Remove-Item -LiteralPath $dll.FullName -Stream Zone.Identifier -ErrorAction Stop } catch { }
        }
        if (Test-AssemblyZoneIdentifier $dll.FullName) { [void]$blocked.Add($dll.Name) }
        else { [void]$removed.Add($dll.Name) }
    }
    return [pscustomobject]@{ Removed = $removed; Blocked = $blocked }
}
function New-CsomCacheDirectory([string]$HashName) {
    $roots = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) { [void]$roots.Add((Join-Path $env:LOCALAPPDATA 'SharePointCsomCache')) }
    if (-not [string]::IsNullOrWhiteSpace($env:TEMP)) { [void]$roots.Add((Join-Path $env:TEMP 'SharePointCsomCache')) }
    $errors = New-Object System.Collections.Generic.List[string]
    foreach ($root in $roots) {
        $cacheDir = Join-Path $root $HashName
        try {
            if (-not (Test-Path -LiteralPath $cacheDir)) {
                New-Item -ItemType Directory -Path $cacheDir -Force -ErrorAction Stop | Out-Null
            }
            $probe = Join-Path $cacheDir '.write-probe'
            [System.IO.File]::WriteAllText($probe, 'ok')
            Remove-Item -LiteralPath $probe -Force -ErrorAction SilentlyContinue
            return $cacheDir
        } catch {
            [void]$errors.Add($_.Exception.Message)
        }
    }
    throw ("無法建立本機 DLL 快取目錄。{0}" -f ($errors -join ' '))
}
function Copy-CsomDirectoryToLocalCache([string]$SourceFile) {
    $folder = [System.IO.Path]::GetDirectoryName($SourceFile)
    $dlls = @(Get-ChildItem -LiteralPath $folder -Filter *.dll -File | Sort-Object Name)
    if ($dlls.Count -eq 0) { throw "資料夾內沒有 DLL：$folder" }
    $signature = New-Object System.Text.StringBuilder
    [void]$signature.AppendLine($folder.ToLowerInvariant())
    foreach ($dll in $dlls) {
        [void]$signature.AppendLine(('{0}|{1}|{2}' -f $dll.Name.ToLowerInvariant(), $dll.Length, $dll.LastWriteTimeUtc.Ticks))
    }
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($signature.ToString()))
        $hash = ([System.BitConverter]::ToString($hashBytes)).Replace('-', '').Substring(0, 16).ToLowerInvariant()
    } finally {
        $sha.Dispose()
    }
    $cacheDir = New-CsomCacheDirectory $hash
    foreach ($dll in $dlls) {
        $dest = Join-Path $cacheDir $dll.Name
        $needsCopy = -not (Test-Path -LiteralPath $dest)
        if (-not $needsCopy) {
            $existing = Get-Item -LiteralPath $dest
            if ($existing.Length -ne $dll.Length) { $needsCopy = $true }
        }
        if ($needsCopy) {
            [System.IO.File]::WriteAllBytes($dest, [System.IO.File]::ReadAllBytes($dll.FullName))
        }
        try { Unblock-File -LiteralPath $dest -ErrorAction SilentlyContinue } catch { }
        if (Test-AssemblyZoneIdentifier $dest) {
            try { Remove-Item -LiteralPath $dest -Stream Zone.Identifier -ErrorAction Stop } catch { }
        }
        if (Test-AssemblyZoneIdentifier $dest) {
            throw "本機快取仍被標示為網路來源，無法安全載入：$dest"
        }
    }
    return (Join-Path $cacheDir ([System.IO.Path]::GetFileName($SourceFile)))
}
function Test-RemoteAssemblyLoadError($ErrorRecord) {
    $ex = $null
    if ($ErrorRecord -and $ErrorRecord.Exception) { $ex = $ErrorRecord.Exception }
    while ($null -ne $ex) {
        $text = [string]$ex.Message
        if ($text -match '80131515|loadFromRemoteSources|network location') { return $true }
        $ex = $ex.InnerException
    }
    return $false
}
function Add-TrustedCsomAssembly([string]$Path, [string]$LogCommand) {
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { throw "找不到 DLL：$Path" }
    $full = [System.IO.Path]::GetFullPath($Path)
    $assemblyName = [System.IO.Path]::GetFileNameWithoutExtension($full)
    foreach ($asm in [AppDomain]::CurrentDomain.GetAssemblies()) {
        try {
            if ($asm.GetName().Name -eq $assemblyName) {
                if ($LogCommand) { & $LogCommand ("組件已載入，略過：{0}（{1}）" -f $assemblyName, $asm.GetName().Version) 'INFO' }
                return
            }
        } catch { }
    }
    $folder = [System.IO.Path]::GetDirectoryName($full)
    $zoneState = Clear-CsomDirectoryZone $folder
    if ($zoneState.Removed.Count -gt 0 -and $LogCommand) {
        & $LogCommand ("已解除 DLL 的網際網路封鎖標記，以避免 0x80131515：{0}" -f $folder) 'INFO'
    }
    $loadPath = $full
    $stillRemote = (Test-NetworkAssemblyPath $full) -or ($zoneState.Blocked.Count -gt 0) -or (Test-AssemblyZoneIdentifier $full)
    if ($zoneState.Blocked.Count -gt 0 -and $LogCommand) {
        & $LogCommand ("以下 DLL 無法解除網路封鎖，將改走本機快取：{0}" -f ($zoneState.Blocked -join ", ")) "WARNING"
    }
    if ($stillRemote) {
        $loadPath = Copy-CsomDirectoryToLocalCache $full
        if ($LogCommand) { & $LogCommand ("DLL 位於網路路徑或無法解除封鎖，已改從本機快取載入：{0}" -f $loadPath) 'INFO' }
    }
    try {
        Add-Type -Path $loadPath -ErrorAction Stop
    } catch {
        if (Test-RemoteAssemblyLoadError $_) {
            throw ("無法載入 SharePoint DLL（HRESULT 0x80131515）。.NET Framework 拒絕載入被標示為網路來源的組件。請將 DLL 複製到本機磁碟，或確認可以解除檔案封鎖。路徑：{0}。{1}" -f $loadPath, $_.Exception.Message)
        }
        throw
    }
    $fileVersion = ''
    try { $fileVersion = [string]([System.Diagnostics.FileVersionInfo]::GetVersionInfo($loadPath).FileVersion) } catch { $fileVersion = '' }
    if ($LogCommand) {
        if ($fileVersion) { & $LogCommand ("已載入：{0}（檔案版本 {1}）" -f $loadPath, $fileVersion) 'INFO' }
        else { & $LogCommand ("已載入：{0}" -f $loadPath) 'INFO' }
    }
}
function Assert-MatchingCsomVersion([string]$RuntimePath, [string]$ClientPath, [string]$LogCommand) {
    $runtimeInfo = $null
    $clientInfo = $null
    try { $runtimeInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($RuntimePath) } catch { return }
    try { $clientInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($ClientPath) } catch { return }
    if ($runtimeInfo.FileMajorPart -le 0 -or $clientInfo.FileMajorPart -le 0) { return }
    if ($runtimeInfo.FileMajorPart -ne $clientInfo.FileMajorPart) {
        throw ("CSOM DLL 主版本不一致：Runtime {0}，Client {1}。請改用同一套 ISAPI（例如全部使用 ISAPI_16）。" -f $runtimeInfo.FileVersion, $clientInfo.FileVersion)
    }
    if ($runtimeInfo.FileVersion -ne $clientInfo.FileVersion -and $LogCommand) {
        & $LogCommand ("CSOM 檔案版本不同：Runtime {0}，Client {1}。建議使用同一套 ISAPI。" -f $runtimeInfo.FileVersion, $clientInfo.FileVersion) 'WARNING'
    }
}
