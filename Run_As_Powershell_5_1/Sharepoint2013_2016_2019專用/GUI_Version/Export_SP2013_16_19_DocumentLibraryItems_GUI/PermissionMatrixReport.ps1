#Requires -Version 5.1
# Sharegate-style Permissions matrix report for SharePoint 2013/2016/2019 CSOM.
# Dot-sourced by Export_SP2013_DocumentLibraryItems_GUI.ps1 inside the background runspace.

function ConvertTo-ExcelColumn([int]$Index) {
    if ($Index -le 0) { throw '欄位索引必須大於 0。' }
    $n = [int]$Index
    $chars = ''
    while ($n -gt 0) {
        $remainder = [int]($n % 26)
        if ($remainder -eq 0) { $remainder = 26 }
        $chars = [char](64 + $remainder) + $chars
        $n = [int](($n - $remainder) / 26)
    }
    return $chars
}

function Escape-ExcelText([string]$Text) {
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return [System.Security.SecurityElement]::Escape($Text)
}

function New-MatrixWorkbook([string]$Path, [string[]]$Headers) {
    $dir = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($dir) -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir | Out-Null
    }
    $tempSheet = [System.IO.Path]::GetTempFileName()
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $writer = New-Object System.IO.StreamWriter($tempSheet, $false, $utf8, 65536)
    $writer.NewLine = "`n"
    $writer.WriteLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    $writer.WriteLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    $writer.WriteLine('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
    $writer.Write('<cols>')
    for ($i = 1; $i -le $Headers.Count; $i++) {
        $width = 18
        $header = [string]$Headers[$i - 1]
        if ($header -eq 'URL' -or $header -eq 'Item path' -or $header -eq 'Account name' -or $header -eq 'Given through') { $width = 44 }
        if ($header -eq 'Name' -or $header -eq 'User/group') { $width = 32 }
        $writer.Write(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f $i, $width))
    }
    $writer.WriteLine('</cols>')
    $writer.WriteLine('<sheetData>')
    $headerMap = @{}
    $cells = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $Headers.Count; $i++) {
        $ref = (ConvertTo-ExcelColumn ($i + 1)) + '1'
        [void]$cells.Append('<c r="')
        [void]$cells.Append($ref)
        [void]$cells.Append('" s="1" t="inlineStr"><is><t xml:space="preserve">')
        [void]$cells.Append((Escape-ExcelText ([string]$Headers[$i])))
        [void]$cells.Append('</t></is></c>')
        $headerMap[[string]$Headers[$i]] = ($i + 1)
    }
    $writer.Write('<row r="1">')
    $writer.Write($cells.ToString())
    $writer.WriteLine('</row>')
    return @{
        Path = $Path
        TempSheet = $tempSheet
        Writer = $writer
        HeaderMap = $headerMap
        Rows = 0
        Closed = $false
    }
}

function Add-MatrixRow($Book, $Values) {
    if ($Book.Closed) { throw '報表已關閉。' }
    $Book.Rows = [int]$Book.Rows + 1
    $rowNumber = [int]$Book.Rows + 1
    $sb = New-Object System.Text.StringBuilder 512
    [void]$sb.Append('<row r="')
    [void]$sb.Append($rowNumber)
    [void]$sb.Append('">')
    foreach ($key in @($Values.Keys)) {
        $name = [string]$key
        $text = [string]$Values[$key]
        if ([string]::IsNullOrEmpty($text)) { continue }
        if (-not $Book.HeaderMap.ContainsKey($name)) { continue }
        $col = [int]$Book.HeaderMap[$name]
        $ref = (ConvertTo-ExcelColumn $col) + [string]$rowNumber
        [void]$sb.Append('<c r="')
        [void]$sb.Append($ref)
        [void]$sb.Append('" t="inlineStr"><is><t xml:space="preserve">')
        [void]$sb.Append((Escape-ExcelText $text))
        [void]$sb.Append('</t></is></c>')
    }
    [void]$sb.Append('</row>')
    $Book.Writer.WriteLine($sb.ToString())
}
function Close-MatrixWorkbook($Book) {
    if ($null -eq $Book -or $Book.Closed) { return }
    $Book.Closed = $true
    try {
        $Book.Writer.WriteLine('</sheetData>')
        $Book.Writer.WriteLine('</worksheet>')
        $Book.Writer.Flush()
    } catch { }
    try { $Book.Writer.Dispose() } catch { }
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $contentTypes = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml`"/><Override PartName=`"/xl/worksheets/sheet1.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/><Override PartName=`"/xl/styles.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml`"/><Override PartName=`"/docProps/core.xml`" ContentType=`"application/vnd.openxmlformats-package.core-properties+xml`"/><Override PartName=`"/docProps/app.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.extended-properties+xml`"/></Types>"
    $rels = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument`" Target=`"xl/workbook.xml`"/><Relationship Id=`"rId2`" Type=`"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties`" Target=`"docProps/core.xml`"/><Relationship Id=`"rId3`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties`" Target=`"docProps/app.xml`"/></Relationships>"
    $wb = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<workbook xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><sheets><sheet name=`"Data`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
    $wbRels = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet1.xml`"/><Relationship Id=`"rId2`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/></Relationships>"
    $styles = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<styleSheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`"><fonts count=`"2`"><font><sz val=`"11`"/><name val=`"Calibri`"/></font><font><b/><sz val=`"11`"/><name val=`"Calibri`"/></font></fonts><fills count=`"2`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill></fills><borders count=`"1`"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=`"1`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`"/></cellStyleXfs><cellXfs count=`"2`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`" xfId=`"0`"/><xf numFmtId=`"0`" fontId=`"1`" fillId=`"0`" borderId=`"0`" xfId=`"0`" applyFont=`"1`"/></cellXfs></styleSheet>"
    $core = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<cp:coreProperties xmlns:cp=`"http://schemas.openxmlformats.org/package/2006/metadata/core-properties`" xmlns:dc=`"http://purl.org/dc/elements/1.1/`"><dc:title>Permissions matrix report</dc:title><dc:creator>Export_SP2013_DocumentLibraryItems_GUI</dc:creator></cp:coreProperties>"
    $app = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`r`n<Properties xmlns=`"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties`"><Application>Export_SP2013_DocumentLibraryItems_GUI</Application></Properties>"
    if (Test-Path -LiteralPath ([string]$Book.Path)) { Remove-Item -LiteralPath ([string]$Book.Path) -Force }
    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $zip = [System.IO.Compression.ZipFile]::Open([string]$Book.Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $parts = @(
            @{ Name = '[Content_Types].xml'; Text = $contentTypes },
            @{ Name = '_rels/.rels'; Text = $rels },
            @{ Name = 'xl/workbook.xml'; Text = $wb },
            @{ Name = 'xl/_rels/workbook.xml.rels'; Text = $wbRels },
            @{ Name = 'xl/styles.xml'; Text = $styles },
            @{ Name = 'docProps/core.xml'; Text = $core },
            @{ Name = 'docProps/app.xml'; Text = $app }
        )
        foreach ($part in $parts) {
            $entry = $zip.CreateEntry([string]$part.Name, [System.IO.Compression.CompressionLevel]::Optimal)
            $stream = $entry.Open()
            try {
                $bytes = $utf8.GetBytes([string]$part.Text)
                $stream.Write($bytes, 0, $bytes.Length)
            } finally { $stream.Dispose() }
        }
        $sheetEntry = $zip.CreateEntry('xl/worksheets/sheet1.xml', [System.IO.Compression.CompressionLevel]::Optimal)
        $outStream = $sheetEntry.Open()
        $inStream = [System.IO.File]::OpenRead([string]$Book.TempSheet)
        try { $inStream.CopyTo($outStream) } finally { $inStream.Dispose(); $outStream.Dispose() }
    }
    finally { $zip.Dispose() }
    Remove-Item -LiteralPath ([string]$Book.TempSheet) -Force -ErrorAction SilentlyContinue
}

function Add-TrailingSlash([string]$Url) {
    if ([string]::IsNullOrWhiteSpace($Url)) { return '' }
    if ($Url.EndsWith('/')) { return $Url }
    return ($Url + '/')
}

function Get-SharePointOrigin([string]$WebUrl) {
    $uri = $null
    if (-not [System.Uri]::TryCreate([string]$WebUrl, [System.UriKind]::Absolute, [ref]$uri)) { return '' }
    return $uri.GetLeftPart([System.UriPartial]::Authority).TrimEnd('/')
}

function Get-FolderAbsoluteUrl([string]$Origin, [string]$ServerRelative) {
    $path = [string]$ServerRelative
    if ([string]::IsNullOrWhiteSpace($Origin) -or [string]::IsNullOrWhiteSpace($path)) { return '' }
    if (-not $path.StartsWith('/')) { $path = '/' + $path }
    return (Add-TrailingSlash ($Origin.TrimEnd('/') + $path))
}

function Get-ListItemPath([string]$ListRoot, [string]$FileRef, [int]$FsObjType) {
    $root = ([string]$ListRoot).TrimEnd('/')
    $rel = [string]$FileRef
    if ([string]::IsNullOrWhiteSpace($rel)) { return '' }
    if (-not [string]::IsNullOrWhiteSpace($root)) {
        if ($rel.StartsWith($root + '/', [System.StringComparison]::OrdinalIgnoreCase)) {
            $rel = $rel.Substring($root.Length + 1)
        }
        elseif ($rel.Equals($root, [System.StringComparison]::OrdinalIgnoreCase)) {
            $rel = ''
        }
    }
    $rel = $rel.TrimStart('/')
    if ($FsObjType -eq 1 -and -not [string]::IsNullOrEmpty($rel) -and -not $rel.EndsWith('/')) { $rel = $rel + '/' }
    return $rel
}
function Get-PermissionPrincipalInfo($Member) {
    $login = ''
    $title = ''
    $kind = 0
    $id = 0
    try { $login = [string]$Member.LoginName } catch { $login = '' }
    try { $title = [string]$Member.Title } catch { $title = '' }
    try { $kind = [int]$Member.PrincipalType } catch { $kind = 0 }
    try { $id = [int]$Member.Id } catch { $id = 0 }
    $loginLower = $login.ToLowerInvariant()
    $typeName = 'User'
    if ($loginLower.Contains('sharinglinks.') -or $loginLower.Contains(':sharinglink:') -or $loginLower.Contains('c:0t.c|')) {
        $typeName = 'Sharing link'
    }
    elseif ($loginLower.Contains('federateddirectoryclaimprovider') -or $loginLower.Contains('c:0o.c|')) {
        $typeName = 'Microsoft 365 group'
    }
    elseif (($kind -band 8) -eq 8) {
        $typeName = 'SharePoint group'
    }
    elseif (($kind -band 4) -eq 4) {
        $typeName = 'Security group'
    }
    elseif (($kind -band 2) -eq 2) {
        $typeName = 'Distribution list'
    }
    elseif ($loginLower.Contains('#ext#') -or $loginLower.Contains('urn:spo:guest') -or $loginLower.Contains('i:0#.f|membership|')) {
        $typeName = 'External user'
    }
    $display = $title
    if ([string]::IsNullOrWhiteSpace($display)) { $display = $login }
    $account = $login
    if ($typeName -eq 'SharePoint group') {
        if (-not [string]::IsNullOrWhiteSpace($title)) { $account = $title } else { $account = $login }
    }
    $canExpand = ($typeName -eq 'SharePoint group' -or $typeName -eq 'Security group' -or $typeName -eq 'Distribution list')
    return [pscustomobject]@{
        Display = $display
        Account = $account
        TypeName = $typeName
        Login = $login
        Kind = $kind
        MemberId = $id
        CanExpand = $canExpand
    }
}

function Test-SkipGroupExpansion([string]$Login, [string]$Display) {
    $sid = ''
    $match = [regex]::Match([string]$Login, '(?i)(S-\d-\d+(?:-\d+)+)')
    if ($match.Success) { $sid = $match.Groups[1].Value.ToUpperInvariant() }
    if ($sid -eq 'S-1-1-0' -or $sid -eq 'S-1-5-11' -or $sid -eq 'S-1-5-32-545') { return $true }
    if ($sid -match '-513$' -or $sid -match '-515$') { return $true }
    $name = [string]$Display
    if ($name -match '(?i)(^|\\)(domain users|domain computers|authenticated users|everyone)$') { return $true }
    return $false
}

function ConvertTo-AccountSid([string]$Login) {
    $match = [regex]::Match([string]$Login, '(?i)(S-\d-\d+(?:-\d+)+)')
    if ($match.Success) { return $match.Groups[1].Value }
    return ''
}

function Get-DirectoryMemberInfos([string]$Login) {
    if ($null -eq $script:MatrixAdCache) { $script:MatrixAdCache = @{} }
    $cacheKey = [string]$Login
    if ($script:MatrixAdCache.ContainsKey($cacheKey)) { return @($script:MatrixAdCache[$cacheKey]) }
    $result = New-Object System.Collections.Generic.List[object]
    $sidText = ConvertTo-AccountSid $Login
    if ([string]::IsNullOrWhiteSpace($sidText)) {
        $script:MatrixAdCache[$cacheKey] = @()
        return @()
    }
    try {
        Add-Type -AssemblyName System.DirectoryServices -ErrorAction Stop
        $entry = New-Object System.DirectoryServices.DirectoryEntry ("LDAP://<SID=" + $sidText + ">")
        $null = $entry.NativeObject
        $index = 0
        foreach ($dn in @($entry.Properties['member'])) {
            if ($index -ge 300) { break }
            $index++
            $child = $null
            try { $child = New-Object System.DirectoryServices.DirectoryEntry ("LDAP://" + [string]$dn) } catch { continue }
            $classes = ''
            try { $classes = (@($child.Properties['objectClass']) -join ',') } catch { $classes = '' }
            if ($classes -match '(?i)computer') { continue }
            $isGroup = $classes -match '(?i)group'
            $sam = ''
            $display = ''
            $sid = ''
            try { $sam = [string]$child.Properties['sAMAccountName'].Value } catch { $sam = '' }
            try { $display = [string]$child.Properties['displayName'].Value } catch { $display = '' }
            try {
                $sidBytes = $child.Properties['objectSid'].Value
                if ($null -ne $sidBytes) {
                    $sidObj = New-Object System.Security.Principal.SecurityIdentifier ($sidBytes, 0)
                    $sid = [string]$sidObj.Value
                }
            } catch { $sid = '' }
            $nt = ''
            if (-not [string]::IsNullOrWhiteSpace($sid)) {
                try {
                    $sidObj2 = New-Object System.Security.Principal.SecurityIdentifier $sid
                    $nt = [string]$sidObj2.Translate([System.Security.Principal.NTAccount]).Value
                } catch { $nt = '' }
            }
            if ([string]::IsNullOrWhiteSpace($display)) { $display = $nt }
            if ([string]::IsNullOrWhiteSpace($display)) { $display = $sam }
            $loginName = ''
            $kind = 1
            if ($isGroup) {
                $kind = 4
                if (-not [string]::IsNullOrWhiteSpace($sid)) { $loginName = 'c:0+.w|' + $sid }
                if (-not [string]::IsNullOrWhiteSpace($nt)) { $display = $nt }
            }
            elseif (-not [string]::IsNullOrWhiteSpace($nt)) { $loginName = 'i:0#.w|' + $nt.ToLowerInvariant() }
            elseif (-not [string]::IsNullOrWhiteSpace($sam)) { $loginName = 'i:0#.w|' + $sam.ToLowerInvariant() }
            if ([string]::IsNullOrWhiteSpace($loginName)) { continue }
            $fake = [pscustomobject]@{ LoginName = $loginName; Title = $display; PrincipalType = $kind; Id = 0 }
            [void]$result.Add((Get-PermissionPrincipalInfo $fake))
        }
        if ($index -ge 300) { Log-Message ("AD 群組「{0}」成員超過 300，已截斷。" -f $Login) 'WARNING' 'Yellow' }
    }
    catch {
        if (-not $script:MatrixAdWarned) {
            $script:MatrixAdWarned = $true
            Log-Message ("無法展開 AD 群組（失敗的群組只保留群組本身）：{0}" -f $_.Exception.Message) 'WARNING' 'Yellow'
        }
    }
    $script:MatrixAdCache[$cacheKey] = $result.ToArray()
    return $result.ToArray()
}

function Get-SharePointGroupMemberInfos($Ctx, $Web, [int]$GroupId) {
    if ($null -eq $script:SpGroupMemberCache) { $script:SpGroupMemberCache = @{} }
    $key = [string]$GroupId
    if ($script:SpGroupMemberCache.ContainsKey($key)) { return @($script:SpGroupMemberCache[$key]) }
    $members = New-Object System.Collections.Generic.List[object]
    try {
        $group = $Web.SiteGroups.GetById($GroupId)
        $Ctx.Load($group)
        $Ctx.Load($group.Users)
        Invoke-WithRetry { $Ctx.ExecuteQuery() }
        $count = 0
        foreach ($user in @($group.Users)) {
            $count++
            if ($count -gt 300) { break }
            [void]$members.Add((Get-PermissionPrincipalInfo $user))
        }
        if ($count -gt 300) {
            $title = ''
            try { $title = [string]$group.Title } catch { $title = $key }
            Log-Message ("SharePoint 群組「{0}」成員超過 300，已截斷。" -f $title) 'WARNING' 'Yellow'
        }
    }
    catch { Log-Message ("無法讀取 SharePoint 群組 {0} 的成員：{1}" -f $GroupId, $_.Exception.Message) 'WARNING' 'Yellow' }
    $script:SpGroupMemberCache[$key] = $members.ToArray()
    return $members.ToArray()
}
function Open-NextMatrixFile {
    if ($null -ne $script:MatrixBook) {
        Close-MatrixWorkbook $script:MatrixBook
        $script:MatrixBook = $null
    }
    $script:MatrixPart = [int]$script:MatrixPart + 1
    $path = ''
    if ([int]$script:MatrixPart -le 1) { $path = Join-Path $script:MatrixFolder ("{0}.xlsx" -f $script:MatrixBaseName) }
    else { $path = Join-Path $script:MatrixFolder ("{0}_part{1:D3}.xlsx" -f $script:MatrixBaseName, [int]$script:MatrixPart) }
    if ([int]$script:MatrixPart -eq 2) {
        $first = Join-Path $script:MatrixFolder ("{0}.xlsx" -f $script:MatrixBaseName)
        $renamed = Join-Path $script:MatrixFolder ("{0}_part001.xlsx" -f $script:MatrixBaseName)
        if (Test-Path -LiteralPath $first) {
            if (Test-Path -LiteralPath $renamed) { Remove-Item -LiteralPath $renamed -Force }
            Move-Item -LiteralPath $first -Destination $renamed
            $replacement = New-Object System.Collections.Generic.List[string]
            foreach ($existing in @($script:MatrixFiles)) {
                if ($existing -eq $first) { [void]$replacement.Add($renamed) } else { [void]$replacement.Add($existing) }
            }
            $script:MatrixFiles = $replacement
        }
    }
    $script:MatrixBook = New-MatrixWorkbook $path @($script:MatrixHeaders)
    $script:MatrixRowsInFile = 0
    [void]$script:MatrixFiles.Add($path)
    if ([int]$script:MatrixPart -gt 1) {
        Log-Message ("Permission Matrix 已達 {0} 列，改寫下一個檔案：{1}" -f $script:MatrixSplitLimit, $path) 'INFO' 'Green'
    }
}

function Write-MatrixDataRow($Values) {
    if ($null -eq $script:MatrixBook -or [int]$script:MatrixRowsInFile -ge [int]$script:MatrixSplitLimit) { Open-NextMatrixFile }
    $script:MatrixRowNumber = [int]$script:MatrixRowNumber + 1
    $Values['Row #'] = [string]$script:MatrixRowNumber
    Add-MatrixRow $script:MatrixBook $Values
    $script:MatrixRowsInFile = [int]$script:MatrixRowsInFile + 1
}

function Write-OneMatrixAssignment($Object, $Info, [string[]]$Roles, [string]$GivenThrough) {
    $row = @{}
    $row['Type'] = [string]$Object.Type
    $row['Name'] = [string]$Object.Name
    $row['URL'] = [string]$Object.Url
    $row['Item path'] = [string]$Object.ItemPath
    $row['Inheritance'] = [string]$Object.Inheritance
    $row['Details'] = [string]$Object.Details
    if ($null -ne $Info) {
        $row['User/group'] = [string]$Info.Display
        $row['Principal type'] = [string]$Info.TypeName
        $row['Account name'] = [string]$Info.Account
        if ([string]::IsNullOrWhiteSpace($GivenThrough)) { $GivenThrough = 'Explicit' }
        $row['Given through'] = $GivenThrough
        foreach ($role in @($Roles)) {
            $roleName = [string]$role
            if ([string]::IsNullOrWhiteSpace($roleName)) { continue }
            if ($script:MatrixColumnSet.ContainsKey($roleName)) { $row[$roleName] = 'X' }
            elseif (-not $script:MatrixSkippedRoles.ContainsKey($roleName)) {
                $script:MatrixSkippedRoles[$roleName] = $true
                Log-Message ("權限等級「{0}」沒有勾選，報告不會顯示這個欄位。" -f $roleName) 'WARNING' 'Yellow'
            }
        }
    }
    Write-MatrixDataRow $row
}

function Write-ExpandedMemberRows($Ctx, $Web, $Object, $ParentInfo, [string[]]$Roles, [string]$GivenThrough, [int]$Depth, $Ancestors) {
    if ($Depth -gt 6) { return }
    if ($null -eq $ParentInfo -or -not $ParentInfo.CanExpand) { return }
    if ($syncHash.CancelRequested) { return }
    if (Test-SkipGroupExpansion ([string]$ParentInfo.Login) ([string]$ParentInfo.Display)) {
        $noticeKey = 'skip:' + [string]$ParentInfo.Login
        if (-not $script:MatrixExpandNotice.ContainsKey($noticeKey)) {
            $script:MatrixExpandNotice[$noticeKey] = $true
            Log-Message ("已略過展開內建或全網域群組：{0}" -f $ParentInfo.Display) 'WARNING' 'Yellow'
        }
        return
    }
    $seenKey = ([string]$ParentInfo.TypeName) + '|' + ([string]$ParentInfo.Login) + '|' + ([string]$ParentInfo.MemberId)
    if ($Ancestors.ContainsKey($seenKey)) { return }
    $nextAncestors = @{}
    foreach ($key in @($Ancestors.Keys)) { $nextAncestors[$key] = $true }
    $nextAncestors[$seenKey] = $true
    $members = @()
    if ($ParentInfo.TypeName -eq 'SharePoint group') { $members = @(Get-SharePointGroupMemberInfos $Ctx $Web ([int]$ParentInfo.MemberId)) }
    elseif ($ParentInfo.TypeName -eq 'Security group' -or $ParentInfo.TypeName -eq 'Distribution list') { $members = @(Get-DirectoryMemberInfos ([string]$ParentInfo.Login)) }
    else {
        $noticeKey = 'type:' + [string]$ParentInfo.TypeName
        if (-not $script:MatrixExpandNotice.ContainsKey($noticeKey)) {
            $script:MatrixExpandNotice[$noticeKey] = $true
            Log-Message ("此環境無法展開「{0}」的成員。" -f $ParentInfo.TypeName) 'WARNING' 'Yellow'
        }
        return
    }
    $written = 0
    foreach ($member in @($members)) {
        if ($syncHash.CancelRequested) { return }
        if ($null -eq $member) { continue }
        $written++
        if ($written -gt 300) {
            Log-Message ("群組「{0}」展開超過 300 個成員，已截斷。" -f $ParentInfo.Display) 'WARNING' 'Yellow'
            break
        }
        Write-OneMatrixAssignment $Object $member $Roles $GivenThrough
        if ($member.CanExpand) {
            Write-ExpandedMemberRows $Ctx $Web $Object $member $Roles ($GivenThrough + ' \ ' + [string]$member.Display) ($Depth + 1) $nextAncestors
        }
    }
}

function Write-PermissionObjectRows($Ctx, $Web, $Object, $Records, [bool]$Expand) {
    $script:MatrixObjectCount = [int]$script:MatrixObjectCount + 1
    if ([string]$Object.Inheritance -eq 'Inherited') {
        Write-OneMatrixAssignment $Object $null @() ''
        return
    }
    $items = @()
    if ($null -ne $Records) { $items = @($Records) }
    if ($items.Count -eq 0) {
        if ([string]::IsNullOrWhiteSpace([string]$Object.Details)) { $Object.Details = 'This object has no permissions.' }
        Write-OneMatrixAssignment $Object $null @() ''
        return
    }
    foreach ($rec in $items) {
        if ($syncHash.CancelRequested) { return }
        Write-OneMatrixAssignment $Object $rec.Info $rec.Roles ([string]$rec.GivenThrough)
        if ($Expand -and $null -ne $rec.Info -and $rec.Info.CanExpand -and [string]$rec.GivenThrough -eq 'Explicit') {
            Write-ExpandedMemberRows $Ctx $Web $Object $rec.Info $rec.Roles ([string]$rec.Info.Display) 1 @{}
        }
    }
}

function ConvertTo-AssignmentRecord($RoleAssignment) {
    $roles = New-Object System.Collections.Generic.List[string]
    foreach ($definition in @($RoleAssignment.RoleDefinitionBindings)) {
        $name = ''
        try { $name = [string]$definition.Name } catch { $name = '' }
        if (-not [string]::IsNullOrWhiteSpace($name)) { [void]$roles.Add($name) }
    }
    $info = Get-PermissionPrincipalInfo $RoleAssignment.Member
    return [pscustomobject]@{ Info = $info; Roles = $roles.ToArray(); GivenThrough = 'Explicit' }
}

function Get-RoleAssignmentRecords($Ctx, $Securable) {
    $records = New-Object System.Collections.Generic.List[object]
    $Ctx.Load($Securable.RoleAssignments)
    Invoke-WithRetry { $Ctx.ExecuteQuery() }
    $assignments = @($Securable.RoleAssignments)
    if ($assignments.Count -eq 0) { return $records }
    foreach ($assignment in $assignments) {
        $Ctx.Load($assignment.Member)
        $Ctx.Load($assignment.RoleDefinitionBindings)
    }
    Invoke-WithRetry { $Ctx.ExecuteQuery() }
    foreach ($assignment in $assignments) {
        try { [void]$records.Add((ConvertTo-AssignmentRecord $assignment)) }
        catch { Log-Message ("略過無法讀取的授權：{0}" -f $_.Exception.Message) 'WARNING' 'Yellow' }
    }
    return $records
}

function Get-SiteAdminRecords($Ctx) {
    $records = New-Object System.Collections.Generic.List[object]
    $root = $Ctx.Site.RootWeb
    $Ctx.Load($root)
    $Ctx.Load($root.SiteUserInfoList)
    Invoke-WithRetry { $Ctx.ExecuteQuery() }
    $query = New-Object Microsoft.SharePoint.Client.CamlQuery
    $query.ViewXml = "<View><Query><Where><Eq><FieldRef Name='IsSiteAdmin'/><Value Type='Boolean'>1</Value></Eq></Where><OrderBy><FieldRef Name='Title' Ascending='TRUE'/></OrderBy></Query><ViewFields><FieldRef Name='Title'/><FieldRef Name='Name'/></ViewFields><RowLimit>500</RowLimit></View>"
    $items = $root.SiteUserInfoList.GetItems($query)
    $Ctx.Load($items)
    Invoke-WithRetry { $Ctx.ExecuteQuery() }
    foreach ($item in @($items)) {
        $title = ''
        $login = ''
        try { $title = [string]$item['Title'] } catch { $title = '' }
        try { $login = [string]$item['Name'] } catch { $login = '' }
        if ([string]::IsNullOrWhiteSpace($login) -and [string]::IsNullOrWhiteSpace($title)) { continue }
        $fake = [pscustomobject]@{ LoginName = $login; Title = $title; PrincipalType = 1; Id = 0 }
        $info = Get-PermissionPrincipalInfo $fake
        $info.TypeName = 'Site collection administrator'
        $info.CanExpand = $false
        [void]$records.Add([pscustomobject]@{ Info = $info; Roles = @('Full Control'); GivenThrough = 'Site Collection Administrators' })
    }
    return $records
}
function Get-ItemObjectInfo($Meta, [string]$ListUrl, [string]$ListRoot, [bool]$IsDocumentLibrary) {
    $fs = 0
    try { $fs = [int]$Meta.FS } catch { $fs = 0 }
    $name = ''
    if ($fs -eq 1) { $name = [string]$Meta.Leaf }
    elseif (-not $IsDocumentLibrary -and -not [string]::IsNullOrWhiteSpace([string]$Meta.Title)) { $name = [string]$Meta.Title }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = [string]$Meta.Leaf }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = [string]$Meta.Title }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = [string]$Meta.Id }
    $typeName = 'List item'
    if ($fs -eq 1) { $typeName = 'Folder' }
    elseif ($IsDocumentLibrary) { $typeName = 'Document' }
    $inheritance = 'Inherited'
    if ($Meta.Unique) { $inheritance = 'Custom' }
    return [pscustomobject]@{
        Type = $typeName
        Name = $name
        Url = $ListUrl
        ItemPath = (Get-ListItemPath $ListRoot ([string]$Meta.FileRef) $fs)
        Inheritance = $inheritance
        Details = ''
    }
}

function Read-ItemMeta($Item) {
    $leaf = ''
    $fileRef = ''
    $title = ''
    $fs = 0
    $unique = $false
    $id = 0
    try { $id = [int]$Item.Id } catch { $id = 0 }
    try { $leaf = [string]$Item['FileLeafRef'] } catch { $leaf = '' }
    try { $fileRef = [string]$Item['FileRef'] } catch { $fileRef = '' }
    try { $title = [string]$Item['Title'] } catch { $title = '' }
    try { $fs = [int]$Item['FSObjType'] } catch { $fs = 0 }
    try { $unique = [bool]$Item.HasUniqueRoleAssignments } catch { $unique = $false }
    return [pscustomobject]@{ Id = $id; Leaf = $leaf; FileRef = $fileRef; Title = $title; FS = $fs; Unique = $unique }
}

function Write-BrokenItemPermissions($Ctx, $Web, $List, $Descriptors, [string]$ListUrl, [string]$ListRoot, [bool]$IsDocumentLibrary, [bool]$Expand) {
    $ordered = @($Descriptors | Sort-Object FileRef, Id)
    $batch = 20
    for ($offset = 0; $offset -lt $ordered.Count; $offset += $batch) {
        if ($syncHash.CancelRequested) { return }
        $end = [Math]::Min($offset + $batch - 1, $ordered.Count - 1)
        $slice = @($ordered[$offset..$end])
        $loaded = New-Object System.Collections.Generic.List[object]
        foreach ($meta in $slice) {
            $item = $List.GetItemById([int]$meta.Id)
            $Ctx.Load($item.RoleAssignments)
            [void]$loaded.Add([pscustomobject]@{ Item = $item; Meta = $meta })
        }
        Invoke-WithRetry { $Ctx.ExecuteQuery() }
        foreach ($pair in @($loaded)) {
            foreach ($assignment in @($pair.Item.RoleAssignments)) {
                $Ctx.Load($assignment.Member)
                $Ctx.Load($assignment.RoleDefinitionBindings)
            }
        }
        Invoke-WithRetry { $Ctx.ExecuteQuery() }
        foreach ($pair in @($loaded)) {
            $records = New-Object System.Collections.Generic.List[object]
            foreach ($assignment in @($pair.Item.RoleAssignments)) {
                try { [void]$records.Add((ConvertTo-AssignmentRecord $assignment)) } catch { }
            }
            $info = Get-ItemObjectInfo $pair.Meta $ListUrl $ListRoot $IsDocumentLibrary
            Write-PermissionObjectRows $Ctx $Web $info $records $Expand
        }
        $syncHash.StatusMessage = ("{0}：已輸出打破繼承的項目 {1}/{2}" -f $List.Title, [Math]::Min($end + 1, $ordered.Count), $ordered.Count)
    }
}

function Invoke-ListItemPermissionScan($Ctx, $Web, $List, [string]$ListUrl, [string]$ListRoot, [bool]$IsDocumentLibrary, [bool]$IncludeInheritedItems, [bool]$Expand) {
    $afterId = 0
    $scanned = 0
    $unique = New-Object System.Collections.Generic.List[object]
    $page = 0
    $total = 0
    try { $total = [int]$List.ItemCount } catch { $total = 0 }
    while (-not $syncHash.CancelRequested) {
        $query = New-IndexedPageQuery $afterId ([int]$script:MatrixPageSize) @('FileRef', 'FileLeafRef', 'FSObjType', 'Title')
        $items = $List.GetItems($query)
        $Ctx.Load($items)
        Invoke-WithRetry { $Ctx.ExecuteQuery() }
        $count = 0
        try { $count = [int]$items.Count } catch { $count = 0 }
        if ($count -le 0) { break }
        foreach ($item in @($items)) { $Ctx.Load($item, 'HasUniqueRoleAssignments') }
        Invoke-WithRetry { $Ctx.ExecuteQuery() }
        $pageMax = $afterId
        $pageUnique = New-Object System.Collections.Generic.List[object]
        foreach ($item in @($items)) {
            $meta = Read-ItemMeta $item
            if ($meta.Id -gt $pageMax) { $pageMax = $meta.Id }
            if ($meta.Unique) { [void]$pageUnique.Add($meta) }
            elseif ($IncludeInheritedItems) {
                $info = Get-ItemObjectInfo $meta $ListUrl $ListRoot $IsDocumentLibrary
                Write-PermissionObjectRows $Ctx $Web $info @() $false
            }
        }
        if ($count -gt 0 -and $pageMax -le $afterId) { throw ("分頁沒有前進，已停止以避免重複讀取。最後 ID：{0}" -f $afterId) }
        $afterId = $pageMax
        $scanned += $count
        $page++
        if ($IncludeInheritedItems -and $pageUnique.Count -gt 0) {
            Write-BrokenItemPermissions $Ctx $Web $List $pageUnique $ListUrl $ListRoot $IsDocumentLibrary $Expand
        }
        elseif (-not $IncludeInheritedItems) {
            foreach ($meta in @($pageUnique)) { [void]$unique.Add($meta) }
        }
        if ($total -gt 0) { $syncHash.ProgressValue = [math]::Min(99, [math]::Round(($scanned / $total) * 100, 1)) }
        $found = $unique.Count
        if ($IncludeInheritedItems) { $found = $pageUnique.Count }
        $syncHash.StatusMessage = ("{0}：已掃描 {1} 個項目，打破繼承 {2}" -f $List.Title, $scanned, $found)
        if (($page % 20) -eq 0) { $items = $null; [GC]::Collect() }
    }
    if (-not $IncludeInheritedItems -and $unique.Count -gt 0 -and -not $syncHash.CancelRequested) {
        Log-Message ("「{0}」有 {1} 個打破繼承的資料夾、文件或清單項目。" -f $List.Title, $unique.Count) 'INFO' 'White'
        Write-BrokenItemPermissions $Ctx $Web $List $unique $ListUrl $ListRoot $IsDocumentLibrary $Expand
    }
}

function Export-PermissionList($Ctx, $Web, $List, [string]$Origin, [bool]$IncludeInheritedItems, [bool]$Expand) {
    if ($syncHash.CancelRequested) { return }
    $title = ''
    try { $title = [string]$List.Title } catch { $title = '' }
    $baseType = 0
    $template = 0
    try { $baseType = [int]$List.BaseType } catch { $baseType = 0 }
    try { $template = [int]$List.BaseTemplate } catch { $template = 0 }
    $isDoc = ($baseType -eq 1)
    $typeName = 'List'
    if ($isDoc) { $typeName = 'Document library' }
    $rootRel = ''
    try { $rootRel = [string]$List.RootFolder.ServerRelativeUrl } catch { $rootRel = '' }
    $url = Get-FolderAbsoluteUrl $Origin $rootRel
    $unique = $false
    try { $unique = [bool]$List.HasUniqueRoleAssignments } catch { $unique = $false }
    $inheritance = 'Inherited'
    if ($unique) { $inheritance = 'Custom' }
    $object = [pscustomobject]@{ Type = $typeName; Name = $title; Url = $url; ItemPath = ''; Inheritance = $inheritance; Details = '' }
    if ($unique) {
        $records = @(Get-RoleAssignmentRecords $Ctx $List)
        Write-PermissionObjectRows $Ctx $Web $object $records $Expand
    }
    else { Write-PermissionObjectRows $Ctx $Web $object @() $false }
    if ($template -eq 112) {
        Log-Message ("已輸出清單「{0}」本身的權限，略過使用者資訊清單的項目掃描。" -f $title) 'INFO' 'White'
        return
    }
    $count = 0
    try { $count = [int]$List.ItemCount } catch { $count = 0 }
    if ($count -le 0) { return }
    Log-Message ("正在掃描{0}「{1}」的項目權限，約 {2} 筆。" -f $typeName, $title, $count) 'INFO' 'Magenta'
    Invoke-ListItemPermissionScan $Ctx $Web $List $url $rootRel $isDoc $IncludeInheritedItems $Expand
}
function Export-PermissionWeb($Ctx, $Web, [string]$Origin, [bool]$IncludeSubsites, [bool]$IncludeHidden, [bool]$IncludeInheritedItems, [bool]$Expand, $AdminRecords) {
    if ($syncHash.CancelRequested) { return }
    $Ctx.Load($Web, 'Title', 'Url', 'ServerRelativeUrl', 'HasUniqueRoleAssignments')
    $Ctx.Load($Web.Lists)
    Invoke-WithRetry { $Ctx.ExecuteQuery() }
    $lists = @($Web.Lists)
    foreach ($list in $lists) {
        $Ctx.Load($list, 'Id', 'Title', 'Hidden', 'BaseTemplate', 'BaseType', 'ItemCount', 'HasUniqueRoleAssignments')
        $Ctx.Load($list.RootFolder, 'ServerRelativeUrl')
    }
    if ($lists.Count -gt 0) { Invoke-WithRetry { $Ctx.ExecuteQuery() } }
    $webUrl = Add-TrailingSlash ([string]$Web.Url)
    $unique = $false
    try { $unique = [bool]$Web.HasUniqueRoleAssignments } catch { $unique = $true }
    $inheritance = 'Inherited'
    if ($unique) { $inheritance = 'Custom' }
    Log-Message ("正在匯出網站：{0}" -f $webUrl) 'INFO' 'Cyan'
    $syncHash.StatusMessage = "正在匯出網站：$webUrl"
    $object = [pscustomobject]@{ Type = 'Site'; Name = [string]$Web.Title; Url = $webUrl; ItemPath = ''; Inheritance = $inheritance; Details = '' }
    if ($unique) {
        $records = New-Object System.Collections.Generic.List[object]
        foreach ($admin in @($AdminRecords)) { if ($null -ne $admin) { [void]$records.Add($admin) } }
        foreach ($record in @(Get-RoleAssignmentRecords $Ctx $Web)) { [void]$records.Add($record) }
        Write-PermissionObjectRows $Ctx $Web $object $records $Expand
    }
    else { Write-PermissionObjectRows $Ctx $Web $object @() $false }
    foreach ($list in $lists) {
        if ($syncHash.CancelRequested) { return }
        $hidden = $false
        try { $hidden = [bool]$list.Hidden } catch { $hidden = $false }
        if ($hidden -and -not $IncludeHidden) { continue }
        $listTitle = ''
        try { $listTitle = [string]$list.Title } catch { $listTitle = '' }
        try { Export-PermissionList $Ctx $Web $list $Origin $IncludeInheritedItems $Expand }
        catch {
            if ($syncHash.CancelRequested) { return }
            $script:MatrixFailed = [int]$script:MatrixFailed + 1
            Log-Message ("清單 [$listTitle] 權限匯出失敗: $($_.Exception.Message)") 'ERROR' 'Red'
        }
    }
    if ($IncludeSubsites) {
        $Ctx.Load($Web.Webs)
        Invoke-WithRetry { $Ctx.ExecuteQuery() }
        foreach ($sub in @($Web.Webs)) {
            if ($syncHash.CancelRequested) { return }
            Export-PermissionWeb $Ctx $sub $Origin $true $IncludeHidden $IncludeInheritedItems $Expand @()
        }
    }
}

function Export-PermissionMatrixReport {
    $columns = @()
    if ($null -ne $cfg.PermissionColumns) { $columns = @($cfg.PermissionColumns) }
    $cleanColumns = New-Object System.Collections.Generic.List[string]
    $seenColumns = @{}
    foreach ($column in $columns) {
        $name = ([string]$column).Trim()
        if ([string]::IsNullOrWhiteSpace($name) -or $seenColumns.ContainsKey($name)) { continue }
        $seenColumns[$name] = $true
        [void]$cleanColumns.Add($name)
    }
    if ($cleanColumns.Count -eq 0) { throw '請至少選擇一個 Permission Matrix 欄位。' }
    $script:MatrixHeaders = $cleanColumns.ToArray()
    $script:MatrixColumnSet = @{}
    foreach ($name in $cleanColumns) { $script:MatrixColumnSet[$name] = $true }
    $script:MatrixSkippedRoles = @{}
    $script:MatrixExpandNotice = @{}
    $script:MatrixRowNumber = 0
    $script:MatrixRowsInFile = 0
    $script:MatrixPart = 0
    $script:MatrixBook = $null
    $script:MatrixFiles = New-Object System.Collections.Generic.List[string]
    $script:SpGroupMemberCache = @{}
    $script:MatrixAdCache = @{}
    $script:MatrixAdWarned = $false
    $script:MatrixObjectCount = 0
    $script:MatrixFailed = 0
    $split = 100000
    $parsedSplit = 0
    if ($null -ne $itemsPerCsvFile -and [int]::TryParse([string]$itemsPerCsvFile, [ref]$parsedSplit) -and $parsedSplit -gt 0) { $split = $parsedSplit }
    if ($split -gt 1048575) { $split = 1048575 }
    $script:MatrixSplitLimit = $split
    $pageSize = 2000
    try { $pageSize = [int]$batchSize } catch { $pageSize = 2000 }
    if ($pageSize -lt 2000) { $pageSize = 2000 }
    elseif ($pageSize -gt 4000) { $pageSize = 4000 }
    $script:MatrixPageSize = $pageSize
    $includeSubsites = [bool]$cfg.IncludeSubsites
    $includeHidden = [bool]$cfg.IncludeHiddenLists
    $includeAdmins = [bool]$cfg.IncludeSiteAdmins
    $expand = [bool]$cfg.ExpandGroupMembers
    $includeInheritedItems = [bool]$cfg.IncludeInheritedItems
    $siteUrl = [string]@($cfg.SiteUrls)[0]
    $script:MatrixFolder = Join-Path $outputFolder (Get-SiteIdentifier $siteUrl)
    if (-not (Test-Path -LiteralPath $script:MatrixFolder)) { New-Item -ItemType Directory -Path $script:MatrixFolder | Out-Null }
    $siteName = ($siteUrl.TrimEnd('/') -split '/')[-1]
    if ([string]::IsNullOrWhiteSpace($siteName)) { $siteName = 'site' }
    $siteName = $siteName -replace '[\\\/:*?"<>|]', '_'
    $script:MatrixBaseName = "Permissions matrix report_{0}_{1}" -f $siteName, $dateSuffix
    Log-Message 'Permission Matrix 依照 Sharegate 報告的列結構輸出。' 'INFO' 'Cyan'
    Log-Message '網站、子網站、清單與文件庫都會輸出；繼承中的物件只留一列。資料夾、文件與清單項目只輸出打破繼承的物件。' 'INFO' 'White'
    Log-Message '直接授權的 Given through 為 Explicit，權限等級以 X 表示。' 'INFO' 'White'
    if ($expand) { Log-Message '已啟用群組成員展開。成員列的 Given through 會顯示來源群組；Domain Users 這類全網域群組不會展開。' 'WARNING' 'Yellow' }
    if ($includeInheritedItems) { Log-Message '已勾選繼承中的資料夾與檔案。大型文件庫會產出非常多列，而且順序依 ID。' 'WARNING' 'Yellow' }
    Log-Message ("每個 Excel 最多 {0} 列資料，項目掃描每批 {1}。" -f $script:MatrixSplitLimit, $script:MatrixPageSize) 'INFO' 'White'
    $ctx = $null
    try {
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
        Register-CsomWebRequest $ctx
        $web = $ctx.Web
        $ctx.Load($web)
        $ctx.Load($ctx.Site)
        $ctx.Load($ctx.Site.RootWeb)
        Invoke-WithRetry { $ctx.ExecuteQuery() }
        $origin = Get-SharePointOrigin ([string]$web.Url)
        $root = $ctx.Site.RootWeb
        $ctx.Load($root, 'Title', 'Url', 'ServerRelativeUrl')
        Invoke-WithRetry { $ctx.ExecuteQuery() }
        $rootRel = ([string]$root.ServerRelativeUrl).TrimEnd('/')
        $startRel = ([string]$web.ServerRelativeUrl).TrimEnd('/')
        $startIsRoot = ($startRel -eq $rootRel)
        $admins = @()
        if ($includeAdmins) {
            try { $admins = @(Get-SiteAdminRecords $ctx) }
            catch {
                $script:MatrixFailed = [int]$script:MatrixFailed + 1
                Log-Message ("無法讀取網站集合管理員：{0}" -f $_.Exception.Message) 'WARNING' 'Yellow'
                $admins = @()
            }
            Log-Message ("網站集合管理員：{0} 個。" -f @($admins).Count) 'INFO' 'White'
        }
        if ($includeAdmins -and -not $startIsRoot -and @($admins).Count -gt 0) {
            Log-Message '起始網站不是網站集合根網站，只額外列出根網站的網站集合管理員，不含根網站其餘權限。' 'WARNING' 'Yellow'
            $rootObject = [pscustomobject]@{ Type = 'Site'; Name = [string]$root.Title; Url = (Add-TrailingSlash ([string]$root.Url)); ItemPath = ''; Inheritance = 'Custom'; Details = '' }
            Write-PermissionObjectRows $ctx $root $rootObject $admins $false
        }
        $rootAdmins = @()
        if ($includeAdmins -and $startIsRoot) { $rootAdmins = @($admins) }
        Export-PermissionWeb $ctx $web $origin $includeSubsites $includeHidden $includeInheritedItems $expand $rootAdmins
        if ($syncHash.CancelRequested) { throw 'CANCELLED' }
        if ($null -ne $script:MatrixBook) { Close-MatrixWorkbook $script:MatrixBook; $script:MatrixBook = $null }
        $fileText = @($script:MatrixFiles) -join '; '
        $done = "Permission Matrix 完成。物件 {0} 個，資料列 {1}，失敗清單 {2}。檔案：{3}" -f $script:MatrixObjectCount, $script:MatrixRowNumber, $script:MatrixFailed, $fileText
        Log-Message $done 'SUCCESS' 'Green'
        Write-UiLog $done 'SUCCESS'
        $syncHash.ProgressIndeterminate = $false
        $syncHash.ProgressValue = 100
        $syncHash.StatusMessage = '完成'
        $syncHash.WorkerMessage = $done
        $syncHash.WorkerState = 'Completed'
    }
    catch {
        if ($null -ne $script:MatrixBook) { try { Close-MatrixWorkbook $script:MatrixBook } catch { }; $script:MatrixBook = $null }
        if ($syncHash.CancelRequested -or $_.Exception.Message -eq 'CANCELLED') {
            $fileText = @($script:MatrixFiles) -join '; '
            $syncHash.ProgressIndeterminate = $false
            $syncHash.WorkerState = 'Cancelled'
            $syncHash.StatusMessage = '已取消'
            $syncHash.WorkerMessage = "作業已取消。已寫入的 Permission Matrix 會保留。檔案：$fileText"
            Log-Message $syncHash.WorkerMessage 'WARNING' 'Yellow'
            return
        }
        throw
    }
    finally { if ($ctx) { try { $ctx.Dispose() } catch { } } }
}
if ($env:MATRIX_SELFTEST -eq '1' -and $MyInvocation.InvocationName -ne '.') {
    if ((ConvertTo-ExcelColumn 1) -ne 'A' -or (ConvertTo-ExcelColumn 27) -ne 'AA' -or (ConvertTo-ExcelColumn 28) -ne 'AB') { throw 'Excel 欄名計算錯誤。' }
    $itemPath = Get-ListItemPath '/CEO Blog/Lists/Posts' '/CEO Blog/Lists/Posts/4_.000' 0
    if ($itemPath -ne '4_.000') { throw ('清單項目路徑錯誤: ' + $itemPath) }
    $docPath = Get-ListItemPath '/CorporateDep/Lean Six Sigma' '/CorporateDep/Lean Six Sigma/Documents/News Letter/LSS e-Newsletter.pdf' 0
    if ($docPath -ne 'Documents/News Letter/LSS e-Newsletter.pdf') { throw ('文件路徑錯誤: ' + $docPath) }
    $dirPath = Get-ListItemPath '/CorporateDep/Actuarial' '/CorporateDep/Actuarial/Actuarial – Par Management' 1
    if ($dirPath -ne 'Actuarial – Par Management/') { throw ('資料夾路徑錯誤: ' + $dirPath) }
    $user = Get-PermissionPrincipalInfo ([pscustomobject]@{ LoginName = 'i:0#.w|eaant2dm\itdsgh'; Title = 'Stephen Leung, Chi Wai - IT'; PrincipalType = 1; Id = 8 })
    if ($user.TypeName -ne 'User' -or $user.Account -ne 'i:0#.w|eaant2dm\itdsgh') { throw '使用者主體判斷錯誤。' }
    $group = Get-PermissionPrincipalInfo ([pscustomobject]@{ LoginName = '12'; Title = 'ING Portal Owners'; PrincipalType = 8; Id = 12 })
    if ($group.TypeName -ne 'SharePoint group' -or $group.Account -ne 'ING Portal Owners' -or -not $group.CanExpand) { throw 'SharePoint 群組判斷錯誤。' }
    $security = Get-PermissionPrincipalInfo ([pscustomobject]@{ LoginName = 'c:0+.w|s-1-5-21-2031436270-1659200298-1396134992-513'; Title = 'EAANT2DM\domain users'; PrincipalType = 4; Id = 20 })
    if ($security.TypeName -ne 'Security group' -or -not (Test-SkipGroupExpansion $security.Login $security.Display)) { throw '安全性群組判斷錯誤。' }
    $guest = Get-PermissionPrincipalInfo ([pscustomobject]@{ LoginName = 'i:0#.f|membership|guest_contoso.com#ext#@contoso.onmicrosoft.com'; Title = 'Guest'; PrincipalType = 1; Id = 3 })
    if ($guest.TypeName -ne 'External user') { throw '外部使用者判斷錯誤。' }
    $link = Get-PermissionPrincipalInfo ([pscustomobject]@{ LoginName = 'c:0t.c|tenant|SharingLinks.00000000-0000-0000-0000-000000000000'; Title = 'Specific people'; PrincipalType = 4; Id = 4 })
    if ($link.TypeName -ne 'Sharing link') { throw '分享連結判斷錯誤。' }
    $m365 = Get-PermissionPrincipalInfo ([pscustomobject]@{ LoginName = 'c:0o.c|federateddirectoryclaimprovider|11111111-1111-1111-1111-111111111111'; Title = 'Finance'; PrincipalType = 4; Id = 5 })
    if ($m365.TypeName -ne 'Microsoft 365 group') { throw 'Microsoft 365 群組判斷錯誤。' }
    if (-not (Test-SkipGroupExpansion 'c:0+.w|S-1-5-21-1-2-3-513' 'EAANT2DM\domain users')) { throw '應略過 Domain Users。' }
    if (Test-SkipGroupExpansion 'c:0+.w|S-1-5-21-1-2-3-17595' 'EAANT2DM\custom') { throw '不應略過一般安全性群組。' }
    $out = Join-Path $env:TEMP 'permission-matrix-selftest.xlsx'
    $script:MatrixHeaders = @('Row #', 'Type', 'Name', 'URL', 'Item path', 'Inheritance', 'Details', 'User/group', 'Principal type', 'Account name', 'Given through', 'Full Control', 'Read')
    $script:MatrixColumnSet = @{}
    foreach ($name in $script:MatrixHeaders) { $script:MatrixColumnSet[$name] = $true }
    $script:MatrixSkippedRoles = @{}
    $script:MatrixRowNumber = 0
    $script:MatrixRowsInFile = 0
    $script:MatrixPart = 0
    $script:MatrixBook = $null
    $script:MatrixFiles = New-Object System.Collections.Generic.List[string]
    $script:MatrixFolder = Split-Path -Parent $out
    $script:MatrixBaseName = [System.IO.Path]::GetFileNameWithoutExtension($out)
    $script:MatrixSplitLimit = 100
    $script:MatrixObjectCount = 0
    $script:MatrixExpandNotice = @{}
    function Log-Message($message, $level, $color) { }
    $inherited = [pscustomobject]@{ Type = 'List'; Name = 'Tasks'; Url = 'https://intranet.example/sites/demo/Lists/Tasks/'; ItemPath = ''; Inheritance = 'Inherited'; Details = '' }
    Write-PermissionObjectRows $null $null $inherited @() $false
    $custom = [pscustomobject]@{ Type = 'Site'; Name = 'Demo & Test'; Url = 'https://intranet.example/sites/demo/'; ItemPath = ''; Inheritance = 'Custom'; Details = '' }
    $record = [pscustomobject]@{ Info = $group; Roles = @('Full Control', 'Limited Access'); GivenThrough = 'Explicit' }
    Write-PermissionObjectRows $null $null $custom @($record) $false
    $empty = [pscustomobject]@{ Type = 'List'; Name = 'Sharing Links'; Url = 'https://intranet.example/sites/demo/Sharing Links/'; ItemPath = ''; Inheritance = 'Custom'; Details = '' }
    Write-PermissionObjectRows $null $null $empty @() $false
    Close-MatrixWorkbook $script:MatrixBook
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($script:MatrixFiles[0])
    try {
        $entry = $zip.GetEntry('xl/worksheets/sheet1.xml')
        $reader = New-Object System.IO.StreamReader($entry.Open())
        $xml = $reader.ReadToEnd()
        $reader.Dispose()
        $sheetDoc = New-Object System.Xml.XmlDocument
        $sheetDoc.LoadXml($xml)
        $wbEntry = $zip.GetEntry('xl/workbook.xml')
        $reader2 = New-Object System.IO.StreamReader($wbEntry.Open())
        $wbXml = $reader2.ReadToEnd()
        $reader2.Dispose()
        if ($wbXml -notmatch 'name="Data"') { throw '工作表名稱不是 Data。' }
        if ($xml -notmatch 'Demo &amp; Test') { throw 'XML 跳脫失敗。' }
        if ($xml -notmatch '>X<') { throw '權限標記 X 不存在。' }
        if ($xml -notmatch 'This object has no permissions\.') { throw '無權限說明不存在。' }
        if ($xml -notmatch 'Inherited') { throw '繼承列不存在。' }
        if ($xml -match 'Limited Access') { throw '未勾選的權限等級不應寫入儲存格。' }
    }
    finally { $zip.Dispose() }
    if (-not $script:MatrixSkippedRoles.ContainsKey('Limited Access')) { throw '未勾選的權限等級應記錄警告。' }
    Remove-Item -LiteralPath $script:MatrixFiles[0] -Force -ErrorAction SilentlyContinue
    Write-Output 'MATRIX_SELFTEST_OK'
}