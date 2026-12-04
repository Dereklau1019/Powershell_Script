# Runspace/SiteAuthWorker.ps1
# 以目前 Windows 帳戶驗證網站，並回傳文件庫與權限等級。
# 依賴 Runspace 變數：syncHash、authSiteUrl、authDllClient、authDllRuntime。

$ErrorActionPreference = 'Stop'
function Write-AuthLog([string]$Message, [string]$Level) {
    if (-not $Level) { $Level = 'INFO' }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    [void]$syncHash.LogLines.Add($line)
}
function Get-ErrorChain($errorRecord) {
    $parts = New-Object System.Collections.Generic.List[string]
    $ex = $null
    if ($errorRecord -and $errorRecord.Exception) { $ex = $errorRecord.Exception }
    while ($null -ne $ex) {
        $text = [string]$ex.Message
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $trim = $text.Trim()
            if (-not $parts.Contains($trim)) { [void]$parts.Add($trim) }
        }
        $ex = $ex.InnerException
    }
    if ($parts.Count -eq 0) { return '無法連接網站。' }
    return ($parts -join ' ')
}
function Import-CsomAssembly([string]$Path) {
    Add-TrustedCsomAssembly -Path $Path -LogCommand 'Write-AuthLog'
}
$ctx = $null
try {
    $syncHash.StatusMessage = '正在驗證網站連線...'
    $syncHash.ProgressIndeterminate = $true
    Write-AuthLog ("開始驗證：" + $authSiteUrl + "（目前 Windows 帳戶）") 'INFO'
    Assert-MatchingCsomVersion $authDllRuntime $authDllClient 'Write-AuthLog'
    Import-CsomAssembly $authDllRuntime
    Import-CsomAssembly $authDllClient
    $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($authSiteUrl)
    $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    $ctx.RequestTimeout = 120000
    $web = $ctx.Web
    $ctx.Load($web)
    $ctx.Load($web.Lists)
    $ctx.Load($web.RoleDefinitions)
    $ctx.ExecuteQuery()
    $account = ''
    try {
        $ctx.Load($web.CurrentUser)
        $ctx.ExecuteQuery()
        $account = [string]$web.CurrentUser.LoginName
    } catch { $account = '' }
    $titles = New-Object System.Collections.Generic.List[string]
    foreach ($list in $web.Lists) {
        $template = 0
        try { $template = [int]$list.BaseTemplate } catch { $template = 0 }
        $hidden = $false
        try { $hidden = [bool]$list.Hidden } catch { $hidden = $false }
        if ($template -ne 101 -or $hidden) { continue }
        $name = [string]$list.Title
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        [void]$titles.Add($name.Trim())
    }
    $ordered = New-Object System.Collections.Generic.List[string]
    foreach ($name in @($titles | Sort-Object -Unique)) {
        if (-not [string]::IsNullOrWhiteSpace([string]$name)) { [void]$ordered.Add([string]$name) }
    }
    $roles = New-Object System.Collections.Generic.List[string]
    foreach ($definition in $web.RoleDefinitions) {
        $roleName = ''
        try { $roleName = [string]$definition.Name } catch { $roleName = '' }
        if ([string]::IsNullOrWhiteSpace($roleName)) { continue }
        if ($roleName.StartsWith('System.')) { continue }
        [void]$roles.Add($roleName.Trim())
    }
    $siteTitle = [string]$web.Title
    if ([string]::IsNullOrWhiteSpace($siteTitle)) { $siteTitle = [string]$authSiteUrl }
    $syncHash.AuthResult = @{
        Ok = $true
        SiteUrl = [string]$authSiteUrl
        SiteTitle = $siteTitle
        Account = $account
        Libraries = $ordered
        RoleDefinitions = $roles
    }
    $syncHash.AuthMessage = '驗證成功'
    $syncHash.AuthState = 'Succeeded'
    $syncHash.StatusMessage = '驗證成功'
    $syncHash.ProgressIndeterminate = $false
    Write-AuthLog ("驗證成功：" + $siteTitle + "；帳戶：" + $account + "；文件庫：" + $ordered.Count) 'SUCCESS'
}
catch {
    $message = Get-ErrorChain $_
    $syncHash.AuthResult = @{ Ok = $false; SiteUrl = [string]$authSiteUrl; Libraries = (New-Object System.Collections.Generic.List[string]) }
    $syncHash.AuthMessage = $message
    $syncHash.AuthState = 'Failed'
    $syncHash.StatusMessage = '驗證失敗'
    $syncHash.ProgressIndeterminate = $false
    Write-AuthLog ("驗證失敗：" + $message) 'ERROR'
}
finally {
    if ($ctx) { try { $ctx.Dispose() } catch {} }
}
