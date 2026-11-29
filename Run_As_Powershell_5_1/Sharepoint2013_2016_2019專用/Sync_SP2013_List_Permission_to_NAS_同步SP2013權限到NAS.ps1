# ---------------------------------------------------------------------------
# Script: Sync_SP2013_List_Permission_to_NAS.ps1
# Version: 2.4.0 (Enhanced Filter Settings)
# Description: Sync SharePoint 2013 Permissions to NAS with selective syncing
# ---------------------------------------------------------------------------

# ==========================================
# 1. Base Configurations
# ==========================================
$defaultSP2013Url = "http://ishare02.mtr.com.hk/s/cop/arch"
$defaultNASPath = "\\10.247.16.139\poccwp\Insight Testing\s\cop\arch_Sync_Test"
$csomPath = "\\TWDISHA102V\Shared\Latest Script\ISAPI_DLL"
$ADGroupPrefix = "CWP_s_cop_env_"
# NEW VARIABLE: Selection for what to sync
# Options: "All", "Library", "List"
$SyncModeConfig = "List" 

# ==========================================
# 2. Load SharePoint CSOM
# ==========================================
try {
    Add-Type -Path "$csomPath\Microsoft.SharePoint.Client.dll"
    Add-Type -Path "$csomPath\Microsoft.SharePoint.Client.Runtime.dll"
}
catch {
    Write-Error "❌ Failed to load SharePoint CSOM DLLs from $csomPath"
    exit 1
}

# ==========================================
# 3. Global Variables & Helper Logic
# ==========================================
$global:LogData = New-Object System.Collections.Generic.List[PSObject]

# Map the string config to the internal integer sType used by the logic
# 0 = All, 1 = Document Libraries (Template 101), -1 = Generic Lists
$global:syncType = switch ($SyncModeConfig) {
    "Library" { 1 }
    "List" { -1 }
    Default { 0 } # "All" or any other value defaults to everything
}

# ==========================================
# 4. Helper Functions
# ==========================================

# Standardized logging to console and CSV list
function Write-Log {
    param(
        $Action, $TargetName, $Status, $Message,
        $AccountName = "", $PermissionLevel = ""
    )

    $entry = [PSCustomObject]@{
        Time    = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        Action  = $Action
        Target  = $TargetName
        Status  = $Status
        Account = $AccountName
        Perm    = $PermissionLevel
        Message = $Message
    }

    $global:LogData.Add($entry)

    $line = "[{0}] {1} | {2}" -f $Status, $TargetName, $Message
    if ($AccountName) { $line += " ($AccountName)" }

    # Color-coded console output for better visibility during sync
    switch ($Status) {
        "Error" { Write-Host $line -ForegroundColor Red }
        "Warning" { Write-Host $line -ForegroundColor Yellow }
        "Success" { Write-Host $line -ForegroundColor Green }
        default { Write-Host $line }
    }
}

# Translates SharePoint Role Definitions to Windows FileSystem Rights
function Get-SPPermissionMapping {
    param([Microsoft.SharePoint.Client.RoleDefinitionBindingCollection]$RoleBindings)

    $roles = $RoleBindings | ForEach-Object { $_.Name }

    # Priority mapping: Full Control > Modify > Read
    if ($roles -contains "Full Control") { return "FullControl" }
    if ($roles -contains "Design" -or
        $roles -contains "Edit" -or
        $roles -contains "Manage Hierarchy") { return "Modify" }
    if ($roles -contains "Read" -or $roles -contains "View Only") {
        return "ReadAndExecute"
    }

    return "ReadAndExecute"
}

# ==========================================
# 5. ACL Sync Logic
# ==========================================

function Sync-AclIncremental {
    param($objectName, $sharePointObject, $targetPath, $context)

    try {
        if (-not (Test-Path -LiteralPath $targetPath)) {
            Write-Log "Skip" $objectName "Warning" "NAS path does not exist"
            return
        }

        $acl = Get-Acl $targetPath
        $modified = $false

        $context.Load($sharePointObject.RoleAssignments)
        $context.ExecuteQuery()

        foreach ($ra in $sharePointObject.RoleAssignments) {
            # 加載 Member 的詳細資訊以判斷類型
            $context.Load($ra.Member)
            $context.Load($ra.RoleDefinitionBindings)
            $context.ExecuteQuery()

            $loginName = $ra.Member.LoginName
            
            # 1. 移除 SharePoint 標籤前綴 (如 i:0#.w|)
            $rawAccount = if ($loginName.Contains("|")) {
                $loginName.Split("|")[-1]
            }
            else { $loginName }

            # 2. 判斷是否為 Group 並加上變數前綴
            # PrincipalType 8 代表 SharePoint Group
            $account = $rawAccount
            if ($ra.Member.PrincipalType -eq [Microsoft.SharePoint.Client.Utilities.PrincipalType]::SharePointGroup) {
                if ($rawAccount -notlike "$ADGroupPrefix*") {
                    $account = "$ADGroupPrefix$rawAccount"
                }
            }

            $fsRights = Get-SPPermissionMapping $ra.RoleDefinitionBindings

            try {
                $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
                    $account, $fsRights,
                    "ContainerInherit,ObjectInherit",
                    "None", "Allow"
                )

                $acl.AddAccessRule($rule)
                $modified = $true
                Write-Log "Add" $objectName "Success" "Permission applied" $account $fsRights
            }
            catch {
                Write-Log "Fail" $objectName "Error" "ACL apply failed (Check AD)" $account
            }
        }

        if ($modified) {
            Set-Acl -LiteralPath $targetPath -AclObject $acl
            Write-Log "Update" $objectName "Complete" "ACL written to NAS"
        }
    }
    catch {
        Write-Log "Error" $objectName "Failed" $_.Exception.Message
    }
}

# ==========================================
# 6. Main Process
# ==========================================

function Start-SyncProcess {
    param($siteUrl, $nasPath, $sType)

    Write-Host "`n=== SharePoint Permission Sync Started ===" -ForegroundColor Cyan
    Write-Host "Site : $siteUrl"
    Write-Host "NAS  : $nasPath"
    Write-Host "Mode : $SyncModeConfig"
    Write-Host "------------------------------------------"

    $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($siteUrl)

    try {
        $web = $ctx.Web
        # 額外加載 BaseType 和 BaseTemplate 以供精確過濾
        $ctx.Load($web)
        $ctx.Load($web.Lists)
        $ctx.ExecuteQuery()

        Write-Log "System" $web.Title "Connect" "Connected to SharePoint"

        $targetLists = $web.Lists | Where-Object {
            (-not $_.Hidden) -and (
                $sType -eq 0 -or # All
                ($sType -eq 1 -and (@(0, 2, 3, 4, 5) -notcontains $_.BaseType)) -or # Library 模式
                ($sType -eq -1 -and (@(0, 2, 3, 4, 5) -contains $_.BaseType))   # List 模式
            )
        }

        $total = $targetLists.Count
        $i = 0

        foreach ($list in $targetLists) {
            $i++
            # Visual Progress Bar in the console window
            Write-Progress -Activity "Syncing Permissions [$SyncModeConfig Mode]" `
                -Status "$i / $total : $($list.Title)" `
                -PercentComplete (($i / $total) * 100)

            # Sanitize folder names to prevent errors with illegal characters
            $safeTitle = $list.Title -replace '[\\\/:\*\?"<>|]', '_'
            $targetFolder = Join-Path $nasPath $safeTitle

            Write-Log "Process" $list.Title "Running" "Syncing item $i of $total"
            Sync-AclIncremental $list.Title $list $targetFolder $ctx
        }

        # Export all activities to a CSV report for audit purposes
        $logFile = Join-Path $nasPath "Sync_Report_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
        $global:LogData | Export-Csv $logFile -NoTypeInformation -Encoding UTF8

        Write-Host "`n✅ Sync Completed"
        Write-Host "📄 Log saved to: $logFile" -ForegroundColor Green
    }
    catch {
        Write-Error "❌ Fatal Error: $($_.Exception.Message)"
    }
    finally {
        if ($ctx) { $ctx.Dispose() }
        Write-Progress -Activity "Syncing Permissions" -Completed
    }
}

# ==========================================
# 7. Execution Entry Point
# ==========================================

# Using the variables defined in Section 1 and Section 3
Start-SyncProcess -siteUrl $defaultSP2013Url -nasPath $defaultNASPath -sType $global:syncType