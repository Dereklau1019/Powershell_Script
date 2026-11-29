# ==================================================================================
# 腳本名稱：SharePoint 網站群組權限掃描工具
# 功能說明：自動遍歷指定的 SharePoint Site URLs，抓取各群組的成員清單及權限等級並匯出 CSV。
# ==================================================================================

# 1. 載入 SharePoint CSOM 必要元件 (DLLs)
# 請確保路徑正確，若環境為 SharePoint 2016/2019/Online 路徑可能略有不同
$dllPaths = @(
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.dll",
    "C:\Program Files\Common Files\microsoft shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.Client.Runtime.dll"
)

foreach ($path in $dllPaths) {
    if (Test-Path $path) {
        Add-Type -Path $path
    }
    else {
        Write-Error "找不到 DLL 文件: $path"
        return
    }
}

# 2. 設定參數與路徑
$siteUrls = @(
    "http://ishare02.mtr.com.hk/s/dmdiv"
)

$outputFolder = "D:\PI2023036\SiteGroupPermission"
$dateSuffix = Get-Date -Format "yyyyMMdd"

# 確保輸出資料夾存在
if (!(Test-Path -Path $outputFolder)) {
    New-Item -ItemType Directory -Path $outputFolder | Out-Null
}

# 3. 定義核心處理 Function
function Get-SharePointGroupReport {
    param(
        [Parameter(Mandatory = $true)]$webUrl,
        [Parameter(Mandatory = $true)]$csvPath
    )

    try {
        Write-Host "🔍 正在處理網站: $webUrl" -ForegroundColor Cyan

        # 初始化客戶端內容
        $ctx = New-Object Microsoft.SharePoint.Client.ClientContext($webUrl)
        $ctx.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

        $web = $ctx.Web
        # 批量載入 Web 屬性、群組（含成員）及角色分配（權限）
        $ctx.Load($web)
        $ctx.Load($web.SiteGroups)
        $ctx.Load($web.SiteGroups, "Include(Title,Description,Users,Id,IsHiddenInUI)")
        $ctx.Load($web.RoleAssignments, "Include(Member,RoleDefinitionBindings)")
        $ctx.ExecuteQuery()

        $results = New-Object System.Collections.Generic.List[PSObject]

        # 遍歷網站中的每一個群組
        foreach ($group in $web.SiteGroups) {
            
            # A. 提取成員清單（以分號分隔）
            $memberNames = "<Empty>"
            if ($group.Users.Count -gt 0) {
                $memberNames = ($group.Users | ForEach-Object { $_.LoginName }) -join "; "
            }

            # B. 查找該群組對應的權限級別 (Role Definitions)
            # 在 RoleAssignments 中尋找 Member Id 等於目前 Group Id 的項目
            $permissionStr = "<No Direct Permissions>"
            $matchedAssignment = $web.RoleAssignments | Where-Object { $_.Member.Id -eq $group.Id }

            if ($null -ne $matchedAssignment) {
                $roleNames = $matchedAssignment.RoleDefinitionBindings | ForEach-Object { $_.Name }
                if ($roleNames) {
                    $permissionStr = $roleNames -join "; "
                }
            }

            # C. 封裝成對象
            $row = [PSCustomObject]@{
                ScanDate         = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                SiteUrl          = $web.Url
                SiteTitle        = $web.Title
                GroupName        = $group.Title
                GroupDescription = $group.Description
                GroupMembers     = $memberNames
                GroupPermissions = $permissionStr
                IsHiddenInUI     = $group.IsHiddenInUI
            }
            $results.Add($row)
        }

        # 一次性匯出 CSV (效能較好)
        $results | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Force
        
        Write-Host "✅ 完成網站: $webUrl (找到 $($results.Count) 個群組)" -ForegroundColor Green

    }
    catch {
        Write-Host "❌ 處理 $webUrl 時發生錯誤: $($_.Exception.Message)" -ForegroundColor Red
    }
    finally {
        if ($ctx) { $ctx.Dispose() }
    }
}

# 4. 主程序執行
foreach ($siteUrl in $siteUrls) {
    # 格式化文件名：移除 URL 不合法字符
    $cleanSiteName = ($siteUrl.Replace("http://", "").Replace("https://", "").Replace("/", "_")).Trim("_")
    $outputCsv = Join-Path $outputFolder ("Report_GroupPermission_{0}_{1}.csv" -f $cleanSiteName, $dateSuffix)

    Get-SharePointGroupReport -webUrl $siteUrl -csvPath $outputCsv
}