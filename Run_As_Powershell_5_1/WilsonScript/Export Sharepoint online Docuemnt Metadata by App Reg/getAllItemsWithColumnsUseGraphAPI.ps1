# Load configuration from graph-config.json
$configPath = Join-Path $PSScriptRoot "graph-config.json"
$config = Get-Content $configPath | ConvertFrom-Json
$dateSuffix = Get-Date -Format "yyyyMMdd_HHmmss"

$tenantId = $config.tenantId
$clientId = $config.clientId
$clientSecret = $config.clientSecret
$outputFolderPath = "C:\Users\User\Desktop\Report\27082025"
$scope = $config.scope
$siteUrls = @("https://pg6t.sharepoint.com/sites/MTR-iShare-Dev","https://pg6t.sharepoint.com/sites/MTR-iShare-CommunicationSite")


function Log-Message($message, $level = "INFO", $color = "White") {
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formattedMessage = "[$timestamp] : [$level] : $message"
    Write-Host $formattedMessage -ForegroundColor $color
    Add-Content -Path $script:logFile -Value $formattedMessage -Encoding UTF8
}

function Escape-CsvValue($value) {
    if ($null -eq $value) { return "" }
    $escaped = $value.ToString().Replace('"', '""')
    if ($escaped -match '[,"\r\n]') {
        return '"' + $escaped + '"'
    }
    return $escaped
}

function Get-SiteIdentifier($path) {
    $trimmedUrl = $path.TrimEnd("/")
    $withoutProtocol = $trimmedUrl -replace "^https?://", ""
    $parts = $withoutProtocol -split "/"
    if ($parts.Count -ge 2) {
        return ($parts[-2] + "_" + $parts[-1]) -replace "[^a-zA-Z0-9]", "_"
    }
    elseif ($parts.Count -eq 1) {
        return $parts[0] -replace "[^a-zA-Z0-9]", "_"
    }
    else {
        return "invalid_url"
    }
}

# Function to get access token using client credentials
function Get-AccessToken {
    param(
        [string]$TenantId,
        [string]$ClientId,
        [string]$ClientSecret,
        [string]$Scope
    )
    
    $tokenUrl = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
    
    $body = @{
        grant_type    = "client_credentials"
        client_id     = $ClientId
        client_secret = $ClientSecret
        scope         = $Scope
    }
    
    try {
        $response = Invoke-RestMethod -Method Post -Uri $tokenUrl -Body $body -ContentType "application/x-www-form-urlencoded"
        return $response.access_token
    }
    catch {
        Write-Error "Failed to get access token: $_"
        exit 1
    }
}

# Function to get site ID from site URL
function Get-SiteId {
    param(
        [string]$SiteUrl,
        [string]$AccessToken
    )
    
    # Extract hostname and site path from URL
    $uri = [System.Uri]$SiteUrl
    $hostname = $uri.Host
    $sitePath = $uri.AbsolutePath
    
    $graphUrl = "https://graph.microsoft.com/v1.0/sites/${hostname}:${sitePath}"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Get -Uri $graphUrl -Headers $headers
        return $response.id
    }
    catch {
        Write-Error "Failed to get site ID: $_"
        exit 1
    }
}

# Function to get list ID from list name
function Get-ListId {
    param(
        [string]$SiteId,
        [string]$ListName,
        [string]$AccessToken
    )
    
    $graphUrl = "https://graph.microsoft.com/v1.0/sites/$SiteId/lists"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Get -Uri $graphUrl -Headers $headers
        $list = $response.value | Where-Object { $_.displayName -eq $ListName }
        
        if ($null -eq $list) {
            Write-Error "List '$ListName' not found"
            exit 1
        }
        
        return $list.id
    }
    catch {
        Write-Error "Failed to get list ID: $_"
        exit 1
    }
}

# Function to get list columns
function Get-ListColumns {
    param(
        [string]$SiteId,
        [string]$ListId,
        [string]$AccessToken
    )
    
    $graphUrl = "https://graph.microsoft.com/v1.0/sites/$SiteId/lists/$ListId/columns"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    try {
        $response = Invoke-RestMethod -Method Get -Uri $graphUrl -Headers $headers
        return $response.value #| Where-Object { -not $_.hidden }
    }
    catch {
        Write-Error "Failed to get columns: $_"
        exit 1
    }
}

# Function to get all list items with pagination
function Get-AllListItems {
    param(
        [string]$SiteId,
        [string]$ListId,
        [string]$AccessToken,
        [array]$Columns
    )
    
    $allItems = @()
    $selectFields = ($Columns | ForEach-Object { $_.name }) -join ","
    $graphUrl = "https://graph.microsoft.com/v1.0/sites/$SiteId/lists/$ListId/items?`$expand=fields&`$select=id,fields&`$top=200"
    
    $headers = @{
        "Authorization" = "Bearer $AccessToken"
        "Content-Type"  = "application/json"
    }
    
    do {
        try {
            $response = Invoke-RestMethod -Method Get -Uri $graphUrl -Headers $headers
            $allItems += $response.value
            
            if ($response.'@odata.nextLink') {
                $graphUrl = $response.'@odata.nextLink'
                Write-Host "Retrieved $($allItems.Count) items so far..." -ForegroundColor Yellow
            }
            else {
                $graphUrl = $null
            }
        }
        catch {
            Write-Error "Failed to get items: $_"
            exit 1
        }
    } while ($graphUrl)
    
    return $allItems
}
# Function to get all Document Libraries in a Site
function Get-DocumentLibraries {
    param(
        [string]$SiteId,
        [string]$AccessToken
    )

    $graphUrl = "https://graph.microsoft.com/v1.0/sites/$SiteId/lists"
    $headers = @{ Authorization = "Bearer $AccessToken" }

    try {
        $response = Invoke-RestMethod -Method Get -Uri $graphUrl -Headers $headers
        # 只取 documentLibrary 的 list
        return $response.value | Where-Object { $_.list.template -eq "documentLibrary" }
    }
    catch {
        Write-Error "Failed to get document libraries: $_"
        return @()
    }
}

#============================================================
# Main Script
#============================================================
Write-Host "SharePoint Online Data Retrieval using Microsoft Graph API" -ForegroundColor Cyan
Write-Host "=" * 60

# 取得 AccessToken
$accessToken = Get-AccessToken -TenantId $tenantId -ClientId $clientId -ClientSecret $clientSecret -Scope $scope

foreach ($siteUrl in $siteUrls) {
    $script:logFile = Join-Path $outputFolderPath "ExportLog_$(($siteUrl -replace '[^a-zA-Z0-9]', '_'))_$dateSuffix.log"
    Log-Message "=== Starting site: $siteUrl ===" "INFO" "Cyan"
    Write-Host "`nProcessing Site: $siteUrl" -ForegroundColor Cyan

    $libCount = 0
    # 取得 SiteId
    $siteId = Get-SiteId -SiteUrl $siteUrl -AccessToken $accessToken

    # 取得所有 Document Libraries
    $libraries = Get-DocumentLibraries -SiteId $siteId -AccessToken $accessToken
    Write-Host "Found $($libraries.Count) Document Libraries in $siteUrl" -ForegroundColor Yellow

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    foreach ($lib in $libraries) {
    $libraryName = $lib.displayName

    Log-Message "Processing library: $($libraryName)" "INFO" "Magenta"
    $listId = $lib.id

    $folderName = Get-SiteIdentifier $siteUrl
    $folderPath = $outputFolderPath + "\" + $folderName
    $siteName = ($siteUrl -split "/")[-1]

    # Ensure the folder exists
    if (-not (Test-Path -Path $folderPath)) {
        New-Item -ItemType Directory -Path $folderPath | Out-Null
    }

    # === Export Section 修正版，加入 Version History ===
    $safeTitle  = $libraryName -replace '[\\\/:*?"<>|]', '_'
    $csvPath = Join-Path $folderPath "Report_${siteName}_${safeTitle}_$dateSuffix.csv"

    # 取欄位
    $columns = Get-ListColumns -SiteId $siteId -ListId $listId -AccessToken $accessToken
    Write-Host "  Columns: $($columns.Count)" -ForegroundColor Yellow

    # 從 columns 取出 InternalName
    $fieldNames = $columns | ForEach-Object { $_.name }
    if (-not $fieldNames -or $fieldNames.Count -eq 0) {
        Log-Message "No target fields found in library $($libraryName), skipping" "WARNING" "Yellow"
        continue   # <-- 修正 return → continue
    }

    # Prepare the header
    $header = @("Export Time", "ItemID", "SiteUrl", "VersionLabel") + $fieldNames
    Set-Content -Path $csvPath -Value ($header -join ",") -Encoding UTF8

    Write-Host "`nProcessing Library: $libraryName" -ForegroundColor Green

    # 取資料
    $items = Get-AllListItems -SiteId $siteId -ListId $listId -AccessToken $accessToken -Columns $columns
    Write-Host "  Items: $($items.Count)" -ForegroundColor Yellow

    # 整理成輸出資料
    $lines = @()
    $libCount += $items.Count

    foreach ($item in $items) {
        # === 1. 先處理 Current version ===
        $line = @()
        $line += (Get-Date -Format "yyyy/MM/dd HH:mm:ss")  # Export Time
        $line += $item.id
        $line += $siteUrl
        $line += "Current"

            foreach ($field in $fieldNames) {
                $value = ""

                if ($item.fields.PSObject.Properties.Name -contains $field) {
                    $value = $item.fields.$field
                }

                # 處理空值
                if ($null -eq $value) {
                    $value = ""
                }

                # 處理複雜型別（People, MultiChoice, Lookup）
                if ($value -is [System.Collections.IEnumerable] -and $value -isnot [string]) {
                    try {
                        $value = ($value | ConvertTo-Json -Compress)
                    } catch {
                        $value = ""
                    }
                }

                $line += Escape-CsvValue $value
            }

        $lines += ($line -join ",")
        
        # === 2. Version History（預留，可呼叫 Graph API 取版本資訊）===
        if ($IncludeVersions) {
            $versions = Get-ItemVersions -SiteId $siteId -ListId $listId -ItemId $item.id -AccessToken $accessToken
            $count = 0
            foreach ($version in $versions) {
                if ($null -ne $VersionsLimit -and $count -ge $VersionsLimit) { break }
                $count++

                $lineVer = @()
                $lineVer += (Get-Date -Format "yyyy/MM/dd HH:mm:ss")
                $lineVer += $item.id
                $lineVer += $siteUrl
                $lineVer += $version.versionLabel

                foreach ($field in $fieldNames) {
                    $value = if ($version.fields.PSObject.Properties.Name -contains $field) { 
                        $version.fields.$field 
                    } elseif ($item.fields.PSObject.Properties.Name -contains $field) {
                        $item.fields.$field
                    } else { "" }

                    if ($value -is [System.Collections.IEnumerable] -and $value -isnot [string]) {
                        $lineVer += (Escape-CsvValue ($value | ConvertTo-Json -Compress))
                    } else {
                        $lineVer += (Escape-CsvValue $value)
                    }
                }
                $lines += ($lineVer -join ",")
            }
        }
    }

    if ($lines.Count -gt 0) {
        Add-Content -Path $csvPath -Value ($lines -join "`r`n") -Encoding UTF8
    }

    Write-Host "  Exported to: $csvPath" -ForegroundColor Cyan
}

    $stopwatch.Stop()
    $elapsedMinutes = [math]::Round($stopwatch.Elapsed.TotalMinutes, 2)
    Log-Message "Finished exporting $($library.Title), total: $libCount items, duration: $elapsedMinutes minutes, item per min: $([math]::Round($libCount/$elapsedMinutes, 2)), file: $csvPath" "SUCCESS" "Cyan"
}

Log-Message "All Sites & Libraries processed successfully!" "INFO" "Green"