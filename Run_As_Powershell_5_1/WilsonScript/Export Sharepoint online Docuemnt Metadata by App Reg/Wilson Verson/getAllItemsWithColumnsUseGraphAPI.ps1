# Load configuration from graph-config.json
$configPath = Join-Path $PSScriptRoot "graph-config.json"
$config = Get-Content $configPath | ConvertFrom-Json

$tenantId = $config.tenantId
$clientId = $config.clientId
$clientSecret = $config.clientSecret
$siteUrl = $config.sharePointSiteUrl
$libraryName = $config.sharePointDocument
$scope = $config.scope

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
        return $response.value | Where-Object { -not $_.hidden }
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

# Main script execution
Write-Host "SharePoint Online Data Retrieval using Microsoft Graph API" -ForegroundColor Cyan
Write-Host "=" * 60

# Get access token
Write-Host "`nGetting access token..." -ForegroundColor Yellow
$accessToken = Get-AccessToken -TenantId $tenantId -ClientId $clientId -ClientSecret $clientSecret -Scope $scope
Write-Host "Access token obtained successfully" -ForegroundColor Green

# Get site ID
Write-Host "`nGetting site ID for: $siteUrl" -ForegroundColor Yellow
$siteId = Get-SiteId -SiteUrl $siteUrl -AccessToken $accessToken
Write-Host "Site ID: $siteId" -ForegroundColor Green

# Get list ID
Write-Host "`nGetting list ID for: $libraryName" -ForegroundColor Yellow
$listId = Get-ListId -SiteId $siteId -ListName $libraryName -AccessToken $accessToken
Write-Host "List ID: $listId" -ForegroundColor Green

# Get columns
Write-Host "`nRetrieving columns from $libraryName..." -ForegroundColor Yellow
$columns = Get-ListColumns -SiteId $siteId -ListId $listId -AccessToken $accessToken
Write-Host "Found $($columns.Count) displayable columns" -ForegroundColor Cyan

# Display column names
Write-Host "`nColumns that will be retrieved:" -ForegroundColor Yellow
$columns | ForEach-Object {
    Write-Host "  - $($_.displayName) (Internal: $($_.name))"
}

# Get all items
Write-Host "`nRetrieving all items from $libraryName..." -ForegroundColor Yellow
$allItems = Get-AllListItems -SiteId $siteId -ListId $listId -AccessToken $accessToken -Columns $columns
Write-Host "Found $($allItems.Count) items" -ForegroundColor Green

# Process items
$itemsData = @()
$counter = 0

foreach ($item in $allItems) {
    $counter++
    Write-Progress -Activity "Processing items" -Status "Item $counter of $($allItems.Count)" -PercentComplete (($counter / $allItems.Count) * 100)
    
    $itemData = [PSCustomObject]@{
        "ID" = $item.id
    }
    
    # Add all field values
    foreach ($column in $columns) {
        $columnName = $column.name
        $columnDisplayName = $column.displayName
        
        # Skip if property already exists
        if ($itemData.PSObject.Properties.Name -contains $columnDisplayName) {
            $columnDisplayName = "${columnDisplayName}_$columnName"
        }
        
        if ($item.fields.PSObject.Properties.Name -contains $columnName) {
            $value = $item.fields.$columnName
            
            # Handle different types of values
            if ($null -eq $value) {
                $itemData | Add-Member -NotePropertyName $columnDisplayName -NotePropertyValue ""
            }
            elseif ($value -is [System.Collections.IEnumerable] -and $value -isnot [string]) {
                $itemData | Add-Member -NotePropertyName $columnDisplayName -NotePropertyValue ($value | ConvertTo-Json -Compress)
            }
            else {
                $itemData | Add-Member -NotePropertyName $columnDisplayName -NotePropertyValue $value.ToString()
            }
        }
        else {
            $itemData | Add-Member -NotePropertyName $columnDisplayName -NotePropertyValue ""
        }
    }
    
    $itemsData += $itemData
}

Write-Progress -Activity "Processing items" -Completed

# Display sample data in console
Write-Host "`nSample of retrieved data (first 5 items):" -ForegroundColor Cyan
$itemsData | Select-Object -First 5 | Format-Table -AutoSize

# Export to CSV
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$csvPath = "SharePointItems_GraphAPI_$timestamp.csv"
$itemsData | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8

Write-Host "`nAll items with all columns exported to: $csvPath" -ForegroundColor Green
Write-Host "Total items exported: $($itemsData.Count)" -ForegroundColor Yellow

# Export to Excel if ImportExcel module is available
$excelPath = "SharePointItems_GraphAPI_$timestamp.xlsx"
if (Get-Module -ListAvailable -Name ImportExcel) {
    $itemsData | Export-Excel -Path $excelPath -AutoSize -TableName "SharePointData" -WorksheetName "All Items"
    Write-Host "Excel file also created: $excelPath" -ForegroundColor Green
}

# Create summary report
Write-Host "`n" + "=" * 60
Write-Host "SUMMARY REPORT" -ForegroundColor Cyan
Write-Host "=" * 60
Write-Host "Site URL: $siteUrl"
Write-Host "Library: $libraryName"
Write-Host "Total Items: $($allItems.Count)"
Write-Host "Total Columns: $($columns.Count)"
Write-Host "Export File: $csvPath"
Write-Host "Timestamp: $(Get-Date)"
Write-Host "`nScript completed successfully!" -ForegroundColor Green