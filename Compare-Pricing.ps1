<#
.SYNOPSIS
    Compares VM pricing across different Azure regions
.DESCRIPTION
    This script takes a list of VM sizes and Azure regions, then retrieves pricing information
    and displays it in a table format with VM sizes as rows and regions as columns.
.PARAMETER VMSizes
    Array of VM size names (e.g., 'Standard_B1s', 'Standard_D2s_v3'). If omitted, all VM sizes are compared.
.PARAMETER Regions
    Array of Azure region names (e.g., 'eastus', 'westus2', 'northeurope')
.PARAMETER ExportToExcel
    Switch parameter to export results to an Excel file (requires ImportExcel module)
.EXAMPLE
    .\Compare-Pricing.ps1 -VMSizes @('Standard_B1s', 'Standard_D2s_v3') -Regions @('eastus', 'westus2')
.EXAMPLE
    .\Compare-Pricing.ps1 -VMSizes @('Standard_B1s', 'Standard_D2s_v3') -Regions @('eastus', 'westus2') -ExportToExcel
#>

param(
    [Parameter(Mandatory = $false)]
    [string[]]$VMSizes,
    
    [Parameter(Mandatory = $true)]
    [string[]]$Regions,
    
    [Parameter(Mandatory = $false)]
    [switch]$ExportToExcel
)

# Dracula color palette (ANSI RGB)
$draculaPurple  = "`e[38;2;189;147;249m"
$draculaCyan    = "`e[38;2;139;233;253m"
$draculaGreen   = "`e[38;2;80;250;123m"
$draculaYellow  = "`e[38;2;241;250;140m"
$draculaOrange  = "`e[38;2;255;184;108m"
$draculaPink    = "`e[38;2;255;121;198m"
$draculaRed     = "`e[38;2;255;85;85m"
$draculaComment = "`e[38;2;98;114;164m"
$draculaFg      = "`e[38;2;248;248;242m"
$reset          = "`e[0m"

# Function to get all VM pricing data from Azure Retail Prices API with caching
function Get-AllVMPricing {
    param(
        [string[]]$VMSizes,
        [string[]]$Regions
    )
    
    try {
        # Define cache file path
        $cacheDir = Join-Path $PSScriptRoot "Cache"
        $cacheFile = Join-Path $cacheDir "VM-Pricing-Cache.json"
        
        # Create cache directory if it doesn't exist
        if (-not (Test-Path $cacheDir)) {
            New-Item -ItemType Directory -Path $cacheDir -Force | Out-Null
        }
        
        # Check if cache file exists and is less than 24 hours old
        $useCache = $false
        if (Test-Path $cacheFile) {
            $cacheAge = (Get-Date) - (Get-Item $cacheFile).LastWriteTime
            if ($cacheAge.TotalHours -lt 24) {
                Write-Host "${draculaCyan}`nCached pricing data is available (age: $([math]::Round($cacheAge.TotalHours, 1)) hours).${reset}"
                $cacheChoice = Read-Host "Use cached data? (Y/n)"
                if ($cacheChoice -eq '' -or $cacheChoice -match '^[Yy]') {
                    $useCache = $true
                }
            } else {
                Write-Host "${draculaYellow}Cache expired (age: $([math]::Round($cacheAge.TotalHours, 1)) hours), refreshing data...${reset}"
            }
        } else {
            Write-Host "${draculaYellow}No cache found, fetching fresh pricing data...${reset}"
        }
        
        $allPricing = @()
        
        if ($useCache) {
            # Load from cache
            Write-Host "${draculaCyan}Loading pricing data from cache...${reset}"
            $cacheData = Get-Content $cacheFile -Raw | ConvertFrom-Json
            $allPricing = $cacheData
        } else {
            # Fetch fresh data from API
            Write-Host "${draculaYellow}Fetching all VM pricing data from Azure API...${reset}"
            
            # Azure Retail Prices API endpoint
            $apiUrl = "https://prices.azure.com/api/retail/prices"
            
            # Filter for Virtual Machines with consumption pricing
            $filter = "serviceName eq 'Virtual Machines' and priceType eq 'Consumption'"
            $uri = "$apiUrl" + "?`$filter=$filter"
            
            $nextLink = $uri
            $pageCount = 0
            
            do {
                $pageCount++
                Write-Host "${draculaComment}Fetching page $pageCount...${reset}"
                
                $response = Invoke-RestMethod -Uri $nextLink -Method Get
                $allPricing += $response.Items
                $nextLink = $response.NextPageLink
                
                # Small delay to avoid rate limiting
                Start-Sleep -Milliseconds 50
            } while ($nextLink)
            
            Write-Host "${draculaGreen}Retrieved $($allPricing.Count) pricing records${reset}"
            
            # Save to cache
            Write-Host "${draculaCyan}Saving pricing data to cache...${reset}"
            $allPricing | ConvertTo-Json -Depth 10 | Out-File $cacheFile -Encoding UTF8
            Write-Host "${draculaGreen}Cache saved to: $cacheFile${reset}"
        }
        
        # Filter for requested regions (and VM sizes if specified)
        Write-Host "${draculaYellow}Filtering for requested VM sizes and regions...${reset}"
        
        if ($VMSizes) {
            $filteredPricing = $allPricing | Where-Object {
                $_.armSkuName -in $VMSizes -and $_.armRegionName -in $Regions
            }
        } else {
            $filteredPricing = $allPricing | Where-Object {
                $_.armRegionName -in $Regions -and $_.armSkuName
            }
        }
        
        Write-Host "${draculaGreen}Found $($filteredPricing.Count) matching pricing records${reset}"
        
        return $filteredPricing
    }
    catch {
        Write-Error "Failed to fetch pricing data: $($_.Exception.Message)"
        return @()
    }
}

# Function to process pricing data for a specific VM size and region
function Get-ProcessedPricing {
    param(
        [object[]]$AllPricingData,
        [string]$VMSize,
        [string]$Region
    )
    
    # Find matching pricing records
    $matchingItems = $AllPricingData | Where-Object {
        $_.armSkuName -eq $VMSize -and $_.armRegionName -eq $Region
    }
    
    if ($matchingItems.Count -gt 0) {
        # Prefer Windows pricing if available
        $item = $matchingItems | Where-Object { $_.productName -like "*Windows*" } | Select-Object -First 1
        
        if (-not $item) {
            # If no Windows pricing found, get the first available
            $item = $matchingItems | Select-Object -First 1
        }
        
        return [PSCustomObject]@{
            VMSize = $VMSize
            Region = $Region
            Price = $item.unitPrice
            Currency = $item.currencyCode
            Unit = $item.unitOfMeasure
            ProductName = $item.productName
        }
    }
    else {
        return [PSCustomObject]@{
            VMSize = $VMSize
            Region = $Region
            Price = "N/A"
            Currency = "N/A"
            Unit = "N/A"
            ProductName = "N/A"
        }
    }
}

# Main execution
Write-Host "${draculaYellow}Retrieving VM pricing information...${reset}"

$needsAllSizesConfirmation = $false

if (-not $VMSizes) {
    $vmSizeInput = Read-Host "Enter VM size(s) to compare (comma-separated). Leave blank to compare all"
    if ($vmSizeInput) {
        $VMSizes = $vmSizeInput -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    } else {
        $needsAllSizesConfirmation = $true
    }
}

# Fetch all pricing data once
$allPricingData = Get-AllVMPricing -VMSizes $VMSizes -Regions $Regions

if ($allPricingData.Count -eq 0) {
    Write-Error "No pricing data retrieved. Exiting."
    exit 1
}

# If no VM sizes specified, derive all unique VM sizes from the pricing data
if (-not $VMSizes) {
    $VMSizes = $allPricingData | Select-Object -ExpandProperty armSkuName -Unique | Sort-Object
    Write-Host "${draculaOrange}No VM sizes specified. Found $($VMSizes.Count) unique VM sizes across $($Regions.Count) region(s).${reset}"
    Write-Host "${draculaOrange}Comparing all of them may take a long time.${reset}"
    if ($needsAllSizesConfirmation) {
        $confirm = Read-Host "You did not provide any VM sizes. Continue with all $($VMSizes.Count) VM sizes? (y/N)"
        if ($confirm -notmatch '^[Yy]') {
            Write-Host "${draculaYellow}Aborted.${reset}"
            exit 0
        }
    }
}

# Process pricing data for each VM size and region combination
Write-Host "${draculaYellow}`nProcessing pricing data...${reset}"
$pricingData = @()

foreach ($vmSize in $VMSizes) {
    Write-Host "${draculaGreen}Processing VM Size: $vmSize${reset}"
    
    foreach ($region in $Regions) {
        $pricing = Get-ProcessedPricing -AllPricingData $allPricingData -VMSize $vmSize -Region $region
        $pricingData += $pricing
    }
}

# Create pivot table format
Write-Host "${draculaYellow}`nCreating comparison table...${reset}"

$pivotTable = @()

foreach ($vmSize in $VMSizes) {
    $row = [PSCustomObject]@{
        'VM Size' = $vmSize
    }
    
    # Get all prices for this VM size to find the minimum and maximum
    $vmPrices = $pricingData | Where-Object { $_.VMSize -eq $vmSize -and $_.Price -ne "N/A" -and $_.Price -ne "Error" }
    $minPrice = $null
    $maxPrice = $null
    if ($vmPrices.Count -gt 0) {
        $minPrice = ($vmPrices | Measure-Object -Property Price -Minimum).Minimum
        $maxPrice = ($vmPrices | Measure-Object -Property Price -Maximum).Maximum
    }
    
    foreach ($region in $Regions) {
        $priceInfo = $pricingData | Where-Object { $_.VMSize -eq $vmSize -and $_.Region -eq $region }
        if ($priceInfo.Price -eq "N/A" -or $priceInfo.Price -eq "Error") {
            $row | Add-Member -NotePropertyName $region -NotePropertyValue $priceInfo.Price
        } else {
            $formattedPrice = "$($priceInfo.Currency) $($priceInfo.Price)"
            
            # Highlight the lowest price in green and the highest in red
            if ($minPrice -ne $null -and $priceInfo.Price -eq $minPrice) {
                $formattedPrice = "${draculaGreen}$formattedPrice${reset}"
            }
            elseif ($maxPrice -ne $null -and $priceInfo.Price -eq $maxPrice -and $minPrice -ne $maxPrice) {
                $formattedPrice = "${draculaRed}$formattedPrice${reset}"
            }
            
            $row | Add-Member -NotePropertyName $region -NotePropertyValue $formattedPrice
        }
    }
    
    $pivotTable += $row
}

# Display the results
Write-Host "${draculaPink}`n=== VM Pricing Comparison ===${reset}"
Write-Host "${draculaComment}Prices are per hour in consumption (pay-as-you-go) model${reset}"
Write-Host "${draculaGreen}Green = lowest price${reset} ${draculaComment}|${reset} ${draculaRed}Red = highest price${reset}`n"

$PSStyle.Formatting.TableHeader = $draculaCyan
$pivotTable | Format-Table -AutoSize

# Display summary
Write-Host "${draculaPink}`n=== Summary ===${reset}"
Write-Host "${draculaFg}VM Sizes analyzed: $($VMSizes.Count)${reset}"
Write-Host "${draculaFg}Regions analyzed: $($Regions.Count)${reset}"
Write-Host "${draculaFg}Total price points: $($pricingData.Count)${reset}"

$successfulQueries = ($pricingData | Where-Object { $_.Price -ne "N/A" -and $_.Price -ne "Error" }).Count
Write-Host "${draculaGreen}Successful queries: $successfulQueries${reset}"

$failedQueries = ($pricingData | Where-Object { $_.Price -eq "N/A" -or $_.Price -eq "Error" }).Count
if ($failedQueries -gt 0) {
    Write-Host "${draculaRed}Failed queries: $failedQueries${reset}"
}

# Export to CSV option (conditional)
if ($ExportToExcel) {
    if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
        Write-Error "ImportExcel module is required for Excel export. Install with: Install-Module -Name ImportExcel -Scope CurrentUser"
        exit 1
    }

    try {
        Import-Module ImportExcel -ErrorAction Stop
    } catch {
        Write-Error "Failed to load ImportExcel module: $($_.Exception.Message)"
        exit 1
    }

    $exportPath = Join-Path $PSScriptRoot "VM-Pricing-Comparison-$(Get-Date -Format 'yyyyMMdd-HHmmss').xlsx"
    $pivotTable | Export-Excel -Path $exportPath -WorksheetName "Pricing" -AutoSize -FreezeTopRow
    Write-Host "${draculaGreen}Results exported to: $exportPath${reset}"
}
