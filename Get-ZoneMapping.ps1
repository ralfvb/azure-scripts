<#
.SYNOPSIS
    Gets Azure region information with logical-to-physical availability zone mappings.

.DESCRIPTION
    This script retrieves Azure region metadata (Geography, PairedRegion, PhysicalLocation, etc.)
    via Get-AzLocation, then fetches the subscription-specific logical-to-physical zone mappings
    via the Azure REST API (api-version 2022-12-01). The two datasets are joined into a single
    combined table with one row per region+zone combination.

    Note: Zone mappings are subscription-specific. Logical zone "1" in one subscription may map
    to a different physical zone than logical zone "1" in another subscription.

.EXAMPLE
    .\Get-ZoneMapping.ps1

.PARAMETER ExportToExcel
    Switch parameter to export results to an Excel file (requires ImportExcel module)
#>

param(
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
$reset          = "`e[0m"

# Ensure Azure context exists and a subscription is selected

$context = Get-AzContext
if (-not $context -or -not $context.Account) {
    Write-Host "${draculaRed}No Azure context found. Please run ${reset}${draculaCyan}Connect-AzAccount${reset}${draculaRed} before running this script.${reset}"
    exit 1
}

if (-not $context.Subscription) {
    Write-Host "${draculaRed}No subscription selected. Please run ${reset}${draculaCyan}Connect-AzAccount${reset}${draculaRed} and select a subscription before running this script.${reset}"
    exit 1
}

$subscriptionId = $context.Subscription.Id
Write-Host "${draculaPurple}Subscription: $($context.Subscription.Name) ($subscriptionId)${reset}"

# Check if cached data exists and prompt to reuse it
$useCache = $false
if ($script:cachedLocations -and $script:cachedRestLocations) {
    $cacheAge = (Get-Date) - $script:cachedAt
    Write-Host "${draculaCyan}`nCached data is available from a previous run (age: $([math]::Round($cacheAge.TotalMinutes, 1)) minutes).${reset}"
    $cacheChoice = Read-Host "Use cached data? (Y/n)"
    if ($cacheChoice -eq '' -or $cacheChoice -match '^[Yy]') {
        $useCache = $true
        Write-Host "${draculaGreen}Using cached data.${reset}"
    }
}

if (-not $useCache) {
    # Get region metadata from Get-AzLocation
    Write-Host "${draculaYellow}Fetching region metadata...${reset}"
    $script:cachedLocations = Get-AzLocation | Where-Object { $_.GeographyGroup -and $_.RegionType -eq 'Physical' }

    # Get zone mappings from REST API
    Write-Host "${draculaYellow}Fetching availability zone mappings from REST API...${reset}"
    $restResponse = Invoke-AzRestMethod -Path "/subscriptions/$subscriptionId/locations?api-version=2022-12-01" -Method GET

    if ($restResponse.StatusCode -ne 200) {
        Write-Error "REST API call failed with status $($restResponse.StatusCode): $($restResponse.Content)"
        exit 1
    }

    $script:cachedRestLocations = ($restResponse.Content | ConvertFrom-Json).value
    $script:cachedAt = Get-Date
}

$locations = $script:cachedLocations

# Prompt for geography or region filter
$geographies = $locations | Select-Object -ExpandProperty GeographyGroup -Unique | Sort-Object
Write-Host "${draculaCyan}`nAvailable geographies:${reset}"
for ($i = 0; $i -lt $geographies.Count; $i++) {
    Write-Host "  ${draculaCyan}[$($i + 1)]${reset} $($geographies[$i])"
}
Write-Host ""
$filter = Read-Host "Enter a geography number, geography name, or region name to filter (leave blank for all)"

$filterMessage = $null

if ($filter) {
    # Check if input is a number matching a geography index
    if ($filter -match '^\d+$' -and [int]$filter -ge 1 -and [int]$filter -le $geographies.Count) {
        $selectedGeo = $geographies[[int]$filter - 1]
        $filterMessage = "Filtering to geography: $selectedGeo"
        $locations = $locations | Where-Object { $_.GeographyGroup -eq $selectedGeo }
    }
    # Check if input matches a geography name (case-insensitive)
    elseif ($geographies -contains $filter) {
        $filterMessage = "Filtering to geography: $filter"
        $locations = $locations | Where-Object { $_.GeographyGroup -eq $filter }
    }
    # Check if input matches a geography name with wildcard
    elseif ($locations | Where-Object { $_.GeographyGroup -like "*$filter*" }) {
        $matchedGeos = ($locations | Where-Object { $_.GeographyGroup -like "*$filter*" } | Select-Object -ExpandProperty GeographyGroup -Unique) -join ', '
        $filterMessage = "Filtering to geographies: $matchedGeos"
        $locations = $locations | Where-Object { $_.GeographyGroup -like "*$filter*" }
    }
    # Otherwise try matching as a region name (and include paired regions)
    elseif ($locations | Where-Object { $_.Location -like "*$filter*" }) {
        $matchedLocations = $locations | Where-Object { $_.Location -like "*$filter*" }
        $pairedRegionNames = $matchedLocations | ForEach-Object { $_.PairedRegion.Name } | Where-Object { $_ }
        $allRegionNames = @($matchedLocations | Select-Object -ExpandProperty Location) + @($pairedRegionNames) | Select-Object -Unique
        $matchedRegions = ($allRegionNames | Sort-Object) -join ', '
        $filterMessage = "Filtering to regions: $matchedRegions"
        $locations = $locations | Where-Object { $_.Location -in $allRegionNames }
    }
    else {
        Write-Host "${draculaRed}No matching geography or region found for '$filter'. Showing all results.${reset}"
    }
}

$restLocations = $script:cachedRestLocations

# Build a lookup of zone mappings keyed by region name
$zoneMappingLookup = @{}
foreach ($restLoc in $restLocations) {
    if ($restLoc.availabilityZoneMappings) {
        $zoneMappingLookup[$restLoc.name] = $restLoc.availabilityZoneMappings
    }
}

Write-Host "${draculaGreen}Found zone mappings for $($zoneMappingLookup.Count) regions$(if ($filterMessage) { " ${draculaComment}|${reset} ${draculaGreen}$filterMessage" })${reset}"

# Build a lookup for physical location by region name (for paired region resolution)
$physicalLocationLookup = @{}
foreach ($loc in $locations) {
    $physicalLocationLookup[$loc.Location] = $loc.PhysicalLocation
}

# Dim "none" placeholder for empty values (Dracula comment gray)
$none = "${draculaComment}none${reset}"

# Join region metadata with zone mappings
$results = foreach ($loc in $locations) {
    $regionName = $loc.Location
    $pairedName = $loc.PairedRegion.Name
    $pairedPhysical = if ($pairedName) { $physicalLocationLookup[$pairedName] } else { $null }
    $baseProps = [ordered]@{
        Geography                    = if ($loc.GeographyGroup) { $loc.GeographyGroup } else { $none }
        Region                       = if ($regionName) { $regionName } else { $none }
        PhysicalLocation             = if ($loc.PhysicalLocation) { $loc.PhysicalLocation } else { $none }
        RegionCategory               = if ($loc.RegionCategory) { $loc.RegionCategory } else { $none }
        PairedRegion                 = if ($pairedName) { $pairedName } else { $none }
        PairedRegionPhysicalLocation = if ($pairedPhysical) { $pairedPhysical } else { $none }
    }

    $zoneMappings = $zoneMappingLookup[$regionName]
    if ($zoneMappings) {
        foreach ($zm in $zoneMappings) {
            [PSCustomObject]($baseProps + @{
                LogicalZone  = if ($zm.logicalZone) { $zm.logicalZone } else { $none }
                PhysicalZone = if ($zm.physicalZone) { $zm.physicalZone } else { $none }
            })
        }
    }
    else {
        [PSCustomObject]($baseProps + @{
            LogicalZone  = $none
            PhysicalZone = $none
        })
    }
}

$results = $results | Sort-Object Geography, Region, { if ($_.LogicalZone -match '^\d+$') { [int]$_.LogicalZone } else { [int]::MaxValue } }, PhysicalZone

# Display - split into Recommended and Other regions
$recommended = $results | Where-Object { $_.RegionCategory -eq 'Recommended' }
$other = $results | Where-Object { $_.RegionCategory -ne 'Recommended' }

# Set table header color to Dracula cyan/teal
$PSStyle.Formatting.TableHeader = $draculaCyan

# Drop RegionCategory column since the tables are already split by it
$displayProps = @('Geography', 'Region', 'PhysicalLocation', 'LogicalZone', 'PhysicalZone', 'PairedRegion', 'PairedRegionPhysicalLocation')

if ($recommended.Count -gt 0) {
    Write-Host "${draculaPink}`nRecommended Regions ($($recommended.Count) rows):${reset}"
    $recommended | Select-Object $displayProps | Format-Table -AutoSize
}

if ($other.Count -gt 0) {
    Write-Host "${draculaPink}Other Regions ($($other.Count) rows):${reset}"
    $other | Select-Object $displayProps | Format-Table -AutoSize
}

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

    $exportPath = Join-Path $PSScriptRoot "Zone-Mapping-$(Get-Date -Format 'yyyyMMdd-HHmmss').xlsx"

    $allSheet = $results | Select-Object Geography, Region, PhysicalLocation, LogicalZone, PhysicalZone, PairedRegion, PairedRegionPhysicalLocation, RegionCategory
    $allSheet | Export-Excel -Path $exportPath -WorksheetName "AllRegions" -AutoSize -FreezeTopRow -ClearSheet

    if ($recommended.Count -gt 0) {
        $recommended | Select-Object Geography, Region, PhysicalLocation, LogicalZone, PhysicalZone, PairedRegion, PairedRegionPhysicalLocation | Export-Excel -Path $exportPath -WorksheetName "Recommended" -AutoSize -FreezeTopRow
    }

    if ($other.Count -gt 0) {
        $other | Select-Object Geography, Region, PhysicalLocation, LogicalZone, PhysicalZone, PairedRegion, PairedRegionPhysicalLocation | Export-Excel -Path $exportPath -WorksheetName "Other" -AutoSize -FreezeTopRow
    }

    Write-Host "${draculaGreen}Results exported to: $exportPath${reset}"
}