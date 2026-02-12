<#
.SYNOPSIS
    Compares Azure resource providers between a source region and target regions.

.DESCRIPTION
    This script takes an Azure region name as input and a list of target regions,
    then compares all the providers available in the input region to the providers
    in the target regions. It outputs whether all input region providers are present
    in each target region.

.PARAMETER SourceRegion
    The source Azure region to compare providers from.

.PARAMETER TargetRegions
    Array of target Azure regions to compare against the source region.

.PARAMETER ExportToExcel
    Switch parameter to export results to an Excel file (requires ImportExcel module)

.EXAMPLE
    .\Get-TargetRegions.ps1 -SourceRegion "eastus" -TargetRegions @("westus2", "centralus", "northeurope")
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$SourceRegion,
    
    [Parameter(Mandatory = $true)]
    [string[]]$TargetRegions,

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

# Ensure Azure PowerShell module is loaded
if (-not (Get-Module -Name Az.Resources -ListAvailable)) {
    Write-Error "Az.Resources module is not installed. Please install it using: Install-Module -Name Az"
    exit 1
}

# Connect to Azure if not already connected
$context = Get-AzContext
if (-not $context) {
    Write-Host "${draculaYellow}Connecting to Azure...${reset}"
    Connect-AzAccount
}

Write-Host "${draculaGreen}Analyzing resource providers across regions...${reset}"
Write-Host "${draculaCyan}Source Region: $SourceRegion${reset}"

try {
    # Check if cached provider data exists and prompt to reuse it
    $useCache = $false
    if ($script:cachedProvidersByRegion -and $script:cachedProvidersAt) {
        $cacheAge = (Get-Date) - $script:cachedProvidersAt
        Write-Host "${draculaCyan}`nCached provider data is available from a previous run (age: $([math]::Round($cacheAge.TotalMinutes, 1)) minutes).${reset}"
        $cacheChoice = Read-Host "Use cached data? (Y/n)"
        if ($cacheChoice -eq '' -or $cacheChoice -match '^[Yy]') {
            $useCache = $true
            Write-Host "${draculaGreen}Using cached data.${reset}"
        }
    }

    # Collect all regions we need data for
    $allRegions = @($SourceRegion) + $TargetRegions | Select-Object -Unique

    if (-not $useCache) {
        $script:cachedProvidersByRegion = @{}
        foreach ($region in $allRegions) {
            Write-Host "${draculaYellow}Fetching resource providers for region: $region${reset}"
            $providers = Get-AzResourceProvider -Location $region | Where-Object { $_.RegistrationState -eq "Registered" }
            $script:cachedProvidersByRegion[$region] = $providers
        }
        $script:cachedProvidersAt = Get-Date
    }

    # Get source providers from cache
    $sourceProviders = $script:cachedProvidersByRegion[$SourceRegion]
    
    if (-not $sourceProviders) {
        Write-Error "No registered providers found in source region: $SourceRegion"
        exit 1
    }
    
    $sourceProviderNames = $sourceProviders.ProviderNamespace | Sort-Object
    Write-Host "${draculaGreen}Found $($sourceProviderNames.Count) registered providers in $SourceRegion${reset}"
    
    # Results array to store comparison data
    $results = @()
    
    # Check each target region
    foreach ($targetRegion in $TargetRegions) {
        Write-Host "${draculaYellow}Checking target region: $targetRegion${reset}"
        
        try {
            # Get providers for target region from cache
            $targetProviders = $script:cachedProvidersByRegion[$targetRegion]
            if (-not $targetProviders) {
                Write-Host "${draculaYellow}Fetching resource providers for region: $targetRegion${reset}"
                $targetProviders = Get-AzResourceProvider -Location $targetRegion | Where-Object { $_.RegistrationState -eq "Registered" }
                $script:cachedProvidersByRegion[$targetRegion] = $targetProviders
            }
            $targetProviderNames = $targetProviders.ProviderNamespace | Sort-Object
            
            # Compare providers
            $missingProviders = $sourceProviderNames | Where-Object { $_ -notin $targetProviderNames }
            $allProvidersPresent = $missingProviders.Count -eq 0
            
            # Create result object
            $result = [PSCustomObject]@{
                TargetRegion = $targetRegion
                AllProvidersPresent = $allProvidersPresent
                TotalSourceProviders = $sourceProviderNames.Count
                TotalTargetProviders = $targetProviderNames.Count
                MissingProvidersCount = $missingProviders.Count
                MissingProviders = $missingProviders -join ", "
                Status = if ($allProvidersPresent) { "✓ Compatible" } else { "✗ Missing Providers" }
            }
            
            $results += $result
        }
        catch {
            Write-Warning "Error checking region $targetRegion : $($_.Exception.Message)"
            $result = [PSCustomObject]@{
                TargetRegion = $targetRegion
                AllProvidersPresent = $false
                TotalSourceProviders = $sourceProviderNames.Count
                TotalTargetProviders = 0
                MissingProvidersCount = $sourceProviderNames.Count
                MissingProviders = "Error retrieving providers"
                Status = "✗ Error"
            }
            $results += $result
        }
    }
    
    # Display summary results
    Write-Host "${draculaPink}`nRegion Compatibility Summary:${reset}"
    
    $PSStyle.Formatting.TableHeader = $draculaCyan
    $results | Format-Table -Property TargetRegion, Status, AllProvidersPresent, TotalTargetProviders, MissingProvidersCount -AutoSize
    
    # Display detailed missing providers for regions that don't have all providers
    $incompatibleRegions = $results | Where-Object { -not $_.AllProvidersPresent -and $_.Status -ne "✗ Error" }
    
    if ($incompatibleRegions) {
        Write-Host "${draculaOrange}`nDetailed Missing Providers:${reset}"
        Write-Host "${draculaOrange}$('=' * 60)${reset}"
        
        foreach ($region in $incompatibleRegions) {
            Write-Host "${draculaRed}`nRegion: $($region.TargetRegion)${reset}"
            Write-Host "${draculaRed}Missing Providers ($($region.MissingProvidersCount)):${reset}"
            $region.MissingProviders -split ", " | ForEach-Object { Write-Host "${draculaRed}  - $_${reset}" }
        }
    }
    
    # Summary statistics
    $compatibleCount = ($results | Where-Object { $_.AllProvidersPresent }).Count
    $totalRegions = $results.Count
    
    Write-Host "${draculaPink}`nSummary:${reset}"
    Write-Host "${draculaGreen}Compatible Regions: $compatibleCount/$totalRegions${reset}"
    Write-Host "${draculaCyan}Source Region Providers: $($sourceProviderNames.Count)${reset}"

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

        $exportPath = Join-Path $PSScriptRoot "Target-Regions-$(Get-Date -Format 'yyyyMMdd-HHmmss').xlsx"

        $summarySheet = $results | Select-Object TargetRegion, Status, AllProvidersPresent, TotalSourceProviders, TotalTargetProviders, MissingProvidersCount, MissingProviders
        $summarySheet | Export-Excel -Path $exportPath -WorksheetName "Summary" -AutoSize -FreezeTopRow -ClearSheet

        $missingSheet = $results | Where-Object { $_.MissingProvidersCount -gt 0 -and $_.Status -ne "✗ Error" }
        if ($missingSheet) {
            $missingSheet | Select-Object TargetRegion, MissingProvidersCount, MissingProviders | Export-Excel -Path $exportPath -WorksheetName "MissingProviders" -AutoSize -FreezeTopRow
        }

        Write-Host "${draculaGreen}Results exported to: $exportPath${reset}"
    }
    
    return $results
}
catch {
    Write-Error "An error occurred: $($_.Exception.Message)"
    exit 1
}