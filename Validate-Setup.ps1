<#
.SYNOPSIS
    Validates that all prerequisites are installed to run the LTCC PowerShell scripts.
.DESCRIPTION
    Checks PowerShell version, required modules, and Azure connectivity to ensure the
    environment is properly configured for running Compare-Pricing, Get-TargetRegions,
    and Get-ZoneMapping scripts.
.EXAMPLE
    .\Validate-Setup.ps1
#>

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

$pass = "${draculaGreen}PASS${reset}"
$fail = "${draculaRed}FAIL${reset}"
$warn = "${draculaYellow}WARN${reset}"

$allPassed = $true
$hasWarnings = $false

Write-Host "${draculaPink}=== LTCC PowerShell Environment Validation ===${reset}`n"

# ── 1. PowerShell Version ────────────────────────────────────────────────────
# Scripts use `e escape sequences (6.0+) and $PSStyle (7.2+)
Write-Host "${draculaCyan}PowerShell Version${reset}"
$psVersion = $PSVersionTable.PSVersion
if ($psVersion.Major -ge 7 -and ($psVersion.Major -gt 7 -or $psVersion.Minor -ge 2)) {
    Write-Host "  [$pass] PowerShell $psVersion (7.2+ required for `$PSStyle support)"
} elseif ($psVersion.Major -ge 7) {
    Write-Host "  [$warn] PowerShell $psVersion — 7.2+ recommended for full `$PSStyle support"
    $hasWarnings = $true
} else {
    Write-Host "  [$fail] PowerShell $psVersion — version 7.2 or later is required"
    Write-Host "         Install from: ${draculaCyan}https://aka.ms/powershell${reset}"
    $allPassed = $false
}
Write-Host ""

# ── 2. Required Modules ─────────────────────────────────────────────────────
# Az.Accounts  — Get-AzContext, Connect-AzAccount, Invoke-AzRestMethod  (Get-ZoneMapping, Get-TargetRegions)
# Az.Resources — Get-AzResourceProvider, Get-AzLocation                 (Get-TargetRegions, Get-ZoneMapping)
Write-Host "${draculaCyan}Required PowerShell Modules${reset}"

$requiredModules = @(
    @{ Name = 'Az.Accounts';  UsedBy = 'Get-TargetRegions, Get-ZoneMapping' }
    @{ Name = 'Az.Resources'; UsedBy = 'Get-TargetRegions, Get-ZoneMapping' }
)

foreach ($mod in $requiredModules) {
    $installed = Get-Module -Name $mod.Name -ListAvailable -ErrorAction SilentlyContinue
    if ($installed) {
        $latestVersion = ($installed | Sort-Object Version -Descending | Select-Object -First 1).Version
        Write-Host "  [$pass] $($mod.Name) v$latestVersion ${draculaComment}(used by $($mod.UsedBy))${reset}"
    } else {
        Write-Host "  [$fail] $($mod.Name) ${draculaComment}(used by $($mod.UsedBy))${reset}"
        Write-Host "         Install with: ${draculaCyan}Install-Module -Name $($mod.Name) -Scope CurrentUser${reset}"
        $allPassed = $false
    }
}
Write-Host ""

# Optional module for Excel export in Compare-Pricing
$importExcel = Get-Module -Name ImportExcel -ListAvailable -ErrorAction SilentlyContinue
if ($importExcel) {
    $latestImportExcel = ($importExcel | Sort-Object Version -Descending | Select-Object -First 1).Version
    Write-Host "  [$pass] ImportExcel v$latestImportExcel ${draculaComment}(used by Compare-Pricing/Get-TargetRegions/Get-ZoneMapping -ExportToExcel)${reset}"
} else {
    Write-Host "  [$warn] ImportExcel not found ${draculaComment}(needed for Compare-Pricing/Get-TargetRegions/Get-ZoneMapping -ExportToExcel)${reset}"
    Write-Host "         Install with: ${draculaCyan}Install-Module -Name ImportExcel -Scope CurrentUser${reset}"
    $hasWarnings = $true
}
Write-Host ""

# ── 3. Azure Connectivity ───────────────────────────────────────────────────
Write-Host "${draculaCyan}Azure Connectivity${reset}"

$azAccountsAvailable = Get-Module -Name Az.Accounts -ListAvailable -ErrorAction SilentlyContinue
if ($azAccountsAvailable) {
    try {
        Import-Module Az.Accounts -ErrorAction Stop
        $context = Get-AzContext -ErrorAction Stop
        if ($context -and $context.Account) {
            Write-Host "  [$pass] Signed in as $($context.Account.Id)"
            if ($context.Subscription) {
                Write-Host "  [$pass] Active subscription: $($context.Subscription.Name) ($($context.Subscription.Id))"
            } else {
                Write-Host "  [$warn] No subscription selected — some scripts require an active subscription"
                Write-Host "         Run: ${draculaCyan}Set-AzContext -SubscriptionId <id>${reset}"
                $hasWarnings = $true
            }
        } else {
            Write-Host "  [$warn] Not signed in to Azure"
            Write-Host "         Run: ${draculaCyan}Connect-AzAccount${reset}"
            $hasWarnings = $true
        }
    } catch {
        Write-Host "  [$warn] Could not check Azure context: $($_.Exception.Message)"
        $hasWarnings = $true
    }
} else {
    Write-Host "  [$fail] Cannot check — Az.Accounts module is not installed"
    $allPassed = $false
}
Write-Host ""

# ── 4. Internet Access (for Compare-Pricing REST API) ────────────────────────
Write-Host "${draculaCyan}Internet Access${reset}"
try {
    $testUri = "https://prices.azure.com/api/retail/prices?`$top=1"
    $null = Invoke-RestMethod -Uri $testUri -Method Get -TimeoutSec 10 -ErrorAction Stop
    Write-Host "  [$pass] Azure Retail Prices API is reachable ${draculaComment}(used by Compare-Pricing)${reset}"
} catch {
    Write-Host "  [$fail] Cannot reach Azure Retail Prices API ${draculaComment}(used by Compare-Pricing)${reset}"
    Write-Host "         URL: ${draculaCyan}https://prices.azure.com${reset}"
    Write-Host "         Error: $($_.Exception.Message)"
    $allPassed = $false
}
Write-Host ""

# ── Summary ──────────────────────────────────────────────────────────────────
Write-Host "${draculaPink}=== Summary ===${reset}"
if ($allPassed -and -not $hasWarnings) {
    Write-Host "${draculaGreen}All checks passed. Environment is ready.${reset}"
} elseif ($allPassed) {
    Write-Host "${draculaYellow}All required checks passed with warnings. Review items above.${reset}"
} else {
    Write-Host "${draculaRed}One or more required checks failed. Please fix the issues above and re-run this script.${reset}"
}
