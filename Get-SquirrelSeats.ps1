#Requires -Version 7.0

<#
.SYNOPSIS
    Finds wasted Microsoft 365 license spend in a tenant. Read-only.

.DESCRIPTION
    Get-SquirrelSeats connects to Microsoft Graph and reports three kinds of
    license waste, each with an estimated monthly dollar figure:

        1. Disabled accounts that still hold licenses   (offboarding leftovers)
        2. Active-but-dormant accounts still licensed    (no sign-in in N days)
        3. Purchased seats sitting unassigned            (paying for empty chairs)

    It READS. It does not remove, reassign, or change a single thing. The output
    is a shopping list of what you *could* reclaim — you decide what to trim.

    Prices are list-price ESTIMATES (USD / user / month). They are meant to be
    edited to match your actual agreement — see the $SkuPrice table below.

.PARAMETER InactiveDays
    A licensed, enabled account with no interactive sign-in in this many days is
    flagged as dormant. Default: 90.

.PARAMETER SkipDormant
    Skip the dormant-account check. Use this on tenants without Entra ID P1+,
    where sign-in activity isn't available (every account would look dormant).

.EXAMPLE
    .\Get-SquirrelSeats.ps1
    Scans the tenant with defaults and prints the reclaimable total.

.EXAMPLE
    .\Get-SquirrelSeats.ps1 -InactiveDays 60 | Export-Csv .\waste.csv -NoTypeInformation
    Tighter dormancy window; pipe the per-item findings out to CSV.

.NOTES
    Read-only. Requires the Microsoft.Graph PowerShell SDK.
    Scopes requested: User.Read.All, AuditLog.Read.All, Organization.Read.All
    Part of SquirrelScripts — preview before the deed. squirrelscripts.github.io
#>

[CmdletBinding()]
param(
    [ValidateRange(1, 3650)]
    [int]$InactiveDays = 90,

    [switch]$SkipDormant
)

# ---------------------------------------------------------------------------
# EDIT ME: SkuPartNumber -> friendly name + estimated USD/user/month.
# These are rough list prices. Change them to your real per-seat cost.
# SKUs not in this table are still shown, but counted at $0 until you add them.
# Free / service-plan SKUs are intentionally left out so they don't inflate the
# unassigned-seat tally (a tenant has dozens of $0 auto-SKUs).
# ---------------------------------------------------------------------------
$SkuPrice = @{
    'SPE_E5'                   = @{ Name = 'Microsoft 365 E5';            Price = 57.00 }
    'SPE_E3'                   = @{ Name = 'Microsoft 365 E3';            Price = 36.00 }
    'ENTERPRISEPREMIUM'        = @{ Name = 'Office 365 E5';               Price = 38.00 }
    'ENTERPRISEPACK'           = @{ Name = 'Office 365 E3';               Price = 23.00 }
    'SPB'                      = @{ Name = 'Microsoft 365 Business Premium'; Price = 22.00 }
    'O365_BUSINESS_PREMIUM'    = @{ Name = 'M365 Business Standard';      Price = 12.50 }
    'O365_BUSINESS_ESSENTIALS' = @{ Name = 'M365 Business Basic';         Price = 6.00 }
    'EXCHANGEENTERPRISE'       = @{ Name = 'Exchange Online (Plan 2)';    Price = 8.00 }
    'EXCHANGESTANDARD'         = @{ Name = 'Exchange Online (Plan 1)';    Price = 4.00 }
    'POWER_BI_PRO'             = @{ Name = 'Power BI Pro';                Price = 10.00 }
}

function Resolve-SkuInfo {
    param([string]$PartNumber)
    if ($SkuPrice.ContainsKey($PartNumber)) { return $SkuPrice[$PartNumber] }
    return @{ Name = $PartNumber; Price = 0.00 }   # unknown SKU: show it, price 0
}

# --- SDK present? ---
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    Write-Warning 'Microsoft Graph SDK not found. Install it with:'
    Write-Warning '    Install-Module Microsoft.Graph -Scope CurrentUser'
    return
}

# --- connect (read-only scopes) ---
try {
    Connect-MgGraph -Scopes 'User.Read.All','AuditLog.Read.All','Organization.Read.All' -NoWelcome -ErrorAction Stop
}
catch {
    Write-Error "Couldn't connect to Microsoft Graph: $($_.Exception.Message)"
    return
}

Write-Host "`n  🐿  Get-SquirrelSeats — sniffing out wasted M365 seats (read-only)`n" -ForegroundColor Cyan

# --- what you own ---
try {
    $skus = Get-MgSubscribedSku -All -ErrorAction Stop
}
catch {
    Write-Error "Couldn't read subscribed SKUs: $($_.Exception.Message)"
    Disconnect-MgGraph | Out-Null
    return
}

$skuById = @{}
foreach ($s in $skus) { $skuById[$s.SkuId] = $s.SkuPartNumber }

$findings = [System.Collections.Generic.List[object]]::new()

# --- 1. unassigned purchased seats ---
foreach ($s in $skus) {
    $info      = Resolve-SkuInfo $s.SkuPartNumber
    $available = [int]$s.PrepaidUnits.Enabled - [int]$s.ConsumedUnits
    if ($available -gt 0 -and $info.Price -gt 0) {
        $findings.Add([pscustomobject]@{
            Category     = 'Unassigned seats'
            Item         = $info.Name
            Detail       = "$available of $([int]$s.PrepaidUnits.Enabled) seats unassigned"
            Count        = $available
            MonthlyWaste = [math]::Round($available * $info.Price, 2)
        })
    }
}

# --- pull licensed users (+ sign-in activity) ---
$props = 'DisplayName','UserPrincipalName','AccountEnabled','AssignedLicenses','SignInActivity'
try {
    $users = Get-MgUser -All -Property $props -ErrorAction Stop |
             Where-Object { $_.AssignedLicenses.Count -gt 0 }
}
catch {
    Write-Error "Couldn't read users: $($_.Exception.Message)"
    Disconnect-MgGraph | Out-Null
    return
}

$cutoff = (Get-Date).AddDays(-$InactiveDays)

foreach ($u in $users) {

    # value of this user's assigned licenses
    $userMonthly = 0.0
    $skuNames    = @()
    foreach ($lic in $u.AssignedLicenses) {
        $part = $skuById[$lic.SkuId]
        if ($part) {
            $info         = Resolve-SkuInfo $part
            $userMonthly += $info.Price
            $skuNames    += $info.Name
        }
    }

    # --- 2. disabled but licensed ---
    if (-not $u.AccountEnabled) {
        $findings.Add([pscustomobject]@{
            Category     = 'Disabled, still licensed'
            Item         = $u.UserPrincipalName
            Detail       = ($skuNames -join ', ')
            Count        = 1
            MonthlyWaste = [math]::Round($userMonthly, 2)
        })
        continue   # don't also count a disabled account as dormant
    }

    # --- 3. dormant but licensed ---
    if (-not $SkipDormant) {
        $last      = $u.SignInActivity.LastSignInDateTime
        $isDormant = (-not $last) -or ($last -lt $cutoff)
        if ($isDormant) {
            $lastTxt = if ($last) { $last.ToString('yyyy-MM-dd') } else { 'never' }
            $findings.Add([pscustomobject]@{
                Category     = "Dormant >$InactiveDays days"
                Item         = $u.UserPrincipalName
                Detail       = "last sign-in: $lastTxt | $($skuNames -join ', ')"
                Count        = 1
                MonthlyWaste = [math]::Round($userMonthly, 2)
            })
        }
    }
}

Disconnect-MgGraph | Out-Null

# --- the payoff ---
if ($findings.Count -eq 0) {
    Write-Host "  Clean tenant — no obvious wasted seats found. Nice. 🌰`n" -ForegroundColor Green
    return
}

$total = [math]::Round(($findings | Measure-Object -Property MonthlyWaste -Sum).Sum, 2)

$findings |
    Group-Object Category |
    ForEach-Object {
        [pscustomobject]@{
            Category     = $_.Name
            Items        = $_.Count
            MonthlyWaste = [math]::Round(($_.Group | Measure-Object MonthlyWaste -Sum).Sum, 2)
        }
    } |
    Format-Table -AutoSize | Out-Host

Write-Host ("  💰  Reclaimable: ~`${0:N2}/month  (~`${1:N2}/year)" -f $total, ($total * 12)) -ForegroundColor Yellow
Write-Host "  Read-only scan — nothing was changed. You decide what to trim.`n" -ForegroundColor DarkGray

# per-item findings to the pipeline (pipe to Export-Csv, Out-GridView, etc.)
$findings
