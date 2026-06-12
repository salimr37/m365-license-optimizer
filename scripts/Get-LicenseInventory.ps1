<#
.SYNOPSIS
    Generates a license inventory for a Microsoft 365 tenant: every SKU, seats
    purchased, seats assigned, seats sitting unused, and (optionally) what those
    unused seats cost per year.

.DESCRIPTION
    Pulls subscribedSkus from Microsoft Graph, translates SKU part numbers into
    human-readable product names, and calculates utilization per SKU. If a price
    map JSON file is supplied (see config/sku-prices.sample.json), the report
    also estimates the monthly and annual cost of unassigned seats.

    Read-only. Makes no changes to the tenant.

.PARAMETER PriceMapPath
    Optional path to a JSON file mapping SKU part numbers to a monthly per-seat
    price. Copy config/sku-prices.sample.json and adjust to your agreement.

.PARAMETER OutputPath
    Folder for the CSV export. Defaults to .\output (created if missing).

.EXAMPLE
    .\Get-LicenseInventory.ps1

.EXAMPLE
    .\Get-LicenseInventory.ps1 -PriceMapPath ..\config\sku-prices.json

.NOTES
    Author : Salim Rashid
    Requires: Microsoft.Graph.Identity.DirectoryManagement module
    Scopes  : Organization.Read.All
#>
#Requires -Modules Microsoft.Graph.Identity.DirectoryManagement

[CmdletBinding()]
param(
    [Parameter()]
    [string]$PriceMapPath,

    [Parameter()]
    [string]$OutputPath = ".\output"
)

# Friendly names for common SKUs. Unknown SKUs fall back to the raw part number.
$skuFriendlyNames = @{
    'SPE_E3'                     = 'Microsoft 365 E3'
    'SPE_E5'                     = 'Microsoft 365 E5'
    'SPB'                        = 'Microsoft 365 Business Premium'
    'O365_BUSINESS_PREMIUM'      = 'Microsoft 365 Business Standard'
    'O365_BUSINESS_ESSENTIALS'   = 'Microsoft 365 Business Basic'
    'ENTERPRISEPACK'             = 'Office 365 E3'
    'ENTERPRISEPREMIUM'          = 'Office 365 E5'
    'STANDARDPACK'               = 'Office 365 E1'
    'EXCHANGESTANDARD'           = 'Exchange Online (Plan 1)'
    'EXCHANGEENTERPRISE'         = 'Exchange Online (Plan 2)'
    'EMS'                        = 'Enterprise Mobility + Security E3'
    'EMSPREMIUM'                 = 'Enterprise Mobility + Security E5'
    'AAD_PREMIUM'                = 'Microsoft Entra ID P1'
    'AAD_PREMIUM_P2'             = 'Microsoft Entra ID P2'
    'POWER_BI_PRO'               = 'Power BI Pro'
    'POWER_BI_STANDARD'          = 'Power BI (free)'
    'PROJECTPROFESSIONAL'        = 'Project Plan 3'
    'PROJECTPREMIUM'             = 'Project Plan 5'
    'VISIOCLIENT'                = 'Visio Plan 2'
    'TEAMS_EXPLORATORY'          = 'Teams Exploratory'
    'FLOW_FREE'                  = 'Power Automate (free)'
    'MCOMEETADV'                 = 'Audio Conferencing'
    'DEFENDER_ENDPOINT_P1'       = 'Defender for Endpoint P1'
    'WIN_DEF_ATP'                = 'Defender for Endpoint P2'
}

# Load optional price map: { "SPE_E3": 36.00, ... } (monthly per-seat)
$priceMap = @{}
if ($PriceMapPath) {
    if (-not (Test-Path -Path $PriceMapPath)) {
        throw "Price map not found at '$PriceMapPath'."
    }
    (Get-Content -Path $PriceMapPath -Raw | ConvertFrom-Json).PSObject.Properties |
        ForEach-Object { $priceMap[$_.Name] = [decimal]$_.Value }
    Write-Verbose "Loaded $($priceMap.Count) prices from $PriceMapPath"
}

# Connect (no-op if an existing session already has the scope)
Connect-MgGraph -Scopes 'Organization.Read.All' -NoWelcome

Write-Host 'Retrieving subscribed SKUs...' -ForegroundColor Cyan
$skus = Get-MgSubscribedSku -All

$report = foreach ($sku in $skus) {
    $purchased    = $sku.PrepaidUnits.Enabled
    $assigned     = $sku.ConsumedUnits
    $unassigned   = [Math]::Max(0, $purchased - $assigned)
    $monthlyPrice = if ($priceMap.ContainsKey($sku.SkuPartNumber)) { $priceMap[$sku.SkuPartNumber] } else { $null }

    [PSCustomObject]@{
        Product            = if ($skuFriendlyNames.ContainsKey($sku.SkuPartNumber)) { $skuFriendlyNames[$sku.SkuPartNumber] } else { $sku.SkuPartNumber }
        SkuPartNumber      = $sku.SkuPartNumber
        Purchased          = $purchased
        Assigned           = $assigned
        Unassigned         = $unassigned
        UtilizationPercent = if ($purchased -gt 0) { [Math]::Round(($assigned / $purchased) * 100, 1) } else { 0 }
        MonthlySeatPrice   = $monthlyPrice
        UnassignedAnnualCost = if ($null -ne $monthlyPrice) { [Math]::Round($unassigned * $monthlyPrice * 12, 2) } else { $null }
    }
}

$report = $report | Sort-Object -Property Unassigned -Descending

# Console summary
$report | Format-Table -Property Product, Purchased, Assigned, Unassigned, UtilizationPercent -AutoSize

if ($priceMap.Count -gt 0) {
    $waste = ($report | Where-Object { $_.UnassignedAnnualCost } | Measure-Object -Property UnassignedAnnualCost -Sum).Sum
    Write-Host ("Estimated annual cost of unassigned seats: {0:C2}" -f $waste) -ForegroundColor Yellow
}

# CSV export
if (-not (Test-Path -Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}
$csvFile = Join-Path -Path $OutputPath -ChildPath ("LicenseInventory-{0:yyyy-MM-dd}.csv" -f (Get-Date))
$report | Export-Csv -Path $csvFile -NoTypeInformation -Encoding UTF8
Write-Host "Report exported to $csvFile" -ForegroundColor Green
