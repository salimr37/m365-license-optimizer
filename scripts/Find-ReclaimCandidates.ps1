<#
.SYNOPSIS
    Finds licensed users whose licenses are likely reclaimable: disabled
    accounts, accounts with no sign-in activity in N days, and accounts that
    have never signed in.

.DESCRIPTION
    Cross-references license assignments against Entra ID sign-in activity to
    surface reclaim candidates. Each candidate is tagged with a reason
    (Disabled / Inactive / NeverSignedIn) so the output can go straight into a
    review with HR or the account's manager before any license is touched.

    Read-only. Makes no changes to the tenant. Pair with
    Remove-LicensesFromDisabledUsers.ps1 once candidates are confirmed.

.PARAMETER InactiveDays
    Number of days without an interactive or non-interactive sign-in before an
    enabled account is flagged as inactive. Default: 60.

.PARAMETER IncludeGuests
    Include guest accounts in the analysis. Off by default because guest
    licensing is often intentional and centrally managed.

.PARAMETER PriceMapPath
    Optional path to a JSON price map (monthly per-seat by SKU part number) to
    estimate the annual savings of reclaiming each candidate's licenses.

.PARAMETER OutputPath
    Folder for the CSV export. Defaults to .\output.

.EXAMPLE
    .\Find-ReclaimCandidates.ps1 -InactiveDays 90 -PriceMapPath ..\config\sku-prices.json

.NOTES
    Author : Salim Rashid
    Requires: Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement
    Scopes  : User.Read.All, AuditLog.Read.All, Organization.Read.All
    License : signInActivity requires Microsoft Entra ID P1 or higher.
#>
#Requires -Modules Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement

[CmdletBinding()]
param(
    [Parameter()]
    [ValidateRange(7, 365)]
    [int]$InactiveDays = 60,

    [Parameter()]
    [switch]$IncludeGuests,

    [Parameter()]
    [string]$PriceMapPath,

    [Parameter()]
    [string]$OutputPath = ".\output"
)

$priceMap = @{}
if ($PriceMapPath) {
    if (-not (Test-Path -Path $PriceMapPath)) {
        throw "Price map not found at '$PriceMapPath'."
    }
    (Get-Content -Path $PriceMapPath -Raw | ConvertFrom-Json).PSObject.Properties |
        ForEach-Object { $priceMap[$_.Name] = [decimal]$_.Value }
}

Connect-MgGraph -Scopes 'User.Read.All', 'AuditLog.Read.All', 'Organization.Read.All' -NoWelcome

# Build SkuId -> SkuPartNumber lookup so per-user assignments are readable
Write-Host 'Building SKU lookup...' -ForegroundColor Cyan
$skuLookup = @{}
Get-MgSubscribedSku -All | ForEach-Object { $skuLookup[$_.SkuId] = $_.SkuPartNumber }

Write-Host 'Retrieving licensed users with sign-in activity (this can take a few minutes)...' -ForegroundColor Cyan
$properties = 'id,displayName,userPrincipalName,accountEnabled,userType,createdDateTime,assignedLicenses,signInActivity,department,jobTitle'
$users = Get-MgUser -All -Property $properties |
    Where-Object { $_.AssignedLicenses.Count -gt 0 }

if (-not $IncludeGuests) {
    $users = $users | Where-Object { $_.UserType -ne 'Guest' }
}

$cutoff = (Get-Date).AddDays(-$InactiveDays)
$graceWindow = (Get-Date).AddDays(-30)   # don't flag brand-new accounts as "never signed in"

$candidates = foreach ($user in $users) {
    $lastInteractive    = $user.SignInActivity.LastSignInDateTime
    $lastNonInteractive = $user.SignInActivity.LastNonInteractiveSignInDateTime
    $lastSeen = ($lastInteractive, $lastNonInteractive | Where-Object { $_ } | Measure-Object -Maximum).Maximum

    $reason = $null
    if (-not $user.AccountEnabled) {
        $reason = 'Disabled'
    }
    elseif (-not $lastSeen) {
        # Never signed in — only flag if the account is old enough to matter
        if ($user.CreatedDateTime -lt $graceWindow) { $reason = 'NeverSignedIn' }
    }
    elseif ($lastSeen -lt $cutoff) {
        $reason = "Inactive>$($InactiveDays)d"
    }

    if (-not $reason) { continue }

    $skuParts = $user.AssignedLicenses | ForEach-Object {
        if ($skuLookup.ContainsKey($_.SkuId)) { $skuLookup[$_.SkuId] } else { $_.SkuId }
    }

    $monthlyCost = 0
    foreach ($part in $skuParts) {
        if ($priceMap.ContainsKey($part)) { $monthlyCost += $priceMap[$part] }
    }

    [PSCustomObject]@{
        DisplayName        = $user.DisplayName
        UserPrincipalName  = $user.UserPrincipalName
        Department         = $user.Department
        JobTitle           = $user.JobTitle
        AccountEnabled     = $user.AccountEnabled
        Reason             = $reason
        LastSignIn         = if ($lastSeen) { $lastSeen.ToString('yyyy-MM-dd') } else { 'Never' }
        CreatedDate        = $user.CreatedDateTime.ToString('yyyy-MM-dd')
        Licenses           = ($skuParts | Sort-Object) -join '; '
        EstAnnualSavings   = if ($priceMap.Count -gt 0) { [Math]::Round($monthlyCost * 12, 2) } else { $null }
    }
}

$candidates = $candidates | Sort-Object -Property Reason, LastSignIn

# Console summary
Write-Host ''
Write-Host ("Licensed users analyzed : {0}" -f ($users | Measure-Object).Count)
Write-Host ("Reclaim candidates      : {0}" -f ($candidates | Measure-Object).Count) -ForegroundColor Yellow
$candidates | Group-Object -Property Reason | ForEach-Object {
    Write-Host ("  {0,-18} {1}" -f $_.Name, $_.Count)
}
if ($priceMap.Count -gt 0 -and $candidates) {
    $totalSavings = ($candidates | Measure-Object -Property EstAnnualSavings -Sum).Sum
    Write-Host ("Estimated annual savings if reclaimed: {0:C2}" -f $totalSavings) -ForegroundColor Green
}

# CSV export
if (-not (Test-Path -Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}
$csvFile = Join-Path -Path $OutputPath -ChildPath ("ReclaimCandidates-{0:yyyy-MM-dd}.csv" -f (Get-Date))
$candidates | Export-Csv -Path $csvFile -NoTypeInformation -Encoding UTF8
Write-Host "Report exported to $csvFile" -ForegroundColor Green
