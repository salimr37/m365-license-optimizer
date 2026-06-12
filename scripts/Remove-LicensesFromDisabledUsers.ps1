<#
.SYNOPSIS
    Removes direct license assignments from disabled user accounts — safely,
    with -WhatIf support, a CSV audit trail, and group-based assignments left
    untouched.

.DESCRIPTION
    The remediation half of the toolkit. Targets only accounts that are
    disabled in Entra ID (the lowest-risk reclaim category) and removes their
    *directly assigned* licenses. Licenses inherited from group membership are
    reported but intentionally skipped — those should be handled by removing
    the user from the licensing group instead.

    Supports -WhatIf / -Confirm via SupportsShouldProcess, so a dry run is the
    default workflow:

        .\Remove-LicensesFromDisabledUsers.ps1 -WhatIf

    Every removal (or planned removal) is written to a timestamped CSV so you
    have an audit trail before and after the change.

.PARAMETER ExcludeUpn
    One or more UPNs to exclude (e.g., shared service accounts kept disabled
    by design).

.PARAMETER OutputPath
    Folder for the audit CSV. Defaults to .\output.

.EXAMPLE
    # Dry run — see what would happen, change nothing
    .\Remove-LicensesFromDisabledUsers.ps1 -WhatIf

.EXAMPLE
    # Real run with confirmation prompts per user
    .\Remove-LicensesFromDisabledUsers.ps1 -Confirm

.EXAMPLE
    # Real run, no prompts, excluding a service account
    .\Remove-LicensesFromDisabledUsers.ps1 -ExcludeUpn 'svc-scanner@contoso.com' -Confirm:$false

.NOTES
    Author : Salim Rashid
    Requires: Microsoft.Graph.Users, Microsoft.Graph.Users.Actions, Microsoft.Graph.Identity.DirectoryManagement
    Scopes  : User.ReadWrite.All, Organization.Read.All
#>
#Requires -Modules Microsoft.Graph.Users, Microsoft.Graph.Users.Actions, Microsoft.Graph.Identity.DirectoryManagement

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter()]
    [string[]]$ExcludeUpn = @(),

    [Parameter()]
    [string]$OutputPath = ".\output"
)

Connect-MgGraph -Scopes 'User.ReadWrite.All', 'Organization.Read.All' -NoWelcome

# SkuId -> SkuPartNumber lookup for readable logging
$skuLookup = @{}
Get-MgSubscribedSku -All | ForEach-Object { $skuLookup[$_.SkuId] = $_.SkuPartNumber }

Write-Host 'Retrieving disabled users with licenses...' -ForegroundColor Cyan
$properties = 'id,displayName,userPrincipalName,accountEnabled,assignedLicenses,licenseAssignmentStates'
$disabledLicensed = Get-MgUser -All -Property $properties -Filter 'accountEnabled eq false' |
    Where-Object { $_.AssignedLicenses.Count -gt 0 -and $_.UserPrincipalName -notin $ExcludeUpn }

if (-not $disabledLicensed) {
    Write-Host 'No disabled users with licenses found. Nothing to do.' -ForegroundColor Green
    return
}

Write-Host ("Found {0} disabled account(s) holding licenses." -f ($disabledLicensed | Measure-Object).Count) -ForegroundColor Yellow

$auditLog = [System.Collections.Generic.List[object]]::new()

foreach ($user in $disabledLicensed) {

    # Split direct vs group-based assignments using licenseAssignmentStates.
    # AssignedByGroup is null for direct assignments.
    $directSkuIds = @()
    $groupSkuIds  = @()
    foreach ($state in $user.LicenseAssignmentStates) {
        if ($state.AssignedByGroup) { $groupSkuIds += $state.SkuId } else { $directSkuIds += $state.SkuId }
    }
    $directSkuIds = $directSkuIds | Select-Object -Unique
    $groupSkuIds  = $groupSkuIds  | Select-Object -Unique

    $toFriendly = { param($ids) ($ids | ForEach-Object { if ($skuLookup.ContainsKey($_)) { $skuLookup[$_] } else { $_ } }) -join '; ' }

    if ($groupSkuIds) {
        Write-Warning ("{0}: skipping group-based license(s) [{1}] — remove via group membership instead." -f `
            $user.UserPrincipalName, (& $toFriendly $groupSkuIds))
    }

    if (-not $directSkuIds) {
        $auditLog.Add([PSCustomObject]@{
            Timestamp         = Get-Date -Format 's'
            UserPrincipalName = $user.UserPrincipalName
            Action            = 'Skipped'
            Licenses          = & $toFriendly $groupSkuIds
            Detail            = 'Group-based assignments only'
        })
        continue
    }

    $friendly = & $toFriendly $directSkuIds
    if ($PSCmdlet.ShouldProcess($user.UserPrincipalName, "Remove direct license(s): $friendly")) {
        try {
            Set-MgUserLicense -UserId $user.Id -AddLicenses @() -RemoveLicenses $directSkuIds -ErrorAction Stop | Out-Null
            Write-Host ("Removed [{0}] from {1}" -f $friendly, $user.UserPrincipalName) -ForegroundColor Green
            $action = 'Removed'
            $detail = 'OK'
        }
        catch {
            Write-Error ("Failed to update {0}: {1}" -f $user.UserPrincipalName, $_.Exception.Message)
            $action = 'Failed'
            $detail = $_.Exception.Message
        }
    }
    else {
        $action = 'WhatIf'
        $detail = 'Dry run — no change made'
    }

    $auditLog.Add([PSCustomObject]@{
        Timestamp         = Get-Date -Format 's'
        UserPrincipalName = $user.UserPrincipalName
        Action            = $action
        Licenses          = $friendly
        Detail            = $detail
    })
}

# Audit trail
if (-not (Test-Path -Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
}
$csvFile = Join-Path -Path $OutputPath -ChildPath ("LicenseRemoval-Audit-{0:yyyy-MM-dd-HHmm}.csv" -f (Get-Date))
$auditLog | Export-Csv -Path $csvFile -NoTypeInformation -Encoding UTF8
Write-Host "Audit log written to $csvFile" -ForegroundColor Cyan
