# M365 License Optimizer

PowerShell + Microsoft Graph toolkit that finds the money hiding in your Microsoft 365 tenant: unassigned seats, licenses still attached to disabled accounts, and licenses held by users who haven't signed in for months.

![PowerShell](https://img.shields.io/badge/PowerShell-7%2B-blue) ![Microsoft Graph](https://img.shields.io/badge/Microsoft%20Graph-SDK-green) ![License](https://img.shields.io/badge/license-MIT-lightgrey)

## Why this exists

License waste accumulates silently. People leave, accounts get disabled, projects end — but the licenses stay assigned because nobody is paid to notice. Running this audit pattern against a ~450-seat production tenant surfaced **16 reclaim candidates worth roughly $6,500/year**, found in an afternoon. The scripts here are a sanitized, generalized version of that workflow.

The design philosophy: **report first, change second, and never change without an audit trail.** Two of the three scripts are strictly read-only. The third (the only one that modifies anything) targets the lowest-risk category only — disabled accounts — and defaults to `-WhatIf` workflows with confirmation prompts and a timestamped CSV audit log.

## What's included

| Script | What it does | Tenant impact |
|---|---|---|
| `scripts/Get-LicenseInventory.ps1` | Every SKU: purchased vs. assigned vs. sitting unused, with utilization % and optional cost of waste | Read-only |
| `scripts/Find-ReclaimCandidates.ps1` | Licensed users who are disabled, inactive for N days, or have never signed in — tagged with a reason and estimated savings | Read-only |
| `scripts/Remove-LicensesFromDisabledUsers.ps1` | Removes *direct* license assignments from disabled accounts; skips group-based licensing and logs everything | Write (gated by `-WhatIf`/`-Confirm`) |

Sample output: [`samples/ReclaimCandidates-sample.csv`](samples/ReclaimCandidates-sample.csv)

## Prerequisites

- PowerShell 7+ (Windows PowerShell 5.1 works too)
- Microsoft Graph PowerShell SDK modules:

```powershell
Install-Module Microsoft.Graph.Users, Microsoft.Graph.Users.Actions, Microsoft.Graph.Identity.DirectoryManagement -Scope CurrentUser
```

- Graph scopes (delegated): `Organization.Read.All`, `User.Read.All`, `AuditLog.Read.All` for reporting; `User.ReadWrite.All` for the removal script
- Microsoft Entra ID **P1 or higher** for the `signInActivity` property used by the inactivity check

## Quick start

```powershell
# 1. Full license inventory with cost analysis
cd scripts
Copy-Item ..\config\sku-prices.sample.json ..\config\sku-prices.json   # then edit prices to match your agreement
.\Get-LicenseInventory.ps1 -PriceMapPath ..\config\sku-prices.json

# 2. Who is holding licenses they probably don't need?
.\Find-ReclaimCandidates.ps1 -InactiveDays 60 -PriceMapPath ..\config\sku-prices.json

# 3. Review the CSV with HR/managers, then reclaim from disabled accounts — dry run first
.\Remove-LicensesFromDisabledUsers.ps1 -WhatIf
.\Remove-LicensesFromDisabledUsers.ps1 -Confirm
```

Example inventory output:

```
Product                      Purchased Assigned Unassigned UtilizationPercent
-------                      --------- -------- ---------- ------------------
Microsoft 365 E3                   450      431         19               95.8
Power BI Pro                        40       28         12               70.0
Visio Plan 2                        15        9          6               60.0

Estimated annual cost of unassigned seats: $12,348.00
```

## Safety notes

- **Group-based licensing is never touched.** The removal script detects assignments inherited from groups via `licenseAssignmentStates` and skips them with a warning — pulling a license out from under group-based assignment causes conflicts. Remove the user from the licensing group instead.
- **New accounts get a grace window.** "Never signed in" only flags accounts older than 30 days, so pre-provisioned new-hire accounts don't show up as waste.
- **Inactivity ≠ unnecessary.** The candidate report is an input to a human review (leaves of absence, seasonal staff, shared accounts), not an automated kill list. That's deliberate.

## Roadmap

- Service-plan-level usage (e.g., E3 assigned but Exchange-only usage)
- Scheduled run via Azure Automation with Teams webhook summary
- Delta reporting between runs

## About

Built by **Salim Rashid** — IT administrator focused on Microsoft 365, Entra ID, and Intune at enterprise scale.

[LinkedIn](https://www.linkedin.com/in/salimr) · [Live M365 governance dashboard demo](https://salimr37.github.io/m365-governance-demo) · Related: [intune-remediation-library](https://github.com/salimr37/intune-remediation-library) · [entra-id-security-toolkit](https://github.com/salimr37/entra-id-security-toolkit)

MIT licensed. Issues and PRs welcome.
