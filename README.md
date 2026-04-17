# Microsoft 365 Tenant Migration Inventory

This repository contains PowerShell tooling for taking a source-tenant inventory before a Microsoft 365 migration.

The main script, [Export-M365TenantMigrationReport.ps1](/Users/csteadman/Documents/dev/o365-migrator/Export-M365TenantMigrationReport.ps1), prompts for interactive authentication, validates that you signed into the expected tenant, collects identity and collaboration data, and writes:

- a self-contained HTML report for browser review
- CSV sidecar exports for every section
- migration-oriented summary counts and collision detection

The included [Probe-M365Tenant.ps1](/Users/csteadman/Documents/dev/o365-migrator/Probe-M365Tenant.ps1) script is a lightweight diagnostic tool for validating that Graph and Exchange cmdlets are returning live tenant data when troubleshooting.

## What the Report Collects

- Entra users, usernames, full names, and contact fields
- User, shared, and other Exchange Online mailboxes
- Alias and proxy address inventory with SMTP collision reporting
- Distribution groups and dynamic distribution groups
- Distribution group membership detail
- Teams-backed Microsoft 365 groups
- Team membership detail
- OneDrive inventory for user accounts with provisioned drives
- SharePoint site collections

## Prerequisites

- PowerShell 7 or newer (`pwsh`)
- Delegated Microsoft Graph access for:
  - `User.Read.All`
  - `Directory.Read.All`
  - `Organization.Read.All`
  - `Sites.Read.All` when collecting SharePoint
  - `Files.Read.All` when collecting OneDrive
- Exchange Online read access for:
  - `Get-EXOMailbox`
  - `Get-DistributionGroup`
  - `Get-DynamicDistributionGroup`
  - `Get-UnifiedGroup`
- Teams admin access is recommended for richer Teams metadata. If the `MicrosoftTeams` module is missing or cannot be loaded because of a dependency conflict in the current PowerShell session, the script falls back to Exchange-backed team discovery where possible.

## PowerShell Modules

Required for the base inventory:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Users -Scope CurrentUser
Install-Module Microsoft.Graph.Identity.DirectoryManagement -Scope CurrentUser
```

Required when collecting SharePoint:

```powershell
Install-Module Microsoft.Graph.Sites -Scope CurrentUser
```

Required when collecting OneDrive:

```powershell
Install-Module Microsoft.Graph.Files -Scope CurrentUser
```

Optional but recommended for richer Teams inventory:

```powershell
Install-Module MicrosoftTeams -Scope CurrentUser
```

The main script will offer to install missing required modules for the current user when possible. It does not auto-install `MicrosoftTeams` during a run because Teams discovery already has an Exchange fallback and the Teams module can conflict with Graph dependencies in the same PowerShell session.

## Basic Usage

Run the report script with fully interactive prompts:

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1
```

For a more detailed live console trace while the report is running, use PowerShell's verbose mode:

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1 -v
```

`-v` is the shorthand form of PowerShell's built-in `-Verbose` common parameter. It adds stage-level details such as module loading, selected scope, collection counts, and output file paths without changing the default report contents.

Or prefill the tenant details on the command line:

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1 `
  -AdminUpn admin@contoso.com `
  -ExpectedTenantDomain contoso.onmicrosoft.com `
  -TenantId 00000000-0000-0000-0000-000000000000 `
  -PrimaryEmailDomainFilter contoso.com,fabrikam.com `
  -OutputPath ./reports/source-tenant.html
```

## Optional Workload Switches

You can skip slower or permission-sensitive workloads when you only need identity and mail data:

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1 `
  -ExpectedTenantDomain contoso.onmicrosoft.com `
  -v `
  -SkipTeams `
  -SkipOneDrive `
  -SkipSharePoint
```

Available switches:

- `-SkipTeams`
- `-SkipOneDrive`
- `-SkipSharePoint`

These switches prevent the related collection calls and reduce the required modules and Graph scopes for that run.

## Domain Filtering

Use `-PrimaryEmailDomainFilter` to scope the report to one or more primary SMTP domains in a multi-domain source tenant:

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1 `
  -ExpectedTenantDomain contoso.onmicrosoft.com `
  -PrimaryEmailDomainFilter contoso.com,fabrikam.com
```

Important behavior:

- Filtering is based on the object's primary SMTP address, not every proxy address.
- SharePoint remains tenant-wide because site collections do not map cleanly to a single primary email domain.
- The generated HTML report also includes browser-side domain pills for interactive filtering.

## Output Files

Each run writes one HTML report and multiple CSV sidecars in the same directory:

- `m365-tenant-migration-report-YYYYMMDD-HHMMSS.html`
- `m365-tenant-migration-report-YYYYMMDD-HHMMSS-summary.csv`
- `m365-tenant-migration-report-YYYYMMDD-HHMMSS-verified-domains.csv`
- one CSV per report section, including users, mailboxes, aliases, groups, memberships, Teams, OneDrives, and SharePoint

The HTML report is self-contained and intended to be opened locally in a browser.

## Troubleshooting

If the report completes but returns unexpectedly low counts, run the probe script to confirm that the signed-in tenant and cmdlets are returning data:

```powershell
pwsh ./Probe-M365Tenant.ps1
```

Common causes of gaps:

- signed into the wrong tenant
- Graph delegated scopes missing or not consented
- Exchange role does not expose mailbox or group inventory
- OneDrive access is blocked by licensing or delegated permissions
- Teams PowerShell could not load because of a `Microsoft.Identity.Client` version conflict with already-loaded modules
- SharePoint site listing is constrained by visibility or Graph support in the tenant

## License

This project is licensed under the MIT License. See [LICENSE](/Users/csteadman/Documents/dev/o365-migrator/LICENSE).
