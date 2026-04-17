# Changelog

## Unreleased

- Added stage-level verbose console tracing for the main report script via PowerShell `-Verbose` / `-v`.
- Stopped auto-installing the optional `MicrosoftTeams` module during report runs and added cleaner fallback behavior for `Microsoft.Identity.Client` version conflicts.
- Switched SharePoint discovery to the broader Graph site enumeration path to avoid noisy unsupported-filter warnings.
- Hardened runtime count handling so verbose/report output does not fail when a cmdlet result collapses to a single object instead of an array.

## v1.0.0 - 2026-04-16

Initial public release.

- Added `Export-M365TenantMigrationReport.ps1` for interactive source-tenant inventory and migration reporting.
- Added browser-friendly HTML output with section search, paging, domain pills, summary metrics, and collection warnings.
- Added CSV sidecar exports for every report section and summary dataset.
- Added Entra user, mailbox, alias, distribution group, dynamic distribution group, Teams, OneDrive, and SharePoint inventory coverage.
- Added detailed distribution group membership and team membership exports.
- Added primary-email domain scoping for multi-domain source tenants.
- Added `Probe-M365Tenant.ps1` for fast Graph and Exchange diagnostics.
- Added optional workload switches to skip Teams, OneDrive, or SharePoint collection when permissions or time are constrained.
