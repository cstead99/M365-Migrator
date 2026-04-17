# Microsoft 365 Tenant Migration Inventory

This repo contains a single PowerShell script, [Export-M365TenantMigrationReport.ps1](/Users/csteadman/Documents/dev/o365-migrator/Export-M365TenantMigrationReport.ps1), that inventories a source Microsoft 365 tenant before migration and writes a self-contained HTML report you can open locally in any browser, plus CSV sidecar exports for spreadsheet work.

## What It Collects

- Entra users, UPNs, names, and contact fields
- User, shared, and other Exchange Online mailboxes
- Mail aliases and SMTP collision detection
- Distribution groups and dynamic distribution groups
- Distribution group membership detail
- Teams-backed Microsoft 365 groups
- Team membership detail
- Provisioned OneDrives
- SharePoint site collections
- CSV sidecar exports for every report section

## How To Run

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1
```

You can also prefill values on the command line:

```powershell
pwsh ./Export-M365TenantMigrationReport.ps1 `
  -AdminUpn admin@contoso.com `
  -ExpectedTenantDomain contoso.onmicrosoft.com `
  -TenantId 00000000-0000-0000-0000-000000000000 `
  -PrimaryEmailDomainFilter contoso.com,fabrikam.com `
  -OutputPath ./reports/source-tenant.html
```

## Notes

- The script prompts for interactive authentication.
- Missing PowerShell modules are offered for installation under the current user.
- If you provide `-PrimaryEmailDomainFilter`, the report is scoped to objects whose **primary SMTP address** matches those domains.
- SharePoint site inventory remains tenant-wide because site collections do not map cleanly to a single primary email domain.
- CSV sidecars are written beside the HTML output and respect the same command-line domain scope.

## Recommended Permissions

- Global admin or equivalent read access for Microsoft Graph delegated scopes
- Exchange admin read access for mailbox and group inventory
- Teams admin access is recommended for richer Teams metadata; the script falls back to Exchange-backed group inventory when Teams PowerShell is unavailable
