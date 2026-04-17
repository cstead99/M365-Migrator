[CmdletBinding()]
param(
    [string]$AdminUpn,
    [string]$ExpectedTenantDomain,
    [string]$TenantId
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

function Read-RequiredValue {
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if (-not [string]::IsNullOrWhiteSpace($CurrentValue)) {
        return $CurrentValue.Trim()
    }

    while ($true) {
        $value = Read-Host $Prompt
        if (-not [string]::IsNullOrWhiteSpace($value)) {
            return $value.Trim()
        }
    }
}

function Read-OptionalValue {
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if (-not [string]::IsNullOrWhiteSpace($CurrentValue)) {
        return $CurrentValue.Trim()
    }

    return (Read-Host $Prompt).Trim()
}

function Ensure-Module {
    param([string]$Name)

    if (-not (Get-Module -ListAvailable -Name $Name)) {
        throw "Required module '$Name' is not installed."
    }

    Import-Module $Name -ErrorAction Stop | Out-Null
}

function Write-Step {
    param([string]$Message)
    Write-Host ""
    Write-Host "==> $Message" -ForegroundColor Cyan
}

function Disconnect-Sessions {
    try {
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
    }
    catch {
    }

    try {
        Disconnect-MgGraph | Out-Null
    }
    catch {
    }
}

try {
    $AdminUpn = Read-RequiredValue -Prompt 'Admin sign-in UPN' -CurrentValue $AdminUpn
    $ExpectedTenantDomain = Read-RequiredValue -Prompt 'Expected tenant domain' -CurrentValue $ExpectedTenantDomain
    $TenantId = Read-OptionalValue -Prompt 'Optional tenant ID GUID' -CurrentValue $TenantId

    Ensure-Module -Name 'ExchangeOnlineManagement'
    Ensure-Module -Name 'Microsoft.Graph.Authentication'
    Ensure-Module -Name 'Microsoft.Graph.Users'
    Ensure-Module -Name 'Microsoft.Graph.Identity.DirectoryManagement'

    if (Get-Command -Name 'Select-MgProfile' -ErrorAction SilentlyContinue) {
        Select-MgProfile -Name 'v1.0' | Out-Null
    }

    $graphParams = @{
        Scopes    = @('User.Read.All', 'Directory.Read.All', 'Organization.Read.All')
        NoWelcome = $true
    }
    if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
        $graphParams.TenantId = $TenantId
    }

    Write-Step 'Authenticating to Microsoft Graph'
    Connect-MgGraph @graphParams | Out-Null

    Write-Step 'Authenticating to Exchange Online'
    Connect-ExchangeOnline -UserPrincipalName $AdminUpn -ShowBanner:$false | Out-Null

    Write-Step 'Organization'
    $organization = Get-MgOrganization -All -Property 'id,displayName,verifiedDomains' | Select-Object -First 1
    $verifiedDomains = @($organization.VerifiedDomains | ForEach-Object { $_.Name } | Sort-Object)
    $domainMatch = @($verifiedDomains | Where-Object { $_ -eq $ExpectedTenantDomain }).Count -gt 0
    [pscustomobject]@{
        TenantId            = "$($organization.Id)"
        DisplayName         = $organization.DisplayName
        ExpectedDomain      = $ExpectedTenantDomain
        ExpectedDomainFound = $domainMatch
        VerifiedDomains     = ($verifiedDomains -join '; ')
    } | Format-List

    Write-Step 'Get-MgUser Count And Sample'
    $graphUsers = @(Get-MgUser -All -Property 'id,displayName,userPrincipalName,mail,userType,accountEnabled' | Select-Object -First 5)
    $graphUserCount = @(Get-MgUser -All -Property 'id' | Select-Object -ExpandProperty Id).Count
    Write-Host ("Get-MgUser count: {0}" -f $graphUserCount)
    if ($graphUsers.Count -gt 0) {
        $graphUsers | Select-Object DisplayName, UserPrincipalName, Mail, UserType, AccountEnabled | Format-Table -AutoSize
    }
    else {
        Write-Host 'Get-MgUser sample returned 0 rows.'
    }

    Write-Step 'Get-EXOMailbox Count And Sample'
    $mailboxes = @(Get-EXOMailbox -ResultSize Unlimited -Properties DisplayName,PrimarySmtpAddress,RecipientTypeDetails | Select-Object -First 5)
    $mailboxCount = @(Get-EXOMailbox -ResultSize Unlimited -Properties PrimarySmtpAddress | Select-Object -ExpandProperty PrimarySmtpAddress).Count
    Write-Host ("Get-EXOMailbox count: {0}" -f $mailboxCount)
    if ($mailboxes.Count -gt 0) {
        $mailboxes | Select-Object DisplayName, PrimarySmtpAddress, RecipientTypeDetails | Format-Table -AutoSize
    }
    else {
        Write-Host 'Get-EXOMailbox sample returned 0 rows.'
    }

    Write-Step 'Get-DistributionGroup Count And Sample'
    $distributionGroups = @(Get-DistributionGroup -ResultSize Unlimited | Select-Object -First 5)
    $distributionGroupCount = @(Get-DistributionGroup -ResultSize Unlimited | Select-Object -ExpandProperty PrimarySmtpAddress).Count
    Write-Host ("Get-DistributionGroup count: {0}" -f $distributionGroupCount)
    if ($distributionGroups.Count -gt 0) {
        $distributionGroups | Select-Object DisplayName, PrimarySmtpAddress, RecipientTypeDetails | Format-Table -AutoSize
    }
    else {
        Write-Host 'Get-DistributionGroup sample returned 0 rows.'
    }

    Write-Step 'Get-DynamicDistributionGroup Count'
    $dynamicDistributionGroups = @(Get-DynamicDistributionGroup -ResultSize Unlimited | Select-Object -First 5)
    $dynamicDistributionGroupCount = @(Get-DynamicDistributionGroup -ResultSize Unlimited | Select-Object -ExpandProperty PrimarySmtpAddress).Count
    Write-Host ("Get-DynamicDistributionGroup count: {0}" -f $dynamicDistributionGroupCount)
    if ($dynamicDistributionGroups.Count -gt 0) {
        $dynamicDistributionGroups | Select-Object DisplayName, PrimarySmtpAddress, IncludedRecipients | Format-Table -AutoSize
    }
    else {
        Write-Host 'Get-DynamicDistributionGroup sample returned 0 rows.'
    }
}
finally {
    Disconnect-Sessions
}
