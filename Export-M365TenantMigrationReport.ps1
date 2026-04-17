[CmdletBinding()]
param(
    [string]$AdminUpn,
    [string]$ExpectedTenantDomain,
    [string]$TenantId,
    [string[]]$PrimaryEmailDomainFilter,
    [string]$OutputPath,
    [switch]$SkipTeams,
    [switch]$SkipOneDrive,
    [switch]$SkipSharePoint
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

$script:Warnings = [System.Collections.Generic.List[string]]::new()
$script:Notes = [System.Collections.Generic.List[string]]::new()
$script:TeamsConnected = $false

function Write-Step {
    param([string]$Message)
    Write-Host ""
    Write-Host "==> $Message" -ForegroundColor Cyan
}

function Write-VerboseSummary {
    param(
        [string]$Label,
        [object]$Value
    )

    Write-Verbose ("{0}: {1}" -f $Label, $Value)
}

function Get-ItemCount {
    param([AllowNull()][object]$InputObject)

    if ($null -eq $InputObject) {
        return 0
    }

    if ($InputObject -is [string]) {
        return 1
    }

    $countProperty = $InputObject.PSObject.Properties['Count']
    if ($null -ne $countProperty -and $null -ne $countProperty.Value) {
        return [int]$countProperty.Value
    }

    if ($InputObject -is [System.Collections.ICollection]) {
        return $InputObject.Count
    }

    if ($InputObject -is [System.Collections.IEnumerable]) {
        return @($InputObject).Count
    }

    return 1
}

function Add-WarningNote {
    param([string]$Message)
    if (-not [string]::IsNullOrWhiteSpace($Message)) {
        $script:Warnings.Add($Message)
        Write-Warning $Message
    }
}

function Add-Note {
    param([string]$Message)
    if (-not [string]::IsNullOrWhiteSpace($Message)) {
        $script:Notes.Add($Message)
    }
}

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
        [string]$CurrentValue,
        [string]$DefaultValue = ''
    )

    if (-not [string]::IsNullOrWhiteSpace($CurrentValue)) {
        return $CurrentValue.Trim()
    }

    $fullPrompt = if ([string]::IsNullOrWhiteSpace($DefaultValue)) {
        $Prompt
    }
    else {
        "$Prompt [$DefaultValue]"
    }

    $value = Read-Host $fullPrompt
    if ([string]::IsNullOrWhiteSpace($value)) {
        return $DefaultValue
    }

    return $value.Trim()
}

function Normalize-DomainList {
    param([string[]]$Domains)

    $normalized = foreach ($domain in @($Domains)) {
        foreach ($piece in ("$domain" -split ',')) {
            $candidate = $piece.Trim().ToLowerInvariant()
            if (-not [string]::IsNullOrWhiteSpace($candidate)) {
                $candidate
            }
        }
    }

    return @($normalized | Sort-Object -Unique)
}

function Get-NonNullItems {
    param([object[]]$Items)

    $normalized = foreach ($item in @($Items)) {
        if ($null -ne $item) {
            $item
        }
    }

    return @($normalized)
}

function Get-OptionalDomainFilter {
    param([string[]]$CurrentValue)

    if (@($CurrentValue).Count -gt 0) {
        return Normalize-DomainList $CurrentValue
    }

    $raw = Read-Host 'Optional: scope the report to one or more primary email domains (comma separated, leave blank for all domains)'
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return @()
    }

    return Normalize-DomainList @($raw)
}

function New-EmptyTeamsInventory {
    return [pscustomobject]@{
        Teams       = @()
        Memberships = @()
    }
}

function New-EmptyOneDriveInventory {
    return [pscustomobject]@{
        Rows                = @()
        NotProvisionedCount = 0
        AttemptedUserCount  = 0
    }
}

function Resolve-OutputFilePath {
    param([string]$CurrentValue)

    $defaultName = "m365-tenant-migration-report-{0}.html" -f (Get-Date -Format 'yyyyMMdd-HHmmss')
    $defaultPath = Join-Path -Path (Get-Location) -ChildPath $defaultName
    $selectedPath = Read-OptionalValue -Prompt 'Output HTML file path' -CurrentValue $CurrentValue -DefaultValue $defaultPath

    $expanded = if ([System.IO.Path]::IsPathRooted($selectedPath)) {
        $selectedPath
    }
    else {
        [System.IO.Path]::GetFullPath((Join-Path -Path (Get-Location) -ChildPath $selectedPath))
    }

    if ([System.IO.Directory]::Exists($expanded)) {
        $expanded = Join-Path -Path $expanded -ChildPath $defaultName
    }

    if ([System.IO.Path]::GetExtension($expanded) -eq '') {
        $expanded = "$expanded.html"
    }

    $parent = Split-Path -Path $expanded -Parent
    if (-not [System.IO.Directory]::Exists($parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }

    Write-VerboseSummary -Label 'Resolved HTML output path' -Value $expanded
    return $expanded
}

function Ensure-Module {
    param(
        [Parameter(Mandatory)]
        [string]$Name,
        [switch]$Optional,
        [switch]$DoNotInstallIfMissing
    )

    try {
        if (Get-Module -ListAvailable -Name $Name) {
            Write-VerboseSummary -Label 'Loading installed module' -Value $Name
            Import-Module $Name -ErrorAction Stop | Out-Null
            return $true
        }

        if ($DoNotInstallIfMissing) {
            Write-VerboseSummary -Label 'Module not installed; skipping automatic installation' -Value $Name
            return $false
        }

        $prompt = if ($Optional) {
            "Optional module '$Name' is missing. Install it now for the current user? [Y/N]"
        }
        else {
            "Required module '$Name' is missing. Install it now for the current user? [Y/N]"
        }

        $answer = Read-Host $prompt
        if ($answer -notmatch '^(y|yes)$') {
            if ($Optional) {
                Add-WarningNote "Skipped optional module '$Name'. Related data may be reduced."
                return $false
            }

            throw "Cannot continue without required module '$Name'."
        }

        Write-Step "Installing PowerShell module $Name"
        Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        Import-Module $Name -ErrorAction Stop | Out-Null
        Write-VerboseSummary -Label 'Installed and imported module' -Value $Name
        return $true
    }
    catch {
        if ($Optional) {
            Add-WarningNote "Optional module '$Name' could not be loaded: $($_.Exception.Message)"
            return $false
        }

        throw
    }
}

function Get-LatestAvailableModule {
    param([string]$Name)

    return Get-Module -ListAvailable -Name $Name |
        Sort-Object Version -Descending |
        Select-Object -First 1
}

function Get-LoadedAssemblyVersion {
    param([string]$AssemblyName)

    $assembly = [AppDomain]::CurrentDomain.GetAssemblies() |
        Where-Object { $_.GetName().Name -eq $AssemblyName } |
        Select-Object -First 1

    if ($null -eq $assembly) {
        return $null
    }

    return "$($assembly.GetName().Version)"
}

function Get-ModuleDependencyVersion {
    param(
        [string]$ModuleBase,
        [string]$DependencyName
    )

    if ([string]::IsNullOrWhiteSpace($ModuleBase) -or [string]::IsNullOrWhiteSpace($DependencyName)) {
        return $null
    }

    $depsFile = Get-ChildItem -Path $ModuleBase -Filter '*.deps.json' -Recurse -ErrorAction SilentlyContinue |
        Sort-Object FullName |
        Select-Object -First 1

    if ($null -eq $depsFile) {
        return $null
    }

    $content = Get-Content -LiteralPath $depsFile.FullName -Raw -ErrorAction SilentlyContinue
    if ([string]::IsNullOrWhiteSpace($content)) {
        return $null
    }

    $pattern = [regex]::Escape($DependencyName) + '/(?<Version>\d+\.\d+\.\d+(?:\.\d+)?)'
    $match = [regex]::Match($content, $pattern)
    if (-not $match.Success) {
        return $null
    }

    return $match.Groups['Version'].Value
}

function Get-NestedValue {
    param(
        [object]$InputObject,
        [string[]]$Path
    )

    $current = $InputObject
    foreach ($segment in $Path) {
        if ($null -eq $current) {
            return $null
        }

        if ($current -is [System.Collections.IDictionary] -and $current.Contains($segment)) {
            $current = $current[$segment]
            continue
        }

        $property = $current.PSObject.Properties[$segment]
        if ($null -eq $property) {
            return $null
        }

        $current = $property.Value
    }

    return $current
}

function Get-EmailDomain {
    param([string]$Address)

    if ([string]::IsNullOrWhiteSpace($Address)) {
        return $null
    }

    if ($Address -match '@(?<Domain>[^@]+)$') {
        return $Matches.Domain.ToLowerInvariant()
    }

    return $null
}

function Get-JoinedText {
    param(
        [object]$Value,
        [string]$Separator = ', '
    )

    if ($null -eq $Value) {
        return $null
    }

    if ($Value -is [string]) {
        return $Value
    }

    if ($Value -is [datetime]) {
        return $Value.ToString('u')
    }

    if ($Value -is [System.Collections.IEnumerable]) {
        $items = foreach ($item in $Value) {
            if ($null -eq $item) {
                continue
            }

            $text = "$item".Trim()
            if (-not [string]::IsNullOrWhiteSpace($text)) {
                $text
            }
        }

        return ($items -join $Separator)
    }

    return "$Value"
}

function Convert-ToCsvCell {
    param([object]$Value)

    if ($null -eq $Value) {
        return $null
    }

    if ($Value -is [string]) {
        return $Value
    }

    if ($Value -is [datetime]) {
        return $Value.ToString('u')
    }

    if ($Value -is [bool]) {
        return if ($Value) { 'True' } else { 'False' }
    }

    if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string])) {
        return Get-JoinedText -Value $Value -Separator '; '
    }

    return "$Value"
}

function Convert-ObjectForCsv {
    param([object]$InputObject)

    try {
        $properties = @($InputObject.PSObject.Properties)
        if (@($properties).Count -eq 0) {
            return [pscustomobject]@{
                Value = Convert-ToCsvCell $InputObject
            }
        }

        $ordered = [ordered]@{}
        foreach ($property in $properties) {
            if ($property.Name -like '*Raw') {
                continue
            }

            $ordered[$property.Name] = Convert-ToCsvCell $property.Value
        }

        return [pscustomobject]$ordered
    }
    catch {
        return [pscustomobject]@{
            Value = Convert-ToCsvCell $InputObject
        }
    }
}

function Export-CsvSidecars {
    param(
        [hashtable]$Payload,
        [string]$HtmlPath
    )

    Write-Step 'Writing CSV sidecar exports'

    $outputDirectory = Split-Path -Path $HtmlPath -Parent
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($HtmlPath)
    $writtenFiles = [System.Collections.Generic.List[string]]::new()

    $summaryPath = Join-Path -Path $outputDirectory -ChildPath ("{0}-summary.csv" -f $baseName)
    $summaryRows = foreach ($entry in $Payload.summary.GetEnumerator()) {
        [pscustomobject]@{
            Metric = $entry.Key
            Value  = Convert-ToCsvCell $entry.Value
        }
    }
    $summaryRows | Export-Csv -LiteralPath $summaryPath -NoTypeInformation -Encoding utf8
    $writtenFiles.Add($summaryPath)
    Write-VerboseSummary -Label 'Wrote CSV sidecar' -Value $summaryPath

    $domainsPath = Join-Path -Path $outputDirectory -ChildPath ("{0}-verified-domains.csv" -f $baseName)
    @($Payload.meta.verifiedDomains) | ForEach-Object { [pscustomobject]$_ } | Export-Csv -LiteralPath $domainsPath -NoTypeInformation -Encoding utf8
    $writtenFiles.Add($domainsPath)
    Write-VerboseSummary -Label 'Wrote CSV sidecar' -Value $domainsPath

    foreach ($section in $Payload.sections.GetEnumerator()) {
        $csvPath = Join-Path -Path $outputDirectory -ChildPath ("{0}-{1}.csv" -f $baseName, $section.Key)
        @($section.Value | ForEach-Object { Convert-ObjectForCsv $_ }) | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding utf8
        $writtenFiles.Add($csvPath)
        Write-VerboseSummary -Label 'Wrote CSV sidecar' -Value $csvPath
    }

    Write-VerboseSummary -Label 'Total CSV sidecars written' -Value (Get-ItemCount $writtenFiles)
    return @($writtenFiles)
}

function Get-ProxyAddressEntries {
    param([object]$Addresses)

    $entries = [System.Collections.Generic.List[object]]::new()

    foreach ($address in @($Addresses)) {
        $text = "$address".Trim()
        if ([string]::IsNullOrWhiteSpace($text)) {
            continue
        }

        $addressType = 'SMTP'
        $addressValue = $text
        $separatorIndex = $text.IndexOf(':')
        if ($separatorIndex -gt 0) {
            $addressType = $text.Substring(0, $separatorIndex)
            $addressValue = $text.Substring($separatorIndex + 1)
        }

        $entries.Add([pscustomobject]@{
                Raw       = $text
                Address   = $addressValue
                AddressType = $addressType
                IsPrimary = ($addressType -ceq 'SMTP')
                Domain    = Get-EmailDomain $addressValue
            })
    }

    return @($entries)
}

function Get-ProxyEntryValues {
    param(
        [object[]]$Entries,
        [string]$PropertyName
    )

    $values = foreach ($entry in @($Entries)) {
        if ($null -eq $entry) {
            continue
        }

        if ($entry.PSObject.Properties[$PropertyName]) {
            $value = $entry.$PropertyName
            if (-not [string]::IsNullOrWhiteSpace("$value")) {
                $value
            }
            continue
        }

        $text = "$entry".Trim()
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $text
        }
    }

    return @($values)
}

function Get-ObjectPropertyValues {
    param(
        [object[]]$Items,
        [string]$PropertyName
    )

    $values = foreach ($item in @($Items)) {
        if ($null -eq $item) {
            continue
        }

        $value = Get-NestedValue -InputObject $item -Path @($PropertyName)
        if (-not [string]::IsNullOrWhiteSpace("$value")) {
            $value
        }
    }

    return @($values)
}

function Get-PrimaryAddressFromEntries {
    param(
        [object[]]$Entries,
        [string]$FallbackAddress
    )

    $normalizedEntries = foreach ($entry in @($Entries)) {
        if ($null -eq $entry) {
            continue
        }

        if ($entry.PSObject.Properties['Address']) {
            $entry
            continue
        }

        foreach ($parsedEntry in @(Get-ProxyAddressEntries @($entry))) {
            $parsedEntry
        }
    }

    $primary = @($normalizedEntries | Where-Object { $_.PSObject.Properties['IsPrimary'] -and $_.IsPrimary } | Select-Object -First 1)
    if ($primary.Count -gt 0) {
        return $primary[0].Address
    }

    $smtp = @($normalizedEntries | Where-Object { $_.PSObject.Properties['AddressType'] -and $_.AddressType -match '^(?i)smtp$' } | Select-Object -First 1)
    if ($smtp.Count -gt 0) {
        return $smtp[0].Address
    }

    if (-not [string]::IsNullOrWhiteSpace($FallbackAddress)) {
        return $FallbackAddress
    }

    return $null
}

function Convert-SizeToGiB {
    param([object]$Bytes)

    if ($null -eq $Bytes) {
        return $null
    }

    try {
        return [math]::Round(([double]$Bytes / 1GB), 2)
    }
    catch {
        return $null
    }
}

function Test-DomainMatch {
    param(
        [object]$Row,
        [string]$FieldName,
        [string[]]$Domains
    )

    if (@($Domains).Count -eq 0) {
        return $true
    }

    $value = Get-NestedValue -InputObject $Row -Path @($FieldName)
    if ([string]::IsNullOrWhiteSpace("$value")) {
        return $false
    }

    return @($Domains) -contains "$value".ToLowerInvariant()
}

function Apply-DomainScope {
    param(
        [object[]]$Rows,
        [string]$FieldName,
        [string[]]$Domains
    )

    $normalizedRows = Get-NonNullItems $Rows
    $normalizedDomains = Normalize-DomainList @($Domains)

    if (@($normalizedDomains).Count -eq 0) {
        return @($normalizedRows)
    }

    return @($normalizedRows | Where-Object { Test-DomainMatch -Row $_ -FieldName $FieldName -Domains $normalizedDomains })
}

function Connect-GraphInventory {
    param(
        [string]$ExpectedDomain,
        [string]$TenantIdHint,
        [switch]$IncludeSharePointData,
        [switch]$IncludeOneDriveData
    )

    if (Get-Command -Name 'Select-MgProfile' -ErrorAction SilentlyContinue) {
        Select-MgProfile -Name 'v1.0' | Out-Null
    }
    else {
        Add-Note 'Select-MgProfile is not available in the installed Microsoft Graph module set; using the module default profile.'
    }

    $scopes = @(
        'User.Read.All',
        'Directory.Read.All',
        'Organization.Read.All'
    )

    if ($IncludeSharePointData) {
        $scopes += 'Sites.Read.All'
    }

    if ($IncludeOneDriveData) {
        $scopes += 'Files.Read.All'
    }

    Write-VerboseSummary -Label 'Graph scopes requested' -Value ($scopes -join ', ')
    if (-not [string]::IsNullOrWhiteSpace($TenantIdHint)) {
        Write-VerboseSummary -Label 'Tenant ID hint provided' -Value $TenantIdHint
    }

    $connectParams = @{
        Scopes    = $scopes
        NoWelcome = $true
    }

    if (-not [string]::IsNullOrWhiteSpace($TenantIdHint)) {
        $connectParams.TenantId = $TenantIdHint
    }

    Write-Step 'Authenticating to Microsoft Graph'
    Connect-MgGraph @connectParams | Out-Null

    $organization = Get-MgOrganization -All -Property 'id,displayName,verifiedDomains' | Select-Object -First 1
    if ($null -eq $organization) {
        throw 'Microsoft Graph authentication succeeded, but tenant organization details were not returned.'
    }

    $verifiedDomains = @($organization.VerifiedDomains | ForEach-Object { $_.Name.ToLowerInvariant() })
    if ($verifiedDomains -notcontains $ExpectedDomain.ToLowerInvariant()) {
        throw "Signed in to tenant '$($organization.DisplayName)', but the expected domain '$ExpectedDomain' was not found in verified domains."
    }

    Write-VerboseSummary -Label 'Connected tenant' -Value ("{0} ({1})" -f $organization.DisplayName, $organization.Id)
    Write-VerboseSummary -Label 'Verified domain count' -Value (Get-ItemCount $verifiedDomains)
    return $organization
}

function Get-UserInventory {
    Write-Step 'Collecting Entra users'

    $userProperties = @(
        'id',
        'displayName',
        'givenName',
        'surname',
        'userPrincipalName',
        'mail',
        'mailNickname',
        'proxyAddresses',
        'businessPhones',
        'mobilePhone',
        'otherMails',
        'companyName',
        'department',
        'jobTitle',
        'officeLocation',
        'streetAddress',
        'city',
        'state',
        'postalCode',
        'country',
        'userType',
        'accountEnabled',
        'onPremisesSyncEnabled',
        'createdDateTime'
    )

    $rows = foreach ($user in Get-MgUser -All -Property $userProperties) {
        $proxyEntries = Get-ProxyAddressEntries $user.ProxyAddresses
        $proxyRawValues = Get-ProxyEntryValues -Entries $proxyEntries -PropertyName 'Raw'
        $primaryEmail = Get-PrimaryAddressFromEntries -Entries $proxyEntries -FallbackAddress $user.Mail
        $primaryDomain = Get-EmailDomain $primaryEmail

        [pscustomobject]@{
            Id                   = "$($user.Id)"
            DisplayName          = $user.DisplayName
            GivenName            = $user.GivenName
            Surname              = $user.Surname
            UserPrincipalName    = $user.UserPrincipalName
            EntraUsername        = $user.UserPrincipalName
            MailNickname         = $user.MailNickname
            PrimaryEmail         = $primaryEmail
            PrimaryEmailDomain   = $primaryDomain
            IdentityDomain       = Get-EmailDomain $user.UserPrincipalName
            Mail                 = $user.Mail
            UserType             = $user.UserType
            AccountEnabled       = $user.AccountEnabled
            OnPremisesSyncEnabled = $user.OnPremisesSyncEnabled
            BusinessPhones       = Get-JoinedText $user.BusinessPhones
            MobilePhone          = $user.MobilePhone
            OtherMails           = Get-JoinedText $user.OtherMails
            CompanyName          = $user.CompanyName
            Department           = $user.Department
            JobTitle             = $user.JobTitle
            OfficeLocation       = $user.OfficeLocation
            StreetAddress        = $user.StreetAddress
            City                 = $user.City
            State                = $user.State
            PostalCode           = $user.PostalCode
            Country              = $user.Country
            CreatedDateTime      = Get-JoinedText $user.CreatedDateTime
            ProxyAddresses       = Get-JoinedText -Value $proxyRawValues -Separator "`n"
            ProxyAddressesRaw    = @($proxyRawValues)
            ProxyCount           = @($proxyEntries).Count
        }
    }

    $sorted = @($rows | Sort-Object DisplayName, UserPrincipalName)
    Write-VerboseSummary -Label 'Collected Entra users' -Value (Get-ItemCount $sorted)
    return $sorted
}

function Get-MailboxInventory {
    Write-Step 'Collecting Exchange Online mailboxes'

    $properties = @(
        'DisplayName',
        'Alias',
        'PrimarySmtpAddress',
        'UserPrincipalName',
        'RecipientTypeDetails',
        'EmailAddresses',
        'ArchiveStatus',
        'ExternalDirectoryObjectId',
        'WhenCreatedUTC'
    )

    $mailboxRows = foreach ($mailbox in Get-EXOMailbox -ResultSize Unlimited -Properties $properties) {
        $proxyEntries = Get-ProxyAddressEntries $mailbox.EmailAddresses
        $proxyRawValues = Get-ProxyEntryValues -Entries $proxyEntries -PropertyName 'Raw'
        $primaryEmail = Get-PrimaryAddressFromEntries -Entries $proxyEntries -FallbackAddress "$($mailbox.PrimarySmtpAddress)"
        $primaryDomain = Get-EmailDomain $primaryEmail

        [pscustomobject]@{
            DisplayName            = $mailbox.DisplayName
            Alias                  = $mailbox.Alias
            PrimaryEmail           = $primaryEmail
            PrimaryEmailDomain     = $primaryDomain
            UserPrincipalName      = $mailbox.UserPrincipalName
            RecipientTypeDetails   = "$($mailbox.RecipientTypeDetails)"
            ArchiveStatus          = "$($mailbox.ArchiveStatus)"
            ExternalDirectoryObjectId = "$($mailbox.ExternalDirectoryObjectId)"
            CreatedDateTimeUtc     = Get-JoinedText $mailbox.WhenCreatedUTC
            EmailAddresses         = Get-JoinedText -Value $proxyRawValues -Separator "`n"
            EmailAddressesRaw      = @($proxyRawValues)
            AliasCount             = @($proxyEntries).Count
        }
    }

    $sorted = @($mailboxRows | Sort-Object DisplayName, PrimaryEmail)
    $result = [pscustomobject]@{
        All    = $sorted
        User   = @($sorted | Where-Object { $_.RecipientTypeDetails -eq 'UserMailbox' })
        Shared = @($sorted | Where-Object { $_.RecipientTypeDetails -eq 'SharedMailbox' })
        Other  = @($sorted | Where-Object { $_.RecipientTypeDetails -notin @('UserMailbox', 'SharedMailbox') })
    }

    Write-VerboseSummary -Label 'Collected total mailboxes' -Value (Get-ItemCount $result.All)
    Write-VerboseSummary -Label 'Collected user mailboxes' -Value (Get-ItemCount $result.User)
    Write-VerboseSummary -Label 'Collected shared mailboxes' -Value (Get-ItemCount $result.Shared)
    Write-VerboseSummary -Label 'Collected other mailboxes' -Value (Get-ItemCount $result.Other)
    return $result
}

function Get-DistributionGroups {
    Write-Step 'Collecting Exchange Online distribution groups'

    $groupRows = [System.Collections.Generic.List[object]]::new()
    $membershipRows = [System.Collections.Generic.List[object]]::new()

    foreach ($group in Get-DistributionGroup -ResultSize Unlimited) {
        $proxyEntries = Get-ProxyAddressEntries $group.EmailAddresses
        $proxyRawValues = Get-ProxyEntryValues -Entries $proxyEntries -PropertyName 'Raw'
        $primaryEmail = Get-PrimaryAddressFromEntries -Entries $proxyEntries -FallbackAddress "$($group.PrimarySmtpAddress)"
        $primaryDomain = Get-EmailDomain $primaryEmail
        $memberList = @()

        try {
            $members = @(Get-DistributionGroupMember -Identity $group.Identity -ResultSize Unlimited)
            $memberList = foreach ($member in $members) {
                $memberAddress = Get-NestedValue -InputObject $member -Path @('PrimarySmtpAddress')
                $memberType = Get-NestedValue -InputObject $member -Path @('RecipientType')
                if ([string]::IsNullOrWhiteSpace("$memberType")) {
                    $memberType = Get-NestedValue -InputObject $member -Path @('RecipientTypeDetails')
                }
                $memberIdentity = if (-not [string]::IsNullOrWhiteSpace("$memberAddress")) {
                    $memberAddress
                }
                else {
                    $fallbackIdentity = Get-NestedValue -InputObject $member -Path @('Alias')
                    if ([string]::IsNullOrWhiteSpace("$fallbackIdentity")) {
                        $member.DisplayName
                    }
                    else {
                        $fallbackIdentity
                    }
                }

                $membershipRows.Add([pscustomobject]@{
                        GroupDisplayName      = $group.DisplayName
                        GroupAlias            = $group.Alias
                        GroupPrimaryEmail     = $primaryEmail
                        GroupPrimaryEmailDomain = $primaryDomain
                        MemberDisplayName     = $member.DisplayName
                        MemberIdentity        = $memberIdentity
                        MemberPrimaryEmail    = $memberAddress
                        MemberEmailDomain     = Get-EmailDomain $memberAddress
                        MemberType            = "$memberType"
                        Source                = 'Exchange Distribution Group'
                    })

                if ([string]::IsNullOrWhiteSpace("$memberAddress")) {
                    $member.DisplayName
                }
                else {
                    "{0} <{1}>" -f $member.DisplayName, $memberAddress
                }
            }
        }
        catch {
            Add-WarningNote "Could not enumerate members for distribution group '$($group.DisplayName)': $($_.Exception.Message)"
        }

        $groupRows.Add([pscustomobject]@{
                DisplayName                   = $group.DisplayName
                Alias                         = $group.Alias
                PrimaryEmail                  = $primaryEmail
                PrimaryEmailDomain            = $primaryDomain
                RecipientTypeDetails          = "$($group.RecipientTypeDetails)"
                HiddenFromAddressListsEnabled = $group.HiddenFromAddressListsEnabled
                RequireSenderAuthenticationEnabled = $group.RequireSenderAuthenticationEnabled
                ManagedBy                     = Get-JoinedText $group.ManagedBy
                MemberCount                   = @($memberList).Count
                Members                       = Get-JoinedText $memberList -Separator "`n"
                EmailAddresses                = Get-JoinedText -Value $proxyRawValues -Separator "`n"
                EmailAddressesRaw             = @($proxyRawValues)
                AliasCount                    = @($proxyEntries).Count
            })
    }

    $result = [pscustomobject]@{
        Groups      = @($groupRows | Sort-Object DisplayName, PrimaryEmail)
        Memberships = @($membershipRows | Sort-Object GroupDisplayName, MemberDisplayName, MemberIdentity)
    }

    Write-VerboseSummary -Label 'Collected distribution groups' -Value (Get-ItemCount $result.Groups)
    Write-VerboseSummary -Label 'Collected distribution group membership rows' -Value (Get-ItemCount $result.Memberships)
    return $result
}

function Get-DynamicDistributionGroups {
    Write-Step 'Collecting dynamic distribution groups'

    $rows = foreach ($group in Get-DynamicDistributionGroup -ResultSize Unlimited) {
        $proxyEntries = Get-ProxyAddressEntries $group.EmailAddresses
        $proxyRawValues = Get-ProxyEntryValues -Entries $proxyEntries -PropertyName 'Raw'
        $primaryEmail = Get-PrimaryAddressFromEntries -Entries $proxyEntries -FallbackAddress "$($group.PrimarySmtpAddress)"
        $primaryDomain = Get-EmailDomain $primaryEmail

        [pscustomobject]@{
            DisplayName         = $group.DisplayName
            Alias               = $group.Alias
            PrimaryEmail        = $primaryEmail
            PrimaryEmailDomain  = $primaryDomain
            RecipientFilter     = $group.RecipientFilter
            IncludedRecipients  = "$($group.IncludedRecipients)"
            ConditionalCompany  = Get-JoinedText $group.ConditionalCompany
            ConditionalDepartment = Get-JoinedText $group.ConditionalDepartment
            ConditionalStateOrProvince = Get-JoinedText $group.ConditionalStateOrProvince
            EmailAddresses      = Get-JoinedText -Value $proxyRawValues -Separator "`n"
            EmailAddressesRaw   = @($proxyRawValues)
            AliasCount          = @($proxyEntries).Count
        }
    }

    $sorted = @($rows | Sort-Object DisplayName, PrimaryEmail)
    Write-VerboseSummary -Label 'Collected dynamic distribution groups' -Value (Get-ItemCount $sorted)
    return $sorted
}

function Get-TeamInventory {
    param([string]$TenantIdentifier)

    Write-Step 'Collecting Teams inventory'

    $teamGroups = @()
    try {
        $teamGroups = @(Get-UnifiedGroup -Filter { ResourceProvisioningOptions -eq "Team" } -IncludeAllProperties -ResultSize Unlimited)
    }
    catch {
        Add-WarningNote "Could not enumerate Teams-backed Microsoft 365 groups from Exchange Online: $($_.Exception.Message)"
    }

    $groupByAlias = @{}
    foreach ($group in $teamGroups) {
        $alias = "$($group.Alias)".Trim().ToLowerInvariant()
        if (-not [string]::IsNullOrWhiteSpace($alias)) {
            $groupByAlias[$alias] = $group
        }
    }

    $teamRows = [System.Collections.Generic.List[object]]::new()
    $teamMembershipRows = [System.Collections.Generic.List[object]]::new()
    $teamsModule = Get-LatestAvailableModule -Name 'MicrosoftTeams'
    $loadedMsalVersion = Get-LoadedAssemblyVersion -AssemblyName 'Microsoft.Identity.Client'
    $teamsMsalVersion = if ($null -ne $teamsModule) {
        Get-ModuleDependencyVersion -ModuleBase $teamsModule.ModuleBase -DependencyName 'Microsoft.Identity.Client'
    }
    else {
        $null
    }

    function Add-TeamMembershipRecord {
        param(
            [string]$TeamDisplayName,
            [string]$TeamAlias,
            [string]$TeamPrimaryEmail,
            [string]$TeamPrimaryEmailDomain,
            [string]$GroupId,
            [string]$MemberDisplayName,
            [string]$MemberIdentity,
            [string]$MemberRole,
            [string]$Source
        )

        $teamMembershipRows.Add([pscustomobject]@{
                TeamDisplayName       = $TeamDisplayName
                TeamAlias             = $TeamAlias
                TeamPrimaryEmail      = $TeamPrimaryEmail
                TeamPrimaryEmailDomain = $TeamPrimaryEmailDomain
                GroupId               = $GroupId
                MemberDisplayName     = $MemberDisplayName
                MemberIdentity        = $MemberIdentity
                MemberRole            = $MemberRole
                MemberEmailDomain     = Get-EmailDomain $MemberIdentity
                Source                = $Source
            })
    }

    if ($null -eq $teamsModule) {
        Add-Note 'MicrosoftTeams PowerShell is not installed. Using Exchange-backed Teams discovery.'
        Write-Verbose 'MicrosoftTeams module is not installed; using Exchange-backed team discovery only.'
    }
    elseif (-not [string]::IsNullOrWhiteSpace($loadedMsalVersion) -and -not [string]::IsNullOrWhiteSpace($teamsMsalVersion) -and $loadedMsalVersion -ne $teamsMsalVersion) {
        Add-Note ("Skipping Teams PowerShell enrichment because the current session already loaded Microsoft.Identity.Client {0}, while MicrosoftTeams {1} expects {2}. Exchange-backed Teams discovery will continue." -f $loadedMsalVersion, $teamsModule.Version, $teamsMsalVersion)
        Write-Verbose ("Skipping MicrosoftTeams import due to Microsoft.Identity.Client version mismatch. Loaded={0}; MicrosoftTeams expects={1}." -f $loadedMsalVersion, $teamsMsalVersion)
    }
    elseif (Ensure-Module -Name 'MicrosoftTeams' -Optional -DoNotInstallIfMissing) {
        Write-Verbose 'MicrosoftTeams module is available; attempting Teams PowerShell enrichment.'
        try {
            Write-Step 'Authenticating to Microsoft Teams'
            if ([string]::IsNullOrWhiteSpace($TenantIdentifier)) {
                Connect-MicrosoftTeams -AccountId $AdminUpn | Out-Null
            }
            else {
                Connect-MicrosoftTeams -TenantId $TenantIdentifier -AccountId $AdminUpn | Out-Null
            }
            $script:TeamsConnected = $true

            foreach ($team in @(Get-Team)) {
                $aliasKey = "$($team.MailNickName)".Trim().ToLowerInvariant()
                $group = if ($groupByAlias.ContainsKey($aliasKey)) { $groupByAlias[$aliasKey] } else { $null }
                $proxyEntries = if ($null -ne $group) { Get-ProxyAddressEntries $group.EmailAddresses } else { @() }
                $proxyRawValues = Get-ProxyEntryValues -Entries $proxyEntries -PropertyName 'Raw'
                $primaryEmail = if ($null -ne $group) {
                    Get-PrimaryAddressFromEntries -Entries $proxyEntries -FallbackAddress "$($group.PrimarySmtpAddress)"
                }
                else {
                    $null
                }
                $primaryDomain = Get-EmailDomain $primaryEmail
                $memberCount = $null

                try {
                    $teamUsers = @(Get-TeamUser -GroupId $team.GroupId)
                    $memberCount = @($teamUsers).Count
                    foreach ($teamUser in $teamUsers) {
                        $memberIdentity = Get-NestedValue -InputObject $teamUser -Path @('User')
                        if ([string]::IsNullOrWhiteSpace("$memberIdentity")) {
                            $memberIdentity = Get-NestedValue -InputObject $teamUser -Path @('UserId')
                        }

                        $memberDisplayName = Get-NestedValue -InputObject $teamUser -Path @('Name')
                        if ([string]::IsNullOrWhiteSpace("$memberDisplayName")) {
                            $memberDisplayName = $memberIdentity
                        }

                        $memberRole = Get-NestedValue -InputObject $teamUser -Path @('Role')
                        if ([string]::IsNullOrWhiteSpace("$memberRole")) {
                            $memberRole = 'Member'
                        }

                        Add-TeamMembershipRecord -TeamDisplayName $team.DisplayName -TeamAlias $team.MailNickName -TeamPrimaryEmail $primaryEmail -TeamPrimaryEmailDomain $primaryDomain -GroupId "$($team.GroupId)" -MemberDisplayName $memberDisplayName -MemberIdentity "$memberIdentity" -MemberRole "$memberRole" -Source 'Teams PowerShell'
                    }
                }
                catch {
                    Add-WarningNote "Could not enumerate membership for team '$($team.DisplayName)': $($_.Exception.Message)"
                }

                $teamRows.Add([pscustomobject]@{
                        DisplayName        = $team.DisplayName
                        Alias              = $team.MailNickName
                        PrimaryEmail       = $primaryEmail
                        PrimaryEmailDomain = $primaryDomain
                        GroupId            = "$($team.GroupId)"
                        Visibility         = Get-JoinedText (Get-NestedValue -InputObject $team -Path @('Visibility'))
                        Archived           = Get-NestedValue -InputObject $team -Path @('Archived')
                        Description        = if ($null -ne $group) { $group.Notes } else { Get-NestedValue -InputObject $team -Path @('Description') }
                        AccessType         = if ($null -ne $group) { "$($group.AccessType)" } else { $null }
                        MemberCount        = $memberCount
                        EmailAddresses     = Get-JoinedText -Value $proxyRawValues -Separator "`n"
                        EmailAddressesRaw  = @($proxyRawValues)
                        AliasCount         = @($proxyEntries).Count
                        Source             = if ($null -ne $group) { 'Teams + Exchange' } else { 'Teams' }
                    })
            }
        }
        catch {
            Add-WarningNote "Teams PowerShell enrichment was unavailable: $($_.Exception.Message)"
        }
    }
    else {
        Add-Note 'MicrosoftTeams PowerShell could not be loaded in this session. Using Exchange-backed Teams discovery.'
        Write-Verbose 'MicrosoftTeams module could not be loaded; using Exchange-backed team discovery only.'
    }

    if ($teamRows.Count -eq 0) {
        foreach ($group in $teamGroups) {
            $proxyEntries = Get-ProxyAddressEntries $group.EmailAddresses
            $proxyRawValues = Get-ProxyEntryValues -Entries $proxyEntries -PropertyName 'Raw'
            $primaryEmail = Get-PrimaryAddressFromEntries -Entries $proxyEntries -FallbackAddress "$($group.PrimarySmtpAddress)"
            $primaryDomain = Get-EmailDomain $primaryEmail
            $membershipCount = 0

            foreach ($linkType in @('Owners', 'Members')) {
                try {
                    $links = @(Get-UnifiedGroupLinks -Identity $group.Identity -LinkType $linkType -ResultSize Unlimited)
                    $membershipCount += @($links).Count
                    foreach ($link in $links) {
                        $memberIdentity = Get-NestedValue -InputObject $link -Path @('PrimarySmtpAddress')
                        if ([string]::IsNullOrWhiteSpace("$memberIdentity")) {
                            $memberIdentity = Get-NestedValue -InputObject $link -Path @('WindowsLiveID')
                        }
                        if ([string]::IsNullOrWhiteSpace("$memberIdentity")) {
                            $memberIdentity = Get-NestedValue -InputObject $link -Path @('Name')
                        }

                        Add-TeamMembershipRecord -TeamDisplayName $group.DisplayName -TeamAlias $group.Alias -TeamPrimaryEmail $primaryEmail -TeamPrimaryEmailDomain $primaryDomain -GroupId "$(Get-NestedValue -InputObject $group -Path @('ExternalDirectoryObjectId'))" -MemberDisplayName $link.DisplayName -MemberIdentity "$memberIdentity" -MemberRole $(if ($linkType -eq 'Owners') { 'Owner' } else { 'Member' }) -Source 'Exchange UnifiedGroupLinks'
                    }
                }
                catch {
                    Add-WarningNote "Could not enumerate $linkType for team '$($group.DisplayName)' via Exchange Online: $($_.Exception.Message)"
                }
            }

            $teamRows.Add([pscustomobject]@{
                    DisplayName        = $group.DisplayName
                    Alias              = $group.Alias
                    PrimaryEmail       = $primaryEmail
                    PrimaryEmailDomain = $primaryDomain
                    GroupId            = Get-JoinedText (Get-NestedValue -InputObject $group -Path @('ExternalDirectoryObjectId'))
                    Visibility         = "$($group.AccessType)"
                    Archived           = $null
                    Description        = $group.Notes
                    AccessType         = "$($group.AccessType)"
                    MemberCount        = $membershipCount
                    EmailAddresses     = Get-JoinedText -Value $proxyRawValues -Separator "`n"
                    EmailAddressesRaw  = @($proxyRawValues)
                    AliasCount         = @($proxyEntries).Count
                    Source             = 'Exchange UnifiedGroup'
                })
        }
    }

    if ($teamRows.Count -gt 0) {
        Add-Note 'Teams are discovered from Microsoft 365 groups provisioned with Teams and enriched with Teams PowerShell when available.'
    }

    $result = [pscustomobject]@{
        Teams       = @($teamRows | Sort-Object DisplayName, PrimaryEmail)
        Memberships = @($teamMembershipRows | Sort-Object TeamDisplayName, MemberRole, MemberDisplayName, MemberIdentity)
    }

    Write-VerboseSummary -Label 'Collected Teams' -Value (Get-ItemCount $result.Teams)
    Write-VerboseSummary -Label 'Collected team membership rows' -Value (Get-ItemCount $result.Memberships)
    return $result
}

function Get-OneDriveInventory {
    param(
        [object[]]$Users,
        [string[]]$DomainScope
    )

    Write-Step 'Collecting OneDrive inventory'

    $eligibleUsers = @($Users | Where-Object { $_.UserType -ne 'Guest' })
    $eligibleUsers = Apply-DomainScope -Rows $eligibleUsers -FieldName 'PrimaryEmailDomain' -Domains $DomainScope
    Write-VerboseSummary -Label 'Eligible OneDrive user accounts' -Value (Get-ItemCount $eligibleUsers)

    $rows = [System.Collections.Generic.List[object]]::new()
    $notProvisionedCount = 0
    $userList = @($eligibleUsers)

    for ($i = 0; $i -lt $userList.Count; $i++) {
        $user = $userList[$i]
        Write-Progress -Activity 'Querying OneDrive inventory' -Status $user.DisplayName -PercentComplete ((($i + 1) / [math]::Max($userList.Count, 1)) * 100)

        try {
            $drive = Get-MgUserDefaultDrive -UserId $user.Id -Property 'id,driveType,name,webUrl,createdDateTime,quota' -ErrorAction Stop
            if ($null -eq $drive) {
                $notProvisionedCount++
                continue
            }

            $quota = Get-NestedValue -InputObject $drive -Path @('Quota')
            $usedBytes = Get-NestedValue -InputObject $quota -Path @('Used')
            $totalBytes = Get-NestedValue -InputObject $quota -Path @('Total')
            $remainingBytes = Get-NestedValue -InputObject $quota -Path @('Remaining')

            $rows.Add([pscustomobject]@{
                    OwnerDisplayName      = $user.DisplayName
                    OwnerUserPrincipalName = $user.UserPrincipalName
                    OwnerPrimaryEmail     = $user.PrimaryEmail
                    OwnerPrimaryEmailDomain = $user.PrimaryEmailDomain
                    DriveId               = "$($drive.Id)"
                    DriveType             = $drive.DriveType
                    Name                  = $drive.Name
                    Url                   = $drive.WebUrl
                    CreatedDateTime       = Get-JoinedText $drive.CreatedDateTime
                    UsedBytes             = $usedBytes
                    UsedGiB               = Convert-SizeToGiB $usedBytes
                    TotalBytes            = $totalBytes
                    TotalGiB              = Convert-SizeToGiB $totalBytes
                    RemainingBytes        = $remainingBytes
                    RemainingGiB          = Convert-SizeToGiB $remainingBytes
                    QuotaState            = Get-NestedValue -InputObject $quota -Path @('State')
                })
        }
        catch {
            $message = $_.Exception.Message
            if ($message -match '404|itemNotFound|ResourceNotFound|Unable to find target address|does not have a drive') {
                $notProvisionedCount++
                continue
            }

            Add-WarningNote "Could not query OneDrive for '$($user.UserPrincipalName)': $message"
        }
    }

    Write-Progress -Activity 'Querying OneDrive inventory' -Completed

    if ($notProvisionedCount -gt 0) {
        Add-Note ("{0} member user account(s) did not return a provisioned OneDrive." -f $notProvisionedCount)
    }

    $result = [pscustomobject]@{
        Rows               = @($rows | Sort-Object OwnerDisplayName, OwnerUserPrincipalName)
        NotProvisionedCount = $notProvisionedCount
        AttemptedUserCount = $userList.Count
    }

    Write-VerboseSummary -Label 'Collected OneDrive rows' -Value (Get-ItemCount $result.Rows)
    Write-VerboseSummary -Label 'Users without provisioned OneDrive' -Value $result.NotProvisionedCount
    return $result
}

function Get-SharePointInventory {
    Write-Step 'Collecting SharePoint site inventory'
    Write-Verbose 'Using broad Microsoft Graph site enumeration because server-side root-site filtering is not supported consistently across tenants.'

    try {
        $sites = @(Get-MgSite -All -Property 'id,displayName,webUrl,createdDateTime,lastModifiedDateTime,siteCollection,sharepointIds')
    }
    catch {
        Add-WarningNote "SharePoint site discovery failed: $($_.Exception.Message)"
        return @()
    }

    $rows = foreach ($site in $sites) {
        $url = Get-NestedValue -InputObject $site -Path @('WebUrl')
        if ([string]::IsNullOrWhiteSpace("$url")) {
            continue
        }

        if ($url -match '-my\.sharepoint\.com/personal/') {
            continue
        }

        $host = $null
        try {
            $host = ([uri]$url).Host
        }
        catch {
            $host = $null
        }

        [pscustomobject]@{
            DisplayName          = if ([string]::IsNullOrWhiteSpace($site.DisplayName)) { $url } else { $site.DisplayName }
            Url                  = $url
            Hostname             = $host
            SiteId               = "$($site.Id)"
            CreatedDateTime      = Get-JoinedText $site.CreatedDateTime
            LastModifiedDateTime = Get-JoinedText $site.LastModifiedDateTime
            SiteCollectionHost   = Get-NestedValue -InputObject $site -Path @('SiteCollection', 'Hostname')
            SharePointSiteId     = Get-NestedValue -InputObject $site -Path @('SharePointIds', 'SiteId')
            SharePointWebId      = Get-NestedValue -InputObject $site -Path @('SharePointIds', 'WebId')
        }
    }

    Add-Note 'SharePoint site discovery uses Microsoft Graph delegated access. If your admin account lacks consent or visibility, this section can be incomplete.'
    $sorted = @($rows | Sort-Object Url)
    Write-VerboseSummary -Label 'Collected SharePoint sites' -Value (Get-ItemCount $sorted)
    return $sorted
}

function Add-AliasEntries {
    param(
        [System.Collections.Generic.List[object]]$Target,
        [string]$ObjectType,
        [string]$DisplayName,
        [string]$Identity,
        [string]$PrimaryEmail,
        [string]$PrimaryEmailDomain,
        [string[]]$ProxyAddresses
    )

    $entries = @(Get-ProxyAddressEntries $ProxyAddresses)
    if (@($entries).Count -eq 0 -and -not [string]::IsNullOrWhiteSpace($PrimaryEmail)) {
        $entries = @([pscustomobject]@{
                Raw       = "SMTP:$PrimaryEmail"
                Address   = $PrimaryEmail
                AddressType = 'SMTP'
                IsPrimary = $true
                Domain    = Get-EmailDomain $PrimaryEmail
            })
    }

    foreach ($entry in $entries) {
        if ($null -eq $entry) {
            continue
        }

        if (-not $entry.PSObject.Properties['Address']) {
            foreach ($normalizedEntry in @(Get-ProxyAddressEntries @($entry))) {
                $entry = $normalizedEntry
            }
        }

        $Target.Add([pscustomobject]@{
                Address            = $entry.Address
                AddressDomain      = $entry.Domain
                AddressType        = $entry.AddressType
                IsPrimary          = $entry.IsPrimary
                ObjectType         = $ObjectType
                DisplayName        = $DisplayName
                Identity           = $Identity
                PrimaryEmail       = $PrimaryEmail
                PrimaryEmailDomain = $PrimaryEmailDomain
            })
    }
}

function Add-AliasEntriesFromCollection {
    param(
        [System.Collections.Generic.List[object]]$Target,
        [object[]]$Items,
        [string]$ObjectType,
        [string]$DisplayNameProperty,
        [string]$IdentityProperty,
        [string]$PrimaryEmailProperty,
        [string]$PrimaryEmailDomainProperty,
        [string]$ProxyAddressesProperty
    )

    foreach ($item in @($Items)) {
        if ($null -eq $item) {
            continue
        }

        $displayName = Get-NestedValue -InputObject $item -Path @($DisplayNameProperty)
        $identity = Get-NestedValue -InputObject $item -Path @($IdentityProperty)
        $primaryEmail = Get-NestedValue -InputObject $item -Path @($PrimaryEmailProperty)
        $primaryEmailDomain = Get-NestedValue -InputObject $item -Path @($PrimaryEmailDomainProperty)
        $proxyAddresses = Get-NestedValue -InputObject $item -Path @($ProxyAddressesProperty)

        if ([string]::IsNullOrWhiteSpace("$displayName") -and [string]::IsNullOrWhiteSpace("$primaryEmail") -and [string]::IsNullOrWhiteSpace("$identity")) {
            Add-WarningNote "Skipped an unexpected '$ObjectType' record while building alias directory because it did not expose recognizable identity fields."
            continue
        }

        Add-AliasEntries -Target $Target -ObjectType $ObjectType -DisplayName "$displayName" -Identity "$identity" -PrimaryEmail "$primaryEmail" -PrimaryEmailDomain "$primaryEmailDomain" -ProxyAddresses @($proxyAddresses)
    }
}

function Build-AliasDirectory {
    param(
        [object[]]$Users,
        [object[]]$UserMailboxes,
        [object[]]$SharedMailboxes,
        [object[]]$OtherMailboxes,
        [object[]]$DistributionGroups,
        [object[]]$DynamicDistributionGroups,
        [object[]]$Teams
    )

    Write-Step 'Building alias directory and collision summary'

    $aliasEntries = [System.Collections.Generic.List[object]]::new()

    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $Users -ObjectType 'Entra User' -DisplayNameProperty 'DisplayName' -IdentityProperty 'UserPrincipalName' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'ProxyAddressesRaw'
    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $UserMailboxes -ObjectType 'User Mailbox' -DisplayNameProperty 'DisplayName' -IdentityProperty 'UserPrincipalName' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'EmailAddressesRaw'
    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $SharedMailboxes -ObjectType 'Shared Mailbox' -DisplayNameProperty 'DisplayName' -IdentityProperty 'PrimaryEmail' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'EmailAddressesRaw'
    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $OtherMailboxes -ObjectType 'Other Mailbox' -DisplayNameProperty 'DisplayName' -IdentityProperty 'PrimaryEmail' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'EmailAddressesRaw'
    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $DistributionGroups -ObjectType 'Distribution Group' -DisplayNameProperty 'DisplayName' -IdentityProperty 'PrimaryEmail' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'EmailAddressesRaw'
    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $DynamicDistributionGroups -ObjectType 'Dynamic Distribution Group' -DisplayNameProperty 'DisplayName' -IdentityProperty 'PrimaryEmail' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'EmailAddressesRaw'
    Add-AliasEntriesFromCollection -Target $aliasEntries -Items $Teams -ObjectType 'Team' -DisplayNameProperty 'DisplayName' -IdentityProperty 'GroupId' -PrimaryEmailProperty 'PrimaryEmail' -PrimaryEmailDomainProperty 'PrimaryEmailDomain' -ProxyAddressesProperty 'EmailAddressesRaw'

    $sortedEntries = @($aliasEntries | Sort-Object Address, ObjectType, DisplayName)
    $collisions = foreach ($collision in ($sortedEntries |
                Where-Object { $_.AddressType -match '^(?i)smtp$' } |
                Group-Object { $_.Address.ToLowerInvariant() } |
                Where-Object { $_.Count -gt 1 })) {
        $items = @($collision.Group | Sort-Object ObjectType, DisplayName)
        $collisionDomains = foreach ($item in $items) {
            $value = Get-NestedValue -InputObject $item -Path @('PrimaryEmailDomain')
            if (-not [string]::IsNullOrWhiteSpace("$value")) {
                $value
            }
        }
        $collisionObjects = foreach ($item in $items) {
            $objectType = Get-NestedValue -InputObject $item -Path @('ObjectType')
            $displayName = Get-NestedValue -InputObject $item -Path @('DisplayName')
            '{0}: {1}' -f $objectType, $displayName
        }

        [pscustomobject]@{
            Address     = $collision.Name
            ObjectCount = $collision.Count
            Domains     = Get-JoinedText -Value @($collisionDomains | Sort-Object -Unique)
            Objects     = Get-JoinedText -Value @($collisionObjects) -Separator "`n"
        }
    }

    $result = [pscustomobject]@{
        Entries    = $sortedEntries
        Collisions = @($collisions | Sort-Object Address)
    }

    Write-VerboseSummary -Label 'Collected alias directory rows' -Value (Get-ItemCount $result.Entries)
    Write-VerboseSummary -Label 'Detected alias collisions' -Value (Get-ItemCount $result.Collisions)
    return $result
}

function New-ReportPayload {
    param(
        [object]$Tenant,
        [object[]]$Users,
        [object]$Mailboxes,
        [object]$DistributionGroups,
        [object[]]$DynamicDistributionGroups,
        [object]$Teams,
        [object]$OneDrives,
        [object[]]$SharePointSites,
        [object]$Aliases,
        [string[]]$DomainScope
    )

    $effectiveDomainScope = Normalize-DomainList @($DomainScope)

    $domainScopedUsers = Apply-DomainScope -Rows $Users -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedUserMailboxes = Apply-DomainScope -Rows $Mailboxes.User -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedSharedMailboxes = Apply-DomainScope -Rows $Mailboxes.Shared -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedOtherMailboxes = Apply-DomainScope -Rows $Mailboxes.Other -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedDistributionGroups = Apply-DomainScope -Rows $DistributionGroups.Groups -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedDistributionGroupMemberships = Apply-DomainScope -Rows $DistributionGroups.Memberships -FieldName 'GroupPrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedDynamicDistributionGroups = Apply-DomainScope -Rows $DynamicDistributionGroups -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedTeams = Apply-DomainScope -Rows $Teams.Teams -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedTeamMemberships = Apply-DomainScope -Rows $Teams.Memberships -FieldName 'TeamPrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedOneDrives = Apply-DomainScope -Rows $OneDrives.Rows -FieldName 'OwnerPrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedAliases = Apply-DomainScope -Rows $Aliases.Entries -FieldName 'PrimaryEmailDomain' -Domains $effectiveDomainScope
    $domainScopedSharePointSites = Get-NonNullItems $SharePointSites

    $domainScopedCollisions = if (@($effectiveDomainScope).Count -eq 0) {
        Get-NonNullItems $Aliases.Collisions
    }
    else {
        @(Get-NonNullItems $Aliases.Collisions | Where-Object {
                $collisionDomains = Normalize-DomainList @("$(Get-NestedValue -InputObject $_ -Path @('Domains'))")
                @($collisionDomains | Where-Object { @($effectiveDomainScope) -contains $_ }).Count -gt 0
            })
    }

    $availableDomains = @(
        Get-ObjectPropertyValues -Items $domainScopedUsers -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedUserMailboxes -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedSharedMailboxes -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedOtherMailboxes -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedDistributionGroups -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedDynamicDistributionGroups -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedTeams -PropertyName 'PrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedDistributionGroupMemberships -PropertyName 'GroupPrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedTeamMemberships -PropertyName 'TeamPrimaryEmailDomain'
        Get-ObjectPropertyValues -Items $domainScopedOneDrives -PropertyName 'OwnerPrimaryEmailDomain'
    ) | Where-Object { $_ } | Sort-Object -Unique

    if (@($effectiveDomainScope).Count -gt 0) {
        Add-Note ("Report scope is filtered to the following primary email domain(s): {0}" -f (Get-JoinedText $effectiveDomainScope))
    }

    Write-VerboseSummary -Label 'Effective domain scope' -Value $(if (@($effectiveDomainScope).Count -gt 0) { $effectiveDomainScope -join ', ' } else { 'All primary domains' })

    $payload = [ordered]@{
        meta = [ordered]@{
            tenantDisplayName = $Tenant.DisplayName
            tenantId          = "$($Tenant.Id)"
            generatedAt       = (Get-Date).ToString('u')
            verifiedDomains   = @($Tenant.VerifiedDomains | ForEach-Object {
                    [ordered]@{
                        name      = $_.Name
                        isDefault = $_.IsDefault
                        isInitial = $_.IsInitial
                        type      = $_.Type
                    }
                } | Sort-Object name)
            domainScope       = @($effectiveDomainScope)
            availableDomains  = @($availableDomains)
            warnings          = @($script:Warnings)
            notes             = @($script:Notes)
            oneDriveAttemptedUsers = $OneDrives.AttemptedUserCount
            oneDriveNotProvisionedCount = $OneDrives.NotProvisionedCount
        }
        summary = [ordered]@{
            users                     = @($domainScopedUsers).Count
            userMailboxes             = @($domainScopedUserMailboxes).Count
            sharedMailboxes           = @($domainScopedSharedMailboxes).Count
            otherMailboxes            = @($domainScopedOtherMailboxes).Count
            distributionGroups        = @($domainScopedDistributionGroups).Count
            distributionGroupMemberships = @($domainScopedDistributionGroupMemberships).Count
            dynamicDistributionGroups = @($domainScopedDynamicDistributionGroups).Count
            teams                     = @($domainScopedTeams).Count
            teamMemberships           = @($domainScopedTeamMemberships).Count
            oneDrives                 = @($domainScopedOneDrives).Count
            sharePointSites           = @($domainScopedSharePointSites).Count
            aliases                   = @($domainScopedAliases).Count
            aliasCollisions           = @($domainScopedCollisions).Count
        }
        sections = [ordered]@{
            aliasCollisions           = @($domainScopedCollisions)
            users                     = @($domainScopedUsers)
            userMailboxes             = @($domainScopedUserMailboxes)
            sharedMailboxes           = @($domainScopedSharedMailboxes)
            otherMailboxes            = @($domainScopedOtherMailboxes)
            distributionGroups        = @($domainScopedDistributionGroups)
            distributionGroupMemberships = @($domainScopedDistributionGroupMemberships)
            dynamicDistributionGroups = @($domainScopedDynamicDistributionGroups)
            teams                     = @($domainScopedTeams)
            teamMemberships           = @($domainScopedTeamMemberships)
            oneDrives                 = @($domainScopedOneDrives)
            sharePointSites           = @($domainScopedSharePointSites)
            aliases                   = @($domainScopedAliases)
        }
    }

    foreach ($summaryItem in $payload.summary.GetEnumerator()) {
        Write-VerboseSummary -Label ("Report summary {0}" -f $summaryItem.Key) -Value $summaryItem.Value
    }

    return $payload
}

function New-HtmlReport {
    param(
        [hashtable]$Payload,
        [string]$FilePath
    )

    Write-Step 'Writing self-contained HTML report'

    $json = ($Payload | ConvertTo-Json -Depth 16 -Compress)
    $json = $json -replace '</', '<\/'

    $html = @'
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Microsoft 365 Migration Inventory</title>
  <style>
    :root {
      --bg: #f4efe6;
      --bg-strong: #f8f3eb;
      --panel: rgba(255,255,255,0.72);
      --panel-strong: rgba(255,255,255,0.92);
      --ink: #211d18;
      --muted: #645a4f;
      --line: rgba(33,29,24,0.12);
      --accent: #bc5a28;
      --accent-soft: rgba(188,90,40,0.12);
      --accent-strong: #e07a34;
      --success: #2f6e58;
      --shadow: 0 22px 56px rgba(64, 39, 19, 0.1);
      --mono: "SFMono-Regular","Cascadia Code","Consolas",monospace;
      --sans: "Aptos","Segoe UI Variable","Trebuchet MS",sans-serif;
      --display: "Bahnschrift","Aptos Display","Arial Narrow",sans-serif;
      --page: min(1400px, calc(100vw - 48px));
    }

    * { box-sizing: border-box; }

    html {
      scroll-behavior: smooth;
      background:
        radial-gradient(circle at top left, rgba(224,122,52,0.24), transparent 38%),
        linear-gradient(180deg, #efe8dd 0%, #f8f3eb 28%, #f4efe6 100%);
    }

    body {
      margin: 0;
      font-family: var(--sans);
      color: var(--ink);
      background: transparent;
    }

    body::before {
      content: "";
      position: fixed;
      inset: 0;
      background:
        linear-gradient(rgba(33,29,24,0.04) 1px, transparent 1px),
        linear-gradient(90deg, rgba(33,29,24,0.04) 1px, transparent 1px);
      background-size: 36px 36px;
      opacity: 0.25;
      pointer-events: none;
      mask-image: linear-gradient(180deg, rgba(0,0,0,0.9), rgba(0,0,0,0.22));
    }

    a { color: inherit; }

    .shell {
      width: var(--page);
      margin: 0 auto;
      padding: 28px 0 72px;
      position: relative;
      z-index: 1;
    }

    .hero {
      position: relative;
      overflow: hidden;
      border: 1px solid var(--line);
      background:
        linear-gradient(140deg, rgba(255,255,255,0.94), rgba(255,248,240,0.72) 56%, rgba(255,255,255,0.82)),
        linear-gradient(90deg, rgba(188,90,40,0.22), transparent 30%);
      box-shadow: var(--shadow);
      min-height: 58svh;
      display: grid;
      grid-template-columns: 1.4fr 1fr;
    }

    .hero::after {
      content: "";
      position: absolute;
      inset: auto -20% -32% 20%;
      height: 420px;
      background: radial-gradient(circle, rgba(224,122,52,0.24), rgba(224,122,52,0));
      transform: rotate(-10deg);
      pointer-events: none;
    }

    .hero-copy,
    .hero-side {
      padding: 40px clamp(24px, 4vw, 48px);
      position: relative;
      z-index: 1;
    }

    .eyebrow {
      font-size: 0.78rem;
      letter-spacing: 0.18em;
      text-transform: uppercase;
      color: var(--accent);
      margin-bottom: 18px;
      display: inline-flex;
      gap: 10px;
      align-items: center;
    }

    .eyebrow::before {
      content: "";
      display: inline-block;
      width: 42px;
      height: 1px;
      background: currentColor;
    }

    .hero h1 {
      margin: 0;
      font-family: var(--display);
      font-weight: 700;
      font-size: clamp(2.8rem, 7vw, 5.6rem);
      line-height: 0.96;
      max-width: 10ch;
      letter-spacing: 0.01em;
      transform: translateY(16px);
      opacity: 0;
      animation: rise 0.7s ease forwards;
    }

    .hero-lede {
      margin: 18px 0 0;
      font-size: clamp(1rem, 1.8vw, 1.18rem);
      line-height: 1.6;
      color: var(--muted);
      max-width: 55ch;
      transform: translateY(18px);
      opacity: 0;
      animation: rise 0.7s ease 0.12s forwards;
    }

    .hero-meta {
      margin-top: 28px;
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 18px 24px;
      transform: translateY(18px);
      opacity: 0;
      animation: rise 0.7s ease 0.24s forwards;
    }

    .meta-label {
      font-size: 0.76rem;
      letter-spacing: 0.12em;
      text-transform: uppercase;
      color: var(--muted);
      margin-bottom: 5px;
    }

    .meta-value {
      font-size: 1rem;
      line-height: 1.45;
      color: var(--ink);
      word-break: break-word;
    }

    .hero-side {
      display: flex;
      flex-direction: column;
      justify-content: flex-end;
      gap: 26px;
      border-left: 1px solid var(--line);
      background:
        linear-gradient(180deg, rgba(255,255,255,0.04), rgba(188,90,40,0.08)),
        linear-gradient(180deg, rgba(255,255,255,0.3), rgba(255,255,255,0.72));
    }

    .status-block {
      border-top: 1px solid var(--line);
      padding-top: 18px;
    }

    .status-block:first-child {
      border-top: none;
      padding-top: 0;
    }

    .status-title {
      font-size: 0.76rem;
      text-transform: uppercase;
      letter-spacing: 0.12em;
      color: var(--muted);
      margin-bottom: 10px;
    }

    .domain-list,
    .note-list {
      margin: 0;
      padding: 0;
      list-style: none;
      display: grid;
      gap: 8px;
    }

    .domain-list li,
    .note-list li {
      padding-left: 18px;
      position: relative;
      line-height: 1.5;
      color: var(--ink);
    }

    .domain-list li::before,
    .note-list li::before {
      content: "";
      position: absolute;
      left: 0;
      top: 0.72em;
      width: 8px;
      height: 8px;
      background: var(--accent);
      border-radius: 50%;
      transform: translateY(-50%);
    }

    .note-list li {
      color: var(--muted);
    }

    .summary-strip {
      display: grid;
      grid-template-columns: repeat(5, minmax(0, 1fr));
      gap: 0;
      margin-top: 20px;
      border: 1px solid var(--line);
      background: var(--panel-strong);
      box-shadow: var(--shadow);
      overflow: hidden;
    }

    .summary-item {
      padding: 18px 20px;
      border-right: 1px solid var(--line);
      position: relative;
      min-height: 110px;
      display: flex;
      flex-direction: column;
      justify-content: flex-end;
      gap: 6px;
    }

    .summary-item:last-child {
      border-right: none;
    }

    .summary-item::before {
      content: "";
      position: absolute;
      inset: 0 auto auto 0;
      width: 100%;
      height: 2px;
      background: linear-gradient(90deg, var(--accent), rgba(188,90,40,0));
      opacity: 0.7;
    }

    .summary-label {
      font-size: 0.78rem;
      letter-spacing: 0.1em;
      text-transform: uppercase;
      color: var(--muted);
    }

    .summary-value {
      font-family: var(--display);
      font-size: clamp(2rem, 3vw, 3rem);
      line-height: 0.95;
    }

    .summary-detail {
      font-size: 0.92rem;
      color: var(--muted);
    }

    .toolbar {
      position: sticky;
      top: 0;
      z-index: 5;
      margin-top: 18px;
      background: rgba(244,239,230,0.86);
      backdrop-filter: blur(18px);
      border: 1px solid rgba(33,29,24,0.08);
      box-shadow: 0 14px 28px rgba(64, 39, 19, 0.08);
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 18px;
      padding: 16px 18px;
    }

    .toolbar-copy {
      display: grid;
      gap: 10px;
    }

    .toolbar h2 {
      margin: 0;
      font-family: var(--display);
      font-size: 1.2rem;
      letter-spacing: 0.02em;
    }

    .toolbar p {
      margin: 0;
      color: var(--muted);
      line-height: 1.5;
    }

    .domain-pills {
      display: flex;
      flex-wrap: wrap;
      justify-content: flex-end;
      gap: 8px;
      align-content: start;
    }

    .pill {
      border: 1px solid rgba(33,29,24,0.16);
      background: transparent;
      color: var(--ink);
      padding: 8px 12px;
      font: inherit;
      font-size: 0.92rem;
      cursor: pointer;
      transition: transform 140ms ease, background-color 140ms ease, border-color 140ms ease;
    }

    .pill:hover {
      transform: translateY(-1px);
      border-color: rgba(33,29,24,0.28);
    }

    .pill.active {
      background: var(--accent);
      color: white;
      border-color: var(--accent);
    }

    .section-nav {
      margin-top: 28px;
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
    }

    .section-nav a {
      text-decoration: none;
      padding: 9px 12px;
      border: 1px solid var(--line);
      background: rgba(255,255,255,0.72);
      transition: background-color 140ms ease, transform 140ms ease;
    }

    .section-nav a:hover {
      background: white;
      transform: translateY(-1px);
    }

    .sections {
      margin-top: 26px;
      display: grid;
      gap: 22px;
    }

    .section {
      border: 1px solid var(--line);
      background: var(--panel);
      box-shadow: var(--shadow);
      overflow: hidden;
      opacity: 0;
      transform: translateY(20px);
      transition: opacity 320ms ease, transform 320ms ease;
    }

    .section.visible {
      opacity: 1;
      transform: translateY(0);
    }

    .section-head {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 16px;
      align-items: end;
      padding: 20px 22px 14px;
      border-bottom: 1px solid var(--line);
      background: linear-gradient(180deg, rgba(255,255,255,0.72), rgba(255,255,255,0.46));
    }

    .section-title {
      margin: 0;
      font-family: var(--display);
      font-size: 1.38rem;
      letter-spacing: 0.01em;
    }

    .section-caption {
      margin: 6px 0 0;
      color: var(--muted);
      line-height: 1.5;
    }

    .section-count {
      font-size: 0.88rem;
      letter-spacing: 0.1em;
      text-transform: uppercase;
      color: var(--muted);
      white-space: nowrap;
    }

    .section-tools {
      display: grid;
      grid-template-columns: minmax(0, 320px) auto;
      gap: 14px;
      align-items: center;
      padding: 14px 22px;
      border-bottom: 1px solid var(--line);
      background: rgba(255,255,255,0.52);
    }

    .section-tools input {
      width: 100%;
      border: 1px solid rgba(33,29,24,0.14);
      background: rgba(255,255,255,0.82);
      padding: 11px 13px;
      font: inherit;
      outline: none;
    }

    .section-tools input:focus {
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(188,90,40,0.12);
    }

    .scope-note {
      color: var(--muted);
      font-size: 0.9rem;
      text-align: right;
    }

    .table-wrap {
      overflow: auto;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      min-width: 900px;
    }

    th, td {
      padding: 13px 14px;
      vertical-align: top;
      text-align: left;
      border-bottom: 1px solid var(--line);
      font-size: 0.94rem;
      line-height: 1.5;
    }

    th {
      position: sticky;
      top: 0;
      z-index: 1;
      background: rgba(248,243,235,0.96);
      font-size: 0.76rem;
      letter-spacing: 0.1em;
      text-transform: uppercase;
      color: var(--muted);
    }

    tbody tr:hover {
      background: rgba(188,90,40,0.05);
    }

    .mono {
      font-family: var(--mono);
      font-size: 0.88rem;
    }

    .multiline {
      white-space: pre-wrap;
      min-width: 240px;
    }

    .empty {
      padding: 26px 22px 28px;
      color: var(--muted);
      line-height: 1.6;
    }

    .pager {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      padding: 14px 22px 18px;
      color: var(--muted);
      font-size: 0.94rem;
    }

    .pager-controls {
      display: flex;
      gap: 10px;
    }

    .pager button {
      border: 1px solid rgba(33,29,24,0.14);
      background: rgba(255,255,255,0.8);
      color: var(--ink);
      padding: 8px 12px;
      font: inherit;
      cursor: pointer;
    }

    .pager button:disabled {
      cursor: default;
      opacity: 0.45;
    }

    .tag {
      display: inline-flex;
      padding: 3px 8px;
      background: var(--accent-soft);
      color: var(--accent);
      font-size: 0.82rem;
      line-height: 1.3;
      border-radius: 999px;
      margin-right: 6px;
      margin-bottom: 6px;
    }

    .warning-banner {
      margin-top: 18px;
      border: 1px solid rgba(188,90,40,0.18);
      background: rgba(188,90,40,0.08);
      padding: 14px 18px;
      line-height: 1.6;
      color: #7d3e1d;
    }

    .warning-banner strong {
      display: block;
      margin-bottom: 6px;
      font-size: 0.82rem;
      letter-spacing: 0.1em;
      text-transform: uppercase;
    }

    .footer-note {
      margin-top: 26px;
      color: var(--muted);
      line-height: 1.6;
      font-size: 0.94rem;
    }

    @keyframes rise {
      to {
        opacity: 1;
        transform: translateY(0);
      }
    }

    @media (max-width: 1180px) {
      .hero {
        grid-template-columns: 1fr;
        min-height: auto;
      }

      .hero-side {
        border-left: none;
        border-top: 1px solid var(--line);
      }

      .summary-strip {
        grid-template-columns: repeat(2, minmax(0, 1fr));
      }
    }

    @media (max-width: 820px) {
      :root {
        --page: calc(100vw - 24px);
      }

      .shell {
        padding-top: 12px;
      }

      .hero-copy,
      .hero-side {
        padding: 24px 18px;
      }

      .hero-meta,
      .toolbar,
      .section-head,
      .section-tools,
      .pager {
        grid-template-columns: 1fr;
      }

      .summary-strip {
        grid-template-columns: 1fr;
      }

      .domain-pills {
        justify-content: flex-start;
      }

      table {
        min-width: 720px;
      }
    }
  </style>
</head>
<body>
  <div class="shell">
    <section class="hero">
      <div class="hero-copy">
        <div class="eyebrow">Migration Inventory Snapshot</div>
        <h1 id="tenantTitle"></h1>
        <p class="hero-lede" id="heroLede"></p>
        <div class="hero-meta" id="heroMeta"></div>
      </div>
      <aside class="hero-side">
        <div class="status-block">
          <div class="status-title">Verified Domains</div>
          <ul class="domain-list" id="verifiedDomains"></ul>
        </div>
        <div class="status-block">
          <div class="status-title">Report Notes</div>
          <ul class="note-list" id="notes"></ul>
        </div>
      </aside>
    </section>

    <div class="summary-strip" id="summaryStrip"></div>

    <div class="toolbar">
      <div class="toolbar-copy">
        <h2>Domain Scope</h2>
        <p>Filter the migration view by primary email domain. This affects users, mailboxes, groups, Teams, aliases, and OneDrive owners. SharePoint site inventory remains tenant-wide.</p>
      </div>
      <div class="domain-pills" id="domainPills"></div>
    </div>

    <nav class="section-nav" id="sectionNav"></nav>

    <div id="warningBanner"></div>
    <main class="sections" id="sections"></main>

    <p class="footer-note">This file is fully self-contained. Keep it with your project notes as the source-tenant inventory checkpoint before cutover work, remapping, or coexistence cleanup.</p>
  </div>

  <script>
    const REPORT_DATA = __REPORT_DATA_JSON__;

    const sectionDefinitions = [
      {
        key: 'aliasCollisions',
        title: 'Alias Collisions',
        caption: 'SMTP addresses that currently resolve to more than one object in the scoped dataset.',
        domainField: null,
        searchable: true,
        columns: [
          { key: 'Address', label: 'Address', type: 'mono' },
          { key: 'ObjectCount', label: 'Objects' },
          { key: 'Domains', label: 'Domains' },
          { key: 'Objects', label: 'Conflicting Objects', type: 'multiline' }
        ]
      },
      {
        key: 'users',
        title: 'Entra Users',
        caption: 'UPNs, full names, mail identity, and contact fields from Microsoft Entra ID.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Name' },
          { key: 'EntraUsername', label: 'Entra Username', type: 'mono' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'BusinessPhones', label: 'Business Phones' },
          { key: 'MobilePhone', label: 'Mobile' },
          { key: 'Department', label: 'Department' },
          { key: 'JobTitle', label: 'Title' },
          { key: 'ProxyAddresses', label: 'Proxy Addresses', type: 'multiline' }
        ]
      },
      {
        key: 'userMailboxes',
        title: 'User Mailboxes',
        caption: 'Mailbox-bearing user accounts with aliases and archive state.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Mailbox' },
          { key: 'UserPrincipalName', label: 'UPN', type: 'mono' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Alias', label: 'Alias', type: 'mono' },
          { key: 'ArchiveStatus', label: 'Archive' },
          { key: 'EmailAddresses', label: 'Aliases', type: 'multiline' }
        ]
      },
      {
        key: 'sharedMailboxes',
        title: 'Shared Mailboxes',
        caption: 'Shared mailbox inventory with address sets ready for remapping.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Mailbox' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Alias', label: 'Alias', type: 'mono' },
          { key: 'ArchiveStatus', label: 'Archive' },
          { key: 'EmailAddresses', label: 'Aliases', type: 'multiline' }
        ]
      },
      {
        key: 'otherMailboxes',
        title: 'Other Mailboxes',
        caption: 'Room, equipment, discovery, and other mailbox subtypes returned by Exchange Online.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Mailbox' },
          { key: 'RecipientTypeDetails', label: 'Type' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Alias', label: 'Alias', type: 'mono' },
          { key: 'EmailAddresses', label: 'Aliases', type: 'multiline' }
        ]
      },
      {
        key: 'distributionGroups',
        title: 'Distribution Groups',
        caption: 'Mail-enabled distribution groups with member snapshots.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Group' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Alias', label: 'Alias', type: 'mono' },
          { key: 'MemberCount', label: 'Members' },
          { key: 'Members', label: 'Member List', type: 'multiline' },
          { key: 'EmailAddresses', label: 'Aliases', type: 'multiline' }
        ]
      },
      {
        key: 'distributionGroupMemberships',
        title: 'Distribution Group Memberships',
        caption: 'Detailed distribution group membership rows for mapping and reconciliation work.',
        domainField: 'GroupPrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'GroupDisplayName', label: 'Group' },
          { key: 'GroupPrimaryEmail', label: 'Group Email', type: 'mono' },
          { key: 'GroupPrimaryEmailDomain', label: 'Group Domain', type: 'mono' },
          { key: 'MemberDisplayName', label: 'Member' },
          { key: 'MemberIdentity', label: 'Member Identity', type: 'mono' },
          { key: 'MemberPrimaryEmail', label: 'Member Email', type: 'mono' },
          { key: 'MemberType', label: 'Member Type' }
        ]
      },
      {
        key: 'dynamicDistributionGroups',
        title: 'Dynamic Distribution Groups',
        caption: 'Dynamic group rules and target address sets.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Group' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Alias', label: 'Alias', type: 'mono' },
          { key: 'RecipientFilter', label: 'Recipient Filter', type: 'multiline' },
          { key: 'EmailAddresses', label: 'Aliases', type: 'multiline' }
        ]
      },
      {
        key: 'teams',
        title: 'Teams',
        caption: 'Teams-backed Microsoft 365 groups, enriched with Teams PowerShell when available.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Team' },
          { key: 'PrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Alias', label: 'Alias', type: 'mono' },
          { key: 'Visibility', label: 'Visibility' },
          { key: 'Archived', label: 'Archived' },
          { key: 'MemberCount', label: 'Members' },
          { key: 'Description', label: 'Description', type: 'multiline' }
        ]
      },
      {
        key: 'teamMemberships',
        title: 'Team Memberships',
        caption: 'Detailed team owner and member rows for migration mapping and post-cutover validation.',
        domainField: 'TeamPrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'TeamDisplayName', label: 'Team' },
          { key: 'TeamPrimaryEmail', label: 'Team Email', type: 'mono' },
          { key: 'TeamPrimaryEmailDomain', label: 'Team Domain', type: 'mono' },
          { key: 'MemberDisplayName', label: 'Member' },
          { key: 'MemberIdentity', label: 'Member Identity', type: 'mono' },
          { key: 'MemberRole', label: 'Role' },
          { key: 'Source', label: 'Source' }
        ]
      },
      {
        key: 'oneDrives',
        title: 'OneDrives',
        caption: 'Provisioned OneDrive drives keyed back to user identity and domain ownership.',
        domainField: 'OwnerPrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'OwnerDisplayName', label: 'Owner' },
          { key: 'OwnerUserPrincipalName', label: 'UPN', type: 'mono' },
          { key: 'OwnerPrimaryEmail', label: 'Primary Email', type: 'mono' },
          { key: 'OwnerPrimaryEmailDomain', label: 'Primary Domain', type: 'mono' },
          { key: 'Url', label: 'OneDrive URL', type: 'multiline' },
          { key: 'UsedGiB', label: 'Used GiB' },
          { key: 'TotalGiB', label: 'Total GiB' }
        ]
      },
      {
        key: 'sharePointSites',
        title: 'SharePoint Sites',
        caption: 'Tenant-wide SharePoint site collection inventory discovered through Microsoft Graph.',
        domainField: null,
        searchable: true,
        columns: [
          { key: 'DisplayName', label: 'Site' },
          { key: 'Url', label: 'URL', type: 'multiline' },
          { key: 'Hostname', label: 'Host', type: 'mono' },
          { key: 'CreatedDateTime', label: 'Created' },
          { key: 'LastModifiedDateTime', label: 'Last Modified' },
          { key: 'SiteId', label: 'Site Id', type: 'mono' }
        ]
      },
      {
        key: 'aliases',
        title: 'Alias Directory',
        caption: 'Flattened address map across Entra users, mailboxes, groups, and Teams.',
        domainField: 'PrimaryEmailDomain',
        searchable: true,
        columns: [
          { key: 'Address', label: 'Address', type: 'mono' },
          { key: 'AddressType', label: 'Type', type: 'mono' },
          { key: 'IsPrimary', label: 'Primary' },
          { key: 'ObjectType', label: 'Object Type' },
          { key: 'DisplayName', label: 'Object Name' },
          { key: 'PrimaryEmailDomain', label: 'Primary Domain', type: 'mono' }
        ]
      }
    ];

    const state = {
      domains: new Set(REPORT_DATA.meta.domainScope || []),
      query: {},
      page: {}
    };

    const pageSize = 50;

    function escapeHtml(value) {
      return String(value ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
    }

    function formatValue(value, type) {
      if (value === null || value === undefined || value === '') {
        return '<span style="color: var(--muted)">-</span>';
      }

      if (type === 'multiline') {
        return `<div class="multiline">${escapeHtml(String(value)).replace(/\n/g, '<br>')}</div>`;
      }

      if (type === 'mono') {
        return `<span class="mono">${escapeHtml(value)}</span>`;
      }

      if (typeof value === 'boolean') {
        return value ? 'Yes' : 'No';
      }

      return escapeHtml(value);
    }

    function buildSearchBlob(row) {
      return Object.values(row || {}).map((value) => {
        if (Array.isArray(value)) {
          return value.join(' ');
        }
        if (value && typeof value === 'object') {
          return JSON.stringify(value);
        }
        return value ?? '';
      }).join(' ').toLowerCase();
    }

    function activeDomains() {
      return Array.from(state.domains);
    }

    function rowMatchesDomain(row, domainField) {
      if (!domainField) {
        return true;
      }

      const domains = activeDomains();
      if (!domains.length) {
        return true;
      }

      const value = (row?.[domainField] || '').toString().toLowerCase();
      if (!value) {
        return false;
      }

      return domains.includes(value);
    }

    function filteredRows(section) {
      const rows = REPORT_DATA.sections[section.key] || [];
      const query = (state.query[section.key] || '').trim().toLowerCase();
      return rows.filter((row) => rowMatchesDomain(row, section.domainField))
        .filter((row) => !query || buildSearchBlob(row).includes(query));
    }

    function summaryItems() {
      const sectionMap = Object.fromEntries(sectionDefinitions.map((section) => [section.key, filteredRows(section)]));
      return [
        { label: 'Users', value: sectionMap.users.length, detail: 'Entra identities in scope' },
        { label: 'Mailboxes', value: sectionMap.userMailboxes.length + sectionMap.sharedMailboxes.length + sectionMap.otherMailboxes.length, detail: 'User, shared, and other mailbox types' },
        { label: 'Groups', value: sectionMap.distributionGroups.length + sectionMap.dynamicDistributionGroups.length, detail: `${sectionMap.distributionGroupMemberships.length} distribution membership rows` },
        { label: 'Teams / Drives', value: `${sectionMap.teams.length} / ${sectionMap.oneDrives.length}`, detail: `${sectionMap.teamMemberships.length} team membership rows` },
        { label: 'SharePoint / Collisions', value: `${sectionMap.sharePointSites.length} / ${sectionMap.aliasCollisions.length}`, detail: 'Tenant-wide sites and SMTP conflicts' }
      ];
    }

    function renderHero() {
      document.getElementById('tenantTitle').textContent = REPORT_DATA.meta.tenantDisplayName || 'Microsoft 365 Tenant';
      document.getElementById('heroLede').textContent = activeDomains().length
        ? `Migration-focused inventory scoped to ${activeDomains().join(', ')}. The sections below prioritize identity, mailbox, alias, collaboration, and storage data you need before moving to a new tenant.`
        : 'Migration-focused inventory for the source tenant. The sections below prioritize identity, mailbox, alias, collaboration, and storage data you need before moving to a new tenant.';

      const heroMeta = [
        ['Tenant ID', REPORT_DATA.meta.tenantId],
        ['Generated', REPORT_DATA.meta.generatedAt],
        ['Scoped Domains', activeDomains().length ? activeDomains().join(', ') : 'All verified domains'],
        ['OneDrive Discovery', `${REPORT_DATA.meta.oneDriveAttemptedUsers} attempted / ${REPORT_DATA.meta.oneDriveNotProvisionedCount} not provisioned`]
      ];

      document.getElementById('heroMeta').innerHTML = heroMeta.map(([label, value]) => `
        <div>
          <div class="meta-label">${escapeHtml(label)}</div>
          <div class="meta-value">${escapeHtml(value)}</div>
        </div>
      `).join('');

      const verifiedDomains = REPORT_DATA.meta.verifiedDomains || [];
      document.getElementById('verifiedDomains').innerHTML = verifiedDomains.map((domain) => {
        const markers = [
          domain.isDefault ? 'default' : '',
          domain.isInitial ? 'initial' : '',
          domain.type ? `${domain.type}` : ''
        ].filter(Boolean).map((tag) => `<span class="tag">${escapeHtml(tag)}</span>`).join('');
        return `<li><div>${escapeHtml(domain.name)}</div>${markers}</li>`;
      }).join('');

      const notes = REPORT_DATA.meta.notes || [];
      document.getElementById('notes').innerHTML = notes.length
        ? notes.map((note) => `<li>${escapeHtml(note)}</li>`).join('')
        : '<li>No additional notes were captured.</li>';
    }

    function renderSummary() {
      document.getElementById('summaryStrip').innerHTML = summaryItems().map((item) => `
        <div class="summary-item">
          <div class="summary-label">${escapeHtml(item.label)}</div>
          <div class="summary-value">${escapeHtml(item.value)}</div>
          <div class="summary-detail">${escapeHtml(item.detail)}</div>
        </div>
      `).join('');
    }

    function toggleDomain(domain) {
      if (!domain) {
        state.domains.clear();
      } else if (state.domains.has(domain)) {
        state.domains.delete(domain);
      } else {
        state.domains.add(domain);
      }

      for (const section of sectionDefinitions) {
        state.page[section.key] = 1;
      }

      rerender();
    }

    function renderDomainPills() {
      const domains = REPORT_DATA.meta.availableDomains || [];
      const pills = [`<button class="pill ${activeDomains().length ? '' : 'active'}" data-domain="">All domains</button>`]
        .concat(domains.map((domain) => `<button class="pill ${state.domains.has(domain) ? 'active' : ''}" data-domain="${escapeHtml(domain)}">${escapeHtml(domain)}</button>`));
      const container = document.getElementById('domainPills');
      container.innerHTML = pills.join('');
      container.querySelectorAll('button').forEach((button) => {
        button.addEventListener('click', () => toggleDomain(button.dataset.domain));
      });
    }

    function renderWarningBanner() {
      const warnings = REPORT_DATA.meta.warnings || [];
      const banner = document.getElementById('warningBanner');
      if (!warnings.length) {
        banner.innerHTML = '';
        return;
      }

      banner.innerHTML = `
        <div class="warning-banner">
          <strong>Collection Warnings</strong>
          ${warnings.map((warning) => `<div>${escapeHtml(warning)}</div>`).join('')}
        </div>
      `;
    }

    function renderSectionNav() {
      document.getElementById('sectionNav').innerHTML = sectionDefinitions.map((section) => `
        <a href="#section-${escapeHtml(section.key)}">${escapeHtml(section.title)}</a>
      `).join('');
    }

    function renderSection(section) {
      const rows = filteredRows(section);
      const page = Math.max(state.page[section.key] || 1, 1);
      const totalPages = Math.max(Math.ceil(rows.length / pageSize), 1);
      const pageIndex = Math.min(page, totalPages);
      state.page[section.key] = pageIndex;
      const sliceStart = (pageIndex - 1) * pageSize;
      const pageRows = rows.slice(sliceStart, sliceStart + pageSize);
      const queryValue = state.query[section.key] || '';

      const table = pageRows.length ? `
        <div class="table-wrap">
          <table>
            <thead>
              <tr>${section.columns.map((column) => `<th>${escapeHtml(column.label)}</th>`).join('')}</tr>
            </thead>
            <tbody>
              ${pageRows.map((row) => `
                <tr>
                  ${section.columns.map((column) => `<td>${formatValue(row[column.key], column.type)}</td>`).join('')}
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
        <div class="pager">
          <div>Showing ${rows.length ? sliceStart + 1 : 0}-${Math.min(sliceStart + pageSize, rows.length)} of ${rows.length}</div>
          <div class="pager-controls">
            <button data-action="prev" data-section="${escapeHtml(section.key)}" ${pageIndex <= 1 ? 'disabled' : ''}>Previous</button>
            <button data-action="next" data-section="${escapeHtml(section.key)}" ${pageIndex >= totalPages ? 'disabled' : ''}>Next</button>
          </div>
        </div>
      ` : '<div class="empty">No rows matched the current domain scope and section search.</div>';

      const scopeMessage = section.domainField
        ? 'Domain-aware section'
        : 'Tenant-wide section';

      return `
        <section class="section" id="section-${escapeHtml(section.key)}">
          <div class="section-head">
            <div>
              <h3 class="section-title">${escapeHtml(section.title)}</h3>
              <p class="section-caption">${escapeHtml(section.caption)}</p>
            </div>
            <div class="section-count">${rows.length} row${rows.length === 1 ? '' : 's'}</div>
          </div>
          <div class="section-tools">
            <input
              type="search"
              placeholder="Search this section"
              value="${escapeHtml(queryValue)}"
              data-search="${escapeHtml(section.key)}"
            >
            <div class="scope-note">${escapeHtml(scopeMessage)}</div>
          </div>
          ${table}
        </section>
      `;
    }

    function renderSections() {
      const container = document.getElementById('sections');
      container.innerHTML = sectionDefinitions.map(renderSection).join('');

      container.querySelectorAll('input[data-search]').forEach((input) => {
        input.addEventListener('input', (event) => {
          const key = event.target.dataset.search;
          state.query[key] = event.target.value;
          state.page[key] = 1;
          renderSummary();
          renderSections();
          observeSections();
        });
      });

      container.querySelectorAll('button[data-action]').forEach((button) => {
        button.addEventListener('click', () => {
          const key = button.dataset.section;
          const action = button.dataset.action;
          state.page[key] = Math.max((state.page[key] || 1) + (action === 'next' ? 1 : -1), 1);
          renderSections();
          observeSections();
        });
      });
    }

    function observeSections() {
      const sections = document.querySelectorAll('.section');
      const observer = new IntersectionObserver((entries) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) {
            entry.target.classList.add('visible');
            observer.unobserve(entry.target);
          }
        });
      }, { threshold: 0.08 });

      sections.forEach((section) => observer.observe(section));
    }

    function rerender() {
      renderHero();
      renderSummary();
      renderDomainPills();
      renderWarningBanner();
      renderSectionNav();
      renderSections();
      observeSections();
    }

    rerender();
  </script>
</body>
</html>
'@

    $html = $html.Replace('__REPORT_DATA_JSON__', $json)

    Set-Content -LiteralPath $FilePath -Value $html -Encoding utf8
    Write-VerboseSummary -Label 'Wrote HTML report' -Value $FilePath
}

function Disconnect-Sessions {
    try {
        if ($script:TeamsConnected) {
            Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue | Out-Null
        }
    }
    catch {
    }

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
    Add-Note 'Primary email domain filtering is based on the object''s primary SMTP address, not its URL host or every proxy address.'
    Add-Note 'CSV sidecar exports are written beside the HTML report for spreadsheet review and migration mapping.'

    if ($SkipTeams) {
        Add-Note 'Teams collection was skipped by operator request.'
    }

    if ($SkipOneDrive) {
        Add-Note 'OneDrive collection was skipped by operator request.'
    }

    if ($SkipSharePoint) {
        Add-Note 'SharePoint site collection was skipped by operator request.'
    }

    $AdminUpn = Read-RequiredValue -Prompt 'Admin sign-in UPN (for example admin@contoso.com)' -CurrentValue $AdminUpn
    $ExpectedTenantDomain = Read-RequiredValue -Prompt 'Expected tenant domain to validate after sign-in (for example contoso.onmicrosoft.com)' -CurrentValue $ExpectedTenantDomain
    $TenantId = Read-OptionalValue -Prompt 'Optional tenant ID GUID (recommended when your account touches multiple tenants)' -CurrentValue $TenantId
    $PrimaryEmailDomainFilter = Get-OptionalDomainFilter -CurrentValue $PrimaryEmailDomainFilter
    $OutputPath = Resolve-OutputFilePath -CurrentValue $OutputPath

    Write-VerboseSummary -Label 'Expected tenant domain' -Value $ExpectedTenantDomain
    Write-VerboseSummary -Label 'Primary email domain filter' -Value $(if (@($PrimaryEmailDomainFilter).Count -gt 0) { $PrimaryEmailDomainFilter -join ', ' } else { 'None' })
    Write-VerboseSummary -Label 'Skip Teams collection' -Value $SkipTeams.IsPresent
    Write-VerboseSummary -Label 'Skip OneDrive collection' -Value $SkipOneDrive.IsPresent
    Write-VerboseSummary -Label 'Skip SharePoint collection' -Value $SkipSharePoint.IsPresent

    Write-Step 'Checking required modules'
    Ensure-Module -Name 'ExchangeOnlineManagement' | Out-Null
    Ensure-Module -Name 'Microsoft.Graph.Authentication' | Out-Null
    Ensure-Module -Name 'Microsoft.Graph.Users' | Out-Null
    Ensure-Module -Name 'Microsoft.Graph.Identity.DirectoryManagement' | Out-Null
    if (-not $SkipSharePoint) {
        Ensure-Module -Name 'Microsoft.Graph.Sites' | Out-Null
    }
    if (-not $SkipOneDrive) {
        Ensure-Module -Name 'Microsoft.Graph.Files' | Out-Null
    }

    $tenant = Connect-GraphInventory -ExpectedDomain $ExpectedTenantDomain -TenantIdHint $TenantId -IncludeSharePointData:(-not $SkipSharePoint) -IncludeOneDriveData:(-not $SkipOneDrive)
    if ([string]::IsNullOrWhiteSpace($TenantId)) {
        $TenantId = "$($tenant.Id)"
    }

    Write-Step 'Authenticating to Exchange Online'
    Connect-ExchangeOnline -UserPrincipalName $AdminUpn -ShowBanner:$false | Out-Null

    $users = Get-UserInventory
    $mailboxes = Get-MailboxInventory
    $distributionGroups = Get-DistributionGroups
    $dynamicDistributionGroups = Get-DynamicDistributionGroups
    $teams = if ($SkipTeams) {
        New-EmptyTeamsInventory
    }
    else {
        Get-TeamInventory -TenantIdentifier $TenantId
    }
    $oneDrives = if ($SkipOneDrive) {
        New-EmptyOneDriveInventory
    }
    else {
        Get-OneDriveInventory -Users $users -DomainScope $PrimaryEmailDomainFilter
    }
    $sharePointSites = if ($SkipSharePoint) {
        @()
    }
    else {
        Get-SharePointInventory
    }
    $aliasDirectory = Build-AliasDirectory -Users $users -UserMailboxes $mailboxes.User -SharedMailboxes $mailboxes.Shared -OtherMailboxes $mailboxes.Other -DistributionGroups $distributionGroups.Groups -DynamicDistributionGroups $dynamicDistributionGroups -Teams $teams.Teams

    $payload = New-ReportPayload -Tenant $tenant -Users $users -Mailboxes $mailboxes -DistributionGroups $distributionGroups -DynamicDistributionGroups $dynamicDistributionGroups -Teams $teams -OneDrives $oneDrives -SharePointSites $sharePointSites -Aliases $aliasDirectory -DomainScope $PrimaryEmailDomainFilter
    $csvPaths = @(Export-CsvSidecars -Payload $payload -HtmlPath $OutputPath)
    New-HtmlReport -Payload $payload -FilePath $OutputPath

    Write-Host ""
    Write-Host ("Report written to: {0}" -f $OutputPath) -ForegroundColor Green
    Write-Host ("CSV sidecars written: {0}" -f (Get-ItemCount $csvPaths)) -ForegroundColor Green
}
finally {
    Disconnect-Sessions
}
