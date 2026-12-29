function Import-ADPENActiveDirectoryModule {
    [CmdletBinding()]
    param()

    if (-not (Get-Command -Name 'Get-ADUser' -ErrorAction SilentlyContinue)) {
        Import-Module -Name 'ActiveDirectory' -ErrorAction Stop
    }
}

function Get-ADPENResolvedDomain {
    <#
    .SYNOPSIS
        Resolves the list of target Active Directory domain FQDNs based on scope configuration.
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter()]
        [ValidateSet('CurrentDomain', 'Forest', 'Explicit')]
        [string]$Scope = 'CurrentDomain',

        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$Domains = @()
    )

    if ($Scope -eq 'Explicit') {
        $explicitList = @(
            $Domains |
                Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
                ForEach-Object { $_.Trim() } |
                Select-Object -Unique
        )
        if ($explicitList.Count -eq 0) {
            throw "No domain FQDNs were supplied for Explicit directory scope."
        }
        foreach ($dom in $explicitList) {
            if ($dom -match ':(3268|3269)$') {
                throw "Domain target '$dom' specifies a Global Catalog port (3268/3269). msDS-UserPasswordExpiryTimeComputed requires querying a Domain Controller directly."
            }
        }
        return $explicitList
    }

    Import-ADPENActiveDirectoryModule

    if ($Scope -eq 'Forest') {
        $forest = Get-ADForest -ErrorAction Stop
        if ($null -eq $forest -or $null -eq $forest.Domains -or @($forest.Domains).Count -eq 0) {
            throw 'Get-ADForest did not return any Active Directory domains.'
        }
        return @($forest.Domains | ForEach-Object { ([string]$_).Trim() })
    }

    $currentDomain = Get-ADDomain -ErrorAction Stop
    if ($null -eq $currentDomain -or [string]::IsNullOrWhiteSpace([string]$currentDomain.DNSRoot)) {
        throw 'Get-ADDomain did not return a valid domain DNSRoot.'
    }

    return @(([string]$currentDomain.DNSRoot).Trim())
}

function Get-ADUserExpiryRaw {
    <#
    .SYNOPSIS
        Thin Active Directory Web Services (ADWS) query boundary for retrieving raw user expiry attributes.
    #>
    [CmdletBinding()]
    [OutputType([object[]])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DomainFqdn,

        [Parameter(Mandatory = $true)]
        [string]$LdapFilter,

        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$SearchBase = ''
    )

    if ($DomainFqdn -match ':(3268|3269)$') {
        throw "Refusing to query Global Catalog endpoint '$DomainFqdn'. msDS-UserPasswordExpiryTimeComputed returns null on Global Catalog ports."
    }

    Import-ADPENActiveDirectoryModule

    $queryParams = @{
        Server      = $DomainFqdn.Trim()
        LDAPFilter  = $LdapFilter
        Properties  = @(
            'ObjectGUID',
            'SamAccountName',
            'UserPrincipalName',
            'DisplayName',
            'mail',
            'PasswordNeverExpires',
            'pwdLastSet',
            'msDS-UserPasswordExpiryTimeComputed',
            'msDS-ResultantPSO'
        )
        ErrorAction = 'Stop'
    }

    if (-not [string]::IsNullOrWhiteSpace($SearchBase)) {
        $queryParams['SearchBase'] = $SearchBase.Trim()
    }

    return @(Get-ADUser @queryParams)
}
