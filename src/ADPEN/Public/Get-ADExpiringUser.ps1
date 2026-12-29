function Invoke-ADPENDiscovery {
    <#
    .SYNOPSIS
        Shared internal Active Directory discovery engine returning both total evaluated count and matching expiring users.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$TargetDomains,

        [Parameter()]
        [AllowEmptyString()]
        [string]$SearchBase = '',

        [Parameter(Mandatory = $true)]
        [double]$UpperWindowDays,

        [Parameter(Mandatory = $true)]
        [int]$MaxExpiredDays,

        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$ExemptSamAccountNames = @(),

        [Parameter()]
        [AllowEmptyString()]
        [string]$FilterSamAccountName = '',

        [Parameter()]
        [AllowEmptyString()]
        [string]$FilterDisplayName = '',

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow,

        [Parameter()]
        [int[]]$MilestoneDays = @(14, 7, 3, 1),

        [Parameter()]
        [bool]$NotifyOnExpiryDay = $true
    )

    $utcNow = $ReferenceUtc.ToUniversalTime()

    $clauses = [System.Collections.Generic.List[string]]::new()
    $clauses.Add('(objectCategory=person)')
    $clauses.Add('(objectClass=user)')
    $clauses.Add('(!(userAccountControl:1.2.840.113556.1.4.803:=2))')
    $clauses.Add('(!(userAccountControl:1.2.840.113556.1.4.803:=65536))')
    $clauses.Add('(mail=*)')

    if (-not [string]::IsNullOrWhiteSpace($FilterSamAccountName)) {
        $escapedSam = ConvertTo-EscapedLdapFilter -Value $FilterSamAccountName.Trim()
        $clauses.Add("(sAMAccountName=$escapedSam)")
    } elseif (-not [string]::IsNullOrWhiteSpace($FilterDisplayName)) {
        $escapedDisplay = ConvertTo-EscapedLdapFilter -Value $FilterDisplayName.Trim()
        $clauses.Add("(displayName=$escapedDisplay)")
    }

    $ldapFilter = "(&$($clauses -join ''))"

    $exemptSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($ex in @($ExemptSamAccountNames)) {
        if ($null -ne $ex -and -not [string]::IsNullOrWhiteSpace([string]$ex)) {
            $null = $exemptSet.Add(([string]$ex).Trim())
        }
    }

    $totalEvaluated = 0
    $results = [System.Collections.Generic.List[pscustomobject]]::new()

    foreach ($domainFqdn in $TargetDomains) {
        if ([string]::IsNullOrWhiteSpace($domainFqdn)) {
            continue
        }

        $rawUsers = @(Get-ADUserExpiryRaw -DomainFqdn $domainFqdn -LdapFilter $ldapFilter -SearchBase $SearchBase)
        foreach ($user in $rawUsers) {
            if ($null -eq $user) {
                continue
            }

            $totalEvaluated++

            $sam = ''
            try {
                if (-not $user.PSObject.Properties['SamAccountName'] -or [string]::IsNullOrWhiteSpace([string]$user.SamAccountName)) {
                    continue
                }
                $sam = ConvertTo-SafeHeaderText -Value ([string]$user.SamAccountName)
                if ($exemptSet.Contains($sam)) {
                    continue
                }

                $pwdNeverExpires = ($user.PSObject.Properties['PasswordNeverExpires'] -and [bool]$user.PasswordNeverExpires)
                $rawExpiry = if ($user.PSObject.Properties['msDS-UserPasswordExpiryTimeComputed']) {
                    $user.'msDS-UserPasswordExpiryTimeComputed'
                } else {
                    $null
                }

                $eval = ConvertFrom-ADExpiryFileTime `
                    -RawExpiryFileTime $rawExpiry `
                    -PasswordNeverExpires $pwdNeverExpires `
                    -ReferenceUtc $utcNow `
                    -MilestoneDays $MilestoneDays `
                    -NotifyOnExpiryDay $NotifyOnExpiryDay

                if (-not $eval.IsActionable) {
                    if ($eval.Status -eq 'Unavailable') {
                        Write-Verbose "Skipping user '$sam' in '$domainFqdn': msDS-UserPasswordExpiryTimeComputed is unavailable."
                    }
                    continue
                }

                if ($MaxExpiredDays -eq 0 -and $eval.TimeRemaining.Ticks -le 0L) {
                    continue
                }

                if ($eval.TotalDays -gt $UpperWindowDays -or $eval.TotalDays -lt (-1.0 * [double]$MaxExpiredDays)) {
                    continue
                }

                $mailVal = if ($user.PSObject.Properties['mail'] -and -not [string]::IsNullOrWhiteSpace([string]$user.mail)) {
                    ConvertTo-SafeHeaderText -Value ([string]$user.mail)
                } else {
                    ''
                }
                if ([string]::IsNullOrWhiteSpace($mailVal)) {
                    Write-Warning "Skipping user '$sam' in '$domainFqdn': mail attribute is empty."
                    continue
                }
                $null = [System.Net.Mail.MailAddress]::new($mailVal)

                $objGuid = if ($user.PSObject.Properties['ObjectGUID'] -and $null -ne $user.ObjectGUID -and -not [string]::IsNullOrWhiteSpace([string]$user.ObjectGUID)) {
                    ([string]$user.ObjectGUID).Trim()
                } else {
                    "$($domainFqdn.ToLowerInvariant())/$($sam.ToLowerInvariant())"
                }

                $upn = if ($user.PSObject.Properties['UserPrincipalName'] -and -not [string]::IsNullOrWhiteSpace([string]$user.UserPrincipalName)) {
                    ConvertTo-SafeHeaderText -Value ([string]$user.UserPrincipalName)
                } else {
                    ''
                }

                $displayName = if ($user.PSObject.Properties['DisplayName'] -and -not [string]::IsNullOrWhiteSpace([string]$user.DisplayName)) {
                    ConvertTo-SafeHeaderText -Value ([string]$user.DisplayName)
                } else {
                    $sam
                }

                $resultantPso = if ($user.PSObject.Properties['msDS-ResultantPSO'] -and -not [string]::IsNullOrWhiteSpace([string]$user.'msDS-ResultantPSO')) {
                    ConvertTo-SafeHeaderText -Value ([string]$user.'msDS-ResultantPSO')
                } else {
                    $null
                }

                $pwdLastSetRaw = 0L
                $pwdLastSetUtc = $null
                if ($user.PSObject.Properties['pwdLastSet'] -and $null -ne $user.pwdLastSet) {
                    $pwdLastSetRaw = [int64]$user.pwdLastSet
                    if ($pwdLastSetRaw -gt 0L -and $pwdLastSetRaw -lt 2650467743999999999L) {
                        $pwdLastSetUtc = [datetime]::FromFileTimeUtc($pwdLastSetRaw)
                    }
                }

                $record = [pscustomobject]@{
                    PSTypeName         = 'ADPEN.ExpiringUser'
                    Domain             = $domainFqdn.Trim()
                    ObjectGUID         = $objGuid
                    SamAccountName     = $sam
                    UserPrincipalName  = $upn
                    DisplayName        = $displayName
                    Mail               = $mailVal
                    ResultantPSO       = $resultantPso
                    PwdLastSetFileTime = $pwdLastSetRaw
                    PasswordLastSetUtc = $pwdLastSetUtc
                    ExpiresUtc         = [datetime]$eval.ExpiresUtc
                    TimeRemaining      = [timespan]$eval.TimeRemaining
                    DaysRemaining      = [int]$eval.DaysRemaining
                    MilestoneBucket    = $eval.MilestoneBucket
                    Status             = [string]$eval.Status
                }
                $results.Add($record)
            } catch {
                $userLabel = if (-not [string]::IsNullOrEmpty($sam)) { $sam } else { '<unknown>' }
                Write-Warning "Skipping user '$userLabel' in '$domainFqdn' due to attribute error: $($_.Exception.Message)"
                continue
            }
        }
    }

    return [pscustomobject]@{
        DomainsQueried      = $TargetDomains
        TotalEvaluatedUsers = $totalEvaluated
        ExpiringUsers       = $results.ToArray()
    }
}

function Get-ADExpiringUser {
    <#
    .SYNOPSIS
        Queries Active Directory for enabled user accounts with soon-to-expire or recently expired passwords.
    .DESCRIPTION
        Read-only discovery cmdlet that queries per-domain Domain Controllers via ADWS (TCP 9389) for
        msDS-UserPasswordExpiryTimeComputed and msDS-ResultantPSO, honouring Fine-Grained Password Policies
        and [MS-ADTS] sec. 3.1.1.4.5.33 sentinel values without sending any emails.
    .PARAMETER ConfigPath
        Optional path to an ADPEN config.psd1 file used to populate default scope, exemptions, and thresholds.
    .PARAMETER Domain
        Explicit Active Directory domain FQDN(s) to query (for example, 'corp.example.com').
    .PARAMETER Forest
        Switch to iterate and query every domain in the current Active Directory forest.
    .PARAMETER SearchBase
        Optional Distinguished Name (DN) to scope user discovery to a specific Organizational Unit.
    .PARAMETER IncludeWithinDays
        Upper threshold in days prior to password expiration to include in results (default: 14).
    .PARAMETER MaxExpiredDays
        Maximum days after password expiration to include in results (default: 7; 0 excludes expired accounts).
    .PARAMETER ExemptSamAccountNames
        Array of sAMAccountName values excluded from results (case-insensitive).
    .PARAMETER SamAccountName
        Optional single sAMAccountName filter (escaped per RFC 4515).
    .PARAMETER ReferenceUtc
        Optional UTC reference timestamp for deterministic evaluation.
    .EXAMPLE
        Get-ADExpiringUser -IncludeWithinDays 14 -MaxExpiredDays 0
        Lists enabled accounts in the current AD domain whose passwords expire within the next 14 days.
    .EXAMPLE
        Get-ADExpiringUser -Domain 'corp.example.com', 'emea.example.com' -IncludeWithinDays 7
        Audits accounts expiring within 7 days across two specified domains.
    #>
    [CmdletBinding()]
    [OutputType('ADPEN.ExpiringUser')]
    param(
        [Parameter()]
        [string]$ConfigPath,

        [Parameter()]
        [string[]]$Domain,

        [Parameter()]
        [switch]$Forest,

        [Parameter()]
        [string]$SearchBase = '',

        [Parameter()]
        [ValidateRange(0, 3650)]
        [int]$IncludeWithinDays = 14,

        [Parameter()]
        [ValidateRange(0, 3650)]
        [int]$MaxExpiredDays = 7,

        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$ExemptSamAccountNames = @(),

        [Parameter()]
        [string]$SamAccountName = '',

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow
    )

    $cfg = $null
    if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
        $cfg = Import-ADPENConfig -ConfigPath $ConfigPath
    }

    $targetDomains = if ($PSBoundParameters.ContainsKey('Domain') -and $null -ne $Domain -and @($Domain).Count -gt 0) {
        Get-ADPENResolvedDomain -Scope 'Explicit' -Domains $Domain
    } elseif ($Forest) {
        Get-ADPENResolvedDomain -Scope 'Forest'
    } elseif ($null -ne $cfg) {
        Get-ADPENResolvedDomain -Scope ([string]$cfg.Directory.Scope) -Domains $cfg.Directory.Domains
    } else {
        Get-ADPENResolvedDomain -Scope 'CurrentDomain'
    }

    $effectiveSearchBase = if ($PSBoundParameters.ContainsKey('SearchBase')) {
        $SearchBase
    } elseif ($null -ne $cfg) {
        [string]$cfg.Directory.SearchBase
    } else {
        ''
    }

    $effectiveIncludeDays = if ($PSBoundParameters.ContainsKey('IncludeWithinDays')) {
        $IncludeWithinDays
    } elseif ($null -ne $cfg) {
        if ($cfg.Schedule.Mode -eq 'Milestones' -and @($cfg.Schedule.NotificationDays).Count -gt 0) {
            [int]($cfg.Schedule.NotificationDays | Measure-Object -Maximum).Maximum
        } else {
            [int]$cfg.Schedule.DailyWindowStartDays
        }
    } else {
        $IncludeWithinDays
    }

    $effectiveMaxExpired = if ($PSBoundParameters.ContainsKey('MaxExpiredDays')) {
        $MaxExpiredDays
    } elseif ($null -ne $cfg) {
        [int]$cfg.Schedule.MaxExpiredDaysToNotify
    } else {
        $MaxExpiredDays
    }

    $effectiveExempt = if ($PSBoundParameters.ContainsKey('ExemptSamAccountNames')) {
        $ExemptSamAccountNames
    } elseif ($null -ne $cfg) {
        @($cfg.Directory.ExemptSamAccountNames)
    } else {
        @()
    }

    $milestoneDays = if ($null -ne $cfg) { @($cfg.Schedule.NotificationDays) } else { @(14, 7, 3, 1) }
    $notifyExpiryDay = if ($null -ne $cfg) { [bool]$cfg.Schedule.NotifyOnExpiryDay } else { $true }

    $discovery = Invoke-ADPENDiscovery `
        -TargetDomains $targetDomains `
        -SearchBase $effectiveSearchBase `
        -UpperWindowDays ([double]$effectiveIncludeDays) `
        -MaxExpiredDays $effectiveMaxExpired `
        -ExemptSamAccountNames $effectiveExempt `
        -FilterSamAccountName $SamAccountName `
        -ReferenceUtc $ReferenceUtc `
        -MilestoneDays $milestoneDays `
        -NotifyOnExpiryDay $notifyExpiryDay

    foreach ($item in $discovery.ExpiringUsers) {
        Write-Output $item
    }
}
