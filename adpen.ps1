<#
.SYNOPSIS
    Sends email notifications to Active Directory users whose passwords will soon expire or have recently expired.
.DESCRIPTION
    Searches Active Directory via Kerberos-signed/sealed ADWS for enabled user accounts whose passwords
    will expire within PwdNotificationStartInDays or have expired within MaxExpiredDaysToNotify, using
    the Domain Controller's constructed msDS-UserPasswordExpiryTimeComputed attribute (honoring Fine-Grained
    Password Policies and PasswordNeverExpires). Sends each matching user an HTML/plain-text notification
    email and optionally sends a summary report of expired and expiring-today accounts to an administrator.
.PARAMETER ConfigPath
    Path to the PowerShell data file (.psd1) containing site configuration. Defaults to config.psd1 in the
    script directory. Copy config.example.psd1 to config.psd1 and customize before running.
.PARAMETER TestSamAccountName
    Optional SAM account name override that scopes the Active Directory LDAP query to a single account
    for targeted testing without editing config.psd1.
.PARAMETER TestRecipientAddress
    Optional email address override that redirects outbound notification and report emails to a safe test
    mailbox without editing config.psd1.
.EXAMPLE
    .\adpen.ps1 -WhatIf
    Performs an offline dry run using .\config.psd1 without opening any SMTP connections.
.EXAMPLE
    .\adpen.ps1 -TestSamAccountName 'jexample' -TestRecipientAddress 'admin@example.com' -WhatIf
    Simulates notification delivery for user 'jexample' redirected to 'admin@example.com'.
.NOTES
    File Name : adpen.ps1
    Author    : Richard Fleming - rich.fleming@gmail.com
    Requires  : PowerShell 5.1+, ActiveDirectory Module
    Resources : Email template part of https://github.com/mailchimp/email-blueprints and modified
    Release   : 1.1.0
.LINK
    https://github.com/richardfleming/adpen
#>

#Requires -Version 5.1

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
param(
    [Parameter()]
    [string]$ConfigPath = (Join-Path -Path $PSScriptRoot -ChildPath 'config.psd1'),

    [Parameter()]
    [string]$TestSamAccountName,

    [Parameter()]
    [string]$TestRecipientAddress
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function ConvertTo-SafeHeaderText {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )

    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }

    return ($Value -replace '[\r\n\0]', '').Trim()
}

function ConvertTo-EscapedLdapFilter {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Value
    )

    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }

    # RFC 4515 Section 3: escape backslash first to prevent double-escaping subsequent sequences.
    return $Value.
        Replace('\', '\5c').
        Replace('*', '\2a').
        Replace('(', '\28').
        Replace(')', '\29').
        Replace([string][char]0, '\00')
}

<#
 # Simple Template Engine for PowerShell
 # Adapted from Brice Lambson
 # https://www.bricelam.net/2012/09/simple-template-engine-for-powershell.html
 #>
function Resolve-TemplateToken {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Template,

        [Parameter(Mandatory = $true)]
        [hashtable]$Tokens
    )

    return [regex]::Replace(
        $Template,
        '\$(?<tokenName>\w+)\$',
        {
            param($match)
            $tokenName = $match.Groups['tokenName'].Value
            if ($Tokens.ContainsKey($tokenName) -and $null -ne $Tokens[$tokenName]) {
                return [string]$Tokens[$tokenName]
            }
            return ''
        }
    )
}

function Assert-SafeAssetPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Leaf', 'Container')]
        [string]$ExpectedType
    )

    if (-not (Test-Path -LiteralPath $LiteralPath -PathType $ExpectedType)) {
        throw "Required asset path was not found: '$LiteralPath'."
    }

    $item = Get-Item -LiteralPath $LiteralPath -Force -ErrorAction Stop
    if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
        throw "Security check failed: refusing to read symlink or reparse point at '$LiteralPath'."
    }
}

function Import-AdpenConfiguration {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath
    )

    $examplePath = Join-Path -Path $PSScriptRoot -ChildPath 'config.example.psd1'
    if ([string]::IsNullOrWhiteSpace($LiteralPath) -or -not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        throw "Configuration file not found at '$LiteralPath'. Copy '$examplePath' to 'config.psd1' and customize it for your environment before running adpen.ps1."
    }

    $defaults = @{
        PwdNotificationStartInDays = 15
        MaxExpiredDaysToNotify     = 7
        MaxNotificationsPerRun     = 250
        ReportsEnabled             = $true
        SearchBase                 = ''
        SmtpServer                 = ''
        SmtpPort                   = 587
        SmtpEnableSsl              = $true
        SmtpUseDefaultCredentials  = $false
        EmailContactAddress        = ''
        EmailContactDisplayName    = 'IS Support'
        EmailContactSubject        = 'Password Assistance Request'
        EmailReportAddress         = ''
        EmailReportDisplayName     = 'IS Helpdesk'
        EmailReportSubjectPrefix   = 'Report of expired/expiring users for'
        EmailFromAddress           = ''
        EmailFromDisplayName       = 'Automated Password Expiry Notifier'
        EmailExempt                = @()
        TestMode                   = $true
        TestAddress                = ''
        TestSamAccountName         = ''
        TestDisplayName            = ''
    }

    $loaded = Import-PowerShellDataFile -LiteralPath $LiteralPath
    if ($null -eq $loaded) {
        throw "Configuration file '$LiteralPath' did not return a valid hashtable."
    }

    $merged = @{}
    foreach ($key in $defaults.Keys) {
        if ($loaded.ContainsKey($key) -and $null -ne $loaded[$key]) {
            $merged[$key] = $loaded[$key]
        } else {
            $merged[$key] = $defaults[$key]
        }
    }

    foreach ($extraKey in $loaded.Keys) {
        if (-not $defaults.ContainsKey($extraKey)) {
            throw "Unknown configuration setting '$extraKey' in '$LiteralPath'. Compare against '$examplePath'."
        }
    }

    $merged['PwdNotificationStartInDays'] = [int]$merged['PwdNotificationStartInDays']
    $merged['MaxExpiredDaysToNotify']     = [int]$merged['MaxExpiredDaysToNotify']
    $merged['MaxNotificationsPerRun']     = [int]$merged['MaxNotificationsPerRun']
    $merged['ReportsEnabled']             = [bool]$merged['ReportsEnabled']
    $merged['SmtpPort']                   = [int]$merged['SmtpPort']
    $merged['SmtpEnableSsl']              = [bool]$merged['SmtpEnableSsl']
    $merged['SmtpUseDefaultCredentials']  = [bool]$merged['SmtpUseDefaultCredentials']
    $merged['TestMode']                   = [bool]$merged['TestMode']
    $merged['EmailExempt']                = @($merged['EmailExempt'])

    if ($merged['PwdNotificationStartInDays'] -lt 0) {
        throw 'PwdNotificationStartInDays must be greater than or equal to 0.'
    }
    if ($merged['MaxExpiredDaysToNotify'] -lt 0) {
        throw 'MaxExpiredDaysToNotify must be greater than or equal to 0.'
    }
    if ($merged['MaxNotificationsPerRun'] -lt 1) {
        throw 'MaxNotificationsPerRun must be at least 1.'
    }
    if ([string]::IsNullOrWhiteSpace([string]$merged['SmtpServer'])) {
        throw 'SmtpServer must not be empty in configuration.'
    }
    $merged['SmtpServer'] = ConvertTo-SafeHeaderText -Value ([string]$merged['SmtpServer'])

    if ($merged['SmtpPort'] -lt 1 -or $merged['SmtpPort'] -gt 65535) {
        throw 'SmtpPort must be between 1 and 65535.'
    }

    # Validate configured mail addresses up front.
    $fromAddr = ConvertTo-SafeHeaderText -Value ([string]$merged['EmailFromAddress'])
    $fromName = ConvertTo-SafeHeaderText -Value ([string]$merged['EmailFromDisplayName'])
    if ([string]::IsNullOrWhiteSpace($fromAddr)) {
        throw 'EmailFromAddress must not be empty in configuration.'
    }
    $null = [System.Net.Mail.MailAddress]::new($fromAddr, $fromName)

    $contactAddr = ConvertTo-SafeHeaderText -Value ([string]$merged['EmailContactAddress'])
    $contactName = ConvertTo-SafeHeaderText -Value ([string]$merged['EmailContactDisplayName'])
    if ([string]::IsNullOrWhiteSpace($contactAddr)) {
        throw 'EmailContactAddress must not be empty in configuration.'
    }
    $null = [System.Net.Mail.MailAddress]::new($contactAddr, $contactName)

    if ($merged['ReportsEnabled']) {
        $reportAddr = ConvertTo-SafeHeaderText -Value ([string]$merged['EmailReportAddress'])
        $reportName = ConvertTo-SafeHeaderText -Value ([string]$merged['EmailReportDisplayName'])
        if ([string]::IsNullOrWhiteSpace($reportAddr)) {
            throw 'EmailReportAddress must not be empty when ReportsEnabled is $true.'
        }
        $null = [System.Net.Mail.MailAddress]::new($reportAddr, $reportName)
    }

    return $merged
}

function Format-ExpirySummary {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [timespan]$TimeLeft,

        [Parameter(Mandatory = $true)]
        [datetime]$ExpiryLocal,

        [Parameter(Mandatory = $true)]
        [datetime]$NowLocal
    )

    if ($TimeLeft.TotalHours -gt 24.0) {
        $days = [int][math]::Floor($TimeLeft.TotalDays)
        $expireTime = if ($days -eq 1) { '1 day' } else { "$days days" }
        return [pscustomobject]@{
            ExpireText = 'is set to expire in'
            ExpireTime = $expireTime
        }
    }

    if ($TimeLeft.TotalHours -gt 0.0) {
        $dayWord = if ($ExpiryLocal.Date -eq $NowLocal.Date) { 'today' } else { 'tomorrow' }
        $formattedClock = Get-Date -Date $ExpiryLocal -Format 'hh:mm:ss tt zzz'

        if ($TimeLeft.TotalHours -ge 1.0) {
            $hrs = [int][math]::Floor($TimeLeft.TotalHours)
            $hourLabel = if ($hrs -eq 1) { '1 hour' } else { "$hrs hours" }
            $expireTime = "$hourLabel at $formattedClock $dayWord"
        } else {
            $mins = [math]::Max(1, [int][math]::Ceiling($TimeLeft.TotalMinutes))
            $expireTime = "$mins minute(s) at $formattedClock $dayWord"
        }

        return [pscustomobject]@{
            ExpireText = 'is set to expire in'
            ExpireTime = $expireTime
        }
    }

    return [pscustomobject]@{
        ExpireText = 'expired on'
        ExpireTime = (Get-Date -Date $ExpiryLocal -Format 'dddd d MMMM yyyy hh:mm:ss tt zzz')
    }
}

function Send-AdpenMail {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Net.Mail.SmtpClient]$SmtpClient,

        [Parameter(Mandatory = $true)]
        [System.Net.Mail.MailAddress]$FromAddress,

        [Parameter(Mandatory = $true)]
        [System.Net.Mail.MailAddress]$ToAddress,

        [Parameter(Mandatory = $true)]
        [string]$Subject,

        [Parameter(Mandatory = $true)]
        [string]$PlainTextBody,

        [Parameter(Mandatory = $true)]
        [string]$HtmlBody,

        [Parameter(Mandatory = $true)]
        [byte[]]$LogoBytes
    )

    $mailMessage = $null
    $plainView = $null
    $htmlView = $null
    $logoStream = $null
    $logoResource = $null

    try {
        $mailMessage = [System.Net.Mail.MailMessage]::new()
        $mailMessage.From = $FromAddress
        $mailMessage.To.Add($ToAddress)
        $mailMessage.Subject = $Subject
        $mailMessage.SubjectEncoding = [System.Text.Encoding]::UTF8
        $mailMessage.BodyEncoding = [System.Text.Encoding]::UTF8

        $plainView = [System.Net.Mail.AlternateView]::CreateAlternateViewFromString(
            $PlainTextBody,
            [System.Text.Encoding]::UTF8,
            'text/plain'
        )

        $htmlView = [System.Net.Mail.AlternateView]::CreateAlternateViewFromString(
            $HtmlBody,
            [System.Text.Encoding]::UTF8,
            'text/html'
        )

        $logoStream = [System.IO.MemoryStream]::new($LogoBytes, $false)
        $logoResource = [System.Net.Mail.LinkedResource]::new($logoStream, 'image/png')
        $logoResource.ContentId = 'logo'
        $htmlView.LinkedResources.Add($logoResource)

        $mailMessage.AlternateViews.Add($plainView)
        $mailMessage.AlternateViews.Add($htmlView)

        $SmtpClient.Send($mailMessage)
    } finally {
        if ($null -ne $mailMessage) {
            $mailMessage.Dispose()
        } else {
            if ($null -ne $htmlView) {
                $htmlView.Dispose()
            }
            if ($null -ne $plainView) {
                $plainView.Dispose()
            }
            if ($null -ne $logoResource) {
                $logoResource.Dispose()
            }
        }

        if ($null -ne $logoStream) {
            $logoStream.Dispose()
        }
    }
}

function Invoke-AdpenRun {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ResolvedConfigPath,

        [Parameter()]
        [AllowEmptyString()]
        [string]$OverrideTestSamAccountName,

        [Parameter()]
        [AllowEmptyString()]
        [string]$OverrideTestRecipientAddress
    )

    $config = Import-AdpenConfiguration -LiteralPath $ResolvedConfigPath

    $templatesDir = Join-Path -Path $PSScriptRoot -ChildPath 'Templates'
    $notificationTemplatePath = Join-Path -Path $templatesDir -ChildPath 'notificationEmail.html'
    $reportTemplatePath = Join-Path -Path $templatesDir -ChildPath 'reportEmail.html'
    $logoPath = Join-Path -Path $templatesDir -ChildPath 'logo.png'

    Assert-SafeAssetPath -LiteralPath $templatesDir -ExpectedType 'Container'
    Assert-SafeAssetPath -LiteralPath $notificationTemplatePath -ExpectedType 'Leaf'
    Assert-SafeAssetPath -LiteralPath $logoPath -ExpectedType 'Leaf'
    if ($config.ReportsEnabled) {
        Assert-SafeAssetPath -LiteralPath $reportTemplatePath -ExpectedType 'Leaf'
    }

    $notificationTemplate = Get-Content -LiteralPath $notificationTemplatePath -Raw -Encoding UTF8
    $reportTemplate = if ($config.ReportsEnabled) {
        Get-Content -LiteralPath $reportTemplatePath -Raw -Encoding UTF8
    } else {
        ''
    }
    [byte[]]$logoBytes = [System.IO.File]::ReadAllBytes($logoPath)

    $testMode = [bool]$config.TestMode
    $hasCliTestRecipient = -not [string]::IsNullOrWhiteSpace($OverrideTestRecipientAddress)
    if ($hasCliTestRecipient) {
        $cleanCliRecipient = ConvertTo-SafeHeaderText -Value $OverrideTestRecipientAddress
        $null = [System.Net.Mail.MailAddress]::new($cleanCliRecipient)
    } elseif ($testMode) {
        $cleanConfigTestAddr = ConvertTo-SafeHeaderText -Value ([string]$config.TestAddress)
        if ([string]::IsNullOrWhiteSpace($cleanConfigTestAddr)) {
            throw 'TestAddress must not be empty when TestMode is $true.'
        }
        $null = [System.Net.Mail.MailAddress]::new($cleanConfigTestAddr)
    }

    if (-not (Get-Command -Name Get-ADUser -ErrorAction SilentlyContinue)) {
        Import-Module -Name ActiveDirectory -ErrorAction Stop
    }

    # Build RFC 4515 LDAP filter (without City 'l' requirement; excludes disabled and UF_DONT_EXPIRE_PASSWD accounts).
    $filterClauses = [System.Collections.Generic.List[string]]::new()
    $filterClauses.Add('(objectCategory=person)')
    $filterClauses.Add('(objectClass=user)')
    $filterClauses.Add('(!(userAccountControl:1.2.840.113556.1.4.803:=2))')
    $filterClauses.Add('(!(userAccountControl:1.2.840.113556.1.4.803:=65536))')
    $filterClauses.Add('(mail=*)')

    $effectiveTestSam = if (-not [string]::IsNullOrWhiteSpace($OverrideTestSamAccountName)) {
        $OverrideTestSamAccountName.Trim()
    } elseif ($testMode -and -not [string]::IsNullOrWhiteSpace([string]$config.TestSamAccountName)) {
        ([string]$config.TestSamAccountName).Trim()
    } else {
        ''
    }

    if (-not [string]::IsNullOrEmpty($effectiveTestSam)) {
        $escapedSam = ConvertTo-EscapedLdapFilter -Value $effectiveTestSam
        $filterClauses.Add("(sAMAccountName=$escapedSam)")
    } elseif ($testMode) {
        $rawTestDisplayName = [string]$config.TestDisplayName
        if ([string]::IsNullOrWhiteSpace($rawTestDisplayName)) {
            throw 'When TestMode is $true, either TestSamAccountName or TestDisplayName must be configured.'
        }
        $escapedDisplayName = ConvertTo-EscapedLdapFilter -Value $rawTestDisplayName.Trim()
        $filterClauses.Add("(displayName=$escapedDisplayName)")
    }

    $ldapFilter = "(&$($filterClauses -join ''))"

    $domain = Get-ADDomain -ErrorAction Stop
    if ($null -eq $domain -or [string]::IsNullOrWhiteSpace([string]$domain.DNSRoot)) {
        throw 'Get-ADDomain did not return a valid domain DNSRoot.'
    }

    $adUserParams = @{
        LDAPFilter  = $ldapFilter
        Server      = ([string]$domain.DNSRoot).Trim()
        Properties  = @(
            'SamAccountName',
            'DisplayName',
            'mail',
            'PasswordNeverExpires',
            'pwdLastSet',
            'msDS-UserPasswordExpiryTimeComputed'
        )
        ErrorAction = 'Stop'
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$config.SearchBase)) {
        $adUserParams['SearchBase'] = ([string]$config.SearchBase).Trim()
    }

    $users = @(Get-ADUser @adUserParams)

    $exemptSamSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($exemptEntry in @($config.EmailExempt)) {
        if ($null -ne $exemptEntry -and -not [string]::IsNullOrWhiteSpace([string]$exemptEntry)) {
            $null = $exemptSamSet.Add(([string]$exemptEntry).Trim())
        }
    }

    $nowUtc = (Get-Date).ToUniversalTime()
    $nowLocal = $nowUtc.ToLocalTime()
    $maxDotNetFileTime = 2650467743999999999L
    $pwdNotificationStartInDays = [int]$config.PwdNotificationStartInDays
    $maxExpiredDaysToNotify = [int]$config.MaxExpiredDaysToNotify
    $maxNotificationsPerRun = [int]$config.MaxNotificationsPerRun

    # Phase 1: Candidate evaluation & validation (prevents partial mail storms and loop-variable bleed).
    $candidates = [System.Collections.Generic.List[pscustomobject]]::new()

    foreach ($user in @($users)) {
        if ($null -eq $user) {
            continue
        }

        $samAccountName = $null
        $displayName = $null
        $rawExpiry = $null
        $expiryFileTime = 0L
        $expiryUtc = $null
        $expiryLocal = $null
        $timeLeft = $null
        $targetMail = $null
        $recipientMailAddress = $null

        try {
            if (-not $user.PSObject.Properties['SamAccountName'] -or [string]::IsNullOrWhiteSpace([string]$user.SamAccountName)) {
                continue
            }
            $samAccountName = ConvertTo-SafeHeaderText -Value ([string]$user.SamAccountName)

            if ($exemptSamSet.Contains($samAccountName)) {
                continue
            }

            $pwdNeverExpires = ($user.PSObject.Properties['PasswordNeverExpires'] -and [bool]$user.PasswordNeverExpires)
            $rawExpiry = if ($user.PSObject.Properties['msDS-UserPasswordExpiryTimeComputed']) {
                $user.'msDS-UserPasswordExpiryTimeComputed'
            } else {
                $null
            }

            # Guard [MS-ADTS] Section 3.1.1.4.5.33 sentinels ($null, 0, 0x7FFFFFFFFFFFFFFF, DateTime.MaxValue).
            if ($pwdNeverExpires -or $null -eq $rawExpiry -or [int64]$rawExpiry -le 0L -or [int64]$rawExpiry -ge $maxDotNetFileTime) {
                continue
            }

            $expiryFileTime = [int64]$rawExpiry
            $expiryUtc = [datetime]::FromFileTimeUtc($expiryFileTime)
            $expiryLocal = $expiryUtc.ToLocalTime()
            $timeLeft = $expiryUtc - $nowUtc

            if ($maxExpiredDaysToNotify -eq 0 -and $timeLeft.Ticks -le 0L) {
                continue
            }

            if (-not ($timeLeft.TotalDays -le [double]$pwdNotificationStartInDays -and
                      $timeLeft.TotalDays -ge (-1.0 * [double]$maxExpiredDaysToNotify))) {
                continue
            }

            $rawDisplayName = if ($user.PSObject.Properties['DisplayName'] -and -not [string]::IsNullOrWhiteSpace([string]$user.DisplayName)) {
                [string]$user.DisplayName
            } else {
                $samAccountName
            }
            $displayName = ConvertTo-SafeHeaderText -Value $rawDisplayName

            $targetMail = if ($hasCliTestRecipient) {
                ConvertTo-SafeHeaderText -Value $OverrideTestRecipientAddress
            } elseif ($testMode) {
                ConvertTo-SafeHeaderText -Value ([string]$config.TestAddress)
            } elseif ($user.PSObject.Properties['mail'] -and -not [string]::IsNullOrWhiteSpace([string]$user.mail)) {
                ConvertTo-SafeHeaderText -Value ([string]$user.mail)
            } else {
                ''
            }

            if ([string]::IsNullOrWhiteSpace($targetMail)) {
                Write-Warning "Skipping user '$samAccountName': mail attribute is empty."
                continue
            }

            $recipientMailAddress = [System.Net.Mail.MailAddress]::new($targetMail, $displayName)

            $candidates.Add([pscustomobject]@{
                SamAccountName = $samAccountName
                DisplayName    = $displayName
                Recipient      = $recipientMailAddress
                ExpiryUtc      = $expiryUtc
                ExpiryLocal    = $expiryLocal
                TimeLeft       = $timeLeft
            })
        } catch {
            $userLabel = if (-not [string]::IsNullOrEmpty($samAccountName)) { $samAccountName } else { '<unknown>' }
            Write-Warning "Skipping user '$userLabel' due to validation error: $($_.Exception.Message)"
            continue
        }
    }

    if ($candidates.Count -gt $maxNotificationsPerRun) {
        throw "Safety circuit breaker tripped: $($candidates.Count) users matched, exceeding MaxNotificationsPerRun ($maxNotificationsPerRun). Verify AD password policy or raise MaxNotificationsPerRun in config.psd1."
    }

    # Pre-compute sanitized sender & contact metadata.
    $cleanFromAddress = ConvertTo-SafeHeaderText -Value ([string]$config.EmailFromAddress)
    $cleanFromDisplayName = ConvertTo-SafeHeaderText -Value ([string]$config.EmailFromDisplayName)
    $fromMailAddress = [System.Net.Mail.MailAddress]::new($cleanFromAddress, $cleanFromDisplayName)

    $cleanContactAddress = ConvertTo-SafeHeaderText -Value ([string]$config.EmailContactAddress)
    $cleanContactDisplayName = ConvertTo-SafeHeaderText -Value ([string]$config.EmailContactDisplayName)
    $cleanContactSubject = ConvertTo-SafeHeaderText -Value ([string]$config.EmailContactSubject)

    $encodedContactEmailHref = [System.Net.WebUtility]::HtmlEncode(
        [System.Uri]::EscapeDataString($cleanContactAddress).Replace('%40', '@')
    )
    $encodedContactSubjectHref = [System.Net.WebUtility]::HtmlEncode(
        [System.Uri]::EscapeDataString($cleanContactSubject)
    )
    $encodedContactDisplayName = [System.Net.WebUtility]::HtmlEncode($cleanContactDisplayName)
    $encodedBotName = [System.Net.WebUtility]::HtmlEncode($cleanFromDisplayName)

    $expiredEntries = [System.Collections.Generic.List[pscustomobject]]::new()
    $expiringTodayEntries = [System.Collections.Generic.List[pscustomobject]]::new()
    $deliveryErrors = [System.Collections.Generic.List[string]]::new()

    # Phase 2: Notification and report delivery with single pooled SmtpClient.
    $smtpClient = $null
    try {
        foreach ($candidate in $candidates) {
            $summary = Format-ExpirySummary -TimeLeft $candidate.TimeLeft -ExpiryLocal $candidate.ExpiryLocal -NowLocal $nowLocal
            $subject = ConvertTo-SafeHeaderText -Value "Your password $($summary.ExpireText) $($summary.ExpireTime)"

            $htmlBody = Resolve-TemplateToken -Template $notificationTemplate -Tokens @{
                EMAIL_SUBJECT       = [System.Net.WebUtility]::HtmlEncode($subject)
                CONTACT_DISPLAYNAME = $encodedContactDisplayName
                CONTACT_EMAIL       = $encodedContactEmailHref
                CONTACT_SUBJECT     = $encodedContactSubjectHref
                EXPIRE_TEXT         = [System.Net.WebUtility]::HtmlEncode($summary.ExpireText)
                EXPIRE_TIME         = [System.Net.WebUtility]::HtmlEncode($summary.ExpireTime)
                DISPLAY_NAME        = [System.Net.WebUtility]::HtmlEncode($candidate.DisplayName)
                BOT_NAME            = $encodedBotName
            }

            $plainBody = @(
                "Attention $($candidate.DisplayName),"
                ''
                "Your password $($summary.ExpireText) $($summary.ExpireTime)."
                'In order to prevent inaccessibility to the domain and your computer, please change your password before it expires.'
                ''
                'Changing Your Password (while in the office or connected to VPN):'
                '1. Press Ctrl+Alt+Delete and choose "Change a password...".'
                '2. Follow the instructions, choose Submit, and then choose OK.'
                ''
                "Need assistance? Contact $cleanContactDisplayName ($cleanContactAddress) with subject '$cleanContactSubject'."
                ''
                "This message was sent automatically via the $cleanFromDisplayName."
            ) -join [Environment]::NewLine

            if ($candidate.TimeLeft.TotalHours -le 0.0) {
                $expiredEntries.Add([pscustomobject]@{
                    DisplayName     = $candidate.DisplayName
                    SamAccountName  = $candidate.SamAccountName
                    FormattedExpiry = (Get-Date -Date $candidate.ExpiryLocal -Format 'dd-MMM-yyyy')
                })
            } elseif ($candidate.TimeLeft.TotalHours -le 24.0) {
                $expiringTodayEntries.Add([pscustomobject]@{
                    DisplayName     = $candidate.DisplayName
                    SamAccountName  = $candidate.SamAccountName
                    FormattedExpiry = (Get-Date -Date $candidate.ExpiryLocal -Format 'hh:mm:ss tt zzz')
                })
            }

            if ($PSCmdlet.ShouldProcess($candidate.Recipient.Address, "Send email '$subject'")) {
                try {
                    if ($null -eq $smtpClient) {
                        if ($PSVersionTable.PSEdition -eq 'Desktop' -and $config.SmtpEnableSsl) {
                            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
                        }
                        $smtpClient = [System.Net.Mail.SmtpClient]::new($config.SmtpServer, [int]$config.SmtpPort)
                        $smtpClient.EnableSsl = [bool]$config.SmtpEnableSsl
                        $smtpClient.UseDefaultCredentials = [bool]$config.SmtpUseDefaultCredentials
                    }

                    Send-AdpenMail `
                        -SmtpClient $smtpClient `
                        -FromAddress $fromMailAddress `
                        -ToAddress $candidate.Recipient `
                        -Subject $subject `
                        -PlainTextBody $plainBody `
                        -HtmlBody $htmlBody `
                        -LogoBytes $logoBytes
                } catch {
                    $errMsg = "Failed to send notification to '$($candidate.SamAccountName)' <$($candidate.Recipient.Address)>: $($_.Exception.Message)"
                    Write-Warning $errMsg
                    $deliveryErrors.Add($errMsg)
                }
            }
        }

        if ($config.ReportsEnabled -and ($expiredEntries.Count -gt 0 -or $expiringTodayEntries.Count -gt 0)) {
            $expiredHtmlRows = if ($expiredEntries.Count -eq 0) {
                '<tr class="empty-row"><td colspan="2">None!</td></tr>'
            } else {
                @(
                    foreach ($entry in $expiredEntries) {
                        $encodedUser = [System.Net.WebUtility]::HtmlEncode("$($entry.DisplayName) ($($entry.SamAccountName))")
                        $encodedDate = [System.Net.WebUtility]::HtmlEncode($entry.FormattedExpiry)
                        "<tr><td>$encodedUser</td><td>$encodedDate</td></tr>"
                    }
                ) -join [Environment]::NewLine
            }

            $todayHtmlRows = if ($expiringTodayEntries.Count -eq 0) {
                '<tr class="empty-row"><td colspan="2">None!</td></tr>'
            } else {
                @(
                    foreach ($entry in $expiringTodayEntries) {
                        $encodedUser = [System.Net.WebUtility]::HtmlEncode("$($entry.DisplayName) ($($entry.SamAccountName))")
                        $encodedTime = [System.Net.WebUtility]::HtmlEncode($entry.FormattedExpiry)
                        "<tr><td>$encodedUser</td><td>$encodedTime</td></tr>"
                    }
                ) -join [Environment]::NewLine
            }

            $expiredPlainRows = if ($expiredEntries.Count -eq 0) {
                '  None!'
            } else {
                @(
                    foreach ($entry in $expiredEntries) {
                        "  - $($entry.DisplayName) ($($entry.SamAccountName)): $($entry.FormattedExpiry)"
                    }
                ) -join [Environment]::NewLine
            }

            $todayPlainRows = if ($expiringTodayEntries.Count -eq 0) {
                '  None!'
            } else {
                @(
                    foreach ($entry in $expiringTodayEntries) {
                        "  - $($entry.DisplayName) ($($entry.SamAccountName)): $($entry.FormattedExpiry)"
                    }
                ) -join [Environment]::NewLine
            }

            $reportPrefix = ConvertTo-SafeHeaderText -Value ([string]$config.EmailReportSubjectPrefix)
            $reportSubject = ConvertTo-SafeHeaderText -Value ("$reportPrefix " + (Get-Date -Date $nowLocal -Format 'yyyy-MM-dd'))

            $reportHtmlBody = Resolve-TemplateToken -Template $reportTemplate -Tokens @{
                EMAIL_SUBJECT     = [System.Net.WebUtility]::HtmlEncode($reportSubject)
                EXPIRED_PASSWORDS = $expiredHtmlRows
                EXPIRING_TODAY    = $todayHtmlRows
                BOT_NAME          = $encodedBotName
            }

            $reportPlainBody = @(
                'Password Expiration Report'
                '=========================='
                ''
                'Expired:'
                $expiredPlainRows
                ''
                'Expiring Today (within 24 hours):'
                $todayPlainRows
                ''
                "This message was sent automatically via the $cleanFromDisplayName."
            ) -join [Environment]::NewLine

            $reportTargetAddress = if ($hasCliTestRecipient) {
                ConvertTo-SafeHeaderText -Value $OverrideTestRecipientAddress
            } else {
                ConvertTo-SafeHeaderText -Value ([string]$config.EmailReportAddress)
            }
            $reportTargetName = ConvertTo-SafeHeaderText -Value ([string]$config.EmailReportDisplayName)
            $reportRecipient = [System.Net.Mail.MailAddress]::new($reportTargetAddress, $reportTargetName)

            if ($PSCmdlet.ShouldProcess($reportRecipient.Address, "Send email '$reportSubject'")) {
                try {
                    if ($null -eq $smtpClient) {
                        if ($PSVersionTable.PSEdition -eq 'Desktop' -and $config.SmtpEnableSsl) {
                            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
                        }
                        $smtpClient = [System.Net.Mail.SmtpClient]::new($config.SmtpServer, [int]$config.SmtpPort)
                        $smtpClient.EnableSsl = [bool]$config.SmtpEnableSsl
                        $smtpClient.UseDefaultCredentials = [bool]$config.SmtpUseDefaultCredentials
                    }

                    Send-AdpenMail `
                        -SmtpClient $smtpClient `
                        -FromAddress $fromMailAddress `
                        -ToAddress $reportRecipient `
                        -Subject $reportSubject `
                        -PlainTextBody $reportPlainBody `
                        -HtmlBody $reportHtmlBody `
                        -LogoBytes $logoBytes
                } catch {
                    $errMsg = "Failed to send summary report to <$($reportRecipient.Address)>: $($_.Exception.Message)"
                    Write-Warning $errMsg
                    $deliveryErrors.Add($errMsg)
                }
            }
        }
    } finally {
        if ($null -ne $smtpClient) {
            $smtpClient.Dispose()
        }
    }

    if ($deliveryErrors.Count -gt 0) {
        throw "Completed with $($deliveryErrors.Count) SMTP delivery error(s): $($deliveryErrors -join '; ')"
    }
}

Invoke-AdpenRun `
    -ResolvedConfigPath $ConfigPath `
    -OverrideTestSamAccountName $TestSamAccountName `
    -OverrideTestRecipientAddress $TestRecipientAddress

# For best results, sign this PowerShell script before production deployment.
# See https://learn.microsoft.com/powershell/module/microsoft.powershell.core/about/about_signing
