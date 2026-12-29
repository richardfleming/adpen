function Assert-ADPENAllowedUri {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$UriString,

        [Parameter(Mandatory = $true)]
        [string]$SettingName
    )

    $parsed = $null
    if (-not [System.Uri]::TryCreate($UriString, [System.UriKind]::Absolute, [ref]$parsed)) {
        throw "Configuration setting '$SettingName' value '$UriString' is not a valid absolute URI."
    }

    if (-not [string]::IsNullOrEmpty($parsed.UserInfo)) {
        throw "Configuration setting '$SettingName' must not embed credentials (UserInfo) in the URI."
    }

    if ($parsed.Scheme -eq 'https') {
        return
    }

    # Allow http:// strictly for explicit loopback addresses ('localhost', '127.x.x.x', '[::1]') during local integration testing.
    # Also verify raw UriString authority because .NET System.Uri normalizes 'http://loopback/' to Host='localhost'!
    if ($parsed.Scheme -eq 'http' -and
        $UriString.Trim() -match '(?i)^http://(?:localhost|127(?:\.\d{1,3}){3}|\[::1\])(?::\d+)?(?:[/?#]|$)') {
        $dnsHost = $parsed.DnsSafeHost
        $ipAddr = $null
        $isExplicitLoopback = ($dnsHost -eq 'localhost') -or
            ([System.Net.IPAddress]::TryParse($dnsHost, [ref]$ipAddr) -and [System.Net.IPAddress]::IsLoopback($ipAddr))
        if ($isExplicitLoopback) {
            return
        }
    }

    throw "Configuration setting '$SettingName' must use 'https://' (got '$UriString'). Plaintext 'http://' is permitted only for explicit loopback test endpoints."
}

function Merge-ADPENConfigSection {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$Defaults,

        [Parameter()]
        [AllowNull()]
        [hashtable]$Overrides,

        [Parameter(Mandatory = $true)]
        [string]$SectionPath
    )

    if ($null -ne $Overrides) {
        foreach ($key in $Overrides.Keys) {
            if (-not $Defaults.ContainsKey($key)) {
                throw "Unknown configuration key '$SectionPath.$key'. Check config.example.psd1 for supported settings."
            }
        }
    }

    $result = @{}
    foreach ($key in $Defaults.Keys) {
        $defaultVal = $Defaults[$key]
        $hasOverride = ($null -ne $Overrides) -and $Overrides.ContainsKey($key) -and ($null -ne $Overrides[$key])

        if ($defaultVal -is [hashtable]) {
            $subOverride = $null
            if ($hasOverride) {
                if ($Overrides[$key] -isnot [hashtable]) {
                    throw "Configuration section '$SectionPath.$key' must be a hashtable."
                }
                $subOverride = [hashtable]$Overrides[$key]
            }
            $result[$key] = Merge-ADPENConfigSection -Defaults $defaultVal -Overrides $subOverride -SectionPath "$SectionPath.$key"
        } elseif ($hasOverride) {
            $result[$key] = $Overrides[$key]
        } else {
            $result[$key] = $defaultVal
        }
    }

    return $result
}

function Get-ADPENDefaultConfigPath {
    [CmdletBinding()]
    [OutputType([string])]
    param()

    $dataRoot = Get-ADPENDefaultDataRoot
    $programDataConfig = Join-Path -Path $dataRoot -ChildPath 'config.psd1'
    if (Test-Path -LiteralPath $programDataConfig -PathType Leaf) {
        return $programDataConfig
    }

    $moduleRoot = Split-Path -Path $PSScriptRoot -Parent
    $srcRoot = Split-Path -Path $moduleRoot -Parent
    if (-not [string]::IsNullOrWhiteSpace($srcRoot)) {
        $repoRoot = Split-Path -Path $srcRoot -Parent
        if (-not [string]::IsNullOrWhiteSpace($repoRoot)) {
            $repoConfig = Join-Path -Path (Join-Path -Path $repoRoot -ChildPath 'config') -ChildPath 'config.psd1'
            if (Test-Path -LiteralPath $repoConfig -PathType Leaf) {
                return $repoConfig
            }
        }
    }

    return $programDataConfig
}

function Import-ADPENConfig {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$ConfigPath
    )

    $resolvedPath = if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
        Get-ADPENDefaultConfigPath
    } else {
        $ConfigPath
    }

    if (-not (Test-Path -LiteralPath $resolvedPath -PathType Leaf)) {
        throw "ADPEN configuration file was not found at '$resolvedPath'. Copy 'config/config.example.psd1' to '$resolvedPath' and customize it for your environment."
    }

    Assert-SafeAssetPath -LiteralPath $resolvedPath -ExpectedType 'Leaf'

    $rawLoaded = Import-PowerShellDataFile -LiteralPath $resolvedPath
    if ($null -eq $rawLoaded -or $rawLoaded -isnot [hashtable]) {
        throw "Configuration file '$resolvedPath' did not return a valid PowerShell hashtable."
    }

    $dataRoot = Get-ADPENDefaultDataRoot
    $defaultLedgerPath = Join-Path -Path (Join-Path -Path $dataRoot -ChildPath 'state') -ChildPath 'ledger.json'
    $defaultLibPath = Join-Path -Path $dataRoot -ChildPath 'lib'
    $defaultTemplatesDir = Get-ADPENDefaultTemplateDirectory

    $schemaDefaults = @{
        Directory = @{
            Scope                 = 'CurrentDomain'
            Domains               = @()
            SearchBase            = ''
            ExemptSamAccountNames = @()
        }
        Schedule = @{
            Mode                   = 'Milestones'
            NotificationDays       = @(14, 7, 3, 1)
            NotifyOnExpiryDay      = $true
            DailyWindowStartDays   = 14
            MaxExpiredDaysToNotify = 0
            MaxNotificationsPerRun = 250
            MaxDomainPercentage    = 15.0
            StateLedgerPath        = ''
            LedgerRetentionDays    = 90
        }
        Transport = @{
            Provider        = 'Graph'
            FromAddress     = 'noreply-adpen@example.com'
            FromDisplayName = 'Automated Password Expiry Notifier'
            Graph           = @{
                TenantId                 = '00000000-0000-0000-0000-000000000000'
                ClientId                 = '00000000-0000-0000-0000-000000000000'
                CertificateThumbprint    = ''
                CertificateStoreLocation = 'LocalMachine'
                ClientSecretEnvVar       = ''
                AuthorityHost            = 'https://login.microsoftonline.com'
                GraphEndpoint            = 'https://graph.microsoft.com'
            }
            MailKit         = @{
                Host                       = 'smtp.example.com'
                Port                       = 587
                Security                   = 'StartTls'
                AuthMode                   = 'None'
                Username                   = ''
                PasswordEnvVar             = ''
                SecretVaultName            = ''
                SecretName                 = ''
                OAuthTenantId              = ''
                OAuthClientId              = ''
                OAuthCertificateThumbprint = ''
                LibraryPath                = ''
            }
            SmtpLegacy      = @{
                Host                  = 'mailserver.example.com'
                Port                  = 587
                EnableSsl             = $true
                UseDefaultCredentials = $false
                Username              = ''
                PasswordEnvVar        = ''
            }
        }
        Templates = @{
            RemediationMode               = 'LinkFreeInstructions'
            PortalDisplayText             = 'mysignins.microsoft.com (Security Info -> Password)'
            PortalUrl                     = 'https://mysignins.microsoft.com/security-info/password/change'
            SsprUrl                       = 'https://aka.ms/sspr'
            SupportDisplayName            = 'IT Service Desk'
            SupportContactText            = 'Contact the IT Service Desk through your internal support portal or phone directory.'
            SupportEmail                  = 'support@example.com'
            TemplateDirectory             = ''
            SmimeSign                     = $false
            SmimeCertificateThumbprint    = ''
            SmimeCertificateStoreLocation = 'LocalMachine'
        }
        Telemetry = @{
            EnableEventLog              = $true
            EventLogName                = 'Application'
            EventLogSource              = 'ADPEN'
            JsonlAuditPath              = ''
            SendSummaryEmail            = $false
            SummaryRecipientAddress     = 'helpdesk@example.com'
            SummaryRecipientDisplayName = 'IT Service Desk'
        }
        Testing = @{
            TestMode             = $true
            TestSamAccountName   = ''
            TestDisplayName      = 'John Example'
            TestRecipientAddress = 'jexample@example.com'
        }
    }

    foreach ($topKey in $rawLoaded.Keys) {
        if (-not $schemaDefaults.ContainsKey($topKey)) {
            throw "Unknown top-level configuration section '$topKey' in '$resolvedPath'. Check config.example.psd1."
        }
        if ($null -ne $rawLoaded[$topKey] -and $rawLoaded[$topKey] -isnot [hashtable]) {
            throw "Top-level configuration section '$topKey' in '$resolvedPath' must be a hashtable."
        }
    }

    $cfg = @{}
    foreach ($sectionName in $schemaDefaults.Keys) {
        $overrideSec = if ($rawLoaded.ContainsKey($sectionName)) { [hashtable]$rawLoaded[$sectionName] } else { $null }
        $cfg[$sectionName] = Merge-ADPENConfigSection -Defaults $schemaDefaults[$sectionName] -Overrides $overrideSec -SectionPath $sectionName
    }

    # Normalize & validate Directory
    $dir = $cfg.Directory
    $dir.Scope = [string]$dir.Scope
    if ($dir.Scope -notin @('CurrentDomain', 'Forest', 'Explicit')) {
        throw "Directory.Scope must be 'CurrentDomain', 'Forest', or 'Explicit' (got '$($dir.Scope)')."
    }
    $dir.Domains = @($dir.Domains | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Trim() })
    if ($dir.Scope -eq 'Explicit' -and $dir.Domains.Count -eq 0) {
        throw "Directory.Domains must contain at least one domain FQDN when Directory.Scope is 'Explicit'."
    }
    $dir.SearchBase = ([string]$dir.SearchBase).Trim()
    $dir.ExemptSamAccountNames = @($dir.ExemptSamAccountNames | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Trim() })

    # Normalize & validate Schedule
    $sched = $cfg.Schedule
    $sched.Mode = [string]$sched.Mode
    if ($sched.Mode -notin @('Milestones', 'DailyWindow')) {
        throw "Schedule.Mode must be 'Milestones' or 'DailyWindow' (got '$($sched.Mode)')."
    }
    $sched.NotificationDays = @(
        $sched.NotificationDays |
            ForEach-Object { [int]$_ } |
            Where-Object { $_ -gt 0 } |
            Sort-Object -Descending -Unique
    )
    if ($sched.Mode -eq 'Milestones' -and $sched.NotificationDays.Count -eq 0 -and -not [bool]$sched.NotifyOnExpiryDay) {
        throw 'Schedule.NotificationDays must contain at least one positive day integer when NotifyOnExpiryDay is $false.'
    }
    $sched.NotifyOnExpiryDay = [bool]$sched.NotifyOnExpiryDay
    $sched.DailyWindowStartDays = [int]$sched.DailyWindowStartDays
    if ($sched.DailyWindowStartDays -lt 0) {
        throw 'Schedule.DailyWindowStartDays must be >= 0.'
    }
    $sched.MaxExpiredDaysToNotify = [int]$sched.MaxExpiredDaysToNotify
    if ($sched.MaxExpiredDaysToNotify -lt 0) {
        throw 'Schedule.MaxExpiredDaysToNotify must be >= 0.'
    }
    $sched.MaxNotificationsPerRun = [int]$sched.MaxNotificationsPerRun
    if ($sched.MaxNotificationsPerRun -lt 1) {
        throw 'Schedule.MaxNotificationsPerRun must be >= 1.'
    }
    $sched.MaxDomainPercentage = [double]$sched.MaxDomainPercentage
    if ($sched.MaxDomainPercentage -le 0.0 -or $sched.MaxDomainPercentage -gt 100.0) {
        throw 'Schedule.MaxDomainPercentage must be > 0 and <= 100.'
    }
    $sched.LedgerRetentionDays = [int]$sched.LedgerRetentionDays
    if ($sched.LedgerRetentionDays -lt 1) {
        throw 'Schedule.LedgerRetentionDays must be >= 1.'
    }
    if ([string]::IsNullOrWhiteSpace([string]$sched.StateLedgerPath)) {
        $sched.StateLedgerPath = $defaultLedgerPath
    } else {
        $sched.StateLedgerPath = ([string]$sched.StateLedgerPath).Trim()
    }

    # Normalize & validate Transport
    $tx = $cfg.Transport
    $tx.Provider = [string]$tx.Provider
    if ($tx.Provider -notin @('Graph', 'MailKit', 'SmtpLegacy')) {
        throw "Transport.Provider must be 'Graph', 'MailKit', or 'SmtpLegacy' (got '$($tx.Provider)')."
    }
    $tx.FromAddress = ConvertTo-SafeHeaderText -Value ([string]$tx.FromAddress)
    $tx.FromDisplayName = ConvertTo-SafeHeaderText -Value ([string]$tx.FromDisplayName)
    if ([string]::IsNullOrWhiteSpace($tx.FromAddress)) {
        throw 'Transport.FromAddress must not be empty.'
    }
    $null = [System.Net.Mail.MailAddress]::new($tx.FromAddress, $tx.FromDisplayName)

    $tx.Graph.CertificateStoreLocation = [string]$tx.Graph.CertificateStoreLocation
    if ($tx.Graph.CertificateStoreLocation -notin @('LocalMachine', 'CurrentUser')) {
        throw "Transport.Graph.CertificateStoreLocation must be 'LocalMachine' or 'CurrentUser'."
    }
    $tx.Graph.AuthorityHost = ([string]$tx.Graph.AuthorityHost).Trim().TrimEnd('/')
    $tx.Graph.GraphEndpoint = ([string]$tx.Graph.GraphEndpoint).Trim().TrimEnd('/')
    Assert-ADPENAllowedUri -UriString $tx.Graph.AuthorityHost -SettingName 'Transport.Graph.AuthorityHost'
    Assert-ADPENAllowedUri -UriString $tx.Graph.GraphEndpoint -SettingName 'Transport.Graph.GraphEndpoint'

    $tx.MailKit.Port = [int]$tx.MailKit.Port
    if ($tx.MailKit.Port -lt 1 -or $tx.MailKit.Port -gt 65535) {
        throw 'Transport.MailKit.Port must be between 1 and 65535.'
    }
    $tx.MailKit.Security = [string]$tx.MailKit.Security
    if ($tx.MailKit.Security -notin @('StartTls', 'SslOnConnect', 'None')) {
        throw "Transport.MailKit.Security must be 'StartTls', 'SslOnConnect', or 'None'."
    }
    $tx.MailKit.AuthMode = [string]$tx.MailKit.AuthMode
    if ($tx.MailKit.AuthMode -notin @('None', 'Basic', 'OAuth2')) {
        throw "Transport.MailKit.AuthMode must be 'None', 'Basic', or 'OAuth2'."
    }
    if ([string]::IsNullOrWhiteSpace([string]$tx.MailKit.LibraryPath)) {
        $tx.MailKit.LibraryPath = $defaultLibPath
    } else {
        $tx.MailKit.LibraryPath = ([string]$tx.MailKit.LibraryPath).Trim()
    }

    $tx.SmtpLegacy.Port = [int]$tx.SmtpLegacy.Port
    if ($tx.SmtpLegacy.Port -lt 1 -or $tx.SmtpLegacy.Port -gt 65535) {
        throw 'Transport.SmtpLegacy.Port must be between 1 and 65535.'
    }
    $tx.SmtpLegacy.EnableSsl = [bool]$tx.SmtpLegacy.EnableSsl
    $tx.SmtpLegacy.UseDefaultCredentials = [bool]$tx.SmtpLegacy.UseDefaultCredentials
    if ($tx.Provider -eq 'SmtpLegacy' -and [string]::IsNullOrWhiteSpace([string]$tx.SmtpLegacy.Host)) {
        throw 'Transport.SmtpLegacy.Host must not be empty when Provider is SmtpLegacy.'
    }

    # Normalize & validate Templates
    $tpl = $cfg.Templates
    $tpl.RemediationMode = [string]$tpl.RemediationMode
    if ($tpl.RemediationMode -notin @('LinkFreeInstructions', 'EntraPasswordWriteback', 'OnPremCtrlAltDel')) {
        throw "Templates.RemediationMode must be 'LinkFreeInstructions', 'EntraPasswordWriteback', or 'OnPremCtrlAltDel'."
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$tpl.PortalUrl)) {
        Assert-ADPENAllowedUri -UriString ([string]$tpl.PortalUrl).Trim() -SettingName 'Templates.PortalUrl'
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$tpl.SsprUrl)) {
        Assert-ADPENAllowedUri -UriString ([string]$tpl.SsprUrl).Trim() -SettingName 'Templates.SsprUrl'
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$tpl.SupportEmail)) {
        $tpl.SupportEmail = ConvertTo-SafeHeaderText -Value ([string]$tpl.SupportEmail)
        $null = [System.Net.Mail.MailAddress]::new($tpl.SupportEmail)
    }
    if ([string]::IsNullOrWhiteSpace([string]$tpl.TemplateDirectory)) {
        $tpl.TemplateDirectory = $defaultTemplatesDir
    } else {
        $tpl.TemplateDirectory = ([string]$tpl.TemplateDirectory).Trim()
    }
    $tpl.SmimeSign = [bool]$tpl.SmimeSign
    $tpl.SmimeCertificateStoreLocation = [string]$tpl.SmimeCertificateStoreLocation
    if ($tpl.SmimeCertificateStoreLocation -notin @('LocalMachine', 'CurrentUser')) {
        throw "Templates.SmimeCertificateStoreLocation must be 'LocalMachine' or 'CurrentUser'."
    }
    if ($tpl.SmimeSign -and [string]::IsNullOrWhiteSpace([string]$tpl.SmimeCertificateThumbprint)) {
        throw 'Templates.SmimeCertificateThumbprint is required when Templates.SmimeSign is $true.'
    }

    # Normalize & validate Telemetry
    $tel = $cfg.Telemetry
    $tel.EnableEventLog = [bool]$tel.EnableEventLog
    $tel.SendSummaryEmail = [bool]$tel.SendSummaryEmail
    if ($tel.SendSummaryEmail) {
        $tel.SummaryRecipientAddress = ConvertTo-SafeHeaderText -Value ([string]$tel.SummaryRecipientAddress)
        $tel.SummaryRecipientDisplayName = ConvertTo-SafeHeaderText -Value ([string]$tel.SummaryRecipientDisplayName)
        if ([string]::IsNullOrWhiteSpace($tel.SummaryRecipientAddress)) {
            throw 'Telemetry.SummaryRecipientAddress must not be empty when SendSummaryEmail is $true.'
        }
        $null = [System.Net.Mail.MailAddress]::new($tel.SummaryRecipientAddress, $tel.SummaryRecipientDisplayName)
    }

    # Normalize & validate Testing
    $tst = $cfg.Testing
    $tst.TestMode = [bool]$tst.TestMode
    $tst.TestSamAccountName = ([string]$tst.TestSamAccountName).Trim()
    $tst.TestDisplayName = ([string]$tst.TestDisplayName).Trim()
    $tst.TestRecipientAddress = ConvertTo-SafeHeaderText -Value ([string]$tst.TestRecipientAddress)
    if ($tst.TestMode) {
        if ([string]::IsNullOrWhiteSpace($tst.TestRecipientAddress)) {
            throw 'Testing.TestRecipientAddress must not be empty when Testing.TestMode is $true.'
        }
        $null = [System.Net.Mail.MailAddress]::new($tst.TestRecipientAddress)
    }

    $cfg['ConfigPath'] = $resolvedPath
    return $cfg
}
