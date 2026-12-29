@{
    # -------------------------------------------------------------------------
    # 1. Active Directory Discovery Scope
    # -------------------------------------------------------------------------
    Directory = @{
        # 'CurrentDomain' queries Get-ADDomain; 'Forest' iterates (Get-ADForest).Domains;
        # 'Explicit' iterates the FQDNs listed in Domains below.
        Scope                 = 'CurrentDomain'
        Domains               = @()
        # Optional OU Distinguished Name (e.g. 'OU=Staff,DC=corp,DC=example,DC=com').
        SearchBase            = ''
        # Case-insensitive sAMAccountName values excluded from notifications.
        ExemptSamAccountNames = @()
    }

    # -------------------------------------------------------------------------
    # 2. Notification Cadence, Safety Circuit Breakers & Idempotency Ledger
    # -------------------------------------------------------------------------
    Schedule = @{
        # 'Milestones' sends only at discrete day buckets; 'DailyWindow' notifies once per UTC day.
        Mode                   = 'Milestones'
        NotificationDays       = @(14, 7, 3, 1)
        NotifyOnExpiryDay      = $true
        DailyWindowStartDays   = 14
        # 0 disables post-expiry user emails while still warning prior to expiry.
        MaxExpiredDaysToNotify = 0
        # Circuit breakers abort before sending any mail if exceeded.
        MaxNotificationsPerRun = 250
        MaxDomainPercentage    = 15.0
        # Leave empty to default to $env:ProgramData\ADPEN\state\ledger.json on Windows.
        StateLedgerPath        = ''
        LedgerRetentionDays    = 90
    }

    # -------------------------------------------------------------------------
    # 3. Outbound Mail Transport ('Graph' | 'MailKit' | 'SmtpLegacy')
    # -------------------------------------------------------------------------
    Transport = @{
        Provider        = 'Graph'
        FromAddress     = 'noreply-adpen@example.com'
        FromDisplayName = 'Automated Password Expiry Notifier'

        Graph = @{
            TenantId                 = '00000000-0000-0000-0000-000000000000'
            ClientId                 = '00000000-0000-0000-0000-000000000000'
            CertificateThumbprint    = ''
            CertificateStoreLocation = 'LocalMachine'
            ClientSecretEnvVar       = ''
            AuthorityHost            = 'https://login.microsoftonline.com'
            GraphEndpoint            = 'https://graph.microsoft.com'
        }

        MailKit = @{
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

        SmtpLegacy = @{
            Host                  = 'mailserver.example.com'
            Port                  = 587
            EnableSsl             = $true
            UseDefaultCredentials = $false
            Username              = ''
            PasswordEnvVar        = ''
        }
    }

    # -------------------------------------------------------------------------
    # 4. Remediation Guidance, HTML Templates & Optional S/MIME Signing
    # -------------------------------------------------------------------------
    Templates = @{
        # 'LinkFreeInstructions' (anti-phishing default), 'EntraPasswordWriteback', or 'OnPremCtrlAltDel'.
        RemediationMode               = 'LinkFreeInstructions'
        PortalDisplayText             = 'mysignins.microsoft.com (Security Info -> Password)'
        PortalUrl                     = 'https://mysignins.microsoft.com/security-info/password/change'
        SsprUrl                       = 'https://aka.ms/sspr'
        SupportDisplayName            = 'IT Service Desk'
        SupportContactText            = 'Contact the IT Service Desk through your internal support portal or phone directory.'
        SupportEmail                  = 'support@example.com'
        # Leave empty to use the bundled config/templates directory.
        TemplateDirectory             = ''
        SmimeSign                     = $false
        SmimeCertificateThumbprint    = ''
        SmimeCertificateStoreLocation = 'LocalMachine'
    }

    # -------------------------------------------------------------------------
    # 5. Structured Observability & Optional Helpdesk Digest
    # -------------------------------------------------------------------------
    Telemetry = @{
        EnableEventLog              = $true
        EventLogName                = 'Application'
        EventLogSource              = 'ADPEN'
        # Optional structured JSONL audit log path (e.g. 'C:\ProgramData\ADPEN\logs\audit.jsonl').
        JsonlAuditPath              = ''
        SendSummaryEmail            = $false
        SummaryRecipientAddress     = 'helpdesk@example.com'
        SummaryRecipientDisplayName = 'IT Service Desk'
    }

    # -------------------------------------------------------------------------
    # 6. Safe Single-User Testing Guardrails
    # -------------------------------------------------------------------------
    Testing = @{
        # Set TestMode = $false ONLY after validating configuration with Test-ADPENConfiguration and -WhatIf.
        TestMode              = $true
        TestSamAccountName    = ''
        TestDisplayName       = 'John Example'
        TestRecipientAddress  = 'jexample@example.com'
    }
}
