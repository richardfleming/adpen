@{
    # Number of days before password expiration to begin sending notifications.
    PwdNotificationStartInDays = 15

    # Maximum number of days AFTER password expiration to continue sending notifications.
    # Set to 0 to disable emailing already-expired accounts while still warning pre-expiry.
    MaxExpiredDaysToNotify     = 7

    # Safety circuit breaker: abort before sending any email if more than this many
    # users match in a single run (protects against AD password policy misconfigurations).
    MaxNotificationsPerRun     = 250

    # Send the daily summary report of expired and expiring-today users to Helpdesk.
    ReportsEnabled             = $true

    # Optional Distinguished Name (DN) to scope Active Directory user searches to a specific OU
    # (for example: 'OU=Users,DC=example,DC=com'). Leave empty to search the entire domain.
    SearchBase                 = ''

    # SMTP transport settings (STARTTLS on port 587 enabled by default).
    # Set SmtpUseDefaultCredentials = $true when authenticating via gMSA Kerberos to an internal relay.
    SmtpServer                 = 'mailserver.example.com'
    SmtpPort                   = 587
    SmtpEnableSsl              = $true
    SmtpUseDefaultCredentials  = $false

    # Support contact link rendered inside user notification emails.
    EmailContactAddress        = 'support@example.com'
    EmailContactDisplayName    = 'IS Support'
    EmailContactSubject        = 'Password Assistance Request'

    # Administrator / Helpdesk summary report recipient settings.
    EmailReportAddress         = 'helpdesk@example.com'
    EmailReportDisplayName     = 'IS Helpdesk'
    EmailReportSubjectPrefix   = 'Report of expired/expiring users for'

    # Sender header identity for outbound notifications and reports.
    EmailFromAddress           = 'no-reply@example.com'
    EmailFromDisplayName       = 'Automated Password Expiry Notifier'

    # SAM account names exempt from notifications (case-insensitive, e.g. @('svc-app', 'jdoe')).
    EmailExempt                = @()

    # Test mode scopes AD queries to a single test account and redirects user emails to TestAddress.
    # Set TestMode = $false ONLY after verifying configuration with -WhatIf and a test run.
    TestMode                   = $true
    TestAddress                = 'jexample@example.com'
    TestSamAccountName         = ''
    TestDisplayName            = 'John Example'
}
