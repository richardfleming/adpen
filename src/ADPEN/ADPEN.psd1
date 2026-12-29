@{
    RootModule           = 'ADPEN.psm1'
    ModuleVersion        = '2.0.0'
    CompatiblePSEditions = @('Desktop', 'Core')
    GUID                 = 'a4f9821e-6c4d-4b23-9e17-8f3051c2d904'
    Author               = 'Richard Fleming <rich.fleming@gmail.com>'
    CompanyName          = 'Community'
    Copyright            = '(c) Richard Fleming. All rights reserved.'
    Description          = 'Active Directory Password Expiry Notifier (ADPEN) v2.0 - Multi-edition PowerShell module for evaluating AD password expiration via msDS-UserPasswordExpiryTimeComputed and sending milestone notifications via Microsoft Graph, MailKit, or internal SMTP relays.'
    PowerShellVersion    = '5.1'

    FunctionsToExport    = @(
        'Get-ADExpiringUser',
        'Invoke-ADPasswordExpiryNotifier',
        'Test-ADPENConfiguration',
        'Register-ADPENScheduledTask',
        'Install-ADPENMailKit'
    )
    CmdletsToExport      = @()
    VariablesToExport    = @()
    AliasesToExport      = @()

    PrivateData          = @{
        PSData = @{
            Tags       = @(
                'ActiveDirectory',
                'PasswordExpiry',
                'Security',
                'MicrosoftGraph',
                'EntraID',
                'MailKit',
                'gMSA'
            )
            LicenseUri = 'https://github.com/richardfleming/adpen/blob/master/LICENSE'
            ProjectUri = 'https://github.com/richardfleming/adpen'
            Prerelease = 'alpha1'
        }
    }
}
