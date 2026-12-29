function Import-ADPENMailKitAssembly {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LibraryPath
    )

    if ($null -ne ('MailKit.Net.Smtp.SmtpClient' -as [type])) {
        return
    }

    $tfmSubdir = if ($PSVersionTable.PSEdition -eq 'Desktop') { 'net48' } else { 'net8.0' }
    $targetDir = Join-Path -Path $LibraryPath -ChildPath $tfmSubdir
    if (-not (Test-Path -LiteralPath $targetDir -PathType Container)) {
        throw "MailKit assemblies were not found at '$targetDir'. Run Install-ADPENMailKit -DestinationPath '$LibraryPath' first."
    }

    Assert-SafeAssetPath -LiteralPath $LibraryPath -ExpectedType 'Container'
    Assert-SafeAssetPath -LiteralPath $targetDir -ExpectedType 'Container'

    $loadOrder = if ($PSVersionTable.PSEdition -eq 'Desktop') {
        @(
            'System.Runtime.CompilerServices.Unsafe.dll',
            'System.Buffers.dll',
            'System.Numerics.Vectors.dll',
            'System.Memory.dll',
            'System.Threading.Tasks.Extensions.dll',
            'System.Formats.Asn1.dll',
            'BouncyCastle.Cryptography.dll',
            'MimeKit.dll',
            'MailKit.dll'
        )
    } else {
        @(
            'BouncyCastle.Cryptography.dll',
            'MimeKit.dll',
            'MailKit.dll'
        )
    }

    foreach ($dllName in $loadOrder) {
        $dllPath = Join-Path -Path $targetDir -ChildPath $dllName
        if (-not (Test-Path -LiteralPath $dllPath -PathType Leaf)) {
            throw "Required MailKit dependency '$dllPath' is missing. Re-run Install-ADPENMailKit -DestinationPath '$LibraryPath'."
        }
        Assert-SafeAssetPath -LiteralPath $dllPath -ExpectedType 'Leaf'
        Add-Type -Path $dllPath -ErrorAction Stop
    }
}

function Resolve-ADPENMailKitSecret {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$MailKitConfig
    )

    if (-not [string]::IsNullOrWhiteSpace([string]$MailKitConfig.SecretName)) {
        if (-not (Get-Command -Name 'Get-Secret' -ErrorAction SilentlyContinue)) {
            Import-Module -Name 'Microsoft.PowerShell.SecretManagement' -ErrorAction Stop
        }
        $secretParams = @{
            Name        = ([string]$MailKitConfig.SecretName).Trim()
            AsPlainText = $true
            ErrorAction = 'Stop'
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$MailKitConfig.SecretVaultName)) {
            $secretParams['Vault'] = ([string]$MailKitConfig.SecretVaultName).Trim()
        }
        return [string](Get-Secret @secretParams)
    }

    if (-not [string]::IsNullOrWhiteSpace([string]$MailKitConfig.PasswordEnvVar)) {
        $envName = ([string]$MailKitConfig.PasswordEnvVar).Trim()
        $val = [System.Environment]::GetEnvironmentVariable($envName)
        if ([string]::IsNullOrWhiteSpace($val)) {
            throw "Environment variable '$envName' specified by Transport.MailKit.PasswordEnvVar is empty or unset."
        }
        return $val
    }

    throw 'MailKit Basic authentication requires either SecretName or PasswordEnvVar.'
}

function Send-ADPENMailKitMail {
    <#
    .SYNOPSIS
        Delivers an expanded message over SMTP STARTTLS/TLS or XOAUTH2 using MailKit and MimeKit.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$MailKitConfig,

        [Parameter(Mandatory = $true)]
        [string]$FromAddress,

        [Parameter()]
        [AllowEmptyString()]
        [string]$FromDisplayName = '',

        [Parameter(Mandatory = $true)]
        [string]$ToAddress,

        [Parameter()]
        [AllowEmptyString()]
        [string]$ToDisplayName = '',

        [Parameter(Mandatory = $true)]
        [pscustomobject]$ExpandedMessage,

        [Parameter()]
        [AllowNull()]
        [byte[]]$LogoBytes = $null,

        [Parameter()]
        [AllowNull()]
        [System.Net.Http.HttpClient]$HttpClient = $null,

        [Parameter()]
        [AllowNull()]
        [hashtable]$TokenCache = $null
    )

    Import-ADPENMailKitAssembly -LibraryPath ([string]$MailKitConfig.LibraryPath)

    $mimeMessage = $null
    $smtpClient = $null
    $rawStream = $null

    try {
        if ([bool]$ExpandedMessage.IsSmimeSigned) {
            $rawStream = [System.IO.MemoryStream]::new([byte[]]$ExpandedMessage.SmimeRawMimeBytes, $false)
            $mimeMessage = ('MimeKit.MimeMessage' -as [type])::Load($rawStream)
        } else {
            $mailboxType = 'MimeKit.MailboxAddress' -as [type]
            $mimeMessage = [System.Activator]::CreateInstance(('MimeKit.MimeMessage' -as [type]))
            $mimeMessage.From.Add($mailboxType::new($FromDisplayName, $FromAddress))
            $mimeMessage.To.Add($mailboxType::new($ToDisplayName, $ToAddress))
            $mimeMessage.Subject = [string]$ExpandedMessage.Subject

            $builder = [System.Activator]::CreateInstance(('MimeKit.BodyBuilder' -as [type]))
            $builder.TextBody = [string]$ExpandedMessage.PlainTextBody
            $builder.HtmlBody = [string]$ExpandedMessage.HtmlBody

            if ($null -ne $LogoBytes -and $LogoBytes.Length -gt 0) {
                $contentTypeType = 'MimeKit.ContentType' -as [type]
                $pngType = $contentTypeType::new('image', 'png')
                $resource = $builder.LinkedResources.Add('logo.png', $LogoBytes, $pngType)
                $resource.ContentId = 'logo'
            }

            $mimeMessage.Body = $builder.ToMessageBody()
        }

        $socketOptionsType = 'MailKit.Security.SecureSocketOptions' -as [type]
        $socketOption = switch ([string]$MailKitConfig.Security) {
            'StartTls'     { $socketOptionsType::StartTls }
            'SslOnConnect' { $socketOptionsType::SslOnConnect }
            default        { $socketOptionsType::None }
        }

        $smtpClient = [System.Activator]::CreateInstance(('MailKit.Net.Smtp.SmtpClient' -as [type]))
        $smtpClient.Connect(([string]$MailKitConfig.Host).Trim(), [int]$MailKitConfig.Port, $socketOption)

        $authMode = [string]$MailKitConfig.AuthMode
        if ($authMode -eq 'Basic') {
            $username = ([string]$MailKitConfig.Username).Trim()
            if ([string]::IsNullOrWhiteSpace($username)) {
                throw 'Transport.MailKit.Username must not be empty when AuthMode is Basic.'
            }
            $secretPlain = Resolve-ADPENMailKitSecret -MailKitConfig $MailKitConfig
            $smtpClient.Authenticate($username, $secretPlain)
        } elseif ($authMode -eq 'OAuth2') {
            $username = ([string]$MailKitConfig.Username).Trim()
            if ([string]::IsNullOrWhiteSpace($username)) {
                $username = $FromAddress
            }
            $ownsHttp = ($null -eq $HttpClient)
            $http = if ($ownsHttp) { [System.Net.Http.HttpClient]::new() } else { $HttpClient }
            try {
                $oauthCfg = @{
                    TenantId                 = [string]$MailKitConfig.OAuthTenantId
                    ClientId                 = [string]$MailKitConfig.OAuthClientId
                    CertificateThumbprint    = [string]$MailKitConfig.OAuthCertificateThumbprint
                    CertificateStoreLocation = 'LocalMachine'
                    ClientSecretEnvVar       = ''
                    AuthorityHost            = 'https://login.microsoftonline.com'
                }
                $oauthToken = Request-ADPENGraphAccessToken `
                    -GraphConfig $oauthCfg `
                    -HttpClient $http `
                    -TokenCache $TokenCache `
                    -Scope 'https://outlook.office365.com/.default'
            } finally {
                if ($ownsHttp -and $null -ne $http) {
                    $http.Dispose()
                }
            }

            $oauthMechanismType = 'MailKit.Security.SaslMechanismOAuth2' -as [type]
            $sasl = $oauthMechanismType::new($username, $oauthToken)
            $smtpClient.Authenticate($sasl)
        }

        $null = $smtpClient.Send($mimeMessage)
        $smtpClient.Disconnect($true)
    } finally {
        if ($null -ne $smtpClient) {
            $smtpClient.Dispose()
        }
        if ($null -ne $mimeMessage -and ($mimeMessage -is [System.IDisposable])) {
            $mimeMessage.Dispose()
        }
        if ($null -ne $rawStream) {
            $rawStream.Dispose()
        }
    }
}
