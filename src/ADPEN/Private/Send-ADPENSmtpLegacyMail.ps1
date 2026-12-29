function New-ADPENSmtpLegacyClient {
    <#
    .SYNOPSIS
        Creates a configured System.Net.Mail.SmtpClient instance for internal relay delivery.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions',
        '',
        Justification = 'In-memory SmtpClient factory; network I/O occurs only inside ShouldProcess-guarded Send calls.'
    )]
    [CmdletBinding()]
    [OutputType([System.Net.Mail.SmtpClient])]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$SmtpConfig
    )

    if ($PSVersionTable.PSEdition -eq 'Desktop' -and [bool]$SmtpConfig.EnableSsl) {
        [System.Net.ServicePointManager]::SecurityProtocol = (
            [System.Net.ServicePointManager]::SecurityProtocol -bor
            [System.Net.SecurityProtocolType]::Tls12
        )
    }

    $hostName = ConvertTo-SafeHeaderText -Value ([string]$SmtpConfig.Host)
    $client = [System.Net.Mail.SmtpClient]::new($hostName, [int]$SmtpConfig.Port)
    $client.EnableSsl = [bool]$SmtpConfig.EnableSsl
    $client.UseDefaultCredentials = [bool]$SmtpConfig.UseDefaultCredentials

    if (-not $client.UseDefaultCredentials -and -not [string]::IsNullOrWhiteSpace([string]$SmtpConfig.Username)) {
        $envVarName = ([string]$SmtpConfig.PasswordEnvVar).Trim()
        if ([string]::IsNullOrWhiteSpace($envVarName)) {
            throw 'Transport.SmtpLegacy.PasswordEnvVar must be specified when Username is configured.'
        }
        $secretVal = [System.Environment]::GetEnvironmentVariable($envVarName)
        if ([string]::IsNullOrWhiteSpace($secretVal)) {
            throw "Environment variable '$envVarName' specified by Transport.SmtpLegacy.PasswordEnvVar is empty or unset."
        }
        $client.Credentials = [System.Net.NetworkCredential]::new(([string]$SmtpConfig.Username).Trim(), $secretVal)
    }

    return $client
}

function Send-ADPENSmtpLegacyMail {
    <#
    .SYNOPSIS
        Delivers an expanded message (standard multipart or S/MIME PKCS#7) using a pooled .NET SmtpClient.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Net.Mail.SmtpClient]$SmtpClient,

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
        [byte[]]$LogoBytes = $null
    )

    $mailMessage = $null
    $plainView = $null
    $htmlView = $null
    $smimeView = $null
    $smimeStream = $null
    $logoStream = $null
    $logoResource = $null

    try {
        $mailMessage = [System.Net.Mail.MailMessage]::new()
        $mailMessage.From = [System.Net.Mail.MailAddress]::new($FromAddress, $FromDisplayName)
        $mailMessage.To.Add([System.Net.Mail.MailAddress]::new($ToAddress, $ToDisplayName))
        $mailMessage.Subject = [string]$ExpandedMessage.Subject
        $mailMessage.SubjectEncoding = [System.Text.Encoding]::UTF8
        $mailMessage.BodyEncoding = [System.Text.Encoding]::UTF8

        if ([bool]$ExpandedMessage.IsSmimeSigned) {
            $smimeStream = [System.IO.MemoryStream]::new([byte[]]$ExpandedMessage.SmimePkcs7Bytes, $false)
            $contentType = [System.Net.Mime.ContentType]::new('application/pkcs7-mime; smime-type=signed-data; name="smime.p7m"')
            $smimeView = [System.Net.Mail.AlternateView]::new($smimeStream, $contentType)
            $smimeView.TransferEncoding = [System.Net.Mime.TransferEncoding]::Base64
            $mailMessage.AlternateViews.Add($smimeView)
        } else {
            $plainView = [System.Net.Mail.AlternateView]::CreateAlternateViewFromString(
                [string]$ExpandedMessage.PlainTextBody,
                [System.Text.Encoding]::UTF8,
                'text/plain'
            )

            $htmlView = [System.Net.Mail.AlternateView]::CreateAlternateViewFromString(
                [string]$ExpandedMessage.HtmlBody,
                [System.Text.Encoding]::UTF8,
                'text/html'
            )

            if ($null -ne $LogoBytes -and $LogoBytes.Length -gt 0) {
                $logoStream = [System.IO.MemoryStream]::new($LogoBytes, $false)
                $logoResource = [System.Net.Mail.LinkedResource]::new($logoStream, 'image/png')
                $logoResource.ContentId = 'logo'
                $htmlView.LinkedResources.Add($logoResource)
            }

            $mailMessage.AlternateViews.Add($plainView)
            $mailMessage.AlternateViews.Add($htmlView)
        }

        $SmtpClient.Send($mailMessage)
    } finally {
        if ($null -ne $mailMessage) {
            $mailMessage.Dispose()
        } else {
            if ($null -ne $smimeView) { $smimeView.Dispose() }
            if ($null -ne $htmlView) { $htmlView.Dispose() }
            if ($null -ne $plainView) { $plainView.Dispose() }
            if ($null -ne $logoResource) { $logoResource.Dispose() }
        }
        if ($null -ne $smimeStream) {
            $smimeStream.Dispose()
        }
        if ($null -ne $logoStream) {
            $logoStream.Dispose()
        }
    }
}
