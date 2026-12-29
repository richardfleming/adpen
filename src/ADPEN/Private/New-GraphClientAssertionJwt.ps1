function ConvertTo-ADPENBase64Url {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [byte[]]$Bytes
    )

    return [System.Convert]::ToBase64String($Bytes).
        TrimEnd('=').
        Replace('+', '-').
        Replace('/', '_')
}

function New-GraphClientAssertionJwt {
    <#
    .SYNOPSIS
        Builds an RFC 7523 RS256 client-assertion JWT signed by an X.509 certificate private key.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions',
        '',
        Justification = 'Pure in-memory cryptographic token builder with no system state mutation.'
    )]
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TenantId,

        [Parameter(Mandatory = $true)]
        [string]$ClientId,

        [Parameter(Mandatory = $true)]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,

        [Parameter()]
        [string]$AuthorityHost = 'https://login.microsoftonline.com',

        [Parameter()]
        [int]$LifetimeSeconds = 600,

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow
    )

    if (-not $Certificate.HasPrivateKey) {
        throw "Certificate '$($Certificate.Thumbprint)' does not contain a private key for signing JWT assertions."
    }

    $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
    try {
        if ($null -eq $rsa) {
            throw "Certificate '$($Certificate.Thumbprint)' does not expose an RSA private key."
        }

        $sha1 = [System.Security.Cryptography.SHA1]::Create()
        $sha256 = [System.Security.Cryptography.SHA256]::Create()
        try {
            [byte[]]$certRaw = $Certificate.RawData
            $x5t = ConvertTo-ADPENBase64Url -Bytes ($sha1.ComputeHash($certRaw))
            $x5tS256 = ConvertTo-ADPENBase64Url -Bytes ($sha256.ComputeHash($certRaw))
        } finally {
            $sha1.Dispose()
            $sha256.Dispose()
        }

        $cleanAuthority = $AuthorityHost.Trim().TrimEnd('/')
        $audience = "$cleanAuthority/$($TenantId.Trim())/oauth2/v2.0/token"

        $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
        $utcNow = $ReferenceUtc.ToUniversalTime()
        $nbf = [int64][math]::Floor(($utcNow.AddSeconds(-30) - $epoch).TotalSeconds)
        $iat = [int64][math]::Floor(($utcNow - $epoch).TotalSeconds)
        $exp = [int64][math]::Floor(($utcNow.AddSeconds([math]::Max(60, $LifetimeSeconds)) - $epoch).TotalSeconds)

        $headerObj = [ordered]@{
            alg        = 'RS256'
            typ        = 'JWT'
            x5t        = $x5t
            'x5t#S256' = $x5tS256
        }

        $payloadObj = [ordered]@{
            aud = $audience
            iss = $ClientId.Trim()
            sub = $ClientId.Trim()
            jti = [guid]::NewGuid().ToString('D')
            nbf = $nbf
            iat = $iat
            exp = $exp
        }

        $headerJson = ConvertTo-Json -InputObject $headerObj -Compress
        $payloadJson = ConvertTo-Json -InputObject $payloadObj -Compress

        $encodedHeader = ConvertTo-ADPENBase64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($headerJson))
        $encodedPayload = ConvertTo-ADPENBase64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes($payloadJson))
        $signingInput = "$encodedHeader.$encodedPayload"

        [byte[]]$signatureBytes = $rsa.SignData(
            [System.Text.Encoding]::ASCII.GetBytes($signingInput),
            [System.Security.Cryptography.HashAlgorithmName]::SHA256,
            [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
        )
        $encodedSignature = ConvertTo-ADPENBase64Url -Bytes $signatureBytes

        return "$signingInput.$encodedSignature"
    } finally {
        if ($null -ne $rsa) {
            $rsa.Dispose()
        }
    }
}
