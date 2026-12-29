function Invoke-ADPENHttpWithRetry {
    <#
    .SYNOPSIS
        Executes an HTTP request via System.Net.Http.HttpClient with automatic HTTP 429 Retry-After and 5xx backoff.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [System.Net.Http.HttpClient]$HttpClient,

        [Parameter(Mandatory = $true)]
        [scriptblock]$RequestFactory,

        [Parameter()]
        [int]$MaxRetries = 3
    )

    $attempt = 0
    while ($true) {
        $attempt++
        $request = $null
        $response = $null

        try {
            $request = & $RequestFactory
            $response = $HttpClient.SendAsync($request).GetAwaiter().GetResult()
            $statusCode = [int]$response.StatusCode
            $bodyText = if ($null -ne $response.Content) {
                $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            } else {
                ''
            }

            if ($statusCode -ge 200 -and $statusCode -lt 300) {
                return [pscustomobject]@{
                    StatusCode = $statusCode
                    Body       = $bodyText
                }
            }

            $isTransient = ($statusCode -eq 429) -or ($statusCode -ge 500 -and $statusCode -lt 600)
            if ($isTransient -and $attempt -le $MaxRetries) {
                $waitSeconds = [int][math]::Pow(2, $attempt - 1)
                if ($null -ne $response.Headers -and $null -ne $response.Headers.RetryAfter) {
                    $retryAfter = $response.Headers.RetryAfter
                    if ($null -ne $retryAfter.Delta) {
                        $waitSeconds = [int][math]::Ceiling(([timespan]$retryAfter.Delta).TotalSeconds)
                    } elseif ($null -ne $retryAfter.Date) {
                        $deltaFromDate = (([datetimeoffset]$retryAfter.Date).UtcDateTime - [datetime]::UtcNow).TotalSeconds
                        $waitSeconds = [int][math]::Ceiling($deltaFromDate)
                    }
                }

                $clampedWait = [math]::Max(1, [math]::Min(120, $waitSeconds))
                Write-Verbose "HTTP $statusCode received on attempt $attempt/$($MaxRetries + 1); waiting $clampedWait second(s) before retry."
                Start-Sleep -Seconds $clampedWait
                continue
            }

            $truncatedBody = if ($bodyText.Length -gt 400) { $bodyText.Substring(0, 400) + '...' } else { $bodyText }
            throw "HTTP request failed with status code $statusCode after $attempt attempt(s): $truncatedBody"
        } finally {
            if ($null -ne $response) {
                $response.Dispose()
            }
            if ($null -ne $request) {
                $request.Dispose()
            }
        }
    }
}

function Request-ADPENGraphAccessToken {
    <#
    .SYNOPSIS
        Acquires and caches an OAuth 2.0 access token from Microsoft Entra ID using an X.509 certificate or environment secret.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$GraphConfig,

        [Parameter(Mandatory = $true)]
        [System.Net.Http.HttpClient]$HttpClient,

        [Parameter()]
        [AllowNull()]
        [hashtable]$TokenCache = $null,

        [Parameter()]
        [AllowNull()]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$ClientCertificate = $null,

        [Parameter()]
        [string]$Scope = 'https://graph.microsoft.com/.default'
    )

    $cacheKey = "$($GraphConfig.TenantId):$($GraphConfig.ClientId):$Scope"
    if ($null -ne $TokenCache -and $TokenCache.ContainsKey($cacheKey)) {
        $cached = $TokenCache[$cacheKey]
        if ($null -ne $cached -and ([datetime]$cached.ExpiresAtUtc) -gt ([datetime]::UtcNow.AddMinutes(2))) {
            return [string]$cached.AccessToken
        }
    }

    $tenantId = ([string]$GraphConfig.TenantId).Trim()
    $clientId = ([string]$GraphConfig.ClientId).Trim()
    $authorityHost = ([string]$GraphConfig.AuthorityHost).Trim().TrimEnd('/')

    if ([string]::IsNullOrWhiteSpace($tenantId) -or $tenantId -eq '00000000-0000-0000-0000-000000000000') {
        throw 'Transport.Graph.TenantId must be configured with a valid Entra directory tenant ID.'
    }
    if ([string]::IsNullOrWhiteSpace($clientId) -or $clientId -eq '00000000-0000-0000-0000-000000000000') {
        throw 'Transport.Graph.ClientId must be configured with a valid Entra application client ID.'
    }

    $cert = $ClientCertificate
    if ($null -eq $cert -and -not [string]::IsNullOrWhiteSpace([string]$GraphConfig.CertificateThumbprint)) {
        $cert = Get-ADPENCertificate `
            -Thumbprint ([string]$GraphConfig.CertificateThumbprint) `
            -StoreLocation ([string]$GraphConfig.CertificateStoreLocation)
    }

    $formPairs = [System.Collections.Generic.List[System.Collections.Generic.KeyValuePair[string, string]]]::new()
    $formPairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new('client_id', $clientId))
    $formPairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new('scope', $Scope))
    $formPairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new('grant_type', 'client_credentials'))

    if ($null -ne $cert) {
        $jwt = New-GraphClientAssertionJwt `
            -TenantId $tenantId `
            -ClientId $clientId `
            -Certificate $cert `
            -AuthorityHost $authorityHost
        $formPairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new('client_assertion_type', 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'))
        $formPairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new('client_assertion', $jwt))
    } elseif (-not [string]::IsNullOrWhiteSpace([string]$GraphConfig.ClientSecretEnvVar)) {
        $envName = ([string]$GraphConfig.ClientSecretEnvVar).Trim()
        $secretVal = [System.Environment]::GetEnvironmentVariable($envName)
        if ([string]::IsNullOrWhiteSpace($secretVal)) {
            throw "Environment variable '$envName' specified by Transport.Graph.ClientSecretEnvVar is empty or unset."
        }
        $formPairs.Add([System.Collections.Generic.KeyValuePair[string, string]]::new('client_secret', $secretVal))
    } else {
        throw 'Graph authentication requires either CertificateThumbprint (recommended for gMSA) or ClientSecretEnvVar.'
    }

    $tokenUri = "$authorityHost/$tenantId/oauth2/v2.0/token"
    $tokenResp = Invoke-ADPENHttpWithRetry -HttpClient $HttpClient -RequestFactory {
        $req = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::Post, $tokenUri)
        $req.Content = [System.Net.Http.FormUrlEncodedContent]::new($formPairs)
        return $req
    }.GetNewClosure()

    $parsedToken = ConvertFrom-Json -InputObject $tokenResp.Body -ErrorAction Stop
    if ($null -eq $parsedToken -or -not $parsedToken.PSObject.Properties['access_token'] -or [string]::IsNullOrWhiteSpace([string]$parsedToken.access_token)) {
        throw 'Entra token endpoint response did not include an access_token.'
    }

    $expiresInSec = if ($parsedToken.PSObject.Properties['expires_in'] -and $null -ne $parsedToken.expires_in) {
        [int]$parsedToken.expires_in
    } else {
        3600
    }

    $accessToken = [string]$parsedToken.access_token
    if ($null -ne $TokenCache) {
        $TokenCache[$cacheKey] = @{
            AccessToken  = $accessToken
            ExpiresAtUtc = [datetime]::UtcNow.AddSeconds($expiresInSec)
        }
    }

    return $accessToken
}

function Send-ADPENGraphMail {
    <#
    .SYNOPSIS
        Delivers an expanded notification or summary message via Microsoft Graph POST /v1.0/users/{id}/sendMail.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$GraphConfig,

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
        [hashtable]$TokenCache = $null,

        [Parameter()]
        [AllowNull()]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$ClientCertificate = $null,

        [Parameter()]
        [int]$MaxRetries = 3
    )

    $ownsClient = ($null -eq $HttpClient)
    $activeClient = if ($ownsClient) { [System.Net.Http.HttpClient]::new() } else { $HttpClient }

    try {
        $accessToken = Request-ADPENGraphAccessToken `
            -GraphConfig $GraphConfig `
            -HttpClient $activeClient `
            -TokenCache $TokenCache `
            -ClientCertificate $ClientCertificate

        $graphEndpoint = ([string]$GraphConfig.GraphEndpoint).Trim().TrimEnd('/')
        $encodedSender = [System.Uri]::EscapeDataString($FromAddress.Trim())
        $sendMailUri = "$graphEndpoint/v1.0/users/$encodedSender/sendMail"

        if ([bool]$ExpandedMessage.IsSmimeSigned) {
            $rawBase64Mime = [string]$ExpandedMessage.SmimeRawBase64
            $null = Invoke-ADPENHttpWithRetry -HttpClient $activeClient -MaxRetries $MaxRetries -RequestFactory {
                $req = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::Post, $sendMailUri)
                $req.Headers.Authorization = [System.Net.Http.Headers.AuthenticationHeaderValue]::new('Bearer', $accessToken)
                $req.Content = [System.Net.Http.StringContent]::new($rawBase64Mime, [System.Text.Encoding]::ASCII, 'text/plain')
                return $req
            }.GetNewClosure()
            return
        }

        $messagePayload = [ordered]@{
            subject      = [string]$ExpandedMessage.Subject
            from         = [ordered]@{
                emailAddress = [ordered]@{
                    address = $FromAddress
                    name    = $FromDisplayName
                }
            }
            toRecipients = @(
                [ordered]@{
                    emailAddress = [ordered]@{
                        address = $ToAddress
                        name    = $ToDisplayName
                    }
                }
            )
            body         = [ordered]@{
                contentType = 'HTML'
                content     = [string]$ExpandedMessage.HtmlBody
            }
        }

        if ($null -ne $LogoBytes -and $LogoBytes.Length -gt 0) {
            $messagePayload['attachments'] = @(
                [ordered]@{
                    '@odata.type' = '#microsoft.graph.fileAttachment'
                    name          = 'logo.png'
                    contentType   = 'image/png'
                    contentId     = 'logo'
                    isInline      = $true
                    contentBytes  = [System.Convert]::ToBase64String($LogoBytes)
                }
            )
        }

        $envelopePayload = [ordered]@{
            message         = $messagePayload
            saveToSentItems = $false
        }
        $jsonPayload = ConvertTo-Json -InputObject $envelopePayload -Depth 10 -Compress

        $null = Invoke-ADPENHttpWithRetry -HttpClient $activeClient -MaxRetries $MaxRetries -RequestFactory {
            $req = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::Post, $sendMailUri)
            $req.Headers.Authorization = [System.Net.Http.Headers.AuthenticationHeaderValue]::new('Bearer', $accessToken)
            $req.Content = [System.Net.Http.StringContent]::new($jsonPayload, [System.Text.Encoding]::UTF8, 'application/json')
            return $req
        }.GetNewClosure()
    } finally {
        if ($ownsClient -and $null -ne $activeClient) {
            $activeClient.Dispose()
        }
    }
}
