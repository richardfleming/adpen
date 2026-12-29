function Resolve-ADPENTemplateToken {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Template,

        [Parameter(Mandatory = $true)]
        [hashtable]$Tokens
    )

    $null = $Tokens.Count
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

function Format-ADPENExpiryHeadline {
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

function ConvertTo-ADPENWrappedBase64 {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [byte[]]$Bytes
    )

    return [System.Convert]::ToBase64String(
        $Bytes,
        [System.Base64FormattingOptions]::InsertLineBreaks
    )
}

function Format-ADPENMimeHeaderAddress {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Address,

        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$DisplayName
    )

    $cleanAddr = ConvertTo-SafeHeaderText -Value $Address
    $cleanName = ConvertTo-SafeHeaderText -Value $DisplayName
    if ([string]::IsNullOrWhiteSpace($cleanName)) {
        return "<$cleanAddr>"
    }

    $hasNonAscii = $cleanName -match '[^\u0020-\u007E]'
    if ($hasNonAscii) {
        $b64Name = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($cleanName))
        return "=?utf-8?B?${b64Name}?= <$cleanAddr>"
    }

    $escapedQuotes = $cleanName.Replace('\', '\\').Replace('"', '\"')
    return "`"$escapedQuotes`" <$cleanAddr>"
}

function Format-ADPENMimeSubjectHeader {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Subject
    )

    $cleanSubj = ConvertTo-SafeHeaderText -Value $Subject
    if ($cleanSubj -match '[^\u0020-\u007E]') {
        $b64 = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($cleanSubj))
        return "=?utf-8?B?${b64}?="
    }
    return $cleanSubj
}

function Protect-ADPENSmimeMessage {
    <#
    .SYNOPSIS
        Wraps a multipart/alternative + multipart/related email payload in a cryptographic PKCS#7 S/MIME envelope.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$SigningCertificate,

        [Parameter(Mandatory = $true)]
        [string]$FromAddress,

        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$FromDisplayName = '',

        [Parameter(Mandatory = $true)]
        [string]$ToAddress,

        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$ToDisplayName = '',

        [Parameter(Mandatory = $true)]
        [string]$Subject,

        [Parameter(Mandatory = $true)]
        [string]$PlainTextBody,

        [Parameter(Mandatory = $true)]
        [string]$HtmlBody,

        [Parameter()]
        [AllowNull()]
        [byte[]]$LogoBytes = $null
    )

    $crlf = "`r`n"
    $altBoundary = "=_adpen_alt_$([guid]::NewGuid().ToString('N'))"
    $relBoundary = "=_adpen_rel_$([guid]::NewGuid().ToString('N'))"

    $plainB64 = ConvertTo-ADPENWrappedBase64 -Bytes ([System.Text.Encoding]::UTF8.GetBytes($PlainTextBody))
    $htmlB64 = ConvertTo-ADPENWrappedBase64 -Bytes ([System.Text.Encoding]::UTF8.GetBytes($HtmlBody))

    $innerLines = [System.Collections.Generic.List[string]]::new()
    $innerLines.Add("Content-Type: multipart/alternative; boundary=`"$altBoundary`"")
    $innerLines.Add('')
    $innerLines.Add("--$altBoundary")
    $innerLines.Add('Content-Type: text/plain; charset=utf-8')
    $innerLines.Add('Content-Transfer-Encoding: base64')
    $innerLines.Add('')
    $innerLines.Add($plainB64)
    $innerLines.Add("--$altBoundary")

    if ($null -ne $LogoBytes -and $LogoBytes.Length -gt 0) {
        $logoB64 = ConvertTo-ADPENWrappedBase64 -Bytes $LogoBytes
        $innerLines.Add("Content-Type: multipart/related; type=`"text/html`"; boundary=`"$relBoundary`"")
        $innerLines.Add('')
        $innerLines.Add("--$relBoundary")
        $innerLines.Add('Content-Type: text/html; charset=utf-8')
        $innerLines.Add('Content-Transfer-Encoding: base64')
        $innerLines.Add('')
        $innerLines.Add($htmlB64)
        $innerLines.Add("--$relBoundary")
        $innerLines.Add('Content-Type: image/png; name="logo.png"')
        $innerLines.Add('Content-Transfer-Encoding: base64')
        $innerLines.Add('Content-Disposition: inline; filename="logo.png"')
        $innerLines.Add('Content-ID: <logo>')
        $innerLines.Add('')
        $innerLines.Add($logoB64)
        $innerLines.Add("--$relBoundary--")
    } else {
        $innerLines.Add('Content-Type: text/html; charset=utf-8')
        $innerLines.Add('Content-Transfer-Encoding: base64')
        $innerLines.Add('')
        $innerLines.Add($htmlB64)
    }

    $innerLines.Add("--$altBoundary--")
    $innerLines.Add('')

    $innerMimeString = $innerLines -join $crlf
    $innerMimeBytes = [System.Text.Encoding]::ASCII.GetBytes($innerMimeString)

    $contentInfo = [System.Security.Cryptography.Pkcs.ContentInfo]::new($innerMimeBytes)
    $signedCms = [System.Security.Cryptography.Pkcs.SignedCms]::new($contentInfo, $false)
    $cmsSigner = [System.Security.Cryptography.Pkcs.CmsSigner]::new(
        [System.Security.Cryptography.Pkcs.SubjectIdentifierType]::IssuerAndSerialNumber,
        $SigningCertificate
    )
    # SHA-256 OID: 2.16.840.1.101.3.4.2.1
    $cmsSigner.DigestAlgorithm = [System.Security.Cryptography.Oid]::new('2.16.840.1.101.3.4.2.1')
    $cmsSigner.IncludeOption = [System.Security.Cryptography.X509Certificates.X509IncludeOption]::EndCertOnly
    $signedCms.ComputeSignature($cmsSigner, $true)
    [byte[]]$pkcs7Bytes = $signedCms.Encode()

    $p7mWrapped = ConvertTo-ADPENWrappedBase64 -Bytes $pkcs7Bytes
    $fromHeader = Format-ADPENMimeHeaderAddress -Address $FromAddress -DisplayName $FromDisplayName
    $toHeader = Format-ADPENMimeHeaderAddress -Address $ToAddress -DisplayName $ToDisplayName
    $subjectHeader = Format-ADPENMimeSubjectHeader -Subject $Subject
    $rfcDate = [datetimeoffset]::UtcNow.ToString('r', [System.Globalization.CultureInfo]::InvariantCulture)

    $outerMimeLines = @(
        "From: $fromHeader"
        "To: $toHeader"
        "Subject: $subjectHeader"
        "Date: $rfcDate"
        'MIME-Version: 1.0'
        'Content-Type: application/pkcs7-mime; smime-type=signed-data; name="smime.p7m"'
        'Content-Transfer-Encoding: base64'
        'Content-Disposition: attachment; filename="smime.p7m"'
        ''
        $p7mWrapped
        ''
    )
    $fullRfc5322Text = $outerMimeLines -join $crlf
    $rawMimeBytes = [System.Text.Encoding]::ASCII.GetBytes($fullRfc5322Text)

    return [pscustomobject]@{
        Pkcs7Bytes        = $pkcs7Bytes
        RawMimeBytes      = $rawMimeBytes
        RawMimeBase64     = [System.Convert]::ToBase64String($rawMimeBytes)
    }
}

function Expand-ADPENTemplate {
    <#
    .SYNOPSIS
        Expands user notification or administrator summary HTML/plain-text templates with strict HTML/URI encoding.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('UserNotification', 'SummaryReport')]
        [string]$Kind,

        [Parameter(Mandatory = $true)]
        [string]$HtmlTemplate,

        [Parameter(Mandatory = $true)]
        [hashtable]$Config,

        [Parameter()]
        [AllowNull()]
        [pscustomobject]$Candidate = $null,

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$ExpiredEntries = @(),

        [Parameter()]
        [AllowEmptyCollection()]
        [object[]]$ExpiringTodayEntries = @(),

        [Parameter()]
        [int]$TotalSentCount = 0,

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow,

        [Parameter()]
        [AllowNull()]
        [byte[]]$LogoBytes = $null,

        [Parameter()]
        [AllowNull()]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$SmimeCertificate = $null,

        [Parameter()]
        [string]$RecipientAddress = '',

        [Parameter()]
        [string]$RecipientDisplayName = ''
    )

    $utcNow = $ReferenceUtc.ToUniversalTime()
    $nowLocal = $utcNow.ToLocalTime()
    $hasLogo = ($null -ne $LogoBytes -and $LogoBytes.Length -gt 0)
    $logoHtmlBlock = if ($hasLogo) {
        '<div class="card-header"><img src="cid:logo" alt="" /></div>'
    } else {
        ''
    }

    $fromAddress = ConvertTo-SafeHeaderText -Value ([string]$Config.Transport.FromAddress)
    $fromDisplayName = ConvertTo-SafeHeaderText -Value ([string]$Config.Transport.FromDisplayName)
    $encodedBotName = [System.Net.WebUtility]::HtmlEncode($fromDisplayName)

    if ($Kind -eq 'UserNotification') {
        if ($null -eq $Candidate) {
            throw 'Candidate parameter is required when Kind is UserNotification.'
        }

        $expiryLocal = ([datetime]$Candidate.ExpiresUtc).ToLocalTime()
        $headline = Format-ADPENExpiryHeadline -TimeLeft $Candidate.TimeRemaining -ExpiryLocal $expiryLocal -NowLocal $nowLocal
        $subject = ConvertTo-SafeHeaderText -Value "Your password $($headline.ExpireText) $($headline.ExpireTime)"

        $cleanDisplayName = ConvertTo-SafeHeaderText -Value ([string]$Candidate.DisplayName)
        $accountId = if (-not [string]::IsNullOrWhiteSpace([string]$Candidate.UserPrincipalName)) {
            ConvertTo-SafeHeaderText -Value ([string]$Candidate.UserPrincipalName)
        } else {
            ConvertTo-SafeHeaderText -Value ([string]$Candidate.SamAccountName)
        }

        $psoSuffix = ''
        if ($Candidate.PSObject.Properties['ResultantPSO'] -and -not [string]::IsNullOrWhiteSpace([string]$Candidate.ResultantPSO)) {
            $psoName = ([string]$Candidate.ResultantPSO -split ',')[0] -replace '^CN=', ''
            $psoSuffix = ' | Policy: <code>' + [System.Net.WebUtility]::HtmlEncode((ConvertTo-SafeHeaderText -Value $psoName)) + '</code>'
        }

        $tplCfg = $Config.Templates
        $mode = [string]$tplCfg.RemediationMode
        $portalDisplay = ConvertTo-SafeHeaderText -Value ([string]$tplCfg.PortalDisplayText)
        $portalUrl = ([string]$tplCfg.PortalUrl).Trim()
        $ssprUrl = ([string]$tplCfg.SsprUrl).Trim()
        $supportName = ConvertTo-SafeHeaderText -Value ([string]$tplCfg.SupportDisplayName)
        $supportText = ConvertTo-SafeHeaderText -Value ([string]$tplCfg.SupportContactText)
        $supportEmail = ConvertTo-SafeHeaderText -Value ([string]$tplCfg.SupportEmail)

        $remediationHtml = ''
        $remediationPlain = ''
        $supportHtml = ''
        $supportPlain = ''

        if ($mode -eq 'LinkFreeInstructions') {
            $encodedPortalDisplay = [System.Net.WebUtility]::HtmlEncode($portalDisplay)
            $remediationHtml = @(
                '<ol>'
                '<li><strong>On a corporate Windows workstation (in the office or connected to VPN):</strong> Press <code>Ctrl+Alt+Delete</code>, select <strong>Change a password</strong>, and follow the prompts.</li>'
                "<li><strong>Via corporate self-service portal:</strong> Open your browser manually and navigate to your bookmarked corporate portal (<code>$encodedPortalDisplay</code>). For your security, this email intentionally contains no clickable links.</li>"
                '</ol>'
            ) -join "`n"

            $remediationPlain = @(
                '1. On a corporate Windows workstation (in the office or connected to VPN):'
                '   Press Ctrl+Alt+Delete, select "Change a password", and follow the prompts.'
                "2. Via corporate self-service portal: Open your browser manually and navigate to $portalDisplay."
                '   (For your security, this notification intentionally contains no clickable links.)'
            ) -join [Environment]::NewLine

            $supportHtml = '<p>' + [System.Net.WebUtility]::HtmlEncode($supportText) + '</p>'
            $supportPlain = $supportText
        } elseif ($mode -eq 'EntraPasswordWriteback') {
            $encodedPortalUrl = [System.Net.WebUtility]::HtmlEncode($portalUrl)
            $encodedSsprUrl = [System.Net.WebUtility]::HtmlEncode($ssprUrl)
            $remediationHtml = @(
                '<ol>'
                "<li><strong>Change known password online (no VPN required):</strong> Visit <a href=`"$encodedPortalUrl`">$encodedPortalUrl</a> and sign in with your corporate credentials.</li>"
                "<li><strong>Forgot or already-expired password:</strong> Complete self-service verification at <a href=`"$encodedSsprUrl`">$encodedSsprUrl</a>.</li>"
                '<li><strong>On a Windows workstation (office or VPN):</strong> Press <code>Ctrl+Alt+Delete</code> and select <strong>Change a password</strong>.</li>'
                '</ol>'
            ) -join "`n"

            $remediationPlain = @(
                "1. Change known password online (no VPN required): $portalUrl"
                "2. Forgot or already-expired password (SSPR): $ssprUrl"
                '3. On a Windows workstation (office or VPN): Press Ctrl+Alt+Delete and select "Change a password".'
            ) -join [Environment]::NewLine

            if (-not [string]::IsNullOrWhiteSpace($supportEmail)) {
                $encodedMailHref = [System.Net.WebUtility]::HtmlEncode([System.Uri]::EscapeDataString($supportEmail).Replace('%40', '@'))
                $encodedSupName = [System.Net.WebUtility]::HtmlEncode($supportName)
                $supportHtml = '<p>' + [System.Net.WebUtility]::HtmlEncode($supportText) + " You may also email <a href=`"mailto:$encodedMailHref`">$encodedSupName</a>.</p>"
                $supportPlain = "$supportText ($supportName - $supportEmail)"
            } else {
                $supportHtml = '<p>' + [System.Net.WebUtility]::HtmlEncode($supportText) + '</p>'
                $supportPlain = $supportText
            }
        } else {
            # OnPremCtrlAltDel
            $remediationHtml = @(
                '<ol>'
                '<li>Ensure your workstation is in the corporate office or connected to the corporate VPN.</li>'
                '<li>Press <code>Ctrl+Alt+Delete</code> and choose <strong>Change a password</strong>.</li>'
                '<li>Enter your current password and your new password, then submit.</li>'
                '</ol>'
            ) -join "`n"

            $remediationPlain = @(
                '1. Ensure your workstation is in the corporate office or connected to the corporate VPN.'
                '2. Press Ctrl+Alt+Delete and choose "Change a password".'
                '3. Enter your current password and your new password, then submit.'
            ) -join [Environment]::NewLine

            $supportHtml = '<p>' + [System.Net.WebUtility]::HtmlEncode($supportText) + '</p>'
            $supportPlain = $supportText
        }

        $htmlBody = Resolve-ADPENTemplateToken -Template $HtmlTemplate -Tokens @{
            EMAIL_SUBJECT      = [System.Net.WebUtility]::HtmlEncode($subject)
            LOGO_BLOCK         = $logoHtmlBlock
            DISPLAY_NAME       = [System.Net.WebUtility]::HtmlEncode($cleanDisplayName)
            EXPIRE_TEXT        = [System.Net.WebUtility]::HtmlEncode($headline.ExpireText)
            EXPIRE_TIME        = [System.Net.WebUtility]::HtmlEncode($headline.ExpireTime)
            ACCOUNT_IDENTIFIER = [System.Net.WebUtility]::HtmlEncode($accountId)
            PSO_SUFFIX         = $psoSuffix
            REMEDIATION_HTML   = $remediationHtml
            SUPPORT_HTML       = $supportHtml
            BOT_NAME           = $encodedBotName
        }

        $plainBody = @(
            "Attention $cleanDisplayName,"
            ''
            "Your Active Directory password $($headline.ExpireText) $($headline.ExpireTime)."
            "Account: $accountId"
            ''
            'How to Update Your Password:'
            $remediationPlain
            ''
            'Need Assistance?'
            $supportPlain
            ''
            "Sent automatically by $fromDisplayName."
        ) -join [Environment]::NewLine
    } else {
        # SummaryReport
        $subject = ConvertTo-SafeHeaderText -Value ("ADPEN Password Expiry Summary - " + $utcNow.ToString('yyyy-MM-dd'))

        $expiredRowsHtml = if (@($ExpiredEntries).Count -eq 0) {
            '<tr class="empty-row"><td colspan="3">None</td></tr>'
        } else {
            @(
                foreach ($row in $ExpiredEntries) {
                    $u = [System.Net.WebUtility]::HtmlEncode("$($row.DisplayName) ($($row.SamAccountName))")
                    $d = [System.Net.WebUtility]::HtmlEncode([string]$row.Domain)
                    $t = [System.Net.WebUtility]::HtmlEncode([string]$row.FormattedExpiry)
                    "<tr><td>$u</td><td>$d</td><td>$t</td></tr>"
                }
            ) -join "`n"
        }

        $todayRowsHtml = if (@($ExpiringTodayEntries).Count -eq 0) {
            '<tr class="empty-row"><td colspan="3">None</td></tr>'
        } else {
            @(
                foreach ($row in $ExpiringTodayEntries) {
                    $u = [System.Net.WebUtility]::HtmlEncode("$($row.DisplayName) ($($row.SamAccountName))")
                    $d = [System.Net.WebUtility]::HtmlEncode([string]$row.Domain)
                    $t = [System.Net.WebUtility]::HtmlEncode([string]$row.FormattedExpiry)
                    "<tr><td>$u</td><td>$d</td><td>$t</td></tr>"
                }
            ) -join "`n"
        }

        $expiredRowsPlain = if (@($ExpiredEntries).Count -eq 0) {
            '  None'
        } else {
            @($ExpiredEntries | ForEach-Object { "  - $($_.DisplayName) ($($_.SamAccountName)) [$($_.Domain)]: $($_.FormattedExpiry)" }) -join [Environment]::NewLine
        }

        $todayRowsPlain = if (@($ExpiringTodayEntries).Count -eq 0) {
            '  None'
        } else {
            @($ExpiringTodayEntries | ForEach-Object { "  - $($_.DisplayName) ($($_.SamAccountName)) [$($_.Domain)]: $($_.FormattedExpiry)" }) -join [Environment]::NewLine
        }

        $htmlBody = Resolve-ADPENTemplateToken -Template $HtmlTemplate -Tokens @{
            EMAIL_SUBJECT        = [System.Net.WebUtility]::HtmlEncode($subject)
            LOGO_BLOCK           = $logoHtmlBlock
            REPORT_GENERATED_UTC = [System.Net.WebUtility]::HtmlEncode($utcNow.ToString('yyyy-MM-dd HH:mm:ss \U\T\C'))
            TOTAL_SENT           = [System.Net.WebUtility]::HtmlEncode([string]$TotalSentCount)
            EXPIRED_PASSWORDS    = $expiredRowsHtml
            EXPIRING_TODAY       = $todayRowsHtml
            BOT_NAME             = $encodedBotName
        }

        $plainBody = @(
            'Password Expiration Operational Summary'
            '======================================='
            "Generated: $($utcNow.ToString('yyyy-MM-dd HH:mm:ss')) UTC | Notifications Sent: $TotalSentCount"
            ''
            'Expired Accounts:'
            $expiredRowsPlain
            ''
            'Expiring Within 24 Hours:'
            $todayRowsPlain
            ''
            "Sent automatically by $fromDisplayName."
        ) -join [Environment]::NewLine
    }

    $smimeEnvelope = $null
    if ([bool]$Config.Templates.SmimeSign) {
        if ($null -eq $SmimeCertificate) {
            throw 'SmimeSign is enabled, but no S/MIME X.509 signing certificate was provided.'
        }
        $smimeEnvelope = Protect-ADPENSmimeMessage `
            -SigningCertificate $SmimeCertificate `
            -FromAddress $fromAddress `
            -FromDisplayName $fromDisplayName `
            -ToAddress $RecipientAddress `
            -ToDisplayName $RecipientDisplayName `
            -Subject $subject `
            -PlainTextBody $plainBody `
            -HtmlBody $htmlBody `
            -LogoBytes $LogoBytes
    }

    return [pscustomobject]@{
        Subject           = $subject
        PlainTextBody     = $plainBody
        HtmlBody          = $htmlBody
        IsSmimeSigned     = ($null -ne $smimeEnvelope)
        SmimePkcs7Bytes   = if ($null -ne $smimeEnvelope) { $smimeEnvelope.Pkcs7Bytes } else { $null }
        SmimeRawMimeBytes = if ($null -ne $smimeEnvelope) { $smimeEnvelope.RawMimeBytes } else { $null }
        SmimeRawBase64    = if ($null -ne $smimeEnvelope) { $smimeEnvelope.RawMimeBase64 } else { $null }
    }
}
