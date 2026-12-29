function New-ADPENCheckRecord {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSUseShouldProcessForStateChangingFunctions',
        '',
        Justification = 'Pure in-memory diagnostic result object constructor.'
    )]
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Check,

        [Parameter(Mandatory = $true)]
        [bool]$Passed,

        [Parameter()]
        [ValidateSet('Information', 'Warning', 'Error')]
        [string]$Severity = 'Information',

        [Parameter(Mandatory = $true)]
        [string]$Detail
    )

    return [pscustomobject]@{
        PSTypeName = 'ADPEN.ConfigCheckResult'
        Check      = $Check
        Passed     = $Passed
        Severity   = $Severity
        Detail     = $Detail
    }
}

function Test-ADPENConfiguration {
    <#
    .SYNOPSIS
        Performs pre-flight validation of ADPEN configuration, templates, ledger storage, certificates, and AD connectivity.
    .DESCRIPTION
        Validates config.psd1 syntax and schema constraints, verifies templates and logo.png are free of
        symlinks/reparse points, inspects state ledger directory readiness, checks X.509 certificate private
        key accessibility when Graph or S/MIME certificates are configured, and optionally probes Active Directory
        domain resolution.
    .PARAMETER ConfigPath
        Path to the ADPEN config.psd1 data file.
    .PARAMETER SkipDirectoryProbe
        Skips live Active Directory domain resolution checks (useful during offline staging).
    .PARAMETER ThrowOnFailure
        Throws a terminating error if one or more checks fail.
    .EXAMPLE
        Test-ADPENConfiguration -ConfigPath 'C:\ProgramData\ADPEN\config.psd1'
    #>
    [CmdletBinding()]
    [OutputType('ADPEN.ConfigCheckResult')]
    param(
        [Parameter()]
        [string]$ConfigPath,

        [Parameter()]
        [switch]$SkipDirectoryProbe,

        [Parameter()]
        [switch]$ThrowOnFailure
    )

    $results = [System.Collections.Generic.List[pscustomobject]]::new()
    $cfg = $null

    try {
        $cfg = Import-ADPENConfig -ConfigPath $ConfigPath
        $results.Add((New-ADPENCheckRecord -Check 'ConfigSchema' -Passed $true -Detail "Configuration loaded cleanly from '$($cfg.ConfigPath)'."))
    } catch {
        $results.Add((New-ADPENCheckRecord -Check 'ConfigSchema' -Passed $false -Severity 'Error' -Detail $_.Exception.Message))
        foreach ($r in $results) { Write-Output $r }
        if ($ThrowOnFailure) {
            throw "ADPEN configuration validation failed: $($_.Exception.Message)"
        }
        return
    }

    # Check Templates & ReparsePoint safety
    try {
        $tplDir = [string]$cfg.Templates.TemplateDirectory
        Assert-SafeAssetPath -LiteralPath $tplDir -ExpectedType 'Container'
        Assert-SafeAssetPath -LiteralPath (Join-Path -Path $tplDir -ChildPath 'notification.html') -ExpectedType 'Leaf'
        if ([bool]$cfg.Telemetry.SendSummaryEmail) {
            Assert-SafeAssetPath -LiteralPath (Join-Path -Path $tplDir -ChildPath 'summary-report.html') -ExpectedType 'Leaf'
        }
        $logoPath = Join-Path -Path $tplDir -ChildPath 'logo.png'
        if (Test-Path -LiteralPath $logoPath) {
            Assert-SafeAssetPath -LiteralPath $logoPath -ExpectedType 'Leaf'
        }
        $results.Add((New-ADPENCheckRecord -Check 'Templates' -Passed $true -Detail "Templates directory '$tplDir' verified (reparse-point free)."))
    } catch {
        $results.Add((New-ADPENCheckRecord -Check 'Templates' -Passed $false -Severity 'Error' -Detail $_.Exception.Message))
    }

    # Check StateLedger parent path
    try {
        $ledgerPath = [string]$cfg.Schedule.StateLedgerPath
        $ledgerParent = Split-Path -Path $ledgerPath -Parent
        if (-not [string]::IsNullOrWhiteSpace($ledgerParent) -and (Test-Path -LiteralPath $ledgerParent -PathType Container)) {
            Assert-SafeAssetPath -LiteralPath $ledgerParent -ExpectedType 'Container'
        }
        if (Test-Path -LiteralPath $ledgerPath -PathType Leaf) {
            $null = Get-ADPENLedger -LedgerPath $ledgerPath
        }
        $results.Add((New-ADPENCheckRecord -Check 'StateLedger' -Passed $true -Detail "State ledger path '$ledgerPath' verified."))
    } catch {
        $results.Add((New-ADPENCheckRecord -Check 'StateLedger' -Passed $false -Severity 'Error' -Detail $_.Exception.Message))
    }

    # Check Transport readiness
    $provider = [string]$cfg.Transport.Provider
    try {
        if ($provider -eq 'Graph') {
            $g = $cfg.Transport.Graph
            if ([string]$g.TenantId -eq '00000000-0000-0000-0000-000000000000' -or
                [string]$g.ClientId -eq '00000000-0000-0000-0000-000000000000') {
                throw 'Transport.Graph.TenantId and ClientId still contain placeholder zero GUIDs.'
            }
            if (-not [string]::IsNullOrWhiteSpace([string]$g.CertificateThumbprint)) {
                $cert = Get-ADPENCertificate -Thumbprint ([string]$g.CertificateThumbprint) -StoreLocation ([string]$g.CertificateStoreLocation)
                $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
                try {
                    if ($null -eq $rsa) {
                        throw "Graph certificate '$($cert.Thumbprint)' RSA private key is not accessible to current identity."
                    }
                } finally {
                    if ($null -ne $rsa) {
                        $rsa.Dispose()
                    }
                }
            } elseif ([string]::IsNullOrWhiteSpace([string]$g.ClientSecretEnvVar)) {
                throw 'Configure Transport.Graph.CertificateThumbprint (recommended) or ClientSecretEnvVar.'
            }
            $results.Add((New-ADPENCheckRecord -Check 'Transport' -Passed $true -Detail 'Microsoft Graph transport settings and credentials verified.'))
        } elseif ($provider -eq 'MailKit') {
            $tfmSubdir = if ($PSVersionTable.PSEdition -eq 'Desktop') { 'net48' } else { 'net8.0' }
            $mkDll = Join-Path -Path (Join-Path -Path ([string]$cfg.Transport.MailKit.LibraryPath) -ChildPath $tfmSubdir) -ChildPath 'MailKit.dll'
            if (-not (Test-Path -LiteralPath $mkDll -PathType Leaf)) {
                throw "MailKit assembly not found at '$mkDll'. Run Install-ADPENMailKit first."
            }
            $results.Add((New-ADPENCheckRecord -Check 'Transport' -Passed $true -Detail "MailKit transport verified at '$mkDll'."))
        } else {
            if (-not [bool]$cfg.Transport.SmtpLegacy.EnableSsl) {
                $results.Add((New-ADPENCheckRecord -Check 'Transport' -Passed $true -Severity 'Warning' -Detail 'SmtpLegacy has EnableSsl = $false; enable STARTTLS/TLS unless operating strictly over loopback.'))
            } else {
                $results.Add((New-ADPENCheckRecord -Check 'Transport' -Passed $true -Detail 'SmtpLegacy transport configuration verified.'))
            }
        }
    } catch {
        $results.Add((New-ADPENCheckRecord -Check 'Transport' -Passed $false -Severity 'Error' -Detail $_.Exception.Message))
    }

    # Check S/MIME certificate if enabled
    if ([bool]$cfg.Templates.SmimeSign) {
        try {
            $smimeCert = Get-ADPENCertificate `
                -Thumbprint ([string]$cfg.Templates.SmimeCertificateThumbprint) `
                -StoreLocation ([string]$cfg.Templates.SmimeCertificateStoreLocation)
            $results.Add((New-ADPENCheckRecord -Check 'SmimeCertificate' -Passed $true -Detail "S/MIME signing certificate '$($smimeCert.Subject)' verified with private key."))
        } catch {
            $results.Add((New-ADPENCheckRecord -Check 'SmimeCertificate' -Passed $false -Severity 'Error' -Detail $_.Exception.Message))
        }
    }

    # Check Active Directory domain resolution unless skipped
    if (-not $SkipDirectoryProbe) {
        try {
            $domains = Get-ADPENResolvedDomain -Scope ([string]$cfg.Directory.Scope) -Domains $cfg.Directory.Domains
            $results.Add((New-ADPENCheckRecord -Check 'ActiveDirectory' -Passed $true -Detail "Resolved Active Directory domain target(s): $($domains -join ', ')."))
        } catch {
            $results.Add((New-ADPENCheckRecord -Check 'ActiveDirectory' -Passed $false -Severity 'Error' -Detail $_.Exception.Message))
        }
    }

    $failures = @($results | Where-Object { -not $_.Passed })
    foreach ($item in $results) {
        Write-Output $item
    }

    if ($ThrowOnFailure -and $failures.Count -gt 0) {
        $failedNames = ($failures | ForEach-Object { $_.Check }) -join ', '
        throw "ADPEN pre-flight validation failed on check(s): $failedNames."
    }
}
