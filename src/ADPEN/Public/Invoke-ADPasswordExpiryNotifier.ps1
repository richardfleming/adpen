function Invoke-ADPasswordExpiryNotifier {
    <#
    .SYNOPSIS
        Evaluates Active Directory password expiration milestones, enforces safety circuit breakers, and sends notifications.
    .DESCRIPTION
        Primary orchestrator for ADPEN v2.0. Acquires a named execution mutex, validates site configuration
        and template integrity, evaluates per-domain ADWS password expiry timestamps against an atomic
        idempotency ledger (ObjectGUID + pwdLastSet), enforces count and domain-percentage circuit breakers,
        and delivers notifications via Microsoft Graph, MailKit, or internal legacy SMTP.
    .PARAMETER ConfigPath
        Path to the ADPEN config.psd1 data file.
    .PARAMETER TestSamAccountName
        Optional single-user sAMAccountName override for targeted testing.
    .PARAMETER TestRecipientAddress
        Optional email recipient override redirecting all outbound messages to a test mailbox.
    .PARAMETER Force
        Overrides the Schedule.MaxDomainPercentage anomaly circuit breaker when a large batch is intentional.
    .PARAMETER ReferenceUtc
        Optional UTC reference timestamp (used for deterministic milestone verification).
    .PARAMETER GraphClientCertificate
        Optional in-memory X509Certificate2 override for Microsoft Graph client assertion signing.
    .PARAMETER SmimeSigningCertificate
        Optional in-memory X509Certificate2 override for S/MIME PKCS#7 message signing.
    .PARAMETER HttpClient
        Optional reusable System.Net.Http.HttpClient instance for Graph/OAuth HTTP calls.
    .PARAMETER MutexName
        Named OS mutex identifier (default: 'ADPEN_ExecutionLock').
    .EXAMPLE
        Invoke-ADPasswordExpiryNotifier -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' -WhatIf
        Performs a read-only dry run without opening mail connections or modifying ledger.json.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
    [OutputType('ADPEN.RunSummary')]
    param(
        [Parameter()]
        [string]$ConfigPath,

        [Parameter()]
        [string]$TestSamAccountName = '',

        [Parameter()]
        [string]$TestRecipientAddress = '',

        [Parameter()]
        [switch]$Force,

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow,

        [Parameter()]
        [AllowNull()]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$GraphClientCertificate = $null,

        [Parameter()]
        [AllowNull()]
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$SmimeSigningCertificate = $null,

        [Parameter()]
        [AllowNull()]
        [System.Net.Http.HttpClient]$HttpClient = $null,

        [Parameter()]
        [string]$MutexName = 'ADPEN_ExecutionLock'
    )

    $utcNow = $ReferenceUtc.ToUniversalTime()
    $todayUtcDate = $utcNow.ToString('yyyy-MM-dd')

    $executionLock = Lock-ADPENExecution -MutexName $MutexName
    try {
        $config = Import-ADPENConfig -ConfigPath $ConfigPath

        # Validate & read templates and optional logo into memory once.
        $tplDir = [string]$config.Templates.TemplateDirectory
        Assert-SafeAssetPath -LiteralPath $tplDir -ExpectedType 'Container'

        $notificationTemplatePath = Join-Path -Path $tplDir -ChildPath 'notification.html'
        Assert-SafeAssetPath -LiteralPath $notificationTemplatePath -ExpectedType 'Leaf'
        $notificationHtmlTemplate = [System.IO.File]::ReadAllText($notificationTemplatePath, [System.Text.Encoding]::UTF8)

        $summaryHtmlTemplate = ''
        if ([bool]$config.Telemetry.SendSummaryEmail) {
            $summaryTemplatePath = Join-Path -Path $tplDir -ChildPath 'summary-report.html'
            Assert-SafeAssetPath -LiteralPath $summaryTemplatePath -ExpectedType 'Leaf'
            $summaryHtmlTemplate = [System.IO.File]::ReadAllText($summaryTemplatePath, [System.Text.Encoding]::UTF8)
        }

        [byte[]]$logoBytes = $null
        $logoPath = Join-Path -Path $tplDir -ChildPath 'logo.png'
        if (Test-Path -LiteralPath $logoPath) {
            Assert-SafeAssetPath -LiteralPath $logoPath -ExpectedType 'Leaf'
            $logoBytes = [System.IO.File]::ReadAllBytes($logoPath)
        }

        $testMode = [bool]$config.Testing.TestMode
        $hasCliRecipient = -not [string]::IsNullOrWhiteSpace($TestRecipientAddress)
        if ($hasCliRecipient) {
            $null = [System.Net.Mail.MailAddress]::new((ConvertTo-SafeHeaderText -Value $TestRecipientAddress))
        }

        $effectiveFilterSam = if (-not [string]::IsNullOrWhiteSpace($TestSamAccountName)) {
            $TestSamAccountName.Trim()
        } elseif ($testMode -and -not [string]::IsNullOrWhiteSpace([string]$config.Testing.TestSamAccountName)) {
            ([string]$config.Testing.TestSamAccountName).Trim()
        } else {
            ''
        }

        $effectiveFilterDisplayName = ''
        if ([string]::IsNullOrEmpty($effectiveFilterSam) -and $testMode) {
            $effectiveFilterDisplayName = ([string]$config.Testing.TestDisplayName).Trim()
            if ([string]::IsNullOrWhiteSpace($effectiveFilterDisplayName)) {
                throw 'When Testing.TestMode is $true, either TestSamAccountName or TestDisplayName must be specified.'
            }
        }

        $isSingleUserTestScope = (-not [string]::IsNullOrEmpty($effectiveFilterSam)) -or (-not [string]::IsNullOrEmpty($effectiveFilterDisplayName))

        $upperWindowDays = if ([string]$config.Schedule.Mode -eq 'Milestones') {
            if (@($config.Schedule.NotificationDays).Count -gt 0) {
                # Add +0.9999999 so e.g. 14.8 days (Floor == 14) is captured cleanly within the 14-day milestone bucket.
                [double](($config.Schedule.NotificationDays | Measure-Object -Maximum).Maximum) + 0.9999999
            } else {
                1.0
            }
        } else {
            [double]$config.Schedule.DailyWindowStartDays
        }

        $targetDomains = Get-ADPENResolvedDomain `
            -Scope ([string]$config.Directory.Scope) `
            -Domains $config.Directory.Domains

        $discovery = Invoke-ADPENDiscovery `
            -TargetDomains $targetDomains `
            -SearchBase ([string]$config.Directory.SearchBase) `
            -UpperWindowDays $upperWindowDays `
            -MaxExpiredDays ([int]$config.Schedule.MaxExpiredDaysToNotify) `
            -ExemptSamAccountNames $config.Directory.ExemptSamAccountNames `
            -FilterSamAccountName $effectiveFilterSam `
            -FilterDisplayName $effectiveFilterDisplayName `
            -ReferenceUtc $utcNow `
            -MilestoneDays $config.Schedule.NotificationDays `
            -NotifyOnExpiryDay ([bool]$config.Schedule.NotifyOnExpiryDay)

        $ledgerPath = [string]$config.Schedule.StateLedgerPath
        $ledger = Get-ADPENLedger -LedgerPath $ledgerPath

        $toNotify = [System.Collections.Generic.List[pscustomobject]]::new()
        $skippedByLedger = 0

        foreach ($user in @($discovery.ExpiringUsers)) {
            if ([string]$config.Schedule.Mode -eq 'Milestones' -and $null -eq $user.MilestoneBucket) {
                continue
            }

            $ledgerKey = Get-ADPENLedgerKey -ObjectGuid $user.ObjectGUID -PwdLastSetFileTime $user.PwdLastSetFileTime
            if ($ledger.Entries.ContainsKey($ledgerKey)) {
                $existing = $ledger.Entries[$ledgerKey]
                if ([string]$existing.LastNotifiedUtcDate -eq $todayUtcDate) {
                    $skippedByLedger++
                    continue
                }

                if ([string]$config.Schedule.Mode -eq 'Milestones' -and
                    @($existing.NotifiedBuckets) -contains [int]$user.MilestoneBucket) {
                    $skippedByLedger++
                    continue
                }
            }

            $toNotify.Add($user)
        }

        # Enforce safety circuit breakers BEFORE opening any transport connection or mutating state.
        $maxCount = [int]$config.Schedule.MaxNotificationsPerRun
        if ($toNotify.Count -gt $maxCount) {
            $msg = "Safety circuit breaker tripped: $($toNotify.Count) notifications queued, exceeding Schedule.MaxNotificationsPerRun ($maxCount). Verify AD password policy or raise MaxNotificationsPerRun."
            throw $msg
        }

        $totalEvaluated = [int]$discovery.TotalEvaluatedUsers
        $maxPct = [double]$config.Schedule.MaxDomainPercentage
        if (-not $isSingleUserTestScope -and -not $Force -and $totalEvaluated -ge 20 -and $toNotify.Count -gt 0) {
            $actualPct = (100.0 * [double]$toNotify.Count) / [double]$totalEvaluated
            if ($actualPct -gt $maxPct) {
                $roundedPct = [math]::Round($actualPct, 2)
                throw "Anomaly circuit breaker tripped: $($toNotify.Count) of $totalEvaluated evaluated accounts ($roundedPct%) matched for notification, exceeding Schedule.MaxDomainPercentage ($maxPct%). Pass -Force if this volume is expected."
            }
        }

        $provider = [string]$config.Transport.Provider
        $fromAddress = [string]$config.Transport.FromAddress
        $fromDisplayName = [string]$config.Transport.FromDisplayName

        $smimeCert = $SmimeSigningCertificate
        $ownsSharedHttp = ($null -eq $HttpClient)
        $sharedHttp = $null
        $smtpLegacyClient = $null
        $tokenCache = @{}

        $sentCount = 0
        $wouldSendCount = 0
        $ledgerMutated = $false
        $summaryEmailSent = $false
        $deliveryErrors = [System.Collections.Generic.List[string]]::new()
        $expiredSummaryRows = [System.Collections.Generic.List[pscustomobject]]::new()
        $todaySummaryRows = [System.Collections.Generic.List[pscustomobject]]::new()

        try {
            foreach ($candidate in $toNotify) {
                $recipientAddress = if ($hasCliRecipient) {
                    ConvertTo-SafeHeaderText -Value $TestRecipientAddress
                } elseif ($testMode) {
                    ConvertTo-SafeHeaderText -Value ([string]$config.Testing.TestRecipientAddress)
                } else {
                    [string]$candidate.Mail
                }

                if ($candidate.Status -eq 'Expired') {
                    $expiredSummaryRows.Add([pscustomobject]@{
                        DisplayName     = $candidate.DisplayName
                        SamAccountName  = $candidate.SamAccountName
                        Domain          = $candidate.Domain
                        FormattedExpiry = (Get-Date -Date $candidate.ExpiresUtc.ToLocalTime() -Format 'yyyy-MM-dd HH:mm zzz')
                    })
                } elseif ($candidate.Status -eq 'ExpiringToday') {
                    $todaySummaryRows.Add([pscustomobject]@{
                        DisplayName     = $candidate.DisplayName
                        SamAccountName  = $candidate.SamAccountName
                        Domain          = $candidate.Domain
                        FormattedExpiry = (Get-Date -Date $candidate.ExpiresUtc.ToLocalTime() -Format 'hh:mm:ss tt zzz')
                    })
                }

                $actionLabel = "Send $provider password expiry notification for '$($candidate.SamAccountName)'"
                if (-not $PSCmdlet.ShouldProcess($recipientAddress, $actionLabel)) {
                    $wouldSendCount++
                    continue
                }

                try {
                    if ([bool]$config.Templates.SmimeSign -and $null -eq $smimeCert) {
                        $smimeCert = Get-ADPENCertificate `
                            -Thumbprint ([string]$config.Templates.SmimeCertificateThumbprint) `
                            -StoreLocation ([string]$config.Templates.SmimeCertificateStoreLocation)
                    }

                    $expanded = Expand-ADPENTemplate `
                        -Kind 'UserNotification' `
                        -HtmlTemplate $notificationHtmlTemplate `
                        -Config $config `
                        -Candidate $candidate `
                        -ReferenceUtc $utcNow `
                        -LogoBytes $logoBytes `
                        -SmimeCertificate $smimeCert `
                        -RecipientAddress $recipientAddress `
                        -RecipientDisplayName $candidate.DisplayName

                    if ($provider -eq 'Graph') {
                        if ($null -eq $sharedHttp) {
                            $sharedHttp = if ($null -ne $HttpClient) { $HttpClient } else { [System.Net.Http.HttpClient]::new() }
                        }
                        Send-ADPENGraphMail `
                            -GraphConfig $config.Transport.Graph `
                            -FromAddress $fromAddress `
                            -FromDisplayName $fromDisplayName `
                            -ToAddress $recipientAddress `
                            -ToDisplayName $candidate.DisplayName `
                            -ExpandedMessage $expanded `
                            -LogoBytes $logoBytes `
                            -HttpClient $sharedHttp `
                            -TokenCache $tokenCache `
                            -ClientCertificate $GraphClientCertificate
                    } elseif ($provider -eq 'MailKit') {
                        if ($null -eq $sharedHttp) {
                            $sharedHttp = if ($null -ne $HttpClient) { $HttpClient } else { [System.Net.Http.HttpClient]::new() }
                        }
                        Send-ADPENMailKitMail `
                            -MailKitConfig $config.Transport.MailKit `
                            -FromAddress $fromAddress `
                            -FromDisplayName $fromDisplayName `
                            -ToAddress $recipientAddress `
                            -ToDisplayName $candidate.DisplayName `
                            -ExpandedMessage $expanded `
                            -LogoBytes $logoBytes `
                            -HttpClient $sharedHttp `
                            -TokenCache $tokenCache
                    } else {
                        if ($null -eq $smtpLegacyClient) {
                            $smtpLegacyClient = New-ADPENSmtpLegacyClient -SmtpConfig $config.Transport.SmtpLegacy
                        }
                        Send-ADPENSmtpLegacyMail `
                            -SmtpClient $smtpLegacyClient `
                            -FromAddress $fromAddress `
                            -FromDisplayName $fromDisplayName `
                            -ToAddress $recipientAddress `
                            -ToDisplayName $candidate.DisplayName `
                            -ExpandedMessage $expanded `
                            -LogoBytes $logoBytes
                    }

                    $sentCount++

                    $ledgerKey = Get-ADPENLedgerKey -ObjectGuid $candidate.ObjectGUID -PwdLastSetFileTime $candidate.PwdLastSetFileTime
                    $priorBuckets = if ($ledger.Entries.ContainsKey($ledgerKey)) {
                        @($ledger.Entries[$ledgerKey].NotifiedBuckets)
                    } else {
                        @()
                    }
                    $updatedBuckets = if ($null -ne $candidate.MilestoneBucket) {
                        @(@($priorBuckets) + @([int]$candidate.MilestoneBucket) | Select-Object -Unique)
                    } else {
                        @($priorBuckets)
                    }

                    $ledger.Entries[$ledgerKey] = [ordered]@{
                        ObjectGUID          = [string]$candidate.ObjectGUID
                        SamAccountName      = [string]$candidate.SamAccountName
                        PwdLastSetFileTime  = [int64]$candidate.PwdLastSetFileTime
                        LastNotifiedUtcDate = $todayUtcDate
                        UpdatedUtc          = $utcNow.ToString('o')
                        NotifiedBuckets     = $updatedBuckets
                    }
                    $ledgerMutated = $true

                    Write-ADPENAuditLog `
                        -TelemetryConfig $config.Telemetry `
                        -EventType 'UserNotificationSent' `
                        -EventId 1001 `
                        -Message "Sent password expiry notification to '$($candidate.SamAccountName)' via $provider." `
                        -Data @{
                            Domain          = $candidate.Domain
                            SamAccountName  = $candidate.SamAccountName
                            ObjectGUID      = $candidate.ObjectGUID
                            Status          = $candidate.Status
                            DaysRemaining   = $candidate.DaysRemaining
                            MilestoneBucket = $candidate.MilestoneBucket
                            Provider        = $provider
                        }
                } catch {
                    $err = "Delivery failed for '$($candidate.SamAccountName)' <$recipientAddress>: $($_.Exception.Message)"
                    Write-Warning $err
                    $deliveryErrors.Add($err)
                    Write-ADPENAuditLog `
                        -TelemetryConfig $config.Telemetry `
                        -EventType 'UserNotificationFailed' `
                        -Severity 'Error' `
                        -EventId 1002 `
                        -Message $err `
                        -Data @{
                            Domain         = $candidate.Domain
                            SamAccountName = $candidate.SamAccountName
                            Provider       = $provider
                        }
                }
            }

            if ($ledgerMutated) {
                Save-ADPENLedger `
                    -LedgerPath $ledgerPath `
                    -Ledger $ledger `
                    -RetentionDays ([int]$config.Schedule.LedgerRetentionDays) `
                    -ReferenceUtc $utcNow `
                    -Confirm:$false
            }

            if ([bool]$config.Telemetry.SendSummaryEmail -and ($expiredSummaryRows.Count -gt 0 -or $todaySummaryRows.Count -gt 0)) {
                $summaryRecipientAddr = if ($hasCliRecipient) {
                    ConvertTo-SafeHeaderText -Value $TestRecipientAddress
                } else {
                    [string]$config.Telemetry.SummaryRecipientAddress
                }
                $summaryRecipientName = [string]$config.Telemetry.SummaryRecipientDisplayName

                if ($PSCmdlet.ShouldProcess($summaryRecipientAddr, "Send $provider operational summary report")) {
                    try {
                        if ([bool]$config.Templates.SmimeSign -and $null -eq $smimeCert) {
                            $smimeCert = Get-ADPENCertificate `
                                -Thumbprint ([string]$config.Templates.SmimeCertificateThumbprint) `
                                -StoreLocation ([string]$config.Templates.SmimeCertificateStoreLocation)
                        }

                        $expandedSummary = Expand-ADPENTemplate `
                            -Kind 'SummaryReport' `
                            -HtmlTemplate $summaryHtmlTemplate `
                            -Config $config `
                            -ExpiredEntries $expiredSummaryRows.ToArray() `
                            -ExpiringTodayEntries $todaySummaryRows.ToArray() `
                            -TotalSentCount $sentCount `
                            -ReferenceUtc $utcNow `
                            -LogoBytes $logoBytes `
                            -SmimeCertificate $smimeCert `
                            -RecipientAddress $summaryRecipientAddr `
                            -RecipientDisplayName $summaryRecipientName

                        if ($provider -eq 'Graph') {
                            if ($null -eq $sharedHttp) {
                                $sharedHttp = if ($null -ne $HttpClient) { $HttpClient } else { [System.Net.Http.HttpClient]::new() }
                            }
                            Send-ADPENGraphMail `
                                -GraphConfig $config.Transport.Graph `
                                -FromAddress $fromAddress `
                                -FromDisplayName $fromDisplayName `
                                -ToAddress $summaryRecipientAddr `
                                -ToDisplayName $summaryRecipientName `
                                -ExpandedMessage $expandedSummary `
                                -LogoBytes $logoBytes `
                                -HttpClient $sharedHttp `
                                -TokenCache $tokenCache `
                                -ClientCertificate $GraphClientCertificate
                        } elseif ($provider -eq 'MailKit') {
                            if ($null -eq $sharedHttp) {
                                $sharedHttp = if ($null -ne $HttpClient) { $HttpClient } else { [System.Net.Http.HttpClient]::new() }
                            }
                            Send-ADPENMailKitMail `
                                -MailKitConfig $config.Transport.MailKit `
                                -FromAddress $fromAddress `
                                -FromDisplayName $fromDisplayName `
                                -ToAddress $summaryRecipientAddr `
                                -ToDisplayName $summaryRecipientName `
                                -ExpandedMessage $expandedSummary `
                                -LogoBytes $logoBytes `
                                -HttpClient $sharedHttp `
                                -TokenCache $tokenCache
                        } else {
                            if ($null -eq $smtpLegacyClient) {
                                $smtpLegacyClient = New-ADPENSmtpLegacyClient -SmtpConfig $config.Transport.SmtpLegacy
                            }
                            Send-ADPENSmtpLegacyMail `
                                -SmtpClient $smtpLegacyClient `
                                -FromAddress $fromAddress `
                                -FromDisplayName $fromDisplayName `
                                -ToAddress $summaryRecipientAddr `
                                -ToDisplayName $summaryRecipientName `
                                -ExpandedMessage $expandedSummary `
                                -LogoBytes $logoBytes
                        }

                        $summaryEmailSent = $true
                    } catch {
                        $sumErr = "Failed to send operational summary email to <$summaryRecipientAddr>: $($_.Exception.Message)"
                        Write-Warning $sumErr
                        $deliveryErrors.Add($sumErr)
                    }
                }
            }
        } finally {
            if ($null -ne $smtpLegacyClient) {
                $smtpLegacyClient.Dispose()
            }
            if ($ownsSharedHttp -and $null -ne $sharedHttp) {
                $sharedHttp.Dispose()
            }
        }

        $isDryRun = ($wouldSendCount -gt 0 -and $sentCount -eq 0) -or [bool]$WhatIfPreference
        Write-ADPENAuditLog `
            -TelemetryConfig $config.Telemetry `
            -EventType 'RunCompleted' `
            -EventId 1000 `
            -SkipPersistence:$isDryRun `
            -Message "ADPEN run completed (Evaluated=$totalEvaluated, Queued=$($toNotify.Count), Sent=$sentCount, SkippedByLedger=$skippedByLedger, Errors=$($deliveryErrors.Count))." `
            -Data @{
                DomainsQueried       = $discovery.DomainsQueried
                TotalEvaluated       = $totalEvaluated
                SkippedByLedgerCount = $skippedByLedger
                NotificationsQueued  = $toNotify.Count
                NotificationsSent    = $sentCount
                DeliveryFailureCount = $deliveryErrors.Count
                Provider             = $provider
            }

        if ($deliveryErrors.Count -gt 0) {
            throw "ADPEN completed with $($deliveryErrors.Count) delivery error(s): $($deliveryErrors -join '; ')"
        }

        return [pscustomobject]@{
            PSTypeName           = 'ADPEN.RunSummary'
            RunTimestampUtc      = $utcNow
            Provider             = $provider
            DomainsQueried       = $discovery.DomainsQueried
            TotalEvaluated       = $totalEvaluated
            MatchingWindowCount  = @($discovery.ExpiringUsers).Count
            SkippedByLedgerCount = $skippedByLedger
            NotificationsQueued  = $toNotify.Count
            NotificationsSent    = $sentCount
            DeliveryFailureCount = $deliveryErrors.Count
            SummaryEmailSent     = $summaryEmailSent
            DryRun               = $isDryRun
        }
    } finally {
        $executionLock.Dispose()
    }
}
