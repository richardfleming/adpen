#Requires -Version 5.1

BeforeAll {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $script:TestsRoot = $PSScriptRoot
    $script:RepoRoot = Split-Path -Path $script:TestsRoot -Parent
    $script:ManifestPath = Join-Path -Path (Join-Path -Path (Join-Path -Path $script:RepoRoot -ChildPath 'src') -ChildPath 'ADPEN') -ChildPath 'ADPEN.psd1'

    Import-Module -Name $script:ManifestPath -Force -ErrorAction Stop

    # C# 5.0-compatible loopback HTTP & SMTP test servers (compiles cleanly on both Windows PS 5.1 csc.exe and PS 7+ Roslyn)
    if ($null -eq ('AdpenTestLoopbackHttpServer' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

public sealed class AdpenHttpCapturedRequest
{
    public string Method { get; set; }
    public string Path { get; set; }
    public Dictionary<string, string> Headers { get; set; }
    public string Body { get; set; }
}

public sealed class AdpenHttpQueuedResponse
{
    public int StatusCode { get; set; }
    public string ReasonPhrase { get; set; }
    public string ContentType { get; set; }
    public string RetryAfterHeader { get; set; }
    public byte[] BodyBytes { get; set; }
}

public sealed class AdpenTestLoopbackHttpServer : IDisposable
{
    private readonly TcpListener _listener;
    private readonly CancellationTokenSource _cts = new CancellationTokenSource();
    private readonly Task _acceptTask;

    public int Port { get; private set; }
    public ConcurrentQueue<AdpenHttpCapturedRequest> Requests { get; private set; }
    public ConcurrentQueue<AdpenHttpQueuedResponse> ResponseQueue { get; private set; }

    public AdpenTestLoopbackHttpServer()
    {
        Requests = new ConcurrentQueue<AdpenHttpCapturedRequest>();
        ResponseQueue = new ConcurrentQueue<AdpenHttpQueuedResponse>();
        _listener = new TcpListener(IPAddress.Loopback, 0);
        _listener.Start();
        Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
        _acceptTask = Task.Run((Func<Task>)AcceptLoopAsync);
    }

    public void EnqueueJsonResponse(int statusCode, string jsonBody, string retryAfter)
    {
        var resp = new AdpenHttpQueuedResponse();
        resp.StatusCode = statusCode;
        resp.ReasonPhrase = statusCode == 429 ? "Too Many Requests" : (statusCode == 202 ? "Accepted" : "OK");
        resp.ContentType = "application/json";
        resp.RetryAfterHeader = retryAfter;
        resp.BodyBytes = Encoding.UTF8.GetBytes(jsonBody ?? "");
        ResponseQueue.Enqueue(resp);
    }

    public void EnqueueBinaryResponse(int statusCode, byte[] bytes)
    {
        var resp = new AdpenHttpQueuedResponse();
        resp.StatusCode = statusCode;
        resp.ReasonPhrase = "OK";
        resp.ContentType = "application/octet-stream";
        resp.BodyBytes = bytes ?? new byte[0];
        ResponseQueue.Enqueue(resp);
    }

    private async Task AcceptLoopAsync()
    {
        while (!_cts.IsCancellationRequested)
        {
            TcpClient client = null;
            try
            {
                client = await _listener.AcceptTcpClientAsync().ConfigureAwait(false);
                var capturedClient = client;
                Task _ = Task.Run(() => HandleClientAsync(capturedClient));
            }
            catch
            {
                if (client != null) client.Dispose();
                if (_cts.IsCancellationRequested) break;
            }
        }
    }

    private async Task HandleClientAsync(TcpClient client)
    {
        using (client)
        using (var stream = client.GetStream())
        {
            try
            {
                var headerBytes = new List<byte>();
                var single = new byte[1];
                while (true)
                {
                    int read = await stream.ReadAsync(single, 0, 1).ConfigureAwait(false);
                    if (read == 0) return;
                    headerBytes.Add(single[0]);
                    int cnt = headerBytes.Count;
                    if (cnt >= 4 &&
                        headerBytes[cnt - 4] == 13 &&
                        headerBytes[cnt - 3] == 10 &&
                        headerBytes[cnt - 2] == 13 &&
                        headerBytes[cnt - 1] == 10)
                    {
                        break;
                    }
                }

                string rawHeaders = Encoding.ASCII.GetString(headerBytes.ToArray());
                string[] lines = rawHeaders.Split(new string[] { "\r\n" }, StringSplitOptions.None);
                string[] reqLine = lines[0].Split(' ');
                string method = reqLine.Length > 0 ? reqLine[0] : "GET";
                string path = reqLine.Length > 1 ? reqLine[1] : "/";

                var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 1; i < lines.Length; i++)
                {
                    if (string.IsNullOrEmpty(lines[i])) continue;
                    int colon = lines[i].IndexOf(':');
                    if (colon > 0)
                    {
                        headers[lines[i].Substring(0, colon).Trim()] = lines[i].Substring(colon + 1).Trim();
                    }
                }

                int contentLength = 0;
                string clValue;
                if (headers.TryGetValue("Content-Length", out clValue))
                {
                    int.TryParse(clValue, out contentLength);
                }

                byte[] bodyBuf = new byte[contentLength];
                int offset = 0;
                while (offset < contentLength)
                {
                    int r = await stream.ReadAsync(bodyBuf, offset, contentLength - offset).ConfigureAwait(false);
                    if (r == 0) break;
                    offset += r;
                }

                var captured = new AdpenHttpCapturedRequest();
                captured.Method = method;
                captured.Path = path;
                captured.Headers = headers;
                captured.Body = Encoding.UTF8.GetString(bodyBuf, 0, offset);
                Requests.Enqueue(captured);

                AdpenHttpQueuedResponse nextResp;
                if (!ResponseQueue.TryDequeue(out nextResp))
                {
                    nextResp = new AdpenHttpQueuedResponse();
                    nextResp.StatusCode = 202;
                    nextResp.ReasonPhrase = "Accepted";
                    nextResp.ContentType = "text/plain";
                    nextResp.BodyBytes = new byte[0];
                }

                var respHeaderSb = new StringBuilder();
                respHeaderSb.AppendFormat("HTTP/1.1 {0} {1}\r\n", nextResp.StatusCode, nextResp.ReasonPhrase);
                respHeaderSb.AppendFormat("Content-Type: {0}\r\n", nextResp.ContentType);
                respHeaderSb.AppendFormat("Content-Length: {0}\r\n", nextResp.BodyBytes.Length);
                if (!string.IsNullOrEmpty(nextResp.RetryAfterHeader))
                {
                    respHeaderSb.AppendFormat("Retry-After: {0}\r\n", nextResp.RetryAfterHeader);
                }
                respHeaderSb.Append("Connection: close\r\n\r\n");

                byte[] outHdr = Encoding.ASCII.GetBytes(respHeaderSb.ToString());
                await stream.WriteAsync(outHdr, 0, outHdr.Length).ConfigureAwait(false);
                if (nextResp.BodyBytes.Length > 0)
                {
                    await stream.WriteAsync(nextResp.BodyBytes, 0, nextResp.BodyBytes.Length).ConfigureAwait(false);
                }
                await stream.FlushAsync().ConfigureAwait(false);
            }
            catch
            {
            }
        }
    }

    public void Dispose()
    {
        _cts.Cancel();
        _listener.Stop();
        try { _acceptTask.Wait(1000); } catch { }
        _cts.Dispose();
    }
}

public sealed class AdpenTestLoopbackSmtpSink : IDisposable
{
    private readonly TcpListener _listener;
    private readonly CancellationTokenSource _cts = new CancellationTokenSource();
    private readonly Task _acceptLoop;
    private int _connectionCount;

    public int Port { get; private set; }
    public int ConnectionCount { get { return Volatile.Read(ref _connectionCount); } }
    public ConcurrentQueue<string> Messages { get; private set; }

    public AdpenTestLoopbackSmtpSink()
    {
        Messages = new ConcurrentQueue<string>();
        _listener = new TcpListener(IPAddress.Loopback, 0);
        _listener.Start();
        Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
        _acceptLoop = Task.Run((Func<Task>)AcceptLoopAsync);
    }

    private async Task AcceptLoopAsync()
    {
        while (!_cts.IsCancellationRequested)
        {
            TcpClient client = null;
            try
            {
                client = await _listener.AcceptTcpClientAsync().ConfigureAwait(false);
                Interlocked.Increment(ref _connectionCount);
                var c = client;
                Task _ = Task.Run(() => HandleClientAsync(c));
            }
            catch
            {
                if (client != null) client.Dispose();
                if (_cts.IsCancellationRequested) break;
            }
        }
    }

    private async Task HandleClientAsync(TcpClient client)
    {
        using (client)
        using (var stream = client.GetStream())
        using (var reader = new StreamReader(stream, Encoding.ASCII, false, 1024, true))
        using (var writer = new StreamWriter(stream, Encoding.ASCII, 1024, true))
        {
            writer.NewLine = "\r\n";
            writer.AutoFlush = true;
            try
            {
                await writer.WriteLineAsync("220 localhost ESMTP AdpenV2Sink").ConfigureAwait(false);
                bool inData = false;
                var sb = new StringBuilder();
                string line;
                while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null)
                {
                    if (inData)
                    {
                        if (line == ".")
                        {
                            inData = false;
                            Messages.Enqueue(sb.ToString());
                            sb.Clear();
                            await writer.WriteLineAsync("250 2.0.0 OK").ConfigureAwait(false);
                        }
                        else
                        {
                            if (line.StartsWith("..", StringComparison.Ordinal))
                                line = line.Substring(1);
                            sb.AppendLine(line);
                        }
                        continue;
                    }

                    if (line.StartsWith("EHLO", StringComparison.OrdinalIgnoreCase) ||
                        line.StartsWith("HELO", StringComparison.OrdinalIgnoreCase))
                    {
                        await writer.WriteLineAsync("250-localhost").ConfigureAwait(false);
                        await writer.WriteLineAsync("250 8BITMIME").ConfigureAwait(false);
                    }
                    else if (line.StartsWith("DATA", StringComparison.OrdinalIgnoreCase))
                    {
                        inData = true;
                        await writer.WriteLineAsync("354 End data with <CR><LF>.<CR><LF>").ConfigureAwait(false);
                    }
                    else if (line.StartsWith("QUIT", StringComparison.OrdinalIgnoreCase))
                    {
                        await writer.WriteLineAsync("221 2.0.0 Bye").ConfigureAwait(false);
                        break;
                    }
                    else
                    {
                        await writer.WriteLineAsync("250 2.1.0 OK").ConfigureAwait(false);
                    }
                }
            }
            catch
            {
            }
        }
    }

    public void Dispose()
    {
        _cts.Cancel();
        _listener.Stop();
        try { _acceptLoop.Wait(1000); } catch { }
        _cts.Dispose();
    }
}
'@
    }

    function script:New-IntegrationTestCertificate {
        Add-Type -AssemblyName System.Core -ErrorAction SilentlyContinue
        $rsa = $null
        try {
            if ([System.Environment]::OSVersion.Platform -eq 'Win32NT' -and $PSVersionTable.PSEdition -eq 'Desktop') {
                $rsa = [System.Security.Cryptography.RSACng]::new(2048)
            } else {
                $rsa = [System.Security.Cryptography.RSA]::Create(2048)
            }
            $req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
                'CN=ADPEN Integration Cert, O=Example Corp',
                $rsa,
                [System.Security.Cryptography.HashAlgorithmName]::SHA256,
                [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
            )
            $ephemeral = $req.CreateSelfSigned(
                [datetimeoffset]::UtcNow.AddMinutes(-5),
                [datetimeoffset]::UtcNow.AddDays(2)
            )
            try {
                $pfx = $ephemeral.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, 'adpen-int')
                return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
                    $pfx,
                    'adpen-int',
                    [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
                )
            } finally {
                $ephemeral.Dispose()
            }
        } finally {
            if ($null -ne $rsa) {
                $rsa.Dispose()
            }
        }
    }
}

Describe 'Microsoft Graph Transport, OAuth2 JWT Token Flow, HTTP 429 Retry-After & Atomic Milestone Ledger' {
    BeforeAll {
        $script:GraphCert = New-IntegrationTestCertificate
    }

    AfterAll {
        if ($null -ne $script:GraphCert) {
            $script:GraphCert.Dispose()
        }
    }

    It 'acquires an OAuth2 token via RS256 JWT, recovers from HTTP 429 Retry-After, deduplicates milestones in ledger.json, and resets on pwdLastSet change' {
        $httpServer = [AdpenTestLoopbackHttpServer]::new()
        try {
            $ledgerPath = Join-Path -Path $TestDrive -ChildPath 'state/ledger.json'
            $auditPath = Join-Path -Path $TestDrive -ChildPath 'logs/audit.jsonl'
            $cfgPath = Join-Path -Path $TestDrive -ChildPath 'config-graph.psd1'

            $cfgContent = @"
@{
    Directory = @{
        Scope = 'Explicit'
        Domains = @('corp.example.com')
    }
    Schedule = @{
        Mode                   = 'Milestones'
        NotificationDays       = @(14, 7, 3, 1)
        NotifyOnExpiryDay      = `$true
        MaxExpiredDaysToNotify = 0
        MaxNotificationsPerRun = 50
        MaxDomainPercentage    = 15.0
        StateLedgerPath        = '$($ledgerPath.Replace("'", "''"))'
        LedgerRetentionDays    = 90
    }
    Transport = @{
        Provider        = 'Graph'
        FromAddress     = 'noreply-adpen@example.com'
        FromDisplayName = 'ADPEN Bot'
        Graph           = @{
            TenantId      = '11111111-2222-3333-4444-555555555555'
            ClientId      = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'
            AuthorityHost = 'http://127.0.0.1:$($httpServer.Port)'
            GraphEndpoint = 'http://127.0.0.1:$($httpServer.Port)'
        }
    }
    Templates = @{
        RemediationMode = 'LinkFreeInstructions'
    }
    Telemetry = @{
        EnableEventLog   = `$false
        JsonlAuditPath   = '$($auditPath.Replace("'", "''"))'
        SendSummaryEmail = `$false
    }
    Testing = @{
        TestMode = `$false
    }
}
"@
            Set-Content -LiteralPath $cfgPath -Value $cfgContent -Encoding Ascii

            $day0Utc = [datetime]::new(2026, 12, 1, 12, 0, 0, [System.DateTimeKind]::Utc)
            $userGuid = '8b512233-4455-6677-8899-aabbccddeeff'
            $pwdLastSet1 = $day0Utc.AddDays(-76).ToFileTimeUtc()
            $expiry1 = $day0Utc.AddDays(14).AddHours(4).ToFileTimeUtc() # 14.16 days -> bucket 14

            $script:CurrentMockUsers = @(
                [pscustomobject]@{
                    ObjectGUID                            = $userGuid
                    SamAccountName                        = 'jexample'
                    UserPrincipalName                     = 'jexample@corp.example.com'
                    DisplayName                           = 'John Example'
                    mail                                  = 'jexample@example.com'
                    PasswordNeverExpires                  = $false
                    pwdLastSet                            = $pwdLastSet1
                    'msDS-UserPasswordExpiryTimeComputed' = $expiry1
                }
            )

            Mock -ModuleName ADPEN Get-ADUserExpiryRaw {
                return $script:CurrentMockUsers
            }

            # 1. Verify -WhatIf makes ZERO HTTP calls and creates NO ledger.json
            $drySummary = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -ReferenceUtc $day0Utc `
                -GraphClientCertificate $script:GraphCert `
                -MutexName "ADPEN_GraphInt_$([guid]::NewGuid().ToString('N'))" `
                -WhatIf

            $drySummary.DryRun | Should -BeTrue
            $drySummary.NotificationsSent | Should -Be 0
            $httpServer.Requests.Count | Should -Be 0
            (Test-Path -LiteralPath $ledgerPath) | Should -BeFalse

            # 2. Live Run #1 at Day 14: Queue OAuth token (200), then HTTP 429 (Retry-After: 1), then HTTP 202 Accepted!
            $httpServer.EnqueueJsonResponse(200, '{"access_token":"mock-graph-token-1","expires_in":3600}', $null)
            $httpServer.EnqueueJsonResponse(429, '{"error":{"code":"TooManyRequests"}}', '1')
            $httpServer.EnqueueJsonResponse(202, '', $null)

            $run1 = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -ReferenceUtc $day0Utc `
                -GraphClientCertificate $script:GraphCert `
                -MutexName "ADPEN_GraphInt_$([guid]::NewGuid().ToString('N'))" `
                -Confirm:$false

            $run1.NotificationsSent | Should -Be 1
            $httpServer.Requests.Count | Should -Be 3 # 1 token + 1 throttled 429 + 1 succeeded 202
            (Test-Path -LiteralPath $ledgerPath) | Should -BeTrue
            (Test-Path -LiteralPath $auditPath) | Should -BeTrue

            # Verify UTF-8 no-BOM on ledger.json
            [byte[]]$ledgerRawBytes = [System.IO.File]::ReadAllBytes($ledgerPath)
            ($ledgerRawBytes[0] -eq 0xEF -and $ledgerRawBytes[1] -eq 0xBB -and $ledgerRawBytes[2] -eq 0xBF) | Should -BeFalse

            # 3. Run #2 on SAME day -> skipped by ledger (0 new HTTP requests!)
            $beforeReqCount = $httpServer.Requests.Count
            $run2 = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -ReferenceUtc $day0Utc.AddHours(4) `
                -GraphClientCertificate $script:GraphCert `
                -MutexName "ADPEN_GraphInt_$([guid]::NewGuid().ToString('N'))" `
                -Confirm:$false
            $run2.NotificationsSent | Should -Be 0
            $run2.SkippedByLedgerCount | Should -Be 1
            $httpServer.Requests.Count | Should -Be $beforeReqCount

            # 4. Run #3 at Day 12 (2 days later, still in bucket 14) -> skipped because bucket 14 already notified!
            $run3 = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -ReferenceUtc $day0Utc.AddDays(2) `
                -GraphClientCertificate $script:GraphCert `
                -MutexName "ADPEN_GraphInt_$([guid]::NewGuid().ToString('N'))" `
                -Confirm:$false
            $run3.NotificationsSent | Should -Be 0
            $run3.SkippedByLedgerCount | Should -Be 1

            # 5. Run #4 at Day 7 (7 days later -> enters bucket 7) -> sends 7-day milestone reminder!
            $httpServer.EnqueueJsonResponse(200, '{"access_token":"mock-graph-token-2","expires_in":3600}', $null)
            $httpServer.EnqueueJsonResponse(202, '', $null)

            $run4 = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -ReferenceUtc $day0Utc.AddDays(7) `
                -GraphClientCertificate $script:GraphCert `
                -MutexName "ADPEN_GraphInt_$([guid]::NewGuid().ToString('N'))" `
                -Confirm:$false
            $run4.NotificationsSent | Should -Be 1

            # 6. User changes password (pwdLastSet increments!) and later re-enters bucket 14 -> automatically resets state!
            $pwdLastSet2 = $day0Utc.AddDays(8).ToFileTimeUtc()
            $newCycleRef = $day0Utc.AddDays(84)
            $expiry2 = $newCycleRef.AddDays(14).AddHours(2).ToFileTimeUtc()
            $script:CurrentMockUsers[0].pwdLastSet = $pwdLastSet2
            $script:CurrentMockUsers[0].'msDS-UserPasswordExpiryTimeComputed' = $expiry2

            $httpServer.EnqueueJsonResponse(200, '{"access_token":"mock-graph-token-3","expires_in":3600}', $null)
            $httpServer.EnqueueJsonResponse(202, '', $null)

            $run5 = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -ReferenceUtc $newCycleRef `
                -GraphClientCertificate $script:GraphCert `
                -MutexName "ADPEN_GraphInt_$([guid]::NewGuid().ToString('N'))" `
                -Confirm:$false
            $run5.NotificationsSent | Should -Be 1
        } finally {
            $httpServer.Dispose()
        }
    }
}

Describe 'Loopback SmtpLegacy Delivery (Multipart + S/MIME), Circuit Breakers & Install-ADPENMailKit Verification' {
    BeforeAll {
        $script:SmimeCert = New-IntegrationTestCertificate
    }

    AfterAll {
        if ($null -ne $script:SmimeCert) {
            $script:SmimeCert.Dispose()
        }
    }

    It 'delivers pooled SmtpLegacy emails + optional Summary Report and trips MaxDomainPercentage (>15%) circuit breaker unless -Force is passed' {
        $smtpSink = [AdpenTestLoopbackSmtpSink]::new()
        try {
            $ledgerPath = Join-Path -Path $TestDrive -ChildPath 'smtp-state/ledger.json'
            $cfgPath = Join-Path -Path $TestDrive -ChildPath 'config-smtp.psd1'

            $cfgContent = @"
@{
    Directory = @{
        Scope   = 'Explicit'
        Domains = @('corp.example.com')
    }
    Schedule = @{
        Mode                   = 'Milestones'
        NotificationDays       = @(14, 7, 3, 1)
        NotifyOnExpiryDay      = `$true
        MaxExpiredDaysToNotify = 0
        MaxNotificationsPerRun = 250
        MaxDomainPercentage    = 15.0
        StateLedgerPath        = '$($ledgerPath.Replace("'", "''"))'
    }
    Transport = @{
        Provider        = 'SmtpLegacy'
        FromAddress     = 'noreply-adpen@example.com'
        FromDisplayName = 'ADPEN Bot'
        SmtpLegacy      = @{
            Host      = '127.0.0.1'
            Port      = $($smtpSink.Port)
            EnableSsl = `$false
        }
    }
    Templates = @{
        RemediationMode          = 'SmimeCheckPlaceholder'
        SmimeSign                = `$true
        SmimeCertificateThumbprint = '$($script:SmimeCert.Thumbprint)'
    }
    Telemetry = @{
        EnableEventLog          = `$false
        SendSummaryEmail        = `$true
        SummaryRecipientAddress = 'helpdesk@example.com'
    }
    Testing = @{
        TestMode = `$false
    }
}
"@
            $cfgContent = $cfgContent.Replace('SmimeCheckPlaceholder', 'EntraPasswordWriteback')
            Set-Content -LiteralPath $cfgPath -Value $cfgContent -Encoding Ascii

            $nowUtc = [datetime]::UtcNow
            # Build 25 domain users where 5 are expiring today (5/25 = 20% > 15% MaxDomainPercentage!)
            $script:TwentyFiveUsers = @(
                for ($i = 1; $i -le 25; $i++) {
                    $daysOut = if ($i -le 5) { 0.4 } else { 60.0 }
                    [pscustomobject]@{
                        ObjectGUID                            = [guid]::NewGuid().ToString()
                        SamAccountName                        = "user$i"
                        UserPrincipalName                     = "user$i@corp.example.com"
                        DisplayName                           = "User $i"
                        mail                                  = "user$i@example.com"
                        PasswordNeverExpires                  = $false
                        pwdLastSet                            = $nowUtc.AddDays(-70).ToFileTimeUtc()
                        'msDS-UserPasswordExpiryTimeComputed' = $nowUtc.AddDays($daysOut).ToFileTimeUtc()
                    }
                }
            )

            Mock -ModuleName ADPEN Get-ADUserExpiryRaw {
                return $script:TwentyFiveUsers
            }

            # Without -Force: must trip Anomaly circuit breaker and send ZERO emails!
            {
                Invoke-ADPasswordExpiryNotifier `
                    -ConfigPath $cfgPath `
                    -SmimeSigningCertificate $script:SmimeCert `
                    -MutexName "ADPEN_SmtpInt_$([guid]::NewGuid().ToString('N'))" `
                    -Confirm:$false
            } | Should -Throw '*Anomaly circuit breaker tripped*'

            $smtpSink.Messages.Count | Should -Be 0

            # With -Force: sends 5 S/MIME user notifications + 1 S/MIME summary report over 1 pooled TCP connection!
            $forcedSummary = Invoke-ADPasswordExpiryNotifier `
                -ConfigPath $cfgPath `
                -SmimeSigningCertificate $script:SmimeCert `
                -MutexName "ADPEN_SmtpInt_$([guid]::NewGuid().ToString('N'))" `
                -Force `
                -Confirm:$false

            $forcedSummary.NotificationsSent | Should -Be 5
            $forcedSummary.SummaryEmailSent | Should -BeTrue
            $smtpSink.Messages.Count | Should -Be 6
            $smtpSink.ConnectionCount | Should -Be 1

            $firstRaw = $null
            $null = $smtpSink.Messages.TryPeek([ref]$firstRaw)
            $firstRaw | Should -Match 'application/pkcs7-mime'
            $firstRaw | Should -Not -Match '(?m)^Sender:'
        } finally {
            $smtpSink.Dispose()
        }
    }

    It 'verifies SHA-256 package hashes in Install-ADPENMailKit and rejects tampered NuGet archives' {
        $httpFeed = [AdpenTestLoopbackHttpServer]::new()
        try {
            # Build a tiny valid in-memory .nupkg zip containing dummy DLL bytes
            $ms = [System.IO.MemoryStream]::new()
            $zip = [System.IO.Compression.ZipArchive]::new($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
            $e1 = $zip.CreateEntry('lib/net48/DummyPkg.dll')
            $s1 = $e1.Open()
            $dummyBytes = [System.Text.Encoding]::ASCII.GetBytes('MZ-DUMMY-DLL')
            $s1.Write($dummyBytes, 0, $dummyBytes.Length)
            $s1.Dispose()
            $e2 = $zip.CreateEntry('lib/net8.0/DummyPkg.dll')
            $s2 = $e2.Open()
            $s2.Write($dummyBytes, 0, $dummyBytes.Length)
            $s2.Dispose()
            $zip.Dispose()
            [byte[]]$nupkgBytes = $ms.ToArray()
            $ms.Dispose()

            $sha = [System.Security.Cryptography.SHA256]::Create()
            $realHash = [System.BitConverter]::ToString($sha.ComputeHash($nupkgBytes)).Replace('-', '').ToUpperInvariant()
            $sha.Dispose()

            $goodManifest = @(
                [pscustomobject]@{
                    Id        = 'DummyPkg'
                    Version   = '1.0.0'
                    Sha256    = $realHash
                    Net48Path = 'lib/net48/DummyPkg.dll'
                    Net80Path = 'lib/net8.0/DummyPkg.dll'
                }
            )

            $destGood = Join-Path -Path $TestDrive -ChildPath 'lib-good'
            $httpFeed.EnqueueBinaryResponse(200, $nupkgBytes)

            $installRes = Install-ADPENMailKit `
                -DestinationPath $destGood `
                -BaseFeedUri "http://127.0.0.1:$($httpFeed.Port)" `
                -PackageManifest $goodManifest `
                -Confirm:$false

            $installRes.InstalledFiles.Count | Should -Be 2
            (Test-Path -LiteralPath (Join-Path -Path (Join-Path -Path $destGood -ChildPath 'net48') -ChildPath 'DummyPkg.dll')) | Should -BeTrue
            (Test-Path -LiteralPath (Join-Path -Path (Join-Path -Path $destGood -ChildPath 'net8.0') -ChildPath 'DummyPkg.dll')) | Should -BeTrue

            # Tampered hash must throw and write zero DLLs
            $badManifest = @(
                [pscustomobject]@{
                    Id        = 'DummyPkg'
                    Version   = '1.0.0'
                    Sha256    = ('0' * 64)
                    Net48Path = 'lib/net48/DummyPkg.dll'
                    Net80Path = 'lib/net8.0/DummyPkg.dll'
                }
            )
            $destBad = Join-Path -Path $TestDrive -ChildPath 'lib-bad'
            $httpFeed.EnqueueBinaryResponse(200, $nupkgBytes)

            {
                Install-ADPENMailKit `
                    -DestinationPath $destBad `
                    -BaseFeedUri "http://127.0.0.1:$($httpFeed.Port)" `
                    -PackageManifest $badManifest `
                    -Confirm:$false
            } | Should -Throw '*SHA-256 integrity verification failed*'

            (Test-Path -LiteralPath (Join-Path -Path (Join-Path -Path $destBad -ChildPath 'net8.0') -ChildPath 'DummyPkg.dll')) | Should -BeFalse

            # Malformed SHA-256 or path-traversal entry in custom manifest must be rejected before download (V2SEC-03)
            $malformedHashManifest = @(
                [pscustomobject]@{
                    Id        = 'DummyPkg'
                    Version   = '1.0.0'
                    Sha256    = 'not-a-valid-sha256'
                    Net48Path = 'lib/net48/DummyPkg.dll'
                    Net80Path = ''
                }
            )
            {
                Install-ADPENMailKit `
                    -DestinationPath $destBad `
                    -BaseFeedUri "http://127.0.0.1:$($httpFeed.Port)" `
                    -PackageManifest $malformedHashManifest `
                    -Confirm:$false
            } | Should -Throw '*Invalid SHA-256 hash format*'

            $traversalManifest = @(
                [pscustomobject]@{
                    Id        = 'DummyPkg'
                    Version   = '1.0.0'
                    Sha256    = $realHash
                    Net48Path = 'lib/../../evil.exe'
                    Net80Path = ''
                }
            )
            {
                Install-ADPENMailKit `
                    -DestinationPath $destBad `
                    -BaseFeedUri "http://127.0.0.1:$($httpFeed.Port)" `
                    -PackageManifest $traversalManifest `
                    -Confirm:$false
            } | Should -Throw '*Invalid archive entry path*'
        } finally {
            $httpFeed.Dispose()
        }
    }
}
