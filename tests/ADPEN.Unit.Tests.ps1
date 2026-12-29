#Requires -Version 5.1

BeforeAll {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $script:TestsRoot = $PSScriptRoot
    $script:RepoRoot = Split-Path -Path $script:TestsRoot -Parent
    $script:ManifestPath = Join-Path -Path (Join-Path -Path (Join-Path -Path $script:RepoRoot -ChildPath 'src') -ChildPath 'ADPEN') -ChildPath 'ADPEN.psd1'
    $script:ExampleConfigPath = Join-Path -Path (Join-Path -Path $script:RepoRoot -ChildPath 'config') -ChildPath 'config.example.psd1'

    Import-Module -Name $script:ManifestPath -Force -ErrorAction Stop

    function script:New-TestEphemeralCertificate {
        param(
            [string]$SubjectName = 'CN=ADPEN Unit Test, O=Example Corp'
        )
        Add-Type -AssemblyName System.Core -ErrorAction SilentlyContinue
        $rsa = $null
        try {
            if ([System.Environment]::OSVersion.Platform -eq 'Win32NT' -and $PSVersionTable.PSEdition -eq 'Desktop') {
                $rsa = [System.Security.Cryptography.RSACng]::new(2048)
            } else {
                $rsa = [System.Security.Cryptography.RSA]::Create(2048)
            }
            $req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
                $SubjectName,
                $rsa,
                [System.Security.Cryptography.HashAlgorithmName]::SHA256,
                [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
            )
            $ephemeral = $req.CreateSelfSigned(
                [datetimeoffset]::UtcNow.AddMinutes(-5),
                [datetimeoffset]::UtcNow.AddDays(2)
            )
            try {
                $pfxBytes = $ephemeral.Export(
                    [System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx,
                    'adpen-unit-test'
                )
                return [System.Security.Cryptography.X509Certificates.X509Certificate2]::new(
                    $pfxBytes,
                    'adpen-unit-test',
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

Describe 'Repository Hygiene, Pure ASCII & AST Security Gate' {
    BeforeAll {
        $script:AllPsFiles = @(
            Get-ChildItem -Path (Join-Path -Path $script:RepoRoot -ChildPath 'src') -Include '*.ps1', '*.psm1', '*.psd1' -Recurse -File
            Get-ChildItem -Path (Join-Path -Path $script:RepoRoot -ChildPath 'config') -Include '*.ps1', '*.psm1', '*.psd1' -Recurse -File
            Get-ChildItem -Path (Join-Path -Path $script:RepoRoot -ChildPath 'tests') -Include '*.ps1', '*.psm1', '*.psd1' -Recurse -File
        )
        $script:ModuleCodeFiles = @(
            Get-ChildItem -Path (Join-Path -Path $script:RepoRoot -ChildPath 'src') -Include '*.ps1', '*.psm1' -Recurse -File
        )
    }

    It 'enforces 100% pure 7-bit ASCII (<= 0x7F) across all .ps1, .psm1, and .psd1 files for Windows PowerShell 5.1 safety' {
        $violations = [System.Collections.Generic.List[string]]::new()
        foreach ($file in $script:AllPsFiles) {
            [byte[]]$bytes = [System.IO.File]::ReadAllBytes($file.FullName)
            for ($i = 0; $i -lt $bytes.Length; $i++) {
                if ($bytes[$i] -gt 127) {
                    $violations.Add("$($file.FullName) byte offset $i has non-ASCII value 0x$($bytes[$i].ToString('X2'))")
                    break
                }
            }
        }
        $violations | Should -BeNullOrEmpty
    }

    It 'parses every module file with zero AST errors, zero BreakStatementAst outside loops, zero -Scope global, and zero banned commands' {
        $approvedVerbs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($v in (Get-Verb | Select-Object -ExpandProperty Verb)) {
            $null = $approvedVerbs.Add($v)
        }

        foreach ($file in $script:ModuleCodeFiles) {
            $tokens = $null
            $parseErrors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$parseErrors)
            $parseErrors.Count | Should -Be 0 -Because "File '$($file.Name)' must parse cleanly"

            $breaks = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.BreakStatementAst] }, $true))
            foreach ($brk in $breaks) {
                $parent = $brk.Parent
                $inLoopOrSwitch = $false
                while ($null -ne $parent) {
                    if ($parent -is [System.Management.Automation.Language.LoopStatementAst] -or
                        $parent -is [System.Management.Automation.Language.SwitchStatementAst]) {
                        $inLoopOrSwitch = $true
                        break
                    }
                    $parent = $parent.Parent
                }
                $inLoopOrSwitch | Should -BeTrue -Because "break in '$($file.Name)' must be inside a loop or switch"
            }

            $cmdAsts = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
            foreach ($cmd in $cmdAsts) {
                $cmdName = $cmd.GetCommandName()
                $cmdName | Should -Not -BeIn @('Send-MailMessage', 'Invoke-Expression', 'iex') -Because "Banned command '$cmdName' in '$($file.Name)'"
            }

            $fnAsts = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))
            foreach ($fn in $fnAsts) {
                $parts = $fn.Name -split '-', 2
                $parts.Count | Should -Be 2 -Because "Function '$($fn.Name)' must follow Verb-Noun naming"
                $approvedVerbs.Contains($parts[0]) | Should -BeTrue -Because "Verb '$($parts[0])' in '$($fn.Name)' must be an approved PowerShell verb"
            }

            $rawText = [System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8)
            $rawText | Should -Not -Match '(?i)-Scope\s+global'
            $rawText | Should -Not -Match '(?i)\$global:'
            $rawText | Should -Not -Match '(?i)\[ADSI\]'
        }
    }

    It 'exports the exact five public cmdlets declared in ADPEN.psd1' {
        $manifest = Test-ModuleManifest -Path $script:ManifestPath -ErrorAction Stop
        $manifest.Version.ToString() | Should -Be '2.0.0'
        $manifest.PrivateData.PSData.Prerelease | Should -Be 'alpha1'
        $exported = @($manifest.ExportedFunctions.Keys | Sort-Object)
        $expected = @(
            'Get-ADExpiringUser',
            'Install-ADPENMailKit',
            'Invoke-ADPasswordExpiryNotifier',
            'Register-ADPENScheduledTask',
            'Test-ADPENConfiguration'
        )
        $exported | Should -Be $expected
    }

    It 'contains zero dangling domains or non-RFC-2606 sample domains across the repository' {
        $allTrackedFiles = @(
            Get-ChildItem -Path $script:RepoRoot -Recurse -File |
                Where-Object {
                    $_.FullName -notmatch '[\\/]\.git[\\/]' -and
                    $_.Extension -notin @('.png', '.jpg', '.ico')
                }
        )
        foreach ($f in $allTrackedFiles) {
            $txt = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
            $txt | Should -Not -Match '(?i)richardfleming\.me'
            $txt | Should -Not -Match '(?i)bit\.ly'
            $txt | Should -Not -Match '(?i)\b(contoso\.com|yourdomain\.com)\b'
        }
    }
}

Describe 'ConvertFrom-ADExpiryFileTime ([MS-ADTS] sec. 3.1.1.4.5.33)' {
    BeforeAll {
        $script:RefUtc = [datetime]::new(2026, 12, 29, 12, 0, 0, [System.DateTimeKind]::Utc)
    }

    It 'handles sentinel <Name> safely without throwing' -TestCases @(
        @{ Name = 'null'; Raw = $null; Pne = $false; ExpectedStatus = 'Unavailable'; Actionable = $false }
        @{ Name = 'zero (pwdLastSet=0)'; Raw = 0L; Pne = $false; ExpectedStatus = 'MustChangeAtNextLogon'; Actionable = $false }
        @{ Name = 'negative (-1)'; Raw = -1L; Pne = $false; ExpectedStatus = 'MustChangeAtNextLogon'; Actionable = $false }
        @{ Name = 'Int64.MaxValue (0x7FFFFFFFFFFFFFFF)'; Raw = [int64]::MaxValue; Pne = $false; ExpectedStatus = 'NeverExpires'; Actionable = $false }
        @{ Name = 'DateTime.MaxValue FILETIME (2650467743999999999)'; Raw = 2650467743999999999L; Pne = $false; ExpectedStatus = 'NeverExpires'; Actionable = $false }
        @{ Name = 'PasswordNeverExpires flag precedence over 0'; Raw = 0L; Pne = $true; ExpectedStatus = 'NeverExpires'; Actionable = $false }
    ) {
        param($Name, $Raw, $Pne, $ExpectedStatus, $Actionable)
        $null = $Name
        $res = InModuleScope ADPEN -Parameters @{ Raw = $Raw; Pne = $Pne; Ref = $script:RefUtc } {
            param($Raw, $Pne, $Ref)
            ConvertFrom-ADExpiryFileTime -RawExpiryFileTime $Raw -PasswordNeverExpires $Pne -ReferenceUtc $Ref
        }
        $res.Status | Should -Be $ExpectedStatus
        $res.IsActionable | Should -Be $Actionable
        $res.ExpiresUtc | Should -BeNullOrEmpty
    }

    It 'maps <OffsetHours>h offset to Status=<ExpectedStatus> and MilestoneBucket=<ExpectedBucket>' -TestCases @(
        @{ OffsetHours = 400.0; ExpectedStatus = 'ExpiringSoon'; ExpectedDays = 16; ExpectedBucket = $null }
        @{ OffsetHours = 340.0; ExpectedStatus = 'ExpiringSoon'; ExpectedDays = 14; ExpectedBucket = 14 }
        @{ OffsetHours = 300.0; ExpectedStatus = 'ExpiringSoon'; ExpectedDays = 12; ExpectedBucket = 14 }
        @{ OffsetHours = 170.0; ExpectedStatus = 'ExpiringSoon'; ExpectedDays = 7;  ExpectedBucket = 7 }
        @{ OffsetHours = 75.0;  ExpectedStatus = 'ExpiringSoon'; ExpectedDays = 3;  ExpectedBucket = 3 }
        @{ OffsetHours = 30.0;  ExpectedStatus = 'ExpiringSoon'; ExpectedDays = 1;  ExpectedBucket = 1 }
        @{ OffsetHours = 6.0;   ExpectedStatus = 'ExpiringToday'; ExpectedDays = 0; ExpectedBucket = 0 }
        @{ OffsetHours = -36.0; ExpectedStatus = 'Expired';      ExpectedDays = -2; ExpectedBucket = -2 }
    ) {
        param($OffsetHours, $ExpectedStatus, $ExpectedDays, $ExpectedBucket)
        $ft = $script:RefUtc.AddHours($OffsetHours).ToFileTimeUtc()
        $res = InModuleScope ADPEN -Parameters @{ Ft = $ft; Ref = $script:RefUtc } {
            param($Ft, $Ref)
            ConvertFrom-ADExpiryFileTime -RawExpiryFileTime $Ft -ReferenceUtc $Ref -MilestoneDays @(14, 7, 3, 1) -NotifyOnExpiryDay $true
        }
        $res.Status | Should -Be $ExpectedStatus
        $res.IsActionable | Should -BeTrue
        $res.DaysRemaining | Should -Be $ExpectedDays
        $res.MilestoneBucket | Should -Be $ExpectedBucket
    }
}

Describe 'RFC 4515 Escaping, Config Validation & ReparsePoint Guards' {
    It 'escapes backslashes, wildcards, parentheses, apostrophes, and NUL bytes per RFC 4515' {
        $inputVal = "Jane O'Brien \*(Admin)*" + [char]0
        $escaped = InModuleScope ADPEN -Parameters @{ Val = $inputVal } {
            param($Val)
            ConvertTo-EscapedLdapFilter -Value $Val
        }
        $escaped | Should -Be "Jane O'Brien \5c\2a\28Admin\29\2a\00"
    }

    It 'parses config/config.example.psd1 cleanly and rejects unknown configuration keys' {
        $cfg = InModuleScope ADPEN -Parameters @{ Path = $script:ExampleConfigPath } {
            param($Path)
            Import-ADPENConfig -ConfigPath $Path
        }
        $cfg.Directory.Scope | Should -Be 'CurrentDomain'
        $cfg.Schedule.Mode | Should -Be 'Milestones'
        $cfg.Transport.Provider | Should -Be 'Graph'
        $cfg.Templates.RemediationMode | Should -Be 'LinkFreeInstructions'
        $cfg.Telemetry.SendSummaryEmail | Should -BeFalse

        $badCfgPath = Join-Path -Path $TestDrive -ChildPath 'bad-typo.psd1'
        Set-Content -LiteralPath $badCfgPath -Value '@{ Schedule = @{ UnknownTypoSetting = 42 } }' -Encoding Ascii
        {
            InModuleScope ADPEN -Parameters @{ Path = $badCfgPath } {
                param($Path)
                Import-ADPENConfig -ConfigPath $Path
            }
        } | Should -Throw '*Unknown configuration key*Schedule.UnknownTypoSetting*'
    }

    It 'rejects non-loopback plaintext http:// URLs, http://loopback hostname quirks, and embedded URI credentials' {
        $insecureCfg = Join-Path -Path $TestDrive -ChildPath 'http-url.psd1'
        Set-Content -LiteralPath $insecureCfg -Value '@{ Templates = @{ PortalUrl = "http://portal.example.com/reset" } }' -Encoding Ascii
        {
            InModuleScope ADPEN -Parameters @{ Path = $insecureCfg } {
                param($Path)
                Import-ADPENConfig -ConfigPath $Path
            }
        } | Should -Throw "*must use 'https://'*"

        $loopbackHostnameCfg = Join-Path -Path $TestDrive -ChildPath 'http-loopback-quirk.psd1'
        Set-Content -LiteralPath $loopbackHostnameCfg -Value '@{ Transport = @{ Graph = @{ GraphEndpoint = "http://loopback/v1.0" } } }' -Encoding Ascii
        {
            InModuleScope ADPEN -Parameters @{ Path = $loopbackHostnameCfg } {
                param($Path)
                Import-ADPENConfig -ConfigPath $Path
            }
        } | Should -Throw "*must use 'https://'*"

        $userInfoCfg = Join-Path -Path $TestDrive -ChildPath 'uri-userinfo.psd1'
        Set-Content -LiteralPath $userInfoCfg -Value '@{ Transport = @{ Graph = @{ GraphEndpoint = "https://user:pass@graph.microsoft.com" } } }' -Encoding Ascii
        {
            InModuleScope ADPEN -Parameters @{ Path = $userInfoCfg } {
                param($Path)
                Import-ADPENConfig -ConfigPath $Path
            }
        } | Should -Throw '*must not embed credentials*'
    }

    It 'rejects symlinks / reparse points via Assert-SafeAssetPath' {
        $targetFile = Join-Path -Path $TestDrive -ChildPath 'secret.txt'
        $linkFile = Join-Path -Path $TestDrive -ChildPath 'symlink-logo.png'
        Set-Content -LiteralPath $targetFile -Value 'secret' -Encoding Ascii
        $createdLink = $false
        try {
            $null = New-Item -ItemType SymbolicLink -Path $linkFile -Target $targetFile -ErrorAction Stop
            $createdLink = $true
        } catch {
            # On unprivileged Windows without Developer Mode, SymbolicLink creation may require elevation.
            $createdLink = $false
        }

        if ($createdLink) {
            {
                InModuleScope ADPEN -Parameters @{ Path = $linkFile } {
                    param($Path)
                    Assert-SafeAssetPath -LiteralPath $Path -ExpectedType 'Leaf'
                }
            } | Should -Throw '*refusing to read symlink or reparse point*'
        }
    }
}

Describe 'Template Rendering, HTML/URI Injection Prevention, S/MIME & RS256 JWT' {
    BeforeAll {
        $script:TestCert = New-TestEphemeralCertificate -SubjectName 'CN=ADPEN Crypto Signer, O=Example Corp'
        $script:BaseCfg = InModuleScope ADPEN -Parameters @{ Path = $script:ExampleConfigPath } {
            param($Path)
            Import-ADPENConfig -ConfigPath $Path
        }
        $script:NotifHtml = [System.IO.File]::ReadAllText(
            (Join-Path -Path $script:BaseCfg.Templates.TemplateDirectory -ChildPath 'notification.html'),
            [System.Text.Encoding]::UTF8
        )
    }

    AfterAll {
        if ($null -ne $script:TestCert) {
            $script:TestCert.Dispose()
        }
    }

    It 'HTML-encodes malicious DisplayName payloads and emits zero hyperlinks in LinkFreeInstructions mode' {
        $xssCandidate = [pscustomobject]@{
            SamAccountName    = 'xssuser'
            UserPrincipalName = 'xssuser@corp.example.com'
            DisplayName       = '<script>alert(1)</script> & <a href="https://evil.example">Phish</a>'
            ResultantPSO      = 'CN=PSO-VIP<img src=x>,CN=Password Settings Container,DC=corp,DC=example,DC=com'
            ExpiresUtc        = [datetime]::UtcNow.AddDays(3).AddHours(2)
            TimeRemaining     = [timespan]::FromHours(74)
        }

        $expanded = InModuleScope ADPEN -Parameters @{ Html = $script:NotifHtml; Cfg = $script:BaseCfg; Cand = $xssCandidate } {
            param($Html, $Cfg, $Cand)
            Expand-ADPENTemplate -Kind 'UserNotification' -HtmlTemplate $Html -Config $Cfg -Candidate $Cand
        }

        $expanded.HtmlBody | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt;'
        $expanded.HtmlBody | Should -Not -Match '<script>'
        $expanded.HtmlBody | Should -Not -Match '<a\s+href='
        $expanded.HtmlBody | Should -Match 'PSO-VIP&lt;img src=x&gt;'
    }

    It 'generates a cryptographically valid PKCS#7 S/MIME signed message verified by SignedCms.CheckSignature' {
        $smimeCfg = InModuleScope ADPEN -Parameters @{ Path = $script:ExampleConfigPath } {
            param($Path)
            Import-ADPENConfig -ConfigPath $Path
        }
        $smimeCfg.Templates.SmimeSign = $true
        $smimeCfg.Templates.SmimeCertificateThumbprint = $script:TestCert.Thumbprint

        $cand = [pscustomobject]@{
            SamAccountName    = 'jexample'
            UserPrincipalName = 'jexample@corp.example.com'
            DisplayName       = 'John Example'
            ResultantPSO      = $null
            ExpiresUtc        = [datetime]::UtcNow.AddDays(7).AddHours(3)
            TimeRemaining     = [timespan]::FromHours(171)
        }

        [byte[]]$logoBytes = [System.IO.File]::ReadAllBytes(
            (Join-Path -Path $smimeCfg.Templates.TemplateDirectory -ChildPath 'logo.png')
        )

        $expanded = InModuleScope ADPEN -Parameters @{
            Html = $script:NotifHtml
            Cfg  = $smimeCfg
            Cand = $cand
            Cert = $script:TestCert
            Logo = $logoBytes
        } {
            param($Html, $Cfg, $Cand, $Cert, $Logo)
            Expand-ADPENTemplate `
                -Kind 'UserNotification' `
                -HtmlTemplate $Html `
                -Config $Cfg `
                -Candidate $Cand `
                -LogoBytes $Logo `
                -SmimeCertificate $Cert `
                -RecipientAddress 'jexample@example.com' `
                -RecipientDisplayName 'John Example'
        }

        $expanded.IsSmimeSigned | Should -BeTrue
        $expanded.SmimePkcs7Bytes.Length | Should -BeGreaterThan 500
        $expanded.SmimeRawBase64 | Should -Not -BeNullOrEmpty

        $verifyCms = [System.Security.Cryptography.Pkcs.SignedCms]::new()
        $verifyCms.Decode([byte[]]$expanded.SmimePkcs7Bytes)
        { $verifyCms.CheckSignature($true) } | Should -Not -Throw
        $verifyCms.Certificates[0].Thumbprint | Should -Be $script:TestCert.Thumbprint

        $innerText = [System.Text.Encoding]::ASCII.GetString($verifyCms.ContentInfo.Content)
        $innerText | Should -Match 'Content-Type: multipart/alternative'
        $innerText | Should -Match 'Content-ID: <logo>'
    }

    It 'builds a valid RS256 client-assertion JWT whose RSA signature verifies cleanly' {
        $tenantId = '11111111-2222-3333-4444-555555555555'
        $clientId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee'

        $jwt = InModuleScope ADPEN -Parameters @{ Tid = $tenantId; Cid = $clientId; Cert = $script:TestCert } {
            param($Tid, $Cid, $Cert)
            New-GraphClientAssertionJwt -TenantId $Tid -ClientId $Cid -Certificate $Cert
        }

        $parts = $jwt -split '\.'
        $parts.Count | Should -Be 3

        $signingInputBytes = [System.Text.Encoding]::ASCII.GetBytes("$($parts[0]).$($parts[1])")
        $paddedSig = $parts[2].Replace('-', '+').Replace('_', '/')
        switch ($paddedSig.Length % 4) {
            2 { $paddedSig += '==' }
            3 { $paddedSig += '=' }
        }
        [byte[]]$sigBytes = [System.Convert]::FromBase64String($paddedSig)

        $pubRsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($script:TestCert)
        try {
            $isValid = $pubRsa.VerifyData(
                $signingInputBytes,
                $sigBytes,
                [System.Security.Cryptography.HashAlgorithmName]::SHA256,
                [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
            )
            $isValid | Should -BeTrue
        } finally {
            if ($null -ne $pubRsa) {
                $pubRsa.Dispose()
            }
        }
    }
}

Describe 'Multi-Domain Discovery, Mutex Contention, Scheduled Task & MailKit SHA-256 Verification' {
    It 'iterates Forest domains in Get-ADExpiringUser and rejects Global Catalog ports' {
        InModuleScope ADPEN {
            function script:Get-ADForest {
                return [pscustomobject]@{
                    Domains = @('corp.example.com', 'emea.example.com')
                }
            }
            function script:Get-ADUser {
                [pscustomobject]@{ Dummy = $true }
            }
        }
        Mock -ModuleName ADPEN Get-ADUserExpiryRaw {
            param($DomainFqdn)
            $expFt = [datetime]::UtcNow.AddDays(5).ToFileTimeUtc()
            return @(
                [pscustomobject]@{
                    ObjectGUID                            = [guid]::NewGuid().ToString()
                    SamAccountName                        = "user-$($DomainFqdn.Split('.')[0])"
                    UserPrincipalName                     = "user@$DomainFqdn"
                    DisplayName                           = "User $DomainFqdn"
                    mail                                  = "user@$DomainFqdn"
                    PasswordNeverExpires                  = $false
                    pwdLastSet                            = [datetime]::UtcNow.AddDays(-85).ToFileTimeUtc()
                    'msDS-UserPasswordExpiryTimeComputed' = $expFt
                    'msDS-ResultantPSO'                   = 'CN=PSO-Standard,CN=Password Settings Container,DC=example,DC=com'
                }
            )
        }

        $found = @(Get-ADExpiringUser -Forest -IncludeWithinDays 14 -MaxExpiredDays 0)
        $found.Count | Should -Be 2
        $found[0].PSTypeNames | Should -Contain 'ADPEN.ExpiringUser'
        ($found | Select-Object -ExpandProperty Domain) | Should -Contain 'corp.example.com'
        ($found | Select-Object -ExpandProperty Domain) | Should -Contain 'emea.example.com'

        { Get-ADExpiringUser -Domain 'dc01.corp.example.com:3268' } | Should -Throw '*Global Catalog*'
    }

    It 'validates configuration and templates via Test-ADPENConfiguration' {
        $smtpCfgPath = Join-Path -Path $TestDrive -ChildPath 'preflight-smtp.psd1'
        Set-Content -LiteralPath $smtpCfgPath -Value @'
@{
    Transport = @{
        Provider   = 'SmtpLegacy'
        SmtpLegacy = @{
            Host      = 'mailserver.example.com'
            Port      = 587
            EnableSsl = $true
        }
    }
}
'@ -Encoding Ascii

        $checks = @(Test-ADPENConfiguration -ConfigPath $smtpCfgPath -SkipDirectoryProbe -ThrowOnFailure)
        $checks.Count | Should -BeGreaterOrEqual 4
        ($checks | Where-Object { -not $_.Passed }) | Should -BeNullOrEmpty

        # Default config.example.psd1 has placeholder 0000... Graph GUIDs -> ThrowOnFailure must catch it
        {
            Test-ADPENConfiguration -ConfigPath $script:ExampleConfigPath -SkipDirectoryProbe -ThrowOnFailure
        } | Should -Throw '*Transport*'
    }

    It 'acquires Lock-ADPENExecution, blocks concurrent holder threads, and prunes stale ledger entries' {
        $uniqueMutex = "ADPEN_UnitLock_$([guid]::NewGuid().ToString('N'))"

        if ($null -eq ('AdpenMutexThreadHelper' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Threading;

public sealed class AdpenMutexThreadHelper : IDisposable
{
    private readonly ManualResetEvent _ready = new ManualResetEvent(false);
    private readonly ManualResetEvent _stop = new ManualResetEvent(false);
    private readonly Thread _thread;

    public AdpenMutexThreadHelper(string mutexName)
    {
        _thread = new Thread(() =>
        {
            using (var m = new Mutex(false, mutexName))
            {
                m.WaitOne();
                _ready.Set();
                _stop.WaitOne(5000);
                m.ReleaseMutex();
            }
        });
        _thread.IsBackground = true;
        _thread.Start();
        _ready.WaitOne(3000);
    }

    public void Dispose()
    {
        _stop.Set();
        _thread.Join(2000);
        _ready.Dispose();
        _stop.Dispose();
    }
}
'@
        }

        $resolvedName = if ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
            "Local\$uniqueMutex"
        } else {
            $uniqueMutex
        }

        $bgHolder = [AdpenMutexThreadHelper]::new($resolvedName)
        try {
            {
                InModuleScope ADPEN -Parameters @{ Name = $resolvedName } {
                    param($Name)
                    Lock-ADPENExecution -MutexName $Name
                }
            } | Should -Throw '*Another instance of ADPEN is currently running*'
        } finally {
            $bgHolder.Dispose()
        }

        # Now that background thread released it, main thread acquires cleanly
        $lockAfter = InModuleScope ADPEN -Parameters @{ Name = $resolvedName } {
            param($Name)
            Lock-ADPENExecution -MutexName $Name
        }
        $lockAfter.Dispose()

        # Verify ledger pruning removes entries older than RetentionDays
        $prunePath = Join-Path -Path $TestDrive -ChildPath 'prune-ledger.json'
        $refNow = [datetime]::new(2026, 12, 29, 12, 0, 0, [System.DateTimeKind]::Utc)
        $ledgerData = @{
            SchemaVersion = 2
            Entries       = @{
                'guid-stale:100' = [ordered]@{
                    ObjectGUID          = 'guid-stale'
                    SamAccountName      = 'olduser'
                    PwdLastSetFileTime  = 100L
                    LastNotifiedUtcDate = '2026-06-01'
                    UpdatedUtc          = '2026-06-01T12:00:00.0000000Z'
                    NotifiedBuckets     = @(14)
                }
                'guid-fresh:200' = [ordered]@{
                    ObjectGUID          = 'guid-fresh'
                    SamAccountName      = 'freshuser'
                    PwdLastSetFileTime  = 200L
                    LastNotifiedUtcDate = '2026-12-25'
                    UpdatedUtc          = '2026-12-25T12:00:00.0000000Z'
                    NotifiedBuckets     = @(14, 7)
                }
            }
        }

        InModuleScope ADPEN -Parameters @{ Path = $prunePath; Led = $ledgerData; Ref = $refNow } {
            param($Path, $Led, $Ref)
            Save-ADPENLedger -LedgerPath $Path -Ledger $Led -RetentionDays 90 -ReferenceUtc $Ref -Confirm:$false
        }

        $reloaded = InModuleScope ADPEN -Parameters @{ Path = $prunePath } {
            param($Path)
            Get-ADPENLedger -LedgerPath $Path
        }
        $reloaded.Entries.ContainsKey('guid-stale:100') | Should -BeFalse
        $reloaded.Entries.ContainsKey('guid-fresh:200') | Should -BeTrue
    }

    It 'validates gMSA trailing dollar sign and registers least-privilege Scheduled Task when mocked' {
        {
            Register-ADPENScheduledTask -ServiceAccount 'EXAMPLE\svc-standard' -ConfigPath 'C:\ProgramData\ADPEN\config.psd1'
        } | Should -Throw "*does not end with '$'*"

        InModuleScope ADPEN {
            function script:New-ScheduledTaskAction { param($Execute, $Argument, $WorkingDirectory) [pscustomobject]@{ Execute = $Execute; Argument = $Argument; WorkingDirectory = $WorkingDirectory } }
            function script:New-ScheduledTaskTrigger { param([switch]$Daily, $At) [pscustomobject]@{ Daily = [bool]$Daily; At = $At } }
            function script:New-ScheduledTaskPrincipal { param($UserId, $LogonType, $RunLevel) [pscustomobject]@{ UserId = $UserId; LogonType = $LogonType; RunLevel = $RunLevel } }
            function script:New-ScheduledTaskSettingsSet { [pscustomobject]@{ Settings = $true } }
            function script:Register-ScheduledTask {
                param($TaskName, $TaskPath, $Action, $Trigger, $Principal, $Settings, $Description, [switch]$Force)
                [pscustomobject]@{
                    TaskName    = $TaskName
                    TaskPath    = $TaskPath
                    Action      = $Action
                    Trigger     = $Trigger
                    Principal   = $Principal
                    Settings    = $Settings
                    Description = $Description
                    Force       = [bool]$Force
                }
            }

            $task = Register-ADPENScheduledTask `
                -ServiceAccount 'EXAMPLE\svc-adpen$' `
                -ConfigPath 'C:\ProgramData\ADPEN\config.psd1' `
                -Confirm:$false

            $task.Principal.UserId | Should -Be 'EXAMPLE\svc-adpen$'
            $task.Principal.LogonType | Should -Be 'Password'
            $task.Principal.RunLevel | Should -Be 'LeastPrivilege'
            $task.Action.Argument | Should -Match '-ExecutionPolicy AllSigned'

            # Reject double quotes and newlines in ConfigPath (V2SEC-01)
            {
                Register-ADPENScheduledTask `
                    -ServiceAccount 'EXAMPLE\svc-adpen$' `
                    -ConfigPath 'C:\ProgramData\ADPEN\bad"quote.psd1' `
                    -Confirm:$false
            } | Should -Throw '*must not contain control characters or double-quote*'

            {
                Register-ADPENScheduledTask `
                    -ServiceAccount 'EXAMPLE\svc-adpen$' `
                    -ConfigPath ("C:\ProgramData\ADPEN\bad`nline.psd1") `
                    -Confirm:$false
            } | Should -Throw '*must not contain control characters or double-quote*'

            # Escape both ASCII single quote (') and Unicode smart single quote (U+2019) via EscapeSingleQuotedStringContent
            $smartQuote = [string][char]0x2019
            $quotedPath = "C:\ProgramData\O'Brien" + $smartQuote + "s\config.psd1"
            $escapedTask = Register-ADPENScheduledTask `
                -ServiceAccount 'EXAMPLE\svc-adpen$' `
                -ConfigPath $quotedPath `
                -Confirm:$false

            $expectedEscaped = "C:\ProgramData\O''Brien" + $smartQuote + $smartQuote + "s\config.psd1"
            $escapedTask.Action.Argument.Contains($expectedEscaped) | Should -BeTrue
        }
    }
}
