function Get-ADPENPinnedMailKitManifest {
    [CmdletBinding()]
    [OutputType([object[]])]
    param()

    # Exact NuGet v3 flatcontainer package versions and verified SHA-256 package hashes.
    return @(
        [pscustomobject]@{
            Id        = 'System.Runtime.CompilerServices.Unsafe'
            Version   = '6.1.0'
            Sha256    = '372AAAA51707BA6CD2C69B2044382E0F9486C1D50D1C16E8D0E39DCCB4C8CC25'
            Net48Path = 'lib/net462/System.Runtime.CompilerServices.Unsafe.dll'
            Net80Path = ''
        },
        [pscustomobject]@{
            Id        = 'System.Buffers'
            Version   = '4.6.0'
            Sha256    = '736425805075E8895F066B3960BB1308543F41E2A84BAA61D5AF6675192AFC97'
            Net48Path = 'lib/net462/System.Buffers.dll'
            Net80Path = ''
        },
        [pscustomobject]@{
            Id        = 'System.Numerics.Vectors'
            Version   = '4.6.0'
            Sha256    = '7CA4B7B964361E647AF6F3610C7A8F2D834EB77AA98E25903976431EF444D475'
            Net48Path = 'lib/net462/System.Numerics.Vectors.dll'
            Net80Path = ''
        },
        [pscustomobject]@{
            Id        = 'System.Memory'
            Version   = '4.6.0'
            Sha256    = '3A10042B350CE9E11A1FDF4370668CCF6A452C6FEAFCDE0A556AAA881614385A'
            Net48Path = 'lib/net462/System.Memory.dll'
            Net80Path = ''
        },
        [pscustomobject]@{
            Id        = 'System.Threading.Tasks.Extensions'
            Version   = '4.6.0'
            Sha256    = '3B0201D1DA5C767C9FBD35148FA8107CA5B65C5DA95AC421CA4C0CD473421EA6'
            Net48Path = 'lib/net462/System.Threading.Tasks.Extensions.dll'
            Net80Path = ''
        },
        [pscustomobject]@{
            Id        = 'System.Formats.Asn1'
            Version   = '8.0.1'
            Sha256    = '99ACBF5A0F9EB269B5375E244131B81123018BE19028FA7466BAC1A3FA3A3973'
            Net48Path = 'lib/net462/System.Formats.Asn1.dll'
            Net80Path = ''
        },
        [pscustomobject]@{
            Id        = 'BouncyCastle.Cryptography'
            Version   = '2.5.0'
            Sha256    = 'E094F1ED0292BB7044EE43EEB2937528AD8BB40F4158A2C76512DF3811335876'
            Net48Path = 'lib/net461/BouncyCastle.Cryptography.dll'
            Net80Path = 'lib/net6.0/BouncyCastle.Cryptography.dll'
        },
        [pscustomobject]@{
            Id        = 'MimeKit'
            Version   = '4.9.0'
            Sha256    = '57B33B7A32CACC4FD16593ED9D455A3E516AE31A3CC558812250D9EC55812800'
            Net48Path = 'lib/net48/MimeKit.dll'
            Net80Path = 'lib/net8.0/MimeKit.dll'
        },
        [pscustomobject]@{
            Id        = 'MailKit'
            Version   = '4.9.0'
            Sha256    = 'ECCF907F47BF279D2E6BA89E0470CF1D0D7D08F8E536FD52E034511651C7ACE4'
            Net48Path = 'lib/net48/MailKit.dll'
            Net80Path = 'lib/net8.0/MailKit.dll'
        }
    )
}

function Install-ADPENMailKit {
    <#
    .SYNOPSIS
        Downloads and verifies pinned MailKit and MimeKit NuGet assemblies with SHA-256 integrity checks.
    .DESCRIPTION
        Keeps the ADPEN Git repository 100% binary-free while allowing organizations that select
        Transport.Provider = 'MailKit' to stage verified net48 (Windows PowerShell 5.1) and net8.0
        (PowerShell 7+) assemblies into ProgramData\ADPEN\lib. Every .nupkg archive is verified against
        its pinned SHA-256 digest before any DLL bytes are extracted to disk.
    .PARAMETER DestinationPath
        Target root directory where 'net48' and 'net8.0' subdirectories will be populated.
    .PARAMETER BaseFeedUri
        NuGet v3 flatcontainer base URI (HTTPS enforced; loopback HTTP permitted strictly for tests).
    .PARAMETER PackageManifest
        Optional package manifest override (used for offline integrity tests).
    .PARAMETER HttpClient
        Optional System.Net.Http.HttpClient instance.
    .EXAMPLE
        Install-ADPENMailKit -DestinationPath 'C:\ProgramData\ADPEN\lib'
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([pscustomobject])]
    param(
        [Parameter()]
        [string]$DestinationPath = (Join-Path -Path (Get-ADPENDefaultDataRoot) -ChildPath 'lib'),

        [Parameter()]
        [string]$BaseFeedUri = 'https://api.nuget.org/v3-flatcontainer',

        [Parameter()]
        [AllowNull()]
        [object[]]$PackageManifest = $null,

        [Parameter()]
        [AllowNull()]
        [System.Net.Http.HttpClient]$HttpClient = $null
    )

    Assert-ADPENAllowedUri -UriString $BaseFeedUri -SettingName 'BaseFeedUri'
    $cleanFeed = $BaseFeedUri.Trim().TrimEnd('/')
    $manifest = if ($null -ne $PackageManifest) { $PackageManifest } else { Get-ADPENPinnedMailKitManifest }

    if (-not $PSCmdlet.ShouldProcess($DestinationPath, "Download and extract SHA-256-verified MailKit/MimeKit assemblies")) {
        return
    }

    $net48Dir = Join-Path -Path $DestinationPath -ChildPath 'net48'
    $net80Dir = Join-Path -Path $DestinationPath -ChildPath 'net8.0'
    foreach ($dir in @($DestinationPath, $net48Dir, $net80Dir)) {
        if (-not (Test-Path -LiteralPath $dir -PathType Container)) {
            $null = New-Item -ItemType Directory -Path $dir -Force
        }
        Assert-SafeAssetPath -LiteralPath $dir -ExpectedType 'Container'
    }

    $ownsClient = ($null -eq $HttpClient)
    $client = if ($ownsClient) { [System.Net.Http.HttpClient]::new() } else { $HttpClient }
    $installedFiles = [System.Collections.Generic.List[string]]::new()

    try {
        foreach ($pkg in $manifest) {
            $lowerId = ([string]$pkg.Id).ToLowerInvariant()
            $ver = ([string]$pkg.Version).ToLowerInvariant()
            $expectedHash = ([string]$pkg.Sha256).Trim().ToUpperInvariant()
            if ($expectedHash -notmatch '^[0-9A-Fa-f]{64}$') {
                throw "Invalid SHA-256 hash format for package '$($pkg.Id)': expected a 64-character hexadecimal string."
            }

            $candidateEntries = @([string]$pkg.Net48Path, [string]$pkg.Net80Path)
            foreach ($entryCandidate in $candidateEntries) {
                if ([string]::IsNullOrWhiteSpace($entryCandidate)) {
                    continue
                }
                $candidateName = [System.IO.Path]::GetFileName($entryCandidate)
                if ($entryCandidate.Contains('..') -or
                    [string]::IsNullOrWhiteSpace($candidateName) -or
                    -not $candidateName.EndsWith('.dll', [System.StringComparison]::OrdinalIgnoreCase) -or
                    $candidateName.IndexOfAny(@([char]'\', [char]'/')) -ge 0 -or
                    $candidateName.Contains('..')) {
                    throw "Invalid archive entry path '$entryCandidate' for package '$($pkg.Id)'. Expected a '.dll' entry without path traversal."
                }
            }

            $pkgUrl = "$cleanFeed/$lowerId/$ver/$lowerId.$ver.nupkg"

            $request = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::Get, $pkgUrl)
            $response = $null
            [byte[]]$nupkgBytes = $null

            try {
                $response = $client.SendAsync($request).GetAwaiter().GetResult()
                if ([int]$response.StatusCode -lt 200 -or [int]$response.StatusCode -ge 300) {
                    throw "Failed to download '$pkgUrl' (HTTP $([int]$response.StatusCode))."
                }
                $nupkgBytes = $response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult()
            } finally {
                if ($null -ne $response) { $response.Dispose() }
                $request.Dispose()
            }

            $sha256 = [System.Security.Cryptography.SHA256]::Create()
            try {
                $actualHashBytes = $sha256.ComputeHash($nupkgBytes)
                $actualHash = [System.BitConverter]::ToString($actualHashBytes).Replace('-', '').ToUpperInvariant()
            } finally {
                $sha256.Dispose()
            }

            if ($actualHash -ne $expectedHash) {
                throw "SHA-256 integrity verification failed for package '$($pkg.Id)' ($($pkg.Version)): expected '$expectedHash', got '$actualHash'."
            }

            $zipStream = [System.IO.MemoryStream]::new($nupkgBytes, $false)
            $archive = $null
            try {
                $archive = [System.IO.Compression.ZipArchive]::new($zipStream, [System.IO.Compression.ZipArchiveMode]::Read)

                $targets = @(
                    @{ EntryPath = [string]$pkg.Net48Path; OutDir = $net48Dir },
                    @{ EntryPath = [string]$pkg.Net80Path; OutDir = $net80Dir }
                )

                foreach ($t in $targets) {
                    if ([string]::IsNullOrWhiteSpace($t.EntryPath)) {
                        continue
                    }
                    $entry = $archive.GetEntry($t.EntryPath)
                    if ($null -eq $entry) {
                        throw "Archive entry '$($t.EntryPath)' was not found inside verified package '$($pkg.Id)'."
                    }

                    $fileName = [System.IO.Path]::GetFileName($t.EntryPath)
                    $outPath = Join-Path -Path $t.OutDir -ChildPath $fileName
                    $tmpPath = "$outPath.tmp.$PID.$([guid]::NewGuid().ToString('N'))"

                    try {
                        $entryStream = $entry.Open()
                        $outStream = [System.IO.File]::Open($tmpPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
                        try {
                            $entryStream.CopyTo($outStream)
                        } finally {
                            $outStream.Dispose()
                            $entryStream.Dispose()
                        }

                        Move-Item -LiteralPath $tmpPath -Destination $outPath -Force
                        $installedFiles.Add($outPath)
                    } finally {
                        if (Test-Path -LiteralPath $tmpPath -PathType Leaf) {
                            Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue
                        }
                    }
                }
            } finally {
                if ($null -ne $archive) { $archive.Dispose() }
                $zipStream.Dispose()
            }
        }
    } finally {
        if ($ownsClient -and $null -ne $client) {
            $client.Dispose()
        }
    }

    return [pscustomobject]@{
        DestinationPath = $DestinationPath
        InstalledFiles  = $installedFiles.ToArray()
    }
}
