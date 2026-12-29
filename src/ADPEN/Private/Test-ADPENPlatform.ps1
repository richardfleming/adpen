function Test-ADPENIsWindows {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    return (
        ($PSVersionTable.PSEdition -eq 'Desktop') -or
        ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT)
    )
}

function ConvertTo-SafeHeaderText {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$Value
    )

    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }

    return ($Value -replace '[\r\n\0]', '').Trim()
}

function Assert-SafeAssetPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Leaf', 'Container')]
        [string]$ExpectedType
    )

    if ([string]::IsNullOrWhiteSpace($LiteralPath) -or -not (Test-Path -LiteralPath $LiteralPath -PathType $ExpectedType)) {
        throw "Required $ExpectedType asset path was not found: '$LiteralPath'."
    }

    $item = Get-Item -LiteralPath $LiteralPath -Force -ErrorAction Stop
    if (($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) {
        throw "Security validation failed: refusing to read symlink or reparse point at '$LiteralPath'."
    }
}

function Get-ADPENDefaultDataRoot {
    [CmdletBinding()]
    [OutputType([string])]
    param()

    if ((Test-ADPENIsWindows) -and -not [string]::IsNullOrWhiteSpace($env:ProgramData)) {
        return (Join-Path -Path $env:ProgramData -ChildPath 'ADPEN')
    }

    return (Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath 'adpen')
}

function Get-ADPENDefaultTemplateDirectory {
    [CmdletBinding()]
    [OutputType([string])]
    param()

    # Check repository layout (<repo>/src/ADPEN/Private -> <repo>/config/templates) first,
    # then packaged module layout (<module>/templates).
    $moduleRoot = Split-Path -Path $PSScriptRoot -Parent
    $packagedTemplates = Join-Path -Path $moduleRoot -ChildPath 'templates'
    if (Test-Path -LiteralPath $packagedTemplates -PathType Container) {
        return $packagedTemplates
    }

    $srcRoot = Split-Path -Path $moduleRoot -Parent
    if (-not [string]::IsNullOrWhiteSpace($srcRoot)) {
        $repoRoot = Split-Path -Path $srcRoot -Parent
        if (-not [string]::IsNullOrWhiteSpace($repoRoot)) {
            $repoConfigDir = Join-Path -Path $repoRoot -ChildPath 'config'
            $repoTemplates = Join-Path -Path $repoConfigDir -ChildPath 'templates'
            if (Test-Path -LiteralPath $repoTemplates -PathType Container) {
                return $repoTemplates
            }
        }
    }

    return $packagedTemplates
}

function Get-ADPENCertificate {
    [CmdletBinding()]
    [OutputType([System.Security.Cryptography.X509Certificates.X509Certificate2])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Thumbprint,

        [Parameter()]
        [ValidateSet('LocalMachine', 'CurrentUser')]
        [string]$StoreLocation = 'LocalMachine'
    )

    $normalizedThumbprint = ($Thumbprint -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
    if ($normalizedThumbprint.Length -lt 40) {
        throw "Invalid certificate thumbprint '$Thumbprint'. Expected a 40-character SHA-1 hex thumbprint."
    }

    $locationEnum = [System.Security.Cryptography.X509Certificates.StoreLocation]::$StoreLocation
    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new(
        [System.Security.Cryptography.X509Certificates.StoreName]::My,
        $locationEnum
    )

    try {
        $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
        $matchesFound = $store.Certificates.Find(
            [System.Security.Cryptography.X509Certificates.X509FindType]::FindByThumbprint,
            $normalizedThumbprint,
            $false
        )
        if ($null -eq $matchesFound -or $matchesFound.Count -eq 0) {
            throw "Certificate with thumbprint '$normalizedThumbprint' was not found in Cert:\$StoreLocation\My."
        }

        $cert = $matchesFound[0]
        if (-not $cert.HasPrivateKey) {
            throw "Certificate '$normalizedThumbprint' in Cert:\$StoreLocation\My does not have an associated private key."
        }

        return $cert
    } finally {
        $store.Close()
    }
}
