Set-StrictMode -Version Latest

if ($PSVersionTable.PSEdition -eq 'Desktop') {
    Add-Type -AssemblyName System.Net.Http -ErrorAction Stop
    Add-Type -AssemblyName System.Security -ErrorAction Stop
    Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop

    # Ensure TLS 1.2+ is enabled on Windows PowerShell 5.1 (.NET Framework)
    [System.Net.ServicePointManager]::SecurityProtocol = (
        [System.Net.ServicePointManager]::SecurityProtocol -bor
        [System.Net.SecurityProtocolType]::Tls12
    )
}

$privateDir = Join-Path -Path $PSScriptRoot -ChildPath 'Private'
$publicDir = Join-Path -Path $PSScriptRoot -ChildPath 'Public'

if (Test-Path -LiteralPath $privateDir -PathType Container) {
    $privateFiles = @(Get-ChildItem -LiteralPath $privateDir -Filter '*.ps1' -File | Sort-Object -Property Name)
    foreach ($file in $privateFiles) {
        . $file.FullName
    }
}

if (Test-Path -LiteralPath $publicDir -PathType Container) {
    $publicFiles = @(Get-ChildItem -LiteralPath $publicDir -Filter '*.ps1' -File | Sort-Object -Property Name)
    foreach ($file in $publicFiles) {
        . $file.FullName
    }
}

Export-ModuleMember -Function @(
    'Get-ADExpiringUser',
    'Invoke-ADPasswordExpiryNotifier',
    'Test-ADPENConfiguration',
    'Register-ADPENScheduledTask',
    'Install-ADPENMailKit'
)
