function Get-ADPENLedgerKey {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ObjectGuid,

        [Parameter(Mandatory = $true)]
        [int64]$PwdLastSetFileTime
    )

    return "$($ObjectGuid.Trim().ToLowerInvariant()):$PwdLastSetFileTime"
}

function Get-ADPENLedger {
    <#
    .SYNOPSIS
        Loads the ADPEN idempotency ledger from disk, returning an empty in-memory structure if absent.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LedgerPath
    )

    $entries = @{}
    if ([string]::IsNullOrWhiteSpace($LedgerPath) -or -not (Test-Path -LiteralPath $LedgerPath -PathType Leaf)) {
        return @{
            SchemaVersion = 2
            Entries       = $entries
        }
    }

    Assert-SafeAssetPath -LiteralPath $LedgerPath -ExpectedType 'Leaf'
    $parentDir = Split-Path -Path $LedgerPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($parentDir) -and (Test-Path -LiteralPath $parentDir -PathType Container)) {
        Assert-SafeAssetPath -LiteralPath $parentDir -ExpectedType 'Container'
    }

    $rawJson = [System.IO.File]::ReadAllText($LedgerPath, [System.Text.Encoding]::UTF8)
    if ([string]::IsNullOrWhiteSpace($rawJson)) {
        return @{
            SchemaVersion = 2
            Entries       = $entries
        }
    }

    $parsed = ConvertFrom-Json -InputObject $rawJson -ErrorAction Stop
    if ($null -ne $parsed -and $parsed.PSObject.Properties['Entries'] -and $null -ne $parsed.Entries) {
        foreach ($prop in $parsed.Entries.PSObject.Properties) {
            $val = $prop.Value
            if ($null -eq $val) {
                continue
            }
            $buckets = @()
            if ($val.PSObject.Properties['NotifiedBuckets'] -and $null -ne $val.NotifiedBuckets) {
                $buckets = @($val.NotifiedBuckets | ForEach-Object { [int]$_ })
            }
            $entries[$prop.Name] = [ordered]@{
                ObjectGUID          = [string]$val.ObjectGUID
                SamAccountName      = [string]$val.SamAccountName
                PwdLastSetFileTime  = [int64]$val.PwdLastSetFileTime
                LastNotifiedUtcDate = [string]$val.LastNotifiedUtcDate
                UpdatedUtc          = [string]$val.UpdatedUtc
                NotifiedBuckets     = $buckets
            }
        }
    }

    return @{
        SchemaVersion = 2
        Entries       = $entries
    }
}
