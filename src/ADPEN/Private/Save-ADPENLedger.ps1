function Save-ADPENLedger {
    <#
    .SYNOPSIS
        Prunes expired records and atomically persists the ADPEN idempotency ledger using UTF-8 without BOM.
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LedgerPath,

        [Parameter(Mandatory = $true)]
        [hashtable]$Ledger,

        [Parameter()]
        [int]$RetentionDays = 90,

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow
    )

    if (-not $PSCmdlet.ShouldProcess($LedgerPath, 'Persist ADPEN notification state ledger')) {
        return
    }

    $utcNow = $ReferenceUtc.ToUniversalTime()
    $cutoffUtc = $utcNow.AddDays(-1.0 * [double][math]::Max(1, $RetentionDays))

    $parentDir = Split-Path -Path $LedgerPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($parentDir)) {
        if (-not (Test-Path -LiteralPath $parentDir -PathType Container)) {
            $null = New-Item -ItemType Directory -Path $parentDir -Force
        }
        Assert-SafeAssetPath -LiteralPath $parentDir -ExpectedType 'Container'
    }

    if (Test-Path -LiteralPath $LedgerPath -PathType Leaf) {
        Assert-SafeAssetPath -LiteralPath $LedgerPath -ExpectedType 'Leaf'
    }

    $prunedEntries = [ordered]@{}
    $sortedKeys = @($Ledger.Entries.Keys | Sort-Object)

    foreach ($key in $sortedKeys) {
        $entry = $Ledger.Entries[$key]
        if ($null -eq $entry) {
            continue
        }

        $keep = $true
        if (-not [string]::IsNullOrWhiteSpace([string]$entry.UpdatedUtc)) {
            $parsedTimestamp = [datetimeoffset]::MinValue
            if ([datetimeoffset]::TryParse(
                    [string]$entry.UpdatedUtc,
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [System.Globalization.DateTimeStyles]::AssumeUniversal,
                    [ref]$parsedTimestamp
                )) {
                if ($parsedTimestamp.UtcDateTime -lt $cutoffUtc) {
                    $keep = $false
                }
            }
        } elseif (-not [string]::IsNullOrWhiteSpace([string]$entry.LastNotifiedUtcDate)) {
            $parsedDate = [datetime]::MinValue
            if ([datetime]::TryParseExact(
                    [string]$entry.LastNotifiedUtcDate,
                    'yyyy-MM-dd',
                    [System.Globalization.CultureInfo]::InvariantCulture,
                    [System.Globalization.DateTimeStyles]::AssumeUniversal,
                    [ref]$parsedDate
                )) {
                if ($parsedDate.ToUniversalTime() -lt $cutoffUtc) {
                    $keep = $false
                }
            }
        }

        if ($keep) {
            $uniqueBuckets = @($entry.NotifiedBuckets | ForEach-Object { [int]$_ } | Select-Object -Unique)
            $prunedEntries[$key] = [ordered]@{
                ObjectGUID          = [string]$entry.ObjectGUID
                SamAccountName      = [string]$entry.SamAccountName
                PwdLastSetFileTime  = [int64]$entry.PwdLastSetFileTime
                LastNotifiedUtcDate = [string]$entry.LastNotifiedUtcDate
                UpdatedUtc          = [string]$entry.UpdatedUtc
                NotifiedBuckets     = $uniqueBuckets
            }
        }
    }

    $payload = [ordered]@{
        SchemaVersion = 2
        UpdatedUtc    = $utcNow.ToString('o')
        Entries       = $prunedEntries
    }

    $jsonText = ConvertTo-Json -InputObject $payload -Depth 6
    $tempPath = "$LedgerPath.tmp.$PID.$([guid]::NewGuid().ToString('N'))"
    $utf8NoBom = [System.Text.UTF8Encoding]::new($false)

    try {
        [System.IO.File]::WriteAllText($tempPath, $jsonText, $utf8NoBom)
        Move-Item -LiteralPath $tempPath -Destination $LedgerPath -Force -ErrorAction Stop
    } finally {
        if (Test-Path -LiteralPath $tempPath -PathType Leaf) {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
    }
}
