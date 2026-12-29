function Write-ADPENAuditLog {
    <#
    .SYNOPSIS
        Emits structured telemetry events to JSONL audit files and/or Windows Event Log.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [hashtable]$TelemetryConfig,

        [Parameter(Mandatory = $true)]
        [string]$EventType,

        [Parameter()]
        [ValidateSet('Information', 'Warning', 'Error')]
        [string]$Severity = 'Information',

        [Parameter()]
        [int]$EventId = 1000,

        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter()]
        [hashtable]$Data = @{},

        [Parameter()]
        [switch]$SkipPersistence
    )

    if ($SkipPersistence) {
        Write-Verbose "[$Severity] $EventType ($EventId): $Message"
        return
    }

    $record = [ordered]@{
        TimestampUtc = [datetime]::UtcNow.ToString('o')
        EventType    = $EventType
        Severity     = $Severity
        EventId      = $EventId
        Message      = $Message
        Data         = $Data
    }

    $jsonlPath = ([string]$TelemetryConfig.JsonlAuditPath).Trim()
    if (-not [string]::IsNullOrWhiteSpace($jsonlPath)) {
        $parentDir = Split-Path -Path $jsonlPath -Parent
        if (-not [string]::IsNullOrWhiteSpace($parentDir)) {
            if (-not (Test-Path -LiteralPath $parentDir -PathType Container)) {
                $null = New-Item -ItemType Directory -Path $parentDir -Force
            }
            Assert-SafeAssetPath -LiteralPath $parentDir -ExpectedType 'Container'
        }

        if (Test-Path -LiteralPath $jsonlPath -PathType Leaf) {
            Assert-SafeAssetPath -LiteralPath $jsonlPath -ExpectedType 'Leaf'
        }

        $line = (ConvertTo-Json -InputObject $record -Depth 6 -Compress) + [Environment]::NewLine
        $utf8NoBom = [System.Text.UTF8Encoding]::new($false)
        [System.IO.File]::AppendAllText($jsonlPath, $line, $utf8NoBom)
    }

    if ([bool]$TelemetryConfig.EnableEventLog -and (Test-ADPENIsWindows)) {
        $writeEventCmd = Get-Command -Name 'Write-EventLog' -ErrorAction SilentlyContinue
        if ($null -ne $writeEventCmd) {
            try {
                $logName = ([string]$TelemetryConfig.EventLogName).Trim()
                $sourceName = ([string]$TelemetryConfig.EventLogSource).Trim()
                $compactJson = ConvertTo-Json -InputObject $record -Depth 5 -Compress
                Write-EventLog -LogName $logName -Source $sourceName -EventId $EventId -EntryType $Severity -Message "$Message`r`n`r`n$compactJson" -ErrorAction Stop
            } catch {
                Write-Verbose "Windows Event Log write skipped (ensure event source '$($TelemetryConfig.EventLogSource)' is registered): $($_.Exception.Message)"
            }
        }
    }
}
