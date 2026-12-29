function ConvertFrom-ADExpiryFileTime {
    <#
    .SYNOPSIS
        Evaluates Active Directory msDS-UserPasswordExpiryTimeComputed values per [MS-ADTS] sec. 3.1.1.4.5.33.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter()]
        [AllowNull()]
        [object]$RawExpiryFileTime,

        [Parameter()]
        [bool]$PasswordNeverExpires = $false,

        [Parameter()]
        [datetime]$ReferenceUtc = [datetime]::UtcNow,

        [Parameter()]
        [int[]]$MilestoneDays = @(14, 7, 3, 1),

        [Parameter()]
        [bool]$NotifyOnExpiryDay = $true
    )

    $maxDotNetFileTime = 2650467743999999999L
    $utcNow = $ReferenceUtc.ToUniversalTime()

    # [MS-ADTS] sec. 3.1.1.4.5.33 Rule 1 & Rule 3: Never-expires flags/policy take precedence.
    if ($PasswordNeverExpires) {
        return [pscustomobject]@{
            Status          = 'NeverExpires'
            IsActionable    = $false
            ExpiresUtc      = $null
            TimeRemaining   = $null
            TotalDays       = $null
            DaysRemaining   = $null
            MilestoneBucket = $null
        }
    }

    # Rule 0: Null (e.g. Global Catalog query or insufficient read ACL).
    if ($null -eq $RawExpiryFileTime) {
        return [pscustomobject]@{
            Status          = 'Unavailable'
            IsActionable    = $false
            ExpiresUtc      = $null
            TimeRemaining   = $null
            TotalDays       = $null
            DaysRemaining   = $null
            MilestoneBucket = $null
        }
    }

    $parsedFileTime = 0L
    try {
        $parsedFileTime = [int64]$RawExpiryFileTime
    } catch {
        return [pscustomobject]@{
            Status          = 'Unavailable'
            IsActionable    = $false
            ExpiresUtc      = $null
            TimeRemaining   = $null
            TotalDays       = $null
            DaysRemaining   = $null
            MilestoneBucket = $null
        }
    }

    if ($parsedFileTime -ge $maxDotNetFileTime) {
        return [pscustomobject]@{
            Status          = 'NeverExpires'
            IsActionable    = $false
            ExpiresUtc      = $null
            TimeRemaining   = $null
            TotalDays       = $null
            DaysRemaining   = $null
            MilestoneBucket = $null
        }
    }

    # Rule 2: pwdLastSet == 0 (user must change password at next logon).
    if ($parsedFileTime -le 0L) {
        return [pscustomobject]@{
            Status          = 'MustChangeAtNextLogon'
            IsActionable    = $false
            ExpiresUtc      = $null
            TimeRemaining   = $null
            TotalDays       = $null
            DaysRemaining   = $null
            MilestoneBucket = $null
        }
    }

    # Rule 4: Valid UTC Windows FILETIME.
    $expiresUtc = [datetime]::FromFileTimeUtc($parsedFileTime)
    $timeRemaining = $expiresUtc - $utcNow
    $totalDays = $timeRemaining.TotalDays

    $sortedMilestones = @(
        $MilestoneDays |
            Where-Object { $_ -gt 0 } |
            Sort-Object
    )

    if ($timeRemaining.Ticks -le 0L) {
        $expiredDayFloor = [int][math]::Floor($totalDays)
        $expiredBucket = -1 * [math]::Max(1, [int][math]::Ceiling([math]::Abs($totalDays)))
        return [pscustomobject]@{
            Status          = 'Expired'
            IsActionable    = $true
            ExpiresUtc      = $expiresUtc
            TimeRemaining   = $timeRemaining
            TotalDays       = $totalDays
            DaysRemaining   = $expiredDayFloor
            MilestoneBucket = $expiredBucket
        }
    }

    if ($timeRemaining.TotalHours -le 24.0) {
        $bucket = if ($NotifyOnExpiryDay) { 0 } else { $null }
        return [pscustomobject]@{
            Status          = 'ExpiringToday'
            IsActionable    = $true
            ExpiresUtc      = $expiresUtc
            TimeRemaining   = $timeRemaining
            TotalDays       = $totalDays
            DaysRemaining   = 0
            MilestoneBucket = $bucket
        }
    }

    $daysFloor = [int][math]::Floor($totalDays)
    $matchedBucket = $null
    foreach ($milestone in $sortedMilestones) {
        if ($daysFloor -le $milestone) {
            $matchedBucket = [int]$milestone
            break
        }
    }

    return [pscustomobject]@{
        Status          = 'ExpiringSoon'
        IsActionable    = $true
        ExpiresUtc      = $expiresUtc
        TimeRemaining   = $timeRemaining
        TotalDays       = $totalDays
        DaysRemaining   = $daysFloor
        MilestoneBucket = $matchedBucket
    }
}
