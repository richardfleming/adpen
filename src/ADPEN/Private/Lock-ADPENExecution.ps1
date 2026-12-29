function Lock-ADPENExecution {
    <#
    .SYNOPSIS
        Acquires a non-blocking named OS mutex to prevent overlapping ADPEN runs.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter()]
        [string]$MutexName = 'ADPEN_ExecutionLock'
    )

    $candidateNames = if ($MutexName.StartsWith('Global\', [System.StringComparison]::OrdinalIgnoreCase) -or
                          $MutexName.StartsWith('Local\', [System.StringComparison]::OrdinalIgnoreCase)) {
        @($MutexName)
    } elseif (Test-ADPENIsWindows) {
        @("Global\$MutexName", "Local\$MutexName")
    } else {
        @($MutexName)
    }

    $mutex = $null
    $resolvedMutexName = $null
    foreach ($name in $candidateNames) {
        try {
            $mutex = [System.Threading.Mutex]::new($false, $name)
            $resolvedMutexName = $name
            break
        } catch [System.UnauthorizedAccessException] {
            if ($null -ne $mutex) {
                $mutex.Dispose()
                $mutex = $null
            }
            continue
        }
    }

    if ($null -eq $mutex) {
        throw "Unable to initialize named execution mutex '$MutexName' due to insufficient permissions."
    }

    $acquired = $false
    try {
        try {
            $acquired = $mutex.WaitOne(0, $false)
        } catch [System.Threading.AbandonedMutexException] {
            # Previous holder terminated abnormally; the current thread now owns the mutex.
            Write-Warning "Recovered abandoned execution lock '$resolvedMutexName' from a prior terminated run."
            $acquired = $true
        }

        if (-not $acquired) {
            $mutex.Dispose()
            $mutex = $null
            throw "Another instance of ADPEN is currently running (lock '$resolvedMutexName' is held)."
        }

        $lockHandle = [pscustomobject]@{
            MutexName  = $resolvedMutexName
            Mutex      = $mutex
            IsReleased = $false
        }

        $lockHandle | Add-Member -MemberType ScriptMethod -Name 'Dispose' -Value {
            if (-not $this.IsReleased -and $null -ne $this.Mutex) {
                try {
                    $this.Mutex.ReleaseMutex()
                } catch {
                    Write-Verbose "Mutex release notice: $($_.Exception.Message)"
                } finally {
                    $this.Mutex.Dispose()
                    $this.IsReleased = $true
                }
            }
        }

        return $lockHandle
    } catch {
        if ($null -ne $mutex) {
            if ($acquired) {
                try { $mutex.ReleaseMutex() } catch { Write-Verbose $_.Exception.Message }
            }
            $mutex.Dispose()
        }
        throw
    }
}
