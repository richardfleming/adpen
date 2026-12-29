function Register-ADPENScheduledTask {
    <#
    .SYNOPSIS
        Registers a least-privilege Windows Scheduled Task executing ADPEN under a Group Managed Service Account (gMSA).
    .DESCRIPTION
        Creates or updates a Windows Scheduled Task (\ADPEN\DailyPasswordExpiryCheck by default) configured with
        -LogonType Password and -RunLevel LeastPrivilege, invoking PowerShell directly with -ExecutionPolicy AllSigned
        without mutable .bat or .cmd wrapper scripts. Never run this task on a Domain Controller; deploy on a
        dedicated member management server with RSAT-AD-PowerShell installed.
    .PARAMETER ServiceAccount
        Group Managed Service Account identity including trailing '$' (for example, 'EXAMPLE\svc-adpen$').
    .PARAMETER ConfigPath
        Full path to the site config.psd1 file (for example, 'C:\ProgramData\ADPEN\config.psd1').
    .PARAMETER TaskName
        Name of the Scheduled Task (default: 'DailyPasswordExpiryCheck').
    .PARAMETER TaskPath
        Task Scheduler folder path (default: '\ADPEN\').
    .PARAMETER DailyAt
        Daily trigger start time (default: 08:00 local time).
    .PARAMETER ShellExecutable
        PowerShell host executable ('powershell.exe' or 'pwsh.exe').
    .PARAMETER ModuleManifestPath
        Optional explicit path to ADPEN.psd1 if the module is not installed in a system PSModulePath directory.
    .PARAMETER AllowStandardAccount
        Permits registering under a non-gMSA account (without trailing '$') when gMSAs are unavailable.
    .EXAMPLE
        Register-ADPENScheduledTask -ServiceAccount 'EXAMPLE\svc-adpen$' -ConfigPath 'C:\ProgramData\ADPEN\config.psd1'
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ServiceAccount,

        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ConfigPath,

        [Parameter()]
        [ValidateNotNullOrEmpty()]
        [string]$TaskName = 'DailyPasswordExpiryCheck',

        [Parameter()]
        [ValidateNotNullOrEmpty()]
        [string]$TaskPath = '\ADPEN\',

        [Parameter()]
        [datetime]$DailyAt = ([datetime]::Today.AddHours(8)),

        [Parameter()]
        [ValidateSet('powershell.exe', 'pwsh.exe')]
        [string]$ShellExecutable = 'powershell.exe',

        [Parameter()]
        [string]$ModuleManifestPath = '',

        [Parameter()]
        [switch]$AllowStandardAccount
    )

    $cleanAccount = $ServiceAccount.Trim()
    if ($cleanAccount -match '[\r\n\0]') {
        throw 'ServiceAccount must not contain control characters.'
    }
    if (-not $AllowStandardAccount -and -not $cleanAccount.EndsWith('$', [System.StringComparison]::Ordinal)) {
        throw "ServiceAccount '$cleanAccount' does not end with '$'. Use a Group Managed Service Account (e.g. 'EXAMPLE\svc-adpen$') or pass -AllowStandardAccount."
    }

    $cleanConfigPath = $ConfigPath.Trim()
    if ($cleanConfigPath -match '[\r\n\0"\u201C-\u201F]') {
        throw 'ConfigPath must not contain control characters or double-quote characters.'
    }
    if (-not [string]::IsNullOrWhiteSpace($ModuleManifestPath) -and $ModuleManifestPath -match '[\r\n\0"\u201C-\u201F]') {
        throw 'ModuleManifestPath must not contain control characters or double-quote characters.'
    }

    $requiredCmdlets = @(
        'New-ScheduledTaskAction',
        'New-ScheduledTaskTrigger',
        'New-ScheduledTaskPrincipal',
        'New-ScheduledTaskSettingsSet',
        'Register-ScheduledTask'
    )
    foreach ($cmdName in $requiredCmdlets) {
        if (-not (Get-Command -Name $cmdName -ErrorAction SilentlyContinue)) {
            if (-not (Test-ADPENIsWindows)) {
                throw 'Register-ADPENScheduledTask requires Windows and the ScheduledTasks PowerShell module.'
            }
            Import-Module -Name 'ScheduledTasks' -ErrorAction Stop
            break
        }
    }

    $escapedCfg = [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($cleanConfigPath)
    $importTarget = if (-not [string]::IsNullOrWhiteSpace($ModuleManifestPath)) {
        "'" + [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($ModuleManifestPath.Trim()) + "'"
    } else {
        "'ADPEN'"
    }

    $psCommand = "Import-Module -Name $importTarget -ErrorAction Stop; Invoke-ADPasswordExpiryNotifier -ConfigPath '$escapedCfg' -ErrorAction Stop"
    $arguments = "-NoLogo -NoProfile -NonInteractive -ExecutionPolicy AllSigned -Command `"$psCommand`""
    $workDir = Split-Path -Path $cleanConfigPath -Parent
    if ([string]::IsNullOrWhiteSpace($workDir)) {
        $workDir = 'C:\Windows\System32'
    }

    $fullTaskTarget = "$TaskPath$TaskName"
    if (-not $PSCmdlet.ShouldProcess($fullTaskTarget, "Register Scheduled Task running as '$cleanAccount'")) {
        return
    }

    $action = New-ScheduledTaskAction -Execute $ShellExecutable -Argument $arguments -WorkingDirectory $workDir
    $trigger = New-ScheduledTaskTrigger -Daily -At $DailyAt
    $principal = New-ScheduledTaskPrincipal -UserId $cleanAccount -LogonType Password -RunLevel LeastPrivilege
    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew

    return Register-ScheduledTask `
        -TaskName $TaskName `
        -TaskPath $TaskPath `
        -Action $action `
        -Trigger $trigger `
        -Principal $principal `
        -Settings $settings `
        -Description 'ADPEN v2.0 - Evaluates Active Directory password expiration milestones and sends notifications.' `
        -Force
}
