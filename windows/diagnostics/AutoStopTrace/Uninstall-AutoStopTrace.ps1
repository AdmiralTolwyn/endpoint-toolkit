<#
.SYNOPSIS
    Removes the AutoStopTrace scheduled task, stops any running Microsoft Auth circular trace and
    cleans toolkit runtime state while preserving captured evidence.

.DESCRIPTION
    1. Unregisters the scheduled task (derived from -StatusCode unless -TaskName is supplied).
    2. Unless -SkipStopTrace is set, runs stop-auth.ps1 (reverting its debug registry settings) when a
       trace is active, then stops residual auth_* ETW sessions and deletes auth_* AutoLoggers found
       under HKLM:\SYSTEM\CurrentControlSet\Control\WMI\Autologger.
    3. Removes AutoStopTrace.triggered.flag, AutoStopTrace.dryrun.flag and
       AutoStopTrace-RegisteredTask.xml.
    4. With -RemoveAuthScripts, also removes start-auth.ps1, stop-auth.ps1, TSS_AUT.psm1 and Auth.zip
       from AuthPath after traces were stopped. This cannot be combined with -SkipStopTrace.

    Evidence is always preserved: authlogs*, FAILURE-TIME.txt and *.log files are never deleted.

.PARAMETER AuthPath
    Folder that contains the Auth scripts and logs. Default C:\ms.

.PARAMETER StatusCode
    Target NTSTATUS used to derive the default task name (8 hex digits, with or without 0x). Default
    0xc00000bb.

.PARAMETER TaskName
    Scheduled task to remove. When not supplied it is derived from -StatusCode, for example
    AuthTrace-AutoStop-0xC00000BB or AuthTrace-AutoStop-0xC0000380.

.PARAMETER SkipStopTrace
    Leaves any running Auth trace untouched.

.PARAMETER RemoveAuthScripts
    Also removes start-auth.ps1, stop-auth.ps1, TSS_AUT.psm1 and Auth.zip from AuthPath after stopping
    traces; rejected together with -SkipStopTrace because a running trace still needs stop-auth.ps1 to
    revert its debug settings. authlogs*, FAILURE-TIME.txt and *.log evidence is always preserved.

.INPUTS
    None. You cannot pipe objects to Uninstall-AutoStopTrace.ps1.

.OUTPUTS
    None. Progress is written to the host.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\ms\Uninstall-AutoStopTrace.ps1

    Removes the default task and stops the trace.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\ms\Uninstall-AutoStopTrace.ps1 -StatusCode 0xC0000380 -RemoveAuthScripts

    Removes the task for a custom status and deletes the downloaded Auth scripts.

.NOTES
    Windows PowerShell 5.1. Requires an elevated prompt unless -WhatIf is used.

.LINK
    README.md
#>

#Requires -Version 5.1

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$AuthPath = 'C:\ms',

    [Parameter()]
    [string]$StatusCode = '0xc00000bb',

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$TaskName = 'AuthTrace-AutoStop-0xC00000BB',

    [Parameter()]
    [switch]$SkipStopTrace,

    [Parameter()]
    [switch]$RemoveAuthScripts
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

if ($SkipStopTrace -and $RemoveAuthScripts) {
    throw 'Cannot combine -SkipStopTrace with -RemoveAuthScripts while traces may still need stop-auth.ps1 to revert debug settings.'
}

#region Helpers

function Test-IsAdministrator {
    <#
    .SYNOPSIS
        Returns $true when the current token has the built-in Administrator role.
    .DESCRIPTION
        NT AUTHORITY\SYSTEM (S-1-5-18) also satisfies this check.
    .OUTPUTS
        System.Boolean
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param()
    $identity  = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Format-NormalizedHexStatus {
    <#
    .SYNOPSIS
        Validates an 8-digit NTSTATUS and returns it as lowercase 0xhhhhhhhh.
    .DESCRIPTION
        Lowercase is mandatory because the Windows Event Log XPath string comparison is case-sensitive.
    .PARAMETER StatusCode
        Value such as 0xC00000BB, 0xc0000380 or c000040c.
    .OUTPUTS
        System.String
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$StatusCode
    )
    $candidate = $StatusCode.Trim()
    if ($candidate -notmatch '^(?:0x)?([0-9a-fA-F]{8})$') {
        throw ("Invalid -StatusCode '{0}'. Provide exactly 8 hex digits with or without 0x prefix (for example 0xc00000bb or c0000380)." -f $StatusCode)
    }
    return ('0x' + $Matches[1].ToLowerInvariant())
}

function Invoke-NativeCommand {
    <#
    .SYNOPSIS
        Runs a native executable, merging stderr into the output without tripping ErrorActionPreference=Stop.
    .DESCRIPTION
        Temporarily relaxes ErrorActionPreference so native stderr text and non-zero exit codes are
        returned to the caller instead of throwing.
    .PARAMETER FilePath
        Executable to run.
    .PARAMETER ArgumentList
        Arguments passed to the executable.
    .OUTPUTS
        System.Management.Automation.PSCustomObject with ExitCode (int) and Output (string[]).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath,

        [Parameter()]
        [string[]]$ArgumentList = @()
    )
    $previousPreference = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $raw  = @(& $FilePath @ArgumentList 2>&1)
        $code = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $previousPreference
    }
    $lines = @($raw | ForEach-Object { [string]$_ })
    return [pscustomobject]@{ ExitCode = $code; Output = $lines }
}

function Get-AuthSessionName {
    <#
    .SYNOPSIS
        Extracts auth_* collector names from logman query output.
    .DESCRIPTION
        Matches lines that start with an auth_* name followed by whitespace and ignores all other rows.
    .PARAMETER Line
        Output lines of logman query.
    .OUTPUTS
        System.String[]
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter()]
        [AllowEmptyCollection()]
        [string[]]$Line = @()
    )
    $names = @()
    foreach ($text in $Line) {
        if ($text -match '^\s*(auth_[A-Za-z0-9_]+)\s+') {
            $names += $Matches[1]
        }
    }
    return $names
}

function Get-AuthAutoLoggerKey {
    <#
    .SYNOPSIS
        Lists the auth_* AutoLogger registry keys.
    .DESCRIPTION
        Enumerates the child keys of the Autologger registry key whose name matches ^auth_[A-Za-z0-9_]+$.
        logman query autosession is not used because it does not list AutoLogger sessions reliably.
    .PARAMETER RegistryPath
        Autologger registry key. Defaults to the machine-wide key; overridable for tests.
    .OUTPUTS
        System.Management.Automation.PSObject (registry key items); empty when none exist.
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [string]$RegistryPath = 'HKLM:\SYSTEM\CurrentControlSet\Control\WMI\Autologger'
    )
    return @(Get-ChildItem -LiteralPath $RegistryPath -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^auth_[A-Za-z0-9_]+$' })
}

#endregion Helpers

$savedWhatIf = $WhatIfPreference
try {
    $WhatIfPreference = $false
    Import-Module ScheduledTasks -ErrorAction SilentlyContinue
}
finally {
    $WhatIfPreference = $savedWhatIf
}

$normalizedStatus = Format-NormalizedHexStatus -StatusCode $StatusCode
if (-not $PSBoundParameters.ContainsKey('TaskName')) {
    $TaskName = 'AuthTrace-AutoStop-0x' + $normalizedStatus.Substring(2).ToUpperInvariant()
}

$AuthPath = [System.IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($AuthPath))
if ($AuthPath.Length -gt 3) {
    $AuthPath = $AuthPath.TrimEnd('\')
}

$isWhatIf = [bool]$WhatIfPreference
if (-not $isWhatIf -and -not (Test-IsAdministrator)) {
    throw 'Uninstall-AutoStopTrace.ps1 must be run from an elevated PowerShell prompt (Run as Administrator).'
}

Write-Host '=== Microsoft Auth Auto-Stop Trace Uninstaller ===' -ForegroundColor Cyan
Write-Host ("Auth folder : {0}" -f $AuthPath)
Write-Host ("Task name   : \{0}" -f $TaskName)

# 1. Unregister scheduled task
$existingTask = Get-ScheduledTask -TaskName $TaskName -TaskPath '\' -ErrorAction SilentlyContinue
if ($null -ne $existingTask) {
    if ($PSCmdlet.ShouldProcess("\$TaskName", 'Unregister scheduled task')) {
        Unregister-ScheduledTask -TaskName $TaskName -TaskPath '\' -Confirm:$false -ErrorAction Stop
        Write-Host ("Unregistered scheduled task '\{0}'." -f $TaskName) -ForegroundColor Green
    }
}
else {
    Write-Host ("Scheduled task '\{0}' is not registered (nothing to remove)." -f $TaskName)
}

# 2. Stop running trace if active
if (-not $SkipStopTrace) {
    $logmanExe   = [System.IO.Path]::Combine($env:SystemRoot, 'System32\logman.exe')
    $netshExe    = [System.IO.Path]::Combine($env:SystemRoot, 'System32\netsh.exe')
    $stopAuth    = [string](Join-Path $AuthPath 'stop-auth.ps1')
    $startedFile = [string](Join-Path $AuthPath 'authlogs\started.txt')

    $activeEts     = @()
    $autoLoggers   = @()
    if (-not $isWhatIf) {
        $etsQuery    = Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('query', '-ets')
        $activeEts   = @(Get-AuthSessionName -Line $etsQuery.Output)
        $autoLoggers = @(Get-AuthAutoLoggerKey)
    }

    $startedMarkerPresent = Test-Path -LiteralPath $startedFile -PathType Leaf

    if ($activeEts.Count -gt 0 -or $autoLoggers.Count -gt 0 -or $startedMarkerPresent) {
        if ((Test-Path -LiteralPath $stopAuth -PathType Leaf) -and $startedMarkerPresent) {
            if ($PSCmdlet.ShouldProcess($stopAuth, 'Run stop-auth.ps1 to stop circular traces and revert debug settings')) {
                Write-Host ("Running '{0}' from '{1}' to stop traces cleanly..." -f $stopAuth, $AuthPath) -ForegroundColor Cyan
                $psExe = [System.IO.Path]::Combine($env:SystemRoot, 'System32\WindowsPowerShell\v1.0\powershell.exe')
                $psi   = New-Object System.Diagnostics.ProcessStartInfo
                $psi.FileName         = $psExe
                $psi.Arguments        = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}"' -f $stopAuth
                $psi.WorkingDirectory = $AuthPath
                $psi.UseShellExecute  = $false
                $proc = [System.Diagnostics.Process]::Start($psi)
                $proc.WaitForExit()
                Write-Host ("stop-auth.ps1 finished with ExitCode={0}." -f $proc.ExitCode)
            }
        }
        else {
            Write-Warning ("Active collectors detected, but '{0}' or '{1}' is missing. Stopping collectors directly..." -f $stopAuth, $startedFile)
        }

        # Ensure no residual auth_* ETS or AutoLogger collectors remain
        if (-not $isWhatIf) {
            $remaining = Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('query', '-ets')
            foreach ($sName in @(Get-AuthSessionName -Line $remaining.Output)) {
                if ($PSCmdlet.ShouldProcess($sName, 'Stop residual ETW session')) {
                    [void](Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('stop', $sName, '-ets'))
                    Write-Host ("Stopped residual ETW session '{0}'." -f $sName)
                }
            }
            foreach ($aKey in @(Get-AuthAutoLoggerKey)) {
                $aName = 'autosession\' + $aKey.PSChildName
                if ($PSCmdlet.ShouldProcess($aName, 'Delete residual AutoLogger session')) {
                    $deleted = Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('delete', $aName)
                    if ($deleted.ExitCode -ne 0) {
                        Remove-Item -LiteralPath $aKey.PSPath -Recurse -Force -ErrorAction SilentlyContinue
                    }
                    Write-Host ("Removed residual AutoLogger session '{0}'." -f $aName)
                }
            }
            $netshStatus = (Invoke-NativeCommand -FilePath $netshExe -ArgumentList @('trace', 'show', 'status')).Output -join ' '
            if ($netshStatus -match 'Status:\s+Running') {
                Write-Warning 'A netsh trace is still running. If started by Auth scripts, stop it manually with: netsh trace stop'
            }
        }
    }
    else {
        Write-Host 'No active Microsoft Auth ETW trace sessions detected.'
    }
}

# 3. Clean toolkit runtime state files (captured logs and archives are preserved)
foreach ($stateFile in @('AutoStopTrace.triggered.flag', 'AutoStopTrace.dryrun.flag', 'AutoStopTrace-RegisteredTask.xml')) {
    $fullStatePath = Join-Path $AuthPath $stateFile
    if (Test-Path -LiteralPath $fullStatePath -PathType Leaf) {
        if ($PSCmdlet.ShouldProcess($fullStatePath, 'Remove toolkit state file')) {
            Remove-Item -LiteralPath $fullStatePath -Force
            Write-Host ("Removed state file '{0}'." -f $fullStatePath)
        }
    }
}

# 4. Optionally remove the Microsoft Auth scripts (after traces were stopped)
if ($RemoveAuthScripts) {
    foreach ($authFile in @('start-auth.ps1', 'stop-auth.ps1', 'TSS_AUT.psm1', 'Auth.zip')) {
        $fullAuthPath = Join-Path $AuthPath $authFile
        if (Test-Path -LiteralPath $fullAuthPath -PathType Leaf) {
            if ($PSCmdlet.ShouldProcess($fullAuthPath, 'Remove Microsoft Auth script file')) {
                Remove-Item -LiteralPath $fullAuthPath -Force
                Write-Host ("Removed Auth file '{0}'." -f $fullAuthPath)
            }
        }
    }
}

Write-Host ''
Write-Host 'Uninstall complete. Verify no collectors remain with: logman query -ets | findstr /i "auth_"'
Write-Host ("Existing log folders/archives in '{0}' (authlogs*, FAILURE-TIME.txt, *.log) were preserved." -f $AuthPath)
