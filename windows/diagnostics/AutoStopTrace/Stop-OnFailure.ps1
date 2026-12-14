<#
.SYNOPSIS
    Emergency stop path for the circular Microsoft Auth trace: stops tracing when a target NTSTATUS
    appears in Security Event 4625 or HelloForBusiness/Operational Event 7001, preserves evidence and
    packages authlogs into a ZIP64-capable timestamped archive.

.DESCRIPTION
    Launched by the SYSTEM scheduled task registered by Install-AutoStopTrace.ps1 (or manually with
    -DryRun). The script is idempotent and never lets a single failed step abort the trace shutdown:

      1. Normalizes -StatusCode (falls back to 0xc00000bb for a placeholder or invalid value).
      2. Takes a named mutex (Global\AutoStopTrace_<HEX>, Local\ fallback) and honours the
         AutoStopTrace.triggered.flag so repeat triggers are ignored (-DryRun uses
         AutoStopTrace.dryrun.flag instead, so a rehearsal never disarms a live installation).
      3. Resolves failure metadata (time, record id, user, process) from task value queries or from the
         live event log, matching both Status and SubStatus (or the HFB AuthenticationError* pair).
      4. Runs stop-auth.ps1 in a child PowerShell whose working directory is AuthPath (Auth.zip v6.3
         stop-auth.ps1 uses .\authlogs) with a 45-minute ceiling, then stops residual auth_* ETW
         sessions. The trigger flag is written only after this stop sequence ran. Every step is
         isolated, so a failure in one never skips the next.
      5. Exports Security.evtx, System.evtx and Hfb_Oper_AutoStop.evtx with wevtutil epl, because
         stop-auth.ps1 does not export Security.evtx.
      6. Writes FAILURE-TIME.txt to AuthPath and AuthPath\authlogs, disables its own scheduled task and
         creates authlogs-YYYYMMDD-HHMMSS.zip with a streaming ZIP64 writer (when disk space allows).

.PARAMETER AuthPath
    Folder that contains the Microsoft Auth scripts and receives authlogs. Defaults to the script folder.

.PARAMETER StatusCode
    Target NTSTATUS (8 hex digits, with or without 0x). Invalid or placeholder values fall back to
    0xc00000bb so the shutdown path never aborts.

.PARAMETER TaskName
    Name of the scheduled task (under \) that is disabled after the first trigger.

.PARAMETER EventRecordId
    Value of $(EventRecordID) from the task value queries.

.PARAMETER EventTimeUtc
    Value of $(EventTimeUTC) from the task value queries.

.PARAMETER LogonType
    Value of $(LogonType) from the task value queries.

.PARAMETER EventChannel
    Value of $(EventChannel) from the task value queries. Unresolved placeholders are ignored.

.PARAMETER EventId
    Value of $(EventId) from the task value queries. Unresolved placeholders are ignored.

.PARAMETER DryRun
    Logs and echoes actions without running stop-auth.ps1, exporting event logs or disabling the task. It
    writes AutoStopTrace.dryrun.flag (never AutoStopTrace.triggered.flag, so a rehearsal cannot disarm a
    live installation), FAILURE-TIME.txt and the authlogs archive so the flow can be verified end to end.

.INPUTS
    None. You cannot pipe objects to Stop-OnFailure.ps1.

.OUTPUTS
    None. Progress is written to AutoStopTrace.log (and echoed to the host with -DryRun). The process
    exit code is 0 on success or ignored repeat trigger and 1 when elevation is missing.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\ms\Stop-OnFailure.ps1 -AuthPath C:\ms -DryRun

    Rehearses the stop flow without touching the live trace.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\ms\Stop-OnFailure.ps1 -AuthPath C:\ms -StatusCode 0xC0000380 -TaskName AuthTrace-AutoStop-0xC0000380

    Manual stop for a custom status code.

.NOTES
    Windows PowerShell 5.1. Requires Administrator or SYSTEM unless -DryRun is used.

.LINK
    README.md
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter()]
    [string]$AuthPath = $PSScriptRoot,

    [Parameter()]
    [string]$StatusCode = '0xc00000bb',

    [Parameter()]
    [string]$TaskName = 'AuthTrace-AutoStop-0xC00000BB',

    [Parameter()]
    [string]$EventRecordId = '',

    [Parameter()]
    [string]$EventTimeUtc = '',

    [Parameter()]
    [string]$LogonType = '',

    [Parameter()]
    [string]$EventChannel = '',

    [Parameter()]
    [string]$EventId = '',

    [Parameter()]
    [switch]$DryRun
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$script:LogFile     = $null
$script:IsDryRun    = $false
$script:ExitCode    = 0
$script:Utf8WithBom = New-Object System.Text.UTF8Encoding($true)
$script:Utf8NoBom   = New-Object System.Text.UTF8Encoding($false)

#region Helpers

function Write-TraceLog {
    <#
    .SYNOPSIS
        Appends a timestamped line to AutoStopTrace.log without ever throwing.
    .DESCRIPTION
        The first write creates the file with a UTF-8 BOM. A failed append is ignored so logging can never
        abort the trace shutdown. The line is also echoed to the host in dry-run mode.
    .PARAMETER Message
        Text to log.
    .PARAMETER Level
        INFO, WARN, ERROR or DRYRUN.
    .OUTPUTS
        None. Echoes the line to the host when -DryRun is active.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter()]
        [ValidateSet('INFO', 'WARN', 'ERROR', 'DRYRUN')]
        [string]$Level = 'INFO'
    )
    $stamp = [DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss.fff')
    $line  = "[{0}] [{1}] {2}" -f $stamp, $Level, $Message
    try {
        if ($null -ne $script:LogFile) {
            if (-not (Test-Path -LiteralPath $script:LogFile -PathType Leaf)) {
                [System.IO.File]::WriteAllText($script:LogFile, ($line + "`r`n"), $script:Utf8WithBom)
            }
            else {
                [System.IO.File]::AppendAllText($script:LogFile, ($line + "`r`n"), $script:Utf8NoBom)
            }
        }
    }
    catch {
        # Never abort trace shutdown because a log append failed transiently.
        $null = $_
    }
    if ($script:IsDryRun) {
        Write-Host $line
    }
}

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

function Get-SafeNormalizedStatus {
    <#
    .SYNOPSIS
        Normalizes an NTSTATUS to lowercase 0xhhhhhhhh and never throws.
    .DESCRIPTION
        Returns the fallback value for an empty, placeholder or malformed status so the shutdown path is
        never aborted by a bad task argument.
    .PARAMETER StatusCode
        Candidate value (8 hex digits, with or without 0x).
    .PARAMETER Fallback
        Value returned when StatusCode is empty, a placeholder or malformed.
    .OUTPUTS
        System.Management.Automation.PSCustomObject with Value (string) and IsFallback (bool).
    #>
    [CmdletBinding()]
    param(
        [Parameter()]
        [AllowNull()]
        [AllowEmptyString()]
        [string]$StatusCode,

        [Parameter()]
        [string]$Fallback = '0xc00000bb'
    )
    $candidate = ''
    if (-not [string]::IsNullOrWhiteSpace($StatusCode)) { $candidate = $StatusCode.Trim() }
    if ($candidate -match '^(?:0[xX])?([0-9a-fA-F]{8})$') {
        return [pscustomobject]@{ Value = ('0x' + $Matches[1].ToLowerInvariant()); IsFallback = $false }
    }
    return [pscustomobject]@{ Value = $Fallback; IsFallback = $true }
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

function Resolve-FailureEventInfo {
    <#
    .SYNOPSIS
        Resolves failure event metadata from task value queries and, unless skipped, the live event log.
    .DESCRIPTION
        Ignores unresolved Task Scheduler placeholders, detects HelloForBusiness 7001 versus Security 4625,
        and enriches the result by EventRecordID (or the newest matching event) with time, user, process,
        status and substatus. A failed lookup is logged and the wrapper start time is used instead.
    .PARAMETER NormalizedStatus
        Lowercase 0xhhhhhhhh status used for fallback XPath lookups (Status or SubStatus).
    .PARAMETER EventRecordId
        EventRecordID from the task value queries (may be empty or an unresolved placeholder).
    .PARAMETER EventTimeUtc
        SystemTime from the task value queries.
    .PARAMETER LogonType
        LogonType from the task value queries.
    .PARAMETER EventChannel
        Channel from the task value queries.
    .PARAMETER EventId
        EventID from the task value queries.
    .PARAMETER StartedUtc
        Wrapper start time used when no better timestamp can be resolved.
    .PARAMETER SkipLiveLookup
        Skips Get-WinEvent enrichment (used for -DryRun).
    .OUTPUTS
        System.Management.Automation.PSCustomObject describing the failure event.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$NormalizedStatus,
        [Parameter()] [string]$EventRecordId = '',
        [Parameter()] [string]$EventTimeUtc = '',
        [Parameter()] [string]$LogonType = '',
        [Parameter()] [string]$EventChannel = '',
        [Parameter()] [string]$EventId = '',
        [Parameter(Mandatory = $true)] [DateTime]$StartedUtc,
        [Parameter()] [switch]$SkipLiveLookup
    )
    # Unresolved Task Scheduler placeholders (older task XML or failed value queries) are ignored.
    if ([string]::IsNullOrWhiteSpace($EventChannel) -or $EventChannel -like '*$(*') { $EventChannel = '' }
    if ([string]::IsNullOrWhiteSpace($EventId)      -or $EventId -like '*$(*')      { $EventId = '' }
    $EventChannel = $EventChannel.Trim()
    $EventId      = $EventId.Trim()

    $hfbChannel = 'Microsoft-Windows-HelloForBusiness/Operational'
    $isHfbEvent = (($EventChannel -ieq $hfbChannel) -or ($EventId -eq '7001'))

    $info = [pscustomobject]@{
        EventUtc        = $null
        RecordId        = $EventRecordId
        LogonType       = $LogonType
        Channel         = 'N/A'
        EventId         = 'N/A'
        Status          = $NormalizedStatus
        SubStatus       = 'N/A'
        User            = 'N/A'
        Process         = 'N/A'
        TimestampSource = 'WrapperStartClock'
        IsHfbEvent      = $isHfbEvent
    }
    if ($isHfbEvent) {
        $info.Channel = $hfbChannel
        $info.EventId = '7001'
    }
    else {
        if ($EventChannel -ne '') { $info.Channel = $EventChannel }
        if ($EventId -ne '')      { $info.EventId = $EventId }
    }

    if (-not [string]::IsNullOrWhiteSpace($EventTimeUtc) -and $EventTimeUtc -notlike '*$(*') {
        $parsedDto = [DateTimeOffset]::MinValue
        if ([DateTimeOffset]::TryParse(
                $EventTimeUtc,
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::AssumeUniversal,
                [ref]$parsedDto)) {
            $info.EventUtc        = $parsedDto.UtcDateTime
            $info.TimestampSource = 'TaskValueQuery'
        }
    }

    if (-not $SkipLiveLookup) {
        $lookupLog = 'Security'
        if ($isHfbEvent) { $lookupLog = $hfbChannel }
        try {
            $recNum    = [long]0
            $hasRecNum = ((-not [string]::IsNullOrWhiteSpace($EventRecordId)) -and [long]::TryParse($EventRecordId, [ref]$recNum) -and ($recNum -gt 0))

            $fallbackXpath = ("*[System[EventID=4625]] and *[EventData[Data[@Name='Status']='{0}' or Data[@Name='SubStatus']='{0}']]" -f $NormalizedStatus)
            if ($isHfbEvent) {
                $fallbackXpath = ("*[System[EventID=7001]] and *[EventData[Data[@Name='AuthenticationErrorStatus']='{0}' or Data[@Name='AuthenticationErrorSubStatus']='{0}']]" -f $NormalizedStatus)
            }
            if ($hasRecNum) { $xpath = "*[System[EventRecordID=$recNum]]" } else { $xpath = $fallbackXpath }

            $matchedEvent = $null
            try {
                $matchedEvent = Get-WinEvent -LogName $lookupLog -FilterXPath $xpath -MaxEvents 1 -ErrorAction Stop
            }
            catch {
                if ($hasRecNum -and ($EventChannel -eq '') -and (-not $isHfbEvent)) {
                    Write-TraceLog -Level 'WARN' -Message ("Security lookup by EventRecordID {0} failed ({1}); falling back to newest matching Event 4625." -f $recNum, $_.Exception.Message)
                    $matchedEvent = Get-WinEvent -LogName 'Security' -FilterXPath $fallbackXpath -MaxEvents 1 -ErrorAction Stop
                }
                else {
                    throw
                }
            }
            if ($null -ne $matchedEvent) {
                $evXml       = [xml]$matchedEvent.ToXml()
                $sysTimeText = [string]$evXml.Event.System.TimeCreated.SystemTime
                $evDto       = [DateTimeOffset]::MinValue
                if ([DateTimeOffset]::TryParse(
                        $sysTimeText,
                        [System.Globalization.CultureInfo]::InvariantCulture,
                        [System.Globalization.DateTimeStyles]::AssumeUniversal,
                        [ref]$evDto)) {
                    $info.EventUtc = $evDto.UtcDateTime
                }
                elseif ($null -ne $matchedEvent.TimeCreated) {
                    $info.EventUtc = $matchedEvent.TimeCreated.ToUniversalTime()
                }
                $info.RecordId = [string]$matchedEvent.RecordId
                $info.Channel  = $lookupLog
                $info.EventId  = [string]$matchedEvent.Id
                foreach ($d in $evXml.Event.EventData.Data) {
                    $dataName = [string]$d.GetAttribute('Name')
                    switch ($dataName) {
                        'LogonType'                    { $info.LogonType = [string]$d.InnerText }
                        'Status'                       { $info.Status    = [string]$d.InnerText }
                        'SubStatus'                    { $info.SubStatus = [string]$d.InnerText }
                        'TargetUserName'               { $info.User      = [string]$d.InnerText }
                        'ProcessName'                  { $info.Process   = [string]$d.InnerText }
                        'AuthenticationErrorStatus'    { $info.Status    = [string]$d.InnerText }
                        'AuthenticationErrorSubStatus' { $info.SubStatus = [string]$d.InnerText }
                        'UserName'                     { $info.User      = [string]$d.InnerText }
                    }
                }
                if ($isHfbEvent) { $info.TimestampSource = 'HelloForBusinessEventLog' } else { $info.TimestampSource = 'SecurityEventLog' }
            }
        }
        catch {
            Write-TraceLog -Level 'WARN' -Message ("Could not enrich metadata from live {0} log: {1}" -f $lookupLog, $_.Exception.Message)
        }
    }

    if ($null -eq $info.EventUtc) { $info.EventUtc = $StartedUtc }
    if ([string]::IsNullOrWhiteSpace($info.RecordId) -or $info.RecordId -like '*$(*') { $info.RecordId = 'N/A' }
    if ([string]::IsNullOrWhiteSpace($info.LogonType) -or $info.LogonType -like '*$(*') { $info.LogonType = 'N/A' }
    return $info
}

function Invoke-StopAuthScript {
    <#
    .SYNOPSIS
        Runs stop-auth.ps1 in a child PowerShell (working directory AuthPath) with a 45-minute ceiling.
    .DESCRIPTION
        Starts the script with WorkingDirectory set to AuthPath because stop-auth.ps1 writes to .\authlogs.
        After the timeout the child is killed and given 10 seconds to exit; the exit code is -1 when it
        still has not exited. In dry-run mode only the intended action is logged.
    .PARAMETER AuthPath
        Folder that contains stop-auth.ps1.
    .PARAMETER OutputFile
        File that receives the captured stdout, stderr and exit code.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$AuthPath,
        [Parameter(Mandatory = $true)] [string]$OutputFile
    )
    $stopAuthScript = Join-Path $AuthPath 'stop-auth.ps1'
    if (-not (Test-Path -LiteralPath $stopAuthScript -PathType Leaf)) {
        Write-TraceLog -Level 'ERROR' -Message ("stop-auth.ps1 not found at '{0}'." -f $stopAuthScript)
        return
    }
    if ($script:IsDryRun) {
        Write-TraceLog -Level 'DRYRUN' -Message ("Would run '{0}' in a child PowerShell process (working directory '{1}')." -f $stopAuthScript, $AuthPath)
        return
    }
    $psExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $psi   = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName               = $psExe
    $psi.Arguments              = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}"' -f $stopAuthScript
    $psi.WorkingDirectory       = $AuthPath
    $psi.UseShellExecute        = $false
    $psi.CreateNoWindow         = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError  = $true

    Write-TraceLog -Message ("Starting '{0}' in child PowerShell process..." -f $stopAuthScript)
    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    [void]$proc.Start()

    $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
    $stderrTask = $proc.StandardError.ReadToEndAsync()

    $completed = $proc.WaitForExit(2700000) # 45-minute ceiling
    if (-not $completed) {
        Write-TraceLog -Level 'ERROR' -Message ("stop-auth.ps1 exceeded 45-minute timeout (PID={0}); terminating child process." -f $proc.Id)
        try { $proc.Kill() } catch { $null = $_ }
        try { [void]$proc.WaitForExit(10000) } catch { $null = $_ }
    }
    else {
        $proc.WaitForExit()
    }

    # A grandchild that inherited the pipes could keep them open after Kill(), so never wait unbounded
    $stdOutText = ''
    $stdErrText = ''
    if ($stdoutTask.Wait(10000)) { $stdOutText = $stdoutTask.Result }
    if ($stderrTask.Wait(10000)) { $stdErrText = $stderrTask.Result }
    $exitCode = if ($proc.HasExited) { $proc.ExitCode } else { -1 }
    $combined = @(
        ("=== stop-auth.ps1 output ({0}) ===" -f [DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss'))
        ("ExitCode: {0}" -f $exitCode)
        '--- STDOUT ---'
        $stdOutText
        '--- STDERR ---'
        $stdErrText
    ) -join "`r`n"
    [System.IO.File]::WriteAllText($OutputFile, ($combined + "`r`n"), $script:Utf8WithBom)
    Write-TraceLog -Message ("stop-auth.ps1 finished with ExitCode={0}. Details saved to '{1}'." -f $exitCode, $OutputFile)
}

function Stop-ResidualAuthSession {
    <#
    .SYNOPSIS
        Stops any auth_* ETW session still running after stop-auth.ps1 (for example a missing started.txt).
    .DESCRIPTION
        Enumerates logman query -ets and stops each auth_* session. Errors are logged, never thrown.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param()
    try {
        $logmanExe = Join-Path $env:SystemRoot 'System32\logman.exe'
        $query     = Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('query', '-ets')
        foreach ($etsLine in $query.Output) {
            if ($etsLine -match '^\s*(auth_[A-Za-z0-9_]+)\s+') {
                $sessName = $Matches[1]
                Write-TraceLog -Level 'WARN' -Message ("Fallback: stopping residual ETW session '{0}'." -f $sessName)
                [void](Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('stop', $sessName, '-ets'))
            }
        }
    }
    catch {
        Write-TraceLog -Level 'WARN' -Message ("Fallback ETW session check encountered an error: {0}" -f $_.Exception.Message)
    }
}

function Export-FailureEventLog {
    <#
    .SYNOPSIS
        Exports Security.evtx, System.evtx and Hfb_Oper_AutoStop.evtx into authlogs with wevtutil epl.
    .DESCRIPTION
        Each export is independent and failures are logged. With dry-run active the commands are only
        logged.
    .PARAMETER AuthLogsDir
        Destination folder (authlogs).
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$AuthLogsDir
    )
    $hfbChannel  = 'Microsoft-Windows-HelloForBusiness/Operational'
    $wevtutilExe = Join-Path $env:SystemRoot 'System32\wevtutil.exe'
    $exports = @(
        @{ Channel = 'Security';  Path = (Join-Path $AuthLogsDir 'Security.evtx') },
        @{ Channel = 'System';    Path = (Join-Path $AuthLogsDir 'System.evtx') },
        @{ Channel = $hfbChannel; Path = (Join-Path $AuthLogsDir 'Hfb_Oper_AutoStop.evtx') }
    )
    foreach ($exportSpec in $exports) {
        if ($script:IsDryRun) {
            Write-TraceLog -Level 'DRYRUN' -Message ("Would execute: `"{0}`" epl {1} `"{2}`" /ow:true" -f $wevtutilExe, $exportSpec.Channel, $exportSpec.Path)
            continue
        }
        try {
            $wevt = Invoke-NativeCommand -FilePath $wevtutilExe -ArgumentList @('epl', $exportSpec.Channel, $exportSpec.Path, '/ow:true')
            if ($wevt.ExitCode -eq 0 -and (Test-Path -LiteralPath $exportSpec.Path -PathType Leaf)) {
                $evtxSizeMB = [Math]::Round(((Get-Item -LiteralPath $exportSpec.Path).Length / 1MB), 2)
                Write-TraceLog -Message ("Exported {0} log to '{1}' ({2} MB)." -f $exportSpec.Channel, $exportSpec.Path, $evtxSizeMB)
            }
            else {
                Write-TraceLog -Level 'ERROR' -Message ("wevtutil epl {0} returned exit code {1}: {2}" -f $exportSpec.Channel, $wevt.ExitCode, ($wevt.Output -join ' '))
            }
        }
        catch {
            Write-TraceLog -Level 'ERROR' -Message ("Failed exporting {0} log: {1}" -f $exportSpec.Channel, $_.Exception.Message)
        }
    }
}

function Write-FailureTimeReport {
    <#
    .SYNOPSIS
        Writes FAILURE-TIME.txt to AuthPath and AuthPath\authlogs.
    .DESCRIPTION
        Records failure time (local and UTC), the source of the timestamp, wrapper and trace stop times,
        event identifiers, status, substatus, logon type, user and caller process.
    .PARAMETER Info
        Object returned by Resolve-FailureEventInfo.
    .PARAMETER AuthPath
        Root folder for the easy-to-upload copy.
    .PARAMETER AuthLogsDir
        authlogs folder for the copy that is archived.
    .PARAMETER StartedUtc
        Wrapper start time (UTC).
    .PARAMETER TargetStatus
        Normalized target status that armed the trigger.
    .OUTPUTS
        System.DateTime. Local time of the failure event (used for the archive name).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [object]$Info,
        [Parameter(Mandatory = $true)] [string]$AuthPath,
        [Parameter(Mandatory = $true)] [string]$AuthLogsDir,
        [Parameter(Mandatory = $true)] [DateTime]$StartedUtc,
        [Parameter(Mandatory = $true)] [string]$TargetStatus
    )
    $eventLocal      = $Info.EventUtc.ToLocalTime()
    $localDto        = New-Object System.DateTimeOffset($eventLocal)
    $wrapperLocalDto = New-Object System.DateTimeOffset($StartedUtc.ToLocalTime())
    $stoppedUtc      = [DateTime]::UtcNow
    $stoppedLocalDto = New-Object System.DateTimeOffset($stoppedUtc.ToLocalTime())

    $report = @(
        'Windows Hello for Business Auto-Stop Trace - Failure Timestamp'
        '=============================================================='
        ("ComputerName        : {0}" -f $env:COMPUTERNAME)
        ("TargetStatus        : {0}" -f $TargetStatus)
        ("FailureTimeLocal    : {0}" -f $localDto.ToString('yyyy-MM-dd HH:mm:ss.fff zzz'))
        ("FailureTimeUTC      : {0}" -f $Info.EventUtc.ToString('yyyy-MM-dd HH:mm:ss.fffZ'))
        ("TimestampSource     : {0}" -f $Info.TimestampSource)
        ("WrapperStartedLocal : {0}" -f $wrapperLocalDto.ToString('yyyy-MM-dd HH:mm:ss.fff zzz'))
        ("WrapperStartedUTC   : {0}" -f $StartedUtc.ToString('yyyy-MM-dd HH:mm:ss.fffZ'))
        ("TraceStoppedLocal   : {0}" -f $stoppedLocalDto.ToString('yyyy-MM-dd HH:mm:ss.fff zzz'))
        ("TraceStoppedUTC     : {0}" -f $stoppedUtc.ToString('yyyy-MM-dd HH:mm:ss.fffZ'))
        ("EventRecordID       : {0}" -f $Info.RecordId)
        ("EventChannel        : {0}" -f $Info.Channel)
        ("EventID             : {0}" -f $Info.EventId)
        ("Status              : {0}" -f $Info.Status)
        ("SubStatus           : {0}" -f $Info.SubStatus)
        ("LogonType           : {0}" -f $Info.LogonType)
        ("TargetUserName      : {0}" -f $Info.User)
        ("CallerProcessName   : {0}" -f $Info.Process)
        ("DryRun              : {0}" -f $script:IsDryRun)
    ) -join "`r`n"

    $failureFileAuthLogs = Join-Path $AuthLogsDir 'FAILURE-TIME.txt'
    $failureFileRoot     = Join-Path $AuthPath 'FAILURE-TIME.txt'
    [System.IO.File]::WriteAllText($failureFileAuthLogs, ($report + "`r`n"), $script:Utf8WithBom)
    [System.IO.File]::WriteAllText($failureFileRoot, ($report + "`r`n"), $script:Utf8WithBom)
    Write-TraceLog -Message ("Wrote FAILURE-TIME.txt to '{0}' and '{1}'." -f $failureFileRoot, $failureFileAuthLogs)
    return $eventLocal
}

function Disable-AutoStopTask {
    <#
    .SYNOPSIS
        Disables the scheduled task so it does not fire again (Disable-ScheduledTask, then schtasks.exe fallback).
    .DESCRIPTION
        With dry-run active the task is left enabled and the intended action is only logged.
    .PARAMETER TaskName
        Task name under the root folder.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$TaskName
    )
    if ($script:IsDryRun) {
        Write-TraceLog -Level 'DRYRUN' -Message ("Would disable scheduled task '\{0}' via Disable-ScheduledTask." -f $TaskName)
        return
    }
    try {
        [void](Disable-ScheduledTask -TaskName $TaskName -TaskPath '\' -ErrorAction Stop)
        Write-TraceLog -Message ("Disabled scheduled task '\{0}'." -f $TaskName)
    }
    catch {
        Write-TraceLog -Level 'WARN' -Message ("Disable-ScheduledTask failed ({0}); attempting schtasks.exe fallback." -f $_.Exception.Message)
        $schtasksExe = Join-Path $env:SystemRoot 'System32\schtasks.exe'
        $sch = Invoke-NativeCommand -FilePath $schtasksExe -ArgumentList @('/Change', '/TN', ("\{0}" -f $TaskName), '/Disable')
        if ($sch.ExitCode -eq 0) {
            Write-TraceLog -Message ("Disabled scheduled task '\{0}' via schtasks.exe." -f $TaskName)
        }
        else {
            Write-TraceLog -Level 'ERROR' -Message ("Could not disable scheduled task '\{0}': {1}" -f $TaskName, ($sch.Output -join ' '))
        }
    }
}

function New-AuthLogsArchive {
    <#
    .SYNOPSIS
        Creates authlogs-YYYYMMDD-HHMMSS.zip next to authlogs with a streaming ZIP64-capable writer.
    .DESCRIPTION
        Uses System.IO.Compression instead of Compress-Archive (2 GB limit). Skips the archive and leaves
        the raw folder intact unless free space exceeds the raw size plus 256 MB. Files that cannot be read
        are skipped with a WARN log and listed in authlogs/_ZIP-SKIPPED-FILES.txt inside the archive; the
        archive is discarded when no file could be archived at all.
    .PARAMETER AuthPath
        Folder that receives the archive.
    .PARAMETER AuthLogsDir
        Folder to archive.
    .PARAMETER EventLocalTime
        Local failure time used for the archive name stamp.
    .OUTPUTS
        System.String. Path of the created archive, or $null when none was created.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$AuthPath,
        [Parameter(Mandatory = $true)] [string]$AuthLogsDir,
        [Parameter(Mandatory = $true)] [DateTime]$EventLocalTime
    )
    $zipStamp = $EventLocalTime.ToString('yyyyMMdd-HHmmss')
    $zipPath  = Join-Path $AuthPath ("authlogs-{0}.zip" -f $zipStamp)
    if (Test-Path -LiteralPath $zipPath -PathType Leaf) {
        $zipPath = Join-Path $AuthPath ("authlogs-{0}-{1}.zip" -f $zipStamp, $PID)
    }

    $filesToZip = @(Get-ChildItem -LiteralPath $AuthLogsDir -Recurse -File -Force -ErrorAction Stop)
    $rawBytes   = [int64]0
    foreach ($f in $filesToZip) { $rawBytes += [int64]$f.Length }
    $rawMB = [Math]::Round(($rawBytes / 1MB), 2)

    $driveRoot = [System.IO.Path]::GetPathRoot($AuthPath)
    $freeBytes = [int64]::MaxValue
    try {
        $driveInfo = New-Object System.IO.DriveInfo($driveRoot)
        $freeBytes = [int64]$driveInfo.AvailableFreeSpace
    }
    catch {
        $null = $_
    }

    $minFreeBytes = $rawBytes + 268435456L # ETL data can be incompressible under Fastest, so reserve raw size + 256 MB
    if ($freeBytes -lt $minFreeBytes) {
        $freeMB = [Math]::Round(($freeBytes / 1MB), 2)
        Write-TraceLog -Level 'WARN' -Message ("Insufficient free space ({0} MB free on {1}) to safely zip '{2}' ({3} MB raw). Leaving raw authlogs folder intact for manual archiving." -f $freeMB, $driveRoot, $AuthLogsDir, $rawMB)
        return $null
    }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    Write-TraceLog -Message ("Creating ZIP64 archive '{0}' from {1} file(s) ({2} MB raw)..." -f $zipPath, $filesToZip.Count, $rawMB)
    $zipSucceeded = $false
    $zipStream    = $null
    $zipArchive   = $null
    $basePrefix   = $AuthLogsDir.TrimEnd('\') + '\'
    $buffer       = New-Object byte[](1048576)
    $skippedFiles = @()
    $archivedCount = 0

    try {
        $zipStream  = New-Object System.IO.FileStream($zipPath, [System.IO.FileMode]::CreateNew, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
        $zipArchive = New-Object System.IO.Compression.ZipArchive($zipStream, [System.IO.Compression.ZipArchiveMode]::Create, $false)

        foreach ($item in $filesToZip) {
            $relPath = $item.FullName
            if ($relPath.StartsWith($basePrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                $relPath = $relPath.Substring($basePrefix.Length)
            }
            else {
                $relPath = $item.Name
            }
            $entryName = ('authlogs/' + ($relPath -replace '\\', '/'))

            # Open the source first so an unreadable or locked file never leaves an empty corrupt entry
            $inStream = $null
            try {
                $inStream = New-Object System.IO.FileStream($item.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            }
            catch {
                Write-TraceLog -Level 'WARN' -Message ("Skipped '{0}' while zipping (cannot read): {1}" -f $item.FullName, $_.Exception.Message)
                $skippedFiles += $item.FullName
                continue
            }
            $outStream = $null
            try {
                $entry = $zipArchive.CreateEntry($entryName, [System.IO.Compression.CompressionLevel]::Fastest)
                $entry.LastWriteTime = New-Object System.DateTimeOffset($item.LastWriteTime)
                $outStream = $entry.Open()
                while (($bytesRead = $inStream.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    $outStream.Write($buffer, 0, $bytesRead)
                }
                $archivedCount++
            }
            catch {
                Write-TraceLog -Level 'WARN' -Message ("Only partially archived '{0}' while zipping: {1}" -f $item.FullName, $_.Exception.Message)
                $skippedFiles += ($item.FullName + ' (partially archived)')
            }
            finally {
                if ($null -ne $outStream) { $outStream.Dispose() }
                $inStream.Dispose()
            }
        }

        if ($skippedFiles.Count -gt 0) {
            $noteEntry  = $zipArchive.CreateEntry('authlogs/_ZIP-SKIPPED-FILES.txt', [System.IO.Compression.CompressionLevel]::Fastest)
            $noteWriter = New-Object System.IO.StreamWriter($noteEntry.Open(), $script:Utf8NoBom)
            try { $noteWriter.Write(("Files that could not be fully archived:`r`n" + ($skippedFiles -join "`r`n") + "`r`n")) } finally { $noteWriter.Dispose() }
        }
        if ($archivedCount -eq 0) {
            throw 'No file could be read, so the archive would be empty.'
        }

        $zipArchive.Dispose()
        $zipArchive = $null
        $zipStream.Dispose()
        $zipStream  = $null
        $zipSucceeded = $true
    }
    catch {
        Write-TraceLog -Level 'ERROR' -Message ("ZIP archive creation failed ({0}). Raw logs remain intact in '{1}'." -f $_.Exception.Message, $AuthLogsDir)
    }
    finally {
        if ($null -ne $zipArchive) { try { $zipArchive.Dispose() } catch { $null = $_ } }
        if ($null -ne $zipStream)  { try { $zipStream.Dispose() }  catch { $null = $_ } }
    }

    if ($zipSucceeded -and (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        $zipMB = [Math]::Round(((Get-Item -LiteralPath $zipPath).Length / 1MB), 2)
        Write-TraceLog -Message ("Archive created successfully: '{0}' ({1} MB compressed from {2} MB raw)." -f $zipPath, $zipMB, $rawMB)
        return $zipPath
    }
    if (Test-Path -LiteralPath $zipPath -PathType Leaf) {
        try { Remove-Item -LiteralPath $zipPath -Force } catch { $null = $_ }
    }
    return $null
}

#endregion Helpers

function Invoke-AutoStopFailureMain {
    <#
    .SYNOPSIS
        Orchestrates the stop-and-collect flow and records the process exit code in $script:ExitCode.
    .DESCRIPTION
        Takes the mutex, ignores repeat triggers through the flag file (AutoStopTrace.dryrun.flag for
        dry runs), stops the trace, writes the flag, exports event logs, writes FAILURE-TIME.txt,
        disables the task and archives authlogs. Each step is isolated so a failure never skips the next.
    .PARAMETER AuthPath
        Folder with the Auth scripts and authlogs.
    .PARAMETER StatusCode
        Target NTSTATUS (normalized with fallback).
    .PARAMETER TaskName
        Scheduled task to disable.
    .PARAMETER EventRecordId
        Task value query EventRecordID.
    .PARAMETER EventTimeUtc
        Task value query EventTimeUTC.
    .PARAMETER LogonType
        Task value query LogonType.
    .PARAMETER EventChannel
        Task value query EventChannel.
    .PARAMETER EventId
        Task value query EventId.
    .PARAMETER DryRunMode
        $true to rehearse without stopping the trace or touching the task.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter()] [string]$AuthPath,
        [Parameter()] [string]$StatusCode,
        [Parameter()] [string]$TaskName,
        [Parameter()] [string]$EventRecordId,
        [Parameter()] [string]$EventTimeUtc,
        [Parameter()] [string]$LogonType,
        [Parameter()] [string]$EventChannel,
        [Parameter()] [string]$EventId,
        [Parameter()] [bool]$DryRunMode
    )
    $scriptStartedUtc = [DateTime]::UtcNow
    $script:IsDryRun  = $DryRunMode
    $script:ExitCode  = 0

    if ([string]::IsNullOrWhiteSpace($AuthPath)) {
        $AuthPath = (Get-Location).Path
    }
    $AuthPath = [System.IO.Path]::GetFullPath($AuthPath)
    if ($AuthPath.Length -gt 3) {
        $AuthPath = $AuthPath.TrimEnd('\')
    }
    if (-not (Test-Path -LiteralPath $AuthPath -PathType Container)) {
        throw "AuthPath directory does not exist: $AuthPath"
    }

    $script:LogFile = Join-Path $AuthPath 'AutoStopTrace.log'
    $stopOutputFile = Join-Path $AuthPath 'AutoStopTrace-stop-auth.log'
    $flagName       = 'AutoStopTrace.triggered.flag'
    if ($script:IsDryRun) { $flagName = 'AutoStopTrace.dryrun.flag' }
    $flagFile       = Join-Path $AuthPath $flagName

    $statusResult = Get-SafeNormalizedStatus -StatusCode $StatusCode
    $normalizedStatus = [string]$statusResult.Value
    if ($statusResult.IsFallback) {
        Write-TraceLog -Level 'WARN' -Message ("StatusCode '{0}' is not a valid 8-digit hex NTSTATUS; using fallback '{1}' so trace shutdown is never aborted." -f $StatusCode, $normalizedStatus)
    }

    if (-not $script:IsDryRun -and -not (Test-IsAdministrator)) {
        Write-TraceLog -Level 'ERROR' -Message 'Stop-OnFailure.ps1 must run elevated (Administrator or SYSTEM) unless -DryRun is specified.'
        $script:ExitCode = 1
        return
    }

    $mutex         = $null
    $mutexAcquired = $false
    try {
        $mutexSuffix = $normalizedStatus.Substring(2).ToUpperInvariant()
        $mutexName   = 'Global\AutoStopTrace_' + $mutexSuffix
        try {
            $mutex = New-Object System.Threading.Mutex($false, $mutexName)
        }
        catch [System.UnauthorizedAccessException] {
            $mutexName = 'Local\AutoStopTrace_' + $mutexSuffix
            $mutex = New-Object System.Threading.Mutex($false, $mutexName)
        }

        try {
            $mutexAcquired = $mutex.WaitOne(0, $false)
        }
        catch [System.Threading.AbandonedMutexException] {
            $mutexAcquired = $true
            Write-TraceLog -Level 'WARN' -Message ("Recovered abandoned mutex '{0}'." -f $mutexName)
        }

        if (-not $mutexAcquired) {
            Write-TraceLog -Level 'WARN' -Message ("Another Stop-OnFailure.ps1 instance is already running (mutex '{0}' busy). Exiting." -f $mutexName)
            return
        }

        if (Test-Path -LiteralPath $flagFile -PathType Leaf) {
            Write-TraceLog -Message ("Trigger flag already exists ('{0}'). Trace stop already ran; ignoring repeat trigger (RecordId='{1}', LogonType='{2}', Channel='{3}', EventId='{4}')." -f $flagFile, $EventRecordId, $LogonType, $EventChannel, $EventId)
            return
        }

        Write-TraceLog -Message ("Stop-OnFailure.ps1 triggered (PID={0}, DryRun={1}, AuthPath='{2}', Status='{3}', RecordId='{4}', EventTimeUtc='{5}', LogonType='{6}', Channel='{7}', EventId='{8}')." -f $PID, $script:IsDryRun, $AuthPath, $normalizedStatus, $EventRecordId, $EventTimeUtc, $LogonType, $EventChannel, $EventId)

        # Resolve failure event metadata before stopping traces. Each step below is isolated so one
        # failure can never skip the remaining shutdown, evidence and archive steps.
        $info = $null
        try {
            $info = Resolve-FailureEventInfo -NormalizedStatus $normalizedStatus -EventRecordId $EventRecordId -EventTimeUtc $EventTimeUtc -LogonType $LogonType -EventChannel $EventChannel -EventId $EventId -StartedUtc $scriptStartedUtc -SkipLiveLookup:$script:IsDryRun
        }
        catch {
            Write-TraceLog -Level 'ERROR' -Message ("Resolving failure metadata failed: {0}" -f $_.Exception.Message)
        }

        try {
            Invoke-StopAuthScript -AuthPath $AuthPath -OutputFile $stopOutputFile
        }
        catch {
            Write-TraceLog -Level 'ERROR' -Message ("stop-auth.ps1 step failed: {0}" -f $_.Exception.Message)
        }

        if (-not $script:IsDryRun) {
            try { Stop-ResidualAuthSession } catch { Write-TraceLog -Level 'ERROR' -Message ("Residual session stop failed: {0}" -f $_.Exception.Message) }
        }

        # Commit the flag only after the stop sequence ran, so a failed attempt can still be retried
        $flagContent = @(
            ("TriggeredUTC={0}" -f $scriptStartedUtc.ToString('yyyy-MM-ddTHH:mm:ss.fffZ'))
            ("PID={0}" -f $PID)
            ("StatusCode={0}" -f $normalizedStatus)
            ("EventRecordId={0}" -f $EventRecordId)
            ("EventTimeUtc={0}" -f $EventTimeUtc)
            ("LogonType={0}" -f $LogonType)
            ("EventChannel={0}" -f $EventChannel)
            ("EventId={0}" -f $EventId)
            ("DryRun={0}" -f $script:IsDryRun)
        ) -join "`r`n"
        try {
            [System.IO.File]::WriteAllText($flagFile, ($flagContent + "`r`n"), $script:Utf8WithBom)
        }
        catch {
            Write-TraceLog -Level 'ERROR' -Message ("Could not write trigger flag '{0}': {1}" -f $flagFile, $_.Exception.Message)
        }

        $authLogsDir = Join-Path $AuthPath 'authlogs'
        $eventLocal  = $scriptStartedUtc.ToLocalTime()
        try {
            if (-not (Test-Path -LiteralPath $authLogsDir -PathType Container)) {
                [void](New-Item -ItemType Directory -Path $authLogsDir -Force)
                Write-TraceLog -Level 'WARN' -Message ("Created missing authlogs directory at '{0}'." -f $authLogsDir)
            }
            Export-FailureEventLog -AuthLogsDir $authLogsDir
            if ($null -eq $info) {
                $info = Resolve-FailureEventInfo -NormalizedStatus $normalizedStatus -StartedUtc $scriptStartedUtc -SkipLiveLookup
            }
            $eventLocal = Write-FailureTimeReport -Info $info -AuthPath $AuthPath -AuthLogsDir $authLogsDir -StartedUtc $scriptStartedUtc -TargetStatus $normalizedStatus
        }
        catch {
            Write-TraceLog -Level 'ERROR' -Message ("Evidence export or FAILURE-TIME report failed: {0}" -f $_.Exception.Message)
        }

        try { Disable-AutoStopTask -TaskName $TaskName } catch { Write-TraceLog -Level 'ERROR' -Message ("Disabling the scheduled task failed: {0}" -f $_.Exception.Message) }

        try {
            [void](New-AuthLogsArchive -AuthPath $AuthPath -AuthLogsDir $authLogsDir -EventLocalTime $eventLocal)
        }
        catch {
            Write-TraceLog -Level 'ERROR' -Message ("Archive step failed: {0}" -f $_.Exception.Message)
        }

        Write-TraceLog -Message 'Stop-OnFailure.ps1 completed.'
    }
    finally {
        if ($mutexAcquired -and $null -ne $mutex) {
            try { $mutex.ReleaseMutex() } catch { $null = $_ }
        }
        if ($null -ne $mutex) {
            $mutex.Dispose()
        }
    }
}

Invoke-AutoStopFailureMain -AuthPath $AuthPath -StatusCode $StatusCode -TaskName $TaskName -EventRecordId $EventRecordId -EventTimeUtc $EventTimeUtc -LogonType $LogonType -EventChannel $EventChannel -EventId $EventId -DryRunMode ([bool]$DryRun.IsPresent)
exit $script:ExitCode
