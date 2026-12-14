<#
.SYNOPSIS
    Installs the event-triggered auto-stop scheduled task and starts the Microsoft Auth circular
    ETW trace so an intermittent authentication failure (default 0xC00000BB) is captured.

.DESCRIPTION
    Provisions the Microsoft Auth scripts (optional download or offline Auth.zip), registers a SYSTEM
    scheduled task and starts start-auth.ps1 in circular mode:

      1. Validates parameters, normalizes -StatusCode to lowercase 0xhhhhhhhh (required because the
         Windows Event Log XPath string comparison is case-sensitive) and checks elevation unless
         -WhatIf is used.
      2. Protects existing evidence: if an auth_NGC ETW session, an auth_NGC AutoLogger or
         AuthPath\authlogs exists, the installer stops before downloading or changing anything unless
         -Force is set. With -Force it first disables the existing task, stops the old trace
         (stop-auth.ps1, residual auth_* sessions and AutoLoggers), renames authlogs to
         authlogs-previous-<yyyyMMdd-HHmmss> (start-auth.ps1 would delete it) and removes the old
         trigger flag, and only then downloads, copies and registers anything.
      3. Restricts AuthPath to SYSTEM and Administrators (inheritance disabled) because a SYSTEM task
         runs the scripts stored there, then provisions start-auth.ps1, stop-auth.ps1 and TSS_AUT.psm1
         with -DownloadAuthScripts (https://aka.ms/authscripts) or -AuthZipPath (offline Auth.zip). The
         ZIP is validated (PK header) and only those three files are extracted (Zip-Slip protected).
      4. Warns when free disk space is below 20 GB, disables -whfb on Domain Controllers, copies the
         toolkit files into AuthPath and unblocks scripts.
      5. Registers a SYSTEM task triggered by Security Event 4625 (Status or SubStatus equals the target,
         LogonType 7 and by default 2) and, by default, by HelloForBusiness/Operational Event 7001
         (AuthenticationErrorStatus or AuthenticationErrorSubStatus equals the target).
      6. Starts start-auth.ps1 non-interactively (-circular -etwsize -netshsize -accepteula, plus -whfb
         and -persist unless skipped or requested) and verifies the auth_NGC collector with logman.

    -WhatIf previews every step without network, file system or task changes and also works against an
    AuthPath that does not exist yet when -DownloadAuthScripts or -AuthZipPath is used.

.PARAMETER AuthPath
    Working folder for the Auth scripts, logs and toolkit files. Drive roots are rejected. Default C:\ms.

.PARAMETER DownloadAuthScripts
    Downloads Auth.zip from -AuthScriptsUrl into AuthPath\Auth.zip and extracts start-auth.ps1,
    stop-auth.ps1 and TSS_AUT.psm1 into AuthPath.

.PARAMETER AuthScriptsUrl
    HTTPS source used with -DownloadAuthScripts. Default https://aka.ms/authscripts.

.PARAMETER AuthZipPath
    Local, pre-downloaded Auth.zip to extract into AuthPath (offline or jump-host deployment). Cannot be
    combined with -DownloadAuthScripts.

.PARAMETER DownloadTimeoutSeconds
    HTTP timeout (10-600 seconds) used with -DownloadAuthScripts. Default 120.

.PARAMETER StatusCode
    Target NTSTATUS, 8 hex digits with or without 0x (for example 0xc00000bb, 0xC0000380, c000040c).
    Matched against Status and SubStatus. Default 0xc00000bb.

.PARAMETER EtwSizeMB
    Circular ETW size per collector in MB (256-8192, the limit Auth.zip enforces). Default 2048.

.PARAMETER NetshSizeMB
    Nettrace.etl maximum size in MB (512-8192). Default 2048.

.PARAMETER SkipWhfb
    Omits -whfb (Windows Hello for Business tracing), which is passed to start-auth.ps1 by default.
    -whfb is always omitted on Domain Controllers.

.PARAMETER SkipLogonType2
    Triggers on LogonType 7 (unlock) only. By default LogonType 2 (interactive) is matched as well.

.PARAMETER SkipHfb7001
    Subscribes to Security Event 4625 only. By default HelloForBusiness/Operational Event 7001 is
    matched as well.

.PARAMETER Persist
    Passes -persist to start-auth.ps1 (AutoLogger) so tracing survives a reboot; reboot once afterwards.

.PARAMETER TaskName
    Scheduled task name. When not supplied it is derived from the status code, for example
    AuthTrace-AutoStop-0xC00000BB or AuthTrace-AutoStop-0xC0000380.

.PARAMETER Force
    Allows restarting over an active trace, AutoLogger or existing authlogs folder. Before anything is
    downloaded or started it disables the old task, stops the old trace, renames authlogs to
    authlogs-previous-<yyyyMMdd-HHmmss>, clears the previous trigger flag and re-downloads the Auth
    scripts even when present.

.INPUTS
    None. You cannot pipe objects to Install-AutoStopTrace.ps1.

.OUTPUTS
    System.Management.Automation.PSCustomObject. Summary with TaskName, StatusCode, AuthPath,
    AuthScriptsSource, trigger XPath, sizes and the WhatIf flag. A console summary is also written.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1 -DownloadAuthScripts

    One-command online install into C:\ms.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1 -AuthZipPath D:\drop\Auth.zip -StatusCode 0xC0000380

    Offline install for a custom status or substatus.

.EXAMPLE
    .\Install-AutoStopTrace.ps1 -DownloadAuthScripts -AuthPath D:\ms -WhatIf

    Previews the installation without any change.

.NOTES
    Windows PowerShell 5.1. Requires an elevated prompt unless -WhatIf is used. Sample proof-of-concept
    code provided AS IS; see README.md.

.LINK
    https://aka.ms/authscripts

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
    [switch]$DownloadAuthScripts,

    [Parameter()]
    [string]$AuthScriptsUrl = 'https://aka.ms/authscripts',

    [Parameter()]
    [string]$AuthZipPath = '',

    [Parameter()]
    [ValidateRange(10, 600)]
    [int]$DownloadTimeoutSeconds = 120,

    [Parameter()]
    [string]$StatusCode = '0xc00000bb',

    [Parameter()]
    [ValidateRange(256, 8192)]
    [int]$EtwSizeMB = 2048,

    [Parameter()]
    [ValidateRange(512, 8192)]
    [int]$NetshSizeMB = 2048,

    [Parameter()]
    [switch]$SkipWhfb,

    [Parameter()]
    [switch]$SkipLogonType2,

    [Parameter()]
    [switch]$SkipHfb7001,

    [Parameter()]
    [switch]$Persist,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$TaskName = 'AuthTrace-AutoStop-0xC00000BB',

    [Parameter()]
    [switch]$Force
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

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

function Test-AuthScriptsPresent {
    <#
    .SYNOPSIS
        Returns $true only when start-auth.ps1, stop-auth.ps1 and TSS_AUT.psm1 exist as non-empty files.
    .DESCRIPTION
        Used before and after provisioning to confirm the Microsoft Auth scripts are usable.
    .PARAMETER DirectoryPath
        Folder to inspect.
    .OUTPUTS
        System.Boolean
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath
    )
    if (-not (Test-Path -LiteralPath $DirectoryPath -PathType Container)) {
        return $false
    }
    foreach ($name in @('start-auth.ps1', 'stop-auth.ps1', 'TSS_AUT.psm1')) {
        $file = Join-Path $DirectoryPath $name
        if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { return $false }
        if ((Get-Item -LiteralPath $file).Length -le 0) { return $false }
    }
    return $true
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

function Invoke-AuthScriptsDownload {
    <#
    .SYNOPSIS
        Downloads Auth.zip over HTTPS, verifies the ZIP header and moves it into place atomically.
    .DESCRIPTION
        Enables TLS 1.2, authenticates to a corporate proxy with the current credentials, downloads to a
        temporary file and rejects anything that does not start with PK 03 04 (for example a proxy HTML
        login page).
    .PARAMETER Uri
        HTTPS source URL.
    .PARAMETER DestinationZipPath
        Final path of the ZIP file. The parent folder must exist.
    .PARAMETER TimeoutSeconds
        HTTP timeout in seconds.
    .OUTPUTS
        System.Management.Automation.PSCustomObject with ZipPath, SizeBytes, Sha256 and SourceUri.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter(Mandatory = $true)]
        [string]$DestinationZipPath,

        [Parameter()]
        [int]$TimeoutSeconds = 120
    )
    $parsedUri = $null
    if (-not [System.Uri]::TryCreate($Uri, [System.UriKind]::Absolute, [ref]$parsedUri) -or $parsedUri.Scheme -ne 'https') {
        throw ("Download URL '{0}' is not a valid absolute https:// URL." -f $Uri)
    }

    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $proxy = [System.Net.WebRequest]::DefaultWebProxy
    if ($null -ne $proxy) {
        $proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    }

    $tempFile = $DestinationZipPath + ".download.$PID.tmp"
    try {
        Invoke-WebRequest -Uri $Uri -OutFile $tempFile -UseBasicParsing -TimeoutSec $TimeoutSeconds -ErrorAction Stop

        $tempInfo = Get-Item -LiteralPath $tempFile -ErrorAction Stop
        if ($tempInfo.Length -lt 4) {
            throw ("Downloaded file from '{0}' is only {1} byte(s); expected a ZIP archive." -f $Uri, $tempInfo.Length)
        }
        $header = New-Object byte[](4)
        $stream = [System.IO.File]::OpenRead($tempFile)
        try {
            [void]$stream.Read($header, 0, 4)
        }
        finally {
            $stream.Dispose()
        }
        if ($header[0] -ne 0x50 -or $header[1] -ne 0x4B -or $header[2] -ne 0x03 -or $header[3] -ne 0x04) {
            throw ("Downloaded file from '{0}' is not a ZIP archive (missing PK header). A proxy or captive portal may have returned an HTML page; download Auth.zip manually and use -AuthZipPath." -f $Uri)
        }

        Move-Item -LiteralPath $tempFile -Destination $DestinationZipPath -Force
        $hash = Get-FileHash -LiteralPath $DestinationZipPath -Algorithm SHA256
        return [pscustomobject]@{
            ZipPath   = $DestinationZipPath
            SizeBytes = [int64](Get-Item -LiteralPath $DestinationZipPath).Length
            Sha256    = $hash.Hash
            SourceUri = $Uri
        }
    }
    finally {
        if (Test-Path -LiteralPath $tempFile -PathType Leaf) {
            Remove-Item -LiteralPath $tempFile -Force -ErrorAction SilentlyContinue
        }
    }
}

function Expand-AuthScriptsArchive {
    <#
    .SYNOPSIS
        Extracts only start-auth.ps1, stop-auth.ps1 and TSS_AUT.psm1 from an Auth.zip.
    .DESCRIPTION
        Rejects any entry with a rooted path or a .. segment (Zip-Slip protection). The three files are
        located at the archive root or inside a single top-level folder (for example Auth\start-auth.ps1)
        and must each exist exactly once. Nothing is written until all three were found, and no other
        archive entry is ever extracted.
    .PARAMETER ZipPath
        Path of the ZIP archive.
    .PARAMETER DestinationPath
        Target folder (created when missing, only after validation succeeded).
    .OUTPUTS
        System.Management.Automation.PSCustomObject with ExtractedFiles (string[]) and EntryCount (int).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $required = @('start-auth.ps1', 'stop-auth.ps1', 'TSS_AUT.psm1')
    $archive  = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    try {
        $files = @()
        foreach ($entry in $archive.Entries) {
            $path = ([string]$entry.FullName) -replace '\\', '/'
            if ($path -match '^(/|[A-Za-z]:)' -or (@($path.Split('/')) -contains '..')) {
                throw ("Archive entry '{0}' attempts path traversal and was rejected (Zip-Slip protection)." -f $entry.FullName)
            }
            if (-not $path.EndsWith('/')) { $files += [pscustomobject]@{ Entry = $entry; Path = $path } }
        }

        # Scripts live at the archive root or inside the one top-level folder that holds them
        $prefix = ''
        if (@($files | Where-Object { $_.Path -ieq 'start-auth.ps1' }).Count -eq 0) {
            $folders = @($files | Where-Object { $_.Path.Contains('/') } | ForEach-Object { $_.Path.Split('/')[0] } | Sort-Object -Unique)
            if ($folders.Count -eq 1) { $prefix = $folders[0] + '/' }
        }
        $selected = @()
        foreach ($name in $required) {
            $hits = @($files | Where-Object { $_.Path -ieq ($prefix + $name) })
            if ($hits.Count -ne 1) {
                throw ("Archive '{0}' must contain '{1}' exactly once at its root or in a single top-level folder (found {2}). Nothing was extracted." -f $ZipPath, $name, $hits.Count)
            }
            $selected += [pscustomobject]@{ Name = $name; Entry = $hits[0].Entry }
        }

        [void][System.IO.Directory]::CreateDirectory($DestinationPath)
        foreach ($item in $selected) {
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($item.Entry, (Join-Path $DestinationPath $item.Name), $true)
        }
        if (-not (Test-AuthScriptsPresent -DirectoryPath $DestinationPath)) {
            throw ("After extraction '{0}' is still missing start-auth.ps1, stop-auth.ps1 or TSS_AUT.psm1 (or one is empty)." -f $DestinationPath)
        }
        return [pscustomobject]@{ ExtractedFiles = @($required); EntryCount = [int]$selected.Count }
    }
    finally {
        $archive.Dispose()
    }
}

function Protect-AuthDirectoryAcl {
    <#
    .SYNOPSIS
        Restricts a folder DACL to SYSTEM and Administrators (full control, inheritance disabled).
    .DESCRIPTION
        The SYSTEM scheduled task runs scripts from this folder, so non-admin write access would be a
        privilege escalation path. Reads and writes only AccessControlSections.Access via DirectoryInfo
        (avoiding Set-Acl owner writes that require SeRestorePrivilege) using well-known SIDs S-1-5-18
        and S-1-5-32-544 (language neutral).
    .PARAMETER DirectoryPath
        Existing folder to protect.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath
    )
    $systemSid = New-Object System.Security.Principal.SecurityIdentifier([System.Security.Principal.WellKnownSidType]::LocalSystemSid, $null)
    $adminsSid = New-Object System.Security.Principal.SecurityIdentifier([System.Security.Principal.WellKnownSidType]::BuiltinAdministratorsSid, $null)

    $dirInfo = New-Object System.IO.DirectoryInfo($DirectoryPath)
    $acl     = $dirInfo.GetAccessControl([System.Security.AccessControl.AccessControlSections]::Access)
    $acl.SetAccessRuleProtection($true, $false)
    foreach ($existing in @($acl.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier]))) {
        if ($existing.IdentityReference.Value -ne $systemSid.Value -and $existing.IdentityReference.Value -ne $adminsSid.Value) {
            $acl.PurgeAccessRules($existing.IdentityReference)
        }
    }
    foreach ($sid in @($systemSid, $adminsSid)) {
        $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule($sid, [System.Security.AccessControl.FileSystemRights]::FullControl, 'ContainerInherit, ObjectInherit', 'None', 'Allow')))
    }
    $dirInfo.SetAccessControl($acl)
}

function Remove-ResidualAuthTrace {
    <#
    .SYNOPSIS
        Stops every auth_* ETW session and deletes every auth_* AutoLogger definition.
    .DESCRIPTION
        ETW sessions are stopped with logman stop -ets. AutoLoggers are enumerated from the Autologger
        registry key and removed with logman delete "autosession\name", falling back to deleting the key.
    .PARAMETER LogmanExe
        Full path of logman.exe.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LogmanExe
    )
    $ets = Invoke-NativeCommand -FilePath $LogmanExe -ArgumentList @('query', '-ets')
    foreach ($line in $ets.Output) {
        if ($line -match '^\s*(auth_[A-Za-z0-9_]+)\s+') {
            [void](Invoke-NativeCommand -FilePath $LogmanExe -ArgumentList @('stop', $Matches[1], '-ets'))
            Write-Host ("Stopped residual ETW session '{0}'." -f $Matches[1])
        }
    }
    $root = 'HKLM:\SYSTEM\CurrentControlSet\Control\WMI\Autologger'
    foreach ($key in @(Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^auth_[A-Za-z0-9_]+$' })) {
        $deleted = Invoke-NativeCommand -FilePath $LogmanExe -ArgumentList @('delete', ('autosession\' + $key.PSChildName))
        if ($deleted.ExitCode -ne 0) {
            Remove-Item -LiteralPath $key.PSPath -Recurse -Force -ErrorAction SilentlyContinue
        }
        Write-Host ("Removed residual AutoLogger '{0}'." -f $key.PSChildName)
    }
}

function New-AutoStopSubscriptionXml {
    <#
    .SYNOPSIS
        Builds the Windows Event Log QueryList used as the scheduled task event subscription.
    .DESCRIPTION
        Matches the target code on Status and SubStatus (Security 4625) and on AuthenticationErrorStatus
        and AuthenticationErrorSubStatus (HelloForBusiness 7001). The status must already be normalized
        to lowercase 0xhhhhhhhh.
    .PARAMETER NormalizedStatus
        Lowercase 0xhhhhhhhh status.
    .PARAMETER IncludeLogonType2
        Also match LogonType 2 in addition to 7.
    .PARAMETER IncludeHfb7001
        Add the HelloForBusiness/Operational Event 7001 query.
    .OUTPUTS
        System.Management.Automation.PSCustomObject with SubscriptionXml, SecurityXPath and HfbXPath.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$NormalizedStatus,

        [Parameter()]
        [bool]$IncludeLogonType2 = $true,

        [Parameter()]
        [bool]$IncludeHfb7001 = $true
    )
    if ($NormalizedStatus -cnotmatch '^0x[0-9a-f]{8}$') {
        throw ("NormalizedStatus '{0}' must be lowercase 0xhhhhhhhh (use Format-NormalizedHexStatus first)." -f $NormalizedStatus)
    }
    $match = "(Data[@Name='Status']='{0}' or Data[@Name='SubStatus']='{0}')" -f $NormalizedStatus
    if ($IncludeLogonType2) {
        $securityXPath = "*[System[EventID=4625]] and *[EventData[{0} and (Data[@Name='LogonType']='7' or Data[@Name='LogonType']='2')]]" -f $match
    }
    else {
        $securityXPath = "*[System[EventID=4625]] and *[EventData[{0} and Data[@Name='LogonType']='7']]" -f $match
    }
    $hfbChannel = 'Microsoft-Windows-HelloForBusiness/Operational'
    $hfbXPath   = "*[System[EventID=7001]] and *[EventData[Data[@Name='AuthenticationErrorStatus']='{0}' or Data[@Name='AuthenticationErrorSubStatus']='{0}']]" -f $NormalizedStatus

    $xml = '<QueryList><Query Id="0" Path="Security"><Select Path="Security">{0}</Select></Query>' -f $securityXPath
    if ($IncludeHfb7001) {
        $xml += ('<Query Id="1" Path="{0}"><Select Path="{0}">{1}</Select></Query>' -f $hfbChannel, $hfbXPath)
    }
    $xml += '</QueryList>'
    return [pscustomobject]@{
        SubscriptionXml = $xml
        SecurityXPath   = $securityXPath
        HfbXPath        = $hfbXPath
    }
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

# 1. Validate parameters
if ($DownloadAuthScripts -and -not [string]::IsNullOrWhiteSpace($AuthZipPath)) {
    throw 'Parameters -DownloadAuthScripts and -AuthZipPath are mutually exclusive. Use one provisioning source.'
}
if ($DownloadAuthScripts) {
    $parsedDownloadUri = $null
    if (-not [System.Uri]::TryCreate($AuthScriptsUrl, [System.UriKind]::Absolute, [ref]$parsedDownloadUri) -or $parsedDownloadUri.Scheme -ne 'https') {
        throw ("-AuthScriptsUrl '{0}' must be an absolute https:// URL." -f $AuthScriptsUrl)
    }
}

$normalizedStatus = Format-NormalizedHexStatus -StatusCode $StatusCode
if (-not $PSBoundParameters.ContainsKey('TaskName')) {
    $TaskName = 'AuthTrace-AutoStop-0x' + $normalizedStatus.Substring(2).ToUpperInvariant()
}

$AuthPath  = [System.IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($AuthPath))
$driveRoot = [System.IO.Path]::GetPathRoot($AuthPath)
if ($AuthPath.TrimEnd('\') -ieq $driveRoot.TrimEnd('\')) {
    throw "AuthPath cannot be a drive root ('$AuthPath'). Use a dedicated folder such as 'C:\ms'."
}
$AuthPath = $AuthPath.TrimEnd('\')

$isWhatIf = [bool]$WhatIfPreference
if (-not $isWhatIf -and -not (Test-IsAdministrator)) {
    throw 'Install-AutoStopTrace.ps1 must be run from an elevated PowerShell prompt (Run as Administrator).'
}

$resolvedZipPath = ''
if (-not [string]::IsNullOrWhiteSpace($AuthZipPath)) {
    try {
        $resolvedZipPath = (Resolve-Path -LiteralPath $AuthZipPath -ErrorAction Stop).ProviderPath
    }
    catch {
        throw ("-AuthZipPath '{0}' was not found." -f $AuthZipPath)
    }
    if (-not (Test-Path -LiteralPath $resolvedZipPath -PathType Leaf)) {
        throw ("-AuthZipPath '{0}' is not a file." -f $AuthZipPath)
    }
}

Write-Host '=== Microsoft Auth Circular Trace + Auto-Stop Installer ===' -ForegroundColor Cyan
Write-Host ("Target Auth folder : {0}" -f $AuthPath)
Write-Host ("Target status      : {0} (Status or SubStatus)" -f $normalizedStatus)
Write-Host ("Circular ETW size  : {0} MB per collector" -f $EtwSizeMB)
Write-Host ("Nettrace.etl size  : {0} MB (netsh trace maxsize)" -f $NetshSizeMB)
Write-Host ("HFB 7001 trigger   : {0}" -f (-not $SkipHfb7001))

$logmanExe   = [System.IO.Path]::Combine($env:SystemRoot, 'System32\logman.exe')
$authLogsDir = Join-Path $AuthPath 'authlogs'
$flagFile    = Join-Path $AuthPath 'AutoStopTrace.triggered.flag'
$autoLoggerKey = 'HKLM:\SYSTEM\CurrentControlSet\Control\WMI\Autologger\auth_NGC'

# 2. Protect existing evidence BEFORE downloading or modifying anything
$ngcRunning       = $false
$autoLoggerExists = $false
if (-not $isWhatIf) {
    $ngcQuery = Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('query', 'auth_NGC', '-ets')
    if ($ngcQuery.ExitCode -eq 0) { $ngcRunning = $true }
    $autoLoggerExists = Test-Path -LiteralPath $autoLoggerKey
}
$authLogsExist = Test-Path -LiteralPath $authLogsDir -PathType Container
if (($ngcRunning -or $autoLoggerExists -or $authLogsExist) -and (-not $Force)) {
    throw ("An active 'auth_NGC' trace or AutoLogger, or an existing '{0}' folder, is already present. Because start-auth.ps1 deletes .\authlogs on startup, move/archive existing logs first or re-run with -Force." -f $authLogsDir)
}

# -Force: retire the previous run BEFORE anything is downloaded, overwritten or started
if ($Force) {
    if ((Get-ScheduledTask -TaskName $TaskName -TaskPath '\' -ErrorAction SilentlyContinue) -and $PSCmdlet.ShouldProcess("\$TaskName", 'Disable existing scheduled task')) {
        [void](Disable-ScheduledTask -TaskName $TaskName -TaskPath '\' -ErrorAction SilentlyContinue)
    }
    if (($ngcRunning -or $autoLoggerExists) -and $PSCmdlet.ShouldProcess('auth_* ETW sessions and AutoLoggers', 'Stop previous Auth trace before restart')) {
        Write-Host 'Stopping previous Auth trace before clean start...' -ForegroundColor Yellow
        $stopFile = Join-Path $AuthPath 'stop-auth.ps1'
        if (Test-Path -LiteralPath $stopFile -PathType Leaf) {
            $psExe = [System.IO.Path]::Combine($env:SystemRoot, 'System32\WindowsPowerShell\v1.0\powershell.exe')
            Push-Location -LiteralPath $AuthPath
            try {
                & $psExe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $stopFile | Out-Host
            }
            catch {
                Write-Warning ("stop-auth.ps1 failed: {0}" -f $_.Exception.Message)
            }
            finally {
                Pop-Location
            }
        }
        Remove-ResidualAuthTrace -LogmanExe $logmanExe
    }
    if ((Test-Path -LiteralPath $authLogsDir -PathType Container)) {
        $archivedLogs = Join-Path $AuthPath ('authlogs-previous-' + [DateTime]::Now.ToString('yyyyMMdd-HHmmss'))
        if ($PSCmdlet.ShouldProcess($authLogsDir, "Rename existing authlogs to '$archivedLogs' (start-auth.ps1 would delete it)")) {
            Move-Item -LiteralPath $authLogsDir -Destination $archivedLogs
            Write-Host ("Previous authlogs preserved as '{0}'." -f $archivedLogs) -ForegroundColor Yellow
        }
    }
    if ((Test-Path -LiteralPath $flagFile -PathType Leaf) -and $PSCmdlet.ShouldProcess($flagFile, 'Remove previous trigger flag')) {
        Remove-Item -LiteralPath $flagFile -Force
    }
}

# 3. Create and lock down AuthPath, then provision the Microsoft Auth scripts
$provisionMode = 'Existing'
if (($DownloadAuthScripts -or $resolvedZipPath -ne '') -and -not (Test-Path -LiteralPath $AuthPath -PathType Container)) {
    if ($PSCmdlet.ShouldProcess($AuthPath, 'Create target Auth directory')) {
        [void][System.IO.Directory]::CreateDirectory($AuthPath)
    }
}
if ((Test-Path -LiteralPath $AuthPath -PathType Container) -and $PSCmdlet.ShouldProcess($AuthPath, 'Restrict directory ACL to SYSTEM and Administrators')) {
    Protect-AuthDirectoryAcl -DirectoryPath $AuthPath
    Write-Host 'Restricted AuthPath ACL to SYSTEM and Administrators.'
}
if ($DownloadAuthScripts) {
    $provisionMode = 'Download'
    if ((Test-AuthScriptsPresent -DirectoryPath $AuthPath) -and (-not $Force)) {
        Write-Host ("Auth scripts are already present in '{0}'; skipping download (use -Force to re-download)." -f $AuthPath)
        $provisionMode = 'Existing'
    }
    elseif ($PSCmdlet.ShouldProcess($AuthPath, "Download Auth.zip from '$AuthScriptsUrl' and extract Microsoft Auth scripts")) {
        Write-Host ("Downloading Auth.zip from {0} ..." -f $AuthScriptsUrl)
        $zipTarget = Join-Path $AuthPath 'Auth.zip'
        $download  = Invoke-AuthScriptsDownload -Uri $AuthScriptsUrl -DestinationZipPath $zipTarget -TimeoutSeconds $DownloadTimeoutSeconds
        Write-Host ("Downloaded {0:N0} bytes to '{1}'" -f $download.SizeBytes, $download.ZipPath)
        Write-Host ("SHA-256            : {0}" -f $download.Sha256)
        $expanded = Expand-AuthScriptsArchive -ZipPath $download.ZipPath -DestinationPath $AuthPath
        Write-Host ("Extracted {0} file(s) into '{1}'." -f $expanded.ExtractedFiles.Count, $AuthPath) -ForegroundColor Green
    }
}
elseif ($resolvedZipPath -ne '') {
    $provisionMode = 'ZipFile'
    if ($PSCmdlet.ShouldProcess($AuthPath, "Extract Auth scripts from '$resolvedZipPath'")) {
        $zipHash  = Get-FileHash -LiteralPath $resolvedZipPath -Algorithm SHA256
        $expanded = Expand-AuthScriptsArchive -ZipPath $resolvedZipPath -DestinationPath $AuthPath
        Write-Host ("SHA-256            : {0}" -f $zipHash.Hash)
        Write-Host ("Extracted {0} file(s) from '{1}' into '{2}'." -f $expanded.ExtractedFiles.Count, $resolvedZipPath, $AuthPath) -ForegroundColor Green
    }
}
else {
    if (-not (Test-Path -LiteralPath $AuthPath -PathType Container)) {
        throw ("Folder '{0}' does not exist. Re-run with -DownloadAuthScripts, or with -AuthZipPath <Auth.zip>, or extract https://aka.ms/authscripts into '{0}' first." -f $AuthPath)
    }
    if (-not (Test-AuthScriptsPresent -DirectoryPath $AuthPath)) {
        throw ("start-auth.ps1, stop-auth.ps1 and TSS_AUT.psm1 were not all found in '{0}'. Re-run with -DownloadAuthScripts or -AuthZipPath <Auth.zip>, or extract https://aka.ms/authscripts into '{0}'." -f $AuthPath)
    }
}

# 4. Disk space, Domain Controller guard, toolkit files
try {
    $driveInfo = New-Object System.IO.DriveInfo($driveRoot)
    $freeGB    = [Math]::Round(($driveInfo.AvailableFreeSpace / 1GB), 2)
    Write-Host ("Free space on {0,-4} : {1} GB" -f $driveRoot, $freeGB)
    if ($freeGB -lt 20) {
        Write-Warning ("Drive {0} has only {1} GB free (< 20 GB recommended). Circular ETW buffers, kernel/netsh traces, and final ZIP creation can use 15-35 GB." -f $driveRoot, $freeGB)
    }
}
catch {
    Write-Warning ("Could not determine free disk space for '{0}': {1}" -f $driveRoot, $_.Exception.Message)
}

# TSS_AUT.psm1 prompts with Read-Host for -whfb on Domain Controllers (ProductType LanmanNT)
$effectiveWhfb = -not $SkipWhfb
if ($effectiveWhfb) {
    try {
        $prodOpts = Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\ProductOptions' -Name 'ProductType' -ErrorAction Stop
        if ($prodOpts.ProductType -eq 'LanmanNT') {
            Write-Warning 'Domain Controller OS detected (ProductType=LanmanNT). Disabling -whfb because TSS_AUT.psm1 prompts interactively with Read-Host on Domain Controllers.'
            $effectiveWhfb = $false
        }
    }
    catch {
        Write-Warning ("Could not query ProductOptions\ProductType ({0}); continuing." -f $_.Exception.Message)
    }
}

$sourceDir    = $PSScriptRoot
$toolkitFiles = @('Install-AutoStopTrace.ps1', 'Stop-OnFailure.ps1', 'Uninstall-AutoStopTrace.ps1', 'AutoStopTrace-TaskTemplate.xml', 'README.md')
if ($sourceDir.TrimEnd('\') -ine $AuthPath) {
    foreach ($tkFile in $toolkitFiles) {
        $srcFile = Join-Path $sourceDir $tkFile
        $dstFile = Join-Path $AuthPath $tkFile
        if (Test-Path -LiteralPath $srcFile -PathType Leaf) {
            if ($PSCmdlet.ShouldProcess($dstFile, "Copy toolkit file '$tkFile'")) {
                Copy-Item -LiteralPath $srcFile -Destination $dstFile -Force
            }
        }
    }
}

$stopWrapperPath = [string](Join-Path $AuthPath 'Stop-OnFailure.ps1')
$templateXmlPath = [string](Join-Path $AuthPath 'AutoStopTrace-TaskTemplate.xml')
if (-not (Test-Path -LiteralPath $stopWrapperPath -PathType Leaf)) {
    $stopWrapperPath = [string](Join-Path $sourceDir 'Stop-OnFailure.ps1')
}
if (-not (Test-Path -LiteralPath $templateXmlPath -PathType Leaf)) {
    $templateXmlPath = [string](Join-Path $sourceDir 'AutoStopTrace-TaskTemplate.xml')
}
if (-not (Test-Path -LiteralPath $templateXmlPath -PathType Leaf)) {
    throw ("Task XML template not found at '{0}'." -f $templateXmlPath)
}
if ((-not $isWhatIf) -and (-not (Test-Path -LiteralPath $stopWrapperPath -PathType Leaf))) {
    throw ("Stop-OnFailure.ps1 not found at '{0}'." -f $stopWrapperPath)
}

if (Test-Path -LiteralPath $AuthPath -PathType Container) {
    if ($PSCmdlet.ShouldProcess($AuthPath, 'Unblock PowerShell scripts and XML files')) {
        Get-ChildItem -LiteralPath $AuthPath -File -Force |
            Where-Object { $_.Extension -in @('.ps1', '.psm1', '.psd1', '.xml') } |
            ForEach-Object { Unblock-File -LiteralPath $_.FullName -ErrorAction SilentlyContinue }
        Write-Host 'Unblocked scripts and XML files in target folder.'
    }
}

# Build subscription and render the Task Scheduler XML from the template
$includeLogonType2 = -not $SkipLogonType2
$includeHfb7001    = -not $SkipHfb7001
$subscription   = New-AutoStopSubscriptionXml -NormalizedStatus $normalizedStatus -IncludeLogonType2 $includeLogonType2 -IncludeHfb7001 $includeHfb7001
$hfbChannelName = 'Microsoft-Windows-HelloForBusiness/Operational'

$xmlDoc = New-Object System.Xml.XmlDocument
$xmlDoc.PreserveWhitespace = $true
$xmlDoc.Load($templateXmlPath)

$nsMgr = New-Object System.Xml.XmlNamespaceManager($xmlDoc.NameTable)
$nsMgr.AddNamespace('t', 'http://schemas.microsoft.com/windows/2004/02/mit/task')

$psExePath   = [System.IO.Path]::Combine($env:SystemRoot, 'System32\WindowsPowerShell\v1.0\powershell.exe')
$taskArgsFmt = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -AuthPath "{1}" -TaskName "{2}" -StatusCode "{3}" -EventRecordId "$(EventRecordID)" -EventTimeUtc "$(EventTimeUTC)" -LogonType "$(LogonType)" -EventChannel "$(EventChannel)" -EventId "$(EventId)"'
$taskArgs    = $taskArgsFmt -f $stopWrapperPath, $AuthPath, $TaskName, $normalizedStatus
$description = 'Automatically stops the circular Microsoft Auth trace when Security Event 4625 logs Status or SubStatus {0} (LogonType 7{1}) or HelloForBusiness/Operational Event 7001 logs AuthenticationErrorStatus or AuthenticationErrorSubStatus {0}.' -f $normalizedStatus, $(if ($includeLogonType2) { ' or 2' } else { '' })

$xmlDoc.SelectSingleNode('//t:RegistrationInfo/t:Description', $nsMgr).InnerText      = [string]$description
$xmlDoc.SelectSingleNode('//t:RegistrationInfo/t:URI', $nsMgr).InnerText              = [string]("\$TaskName")
$xmlDoc.SelectSingleNode('//t:Triggers/t:EventTrigger/t:Subscription', $nsMgr).InnerText = [string]$subscription.SubscriptionXml
$xmlDoc.SelectSingleNode('//t:Actions/t:Exec/t:Command', $nsMgr).InnerText            = [string]$psExePath
$xmlDoc.SelectSingleNode('//t:Actions/t:Exec/t:Arguments', $nsMgr).InnerText          = [string]$taskArgs
$xmlDoc.SelectSingleNode('//t:Actions/t:Exec/t:WorkingDirectory', $nsMgr).InnerText   = [string]$AuthPath

$renderedXmlPath = Join-Path $AuthPath 'AutoStopTrace-RegisteredTask.xml'
$utf8WithBom     = New-Object System.Text.UTF8Encoding($true)

if ($PSCmdlet.ShouldProcess("\$TaskName", 'Register SYSTEM event-triggered scheduled task')) {
    [System.IO.File]::WriteAllText($renderedXmlPath, $xmlDoc.OuterXml, $utf8WithBom)
    [void](Register-ScheduledTask -TaskName $TaskName -TaskPath '\' -Xml $xmlDoc.OuterXml -Force -ErrorAction Stop)
    $triggerDesc = ('Security Event 4625 Status/SubStatus={0}' -f $normalizedStatus)
    if ($includeHfb7001) {
        $triggerDesc += (' or HelloForBusiness/Operational Event 7001 AuthenticationErrorStatus/SubStatus={0}' -f $normalizedStatus)
    }
    Write-Host ("Registered scheduled task '\{0}' (runs as SYSTEM on {1})." -f $TaskName, $triggerDesc) -ForegroundColor Green
}

# Start the circular trace non-interactively
$startAuthPath = [string](Join-Path $AuthPath 'start-auth.ps1')
$startArgs = @(
    '-NoProfile'
    '-NonInteractive'
    '-ExecutionPolicy', 'Bypass'
    '-File', ('"{0}"' -f $startAuthPath)
    '-circular'
    '-etwsize', [string]$EtwSizeMB
    '-netshsize', [string]$NetshSizeMB
    '-accepteula'
)
if ($effectiveWhfb) { $startArgs += '-whfb' }
if ($Persist)       { $startArgs += '-persist' }

if ($PSCmdlet.ShouldProcess($startAuthPath, ("Start circular Auth trace ({0})" -f ($startArgs -join ' ')))) {
    Write-Host 'Starting Microsoft Auth circular trace (this takes 15-45 seconds)...' -ForegroundColor Cyan
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName         = $psExePath
    $psi.Arguments        = ($startArgs -join ' ')
    $psi.WorkingDirectory = $AuthPath
    $psi.UseShellExecute  = $false

    $proc = [System.Diagnostics.Process]::Start($psi)
    $proc.WaitForExit()
    if ($proc.ExitCode -ne 0) {
        throw ("start-auth.ps1 exited with non-zero code {0}." -f $proc.ExitCode)
    }

    if (-not $Persist) {
        $verify = Invoke-NativeCommand -FilePath $logmanExe -ArgumentList @('query', 'auth_NGC', '-ets')
        if ($verify.ExitCode -ne 0) {
            Write-Warning "Could not confirm active 'auth_NGC' ETW session via logman. Check output above for errors."
        }
        else {
            Write-Host "Verified active circular ETW collector 'auth_NGC'." -ForegroundColor Green
        }
    }
}

Write-Host ''
Write-Host '=== Setup Summary ===' -ForegroundColor Cyan
Write-Host ("  Scheduled Task : \{0}" -f $TaskName)
Write-Host ("  Target Status  : {0}" -f $normalizedStatus)
Write-Host ("  Trigger Filter : {0}" -f $subscription.SecurityXPath)
if ($includeHfb7001) {
    Write-Host ("  HFB Filter     : [{0}] {1}" -f $hfbChannelName, $subscription.HfbXPath)
}
Write-Host ("  Trace Sizes    : ETW {0} MB circular, Nettrace.etl {1} MB" -f $EtwSizeMB, $NetshSizeMB)
Write-Host ("  Auth Folder    : {0}" -f $AuthPath)
Write-Host ("  Wrapper Log    : {0}" -f (Join-Path $AuthPath 'AutoStopTrace.log'))
if ($Persist) {
    Write-Host '  Reboot Mode    : -Persist enabled (AutoLogger). REBOOT ONCE NOW so AutoLogger sessions start.' -ForegroundColor Yellow
}
else {
    Write-Host '  Reboot Mode    : Immediate circular mode (survives Modern Standby sleep/wake, NOT full reboot).'
    Write-Host '                   If you reboot before a failure happens, re-run Install-AutoStopTrace.ps1 -Force.'
}
Write-Host ''
Write-Host 'Status commands (run in Administrator PowerShell):'
Write-Host ("  Get-ScheduledTask -TaskName '{0}' | Select-Object TaskName, State" -f $TaskName)
Write-Host '  logman query -ets | findstr /i "auth_"'
Write-Host ("  Test-Path '{0}'   # True once failure was captured and trace auto-stopped" -f $flagFile)
Write-Host ''
Write-Host 'To cancel and remove:'
Write-Host ("  powershell.exe -ExecutionPolicy Bypass -File `"{0}`" -AuthPath `"{1}`" -TaskName `"{2}`"" -f (Join-Path $AuthPath 'Uninstall-AutoStopTrace.ps1'), $AuthPath, $TaskName)

[pscustomobject]@{
    TaskName          = $TaskName
    StatusCode        = $normalizedStatus
    AuthPath          = $AuthPath
    AuthScriptsSource = $provisionMode
    SecurityXPath     = $subscription.SecurityXPath
    HfbXPath          = $(if ($includeHfb7001) { $subscription.HfbXPath } else { $null })
    EtwSizeMB         = $EtwSizeMB
    NetshSizeMB       = $NetshSizeMB
    IncludeWhfb       = $effectiveWhfb
    Persist           = [bool]$Persist
    WhatIf            = $isWhatIf
}
