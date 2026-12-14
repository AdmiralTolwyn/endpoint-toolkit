<#
.SYNOPSIS
    Diagnoses Microsoft Intune Remote Help connectivity and session health on a device, from live data or offline TSS logs, and builds a redacted evidence bundle plus a standalone HTML report.

.DESCRIPTION
    Remote Help setup problems are usually caused by the network path (proxy/PAC, TLS inspection, blocked UDP 3478) or by the
    sign-in phase, not by the application itself. This script collects the evidence that separates those causes and reconstructs
    every Remote Help session from the Microsoft-Windows-RemoteHelp/Operational log, including the phase timing
    (WebView2 start, Entra sign-in, signaling, RDP relay).

    The script has three modes, selected by the parameters you pass:

    Live (default)
        Collects device, identity (dsregcmd), network, WinINET/WinHTTP proxy and PAC posture, Remote Help / WebView2 install state, and
        the event logs of the last -DaysBack days. Unless -SkipNetworkTests is set it probes the official Remote Help endpoints
        (DNS, PAC route, HTTPS/TLS including SSL-inspection detection) and sends an RFC 5389 STUN Binding Request to UDP 3478.
        Run it in the standard interactive user context of the affected person: WinINET, PAC and WebView2 behavior is per user.
        Local administrator rights are not required; elevation only adds data that is otherwise access denied (for example some
        event channels and machine-wide settings).

    Offline (-OfflineLogPath)
        Analyzes a TSS DND_SetupReport .zip (only the needed entries are extracted, with entry-count and size budgets), an extracted TSS
        folder, an Intune diagnostics folder or any folder with *.evtx files. A nested psSDP_*.zip is searched when the outer archive carries
        no RemoteHelp channel. Static posture comes from the TSS text files (SystemInfo, proxy, uninstall registry, policies).
        Network probes are not run; their results are reported as not tested.

    Compare (-CompareFolder)
        Builds a side-by-side fleet comparison from *-RemoteHelpDiag.json files or ZIP bundles created by earlier runs. A baseline
        client is chosen (see -BaselineDevice) and every other client is shown as a delta against it.

    FullLanguage requirement
        The script needs PowerShell FullLanguage mode (raw sockets, X509 chain inspection, .NET types). In Constrained Language Mode it
        stops immediately with exit code 1 and creates no files.

    Privacy and redaction model
        Everything that ends up in the default bundle (HTML, JSON, Endpoint-Matrix.csv, Session-Timeline.csv) passes through
        redaction: tokens, tickets, secrets, passwords, authorization values, Bearer tokens and credential-bearing URL parameters are
        replaced with <REDACTED>. Raw .evtx exports and unredacted Remote_help_*.log copies are NOT written unless you pass
        -IncludeRawLogs, in which case they are placed in a RawLogs subfolder that you must treat as sensitive.

    Output bundle
        <OutputRoot>\RHDiag_<COMPUTER>_<SERIAL>_<timestamp>\ containing <COMPUTER>-RemoteHelpDiag.json, RemoteHelp-Report-<COMPUTER>.html,
        Endpoint-Matrix.csv, Session-Timeline.csv, an optional RawLogs folder, and a .zip of the bundle next to it.

.PARAMETER OutputRoot
    Parent folder for the evidence bundle and its .zip. Default: %TEMP%\RemoteHelp-Diagnostics. Not used by -CompareFolder.

.PARAMETER HtmlPath
    Optional destination for the standalone HTML report: either a .html file path or an existing/new directory (the default file name is then used).
    Relative, drive-relative (C:report.html) and not-yet-existing paths are resolved with file system semantics.
    The report is always also kept in the bundle (Live/Offline).

.PARAMETER DaysBack
    Live mode only: how many days of event history to read. Default: 30.

.PARAMETER ClientRole
    Tags the capture so the fleet comparison can select it: Sharer (device being helped), Helper (device of the helper),
    Baseline-Good (a known working client used as the comparison baseline) or Unspecified (default).

.PARAMETER SkipNetworkTests
    Live mode only: skips the endpoint, TLS inspection and STUN probes (for example on an isolated machine). Posture and event analysis still run.

.PARAMETER IncludeRawLogs
    Opt-in. Also exports the raw Remote Help, Remote Assistance, AAD, Schannel and Application crash .evtx files (Live) and copies
    Remote_help_*.log files (Offline) into a RawLogs folder of the bundle. These files are NOT redacted and can contain tokens or tenant data.
    Default: off.

.PARAMETER OfflineLogPath
    Offline mode: path to a TSS DND_SetupReport .zip, an extracted TSS folder, an Intune diagnostics folder, or a folder containing *.evtx files.

.PARAMETER CompareFolder
    Compare mode: folder containing *-RemoteHelpDiag.json files or .zip bundles from multiple clients.

.PARAMETER BaselineDevice
    Compare mode: computer name to use as the baseline. When omitted, the client tagged Baseline-Good is used (the newest Live capture if several are tagged); if there is none,
    the newest Healthy Live capture that tested endpoints is used; otherwise no baseline is selected and no deltas are colored.

.PARAMETER CloudRegion
    Live mode only: selects the Remote Help endpoint set to probe. Global (default) = commercial cloud, EU = commercial cloud with EU Remote Help hosts, GCC = US Government Community Cloud hosts.

.PARAMETER IncludeUnattendedEndpoints
    Live mode only: also probes the Azure Virtual Desktop gateway and broker endpoints needed by Remote Help Unattended (not applicable to -CloudRegion GCC).

.PARAMETER NoOpenHtml
    Do not open the generated HTML report in the default browser (use for unattended or remote runs).

.INPUTS
    None. Does not accept pipeline input.

.OUTPUTS
    None. Writes a console summary and files.
    Exit code 0 = completed; exit code 1 = runtime, validation or Constrained Language Mode error.
    Files: <COMPUTER>-RemoteHelpDiag.json, RemoteHelp-Report-<COMPUTER>.html, Endpoint-Matrix.csv, Session-Timeline.csv, bundle .zip,
    optional RawLogs (-IncludeRawLogs), or RemoteHelp-Fleet-Comparison.html (-CompareFolder).

.EXAMPLE
    .\Invoke-RemoteHelpDiagnostics.ps1 -ClientRole Sharer -HtmlPath "$env:USERPROFILE\Desktop"

    Live run as the affected user. Probes the endpoints, rebuilds the sessions of the last 30 days and copies the HTML report to the desktop.

.EXAMPLE
    .\Invoke-RemoteHelpDiagnostics.ps1 -ClientRole Baseline-Good -DaysBack 7

    Captures a known working client so that later fleet comparisons use it as the baseline.

.EXAMPLE
    .\Invoke-RemoteHelpDiagnostics.ps1 -OfflineLogPath D:\TSS_CLIENT01_Log-DND_SetupReport.zip -HtmlPath D:\Reports\CLIENT01-Report.html -NoOpenHtml

    Offline analysis of a TSS DND_SetupReport archive with a custom report path. No raw logs are written.

.EXAMPLE
    .\Invoke-RemoteHelpDiagnostics.ps1 -IncludeRawLogs -OutputRoot D:\Cases\4711

    Live run that additionally keeps the unredacted .evtx exports in RawLogs for escalation. Handle the bundle as sensitive data.

.EXAMPLE
    .\Invoke-RemoteHelpDiagnostics.ps1 -CompareFolder D:\Collected -BaselineDevice WKS-GOOD01 -HtmlPath D:\Reports\Fleet.html

    Compares all collected client captures against the named baseline device.

.NOTES
    Version : 1.5.0 (2026-12-10)
    Author  : Anton Romanyuk
    Requires: Windows PowerShell 5.1 in FullLanguage mode (Constrained Language Mode exits with code 1).

    References (Microsoft Learn):
      Remote Help endpoints   https://learn.microsoft.com/en-us/intune/fundamentals/endpoints#remote-help
      Planning                https://learn.microsoft.com/en-us/intune/remote-help/plan
      Deployment              https://learn.microsoft.com/en-us/intune/remote-help/deploy
      Troubleshooting         https://learn.microsoft.com/en-us/intune/remote-help/troubleshoot
      ACS network requirements https://learn.microsoft.com/en-us/azure/communication-services/concepts/voice-video-calling/network-requirements
#>
#Requires -Version 5.1
[CmdletBinding(DefaultParameterSetName = 'Live')]
param(
    [Parameter()]
    [string]$OutputRoot = (Join-Path $env:TEMP 'RemoteHelp-Diagnostics'),

    [Parameter()]
    [string]$HtmlPath = '',

    [Parameter()]
    [int]$DaysBack = 30,

    [Parameter()]
    [ValidateSet('Sharer', 'Helper', 'Baseline-Good', 'Unspecified')]
    [string]$ClientRole = 'Unspecified',

    [Parameter(ParameterSetName = 'Live')]
    [ValidateSet('Global', 'EU', 'GCC')]
    [string]$CloudRegion = 'Global',

    [Parameter(ParameterSetName = 'Live')]
    [switch]$IncludeUnattendedEndpoints,

    [Parameter(ParameterSetName = 'Live')]
    [switch]$SkipNetworkTests,

    [Parameter(ParameterSetName = 'Live')]
    [Parameter(ParameterSetName = 'Offline')]
    [switch]$IncludeRawLogs,

    [Parameter(ParameterSetName = 'Offline')]
    [string]$OfflineLogPath,

    [Parameter(ParameterSetName = 'Compare')]
    [string]$CompareFolder,

    [Parameter(ParameterSetName = 'Compare')]
    [string]$BaselineDevice,

    [Parameter()]
    [switch]$NoOpenHtml
)

$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$Script:ToolVersion = '1.5.0'
$Script:LanguageMode = [string]$ExecutionContext.SessionState.LanguageMode
if ($Script:LanguageMode -ne 'FullLanguage') {
    Write-Host ('Remote Help diagnostics requires PowerShell FullLanguage mode (current mode: {0}). Run from an approved administrative or Intune remediation context where FullLanguage is permitted.' -f $Script:LanguageMode) -ForegroundColor Red
    exit 1
}
$Script:OfflineTemp = $null
$Script:Mode = $PSCmdlet.ParameterSetName
$Script:Inv = [System.Globalization.CultureInfo]::InvariantCulture
$Script:CollectionDiag = @()

#region Generic helpers

function Remove-EmDash {
    param([string]$Text)
    if ($null -eq $Text) { return $Text }
    return $Text.Replace([string][char]0x2014, '-').Replace([string][char]0x2013, '-').Replace('&md'+'ash;', '-')
}

function Get-RegVal {
    param([string]$Path, [string]$Name)
    try { return (Get-ItemProperty -Path $Path -Name $Name -ErrorAction Stop).$Name } catch { return $null }
}

function Format-Mmss {
    param([double]$Seconds)
    $t = [int][math]::Round($Seconds)
    if ($t -lt 0) { $t = 0 }
    return ('{0:00}:{1:00}' -f [int][math]::Floor($t / 60), ($t % 60))
}

function Format-Offset {
    param([int64]$Ms)
    $sign = '+'
    if ($Ms -lt 0) { $sign = '-' }
    $a = [math]::Abs($Ms)
    return ('{0}{1:00}:{2:00}.{3:000}' -f $sign, [int64][math]::Floor($a / 60000), [int64][math]::Floor(($a % 60000) / 1000), ($a % 1000))
}

function Get-CnFromDn {
    param([string]$Dn)
    if ([string]::IsNullOrEmpty($Dn)) { return '' }
    if ($Dn -match 'CN=([^,]+)') { return $Matches[1].Trim() }
    if ($Dn -match 'O=([^,]+)') { return $Matches[1].Trim() }
    return $Dn
}

function Get-ElapsedMs {
    param($Start)
    return [int][math]::Round(((Get-Date) - $Start).TotalMilliseconds)
}

function Format-LocalTime {
    param($Utc, [string]$Format)
    return ([datetime]$Utc).ToLocalTime().ToString($Format, (Get-Culture).DateTimeFormat)
}

function Format-Num {
    param($Value, [string]$Format = '0.#')
    if ($null -eq $Value -or $Value -eq '') { return '' }
    $d = [double]$Value
    return $d.ToString($Format, $Script:Inv)
}

function Get-TimeZoneName {
    try { return [string](Get-TimeZone).DisplayName } catch { }
    try { return [string][System.TimeZoneInfo]::Local.DisplayName } catch { }
    return ''
}

function Convert-BytesToText {
    param([byte[]]$Bytes)
    if ($null -eq $Bytes -or $Bytes.Length -eq 0) { return '' }
    $n = $Bytes.Length
    if ($n -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($Bytes, 2, $n - 2) }
    if ($n -ge 2 -and $Bytes[0] -eq 0xFE -and $Bytes[1] -eq 0xFF) { return [System.Text.Encoding]::BigEndianUnicode.GetString($Bytes, 2, $n - 2) }
    if ($n -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($Bytes, 3, $n - 3) }
    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($Bytes) }
    catch { return [System.Text.Encoding]::Default.GetString($Bytes) }
}

function Read-TextAutoUtf8 {
    param([string]$Path)
    return (Convert-BytesToText -Bytes ([System.IO.File]::ReadAllBytes($Path)))
}

function Add-CollectionDiag {
    param([string]$Source, [string]$Kind, [string]$Status, [string]$Detail = '')
    $Script:CollectionDiag += [pscustomobject]@{ Source = $Source; Channel = ''; Kind = $Kind; Status = $Status; Count = 0; Skipped = 0; Truncated = $false; Error = $Detail }
}

function Get-LogErrorLines {
    param([string]$Path)
    $hits = @()
    try {
        $txt = Read-TextAutoUtf8 -Path $Path
        $hits = @(($txt -split "`r?`n") | Where-Object { $_ -match '(?i)error|exception|fail|exit code|0x8[0-9A-F]{7}' } | Select-Object -First 15 |
                ForEach-Object { $s = (Protect-RhSecret $_.Trim()); if ($s.Length -gt 300) { $s.Substring(0, 300) } else { $s } })
    }
    catch { $hits = @() }
    return $hits
}

function Write-TextFile {
    param([string]$Path, [string]$Content, [bool]$Bom)
    [System.IO.File]::WriteAllText($Path, $Content, (New-Object System.Text.UTF8Encoding($Bom)))
}

function Protect-CsvCell {
    param($Value)
    if ($Value -is [string] -and $Value -match '^[\s]*[=+\-@]') { return ("'" + $Value) }
    return $Value
}

function Write-CsvFile {
    param([string]$Path, $Rows)
    $safe = @(foreach ($r in @($Rows)) {
            if ($null -eq $r) { continue }
            $h = [ordered]@{}
            foreach ($p in $r.PSObject.Properties) { $h[$p.Name] = (Protect-CsvCell $p.Value) }
            [pscustomobject]$h
        })
    $lines = @($safe | ConvertTo-Csv -NoTypeInformation)
    if ($lines.Count -eq 0) { $lines = @('"NoData"') }
    Write-TextFile -Path $Path -Content (($lines -join "`r`n") + "`r`n") -Bom $true
}

function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch { return $false }
}

function Test-SyntheticIp {
    param([string]$Ip)
    if ($Ip -notmatch '^(\d+)\.(\d+)\.(\d+)\.(\d+)$') { return $false }
    $a = [int]$Matches[1]; $b = [int]$Matches[2]
    if ($a -eq 100 -and (($b -band 0xC0) -eq 64)) { return $true }   # 100.64.0.0/10
    if ($a -eq 198 -and (($b -band 0xFE) -eq 18)) { return $true }   # 198.18.0.0/15
    if ($a -eq 6 -and $b -eq 6) { return $true }                      # 6.6.0.0/16
    return $false
}

function Get-SafePathSegment {
    param([string]$Name, [string]$Fallback = 'UNKNOWN')
    $s = ([string]$Name) -replace '[^A-Za-z0-9._-]', ''
    $s = $s.Trim('. ')
    if ($s -match '^(?i)(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') { $s = '' }
    if ($s.Length -gt 48) { $s = $s.Substring(0, 48).Trim('. ') }
    if (-not $s) { return $Fallback }
    return $s
}

#endregion

#region Device, network, identity, proxy and app posture

function Get-DevicePosture {
    $d = [ordered]@{}
    $d.ComputerName = $env:COMPUTERNAME
    $bios = $null; $cs = $null; $os = $null
    try { $bios = Get-CimInstance -ClassName Win32_BIOS -ErrorAction Stop } catch {}
    try { $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop } catch {}
    try { $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop } catch {}
    $serial = ''
    if ($bios) { $serial = [string]$bios.SerialNumber }
    $d.SerialNumber = $serial.Trim()
    if ($cs) { $d.Manufacturer = [string]$cs.Manufacturer; $d.Model = [string]$cs.Model } else { $d.Manufacturer = ''; $d.Model = '' }
    if ($os) { $d.OsCaption = [string]$os.Caption } else { $d.OsCaption = '' }
    $cv = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $d.OsBuild = [string](Get-RegVal $cv 'CurrentBuildNumber')
    $d.OsUbr = [string](Get-RegVal $cv 'UBR')
    $d.OsDisplayVersion = [string](Get-RegVal $cv 'DisplayVersion')
    $d.OsBuildFull = ('{0}.{1}' -f $d.OsBuild, $d.OsUbr)
    $d.CurrentUser = ('{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME)
    $d.IsAdmin = (Test-IsAdmin)
    $d.TimestampIso = (Get-Date).ToString('o')
    $d.CollectedDisplay = (Get-Date).ToString('yyyy-MM-dd HH:mm zzz')
    $d.TimeZone = (Get-TimeZoneName)
    $d.PowerShell = $PSVersionTable.PSVersion.ToString()
    return [pscustomobject]$d
}

$Script:VpnPatterns = @(
    @{ Name = 'Netskope'; Rx = 'Netskope|stadrv|nsproxy|stAgent' },
    @{ Name = 'Zscaler'; Rx = 'ZSATunnel|Zscaler' },
    @{ Name = 'Palo Alto GlobalProtect'; Rx = 'GlobalProtect|PanGP|PANGP' },
    @{ Name = 'Cisco AnyConnect'; Rx = 'AnyConnect|Cisco' },
    @{ Name = 'Fortinet'; Rx = 'Fortinet|FortiClient|Fortinet SSL' },
    @{ Name = 'WireGuard'; Rx = 'WireGuard|Wintun' },
    @{ Name = 'OpenVPN'; Rx = 'OpenVPN|TAP-Windows|OpenVPN Data Channel' },
    @{ Name = 'Pulse/Ivanti'; Rx = 'Pulse|Ivanti|Juniper' },
    @{ Name = 'Citrix/AVD virtual NIC'; Rx = 'Citrix|Azure Virtual Desktop|AVD' }
)

function Get-AdapterKind {
    param([string]$Name, [string]$Desc)
    $text = ('{0} {1}' -f $Name, $Desc)
    foreach ($p in $Script:VpnPatterns) {
        if ($text -match $p.Rx) { return @{ Kind = 'VPN/Tunnel'; Product = $p.Name } }
    }
    if ($text -match 'Hyper-V|vEthernet|VMware|VirtualBox|Virtual Adapter|Loopback|Bluetooth') { return @{ Kind = 'Virtual'; Product = '' } }
    if ($text -match 'Wi-?Fi|Wireless|802\.11|WLAN') { return @{ Kind = 'Wi-Fi'; Product = '' } }
    return @{ Kind = 'Ethernet'; Product = '' }
}

function Get-NetworkPosture {
    param([string]$RequestedLocation)
    $cfgs = @()
    try { $cfgs = @(Get-NetIPConfiguration -ErrorAction Stop) } catch { $cfgs = @() }
    $adapters = @()
    if ($cfgs.Count -gt 0) {
        $adapters = @(foreach ($c in $cfgs) {
                $na = $c.NetAdapter
                if ($null -eq $na -or [string]$na.Status -ne 'Up') { continue }
                $kind = Get-AdapterKind -Name $c.InterfaceAlias -Desc $c.InterfaceDescription
                $ip4 = @($c.IPv4Address | ForEach-Object { $_.IPAddress })
                $dns = @($c.DNSServer | Where-Object { $_.AddressFamily -eq 2 } | ForEach-Object { $_.ServerAddresses } | ForEach-Object { $_ })
                $gw = @($c.IPv4DefaultGateway | ForEach-Object { $_.NextHop })
                [pscustomobject]@{
                    Name = [string]$c.InterfaceAlias; Description = [string]$c.InterfaceDescription
                    LinkSpeed = [string]$na.LinkSpeed; Kind = $kind.Kind; VpnProduct = $kind.Product
                    IPv4 = ($ip4 -join ', '); Dns = ($dns -join ', '); Gateway = ($gw -join ', ')
                }
            })
    }
    else {
        try {
            $adapters = @(foreach ($c in @(Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=True' -ErrorAction Stop)) {
                    $kind = Get-AdapterKind -Name '' -Desc $c.Description
                    [pscustomobject]@{
                        Name = [string]$c.Description; Description = [string]$c.Description; LinkSpeed = ''
                        Kind = $kind.Kind; VpnProduct = $kind.Product
                        IPv4 = ((@($c.IPAddress) | Where-Object { $_ -match '^\d+\.' }) -join ', ')
                        Dns = (@($c.DNSServerSearchOrder) -join ', '); Gateway = (@($c.DefaultIPGateway) -join ', ')
                    }
                })
        }
        catch { $adapters = @() }
    }
    $vpn = @($adapters | Where-Object { $_.Kind -eq 'VPN/Tunnel' -and $_.IPv4 })
    $vpnProducts = @($vpn | ForEach-Object { $_.VpnProduct } | Where-Object { $_ } | Select-Object -Unique)
    $inferred = $RequestedLocation
    $reason = 'Set by parameter'
    if ($RequestedLocation -eq 'Auto') {
        $primary = @($adapters | Where-Object { $_.Gateway -and $_.Kind -ne 'VPN/Tunnel' } | Select-Object -First 1)
        $anyDns = (@($adapters | ForEach-Object { $_.Dns }) -join ',')
        if ($vpn.Count -gt 0) { $inferred = 'VPN'; $reason = 'VPN/tunnel adapter with IPv4 address is up' }
        elseif ($primary.Count -gt 0 -and $primary[0].Gateway -match '^192\.168\.') { $inferred = 'HomeOffice'; $reason = ('{0} adapter with 192.168.x.x gateway' -f $primary[0].Kind) }
        elseif ($anyDns -match '(^|,|\s)(10\.|172\.(1[6-9]|2[0-9]|3[01])\.)') { $inferred = 'Office'; $reason = 'Private corporate DNS server (10.x / 172.16-31.x)' }
        else { $inferred = 'Unknown'; $reason = 'Could not infer location' }
    }
    return [pscustomobject]@{
        Adapters = @($adapters); VpnDetected = ($vpn.Count -gt 0); VpnProducts = $vpnProducts
        LocationTag = $inferred; LocationReason = $reason
    }
}

function ConvertFrom-DsregText {
    param([string[]]$Lines)
    $map = @{}
    foreach ($l in $Lines) {
        if ($l -match '^\s*([A-Za-z0-9]+)\s*:\s*(.*?)\s*$') { if (-not $map.ContainsKey($Matches[1])) { $map[$Matches[1]] = $Matches[2] } }
    }
    $o = [ordered]@{}
    foreach ($k in 'AzureAdJoined', 'DomainJoined', 'WorkplaceJoined', 'AzureAdPrt', 'EnterprisePrt', 'WamDefaultSet', 'TenantName') {
        $v = ''
        if ($map.ContainsKey($k)) { $v = $map[$k] }
        $o[$k] = $v
    }
    return [pscustomobject]$o
}

function Get-IdentityPosture {
    $lines = @()
    try { $lines = @(& "$env:SystemRoot\System32\dsregcmd.exe" /status 2>$null) } catch {}
    return (ConvertFrom-DsregText -Lines $lines)
}

function Measure-PacDownload {
    param([string]$PacUrl)
    $r = @{ Ms = $null; Status = ''; Error = ''; Bytes = 0 }
    if (-not $PacUrl) { return $r }
    $t0 = Get-Date
    try {
        $req = [System.Net.HttpWebRequest]::Create($PacUrl)
        $req.Timeout = 5000; $req.ReadWriteTimeout = 5000; $req.Proxy = $null
        $req.UseDefaultCredentials = $true
        $resp = $req.GetResponse()
        $r.Status = [string][int]$resp.StatusCode
        $sr = New-Object System.IO.StreamReader($resp.GetResponseStream())
        $buf = New-Object char[] 8192
        $total = 0
        while ($total -lt 524288) {
            $n = $sr.Read($buf, 0, $buf.Length)
            if ($n -le 0) { break }
            $total += $n
        }
        $r.Bytes = $total
        $sr.Close()
        $resp.Close()
    }
    catch [System.Net.WebException] {
        $r.Error = $_.Exception.Status.ToString()
        if ($_.Exception.Response) { $r.Status = [string][int]$_.Exception.Response.StatusCode; $_.Exception.Response.Close() }
    }
    catch { $r.Error = $_.Exception.Message }
    $r.Ms = Get-ElapsedMs $t0
    return $r
}

function Get-WinInetHive {
    param([string]$Root)
    $bin = $null
    try { $bin = (Get-ItemProperty -Path ($Root + '\Connections') -Name 'DefaultConnectionSettings' -ErrorAction Stop).DefaultConnectionSettings } catch {}
    # DefaultConnectionSettings byte [8] bitmask: 0x01 direct, 0x02 manual proxy, 0x04 AutoConfigURL (PAC), 0x08 WPAD auto-detect
    $flags = $null
    if ($bin -and $bin.Length -gt 8) { $flags = [int]$bin[8] }
    $pacUrl = [string](Get-RegVal $Root 'AutoConfigURL')
    $server = [string](Get-RegVal $Root 'ProxyServer')
    $enable = Get-RegVal $Root 'ProxyEnable'
    $autoDetect = Get-RegVal $Root 'AutoDetect'
    if ($null -ne $flags) {
        $pacOn = ((($flags -band 0x04) -eq 0x04) -and [bool]$pacUrl)
        $manualOn = ((($flags -band 0x02) -eq 0x02) -and [bool]$server)
        $wpadOn = (($flags -band 0x08) -eq 0x08)
    }
    else {
        $pacOn = [bool]$pacUrl
        $manualOn = ($enable -eq 1 -and [bool]$server)
        $wpadOn = ($autoDetect -eq 1)
    }
    return [pscustomobject]@{
        Flags = $flags; AutoDetect = $autoDetect; ConnectionFlagsAutoDetect = $wpadOn; AutoConfigURL = $pacUrl
        ProxyEnable = $enable; ProxyServer = $server; ProxyOverride = [string](Get-RegVal $Root 'ProxyOverride')
        PacEnabled = $pacOn; ManualEnabled = $manualOn; WpadEnabled = $wpadOn
    }
}

function Get-ProxyPosture {
    param([bool]$RunNetwork)
    $u = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings'
    $m = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings'
    $pol = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CurrentVersion\Internet Settings'
    $perUser = Get-RegVal $pol 'ProxySettingsPerUser'
    # ProxySettingsPerUser=0 makes WinINET ignore HKCU and apply the HKLM proxy configuration to every user
    $machineWide = ($null -ne $perUser -and [int]$perUser -eq 0)
    $userHive = Get-WinInetHive -Root $u
    $machineHive = Get-WinInetHive -Root $m
    $eff = $userHive
    $effectiveScope = 'User (HKCU)'
    if ($machineWide) { $eff = $machineHive; $effectiveScope = 'Machine (ProxySettingsPerUser=0)' }
    $pac = [string]$eff.AutoConfigURL
    if (-not $pac -and $machineWide) { $pac = [string](Get-RegVal $pol 'AutoConfigURL') }
    $pacOn = ($eff.PacEnabled -or ($machineWide -and [bool]$pac -and $null -eq $eff.Flags))
    if (-not $pacOn) { $pac = '' }
    $winhttp = ''
    try { $winhttp = ((@(& "$env:SystemRoot\System32\netsh.exe" winhttp show proxy 2>$null) | Where-Object { $_.Trim() }) -join ' | ') } catch {}
    $pacRes = @{ Ms = $null; Status = ''; Error = ''; Bytes = 0 }
    if ($pac -and $RunNetwork) { $pacRes = Measure-PacDownload -PacUrl $pac }
    $mode = 'None (direct)'
    if ($pac) { $mode = 'PAC' } elseif ($eff.WpadEnabled) { $mode = 'WPAD (auto-detect)' } elseif ($eff.ManualEnabled) { $mode = 'Manual' }
    $effServer = ''; $effOverride = ''
    if ($eff.ManualEnabled) { $effServer = [string]$eff.ProxyServer; $effOverride = [string]$eff.ProxyOverride }
    return [pscustomobject]@{
        Mode = $mode
        ProxySettingsPerUser = $perUser
        EffectiveScope = $effectiveScope
        EffectiveProxyServer = $effServer
        EffectiveProxyOverride = $effOverride
        User = $userHive
        Machine = $machineHive
        WinHttp = $winhttp
        WpadEnabled = [bool]$eff.WpadEnabled
        PacUrl = $pac
        PacDownloadMs = $pacRes.Ms; PacHttpStatus = $pacRes.Status; PacError = $pacRes.Error; PacBytes = $pacRes.Bytes
    }
}

function Get-FileInfoRow {
    param([string]$Path)
    $row = [ordered]@{ Name = (Split-Path $Path -Leaf); Present = $false; Version = ''; Modified = ''; Signature = ''; Signer = '' }
    if (Test-Path -LiteralPath $Path) {
        $row.Present = $true
        $fi = Get-Item -LiteralPath $Path
        $row.Version = [string]$fi.VersionInfo.FileVersion
        $row.Modified = $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
        try {
            $sig = Get-AuthenticodeSignature -FilePath $Path -ErrorAction Stop
            $row.Signature = [string]$sig.Status
            if ($sig.SignerCertificate) { $row.Signer = Get-CnFromDn $sig.SignerCertificate.Subject }
        }
        catch { $row.Signature = 'Unknown' }
    }
    return [pscustomobject]$row
}

function Get-EdgeClientVersion {
    param([string]$Guid)
    $paths = @(
        @{ Scope = 'HKLM (WOW6432Node)'; Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\$Guid" },
        @{ Scope = 'HKLM'; Path = "HKLM:\SOFTWARE\Microsoft\EdgeUpdate\Clients\$Guid" },
        @{ Scope = 'HKCU'; Path = "HKCU:\Software\Microsoft\EdgeUpdate\Clients\$Guid" }
    )
    $found = @(foreach ($p in $paths) {
            $v = Get-RegVal $p.Path 'pv'
            $parsed = $null
            if ($v -and [version]::TryParse([string]$v, [ref]$parsed) -and $parsed -gt [version]'0.0.0.0') { [pscustomobject]@{ Scope = $p.Scope; Version = [string]$v } }
        })
    return $found
}

function Get-FirewallRuleHints {
    $keys = @('HKLM:\SYSTEM\CurrentControlSet\Services\SharedAccess\Parameters\FirewallPolicy\FirewallRules', 'HKLM:\SOFTWARE\Policies\Microsoft\WindowsFirewall\FirewallRules')
    $out = @(foreach ($k in $keys) {
            $store = 'Local'
            if ($k -match 'Policies') { $store = 'GPO/MDM' }
            $item = $null
            try { $item = Get-ItemProperty -Path $k -ErrorAction Stop } catch { continue }
            foreach ($prop in $item.PSObject.Properties) {
                if ($prop.Name -like 'PS*') { continue }
                $val = [string]$prop.Value
                if ($val -match 'Remote Help|RemoteHelp') {
                    $f = @{}
                    foreach ($part in $val.Split('|')) {
                        $i = $part.IndexOf('=')
                        if ($i -gt 0) { $f[$part.Substring(0, $i)] = $part.Substring($i + 1) }
                    }
                    [pscustomobject]@{
                        Store = $store; Name = [string]$f['Name']; Action = [string]$f['Action']
                        Direction = [string]$f['Dir']; Active = [string]$f['Active']; Program = [string]$f['App']
                    }
                }
            }
        })
    return @($out)
}

$Script:SecurityAgentRx = '(?i)Global Secure Access|GlobalSecureAccess|Netskope|Zscaler|GlobalProtect|AnyConnect|FortiClient|CrowdStrike|Trellix'

function Get-SecurityAgentFamily {
    param([string]$Name)
    if ($Name -match '(?i)Global\s*Secure\s*Access') { return 'Microsoft Entra Global Secure Access' }
    if ($Name -match '(?i)Netskope') { return 'Netskope' }
    if ($Name -match '(?i)Zscaler') { return 'Zscaler' }
    if ($Name -match '(?i)GlobalProtect') { return 'Palo Alto GlobalProtect' }
    if ($Name -match '(?i)AnyConnect') { return 'Cisco AnyConnect' }
    if ($Name -match '(?i)FortiClient') { return 'Fortinet FortiClient' }
    if ($Name -match '(?i)CrowdStrike') { return 'CrowdStrike' }
    if ($Name -match '(?i)Trellix') { return 'Trellix' }
    return ''
}

function Get-InstalledSecurityAgents {
    $paths = @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*')
    $seenFamilies = @{}
    $seen = @{}
    $out = @()
    foreach ($p in $paths) {
        $items = @()
        try { $items = @(Get-ItemProperty -Path $p -ErrorAction SilentlyContinue) } catch { $items = @() }
        foreach ($it in $items) {
            $n = [string]$it.DisplayName
            if (-not $n -or $n -notmatch $Script:SecurityAgentRx) { continue }
            $k = ('{0}|{1}' -f $n, $it.DisplayVersion)
            if ($seen.ContainsKey($k)) { continue }
            $seen[$k] = $true
            $fam = Get-SecurityAgentFamily $n
            if ($fam) { $seenFamilies[$fam] = $true }
            $out += [pscustomobject]@{ Name = $n; Version = [string]$it.DisplayVersion; Family = $fam }
        }
    }
    # Fallback service check for kernel/callout ZTNA clients (e.g. Entra Global Secure Access) when omitted from Uninstall
    $svcHints = @(
        @{ Svc = 'GlobalSecureAccessTunnelingService'; Label = 'Global Secure Access Client (service)'; Family = 'Microsoft Entra Global Secure Access' },
        @{ Svc = 'stAgentSvc'; Label = 'Netskope Client (service)'; Family = 'Netskope' },
        @{ Svc = 'ZSAService'; Label = 'Zscaler Client Connector (service)'; Family = 'Zscaler' },
        @{ Svc = 'PanGPS'; Label = 'Palo Alto GlobalProtect (service)'; Family = 'Palo Alto GlobalProtect' }
    )
    foreach ($h in $svcHints) {
        if ($seenFamilies.ContainsKey($h.Family)) { continue }
        try {
            $sv = Get-Service -Name $h.Svc -ErrorAction Stop
            if ($sv -and [string]$sv.Status -eq 'Running') {
                $seenFamilies[$h.Family] = $true
                $out += [pscustomobject]@{ Name = $h.Label; Version = 'Running'; Family = $h.Family }
            }
        }
        catch {}
    }
    return @($out)
}

function Get-AppPosture {
    $dir = Join-Path $env:ProgramFiles 'Remote Help'
    $files = @(foreach ($f in 'RemoteHelp.exe', 'RhService.exe', 'RemoteHelpRDP.exe', 'RemoteHelpUpdater.exe', 'RHLogOff.exe') {
            Get-FileInfoRow -Path (Join-Path $dir $f)
        })
    $svc = @()
    try {
        $svc = @(Get-CimInstance -ClassName Win32_Service -ErrorAction Stop | Where-Object { $_.PathName -like '*Remote Help*' -or $_.Name -like '*RemoteHelp*' } |
                ForEach-Object { [pscustomobject]@{ Name = [string]$_.Name; State = [string]$_.State; StartMode = [string]$_.StartMode; Path = [string]$_.PathName } })
    }
    catch {}
    $ime = $null
    try {
        $s = Get-CimInstance -ClassName Win32_Service -Filter "Name='IntuneManagementExtension'" -ErrorAction Stop
        if ($s) { $ime = [pscustomobject]@{ Name = [string]$s.Name; State = [string]$s.State; StartMode = [string]$s.StartMode } }
    }
    catch {}
    $wv = @(Get-EdgeClientVersion '{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}')
    $edge = @(Get-EdgeClientVersion '{56EB18F8-B008-4CBD-B6D2-8C97FE7E9062}')
    $wvBest = ''
    if ($wv.Count -gt 0) { $wvBest = $wv[0].Version }
    $edgeBest = ''
    if ($edge.Count -gt 0) { $edgeBest = $edge[0].Version }

    $notif = @(foreach ($p in @('HKLM:\SOFTWARE\Microsoft\PolicyManager\current\device\Experience', 'HKCU:\Software\Policies\Microsoft\Windows\CurrentVersion\PushNotifications', 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CurrentVersion\PushNotifications')) {
            foreach ($n in 'NoCloudApplicationNotification', 'DisallowCloudNotification', 'AllowCloudNotification') {
                $v = Get-RegVal $p $n
                if ($null -ne $v) { [pscustomobject]@{ Path = $p; Name = $n; Value = [string]$v } }
            }
        })
    $notifBlocked = $false
    foreach ($n in $notif) {
        if (($n.Name -eq 'NoCloudApplicationNotification' -or $n.Name -eq 'DisallowCloudNotification') -and $n.Value -eq '1') { $notifBlocked = $true }
        if ($n.Name -eq 'AllowCloudNotification' -and $n.Value -eq '0') { $notifBlocked = $true }
    }
    $esc = Get-RegVal 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CredUI' 'EnableSecureCredentialPrompting'
    $escPm = Get-RegVal 'HKLM:\SOFTWARE\Microsoft\PolicyManager\current\device\AboveLock' 'EnableSecureCredentialPrompting'

    $logs = @()
    $tmp = Join-Path $env:LOCALAPPDATA 'Temp'
    try {
        $logs = @(Get-ChildItem -Path $tmp -Filter 'Remote_help_*.log' -File -ErrorAction Stop | Sort-Object LastWriteTime -Descending | Select-Object -First 5)
    }
    catch {}
    $logRows = @(foreach ($lf in $logs) {
            $hits = @(Get-LogErrorLines -Path $lf.FullName)
            [pscustomobject]@{ Name = $lf.Name; Modified = $lf.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); SizeKB = [math]::Round($lf.Length / 1KB, 1); Path = $lf.FullName; ErrorLines = @($hits) }
        })
    $verMain = ''
    $rh = $files | Where-Object { $_.Name -eq 'RemoteHelp.exe' } | Select-Object -First 1
    if ($rh) { $verMain = $rh.Version }
    return [pscustomobject]@{
        InstallDir = $dir; Installed = [bool](Test-Path -LiteralPath (Join-Path $dir 'RemoteHelp.exe'))
        RemoteHelpVersion = $verMain; Files = @($files); Services = @($svc); IntuneManagementExtension = $ime
        WebView2Version = $wvBest; WebView2Sources = $wv; EdgeVersion = $edgeBest; EdgeSources = $edge
        NotificationPolicies = @($notif); NotificationsBlocked = $notifBlocked
        EnableSecureCredentialPrompting = $esc; EnableSecureCredentialPromptingMdm = $escPm
        FirewallRules = @(Get-FirewallRuleHints); AppLogs = @($logRows)
        SecurityAgents = @(Get-InstalledSecurityAgents); PostureSource = 'Live'
    }
}

#endregion


#region Connectivity, SSL inspection and STUN probes

function Get-EndpointList {
    param([string]$Region, [bool]$IncludeUnattended)
    return @(
        @{ Host = 'remotehelp.microsoft.com'; Category = 'Core Remote Help'; Doc = 'Intune ID 181' }
        @{ Host = 'remoteassistance.support.services.microsoft.com'; Category = 'Core Remote Help'; Doc = 'Intune ID 181' }
        @{ Host = 'AMSUA0101-RemoteAssistService-pubsub.webpubsub.azure.com'; Category = 'Web PubSub Signaling'; Doc = 'Intune ID 187' }
        if ($Region -eq 'EU') { @{ Host = 'remoteassistanceprodacseu.communication.azure.com'; Category = 'ACS Relay (EU)'; Doc = 'Intune ID 181 (EU only)' } }
        @{ Host = 'remoteassistanceprodacs.communication.azure.com'; Category = 'ACS Relay (Global)'; Doc = 'Intune ID 181' }
        @{ Host = 'ecs.communication.microsoft.com'; Category = 'ACS Config'; Doc = 'Intune ID 181' }
        if ($Region -eq 'EU') { @{ Host = 'rdprelayv3northeuropeprod-0.relay.support.services.microsoft.com'; Category = 'RDP Relay v3 (EU)'; Doc = 'Intune ID 181 (*.support.services.microsoft.com)' } }
        if ($Region -eq 'Global') { @{ Host = 'rdprelayv3eastusprod-0.relay.support.services.microsoft.com'; Category = 'RDP Relay v3 (US/Global)'; Doc = 'Intune ID 181 (*.support.services.microsoft.com)' } }
        @{ Host = 'edge.skype.com'; Category = 'Media / Edge Signaling'; Doc = 'Intune ID 181' }
        @{ Host = 'api.flightproxy.skype.com'; Category = 'ACS Flighting'; Doc = 'Intune ID 181' }
        @{ Host = 'teams.microsoft.com'; Category = 'Teams / Trouter'; Doc = 'Intune ID 181' }
        @{ Host = 'go.trouter.teams.microsoft.com'; Category = 'Trouter Teams'; Doc = 'Intune ID 181' }
        @{ Host = 'go.trouter.communication.microsoft.com'; Category = 'Trouter ACS'; Doc = 'Intune ID 181' }
        @{ Host = 'go.trouter.communications.svc.cloud.microsoft'; Category = 'Trouter Cloud'; Doc = 'Intune ID 181' }
        @{ Host = 'wcpstatic.microsoft.com'; Category = 'Static Assets'; Doc = 'Intune ID 181' }
        @{ Host = 'edge.microsoft.com'; Category = 'Edge Config'; Doc = 'Intune ID 181' }
        @{ Host = 'login.microsoftonline.com'; Category = 'Entra ID Auth'; Doc = 'Intune ID 56' }
        @{ Host = 'aadcdn.msftauth.net'; Category = 'Entra Auth CDN'; Doc = 'Intune ID 181' }
        @{ Host = 'aadcdn.msauth.net'; Category = 'Entra Auth CDN'; Doc = 'Intune ID 181' }
        @{ Host = 'alcdn.msauth.net'; Category = 'MSAL Auth CDN'; Doc = 'Intune ID 181' }
        @{ Host = 'enterpriseregistration.windows.net'; Category = 'Device Registration'; Doc = 'Intune ID 59' }
        @{ Host = 'manage.microsoft.com'; Category = 'Intune Core (No SSL Inspect)'; Doc = 'Intune ID 163' }
        @{ Host = 'v10c.events.data.microsoft.com'; Category = 'Telemetry / Aria'; Doc = 'Intune ID 181' }
        if ($Region -eq 'GCC') {
            @{ Host = 'gcc.remotehelp.microsoft.com'; Category = 'Remote Help (GCC)'; Doc = 'Intune ID 188' }
            @{ Host = 'gcc.relay.remotehelp.microsoft.com'; Category = 'Remote Help Relay (GCC)'; Doc = 'Intune ID 188' }
            @{ Host = 'remoteassistanceweb-gcc.usgov.communication.azure.us'; Category = 'ACS Web (GCC)'; Doc = 'Intune ID 188' }
        }
        if ($IncludeUnattended -and $Region -ne 'GCC') {
            @{ Host = 'rdgateway.wvd.microsoft.com'; Category = 'Unattended AVD Dependency'; Doc = 'Remote Help Unattended' }
            @{ Host = 'rdbroker.wvd.microsoft.com'; Category = 'Unattended AVD Dependency'; Doc = 'Remote Help Unattended' }
        }
    )
}

# Pinned public root CA SHA-1 thumbprints. Pinning the root plus leaf-issuer checks in Get-TlsVerdict keeps an unpinned-but-valid
# public chain from being reported as SSL inspection: only a locally trusted, non-Microsoft/DigiCert issuer or an untrusted enterprise CA is flagged.
$Script:PublicRootThumbs = @(
    'DF3C24F9BFD666761B268073FE06D1CC8D4F82A4',  # DigiCert Global Root G2
    '7E04DE896A3E666D00E687D33FFAD93BE83D349E',  # DigiCert Global Root G3
    'A8985D3A65E5E5C4B2D7D66D40C6DD2FB19C5436',  # DigiCert Global Root CA
    '0563B8630D62D75ABBC8AB1E4BDFB5A899B24D43',  # DigiCert Assured ID Root CA
    '8F43288AD272F3103B6FB1428485EA3014C0BCFE',  # Microsoft Root Certificate Authority 2011
    'CDD4EEAE6000AC7F40C3802C171E30148030C072',  # Microsoft Root Certificate Authority (2001)
    '3B1EFD3A66EA28B16697394703A72CA340A05BD5',  # Microsoft Root Certificate Authority 2010
    '999A64C37FF47D9FAB95F14769891460EEC4C3C5',  # Microsoft ECC Root Certificate Authority 2017
    '73A5E64A3BFF8316FF0EDCCC618A906E4EAE4D74',  # Microsoft RSA Root Certificate Authority 2017
    'D4DE20D05E66FC53FE1A50882C78DB2852CAE474',  # Baltimore CyberTrust Root
    'B1BC968BD4F49D622AA89A81F2150152A41D829C',  # GlobalSign Root CA (R1)
    '75E0ABB6138512271C04F85FDDDE38E4B7242EFE',  # GlobalSign Root CA - R2
    'D69B561148F01C77C54578C10926DF5B856976AD',  # GlobalSign Root CA - R3
    'CABD2A79A1076A31F21D253635CB039D4329A5E8',  # ISRG Root X1
    'FE45659B79035B98A161B5512EACDA580948224D',  # SSL.com root (pinned as requested)
    '2B8F1B57330DBBA2D07A6C51F70EE90DDAB9AD8E',  # Sectigo USERTrust RSA Certification Authority
    'D1EB23A46D17D68FD92564C2F1F1601764D8E349',  # Comodo AAA Certificate Services
    '8CF427FD790C3AD166068DE81E57EFBB932272D4',  # Entrust Root Certification Authority - G2
    'C3846BF24B9E93CA64274C0EC67C1ECC5E024FF2',  # Go Daddy Root Certificate Authority - G2
    '2CE1CB0BF9D2F9E102993FBE215152C3B2DD0CAB'   # Starfield Root Certificate Authority - G2
)

function Get-TlsVerdict {
    param([bool]$Captured, [string]$SslErrors, [string]$LeafIssuer, [string]$RootSubject, [string]$RootThumb, [string]$LeafSubject = '', [int]$ChainCount = 0)
    if (-not $Captured) { return @{ Verdict = 'NoTls'; Inspector = '' } }
    $thumb = ([string]$RootThumb).ToUpperInvariant()
    $errTxt = [string]$SslErrors
    # Verdicts: Clean | TlsInvalid | UnpinnedTrustedRoot | SSL_INSPECTED | NoTls. A broken or incomplete chain is never reported as interception
    # unless the chain also shows an enterprise/SWG issuer name or a non-public issuing CA.
    if ($thumb -and ($Script:PublicRootThumbs -contains $thumb)) {
        if ($errTxt -eq 'None') { return @{ Verdict = 'Clean'; Inspector = '' } }
        return @{ Verdict = 'TlsInvalid'; Inspector = '' }
    }
    $rootCn = Get-CnFromDn $RootSubject
    $issCn = Get-CnFromDn $LeafIssuer
    $name = $rootCn
    if ($issCn -and $issCn -ne $rootCn) { $name = ('{0} (via {1})' -f $rootCn, $issCn) }
    if ($errTxt -eq 'None') {
        # Locally trusted root that is not pinned: Microsoft endpoints only present Microsoft/DigiCert-issued leaves unless TLS is re-signed
        if ($LeafIssuer -match '(?i)O=Microsoft Corporation|O=DigiCert') { return @{ Verdict = 'UnpinnedTrustedRoot'; Inspector = $name } }
        return @{ Verdict = 'SSL_INSPECTED'; Inspector = $name }
    }
    $swgRx = '(?i)Zscaler|Netskope|Palo Alto|Fortinet|Check Point|Symantec|BlueCoat|Cisco|Umbrella|Sophos|Trend Micro|McAfee|Skyhigh|Menlo|Forcepoint'
    $publicIssuerRx = '(?i)Microsoft|DigiCert|GeoTrust|GlobalSign|Sectigo|Let''s Encrypt'
    if ($ChainCount -gt 1 -and ($LeafIssuer -match $swgRx -or ($LeafSubject -ne $RootSubject -and $LeafIssuer -notmatch $publicIssuerRx))) {
        return @{ Verdict = 'SSL_INSPECTED'; Inspector = ('{0} [untrusted intercepting CA: {1}]' -f $name, $errTxt) }
    }
    return @{ Verdict = 'TlsInvalid'; Inspector = '' }
}

function Test-HttpsEndpoint {
    param($Ep)
    $hostName = [string]$Ep.Host
    $o = [ordered]@{
        Host = $hostName; Category = $Ep.Category; DocRef = $Ep.Doc; Route = ''; PacMs = 0; PacLookupError = ''; DnsMs = 0; DnsStatus = ''; Ips = ''
        SyntheticDns = $false; HttpsMs = 0; HttpStatus = ''; HttpBlock = ''; HttpReached = $false; TlsReceived = $false; LeafSubject = ''; LeafIssuer = ''; LeafThumbprint = ''
        LeafNotAfter = ''; RootSubject = ''; RootThumbprint = ''; SslErrors = ''; TlsVerdict = 'NoTls'; Inspector = ''; Error = ''
    }
    $t0 = Get-Date
    $uri = New-Object System.Uri("https://$hostName/")
    $proxy = [System.Net.WebRequest]::GetSystemWebProxy()
    $proxy.Credentials = [System.Net.CredentialCache]::DefaultCredentials
    try {
        $pu = $proxy.GetProxy($uri)
        if ($proxy.IsBypassed($uri) -or $pu.AbsoluteUri -eq $uri.AbsoluteUri) { $o.Route = 'DIRECT' }
        else { $o.Route = ('PROXY {0}:{1}' -f $pu.Host, $pu.Port) }
    }
    catch { $o.Route = 'UNKNOWN (PAC error)'; $o.PacLookupError = $_.Exception.Message }
    $o.PacMs = Get-ElapsedMs $t0

    $t0 = Get-Date
    try {
        $ipList = @([System.Net.Dns]::GetHostAddresses($hostName) | ForEach-Object { $_.IPAddressToString })
        if ($ipList.Count -eq 0) { throw 'No address returned' }
        $o.DnsStatus = 'OK'
        $o.Ips = ($ipList -join ', ')
        foreach ($a in $ipList) { if (Test-SyntheticIp $a) { $o.SyntheticDns = $true } }
    }
    catch {
        if ($o.Route -like 'PROXY*') { $o.DnsStatus = 'ProxyDNS' } else { $o.DnsStatus = 'Error' }
    }
    $o.DnsMs = Get-ElapsedMs $t0

    $certState = @{ Captured = $false; LeafSubject = ''; LeafIssuer = ''; LeafThumb = ''; LeafNotAfter = ''; RootSubject = ''; RootThumb = ''; SslErrors = 'None'; ChainCount = 0 }
    $t0 = Get-Date
    $oldProto = [System.Net.ServicePointManager]::SecurityProtocol
    $protoTouched = $false
    try {
        # SecurityProtocol 0 (SystemDefault) lets the OS negotiate TLS 1.2/1.3; only an explicit legacy-only value is raised, and restored afterwards
        if ([int]$oldProto -ne 0 -and (([int]$oldProto -band [int][System.Net.SecurityProtocolType]::Tls12) -eq 0)) {
            [System.Net.ServicePointManager]::SecurityProtocol = ($oldProto -bor [System.Net.SecurityProtocolType]::Tls12)
            $protoTouched = $true
        }
        foreach ($method in @('HEAD', 'GET')) {
            $certState = @{ Captured = $false; LeafSubject = ''; LeafIssuer = ''; LeafThumb = ''; LeafNotAfter = ''; RootSubject = ''; RootThumb = ''; SslErrors = 'None'; ChainCount = 0 }
            $o.HttpStatus = ''; $o.Error = ''
            $retry = $false
            try {
                $req = [System.Net.HttpWebRequest]::Create($uri)
                $req.Method = $method
                $req.AllowAutoRedirect = $false
                $req.Timeout = 7000
                $req.ReadWriteTimeout = 7000
                $req.KeepAlive = $false
                $req.ConnectionGroupName = [Guid]::NewGuid().ToString()
                $req.UserAgent = 'RemoteHelpDiag/' + $Script:ToolVersion
                $req.Proxy = $proxy
                if ($req.PSObject.Properties['ServerCertificateValidationCallback']) {
                    $req.ServerCertificateValidationCallback = {
                        param($sender, $cert, $chain, $errors)
                        try {
                            if ($null -ne $cert) {
                                $c2 = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($cert)
                                $certState.LeafSubject = [string]$c2.Subject
                                $certState.LeafIssuer = [string]$c2.Issuer
                                $certState.LeafThumb = [string]$c2.Thumbprint
                                $certState.LeafNotAfter = $c2.NotAfter.ToString('yyyy-MM-dd')
                                if ($null -ne $chain -and $chain.ChainElements.Count -gt 0) {
                                    $rc = $chain.ChainElements[$chain.ChainElements.Count - 1].Certificate
                                    $certState.RootSubject = [string]$rc.Subject
                                    $certState.RootThumb = [string]$rc.Thumbprint
                                    $certState.ChainCount = [int]$chain.ChainElements.Count
                                }
                                $certState.SslErrors = $errors.ToString()
                                $certState.Captured = $true
                            }
                        }
                        catch {}
                        return ($errors -eq [System.Net.Security.SslPolicyErrors]::None)
                    }.GetNewClosure()
                }
                $resp = $req.GetResponse()
                $o.HttpStatus = [string][int]$resp.StatusCode
                $resp.Close()
            }
            catch [System.Net.WebException] {
                $we = $_.Exception
                if ($we.Response) {
                    $o.HttpStatus = [string][int]$we.Response.StatusCode
                    $we.Response.Close()
                }
                else {
                    $o.Error = ('{0}: {1}' -f $we.Status, $we.Message)
                    if ($o.Error -match '\(407\)') { $o.HttpStatus = '407' }
                    $retry = (@('ReceiveFailure', 'ServerProtocolViolation', 'UnknownError', 'SendFailure') -contains [string]$we.Status)
                }
            }
            catch { $o.Error = $_.Exception.Message }
            if ($o.HttpStatus -or -not $retry -or $method -eq 'GET') { break }
        }
    }
    finally {
        if ($protoTouched) { [System.Net.ServicePointManager]::SecurityProtocol = $oldProto }
    }
    $o.HttpsMs = Get-ElapsedMs $t0

    if ($certState.Captured) {
        $o.TlsReceived = $true
        $o.LeafSubject = $certState.LeafSubject; $o.LeafIssuer = $certState.LeafIssuer
        $o.LeafThumbprint = $certState.LeafThumb; $o.LeafNotAfter = $certState.LeafNotAfter
        $o.RootSubject = $certState.RootSubject; $o.RootThumbprint = $certState.RootThumb
        $o.SslErrors = $certState.SslErrors
        $v = Get-TlsVerdict -Captured $true -SslErrors $certState.SslErrors -LeafIssuer $o.LeafIssuer -RootSubject $o.RootSubject -RootThumb $o.RootThumbprint -LeafSubject $o.LeafSubject -ChainCount $certState.ChainCount
        $o.TlsVerdict = $v.Verdict; $o.Inspector = $v.Inspector
    }
    elseif ($o.HttpStatus) { $o.TlsVerdict = 'CaptureUnavailable' }
    else { $o.TlsVerdict = 'NoTls' }
    # Only a completed TLS session without a local proxy 407 counts as reached, so rejected handshakes never skew the latency averages
    $o.HttpReached = [bool](($o.TlsVerdict -in 'Clean', 'UnpinnedTrustedRoot', 'SSL_INSPECTED') -and $o.HttpStatus -ne '407')

    if ($o.HttpStatus -eq '407') { $o.HttpBlock = 'ProxyAuth407' }
    elseif ($o.HttpStatus -eq '403' -and ($o.Route -like 'PROXY*' -or $o.TlsVerdict -eq 'SSL_INSPECTED')) { $o.HttpBlock = 'ProxyForbidden403' }
    $o.LeafIssuerCn = (Get-CnFromDn $o.LeafIssuer)
    $o.RootCn = (Get-CnFromDn $o.RootSubject)
    return [pscustomobject]$o
}

function Test-StunBinding {
    param([string]$Server, [int]$Port, [int]$TimeoutMs = 1200, [int]$Attempts = 2)
    $r = [pscustomobject]@{ Port = $Port; Ok = $false; Status = 'NoResponse'; RttMs = $null; Error = ''; Ip = ''; Attempts = 0 }
    $ips = @()
    try { $ips = @([System.Net.Dns]::GetHostAddresses($Server) | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork } | Select-Object -First 2) }
    catch { $r.Status = 'DnsFailed'; $r.Error = $_.Exception.Message; return $r }
    if ($ips.Count -eq 0) { $r.Status = 'DnsFailed'; $r.Error = 'No IPv4 address resolved'; return $r }
    for ($a = 0; $a -lt $Attempts; $a++) {
        $ip = $ips[$a % $ips.Count]
        $r.Attempts = $a + 1; $r.Ip = $ip.IPAddressToString
        $udp = $null
        try {
            $txId = New-Object byte[] 12
            [Array]::Copy([Guid]::NewGuid().ToByteArray(), 0, $txId, 0, 12)
            # RFC 5389 header (20 bytes): type(2) 0x0001 Binding Request | length(2) | magic cookie(4) 0x2112A442 | transaction ID(12)
            $req = New-Object byte[] 20
            $req[1] = 1
            $req[4] = 0x21; $req[5] = 0x12; $req[6] = 0xA4; $req[7] = 0x42
            [Array]::Copy($txId, 0, $req, 8, 12)
            $udp = New-Object System.Net.Sockets.UdpClient([System.Net.Sockets.AddressFamily]::InterNetwork)
            $udp.Client.ReceiveTimeout = $TimeoutMs
            $udp.Client.SendTimeout = $TimeoutMs
            $udp.Connect($ip, $Port)
            $t0 = Get-Date
            [void]$udp.Send($req, $req.Length)
            $ep = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
            $resp = $udp.Receive([ref]$ep)
            $rtt = Get-ElapsedMs $t0
            $valid = $false; $isError = $false
            if ($resp.Length -lt 20) { $r.Error = 'Response shorter than 20 bytes' }
            else {
                # Response types: 0x0101 Binding Success, 0x0111 Binding Error. Attributes are TLVs padded to 4 bytes; 0x0001 MAPPED-ADDRESS / 0x0020 XOR-MAPPED-ADDRESS are required on success
                $type = (([int]$resp[0] -shl 8) -bor [int]$resp[1])
                $msgLen = (([int]$resp[2] -shl 8) -bor [int]$resp[3])
                if ($type -ne 0x0101 -and $type -ne 0x0111) { $r.Error = ('Unexpected STUN message type 0x{0:X4}' -f $type) }
                elseif ($resp[4] -ne 0x21 -or $resp[5] -ne 0x12 -or $resp[6] -ne 0xA4 -or $resp[7] -ne 0x42) { $r.Error = 'Magic cookie mismatch' }
                elseif (($msgLen % 4) -ne 0 -or $resp.Length -ne (20 + $msgLen)) { $r.Error = ('STUN length mismatch (header {0}, datagram {1} bytes)' -f $msgLen, $resp.Length) }
                else {
                    $txOk = $true
                    for ($i = 0; $i -lt 12; $i++) { if ($resp[8 + $i] -ne $txId[$i]) { $txOk = $false; break } }
                    if (-not $txOk) { $r.Error = 'Transaction ID mismatch' }
                    elseif ($type -eq 0x0111) { $isError = $true }
                    else {
                        $pos = 20; $end = 20 + $msgLen; $mapped = $false; $malformed = $false
                        while ($pos + 4 -le $end) {
                            $aType = (([int]$resp[$pos] -shl 8) -bor [int]$resp[$pos + 1])
                            $aLen = (([int]$resp[$pos + 2] -shl 8) -bor [int]$resp[$pos + 3])
                            $padded = ($aLen + 3) -band (-bnot 3)
                            if ($pos + 4 + $padded -gt $end) { $malformed = $true; break }
                            if ($aType -eq 0x0001 -or $aType -eq 0x0020) { $mapped = $true }
                            $pos += 4 + $padded
                        }
                        if ($malformed) { $r.Error = 'Malformed STUN attribute list' }
                        elseif (-not $mapped) { $r.Error = 'Binding Success without MAPPED-ADDRESS / XOR-MAPPED-ADDRESS' }
                        else { $valid = $true }
                    }
                }
            }
            if ($valid) { $r.Ok = $true; $r.Status = 'Open'; $r.RttMs = $rtt; $r.Error = ''; break }
            if ($isError) { $r.Status = 'BindingError'; $r.RttMs = $rtt; $r.Error = 'Server answered with a STUN Binding Error Response (0x0111)'; break }
            $r.Status = 'InvalidResponse'
        }
        catch {
            $r.Status = 'NoResponse'
            $r.Error = $_.Exception.Message
        }
        finally { if ($udp) { $udp.Close() } }
    }
    return $r
}

function Test-StunPath {
    $server = 'worldaz.turn.teams.microsoft.com'
    $prefix = ('Teams/ACS STUN probe ({0}:3478)' -f $server)
    $first = Test-StunBinding -Server $server -Port 3478 -TimeoutMs 1200 -Attempts 2
    $tests = @($first)
    $okPort = 0
    $rtt = $first.RttMs
    if ($first.Ok) { $okPort = 3478 }
    elseif ($first.Status -ne 'DnsFailed' -and $first.Status -ne 'BindingError') {
        foreach ($p in 3479, 3480, 3481) {
            $t = Test-StunBinding -Server $server -Port $p -TimeoutMs 1000 -Attempts 1
            $tests += $t
            if ($t.Ok -and -not $okPort) { $okPort = $p; $rtt = $t.RttMs }
        }
    }
    switch ($first.Status) {
        'Open' { $expl = ('{0}: UDP 3478 open (RFC 5389 Binding Success Response validated). This checks the generic Teams/ACS STUN endpoint, not the session-specific relay that ACS allocates.' -f $prefix) }
        'DnsFailed' { $expl = ('{0}: DNS resolution failed ({1}); UDP reachability was not tested.' -f $prefix, $first.Error) }
        'BindingError' { $expl = ('{0}: the server answered with a STUN Binding Error Response, so UDP 3478 is reachable from this device; the error itself comes from the STUN service.' -f $prefix) }
        'InvalidResponse' { $expl = ('{0}: a UDP reply arrived but was not a valid STUN Binding Success Response ({1}); a firewall or SSL/UDP inspection device may be rewriting the traffic.' -f $prefix, $first.Error) }
        default { $expl = ('{0}: No UDP 3478 response observed after {1} attempt(s). A single probe cannot distinguish a firewall block from packet loss; if media setup is slow, confirm UDP 3478-3481 egress and compare with a known-good network.' -f $prefix, $first.Attempts) }
    }
    if (-not $first.Ok -and $okPort) { $expl += (' UDP {0} answered; media only uses it if the client is allowed to select that port.' -f $okPort) }
    return [pscustomobject]@{
        Server = $server; Status = $first.Status; UdpStunReachable = [bool]$first.Ok; AnyUdpReachable = [bool]($okPort -gt 0 -or $first.Status -eq 'BindingError'); WorkingPort = $okPort
        StunRttMs = $rtt; Explanation = $expl; Tests = @($tests)
    }
}

function Invoke-ConnectivityTests {
    param([string]$Region = 'Global', [bool]$IncludeUnattended = $false)
    $eps = @(Get-EndpointList -Region $Region -IncludeUnattended $IncludeUnattended)
    $rows = @()
    $i = 0
    foreach ($ep in $eps) {
        $i++
        Write-Host ('  [{0,2}/{1}] {2}' -f $i, $eps.Count, $ep.Host) -ForegroundColor DarkGray
        $rows += (Test-HttpsEndpoint -Ep $ep)
    }
    Write-Host '  UDP 3478 STUN probe' -ForegroundColor DarkGray
    $stun = Test-StunPath
    return [pscustomobject]@{
        Endpoints = @($rows); Stun = $stun; CaptureAvailable = $true; LanguageMode = $Script:LanguageMode
        CloudRegion = $Region; IncludeUnattended = $IncludeUnattended
    }
}

#endregion


#region Event log collection and session reconstruction

$Script:AppCrashRx = 'RemoteHelp|RhService|RemoteHelpRDP|msedgewebview2'
$Script:RhCrashRx = 'RemoteHelp\.exe|RhService\.exe|RemoteHelpRDP\.exe'

function Get-MachineKey {
    param([string]$Name)
    if ([string]::IsNullOrEmpty($Name)) { return '' }
    return $Name.Split('.')[0].ToUpperInvariant()
}

function ConvertTo-EventRecord {
    param($Event, [string]$Channel)
    $props = @()
    try { $props = @(foreach ($p in $Event.Properties) { [string]$p.Value }) } catch { $props = @() }
    $msg = $null
    try { $msg = $Event.Message } catch {}
    $utc = $Event.TimeCreated.ToUniversalTime()
    $rid = [int64]0
    try { $rid = [int64]$Event.RecordId } catch {}
    return [pscustomobject]@{
        TimeUtc = $utc; Time = $utc.ToLocalTime(); Channel = $Channel; Id = [int]$Event.Id; Level = [int]$Event.Level
        Provider = [string]$Event.ProviderName; ProcessId = [int]$Event.ProcessId; Machine = (Get-MachineKey ([string]$Event.MachineName))
        RecordId = $rid; Message = $msg; Props = @($props)
    }
}

function Get-EventKey {
    param($Rec)
    return ('{0}|{1}|{2}|{3}|{4}' -f $Rec.Machine, $Rec.Channel, $Rec.RecordId, $Rec.TimeUtc.Ticks, $Rec.Id)
}

function Read-Events {
    param([string]$LogName, [string]$Path, $Since, [int[]]$Ids, [int[]]$Levels, [string]$Provider, [int]$Max = 20000)
    $f = @{}
    if ($Path) { $f['Path'] = $Path } else { $f['LogName'] = $LogName }
    if ($Since) { $f['StartTime'] = $Since }
    if ($Ids) { $f['Id'] = $Ids }
    if ($Levels) { $f['Level'] = $Levels }
    if ($Provider) { $f['ProviderName'] = $Provider }
    $res = [pscustomobject]@{ Status = 'OK'; Error = ''; Truncated = $false; Events = @() }
    try {
        $ev = @(Get-WinEvent -FilterHashtable $f -MaxEvents $Max -ErrorAction Stop)
        $res.Events = $ev
        if ($ev.Count -eq 0) { $res.Status = 'Empty' }
        $res.Truncated = ($ev.Count -ge $Max)
    }
    catch {
        $fq = [string]$_.FullyQualifiedErrorId
        $reason = [string]$_.CategoryInfo.Reason
        $msg = [string]$_.Exception.Message
        $res.Error = $msg
        if ($fq -like '*NoMatchingEventsFound*') { $res.Status = 'Empty'; $res.Error = '' }
        elseif ($reason -eq 'UnauthorizedAccessException' -or $fq -like '*UnauthorizedAccess*' -or $msg -match '(?i)unauthorized|access is denied') { $res.Status = 'AccessDenied' }
        elseif ($fq -like '*NoMatchingLogsFound*' -or $fq -like '*EventLogNotFound*' -or $msg -match '(?i)There is not an event log|channel could not be found|specified channel') { $res.Status = 'ChannelNotFound' }
        else { $res.Status = 'ReadError' }
    }
    return $res
}

function Get-EventText {
    param($Rec)
    $t = ''
    if ($Rec.Message) { $t = [string]$Rec.Message }
    if (-not $t -and $Rec.Props.Count -gt 0) { $t = ($Rec.Props -join ' | ') }
    $t = ($t -replace '\s+', ' ').Trim()
    if ($t.Length -gt 600) { $t = $t.Substring(0, 600) + '...' }
    return $t
}

function Import-EventSet {
    param([string]$Channel, [string]$Label, [string]$LogName, [string]$Path, $Since, [int[]]$Ids, [int[]]$Levels, [string]$Provider, [int]$Max = 20000, [string]$ExpectLog, [string]$TextFilterRx)
    $r = Read-Events -LogName $LogName -Path $Path -Since $Since -Ids $Ids -Levels $Levels -Provider $Provider -Max $Max
    $skipped = 0
    $recs = @(foreach ($e in $r.Events) {
            $ln = ''
            try { $ln = [string]$e.LogName } catch {}
            if ($ExpectLog -and $ln -and $ln -ne $ExpectLog) { $skipped++; continue }
            $rec = ConvertTo-EventRecord $e $Channel
            if ($TextFilterRx -and -not ((((Get-EventText $rec) + ' ' + ($rec.Props -join ' ')) -match $TextFilterRx))) { continue }
            $rec
        })
    $status = $r.Status
    if ($status -eq 'OK' -and $recs.Count -eq 0) { $status = 'Empty' }
    $err = $r.Error
    if ($skipped -gt 0) { $err = (($err + ' ' + ('{0} event(s) skipped: file belongs to a different channel than expected ({1}).' -f $skipped, $ExpectLog)).Trim()) }
    $diag = [pscustomobject]@{ Source = $Label; Channel = $Channel; Kind = 'Read'; Status = $status; Count = $recs.Count; Skipped = $skipped; Truncated = [bool]$r.Truncated; Error = $err }
    return [pscustomobject]@{ Records = @($recs); Diag = $diag }
}

function Remove-DuplicateEvents {
    param($Records)
    $seen = @{}
    return @(foreach ($e in @($Records)) {
            $k = Get-EventKey $e
            if (-not $seen.ContainsKey($k)) { $seen[$k] = $true; $e }
        })
}

function Get-EventSources {
    param([string[]]$OfflinePath, [int]$Days, [string]$RawDir)
    $since = $null
    if (-not $OfflinePath) { $since = (Get-Date).AddDays(-$Days) }
    $rh = @(); $aad = @(); $sch = @(); $app = @(); $ra = @(); $sources = @(); $diag = @()
    $logInfo = [ordered]@{ Exists = $false; RecordCount = 0; MaxSizeKB = 0; Note = '' }

    $schIds = @(36870, 36874, 36887, 36888)
    $nameRh = 'Microsoft-Windows-RemoteHelp/Operational'
    $nameAad = 'Microsoft-Windows-AAD/Operational'
    $nameRa = 'Microsoft-Windows-RemoteAssistance/Operational'

    if (-not $OfflinePath) {
        try {
            $li = Get-WinEvent -ListLog $nameRh -ErrorAction Stop
            $logInfo.Exists = $true; $logInfo.RecordCount = [int64]$li.RecordCount; $logInfo.MaxSizeKB = [math]::Round($li.MaximumSizeInBytes / 1KB)
        }
        catch { $logInfo.Note = 'Log channel Microsoft-Windows-RemoteHelp/Operational not present (Remote Help never installed or run on this device).' }
        $set = Import-EventSet -Channel 'RemoteHelp' -Label $nameRh -LogName $nameRh -Since $since
        $rh += $set.Records; $diag += $set.Diag
        $set = Import-EventSet -Channel 'AAD' -Label $nameAad -LogName $nameAad -Since $since -Levels @(1, 2, 3)
        $aad += $set.Records; $diag += $set.Diag
        $set = Import-EventSet -Channel 'Schannel' -Label 'System (Schannel)' -LogName 'System' -Since $since -Ids $schIds -Provider 'Schannel'
        $sch += $set.Records; $diag += $set.Diag
        $set = Import-EventSet -Channel 'AppCrash' -Label 'Application (crash/hang)' -LogName 'Application' -Since $since -Ids @(1000, 1002) -TextFilterRx $Script:AppCrashRx
        $app += $set.Records; $diag += $set.Diag
        $set = Import-EventSet -Channel 'RemoteAssistance' -Label $nameRa -LogName $nameRa -Since $since -Max 2000
        $ra += $set.Records; $diag += $set.Diag
        $sources += ('Live event logs (last ' + $Days + ' days)')
        $hours = [int64]$Days * 24 * 3600 * 1000
        $exports = @(
            @{ Channel = 'RemoteHelp'; Log = $nameRh; File = 'RemoteHelp-Operational.evtx'; Query = "*[System[TimeCreated[timediff(@SystemTime) <= $hours]]]" },
            @{ Channel = 'RemoteAssistance'; Log = $nameRa; File = 'RemoteAssistance-Operational.evtx'; Query = "*[System[TimeCreated[timediff(@SystemTime) <= $hours]]]" },
            @{ Channel = 'AAD'; Log = $nameAad; File = 'AAD-Operational.evtx'; Query = "*[System[(Level<=3) and TimeCreated[timediff(@SystemTime) <= $hours]]]" },
            @{ Channel = 'Schannel'; Log = 'System'; File = 'System-Schannel.evtx'; Query = "*[System[Provider[@Name='Schannel'] and (EventID=36870 or EventID=36874 or EventID=36887 or EventID=36888) and TimeCreated[timediff(@SystemTime) <= $hours]]]" },
            @{ Channel = 'AppCrash'; Log = 'Application'; File = 'Application-Crashes.evtx'; Query = "*[System[(Provider[@Name='Application Error'] or Provider[@Name='Application Hang']) and TimeCreated[timediff(@SystemTime) <= $hours]]]" }
        )
        # Raw .evtx exports are unredacted; they are written only when the caller passes a RawDir (-IncludeRawLogs)
        if (-not $RawDir) { $exports = @() }
        foreach ($x in $exports) {
            $target = Join-Path $RawDir $x.File
            $notFound = @($diag | Where-Object { $_.Kind -eq 'Read' -and $_.Channel -eq $x.Channel -and $_.Status -eq 'ChannelNotFound' }).Count -gt 0
            if ($notFound) {
                $diag += [pscustomobject]@{ Source = $x.File; Channel = $x.Channel; Kind = 'Export'; Status = 'Skipped'; Count = 0; Skipped = 0; Truncated = $false; Error = 'Channel not found on this device.' }
                continue
            }
            $st = 'Exported'; $err = ''
            try {
                $out = & "$env:SystemRoot\System32\wevtutil.exe" epl $x.Log $target "/q:$($x.Query)" /ow:true 2>&1
                if ($LASTEXITCODE -ne 0) {
                    $st = 'Failed'; $err = ('wevtutil exit code {0}: {1}' -f $LASTEXITCODE, (($out | Out-String).Trim()))
                    if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force -ErrorAction SilentlyContinue }
                }
                elseif (-not (Test-Path -LiteralPath $target)) { $st = 'Failed'; $err = 'wevtutil reported success but no file was created.' }
            }
            catch { $st = 'Failed'; $err = $_.Exception.Message }
            $diag += [pscustomobject]@{ Source = $x.File; Channel = $x.Channel; Kind = 'Export'; Status = $st; Count = 0; Skipped = 0; Truncated = $false; Error = $err }
        }
    }
    else {
        $all = @(Get-ChildItem -LiteralPath $OfflinePath -Recurse -File -Filter '*.evtx' -ErrorAction SilentlyContinue)
        $pick = { param($rx) @($all | Where-Object { $_.Name -match $rx }) }
        # Standard Windows / TSS names (including %4 encoded channel names) plus this tool's own RawLogs export names
        $rhFiles = & $pick '(?i)RemoteHelp.*Operational.*\.evtx$'
        $raFiles = & $pick '(?i)RemoteAssistance.*Operational.*\.evtx$'
        $aadFiles = & $pick '(?i)AAD.*Operational.*\.evtx$'
        $sysFiles = & $pick '(?i)(^|[\\/]|_)(?<!%4)System(-Schannel)?\.evtx$'
        $appFiles = & $pick '(?i)(^|[\\/]|_)(?<!%4)Application(-Crashes)?\.evtx$'
        $logInfo.Exists = ($rhFiles.Count -gt 0)
        if ($rhFiles.Count -eq 0) { $logInfo.Note = 'No *RemoteHelp*Operational*.evtx file found under the offline path.' }
        foreach ($f in $rhFiles) {
            $set = Import-EventSet -Channel 'RemoteHelp' -Label $f.FullName -Path $f.FullName -ExpectLog $nameRh
            $rh += $set.Records; $diag += $set.Diag; $sources += $f.FullName
        }
        foreach ($f in $raFiles) {
            $set = Import-EventSet -Channel 'RemoteAssistance' -Label $f.FullName -Path $f.FullName -Max 2000 -ExpectLog $nameRa
            $ra += $set.Records; $diag += $set.Diag; $sources += $f.FullName
        }
        foreach ($f in $aadFiles) {
            $set = Import-EventSet -Channel 'AAD' -Label $f.FullName -Path $f.FullName -Levels @(1, 2, 3) -ExpectLog $nameAad
            $aad += $set.Records; $diag += $set.Diag; $sources += $f.FullName
        }
        foreach ($f in $sysFiles) {
            $set = Import-EventSet -Channel 'Schannel' -Label $f.FullName -Path $f.FullName -Ids $schIds -Provider 'Schannel' -ExpectLog 'System'
            $sch += $set.Records; $diag += $set.Diag; $sources += $f.FullName
        }
        foreach ($f in $appFiles) {
            $set = Import-EventSet -Channel 'AppCrash' -Label $f.FullName -Path $f.FullName -Ids @(1000, 1002) -ExpectLog 'Application' -TextFilterRx $Script:AppCrashRx
            $app += $set.Records; $diag += $set.Diag; $sources += $f.FullName
        }
    }
    $rh = @(Remove-DuplicateEvents $rh | Sort-Object TimeUtc)
    $aad = @(Remove-DuplicateEvents $aad | Sort-Object TimeUtc)
    $sch = @(Remove-DuplicateEvents $sch | Sort-Object TimeUtc)
    $app = @(Remove-DuplicateEvents $app | Sort-Object TimeUtc)
    $ra = @(Remove-DuplicateEvents $ra | Sort-Object TimeUtc)
    if ($OfflinePath) { $logInfo.RecordCount = $rh.Count }
    $machines = @((@($rh) + @($aad) + @($sch) + @($app) + @($ra)) | ForEach-Object { $_.Machine } | Where-Object { $_ } | Select-Object -Unique)
    return [pscustomobject]@{
        RemoteHelp = $rh; Aad = $aad; Schannel = $sch; AppCrash = $app; RemoteAssistance = $ra
        Sources = @($sources); RhLog = [pscustomobject]$logInfo; Machines = $machines; Diagnostics = @($diag)
    }
}

function Protect-RhSecret {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    $t = $Text
    # JSON string values whose key names a credential; the value may contain escaped quotes or be cut off before its closing quote
    $t = [regex]::Replace($t, '(?i)("[^"\\]*(?:token|ticket|secret|password|api[_-]?key|authcode|assertion|authorization)[^"\\]*"\s*:\s*")(?:\\.|[^"\\])*"?', '$1<REDACTED>"')
    $t = [regex]::Replace($t, '(?i)\b(access_token|id_token|refresh_token|code|ticket|sig|sas)=([^&\s"'']+)', '$1=<REDACTED>')
    $t = [regex]::Replace($t, '(?i)\bBearer\s+[A-Za-z0-9\-._~+/]+=*', 'Bearer <REDACTED>')
    return $t
}

function Get-RemoteHelpMessage {
    param($Rec)
    $m = Protect-RhSecret (Get-RemoteHelpMessageRaw $Rec)
    if ($m -and $m.Length -gt 400) { $m = $m.Substring(0, 400) + '...' }
    return $m
}

function Get-RemoteHelpMessageRaw {
    param($Rec)
    $p = $Rec.Props
    $p0 = ''; $p1 = ''; $p2 = ''; $p3 = ''
    if ($p.Count -gt 0) { $p0 = $p[0] }
    if ($p.Count -gt 1) { $p1 = $p[1] }
    if ($p.Count -gt 2) { $p2 = $p[2] }
    if ($p.Count -gt 3) { $p3 = $p[3] }
    switch ($Rec.Id) {
        1 { return 'RemoteHelp.exe launched' }
        2 { return 'RemoteHelpRDP.exe launched (RDP media stage started)' }
        3 { return 'Incoming GetSystemInfo command' }
        4 { return "Incoming cmd Message: $p0" }
        5 { return "JS messaging state: $p0" }
        6 { return "App SKU: $p0" }
        7 { return "Command: $p0 | Result: $p1" }
        8 { return "Navigating to URL: $p0" }
        9 { return "Called RPC function: $p0" }
        10 { return "CRITICAL Error in ${p0}:${p1} fn=$p2 err=$p3" }
        11 { return "SD disabled via: $p0" }
        12 { return "Warning: $p0" }
        13 { return "ERROR: $p0" }
        14 { return "INFO: $p0" }
        15 { return "Invalid CLI args: $p0" }
        16 {
            $hr = $p3
            try { $hr = '{0:X8}' -f [uint32]([int64]$p3 -band 0xFFFFFFFFL) } catch {}
            return "Trace: ${p0}:${p1} $p2 HRESULT=0x$hr"
        }
        default {
            if ($Rec.Message) { return [string]$Rec.Message }
            return ('Event {0} ({1})' -f $Rec.Id, ($p -join ' | '))
        }
    }
}

function New-Step {
    param($Rec, [datetime]$StartUtc, [string]$Message)
    $ms = [int64]($Rec.TimeUtc - $StartUtc).TotalMilliseconds
    return [pscustomobject]@{
        Time = (Format-LocalTime $Rec.TimeUtc 'yyyy-MM-dd HH:mm:ss.fff'); _t = $Rec.TimeUtc
        OffsetMs = $ms; Offset = (Format-Offset $ms)
        DeltaMs = 0; Channel = $Rec.Channel; Id = $Rec.Id; Level = $Rec.Level; Message = $Message; Slowest = $false
    }
}

function Test-RhBenignTrace {
    # ID 13 trace noise: Element not found (0x80070490) polls from RdpClientActiveX / ApplicationSetup / AppWindow, plus 0x87BD0005 from AppWindow.cpp(263|320)
    param([string]$Text)
    if ($Text -notmatch '(?i)(80070490|87BD0005)') { return $false }
    $rest = ($Text -replace '(?i)80070490|87BD0005', '')
    if ($rest -match '(?i)\b8[0-9A-F]{7}\b') { return $false }
    if ($Text -match '(?i)87BD0005' -and $Text -notmatch '(?i)AppWindow\.cpp\((263|320)\)') { return $false }
    return $true
}

function Get-RhStepItems {
    # Builds waterfall steps and suppresses duplicate wrapper trace lines (ID 16) and bursts of benign ID 13 polls
    param($Events, [datetime]$StartUtc)
    $ev = @($Events)
    $id14ms = @{}
    foreach ($e in $ev) { if ($e.Id -eq 14) { $id14ms[[string][int64][math]::Floor($e.TimeUtc.Ticks / 10000)] = $true } }
    $steps = @()
    $suppressed = 0
    $burst = $null
    foreach ($e in $ev) {
        if ($e.Id -eq 16 -and $e.Props.Count -ge 4) {
            $leaf = ([string]$e.Props[0] -split '[\\/]')[-1]
            $line = [string]$e.Props[1]
            $hr = [string]$e.Props[3]
            $skip = $false
            if ($leaf -eq 'WebViewEvents.cpp' -and $line -eq '131') { $skip = $true }
            elseif ($leaf -eq 'CommandHandlersImpl.cpp' -and $line -eq '94') { $skip = $true }
            elseif ($leaf -eq 'CommandHandlersImpl.cpp' -and $line -eq '99' -and ($hr -eq '0' -or $hr -eq '1150')) { $skip = $true }
            elseif ($leaf -eq 'CommandRequests.cpp' -and $line -eq '98') { $skip = $true }
            elseif ($leaf -eq 'ApplicationSetup.cpp' -and $line -eq '587') {
                $ms = [int64][math]::Floor($e.TimeUtc.Ticks / 10000)
                if ($id14ms.ContainsKey([string]$ms) -or $id14ms.ContainsKey([string]($ms - 1)) -or $id14ms.ContainsKey([string]($ms + 1))) { $skip = $true }
            }
            if ($skip) { $suppressed++; continue }
        }
        if ($e.Id -eq 13 -and (Test-RhBenignTrace ($e.Props -join ' '))) {
            if ($burst -and ($e.TimeUtc - $burst.Last).TotalSeconds -le 2) { $burst.N++; $burst.Last = $e.TimeUtc; $suppressed++ }
            else {
                if ($burst) { $steps += (New-Step -Rec $burst.First -StartUtc $StartUtc -Message ('Trace burst: {0} x RdpClientActiveX/AppWindow 0x80070490 (Element not found - benign COM poll)' -f $burst.N)) }
                $burst = @{ First = $e; Last = $e.TimeUtc; N = 1 }
            }
            continue
        }
        $steps += (New-Step -Rec $e -StartUtc $StartUtc -Message (Get-RemoteHelpMessage $e))
    }
    if ($burst) { $steps += (New-Step -Rec $burst.First -StartUtc $StartUtc -Message ('Trace burst: {0} x RdpClientActiveX/AppWindow 0x80070490 (Element not found - benign COM poll)' -f $burst.N)) }
    return [pscustomobject]@{ Steps = @($steps); Suppressed = $suppressed }
}

function Build-Sessions {
    param($Sources)
    $rhEvents = @($Sources.RemoteHelp | Sort-Object TimeUtc)
    $groupMap = @{}
    $sid = 0
    $machines = @($rhEvents | ForEach-Object { $_.Machine } | Select-Object -Unique)
    foreach ($m in $machines) {
        $cur = -1; $prev = $null
        foreach ($e in @($rhEvents | Where-Object { $_.Machine -eq $m })) {
            $new = ($cur -lt 0)
            if (-not $new) {
                $gap = ($e.TimeUtc - $prev.TimeUtc).TotalSeconds
                if ($e.Id -eq 1 -or $gap -gt 600) { $new = $true }
                elseif ($e.ProcessId -ne 0 -and $prev.ProcessId -ne 0 -and $e.ProcessId -ne $prev.ProcessId -and -not ($e.Id -eq 2 -and $gap -le 5)) { $new = $true }
            }
            if ($new) { $sid++; $cur = $sid; $groupMap[$cur] = @() }
            $groupMap[$cur] += $e
            $prev = $e
        }
    }
    $order = @($groupMap.Keys | Sort-Object { $groupMap[$_][0].TimeUtc })

    $corrAll = @()
    $corrAll += @($Sources.Aad)
    $corrAll += @($Sources.Schannel)
    $corrAll += @($Sources.AppCrash)
    $corrAll += @($Sources.RemoteAssistance)
    $authRx = 'login\.microsoftonline|login\.microsoft\.com|login\.live|msauth|msftauth|/oauth2|/authorize|adfs|enterpriseregistration|device\.login'

    $sessions = @()
    $usedCorr = @{}
    $idx = 0
    foreach ($k in $order) {
        $g = @($groupMap[$k])
        $idx++
        $mach = $g[0].Machine
        $startU = $g[0].TimeUtc
        $endU = $g[$g.Count - 1].TimeUtc
        $dur = ($endU - $startU).TotalSeconds
        $n = $g.Count
        $tx = @(foreach ($e in $g) { ($e.Props -join ' ') })
        # Remote Help 5.2.x: RdpClientActiveX commands (setrdprelayconnectioninfo) then rdp_native_relay_connection_failed or an explicit connected marker.
        # Legacy builds only log ID 2 (RemoteHelpRDP.exe launched), which proves a launch attempt, not a connection.
        $iAttempt = -1; $iRdpExe = -1; $iRelayCfg = -1; $iFail = -1; $iConn = -1; $iConnLast = -1; $iUi13 = -1; $iRaw = -1; $iClosing = -1; $iFirst8 = -1; $iEarly = -1
        $cv = ''; $msi = ''; $wvRt = ''; $relayHost = ''; $acs = $false; $fatal = $false; $fatalText = ''
        for ($i = 0; $i -lt $n; $i++) {
            $e = $g[$i]; $t = $tx[$i]; $eid = $e.Id
            if ($eid -eq 2) { if ($iRdpExe -lt 0) { $iRdpExe = $i }; if ($iAttempt -lt 0) { $iAttempt = $i } }
            if ($eid -eq 8 -and $iFirst8 -lt 0) { $iFirst8 = $i }
            if (($eid -eq 4 -or $eid -eq 5) -and $iEarly -lt 0) { $iEarly = $i }
            if ($eid -eq 4 -or $eid -eq 7 -or $eid -eq 14 -or $eid -eq 16) {
                if ($iRelayCfg -lt 0 -and $t -match 'setrdprelayconnectioninfo|startrdpsession|launchrdp') {
                    $iRelayCfg = $i
                    if ($iAttempt -lt 0) { $iAttempt = $i }
                    if ($t -match '"hostname"\s*:\s*"([^"\r\n]+)') {
                        $relayHost = $Matches[1]
                        if ($t -notmatch '"hostname"\s*:\s*"[^"\r\n]+"') { $relayHost = $relayHost + '... (*.relay.support.services.microsoft.com)' }
                    }
                }
                if ($t -match 'rdp_native_connected|rdp_native_session_connected|sharersessionstarted|sessionconnected|screensharingstarted') { if ($iConn -lt 0) { $iConn = $i }; $iConnLast = $i }
                if ($eid -eq 4 -and $iUi13 -lt 0 -and $t -match '"windowupdate"\s*,\s*"context"\s*:\s*\{\s*"id"\s*:\s*13\b') { $iUi13 = $i }
                if ($eid -eq 4 -and $iRaw -lt 0 -and $t -match 'setrawendpoint') { $iRaw = $i }
                if ($iClosing -lt 0 -and $t -match 'notifyappclosing|sendappclose') { $iClosing = $i }
                if (-not $cv -and $t -match 'sendcvtonativeapp' -and $t -match '"cv"\s*:\s*"([^"]+)"') { $cv = $Matches[1] }
                if (-not $msi -and $t -match '"msiversion"\s*:\s*"([^"]+)"') { $msi = $Matches[1] }
                if ($eid -eq 4 -and -not $acs -and $t -match '"senderUserId"\s*:\s*"8:acs:') { $acs = $true }
            }
            if ($eid -eq 14 -and -not $wvRt -and $t -match 'WebView2 Found, Version:\s*([0-9.]+)') { $wvRt = $Matches[1] }
            if (($eid -eq 14 -or $eid -eq 16 -or $eid -eq 4 -or $eid -eq 13) -and $t -match 'rdp_native_relay_connection_failed|relay_connection_failed|rdp_connection_failed') { $iFail = $i }
            if ($eid -eq 10) { $fatal = $true; if (-not $fatalText) { $fatalText = (Get-RemoteHelpMessage $e) } }
            elseif ($eid -eq 13 -and -not (Test-RhBenignTrace $t)) { $fatal = $true; if (-not $fatalText) { $fatalText = (Get-RemoteHelpMessage $e) } }
        }
        $relayRecovered = ($iFail -ge 0 -and $iConnLast -gt $iFail)
        $relayFailed = ($iFail -ge 0 -and -not $relayRecovered)
        $relayU = $null
        if ($iAttempt -ge 0) { $relayU = $g[$iAttempt].TimeUtc } elseif ($iConn -ge 0) { $relayU = $g[$iConn].TimeUtc }
        $afterRelaySec = 0.0
        if ($relayU) { $afterRelaySec = ($endU - $relayU).TotalSeconds }
        $reachedRdp = ((-not $relayFailed) -and ($iConn -ge 0 -or $iRelayCfg -ge 0 -or $iRdpExe -ge 0))
        $setupEnd = $endU
        if ($relayU) { $setupEnd = $relayU }

        # Phase boundaries (monotonic, clamped to [StartUtc, EndUtc])
        $tFirst = $startU
        if ($iFirst8 -ge 0) { $tFirst = $g[$iFirst8].TimeUtc } elseif ($iEarly -ge 0) { $tFirst = $g[$iEarly].TimeUtc }
        $cands = @()
        if ($iUi13 -ge 0 -and $g[$iUi13].TimeUtc -le $setupEnd) { $cands += $g[$iUi13].TimeUtc }
        if ($iRaw -ge 0 -and $g[$iRaw].TimeUtc -le $setupEnd) { $cands += $g[$iRaw].TimeUtc }
        $authNav = @($g | Where-Object { $_.Id -eq 8 -and $_.Props.Count -gt 0 -and $_.Props[0] -match $authRx })
        $tReady = $tFirst
        if ($cands.Count -gt 0) { $tReady = @($cands | Sort-Object | Select-Object -Last 1)[0] }
        elseif ($authNav.Count -gt 0) {
            $lastAuth = $authNav[$authNav.Count - 1].TimeUtc
            $tReady = $lastAuth
            $post = @($g | Where-Object { ($_.Id -eq 5 -or $_.Id -eq 4) -and $_.TimeUtc -gt $lastAuth -and $_.TimeUtc -le $setupEnd } | Select-Object -First 1)
            if ($post.Count -gt 0) { $tReady = $post[0].TimeUtc }
        }
        else {
            # Never reached UI ready: WebView2 must load the app before ACS signaling can start, so all elapsed time stays in init (or auth navigation once ID 8 appeared)
            if ($iFirst8 -lt 0) { $tFirst = $setupEnd }
            $tReady = $setupEnd
        }
        $b1 = $tFirst
        if ($b1 -lt $startU) { $b1 = $startU }
        if ($b1 -gt $setupEnd) { $b1 = $setupEnd }
        $b2 = $tReady
        if ($b2 -lt $b1) { $b2 = $b1 }
        if ($b2 -gt $setupEnd) { $b2 = $setupEnd }
        $setupRaw = ($setupEnd - $startU).TotalSeconds
        $setupSec = [math]::Round($setupRaw, 1)
        $initSec = [math]::Round(($b1 - $startU).TotalSeconds, 1)
        $authSec = [math]::Round(($b2 - $b1).TotalSeconds, 1)
        $sigSec = [math]::Round($setupSec - $initSec - $authSec, 1)
        if ($sigSec -lt 0) { $sigSec = 0; $authSec = [math]::Round($setupSec - $initSec, 1) }
        $rdpSec = 0.0
        if ($relayU) { $rdpSec = [math]::Round(($endU - $relayU).TotalSeconds, 1) }

        $wStart = $startU.AddSeconds(-15)
        $wEnd = $endU.AddSeconds(30)
        $corr = @($corrAll | Where-Object { $_.Machine -eq $mach -and $_.TimeUtc -ge $wStart -and $_.TimeUtc -le $wEnd })
        foreach ($c in $corr) { $usedCorr[('{0}|{1}|{2}|{3}' -f $c.Machine, $c.Channel, $c.TimeUtc.Ticks, $c.Id)] = $true }

        $rhCrash = [bool](@($corr | Where-Object { $_.Channel -eq 'AppCrash' -and (((Get-EventText $_) + ' ' + ($_.Props -join ' ')) -match $Script:RhCrashRx) }).Count)
        $aadErr = $false
        if ($authNav.Count -gt 0 -or $iUi13 -lt 0) {
            $aWinStart = $startU.AddSeconds(-2); $aWinEnd = $endU.AddSeconds(5)
            $aadRx = '(?i)AADSTS50105|remotehelp|remote\s*assistance|endpoint\s*manager'
            $aadErr = [bool](@($corr | Where-Object {
                        if ($_.Channel -ne 'AAD' -or $_.Level -gt 2 -or $_.TimeUtc -lt $aWinStart -or $_.TimeUtc -gt $aWinEnd) { return $false }
                        $ae = $_
                        if (((Get-EventText $ae) + ' ' + ($ae.Props -join ' ')) -match $aadRx) { return $true }
                        return [bool](@($authNav | Where-Object { $ae.TimeUtc -ge $_.TimeUtc.AddSeconds(-2) -and $ae.TimeUtc -le $_.TimeUtc.AddSeconds(5) }).Count)
                    }).Count)
        }
        $hasError = ($fatal -or $rhCrash -or $aadErr)
        $outcome = ''; $cls = ''
        if ($relayFailed) { $outcome = 'Failed at RDP Relay (rdp_native_relay_connection_failed)'; $cls = 'bad' }
        elseif ($relayRecovered) { $outcome = 'Connected After Relay Retry'; $cls = 'warn' }
        elseif ($iConn -ge 0) {
            if ($setupSec -gt 30) { $outcome = ('Slow Connect ({0} setup)' -f (Format-Mmss $setupSec)); $cls = 'warn' }
            else { $outcome = 'Connected (RDP Session Started)'; $cls = 'good' }
        }
        elseif ($iRelayCfg -ge 0) {
            $outcome = 'RDP Relay Configured (Connection Outcome Unlogged)'
            if ($afterRelaySec -gt 15) { $cls = 'neutral' } else { $cls = 'warn' }
        }
        elseif ($iRdpExe -ge 0) { $outcome = 'RDP Process Launched (RemoteHelpRDP.exe)'; $cls = 'neutral' }
        elseif ($acs) { $outcome = 'ACS Matched - Ended Before RDP Relay'; $cls = 'warn' }
        elseif ($hasError) { $outcome = 'Failed Before RDP (Auth / App Error)'; $cls = 'bad' }
        elseif ($iUi13 -ge 0) { $outcome = 'App Ready - Idle / Closed Without Peer'; $cls = 'neutral' }
        elseif ($iClosing -ge 0 -and $dur -le 45) { $outcome = 'App Closed Before Ready (Partial Log)'; $cls = 'neutral' }
        elseif ($dur -gt 45) { $outcome = 'Aborted / Stuck in Auth or Signaling'; $cls = 'warn' }
        elseif ($dur -lt 15 -and $g.Count -le 3) { $outcome = 'App Opened Only (Short / No Attempt)'; $cls = 'neutral' }
        else { $outcome = 'Aborted / Stuck in Auth or Signaling'; $cls = 'warn' }
        $sev = 'Info'
        if ($cls -eq 'bad') { $sev = 'Critical' } elseif ($cls -eq 'warn') { $sev = 'Warning' } elseif ($cls -eq 'good') { $sev = 'Pass' }

        $stepInfo = Get-RhStepItems -Events $g -StartUtc $startU
        # Slowest step is measured on RemoteHelp-channel events only, so correlated AAD/Schannel/RemoteAssistance rows never split the bottleneck gap
        $rhSteps = @($stepInfo.Steps | Sort-Object _t)
        $maxDelta = [int64]0; $slowStep = $null
        for ($i = 1; $i -lt $rhSteps.Count; $i++) {
            $d = [int64]($rhSteps[$i]._t - $rhSteps[$i - 1]._t).TotalMilliseconds
            if ($rhSteps[$i]._t -le $setupEnd -and $d -gt $maxDelta) { $maxDelta = $d; $slowStep = $rhSteps[$i] }
        }
        $steps = @($rhSteps) + @(foreach ($c in $corr) { New-Step -Rec $c -StartUtc $startU -Message (Protect-RhSecret (Get-EventText $c)) })
        $sorted = @($steps | Sort-Object _t)
        for ($i = 1; $i -lt $sorted.Count; $i++) { $sorted[$i].DeltaMs = [int64]($sorted[$i]._t - $sorted[$i - 1]._t).TotalMilliseconds }
        if ($slowStep) { $slowStep.Slowest = $true; $slowStep.DeltaMs = $maxDelta }
        $stepOut = @($sorted | ForEach-Object { [pscustomobject]@{ Time = $_.Time; OffsetMs = $_.OffsetMs; Offset = $_.Offset; DeltaMs = $_.DeltaMs; Channel = $_.Channel; Id = $_.Id; Level = $_.Level; Message = $_.Message; Slowest = $_.Slowest } })
        $relayTimeTxt = ''
        if ($iAttempt -ge 0) { $relayTimeTxt = (Format-LocalTime $g[$iAttempt].TimeUtc 'yyyy-MM-dd HH:mm:ss') }

        $sessions += [pscustomobject]@{
            SessionIndex = $idx; Machine = $mach; StartTime = (Format-LocalTime $startU 'yyyy-MM-dd HH:mm:ss'); EndTime = (Format-LocalTime $endU 'yyyy-MM-dd HH:mm:ss')
            StartTimeUtc = $startU.ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
            TotalDurationSec = [math]::Round($dur, 1); TotalDuration = (Format-Mmss $dur); ProcessId = $g[0].ProcessId
            InitWebViewSec = $initSec; AuthNavigationSec = $authSec
            SignalingHandshakeSec = $sigSec; RdpSessionSec = $rdpSec
            SetupBeforeRdpSec = $setupSec; SetupBeforeRdp = (Format-Mmss $setupRaw)
            ReachedRdpStage = $reachedRdp; RelayAttempted = ($iAttempt -ge 0); RelayConnected = ($iConn -ge 0); RelayFailed = $relayFailed; RelayRecovered = $relayRecovered; RelayAttemptTime = $relayTimeTxt; RelayHost = $relayHost
            AcsPeerSeen = $acs; CorrelationVector = $cv; AppMsiVersion = $msi; WebView2Runtime = $wvRt; FatalError = $fatalText
            Outcome = $outcome; OutcomeClass = $cls; Severity = $sev; EventCount = $g.Count; SuppressedTraceEvents = $stepInfo.Suppressed
            CorrelatedCount = $corr.Count; Steps = $stepOut
        }
    }
    $standalone = @(foreach ($c in @($Sources.AppCrash)) {
            if (-not $usedCorr.ContainsKey(('{0}|{1}|{2}|{3}' -f $c.Machine, $c.Channel, $c.TimeUtc.Ticks, $c.Id))) {
                [pscustomobject]@{ Time = (Format-LocalTime $c.TimeUtc 'yyyy-MM-dd HH:mm:ss'); Machine = $c.Machine; Channel = $c.Channel; Id = $c.Id; Message = (Get-EventText $c) }
            }
        })
    $list = @($sessions)
    if ($list.Count -gt 100) { $list = @($list | Select-Object -Last 100) }
    return [pscustomobject]@{ Sessions = $list; StandaloneAlerts = $standalone; TotalSessions = $sessions.Count; Machines = $machines }
}

#endregion


#region Findings, summary and console output

function Add-Finding {
    param([string]$Severity, [string]$Category, [string]$Title, [string]$Evidence, [string]$Remediation)
    [pscustomobject]@{ Severity = $Severity; Category = $Category; Title = $Title; Evidence = $Evidence; Remediation = $Remediation }
}

function Get-Findings {
    param($P)
    $eps = @($P.Connectivity.Endpoints)
    $app = $P.App
    $learnEp = 'https://learn.microsoft.com/en-us/intune/fundamentals/endpoints#remote-help'
    $learnPlan = 'https://learn.microsoft.com/en-us/intune/remote-help/plan'
    $learnDeploy = 'https://learn.microsoft.com/en-us/intune/remote-help/deploy'
    $learnTs = 'https://learn.microsoft.com/en-us/intune/remote-help/troubleshoot'
    $learnAcs = 'https://learn.microsoft.com/en-us/azure/communication-services/concepts/voice-video-calling/network-requirements'

    if ($eps.Count -gt 0) {
        $insp = @($eps | Where-Object { $_.TlsVerdict -eq 'SSL_INSPECTED' })
        $clean = @($eps | Where-Object { $_.TlsVerdict -eq 'Clean' })
        $invalid = @($eps | Where-Object { $_.TlsVerdict -eq 'TlsInvalid' })
        $capUnavail = @($eps | Where-Object { $_.TlsVerdict -eq 'CaptureUnavailable' })
        $unpinned = @($eps | Where-Object { $_.TlsVerdict -eq 'UnpinnedTrustedRoot' })
        if ($unpinned.Count -gt 0) {
            Add-Finding 'Warning' 'TLS' ('{0} of {1} endpoints chain to a trusted root that is not in the pinned Microsoft / public root list' -f $unpinned.Count, $eps.Count) ((@($unpinned | ForEach-Object { '{0}: root {1} ({2})' -f $_.Host, $_.RootCn, $_.RootThumbprint }) | Select-Object -First 6) -join '; ') 'The leaf was issued by Microsoft/DigiCert and validates locally, so this is most likely a Microsoft root rotation. Inspect the root thumbprint; if it is not a known Microsoft root, check for a TLS-inspecting proxy.'
        }
        if ($insp.Count -gt 0) {
            $cas = (@($insp | ForEach-Object { $_.Inspector } | Select-Object -Unique) -join '; ')
            $names = (@($insp | ForEach-Object { $_.Host }) -join ', ')
            Add-Finding 'Critical' 'TLS' ('SSL inspection detected on {0} of {1} Remote Help / ACS / PubSub / Intune endpoints' -f $insp.Count, $eps.Count) ('Intercepting CA: {0}. Hosts: {1}' -f $cas, $names) ('Exclude the Remote Help, ACS, Web PubSub and Entra endpoints and *.manage.microsoft.com from TLS inspection and authentication on the proxy / SWG. See ' + $learnEp + ' (Remote Help section).')
        }
        if ($invalid.Count -gt 0) {
            Add-Finding 'Critical' 'TLS' ('TLS certificate validation failed on {0} of {1} endpoints' -f $invalid.Count, $eps.Count) ((@($invalid | ForEach-Object { '{0} ({1})' -f $_.Host, $_.SslErrors }) | Select-Object -First 6) -join '; ') 'The certificate chain ends in a public root but failed validation (name mismatch, expiry or revocation), or an untrusted certificate was presented. Check the system clock, certificate store and any proxy that re-signs traffic.'
        }
        if ($capUnavail.Count -gt 0) {
            Add-Finding 'Info' 'TLS' ('TLS certificate chain could not be inspected on {0} endpoint(s)' -f $capUnavail.Count) 'HTTP reachability was confirmed, but the certificate chain could not be captured for these hosts. SSL inspection status is unknown for them.' 'Rerun the probe; if it persists, verify the certificate chain manually (for example with openssl s_client).'
        }
        if ($clean.Count -gt 0 -and $insp.Count -eq 0 -and $invalid.Count -eq 0 -and $capUnavail.Count -eq 0 -and $unpinned.Count -eq 0) {
            Add-Finding 'Pass' 'TLS' ('No SSL inspection detected ({0} of {1} endpoints presented a pinned public root chain)' -f $clean.Count, $eps.Count) 'Every captured chain validated and ends in a pinned Microsoft / public root CA.' ''
        }
        $failed = @($eps | Where-Object { $_.TlsVerdict -eq 'NoTls' })
        if ($failed.Count -gt 0) {
            Add-Finding 'Warning' 'Connectivity' ('{0} endpoint(s) did not complete a TLS handshake' -f $failed.Count) ((@($failed | ForEach-Object { '{0} ({1}{2})' -f $_.Host, $_.DnsStatus, $(if ($_.Error) { ': ' + $_.Error } else { '' }) })) -join '; ') ('Verify firewall/proxy allow rules for the listed hosts on TCP 443. See ' + $learnEp)
        }
        $b407 = @($eps | Where-Object { $_.HttpBlock -eq 'ProxyAuth407' })
        if ($b407.Count -gt 0) {
            Add-Finding 'Critical' 'Proxy' ('Proxy authentication required (HTTP 407) on {0} endpoint(s)' -f $b407.Count) ((@($b407 | ForEach-Object { '{0} via {1}' -f $_.Host, $_.Route }) | Select-Object -First 6) -join '; ') ('Microsoft requires unauthenticated proxy access for manage.microsoft.com and the Remote Help endpoints. Exempt them from proxy authentication. See ' + $learnEp)
        }
        $b403 = @($eps | Where-Object { $_.HttpBlock -eq 'ProxyForbidden403' })
        if ($b403.Count -gt 0) {
            Add-Finding 'Warning' 'Proxy' ('HTTP 403 via proxy / SWG on {0} endpoint(s)' -f $b403.Count) ((@($b403 | ForEach-Object { '{0} via {1}' -f $_.Host, $_.Route }) | Select-Object -First 6) -join '; ') 'Possible proxy URL filtering block. Note that unproxied Microsoft CDN endpoints such as wcpstatic.microsoft.com and edge.microsoft.com legitimately return 400/404 on the root path; only 403 through a proxy or inspection device is suspicious.'
        }
        $pacErr = @($eps | Where-Object { $_.PacLookupError })
        if ($pacErr.Count -gt 0) {
            Add-Finding 'Warning' 'Proxy' ('PAC lookup failed for {0} endpoint(s); proxy route is unknown' -f $pacErr.Count) ((@($pacErr | ForEach-Object { '{0}: {1}' -f $_.Host, $_.PacLookupError }) | Select-Object -First 3) -join ' | ') 'Fix the PAC script or its reachability; the effective route for these hosts could not be determined.'
        }
        $ok = @($eps | Where-Object { $_.HttpReached -and $_.HttpsMs -gt 0 })
        if ($ok.Count -gt 0) {
            $avg = [math]::Round((($ok | Measure-Object HttpsMs -Average).Average), 0)
            $max = ($ok | Measure-Object HttpsMs -Maximum).Maximum
            if ($avg -gt 800) { Add-Finding 'Warning' 'Latency' ('High HTTPS handshake latency (average {0} ms, max {1} ms)' -f $avg, $max) 'Includes PAC lookup, proxy CONNECT, DNS, TCP and TLS. Values above 800 ms add noticeable delay to every Remote Help connection stage.' 'Check proxy / SWG path, PAC logic, DNS resolver and VPN hairpinning. Bypass the Remote Help endpoints from the proxy where policy allows.' }
            else { Add-Finding 'Pass' 'Latency' ('HTTPS handshake latency OK (average {0} ms, max {1} ms)' -f $avg, $max) '' '' }
        }
        $slowPac = @($eps | Where-Object { $_.PacMs -gt 500 })
        if ($slowPac.Count -gt 0) { Add-Finding 'Warning' 'Proxy' ('Slow PAC / proxy lookup (> 500 ms) for {0} endpoint(s)' -f $slowPac.Count) ('Max {0} ms. First lookup includes PAC download and evaluation.' -f ($slowPac | Measure-Object PacMs -Maximum).Maximum) 'Host the PAC file closer to the client, reduce PAC complexity, and avoid WPAD auto-discovery.' }
        $syn = @($eps | Where-Object { $_.SyntheticDns })
        if ($syn.Count -gt 0) {
            $synHasIssues = ($insp.Count -gt 0 -or $invalid.Count -gt 0 -or $failed.Count -gt 0 -or $b407.Count -gt 0 -or $b403.Count -gt 0 -or ($ok.Count -gt 0 -and [math]::Round((($ok | Measure-Object HttpsMs -Average).Average), 0) -gt 800))
            $synSev = 'Info'
            if ($synHasIssues) { $synSev = 'Warning' }
            Add-Finding $synSev 'DNS' ('Synthetic tunnel DNS answers on {0} endpoint(s)' -f $syn.Count) ((@($syn | ForEach-Object { '{0} -> {1}' -f $_.Host, $_.Ips }) | Select-Object -First 6) -join '; ') 'Answers in 6.6.0.0/16 (Microsoft Entra Global Secure Access), 100.64.0.0/10 or 198.18.0.0/15 (Zscaler / GlobalProtect / ZTNA) indicate client tunnel DNS steering. If TLS chains are clean and latency is normal, no action is needed; otherwise confirm Remote Help endpoints bypass inspection in that tunnel.'
        }
        $proxied = @($eps | Where-Object { $_.Route -like 'PROXY*' })
        if ($proxied.Count -gt 0) { Add-Finding 'Info' 'Proxy' ('{0} of {1} endpoints are routed through a proxy' -f $proxied.Count, $eps.Count) ((@($proxied | ForEach-Object { $_.Route } | Select-Object -Unique) -join '; ')) 'Remote Help sessions run in the user context and honor WinINET/PAC settings. Test as the affected user, not as SYSTEM.' }
    }
    elseif ($P.Meta.Mode -eq 'Live') {
        Add-Finding 'Info' 'Connectivity' 'Network tests were skipped' 'Run without -SkipNetworkTests to probe the Remote Help endpoints and UDP 3478.' ''
    }
    $stun = $P.Connectivity.Stun
    if ($stun) {
        $stStatus = [string]$stun.Status
        if (-not $stStatus) { if ($stun.UdpStunReachable) { $stStatus = 'Open' } else { $stStatus = 'NoResponse' } }
        if ($stStatus -eq 'Open') { Add-Finding 'Pass' 'Media' ('UDP 3478 STUN reachable ({0} ms)' -f $stun.StunRttMs) $stun.Explanation '' }
        elseif ($stStatus -eq 'BindingError') { Add-Finding 'Info' 'Media' 'UDP 3478 reachable (STUN server returned a Binding Error)' $stun.Explanation '' }
        elseif ($stStatus -like 'Skipped*') { Add-Finding 'Info' 'Media' 'UDP 3478 STUN probe skipped' $stun.Explanation '' }
        elseif ($stStatus -eq 'DnsFailed') { Add-Finding 'Warning' 'Media' 'STUN host name could not be resolved' $stun.Explanation 'Verify DNS resolution of worldaz.turn.teams.microsoft.com.' }
        elseif ($stStatus -eq 'InvalidResponse') { Add-Finding 'Warning' 'Media' 'UDP 3478 answered with an invalid STUN response' $stun.Explanation ('A device on the path may be rewriting UDP traffic. See ' + $learnAcs) }
        else { Add-Finding 'Warning' 'Media' 'No UDP 3478 response observed' $stun.Explanation ('If media setup is slow, allow outbound UDP 3478-3481 to the Azure Communication Services / Teams media IP ranges to avoid the TCP 443 TURN fallback. See ' + $learnAcs) }
    }
    if ($P.Network.VpnDetected) {
        Add-Finding 'Info' 'Network' ('Full-tunnel / VPN adapter active: {0}' -f (($P.Network.VpnProducts) -join ', ')) 'A VPN/tunnel adapter with an IPv4 address is up. Traffic may hairpin through the corporate or cloud proxy.' 'Compare against a client on the same network without the tunnel (use -ClientRole Baseline-Good).'
    }
    if ($P.Proxy.WpadEnabled) { Add-Finding 'Warning' 'Proxy' 'WPAD / automatic proxy detection is enabled' 'AutoDetect = 1 forces a WPAD lookup (DHCP/DNS) before the first connection and frequently adds seconds.' 'Disable "Automatically detect settings" and deliver an explicit PAC URL through policy.' }
    if ($P.Proxy.PacDownloadMs -ne $null -and $P.Proxy.PacDownloadMs -gt 500) { Add-Finding 'Warning' 'Proxy' ('PAC file download took {0} ms' -f $P.Proxy.PacDownloadMs) ('AutoConfigURL: ' + $P.Proxy.PacUrl) 'Serve the PAC file from a fast, nearby host.' }
    if ($P.Proxy.PacError) { Add-Finding 'Warning' 'Proxy' 'PAC file could not be downloaded' ('{0} ({1})' -f $P.Proxy.PacError, $P.Proxy.PacUrl) 'Verify the PAC URL is reachable from this network without authentication.' }

    if ($P.Meta.Mode -eq 'Live') {
        if (-not $app.Installed) { Add-Finding 'Critical' 'App' 'Remote Help is not installed' ('RemoteHelp.exe not found in ' + $app.InstallDir) ('Deploy Remote Help as described in ' + $learnDeploy) }
        else {
            $bad = @($app.Files | Where-Object { $_.Present -and $_.Signature -and $_.Signature -ne 'Valid' })
            if ($bad.Count -gt 0) { Add-Finding 'Warning' 'App' 'One or more Remote Help binaries have an invalid signature' ((@($bad | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Signature })) -join '; ') 'Reinstall Remote Help from the Intune / Microsoft source.' }
            else { Add-Finding 'Pass' 'App' ('Remote Help installed (version {0})' -f $app.RemoteHelpVersion) 'Binaries present with valid signatures.' '' }
            if (@($app.Services).Count -eq 0) { Add-Finding 'Info' 'App' 'No dedicated Remote Help Windows service found' 'Remote Help is launched per user; a service is only present for elevation helpers on some builds.' '' }
            else {
                foreach ($s in $app.Services) {
                    if ($s.State -ne 'Running' -and $s.StartMode -eq 'Auto') { Add-Finding 'Warning' 'App' ('Service {0} is {1} but set to Automatic' -f $s.Name, $s.State) '' 'Start the service or reinstall Remote Help.' }
                }
            }
        }
        if (-not $app.IntuneManagementExtension) { Add-Finding 'Warning' 'App' 'Intune Management Extension service not found' 'Required for Remote Launch notifications.' 'Verify the device is Intune-managed and the extension is deployed.' }
        elseif ($app.IntuneManagementExtension.State -ne 'Running') { Add-Finding 'Warning' 'App' ('Intune Management Extension is {0} (StartMode {1})' -f $app.IntuneManagementExtension.State, $app.IntuneManagementExtension.StartMode) 'Required for Remote Launch notifications.' 'Start the IntuneManagementExtension service.' }
        else { Add-Finding 'Pass' 'App' 'Intune Management Extension service is running' '' '' }
        if (-not $app.WebView2Version) { Add-Finding 'Critical' 'App' 'Microsoft Edge WebView2 Runtime not found' 'No pv value under EdgeUpdate client key {F3017226-FE2A-4295-8BDF-00C3A9A7E4C5} (HKLM/HKCU).' ('Install the Evergreen WebView2 Runtime. See ' + $learnTs) }
        else {
            $major = 0
            try { $major = [int]($app.WebView2Version.Split('.')[0]) } catch {}
            if ($major -gt 0 -and $major -lt 109) { Add-Finding 'Warning' 'App' ('WebView2 Runtime below documented Edge 109 minimum ({0})' -f $app.WebView2Version) ('Documented minimum Chromium Edge version for Remote Help is 109 (' + $learnPlan + ').') ('Update Microsoft Edge and the Evergreen WebView2 Runtime (' + $learnTs + ').') }
            else { Add-Finding 'Pass' 'App' ('WebView2 Runtime present ({0})' -f $app.WebView2Version) ('Edge browser: ' + $app.EdgeVersion) '' }
        }
        if ($app.NotificationsBlocked) { Add-Finding 'Warning' 'Policy' 'Cloud / push notifications are blocked by policy' ((@($app.NotificationPolicies | ForEach-Object { '{0}={1}' -f $_.Name, $_.Value })) -join '; ') 'Remote Launch requires notifications to be allowed for the user.' }
        if ($app.EnableSecureCredentialPrompting -eq 1 -or $app.EnableSecureCredentialPromptingMdm -eq 1) { Add-Finding 'Warning' 'Policy' 'EnableSecureCredentialPrompting = 1 blocks Remote Help elevation' 'The secure credential prompt policy prevents the helper from entering credentials on UAC prompts.' ('Set the policy to Disabled / Not configured if elevation by the helper is required. See ' + $learnTs) }
        $block = @($app.FirewallRules | Where-Object { $_.Action -eq 'Block' -and $_.Active -ne 'FALSE' })
        if ($block.Count -gt 0) { Add-Finding 'Warning' 'Firewall' ('{0} active Windows Firewall block rule(s) mention Remote Help' -f $block.Count) ((@($block | ForEach-Object { $_.Name }) | Select-Object -First 5) -join '; ') 'Remove or scope the block rule.' }
        $logErr = @($app.AppLogs | Where-Object { @($_.ErrorLines).Count -gt 0 })
        if ($logErr.Count -gt 0) { Add-Finding 'Info' 'App' ('{0} Remote_help_*.log file(s) contain error lines' -f $logErr.Count) (($logErr[0].ErrorLines | Select-Object -First 3) -join ' | ') 'See the posture section for details.' }
    }
    else {
        if ($app.Installed) { Add-Finding 'Info' 'App' ('Remote Help installed (version {0}) per TSS registry export' -f $app.RemoteHelpVersion) ('WebView2 Runtime: {0}; Edge: {1}' -f $app.WebView2Version, $app.EdgeVersion) '' }
        elseif ($app.PostureSource -eq 'TSS reg_Uninstall') { Add-Finding 'Warning' 'App' 'Remote Help was not found in the TSS Uninstall registry export' 'No DisplayName "Remote Help" entry in *_reg_Uninstall.txt.' ('Deploy Remote Help as described in ' + $learnDeploy) }
        if ($app.PostureSource -eq 'TSS reg_Uninstall' -and -not $app.WebView2Version) { Add-Finding 'Warning' 'App' 'Microsoft Edge WebView2 Runtime not found in the TSS Uninstall registry export' 'No WebView2 Runtime entry in *_reg_Uninstall.txt.' ('Install the Evergreen WebView2 Runtime. See ' + $learnTs) }
        if ($P.Device.AppControlPolicy) { Add-Finding 'Info' 'Policy' ('App Control for Business policy: {0}' -f $P.Device.AppControlPolicy) 'Reported by systeminfo in the TSS bundle. Remote Help, RemoteHelpRDP and msedgewebview2 must be allowed by the policy.' ('Review the AppLocker / Code Integrity result below. See ' + $learnTs) }
    }

    $agents = @($app.SecurityAgents)
    if ($agents.Count -gt 0) {
        $agTxt = (@($agents | ForEach-Object { if ($_.Version) { '{0} {1}' -f $_.Name, $_.Version } else { [string]$_.Name } }) -join '; ')
        Add-Finding 'Info' 'Network' ('{0} security / SWG / VPN agent(s) installed: {1}' -f $agents.Count, (@($agents | ForEach-Object { $_.Family } | Select-Object -Unique) -join ', ')) $agTxt ('These agents can intercept TCP 443. Make sure *.support.services.microsoft.com (including the two-level *.relay.support.services.microsoft.com relay hosts) is in the bypass / no-decrypt list. See ' + $learnEp)
    }

    if ($P.Proxy.PacUrl) {
        $pacScope = ''
        if ($P.Proxy.ProxySettingsPerUser -eq 0) { $pacScope = ' Scope: ' + $P.Proxy.EffectiveScope + '.' }
        Add-Finding 'Info' 'Proxy' ('PAC URL configured: {0}' -f $P.Proxy.PacUrl) ('Proxy mode: {0}; WinHTTP: {1}.{2}' -f $P.Proxy.Mode, $P.Proxy.WinHttp, $pacScope) 'The PAC must return DIRECT or an unauthenticated, non-inspecting route for *.support.services.microsoft.com and *.relay.support.services.microsoft.com.'
    }

    foreach ($ps in @($P.EventSources.PolicyScan)) {
        $psHits = @($P.EventSources.PolicyHits | Where-Object { $_.Source -eq $ps.Source })
        $psBlocked = @($psHits | Where-Object { $_.Action -eq 'Blocked' })
        if ($ps.Status -eq 'ReadError') { Add-Finding 'Info' 'Policy' ('{0} log could not be read' -f $ps.Source) $ps.Error '' }
        elseif ($psBlocked.Count -gt 0) { Add-Finding 'Critical' 'Policy' ('{0}: {1} block event(s) for Remote Help / WebView2' -f $ps.Source, $psBlocked.Count) ((@($psBlocked | Select-Object -First 3 | ForEach-Object { '{0} ID {1}: {2}' -f $_.Time, $_.Id, $_.Text })) -join ' | ') 'Add an allow rule for Remote Help, RemoteHelpRDP.exe and msedgewebview2.exe in the AppLocker / App Control policy.' }
        elseif ($psHits.Count -gt 0) { Add-Finding 'Warning' 'Policy' ('{0}: {1} report-only event(s) for Remote Help / WebView2' -f $ps.Source, $psHits.Count) ((@($psHits | Select-Object -First 3 | ForEach-Object { '{0} ID {1}: {2}' -f $_.Time, $_.Id, $_.Text })) -join ' | ') 'The policy would block these binaries once enforced. Add allow rules first.' }
        else { Add-Finding 'Pass' 'Policy' ('{0}: no block or report-only events for Remote Help / WebView2 ({1} events scanned)' -f $ps.Source, $ps.Scanned) '' '' }
    }
    $xr = @($P.EventSources.XrayNotes)
    if ($xr.Count -gt 0) { Add-Finding 'Info' 'TSS' ('{0} TSS xray note(s) recorded' -f $xr.Count) ((@($xr | Select-Object -First 3 | ForEach-Object { [string]$_.Summary }) | ForEach-Object { if ($_.Length -gt 200) { $_.Substring(0, 200) } else { $_ } }) -join ' | ') 'Review the xray files in the TSS bundle.' }

    $sess = @($P.Sessions)
    foreach ($rf in @($sess | Where-Object { $_.RelayFailed })) {
        $agTxt2 = ''
        if ($agents.Count -gt 0) { $agTxt2 = ' Installed agents: ' + (@($agents | ForEach-Object { $_.Name }) -join ', ') + '.' }
        $hostTxt = $rf.RelayHost
        if (-not $hostTxt) { $hostTxt = '(not logged)' }
        $rhVerTxt = if ($rf.AppMsiVersion) { $rf.AppMsiVersion } elseif ($P.Posture.RemoteHelpExeVersion) { $P.Posture.RemoteHelpExeVersion } else { 'unknown' }
        $wvVerTxt = if ($rf.WebView2Runtime) { $rf.WebView2Runtime } elseif ($P.Posture.WebView2Version) { $P.Posture.WebView2Version } else { 'unknown' }
        Add-Finding 'Critical' 'Relay' ('Session #{0} ({1}) failed at the RDP Relay (rdp_native_relay_connection_failed)' -f $rf.SessionIndex, $rf.StartTime) ('WebView2 signaling succeeded (https://remotehelp.microsoft.com + ACS), RemoteHelp.exe received setrdprelayconnectioninfo at {0}, and the native RdpClientActiveX failed the relay connection. Relay host: {1}. cV: {2}. Remote Help {3}, WebView2 {4}.{5}' -f $rf.RelayAttemptTime, $hostTxt, $rf.CorrelationVector, $rhVerTxt, $wvVerTxt, $agTxt2) ('Typical cause: SSL inspection, SWG (for example Netskope) or proxy blocking / inspecting the two-level *.relay.support.services.microsoft.com on TCP 443 (single-label wildcard exemptions miss it). Exempt *.support.services.microsoft.com and *.relay.support.services.microsoft.com from inspection and authentication. See ' + $learnEp + '. Give the cV to Microsoft Support.')
    }
    if ($P.Meta.TotalSessions -eq 0) {
        $note = 'No Remote Help session has been recorded on this device yet, or the 1 MB log rolled over.'
        if ($P.EventSources.RhLog.Note) { $note = $P.EventSources.RhLog.Note + ' ' + $note }
        Add-Finding 'Info' 'Sessions' 'Microsoft-Windows-RemoteHelp/Operational has 0 events' $note 'Start a test session (Remote Help > sign in > start/enter session code), then rerun, or pass -OfflineLogPath with an extracted .evtx / TSS bundle.'
    }
    else {
        $activeSess = @($sess | Where-Object { $_.OutcomeClass -ne 'neutral' })
        $maxSetup = 0.0
        if ($activeSess.Count -gt 0) { $maxSetup = ($activeSess | Measure-Object SetupBeforeRdpSec -Maximum).Maximum }
        else { $maxSetup = ($sess | Measure-Object SetupBeforeRdpSec -Maximum).Maximum }
        $connectedCount = @($sess | Where-Object { $_.ReachedRdpStage }).Count
        $relayFailCount = @($sess | Where-Object { $_.RelayFailed }).Count
        $preRelayEndCount = @($activeSess | Where-Object { -not $_.ReachedRdpStage -and -not $_.RelayFailed }).Count
        $sev = 'Pass'
        if ($preRelayEndCount -gt 0 -or $maxSetup -gt 30) { $sev = 'Warning' }
        $failed = @($sess | Where-Object { $_.OutcomeClass -eq 'bad' })
        if ($failed.Count -gt 0) { $sev = 'Critical' }
        Add-Finding $sev 'Sessions' ('{0} session(s) recorded ({1} active): {2} connected/configured without relay error, {3} failed at RDP relay, {4} ended before RDP relay; max setup = {5}' -f $sess.Count, $activeSess.Count, $connectedCount, $relayFailCount, $preRelayEndCount, (Format-Mmss $maxSetup)) ((@($sess | Select-Object -Last 6 | ForEach-Object { '#{0} {1}: {2}' -f $_.SessionIndex, $_.StartTime, $_.Outcome })) -join ' | ') 'Expand each session card in the Session timeline section to inspect phase timings (WebView2 init, Entra auth, ACS signaling, RDP relay).'
        $slowest = $null
        foreach ($s in $sess) { foreach ($st in $s.Steps) { if ($st.Slowest -and ($null -eq $slowest -or $st.DeltaMs -gt $slowest.DeltaMs)) { $slowest = $st } } }
        if ($slowest -and $slowest.DeltaMs -ge 5000) { Add-Finding 'Warning' 'Sessions' ('Largest gap between two setup events: {0} s' -f (Format-Num ($slowest.DeltaMs / 1000) '0.0')) ('{0} event {1}: {2}' -f $slowest.Channel, $slowest.Id, $slowest.Message) 'Correlate this step with the connectivity matrix (PAC / DNS / TLS) to find the cause.' }
    }
    $machs = @($P.EventSources.Machines)
    if ($machs.Count -gt 1) {
        Add-Finding 'Warning' 'Sessions' ('Event logs from {0} different machines were found' -f $machs.Count) ('Machines: ' + ($machs -join ', ') + '. Sessions are grouped per machine and labeled with the machine name.') 'Analyze one device per run, or compare the per-machine sessions in the Session timeline section.'
    }
    $badDiag = @($P.EventSources.Diagnostics | Where-Object { $_.Status -in 'AccessDenied', 'ReadError', 'Failed' -or $_.Truncated -or $_.Skipped -gt 0 })
    if ($badDiag.Count -gt 0) {
        Add-Finding 'Warning' 'Collection' ('{0} log source(s) could not be read, exported or were truncated' -f $badDiag.Count) ((@($badDiag | ForEach-Object { '{0}: {1}{2}' -f $_.Source, $_.Status, $(if ($_.Error) { ' (' + $_.Error + ')' } elseif ($_.Truncated) { ' (truncated at 20000 events)' } else { '' }) }) | Select-Object -First 5) -join ' | ') 'Run elevated to read protected channels, or supply an extracted .evtx set with -OfflineLogPath. A reported count of 0 sessions may be incomplete.'
    }
    if (@($P.CorrelatedAlerts).Count -gt 0) {
        Add-Finding 'Warning' 'Crashes' ('{0} Remote Help / WebView2 crash or hang event(s) in the Application log' -f @($P.CorrelatedAlerts).Count) ((@($P.CorrelatedAlerts | Select-Object -First 2 | ForEach-Object { '{0}: {1}' -f $_.Time, $_.Message })) -join ' | ') 'Collect a crash dump / WER report. A crash before event ID 1 means the app failed before it could log.'
    }
    $aadErr = @($P.EventSources.Aad | Where-Object { $_.Level -le 2 })
    if ($aadErr.Count -gt 0) {
        $aad50105 = @($aadErr | Where-Object { (Get-EventText $_) -match 'AADSTS50105' })
        if ($aad50105.Count -gt 0) {
            $aadAppTxt = ''
            foreach ($ae in $aad50105) { if ((Get-EventText $ae) -match 'application\s+(.+?)\s+to\s+block\s+users') { $aadAppTxt = ': ' + $Matches[1].Trim(); break } }
            Add-Finding 'Warning' 'Identity' ('Entra Enterprise App user-assignment block detected (AADSTS50105, {0} event(s){1})' -f $aad50105.Count, $aadAppTxt) (Get-EventText $aad50105[$aad50105.Count - 1]) "In Microsoft Entra ID > Enterprise applications, inspect the referenced application's Properties and either set 'Assignment required?' to No or ensure Remote Help sharers and helpers are direct (non-nested) members of an assigned group."
        }
        Add-Finding 'Info' 'Identity' ('{0} Entra (AAD) operational error event(s) in the period' -f $aadErr.Count) ((@($aadErr | Select-Object -Last 2 | ForEach-Object { 'ID {0}: {1}' -f $_.Id, (Get-EventText $_) })) -join ' | ') 'Check PRT state in the posture section (dsregcmd).'
    }
    if ($P.Identity.AzureAdPrt -and $P.Identity.AzureAdPrt -ne 'YES' -and $P.Meta.Mode -eq 'Live') { Add-Finding 'Warning' 'Identity' ('AzureAdPrt = {0}' -f $P.Identity.AzureAdPrt) 'Without a Primary Refresh Token, sign-in in the Remote Help WebView2 requires interactive authentication and is slower.' 'Run dsregcmd /status and resolve the PRT issue (network access to login.microsoftonline.com, device state).' }
    return
}

function Get-OverallHealth {
    param($Findings)
    if (@($Findings | Where-Object { $_.Severity -eq 'Critical' }).Count -gt 0) { return 'Critical' }
    if (@($Findings | Where-Object { $_.Severity -eq 'Warning' }).Count -gt 0) { return 'Attention' }
    return 'Healthy'
}

function Get-DiagSummary {
    param($P)
    $eps = @($P.Connectivity.Endpoints)
    $ok = @($eps | Where-Object { $_.HttpReached -and $_.HttpsMs -gt 0 })
    $avg = $null; $max = $null
    if ($ok.Count -gt 0) { $avg = [int][math]::Round((($ok | Measure-Object HttpsMs -Average).Average)); $max = [int](($ok | Measure-Object HttpsMs -Maximum).Maximum) }
    $insp = @($eps | Where-Object { $_.TlsVerdict -eq 'SSL_INSPECTED' })
    $routes = @($eps | Group-Object Route | Sort-Object Count -Descending | Select-Object -First 1)
    $route = ''
    if ($routes.Count -gt 0) { $route = $routes[0].Name }
    $sess = @($P.Sessions)
    $worst = $null
    if ($sess.Count -gt 0) { $worst = ($sess | Measure-Object SetupBeforeRdpSec -Maximum).Maximum }
    $pacFetch = $null
    if ($P.Proxy.PacDownloadMs -ne $null) { $pacFetch = $P.Proxy.PacDownloadMs }
    $maxLookup = $null
    if ($eps.Count -gt 0) { $maxLookup = [int](($eps | Measure-Object PacMs -Maximum).Maximum) }
    $stunTxt = 'Not tested'
    if ($P.Connectivity.Stun) {
        switch ([string]$P.Connectivity.Stun.Status) {
            'Open' { $stunTxt = 'Open' }
            'BindingError' { $stunTxt = 'BindingError' }
            'DnsFailed' { $stunTxt = 'DnsFailed' }
            'InvalidResponse' { $stunTxt = 'InvalidResponse' }
            'Skipped' { $stunTxt = 'Skipped' }
            default { $stunTxt = 'NoResponse' }
        }
    }
    $synCount = @($eps | Where-Object { $_.SyntheticDns }).Count
    $vpnTxt = 'No'
    if ($P.Network.VpnDetected) { $vpnTxt = 'VPN: ' + (($P.Network.VpnProducts) -join '/') }
    if ($synCount -gt 0) { $vpnTxt = ($vpnTxt + ' | Synthetic DNS ' + $synCount).Replace('No | ', '') }
    return [pscustomobject]@{
        Device = $P.Device.ComputerName; Serial = $P.Device.SerialNumber; Role = $P.Meta.ClientRole; Location = $P.Network.LocationTag
        Mode = $P.Meta.Mode; CollectedAt = $P.Device.TimestampIso
        RemoteHelpVersion = $P.App.RemoteHelpVersion; WebView2Version = $P.App.WebView2Version
        ProxyMode = $P.Proxy.Mode; ProxyRoute = $route; PacFetchMs = $pacFetch; MaxProxyLookupMs = $maxLookup
        SslInspectedCount = $insp.Count; TlsInvalidCount = @($eps | Where-Object { $_.TlsVerdict -eq 'TlsInvalid' }).Count
        HttpBlockCount = @($eps | Where-Object { $_.HttpBlock }).Count; EndpointsTested = $eps.Count
        InterceptingCA = ((@($insp | ForEach-Object { $_.Inspector } | Select-Object -Unique)) -join '; ')
        SyntheticDnsOrVpn = $vpnTxt; UdpStun = $stunTxt; AvgHttpsMs = $avg; MaxHttpsMs = $max
        PrtStatus = [string]$P.Identity.AzureAdPrt; SessionCount = $P.Meta.TotalSessions
        WorstSetupSec = $worst; WorstSetup = $(if ($null -ne $worst) { Format-Mmss $worst } else { '' })
        SecurityAgents = ((@($P.App.SecurityAgents | ForEach-Object { $_.Name }) | Select-Object -Unique) -join '; '); SecurityAgentCount = @($P.App.SecurityAgents).Count; RelayFailedSessions = @($P.Sessions | Where-Object { $_.RelayFailed }).Count; PacUrl = [string]$P.Proxy.PacUrl; Crashes = @($P.EventSources.AppCrash).Count; AadErrors = @($P.EventSources.Aad | Where-Object { $_.Level -le 2 }).Count
        Health = $P.Health
    }
}

function Write-ConsoleSummary {
    param($P, [string]$ReportPath, [string]$ZipPath)
    $s = $P.Summary
    $hc = 'Green'
    if ($P.Health -eq 'Critical') { $hc = 'Red' } elseif ($P.Health -eq 'Attention') { $hc = 'Yellow' }
    Write-Host ''
    Write-Host '================ Remote Help Diagnostics ================' -ForegroundColor Cyan
    Write-Host ('Device    : {0}  Serial: {1}  Model: {2} {3}' -f $P.Device.ComputerName, $P.Device.SerialNumber, $P.Device.Manufacturer, $P.Device.Model)
    Write-Host ('Role/Loc. : {0} / {1}   Admin: {2}' -f $s.Role, $s.Location, $(if ($null -eq $P.Device.IsAdmin) { 'n/a' } else { $P.Device.IsAdmin }))
    Write-Host ('Health    : {0}' -f $P.Health) -ForegroundColor $hc
    if ($s.EndpointsTested -gt 0) {
        $c = 'Green'
        if ($s.SslInspectedCount -gt 0 -or $s.TlsInvalidCount -gt 0) { $c = 'Red' }
        Write-Host ('TLS       : {0}/{1} endpoints SSL inspected, {2} invalid {3}' -f $s.SslInspectedCount, $s.EndpointsTested, $s.TlsInvalidCount, $s.InterceptingCA) -ForegroundColor $c
        Write-Host ('HTTPS ms  : avg {0} / max {1}   PAC download ms: {2}   Max lookup ms: {3}   Route: {4}' -f $s.AvgHttpsMs, $s.MaxHttpsMs, $s.PacFetchMs, $s.MaxProxyLookupMs, $s.ProxyRoute)
        $c2 = 'Green'
        if ($s.UdpStun -ne 'Open' -and $s.UdpStun -ne 'BindingError') { $c2 = 'Yellow' }
        Write-Host ('UDP 3478  : {0}' -f $s.UdpStun) -ForegroundColor $c2
    }
    Write-Host ('Versions  : Remote Help {0}   WebView2 {1}   PRT {2}' -f $s.RemoteHelpVersion, $s.WebView2Version, $s.PrtStatus)
    if ($s.SecurityAgentCount -gt 0) { Write-Host ('Agents    : {0}' -f $s.SecurityAgents) -ForegroundColor Cyan }
    if ($s.PacUrl) { Write-Host ('PAC URL   : {0}' -f $s.PacUrl) }
    if ($s.RelayFailedSessions -gt 0) { Write-Host ('RDP Relay : {0} session(s) FAILED at rdp_native_relay_connection_failed' -f $s.RelayFailedSessions) -ForegroundColor Red }
    Write-Host ('Sessions  : {0} analyzed, worst setup {1}, crashes {2}, AAD errors {3}' -f $s.SessionCount, $s.WorstSetup, $s.Crashes, $s.AadErrors)
    Write-Host '--- Findings ---' -ForegroundColor Cyan
    foreach ($f in $P.Findings) {
        $col = 'Gray'
        switch ($f.Severity) { 'Critical' { $col = 'Red' } 'Warning' { $col = 'Yellow' } 'Pass' { $col = 'Green' } 'Info' { $col = 'Cyan' } }
        Write-Host ('[{0,-8}] {1}' -f $f.Severity, $f.Title) -ForegroundColor $col
    }
    Write-Host ''
    if ($ReportPath) { Write-Host ('Report : {0}' -f $ReportPath) }
    if ($ZipPath) { Write-Host ('Bundle : {0}  ({1:N0} KB)' -f $ZipPath, ((Get-Item -LiteralPath $ZipPath).Length / 1KB)) }
}

#endregion


#region HTML templates

$Script:HtmlCss = @'
:root{color-scheme:dark;--bg:#090b0e;--panel:#101419;--card:#151a20;--surface:#1b222b;--border:#2a333e;--text:#f3f6fa;--muted:#8e99a8;--accent:#4c8dff;--pass:#38b86b;--warn:#e8b341;--fail:#ee6258;--na:#7d8795;--accepted:#a371f7;--deferred:#e8843c}
[data-theme=light]{color-scheme:light;--bg:#f4f6f8;--panel:#fff;--card:#fff;--surface:#e6ebf0;--border:#8794a4;--text:#080b0f;--muted:#2d343d;--accent:#1769c2;--pass:#176d35;--warn:#765000;--fail:#b42318;--na:#39414b;--accepted:#653a8f;--deferred:#8f3b00}
*{box-sizing:border-box}html{scroll-behavior:smooth;scroll-padding-top:var(--sticky-offset,128px)}body{margin:0;background:var(--bg);color:var(--text);font:14px/1.5 'Segoe UI',system-ui,sans-serif}
button{font:inherit}.toolbar{position:sticky;top:0;z-index:20;display:flex;gap:8px;align-items:center;padding:10px 24px;background:var(--panel);border-bottom:1px solid var(--border)}.toolbar strong{margin-right:auto;overflow-wrap:anywhere}.toolbar button{color:var(--text);background:var(--card);border:1px solid var(--border);border-radius:6px;padding:6px 10px;cursor:pointer}.toolbar button:hover{border-color:var(--accent)}.filter-toggle,.actions-toggle{display:none}.toolbar-actions{display:flex;gap:8px}
.filter-bar{position:sticky;top:var(--toolbar-height,51px);z-index:19;display:flex;gap:7px;align-items:center;flex-wrap:wrap;padding:9px 24px;background:var(--panel);border-bottom:1px solid var(--border)}.filter-bar input{flex:1;min-width:220px;color:var(--text);background:var(--card);border:1px solid var(--border);border-radius:6px;padding:7px 10px}.filter-bar input::placeholder{color:var(--muted);opacity:1}.filter-bar input:hover{border-color:var(--accent)}.filter{color:var(--muted);background:var(--card);border:1px solid var(--border);border-radius:999px;padding:5px 9px;cursor:pointer}.filter:hover,.filter:focus-visible{color:var(--text);border-color:var(--accent)}.filter.active{color:var(--text);border-color:var(--accent);box-shadow:inset 0 0 0 1px var(--accent)}.filter-count{color:var(--muted);font-size:11px;margin-left:auto}
.container{max-width:1380px;margin:auto;padding:26px 30px 60px}h1{font-size:26px;margin:0}h2{font-size:17px;margin:26px 0 10px}h3{font-size:14px;margin:0 0 6px}
.meta-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:1px;background:var(--border);border:1px solid var(--border);margin:12px 0 20px}.meta-item{min-width:0;overflow-wrap:anywhere;background:var(--card);padding:10px 12px;color:var(--muted);font-size:11px;text-transform:uppercase}.meta-item b{display:block;color:var(--text);font-size:13px;text-transform:none;margin-top:2px}
.hero{display:grid;grid-template-columns:1.1fr 2fr;gap:18px;align-items:center;background:var(--card);border:1px solid var(--border);border-radius:10px;padding:22px}.score{font-size:58px;font-weight:800;line-height:1}.zone,.muted{color:var(--muted)}.small{font-size:11px}
.stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(125px,1fr));gap:10px;margin:14px 0}.stat{min-width:0;overflow-wrap:anywhere;background:var(--card);border:1px solid var(--border);border-top:3px solid var(--accent);padding:14px}.stat b{display:block;font-size:26px}.stat b.t{font-size:18px;line-height:1.5;padding:4px 0}.stat.pass{border-top-color:var(--pass)}.stat.warn{border-top-color:var(--warn)}.stat.fail{border-top-color:var(--fail)}.stat.na{border-top-color:var(--na)}
.progress{display:flex;height:8px;background:var(--surface);overflow:hidden}.progress i{display:block}
.status-legend{display:flex;flex-wrap:wrap;gap:12px;margin-top:7px;color:var(--muted);font-size:11px}.status-legend span::before{content:'';display:inline-block;width:8px;height:8px;margin-right:5px;background:var(--swatch)}
.dimension-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;margin-top:10px}.dimension-card{background:var(--card);border:1px solid var(--border);padding:13px;min-width:0}.dimension-head,.dimension-meta{display:flex;justify-content:space-between;gap:8px}.dimension-head>span{min-width:0;overflow-wrap:anywhere}.dimension-head strong{font:700 18px Consolas,monospace;white-space:nowrap}.dimension-head span b{display:inline-grid;place-items:center;width:20px;height:20px;background:var(--surface);color:var(--accent);margin-right:6px}.dimension-bar{height:5px;background:var(--surface);margin:9px 0 7px}.dimension-bar i{display:block;height:100%;background:var(--accent)}.dimension-meta{justify-content:flex-start;font-size:11px;color:var(--muted)}.pass-text{color:var(--pass)!important}.warn-text{color:var(--warn)!important}.fail-text{color:var(--fail)!important}.na-text{color:var(--muted)!important}
.category{margin-top:10px}.category[hidden]{display:none}.category-head{width:100%;display:flex;gap:10px;align-items:center;text-align:left;color:var(--text);background:var(--card);border:1px solid var(--border);padding:12px 14px;cursor:pointer}.category-head:hover,.category-head:focus-visible{border-color:var(--accent)}.category-meta{margin-left:auto;color:var(--muted);text-align:right}.chevron{transition:transform .15s;font-size:11px}.category.open .chevron{transform:rotate(90deg)}.category-progress{height:3px;background:var(--surface)}.category-progress i{display:block;height:100%;background:var(--accent)}.category-body{display:none}.category.open .category-body{display:block}tr[hidden]{display:none}
.category-summary{padding:11px 14px;background:var(--surface);border:1px solid var(--border);border-top:0;color:var(--muted)}.category-summary .status-legend{margin-top:5px}.inventory-summary{padding:10px 14px;background:var(--card);border:1px solid var(--border);border-top:0;color:var(--text);overflow-wrap:anywhere}.inventory-summary ul{margin:6px 0 0;padding-left:20px}.inventory-summary li{margin:3px 0}.comparison-title{font-size:13px;font-weight:700;margin:14px 0 6px}.comparison-wrap{overflow:auto;border:1px solid var(--border)}.comparison-table{min-width:760px}.comparison-table td{overflow-wrap:anywhere}.comparison-table:not(.matrix) td:first-child{min-width:230px;overflow-wrap:break-word}.comparison-table td.k{white-space:nowrap;color:var(--muted)}.field-note{margin:14px 0 18px;padding:14px 18px;background:var(--card);border:1px solid var(--border);border-left:4px solid var(--accent)}.field-note h3{font-size:14px;color:var(--accent);margin:0 0 6px}.field-note p{margin:0 0 7px;color:var(--text)}.field-note ul{margin:0;padding-left:20px}.field-note li{margin:4px 0;color:var(--muted)}.field-note a{color:var(--accent)}.field-note code,.mono-inline{font-family:Consolas,monospace;background:var(--surface);padding:1px 4px}
.table-wrap{overflow:auto;border:1px solid var(--border);border-top:0}table{width:100%;min-width:1040px;border-collapse:collapse;background:var(--card)}th,td{text-align:left;padding:9px 10px;border-bottom:1px solid var(--border);vertical-align:top}th{position:sticky;top:0;background:var(--surface);color:var(--muted);font-size:10px;text-transform:uppercase;letter-spacing:.5px}td{font-size:12px}.mono{font-family:Consolas,monospace;overflow-wrap:anywhere}
.comparison-table tbody tr:hover td{box-shadow:inset 0 1px 0 var(--accent),inset 0 -1px 0 var(--accent)}.table-wrap tbody tr:hover td{box-shadow:inset 0 1px 0 var(--accent),inset 0 -1px 0 var(--accent)}
.status,.origin{display:inline-block;border-radius:999px;padding:2px 7px;font-size:10px;font-weight:700;background:var(--surface);color:var(--muted)}.status.pass{color:var(--pass)}.status.warning{color:var(--warn)}.status.fail{color:var(--fail)}.origin{margin:4px 4px 0 0;color:var(--accent)}.origin.sec{color:var(--fail)}.origin.lza{color:var(--warn)}.severity.critical{color:var(--fail);font-weight:700}.severity.high{color:var(--warn);font-weight:700}
.detail,.callout{margin-top:6px;padding:7px 9px;background:var(--surface);white-space:pre-wrap}.detail b,.callout b{display:block;color:var(--muted);font-size:10px;text-transform:uppercase}.remediation{border-left:3px solid var(--pass);font-family:Consolas,monospace}.callout a,.detail a{color:var(--accent)}
.category .table-wrap table{table-layout:fixed}.category td{overflow-wrap:anywhere}.category td.mono{white-space:normal}
.session-card{margin-top:10px;border:1px solid var(--border);background:var(--card)}.session-summary{display:block;cursor:pointer;padding:12px 14px;list-style:none}.session-summary::-webkit-details-marker{display:none}.session-summary::before{content:'\25B6';display:inline-block;margin-right:8px;color:var(--muted);font-size:10px;transition:transform .15s}.session-card[open]>.session-summary::before{transform:rotate(90deg)}.session-summary:hover,.session-summary:focus-visible{box-shadow:inset 0 0 0 1px var(--accent)}.session-row{display:inline-flex;flex-wrap:wrap;gap:4px 14px;align-items:center;width:calc(100% - 20px);vertical-align:top;overflow-wrap:anywhere}.session-card .table-wrap{border-left:0;border-right:0;border-bottom:0}.phase-bar{display:flex;height:6px;background:var(--surface);margin:8px 0 4px;overflow:hidden}.phase-bar span{display:block;height:100%}.tbar{display:flex;height:8px;background:var(--surface);min-width:100px;overflow:hidden;margin:2px 0 3px}.tbar span{display:block;height:100%}.dbar{display:block;height:6px;min-width:2px;max-width:100%;background:var(--accent);margin-bottom:2px}.dbar.slow{background:var(--fail)}.dbar.mid{background:var(--warn)}
.posture-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:10px;margin-top:10px}.posture-card{background:var(--card);border:1px solid var(--border);padding:14px;min-width:0}.kv{margin:0}.kv-row{display:grid;grid-template-columns:130px minmax(0,1fr);gap:8px;padding:5px 0;border-bottom:1px solid var(--border);font-size:12px}.kv-row:last-child{border-bottom:0}.kv-row dt{color:var(--muted);margin:0}.kv-row dd{margin:0;min-width:0;overflow-wrap:anywhere}
.delta{background:rgba(232,179,65,.16)}.delta-bad{background:rgba(238,98,88,.2);color:var(--fail)}.delta-good{background:rgba(56,184,107,.16)}.matrix th:first-child,.matrix td.k{position:sticky;left:0;z-index:1;background:var(--surface)}.matrix th:first-child{z-index:2}
.view-scope{padding:12px 0;border-block:1px solid var(--border);color:var(--text);overflow-wrap:anywhere}
footer{display:flex;justify-content:space-between;gap:18px;color:var(--muted);margin-top:30px;padding-top:16px;border-top:1px solid var(--border);font-size:11px}
.skip-link{position:fixed;top:-999px;left:12px;z-index:100;padding:12px 16px;background:var(--panel);color:var(--text);border:1px solid var(--border);border-radius:6px}.skip-link:focus{top:12px}
:is(a,button,input,summary,[tabindex]):focus-visible,.filter:focus-visible,.category-head:focus-visible{outline:3px solid var(--text);outline-offset:3px}
@media(max-width:960px){.posture-grid{grid-template-columns:1fr}}
@media(max-width:900px){.dimension-grid{grid-template-columns:repeat(2,minmax(0,1fr))}}
@media(max-width:760px){.container{padding:16px}.toolbar{padding:8px;flex-wrap:wrap}.toolbar button,.filter-bar input,.filter{min-height:44px}.filter-toggle,.actions-toggle{display:inline-flex;align-items:center}.toolbar-actions{display:none;flex-basis:100%;flex-wrap:wrap;gap:8px}.toolbar-actions.open{display:flex}.filter-bar{display:none;position:static;padding:8px}.filter-bar.open{display:flex}.filter-bar input{flex-basis:100%;min-width:0}.hero{grid-template-columns:1fr}.meta-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.stats{grid-template-columns:repeat(2,minmax(0,1fr))}.dimension-grid{grid-template-columns:1fr}.category-head{align-items:flex-start;flex-wrap:wrap}.category-meta{width:100%;margin-left:28px;text-align:left}.category .table-wrap{overflow:visible;border:0;background:transparent}.category .table-wrap table,.category .table-wrap tbody,.category .table-wrap tr,.category .table-wrap td{display:block;width:100%;min-width:0}.category .table-wrap thead{display:none}.category .table-wrap tr{margin:10px 0;border:1px solid var(--border);background:var(--card)}.category .table-wrap td{display:grid;grid-template-columns:88px minmax(0,1fr);gap:8px;border-bottom:1px solid var(--border);overflow-wrap:anywhere}.category .table-wrap td:last-child{border-bottom:0}.category .table-wrap td>.status{justify-self:start;align-self:start}.category .table-wrap td::before{content:attr(data-label);color:var(--muted);font-size:10px;font-weight:700;text-transform:uppercase}.category .table-wrap td[data-label="Finding"],.category .table-wrap td[data-label="Endpoint"]{display:block}.category .table-wrap td[data-label="Finding"]::before,.category .table-wrap td[data-label="Endpoint"]::before{display:block;margin-bottom:5px}.session-card .table-wrap{padding:0 8px}.kv-row{grid-template-columns:110px minmax(0,1fr)}footer{flex-direction:column}.matrix th:first-child,.matrix td.k{position:static}}
@media print{:root{color-scheme:light;--bg:#fff;--panel:#fff;--card:#fff;--surface:#e6ebf0;--border:#8794a4;--text:#080b0f;--muted:#2d343d;--accent:#1769c2;--pass:#176d35;--warn:#765000;--fail:#b42318;--na:#39414b;--accepted:#653a8f;--deferred:#8f3b00}.toolbar,#filters,.skip-link{display:none!important}body{background:#fff;color:#000}.container{max-width:none;padding:0}.category-body{display:block!important}.category{display:block!important;break-inside:avoid}.category .table-wrap table{display:table;width:100%}.category .table-wrap thead{display:table-header-group}.category .table-wrap tbody{display:table-row-group}.category .table-wrap tr{display:table-row!important}.category .table-wrap td{display:table-cell}.category .table-wrap td::before{display:none}.category-head,.stat,.hero,.dimension-card,.field-note,.posture-card,.session-card{background:#fff;border-color:#bbb}.table-wrap,.comparison-wrap{overflow:visible}table,.comparison-table{min-width:0}.matrix th:first-child,.matrix td.k{position:static}}
.category .table-wrap tr[hidden]{display:none!important}.category[hidden]{display:none!important}
@media(prefers-reduced-motion:reduce){html{scroll-behavior:auto}.chevron,.session-summary::before{transition:none}}
@media(forced-colors:active){:is(a,button,input,summary,[tabindex]):focus-visible,.filter:focus-visible,.category-head:focus-visible{outline-color:Highlight}}
@media screen and (max-height:450px){.toolbar,.filter-bar{position:static}html{scroll-padding-top:12px}}
@media screen{.table-wrap[tabindex="0"],.comparison-wrap[tabindex="0"]{max-height:70vh;scroll-margin-block:8px}}
'@

$Script:HtmlJsCommon = @'
function esc(s){return String(s===null||s===undefined?'':s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];});}
function $(id){return document.getElementById(id);}
function each(l,f){Array.prototype.forEach.call(l,f);}
function arr(x){return Array.isArray(x)?x:((x===null||x===undefined||x==='')?[]:[x]);}
function nz(v,d){return (v===null||v===undefined||v==='')?(d===undefined?'Not recorded':d):v;}
function linkify(s){return esc(s).replace(/https:\/\/learn\.microsoft\.com\/[^\s<>&"']+/g,function(u){var t='',m=/[.,;:)]+$/.exec(u);if(m){t=m[0];u=u.slice(0,u.length-t.length);}return '<a href="'+u+'" target="_blank" rel="noreferrer noopener">'+u+'</a>'+t;});}
function setTheme(t,save){document.documentElement.setAttribute('data-theme',t==='light'?'light':'dark');if(save){try{localStorage.setItem('rh-theme',t);}catch(e){}}}
(function(){var t=null,m=null;try{m=/[?&]theme=(light|dark)/.exec(location.search);}catch(e){}
if(m){t=m[1];}else{try{t=localStorage.getItem('rh-theme');}catch(e){}}
setTheme(t==='light'?'light':'dark',false);})();
function copyText(txt,btn){var done=function(){var o=btn.textContent;btn.textContent='Copied';setTimeout(function(){btn.textContent=o;},1200);};
function fallback(){try{var a=document.createElement('textarea');a.value=txt;document.body.appendChild(a);a.select();document.execCommand('copy');document.body.removeChild(a);done();}catch(e){}}
try{if(navigator.clipboard&&navigator.clipboard.writeText){navigator.clipboard.writeText(txt).then(done,fallback);return;}}catch(e){}
fallback();}
function initChrome(){
var root=document.documentElement;
function on(id,fn){var e=$(id);if(e){e.addEventListener('click',fn);}}
on('theme',function(){setTheme(root.getAttribute('data-theme')==='light'?'dark':'light',true);});
on('filter-toggle',function(){var o=$('filters').classList.toggle('open');this.setAttribute('aria-expanded',o);});
on('actions-toggle',function(){var o=$('report-actions').classList.toggle('open');this.setAttribute('aria-expanded',o);});
on('print',function(){window.print();});
function setAll(o){each(document.querySelectorAll('details.session-card'),function(d){d.open=o;});each(document.querySelectorAll('.category'),function(s){s.classList.toggle('open',o);var h=s.querySelector('.category-head');if(h){h.setAttribute('aria-expanded',o);}});}
on('expand',function(){setAll(true);});on('collapse',function(){setAll(false);});
each(document.querySelectorAll('.category-head'),function(b){b.setAttribute('aria-expanded',b.parentElement.classList.contains('open'));b.addEventListener('click',function(){var s=b.parentElement;s.classList.toggle('open');b.setAttribute('aria-expanded',s.classList.contains('open'));});});
var search=$('search'),count=$('filter-count'),scope=$('view-scope'),active={};
function apply(){if(!search){return;}var q=search.value.trim().toLowerCase(),keys=Object.keys(active).filter(function(k){return active[k];}),shown=0,total=0;
each(document.querySelectorAll('.category'),function(sec){var rs=sec.querySelectorAll('tbody tr[data-status]');if(!rs.length){return;}var vis=0;
each(rs,function(r){var ok=(!keys.length||keys.indexOf(r.getAttribute('data-status'))>=0)&&(!q||r.textContent.toLowerCase().indexOf(q)>=0);r.hidden=!ok;total++;if(ok){shown++;vis++;}});
sec.hidden=(vis===0);if((q||keys.length)&&vis){sec.classList.add('open');sec.querySelector('.category-head').setAttribute('aria-expanded','true');}});
if(count){count.textContent=shown+' of '+total+' rows shown';}
if(scope){var lb=[];each(document.querySelectorAll('.filter[aria-pressed="true"]'),function(b){lb.push('Status: '+b.textContent);});if(q){lb.push('Search: '+search.value.trim());}
scope.hidden=(lb.length===0);scope.textContent=scope.hidden?'':('Filtered view: '+shown+' of '+total+' findings and endpoint rows. '+lb.join('; ')+'. Scores, dimensions, sessions and posture tables are not filtered.');}}
if(search){search.addEventListener('input',apply);each(document.querySelectorAll('.filter'),function(b){b.addEventListener('click',function(){var v=b.getAttribute('data-value'),a=!active[v];active[v]=a;b.classList.toggle('active',a);b.setAttribute('aria-pressed',a);apply();});});apply();}
var tb=document.querySelector('.toolbar'),fb=$('filters');
function offsets(){if(!tb){return;}var th=tb.getBoundingClientRect().height,fh=(fb&&getComputedStyle(fb).position==='sticky')?fb.getBoundingClientRect().height:0;root.style.setProperty('--toolbar-height',th+'px');root.style.setProperty('--sticky-offset',(th+fh+12)+'px');}
if(typeof ResizeObserver!=='undefined'){var ro=new ResizeObserver(offsets);if(tb){ro.observe(tb);}if(fb){ro.observe(fb);}}
offsets();
var regions=Array.prototype.slice.call(document.querySelectorAll('.table-wrap,.comparison-wrap'));
function navs(){regions.forEach(function(r){var tbl=r.querySelector('table'),sc=r.clientWidth>0&&r.scrollWidth>r.clientWidth+1;r.tabIndex=sc?0:-1;if(sc&&tbl){r.setAttribute('role','region');r.setAttribute('aria-label',tbl.getAttribute('aria-label')||'Table');}else{r.removeAttribute('role');r.removeAttribute('aria-label');}});}
if(typeof ResizeObserver!=='undefined'){var to=new ResizeObserver(navs);regions.forEach(function(r){to.observe(r);var t=r.querySelector('table');if(t){to.observe(t);}});}
navs();
var pd=null;
function pOpen(){if(pd!==null){return;}pd=[];each(document.querySelectorAll('details'),function(d){pd.push([d,d.open]);d.open=true;});}
function pRestore(){if(pd===null){return;}pd.forEach(function(x){x[0].open=x[1];});pd=null;}
window.addEventListener('beforeprint',pOpen);window.addEventListener('afterprint',pRestore);
}
'@

$Script:HtmlReportTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Remote Help diagnostics - __TITLE__</title>
<style>
__CSS__
</style>
</head>
<body>
<a class="skip-link" href="#report-content">Skip to report</a>
<div class="toolbar"><strong>Remote Help diagnostics &#183; <span id="tb-device"></span></strong><button id="filter-toggle" class="filter-toggle" type="button" aria-expanded="false" aria-controls="filters">Filters</button><button id="actions-toggle" class="actions-toggle" type="button" aria-expanded="false" aria-controls="report-actions">Actions</button><div id="report-actions" class="toolbar-actions"><button id="theme" type="button" aria-label="Toggle light and dark theme">Theme</button><button id="expand" type="button">Expand all</button><button id="collapse" type="button">Collapse all</button><button id="copyjson" type="button">Copy JSON</button><button id="print" type="button">Print</button></div></div>
<div id="filters" class="filter-bar"><input id="search" type="search" aria-label="Search findings and endpoints" placeholder="Search findings, endpoints, evidence or guidance"><button type="button" class="filter" data-value="pass" aria-pressed="false">Pass</button><button type="button" class="filter" data-value="warning" aria-pressed="false">Warning</button><button type="button" class="filter" data-value="fail" aria-pressed="false">Fail</button><button type="button" class="filter" data-value="info" aria-pressed="false">Info</button><span id="filter-count" class="filter-count" aria-live="polite"></span></div>
<main id="report-content" class="container" tabindex="-1">
<h1>Remote Help diagnostics</h1>
<p id="view-scope" class="view-scope" hidden></p>
<div id="app"></div>
</main>
<script id="rh-data" type="application/json">__DATA__</script>
<script>
(function(){
var D=JSON.parse(document.getElementById('rh-data').textContent);
__COMMON__
var S=D.Summary||{},DV=D.Device||{},ID=D.Identity||{},NW=D.Network||{},PX=D.Proxy||{},AP=D.App||{},CN=D.Connectivity||{},ES=D.EventSources||{},MT=D.Meta||{};
var E=arr(CN.Endpoints),ST=CN.Stun,SES=arr(D.Sessions),SA=arr(D.StandaloneAlerts),F=arr(D.Findings);
var MODE=MT.Mode||'Live',LIVE=(MODE==='Live'),DOT=' \u00b7 ',i,j;
$('tb-device').textContent=DV.ComputerName||'unknown device';
function yn(v){return v===true?'Yes':(v===false?'No':nz(v));}
function pill(c,t){return '<span class="status'+(c?' '+c:'')+'">'+esc(t)+'</span>';}
function td(l,h,c){return '<td data-label="'+l+'"'+(c?' class="'+c+'"':'')+'>'+h+'</td>';}
function ths(a){var h='<thead><tr>';for(var k=0;k<a.length;k++){h+='<th'+(a[k][1]?' style="width:'+a[k][1]+'"':'')+'>'+esc(a[k][0])+'</th>';}return h+'</tr></thead>';}
function ctable(label,heads,rows){return '<div class="comparison-wrap"><table class="comparison-table" aria-label="'+esc(label)+'"><thead><tr><th>'+heads.map(esc).join('</th><th>')+'</th></tr></thead><tbody>'+rows.join('')+'</tbody></table></div>';}
function crow(cells){return '<tr><td>'+cells.map(function(c){return c;}).join('</td><td>')+'</td></tr>';}
function section(id,title,meta,open,pct,body){return '<section class="category'+(open?' open':'')+'" id="cat-'+id+'"><button type="button" class="category-head" aria-controls="body-'+id+'"><span class="chevron">&#9654;</span><strong>'+esc(title)+'</strong><span class="category-meta">'+esc(meta)+'</span></button><div class="category-progress"><i style="width:'+pct+'%"></i></div><div class="category-body" id="body-'+id+'">'+body+'</div></section>';}
/* Findings model */
var wt={Pass:100,Warning:50,Critical:0},cnt={Pass:0,Warning:0,Critical:0,Info:0};
for(i=0;i<F.length;i++){F[i]._id='F-'+(i<9?'0':'')+(i+1);if(cnt[F[i].Severity]!==undefined){cnt[F[i].Severity]++;}}
function scoreOf(list){var n=0,t=0;for(var k=0;k<list.length;k++){if(wt[list[k].Severity]!==undefined){n++;t+=wt[list[k].Severity];}}return n?{score:Math.round(t/n),n:n}:{score:null,n:0};}
var SC=scoreOf(F),health=D.Health||'Healthy',hcol=health==='Healthy'?'pass':(health==='Attention'?'warn':'fail');
var insp=0,okEp=0,capU=0;for(i=0;i<E.length;i++){if(E[i].TlsVerdict==='SSL_INSPECTED'){insp++;}if(E[i].TlsVerdict==='Clean'){okEp++;}if(E[i].TlsVerdict==='CaptureUnavailable'){capU++;}}
var relayFails=0;for(i=0;i<SES.length;i++){if(SES[i].RelayFailed){relayFails++;}}
var h='';
/* Meta grid */
var hw=((DV.Manufacturer||'')+' '+(DV.Model||'')).trim()||'Not recorded';
var osb=(DV.OsCaption||'Not recorded')+(DV.OsBuildFull?' ('+DV.OsBuildFull+')':'');
var coll=(DV.CollectedDisplay||String(DV.TimestampIso||'').slice(0,19).replace('T',' '))+' \u00b7 v'+(MT.ToolVersion||'');
var metaItems=[['Device',DV.ComputerName||'Not recorded'],['BIOS serial',DV.SerialNumber||'Not recorded'],['Hardware',hw],['OS build',osb],
['Role / location',(S.Role||MT.ClientRole||'Unspecified')+DOT+(S.Location||NW.LocationTag||'Unknown')],
['Remote Help / WebView2',(S.RemoteHelpVersion||'not found')+DOT+(S.WebView2Version||'not found')],
['Mode',MODE+(LIVE?(DV.IsAdmin?DOT+'Elevated':DOT+'Standard user'):DOT+'TSS / EVTX')],['Collected',coll]];
h+='<div class="meta-grid">';for(i=0;i<metaItems.length;i++){h+='<div class="meta-item">'+esc(metaItems[i][0])+'<b>'+esc(metaItems[i][1])+'</b></div>';}h+='</div>';
/* Hero */
var ctx=['Sessions '+SES.length,'Relay failures '+relayFails,'Proxy '+nz(S.ProxyMode||PX.Mode,'n/a')+(S.PacUrl?' ':''),'Security agents '+(S.SecurityAgentCount||0)];
h+='<div class="hero"><div><div class="score" style="color:var(--'+(SC.score===null?'na':hcol)+')">'+(SC.score===null?'N/A':SC.score+'%')+'</div><div class="zone">'+esc(health)+' &#183; '+SC.n+' scored checks</div></div>'
+'<div><div>'+cnt.Pass+' pass &#183; '+cnt.Warning+' warning &#183; '+cnt.Critical+' fail &#183; '+cnt.Info+' info</div><div class="zone">'+esc(ctx.join(DOT))+'</div></div></div>';
/* Stats */
var avg=(S.AvgHttpsMs===null||S.AvgHttpsMs===undefined)?null:S.AvgHttpsMs,stun=S.UdpStun||'Not tested';
function stat(c,v,l,t){return '<div class="stat'+(c?' '+c:'')+'"><b'+(t?' class="t"':'')+'>'+esc(v)+'</b>'+esc(l)+'</div>';}
h+='<div class="stats">'+stat('pass',cnt.Pass,'Pass')+stat('warn',cnt.Warning,'Warning')+stat('fail',cnt.Critical,'Fail')+stat('na',cnt.Info,'Info')
+stat(E.length?(insp?'fail':((okEp>0&&!capU)?'pass':'na')):'na',E.length?insp+'/'+E.length:'n/a','SSL Inspected',!E.length)
+stat(avg===null?'na':(avg>800?'warn':'pass'),avg===null?'n/a':avg+' ms','Avg HTTPS',avg===null)
+stat(stun==='Open'?'pass':(stun==='Blocked'?'warn':'na'),stun,'UDP 3478 STUN',true)
+stat(relayFails>0?'fail':'','' +(S.SessionCount!==undefined?S.SessionCount:SES.length),'Sessions'+(relayFails>0?' ('+relayFails+' relay failed)':''))+'</div>';
var tot=F.length||1;
function seg(n,c){return '<i style="width:'+(n/tot*100)+'%;background:var(--'+c+')"></i>';}
h+='<div class="progress" role="img" aria-label="Finding status distribution">'+seg(cnt.Pass,'pass')+seg(cnt.Warning,'warn')+seg(cnt.Critical,'fail')+seg(cnt.Info,'na')+'</div>'
+'<div class="status-legend"><span style="--swatch:var(--pass)">Pass</span><span style="--swatch:var(--warn)">Warning</span><span style="--swatch:var(--fail)">Fail</span><span style="--swatch:var(--na)">Info</span></div>';
/* Dimensions */
var DIMS=[[1,'TLS & Inspection',['TLS','Connectivity']],[2,'Proxy, PAC & DNS',['Proxy','Latency','DNS','Network']],[3,'UDP 3478 Media',['Media']],[4,'Identity & Entra',['Identity']],[5,'App, WebView2 & Policy',['App','Policy','Firewall','Crashes','TSS','Collection','Environment']],[6,'Sessions & RDP Relay',['Sessions','Relay']]];
function dimOf(c){for(var k=0;k<DIMS.length;k++){if(DIMS[k][2].indexOf(c)>=0){return k;}}return 4;}
var dl=[[],[],[],[],[],[]];for(i=0;i<F.length;i++){dl[dimOf(F[i].Category)].push(F[i]);}
h+='<h2>Diagnostic dimensions</h2><div class="dimension-grid">';
for(i=0;i<DIMS.length;i++){var ds=scoreOf(dl[i]),st,sc;
if(!dl[i].length){st='Not tested';sc='na';}else if(ds.score===null){st='Info';sc='na';}else{var hc=0,hw2=0;for(j=0;j<dl[i].length;j++){if(dl[i][j].Severity==='Critical'){hc++;}if(dl[i][j].Severity==='Warning'){hw2++;}}st=hc?'Fail':(hw2?'Warning':'Pass');sc=hc?'fail':(hw2?'warn':'pass');}
h+='<div class="dimension-card"><div class="dimension-head"><span><b>'+DIMS[i][0]+'</b>'+esc(DIMS[i][1])+'</span><strong class="'+sc+'-text">'+(ds.score===null?'n/a':ds.score+'%')+'</strong></div><div class="dimension-bar"><i style="width:'+(ds.score===null?0:ds.score)+'%;background:var(--'+(sc==='na'?'na':sc)+')"></i></div><div class="dimension-meta"><span>'+dl[i].length+' finding'+(dl[i].length===1?'':'s')+'</span><span>'+st+'</span></div></div>';}
h+='</div>';
/* Sections */
h+='<h2>Assessment sections</h2>';
/* 1 Findings */
var sevMap={Critical:['fail','Fail','critical','Critical'],Warning:['warning','Warning','high','Warning'],Pass:['pass','Pass','','Normal'],Info:['info','Info','','Info']};
var ord={Critical:0,Warning:1,Info:2,Pass:3},FS=F.slice().sort(function(a,b){return (ord[a.Severity]===undefined?9:ord[a.Severity])-(ord[b.Severity]===undefined?9:ord[b.Severity]);});
var fb='<div class="table-wrap"><table aria-label="Diagnostic findings">'+ths([['ID','9%'],['Finding, evidence and guidance','61%'],['Status','10%'],['Severity','10%'],['Area','10%']])+'<tbody>';
for(i=0;i<FS.length;i++){var f=FS[i],m=sevMap[f.Severity]||sevMap.Info;
fb+='<tr data-status="'+m[0]+'">'+td('ID',esc(f._id),'mono')+td('Finding','<strong>'+esc(f.Title)+'</strong>'+(f.Evidence?'<div class="detail"><b>Evidence</b>'+linkify(f.Evidence)+'</div>':'')+(f.Remediation?'<div class="callout remediation"><b>Guidance</b>'+linkify(f.Remediation)+'</div>':''))
+td('Status',pill(m[0]==='info'?'':m[0],m[1]))+td('Severity','<span class="severity'+(m[2]?' '+m[2]:'')+'">'+m[3]+'</span>')+td('Area',esc(f.Category))+'</tr>';}
if(!FS.length){fb+='<tr>'+td('Finding','No findings were produced.')+'</tr>';}
fb+='</tbody></table></div>';
h+=section('findings','Diagnostic findings','P'+cnt.Pass+' W'+cnt.Warning+' F'+cnt.Critical+DOT+F.length+' findings',true,F.length?Math.round(cnt.Pass/F.length*100):0,fb);
/* 2 Sessions */
var sb='<div class="category-summary">'+SES.length+' sessions analysed, newest first. Each bar splits the session into its four phases.<div class="status-legend"><span style="--swatch:var(--accent)">App / WebView2 init</span><span style="--swatch:var(--accepted)">Entra auth</span><span style="--swatch:var(--warn)">ACS signaling</span><span style="--swatch:var(--pass)">RDP relay / session</span></div></div>';
if(!SES.length){sb+='<div class="field-note"><h3>No Remote Help sessions found</h3><p>'+esc((ES.RhLogNote)||'The Microsoft-Windows-RemoteHelp/Operational log has no events in the analysed period.')+'</p><ul><li>To capture a session: start Remote Help on this device, sign in, begin or join a session, then run the script again.</li><li>To analyse another machine, pass <code>-OfflineLogPath</code> with an extracted .evtx, TSS or Intune diagnostics folder.</li></ul></div>';}
var SR=SES.slice().reverse(),phc=['var(--accent)','var(--accepted)','var(--warn)','var(--pass)'];
for(i=0;i<SR.length;i++){var s=SR[i],steps=arr(s.Steps),sev=s.Severity||'Info',sm=sevMap[sev]||sevMap.Info;
var ph=[['App / WebView2 init',s.InitWebViewSec||0],['Entra auth',s.AuthNavigationSec||0],['ACS signaling',s.SignalingHandshakeSec||0],['RDP relay / session',s.RdpSessionSec||0]],sum=0;
for(j=0;j<4;j++){sum+=ph[j][1];}var den=Math.max(s.TotalDurationSec||0,sum)||1,bars='';
for(j=0;j<4;j++){bars+='<span title="'+esc(ph[j][0])+': '+ph[j][1]+' s" style="width:'+(ph[j][1]/den*100)+'%;background:'+phc[j]+'"></span>';}
var maxD=1;for(j=0;j<steps.length;j++){if(steps[j].DeltaMs>maxD){maxD=steps[j].DeltaMs;}}
var rows='';for(j=0;j<steps.length;j++){var p=steps[j],cl=p.Slowest?'slow':(p.DeltaMs>=1000?'mid':''),cc=p.Channel==='AppCrash'?'fail':(p.Channel==='RemoteHelp'?'':'warning');
rows+='<tr>'+td('Timestamp',esc(p.Time),'mono')+td('Offset',esc(p.Offset),'mono')+td('Delta','<span class="dbar '+cl+'" style="width:'+Math.max(2,p.DeltaMs/maxD*100)+'%"></span><span class="muted">+'+p.DeltaMs+' ms</span>'+(p.Slowest?' '+pill('warning','slowest'):''))+td('Channel',pill(cc,p.Channel))+td('ID',esc(p.Id))+td('Event detail',esc(p.Message))+'</tr>';}
if(!steps.length){rows='<tr>'+td('Event detail','No events recorded for this session.')+'</tr>';}
var open=(i===0||sev==='Critical'||sev==='Warning'||s.RelayFailed)?' open':'';
sb+='<details class="session-card"'+open+'><summary class="session-summary"><div class="session-row"><strong>Session #'+s.SessionIndex+'</strong><span class="muted">'+esc(s.StartTime)+'</span>'+pill(sm[0]==='info'?'':sm[0],s.Outcome)+'<span class="muted">Setup '+esc(s.SetupBeforeRdp)+DOT+'Total '+esc(s.TotalDuration)+'</span><span class="mono">PID '+esc(s.ProcessId)+'</span>'+(s.CorrelationVector?'<span class="mono">cV: '+esc(s.CorrelationVector)+'</span>':'')+(s.RelayHost?'<span class="muted">Relay: '+esc(s.RelayHost)+'</span>':'')+'</div>'
+'<div class="phase-bar" role="img" aria-label="Session phase distribution">'+bars+'</div><div class="muted small">Init '+ph[0][1]+' s'+DOT+'Auth '+ph[1][1]+' s'+DOT+'Signaling '+ph[2][1]+' s'+DOT+'RDP '+ph[3][1]+' s'+DOT+steps.length+' events</div></summary>'
+'<div class="table-wrap"><table aria-label="Session '+s.SessionIndex+' timeline">'+ths([['Timestamp','15%'],['Offset','9%'],['Delta','14%'],['Channel','11%'],['ID','5%'],['Event detail','46%']])+'<tbody>'+rows+'</tbody></table></div></details>';}
if(SA.length){var sar=[];for(i=0;i<SA.length;i++){sar.push('<tr><td class="mono">'+esc(SA[i].Time)+'</td><td>'+pill('fail',SA[i].Channel)+'</td><td>'+esc(SA[i].Id)+'</td><td>'+esc(SA[i].Message)+'</td></tr>');}
sb+='<div class="comparison-title">Standalone crash / hang alerts</div>'+ctable('Standalone crash and hang alerts',['Time','Channel','ID','Message'],sar);}
h+=section('sessions','Session timeline and waterfall',SES.length+' sessions'+DOT+relayFails+' relay failed'+DOT+'max setup '+(S.WorstSetup||'n/a'),SES.length>0,SES.length?Math.round((SES.length-relayFails)/SES.length*100):0,sb);
/* 3 Endpoints */
var eb='<div class="inventory-summary">';
if(ST){var stm={Open:['pass','Reachable'],NoResponse:['warning','No UDP response'],Blocked:['warning','No UDP response'],BindingError:['info','UDP reachable (STUN error)'],DnsFailed:['warning','DNS failed'],Skipped:['na','Skipped'],InvalidResponse:['warning','Invalid STUN response']},stp=stm[ST.Status]||(ST.UdpStunReachable?['pass','Reachable']:['warning','No UDP response']);eb+='<strong>UDP 3478 STUN</strong> '+pill(stp[0],stp[1])+DOT+esc(ST.Server)+((ST.StunRttMs!==null&&ST.StunRttMs!==undefined)?DOT+'RTT '+ST.StunRttMs+' ms':'')+'<div class="muted">'+esc(ST.Explanation)+'</div><div class="muted small">';
var tl=arr(ST.Tests);for(i=0;i<tl.length;i++){eb+=(i?DOT:'')+'UDP '+esc(tl[i].Port)+': '+(tl[i].Ok?'OK '+tl[i].RttMs+' ms':'no answer'+(tl[i].Error?' ('+esc(tl[i].Error)+')':''));}eb+='</div>';}
else{eb+='<strong>UDP 3478 STUN</strong> '+pill('','Not tested')+DOT+'worldaz.turn.teams.microsoft.com<div class="muted">Network probes are not run in offline mode or when -SkipNetworkTests is used. Ports 3478 to 3481 are probed in a live run.</div>';}
eb+='</div>';
if(E.length){var mx=1;for(i=0;i<E.length;i++){var t0=(E[i].DnsMs||0)+(E[i].PacMs||0)+(E[i].HttpsMs||0);if(t0>mx){mx=t0;}}
eb+='<div class="category-summary">Timing split per endpoint.<div class="status-legend"><span style="--swatch:var(--accepted)">DNS</span><span style="--swatch:var(--deferred)">PAC / proxy lookup</span><span style="--swatch:var(--accent)">HTTPS + TLS</span></div></div>';
eb+='<div class="table-wrap"><table aria-label="Endpoint connectivity and TLS inspection">'+ths([['Endpoint','26%'],['Route and DNS','18%'],['Timing (ms)','17%'],['HTTP','7%'],['Certificate chain','20%'],['Verdict','12%']])+'<tbody>';
for(i=0;i<E.length;i++){var e=E[i],d=e.DnsMs||0,pc=e.PacMs||0,ht=e.HttpsMs||0,vs,vt,vsub='';
if(e.TlsVerdict==='SSL_INSPECTED'){vs='fail';vt='SSL INSPECTED';vsub=e.Inspector;}else if(e.TlsVerdict==='TlsInvalid'){vs='fail';vt='TLS Invalid';vsub=e.SslErrors||e.Error;}else if(e.TlsVerdict==='NoTls'){vs='warning';vt='No TLS';vsub=e.Error;}else if(e.TlsVerdict==='CaptureUnavailable'){vs='info';vt='Uninspected';}else if(e.TlsVerdict==='UnpinnedTrustedRoot'){vs='warning';vt='Unpinned Root';vsub=e.Inspector;}else if(e.TlsVerdict==='Clean'){vs='pass';vt='Clean';}else{vs='info';vt=e.TlsVerdict||'Unknown';}
var route=(e.Route==='DIRECT'?'<span class="status">DIRECT</span>':(String(e.Route).indexOf('PROXY')===0?'<span class="status warning" title="'+esc(e.Route)+'">PROXY</span>':'<span class="status">'+esc(e.Route)+'</span>'))+(e.SyntheticDns?'<span class="origin sec">SYNTHETIC DNS</span>':'')+(e.DnsStatus==='Error'?'<span class="origin sec">DNS ERROR</span>':'');
eb+='<tr data-status="'+vs+'">'+td('Endpoint','<strong>'+esc(e.Host)+'</strong><div class="muted small">'+esc(e.Category)+DOT+esc(e.DocRef)+'</div>')
+td('Route and DNS',route+'<div class="mono muted small">'+esc(e.Ips)+'</div>')
+td('Timing (ms)','<div class="tbar" role="img" aria-label="DNS '+d+' ms, PAC '+pc+' ms, HTTPS '+ht+' ms"><span style="width:'+(d/mx*100)+'%;background:var(--accepted)"></span><span style="width:'+(pc/mx*100)+'%;background:var(--deferred)"></span><span style="width:'+(ht/mx*100)+'%;background:var(--accent)"></span></div><div class="muted small">DNS '+d+DOT+'PAC '+pc+DOT+'HTTPS '+ht+'</div>')
+td('HTTP',esc(e.HttpStatus))
+td('Certificate chain',esc(e.LeafIssuerCn)+'<div class="muted small">exp '+esc(e.LeafNotAfter)+'</div><div class="muted small">Root: '+esc(e.RootCn)+'</div><div class="mono muted small">'+esc(e.RootThumbprint)+'</div>')
+td('Verdict',pill(vs==='info'?'':vs,vt)+(vsub?'<div class="muted small">'+esc(vsub)+'</div>':''))+'</tr>';}
eb+='</tbody></table></div>';}
h+=section('endpoints','Endpoint connectivity and TLS inspection',E.length?(insp+' inspected'+DOT+'avg '+(avg===null?'n/a':avg+' ms')+DOT+'UDP 3478 '+stun):(LIVE?'Not tested (network tests skipped)':'Not tested (offline mode)'),E.length>0,E.length?Math.round(okEp/E.length*100):0,eb);
/* 4 Posture */
var ad=arr(NW.Adapters),sa=arr(AP.SecurityAgents);
function kvc(title,rows){var r='<div class="posture-card"><h3>'+esc(title)+'</h3><dl class="kv">';for(var k=0;k<rows.length;k++){r+='<div class="kv-row"><dt>'+esc(rows[k][0])+'</dt><dd>'+esc(nz(rows[k][1]))+'</dd></div>';}return r+'</dl></div>';}
var prt=nz(ID.AzureAdPrt);if(!LIVE&&String(ID.WamDefaultSet||'').indexOf('0x80070520')>=0){prt='NO (TSS ran as SYSTEM)';}
var pxU=PX.User||{},pxM=PX.Machine||{};
var pacDl=(PX.PacDownloadMs!==null&&PX.PacDownloadMs!==undefined)?PX.PacDownloadMs+' ms'+(PX.PacHttpStatus?' (HTTP '+PX.PacHttpStatus+')':''):(PX.PacError||'Not measured');
var pb='<div class="posture-grid">'
+kvc('System & OS',[['Hostname',DV.ComputerName],['BIOS serial',DV.SerialNumber],['Hardware',hw],['OS edition',DV.OsCaption],['OS build',(DV.OsBuildFull||'')+(DV.OsDisplayVersion?' ('+DV.OsDisplayVersion+')':'')],['App Control (WDAC)',DV.AppControlPolicy],['Time zone',DV.TimeZone],['Context',LIVE?'Live'+DOT+nz(DV.CurrentUser,'unknown user'):'Offline TSS bundle']])
+kvc('Identity (dsregcmd)',[['Entra joined',ID.AzureAdJoined],['Domain joined',ID.DomainJoined],['Workplace joined',ID.WorkplaceJoined],['Tenant name',ID.TenantName],['User PRT',prt],['Enterprise PRT',ID.EnterprisePrt],['WAM status',ID.WamDefaultSet]])
+kvc('Proxy & PAC',[['Effective mode',PX.Mode],['Policy scope',PX.EffectiveScope],['PAC URL',PX.PacUrl||'None'],['PAC download',pacDl],['WPAD auto-detect',yn(PX.WpadEnabled)],['WinHTTP proxy',PX.WinHttp],['Manual proxy',PX.EffectiveProxyServer||'None'],['Proxy bypass',PX.EffectiveProxyOverride||'None']])
+'</div>';
pb+='<div class="comparison-title">Network adapters</div>';
if(ad.length){var ar=[];for(i=0;i<ad.length;i++){var a=ad[i];ar.push(crow([esc(a.Name),esc(a.Description),esc(nz((a.Kind||'')+(a.VpnProduct?' / '+a.VpnProduct:''),'')),esc(nz(a.LinkSpeed,'n/a')),'<span class="mono">'+esc(nz(a.IPv4||a.IPv6,'n/a'))+'</span>','<span class="mono">'+esc(nz(a.Gateway,'n/a'))+'</span>','<span class="mono">'+esc(nz(a.Dns,'n/a'))+'</span>']));}
pb+=ctable('Network adapters',['Interface','Description','Type / tunnel','Link speed','IPv4','Gateway','DNS servers'],ar);}
else{pb+='<div class="inventory-summary" style="border-top:1px solid var(--border)">No active adapter details recorded.</div>';}
pb+='<div class="comparison-title">Remote Help, WebView2, services and security agents</div>';
var cr=[],fl=arr(AP.Files);
if(fl.length){for(i=0;i<fl.length;i++){var fo=fl[i];cr.push(crow([esc(fo.Name),'Remote Help',esc(nz(fo.Version,'n/a')),esc(fo.Present?('Present'+(fo.Signature?DOT+fo.Signature:'')):'Not found'),esc(nz((fo.Signer||'')+(fo.Modified?DOT+fo.Modified:''),''))]));}}
else{cr.push(crow(['RemoteHelp.exe','Remote Help',esc(nz(AP.RemoteHelpVersion,'n/a')),esc(AP.Installed?'Installed':'Not found'),esc(nz(AP.PostureSource,''))]));}
function srcs(x){return arr(x).map(function(q){return q.Scope+': '+q.Version;}).join('; ');}
cr.push(crow(['WebView2 Runtime','Runtime',esc(nz(AP.WebView2Version,'not found')),esc(AP.WebView2Version?'Installed':'Not found'),esc(srcs(AP.WebView2Sources))]));
cr.push(crow(['Microsoft Edge','Browser',esc(nz(AP.EdgeVersion,'not found')),esc(AP.EdgeVersion?'Installed':'Not found'),esc(srcs(AP.EdgeSources))]));
if(AP.IntuneManagementExtension){cr.push(crow(['IntuneManagementExtension','Service','n/a',esc(AP.IntuneManagementExtension.State),esc('Start mode '+AP.IntuneManagementExtension.StartMode)]));}
else{cr.push(crow(['IntuneManagementExtension','Service','n/a',LIVE?'Not found':'Not collected (offline)','']));}
var sv=arr(AP.Services);for(i=0;i<sv.length;i++){cr.push(crow([esc(sv[i].Name),'Service','n/a',esc(sv[i].State),esc('Start mode '+sv[i].StartMode+(sv[i].Path?DOT+sv[i].Path:''))]));}
for(i=0;i<sa.length;i++){cr.push(crow([esc(sa[i].Name),'Security agent',esc(nz(sa[i].Version,'n/a')),'Installed',esc(nz(sa[i].Family,''))]));}
if(!sa.length){cr.push(crow(['Security / SWG / VPN agents','Security agent','n/a','None detected','']));}
pb+=ctable('Installed components and security agents',['Component','Category','Version','State / signature','Details'],cr);
pb+='<div class="comparison-title">Policy checks, installer logs and collection sources</div>';
var pr=[],ps=arr(ES.PolicyScan),ph2=arr(ES.PolicyHits);
for(i=0;i<ps.length;i++){pr.push(crow([esc(ps[i].Source),'Event log scan',esc(ps[i].Status),esc(ps[i].HitCount+' hits of '+ps[i].Scanned+' scanned'),esc(nz(ps[i].Error||ps[i].File,''))]));}
for(i=0;i<ph2.length&&i<10;i++){pr.push(crow([esc(ph2[i].Source),'Policy hit',esc(ph2[i].Action),esc('Event '+ph2[i].Id),esc(ph2[i].Time+DOT+ph2[i].Text)]));}
var np=arr(AP.NotificationPolicies);for(i=0;i<np.length;i++){pr.push(crow([esc(np[i].Name),'Notification policy',esc(np[i].Value),'',esc(np[i].Path)]));}
pr.push(crow(['EnableSecureCredentialPrompting','Policy (CredUI)',esc(nz(AP.EnableSecureCredentialPrompting,LIVE?'Not set':'Not collected')),'',esc('MDM: '+nz(AP.EnableSecureCredentialPromptingMdm,'Not set'))]));
var fw=arr(AP.FirewallRules);for(i=0;i<fw.length;i++){pr.push(crow([esc(nz(fw[i].Name,'Remote Help rule')),esc('Firewall rule ('+fw[i].Store+')'),esc(fw[i].Action+' '+fw[i].Direction+(fw[i].Active?DOT+'Active '+fw[i].Active:'')),'',esc(fw[i].Program)]));}
var lg=arr(AP.AppLogs);for(i=0;i<lg.length;i++){var el=arr(lg[i].ErrorLines);pr.push(crow([esc(lg[i].Name),'Installer log',esc(el.length?'Errors found':'No errors'),esc(el.length+' error lines'),esc(lg[i].Modified+DOT+lg[i].SizeKB+' KB'+(el.length?DOT+el[0]:''))]));}
var xn=arr(ES.XrayNotes);for(i=0;i<xn.length;i++){pr.push(crow([esc(xn[i].File),'TSS xray note',esc(xn[i].Kind),'',esc(xn[i].Summary)]));}
var dg=arr(ES.Diagnostics);for(i=0;i<dg.length;i++){var rawSrc=String(dg[i].Source||''),src=(/[\\]/.test(rawSrc)||/^[A-Za-z]:/.test(rawSrc))?rawSrc.split(/[\\\/]/).pop():rawSrc;pr.push(crow([esc(src),esc('Event source'+DOT+dg[i].Kind+DOT+dg[i].Channel),esc(dg[i].Status),esc(dg[i].Count),esc(nz(dg[i].Error,'')+(dg[i].Skipped?' Skipped '+dg[i].Skipped:'')+(dg[i].Truncated?' Truncated':''))]));}
pb+=ctable('Policy and collection diagnostics',['Source','Type','Status','Records','Notes / details'],pr);
h+=section('posture','Device, identity, proxy and application posture',ad.length+' adapters'+DOT+(S.SecurityAgentCount||sa.length)+' security agents'+DOT+nz(S.ProxyMode||PX.Mode,'n/a')+' proxy',true,0,pb);
h+='<footer><div>Generated by Invoke-RemoteHelpDiagnostics v'+esc(MT.ToolVersion||'1.5.0')+' &#183; self-contained offline report &#183; Pass=100, Warning=50, Fail=0 (Info unscored).</div></footer>';
$('app').innerHTML=h;
$('copyjson').addEventListener('click',function(){copyText(JSON.stringify({Summary:D.Summary,Device:D.Device,Identity:D.Identity,Proxy:D.Proxy,Network:D.Network,App:D.App,Findings:D.Findings},null,2),this);});
initChrome();
})();
</script>
</body>
</html>
'@

$Script:HtmlFleetTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Remote Help fleet comparison</title>
<style>
__CSS__
</style>
</head>
<body>
<a class="skip-link" href="#report-content">Skip to report</a>
<div class="toolbar"><strong id="tb-title">Remote Help fleet comparison</strong><button id="actions-toggle" class="actions-toggle" type="button" aria-expanded="false" aria-controls="report-actions">Actions</button><div id="report-actions" class="toolbar-actions"><button id="theme" type="button" aria-label="Toggle light and dark theme">Theme</button><button id="expand" type="button">Expand all</button><button id="collapse" type="button">Collapse all</button><button id="print" type="button">Print</button></div></div>
<main id="report-content" class="container" tabindex="-1">
<h1>Remote Help fleet comparison</h1>
<div id="app"></div>
</main>
<script id="rh-data" type="application/json">__DATA__</script>
<script>
(function(){
var D=JSON.parse(document.getElementById('rh-data').textContent);
__COMMON__
var R=arr(D.Rows),DOT=' \u00b7 ',i,j;
$('tb-title').innerHTML='Remote Help fleet comparison &#183; '+R.length+' client'+(R.length===1?'':'s');
var cols=[['Device','Device',0],['Serial','BIOS serial',0],['Role','Role',0],['Location','Location',0],['Health','Overall health',0],
['RemoteHelpVersion','Remote Help version',0],['WebView2Version','WebView2 version',0],['ProxyMode','Proxy mode',0],['ProxyRoute','Proxy route (majority)',0],['PacFetchMs','PAC download ms',1],['MaxProxyLookupMs','Max lookup ms',1],
['SslInspectedCount','SSL inspected endpoints',1],['InterceptingCA','Intercepting CA',0],['SyntheticDnsOrVpn','Synthetic DNS / VPN',0],['UdpStun','UDP 3478 STUN',0],
['AvgHttpsMs','Avg HTTPS ms',1],['MaxHttpsMs','Max HTTPS ms',1],['PrtStatus','PRT status',0],['SessionCount','Sessions',2],['WorstSetup','Worst setup (mm:ss)',3],['Crashes','Crashes',1],['RelayFailedSessions','RDP relay failures',1],['AadErrors','AAD errors',1]];
var bi=-1;if(typeof D.BaselineIndex==='number'&&D.BaselineIndex>=0&&D.BaselineIndex<R.length){bi=D.BaselineIndex;}else{for(i=0;i<R.length;i++){if(R[i].Role==='Baseline-Good'){bi=i;break;}}}
var base=bi>=0?R[bi]:null;
function sec(m){if(!m){return 0;}var p=String(m).split(':');return Number(p[0])*60+Number(p[1]);}
var hrank={Healthy:0,Attention:1,Critical:2},netCols=['SslInspectedCount','AvgHttpsMs','MaxHttpsMs','PacFetchMs','MaxProxyLookupMs'];
function cls(c,v,b,row){if(!base||v===b){return '';}var k=c[0],vEmpty=(v===null||v===undefined||v===''),bEmpty=(b===null||b===undefined||b==='');
if(netCols.indexOf(k)>=0&&!(Number(row&&row.EndpointsTested||0)>0&&Number(base.EndpointsTested||0)>0)){return '';}
if(c[2]===1){if(vEmpty||bEmpty){return '';}var nv=Number(v),nb=Number(b);if(isNaN(nv)||isNaN(nb)){return '';}if(nv>nb*1.25&&(nv-nb)>=(k.indexOf('Ms')>0?100:1)){return 'delta-bad';}if(nv<nb*0.75&&(nb-nv)>=(k.indexOf('Ms')>0?100:1)){return 'delta-good';}return '';}
if(c[2]===3){if(vEmpty||bEmpty){return '';}var sv=(row&&row.WorstSetupSec!==null&&row.WorstSetupSec!==undefined&&row.WorstSetupSec!=='')?Number(row.WorstSetupSec):sec(v),sb=(base.WorstSetupSec!==null&&base.WorstSetupSec!==undefined&&base.WorstSetupSec!=='')?Number(base.WorstSetupSec):sec(b);if(isNaN(sv)||isNaN(sb)){return '';}if(sv>sb*1.25&&sv-sb>=5){return 'delta-bad';}if(sv<sb*0.75&&sb-sv>=5){return 'delta-good';}return '';}
if(k==='Health'){if(vEmpty||bEmpty||hrank[v]===undefined||hrank[b]===undefined){return '';}return hrank[v]<hrank[b]?'delta-good':(hrank[v]>hrank[b]?'delta-bad':'');}
if(c[2]===2||k==='Role'||k==='Location'||k==='Device'||k==='Serial'||vEmpty||bEmpty){return '';}
return 'delta';}
var cH=0,cA=0,cC=0,cI=0,cR=0;
for(i=0;i<R.length;i++){if(R[i].Health==='Healthy'){cH++;}else if(R[i].Health==='Attention'){cA++;}else{cC++;}if(Number(R[i].SslInspectedCount||0)>0){cI++;}if(Number(R[i].RelayFailedSessions||0)>0){cR++;}}
function stat(c,v,l){return '<div class="stat'+(c?' '+c:'')+'"><b>'+esc(v)+'</b>'+esc(l)+'</div>';}
var h='<div class="meta-grid"><div class="meta-item">Clients compared<b>'+R.length+'</b></div><div class="meta-item">Baseline device<b>'+esc(base?base.Device:'None')+'</b></div><div class="meta-item">Selection rule<b>'+esc(D.BaselineReason||'No baseline selected')+'</b></div><div class="meta-item">Generated<b>'+esc(D.Generated)+DOT+'v'+esc(D.ToolVersion)+'</b></div></div>';
if(!base){h+='<div class="field-note"><h3>No baseline available</h3><p>No client is tagged <code>Baseline-Good</code> and no Healthy Live capture with network tests was found. Rerun the collection on a known-good client with <code>-ClientRole Baseline-Good</code>, or pass <code>-BaselineDevice</code>, to enable delta highlighting.</p></div>';}
h+='<div class="stats">'+stat('pass',cH,'Healthy')+stat('warn',cA,'Attention')+stat('fail',cC,'Critical')+stat(cI?'fail':'na',cI,'With SSL inspection')+stat(cR?'fail':'na',cR,'With RDP relay failure')+'</div>';
h+='<h2>Side-by-side client matrix</h2><div class="status-legend"><span style="--swatch:var(--fail)">worse than baseline</span><span style="--swatch:var(--warn)">differs from baseline</span><span style="--swatch:var(--pass)">better than baseline</span></div><div class="comparison-wrap" style="margin-top:10px"><table class="comparison-table matrix" aria-label="Side-by-side client matrix"><thead><tr><th>Metric</th>';
for(i=0;i<R.length;i++){h+='<th>'+esc(R[i].Device)+(i===bi?'<div class="muted small">baseline</div>':'')+'<div class="muted small">'+esc(R[i].Mode)+DOT+esc(String(R[i].CollectedAt||'').slice(0,16).replace('T',' '))+'</div></th>';}
h+='</tr></thead><tbody>';
for(j=0;j<cols.length;j++){var c=cols[j];h+='<tr><td class="k">'+esc(c[1])+'</td>';for(i=0;i<R.length;i++){var v=R[i][c[0]],cl=(i===bi)?'':cls(c,v,base?base[c[0]]:null,R[i]);
var txt=(v===null||v===undefined||v==='')?'<span class="muted">n/a</span>':(c[0]==='Health'?'<span class="status '+(v==='Healthy'?'pass':(v==='Attention'?'warning':'fail'))+'">'+esc(v)+'</span>':esc(v));
h+='<td'+(cl?' class="'+cl+'"':'')+'>'+txt+'</td>';}h+='</tr>';}
h+='</tbody></table></div>';
h+='<h2>Deltas versus baseline</h2>';
if(base){var keyCols=['ProxyMode','ProxyRoute','InterceptingCA','SyntheticDnsOrVpn','UdpStun','PrtStatus','WebView2Version','RemoteHelpVersion'];
for(i=0;i<R.length;i++){if(i===bi){continue;}var rr=R[i],bad=[];
for(j=0;j<cols.length;j++){var cc=cols[j],x=cls(cc,rr[cc[0]],base[cc[0]],rr);if(x==='delta-bad'||(x==='delta'&&keyCols.indexOf(cc[0])>=0)){bad.push(cc[1]+': '+nz(rr[cc[0]],'n/a')+' (baseline '+nz(base[cc[0]],'n/a')+')');}}
var body='<div class="inventory-summary">'+(bad.length?'<ul><li>'+bad.map(esc).join('</li><li>')+'</li></ul>':'No relevant differences to the baseline.')+'</div>';
h+='<section class="category'+(bad.length?' open':'')+'" id="cat-d'+i+'"><button type="button" class="category-head" aria-controls="body-d'+i+'"><span class="chevron">&#9654;</span><strong>'+esc(rr.Device)+'</strong><span class="category-meta">'+esc(nz(rr.Role,'Unspecified'))+DOT+esc(nz(rr.Location,'Unknown'))+DOT+bad.length+' differences</span></button><div class="category-progress"><i style="width:'+(bad.length?0:100)+'%"></i></div><div class="category-body" id="body-d'+i+'">'+body+'</div></section>';}
if(R.length<2){h+='<div class="inventory-summary" style="border-top:1px solid var(--border)">Only the baseline client was loaded.</div>';}}
else{h+='<div class="inventory-summary" style="border-top:1px solid var(--border)">No baseline available.</div>';}
h+='<footer><div>Generated by Invoke-RemoteHelpDiagnostics v'+esc(D.ToolVersion||'1.5.0')+' &#183; self-contained offline report</div></footer>';
$('app').innerHTML=h;
initChrome();
})();
</script>
</body>
</html>
'@

function Resolve-CustomHtmlTarget {
    param([string]$RequestedPath, [string]$DefaultFileName)
    if ([string]::IsNullOrWhiteSpace($RequestedPath)) { return '' }
    $p = $RequestedPath.Trim()
    try {
        # File system semantics: relative, drive-relative (C:report.html) and not-yet-existing paths resolve without requiring the target to exist
        $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p)
        $isDir = $false
        if (Test-Path -LiteralPath $p -PathType Leaf) { $isDir = $false }
        elseif (Test-Path -LiteralPath $p -PathType Container) { $isDir = $true }
        elseif ($p -match '[\\/]$' -or $p -notmatch '\.html?$') { $isDir = $true }
        if ($isDir) {
            [void][System.IO.Directory]::CreateDirectory($full)
            return (Join-Path $full $DefaultFileName)
        }
        $parent = Split-Path -Path $full -Parent
        if ($parent) { [void][System.IO.Directory]::CreateDirectory($parent) }
        return $full
    }
    catch {
        Write-Warning ('-HtmlPath "{0}" could not be resolved: {1}' -f $RequestedPath, $_.Exception.Message)
        return ''
    }
}

function New-HtmlFromTemplate {
    param([string]$Template, [string]$Json, [string]$Title)
    $safe = $Json.Replace('<', '\u003c').Replace('>', '\u003e').Replace('&', '\u0026')
    $safeTitle = ([string]$Title).Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
    $html = $Template.Replace('__CSS__', $Script:HtmlCss).Replace('__COMMON__', $Script:HtmlJsCommon).Replace('__TITLE__', $safeTitle).Replace('__DATA__', $safe)
    return (Remove-EmDash $html)
}

#endregion


#region Compare mode

$Script:FleetSummaryColumns = @(
    'Device', 'Serial', 'Role', 'Location', 'Mode', 'CollectedAt', 'RemoteHelpVersion', 'WebView2Version', 'ProxyMode', 'ProxyRoute',
    'PacFetchMs', 'MaxProxyLookupMs', 'EndpointsTested', 'SslInspectedCount', 'TlsInvalidCount', 'HttpBlockCount', 'InterceptingCA',
    'SyntheticDnsOrVpn', 'UdpStun', 'AvgHttpsMs', 'MaxHttpsMs', 'PrtStatus', 'SessionCount', 'WorstSetupSec', 'WorstSetup', 'Crashes', 'RelayFailedSessions', 'AadErrors', 'Health'
)

function ConvertTo-FleetRow {
    param($Summary)
    $o = [ordered]@{}
    foreach ($c in $Script:FleetSummaryColumns) {
        $v = $null
        if ($Summary.PSObject.Properties[$c]) { $v = $Summary.$c }
        $o[$c] = $v
    }
    return [pscustomobject]$o
}

function ConvertFrom-FleetJson {
    param([string]$Text, [string]$Origin, $Seen)
    try {
        $obj = $Text | ConvertFrom-Json
        if ($obj -and $obj.Summary) {
            $key = ('{0}|{1}' -f $obj.Summary.Device, $obj.Summary.CollectedAt)
            if (-not $Seen.ContainsKey($key)) {
                $Seen[$key] = $true
                return (ConvertTo-FleetRow -Summary $obj.Summary)
            }
        }
        else { Write-Warning ('Skipping (no Summary block): ' + $Origin) }
    }
    catch { Write-Warning ('Skipping unreadable JSON: ' + $Origin) }
    return $null
}

function Read-FleetRows {
    param([string]$Folder)
    $rows = @()
    $seen = @{}
    foreach ($jf in @(Get-ChildItem -LiteralPath $Folder -Recurse -File -Filter '*-RemoteHelpDiag.json' -ErrorAction SilentlyContinue)) {
        if ($jf.Length -gt $Script:ZipMaxJsonBytes) { Write-Warning ('Skipping oversized JSON (> 25 MB): ' + $jf.FullName); continue }
        try {
            $txt = Read-TextAutoUtf8 -Path $jf.FullName
            $r = ConvertFrom-FleetJson -Text $txt -Origin $jf.FullName -Seen $seen
            if ($r) { $rows += $r }
        }
        catch { Write-Warning ('Skipping unreadable file: ' + $jf.FullName + ' (' + $_.Exception.Message + ')') }
    }
    $zips = @(Get-ChildItem -LiteralPath $Folder -Recurse -File -Filter '*.zip' -ErrorAction SilentlyContinue)
    if ($zips.Count -gt 0) { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue }
    foreach ($zf in $zips) {
        $zip = $null
        $taken = 0; $totalBytes = [int64]0
        try {
            $zip = [System.IO.Compression.ZipFile]::OpenRead($zf.FullName)
            foreach ($entry in $zip.Entries) {
                if ($entry.Name -notlike '*-RemoteHelpDiag.json') { continue }
                if ($taken -ge $Script:ZipMaxEntries -or ($totalBytes + $entry.Length) -gt $Script:ZipMaxTotalBytes) { Write-Warning ('ZIP budget reached, remaining entries skipped: ' + $zf.FullName); break }
                if ($entry.Length -gt $Script:ZipMaxJsonBytes) { Write-Warning ('Skipping oversized ZIP entry (> 25 MB): ' + $zf.FullName + '!' + $entry.FullName); continue }
                $taken++; $totalBytes += $entry.Length
                try {
                    $ms = New-Object System.IO.MemoryStream
                    $es = $entry.Open()
                    try { $es.CopyTo($ms) } finally { $es.Close() }
                    $txt = Convert-BytesToText -Bytes $ms.ToArray()
                    $r = ConvertFrom-FleetJson -Text $txt -Origin ($zf.FullName + '!' + $entry.FullName) -Seen $seen
                    if ($r) { $rows += $r }
                }
                catch { Write-Warning ('Skipping unreadable ZIP entry: ' + $zf.FullName + '!' + $entry.FullName) }
            }
        }
        catch { Write-Warning ('Skipping unreadable ZIP: ' + $zf.FullName) }
        finally { if ($zip) { $zip.Dispose() } }
    }
    return @($rows)
}

function Get-FleetTime {
    param($Value)
    try { return [datetime]([string]$Value) } catch { return [datetime]::MinValue }
}

function Select-FleetBaseline {
    param($Rows, [string]$Requested)
    $sel = $null; $reason = ''
    if ($Requested) {
        $m = @($Rows | Where-Object { $_.Device -eq $Requested })
        if ($m.Count -gt 0) {
            $sel = @($m | Sort-Object { Get-FleetTime $_.CollectedAt } -Descending)[0]
            $reason = ('Selected explicitly with -BaselineDevice {0} (newest capture of that device).' -f $Requested)
        }
        else { Write-Warning ('-BaselineDevice {0} not found in the loaded results; falling back to automatic selection.' -f $Requested) }
    }
    if (-not $sel) {
        $cands = @($Rows | Where-Object { $_.Role -eq 'Baseline-Good' })
        if ($cands.Count -eq 1) { $sel = $cands[0]; $reason = 'Only client tagged Baseline-Good.' }
        elseif ($cands.Count -gt 1) {
            $live = @($cands | Where-Object { $_.Mode -eq 'Live' -and [int]$_.EndpointsTested -gt 0 })
            if ($live.Count -gt 0) {
                $sel = @($live | Sort-Object { Get-FleetTime $_.CollectedAt } -Descending)[0]
                $reason = ('{0} clients are tagged Baseline-Good; the newest Live capture with network tests was chosen. Use -BaselineDevice to override.' -f $cands.Count)
            }
            else {
                $sel = @($cands | Sort-Object { Get-FleetTime $_.CollectedAt } -Descending)[0]
                $reason = ('{0} clients are tagged Baseline-Good but none has Live network tests; the newest capture was chosen. Use -BaselineDevice to override.' -f $cands.Count)
            }
        }
    }
    if (-not $sel) {
        $healthy = @($Rows | Where-Object { $_.Mode -eq 'Live' -and [int]$_.EndpointsTested -gt 0 -and $_.Health -eq 'Healthy' })
        if ($healthy.Count -gt 0) {
            $sel = @($healthy | Sort-Object { Get-FleetTime $_.CollectedAt } -Descending)[0]
            $reason = 'No client is tagged Baseline-Good; the newest Healthy Live capture with network tests was used as the baseline. Use -BaselineDevice to override.'
        }
        else { $reason = 'No client is tagged Baseline-Good and no Healthy Live capture with network tests exists; no baseline selected.' }
    }
    return [pscustomobject]@{ Row = $sel; Reason = $reason }
}

function Invoke-CompareMode {
    if (-not (Test-Path -LiteralPath $CompareFolder)) { throw "CompareFolder not found: $CompareFolder" }
    Write-Host ('Loading client results from ' + $CompareFolder) -ForegroundColor Cyan
    $rows = @(Read-FleetRows -Folder $CompareFolder)
    if ($rows.Count -eq 0) { throw 'No *-RemoteHelpDiag.json files (or ZIP bundles containing them) found.' }
    $bl = Select-FleetBaseline -Rows $rows -Requested $BaselineDevice
    $selDevice = ''; $selStamp = ''
    if ($bl.Row) { $selDevice = [string]$bl.Row.Device; $selStamp = [string]$bl.Row.CollectedAt }
    $rows = @($rows | Sort-Object @{ Expression = { if ($selDevice -and $_.Device -eq $selDevice -and [string]$_.CollectedAt -eq $selStamp) { 0 } else { 1 } } }, Device, CollectedAt)
    $baseIdx = -1
    if ($bl.Row) { $baseIdx = 0 }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $dir = Join-Path $OutputRoot ('RHFleet_' + $stamp)
    [void](New-Item -ItemType Directory -Force -Path $dir)
    $payload = [pscustomobject]@{
        ToolVersion = $Script:ToolVersion; Generated = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); Rows = $rows
        BaselineIndex = $baseIdx; BaselineDevice = $selDevice; BaselineReason = $bl.Reason
    }
    $json = $payload | ConvertTo-Json -Depth 5 -Compress
    $htmlContent = New-HtmlFromTemplate -Template $Script:HtmlFleetTemplate -Json $json -Title 'Fleet'
    $bundleHtmlPath = Join-Path $dir 'RemoteHelp-Fleet-Comparison.html'
    $csvPath = Join-Path $dir 'RemoteHelp-Fleet-Comparison.csv'
    Write-TextFile -Path $bundleHtmlPath -Content $htmlContent -Bom $false
    $customHtml = Resolve-CustomHtmlTarget -RequestedPath $Script:HtmlPath -DefaultFileName 'RemoteHelp-Fleet-Comparison.html'
    $reportOut = $bundleHtmlPath
    if ($customHtml -and $customHtml -ne $bundleHtmlPath) {
        try {
            Write-TextFile -Path $customHtml -Content $htmlContent -Bom $false
            $reportOut = $customHtml
        }
        catch { Write-Warning ('Could not write the HTML report to {0}: {1}. The bundle copy is kept.' -f $customHtml, $_.Exception.Message) }
    }
    Write-CsvFile -Path $csvPath -Rows $rows
    Write-Host ''
    Write-Host ('Clients compared : {0}' -f $rows.Count) -ForegroundColor Green
    if ($bl.Row) { Write-Host ('Baseline         : {0} ({1})' -f $selDevice, $bl.Reason) }
    $rows | Format-Table Device, Role, Location, Health, SslInspectedCount, AvgHttpsMs, UdpStun, SessionCount, WorstSetup -AutoSize | Out-String | Write-Host
    Write-Host ('HTML : {0}' -f $reportOut)
    Write-Host ('CSV  : {0}' -f $csvPath)
    if (-not $NoOpenHtml) { try { Start-Process -FilePath $reportOut } catch {} }
}

#endregion

#region Offline sources (TSS DND_SetupReport zip / folder) and static posture

$Script:OfflineZipRx = '(?i)(RemoteHelp.*Operational.*\.evtx$|RemoteAssistance.*Operational.*\.evtx$|AAD.*Operational.*\.evtx$|(^|[\\/])([^\\/%]*_)?System(-Schannel)?\.evtx$|(^|[\\/])([^\\/%]*_)?Application(-Crashes)?\.evtx$|AppLocker.*EXE.*\.evtx$|CodeIntegrity.*Operational.*\.evtx$|_SystemInfo\.txt$|_DSregCmd\.txt$|dsreg.*\.txt$|_NETWORK_Proxy\.txt$|_NETWORK_TCPIP_info\.txt$|_reg_Uninstall\.txt$|_reg_Policies\.txt$|xray_ISSUES-FOUND_.*\.txt$|xray_INFO_.*\.txt$|Remote_help_.*\.log$)'
$Script:NestedSdpRx = '(?i)(^|[\\/])(ps)?SDP_[^\\/]*\.zip$'
$Script:PolicyHitRx = '(?i)Remote Help|RemoteHelp|RhService|RemoteHelpRDP|EdgeWebView|msedgewebview2'
$Script:ZipMaxEntries = 60
$Script:ZipMaxEntryBytes = 150MB
$Script:ZipMaxJsonBytes = 25MB
$Script:ZipMaxTotalBytes = 400MB

function New-OfflineTempDir {
    if (-not $Script:OfflineTemp) {
        $Script:OfflineTemp = Join-Path $env:TEMP ('RHOffline_' + [Guid]::NewGuid().ToString('N'))
        [void](New-Item -ItemType Directory -Force -Path $Script:OfflineTemp)
    }
    return $Script:OfflineTemp
}

function Remove-OfflineTempDir {
    if ($Script:OfflineTemp -and (Test-Path -LiteralPath $Script:OfflineTemp)) {
        try { Remove-Item -LiteralPath $Script:OfflineTemp -Recurse -Force -ErrorAction Stop }
        catch { Write-Warning ('Could not remove temporary folder {0}: {1}' -f $Script:OfflineTemp, $_.Exception.Message) }
    }
    $Script:OfflineTemp = $null
}

function Expand-OfflineZip {
    # Selective extraction: only the small set of files this tool analyzes is written to disk (never WinSxS, hives or driver data)
    param([string]$ZipPath, [string]$Dest, [switch]$NestedSdp)
    $count = 0
    $total = [int64]0
    [void](New-Item -ItemType Directory -Force -Path $Dest)
    $fullRoot = [System.IO.Path]::GetFullPath($Dest).TrimEnd('\') + '\'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = $null
    try {
        $z = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
        $n = 0
        foreach ($en in $z.Entries) {
            if (-not $en.Name) { continue }
            $hit = $false
            if ($NestedSdp) { $hit = ($en.FullName -match $Script:NestedSdpRx) } else { $hit = ($en.FullName -match $Script:OfflineZipRx) }
            if (-not $hit) { continue }
            if ($count -ge $Script:ZipMaxEntries) { Add-CollectionDiag -Source (Split-Path $ZipPath -Leaf) -Kind 'Extract' -Status 'Truncated' -Detail ('Entry budget reached ({0}); remaining matches skipped.' -f $Script:ZipMaxEntries); break }
            if ($en.Length -gt $Script:ZipMaxEntryBytes) { Add-CollectionDiag -Source $en.Name -Kind 'Extract' -Status 'Skipped' -Detail ('Entry exceeds the per-entry budget ({0} MB).' -f [int]($Script:ZipMaxEntryBytes / 1MB)); continue }
            if (($total + $en.Length) -gt $Script:ZipMaxTotalBytes) { Add-CollectionDiag -Source (Split-Path $ZipPath -Leaf) -Kind 'Extract' -Status 'Truncated' -Detail ('Total extraction budget reached ({0} MB).' -f [int]($Script:ZipMaxTotalBytes / 1MB)); break }
            $n++
            $dir = Join-Path $Dest ('{0:0000}' -f $n)
            $target = [System.IO.Path]::GetFullPath((Join-Path $dir $en.Name))
            if (-not $target.StartsWith($fullRoot, [StringComparison]::OrdinalIgnoreCase)) { continue }
            [void](New-Item -ItemType Directory -Force -Path $dir)
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($en, $target, $true)
            $total += $en.Length
            $count++
        }
    }
    catch { Add-CollectionDiag -Source (Split-Path $ZipPath -Leaf) -Kind 'Extract' -Status 'Failed' -Detail $_.Exception.Message }
    finally { if ($z) { $z.Dispose() } }
    return $count
}

function Test-HasRemoteHelpEvtx {
    param([string[]]$Path)
    return [bool](@(Get-ChildItem -LiteralPath $Path -Recurse -File -Filter '*.evtx' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)RemoteHelp.*Operational' } | Select-Object -First 1).Count)
}

function Resolve-OfflineSource {
    # Returns one or more roots: the outer TSS content plus, when the Remote Help EVTX only lives in a nested (ps)SDP_*.zip, the extracted nested content
    param([string]$Path)
    $full = (Resolve-Path -LiteralPath $Path).Path
    $item = Get-Item -LiteralPath $full
    if ($item.PSIsContainer) {
        if (Test-HasRemoteHelpEvtx -Path $full) { return @($full) }
        $nested = @(Get-ChildItem -LiteralPath $full -Recurse -File -Filter '*.zip' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)^(ps)?SDP_' })
        if ($nested.Count -eq 0) { return @($full) }
        $tmp = New-OfflineTempDir
        $nd = Join-Path $tmp 'Nested'
        $i = 0
        foreach ($nz in $nested) { $i++; [void](Expand-OfflineZip -ZipPath $nz.FullName -Dest (Join-Path $nd ('N{0:00}' -f $i))) }
        return @($full, $nd)
    }
    if ($item.Extension -ne '.zip') { throw "OfflineLogPath must be a directory or a .zip file: $Path" }
    $tmp = New-OfflineTempDir
    Write-Host ('  Selective extraction from {0} ...' -f $item.Name) -ForegroundColor DarkGray
    $outer = Join-Path $tmp 'Z00'
    [void](Expand-OfflineZip -ZipPath $full -Dest $outer)
    if (Test-HasRemoteHelpEvtx -Path $outer) { return @($outer) }
    $sdp = Join-Path $tmp 'NestedSdp'
    [void](Expand-OfflineZip -ZipPath $full -Dest $sdp -NestedSdp)
    $nestedZips = @(Get-ChildItem -LiteralPath $sdp -Recurse -File -Filter '*.zip' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    if ($nestedZips.Count -eq 0) { return @($outer) }
    $nd = Join-Path $tmp 'Nested'
    $i = 0
    foreach ($nz in $nestedZips) { $i++; [void](Expand-OfflineZip -ZipPath $nz -Dest (Join-Path $nd ('N{0:00}' -f $i))) }
    return @($outer, $nd)
}

function ConvertFrom-TssSystemInfo {
    param([string]$Text)
    $r = [ordered]@{ Hostname = ''; OsCaption = ''; OsBuild = ''; Manufacturer = ''; Model = ''; TimeZone = ''; AppControl = ''; AppControlEnforced = $false; Adapters = @() }
    $adapters = @()
    $cur = $null
    $inNet = $false
    foreach ($l in @($Text -split "\r?\n")) {
        if ($inNet) {
            if ($l -match '^\S') { $inNet = $false }
            else {
                if ($l -match '^\s*\[\d+\]:\s*(\S.*?)\s*$') {
                    $v = $Matches[1]
                    if ($v -match '^\d{1,3}(\.\d{1,3}){3}$') { if ($cur) { $cur.IPv4 += $v } }
                    elseif ($v -match '^[0-9a-fA-F]*:[0-9a-fA-F:]*(%\d+)?$') { if ($cur) { $cur.IPv6 += $v } }
                    else {
                        $cur = [pscustomobject]@{ Description = $v; Name = ''; Status = ''; DhcpServer = ''; Gateway = ''; IPv4 = @(); IPv6 = @() }
                        $adapters += $cur
                    }
                }
                elseif ($cur -and $l -match '^\s*(Connection Name|Verbindungsname)\s*:\s*(\S.*?)\s*$') { $cur.Name = $Matches[2] }
                elseif ($cur -and $l -match '^\s*Status\s*:\s*(\S.*?)\s*$') { $cur.Status = $Matches[1] }
                elseif ($cur -and $l -match '^\s*(DHCP Server|DHCP-Server)\s*:\s*(\S+)') { $cur.DhcpServer = $Matches[2] }
                elseif ($cur -and $l -match '^\s*(Default Gateway|Standardgateway)\s*:\s*(\S+)') { $cur.Gateway = $Matches[2] }
                continue
            }
        }
        if ($l -match '^\s*(Host Name|Hostname)\s*:\s*(\S.*?)\s*$') { if (-not $r.Hostname) { $r.Hostname = $Matches[2] } }
        elseif ($l -match '^\s*(OS Name|Betriebssystemname)\s*:\s*(\S.*?)\s*$') { $r.OsCaption = $Matches[2] }
        elseif ($l -match '^\s*(OS Version|Betriebssystemversion)\s*:\s*(\S.*?)\s*$') {
            $v = $Matches[2]
            if ($v -match 'Build\s+(\d+)') { $r.OsBuild = $Matches[1] }
            elseif ($v -match '^\d+\.\d+\.(\d+)') { $r.OsBuild = $Matches[1] }
        }
        elseif ($l -match '^\s*(System Manufacturer|Systemhersteller)\s*:\s*(\S.*?)\s*$') { $r.Manufacturer = $Matches[2] }
        elseif ($l -match '^\s*(System Model|Systemmodell)\s*:\s*(\S.*?)\s*$') { $r.Model = $Matches[2] }
        elseif ($l -match '^\s*(Time Zone|Zeitzone)\s*:\s*(\S.*?)\s*$') { $r.TimeZone = $Matches[2] }
        elseif ($l -match '^\s*(App Control for Business|Windows Defender Application Control) policy\s*:\s*(\S.*?)\s*$') {
            $r.AppControl = $Matches[2]
            if ($Matches[2] -match '(?i)^(Enforced|Erzwungen)') { $r.AppControlEnforced = $true }
        }
        elseif ($l -match '^\s*(Network Card\(s\)|Netzwerkkarte\(n\))\s*:') { $inNet = $true }
    }
    $rows = @(foreach ($a in $adapters) {
            if ($a.Status -match '(?i)disconnected|getrennt|not present|nicht vorhanden') { continue }
            if (@($a.IPv4).Count -eq 0 -and @($a.IPv6).Count -eq 0) { continue }
            $kind = Get-AdapterKind -Name $a.Name -Desc $a.Description
            [pscustomobject]@{
                Name = $a.Name; Description = $a.Description; LinkSpeed = ''; Kind = $kind.Kind; VpnProduct = $kind.Product
                IPv4 = (@($a.IPv4) -join ', '); IPv6 = (@($a.IPv6) -join ', '); Dns = ''; Gateway = $a.Gateway; DhcpServer = $a.DhcpServer
            }
        })
    $r.Adapters = @($rows)
    return [pscustomobject]$r
}

function ConvertFrom-TssProxy {
    # bitsadmin /util /getieproxy prints one block per service account; localsystem is preferred. The interactive user's HKCU proxy is not part of TSS.
    param([string]$Text, [string]$PoliciesText)
    $r = [ordered]@{ WinHttp = ''; PerUserDisabled = $false; PacUrl = ''; ProxyServer = ''; Autodetect = $false; Usage = ''; Account = ''; Direct = $false; PolicyPerUser = $null }
    if ($Text -match '(?s)(Aktuelle WinHTTP-Proxyeinstellungen|Current WinHTTP proxy settings)[^\r\n]*[\r\n]+(.*?)(={10,}|$)') {
        $lines = @(($Matches[2] -split "\r?\n") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $r.WinHttp = ($lines -join ' | ')
    }
    if ($Text -match 'disables the storage of proxy settings per user') { $r.PerUserDisabled = $true }

    $blocks = [ordered]@{}
    $curAcct = ''
    $buf = New-Object System.Text.StringBuilder
    foreach ($l in @($Text -split "\r?\n")) {
        if ($l -match '(?i)getieproxy\s+(localsystem|networkservice|localservice)') {
            if ($curAcct) { $blocks[$curAcct] = $buf.ToString() }
            $curAcct = $Matches[1].ToLowerInvariant(); [void]$buf.Clear()
        }
        elseif ($curAcct) { [void]$buf.AppendLine($l) }
    }
    if ($curAcct) { $blocks[$curAcct] = $buf.ToString() }
    $section = $Text
    if ($blocks.Count -gt 0) {
        $pick = @($blocks.Keys | Where-Object { $_ -eq 'localsystem' })
        if ($pick.Count -eq 0) { $pick = @($blocks.Keys | Select-Object -First 1) }
        $r.Account = $pick[0]
        $section = $blocks[$pick[0]]
    }
    if ($section -match '(?im)^\s*(Auto discovery script URL|Automatische Konfigurationsskript-URL|Auto-Konfigurations-URL)\s*:\s*(\S+)') { $r.PacUrl = $Matches[2] }
    if ($section -match '(?im)^\s*(Proxy (server|list)|Proxyserver|Proxyliste)(\(s\))?\s*:\s*(\S+)') { $r.ProxyServer = $Matches[4] }
    if ($section -match '(?im)^\s*(Proxy usage|Proxyverwendung)\s*:\s*(\S+)') { $r.Usage = $Matches[2] }
    if ($r.Usage -match '(?i)AUTODETECT') { $r.Autodetect = $true }
    if ($section -match '(?im)^\s*(Direct access|Direkter Zugriff|No proxy server|Kein Proxyserver)') { $r.Direct = $true }

    if ($PoliciesText) {
        if ($PoliciesText -match '(?im)^\s*ProxySettingsPerUser\s+REG_DWORD\s+(0x[0-9a-fA-F]+|\d+)') { $r.PolicyPerUser = [Convert]::ToInt32($Matches[1], $(if ($Matches[1] -like '0x*') { 16 } else { 10 })) }
        if (-not $r.PacUrl -and $PoliciesText -match '(?im)^\s*AutoConfigURL\s+REG_SZ\s+(\S+)') { $r.PacUrl = $Matches[1] }
        if (-not $r.ProxyServer -and $PoliciesText -match '(?im)^\s*ProxyServer\s+REG_SZ\s+(\S+)') { $r.ProxyServer = $Matches[1] }
        if ($r.PolicyPerUser -eq 0) { $r.PerUserDisabled = $true }
    }
    return [pscustomobject]$r
}

function ConvertFrom-TssUninstall {
    param([string]$Text)
    $norm = $Text -replace '(HKEY_(LOCAL_MACHINE|CURRENT_USER|USERS)\\)', "`n`$1"
    $r = [ordered]@{ RemoteHelpVersion = ''; RemoteHelpFound = $false; WebView2Version = ''; EdgeVersion = ''; SecurityAgents = @(); ParsedKeys = 0 }
    $agents = @()
    $seen = @{}
    $r.ParsedKeys = @([regex]::Matches($norm, '(?m)^HKEY_(LOCAL_MACHINE|CURRENT_USER|USERS)\\')).Count
    foreach ($b in @($norm -split "\r?\n(?=HKEY_)")) {
        if ($b -notmatch '(?m)^[ \t]*DisplayName[ \t]+REG_\w+[ \t]+(\S.*?)[ \t\r]*$') { continue }
        $name = $Matches[1]
        $ver = ''
        if ($b -match '(?m)^[ \t]*DisplayVersion[ \t]+REG_\w+[ \t]+(\S.*?)[ \t\r]*$') { $ver = $Matches[1] }
        if ($name -eq 'Remote Help') { $r.RemoteHelpFound = $true; if ($ver) { $r.RemoteHelpVersion = $ver } }
        elseif ($name -match '(?i)Edge\s*WebView2') { if ($ver) { $r.WebView2Version = $ver } }
        elseif ($name -eq 'Microsoft Edge') { if ($ver) { $r.EdgeVersion = $ver } }
        elseif ($name -match $Script:SecurityAgentRx) {
            $k = ('{0}|{1}' -f $name, $ver)
            if (-not $seen.ContainsKey($k)) { $seen[$k] = $true; $agents += [pscustomobject]@{ Name = $name; Version = $ver; Family = (Get-SecurityAgentFamily $name) } }
        }
    }
    $r.SecurityAgents = @($agents)
    return [pscustomobject]$r
}

function ConvertFrom-TssXray {
    param([string]$Text, [string]$File)
    $kind = 'Info'
    if ($File -match 'ISSUES-FOUND') { $kind = 'IssuesFound' }
    $flat = ($Text -replace '\s+', ' ').Trim()
    $parts = @($flat -split '\*\*\s*Issue\s+\d+')
    $rows = @()
    if ($parts.Count -gt 1) {
        for ($i = 1; $i -lt $parts.Count; $i++) {
            $s = ($parts[$i] -replace '^\s*\*+\s*', '').Trim()
            if ($s.Length -gt 280) { $s = $s.Substring(0, 280) + '...' }
            if ($s) { $rows += [pscustomobject]@{ File = $File; Kind = $kind; Summary = $s } }
        }
    }
    elseif ($flat) {
        if ($flat.Length -gt 280) { $flat = $flat.Substring(0, 280) + '...' }
        $rows += [pscustomobject]@{ File = $File; Kind = $kind; Summary = $flat }
    }
    return @($rows)
}

function Get-PolicyBlockHits {
    # AppLocker (8003 report-only / 8004 blocked) and Code Integrity (3076 report-only / 3077 blocked) events that mention Remote Help or WebView2
    param([string]$Path, [string]$Source, [int[]]$Ids)
    $res = [pscustomobject]@{ Source = $Source; File = (Split-Path $Path -Leaf); Status = 'OK'; Scanned = 0; Hits = @(); Error = '' }
    try {
        Get-WinEvent -FilterHashtable @{ Path = $Path; Id = $Ids } -ErrorAction Stop | ForEach-Object {
            $res.Scanned++
            $t = (@($_.Properties | ForEach-Object { [string]$_.Value }) -join ' ')
            if ($t -match $Script:PolicyHitRx -and @($res.Hits).Count -lt 200) {
                $act = 'Report-only'
                if ($_.Id -eq 8004 -or $_.Id -eq 3077) { $act = 'Blocked' }
                if ($t.Length -gt 300) { $t = $t.Substring(0, 300) }
                $res.Hits += [pscustomobject]@{ Time = (Format-LocalTime $_.TimeCreated.ToUniversalTime() 'yyyy-MM-dd HH:mm:ss'); Source = $Source; Id = [int]$_.Id; Action = $act; Text = $t }
            }
        }
    }
    catch {
        $fq = [string]$_.FullyQualifiedErrorId
        if ($fq -like '*NoMatchingEventsFound*') { $res.Status = 'Empty' }
        else { $res.Status = 'ReadError'; $res.Error = $_.Exception.Message }
    }
    return $res
}

function Get-LocationFromAdapters {
    param($Adapters)
    $a = @($Adapters)
    if (@($a | Where-Object { $_.Kind -eq 'VPN/Tunnel' }).Count -gt 0) { return @{ Tag = 'VPN'; Reason = 'VPN/tunnel adapter with IPv4 address is up (TSS SystemInfo)' } }
    $ips = (@($a | ForEach-Object { $_.IPv4 }) -join ', ')
    if ($ips -match '(^|,\s*)192\.168\.') { return @{ Tag = 'HomeOffice'; Reason = 'Active adapter with 192.168.x.x address (TSS SystemInfo)' } }
    if ($ips -match '(^|,\s*)(10\.|172\.(1[6-9]|2[0-9]|3[01])\.)') { return @{ Tag = 'Office'; Reason = 'Active adapter with 10.x / 172.16-31.x address (TSS SystemInfo)' } }
    return @{ Tag = 'Unknown'; Reason = 'Could not infer location from TSS SystemInfo' }
}

function Get-TssPosture {
    param([string[]]$Root, [string]$Machine, [string]$Location, $AppLogs)
    $files = @(Get-ChildItem -LiteralPath $Root -Recurse -File -ErrorAction SilentlyContinue)
    $found = @()
    $read = {
        param($rx)
        $f = @($files | Where-Object { $_.Name -match $rx } | Select-Object -First 1)
        if ($f.Count -eq 0) { return $null }
        try { return [pscustomobject]@{ Name = $f[0].Name; Text = (Read-TextAutoUtf8 -Path $f[0].FullName) } }
        catch { Add-CollectionDiag -Source $f[0].Name -Kind 'Read' -Status 'ReadError' -Detail $_.Exception.Message; return $null }
    }

    $dev = [ordered]@{
        ComputerName = $(if ($Machine) { $Machine } else { 'OFFLINE' }); SerialNumber = ''; Manufacturer = ''; Model = ''; OsCaption = 'Not collected (offline EVTX analysis)'
        OsBuild = ''; OsUbr = ''; OsDisplayVersion = ''; OsBuildFull = ''; CurrentUser = 'Offline TSS bundle'; IsAdmin = $null
        TimestampIso = (Get-Date).ToString('o'); CollectedDisplay = (Get-Date).ToString('yyyy-MM-dd HH:mm zzz'); TimeZone = (Get-TimeZoneName); PowerShell = $PSVersionTable.PSVersion.ToString()
        AppControlPolicy = ''; PostureSource = 'EVTX only'
    }
    $loc = $Location
    $locReason = 'Offline analysis'
    if ($loc -eq 'Auto') { $loc = 'Unknown' }
    $adapters = @()
    $sf = & $read '(?i)_SystemInfo\.txt$'
    if ($sf) {
        $found += $sf.Name
        $si = ConvertFrom-TssSystemInfo -Text $sf.Text
        if ($si.Hostname) {
            $dev.ComputerName = $si.Hostname.ToUpperInvariant()
        }
        if ($si.OsCaption) { $dev.OsCaption = $si.OsCaption }
        if ($si.OsBuild) { $dev.OsBuild = $si.OsBuild; $dev.OsBuildFull = $si.OsBuild }
        if ($si.Manufacturer) { $dev.Manufacturer = $si.Manufacturer }
        if ($si.Model) { $dev.Model = $si.Model }
        if ($si.TimeZone) { $dev.TimeZone = $si.TimeZone }
        if ($si.AppControl) { $dev.AppControlPolicy = $si.AppControl }
        $dev.PostureSource = 'TSS SystemInfo'
        $adapters = @($si.Adapters)
        if ($loc -eq 'Unknown' -and $Location -eq 'Auto') { $g = Get-LocationFromAdapters -Adapters $adapters; $loc = $g.Tag; $locReason = $g.Reason }
        elseif ($Location -ne 'Auto') { $locReason = 'Set by parameter' }
    }
    $vpn = @($adapters | Where-Object { $_.Kind -eq 'VPN/Tunnel' })
    $network = [pscustomobject]@{
        Adapters = @($adapters); VpnDetected = ($vpn.Count -gt 0); VpnProducts = @($vpn | ForEach-Object { $_.VpnProduct } | Where-Object { $_ } | Select-Object -Unique)
        LocationTag = $loc; LocationReason = $locReason
    }

    $proxy = [pscustomobject]@{ Mode = 'Not collected (offline)'; ProxySettingsPerUser = $null; EffectiveScope = ''; EffectiveProxyServer = ''; EffectiveProxyOverride = ''; User = $null; Machine = $null; WinHttp = ''; WpadEnabled = $false; PacUrl = ''; PacDownloadMs = $null; PacHttpStatus = ''; PacError = ''; PacBytes = $null }
    $pf = & $read '(?i)_NETWORK_Proxy\.txt$'
    if ($pf) {
        $found += $pf.Name
        $polText = $null
        $polf = & $read '(?i)_reg_Policies\.txt$'
        if ($polf) { $found += $polf.Name; $polText = $polf.Text }
        $px = ConvertFrom-TssProxy -Text $pf.Text -PoliciesText $polText
        $mode = 'None (direct)'
        if ($px.PacUrl) { $mode = 'PAC' } elseif ($px.Autodetect) { $mode = 'WPAD (auto-detect)' } elseif ($px.ProxyServer) { $mode = 'Manual' }
        $perUser = $null
        $scope = 'Service accounts only (user HKCU proxy not in TSS)'
        if ($px.PerUserDisabled) { $perUser = 0; $scope = 'Machine (ProxySettingsPerUser=0 policy)' }
        elseif ($null -ne $px.PolicyPerUser) { $perUser = $px.PolicyPerUser }
        $effServer = ''
        if ($mode -eq 'Manual') { $effServer = $px.ProxyServer }
        $proxy = [pscustomobject]@{
            Mode = $mode; ProxySettingsPerUser = $perUser; EffectiveScope = $scope; EffectiveProxyServer = $effServer; EffectiveProxyOverride = ''
            User = [pscustomobject]@{ AutoDetect = $null; ConnectionFlagsAutoDetect = $px.Autodetect; AutoConfigURL = $px.PacUrl; ProxyEnable = $null; ProxyServer = $px.ProxyServer; ProxyOverride = '' }
            Machine = [pscustomobject]@{ AutoDetect = $null; AutoConfigURL = $px.PacUrl; ProxyEnable = $null; ProxyServer = $px.ProxyServer }
            WinHttp = $px.WinHttp; WpadEnabled = $px.Autodetect; PacUrl = $px.PacUrl; PacDownloadMs = $null; PacHttpStatus = ''; PacError = ''; PacBytes = $null
        }
    }

    $app = [pscustomobject]@{
        InstallDir = ''; Installed = $false; RemoteHelpVersion = ''; Files = @(); Services = @(); IntuneManagementExtension = $null; WebView2Version = ''; WebView2Sources = @()
        EdgeVersion = ''; EdgeSources = @(); NotificationPolicies = @(); NotificationsBlocked = $false; EnableSecureCredentialPrompting = $null; EnableSecureCredentialPromptingMdm = $null
        FirewallRules = @(); AppLogs = @($AppLogs); SecurityAgents = @(); PostureSource = 'EVTX only'
    }
    $uf = & $read '(?i)_reg_Uninstall\.txt$'
    if ($uf) {
        $found += $uf.Name
        $un = ConvertFrom-TssUninstall -Text $uf.Text
        if ($un.ParsedKeys -gt 0) {
            $app.Installed = [bool]$un.RemoteHelpFound
            $app.RemoteHelpVersion = $un.RemoteHelpVersion
            $app.WebView2Version = $un.WebView2Version
            $app.EdgeVersion = $un.EdgeVersion
            $app.SecurityAgents = @($un.SecurityAgents)
            $app.PostureSource = 'TSS reg_Uninstall'
        }
        else { $app.PostureSource = 'Unparsed' }
    }

    $xray = @()
    foreach ($xf in @($files | Where-Object { $_.Name -match '(?i)^xray_(ISSUES-FOUND|INFO)_.*\.txt$' })) {
        try { $xray += @(ConvertFrom-TssXray -Text (Read-TextAutoUtf8 -Path $xf.FullName) -File $xf.Name); $found += $xf.Name }
        catch { Add-CollectionDiag -Source $xf.Name -Kind 'Read' -Status 'ReadError' -Detail $_.Exception.Message }
    }

    $scan = @()
    $alf = @($files | Where-Object { $_.Name -match '(?i)AppLocker.*EXE.*\.evtx$' } | Select-Object -First 1)
    if ($alf.Count -gt 0) { $scan += (Get-PolicyBlockHits -Path $alf[0].FullName -Source 'AppLocker EXE/DLL' -Ids @(8003, 8004)) }
    $cif = @($files | Where-Object { $_.Name -match '(?i)CodeIntegrity.*Operational.*\.evtx$' } | Select-Object -First 1)
    if ($cif.Count -gt 0) { $scan += (Get-PolicyBlockHits -Path $cif[0].FullName -Source 'Code Integrity' -Ids @(3076, 3077)) }

    return [pscustomobject]@{ Device = [pscustomobject]$dev; Network = $network; Proxy = $proxy; App = $app; XrayNotes = @($xray); PolicyScan = @($scan | ForEach-Object { [pscustomobject]@{ Source = $_.Source; File = $_.File; Status = $_.Status; Scanned = $_.Scanned; HitCount = @($_.Hits).Count; Error = $_.Error } }); PolicyHits = @($scan | ForEach-Object { $_.Hits }); Files = @($found) }
}

#endregion

#region Main (Live / Offline)

function Get-OfflineAppLogs {
    param([string[]]$Root)
    $files = @(Get-ChildItem -LiteralPath $Root -Recurse -File -Filter 'Remote_help_*.log' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 5)
    return @(foreach ($lf in $files) {
            $hits = @(Get-LogErrorLines -Path $lf.FullName)
            [pscustomobject]@{ Name = $lf.Name; Modified = $lf.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'); SizeKB = [math]::Round($lf.Length / 1KB, 1); Path = $lf.FullName; ErrorLines = @($hits) }
        })
}

function Copy-RawAppLogs {
    # Unredacted copies of Remote_help_*.log; indexed names keep same-named files from different folders from overwriting each other
    param($Logs, [string]$RawDir)
    $all = @($Logs)
    $dup = @($all | Group-Object { $_.Name.ToLowerInvariant() } | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name })
    $i = 0
    foreach ($l in $all) {
        $i++
        $leaf = $l.Name
        if ($dup -contains $l.Name.ToLowerInvariant()) { $leaf = ('{0:00}_{1}' -f $i, $l.Name) }
        try { Copy-Item -LiteralPath $l.Path -Destination (Join-Path $RawDir $leaf) -Force -ErrorAction Stop }
        catch { Add-CollectionDiag -Source $l.Name -Kind 'Copy' -Status 'Failed' -Detail $_.Exception.Message }
    }
}

function Invoke-Collection {
    $isOffline = ($Script:Mode -eq 'Offline')
    if ($isOffline -and -not (Test-Path -LiteralPath $OfflineLogPath)) { throw "OfflineLogPath not found: $OfflineLogPath" }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    Write-Host ('Remote Help diagnostics v{0} - mode {1} - admin: {2} - language mode: {3}' -f $Script:ToolVersion, $Script:Mode, (Test-IsAdmin), $Script:LanguageMode) -ForegroundColor Cyan

    # Device and identity
    $device = $null; $identity = $null; $network = $null; $proxy = $null; $app = $null
    $offlineRoot = $null
    if ($isOffline) { $offlineRoot = Resolve-OfflineSource -Path $OfflineLogPath }
    if (-not $isOffline) {
        Write-Host '[1/5] Device, identity, network' -ForegroundColor Cyan
        $device = Get-DevicePosture
        $identity = Get-IdentityPosture
        $network = Get-NetworkPosture -RequestedLocation 'Auto'
        Write-Host '[2/5] Proxy, PAC, Remote Help and WebView2 posture' -ForegroundColor Cyan
        $proxy = Get-ProxyPosture -RunNetwork (-not $SkipNetworkTests)
        $app = Get-AppPosture
    }

    $computer = $env:COMPUTERNAME
    $serialPart = 'NOSERIAL'
    if ($device) {
        $computer = $device.ComputerName
        $sp = ($device.SerialNumber -replace '[^A-Za-z0-9\-]', '')
        if ($sp) { $serialPart = $sp }
    }
    elseif ($isOffline) { $computer = 'OFFLINE' }

    # Bundle folders are created after the first offline event read when the machine name is known
    $safeComputer = Get-SafePathSegment $computer 'OFFLINE'
    $bundleName = ('RHDiag_{0}_{1}_{2}' -f $safeComputer, $serialPart, $stamp)
    $bundleDir = Join-Path $OutputRoot $bundleName
    [void](New-Item -ItemType Directory -Force -Path $bundleDir)
    $rawDir = $null
    if ($IncludeRawLogs) {
        $rawDir = Join-Path $bundleDir 'RawLogs'
        [void](New-Item -ItemType Directory -Force -Path $rawDir)
    }

    Write-Host '[3/5] Event logs and session reconstruction' -ForegroundColor Cyan
    $offlineArg = $null
    if ($isOffline) { $offlineArg = $offlineRoot }
    $sources = Get-EventSources -OfflinePath $offlineArg -Days $DaysBack -RawDir $rawDir
    $built = Build-Sessions -Sources $sources

    if ($isOffline) {
        $machine = ''
        if (@($sources.Machines).Count -gt 0) { $machine = [string]@($sources.Machines)[0] }
        $dsregFile = @(Get-ChildItem -LiteralPath $offlineRoot -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)dsreg' } | Select-Object -First 1)
        $dsLines = @()
        if ($dsregFile.Count -gt 0) {
            try { $dsLines = @((Read-TextAutoUtf8 -Path $dsregFile[0].FullName) -split "\r?\n") }
            catch { Add-CollectionDiag -Source $dsregFile[0].Name -Kind 'Read' -Status 'ReadError' -Detail $_.Exception.Message }
        }
        $identity = ConvertFrom-DsregText -Lines $dsLines
        $tss = Get-TssPosture -Root $offlineRoot -Machine $machine -Location 'Auto' -AppLogs @(Get-OfflineAppLogs -Root $offlineRoot)
        $device = $tss.Device; $network = $tss.Network; $proxy = $tss.Proxy; $app = $tss.App
        $sources | Add-Member -NotePropertyName XrayNotes -NotePropertyValue @($tss.XrayNotes) -Force
        $sources | Add-Member -NotePropertyName PolicyScan -NotePropertyValue @($tss.PolicyScan) -Force
        $sources | Add-Member -NotePropertyName PolicyHits -NotePropertyValue @($tss.PolicyHits) -Force
        $sources | Add-Member -NotePropertyName PostureFiles -NotePropertyValue @($tss.Files) -Force
        if ($device.SerialNumber) { $serialPart = ($device.SerialNumber -replace '[^A-Za-z0-9\-]', '') }
        if ($device.ComputerName -and $device.ComputerName -ne 'OFFLINE') { $machine = $device.ComputerName }
        if ($machine) {
            # Rename bundle folder to include the real machine name
            $newName = ('RHDiag_{0}_{1}_{2}' -f (Get-SafePathSegment $machine 'OFFLINE'), $serialPart, $stamp)
            $newDir = Join-Path $OutputRoot $newName
            try { Move-Item -LiteralPath $bundleDir -Destination $newDir -Force -ErrorAction Stop; $bundleName = $newName; $bundleDir = $newDir; if ($IncludeRawLogs) { $rawDir = Join-Path $bundleDir 'RawLogs' } } catch {}
        }
        $computer = $device.ComputerName
        $safeComputer = Get-SafePathSegment $computer 'OFFLINE'
    }
    if ($IncludeRawLogs) { Copy-RawAppLogs -Logs @($app.AppLogs) -RawDir $rawDir }

    $connectivity = [pscustomobject]@{ Endpoints = @(); Stun = $null; CaptureAvailable = $false; LanguageMode = $Script:LanguageMode; CloudRegion = $CloudRegion; IncludeUnattended = [bool]$IncludeUnattendedEndpoints }
    if (-not $isOffline -and -not $SkipNetworkTests) {
        Write-Host '[4/5] Endpoint, SSL inspection and STUN probes (about 1 minute)' -ForegroundColor Cyan
        $connectivity = Invoke-ConnectivityTests -Region $CloudRegion -IncludeUnattended ([bool]$IncludeUnattendedEndpoints)
    }
    else { Write-Host '[4/5] Network tests skipped' -ForegroundColor DarkGray }

    if ($null -eq $sources.PSObject.Properties['XrayNotes']) {
        $sources | Add-Member -NotePropertyName XrayNotes -NotePropertyValue @() -Force
        $sources | Add-Member -NotePropertyName PolicyScan -NotePropertyValue @() -Force
        $sources | Add-Member -NotePropertyName PolicyHits -NotePropertyValue @() -Force
        $sources | Add-Member -NotePropertyName PostureFiles -NotePropertyValue @() -Force
    }
    $newest = @($built.Sessions | Select-Object -Last 1)
    if ($newest.Count -gt 0) {
        if (-not $app.RemoteHelpVersion -and $newest[0].AppMsiVersion) { $app.RemoteHelpVersion = $newest[0].AppMsiVersion }
        if (-not $app.WebView2Version -and $newest[0].WebView2Runtime) { $app.WebView2Version = $newest[0].WebView2Runtime }
    }

    $sources.Diagnostics = @($sources.Diagnostics) + @($Script:CollectionDiag)

    $P = [pscustomobject]@{
        Meta = [pscustomobject]@{
            Mode = $Script:Mode; ToolVersion = $Script:ToolVersion; ClientRole = $ClientRole
            DaysBack = $DaysBack; OfflineLogPath = $OfflineLogPath; TotalSessions = $built.TotalSessions; Elevated = (Test-IsAdmin); BundleName = $bundleName
            LanguageMode = $Script:LanguageMode; CloudRegion = $CloudRegion; IncludeUnattended = [bool]$IncludeUnattendedEndpoints
        }
        Device = $device; Identity = $identity; Network = $network; Proxy = $proxy; App = $app; Connectivity = $connectivity
        Sessions = $built.Sessions; StandaloneAlerts = $built.StandaloneAlerts
        CorrelatedAlerts = @($sources.AppCrash | ForEach-Object { [pscustomobject]@{ Time = (Format-LocalTime $_.TimeUtc 'yyyy-MM-dd HH:mm:ss'); Machine = $_.Machine; Channel = $_.Channel; Id = $_.Id; Message = (Get-EventText $_) } })
        EventSources = $sources
    }
    $findings = @(Get-Findings -P $P)
    $P | Add-Member -NotePropertyName Findings -NotePropertyValue $findings
    $P | Add-Member -NotePropertyName Health -NotePropertyValue (Get-OverallHealth -Findings $findings)
    $summary = Get-DiagSummary -P $P
    $P | Add-Member -NotePropertyName Summary -NotePropertyValue $summary

    Write-Host '[5/5] Writing report bundle' -ForegroundColor Cyan
    $payload = [pscustomobject]@{
        Meta = $P.Meta; Summary = $summary; Health = $P.Health; Device = $device; Identity = $identity; Network = $network; Proxy = $proxy; App = $app
        Connectivity = $connectivity; Sessions = $built.Sessions; StandaloneAlerts = $built.StandaloneAlerts; CorrelatedAlerts = $P.CorrelatedAlerts; Findings = $findings
        EventSources = [pscustomobject]@{
            RhLog = $sources.RhLog; RhLogNote = $sources.RhLog.Note; Sources = $sources.Sources; Machines = $sources.Machines; Diagnostics = $sources.Diagnostics
            XrayNotes = @($sources.XrayNotes); PolicyScan = @($sources.PolicyScan); PolicyHits = @($sources.PolicyHits | Select-Object -First 50); PostureFiles = @($sources.PostureFiles)
            Counts = [pscustomobject]@{ RemoteHelp = @($sources.RemoteHelp).Count; Aad = @($sources.Aad).Count; Schannel = @($sources.Schannel).Count; AppCrash = @($sources.AppCrash).Count; RemoteAssistance = @($sources.RemoteAssistance).Count }
        }
    }
    $json = Remove-EmDash ($payload | ConvertTo-Json -Depth 8 -Compress)
    $jsonPath = Join-Path $bundleDir ($safeComputer + '-RemoteHelpDiag.json')
    Write-TextFile -Path $jsonPath -Content $json -Bom $false
    $defaultHtmlName = ('RemoteHelp-Report-' + $safeComputer + '.html')
    $htmlContent = New-HtmlFromTemplate -Template $Script:HtmlReportTemplate -Json $json -Title $computer
    $bundleHtmlPath = Join-Path $bundleDir $defaultHtmlName
    Write-TextFile -Path $bundleHtmlPath -Content $htmlContent -Bom $false
    $customHtml = Resolve-CustomHtmlTarget -RequestedPath $Script:HtmlPath -DefaultFileName $defaultHtmlName
    $reportOut = $bundleHtmlPath
    if ($customHtml -and $customHtml -ne $bundleHtmlPath) {
        try {
            Write-TextFile -Path $customHtml -Content $htmlContent -Bom $false
            $reportOut = $customHtml
        }
        catch { Write-Warning ('Could not write the HTML report to {0}: {1}. The bundle copy is kept.' -f $customHtml, $_.Exception.Message) }
    }
    Write-CsvFile -Path (Join-Path $bundleDir 'Endpoint-Matrix.csv') -Rows @($connectivity.Endpoints | Select-Object Host, Category, DocRef, Route, PacMs, PacLookupError, DnsMs, DnsStatus, Ips, SyntheticDns, HttpsMs, HttpStatus, HttpBlock, TlsVerdict, Inspector, LeafIssuer, LeafSubject, LeafNotAfter, RootSubject, RootThumbprint, SslErrors, Error)
    $tl = @(foreach ($s in $built.Sessions) {
            foreach ($st in $s.Steps) {
                [pscustomobject]@{ SessionIndex = $s.SessionIndex; Machine = $s.Machine; SessionStart = $s.StartTime; Outcome = $s.Outcome; SetupBeforeRdp = $s.SetupBeforeRdp; Time = $st.Time; Offset = $st.Offset; DeltaMs = $st.DeltaMs; Slowest = $st.Slowest; Channel = $st.Channel; EventId = $st.Id; Message = $st.Message }
            }
        })
    Write-CsvFile -Path (Join-Path $bundleDir 'Session-Timeline.csv') -Rows $tl

    $zipPath = Join-Path $OutputRoot ($bundleName + '.zip')
    try {
        if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force -ErrorAction Stop }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::CreateFromDirectory($bundleDir, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $true)
    }
    catch { Write-Warning ('ZIP creation failed: ' + $_.Exception.Message); $zipPath = $null }
    if ($zipPath -and (Test-Path -LiteralPath $zipPath) -and (Get-Item -LiteralPath $zipPath).Length -gt 2MB) { Write-Warning 'ZIP is larger than 2 MB; consider a smaller -DaysBack.' }

    Write-ConsoleSummary -P $P -ReportPath $reportOut -ZipPath $zipPath
    if (-not $NoOpenHtml) { try { Start-Process -FilePath $reportOut } catch {} }
}

try {
    if ($Script:Mode -eq 'Compare') { Invoke-CompareMode }
    else {
        try { Invoke-Collection }
        finally { Remove-OfflineTempDir }
    }
    exit 0
}
catch {
    Write-Host ('ERROR: ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray
    exit 1
}

#endregion
