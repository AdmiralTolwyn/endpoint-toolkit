# AutoStopTrace

> **Proof of concept / support notice:** AutoStopTrace is sample
> proof-of-concept code provided **AS IS**, without warranty. It is not an
> official Microsoft product and is not supported under Microsoft support
> programs or services. The customer must test and validate it in a
> non-production environment and is responsible for privacy, legal and
> security approvals, deployment, operation, retention and resulting data.
> The captured traces contain sensitive authentication metadata (user names,
> process names, network activity). This notice applies to the sample toolkit,
> not to the support status of the Microsoft Auth scripts (`Auth.zip`) or other
> underlying Microsoft or third-party products.

Event-triggered wrapper around the Microsoft Auth diagnostic scripts
(`start-auth.ps1` / `stop-auth.ps1`). It keeps a circular ETW trace running and
stops it automatically at the moment a chosen NTSTATUS (default `0xC00000BB`)
is logged, so the buffers still contain the failing sign-in, unlock or Windows
Hello for Business (WHfB) operation. It then exports the event logs, writes the
failure time and packages everything into one ZIP64 archive. Everything runs in
Windows PowerShell 5.1.

| Script / file | Purpose | Admin? |
|---|---|---|
| `Install-AutoStopTrace.ps1` | Optionally provisions the Auth scripts (online or offline), registers the SYSTEM event-triggered task and starts the circular trace. Supports `-WhatIf`. | Yes (not for `-WhatIf`) |
| `Stop-OnFailure.ps1` | Emergency stop path run by the task: stops the trace, exports `Security.evtx`, `System.evtx` and `Hfb_Oper_AutoStop.evtx`, writes `FAILURE-TIME.txt`, disables the task and builds `authlogs-<stamp>.zip`. `-DryRun` rehearses it. | Yes (not for `-DryRun`) |
| `Uninstall-AutoStopTrace.ps1` | Removes the task, stops residual collectors, removes runtime state files and optionally the Auth scripts. Never deletes captured evidence. | Yes (not for `-WhatIf`) |
| `AutoStopTrace-TaskTemplate.xml` | Task Scheduler 1.2 template; the installer fills in the subscription, arguments and paths. | No |
| `Test-AutoStopTrace.ps1` | Offline validation suite (parse, encoding, helper functions, ZIP handling, `-WhatIf` and `-DryRun` flows). | No |
| `README.md` | This document. | No |

## Why this wrapper exists

Running the Auth scripts by hand during an intermittent failure does not work
well. The wrapper exists because of these measured or observed behaviours:

- **Circular ETW wraps fast.** The `NGC.etl` collector wraps at roughly
  407 MiB per minute on a busy client. With the default 2048 MB buffer that is
  about 5 minutes of history, so the trace must stop within seconds of the
  failure. A person cannot react that fast; an event-triggered task can.
- **`Auth.zip` v6.3 uses a relative `.\authlogs` path.** `stop-auth.ps1`
  writes to the current working directory. A SYSTEM task starts in
  `C:\Windows\System32`, so without a fixed working directory the logs land in
  the wrong place. The task XML and `Stop-OnFailure.ps1` both set the working
  directory to `AuthPath` for the child process. `start-auth.ps1` also deletes
  `.\authlogs` on startup, so the installer refuses to run over existing logs
  without `-Force`, and `-Force` renames them to `authlogs-previous-<stamp>`
  first.
- **`Nettrace.etl` defaults to 1 GB.** The `netsh trace` capture is limited to
  1 GB unless `-netshsize` is passed. `-NetshSizeMB` (512 to 8192, default 2048)
  sets it.
- **`Security.evtx` is not exported by `stop-auth.ps1`.** The wrapper exports
  `Security.evtx`, `System.evtx` and the HelloForBusiness Operational log with
  `wevtutil epl` so the triggering event is always in the archive.
- **Event Log XPath string comparison is case-sensitive.** `Status='0xC00000BB'`
  never matches; the event text is lowercase hex. The installer normalizes any
  accepted input (`0xC00000BB`, `c00000bb`) to lowercase `0xc00000bb`.
- **The code can be in `Status` or `SubStatus`.** Event 4625 reports a generic
  `Status` and a precise `SubStatus`; HFB Event 7001 has
  `AuthenticationErrorStatus` and `AuthenticationErrorSubStatus`. The task
  matches the target on both fields.

## Prerequisites

- Windows 10 or 11, or Windows Server (the `-whfb` switch is disabled
  automatically on Domain Controllers).
- Windows PowerShell 5.1.
- Administrator elevation (SYSTEM is used for the task). `-WhatIf`, `-DryRun`
  and `Test-AutoStopTrace.ps1` do not need it.
- At least 20 GB free disk space on the `AuthPath` drive. Circular buffers,
  the netsh trace and the final ZIP can use 15 to 35 GB. The installer warns
  below 20 GB; `Stop-OnFailure.ps1` skips zipping and leaves `authlogs` intact
  when space is too low.
- Outbound HTTPS to `https://aka.ms/authscripts` for `-DownloadAuthScripts`,
  or a pre-downloaded `Auth.zip` for `-AuthZipPath` or a manual extract.

## Run order and deployment modes

Open an elevated Windows PowerShell and change to the toolkit folder. Add
`-WhatIf` to any install command to preview every step without changes.

1. **One-command online install**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1 -DownloadAuthScripts
   ```
   Creates `C:\ms` if needed, restricts its ACL to SYSTEM and Administrators
   (the SYSTEM task runs the scripts stored there), downloads `Auth.zip` to
   `C:\ms\Auth.zip` (TLS 1.2, proxy credentials, ZIP header check, SHA-256
   printed), extracts only `start-auth.ps1`, `stop-auth.ps1` and
   `TSS_AUT.psm1`, copies the toolkit, registers the task and starts the trace.
   If the Auth scripts are already present the download is skipped; add
   `-Force` to re-download.
2. **Offline or air-gapped install**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1 -AuthZipPath D:\drop\Auth.zip
   ```
   Download `Auth.zip` on a connected jump host, copy it with the toolkit and
   extract from the local file. `-DownloadAuthScripts` and `-AuthZipPath`
   cannot be combined.
3. **Pre-extracted `Auth.zip` folder**
   Extract `Auth.zip` into `C:\ms` yourself (or any `-AuthPath`), then run:
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1
   ```
   The installer stops with a hint if `start-auth.ps1`, `stop-auth.ps1` or
   `TSS_AUT.psm1` is missing.
4. **Custom NTSTATUS or substatus hunting**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1 -DownloadAuthScripts -StatusCode 0xC0000380
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-AutoStopTrace.ps1 -DownloadAuthScripts -StatusCode c000040c -SkipHfb7001
   ```
   The task name becomes `AuthTrace-AutoStop-0xC0000380` unless `-TaskName`
   is given. Pass the same `-StatusCode` to the uninstaller.
5. **Surviving reboots**
   - Default circular mode survives Modern Standby sleep and wake but **not** a
     full reboot. After a reboot, re-run the install command with `-Force`.
   - With `-Persist` the Auth scripts register AutoLogger sessions. Reboot once
     right after installing so they start.

Leave the trace running during normal use. When the status is logged, the
SYSTEM task runs `Stop-OnFailure.ps1` once; no user action is needed. Run the
trace for a few days only, because circular tracing consumes disk and some CPU.

## Parameter reference

### Install-AutoStopTrace.ps1

| Parameter | Default | Description |
|---|---|---|
| `-AuthPath` | `C:\ms` | Working folder for scripts, logs and toolkit. Drive roots such as `C:\` are rejected. |
| `-DownloadAuthScripts` | off | Download `Auth.zip` from `-AuthScriptsUrl` into `<AuthPath>\Auth.zip` and extract the three required scripts. |
| `-AuthScriptsUrl` | `https://aka.ms/authscripts` | HTTPS source for the download. Non-HTTPS URLs are rejected. |
| `-AuthZipPath` | empty | Local `Auth.zip` to extract (offline). Cannot be combined with `-DownloadAuthScripts`. |
| `-DownloadTimeoutSeconds` | `120` | HTTP timeout, range 10 to 600. |
| `-StatusCode` | `0xc00000bb` | Target NTSTATUS, 8 hex digits with or without `0x`, any case. Normalized to lowercase. Matches `Status` and `SubStatus`. |
| `-EtwSizeMB` | `2048` | Circular ETW size per collector, range 256 to 8192 (the limit `Auth.zip` enforces). |
| `-NetshSizeMB` | `2048` | `Nettrace.etl` size, range 512 to 8192. |
| `-SkipWhfb` | off | Omit `-whfb` from `start-auth.ps1` (WHfB tracing is included by default; always omitted on Domain Controllers). |
| `-SkipLogonType2` | off | Match LogonType 7 (unlock) only; LogonType 2 (interactive) is included by default. |
| `-SkipHfb7001` | off | Subscribe to Security 4625 only; HelloForBusiness/Operational Event 7001 is included by default. |
| `-Persist` | off | Pass `-persist` (AutoLogger) so tracing survives reboots. |
| `-TaskName` | derived | `AuthTrace-AutoStop-0x<HEX>` from `-StatusCode` when not supplied. |
| `-Force` | off | Restart over an active trace, AutoLogger or existing `authlogs`. Before anything is downloaded or started it disables the old task, stops the old trace, renames `authlogs` to `authlogs-previous-<yyyyMMdd-HHmmss>` and clears the trigger flag; it also re-downloads the scripts. |
| `-WhatIf` / `-Confirm` | | Standard `ShouldProcess` support. `-WhatIf` works against an `AuthPath` that does not exist yet. |

Output: a console summary and one `[pscustomobject]` (task name, status,
provisioning source, XPath filters, sizes, `WhatIf` flag).

### Stop-OnFailure.ps1

Normally started by the scheduled task; run it by hand only to rehearse.

| Parameter | Default | Description |
|---|---|---|
| `-AuthPath` | script folder | Folder with the Auth scripts and `authlogs`. |
| `-StatusCode` | `0xc00000bb` | Target status. An invalid or placeholder value falls back to the default so the shutdown never aborts. |
| `-TaskName` | `AuthTrace-AutoStop-0xC00000BB` | Task disabled after the first trigger. |
| `-EventRecordId` | empty | `$(EventRecordID)` from the task value queries. |
| `-EventTimeUtc` | empty | `$(EventTimeUTC)` from the task value queries. |
| `-LogonType` | empty | `$(LogonType)` from the task value queries. |
| `-EventChannel` | empty | `$(EventChannel)`. Unresolved placeholders are ignored. |
| `-EventId` | empty | `$(EventId)`. Unresolved placeholders are ignored. |
| `-DryRun` | off | Log and echo the stop, export and disable steps without running them. Still writes `FAILURE-TIME.txt`, the archive and `AutoStopTrace.dryrun.flag` (never `AutoStopTrace.triggered.flag`, so a rehearsal cannot disarm a live installation). |

Protections: named mutex `Global\AutoStopTrace_<HEX>` (`Local\` fallback),
idempotent `AutoStopTrace.triggered.flag` (written only after the stop sequence
ran), working directory fixed to `AuthPath`, 45-minute timeout on
`stop-auth.ps1` (killed child is awaited for 10 seconds), residual `auth_*` ETW
fallback stop, every step isolated so one failure never skips the next, a
disk-space guard (raw size + 256 MB) and a streaming ZIP64 writer (no 2 GB
limit) that lists unreadable files in `authlogs/_ZIP-SKIPPED-FILES.txt`.

### Uninstall-AutoStopTrace.ps1

| Parameter | Default | Description |
|---|---|---|
| `-AuthPath` | `C:\ms` | Folder with the Auth scripts and logs. |
| `-StatusCode` | `0xc00000bb` | Used to derive the task name. |
| `-TaskName` | derived | `AuthTrace-AutoStop-0x<HEX>` from `-StatusCode` when not supplied. |
| `-SkipStopTrace` | off | Leave any running Auth trace untouched. Cannot be combined with `-RemoveAuthScripts`. |
| `-RemoveAuthScripts` | off | After stopping traces, also delete `start-auth.ps1`, `stop-auth.ps1`, `TSS_AUT.psm1` and `Auth.zip`. `authlogs*`, `FAILURE-TIME.txt` and `*.log` are always preserved. |
| `-WhatIf` / `-Confirm` | | Standard `ShouldProcess` support. |

## Output files and evidence

| File | Location | Meaning |
|---|---|---|
| `authlogs-<yyyyMMdd-HHmmss>.zip` | `AuthPath` | ZIP64 archive of `authlogs`; the stamp is the failure time. Upload this. Missing when disk space was too low (zip `authlogs` manually). |
| `FAILURE-TIME.txt` | `AuthPath` and `AuthPath\authlogs` | Failure time (local and UTC), event record, channel, status, substatus, logon type, user and caller process. |
| `AutoStopTrace.log` | `AuthPath` | Timestamped log of every wrapper step. |
| `AutoStopTrace-stop-auth.log` | `AuthPath` | Exit code, stdout and stderr of `stop-auth.ps1`. |
| `AutoStopTrace.triggered.flag` | `AuthPath` | Present after the first trigger (written once the stop sequence ran); later triggers are ignored. Removed by `-Force` and by the uninstaller. |
| `AutoStopTrace.dryrun.flag` | `AuthPath` | Same role for `-DryRun` rehearsals, kept separate so a rehearsal never disarms a live installation. Removed by the uninstaller. |
| `authlogs-previous-<yyyyMMdd-HHmmss>` | `AuthPath` | Previous `authlogs` folder preserved by `-Force` (`start-auth.ps1` would delete it). |
| `AutoStopTrace-RegisteredTask.xml` | `AuthPath` | Exact task XML that was registered. |
| `Security.evtx`, `System.evtx`, `Hfb_Oper_AutoStop.evtx` | `AuthPath\authlogs` | Event logs exported with `wevtutil epl`. |

## Check status, collect results, uninstall

Status (elevated PowerShell):

```powershell
Get-ScheduledTask -TaskName 'AuthTrace-AutoStop-0xC00000BB' | Select-Object TaskName, State
logman query -ets | findstr /i "auth_"
Test-Path C:\ms\FAILURE-TIME.txt          # True once a failure was captured
Get-Content C:\ms\AutoStopTrace.log -Tail 20
```

Collect: after `FAILURE-TIME.txt` exists, take `C:\ms\authlogs-<stamp>.zip`,
`C:\ms\FAILURE-TIME.txt` and `C:\ms\AutoStopTrace.log`, plus a short note on
whether a lock-screen error was visible.

Uninstall (the installer prints the exact command for your `AuthPath` and `TaskName`):

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\ms\Uninstall-AutoStopTrace.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File C:\ms\Uninstall-AutoStopTrace.ps1 -StatusCode 0xC0000380 -RemoveAuthScripts
```

## Offline validation

`Test-AutoStopTrace.ps1` needs no admin rights, network or live trace. It
checks parse errors, PowerShell 7 syntax, UTF-8 BOM, em dashes and that every
function has complete comment-based help; unit-tests the status normalization,
subscription XPath, task template, AutoLogger enumeration, directory ACL
hardening and `Auth.zip` extraction (flat, single folder, extra entries ignored,
missing file, Zip-Slip); and runs the installer with `-WhatIf` and the stop
script with `-DryRun` in temporary folders.

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-AutoStopTrace.ps1
```

It prints `PASS: <N> assertions verified.` and exits 0. It also validates the HFB XPath syntax against the local `Microsoft-Windows-HelloForBusiness/Operational` channel via `Get-WinEvent` (and against `-SampleHfbEvtxPath` when supplied).

## Limits

- The trace is only as good as the buffer: if a failure is logged long after
  its cause, the circular buffers may already have wrapped past it.
- Only the first matching event stops the trace; the task disables itself.
  Re-run the installer with `-Force` to arm it again.
- `-Force` renames an existing `authlogs` folder to
  `authlogs-previous-<stamp>` before restarting; delete or move those folders
  yourself when they are no longer needed.
- Download relies on the Microsoft `aka.ms/authscripts` redirect and any
  corporate proxy; if a proxy returns an HTML page the ZIP header check fails
  and you should use `-AuthZipPath`.
- The wrapper does not change the contents of `Auth.zip`; the trace sources,
  providers and Auth script behaviour belong to Microsoft.
