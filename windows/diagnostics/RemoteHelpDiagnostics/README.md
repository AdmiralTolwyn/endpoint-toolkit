# Remote Help Diagnostics

`Invoke-RemoteHelpDiagnostics.ps1` explains where time goes when Microsoft Intune Remote Help is slow to connect or fails. It splits a session into stages (WebView2 start, Entra sign-in, Web PubSub / Azure Communication Services signaling, native RDP relay), then correlates live probes, the `Microsoft-Windows-RemoteHelp/Operational` event log and device posture into a single Assay-style HTML report with a session waterfall.

The script is read-only. It changes no settings, installs nothing and needs no modules. Run it in **Windows PowerShell 5.1** as the **signed-in user** whose session is affected. Proxy and PAC behavior are user-scoped, so running as SYSTEM or elevated under another account produces misleading proxy evidence.

## Modes

| Mode | Trigger | Purpose |
| --- | --- | --- |
| Live | default | Probe the current user's proxy route, TLS chains, STUN and read local event logs and posture. |
| Offline | `-OfflineLogPath` | Analyze a TSS `DND_SetupReport` .zip or folder, an Intune diagnostics folder, or a folder of `.evtx` files. |
| Compare | `-CompareFolder` | Side-by-side fleet report from `*-RemoteHelpDiag.json` files or .zip bundles, with deltas against a baseline. |

```powershell
# Live probe on the sharer (device being helped)
.\Invoke-RemoteHelpDiagnostics.ps1 -ClientRole Sharer -HtmlPath C:\Temp\RemoteHelp.html

# Known-good device and helper device, EU endpoints
.\Invoke-RemoteHelpDiagnostics.ps1 -ClientRole Baseline-Good -CloudRegion EU
.\Invoke-RemoteHelpDiagnostics.ps1 -ClientRole Helper -CloudRegion EU

# Offline analysis of a TSS bundle
.\Invoke-RemoteHelpDiagnostics.ps1 -OfflineLogPath D:\TSS_CLIENT01_Log-DND_SetupReport.zip -HtmlPath C:\Temp

# Fleet comparison
.\Invoke-RemoteHelpDiagnostics.ps1 -CompareFolder D:\Collected -BaselineDevice WKS-GOOD01

Get-Help .\Invoke-RemoteHelpDiagnostics.ps1 -Full
```

## Arguments

| Parameter | Default | Purpose |
| --- | --- | --- |
| `OutputRoot` | `%TEMP%\RemoteHelp-Diagnostics` | Parent folder for the evidence bundle and its .zip. |
| `HtmlPath` | None | Extra copy of the HTML report: a `.html` file path or a folder. The bundle always keeps its own copy. |
| `DaysBack` | 30 | Live mode: days of event history to read. |
| `ClientRole` | `Unspecified` | `Sharer`, `Helper`, `Baseline-Good` or `Unspecified`; used to pick the comparison baseline. |
| `CloudRegion` | `Global` | Live mode endpoint set: `Global`, `EU` or `GCC`. |
| `IncludeUnattendedEndpoints` | Off | Also probe AVD gateway and broker endpoints used by Remote Help Unattended (not for `GCC`). |
| `SkipNetworkTests` | Off | Skip endpoint, TLS inspection and STUN probes. Posture and event analysis still run. |
| `IncludeRawLogs` | Off | Also export raw `.evtx` and `Remote_help_*.log` files. These are not redacted. |
| `OfflineLogPath` | None | Offline mode input. |
| `CompareFolder` | None | Compare mode input. |
| `BaselineDevice` | Auto | Compare mode baseline computer name. |
| `NoOpenHtml` | Off | Do not open the report in the default browser. |

## What it checks

- **Proxy route:** WinINET and WinHTTP settings, PAC download and per-endpoint lookup time, using `GetSystemWebProxy()` as the signed-in user.
- **TLS inspection:** per-request certificate chain validation against pinned Microsoft and public roots for every Remote Help endpoint. Unpinned but trusted roots, broken chains and real interception are reported separately. HTTP 407 / 403 proxy responses are flagged.
- **Two-level relay hostname:** native RDP relay hosts such as `rdprelayv3<region>prod-0.relay.support.services.microsoft.com` are missed by single-label `*.support.services.microsoft.com` bypass rules.
- **STUN:** RFC 5389 Binding Request to UDP 3478. A blocked UDP path forces a slower TCP 443 fallback.
- **Event log timeline:** Remote Help launch, navigation, correlation vector, relay hand-off and `rdp_native_relay_connection_failed`, with benign `0x80070490` noise collapsed.
- **Sign-in and posture:** Entra PRT state, AADSTS errors such as `AADSTS50105`, WebView2 and Remote Help versions, security agents, SWG / VPN / Global Secure Access clients, and App Control / AppLocker events for Remote Help binaries.

## Output and privacy

Each run writes a bundle (JSON, CSV, HTML, log) plus a .zip under `OutputRoot`. Tokens and tickets are redacted, but the bundle still contains device names, user principal names, proxy and PAC URLs, installed software and network configuration. Review it before sharing. `-IncludeRawLogs` adds unredacted logs and can include tokens or tenant data.

The live probes send HTTPS requests to Remote Help, Entra and Azure Communication Services endpoints and one STUN packet to `worldaz.turn.teams.microsoft.com`. The STUN test shows generic reachability, not the relay allocated to a particular session.

## Limits

- The Remote Help log is a 1 MB ring buffer by default; older sessions can roll over.
- Intune **Collect diagnostics** does not include the Remote Help Operational log. Use the TSS `DND_SetupReport` bundle with `-OfflineLogPath`, or run live mode.
- A clean run does not prove the helper side is healthy; collect a `Helper` and a `Baseline-Good` capture and use Compare mode.
- Sources: [Remote Help planning](https://learn.microsoft.com/en-us/intune/remote-help/plan), [Intune network endpoints](https://learn.microsoft.com/en-us/intune/fundamentals/endpoints#remote-help), [Azure Communication Services network requirements](https://learn.microsoft.com/en-us/azure/communication-services/concepts/voice-video-calling/network-requirements).
