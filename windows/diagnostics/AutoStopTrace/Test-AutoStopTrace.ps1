<#
.SYNOPSIS
    Offline validation suite for the AutoStopTrace toolkit.

.DESCRIPTION
    Runs without administrator rights, network access or a live trace:

      * Parses all four .ps1 files (0 parse errors, 0 PowerShell 7+ operators or parameters).
      * Verifies UTF-8 BOM on every .ps1 and .xml file and that no em dash exists in any file.
      * Asserts that every function in all four .ps1 files has complete comment-based help
        (.SYNOPSIS, .DESCRIPTION, .OUTPUTS and a .PARAMETER entry for every declared parameter).
      * Extracts helper functions with FunctionDefinitionAst and tests Format-NormalizedHexStatus,
        New-AutoStopSubscriptionXml (including the task template and optional Get-WinEvent XPath
        validation when a sample Hfb_Oper.evtx exists locally), Expand-AuthScriptsArchive (flat and
        single-folder archives, extra entries not extracted, missing file and Zip-Slip archives), the
        AutoLogger enumeration and the safe status normalization.
      * Runs Install-AutoStopTrace.ps1 -WhatIf end to end (including -SkipWhfb, -SkipLogonType2,
        -SkipHfb7001 and the -EtwSizeMB 256-8192 range) with -AuthZipPath and -DownloadAuthScripts
        against a non-existent folder, Uninstall-AutoStopTrace.ps1 -WhatIf (including the
        -SkipStopTrace with -RemoveAuthScripts rejection), and Stop-OnFailure.ps1 -DryRun for Security
        4625, HFB 7001, a custom status, unresolved placeholders, the isolated AutoStopTrace.dryrun.flag
        and repeat trigger idempotency.

    All temporary folders are removed in a finally block.

.PARAMETER SampleHfbEvtxPath
    Optional path to an exported Hfb_Oper.evtx file for additional Get-WinEvent XPath verification.

.INPUTS
    None. You cannot pipe objects to Test-AutoStopTrace.ps1.

.OUTPUTS
    None. Prints 'PASS: <N> assertions verified.' and exits 0, or throws on the first failure.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Test-AutoStopTrace.ps1

.NOTES
    Windows PowerShell 5.1. Child processes use powershell.exe (pwsh.exe when run from PowerShell 7).

.LINK
    README.md
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter()]
    [string]$SampleHfbEvtxPath = ''
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$testPowerShell = Join-Path $PSHOME 'powershell.exe'
if ($PSVersionTable.PSEdition -eq 'Core') { $testPowerShell = Join-Path $PSHOME 'pwsh.exe' }

$installScript   = Join-Path $PSScriptRoot 'Install-AutoStopTrace.ps1'
$stopScript      = Join-Path $PSScriptRoot 'Stop-OnFailure.ps1'
$uninstallScript = Join-Path $PSScriptRoot 'Uninstall-AutoStopTrace.ps1'
$testScript      = Join-Path $PSScriptRoot 'Test-AutoStopTrace.ps1'
$templateXml     = Join-Path $PSScriptRoot 'AutoStopTrace-TaskTemplate.xml'
$readmeFile      = Join-Path $PSScriptRoot 'README.md'
# Optional external EVTX fixture is supplied via -SampleHfbEvtxPath
$emDash          = [string][char]0x2014

$script:assertions = 0

#region Helpers

function Assert-AutoStopTest {
    <#
    .SYNOPSIS
        Counts an assertion and throws when the condition is false.
    .DESCRIPTION
        Increments the script-scope assertion counter on success; the first failure aborts the suite.
    .PARAMETER Condition
        Result of the check.
    .PARAMETER Name
        Description of the expected behavior.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [bool]$Condition,
        [Parameter(Mandatory = $true)] [string]$Name
    )
    if (-not $Condition) { throw "FAIL: $Name" }
    $script:assertions++
}

function Get-ScriptFunctionText {
    <#
    .SYNOPSIS
        Returns the source text of selected top-level functions from a script via FunctionDefinitionAst (no script side effects).
    .DESCRIPTION
        Parses the file without executing it so the functions can be dot-sourced into the test session.
    .PARAMETER Path
        Script file.
    .PARAMETER Name
        Function names to return; returns all top-level functions when omitted.
    .OUTPUTS
        System.String[]
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$Path,
        [Parameter()] [string[]]$Name = @()
    )
    $tokens = $null
    $errors = $null
    $parsed = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw ($errors | Out-String) }
    $definitions = @($parsed.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false))
    foreach ($definition in $definitions) {
        if ($Name.Count -eq 0 -or $Name -contains $definition.Name) {
            $definition.Extent.Text
        }
    }
}

function Test-ScriptFailure {
    <#
    .SYNOPSIS
        Runs a script block and returns the error message it throws, or $null when it succeeds.
    .DESCRIPTION
        Output of the script block is discarded; only a thrown error is reported.
    .PARAMETER ScriptBlock
        Code to run.
    .OUTPUTS
        System.String. The exception message, or $null when the script block did not throw.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)] [scriptblock]$ScriptBlock)
    try { & $ScriptBlock | Out-Null } catch { return [string]$_.Exception.Message }
    return $null
}

function New-TestZip {
    <#
    .SYNOPSIS
        Creates a ZIP archive that contains one small text file per entry name.
    .DESCRIPTION
        Entry names are stored exactly as given, so backslashes and .. segments survive for Zip-Slip
        fixtures.
    .PARAMETER Path
        Archive path.
    .PARAMETER EntryName
        Entry names exactly as stored.
    .OUTPUTS
        None.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$Path,
        [Parameter(Mandatory = $true)] [string[]]$EntryName
    )
    Add-Type -AssemblyName System.IO.Compression
    $fileStream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create)
    $zip = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($entryText in $EntryName) {
            $zipEntry = $zip.CreateEntry($entryText)
            $writer = New-Object System.IO.StreamWriter($zipEntry.Open())
            try { $writer.Write('# fixture ' + $entryText) } finally { $writer.Dispose() }
        }
    }
    finally {
        $zip.Dispose()
        $fileStream.Dispose()
    }
}

function New-DryRunFolder {
    <#
    .SYNOPSIS
        Creates an AuthPath fixture folder that contains a placeholder stop-auth.ps1.
    .DESCRIPTION
        The placeholder lets Stop-OnFailure.ps1 -DryRun find stop-auth.ps1 without running anything.
    .PARAMETER Root
        Parent folder of the fixture.
    .PARAMETER Name
        Fixture folder name.
    .OUTPUTS
        System.String. Full path of the created folder.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory = $true)] [string]$Root,
        [Parameter(Mandatory = $true)] [string]$Name
    )
    $folder = Join-Path $Root $Name
    [void][System.IO.Directory]::CreateDirectory($folder)
    [System.IO.File]::WriteAllText((Join-Path $folder 'stop-auth.ps1'), "# fixture`r`n")
    return $folder
}

function Invoke-ChildScript {
    <#
    .SYNOPSIS
        Runs a script in a fresh PowerShell process and returns its exit code and combined output.
    .DESCRIPTION
        Uses -NoProfile -NonInteractive -ExecutionPolicy Bypass -File so the script is tested exactly as
        it is launched by an administrator or by Task Scheduler (including switch parsing).
    .PARAMETER ScriptPath
        Script to run with -File.
    .PARAMETER Argument
        Pre-quoted arguments appended to the command line.
    .OUTPUTS
        System.Management.Automation.PSCustomObject with ExitCode and Output.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$ScriptPath,
        [Parameter()] [string[]]$Argument = @()
    )
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName               = $testPowerShell
    $psi.Arguments              = ('-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" {1}' -f $ScriptPath, ($Argument -join ' '))
    $psi.UseShellExecute        = $false
    $psi.CreateNoWindow         = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError  = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $stdout = $proc.StandardOutput.ReadToEndAsync()
    $stderr = $proc.StandardError.ReadToEndAsync()
    $proc.WaitForExit()
    return [pscustomobject]@{ ExitCode = $proc.ExitCode; Output = ($stdout.Result + "`r`n" + $stderr.Result) }
}

function ConvertTo-QuotedArgument {
    <#
    .SYNOPSIS
        Wraps a value in double quotes for a child process command line.
    .DESCRIPTION
        Does not escape embedded quotes; the test fixtures never contain any.
    .PARAMETER Value
        Value to quote.
    .OUTPUTS
        System.String
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)] [AllowEmptyString()] [string]$Value)
    return ('"' + $Value + '"')
}

#endregion Helpers

$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('AutoStopTraceTest_' + [guid]::NewGuid().ToString('N'))
[void][System.IO.Directory]::CreateDirectory($testRoot)

try {
    # --- Parse, BOM and character checks ---------------------------------------------------------
    $ps1Files = @($installScript, $stopScript, $uninstallScript, $testScript)
    foreach ($file in $ps1Files) {
        $name = [System.IO.Path]::GetFileName($file)
        Assert-AutoStopTest (Test-Path -LiteralPath $file -PathType Leaf) "$name exists"
        $tokens = $null
        $errors = $null
        $parsed = [System.Management.Automation.Language.Parser]::ParseFile($file, [ref]$tokens, [ref]$errors)
        Assert-AutoStopTest ($errors.Count -eq 0) "$name has 0 parse errors"
        $helpContent = $parsed.GetHelpContent()
        Assert-AutoStopTest ($null -ne $helpContent -and -not [string]::IsNullOrWhiteSpace($helpContent.Synopsis)) "$name comment-based help parses cleanly"

        $badTokens = @($tokens | Where-Object { @('??', '?.', '&&', '||', '??=', '?[') -contains $_.Text })
        Assert-AutoStopTest ($badTokens.Count -eq 0) "$name has no PowerShell 7 operator tokens"

        $psSevenNodes = @($parsed.FindAll({
                    param($node)
                    @('TernaryExpressionAst', 'PipelineChainAst', 'NullConditionalMemberAccessAst', 'NullConditionalIndexExpressionAst') -contains $node.GetType().Name
                }, $true))
        Assert-AutoStopTest ($psSevenNodes.Count -eq 0) "$name has no ternary, pipeline chain or null-conditional AST nodes"

        $psSevenParams = @($parsed.FindAll({
                    param($node)
                    if ($node -isnot [System.Management.Automation.Language.CommandAst]) { return $false }
                    $cmdName = $node.GetCommandName()
                    if ($null -eq $cmdName) { return $false }
                    foreach ($element in $node.CommandElements) {
                        if ($element -is [System.Management.Automation.Language.CommandParameterAst]) {
                            if (@('ForEach-Object', 'foreach', '%') -contains $cmdName -and $element.ParameterName -eq 'Parallel') { return $true }
                            if (@('Where-Object', 'where', '?') -contains $cmdName -and $element.ParameterName -eq 'Not') { return $true }
                        }
                    }
                    return $false
                }, $true))
        Assert-AutoStopTest ($psSevenParams.Count -eq 0) "$name has no ForEach-Object -Parallel or Where-Object -Not"

        # Every function (including nested ones) needs complete comment-based help
        $functionAsts = @($parsed.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))
        Assert-AutoStopTest ($functionAsts.Count -gt 0) "$name defines functions"
        foreach ($functionAst in $functionAsts) {
            $fnName = '{0}:{1}' -f $name, $functionAst.Name
            $fnHelp = $functionAst.GetHelpContent()
            Assert-AutoStopTest ($null -ne $fnHelp) "$fnName has comment-based help"
            Assert-AutoStopTest (-not [string]::IsNullOrWhiteSpace($fnHelp.Synopsis)) "$fnName help has .SYNOPSIS"
            Assert-AutoStopTest (-not [string]::IsNullOrWhiteSpace($fnHelp.Description)) "$fnName help has .DESCRIPTION"
            Assert-AutoStopTest (-not [string]::IsNullOrWhiteSpace($fnHelp.Outputs)) "$fnName help has .OUTPUTS"
            $declaredParams = @()
            if ($null -ne $functionAst.Parameters) { $declaredParams = @($functionAst.Parameters) }
            elseif ($null -ne $functionAst.Body.ParamBlock) { $declaredParams = @($functionAst.Body.ParamBlock.Parameters) }
            foreach ($declaredParam in $declaredParams) {
                $paramName = $declaredParam.Name.VariablePath.UserPath
                Assert-AutoStopTest ($fnHelp.Parameters.ContainsKey($paramName.ToUpperInvariant())) "$fnName documents .PARAMETER $paramName"
            }
        }
    }

    $allToolkitFiles = @(Get-ChildItem -LiteralPath $PSScriptRoot -File -Force)
    Assert-AutoStopTest ($allToolkitFiles.Count -ge 6) 'Toolkit folder contains at least the 6 expected files'
    foreach ($item in $allToolkitFiles) {
        $bytes = [System.IO.File]::ReadAllBytes($item.FullName)
        if (@('.ps1', '.xml') -contains $item.Extension.ToLowerInvariant()) {
            $hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
            Assert-AutoStopTest $hasBom ("{0} starts with UTF-8 BOM" -f $item.Name)
        }
        $text = [System.Text.Encoding]::UTF8.GetString($bytes)
        Assert-AutoStopTest (-not $text.Contains($emDash)) ("{0} contains no em dash" -f $item.Name)
    }

    # --- Format-NormalizedHexStatus --------------------------------------------------------------
    foreach ($functionText in (Get-ScriptFunctionText -Path $installScript)) { . ([scriptblock]::Create($functionText)) }
    Assert-AutoStopTest ((Format-NormalizedHexStatus '0xC00000BB') -ceq '0xc00000bb') 'Uppercase 0x status is lowercased'
    Assert-AutoStopTest ((Format-NormalizedHexStatus 'C0000380') -ceq '0xc0000380') 'Missing 0x prefix is added'
    Assert-AutoStopTest ((Format-NormalizedHexStatus ' c000040c ') -ceq '0xc000040c') 'Whitespace is trimmed'
    Assert-AutoStopTest ($null -ne (Test-ScriptFailure { Format-NormalizedHexStatus '0x123' })) 'Short status 0x123 throws'
    Assert-AutoStopTest ($null -ne (Test-ScriptFailure { Format-NormalizedHexStatus 'nothex' })) 'Non-hex status throws'
    Assert-AutoStopTest ($null -ne (Test-ScriptFailure { Format-NormalizedHexStatus '0xc00000bbzz' })) 'Trailing characters throw'

    # --- New-AutoStopSubscriptionXml -------------------------------------------------------------
    $default = New-AutoStopSubscriptionXml -NormalizedStatus '0xc00000bb' -IncludeLogonType2 $true -IncludeHfb7001 $true
    $queryXml = [xml]$default.SubscriptionXml
    Assert-AutoStopTest (@($queryXml.QueryList.Query).Count -eq 2) 'Default subscription has Security and HFB queries'
    Assert-AutoStopTest ($default.SecurityXPath.Contains("Data[@Name='Status']='0xc00000bb'") -and $default.SecurityXPath.Contains("Data[@Name='SubStatus']='0xc00000bb'")) 'Security XPath matches Status and SubStatus in lowercase hex'
    Assert-AutoStopTest ($default.SecurityXPath.Contains("Data[@Name='LogonType']='7'") -and $default.SecurityXPath.Contains("Data[@Name='LogonType']='2'")) 'Default Security XPath includes LogonType 7 and 2'
    Assert-AutoStopTest ($default.HfbXPath.Contains("Data[@Name='AuthenticationErrorStatus']='0xc00000bb'") -and $default.HfbXPath.Contains("Data[@Name='AuthenticationErrorSubStatus']='0xc00000bb'")) 'HFB XPath matches AuthenticationErrorStatus and SubStatus'
    Assert-AutoStopTest ($default.SubscriptionXml.Contains('Path="Microsoft-Windows-HelloForBusiness/Operational"')) 'HFB query targets the HelloForBusiness Operational channel'

    $noType2 = New-AutoStopSubscriptionXml -NormalizedStatus '0xc00000bb' -IncludeLogonType2 $false -IncludeHfb7001 $true
    Assert-AutoStopTest ($noType2.SecurityXPath.Contains("Data[@Name='LogonType']='7'") -and -not $noType2.SecurityXPath.Contains("Data[@Name='LogonType']='2'")) 'IncludeLogonType2 false keeps only LogonType 7'

    $noHfb = New-AutoStopSubscriptionXml -NormalizedStatus '0xc00000bb' -IncludeLogonType2 $true -IncludeHfb7001 $false
    $noHfbDoc = [xml]$noHfb.SubscriptionXml
    Assert-AutoStopTest (@($noHfbDoc.QueryList.Query).Count -eq 1 -and $noHfb.SubscriptionXml -cnotlike '*HelloForBusiness*') 'IncludeHfb7001 false omits the HFB query'

    $custom = New-AutoStopSubscriptionXml -NormalizedStatus '0xc0000380' -IncludeLogonType2 $true -IncludeHfb7001 $true
    Assert-AutoStopTest ($custom.SubscriptionXml -clike '*0xc0000380*' -and $custom.SubscriptionXml -cnotlike '*0xc00000bb*') 'Custom status replaces the default everywhere'
    Assert-AutoStopTest ($null -ne (Test-ScriptFailure { New-AutoStopSubscriptionXml -NormalizedStatus '0xC00000BB' })) 'Uppercase status is rejected by the XML builder'
    Assert-AutoStopTest ($null -ne (Test-ScriptFailure { New-AutoStopSubscriptionXml -NormalizedStatus "0xc00000bb'] or 1=1 or ['" })) 'XPath injection attempt is rejected'

    # Task template must stay consistent with the builder defaults
    $templateDoc = New-Object System.Xml.XmlDocument
    $templateDoc.Load($templateXml)
    $nsMgr = New-Object System.Xml.XmlNamespaceManager($templateDoc.NameTable)
    $nsMgr.AddNamespace('t', 'http://schemas.microsoft.com/windows/2004/02/mit/task')
    $templateSubscription = $templateDoc.SelectSingleNode('//t:Triggers/t:EventTrigger/t:Subscription', $nsMgr).InnerText
    Assert-AutoStopTest ($templateSubscription -ceq $default.SubscriptionXml) 'Task template subscription equals New-AutoStopSubscriptionXml defaults'
    $templateArgs = $templateDoc.SelectSingleNode('//t:Actions/t:Exec/t:Arguments', $nsMgr).InnerText
    Assert-AutoStopTest ($templateArgs -clike '*-StatusCode "0xc00000bb"*') 'Task template passes -StatusCode'
    foreach ($placeholder in @('EventRecordID', 'EventTimeUTC', 'LogonType', 'EventChannel', 'EventId')) {
        Assert-AutoStopTest ($templateArgs -clike ('*$(' + $placeholder + ')*')) "Task template passes `$($placeholder)"
        Assert-AutoStopTest ($null -ne $templateDoc.SelectSingleNode("//t:ValueQueries/t:Value[@name='$placeholder']", $nsMgr)) "Task template defines value query $placeholder"
    }
    Assert-AutoStopTest ($templateDoc.DocumentElement.GetAttribute('version') -eq '1.2') 'Task template is Task Scheduler schema 1.2'

    $hfbChannelExists = $null -ne (Get-WinEvent -ListLog 'Microsoft-Windows-HelloForBusiness/Operational' -ErrorAction SilentlyContinue)
    if ($hfbChannelExists) {
        $xpathFailure = $null
        try {
            [void](Get-WinEvent -LogName 'Microsoft-Windows-HelloForBusiness/Operational' -FilterXPath $default.HfbXPath -MaxEvents 1 -ErrorAction Stop)
        }
        catch {
            if ($_.FullyQualifiedErrorId -notlike '*NoMatchingEventsFound*' -and $_.Exception.Message -notlike '*No events were found*') {
                $xpathFailure = $_.Exception.Message
            }
        }
        Assert-AutoStopTest ($null -eq $xpathFailure) 'HFB XPath is accepted by Windows EvtQuery on Microsoft-Windows-HelloForBusiness/Operational'
    }
    if (-not [string]::IsNullOrWhiteSpace($SampleHfbEvtxPath) -and (Test-Path -LiteralPath $SampleHfbEvtxPath -PathType Leaf)) {
        $evtxFailure = $null
        try {
            [void](Get-WinEvent -Path $SampleHfbEvtxPath -FilterXPath $default.HfbXPath -MaxEvents 1 -ErrorAction Stop)
        }
        catch {
            if ($_.FullyQualifiedErrorId -notlike '*NoMatchingEventsFound*' -and $_.Exception.Message -notlike '*No events were found*') {
                $evtxFailure = $_.Exception.Message
            }
        }
        Assert-AutoStopTest ($null -eq $evtxFailure) 'HFB XPath is accepted by Get-WinEvent against -SampleHfbEvtxPath'
    }

    # --- Expand-AuthScriptsArchive ---------------------------------------------------------------
    $requiredFiles = @('start-auth.ps1', 'stop-auth.ps1', 'TSS_AUT.psm1')

    $flatZip  = Join-Path $testRoot 'flat.zip'
    $flatDest = Join-Path $testRoot 'flat-dest'
    New-TestZip -Path $flatZip -EntryName ($requiredFiles + @('authlogs/started.txt', 'extra/readme.txt', 'Other.ps1'))
    $flatResult = Expand-AuthScriptsArchive -ZipPath $flatZip -DestinationPath $flatDest
    Assert-AutoStopTest ((Test-AuthScriptsPresent -DirectoryPath $flatDest) -and $flatResult.ExtractedFiles.Count -eq 3) 'Flat archive extracts the 3 required files'
    Assert-AutoStopTest (@(Get-ChildItem -LiteralPath $flatDest -Recurse -Force).Count -eq 3) 'Flat archive extra entries (authlogs, folders, other files) are not extracted'

    $nestedZip  = Join-Path $testRoot 'nested.zip'
    $nestedDest = Join-Path $testRoot 'nested-dest'
    New-TestZip -Path $nestedZip -EntryName @('Auth/start-auth.ps1', 'Auth/stop-auth.ps1', 'Auth/TSS_AUT.psm1', 'Auth/sub/readme.txt', 'Auth/Other.ps1')
    $nestedResult = Expand-AuthScriptsArchive -ZipPath $nestedZip -DestinationPath $nestedDest
    Assert-AutoStopTest ((Test-AuthScriptsPresent -DirectoryPath $nestedDest) -and $nestedResult.ExtractedFiles.Count -eq 3 -and -not (Test-Path -LiteralPath (Join-Path $nestedDest 'Auth'))) 'Single top-level folder archive extracts the 3 required files flattened'
    Assert-AutoStopTest (@(Get-ChildItem -LiteralPath $nestedDest -Recurse -Force).Count -eq 3) 'Single-folder archive extra entries are not extracted'

    $missingZip  = Join-Path $testRoot 'missing.zip'
    $missingDest = Join-Path $testRoot 'missing-dest'
    New-TestZip -Path $missingZip -EntryName @('start-auth.ps1', 'stop-auth.ps1')
    $missingError = Test-ScriptFailure { Expand-AuthScriptsArchive -ZipPath $missingZip -DestinationPath $missingDest }
    Assert-AutoStopTest ($null -ne $missingError -and $missingError -like '*TSS_AUT.psm1*') 'Archive without TSS_AUT.psm1 throws naming the missing file'
    Assert-AutoStopTest (-not (Test-Path -LiteralPath $missingDest)) 'Missing required file leaves no partial state'

    $dupZip  = Join-Path $testRoot 'dup.zip'
    $dupDest = Join-Path $testRoot 'dup-dest'
    New-TestZip -Path $dupZip -EntryName ($requiredFiles + @('Auth/start-auth.ps1'))
    $dupResult = Expand-AuthScriptsArchive -ZipPath $dupZip -DestinationPath $dupDest
    Assert-AutoStopTest ($dupResult.ExtractedFiles.Count -eq 3 -and @(Get-ChildItem -LiteralPath $dupDest -Recurse -Force).Count -eq 3) 'Root scripts win over a nested copy and the nested copy is not extracted'
    $dup2Zip  = Join-Path $testRoot 'dup2.zip'
    $dup2Dest = Join-Path $testRoot 'dup2-dest'
    New-TestZip -Path $dup2Zip -EntryName ($requiredFiles + @('START-AUTH.PS1'))
    $dup2Error = Test-ScriptFailure { Expand-AuthScriptsArchive -ZipPath $dup2Zip -DestinationPath $dup2Dest }
    Assert-AutoStopTest ($null -ne $dup2Error -and $dup2Error -like '*start-auth.ps1*exactly once*' -and -not (Test-Path -LiteralPath $dup2Dest)) 'Duplicated required file throws and extracts nothing'

    $slipZip  = Join-Path $testRoot 'slip.zip'
    $slipDest = Join-Path $testRoot 'slip-dest'
    New-TestZip -Path $slipZip -EntryName ($requiredFiles + @('..\evil.ps1'))
    $slipError = Test-ScriptFailure { Expand-AuthScriptsArchive -ZipPath $slipZip -DestinationPath $slipDest }
    Assert-AutoStopTest ($null -ne $slipError -and $slipError -like '*traversal*') 'Zip-Slip entry throws a path traversal error'
    Assert-AutoStopTest (-not (Test-Path -LiteralPath (Join-Path $testRoot 'evil.ps1')) -and -not (Test-Path -LiteralPath $slipDest)) 'Zip-Slip entry writes nothing outside or inside the destination'
    $rootedZip = Join-Path $testRoot 'rooted.zip'
    New-TestZip -Path $rootedZip -EntryName ($requiredFiles + @('C:/evil.ps1'))
    $rootedError = Test-ScriptFailure { Expand-AuthScriptsArchive -ZipPath $rootedZip -DestinationPath (Join-Path $testRoot 'rooted-dest') }
    Assert-AutoStopTest ($null -ne $rootedError -and $rootedError -like '*traversal*') 'Rooted archive entry throws a path traversal error'

    $emptyDir = Join-Path $testRoot 'empty-scripts'
    [void][System.IO.Directory]::CreateDirectory($emptyDir)
    foreach ($requiredName in $requiredFiles) { [System.IO.File]::WriteAllText((Join-Path $emptyDir $requiredName), '') }
    Assert-AutoStopTest (-not (Test-AuthScriptsPresent -DirectoryPath $emptyDir)) 'Zero-byte Auth scripts are not treated as present'
    Assert-AutoStopTest (-not (Test-AuthScriptsPresent -DirectoryPath (Join-Path $testRoot 'does-not-exist'))) 'Missing directory is not treated as provisioned'

    # --- Stop-OnFailure and Uninstall helper functions --------------------------------------------
    foreach ($functionText in (Get-ScriptFunctionText -Path $stopScript -Name @('Get-SafeNormalizedStatus'))) { . ([scriptblock]::Create($functionText)) }
    $safeOk = Get-SafeNormalizedStatus -StatusCode 'C0000380'
    Assert-AutoStopTest ($safeOk.Value -ceq '0xc0000380' -and -not $safeOk.IsFallback) 'Stop-OnFailure normalizes a valid status'
    $safePlaceholder = Get-SafeNormalizedStatus -StatusCode '$(StatusCode)'
    Assert-AutoStopTest ($safePlaceholder.Value -ceq '0xc00000bb' -and $safePlaceholder.IsFallback) 'Stop-OnFailure falls back for placeholder status'
    $safeEmpty = Get-SafeNormalizedStatus -StatusCode ''
    Assert-AutoStopTest ($safeEmpty.Value -ceq '0xc00000bb' -and $safeEmpty.IsFallback) 'Stop-OnFailure falls back for empty status'

    foreach ($functionText in (Get-ScriptFunctionText -Path $uninstallScript -Name @('Get-AuthSessionName'))) { . ([scriptblock]::Create($functionText)) }
    $sessionNames = @(Get-AuthSessionName -Line @('Data Collector Set   Type   Status', 'auth_NGC   Trace   Running', '  auth_Kerberos  Trace  Running', 'other_trace Trace Running'))
    Assert-AutoStopTest ($sessionNames.Count -eq 2 -and $sessionNames[0] -ceq 'auth_NGC' -and $sessionNames[1] -ceq 'auth_Kerberos') 'Uninstall session parser returns only auth_* collectors'

    foreach ($functionText in (Get-ScriptFunctionText -Path $uninstallScript -Name @('Get-AuthAutoLoggerKey'))) { . ([scriptblock]::Create($functionText)) }
    $fakeAutoLoggerRoot = 'HKCU:\Software\AutoStopTraceTest_' + [guid]::NewGuid().ToString('N')
    [void](New-Item -Path $fakeAutoLoggerRoot -Force)
    try {
        foreach ($keyName in @('auth_NGC', 'auth_Kerberos', 'auth-bad', 'other_trace')) { [void](New-Item -Path (Join-Path $fakeAutoLoggerRoot $keyName) -Force) }
        $autoLoggerNames = @(Get-AuthAutoLoggerKey -RegistryPath $fakeAutoLoggerRoot | ForEach-Object { $_.PSChildName } | Sort-Object)
        Assert-AutoStopTest ($autoLoggerNames.Count -eq 2 -and $autoLoggerNames[0] -ceq 'auth_Kerberos' -and $autoLoggerNames[1] -ceq 'auth_NGC') 'AutoLogger enumeration returns only auth_* registry keys'
        Assert-AutoStopTest (@(Get-AuthAutoLoggerKey -RegistryPath ($fakeAutoLoggerRoot + '_missing')).Count -eq 0) 'AutoLogger enumeration returns nothing for a missing key'
    }
    finally {
        Remove-Item -LiteralPath $fakeAutoLoggerRoot -Recurse -Force -ErrorAction SilentlyContinue
    }

    # --- Install -WhatIf end to end --------------------------------------------------------------
    $whatIfZip  = Join-Path $testRoot 'whatif-auth.zip'
    $whatIfDest = Join-Path $testRoot 'whatif-ms-zip'
    New-TestZip -Path $whatIfZip -EntryName $requiredFiles
    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Install -AuthZipPath -WhatIf exits 0 on a non-existent AuthPath (output: {0})" -f $run.Output.Trim())
    Assert-AutoStopTest (-not (Test-Path -LiteralPath $whatIfDest)) 'Install -AuthZipPath -WhatIf creates nothing'
    Assert-AutoStopTest ($run.Output -like '*What if*' -and $run.Output -like '*AuthTrace-AutoStop-0xC00000BB*') 'Install -WhatIf previews steps and the default task name'

    $whatIfDest2 = Join-Path $testRoot 'whatif-ms-download'
    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-DownloadAuthScripts', '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest2), '-StatusCode', '0xC0000380', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Install -DownloadAuthScripts -WhatIf exits 0 on a non-existent AuthPath (output: {0})" -f $run.Output.Trim())
    Assert-AutoStopTest (-not (Test-Path -LiteralPath $whatIfDest2)) 'Install -DownloadAuthScripts -WhatIf downloads and creates nothing'
    Assert-AutoStopTest ($run.Output -like '*AuthTrace-AutoStop-0xC0000380*' -and $run.Output -like '*0xc0000380*') 'Install derives the task name from a custom status code'

    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-DownloadAuthScripts', '-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -ne 0 -and $run.Output -like '*mutually exclusive*') 'Install rejects -DownloadAuthScripts together with -AuthZipPath'

    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -ne 0 -and $run.Output -like '*-DownloadAuthScripts*' -and $run.Output -like '*-AuthZipPath*') 'Install without Auth scripts explains -DownloadAuthScripts and -AuthZipPath'

    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthPath', 'C:/', '-DownloadAuthScripts', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -ne 0 -and $run.Output -like '*drive root*') 'Install rejects a drive root as AuthPath'

    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-DownloadAuthScripts', '-StatusCode', '0x123', '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -ne 0 -and $run.Output -like '*Invalid -StatusCode*') 'Install rejects an invalid status code'

    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0 -and $run.Output -match 'IncludeWhfb\s+:\s+True' -and $run.Output -like "*LogonType']='2'*" -and $run.Output -like '*HFB Filter*' -and $run.Output -like '*HFB 7001 trigger   : True*') 'Install defaults include whfb, LogonType 2 and HFB 7001'
    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-SkipWhfb', '-SkipLogonType2', '-SkipHfb7001', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0 -and $run.Output -match 'IncludeWhfb\s+:\s+False') ("Install -SkipWhfb turns whfb off (output: {0})" -f $run.Output.Trim())
    Assert-AutoStopTest ($run.Output -notlike "*LogonType']='2'*" -and $run.Output -like "*LogonType']='7'*") 'Install -SkipLogonType2 keeps only LogonType 7'
    Assert-AutoStopTest ($run.Output -notlike '*HFB Filter*' -and $run.Output -like '*HFB 7001 trigger   : False*') 'Install -SkipHfb7001 omits the HFB trigger'
    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-IncludeWhfb:$false', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -ne 0) 'Install no longer accepts the removed -IncludeWhfb switch'

    foreach ($etwSize in @(256, 8192)) {
        $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-EtwSizeMB', $etwSize, '-WhatIf')
        Assert-AutoStopTest ($run.ExitCode -eq 0) "Install accepts -EtwSizeMB $etwSize"
    }
    foreach ($etwSize in @(255, 8193, 16384)) {
        $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-EtwSizeMB', $etwSize, '-WhatIf')
        Assert-AutoStopTest ($run.ExitCode -ne 0) "Install rejects -EtwSizeMB $etwSize (valid range 256-8192)"
    }

    $run = Invoke-ChildScript -ScriptPath $installScript -Argument @('-AuthZipPath', (ConvertTo-QuotedArgument $whatIfZip), '-AuthPath', (ConvertTo-QuotedArgument $whatIfDest), '-TaskName', 'Custom-Task', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0 -and $run.Output -like '*Uninstall-AutoStopTrace.ps1" -AuthPath "*" -TaskName "Custom-Task"*') 'Install prints an uninstall command with -AuthPath and -TaskName'

    # --- Uninstall -WhatIf -----------------------------------------------------------------------
    $uninstallDir = Join-Path $testRoot 'uninstall'
    [void][System.IO.Directory]::CreateDirectory((Join-Path $uninstallDir 'authlogs'))
    foreach ($uninstallFile in ($requiredFiles + @('Auth.zip', 'AutoStopTrace.log', 'FAILURE-TIME.txt'))) {
        [System.IO.File]::WriteAllText((Join-Path $uninstallDir $uninstallFile), 'fixture')
    }
    $run = Invoke-ChildScript -ScriptPath $uninstallScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $uninstallDir), '-StatusCode', '0xC0000380', '-RemoveAuthScripts', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Uninstall -RemoveAuthScripts -WhatIf exits 0 (output: {0})" -f $run.Output.Trim())
    Assert-AutoStopTest ($run.Output -like '*AuthTrace-AutoStop-0xC0000380*') 'Uninstall derives the task name from -StatusCode'
    Assert-AutoStopTest ((Test-Path -LiteralPath (Join-Path $uninstallDir 'start-auth.ps1')) -and (Test-Path -LiteralPath (Join-Path $uninstallDir 'Auth.zip'))) 'Uninstall -WhatIf leaves every file in place'
    $run = Invoke-ChildScript -ScriptPath $uninstallScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $uninstallDir), '-SkipStopTrace', '-RemoveAuthScripts', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -ne 0 -and $run.Output -like '*Cannot combine -SkipStopTrace with -RemoveAuthScripts*') 'Uninstall rejects -SkipStopTrace together with -RemoveAuthScripts'
    $run = Invoke-ChildScript -ScriptPath $uninstallScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $uninstallDir), '-SkipStopTrace', '-WhatIf')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Uninstall -SkipStopTrace -WhatIf exits 0 (output: {0})" -f $run.Output.Trim())

    # --- Protect-AuthDirectoryAcl ----------------------------------------------------------------
    $aclDir = Join-Path $testRoot 'acl-target'
    [void][System.IO.Directory]::CreateDirectory($aclDir)
    try {
        Protect-AuthDirectoryAcl -DirectoryPath $aclDir
        $aclResult = Get-Acl -LiteralPath $aclDir
        $aclSids   = @($aclResult.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier]) | ForEach-Object { $_.IdentityReference.Value } | Sort-Object -Unique)
        Assert-AutoStopTest ($aclResult.AreAccessRulesProtected -and $aclSids.Count -eq 2 -and $aclSids -contains 'S-1-5-18' -and $aclSids -contains 'S-1-5-32-544') 'Protect-AuthDirectoryAcl leaves only SYSTEM and Administrators with inheritance disabled'
    }
    finally {
        # Give the current user access back (owners may always rewrite the DACL) so cleanup can delete the folder
        try {
            $aclDirInfo = New-Object System.IO.DirectoryInfo($aclDir)
            $restoreAcl = $aclDirInfo.GetAccessControl([System.Security.AccessControl.AccessControlSections]::Access)
            $restoreAcl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule([System.Security.Principal.WindowsIdentity]::GetCurrent().User, 'FullControl', 'ContainerInherit, ObjectInherit', 'None', 'Allow')))
            $aclDirInfo.SetAccessControl($restoreAcl)
        }
        catch {
            $null = $_
        }
    }

    # --- Stop-OnFailure -DryRun end to end -------------------------------------------------------
    # Security 4625
    $secDir = New-DryRunFolder -Root $testRoot -Name 'stop-security'
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $secDir), '-TaskName', 'AuthTrace-AutoStop-0xC00000BB', '-EventRecordId', '12345', '-EventTimeUtc', '2026-12-11T10:00:00.1234567Z', '-LogonType', '7', '-EventChannel', 'Security', '-EventId', '4625', '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Stop-OnFailure -DryRun Security 4625 exits 0 (output: {0})" -f $run.Output.Trim())
    Assert-AutoStopTest (Test-Path -LiteralPath (Join-Path $secDir 'AutoStopTrace.dryrun.flag') -PathType Leaf) 'DryRun writes AutoStopTrace.dryrun.flag'
    Assert-AutoStopTest (-not (Test-Path -LiteralPath (Join-Path $secDir 'AutoStopTrace.triggered.flag'))) 'DryRun does not create AutoStopTrace.triggered.flag'
    $secReport = [System.IO.File]::ReadAllText((Join-Path $secDir 'FAILURE-TIME.txt'))
    Assert-AutoStopTest ($secReport -clike '*EventChannel        : Security*' -and $secReport -clike '*EventID             : 4625*' -and $secReport -clike '*EventRecordID       : 12345*') 'Security report records channel, event id and record id'
    Assert-AutoStopTest ($secReport -clike '*FailureTimeUTC      : 2026-12-11 10:00:00.123Z*' -and $secReport -clike '*TimestampSource     : TaskValueQuery*') 'Security report uses the task value query timestamp'
    Assert-AutoStopTest ($secReport -clike '*TargetStatus        : 0xc00000bb*') 'Security report records the default target status'
    Assert-AutoStopTest (Test-Path -LiteralPath (Join-Path $secDir 'authlogs\FAILURE-TIME.txt') -PathType Leaf) 'FAILURE-TIME.txt is also written into authlogs'
    $secLog = [System.IO.File]::ReadAllText((Join-Path $secDir 'AutoStopTrace.log'))
    Assert-AutoStopTest ($secLog -clike '*epl Security*' -and $secLog -clike '*epl System*' -and $secLog -clike '*Hfb_Oper_AutoStop.evtx*') 'DryRun logs the three evtx exports'
    Assert-AutoStopTest ($secLog -clike '*Would disable scheduled task*') 'DryRun does not disable the task'
    $secZips = @(Get-ChildItem -LiteralPath $secDir -Filter 'authlogs-*.zip' -File)
    Assert-AutoStopTest ($secZips.Count -eq 1) 'DryRun creates exactly one authlogs archive'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zipRead = [System.IO.Compression.ZipFile]::OpenRead($secZips[0].FullName)
    try { $zipNames = @($zipRead.Entries | ForEach-Object { $_.FullName }) } finally { $zipRead.Dispose() }
    Assert-AutoStopTest ($zipNames -contains 'authlogs/FAILURE-TIME.txt') 'Archive contains authlogs/FAILURE-TIME.txt'

    # Repeat trigger idempotency
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $secDir), '-EventRecordId', '99999', '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0) 'Repeat trigger exits 0'
    $secLog = [System.IO.File]::ReadAllText((Join-Path $secDir 'AutoStopTrace.log'))
    Assert-AutoStopTest ($secLog -clike '*ignoring repeat trigger*') 'Repeat trigger is ignored because of the dryrun flag file'
    Assert-AutoStopTest (@(Get-ChildItem -LiteralPath $secDir -Filter 'authlogs-*.zip' -File).Count -eq 1) 'Repeat trigger does not create another archive'

    # A rehearsal must never disarm a live installation
    $liveDir = New-DryRunFolder -Root $testRoot -Name 'stop-live-flag'
    [System.IO.File]::WriteAllText((Join-Path $liveDir 'AutoStopTrace.triggered.flag'), 'live-flag-fixture')
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $liveDir), '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0 -and (Test-Path -LiteralPath (Join-Path $liveDir 'FAILURE-TIME.txt')) -and (Test-Path -LiteralPath (Join-Path $liveDir 'AutoStopTrace.dryrun.flag'))) 'DryRun still runs when a live triggered flag exists'
    Assert-AutoStopTest (([System.IO.File]::ReadAllText((Join-Path $liveDir 'AutoStopTrace.triggered.flag'))) -ceq 'live-flag-fixture') 'DryRun leaves the live triggered flag untouched'

    # HFB 7001
    $hfbDir = New-DryRunFolder -Root $testRoot -Name 'stop-hfb'
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $hfbDir), '-EventRecordId', '777', '-EventTimeUtc', '2026-12-11T11:00:00Z', '-EventChannel', 'Microsoft-Windows-HelloForBusiness/Operational', '-EventId', '7001', '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Stop-OnFailure -DryRun HFB 7001 exits 0 (output: {0})" -f $run.Output.Trim())
    $hfbReport = [System.IO.File]::ReadAllText((Join-Path $hfbDir 'FAILURE-TIME.txt'))
    Assert-AutoStopTest ($hfbReport -clike '*EventChannel        : Microsoft-Windows-HelloForBusiness/Operational*' -and $hfbReport -clike '*EventID             : 7001*') 'HFB report records channel and event id 7001'

    # Custom status
    $customDir = New-DryRunFolder -Root $testRoot -Name 'stop-custom'
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $customDir), '-StatusCode', '0xC0000380', '-TaskName', 'AuthTrace-AutoStop-0xC0000380', '-EventChannel', 'Security', '-EventId', '4625', '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Stop-OnFailure -DryRun custom status exits 0 (output: {0})" -f $run.Output.Trim())
    $customReport = [System.IO.File]::ReadAllText((Join-Path $customDir 'FAILURE-TIME.txt'))
    $customFlag   = [System.IO.File]::ReadAllText((Join-Path $customDir 'AutoStopTrace.dryrun.flag'))
    Assert-AutoStopTest ($customReport -clike '*TargetStatus        : 0xc0000380*' -and $customFlag -clike '*StatusCode=0xc0000380*') 'Custom -StatusCode is normalized and recorded'

    # Invalid status never aborts the shutdown path
    $badDir = New-DryRunFolder -Root $testRoot -Name 'stop-badstatus'
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $badDir), '-StatusCode', 'garbage', '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0 -and (Test-Path -LiteralPath (Join-Path $badDir 'FAILURE-TIME.txt'))) 'Invalid -StatusCode falls back and still completes'
    Assert-AutoStopTest (([System.IO.File]::ReadAllText((Join-Path $badDir 'AutoStopTrace.log'))) -clike '*using fallback*') 'Invalid -StatusCode fallback is logged'

    # Unresolved placeholders
    $phDir = New-DryRunFolder -Root $testRoot -Name 'stop-placeholders'
    $run = Invoke-ChildScript -ScriptPath $stopScript -Argument @('-AuthPath', (ConvertTo-QuotedArgument $phDir), '-EventRecordId', '"$(EventRecordID)"', '-EventTimeUtc', '"$(EventTimeUTC)"', '-LogonType', '"$(LogonType)"', '-EventChannel', '"$(EventChannel)"', '-EventId', '"$(EventId)"', '-DryRun')
    Assert-AutoStopTest ($run.ExitCode -eq 0) ("Stop-OnFailure -DryRun with unresolved placeholders exits 0 (output: {0})" -f $run.Output.Trim())
    $phReport = [System.IO.File]::ReadAllText((Join-Path $phDir 'FAILURE-TIME.txt'))
    Assert-AutoStopTest ($phReport -clike '*EventChannel        : N/A*' -and $phReport -clike '*EventID             : N/A*' -and $phReport -clike '*EventRecordID       : N/A*' -and $phReport -clike '*LogonType           : N/A*') 'Unresolved placeholders are reported as N/A'
    Assert-AutoStopTest ($phReport -clike '*TimestampSource     : WrapperStartClock*') 'Unresolved time placeholder falls back to the wrapper clock'

    Write-Host ("PASS: {0} assertions verified." -f $script:assertions) -ForegroundColor Green
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
exit 0
