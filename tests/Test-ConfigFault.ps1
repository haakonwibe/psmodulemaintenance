<#
.SYNOPSIS
    Tests for a config file that cannot be read: the run must touch no module, and must
    say so where it will be heard.

.DESCRIPTION
    The first part covers Get-HealthchecksUrl -WithoutConfig, lifted out of the script.

    The second part runs the whole script, because what is being tested is what the main
    block does and does not call. It runs in a process of its own in which everything
    that could change the machine or reach the network is replaced by a stand-in that
    only writes down that it was called: the PSResourceGet cmdlets, Get-Secret,
    Invoke-RestMethod, the toast and SetThreadExecutionState. That process checks its
    stand-ins before it starts the script, and stops if one is missing.
#>
param([switch]$Quiet)

. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

# =====================================================================================
# Part 1: looking for the secret without a config
# =====================================================================================

. ([scriptblock]::Create((Get-ScriptFunctionText -Path $script:MainScript -Name 'Get-HealthchecksUrl')))

$script:LogLines = @()
function Write-Log {
    param([Parameter(Position = 0)][string]$Message, [string]$Level = 'INFO')
    $script:LogLines += "[$Level] $Message"
}

# Stand-ins for the vault. Defined as functions, which are found before cmdlets
$script:SecretAnswer = { 'https://hc.invalid/ping/made-up' }
$script:SecretCalls = @()
function Import-Module {
    # Only the vault module is kept from loading, anything else goes to the real cmdlet
    if ("$args" -like '*Microsoft.PowerShell.SecretManagement*') { return }
    Microsoft.PowerShell.Core\Import-Module @args
}
function Get-Secret {
    [CmdletBinding()]
    param([string]$Name, [string]$Vault, [switch]$AsPlainText)
    $script:SecretCalls += "$Vault/$Name"
    & $script:SecretAnswer
}

function Reset-Lookup {
    param([bool]$Enabled = $false)
    $script:Config = @{
        Healthchecks = @{
            Enabled = $Enabled; SecretName = 'PSModuleMaintenance-Healthchecks'
            SecretVault = 'SecretStore'; TimeoutSeconds = 10
        }
    }
    $script:LogLines = @()
    $script:SecretCalls = @()
}

Write-Section 'Get-HealthchecksUrl -WithoutConfig'

Reset-Lookup
$script:SecretAnswer = { ' https://hc.invalid/ping/made-up/ ' }
$url = Get-HealthchecksUrl -WithoutConfig
Assert-That ($url -eq 'https://hc.invalid/ping/made-up') 'a secret under the default name is used, tidied up'
Assert-That (($script:SecretCalls -join ',') -eq 'SecretStore/PSModuleMaintenance-Healthchecks') 'it is looked for under the default name and vault'
Assert-That ($script:LogLines -contains "[INFO] Healthchecks secret found under its default name 'PSModuleMaintenance-Healthchecks' - this run will be reported") 'the log says the run will be reported'
Assert-That (@($script:LogLines | Where-Object { $_ -like '*hc.invalid*' }).Count -eq 0) 'the URL itself is never written to the log'

Reset-Lookup
$script:SecretAnswer = { throw 'The secret PSModuleMaintenance-Healthchecks was not found.' }
$url = Get-HealthchecksUrl -WithoutConfig
Assert-That ($null -eq $url) 'no secret: nothing to use'
Assert-That (@($script:LogLines | Where-Object { ($_ -like '`[WARN`]*') -or ($_ -like '`[ERROR`]*') }).Count -eq 0) 'and that is not reported as a problem, monitoring may never have been set up'
Assert-That ($script:LogLines -contains "[INFO] No usable Healthchecks secret under the default name 'PSModuleMaintenance-Healthchecks' - this run will not be reported there") 'the log says the run will not be reported'

Reset-Lookup
$script:SecretAnswer = { 'not a web address' }
Assert-That ($null -eq (Get-HealthchecksUrl -WithoutConfig)) 'a secret that is not a web address is not used'

Reset-Lookup
$script:SecretAnswer = { '   ' }
Assert-That ($null -eq (Get-HealthchecksUrl -WithoutConfig)) 'nor is an empty one'

Reset-Lookup -Enabled $false
$script:SecretAnswer = { 'https://hc.invalid/ping/made-up' }
$url = Get-HealthchecksUrl
Assert-That (($null -eq $url) -and ($script:SecretCalls.Count -eq 0)) 'with a config that says monitoring is off, the vault is not even opened'
Assert-That ($script:LogLines -contains '[INFO] Healthchecks monitoring is off') 'as before'

Reset-Lookup -Enabled $true
$url = Get-HealthchecksUrl
Assert-That ($url -eq 'https://hc.invalid/ping/made-up') 'with a config that says monitoring is on, the secret is read as before'
Assert-That ($script:LogLines -contains '[INFO] Healthchecks monitoring is on') 'and logged as before'

# =====================================================================================
# Part 2: the whole script
# =====================================================================================

$root = Join-Path ([System.IO.Path]::GetTempPath()) ('PSModuleMaintenance-tests-' + [guid]::NewGuid().ToString('N'))
$runnerPath = Join-Path $root 'runner.ps1'

# Runs in the child process. Everything that could change the machine or reach the
# network is a stand-in here, and each one writes down that it was called
$runner = @'
param(
    [string]$ScriptPath, [string]$ConfigPath, [string]$LogPath, [string]$CallsPath, [string]$Mode,

    # A JSON list of made-up installed modules, each with a Name and a Version
    [string]$ModulesPath
)

# The same result on a machine with OneDrive as on one without
$env:OneDrive = $null
$env:OneDriveCommercial = $null
$env:OneDriveConsumer = $null

# Get-PSResource is not a cmdlet. It is an alias the module gives Get-InstalledPSResource,
# and an alias is found before a function, so a stand-in named Get-PSResource is passed
# over as soon as the module is loaded. The module is therefore loaded first, here, and
# its aliases are taken away before the stand-ins are defined. The script's own
# "#Requires -Modules" then finds the module loaded and does not bring them back
Microsoft.PowerShell.Core\Import-Module Microsoft.PowerShell.PSResourceGet -ErrorAction Stop
foreach ($alias in @(Get-Alias | Where-Object { $_.Source -eq 'Microsoft.PowerShell.PSResourceGet' })) {
    Remove-Alias -Name $alias.Name -Scope Global -Force
}

function global:Add-Call { param([string]$Text) Add-Content -LiteralPath $CallsPath -Value $Text }

function global:powershell.exe { Add-Call 'toast'; $global:LASTEXITCODE = 0 }

# Only the vault module is kept from loading. Everything else goes to the real cmdlet:
# "#Requires -Modules" finds Import-Module by name, so it ends up here as well
function global:Import-Module {
    if ("$args" -like '*Microsoft.PowerShell.SecretManagement*') { return }
    Microsoft.PowerShell.Core\Import-Module @args
}

function global:Get-Secret {
    [CmdletBinding()] param([string]$Name, [string]$Vault, [switch]$AsPlainText)
    Add-Call "secret $Vault/$Name"
    'https://hc.invalid/ping/made-up'
}
function global:Invoke-RestMethod {
    [CmdletBinding()]
    param($Uri, $Method, $TimeoutSec, $MaximumRetryCount, $RetryIntervalSec, $Body, $ContentType)
    Add-Call "ping $Uri"
    if ($Body) { Add-Call ('body ' + (($Body -split "`r?`n") -join ' | ')) }
}
$global:MadeUpModules = @()
if ($ModulesPath) {
    $global:MadeUpModules = @(Get-Content -LiteralPath $ModulesPath -Raw | ConvertFrom-Json | ForEach-Object {
        [PSCustomObject]@{
            Name              = $_.Name
            Version           = [version]$_.Version
            Prerelease        = ''
            InstalledLocation = "C:\MadeUp\Modules\$($_.Name)\$($_.Version)"
        }
    })
}

function global:Get-PSResource { [CmdletBinding()] param($Name, $Scope) Add-Call 'Get-PSResource'; $global:MadeUpModules }
function global:Get-InstalledPSResource { [CmdletBinding()] param($Name, $Scope) Add-Call 'Get-PSResource'; $global:MadeUpModules }

# The gallery has nothing newer, so no update is ever due. That matters: an update runs
# in a runspace of its own, where these stand-ins do not exist
function global:Find-PSResource { [CmdletBinding()] param($Name, $Repository, $Version) Add-Call 'Find-PSResource' }
function global:Update-PSResource { [CmdletBinding()] param($Name, $Scope) Add-Call "Update-PSResource $Name" }
function global:Install-PSResource { [CmdletBinding()] param($Name, $Scope, $Version) Add-Call "Install-PSResource $Name" }
function global:Uninstall-PSResource {
    [CmdletBinding()] param($Name, $Scope, $Version, [switch]$SkipDependencyCheck)
    Add-Call "Uninstall-PSResource $Name $Version"
}
function global:Get-ScheduledTask { [CmdletBinding()] param($TaskName) }

# SetThreadExecutionState changes when the machine may sleep. This stand-in has the name
# the script uses, so the script's own Add-Type is skipped, and it writes down each call
Add-Type -TypeDefinition @"
namespace PSModuleMaintenance {
    public class PowerUtils {
        public static string CallsPath;
        public static uint SetThreadExecutionState(uint esFlags) {
            System.IO.File.AppendAllText(CallsPath, "stay-awake " + esFlags + System.Environment.NewLine);
            return 0x80000000;
        }
    }
}
"@
[PSModuleMaintenance.PowerUtils]::CallsPath = $CallsPath
if (-not [PSModuleMaintenance.PowerUtils].GetField('CallsPath')) {
    Add-Call 'NOT A STAND-IN: PowerUtils'
    exit 3
}

# Checked with the module loaded, which is the state the script will run in
$mustBeStandIns = 'Get-PSResource', 'Get-InstalledPSResource', 'Find-PSResource', 'Update-PSResource',
                  'Install-PSResource', 'Uninstall-PSResource', 'Get-Secret', 'Invoke-RestMethod',
                  'powershell.exe'
foreach ($name in $mustBeStandIns) {
    if ((Get-Command $name).CommandType -ne 'Function') {
        Add-Call "NOT A STAND-IN: $name"
        exit 3
    }
}

$arguments = @{ ConfigPath = $ConfigPath; LogPath = $LogPath }
if ($Mode) { $arguments[$Mode] = $true }
& $ScriptPath @arguments
'@

# Runs the script once and returns what it logged, what it called and what it summed up
function Invoke-WholeScript {
    param(
        [string]$ConfigText, [string]$Mode, [switch]$WithOldLog,

        # Made-up installed modules, as 'Name Version'
        [string[]]$Modules = @()
    )

    $folder = Join-Path $root ([guid]::NewGuid().ToString('N'))
    $logFolder = Join-Path $folder 'Logs'
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
    $configPath = Join-Path $folder 'config.json'
    $callsPath = Join-Path $folder 'calls.txt'
    $modulesPath = Join-Path $folder 'modules.json'
    Set-Content -LiteralPath $configPath -Value $ConfigText
    Set-Content -LiteralPath $callsPath -Value 'started'

    $list = @($Modules | ForEach-Object {
        $name, $version = $_ -split ' ', 2
        @{ Name = $name; Version = $version }
    })
    Set-Content -LiteralPath $modulesPath -Value (ConvertTo-Json -InputObject $list -Depth 3)

    $oldLog = Join-Path $logFolder 'maintenance_2020-01-05_030000.log'
    if ($WithOldLog) {
        Set-Content -LiteralPath $oldLog -Value 'an old log'
        (Get-Item -LiteralPath $oldLog).LastWriteTime = (Get-Date).AddDays(-400)
    }

    $all = @('-NoProfile', '-NonInteractive', '-File', $runnerPath, '-ScriptPath', $script:MainScript,
             '-ConfigPath', $configPath, '-LogPath', $logFolder, '-CallsPath', $callsPath,
             '-ModulesPath', $modulesPath)
    if ($Mode) { $all += @('-Mode', $Mode) }
    & pwsh @all *> $null
    $exitCode = $LASTEXITCODE

    $logFile = Get-ChildItem -LiteralPath $logFolder -Filter 'maintenance_*.log' |
        Where-Object { $_.FullName -ne $oldLog } | Select-Object -First 1
    $summaryFile = Get-ChildItem -LiteralPath $logFolder -Filter 'summary_*.json' | Select-Object -First 1

    $logLines = @()
    if ($logFile) {
        $logLines = @(Get-Content -LiteralPath $logFile.FullName | ForEach-Object { $_ -replace '^\[[\d\- :]+\] ', '' })
    }
    $summaryText = ''
    if ($summaryFile) {
        $summaryText = Get-Content -LiteralPath $summaryFile.FullName -Raw
    }

    return [PSCustomObject]@{
        ExitCode    = $exitCode
        Log         = $logLines
        Calls       = @(Get-Content -LiteralPath $callsPath)
        SummaryText = $summaryText
        OldLogKept  = (Test-Path -LiteralPath $oldLog)
    }
}

$touching = 'Get-PSResource', 'Find-PSResource', 'Update-PSResource*', 'Install-PSResource*', 'Uninstall-PSResource*'
$installed = 'Contoso.Tools 6.1.0', 'Contoso.Tools 5.7.1', 'Fabrikam.Core 2.0.0', 'Fabrikam.Core 1.0.0', 'Northwind.Data 3.0.0'

# Calls that look at, change or remove a module
function Get-TouchingCalls {
    param($Calls)
    , @($Calls | Where-Object { $call = $_; @($touching | Where-Object { $call -like $_ }).Count -gt 0 })
}

$brokenConfig = '{ "ExcludedModules": ["Contoso.Tools"], "KeepVersions": { "Fabrikam.Core": ["5"] '
$goodConfig = '{ "NotificationMode": "Never", "LogRetentionDays": 180, "Healthchecks": { "Enabled": false } }'

try {
    New-Item -Path $root -ItemType Directory -Force | Out-Null
    Set-Content -LiteralPath $runnerPath -Value $runner

    # --- A config that can be read, for comparison -----------------------------------
    Write-Section 'The whole script, with a config that can be read'

    $run = Invoke-WholeScript -ConfigText $goodConfig -WithOldLog -Modules $installed
    $removed = @($run.Calls | Where-Object { $_ -like 'Uninstall-PSResource*' } | Sort-Object)
    Assert-That ($run.ExitCode -ne 3) 'the stand-ins were in place'
    Assert-That ($run.Log -contains '[INFO] Found 3 installed modules') 'the script sees the made-up modules, not the ones on this machine'
    Assert-That ($run.Log -contains '[INFO] Starting module updates...') 'the update phase is entered'
    Assert-That ($run.Log -contains '[INFO] Starting old version cleanup...') 'the prune phase is entered'
    Assert-That (($removed -join '; ') -eq 'Uninstall-PSResource Contoso.Tools 5.7.1; Uninstall-PSResource Fabrikam.Core 1.0.0') "old versions are pruned: $($removed -join '; ')"
    Assert-That (@($run.Calls | Where-Object { $_ -like 'Update-PSResource*' -or $_ -like 'Install-PSResource*' }).Count -eq 0) 'nothing is updated, the made-up gallery has nothing newer'
    Assert-That ($run.Log -contains '[SUCCESS] PSModuleMaintenance completed successfully') 'the run ends as a success'
    Assert-That (-not $run.OldLogKept) 'a log older than the retention is removed'
    Assert-That (@($run.Calls | Where-Object { $_ -like 'ping*' -or $_ -eq 'toast' }).Count -eq 0) 'nothing is sent, as the config says'

    # ES_CONTINUOUS | ES_SYSTEM_REQUIRED, then ES_CONTINUOUS alone
    $awake = @($run.Calls | Where-Object { $_ -like 'stay-awake *' })
    $firstLook = [array]::IndexOf($run.Calls, 'Get-PSResource')
    Assert-That (($awake -join ', ') -eq 'stay-awake 2147483649, stay-awake 2147483648') "Windows is asked not to sleep, and let go once: $($awake -join ', ')"
    Assert-That (([array]::IndexOf($run.Calls, 'stay-awake 2147483649') -lt $firstLook) -and ($firstLook -ge 0)) 'it is asked before any module is looked at'
    Assert-That ($run.Calls[-1] -eq 'stay-awake 2147483648') 'and let go as the last thing the run does'
    Assert-That ($run.Log -contains '[INFO] Asked Windows not to sleep until the run ends') 'the log says so'

    # --- One entry that is not understood --------------------------------------------
    Write-Section 'The whole script, with one entry that is not understood'

    $oneBadEntry = '{ "KeepVersions": { "Contoso.Tools": ["5.x"] }, "Healthchecks": { "Enabled": true } }'
    $run = Invoke-WholeScript -ConfigText $oneBadEntry -Modules $installed
    $removed = @($run.Calls | Where-Object { $_ -like 'Uninstall-PSResource*' })
    Assert-That ($run.ExitCode -ne 3) 'the stand-ins were in place'
    Assert-That (($removed -join '; ') -eq 'Uninstall-PSResource Fabrikam.Core 1.0.0') "the module the entry was about keeps all its versions, the others are pruned as usual: $($removed -join '; ')"
    Assert-That ($run.Log -contains "[ERROR] Contoso.Tools is left alone in this run, not updated and not pruned. A config entry for it is not understood (KeepVersions: '5.x' is not a version prefix such as 5 or 5.7)") 'the log says which module, and what is wrong with the entry'
    Assert-That ($run.Log -contains '[INFO]   - Modules left alone, entry not understood: 1') 'it is counted in the configuration that was loaded'
    Assert-That ($run.Log -contains '[INFO] Found 2 installed modules (left alone, entry not understood: Contoso.Tools)') 'it is not among the modules that are looked at, and the count says why it is one short'
    Assert-That ($run.Log -contains '[WARN] PSModuleMaintenance completed with 1 unsuccessful operation(s) (config: 1, lookups: 0, updates: 0, pins: 0, prunes: 0, onedrive: 0)') 'the run does not end as a success'
    Assert-That ($run.Log -contains '[INFO] Toast notification sent: Updated 0 modules. Pruned 1 versions. 1 module(s) left alone, check config.json.') 'the toast points at the config'
    Assert-That ($run.Calls -contains 'ping https://hc.invalid/ping/made-up/fail') 'a fail ping is sent'
    Assert-That (@($run.Calls | Where-Object { $_ -like 'body *config: 1 module(s) left alone, entry not understood |       Contoso.Tools: KeepVersions*' }).Count -eq 1) 'its body names the module'
    Assert-That (@($run.Calls | Where-Object { $_ -like 'body *Issues: 1 |*' }).Count -eq 1) 'and counts one issue, as the closing log line does'
    $summary = $run.SummaryText | ConvertFrom-Json
    Assert-That ((@($summary.ProtectedModules).Count -eq 1) -and ($summary.ProtectedModules[0].Module -eq 'Contoso.Tools')) 'the summary lists it'
    Assert-That ($null -eq $summary.ConfigFault) 'the file itself is not reported as unreadable'

    $run = Invoke-WholeScript -ConfigText $oneBadEntry -Modules $installed -Mode 'PruneOnly'
    $removed = @($run.Calls | Where-Object { $_ -like 'Uninstall-PSResource*' })
    Assert-That (($removed -join '; ') -eq 'Uninstall-PSResource Fabrikam.Core 1.0.0') '-PruneOnly: the same'

    # A module that is not installed does not explain the count, so it is not named there
    $run = Invoke-WholeScript -ConfigText '{ "KeepVersions": { "Contoso.Tool": ["5.x"] } }' -Modules $installed
    Assert-That ($run.Log -contains '[INFO] Found 3 installed modules') 'a protected module that is not installed is not named in the count'

    # --- A pin for a module that is not installed ------------------------------------
    Write-Section 'The whole script, with a pin for a module that is not installed'

    # A misspelled name: the module it was meant for is pruned like any other. That cannot
    # be prevented without knowing which module was meant, but it must not pass unseen
    $run = Invoke-WholeScript -ConfigText '{ "PinnedModules": { "Contoso.Tool": "5.7.1" } }' -Modules $installed -Mode 'PruneOnly'
    Assert-That ($run.Log -contains '[WARN] PinnedModules: Contoso.Tool is not installed, so the pin holds nothing. If the name is misspelled, the module it was meant for is pruned like any other') 'the prune phase warns, -PruneOnly included'
    $run = Invoke-WholeScript -ConfigText '{ "PinnedModules": { "contoso.tools": "5.7.1" } }' -Modules $installed -Mode 'PruneOnly'
    Assert-That (@($run.Log | Where-Object { $_ -like '*pin holds nothing*' }).Count -eq 0) 'a pin in other case is no typo, and does not warn'

    # --- A config that cannot be read ------------------------------------------------
    Write-Section 'The whole script, with a config that cannot be read'

    $run = Invoke-WholeScript -ConfigText $brokenConfig -WithOldLog -Modules $installed
    Assert-That ($run.ExitCode -ne 3) 'the stand-ins were in place'

    Assert-That ((Get-TouchingCalls $run.Calls).Count -eq 0) "no module is looked at, updated or removed (calls: $((Get-TouchingCalls $run.Calls) -join ', '))"
    Assert-That ($run.Log -notcontains '[INFO] Starting module updates...') 'the update phase is not entered'
    Assert-That ($run.Log -notcontains '[INFO] Starting old version cleanup...') 'the prune phase is not entered'
    Assert-That ($run.OldLogKept) 'no old log is removed either, how long to keep them is in that file too'

    Assert-That (@($run.Log | Where-Object { $_ -like '`[ERROR`] Could not read the config file: *' }).Count -eq 1) 'the log says the file could not be read, with the reason'
    Assert-That ($run.Log -contains '[ERROR] Nothing was updated or pruned. Without the config it is not known which modules are excluded, pinned or kept') 'and what that meant for this run'
    Assert-That ($run.Log -contains '[WARN] PSModuleMaintenance completed with 1 unsuccessful operation(s) (config: 1, lookups: 0, updates: 0, pins: 0, prunes: 0, onedrive: 0)') 'the closing line counts it'
    Assert-That (@($run.Log | Where-Object { $_ -like '*completed successfully*' }).Count -eq 0) 'and does not claim success'
    Assert-That ($run.Log -notcontains '[INFO] Configuration loaded:') 'no configuration is reported as loaded'

    Assert-That ($run.Calls -contains 'toast') 'a toast is shown'
    Assert-That ($run.Log -contains '[INFO] Toast notification sent: The config file could not be read. Nothing was updated or pruned.') 'saying what happened'

    Assert-That ($run.Calls -contains 'secret SecretStore/PSModuleMaintenance-Healthchecks') 'the secret is looked for under its default name'
    Assert-That ($run.Calls -contains 'ping https://hc.invalid/ping/made-up/fail') 'a fail ping is sent'
    Assert-That (@($run.Calls | Where-Object { $_ -like 'ping *' }).Count -eq 1) 'and no other ping, not even a start ping'
    Assert-That (@($run.Calls | Where-Object { $_ -like 'body *config: could not be read, so nothing was updated or pruned*' }).Count -eq 1) 'its body says why'
    Assert-That ($run.Log -contains '[INFO] Healthchecks ping sent: Fail') 'the log records the ping'
    Assert-That ($run.Calls[-1] -eq 'stay-awake 2147483648') 'Windows is let go only after the toast and the ping'

    Assert-That (@($run.Log | Where-Object { $_ -like '*hc.invalid*' }).Count -eq 0) 'the ping URL is not in the log'
    Assert-That ($run.SummaryText -notlike '*hc.invalid*') 'nor in the summary'
    $summary = $run.SummaryText | ConvertFrom-Json
    Assert-That (-not [string]::IsNullOrWhiteSpace($summary.ConfigFault)) 'the summary records the fault'
    Assert-That (($summary.ModulesUpdated -eq 0) -and ($summary.VersionsPruned -eq 0)) 'and that nothing was updated or pruned'

    # --- The same, whatever the run was asked to do ----------------------------------
    Write-Section 'A config that cannot be read, in the other modes'

    foreach ($mode in 'PruneOnly', 'UpdateOnly') {
        $run = Invoke-WholeScript -ConfigText $brokenConfig -Mode $mode -Modules $installed
        Assert-That ((Get-TouchingCalls $run.Calls).Count -eq 0) "-${mode}: no module is touched"
        Assert-That (@($run.Log | Where-Object { $_ -like '`[ERROR`] Could not read the config file: *' }).Count -eq 1) "-${mode}: and the log says why"
    }

    $run = Invoke-WholeScript -ConfigText $brokenConfig -Mode 'WhatIf' -Modules $installed
    Assert-That ((Get-TouchingCalls $run.Calls).Count -eq 0) '-WhatIf: no module is touched'
    Assert-That (@($run.Calls | Where-Object { $_ -like 'ping *' }).Count -eq 0) '-WhatIf: no ping is sent, a dry run never pings'
    Assert-That ($run.Log -contains '[INFO] Healthchecks ping skipped (WhatIf): Fail') '-WhatIf: and the log says it was skipped'

    # A setting of the wrong shape names no module, so it counts as an unreadable file
    $run = Invoke-WholeScript -ConfigText '{ "KeepVersions": ["Contoso.Tools"] }' -Modules $installed
    Assert-That ((Get-TouchingCalls $run.Calls).Count -eq 0) 'a setting of the wrong shape: no module is touched'
    Assert-That ($run.Log -contains '[ERROR] Could not read the config file: KeepVersions has to be an object that maps a module name to a list of version prefixes') 'and the log says which setting'

    # --- A file that is simply not there ---------------------------------------------
    Write-Section 'No config file at all'

    # Only the default path may be missing, and the default is next to the script. So a
    # copy of the script runs from a temp folder, where there is no config.json
    $folder = Join-Path $root 'no-config'
    $logFolder = Join-Path $folder 'Logs'
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
    $scriptCopy = Join-Path $folder (Split-Path $script:MainScript -Leaf)
    Copy-Item -LiteralPath $script:MainScript -Destination $scriptCopy
    $callsPath = Join-Path $folder 'calls.txt'
    Set-Content -LiteralPath $callsPath -Value 'started'
    & pwsh -NoProfile -NonInteractive -File $runnerPath -ScriptPath $scriptCopy `
        -LogPath $logFolder -CallsPath $callsPath -Mode 'WhatIf' *> $null
    $noConfigLog = @(Get-ChildItem -LiteralPath $logFolder -Filter 'maintenance_*.log' | Get-Content |
        ForEach-Object { $_ -replace '^\[[\d\- :]+\] ', '' })
    Assert-That ($noConfigLog -contains '[INFO] Starting module updates...') 'the run goes ahead on the built-in defaults, as documented'
    Assert-That (@($noConfigLog | Where-Object { $_ -like '*Could not read the config file*' }).Count -eq 0) 'a missing file is not an unreadable one'
    Assert-That ($noConfigLog -contains "[INFO] No config file at $(Join-Path $folder 'config.json'). Running on the built-in defaults") 'but the log says the file is not there'

    # A path the caller named has to be there: a typo must not mean running on defaults
    $folder = Join-Path $root 'named-config-missing'
    $logFolder = Join-Path $folder 'Logs'
    New-Item -Path $logFolder -ItemType Directory -Force | Out-Null
    $callsPath = Join-Path $folder 'calls.txt'
    Set-Content -LiteralPath $callsPath -Value 'started'
    & pwsh -NoProfile -NonInteractive -File $runnerPath -ScriptPath $script:MainScript `
        -ConfigPath (Join-Path $folder 'config.jsn') -LogPath $logFolder -CallsPath $callsPath *> $null
    $namedLog = @(Get-ChildItem -LiteralPath $logFolder -Filter 'maintenance_*.log' | Get-Content |
        ForEach-Object { $_ -replace '^\[[\d\- :]+\] ', '' })
    Assert-That ((Get-TouchingCalls @(Get-Content -LiteralPath $callsPath)).Count -eq 0) 'a named config file that is missing: no module is touched'
    Assert-That ($namedLog -contains "[ERROR] Could not read the config file: There is no config file at $(Join-Path $folder 'config.jsn')") 'and the log says which file'

    # Each of these reads without a parse error, and used to run on the built-in defaults
    foreach ($case in @(
            @{ Text = '';                                          What = 'an empty config file' }
            @{ Text = '{ "ExcludedModule": ["Contoso.Tools"] }'; What = 'a misspelled setting' }
            @{ Text = '{ "LogRetentionDays": 0 }';               What = 'LogRetentionDays 0' })) {
        $run = Invoke-WholeScript -ConfigText $case.Text -WithOldLog -Modules $installed
        Assert-That ((Get-TouchingCalls $run.Calls).Count -eq 0) "$($case.What): no module is touched"
        Assert-That ($run.OldLogKept) "$($case.What): and no log is removed"
    }
}
finally {
    if (Test-Path -LiteralPath $root) {
        Remove-Item -LiteralPath $root -Recurse -Force
    }
}

Complete-Tests
