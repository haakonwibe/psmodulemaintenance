<#
.SYNOPSIS
    Tests for Set-StayAwake, which asks Windows not to sleep while a run is working.

.DESCRIPTION
    SetThreadExecutionState is a stand-in that writes down the flags it was given and
    answers what the test tells it to. It is defined under the name the script uses, so
    the script's own Add-Type is skipped, and the test checks that it is in place before
    anything is called. The real call would change when this machine may sleep.

    Whether the run is asked to stay awake at the start, and let go only after the closing
    ping, is checked on the whole script in Test-ConfigFault.ps1.
#>
param([switch]$Quiet)

. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

Add-Type -TypeDefinition @"
using System.Collections.Generic;
namespace PSModuleMaintenance {
    public class PowerUtils {
        public static List<uint> Flags = new List<uint>();
        public static uint Answer = 0x80000000;
        public static uint SetThreadExecutionState(uint esFlags) {
            Flags.Add(esFlags);
            return Answer;
        }
    }
}
"@

$standIn = 'PSModuleMaintenance.PowerUtils' -as [type]
if (-not ($standIn -and $standIn.GetField('Answer'))) {
    throw 'The stand-in for SetThreadExecutionState is not in place. Stopping before anything is called'
}

$script:LogLines = [System.Collections.Generic.List[string]]::new()
function Write-Log {
    param(
        [Parameter(Position = 0)][string]$Message,
        [string]$Level = 'INFO'
    )
    $script:LogLines.Add("[$Level] $Message")
}

. ([scriptblock]::Create((Get-ScriptFunctionText -Path $script:MainScript -Name 'Set-StayAwake')))

Write-Section 'Set-StayAwake'

# Values from the SetThreadExecutionState documentation, 0x80000000 and 0x1. Written in
# decimal: PowerShell reads the hex literal 0x80000000 as a negative Int32
$esContinuous = [uint32]2147483648
$esSystemRequired = [uint32]1

[PSModuleMaintenance.PowerUtils]::Flags.Clear()
$script:LogLines.Clear()
Set-StayAwake -Enabled $true
$flags = @([PSModuleMaintenance.PowerUtils]::Flags)
Assert-That (($flags.Count -eq 1) -and ($flags[0] -eq ($esContinuous -bor $esSystemRequired))) ('on: ES_CONTINUOUS | ES_SYSTEM_REQUIRED (0x{0:X8})' -f $flags[0])
Assert-That ($script:LogLines -contains '[INFO] Asked Windows not to sleep until the run ends') 'on: the log says so'

[PSModuleMaintenance.PowerUtils]::Flags.Clear()
$script:LogLines.Clear()
Set-StayAwake -Enabled $false
$flags = @([PSModuleMaintenance.PowerUtils]::Flags)
Assert-That (($flags.Count -eq 1) -and ($flags[0] -eq $esContinuous)) ('off: ES_CONTINUOUS alone, which clears the request (0x{0:X8})' -f $flags[0])
Assert-That ($script:LogLines.Count -eq 0) 'off: nothing in the log'

# 0 is what the real call returns when it does not succeed. The run must go on
[PSModuleMaintenance.PowerUtils]::Answer = 0
$script:LogLines.Clear()
$threw = $false
try { Set-StayAwake -Enabled $true } catch { $threw = $true }
Assert-That (-not $threw) 'a call that does not succeed does not stop the run'
Assert-That (@($script:LogLines | Where-Object { $_ -like '`[WARN`] Could not ask Windows not to sleep during the run*' }).Count -eq 1) 'it is a WARN in the log'
Assert-That ($script:LogLines -notcontains '[INFO] Asked Windows not to sleep until the run ends') 'and the log does not claim it was done'

$script:LogLines.Clear()
Set-StayAwake -Enabled $false
Assert-That (@($script:LogLines | Where-Object { $_ -like '`[WARN`] Could not let Windows sleep again*' }).Count -eq 1) 'letting go that does not succeed is a WARN too'

Complete-Tests
