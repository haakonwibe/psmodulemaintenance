<#
.SYNOPSIS
    Tests for Remove-LockedModuleFolder, in both scripts: the last step, which leaves files
    that cannot be deleted to be deleted at the next reboot.

.DESCRIPTION
    Works on a made-up version folder in the temp folder, with two of its files held open so
    that nothing can delete them, the way a DLL loaded in an open PowerShell session is held.

    MoveFileEx is a stand-in that only writes down how it was called. The real one, run
    elevated, adds entries to the list of files Windows deletes at startup. The stand-in is
    defined under the name the scripts use, so their own Add-Type is skipped, and the test
    checks that it is in place before anything runs.

    That step used to fail every time it was reached, with Win32 error 3. PowerShell passes
    $null to a .NET string parameter as an empty string, so MoveFileEx was asked to move each
    file to "" instead of deleting it. Only [NullString]::Value reaches it as a null.
#>
param([switch]$Quiet)

. (Join-Path $PSScriptRoot 'TestHelpers.ps1')

$root = Join-Path ([System.IO.Path]::GetTempPath()) ('PSModuleMaintenance-tests-' + [guid]::NewGuid().ToString('N'))
$modulesRoot = Join-Path $root 'Modules'

# The function refuses any folder outside the module path. This process is the test's own,
# so the change goes no further than the test
$env:PSModulePath = $modulesRoot + [System.IO.Path]::PathSeparator + $env:PSModulePath

Add-Type -TypeDefinition @"
using System.Collections.Generic;
namespace PSModuleMaintenance {
    public class FileUtils {
        public const int MOVEFILE_DELAY_UNTIL_REBOOT = 0x4;
        public static List<string> Existing = new List<string>();
        public static List<bool> NewIsNull = new List<bool>();
        public static List<int> Flags = new List<int>();
        public static string RefuseFor = null;
        public static bool MoveFileEx(string lpExistingFileName, string lpNewFileName, int dwFlags) {
            Existing.Add(lpExistingFileName);
            NewIsNull.Add(lpNewFileName == null);
            Flags.Add(dwFlags);
            return lpExistingFileName != RefuseFor;
        }
        public static void Reset() {
            Existing.Clear(); NewIsNull.Clear(); Flags.Clear(); RefuseFor = null;
        }
    }
}
"@

$standIn = 'PSModuleMaintenance.FileUtils' -as [type]
if (-not ($standIn -and $standIn.GetMethod('Reset'))) {
    throw 'The stand-in for MoveFileEx is not in place. Stopping before anything is called'
}

$script:LogLines = [System.Collections.Generic.List[string]]::new()
function Write-Log {
    param(
        [Parameter(Position = 0)][string]$Message,
        [string]$Level = 'INFO'
    )
    $script:LogLines.Add("[$Level] $Message")
}

function New-LockedVersion {
    # Two DLLs that are in use, one of them a level down, and a manifest that is not
    $folder = Join-Path $modulesRoot 'Contoso.Tools\1.2.3'
    New-Item -Path (Join-Path $folder 'Dependencies') -ItemType Directory -Force | Out-Null
    Set-Content -LiteralPath (Join-Path $folder 'Contoso.Tools.psd1') -Value '@{}'

    $handles = [System.Collections.Generic.List[System.IO.FileStream]]::new()
    foreach ($relative in 'Contoso.Tools.dll', 'Dependencies\Contoso.Core.dll') {
        $path = Join-Path $folder $relative
        Set-Content -LiteralPath $path -Value 'x'
        $handles.Add([System.IO.File]::Open($path, 'Open', 'Read', 'None'))
    }
    return [PSCustomObject]@{ Folder = $folder; Handles = $handles }
}

function Remove-LockedVersion {
    param($Locked)
    foreach ($handle in $Locked.Handles) { $handle.Dispose() }
    if (Test-Path -LiteralPath $Locked.Folder) {
        Remove-Item -LiteralPath $Locked.Folder -Recurse -Force
    }
}

function Get-CallIndex {
    param([string]$Like)
    $list = [PSModuleMaintenance.FileUtils]::Existing
    for ($i = 0; $i -lt $list.Count; $i++) {
        if ($list[$i] -like $Like) { return $i }
    }
    return -1
}

$sources = @(
    @{ Label = 'maintenance script'; Path = $script:MainScript }
    @{ Label = 'migration script';   Path = $script:MigrationScript }
)

try {
    foreach ($source in $sources) {
        Write-Section "Remove-LockedModuleFolder, every file can be scheduled ($($source.Label))"
        . ([scriptblock]::Create((Get-ScriptFunctionText -Path $source.Path -Name 'Remove-LockedModuleFolder')))

        [PSModuleMaintenance.FileUtils]::Reset()
        $script:LogLines.Clear()
        $locked = New-LockedVersion
        try {
            $result = Remove-LockedModuleFolder -FolderPath $locked.Folder
            $manifestLeft = Test-Path -LiteralPath (Join-Path $locked.Folder 'Contoso.Tools.psd1')
        }
        finally {
            Remove-LockedVersion $locked
        }

        $newIsNull = @([PSModuleMaintenance.FileUtils]::NewIsNull)
        $flags = @([PSModuleMaintenance.FileUtils]::Flags)
        $iDll = Get-CallIndex '*\1.2.3\Contoso.Tools.dll'
        $iCore = Get-CallIndex '*\1.2.3\Dependencies\Contoso.Core.dll'
        $iDeps = Get-CallIndex '*\1.2.3\Dependencies'
        $iRoot = Get-CallIndex $locked.Folder

        Assert-That (-not $manifestLeft) 'the file that was not held is deleted before the reboot step'
        Assert-That (($iDll -ge 0) -and ($iCore -ge 0)) 'both held files are handed to MoveFileEx'
        Assert-That (($newIsNull.Count -gt 0) -and ($newIsNull -notcontains $false)) "every call passes a real null as the new name, so it asks for deletion (null: $($newIsNull -join ', '))"
        Assert-That (($flags.Count -gt 0) -and (@($flags | Where-Object { $_ -ne 4 }).Count -eq 0)) 'every call asks for MOVEFILE_DELAY_UNTIL_REBOOT'
        Assert-That (($iDeps -gt $iCore) -and ($iDeps -gt $iDll)) 'the files come before the folder that holds one of them'
        Assert-That ($iRoot -eq ($newIsNull.Count - 1)) 'the version folder itself comes last'
        Assert-That ($result -eq $true) "returns true when every file left was scheduled (got $result)"
        Assert-That (@($script:LogLines | Where-Object { $_ -like '`[WARN`] Scheduled 2 locked file(s) for deletion on next reboot*' }).Count -eq 1) 'says how many files go at the next reboot, at WARN'
        Assert-That (@($script:LogLines | Where-Object { $_ -like '`[ERROR`]*' }).Count -eq 0) 'logs no ERROR'

        Write-Section "Remove-LockedModuleFolder, one file cannot be scheduled ($($source.Label))"
        [PSModuleMaintenance.FileUtils]::Reset()
        $script:LogLines.Clear()
        $locked = New-LockedVersion
        try {
            # The same string the function will pass: it lists the files the same way
            [PSModuleMaintenance.FileUtils]::RefuseFor = (Get-ChildItem -Path $locked.Folder -Recurse -Force -File |
                Where-Object Name -eq 'Contoso.Core.dll').FullName
            $result = Remove-LockedModuleFolder -FolderPath $locked.Folder
        }
        finally {
            Remove-LockedVersion $locked
        }

        Assert-That ($result -eq $false) "a file that cannot be scheduled is not reported as removed (got $result)"
        Assert-That (@($script:LogLines | Where-Object { $_ -like '`[WARN`] MoveFileEx failed for *Contoso.Core.dll*' }).Count -eq 1) 'names the file that could not be scheduled'
        Assert-That (@($script:LogLines | Where-Object { $_ -like '`[ERROR`]*' }).Count -eq 1) 'logs one ERROR'
    }

    # The migration script carries its own copy so that it can run by itself. The two
    # must not drift apart
    Write-Section 'The two copies of Remove-LockedModuleFolder'
    $codeOnly = {
        param([string]$Text)
        (($Text -replace '(?s)<#.*?#>', '') -split "`r?`n" | Where-Object { $_ -notmatch '^\s*#' }) -join "`n"
    }
    $inMain = & $codeOnly (Get-ScriptFunctionText -Path $script:MainScript -Name 'Remove-LockedModuleFolder')
    $inMigration = & $codeOnly (Get-ScriptFunctionText -Path $script:MigrationScript -Name 'Remove-LockedModuleFolder')
    Assert-That ($inMain -eq $inMigration) 'the code is identical apart from comments'
}
finally {
    if (Test-Path -LiteralPath $root) {
        Remove-Item -LiteralPath $root -Recurse -Force
    }
}

Complete-Tests
