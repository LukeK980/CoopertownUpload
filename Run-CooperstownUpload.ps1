#requires -Version 7.4
<# Default: offline preview. -Apply explicitly enables interactive testing uploads.
   No modules are installed and no app registrations/permissions are changed here. #>
[CmdletBinding()]
param(
    [switch]$Apply,
    [switch]$SkipBlocked,
    [string]$Workbook,
    [string]$CsvDirectory,
    [string]$EnvFile,
    [string]$PythonExe = 'python'
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if ($Workbook -and $CsvDirectory) { throw 'Choose -Workbook or -CsvDirectory, not both.' }

if ($Apply -and -not (Get-Module -ListAvailable PnP.PowerShell)) {
    throw 'PnP.PowerShell is missing. In PowerShell 7, run: Install-Module PnP.PowerShell -Scope CurrentUser'
}
$scriptFile = Join-Path $PSScriptRoot 'upload_cooperstown.py'
$pythonArguments = @($scriptFile)
if ($Apply) { $pythonArguments += '--apply' } else { $pythonArguments += '--dry-run' }
if ($SkipBlocked) { $pythonArguments += '--skip-blocked' }
if ($Workbook) { $pythonArguments += @('--workbook', $Workbook) }
if ($CsvDirectory) { $pythonArguments += @('--csv-dir', $CsvDirectory) }
if ($EnvFile) { $pythonArguments += @('--env-file', $EnvFile) }

Write-Host 'Destinations: Test34 / ClientDatabase Test, ProjectDatabase Test, TaskDatabase Test'
if ($Apply) { Write-Host 'Upload requested: Microsoft sign-in occurs only after local source validation passes.' }
else { Write-Host 'Offline preview: no sign-in or SharePoint connection.' }
& $PythonExe @pythonArguments
if ($LASTEXITCODE -ne 0) { throw "Cooperstown uploader stopped with exit code $LASTEXITCODE. See the message above." }
