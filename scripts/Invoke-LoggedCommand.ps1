[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('^[A-Za-z0-9][A-Za-z0-9._-]*$')]
    [string] $Name,

    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string[]] $Command
)

$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$logDirectory = Join-Path $repositoryRoot 'logs'
New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$suffix = [Guid]::NewGuid().ToString('N').Substring(0, 8)
$logPath = Join-Path $logDirectory "$Name-$stamp-$suffix.log"
$executable = Get-Command -Name $Command[0] -CommandType Application -ErrorAction Stop
$commandArguments = @($Command | Select-Object -Skip 1)

Write-Host "Log: $logPath"
& $executable.Source @commandArguments 2>&1 | Tee-Object -FilePath $logPath -ErrorAction Stop
$commandExitCode = $LASTEXITCODE
exit $commandExitCode
