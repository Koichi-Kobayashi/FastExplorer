[CmdletBinding()]
param(
    [ValidatePattern('^[a-zA-Z0-9_-]+$')][string] $Label = 'current',
    [ValidateRange(1,100)][int] $Repeat = 5,
    [ValidateSet('Standard','Focus','Large','Single','First','Smoke')][string] $Suite = 'Standard',
    [switch] $Dark,
    [switch] $NoBuild
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$project = Join-Path $root 'Tests\FileOperationsRegression'
$exe = Join-Path $project 'bin\Release\net10.0-windows10.0.22621.0\FileOperationsRegression.exe'
$directory = Join-Path $root 'logs'
New-Item -ItemType Directory -Force -Path $directory | Out-Null
$id = "conflict-$Label-$Suite-$(Get-Date -Format yyyyMMdd-HHmmss)"
if (!$NoBuild) {
    dotnet build $project -c Release -v:q *> (Join-Path $directory "$id-build.txt")
    if ($LASTEXITCODE) { throw "Build failed. See logs/$id-build.txt" }
}
$arguments = @('--conflict-performance', $Repeat)
switch ($Suite) {
    'Standard' { $arguments += '--probe' }
    'Large' { $arguments += '--large' }
    'Single' { $arguments += '--large','--single' }
    'First' { $arguments += '--large','--first' }
    'Smoke' { $arguments += '--smoke','--probe' }
    'Focus' { $arguments += '--focus' }
}
if ($Dark) { $arguments += '--dark' }
$path = Join-Path $directory "$id.jsonl"
Write-Host $path
& $exe @arguments *> $path
if ($LASTEXITCODE) { throw "Benchmark failed. See $path" }
