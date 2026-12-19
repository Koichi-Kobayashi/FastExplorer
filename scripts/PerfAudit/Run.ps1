param([ValidateSet("Start","Navigation","Tabs","Extra","Trace","Passive")]$Suite="Navigation")
$ErrorActionPreference='Stop'
$env:DOTNET_CLI_TELEMETRY_OPTOUT=1
Set-Location "$PSScriptRoot/../.."
$d="$pwd\logs\audit19"
$env:AUDIT_ROOT=$d
$env:START_ONLY=[int]($Suite -eq "Start")
$env:TABS=[int]($Suite -eq "Tabs")
$env:EXTRA=[int]($Suite -eq "Extra")
$env:PASSIVE=[int]($Suite -eq "Passive")
if($Suite -eq 'Trace'){
    New-Item -ItemType Directory -Force "$d/trace"|Out-Null
    Copy-Item "$PSScriptRoot/Trace.cs*" "$d/trace"
    dotnet build "$d/trace" -c Release -p:NuGetAudit=false -p:RestoreSources="$env:USERPROFILE\.nuget\packages" -p:UseSharedCompilation=false
    if($LASTEXITCODE){throw 'trace build'}
    dotnet "$d/trace/bin/Release/net10.0/Trace.dll"
    exit $LASTEXITCODE
}
Set-Location $d
$exe="$pwd\src\FastExplorer\bin\Release\net10.0-windows10.0.22621.0\FastExplorer.exe"
& $exe "$pwd\data\100" | Out-Null
exit $LASTEXITCODE
