param([switch]$Next)
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
$env:DOTNET_CLI_TELEMETRY_OPTOUT=1
$env:DOTNET_CLI_USE_MSBUILD_SERVER=0
$d="$pwd\logs\perf20"
if($Next){$d="$pwd\logs\perfNext"}
$dest=(New-Item -ItemType Directory "$d\package").FullName
$msbuild=(Get-ChildItem 'C:\Program Files\Microsoft Visual Studio\*\*\MSBuild\Current\Bin\MSBuild.exe' | Sort-Object FullName -Descending | Select-Object -First 1).FullName
foreach($s in 'FastExplorer','FastExplorer.Msix','ContextMenuLibrary'){
    robocopy $s "$dest\src\$s" /E /XD bin obj AppPackages .vs Doc /XF *.pfx *.user *.sqlite3 /NP /NJH /NJS /NFL /NDL | Out-Null
    if($LASTEXITCODE -ge 8){throw 'copy'}
}
Copy-Item Directory.Build.props "$dest\src"
$proj="$dest\src\FastExplorer\FastExplorer.csproj"
[IO.File]::WriteAllText($proj,[IO.File]::ReadAllText($proj).Replace('..\..\wpfui',"$pwd\..\wpfui"))
foreach($flags in @('-p:RuntimeIdentifier=win-x64','-p:RuntimeIdentifier=win-x64;SelfContained=true','-p:RuntimeIdentifier=win-x86;SelfContained=true','-p:RuntimeIdentifier=win-arm64;SelfContained=true','-p:RuntimeIdentifier=win-x64;SelfContained=true;PublishReadyToRunComposite=false')){
    dotnet msbuild $proj -p:Configuration=Release $flags -getProperty:RuntimeIdentifier,SelfContained,PublishReadyToRun,PublishReadyToRunComposite >> "$dest/evaluation.txt"
    if($LASTEXITCODE){throw 'evaluation'}
}
& $msbuild "$dest/src/FastExplorer.Msix/FastExplorer.Msix.wapproj" -restore -t:Build -p:Configuration=Release -p:Platform=x64 -p:NuGetAudit=false "-p:RestoreSources=$env:USERPROFILE\.nuget\packages" -p:UseSharedCompilation=false -p:AppxPackageSigningEnabled=false -p:GenerateTemporaryStoreCertificate=false -p:AppxBundle=Never -p:UapAppxPackageBuildMode=SideloadOnly "-p:AppxPackageDir=$dest\out\" -v:normal -nr:false *> "$dest/msix.txt"
$code=$LASTEXITCODE
Get-Content "$dest/msix.txt" -Tail 10
if($code){exit $code}
& "$PSScriptRoot/Inspect.ps1" -Next:$Next
