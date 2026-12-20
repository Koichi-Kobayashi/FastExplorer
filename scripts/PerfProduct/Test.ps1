param([Parameter(Mandatory)][ValidatePattern('^\w+$')][string]$Name,
      [Parameter(Mandatory)][ValidatePattern('^\w+Regression$')][string[]]$Tests,
      [ValidatePattern('^\w+$')][string]$Area='tests',[switch]$ReuseBuild,[switch]$Next)
$ErrorActionPreference='Stop'
$env:DOTNET_CLI_TELEMETRY_OPTOUT=1
$env:DOTNET_CLI_USE_MSBUILD_SERVER=0
Set-Location "$PSScriptRoot/../.."
$dest="$pwd\logs\perf20\$Area"
if($Next){$dest="$pwd\logs\perfNext\$Area"}
$out=(New-Item -ItemType Directory "$dest\$Name").FullName
$env:TEMP=$env:TMP=(New-Item -ItemType Directory "$out\tmp").FullName
New-Item -ItemType Directory -Force "$dest\profile" | Out-Null
$folders=@($Tests|ForEach-Object{"Tests\$_"})
if($Tests -contains 'TabDisplayRegression'){$folders+='Tests\ShellOverlayRegression'}
if(!$ReuseBuild){$folders+=@('FastExplorer','ContextMenuLibrary')}
foreach($sub in $folders){
    robocopy $sub "$dest\$sub" /E /XD bin obj .git Doc /XF *.user *.sqlite3 /NP /NJH /NJS /NFL /NDL | Out-Null
    if($LASTEXITCODE -ge 8){throw "copy $sub"}
}
foreach($test in $Tests){
    $file="$dest\Tests\$test\$test.csproj"
    $content=[IO.File]::ReadAllText($file)
    if($content.Contains('../../../wpfui/')){
        [IO.File]::WriteAllText($file,$content.Replace('../../../wpfui/',"$pwd/../wpfui/").Replace('Wpf.Ui/bin/Debug/','Wpf.Ui/bin/Release/'))
    }
}
if(!$ReuseBuild){
Copy-Item Directory.Build.props $dest
$proj="$dest\FastExplorer\FastExplorer.csproj"
[IO.File]::WriteAllText($proj,[IO.File]::ReadAllText($proj).Replace('..\..\wpfui',"$pwd\..\wpfui"))
Get-ChildItem "$dest\FastExplorer" -Filter *.cs -Recurse | Where-Object FullName -NotMatch '\\(obj|bin)\\' | ForEach-Object {
    $v='Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)'
    $s=[IO.File]::ReadAllText($_.FullName)
    if($s.Contains($v)){[IO.File]::WriteAllText($_.FullName,$s.Replace($v,('@"'+$dest+'\profile"')))}
}
}
Set-Location $dest
$failed=@()
foreach($test in $Tests){
    dotnet build "Tests/$test" -c Release -p:NuGetAudit=false -p:RestoreSources="$env:USERPROFILE\.nuget\packages" -p:RunAnalyzers=false -p:UseSharedCompilation=false *> "$out/$test-build.txt"
    if($LASTEXITCODE){
        $failed+=$test
        "$test build failed" | Tee-Object -Append -FilePath "$out/results.txt"
        Get-Content "$out/$test-build.txt" -Tail 6
        continue
    }
    $exe=(Get-ChildItem "Tests/$test/bin/Release/*/$test.exe").FullName
    $extra=@{}
    if($test -eq 'CutClipboardRegression'){$extra.ArgumentList='--no-clipboard'}
    if($test -eq 'ArchiveCompressionRegression'){$extra.ArgumentList="""$out\archives"""}
    $proc=Start-Process -FilePath $exe -WindowStyle Hidden -PassThru -RedirectStandardOutput "$out/$test.txt" -RedirectStandardError "$out/$test-err.txt" @extra
    if(!$proc.WaitForExit(900000)){throw "$test Timeout $($proc.Id)"}
    if($proc.ExitCode){$failed+=$test}
    "$test $($proc.ExitCode)" | Tee-Object -Append -FilePath "$out/results.txt"
}
Set-Location "$PSScriptRoot/../.."
if($failed){throw "Failed tests: $failed"}
