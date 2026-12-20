param([Parameter(Mandatory)][ValidatePattern('^\w+$')]$Name,[switch]$Baseline,[switch]$Publish,[switch]$Plain,
    [ValidateSet('app','jit','r2r','composite','default')][string]$Next)
$ErrorActionPreference='Stop'
$env:DOTNET_CLI_TELEMETRY_OPTOUT=1
$env:DOTNET_CLI_USE_MSBUILD_SERVER=0
Set-Location "$PSScriptRoot/../.."
$d="$pwd\logs\perf20\$Name"
$revision='6bf9060'
if($Next){
    $revision='42e5e38'
    $d="$pwd\logs\perfNext\$Name"
    $Publish=$Next -ne 'app'
}
New-Item -ItemType Directory "$d\src","$d\profile" | Out-Null
git archive --format=tar -o "$d\source.tar" $revision FastExplorer ContextMenuLibrary Directory.Build.props ':(exclude)FastExplorer/Doc'
if($LASTEXITCODE){throw 'archive'}
tar -xf "$d\source.tar" -C "$d\src"
if($LASTEXITCODE){throw 'extract'}
$f="$d\src\FastExplorer"
if($Next -and !$Baseline){
    robocopy FastExplorer $f /E /XD bin obj Doc .vs /XF *.user *.sqlite3 *.pfx /NP /NJH /NJS /NFL /NDL | Out-Null
    if($LASTEXITCODE -ge 8){throw 'copy'}
}elseif(!$Baseline){
    # Keep each measured change independently reproducible after committing.
    $model='ViewModels/Pages/ExplorerViewModel.cs'
    $original=[IO.File]::ReadAllText("$f/$model")
    $files=@('FastExplorer.csproj','Services/FileSystemService.cs','ViewModels/Pages/ExplorerViewModel.cs','ViewModels/Pages/ExplorerViewModel.Responsiveness.cs')
    if($Name -notin 'direct','ordered','search'){$files+='Controls/OverflowBreadcrumbBar.cs'}
    # The previous benchmark depends on the exact six-commit implementation.
    $sources=$files | ForEach-Object {"FastExplorer/$_"}
    git archive --format=tar -o "$d/previous.tar" 42e5e38 -- @sources
    if($LASTEXITCODE){throw 'archive previous'}
    tar -xf "$d/previous.tar" -C "$d/src"
    if($LASTEXITCODE){throw 'extract previous'}
    if($Name -in 'direct','ordered','lab','crumb','search'){
        $src=[IO.File]::ReadAllText("$f/$model")
        $from='private void AddToRecentFolders('
        $to='private int GetQuickAccessRecentFoldersMaxCount('
        $src=$src.Substring(0,$src.IndexOf($from))+$original.Substring($original.IndexOf($from),$original.IndexOf($to)-$original.IndexOf($from))+$src.Substring($src.IndexOf($to))
        [IO.File]::WriteAllText("$f/$model",$src)
    }
    if($Name -in 'direct','ordered','lab','crumb'){
        $src=[IO.File]::ReadAllText("$f/$model")
        foreach($region in @(
            @('private string _searchText','private bool _showFilesOnly'),
            @('private bool FilterItem','private void ApplyFilter')
        )){
            $start=$src.IndexOf($region[0])
            $oldStart=$original.IndexOf($region[0])
            $src=$src.Substring(0,$start)+$original.Substring($oldStart,$original.IndexOf($region[1])-$oldStart)+$src.Substring($src.IndexOf($region[1]))
        }
        [IO.File]::WriteAllText("$f/$model",$src)
    }
}
function PatchCopy($name,$a,$b){
    $file=Join-Path $f $name
    $s=[IO.File]::ReadAllText($file)
    if(!$s.Contains($a)){$a=$a.ReplaceLineEndings("`r`n")}
    if(!$s.Contains($a)){$a=$a.ReplaceLineEndings("`n")}
    if(!$s.Contains($a)){throw "$name $a"}
    [IO.File]::WriteAllText($file,$s.Replace($a,$b))
}
PatchCopy FastExplorer.csproj '..\..\wpfui' "$pwd\..\wpfui"
if($Name -eq 'direct'){
    $service="$f/Services/FileSystemService.cs"
    $source=[IO.File]::ReadAllText($service)
    $begin=$source.IndexOf('if (items.Count >= 10_000)')
    $end=$source.IndexOf('items.Sort(Compare);',$begin)
    if($begin -lt 0 -or $end -le $begin){throw 'ordered scan not found'}
    [IO.File]::WriteAllText($service,$source.Remove($begin,$end-$begin))
}
if(!$Plain){
    Get-ChildItem $f -Recurse -Filter *.cs |ForEach-Object {
        $v='Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)'
        if([IO.File]::ReadAllText($_.FullName).Contains($v)){
            $profile=if($Next){'(Environment.GetEnvironmentVariable("PERF_PROFILE") ?? throw new InvalidOperationException())'}else{'@"'+$d+'\profile"'}
            PatchCopy $_.FullName.Substring($f.Length+1) $v $profile
        }
    }
    PatchCopy Program.cs '// Before resident' 'Audit.Mark("Main"); // Before resident'
    PatchCopy Program.cs 'var app = new App();' 'Audit.Mark("app"); var app = new App(); Audit.Mark("created");'
    PatchCopy Program.cs 'app.InitializeComponent();' 'Audit.Mark("xaml"); app.InitializeComponent(); Audit.Mark("run");'
    PatchCopy App.xaml.cs 'await _host.StartAsync();' 'Audit.Mark("host"); await _host.StartAsync();'
    PatchCopy App.xaml.cs 'InitializeResident();' 'InitializeResident(); Audit.Start(this);'
    PatchCopy Views/Windows/MainWindow.xaml.cs 'InitializeComponent();' 'Audit.Mark("windowXaml"); InitializeComponent(); Audit.Mark("windowDone");'
    PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'AddToRecentFolders(path);' 'Audit.Mark("recent"); AddToRecentFolders(path); Audit.Mark("saved");'
    PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'CurrentPath = path;' '{ Audit.Mark("path"); CurrentPath = path; Audit.Mark("notified"); }'
    PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'var itemCount = itemList.Count;' 'var itemCount = itemList.Count; Audit.Mark("copied");'
    PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'bool deferInitialTags =' 'Audit.Mark("finalSort"); bool deferInitialTags ='
    PatchCopy ViewModels/Pages/ExplorerViewModel.Responsiveness.cs 'try { ((FileSystemItemCollection)Items).ReplaceSnapshot(newItems); }' 'try { Audit.Mark("reset"); ((FileSystemItemCollection)Items).ReplaceSnapshot(newItems); Audit.Mark("changed"); }'
    Copy-Item "$PSScriptRoot/../PerfAudit/Audit.cs" $f
    PatchCopy Audit.cs 'Path.Combine(root,"data"' 'Path.Combine(root,"..","..","..","audit19","data"'
    PatchCopy Audit.cs 'if(Environment.GetEnvironmentVariable("START_ONLY")=="1"){Environment.Exit(0);return;}' ''
    PatchCopy Audit.cs 'if(Environment.GetEnvironmentVariable("PASSIVE")=="1"){' '
        if(Environment.GetEnvironmentVariable("START_ONLY")=="1"){
            await Measure("firstScroll",100,"base",()=>{Grid()!.ScrollIntoView(99,0);return Task.CompletedTask;});
            await Measure("firstNav",1000,"base",()=>Nav(1000));
            Environment.Exit(0);return;
        }
        if(Environment.GetEnvironmentVariable("PASSIVE")=="1"){'
    if(!$Publish){. "$PSScriptRoot/Instrument.ps1"}
    if($Next){. "$PSScriptRoot/../PerfNext/Probe.ps1"}
}
$opts=@("$f/FastExplorer.csproj",'-c','Release','-p:NuGetAudit=false','-p:UseSharedCompilation=false',"-p:RestoreSources=$env:USERPROFILE\.nuget\packages")
if(!$Publish){
    dotnet build @opts -p:RunAnalyzers=false -o "$d\app" *> "$d\build.txt"
    Get-Content "$d\build.txt" -Tail 9
    exit $LASTEXITCODE
}
foreach($kind in $(if($Next -or $Plain -or $Name -eq 'integrated'){'default'}else{'normal','composite','single'})){
    $flags=@()
    if($Next -in 'jit','r2r'){$flags+='-p:PublishReadyToRunComposite=false'}
    if($Next -eq 'jit'){$flags+='-p:PublishReadyToRun=false'}
    if($Next -eq 'composite'){$flags+='-p:PublishReadyToRunComposite=true'}
    if($kind -ne 'default'){$flags+="-p:PublishReadyToRunComposite=$($kind -ne 'normal')"}
    if($kind -eq 'single'){
        $path=(Resolve-Path 'logs/startup-mibc-study/profiles/net10/single.mibc').Path
        "<Project><ItemGroup><PublishReadyToRunPgoFiles Include=""$path"" /></ItemGroup></Project>" | Set-Content "$d\single.targets"
        $flags+="-p:CustomAfterMicrosoftCommonTargets=$d\single.targets"
    }
    dotnet publish @opts -r win-x64 --self-contained true "-p:PublishDir=$d\$kind" "-p:IntermediateOutputPath=obj\$kind\" -v:detailed @flags *> "$d\$kind.txt"
    $code=$LASTEXITCODE
    Get-Content "$d\$kind.txt" -Tail 6
    if($code){exit $code}
    if($kind -eq 'single' -and !(Select-String -Path "$d\$kind.txt" -Pattern '\-m:.*single\.mibc')){throw 'Check Crossgen2 profile'}
}
