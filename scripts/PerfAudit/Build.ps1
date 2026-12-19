$ErrorActionPreference='Stop'
$env:DOTNET_CLI_TELEMETRY_OPTOUT=1
$env:DOTNET_CLI_USE_MSBUILD_SERVER=0
Set-Location "$PSScriptRoot/../.."
$d="$pwd\logs\audit19"
New-Item -ItemType Directory -Force "$d\src","$d\profile" |Out-Null
git archive --format=tar -o "$d\source.tar" HEAD FastExplorer ContextMenuLibrary Directory.Build.props ':(exclude)FastExplorer/Doc'
if($LASTEXITCODE){throw 'archive'}
tar -xf "$d\source.tar" -C "$d\src"
if($LASTEXITCODE){throw 'extract'}
$f="$d\src\FastExplorer"
function PatchCopy($name,$a,$b){
 $file=Join-Path $f $name
 $s=[IO.File]::ReadAllText($file)
 if(!$s.Contains($a)){throw "$name $a"}
 [IO.File]::WriteAllText($file,$s.Replace($a,$b))
}
PatchCopy FastExplorer.csproj '..\..\wpfui' "$pwd\..\wpfui"
Get-ChildItem $f -Recurse -Filter *.cs |ForEach-Object {
 $v='Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)'
 if([IO.File]::ReadAllText($_.FullName).Contains($v)){
 PatchCopy $_.FullName.Substring($f.Length+1) $v ('@"'+$d+'\profile"')
 }
}
PatchCopy Program.cs '// Before resident' 'Audit.Mark("Main"); // Before resident'
PatchCopy Program.cs 'var app = new App();' 'Audit.Mark("app"); var app = new App(); Audit.Mark("created");'
PatchCopy Program.cs 'app.InitializeComponent();' 'Audit.Mark("xaml"); app.InitializeComponent(); Audit.Mark("run");'
PatchCopy App.xaml.cs 'await _host.StartAsync();' 'Audit.Mark("host"); await _host.StartAsync();'
PatchCopy App.xaml.cs 'InitializeResident();' 'InitializeResident(); Audit.Start(this);'
PatchCopy Views/Windows/MainWindow.xaml.cs 'InitializeComponent();' 'Audit.Mark("windowXaml"); InitializeComponent(); Audit.Mark("windowDone");'
PatchCopy Services/ApplicationHostService.cs '_navigationWindow = (' 'Audit.Mark("resolve"); _navigationWindow = ('
PatchCopy Services/FileSystemService.cs 'var items = new List<FileSystemItem>(512);' 'Audit.Mark("enum"); var items = new List<FileSystemItem>(512);'
PatchCopy Services/FileSystemService.cs 'items.Sort(static (x, y) =>' 'Audit.Mark("sort"); Comparison<FileSystemItem> cmp = static (x, y) =>'
PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'AddToRecentFolders(path);' 'Audit.Mark("recent"); AddToRecentFolders(path); Audit.Mark("saved");'
PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'CurrentPath = path;' '{ Audit.Mark("path"); CurrentPath = path; Audit.Mark("notified"); }'
PatchCopy Services/WindowSettingsService.cs 'var json = JsonSerializer.Serialize(_settings, options);' 'Audit.Mark("json"); var json = JsonSerializer.Serialize(_settings, options); Audit.Mark("write");'
PatchCopy Services/WindowSettingsService.cs 'File.Move(tempPath, _settingsFilePath, overwrite: true);' 'File.Move(tempPath, _settingsFilePath, overwrite: true); Audit.Mark("moved");'
$fss='Services/FileSystemService.cs'
$source=[IO.File]::ReadAllText("$f\$fss")
$match=[regex]::Match($source,'DisplayFileNameComparer.Compare\(x.Name, y.Name\);\s*}\);\s*return items;')
PatchCopy $fss $match.Value 'DisplayFileNameComparer.Compare(x.Name, y.Name);
            };
            if (Audit.Mode != "direct" && (Audit.Mode != "check" || !Audit.Ordered(items,cmp,cancellationToken))) items.Sort(cmp);
            Audit.Mark("sorted"); return items;'
PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'var itemCount = itemList.Count;' 'var itemCount = itemList.Count; Audit.Mark("copied");'
PatchCopy ViewModels/Pages/ExplorerViewModel.cs 'bool deferInitialTags =' 'Audit.Mark("finalSort"); bool deferInitialTags ='
PatchCopy ViewModels/Pages/ExplorerViewModel.Responsiveness.cs 'try { ((FileSystemItemCollection)Items).ReplaceSnapshot(newItems); }' 'try { Audit.Mark("reset"); ((FileSystemItemCollection)Items).ReplaceSnapshot(newItems); Audit.Mark("changed"); }'
Copy-Item "$PSScriptRoot/Audit.cs" $f
PatchCopy ViewModels/Pages/ExplorerViewModel.Responsiveness.cs 'var budget = Stopwatch.StartNew(); int count = 0;' '
                    if (Audit.Mode=="batch" && preserveView && index==0 && newItems.Count-Items.Count>=50 &&
                        existing.Count==Items.Count && retainedItems.IsSupersetOf(Items) && SelectedItems.Count==0 && SelectedItem==null)
                    {
                        var replacement=newItems.Select(next=>{
                            if (!existing.TryGetValue(next.FullPath,out var old)) return next;
                            RefreshRetainedItem(old,next);
                            return old;
                        }).ToArray();
                        Audit.Mark("batch");
                        ((FileSystemItemCollection)Items).ReplaceSnapshot(replacement);
                        return true;
                    }
                    var budget = Stopwatch.StartNew(); int count = 0;'
dotnet build "$f/FastExplorer.csproj" -c Release -p:NuGetAudit=false -p:RestoreSources="$env:USERPROFILE\.nuget\packages" -p:UseSharedCompilation=false *> "$d/build.txt"
$code=$LASTEXITCODE
Get-Content "$d/build.txt" -Tail 10
exit $code
