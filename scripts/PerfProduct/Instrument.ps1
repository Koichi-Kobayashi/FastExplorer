$vm='ViewModels/Pages/ExplorerViewModel.cs'
PatchCopy $vm 'await Refresh(showProgressRing: false);' 'Audit.Mark("refresh"); await Refresh(showProgressRing: false); Audit.Mark("refreshed");'
PatchCopy $vm 'var itemCount = itemList.Count;' 'var itemCount = itemList.Count; Audit.Mark($"rows{itemCount}");'
PatchCopy $vm 'CloudStatusCache.Shared.Invalidate(e.FullPath);' 'Audit.WatchEvent(); CloudStatusCache.Shared.Invalidate(e.FullPath);'
PatchCopy $vm '// エラーが発生した場合、FileSystemWatcherを再初期化する' 'Audit.Mark("watchError");'
PatchCopy Audit.cs 'static readonly Process p=' '
    static int changes;
    public static void WatchEvent(){if(Interlocked.Increment(ref changes)%25==1)Mark($"change{changes}");}
    static readonly Process p='
PatchCopy Audit.cs 'if(Environment.GetEnvironmentVariable("PASSIVE")=="1"){' ((Get-Content "$PSScriptRoot/Suites.cs.txt" -Raw)+' if(Environment.GetEnvironmentVariable("PASSIVE")=="1"){')
PatchCopy Audit.cs 'var watched=Directory.CreateDirectory(Path.Combine(area,Guid.NewGuid().ToString("N"))).FullName;' '
                    var watched=mode=="base"?src:Directory.CreateDirectory(Path.Combine(area,Guid.NewGuid().ToString("N"))).FullName;'
PatchCopy Audit.cs 'if(Now-start>45000)throw' 'if(Now-start>10000){lock(events)File.AppendAllText(file,$"timeout {page.SelectedTab?.ViewModel.Items.Count} {page.SelectedTab?.ViewModel.FilteredItemsView?.Cast<object>().Count()} {Grid()?.RowCount} "+string.Join(" ",events)+"\n");} if(Now-start>10000)throw'
PatchCopy Audit.cs '            app.Resident.Restore();' '            await Measure("resumeFrame",0,"base",()=>{app.Resident.Restore();return Task.CompletedTask;});'
$bar='Controls/OverflowBreadcrumbBar.cs'
PatchCopy $bar 'var button = MakeButton();' 'Audit.Mark("crumb"); var button = MakeButton();'
PatchCopy $bar 'var widths = new List<double>' 'Audit.Mark("measure"); var widths = new List<double>'
PatchCopy $bar 'return new Size(_layout.Sum' 'Audit.Mark("measured"); return new Size(_layout.Sum'
PatchCopy Audit.cs 'var after=Sample();' 'var after=Sample(); if(op is "new" or "split" or "join" or "close")Mark($"tree{Walk(w).Count()}");'
if(Test-Path "$PSScriptRoot/Zip.ps1"){. "$PSScriptRoot/Zip.ps1"}
PatchCopy $bar 'double x = 0;' 'Audit.Mark("arrange"); double x = 0;'
PatchCopy $bar 'return finalSize;' 'Audit.Mark("arranged"); return finalSize;'
if($Name -eq 'lab'){. "$PSScriptRoot/Trials.ps1"}
