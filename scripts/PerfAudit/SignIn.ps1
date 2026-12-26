# Build an isolated instrumented copy of the working tree, including uncommitted changes.
$ErrorActionPreference='Stop'
$env:DOTNET_CLI_TELEMETRY_OPTOUT=1
Set-Location "$PSScriptRoot/../.."
$d="$pwd\logs\signin-$([guid]::NewGuid().ToString('N').Substring(0,8))"
$env:AUDIT_ROOT=$d
$f="$d\src\FastExplorer"
Write-Output $d
New-Item -ItemType Directory -Force "$d\profile\FastExplorer","$d\data\100" | Out-Null
1..100 | ForEach-Object { [IO.File]::WriteAllText("$d\data\100\$_.txt","test") }
git -c core.quotepath=false ls-files --cached --others --exclude-standard -- FastExplorer ContextMenuLibrary Directory.Build.props ':(exclude)FastExplorer/Doc' | ForEach-Object {
    if(Test-Path -LiteralPath $_ -PathType Leaf){
        $dest="$d\src\$_"
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($dest)) | Out-Null
        Copy-Item -LiteralPath $_ -Destination $dest
    }
}
function Edit-AuditCopy($file,$before,$after){
    $path="$f\$file"
    $source=[IO.File]::ReadAllText($path)
    if(!$source.Contains($before)){throw $before}
    [IO.File]::WriteAllText($path,$source.Replace($before,$after))
}
Edit-AuditCopy FastExplorer.csproj '..\..\wpfui' "$pwd\..\wpfui"
Get-ChildItem $f -Recurse -Filter *.cs | ForEach-Object {
    $key='Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)'
    if([IO.File]::ReadAllText($_.FullName).Contains($key)){
        Edit-AuditCopy $_.FullName.Substring($f.Length+1) $key ('@"'+$d+'\profile"')
    }
}
Edit-AuditCopy Program.cs 'if (SignInStartup.IsActivation(args))' '
        if (args is ["--probe"]) {
            var stamp=System.Diagnostics.Stopwatch.GetTimestamp();
            bool ok=ResidentActivation.TryForwardAsync([]).GetAwaiter().GetResult();
            File.WriteAllText(Path.Combine(Environment.GetEnvironmentVariable("AUDIT_ROOT")!, "ipc.txt"), $"{stamp} {ok}");
            Environment.Exit(ok?0:1);
        }
        if (args is ["--prewarm"] or ["--exit-hidden"])'
Edit-AuditCopy Services/ResidentWindowService.cs 'Restore(path);' 'Audit.Mark("receive"); Restore(path);'
Edit-AuditCopy App.xaml.cs 'InitializeResident();' 'InitializeResident(); if (!WaitingForFirstShow) Audit.Start(this);'
Edit-AuditCopy App.xaml.cs '                AttachStoreRestart();' '                Audit.Start(this); AttachStoreRestart();'
Edit-AuditCopy Views/Windows/MainWindow.xaml.cs '        Show();' '        Show(); Audit.Mark("show");'
$a=[IO.File]::ReadAllText("$PSScriptRoot/Audit.cs")
$a=$a.Substring(0,$a.IndexOf('        var page='))+'
        if(Environment.GetCommandLineArgs().Contains("--exit-hidden")){
            if(w.IsVisible || app.Resident?.IsResident!=true)throw new Exception("not resident");
            File.WriteAllText(Path.Combine(root,"hidden.txt"),"ready");
            app.Resident.RequestExit();
            return;
        }
        w.IsVisibleChanged+=(_,_)=>Mark("visible-"+w.IsVisible);
        var file=Path.Combine(root,$"run-{p.Id}.txt");
        void SampleNow(string key)=>File.AppendAllText(file,key+" "+string.Join(" ",Sample())+"\n");
        async Task Wake(){
            Mark("waiting");
            SampleNow("initial");
            await Task.Delay(2000);
            SampleNow("2s");
            await Task.Delay(8000);
            SampleNow("10s");
            if(app.WaitingForFirstShow){
                await Task.Delay(20000);
                SampleNow("30s");
                if(w.IsVisible || events.Any(x=>x.StartsWith("show=") || x.StartsWith("visible-True")))throw new Exception("Unexpected display");
            }
            var child=Process.Start(new ProcessStartInfo(Environment.ProcessPath!,"--probe"){UseShellExecute=false,RedirectStandardOutput=true})!;
            var result=child.WaitForExitAsync();
            lock(events)events.Add($"request={(child.StartTime-p.StartTime).TotalMilliseconds:F3}");
            await result.WaitAsync(TimeSpan.FromSeconds(5));
            var message=File.ReadAllText(Path.Combine(root,"ipc.txt")).Split();
            if(message[1]!="True")throw new Exception("IPC failed");
            lock(events)events.Add($"ipc={long.Parse(message[0])*1000d/Stopwatch.Frequency-origin:F3}");
        }
        async Task Check(){
            var limit=Now+15000;
            while(true){
                var grid=Walk(w).OfType<FastDataGrid.FastDataGrid>().FirstOrDefault(x=>x.IsVisible && x.RowCount==100);
                if(w.IsVisible && grid!=null){
                    await Frame();Mark("frame");
                    await d.InvokeAsync(()=>{},DispatcherPriority.Input);Mark("input");
                    await d.InvokeAsync(()=>{
                        if(!grid.IsEnabled || !grid.IsHitTestVisible || !grid.Focus())throw new Exception("grid focus");
                    },DispatcherPriority.Input);
                    Mark("focus");return;
                }
                if(Now>limit)throw new Exception("grid timeout");
                await Task.Delay(3);
            }
        }
        if(app.WaitingForFirstShow){
            await d.InvokeAsync(()=>{},DispatcherPriority.Background);
            if(w.IsVisible || app.Resident?.IsResident!=true)throw new Exception($"visible={w.IsVisible}, resident={app.Resident?.IsResident}");
        }else{
            Mark("shown");
            await Check();
            await Task.Delay(500);
            w.Close();
            if(app.Resident?.IsResident!=true)throw new Exception("not resident");
        }
        await Wake();
        await Check();
        File.AppendAllText(file,string.Join(" ",events)+"\n");
        app.Resident!.RequestExit();
      }catch(Exception ex){File.WriteAllText(Path.Combine(root,$"error-{p.Id}.txt"),ex+"\n"+string.Join(" ",events));Environment.Exit(1);}
    }
}'
[IO.File]::WriteAllText("$f\Audit.cs",$a)
dotnet build "$f/FastExplorer.csproj" -c Release -p:NuGetAudit=false -p:RestoreSources="$env:USERPROFILE\.nuget\packages" *> "$d/build.txt"
if($LASTEXITCODE){Get-Content "$d/build.txt" -Tail 12;exit 1}
Set-Location $d
$exe="$f\bin\Release\net10.0-windows10.0.22621.0\FastExplorer.exe"
foreach($arg in @('','--prewarm')){
    [IO.File]::WriteAllText("$d\profile\FastExplorer\window_settings.json",(@{KeepRunningInBackground=$true;TabPaths=@("$d\data\100")}|ConvertTo-Json))
    if($arg){
        $settings="$d\profile\FastExplorer\window_settings.json"
        $before=[IO.File]::ReadAllText($settings)
        & $exe --exit-hidden | Out-Null
        if($LASTEXITCODE -or !(Test-Path "$d\hidden.txt") -or $before -cne [IO.File]::ReadAllText($settings)){throw "Hidden exit failed"}
    }
    if($arg){ & $exe $arg | Out-Null }else{ & $exe | Out-Null }
    if($LASTEXITCODE){Get-ChildItem $d -Filter 'error-*.txt' | Get-Content; throw "Audit failed"}
    Get-ChildItem $d -Filter 'run-*.txt' | Get-Content
    if(@(Get-ChildItem $d -Filter 'run-*.txt').Count -ne $(if($arg){2}else{1})){throw "No activation recorded"}
}
