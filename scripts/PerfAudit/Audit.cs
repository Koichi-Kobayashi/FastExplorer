using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer;
internal static class Audit
{
    static readonly Process p=Process.GetCurrentProcess();
    static readonly string root=Environment.GetEnvironmentVariable("AUDIT_ROOT")!;
    static readonly List<string> events=new();
    static double Now=>Stopwatch.GetTimestamp()*1000d/Stopwatch.Frequency;
    static readonly double origin=Now-(DateTime.Now-p.StartTime).TotalMilliseconds;
    public static string Mode="base";
    public static void Mark(string key){lock(events) events.Add($"{key}={Now-origin:F3}");}
    public static bool Ordered(List<FileSystemItem> a,Comparison<FileSystemItem> cmp,CancellationToken ct){
        for(int i=1;i<a.Count;i++){
            ct.ThrowIfCancellationRequested();
            if(cmp(a[i-1],a[i])>0)return false;
        }
        return true;
    }
    [DllImport("kernel32")] static extern bool GetProcessIoCounters(IntPtr h,[Out]long[] values);
    [DllImport("kernel32")] static extern uint GetCurrentThreadId();
    [DllImport("kernel32")] static extern IntPtr OpenThread(int rights,bool inherit,int id);
    [DllImport("kernel32")] static extern int GetThreadDescription(IntPtr thread,out IntPtr name);
    [DllImport("kernel32")] static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32")] static extern IntPtr LocalFree(IntPtr ptr);
    static string ThreadName(int id){
        var h=OpenThread(0x800,false,id);
        try{
            if(h==IntPtr.Zero||GetThreadDescription(h,out var s)<0)return "?";
            try{return Marshal.PtrToStringUni(s)??"";}finally{LocalFree(s);}
        }finally{if(h!=IntPtr.Zero)CloseHandle(h);}
    }
    [DllImport("user32")] static extern int GetGuiResources(IntPtr h,int type);
    static long[] Sample(){
        p.Refresh();
        var io=new long[6];GetProcessIoCounters(p.Handle,io);
        var ui=p.Threads.Cast<ProcessThread>().First(x=>x.Id==GetCurrentThreadId());
        return [p.TotalProcessorTime.Ticks,ui.TotalProcessorTime.Ticks,GC.GetTotalAllocatedBytes(),GC.CollectionCount(0),GC.CollectionCount(1),GC.CollectionCount(2),Monitor.LockContentionCount,io[0],io[3],io[4],p.WorkingSet64,p.PrivateMemorySize64,GC.GetTotalMemory(false),p.HandleCount,p.Threads.Count,GetGuiResources(p.Handle,0),GC.GetGCMemoryInfo().GenerationInfo[3].SizeAfterBytes];
    }
    static IEnumerable<DependencyObject> Walk(DependencyObject w){
        yield return w;
        for(int i=0;i<VisualTreeHelper.GetChildrenCount(w);i++)
            foreach(var x in Walk(VisualTreeHelper.GetChild(w,i)))yield return x;
    }
    static Task Frame(){
        var t=new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        void Render(object? s,EventArgs e){CompositionTarget.Rendering-=Render;t.TrySetResult();}
        CompositionTarget.Rendering+=Render;return t.Task.WaitAsync(TimeSpan.FromSeconds(10));
    }
    public static async void Start(App app){
      try{
        Mark("hosted");
        var w=app.MainWindow;
        var d=w.Dispatcher;
        var page=(ExplorerPageViewModel)App.Services.GetService(typeof(ExplorerPageViewModel))!;
        var file=Path.Combine(root,$"run-{p.Id}.tsv");
        string Dir(int n)=>Path.GetFullPath(Path.Combine(root,"data",n.ToString()));
        FastDataGrid.FastDataGrid? Grid()=>Walk(w).OfType<FastDataGrid.FastDataGrid>().FirstOrDefault(x=>x.IsVisible);
        async Task Ready(int n){
            double start=Now;
            while(Grid()?.RowCount!=n){
                if(Now-start>45000)throw new Exception($"row count {Grid()?.RowCount} expected {n} {page.SelectedTab?.CurrentPath}");
                await Task.Delay(10);
            }
        }
        await Ready(100);
        await Frame(); Mark("frame");await d.InvokeAsync(()=>{},DispatcherPriority.Input);Mark("input");
        File.WriteAllText(file,string.Join(" ",events)+"\n");
        if(Environment.GetEnvironmentVariable("START_ONLY")=="1"){Environment.Exit(0);return;}
        await Task.Delay(600);
        File.AppendAllText(file,"op\tn\tmode\tround\tms\tmaxInput\tcpuTicks\tuiTicks\talloc\tg0\tg1\tg2\tcontention\treads\treadBytes\twriteBytes\tws\tpriv\theap\thandles\tthreads\tgdi\tloh\tmarks\n");
        int round=0;
        async Task Measure(string op,int n,string mode,Func<Task> action,bool frame=true){
            await Task.Delay(60);
            var before=Sample();
            double worst=0;
            int queued=0;
            using var timer=new Timer(_=>{
                if(Interlocked.Exchange(ref queued,1)!=0)return;
                double post=Now;
                d.InvokeAsync(()=>{worst=Math.Max(worst,Now-post);Volatile.Write(ref queued,0);},DispatcherPriority.Input);
            },null,op=="quiet"?Timeout.Infinite:0,8);
            lock(events)events.Clear();
            Mode=mode;
            var start=Now;Mark("start");
            await action();Mark("done");
            Mode="base";
            if(frame)await Frame();
            Mark("frame");
            await d.InvokeAsync(()=>{},DispatcherPriority.Input);
            var elapsed=Now-start;
            var after=Sample();
            for(int i=0;i<10;i++)after[i]-=before[i];
            lock(events)File.AppendAllText(file,$"{op}\t{n}\t{mode}\t{round}\t{elapsed:F3}\t{worst:F3}\t"+string.Join("\t",after)+"\t"+string.Join(" ",events)+"\n");
        }
        var vm=page.SelectedTab!.ViewModel;
        if(Environment.GetEnvironmentVariable("PASSIVE")=="1"){
            await Nav(1000);
            var initial=page.SelectedTab!;
            for(round=0;round<=8;round++){
                foreach(var mode in round%2==0?new[]{"base","late"}:new[]{"late","base"}){
                    await Measure("passive",100,mode,async()=>{
                        if(mode=="base")page.OpenFolderInNewTab(Dir(100),initial);
                        else if(!(await page.TryOpenFavoriteInNewTabAsync(Dir(100))).Opened)throw new IOException();
                        var target=page.SelectedTab!.ViewModel;
                        double limit=Now+10000;
                        while(target.Items.Count!=100){
                            if(Now>limit)throw new TimeoutException();
                            await Task.Delay(10);
                        }
                    });
                    if(Grid()?.RowCount!=100 || page.SelectedTab!.CurrentPath!=Dir(100))throw new IOException("tab");
                    await Task.Delay(300);
                    var added=page.SelectedTab;
                    page.SelectedTab=initial;await Ready(1000);
                    page.CloseTabCommand.Execute(added);
                    await Task.Delay(250);
                }
            }
            ((WindowSettingsService)App.Services.GetService(typeof(WindowSettingsService))!).GetSettings().KeepRunningInBackground=true;
            if(!app.Resident!.TryHide())throw new Exception("hide");
            for(round=1;round<=6;round++){
                p.Refresh();
                var old=p.Threads.Cast<ProcessThread>().ToDictionary(t=>t.Id,t=>t.TotalProcessorTime.TotalMilliseconds);
                await Measure("quiet",0,"base",()=>Task.Delay(5000),false);
                p.Refresh();
                foreach(ProcessThread t in p.Threads){
                    double used=t.TotalProcessorTime.TotalMilliseconds-old.GetValueOrDefault(t.Id);
                    if(used>=40)File.AppendAllText(file+".threads",$"{round} {t.Id} {used} {ThreadName(t.Id)}\n");
                }
            }
            app.Resident.Restore();
            File.AppendAllText(file,"OK\n");
            Environment.Exit(0);
        }
        async Task Nav(int n){
            if(!await vm.TryNavigateToPathAsync(Dir(n)))throw new Exception("nav");
            await Ready(Math.Abs(n));
        }
        if(Environment.GetEnvironmentVariable("TABS")=="1"){
            await Nav(1000);
            var initial=page.SelectedTab!;
            async Task Open(string mode){
                if(mode=="base")page.OpenFolderInNewTab(Dir(100),initial);
                else if(!(await page.TryOpenFavoriteInNewTabAsync(Dir(100))).Opened)throw new IOException();
                await Ready(100);
                if(page.SelectedTab?.ViewModel.CurrentPath!=Dir(100))throw new IOException();
            }
            for(round=0;round<=8;round++){
                foreach(var mode in round%2==0?new[]{"base","late"}:new[]{"late","base"}){
                    await Measure("tab",100,mode,()=>Open(mode));
                    await Task.Delay(300);
                    var added=page.SelectedTab;
                    page.SelectedTab=initial;await Ready(1000);
                    page.CloseTabCommand.Execute(added);
                    await Task.Delay(250);
                }
            }
            for(int i=1;i<=12;i++){
                await Open("late");
                await Task.Delay(200);
                if(i is 1 or 6 or 12){
                    await Measure("retained",i,"base",async()=>{page.SelectedTab=initial;await Ready(1000);});
                }
            }
            foreach(var tab in page.Tabs.ToArray())if(tab!=initial)page.CloseTabCommand.Execute(tab);
            await Task.Delay(1800);
            ((WindowSettingsService)App.Services.GetService(typeof(WindowSettingsService))!).GetSettings().KeepRunningInBackground=true;
            for(round=1;round<=3;round++){
                if(!app.Resident!.TryHide())throw new Exception("hide");
                await Task.Delay(1500);
                await Measure("quiet",0,"base",()=>Task.Delay(5000),false);
                await Measure("resume",0,"base",()=>{app.Resident.Restore();return Task.CompletedTask;});
            }
            File.AppendAllText(file,"OK\n");
            Environment.Exit(0);
        }
        if(Environment.GetEnvironmentVariable("EXTRA")=="1"){
            for(round=0;round<=5;round++){
                await Measure("nav",1000,"base",()=>Nav(1000));
                await Measure("back",100,"base",async()=>{await vm.NavigateToParentCommand.ExecuteAsync(null);await Ready(100);});
                await Measure("forward",1000,"base",async()=>{await vm.NavigateForwardCommand.ExecuteAsync(null);await Ready(1000);});
                await Measure("parent",5,"base",async()=>{await vm.NavigateToParentDirectoryCommand.ExecuteAsync(null);await Ready(5);});
                await Nav(100);
            }
            await Nav(100000);
            await vm.PendingInitialTags;
            for(round=0;round<=5;round++){
                await Measure("search",100000,"base",async()=>{vm.SearchText="099999.csv";await Ready(1);});
                await Measure("clear",100000,"base",async()=>{vm.SearchText="";await Ready(100000);});
            }
            await Nav(100);
            var fs=new FileSystemService();
            for(round=0;round<=3;round++){
                var area=Directory.CreateDirectory(Path.Combine(root,Guid.NewGuid().ToString("N"))).FullName;
                var src=Directory.CreateDirectory(Path.Combine(area,"src")).FullName;
                var dest=Directory.CreateDirectory(Path.Combine(area,"dest")).FullName;
                for(int j=0;j<100;j++)File.WriteAllBytes(Path.Combine(src,$"日本語{j}.txt"),new byte[4096]);
                var clone=Path.Combine(dest,"src");
                await Measure("copy",100,"base",async()=>{if(!await fs.CopyItemAsync(src,dest)||Directory.GetFiles(clone).Length!=100)throw new IOException();},false);
                await Measure("rename",100,"base",async()=>{if(!await Task.Run(()=>fs.RenameItem(clone,"copy")))throw new IOException();},false);
                clone=Path.Combine(dest,"copy");
                await Measure("move",100,"base",async()=>{if(!await fs.MoveItemAsync(clone,area))throw new IOException();},false);
                string zip="";
                await Measure("zip",100,"base",async()=>{zip=await Task.Run(()=>ArchiveCreation.Create([src],new("audit",ArchiveCreation.Format.Zip)).Single());},false);
                await Measure("extract",100,"base",async()=>{
                    if(!await Task.Run(()=>ShellContextMenu.FilesContextMenuWrapper.ExtractArchiveForMode(zip,ShellContextMenu.FilesContextMenuWrapper.ExtractionMode.Here,dest,true,null,_=>false,default,null).Success)
                       ||Directory.GetFiles(dest,"*",SearchOption.AllDirectories).Length!=100)throw new IOException();
                },false);
                DeletionPlan? plan=null;
                await Measure("capture",100,"base",async()=>{plan=await Task.Run(()=>DeletionPlan.Capture(Path.Combine(area,"copy")));},false);
                await Measure("delete",100,"base",()=>Task.Run(()=>plan!.Delete()),false);
                if(Directory.Exists(Path.Combine(area,"copy")))throw new IOException();
                foreach(var mode in round%2==0?new[]{"base","batch"}:new[]{"batch","base"}){
                    var watched=Directory.CreateDirectory(Path.Combine(area,Guid.NewGuid().ToString("N"))).FullName;
                    for(int j=0;j<100;j++)File.WriteAllText(Path.Combine(watched,$"日本語{j}.txt"),"test");
                    if(!await vm.TryNavigateToPathAsync(watched))throw new IOException();
                    await Task.Delay(600);
                    await Measure("burst",100,mode,async()=>{
                        await Task.Run(()=>{for(int j=0;j<100;j++)File.WriteAllText(Path.Combine(watched,$"追加{j}.txt"),"test");});
                        Mark("written");await Ready(200);
                    });
                    if(!vm.Items.Select(x=>x.FullPath).SequenceEqual(fs.GetItems(watched).Select(x=>x.FullPath)))throw new Exception("watcher order");
                    await Nav(100);
                }
            }
            File.AppendAllText(file,"OK\n");
            Environment.Exit(0);
        }
        var expected=new Dictionary<(int,string),string[]>();
        foreach(string col in new[]{"Name","Size"}){
            if(col=="Size"){vm.SortByColumn(col);await vm.PendingSort;}
            for(round=0;round<=5;round++)
            foreach(int n in new[]{1000,100,-10000,10000,100000}){
                var pair=new[]{"base",col=="Name"?"check":"direct"};
                if(round%2==1)Array.Reverse(pair);
                foreach(string mode in pair){
                    await Nav(n==100?1000:100);
                    await vm.PendingInitialTags;
                    await Measure(col,n,mode,()=>Nav(n));
                    await vm.PendingInitialTags;
                    var names=vm.Items.Select(x=>x.FullPath).ToArray();
                    if(expected.TryGetValue((n,col),out var prev)){
                        if(!names.SequenceEqual(prev))throw new Exception("order");
                    }else expected[(n,col)]=names;
                }
            }
        }
        await Nav(1000);
        for(round=0;round<6;round++){
            await Measure("scroll",1000,"base",()=>{Grid()!.ScrollIntoView(round%2==0?999:0,0);return Task.CompletedTask;});
            await Measure("sort",1000,"base",async()=>{vm.SortByColumn("Name");await vm.PendingSort;});
            var tab=page.SelectedTab;
            await Measure("new",100,"base",async()=>{page.OpenFolderInNewTab(Dir(100),tab);await Ready(100);});
            var added=page.SelectedTab;
            await Measure("switch",1000,"base",async()=>{page.SelectedTab=tab;await Ready(1000);});
            await Measure("close",100,"base",()=>{page.CloseTabCommand.Execute(added);return Task.CompletedTask;});
            for(int i=0;i<2;i++)await Measure(i==0?"split":"join",1000,"base",()=>{page.ToggleSplitPaneCommand.Execute(null);return Task.CompletedTask;});
        }
        ((WindowSettingsService)App.Services.GetService(typeof(WindowSettingsService))!).GetSettings().KeepRunningInBackground=true;
        for(round=0;round<3;round++){
            if(!app.Resident!.TryHide())throw new Exception("hide");
            await Task.Delay(900);
            await Measure("idle",0,"base",()=>Task.Delay(3000),false);
            await Measure("restore",0,"base",()=>{app.Resident.Restore();return Task.CompletedTask;});
        }
        File.AppendAllText(file,"OK\n");
        Environment.Exit(0);
      }catch(Exception ex){File.WriteAllText(Path.Combine(root,$"error-{p.Id}.txt"),ex.ToString());Environment.Exit(1);}
    }
}
