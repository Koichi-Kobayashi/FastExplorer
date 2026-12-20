PatchCopy 'Views/Pages/ExplorerPage.FastDataGrid.cs' 'var result = new FastGrid' 'Audit.Mark("gridCreated"); var result = new FastGrid'
PatchCopy 'ViewModels/Pages/ExplorerPageViewModel.cs' 'try { ToggleSplitPaneCore(); }' 'try { Audit.Mark("toggle"); ToggleSplitPaneCore(); Audit.Mark("toggled"); }'
PatchCopy Audit.cs 'var vm=page.SelectedTab!.ViewModel;' ((Get-Content "$PSScriptRoot/../PerfNext/Diagnostics.cs.txt" -Raw)+'')
PatchCopy Audit.cs 'var before=Sample();' 'var before=Sample(); longest=0; priority="none"; operations=0; layoutUpdates=0;'
PatchCopy Audit.cs 'var after=Sample();' '
            var after=Sample();
            var memory=GC.GetGCMemoryInfo();
            var stats=string.Join("\t",op,n,mode,round,elapsed,longest,priority,operations,layoutUpdates,memory.TotalCommittedBytes,memory.FragmentedBytes,GC.GetTotalPauseDuration().TotalMilliseconds,System.Runtime.JitInfo.GetCompiledMethodCount());
            File.AppendAllText(file+".ui",stats+"\n");'
PatchCopy Audit.cs 'int round=0;' '
        int round=0;
        double longest=0;
        string priority="none";
        int operations=0,layoutUpdates=0;
        var stack=new Stack<double>();
        w.LayoutUpdated+=(_,_)=>layoutUpdates++;
        d.Hooks.OperationStarted+=(_,_)=>stack.Push(Now);
        d.Hooks.OperationCompleted+=(_,e)=>{
            if(!stack.TryPop(out var started))return;
            operations++;
            double duration=Now-started;
            if(duration>longest){longest=duration;priority=e.Operation.Priority.ToString();}
        };'
# Keep hashing / disk comparisons outside the elapsed interval.
PatchCopy Audit.cs 'if(!vm.Items.Contains(keep))throw new Exception("identity");' '
                if(!vm.Items.Contains(keep))throw new Exception("identity");
                VerifyFolder(folder);'
PatchCopy Audit.cs 'Mark("written");await Ready(200);await WaitIdle();' 'Mark("written");await Ready(200);await WaitIdle();'
PatchCopy Audit.cs 'await Measure("remove",100,"base",async()=>{' 'VerifyFolder(folder);await Measure("remove",100,"base",async()=>{'
PatchCopy Audit.cs 'if(!vm.Items.Select(x=>x.FullPath).SequenceEqual(fs.GetItems(watched)' 'VerifyFolder(watched);if(!vm.Items.Select(x=>x.FullPath).SequenceEqual(fs.GetItems(watched)'
