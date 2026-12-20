# Insert diagnostics only in a disposable build under logs.
PatchCopy Audit.cs 'File.WriteAllText(file,string.Join(" ",events)+"\n");' '
        var boot=string.Join(" ",events);
        File.WriteAllText(file,boot+"\n");
        var sample=Sample();
        File.WriteAllText(file+".boot",string.Join("\t",sample)+"\t"+System.Runtime.JitInfo.GetCompiledMethodCount()+"\t"+System.Runtime.JitInfo.GetCompilationTime().TotalMilliseconds+"\t"+AppDomain.CurrentDomain.GetAssemblies().Length+"\t"+Walk(w).Count()+"\n");'
PatchCopy App.xaml.cs 'InitializeResident(); Audit.Start(this);' 'InitializeResident(); Audit.Start(this);'
PatchCopy Audit.cs 'await Ready(100);' 'await Ready(100);Mark("visibleRows");'
PatchCopy Audit.cs 'Path.Combine(root,"..","..","..","audit19","data"' 'Path.Combine(Environment.GetEnvironmentVariable("PERF_DATA")!'
if(!$Publish){. "$PSScriptRoot/../PerfNext/Operations.ps1"}
