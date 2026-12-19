using System.Diagnostics;
using System.Diagnostics.Tracing;
using Microsoft.Diagnostics.NETCore.Client;
using Microsoft.Diagnostics.Tracing;
using Microsoft.Diagnostics.Tracing.Etlx;

var root=Path.GetFullPath("logs/audit19");
var info=new ProcessStartInfo(Path.Combine(root,@"src\FastExplorer\bin\Release\net10.0-windows10.0.22621.0\FastExplorer.exe")){
    WorkingDirectory=root, UseShellExecute=false
};
info.ArgumentList.Add(Path.Combine(root,"data","100"));
info.Environment["AUDIT_ROOT"]=root;
info.Environment["TABS"]="1";
info.Environment["EXTRA"]="0";
info.Environment["START_ONLY"]="0";
using var proc=Process.Start(info)!;
var begin=proc.StartTime;
var pid=proc.Id;
var file=Path.Combine(root,$"sample-{pid}");
var run=Path.Combine(root,$"run-{pid}.tsv");
await Task.Delay(1200);
var client=new DiagnosticsClient(pid);
using(var session=client.StartEventPipeSession(new EventPipeProvider[]{
    new("Microsoft-Windows-DotNETRuntime",EventLevel.Verbose,0x40004039),
    new("Microsoft-DotNETCore-SampleProfiler",EventLevel.Informational,0)},true,128))
using(var stream=File.Create(file+".nettrace")){
    var copy=session.EventStream.CopyToAsync(stream);
    while(!proc.HasExited && (DateTime.Now-begin).TotalSeconds<120){
        await Task.Delay(250);
        if(File.Exists(run)&&File.ReadLines(run).Count(x=>x.StartsWith("quiet\t"))>=2)break;
    }
    if(!proc.HasExited)session.Stop();
    await copy;
}
await proc.WaitForExitAsync();
using var trace=new TraceLog(TraceLog.CreateFromEventPipeDataFile(file+".nettrace",file+".etlx",new TraceLogOptions{ContinueOnError=true}));
using var writer=File.CreateText(file+".tsv");
foreach(var e in trace.Events){
    if(e.ProcessID!=pid||!e.ProviderName.Contains("SampleProfiler"))continue;
    var frames=new List<string>();
    for(var stack=e.CallStack();stack!=null;stack=stack.Caller){
        var name=stack.CodeAddress.FullMethodName;
        if(!string.IsNullOrEmpty(name))frames.Add(name.Split('(')[0]);
    }
    writer.WriteLine($"{(e.TimeStamp-begin).TotalMilliseconds:F2}\t{e.ThreadID}\t{e.PayloadValue(0)}\t{string.Join('|',frames)}");
}
