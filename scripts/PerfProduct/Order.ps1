param([ValidatePattern('^order(-\w+)?$')][string]$Name='order')
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
$src=Get-Content FastExplorer/Helpers/DisplayFileNameComparer.cs -Raw
Add-Type -TypeDefinition ("#nullable enable`nusing System; using System.Collections.Generic; using System.Linq; using System.Diagnostics;"+$src+@'
public static class OrderProbe {
    public static void Run(string file){
        using var output=new System.IO.StreamWriter(file,false);
        output.WriteLine("count,shape,round,check,ms");
        var rng=new Random(500);
        Comparison<string> compare=DisplayFileNameComparer.Compare;
        foreach(int n in new[]{100,1000,10000,100000}){
            var names=Enumerable.Range(0,n).Select(i=>"項目_β_"+i.ToString("D6")+".csv").ToList();
            foreach(string shape in new[]{"ordered","mixedDigits","lastSwap","random","reverse"}){
                var rows=shape switch {
                    "mixedDigits"=>Enumerable.Range(0,n).Select(i=>"資料"+i+".csv").Order(StringComparer.Ordinal).ToList(),
                    "random"=>names.OrderBy(_=>rng.Next()).ToList(),
                    "reverse"=>names.AsEnumerable().Reverse().ToList(),
                    _=>names.ToList()
                };
                if(shape=="lastSwap")(rows[^1],rows[^2])=(rows[^2],rows[^1]);
                var reference=rows.ToList(); reference.Sort(compare);
                for(int round=0;round<=6;round++)
                for(int pass=0;pass<2;pass++){
                    bool check=(round+pass)%2==1;
                    var copy=rows.ToList();
                    var sw=Stopwatch.StartNew();
                    int i=1;
                    if(check)for(;i<copy.Count;i++){
                        System.Threading.CancellationToken.None.ThrowIfCancellationRequested();
                        if(compare(copy[i-1],copy[i])>0)break;
                    }
                    if(i<copy.Count)copy.Sort(compare);
                    sw.Stop();
                    if(!reference.SequenceEqual(copy))throw new Exception(shape);
                    output.WriteLine($"{n},{shape},{round},{check},{sw.Elapsed.TotalMilliseconds:F5}");
                }
                output.Flush();
            }
        }
    }
}
'@)
[FastExplorer.Helpers.OrderProbe]::Run("$pwd\logs\perf20\$Name.csv")
