param([string]$Root="$PSScriptRoot/../../logs/audit19/data")
$ErrorActionPreference="Stop"
if([IO.Path]::GetFullPath($Root) -ne [IO.Path]::GetFullPath("$PSScriptRoot/../../logs/audit19/data")){throw "Use logs/audit19/data"}
Add-Type @"
using System.IO;
public static class AuditFixture {
 public static void Make(string root){
 foreach(int n in new[]{100,1000,10000,100000,-10000}){
 string d=Directory.CreateDirectory(Path.Combine(root,n.ToString())).FullName;
 for(int i=0;i<System.Math.Abs(n);i++){
 string p=Path.Combine(d,"項目_β_"+i.ToString(n<0?"D":"D6")+new[]{".txt",".pdf",".cs",".csv"}[i%4]);
 if(!File.Exists(p))using(var f=new FileStream(p,FileMode.CreateNew))f.WriteByte((byte)i);
 }
 }
 }
}
"@
[AuditFixture]::Make($Root)
