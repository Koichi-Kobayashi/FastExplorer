$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../../logs/audit19"
Add-Type -CompilerOptions '/optimize' -TypeDefinition @'
using System;
using System.IO;
using System.IO.Enumeration;
using System.Diagnostics;
using System.Runtime.InteropServices;
public static class AuditEnum {
 [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
 struct Data{
 public uint attr,cl,ch,al,ah,wl,wh,hi,lo,r1,r2;
 [MarshalAs(UnmanagedType.ByValTStr,SizeConst=260)] public string name;
 [MarshalAs(UnmanagedType.ByValTStr,SizeConst=14)] public string alt;
 }
 [DllImport("kernel32",CharSet=CharSet.Unicode,SetLastError=true)]static extern IntPtr FindFirstFileExW(string path,int info,out Data data,int op,IntPtr filter,int flags);
 [DllImport("kernel32",CharSet=CharSet.Unicode,SetLastError=true)]static extern bool FindNextFileW(IntPtr h,out Data d);
 [DllImport("kernel32")]static extern bool FindClose(IntPtr h);
 static long Run(string root,int test){
 long sum=0;
 if(test<2){
 foreach(var s in test==0?Directory.GetFiles(root):Directory.EnumerateFiles(root))sum+=s.Length;
 }else if(test==2){
 foreach(var f in new DirectoryInfo(root).EnumerateFileSystemInfos())
 sum+=f.FullName.Length+((FileInfo)f).Length+(long)f.Attributes+f.LastWriteTimeUtc.Ticks+f.CreationTimeUtc.Ticks;
 }else if(test==3){
 IntPtr h=FindFirstFileExW(root+@"\*",1,out var d,0,IntPtr.Zero,2);
 if(h==new IntPtr(-1))throw new IOException();
 try{
 do{if(d.name=="."||d.name=="..")continue;
 sum+=Path.Join(root,d.name).Length+((long)d.hi<<32)+d.lo+d.attr+
 DateTime.FromFileTimeUtc(((long)d.wh<<32)+d.wl).Ticks+DateTime.FromFileTimeUtc(((long)d.ch<<32)+d.cl).Ticks;
 }while(FindNextFileW(h,out d));
 if(Marshal.GetLastWin32Error()!=18)throw new IOException();
 }finally{FindClose(h);}
 }else{
 var options=new EnumerationOptions{BufferSize=test==4?16384:65536,AttributesToSkip=FileAttributes.System};
 foreach(var v in new FileSystemEnumerable<long>(root,(ref FileSystemEntry e)=>e.ToFullPath().Length+e.Length+(long)e.Attributes+e.LastWriteTimeUtc.Ticks+e.CreationTimeUtc.Ticks,options))sum+=v;
 }
 return sum;
 }
 public static void Test(string root){
 using var csv=new StreamWriter(Path.Combine(root,"enum.csv"));
 csv.WriteLine("n,round,api,ms,bytes");
 foreach(int n in new[]{100,1000,10000,100000}){
 var path=Path.Combine(root,"data",n.ToString());
 var names=new[]{"get","lazy","info","win32","16k","64k"};
 for(int i=0;i<=6;i++){
 long? meta=null;
 for(int j=0;j<6;j++){
 int t=(i+j)%6;
 long alloc=GC.GetAllocatedBytesForCurrentThread();
 long start=Stopwatch.GetTimestamp();
 var sum=Run(path,t);
 double elapsed=Stopwatch.GetElapsedTime(start).TotalMilliseconds;
 alloc=GC.GetAllocatedBytesForCurrentThread()-alloc;
 if(t>=2){meta??=sum;if(meta!=sum)throw new Exception("metadata");}
 csv.WriteLine($"{n},{i},{names[t]},{elapsed:F3},{alloc}");
 }
 }
 }
 }
}
'@
[AuditEnum]::Test("$pwd")
