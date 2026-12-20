# Run with PowerShell 7 on the same NTFS volume as the benchmark.
$ErrorActionPreference='Stop'
if(!('PerfNextSettingsReplace' -as [type])){
    Add-Type 'public static class PerfNextSettingsReplace {
        public static void Publish(string source, string target) => System.IO.File.Replace(source, target, null);
    }'
}
$dir=(New-Item -ItemType Directory "$PSScriptRoot/../../logs/perfNext/io-$([guid]::NewGuid())").FullName
foreach($share in 1,5,7){
    foreach($operation in 'move','replace'){
        $path=Join-Path $dir "$operation-$share.json"
        [IO.File]::WriteAllText($path,'before')
        [IO.File]::WriteAllText("$path.tmp",'after')
        $s=[IO.File]::Open($path,'Open','Read',[IO.FileShare]$share)
        try{
            if($operation -eq 'move'){[IO.File]::Move("$path.tmp",$path,$true)}
            else{[PerfNextSettingsReplace]::Publish("$path.tmp",$path)}
            $result="OK old=$($s.ReadByte())"
        }catch{
            $ex=$_.Exception.GetBaseException()
            $result="0x{0:X8} {1}" -f $ex.HResult,$ex.Message
        }finally{$s.Dispose()}
        "$operation $share $result" | Tee-Object -FilePath "$dir/result.txt" -Append
    }
}
