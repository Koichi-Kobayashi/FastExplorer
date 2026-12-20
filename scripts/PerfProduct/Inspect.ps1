param([switch]$Next)
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
$d="$pwd\logs\perf20"
if($Next){$d="$pwd\logs\perfNext"}
function Read-Image([IO.Stream]$stream,$label){
    try{
        $pe=[System.Reflection.PortableExecutable.PEReader]::new($stream)
        $dir=$pe.PEHeaders.CorHeader.ManagedNativeHeaderDirectory
        $flags='-'
        if($dir.Size -gt 0){
            $reader=$pe.GetSectionData($dir.RelativeVirtualAddress).GetReader()
            if($reader.ReadUInt32() -ne 0x00525452){throw "Invalid RTR signature $label"}
            $version="$($reader.ReadUInt16()).$($reader.ReadUInt16())"
            $flags='0x{0:X}' -f $reader.ReadUInt32()
        }
        [pscustomobject]@{file=$label;bytes=$stream.Length;version=$version;flags=$flags}
    }finally{if($pe){$pe.Dispose()};$stream.Dispose()}
}
function Read-Package($path){
    $zip=[IO.Compression.ZipFile]::OpenRead($path)
    try{
        foreach($part in $zip.Entries | Where-Object Name -in 'FastExplorer.dll','FastExplorer.r2r.dll','7z.dll','coreclr.dll'){
            $label=$path.Substring($pwd.Path.Length+1)+'/'+$part.FullName
            if($part.Name -in '7z.dll','coreclr.dll'){
                [pscustomobject]@{file=$label;bytes=$part.Length;version='native';flags='-'}
                continue
            }
            $s=$part.Open()
            $m=[IO.MemoryStream]::new()
            try{$s.CopyTo($m)}finally{$s.Dispose()}
            $m.Position=0
            Read-Image $m $label
        }
    }finally{$zip.Dispose()}
}
& {
    if($Next){
        Get-ChildItem "$d/*/default/FastExplorer*.dll" | ForEach-Object {Read-Image $_.OpenRead() ($_.Directory.Parent.Name+'/'+$_.Name)}
    }else{
        Get-ChildItem "$d/start/*/FastExplorer*.dll" | ForEach-Object {Read-Image $_.OpenRead() ($_.Directory.Name+'/'+$_.Name)}
    }
    if(Test-Path "$d/integrated/default"){
        Get-ChildItem "$d/integrated/default/FastExplorer*.dll" | ForEach-Object {Read-Image $_.OpenRead() ('integrated/'+$_.Name)}
    }
    if(Test-Path 'FastExplorer.Msix/bin/x64/Release/Upload'){
        Get-ChildItem 'FastExplorer.Msix/bin/x64/Release/Upload/*1.14.1.0_x64.msix' | ForEach-Object {Read-Package $_.FullName}
    }
    if(Test-Path "$d/package"){Get-ChildItem "$d/package" -Recurse -Filter '*_x64.msix' | ForEach-Object {Read-Package $_.FullName}}
} | Export-Csv "$d/images.csv" -NoTypeInformation
Get-Content "$d/images.csv"
