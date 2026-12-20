param([Parameter(Mandatory)][ValidatePattern('^[a-zA-Z0-9_]+$')][string[]]$Names,
    [ValidateSet('Boot','Daily','Watch','Nav','Extra','Stress','Passive','Search','Mix','Zip','Keys')][string]$Suite='Boot',
    [ValidatePattern('^\w+$')][string]$Series='warm',[int]$Rounds=1,[int]$Loops=5,
    [ValidateSet('original','copy','link','image','rest','read','core','managed','native')][string]$Placement='original',[switch]$Fresh,[switch]$Published)
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
$root="$pwd\logs\perfNext"
$env:PERF_DATA=(Resolve-Path logs/audit19/data).Path
$env:SUITE=$Suite
$env:LOOPS=$Loops
$env:START_ONLY=[int]($Suite -eq 'Boot')
$env:EXTRA=[int]($Suite -eq 'Extra')
$env:PASSIVE=[int]($Suite -eq 'Passive')
$env:TABS=0
for($i=0;$i -lt $Rounds;$i++){
    foreach($j in 0..($Names.Length-1)){
        $name=$Names[($i+$j)%$Names.Length]
        $dir="$root\$name"
        if(!(Test-Path "$dir\src\FastExplorer\Audit.cs")){throw 'Only isolated builds'}
        $out=(New-Item -ItemType Directory "$dir\$Suite-$Series-$i").FullName
        $env:AUDIT_ROOT=$out
        $isolate=$Fresh -or $Suite -eq 'Mix'
        $env:PERF_PROFILE=if($isolate){(New-Item -ItemType Directory "$out\empty").FullName}else{"$dir\profile"}
        $bin=if($Published -or $Suite -eq 'Boot'){"$dir\default"}else{"$dir\app"}
        if($Placement -ne 'original'){
            $target=(New-Item -ItemType Directory "$out\dist").FullName
            if($Placement -eq 'copy'){
                robocopy $bin $target /E /NJH /NJS /NP /NFL /NDL | Out-Null
                if($LASTEXITCODE -ge 8){throw 'copy'}
            }else{
                foreach($file in Get-ChildItem $bin -File -Recurse){
                    $filePath=Join-Path $target ([IO.Path]::GetRelativePath($bin,$file.FullName))
                    [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($filePath)) | Out-Null
                    $image=$file.Name -eq 'FastExplorer.r2r.dll'
                    $managed=$false
                    if($Placement -in 'native','managed' -and $file.Extension -eq '.dll'){
                        try{[void][Reflection.AssemblyName]::GetAssemblyName($file.FullName); $managed=$true}catch [BadImageFormatException]{}
                    }
                    if(($image -and $Placement -in 'image','read') -or (!$image -and $Placement -eq 'rest') -or
                        ($Placement -eq 'core' -and $file.Name -eq 'System.Private.CoreLib.dll') -or
                        ($Placement -eq 'managed' -and $managed -and !$image) -or
                        ($Placement -eq 'native' -and !$managed -and !$image)){
                        Copy-Item -LiteralPath $file.FullName -Destination $filePath
                        if($Placement -eq 'read'){
                            $stream=[IO.File]::OpenRead($filePath)
                            try{$stream.CopyTo([IO.Stream]::Null)}finally{$stream.Dispose()}
                        }
                    }else{
                        New-Item -ItemType HardLink -Path $filePath -Target $file.FullName | Out-Null
                    }
                }
            }
            $bin=$target
        }
        $start=Get-Date
        $defender=(Get-Process MsMpEng -ErrorAction SilentlyContinue).CPU
        $p=Start-Process -FilePath "$bin\FastExplorer.exe" -WorkingDirectory $out -ArgumentList """$env:PERF_DATA\100""" -WindowStyle Hidden -PassThru
        if(!$p.WaitForExit(2700000)){throw "Timeout $($p.Id)"}
        $end=(Get-Process MsMpEng -ErrorAction SilentlyContinue).CPU
        $delta=if($null -ne $end -and $null -ne $defender){[math]::Round(($end-$defender)*1000,1)}
        "$($start.ToString('o')) $Placement fresh=$isolate exit=$($p.ExitCode) defenderCpuMs=$delta" | Set-Content "$out/status.txt"
        if($p.ExitCode){Get-Content "$out/error-*.txt" -First 8;throw "$Suite $name failed"}
        "$name $Suite $Series $i $(((Get-Content "$out/run-*.tsv" -First 1) -split ' ')[-1])"
    }
}
