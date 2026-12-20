param([Parameter(Mandatory)][string[]]$Names,
      [ValidateSet('Start','Integrated','Watch','Nav','Stress','Extra','Passive','Daily','Search','Buffer','Trial')]$Suite,
      [int]$Rounds=1,[int]$Loops=5,[int]$Offset=0)
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
$env:SUITE=$Suite
$env:LOOPS=$Loops
$env:START_ONLY=[int]($Suite -in 'Start','Integrated')
$env:EXTRA=[int]($Suite -eq 'Extra')
$env:PASSIVE=[int]($Suite -eq 'Passive')
$env:TABS=0
$fixture=(Resolve-Path logs/audit19/data/100).Path
for($i=0;$i -lt $Rounds;$i++){
    foreach($j in 0..($Names.Length-1)){
        $name=$Names[($j+$i)%$Names.Length]
        if($name -notmatch '^\w+$'){throw 'Invalid variant'}
        if($Suite -eq 'Trial' -and $name -ne 'lab'){throw 'Trial requires the isolated lab build'}
        $variant=if($env:START_ONLY -eq '1'){$name}else{'app'}
        $dir=if($env:START_ONLY -eq '1'){'start'}else{$name}
        if($Suite -eq 'Integrated' -and $name -eq 'integrated'){$dir='integrated';$variant='default'}
        $app="$pwd\logs\perf20\$dir"
        $exe="$app\$variant\FastExplorer.exe"
        if(!(Test-Path "$app\src\FastExplorer\Audit.cs")){throw 'Only isolated instrumented copies are allowed'}
        $env:AUDIT_ROOT=(New-Item -ItemType Directory "$app\$Suite-$variant-$($Offset+$i)").FullName
        $proc=Start-Process -FilePath $exe -WorkingDirectory $env:AUDIT_ROOT -ArgumentList """$fixture""" -WindowStyle Hidden -PassThru
        if(!$proc.WaitForExit(1200000)){throw "Timeout $($proc.Id)"}
        "$Suite $i $name $($proc.ExitCode)"
        if($proc.ExitCode){Get-Content "$env:AUDIT_ROOT\error-*.txt";throw 'failed'}
    }
}
