# Run from a fresh logs/perfNext. Existing raw measurements must remain untouched.
[CmdletBinding()]
param([switch]$IncludeLargeZip,[switch]$Endurance)
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
$root="$pwd/logs/perfNext"
$build="$PSScriptRoot/../PerfProduct/Build.ps1"
$run="$PSScriptRoot/Run.ps1"
foreach($id in 'jit','r2r','composite','candidate','prior','release'){
    if(Test-Path "$root/$id"){throw "Existing data at $root/$id. Use a clean checkout."}
}
if(!(Test-Path 'logs/audit19/data/100000')){& "$PSScriptRoot/../PerfAudit/Fixture.ps1"}
foreach($id in 'jit','r2r','composite','candidate'){
    if($id -eq 'candidate'){& $build $id -Next default}
    else{& $build $id -Next $id -Baseline}
    if($LASTEXITCODE){throw "publish $id"}
    & $run $id Boot published
}
& $run jit,r2r,composite Boot warm -Rounds 6
& $run jit,r2r,composite Boot settings -Rounds 3 -Fresh
& $run jit,r2r,composite Boot copy -Rounds 3 -Placement copy
& $run jit,r2r,composite Boot link -Rounds 2 -Placement link
foreach($kind in 'rest','image','read','read','image','rest'){
    $i=if(Test-Path "$root/composite/Boot-${kind}1-0"){2}else{1}
    & $run composite Boot "$kind$i" -Placement $kind
}
foreach($kind in 'core','managed','native'){& $run composite Boot $kind -Placement $kind}
& $run composite,candidate Boot verify -Rounds 5
& $run candidate Boot copy -Placement copy -Rounds 2
& $build prior -Baseline -Next app
if($LASTEXITCODE){throw 'prior'}
& $build release -Next app
if($LASTEXITCODE){throw 'release'}
foreach($suite in 'Daily','Nav','Search'){
    $loops=if($suite -eq 'Daily'){10}else{4}
    & $run prior,release $suite clean -Loops $loops -Rounds 2 -Fresh
}
& $run release,prior Nav extension -Loops 6 -Rounds 2 -Fresh
& $run release Keys check -Loops 5 -Fresh
& $run release Watch fresh -Loops 6 -Fresh
& $run release Mix confirm -Loops 6 -Rounds 3 -Fresh
$env:ZIP_CASES='100:small:4'
& $run prior,release Zip paired -Rounds 2 -Fresh
$env:ZIP_CASES='100:small:2,100:deep:1,100:overwrite:1,100:encrypted:1,1:large:1,1000:small:0'
& $run prior,release Zip clean -Fresh
if($IncludeLargeZip){
    $env:ZIP_CASES='10000:small:0'
    & $run release,prior Zip scale -Fresh
}
& $run release Passive idle -Fresh
if($Endurance){& $run release Stress sustained -Loops 150 -Fresh}
node "$PSScriptRoot/Summary.mjs"
if($LASTEXITCODE){throw 'summary'}
