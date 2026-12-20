# Run only after builds, packaging and regression tests exit. Each launch gets its own run directory.
param([int]$Series=2,[int]$CrumbSeries=1)
$ErrorActionPreference='Stop'
Set-Location "$PSScriptRoot/../.."
foreach($suite in 'Nav','Search','Daily','Extra'){
    $loops=if($suite -eq 'Nav'){5}elseif($suite -eq 'Daily'){12}else{8}
    $names=if($suite -in 'Nav','Daily'){'final','before'}else{'before','final'}
    & "$PSScriptRoot/Run.ps1" $names $suite -Loops $loops -Offset $Series
}
& "$PSScriptRoot/Run.ps1" crumb,ordered Daily -Loops 12 -Offset $CrumbSeries
node "$PSScriptRoot/Summary.mjs"
if($LASTEXITCODE){throw 'summary'}
node "$PSScriptRoot/Chart.mjs"
if($LASTEXITCODE){throw 'chart'}
