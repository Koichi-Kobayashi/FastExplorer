# Collect only measurements, diagnostics and test transcripts. Do not package app profiles or test files.
param([ValidatePattern('^[a-zA-Z0-9_-]+$')][string]$Name='measurements',[switch]$Next)
$ErrorActionPreference='Stop'
$root=if($Next){(Resolve-Path "$PSScriptRoot/../../logs/perfNext").Path}else{(Resolve-Path "$PSScriptRoot/../../logs/perf20").Path}
$path=Join-Path $root "$Name.zip"
$zip=[IO.Compression.ZipFile]::Open($path,[IO.Compression.ZipArchiveMode]::Create)
try {
    $patterns=@('*.csv','comparison.svg','*/*/run-*.tsv*','*/*/error-*.txt','*/build.txt',
        'package/evaluation.txt','package/msix.txt','start/normal.txt','start/composite.txt',
        'start/single.txt','integrated/default.txt','tests/*/*.txt','verification/*/*.txt')
    if($Next){
        $patterns=@('*.csv','comparison.svg','*/*/run-*.tsv*','*/*/status.txt','*/*/error-*.txt','*/build.txt',
            'package/evaluation.txt','package/msix.txt','io/result.txt','io-*/result.txt','cloud-selftest.txt','GuiE2E-build.txt','CloudUiStatusProbe-build.txt',
            'jit/default.txt','r2r/default.txt','composite/default.txt','shipped/default.txt','candidate/default.txt')
        foreach($test in 'prev','reader','fixed','suite','full','rechecked'){
            $patterns+="$test/*/results.txt"
            $patterns+="$test/*/*Regression*.txt"
        }
    }
    if($Next -and (Test-Path "$root/rechecked/themes2/subsets.txt")){
        foreach($file in Get-ChildItem "$root/rechecked/themes2/*.txt" -File){
            if($file.Name -match '^(subsets|properties|right-click-selection|tag-presentation)(-err)?\.txt$'){
                [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$file.FullName,"rechecked/themes2/$($file.Name)") | Out-Null
            }
        }
    }
    foreach($pattern in $patterns){
        foreach($file in Get-ChildItem -File -Path (Join-Path $root $pattern)){
            $relative=[IO.Path]::GetRelativePath($root,$file.FullName).Replace('\','/')
            if($relative -match '^(tests|verification|prev|reader|fixed|suite|full|rechecked)/' -and $file.Name -notmatch '^(results|\w+Regression(-build|-err)?)\.txt$'){continue}
            [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$file.FullName,$relative) | Out-Null
        }
    }
} finally {$zip.Dispose()}
$check=[IO.Compression.ZipFile]::OpenRead($path)
try {
    foreach($entry in $check.Entries){
        $stream=$entry.Open()
        try {$stream.CopyTo([IO.Stream]::Null)} finally {$stream.Dispose()}
    }
    "$path  $($check.Entries.Count) files"
} finally {$check.Dispose()}
