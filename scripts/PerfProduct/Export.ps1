# Collect only measurements, diagnostics and test transcripts. Do not package app profiles or test files.
param([ValidatePattern('^[a-zA-Z0-9_-]+$')][string]$Name='measurements')
$ErrorActionPreference='Stop'
$root=(Resolve-Path "$PSScriptRoot/../../logs/perf20").Path
$path=Join-Path $root "$Name.zip"
$zip=[IO.Compression.ZipFile]::Open($path,[IO.Compression.ZipArchiveMode]::Create)
try {
    $patterns=@('*.csv','comparison.svg','*/*/run-*.tsv*','*/*/error-*.txt','*/build.txt',
        'package/evaluation.txt','package/msix.txt','start/normal.txt','start/composite.txt',
        'start/single.txt','integrated/default.txt','tests/*/*.txt','verification/*/*.txt')
    foreach($pattern in $patterns){
        foreach($file in Get-ChildItem -File -Path (Join-Path $root $pattern)){
            $relative=[IO.Path]::GetRelativePath($root,$file.FullName).Replace('\','/')
            if($relative -match '^(tests|verification)/' -and $file.Name -notmatch '^(results|\w+Regression(-build|-err)?)\.txt$'){continue}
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
