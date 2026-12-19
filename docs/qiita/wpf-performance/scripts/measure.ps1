param(
    [string] $Repository = '../FastDataGrid',
    [ValidatePattern('^[0-9a-f]{7,40}$')]
    [string] $Revision = 'e252d349e219a3c28ed422dbf464cb36939c1b56',
    [switch] $Supplement
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../../../..')).Path
$repo = (Resolve-Path $Repository).Path
$logs = Join-Path $root 'logs'
$stamp = (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [Guid]::NewGuid().ToString('N').Substring(0, 6)
$stage = Join-Path $logs "qiita-grid-$stamp"
New-Item -ItemType Directory -Path $stage | Out-Null
git -C $repo archive --format=zip "--output=$stage/source.zip" $Revision
if ($LASTEXITCODE) { throw 'git archive failed.' }
Expand-Archive -LiteralPath "$stage/source.zip" -DestinationPath $stage

if ($Supplement) {
    $source = Join-Path $stage 'benchmarks/FastDataGrid.Benchmarks/Program.cs'
    $code = [IO.File]::ReadAllText($source)
    $before = '            metrics["Visuals"] = Comparison.VisualCount(adapter.Element);'
    $after = @'
            metrics["Visuals"] = Comparison.VisualCount(adapter.Element);
            metrics["FrameworkElements"] = CountFrameworkElements(adapter.Element);
'@
    $helper = @'
    private static int CountFrameworkElements(DependencyObject root)
    {
        var count = root is FrameworkElement ? 1 : 0;
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
            count += CountFrameworkElements(VisualTreeHelper.GetChild(root, i));
        return count;
    }

'@
    $sortBefore = '            return new(metrics, intervals.ToArray(), Statistics.From(intervals), dpi.PixelsPerInchX, tier, uiaQueries);'
    $sortAfter = @'
            var sortStart = Stopwatch.GetTimestamp();
            if (fresh.Element is FastDataGrid sortable)
            {
                if (!await sortable.SortAsync(sortable.Columns[1], System.ComponentModel.ListSortDirection.Ascending))
                    throw new InvalidOperationException("Sort did not finish.");
            }
            else if (fresh.Element is System.Windows.Controls.DataGrid standard)
            {
                standard.Items.SortDescriptions.Add(new(nameof(SampleRow.Name), System.ComponentModel.ListSortDirection.Ascending));
            }
            metrics["SortToOrderMs"] = Ms(sortStart);
            await Comparison.NextFrame();
            metrics["SortToNextCallbackMs"] = Ms(sortStart);
'@
    $helperAnchor = '    private static double Ms(long start)'
    foreach ($anchor in @($before, $sortBefore, $helperAnchor)) {
        if (!$code.Contains($anchor)) { throw "Benchmark revision does not match the supplemental probe anchor." }
    }
    $code = $code.Replace($before, $after)
    $code = $code.Replace($sortBefore, $sortAfter + [Environment]::NewLine + $sortBefore)
    $code = $code.Replace($helperAnchor, $helper + [Environment]::NewLine + $helperAnchor)
    [IO.File]::WriteAllText($source, $code)
}

$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_CLI_HOME = $logs
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
$harness = Join-Path $stage 'benchmarks/FastDataGrid.Benchmarks'
$runner = Join-Path $root 'scripts/Invoke-LoggedCommand.ps1'
& $runner -Name qiita-grid-build -Command @('dotnet', 'build', "$harness/FastDataGrid.Benchmarks.csproj",
    '-c', 'Release', '-p:TargetFrameworks=net10.0-windows', '-p:NuGetAudit=false', '--disable-build-servers')
if ($LASTEXITCODE) { exit $LASTEXITCODE }

$exe = Join-Path $harness 'bin/Release/net10.0-windows/FastDataGrid.Benchmarks.exe'
$output = Join-Path $logs "qiita-grid-$stamp.json"
$trialCount = if ($Supplement) { '5' } else { '9' }
$scrollCount = if ($Supplement) { '2' } else { '60' }
& $runner -Name qiita-grid-matrix -Command @($exe, $output, '1000,10000,100000,1000000',
    $trialCount, $scrollCount, '7', 'Standard,Optimized,Fast', 'false')
if ($LASTEXITCODE) { exit $LASTEXITCODE }
Write-Output $output
