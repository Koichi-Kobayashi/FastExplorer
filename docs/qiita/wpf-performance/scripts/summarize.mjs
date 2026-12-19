import { readFileSync } from 'node:fs';

const [matrixPath, supplementPath] = process.argv.slice(2);
if (!matrixPath) throw new Error('Usage: node summarize.mjs matrix.json [supplement.json]');
const matrix = JSON.parse(readFileSync(matrixPath, 'utf8'));
const supplement = supplementPath ? JSON.parse(readFileSync(supplementPath, 'utf8')) : null;
const kinds = { Standard: '標準 WPF', Optimized: '最適化 WPF', Fast: 'FastDataGrid' };
const fixed = (value, places = 2) => value.toFixed(places);
const mib = value => fixed(value / 1048576);
const span = (value, format = fixed) => [value.Min, value.Median, value.Max].map(n => format(n)).join(' / ');
const table = (header, rows) => [header, header.map(() => '---'), ...rows].map(row => '| ' + row.join(' | ') + ' |').join('\n');
const count = value => value.toLocaleString('en-US');
const prefix = ['行数', '方式'];

console.log('### 初回・差し替え・スクロール\n');
console.log(table([...prefix, '初回 ms', '新規ウィンドウ込み ms', '差し替え ms', 'スクロール要求→Rendering ms', '描画間隔 ms（最小 / 中央 / p95 / 最大）', '最大 Input 遅延 ms'], matrix.Scenarios.map(s => {
    const w = s.Warm;
    const f = s.WarmRenderMs;
    return [count(s.Rows), kinds[s.Kind], span(w.PublishedFirstToRenderCallbackMs), span(w.SourceToRenderCallbackMs),
        span(w.ReplaceToRenderCallbackMs), span(w.ScrollRequestToCallbackMs),
        [f.Min, f.Median, f.P95, f.Max].map(n => fixed(n)).join(' / '), span(w.MaxInputQueueDelayMs)];
})));
console.log('\n### 要素数・メモリ・GC\n');
console.log(table([...prefix, 'Visual', 'Private Bytes 増分 MiB', '管理割り当て MiB', 'GC後の管理ヒープ増分 MiB',
    'Gen0 / 1 / 2 回（各中央値）', 'データ準備 ms（ワーカー1回）'], matrix.Scenarios.map(s => {
    const w = s.Warm;
    return [count(s.Rows), kinds[s.Kind], w.Visuals.Median, span(w.PrivateDeltaBytes, mib),
        span(w.AllocationBytes, mib), span(w.RetainedManagedDeltaBytes, mib),
        [w.Gen0Collections.Median, w.Gen1Collections.Median, w.Gen2Collections.Median].join(' / '), fixed(s.DataPreparationMs)];
})));

if (supplement) {
    console.log('\n### 補足計測の FrameworkElement 数・名前列ソート\n');
    console.log(table([...prefix, 'FrameworkElement（中央値）', '開始→順序確定 ms', '開始→順序確定後の Rendering ms'],
        supplement.Scenarios.map(s => {
            const w = s.Warm;
            return [count(s.Rows), kinds[s.Kind], w.FrameworkElements.Median, span(w.SortToOrderMs), span(w.SortToNextCallbackMs)];
        })));
}
