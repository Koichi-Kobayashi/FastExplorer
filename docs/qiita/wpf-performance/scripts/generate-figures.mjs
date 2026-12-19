import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const images = fileURLToPath(new URL('../images/', import.meta.url));
const colors = { wpf: '#e8eff7', winui: '#e1eeff', fast: '#daf1e5', gray: '#eef1f4', new: '#c4ecd4' };
const ink = '#193049';
const green = '#16734b';
const blueGray = '#607992';
const blue = '#385d96';
const escape = value => String(value).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
const rect = (x, y, w, h, fill, r = 10) => `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${r}" fill="${fill}"/>`;
const text = (x, y, value, size = 24, weight = 400, align = 'start') =>
    `<text x="${x}" y="${y}" font-size="${size}" font-weight="${weight}" text-anchor="${align}">${escape(value)}</text>`;
const lines = (x, y, values, size = 24, gap = 32, align = 'start') =>
    values.map((value, i) => text(x, y + gap * i, value, size, 400, align)).join('');
const box = (x, y, w, h, values, fill = colors.gray, size = 24) =>
    rect(x, y, w, h, fill) + lines(x + w / 2, y + (h - (values.length - 1) * (size + 7)) / 2 + size / 3,
        values, size, size + 7, 'middle');
const arrow = (x, y, endX, endY) =>
    `<path d="M${x} ${y} L${endX} ${endY}" stroke="#718398" stroke-width="2.5" marker-end="url(#arrow)"/>`;
const note = (y, value) => text(30, y, value, 21);
const imagePaths = [];
function save(name, title, description, height, content) {
    const svgPath = path.join(images, name + '.svg');
    writeFileSync(svgPath, `<svg xmlns="http://www.w3.org/2000/svg" width="800" height="${height}" viewBox="0 0 800 ${height}" role="img" aria-labelledby="title desc">
<title id="title">${escape(title)}</title><desc id="desc">${escape(description)}</desc>
<defs><marker id="arrow" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto"><path d="M0 0 L8 4 L0 8Z" fill="#718398"/></marker></defs>
${rect(0, 0, 800, height, 'white', 0)}
<g font-family="Meiryo, Yu Gothic, sans-serif" fill="${ink}">
${text(30, 55, title, 33, 700)}
${content}
</g></svg>\n`);
    imagePaths.push(svgPath);
}

save('visual-tree-comparison', '可視セルを描くまで', '標準の行・セルの要素階層と、FastDataGrid の描画面を比較する概念図。', 605,
    box(30, 79, 354, 52, ['標準 WPF DataGrid'], colors.wpf)
    + box(416, 79, 354, 52, ['FastDataGrid'], colors.fast)
    + arrow(207, 132, 207, 153)
    + arrow(593, 132, 593, 153)
    + rect(30, 158, 354, 200, colors.wpf)
    + text(51, 193, '可視行・セルの要素階層', 24, 700)
    + ['DataGridRow', 'DataGridCell', 'ContentPresenter', 'TextBlock'].map((label, i) => {
        const x = 51 + i * 22;
        const y = 230 + i * 34;
        const branch = i === 0 ? '' : `<path d="M${x - 14} ${y - 27} v20 h10" fill="none" stroke="${blueGray}" stroke-width="2"/>`;
        return branch + text(x, y, label, 23);
    }).join('')
    + arrow(207, 361, 207, 383)
    + box(30, 387, 354, 73, ['セルの表示要素に値を反映し', '要素のレイアウトを行う'], colors.wpf, 22)
    + box(416, 158, 354, 58, ['ScrollViewer → GridSurface'], colors.fast, 21)
    + arrow(593, 219, 593, 239)
    + rect(416, 244, 354, 114, colors.fast)
    + text(593, 281, '1つの描画面で座標を計算', 24, 700, 'middle')
    + lines(593, 315, ['OnRender で文字・画像の', '描画命令をまとめて渡す'], 22, 29, 'middle')
    + arrow(207, 464, 207, 493)
    + lines(448, 409, ['セルごとの表示要素の', '生成・配置を省略'], 21, 28)
    + arrow(728, 362, 728, 493)
    + box(30, 498, 740, 50, ['WPF 描画基盤'], colors.gray, 25)
    + note(581, '概念図。中間パネルやヘッダーなどを省略。'));

save('ui-element-comparison', '50行 × 10列の本文要素', '標準の3種類の要素を数えた概算。FastDataGrid は描画面を使う。', 405,
    text(30, 112, '標準 WPF DataGrid', 26, 700)
    + [ ['DataGridRow', '50'], ['DataGridCell', '500'], ['TextBlock', '500'] ].map(([label, number], i) =>
        box(30 + i * 188, 135, 173, 78, [label, number], colors.wpf, 21)).join('')
    + box(597, 135, 173, 78, ['小計', '1,050'], colors.wpf, 21)
    + text(30, 275, 'FastDataGrid', 26, 700)
    + box(30, 294, 740, 56, ['行・セル・TextBlock は各0。本文の描画面は1。'], colors.fast, 23)
    + note(385, '概算。ヘッダー、ScrollViewer、装飾、編集要素は集計外。'));

save('binding-comparison', '値を表示するまでの経路', 'WPF、WinUI 3、FastDataGrid のビルド時と実行時。', 534,
    [ ['WPF Binding', colors.wpf, ['XAML → BAML', 'パスは設定として保持'], ['型に応じて解決', '式が値と通知を管理'], ['TextBlock']],
      ['WinUI 3 x:Bind', colors.winui, ['型を検査', 'アクセスコード生成'], ['生成コードが値取得', '必要に応じて通知'], ['表示要素']],
      ['FastDataGrid', colors.fast, ['XAML → BAML', 'パスは設定として保持'], ['記述子をキャッシュ', 'GetValue で値を取得'], ['変換 → 描画命令']]
    ].map(([title, fill, build, run, display], i) => {
        const x = 30 + i * 250;
        return box(x, 84, 240, 53, [title], fill, 23)
            + box(x, 182, 240, 72, build, fill, 21)
            + box(x, 307, 240, 77, run, fill, 21)
            + arrow(x + 120, 386, x + 120, 412)
            + box(x, 415, 240, 55, display, fill, 22);
    }).join('') + text(30, 170, 'ビルド時', 21, 700) + text(30, 293, '実行時', 21, 700)
    + note(508, 'FastDataGrid の図は本文表示。XAML アクセサー生成は設計案。'));

let virtual = '';
for (let row = 0; row < 7; row++) {
    for (let col = 0; col < 8; col++) {
        const inView = row >= 2 && row <= 4 && col >= 2 && col <= 5;
        virtual += rect(35 + col * 56, 125 + row * 42, 51, 37, inView ? colors.new : colors.gray, 4);
    }
}
save('virtualization', 'FastDataGrid の描画範囲', '概念図。100万行から縦横のビューポートとの交差部分を選ぶ。', 480,
    virtual + rect(144, 206, 227, 127, 'none', 7).replace('/>', ' stroke="#16734b" stroke-width="3"/>')
    + text(35, 104, '行 × 列  （一部を模式化）', 23)
    + lines(502, 176, ['データ総件数', '1,000,000行'], 25, 37)
    + arrow(522, 226, 522, 275)
    + lines(502, 314, ['緑が描画対象', '可視行 × 可視列'], 25, 36)
    + note(451, '可視範囲は縦オフセット・行高と、左右の列境界から求める。'));

save('scroll-rendering', '縦スクロールで行描画を再利用', '1行ぶん進むと2行を再利用し、1行を追加し、1行を破棄する例。', 442,
    text(64, 118, 'スクロール前', 25, 700) + text(472, 118, '1行進んだ後', 25, 700)
    + box(64, 145, 265, 51, ['行10'], colors.gray)
    + box(64, 208, 265, 51, ['行11'], colors.fast)
    + box(64, 271, 265, 51, ['行12'], colors.fast)
    + box(472, 145, 263, 51, ['行11'], colors.fast)
    + box(472, 208, 263, 51, ['行12'], colors.fast)
    + box(472, 271, 263, 51, ['行13'], colors.new)
    + arrow(332, 233, 467, 171) + arrow(332, 296, 467, 234)
    + box(35, 358, 230, 49, ['対象外・破棄'], colors.gray, 21)
    + box(285, 358, 230, 49, ['共通部分・再利用'], colors.fast, 21)
    + box(535, 358, 230, 49, ['進入・新規に描画'], colors.new, 21));

save('architecture', 'FastDataGrid の内部構成', '表示の主経路、描画キャッシュ、選択と入力、UI Automation の関係。', 505,
    [ ['ItemsSource／索引付きアクセス', 'ソート結果・行順管理'], ['行・列の仮想化', '可視行と列境界'], ['データアクセサー', '表示値の変換'], ['GridSurface の描画エンジン', '行と文字の描画キャッシュ'], ['WPF 描画基盤', 'OnRender／DrawingContext'] ].map((labels, i) =>
        box(30, 81 + i * 82, 442, 65, labels, colors.fast, 21)
        + (i ? arrow(251, 81 + i * 82 - 15, 251, 81 + i * 82 - 3) : '')).join('')
    + box(519, 150, 251, 93, ['選択・入力', '座標 → 行／列'], colors.wpf, 22)
    + arrow(517, 196, 475, 196)
    + box(519, 285, 251, 93, ['UI Automation', '論理行・セル・見出し'], colors.wpf, 21)
    + arrow(475, 286, 517, 330));

const input = process.argv[2];
if (input && existsSync(input)) {
    const data = JSON.parse(readFileSync(input, 'utf8'));
    const count = 1_000_000;
    const series = [
        { kind: 'Standard', label: '標準 WPF', color: blueGray },
        { kind: 'Optimized', label: '最適化 WPF', color: blue },
        { kind: 'Fast', label: 'FastDataGrid', color: green },
    ];
    const scenarios = data.Scenarios.filter(s => s.Rows === count && !s.UiaClient);
    const metric = (key, divisor = 1) => s => s.Warm[key].Median / divisor;
    function group(y, label, extract, digits = 1, axisMax) {
        const values = series.map(({ kind }) => extract(scenarios.find(s => s.Kind === kind)));
        const max = axisMax ?? Math.max(1, ...values);
        return text(30, y, label, 24, 700) + values.map((value, i) => {
            const row = y + 22 + i * 32;
            return text(30, row + 17, series[i].label, 18)
                + rect(180, row, 470 * value / max, 21, series[i].color, 4)
                + text(670, row + 17, value.toFixed(digits), 19);
        }).join('');
    }
    const firstRender = metric('PublishedFirstToRenderCallbackMs');
    const firstRenderMax = Math.max(...data.Scenarios.map(firstRender));
    save('benchmark-rendering', '描画とスクロールの計測', '画面表示済みの空一覧への設定時間を件数別に比較し、100万行のスクロールを比較。', 852,
        note(92, 'Release・7列・9試行。WPF Rendering による観測。')
        + [1000, 10000, 100000, count].map((n, i) => group(135 + i * 139,
            n.toLocaleString('en-US') + '行 ／ 最初の Rendering まで（ms）',
            s => firstRender(data.Scenarios.find(t => t.Rows === n && t.Kind === s.Kind)), 1, firstRenderMax)).join('')
        + group(691, '100万行 ／ スクロール描画間隔 p95（ms）', s => s.WarmRenderMs.P95)
        + note(830, '初回は中央値。スクロールは全ウォーム試行の間隔を集計。'));
    save('benchmark-memory', 'Visual とメモリの計測', '100万行での Visual 数、Private Bytes の差、GC 割り当て量を比較。', 587,
        note(92, '100万行・7列・ウォーム9試行の中央値。')
        + group(140, 'Visual の個数', metric('Visuals'), 0)
        + group(276, 'プロセス Private Bytes の増分（MiB）', metric('PrivateDeltaBytes', 1048576))
        + group(412, '管理メモリの累積割り当て（MiB）', metric('AllocationBytes', 1048576))
        + note(562, 'データは事前生成。メモリは設定・差し替え・スクロールを含む区間。'));
}

for (const svgPath of imagePaths) {
    const pngPath = svgPath.replace(/\.svg$/, '.png');
    const run = spawnSync('magick', ['-background', 'white', '-density', '192', svgPath, '-strip', pngPath], { stdio: 'inherit' });
    if (run.status !== 0) throw run.error ?? new Error('PNG conversion failed for ' + svgPath);
}
