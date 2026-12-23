import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const logs = fileURLToPath(new URL('../logs/', import.meta.url));
const files = process.argv.slice(2);
if (![4,6].includes(files.length)) throw Error('Specify Standard, Large and optionally Focus logs, before/after for each suite.');
const metrics = 'found display firstInput info enabled start copy elapsed bulk expand scroll gap notifications status nodes realized cpu alloc memory handles gdi prompts'.split(' ');
const results = [], probes = [];
function stats(values) {
    const a = values.filter(x => x != null).sort((a,b) => a-b);
    if (!a.length) return ['', '', '', ''];
    const n = a.length;
    const median = (a[Math.floor((n-1)/2)] + a[Math.floor(n/2)]) / 2;
    return [median,a[n-1], n >= 20 ? a[Math.ceil(.95*n)-1] : '', n >= 100 ? a[Math.ceil(.99*n)-1] : '']
        .map(v => v === '' ? v : +v.toFixed(4));
}
for (const [index,file] of files.entries()) {
    const stage = index%2 === 0 ? 'before' : 'after';
    const data = fs.readFileSync(file,'utf8').trim().split(/\r?\n/).map(line => JSON.parse(line));
    const groups = new Map();
    for (const sample of data) {
        if (sample.probe) probes.push([stage,sample.probe,sample.degree,sample.thread,sample.apartment,sample.times.length,...stats(sample.times)]);
        if (!sample.mode || (index >= 2 && sample.mode === 'cold')) continue;
        if (index >= 4) sample.mode = 'focus';
        const key = sample.mode + sample.total;
        if (!groups.has(key)) groups.set(key,[]);
        groups.get(key).push(sample);
    }
    for (const samples of groups.values()) {
        const {mode,total} = samples[0];
        const runs = [...new Set(samples.map(x => x.run))].map(run => {
            const parts = samples.filter(x => x.run === run);
            if (parts.reduce((n,x) => n+x.rows,0) !== total) throw Error('Incomplete run: ' + file);
            return Object.fromEntries(metrics.map(m => {
                const values = parts.map(x => x[m]);
                // UI timings refer to the first dialog of the first request.
                if (['gap','nodes','realized','memory','handles','gdi'].includes(m)) return [m,Math.max(...values)];
                if (['elapsed','cpu','alloc','prompts','notifications','status','bulk'].includes(m))
                    return [m,values.reduce((a,b) => a+b,0)];
                return [m,values[0]];
            }));
        });
        for (const m of metrics) results.push([stage,mode,total,runs.length,m,...stats(runs.map(x => x[m]))]);
        if (samples.length > runs.length) for (const m of metrics)
            results.push([stage,'batchOf500',total,samples.length,m,...stats(samples.map(x => x[m]))]);
    }
}
function save(name,lines) {
    fs.writeFileSync(path.join(logs,'conflict-'+name+'.csv'),lines.map(x => x.join(',')).join('\r\n')+'\r\n');
}
save('summary',[['stage','mode','total','n','metric','median','max','p95','p99'], ...results]);
save('probes',[['stage','probe','degree','callerThread','apartment','n','median','max','p95','p99'], ...probes]);
const value = (stage,total,m) => results.find(r => r[0]===stage && r[1]===(total===78 && files.length===6?'focus':'replace') && r[2]===total && r[4]===m)[5];
const counts = [1,10,78,100,1000,10000];
const colors = ['#66788e','#00796b'];
let svg = '<svg xmlns="http://www.w3.org/2000/svg" width="1120" height="666" viewBox="0 0 1120 666"><rect width="1120" height="666" fill="white"/><g font-family="Yu Gothic UI,Meiryo,sans-serif" fill="#192e48">';
function label(x,y,text,size=16,weight=400) {
    svg += `<text x="${x}" y="${y}" font-size="${size}" font-weight="${weight}">${text}</text>`;
}
label(32,46,'同名ファイルをすべて置き換える場合',26,700);
for (const [i,name] of ['改善前','改善後'].entries()) {
    svg += `<rect x="${837+i*115}" y="28" width="21" height="16" rx="3" fill="${colors[i]}"/>`;
    label(865+i*115,43,name);
}
label(32,96,'競合数',17,600);
label(156,96,'検出から最初の続行まで（ms）',18,600);
label(639,96,'コピー要求から完了まで（秒）',18,600);
for (const [row,n] of counts.entries()) {
    const y = 118+row*78;
    svg += `<rect x="22" y="${y}" width="1076" height="74" rx="5" fill="${n===78?'#e1f5ef':'#f5f7fa'}"/>`;
    label(34,y+44,n.toLocaleString('en-US')+(n>500?' *':''),18,700);
    for (const [k,m] of ['enabled','elapsed'].entries()) {
        const v = ['before','after'].map(stage => value(stage,n,m));
        for (const [i,num] of v.entries()) {
            const width = 280*num/Math.max(...v), x=156+483*k, top=y+13+27*i;
            svg += `<rect x="${x}" y="${top}" width="${width}" height="20" rx="3" fill="${colors[i]}"/>`;
            label(x+width+9,top+16,k?(num/1000).toFixed(3):num.toFixed(1),16,600);
        }
    }
}
label(32,615,'各行で改善前後の長さを比較。中央値を表示。'+(files.length===6?'78件は重点試験。':'')+' * は500件ずつの分割試験。',15);
label(32,641,'* 左は最初の要求の初回ダイアログ、右は全要求の合計。利用者の検討時間とテストデータ作成は含まない。',15);
fs.writeFileSync(path.join(logs,'conflict-comparison.svg'),svg+'</g></svg>');
