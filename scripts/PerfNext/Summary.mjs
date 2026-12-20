import fs from 'node:fs';
import {fileURLToPath} from 'node:url';
process.chdir(fileURLToPath(new URL('../../logs/perfNext/',import.meta.url)));
const fmt=x=>Number.isFinite(x)?+x.toFixed(3):'';
const lines=file=>fs.existsSync(file)?fs.readFileSync(file,'utf8').trim().split(/\r?\n/):[];
const dict=(keys,values)=>Object.fromEntries(keys.map((k,i)=>[k,values[i]]));
function csv(file,rows){
  const fields=[...new Set(rows.flatMap(Object.keys))];
  fs.writeFileSync(file,[fields.join(','),...rows.map(row=>fields.map(k=>row[k]??'').join(','))].join('\n')+'\n');
}
const samples=[],orders=new Map(),groups=new Map(),problems=[];
const baseKeys='cpuTicks uiTicks alloc g0 g1 g2 contention reads readBytes writeBytes ws priv heap handles threads gdi loh'.split(' ');
function memory(r){
  const a={cpu:fmt(r.cpuTicks/1e4),ui:fmt(r.uiTicks/1e4)};
  for(const k of ['alloc','ws','priv','heap','loh'])a[k]=fmt(r[k]/1048576);
  for(const k of 'g0 g1 g2 contention reads readBytes writeBytes handles threads gdi'.split(' '))a[k]=+r[k];
  return a;
}
const parse=text=>Object.fromEntries(text.split(' ').map(pair=>pair.split('=')));
for(const file of fs.globSync('*/*/run-*.tsv').sort()){
  const [id,dir]=file.split(/[\\/]/);
  const [suite,series,proc]=dir.split('-'), boot=suite==='Boot';
  const [start,header,...rows]=lines(file);
  if(!header)continue;
  const status=lines(id+'/'+dir+'/status.txt')[0];
  if(!status||!status.includes('exit=0'))problems.push({id,dir,issue:'failed_or_unfinished'});
  const common={id,suite,series,proc:+proc,complete:status?.includes('exit=0')?1:0};
  for(const line of lines(file+'.order')){
    const [col,n,,hash]=line.split(' '),key=col+n;
    if(orders.has(key)&&orders.get(key)!==hash)throw Error('Order mismatch '+file+' '+line);
    orders.set(key,hash);
  }
  const b=parse(start);
  const [stats]=lines(file+'.boot');
  if(stats){
    const a=dict([...baseKeys,'jitMethods','jitMs','assemblies','tree'],stats.split('\t').map(Number));
    samples.push({...common,op:'input',n:100,mode:'base',round:+proc,ms:+b.input,main:+b.Main,init:fmt(b.xaml-b.Main),
      xaml:fmt(b.run-b.xaml),host:fmt(b.host-b.run),window:fmt(b.windowDone-b.windowXaml),visible:+b.visibleRows,
      frame:+b.frame,...memory(a),jitMethods:a.jitMethods,jitMs:fmt(a.jitMs),assemblies:a.assemblies,tree:a.tree});
  }
  const details=lines(file+'.ui'), keys=header.split('\t');
  for(const [i,line] of rows.entries()){
    const values=line.split('\t');
    if(values.length!==keys.length)continue;
    const r=dict(keys,values),{op,mode,marks}=r;
    const m=parse(marks),pairs=marks.split(' ').map(p=>p.split('='));
    const span=(a,b)=>fmt(m[b]-m[a]);
    const sum=key=>fmt(pairs.reduce((v,[k,t],i)=>v+(k===key&&pairs[i+1]?pairs[i+1][1]-t:0),0));
    const count=key=>pairs.filter(x=>x[0]===key).length;
    const row={...common,op,n:+r.n,mode,round:boot?+proc:+r.round,ms:+r.ms,wait:+r.maxInput,...memory(r),
      header:span('start','header'),list:span('start','list'),toggle:span('toggle','toggled'),history:span('recent','saved'),
      rows:span('start','copied'),reset:span('reset','changed'),path:span('path','notified'),sort:span('copied','finalSort'),
      grid:count('gridCreated'),measure:count('measure'),arrange:count('arrange'),crumb:count('crumb'),layout:fmt(sum('measure')+sum('arrange')),
      tree:+(pairs.find(x=>x[0].startsWith('tree'))?.[0]?.slice(4)??0)};
    if(details[i]){
      const [,,,,,longest,priority,ops,layouts,commit,frag,pause,jit]=details[i].split('\t');
      Object.assign(row,{longest:fmt(+longest),priority,ops:+ops,layouts:+layouts,commitMB:fmt(commit/1048576),
        frag:fmt(frag/1048576),pause:fmt(+pause),jitMethods:+jit});
    }
    if(op==='extract'){
      for(const k of ['openArchive','normalize','entries','parents','reparse','capture','conflicts','makeTemp','decode','verify','checkPath','mkdir','commit'])row[k]=sum(k);
      row.cleanup=span('cleanup','done');
    }
    samples.push(row);
  }
}
csv('samples.csv',samples);
csv('incomplete.csv',problems);
for(const r of samples){
  if(!r.complete)continue;
  if(r.op==='input'&&r.suite!=='Boot')continue;
  if(['Daily','Nav','Search','Watch','Keys','Stress'].includes(r.suite)&&r.round===0)continue;
  const key=[r.id,r.suite,r.series,r.op,r.n,r.mode].join('/');
  if(!groups.has(key))groups.set(key,[]);
  groups.get(key).push(r);
  if(r.suite==='Nav'&&['clean','extension'].includes(r.series)){
    const combined=[r.id,r.suite,'combined',r.op,r.n,r.mode].join('/');
    if(!groups.has(combined))groups.set(combined,[]);
    groups.get(combined).push({...r,proc:r.proc+(r.series==='extension'?2:0)});
  }
}
const values=(a,k)=>a.map(r=>r[k]).filter(Number.isFinite).sort((x,y)=>x-y);
const median=v=>fmt((v[Math.floor((v.length-1)/2)]+v[Math.floor(v.length/2)])/2);
const quant=(v,p)=>v.length>=Math.round(1/(1-p))?fmt(v[Math.ceil(v.length*p)-1]):'';
const summary=[];
for(const [key,rows] of groups){
  const row={key,count:rows.length};
  for(const k of Object.keys(rows[0])){
    if(['proc','complete','n','round'].includes(k))continue;
    const v=values(rows,k);
    if(v.length)row[k]=median(v);
    if(['ms','wait','longest'].includes(k)&&v.length){
      row[k+'Min']=v[0];row[k+'Max']=v.at(-1);row[k+'95']=quant(v,.95);row[k+'99']=quant(v,.99);
    }
  }
  summary.push(row);
}
csv('summary.csv',summary);
console.log(samples.length,'samples,',orders.size,'orders checked,',problems.length,'incomplete');
const comparisons=[];
function compare(name,left,right,k='ms'){
  const a=summary.find(s=>s.key===left),b=summary.find(s=>s.key===right);
  if(!a||!b)return;
  const before=a[k],after=b[k];
  const pairs=new Map(groups.get(left).map(r=>[r.proc+'/'+r.round,r[k]]));
  const matched=groups.get(right).filter(r=>pairs.has(r.proc+'/'+r.round));
  comparisons.push({name,metric:k,left,right,n1:a.count,n2:b.count,before,after,changePercent:fmt(100*(after/before-1)),
    beforeMax:a[k+'Max'],afterMax:b[k+'Max'],before95:a[k+'95'],after95:b[k+'95'],
    faster:matched.filter(r=>r[k]<pairs.get(r.proc+'/'+r.round)).length,pairs:matched.length});
}
for(const [series,label] of [['copy','新規コピー'],['warm','反復起動']])
  compare(label+' ／ 配布方式のみ','composite/Boot/'+series+'/input/100/base','r2r/Boot/'+series+'/input/100/base');
for(const [op,n,label] of [['input',100,'反復起動'],['firstScroll',100,'初回スクロール'],['firstNav',1000,'初回移動']]){
  const key='/Boot/verify/'+op+'/'+n+'/base';
  compare(label+' ／ 統合版','composite'+key,'candidate'+key);
}
for(const [op,n,name] of [['new',100,'新規タブ'],['split',1000,'分割'],['join',1000,'結合'],['switch',1000,'タブ切替'],['scroll',1000,'スクロール']]){
  const key='/Daily/clean/'+op+'/'+n+'/base';
  compare(name,'prior'+key,'release'+key);
  compare(name+' ／ 入力待ち','prior'+key,'release'+key,'wait');
}
for(const col of ['Name','Size'])for(const n of [100,1000,10000,100000]){
  const label=(col==='Name'?'名前順 ':'サイズ順 ')+n+' 件', key='/Nav/combined/'+col+'/'+n+'/base';
  compare(label,'prior'+key,'release'+key);
  if(n===100000)compare(label+' ／ 入力待ち','prior'+key,'release'+key,'wait');
}
for(const [mode,label] of [['plain','通常'],['trim','空白あり'],['wild','数字を含むワイルドカード']]){
  const key='/Search/clean/find/100000/'+mode;
  compare('検索 ／ '+label,'prior'+key,'release'+key);
}
for(const [name,key] of [['100 件','/Zip/paired/extract/100/small'],['1万件（各1回）','/Zip/scale/extract/10000/small']]){
  compare('ZIP ／ '+name,'prior'+key,(groups.has('release'+key)?'release':'final')+key);
}
csv('comparison.csv',comparisons);
const height=202+comparisons.length*48;
const svg=['<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1100 '+height+'" width="1100" height="'+height+'" font-family="Yu Gothic UI, Meiryo, sans-serif" fill="#18304a">',
'<rect width="100%" height="100%" fill="white"/><text x="34" y="46" font-size="27" font-weight="700">Fast Explorer　操作時間と入力待ち</text>',
'<text x="34" y="78" font-size="15">中央値（ms）　棒の目盛りは行ごとに独立。入力待ちは操作ごとの最大値を集計。マイナスは短縮。</text>',
'<text x="34" y="116">操作</text><text x="432" y="116">各群の件数</text><text x="782" y="116" fill="#586e87">変更前</text><text x="895" y="116" fill="#007669">変更後</text><text x="1012" y="116">増減</text>'];
for(const [i,r] of comparisons.entries()){
  const y=132+i*48,scale=185/Math.max(r.before,r.after);
  svg.push('<rect x="28" y="'+y+'" width="1044" height="47" fill="'+(i%2?'#ffffff':'#f0f5f8')+'"/>',
    '<text x="38" y="'+(y+30)+'">'+r.name+'</text><text x="461" y="'+(y+30)+'">'+r.n1+'</text>',
    '<rect x="537" y="'+(y+10)+'" width="'+(r.before*scale)+'" height="11" fill="#71859c"/>',
    '<rect x="537" y="'+(y+25)+'" width="'+(r.after*scale)+'" height="11" fill="#008578"/>',
    '<g text-anchor="end"><text x="834" y="'+(y+30)+'">'+r.before.toFixed(1)+'</text><text x="945" y="'+(y+30)+'">'+r.after.toFixed(1)+'</text>',
    '<text x="1060" y="'+(y+30)+'" fill="'+(r.changePercent>0?'#a54118':'#007669')+'">'+(r.changePercent>0?'+':'')+r.changePercent.toFixed(1)+'%</text></g>');
}
svg.push('<text x="34" y="'+(height-26)+'" font-size="14">42e5e38 を起点に比較。配布方式のみの行は同一ソース。ZIP は公開前検査の並列化を含む統合試作。</text></svg>');
fs.writeFileSync('comparison.svg',svg.join('\n'));
const stress=[];
for(const id of ['final','release']){
  const series=samples.filter(r=>r.id===id&&r.suite==='Stress'&&r.op==='join');
  for(let start=1;start<=150;start+=25){
    const rows=series.filter(r=>r.round>=start&&r.round<start+25);
    if(!rows.length)continue;
    const row={id,start,end:rows.at(-1).round};
    for(const k of ['ms','wait','priv','ws','heap','loh','commitMB','frag','handles','gdi','threads','tree','jitMethods','pause']){
      const v=values(rows,k);
      row[k]=median(v);row[k+'Max']=v.at(-1);
    }
    stress.push(row);
  }
}
csv('endurance.csv',stress);
const results=[];
for(const area of ['prev','reader','fixed','suite','full','rechecked']){
  for(const file of fs.globSync(area+'/*/results.txt').sort()){
    for(const line of lines(file)){
      const [test,...result]=line.split(' ');
      results.push({area,run:file.split(/[\\/]/)[1],test,result:result.join(' ')});
    }
  }
}
csv('regressions.csv',results);
