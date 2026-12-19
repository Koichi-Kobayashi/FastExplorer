import fs from 'node:fs';
const dir='logs/audit19/';
const med=a=>{a.sort((x,y)=>x-y);return (a[Math.floor(a.length/2)]+a[Math.ceil(a.length/2)-1])/2};
const rows=[],startup=[];
for(const path of process.argv.slice(2)){
 const [first,head,...body]=fs.readFileSync(dir+path,'utf8').trim().split(/\r?\n/);
 const marks=s=>Object.fromEntries(s.split(" ").map(pair=>{let [k,v]=pair.split('=');return [k,+v]}));
 startup.push(marks(first));
 if(!head)continue;
 if(body.pop()!=='OK')throw Error(path);
 for(const line of body){
 let t=line.split('\t'),r=Object.fromEntries(head.split('\t').map((k,i)=>[k,i===0||i===2?t[i]:+t[i]]));
 if(!r.round&&!['idle','restore'].includes(r.op))continue;
 if(r.op==='quiet' && body[0].startsWith('passive'))r.op='continuous';
 const m=marks(t.at(-1));
 Object.assign(r,{cpu:r.cpuTicks/1e4,ui:r.uiTicks/1e4,MB:r.alloc/1048576,enum:m.sort-m.enum,sort:m.sorted-m.sort,history:m.saved-m.recent,write:m.moved-m.write,path:m.notified-m.path,post:m.finalSort-m.copied,wait:m.reset-m.finalSort,reset:m.changed-m.reset,tail:r.ms-(m.changed-m.start),action:m.done-m.start,burst:m.written-m.start,WS:r.ws/1048576,PB:r.priv/1048576});
 rows.push(r);
 }
}
console.log('startup',Object.entries(startup[0]).map(([k])=>k+'='+med(startup.map(r=>r[k])).toFixed(1)).join(' '));
const keys='ms cpu ui MB maxInput enum sort post wait reset tail history write path action burst WS PB reads readBytes writeBytes g0 g1 g2 contention'.split(' ');
const csv=['op,n,mode,count,maxMs,worstInput,'+keys.join(',')];
for(const [key,g] of Object.entries(Object.groupBy(rows,r=>[r.op,r.n,r.mode].join(',')))){
 const max=k=>Math.max(...g.map(r=>r[k])).toFixed(1);
 csv.push([key,g.length,max('ms'),max('maxInput'),...keys.map(k=>med(g.map(r=>r[k])).toFixed(2).replace('NaN',''))].join(','));
 if(g[0].mode!=='base')console.log(key,g.map(r=>Math.round(rows.find(x=>x.op===r.op&&x.n===r.n&&x.round===r.round&&x.mode==='base').ms-r.ms)));
}
fs.writeFileSync(dir+'summary.csv',csv.join('\n')+'\n');
