import fs from 'node:fs';
const id=process.argv[2],dir='logs/audit19/';
const periods=fs.readFileSync(dir+'run-'+id+'.tsv','utf8').split(/\r?\n/).filter(x=>/^(quiet|tab)\t/.test(x)).map(x=>{
const [op,n,mode,i,ms]=x.split('\t'),start=+x.match(/start=([\d.]+)/)[1];return {key:op+mode,start,end:start+(+ms),i:+i}});
const samples=fs.readFileSync(dir+'sample-'+id+'.tsv','utf8').split('\n').map(x=>x.split('\t'));
const top=(a,n)=>Object.entries(Object.groupBy(a,x=>x)).map(([k,v])=>[k,v.length]).sort((a,b)=>b[1]-a[1]).slice(0,n);
for(let k of ['tabbase','tablate','quietbase']){
 const all=samples.filter(([t])=>periods.some(p=>p.key===k&&p.i>0&&t>=p.start&&t<p.end));
 const managed=all.filter(a=>a[2]==='Managed');
 const tid=top(managed.map(a=>a[1]),1)[0]?.[0];
 const ui=managed.filter(a=>a[1]===tid).map(a=>a[3]);
 console.log(k,managed.length,tid,ui.length,'grid',ui.filter(s=>s.includes('FastDataGrid.')).length,'layout',ui.filter(s=>/Measure|Arrange/.test(s)).length);
 console.log(top(ui.flatMap(s=>[...new Set(s.split('|').filter(x=>x.startsWith('FastExplorer.')))]),7));
 console.log(top(ui.map(s=>s.split('|')[0]),5));
}
