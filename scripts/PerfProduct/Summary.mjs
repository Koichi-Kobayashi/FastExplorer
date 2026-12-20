import fs from "node:fs";
import {fileURLToPath} from "node:url";
process.chdir(fileURLToPath(new URL("../../logs/perf20/",import.meta.url)));
const med=values=>{
  const sorted=values.filter(Number.isFinite).sort((a,b)=>a-b);
  return (sorted[Math.floor(sorted.length/2)]+sorted[Math.floor((sorted.length-1)/2)])/2;
};
const fmt=n=>Number.isFinite(n)?Number(n.toFixed(3)):"";
function csv(file,rows){
  const keys=[...new Set(rows.flatMap(Object.keys))];
  fs.writeFileSync(file,[keys.join(","),...rows.map(row=>keys.map(key=>row[key]??"").join(","))].join("\n")+"\n");
}
const samples=[],orders=new Map();
for(const src of fs.globSync("*/*/run-*.tsv").sort()){
  const [variant,run]=src.split(/[\\/]/);
  const [suite,app,series]=run.split("-");
  const [start,header,...lines]=fs.readFileSync(src,"utf8").trim().split(/\r?\n/);
  if(!header)continue;
  if(fs.existsSync(src+".order")){
    for(const line of fs.readFileSync(src+".order","utf8").trim().split(/\r?\n/)){
      const [col,n,,hash]=line.split(" "),key=col+n;
      if(orders.has(key)&&orders.get(key)!==hash)throw Error("Order mismatch "+src+" "+line);
      orders.set(key,hash);
    }
  }
  const id=variant==="start"?app:variant;
  const keys=header.split("\t");
  const markers=s=>Object.fromEntries(s.split(" ").map(m=>{const [k,v]=m.split("=");return [k,+v]}));
  const boot=markers(start);
  const startup=suite==="Start"||suite==="Integrated";
  if(startup)samples.push({id,suite,series:0,op:"input",mode:"base",n:100,round:+series,ms:boot.input,frame:boot.frame,main:boot.Main,xaml:fmt(boot.run-boot.xaml),window:fmt(boot.windowDone-boot.windowXaml)});
  for(const line of lines){
    const parts=line.split("\t");
    if(parts.length!==keys.length)continue;
    const r=Object.fromEntries(keys.map((key,i)=>[key,["op","mode","marks"].includes(key)?parts[i]:+parts[i]]));
    const {op,n,mode,ms,maxInput,marks}=r;
    const round=startup?+series:r.round;
    const m=markers(marks);
    const spans=(a,b)=>fmt(m[b]-m[a]);
    const events=marks.split(" ").map(pair=>pair.split("="));
    const sum=k=>fmt(events.reduce((s,[name,t],i)=>s+(name===k&&i+1<events.length?events[i+1][1]-t:0),0));
    const count=k=>events.filter(e=>e[0]===k).length;
    const row={id,suite,series:startup?0:+series,op,n,mode,round,ms,maxInput,cpu:fmt(r.cpuTicks/1e4),ui:fmt(r.uiTicks/1e4),
      MiB:fmt(r.alloc/1048576),gen0:r.g0,gen1:r.g1,gen2:r.g2,private:fmt(r.priv/1048576),ws:fmt(r.ws/1048576),
      loh:fmt(r.loh/1048576),handles:r.handles,threads:r.threads,crumbs:count("crumb"),measure:count("measure"),arrange:count("arrange"),
      layout:fmt(sum("measure")+sum("arrange")),tree:+(events.find(([key])=>key.startsWith("tree"))?.[0]?.slice(4)??0),
      history:spans("recent","saved"),path:spans("path","notified"),reset:spans("reset","changed"),header:spans("start","header"),list:spans("start","list"),
      loaded:spans("start","copied"),sort:spans("copied","finalSort"),grids:count("gridCreated"),json:spans("json","write"),write:spans("write","savedFile")};
    if(op==="extract"){
      for(const k of ["openArchive","normalize","entries","parents","reparse","capture","conflicts","makeTemp","decode","verify","checkPath","mkdir","commit"])row[k]=sum(k);
      row.cleanup=spans("cleanup","done");
    }
    samples.push(row);
  }
}
csv("samples.csv",samples);
const groups=new Map();
for(const row of samples){
  let {id,suite,series,op,n,mode,round}=row;
  if(round===0 && op!=="resumeFrame")continue;
  if(suite==="Stress")mode=round<=5?"early":round<=10?"after":round>=97?"last":"middle";
  const key=[id,suite,series,op,n,mode].join("/");
  if(!groups.has(key))groups.set(key,[]);
  groups.get(key).push(row);
}
const summary=[];
for(const [key,rows] of groups){
  const row={key,count:rows.length,max:Math.max(...rows.map(r=>r.ms)),worst:fmt(Math.max(...rows.map(r=>r.maxInput)))};
  for(const k of Object.keys(rows[0]))if(!["id","suite","series","op","n","mode","round"].includes(k))row[k]=fmt(med(rows.map(r=>r[k])));
  summary.push(row);
}
csv("summary.csv",summary);
const pairs=[];
function compare(first,last,ops=null){
  for(const [key,A] of groups){
    if((key!==first&&!key.startsWith(first+"/")) || (ops&&!ops.includes(A[0].op)))continue;
    const B=groups.get(last+key.slice(first.length));
    if(!B || A.length!==B.length)continue;
    const a=med(A.map(r=>r.ms)),b=med(B.map(r=>r.ms));
    pairs.push({first,last,case:key.slice(first.length+1)||key.split("/").slice(3).join("/"),count:A.length,wins:A.filter(r=>r.ms>B.find(t=>t.round===r.round)?.ms).length,
      before:fmt(a),after:fmt(b),delta:fmt(a-b),percent:fmt(100*(a-b)/a),maxA:Math.max(...A.map(r=>r.ms)),maxB:Math.max(...B.map(r=>r.ms)),
      lagA:fmt(med(A.map(r=>r.maxInput))),lagB:fmt(med(B.map(r=>r.maxInput))),allocA:fmt(med(A.map(r=>r.MiB))),allocB:fmt(med(B.map(r=>r.MiB)))});
  }
}
compare("normal/Start/0","composite/Start/0");
compare("composite/Start/0","single/Start/0");
compare("normal/Integrated/0","integrated/Integrated/0");
compare("before/Nav/0","direct/Nav/0");
compare("before/Nav/1","direct/Nav/1");
compare("direct/Nav/1","ordered/Nav/1");
compare("before/Nav/1","ordered/Nav/1");
compare("ordered/Daily/0","lab/Daily/0");
for(const run of new Set(samples.filter(r=>r.id==="crumb"&&r.suite==="Daily").map(r=>r.series)))
  compare("ordered/Daily/"+run,"crumb/Daily/"+run);
compare("ordered/Search/1","search/Search/1");
for(const run of new Set(samples.filter(r=>r.id==="final").map(r=>r.suite+"/"+r.series)))
  compare("before/"+run,"final/"+run);
for(const run of new Set(samples.filter(r=>r.id==="matched"&&r.suite==="Extra").map(r=>r.series)))
  compare("matched/Extra/"+run,"final/Extra/"+run);
for(const [key,rows] of groups){
  if(!key.startsWith("lab/Trial/0/")||!key.endsWith("/base"))continue;
  for(const mode of ["light","noHome","64k"]){
    const other=key.replace(/base$/,mode);
    if(groups.has(other))compare(key,other);
  }
}
csv("comparison.csv",pairs);
console.log(samples.length+" measurements, "+orders.size+" identical full-path sequences");
