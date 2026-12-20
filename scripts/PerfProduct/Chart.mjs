import fs from "node:fs";
import {fileURLToPath} from "node:url";
process.chdir(fileURLToPath(new URL("../../logs/perf20/",import.meta.url)));
const [keys,...rows]=fs.readFileSync("comparison.csv","utf8").trim().split(/\r?\n/).map(l=>l.split(","));
const data=rows.map(r=>Object.fromEntries(keys.map((k,i)=>[k,r[i]])));
const cases=[
  ["normal/Start/0","input/100/base","通常起動（配布設定のみ）"],
  ...(data.some(r=>r.first==="normal/Integrated/0")?[["normal/Integrated/0","input/100/base","通常起動（統合版）"]]:[]),
  ["before/Nav/2","Name/100000/base","名前順　10万件"],
  ["before/Nav/2","Size/100000/base","サイズ順　10万件"],
  ["before/Nav/2","Name/10000/base","名前順　1万件"],
  ["before/Nav/2","Size/10000/base","サイズ順　1万件"],
  ["before/Nav/2","Name/1000/base","名前順　1,000件"],
  ...[...new Set(data.filter(r=>r.first.startsWith("before/Daily/") && r.case==="new/100/base").map(r=>r.first))].flatMap(from=>{
    const suffix="　系列 "+from.split("/")[2];
    return [["nav/1000/base","移動 1,000件"],["sort/1000/base","ソート 1,000件"],["new/100/base","新規タブ 100件"],
      ["split/1000/base","分割 1,000件"],["join/1000/base","結合 1,000件"]].map(([op,label])=>[from,op,label+suffix]);
  }),
  ["before/Search/2","find/100000/plain","検索　10万件"],
  ["before/Search/2","find/100000/trim","空白付き検索　10万件"]
];
const h=190+cases.length*73;
let svg='<svg xmlns="http://www.w3.org/2000/svg" width="1000" height="'+h+'" viewBox="0 0 1000 '+h+'"><title>Fast Explorer 操作時間の中央値</title><rect width="100%" height="100%" fill="#f8fafc"/><g font-family="Yu Gothic UI, Meiryo, sans-serif" fill="#14263b">';
function text(x,y,s,size=17,weight=500,color="#14263b"){
  svg+='<text x="'+x+'" y="'+y+'" font-weight="'+weight+'" font-size="'+size+'" fill="'+color+'">'+s+'</text>';
}
function rect(x,y,w,c){svg+='<rect x="'+x+'" y="'+y+'" width="'+w+'" height="14" rx="3" fill="'+c+'"/>'}
const old="#6c8199",current="#007568";
text(34,51,"Fast Explorer　操作から入力処理まで",28,700);
text(36,87,"中央値（ms）　各行の長い方を基準に比較。短いほど高速。",16);
rect(687,73,28,old);text(725,86,"変更前");rect(817,73,28,current);text(855,86,"変更後");
cases.forEach(([from,op,label],i)=>{
  const row=data.find(r=>r.first===from&&r.case===op) ??
    data.find(r=>r.first.startsWith(from.substring(0,from.lastIndexOf("/")+1))&&r.last.startsWith("final/")&&r.case===op);
  if(!row)throw Error("Missing "+op);
  const y=126+i*73;
  text(36,y+25,label,17,600);
  [+row.before,+row.after].forEach((ms,j)=>{
    const len=405*ms/Math.max(row.before,row.after);
    rect(300,y+22*j,len,j?current:old);
    text(311+len,y+13+22*j,ms.toFixed(1),16,600);
  });
  const pct=-Number(row.percent);
  text(824,y+25,(pct>0?"+":"")+pct.toFixed(1)+"%",19,700,pct>0?"#ac3b2a":current);
});
text(36,h-31,"起動は自己完結型 win-x64 の発行物。他は Release の統合比較。初回は別集計。",15);
fs.writeFileSync("comparison.svg",svg+"</g></svg>\n");
