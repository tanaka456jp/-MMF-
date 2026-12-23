// Synthetic independent reference and narrowly source-bound acceptance checks. No private material.
// No C# build, Windows, SQLite, workbook or tax-filing acceptance is implied by these models.
// Run: node RUN_INDEPENDENT_MODELS.cjs [optional path to the pinned candidate checkout]
// Optional argument validates the three product blobs before running. Never modifies inputs.
"use strict";
const fs = require("node:fs"), path=require("node:path"), crypto=require("node:crypto"),assert=require("node:assert/strict");
function blob(bytes){return crypto.createHash("sha1").update("blob "+bytes.length+"\0","utf8").update(bytes).digest("hex")}
function custodyAmounts(){
const gcd=(a,b)=>b?gcd(b,a%b):(a<0n?-a:a);function rat(n,d=1n){n=BigInt(n);d=BigInt(d);if(!d)throw Error("zero");let g=gcd(n,d);if(d<0n)g=-g;return [n/g,d/g]}
const plus=(x,y)=>rat(x[0]*y[1]+y[0]*x[1],x[1]*y[1]);const mul=(x,y)=>rat(x[0]*y[0],x[1]*y[1]);const sub=(x,y)=>plus(x,rat(-y[0],y[1]));const eq=(x,y)=>x[0]===y[0]&&x[1]===y[1];const v=(...x)=>x.map(i=>rat(i));const add=(x,y)=>x.map((i,k)=>plus(i,y[k])),diff=(x,y)=>x.map((i,k)=>sub(i,y[k]));const eql=(x,y)=>x.every((i,k)=>eq(i,y[k]));let cases=0,states=0,transferChecks=0,roundingChecks=0;
for(const denom of [1,100])for(const k of [1,2,3,11])for(const money of [1,3,7])for(const jpy of [1,5,9])for(const finalTransfer of [0,8,12]){const u=k*denom,f=k*money,j=k*jpy;let S=v(48*u,528*f,62400*j),G=v(12*u,84*f,10800*j);const same=(a,b)=>{if(!eql(a,b))throw Error("mismatch");states++};function move(q){let pre=add(S,G),t=S.map(i=>mul(i,rat(BigInt(q*u)*S[0][1],S[0][0])));S=diff(S,t);G=add(G,t);same(add(S,G),pre);transferChecks++}
move(12);same(G,v(24*u,216*f,26400*j));const disp=G.map(i=>mul(i,rat(6n*BigInt(u)*G[0][1],G[0][0])));G=diff(G,disp);same(G,v(18*u,162*f,19800*j));S=add(S,v(12*u,180*f,20400*j));same(S,v(48*u,576*f,67200*j));if(finalTransfer)move(finalTransfer);G=add(G,v(10*u,130*f,15400*j));same(G,v((28+finalTransfer)*u,(292+12*finalTransfer)*f,(35200+1400*finalTransfer)*j));same(S,v((48-finalTransfer)*u,(576-12*finalTransfer)*f,(67200-1400*finalTransfer)*j));same(add(G,S),v(76*u,868*f,102400*j));if(!eq(mul(G[2],rat(BigInt(denom)*G[0][1],G[0][0])),rat(BigInt((35200+1400*finalTransfer)*j),BigInt((28+finalTransfer)*k))))throw Error("quote per scale");cases++}
for(let n=2;n<=31;n++)for(let orig=n+1;orig<n*3;orig++)for(let sold=1;sold<n;sold++){const left=mul(rat(orig),rat(n-sold,n)),gone=mul(rat(orig),rat(sold,n));if(!eq(plus(left,gone),rat(orig)))throw Error("rounding");if(orig%n && Math.ceil(orig/n)*sold*n!==orig*sold)roundingChecks++}return {cases,states,transferChecks,roundingChecks};
}
function reportPagination(){
const widths=[22,23,27,24];const h=(v,w,font,min)=>Math.max(min,10+(font+5)*v.split("\n").reduce((a,z)=>a+Math.max(1,Math.ceil(Array.from(z).reduce((sum,ch)=>sum+(ch.charCodeAt(0)<128?1:2),0)/Math.floor(w*.72*10/font))),0));
let cases=0,pages=0,holds=0,v1fails=0,max=0,validatedRows=0;for(const n of [1,3,4,5,6,12,24,54])for(const num of ["150.41","14.28571428571428571428571429","1,234,567.89123456789012345678"])for(const loclen of [3,20,40,70,110,175,240,400])for(const label of ["SYN","SYN-案件 / 2025 年試験","本".repeat(50)]){let rows=Array.from({length:n},(_,idx)=>["2025-01-20\n売付\n数量 1\n受渡 2025-01-22","外貨 2\n円貨 20\nTTB 150\nSYN","残高 6\n円簿価 "+num+"\n参考単価 "+num+"\n売却取得費 "+num+"\n損益 "+num,"根".repeat(loclen)+" "+idx+"\n原本行 "+(10+idx)]);let chrome= h("検証用・申告不可 | 取引明細",96,15,30)+h("顧客："+label+" / 2025-01-01 ～ 2025-12-31",96,11,34)+h("SYN / USD",96,11,40)+h("丸め前参考計算 / 一般口座・参考単価は1数量単位あたりの円額（商品別丸め前・申告不可）",96,11,40)+Math.max(...["約定日・取引","約定額・為替","残高・取得費（円）","原本出典"].map((v,i)=>h(v,widths[i],11,25)))+28;let heights=rows.map(r=>Math.max(...r.map((x,i)=>h(x,widths[i],11,76))));let limit=700-chrome;
if(heights.some(v=>v>380||v>limit)){holds++;continue}
let packs=[];for(let cursor=0;cursor<n;){let end=cursor,hh=0;while(end<n&&end-cursor<5&&hh+heights[end]<=limit)hh+=heights[end++];if(end===cursor)throw Error("zero progress");packs.push([cursor,end,hh]);cursor=end;}
for(const [i,j,hh] of packs){if(hh+chrome>700||j-i>5||j<=i)throw Error("overflow");validatedRows+=j-i;pages++;max=Math.max(max,hh+chrome)}
if(packs.map(([i,j])=>rows.slice(i,j)).flat().map(row=>row[3]).join("\0")!==rows.map(row=>row[3]).join("\0"))throw Error("loc loss");
if(Array.from({length:Math.ceil(n/4)},(_,i)=>heights.slice(4*i,4*i+4).reduce((a,b)=>a+b,0)+chrome).some(t=>t>850))v1fails++;cases++
}return {cases,holds,pages,max,validatedRows,v1fails};}
function originalQuantity(){
const rx=new RegExp("^(?:0|[1-9][0-9]{0,12}|[1-9][0-9]{0,2}(?:,[0-9]{3}){1,4})(?:\\.[0-9]{1,12})?$(?![\\s\\S])"),oldSpecial=["移管","振替","分割","併合","交換","現物","出庫","入庫","お預り","お引出し","訂正","取消","資本払戻","元本払戻"];
function unit(raw,quantity,prod,cur){if(raw.length>90)return false;let val;if(prod==="S"&&raw.endsWith("株"))val=raw.slice(0,-1).replace(/ +$/,"");else if(prod==="B"&&raw.startsWith("額面 "+cur+" "))val=raw.slice(4+cur.length);else return false;if(!rx.test(val))return false;return Number(val.replaceAll(",",""))===quantity;}
let got={good:0,bad:0,acceptedByV1:0};for(const prod of ["S","B"])for(const curr of ["USD","EUR","AUD"])for(const q of [0,1,10,999.125,1000,10000,1234567.625]){let text=v=>prod==="S"?v+" 株":"額面 "+curr+" "+v,wrong=prod==="S"?q+" 口":"額面 "+(curr==="USD"?"CAD":"USD")+" "+q;let fmt=String(q),group=Number(q).toLocaleString("en-US",{maximumFractionDigits:8});
for(let raw of [text(fmt),text(group)]){if(!unit(raw,q,prod,curr))throw Error(raw);got.good++;}
for(let raw of [wrong,String(q),"",text("-"+fmt),text("0"+fmt),text(fmt+"株"),text(String(q+1)),text("9,,9"),text("１"),text("1e2"),text(fmt+"\u200B"),text("1.0000000000001"),text("999999999999999999999999999999999"),text("0.2.3"),"銘柄移管"]){if(unit(raw,q,prod,curr))throw Error(raw);got.bad++;if(!oldSpecial.some(k=>raw.includes(k)))got.acceptedByV1++;}
}return got;}
function originalMoney(){
const rx=/^(?:0|[1-9][0-9]{0,12})(?:\.[0-9]{1,12})?$(?![\s\S])/;let good=0,bad=0;
for(const d of [1,2,9,100,1000,9999999,1000000000000]){for(const n of [0,1,3,8,12]){const v=d+(n?"."+"0".repeat(n):"");if(v.length>26||!rx.test(v))throw Error("valid bounded source amount");good++;}for(const raw of [d+".",d+"."+("0".repeat(28))+"1","+"+d,d+".0000000000001","０"+d,d+" ",d+"\u200b",d+"\n",d.toString()+"E0",d+",000","0"+d,d+"．1"]){if(rx.test(raw))throw Error("invalid source amount accepted");bad++;}}return {good,bad};}
if(process.argv[2]) {
const expected={"desktop/Mmf.Core/FxProductPeriodReplay.cs":"3e2af85548f67141124ae82b78b31744b4fb6ca9","desktop/Mmf.Tests/FxProductPeriodTests.cs":"44dfb980bfc38c07dab2952ecb92b46984ec281f","desktop/Mmf.Core/ReferenceReports.cs":["8c7292418acdaf52a62d5043c0791293cd83f788","fe86a26b58b1a2e71e4987d9a345b8505caff445"]};
for(const [file,pin] of Object.entries(expected)){const found=blob(fs.readFileSync(path.join(process.argv[2],file)));assert.ok([].concat(pin).includes(found),"Wrong product blob: "+file);}
}
const actual={custody:custodyAmounts(),pages:reportPagination(),rawQty:originalQuantity(),rawMoney:originalMoney()};
assert.deepEqual(actual,{custody:{cases:216,states:1656,transferChecks:360,roundingChecks:18910},pages:{cases:360,holds:216,pages:2757,max:690,validatedRows:4905,v1fails:237},rawQty:{good:84,bad:630,acceptedByV1:588},rawMoney:{good:35,bad:84}});
console.log(JSON.stringify({modelsOnly:true,checkedPinnedSources:!!process.argv[2],selfGitBlob:blob(fs.readFileSync(__filename)),actual},null,2));
