// Node.js 18+. Synthetic oracle, not production C#; no original records or external I/O.
"use strict";
const assert=require("node:assert/strict");
const plus=(a,b)=>a.map((v,i)=>v+b[i]);
const neg=a=>a.map(v=>-v);
const sub=(a,b)=>plus(a,neg(b));
const eq=(a,b)=>a.every((v,i)=>v===b[i]);
function oracle(scale,fx,yen,delta1,delta2,proceedsMode=false) {
 const S=[10n*scale,100n*fx,1000n*yen], G=[0n,0n,0n], cuts=[];
 let s=S,g=G;
 const record=()=>cuts.push([...g,...s]);
 function transfer(v) {const old=plus(g,s);g=plus(g,v);s=sub(s,v);assert(eq(plus(g,s),old));record()}
 transfer([2n*scale,20n*fx+delta1,200n*yen]);
 s=plus(s,[4n*scale,100n*fx,1200n*yen]);record();
 transfer([3n*scale,45n*fx+delta2,500n*yen]);
 const saleQty=2n*scale; const rel=(x)=>{assert.equal(x*saleQty%g[0],0n);return x*saleQty/g[0]};
 g=sub(g,[saleQty,proceedsMode?36n*fx:rel(g[1]),proceedsMode?432n*yen:rel(g[2])]);record();
 return cuts
}
let pairs=0, histories=0, corruptions=0;
for(const scale of [1n,100n])for(const fx of [1n,3n,17n])for(const yen of [1n,19n,123n]){
 const cuts=oracle(scale,fx,yen,0n,0n),end=cuts.at(-1);
 assert(eq(end,[3n*scale,39n*fx,420n*yen,9n*scale,135n*fx,1500n*yen]));
 for(const shift of [1n,2n,3n]) {
  const altered=oracle(scale,fx,yen,shift,-shift);
  assert(eq(end,altered.at(-1))); // terminal-only reconciliation cannot detect this
  assert(!eq(cuts[0],altered[0])&&!eq(cuts[1],altered[1]));corruptions++;
 }
 assert(!eq(end,oracle(scale,fx,yen,0n,0n,true).at(-1)));histories++;
}
for(const fx of [1n,3n,17n])for(const yen of [1n,19n,123n]){
 const stocks=oracle(1n,fx,yen,0n,0n), bonds=oracle(100n,fx,yen,0n,0n);
 stocks.forEach((c,i)=>{assert(eq(c.map((v,j)=>[0,3].includes(j)?100n*v:v),bonds[i]))});pairs++;
}
console.log({ordinaryLegAndTransferHistories:histories,mutuallyOffsetIntermediateBasisCorruptions:corruptions,stockBondMetamorphicPairs:pairs,scope:"exact synthetic mathematics only, no C# execution"});