// Deterministic protocol model, not CLR or a public-rate authenticity test.
const year=2025, good=[[year,6,'USD',152,150,151],[year,7,'CAD',102,100,101]];
const variants=[good, [[year,6,'USD',162,160,161],good[1]], [], [[year+1,6,'USD',152,150,151],good[1]], [good[0],good[0]], [[year,6,'BAD',152,150,151],good[1]], [[year,6,'USD',149,150,151],good[1]], [[year,6,'USD',152,150,-1],good[1]]];
const key=r=>r.slice(0,3).join(':');
const validRates=a=>a.every(([y,d,c,s,b,m])=>['USD','CAD'].includes(c)&&s>0&&b>0&&m>0&&s>=m&&m>=b);
const same=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
const counts={schedules:0,oldMismatch:0,newMismatch:0,published:0,rejected:0,oldWrongYear:0,oldWrongRateSet:0};
for(const first of variants)for(const second of variants)for(const third of variants)for(const fourth of variants)for(const cancelAtCapture of [true,false]){
 const expected=first.length>0&&first.every(q=>q[0]===year)&&new Set(first.map(key)).size===first.length&&validRates(first)&&!cancelAtCapture?first:null;
 // Original: first read only for date check; second for unique count; third
 // for FxTable validation (identical duplicates allowed there); fourth for publication.
 const legacy=first.length>0&&first.every(q=>q[0]===year)&&new Set(second.map(key)).size===first.length&&validRates(third)?fourth:null;
 const collected=[...first];let unique=new Set(),accept=collected.length>0;
 for(const [y,d,c,s,b,m] of collected){const k=y+'/'+d+'/'+c;if(y!==2025||unique.has(k)||!['CAD','USD'].includes(c)||s<m||m<b||!(b>0&&m>0&&s>0))accept=false;unique.add(k);}
 const fixed=accept&&!cancelAtCapture?collected:null;
 counts.schedules++;if(!same(expected,legacy)){counts.oldMismatch++;if(legacy?.some(q=>q[0]!==year))counts.oldWrongYear++;if(legacy&&!same(first,legacy))counts.oldWrongRateSet++;}
 if(!same(expected,fixed))counts.newMismatch++;if(expected===null)counts.rejected++;else counts.published++;
}
if(counts.newMismatch)throw Error('snapshot/cancellation contract failed');
console.log(counts);
