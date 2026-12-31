const $=s=>document.getElementById(s);
const enc=new TextEncoder();
async function digest(data){
 return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',data)),x=>x.toString(16).padStart(2,'0')).join('')
}
function check(x,msg='Invalid saved WaterAI data'){if(!x)throw Error(msg)}
function geometry(bytes){
 // Retain the map only. Do not embed demands, comments or other model sections.
 let active=false,g=[];
 for(let line of new TextDecoder().decode(bytes).split(/\r?\n/)){
  const s=line.split(';')[0].trim();
  if(!s)continue;
  if(s.startsWith('['))active=/^\[(PIPES|PUMPS|VALVES|RESERVOIRS|TANKS|COORDINATES|VERTICES)\]$/i.test(s);
  if(active)g.push(s.split(/\s+/).slice(0,3).join(' '));
 }
 return g.join('\n')
}
export function limits(n,l,t){
 check([n,l,t].every(x=>Number.isSafeInteger(x)&&x>0)&&Math.max(n,l)<=8000&&t<=100000&&(n+l)*t<=6000000,'Workbook capacity exceeded. Shorten the simulation or reduce the network.')
}
async function fingerprint(r){
 const values=new Float32Array((r.nodes.length+r.links.length+1)*r.rows.length);
 let i=0;
 for(const [t,p,f] of r.rows){
  values[i++]=t;values.set(p,i);i+=p.length;values.set(f,i);i+=f.length
 }
 return digest(values)
}
export async function storeRun(c,r,bytes,tag,pressure,flow,hash,name){
 const doc=JSON.stringify({schema:1,tag,name,hash,pressure,flow,version:r.version,nodes:r.nodes,links:r.links,times:r.rows.map(x=>x[0]),geo:geometry(bytes),results:await fingerprint(r)});
 const b=enc.encode(doc);check(b.length<12000000,'Map is too large for this workbook');
 const pieces=[];
 for(let i=0;i<b.length;i+=18000)pieces.push(['W'+btoa(String.fromCharCode(...b.subarray(i,i+18000)))]);
 const s=c.workbook.worksheets.add('Map '+tag);
 s.getRange('A1:E1').values=[[pieces.length,await digest(b),0,0,0]];
 for(let i=0;i<pieces.length;i+=80){
  const a=pieces.slice(i,i+80);s.getRangeByIndexes(i+1,0,a.length,1).values=a;await c.sync()
 }
 s.visibility='Hidden';await c.sync()
}
export async function pin(tag){
 const a=[$('metric').selectedIndex,$('asset').selectedIndex,+$('event').value];
 await Excel.run(async c=>{
  const s=c.workbook.worksheets.getItem('Map '+tag);
  s.getRange('C1:E1').values=[a];
  const settings=c.workbook.settings;settings.add('WaterAI.selected',tag);
  await c.sync()
 })
}
export async function listRuns(){
 return Excel.run(async c=>{
  const sheets=c.workbook.worksheets;sheets.load('items/name');
  const pref=c.workbook.settings.getItemOrNullObject('WaterAI.selected');pref.load('value');await c.sync();
  const runs=sheets.items.filter(x=>/^Run [a-f0-9]{7}$/.test(x.name)).map(s=>[s.name.slice(4),s.getRange('B1:B2').load('values')]);
  await c.sync();
  return {preferred:pref.isNullObject?null:pref.value,runs:runs.filter(([tag,b])=>b.values[0][0]==='Complete').map(([tag,b])=>[tag,b.values[1][0]])}
 })
}
export async function restore(tag,show){
 check(/^[a-f0-9]{7}$/.test(tag));
 return Excel.run(async c=>{
  const sheet=k=>c.workbook.worksheets.getItem(k+' '+tag);
  const map=sheet('Map'),h=map.getRange('A1:E1').load('values'),info=sheet('Run').getRange('B1:B8').load('values');await c.sync();
  const [n,sha,m,j,k]=h.values[0];check(Number.isInteger(n)&&n>=1&&n<=667);
  let raw='';
  for(let i=0;i<n;i+=80){
   const block=map.getRangeByIndexes(i+1,0,Math.min(n-i,80),1).load('values');await c.sync();
   for(const [v] of block.values){check(typeof v==='string'&&v.startsWith('W')&&v.length<=24001);raw+=atob(v.slice(1))}
  }
  const data=Uint8Array.from(raw,x=>x.charCodeAt(0));check(await digest(data)===sha,'Saved map checksum mismatch.');
  const d=JSON.parse(new TextDecoder().decode(data)),t=d.times;
  check(d.schema===1&&d.tag===tag&&d.version===20305);
  limits(d.nodes.length,d.links.length,t.length);
  check(t[0]===0&&t.every((v,i)=>Number.isSafeInteger(v)&&(!i||v>t[i-1])));
  const r={nodes:d.nodes,links:d.links,duration:t.at(-1),rows:t.map(v=>[v])};
  check(['Complete',d.name,d.version,t.length,r.duration,d.hash,d.pressure,d.flow].every((v,i)=>info.values[i][0]===v),'Run summary changed.');
  for(const [type,ids,u] of [['Pressure',d.nodes,d.pressure],['Flow',d.links,d.flow]]){
   const s=sheet(type),head=s.getRangeByIndexes(0,0,1,ids.length+1).load('values');await c.sync();
   check(head.values[0][0]==='Seconds | '+u&&ids.every((id,i)=>id===head.values[0][i+1]),'Result headers changed.');
   const step=Math.min(100,Math.floor(80000/(ids.length+1)));
   for(let i=0;i<t.length;i+=step){
    show('Restoring '+type+' · '+i+' / '+t.length);
    const a=s.getRangeByIndexes(i+1,0,Math.min(step,t.length-i),ids.length+1).load('values');await c.sync();
    a.values.forEach((row,b)=>{check(row[0]===t[i+b]&&row.every(Number.isFinite),'Missing value or changed event.');r.rows[i+b].push(row.slice(1))})
   }
  }
  check(await fingerprint(r)===d.results,'Saved hydraulic results have changed. Restore the original workbook or run again.');
  check([m,j,k].every(x=>Number.isInteger(x)&&x>=0)&&m<=1&&j<(m?d.links:d.nodes).length&&k<t.length);
  return {r,bytes:enc.encode(d.geo),pressure:d.pressure,unit:d.flow,name:d.name,m,j,k}
 })
}

