
function objectFormats(bytes){
 const kinds={JUNCTIONS:'Junction',RESERVOIRS:'Reservoir',TANKS:'Tank',PIPES:'Pipe',PUMPS:'Pump',VALVES:'Valve'};
 const labels=[null,new Map(),new Map()];
 let section='';
 for(const line of new TextDecoder().decode(bytes).split(/\r?\n/)){
  const token=line.split(';')[0].trim().split(/\s+/)[0];
  if(token.startsWith('[')){section=token.slice(1,-1).toUpperCase();continue}
  const kind=kinds[section];
  if(token&&kind)labels[['Pipe','Pump','Valve'].includes(kind)?2:1].set(token.toUpperCase(),kind);
 }
 return labels;
}
import {explore} from './map.mjs';
function checkUI(r){
 const ev=$('event'),asset=$('asset');
 function check(m,j,k){
  if(asset.selectedIndex!==j||+$('event').value!==k||$('metric').selectedIndex!==m)throw Error('Selection mismatch');
  let v=r.rows[k][m+1][j],expected=Math.abs(v)<.001&&v!==0?v.toExponential(2):v.toFixed(3);
  if(!$('value').textContent.startsWith(expected+' ')||!$('trend').querySelector('polyline'))throw Error('Trend mismatch');
 }
 check(0,0,0);if(r.rows.length>1){$('next').click();check(0,0,1);}
 ev.value=ev.max;ev.dispatchEvent(new Event('input'));
 for(let [m,kind] of [[1,'link'],[0,'node']]){
  let a=$('map').querySelectorAll('[data-'+kind+']');
  if(a.length!==(m?r.links:r.nodes).length)throw Error('Incomplete map '+kind+' '+a.length);
  a[a.length-1].dispatchEvent(new MouseEvent('click',{bubbles:true}));check(m,a.length-1,r.rows.length-1);
 }
 $('metric').selectedIndex=1;$('metric').dispatchEvent(new Event('change'));check(1,0,r.rows.length-1);
 $('metric').selectedIndex=0;$('metric').dispatchEvent(new Event('change'));ev.value=0;ev.dispatchEvent(new Event('input'));check(0,0,0)
}
const $=id=>document.getElementById(id), show=s=>{
 const detail=$('note14')
 if(detail)detail.replaceChildren()
 $('state').textContent=s
};
$('file').onchange=()=>$('model').value='My INP';
async function run(name,qa=false,embedded=null){ $("analysis").hidden=true;
 busy(true);
 try{
 const {solve}=await import('./solver.mjs');
 show('Solving '+name);
 const file=$('file').files[0], custom=name==='My INP';
 if(custom&&!file)throw Error('Choose an INP file');
 const src=embedded?new Response(embedded):custom?file:await fetch('/'+name+'.inp');
 if(!custom&&!src.ok)throw Error('Choose your L-TOWN.inp with the file picker.');
 if(custom&&file.size>12000000)throw Error("INP exceeds 12 MB");
 const bytes=new Uint8Array(await src.arrayBuffer());
 const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),v=>v.toString(16).padStart(2,'0')).join('');
 const r=await solve(bytes),tag=crypto.randomUUID().slice(0,7);
 const unit=['CFS','GPM','MGD','IMGD','AFD','LPS','LPM','MLD','CMH','CMD','CMS'][r.units];
 const pressure=new TextDecoder().decode(bytes).match(/^\s*PRESSURE\s+(PSI|KPA|METERS|BAR|FEET)\b/im)?.[1]|| (r.units<5?'PSI':'METERS');
 await Excel.run(async c=>{
 const add=k=>c.workbook.worksheets.add(k+' '+tag);
 const info=add('Run');
 info.getRange('A1:B8').values=[['WaterAI WASM','Writing'],['Model',custom?"'"+file.name:name],['Engine',r.version],['Events',r.rows.length],['Seconds',r.duration],['SHA256',hash],['Pressure',pressure],['Flow',unit]];
 info.getRange('A1:B8').format.autofitColumns();info.activate();await c.sync();
 for(const [k,ids,i,u] of [['Pressure',r.nodes,1,pressure],['Flow',r.links,2,unit]]){
 const sh=add(k),head=sh.getRangeByIndexes(0,0,1,ids.length+1);
 head.numberFormat=[Array(ids.length+1).fill('@')];await c.sync();
 head.values=[['Seconds | '+u,...ids.map(v=>/^[=+@-]/.test(v)?"'"+v:v)]];
 head.format.fill.color='#164565';head.format.font.color='white';
 const labels=objectFormats(bytes)[i];
 const kinds=r.objectLabels[i-1] || ids.map(id=>labels.get(id.toUpperCase())||(i===1?'Node':'Link'));
 head.numberFormat=[['0;-0;0;"Time (s) | '+u+'"',...kinds.map(t=>'0;-0;0;"'+t+' "@')]];
 head.format.font.bold=true;head.format.rowHeight=28;
 head.format.horizontalAlignment='Center';head.format.verticalAlignment='Center';
 head.format.columnWidth=Math.max(88,Math.max(...ids.map((id,j)=>id.length+kinds[j].length+2))*7);
 const times=sh.getRangeByIndexes(1,0,r.rows.length,1);
 times.format.columnWidth=121;times.format.font.bold=true;times.format.fill.color='#E5F3F8';
 sh.activate();sh.getRange('A1').select();await c.sync();
 sh.freezePanes.freezeAt('A1');await c.sync();
 info.activate();await c.sync();

 const step=Math.min(80,Math.floor(80000/(ids.length+1)));for(let j=0;j<r.rows.length;j+=step){
 show(k+' · '+j+' / '+r.rows.length);
 const a=r.rows.slice(j,j+step).map(v=>[v[0],...v[i]]);
 sh.getRangeByIndexes(j+1,0,a.length,ids.length+1).values=a;await c.sync()
 }}
 await storeRun(c,r,bytes,tag,pressure,unit,hash,custom?file.name:name);
 const view=explore(r,bytes,tag,pressure,unit);
if(qa)checkUI(r);
info.getRange('A9:B12').values=[['Mapped nodes',view.count],['Mapped links',view.edges],['Interface checks',qa?'PASS':'Interactive'],['Duration (h)',r.duration/3600]];
info.getRange('A1:B1').format.fill.color='#10324a';info.getRange('A1:B1').format.font.color='white';
info.getRange('A1:B12').format.autofitColumns();
if(qa){
 const v=[1,r.links.length-1,r.rows.length-1];selectView(...v);
 c.workbook.worksheets.getItem('Map '+tag).getRange('C1:E1').values=[v];c.workbook.settings.add('WaterAI.selected',tag)
}
info.getRange('B1').values=[['Complete']];await c.sync()
 });
 if(active14&&active14.hash===hash){
 await save14({...active14,run:tag})
 await Excel.run(async c=>{const sh=c.workbook.worksheets.getItem(active14.names.Run[0]);const col=sh.getRange('A1:A50');col.load('values');await c.sync();const row=col.values.findIndex(r=>r[0]==='Status');if(row>=0)sh.getCell(row,2).values=[['Verified source '+hash]];await c.sync()})
 }current=tag;await refresh();$('saved').value=tag;show(name+' complete · '+r.rows.length+' events · '+tag)
 }catch(e){$('analysis').hidden=true;if(qa)await Excel.run(async c=>{const s=c.workbook.worksheets.getFirst();s.getRange('B1').values=[['QA: '+e.message]];await c.sync()});
show('Failed: '+e.message+' '+JSON.stringify(e.debugInfo||{}));console.error(e)}
 finally{busy(false)}
}
import {storeRun,pin,listRuns,restore} from './persist.mjs';
let current='',testing=false;
function busy(flag){
 for(const id of ['run','saved','load','pin','model','file'])$(id).disabled=flag
}
async function refresh(){
 const {runs,preferred}=await listRuns();
 $('saved').replaceChildren(...runs.map(([tag,name])=>new Option(name+' · '+tag,tag)));
 $('library').hidden=!runs.length;
 if(runs.length)$('saved').value=runs.some(([tag])=>tag===preferred)?preferred:runs.at(-1)[0];
 return runs.length
}
async function signal(text){
 if(!testing)return;
 await Excel.run(async c=>{c.workbook.worksheets.getFirst().getRange('B1').values=[['QA: '+text]];await c.sync()})
}
function selectView(m,j,k){
 $('metric').selectedIndex=m;$('metric').dispatchEvent(new Event('change'));
 $('asset').selectedIndex=j;$('event').value=k;$('event').dispatchEvent(new Event('input'))
}
async function load(){
 const tag=$('saved').value;busy(true);$('analysis').hidden=true;
 try{
  const {r,bytes,pressure,unit,name,m,j,k}=await restore(tag,show);
  explore(r,bytes,tag,pressure,unit);selectView(m,j,k);current=tag;
  if(testing){
   const v=r.rows[k][m+1][j];
   if(m!==1||j!==r.links.length-1||k!==r.rows.length-1||!$('value').textContent.startsWith((Math.abs(v)<.001&&v!==0?v.toExponential(2):v.toFixed(3))+' '))throw Error('Saved selection lost');
   selectView(0,0,0);checkUI(r);selectView(m,j,k);await signal('RESTORED '+tag+' '+m+' '+j+' '+k)
  }
  show((active14&&tag!==active14.run?'Historical results · ':'')+'Restored '+name+' · '+tag+' · '+r.rows.length+' events')
 }catch(e){$('analysis').hidden=true;show('Restore failed · '+e.message);await signal('FAILED '+e.message)}
 finally{busy(false)}
}
$('load').onclick=load;
$('pin').onclick=async()=>{busy(true);try{await pin(current);show('View pinned. Save the workbook to keep this selection.')}catch(e){show(e.message)}finally{busy(false)}};
Office.onReady(async info=>{
 try{
  busy(true);
  testing=(await fetch('/qa')).ok;
  const marker=await Excel.run(async c=>{
    const v=c.workbook.worksheets.getFirst().getRange('A1');v.load('values');await c.sync();return v.values[0][0]
  });
  if(marker==='WaterAI-MCP:restore'){testing=true;await restore14();if(active14&&(await check14()).delta.length)throw Error('Saved worksheet mismatch')}
  if(/^WaterAI-MCP:(Net1|Net3|L-TOWN|INP_[0-9a-f]{16})$/.test(marker)){
    testing=true;
    const raw=await Excel.run(async c=>{
      const v=c.workbook.worksheets.getFirst().getRange('A2:A501');v.load('values');await c.sync();
      return v.values.map(row=>row[0]).join('')
    });
    const bytes=Uint8Array.from(atob(raw),x=>x.charCodeAt(0));
    if(!bytes.length||bytes.length>10000000)throw Error('Invalid scenario size');
    await launch14(marker,bytes);
    return
  }
  if(!testing)$('model').options[2].remove();
  $('run').onclick=()=>run($('model').value);
  if(!testing){panel14();try{if(await restore14()){$('model').value='Committed worksheets';$('note14').textContent='Restored '+active14.name+' · '+active14.history.length+' commits'}}catch(e){active14=null;$('note14').textContent='Blocked input restoration: '+e.message;$('menu14').parentElement.open=true}}
  if(await refresh()){await load();return}
  if(testing){
   const n=await Excel.run(async c=>{let v=c.workbook.worksheets.getFirst().getRange('A1');v.load('values');await c.sync();return v.values[0][0]});
   if(/^WaterAI-QA:(Net1|Net3|L-TOWN)$/.test(n)){await run(n.slice(11),true);return}
  }
  show('Ready · '+info.host)
 }catch(e){show('Startup failed · '+e.message);await signal('FAILED '+e.message)}
 finally{busy(false)}
});


const schemas={
 README:'Field|Model information',Run:'Parameter|Value|Unit / note',Options:'Option|Value',
 Junctions:'ID Elevation Demand Pattern Comment',Reservoirs:'ID Head Pattern',Tanks:'ID Elevation InitLevel MinLevel MaxLevel Diameter MinVol VolCurve Overflow',Pipes:'ID Node1 Node2 Length Diameter Roughness MinorLoss Status',Pumps:'ID|Node1|Node2|Head Curve|Power|Speed|Pattern|Parameters',Valves:'ID Node1 Node2 Diameter Type Setting MinorLoss',Curves:'ID X-Value Y-Value',Patterns:'ID Step Multiplier',Controls:'Link ID|Status|Node ID|Condition|Level|Original Statement',Demands:'Junction Demand Pattern Category',Times:'Parameter Value',Coordinates:'Node X-Coord Y-Coord',Energy:'Parameter Value',Reactions:'Parameter Value',Report:'Parameter Value',Backdrop:'Parameter|Value 1|Value 2|Value 3|Value 4',
 Rules:'Statement',Status:'Link Setting',Emitters:'Junction Coefficient',Quality:'Node Quality',Sources:'Node Type Strength Pattern',Mixing:'Tank Model Fraction',Vertices:'Link X Y',Labels:'X Y Label Anchor',Tags:'Object ID Tag',Title:'Statement'}
const numeric={Junctions:[1,2],Reservoirs:[1],Tanks:[1,2,3,4,5,6],Pipes:[3,4,5,6],Pumps:[4,5],Valves:[3,5,6],Curves:[1,2],Patterns:[1,2],Demands:[1],Coordinates:[1,2],Vertices:[1,2],Labels:[0,1],Emitters:[1],Quality:[1],Sources:[2],Mixing:[2]}
const nodes=['Junctions','Reservoirs','Tanks'],links=['Pipes','Pumps','Valves'],unique=[...nodes,...links,'Coordinates','Status','Quality','Emitters','Sources','Mixing']
function parseModel(text,name){
 const lines=text.split(/(\r\n|\n|\r)/),tables={},steps=new Map(),extras=new Set()
 function init(s){let h=schemas[s];tables[s]={h:h.split(h.includes('|')?'|':' '),rows:[],tokens:[]}}
 Object.keys(schemas).slice(0,19).forEach(init)
 let s
 for(let i=0;i<lines.length;i+=2){
 let l=lines[i],m=l.match(/^\s*\[([^\]]+)\]/)
 if(m){let k=m[1].toUpperCase();if(k==='END')break;s=Object.keys(schemas).find(n=>n.toUpperCase()===k&&n!=='Run'&&n!=='README')
 if(!s)extras.add(k);else if(!tables[s])init(s);continue}
 if(!s)continue
 const f=l.match(/^(("[^"]*"|[^";])*)(?:;(.*))?$/),part=f?f[1]:l.split(';')[0],comment=f?.[3]?.trim()||''
 const tok=Array.from(part.matchAll(/"[^"]*"|\S+/g)),v=tok.map(x=>x[0]);if(!v.length)continue
 const t=tables[s],up=v.map(x=>x.toUpperCase())
 function add(a,idx=a.map((_,k)=>k)){
 const row=t.h.map((_,k)=>{let x=a[k]??'';return numeric[s]?.includes(k)&&x!==''&&Number.isFinite(+x)?+x:x})
 t.rows.push(row);t.tokens.push({i,idx:idx.map(k=>tok[k]&&[tok[k].index,tok[k][0].length])})
 }
 if(s==='Patterns'){for(let j=1;j<v.length;j++){let step=(steps.get(v[0])||0)+1;steps.set(v[0],step);add([v[0],step,v[j]],[0,-1,j])}}
 else if(s==='Pumps'){let ix=['HEAD','POWER','SPEED','PATTERN'].map(x=>{let j=up.indexOf(x,3);return j<0?-1:j+1});add([...v.slice(0,3),...ix.map(j=>v[j]),v.slice(3).join(' ')],[0,1,2,...ix,-1])}
 else if(s==='Junctions')add([v[0],v[1],v[2],v[3],comment])
 else if(s==='Demands')add([v[0],v[1],v[2],v.slice(3).join(' ')||comment])
 else if(s==='Controls')add([v[1],v[2],up[3]==='IF'?v[5]:'',up[3]==='IF'?v[6]:v[4],v.slice(up[3]==='IF'?7:5).join(' '),part.trim()])
 else if(['Options','Times','Energy','Reactions','Report'].includes(s)){
 let n=/^(SPECIFIC GRAVITY|DEMAND MULTIPLIER|DEMAND MODEL|MINIMUM PRESSURE|REQUIRED PRESSURE|PRESSURE EXPONENT|EMITTER EXPONENT|HYDRAULIC TIMESTEP|QUALITY TIMESTEP|RULE TIMESTEP|PATTERN TIMESTEP|PATTERN START|REPORT TIMESTEP|REPORT START|START CLOCKTIME)\b/.test(up.join(' '))?2:1
 add([v.slice(0,n).join(' '),v.slice(n).join(' ')])}
 else if(s==='Rules'||s==='Title')add([part.trim()])
 else add(v)
 }
 const opt=k=>tables.Options.rows.find(r=>r[0].toUpperCase()===k)?.[1]
 const count=arr=>arr.reduce((n,k)=>n+tables[k].rows.length,0)
 tables.README.rows=[['Source',name],['Flow units',opt('UNITS')||'EPANET default'],['Headloss',opt('HEADLOSS')||'EPANET default'],['Other sections preserved',Array.from(extras).join(', ')||'None'],['Editing','Validate, review and apply in WaterAI. Existing numeric parameters only.'],['Demand categories','Where Demands exists it replaces junction base demand.'],['Source preservation','Complete source and committed versions stored separately.']]
 tables.Run.rows=[['Status','Inputs','Compare saved run SHA256 with committed model'],['Nodes',count(nodes),'objects'],['Links',count(links),'objects'],...tables.Times.rows.map(r=>[...r,'INP'])]
 return {lines,tables}
}
function changes(model,actual){
 let {tables,lines}=model,out=lines.slice(),delta=[],patches=new Map()
 const demands=new Set(tables.Demands.rows.map(r=>String(r[0]).toLowerCase()))
 for(const [s,t] of Object.entries(tables)){
 let a=actual[s];if(!a||a.length!==t.rows.length)throw Error(s+' row count changed. Restore original records.')
 let keys=new Map()
 const key=r=>JSON.stringify(s==='Patterns'?r.slice(0,2):r[0])
 if(unique.includes(s)||s==='Patterns')t.rows.forEach((r,i)=>keys.set(key(r),i))
 let seen=new Set()
 a.forEach((row,i)=>{
 const j=keys.size?keys.get(key(row)):i,old=t.rows[j]
 function fail(k,why){throw Error(s+' row '+(i+2)+' ['+row[0]+'] '+t.h[k]+': '+why)}
 if(!old||seen.has(j))fail(0,'duplicate or unknown ID / step');seen.add(j)
 row.forEach((x,k)=>{
 if(x===old[k])return
 const token=t.tokens[j],pos=token?.idx[k]
 if(!numeric[s]?.includes(k)||!pos||typeof old[k]!=='number'||(s==='Patterns'&&k===1))fail(k,'protected field or invalid reference. Edit the source INP.')
 if(typeof x!=='number'||!Number.isFinite(x))fail(k,'finite number required')
 if(s==='Junctions'&&k===2&&demands.has(row[0].toLowerCase()))fail(k,'edit the Demands categories instead')
 if(['Length','Diameter','Roughness','Power'].includes(t.h[k])&&x<=0)fail(k,'must be positive')
 if(['MinorLoss','MinVol','Speed','Coefficient'].includes(t.h[k])&&x<0)fail(k,'negative value')
 if(s==='Tanks'&&!(row[3]<=row[2]&&row[2]<=row[4]&&row[3]<row[4]))fail(k,'inconsistent tank levels')
 if(s==='Valves'&&row[4].toUpperCase()==='GPV')fail(k,'curve ID')
 if(!patches.has(token.i))patches.set(token.i,[])
 patches.get(token.i).push([...pos,String(x)])
 delta.push({sheet:s,row:i+2,id:row[0],field:t.h[k],before:old[k],value:x})
 })
 })
 }
 for(const [i,p] of patches)for(const [start,len,x] of p.sort((a,b)=>b[0]-a[0]))out[i]=out[i].slice(0,start)+x+out[i].slice(start+len)
 return {text:out.join(''),delta}
}

const utf=new TextEncoder(), decodeInp=b=>new TextDecoder('utf-8',{fatal:true,ignoreBOM:true}).decode(b)
async function fingerprint14(text){return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',utf.encode(text))),v=>v.toString(16).padStart(2,'0')).join('')}
let active14=null,preview14=null
const key14='WaterAI.inputs14'
async function inspect14(text,name){
 const model=parseModel(text,name),t=model.tables
 const ids=arr=>new Set(arr.flatMap(s=>t[s].rows.map(r=>r[0])))
 const ns=ids(nodes),ls=ids(links),ps=ids(['Patterns']),cs=ids(['Curves'])
 for(const group of [nodes,links]){
 const seen=new Set()
 for(const s of group)t[s].rows.forEach((r,i)=>{
 function err(k,msg){throw Error(s+' row '+(i+2)+' ['+r[0]+'] '+t[s].h[k]+': '+msg)}
 if(seen.has(r[0]))err(0,'duplicate ID');seen.add(r[0])
 if(group===links)for(let k of [1,2])if(!ns.has(r[k]))err(k,'missing node '+r[k])
 const n={Pipes:6,Tanks:7,Reservoirs:2,Junctions:2,Valves:6,Pumps:3}[s]
 for(let k=0;k<n;k++)if(r[k]===''||(numeric[s]?.includes(k)&&typeof r[k]!=='number'&&!(s==='Valves'&&k===5&&r[4].toUpperCase()==='GPV')))err(k,'required value')
 if(s==='Valves'&&!['PRV','PSV','PBV','FCV','TCV','GPV','PCV'].includes(r[4].toUpperCase()))err(4,'unknown type')
 if(s==='Tanks'&&!(r[3]<=r[2]&&r[2]<=r[4]&&r[3]<r[4]))err(2,'tank bounds')
 const pk={Junctions:3,Reservoirs:2,Pumps:6}[s],ck={Pumps:3,Tanks:7}[s]
 if(r[pk]&&!ps.has(r[pk]))err(pk,'unknown pattern')
 if(r[ck]&&!cs.has(r[ck]))err(ck,'unknown curve')
 })
 }
 const idsJ=ids(["Junctions"]);t.Demands.rows.forEach((r,i)=>{if(!idsJ.has(r[0])||typeof r[1]!=='number'||r[2]&&!ps.has(r[2]))throw Error('Demands row '+(i+2)+' ['+r[0]+'] invalid junction, demand or pattern')})
 t.Controls.rows.forEach((r,i)=>{if(!ls.has(r[0])||r[2]&&!ns.has(r[2]))throw Error('Controls row '+(i+2)+' ['+r[0]+'] invalid link or node')})
 const {Project,Workspace}=await import('./index.mjs'),engine=(await import('./engine/index.mjs')).default
 const w=new Workspace();await w.loadModuleVersion(()=>engine({}));const p=new Project(w)
 w.writeFile('input.inp',utf.encode(text));p.open('input.inp','check.rpt','out.bin')
 try{model.index=[...[[0,p.getNodeId,ns],[2,p.getLinkId,ls]].map(([k,fn,set])=>{
 let a=Array.from({length:p.getCount(k)},(_,i)=>fn(i+1));if(a.length!==set.size||a.some(x=>!set.has(x)))throw Error('EPANET object mapping conflict');return a})]}finally{p.close()}
 return model
}
const safe14=x=>typeof x==='string'&&/^[=+@'-]/.test(x)?"'"+x:x
async function save14(m){
 let json=JSON.stringify(m),digest=await fingerprint14(json)
 await Excel.run(async c=>{
 const sh=c.workbook.worksheets.add('WI_'+crypto.randomUUID().replaceAll('-','').slice(0,12))
 const blocks=json.match(/[\s\S]{1,12000}/g).map(s=>['~'+s])
 sh.getRangeByIndexes(0,0,blocks.length,1).values=blocks
 sh.visibility='VeryHidden';sh.load('name');await c.sync()
 c.workbook.settings.add(key14,JSON.stringify([sh.name,blocks.length,digest]));await c.sync()
 })
 active14=m;preview14=null
}
async function restore14(){
 const data=await Excel.run(async c=>{
 const setting=c.workbook.settings.getItemOrNullObject(key14);setting.load('value');await c.sync()
 if(setting.isNullObject)return null
 const [sheet,n,hash]=JSON.parse(setting.value)
 if(!/^WI_[a-f0-9]+$/.test(sheet)||n>5000)throw Error('Bad model metadata')
 const r=c.workbook.worksheets.getItem(sheet).getRangeByIndexes(0,0,n,1);r.load('values');await c.sync()
 const json=r.values.map(a=>a[0].slice(1)).join('')
 if(await fingerprint14(json)!==hash)throw Error('Input snapshot checksum failed')
 return JSON.parse(json)
 })
 if(data){if(await fingerprint14(data.text)!==data.hash)throw Error('Model hash mismatch');const model=await inspect14(data.text,data.name)
 if(JSON.stringify(data.index)!==JSON.stringify(model.index))throw Error('ID map mismatch')}
 active14=data;preview14=null
 return data
}
async function generate14(bytes,name){
 const text=decodeInp(bytes),model=await inspect14(text,name),hash=await fingerprint14(text)
 const m={name,text,hash,index:model.index,history:[],names:{},run:null}
 await Excel.run(async c=>{
 const sheets=c.workbook.worksheets;sheets.load('items/name');await c.sync()
 const used=new Set(sheets.items.map(s=>s.name.toLowerCase()))
 for(const [s,t] of Object.entries(model.tables)){
 const suffix=crypto.randomUUID().slice(0,7),nm=used.has(s.toLowerCase())?s+' '+suffix:s
 const sh=sheets.add(nm),n=t.rows.length,w=t.h.length
 const range=sh.getRangeByIndexes(0,0,n+1,w)
 const formats=t.h.map((_,k)=>numeric[s]?.includes(k)?'General':'@')
 range.numberFormat=Array.from({length:n+1},()=>formats)
 range.values=[t.h,...t.rows.map(r=>r.map(safe14))]
 let tbl=sh.tables.add(range,true);tbl.name='WI_'+s+'_'+suffix;tbl.style='TableStyleMedium2';tbl.showBandedRows=true;tbl.showFilterButton=true
 const hdr=tbl.getHeaderRowRange();hdr.format.fill.color='#17699C';hdr.format.font.color='white';hdr.format.font.bold=true;hdr.format.rowHeight=23
 sh.freezePanes.freezeRows(1)
 t.h.forEach((h,k)=>{range.getColumn(k).format.columnWidth=Math.max(92,Math.min(370,Math.max(h.length+4,...t.rows.slice(0,500).map(r=>String(r[k]).length+2))*7))})
 m.names[s]=[nm,'WI_'+s+'_'+suffix]
 await c.sync()
 }
 })
 await save14(m)
 return m
}
async function check14(){
 if(!active14)throw Error('Generate or restore inputs first')
 const m=active14,model=parseModel(m.text,m.name),actual={}
 await Excel.run(async c=>{
 for(const [s,t] of Object.entries(model.tables)){
 const [nm,id]=m.names[s],tbl=c.workbook.worksheets.getItem(nm).tables.getItem(id)
 const r=tbl.getRange();r.load('values,formulas');await c.sync()
 const values=r.values;let [h,...rows]=values
 if(h.join('|')!==t.h.join('|'))throw Error(s+' column names changed')
 if(!t.rows.length&&rows.length===1&&rows[0].every(x=>x===''))rows=[]
 r.formulas.forEach((row,i)=>row.forEach((x,k)=>{if(typeof x==='string'&&x.startsWith('=')&&x!==values[i][k])throw Error(s+' row '+(i+1)+' formulas are not inputs')}))
 actual[s]=rows
 }
 })
 const ri=actual.Run.find(r=>r[0]==='Status')
 if(ri&&ri[2]==='Outdated'||ri&&ri[2]==='Verified source '+m.hash)ri[2]=model.tables.Run.rows[0][2]
 const result=changes(model,actual)
 if(result.delta.length)await inspect14(result.text,m.name)
 return result
}
async function apply14(expected){
 const a=await check14()
 if(!a.delta.length||await fingerprint14(a.text)!==expected)throw Error('Changes differ from authorized preview')
 const m={...active14,text:a.text,hash:expected,history:[...active14.history,{at:new Date().toISOString(),changes:a.delta,previous:active14.hash}],run:null}
 await save14(m)
 await Excel.run(async c=>{
 const sh=c.workbook.worksheets.getItem(m.names.Run[0]);sh.getRange('C2').values=[['Outdated']];await c.sync()
 })
}



async function launch14(marker,bytes){
 const name=marker.split(':')[1]
 await generate14(bytes,name)
 const result=await check14()
 if(result.delta.length)throw Error('Initial worksheet mismatch')
 const expected=await Excel.run(async c=>{const a=c.workbook.worksheets.getFirst().getRange('C1');a.load('values');await c.sync();return a.values[0][0]})
 if(expected){
 await signal('INPUTS')
 for(let i=0;i<120;i++){
 await new Promise(r=>setTimeout(r,500))
 const ok=await Excel.run(async c=>{const a=c.workbook.worksheets.getFirst().getRange('D1');a.load('values');await c.sync();return a.values[0][0]})
 if(ok==='APPLY'){await apply14(expected);break}
 }
 if(active14.hash!==expected)throw Error('No matching worksheet approval')
 }
 await run(name,true,utf.encode(active14.text))
}

function panel14(){
 const section=document.createElement('section')
 section.innerHTML='<details><summary style="cursor:pointer;font-weight:bold">Model inputs</summary><label><input type="checkbox" id="auto14" checked style="width:auto"> Generate on INP selection</label><div id="menu14"></div><pre id="note14" style="white-space:pre-wrap;overflow-wrap:anywhere;max-height:220px;overflow:auto"></pre></details>'
 $('library').before(section)
 const note=(v,status='Model inputs')=>{show(status);$('note14').textContent=v}
 const option=new Option('Committed worksheets','Committed worksheets')
 $('model').add(option)
 let locked=false
 async function act(fn){
 if(locked)return
 locked=true;busy(true);show('Working…')
 try{await fn()}catch(e){section.firstChild.open=true;show(e.message)}
 finally{busy(false);locked=false}
 }
 function button(label,fn){
 const b=document.createElement('button');b.textContent=label;b.style.cssText='width:100%;margin-top:5px;white-space:normal';b.onclick=()=>act(fn);$('menu14').append(b)
 }
 async function generate(reuse=false){
 const file=$('file').files[0],id=$('model').value
 if(active14&&(await check14()).delta.length)throw Error('Pending edits. Apply or undo before changing models.')
 const again=reuse||id===option.value
 const bytes=again?utf.encode(active14.text):id==='My INP'?new Uint8Array(await file.arrayBuffer()):new Uint8Array(await (await fetch('/'+id+'.inp')).arrayBuffer())
 const old=active14
 await generate14(bytes,again?old.name:id==='My INP'?file.name:id)
 if(again)await save14({...active14,history:old.history,run:old.run})
 $('model').value=option.value;section.firstChild.open=true
 note('Active tables (previous sets retained)\n'+Object.values(active14.names).map(r=>r[0]).join(', '),'Model ready · '+active14.name)
 }
 button('Generate Model Worksheets',()=>generate())
 button('Refresh Model Worksheets',()=>generate(true))
 button('Validate Model Worksheets',async()=>{
 const a=await check14();preview14=await fingerprint14(a.text)
 note(a.delta.length?'Review before applying\n'+a.delta.map(e=>e.sheet+' '+e.row+' · '+e.id+' '+e.field+' '+e.before+' → '+e.value).join('\n'):'Valid · no pending changes')
 })
 button('Apply Worksheet Changes to Model',async()=>{
 if(!preview14)throw Error('Validate first. Review proposed changes, then click Apply to authorize.')
 await apply14(preview14);$('model').value=option.value
 note('Committed. Earlier results are outdated. Run model to simulate.','Inputs changed · saved views are historical')
 })
 button('Restore Model from Saved Workbook',async()=>{if(!await restore14())throw Error('No saved input snapshot');$('model').value=option.value;note('Restored '+active14.name+' · '+active14.history.length+' commits. Validate to check pending edits.')})
 function download(xlsx){return async()=>{
 if((await check14()).delta.length)throw Error('Apply or undo pending changes first')
 const a=document.createElement('a');a.download='WaterAI-'+active14.hash.slice(0,10)+(xlsx?'.xlsx':'.inp')
 a.href=URL.createObjectURL(xlsx?workbook14(active14):new Blob([utf.encode(active14.text)]))
 a.textContent='Save '+a.download;note('','Export prepared');$('note14').append(a);a.click()
 }}
 button('Export Model Input Workbook',download(true));button('Export EPANET INP File',download(false))
 button('View modification history',()=>note(JSON.stringify(active14?.history||[],null,2)))
 $('file').onchange=()=>{$('model').value='My INP';show('INP selection changed');if($('auto14').checked)act(()=>generate())}
 $('run').onclick=()=>act(async()=>{
 if($('model').value!==option.value){
 if(!$('auto14').checked)return run($('model').value)
 await generate()
 }
 if((await check14()).delta.length)throw Error('Review and apply pending edits before running')
 await run(active14.name,false,utf.encode(active14.text))
 })
}

function pack14(entries){
 const data=[],directory=[]
 let offset=0
 function words(...list){const b=[];for(let [x,n] of list)for(let i=0;i<n;i++){b.push(x&255);x>>>=8}return new Uint8Array(b)}
 for(let [path,xml] of Object.entries(entries)){
 const nm=utf.encode(path),b=utf.encode(xml),n=b.length
 let crc=-1
 for(let x of b){crc^=x;for(let j=0;j<8;j++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
 const common=words([20,2],[0,4],[0,2],[33,2],[~crc,4],[n,4],[n,4],[nm.length,2],[0,2])
 data.push(words([0x04034b50,4]),common,nm,b)
 directory.push(words([0x02014b50,4],[20,2]),common,words([0,4],[0,2],[0,4],[offset,4]),nm)
 offset+=30+nm.length+n
 }
 let count=Object.keys(entries).length
 return new Blob([...data,...directory,words([0x06054b50,4],[0,4],[count,2],[count,2],[directory.reduce((n,b)=>n+b.length,0),4],[offset,4],[0,2])],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
}
function workbook14(m){
 const a='http://schemas.openxmlformats.org/',main=a+'spreadsheetml/2006/main',rel=a+'officeDocument/2006/relationships',pkg=a+'package/2006/relationships'
 const x=v=>String(v).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
 const links=rows=>'<Relationships xmlns="'+pkg+'">'+rows.map(([type,target],i)=>'<Relationship Id="r'+i+'" Type="'+rel+'/'+type+'" Target="'+target+'"/>').join('')+'</Relationships>'
 let files={'_rels/.rels':links([['officeDocument','xl/workbook.xml']])},types='',sheets='',rs=[]
 function add(path,type,content){files[path]=content;types+='<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+type+'+xml"/>'}
 const tables=parseModel(m.text,m.name).tables
 tables.README.rows.push(['SHA256',m.hash])
 tables.Run.rows[0]=['Status',m.run||'Inputs only','Standalone input export']
 if(m.history.length)tables.History={h:['Time','Sheet','ID','Parameter','Before','After'],rows:m.history.flatMap(v=>v.changes.map(e=>[v.at,e.sheet,e.id,e.field,e.before,e.value]))}
 Object.entries(tables).forEach(([s,t],i)=>{
 let k=i+1,ref='A1:'+String.fromCharCode(64+t.h.length)+Math.max(2,t.rows.length+1)
 const path='worksheets/sheet'+k+'.xml'
 sheets+='<sheet name="'+s+'" sheetId="'+k+'" r:id="r'+i+'"/>'
 rs.push(['worksheet',path])
 files['xl/worksheets/_rels/sheet'+k+'.xml.rels']=links([['table','../tables/table'+k+'.xml']])
 add('xl/'+path,'worksheet','<worksheet xmlns="'+main+'" xmlns:r="'+rel+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+t.h.map((h,j)=>'<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+Math.min(70,Math.max(16,h.length+4,...t.rows.slice(0,300).map(r=>String(r[j]).length+2)))+'" customWidth="1"/>').join('')+'</cols><sheetData>'+[t.h,...t.rows].map((r,j)=>'<row r="'+(j+1)+'">'+r.map(v=>typeof v==='number'?'<c><v>'+v+'</v></c>':'<c t="inlineStr" s="1"><is><t xml:space="preserve">'+x(v)+'</t></is></c>').join('')+'</row>').join('')+'</sheetData><tableParts count="1"><tablePart r:id="r0"/></tableParts></worksheet>')
 add('xl/tables/table'+k+'.xml','table','<table xmlns="'+main+'" id="'+k+'" name="WI_'+s+'" displayName="WI_'+s+'" ref="'+ref+'" totalsRowShown="0"><autoFilter ref="'+ref+'"/><tableColumns count="'+t.h.length+'">'+t.h.map((h,j)=>'<tableColumn id="'+(j+1)+'" name="'+x(h)+'"/>').join('')+'</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>')
 })
 add('xl/workbook.xml','sheet.main','<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets>'+sheets+'</sheets></workbook>')
 add('xl/styles.xml','styles','<styleSheet xmlns="'+main+'"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" applyNumberFormat="1" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
 files['xl/_rels/workbook.xml.rels']=links([...rs,['styles','styles.xml']])
 files['[Content_Types].xml']='<Types xmlns="'+a+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+types+'</Types>'
 return pack14(files)
}
