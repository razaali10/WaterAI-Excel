import {library} from './uploads.mjs';
import {spawn} from 'node:child_process';
import {randomBytes} from 'node:crypto';
import {setTimeout as delay} from 'node:timers/promises';
import fs from 'node:fs';
import path from 'node:path';
import {pathToFileURL,fileURLToPath} from 'node:url';
import {createInterface} from 'node:readline';
import {createHash} from 'node:crypto';
import {execFileSync} from 'node:child_process';
const root=process.env.WATERAI_ROOT||'D:/WaterAI/Workbooks/Verified-1.0';
const app=path.join(process.env.LOCALAPPDATA,'Programs','WaterAI-1.0');
const {solve}=await import(pathToFileURL(path.join(app,'solver.mjs')));
const wasm=fs.readFileSync(path.join(app,'engine','EpanetEngine.wasm'));
const model={type:'string',description:'Benchmark Net1, Net3, L-TOWN, imported INP_ ID or exact uploaded filename including .inp'};
const fields={model,metric:{type:'string',enum:['pressure','flow']},asset:{type:'string',description:'Exact node ID for pressure or link ID for flow'},seconds:{type:'integer',minimum:0,description:'Exact event time in seconds. Defaults to final event.'}};
function tool(name,description,properties={},required=Object.keys(properties)){
 return {name:'waterai_'+name,description,inputSchema:{type:'object',properties,required,additionalProperties:false},annotations:{readOnlyHint:true,openWorldHint:false}}
}
const scenarios=path.join(root,'..','WaterAI-Scenarios');
const networkNames=['Net1','Net3','L-TOWN'];
const lib=library(root);
const imported=m=>typeof m==='string'&&/^INP_[a-f0-9]{16}$/.test(m)&&fs.existsSync(path.join(lib.store,m+'.inp'));
function resolveModel(m){
 if(typeof m!=='string')throw Error('Use a model ID or exact .inp upload name');
 if(/\.inp$/i.test(m))return lib.capture(m).model;
 if(imported(m)||networkNames.includes(m))return m;
 throw Error('Use waterai_uploads or waterai_models to find the exact model');
}
function normalize(a){
 const list=a.edits==null||(Array.isArray(a.edits)&&!a.edits.length)?[a]:a.edits;
 if(!Array.isArray(list))throw Error('Expected edits array');
 return list.flatMap(e=>{
  const model=resolveModel(e.model??a.model),id=String(e.id??e.asset??e.pipeId??'');
  if(e.field)return [{model,id,field:e.field,value:e.value}];
  const updates=e.updates??Object.fromEntries(['diameter','roughness','valveSetting','tankLevel','pumpCurve'].filter(k=>Object.hasOwn(e,k)&&e[k]!=null).map(k=>[k,e[k]]));
  return Object.entries(updates).map(([field,value])=>({model,id,field,value}));
 });
}
const utf=new TextEncoder();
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

async function inputs14(a){
 const {action,job,model,section,id}=a
 if(!/^[a-f0-9]{12}$/.test(job)||!(networkNames.includes(model)||imported(model)))throw Error('Use an authorized WaterAI job and exact model')
 const dir=path.resolve(scenarios,job),state=JSON.parse(fs.readFileSync(path.join(dir,'status.json')))
 const r=state.results.find(x=>x.model===model&&x.status==='PASS')
 if(!r?.inputs?.workbookHash)throw Error('Generate a fresh worksheet job first')
 const file=path.resolve(r.workbook)
 if(!file.startsWith(dir+path.sep)||fs.realpathSync(file).toLowerCase()!==file.toLowerCase()||createHash('sha256').update(fs.readFileSync(file)).digest('hex')!==r.inputs.workbookHash)throw Error('Workbook changed. Restore in Excel and authorize a new scenario.')
 const {m,actual}=JSON.parse(execFileSync(process.env.WATERAI_PYTHON||'python',[fileURLToPath(new URL('read14.py',import.meta.url)),file],{windowsHide:true,maxBuffer:64000000}))
 if(createHash('sha256').update(m.text).digest('hex')!==r.sha256)throw Error('Snapshot mismatch')
 const base=parseModel(m.text,m.name)
 for(const [s,t] of Object.entries(base.tables)){
 if(JSON.stringify(actual[s].shift())!==JSON.stringify(t.h))throw Error(s+' headings changed')
 }
 const status=actual.Run.find(row=>row[0]==='Status')
 if(status)status.splice(1,2,...base.tables.Run.rows[0].slice(1))
 const p=changes(base,actual)
 if(p.delta.length)throw Error('Uncommitted changes')
 if(action==='object'){
 const t=base.tables[section]
 if(!t?.rows||typeof id!=='string')throw Error('Supply a section and exact ID')
 return {columns:t.h,records:t.rows.filter(row=>row[0]===id).slice(0,100)}
 }
 if(action==='xlsx'||action==='inp'){
 const dest=path.join(dir,model+'-'+randomBytes(5).toString('hex')+'.'+action)
 fs.writeFileSync(dest,action==='inp'?m.text:Buffer.from(await workbook14(m).arrayBuffer()),{flag:'wx'})
 return {file:dest,sha256:r.sha256}
 }
 if(!['list','validate','restore'].includes(action))throw Error('Unknown worksheet operation')
 return {model,job,run:r.run,status:'PASS',sha256:r.sha256,history:m.history,inventory:Object.fromEntries(Object.entries(base.tables).map(([k,v])=>[k,v.rows.length])),workbook:file}
}
function preview14(a){
 const edits=normalize(a),m=edits[0]?.model
 if(!m||edits.length>30||JSON.stringify(edits).length>24000||edits.some(e=>e.model!==m)||!(networkNames.includes(m)||imported(m)))throw Error('Preview 1 to 30 edits on one registered model')
 const file=path.join(imported(m)?lib.store:path.join(root,'models'),m+'.inp')
 return JSON.parse(execFileSync(process.env.WATERAI_PYTHON||'python',[fileURLToPath(new URL('preview14.py',import.meta.url)),file],{input:JSON.stringify(edits),windowsHide:true,timeout:15000}))
}

const tools=[
 {...tool('worksheets','Read or export a verified WaterAI job snapshot. Use list, validate, restore (read snapshot), object (exact ID), inp or xlsx. Use live_excel to generate, edit_excel for authorized new scenarios.',{job:{type:'string'},model,action:{type:'string',enum:['list','validate','restore','object','xlsx','inp']},section:{type:'string'},id:{type:'string'}},['job','model','action']),annotations:{readOnlyHint:false,destructiveHint:false,openWorldHint:false}},
 tool('uploads','List local AnythingLLM INP attachments and WaterAI-Inbox filenames.'),
 {...tool('import','Accepts exact registered names without extension or external files. Net1, Net3 and L-TOWN are built in. For these call waterai_edit_excel directly for requested edits without asking for a filename. Import a complete .inp from AnythingLLM direct uploads or WaterAI-Inbox by filename. Returns stable model ID and object samples.',{filename:{type:'string'}}),annotations:{readOnlyHint:false,destructiveHint:false,openWorldHint:false}},
 {...tool('edit_excel','Import built-in L-TOWN (168 hours), Net1 or Net3 directly by model name without a filename. Generate model input worksheets, check source object IDs, apply explicitly requested edits in a new scenario and run live Excel, interactive maps and EPyT verification. Use raw IDs like 10 for pipe 10. For one pipe use model,id,diameter,roughness. For multiple edits use edits instead. Use model units. Quote pipeDiameterUnit exactly. Return workbook on PASS or poll waterai_status.',{model,id:{type:'string'},diameter:{type:'number'},roughness:{type:'number'},edits:{type:'array',items:{type:'object',properties:{model,id:{type:'string'},field:{type:'string',enum:['diameter','roughness','valveSetting','tankLevel','pumpCurve']},value:{description:'Number or array of [flow,head] pairs for pumpCurve'}},required:['model','id','field','value']}}},[]),annotations:{readOnlyHint:false,destructiveHint:false,idempotentHint:false,openWorldHint:false}},
 {...tool('live_excel','Generate model input worksheets and create a demand scenario, run live Excel, test interactive maps after reopening, verify all pressures and flows with EPyT. Use model all for Net1, Net3 and L-TOWN. Returns job ID. Always call waterai_status until finished.',{model,demandMultiplier:{type:'number',minimum:0.5,maximum:1.5,description:'Absolute demand multiplier, 1 for baseline, 1.05 for 5 percent increase'}}),annotations:{readOnlyHint:false,destructiveHint:false,idempotentHint:false,openWorldHint:false}},
 tool('status','Wait up to 20 seconds for a WaterAI live Excel job. Repeat with the same job ID while running. Returns EPyT differences and saved map workbook paths.',{job:{type:'string',pattern:'^[0-9a-f]{12}$'}}),
 tool('models','List approved WaterAI models and available Excel snapshots.'),
 tool('run','Run a fresh EPANET hydraulic simulation using the WaterAI Excel WebAssembly engine. Returns run summary and sample IDs.',{model}),
 tool('result','Get a WebAssembly reading and full-run minimum and maximum. Reuses a run only if input bytes match.',fields,['model','metric','asset']),
 tool('excel','Read a saved WaterAI Excel result at an event and its full-run range. Checks input hash. Does not recalculate Excel.',fields,['model','metric','asset'])
];
const models=()=>fs.readdirSync(path.join(root,'models'),{withFileTypes:true}).filter(f=>f.isFile()&&/^[\w -]+\.inp$/i.test(f.name)).map(f=>f.name.slice(0,-4));
let cache;
tools.push({...tools.find(t=>t.name==='waterai_edit_excel'),name:'waterai_preview',description:'Preview explicit requested edits on one registered original model without applying or running. Returns old and new values.',annotations:{readOnlyHint:true,openWorldHint:false}})
async function call(name,a){
 if(name==='waterai_preview')return preview14(a)
 const t=tools.find(x=>x.name===name);
 if(!t)throw Error('Unknown tool');
 if(name==='waterai_worksheets')return inputs14(a);
 if(name==='waterai_uploads')return lib.list();
 if(name==='waterai_import'){
 if(networkNames.includes(a.filename)){
 const model=a.filename,raw=fs.readFileSync(path.join(root,'models',model+'.inp'))
 const {tables}=parseModel(raw.toString('utf8'),model)
 return {model,source:'Registered benchmark',sha256:createHash('sha256').update(raw).digest('hex'),inventory:Object.fromEntries(Object.entries(tables).map(([k,v])=>[k,v.rows.length])),next:'For requested pipe changes call waterai_edit_excel with model,id,diameter,roughness. It generates all Excel tables, checks IDs, validates, runs full duration, verifies EPyT, saves and reopens. Poll waterai_status until finished.'}
 }
 return lib.capture(a.filename)
 }
 if(name==='waterai_edit_excel')a={edits:normalize(a)};
 else if(a.model&&a.model!=='all')a.model=resolveModel(a.model);
 const edit=name==='waterai_edit_excel'; if(edit||name==='waterai_live_excel'||name==='waterai_status'){
  const start=edit||name==='waterai_live_excel';
  const job=start?randomBytes(6).toString('hex'):a.job;
  if(typeof job!=='string'||!/^[a-f0-9]{12}$/.test(job))throw Error('Invalid job ID');
  const dir=path.join(scenarios,job),state=path.join(dir,'status.json');
  if(start){
   const v=edit?1:a.demandMultiplier;
   if(edit){
    if(Object.keys(a).length!==1||!Array.isArray(a.edits)||!a.edits.length||a.edits.length>30||JSON.stringify(a).length>24000||a.edits.some(e=>!e||(!networkNames.includes(e.model)&&!imported(e.model))||typeof e.id!=='string'||!['diameter','roughness','pumpCurve','valveSetting','tankLevel'].includes(e.field)))throw Error('Expected 1 to 30 edits with model, id, field and value');
   }else
   if(Object.keys(a).length!==2||(!['Net1','Net3','L-TOWN','all'].includes(a.model)&&!imported(a.model))||!Number.isFinite(v)||v<.5||v>1.5||Number(v.toFixed(6))!==v)throw Error('Specify model and demandMultiplier 0.5–1.5, at most six decimals');
   fs.mkdirSync(scenarios,{recursive:true});fs.mkdirSync(dir);
   if(edit)fs.writeFileSync(path.join(dir,'edits.json'),JSON.stringify(a.edits));
   fs.writeFileSync(state,JSON.stringify({job,status:'starting'}));
   const log=fs.openSync(path.join(dir,'worker.log'),'a');
   let child;
   try{
    child=spawn(process.env.WATERAI_PYTHON||'python',[fileURLToPath(new URL('live_worker.py',import.meta.url)),job,edit?'all':a.model,String(v)],{windowsHide:true,stdio:['ignore',log,log]});
    await new Promise((resolve,reject)=>{child.once('error',reject);child.once('spawn',resolve)});
   }finally{fs.closeSync(log)}
   child.on('exit',code=>{if(code!==0)fs.writeFileSync(state,JSON.stringify({job,status:'FAIL',error:'Excel worker exited '+code}))});
   child.unref();
  }else if(Object.keys(a).length!==1||!fs.existsSync(state))throw Error('Unknown job');
  for(let i=0;;i++){
   const result=JSON.parse(fs.readFileSync(state,'utf8'));
   if(['PASS','FAIL'].includes(result.status))return result;
   if(i>=40)return {job,status:result.status,current:result.current,completed:result.results?.length||0,next:'Call waterai_status with this job ID again'};
   await delay(500);
  }
 }
 const {properties,required}=t.inputSchema;
 if(required.some(k=>!(k in a))||Object.entries(a).some(([k,v])=>!Object.hasOwn(properties,k)||(k==='seconds'? !Number.isSafeInteger(v)||v<0:typeof v!=='string'||!v.length||v.length>150)||(properties[k].enum&&!properties[k].enum.includes(v))))throw Error('Invalid arguments');
 const book=m=>path.join(root,m+'-check.xlsx');
 if(name==='waterai_models')return [...models(),...fs.readdirSync(lib.store).filter(f=>/^INP_[a-f0-9]{16}\.inp$/.test(f)).map(f=>f.slice(0,-4))].map(model=>({model,excel:fs.existsSync(book(model))}));
 if(!imported(a.model)&&!models().includes(a.model))throw Error('Unknown model. Use waterai_models.');
 const file=path.join(imported(a.model)?lib.store:path.join(root,'models'),a.model+'.inp');
 if(fs.statSync(file).size>10000000)throw Error('INP exceeds 10 MB');
 const bytes=fs.readFileSync(file),sha256=createHash('sha256').update(bytes).digest('hex');
 if(name==='waterai_excel'){
  if(!fs.existsSync(book(a.model))||!fs.lstatSync(book(a.model)).isFile())throw Error('No saved workbook');
  const result=JSON.parse(execFileSync(process.env.WATERAI_PYTHON||'python',[fileURLToPath(new URL('excel.py',import.meta.url)),book(a.model)],{input:JSON.stringify({...a,sha256}),timeout:90000,windowsHide:true,encoding:'utf8'}));
  if(result.error)throw Error(result.error);
  return {...result,source:'Saved Excel workbook',model:a.model,sha256};
 }
 const fresh=name==='waterai_run'||cache?.sha256!==sha256;
 if(fresh)cache={sha256,r:await solve(bytes,wasm)};
 const r=cache.r,base={source:'WaterAI EPANET WebAssembly',fresh,model:a.model,sha256,engine:r.version,events:r.rows.length,durationSeconds:r.duration};
 const flow=['CFS','GPM','MGD','IMGD','AFD','LPS','LPM','MLD','CMH','CMD','CMS'][r.units];
 const pressure=bytes.toString().match(/^\s*PRESSURE\s+(PSI|KPA|METERS|BAR|FEET)\b/im)?.[1]?.toUpperCase()||(r.units<5?'PSI':'METERS');
 if(name==='waterai_run')return {...base,nodes:r.nodes.length,links:r.links.length,pressure,flow,sampleNodes:r.nodes.slice(0,8),sampleLinks:r.links.slice(0,8)};
 const f=a.metric==='flow',i=(f?r.links:r.nodes).indexOf(a.asset);
 if(i<0)throw Error('Unknown asset for metric');
 const seconds=a.seconds??r.duration,row=r.rows.find(x=>x[0]===seconds);
 if(!row)throw Error('No hydraulic event at requested second');
 const values=r.rows.map(x=>x[f?2:1][i]);
 return {...base,...a,seconds,unit:f?flow:pressure,value:row[f?2:1][i],min:values.reduce((a,b)=>Math.min(a,b)),max:values.reduce((a,b)=>Math.max(a,b))};
}
const write=x=>process.stdout.write(JSON.stringify({jsonrpc:'2.0',...x})+'\n');
console.log=console.error;
for await(const line of createInterface({input:process.stdin})){
 let id=null;
 try{
 const q=JSON.parse(line);id=q.id;if(id===undefined)continue;
 const p=q.params||{};
 let result;
 if(q.method==='initialize')result={protocolVersion:['2024-11-05','2025-03-26','2025-06-18','2025-11-25'].includes(p.protocolVersion)?p.protocolVersion:'2025-06-18',capabilities:{tools:{}},serverInfo:{name:'waterai',version:'1.4.0'}};
 else if(q.method==='ping')result={};
 else if(q.method==='tools/list')result={tools};
 else if(q.method==='tools/call'){
 try{result={content:[{type:'text',text:JSON.stringify(await call(p.name,p.arguments||{}))}]}}
 catch(e){result={isError:true,content:[{type:'text',text:e.message.slice(0,350)}]}}
 }else{write({id,error:{code:-32601,message:'Unknown method'}});continue}
 write({id,result});
 }catch{write({id,error:{code:-32700,message:'Invalid request'}})}
}

