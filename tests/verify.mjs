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
import fs from 'node:fs'
import path from 'node:path'
import {execFileSync} from 'node:child_process'
import {pathToFileURL} from 'node:url'
import assert from 'node:assert/strict'
const utf=new TextEncoder()
const {solve}=await import(pathToFileURL(path.join(process.env.LOCALAPPDATA,'Programs/WaterAI-1.0/solver.mjs')))
const wasm=fs.readFileSync(path.join(process.env.LOCALAPPDATA,'Programs/WaterAI-1.0/engine/EpanetEngine.wasm'))
const log=[]
for(const job of process.argv.slice(2)){
 const dir=fs.readFileSync('last-'+job,'utf8').trim(),report=JSON.parse(fs.readFileSync(path.join(dir,'status.json')))
 assert.equal(report.status,'PASS')
 for(const r of report.results){
 const {m,actual}=JSON.parse(execFileSync('py',['-3.12','read14.py',r.workbook],{maxBuffer:32e6}))
 const original=fs.readFileSync(r.input),mdl=parseModel(m.text,m.name)
 const totals={}
 for(const [s,t] of Object.entries(mdl.tables)){
 const [header,...rows]=actual[s]
 assert.deepEqual(header,t.h);assert.equal(rows.length,t.rows.length,s)
 rows.forEach((row,i)=>row.forEach((v,j)=>{
 const orig=t.rows[i][j]
 if(v!==orig&&!(s==='Run'&&(v==='Outdated'||v==='Verified source '+m.hash))&&!(typeof v==='number'&&typeof orig==='number'&&Math.abs(v-orig)<1e-13*Math.max(1,Math.abs(orig))))throw Error(JSON.stringify([s,i,j,v,orig]))
 }))
 totals[s]=rows.length
 }
 if(m.name==='L-TOWN'){
 assert.deepEqual(['Junctions','Reservoirs','Tanks','Pipes','Pumps','Valves','Demands','Patterns','Controls'].map(k=>totals[k]),[782,2,1,905,1,3,2346,4033,2])
 assert.deepEqual(actual.Pipes.find(x=>x[0]==='p426').slice(4,6),job==='edit'?[10,120]:[200,140])
 }
 const stem=m.name+(job==='edit'?'-intervention':'')
 const bytes=Buffer.from(m.text)
 assert(original.equals(bytes))
 fs.writeFileSync(stem+'.inp',bytes)
 fs.writeFileSync(stem+'-Inputs.xlsx',Buffer.from(await workbook14(m).arrayBuffer()))
 const a=await solve(original,wasm),b=await solve(fs.readFileSync(stem+'.inp'),wasm)
 assert.deepEqual(a.nodes,m.index[0]);assert.deepEqual(a.links,m.index[1]);assert.deepEqual(a.rows,b.rows)
 const record={model:stem,inventory:totals,sourceIdentical:true,roundTripEvents:a.rows.length,maxPressure:0,maxFlow:0,history:m.history,run:r}
 console.log(stem,a.rows.length,totals.Patterns,m.history.length)
 log.push(record);fs.writeFileSync('results14.json',JSON.stringify(log,null,2))
 }
}

