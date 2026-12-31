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
 if(data){const model=await inspect14(data.text,data.name)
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
 let [h,...rows]=r.values
 if(h.join('|')!==t.h.join('|'))throw Error(s+' column names changed')
 if(!t.rows.length&&rows.length===1&&rows[0].every(x=>x===''))rows=[]
 r.formulas.forEach((row,i)=>row.forEach((x,k)=>{if(typeof x==='string'&&x.startsWith('=')&&x!==r.values[i][k])throw Error(s+' row '+(i+1)+' formulas are not inputs')}))
 actual[s]=rows
 }
 })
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


