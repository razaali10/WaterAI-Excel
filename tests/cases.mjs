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
import assert from 'node:assert/strict'
import fs from 'node:fs'
const src='[JUNCTIONS]\r\n001 0 8 P_1 ;keep\r\nAb-C 1\r\n[PIPES]\r\np-01 001 Ab-C 100 80 130 0 Open ; original\r\nP_2 001 Ab-C 11 50 110 0 Open\r\n[PATTERNS]\r\nP_1 1 2 3\r\n[DEMANDS]\r\n001 2 P_1 ;Zone A\r\n[EXTRA]\r\nopaque\r\n[END]\r\n'
const m=parseModel(src,'test'),a=Object.fromEntries(Object.entries(m.tables).map(([k,v])=>[k,structuredClone(v.rows)]))
assert.equal(a.Junctions[0][0],'001')
assert.equal(a.Junctions[0][4],'keep')
a.Pipes.reverse();a.Patterns.reverse()
assert.equal(changes(m,a).text,src)
a.Pipes[1][4]=25
assert.equal(changes(m,a).text,src.replace('100 80','100 25'))
for(const [s,i,k,v] of [['Pipes',0,0,'p-01'],['Pipes',1,1,'0010'],['Pipes',0,4,-2],['Pipes',0,5,NaN],['Junctions',0,2,4],['Patterns',0,1,2]]){
 const b=structuredClone(a);b[s][i][k]=v;assert.throws(()=>changes(m,b))
}
console.log('PASS: exact text IDs, comments, opaque sections, sorting, targeted edit and six rejection cases')
