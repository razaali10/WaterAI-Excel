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
