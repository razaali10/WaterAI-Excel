from pathlib import Path as P
s=P('ui.base').read_text(encoding='utf8').replace("await run(marker.split(':')[1],true,bytes);","await launch14(marker,bytes);").replace("if(marker==='WaterAI-MCP:restore') testing=true;","if(marker==='WaterAI-MCP:restore'){testing=true;await restore14();if(active14&&(await check14()).delta.length)throw Error('Saved worksheet mismatch')}")
P('ui.mjs').write_text(s+'\n'+'\n'.join(P(f+'.js').read_text(encoding='utf8') for f in ['model','office','bridge','panel','export'] if P(f+'.js').exists()),encoding='utf8')
s=P('worker.base').read_text().replace('b64=base64.b64encode(data)',"""staged=bool(changes) and all(e['field'] in ('diameter','roughness') for e in changes)
 b64=base64.b64encode(raw if staged else data)""").replace(" with zipfile.ZipFile(app/",''' if staged:xml=xml.replace('</row>',f'<c r="C1" t="inlineStr"><is><t>{sha(data)}</t></is></c></row>',1)
 with zipfile.ZipFile(app/''').replace('   if error:raise ValueError(error)',"""   if error=='QA: INPUTS':
    sh=w.Sheets('Pipes')
    rows={str(r[0]):i for i,r in enumerate(sh.UsedRange.Value2,1)}
    for e in changes:
     cell=sh.Cells(rows[e['id']],5 if e['field']=='diameter' else 6)
     check(cell.Value2==e['before'],'Original input mismatch')
     cell.Value2=e['value']
    w.Sheets(1).Range('B1').ClearContents()
    w.Sheets(1).Range('D1').Value='APPLY'
    return False
   if error:raise ValueError(error)""").replace("w.Sheets.Count==5 and w.Sheets(2).Range('B1').Value=='Complete'","w.Sheets.Count>5 and w.Sheets(w.Sheets.Count-3).Name.startswith('Run ') and w.Sheets(w.Sheets.Count-3).Range('B1').Value=='Complete'").replace('info=w.Sheets(2)','info=w.Sheets(w.Sheets.Count-3)').replace('w.Sheets(2).Activate()', "w.Sheets('Run '+tag).Activate()").replace("  w.Sheets(1).Range('A1:A501')","""  result['inputs']={'tables':sum(s.ListObjects.Count for s in w.Worksheets),'worksheetCommit':staged}
  w.Sheets(1).Range('C1:D1').ClearContents()
  w.Sheets(1).Range('A1:A501')""")
P('live_worker.py').write_text(s)

p=P('ui.mjs')
s=p.read_text(encoding='utf8')
s=s.replace("  if(await refresh()){await load();return}","""  if(!testing){panel14();if(await restore14()){$('model').value='Committed worksheets';$('note14').textContent='Restored '+active14.name+' · '+active14.history.length+' commits'}}
  if(await refresh()){await load();return}""")
s=s.replace(" current=tag;await refresh()", " if(active14&&active14.hash===hash)await save14({...active14,run:tag});current=tag;await refresh()")
s=s.replace("show('Restored '+name", "show((active14&&tag!==active14.run?'Historical results · ':'')+'Restored '+name")
s=s.replace(" const result=changes(model,actual)",""" const ri=actual.Run.find(r=>r[0]==='Status')
 if(ri&&ri[2]==='Outdated')ri[2]=model.tables.Run.rows[0][2]
 const result=changes(model,actual)""")
p.write_text(s,encoding='utf8')
p=P('live_worker.py')
s=p.read_text().replace("return w.Sheets.Count>5 and w.Sheets(w.Sheets.Count-3).Name.startswith('Run ') and w.Sheets(w.Sheets.Count-3).Range('B1').Value=='Complete'","""n=w.Sheets.Count
   if n<6:return False
   return any(w.Sheets(i).Name.startswith('Run ') and w.Sheets(i).Range('B1').Value=='Complete' for i in [n-4,n-3])""").replace('info=w.Sheets(w.Sheets.Count-3)','info=next(s for s in w.Sheets if s.Name.startswith("Run "))')
p.write_text(s)
s=P('server.base').read_text(encoding='utf8').replace("version:'1.3.0'","version:'1.4.0'")
s=s.replace('const tools=[',"""const tools=[
 {...tool('worksheets','Read or export a verified WaterAI job snapshot. Use list, validate, restore (read snapshot), object (exact ID), inp or xlsx. Use live_excel to generate, edit_excel for authorized new scenarios.',{job:{type:'string'},model,action:{type:'string',enum:['list','validate','restore','object','xlsx','inp']},section:{type:'string'},id:{type:'string'}},['job','model','action']),annotations:{readOnlyHint:false,destructiveHint:false,openWorldHint:false}},""")
s=s.replace(" if(name==='waterai_uploads')"," if(name==='waterai_worksheets')return inputs14(a);\n if(name==='waterai_uploads')").replace('Run live Excel with edits','Generate model input worksheets, check source object IDs, apply explicitly requested edits in a new scenario and run live Excel').replace('Create a demand scenario','Generate model input worksheets and create a demand scenario')
s=s.replace('const tools=[',"const utf=new TextEncoder();\n"+'\n'.join(P(f+'.js').read_text(encoding='utf8') for f in ['model','export','mcp'])+'\nconst tools=[')
P('server.mjs').write_text(s,encoding='utf8')
p=P('live_worker.py')
p.write_text(p.read_text().replace('  result.update(reopen=',"""  result['inputs']['workbookHash']=sha(saved.read_bytes())
  result.update(reopen="""))
p=P('ui.mjs')
s=p.read_text(encoding='utf8').replace("if(ri&&ri[2]==='Outdated')ri[2]=model.tables.Run.rows[0][2]","if(ri&&ri[2]==='Outdated'||ri&&ri[2]==='Verified source '+m.hash)ri[2]=model.tables.Run.rows[0][2]")
s=s.replace('if(active14&&active14.hash===hash)await save14({...active14,run:tag});',"""if(active14&&active14.hash===hash){
 await save14({...active14,run:tag})
 await Excel.run(async c=>{const sh=c.workbook.worksheets.getItem(active14.names.Run[0]);const col=sh.getRange('A1:A50');col.load('values');await c.sync();const row=col.values.findIndex(r=>r[0]==='Status');if(row>=0)sh.getCell(row,2).values=[['Verified source '+hash]];await c.sync()})
 }""")
s=s.replace("if(ri&&ri[2]==='Outdated'||ri&&ri[2]==='Verified source '+m.hash)ri[2]=model.tables.Run.rows[0][2]","if(ri&&ri[2]==='Outdated'||ri&&ri[2]==='Verified source '+m.hash)ri[2]=model.tables.Run.rows[0][2]")
s=s.replace("let [h,...rows]=r.values","const values=r.values;let [h,...rows]=values").replace("x!==r.values[i][k]","x!==values[i][k]")
s=s.replace(" const m=active14,model=", " const m=active14,model=")
s=s.replace(" const data=await Excel.run", " const data=await Excel.run")
s=s.replace("if(data){const model=await inspect14", "if(data){if(await fingerprint14(data.text)!==data.hash)throw Error('Model hash mismatch');const model=await inspect14")
s=s.replace("if(!testing){panel14();if(await restore14())", "if(!testing){panel14();try{if(await restore14())").replace("+' commits'}}\n  if(await refresh()", "+' commits'}}catch(e){active14=null;$('note14').textContent='Blocked input restoration: '+e.message;$('menu14').parentElement.open=true}}\n  if(await refresh()")
p.write_text(s,encoding='utf8')
p=P('server.mjs')
s=p.read_text(encoding='utf8')
s=s.replace('async function call(name,a){',"""tools.push({...tools.find(t=>t.name==='waterai_edit_excel'),name:'waterai_preview',description:'Preview explicit requested edits on one registered original model without applying or running. Returns old and new values.',annotations:{readOnlyHint:true,openWorldHint:false}})
async function call(name,a){
 if(name==='waterai_preview')return preview14(a)""")
p.write_text(s,encoding='utf8')
s=s.replace('Import a complete .inp','Only for external files. Net1, Net3 and L-TOWN are built in. For these call waterai_edit_excel directly for requested edits without asking for a filename. Import a complete .inp').replace('Generate model input worksheets, check source','Import built-in L-TOWN (168 hours), Net1 or Net3 directly by model name without a filename. Generate model input worksheets, check source')
p.write_text(s,encoding='utf8')
s=s.replace("if(name==='waterai_import')return lib.capture(a.filename);","""if(name==='waterai_import'){
 if(networkNames.includes(a.filename)){
 const model=a.filename,raw=fs.readFileSync(path.join(root,'models',model+'.inp'))
 const {tables}=parseModel(raw.toString('utf8'),model)
 return {model,source:'Registered benchmark',sha256:createHash('sha256').update(raw).digest('hex'),inventory:Object.fromEntries(Object.entries(tables).map(([k,v])=>[k,v.rows.length])),next:'For requested pipe changes call waterai_edit_excel with model,id,diameter,roughness. It generates all Excel tables, checks IDs, validates, runs full duration, verifies EPyT, saves and reopens. Poll waterai_status until finished.'}
 }
 return lib.capture(a.filename)
 }""").replace('Only for external files.','Accepts exact registered names without extension or external files.')
p.write_text(s,encoding='utf8')
