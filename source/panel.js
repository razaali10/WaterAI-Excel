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
