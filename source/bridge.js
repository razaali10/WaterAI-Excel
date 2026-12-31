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
