import win32com.client as com,json,time,os
from pathlib import Path
ui=Path(os.environ['LOCALAPPDATA'])/'Programs/WaterAI-1.0/ui.mjs'
raw=Path('ui.mjs').read_bytes()
assert ui.read_bytes() in (raw,Path('ui.prestatus').read_bytes())
src=json.loads(Path('results14.json').read_text())[0]['run']['workbook']
x=com.DispatchEx('Excel.Application');x.Visible=True
try:
 w=x.Workbooks.Open(src,0,True)
 dest=Path.cwd()/('StatusTest'+str(time.time_ns())+'.xlsx')
 w.Sheets(1).Range('A1').Value='StatusTest14'
 w.Sheets(1).Range('B1').ClearContents()
 w.Sheets('Pipes').Range('E2').Value2=20
 w.SaveCopyAs(str(dest));w.Close(False)
 patch=b"if(await refresh()){await load();return}"
 test="""if(await refresh()){await load();if(marker==='StatusTest14')setTimeout(async()=>{
 const snapshots=[]
 try{
 for(const label of ['Apply Worksheet','Validate Model','Apply Worksheet','Run model']){
 const button=label==='Run model'?$('run'):[...$('menu14').children].find(b=>b.textContent.startsWith(label))
 button.click()
 for(let i=0;i<500&&$('run').disabled;i++)await new Promise(r=>setTimeout(r,100))
 snapshots.push([$('state').textContent,$('note14').textContent])
 }
 }catch(e){snapshots.push(String(e))}
 await Excel.run(async c=>{c.workbook.worksheets.getFirst().getRange('B1').values=[[JSON.stringify(snapshots)]];await c.sync()})
 },300);return}"""
 assert raw.count(patch)==1
 ui.write_bytes(raw.replace(patch,test.encode()))
 w=x.Workbooks.Open(str(dest),0,True)
 for _ in range(90):
  val=w.Sheets(1).Range('B1').Value
  if val:break
  time.sleep(1)
 print(ascii(val))
 a=json.loads(val)
 assert 'Validate first' in a[0][0] and not a[0][1] and 'Review before' in a[1][1] and 'Validate first' not in a[1][0] and 'Committed.' in a[2][1] and 'Net1 complete' in a[3][0] and not a[3][1]
 Path('status-test.json').write_text(json.dumps(a,indent=2))
finally:
 ui.write_bytes(raw)
 for w in list(x.Workbooks):
  if w.ReadOnly:w.Close(False)
 if not x.Workbooks.Count:x.Quit()

