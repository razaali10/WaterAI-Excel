from pathlib import Path
import win32com.client as com,win32process,json,time
r=json.loads(Path('results14.json').read_text())[-1]['run']
dest=Path.cwd()/'restore-test.xlsx'
pids=[]
for step in range(2):
 x=com.DispatchEx('Excel.Application')
 pids.append(win32process.GetWindowThreadProcessId(x.Hwnd)[1])
 x.Visible=True;x.DisplayAlerts=False
 try:
  w=x.Workbooks.Open(str(dest if step else r['workbook']),0,True)
  try:
   sh=w.Sheets(1)
   if not step:
    sh.Range('A1').Value='WaterAI-MCP:restore'
    sh.Range('B1').ClearContents()
    w.SaveCopyAs(str(dest))
   else:
    assert pids[0]!=pids[1]
    for _ in range(120):
     msg=sh.Range('B1').Value
     if msg:break
     time.sleep(1)
    assert msg=='QA: RESTORED '+r['run']+' 1 908 2030',msg
    pipe=next(row for row in w.Sheets('Pipes').UsedRange.Value2 if row[0]=='p426')
    assert pipe[4:6]==(10,120)
    Path('cold.json').write_text(json.dumps(dict(processes=pids,signal=msg,pipe=pipe,source=r['workbook']),indent=2))
    print(msg)
  finally:w.Close(False)
 finally:x.Quit()
