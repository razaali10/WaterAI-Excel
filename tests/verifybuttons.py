from pathlib import Path
import os,sys,json,hashlib,win32com.client as com
sys.path.insert(0,str(Path(os.environ['LOCALAPPDATA'])/'Programs/WaterAI-MCP'))
import oracle,numpy as np
from read14 import read
x=com.GetActiveObject('Excel.Application')
w=x.Workbooks('Buttons14.xlsx')
w.Save()
src=Path.home()/'Downloads/WaterAI-da6a47ff4c.inp'
book=src.with_suffix('.xlsx')
w.SaveCopyAs(str(Path.cwd()/'ButtonCheck.xlsx'))
m=read(Path.cwd()/'ButtonCheck.xlsx')['m']
assert src.read_bytes()==m['text'].encode() and hashlib.sha256(src.read_bytes()).hexdigest()==m['hash']
assert m['run']=='421fa17'
_,t,a=oracle.run(src)
r=dict(history=m['history'],run=m['run'],hash=m['hash'],events=len(t),downloads=[str(src),str(book)],observed=['Validate first. Review proposed changes, then click Apply to authorize.','Apply or undo pending changes first','Review before applying Pipes 2 / 10 Diameter 18 to 22','Changes differ from authorized preview','Review before applying Pipes 2 / 10 Diameter 18 to 20','Committed. Earlier results are outdated. Run model to simulate.'])
for k,tol in [('Pressure',.0001),('Flow',.001)]:
 y=np.array(w.Sheets(k+' '+m['run']).UsedRange.Value2[1:],float)
 assert np.array_equal(y[:,0],t)
 err=np.abs(y[:,1:]-getattr(a,k))
 assert np.max(err)<=tol
 r[k]=dict(maxAbs=float(err.max()),count=err.size)
b=x.Workbooks.Open(str(book),0,True)
try:
 assert b.Sheets('Pipes').Range('E2').Value2==20
 assert b.Sheets('Pipes').Range('A2').Value2=='10'
 for sh in b.Worksheets:
  sh.Activate()
  assert sh.ListObjects.Count==1 and x.ActiveWindow.FreezePanes
 r['tables']=b.Worksheets.Count
finally:b.Close(False)
Path('buttons.json').write_text(json.dumps(r,indent=2))
print(r['tables'],r['Pressure'],r['Flow'])
w.Close(False)
if not x.Workbooks.Count:x.Quit()

