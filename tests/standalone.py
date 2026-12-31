import win32com.client as com,json
from pathlib import Path
x=com.DispatchEx("Excel.Application")
x.Visible=True;x.DisplayAlerts=False
results=[]
try:
 for f in Path.cwd().glob('*-Inputs.xlsx'):
  w=x.Workbooks.Open(str(f),0,True)
  try:
   for sh in w.Worksheets:
    assert sh.ListObjects.Count==1,sh.Name
    sh.Activate()
    assert x.ActiveWindow.FreezePanes,sh.Name
   results.append([f.name,w.Sheets.Count,w.Sheets('Pipes').Cells(2,1).Value2])
   print(results[-1],flush=True)
  finally:w.Close(False)
finally:x.Quit()
Path('standalone.json').write_text(json.dumps(results))
