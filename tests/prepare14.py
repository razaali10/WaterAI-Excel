from pathlib import Path
import json,hashlib,win32com.client as com,subprocess,os
base=Path(__file__).resolve().parent
items=[x['run'] for x in json.loads((base/'results14.json').read_text())[:3]]+[json.loads((base/'agent14.json').read_text())['results'][0]]
def digest(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
boot=subprocess.check_output(['powershell.exe','-NoProfile','-Command','(Get-CimInstance Win32_OperatingSystem).LastBootUpTime.ToUniversalTime().ToString("o")'],text=True).strip()
app=Path(os.environ['LOCALAPPDATA'])/'Programs/WaterAI-1.0'
x=com.DispatchEx('Excel.Application')
x.Visible=True
try:
 for r in items:
  assert digest(r['workbook'])==r['inputs']['workbookHash']
  dest=base/'Restart14'/(r['run']+'.xlsx')
  w=x.Workbooks.Open(r['workbook'],0,True)
  try:
   w.Sheets(1).Range('A1').Value='WaterAI-MCP:restore'
   w.Sheets(1).Range('B1').ClearContents()
   w.SaveCopyAs(str(dest))
  finally:w.Close(False)
  r.update(copy=str(dest),digest=digest(dest))
  print(dest,flush=True)
finally:
 if x.Workbooks.Count==0:x.Quit()
(base/'Restart14/before.json').write_text(json.dumps(dict(boot=boot,ui=digest(app/'ui.mjs'),items=items),indent=2))
