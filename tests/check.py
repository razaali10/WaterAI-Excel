from pathlib import Path
import sys,os,datetime,time,hashlib,json,traceback,subprocess,urllib.request
base=Path(__file__).resolve().parent
dry='--dry' in sys.argv
out=base/('rehearsal.json' if dry else 'reboot-result.json')
app=Path(os.environ['LOCALAPPDATA'])/'Programs/WaterAI-1.0'
def now():return datetime.datetime.now().astimezone().isoformat()
def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def ps(s):return subprocess.check_output(['powershell.exe','-NoProfile','-Command',s],text=True,timeout=45,creationflags=subprocess.CREATE_NO_WINDOW).strip()
r=dict(start=now(),dry=dry,status='RUNNING',models=[])
def save():
 t=out.with_suffix('.tmp');t.write_text(json.dumps(r,indent=2));os.replace(t,out)
def main():
 save()
 b=json.loads((base/'before.json').read_text())
 r.update(before=b['boot'],boot=ps('(Get-CimInstance Win32_OperatingSystem).LastBootUpTime.ToUniversalTime().ToString("o")'))
 assert dry or r['boot']>b['boot'],'No new Windows boot'
 for i in range(120):
  try:
   with urllib.request.build_opener(urllib.request.ProxyHandler({})).open('http://localhost:41990/',timeout=2) as resp:
    if b'WaterAI' in resp.read():break
  except OSError:pass
  time.sleep(2)
 else:raise RuntimeError('Host did not start')
 r['host']=json.loads(ps("$p=Get-NetTCPConnection -LocalAddress 127.0.0.1 -LocalPort 41990 -State Listen;Get-Process -Id $p.OwningProcess|Select-Object Id,Path,@{n='Started';e={$_.StartTime.ToUniversalTime().ToString('o')}}|ConvertTo-Json"))
 assert Path(r['host']['Path'])==app/'WaterAI.exe' and r['host']['Started']>=r['boot']
 assert sha(app/'ui.mjs')==b['ui']
 r['readyBeforeExcel']=now();save()
 import win32com.client as com
 x=com.DispatchEx('Excel.Application');x.Visible=True
 try:
  for e in b['items']:
   tag=e['run'];a=dict(run=tag,model=e['model'],status='RUNNING',opened=now());r['models'].append(a);save()
   w=None
   try:
    assert sha(e['copy'])==e['digest']
    w=x.Workbooks.Open(e['copy'],0,True)
    for _ in range(180):
     msg=w.Sheets(1).Range('B1').Value
     if msg:break
     time.sleep(1)
    a['signal']=msg
    assert msg==e['reopen'],msg
    assert w.Sheets('Run '+tag).Range('B6').Value2==e['sha256']
    for k in ['Pressure','Flow']:
     sh=w.Sheets(k+' '+tag);assert sh.UsedRange.Rows.Count==e['events']+1
     a[k]=sh.Cells(e['events']+1,sh.UsedRange.Columns.Count).Value2
    if e['model']=='L-TOWN':
     pipe=next(row for row in w.Sheets('Pipes').UsedRange.Value2 if row[0]=='p426')
     assert pipe[4:6]==((10,120) if e['edits'] else (200,140))
     a['p426']=pipe[4:6]
    a.update(status='PASS',finished=now())
   except Exception:a.update(status='FAIL',error=traceback.format_exc())
   finally:
    if w is not None:w.Close(False)
    save()
 finally:
  if not x.Workbooks.Count:x.Quit()
 assert len(r['models'])==4 and all(a['status']=='PASS' for a in r['models'])
 r['status']='PASS'
try:main()
except Exception:r.update(status='FAIL',error=traceback.format_exc())
r['finished']=now();save()
if not dry:
 report=base/'WaterAI-reboot-report.txt'
 report.write_text('WaterAI v1.4 Windows reboot test\n'+r['status']+'\n'+'\n'.join(a['model']+' '+a['run']+' '+a['status'] for a in r['models'])+'\nEvidence: '+str(out)+'\n'+r.get('error',''))
 subprocess.Popen(['notepad.exe',str(report)])
