import os,sys,time,json,hashlib,base64,zipfile,re,traceback,subprocess,shutil,msvcrt
from pathlib import Path
from edits import edit
import win32com.client as com,numpy as np,oracle,epyt
here=Path(__file__).resolve().parent
root=Path(os.environ.get('WATERAI_ROOT','D:/WaterAI/Workbooks/Verified-1.0'))
app=Path(os.environ['LOCALAPPDATA'])/'Programs/WaterAI-1.0'
jobs=root.parent/'WaterAI-Scenarios'
def check(ok,msg):
 if not ok:raise ValueError(msg)
def write(p,obj):
 tmp=p.with_suffix('.tmp')
 tmp.write_text(json.dumps(obj,indent=2,allow_nan=False))
 os.replace(tmp,p)
def wait(predicate):
 for _ in range(300):
  time.sleep(1)
  try:
   v=predicate()
   if v:return v
  except com.pywintypes.com_error:continue
 raise TimeoutError('Excel add-in timeout')
def source(name):
 if name in ['Net1','Net3','L-TOWN']:return (root/'models'/(name+'.inp')).read_bytes()
 check(re.fullmatch('INP_[0-9a-f]{16}',name),'Invalid model handle')
 src=root.parent/'WaterAI-Imports'/(name+'.inp')
 check(not src.is_symlink() and src.stat().st_size<=10000000,'Invalid snapshot')
 raw=src.read_bytes()
 check(hashlib.sha256(raw).hexdigest()[:16]==name[4:],'Snapshot changed')
 return raw
def scenario(name,factor):
 raw=source(name)
 sha=lambda b:hashlib.sha256(b).hexdigest()
 evidence=json.loads((here/'agent-results.json').read_text())
 if name=='L-TOWN':check(all(e['sha256']==sha(raw) for e in evidence),'L-TOWN baseline hash changed')
 data,changes=prepared[name] if prepared else (raw,[])
 if factor!=1:
  data,n=re.subn(rb'(?im)^([ \t]*Demand[ \t]+Multiplier[ \t]+)([\d.]+)',lambda m:m[1]+format(factor,'.10g').encode(),raw)
  if n==0:
   data,n=re.subn(rb'(?im)^([ \t]*\[OPTIONS\][^\n]*\n)',lambda m:m[1]+b' Demand Multiplier '+str(factor).encode()+b'\n',raw)
  check(n==1,'Expected OPTIONS or one demand multiplier')
 folder=job/(name+'-'+str(factor));folder.mkdir()
 inp=folder/(name+'.inp');inp.write_bytes(data)
 result={'edits':changes,'model':name,'demandMultiplier':factor,'sourceHash':sha(raw),'sha256':sha(data),'input':str(inp),'epyt':epyt.__version__}
 _,t,a=oracle.run(inp)
 if any(e['field']=='diameter' for e in changes):
  flowUnit=str(a.units[1]).upper()
  check(flowUnit in 'CFS GPM MGD IMGD AFD LPS LPM MLD CMH CMD CMS'.split(),'Unrecognized flow unit')
  diameterUnit='inches' if flowUnit in ('CFS','GPM','MGD','IMGD','AFD') else 'mm'
  for e in changes:
   if e['field']=='diameter':e['unit']=diameterUnit
  result['pipeDiameterUnit']=diameterUnit
 result.update(coordinateWarnings=a.coordinateWarnings,events=len(t),durationSeconds=t[-1],nodes=len(a.node_ids),links=len(a.link_ids))
 path=folder/'launch.xlsx';saved=folder/(name+'-check.xlsx')
 staged=bool(changes) and all(e['field'] in ('diameter','roughness') for e in changes)
 b64=base64.b64encode(raw if staged else data).decode()
 cells=['WaterAI-MCP:'+name]+[b64[i:i+30000] for i in range(0,len(b64),30000)]
 xml='<sheetData xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+''.join(f'<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>{s}</t></is></c></row>' for i,s in enumerate(cells,1))+'</sheetData>'
 if staged:xml=xml.replace('</row>',f'<c r="C1" t="inlineStr"><is><t>{sha(data)}</t></is></c></row>',1)
 with zipfile.ZipFile(app/'WaterAI.xlsx') as z,zipfile.ZipFile(path,'x',8) as out:
  for n in z.namelist():
   b=z.read(n)
   if n=='xl/worksheets/sheet.xml':
    check(b'<x:sheetData />' in b,'Unexpected template')
    b=b.replace(b'<x:sheetData />',xml.encode())
   out.writestr(n,b)
 x=com.DispatchEx('Excel.Application')
 try:
  x.Visible=True;x.DisplayAlerts=False
  w=x.Workbooks.Open(str(path),0,False)
  def complete():
   error=w.Sheets(1).Range('B1').Value
   if error=='QA: INPUTS':
    sh=w.Sheets('Pipes')
    rows={str(r[0]):i for i,r in enumerate(sh.UsedRange.Value2,1)}
    for e in changes:
     cell=sh.Cells(rows[e['id']],5 if e['field']=='diameter' else 6)
     check(cell.Value2==e['before'],'Original input mismatch')
     cell.Value2=e['value']
    w.Sheets(1).Range('B1').ClearContents()
    w.Sheets(1).Range('D1').Value='APPLY'
    return False
   if error:raise ValueError(error)
   n=w.Sheets.Count
   if n<6:return False
   return any(w.Sheets(i).Name.startswith('Run ') and w.Sheets(i).Range('B1').Value=='Complete' for i in [n-4,n-3])
  wait(complete)
  info=next(s for s in w.Sheets if s.Name.startswith("Run "));tag=info.Name.split()[-1]
  meta=[r[0] for r in info.Range('B1:B12').Value2]
  check(meta[:11]==['Complete',name,a.version,len(t),t[-1],sha(data),*a.units,len(a.node_ids),len(a.link_ids),'PASS'],str(meta))
  result.update(excel=x.Version,run=tag,engine=a.version,mapInteractions=meta[10])
  for k,ids,tol,unit in [('Pressure',a.node_ids,.0001,a.units[0]),('Flow',a.link_ids,.001,a.units[1])]:
   sh=w.Sheets(k+' '+tag);m=len(ids)
   check(list(sh.Range(sh.Cells(1,2),sh.Cells(1,m+1)).Value2[0])==list(ids),'Asset mismatch')
   peak=0.;bad=0;values=[]
   for j in range(0,len(t),80):
    end=min(j+80,len(t))
    y=np.array(sh.Range(sh.Cells(j+2,1),sh.Cells(end+1,m+1)).Value2,dtype=float)
    check(np.array_equal(y[:,0],t[j:end]),'Time mismatch')
    diff=np.abs(y[:,1:]-getattr(a,k)[j:end])
    check(np.isfinite(diff).all(),'Nonfinite results')
    peak=max(peak,float(diff.max()));bad+=int((diff>tol).sum())
    if name=='L-TOWN' and k=='Flow':values.extend(y[:,ids.index('PRV-3')+1].tolist())
   result[k]=dict(count=m*len(t),unit=unit,maxAbs=peak,tolerance=tol,outside=bad)
   if values:
    result['PRV-3']=dict(min=min(values),max=max(values),value=values[-1])
    if factor==1 and not changes:
     check(len(t)==evidence[0]['events'] and t[-1]==evidence[0]['durationSeconds'] and all(abs(e[key]-v)<1e-9 for e in evidence[1:] for key,v in result['PRV-3'].items()),'Agent baseline mismatch')
     result['agentBaseline']='PASS'
   write(folder/'report.json',result)
   check(not bad,f'{k} outside tolerance {bad}, peak {peak}')
  result['inputs']={'tables':sum(s.ListObjects.Count for s in w.Worksheets),'worksheetCommit':staged}
  w.Sheets(1).Range('C1:D1').ClearContents()
  w.Sheets(1).Range('A1:A501').ClearContents()
  w.Sheets(1).Range('A1').Value='WaterAI-MCP:restore'
  info.Activate();w.SaveAs(str(saved),FileFormat=51);w.Close(False)
  w=x.Workbooks.Open(str(saved),0,False)
  msg=wait(lambda:w.Sheets(1).Range('B1').Value)
  check(msg==f'QA: RESTORED {tag} 1 {len(a.link_ids)-1} {len(t)-1}',msg)
  w.Sheets(1).Range('A1:B1').ClearContents()
  w.Sheets(1).Range('A1:B3').Value=(('WaterAI scenario',name),('Demand multiplier',factor),('Verified run',tag))
  w.Sheets(1).Columns('A:B').AutoFit()
  for k,ids in [('Pressure',a.node_ids),('Flow',a.link_ids)]:
   sh=w.Sheets(k+' '+tag);sh.Activate();v=x.ActiveWindow
   check(v.FreezePanes and v.Panes.Item(1).VisibleRange.Address=='$A$1','Frozen pane origin')
   for j in {0,len(ids)-1}:
    cell=sh.Cells(1,j+2)
    check(cell.Text.endswith(' '+ids[j]),'Missing object label '+cell.Text)
  result['headers']='PASS'
  first=w.Sheets(1)
  if changes:
   first.Range('A5:D5').Value=(('Object ID','Property','Original','Scenario'),)
   first.Range('A5:D5').Font.Bold=True
   for row,e in enumerate(changes,6):
    first.Range(f'A{row}:D{row}').NumberFormat='@'
    first.Range(f'A{row}:D{row}').Value=((e['id'],e['field']+(' ('+e['unit']+')' if 'unit' in e else ''),json.dumps(e['before']),json.dumps(e['value'])),)
   first.Columns('A:D').AutoFit()
  w.Sheets('Run '+tag).Activate();w.Save();w.Close(False)
  result['inputs']['workbookHash']=sha(saved.read_bytes())
  result.update(reopen=msg,workbook=str(saved),status='PASS')
  write(folder/'report.json',result)
  return result
 finally:x.Quit()
if __name__=='__main__':
 import pywintypes
 com.pywintypes=pywintypes
 ident,model,f=sys.argv[1:];factor=float(f)
 check(re.fullmatch('[a-f0-9]{12}',ident) and (model in ['Net1','Net3','L-TOWN','all'] or re.fullmatch('INP_[0-9a-f]{16}',model)) and 0.5<=factor<=1.5,'Invalid request')
 job=jobs/ident;job.mkdir(parents=True,exist_ok=True)
 status={'job':ident,'status':'running','results':[]}
 def save():write(job/'status.json',status)
 try:
  lock=open(jobs/'excel.lock','a+b');msvcrt.locking(lock.fileno(),msvcrt.LK_NBLCK,1)
  subprocess.Popen([str(app/'WaterAI.exe'),'serve'],creationflags=subprocess.CREATE_NO_WINDOW,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,stdin=subprocess.DEVNULL)
  time.sleep(1)
  names=['Net1','Net3','L-TOWN'] if model=='all' else [model]
  prepared={}
  if (job/'edits.json').exists():
   req=json.loads((job/'edits.json').read_text(encoding='utf8'))
   names=list(dict.fromkeys(e['model'] for e in req))
   check(1<=len(req)<=30 and all(e['model'] in names for e in req),'Invalid edits')
   names=[n for n in names if any(e['model']==n for e in req)]
   for n in names:
    prepared[n]=edit(source(n),[e for e in req if e['model']==n])
  for name in names:
   status['current']=name;save()
   try:status['results'].append(scenario(name,factor))
   except Exception as e:
    traceback.print_exc();status['results'].append(dict(model=name,status='FAIL',error=str(e)[:350]))
   save()
  status['status']='PASS' if all(x['status']=='PASS' for x in status['results']) else 'FAIL'
 except Exception as e:status.update(status='FAIL',error=str(e))
 save()

