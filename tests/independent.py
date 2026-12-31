import json,sys,math
from pathlib import Path
from collections import defaultdict
from read14 import read
def validate(r):
 data=read(r['workbook'])
 src=Path(r['input']).read_bytes()
 assert data['m']['text'].encode()==src
 rows=defaultdict(list);sec=''
 for line in src.decode().splitlines():
  t=line.partition(';')[0].strip()
  if not t:continue
  if t.startswith('['):
   sec=t.split(']')[0][1:].title()
   if sec=='End':break
   continue
  rows[sec].append(t.split())
 counts={}
 for sec in ['Junctions','Reservoirs','Tanks','Pipes','Pumps','Valves','Curves','Demands','Patterns','Coordinates','Controls','Vertices','Status','Emitters','Quality','Sources','Mixing']:
  source=rows[sec];sheet=data['actual'].get(sec,[])[1:]
  if sec=='Patterns':
   steps=defaultdict(int);source=[]
   for k,*v in rows[sec]:
    for val in v:
     steps[k]+=1;source.append([k,str(steps[k]),val])
  assert len(source)==len(sheet),(sec,len(source),len(sheet))
  for i,(row,values) in enumerate(zip(source,sheet)):
   if sec=='Controls':assert values[-1].split()==row;continue
   if sec=='Pumps':row=row[:3]+row[3:];values=values[:3]+values[-1].split()
   assert isinstance(values[0],str) and values[0]==row[0],(sec,i)
   for j,v in enumerate(row):
    cell=values[j]
    assert (cell==v if isinstance(cell,str) else math.isclose(cell,float(v),rel_tol=1e-13)),(sec,i,j,v,cell)
  counts[sec]=len(source)
 return counts
if __name__=='__main__':
 report={x['model']:validate(x['run']) for x in json.loads(Path('results14.json').read_text())}
 Path('independent.json').write_text(json.dumps(report,indent=2))
 print('PASS',list(report))
