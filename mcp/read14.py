from pathlib import Path
import json,sys,openpyxl
def read(f):
 w=openpyxl.load_workbook(f,read_only=True,data_only=False)
 states=[s for s in w if s.title.startswith('WI_')]
 m=json.loads(''.join(r[0][1:] for r in states[-1].values))
 actual={}
 for key,(nm,tbl) in m['names'].items():
  rows=[[x if x is not None else '' for x in r] for r in w[nm].values]
  actual[key]=rows
  if len(rows)==2 and not any(rows[1]):rows.pop()
 w.close()
 return dict(m=m,actual=actual)
if __name__=='__main__':print(json.dumps(read(sys.argv[1]),ensure_ascii=True))
