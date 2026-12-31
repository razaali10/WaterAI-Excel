import json,sys,openpyxl,math
def read():
    a=json.load(sys.stdin)
    w=openpyxl.load_workbook(sys.argv[1],read_only=True,data_only=True)
    try:
        info=w.worksheets[1]
        m=[x[1] for x in info.values]
        if m[:2]!=['Complete',a['model']] or m[5]!=a['sha256']: raise ValueError('Workbook incomplete or model hash mismatch')
        tag=info.title.split()[-1]
        rows=w[a['metric'].title()+' '+tag].values
        header=list(next(rows))
        if a['asset'] not in header[1:]: raise ValueError('Unknown asset')
        i=header.index(a['asset'],1)
        seconds=a.get('seconds',m[4])
        data={r[0]:float(r[i]) for r in rows}
        if len(data)!=m[3] or max(data)!=m[4] or not all(map(math.isfinite,data.values())): raise ValueError('Incomplete results')
        if seconds not in data: raise ValueError('No hydraulic event at requested second')
        return dict(run=tag,events=len(data),asset=a['asset'],metric=a['metric'],unit=header[0].split('|')[-1].strip(),seconds=seconds,value=data[seconds],min=min(data.values()),max=max(data.values()))
    finally:w.close()
try: print(json.dumps(read()))
except Exception as e: print(json.dumps(dict(error=str(e))))
