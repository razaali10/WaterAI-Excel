import pathlib,os,sys,subprocess,json,secrets
from pathlib import Path
job=secrets.token_hex(6)
name=sys.argv[1]
d=Path('D:/WaterAI/Workbooks/WaterAI-Scenarios')/job
d.mkdir()
if name=='edit':
 name='L-TOWN'
 (d/'edits.json').write_text(json.dumps([dict(model=name,id='p426',field=k,value=v) for k,v in [('diameter',10),('roughness',120)]]))
Path('last-'+sys.argv[1]).write_text(str(d))
with (d/'worker.log').open('w') as log:subprocess.run([sys.executable,str(Path(os.environ['LOCALAPPDATA'])/'Programs/WaterAI-MCP/live_worker.py'),job,name,'1'],stdout=log,stderr=log)
print((d/'status.json').read_text()[-500:])
