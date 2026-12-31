from independent import validate
from pathlib import Path
import json,hashlib,time
folder=Path('D:/WaterAI/Workbooks/WaterAI-Scenarios/e2b901e1bbe3')
for _ in range(180):
 d=json.loads((folder/'status.json').read_text())
 if d['status']!='running':break
 time.sleep(2)
assert d['status']=='PASS',d
r=d['results'][0]
assert r['inputs']['worksheetCommit'] and r['durationSeconds']==604800 and r['events']==2031
assert r['sha256']==json.loads(Path('mcp14.json').read_text())['preview']['proposed']
assert Path(r['input']).read_bytes()==Path('L-TOWN-intervention.inp').read_bytes()
assert hashlib.sha256(Path(r['workbook']).read_bytes()).hexdigest()==r['inputs']['workbookHash']
assert r['mapInteractions']==r['headers']=='PASS' and r['run'] in r['reopen']
d['independentRows']=validate(r)
for k in ['Pressure','Flow']:
 assert r[k]['outside']==0 and r[k]['count']==r['events']*r['nodes' if k=='Pressure' else 'links']
Path('agent14.json').write_text(json.dumps(d,indent=2))
print(r['run'],r['reopen'],r['workbook'])
