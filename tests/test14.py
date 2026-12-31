from pathlib import Path
import sys
import json,os,pathlib,subprocess
c=json.loads((pathlib.Path(os.environ['APPDATA'])/'anythingllm-desktop/storage/plugins/anythingllm_mcp_servers.json').read_text(encoding='utf-8-sig'))['mcpServers']['waterai']
p=subprocess.Popen([c['command'],*c['args']],stdin=-1,stdout=-1,text=True,env={**os.environ,**c['env']})
def send(method,params={},id=1):
    q=dict(jsonrpc='2.0',method=method,params=params)
    if id:q['id']=id
    print(json.dumps(q),file=p.stdin,flush=True)
    if id:return json.loads(p.stdout.readline())['result']
def call(name,bad=False,**kwargs):
    x=send('tools/call',dict(name='waterai_'+name,arguments=kwargs))
    assert bool(x.get('isError'))==bad,x
    if not bad:return json.loads(x['content'][0]['text'])
print(send('initialize',dict(protocolVersion='2025-06-18',clientInfo=dict(name='check',version='1'),capabilities={})))
send('notifications/initialized',id=None)
print([x['name'] for x in send('tools/list')['tools']])

try:
 job=Path(Path('last-all').read_text().strip()).name
 data={'preview':call('preview',model='L-TOWN',id='p426',diameter=10,roughness=120)}
 assert not data['preview']['committed']
 for model,id in [('Net1','10'),('Net3','20'),('L-TOWN','p426')]:
  args=dict(model=model,job=job)
  data[model]={}
  for action in ['list','validate','restore','object','inp','xlsx']:
   r=call('worksheets',action=action,**args,**(dict(section='Pipes',id=id) if action=='object' else {}))
   data[model][action]=r
   print(model,action,str(r)[:80],flush=True)
   if action=='object':assert r['records'][0][0]==id
   if action=='inp':assert Path(r['file']).read_bytes()==Path(model+'.inp').read_bytes()
  Path('mcp14.json').write_text(json.dumps(data,indent=2))
finally:p.terminate()
