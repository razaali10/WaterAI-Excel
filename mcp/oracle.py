from pathlib import Path
import os,sys,tempfile,hashlib,json,datetime,warnings
import epyt,numpy as np,xlsxwriter
ROOT=Path(__file__).resolve().parent
def run(src):
 raw=src.read_bytes()
 out=ROOT/(src.stem+'-'+datetime.datetime.now().strftime('%Y%m%d-%H%M%S-%f')+'.xlsx')
 with tempfile.TemporaryDirectory() as tmp,warnings.catch_warnings(record=True) as notes:
  warnings.simplefilter('always')
  model=Path(tmp)/'model.inp'
  model.write_bytes(raw)
  with __import__('contextlib').chdir(tmp):
   d=epyt.epanet(str(model),display_msg=False)
   # EPyT probes optional drawing coordinates when opening a model.
   geometry=[str(n.message) for n in notes if str(n.message)=='Error 254: function call contains node with no coordinates']
   notes[:]=[n for n in notes if str(n.message) not in geometry]
   try:
    nodes=list(d.getNodeNameID()); links=list(d.getLinkNameID())
    j=d.getNodeJunctionCount()
    u=d.getFlowUnits(); p=str(d.getOptionsPressureUnits())
    duration=int(d.getTimeSimulationDuration())
    version=int(d.getVersion())
    a=d.getComputedHydraulicTimeSeries(['Time','Pressure','Flow'])
    t=list(map(int,a.Time));a.node_ids=nodes;a.link_ids=links
    if d.api.errcode or t[0]!=0 or t[-1]!=duration or sorted(set(t))!=t: raise ValueError('Incomplete simulation')
   finally:d.unload()
 if notes:raise RuntimeError(str(notes[0].message))
 a.coordinateWarnings=len(geometry)
 a.units=(p,u);a.version=version
 return out,t,a

