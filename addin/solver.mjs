import {limits} from './persist.mjs';
import {Workspace,Project} from './index.mjs';
import engine from './engine/index.mjs';
export async function solve(bytes,wasmBinary){
 const w=new Workspace();await w.loadModuleVersion(()=>engine({wasmBinary}));
 const p=new Project(w);w.writeFile('case.inp',bytes);p.open('case.inp','r.rpt','out.bin');
 try{
 const ids=(n,get)=>Array.from({length:n},(_,i)=>get(i+1));
 const nodes=ids(p.getCount(0),p.getNodeId),links=ids(p.getCount(2),p.getLinkId);
 const objectLabels=[nodes.map((_,i)=>['Junction','Reservoir','Tank'][p.getNodeType(i+1)]||'Node'),links.map((_,i)=>['Check pipe','Pipe','Pump'][p.getLinkType(i+1)]||'Valve')];
 const rows=[],duration=p.getTimeParameter(0),units=p.getFlowUnits();
 p.openH();p.initH(0);
 do{
 limits(nodes.length,links.length,rows.length+1);
 const t=p.runH(), pressure=Array.from(p.getNodeValues(11)),flow=Array.from(p.getLinkValues(8));
 if(pressure.length!==nodes.length||flow.length!==links.length||!pressure.every(Number.isFinite)||!flow.every(Number.isFinite))throw Error('Invalid results');
 rows.push([t,pressure,flow]);
 }while(p.nextH()>0);
 p.closeH();if(rows.at(-1)[0]!==duration)throw Error('Incomplete run');
 return {objectLabels,nodes,links,rows,duration,units,version:w.version};
 }finally{p.close()}
}
