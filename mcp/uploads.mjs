import fs from 'node:fs';
import path from 'node:path';
import {createHash} from 'node:crypto';
const hash=buf=>createHash('sha256').update(buf).digest('hex');
export function library(root){
 const home=path.dirname(root), inbox=path.join(home,'WaterAI-Inbox'), store=path.join(home,'WaterAI-Imports');
 const direct=path.join(process.env.APPDATA,'anythingllm-desktop','storage','direct-uploads');
 fs.mkdirSync(inbox,{recursive:true});fs.mkdirSync(store,{recursive:true});
 function list(){
  const a=[];
  for(const dir of [direct,inbox]){
   if(!fs.existsSync(dir))continue;
   for(const f of fs.readdirSync(dir,{withFileTypes:true})){
    if(!f.isFile())continue;
    const file=path.join(dir,f.name);
    const m=dir===direct?f.name.match(/^(.+\.inp)(?:\.txt)?-[\da-f-]{36}\.json$/i):f.name.match(/^(.+\.inp)$/i);
    if(!m||fs.statSync(file).size>15000000)continue;
    a.push({file,name:m[1],source:dir===direct?'AnythingLLM':'Inbox',stamp:fs.statSync(file).mtimeMs})
   }
  }
  return a.sort((x,y)=>y.stamp-x.stamp)
 }
 function capture(name){
  if(typeof name!=='string'||/[\/\\:]/.test(name))throw Error('Use the exact upload basename');
  const item=list().find(x=>x.name.toLowerCase()===name.toLowerCase());
  if(!item)throw Error('Upload not found. Attach an INP or place it in WaterAI-Inbox.');
  const bytes=item.source==='Inbox'?fs.readFileSync(item.file):Buffer.from(JSON.parse(fs.readFileSync(item.file,'utf8')).pageContent,'utf8');
  if(bytes.length>10000000||bytes.includes(0))throw Error('Expected a text INP up to 10 MB');
  const text=bytes.toString('utf8').replace(/;.*/g,'');
  if(!/^\s*\[JUNCTIONS\]/im.test(text)||!/^\s*\[END\]/im.test(text)||/^\s*(?:HYDRAULICS[ \t]+(?:USE|SAVE)|MAP[ \t]+\S|(?:DEMAND|HEAD|PRESSURE|FLOW|QUALITY|STATUS|REACTION|FRICTION|VELOCITY|HEADLOSS|ENERGY|ELEVATION|LENGTH|DIAMETER|SETTING|TIME)?\s*FILE[ \t]+\S|BACKDROP[ \t]+FILE|(?:SAVE|USE)[ \t]+HYDRAULICS)/im.test(text))throw Error('Use a complete self-contained EPANET INP without external file directives');
  const sha256=hash(bytes),model='INP_'+sha256.slice(0,16),file=path.join(store,model+'.inp');
  if(!fs.existsSync(file))fs.writeFileSync(file,bytes,{flag:'wx'});
  if(hash(fs.readFileSync(file))!==sha256)throw Error('Import hash mismatch');
  let sec='',objects={};
  for(const l of text.split(/\r?\n/)){
   let [id]=l.trim().split(/[ \t]+/);if(!id)continue;
   if(id.startsWith('[')){sec=id.toUpperCase();continue}
   if(/^\[(JUNCTIONS|RESERVOIRS|TANKS|PIPES|PUMPS|VALVES)\]$/.test(sec)){const group=objects[sec]??={count:0,sample:[]};group.count++;if(group.sample.length<8)group.sample.push(id)}
  }
  return {model,sha256,source:item.source,name:item.name,objects}
 }
 return {capture,list:()=>list().map(({name,source})=>({name,source})),store}
}

