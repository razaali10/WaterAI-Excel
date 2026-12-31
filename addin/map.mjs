const $=id=>document.getElementById(id);
function element(parent,name,attrs){
 const el=document.createElementNS('http://www.w3.org/2000/svg',name);
 for(const [k,v] of Object.entries(attrs))el.setAttribute(k,v);
 parent.append(el);return el
}
const bounds=a=>a.reduce(([l,h],v)=>[Math.min(l,v),Math.max(h,v)],[Infinity,-Infinity]);
const fmt=v=>Math.abs(v)<.001&&v!==0?v.toExponential(2):v.toFixed(3);
const time=t=>[Math.floor(t/3600),Math.floor(t%3600/60),t%60].map(x=>String(x).padStart(2,'0')).join(':');
export function explore(r,bytes,tag,pressure,flow){
 const coords=new Map(),verts=new Map(),ends=new Map(),sources=new Set();
 let sec='';
 for(let line of new TextDecoder().decode(bytes).split(/\r?\n/)){
  let t=line.split(';')[0].trim().split(/\s+/),id=t[0];if(!id)continue;
  if(id.startsWith('[')){sec=id.toUpperCase();continue}
  if(['[PIPES]','[PUMPS]','[VALVES]'].includes(sec))ends.set(id,t.slice(1,3));
  if(['[TANKS]','[RESERVOIRS]'].includes(sec))sources.add(id);
  if(t.length>=3&&isFinite(+t[1])&&isFinite(+t[2])){
   let xy=[+t[1],+t[2]];
   if(sec==='[COORDINATES]')coords.set(id,xy);
   if(sec==='[VERTICES]'){if(!verts.has(id))verts.set(id,[]);verts.get(id).push(xy)}
  }
 }
 const schematic=r.nodes.some(id=>!coords.has(id));
 if(schematic){
  coords.clear();verts.clear();
  r.nodes.forEach((id,i)=>{const t=2*Math.PI*i/r.nodes.length;coords.set(id,[Math.cos(t),Math.sin(t)])});
 }
 const points=[...coords.values(),...[...verts.values()].flat()],map=$('map'),trend=$('trend'),slider=$('event'),asset=$('asset'),metric=$('metric');
 map.replaceChildren();$('analysis').hidden=false;slider.max=r.rows.length-1;slider.value=0;metric.selectedIndex=0;
 const [x,X]=bounds(points.map(p=>p[0])),[y,Y]=bounds(points.map(p=>p[1])),s=Math.min(336/(X-x||1),212/(Y-y||1));
 const xy=([a,b])=>[180+(a-(X+x)/2)*s,118-(b-(Y+y)/2)*s];
 const paths=r.links.map((id,i)=>{
  const [a,b]=(ends.get(id)||[]).map(k=>coords.get(k));if(!a||!b)return null;
  return element(map,'polyline',{points:[a,...verts.get(id)||[],b].map(xy).join(' '),fill:'none','data-link':i})
 });
 const dots=r.nodes.map((id,i)=>{
  if(!coords.has(id))return null;const [cx,cy]=xy(coords.get(id));
  return element(map,'circle',{cx,cy,'data-node':i,stroke:sources.has(id)?'#222':'white','stroke-width':sources.has(id)?1.5:.3})
 });
 const count=dots.filter(Boolean).length,edges=paths.filter(Boolean).length;
 $('coverage').textContent=count?(schematic?'Schematic (no complete coordinates) - ':'')+count+'/'+dots.length+' nodes · '+edges+'/'+paths.length+' links · Select on map or below':'No map coordinates. Select an asset below.';
 map.style.display=count?'block':'none';
 function render(){
  const m=metric.selectedIndex+1,i=+slider.value,j=asset.selectedIndex,v=r.rows[i][m],u=m===1?pressure:flow,[lo,hi]=bounds(v);
  const paint=t=>{const a=(t-lo)/(hi-lo||1);return a<.5?'#2054ad':a<.8?'#00a589':'#d88408'};
  $('legend').querySelector('i').style.background='linear-gradient(90deg,#2054ad 50%,#00a589 50% 80%,#d88408 80%)';
  $('low').textContent=fmt(lo);$('high').textContent=fmt(hi)+' '+u;
  paths.forEach((el,k)=>{if(el){el.setAttribute('stroke',m===1?'#9bb3bf':k===j?'#d22558':paint(v[k]));el.setAttribute('stroke-width',m===2&&k===j?4:m===2?2:1)}});
  dots.forEach((el,k)=>{if(el){el.setAttribute('fill',m===2?'#92aabb':k===j?'#d22558':paint(v[k]));el.setAttribute('r',m===1&&k===j?4:m===2?1:dots.length>300?1.55:3)}});
  $('time').textContent=time(r.rows[i][0]);$('value').textContent=fmt(v[j])+' '+u;
  let a=r.rows.map(row=>row[m][j]),[l,h]=bounds(a);
  const pt=k=>[5+350*r.rows[k][0]/(r.duration||1),82-74*(a[k]-l)/(h-l||1)];
  trend.replaceChildren();element(trend,'polyline',{points:a.map((_,k)=>pt(k)).join(' '),fill:'none',stroke:'#00786f','stroke-width':2});
  const [cx,cy]=pt(i);element(trend,'line',{x1:cx,x2:cx,y1:0,y2:90,stroke:'#9ab0bc'});element(trend,'circle',{cx,cy,r:4,fill:'#d22558'});
  $('stats').textContent='Min '+fmt(l)+' · Max '+fmt(h)+' '+u+' | 0 to '+time(r.duration)+' · '+r.rows.length+' events';
 }
 function choose(m,j){
  metric.selectedIndex=m;asset.replaceChildren(...(m?r.links:r.nodes).map(id=>new Option(id,id)));asset.selectedIndex=j;$('kind').textContent=m?'Link':'Node';render()
 }
 map.onclick=e=>{let d=e.target.dataset;if(d.node!=null)choose(0,+d.node);if(d.link!=null)choose(1,+d.link)};
 metric.onchange=()=>choose(metric.selectedIndex,0);asset.onchange=slider.oninput=render;
 $('prev').onclick=()=>{slider.stepDown();render()};$('next').onclick=()=>{slider.stepUp();render()};
 trend.onclick=e=>{const t=((e.clientX-trend.getBoundingClientRect().left)/trend.clientWidth*360-5)/350*r.duration;slider.value=r.rows.reduce((b,row,k)=>Math.abs(row[0]-t)<Math.abs(r.rows[b][0]-t)?k:b,0);render()};
 $('jump').onclick=()=>Excel.run(async c=>{const sh=c.workbook.worksheets.getItem(metric.value+' '+tag);sh.activate();sh.getCell(+slider.value+1,asset.selectedIndex+1).select();await c.sync()}).catch(e=>$('state').textContent=e.message);
 choose(0,0);return {count,edges}
}
