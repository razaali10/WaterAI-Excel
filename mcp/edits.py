import re,math
FIELDS={'diameter':('PIPES',4),'roughness':('PIPES',5),'tankLevel':('TANKS',2),'valveSetting':('VALVES',5),'pumpCurve':('PUMPS',None)}
def require(ok,msg):
 if not ok:raise ValueError(msg)
def number(x):
 require(type(x) in (float,int) and math.isfinite(x) and abs(x)<1e10,'Expected finite numeric input')
 return str(x).encode()
def edit(raw,changes):
 lines=raw.splitlines(keepends=True)
 records={};sec=''
 for i,line in enumerate(lines):
  v=line.split(b';')[0].split()
  if not v:continue
  if v[0].startswith(b'['):sec=v[0].strip(b'[]').decode('ascii').upper();continue
  records.setdefault((sec,v[0].decode('latin1').lower()),[]).append((i,v))
 def get(section,key):
  rows=records.get((section,key.lower()),[])
  require(len(rows)==1,'Unknown or ambiguous '+section+' ID '+key)
  return rows[0]
 def replace(i,k,val):
  m=list(re.finditer(rb'\S+',lines[i].split(b';')[0]))[k]
  lines[i]=lines[i][:m.start()]+val+lines[i][m.end():]
 seen=set();audit=[]
 for c in changes:
  require(isinstance(c,dict) and set(c)=={'model','field','id','value'},'Expected model, field, id and value')
  key=c['id'];field=c['field'];value=c['value']
  require(isinstance(key,str) and 0<len(key)<=45 and field in FIELDS,'Invalid asset or field')
  section,k=FIELDS[field]
  prefix=section[:-1].lower()+' '
  if (section,key.lower()) not in records:
   alias=re.fullmatch(re.escape(section[:-1])+r'[ _:-]*(.+)',key,re.I)
   if alias and (section,alias[1].lower()) in records:key=alias[1]
  i,v=get(section,key)
  c=dict(c,id=v[0].decode('latin1'))
  require((i,field) not in seen,'Duplicate edit')
  seen.add((i,field))
  if field=='pumpCurve':
   require(v[3].upper()==b'HEAD','Only HEAD pumps support curve edits')
   curve=v[4].decode('latin1').lower()
   require(sum(1 for (s,_),rows in records.items() if s=='PUMPS' for _,p in rows if p[3].upper()==b'HEAD' and p[4].decode('latin1').lower()==curve)==1,'Shared curve requires a separate curve ID')
   pts=records.get(('CURVES',curve),[])
   require(isinstance(value,list) and 1<=len(value)<=100 and all(isinstance(p,list) and len(p)==2 for p in value),'Expected [[flow,head],...]')
   for q,h in value:
    number(q);number(h);require(q>=0 and h>=0,'Negative pump coordinate')
   require(value[0][1]>0 and value[-1][0]>0 and all(a[0]<b[0] and a[1]>b[1] for a,b in zip(value,value[1:])),'Curve needs increasing flow and decreasing head')
   require(pts and len(value)==len(pts),'Provide exactly '+str(len(pts))+' curve points')
   before=[[float(p[1]),float(p[2])] for _,p in pts]
   for (j,_),(q,h) in zip(pts,value):replace(j,1,number(q));replace(j,2,number(h))
  else:
   val=number(value);before=float(v[k])
   if field=='tankLevel':require(float(v[3])<=value<=float(v[4]),'Initial tank level outside tank bounds')
   elif field=='valveSetting':
    require(v[4].upper() in (b'PRV',b'PSV',b'PBV',b'FCV',b'TCV') and value>=0,'Expected nonnegative numeric valve setting')
   else:require(value>0,'Diameter and roughness must be positive')
   replace(i,k,val)
  require(before!=value,'No change for '+key)
  audit.append({**c,'before':before})
 return b''.join(lines),audit
