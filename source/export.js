function pack14(entries){
 const data=[],directory=[]
 let offset=0
 function words(...list){const b=[];for(let [x,n] of list)for(let i=0;i<n;i++){b.push(x&255);x>>>=8}return new Uint8Array(b)}
 for(let [path,xml] of Object.entries(entries)){
 const nm=utf.encode(path),b=utf.encode(xml),n=b.length
 let crc=-1
 for(let x of b){crc^=x;for(let j=0;j<8;j++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
 const common=words([20,2],[0,4],[0,2],[33,2],[~crc,4],[n,4],[n,4],[nm.length,2],[0,2])
 data.push(words([0x04034b50,4]),common,nm,b)
 directory.push(words([0x02014b50,4],[20,2]),common,words([0,4],[0,2],[0,4],[offset,4]),nm)
 offset+=30+nm.length+n
 }
 let count=Object.keys(entries).length
 return new Blob([...data,...directory,words([0x06054b50,4],[0,4],[count,2],[count,2],[directory.reduce((n,b)=>n+b.length,0),4],[offset,4],[0,2])],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})
}
function workbook14(m){
 const a='http://schemas.openxmlformats.org/',main=a+'spreadsheetml/2006/main',rel=a+'officeDocument/2006/relationships',pkg=a+'package/2006/relationships'
 const x=v=>String(v).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
 const links=rows=>'<Relationships xmlns="'+pkg+'">'+rows.map(([type,target],i)=>'<Relationship Id="r'+i+'" Type="'+rel+'/'+type+'" Target="'+target+'"/>').join('')+'</Relationships>'
 let files={'_rels/.rels':links([['officeDocument','xl/workbook.xml']])},types='',sheets='',rs=[]
 function add(path,type,content){files[path]=content;types+='<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.'+type+'+xml"/>'}
 const tables=parseModel(m.text,m.name).tables
 tables.README.rows.push(['SHA256',m.hash])
 tables.Run.rows[0]=['Status',m.run||'Inputs only','Standalone input export']
 if(m.history.length)tables.History={h:['Time','Sheet','ID','Parameter','Before','After'],rows:m.history.flatMap(v=>v.changes.map(e=>[v.at,e.sheet,e.id,e.field,e.before,e.value]))}
 Object.entries(tables).forEach(([s,t],i)=>{
 let k=i+1,ref='A1:'+String.fromCharCode(64+t.h.length)+Math.max(2,t.rows.length+1)
 const path='worksheets/sheet'+k+'.xml'
 sheets+='<sheet name="'+s+'" sheetId="'+k+'" r:id="r'+i+'"/>'
 rs.push(['worksheet',path])
 files['xl/worksheets/_rels/sheet'+k+'.xml.rels']=links([['table','../tables/table'+k+'.xml']])
 add('xl/'+path,'worksheet','<worksheet xmlns="'+main+'" xmlns:r="'+rel+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+t.h.map((h,j)=>'<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+Math.min(70,Math.max(16,h.length+4,...t.rows.slice(0,300).map(r=>String(r[j]).length+2)))+'" customWidth="1"/>').join('')+'</cols><sheetData>'+[t.h,...t.rows].map((r,j)=>'<row r="'+(j+1)+'">'+r.map(v=>typeof v==='number'?'<c><v>'+v+'</v></c>':'<c t="inlineStr" s="1"><is><t xml:space="preserve">'+x(v)+'</t></is></c>').join('')+'</row>').join('')+'</sheetData><tableParts count="1"><tablePart r:id="r0"/></tableParts></worksheet>')
 add('xl/tables/table'+k+'.xml','table','<table xmlns="'+main+'" id="'+k+'" name="WI_'+s+'" displayName="WI_'+s+'" ref="'+ref+'" totalsRowShown="0"><autoFilter ref="'+ref+'"/><tableColumns count="'+t.h.length+'">'+t.h.map((h,j)=>'<tableColumn id="'+(j+1)+'" name="'+x(h)+'"/>').join('')+'</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>')
 })
 add('xl/workbook.xml','sheet.main','<workbook xmlns="'+main+'" xmlns:r="'+rel+'"><sheets>'+sheets+'</sheets></workbook>')
 add('xl/styles.xml','styles','<styleSheet xmlns="'+main+'"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" applyNumberFormat="1" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
 files['xl/_rels/workbook.xml.rels']=links([...rs,['styles','styles.xml']])
 files['[Content_Types].xml']='<Types xmlns="'+a+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+types+'</Types>'
 return pack14(files)
}
