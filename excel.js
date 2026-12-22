// Minimal XLSX writer. All parts are generated in memory and stored in a ZIP.
function workbookZip(parts,mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'){
 const files=[],dir=[]
 let offset=0,size=0
 const u16=n=>[n&255,n>>>8&255],u32=n=>[...u16(n),...u16(n>>>16)]
 for(const [path,xml] of Object.entries(parts)){
  const name=enc.encode(path),body=xml instanceof Uint8Array?xml:enc.encode(xml)
  let crc=-1
  for(const byte of body){
   crc^=byte
   for(let i=0;i<8;i++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)
  }
  const fields=[20,0,0,0,0,0,0,0,33,0,...u32(~crc),...u32(body.length),...u32(body.length),...u16(name.length),0,0]
  const head=new Uint8Array([80,75,3,4,...fields,...name])
  const entry=new Uint8Array([80,75,1,2,20,0,...fields,...Array(10).fill(0),...u32(offset),...name])
  files.push(head,body);dir.push(entry);size+=entry.length;offset+=head.length+body.length
 }
 const end=new Uint8Array([80,75,5,6,0,0,0,0,...u16(dir.length),...u16(dir.length),...u32(size),...u32(offset),0,0])
 return new Blob([...files,...dir,end],{type:mime})
}
function makeExcel(rows,percent){
 const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
 const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
 const links=arr=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+arr.map(([type,path],i)=>'<Relationship Id="r'+i+'" Type="'+rel+'/'+type+'" Target="'+path+'"/>').join('')+'</Relationships>'
 const xml=x=>String(x).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
 const col=n=>(n>=26?col(Math.floor(n/26)-1):'')+String.fromCharCode(65+n%26)
 const cols=rows[0].map((h,j)=>{
  const values=rows.slice(1).map(r=>r[j])
  const numeric=values.some(v=>typeof v==='number')&&values.every(v=>v==null||typeof v==='number'||v==='\u2013'||v==='-')
  const width=percent.includes(j)?10:numeric?Math.max(10,...values.map(v=>typeof v==='number'?v.toLocaleString('en-US').length+2:0)):Math.min(52,Math.max(14,...rows.map(r=>String(r[j]??'').length+4)))
  return '<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+width+'" customWidth="1"/>'
 }).join('')
 const body=rows.map((r,i)=>'<row r="'+(i+1)+'" ht="'+(i?19:(rows[0].length===30?84:54))+'" customHeight="1">'+r.map((v,j)=>{
  const cell='<c r="'+col(j)+(i+1)+'"'
  if(v==null)return ''
  if(typeof v==='number')return cell+' s="'+(percent.includes(j)?3:Number.isInteger(v)?2:4)+'"><v>'+v+'</v></c>'
  return cell+' s="'+(i?0:1)+'" t="inlineStr"><is><t>'+xml(i?v:String(v).replace(" - ","\n"))+'</t></is></c>'
 }).join('')+'</row>').join('')
 const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.'
 return workbookZip({
 '[Content_Types].xml':'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="'+mime+'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+mime+'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="'+mime+'styles+xml"/></Types>',
 '_rels/.rels':links([['officeDocument','xl/workbook.xml']]),
 'xl/workbook.xml':'<workbook xmlns="'+ns+'" xmlns:r="'+rel+'"><sheets><sheet name="Matching PES" sheetId="1" r:id="r0"/></sheets></workbook>',
 'xl/_rels/workbook.xml.rels':links([['worksheet','worksheets/sheet1.xml'],['styles','styles.xml']]),
 'xl/styles.xml':'<styleSheet xmlns="'+ns+'"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="10"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF12565E"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf xfId="0"/><xf xfId="0" fontId="1" fillId="2" applyFill="1" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf xfId="0" numFmtId="3" applyNumberFormat="1"/><xf xfId="0" numFmtId="164" applyNumberFormat="1"/><xf xfId="0" numFmtId="4" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
 'xl/worksheets/sheet1.xml':'<worksheet xmlns="'+ns+'"><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols>'+cols+'</cols><sheetData>'+body+'</sheetData><autoFilter ref="A1:'+col(rows[0].length-1)+rows.length+'"/></worksheet>'
 })
}
function bindExcel(id,rows,percent=[],suffix='',date=$('day').value){
 const b=$('export-'+id)
 b.disabled=rows.length<2
 b.onclick=()=>{
  const a=document.createElement('a')
  a.href=URL.createObjectURL(makeExcel(rows,percent))
  a.download=['PES',b.dataset.title,suffix,id==='estimate'?'':date].filter(Boolean).join('-').replace(/[^a-z0-9_-]+/gi,'-')+'.xlsx'
  a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
 }
}
