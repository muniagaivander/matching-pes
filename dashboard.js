const $=id=>document.getElementById(id), types=['Usaha','Keluarga','Individu'], enc=new TextEncoder(), dec=new TextDecoder(), bytes=s=>Uint8Array.from(atob(s),x=>x.charCodeAt(0))
let key,vault,data,proof,isAdmin=false,records=[],simulation,busy=false
async function unpack(payload){
 const b=bytes(payload)
 return JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:b.slice(0,12)},key,b.slice(12))))
}
function actual(day,fields){
 const rev=records.find(x=>x.kind==='actual'&&x.day===day)?.rev||0
 return {day,kind:'actual',rev,...fields}
}
async function sync(changes=[],selected){
 if(busy)throw Error('Sinkronisasi masih berjalan.')
 busy=true
 $('sync').disabled=true
 try{
 const next=await requestReports('matching_pes_sync',changes),days={},times={}
 let estimate=null
 for(const r of next){
  if(r.archived)continue
  if(r.kind==='simulation'){estimate=await unpack(r.payload);continue}
  days[r.day]=r.payload
  times[r.day]=Date.parse(r.updated_at)
 }
 if(!Object.keys(days).length)throw Error('Tidak ada laporan aktual.')
 records=next;simulation=estimate;vault.days=days;vault.times=times
 vault.simulation=next.find(r=>r.kind==='simulation'&&!r.archived)?.payload
 await refresh(days[selected]?selected:undefined)
 $('cloud').textContent='Supabase · Terakhir dimuat '+new Date().toLocaleTimeString('id-ID')
 }catch(e){
 $('cloud').textContent='Sinkronisasi gagal. Muat ulang data untuk memeriksa perubahan.'
 throw e
 }finally{busy=false;$('sync').disabled=false}
}
$('sync').onclick=()=>sync().catch(e=>alert(e.message))
async function readDay(d){
 const report=await unpack(vault.days[d])
 // The 10 December roster predates the assignment changes in the base workbook.
 if(d==='2026-12-10'){
  for(const row of report.a){
   const names=new Set(types.map(t=>report[t][row[0]]?.[10]?.split(' (')[0].trim()).filter(Boolean))
   if(names.size===1)row[1]=[...names][0]
  }
 }
 return report
}
$('login').onsubmit=async e=>{
 e.preventDefault()
 const submit=$('login').querySelector('button')
 if(submit.disabled)return
 submit.disabled=true
 $('err').textContent=''
 try{
 const username=$('user').value.trim()
 const admin=username==='adminmatching6400'
 if(!admin&&username!=='viewer6400')throw Error()
 vault=await (await fetch('reports.json?v=7')).json()
 const role=admin?'admin':'viewer'
 const authKey=await crypto.subtle.importKey('raw',enc.encode($('pass').value),'PBKDF2',false,['deriveBits'])
 const bits=await crypto.subtle.deriveBits({name:'PBKDF2',salt:enc.encode('matching-pes-6400-v1-'+role),iterations:600000,hash:'SHA-256'},authKey,256)
 proof=Array.from(new Uint8Array(bits),x=>x.toString(16).padStart(2,'0')).join('')
 const access=admin?vault:await requestReports('matching_pes_viewer_login')
 if(!access)throw Error()
 const salt=bytes(access.salt), base=await crypto.subtle.importKey('raw',enc.encode($('pass').value),'PBKDF2',false,['deriveKey'])
 const wrapping=await crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:600000,hash:'SHA-256'},base,{name:'AES-GCM',length:256},false,['encrypt','decrypt'])
 const wrapped=bytes(access.wrapped)
 const raw=await crypto.subtle.decrypt({name:'AES-GCM',iv:wrapped.slice(0,12)},wrapping,wrapped.slice(12))
 key=await crypto.subtle.importKey('raw',raw,'AES-GCM',false,admin?['encrypt','decrypt']:['decrypt'])
 const geoBytes=bytes(vault.districts)
 districts=JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:geoBytes.slice(0,12)},key,geoBytes.slice(12))))
 isAdmin=admin
 await sync()
 for(const id of ['restore','backup','importPanel'])$(id).hidden=!admin
 $('role').textContent=admin?'Admin':'Viewer'
 startMatching();$('logout').hidden=false;$('login').hidden=true;$('login').reset()
 }catch(e){$('err').textContent='Periksa username, kata sandi, dan koneksi internet.'}finally{submit.disabled=false}
}
$('logout').onclick=()=>location.reload()
$('backup').onclick=()=>{
 if(!isAdmin)return
 const a=document.createElement('a');a.download='Cadangan-Matching.pes';a.href=URL.createObjectURL(new Blob([JSON.stringify(vault)]));a.click()
}
const options=(id,values)=>$(id).replaceChildren(...values.map(x=>new Option(x,x)))
async function refresh(selected){
 const days=Object.keys(vault.days).sort().reverse()
 options('day',days);$('day').value=selected||days[0]
 const rows=[]
 $('estimatePanel').hidden=true
 if(simulation&&!vault.days['2026-12-09']){
  $('day').add(new Option('2026-12-09 (Simulasi)','2026-12-09'))
  showEstimate(simulation.rows)
 }
 const history=[['Tanggal',...types.flatMap(t=>[t+' selesai',t+' target',t+' progres'])]]
 for(const d of days){
  const v=await readDay(d),counts=types.map(t=>sum(v,v.a,t))
  rows.push([d,...counts.map(ratio)])
  history.push([d,...counts.flatMap(([n,m])=>[n,m,m?n/m:null])])
 }
 bindExcel('historyTable',history,[3,6,9])
 table('historyTable',['Tanggal',...types],rows)
 await change()
}
async function change(){
 const date=$('day').value
 const simulated=date==='2026-12-09'&&!vault.days[date]&&!!simulation
 $('panel').classList.toggle('simulating',simulated)
 $('actualDay').hidden=simulated
 $('simDay').hidden=!simulated
 if(simulated){
  $('removeDay').hidden=true
  return
 }
 const report=await readDay(date)
 if(date!==$('day').value)return
 data=report
 const removed=records.filter(r=>r.archived&&r.kind==='actual').sort((a,b)=>b.updated_at.localeCompare(a.updated_at))[0]
 $('undoDay').hidden=!isAdmin||!removed
 if(removed){
  $('undoDay').textContent='Pulihkan laporan '+removed.day
  $('undoDay').dataset.day=removed.day
 }
 $('removeDay').hidden=!isAdmin||Object.keys(vault.days).length<=1
 const areas=new Map(data.a.map(a=>[a[0].slice(0,4),a[2]]))
 $('area').replaceChildren(new Option('Semua kabupaten/kota',''),
  ...Array.from(areas.keys()).sort().map(code=>new Option(code+' - '+areas.get(code),code)))
 render()
}
$('day').onchange=change
function clericalDone(r){
 return r[11]?Number(r[0]>0&&r[11].unprocessed===0):r[1]
}
function hasBreakdown(v){
 return types.every(t=>Object.values(v[t]).some(r=>r[11]))
}
function sum(v,list,t){
 let finished=0,tasks=0,target=0,completedUnits=0,pending=0
 for(const [id] of list){
  const r=v[t][id]
  if(!r)continue
  const [taskTarget,,units]=r
  finished+=clericalDone(r)
  tasks+=taskTarget
  target+=units
  completedUnits+=r[11]?units-r[11].unprocessed:r[1]?units:0
  pending+=r[11]?.pending??0
 }
 return [finished,tasks,target,completedUnits,pending]
}
const pct=([n,m])=>m?(100*n/m).toLocaleString('id-ID',{maximumFractionDigits:1})+'%':'–',ratio=x=>x[0]+' / '+x[1]+'  ·  '+pct(x)
function table(id,headers,rows){
 if(id==='detail')bindExcel(id,[headers,...rows.map(r=>r.map((x,j)=>j===5&&x!==''&&Number.isFinite(+x)?+x:x))],[],[$('kind').value,$('status').value].join('-'))
 const t=document.createElement('table')
 for(const [i,r] of [headers,...rows].entries()){
 const tr=t.insertRow()
 for(const x of r){const c=document.createElement(i?'td':'th');c.textContent=x;tr.append(c)}
 }
 $(id).replaceChildren(t)
 if(id==='detail'||id==='fDetail')glossary(id)
}
function render(){
 const list=data.a.filter(a=>(!$('area').value||a[0].startsWith($('area').value))&&a[1].toLowerCase().includes($('q').value.toLowerCase()))
 trail=[];regionTable(list)
 const groups=Object.groupBy(list,a=>a[1]),stats=types.map(t=>sum(data,list,t))
 const total=stats.reduce((a,b)=>a.map((x,i)=>x+b[i]),[0,0,0,0,0])
 const fmt=x=>x.toLocaleString('id-ID')
 const modern=hasBreakdown(data)
 $('basis').textContent=modern?'Selesai clerical = target dikurangi kolom M. Sub SLS selesai jika M nol. Kolom O sudah termasuk dalam muatan selesai.':'Format lama menggunakan status Selesai Clerical per Sub SLS. Angka menunggu persetujuan terpisah tidak tersedia untuk semua jenis.'
 $('cards').innerHTML=[total,...stats].map(([n,m,target,done,pending],i)=>{
  const title=types[i-1]||'Semua pekerjaan'
  return '<article class="'+(i?'':'hero')+'"><b>'+title+'</b>'+
   '<strong>'+pct([done,target])+'</strong><div class="units">'+fmt(done)+' / '+fmt(target)+'</div>'+
   '<div>Muatan selesai clerical</div><progress aria-label="Muatan selesai clerical '+title+'" value="'+done+'" max="'+(target||1)+'"></progress>'+
   '<div class="slsStat"><span>'+(i?'Sub SLS':'Tugas Sub SLS')+' selesai</span><b>'+pct([n,m])+'</b></div>'+
   '<div>'+fmt(n)+' / '+fmt(m)+'</div>'+
   (modern?'<div class="slsStat"><span>Belum clerical</span><b>'+fmt(target-done)+'</b></div><div>Sudah clerical, belum disetujui</div><b>'+fmt(pending)+' muatan · '+pct([pending,target])+'</b><br>':'')+
   (i?'':'<small>'+Object.keys(groups).length+' operator &middot; '+list.length+' Sub SLS</small>')+'</article>'
 }).join('')
 matchingTable('summaryTable','Operator',groups,list,'Total operator',(first,label,rows,total,remaining)=>{
  first.textContent=label
  const hint=document.createElement('small')
  const [target]=total
  hint.textContent='Sisa '+remaining.toLocaleString('id-ID')+' dari '+target.toLocaleString('id-ID')
  first.append(hint)
 })
 const t=$('kind').value,rows=[]
 for(const a of list){
 const r=data[t][a[0]],s=!r?'Tidak dilaporkan':!r[0]?'Tanpa target':clericalDone(r)?'Selesai':'Belum selesai'
 if($('status').selectedIndex&&s!==$('status').value)continue
 rows.push([a[1],a[0],a[3]+' · '+a[4],a[5],s,a[6+types.indexOf(t)],...(r?r.slice(2,10):Array(8).fill('–')),r?.[10]||'–'])
 }
 $('note').textContent=rows.length+' Sub SLS · Progres Sub SLS pada kartu dan riwayat dihitung dari Selesai Clerical ÷ Target Subsls. Operator mengikuti alokasi.'
 table('detail',['Operator','Kode','Desa / SLS','Sampel','Status','Muatan','Target','Match','Mungkin','Hanya PES','Hanya SE',...(modern?['Belum clerical (M)','Sudah clerical, belum disetujui (O)']:[t==='Usaha'?'Belum clerical':'Menunggu review']),'Approved','Rejected','Operator laporan'],rows)
}
for(const id of ['kind','status','area','q'])$(id).oninput=render

async function excel(file){
 const b=new Uint8Array(await file.arrayBuffer()),view=new DataView(b.buffer),u=i=>view.getUint16(i,true),l=i=>view.getUint32(i,true)
 let p=b.length-22
 while(p>=0&&l(p)!==0x06054b50)p--
 if(p<0)throw Error('File XLSX tidak valid')
 const count=u(p+10),docs={}
 p=l(p+16)
 for(let i=0;i<count;i++){
 const name=dec.decode(b.slice(p+46,p+46+u(p+28)))
 if(['xl/sharedStrings.xml','xl/worksheets/sheet1.xml'].includes(name)){
 const j=l(p+42),start=j+30+u(j+26)+u(j+28)
 let xml=b.slice(start,start+l(p+20))
 if(u(p+10)===8)xml=await new Response(new Blob([xml]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer()
 docs[name]=new DOMParser().parseFromString(dec.decode(xml),'application/xml')
 }
 p+=46+u(p+28)+u(p+30)+u(p+32)
 }
 const strings=Array.from(docs['xl/sharedStrings.xml']?.querySelectorAll('si')||[],x=>x.textContent)
 return Array.from(docs['xl/worksheets/sheet1.xml'].querySelectorAll('row'),row=>{
 const r=[]
 for(const c of row.querySelectorAll('c')){
 const col=c.getAttribute('r').match(/^[A-Z]+/)[0]
 const index=Array.from(col).reduce((n,ch)=>26*n+ch.charCodeAt(0)-64,0)-1
 if(index<16384)r[index]=c.getAttribute('t')==='s'?strings[+c.textContent]:c.textContent
 }
 return r
 }).filter(r=>r[0])
}
$('files').onchange=()=>{
 const dates=new Set(Array.from($('files').files,f=>f.name.match(/20\d\d-\d\d-\d\d/)?.[0]).filter(Boolean))
 $('date').value=dates.size===1?[...dates][0]:''
}
$('save').onclick=async()=>{
 if(!isAdmin)return
 try{
 const d=$('date').value,v={};if(!d)throw Error('Pilih tanggal laporan.')
 for(const f of $('files').files){
 const [h,...rows]=await excel(f)
 if(h[9]==='Kode SLS'&&!v.a){
 v.a=rows.map(r=>[9,15,4,8,10,17,11,13,12,6].map(j=>r[j]));continue
 }
 const t=types.find(x=>h[2]==='Target '+x+' Matching')
 if(!t||!rows.length)throw Error('Format laporan tidak dikenali atau kosong di '+f.name)
 if(v[t])throw Error('Dua laporan '+t+' dipilih. Pilih satu file per jenis pekerjaan.')
 const modern=h.includes('Sudah Clerical belum Diapprove (Jumlah)')
 const fields=['Target Subsls','Selesai Clerical (Jumlah)',h[2],'Match','Mungkin Match','Hanya ada di PES','Hanya ada di SE',t==='Usaha'?'Belum Clerical':modern?'Sudah Clerical belum Diapprove':'Menunggu Review','Approved','Rejected']
 if(modern)fields.push('Jumlah '+t+' SE',t==='Usaha'?'Sudah Clerical belum Diapprove':'Belum Clerical')
 const cols=fields.map((field,i)=>{
 const label=i<3||i===10?field:field+' (Jumlah)'
 if(!h.includes(label))throw Error('Kolom '+label+' tidak ditemukan di '+f.name)
 return h.indexOf(label)
 })
 v[t]={}
 for(const r of rows){
 const id=r[1]?.match(/\[(\d{16})\]/)?.[1],a=cols.map(j=>r[j]?.trim()?Number(r[j]):NaN)
 if(!id||v[t][id]||a.some(n=>!Number.isSafeInteger(n)||n<0)||a[1]>a[0]||a[0]>1||(modern&&a[7]+a[11]>a[2]))throw Error('Periksa baris '+r[1])
 v[t][id]=[...a.slice(0,10),r[0]]
 if(modern)v[t][id].push({se:a[10],pending:t==='Usaha'?a[11]:a[7],unprocessed:t==='Usaha'?a[7]:a[11]})
 }
 }
 v.a??=data.a
 const ids=new Set(v.a.map(a=>a[0]))
 if(ids.size!==v.a.length||v.a.some(a=>!a[1]||!/^\d{16}$/.test(a[0])))throw Error('Periksa kode dan operator di alokasi.')
 for(const t of types){
 if(!v[t])throw Error('Laporan '+t+' belum dipilih.')
 if(Object.keys(v[t]).some(id=>!ids.has(id)))throw Error('Ada Sub SLS baru. Sertakan alokasi terbaru.')
 }
 if(vault.days[d]&&!confirm('Ganti laporan '+d+' di Supabase untuk semua pengguna?'))return
 const iv=crypto.getRandomValues(new Uint8Array(12)),b=new Uint8Array(await crypto.subtle.encrypt({name:'AES-GCM',iv},key,enc.encode(JSON.stringify(v))))
 let str='';for(const x of [...iv,...b])str+=String.fromCharCode(x)
 await sync([actual(d,{payload:btoa(str)})],d)
 $('files').value='';$('q').value='';render()
 alert('Laporan '+d+' tersimpan di Supabase.')
 }catch(e){alert(e.message)}
}

$('restore').onclick=()=>isAdmin&&$('archive').click()
$('archive').onchange=async()=>{
 if(!isAdmin)return
 try{
 const imported=JSON.parse(await $('archive').files[0].text())
 const changes=[]
 const days=Object.keys(imported.days)
 if(!days.length)throw Error()
 for(const d of days){
 if(!/^\d{4}-\d{2}-\d{2}$/.test(d))throw Error()
 const b=bytes(imported.days[d])
 const record=JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:b.slice(0,12)},key,b.slice(12))))
 if(record.stage||!record.a||!types.every(t=>record[t]))throw Error()
 changes.push(actual(d,{payload:imported.days[d]}))
 }
 if(!confirm('Pulihkan '+days.length+' laporan aktual ke Supabase untuk semua pengguna? Tanggal yang sama akan diganti.'))return
 await sync(changes)
 alert('Cadangan laporan aktual dipulihkan ke Supabase.')
 }catch{alert('Periksa cadangan dan koneksi Supabase. Muat ulang untuk memastikan hasil.')}
 finally{$('archive').value=''}
}

let districts={},trail=[]
function regionTable(list){
 const levels=['Kabupaten/kota','Kecamatan','Desa/kelurahan','Sub SLS']
 const name=(a,i)=>[a[2],a[9]||districts[a[0].slice(0,7)]||a[0].slice(0,7),a[3],a[4]][i]
 const depth=trail.length, prefix=trail.at(-1)?.code||''
 const subset=list.filter(a=>a[0].startsWith(prefix))
 $('flatCount').textContent=subset.length+' Sub SLS'
 const groups=Object.groupBy(subset,a=>a[0].slice(0,[4,7,10,16][depth]))
 const nav=$('trail')
 nav.replaceChildren()
 ;['Semua wilayah',...trail.map(x=>x.label)].forEach((label,i)=>{
  const b=document.createElement('button')
  b.textContent=label;b.disabled=i===trail.length
  b.onclick=()=>{trail=trail.slice(0,i);regionTable(list)}
  nav.append(b)
 })
 matchingTable('geo',levels[depth],groups,subset,'Total wilayah',(first,code,rows)=>{
   const label=name(rows[0],depth)
   const el=document.createElement(depth<3?'button':'span')
   el.textContent=label+(depth<3?' ›':'')
   if(depth<3)el.onclick=()=>{trail.push({code,label});regionTable(list)}
   const hint=document.createElement('small');hint.textContent=code
   first.append(el,hint)
 })
 matchingTable('geoSls','Sub SLS',Object.groupBy(subset,a=>a[0]),subset,'Total Sub SLS',(first,code,rows)=>{
   const hint=document.createElement('small'),area=document.createElement('small')
   hint.textContent=code
   area.textContent=[2,1,0].map(i=>name(rows[0],i)).join(' / ')
   first.append(name(rows[0],3),hint,area)
 })
}
function matchingTable(container,title,groups,subset,totalLabel,drawLabel){
 const table=document.createElement('table'),head=table.createTHead(),top=head.insertRow(),bottom=head.insertRow()
 function header(row,label,span=1){
  const h=document.createElement('th');h.colSpan=span;h.textContent=label;row.append(h);return h
 }
 header(top,title).rowSpan=2
 const labels=['Match','Mungkin Match','Tidak Match']
 if(hasBreakdown(data))labels.push('Sudah clerical, belum disetujui')
 for(const group of ['Total Muatan',...types]){
  header(top,group,labels.length)
  for(const label of labels)header(bottom,label)
 }
 const isGeo=container==='geo'||container==='geoSls'
 const headRow=[title,isGeo?'Kode wilayah':'Sisa muatan']
 const percents=[]
 for(const type of ['Total Muatan',...types]){
  headRow.push(type+' - Target')
  for(const label of labels){
   headRow.push(type+' - '+label,type+' - '+label+' %')
   percents.push(headRow.length-1)
  }
 }
 const exported=[headRow]
 const body=table.createTBody()
 function add(rows,code){
  const tr=body.insertRow(),first=tr.insertCell()
  const counts=types.map(t=>rows.reduce((acc,[id])=>{
   const r=data[t][id]
   return r?acc.map((n,i)=>n+(i===4?r[11].pending:r[i+2])):acc
  },Array(labels.length+1).fill(0)))
  const total=counts.reduce((a,b)=>a.map((x,i)=>x+b[i]))
  const remaining=isGeo?null:total[0]-types.reduce((done,t)=>done+sum(data,rows,t)[3],0)
  const line=[code===undefined?totalLabel:isGeo?rows[0][[2,9,3,4][code.length===16?3:trail.length]]||districts[code]||code:code,isGeo?code:remaining]
  for(const [target,...values] of [total,...counts]){
   line.push(target)
   for(const n of values)line.push(n,target?n/target:null)
  }
  exported.push(line)
  if(isGeo&&code===undefined)first.textContent=totalLabel
  else drawLabel(first,code??totalLabel,rows,total,remaining)
  for(const [target,...values] of [total,...counts])for(const n of values){
   const cell=tr.insertCell(),sub=document.createElement('span')
   cell.textContent=target?n.toLocaleString('id-ID'):'–'
   sub.textContent=pct([n,target]);cell.append(sub)
   cell.title='Target PES '+target.toLocaleString('id-ID')
  }
 }
 for(const code of Object.keys(groups).sort())add(groups[code],code)
 add(subset)
 bindExcel(container,exported,percents,isGeo?[title,...trail.map(x=>x.label)].join('-'):'')
 $(container).replaceChildren(table);glossary(container);$(container).scrollTo(0,0)
}

const views=document.querySelectorAll('nav [data-view]')
for(const button of views)button.onclick=()=>{
 $('slsPanel').hidden=button.dataset.view!=='geo'
 for(const item of views){
  const active=item===button
  $('view-'+item.dataset.view).hidden=!active
  if(active)item.setAttribute('aria-current','page')
  else item.removeAttribute('aria-current')
 }
}
$('timeline').onclick=()=>$('historyDialog').showModal()
$('closeHistory').onclick=()=>$('historyDialog').close()

$('removeDay').onclick=async()=>{
 const d=$('day').value
 if(!isAdmin||Object.keys(vault.days).length<=1)return
 if(!confirm('Arsipkan laporan '+d+' di Supabase untuk semua pengguna? Bisa dipulihkan dari Riwayat.'))return
 try{await sync([actual(d,{archived:true})])}catch(e){alert(e.message)}
}
$('undoDay').onclick=async()=>{
 if(!isAdmin)return
 const d=$('undoDay').dataset.day
 if(!confirm('Pulihkan '+d+' untuk semua pengguna?'))return
 try{await sync([actual(d,{archived:false})],d);$('historyDialog').close()}catch(e){alert(e.message)}
}
function showEstimate(rows){
 const headers=['Operator',...types.map(t=>t+' estimasi 09/12/2026'),'Estimasi 09/12 (50%)','Aktual 10/12','Target','Progres estimasi']
 const formatted=rows.map(row=>row.map((x,i)=>i===7?pct([row[4],row[6]]):x.toLocaleString('id-ID')))
 for(const id of ['estimate','simRows']){
  table(id,headers,formatted)
  bindExcel(id,[headers,...rows],[7])
 }
 const total=rows.at(-1)
 $('simTotal').textContent=formatted.at(-1)[4]+' / '+formatted.at(-1)[6]+' muatan ('+pct([total[4],total[6]])+')'
 $('estimatePanel').hidden=false
}

// Word report, Lampiran 3. Keep the simulation separate from actual observations.
function reportDate(day){
 const [year,month,date]=day.split('-')
 return Number(date)+'-'+month+'-'+year
}
const wordTypes=['Usaha','Individu','Keluarga']
const simDate='2026-12-09'
const isEstimate=d=>d===simDate&&!vault.days[d]
const wordNum=n=>n.toLocaleString('id-ID',{maximumFractionDigits:2})
const wordPct=(n,d)=>d?(100*n/d).toLocaleString('id-ID',{minimumFractionDigits:2,maximumFractionDigits:2})+'%':'–'
function xmlText(value){
 return String(value).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
}
function paragraph(text,size=18,bold=false,color='17384C',align='left',pad=0,breakPage=false){
 return '<w:p><w:pPr>'+(breakPage?'<w:pageBreakBefore/>':'')+'<w:spacing w:before="0" w:after="'+pad+'"/><w:jc w:val="'+align+'"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'+(bold?'<w:b/>':'')+'<w:color w:val="'+color+'"/><w:sz w:val="'+size+'"/></w:rPr><w:t xml:space="preserve">'+xmlText(text)+'</w:t></w:r></w:p>'
}
function wordTable(widths,labels,base,rows){
 const width=widths.reduce((n,x)=>n+x,0)
 const borders=['top','bottom','left','right','insideH','insideV'].map(x=>'<w:'+x+' w:val="single" w:sz="4" w:color="B5CAD2"/>').join('')
 let out='<w:tbl><w:tblPr><w:tblW w:w="'+width+'" w:type="dxa"/><w:tblBorders>'+borders+'</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar>'+['top','left','bottom','right'].map(x=>'<w:'+x+' w:w="36" w:type="dxa"/>').join('')+'</w:tblCellMar></w:tblPr><w:tblGrid>'+widths.map(w=>'<w:gridCol w:w="'+w+'"/>').join('')+'</w:tblGrid>'
 function row(values,level,index){
  let j=0
  out+='<w:tr><w:trPr><w:cantSplit/>'+(level?'<w:tblHeader/>':'')+'</w:trPr>'
  for(const value of values){
   const span=level===1&&j>=base?2:1
   const w=widths[j]+(span===2?widths[j+1]:0)
   const merged=level&&j<base
   const bg=level?(level===1||merged?'163E54':'176B68'):(index%2?'EFF5F7':'FFFFFF')
   out+='<w:tc><w:tcPr><w:tcW w:w="'+w+'" w:type="dxa"/>'+(span===2?'<w:gridSpan w:val="2"/>':'')+(merged?'<w:vMerge w:val="'+(level===1?'restart':'continue')+'"/>':'')+'<w:shd w:fill="'+bg+'"/><w:vAlign w:val="center"/></w:tcPr>'
   out+=paragraph(value,widths.length>=18?(level===2?11:14):base===3?(level===2?13:15):17,!!level,level?'FFFFFF':'17384C',level||j<2?'center':'right')+'</w:tc>'
   j+=span
  }
  out+='</w:tr>'
 }
 row(labels,1)
 row(widths.map((_,j)=>j<base?'':(j-base)%2?'Persentase':'Jumlah'),2)
 rows.forEach((values,i)=>row(values,0,i))
 return out+'</w:tbl>'
}
function dailyDoc(name,days,area){
 const period=days.map(([day,report])=>({
  day,report,date:reportDate(day),
  assigned:report.a.filter(a=>a[1]===name&&a[0].startsWith(area)).sort((a,b)=>a[0].localeCompare(b[0]))
 })).filter(x=>x.assigned.length)
 if(!period.length)return null
 const range=period.length===1?period[0].date:period[0].date+' sampai '+period.at(-1).date
 const location=area?area+' - '+period[0].assigned[0][2]:'Kalimantan Timur'
 let body=paragraph('Lampiran 3. Laporan Matching Clerical (Harian)',25,true,'163E54','left',60)
 body+=paragraph(name+'   |   '+range+'   |   '+location,20,true,'176B68','left',130)
 for(const type of wordTypes){
  const rows=[],summary=[]
  for(const {day,report,date,assigned} of period){
   let tasks=0,finished=0
   const start=rows.length
   for(const [id] of assigned){
    const r=report[type][id]
    if(!r)continue
    const item=isEstimate(day)?r:{tasks:r[0],finished:clericalDone(r),target:r[2],counts:r.slice(3,10),seBase:r[11]?.se??(r[3]+r[4]+r[6])}
    tasks+=item.tasks
    finished+=item.finished
    rows.push([date,id,wordNum(item.target),...item.counts.flatMap((n,i)=>[wordNum(n),wordPct(n,i===3?item.seBase:item.target)])])
   }
   if(rows.length===start)rows.push([date,'Tidak dilaporkan',...Array(15).fill('–')])
   summary.push([date,wordNum(tasks),wordNum(finished),wordPct(finished,tasks),wordNum(tasks-finished),wordPct(tasks-finished,tasks)])
  }
  body+=paragraph('Matching Clerical '+type,22,true,'163E54','left',80,type!==wordTypes[0])
  const labels=['Tanggal','SubSLS','Target '+type+' Matching','Match','Mungkin Match','Hanya ada di PES','Hanya ada di SE',type==='Usaha'?'Belum Clerical':'Menunggu Review','Approved','Rejected']
  body+=wordTable([1010,1760,930,...Array(7).fill([690,920]).flat()],labels,3,rows)
  body+=paragraph('Penyelesaian clerical '+type.toLowerCase()+' per tanggal',18,true,'176B68','left',80).replace('<w:pPr>','<w:pPr><w:keepNext/><w:keepLines/>')
  body+=wordTable([1650,1650,1480,1700,1480,1700],['Tanggal','Target SubSLS','Selesai Clerical','Belum Selesai'],2,summary)
 }
 if(period.some(x=>isEstimate(x.day)))body+=paragraph('Catatan sumber: Angka 9-12-2026 diperkirakan dari 50% capaian 10-12-2026 dengan target yang sama.',17,false,'486373','left',40)
 return wordFile(body)
}
function wordFile(body,wide=false){
 const mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
 return workbookZip({
 '[Content_Types].xml':'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="'+mime+'.main+xml"/></Types>',
 '_rels/.rels':'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
 'word/document.xml':'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+body+'<w:sectPr><w:pgSz w:w="'+(wide?23811:16838)+'" w:h="'+(wide?16838:11906)+'" w:orient="landscape"/><w:pgMar w:top="700" w:right="840" w:bottom="700" w:left="840" w:header="320" w:footer="320" w:gutter="0"/></w:sectPr></w:body></w:document>'
 },mime)
}
let dailyScope
function openDaily(){
 const d=$('day').value,sim=isEstimate(d)
 const area=sim?'':$('area').value
 const search=sim?'':$('q').value.trim().toLowerCase()
 const report=sim?simulation.details:data
 const names=[...new Set(report.a.filter(a=>a[0].startsWith(area)&&a[1].toLowerCase().includes(search)).map(a=>a[1]))].sort()
 dailyScope={area,names}
 $('dailyScope').textContent=area?'Wilayah '+$('area').selectedOptions[0].text:'Semua kabupaten/kota'
 $('dailyWho').replaceChildren(...names.map(n=>new Option(n,n)))
 if(names.length>1)$('dailyWho').add(new Option('Semua operator ('+names.length+')',''),0)
 $('dailyWho').selectedIndex=0
 const days=Object.keys(vault.days)
 if(simulation?.details&&!days.includes(simDate))days.push(simDate)
 $('dailyWhen').replaceChildren(...days.sort().reverse().map(x=>new Option(reportDate(x)+(isEstimate(x)?' (Simulasi)':''),x)))
 $('dailyWhen').add(new Option('Semua tanggal','all'))
 $('dailyWhen').value='all'
 $('dailyMessage').textContent=names.length?'':'Tidak ada petugas yang sesuai dengan filter.'
 $('downloadDaily').disabled=!names.length
 $('dailyDialog').showModal()
}
$('openDaily').onclick=$('simDaily').onclick=openDaily
$('cancelDaily').onclick=()=>$('dailyDialog').close()
$('downloadDaily').onclick=async()=>{
 const {area,names}=dailyScope
 const who=$('dailyWho').value,when=$('dailyWhen').value
 const selected=who?[who]:names
 const dates=Array.from($('dailyWhen').options,x=>x.value).filter(d=>d!=='all'&&(when==='all'||d===when)).sort()
 $('downloadDaily').disabled=true
 try{
  const days=await Promise.all(dates.map(async d=>[d,isEstimate(d)?simulation.details:await readDay(d)]))
  const docs={},suffix=when==='all'?'Semua-tanggal':reportDate(when)
  for(const name of selected){
   const doc=dailyDoc(name,days,area)
   if(doc)docs['LK-'+name.replace(/[^a-zA-Z0-9.-]+/g,'-')+'-'+suffix+'.docx']=new Uint8Array(await doc.arrayBuffer())
  }
  const keys=Object.keys(docs)
  if(!keys.length)throw Error('Tidak ada penugasan untuk periode dan wilayah ini.')
  const a=document.createElement('a')
  a.download=keys.length===1?keys[0]:'LK-Matching-'+suffix+'.zip'
  const file=keys.length===1?new Blob([docs[keys[0]]],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}):workbookZip(docs,'application/zip')
  a.href=URL.createObjectURL(file);a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
  $('dailyMessage').textContent=keys.length+' laporan dibuat.'
 }catch(e){$('dailyMessage').textContent=e.message}
 finally{$('downloadDaily').disabled=false}
}

async function requestReports(endpoint,changes=[]){
 const response=await fetch('https://cmscncbbwzqxmcohlcfd.supabase.co/rest/v1/rpc/'+endpoint,{
  method:'POST',cache:'no-store',signal:AbortSignal.timeout(30000),
  headers:{apikey:'sb_publishable_OnSSUkto0zW0B8_YFkGtCQ__0K4XDFY','Content-Type':'application/json'},
  body:JSON.stringify({proof,changes})
 })
 if(!response.ok)throw Error('Gagal menyimpan atau membaca Supabase. Muat ulang data sebelum mencoba lagi.')
 return response.json()
}
