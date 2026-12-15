const $=id=>document.getElementById(id), types=['Usaha','Keluarga','Individu'], enc=new TextEncoder(), dec=new TextDecoder(), bytes=s=>Uint8Array.from(atob(s),x=>x.charCodeAt(0))
let key,vault,data,storeName,initialDays,isAdmin=false
async function readDay(d){
 const b=bytes(vault.days[d])
 const report=JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:b.slice(0,12)},key,b.slice(12))))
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
 vault=await (await fetch('reports.json?v=6')).json()
 initialDays={...vault.days}
 const access=admin?vault:vault.viewer
 const salt=bytes(access.salt), base=await crypto.subtle.importKey('raw',enc.encode($('pass').value),'PBKDF2',false,['deriveKey'])
 const wrapping=await crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:600000,hash:'SHA-256'},base,{name:'AES-GCM',length:256},false,['encrypt','decrypt'])
 const wrapped=bytes(access.wrapped)
 const raw=await crypto.subtle.decrypt({name:'AES-GCM',iv:wrapped.slice(0,12)},wrapping,wrapped.slice(12))
 key=await crypto.subtle.importKey('raw',raw,'AES-GCM',false,admin?['encrypt','decrypt']:['decrypt'])
 const geoBytes=bytes(vault.districts)
 districts=JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:geoBytes.slice(0,12)},key,geoBytes.slice(12))))
 storeName=vault.store
 const local=JSON.parse(localStorage.getItem(storeName)||'{}')
 for(const d in local)if(!vault.days[d]||local[d].time>(vault.times?.[d]||0))vault.days[d]=local[d].value
 vault.times={...vault.times}
 for(const d in local)vault.times[d]=Math.max(vault.times[d]||0,local[d].time)
 isAdmin=admin
 await refresh()
 for(const id of ['restore','backup','importPanel'])$(id).hidden=!admin
 $('role').textContent=admin?'Admin':'Viewer'
 $('panel').hidden=false;$('logout').hidden=false;$('login').hidden=true;$('login').reset()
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
 const history=[['Tanggal',...types.flatMap(t=>[t+' selesai',t+' target',t+' progres'])]]
 for(const d of days){
  const v=await readDay(d),counts=types.map(t=>sum(v,v.a,t))
  if(d==='2026-12-10'&&!vault.days['2026-12-09'])showEstimate(v)
  rows.push([d,...counts.map(ratio)])
  history.push([d,...counts.flatMap(([n,m])=>[n,m,m?n/m:null])])
 }
 bindExcel('historyTable',history,[3,6,9])
 table('historyTable',['Tanggal',...types],rows)
 await change()
}
async function change(){
 const date=$('day').value
 data=await readDay(date)
 const removed=JSON.parse(localStorage.getItem(storeName+'-last-deleted')||'null')
 $('undoDay').hidden=!isAdmin||!removed||!!vault.days[removed.date]
 if(removed)$('undoDay').textContent='Pulihkan laporan '+removed.date
 $('removeDay').hidden=!isAdmin||!!initialDays[date]||!vault.times[date]
 const areas=new Map(data.a.map(a=>[a[0].slice(0,4),a[2]]))
 $('area').replaceChildren(new Option('Semua kabupaten/kota',''),
  ...Array.from(areas.keys()).sort().map(code=>new Option(code+' - '+areas.get(code),code)))
 render()
}
$('day').onchange=change
function sum(v,list,t){
 let finished=0,tasks=0,target=0,completedUnits=0
 for(const [id] of list){
  const r=v[t][id]
  if(!r)continue
  const [taskTarget,clericalDone,units]=r
  finished+=clericalDone
  tasks+=taskTarget
  target+=units
  if(clericalDone===1)completedUnits+=units
 }
 return [finished,tasks,target,completedUnits]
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
}
function render(){
 const list=data.a.filter(a=>(!$('area').value||a[0].startsWith($('area').value))&&a[1].toLowerCase().includes($('q').value.toLowerCase()))
 trail=[];regionTable(list)
 const groups=Object.groupBy(list,a=>a[1]),stats=types.map(t=>sum(data,list,t))
 const total=stats.reduce((a,b)=>a.map((x,i)=>x+b[i]),[0,0,0,0])
 const fmt=x=>x.toLocaleString('id-ID')
 $('cards').innerHTML=[total,...stats].map(([n,m,target,done],i)=>{
  const title=types[i-1]||'Semua pekerjaan'
  return '<article class="'+(i?'':'hero')+'"><b>'+title+'</b>'+
   '<strong>'+pct([done,target])+'</strong><div class="units">'+fmt(done)+' / '+fmt(target)+'</div>'+
   '<div>Muatan selesai clerical</div><progress aria-label="Muatan selesai clerical '+title+'" value="'+done+'" max="'+(target||1)+'"></progress>'+
   '<div class="slsStat"><span>'+(i?'Sub SLS':'Tugas Sub SLS')+' selesai</span><b>'+pct([n,m])+'</b></div>'+
   '<div>'+fmt(n)+' / '+fmt(m)+'</div>'+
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
 const r=data[t][a[0]],s=!r?'Tidak dilaporkan':!r[0]?'Tanpa target':r[1]?'Selesai':'Belum selesai'
 if($('status').selectedIndex&&s!==$('status').value)continue
 rows.push([a[1],a[0],a[3]+' · '+a[4],a[5],s,a[6+types.indexOf(t)],...(r?r.slice(2,10):Array(8).fill('–')),r?.[10]||'–'])
 }
 $('note').textContent=rows.length+' Sub SLS · Progres Sub SLS pada kartu dan riwayat dihitung dari Selesai Clerical ÷ Target Subsls. Operator mengikuti alokasi.'
 table('detail',['Operator','Kode','Desa / SLS','Sampel','Status','Muatan','Target','Match','Mungkin','Hanya PES','Hanya SE',t==='Usaha'?'Belum clerical':'Menunggu review','Approved','Rejected','Operator laporan'],rows)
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
 if(col.length===1)r[col.charCodeAt(0)-65]=c.getAttribute('t')==='s'?strings[+c.textContent]:c.textContent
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
 if(!t||v[t]||h[18]!=='Selesai Clerical (Jumlah)'||!rows.length)throw Error('Periksa format atau duplikasi '+f.name)
 v[t]={}
 for(const r of rows){
 const id=r[1]?.match(/\[(\d{16})\]/)?.[1],a=[17,18,2,3,5,7,9,11,13,15].map(j=>Number(r[j]))
 if(!id||v[t][id]||a.some(n=>!Number.isSafeInteger(n)||n<0)||a[1]>a[0]||a[0]>1)throw Error('Periksa baris '+r[1])
 v[t][id]=[...a,r[0]]
 }
 }
 v.a??=data.a
 const ids=new Set(v.a.map(a=>a[0]))
 if(ids.size!==v.a.length||v.a.some(a=>!a[1]||!/^\d{16}$/.test(a[0])))throw Error('Periksa kode dan operator di alokasi.')
 for(const t of types){
 if(!v[t])throw Error('Laporan '+t+' belum dipilih.')
 if(Object.keys(v[t]).some(id=>!ids.has(id)))throw Error('Ada Sub SLS baru. Sertakan alokasi terbaru.')
 }
 if(vault.days[d]&&!confirm('Ganti laporan '+d+'?'))return
 const iv=crypto.getRandomValues(new Uint8Array(12)),b=new Uint8Array(await crypto.subtle.encrypt({name:'AES-GCM',iv},key,enc.encode(JSON.stringify(v))))
 let str='';for(const x of [...iv,...b])str+=String.fromCharCode(x)
 const value=btoa(str),time=Date.now(),local=JSON.parse(localStorage.getItem(storeName)||'{}')
 local[d]={value,time};localStorage.setItem(storeName,JSON.stringify(local))
 vault.days[d]=value;vault.times[d]=time;$('files').value='';$('q').value='';await refresh(d)
 alert('Laporan tersimpan. Unduh cadangan terbaru.')
 }catch(e){alert(e.message)}
}

$('restore').onclick=()=>isAdmin&&$('archive').click()
$('archive').onchange=async()=>{
 if(!isAdmin)return
 try{
 const imported=JSON.parse(await $('archive').files[0].text())
 const local=JSON.parse(localStorage.getItem(storeName)||'{}')
 const days=Object.keys(imported.days)
 if(!days.length)throw Error()
 for(const d of days){
 if(!/^\d{4}-\d{2}-\d{2}$/.test(d))throw Error()
 const b=bytes(imported.days[d])
 const record=JSON.parse(dec.decode(await crypto.subtle.decrypt({name:'AES-GCM',iv:b.slice(0,12)},key,b.slice(12))))
 if(!record.a||!types.every(t=>record[t]))throw Error()
 local[d]={value:imported.days[d],time:Date.now()}
 }
 if(!confirm('Pulihkan '+days.length+' tanggal? Laporan pada tanggal yang sama akan diganti.'))return
 localStorage.setItem(storeName,JSON.stringify(local))
 location.reload()
 }catch{alert('Cadangan tidak cocok atau penyimpanan penuh.')}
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
 for(const group of ['Total Muatan',...types]){
  header(top,group,3)
  for(const label of ['Match','Mungkin Match','Tidak Match'])header(bottom,label)
 }
 const isGeo=container==='geo'||container==='geoSls'
 const headRow=[title,isGeo?'Kode wilayah':'Sisa muatan']
 const percents=[]
 for(const type of ['Total Muatan',...types]){
  headRow.push(type+' - Target')
  for(const label of ['Match','Mungkin Match','Tidak Match']){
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
   return r?acc.map((n,i)=>n+r[[2,3,4,5][i]]):acc
  },[0,0,0,0]))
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
 $(container).replaceChildren(table);$(container).scrollTo(0,0)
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
 if(!isAdmin||initialDays[d]||!vault.times[d])return
 const local=JSON.parse(localStorage.getItem(storeName)||'{}')
 if(local[d]?.value!==vault.days[d])return alert('Data berubah. Masuk ulang untuk memperbarui riwayat.')
 if(!confirm('Hapus laporan '+d+' dari browser ini? Tanggal lainnya tetap tersimpan.'))return
 localStorage.setItem(storeName+'-last-deleted',JSON.stringify({date:d,...local[d]}))
 delete local[d]
 localStorage.setItem(storeName,JSON.stringify(local))
 delete vault.days[d]
 delete vault.times[d]
 $('q').value=''
 await refresh()
}

$('undoDay').onclick=async()=>{
 if(!isAdmin)return
 const removed=JSON.parse(localStorage.getItem(storeName+'-last-deleted')||'null')
 const local=JSON.parse(localStorage.getItem(storeName)||'{}')
 if(!removed||local[removed.date]||vault.days[removed.date])return
 const {date,value,time}=removed
 local[date]={value,time}
 localStorage.setItem(storeName,JSON.stringify(local))
 localStorage.removeItem(storeName+'-last-deleted')
 vault.days[date]=value
 vault.times[date]=time
 $('historyDialog').close()
 await refresh(date)
}

function showEstimate(report){
 const groups=Object.groupBy(report.a,a=>a[1])
 function result(name,list){
  const stats=types.map(t=>sum(report,list,t))
  const actual=stats.reduce((n,r)=>n+r[3],0)
  const target=stats.reduce((n,r)=>n+r[2],0)
  return [name,...stats.map(r=>r[3]/2),actual/2,actual,target,target?actual/2/target:null]
 }
 const rows=Object.keys(groups).sort().map(name=>result(name,groups[name]))
 rows.push(result('Total',report.a))
 const headers=['Operator',...types.map(t=>t+' estimasi 09/12/2026'),'Estimasi 09/12 (50%)','Aktual 10/12','Target','Progres estimasi']
 table('estimate',headers,rows.map(row=>row.map((x,i)=>i===7?pct([row[4],row[6]]):x.toLocaleString('id-ID'))))
 bindExcel('estimate',[headers,...rows],[7])
 $('estimatePanel').hidden=false
}
