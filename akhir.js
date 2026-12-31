function startMatching(){
 const section=(id,name,extra='',recap=true)=>`<section><div class=row><h2>${name}</h2>${extra}<button id="export-${id}" data-title="Akhir-${name}" class=download>Unduh Excel</button></div>${id==='fGeo'?'<div class=row id=fTrail></div>':''}<div class="scroll ${recap?'recap':''}" id="${id}"></div></section>`
 $('akhir').innerHTML=`
 <nav aria-label="Tabel matching akhir"><button data-final="areas" aria-current="page">Wilayah</button><button data-final="ops">Operator</button><button data-final="details">Sub SLS</button></nav>
 <div class=row><h1>Matching Akhir</h1><select id=finalDay aria-label="Tanggal matching akhir"></select><button id=finalReload>Muat ulang data</button><button id=finalHistory>Riwayat</button></div>
 <section id=finalImport hidden><details><summary>＋ Impor laporan Matching Akhir</summary>
 <p>Pilih tiga Excel sekaligus. Jenis dan tanggal dibaca dari laporan. Operator mengikuti alokasi Clerical terakhir sampai tanggal laporan.</p>
 <div class=row><input type=file multiple accept=".xlsx" id=finalFiles><button id=finalSave>Simpan laporan</button></div></details></section>
 <p role=status id=finalMessage></p>
 <div id=finalBody hidden>
 <div class="row filters"><select id=finalArea aria-label="Kabupaten atau kota"></select><input id=finalSearch placeholder="Cari operator"></div>
 <div id=finalCards class=row></div><p id=finalInfo></p>
 <div id=areas>
 <section id=rekonChart aria-labelledby=chartTitle>
 <div class=row><h2 id=chartTitle tabindex="-1"></h2></div>
 <div class=row id=chartTrail></div>
 <div class=barLegend><span>Rekon masuk</span><span>Belum masuk</span><span id=chartHint></span></div>
 <div id=regionBars></div>
 </section>
 ${section('fGeo','Hasil matching per wilayah')}${section('fFlat','Hasil matching per Sub SLS','<span id=fCount></span>')}</div>
 <div id=ops hidden>${section('fOps','Progres rekonsiliasi per operator','<button id=openFinalWord>Generate Laporan 3 Harian</button>')}</div>
 <div id=details hidden>
 <section id=statusChart aria-labelledby=statusHeading>
 <div class=row><h2 id=statusHeading>Hasil rekonsiliasi per kabupaten/kota</h2>
 <select id=fKind aria-label="Jenis pekerjaan"><option>Usaha</option><option>Keluarga</option><option>Individu</option></select>
 <select id=fStatus aria-label="Status rekonsiliasi"><option>Semua status</option><option>Belum selesai</option><option>Selesai</option><option>Tanpa target</option></select></div>
 <p id=statusScale aria-live=polite></p><div id=statusGroups></div></section>
 <p>Persentase kategori di tabel mengikuti Excel sumber. Dasar perhitungan tiap kategori dapat berbeda.</p>
 ${section('fDetail','Rincian Sub SLS','',false)}</div>
 </div>
 <dialog id=finalWord aria-labelledby=finalWordTitle>
 <h2 id=finalWordTitle>Lampiran 4 · Laporan Matching Akhir per 3 Hari</h2>
 <p id=finalScope></p>
 <div class=row><label>Operator <select id=finalWho></select></label><label>Periode <select id=finalWhen></select></label></div>
 <p id=finalDates></p><p>Satu Word per operator berisi tabel Usaha, Individu, dan Keluarga. Pilih semua operator untuk mengunduh ZIP.</p>
 <div class=row><button id=downloadFinalWord>Unduh laporan</button><button id=closeFinalWord>Tutup</button></div><p id=finalWordStatus role=status></p></dialog>
 <dialog id=fHistory>${section('fHist','Riwayat Matching Akhir','<button id=fClose>Tutup</button>',false)}</dialog>
 <footer>6400matching@bps.go.id · <span id=fCloud></span></footer>`
 const pages=()=>{
  const clerical=location.hash==='#clerical'
  $('panel').hidden=!clerical
  $('akhir').hidden=clerical
  for(const a of $('pages').children){
   if(a.hash===(clerical?'#clerical':'#akhir'))a.setAttribute('aria-current','page')
   else a.removeAttribute('aria-current')
  }
 }
 $('pages').hidden=false
 window.onhashchange=pages
 pages()
 const tabs=document.querySelectorAll('[data-final]')
 for(const b of tabs)b.onclick=()=>{
  for(const item of tabs){
   $(item.dataset.final).hidden=item!==b
   if(item===b)item.setAttribute('aria-current','page')
   else item.removeAttribute('aria-current')
  }
 }
 $('finalImport').hidden=!isAdmin
 $('finalHistory').onclick=()=>$('fHistory').showModal()
 $('fClose').onclick=()=>$('fHistory').close()
 const categories=['Usaha Baru Berdiri','Keluarga Baru Terbentuk','Anggota Keluarga Baru']
 const fields=t=>['Data Rekon Masuk','Data Rekon Belum Masuk','Match','Lewat Cacah Sensus','Pendatang Baru (Pindahan/In-mover)',categories[types.indexOf(t)],'PES Salah Cakup','Dicacah dengan benar pada Sensus','Sensus Salah Cakup']
 const bases=['Jumlah Sampel','Data PES (Approved)','Data SE (Approved)']
 const combined=t=>fields(t).slice(4,6).join(' atau ')
 function columns(v,t){
  const names=fields(t)
  if(v.layout?.[t]?.merged)names.splice(4,2,combined(t))
  if(v.layout?.[t]?.splitMatch)names.splice(2,1,"Match Clerical","Match RL")
  if(v.layout?.[t]?.outMover)names.push('Out-mover')
  return names
 }
 let snapshots=[],report,path=[],loading=false
 const fmt=n=>n.toLocaleString('id-ID')
 const date=()=>$('finalDay').value
 const file=(id,rows,perc=[],suffix='')=>{
  if(id!=='fHist'&&report.estimated){
   rows=rows.map((r,i)=>[...r,i?'Estimasi 25-12-2026 dari 22 dan 28 Desember':'Sumber'])
   suffix+='-Estimasi'
  }
  bindExcel(id,rows,perc,suffix,id==='fHist'?'':date())
 }
 const estimateDay='2026-12-25'
 const estimateNote='Estimasi 25-12-2026 berdasarkan rata-rata 22 dan 28 Desember per Sub SLS. Data PES dan SE approved mengikuti 28 Desember.'
 function midpoint(records){
  if(records.some(r=>r.day===estimateDay))return null
  const [a,b]=['2026-12-22','2026-12-28'].map(d=>records.find(r=>r.day===d)?.v)
  if(!a||!b||a.estimated||b.estimated)return null
  const v={...b,day:estimateDay,estimated:true}
  const pair=(n,d)=>[n,d?Math.round(10000*n/d)/100:0]
  // Alternate rounding of half cases so the overall total stays at the midpoint.
  let carry=0
  for(const t of types){
   const ids=Object.keys(b[t]).sort()
   if(!b.layout?.[t]?.modern||ids.length!==Object.keys(a[t]).length)return null
   v[t]={}
   let cursor=0
   for(const id of ids){
    const x=a[t][id],y=b[t][id],base=y.at(-1)
    if(!x||x[0]+x[2]!==base[0]||y[0]+y[2]!==base[0])return null
    const old=columns(a,t).slice(2).map((_,i)=>x[4+2*i])
    if(b.layout[t].merged&&!a.layout?.[t]?.merged)old.splice(2,2,old[2]+old[3])
    if(old.length!==columns(b,t).length-2)return null
    const sum=x[0]+y[0]+carry,done=Math.floor(sum/2)
    carry=sum%2
    const raw=old.map((n,i)=>(n+y[4+i*2])/2)
    const counts=raw.map(Math.floor)
    const total=raw.reduce((s,n)=>s+n,0)
    let extras=(total===((x[0]+y[0])/2)?done:Math.round(total))-counts.reduce((s,n)=>s+n,0)
    for(let j=0;j<counts.length&&extras>0;j++){
     const i=(cursor+j)%counts.length
     if(raw[i]!==counts[i]){counts[i]++;extras--}
    }
    cursor=(cursor+1)%counts.length
    v[t][id]=[...pair(done,base[0]),...pair(base[0]-done,base[0]),
     ...counts.flatMap((n,i)=>pair(n,base[i<counts.length-2?1:2])),y.at(-2),base]
   }
  }
  return {day:v.day,v}
 }
 const add=(a,b)=>a.map((n,i)=>n+b[i])
 const separate=v=>!!v.layout?.Usaha?.splitMatch
 function stats(v,list){
  const groups=types.map(t=>list.reduce((acc,[id])=>{
   const r=v[t][id]
   if(!r)return acc
   const [done,,left,,match]=r
   return add(acc,[done,left,match,Number(done>0&&!left),Number(done+left>0),separate(v)?r[6]:0,separate(v)&&v.layout[t].modern?r.at(-1)[1]:0])
  },[0,0,0,0,0,0,0]))
  return [groups.reduce(add),...groups]
 }
 async function upload(){
  const files=Array.from($('finalFiles').files)
  if(files.length!==3)throw Error('Pilih satu laporan Usaha, Keluarga dan Individu.')
  const v={stage:'akhir',layout:{}},ids=new Set()
  for(const f of files){
   const [title,h,...rows]=await excel(f)
   const stamp=title?.[0].match(/matching akhir per (\d\d)-(\d\d)-(\d{4})/i)
   const t=types.find((type,i)=>h?.includes(categories[i]+' (Jumlah)')||h?.includes(combined(type)+' (Jumlah)'))
   const sub=h?.indexOf('Sub SLS'),operator=h?.indexOf('Operator')
   if(!stamp||!t||!rows.length||sub<0||operator<0)throw Error('Periksa format Matching Akhir di '+f.name)
   if(v[t])throw Error('Ada dua laporan '+t+'.')
   const day=stamp[3]+'-'+stamp[2]+'-'+stamp[1]
   if(v.day&&day!==v.day)throw Error('Tanggal ketiga laporan harus sama.')
   v.day=day
   const extra=bases.map(x=>h.indexOf(x)),modern=extra.some(i=>i>=0)
   const merged=h.includes(combined(t)+' (Jumlah)')
   if(modern&&extra.includes(-1)||merged&&h.includes(fields(t)[4]+' (Jumlah)'))throw Error('Periksa kolom sampel dan kategori di '+f.name)
   const splitMatch=h.includes('Match Clerical (Jumlah)')
   if(splitMatch!==h.includes('Match RL (Jumlah)')||splitMatch&&h.includes('Match (Jumlah)'))throw Error('Periksa kolom Match di '+f.name)
   if(Object.values(v.layout).some(x=>x.splitMatch!==splitMatch))throw Error('Ketiga laporan harus menggunakan format Match yang sama.')
   const outMover=h.includes('Out-mover (Jumlah)')
   if(outMover!==h.includes('Out-mover (Presentase)'))throw Error('Kolom Out-mover tidak lengkap di '+f.name)
   v.layout[t]={modern,merged,splitMatch,outMover}
   const cols=columns(v,t).flatMap(label=>['Jumlah','Presentase'].map(unit=>h.indexOf(label+' ('+unit+')')))
   if(cols.includes(-1))throw Error('Kolom tidak lengkap di '+f.name)
   v[t]={}
   for(const row of rows){
    const id=row[sub]?.match(/\[(\d{16})\]/)?.[1]
    const nums=cols.map(j=>row[j]?.trim()?Number(row[j]):NaN)
    if(!id||v[t][id]||nums.some((n,i)=>!Number.isFinite(n)||n<0||(!(i%2)&&!Number.isSafeInteger(n))))throw Error('Periksa baris '+row[sub]+' di '+f.name)
    ids.add(id)
    v[t][id]=[...nums,row[operator]]
    if(modern){
     const values=extra.map(j=>row[j]?.trim()?Number(row[j]):NaN)
     if(values.some(n=>!Number.isSafeInteger(n)||n<0)||values[0]!==nums[0]+nums[2])throw Error('Periksa jumlah sampel dan approved di '+row[sub])
     v[t][id].push(values)
    }
   }
  }
  v.roster=Object.keys(vault.days).filter(d=>d<=v.day).sort().at(-1)
  if(!v.roster)throw Error('Belum ada alokasi Clerical untuk periode ini.')
  v.a=(await readDay(v.roster)).a.filter(([id])=>ids.has(id))
  if(v.a.length!==ids.size)throw Error('Ada Sub SLS di luar alokasi Clerical.')
  const old=snapshots.find(r=>r.day===v.day&&!r.v.estimated)
  if(old&&!confirm('Ganti laporan Matching Akhir '+v.day+' untuk semua pengguna?'))return
  const iv=crypto.getRandomValues(new Uint8Array(12))
  const cipher=new Uint8Array(await crypto.subtle.encrypt({name:'AES-GCM',iv},key,enc.encode(JSON.stringify(v))))
  let str=''
  for(const x of [...iv,...cipher])str+=String.fromCharCode(x)
  return {day:v.day,kind:'actual',rev:old?.rev||0,payload:btoa(str)}
 }
 async function load(save=false){
  if(loading||save&&!isAdmin)return
  loading=true
  $('finalSave').disabled=$('finalReload').disabled=true
  $('finalMessage').textContent=save?'Memeriksa laporan…':'Memuat Matching Akhir…'
  try{
   const entry=save?await upload():null
   if(save&&!entry){$('finalMessage').textContent='';return}
   const next=await requestReports('matching_pes_akhir_sync',entry?[entry]:[])
   const active=next.filter(r=>!r.archived).sort((a,b)=>b.day.localeCompare(a.day))
   const data=await Promise.all(active.map(r=>unpack(r.payload)))
   if(data.some((v,i)=>v.stage!=='akhir'||v.day!==active[i].day))throw Error('Format laporan tidak sesuai.')
   snapshots=active.map((r,i)=>({...r,v:data[i]}))
   const estimate=midpoint(snapshots)
   if(estimate)snapshots.push(estimate)
   snapshots.sort((a,b)=>b.day.localeCompare(a.day))
   $('finalDay').replaceChildren(...snapshots.map(r=>new Option(r.day+(r.v.estimated?' (Estimasi)':''),r.day)))
   if(entry)$('finalDay').value=entry.day
   $('finalBody').hidden=$('finalHistory').disabled=!active.length
   $('finalMessage').textContent=active.length?'':'Belum ada laporan Matching Akhir.'
   $('fCloud').textContent='Supabase · '+active.length+' tanggal laporan'
   if(active.length)selectDay()
   if(entry){
    $('finalFiles').value=''
    $('finalMessage').textContent='Laporan '+entry.day+' tersimpan di Supabase.'
   }
  }catch(e){$('finalMessage').textContent=e.message}
  finally{loading=false;$('finalSave').disabled=$('finalReload').disabled=false}
 }
 function selectDay(){
  report=snapshots.find(r=>r.day===date()).v
  const codes=new Map(report.a.map(a=>[a[0].slice(0,4),a[2]]))
  $('finalArea').replaceChildren(new Option('Semua kabupaten/kota',''),...Array.from(codes.keys()).sort().map(c=>new Option(c+' - '+codes.get(c),c)))
  const hist=snapshots.map(({day,v})=>[day+(v.estimated?' (Estimasi)':''),...stats(v,v.a).map(([n,m])=>ratio([n,n+m]))])
  const heads=['Tanggal','Total Muatan',...types]
  table('fHist',heads,hist)
  file('fHist',[heads,...hist])
  renderFinal()
 }
 function recap(id,label,groups,list,describe){
  const el=document.createElement('table'),head=el.createTHead(),top=head.insertRow(),bottom=head.insertRow(),body=el.createTBody()
  function th(row,text){
   const cell=document.createElement('th');cell.textContent=text;row.append(cell);return cell
  }
  th(top,label).rowSpan=2
  const titles=[label,'Kode'],perc=[]
  const metrics=['Target','Rekon masuk','Belum masuk',...(separate(report)?['Match Clerical','Match RL']:['Match'])]
  el.classList.toggle('splitMatch',separate(report))
  for(const group of ['Total Muatan',...types]){
   th(top,group).colSpan=metrics.length
   for(const field of metrics){
    th(bottom,field);titles.push(group+' - '+field)
    if(field==='Rekon masuk'){perc.push(titles.length);titles.push(group+' - Progres %')}
   }
  }
  const rows=[titles]
  for(const code of [...Object.keys(groups).sort(),null]){
   const subset=code===null?list:groups[code]
   const tr=body.insertRow(),first=tr.insertCell()
   const name=code===null?'Total':describe(first,code,subset[0])
   if(code===null)first.textContent=name
   const line=[name,id==='fOps'?'':code||'']
   for(const [n,m,k,,,rl] of stats(report,subset)){
    const matches=separate(report)?[k,rl]:[k]
    line.push(n+m,n,n+m?n/(n+m):null,m,...matches)
    for(const [i,value] of [n+m,n,m,...matches].entries()){
     const cell=tr.insertCell()
     cell.textContent=fmt(value)
     if(i===1)hint(cell,pct([n,n+m]))
    }
   }
   rows.push(line)
  }
  $(id).replaceChildren(el)
  glossary(id)
  file(id,rows,perc,label)
 }
 function hint(cell,text){
  const small=document.createElement('small');small.textContent=text;cell.append(small)
 }
 function wilayah(list){
  const levels=['Kabupaten/kota','Kecamatan','Desa/kelurahan','Sub SLS']
  const level=path.length,subset=list.filter(a=>a[0].startsWith(path.at(-1)?.code||''))
  const name=(a,i)=>[a[2],a[9]||districts[a[0].slice(0,7)]||a[0].slice(0,7),a[3],a[4]][i]
  const groups=Object.groupBy(subset,a=>a[0].slice(0,[4,7,10,16][level]))
  function go(next,focus){
   path=next
   wilayah(list)
   if(focus){
    $('chartTitle').focus({preventScroll:true})
    $('rekonChart').scrollIntoView({block:'start'})
   }
  }
  for(const id of ['fTrail','chartTrail']){
   $(id).replaceChildren()
   ;['Semua wilayah',...path.map(p=>p.title)].forEach((label,i)=>{
    const b=document.createElement('button');b.textContent=label;b.disabled=i===level
    b.onclick=()=>go(path.slice(0,i),id==='chartTrail')
    $(id).append(b)
   })
  }
  $('chartTitle').textContent='Progres rekonsiliasi per '+levels[level].toLowerCase()
  $('chartHint').textContent=level<3?'Pilih batang untuk melihat '+levels[level+1].toLowerCase()+'.':''
  const bars=$('regionBars')
  bars.replaceChildren()
  if(!subset.length)bars.textContent='Tidak ada wilayah yang sesuai dengan filter.'
  for(const code of Object.keys(groups).sort()){
   const rows=groups[code],title=name(rows[0],level)
   const [total,...parts]=stats(report,rows)
   const row=document.createElement(level<3?'button':'div')
   row.className='rekonBar'
   row.innerHTML='<span class=barName></span><span class=barSet></span>'
   row.firstChild.textContent=title
   const labels=[...types,'Total']
   for(const [i,[done,left]] of [...parts,total].entries()){
    const target=done+left,line=document.createElement('span')
    line.className='barLine'
    line.innerHTML='<span></span><span class=barTrack aria-hidden=true><span></span></span><strong></strong><span class=barLeft></span><span class=barCount></span>'
    line.firstChild.textContent=labels[i]
    line.querySelector('.barTrack span').style.width=(target?100*done/target:0)+'%'
    line.querySelector('strong').textContent=pct([done,target])
    const remaining=line.querySelector('.barLeft')
    remaining.textContent=left?'(−'+fmt(left)+')':'(0)'
    remaining.classList.toggle('complete',left===0)
    remaining.setAttribute('aria-label','Sisa '+fmt(left))
    line.lastChild.textContent=target?fmt(done)+' / '+fmt(target):'Tanpa target'
    line.title=code+' · '+labels[i]+' · '+fmt(left)+' belum masuk'
    row.lastChild.append(line)
   }
   if(level<3)row.onclick=()=>go([...path,{code,title}],true)
   bars.append(row)
  }
  recap('fGeo',levels[level],groups,subset,(cell,code,a)=>{
   const title=name(a,level)
   if(level<3){
    const b=document.createElement('button');b.textContent=title+' ›'
    b.onclick=()=>go([...path,{code,title}],false)
    cell.append(b)
   }else cell.textContent=title
   hint(cell,code);return title
  })
  $('fCount').textContent=subset.length+' Sub SLS'
  recap('fFlat','Sub SLS',Object.groupBy(subset,a=>a[0]),subset,(cell,code,a)=>{
   cell.textContent=a[4];hint(cell,code);hint(cell,[2,1,0].map(i=>name(a,i)).join(' / '))
   return a[4]
  })
 }
 function statusChart(type,groups){
  const container=$('statusGroups'),labels=columns(report,type).slice(2)
  container.replaceChildren()
  const max=Math.max(0,...Object.values(groups).flatMap(g=>g.counts))
  $('statusScale').textContent=Object.keys(groups).length
   ?type+' · Jumlah per kategori'+(max?' · Skala semua wilayah 0–'+fmt(max):' · Semua kategori bernilai nol')
   :'Tidak ada Sub SLS yang sesuai dengan filter.'
  for(const code of Object.keys(groups).sort()){
   const {name,counts,size}=groups[code]
   const card=document.createElement('article')
   card.innerHTML='<h3><span></span><small></small></h3>'
   card.querySelector('span').textContent=code+' · '+name
   card.querySelector('small').textContent=size+' Sub SLS'
   counts.forEach((n,i)=>{
    const line=document.createElement('div')
    line.className='statusLine'
    line.dataset.category=labels[i].includes('Salah Cakup')?'error':labels[i]==='Lewat Cacah Sensus'?'miss':labels[i].startsWith('Pendatang Baru')||labels[i]===categories[types.indexOf(type)]?'new':'ok'
    line.innerHTML='<span></span><div aria-hidden="true"><i></i></div><b></b>'
    line.firstChild.textContent=labels[i]
    line.querySelector('i').style.width=n?'max(1px, '+100*n/max+'%)':'0'
    line.lastChild.textContent=fmt(n)
    card.append(line)
   })
   container.append(card)
  }
 }
 function renderFinal(){
  if(!report)return
  const list=report.a.filter(a=>a[0].startsWith($('finalArea').value)&&a[1].toLowerCase().includes($('finalSearch').value.trim().toLowerCase()))
  const groups=Object.groupBy(list,a=>a[1])
  $('finalCards').innerHTML=stats(report,list).map(([n,m,k,s,t,rl,approved],i)=>`
   <article class="${i?'':'hero'}"><b>${types[i-1]||'Semua pekerjaan'}</b><strong>${pct([n,n+m])}</strong>
   <div class=units>${fmt(n)} / ${fmt(n+m)}</div><div>Data rekon masuk</div>
   <progress value="${n}" max="${n+m||1}"></progress>
   <div class=slsStat>Belum masuk <b>${fmt(m)}</b></div><div class=slsStat>${separate(report)?'Match Clerical':'Match'} <b>${fmt(k)}${separate(report)?' ('+wordPct(k,approved)+')':''}</b></div>
   ${separate(report)?`<div class=slsStat>Match RL <b>${fmt(rl)} (${wordPct(rl,approved)})</b></div>`:''}
   <div class=slsStat>${i?'Sub SLS':'Tugas Sub SLS'} selesai <b>${s} / ${t}</b></div></article>`).join('')
  $('finalInfo').textContent=Object.keys(groups).length+' operator · '+list.length+' Sub SLS · Alokasi Clerical '+report.roster+'. Target = rekon masuk + belum masuk. Sub SLS tanpa target tidak dihitung dalam progres.'
  if(separate(report))$('finalInfo').textContent+=' Persentase Match Clerical dan Match RL dihitung dari Data PES (Approved).'
  if(report.estimated)$('finalInfo').textContent=estimateNote+' '+$('finalInfo').textContent
  path=[];wilayah(list)
  recap('fOps','Operator',groups,list,(cell,code)=>cell.textContent=code)
  const t=$('fKind').value,rows=[],byArea={}
  const names=columns(report,t),baseFields=report.layout?.[t]?.modern?bases:[]
  const offset=names.length*2
  for(const a of list){
   const r=report[t][a[0]]
   if(!r)continue
   const status=r[2]?'Belum selesai':r[0]?'Selesai':'Tanpa target'
   if($('fStatus').selectedIndex&&status!==$('fStatus').value)continue
   const group=byArea[a[0].slice(0,4)]??={name:a[2],size:0,counts:Array(names.length-2).fill(0)}
   group.size++
   for(let i=0;i<group.counts.length;i++)group.counts[i]+=r[4+2*i]
   rows.push([a[1],a[0],a[3]+' · '+a[4],status,...(r[offset+1]||[]),...r.slice(0,offset).map((x,i)=>i%2?x/100:x),r[offset]])
  }
  statusChart(t,byArea)
  const titles=['Operator','Kode Sub SLS','Desa / SLS','Status',...baseFields,...names.flatMap(x=>[x,x+' %']),'Operator laporan']
  const per=names.map((_,i)=>5+baseFields.length+i*2)
  table('fDetail',titles,rows.map(r=>r.map((x,i)=>per.includes(i)?(100*x).toLocaleString('id-ID',{maximumFractionDigits:2})+'%':x)))
  file('fDetail',[titles,...rows],per,t)
 }
 const schedule=[19,22,25,28,31].map(n=>'2026-12-'+n)
 function selectedDays(){
  const when=$('finalWhen').value
  return snapshots.filter(r=>schedule.includes(r.day)&&(!when||when===r.day)).sort((a,b)=>a.day.localeCompare(b.day))
 }
 function inScope(a){
  return a[0].startsWith($('finalArea').value)&&a[1].toLowerCase().includes($('finalSearch').value.trim().toLowerCase())
 }
 function updateOperators(){
  const who=$('finalWho'),old=who.value
  const names=[...new Set(selectedDays().flatMap(({v})=>v.a.filter(inScope).map(a=>a[1])))].sort()
  who.replaceChildren(new Option('Semua operator ('+names.length+')',''),...names.map(n=>new Option(n,n)))
  if(names.includes(old))who.value=old
  $('downloadFinalWord').disabled=!names.length
  $('finalWordStatus').textContent=names.length?'':'Tidak ada data untuk periode dan filter ini.'
 }
 $('openFinalWord').onclick=()=>{
  const dates=schedule.map(d=>{
   const exists=snapshots.some(r=>r.day===d)
   const option=new Option(reportDate(d)+(exists?snapshots.find(r=>r.day===d).v.estimated?' (Estimasi)':'':' (belum tersedia)'),d)
   option.disabled=!exists
   return option
  })
  $('finalWhen').replaceChildren(new Option('Semua tanggal tersedia',''),...dates)
  $('finalScope').textContent=$('finalArea').selectedOptions[0].text+' · Mengikuti filter operator'
  $('finalDates').textContent='Jadwal 19, 22, 25, 28, dan 31 Desember 2026. Tersedia pada '+(selectedDays().map(r=>reportDate(r.day)).join(', ')||'–')+'.'
  if(selectedDays().some(r=>r.v.estimated))$('finalDates').textContent+=' '+estimateNote
  updateOperators()
  $('finalWord').showModal()
 }
 $('finalWhen').onchange=updateOperators
 $('closeFinalWord').onclick=()=>$('finalWord').close()
 function finalDocument(name,days){
  const period=days.map(({day,v})=>({v,date:reportDate(day),assigned:v.a.filter(a=>inScope(a)&&a[1]===name).sort((a,b)=>a[0].localeCompare(b[0]))})).filter(x=>x.assigned.length)
  let body=paragraph('Lampiran 4. Laporan Matching Akhir per 3 Hari',25,true,'163E54','left',60)
  const wide=period.some(({v})=>types.some(t=>v.layout?.[t]?.modern))
  body+=paragraph(name+'   |   '+period.map(x=>x.date).join(', ')+'   |   '+$('finalArea').selectedOptions[0].text,19,true,'176B68','left',110)
  for(const type of wordTypes){
   const rows=[]
   const baseFields=period.some(({v})=>v.layout?.[type]?.modern)?bases:[]
   const labels=fields(type)
   const joined=period.some(({v})=>v.layout?.[type]?.merged)
   const split=period.some(({v})=>!v.layout?.[type]?.merged)
   if(joined)labels.splice(split?6:4,split?0:2,combined(type))
   if(period.some(({v})=>separate(v))){
    const mixed=period.some(({v})=>!separate(v))
    labels.splice(mixed?3:2,mixed?0:1,'Match Clerical','Match RL')
   }
   if(period.some(({v})=>v.layout?.[type]?.outMover))labels.push('Out-mover')
   const widths=[1050,1760,...baseFields.map(()=>850),...labels.flatMap(()=>labels.length>12?[510,775]:[535,835])]
   for(const {v,date,assigned} of period){
    const source=columns(v,type)
    for(const [id] of assigned){
     const r=v[type][id]
     if(!r)continue
     const values=labels.flatMap(label=>{
      const j=source.indexOf(label)*2
      return j<0?['–','–']:[wordNum(r[j]),r[j+1].toLocaleString('id-ID',{minimumFractionDigits:2,maximumFractionDigits:2})+'%']
     })
     rows.push([date,id,...baseFields.map((_,i)=>r[source.length*2+1]?wordNum(r[source.length*2+1][i]):"–"),...values])
    }
   }
   body+=paragraph(type,22,true,'163E54','left',80,type!==wordTypes[0])
   if(period.some(x=>x.v.estimated))body+=paragraph(estimateNote,16,true,'81500F','left',80)
   if(joined)body+=paragraph('Kolom gabungan mengikuti laporan sumber. Tanda – berarti rincian tidak tersedia pada tanggal tersebut.',16,false,'486373','left',80)
   else if(type==='Individu')body+=paragraph('Excel mencatat Anggota Keluarga Baru tanpa merinci jumlah individu yang baru lahir.',16,false,'486373','left',80)
   if(!rows.length)rows.push(['–','Tanpa data',...Array(widths.length-2).fill('–')])
   body+=wordTable(widths,['Tanggal','SubSLS',...baseFields,...labels],2+baseFields.length,rows)
  }
  return wordFile(body,wide)
 }
 $('downloadFinalWord').onclick=async()=>{
  const days=selectedDays(),who=$('finalWho').value
  const names=who?[who]:Array.from($('finalWho').options,o=>o.value).filter(Boolean)
  const suffix=days.map(r=>r.day.slice(-2)).join('-')+'-Des-2026'+(days.some(r=>r.v.estimated)?'-Estimasi-25':'')
  const files={}
  $('downloadFinalWord').disabled=true
  try{
   for(const name of names){
    const file=finalDocument(name,days)
    const title='Lampiran-4-'+name.replace(/[^a-zA-Z0-9.-]+/g,'-')+'-'+suffix+'.docx'
    files[title]=new Uint8Array(await file.arrayBuffer())
   }
   const keys=Object.keys(files)
   const blob=keys.length===1?new Blob([files[keys[0]]],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}):workbookZip(files,'application/zip')
   const a=document.createElement('a')
   a.download=keys.length===1?keys[0]:'Lampiran-4-Matching-Akhir-'+suffix+'.zip'
   a.href=URL.createObjectURL(blob);a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
   $('finalWordStatus').textContent=keys.length+' laporan dibuat.'
  }catch(e){$('finalWordStatus').textContent=e.message}
  finally{$('downloadFinalWord').disabled=false}
 }
 $('finalDay').onchange=selectDay
 $('finalReload').onclick=()=>load()
 $('finalSave').onclick=()=>load(true)
 for(const id of ['finalArea','finalSearch','fKind','fStatus'])$(id).oninput=renderFinal
 load()
}
