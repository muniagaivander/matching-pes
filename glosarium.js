const glossary=(()=>{
 const terms=new Map()
 add('Out-mover','Usaha, keluarga, atau individu yang tercatat saat SE tetapi sudah pindah dari SLS/SubSLS tersebut saat kunjungan PES.')
 function add(labels,meaning,source='Pedoman Matching • Buku 5, bagian 3.7, hlm. 56–57'){
  const names=labels.split('|')
  const entry={title:names[0],meaning,source}
  for(const label of names)terms.set(label.toLowerCase(),entry)
 }
 const field='Pedoman Pemeriksa • Buku 3, Bab 4, hlm. 53–67'
 const excel='Kolom laporan Excel Matching Akhir'
 const card='Cara hitung dashboard Matching Akhir'
 const clerical='Pedoman Matching • Buku 5, Tabel 3.30 dan laporan Clerical'
 add('SE Salah Cakup|Sensus Salah Cakup','Petugas Sensus Ekonomi (SE) mencatat usaha, individu, atau keluarga yang seharusnya tidak masuk cakupan SE di SLS/SubSLS tersebut. Contohnya, unit itu seharusnya dicatat di wilayah lain.')
 add('PES Salah Cakup|PES SE Salah Cakup','Petugas PES mencatat usaha, individu, atau keluarga yang seharusnya tidak masuk cakupan PES di SLS/SubSLS tersebut. Yang diperiksa di sini adalah pencatatan oleh petugas PES.')
 add('SE Lewat Cacah|Lewat Cacah Sensus','Unit seharusnya dicacah oleh SE di SLS/SubSLS tersebut, tetapi petugas SE melewatkannya. Status ini ditetapkan setelah pemeriksaan cakupan.')
 add('Dicacah dengan benar pada Sensus','Unit termasuk cakupan SE di wilayah itu dan telah dicatat dengan benar oleh petugas SE. Petugas PES tidak mencatat unit tersebut.')
 add('Match|Matched','Catatan SE dan PES merujuk pada usaha, individu, atau keluarga yang sama.')
 add('Pendatang Baru (Pindahan/In-mover)','Unit pindah masuk ke wilayah ini. Unit tersebut tercatat di PES dan tidak tercatat di SE pada SLS/SubSLS yang sama. Pemeriksa mengecek keberadaannya pada kedua periode pencacahan.',field+' • '+excel)
 add('Usaha Baru Berdiri','Usaha yang baru beroperasi setelah periode pencacahan SE dan tercatat pada PES. Pemeriksa mengecek apakah usaha sudah beroperasi saat SE.',field+' • '+excel)
 add('Anggota Keluarga Baru','Individu yang tercatat sebagai anggota baru dalam hasil rekonsiliasi. Kolom Excel ini tidak merinci apakah penambahan terjadi karena kelahiran.',excel)
 add('Keluarga Baru Terbentuk','Keluarga yang baru terbentuk setelah periode pencacahan SE. Pemeriksa menelusuri apakah keluarga sudah ada saat SE dan apakah kepala keluarganya masih menjadi anggota keluarga lain waktu itu.',field+' • '+excel)
 add('Data Rekon Masuk|Rekon masuk','Jumlah kasus yang hasil rekonsiliasi lapangannya sudah masuk dalam laporan. Persentase pada rekap dihitung dari jumlah masuk dibagi target rekonsiliasi.',card)
 add('Data Rekon Belum Masuk|Belum masuk','Jumlah kasus yang hasil rekonsiliasi lapangannya belum masuk dalam laporan pada tanggal yang dipilih.',excel)
 add('Target rekonsiliasi','Jumlah kasus yang perlu direkonsiliasi, yaitu data rekon masuk ditambah data rekon belum masuk.',card)
 add('Mungkin Match|Mungkin','Catatan SE dan PES diduga merujuk pada unit yang sama. Petugas perlu memeriksanya lebih lanjut sebelum menentukan status akhir.',field)
 add('Hanya ada di PES|Hanya PES|Tidak Match','Unit tercatat di PES dan belum ditemukan pasangannya di SE. Pada rekap Clerical, Tidak Match menghitung kategori ini. Rekonsiliasi menentukan apakah unit terlewat, salah cakup, atau baru masuk.',clerical)
 add('Hanya ada di SE|Hanya SE','Unit tercatat di SE dan belum ditemukan pasangannya di PES. Rekonsiliasi memeriksa apakah unit dicacah dengan benar, salah cakup, atau sudah pindah.',clerical)
 add('Target Clerical|Target','Jumlah muatan PES yang menjadi dasar perhitungan matching untuk jenis pekerjaan tersebut.','Laporan Excel Clerical')
 add('Belum clerical|Belum clerical (M)','Muatan yang belum selesai diperiksa oleh operator. Pada format baru, jika kolom M bernilai nol, seluruh muatan bertarget pada SubSLS itu sudah selesai clerical.','Laporan Excel Clerical')
 add('Sudah clerical, belum disetujui|Sudah clerical, belum disetujui (O)|Menunggu review','Operator sudah menyelesaikan pemeriksaan, tetapi hasilnya masih menunggu persetujuan. Muatan kolom O termasuk dalam jumlah selesai clerical.','Laporan Excel Clerical')
 add('Approved','Hasil pemeriksaan yang sudah disetujui.','Laporan Excel Clerical')
 add('Rejected','Hasil pemeriksaan yang ditolak saat peninjauan.','Laporan Excel Clerical')
 add('Match Clerical','Unit SE dan PES yang dinyatakan cocok pada tahap pemeriksaan clerical. Jumlahnya terpisah dari hasil rekonsiliasi lapangan.',excel)
 add('Match RL','Unit SE dan PES yang dinyatakan cocok melalui rekonsiliasi lapangan (RL). Rekon masuk juga mencakup hasil lain selain Match RL.',excel)
 add('Jumlah Sampel','Jumlah kasus rekonsiliasi untuk Sub SLS ini, sama dengan jumlah rekon masuk dan belum masuk.',excel)
 add('Data PES (Approved)','Jumlah data PES yang telah disetujui untuk jenis pekerjaan dan Sub SLS ini.',excel)
 add('Data SE (Approved)','Jumlah data Sensus Ekonomi yang telah disetujui untuk jenis pekerjaan dan Sub SLS ini.',excel)
 for(const unit of ['Anggota Keluarga Baru','Keluarga Baru Terbentuk']){
  add('Pendatang Baru (Pindahan/In-mover) atau '+unit,'Laporan menggabungkan pendatang baru dan '+unit.toLowerCase()+' dalam satu angka. Jumlah masing-masing tidak tersedia secara terpisah.',excel)
 }
 const dialog=document.createElement('dialog')
 dialog.id='termDialog'
 dialog.setAttribute('aria-labelledby','termHeading')
 dialog.innerHTML='<div class="row"><h2 id="termHeading">Glosarium matching</h2><button type="button" class="download">Tutup</button></div><div id="termList"></div>'
 document.body.append(dialog)
 dialog.querySelector('button').onclick=()=>dialog.close()
 function open(item,final){
  const box=$('termList')
  box.replaceChildren()
  const entries=[...new Set(terms.values())].filter(e=>e.title==='Match'||(final?e.title!=='Target Clerical'&&!e.source.includes('Clerical')&&e.title!=='Mungkin Match':e.source.includes('Clerical')||e.title==='Mungkin Match'))
  $('termHeading').textContent='Glosarium '+(final?'Matching Akhir':'Clerical')
  for(const e of item?[item,...entries.filter(x=>x!==item)]:entries){
   const block=document.createElement('details'),title=document.createElement('summary'),p=document.createElement('p'),source=document.createElement('small')
   title.textContent=e.title
   p.textContent=e.meaning
   source.textContent=e.source
   block.open=e===item
   block.append(title,p,source);box.append(block)
  }
  dialog.showModal()
  box.scrollTop=0
 }
 return function(id){
  const container=$(id),heading=container.closest('section')?.querySelector('h2')
  if(!heading)return
  const final=!!container.closest('#akhir')
  if(!heading.parentNode.querySelector('.termIndex')){
   const index=document.createElement('button')
   index.className='termIndex'
   index.textContent='Glosarium'
   index.onclick=()=>open(null,final)
   heading.after(index)
  }
  for(const th of container.querySelectorAll('th')){
   const label=th.textContent,base=label.replace(/ %$/,'').toLowerCase()
   const e=terms.get(final&&base==='target'?'target rekonsiliasi':base)
   if(!e||th.querySelector('button'))continue
   const b=document.createElement('button')
   b.className='termLink'
   b.textContent=label
   b.setAttribute('aria-label','Penjelasan '+label)
   b.setAttribute('aria-haspopup','dialog')
   b.title=e.meaning
   b.onclick=()=>open(e,final)
   th.replaceChildren(b)
  }
 }
})()
