'use strict';
const $=id=>document.getElementById(id);
const load=(k,d)=>{try{return JSON.parse(localStorage[k])}catch{return d}};
const save=(k,v)=>{try{localStorage[k]=JSON.stringify(v)}catch{}};
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const clean=s=>String(s??'').replace(/\s+/g,' ').trim();
const key=s=>clean(s).toUpperCase().replace(/^KELAS /,'').replace(/[-_]/g,' ').replace(/\s+/g,' ');
let siswa=[],jadwal=[],gurus=[];
const nip=load('nip',{}),peta=load('peta',{});
const SET={sem:['Semester','Ganjil'],tp:['Tahun pelajaran','2026/2027'],tempat:['Tempat','Utue'],tgl:['Tanggal',''],sek:['Sekolah','SMKS BP SIRAJUL HUDA AL-AZIZIYAH'],wl:['Bobot LM %','34'],wu:['Bobot UTS %','33'],wa:['Bobot ASAS %','33']};
const cfg=load('cfg',{});
for(const[k,[t,d]]of Object.entries(SET)){cfg[k]??=d;$('set').insertAdjacentHTML('beforeend',`<label>${t}<br><input data-k="${k}" value="${esc(cfg[k])}"></label>`)}
$('set').oninput=e=>{cfg[e.target.dataset.k]=e.target.value;save('cfg',cfg)};

const rows=async f=>{const wb=XLSX.read(await f.arrayBuffer(),{type:'array'});return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:false,defval:''})};
const SYN={nama:['nama','nama siswa','nama peserta didik'],nisn:['nisn'],nis:['nipd','nis'],jk:['jk','l/p','jenis kelamin'],kelas:['rombel saat ini','rombel','kelas','nama rombel']};
const find=(r,a)=>r.findIndex(c=>a.includes(clean(c).toLowerCase()));

$('fPd').onchange=async e=>{
 const R=await rows(e.target.files[0]);
 let h=R.slice(0,20).findIndex(r=>find(r,SYN.nama)>=0); if(h<0)return alert('Baris judul dengan kolom Nama tidak ditemukan.');
 const col={};
 for(const[k,a]of Object.entries(SYN)){col[k]=find(R[h],a);if(col[k]<0)col[k]=find(R[h+1]||[],a);
  if(col[k]<0){const n=prompt(`Kolom "${k}" tidak terdeteksi. Ketik nomor kolom (A=1):\n`+R[h].map((c,i)=>i+1+'. '+c).join('\n'));col[k]=(+n||0)-1}}
 siswa=R.slice(h+1).map(r=>Object.fromEntries(Object.keys(SYN).map(k=>[k,clean(r[col[k]])]))).filter(s=>s.nama&&s.kelas&&s.nama.toLowerCase()!=='nama');
 siswa.sort((a,b)=>a.nama.localeCompare(b.nama,'id'));render()};

function xml(t){
 const d=new DOMParser().parseFromString(t,'text/xml'),all=n=>[...d.getElementsByTagName(n)];
 const names=n=>Object.fromEntries(all(n).map(x=>[x.getAttribute('id'),x.getAttribute('name')]));
 const G=names('teacher'),M=names('subject'),K=names('class'),ids=(x,a)=>(x.getAttribute(a)||'').split(',').filter(Boolean);
 gurus=Object.values(G).map(clean);
 return all('lesson').flatMap(l=>ids(l,'teacherids').flatMap(g=>ids(l,'classids').map(k=>({g:G[g],m:M[l.getAttribute('subjectid')],k:K[k],jp:+l.getAttribute('periodsperweek')||0}))))}

$('fJd').onchange=async e=>{
 const f=e.target.files[0];gurus=[];let a=[];
 try{
  if(/\.roz$/i.test(f.name)){const r=parseRoz(await f.arrayBuffer());gurus=r.Gu.map(x=>clean(x.name));
   a=r.L.flatMap(l=>l.g.flatMap(g=>[...new Set(l.gr.map(i=>r.G[i]))].map(k=>({g:r.Gu[g]?.name,m:r.M[l.m]?.name,k,jp:l.jp}))));
   if(!a.length)throw 0}
  else if(/\.xml$/i.test(f.name)){const b=await f.arrayBuffer(),head=new TextDecoder().decode(b.slice(0,100));a=xml(new TextDecoder(/1252/.test(head)?'windows-1252':'utf-8').decode(b))}
  else{let R;if(/\.json$/i.test(f.name)){const j=JSON.parse(await f.text());R=[Object.keys(j[0]),...j.map(Object.values)]}else R=await rows(f);
   const h=R.findIndex(r=>find(r,['guru','nama guru'])>=0),H=R[h];
   const c=[['guru','nama guru'],['mata pelajaran','mapel'],['kelas','rombel'],['jp','jumlah jp']].map(s=>find(H,s));
   if(c.slice(0,3).some(i=>i<0))throw 0;
   a=R.slice(h+1).map(r=>({g:r[c[0]],m:r[c[1]],k:r[c[2]],jp:+r[c[3]]||0}))}
 }catch{return alert('Jadwal tidak terbaca. Gunakan .roz, XML aSc, atau tabel berjudul Guru, Mata Pelajaran, Kelas, JP.')}
 const u={};
 for(const x of a){const g=clean(x.g),m=clean(x.m),k=clean(x.k);if(!g||!m||!k)continue;(u[g+'|'+m+'|'+k]??={g,m,k,jp:0}).jp+=x.jp}
 jadwal=Object.values(u);gurus=[...new Set([...gurus,...jadwal.map(x=>x.g)])].sort();render()};

const kelasDp=()=>[...new Set(siswa.map(s=>s.kelas))].sort();
const dpOf=k=>kelasDp().find(d=>key(d)===key(peta[k]||k));
const isi=k=>{const d=dpOf(k);return siswa.filter(s=>s.kelas===d)};

function render(){
 const dp=kelasDp(),kj=[...new Set(jadwal.map(x=>x.k))],nisn=siswa.map(s=>s.nisn).filter(Boolean);
 const t=[`Siswa: ${siswa.length}. ${dp.map(k=>k+' ('+siswa.filter(s=>s.kelas===k).length+')').join(', ')}`,
  `NIPD kosong: ${siswa.filter(s=>!s.nis).length}. NISN ganda: ${nisn.length-new Set(nisn).size}`,
  ...gurus.map(g=>{const a=jadwal.filter(x=>x.g===g),jp=a.reduce((n,x)=>n+x.jp,0);return `${g}: ${new Set(a.map(x=>x.m)).size} mapel, ${jp} JP${jp?'':' (0 JP / Tanpa Jadwal)'}`})];
 if(siswa.length&&jadwal.length){const used=kj.map(dpOf),x=dp.filter(d=>!used.includes(d));if(x.length)t.push('Kelas Dapodik tanpa jadwal: '+x.join(', '))}
 $('diag').textContent=t.join('\n');
 $('map').innerHTML=siswa.length?kj.filter(k=>peta[k]||!dpOf(k)).map(k=>`<label>Jadwal "${esc(k)}" =<select data-k="${esc(k)}"><option value="">pilih kelas</option>${dp.map(d=>`<option ${peta[k]===d?'selected':''}>${esc(d)}</option>`).join('')}</select></label>`).join(''):'';
 $('guru').innerHTML=gurus.map(g=>`<label>${esc(g)}<br><input data-g="${esc(g)}" value="${esc(nip[g]||'')}"></label>`).join('');
 list()}
$('map').onchange=e=>{peta[e.target.dataset.k]=e.target.value;save('peta',peta);render()};
$('guru').oninput=e=>{nip[e.target.dataset.g]=e.target.value;save('nip',nip)};
const picked=()=>jadwal.filter(x=>(x.g+x.m+x.k).toLowerCase().includes($('q').value.toLowerCase()));
function list(){$('list').innerHTML='<table><tr><th>Guru<th>Mapel<th>Kelas<th>JP<th>Siswa</tr>'+picked().map(x=>`<tr><td>${esc(x.g)}<td>${esc(x.m)}<td>${esc(x.k)}<td>${x.jp}<td>${isi(x.k).length}</tr>`).join('')+'</table>'}
$('q').oninput=list;

const COL=n=>(n>26?String.fromCharCode(64+Math.floor((n-1)/26)):'')+String.fromCharCode(65+(n-1)%26);
const thin={style:'thin'},BOX={top:thin,left:thin,bottom:thin,right:thin},MID={horizontal:'center',vertical:'middle',wrapText:true};
function sheetName(wb,n){n=n.replace(/[\\\/?*\[\]:]/g,' ').slice(0,31);let s=n,i=2;while(wb.worksheets.some(w=>w.name.toLowerCase()===s.toLowerCase()))s=n.slice(0,27)+' '+i++;return s}
function put(ws,a,v,style){const c=ws.getCell(a.split(':')[0]);if(a.includes(':'))ws.mergeCells(a);c.value=v;Object.assign(c,style)}
function base(wb,name,last,title){
 const ws=wb.addWorksheet(sheetName(wb,name),{pageSetup:{paperSize:14,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.3,top:.4,bottom:.4,header:0,footer:0}}});
 [title,cfg.sek].forEach((v,i)=>put(ws,`A${i+1}:${last}${i+1}`,v,{font:{bold:true,size:14},alignment:MID}));
 [['A','NO',5],['B','NISN',13],['C','NIS',10],['D','NAMA SISWA',32],['E','L/P',5]].forEach(([c,,w])=>ws.getColumn(c).width=w);return ws}
function head(ws,top,bottom){['NO','NISN','NIS','NAMA SISWA','L/P'].forEach((v,i)=>put(ws,`${COL(i+1)}${top}:${COL(i+1)}${bottom}`,v))}
function body(ws,S,cols,formulas){
 S.forEach((s,i)=>{const r=11+i;[i+1,s.nisn,s.nis||'-',s.nama,s.jk].forEach((v,j)=>ws.getCell(r,j+1).value=v);
  ws.getCell(r,1).numFmt='General';ws.getCell(r,2).numFmt=ws.getCell(r,3).numFmt='@';
  for(const[c,f,fmt]of formulas(r)){ws.getCell(c+r).value={formula:f};if(fmt)ws.getCell(c+r).numFmt=fmt}})}
function grid(ws,a,b,cols){for(let r=a;r<=b;r++)for(let c=1;c<=cols;c++){const x=ws.getCell(r,c);x.border=BOX;if(r<11){x.alignment=MID;x.font={bold:true}}}}
function sign(ws,r,col,g){[`${cfg.tempat}, ${cfg.tgl}`,'GURU MATA PELAJARAN','','','',g||'........................','NIP. '+(nip[g]||'')].forEach((v,i)=>ws.getCell(col+(r+i)).value=v)}

function hadir(wb,x,name){
 const ws=base(wb,name,'AD','DAFTAR HADIR AKADEMIK'),S=isi(x.k),end=10+S.length;
 ['MATA PELAJARAN : '+x.m,'KELAS : '+x.k,'NAMA GURU : '+x.g,`TAHUN PELAJARAN / SEMESTER : ${cfg.tp} / ${cfg.sem}`].forEach((v,i)=>ws.getCell('A'+(3+i)).value=v);
 head(ws,7,10);put(ws,'F7:Y7','TANGGAL MENGAJAR');put(ws,'F9:Y9','PERTEMUAN KE');
 for(let i=1;i<=20;i++){ws.getCell(10,5+i).value=i;ws.getColumn(5+i).width=4}
 put(ws,'Z7:Z10','HADIR');put(ws,'AA7:AC9','ABSENSI');['SAKIT','IZIN','ALPA'].forEach((v,i)=>ws.getCell(10,27+i).value=v);
 put(ws,'AD7:AD10','PERSENTASE KEHADIRAN');ws.getColumn('AD').width=14;
 body(ws,S,30,r=>[...['H','S','I','A'].map((h,i)=>[COL(26+i),`COUNTIF(F${r}:Y${r},"${h}")`]),['AD',`IF(COUNTA(F${r}:Y${r})=0,"",Z${r}/COUNTA(F${r}:Y${r}))`,'0%']]);
 grid(ws,7,end,30);
 ws.getCell('D'+(end+1)).value=`Jumlah siswa: L ${S.filter(s=>s.jk==='L').length}, P ${S.filter(s=>s.jk==='P').length}, Total ${S.length}`;
 sign(ws,end+3,'W',x.g)}

function nilai(wb,x,name){
 const ws=base(wb,name,'S','DAFTAR NILAI KOMPETENSI PESERTA DIDIK'),S=isi(x.k),end=10+S.length;
 ['NILAI : PENGETAHUAN','MATA PELAJARAN : '+x.m,'KELAS : '+x.k].forEach((v,i)=>ws.getCell('A'+(4+i)).value=v);
 ['SEMESTER : '+cfg.sem,'TAHUN PELAJARAN : '+cfg.tp,'NAMA GURU : '+x.g].forEach((v,i)=>ws.getCell('M'+(4+i)).value=v);
 head(ws,8,10);put(ws,'F8:P8','KOMPETENSI NILAI PENGETAHUAN (Skala 100)');put(ws,'F9:P9','ULANGAN HARIAN');
 for(let i=1;i<=10;i++){ws.getCell(10,5+i).value='LM '+i;ws.getColumn(5+i).width=6}
 ws.getCell('P10').value='NILAI AKHIR LM';['UTS','ASAS','AKHIR (NA)'].forEach((v,i)=>{const c=COL(17+i);put(ws,`${c}9:${c}10`,'NILAI '+v);ws.getColumn(c).width=10});ws.getColumn('P').width=10;
 const w=[cfg.wl,cfg.wu,cfg.wa].map(n=>(+n||0)/100);
 body(ws,S,19,r=>[['P',`IF(COUNT(F${r}:O${r})=0,"",AVERAGE(F${r}:O${r}))`,'0.0'],['S',`IF(COUNT(P${r},Q${r},R${r})=0,"",N(P${r})*${w[0]}+N(Q${r})*${w[1]}+N(R${r})*${w[2]})`,'0.0']]);
 [['NILAI RATA-RATA','AVERAGE'],['NILAI TERTINGGI','MAX'],['NILAI TERENDAH','MIN']].forEach(([t,f],i)=>{const r=end+1+i;put(ws,`A${r}:E${r}`,t);
  for(let c=6;c<=19;c++){const L=COL(c);ws.getCell(r,c).value={formula:`IF(COUNT(${L}11:${L}${end})=0,"",${f}(${L}11:${L}${end}))`};ws.getCell(r,c).numFmt='0.0'}});
 grid(ws,8,end+3,19);sign(ws,end+5,'O',x.g)}

const file=s=>s.replace(/[\\\/?*\[\]:<>|"]/g,' ').trim();
const buf=wb=>wb.xlsx.writeBuffer();
function down(data,name){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data]));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),9e3)}
async function book(items,fn,label){const wb=new ExcelJS.Workbook();items.forEach(x=>fn(wb,x,label(x)));return buf(wb)}

const isiCover=g=>{const a=jadwal.filter(x=>x.g===g),uniq=k=>[...new Set(a.map(x=>x[k]))].join(', ');
 return cover({'NAMA GURU':g,'MATA PELAJARAN':uniq('m'),'KELAS/SEMESTER':uniq('k')+' / '+cfg.sem,'TAHUN PELAJARAN':cfg.tp})};

$('go').onclick=async()=>{
 const mode=$('mode').value;
 if(!siswa.length||(mode!=='k'&&!jadwal.length))return alert('Unggah Dapodik dan jadwal dahulu.');
 const items=picked().filter(x=>isi(x.k).length),zip=new JSZip();
 if(mode!=='k'&&!items.length)return alert('Tidak ada kelas yang cocok. Periksa pemetaan kelas.');
 if((+cfg.wl||0)+(+cfg.wu||0)+(+cfg.wa||0)!==100)return alert('Jumlah bobot harus 100%.');
 $('go').disabled=true;
 try{
  if(mode==='k'){const K=kelasDp().map(k=>({k,g:'',m:''}));const lama={...peta};for(const k in peta)delete peta[k];
   zip.file('1. KEHADIRAN.xlsx',await book(K,hadir,x=>x.k));zip.file('2. PENGETAHUAN.xlsx',await book(K,nilai,x=>x.k));Object.assign(peta,lama)}
  else if(mode==='g'||mode==='c'){const U=[...new Set(items.map(x=>x.g+'|'+x.m))];let n=0;
   for(const u of U){$('st').textContent=`Memproses ${++n}/${U.length}`;const a=items.filter(x=>x.g+'|'+x.m===u),d=zip.folder(file(a[0].g)),m=file(a[0].m);
    if(!d.file(/^COVER/).length)d.file(`COVER - ${file(a[0].g)}.docx`,await isiCover(a[0].g));
    if(mode==='g'){d.file(`1. KEHADIRAN - ${m}.xlsx`,await book(a,hadir,x=>x.k));d.file(`2. PENGETAHUAN - ${m}.xlsx`,await book(a,nilai,x=>x.k))}
    await new Promise(r=>setTimeout(r))}}
  else{let n=0;for(const x of items){$('st').textContent=`Memproses ${++n}/${items.length}`;const wb=new ExcelJS.Workbook();hadir(wb,x,'KEHADIRAN');nilai(wb,x,'PENGETAHUAN');zip.file(file(`${n}. ${x.g} - ${x.m} - ${x.k}.xlsx`),await buf(wb));const c=file(`COVER - ${x.g}.docx`);if(!zip.file(c))zip.file(c,await isiCover(x.g))}}
  down(await zip.generateAsync({type:'uint8array',compression:'DEFLATE'}),'buku-absensi-nilai.zip');$('st').textContent='Selesai.'
 }catch(e){$('st').textContent='Gagal: '+e.message}
 $('go').disabled=false};
