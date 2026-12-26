'use strict';
const $=id=>document.getElementById(id);
const clean=s=>String(s??'').replace(/\s+/g,' ').trim();
const KOLOM={nama:'nama',nisn:'nisn',nis:'nipd',jk:'jk',kelas:'rombel saat ini'};
let kelas=[];
const now=new Date(),th=now.getFullYear(),bl=now.getMonth()+1,awal=bl>=7?th:th-1;
$('tp').value=awal+'/'+(awal+1);
$('sem').value=bl>=7&&bl<12?'Ganjil':'Genap';

function baca(buf){
  const wb=XLSX.read(buf,{type:'array'});
  const R=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:false,defval:''});
  const low=r=>r.map(c=>clean(c).toLowerCase());
  const h=R.findIndex(r=>low(r).includes('nama')&&low(r).includes('rombel saat ini'));
  if(h<0)throw new Error('Ini bukan berkas ekspor daftar peserta didik Dapodik.');
  const H=low(R[h]),hilang=Object.values(KOLOM).filter(n=>!H.includes(n));
  if(hilang.length)throw new Error('Kolom tidak ditemukan: '+hilang.join(', '));
  const S=R.slice(h+1).map(r=>Object.fromEntries(Object.entries(KOLOM).map(([k,n])=>[k,clean(r[H.indexOf(n)])])))
   .filter(s=>s.nama&&s.kelas).sort((a,b)=>a.nama.localeCompare(b.nama,'id'));
  if(!S.length)throw new Error('Tidak ada data siswa.');
  return S}

$('file').onchange=async e=>{
 kelas=[];$('go').disabled=true;$('info').textContent='Membaca berkas...';
 try{
  const S=baca(await e.target.files[0].arrayBuffer());
  pakai(S);
  status('Data upload tersimpan di perangkat ini.');
 }catch(x){$('info').textContent=x.message}};

const status=t=>$('status').textContent=t;
function pakai(S){
 kelas=urutRombel([...new Set(S.map(s=>s.kelas))]).map(k=>({nama:k,siswa:S.filter(s=>s.kelas===k)}));
 try{localStorage.siswa=JSON.stringify(S)}catch{}
 tabel(S.length);$('go').disabled=false}

let wali={};
try{wali=JSON.parse(localStorage.wali)||{}}catch{}

function tabel(total){
 const t=document.createElement('table');
 const baris=(isi,tag='td')=>{const tr=t.insertRow();isi.forEach(v=>{const c=document.createElement(tag);c.append(v);tr.append(c)})};
 baris(['Rombel','Siswa','Wali kelas (opsional)',''],'th');
 kelas.forEach(k=>{
  const inp=document.createElement('input');inp.value=wali[k.nama]||'';inp.placeholder='Wali kelas (opsional)';inp.setAttribute('aria-label','Wali kelas '+k.nama);
  inp.oninput=()=>{wali[k.nama]=inp.value;try{localStorage.wali=JSON.stringify(wali)}catch{}};
  const b=document.createElement('button');b.textContent='Unduh';b.onclick=()=>unduh([k],k.nama,b);
  baris([k.nama,k.siswa.length,inp,b])});
 baris(['Total',total,'','']);
 $('info').replaceChildren(t)}

async function unduh(daftar,label,tombol){
 const cfg={sem:$('sem').value,tp:clean($('tp').value),tempat:clean($('tempat').value)};
 if(!/^\d{4}\/\d{4}$/.test(cfg.tp))return alert('Tahun ajaran ditulis seperti 2026/2027.');
 tombol.disabled=true;
 try{
  const data=await absenSemester(JSZip,ABSEN_TPL,daftar.map(k=>({...k,wali:clean(wali[k.nama])})),cfg);
  const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data]));
  a.download=['ABSEN',label,cfg.tp.replace('/','-'),cfg.sem.toUpperCase()].join('_').replace(/[\\\/:*?"<>|\s]+/g,'_')+'.xlsx';a.click();
  setTimeout(()=>URL.revokeObjectURL(a.href),9000);
 }catch(x){alert('Gagal membuat file: '+x.message)}
 tombol.disabled=false}
$('go').onclick=()=>unduh(kelas,'SEMUA_ROMBEL',$('go'));

try{const S=JSON.parse(localStorage.siswa);if(S.length)pakai(S)}catch{}
