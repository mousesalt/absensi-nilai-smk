'use strict';
// Absen hadir siswa per semester: satu file, satu sheet per rombel, tata letak dari absen-tpl.js
async function absenSemester(Zip,tpl,kelas,cfg){
 const z=await Zip.loadAsync(tpl,{base64:true});
 const read=n=>z.file(n).async('string');
 // semua huruf di file Excel memakai Arial
 z.file('xl/styles.xml',(await read('xl/styles.xml')).replace(/<(name|rFont) val="[^"]*"/g,'<$1 val="Arial"').replace(/<scheme val="\w+"\/>/g,''));
 const sheet=await read('xl/worksheets/sheet1.xml'),draw=await read('xl/drawings/drawing2.xml'),drawRel=await read('xl/drawings/_rels/drawing2.xml.rels');
 const rel=await read('xl/worksheets/_rels/sheet1.xml.rels');
 ['xl/worksheets/sheet1.xml','xl/worksheets/_rels/sheet1.xml.rels','xl/drawings/drawing2.xml','xl/drawings/_rels/drawing2.xml.rels'].forEach(n=>z.remove(n));
 const x=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
 const rows=Object.fromEntries([...sheet.matchAll(/<row r="(\d+)"[^>]*?(?:\/>|>.*?<\/row>)/gs)].map(m=>[+m[1],m[0]]));
 const move=(row,n)=>row.replace(/<row r="\d+"/,`<row r="${n}"`).replace(/<c r="([A-Z]+)\d+"/g,`<c r="$1${n}"`);
 const set=(row,ref,v,num)=>row.replace(new RegExp(`<c r="${ref}"([^>]*?)(?:/>|>.*?</c>)`,'s'),(_,a)=>{
  a=a.replace(/ t="\w+"/,'');
  return num?`<c r="${ref}"${a}><v>${v}</v></c>`:`<c r="${ref}"${a} t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`});
 const sem=String(cfg.sem).toUpperCase(),tahun=String(cfg.tp).split('/')[sem==='GENAP'?1:0]||'';
 const FIRST=14,LAST=34,names=[],defs=[];
 kelas.forEach((k,i)=>{
  const n=i+1,S=k.siswa,delta=S.length-(LAST-FIRST+1),out=[];
  for(const r of Object.keys(rows).map(Number).sort((a,b)=>a-b)){
   if(r>=FIRST&&r<=LAST)continue;
   if(r>LAST&&!out.some(o=>o.student)){
    S.forEach((s,j)=>{const at=FIRST+j;let row=move(rows[j===S.length-1?LAST:FIRST],at);
     row=set(row,'A'+at,j+1,true);row=set(row,'B'+at,s.nisn);row=set(row,'C'+at,s.nis);row=set(row,'D'+at,s.nama.toUpperCase());row=set(row,'E'+at,s.jk);
     out.push({student:true,xml:row})})}
   let row=rows[r];
   if(r===7)row=set(row,'A7','TAHUN AJARAN : '+cfg.tp);
   if(r===8)row=set(row,'BA8',k.nama);
   if(r===9)row=set(row,'BA9',sem);
   if(r===39)row=set(row,'AO39',`${cfg.tempat},….......................... ${tahun}`);
   if(r===44&&k.wali)row=set(row,'AO44',k.wali);
   out.push({xml:r>LAST?move(row,r+delta):row})}
  const shift=ref=>ref.replace(/\d+/g,r=>+r>LAST?+r+delta:r);
  const xml=sheet.replace(/<sheetData>.*<\/sheetData>/s,()=>'<sheetData>'+out.map(o=>o.xml).join('')+'</sheetData>')
   .replace(/<mergeCell ref="([^"]+)"/g,(_,r)=>`<mergeCell ref="${shift(r)}"`)
   .replace(/<dimension ref="[^"]+"/,`<dimension ref="A1:BJ${44+delta}"`);
  z.file(`xl/worksheets/sheet${n}.xml`,xml);
  z.file(`xl/worksheets/_rels/sheet${n}.xml.rels`,rel.replace('drawing2.xml',`drawing${n}.xml`));
  z.file(`xl/drawings/drawing${n}.xml`,draw);z.file(`xl/drawings/_rels/drawing${n}.xml.rels`,drawRel);
  let nm=k.nama.replace(/[\\\/?*\[\]:']/g,' ').slice(0,28).trim()||'Kelas',u=nm,c=2;
  while(names.some(v=>v.toLowerCase()===u.toLowerCase()))u=nm+' '+c++;
  names.push(u);
  defs.push(`<definedName name="_xlnm.Print_Area" localSheetId="${i}">'${x(u)}'!$A$1:$BJ$${44+delta}</definedName>`)});
 const P='http://schemas.openxmlformats.org/package/2006/relationships',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 const M='application/vnd.openxmlformats-officedocument.',H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
 z.file('xl/workbook.xml',`${H}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets>${names.map((s,i)=>`<sheet name="${x(s)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets><definedNames>${defs.join('')}</definedNames></workbook>`);
 const link=(id,type,target)=>`<Relationship Id="rId${id}" Type="${R}/${type}" Target="${target}"/>`;
 z.file('xl/_rels/workbook.xml.rels',`${H}<Relationships xmlns="${P}">${names.map((_,i)=>link(i+1,'worksheet',`worksheets/sheet${i+1}.xml`)).join('')}${link(names.length+1,'styles','styles.xml')}${link(names.length+2,'theme','theme/theme1.xml')}</Relationships>`);
 const over=(p,t)=>`<Override PartName="/${p}" ContentType="${M}${t}+xml"/>`;
 z.file('[Content_Types].xml',`${H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/>${over('xl/workbook.xml','spreadsheetml.sheet.main')}${over('xl/styles.xml','spreadsheetml.styles')}${over('xl/theme/theme1.xml','theme')}${names.map((_,i)=>over(`xl/worksheets/sheet${i+1}.xml`,'spreadsheetml.worksheet')+over(`xl/drawings/drawing${i+1}.xml`,'drawing')).join('')}</Types>`);
 return z.generateAsync({type:'uint8array',compression:'DEFLATE'})}

// urut per jurusan lalu tingkat: X DKV, XI DKV, XII DKV, X DPB, ...
function urutRombel(a){const p=s=>{const[t,...j]=s.trim().split(/\s+/);return[j.join(' '),{X:1,XI:2,XII:3}[t.toUpperCase()]||9]};
 return[...a].sort((x,y)=>p(x)[0].localeCompare(p(y)[0],'id')||p(x)[1]-p(y)[1])}
