'use strict';
async function cover(data){
 const zip=await JSZip.loadAsync(COVER_TPL,{base64:true});
 const esc=s=>String(s).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
 const xml=(await zip.file('word/document.xml').async('string')).replace(/<w:p[ >][\s\S]*?<\/w:p>/g,p=>{
  const re=/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g,label=[...p.matchAll(re)].map(m=>m[1]).join('');
  const k=Object.keys(data).find(k=>label.startsWith(k));if(!k)return p;
  // teks panjang: kecilkan huruf keempat isian agar tetap satu halaman
  if(Object.values(data).some(v=>v.length>45))p=p.replace(/<w:sz(Cs)? w:val="\d+"\/>/g,'<w:sz$1 w:val="24"/>');
  let colon=false,done=false;
  return p.replace(re,(all,t)=>{if(!colon){colon=t.includes(':');return all}const v=done?'':' '+esc(data[k]);done=true;return `<w:t xml:space="preserve">${v}</w:t>`})});
 zip.file('word/document.xml',xml);
 return zip.generateAsync({type:'uint8array',compression:'DEFLATE'})}
