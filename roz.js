function parseRoz(buf){
 const b=new Uint8Array(buf),v=new DataView(buf),txt=new TextDecoder('windows-1252');
 const u=o=>o+4<=b.length?v.getUint32(o,true):1e9,all=s=>txt.decode(b);
 const T=all();if(T.slice(5,10)!=='ASCTT')throw Error('Bukan berkas roz aSc');
 const PAT='\x02\0\0\0\x02\0\0\0\x02\0\x01\0',P=[];for(let i=T.indexOf(PAT);i>=0;i=T.indexOf(PAT,i+1))P.push(i);
 const str=o=>[T.slice(o+1,o+1+b[o]),o+1+b[o]];
 const K=[],G={};let first=1e9,last=0;
 for(let i=T.indexOf('CLASSTT');i>=0;i=T.indexOf('CLASSTT',i+1)){
  if(T.startsWith('CLASSTT_END',i)){last=i;continue}
  first=Math.min(first,i);let[name,o]=str(i+7);o=str(o)[1];o+=5;const n=u(o);if(n>200)continue;
  for(let j=0;j<n;j++)G[u(o+4+4*j)]=name;K.push(name)}
 const M=[],Gu=[];
 for(const x of P){if(x>=first)break;const o=x+27;if((b[o]!==0&&b[o]!==2)||!b[o+1])continue;
  const[name,e]=str(o+1),short=str(e)[0];if(!/^[\x20-\xff]+$/.test(name))continue;
  if(/^Grade |Seluruh|^Grup|Perempuan|CLASSTT/.test(name))continue;(/,\s*(S\.|M\.|A\.)/.test(name)?Gu:M).push({name,short,x})}
 const L=[];
 for(const x of P){if(x<last)continue;
  let o=x+54;const arr=()=>{const n=u(o);if(n>40)throw 0;const a=[];for(let j=0;j<n;j++)a.push(u(o+4+4*j));o+=4+4*n;return a};
  try{const jp=u(x+41)+1;if(jp>60)continue;arr();const m=u(o);o+=4;const gr=arr(),g=arr();if(!g.length||!gr.length||m>500)continue;L.push({jp,m,g,gr})}catch{}}
 return{M,Gu,K,G,L}}
if(typeof module!=='undefined')module.exports=parseRoz;
