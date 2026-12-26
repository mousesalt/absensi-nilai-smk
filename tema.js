'use strict';
// tema terang/gelap, pilihan yang sama dengan halaman Buku Absensi (localStorage.tema)
(()=>{
 const root=document.documentElement;
 const pakai=t=>{root.dataset.theme=t;try{localStorage.tema=t}catch{}};
 let t;try{t=localStorage.tema}catch{}
 pakai(t||(matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light'));
 document.getElementById('tema').onclick=()=>pakai(root.dataset.theme==='dark'?'light':'dark');
})();
