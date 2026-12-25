'use strict';
(()=>{
 const root=document.documentElement;
 const pakai=t=>{root.dataset.theme=t;try{localStorage.tema=t}catch{}};
 let t;try{t=localStorage.tema}catch{}
 pakai(t||(matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light'));
 document.getElementById('tema').onclick=()=>pakai(root.dataset.theme==='dark'?'light':'dark');
 document.getElementById('tabs').onclick=e=>{const id=e.target.dataset.t;if(!id)return;
  document.querySelectorAll('nav button,section').forEach(x=>x.classList.toggle('on',x.id===id||x.dataset.t===id))};
 for(const z of document.querySelectorAll('.drop')){const input=z.querySelector('input');
  input.addEventListener('change',()=>z.classList.toggle('ok',input.files.length>0));
  z.ondragover=e=>{e.preventDefault();z.classList.add('over')};
  z.ondragleave=()=>z.classList.remove('over');
  z.ondrop=e=>{e.preventDefault();z.classList.remove('over');input.files=e.dataTransfer.files;input.dispatchEvent(new Event('change'))}}
})();
