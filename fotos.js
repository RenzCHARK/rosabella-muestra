/* Fotos que sube el negocio desde su panel. Se achican en el equipo y se guardan en el navegador (IndexedDB).
   En la versión final van a un servidor, para que las vean todos los clientes. */
window.Fotos=(()=>{
const M=new Map();let db=null;
const abre=n=>new Promise(r=>{try{const q=indexedDB.open('fotos-'+n,1);q.onupgradeneeded=()=>q.result.createObjectStore('f');q.onsuccess=()=>r(q.result);q.onerror=q.onblocked=()=>r(null)}catch{r(null)}});
const op=(modo,f)=>new Promise((r,x)=>{if(!db)return x(new Error('sin guardar'));try{const t=db.transaction('f',modo),q=f(t.objectStore('f'));t.oncomplete=()=>r(q.result);t.onerror=t.onabort=()=>x(t.error)}catch(e){x(e)}});
async function inicia(n){db=await abre(n);try{const[k,v]=[await op('readonly',s=>s.getAllKeys()),await op('readonly',s=>s.getAll())];k.forEach((x,i)=>M.set(x,v[i]))}catch{}}
async function achica(a,lado){
  if(!/^image\//.test(a.type)&&!/\.(jpe?g|png|webp|heic|heif|gif|avif|bmp)$/i.test(a.name))throw new Error('Ese archivo no es una foto.');
  if(a.size>30e6)throw new Error('La foto pesa más de 30 MB. Prueba con otra.');
  const u=URL.createObjectURL(a);
  try{const im=new Image();im.src=u;
    try{await im.decode()}catch{throw new Error(/hei[cf]/i.test(a.type+a.name)?'Este navegador no abre fotos HEIC de iPhone. Súbela desde Safari o pásala a JPG.':'No se pudo leer la foto. Prueba con JPG o PNG.')}
    const e=Math.min(1,lado/Math.max(im.naturalWidth,im.naturalHeight)),c=document.createElement('canvas');
    c.width=Math.max(1,Math.round(im.naturalWidth*e));c.height=Math.max(1,Math.round(im.naturalHeight*e));
    const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.imageSmoothingQuality='high';x.drawImage(im,0,0,c.width,c.height);
    return c.toDataURL('image/jpeg',.84)}finally{URL.revokeObjectURL(u)}}
/* guarda la foto; devuelve true si quedó guardada, false si solo vive hasta cerrar la página */
async function pon(k,a,lado=900){const d=await achica(a,lado);M.set(k,d);try{await op('readwrite',s=>s.put(d,k));return true}catch{return false}}
async function quita(k){M.delete(k);try{await op('readwrite',s=>s.delete(k))}catch{}}
const url=k=>M.get(k)||'',claves=p=>[...M.keys()].filter(k=>String(k).startsWith(p)).sort();
/* arrastrar y soltar en computadora: sobre cualquier elemento con data-fk */
function soltar(raiz,alSoltar){let en=null;const marca=x=>{if(en!==x){en?.classList.remove('encima');en=x;en?.classList.add('encima')}};
  raiz.addEventListener('dragover',v=>{const x=v.target.closest?.('[data-fk]');if(![...v.dataTransfer.types].includes('Files'))return;v.preventDefault();marca(x||null);v.dataTransfer.dropEffect=x?'copy':'none'});
  raiz.addEventListener('dragleave',v=>{if(!v.relatedTarget)marca(null)});
  raiz.addEventListener('drop',v=>{if(!v.dataTransfer.files.length)return;v.preventDefault();const x=v.target.closest?.('[data-fk]');marca(null);if(x)alSoltar(x.dataset.fk,[...v.dataTransfer.files])})}
return{inicia,pon,quita,url,claves,soltar}})();
