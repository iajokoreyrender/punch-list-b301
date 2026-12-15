/* ============================================================
   Punch list · GUINDI Arquitectos
   App independiente. Datos en el propio teléfono (localStorage).
   Sin servidor, sin cuentas. Exporta Excel y PDF.
   ============================================================ */
(function(){
'use strict';

/* ---------- constantes ---------- */
const KEY='guindi.punchlist.v1', PKEY='guindi.punchlist.proj';
const EST=['PENDIENTE','EN PROCESO','TERMINADO','COTIZACION','COMPRA','DEFINICION','VALIDAR PPTO'];
const ESTCOL={PENDIENTE:['#fef3c7','#92400e'],'EN PROCESO':['#dbeafe','#1d4ed8'],TERMINADO:['#dcfce7','#15803d'],COTIZACION:['#ede9fe','#6d28d9'],COMPRA:['#ccfbf1','#0f766e'],DEFINICION:['#e2e8f0','#475569'],'VALIDAR PPTO':['#cffafe','#0e7490']};
/* Los siete estados en el orden en que salen en el Excel de José: es el orden de la lista
   que abre el botón de estado de cada detalle. VALIDAR PPTO ya existía en el Excel y en el
   PDF; se agrega a la lista de la app para que un detalle no pueda quedar en un estado que
   la app no cuenta ni filtra. */
const ESTMENU=['DEFINICION','COTIZACION','VALIDAR PPTO','COMPRA','PENDIENTE','EN PROCESO','TERMINADO'];
const MES3=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const MESL3=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const AZUL=[31,58,95];
/* Áreas de Ventanas B-301 como plantilla opcional (solo nombres de áreas y su orden;
   no viaja ningún dato de obra). Se cargan con un botón, nunca solas. */
const TPL_AREAS=`RECÁMARA PRINCIPAL: Vestidor Rec. Ppal., Baño Rec. Ppal., Recámara Principal
RECÁMARA NIÑAS: Vestidor Rec. Niñas, Baño Rec. Niñas, Recámara Niñas
RECÁMARA NIÑOS: Vestidor Rec. Niños, Baño Rec. Niños, Recámara Niños
ENTRADA PRINCIPAL: Recibidor
COCINA: Cocina, Alacena
BAÑO DE VISITAS / TOILETTE: Toilette
FAMILY: Desayunador / Family
SALA: Sala
COMEDOR: Comedor
LUDOTECA: Ludoteca
CUARTO DE LAVADO / MÁQUINAS: Cuarto de Servicio
ZONA DE SERVICIO: Recámara de Servicio, Baño de Servicio`;

/* ---------- estado ---------- */
let S=null,curP=null,vista='contr',filt=null,fW=null,fC=null;
let peId=null,pmId=null,logoData=null,estAbierto=null;
let ultA={};

const $=id=>document.getElementById(id);
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const p2=n=>String(n).padStart(2,'0');
const rgb=h=>[parseInt(h.slice(1,3),16),parseInt(h.slice(3,5),16),parseInt(h.slice(5,7),16)];
const hoy=new Date();

function toast(t){const el=$('toast');el.textContent=t;el.classList.remove('act');el.classList.add('on');clearTimeout(el._t);el._t=setTimeout(()=>{el.classList.remove('on');el.innerHTML=''},2400)}
function fCorta(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?((+m[3])+' '+MES3[(+m[2])-1]):s}
function fLarga(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?((+m[3])+' de '+MESL3[(+m[2])-1]+' del '+m[1]):s}
function fNum(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?(p2(+m[3])+'/'+p2(+m[2])+'/'+m[1]):s}
function diasDesde(s){if(!s)return null;const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);if(!m)return null;
 const d=new Date(+m[1],+m[2]-1,+m[3]);const h=new Date(hoy.getFullYear(),hoy.getMonth(),hoy.getDate());
 return Math.round((h-d)/86400000)}
function fechaHoyISO(){return hoy.getFullYear()+'-'+p2(hoy.getMonth()+1)+'-'+p2(hoy.getDate())}
/* La fecha con la que se cierra un detalle se toma al momento de picar el botón, no cuando
   se abrió la app: el teléfono puede traer la app abierta desde ayer. */
function hoyISO(){const d=new Date();return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate())}
function loadScript(src){return new Promise((ok,no)=>{
 if(document.querySelector('script[data-src="'+src+'"]'))return ok();
 const s=document.createElement('script');s.src=src;s.dataset.src=src;
 s.onload=()=>ok();s.onerror=()=>no(new Error('No se pudo cargar '+src));
 document.head.appendChild(s)})}
function logoURL(){if(logoData)return Promise.resolve(logoData);
 return fetch('logo.png').then(r=>r.blob()).then(b=>new Promise(ok=>{
  const fr=new FileReader();fr.onload=()=>{logoData=fr.result;ok(logoData)};fr.readAsDataURL(b)}))}

/* ---------- áreas ---------- */
function parseAreas(t){const out=[];(t||'').split(/\n/).forEach(raw=>{
 const l=raw.trim().replace(/\s+/g,' ');if(!l)return;
 const m=l.match(/^([^:]+):(.*)$/);
 if(m){const g=m[1].trim(),rest=m[2].trim();
  if(!rest){out.push({g:g,a:g});return}
  rest.split(/[,;]+/).forEach(a=>{a=a.trim();if(a)out.push({g:g,a:a})});
 }else out.push({g:'',a:l});
});
 const seen={};return out.filter(x=>{const k=(x.g+'|'+x.a).toUpperCase();if(seen[k])return false;seen[k]=1;return true})}
function areasText(ar){const out=[];let g=null,cur=[];
 const flush=()=>{if(g===null)return;out.push(g?g+': '+cur.join(', '):cur.join(', '))};
 ar.forEach(x=>{const gg=x.g||'';if(gg!==g){flush();g=gg;cur=[]}cur.push(x.a)});
 flush();return out.join('\n')}
function mismoNombre(g,a){return (g||'').trim().toUpperCase()===(a||'').trim().toUpperCase()}
function aLab(x){return x.a}
function gTxt(i){return mismoNombre(i.g,i.area)?i.area:((i.g||'')+' · '+i.area)}

/* ---------- área con la que abre un detalle nuevo ----------
   José recorre el departamento área por área y anota varios detalles seguidos en el
   mismo espacio. El área se queda en la última que usó en este proyecto, y él la puede
   cambiar en el editor cuando quiera. Se guarda en el teléfono, por proyecto. */
const AKEY='guindi.punchlist.area';
function loadUltA(){try{const d=JSON.parse(localStorage.getItem(AKEY)||'null');
 if(d&&typeof d==='object')ultA=d}catch(e){ultA={}}}
function recUltA(p,area){if(!p||!area)return;ultA[p.id]={g:area.g||'',a:area.a};
 try{localStorage.setItem(AKEY,JSON.stringify(ultA))}catch(e){}}
function idxUltA(p){const m=p?ultA[p.id]:null;if(!m)return 0;
 const k=p.areas.findIndex(a=>a.a===m.a&&(a.g||'')===(m.g||''));
 return k<0?0:k}

/* ---------- almacenamiento ---------- */
/* La app arranca vacía: no siembra proyectos, detalles ni contratistas. */
function vacio(){return{projects:[],items:[]}}
function load(){
 let d=null;try{d=JSON.parse(localStorage.getItem(KEY)||'null')}catch(e){}
 if(!d||typeof d!=='object')d=vacio();
 if(!Array.isArray(d.projects))d.projects=[];
 if(!Array.isArray(d.items))d.items=[];
 d.projects.forEach(p=>{if(!Array.isArray(p.areas))p.areas=[]});
 curP=localStorage.getItem(PKEY)||(d.projects[0]?d.projects[0].id:null);
 if(!d.projects.some(p=>p.id===curP))curP=d.projects.length?d.projects[0].id:null;
 return d}
function save(){try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){toast('No se pudo guardar: '+e.message)}}
function proj(){return S.projects.find(p=>p.id===curP)||S.projects[0]||null}
function its(){return S.items.filter(i=>i.proj===curP)}
function aord(p,i){const k=p.areas.findIndex(a=>a.a===i.area&&(a.g||'')===(i.g||''));return k<0?9999:k}
function estOrd(e){const k=EST.indexOf(e);return k<0?99:k}
function cKey(c){return (c||'SIN CONTRATISTA').trim().toUpperCase()}

/* ---------- render ---------- */
function setVista(v){estAbierto=null;vista=(v==='area')?'area':'contr';
 document.querySelectorAll('#tabs button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
 $('fContr').hidden=(v==='contr');
 render();window.scrollTo(0,0)}

function renderVacio(){
 $('selProj').innerHTML='<option value="">Sin proyecto</option>';
 $('counts').innerHTML='';
 document.querySelector('.frow').hidden=true;
 $('fWeek').innerHTML='<option value="">Todas las semanas</option>';$('fWeek').disabled=true;
 $('fContr').innerHTML='<option value="">Todos los contratistas</option>';$('fContr').disabled=true;
 $('bAdd').disabled=true;
 $('list').innerHTML='<div class="vacio">'+
  '<h2>Empieza con un proyecto</h2>'+
  '<p>La punch list guarda los detalles de una obra: quién los tiene, desde cuándo y en qué estatus. Primero crea el proyecto con sus áreas.</p>'+
  '<button class="btn pri" data-v="new">＋ Crear proyecto</button>'+
  '<button class="btn dark" data-v="tpl">Usar las áreas de Ventanas B-301</button>'+
  '</div>';
}
function render(){
 const p=proj();
 if(!p){renderVacio();return}
 document.querySelector('.frow').hidden=false;
 $('fWeek').disabled=false;$('fContr').disabled=false;$('bAdd').disabled=false;
 $('selProj').innerHTML=S.projects.map(x=>'<option value="'+x.id+'">'+esc(x.name)+'</option>').join('');
 $('selProj').value=p.id;
 const all=its(),cnt={};EST.forEach(e=>cnt[e]=0);
 all.forEach(i=>cnt[i.est]=(cnt[i.est]||0)+1);
 let h='<button class="chip'+(filt?'':' on')+'" data-f="">Todos <b>'+all.length+'</b></button>';
 EST.forEach(e=>{if(!cnt[e]&&filt!==e)return;const c=ESTCOL[e],fill=e==='COTIZACION'?'#ED7D31':c[0];
  h+='<button class="chip'+(filt===e?' on':'')+'" data-f="'+e+'" style="background:'+fill+';color:'+c[1]+'">'+e+' <b>'+cnt[e]+'</b></button>'});
 $('counts').innerHTML=h;
 const semanas=[...new Set(all.map(i=>i.sem))].sort((a,b)=>a-b);
 $('fWeek').innerHTML='<option value="">Todas las semanas</option>'+semanas.map(w=>'<option value="'+w+'">Semana '+w+'</option>').join('');
 $('fWeek').value=(fW==null?'':String(fW));
 const contrs=[...new Set(all.map(i=>cKey(i.contr)))].sort();
 $('fContr').innerHTML='<option value="">Todos los contratistas</option>'+contrs.map(c=>'<option value="'+esc(c)+'">'+esc(c)+'</option>').join('');
 $('fContr').value=fC||'';
 let items=all.filter(i=>(!filt||i.est===filt)&&(fW==null||i.sem===fW)&&(!fC||cKey(i.contr)===fC));
 const box=$('list');
 if(!items.length){
  box.innerHTML='<div class="empty">'+(all.length?'No hay detalles con ese filtro.':'Todavía no hay detalles en este proyecto.<br>Toca «＋ Detalle» para agregar el primero.')+'</div>';
  return;
 }
 let out='';
 if(vista==='contr'){
  const g={};
  items.forEach(i=>{const k=cKey(i.contr);(g[k]=g[k]||{name:(i.contr||'Sin contratista').trim(),items:[]}).items.push(i)});
  const grupos=Object.values(g).map(x=>{
   const abiertos=x.items.filter(i=>i.est!=='TERMINADO');
   const ini=abiertos.map(i=>i.ini).filter(Boolean).sort()[0]||x.items.map(i=>i.ini).filter(Boolean).sort()[0]||'';
   return{x:x,abiertos:abiertos.length,ini:ini}});
  grupos.sort((a,b)=>(b.abiertos-a.abiertos)||(b.x.items.length-a.x.items.length)||a.x.name.localeCompare(b.x.name,'es'));
  grupos.forEach(gr=>{
   const x=gr.x,c={};EST.forEach(e=>c[e]=0);x.items.forEach(i=>c[i.est]=(c[i.est]||0)+1);
   const dd=diasDesde(gr.ini);
   const partes=[];
   partes.push('<span><b>'+x.items.length+'</b> '+(x.items.length===1?'detalle':'detalles')+'</span>');
   EST.forEach(e=>{if(!c[e])return;
    const etq={'PENDIENTE':'pend.','EN PROCESO':'proceso','TERMINADO':'term.','COTIZACION':'cotiz.','COMPRA':'compra','DEFINICION':'def.','VALIDAR PPTO':'ppto'}[e];
    partes.push('<span style="color:'+ESTCOL[e][1]+'"><b>'+c[e]+'</b> '+etq+'</span>')});
   if(gr.ini)partes.push('<span class="'+(dd>=7?'late':'')+'">desde '+fCorta(gr.ini)+(dd!=null&&dd>=0?' · '+dd+(dd===1?' día':' días'):'')+'</span>');
   out+='<div class="grp"><div class="n">'+esc(x.name)+'</div><div class="s">'+partes.join('')+'</div></div>';
   x.items.slice().sort((a,b)=>(estOrd(a.est)-estOrd(b.est))||String(a.ini||'9').localeCompare(String(b.ini||'9'))||(a.ts-b.ts))
    .forEach(i=>{out+=card(i,true)});
  });
 }else if(vista==='area'){
  const pp=proj();
  items=items.slice().sort((a,b)=>(aord(pp,a)-aord(pp,b))||(estOrd(a.est)-estOrd(b.est))||(a.ts-b.ts));
  let la=null;
  items.forEach(i=>{const k=(i.g||'')+'|'+i.area;
   if(k!==la){la=k;const n=items.filter(x=>((x.g||'')+'|'+x.area)===k).length;
    out+='<div class="grp ar"><div class="n">'+esc(gTxt(i))+'</div><div class="s">'+n+'</div></div>'}
   out+=card(i,false)});
 }
 box.innerHTML=out;
}
function card(i,conArea){
 const c=ESTCOL[i.est]||['#e2e8f0','#475569'];
 const fill=i.est==='COTIZACION'?'#ED7D31':c[0];
 const fechas=(i.ini?'Inicio '+fCorta(i.ini):'')+(i.fin?' · Término '+fCorta(i.fin):'');
 const hecho=i.est==='TERMINADO';
 /* Dos botones en cada detalle, sin abrir el editor:
    1. «Ya está hecho»: lo cierra con la fecha de hoy, y la fecha se lee en chiquito dentro
       del mismo botón. Si el detalle no está terminado, ese renglón no aparece.
    2. El estado en el que va: al picarlo abre la lista de los siete estados para cambiarlo
       ahí mismo, con el color de cada uno. */
 const bHecho='<button type="button" class="done'+(hecho?' on':'')+'" data-done="'+i.id+'">'+
  '<span class="l1">✓ Ya está hecho</span>'+
  (hecho&&i.fin?'<span class="l2">'+fCorta(i.fin)+'</span>':'')+
  '</button>';
 const bEst='<button type="button" class="best" data-estbtn="'+i.id+'" aria-expanded="'+(estAbierto===i.id?'true':'false')+'"'+
  ' style="background:'+fill+';color:'+c[1]+'"><span>'+i.est+'</span><span class="car">▾</span></button>';
 let menu='';
 if(estAbierto===i.id){
  menu='<div class="estmenu">'+ESTMENU.map(e=>{
   const cc=ESTCOL[e]||['#e2e8f0','#475569'],ff=e==='COTIZACION'?'#ED7D31':cc[0];
   return '<button type="button" class="estop'+(e===i.est?' on':'')+'" data-setest="'+i.id+'" data-st="'+e+'"'+
    ' style="background:'+ff+';color:'+cc[1]+'">'+e+'</button>'}).join('')+'</div>';
 }
 return '<div class="it" data-id="'+i.id+'">'+
  '<div class="d">'+esc(i.desc)+'</div>'+
  '<div class="m">'+
   (vista!=='contr'&&i.contr?'<span class="who">'+esc(i.contr)+'</span>':'')+
   '<span>Sem '+i.sem+'</span>'+
   (conArea?'<span>'+esc(gTxt(i))+'</span>':'')+
   (fechas?'<span>'+fechas+'</span>':'')+'</div>'+
  (i.com?'<div class="c">'+esc(i.com)+'</div>':'')+
  '<div class="acts">'+bHecho+bEst+
   (i.undo?'<button type="button" class="undo" data-undo="'+i.id+'">Deshacer</button>':'')+
  '</div>'+menu+'</div>';
}

/* ---------- «Ya está hecho» y el botón de estado ----------
   Cierra el detalle de un toque: estatus TERMINADO y fecha de término de hoy, guardada en el
   teléfono como las demás fechas, para que el Excel y el PDF la lleven. Si fue un error, el
   aviso trae Deshacer (unos segundos) y el detalle guarda de dónde venía para deshacerlo después.
   El botón de estado usa la misma función: elegir TERMINADO a mano también pone la fecha de hoy,
   y cualquier otro estado la limpia. */
function toastUndo(msg,id){
 const el=$('toast');
 el.innerHTML='<span>'+esc(msg)+'</span><button type="button" class="tundo" data-tundo="'+id+'">Deshacer</button>';
 el.classList.add('on','act');
 clearTimeout(el._t);
 el._t=setTimeout(()=>{el.classList.remove('on','act');el.innerHTML=''},9000);
}
function setEstado(id,nuevo){
 const it=S.items.find(x=>x.id===id);if(!it)return;
 estAbierto=null;
 if(it.est===nuevo){render();return}
 it.undo={est:it.est||'PENDIENTE',fin:it.fin||''};
 it.est=nuevo;
 if(nuevo==='TERMINADO')it.fin=hoyISO();else it.fin='';
 save();render();
 toastUndo(nuevo==='TERMINADO'?('Terminado '+fCorta(it.fin)):('Estado: '+nuevo),it.id);
}
function marcarHecho(id){
 const it=S.items.find(x=>x.id===id);if(!it)return;
 if(it.est==='TERMINADO'){toast('Ese detalle ya está terminado');return}
 setEstado(id,'TERMINADO');
}
function deshacerHecho(id){
 const it=S.items.find(x=>x.id===id);if(!it)return;
 const u=it.undo||{est:'PENDIENTE',fin:''};
 it.est=u.est||'PENDIENTE';it.fin=u.fin||'';
 delete it.undo;
 save();render();
 toast('Deshecho · '+it.est+(it.fin?' · término '+fCorta(it.fin):' · sin fecha de término'));
}

/* ---------- editor ---------- */
function fillAreas(sel,areas,val){
 sel.innerHTML='';let g=null,og=null;
 areas.forEach((x,i)=>{
  const gg=x.g||'';
  if(gg!==g){g=gg;og=null;
   if(gg){og=document.createElement('optgroup');og.label=gg;sel.appendChild(og)}}
  const o=document.createElement('option');o.value=i;o.textContent=aLab(x);
  (og||sel).appendChild(o)});
 if(val!=null&&val>=0)sel.value=val;
}
function peOpen(id){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 if(!p.areas.length){alert('Este proyecto todavía no tiene áreas. Agrégalas con el botón ⚙ de arriba.');return}
 const it=id?S.items.find(x=>x.id===id):null;
 peId=it?it.id:null;
 $('peT').textContent=it?'Editar detalle':'Nuevo detalle';
 fillAreas($('peArea'),p.areas,it?p.areas.findIndex(a=>a.a===it.area&&(a.g||'')===(it.g||'')):idxUltA(p));
 $('peSem').value=it?it.sem:(S.items.filter(i=>i.proj===curP).map(i=>i.sem).sort((a,b)=>b-a)[0]||1);
 $('peDesc').value=it?it.desc:'';
 $('peContr').value=it?(it.contr||''):'';
 $('peIni').value=it?(it.ini||''):'';
 $('peIni').disabled=!!it;
 $('peIni').style.background=it?'#eceff3':'';
 $('peIni').style.color=it?'#6b7684':'';
 $('peIniHint').hidden=!it;
 $('peFin').value=it?(it.fin||''):'';
 $('peEst').innerHTML=EST.map(e=>'<option>'+e+'</option>').join('');
 $('peEst').value=it?it.est:'PENDIENTE';
 $('peCom').value=it?(it.com||''):'';
 const cs=[...new Set(S.items.map(x=>(x.contr||'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'es'));
 $('peContrList').innerHTML=cs.map(c=>'<option value="'+esc(c)+'">').join('');
 $('peDelete').hidden=!it;
 $('pe').classList.add('on');
}
function peSave(){
 const p=proj(),idx=parseInt($('peArea').value,10),a=p.areas[idx];
 const desc=$('peDesc').value.trim();
 if(!a){alert('Elige el área del detalle.');return}
 if(!desc){alert('Escribe la descripción del detalle.');$('peDesc').focus();return}
 const sem=Math.max(0,parseInt($('peSem').value||'0',10)||0);
 let it=peId?S.items.find(x=>x.id===peId):null;
 const nuevo=!it;
 if(nuevo){it={id:'i_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),proj:curP,ts:Date.now()};S.items.push(it)}
 it.sem=sem;it.g=a.g||'';it.area=a.a;recUltA(p,a);it.desc=desc;it.contr=$('peContr').value.trim();
 if(nuevo)it.ini=$('peIni').value; /* la fecha de inicio es historia: se fija al crear y no se reescribe */
 it.fin=$('peFin').value;it.est=$('peEst').value;it.com=$('peCom').value.trim();
 delete it.undo; /* si lo cambió a mano, ya no hay qué deshacer */
 save();$('pe').classList.remove('on');render();toast('Detalle guardado');
}
function peDel(){
 const it=S.items.find(x=>x.id===peId);if(!it)return;
 if(!confirm('¿Eliminar este detalle? No se puede deshacer.'))return;
 S.items=S.items.filter(x=>x.id!==it.id);save();
 $('pe').classList.remove('on');render();toast('Detalle eliminado');
}

/* ---------- proyectos ---------- */
function plantillaB301(){
 if(S.projects.some(p=>(p.name||'').trim().toUpperCase()==='VENTANAS B-301')){
  if(!confirm('Ya tienes un proyecto «Ventanas B-301». ¿Crear otro con las mismas áreas?'))return}
 const p={id:'p_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),name:'Ventanas B-301',sub:'',areas:parseAreas(TPL_AREAS)};
 S.projects.push(p);curP=p.id;localStorage.setItem(PKEY,curP);save();
 $('pm').classList.remove('on');filt=null;fW=null;fC=null;render();
 toast('Proyecto Ventanas B-301 con sus '+p.areas.length+' áreas');
}
function pmRender(){
 $('pmList').innerHTML=S.projects.length?S.projects.map(p=>{
  const n=S.items.filter(i=>i.proj===p.id).length;
  return '<div class="pmItem"><b>'+esc(p.name)+'</b><small>'+p.areas.length+' áreas · '+n+(n===1?' detalle':' detalles')+'</small>'+
   '<div class="acts"><button data-e="'+p.id+'">Editar</button><button data-s="'+p.id+'">Usar</button></div></div>'}).join('')
  :'<div class="hint">Todavía no hay proyectos.</div>';
 $('pmEdit').hidden=true;
}
function pmForm(id){
 const p=id?S.projects.find(x=>x.id===id):null;
 pmId=id||null;
 $('pmEdit').hidden=false;
 $('pmName').value=p?p.name:'';
 $('pmSub').value=p?(p.sub||''):'';
 $('pmAreas').value=p?areasText(p.areas):'';
 $('pmDel').hidden=!p;
 pmPrev();
}
function pmPrev(){
 const ar=parseAreas($('pmAreas').value);
 $('pmPrev').textContent=ar.length?('Se leerán '+ar.length+' áreas en este orden:\n'+ar.map((x,i)=>(i+1)+'. '+(mismoNombre(x.g,x.a)?x.a:(x.g+' · '+x.a))).join('\n')):'Así se lee cada línea: GRUPO: área, área — o una área sola.';
}
function pmSave(){
 const name=$('pmName').value.trim();
 if(!name){alert('Escribe el nombre del proyecto.');return}
 const areas=parseAreas($('pmAreas').value);
 let p=pmId?S.projects.find(x=>x.id===pmId):null;
 if(!p){p={id:'p_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),areas:[]};S.projects.push(p)}
 p.name=name;p.sub=$('pmSub').value.trim();p.areas=areas;
 curP=p.id;localStorage.setItem(PKEY,curP);
 save();pmRender();render();
 $('pm').classList.remove('on');fW=null;fC=null;render();
 toast('Proyecto guardado');
}
function pmDel(){
 const p=pmId?S.projects.find(x=>x.id===pmId):null;if(!p)return;
 const n=S.items.filter(i=>i.proj===p.id).length;
 const ultimo=S.projects.length<2;
 if(!confirm('¿Borrar «'+p.name+'»'+(n?' y sus '+n+' detalles':'')+'? No se puede deshacer.'))return;
 if(ultimo&&!confirm('Es el único proyecto: la app va a quedar vacía.\n\nSi tienes un respaldo .json puedes volver a cargarlo. ¿Continuar?'))return;
 S.items=S.items.filter(i=>i.proj!==p.id);
 S.projects=S.projects.filter(x=>x.id!==p.id);
 curP=S.projects.length?S.projects[0].id:null;
 if(curP)localStorage.setItem(PKEY,curP);else localStorage.removeItem(PKEY);
 save();pmRender();render();$('pm').classList.remove('on');toast('Proyecto borrado');
}

/* ---------- datos para exportar ---------- */
function listaOrdenada(){
 const p=proj();
 return its().slice().sort((a,b)=>(a.sem-b.sem)||(aord(p,a)-aord(p,b))||(estOrd(a.est)-estOrd(b.est))||(a.ts-b.ts));
}
function porContratista(list){
 const g={};
 list.forEach(i=>{const k=cKey(i.contr);(g[k]=g[k]||{name:(i.contr||'Sin contratista').trim(),items:[]}).items.push(i)});
 const out=Object.values(g).map(x=>{const c={};EST.forEach(e=>c[e]=0);x.items.forEach(i=>c[i.est]=(c[i.est]||0)+1);
  const abiertos=x.items.filter(i=>i.est!=='TERMINADO').length;
  const ini=x.items.filter(i=>i.est!=='TERMINADO').map(i=>i.ini).filter(Boolean).sort()[0]||'';
  return{name:x.name,total:x.items.length,c:c,abiertos:abiertos,ini:ini}});
 out.sort((a,b)=>(b.abiertos-a.abiertos)||(b.total-a.total)||a.name.localeCompare(b.name,'es'));
 return out}

/* ---------- Excel ---------- */
async function exportXlsx(){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 const list=listaOrdenada();
 if(!list.length){alert('No hay detalles que exportar.');return}
 toast('Armando el Excel…');
 await loadScript('vendor/exceljs.min.js');
 if(!window.ExcelJS)throw new Error('No se pudo cargar el generador de Excel');
 const wb=new ExcelJS.Workbook();
 wb.creator='GUINDI Arquitectos';wb.created=new Date();
 wb.calcProperties.fullCalcOnLoad=true;
 /* ---------- hoja 1: la lista, con la estructura del archivo de José ---------- */
 const ws=wb.addWorksheet('Punch List',{
  pageSetup:{paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,scale:65,
   margins:{left:.7,right:.7,top:.75,bottom:.75,header:.3,footer:.3}},
  views:[{state:'frozen',xSplit:0,ySplit:6}]
 });
 const W={A:10.3828125,B:9.3046875,C:24.2734375,D:75.515625,E:13.6171875,F:9.3046875,G:11.0546875,H:11.59375,I:1.6171875,J:45.30859375};
 Object.keys(W).forEach(k=>{ws.getColumn(k).width=W[k]});
 ws.getColumn('B').hidden=true;
 [21,16.9,12,12,5.45,19.5,12.75].forEach((h,i)=>{ws.getRow(i+1).height=h});
 const NEG='FF000000',GRIS='FFCFCFCF',BLANCO='FFFFFFFF';
 const thin={style:'thin',color:{argb:NEG}},med={style:'medium',color:{argb:NEG}};
 const bThin={top:thin,left:thin,bottom:thin,right:thin};
 const bI={top:thin,left:thin,bottom:thin,right:med};
 const bJ={top:thin,left:med,bottom:thin,right:med};
 const cal={name:'Calibri'};
 ws.mergeCells('B1:H1');
 const t1=ws.getCell('B1');
 t1.value='LISTA DE DETALLES PENDIENTES';
 t1.font={name:'Calibri',bold:true,size:20,color:{argb:NEG}};
 t1.alignment={horizontal:'center',vertical:'center'};
 ws.mergeCells('B2:C3');ws.mergeCells('D2:F3');ws.mergeCells('G2:H5');ws.mergeCells('J2:J5');
 ws.mergeCells('B4:C5');ws.mergeCells('D4:F5');
 const l1=ws.getCell('B2');
 l1.value='PROYECTO: ';l1.font={name:'Calibri',bold:true,size:9,color:{argb:NEG}};
 l1.alignment={horizontal:'left',vertical:'center'};l1.border={right:thin};
 const v1=ws.getCell('D2');
 v1.value=p.name||'';v1.font={name:'Calibri',bold:true,size:15,color:{argb:NEG}};
 v1.alignment={horizontal:'center',vertical:'center',wrapText:true};
 v1.border={right:thin,bottom:thin};
 const l2=ws.getCell('B4');
 l2.value='CONTRATISTA GENERAL ';l2.font={name:'Calibri',bold:true,size:9,color:{argb:NEG}};
 l2.alignment={horizontal:'left',vertical:'center'};
 const v2=ws.getCell('D4');
 v2.value='GUINDI ARQUITECTOS';v2.font={name:'Calibri',bold:true,size:9,color:{argb:NEG}};
 v2.alignment={horizontal:'center',vertical:'center'};v2.border={right:thin,bottom:thin};
 const HDR={A:'SEMANA',B:'SEMANA',C:'AREA',D:'DESCRIPCIÓN',E:'CONTRATISTA',F:'FECHA\nINICIO',G:'FECHA\nTERMINO',H:'ESTATUS',J:'COMENTARIO'};
 Object.keys(HDR).forEach(k=>{
  const c=ws.getCell(k+'6');
  c.value=HDR[k];
  c.font={name:'Calibri',bold:true,size:8,color:{argb:NEG}};
  c.fill={type:'pattern',pattern:'solid',fgColor:{argb:GRIS}};
  c.alignment={horizontal:'center',vertical:'center',wrapText:(k==='F'||k==='G')};
  c.border=(k==='J')?{top:thin,left:med,bottom:thin,right:med}:bThin;
 });
 const ci=ws.getCell('I6');
 ci.font={name:'Calibri',size:8};ci.fill={type:'pattern',pattern:'solid',fgColor:{argb:BLANCO}};
 ci.alignment={horizontal:'center',vertical:'center'};ci.border=bI;
 const ord=i=>{const k=p.areas.findIndex(a=>a.a===i.area&&(a.g||'')===(i.g||''));return k<0?'':k+1};
 const semanas=[...new Set(list.map(i=>i.sem))].sort((a,b)=>a-b);
 let r=7;
 const estData=(c,opts)=>{
  const o=opts||{};
  c.font={name:'Calibri',size:8,bold:!!o.bold,color:{argb:NEG}};
  c.alignment={horizontal:o.h||'center',vertical:'center'};
  c.fill={type:'pattern',pattern:'solid',fgColor:{argb:o.fill||BLANCO}};
  c.border=o.border||bThin;
 };
 semanas.forEach(sem=>{
  const delSem=list.filter(i=>i.sem===sem);
  const areas=[];
  delSem.forEach(i=>{const k=(i.g||'')+'|'+i.area;if(!areas.some(a=>a.k===k))areas.push({k:k,g:i.g,area:i.area})});
  areas.sort((a,b)=>(p.areas.findIndex(x=>x.a===a.area&&(x.g||'')===(a.g||'')))-(p.areas.findIndex(x=>x.a===b.area&&(x.g||'')===(b.g||''))));
  areas.forEach(ar=>{
   const its=delSem.filter(i=>((i.g||'')+'|'+i.area)===ar.k);
   const rowH=ws.getRow(r);
   const ca=rowH.getCell(1);ca.value=sem;estData(ca);
   const cb=rowH.getCell(2);cb.value=its[0]?ord(its[0]):'';estData(cb);
   const cc=rowH.getCell(3);cc.value='';estData(cc);
   const cd=rowH.getCell(4);cd.value=gTxt(its[0]).toUpperCase();estData(cd,{bold:true});
   for(let k=5;k<=10;k++)estData(rowH.getCell(k),{border:k===9?bI:(k===10?bJ:bThin)});
   rowH.height=12.75;r++;
   its.forEach(i=>{
    const row=ws.getRow(r);
    const v={1:null,2:ord(i),3:aLab({g:i.g,a:i.area}),4:i.desc||'',5:i.contr||'',6:i.ini||null,7:i.fin||null,8:i.est,9:null,10:i.com||''};
    for(let k=1;k<=10;k++){
     const c=row.getCell(k);
     if(k===6||k===7){
      if(v[k]){c.value=serialFecha(v[k]);c.numFmt='mm-dd-yy'}else c.value='';
     }else{
      c.value=(v[k]==null?'':v[k]);
     }
     estData(c,{h:(k===4||k===10)?'left':'center',border:k===9?bI:(k===10?bJ:bThin)});
    }
    row.height=12.75;r++;
   });
  });
 });
 ws.pageSetup.printArea='A1:J'+(r-1);
 ws.headerFooter.oddHeader='&C'+(p.name||'').toUpperCase()+'&R Ciudad de México a  &D';
 ws.headerFooter.oddFooter='&C GUINDI | ARQUITECTOS&R Página &P de &N';
 try{
  const url=await logoURL();
  const id=wb.addImage({base64:url.split(',')[1],extension:'png'});
  ws.addImage(id,{tl:{col:9,row:0},ext:{width:259,height:259*(222/880)}});
 }catch(e){console.warn('logo',e)}
 /* ---------- Hoja 1: conteo por estatus ---------- */
 const h1=wb.addWorksheet('Hoja 1');
 h1.getColumn('C').width=32.90234375;
 h1.getCell('D3').value='COUNTA de ';
 h1.getCell('B4').value='Total ';
 const ests=EST.slice().sort((a,b)=>a.localeCompare(b,'es'));
 ests.forEach((e,k)=>{
  const rr=5+k;
  h1.getCell('B'+rr).value='Total '+e;
  const c=h1.getCell('D'+rr);
  c.value={formula:"COUNTIF('Punch List'!$H:$H,\""+e+"\")"};
  c.alignment={horizontal:'center'};
 });
 const last=4+ests.length;
 const sum=h1.getCell('B'+(last+1));sum.value='Suma total';sum.font={bold:true};
 const sumv=h1.getCell('D'+(last+1));sumv.value={formula:'SUM(D5:D'+last+')'};sumv.font={bold:true};
 sumv.alignment={horizontal:'center'};
 const tot=h1.getCell('D4');tot.value={formula:'COUNTA(\'Punch List\'!$H$7:$H$5000)'};
 tot.alignment={horizontal:'center'};
 for(let rr=3;rr<=last+1;rr++)h1.getRow(rr).height=15;
 /* ---------- Hoja1: conteo por contratista ---------- */
 const h2=wb.addWorksheet('Hoja1');
 h2.getColumn('A').width=35.05859375;h2.getColumn('B').width=10.515625;
 const ctr=porContratista(list);
 ctr.forEach((c,k)=>{
  const rr=k+1;
  h2.getCell('A'+rr).value=c.name;
  h2.getCell('B'+rr).value={formula:"COUNTIFS('Punch List'!$E:$E,A"+rr+")"};
  h2.getRow(rr).height=12.75;
 });
 const buf=await wb.xlsx.writeBuffer();
 descargar(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),
  'punch-list-'+nombreArchivo(p.name)+'-'+fechaHoyISO()+'.xlsx');
 toast('Excel listo');
}

/* ---------- PDF ---------- */
const ESTFILL={DEFINICION:[182,134,218],COTIZACION:null,'VALIDAR PPTO':[0,176,240],COMPRA:[112,48,160],PENDIENTE:[255,0,0],'EN PROCESO':[255,192,0],TERMINADO:[146,208,80]};
/* Hoja de conteo: COTIZACION lleva el naranja ED7D31 que pretende la regla de formato condicional
   de su archivo (ahi no se pinta porque la regla busca «cotizacion» sin acento y el texto dice
   «cotización»). Las filas de la lista se quedan como estaban. */
const ESTFILLCNT=Object.assign({},ESTFILL,{COTIZACION:[237,125,49]});
const ESTDESC={DEFINICION:'Trabajo en proceso de definicion',COTIZACION:'Trabajo en proceso de cotización','VALIDAR PPTO':'Cotización en proceso de validación por cliente o admin',COMPRA:'Puntos que requieren realizar compra',PENDIENTE:'Trabajo sin iniciarse','EN PROCESO':'Tarea en proceso de ejecución',TERMINADO:'Traea terminada'};
const ESTORD=['DEFINICION','COTIZACION','VALIDAR PPTO','COMPRA','PENDIENTE','EN PROCESO','TERMINADO'];
function logoPlano(){
 return logoURL().then(url=>new Promise(ok=>{
  const i=new Image();
  i.onload=()=>{try{
   const cv=document.createElement('canvas');cv.width=i.naturalWidth;cv.height=i.naturalHeight;
   const cx=cv.getContext('2d');cx.fillStyle='#ffffff';cx.fillRect(0,0,cv.width,cv.height);cx.drawImage(i,0,0);
   ok(cv.toDataURL('image/png'));
  }catch(e){ok(null)}};
  i.onerror=()=>ok(null);
  i.src=url;
 })).catch(()=>null);
}
async function exportPdf(){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 const list=listaOrdenada();
 if(!list.length){alert('No hay detalles que exportar.');return}
 toast('Armando el PDF…');
 await loadScript('vendor/jspdf.umd.min.js');
 const J=(window.jspdf||{}).jsPDF;
 if(!J)throw new Error('No se pudo cargar el generador de PDF');
 const logo=await logoPlano();
 const d=new J({unit:'mm',format:'a4',orientation:'landscape'});
 const PW=297,PH=210,MX=17.8,BOT=PH-17;
 const COLS=[['SEMANA',13.4],['AREA',31.3],['DESCRIPCIÓN',93.4],['CONTRATISTA',17.6],['FECHA\nINICIO',14.0],['FECHA\nTERMINO',15.5],['ESTATUS',17.0],['',2.1],['COMENTARIO',57.1]];
 const SIZES=[6.0,6.0,6.2,6.0,5.7,5.7,5.7,6.2,6.0];
 const GRIS=[207,207,207],GRUPO=[128,128,128];
 let y=0;
 function pie(i,N){
  d.setDrawColor(160,160,160);d.setLineWidth(.2);d.line(MX,PH-12,PW-MX,PH-12);
  d.setFont('helvetica','normal');d.setFontSize(7.5);d.setTextColor(60,60,60);
  d.text('GUINDI | ARQUITECTOS',PW/2,PH-7,{align:'center'});
  d.text('Página '+i+' de '+N,PW-MX,PH-7,{align:'right'});
 }
 function encabezadoPagina(){
  d.setFont('helvetica','bold');d.setFontSize(8.5);d.setTextColor(0,0,0);
  d.text((p.name||'').toUpperCase(),PW/2,12,{align:'center'});
  d.text('Ciudad de México a '+fNum(fechaHoyISO()),PW-MX,12,{align:'right'});
 }
 function celda(x,yy,w,h,txt,opt){
  opt=opt||{};
  if(opt.fill){d.setFillColor(opt.fill[0],opt.fill[1],opt.fill[2]);d.rect(x,yy,w,h,'F')}
  d.setLineWidth(.15);d.setDrawColor(0,0,0);d.rect(x,yy,w,h,'S');
  const t=(txt==null?'':String(txt));
  if(!t)return;
  d.setFont('helvetica',opt.bold?'bold':'normal');d.setFontSize(opt.size||6.2);d.setTextColor(0,0,0);
  const al=opt.align||'center';
  const ls=d.splitTextToSize(t,w-2.2);
  const base=yy+h/2-((ls.length-1)*2.4)/2+1.1;
  ls.forEach((ln,j)=>{
   const tx=al==='left'?x+1.2:(al==='right'?x+w-1.2:x+w/2);
   d.text(ln,tx,base+j*2.4,{align:al});
  });
 }
 function colHead(){
  let x=MX;
  COLS.forEach((c,k)=>{
   const w=c[1];
   if(c[0]){
    celda(x,y,w,7,c[0],{bold:true,fill:GRIS,size:5.8});
   }else{
    celda(x,y,w,7,'',{fill:GRIS});
   }
   x+=w;
  });
  y+=7;
 }
 function cabecera(){
  encabezadoPagina();
  d.setFont('helvetica','bold');d.setFontSize(14);d.setTextColor(0,0,0);
  d.text('LISTA DE DETALLES PENDIENTES',PW/2,22,{align:'center'});
  d.setFontSize(10);d.text((p.name||'').toUpperCase(),PW/2,27.6,{align:'center'});
  d.setFont('helvetica','normal');d.setFontSize(7);d.text('GUINDI ARQUITECTOS',PW/2,32,{align:'center'});
  d.setFontSize(6.8);d.text('PROYECTO:',MX+17,23.4,{align:'right'});
  d.setLineWidth(.3);d.rect(MX+18.6,20.3,62,4.6,'S');
  d.setFont('helvetica','bold');d.setFontSize(8.5);
  d.text((p.name||'').toUpperCase(),MX+18.6+31,23.5,{align:'center'});
  d.setFont('helvetica','normal');d.setFontSize(6.8);
  d.text('CONTRATISTA GENERAL',MX+17,29.8,{align:'right'});
  d.rect(MX+18.6,26.7,62,4.4,'S');
  d.setFont('helvetica','bold');d.setFontSize(8.5);
  d.text('GUINDI ARQUITECTOS',MX+18.6+31,29.9,{align:'center'});
  if(logo){try{d.addImage(logo,'PNG',PW-MX-50,19,50,50*(222/880))}catch(e){}}
  y=37;
  colHead();
 }
 function nuevaPagina(){d.addPage();encabezadoPagina();y=16;colHead()}
 function fila(vals){
  d.setFont('helvetica','normal');
  const nl=Math.max(d.splitTextToSize(String(vals[2]==null?'':vals[2]),COLS[2][1]-2.6).length,
                    d.splitTextToSize(String(vals[8]==null?'':vals[8]),COLS[8][1]-2.6).length,1);
  const h=Math.max(4.4,nl*2.4+2.0);
  if(y+h>BOT)nuevaPagina();
  let x=MX;
  COLS.forEach((c,k)=>{
   const v=vals[k];
   const est=k===6?String(v==null?'':v).toUpperCase():'';
   const fill=est&&ESTFILL[est]?ESTFILL[est]:null;
   celda(x,y,c[1],h,v,{fill:fill,size:SIZES[k],align:(k===2||k===8)?'left':'center'});
   x+=c[1];
  });
  y+=h;
 }
 function filaGrupo(sem,area){
  const h=4.9;
  if(y+h>BOT)nuevaPagina();
  let x=MX;
  COLS.forEach((c,k)=>{
   const v=k===0?String(sem):(k===2?area:'');
   celda(x,y,c[1],h,v,{bold:true,fill:GRUPO,size:6.4});
   x+=c[1];
  });
  y+=h;
 }
 cabecera();
 const semanas=[...new Set(list.map(i=>i.sem))].sort((a,b)=>a-b);
 semanas.forEach(sem=>{
  const delSem=list.filter(i=>i.sem===sem);
  const areas=[];
  delSem.forEach(i=>{const k=(i.g||'')+'|'+i.area;if(!areas.some(a=>a.k===k))areas.push({k:k,g:i.g,area:i.area})});
  areas.sort((a,b)=>(p.areas.findIndex(x=>x.a===a.area&&(x.g||'')===(a.g||'')))-(p.areas.findIndex(x=>x.a===b.area&&(x.g||'')===(b.g||''))));
  areas.forEach(ar=>{
   const its=delSem.filter(i=>((i.g||'')+'|'+i.area)===ar.k);
   filaGrupo(sem,gTxt(its[0]).toUpperCase());
   its.forEach(i=>{
    fila([String(i.sem),aLab({g:i.g,a:i.area}),i.desc||'',i.contr||'',fNum(i.ini),fNum(i.fin),i.est||'','',i.com||'']);
   });
  });
 });
 /* ---------- hoja de conteo, en página aparte ---------- */
 d.addPage();
 encabezadoPagina();
 const X0=MX+13.4,LBL=31.3,DESC=93.4,CN=18,PC=18;
 const cnt={};EST.forEach(e=>cnt[e]=0);
 list.forEach(i=>{const e=String(i.est||'').toUpperCase();cnt[e]=(cnt[e]||0)+1});
 const tot=list.length;
 let cy=28;
 ESTORD.forEach(e=>{
  celda(X0,cy,LBL,5.8,e,{fill:ESTFILLCNT[e],size:6.8});
  celda(X0+LBL,cy,DESC,5.8,ESTDESC[e]||'',{align:'left',size:6.8});
  celda(X0+LBL+DESC,cy,CN,5.8,String(cnt[e]||0),{align:'right',size:6.8});
  celda(X0+LBL+DESC+CN,cy,PC,5.8,(tot?Math.round((cnt[e]||0)/tot*100):0)+'%',{align:'right',size:6.8});
  cy+=5.8;
 });
 celda(X0,cy,LBL,5.8,'',{});
 celda(X0+LBL,cy,DESC,5.8,'TOTAL',{align:'right',bold:true,size:6.8});
 celda(X0+LBL+DESC,cy,CN,5.8,String(tot),{align:'right',bold:true,size:6.8});
 celda(X0+LBL+DESC+CN,cy,PC,5.8,(tot?'100%':'0%'),{align:'right',bold:true,size:6.8});
 const N=d.getNumberOfPages();
 for(let i=1;i<=N;i++){d.setPage(i);pie(i,N)}
 d.save('punch-list-'+nombreArchivo(p.name)+'-'+fechaHoyISO()+'.pdf');
 toast('PDF listo');
}

function serialFecha(iso){const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(iso);if(!m)return null;
 return (Date.UTC(+m[1],+m[2]-1,+m[3])-Date.UTC(1899,11,30))/86400000}
function nombreArchivo(s){return (s||'proyecto').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^\w\-]+/g,'-').replace(/^-+|-+$/g,'').slice(0,40)}
function descargar(blob,nombre){
 const a=document.createElement('a');
 a.href=URL.createObjectURL(blob);a.download=nombre;
 document.body.appendChild(a);a.click();
 setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1500);
}

/* ---------- respaldo (.json) ---------- */
const BK_APP='guindi-punchlist', BK_V=1;
function backupObj(){
 return{app:BK_APP,version:BK_V,exportado:new Date().toISOString(),
  proyectoActivo:curP||null,
  proyectos:S.projects.map(p=>({id:p.id,name:p.name||'',sub:p.sub||'',
   areas:(p.areas||[]).map(a=>({g:a.g||'',a:a.a||''}))})),
  detalles:S.items.map(i=>({id:i.id,proyecto:i.proj,ts:i.ts,semana:i.sem,grupo:i.g||'',area:i.area||'',
   descripcion:i.desc||'',contratista:i.contr||'',inicio:i.ini||'',termino:i.fin||'',estatus:i.est||'PENDIENTE',comentario:i.com||''}))};
}
function exportBackup(){
 descargar(new Blob([JSON.stringify(backupObj(),null,1)],{type:'application/json'}),
  'respaldo-punch-list-'+fechaHoyISO()+'.json');
 toast('Respaldo guardado');
}
const ESFECHA=/^\d{4}-\d{2}-\d{2}$/;
function txt(v){return typeof v==='string'?v:(v==null?'':String(v))}
function limpiarImport(d){
 if(!d||typeof d!=='object')return null;
 const pj=Array.isArray(d.proyectos)?d.proyectos:(Array.isArray(d.projects)?d.projects:null);
 const dt=Array.isArray(d.detalles)?d.detalles:(Array.isArray(d.items)?d.items:null);
 if(!pj||!dt)return null;
 const out={projects:[],items:[]},ids={};
 pj.forEach((p,k)=>{
  if(!p||typeof p!=='object')return;
  const name=txt(p.name).trim();if(!name)return;
  let id=txt(p.id).trim();
  if(!id||ids[id])id='p_imp'+k.toString(36)+Date.now().toString(36).slice(-4);
  ids[id]=1;
  const areas=[];
  (Array.isArray(p.areas)?p.areas:[]).forEach(a=>{
   if(typeof a==='string'){const t=a.trim();if(t)areas.push({g:'',a:t});return}
   if(!a||typeof a!=='object')return;
   const nom=txt(a.a).trim();if(!nom)return;
   areas.push({g:txt(a.g).trim(),a:nom});
  });
  out.projects.push({id:id,name:name,sub:txt(p.sub).trim(),areas:areas});
 });
 if(!out.projects.length)return null;
 dt.forEach((i,k)=>{
  if(!i||typeof i!=='object')return;
  const desc=txt(i.descripcion!==undefined?i.descripcion:i.desc).trim();if(!desc)return;
  let pid=txt(i.proyecto!==undefined?i.proyecto:i.proj).trim();
  if(!ids[pid])pid=out.projects[0].id;
  const est=EST.indexOf(txt(i.estatus||i.est).trim())>=0?txt(i.estatus||i.est).trim():'PENDIENTE';
  const sem=Math.max(0,parseInt(i.semana!==undefined?i.semana:i.sem,10)||0);
  const f1=txt(i.inicio!==undefined?i.inicio:i.ini).trim(), f2=txt(i.termino!==undefined?i.termino:i.fin).trim();
  out.items.push({id:txt(i.id).trim()||('i_imp'+k.toString(36)+Date.now().toString(36).slice(-4)),
   proj:pid,ts:parseInt(i.ts,10)||(Date.now()+k),sem:sem,
   g:txt(i.grupo!==undefined?i.grupo:i.g).trim(),area:txt(i.area).trim(),desc:desc,
   contr:txt(i.contratista!==undefined?i.contratista:i.contr).trim(),
   ini:ESFECHA.test(f1)?f1:'',fin:ESFECHA.test(f2)?f2:'',est:est,
   com:txt(i.comentario!==undefined?i.comentario:i.com).trim()});
 });
 return out;
}
function importarArchivo(file){
 const fr=new FileReader();
 fr.onload=()=>{
  let d=null;
  try{d=JSON.parse(String(fr.result))}catch(e){alert('No se pudo leer el archivo. Tiene que ser un respaldo .json de la punch list.');return}
  const s=limpiarImport(d);
  if(!s){alert('Ese archivo no es un respaldo de la punch list.');return}
  const np=s.projects.length,ni=s.items.length;
  if(!confirm('Esto reemplaza TODO lo que hay ahora en este teléfono.\n\nEl respaldo trae '+np+(np===1?' proyecto':' proyectos')+' y '+ni+(ni===1?' detalle':' detalles')+'.\n\n¿Continuar?'))return;
  S=s;
  curP=(d.proyectoActivo&&s.projects.some(p=>p.id===d.proyectoActivo))?d.proyectoActivo:s.projects[0].id;
  localStorage.setItem(PKEY,curP);
  save();filt=null;fW=null;fC=null;pmRender();render();toast('Respaldo cargado: '+np+' proyecto(s), '+ni+' detalle(s)');
 };
 fr.onerror=()=>alert('No se pudo leer el archivo.');
 fr.readAsText(file);
}

/* ---------- eventos ---------- */
   Punch list · GUINDI Arquitectos
   App independiente. Datos en el propio teléfono (localStorage).
   Sin servidor, sin cuentas. Exporta Excel y PDF.
   ============================================================ */
(function(){
'use strict';

/* ---------- constantes ---------- */
const KEY='guindi.punchlist.v1', PKEY='guindi.punchlist.proj';
const EST=['PENDIENTE','EN PROCESO','TERMINADO','COTIZACION','COMPRA','DEFINICION','VALIDAR PPTO'];
const ESTCOL={PENDIENTE:['#fef3c7','#92400e'],'EN PROCESO':['#dbeafe','#1d4ed8'],TERMINADO:['#dcfce7','#15803d'],COTIZACION:['#ede9fe','#6d28d9'],COMPRA:['#ccfbf1','#0f766e'],DEFINICION:['#e2e8f0','#475569'],'VALIDAR PPTO':['#cffafe','#0e7490']};
/* Los siete estados en el orden en que salen en el Excel de José: es el orden de la lista
   que abre el botón de estado de cada detalle. VALIDAR PPTO ya existía en el Excel y en el
   PDF; se agrega a la lista de la app para que un detalle no pueda quedar en un estado que
   la app no cuenta ni filtra. */
const ESTMENU=['DEFINICION','COTIZACION','VALIDAR PPTO','COMPRA','PENDIENTE','EN PROCESO','TERMINADO'];
const MES3=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const MESL3=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const AZUL=[31,58,95];
/* Áreas de Ventanas B-301 como plantilla opcional (solo nombres de áreas y su orden;
   no viaja ningún dato de obra). Se cargan con un botón, nunca solas. */
const TPL_AREAS=`RECÁMARA PRINCIPAL: Vestidor Rec. Ppal., Baño Rec. Ppal., Recámara Principal
RECÁMARA NIÑAS: Vestidor Rec. Niñas, Baño Rec. Niñas, Recámara Niñas
RECÁMARA NIÑOS: Vestidor Rec. Niños, Baño Rec. Niños, Recámara Niños
ENTRADA PRINCIPAL: Recibidor
COCINA: Cocina, Alacena
BAÑO DE VISITAS / TOILETTE: Toilette
FAMILY: Desayunador / Family
SALA: Sala
COMEDOR: Comedor
LUDOTECA: Ludoteca
CUARTO DE LAVADO / MÁQUINAS: Cuarto de Servicio
ZONA DE SERVICIO: Recámara de Servicio, Baño de Servicio`;

/* ---------- estado ---------- */
let S=null,curP=null,vista='contr',filt=null,fW=null,fC=null;
let peId=null,pmId=null,logoData=null,estAbierto=null;
let ultA={};

const $=id=>document.getElementById(id);
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const p2=n=>String(n).padStart(2,'0');
const rgb=h=>[parseInt(h.slice(1,3),16),parseInt(h.slice(3,5),16),parseInt(h.slice(5,7),16)];
const hoy=new Date();

function toast(t){const el=$('toast');el.textContent=t;el.classList.remove('act');el.classList.add('on');clearTimeout(el._t);el._t=setTimeout(()=>{el.classList.remove('on');el.innerHTML=''},2400)}
function fCorta(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?((+m[3])+' '+MES3[(+m[2])-1]):s}
function fLarga(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?((+m[3])+' de '+MESL3[(+m[2])-1]+' del '+m[1]):s}
function fNum(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?(p2(+m[3])+'/'+p2(+m[2])+'/'+m[1]):s}
function diasDesde(s){if(!s)return null;const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);if(!m)return null;
 const d=new Date(+m[1],+m[2]-1,+m[3]);const h=new Date(hoy.getFullYear(),hoy.getMonth(),hoy.getDate());
 return Math.round((h-d)/86400000)}
function fechaHoyISO(){return hoy.getFullYear()+'-'+p2(hoy.getMonth()+1)+'-'+p2(hoy.getDate())}
/* La fecha con la que se cierra un detalle se toma al momento de picar el botón, no cuando
   se abrió la app: el teléfono puede traer la app abierta desde ayer. */
function hoyISO(){const d=new Date();return d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate())}
function loadScript(src){return new Promise((ok,no)=>{
 if(document.querySelector('script[data-src="'+src+'"]'))return ok();
 const s=document.createElement('script');s.src=src;s.dataset.src=src;
 s.onload=()=>ok();s.onerror=()=>no(new Error('No se pudo cargar '+src));
 document.head.appendChild(s)})}
function logoURL(){if(logoData)return Promise.resolve(logoData);
 return fetch('logo.png').then(r=>r.blob()).then(b=>new Promise(ok=>{
  const fr=new FileReader();fr.onload=()=>{logoData=fr.result;ok(logoData)};fr.readAsDataURL(b)}))}

/* ---------- áreas ---------- */
function parseAreas(t){const out=[];(t||'').split(/\n/).forEach(raw=>{
 const l=raw.trim().replace(/\s+/g,' ');if(!l)return;
 const m=l.match(/^([^:]+):(.*)$/);
 if(m){const g=m[1].trim(),rest=m[2].trim();
  if(!rest){out.push({g:g,a:g});return}
  rest.split(/[,;]+/).forEach(a=>{a=a.trim();if(a)out.push({g:g,a:a})});
 }else out.push({g:'',a:l});
});
 const seen={};return out.filter(x=>{const k=(x.g+'|'+x.a).toUpperCase();if(seen[k])return false;seen[k]=1;return true})}
function areasText(ar){const out=[];let g=null,cur=[];
 const flush=()=>{if(g===null)return;out.push(g?g+': '+cur.join(', '):cur.join(', '))};
 ar.forEach(x=>{const gg=x.g||'';if(gg!==g){flush();g=gg;cur=[]}cur.push(x.a)});
 flush();return out.join('\n')}
function mismoNombre(g,a){return (g||'').trim().toUpperCase()===(a||'').trim().toUpperCase()}
function aLab(x){return x.a}
function gTxt(i){return mismoNombre(i.g,i.area)?i.area:((i.g||'')+' · '+i.area)}

/* ---------- área con la que abre un detalle nuevo ----------
   José recorre el departamento área por área y anota varios detalles seguidos en el
   mismo espacio. El área se queda en la última que usó en este proyecto, y él la puede
   cambiar en el editor cuando quiera. Se guarda en el teléfono, por proyecto. */
const AKEY='guindi.punchlist.area';
function loadUltA(){try{const d=JSON.parse(localStorage.getItem(AKEY)||'null');
 if(d&&typeof d==='object')ultA=d}catch(e){ultA={}}}
function recUltA(p,area){if(!p||!area)return;ultA[p.id]={g:area.g||'',a:area.a};
 try{localStorage.setItem(AKEY,JSON.stringify(ultA))}catch(e){}}
function idxUltA(p){const m=p?ultA[p.id]:null;if(!m)return 0;
 const k=p.areas.findIndex(a=>a.a===m.a&&(a.g||'')===(m.g||''));
 return k<0?0:k}

/* ---------- almacenamiento ---------- */
/* La app arranca vacía: no siembra proyectos, detalles ni contratistas. */
function vacio(){return{projects:[],items:[]}}
function load(){
 let d=null;try{d=JSON.parse(localStorage.getItem(KEY)||'null')}catch(e){}
 if(!d||typeof d!=='object')d=vacio();
 if(!Array.isArray(d.projects))d.projects=[];
 if(!Array.isArray(d.items))d.items=[];
 d.projects.forEach(p=>{if(!Array.isArray(p.areas))p.areas=[]});
 curP=localStorage.getItem(PKEY)||(d.projects[0]?d.projects[0].id:null);
 if(!d.projects.some(p=>p.id===curP))curP=d.projects.length?d.projects[0].id:null;
 return d}
function save(){try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){toast('No se pudo guardar: '+e.message)}}
function proj(){return S.projects.find(p=>p.id===curP)||S.projects[0]||null}
function its(){return S.items.filter(i=>i.proj===curP)}
function aord(p,i){const k=p.areas.findIndex(a=>a.a===i.area&&(a.g||'')===(i.g||''));return k<0?9999:k}
function estOrd(e){const k=EST.indexOf(e);return k<0?99:k}
function cKey(c){return (c||'SIN CONTRATISTA').trim().toUpperCase()}

/* ---------- render ---------- */
function setVista(v){estAbierto=null;vista=(v==='area')?'area':'contr';
 document.querySelectorAll('#tabs button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
 $('fContr').hidden=(v==='contr');
 render();window.scrollTo(0,0)}

function renderVacio(){
 $('selProj').innerHTML='<option value="">Sin proyecto</option>';
 $('counts').innerHTML='';
 document.querySelector('.frow').hidden=true;
 $('fWeek').innerHTML='<option value="">Todas las semanas</option>';$('fWeek').disabled=true;
 $('fContr').innerHTML='<option value="">Todos los contratistas</option>';$('fContr').disabled=true;
 $('bAdd').disabled=true;
 $('list').innerHTML='<div class="vacio">'+
  '<h2>Empieza con un proyecto</h2>'+
  '<p>La punch list guarda los detalles de una obra: quién los tiene, desde cuándo y en qué estatus. Primero crea el proyecto con sus áreas.</p>'+
  '<button class="btn pri" data-v="new">＋ Crear proyecto</button>'+
  '<button class="btn dark" data-v="tpl">Usar las áreas de Ventanas B-301</button>'+
  '</div>';
}
function render(){
 const p=proj();
 if(!p){renderVacio();return}
 document.querySelector('.frow').hidden=false;
 $('fWeek').disabled=false;$('fContr').disabled=false;$('bAdd').disabled=false;
 $('selProj').innerHTML=S.projects.map(x=>'<option value="'+x.id+'">'+esc(x.name)+'</option>').join('');
 $('selProj').value=p.id;
 const all=its(),cnt={};EST.forEach(e=>cnt[e]=0);
 all.forEach(i=>cnt[i.est]=(cnt[i.est]||0)+1);
 let h='<button class="chip'+(filt?'':' on')+'" data-f="">Todos <b>'+all.length+'</b></button>';
 EST.forEach(e=>{if(!cnt[e]&&filt!==e)return;const c=ESTCOL[e],fill=e==='COTIZACION'?'#ED7D31':c[0];
  h+='<button class="chip'+(filt===e?' on':'')+'" data-f="'+e+'" style="background:'+fill+';color:'+c[1]+'">'+e+' <b>'+cnt[e]+'</b></button>'});
 $('counts').innerHTML=h;
 const semanas=[...new Set(all.map(i=>i.sem))].sort((a,b)=>a-b);
 $('fWeek').innerHTML='<option value="">Todas las semanas</option>'+semanas.map(w=>'<option value="'+w+'">Semana '+w+'</option>').join('');
 $('fWeek').value=(fW==null?'':String(fW));
 const contrs=[...new Set(all.map(i=>cKey(i.contr)))].sort();
 $('fContr').innerHTML='<option value="">Todos los contratistas</option>'+contrs.map(c=>'<option value="'+esc(c)+'">'+esc(c)+'</option>').join('');
 $('fContr').value=fC||'';
 let items=all.filter(i=>(!filt||i.est===filt)&&(fW==null||i.sem===fW)&&(!fC||cKey(i.contr)===fC));
 const box=$('list');
 if(!items.length){
  box.innerHTML='<div class="empty">'+(all.length?'No hay detalles con ese filtro.':'Todavía no hay detalles en este proyecto.<br>Toca «＋ Detalle» para agregar el primero.')+'</div>';
  return;
 }
 let out='';
 if(vista==='contr'){
  const g={};
  items.forEach(i=>{const k=cKey(i.contr);(g[k]=g[k]||{name:(i.contr||'Sin contratista').trim(),items:[]}).items.push(i)});
  const grupos=Object.values(g).map(x=>{
   const abiertos=x.items.filter(i=>i.est!=='TERMINADO');
   const ini=abiertos.map(i=>i.ini).filter(Boolean).sort()[0]||x.items.map(i=>i.ini).filter(Boolean).sort()[0]||'';
   return{x:x,abiertos:abiertos.length,ini:ini}});
  grupos.sort((a,b)=>(b.abiertos-a.abiertos)||(b.x.items.length-a.x.items.length)||a.x.name.localeCompare(b.x.name,'es'));
  grupos.forEach(gr=>{
   const x=gr.x,c={};EST.forEach(e=>c[e]=0);x.items.forEach(i=>c[i.est]=(c[i.est]||0)+1);
   const dd=diasDesde(gr.ini);
   const partes=[];
   partes.push('<span><b>'+x.items.length+'</b> '+(x.items.length===1?'detalle':'detalles')+'</span>');
   EST.forEach(e=>{if(!c[e])return;
    const etq={'PENDIENTE':'pend.','EN PROCESO':'proceso','TERMINADO':'term.','COTIZACION':'cotiz.','COMPRA':'compra','DEFINICION':'def.','VALIDAR PPTO':'ppto'}[e];
    partes.push('<span style="color:'+ESTCOL[e][1]+'"><b>'+c[e]+'</b> '+etq+'</span>')});
   if(gr.ini)partes.push('<span class="'+(dd>=7?'late':'')+'">desde '+fCorta(gr.ini)+(dd!=null&&dd>=0?' · '+dd+(dd===1?' día':' días'):'')+'</span>');
   out+='<div class="grp"><div class="n">'+esc(x.name)+'</div><div class="s">'+partes.join('')+'</div></div>';
   x.items.slice().sort((a,b)=>(estOrd(a.est)-estOrd(b.est))||String(a.ini||'9').localeCompare(String(b.ini||'9'))||(a.ts-b.ts))
    .forEach(i=>{out+=card(i,true)});
  });
 }else if(vista==='area'){
  const pp=proj();
  items=items.slice().sort((a,b)=>(aord(pp,a)-aord(pp,b))||(estOrd(a.est)-estOrd(b.est))||(a.ts-b.ts));
  let la=null;
  items.forEach(i=>{const k=(i.g||'')+'|'+i.area;
   if(k!==la){la=k;const n=items.filter(x=>((x.g||'')+'|'+x.area)===k).length;
    out+='<div class="grp ar"><div class="n">'+esc(gTxt(i))+'</div><div class="s">'+n+'</div></div>'}
   out+=card(i,false)});
 }
 box.innerHTML=out;
}
function card(i,conArea){
 const c=ESTCOL[i.est]||['#e2e8f0','#475569'];
 const fill=i.est==='COTIZACION'?'#ED7D31':c[0];
 const fechas=(i.ini?'Inicio '+fCorta(i.ini):'')+(i.fin?' · Término '+fCorta(i.fin):'');
 const hecho=i.est==='TERMINADO';
 /* Dos botones en cada detalle, sin abrir el editor:
    1. «Ya está hecho»: lo cierra con la fecha de hoy, y la fecha se lee en chiquito dentro
       del mismo botón. Si el detalle no está terminado, ese renglón no aparece.
    2. El estado en el que va: al picarlo abre la lista de los siete estados para cambiarlo
       ahí mismo, con el color de cada uno. */
 const bHecho='<button type="button" class="done'+(hecho?' on':'')+'" data-done="'+i.id+'">'+
  '<span class="l1">✓ Ya está hecho</span>'+
  (hecho&&i.fin?'<span class="l2">'+fCorta(i.fin)+'</span>':'')+
  '</button>';
 const bEst='<button type="button" class="best" data-estbtn="'+i.id+'" aria-expanded="'+(estAbierto===i.id?'true':'false')+'"'+
  ' style="background:'+fill+';color:'+c[1]+'"><span>'+i.est+'</span><span class="car">▾</span></button>';
 let menu='';
 if(estAbierto===i.id){
  menu='<div class="estmenu">'+ESTMENU.map(e=>{
   const cc=ESTCOL[e]||['#e2e8f0','#475569'],ff=e==='COTIZACION'?'#ED7D31':cc[0];
   return '<button type="button" class="estop'+(e===i.est?' on':'')+'" data-setest="'+i.id+'" data-st="'+e+'"'+
    ' style="background:'+ff+';color:'+cc[1]+'">'+e+'</button>'}).join('')+'</div>';
 }
 return '<div class="it" data-id="'+i.id+'">'+
  '<div class="d">'+esc(i.desc)+'</div>'+
  '<div class="m">'+
   (vista!=='contr'&&i.contr?'<span class="who">'+esc(i.contr)+'</span>':'')+
   '<span>Sem '+i.sem+'</span>'+
   (conArea?'<span>'+esc(gTxt(i))+'</span>':'')+
   (fechas?'<span>'+fechas+'</span>':'')+'</div>'+
  (i.com?'<div class="c">'+esc(i.com)+'</div>':'')+
  '<div class="acts">'+bHecho+bEst+
   (i.undo?'<button type="button" class="undo" data-undo="'+i.id+'">Deshacer</button>':'')+
  '</div>'+menu+'</div>';
}

/* ---------- «Ya está hecho» y el botón de estado ----------
   Cierra el detalle de un toque: estatus TERMINADO y fecha de término de hoy, guardada en el
   teléfono como las demás fechas, para que el Excel y el PDF la lleven. Si fue un error, el
   aviso trae Deshacer (unos segundos) y el detalle guarda de dónde venía para deshacerlo después.
   El botón de estado usa la misma función: elegir TERMINADO a mano también pone la fecha de hoy,
   y cualquier otro estado la limpia. */
function toastUndo(msg,id){
 const el=$('toast');
 el.innerHTML='<span>'+esc(msg)+'</span><button type="button" class="tundo" data-tundo="'+id+'">Deshacer</button>';
 el.classList.add('on','act');
 clearTimeout(el._t);
 el._t=setTimeout(()=>{el.classList.remove('on','act');el.innerHTML=''},9000);
}
function setEstado(id,nuevo){
 const it=S.items.find(x=>x.id===id);if(!it)return;
 estAbierto=null;
 if(it.est===nuevo){render();return}
 it.undo={est:it.est||'PENDIENTE',fin:it.fin||''};
 it.est=nuevo;
 if(nuevo==='TERMINADO')it.fin=hoyISO();else it.fin='';
 save();render();
 toastUndo(nuevo==='TERMINADO'?('Terminado '+fCorta(it.fin)):('Estado: '+nuevo),it.id);
}
function marcarHecho(id){
 const it=S.items.find(x=>x.id===id);if(!it)return;
 if(it.est==='TERMINADO'){toast('Ese detalle ya está terminado');return}
 setEstado(id,'TERMINADO');
}
function deshacerHecho(id){
 const it=S.items.find(x=>x.id===id);if(!it)return;
 const u=it.undo||{est:'PENDIENTE',fin:''};
 it.est=u.est||'PENDIENTE';it.fin=u.fin||'';
 delete it.undo;
 save();render();
 toast('Deshecho · '+it.est+(it.fin?' · término '+fCorta(it.fin):' · sin fecha de término'));
}

/* ---------- editor ---------- */
function fillAreas(sel,areas,val){
 sel.innerHTML='';let g=null,og=null;
 areas.forEach((x,i)=>{
  const gg=x.g||'';
  if(gg!==g){g=gg;og=null;
   if(gg){og=document.createElement('optgroup');og.label=gg;sel.appendChild(og)}}
  const o=document.createElement('option');o.value=i;o.textContent=aLab(x);
  (og||sel).appendChild(o)});
 if(val!=null&&val>=0)sel.value=val;
}
function peOpen(id){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 if(!p.areas.length){alert('Este proyecto todavía no tiene áreas. Agrégalas con el botón ⚙ de arriba.');return}
 const it=id?S.items.find(x=>x.id===id):null;
 peId=it?it.id:null;
 $('peT').textContent=it?'Editar detalle':'Nuevo detalle';
 fillAreas($('peArea'),p.areas,it?p.areas.findIndex(a=>a.a===it.area&&(a.g||'')===(it.g||'')):idxUltA(p));
 $('peSem').value=it?it.sem:(S.items.filter(i=>i.proj===curP).map(i=>i.sem).sort((a,b)=>b-a)[0]||1);
 $('peDesc').value=it?it.desc:'';
 $('peContr').value=it?(it.contr||''):'';
 $('peIni').value=it?(it.ini||''):'';
 $('peIni').disabled=!!it;
 $('peIni').style.background=it?'#eceff3':'';
 $('peIni').style.color=it?'#6b7684':'';
 $('peIniHint').hidden=!it;
 $('peFin').value=it?(it.fin||''):'';
 $('peEst').innerHTML=EST.map(e=>'<option>'+e+'</option>').join('');
 $('peEst').value=it?it.est:'PENDIENTE';
 $('peCom').value=it?(it.com||''):'';
 const cs=[...new Set(S.items.map(x=>(x.contr||'').trim()).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'es'));
 $('peContrList').innerHTML=cs.map(c=>'<option value="'+esc(c)+'">').join('');
 $('peDelete').hidden=!it;
 $('pe').classList.add('on');
}
function peSave(){
 const p=proj(),idx=parseInt($('peArea').value,10),a=p.areas[idx];
 const desc=$('peDesc').value.trim();
 if(!a){alert('Elige el área del detalle.');return}
 if(!desc){alert('Escribe la descripción del detalle.');$('peDesc').focus();return}
 const sem=Math.max(0,parseInt($('peSem').value||'0',10)||0);
 let it=peId?S.items.find(x=>x.id===peId):null;
 const nuevo=!it;
 if(nuevo){it={id:'i_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),proj:curP,ts:Date.now()};S.items.push(it)}
 it.sem=sem;it.g=a.g||'';it.area=a.a;recUltA(p,a);it.desc=desc;it.contr=$('peContr').value.trim();
 if(nuevo)it.ini=$('peIni').value; /* la fecha de inicio es historia: se fija al crear y no se reescribe */
 it.fin=$('peFin').value;it.est=$('peEst').value;it.com=$('peCom').value.trim();
 delete it.undo; /* si lo cambió a mano, ya no hay qué deshacer */
 save();$('pe').classList.remove('on');render();toast('Detalle guardado');
}
function peDel(){
 const it=S.items.find(x=>x.id===peId);if(!it)return;
 if(!confirm('¿Eliminar este detalle? No se puede deshacer.'))return;
 S.items=S.items.filter(x=>x.id!==it.id);save();
 $('pe').classList.remove('on');render();toast('Detalle eliminado');
}

/* ---------- proyectos ---------- */
function plantillaB301(){
 if(S.projects.some(p=>(p.name||'').trim().toUpperCase()==='VENTANAS B-301')){
  if(!confirm('Ya tienes un proyecto «Ventanas B-301». ¿Crear otro con las mismas áreas?'))return}
 const p={id:'p_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),name:'Ventanas B-301',sub:'',areas:parseAreas(TPL_AREAS)};
 S.projects.push(p);curP=p.id;localStorage.setItem(PKEY,curP);save();
 $('pm').classList.remove('on');filt=null;fW=null;fC=null;render();
 toast('Proyecto Ventanas B-301 con sus '+p.areas.length+' áreas');
}
function pmRender(){
 $('pmList').innerHTML=S.projects.length?S.projects.map(p=>{
  const n=S.items.filter(i=>i.proj===p.id).length;
  return '<div class="pmItem"><b>'+esc(p.name)+'</b><small>'+p.areas.length+' áreas · '+n+(n===1?' detalle':' detalles')+'</small>'+
   '<div class="acts"><button data-e="'+p.id+'">Editar</button><button data-s="'+p.id+'">Usar</button></div></div>'}).join('')
  :'<div class="hint">Todavía no hay proyectos.</div>';
 $('pmEdit').hidden=true;
}
function pmForm(id){
 const p=id?S.projects.find(x=>x.id===id):null;
 pmId=id||null;
 $('pmEdit').hidden=false;
 $('pmName').value=p?p.name:'';
 $('pmSub').value=p?(p.sub||''):'';
 $('pmAreas').value=p?areasText(p.areas):'';
 $('pmDel').hidden=!p;
 pmPrev();
}
function pmPrev(){
 const ar=parseAreas($('pmAreas').value);
 $('pmPrev').textContent=ar.length?('Se leerán '+ar.length+' áreas en este orden:\n'+ar.map((x,i)=>(i+1)+'. '+(mismoNombre(x.g,x.a)?x.a:(x.g+' · '+x.a))).join('\n')):'Así se lee cada línea: GRUPO: área, área — o una área sola.';
}
function pmSave(){
 const name=$('pmName').value.trim();
 if(!name){alert('Escribe el nombre del proyecto.');return}
 const areas=parseAreas($('pmAreas').value);
 let p=pmId?S.projects.find(x=>x.id===pmId):null;
 if(!p){p={id:'p_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),areas:[]};S.projects.push(p)}
 p.name=name;p.sub=$('pmSub').value.trim();p.areas=areas;
 curP=p.id;localStorage.setItem(PKEY,curP);
 save();pmRender();render();
 $('pm').classList.remove('on');fW=null;fC=null;render();
 toast('Proyecto guardado');
}
function pmDel(){
 const p=pmId?S.projects.find(x=>x.id===pmId):null;if(!p)return;
 const n=S.items.filter(i=>i.proj===p.id).length;
 const ultimo=S.projects.length<2;
 if(!confirm('¿Borrar «'+p.name+'»'+(n?' y sus '+n+' detalles':'')+'? No se puede deshacer.'))return;
 if(ultimo&&!confirm('Es el único proyecto: la app va a quedar vacía.\n\nSi tienes un respaldo .json puedes volver a cargarlo. ¿Continuar?'))return;
 S.items=S.items.filter(i=>i.proj!==p.id);
 S.projects=S.projects.filter(x=>x.id!==p.id);
 curP=S.projects.length?S.projects[0].id:null;
 if(curP)localStorage.setItem(PKEY,curP);else localStorage.removeItem(PKEY);
 save();pmRender();render();$('pm').classList.remove('on');toast('Proyecto borrado');
}

/* ---------- datos para exportar ---------- */
function listaOrdenada(){
 const p=proj();
 return its().slice().sort((a,b)=>(a.sem-b.sem)||(aord(p,a)-aord(p,b))||(estOrd(a.est)-estOrd(b.est))||(a.ts-b.ts));
}
function porContratista(list){
 const g={};
 list.forEach(i=>{const k=cKey(i.contr);(g[k]=g[k]||{name:(i.contr||'Sin contratista').trim(),items:[]}).items.push(i)});
 const out=Object.values(g).map(x=>{const c={};EST.forEach(e=>c[e]=0);x.items.forEach(i=>c[i.est]=(c[i.est]||0)+1);
  const abiertos=x.items.filter(i=>i.est!=='TERMINADO').length;
  const ini=x.items.filter(i=>i.est!=='TERMINADO').map(i=>i.ini).filter(Boolean).sort()[0]||'';
  return{name:x.name,total:x.items.length,c:c,abiertos:abiertos,ini:ini}});
 out.sort((a,b)=>(b.abiertos-a.abiertos)||(b.total-a.total)||a.name.localeCompare(b.name,'es'));
 return out}

/* ---------- Excel ---------- */
async function exportXlsx(){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 const list=listaOrdenada();
 if(!list.length){alert('No hay detalles que exportar.');return}
 toast('Armando el Excel…');
 await loadScript('vendor/exceljs.min.js');
 if(!window.ExcelJS)throw new Error('No se pudo cargar el generador de Excel');
 const wb=new ExcelJS.Workbook();
 wb.creator='GUINDI Arquitectos';wb.created=new Date();
 wb.calcProperties.fullCalcOnLoad=true;
 /* ---------- hoja 1: la lista, con la estructura del archivo de José ---------- */
 const ws=wb.addWorksheet('Punch List',{
  pageSetup:{paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,scale:65,
   margins:{left:.7,right:.7,top:.75,bottom:.75,header:.3,footer:.3}},
  views:[{state:'frozen',xSplit:0,ySplit:6}]
 });
 const W={A:10.3828125,B:9.3046875,C:24.2734375,D:75.515625,E:13.6171875,F:9.3046875,G:11.0546875,H:11.59375,I:1.6171875,J:45.30859375};
 Object.keys(W).forEach(k=>{ws.getColumn(k).width=W[k]});
 ws.getColumn('B').hidden=true;
 [21,16.9,12,12,5.45,19.5,12.75].forEach((h,i)=>{ws.getRow(i+1).height=h});
 const NEG='FF000000',GRIS='FFCFCFCF',BLANCO='FFFFFFFF';
 const thin={style:'thin',color:{argb:NEG}},med={style:'medium',color:{argb:NEG}};
 const bThin={top:thin,left:thin,bottom:thin,right:thin};
 const bI={top:thin,left:thin,bottom:thin,right:med};
 const bJ={top:thin,left:med,bottom:thin,right:med};
 const cal={name:'Calibri'};
 ws.mergeCells('B1:H1');
 const t1=ws.getCell('B1');
 t1.value='LISTA DE DETALLES PENDIENTES';
 t1.font={name:'Calibri',bold:true,size:20,color:{argb:NEG}};
 t1.alignment={horizontal:'center',vertical:'center'};
 ws.mergeCells('B2:C3');ws.mergeCells('D2:F3');ws.mergeCells('G2:H5');ws.mergeCells('J2:J5');
 ws.mergeCells('B4:C5');ws.mergeCells('D4:F5');
 const l1=ws.getCell('B2');
 l1.value='PROYECTO: ';l1.font={name:'Calibri',bold:true,size:9,color:{argb:NEG}};
 l1.alignment={horizontal:'left',vertical:'center'};l1.border={right:thin};
 const v1=ws.getCell('D2');
 v1.value=p.name||'';v1.font={name:'Calibri',bold:true,size:15,color:{argb:NEG}};
 v1.alignment={horizontal:'center',vertical:'center',wrapText:true};
 v1.border={right:thin,bottom:thin};
 const l2=ws.getCell('B4');
 l2.value='CONTRATISTA GENERAL ';l2.font={name:'Calibri',bold:true,size:9,color:{argb:NEG}};
 l2.alignment={horizontal:'left',vertical:'center'};
 const v2=ws.getCell('D4');
 v2.value='GUINDI ARQUITECTOS';v2.font={name:'Calibri',bold:true,size:9,color:{argb:NEG}};
 v2.alignment={horizontal:'center',vertical:'center'};v2.border={right:thin,bottom:thin};
 const HDR={A:'SEMANA',B:'SEMANA',C:'AREA',D:'DESCRIPCIÓN',E:'CONTRATISTA',F:'FECHA\nINICIO',G:'FECHA\nTERMINO',H:'ESTATUS',J:'COMENTARIO'};
 Object.keys(HDR).forEach(k=>{
  const c=ws.getCell(k+'6');
  c.value=HDR[k];
  c.font={name:'Calibri',bold:true,size:8,color:{argb:NEG}};
  c.fill={type:'pattern',pattern:'solid',fgColor:{argb:GRIS}};
  c.alignment={horizontal:'center',vertical:'center',wrapText:(k==='F'||k==='G')};
  c.border=(k==='J')?{top:thin,left:med,bottom:thin,right:med}:bThin;
 });
 const ci=ws.getCell('I6');
 ci.font={name:'Calibri',size:8};ci.fill={type:'pattern',pattern:'solid',fgColor:{argb:BLANCO}};
 ci.alignment={horizontal:'center',vertical:'center'};ci.border=bI;
 const ord=i=>{const k=p.areas.findIndex(a=>a.a===i.area&&(a.g||'')===(i.g||''));return k<0?'':k+1};
 const semanas=[...new Set(list.map(i=>i.sem))].sort((a,b)=>a-b);
 let r=7;
 const estData=(c,opts)=>{
  const o=opts||{};
  c.font={name:'Calibri',size:8,bold:!!o.bold,color:{argb:NEG}};
  c.alignment={horizontal:o.h||'center',vertical:'center'};
  c.fill={type:'pattern',pattern:'solid',fgColor:{argb:o.fill||BLANCO}};
  c.border=o.border||bThin;
 };
 semanas.forEach(sem=>{
  const delSem=list.filter(i=>i.sem===sem);
  const areas=[];
  delSem.forEach(i=>{const k=(i.g||'')+'|'+i.area;if(!areas.some(a=>a.k===k))areas.push({k:k,g:i.g,area:i.area})});
  areas.sort((a,b)=>(p.areas.findIndex(x=>x.a===a.area&&(x.g||'')===(a.g||'')))-(p.areas.findIndex(x=>x.a===b.area&&(x.g||'')===(b.g||''))));
  areas.forEach(ar=>{
   const its=delSem.filter(i=>((i.g||'')+'|'+i.area)===ar.k);
   const rowH=ws.getRow(r);
   const ca=rowH.getCell(1);ca.value=sem;estData(ca);
   const cb=rowH.getCell(2);cb.value=its[0]?ord(its[0]):'';estData(cb);
   const cc=rowH.getCell(3);cc.value='';estData(cc);
   const cd=rowH.getCell(4);cd.value=gTxt(its[0]).toUpperCase();estData(cd,{bold:true});
   for(let k=5;k<=10;k++)estData(rowH.getCell(k),{border:k===9?bI:(k===10?bJ:bThin)});
   rowH.height=12.75;r++;
   its.forEach(i=>{
    const row=ws.getRow(r);
    const v={1:null,2:ord(i),3:aLab({g:i.g,a:i.area}),4:i.desc||'',5:i.contr||'',6:i.ini||null,7:i.fin||null,8:i.est,9:null,10:i.com||''};
    for(let k=1;k<=10;k++){
     const c=row.getCell(k);
     if(k===6||k===7){
      if(v[k]){c.value=serialFecha(v[k]);c.numFmt='mm-dd-yy'}else c.value='';
     }else{
      c.value=(v[k]==null?'':v[k]);
     }
     estData(c,{h:(k===4||k===10)?'left':'center',border:k===9?bI:(k===10?bJ:bThin)});
    }
    row.height=12.75;r++;
   });
  });
 });
 ws.pageSetup.printArea='A1:J'+(r-1);
 ws.headerFooter.oddHeader='&C'+(p.name||'').toUpperCase()+'&R Ciudad de México a  &D';
 ws.headerFooter.oddFooter='&C GUINDI | ARQUITECTOS&R Página &P de &N';
 try{
  const url=await logoURL();
  const id=wb.addImage({base64:url.split(',')[1],extension:'png'});
  ws.addImage(id,{tl:{col:9,row:0},ext:{width:259,height:259*(222/880)}});
 }catch(e){console.warn('logo',e)}
 /* ---------- Hoja 1: conteo por estatus ---------- */
 const h1=wb.addWorksheet('Hoja 1');
 h1.getColumn('C').width=32.90234375;
 h1.getCell('D3').value='COUNTA de ';
 h1.getCell('B4').value='Total ';
 const ests=EST.slice().sort((a,b)=>a.localeCompare(b,'es'));
 ests.forEach((e,k)=>{
  const rr=5+k;
  h1.getCell('B'+rr).value='Total '+e;
  const c=h1.getCell('D'+rr);
  c.value={formula:"COUNTIF('Punch List'!$H:$H,\""+e+"\")"};
  c.alignment={horizontal:'center'};
 });
 const last=4+ests.length;
 const sum=h1.getCell('B'+(last+1));sum.value='Suma total';sum.font={bold:true};
 const sumv=h1.getCell('D'+(last+1));sumv.value={formula:'SUM(D5:D'+last+')'};sumv.font={bold:true};
 sumv.alignment={horizontal:'center'};
 const tot=h1.getCell('D4');tot.value={formula:'COUNTA(\'Punch List\'!$H$7:$H$5000)'};
 tot.alignment={horizontal:'center'};
 for(let rr=3;rr<=last+1;rr++)h1.getRow(rr).height=15;
 /* ---------- Hoja1: conteo por contratista ---------- */
 const h2=wb.addWorksheet('Hoja1');
 h2.getColumn('A').width=35.05859375;h2.getColumn('B').width=10.515625;
 const ctr=porContratista(list);
 ctr.forEach((c,k)=>{
  const rr=k+1;
  h2.getCell('A'+rr).value=c.name;
  h2.getCell('B'+rr).value={formula:"COUNTIFS('Punch List'!$E:$E,A"+rr+")"};
  h2.getRow(rr).height=12.75;
 });
 const buf=await wb.xlsx.writeBuffer();
 descargar(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),
  'punch-list-'+nombreArchivo(p.name)+'-'+fechaHoyISO()+'.xlsx');
 toast('Excel listo');
}

/* ---------- PDF ---------- */
const ESTFILL={DEFINICION:[182,134,218],COTIZACION:null,'VALIDAR PPTO':[0,176,240],COMPRA:[112,48,160],PENDIENTE:[255,0,0],'EN PROCESO':[255,192,0],TERMINADO:[146,208,80]};
/* Hoja de conteo: COTIZACION lleva el naranja ED7D31 que pretende la regla de formato condicional
   de su archivo (ahi no se pinta porque la regla busca «cotizacion» sin acento y el texto dice
   «cotización»). Las filas de la lista se quedan como estaban. */
const ESTFILLCNT=Object.assign({},ESTFILL,{COTIZACION:[237,125,49]});
const ESTDESC={DEFINICION:'Trabajo en proceso de definicion',COTIZACION:'Trabajo en proceso de cotización','VALIDAR PPTO':'Cotización en proceso de validación por cliente o admin',COMPRA:'Puntos que requieren realizar compra',PENDIENTE:'Trabajo sin iniciarse','EN PROCESO':'Tarea en proceso de ejecución',TERMINADO:'Traea terminada'};
const ESTORD=['DEFINICION','COTIZACION','VALIDAR PPTO','COMPRA','PENDIENTE','EN PROCESO','TERMINADO'];
function logoPlano(){
 return logoURL().then(url=>new Promise(ok=>{
  const i=new Image();
  i.onload=()=>{try{
   const cv=document.createElement('canvas');cv.width=i.naturalWidth;cv.height=i.naturalHeight;
   const cx=cv.getContext('2d');cx.fillStyle='#ffffff';cx.fillRect(0,0,cv.width,cv.height);cx.drawImage(i,0,0);
   ok(cv.toDataURL('image/png'));
  }catch(e){ok(null)}};
  i.onerror=()=>ok(null);
  i.src=url;
 })).catch(()=>null);
}
async function exportPdf(){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 const list=listaOrdenada();
 if(!list.length){alert('No hay detalles que exportar.');return}
 toast('Armando el PDF…');
 await loadScript('vendor/jspdf.umd.min.js');
 const J=(window.jspdf||{}).jsPDF;
 if(!J)throw new Error('No se pudo cargar el generador de PDF');
 const logo=await logoPlano();
 const d=new J({unit:'mm',format:'a4',orientation:'landscape'});
 const PW=297,PH=210,MX=17.8,BOT=PH-17;
 const COLS=[['SEMANA',13.4],['AREA',31.3],['DESCRIPCIÓN',93.4],['CONTRATISTA',17.6],['FECHA\nINICIO',14.0],['FECHA\nTERMINO',15.5],['ESTATUS',17.0],['',2.1],['COMENTARIO',57.1]];
 const SIZES=[6.0,6.0,6.2,6.0,5.7,5.7,5.7,6.2,6.0];
 const GRIS=[207,207,207],GRUPO=[128,128,128];
 let y=0;
 function pie(i,N){
  d.setDrawColor(160,160,160);d.setLineWidth(.2);d.line(MX,PH-12,PW-MX,PH-12);
  d.setFont('helvetica','normal');d.setFontSize(7.5);d.setTextColor(60,60,60);
  d.text('GUINDI | ARQUITECTOS',PW/2,PH-7,{align:'center'});
  d.text('Página '+i+' de '+N,PW-MX,PH-7,{align:'right'});
 }
 function encabezadoPagina(){
  d.setFont('helvetica','bold');d.setFontSize(8.5);d.setTextColor(0,0,0);
  d.text((p.name||'').toUpperCase(),PW/2,12,{align:'center'});
  d.text('Ciudad de México a '+fNum(fechaHoyISO()),PW-MX,12,{align:'right'});
 }
 function celda(x,yy,w,h,txt,opt){
  opt=opt||{};
  if(opt.fill){d.setFillColor(opt.fill[0],opt.fill[1],opt.fill[2]);d.rect(x,yy,w,h,'F')}
  d.setLineWidth(.15);d.setDrawColor(0,0,0);d.rect(x,yy,w,h,'S');
  const t=(txt==null?'':String(txt));
  if(!t)return;
  d.setFont('helvetica',opt.bold?'bold':'normal');d.setFontSize(opt.size||6.2);d.setTextColor(0,0,0);
  const al=opt.align||'center';
  const ls=d.splitTextToSize(t,w-2.2);
  const base=yy+h/2-((ls.length-1)*2.4)/2+1.1;
  ls.forEach((ln,j)=>{
   const tx=al==='left'?x+1.2:(al==='right'?x+w-1.2:x+w/2);
   d.text(ln,tx,base+j*2.4,{align:al});
  });
 }
 function colHead(){
  let x=MX;
  COLS.forEach((c,k)=>{
   const w=c[1];
   if(c[0]){
    celda(x,y,w,7,c[0],{bold:true,fill:GRIS,size:5.8});
   }else{
    celda(x,y,w,7,'',{fill:GRIS});
   }
   x+=w;
  });
  y+=7;
 }
 function cabecera(){
  encabezadoPagina();
  d.setFont('helvetica','bold');d.setFontSize(14);d.setTextColor(0,0,0);
  d.text('LISTA DE DETALLES PENDIENTES',PW/2,22,{align:'center'});
  d.setFontSize(10);d.text((p.name||'').toUpperCase(),PW/2,27.6,{align:'center'});
  d.setFont('helvetica','normal');d.setFontSize(7);d.text('GUINDI ARQUITECTOS',PW/2,32,{align:'center'});
  d.setFontSize(6.8);d.text('PROYECTO:',MX+17,23.4,{align:'right'});
  d.setLineWidth(.3);d.rect(MX+18.6,20.3,62,4.6,'S');
  d.setFont('helvetica','bold');d.setFontSize(8.5);
  d.text((p.name||'').toUpperCase(),MX+18.6+31,23.5,{align:'center'});
  d.setFont('helvetica','normal');d.setFontSize(6.8);
  d.text('CONTRATISTA GENERAL',MX+17,29.8,{align:'right'});
  d.rect(MX+18.6,26.7,62,4.4,'S');
  d.setFont('helvetica','bold');d.setFontSize(8.5);
  d.text('GUINDI ARQUITECTOS',MX+18.6+31,29.9,{align:'center'});
  if(logo){try{d.addImage(logo,'PNG',PW-MX-50,19,50,50*(222/880))}catch(e){}}
  y=37;
  colHead();
 }
 function nuevaPagina(){d.addPage();encabezadoPagina();y=16;colHead()}
 function fila(vals){
  d.setFont('helvetica','normal');
  const nl=Math.max(d.splitTextToSize(String(vals[2]==null?'':vals[2]),COLS[2][1]-2.6).length,
                    d.splitTextToSize(String(vals[8]==null?'':vals[8]),COLS[8][1]-2.6).length,1);
  const h=Math.max(4.4,nl*2.4+2.0);
  if(y+h>BOT)nuevaPagina();
  let x=MX;
  COLS.forEach((c,k)=>{
   const v=vals[k];
   const est=k===6?String(v==null?'':v).toUpperCase():'';
   const fill=est&&ESTFILL[est]?ESTFILL[est]:null;
   celda(x,y,c[1],h,v,{fill:fill,size:SIZES[k],align:(k===2||k===8)?'left':'center'});
   x+=c[1];
  });
  y+=h;
 }
 function filaGrupo(sem,area){
  const h=4.9;
  if(y+h>BOT)nuevaPagina();
  let x=MX;
  COLS.forEach((c,k)=>{
   const v=k===0?String(sem):(k===2?area:'');
   celda(x,y,c[1],h,v,{bold:true,fill:GRUPO,size:6.4});
   x+=c[1];
  });
  y+=h;
 }
 cabecera();
 const semanas=[...new Set(list.map(i=>i.sem))].sort((a,b)=>a-b);
 semanas.forEach(sem=>{
  const delSem=list.filter(i=>i.sem===sem);
  const areas=[];
  delSem.forEach(i=>{const k=(i.g||'')+'|'+i.area;if(!areas.some(a=>a.k===k))areas.push({k:k,g:i.g,area:i.area})});
  areas.sort((a,b)=>(p.areas.findIndex(x=>x.a===a.area&&(x.g||'')===(a.g||'')))-(p.areas.findIndex(x=>x.a===b.area&&(x.g||'')===(b.g||''))));
  areas.forEach(ar=>{
   const its=delSem.filter(i=>((i.g||'')+'|'+i.area)===ar.k);
   filaGrupo(sem,gTxt(its[0]).toUpperCase());
   its.forEach(i=>{
    fila([String(i.sem),aLab({g:i.g,a:i.area}),i.desc||'',i.contr||'',fNum(i.ini),fNum(i.fin),i.est||'','',i.com||'']);
   });
  });
 });
 /* ---------- hoja de conteo, en página aparte ---------- */
 d.addPage();
 encabezadoPagina();
 const X0=MX+13.4,LBL=31.3,DESC=93.4,CN=18,PC=18;
 const cnt={};EST.forEach(e=>cnt[e]=0);
 list.forEach(i=>{const e=String(i.est||'').toUpperCase();cnt[e]=(cnt[e]||0)+1});
 const tot=list.length;
 let cy=28;
 ESTORD.forEach(e=>{
  celda(X0,cy,LBL,5.8,e,{fill:ESTFILLCNT[e],size:6.8});
  celda(X0+LBL,cy,DESC,5.8,ESTDESC[e]||'',{align:'left',size:6.8});
  celda(X0+LBL+DESC,cy,CN,5.8,String(cnt[e]||0),{align:'right',size:6.8});
  celda(X0+LBL+DESC+CN,cy,PC,5.8,(tot?Math.round((cnt[e]||0)/tot*100):0)+'%',{align:'right',size:6.8});
  cy+=5.8;
 });
 celda(X0,cy,LBL,5.8,'',{});
 celda(X0+LBL,cy,DESC,5.8,'TOTAL',{align:'right',bold:true,size:6.8});
 celda(X0+LBL+DESC,cy,CN,5.8,String(tot),{align:'right',bold:true,size:6.8});
 celda(X0+LBL+DESC+CN,cy,PC,5.8,(tot?'100%':'0%'),{align:'right',bold:true,size:6.8});
 const N=d.getNumberOfPages();
 for(let i=1;i<=N;i++){d.setPage(i);pie(i,N)}
 d.save('punch-list-'+nombreArchivo(p.name)+'-'+fechaHoyISO()+'.pdf');
 toast('PDF listo');
}

function serialFecha(iso){const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(iso);if(!m)return null;
 return (Date.UTC(+m[1],+m[2]-1,+m[3])-Date.UTC(1899,11,30))/86400000}
function nombreArchivo(s){return (s||'proyecto').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^\w\-]+/g,'-').replace(/^-+|-+$/g,'').slice(0,40)}
function descargar(blob,nombre){
 const a=document.createElement('a');
 a.href=URL.createObjectURL(blob);a.download=nombre;
 document.body.appendChild(a);a.click();
 setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1500);
}

/* ---------- respaldo (.json) ---------- */
const BK_APP='guindi-punchlist', BK_V=1;
function backupObj(){
 return{app:BK_APP,version:BK_V,exportado:new Date().toISOString(),
  proyectoActivo:curP||null,
  proyectos:S.projects.map(p=>({id:p.id,name:p.name||'',sub:p.sub||'',
   areas:(p.areas||[]).map(a=>({g:a.g||'',a:a.a||''}))})),
  detalles:S.items.map(i=>({id:i.id,proyecto:i.proj,ts:i.ts,semana:i.sem,grupo:i.g||'',area:i.area||'',
   descripcion:i.desc||'',contratista:i.contr||'',inicio:i.ini||'',termino:i.fin||'',estatus:i.est||'PENDIENTE',comentario:i.com||''}))};
}
function exportBackup(){
 descargar(new Blob([JSON.stringify(backupObj(),null,1)],{type:'application/json'}),
  'respaldo-punch-list-'+fechaHoyISO()+'.json');
 toast('Respaldo guardado');
}
const ESFECHA=/^\d{4}-\d{2}-\d{2}$/;
function txt(v){return typeof v==='string'?v:(v==null?'':String(v))}
function limpiarImport(d){
 if(!d||typeof d!=='object')return null;
 const pj=Array.isArray(d.proyectos)?d.proyectos:(Array.isArray(d.projects)?d.projects:null);
 const dt=Array.isArray(d.detalles)?d.detalles:(Array.isArray(d.items)?d.items:null);
 if(!pj||!dt)return null;
 const out={projects:[],items:[]},ids={};
 pj.forEach((p,k)=>{
  if(!p||typeof p!=='object')return;
  const name=txt(p.name).trim();if(!name)return;
  let id=txt(p.id).trim();
  if(!id||ids[id])id='p_imp'+k.toString(36)+Date.now().toString(36).slice(-4);
  ids[id]=1;
  const areas=[];
  (Array.isArray(p.areas)?p.areas:[]).forEach(a=>{
   if(typeof a==='string'){const t=a.trim();if(t)areas.push({g:'',a:t});return}
   if(!a||typeof a!=='object')return;
   const nom=txt(a.a).trim();if(!nom)return;
   areas.push({g:txt(a.g).trim(),a:nom});
  });
  out.projects.push({id:id,name:name,sub:txt(p.sub).trim(),areas:areas});
 });
 if(!out.projects.length)return null;
 dt.forEach((i,k)=>{
  if(!i||typeof i!=='object')return;
  const desc=txt(i.descripcion!==undefined?i.descripcion:i.desc).trim();if(!desc)return;
  let pid=txt(i.proyecto!==undefined?i.proyecto:i.proj).trim();
  if(!ids[pid])pid=out.projects[0].id;
  const est=EST.indexOf(txt(i.estatus||i.est).trim())>=0?txt(i.estatus||i.est).trim():'PENDIENTE';
  const sem=Math.max(0,parseInt(i.semana!==undefined?i.semana:i.sem,10)||0);
  const f1=txt(i.inicio!==undefined?i.inicio:i.ini).trim(), f2=txt(i.termino!==undefined?i.termino:i.fin).trim();
  out.items.push({id:txt(i.id).trim()||('i_imp'+k.toString(36)+Date.now().toString(36).slice(-4)),
   proj:pid,ts:parseInt(i.ts,10)||(Date.now()+k),sem:sem,
   g:txt(i.grupo!==undefined?i.grupo:i.g).trim(),area:txt(i.area).trim(),desc:desc,
   contr:txt(i.contratista!==undefined?i.contratista:i.contr).trim(),
   ini:ESFECHA.test(f1)?f1:'',fin:ESFECHA.test(f2)?f2:'',est:est,
   com:txt(i.comentario!==undefined?i.comentario:i.com).trim()});
 });
 return out;
}
function importarArchivo(file){
 const fr=new FileReader();
 fr.onload=()=>{
  let d=null;
  try{d=JSON.parse(String(fr.result))}catch(e){alert('No se pudo leer el archivo. Tiene que ser un respaldo .json de la punch list.');return}
  const s=limpiarImport(d);
  if(!s){alert('Ese archivo no es un respaldo de la punch list.');return}
  const np=s.projects.length,ni=s.items.length;
  if(!confirm('Esto reemplaza TODO lo que hay ahora en este teléfono.\n\nEl respaldo trae '+np+(np===1?' proyecto':' proyectos')+' y '+ni+(ni===1?' detalle':' detalles')+'.\n\n¿Continuar?'))return;
  S=s;
  curP=(d.proyectoActivo&&s.projects.some(p=>p.id===d.proyectoActivo))?d.proyectoActivo:s.projects[0].id;
  localStorage.setItem(PKEY,curP);
  save();filt=null;fW=null;fC=null;pmRender();render();toast('Respaldo cargado: '+np+' proyecto(s), '+ni+' detalle(s)');
 };
 fr.onerror=()=>alert('No se pudo leer el archivo.');
 fr.readAsText(file);
}

/* ---------- eventos ---------- */
$('tabs').addEventListener('click',e=>{const b=e.target.closest('button');if(b)setVista(b.dataset.v)});
$('counts').addEventListener('click',e=>{const b=e.target.closest('[data-f]');if(!b)return;estAbierto=null;filt=b.dataset.f||null;render()});
$('fWeek').addEventListener('change',e=>{estAbierto=null;fW=e.target.value===''?null:parseInt(e.target.value,10);render()});
$('fContr').addEventListener('change',e=>{estAbierto=null;fC=e.target.value||null;render()});
$('selProj').addEventListener('change',e=>{estAbierto=null;curP=e.target.value;localStorage.setItem(PKEY,curP);fW=null;fC=null;render()});
$('toast').addEventListener('click',e=>{const b=e.target.closest('[data-tundo]');if(b)deshacerHecho(b.dataset.tundo)});
$('list').addEventListener('click',e=>{
 const vb=e.target.closest('[data-v]');
 if(vb){if(vb.dataset.v==='tpl')plantillaB301();else{$('pm').classList.add('on');pmRender();pmForm(null)}return}
 const bd=e.target.closest('[data-done]');
 if(bd){marcarHecho(bd.dataset.done);return}
 const be=e.target.closest('[data-estbtn]');
 if(be){const id=be.dataset.estbtn;estAbierto=(estAbierto===id?null:id);render();return}
 const bs=e.target.closest('[data-setest]');
 if(bs){setEstado(bs.dataset.setest,bs.dataset.st);return}
 const bu=e.target.closest('[data-undo]');
 if(bu){deshacerHecho(bu.dataset.undo);return}
 const it=e.target.closest('.it');if(it&&it.dataset.id)peOpen(it.dataset.id)});
$('bAdd').onclick=()=>peOpen(null);
$('bExp').onclick=()=>{
 const p=proj(),n=p?its().length:0;
 $('exNote').textContent=p?('Se exporta el proyecto completo: '+n+(n===1?' detalle':' detalles')+' de '+(p.name||'')+'. Los filtros de la pantalla no cambian lo que se exporta.'):'Todavía no hay proyecto que exportar.';
 $('ex').classList.add('on');
};
$('exClose').onclick=()=>$('ex').classList.remove('on');
$('exXlsx').onclick=()=>{$('ex').classList.remove('on');exportXlsx().catch(e=>alert('No se pudo generar el Excel: '+e.message))};
$('exPdf').onclick=()=>{$('ex').classList.remove('on');exportPdf().catch(e=>alert('No se pudo generar el PDF: '+e.message))};
$('exBk').onclick=()=>{if(!S.projects.length&&!S.items.length){alert('Todavía no hay nada que respaldar.');return}exportBackup()};
$('exBkIn').onclick=()=>$('bkFile').click();
$('bkFile').addEventListener('change',e=>{const f=e.target.files&&e.target.files[0];if(f)importarArchivo(f);e.target.value=''});
$('pmTpl').onclick=plantillaB301;
$('peSave').onclick=peSave;
$('peDelete').onclick=peDel;
$('btnProj').onclick=()=>{$('pm').classList.add('on');pmRender()};
$('pmClose').onclick=()=>{$('pm').classList.remove('on');render()};
$('pmNew').onclick=()=>pmForm(null);
$('pmAreas').addEventListener('input',pmPrev);
$('pmSave').onclick=pmSave;
$('pmDel').onclick=pmDel;
$('pmList').addEventListener('click',e=>{
 const b=e.target.closest('button');if(!b)return;
 if(b.dataset.e)pmForm(b.dataset.e);
 else if(b.dataset.s){curP=b.dataset.s;localStorage.setItem(PKEY,curP);$('pm').classList.remove('on');fW=null;fC=null;render();toast('Proyecto: '+proj().name)}
});
document.addEventListener('keydown',e=>{if(e.key==='Escape'){['pe','ex','pm'].forEach(id=>$(id).classList.remove('on'));if(estAbierto){estAbierto=null;render()}}});

/* ---------- arranque ---------- */
loadUltA();S=load();
render();setVista('contr');
if('serviceWorker' in navigator){window.addEventListener('load',()=>{navigator.serviceWorker.register('sw.js').catch(()=>{})})}
})();
