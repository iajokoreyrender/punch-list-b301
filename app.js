/* ============================================================
   Punch list · GUINDI Arquitectos
   App independiente. Datos en el propio teléfono (localStorage).
   Sin servidor, sin cuentas. Exporta Excel y PDF.
   ============================================================ */
(function(){
'use strict';

/* ---------- constantes ---------- */
const KEY='guindi.punchlist.v1', PKEY='guindi.punchlist.proj';
const EST=['PENDIENTE','EN PROCESO','TERMINADO','COTIZACION','COMPRA','DEFINICION'];
const ESTCOL={PENDIENTE:['#fef3c7','#92400e'],'EN PROCESO':['#dbeafe','#1d4ed8'],TERMINADO:['#dcfce7','#15803d'],COTIZACION:['#ede9fe','#6d28d9'],COMPRA:['#ccfbf1','#0f766e'],DEFINICION:['#e2e8f0','#475569']};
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
let peId=null,pmId=null,logoData=null;

const $=id=>document.getElementById(id);
const esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const p2=n=>String(n).padStart(2,'0');
const rgb=h=>[parseInt(h.slice(1,3),16),parseInt(h.slice(3,5),16),parseInt(h.slice(5,7),16)];
const hoy=new Date();

function toast(t){const el=$('toast');el.textContent=t;el.classList.add('on');clearTimeout(el._t);el._t=setTimeout(()=>el.classList.remove('on'),2400)}
function fCorta(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?((+m[3])+' '+MES3[(+m[2])-1]):s}
function fLarga(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?((+m[3])+' de '+MESL3[(+m[2])-1]+' del '+m[1]):s}
function fNum(s){if(!s)return '';const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);return m?(p2(+m[3])+'/'+p2(+m[2])+'/'+m[1]):s}
function diasDesde(s){if(!s)return null;const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);if(!m)return null;
 const d=new Date(+m[1],+m[2]-1,+m[3]);const h=new Date(hoy.getFullYear(),hoy.getMonth(),hoy.getDate());
 return Math.round((h-d)/86400000)}
function fechaHoyISO(){return hoy.getFullYear()+'-'+p2(hoy.getMonth()+1)+'-'+p2(hoy.getDate())}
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
function setVista(v){vista=v;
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
 EST.forEach(e=>{if(!cnt[e]&&filt!==e)return;const c=ESTCOL[e];
  h+='<button class="chip'+(filt===e?' on':'')+'" data-f="'+e+'" style="background:'+c[0]+';color:'+c[1]+'">'+e+' <b>'+cnt[e]+'</b></button>'});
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
    const etq={'PENDIENTE':'pend.','EN PROCESO':'proceso','TERMINADO':'term.','COTIZACION':'cotiz.','COMPRA':'compra','DEFINICION':'def.'}[e];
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
 }else{
  const pp=proj();
  items=items.slice().sort((a,b)=>(a.sem-b.sem)||(aord(pp,a)-aord(pp,b))||(estOrd(a.est)-estOrd(b.est))||(a.ts-b.ts));
  let lw=null,la=null;
  items.forEach(i=>{
   if(i.sem!==lw){lw=i.sem;la=null;const n=items.filter(x=>x.sem===i.sem).length;
    out+='<div class="grp wk"><div class="n">SEMANA '+i.sem+'</div><div class="s">'+n+(n===1?' detalle':' detalles')+'</div></div>'}
   const k=(i.g||'')+'|'+i.area;
   if(k!==la){la=k;const n=items.filter(x=>x.sem===i.sem&&((x.g||'')+'|'+x.area)===k).length;
    out+='<div class="grp ar"><div class="n">'+esc(gTxt(i))+'</div><div class="s">'+n+'</div></div>'}
   out+=card(i,false)});
 }
 box.innerHTML=out;
}
function card(i,conArea){
 const c=ESTCOL[i.est]||['#e2e8f0','#475569'];
 const fechas=(i.ini?'Inicio '+fCorta(i.ini):'')+(i.fin?' · Término '+fCorta(i.fin):'');
 return '<div class="it" data-id="'+i.id+'">'+
  '<div class="d">'+esc(i.desc)+'</div>'+
  '<div class="m"><span class="pill" style="background:'+c[0]+';color:'+c[1]+'">'+i.est+'</span>'+
   (vista!=='contr'&&i.contr?'<span class="who">'+esc(i.contr)+'</span>':'')+
   '<span>Sem '+i.sem+'</span>'+
   (conArea?'<span>'+esc(gTxt(i))+'</span>':'')+
   (fechas?'<span>'+fechas+'</span>':'')+'</div>'+
  (i.com?'<div class="c">'+esc(i.com)+'</div>':'')+'</div>';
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
 fillAreas($('peArea'),p.areas,it?p.areas.findIndex(a=>a.a===it.area&&(a.g||'')===(it.g||'')):0);
 $('peSem').value=it?it.sem:(S.items.filter(i=>i.proj===curP).map(i=>i.sem).sort((a,b)=>b-a)[0]||1);
 $('peDesc').value=it?it.desc:'';
 $('peContr').value=it?(it.contr||''):'';
 $('peIni').value=it?(it.ini||''):'';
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
 if(!it){it={id:'i_'+Date.now().toString(36)+Math.random().toString(36).slice(2,5),proj:curP,ts:Date.now()};S.items.push(it)}
 it.sem=sem;it.g=a.g||'';it.area=a.a;it.desc=desc;it.contr=$('peContr').value.trim();
 it.ini=$('peIni').value;it.fin=$('peFin').value;it.est=$('peEst').value;it.com=$('peCom').value.trim();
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
 const ws=wb.addWorksheet('Punch List',{
  pageSetup:{paperSize:1,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.5,bottom:.5,header:.2,footer:.2}},
  views:[{state:'frozen',ySplit:5}]
 });
 ws.columns=[{width:10},{width:27},{width:62},{width:23},{width:13},{width:13},{width:15},{width:42}];
 const AZ='FF1F3A5F',GRIS='FFE8EDF3',BORDE='FFD8DDE3';
 const thin={style:'thin',color:{argb:BORDE}};
 const bordes={top:thin,left:thin,bottom:thin,right:thin};
 ws.mergeCells('A1:H1');
 const t1=ws.getCell('A1');
 t1.value='LISTA DE DETALLES';t1.font={bold:true,size:16,color:{argb:AZ}};t1.alignment={horizontal:'center',vertical:'middle'};
 ws.getRow(1).height=34;
 ws.mergeCells('A2:B2');ws.getCell('A2').value='PROYECTO:';ws.getCell('A2').font={bold:true,size:11};
 ws.mergeCells('C2:E2');ws.getCell('C2').value=p.name||'';ws.getCell('C2').font={bold:true,size:12,color:{argb:AZ}};
 ws.mergeCells('A3:B3');ws.getCell('A3').value='CONTRATISTA GENERAL';ws.getCell('A3').font={bold:true,size:11};
 ws.mergeCells('C3:E3');ws.getCell('C3').value='GUINDI ARQUITECTOS';ws.getCell('C3').font={bold:true,size:11};
 ws.mergeCells('G2:H2');ws.getCell('G2').value='Emitido: '+fNum(fechaHoyISO());ws.getCell('G2').alignment={horizontal:'right'};
 ws.getCell('G2').font={size:9,color:{argb:'FF6B7280'}};
 ws.mergeCells('G3:H3');ws.getCell('G3').value='Detalles: '+list.length;ws.getCell('G3').alignment={horizontal:'right'};
 ws.getCell('G3').font={size:9,color:{argb:'FF6B7280'}};
 ws.getRow(4).height=6;
 const HDR=['SEMANA','ÁREA','DESCRIPCIÓN','CONTRATISTA','FECHA INICIO','FECHA TÉRMINO','ESTATUS','COMENTARIO'];
 const hr=ws.getRow(5);hr.height=22;
 HDR.forEach((h,k)=>{const c=hr.getCell(k+1);c.value=h;
  c.font={bold:true,size:10,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:AZ}};
  c.alignment={horizontal:'center',vertical:'middle'};c.border=bordes});
 ws.autoFilter={from:{row:5,column:1},to:{row:5,column:8}};
 let r=6,lw=null,la=null;
 list.forEach(i=>{
  if(i.sem!==lw){lw=i.sem;la=null;
   ws.mergeCells(r,1,r,8);
   const c=ws.getCell(r,1);
   const n=list.filter(x=>x.sem===i.sem).length;
   c.value='SEMANA '+i.sem+'   ·   '+n+(n===1?' detalle':' detalles');
   c.font={bold:true,size:10,color:{argb:'FFFFFFFF'}};
   c.fill={type:'pattern',pattern:'solid',fgColor:{argb:AZ}};
   c.alignment={vertical:'middle'};ws.getRow(r).height=18;r++}
  const k=(i.g||'')+'|'+i.area;
  if(k!==la){la=k;
   ws.mergeCells(r,1,r,8);
   const c=ws.getCell(r,1);
   c.value=gTxt(i).toUpperCase();
   c.font={bold:true,size:9.5,color:{argb:AZ}};
   c.fill={type:'pattern',pattern:'solid',fgColor:{argb:GRIS}};
   c.alignment={vertical:'middle'};ws.getRow(r).height=16;r++}
  const row=ws.getRow(r);
  const vals=[i.sem,aLab({g:i.g,a:i.area}),i.desc||'',i.contr||'',i.ini||null,i.fin||null,i.est,i.com||''];
  vals.forEach((v,c2)=>{
   const cell=row.getCell(c2+1);
   if(c2===4||c2===5){
    if(v){cell.value=serialFecha(v);cell.numFmt='dd/mm/yyyy';cell.alignment={horizontal:'center'}}
    else cell.value='';
   }else{
    cell.value=(v==null?'':v);
   }
   cell.font={size:9.5,bold:(c2===6),color:{argb:c2===2?'FF1B2430':'FF3C4859'}};
   cell.alignment=Object.assign({vertical:'middle',wrapText:(c2===2||c2===7)},(c2===0||c2===6)?{horizontal:'center'}:{});
   cell.border=bordes;
  });
  const lx=(t,w)=>Math.max(1,Math.ceil(String(t||'').length/(w*1.05)));
  row.height=Math.max(15,13.2*Math.max(lx(i.desc,62),lx(i.com,42),lx(i.contr,23))+3.5);
  r++;
 });
 try{
  const url=await logoURL();
  const id=wb.addImage({base64:url.split(',')[1],extension:'png'});
  ws.addImage(id,{tl:{col:0.25,row:0.25},ext:{width:118,height:118*(222/880)}});
 }catch(e){console.warn('logo',e)}
 const cs=wb.addWorksheet('Conteo por estatus',{pageSetup:{paperSize:1,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0}});
 cs.columns=[{width:22},{width:12},{width:3},{width:28},{width:13},{width:13},{width:13},{width:13},{width:13},{width:13},{width:12}];
 cs.mergeCells('A1:B1');
 const ct=cs.getCell('A1');ct.value='CONTEO POR ESTATUS';ct.font={bold:true,size:14,color:{argb:AZ}};
 cs.getCell('A3').value='ESTATUS';cs.getCell('B3').value='DETALLES';
 ['A3','B3'].forEach(a=>{const c=cs.getCell(a);c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:AZ}};c.alignment={horizontal:'center'}});
 EST.forEach((e,k)=>{
  const rr=4+k;
  cs.getCell('A'+rr).value=e;
  cs.getCell('B'+rr).value={formula:'COUNTIF(\'Punch List\'!$G:$G,A'+rr+')'};
  cs.getCell('B'+rr).alignment={horizontal:'center'};
 });
 cs.getCell('A10').value='SUMA TOTAL';cs.getCell('A10').font={bold:true};
 cs.getCell('B10').value={formula:'SUM(B4:B9)'};cs.getCell('B10').font={bold:true};cs.getCell('B10').alignment={horizontal:'center'};
 cs.getCell('A10').fill={type:'pattern',pattern:'solid',fgColor:{argb:GRIS}};
 cs.getCell('B10').fill={type:'pattern',pattern:'solid',fgColor:{argb:GRIS}};
 const ctr=porContratista(list);
 const heads=['CONTRATISTA','PENDIENTE','EN PROCESO','COTIZACION','COMPRA','DEFINICION','TERMINADO','TOTAL'];
 const cols=['D','E','F','G','H','I','J','K'];
 cols.forEach((a,k)=>{const c=cs.getCell(a+'3');c.value=heads[k];
  c.font={bold:true,size:9,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:AZ}};
  c.alignment={horizontal:'center',vertical:'middle',wrapText:true}});
 cs.getRow(3).height=28;
 ctr.forEach((c,k)=>{
  const rr=4+k;
  cs.getCell('D'+rr).value=c.name;
  ['PENDIENTE','EN PROCESO','COTIZACION','COMPRA','DEFINICION','TERMINADO'].forEach((e,j)=>{
   const col=cols[1+j];
   cs.getCell(col+rr).value={formula:'COUNTIFS(\'Punch List\'!$D:$D,$D'+rr+',\'Punch List\'!$G:$G,'+col+'$3)'};
   cs.getCell(col+rr).alignment={horizontal:'center'};
  });
  cs.getCell('K'+rr).value={formula:'SUM(E'+rr+':J'+rr+')'};
  cs.getCell('K'+rr).font={bold:true};cs.getCell('K'+rr).alignment={horizontal:'center'};
 });
 const buf=await wb.xlsx.writeBuffer();
 descargar(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),
  'punch-list-'+nombreArchivo(p.name)+'-'+fechaHoyISO()+'.xlsx');
 toast('Excel listo');
}

/* ---------- PDF ---------- */
async function exportPdf(){
 const p=proj();
 if(!p){alert('Primero crea un proyecto.');return}
 const list=listaOrdenada();
 if(!list.length){alert('No hay detalles que exportar.');return}
 toast('Armando el PDF…');
 await loadScript('vendor/jspdf.umd.min.js');
 const J=(window.jspdf||{}).jsPDF;
 if(!J)throw new Error('No se pudo cargar el generador de PDF');
 const logo=await logoURL().catch(()=>null);
 const d=new J({unit:'mm',format:'letter',orientation:'landscape'});
 const PW=279.4,PH=215.9,M=12,BOT=PH-15;
 const COLS=[['SEMANA',15],['ÁREA',31],['DESCRIPCIÓN',69],['CONTRATISTA',26],['INICIO',17],['TÉRMINO',17],['ESTATUS',22],['COMENTARIO',58.4]];
 const TW=COLS.reduce((s,c)=>s+c[1],0);
 let y=0;
 function header(){
  d.setFillColor(255,255,255);d.rect(0,0,PW,27,'F');
  if(logo){try{d.addImage(logo,'PNG',M,8,32,32*(222/880))}catch(e){}}
  d.setTextColor(AZUL[0],AZUL[1],AZUL[2]);d.setFont('helvetica','bold');d.setFontSize(13);
  d.text('LISTA DE DETALLES',PW/2,13.5,{align:'center'});
  d.setFont('helvetica','normal');d.setFontSize(8.4);d.setTextColor(93,93,93);
  d.text('PROYECTO: '+(p.name||'').toUpperCase(),PW/2,19,{align:'center'});
  d.text('CONTRATISTA GENERAL: GUINDI ARQUITECTOS',PW/2,23.2,{align:'center'});
  d.setFontSize(7.4);d.setTextColor(120);
  d.text('Emitido: '+fLarga(fechaHoyISO()),PW-M,13,{align:'right'});
  d.text('Detalles: '+list.length,PW-M,17.4,{align:'right'});
  d.setDrawColor(AZUL[0],AZUL[1],AZUL[2]);d.setLineWidth(.7);d.line(M,27.4,PW-M,27.4);
  y=33;
 }
 function colHead(){
  d.setFillColor(AZUL[0],AZUL[1],AZUL[2]);d.rect(M,y,TW,7,'F');
  d.setTextColor(255,255,255);d.setFont('helvetica','bold');d.setFontSize(6.4);
  let x=M;COLS.forEach(c=>{d.text(c[0],x+2,y+4.6,{charSpace:.2});x+=c[1]});
  y+=7;
 }
 let curWk=null,curWkCount=0,needWk=false;
 function barraSemana(n,count){
  d.setFillColor(AZUL[0],AZUL[1],AZUL[2]);d.rect(M,y,TW,6.6,'F');
  d.setTextColor(255,255,255);d.setFont('helvetica','bold');d.setFontSize(8.2);
  d.text('SEMANA '+n,M+2,y+4.6);
  d.setFont('helvetica','normal');d.setFontSize(7);
  d.text(count+(count===1?' detalle':' detalles'),M+TW-4,y+4.6,{align:'right'});
  y+=6.6;
 }
 function salto(h){if(y+h>BOT){d.addPage();header();colHead();needWk=true}}
 function semana(n,count){
  curWk=n;curWkCount=count;needWk=false;
  salto(9);
  barraSemana(n,count);
 }
 function areaRow(i,count){
  salto(15);
  if(needWk){needWk=false;barraSemana(curWk,curWkCount)}
  d.setFillColor(232,237,243);d.rect(M,y,TW,6,'F');
  d.setFont('helvetica','bold');d.setFontSize(7.6);d.setTextColor(60,70,85);
  d.text(gTxt(i).toUpperCase(),M+3,y+4.2);
  d.setFont('helvetica','normal');d.setFontSize(6.6);d.setTextColor(140);
  d.text(String(count),M+TW-2,y+4.2,{align:'right'});
  y+=6;
 }
 function fila(i){
  const vals=[String(i.sem),aLab({g:i.g,a:i.area}),i.desc||'',i.contr||'',fCorta(i.ini),fCorta(i.fin),i.est,i.com||''];
  d.setFont('helvetica','normal');d.setFontSize(7);
  const lines=vals.map((t,k)=>d.splitTextToSize(String(t),COLS[k][1]-3.6));
  const nl=Math.max.apply(null,lines.map(l=>l.length).concat([1]));
  const rh=Math.max(5.4,nl*3.05+2.3);
  if(y+rh>BOT){d.addPage();header();colHead();needWk=true}
  if(needWk){needWk=false;barraSemana(curWk,curWkCount)}
  d.setDrawColor(228,232,237);d.setLineWidth(.2);d.line(M,y+rh,PW-M,y+rh);
  let x=M;
  vals.forEach((t,k)=>{
   const w=COLS[k][1];
   if(k===6){
    const c=ESTCOL[t]||['#e2e8f0','#475569'];
    d.setFillColor.apply(d,rgb(c[0]));d.rect(x+1,y+.9,w-2,rh-1.8,'F');
    d.setFont('helvetica','bold');d.setFontSize(6.1);d.setTextColor.apply(d,rgb(c[1]));
    d.text(t,x+2,y+rh/2+1.1);
   }else{
    d.setFont('helvetica','normal');d.setFontSize(k===7?6.4:7);d.setTextColor(k===2?30:93);
    d.text(lines[k],x+1.8,y+3.6);
   }
   x+=w;
  });
  y+=rh;
 }
 header();colHead();
 let lw=null,la=null;
 list.forEach(i=>{
  if(i.sem!==lw){lw=i.sem;la=null;semana(i.sem,list.filter(x=>x.sem===i.sem).length)}
  const k=(i.g||'')+'|'+i.area;
  if(k!==la){la=k;areaRow(i,list.filter(x=>x.sem===i.sem&&((x.g||'')+'|'+x.area)===k).length)}
  fila(i);
 });
 d.addPage();header();
 const cnt={};EST.forEach(e=>cnt[e]=0);list.forEach(i=>cnt[i.est]=(cnt[i.est]||0)+1);
 d.setFont('helvetica','bold');d.setFontSize(11);d.setTextColor(AZUL[0],AZUL[1],AZUL[2]);
 d.text('CONTEO POR ESTATUS',M,38);
 let yy=44;
 d.setFillColor(AZUL[0],AZUL[1],AZUL[2]);d.rect(M,yy,110,7.5,'F');
 d.setTextColor(255,255,255);d.setFontSize(7);d.text('ESTATUS',M+2.5,yy+4.9);d.text('DETALLES',M+108,yy+4.9,{align:'right'});
 yy+=7.5;
 EST.concat(['TOTAL']).forEach(e=>{
  const esTotal=e==='TOTAL',n=esTotal?list.length:cnt[e];
  d.setFillColor(esTotal?232:255,esTotal?237:255,esTotal?243:255);
  d.rect(M,yy,110,6.6,'F');
  d.setDrawColor(228,232,237);d.setLineWidth(.2);d.line(M,yy+6.6,M+110,yy+6.6);
  if(!esTotal&&ESTCOL[e]){d.setFillColor.apply(d,rgb(ESTCOL[e][0]));d.rect(M+2,yy+1.6,3.4,3.4,'F')}
  d.setFont('helvetica','bold');d.setFontSize(7.4);
  if(esTotal)d.setTextColor(AZUL[0],AZUL[1],AZUL[2]);else d.setTextColor(60,70,85);
  d.text(e,M+7.5,yy+4.5);
  d.text(String(n),M+108,yy+4.5,{align:'right'});
  yy+=6.6;
 });
 const ctr=porContratista(list);
 const X=M+118,CW=[50,10,11,10,12,10,12,11];
 const CHEADS=['CONTRATISTA','PEND','PROC','COT','COMP','DEF','TERM','TOTAL'];
 function cHead(cy){
  d.setFillColor(AZUL[0],AZUL[1],AZUL[2]);d.rect(X,cy,CW.reduce((a,b)=>a+b,0),7.5,'F');
  d.setTextColor(255,255,255);d.setFont('helvetica','bold');d.setFontSize(5.9);
  let xx=X;
  CHEADS.forEach((h,k)=>{if(k===0)d.text(h,xx+2,cy+4.9);else d.text(h,xx+CW[k]-1,cy+4.9,{align:'right'});xx+=CW[k]});
  return cy+7.5;
 }
 d.setFont('helvetica','bold');d.setFontSize(11);d.setTextColor(AZUL[0],AZUL[1],AZUL[2]);
 d.text('POR CONTRATISTA',X,38);
 let cy=cHead(44);
 ctr.forEach(c=>{
  if(cy>BOT-4){d.addPage();header();cy=cHead(44)}
  d.setDrawColor(228,232,237);d.setLineWidth(.2);d.line(X,cy+6,X+CW.reduce((a,b)=>a+b,0),cy+6);
  d.setFont('helvetica','bold');d.setFontSize(6.8);d.setTextColor(60,70,85);
  d.text(d.splitTextToSize(c.name,CW[0]-4).slice(0,1),X+2,cy+4.4);
  const nums=[c.c.PENDIENTE,c.c['EN PROCESO'],c.c.COTIZACION,c.c.COMPRA,c.c.DEFINICION,c.c.TERMINADO,c.total];
  let xx=X+CW[0];
  nums.forEach((n,k)=>{d.setFont('helvetica',k===6?'bold':'normal');
   d.text(String(n),xx+CW[1+k]-1,cy+4.4,{align:'right'});xx+=CW[1+k]});
  cy+=6;
 });
 const N=d.getNumberOfPages();
 for(let i=1;i<=N;i++){
  d.setPage(i);
  d.setDrawColor(205,210,216);d.setLineWidth(.2);d.line(M,PH-9.5,PW-M,PH-9.5);
  d.setFont('helvetica','normal');d.setFontSize(7);d.setTextColor(130);
  d.text('GUINDI ARQUITECTOS · '+(p.name||''),M,PH-5.6);
  d.text('Página '+i+' de '+N,PW-M,PH-5.6,{align:'right'});
 }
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
$('counts').addEventListener('click',e=>{const b=e.target.closest('[data-f]');if(!b)return;filt=b.dataset.f||null;render()});
$('fWeek').addEventListener('change',e=>{fW=e.target.value===''?null:parseInt(e.target.value,10);render()});
$('fContr').addEventListener('change',e=>{fC=e.target.value||null;render()});
$('selProj').addEventListener('change',e=>{curP=e.target.value;localStorage.setItem(PKEY,curP);fW=null;fC=null;render()});
$('list').addEventListener('click',e=>{
 const vb=e.target.closest('[data-v]');
 if(vb){if(vb.dataset.v==='tpl')plantillaB301();else{$('pm').classList.add('on');pmRender();pmForm(null)}return}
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
document.addEventListener('keydown',e=>{if(e.key==='Escape'){['pe','ex','pm'].forEach(id=>$(id).classList.remove('on'))}});

/* ---------- arranque ---------- */
S=load();
render();setVista('contr');
if('serviceWorker' in navigator){window.addEventListener('load',()=>{navigator.serviceWorker.register('sw.js').catch(()=>{})})}
})();
