import React,{useState,useRef,useEffect} from 'react';
import htm from 'htm';
import ExcelJS from 'exceljs/dist/exceljs.min.js';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {createClient} from '@supabase/supabase-js';

pdfjsLib.GlobalWorkerOptions.workerSrc=pdfWorker;
const html=htm.bind(React.createElement);

/* ---- Supabase ---- */
const SB_URL=import.meta.env.VITE_SUPABASE_URL||'https://ywykyfatumkfjwyembqr.supabase.co';
const SB_KEY=import.meta.env.VITE_SUPABASE_ANON_KEY||'sb_publishable_TYpKSrMMdqwh05g7j67VPw_SLRLqeqc';
const sb=createClient(SB_URL,SB_KEY);

const CSS=`*,::before,::after{border-color:#e2e8f0}:root{color-scheme:light}body{background:#f1f5f9;color:#0f172a;font-family:Calibri,'Segoe UI',system-ui,sans-serif;margin:0}@keyframes sp{to{transform:rotate(360deg)}}.spin{animation:sp 1s linear infinite}td,th{font-size:13px}`;

const BLUE='#0054A6',YEL='#FFD100',DARK='#2C4A63',HDR='#2E5E82';
const CONV=['CEIBA','PORVENIR','VILLA BEATRIZ','BRETAÑITA','LAS MERCEDES','JOSEFINA MT','FABLISKA','ARENAL','VIJAGUAL','ANGELES','MARTE','SAN PEDRO','RUBI'];
const ORG=['NARANJITOS','DESPENSA','MANANTIAL','GISELLE BEATRIZ','PLANTACION'];
const ALL=[...CONV,...ORG];
const D=['LUNES','MARTES','MIERCOLES','JUEVES','VIERNES','SABADO','DOMINGO'];
const DL=['LUNES','MARTES','MIÉRCOLES','JUEVES','VIERNES','SÁBADO','DOMINGO'];
const MO=['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
const norm=s=>String(s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase();
const P2=n=>String(n).padStart(2,'0');
const addD=(d,n)=>new Date(d.getTime()+n*864e5);
const fR=d=>`${P2(d.getUTCDate())} ${MO[d.getUTCMonth()]}`;
const fD=d=>`${P2(d.getUTCDate())}/${P2(d.getUTCMonth()+1)}/${d.getUTCFullYear()}`;
const fX=d=>`${d.getUTCDate()}/${d.getUTCMonth()+1}/${d.getUTCFullYear()}`;
const isoW1=y=>{const j=new Date(Date.UTC(y,0,4));return addD(j,-((j.getUTCDay()+6)%7))};
const isoWk=(d,m,y)=>{const dt=new Date(Date.UTC(y,m,d));const day=(dt.getUTCDay()+6)%7;dt.setUTCDate(dt.getUTCDate()-day+3);const w1=new Date(Date.UTC(dt.getUTCFullYear(),0,4));return 1+Math.round(((dt-w1)/864e5-3+(w1.getUTCDay()+6)%7)/7)};
const mkWeeks=(s,count=52,year=null)=>Array.from({length:count},(_,i)=>({n:i+1,start:addD(s,i*7),year:year||addD(s,3).getUTCFullYear()}));
const wl=w=>`SEM ${w.n}: ${fR(w.start)} - ${fR(addD(w.start,6))}`;
const bdg=f=>ORG.includes(f)?'bg-emerald-100 text-emerald-800':'bg-sky-100 text-sky-800';
const fmtN=n=>Number(n||0).toLocaleString('es-CO');
const colLet=n=>{let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s};

const IC={upload:'<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" x2="12" y1="3" y2="15"/>',
download:'<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/>',
plus:'<path d="M5 12h14"/><path d="M12 5v14"/>',pencil:'<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/><path d="m15 5 4 4"/>',x:'<path d="M18 6 6 18"/><path d="m6 6 12 12"/>',
ok:'<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><path d="m9 11 3 3L22 4"/>',
load:'<path d="M21 12a9 9 0 1 1-6.219-8.56"/>',
warn:'<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4"/><path d="M12 17h.01"/>',
trash:'<path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/>'};
const Ic=(n,s=18,c='')=>html`<svg width=${s} height=${s} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" class=${c} dangerouslySetInnerHTML=${{__html:IC[n]}}/>`;

/* ---- Escudo visual contra errores inesperados ---- */
class EB extends React.Component{
  constructor(p){super(p);this.state={err:null}}
  static getDerivedStateFromError(e){return{err:e}}
  render(){
    if(this.state.err)return html`<div class="p-6 m-4 bg-red-50 border border-red-300 rounded-xl text-red-800 text-sm"><b>Se produjo un error en pantalla:</b> ${String(this.state.err.message||this.state.err)} <button class="ml-3 px-3 py-1 rounded bg-red-600 text-white font-bold" onClick=${()=>this.setState({err:null})}>Restaurar vista</button></div>`;
    return this.props.children;
  }
}

/* ---- Filtro estricto de las 18 fincas oficiales de Banasan ---- */
const CN={};ALL.forEach(f=>CN[norm(f)]=f);
const PAT=[...Object.keys(CN).map(k=>[k,CN[k]]),['LA CEIBA','CEIBA'],['VIJAGUAL BUFFER','VIJAGUAL'],['MERCEDES','LAS MERCEDES'],['JOSEFINA MARIA TERESA','JOSEFINA MT'],['JOSEFINA M T','JOSEFINA MT'],['MARIA TERESA','JOSEFINA MT'],['JOSEFINA','JOSEFINA MT'],['GISELLE','GISELLE BEATRIZ'],['LOS ANGELES','ANGELES'],['NARANJITO','NARANJITOS'],['MARTES','MARTE']].sort((a,b)=>b[0].length-a[0].length);
const findF=(t,mt)=>{let s=' '+norm(t).replace(/[._\-–—/]+/g,' ').replace(/\s+/g,' ')+' ';
s=s.replace(/\b(COOMULBANANO|EMPREBANCOOP|BANAFRUCOOP|COOBAMAG|COOBAFRIO|UNIBAN|TECNIBAN)\s+[A-Z0-9]+(?:\s+[A-Z0-9]+)?\b/g,' ')
   .replace(/\bGLORIA\s+MERCEDES\b/g,' ')
   .replace(/\bMERCEDES\s+II\b/g,' ')
   .replace(/\b(?!LA\b)[A-Z0-9]+\s+CEIBA\b/g,' ')
   .replace(/\b[A-Z0-9]+\s+VIJAGUAL\b/g,' ')
   .replace(/\bVIJAGUAL\s+(?!BUFFER\b)[A-Z]{2,}\b/g,' ');
const r=[];for(const [k,f] of PAT){if(k==='MARTES'&&!mt)continue;const re=new RegExp('(?<![A-Z])'+k+'(?![A-Z])','g');if(re.test(s)){s=s.replace(re,' ');if(!r.includes(f))r.push(f)}}return r};

function parseAsp(t){const out=[];let wk=null,dy=null;for(const raw of t.split(/\r?\n/)){const line=norm(raw).replace(/(MERCEDES)\s*-?\s*[A-D](?:\s*[,/&-]\s*[A-D](?![A-Z]))*(?![A-Z])/g,'$1');if(!line.trim())continue;const m=line.match(/SEM(?:ANA)?\s*\.?\s*(\d{1,2})(?!\d)/);if(m){wk=+m[1];dy=null}
const cells=line.split(/[,;\t|]/);
if(m&&cells.length>=4){cells.slice(1,8).forEach((c,i)=>findF(c,true).forEach(f=>out.push([wk,i,f])));continue}
let rest=m?line.replace(m[0],' '):line;
const dm=rest.trim().match(/^(LUNES|MARTES|MIERCOLES|JUEVES|VIERNES|SABADO|DOMINGO)\b/);
if(dm){dy=D.indexOf(dm[1]);rest=rest.trim().slice(dm[0].length)}
if(wk!==null&&dy!==null)findF(rest,false).forEach(f=>out.push([wk,dy,f]))}
return out}

/* ---- PDF e IA ---- */
async function pdfInfo(file,max,img){const pdf=await pdfjsLib.getDocument({data:await file.arrayBuffer()}).promise;const blobs=[];let text='';
for(let i=1;i<=Math.min(pdf.numPages,max);i++){const p=await pdf.getPage(i);const vp=p.getViewport({scale:1});const tc=await p.getTextContent();
const items=tc.items.filter(it=>it.str.trim()).map(it=>{const [vx,vy]=vp.convertToViewportPoint(it.transform[4],it.transform[5]);return {str:it.str,vx,vy}});
const clusterY=(arr,tol)=>{const s=[...arr].sort((a,b)=>a.vy-b.vy);const out=[];for(const it of s){const g=out[out.length-1];if(g&&it.vy-g.yLast<=tol){g.items.push(it);g.yLast=it.vy}else out.push({y0:it.vy,yLast:it.vy,items:[it]})}return out};
text+=clusterY(items,5).map(g=>g.items.sort((a,b)=>a.vx-b.vx).map(x=>x.str).join(' ')).join('\n')+'\n';
if(img){const v=p.getViewport({scale:2.2});const c=document.createElement('canvas');c.width=v.width;c.height=v.height;await p.render({canvasContext:c.getContext('2d'),viewport:v}).promise;blobs.push(await new Promise(r=>c.toBlob(r,'image/png')))}}
return {text,blobs}}

async function shrink(b){try{const bm=await createImageBitmap(b);const k=Math.min(1,2400/Math.max(bm.width,bm.height));const c=document.createElement('canvas');c.width=Math.round(bm.width*k);c.height=Math.round(bm.height*k);const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(bm,0,0,c.width,c.height);return await new Promise(r=>c.toBlob(r,'image/jpeg',0.9))}catch(e){return b}}
const b64=b=>new Promise(r=>{const fr=new FileReader();fr.onload=()=>r(String(fr.result).split(',')[1]);fr.readAsDataURL(b)});

async function ai(prompt,images){try{const imgs=[];for(const b of images||[]){const s=await shrink(b);imgs.push({type:s.type||'image/jpeg',data:await b64(s)})}
const r=await fetch('/api/leer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({prompt,images:imgs})});
const txt=await r.text();let j=null;try{j=JSON.parse(txt)}catch(e){}
if(!r.ok)return {__err:(j&&j.error)||`HTTP ${r.status}`};
if(!j||j.data===undefined)return {__err:'Respuesta inesperada del servidor'};
return j.data}catch(e){return {__err:e.message||'Error de red'}}}

const isImg=f=>/\.(jpe?g|png|webp)$/i.test(f.name)||f.type.startsWith('image/');
const isPdf=f=>/\.pdf$/i.test(f.name);

const aspPrompt=t=>`Analiza con máxima precisión visual estas imágenes de un Programa de Aspersión Semanal de fincas bananeras.
Puede venir en dos formatos:
1) Reporte por empresa fumigadora (columnas FECHA a la izquierda y FINCA a la derecha). Cada fecha aparece en la PRIMERA fila de su bloque y las filas siguientes debajo tienen la celda de FECHA en blanco. Arrastra siempre hacia abajo la última fecha escrita encima hasta que aparezca una nueva fecha.
2) Matriz semanal (columnas SEMANAS, LUNES, MARTES, MIERCOLES, JUEVES, VIERNES, SABADO, DOMINGO).

Responde ÚNICAMENTE un arreglo JSON válido con este esquema exacto:
[{"date":"YYYY-MM-DD","week":51,"day":"MARTES","farm":"NOMBRE EXACTO DE LA CELDA FINCA"}]

Reglas estrictas:
- Si la fila tiene una fecha visible arriba en su bloque (ej: "martes, 15 de diciembre de 2026"), pon "date":"2026-12-15" (ignora "Vigencia"). Si no hay fecha visible, pon "date":null.
- En "day" escribe el día en mayúsculas sin tildes: LUNES, MARTES, MIERCOLES, JUEVES, VIERNES, SABADO o DOMINGO.
- En "farm" copia TEXTUALMENTE el nombre de la celda FINCA sin recortarlo ni abreviarlo.
- No omitas ninguna fila ni inventes datos.${t?'\n\nTexto auxiliar:\n'+t.slice(0,4000):''}`;

/* ---- helpers claves con año ---- */
const isWkKey=k=>/^\d+\|\d+$/.test(k);
const parseKey=k=>{const p=k.split('|').map(Number);return p.length===3?{y:p[0],w:p[1],d:p[2]}:{y:null,w:p[0],d:p[1]}};

/* ---- componentes ---- */
function FL({files}){return html`<ul class="mt-3 space-y-1.5">${files.map(f=>html`<li key=${f.id} class="flex items-start gap-2 text-sm bg-slate-50 border rounded px-2 py-1.5">
<span class=${f.st==='ok'?'text-emerald-600':f.st==='err'?'text-red-600':'text-blue-600'}>${Ic(f.st==='ok'?'ok':f.st==='err'?'warn':'load',18,f.st==='proc'?'spin':'')}</span>
<span class="min-w-0"><b class="break-all">${f.name}</b><br/><span class="text-xs text-slate-500 break-words">${f.note}</span></span></li>`)}</ul>`}
function Drop({title,sub,onFiles,files,children}){const [o,setO]=useState(false);const r=useRef();
return html`<div class="bg-white rounded-xl shadow border border-slate-200 p-5">
<h3 class="font-bold text-lg" style=${{color:BLUE}}>${title}</h3><p class="text-sm text-slate-500 mb-3">${sub}</p>
<div onDragOver=${e=>{e.preventDefault();setO(true)}} onDragLeave=${()=>setO(false)} onDrop=${e=>{e.preventDefault();setO(false);onFiles([...e.dataTransfer.files])}} onClick=${()=>r.current.click()}
class=${'cursor-pointer rounded-lg border-2 border-dashed p-6 text-center flex flex-col items-center gap-1 '+(o?'bg-yellow-50 border-yellow-400':'border-slate-300 hover:border-blue-500')}>
<span style=${{color:BLUE}}>${Ic('upload',30)}</span><b>Arrastra y suelta o haz clic</b><span class="text-xs text-slate-500">JPG · PNG · PDF · TXT · CSV — uno o varios archivos</span></div>
<input ref=${r} type="file" multiple accept=".jpg,.jpeg,.png,.pdf,.txt,.csv,image/*,application/pdf,text/plain,text/csv" class="hidden" onChange=${e=>{onFiles([...e.target.files]);e.target.value=''}}/>
${children}<${FL} files=${files}/></div>`}

export default function App(){
const [tab,setTab]=useState('carga');
const [weeks,setWeeks]=useState([]),[activeYr,setActiveYr]=useState(2026),[numWks,setNumWks]=useState(52),[calendars,setCalendars]=useState({});
const [restr,setRestr]=useState({}),[calF,setCalF]=useState([]),[aspF,setAspF]=useState([]);
const [provs,setProvs]=useState([]),[ap,setAp]=useState(''),[newP,setNewP]=useState(null),[desp,setDesp]=useState({}),[conf,setConf]=useState(0),[edP,setEdP]=useState(null),[delP,setDelP]=useState(false);
const [ocs,setOcs]=useState([]);
const [ocSub,setOcSub]=useState('lista'),[ocType,setOcType]=useState('ORG'),[expOc,setExpOc]=useState({}),[selOc,setSelOc]=useState(''),[rowOcMap,setRowOcMap]=useState({}),[showAllSems,setShowAllSems]=useState(false),[ocForm,setOcForm]=useState({oc:'',finca:'',cant:''}),[ocMsg,setOcMsg]=useState('');
const [flt,setFlt]=useState(''),[onlyB,setOnlyB]=useState(false),[form,setForm]=useState({w:'',d:'0',placa:'',oc:'',factura:'',btos:'',finca:''});
const [err,setErr]=useState(''),[ok,setOk]=useState(''),[toast,setToast]=useState(''),[yr,setYr]=useState(2026);
const upd=(set,id,p)=>set(a=>a.map(x=>x.id===id?{...x,...p}:x));
const applyCal=(startIso,count,y)=>{
  const start=new Date(startIso);
  const ws=mkWeeks(start,count||52,y);
  setWeeks(ws);setActiveYr(y);setNumWks(count||52);
  setCalendars(prev=>({...prev,[y]:{start:start.toISOString(),count:count||52}}));
  const t=Date.now();
  const c=ws.find(w=>t>=w.start.getTime()&&t<w.start.getTime()+7*864e5);
  setForm(f=>({...f,w:String((c||ws[0]).n)}));
};
const delCal=y=>{
  if(!window.confirm(`¿Seguro que quiere borrar el calendario ${y}? Se eliminará toda la información de ese año.`))return;
  const next={...calendars};
  delete next[y];
  setCalendars(next);
  setRestr(r=>{
    const nr={...r};
    Object.keys(nr).forEach(k=>{if(k.startsWith(y+'|')||(y===2026&&isWkKey(k)))delete nr[k]});
    return nr;
  });
  setDesp(s=>{
    const ns={};
    Object.entries(s||{}).forEach(([prov,map])=>{
      const nm={...(map||{})};
      Object.keys(nm).forEach(k=>{if(k.startsWith(y+'|')||(y===2026&&isWkKey(k)))delete nm[k]});
      ns[prov]=nm;
    });
    return ns;
  });
  if(activeYr===y){
    const rem=Object.keys(next).map(Number).sort();
    if(rem.length>0){
      const ny=rem[rem.length-1];
      applyCal(next[ny].start,next[ny].count||52,ny);
    }else{
      setWeeks([]);
    }
  }
  setToast(`Calendario ${y} y su información fueron eliminados.`);
};
const setF=(k,v)=>setForm(f=>({...f,[k]:v}));

/* ---- Sincronización con Supabase ---- */
const [cloud,setCloud]=useState('cargando'),[st,setSt]=useState('cargando'),[tick,setTick]=useState(0);
const just=useRef(false),ready=useRef(false),lastJ=useRef(''),dirty=useRef(false);
const snap=()=>({v:3,cal:weeks.length?weeks[0].start.toISOString():null,activeYr,numWks,calendars,restr,provs:Array.isArray(provs)?provs:[],ap,desp,ocs,conf});
const load=async first=>{try{const {data,error}=await sb.from('estado_banasan').select('datos').eq('id','principal').maybeSingle();
if(error)throw error;
if(data&&data.datos){const d=data.datos;just.current=true;
const y=d.activeYr||(d.cal?addD(new Date(d.cal),3).getUTCFullYear():2026);
const nw=d.numWks||52;
if(d.calendars)setCalendars(d.calendars);
if(d.cal){const ws=mkWeeks(new Date(d.cal),nw,y);setWeeks(ws);setActiveYr(y);setNumWks(nw);if(first){const t=Date.now();const c=ws.find(w=>t>=w.start.getTime()&&t<w.start.getTime()+7*864e5);setForm(f=>({...f,w:String((c||ws[0]).n)}))}}
else setWeeks([]);
setRestr({...(d.restr||{})});
const loadedProvs=Array.isArray(d.provs)?[...d.provs]:[];
const loadedAp=d.ap||loadedProvs[0]||'';
setProvs(loadedProvs);setAp(loadedAp);
setDesp({...(d.desp||{})});
setOcs(Array.isArray(d.ocs)?d.ocs.map(x=>({...x,prov:x.prov||loadedAp||''})):[]);
setConf(d.conf||0)}
else just.current=!ready.current;
ready.current=true;setCloud('listo');setSt('guardado')}
catch(e){if(!ready.current){setCloud('error');setSt('error');setToast('No se pudo leer la nube: '+(e.message||e))}}};
useEffect(()=>{load(true);const f=()=>{if(!dirty.current&&document.visibilityState==='visible')load(false)};
document.addEventListener('visibilitychange',f);window.addEventListener('focus',f);
return()=>{document.removeEventListener('visibilitychange',f);window.removeEventListener('focus',f)}},[]);
useEffect(()=>{if(cloud!=='listo')return;const j=JSON.stringify(snap());
if(just.current){just.current=false;lastJ.current=j;return}
if(j===lastJ.current)return;
dirty.current=true;setSt('guardando');
const t=setTimeout(async()=>{try{const {error}=await sb.from('estado_banasan').upsert({id:'principal',datos:JSON.parse(j)});
if(error)throw error;lastJ.current=j;dirty.current=false;setSt('guardado')}
catch(e){setSt('error');setToast('No se pudo guardar en la nube: '+(e.message||e))}},600);
return()=>clearTimeout(t)},[weeks,activeYr,numWks,calendars,restr,provs,ap,desp,ocs,conf,cloud,tick]);

/* ---- Helpers por año ---- */
const keyFor=(w,d)=>`${activeYr}|${w}|${d}`;
const getRestr=(w,d)=>{const a=restr[`${activeYr}|${w}|${d}`]||[];const old=(activeYr===2026?(restr[`${w}|${d}`]||[]):[]);return [...new Set([...a,...old])]};
const getDesp=(provObj,w,d)=>{const p=provObj||{};const a=p[`${activeYr}|${w}|${d}`]||[];const old=(activeYr===2026?(p[`${w}|${d}`]||[]):[]);return [...a,...old]};
const setRestrDay=(w,d,fn)=>setRestr(r=>{const cur=getRestr(w,d);const next=fn(cur);const c={...r};delete c[`${w}|${d}`];c[`${activeYr}|${w}|${d}`]=next;return c});

const doCal=async fs=>{for(const f of fs){const id=Math.random();setCalF(a=>[...a,{id,name:f.name,st:'proc',note:'Procesando…'}]);
try{let text='',imgs=[];if(isImg(f))imgs=[f];else if(isPdf(f)){const r=await pdfInfo(f,2,true);text=r.text;imgs=r.blobs}else text=await f.text();
const y=+((text+' '+f.name).match(/20\d\d/)||[yr||2026])[0];let start=null,cnt=52,via=`regla ISO del año ${y}`;
const j=await ai(`Este archivo es el Calendario Bananero (semanas de lunes a domingo, puede tener 52 o 53 semanas). Responde SOLO un JSON {"year":2026,"week1Start":"YYYY-MM-DD","totalWeeks":52} con el lunes en que inicia la SEM 1 y si muestra SEM 53 pon "totalWeeks":53.${text?'\n\nTexto:\n'+text.slice(0,6000):''}`,imgs);
if(j&&!j.__err&&j.week1Start){const d=new Date(j.week1Start+'T00:00:00Z');if(!isNaN(d)&&d.getUTCDay()===1){start=d;via='leído con IA';if(j.totalWeeks===53||j.totalWeeks===52)cnt=j.totalWeeks}}
if(!start)start=isoW1(y);
const finalYr=(j&&!j.__err&&j.year)?+j.year:y;
applyCal(start.toISOString(),cnt,finalYr);setYr(finalYr);
upd(setCalF,id,{st:'ok',note:`Año ${finalYr} · ${cnt} semanas habilitadas (${via}). SEM 1: ${fR(start)}.`})}
catch(e){upd(setCalF,id,{st:'err',note:'No se pudo leer el calendario.'})}}};

const doAsp=async fs=>{for(const f of fs){const id=Math.random();setAspF(a=>[...a,{id,name:f.name,st:'proc',note:'Leyendo…'}]);
try{let text='',imgs=[],res=[],via='';
if(isImg(f))imgs=[f];else if(isPdf(f)){const r=await pdfInfo(f,40,true);text=r.text;imgs=r.blobs}else text=await f.text();
let fail=0,totalRows=0,lastAiErr='';
const fromAI=async()=>{const out=[],tx=isImg(f)||isPdf(f)?'':text;
for(let i=0;i<Math.max(imgs.length,1);i+=3){
  if(imgs.length>3)upd(setAspF,id,{note:`Analizando páginas ${i+1}–${Math.min(i+3,imgs.length)} de ${imgs.length} con IA…`});
  const j=await ai(aspPrompt(tx),imgs.slice(i,i+3));
  if(!Array.isArray(j)){fail++;if(j&&j.__err)lastAiErr=j.__err;continue}
  totalRows+=j.length;
  j.forEach(x=>{
    let y=activeYr,w=+x.week,d=D.indexOf(norm(x.day||''));
    const dm=String(x.date||'').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if(dm){const yy=+dm[1],mm=+dm[2]-1,dd=+dm[3],dt=new Date(Date.UTC(yy,mm,dd));if(!isNaN(dt)){d=(dt.getUTCDay()+6)%7;w=isoWk(dd,mm,yy);y=new Date(Date.UTC(dt.getUTCFullYear(),dt.getUTCMonth(),dt.getUTCDate()-d+3)).getUTCFullYear()}}
    const fs=findF(x.farm||'',!dm);
    if(w>0&&w<54&&d>=0)fs.forEach(fi=>out.push([y,w,d,fi]));
  });
}
return out};

if(isImg(f)){res=await fromAI();via='visión IA'}
else if(isPdf(f)){res=await fromAI();via='visión IA';if(!res.length&&fail>0){res=parseAsp(text).map(([w,d,fi])=>[activeYr,w,d,fi]);via='lectura directa PDF';fail=0}}
else{res=parseAsp(text).map(([w,d,fi])=>[activeYr,w,d,fi]);via='texto';if(!res.length){res=await fromAI();via='IA'}}

if(!res.length){
  if((isImg(f)||isPdf(f))&&fail===0&&(totalRows>0||/SEM\s*\d{1,2}/.test(text))){
    upd(setAspF,id,{st:'ok',note:'0 fincas de Banasan en este archivo'});continue;
  }
  const shortErr=/429|quota/i.test(lastAiErr)?'Límite diario de consultas gratuitas alcanzado; intenta más tarde.':'No se pudo analizar este archivo.';
  upd(setAspF,id,{st:'err',note:shortErr});continue;
}
setRestr(r=>{const n={...r};res.forEach(([y,w,d,fi])=>{const k=`${y}|${w}|${d}`,a=n[k]||[];if(!a.includes(fi))n[k]=[...a,fi]});return n});
upd(setAspF,id,{st:'ok',note:`${res.length} fincas-día cargadas (${via})`})}
catch(e){upd(setAspF,id,{st:'err',note:'Error al procesar el archivo.'})}}};

const rm=(w,d,f)=>setRestrDay(w,d,cur=>cur.filter(x=>x!==f));
const add=(w,d,f)=>f&&setRestrDay(w,d,cur=>cur.includes(f)?cur:[...cur,f]);
const nB=weeks.reduce((sum,w)=>sum+D.reduce((ds,_,d)=>ds+getRestr(w.n,d).length,0),0);
const wkOf=n=>weeks.find(w=>w.n===+n);
const safeProvs=Array.isArray(provs)?provs:[];
const provLabel=ap||'PROVEEDOR';
const dm=(ap&&desp&&desp[ap])||{};
const fw=wkOf(form.w);
const live=fw&&form.finca&&getRestr(form.w,form.d).includes(form.finca);

const reg=()=>{setOk('');const {w,d,placa,oc,factura,btos,finca}=form;
if(!ap)return setErr('Primero crea o selecciona un proveedor.');
if(!fw||!oc.trim()||!finca)return setErr('Completa semana, día, OC y finca destino.');
if(getRestr(w,d).includes(finca)){setConf(c=>c+1);return setErr(`⛔ OPERACIÓN NO PERMITIDA: La finca ${finca} está en aspersión el ${DL[d]} ${fD(addD(fw.start,+d))}`)}
const k=keyFor(w,d);
setDesp(s=>({...s,[ap]:{...(s[ap]||{}),[k]:[...((s[ap]||{})[k]||[]),{placa:placa.trim().toUpperCase(),oc:oc.trim(),factura:String(factura||'').trim(),btos:String(btos||'').trim(),finca}]}}));
setErr('');setOk(`Despacho registrado para ${ap} y descontado de su OC.`);setForm(f=>({...f,placa:'',oc:'',factura:'',btos:''}))};
const delE=(k,i)=>setDesp(s=>{const p={...(s[ap]||{})};const oldK=k.replace(`${activeYr}|`,'');if(activeYr===2026&&!p[k]&&p[oldK])k=oldK;p[k]=(p[k]||[]).filter((_,j)=>j!==i);return {...s,[ap]:p}});
const setE=(k,i,patch)=>setDesp(s=>{const p={...(s[ap]||{})};const oldK=k.replace(`${activeYr}|`,'');if(activeYr===2026&&!p[k]&&p[oldK])k=oldK;p[k]=(p[k]||[]).map((e,j)=>j===i?{...e,...patch}:e);return {...s,[ap]:p}});
const addProv=()=>{const n=(newP||'').trim().toUpperCase();if(n){if(!safeProvs.includes(n))setProvs(p=>[...(Array.isArray(p)?p:[]),n]);setAp(n);setErr('');setOk('');setOcMsg('');setRowOcMap({});setExpOc({});setShowAllSems(false);setForm(f=>({...f,placa:'',oc:'',factura:'',btos:'',finca:''}))}setNewP(null)};
const renProv=()=>{const n=(edP||'').trim().toUpperCase();if(!n||n===ap){setEdP(null);return}if(safeProvs.includes(n)){setToast('Ya existe un proveedor con ese nombre.');return}
setProvs(p=>(Array.isArray(p)?p:[]).map(x=>x===ap?n:x));
setDesp(s=>{const {[ap]:cur,...rest}=s;return cur?{...rest,[n]:cur}:rest});
setOcs(a=>a.map(x=>x.prov===ap?{...x,prov:n}:x));
setAp(n);setEdP(null)};
const delProv=()=>{const r=safeProvs.filter(x=>x!==ap);setProvs(r);setDesp(s=>{const {[ap]:_x,...rest}=s;return rest});setOcs(a=>a.filter(x=>x.prov!==ap));setAp(r[0]||'');setDelP(false);setErr('');setOk('');setRowOcMap({});setExpOc({});setShowAllSems(false)};

/* ---- Control de Órdenes de Compra (OC) POR PROVEEDOR (separando Orgánicas y Convencionales) ---- */
const addOcItem=()=>{
if(!ap){setOcMsg('Primero crea o selecciona un proveedor.');return}
const oc=ocForm.oc.trim(),finca=ocForm.finca,cant=+ocForm.cant;
if(!oc||!finca||!(cant>0)){setOcMsg('Completa OC, Finca y una cantidad válida (> 0).');return}
const existing=ocs.find(x=>x.prov===ap&&x.oc===oc&&x.finca===finca);
if(existing){setOcs(a=>a.map(x=>x.id===existing.id?{...x,cant}:x));setOcMsg(`Actualizado cupo ${ap} · OC ${oc} - ${finca} (${fmtN(cant)} btos).`)}
else{setOcs(a=>[...a,{id:Date.now()+Math.random(),prov:ap,oc,finca,cant}]);setOcMsg(`Agregada ${ap} · OC ${oc} - ${finca} (${fmtN(cant)} btos).`)}
setOcType(CONV.includes(finca)?'CONV':'ORG');
setSelOc(oc);
setOcForm(f=>({...f,cant:''}))};
const updateOcCant=(id,raw)=>{
  const val=raw===''?0:Math.max(0,parseInt(raw,10)||0);
  setOcs(a=>a.map(x=>x.id===id?{...x,cant:val}:x));
};
const delOcItem=id=>setOcs(a=>a.filter(x=>x.id!==id));

const provOcs=ocs.filter(x=>(x.prov||'')===ap);
const provOcKeys=new Set(provOcs.map(x=>`${String(x.oc).trim()}|${x.finca}`));
const allDeliveries=[];
Object.entries((ap&&desp&&desp[ap])||{}).forEach(([k,list])=>{
  const {y,w}=parseKey(k);
  (list||[]).forEach(e=>{
    const b=Number(e.btos||0);
    const ocStr=String(e.oc||'').trim();
    if(ocStr&&e.finca&&b>0&&provOcKeys.has(`${ocStr}|${e.finca}`)){
      allDeliveries.push({oc:ocStr,finca:e.finca,btos:b,week:w,year:y||2026,label:`SEM ${w}`});
    }
  });
});
const rawSemLabels=[...new Set(allDeliveries.map(x=>x.label))].sort((a,b)=>(+a.replace(/\D/g,''))-(+b.replace(/\D/g,'')));
const activeSemLabels=rawSemLabels.length?rawSemLabels:['SEM 1'];
const hiddenSemCount=Math.max(0,activeSemLabels.length-6);
const visibleSemLabels=(showAllSems||activeSemLabels.length<=6)?activeSemLabels:activeSemLabels.slice(-6);

const ocRows=provOcs.map(item=>{
  const rel=allDeliveries.filter(d=>d.oc===String(item.oc).trim()&&d.finca===item.finca);
  const bySem={};
  activeSemLabels.forEach(sl=>bySem[sl]=0);
  rel.forEach(d=>{bySem[d.label]=(bySem[d.label]||0)+d.btos});
  const delivered=rel.reduce((s,d)=>s+d.btos,0);
  const pend=Math.max(0,item.cant-delivered);
  const pct=item.cant>0?Math.round((delivered/item.cant)*100):0;
  return {...item,bySem,delivered,pend,pct};
});
let pendIdx=0;
const ocHist=ocRows.map(r=>({...r,ordenPend:r.pend>0?++pendIdx:''}));
const ocPend=ocHist.filter(r=>r.pend>0);
const uniqueOcs=[...new Set(provOcs.map(x=>x.oc))];
const listaOc=uniqueOcs.map(oc=>{
  const rs=ocHist.filter(r=>r.oc===oc);
  const pendRows=rs.filter(r=>r.pend>0);
  const pedido=rs.reduce((s,r)=>s+r.cant,0);
  const entregado=rs.reduce((s,r)=>s+r.delivered,0);
  const pend=Math.max(0,pedido-entregado);
  return {oc,pedido,entregado,pend,estado:pend<=0?'AGOTADA':'EN PROCESO',pendRows};
});

/* ---- Filtrado por tipo de finca (Orgánicas vs Convencionales) para la web ---- */
const typeSet=ocType==='ORG'?ORG:CONV;
const typeLabel=ocType==='ORG'?'ORGÁNICAS':'CONVENCIONALES';
const viewOcHist=ocHist.filter(r=>typeSet.includes(r.finca));
const viewOcPend=viewOcHist.filter(r=>r.pend>0);
const viewUniqueOcs=[...new Set(viewOcHist.map(x=>x.oc))];
const viewCurSelOc=selOc==='ALL'?'ALL':(selOc&&viewUniqueOcs.includes(selOc)?selOc:(viewUniqueOcs[0]||''));
const viewBaseTabRows=viewCurSelOc==='ALL'?viewOcHist:viewOcHist.filter(r=>r.oc===viewCurSelOc);
const viewTableroRows=viewBaseTabRows.map(r=>{
  const overrideOc=rowOcMap[r.id];
  if(overrideOc&&overrideOc!==r.oc){
    const match=viewOcHist.find(x=>x.oc===overrideOc&&x.finca===r.finca);
    if(match)return {...match,_baseId:r.id,_baseOc:r.oc};
  }
  return {...r,_baseId:r.id,_baseOc:r.oc};
});
const viewListaOc=viewUniqueOcs.map(oc=>{
  const rs=viewOcHist.filter(r=>r.oc===oc);
  const pendRows=rs.filter(r=>r.pend>0);
  const pedido=rs.reduce((s,r)=>s+r.cant,0);
  const entregado=rs.reduce((s,r)=>s+r.delivered,0);
  const pend=Math.max(0,pedido-entregado);
  return {oc,pedido,entregado,pend,estado:pend<=0?'AGOTADA':'EN PROCESO',pendRows};
});

const sumRows=rs=>{const bySem={};activeSemLabels.forEach(s=>bySem[s]=rs.reduce((a,r)=>a+(r.bySem[s]||0),0));
const cant=rs.reduce((a,r)=>a+r.cant,0),delivered=rs.reduce((a,r)=>a+r.delivered,0),pend=rs.reduce((a,r)=>a+r.pend,0);
return {cant,bySem,delivered,pend,pct:cant>0?Math.round((delivered/cant)*100):0}};
const totPend=sumRows(ocPend),viewTotTab=sumRows(viewTableroRows);
const curSelOc=selOc==='ALL'?'ALL':(selOc&&uniqueOcs.includes(selOc)?selOc:(uniqueOcs[0]||''));
const tableroTitle=viewCurSelOc==='ALL'?`TODAS LAS OC (${typeLabel}) — ${provLabel}`:`CONSULTA INDIVIDUAL POR OC: ${viewCurSelOc||'—'} (${typeLabel}) — ${provLabel}`;

const toggleOc=oc=>setExpOc(m=>({...m,[oc]:!m[oc]}));
const SemToggleBtn=()=>hiddenSemCount>0?html`<button onClick=${()=>setShowAllSems(v=>!v)} class="px-2.5 py-1 text-xs rounded border border-slate-300 bg-slate-100 hover:bg-slate-200 font-bold text-slate-700">${showAllSems?'Ocultar anteriores ▶':`◀ Ver ${hiddenSemCount} sem. anteriores`}</button>`:null;
const TypeSwitch=()=>html`<div class="inline-flex items-center rounded border border-slate-300 bg-white overflow-hidden text-xs font-bold shadow-sm">
  <button onClick=${()=>{setOcType('ORG');setRowOcMap({});setExpOc({})}} class=${'px-3 py-1.5 flex items-center gap-1 '+(ocType==='ORG'?'text-white':'text-slate-600 hover:bg-slate-100')} style=${ocType==='ORG'?{background:HDR}:{}}>Orgánicas (${ocHist.filter(r=>ORG.includes(r.finca)).length})</button>
  <button onClick=${()=>{setOcType('CONV');setRowOcMap({});setExpOc({})}} class=${'px-3 py-1.5 flex items-center gap-1 border-l border-slate-300 '+(ocType==='CONV'?'text-white':'text-slate-600 hover:bg-slate-100')} style=${ocType==='CONV'?{background:HDR}:{}}>▸ Convencionales (${ocHist.filter(r=>CONV.includes(r.finca)).length})</button>
</div>`;

/* ---- Barra reutilizable de Proveedores ---- */
const ProvBar=({dark=false})=>html`<div class="flex flex-wrap items-center gap-2 mb-3"><span class="font-bold text-sm text-slate-700">Proveedor:</span>
${safeProvs.map(p=>html`<button key=${'prov-'+p} onClick=${()=>{setAp(p);setEdP(null);setDelP(false);setNewP(null);setErr('');setOk('');setOcMsg('');setRowOcMap({});setExpOc({});setShowAllSems(false)}} class=${'px-3 py-1.5 rounded-full text-sm font-bold border '+(ap===p?'text-white':'bg-white text-slate-600')} style=${ap===p?{background:dark?DARK:BLUE,borderColor:dark?DARK:BLUE}:{}}>${p}</button>`)}
${ap&&edP===null&&!delP&&html`<span key="prov-actions" class="flex gap-1"><button title="Editar nombre" onClick=${()=>{setEdP(ap);setNewP(null)}} class="p-1.5 rounded border bg-white text-slate-600 hover:bg-slate-100">${Ic('pencil',15)}</button><button title="Eliminar proveedor" onClick=${()=>{setDelP(true);setNewP(null)}} class="p-1.5 rounded border bg-white text-slate-600 hover:bg-slate-100 hover:text-red-600 hover:bg-red-50">${Ic('trash',15)}</button></span>`}
${edP!==null&&html`<span key="prov-edit" class="flex gap-1"><input autoFocus value=${edP} onChange=${e=>setEdP(e.target.value)} onKeyDown=${e=>{if(e.key==='Enter')renProv();if(e.key==='Escape')setEdP(null)}} class=${sel}/><button onClick=${renProv} class="px-3 rounded text-white text-sm font-bold" style=${{background:dark?DARK:BLUE}}>Guardar</button><button onClick=${()=>setEdP(null)} class="px-2 text-slate-500">${Ic('x',16)}</button></span>`}
${delP&&html`<span key="prov-del" class="flex items-center gap-2 text-sm bg-slate-100 border border-slate-300 rounded px-2 py-1">¿Eliminar <b>${ap}</b> y sus OC?<button onClick=${delProv} class="px-2 py-0.5 rounded bg-red-600 text-white font-bold">Sí</button><button onClick=${()=>setDelP(false)} class="px-2 text-slate-600">No</button></span>`}
${newP===null?html`<button key="prov-new-btn" onClick=${()=>{setNewP('');setEdP(null);setDelP(false)}} class="flex items-center gap-1 px-3 py-1.5 rounded-full text-sm font-bold border-2 border-dashed bg-white" style=${{color:dark?DARK:BLUE,borderColor:dark?DARK:BLUE}}>${Ic('plus',14)} Nuevo Proveedor</button>`
:html`<span key="prov-new-form" class="flex gap-1"><input autoFocus placeholder="Nombre del proveedor" value=${newP} onChange=${e=>setNewP(e.target.value)} onKeyDown=${e=>{if(e.key==='Enter')addProv();if(e.key==='Escape')setNewP(null)}} class=${sel}/><button onClick=${addProv} class="px-3 rounded text-white text-sm font-bold" style=${{background:dark?DARK:BLUE}}>Guardar</button><button onClick=${()=>setNewP(null)} class="px-2 text-slate-500">${Ic('x',16)}</button></span>`}</div>`;

/* ---- Exportar Excel (Orden: Control de OC -> Programación de Despachos -> Aspersión) ---- */
async function exportX(){try{
const wb=new ExcelJS.Workbook();const th={style:'thin',color:{argb:'FF000000'}},med={style:'medium',color:{argb:'FF000000'}},bd={top:th,left:th,bottom:th,right:th};
const put=(ws,r,c,v,o={})=>{const x=ws.getCell(r,c);x.value=v;x.border=o.bt?{top:th,bottom:med,left:th,right:th}:bd;x.alignment={horizontal:o.l?'left':'center',vertical:'middle',wrapText:true};x.font={name:'Calibri',size:o.sz||11,bold:!!o.b,color:{argb:o.col||'FF000000'}};if(o.bg)x.fill={type:'pattern',pattern:'solid',fgColor:{argb:o.bg}};if(o.nf)x.numFmt=o.nf};
const G='FFD9D9D9',Y='FFFFFF00',DKA='FF2C4A63',HDRA='FF2E5E82',PND='FFFFF2CC',OKC='FFE2EFDA',TOTBG='FFEDF2F7';

const sCols=activeSemLabels;
const entColIdx=4+sCols.length;
const entColLet=colLet(entColIdx);
const pendColLet=colLet(entColIdx+2);
const lastSemLet=colLet(3+sCols.length);
const maxHistRow=Math.max(3,2+ocHist.length);
const auxColIdx=entColIdx+4;
const auxColLet=colLet(auxColIdx);

// 1. Control de OC: PENDIENTES
const w3=wb.addWorksheet('PENDIENTES');
const hdr3=['OC','FINCA','CANT. OC',...sCols,'BTOS ENTREGADOS','%','PEND'];
hdr3.forEach((_,i)=>w3.getColumn(i+1).width=i===1?22:14);
for(let c=1;c<=hdr3.length;c++)put(w3,1,c,null,{b:1,bg:DKA,col:'FFFFFFFF',sz:12});w3.mergeCells(1,1,1,hdr3.length);w3.getCell(1,1).value=`ÓRDENES DE COMPRA (OC) DISPONIBLES / PENDIENTES - ${provLabel}`;w3.getRow(1).height=26;
hdr3.forEach((h,i)=>put(w3,2,i+1,h,{b:1,bg:HDRA,col:'FFFFFFFF'}));w3.getRow(2).height=28;
ocPend.forEach((row,idx)=>{const rn=3+idx;
put(w3,rn,1,row.oc);put(w3,rn,2,row.finca,{l:1});put(w3,rn,3,row.cant,{nf:'#,##0'});
sCols.forEach((sl,si)=>put(w3,rn,4+si,row.bySem[sl]||0,{nf:'#,##0'}));
put(w3,rn,entColIdx,row.delivered,{nf:'#,##0'});put(w3,rn,entColIdx+1,row.pct/100,{nf:'0%'});put(w3,rn,entColIdx+2,row.pend,{b:1,bg:PND,nf:'#,##0'});});
const tr3=3+ocPend.length;
put(w3,tr3,1,'',{bg:TOTBG,bt:1});put(w3,tr3,2,'TOTAL PENDIENTE:',{b:1,bg:TOTBG,bt:1});put(w3,tr3,3,totPend.cant,{b:1,bg:TOTBG,nf:'#,##0',bt:1});
sCols.forEach((sl,si)=>put(w3,tr3,4+si,totPend.bySem[sl]||0,{b:1,bg:TOTBG,nf:'#,##0',bt:1}));
put(w3,tr3,entColIdx,totPend.delivered,{b:1,bg:TOTBG,nf:'#,##0',bt:1});put(w3,tr3,entColIdx+1,totPend.pct/100,{b:1,bg:TOTBG,nf:'0%',bt:1});put(w3,tr3,entColIdx+2,totPend.pend,{b:1,bg:TOTBG,nf:'#,##0',bt:1});

// 2. Control de OC: TABLERO (INDEX + MATCH 100% universal, con flechita desplegable en C3)
const w4=wb.addWorksheet('TABLERO');
const hdr4=['OC','FINCA','CANT. OC',...sCols,'BTOS ENTREGADOS','%','PEND'];
const maxRows4=Math.max(1,...uniqueOcs.map(o=>ocHist.filter(x=>x.oc===o).length),5);
hdr4.forEach((_,i)=>w4.getColumn(i+1).width=i===1?22:14);
for(let c=1;c<=hdr4.length;c++)put(w4,1,c,null,{b:1,bg:DKA,col:'FFFFFFFF',sz:12});
w4.mergeCells(1,1,1,hdr4.length);w4.getCell(1,1).value=`CONSULTA INDIVIDUAL POR OC (USANDO LA FLECHITA) - ${provLabel}`;w4.getRow(1).height=26;
w4.getRow(2).height=8;
w4.mergeCells('A3:B3');
const a3=w4.getCell('A3');a3.value='SELECCIONE OC (clic en flecha →):';a3.font={name:'Calibri',size:11,bold:true};a3.alignment={horizontal:'right',vertical:'middle'};a3.border=bd;
const initOc=(curSelOc==='ALL'?(uniqueOcs[0]||''):curSelOc)||(uniqueOcs[0]||'');
const cSel=w4.getCell('C3');cSel.value=initOc;cSel.font={name:'Calibri',size:12,bold:true};cSel.alignment={horizontal:'center',vertical:'middle'};cSel.fill={type:'pattern',pattern:'solid',fgColor:{argb:PND}};cSel.border={top:med,bottom:med,left:med,right:med};
if(uniqueOcs.length>0)cSel.dataValidation={type:'list',allowBlank:false,showDropDown:false,formulae:[`=LISTA_OC!$A$3:$A$${2+listaOc.length}`]};
w4.getCell('D3').value='Usa la flechita para ver el detalle de una sola OC';w4.getCell('D3').font={name:'Calibri',size:10,italic:true,color:{argb:'FF64748B'}};w4.getCell('D3').alignment={vertical:'middle'};w4.getRow(3).height=24;
w4.getRow(4).height=8;
hdr4.forEach((h,i)=>put(w4,5,i+1,h,{b:1,bg:HDRA,col:'FFFFFFFF'}));w4.getRow(5).height=28;

const initRows=ocHist.filter(x=>x.oc===initOc);
for(let idx=0;idx<maxRows4;idx++){
  const rn=6+idx,occ=idx+1;
  const rData=initRows[idx]||null;
  const cA=w4.getCell(rn,1);
  cA.value={formula:`=IFERROR(IF(COUNTIF(HISTORIAL!$A$3:$A$${maxHistRow},$C$3)>=${occ},$C$3,""),"")`,result:rData?rData.oc:''};
  cA.border=bd;cA.alignment={horizontal:'center',vertical:'middle'};cA.font={name:'Calibri',size:11};

  const cB=w4.getCell(rn,2);
  cB.value={formula:`=IF($A${rn}="","",IFERROR(INDEX(HISTORIAL!$B$3:$B$${maxHistRow},MATCH($C$3&"|"&${occ},HISTORIAL!$${auxColLet}$3:$${auxColLet}$${maxHistRow},0)),""))`,result:rData?rData.finca:''};
  cB.border=bd;cB.alignment={horizontal:'left',vertical:'middle'};cB.font={name:'Calibri',size:11};

  const cC=w4.getCell(rn,3);
  cC.value={formula:`=IF($A${rn}="","",SUMIFS(HISTORIAL!$C$3:$C$${maxHistRow},HISTORIAL!$A$3:$A$${maxHistRow},$A${rn},HISTORIAL!$B$3:$B$${maxHistRow},$B${rn}))`,result:rData?rData.cant:''};
  cC.border=bd;cC.alignment={horizontal:'center',vertical:'middle'};cC.numFmt='#,##0';cC.font={name:'Calibri',size:11};

  sCols.forEach((sl,si)=>{
    const cl=colLet(4+si);
    const cS=w4.getCell(rn,4+si);
    cS.value={formula:`=IF($A${rn}="","",SUMIFS(HISTORIAL!$${cl}$3:$${cl}$${maxHistRow},HISTORIAL!$A$3:$A$${maxHistRow},$A${rn},HISTORIAL!$B$3:$B$${maxHistRow},$B${rn}))`,result:rData?(rData.bySem[sl]||0):''};
    cS.border=bd;cS.alignment={horizontal:'center',vertical:'middle'};cS.numFmt='#,##0';cS.font={name:'Calibri',size:11};
  });

  const cEnt=w4.getCell(rn,entColIdx);
  cEnt.value={formula:`=IF($A${rn}="","",SUM(D${rn}:${lastSemLet}${rn}))`,result:rData?rData.delivered:''};
  cEnt.border=bd;cEnt.alignment={horizontal:'center',vertical:'middle'};cEnt.numFmt='#,##0';cEnt.font={name:'Calibri',size:11};

  const cPct=w4.getCell(rn,entColIdx+1);
  cPct.value={formula:`=IF($A${rn}="","",IF(C${rn}=0,0,${entColLet}${rn}/C${rn}))`,result:rData?rData.pct/100:''};
  cPct.border=bd;cPct.alignment={horizontal:'center',vertical:'middle'};cPct.numFmt='0%';cPct.font={name:'Calibri',size:11};

  const cPend=w4.getCell(rn,entColIdx+2);
  cPend.value={formula:`=IF($A${rn}="","",MAX(0,C${rn}-${entColLet}${rn}))`,result:rData?rData.pend:''};
  cPend.border=bd;cPend.alignment={horizontal:'center',vertical:'middle'};cPend.numFmt='#,##0';cPend.font={name:'Calibri',size:11,bold:true};
}
const tr4=6+maxRows4;
const initTot=sumRows(initRows);
put(w4,tr4,1,'',{bg:TOTBG,bt:1});put(w4,tr4,2,'TOTAL:',{b:1,bg:TOTBG,bt:1});
for(let c=3;c<=entColIdx;c++){
  const cl=colLet(c);
  const ct=w4.getCell(tr4,c);
  let resVal=0;
  if(c===3)resVal=initTot.cant;
  else if(c===entColIdx)resVal=initTot.delivered;
  else resVal=initTot.bySem[sCols[c-4]]||0;
  ct.value={formula:`=SUM(${cl}6:${cl}${tr4-1})`,result:resVal};
  ct.fill={type:'pattern',pattern:'solid',fgColor:{argb:TOTBG}};ct.border={top:th,bottom:med,left:th,right:th};ct.alignment={horizontal:'center',vertical:'middle'};ct.font={name:'Calibri',size:11,bold:true};ct.numFmt='#,##0';
}
const cTotPct=w4.getCell(tr4,entColIdx+1);
cTotPct.value={formula:`=IF(C${tr4}=0,0,${entColLet}${tr4}/C${tr4})`,result:initTot.pct/100};
cTotPct.fill={type:'pattern',pattern:'solid',fgColor:{argb:TOTBG}};cTotPct.border={top:th,bottom:med,left:th,right:th};cTotPct.alignment={horizontal:'center',vertical:'middle'};cTotPct.font={name:'Calibri',size:11,bold:true};cTotPct.numFmt='0%';
const cTotPend=w4.getCell(tr4,entColIdx+2);
cTotPend.value={formula:`=SUM(${pendColLet}6:${pendColLet}${tr4-1})`,result:initTot.pend};
cTotPend.fill={type:'pattern',pattern:'solid',fgColor:{argb:TOTBG}};cTotPend.border={top:th,bottom:med,left:th,right:th};cTotPend.alignment={horizontal:'center',vertical:'middle'};cTotPend.font={name:'Calibri',size:11,bold:true};cTotPend.numFmt='#,##0';
w4.addConditionalFormatting({ref:`${pendColLet}6:${pendColLet}${tr4-1}`,rules:[{type:'cellIs',operator:'greaterThan',formulae:[0],style:{fill:{type:'pattern',pattern:'solid',fgColor:{argb:PND}},font:{bold:true,color:{argb:'FF000000'}}}},{type:'cellIs',operator:'equal',formulae:[0],style:{fill:{type:'pattern',pattern:'solid',fgColor:{argb:OKC}},font:{bold:true,color:{argb:'FF006100'}}}}]});

// 3. Control de OC: HISTORIAL (con autofiltros, fórmulas y columna auxiliar CLAVE_OC oculta)
const w5=wb.addWorksheet('HISTORIAL');
const hdr5=['OC','FINCA','CANT. OC',...sCols,'BTOS ENTREGADOS','%','PEND','ORDEN_PEND','CLAVE_OC'];
hdr5.forEach((_,i)=>w5.getColumn(i+1).width=i===1?22:14);
w5.getColumn(auxColIdx).hidden=true;
for(let c=1;c<=hdr5.length;c++)put(w5,1,c,null,{b:1,bg:DKA,col:'FFFFFFFF',sz:12});
w5.mergeCells(1,1,1,hdr5.length-1);w5.getCell(1,1).value=`HISTORIAL COMPLETO DE OC - ${provLabel}`;w5.getRow(1).height=24;
hdr5.forEach((h,i)=>put(w5,2,i+1,h,{b:1,bg:HDRA,col:'FFFFFFFF'}));w5.getRow(2).height=28;
const ocCountMap={};
ocHist.forEach((row,idx)=>{
  const rn=3+idx;
  ocCountMap[row.oc]=(ocCountMap[row.oc]||0)+1;
  put(w5,rn,1,row.oc);put(w5,rn,2,row.finca,{l:1});put(w5,rn,3,row.cant,{nf:'#,##0'});
  sCols.forEach((sl,si)=>put(w5,rn,4+si,row.bySem[sl]||0,{nf:'#,##0'}));
  const cE=w5.getCell(rn,entColIdx);cE.value={formula:`=SUM(D${rn}:${lastSemLet}${rn})`,result:row.delivered};cE.border=bd;cE.alignment={horizontal:'center',vertical:'middle'};cE.numFmt='#,##0';cE.font={name:'Calibri',size:11};
  const cP=w5.getCell(rn,entColIdx+1);cP.value={formula:`=IF(C${rn}=0,0,${entColLet}${rn}/C${rn})`,result:row.pct/100};cP.border=bd;cP.alignment={horizontal:'center',vertical:'middle'};cP.numFmt='0%';cP.font={name:'Calibri',size:11};
  const cPn=w5.getCell(rn,entColIdx+2);cPn.value={formula:`=MAX(0,C${rn}-${entColLet}${rn})`,result:row.pend};cPn.border=bd;cPn.alignment={horizontal:'center',vertical:'middle'};cPn.numFmt='#,##0';cPn.font={name:'Calibri',size:11};
  const cOr=w5.getCell(rn,entColIdx+3);cOr.value={formula:`=IF(${pendColLet}${rn}>0,COUNTIF($${pendColLet}$3:${pendColLet}${rn},">0"),"")`,result:row.ordenPend};cOr.border=bd;cOr.alignment={horizontal:'center',vertical:'middle'};cOr.font={name:'Calibri',size:11};
  const cKey=w5.getCell(rn,auxColIdx);cKey.value={formula:`=A${rn}&"|"&COUNTIF($A$3:A${rn},A${rn})`,result:`${row.oc}|${ocCountMap[row.oc]}`};
});
w5.autoFilter={from:{row:2,column:1},to:{row:Math.max(2,2+ocHist.length),column:hdr5.length-1}};

// 4. Control de OC: LISTA_OC (alimenta la flechita desplegable de TABLERO!C3)
const w6=wb.addWorksheet('LISTA_OC');
for(let c=1;c<=5;c++)put(w6,1,c,null,{b:1,bg:DKA,col:'FFFFFFFF',sz:12});
w6.mergeCells('A1:E1');w6.getCell('A1').value=`RESUMEN DE ÓRDENES DE COMPRA - ${provLabel}`;w6.getRow(1).height=24;
['OC','TOTAL PEDIDO','TOTAL ENTREGADO','DISPONIBLE / PEND','ESTADO'].forEach((h,i)=>{w6.getColumn(i+1).width=19;put(w6,2,i+1,h,{b:1,bg:HDRA,col:'FFFFFFFF'})});
listaOc.forEach((row,idx)=>{const rn=3+idx;
put(w6,rn,1,row.oc,{b:1});
const cB=w6.getCell(rn,2);cB.value={formula:`=SUMIF(HISTORIAL!$A$3:$A$${maxHistRow},A${rn},HISTORIAL!$C$3:$C$${maxHistRow})`,result:row.pedido};cB.border=bd;cB.alignment={horizontal:'center',vertical:'middle'};cB.numFmt='#,##0';cB.font={name:'Calibri',size:11};
const cC=w6.getCell(rn,3);cC.value={formula:`=SUMIF(HISTORIAL!$A$3:$A$${maxHistRow},A${rn},HISTORIAL!$${entColLet}$3:$${entColLet}$${maxHistRow})`,result:row.entregado};cC.border=bd;cC.alignment={horizontal:'center',vertical:'middle'};cC.numFmt='#,##0';cC.font={name:'Calibri',size:11};
const cD=w6.getCell(rn,4);cD.value={formula:`=MAX(0,B${rn}-C${rn})`,result:row.pend};cD.border=bd;cD.alignment={horizontal:'center',vertical:'middle'};cD.numFmt='#,##0';cD.font={name:'Calibri',size:11};
const cE=w6.getCell(rn,5);cE.value={formula:`=IF(A${rn}="","",IF(D${rn}<=0,"AGOTADA","EN PROCESO"))`,result:row.estado};cE.border=bd;cE.alignment={horizontal:'center',vertical:'middle'};cE.font={name:'Calibri',size:11,bold:true};cE.fill={type:'pattern',pattern:'solid',fgColor:{argb:row.estado==='AGOTADA'?OKC:PND}};
});

// 5. Programacion_Despachos
const w1=wb.addWorksheet('Programacion_Despachos');w1.getColumn(1).width=8;
for(let d=0;d<5;d++){[10,10,14,23].forEach((w,i)=>w1.getColumn(2+d*4+i).width=w);for(let i=0;i<4;i++)put(w1,2,2+d*4+i,null,{b:1,bg:Y});w1.mergeCells(2,2+d*4,2,5+d*4);w1.getCell(2,2+d*4).value=D[d]}
for(let c=1;c<=21;c++)put(w1,1,c,null,{b:1,bg:'FF0054A6',col:'FFFFFFFF',sz:12});w1.mergeCells(1,1,1,21);w1.getCell(1,1).value=`PROGRAMACIÓN DE DESPACHOS (${provLabel}) - AÑO ${activeYr}`;w1.getRow(1).height=24;put(w1,2,1,null);w1.getRow(2).height=18;
let wks=weeks.filter(w=>[0,1,2,3,4].some(d=>getDesp(dm,w.n,d).length));if(!wks.length&&weeks.length)wks=[fw||weeks[0]];
let r=3;wks.forEach(w=>{const n=Math.max(6,...[0,1,2,3,4].map(d=>getDesp(dm,w.n,d).length));
put(w1,r,1,'SEM',{b:1,bg:G});for(let d=0;d<5;d++){put(w1,r,2+d*4,'PLACAS',{b:1,bg:G});put(w1,r,3+d*4,'OC',{b:1,bg:G});put(w1,r,4+d*4,'BTOS',{b:1,bg:G});put(w1,r,5+d*4,`${D[d]} ${fX(addD(w.start,d))}`,{b:1,bg:G})}
w1.getRow(r).height=32;const top=r+1;
for(let i=0;i<n;i++){
  put(w1,top+i,1,null,{b:1});
  let hasFac=false;
  for(let d=0;d<5;d++){
    const e=getDesp(dm,w.n,d)[i]||{};
    const fac=(e.factura||'').trim();
    const bv=e.btos!==undefined&&e.btos!==''&&!isNaN(+e.btos)?+e.btos:(e.btos||null);
    if(fac)hasFac=true;
    const btoCell=fac?(bv!==null?`${fac}\n${bv}`:fac):bv;
    put(w1,top+i,2+d*4,e.placa||null,{l:1});
    put(w1,top+i,3+d*4,e.oc||null,{b:1});
    put(w1,top+i,4+d*4,btoCell,{b:1,nf:fac?undefined:'#,##0',sz:fac?10:11});
    put(w1,top+i,5+d*4,e.finca||null,{b:1,l:1});
  }
  if(hasFac)w1.getRow(top+i).height=30;
}
w1.mergeCells(top,1,top+n-1,1);w1.getCell(top,1).value=w.n;r=top+n});

// 6. Programa_Aspersion
const w2=wb.addWorksheet('Programa_Aspersion');[12,18,18,18,18,18,18,18].forEach((w,i)=>w2.getColumn(i+1).width=w);
for(let c=1;c<=8;c++)put(w2,1,c,null,{b:1,bg:'FF0054A6',col:'FFFFFFFF',sz:12});w2.mergeCells('A1:H1');w2.getCell('A1').value=`PROGRAMA DE ASPERSIÓN SEMANAL - ${activeYr}`;w2.getRow(1).height=24;
['SEMANAS',...D].forEach((h,i)=>put(w2,2,i+1,h,{b:1,bg:Y}));
let q=3;weeks.forEach(w=>{const n=Math.max(0,...D.map((_,d)=>getRestr(w.n,d).length));for(let i=0;i<n;i++){put(w2,q,1,`SEM ${w.n}`,{b:1});D.forEach((_,d)=>put(w2,q,2+d,getRestr(w.n,d)[i]||null));q++}});
w2.autoFilter='A2:H2';

const buf=await wb.xlsx.writeBuffer();const fn=`BANASAN_${provLabel.replace(/\s+/g,'_')}_Control_OC_${activeYr}.xlsx`;
const u=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));const lk=document.createElement('a');lk.href=u;lk.download=fn;document.body.appendChild(lk);lk.click();lk.remove();setTimeout(()=>URL.revokeObjectURL(u),3000);
setToast(`Excel generado para ${provLabel}: Control de OC → Despachos → Aspersión.`)}
catch(e){setToast(e&&e.code==='declined'?'Descarga cancelada.':'No se pudo exportar: '+((e&&e.message)||e))}}

const vis=weeks.filter(w=>(!flt||w.n===+flt)&&(!onlyB||D.some((_,d)=>getRestr(w.n,d).length)));
const Tab=(k,t,bg=BLUE)=>html`<button key=${'tab-'+k} onClick=${()=>setTab(k)} class=${'px-4 py-2 rounded-t-lg font-bold text-sm border-b-4 '+(tab===k?'text-white':'bg-white text-slate-600 border-transparent hover:bg-slate-50')} style=${tab===k?{background:bg,borderColor:YEL}:{}}>${t}</button>`;
const sel='border border-slate-300 rounded px-2 py-1.5 text-sm bg-white';
const nrows=Math.max(6,...[0,1,2,3,4].map(d=>getDesp(dm,fw?fw.n:0,d).length));
const savedYrs=Object.keys(calendars).map(Number).sort();
const editCant=(id,cant)=>html`<input type="number" min="0" value=${cant} onChange=${e=>updateOcCant(id,e.target.value)} title="Editar cantidad de OC" class="w-20 px-1.5 py-0.5 text-center border border-transparent hover:border-slate-300 focus:border-blue-500 rounded bg-transparent focus:bg-yellow-50 outline-none font-bold"/>`;

if(cloud==='cargando')return html`<div class="p-10 text-center text-slate-500 notranslate"><style>${CSS}</style>Cargando datos desde la nube…</div>`;
const stTxt={cargando:'Cargando…',guardando:'Guardando...',guardado:'Guardado en la nube ✓',error:cloud==='error'?'Sin conexión con la nube':'No se pudo guardar en la nube'}[st];
return html`<${EB}><div class="notranslate"><style>${CSS}</style>
<div class=${'text-xs text-right px-4 py-1 border-b '+(st==='error'?'bg-red-50 text-red-700':'bg-slate-100 text-slate-500')}>${stTxt}${st==='error'&&html` <button class="underline font-bold" onClick=${()=>cloud==='error'?load(true):setTick(t=>t+1)}>Reintentar</button>`}</div>
<header class="bg-white border-b-4 shadow-sm" style=${{borderColor:BLUE}}><div class="max-w-7xl mx-auto px-4 py-3 flex flex-wrap items-center gap-4">
<img src="/logo.jpg" alt="BANASAN" style=${{height:52}}/>
<div class="flex-1 min-w-[200px]"><div class="font-bold text-lg leading-tight" style=${{color:BLUE}}>Programación de Despachos de Materia Orgánica</div><div class="text-xs text-slate-500">Control de cruces con aspersión y saldo de Órdenes de Compra (OC) por proveedor</div></div>
<div class="flex gap-2 text-center"><div class="rounded-lg px-3 py-1" style=${{background:YEL}}><div class="text-xl font-extrabold" style=${{color:BLUE}}>${conf}</div><div class="text-[10px] font-bold uppercase">Cruces bloqueados</div></div>
<div class="rounded-lg px-3 py-1 bg-red-50 border border-red-200"><div class="text-xl font-extrabold text-red-600">${nB}</div><div class="text-[10px] font-bold uppercase text-red-700">Aspersiones ${activeYr}</div></div></div>
<button onClick=${exportX} class="flex items-center gap-2 text-white font-bold px-4 py-2 rounded-lg shadow hover:opacity-90" style=${{background:BLUE}}>${Ic('download')} Exportar Excel (.xlsx)</button>
</div>${toast&&html`<div class="max-w-7xl mx-auto px-4 pb-2 text-sm text-blue-800 flex gap-2 items-center">${toast}<button onClick=${()=>setToast('')}>${Ic('x',14)}</button></div>`}</header>

<main class="max-w-7xl mx-auto px-4 py-5">
<div class="flex gap-1 mb-0 flex-wrap">${Tab('carga','1 · Carga de archivos')}${Tab('asp','Hoja 1 · Programa de Aspersión')}${Tab('oc','Hoja 2 · Control de OC',DARK)}${Tab('desp','Hoja 3 · Programación de Despachos')}</div>
<div class="bg-slate-50 border border-slate-200 rounded-b-xl rounded-tr-xl p-4">

${tab==='carga'&&html`<div key="view-carga" class="grid md:grid-cols-2 gap-4">
<${Drop} title="Caja 1 · Calendario Corporativo Bananero" sub="Cambiar de año NO borra los datos anteriores. Soporta 52 o 53 semanas." onFiles=${doCal} files=${calF}>
<div class="flex flex-wrap items-center gap-2 mt-3 text-sm">
<span class="text-slate-500">Generar / cambiar año:</span>
<input type="number" value=${yr} onChange=${e=>setYr(+e.target.value)} class=${sel+' w-24'}/>
<button onClick=${()=>applyCal((calendars[yr]?.start||isoW1(yr).toISOString()),calendars[yr]?.count||52,yr)} class="px-3 py-1.5 rounded font-bold text-white text-sm" style=${{background:BLUE}}>Cargar ${yr}</button>
<button onClick=${()=>applyCal((weeks[0]?.start||isoW1(activeYr)).toISOString(),numWks===52?53:52,activeYr)} class="px-2.5 py-1.5 rounded border border-slate-300 bg-white text-xs font-bold">${numWks===52?'+ Añadir SEM 53':'Usar 52 sem'}</button>
</div>
<div class="flex gap-1.5 mt-2 flex-wrap">${savedYrs.map(y=>html`<span key=${'yr-'+y} class=${'inline-flex items-center gap-1 px-2.5 py-0.5 rounded text-xs font-bold border '+(activeYr===y?'bg-blue-700 text-white border-blue-700':'bg-white text-slate-600')}><button onClick=${()=>applyCal(calendars[y].start,calendars[y].count||52,y)}>Año ${y}</button><button title=${'Eliminar calendario '+y} onClick=${e=>{e.stopPropagation();delCal(y)}} class=${'ml-1 rounded-full p-0.5 hover:bg-black/15 '+(activeYr===y?'text-white':'text-slate-400 hover:text-red-600')}>${Ic('x',11)}</button></span>`)}</div>
${weeks.length>0&&html`<div class="mt-3 text-sm rounded bg-emerald-50 border border-emerald-200 text-emerald-800 px-3 py-2">Año <b>${activeYr}</b> · ${weeks.length} semanas · ${wl(weeks[0])} → ${wl(weeks[weeks.length-1])}</div>`}
<//>
<${Drop} title="Caja 2 · Programa de Aspersión Semanal" sub="Sube uno o varios archivos; se suman al historial sin borrar años previos." onFiles=${doAsp} files=${aspF}>
<div class="mt-3 text-sm flex items-center gap-3"><span class="text-slate-600">Bloqueos en ${activeYr}: <b class="text-red-600">${nB}</b></span>
${nB>0&&html`<button onClick=${()=>setRestr(r=>{const n={...r};Object.keys(n).forEach(k=>{if(k.startsWith(activeYr+'|')||(activeYr===2026&&isWkKey(k)))delete n[k]});return n})} class="flex items-center gap-1 text-red-600 border border-red-300 rounded px-2 py-1 hover:bg-red-50">${Ic('trash',14)} Vaciar ${activeYr}</button>`}</div>
<//></div>`}

${tab==='asp'&&html`<div key="view-asp">
<div class="flex flex-wrap items-center gap-3 mb-3 text-sm"><label class="font-bold">Año ${activeYr} · Semana:</label>
<select class=${sel} value=${flt} onChange=${e=>setFlt(e.target.value)}><option value="">Todas (SEM 1 – ${weeks.length})</option>${weeks.map(w=>html`<option key=${w.n} value=${w.n}>${wl(w)}</option>`)}</select>
<label class="flex items-center gap-1"><input type="checkbox" checked=${onlyB} onChange=${e=>setOnlyB(e.target.checked)}/> Solo semanas con bloqueos</label></div>
${!weeks.length?html`<div class="p-6 text-center text-slate-500">Primero carga el calendario (pestaña 1).</div>`:html`
<div class="overflow-x-auto bg-white border rounded"><table class="w-full border-collapse"><thead>
<tr><th colSpan="8" class="text-white py-2 text-base" style=${{background:BLUE}}>PROGRAMA DE ASPERSIÓN SEMANAL - ${activeYr}</th></tr>
<tr><th class="border border-slate-400 p-2" style=${{background:YEL,color:BLUE}}>SEMANAS</th>${DL.map(x=>html`<th key=${x} class="border border-slate-400 p-2" style=${{background:YEL,color:BLUE}}>${x}</th>`)}</tr></thead>
<tbody>${vis.map(w=>html`<tr key=${w.n}><td class="border border-slate-300 p-2 font-bold whitespace-nowrap align-top bg-yellow-50">SEM ${w.n}<div class="text-[11px] font-normal text-slate-500">${fR(w.start)} - ${fR(addD(w.start,6))}</div></td>
${D.map((_,d)=>{const a=getRestr(w.n,d);return html`<td key=${d} class="border border-slate-300 align-top p-1 min-w-[125px]">
${a.map(f=>html`<span key=${f} class="inline-flex items-center gap-1 m-0.5 px-2 py-0.5 rounded text-xs font-bold text-white bg-red-600">${f}<button onClick=${()=>rm(w.n,d,f)}>${Ic('x',12)}</button></span>`)}
<select class="text-xs w-full mt-1 border rounded text-slate-400 bg-white" value="" onChange=${e=>add(w.n,d,e.target.value)}><option value="">+ agregar</option>${ALL.filter(f=>!a.includes(f)).map(f=>html`<option key=${f} value=${f}>${f}</option>`)}</select></td>`})}</tr>`)}</tbody></table></div>`}
</div>`}

${tab==='oc'&&html`<div key="view-oc" class="space-y-4">
<${ProvBar} dark=${true}/>
<div class="bg-white border border-slate-300 rounded-lg p-3 shadow-sm"><div class="font-bold text-sm mb-2" style=${{color:DARK}}>Registrar cupo inicial de Orden de Compra (OC) — Proveedor: ${provLabel}</div>
<div class="flex flex-wrap gap-2 items-end text-sm">
<label class="font-bold text-slate-700">OC<input class=${sel+' block w-32 font-normal'} placeholder="40449" value=${ocForm.oc} onChange=${e=>setOcForm(f=>({...f,oc:e.target.value}))}/></label>
<label class="font-bold text-slate-700">Finca<select class=${sel+' block font-normal'} value=${ocForm.finca} onChange=${e=>setOcForm(f=>({...f,finca:e.target.value}))}><option value="">Seleccionar…</option><optgroup label="Orgánicas">${ORG.map(f=>html`<option key=${f}>${f}</option>`)}</optgroup><optgroup label="Convencionales">${CONV.map(f=>html`<option key=${f}>${f}</option>`)}</optgroup></select></label>
<label class="font-bold text-slate-700">Cant. OC (Bultos)<input type="number" min="1" class=${sel+' block w-32 font-normal'} placeholder="1284" value=${ocForm.cant} onChange=${e=>setOcForm(f=>({...f,cant:e.target.value}))}/></label>
<button onClick=${addOcItem} class="px-4 py-1.5 rounded text-white font-bold hover:opacity-90" style=${{background:DARK}}>${Ic('plus',14,'inline')} Guardar cupo OC</button>
${ocMsg&&html`<span class="text-xs font-bold text-slate-700">${ocMsg}</span>`}
</div></div>

<div class="flex flex-wrap items-center justify-between gap-2">
  <div class="flex gap-1.5 flex-wrap items-center">
  ${[['lista','Lista de OC / Pendientes ('+viewOcPend.length+')'],['tablero','Tablero por OC'],['hist','Historial']].map(([k,l])=>html`<button key=${k} onClick=${()=>setOcSub(k)} class=${'px-3 py-1.5 rounded text-xs font-bold border '+(ocSub===k?'text-white':'bg-white text-slate-700 border-slate-300 hover:bg-slate-100')} style=${ocSub===k?{background:DARK,borderColor:DARK}:{}}>${l}</button>`)}
  </div>
  <div class="flex gap-2 flex-wrap items-center">
    <${TypeSwitch}/>
    <${SemToggleBtn}/>
  </div>
</div>

${ocSub==='lista'&&html`<div class="overflow-x-auto bg-white border border-slate-300 rounded shadow-sm"><table class="w-full border-collapse">
<thead><tr><th colSpan="5" class="py-2 text-white text-sm" style=${{background:DARK}}>LISTA DE ÓRDENES DE COMPRA Y PENDIENTES (${typeLabel}) — ${provLabel}</th></tr>
<tr class="text-white" style=${{background:HDR}}><th class="p-2 border border-slate-500">OC</th><th class="p-2 border border-slate-500">TOTAL PEDIDO</th><th class="p-2 border border-slate-500">TOTAL ENTREGADO</th><th class="p-2 border border-slate-500">DISPONIBLE / PEND</th><th class="p-2 border border-slate-500">ESTADO</th></tr></thead>
<tbody>${viewListaOc.length===0?html`<tr><td colSpan="5" class="p-6 text-center text-slate-500">No hay órdenes de compra de fincas ${typeLabel.toLowerCase()} registradas para ${provLabel}.</td></tr>`:viewListaOc.map(r=>{
  const hasPend=r.pend>0&&r.pendRows.length>0;
  const isOpen=hasPend&&!!expOc[r.oc];
  const subTot=hasPend?sumRows(r.pendRows):null;
  return html`<${React.Fragment} key=${r.oc}>
    <tr onClick=${()=>hasPend&&toggleOc(r.oc)} class=${'text-center bg-white '+(hasPend?'cursor-pointer hover:bg-amber-50/40':'')}>
      <td class="border border-slate-200 p-2 font-bold text-slate-800">
        ${hasPend?html`<span class="inline-flex items-center gap-1.5"><span class="text-slate-500 text-xs">${isOpen?'▾':'▸'}</span>${r.oc}</span>`:r.oc}
      </td>
      <td class="border border-slate-200 p-2 text-slate-700">${fmtN(r.pedido)}</td>
      <td class="border border-slate-200 p-2 text-slate-700">${fmtN(r.entregado)}</td>
      <td class="border border-slate-200 p-2 font-bold text-slate-900">${fmtN(r.pend)}</td>
      <td class=${'border border-slate-200 p-2 font-bold '+(r.estado==='AGOTADA'?'bg-emerald-100 text-emerald-800':'bg-amber-100 text-amber-800')}>${r.estado}</td>
    </tr>
    ${isOpen&&html`<tr><td colSpan="5" class="bg-slate-100 p-3 border border-slate-300">
      <div class="text-xs font-bold mb-1.5 text-slate-700">Fincas pendientes de la OC ${r.oc} (${r.pendRows.length}) — puedes editar CANT. OC directamente:</div>
      <div class="overflow-x-auto bg-white border border-slate-300 rounded"><table class="w-full border-collapse">
        <thead><tr class="text-white text-xs" style=${{background:HDR}}><th class="p-1.5 border border-slate-500">FINCA</th><th class="p-1.5 border border-slate-500">CANT. OC</th>${visibleSemLabels.map(s=>html`<th key=${s} class="p-1.5 border border-slate-500">${s}</th>`)}<th class="p-1.5 border border-slate-500">BTOS ENTREGADOS</th><th class="p-1.5 border border-slate-500">%</th><th class="p-1.5 border border-slate-500">PEND</th></tr></thead>
        <tbody>${r.pendRows.map(pr=>html`<tr key=${pr.id} class="text-center text-xs bg-white"><td class="border border-slate-200 p-1.5 text-left font-bold text-slate-800">${pr.finca}</td><td class="border border-slate-200 p-1">${editCant(pr.id,pr.cant)}</td>${visibleSemLabels.map(s=>html`<td key=${s} class="border border-slate-200 p-1.5">${fmtN(pr.bySem[s])}</td>`)}<td class="border border-slate-200 p-1.5 font-bold">${fmtN(pr.delivered)}</td><td class="border border-slate-200 p-1.5">${pr.pct}%</td><td class="border border-slate-200 p-1.5 font-bold bg-amber-100 text-amber-800">${fmtN(pr.pend)}</td></tr>`)}</tbody>
        <tfoot><tr class="text-center text-xs font-bold bg-slate-200 text-slate-900"><td class="border border-slate-300 p-1.5 text-right">TOTAL PENDIENTE OC ${r.oc}:</td><td class="border border-slate-300 p-1.5">${fmtN(subTot.cant)}</td>${visibleSemLabels.map(s=>html`<td key=${s} class="border border-slate-300 p-1.5">${fmtN(subTot.bySem[s])}</td>`)}<td class="border border-slate-300 p-1.5">${fmtN(subTot.delivered)}</td><td class="border border-slate-300 p-1.5">${subTot.pct}%</td><td class="border border-slate-300 p-1.5">${fmtN(subTot.pend)}</td></tr></tfoot>
      </table></div>
    </td></tr>`}
  <//>`;
})}</tbody></table></div>`}

${ocSub==='tablero'&&html`<div class="bg-white border border-slate-300 rounded shadow-sm p-4 space-y-4">
<div class="flex flex-wrap items-center justify-between gap-2 text-sm">
  <div class="font-bold text-base" style=${{color:DARK}}>${tableroTitle}</div>
  <div class="flex flex-wrap items-center gap-2">
    <span class="font-bold text-slate-700">Vista:</span>
    <select class=${sel+' font-bold'} value=${viewCurSelOc} onChange=${e=>{setSelOc(e.target.value);setRowOcMap({})}}>
      <option value="ALL">Todas las OC (Combinado)</option>
      ${viewUniqueOcs.map(o=>html`<option key=${o} value=${o}>OC ${o}</option>`)}
    </select>
    ${Object.keys(rowOcMap).length>0&&html`<button onClick=${()=>setRowOcMap({})} class="px-2 py-1 text-xs rounded border border-slate-300 bg-slate-100 hover:bg-slate-200 font-bold text-slate-700">Restablecer</button>`}
  </div>
</div>
<div class="overflow-x-auto"><table class="w-full border-collapse">
<thead><tr class="text-white" style=${{background:HDR}}><th class="p-2 border border-slate-500">OC</th><th class="p-2 border border-slate-500">FINCA</th><th class="p-2 border border-slate-500">CANT. OC</th>${visibleSemLabels.map(s=>html`<th key=${s} class="p-2 border border-slate-500">${s}</th>`)}<th class="p-2 border border-slate-500">BTOS ENTREGADOS</th><th class="p-2 border border-slate-500">%</th><th class="p-2 border border-slate-500">PEND</th></tr></thead>
<tbody>${viewTableroRows.length===0?html`<tr><td colSpan=${6+visibleSemLabels.length} class="p-6 text-center text-slate-500">No hay registros de fincas ${typeLabel.toLowerCase()} para mostrar.</td></tr>`:viewTableroRows.map(r=>{
  const altOcs=viewUniqueOcs.filter(o=>o===r.oc||viewOcHist.some(x=>x.oc===o&&x.finca===r.finca));
  return html`<tr key=${r._baseId+'-'+r.oc} class="text-center bg-white">
    <td class="border border-slate-200 p-1 font-bold text-slate-800">
      ${altOcs.length>1?html`<select class="border border-slate-300 rounded px-1.5 py-0.5 text-xs font-bold bg-white cursor-pointer" value=${r.oc} onChange=${e=>setRowOcMap(m=>({...m,[r._baseId]:e.target.value}))}>${altOcs.map(o=>html`<option key=${o} value=${o}>${o}</option>`)}</select>`:r.oc}
    </td>
    <td class="border border-slate-200 p-1.5 text-left font-bold text-slate-800">${r.finca}</td>
    <td class="border border-slate-200 p-1">${editCant(r.id,r.cant)}</td>
    ${visibleSemLabels.map(s=>html`<td key=${s} class="border border-slate-200 p-1.5">${fmtN(r.bySem[s])}</td>`)}
    <td class="border border-slate-200 p-1.5">${fmtN(r.delivered)}</td>
    <td class="border border-slate-200 p-1.5">${r.pct}%</td>
    <td class=${'border border-slate-200 p-1.5 font-bold '+(r.pend>0?'bg-amber-100 text-amber-800':'bg-emerald-100 text-emerald-800')}>${fmtN(r.pend)}</td>
  </tr>`;
})}</tbody>
${viewTableroRows.length>0&&html`<tfoot><tr class="text-center font-bold bg-slate-100 text-slate-900"><td class="border border-slate-300 p-1.5"></td><td class="border border-slate-300 p-1.5 text-right">TOTAL:</td><td class="border border-slate-300 p-1.5">${fmtN(viewTotTab.cant)}</td>${visibleSemLabels.map(s=>html`<td key=${s} class="border border-slate-300 p-1.5">${fmtN(viewTotTab.bySem[s])}</td>`)}<td class="border border-slate-300 p-1.5">${fmtN(viewTotTab.delivered)}</td><td class="border border-slate-300 p-1.5">${viewTotTab.pct}%</td><td class="border border-slate-300 p-1.5">${fmtN(viewTotTab.pend)}</td></tr></tfoot>`}</table></div>
${viewTableroRows.length>0&&html`<div class="space-y-2 pt-2"><div class="font-bold text-sm" style=${{color:DARK}}>Bultos Pedidos vs Entregados por Finca (${typeLabel}) — ${provLabel}</div>
${viewTableroRows.map(r=>html`<div key=${'bar-'+r._baseId+'-'+r.oc} class="text-xs"><div class="flex justify-between font-bold text-slate-700 mb-0.5"><span>${r.finca} (OC ${r.oc})</span><span>${fmtN(r.delivered)} / ${fmtN(r.cant)} (${r.pct}%)</span></div><div class="w-full h-4 bg-slate-200 rounded overflow-hidden"><div class="h-full bg-emerald-600" style=${{width:Math.min(100,r.pct)+'%'}}></div></div></div>`)}</div>`}</div>`}

${ocSub==='hist'&&html`<div class="overflow-x-auto bg-white border border-slate-300 rounded shadow-sm"><table class="w-full border-collapse">
<thead><tr><th colSpan=${8+visibleSemLabels.length} class="py-2 text-white text-sm" style=${{background:DARK}}>HISTORIAL COMPLETO DE OC (${typeLabel}) — ${provLabel}</th></tr>
<tr class="text-white" style=${{background:HDR}}><th class="p-2 border border-slate-500">OC</th><th class="p-2 border border-slate-500">FINCA</th><th class="p-2 border border-slate-500">CANT. OC</th>${visibleSemLabels.map(s=>html`<th key=${s} class="p-2 border border-slate-500">${s}</th>`)}<th class="p-2 border border-slate-500">BTOS ENTREGADOS</th><th class="p-2 border border-slate-500">%</th><th class="p-2 border border-slate-500">PEND</th><th class="p-2 border border-slate-500">ORDEN_PEND</th><th class="p-2 border border-slate-500"></th></tr></thead>
<tbody>${viewOcHist.length===0?html`<tr><td colSpan=${8+visibleSemLabels.length} class="p-6 text-center text-slate-500">No hay historial de fincas ${typeLabel.toLowerCase()} para ${provLabel}.</td></tr>`:viewOcHist.map(r=>html`<tr key=${r.id} class="text-center bg-white hover:bg-slate-50"><td class="border border-slate-200 p-1.5 font-bold text-slate-800">${r.oc}</td><td class="border border-slate-200 p-1.5 text-left font-bold text-slate-800">${r.finca}</td><td class="border border-slate-200 p-1">${editCant(r.id,r.cant)}</td>${visibleSemLabels.map(s=>html`<td key=${s} class="border border-slate-200 p-1.5">${fmtN(r.bySem[s])}</td>`)}<td class="border border-slate-200 p-1.5">${fmtN(r.delivered)}</td><td class="border border-slate-200 p-1.5">${r.pct}%</td><td class=${'border border-slate-200 p-1.5 font-bold '+(r.pend>0?'bg-amber-100 text-amber-800':'bg-emerald-100 text-emerald-800')}>${fmtN(r.pend)}</td><td class="border border-slate-200 p-1.5">${r.ordenPend}</td><td class="border border-slate-200 p-1.5"><button onClick=${()=>delOcItem(r.id)} class="text-slate-400 hover:text-red-600 transition-colors" title="Eliminar cupo">${Ic('trash',14)}</button></td></tr>`)}</tbody></table></div>`}
</div>`}

${tab==='desp'&&html`<div key="view-desp">
<${ProvBar}/>
${!weeks.length?html`<div class="p-6 text-center text-slate-500">Primero carga el calendario (pestaña 1).</div>`:html`
<div class="bg-white border rounded-lg p-3 mb-3"><div class="grid grid-cols-2 md:grid-cols-8 gap-2 items-end text-sm">
<label class="md:col-span-2 font-bold">Semana (${activeYr})<select class=${sel+' w-full font-normal'} value=${form.w} onChange=${e=>setF('w',e.target.value)}>${weeks.map(w=>html`<option key=${w.n} value=${w.n}>${wl(w)}</option>`)}</select></label>
<label class="font-bold">Día<select class=${sel+' w-full font-normal'} value=${form.d} onChange=${e=>setF('d',e.target.value)}>${DL.slice(0,5).map((x,i)=>html`<option key=${i} value=${i}>${x}${fw?' '+fR(addD(fw.start,i)):''}</option>`)}</select></label>
<label class="font-bold">Placas<input class=${sel+' w-full font-normal'} placeholder="WNQ-072" value=${form.placa} onChange=${e=>setF('placa',e.target.value)}/></label>
<label class="font-bold">OC<input class=${sel+' w-full font-normal'} placeholder="40449" value=${form.oc} onChange=${e=>setF('oc',e.target.value)}/></label>
<label class="font-bold">Factura <span class="font-normal text-slate-400">(opc.)</span><input class=${sel+' w-full font-normal'} placeholder="FE. No 50123" value=${form.factura} onChange=${e=>setF('factura',e.target.value)}/></label>
<label class="font-bold">Bultos (BTOS)<input type="number" min="0" class=${sel+' w-full font-normal'} placeholder="630" value=${form.btos} onChange=${e=>setF('btos',e.target.value)}/></label>
<label class="font-bold">Finca destino<select class=${sel+' w-full font-normal '+(live?'border-red-600 bg-red-50 text-red-700':'')} value=${form.finca} onChange=${e=>setF('finca',e.target.value)}><option value="">Seleccionar…</option>
<optgroup label="Orgánicas">${ORG.map(f=>html`<option key=${f}>${f}</option>`)}</optgroup><optgroup label="Convencionales">${CONV.map(f=>html`<option key=${f}>${f}</option>`)}</optgroup></select></label></div>
<div class="mt-3 flex flex-wrap items-center gap-3"><button onClick=${reg} class="flex items-center gap-1 px-4 py-2 rounded-lg text-white font-bold" style=${{background:BLUE}}>${Ic('plus',16)} Registrar despacho</button>
${live&&!err&&html`<span class="text-red-600 text-sm font-bold">${Ic('warn',16,'inline')} Finca en aspersión este día.</span>`}
${ok&&html`<span class="text-emerald-700 text-sm font-bold">${ok}</span>`}</div>
${err&&html`<div class="mt-3 rounded-lg bg-red-600 text-white font-bold px-4 py-3">${err}</div>`}</div>
<div class="overflow-x-auto bg-white border rounded"><table class="border-collapse w-full" style=${{minWidth:1320}}><thead>
<tr><th colSpan="21" class="text-white py-2 text-base" style=${{background:BLUE}}>PROGRAMACIÓN DE DESPACHOS (${provLabel}) - ${activeYr}</th></tr><tr><th class="border border-slate-400"></th>${DL.slice(0,5).map(x=>html`<th key=${x} colSpan="4" class="border border-slate-400 py-1" style=${{background:'#FFFF00'}}>${x.replace('É','E')}</th>`)}</tr>
<tr><th class="border border-slate-400 bg-slate-300 px-2">SEM</th>${[0,1,2,3,4].map(d=>html`<${React.Fragment} key=${d}><th class="border border-slate-400 bg-slate-300 px-1">PLACAS</th><th class="border border-slate-400 bg-slate-300 px-1">OC</th><th class="border border-slate-400 bg-slate-300 px-1">BTOS</th><th class="border border-slate-400 bg-slate-300 px-1">${fw?D[d]+' '+fX(addD(fw.start,d)):D[d]}</th><//>`)}</tr></thead>
<tbody>${Array.from({length:nrows},(_,i)=>html`<tr key=${i}>${i===0&&html`<td rowSpan=${nrows} class="border border-slate-400 text-center font-bold text-lg w-12">${fw?fw.n:''}</td>`}
${[0,1,2,3,4].map(d=>{const k=keyFor(fw?fw.n:0,d),e=getDesp(dm,fw?fw.n:0,d)[i];const bad=e&&getRestr(fw?fw.n:0,d).includes(e.finca);
return html`<${React.Fragment} key=${d}><td class=${'border border-slate-300 h-7 '+(e&&!e.placa?'bg-amber-50':'')}>${e&&html`<input value=${e.placa} placeholder="placa" onChange=${ev=>setE(k,i,{placa:ev.target.value.toUpperCase()})} class="w-full px-1 bg-transparent outline-none focus:bg-yellow-50" style=${{minWidth:75}}/>`}</td><td class="border border-slate-300 font-bold text-center">${e&&html`<input value=${e.oc} onChange=${ev=>setE(k,i,{oc:ev.target.value})} class="w-full px-1 bg-transparent outline-none text-center font-bold focus:bg-yellow-50" style=${{minWidth:55}}/>`}</td>
<td class="border border-slate-300 text-center p-0.5 align-middle" style=${{minWidth:88}}>${e&&html`<div class="flex flex-col leading-tight"><input value=${e.factura||''} placeholder="FE. No..." onChange=${ev=>setE(k,i,{factura:ev.target.value})} class="w-full px-0.5 text-[10px] text-slate-600 font-semibold text-center bg-transparent outline-none focus:bg-yellow-50 border-b border-dashed border-slate-200 placeholder:text-slate-300"/><input type="number" min="0" value=${e.btos||''} placeholder="0" onChange=${ev=>setE(k,i,{btos:ev.target.value})} class="w-full px-0.5 bg-transparent outline-none text-center font-bold focus:bg-yellow-50"/></div>`}</td>
<td class=${'border border-slate-300 px-1 font-bold '+(e?(bad?'bg-red-600 text-white':bdg(e.finca)):'')}>${e&&html`<span class="flex justify-between gap-1">${e.finca}<button onClick=${()=>delE(k,i)}>${Ic('x',12)}</button></span>`}</td><//>`})}</tr>`)}</tbody></table></div>`}
</div>`}

</div></main></div><//>`}
