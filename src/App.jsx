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

const BLUE='#0054A6',YEL='#FFD100',DARK='#2C4A63';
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
const PAT=[...Object.keys(CN).map(k=>[k,CN[k]]),['LA CEIBA','CEIBA'],['VIJAGUAL BUFFER','VIJAGUAL'],['MERCEDES','LAS MERCEDES'],['JOSEFINA MARIA TERESA','JOSEFINA MT'],['JOSEFIN
