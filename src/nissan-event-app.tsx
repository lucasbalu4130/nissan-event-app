import { useState, useMemo, useEffect, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

const P = {
  bg:"#06060a",s0:"#0b0b10",s1:"#0f0f17",s2:"#14141e",s3:"#1a1a26",
  b0:"#1e1e2c",b1:"#282838",b2:"#333348",
  r:"#C3002F",rg:"rgba(195,0,47,0.12)",rd:"rgba(195,0,47,0.06)",
  t:"#eeeef4",td:"#74748c",tf:"#2e2e40",
  ok:"#166534",okl:"#4ade80",okd:"rgba(22,163,52,0.15)",
  wn:"#92400e",wnl:"#fbbf24",wnd:"rgba(245,158,11,0.12)",
  in:"#1e3a8a",inl:"#93c5fd",ind:"rgba(59,130,246,0.12)",
};

const Ic = {
  dashboard:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/></svg>,
  handout:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="7.5" cy="9" r="4.5"/><path d="M13 9h8M17 7l4 2-4 2"/><path d="M4 21c0-2.5 1.5-4 3.5-4"/></svg>,
  fleet:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M5 14l1.3-4.5h11.4L19 14v4H5v-4z"/><circle cx="8" cy="19" r="1.5"/><circle cx="16" cy="19" r="1.5"/><path d="M2 14h2m16 0h2"/></svg>,
  guests:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="9" cy="7" r="4"/><path d="M2 21v-1a7 7 0 0114 0v1"/><circle cx="19" cy="7" r="3"/><path d="M22 20v-1a5 5 0 00-3-4.5"/></svg>,
  routes:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="4" cy="18" r="2"/><circle cx="20" cy="6" r="2"/><path d="M4 16c0 0 2-4 7-4s9-6 9-6"/></svg>,
  tracking:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M12 2C8.13 2 5 5.13 5 9c0 5.25 7 13 7 13s7-7.75 7-13c0-3.87-3.13-7-7-7z"/><circle cx="12" cy="9" r="2.5"/></svg>,
  lineup:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M8 6h13M8 12h13M8 18h13"/><circle cx="4" cy="6" r="1.2" fill="currentColor" stroke="none"/><circle cx="4" cy="12" r="1.2" fill="currentColor" stroke="none"/><circle cx="4" cy="18" r="1.2" fill="currentColor" stroke="none"/></svg>,
  status:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/></svg>,
  nfc:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2"/><path d="M9 12c0-1.66 1.34-3 3-3s3 1.34 3 3-1.34 3-3 3"/><circle cx="12" cy="12" r="1" fill="currentColor" stroke="none"/></svg>,
  qr:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><rect x="3" y="3" width="8" height="8"/><rect x="13" y="3" width="8" height="8"/><rect x="3" y="13" width="8" height="8"/><rect x="5" y="5" width="4" height="4" fill="currentColor" stroke="none" rx="0.5"/><rect x="15" y="5" width="4" height="4" fill="currentColor" stroke="none" rx="0.5"/><rect x="5" y="15" width="4" height="4" fill="currentColor" stroke="none" rx="0.5"/><path d="M15 13v2h2m2-2v2m-4 2h2v2m2-2h2"/></svg>,
  search:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="11" cy="11" r="7"/><path d="M21 21l-5-5"/></svg>,
  check:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" {...p}><polyline points="20 6 9 17 4 12"/></svg>,
  close:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" {...p}><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>,
  dl:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>,
  swap:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M7 16V4m0 0L3 8m4-4l4 4M17 8v12m0 0l4-4m-4 4l-4-4"/></svg>,
  person:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="12" cy="8" r="4"/><path d="M4 20c0-4.4 3.6-8 8-8s8 3.6 8 8"/></svg>,
  car:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M5 14l1.3-4.5h11.4L19 14v4H5v-4z"/><circle cx="8" cy="19" r="1.5"/><circle cx="16" cy="19" r="1.5"/><path d="M2 14h2m16 0h2"/></svg>,
  nav:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><polygon points="3 11 22 2 13 21 11 13 3 11"/></svg>,
  fuel:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M3 22V4a1 1 0 011-1h9a1 1 0 011 1v9.34"/><path d="M7 22v-5h3v5"/><path d="M14 9h1a2 2 0 012 2v3a1 1 0 001 1 1 1 0 001-1V7l-3-3"/></svg>,
  clean:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M3 6h18M3 12h18M3 18h18"/><circle cx="7" cy="6" r="2" fill="currentColor" stroke="none" opacity="0.6"/><circle cx="17" cy="12" r="2" fill="currentColor" stroke="none" opacity="0.6"/><circle cx="10" cy="18" r="2" fill="currentColor" stroke="none" opacity="0.6"/></svg>,
  park:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><rect x="3" y="3" width="18" height="18" rx="1"/><path d="M9 17V7h4a3 3 0 010 6H9"/></svg>,
  setup:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="12" cy="12" r="3"/><path d="M19.07 4.93l-1.41 1.41M21 12h-2M19.07 19.07l-1.41-1.41M12 21v-2M4.93 19.07l1.41-1.41M3 12h2M4.93 4.93l1.41 1.41M12 3v2"/></svg>,
  alert:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M10.29 3.86L1.82 18a2 2 0 001.71 3h16.94a2 2 0 001.71-3L13.71 3.86a2 2 0 00-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>,
  time:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><circle cx="12" cy="12" r="9"/><polyline points="12 7 12 12 16 14"/></svg>,
  battery:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><rect x="2" y="7" width="18" height="10" rx="1"/><path d="M22 11v2"/></svg>,
  image:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg>,
  note:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/><polyline points="10 9 9 9 8 9"/></svg>,
  trash:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 01-2 2H8a2 2 0 01-2-2L5 6"/><path d="M10 11v6M14 11v6"/><path d="M9 6V4h6v2"/></svg>,
  expand:(p)=><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" {...p}><path d="M15 3h6v6M9 21H3v-6M21 3l-7 7M3 21l7-7"/></svg>,
};

const RED = "#C3002F";
const MOTO = [
  {key:"140 AT",hp:140,trans:"AT",fuel:"Petrol",label:"1.3T · 140 HP · AT",color:"#93c5fd"},
  {key:"190 AT",hp:190,trans:"AT",fuel:"Petrol",label:"1.5 VC-T · 190 HP · AT",color:RED},
  {key:"190 MT",hp:190,trans:"MT",fuel:"Petrol",label:"1.5 VC-T · 190 HP · MT",color:"#fbbf24"},
];
const STOPS=[
  {id:1,name:"Stop 1",sub:"Km 12",type:"driver",label:"Driver Change",route:"1A",color:"#93c5fd"},
  {id:2,name:"Stop 2",sub:"Km 28",type:"car",label:"Car Change",route:"1A",color:"#fbbf24"},
  {id:3,name:"Stop 3",sub:"Km 40 · Coffee",type:"driver",label:"Driver Change",route:"1A",color:"#93c5fd"},
  {id:4,name:"Stop 4",sub:"Vila Real",type:"driver",label:"Driver Change",route:"1B",color:"#93c5fd"},
  {id:5,name:"Stop 5",sub:"Km 28",type:"car",label:"Car Change",route:"1B",color:"#fbbf24"},
  {id:6,name:"Stop 6",sub:"Faro · End",type:"handback",label:"Hand Back",route:"1B",color:"#4ade80"},
];
const GRADES=["Tekna","Tekna+","N-Design","N-Design","N-Sport","Tekna"];
const EXT=["Magnetic Blue","Pearl White","Gun Metallic","Aurora Red","Platinum Silver","Storm White","Deep Ocean Blue"];
const INT=["Black Alcantara","Dark Umber","Titanium Grey"];
const LOC_SVG=[[185,490],[310,468],[462,438],[595,398],[880,275],[760,335],[595,388],[185,482]];
const LOC_NAMES=["Base – Faro","Route 1A · km 12","Route 1A · km 28","Route 1A · km 40","Vila Real","Route 1B · km 12","Route 1B · km 28","Faro – Return"];

const mkStatus=()=>({
  navProgrammed:Math.random()>.45,setupComplete:Math.random()>.5,
  carParked:Math.random()>.4,cleaned:Math.random()>.35,
  refuelled:Math.random()>.3,isDirty:false,
  damageNotes:"",damagePhotos:[],
});

const buildPress=()=>{const d=[5,25,10];let n=1,out=[];MOTO.forEach((m,mi)=>{for(let i=0;i<d[mi];i++){const li=Math.floor(Math.random()*LOC_NAMES.length);const[lx,ly]=LOC_SVG[li];out.push({id:n,number:n,type:"press",model:"QASHQAI",exterior:EXT[n%EXT.length],interior:INT[n%INT.length],vin:`SJNTBAJ12U2${990300+n}`,grade:GRADES[(n+mi)%GRADES.length],trans:m.trans,hp:m.hp,fuel:m.fuel,motoKey:m.key,soc:Math.floor(Math.random()*75+20),driver:null,checkIn:null,passengers:[],locIdx:li,x:lx+(Math.random()-0.5)*20,y:ly+(Math.random()-0.5)*15,lastUpdate:new Date(),moving:Math.random()>.5,status:mkStatus()});n++;}});return out;};
const buildStaff=()=>{const roles=["PR Comms","PR Comms","Logistics","Airport Team","Photo/Video","Photo/Video","Technical","Support Car","Support Car","Production"];return roles.map((role,i)=>({id:100+i,number:i+1,type:"staff",model:i%3===0?"ARIYA":"QASHQAI",exterior:EXT[(i+2)%EXT.length],vin:`SJNTBAJ12U2${990500+i}`,grade:i%3===0?"N-Design":"Tekna",trans:"AT",hp:i%3===0?218:190,fuel:i%3===0?"EV":"Petrol",motoKey:i%3===0?"EV":"190 AT",role,soc:Math.floor(Math.random()*75+20),driver:null,passengers:[],locIdx:Math.floor(Math.random()*LOC_NAMES.length),status:mkStatus()}));};
const FNAMES=["Carlos","María","Juan","Ana","Pedro","Laura","Miguel","Sofía","Alejandro","Isabel","Roberto","Carmen","Francisco","Elena","Antonio","Pilar","Manuel","Cristina","Diego","Patricia","Álvaro","Natalia","Sergio","Raquel","Javier","Mónica","Adrián","Beatriz","Rubén","Marta","Iván","Nuria","Óscar","Lucía","Víctor","Sara","Pablo","Eva","Héctor","Irene"];
const LNAMES=["García","Martínez","López","Sánchez","González","Pérez","Rodríguez","Fernández","Torres","Ramírez","Flores","Rivera","Morales","Ortiz","Castro","Reyes","Herrera","Jiménez","Moreno","Álvarez"];
const buildGuests=()=>Array.from({length:250},(_,i)=>({id:i+1,name:`${FNAMES[i%FNAMES.length]} ${LNAMES[i%LNAMES.length]}`,group:`Group ${Math.floor(i/10)+1}`,company:["BMW Group","Audi AG","Mercedes-Benz","Toyota","Honda","Volvo","Ford","Renault","Stellantis","Volkswagen"][i%10]}));

const fmtTime=d=>d?new Date(d).toLocaleTimeString("en-GB",{hour:"2-digit",minute:"2-digit",second:"2-digit"}):"—";
const fmtAgo=d=>{const s=Math.floor((Date.now()-new Date(d))/1000);return s<60?`${s}s`:s<3600?`${Math.floor(s/60)}m`:`${Math.floor(s/3600)}h`;};
const padNum=n=>`#${String(n).padStart(2,"0")}`;
const motoOf=key=>MOTO.find(m=>m.key===key)||{color:P.td,label:key};
const isReady=c=>c.status.navProgrammed&&c.status.setupComplete&&c.status.carParked&&c.status.cleaned&&c.status.refuelled;

// ─── SoC BAR ─────────────────────────────────────────────────────────────────
const socColor=v=>v>=60?"#4ade80":v>=25?"#fbbf24":"#f87171";
const SoCBar=({soc,compact,isEV})=>{
  const col=socColor(soc);
  if(compact){
    return(
      <div style={{display:"flex",alignItems:"center",gap:4}}>
        <Ic.battery width={9} height={9} style={{color:col,flexShrink:0}}/>
        <div style={{flex:1,height:3,background:P.tf,borderRadius:1.5,overflow:"hidden",minWidth:32}}>
          <div style={{width:`${soc}%`,height:"100%",background:col,borderRadius:1.5,transition:"width 0.4s"}}/>
        </div>
        <span style={{fontSize:8,color:col,fontWeight:700,fontFamily:"monospace",minWidth:26}}>{soc}%</span>
        {isEV&&<span style={{fontSize:7,color:P.td,letterSpacing:0.5}}>EV</span>}
      </div>
    );
  }
  return(
    <div style={{display:"flex",alignItems:"center",gap:7}}>
      <Ic.battery width={12} height={12} style={{color:col,flexShrink:0}}/>
      <div style={{flex:1,height:5,background:P.tf,borderRadius:2.5,overflow:"hidden",position:"relative"}}>
        <div style={{width:`${soc}%`,height:"100%",background:col,borderRadius:2.5,transition:"width 0.5s"}}/>
      </div>
      <span style={{fontSize:10,color:col,fontWeight:700,fontFamily:"monospace",minWidth:32}}>{soc}%{isEV?" EV":""}</span>
    </div>
  );
};

const NissanLogo=({size=34})=><svg width={size} height={size} viewBox="0 0 100 100" fill="none"><circle cx="50" cy="50" r="48" stroke={RED} strokeWidth="3.5" fill="none"/><rect x="10" y="44" width="80" height="12" fill={RED}/><text x="50" y="43" textAnchor="middle" fill="white" fontSize="18" fontWeight="700" fontFamily="Arial,sans-serif">NISSAN</text></svg>;
const Badge=({label,color})=><span style={{background:color+"22",color,border:`1px solid ${color}44`,borderRadius:3,padding:"2px 7px",fontSize:11,fontWeight:600,letterSpacing:0.8,whiteSpace:"nowrap"}}>{label}</span>;
const fmtTimestamp=()=>new Date().toLocaleString("en-GB",{day:"2-digit",month:"short",hour:"2-digit",minute:"2-digit"});

const STATUS_CHECKS=[
  {k:"navProgrammed",l:"NAV",icon:Ic.nav,dept:"nav"},
  {k:"setupComplete",l:"SETUP",icon:Ic.setup,dept:"nav"},
  {k:"carParked",l:"PARK",icon:Ic.park,dept:"nav"},
  {k:"cleaned",l:"CLEAN",icon:Ic.clean,dept:"care"},
  {k:"refuelled",l:"FUEL",icon:Ic.fuel,dept:"care"},
];
const StatusBar=({car,compact})=>{
  const ready=isReady(car);
  return(
    <div style={{display:"flex",alignItems:"center",gap:compact?4:7}}>
      {STATUS_CHECKS.map(c=>{const on=car.status[c.k];return(
        <div key={c.k} style={{display:"flex",flexDirection:"column",alignItems:"center",gap:2}}>
          <div style={{width:compact?5:7,height:compact?5:7,borderRadius:"50%",background:on?P.okl:P.tf,transition:"background 0.2s"}}/>
          {!compact&&<span style={{fontSize:7,color:on?P.okl:P.td,letterSpacing:0.8,fontWeight:600}}>{c.l}</span>}
        </div>
      );})}
      {!compact&&<div style={{marginLeft:3,padding:"1px 6px",background:ready?P.okd:P.rd,border:`1px solid ${ready?P.okl+"44":RED+"33"}`,borderRadius:2,fontSize:8,color:ready?P.okl:P.td,letterSpacing:1,fontWeight:700}}>{ready?"READY":"PENDING"}</div>}
    </div>
  );
};

// ─── QR SCANNER ───────────────────────────────────────────────────────────────
const QRScan=({onResult})=>{
  const vr=useRef(null);const cr=useRef(null);const ra=useRef(null);const sr=useRef(null);
  const[st,setSt]=useState("loading");const[err,setErr]=useState("");
  const stop=useCallback(()=>{if(ra.current)cancelAnimationFrame(ra.current);if(sr.current)sr.current.getTracks().forEach(t=>t.stop());},[]);
  const scan=useCallback((ctx,vid)=>{if(vid.readyState===vid.HAVE_ENOUGH_DATA){const{videoWidth:w,videoHeight:h}=vid;cr.current.width=w;cr.current.height=h;ctx.drawImage(vid,0,0,w,h);const img=ctx.getImageData(0,0,w,h);const code=window.jsQR&&window.jsQR(img.data,w,h);if(code?.data){stop();onResult(code.data);return;}}ra.current=requestAnimationFrame(()=>scan(ctx,vid));},[onResult,stop]);
  useEffect(()=>{let m=true;const init=async()=>{if(!window.jsQR){await new Promise((res,rej)=>{const s=document.createElement("script");s.src="https://cdnjs.cloudflare.com/ajax/libs/jsQR/1.4.0/jsQR.min.js";s.onload=res;s.onerror=rej;document.head.appendChild(s);});}if(!m)return;try{const stream=await navigator.mediaDevices.getUserMedia({video:{facingMode:"environment"}});sr.current=stream;if(vr.current){vr.current.srcObject=stream;await vr.current.play();}setSt("active");const ctx=cr.current.getContext("2d");scan(ctx,vr.current);}catch(e){setSt("error");setErr(e.name==="NotAllowedError"?"Camera access denied":"Camera unavailable — use manual search");}};init();return()=>{m=false;stop();};},[scan,stop]);
  return(
    <div style={{display:"flex",flexDirection:"column",alignItems:"center",gap:10}}>
      <canvas ref={cr} style={{display:"none"}}/>
      {st==="loading"&&<div style={{padding:24,color:P.td,fontSize:11,letterSpacing:1}}>INITIALISING CAMERA</div>}
      {st==="error"&&<div style={{padding:16,color:"#f87171",fontSize:11,textAlign:"center",maxWidth:240}}>{err}</div>}
      {st==="active"&&(
        <div style={{position:"relative",width:"100%",maxWidth:280,borderRadius:6,overflow:"hidden"}}>
          <video ref={vr} style={{width:"100%",display:"block"}} playsInline muted/>
          <div style={{position:"absolute",inset:0,display:"flex",alignItems:"center",justifyContent:"center",pointerEvents:"none"}}>
            <div style={{width:160,height:160,border:`2px solid ${RED}`,position:"relative"}}>
              {[[0,0,1,0],[0,0,0,1],[1,1,-1,0],[1,1,0,-1]].map(([t,l,dt,dl],i)=><div key={i} style={{position:"absolute",top:t===0?-1:"auto",bottom:t===1?-1:"auto",left:l===0?-1:"auto",right:l===1?-1:"auto",width:dt===0?2:18,height:dl===0?2:18,background:RED}}/>)}
            </div>
          </div>
        </div>
      )}
      {st==="active"&&<button onClick={()=>{stop();onResult("GUEST_"+(Math.floor(Math.random()*250+1)));}} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:4,padding:"4px 10px",cursor:"pointer",fontSize:9,letterSpacing:1}}>SIMULATE QR SCAN</button>}
    </div>
  );
};

const NFCScan=({onResult})=>{
  const[st,setSt]=useState("scanning");const rr=useRef(null);
  useEffect(()=>{
    if(!("NDEFReader" in window)){setSt("unsupported");return;}
    const go=async()=>{try{rr.current=new window.NDEFReader();await rr.current.scan();rr.current.addEventListener("reading",({message,serialNumber})=>{let v=serialNumber||"";for(const r of message.records){try{v=new TextDecoder().decode(r.data);break;}catch(e){}}onResult("CAR_NFC_"+v);});}catch(e){setSt("error");}};go();
  },[onResult]);
  return(
    <div style={{display:"flex",flexDirection:"column",alignItems:"center",gap:14,padding:"12px 0"}}>
      <style>{`@keyframes nfcP{0%{box-shadow:0 0 0 0 rgba(147,197,253,0.4)}70%{box-shadow:0 0 0 24px rgba(147,197,253,0)}100%{box-shadow:0 0 0 0 rgba(147,197,253,0)}}@keyframes nfcGlow{0%,100%{opacity:0.6}50%{opacity:1}}`}</style>
      {st==="scanning"&&<>
        <div style={{width:80,height:80,borderRadius:"50%",border:`1.5px solid ${P.inl}`,display:"flex",alignItems:"center",justifyContent:"center",animation:"nfcP 1.8s infinite",color:P.inl}}><Ic.nfc width={32} height={32}/></div>
        <div style={{textAlign:"center"}}><div style={{fontSize:11,color:P.inl,letterSpacing:1,fontWeight:600}}>HOLD NEAR CAR TAG</div><div style={{fontSize:9,color:P.td,marginTop:3}}>Web NFC · Android Chrome</div></div>
        <button onClick={()=>onResult("CAR_NFC_SIM_"+(Math.floor(Math.random()*40+1)))} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:4,padding:"4px 10px",cursor:"pointer",fontSize:9,letterSpacing:1}}>SIMULATE NFC READ</button>
      </>}
      {(st==="unsupported"||st==="error")&&<div style={{color:"#f87171",fontSize:11,padding:12,textAlign:"center"}}>NFC unavailable. Use manual search.</div>}
    </div>
  );
};

const ScanPanel=({scanType,accentColor,items,onSelect,displayFn,subFn})=>{
  const[mode,setMode]=useState(scanType);const[q,setQ]=useState("");const[k,setK]=useState(0);
  const handleRaw=useCallback(raw=>{const m=raw.match(/(\d+)$/);if(!m)return;const id=parseInt(m[1]);const found=items.find(x=>x.id===id);if(found)onSelect(found);else setK(p=>p+1);},[items,onSelect]);
  const filtered=useMemo(()=>items.filter(x=>displayFn(x).toLowerCase().includes(q.toLowerCase())||(subFn&&subFn(x).toLowerCase().includes(q.toLowerCase()))),[items,q,displayFn,subFn]);
  const IS={background:P.s2,border:`1px solid ${P.b0}`,color:P.t,borderRadius:4,padding:"7px 10px",fontSize:11,outline:"none",width:"100%"};
  return(
    <div style={{background:P.s0,border:`1px solid ${accentColor}22`,borderRadius:8,overflow:"hidden",display:"flex",flexDirection:"column"}}>
      <div style={{display:"flex",borderBottom:`1px solid ${P.b0}`}}>
        {[[scanType,scanType==="qr"?"QR SCAN":"NFC SCAN"],["manual","MANUAL"]].map(([id,lbl])=>(
          <button key={id} onClick={()=>{setMode(id);setK(p=>p+1);}} style={{flex:1,padding:"8px 4px",background:mode===id?accentColor+"18":"transparent",color:mode===id?accentColor:P.td,border:"none",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1.2,borderBottom:mode===id?`2px solid ${accentColor}`:"2px solid transparent",display:"flex",alignItems:"center",justifyContent:"center",gap:4}}>
            {id==="qr"?<Ic.qr width={11} height={11}/>:id==="nfc"?<Ic.nfc width={11} height={11}/>:<Ic.search width={11} height={11}/>}{lbl}
          </button>
        ))}
      </div>
      <div style={{padding:12,overflowY:"auto",flex:1}}>
        {mode==="qr"&&<QRScan key={k} onResult={handleRaw}/>}
        {mode==="nfc"&&<NFCScan key={k} onResult={handleRaw}/>}
        {mode==="manual"&&<>
          <input autoFocus style={IS} placeholder="Search…" value={q} onChange={e=>setQ(e.target.value)}/>
          <div style={{marginTop:8,maxHeight:220,overflowY:"auto",display:"flex",flexDirection:"column",gap:2}}>
            {filtered.slice(0,40).map(item=>(
              <div key={item.id} onClick={()=>onSelect(item)} style={{padding:"7px 10px",borderRadius:4,border:`1px solid ${P.b0}`,cursor:"pointer",background:P.s1}} onMouseEnter={e=>e.currentTarget.style.borderColor=accentColor} onMouseLeave={e=>e.currentTarget.style.borderColor=P.b0}>
                <div style={{fontSize:11,fontWeight:600,color:P.t}}>{displayFn(item)}</div>
                {subFn&&<div style={{fontSize:9,color:P.td,marginTop:1}}>{subFn(item)}</div>}
              </div>
            ))}
          </div>
        </>}
      </div>
    </div>
  );
};

const Confirmed=({label,primary,secondary,color,onClear})=>(
  <div style={{background:color+"10",border:`1px solid ${color}33`,borderRadius:8,padding:"12px 14px"}}>
    <div style={{fontSize:8,color:P.td,letterSpacing:2.5,marginBottom:6}}>{label}</div>
    <div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}>
      <div><div style={{fontSize:17,fontWeight:700,color,letterSpacing:0.3}}>{primary}</div><div style={{fontSize:10,color:P.td,marginTop:2}}>{secondary}</div></div>
      <div style={{display:"flex",alignItems:"center",gap:8}}>
        <div style={{width:24,height:24,borderRadius:"50%",background:color,display:"flex",alignItems:"center",justifyContent:"center"}}><Ic.check width={12} height={12} style={{color:"white"}}/></div>
        <button onClick={onClear} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:3,padding:"3px 7px",cursor:"pointer",fontSize:9,letterSpacing:0.8}}>CHANGE</button>
      </div>
    </div>
  </div>
);

// ─── STATUS PANEL ─────────────────────────────────────────────────────────────
const StatusPanel=({cars,staffCars,onUpdate,onNoteUpdate,onClose})=>{
  const[dept,setDept]=useState("nav");
  const[q,setQ]=useState("");
  const[expandedCar,setExpandedCar]=useState(null); // car id with expanded damage section
  const[lightbox,setLightbox]=useState(null); // {src, carNum}
  const allCars=useMemo(()=>[...cars,...staffCars],[cars,staffCars]);
  const filtered=useMemo(()=>allCars.filter(c=>!q||String(c.number).includes(q)||c.grade?.toLowerCase().includes(q.toLowerCase())||c.role?.toLowerCase().includes(q.toLowerCase())),[allCars,q]);
  const deptChecks=dept==="nav"?["navProgrammed","setupComplete","carParked"]:["cleaned","refuelled"];
  const deptLabels=dept==="nav"?["NAV","SETUP","PARK"]:["CLEAN","FUEL"];
  const deptIcons=dept==="nav"?[Ic.nav,Ic.setup,Ic.park]:[Ic.clean,Ic.fuel];

  const handlePhoto=(carId,isStaff,e)=>{
    const files=Array.from(e.target.files||[]);
    files.forEach(file=>{
      const reader=new FileReader();
      reader.onload=ev=>{
        const newPhoto={id:Date.now()+Math.random(),src:ev.target.result,name:file.name,timestamp:fmtTimestamp()};
        onNoteUpdate(carId,isStaff,"addPhoto",newPhoto);
      };
      reader.readAsDataURL(file);
    });
    e.target.value="";
  };

  return(
    <div style={{position:"fixed",right:0,top:0,bottom:0,width:400,background:P.s0,borderLeft:`1px solid ${P.b0}`,zIndex:600,display:"flex",flexDirection:"column",boxShadow:"-24px 0 60px rgba(0,0,0,0.5)"}}>
      {lightbox&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.95)",zIndex:900,display:"flex",flexDirection:"column",alignItems:"center",justifyContent:"center",gap:12}} onClick={()=>setLightbox(null)}>
          <div style={{fontSize:9,color:P.td,letterSpacing:2,marginBottom:4}}>VEHICLE {lightbox.carNum}</div>
          <img src={lightbox.src} alt="" style={{maxWidth:"90vw",maxHeight:"80vh",objectFit:"contain",borderRadius:4}}/>
          <div style={{fontSize:10,color:P.td}}>{lightbox.timestamp}</div>
          <button onClick={()=>setLightbox(null)} style={{marginTop:8,background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:4,padding:"6px 14px",cursor:"pointer",fontSize:10}}>CLOSE</button>
        </div>
      )}
      <div style={{padding:"14px 16px",borderBottom:`1px solid ${P.b0}`,display:"flex",justifyContent:"space-between",alignItems:"center",flexShrink:0}}>
        <div><div style={{fontSize:8,color:P.td,letterSpacing:3,marginBottom:3}}>DEPARTMENT STATUS BOARD</div><div style={{fontSize:14,fontWeight:700,letterSpacing:0.5}}>Car Status</div></div>
        <button onClick={onClose} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:4,width:28,height:28,display:"flex",alignItems:"center",justifyContent:"center",cursor:"pointer"}}><Ic.close width={12} height={12}/></button>
      </div>
      <div style={{display:"flex",borderBottom:`1px solid ${P.b0}`,flexShrink:0}}>
        {[["nav","NAVIGATION","#93c5fd"],["care","CAR CARE","#4ade80"]].map(([id,lbl,col])=>(
          <button key={id} onClick={()=>setDept(id)} style={{flex:1,padding:"9px",background:dept===id?col+"18":"transparent",color:dept===id?col:P.td,border:"none",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1.5,borderBottom:dept===id?`2px solid ${col}`:"2px solid transparent"}}>{lbl}</button>
        ))}
      </div>
      <div style={{padding:"7px 12px",borderBottom:`1px solid ${P.b0}`,flexShrink:0}}>
        <input style={{background:P.s2,border:`1px solid ${P.b0}`,color:P.t,borderRadius:4,padding:"6px 10px",fontSize:11,outline:"none",width:"100%"}} placeholder="Filter cars…" value={q} onChange={e=>setQ(e.target.value)}/>
      </div>
      <div style={{overflowY:"auto",flex:1}}>
        {filtered.map(car=>{
          const mg=motoOf(car.motoKey);const rdy=isReady(car);const isStaff=car.type==="staff";
          const isExpanded=expandedCar===car.id;
          const hasDamage=car.status.damageNotes||car.status.damagePhotos?.length>0;
          return(
            <div key={car.id} style={{borderBottom:`1px solid ${P.b0}`,background:car.status.isDirty?"rgba(248,113,113,0.04)":hasDamage?"rgba(251,191,36,0.03)":"transparent",transition:"background 0.2s"}}>
              <div style={{padding:"10px 12px"}}>
                {/* Car header */}
                <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:7}}>
                  <div style={{display:"flex",alignItems:"center",gap:7}}>
                    <span style={{fontSize:13,fontWeight:700,color:mg.color}}>{isStaff?"S-":""}{padNum(car.number)}</span>
                    <div><div style={{fontSize:10,fontWeight:600}}>{car.model} {car.grade}</div><div style={{fontSize:8,color:P.td}}>{isStaff?car.role:mg.label}</div></div>
                  </div>
                  <div style={{display:"flex",alignItems:"center",gap:5}}>
                    {hasDamage&&<Ic.alert width={11} height={11} style={{color:P.wnl}}/>}
                    <div style={{padding:"1px 6px",background:rdy?P.okd:P.rd,border:`1px solid ${rdy?P.okl+"33":RED+"22"}`,borderRadius:2,fontSize:7,color:rdy?P.okl:P.td,letterSpacing:1,fontWeight:700}}>{rdy?"READY":"PENDING"}</div>
                  </div>
                </div>
                {/* SoC */}
                <div style={{marginBottom:8}}>
                  <SoCBar soc={car.soc} isEV={car.fuel==="EV"}/>
                </div>
                {/* Status toggles */}
                <div style={{display:"flex",gap:4,flexWrap:"wrap"}}>
                  {deptChecks.map((k,i)=>{const Icon=deptIcons[i];const on=car.status[k];return(
                    <button key={k} onClick={()=>onUpdate(car.id,k,isStaff)} style={{display:"flex",alignItems:"center",gap:3,padding:"4px 7px",background:on?P.okd:"transparent",border:`1px solid ${on?P.okl+"44":P.b1}`,borderRadius:3,cursor:"pointer",color:on?P.okl:P.td,transition:"all 0.15s"}}>
                      <Icon width={9} height={9}/><span style={{fontSize:8,fontWeight:700,letterSpacing:0.8}}>{deptLabels[i]}</span>{on&&<Ic.check width={7} height={7}/>}
                    </button>
                  );})}
                  {dept==="care"&&(
                    <button onClick={()=>onUpdate(car.id,"isDirty",isStaff)} style={{marginLeft:"auto",padding:"4px 7px",background:car.status.isDirty?"rgba(248,113,113,0.15)":"transparent",border:`1px solid ${car.status.isDirty?"#f87171"+"44":P.b1}`,borderRadius:3,cursor:"pointer",color:car.status.isDirty?"#f87171":P.td,fontSize:8,fontWeight:700,letterSpacing:0.8}}>
                      {car.status.isDirty?"DIRTY":"MARK DIRTY"}
                    </button>
                  )}
                </div>
                {/* Car Care — damage section toggle */}
                {dept==="care"&&(
                  <button onClick={()=>setExpandedCar(isExpanded?null:car.id)} style={{marginTop:8,display:"flex",alignItems:"center",gap:5,background:"transparent",border:`1px solid ${P.b0}`,color:hasDamage?P.wnl:P.td,borderRadius:3,padding:"4px 9px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:0.8,width:"100%",justifyContent:"space-between"}}>
                    <div style={{display:"flex",alignItems:"center",gap:5}}>
                      <Ic.note width={10} height={10}/>
                      DAMAGE REPORT
                      {hasDamage&&<span style={{background:P.wnd,color:P.wnl,padding:"1px 5px",borderRadius:2,fontSize:8}}>
                        {[car.status.damagePhotos?.length>0&&`${car.status.damagePhotos.length} photo${car.status.damagePhotos.length>1?"s":""}`,car.status.damageNotes&&"notes"].filter(Boolean).join(" · ")}
                      </span>}
                    </div>
                    <span style={{fontSize:9,color:P.td}}>{isExpanded?"▲":"▼"}</span>
                  </button>
                )}
              </div>

              {/* Expanded damage panel */}
              {dept==="care"&&isExpanded&&(
                <div style={{padding:"0 12px 12px",borderTop:`1px solid ${P.b0}`,marginTop:0}}>
                  {/* Notes */}
                  <div style={{marginBottom:10}}>
                    <div style={{fontSize:8,color:P.td,letterSpacing:2,marginBottom:5,marginTop:10}}>DAMAGE NOTES</div>
                    <textarea
                      value={car.status.damageNotes}
                      onChange={e=>onNoteUpdate(car.id,isStaff,"notes",e.target.value)}
                      placeholder="Describe damage, scratches, dents, issues…"
                      style={{background:P.s2,border:`1px solid ${car.status.damageNotes?P.wnl+"44":P.b0}`,color:P.t,borderRadius:4,padding:"8px 10px",fontSize:10,outline:"none",width:"100%",resize:"vertical",minHeight:72,fontFamily:"inherit",letterSpacing:0.3,lineHeight:1.5}}
                    />
                    {car.status.damageNotes&&(
                      <button onClick={()=>onNoteUpdate(car.id,isStaff,"notes","")} style={{marginTop:4,background:"transparent",border:"none",color:"#f87171",fontSize:9,cursor:"pointer",padding:"2px 0",display:"flex",alignItems:"center",gap:3}}><Ic.trash width={9} height={9}/>CLEAR NOTES</button>
                    )}
                  </div>
                  {/* Photo upload */}
                  <div>
                    <div style={{fontSize:8,color:P.td,letterSpacing:2,marginBottom:6}}>DAMAGE PHOTOS</div>
                    <label style={{display:"flex",alignItems:"center",gap:6,background:"transparent",border:`1px dashed ${P.b2}`,color:P.td,borderRadius:4,padding:"8px 12px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1,transition:"border 0.15s"}} onMouseEnter={e=>e.currentTarget.style.borderColor=P.inl} onMouseLeave={e=>e.currentTarget.style.borderColor=P.b2}>
                      <Ic.image width={13} height={13}/><span>ADD PHOTO</span>
                      <input type="file" accept="image/*" multiple capture="environment" style={{display:"none"}} onChange={e=>handlePhoto(car.id,isStaff,e)}/>
                    </label>
                    {/* Photo grid */}
                    {car.status.damagePhotos?.length>0&&(
                      <div style={{display:"grid",gridTemplateColumns:"repeat(3,1fr)",gap:5,marginTop:8}}>
                        {car.status.damagePhotos.map(photo=>(
                          <div key={photo.id} style={{position:"relative",borderRadius:4,overflow:"hidden",border:`1px solid ${P.b1}`,aspectRatio:"1",background:P.s2}}>
                            <img src={photo.src} alt={photo.name} style={{width:"100%",height:"100%",objectFit:"cover",display:"block",cursor:"pointer"}} onClick={()=>setLightbox({...photo,carNum:padNum(car.number)})}/>
                            <div style={{position:"absolute",bottom:0,left:0,right:0,background:"linear-gradient(transparent,rgba(0,0,0,0.8))",padding:"12px 5px 4px",display:"flex",justifyContent:"space-between",alignItems:"flex-end"}}>
                              <span style={{fontSize:7,color:"#bbb"}}>{photo.timestamp}</span>
                              <div style={{display:"flex",gap:3}}>
                                <button onClick={()=>setLightbox({...photo,carNum:padNum(car.number)})} style={{background:"rgba(255,255,255,0.1)",border:"none",borderRadius:2,width:16,height:16,display:"flex",alignItems:"center",justifyContent:"center",cursor:"pointer",color:"#fff"}}><Ic.expand width={8} height={8}/></button>
                                <button onClick={()=>onNoteUpdate(car.id,isStaff,"removePhoto",photo.id)} style={{background:"rgba(248,113,113,0.2)",border:"none",borderRadius:2,width:16,height:16,display:"flex",alignItems:"center",justifyContent:"center",cursor:"pointer",color:"#f87171"}}><Ic.trash width={8} height={8}/></button>
                              </div>
                            </div>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              )}
            </div>
          );
        })}
      </div>
      {/* Footer */}
      <div style={{padding:"10px 14px",borderTop:`1px solid ${P.b0}`,background:P.s1,display:"flex",gap:14,flexShrink:0}}>
        {[["READY",allCars.filter(isReady).length,P.okl],["PENDING",allCars.filter(c=>!isReady(c)).length,P.td],["DIRTY",allCars.filter(c=>c.status.isDirty).length,"#f87171"],["DAMAGE",allCars.filter(c=>c.status.damageNotes||c.status.damagePhotos?.length>0).length,P.wnl]].map(([l,v,c])=>(
          <div key={l} style={{textAlign:"center"}}><div style={{fontSize:17,fontWeight:700,color:c,lineHeight:1,fontVariantNumeric:"tabular-nums"}}>{v}</div><div style={{fontSize:7.5,color:P.td,letterSpacing:1.5,marginTop:2}}>{l}</div></div>
        ))}
      </div>
    </div>
  );
};

// ─── SVG MAP ──────────────────────────────────────────────────────────────────
const MapView=({cars,guestMap,focus,setFocus,trackFilter})=>{
  const filtered=cars.filter(c=>{if(trackFilter==="press")return c.type==="press";if(trackFilter==="staff")return c.type==="staff";if(trackFilter==="moving")return c.moving;if(trackFilter==="stopped")return!c.moving;return true;});
  const stopSVG=[[310,468],[462,438],[595,398],[880,275],[760,335],[185,490]];
  return(
    <svg viewBox="0 0 1000 560" style={{width:"100%",height:"100%",display:"block"}}>
      <defs>
        <radialGradient id="g1" cx="30%" cy="70%"><stop offset="0%" stopColor="#1c2418" stopOpacity="0.5"/><stop offset="100%" stopColor="#1a1d23" stopOpacity="0"/></radialGradient>
        <radialGradient id="g2" cx="60%" cy="40%"><stop offset="0%" stopColor="#1c2010" stopOpacity="0.4"/><stop offset="100%" stopColor="#1a1d23" stopOpacity="0"/></radialGradient>
      </defs>
      <rect width="1000" height="560" fill="#191b22"/>
      <ellipse cx="200" cy="310" rx="220" ry="160" fill="url(#g1)"/>
      <ellipse cx="650" cy="250" rx="280" ry="180" fill="url(#g2)"/>
      <path d="M0,530 Q250,518 500,522 Q750,526 1000,515 L1000,560 L0,560 Z" fill="#121820"/>
      <path d="M0,508 Q150,498 350,502 Q550,507 750,500 Q900,496 1000,499 L1000,530 Q800,524 600,528 Q350,534 150,528 Q60,526 0,530 Z" fill="#141e2c" opacity="0.85"/>
      {[[130,310,70,45],[440,280,90,55],[730,235,75,48]].map(([cx,cy,rx,ry],i)=><ellipse key={i} cx={cx} cy={cy} rx={rx} ry={ry} fill="#1b2a18" opacity="0.45"/>)}
      <path d="M0,472 Q200,462 360,448 Q520,434 680,415 Q820,398 1000,382" stroke="#2a2a0d" strokeWidth="5" fill="none"/>
      <path d="M0,472 Q200,462 360,448 Q520,434 680,415 Q820,398 1000,382" stroke="#9a8000" strokeWidth="1.5" fill="none" opacity="0.5" strokeDasharray="14,5"/>
      <text x="40" y="468" fill="#5a5000" fontSize="8.5" fontFamily="Arial" letterSpacing="1">A22</text>
      <path d="M0,494 Q200,485 360,472 Q520,459 680,442 Q820,426 1000,412" stroke="#282828" strokeWidth="2.5" fill="none"/>
      {[["M185,490 Q188,455 192,420","#252530"],["M310,468 Q315,438 322,408","#252530"],["M595,398 Q588,368 578,338","#252530"]].map(([d,s],i)=><path key={i} d={d} stroke={s} strokeWidth="1.4" fill="none"/>)}
      <path d="M185,488 Q230,476 310,468 Q390,460 462,440 Q528,420 595,398 Q680,370 760,342 Q830,318 880,288" stroke={RED} strokeWidth="4" fill="none" opacity="0.9" strokeLinecap="round"/>
      <path d="M880,282 Q830,310 760,336 Q680,363 595,390 Q528,412 462,432 Q390,452 310,462 Q230,470 185,482" stroke="#3b82f6" strokeWidth="3.2" fill="none" opacity="0.75" strokeDasharray="9,5" strokeLinecap="round"/>
      <circle cx="185" cy="490" r="20" fill={RED} opacity="0.06"/><circle cx="880" cy="278" r="18" fill="#3b82f6" opacity="0.08"/>
      {[["FARO",185,510,"#999"],["OLHÃO",310,488,"#666"],["TAVIRA",595,414,"#666"],["VILA REAL",880,302,"#888"]].map(([t,x,y,c])=><text key={t} x={x} y={y} textAnchor="middle" fill={c} fontSize="9" fontFamily="Arial" letterSpacing="1.5">{t}</text>)}
      <text x="420" y="450" fill={RED} fontSize="9" fontFamily="Arial" opacity="0.8">ROUTE 1A →</text>
      <text x="420" y="464" fill="#3b82f6" fontSize="9" fontFamily="Arial" opacity="0.7">← ROUTE 1B</text>
      {STOPS.map((s,i)=>{const[sx,sy]=stopSVG[i];return(<g key={s.id}><circle cx={sx} cy={sy} r="8" fill={P.s2} stroke={s.color} strokeWidth="1.5"/><text x={sx} y={sy+3.5} textAnchor="middle" fill={s.color} fontSize="7.5" fontFamily="Arial" fontWeight="700">{s.id}</text></g>);})}
      {filtered.map(car=>{
        const mg=motoOf(car.motoKey);const isFocus=focus===car.id;const d=car.driver?guestMap[car.driver]:null;
        const cx=car.x||LOC_SVG[car.locIdx||0][0];const cy=car.y||LOC_SVG[car.locIdx||0][1];const r=isFocus?11:7;
        return(
          <g key={car.id} onClick={()=>setFocus(isFocus?null:car.id)} style={{cursor:"pointer"}}>
            {car.moving&&<circle cx={cx} cy={cy} r={r+6} fill={mg.color} opacity="0.1"/>}
            <circle cx={cx} cy={cy} r={r} fill={mg.color} opacity="0.95"/>
            <text x={cx} y={cy+3} textAnchor="middle" fill="white" fontSize={isFocus?7.5:6.5} fontWeight="700" fontFamily="Arial">{car.number}</text>
            {isFocus&&(
              <g>
                <rect x={cx+16} y={cy-42} width="160" height={d?84:64} fill="#0f1018" rx="4" stroke={mg.color} strokeWidth="1"/>
                <rect x={cx+16} y={cy-42} width="160" height="16" fill={mg.color} opacity="0.15" rx="4"/>
                <text x={cx+22} y={cy-30} fill={mg.color} fontSize="10" fontWeight="700" fontFamily="Arial">{padNum(car.number)} · {car.model} {car.grade}</text>
                <text x={cx+22} y={cy-17} fill="#888" fontSize="8.5" fontFamily="Arial">{mg.label}</text>
                <text x={cx+22} y={cy-4} fill="#aaa" fontSize="9" fontFamily="Arial">{LOC_NAMES[car.locIdx||0]}</text>
                {d&&<text x={cx+22} y={cy+10} fill={P.okl} fontSize="9" fontFamily="Arial">{d.name}</text>}
                <text x={cx+22} y={d?cy+24:cy+10} fill="#888" fontSize="8" fontFamily="Arial">SOC {car.soc}% · {car.moving?"MOVING":"STOPPED"}</text>
                <text x={cx+22} y={d?cy+36:cy+22} fill="#555" fontSize="7.5" fontFamily="Arial">{fmtAgo(car.lastUpdate)} ago</text>
              </g>
            )}
          </g>
        );
      })}
    </svg>
  );
};

// ─── MAIN APP ─────────────────────────────────────────────────────────────────
export default function App(){
  const[pressCars,setPressCars]=useState(buildPress);
  const[staffCars,setStaffCars]=useState(buildStaff);
  const[guests]=useState(buildGuests);
  const[swapLog,setSwapLog]=useState([]);
  const[lineup,setLineup]=useState(()=>new Set(Array.from({length:40},(_,i)=>i+1)));
  const[tab,setTab]=useState("dashboard");
  const[statusOpen,setStatusOpen]=useState(false);
  const[driveStart,setDriveStart]=useState(null);
  const[elapsed,setElapsed]=useState("00:00:00");
  const[motoFilter,setMotoFilter]=useState("all");
  const[search,setSearch]=useState("");
  const[hoSearch,setHoSearch]=useState("");
  const[gSearch,setGSearch]=useState("");
  const[trackFilter,setTrackFilter]=useState("all");
  const[trackFocus,setTrackFocus]=useState(null);
  const[toast,setToast]=useState(null);
  const[hoModal,setHoModal]=useState(null);
  const[hoDrvSearch,setHoDrvSearch]=useState("");
  const[hoPaxSearch,setHoPaxSearch]=useState("");
  const[hoPending,setHoPending]=useState([]);
  const[swapModal,setSwapModal]=useState(null);
  const[swCar,setSwCar]=useState(null);
  const[swGuest,setSwGuest]=useState(null);

  const showToast=msg=>{setToast(msg);setTimeout(()=>setToast(null),2500);};
  useEffect(()=>{if(!driveStart)return;const iv=setInterval(()=>{const e=Date.now()-driveStart;setElapsed([Math.floor(e/3600000),Math.floor((e%3600000)/60000),Math.floor((e%60000)/1000)].map(v=>String(v).padStart(2,"0")).join(":"));},1000);return()=>clearInterval(iv);},[driveStart]);
  useEffect(()=>{const iv=setInterval(()=>setPressCars(p=>p.map(c=>{if(!c.moving)return c;const li=(c.locIdx+(Math.random()>.8?1:0))%LOC_NAMES.length;const[lx,ly]=LOC_SVG[li];return{...c,locIdx:li,x:lx+(Math.random()-0.5)*18,y:ly+(Math.random()-0.5)*13,lastUpdate:new Date()};})),9000);return()=>clearInterval(iv);},[]);

  const guestMap=useMemo(()=>Object.fromEntries(guests.map(g=>[g.id,g])),[guests]);
  const sortedPress=useMemo(()=>{const o={"140 AT":0,"190 AT":1,"190 MT":2};return[...pressCars].sort((a,b)=>o[a.motoKey]-o[b.motoKey]);},[pressCars]);
  const lineupCars=useMemo(()=>sortedPress.filter(c=>lineup.has(c.id)),[sortedPress,lineup]);
  const assignedCount=useMemo(()=>lineupCars.filter(c=>c.driver).length,[lineupCars]);
  const usedIds=useMemo(()=>{const s=new Set();[...pressCars,...staffCars].forEach(c=>{if(c.driver)s.add(c.driver);(c.passengers||[]).forEach(p=>s.add(p));});return s;},[pressCars,staffCars]);
  const freeGuests=useMemo(()=>guests.filter(g=>!usedIds.has(g.id)),[guests,usedIds]);

  const updateStatus=(carId,field,isStaff)=>{
    const setter=isStaff?setStaffCars:setPressCars;
    setter(p=>p.map(c=>c.id===carId?{...c,status:{...c.status,[field]:!c.status[field]}}:c));
  };

  const updateNote=(carId,isStaff,type,value)=>{
    const setter=isStaff?setStaffCars:setPressCars;
    setter(p=>p.map(c=>{
      if(c.id!==carId)return c;
      if(type==="notes")return{...c,status:{...c.status,damageNotes:value}};
      if(type==="addPhoto")return{...c,status:{...c.status,damagePhotos:[...(c.status.damagePhotos||[]),value]}};
      if(type==="removePhoto")return{...c,status:{...c.status,damagePhotos:(c.status.damagePhotos||[]).filter(ph=>ph.id!==value)}};
      return c;
    }));
  };

  const assignDriver=(carId,gId)=>{setPressCars(p=>p.map(c=>c.id===carId?{...c,driver:gId,checkIn:new Date()}:c));if(!driveStart)setDriveStart(Date.now());showToast("Driver assigned");};
  const confirmPax=(carId,pids)=>{setPressCars(p=>p.map(c=>c.id===carId?{...c,passengers:pids}:c));setHoModal(null);setHoPending([]);showToast(`${pids.length} passenger(s) confirmed`);};
  const clearCar=carId=>{setPressCars(p=>p.map(c=>c.id===carId?{...c,driver:null,checkIn:null,passengers:[]}:c));showToast("Car cleared");};
  const logSwap=e=>setSwapLog(p=>[{...e,id:Date.now(),time:new Date()},...p]);
  const openSwap=stopId=>{setSwapModal({stopId});setSwCar(null);setSwGuest(null);};
  const sm_stop=swapModal?STOPS.find(s=>s.id===swapModal.stopId):null;
  const sm_assigned=lineupCars.filter(c=>c.driver);

  const doDriverSwap=()=>{if(!swCar||!swGuest)return;const pax=(swCar.passengers||[]).filter(p=>p!==swGuest.id);if(swCar.driver)pax.push(swCar.driver);setPressCars(p=>p.map(c=>c.id===swCar.id?{...c,driver:swGuest.id,passengers:pax}:c));logSwap({stopId:sm_stop.id,type:"driver",carNum:padNum(swCar.number),from:guestMap[swCar.driver]?.name||"—",to:swGuest.name,stop:sm_stop.name});showToast(`Driver changed on ${padNum(swCar.number)}`);setSwapModal(null);};
  const doCarSwap=()=>{if(!swCar||!swGuest)return;const gId=swGuest.id;const from=lineupCars.find(c=>c.driver===gId||(c.passengers||[]).includes(gId));if(!from)return;const to=swCar;setPressCars(p=>p.map(c=>{if(c.id===from.id)return c.driver===gId?{...c,driver:null,checkIn:null}:{...c,passengers:(c.passengers||[]).filter(x=>x!==gId)};if(c.id===to.id)return!c.driver?{...c,driver:gId,checkIn:new Date()}:{...c,passengers:[...(c.passengers||[]),gId]};return c;}));logSwap({stopId:sm_stop.id,type:"car",guestName:swGuest.name,fromNum:padNum(from.number),toNum:padNum(to.number),stop:sm_stop.name});showToast(`${swGuest.name} → ${padNum(to.number)}`);setSwapModal(null);};
  const doHandback=()=>{if(!swCar)return;clearCar(swCar.id);logSwap({stopId:sm_stop.id,type:"handback",carNum:padNum(swCar.number),stop:sm_stop.name});setSwapModal(null);};

  const hoModal_car=hoModal?pressCars.find(c=>c.id===hoModal.carId):null;
  const hoModal_mg=hoModal_car?motoOf(hoModal_car.motoKey):null;
  const hoFreeGuests=guests.filter(g=>!usedIds.has(g.id)||(hoModal_car?.passengers||[]).includes(g.id));

  const IS={background:P.s2,border:`1px solid ${P.b0}`,color:P.t,borderRadius:4,padding:"7px 11px",fontSize:11,outline:"none",width:"100%"};
  const tabBtn=id=>({background:tab===id?RED:"transparent",color:tab===id?"#fff":P.td,border:`1px solid ${tab===id?RED:P.b0}`,borderRadius:3,padding:"5px 11px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1.2,transition:"all 0.15s",whiteSpace:"nowrap"});
  const TABS=[{id:"dashboard",label:"DASHBOARD"},{id:"handout",label:"HAND-OUT"},{id:"fleet",label:"FLEET"},{id:"guests",label:"GUESTS"},{id:"routes",label:"ROUTES & SWAPS"},{id:"tracking",label:"TRACKING"},{id:"lineup",label:"LINE-UP"}];

  const exportFleet=()=>{const rows=lineupCars.map(c=>{const d=c.driver?guestMap[c.driver]:null;const pn=(c.passengers||[]).map(p=>guestMap[p]?.name||"").join("; ");return{"#":c.number,GRADE:c.grade,MOTORISATION:motoOf(c.motoKey).label,EXTERIOR:c.exterior,VIN:c.vin,SOC:`${c.soc}%`,DRIVER:d?.name||"",CHECK_IN:fmtTime(c.checkIn),PASSENGERS:pn,TOTAL:1+(c.passengers||[]).length,STATUS:d?"ASSIGNED":"AVAILABLE",READY:isReady(c)?"YES":"NO"};});const ws=XLSX.utils.json_to_sheet(rows);ws["!cols"]=[4,10,26,18,22,6,26,8,36,5,10,5].map(w=>({wch:w}));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"Fleet");XLSX.writeFile(wb,"Nissan_Fleet.xlsx");showToast("Exported");};
  const exportSwaps=()=>{if(!swapLog.length){showToast("No swaps");return;}const rows=swapLog.map(s=>({TIME:fmtTime(s.time),STOP:s.stop,TYPE:s.type.toUpperCase(),VEHICLE:s.carNum||`${s.fromNum||""}→${s.toNum||""}`,DETAIL:s.type==="driver"?`${s.from} → ${s.to}`:s.type==="car"?s.guestName:"Returned"}));const ws=XLSX.utils.json_to_sheet(rows);ws["!cols"]=[8,20,10,14,40].map(w=>({wch:w}));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,"SwapLog");XLSX.writeFile(wb,"Nissan_SwapLog.xlsx");showToast("Exported");};

  return(
    <div style={{background:P.bg,minHeight:"100vh",color:P.t,fontFamily:"'Segoe UI',system-ui,Arial,sans-serif"}}>
      <style>{`@keyframes nfcP{0%{box-shadow:0 0 0 0 rgba(147,197,253,0.4)}70%{box-shadow:0 0 0 24px rgba(147,197,253,0)}100%{box-shadow:0 0 0 0 rgba(147,197,253,0)}}`}</style>
      {toast&&<div style={{position:"fixed",top:18,right:statusOpen?418:18,background:P.s2,border:`1px solid ${P.okl}33`,color:P.okl,padding:"8px 16px",borderRadius:4,zIndex:9999,fontSize:10,fontWeight:700,letterSpacing:0.8,boxShadow:"0 4px 24px rgba(0,0,0,0.6)",transition:"right 0.3s"}}>{toast}</div>}

      {/* HEADER */}
      <div style={{background:P.s0,borderBottom:`1px solid ${P.b0}`,padding:"0 18px",display:"flex",alignItems:"center",justifyContent:"space-between",height:52,gap:10}}>
        <div style={{display:"flex",alignItems:"center",gap:11,flexShrink:0}}><NissanLogo size={30}/><div><div style={{fontSize:10,fontWeight:700,letterSpacing:3}}>NISSAN QASHQAI MC LIVE</div><div style={{fontSize:7.5,color:P.td,letterSpacing:3.5}}>FARO · JUNE 2024</div></div></div>
        <div style={{display:"flex",gap:2,flexWrap:"wrap",flex:1,justifyContent:"center"}}>
          {TABS.map(t=><button key={t.id} onClick={()=>setTab(t.id)} style={tabBtn(t.id)}>{t.label}{t.id==="routes"&&swapLog.length>0&&<span style={{marginLeft:3,background:RED+"33",color:RED,borderRadius:2,padding:"0 3px",fontSize:8}}>{swapLog.length}</span>}{t.id==="lineup"&&<span style={{marginLeft:3,background:P.ind,color:P.inl,borderRadius:2,padding:"0 3px",fontSize:8}}>{lineup.size}</span>}</button>)}
        </div>
        <div style={{display:"flex",gap:12,flexShrink:0,alignItems:"center"}}>
          {driveStart&&<div style={{textAlign:"center"}}><div style={{fontSize:14,fontWeight:700,color:P.wnl,fontFamily:"monospace",letterSpacing:1}}>{elapsed}</div><div style={{fontSize:7.5,color:P.td,letterSpacing:1.5}}>ELAPSED</div></div>}
          {[{l:"LINE-UP",v:lineup.size,c:P.inl},{l:"ASSIGNED",v:assignedCount,c:RED},{l:"READY",v:pressCars.filter(c=>lineup.has(c.id)&&isReady(c)).length,c:P.okl}].map(s=>(
            <div key={s.l} style={{textAlign:"center"}}><div style={{fontSize:15,fontWeight:700,color:s.c,lineHeight:1}}>{s.v}</div><div style={{fontSize:7.5,color:P.td,letterSpacing:1.5,marginTop:1}}>{s.l}</div></div>
          ))}
          <button onClick={()=>setStatusOpen(!statusOpen)} style={{display:"flex",alignItems:"center",gap:5,background:statusOpen?RED:P.s2,color:statusOpen?"#fff":P.td,border:`1px solid ${statusOpen?RED:P.b1}`,borderRadius:4,padding:"6px 10px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1,transition:"all 0.2s"}}>
            <Ic.status width={12} height={12}/>{statusOpen?"CLOSE":"STATUS"}
          </button>
        </div>
      </div>

      <div style={{padding:"18px",maxWidth:1380,margin:"0 auto",paddingRight:statusOpen?418:18,transition:"padding-right 0.3s"}}>

        {/* DASHBOARD */}
        {tab==="dashboard"&&(
          <div>
            <div style={{marginBottom:16}}><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:4}}>OVERVIEW</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Event Dashboard</h2></div>
            <div style={{display:"grid",gridTemplateColumns:"repeat(5,1fr)",gap:10,marginBottom:14}}>
              {[{l:"TOTAL VEHICLES",v:40+staffCars.length,c:P.t},{l:"IN LINE-UP",v:lineup.size,c:P.inl},{l:"ASSIGNED",v:assignedCount,c:RED},{l:"READY",v:pressCars.filter(c=>lineup.has(c.id)&&isReady(c)).length,c:P.okl},{l:"SWAPS",v:swapLog.length,c:P.wnl}].map(s=>(
                <div key={s.l} style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,padding:"16px 14px"}}><div style={{fontSize:8,color:P.td,letterSpacing:2.5,marginBottom:6}}>{s.l}</div><div style={{fontSize:30,fontWeight:700,color:s.c,lineHeight:1,fontVariantNumeric:"tabular-nums"}}>{s.v}</div></div>
              ))}
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr",gap:10}}>
              <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,padding:16}}>
                <div style={{fontSize:8,color:P.td,letterSpacing:2.5,marginBottom:12}}>FLEET BY MOTORISATION</div>
                {MOTO.map(m=>{const cnt=lineupCars.filter(c=>c.motoKey===m.key).length;const asgn=lineupCars.filter(c=>c.motoKey===m.key&&c.driver).length;return(<div key={m.key} style={{marginBottom:12}}><div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}><span style={{fontSize:11,color:m.color,fontWeight:600}}>{m.key}</span><span style={{fontSize:10,color:P.td,fontFamily:"monospace"}}>{asgn}/{cnt}</span></div><div style={{background:P.tf,borderRadius:2,height:3}}><div style={{width:`${cnt?asgn/cnt*100:0}%`,height:"100%",background:m.color,borderRadius:2,transition:"width 0.5s"}}/></div></div>);})}
              </div>
              <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,padding:16}}>
                <div style={{fontSize:8,color:P.td,letterSpacing:2.5,marginBottom:12}}>CAR READINESS</div>
                {[["NAV","navProgrammed",P.inl],["SETUP","setupComplete",P.inl],["PARK","carParked",P.inl],["CLEAN","cleaned",P.okl],["FUEL","refuelled",P.okl]].map(([l,k,c])=>{const n=lineupCars.filter(x=>x.status[k]).length;return(<div key={k} style={{marginBottom:9}}><div style={{display:"flex",justifyContent:"space-between",marginBottom:3}}><span style={{fontSize:9,color:P.td}}>{l}</span><span style={{fontSize:9,color:c,fontFamily:"monospace",fontWeight:600}}>{n}/{lineup.size}</span></div><div style={{background:P.tf,borderRadius:2,height:3}}><div style={{width:`${lineup.size?n/lineup.size*100:0}%`,height:"100%",background:c,borderRadius:2}}/></div></div>);})}
              </div>
              <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,padding:16}}>
                <div style={{fontSize:8,color:P.td,letterSpacing:2.5,marginBottom:12}}>STOPS ACTIVITY</div>
                {STOPS.map(s=>{const cnt=swapLog.filter(l=>l.stopId===s.id).length;return(<div key={s.id} style={{display:"flex",alignItems:"center",justifyContent:"space-between",padding:"6px 0",borderBottom:`1px solid ${P.b0}`}}><div style={{display:"flex",alignItems:"center",gap:8}}><div style={{width:20,height:20,borderRadius:2,border:`1px solid ${s.color}44`,display:"flex",alignItems:"center",justifyContent:"center",color:s.color,fontSize:9,fontWeight:700}}>{s.id}</div><div><div style={{fontSize:10,fontWeight:600}}>{s.name}</div><div style={{fontSize:8,color:P.td}}>{s.label}</div></div></div>{cnt>0?<span style={{fontSize:10,color:P.okl,fontWeight:700,fontFamily:"monospace"}}>{cnt}</span>:<span style={{fontSize:8,color:P.tf}}>—</span>}</div>);})}
              </div>
            </div>
          </div>
        )}

        {/* HAND-OUT */}
        {tab==="handout"&&(
          <div>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:4}}>
              <div><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:3}}>VEHICLE ASSIGNMENT · {lineup.size} IN LINE-UP</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Hand-Out</h2></div>
              <button onClick={exportFleet} style={{display:"flex",alignItems:"center",gap:5,background:"transparent",color:P.td,border:`1px solid ${P.b1}`,borderRadius:4,padding:"6px 11px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1}}><Ic.dl width={11} height={11}/>EXPORT</button>
            </div>
            <p style={{color:P.td,fontSize:10,margin:"0 0 12px"}}>Only line-up vehicles shown. Tap a card to assign driver and passengers.</p>
            <input style={{...IS,maxWidth:240,marginBottom:12}} placeholder="Search…" value={hoSearch} onChange={e=>setHoSearch(e.target.value)}/>
            {MOTO.map(mg=>{
              const grp=lineupCars.filter(c=>c.motoKey===mg.key&&(!hoSearch||String(c.number).includes(hoSearch)||c.grade.toLowerCase().includes(hoSearch.toLowerCase())));
              if(!grp.length)return null;
              return(<div key={mg.key} style={{marginBottom:18}}>
                <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:8,paddingBottom:6,borderBottom:`1px solid ${P.b0}`}}>
                  <div style={{width:2,height:14,background:mg.color,borderRadius:1}}/>
                  <span style={{fontSize:10,fontWeight:700,color:mg.color,letterSpacing:1.5}}>{mg.key}</span>
                  <span style={{fontSize:9,color:P.td}}>{mg.label}</span>
                  <span style={{marginLeft:"auto",fontSize:9,color:P.td}}>{grp.filter(c=>c.driver).length}/{grp.length} assigned</span>
                </div>
                <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(240px,1fr))",gap:7}}>
                  {grp.map(car=>{
                    const d=car.driver?guestMap[car.driver]:null;const pList=(car.passengers||[]).map(p=>guestMap[p]).filter(Boolean);const rdy=isReady(car);
                    return(
                      <div key={car.id} onClick={()=>{setHoModal({carId:car.id,step:"driver"});setHoDrvSearch("");setHoPaxSearch("");setHoPending(car.passengers||[]);}} style={{background:P.s1,border:`1px solid ${car.driver?mg.color+"44":P.b0}`,borderRadius:5,padding:"11px 13px",cursor:"pointer",transition:"border 0.12s"}}>
                        <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:5}}>
                          <div><span style={{fontSize:16,fontWeight:700,color:mg.color}}>{padNum(car.number)}</span><span style={{fontSize:9,color:P.td,marginLeft:6}}>{car.grade}</span></div>
                          <StatusBar car={car} compact/>
                        </div>
                        <div style={{fontSize:9,color:P.td,marginBottom:6}}>{car.exterior} · {car.interior}</div>
                        {/* SoC bar */}
                        <div style={{marginBottom:7}}>
                          <SoCBar soc={car.soc} compact isEV={car.fuel==="EV"}/>
                        </div>
                        <div style={{display:"flex",gap:3,marginBottom:7}}>
                          <span style={{fontSize:9,background:mg.color+"18",color:mg.color,padding:"1px 5px",borderRadius:2,fontWeight:600}}>{mg.hp}hp</span>
                          <span style={{fontSize:9,background:P.b0,color:P.td,padding:"1px 5px",borderRadius:2}}>{mg.trans}</span>
                          <span style={{fontSize:9,background:rdy?P.okd:P.rd,color:rdy?P.okl:P.td,padding:"1px 5px",borderRadius:2,fontWeight:600}}>{rdy?"READY":"PENDING"}</span>
                        </div>
                        <div style={{borderTop:`1px solid ${P.b0}`,paddingTop:7,fontSize:10}}>
                          {d?<><div style={{display:"flex",justifyContent:"space-between",alignItems:"center"}}><span style={{color:P.okl,fontWeight:600}}>{d.name}</span><span style={{fontSize:9,color:P.td}}>EDIT</span></div><div style={{color:P.td,fontSize:9,marginTop:2,fontFamily:"monospace"}}>{fmtTime(car.checkIn)}</div>{pList.length>0&&<div style={{color:"#aaa",fontSize:9,marginTop:2}}>{pList.length} pax: {pList.map(p=>p.name.split(" ")[0]).join(", ")}</div>}<div style={{display:"flex",justifyContent:"space-between",marginTop:5}}><span style={{fontSize:8,color:P.td}}>{1+pList.length} occupant{1+pList.length>1?"s":""}</span><button onClick={e=>{e.stopPropagation();clearCar(car.id);}} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:2,padding:"2px 6px",cursor:"pointer",fontSize:8,letterSpacing:0.8}}>CLEAR</button></div></>:<div style={{color:P.tf,textAlign:"center",fontSize:10,letterSpacing:1.5,paddingTop:3}}>TAP TO ASSIGN</div>}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>);
            })}
            {/* Confirmed table */}
            <div style={{marginTop:20}}>
              <div style={{fontSize:8,color:P.td,letterSpacing:2.5,marginBottom:8}}>CONFIRMED ASSIGNMENTS</div>
              <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,overflow:"hidden"}}>
                <div style={{display:"grid",gridTemplateColumns:"55px 85px 1fr 110px 50px 80px 30px",padding:"7px 12px",fontSize:8,color:P.td,letterSpacing:2,borderBottom:`1px solid ${P.b0}`}}><div>VEH</div><div>MOTO</div><div>DRIVER</div><div>CHECK-IN</div><div>PAX</div><div>OCC.</div><div/></div>
                {lineupCars.filter(c=>c.driver).map((car,i)=>{const d=guestMap[car.driver];const mg=motoOf(car.motoKey);const pc=(car.passengers||[]).length;return(
                  <div key={car.id} style={{display:"grid",gridTemplateColumns:"55px 85px 1fr 110px 50px 80px 30px",padding:"7px 12px",borderBottom:`1px solid ${P.b0}`,fontSize:10,alignItems:"center",background:i%2===0?"transparent":P.s0}}>
                    <div style={{color:mg.color,fontWeight:700}}>{padNum(car.number)}</div>
                    <div><span style={{background:mg.color+"18",color:mg.color,padding:"1px 5px",borderRadius:2,fontSize:8,fontWeight:700}}>{car.motoKey}</span></div>
                    <div style={{color:P.okl,fontWeight:500}}>{d?.name}</div>
                    <div style={{color:P.td,fontSize:9,fontFamily:"monospace"}}>{fmtTime(car.checkIn)}</div>
                    <div style={{color:P.td,fontSize:9}}>{pc||"—"}</div>
                    <div style={{fontWeight:600,fontSize:9}}>{1+pc} occ.</div>
                    <div><button onClick={()=>clearCar(car.id)} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:2,padding:"2px 4px",cursor:"pointer",fontSize:8}}>✕</button></div>
                  </div>
                );})}
                {!lineupCars.filter(c=>c.driver).length&&<div style={{padding:18,textAlign:"center",color:P.td,fontSize:11}}>No assignments yet</div>}
              </div>
            </div>
          </div>
        )}

        {/* FLEET */}
        {tab==="fleet"&&(
          <div>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
              <div><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:3}}>FLEET OVERVIEW</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Fleet Status</h2></div>
            </div>
            <div style={{display:"flex",gap:6,marginBottom:14,flexWrap:"wrap"}}>
              <input style={{...IS,maxWidth:220}} placeholder="Search…" value={search} onChange={e=>setSearch(e.target.value)}/>
              {["all",...MOTO.map(m=>m.key)].map(k=>{const m=motoOf(k);return(<button key={k} onClick={()=>setMotoFilter(k)} style={{background:motoFilter===k?(k==="all"?RED:m.color):"transparent",color:motoFilter===k?"#000":P.td,border:`1px solid ${motoFilter===k?(k==="all"?RED:m.color):P.b0}`,borderRadius:3,padding:"5px 10px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:0.8}}>{k==="all"?"ALL":k}</button>);}) }
            </div>
            <div style={{fontSize:8,color:P.td,letterSpacing:3,marginBottom:10,paddingBottom:6,borderBottom:`1px solid ${P.b0}`,display:"flex",justifyContent:"space-between"}}>
              <span>PRESS / TEST DRIVE CARS</span><span style={{color:P.okl}}>{pressCars.filter(isReady).length} READY</span>
            </div>
            {MOTO.filter(m=>motoFilter==="all"||motoFilter===m.key).map(mg=>{
              const grp=sortedPress.filter(c=>c.motoKey===mg.key&&(!search||String(c.number).includes(search)||c.grade.toLowerCase().includes(search.toLowerCase())));
              if(!grp.length)return null;
              return(<div key={mg.key} style={{marginBottom:20}}>
                <div style={{display:"flex",alignItems:"center",gap:7,marginBottom:8,paddingBottom:5,borderBottom:`1px solid ${P.b0}`}}><div style={{width:2,height:14,background:mg.color,borderRadius:1}}/><span style={{fontSize:10,fontWeight:700,color:mg.color,letterSpacing:1.2}}>{mg.label}</span><span style={{fontSize:9,color:P.td}}>{grp.length} vehicles</span></div>
                <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(220px,1fr))",gap:7}}>
                  {grp.map(car=>{const d=car.driver?guestMap[car.driver]:null;const inLu=lineup.has(car.id);const rdy=isReady(car);const hasDmg=car.status.damageNotes||car.status.damagePhotos?.length>0;return(
                    <div key={car.id} style={{background:P.s1,border:`1px solid ${rdy?P.okl+"33":hasDmg?P.wnl+"33":car.driver?mg.color+"33":P.b0}`,borderRadius:5,padding:"10px 11px",opacity:inLu?1:0.4}}>
                      <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:5}}>
                        <div style={{fontSize:16,fontWeight:700,color:mg.color}}>{padNum(car.number)}</div>
                        <div style={{display:"flex",gap:4,alignItems:"center"}}>
                          {hasDmg&&<Ic.alert width={10} height={10} style={{color:P.wnl}}/>}
                          {!inLu&&<span style={{fontSize:7,color:P.td,background:P.b1,padding:"1px 4px",borderRadius:2}}>OFF</span>}
                          <span style={{fontSize:8,background:rdy?P.okd:P.rd,color:rdy?P.okl:P.td,padding:"1px 5px",borderRadius:2,fontWeight:700}}>{rdy?"READY":"PENDING"}</span>
                        </div>
                      </div>
                      <div style={{fontSize:10,fontWeight:600,marginBottom:1}}>{car.grade}</div>
                      <div style={{fontSize:9,color:P.td,marginBottom:5}}>{car.exterior}</div>
                      {/* SoC */}
                      <div style={{marginBottom:6}}><SoCBar soc={car.soc} compact isEV={car.fuel==="EV"}/></div>
                      <StatusBar car={car}/>
                      {d&&<div style={{marginTop:6,paddingTop:5,borderTop:`1px solid ${P.b0}`,fontSize:9}}><div style={{color:P.okl,fontWeight:600}}>{d.name}</div><div style={{color:P.td,fontFamily:"monospace",marginTop:1}}>{fmtTime(car.checkIn)}</div></div>}
                    </div>
                  );})}
                </div>
              </div>);
            })}
            {/* Staff Cars */}
            <div style={{marginTop:20,paddingTop:14,borderTop:`1px solid ${P.b0}`}}>
              <div style={{fontSize:8,color:P.td,letterSpacing:3,marginBottom:10,display:"flex",justifyContent:"space-between"}}><span>STAFF CARS</span><span style={{color:P.okl}}>{staffCars.filter(isReady).length} READY</span></div>
              <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))",gap:7}}>
                {staffCars.filter(c=>!search||String(c.number).includes(search)||c.role?.toLowerCase().includes(search.toLowerCase())).map(car=>{const mg=motoOf(car.motoKey);const rdy=isReady(car);const hasDmg=car.status.damageNotes||car.status.damagePhotos?.length>0;return(
                  <div key={car.id} style={{background:P.s1,border:`1px solid ${rdy?P.okl+"22":hasDmg?P.wnl+"22":P.b0}`,borderRadius:5,padding:"10px 11px"}}>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:5}}>
                      <span style={{fontSize:13,fontWeight:700,color:mg.color}}>S-{padNum(car.number)}</span>
                      <div style={{display:"flex",gap:4}}>{hasDmg&&<Ic.alert width={10} height={10} style={{color:P.wnl}}/>}<span style={{fontSize:8,background:rdy?P.okd:P.rd,color:rdy?P.okl:P.td,padding:"1px 5px",borderRadius:2,fontWeight:700}}>{rdy?"READY":"PENDING"}</span></div>
                    </div>
                    <div style={{fontSize:10,fontWeight:600,marginBottom:1}}>{car.model} {car.grade}</div>
                    <div style={{fontSize:9,color:P.inl,marginBottom:5}}>{car.role}</div>
                    <div style={{marginBottom:5}}><SoCBar soc={car.soc} compact isEV={car.fuel==="EV"}/></div>
                    <StatusBar car={car} compact/>
                  </div>
                );})}
              </div>
            </div>
          </div>
        )}

        {/* GUESTS */}
        {tab==="guests"&&(
          <div>
            <div style={{marginBottom:14}}><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:3}}>250 INVITEES</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Guest List</h2></div>
            <input style={{...IS,maxWidth:280,marginBottom:12}} placeholder="Search name, group or company…" value={gSearch} onChange={e=>setGSearch(e.target.value)}/>
            <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,overflow:"hidden"}}>
              <div style={{display:"grid",gridTemplateColumns:"48px 1fr 100px 110px 60px 200px 75px",padding:"7px 12px",borderBottom:`1px solid ${P.b0}`,fontSize:8,color:P.td,letterSpacing:2}}><div>ID</div><div>NAME</div><div>GROUP</div><div>COMPANY</div><div>ROLE</div><div>VEHICLE</div><div>STATUS</div></div>
              <div style={{maxHeight:520,overflowY:"auto"}}>
                {guests.filter(g=>g.name.toLowerCase().includes(gSearch.toLowerCase())||g.group.toLowerCase().includes(gSearch.toLowerCase())||g.company?.toLowerCase().includes(gSearch.toLowerCase())).slice(0,120).map((g,i)=>{
                  const asDrv=pressCars.find(c=>c.driver===g.id);const asPax=pressCars.find(c=>(c.passengers||[]).includes(g.id));const car=asDrv||asPax;const mg=car?motoOf(car.motoKey):null;const role=asDrv?"DRIVER":asPax?"PASSENGER":"";
                  return(
                    <div key={g.id} style={{display:"grid",gridTemplateColumns:"48px 1fr 100px 110px 60px 200px 75px",padding:"7px 12px",borderBottom:`1px solid ${P.b0}`,fontSize:10,alignItems:"center",background:i%2===0?"transparent":P.s0}}>
                      <div style={{color:P.td,fontSize:9,fontFamily:"monospace"}}>{g.id}</div>
                      <div style={{fontWeight:500}}>{g.name}</div>
                      <div style={{color:P.td,fontSize:9}}>{g.group}</div>
                      <div style={{color:P.td,fontSize:9}}>{g.company}</div>
                      <div>{role&&<span style={{fontSize:8,background:role==="DRIVER"?P.rg:P.ind,color:role==="DRIVER"?RED:P.inl,border:`1px solid ${role==="DRIVER"?RED+"33":P.inl+"33"}`,borderRadius:2,padding:"1px 5px",fontWeight:700,letterSpacing:0.8}}>{role}</span>}</div>
                      <div>{car?<span style={{color:mg?.color,fontSize:9}}>{padNum(car.number)} {car.grade}{asDrv&&car.checkIn?<span style={{color:P.td}}> · {fmtTime(car.checkIn)}</span>:""}</span>:<span style={{color:P.tf}}>—</span>}</div>
                      <div><span style={{fontSize:8,background:car?P.okd:P.b0,color:car?P.okl:P.td,border:`1px solid ${car?P.okl+"33":P.b1}`,borderRadius:2,padding:"1px 5px",fontWeight:700}}>{car?"ASSIGNED":"PENDING"}</span></div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        )}

        {/* ROUTES & SWAPS */}
        {tab==="routes"&&(
          <div>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:16}}>
              <div><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:3}}>FARO · JUNE 2024</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Routes & Swaps</h2></div>
              <button onClick={exportSwaps} style={{display:"flex",alignItems:"center",gap:5,background:"transparent",color:P.td,border:`1px solid ${P.b1}`,borderRadius:4,padding:"6px 11px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1}}><Ic.dl width={11} height={11}/>EXPORT LOG</button>
            </div>
            {["1A","1B"].map(route=>(
              <div key={route} style={{marginBottom:24}}>
                <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:12}}>
                  <div style={{width:2,height:16,background:route==="1A"?RED:P.inl,borderRadius:1}}/>
                  <span style={{fontSize:11,fontWeight:700,color:route==="1A"?RED:P.inl,letterSpacing:1.5}}>ROUTE {route}</span>
                  <span style={{fontSize:10,color:P.td}}>{route==="1A"?"Faro → Vila Real · 55 km · 1h 05min":"Vila Real → Faro · 55 km · 1h 13min"}</span>
                </div>
                <div style={{position:"relative",display:"flex",gap:0}}>
                  <div style={{position:"absolute",top:18,left:18,right:18,height:1,background:route==="1A"?RED+"33":P.inl+"33",zIndex:0}}/>
                  {STOPS.filter(s=>s.route===route).map(stop=>{const cnt=swapLog.filter(l=>l.stopId===stop.id).length;return(
                    <div key={stop.id} style={{flex:1,display:"flex",flexDirection:"column",alignItems:"center",zIndex:1}}>
                      <div style={{width:36,height:36,borderRadius:"50%",background:cnt>0?stop.color:P.s2,border:`1.5px solid ${stop.color}`,display:"flex",alignItems:"center",justifyContent:"center",marginBottom:7,color:cnt>0?P.bg:stop.color,fontSize:10,fontWeight:700,boxShadow:cnt>0?`0 0 12px ${stop.color}44`:"none"}}>{stop.id}</div>
                      <div style={{textAlign:"center",padding:"0 4px"}}>
                        <div style={{fontSize:10,fontWeight:700,color:stop.color,marginBottom:1}}>{stop.name}</div>
                        <div style={{fontSize:8,color:P.td,marginBottom:5}}>{stop.sub}</div>
                        <div style={{fontSize:8,background:stop.color+"15",color:stop.color,border:`1px solid ${stop.color}22`,borderRadius:2,padding:"1px 6px",marginBottom:6,fontWeight:600}}>{stop.label}</div>
                        {cnt>0&&<div style={{fontSize:9,color:P.okl,fontWeight:600,marginBottom:4}}>{cnt} logged</div>}
                        <button onClick={()=>openSwap(stop.id)} style={{background:"transparent",border:`1px solid ${stop.color}`,color:stop.color,borderRadius:3,padding:"5px 8px",cursor:"pointer",fontSize:9,fontWeight:700,display:"block",width:"100%",letterSpacing:0.8}}>REGISTER</button>
                      </div>
                    </div>
                  );})}
                </div>
                <div style={{marginTop:14,padding:"10px 12px",background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5}}>
                  <div style={{fontSize:8,color:P.td,letterSpacing:2,marginBottom:8}}>ACTIVE CARS</div>
                  <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                    {lineupCars.filter(c=>c.driver).map(car=>{const mg=motoOf(car.motoKey);const d=guestMap[car.driver];return(
                      <div key={car.id} onClick={()=>openSwap(route==="1A"?1:4)} style={{display:"flex",alignItems:"center",gap:6,padding:"5px 10px",background:P.s2,border:`1px solid ${mg.color}33`,borderRadius:3,cursor:"pointer"}} onMouseEnter={e=>e.currentTarget.style.borderColor=mg.color} onMouseLeave={e=>e.currentTarget.style.borderColor=mg.color+"33"}>
                        <span style={{fontSize:11,fontWeight:700,color:mg.color}}>{padNum(car.number)}</span>
                        <div><div style={{fontSize:9,fontWeight:500}}>{d?.name.split(" ")[0]}</div><div style={{fontSize:8,color:socColor(car.soc),fontFamily:"monospace"}}>{car.soc}%</div></div>
                      </div>
                    );})}
                    {!lineupCars.filter(c=>c.driver).length&&<span style={{fontSize:10,color:P.td}}>No cars assigned yet</span>}
                  </div>
                </div>
              </div>
            ))}
            <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,overflow:"hidden"}}>
              <div style={{padding:"8px 12px",borderBottom:`1px solid ${P.b0}`,fontSize:8,color:P.td,letterSpacing:2.5}}>SWAP LOG — {swapLog.length} EVENTS</div>
              <div style={{display:"grid",gridTemplateColumns:"85px 75px 80px 1fr",padding:"6px 12px",fontSize:8,color:P.td,letterSpacing:2,borderBottom:`1px solid ${P.b0}`}}><div>TIME</div><div>STOP</div><div>TYPE</div><div>DETAIL</div></div>
              {!swapLog.length&&<div style={{padding:18,textAlign:"center",color:P.td,fontSize:11}}>No swaps registered yet</div>}
              <div style={{maxHeight:240,overflowY:"auto"}}>
                {swapLog.map((s,i)=>(
                  <div key={s.id} style={{display:"grid",gridTemplateColumns:"85px 75px 80px 1fr",padding:"7px 12px",borderBottom:`1px solid ${P.b0}`,fontSize:10,alignItems:"center",background:i%2===0?"transparent":P.s0}}>
                    <div style={{color:P.td,fontFamily:"monospace",fontSize:9}}>{fmtTime(s.time)}</div>
                    <div style={{fontSize:9,color:P.td}}>{s.stop}</div>
                    <div><span style={{fontSize:8,background:s.type==="driver"?P.ind:s.type==="car"?P.wnd:P.okd,color:s.type==="driver"?P.inl:s.type==="car"?P.wnl:P.okl,padding:"1px 5px",borderRadius:2,fontWeight:700}}>{s.type==="driver"?"DRIVER":s.type==="car"?"CAR CHG":"RETURN"}</span></div>
                    <div>{s.type==="driver"&&<span><span style={{color:P.td}}>{s.carNum}</span> · {s.from} <span style={{color:P.td}}>→</span> <span style={{color:P.okl}}>{s.to}</span></span>}{s.type==="car"&&<span>{s.guestName} <span style={{color:P.td}}>{s.fromNum} → {s.toNum}</span></span>}{s.type==="handback"&&<span style={{color:P.okl}}>{s.carNum} returned</span>}</div>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {/* TRACKING */}
        {tab==="tracking"&&(
          <div>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:14}}>
              <div><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:3}}>LIVE GPS · ALGARVE</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Vehicle Tracking</h2></div>
              <div style={{display:"flex",alignItems:"center",gap:6}}><div style={{width:6,height:6,borderRadius:"50%",background:P.okl}}/><span style={{fontSize:9,color:P.okl,letterSpacing:1}}>LIVE</span></div>
            </div>
            <div style={{display:"flex",gap:5,marginBottom:12,flexWrap:"wrap"}}>
              {[["all","ALL"],["press","PRESS"],["staff","STAFF"],["moving","MOVING"],["stopped","STOPPED"]].map(([v,l])=>(
                <button key={v} onClick={()=>setTrackFilter(v)} style={{background:trackFilter===v?RED:"transparent",color:trackFilter===v?"#fff":P.td,border:`1px solid ${trackFilter===v?RED:P.b0}`,borderRadius:3,padding:"4px 10px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1}}>{l}</button>
              ))}
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 280px",gap:12}}>
              <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:8,overflow:"hidden",height:500}}>
                <MapView cars={[...pressCars,...staffCars]} guestMap={guestMap} focus={trackFocus} setFocus={setTrackFocus} trackFilter={trackFilter}/>
              </div>
              <div style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:8,overflow:"hidden",height:500,display:"flex",flexDirection:"column"}}>
                <div style={{padding:"9px 12px",borderBottom:`1px solid ${P.b0}`,fontSize:8,color:P.td,letterSpacing:2}}>VEHICLE LIST</div>
                <div style={{overflowY:"auto",flex:1}}>
                  {[...pressCars,...staffCars].filter(c=>{if(trackFilter==="press")return c.type==="press";if(trackFilter==="staff")return c.type==="staff";if(trackFilter==="moving")return c.moving;if(trackFilter==="stopped")return!c.moving;return true;}).map(car=>{
                    const mg=motoOf(car.motoKey);const isFocus=trackFocus===car.id;const d=car.driver?guestMap[car.driver]:null;const pList=(car.passengers||[]).map(p=>guestMap[p]).filter(Boolean);
                    return(
                      <div key={car.id} onClick={()=>setTrackFocus(isFocus?null:car.id)} style={{padding:"8px 12px",borderBottom:`1px solid ${P.b0}`,cursor:"pointer",background:isFocus?mg.color+"10":"transparent"}}>
                        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:2}}>
                          <div style={{display:"flex",alignItems:"center",gap:5}}>
                            <div style={{width:5,height:5,borderRadius:"50%",background:car.moving?P.okl:P.tf}}/>
                            <span style={{fontSize:11,fontWeight:700,color:mg.color}}>{car.type==="staff"?"S-":""}{padNum(car.number)}</span>
                            <span style={{fontSize:8,color:P.td}}>{car.grade}</span>
                          </div>
                          <span style={{fontSize:8,background:car.moving?P.okd:P.b1,color:car.moving?P.okl:P.td,padding:"1px 4px",borderRadius:2,fontWeight:700}}>{car.moving?"MOVING":"STOPPED"}</span>
                        </div>
                        <div style={{fontSize:10,color:P.t,marginLeft:10,marginBottom:2}}>{LOC_NAMES[car.locIdx||0]}</div>
                        {/* SoC in tracking list */}
                        <div style={{marginLeft:10,marginBottom:2}}><SoCBar soc={car.soc} compact isEV={car.fuel==="EV"}/></div>
                        <div style={{fontSize:9,color:P.td,marginLeft:10,display:"flex",gap:8}}><span>{d?d.name.split(" ")[0]+" "+d.name.split(" ")[1]:"No driver"}</span>{pList.length>0&&<span>{pList.length} pax</span>}<span style={{fontFamily:"monospace"}}>{fmtAgo(car.lastUpdate)}</span></div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          </div>
        )}

        {/* LINE-UP */}
        {tab==="lineup"&&(
          <div>
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:12}}>
              <div><div style={{fontSize:8,color:P.td,letterSpacing:3.5,marginBottom:3}}>EVENT CONFIGURATION</div><h2 style={{margin:0,fontSize:20,fontWeight:700}}>Line-Up Management</h2></div>
              <div style={{display:"flex",gap:5}}>
                <button onClick={()=>setLineup(new Set(pressCars.map(c=>c.id)))} style={{background:"transparent",border:`1px solid ${P.inl}`,color:P.inl,borderRadius:3,padding:"5px 10px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1}}>ALL IN</button>
                <button onClick={()=>setLineup(new Set())} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:3,padding:"5px 10px",cursor:"pointer",fontSize:9,fontWeight:700,letterSpacing:1}}>ALL OUT</button>
              </div>
            </div>
            <p style={{color:P.td,fontSize:10,margin:"0 0 14px",lineHeight:1.7}}>Select which vehicles are active in today's line-up. Only vehicles marked <span style={{color:P.inl,fontWeight:700}}>IN</span> appear in the Hand-Out screen.</p>
            <div style={{display:"flex",gap:8,marginBottom:14}}>
              {MOTO.map(mg=>{const inC=pressCars.filter(c=>c.motoKey===mg.key&&lineup.has(c.id)).length;const tot=pressCars.filter(c=>c.motoKey===mg.key).length;return(
                <div key={mg.key} style={{background:P.s1,border:`1px solid ${P.b0}`,borderRadius:5,padding:"12px 14px",flex:1}}>
                  <div style={{fontSize:8,color:mg.color,letterSpacing:2,fontWeight:700,marginBottom:5}}>{mg.key}</div>
                  <div style={{fontSize:9,color:P.td,marginBottom:9}}>{mg.label}</div>
                  <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
                    <span style={{fontSize:20,fontWeight:700,color:mg.color,fontVariantNumeric:"tabular-nums"}}>{inC}<span style={{fontSize:10,color:P.td,fontWeight:400}}>/{tot}</span></span>
                    <div style={{display:"flex",gap:3}}>
                      <button onClick={()=>{setLineup(p=>{const n=new Set(p);pressCars.filter(c=>c.motoKey===mg.key).forEach(c=>n.add(c.id));return n;});}} style={{background:"transparent",border:`1px solid ${mg.color}`,color:mg.color,borderRadius:3,padding:"3px 7px",cursor:"pointer",fontSize:8,fontWeight:700}}>ALL IN</button>
                      <button onClick={()=>{setLineup(p=>{const n=new Set(p);pressCars.filter(c=>c.motoKey===mg.key).forEach(c=>n.delete(c.id));return n;});}} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:3,padding:"3px 7px",cursor:"pointer",fontSize:8,fontWeight:700}}>OUT</button>
                    </div>
                  </div>
                </div>
              );})}
            </div>
            {MOTO.map(mg=>{
              const grp=sortedPress.filter(c=>c.motoKey===mg.key);return(
                <div key={mg.key} style={{marginBottom:20}}>
                  <div style={{fontSize:8,color:mg.color,letterSpacing:2.5,fontWeight:700,padding:"3px 0",borderBottom:`1px solid ${mg.color}22`,marginBottom:8}}>{mg.label.toUpperCase()}</div>
                  <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(185px,1fr))",gap:6}}>
                    {grp.map(car=>{const inLu=lineup.has(car.id);const rdy=isReady(car);return(
                      <div key={car.id} onClick={()=>{setLineup(p=>{const n=new Set(p);inLu?n.delete(car.id):n.add(car.id);return n;});}} style={{background:inLu?P.s1:P.s0,border:`1px solid ${inLu?mg.color+"44":P.b0}`,borderRadius:4,padding:"10px 11px",cursor:"pointer",opacity:inLu?1:0.45,transition:"all 0.15s"}}>
                        <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:5}}>
                          <span style={{fontSize:14,fontWeight:700,color:inLu?mg.color:P.td}}>{padNum(car.number)}</span>
                          <div style={{width:16,height:16,borderRadius:2,border:`1.5px solid ${inLu?mg.color:P.b1}`,background:inLu?mg.color:"transparent",display:"flex",alignItems:"center",justifyContent:"center",flexShrink:0}}>{inLu&&<Ic.check width={9} height={9} style={{color:"white"}}/>}</div>
                        </div>
                        <div style={{fontSize:10,color:P.t,marginBottom:1}}>{car.grade}</div>
                        <div style={{fontSize:9,color:P.td,marginBottom:5}}>{car.exterior}</div>
                        <div style={{marginBottom:5}}><SoCBar soc={car.soc} compact isEV={car.fuel==="EV"}/></div>
                        <StatusBar car={car} compact/>
                        <div style={{marginTop:5,fontSize:7.5,letterSpacing:1.2,fontWeight:700,color:inLu?P.okl:P.td}}>{inLu?"IN LINE-UP":"NOT ACTIVE"}</div>
                      </div>
                    );})}
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      {/* STATUS PANEL */}
      {statusOpen&&<StatusPanel cars={pressCars} staffCars={staffCars} onUpdate={updateStatus} onNoteUpdate={updateNote} onClose={()=>setStatusOpen(false)}/>}

      {/* HAND-OUT MODAL */}
      {hoModal&&hoModal_car&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.88)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:20}} onClick={()=>setHoModal(null)}>
          <div style={{background:P.s0,border:`1.5px solid ${hoModal_mg.color}`,borderRadius:10,width:"min(760px,95vw)",maxHeight:"88vh",overflow:"hidden",display:"flex",flexDirection:"column",boxShadow:`0 0 80px ${hoModal_mg.color}20`}} onClick={e=>e.stopPropagation()}>
            <div style={{padding:"16px 20px",borderBottom:`1px solid ${P.b0}`,background:hoModal_mg.color+"08",display:"grid",gridTemplateColumns:"1fr auto 1fr",alignItems:"center",gap:12}}>
              <div>
                <div style={{fontSize:8,color:P.td,letterSpacing:3,marginBottom:4}}>VEHICLE ASSIGNMENT</div>
                <div style={{fontSize:26,fontWeight:700,color:hoModal_mg.color,lineHeight:1}}>{padNum(hoModal_car.number)}</div>
                <div style={{marginTop:6,maxWidth:180}}><SoCBar soc={hoModal_car.soc} isEV={hoModal_car.fuel==="EV"}/></div>
              </div>
              <div style={{textAlign:"center"}}>
                <div style={{fontSize:16,fontWeight:700}}>{hoModal_car.model} {hoModal_car.grade}</div>
                <div style={{fontSize:11,color:P.td,marginTop:2}}>{hoModal_mg.label} · {hoModal_car.exterior}</div>
                <div style={{marginTop:8}}><StatusBar car={hoModal_car}/></div>
              </div>
              <div style={{display:"flex",justifyContent:"flex-end"}}>
                <button onClick={()=>setHoModal(null)} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:4,width:28,height:28,display:"flex",alignItems:"center",justifyContent:"center",cursor:"pointer"}}><Ic.close width={11} height={11}/></button>
              </div>
            </div>
            <div style={{display:"flex",borderBottom:`1px solid ${P.b0}`}}>
              {["driver","passengers"].map(s=><button key={s} onClick={()=>setHoModal(h=>({...h,step:s}))} style={{flex:1,padding:"11px",background:hoModal.step===s?hoModal_mg.color+"14":"transparent",color:hoModal.step===s?hoModal_mg.color:P.td,border:"none",cursor:"pointer",fontSize:10,fontWeight:700,letterSpacing:1.5,borderBottom:hoModal.step===s?`2px solid ${hoModal_mg.color}`:"2px solid transparent"}}>{s==="driver"?"DRIVER":"PASSENGERS"}</button>)}
            </div>
            <div style={{padding:"14px 20px",overflowY:"auto",flex:1}}>
              {hoModal.step==="driver"&&(
                <div>
                  {hoModal_car.driver&&<div style={{background:hoModal_mg.color+"10",border:`1px solid ${hoModal_mg.color}33`,borderRadius:5,padding:"10px 14px",marginBottom:12,display:"flex",justifyContent:"space-between",alignItems:"center"}}><div><div style={{fontSize:8,color:P.td,letterSpacing:1.5,marginBottom:2}}>CURRENT DRIVER</div><div style={{fontSize:15,fontWeight:700,color:P.okl}}>{guestMap[hoModal_car.driver]?.name}</div></div><div style={{fontSize:9,color:P.td,fontFamily:"monospace"}}>{fmtTime(hoModal_car.checkIn)}</div></div>}
                  <input style={{...IS,marginBottom:10,fontSize:13,padding:"10px 14px"}} placeholder="Search guest by name or group…" value={hoDrvSearch} onChange={e=>setHoDrvSearch(e.target.value)} autoFocus/>
                  <div style={{maxHeight:340,overflowY:"auto",display:"flex",flexDirection:"column",gap:4}}>
                    {hoFreeGuests.filter(g=>g.id!==hoModal_car.driver&&g.name.toLowerCase().includes(hoDrvSearch.toLowerCase())).slice(0,60).map(g=>(
                      <div key={g.id} onClick={()=>{assignDriver(hoModal_car.id,g.id);setHoModal(h=>({...h,step:"passengers"}));}} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"11px 14px",borderRadius:4,border:`1px solid ${P.b0}`,cursor:"pointer",background:P.s1}} onMouseEnter={e=>e.currentTarget.style.borderColor=hoModal_mg.color} onMouseLeave={e=>e.currentTarget.style.borderColor=P.b0}>
                        <div><div style={{fontSize:14,fontWeight:600}}>{g.name}</div><div style={{fontSize:10,color:P.td,marginTop:1}}>{g.group} · {g.company}</div></div>
                        <span style={{fontSize:9,color:P.td,letterSpacing:1}}>SELECT →</span>
                      </div>
                    ))}
                  </div>
                </div>
              )}
              {hoModal.step==="passengers"&&(
                <div>
                  {hoModal_car.driver&&<div style={{marginBottom:12,padding:"10px 14px",background:P.okd,borderRadius:5,display:"flex",alignItems:"center",gap:8}}><div style={{width:22,height:22,borderRadius:"50%",background:P.okl,display:"flex",alignItems:"center",justifyContent:"center"}}><Ic.check width={11} height={11} style={{color:"white"}}/></div><div><div style={{fontSize:8,color:P.okl,letterSpacing:1,marginBottom:1}}>DRIVER ASSIGNED</div><div style={{fontSize:13,fontWeight:700}}>{guestMap[hoModal_car.driver]?.name}</div></div></div>}
                  <div style={{fontSize:10,color:P.td,marginBottom:10}}>Select additional passengers (optional)</div>
                  <input style={{...IS,marginBottom:10,fontSize:12,padding:"9px 13px"}} placeholder="Search passenger…" value={hoPaxSearch} onChange={e=>setHoPaxSearch(e.target.value)}/>
                  <div style={{maxHeight:280,overflowY:"auto",display:"flex",flexDirection:"column",gap:3}}>
                    {hoFreeGuests.filter(g=>g.id!==hoModal_car?.driver&&g.name.toLowerCase().includes(hoPaxSearch.toLowerCase())).slice(0,60).map(g=>{const sel=hoPending.includes(g.id);return(
                      <div key={g.id} onClick={()=>setHoPending(p=>sel?p.filter(x=>x!==g.id):[...p,g.id])} style={{display:"flex",justifyContent:"space-between",alignItems:"center",padding:"9px 13px",borderRadius:4,border:`1px solid ${sel?hoModal_mg.color:P.b0}`,background:sel?hoModal_mg.color+"10":P.s1,cursor:"pointer"}}>
                        <div><div style={{fontSize:13,fontWeight:sel?600:400}}>{g.name}</div><div style={{fontSize:10,color:P.td,marginTop:1}}>{g.group}</div></div>
                        <div style={{width:17,height:17,borderRadius:3,border:`1.5px solid ${sel?hoModal_mg.color:P.b1}`,background:sel?hoModal_mg.color:"transparent",display:"flex",alignItems:"center",justifyContent:"center"}}>{sel&&<Ic.check width={9} height={9} style={{color:"white"}}/>}</div>
                      </div>
                    );})}
                  </div>
                  <div style={{marginTop:14,display:"flex",gap:8}}>
                    <button onClick={()=>confirmPax(hoModal_car.id,hoPending)} style={{flex:1,background:hoModal_mg.color,color:"white",border:"none",borderRadius:5,padding:"12px",fontSize:13,fontWeight:700,cursor:"pointer",letterSpacing:1}}>CONFIRM · {hoPending.length} PASSENGER{hoPending.length!==1?"S":""}</button>
                    <button onClick={()=>setHoModal(null)} style={{background:"transparent",color:P.td,border:`1px solid ${P.b1}`,borderRadius:5,padding:"12px 16px",cursor:"pointer",fontSize:11}}>CANCEL</button>
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* SWAP MODAL */}
      {swapModal&&sm_stop&&(
        <div style={{position:"fixed",inset:0,background:"rgba(0,0,0,0.88)",zIndex:1000,display:"flex",alignItems:"center",justifyContent:"center",padding:16}} onClick={()=>setSwapModal(null)}>
          <div style={{background:P.s0,border:`1.5px solid ${sm_stop.color}`,borderRadius:10,width:"min(700px,95vw)",maxHeight:"88vh",overflow:"hidden",display:"flex",flexDirection:"column"}} onClick={e=>e.stopPropagation()}>
            <div style={{padding:"13px 18px",borderBottom:`1px solid ${P.b0}`,background:sm_stop.color+"08",display:"flex",justifyContent:"space-between",alignItems:"center"}}>
              <div><div style={{fontSize:8,color:P.td,letterSpacing:3,marginBottom:3}}>REGISTER · {sm_stop.label.toUpperCase()}</div><div style={{fontSize:15,fontWeight:700,color:sm_stop.color}}>{sm_stop.name} — {sm_stop.sub}</div></div>
              <button onClick={()=>setSwapModal(null)} style={{background:"transparent",border:`1px solid ${P.b1}`,color:P.td,borderRadius:4,width:28,height:28,display:"flex",alignItems:"center",justifyContent:"center",cursor:"pointer"}}><Ic.close width={11} height={11}/></button>
            </div>
            <div style={{padding:"14px 18px",overflowY:"auto",flex:1}}>
              {sm_stop.type==="driver"&&(
                <div>
                  <div style={{fontSize:10,color:P.td,marginBottom:14}}>Scan the car's NFC tag, then the new driver's QR badge. The current driver becomes a passenger automatically.</div>
                  {swCar&&swGuest?(
                    <div>
                      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:12}}>
                        <Confirmed label="VEHICLE" primary={`${padNum(swCar.number)} · ${swCar.model}`} secondary={`${swCar.grade} · SoC ${swCar.soc}%`} color={motoOf(swCar.motoKey).color} onClear={()=>setSwCar(null)}/>
                        <Confirmed label="NEW DRIVER" primary={swGuest.name} secondary={swGuest.group} color={RED} onClear={()=>setSwGuest(null)}/>
                      </div>
                      <div style={{background:P.s2,borderRadius:5,padding:"9px 13px",marginBottom:12,fontSize:11,color:P.td}}>Previous driver <span style={{color:P.t,fontWeight:600}}>{guestMap[swCar.driver]?.name||"—"}</span> will become a passenger.</div>
                      <button onClick={doDriverSwap} style={{width:"100%",background:RED,color:"white",border:"none",borderRadius:5,padding:12,fontSize:12,fontWeight:700,cursor:"pointer",letterSpacing:1.5}}>CONFIRM DRIVER CHANGE</button>
                    </div>
                  ):(
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12}}>
                      {swCar?<Confirmed label="VEHICLE" primary={`${padNum(swCar.number)} · ${swCar.model}`} secondary={`SoC ${swCar.soc}%`} color={motoOf(swCar.motoKey).color} onClear={()=>setSwCar(null)}/>:
                        <ScanPanel scanType="nfc" accentColor={P.inl} items={sm_assigned} onSelect={c=>setSwCar(c)} displayFn={c=>`${padNum(c.number)} · ${c.grade}`} subFn={c=>`${motoOf(c.motoKey).label} · SoC ${c.soc}%`}/>}
                      {swGuest?<Confirmed label="NEW DRIVER" primary={swGuest.name} secondary={swGuest.group} color={RED} onClear={()=>setSwGuest(null)}/>:
                        <ScanPanel scanType="qr" accentColor={RED} items={[...freeGuests,...(swCar?(swCar.passengers||[]).map(p=>guestMap[p]).filter(Boolean):[])]} onSelect={g=>setSwGuest(g)} displayFn={g=>g.name} subFn={g=>g.group+" · "+g.company}/>}
                    </div>
                  )}
                </div>
              )}
              {sm_stop.type==="car"&&(
                <div>
                  <div style={{fontSize:10,color:P.td,marginBottom:14}}>Scan the guest's QR badge, then the destination car's NFC tag. Their current car is detected automatically.</div>
                  {swCar&&swGuest?(
                    <div>
                      <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:12}}>
                        <Confirmed label="GUEST" primary={swGuest.name} secondary={swGuest.group} color={P.wnl} onClear={()=>setSwGuest(null)}/>
                        <Confirmed label="DESTINATION" primary={`${padNum(swCar.number)} · ${swCar.model}`} secondary={`SoC ${swCar.soc}%`} color={motoOf(swCar.motoKey).color} onClear={()=>setSwCar(null)}/>
                      </div>
                      {(()=>{const from=lineupCars.find(c=>c.driver===swGuest.id||(c.passengers||[]).includes(swGuest.id));return from&&<div style={{background:P.s2,borderRadius:5,padding:"9px 13px",marginBottom:12,fontSize:11,color:P.td}}>Moving from <span style={{color:motoOf(from.motoKey).color,fontWeight:600}}>{padNum(from.number)}</span> → <span style={{color:motoOf(swCar.motoKey).color,fontWeight:600}}>{padNum(swCar.number)}</span></div>;})()}
                      <button onClick={doCarSwap} style={{width:"100%",background:P.wnl,color:"#000",border:"none",borderRadius:5,padding:12,fontSize:12,fontWeight:700,cursor:"pointer",letterSpacing:1.5}}>CONFIRM CAR CHANGE</button>
                    </div>
                  ):(
                    <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:12}}>
                      {swGuest?<Confirmed label="GUEST" primary={swGuest.name} secondary={swGuest.group} color={P.wnl} onClear={()=>setSwGuest(null)}/>:
                        <ScanPanel scanType="qr" accentColor={P.wnl} items={[...sm_assigned.flatMap(c=>{const d=guestMap[c.driver];const pax=(c.passengers||[]).map(p=>guestMap[p]);return[d,...pax].filter(Boolean).map(g=>({...g,carId:c.id}));})]} onSelect={g=>setSwGuest(g)} displayFn={g=>g.name} subFn={g=>g.group}/>}
                      {swCar?<Confirmed label="DESTINATION" primary={`${padNum(swCar.number)} · ${swCar.grade}`} secondary={`SoC ${swCar.soc}%`} color={motoOf(swCar.motoKey).color} onClear={()=>setSwCar(null)}/>:
                        <ScanPanel scanType="nfc" accentColor={P.inl} items={sm_assigned.filter(c=>!swGuest||c.id!==swGuest.carId)} onSelect={c=>setSwCar(c)} displayFn={c=>`${padNum(c.number)} · ${c.grade}`} subFn={c=>`SoC ${c.soc}%`}/>}
                    </div>
                  )}
                </div>
              )}
              {sm_stop.type==="handback"&&(
                <div>
                  <div style={{fontSize:10,color:P.td,marginBottom:14}}>Scan the car's NFC tag to register its return to base.</div>
                  {swCar?(
                    <div>
                      <Confirmed label="RETURNING VEHICLE" primary={`${padNum(swCar.number)} · ${swCar.model} ${swCar.grade}`} secondary={`Driver: ${guestMap[swCar.driver]?.name||"—"} · SoC ${swCar.soc}%`} color={P.okl} onClear={()=>setSwCar(null)}/>
                      <button onClick={doHandback} style={{marginTop:12,width:"100%",background:P.okl,color:"#000",border:"none",borderRadius:5,padding:12,fontSize:12,fontWeight:700,cursor:"pointer",letterSpacing:1.5}}>CONFIRM VEHICLE RETURN</button>
                    </div>
                  ):(
                    <ScanPanel scanType="nfc" accentColor={P.okl} items={sm_assigned} onSelect={c=>setSwCar(c)} displayFn={c=>`${padNum(c.number)} · ${c.model} ${c.grade}`} subFn={c=>`${guestMap[c.driver]?.name||""} · SoC ${c.soc}%`}/>
                  )}
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
