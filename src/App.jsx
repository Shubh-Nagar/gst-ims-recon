import { useState, useCallback, useMemo, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  PieChart, Pie, Cell, Tooltip, ResponsiveContainer, Legend,
  BarChart, Bar, XAxis, YAxis, CartesianGrid,
  RadialBarChart, RadialBar,
} from "recharts";

const TOLERANCE = 10;

const T = {
  bg: "#0b0e1a", surface: "#111827", surfaceAlt: "#161d2e",
  border: "#1e2d47", text: "#e4eaf5", muted: "#5d7aad", dim: "#2e3f62",
  amber: "#f59e0b", amberBg: "#2d1e06",
  green: "#10b981", greenBg: "#052c1e",
  red: "#f87171",   redBg: "#2c0b0b",
  yellow: "#fbbf24",yellowBg: "#2c1c04",
  purple: "#a78bfa",purpleBg: "#1e1040",
  blue: "#60a5fa",  blueBg: "#0c1f40",
  cyan: "#22d3ee",  cyanBg: "#042836",
  mono: "'JetBrains Mono','Courier New',monospace",
  sans: "'Inter',system-ui,sans-serif",
};

/* ── helpers ─────────────────────────────────────────────── */
const normalizeKey = s => s?.toString().trim().toUpperCase().replace(/[\s\-\/\\\.]+/g,"") || "";
const parseAmt = v => { if (!v && v!==0) return 0; return parseFloat(v.toString().replace(/,/g,"").trim())||0; };
const fmt  = v => "₹"+new Intl.NumberFormat("en-IN",{minimumFractionDigits:2,maximumFractionDigits:2}).format(parseFloat(v)||0);
const fmtL = v => { const n=parseFloat(v)||0; if(Math.abs(n)>=10000000) return "₹"+(n/10000000).toFixed(2)+"Cr"; if(Math.abs(n)>=100000) return "₹"+(n/100000).toFixed(2)+"L"; if(Math.abs(n)>=1000) return "₹"+(n/1000).toFixed(1)+"K"; return fmt(n); };
const pct  = (a,b) => b===0?0:Math.round(a/b*100);

function autoMap(headers) {
  const h = headers.map(x => x?.toString().toLowerCase().replace(/[^a-z]/g,""));
  const find = (...kws) => { for(const kw of kws){const i=h.findIndex(x=>x.includes(kw));if(i!==-1)return headers[i];} return ""; };
  return {
    gstin:        find("suppliergstin","gstinofsupp","gstin","gstno"),
    name:         find("tradelegalnameofsupp","tradename","legalname","suppliername","partyname","name"),
    invoiceNo:    find("invoiceno","invoicenumber","billno","billnumber","voucherno","documentno","invno","docno"),
    invoiceDate:  find("invoicedate","billdate","documentdate","invdate","date"),
    taxableValue: find("taxablevalue","taxableamount","taxable","assessablevalue"),
    igst:         find("integratedtax","igstamount","igst"),
    cgst:         find("centraltax","cgstamount","cgst"),
    sgst:         find("stateutax","sgstamount","sgst","utgst"),
    cess:         find("cess","compensationcess"),
  };
}

function runReconciliation(prRows,imsRows,prMap,imsMap) {
  const results=[]; const prHit=new Set();
  const prIdx={};
  prRows.forEach((row,i)=>{ const k=normalizeKey(row[prMap.gstin])+"__"+normalizeKey(row[prMap.invoiceNo]); prIdx[k]={...row,_i:i}; });
  imsRows.forEach((imsRow,i)=>{
    const g=normalizeKey(imsRow[imsMap.gstin]); const inv=normalizeKey(imsRow[imsMap.invoiceNo]); const k=g+"__"+inv; const pr=prIdx[k];
    const ims={taxable:parseAmt(imsRow[imsMap.taxableValue]),igst:parseAmt(imsRow[imsMap.igst]),cgst:parseAmt(imsRow[imsMap.cgst]),sgst:parseAmt(imsRow[imsMap.sgst]),cess:parseAmt(imsRow[imsMap.cess])};
    if(pr){
      prHit.add(k);
      const prV={taxable:parseAmt(pr[prMap.taxableValue]),igst:parseAmt(pr[prMap.igst]),cgst:parseAmt(pr[prMap.cgst]),sgst:parseAmt(pr[prMap.sgst])};
      const match=Math.abs(ims.taxable-prV.taxable)<=TOLERANCE&&Math.abs(ims.igst-prV.igst)<=TOLERANCE&&Math.abs(ims.cgst-prV.cgst)<=TOLERANCE&&Math.abs(ims.sgst-prV.sgst)<=TOLERANCE;
      results.push({id:`ims_${i}`,gstin:g,name:imsRow[imsMap.name]||pr[prMap.name]||"",invoiceNo:imsRow[imsMap.invoiceNo]||"",invoiceDate:imsRow[imsMap.invoiceDate]?.toString()||"",ims,pr:prV,diff:{taxable:ims.taxable-prV.taxable,igst:ims.igst-prV.igst,cgst:ims.cgst-prV.cgst,sgst:ims.sgst-prV.sgst},matchType:match?"MATCHED":"MISMATCH",suggestedAction:match?"ACCEPT":"PENDING",inPR:true,inIMS:true});
    } else {
      results.push({id:`ims_${i}`,gstin:g,name:imsRow[imsMap.name]||"",invoiceNo:imsRow[imsMap.invoiceNo]||"",invoiceDate:imsRow[imsMap.invoiceDate]?.toString()||"",ims,pr:{taxable:0,igst:0,cgst:0,sgst:0},diff:{taxable:ims.taxable,igst:ims.igst,cgst:ims.cgst,sgst:ims.sgst},matchType:"NOT_IN_PR",suggestedAction:"PENDING",inPR:false,inIMS:true});
    }
  });
  prRows.forEach((row,i)=>{
    const k=normalizeKey(row[prMap.gstin])+"__"+normalizeKey(row[prMap.invoiceNo]);
    if(!prHit.has(k)){
      const prV={taxable:parseAmt(row[prMap.taxableValue]),igst:parseAmt(row[prMap.igst]),cgst:parseAmt(row[prMap.cgst]),sgst:parseAmt(row[prMap.sgst])};
      results.push({id:`pr_${i}`,gstin:normalizeKey(row[prMap.gstin]),name:row[prMap.name]||"",invoiceNo:row[prMap.invoiceNo]||"",invoiceDate:row[prMap.invoiceDate]?.toString()||"",ims:{taxable:0,igst:0,cgst:0,sgst:0,cess:0},pr:prV,diff:{taxable:-prV.taxable,igst:-prV.igst,cgst:-prV.cgst,sgst:-prV.sgst},matchType:"NOT_IN_IMS",suggestedAction:"FOLLOW_UP",inPR:true,inIMS:false});
    }
  });
  return results;
}

/* ── sample data ─────────────────────────────────────────── */
const SAMPLE = {
  pr:[
    {"Supplier GSTIN":"27AABCU9603R1ZV","Supplier Name":"ABC Manufacturing Pvt Ltd","Invoice No":"INV-001","Invoice Date":"01-Apr-2025","Taxable Value":100000,"IGST":0,"CGST":9000,"SGST":9000},
    {"Supplier GSTIN":"27AABCU9603R1ZV","Supplier Name":"ABC Manufacturing Pvt Ltd","Invoice No":"INV-002","Invoice Date":"05-Apr-2025","Taxable Value":50000,"IGST":0,"CGST":4500,"SGST":4500},
    {"Supplier GSTIN":"29AABCF1234R1Z5","Supplier Name":"XYZ Traders","Invoice No":"XYZ/25-26/101","Invoice Date":"10-Apr-2025","Taxable Value":200000,"IGST":36000,"CGST":0,"SGST":0},
    {"Supplier GSTIN":"27AAACT2727Q1ZX","Supplier Name":"Tech Solutions India","Invoice No":"TS-2025-456","Invoice Date":"15-Apr-2025","Taxable Value":80000,"IGST":0,"CGST":7200,"SGST":7200},
    {"Supplier GSTIN":"06AABCP5108R1Z7","Supplier Name":"Prime Goods Corporation","Invoice No":"PG/APR/001","Invoice Date":"20-Apr-2025","Taxable Value":150000,"IGST":27000,"CGST":0,"SGST":0},
    {"Supplier GSTIN":"27AABCM4678P1Z9","Supplier Name":"Metro Supplies Ltd","Invoice No":"MS-2025-789","Invoice Date":"22-Apr-2025","Taxable Value":60000,"IGST":0,"CGST":5400,"SGST":5400},
    {"Supplier GSTIN":"33AABCS1234N1ZP","Supplier Name":"South Star Traders","Invoice No":"ST/25-26/55","Invoice Date":"25-Apr-2025","Taxable Value":90000,"IGST":16200,"CGST":0,"SGST":0},
  ],
  ims:[
    {"GSTIN of Supplier":"27AABCU9603R1ZV","Trade/Legal Name":"ABC Manufacturing Pvt Ltd","Invoice No":"INV-001","Invoice Date":"01/04/2025","Taxable Value":100000,"Integrated Tax":0,"Central Tax":9000,"State/UT Tax":9000,"Cess":0},
    {"GSTIN of Supplier":"27AABCU9603R1ZV","Trade/Legal Name":"ABC Manufacturing Pvt Ltd","Invoice No":"INV-002","Invoice Date":"05/04/2025","Taxable Value":50000,"Integrated Tax":0,"Central Tax":4500,"State/UT Tax":4500,"Cess":0},
    {"GSTIN of Supplier":"29AABCF1234R1Z5","Trade/Legal Name":"XYZ Traders","Invoice No":"XYZ/25-26/101","Invoice Date":"10/04/2025","Taxable Value":200000,"Integrated Tax":36000,"Central Tax":0,"State/UT Tax":0,"Cess":0},
    {"GSTIN of Supplier":"27AAACT2727Q1ZX","Trade/Legal Name":"Tech Solutions India","Invoice No":"TS-2025-456","Invoice Date":"15/04/2025","Taxable Value":82500,"Integrated Tax":0,"Central Tax":7425,"State/UT Tax":7425,"Cess":0},
    {"GSTIN of Supplier":"27AABCM4678P1Z9","Trade/Legal Name":"Metro Supplies Ltd","Invoice No":"MS-2025-789","Invoice Date":"22/04/2025","Taxable Value":60000,"Integrated Tax":0,"Central Tax":5400,"State/UT Tax":5400,"Cess":0},
    {"GSTIN of Supplier":"33AABCS1234N1ZP","Trade/Legal Name":"South Star Traders","Invoice No":"ST/25-26/55","Invoice Date":"25/04/2025","Taxable Value":90000,"Integrated Tax":16200,"Central Tax":0,"State/UT Tax":0,"Cess":0},
    {"GSTIN of Supplier":"36AABCR5678K1ZT","Trade/Legal Name":"Rapid Commerce Pvt Ltd","Invoice No":"RC/2025/301","Invoice Date":"28/04/2025","Taxable Value":45000,"Integrated Tax":8100,"Central Tax":0,"State/UT Tax":0,"Cess":0},
    {"GSTIN of Supplier":"24AABCV9012H1ZE","Trade/Legal Name":"Vision Corp India","Invoice No":"VC-APR-88","Invoice Date":"30/04/2025","Taxable Value":120000,"Integrated Tax":21600,"Central Tax":0,"State/UT Tax":0,"Cess":0},
  ],
};

/* ── configs ─────────────────────────────────────────────── */
const STATUS = {
  MATCHED:    {label:"Matched",    color:T.green,  bg:T.greenBg},
  MISMATCH:   {label:"Mismatch",   color:T.red,    bg:T.redBg},
  NOT_IN_PR:  {label:"Not in PR",  color:T.yellow, bg:T.yellowBg},
  NOT_IN_IMS: {label:"Not in IMS", color:T.purple, bg:T.purpleBg},
};
const ACTION = {
  ACCEPT:    {label:"Accept",    color:T.green,  bg:T.greenBg},
  PENDING:   {label:"Pending",   color:T.amber,  bg:T.amberBg},
  REJECT:    {label:"Reject",    color:T.red,    bg:T.redBg},
  NO_ACTION: {label:"No Action", color:T.muted,  bg:T.border},
  FOLLOW_UP: {label:"Follow Up", color:T.purple, bg:T.purpleBg},
};

/* ── sub-components ──────────────────────────────────────── */
function Badge({cfg,children}){ return <span style={{display:"inline-block",padding:"2px 8px",borderRadius:4,fontSize:11,fontWeight:500,color:cfg.color,background:cfg.bg,whiteSpace:"nowrap"}}>{children||cfg.label}</span>; }
function Diff({val}){ const n=parseFloat(val)||0; if(Math.abs(n)<0.01) return <span style={{color:T.muted}}>—</span>; return <span style={{color:Math.abs(n)<=TOLERANCE?T.green:T.red,fontFamily:T.mono}}>{n>0?"+":""}{fmt(n)}</span>; }

function DropZone({label,icon,file,count,onFile,dragKey,dragOver,setDragOver}){
  const ref=useRef();
  return(
    <div onDragOver={e=>{e.preventDefault();setDragOver(dragKey);}} onDragLeave={()=>setDragOver(null)}
      onDrop={e=>{e.preventDefault();setDragOver(null);onFile(e.dataTransfer.files[0]);}} onClick={()=>ref.current?.click()}
      style={{border:`2px dashed ${dragOver===dragKey?T.amber:file?T.green:T.dim}`,borderRadius:12,padding:"32px 20px",textAlign:"center",cursor:"pointer",background:dragOver===dragKey?`${T.amber}0a`:file?`${T.green}08`:T.surface,transition:"all 0.2s"}}>
      <input ref={ref} type="file" accept=".xlsx,.xls,.csv" style={{display:"none"}} onChange={e=>onFile(e.target.files[0])}/>
      <div style={{fontSize:32,marginBottom:10}}>{icon}</div>
      <div style={{fontWeight:600,fontSize:15,color:file?T.green:T.text,marginBottom:6}}>{label}</div>
      {file?(<><div style={{color:T.green,fontFamily:T.mono,fontSize:12,wordBreak:"break-all"}}>{file.name}</div><div style={{color:T.muted,fontSize:12,marginTop:4}}>{count} records loaded</div></>)
           :(<div style={{color:T.muted,fontSize:13}}>Drag & drop or click to upload<br/><span style={{fontSize:11}}>Supports .xlsx .xls .csv</span></div>)}
    </div>
  );
}

function FieldMap({label,value,options,onChange}){
  return(
    <div style={{marginBottom:10}}>
      <div style={{fontSize:11,color:T.muted,marginBottom:4,fontWeight:500,textTransform:"uppercase",letterSpacing:"0.4px"}}>{label}</div>
      <select value={value} onChange={e=>onChange(e.target.value)}
        style={{width:"100%",background:T.bg,border:`1px solid ${T.dim}`,borderRadius:6,padding:"6px 8px",color:value?T.text:T.muted,fontSize:12,cursor:"pointer",outline:"none"}}>
        <option value="">— not mapped —</option>
        {options.map(h=><option key={h} value={h}>{h}</option>)}
      </select>
    </div>
  );
}

/* ── tooltip for recharts ────────────────────────────────── */
const ChartTip = ({active,payload,label})=>{
  if(!active||!payload?.length) return null;
  return(
    <div style={{background:T.surface,border:`1px solid ${T.border}`,borderRadius:8,padding:"10px 14px",fontSize:12}}>
      {label&&<div style={{color:T.muted,marginBottom:6}}>{label}</div>}
      {payload.map((p,i)=><div key={i} style={{color:p.color||T.text,marginBottom:2}}>{p.name}: <strong>{p.value}</strong></div>)}
    </div>
  );
};

/* ── Excel multi-sheet export ────────────────────────────── */
function buildExcelRow(r, action){
  return {
    "Supplier GSTIN":r.gstin, "Supplier Name":r.name,
    "Invoice No":r.invoiceNo, "Invoice Date":r.invoiceDate,
    "IMS Taxable":r.ims.taxable, "IMS IGST":r.ims.igst, "IMS CGST":r.ims.cgst, "IMS SGST":r.ims.sgst,
    "IMS Total Tax":r.ims.igst+r.ims.cgst+r.ims.sgst,
    "PR Taxable":r.pr.taxable,  "PR IGST":r.pr.igst,  "PR CGST":r.pr.cgst,  "PR SGST":r.pr.sgst,
    "PR Total Tax":r.pr.igst+r.pr.cgst+r.pr.sgst,
    "Taxable Diff":r.diff.taxable, "Tax Diff":r.diff.igst+r.diff.cgst+r.diff.sgst,
    "Match Status":r.matchType, "Suggested Action":r.suggestedAction,
    "Final Action":action,
    "In IMS":r.inIMS?"Yes":"No", "In PR":r.inPR?"Yes":"No",
  };
}

function exportMultiSheet(results, getAction, stats, imsCount, prCount){
  const wb = XLSX.utils.book_new();

  /* Sheet 1 — Summary */
  const today = new Date().toLocaleDateString("en-IN");
  const summaryData = [
    ["GST IMS RECONCILIATION REPORT"],
    ["Generated on:", today],
    ["Tolerance:", `±₹${TOLERANCE}`],
    [],
    ["=== RECORD COUNT ==="],
    ["Total Records",          stats.total],
    ["IMS Records",            imsCount],
    ["Purchase Register Recs", prCount],
    [],
    ["=== MATCH STATUS ==="],
    ["Matched (amounts within tolerance)",  stats.matched],
    ["Mismatch (amount differs)",           stats.mismatch],
    ["Not in Purchase Register",            stats.notInPR],
    ["Not in IMS (supplier not uploaded)", stats.notInIMS],
    [],
    ["=== ACTIONS TAKEN ==="],
    ["Accept",    stats.accept],
    ["Pending",   stats.pending],
    ["Reject",    stats.reject],
    ["No Action", stats.noAction],
    ["Follow Up (not in IMS)", stats.notInIMS],
    [],
    ["=== ITC ANALYSIS (₹) ==="],
    ["Total ITC on IMS invoices",           stats.itcTotal],
    ["ITC on Accepted invoices",            stats.itcAccept],
    ["ITC on Pending invoices",             stats.itcPending],
    ["ITC on Rejected invoices",            stats.itcReject],
    ["ITC at Risk (not in IMS)",            stats.itcNotInIMS],
  ];
  const ws1 = XLSX.utils.aoa_to_sheet(summaryData);
  ws1["!cols"] = [{wch:35},{wch:20}];
  XLSX.utils.book_append_sheet(wb, ws1, "Summary");

  /* Sheets 2-7 — filtered action groups */
  const groups = [
    {label:"All Records",       rows:results},
    {label:"Accept",            rows:results.filter(r=>getAction(r)==="ACCEPT")},
    {label:"Pending",           rows:results.filter(r=>getAction(r)==="PENDING")},
    {label:"Reject",            rows:results.filter(r=>getAction(r)==="REJECT")},
    {label:"No Action",         rows:results.filter(r=>getAction(r)==="NO_ACTION")},
    {label:"Follow Up (Not IMS)",rows:results.filter(r=>r.matchType==="NOT_IN_IMS")},
  ];
  groups.forEach(({label,rows})=>{
    if(rows.length===0) return;
    const data = rows.map(r=>buildExcelRow(r,getAction(r)));
    const ws = XLSX.utils.json_to_sheet(data);
    ws["!cols"]=[{wch:18},{wch:28},{wch:18},{wch:14},{wch:14},{wch:12},{wch:12},{wch:12},{wch:14},{wch:14},{wch:12},{wch:12},{wch:12},{wch:14},{wch:14},{wch:14},{wch:16},{wch:18},{wch:14},{wch:8},{wch:8}];
    XLSX.utils.book_append_sheet(wb, ws, label.substring(0,31));
  });

  XLSX.writeFile(wb, `GST_IMS_Reconciliation_${today.replace(/\//g,"-")}.xlsx`);
}

/* ═══════════════════════════════════════════════════════════
   MAIN COMPONENT
═══════════════════════════════════════════════════════════ */
export default function App(){
  const [step,      setStep]      = useState("upload");
  const [view,      setView]      = useState("results");  // "results" | "dashboard"
  const [prFile,    setPRFile]    = useState(null);
  const [imsFile,   setIMSFile]   = useState(null);
  const [prRows,    setPRRows]    = useState([]);
  const [imsRows,   setIMSRows]   = useState([]);
  const [prH,       setPRH]       = useState([]);
  const [imsH,      setIMSH]      = useState([]);
  const [prMap,     setPRMap]     = useState({});
  const [imsMap,    setIMSMap]    = useState({});
  const [results,   setResults]   = useState([]);
  const [actions,   setActions]   = useState({});
  const [filter,    setFilter]    = useState("ALL");
  const [search,    setSearch]    = useState("");
  const [dragOver,  setDragOver]  = useState(null);
  const [sortCol,   setSortCol]   = useState("matchType");
  const [sortDir,   setSortDir]   = useState(1);

  useEffect(()=>{
    const lk=document.createElement("link");
    lk.href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500&display=swap";
    lk.rel="stylesheet"; document.head.appendChild(lk); document.body.style.margin="0";
  },[]);

  const parseFile=useCallback(file=>new Promise((res,rej)=>{
    const r=new FileReader();
    r.onload=e=>{try{const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array"});const ws=wb.Sheets[wb.SheetNames[0]];const data=XLSX.utils.sheet_to_json(ws,{defval:""});res({data,headers:Object.keys(data[0]||{})});}catch(err){rej(err);}};
    r.readAsArrayBuffer(file);
  }),[]);

  const loadPR=useCallback(async file=>{if(!file)return;const{data,headers}=await parseFile(file);setPRFile(file);setPRRows(data);setPRH(headers);setPRMap(autoMap(headers));},[parseFile]);
  const loadIMS=useCallback(async file=>{if(!file)return;const{data,headers}=await parseFile(file);setIMSFile(file);setIMSRows(data);setIMSH(headers);setIMSMap(autoMap(headers));},[parseFile]);

  const loadSample=()=>{
    setPRFile({name:"Sample_Purchase_Register.xlsx"});setIMSFile({name:"Sample_IMS_Data.xlsx"});
    setPRRows(SAMPLE.pr);setIMSRows(SAMPLE.ims);
    const ph=Object.keys(SAMPLE.pr[0]),ih=Object.keys(SAMPLE.ims[0]);
    setPRH(ph);setIMSH(ih);setPRMap(autoMap(ph));setIMSMap(autoMap(ih));
  };

  const doReconcile=()=>{
    setResults(runReconciliation(prRows,imsRows,prMap,imsMap));
    setActions({});setFilter("ALL");setSearch("");setStep("results");setView("results");
  };

  const getAction = r => actions[r.id] ?? r.suggestedAction;

  const stats=useMemo(()=>{
    const total=results.length;
    const matched=results.filter(r=>r.matchType==="MATCHED").length;
    const mismatch=results.filter(r=>r.matchType==="MISMATCH").length;
    const notInPR=results.filter(r=>r.matchType==="NOT_IN_PR").length;
    const notInIMS=results.filter(r=>r.matchType==="NOT_IN_IMS").length;
    const accept=results.filter(r=>getAction(r)==="ACCEPT").length;
    const pending=results.filter(r=>getAction(r)==="PENDING").length;
    const reject=results.filter(r=>getAction(r)==="REJECT").length;
    const noAction=results.filter(r=>getAction(r)==="NO_ACTION").length;
    const itcAccept=results.filter(r=>getAction(r)==="ACCEPT").reduce((s,r)=>s+r.ims.igst+r.ims.cgst+r.ims.sgst,0);
    const itcPending=results.filter(r=>getAction(r)==="PENDING").reduce((s,r)=>s+r.ims.igst+r.ims.cgst+r.ims.sgst,0);
    const itcReject=results.filter(r=>getAction(r)==="REJECT").reduce((s,r)=>s+r.ims.igst+r.ims.cgst+r.ims.sgst,0);
    const itcTotal=results.filter(r=>r.inIMS).reduce((s,r)=>s+r.ims.igst+r.ims.cgst+r.ims.sgst,0);
    const itcNotInIMS=results.filter(r=>r.matchType==="NOT_IN_IMS").reduce((s,r)=>s+r.pr.igst+r.pr.cgst+r.pr.sgst,0);
    const actioned=accept+pending+reject;
    const completionPct=pct(actioned,results.filter(r=>r.inIMS).length);
    return{total,matched,mismatch,notInPR,notInIMS,accept,pending,reject,noAction,itcAccept,itcPending,itcReject,itcTotal,itcNotInIMS,actioned,completionPct};
  },[results,actions]);

  /* supplier rollup for dashboard */
  const supplierData=useMemo(()=>{
    const map={};
    results.forEach(r=>{
      if(!map[r.gstin]) map[r.gstin]={gstin:r.gstin,name:r.name,invoices:0,imsITC:0,prITC:0,mismatch:0};
      map[r.gstin].invoices++;
      map[r.gstin].imsITC+=r.ims.igst+r.ims.cgst+r.ims.sgst;
      map[r.gstin].prITC+=r.pr.igst+r.pr.cgst+r.pr.sgst;
      if(r.matchType==="MISMATCH") map[r.gstin].mismatch++;
    });
    return Object.values(map).sort((a,b)=>b.imsITC-a.imsITC).slice(0,8);
  },[results]);

  const displayRows=useMemo(()=>{
    let rows=results.filter(r=>{
      const a=getAction(r);
      if(filter==="ACCEPT"&&a!=="ACCEPT") return false;
      if(filter==="PENDING"&&a!=="PENDING") return false;
      if(filter==="REJECT"&&a!=="REJECT") return false;
      if(filter==="NO_ACTION"&&a!=="NO_ACTION") return false;
      if(filter==="MISMATCH"&&r.matchType!=="MISMATCH") return false;
      if(filter==="NOT_IN_PR"&&r.matchType!=="NOT_IN_PR") return false;
      if(filter==="NOT_IN_IMS"&&r.matchType!=="NOT_IN_IMS") return false;
      if(search){const s=search.toLowerCase();return r.gstin.toLowerCase().includes(s)||r.name.toLowerCase().includes(s)||r.invoiceNo.toString().toLowerCase().includes(s);}
      return true;
    });
    return [...rows].sort((a,b)=>{
      let va=a[sortCol]??"",vb=b[sortCol]??"";
      if(typeof va==="string") return va.localeCompare(vb)*sortDir;
      return (va-vb)*sortDir;
    });
  },[results,filter,search,sortCol,sortDir,actions]);

  const toggleSort=col=>{if(sortCol===col)setSortDir(d=>-d);else{setSortCol(col);setSortDir(1);}};

  /* ── style helpers ── */
  const card={background:T.surface,border:`1px solid ${T.border}`,borderRadius:12,padding:"16px 20px"};
  const mkBtn=(v,active)=>({padding:v==="tab"?"6px 14px":"8px 18px",borderRadius:v==="tab"?7:8,fontSize:v==="tab"?12:13,fontWeight:500,cursor:"pointer",border:"none",fontFamily:T.sans,background:active?T.amber:v==="primary"?T.amber:v==="ghost"?"transparent":T.surface,color:active?"#000":v==="primary"?"#000":T.muted,transition:"all 0.15s",...(v==="ghost"&&{border:`1px solid ${T.border}`})});
  const Th=({col,children})=>(
    <th onClick={()=>toggleSort(col)} style={{padding:"10px 10px",textAlign:"left",fontSize:11,fontWeight:500,color:T.muted,borderBottom:`1px solid ${T.border}`,cursor:"pointer",whiteSpace:"nowrap",userSelect:"none",background:T.surfaceAlt,letterSpacing:"0.3px"}}>
      {children}{sortCol===col?(sortDir===1?" ↑":" ↓"):""}
    </th>);
  const Td=({mono,children,style})=>(<td style={{padding:"9px 10px",borderBottom:`1px solid ${T.border}20`,fontSize:12,fontFamily:mono?T.mono:T.sans,verticalAlign:"middle",...style}}>{children}</td>);

  /* ══════════════════ DASHBOARD VIEW ══════════════════════ */
  const DashboardView=()=>{
    const matchPie=[
      {name:"Matched",    value:stats.matched,  color:T.green},
      {name:"Mismatch",   value:stats.mismatch, color:T.red},
      {name:"Not in PR",  value:stats.notInPR,  color:T.yellow},
      {name:"Not in IMS", value:stats.notInIMS, color:T.purple},
    ].filter(x=>x.value>0);

    const actionPie=[
      {name:"Accept",    value:stats.accept,    color:T.green},
      {name:"Pending",   value:stats.pending,   color:T.amber},
      {name:"Reject",    value:stats.reject,    color:T.red},
      {name:"No Action", value:stats.noAction,  color:T.muted},
      {name:"Follow Up", value:stats.notInIMS,  color:T.purple},
    ].filter(x=>x.value>0);

    const itcBar=[
      {name:"Accept",   ITC:Math.round(stats.itcAccept),   fill:T.green},
      {name:"Pending",  ITC:Math.round(stats.itcPending),  fill:T.amber},
      {name:"Reject",   ITC:Math.round(stats.itcReject),   fill:T.red},
      {name:"Not IMS",  ITC:Math.round(stats.itcNotInIMS), fill:T.purple},
    ];

    const supplierBar=supplierData.slice(0,6).map(s=>({
      name:s.name.length>16?s.name.slice(0,14)+"…":s.name,
      "IMS ITC":Math.round(s.imsITC), "PR ITC":Math.round(s.prITC),
    }));

    const kpis=[
      {label:"Total IMS Invoices",   val:imsRows.length,         color:T.blue,   sub:"on GST Portal"},
      {label:"Total ITC Available",  val:fmtL(stats.itcTotal),   color:T.cyan,   sub:"from IMS invoices"},
      {label:"ITC on Accept",        val:fmtL(stats.itcAccept),  color:T.green,  sub:"eligible to claim"},
      {label:"ITC at Risk",          val:fmtL(stats.itcPending+stats.itcReject), color:T.amber, sub:"pending / rejected"},
      {label:"ITC Not Uploaded",     val:fmtL(stats.itcNotInIMS),color:T.purple, sub:"supplier follow-up"},
      {label:"Action Completion",    val:stats.completionPct+"%", color:T.yellow, sub:`${stats.actioned} of ${results.filter(r=>r.inIMS).length} actioned`},
    ];

    const renderCustomLabel=({cx,cy,midAngle,innerRadius,outerRadius,percent,name})=>{
      if(percent<0.08) return null;
      const RADIAN=Math.PI/180;
      const r=innerRadius+(outerRadius-innerRadius)*0.55;
      const x=cx+r*Math.cos(-midAngle*RADIAN);
      const y=cy+r*Math.sin(-midAngle*RADIAN);
      return <text x={x} y={y} fill="#fff" textAnchor="middle" dominantBaseline="central" fontSize={11} fontWeight={500}>{Math.round(percent*100)}%</text>;
    };

    return(
      <div>
        {/* KPI row */}
        <div style={{display:"grid",gridTemplateColumns:"repeat(6,1fr)",gap:12,marginBottom:24}}>
          {kpis.map(k=>(
            <div key={k.label} style={{...card,borderTop:`2px solid ${k.color}`,padding:"14px 16px"}}>
              <div style={{fontSize:20,fontWeight:600,color:k.color,fontFamily:T.mono,marginBottom:2}}>{k.val}</div>
              <div style={{fontSize:12,fontWeight:500,color:T.text,marginBottom:2}}>{k.label}</div>
              <div style={{fontSize:11,color:T.muted}}>{k.sub}</div>
            </div>
          ))}
        </div>

        {/* Progress bar */}
        <div style={{...card,marginBottom:20,padding:"14px 20px"}}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:8,fontSize:13}}>
            <span style={{fontWeight:500}}>Action Completion Progress</span>
            <span style={{color:T.muted}}>{stats.actioned} actioned out of {results.filter(r=>r.inIMS).length} IMS invoices</span>
          </div>
          <div style={{height:10,background:T.border,borderRadius:5,overflow:"hidden",display:"flex"}}>
            {[
              {w:pct(stats.accept, results.filter(r=>r.inIMS).length),  color:T.green},
              {w:pct(stats.pending,results.filter(r=>r.inIMS).length),  color:T.amber},
              {w:pct(stats.reject, results.filter(r=>r.inIMS).length),  color:T.red},
              {w:pct(stats.noAction,results.filter(r=>r.inIMS).length), color:T.muted},
            ].map((seg,i)=>seg.w>0&&<div key={i} style={{width:`${seg.w}%`,background:seg.color,transition:"width 0.5s"}}/>)}
          </div>
          <div style={{display:"flex",gap:20,marginTop:8,fontSize:11,color:T.muted}}>
            {[{l:"Accept",c:T.green,v:stats.accept},{l:"Pending",c:T.amber,v:stats.pending},{l:"Reject",c:T.red,v:stats.reject},{l:"No Action",c:T.muted,v:stats.noAction}].map(x=>(
              <span key={x.l} style={{display:"flex",alignItems:"center",gap:4}}>
                <span style={{width:8,height:8,borderRadius:"50%",background:x.c,display:"inline-block"}}/>
                {x.l}: <strong style={{color:T.text}}>{x.v}</strong>
              </span>
            ))}
          </div>
        </div>

        {/* Charts row 1 */}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:16}}>
          {/* Match Status donut */}
          <div style={card}>
            <div style={{fontWeight:500,marginBottom:16,fontSize:14}}>Match Status Breakdown</div>
            <ResponsiveContainer width="100%" height={220}>
              <PieChart>
                <Pie data={matchPie} cx="50%" cy="50%" innerRadius={55} outerRadius={90} dataKey="value" labelLine={false} label={renderCustomLabel}>
                  {matchPie.map((e,i)=><Cell key={i} fill={e.color} stroke="none"/>)}
                </Pie>
                <Tooltip content={<ChartTip/>}/>
                <Legend iconType="circle" iconSize={8} formatter={(v,e)=><span style={{color:T.text,fontSize:12}}>{v} ({e.payload.value})</span>}/>
              </PieChart>
            </ResponsiveContainer>
          </div>

          {/* Action taken donut */}
          <div style={card}>
            <div style={{fontWeight:500,marginBottom:16,fontSize:14}}>Actions Taken</div>
            <ResponsiveContainer width="100%" height={220}>
              <PieChart>
                <Pie data={actionPie} cx="50%" cy="50%" innerRadius={55} outerRadius={90} dataKey="value" labelLine={false} label={renderCustomLabel}>
                  {actionPie.map((e,i)=><Cell key={i} fill={e.color} stroke="none"/>)}
                </Pie>
                <Tooltip content={<ChartTip/>}/>
                <Legend iconType="circle" iconSize={8} formatter={(v,e)=><span style={{color:T.text,fontSize:12}}>{v} ({e.payload.value})</span>}/>
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>

        {/* Charts row 2 */}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:16,marginBottom:16}}>
          {/* ITC by action */}
          <div style={card}>
            <div style={{fontWeight:500,marginBottom:16,fontSize:14}}>ITC Analysis by Action (₹)</div>
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={itcBar} margin={{left:10}}>
                <CartesianGrid strokeDasharray="3 3" stroke={T.border} vertical={false}/>
                <XAxis dataKey="name" tick={{fill:T.muted,fontSize:11}} axisLine={false} tickLine={false}/>
                <YAxis tick={{fill:T.muted,fontSize:10}} axisLine={false} tickLine={false} tickFormatter={v=>fmtL(v)}/>
                <Tooltip content={<ChartTip/>} formatter={v=>[fmt(v),"ITC"]}/>
                <Bar dataKey="ITC" radius={[4,4,0,0]}>
                  {itcBar.map((e,i)=><Cell key={i} fill={e.fill}/>)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>

          {/* Supplier-wise ITC */}
          <div style={card}>
            <div style={{fontWeight:500,marginBottom:16,fontSize:14}}>Top Suppliers — ITC Comparison</div>
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={supplierBar} margin={{left:10}}>
                <CartesianGrid strokeDasharray="3 3" stroke={T.border} vertical={false}/>
                <XAxis dataKey="name" tick={{fill:T.muted,fontSize:10}} axisLine={false} tickLine={false}/>
                <YAxis tick={{fill:T.muted,fontSize:10}} axisLine={false} tickLine={false} tickFormatter={v=>fmtL(v)}/>
                <Tooltip content={<ChartTip/>} formatter={v=>[fmt(v)]}/>
                <Legend iconType="square" iconSize={8} formatter={v=><span style={{color:T.text,fontSize:11}}>{v}</span>}/>
                <Bar dataKey="IMS ITC" fill={T.blue} radius={[3,3,0,0]}/>
                <Bar dataKey="PR ITC"  fill={T.amber} radius={[3,3,0,0]}/>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        {/* Supplier detail table */}
        <div style={card}>
          <div style={{fontWeight:500,marginBottom:14,fontSize:14}}>Supplier-wise Reconciliation Summary</div>
          <div style={{overflowX:"auto"}}>
            <table style={{width:"100%",borderCollapse:"collapse",fontSize:12}}>
              <thead>
                <tr>
                  {["Supplier GSTIN","Supplier Name","Invoices","IMS ITC","PR ITC","Difference","Mismatch"].map(h=>(
                    <th key={h} style={{padding:"8px 10px",textAlign:"left",fontSize:11,fontWeight:500,color:T.muted,borderBottom:`1px solid ${T.border}`,background:T.surfaceAlt,whiteSpace:"nowrap"}}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {supplierData.map((s,i)=>{
                  const diff=s.imsITC-s.prITC;
                  return(
                    <tr key={s.gstin} style={{background:i%2===0?T.surface:T.surfaceAlt}}>
                      <td style={{padding:"8px 10px",fontFamily:T.mono,fontSize:11,color:T.amber}}>{s.gstin}</td>
                      <td style={{padding:"8px 10px",maxWidth:160,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{s.name}</td>
                      <td style={{padding:"8px 10px",textAlign:"center",color:T.blue}}>{s.invoices}</td>
                      <td style={{padding:"8px 10px",fontFamily:T.mono}}>{fmt(s.imsITC)}</td>
                      <td style={{padding:"8px 10px",fontFamily:T.mono}}>{fmt(s.prITC)}</td>
                      <td style={{padding:"8px 10px",fontFamily:T.mono}}><Diff val={diff}/></td>
                      <td style={{padding:"8px 10px",textAlign:"center"}}>{s.mismatch>0?<span style={{color:T.red,fontWeight:600}}>{s.mismatch}</span>:<span style={{color:T.green}}>✓</span>}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    );
  };

  /* ══════════════════ RENDER ══════════════════════════════ */
  return(
    <div style={{background:T.bg,minHeight:"100vh",fontFamily:T.sans,color:T.text,fontSize:14}}>

      {/* ── Header ── */}
      <div style={{background:T.surface,borderBottom:`1px solid ${T.border}`,padding:"14px 28px",display:"flex",alignItems:"center",justifyContent:"space-between",position:"sticky",top:0,zIndex:100}}>
        <div style={{display:"flex",alignItems:"center",gap:14}}>
          <div style={{fontWeight:600,fontSize:18,letterSpacing:"-0.5px"}}>GST<span style={{color:T.amber}}>IMS</span> Reconciliation</div>
          <span style={{background:T.amberBg,color:T.amber,fontSize:10,fontWeight:600,padding:"2px 8px",borderRadius:4,letterSpacing:"0.5px"}}>FY 2025–26</span>
        </div>
        <div style={{display:"flex",gap:8,alignItems:"center"}}>
          {["upload","mapping","results"].map((s,i)=>(
            <div key={s} style={{display:"flex",alignItems:"center",gap:8}}>
              {i>0&&<div style={{width:24,height:1,background:T.dim}}/>}
              <div style={{width:7,height:7,borderRadius:"50%",background:step===s?T.amber:(step==="results"&&s!=="results"||(step==="mapping"&&s==="upload"))?T.green:T.dim}}/>
              <div style={{fontSize:12,color:step===s?T.amber:T.muted}}>{["1. Upload","2. Map","3. Results"][i]}</div>
            </div>
          ))}
        </div>
      </div>

      <div style={{padding:"28px",maxWidth:1600,margin:"0 auto"}}>

        {/* ══ UPLOAD ══ */}
        {step==="upload"&&(
          <div>
            <div style={{marginBottom:28}}>
              <h2 style={{fontSize:20,fontWeight:600,marginBottom:6}}>Upload Files</h2>
              <p style={{color:T.muted,margin:0,fontSize:13}}>Upload your Purchase Register and IMS data downloaded from GST Portal (.xlsx / .xls / .csv)</p>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:20,marginBottom:24}}>
              <DropZone label="Purchase Register" icon="📋" file={prFile} count={prRows.length} onFile={loadPR} dragKey="pr" dragOver={dragOver} setDragOver={setDragOver}/>
              <DropZone label="IMS Data (GST Portal)" icon="🏛️" file={imsFile} count={imsRows.length} onFile={loadIMS} dragKey="ims" dragOver={dragOver} setDragOver={setDragOver}/>
            </div>
            <div style={{display:"flex",gap:12,alignItems:"center",marginBottom:28}}>
              <button style={mkBtn("ghost")} onClick={loadSample}>🎯 Load Sample Data</button>
              {prFile&&imsFile&&<button style={mkBtn("primary")} onClick={()=>setStep("mapping")}>Continue → Map Columns</button>}
              <span style={{color:T.muted,fontSize:12,marginLeft:"auto"}}>Match tolerance: ±₹{TOLERANCE}</span>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr 1fr 1fr",gap:12}}>
              {[
                {icon:"✅",color:T.green,title:"Accept",body:"Invoice in IMS & PR, amounts match within ±₹10. Safe to claim ITC."},
                {icon:"⏳",color:T.amber,title:"Pending",body:"Amount mismatch or not in PR. Clarify with supplier before accepting."},
                {icon:"✕", color:T.red,  title:"Reject", body:"Invoice found but you do not want to claim. Supplier will be notified."},
                {icon:"📤",color:T.purple,title:"Not in IMS",body:"In PR but supplier hasn't uploaded. Follow up needed."},
              ].map(x=>(
                <div key={x.title} style={{...card,borderLeft:`3px solid ${x.color}`,borderRadius:0,borderTopRightRadius:10,borderBottomRightRadius:10}}>
                  <div style={{fontSize:20,marginBottom:8}}>{x.icon}</div>
                  <div style={{fontWeight:600,fontSize:13,color:x.color,marginBottom:4}}>{x.title}</div>
                  <div style={{color:T.muted,fontSize:12,lineHeight:1.6}}>{x.body}</div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* ══ MAPPING ══ */}
        {step==="mapping"&&(
          <div>
            <div style={{marginBottom:28}}>
              <h2 style={{fontSize:20,fontWeight:600,marginBottom:6}}>Map Columns</h2>
              <p style={{color:T.muted,margin:0,fontSize:13}}>Auto-detected mappings shown. Adjust any that don't look right.</p>
            </div>
            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:20,marginBottom:24}}>
              <div style={card}>
                <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:16,paddingBottom:12,borderBottom:`1px solid ${T.border}`}}>
                  <span style={{background:T.blueBg,color:T.blue,fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:4}}>PR</span>
                  <span style={{fontWeight:600}}>Purchase Register</span>
                  <span style={{color:T.muted,fontSize:12}}>{prRows.length} rows</span>
                </div>
                {[["gstin","Supplier GSTIN *"],["name","Supplier Name"],["invoiceNo","Invoice Number *"],["invoiceDate","Invoice Date"],["taxableValue","Taxable Value *"],["igst","IGST Amount"],["cgst","CGST Amount"],["sgst","SGST / UTGST Amount"]]
                  .map(([k,l])=><FieldMap key={k} label={l} value={prMap[k]||""} options={prH} onChange={v=>setPRMap(p=>({...p,[k]:v}))}/>)}
              </div>
              <div style={card}>
                <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:16,paddingBottom:12,borderBottom:`1px solid ${T.border}`}}>
                  <span style={{background:T.amberBg,color:T.amber,fontSize:11,fontWeight:600,padding:"2px 8px",borderRadius:4}}>IMS</span>
                  <span style={{fontWeight:600}}>IMS Data — GST Portal</span>
                  <span style={{color:T.muted,fontSize:12}}>{imsRows.length} rows</span>
                </div>
                {[["gstin","GSTIN of Supplier *"],["name","Trade / Legal Name"],["invoiceNo","Invoice Number *"],["invoiceDate","Invoice Date"],["taxableValue","Taxable Value *"],["igst","Integrated Tax (IGST)"],["cgst","Central Tax (CGST)"],["sgst","State / UT Tax (SGST)"],["cess","Cess"]]
                  .map(([k,l])=><FieldMap key={k} label={l} value={imsMap[k]||""} options={imsH} onChange={v=>setIMSMap(p=>({...p,[k]:v}))}/>)}
              </div>
            </div>
            <div style={{display:"flex",gap:12}}>
              <button style={mkBtn("ghost")} onClick={()=>setStep("upload")}>← Back</button>
              <button style={{...mkBtn("primary"),opacity:(prMap.gstin&&prMap.invoiceNo&&imsMap.gstin&&imsMap.invoiceNo)?1:0.4}}
                disabled={!prMap.gstin||!prMap.invoiceNo||!imsMap.gstin||!imsMap.invoiceNo} onClick={doReconcile}>
                🔄 Run Reconciliation
              </button>
            </div>
          </div>
        )}

        {/* ══ RESULTS + DASHBOARD ══ */}
        {step==="results"&&(
          <div>
            {/* Top bar */}
            <div style={{display:"flex",justifyContent:"space-between",alignItems:"center",marginBottom:20}}>
              <div style={{display:"flex",gap:4,background:T.surface,border:`1px solid ${T.border}`,borderRadius:8,padding:4}}>
                {[["results","📋 Register View"],["dashboard","📊 Dashboard"]].map(([v,l])=>(
                  <button key={v} style={{...mkBtn("tab",view===v),padding:"8px 20px",fontSize:13}} onClick={()=>setView(v)}>{l}</button>
                ))}
              </div>
              <div style={{display:"flex",gap:10}}>
                <button style={mkBtn("ghost")} onClick={()=>setStep("upload")}>← New</button>
                <button style={mkBtn("ghost")} onClick={()=>setActions({})}>Reset Actions</button>
                <button style={{...mkBtn("primary"),background:T.green,color:"#000"}}
                  onClick={()=>exportMultiSheet(results,getAction,stats,imsRows.length,prRows.length)}>
                  ⬇ Export All Sheets
                </button>
              </div>
            </div>

            {/* Subheader */}
            <div style={{color:T.muted,fontSize:13,marginBottom:20}}>
              {results.length} total records &nbsp;·&nbsp; IMS: {imsRows.length} &nbsp;·&nbsp; PR: {prRows.length} &nbsp;·&nbsp; Tolerance ±₹{TOLERANCE}
              &nbsp;·&nbsp; <span style={{color:T.yellow}}>Action completion: {stats.completionPct}%</span>
            </div>

            {/* ── Dashboard ── */}
            {view==="dashboard"&&<DashboardView/>}

            {/* ── Register View ── */}
            {view==="results"&&(
              <div>
                {/* Stat cards */}
                <div style={{display:"grid",gridTemplateColumns:"repeat(9,1fr)",gap:10,marginBottom:20}}>
                  {[
                    {label:"Total",      val:stats.total,          color:T.text},
                    {label:"Matched",    val:stats.matched,        color:T.green},
                    {label:"Mismatch",   val:stats.mismatch,       color:T.red},
                    {label:"Not in PR",  val:stats.notInPR,        color:T.yellow},
                    {label:"Not in IMS", val:stats.notInIMS,       color:T.purple},
                    {label:"Accept",     val:stats.accept,         color:T.green},
                    {label:"Pending",    val:stats.pending,        color:T.amber},
                    {label:"Reject",     val:stats.reject,         color:T.red},
                    {label:"ITC Accept", val:fmtL(stats.itcAccept),color:T.cyan},
                  ].map(s=>(
                    <div key={s.label} style={{background:T.surface,border:`1px solid ${T.border}`,borderRadius:10,padding:"12px 14px",borderTop:`2px solid ${s.color}`}}>
                      <div style={{fontSize:18,fontWeight:600,color:s.color,fontFamily:T.mono}}>{s.val}</div>
                      <div style={{fontSize:11,color:T.muted,marginTop:3}}>{s.label}</div>
                    </div>
                  ))}
                </div>

                {/* Filters */}
                <div style={{display:"flex",gap:12,marginBottom:14,alignItems:"center",flexWrap:"wrap"}}>
                  <div style={{display:"flex",gap:4,background:T.surface,border:`1px solid ${T.border}`,borderRadius:8,padding:4,flexWrap:"wrap"}}>
                    {[["ALL",`All (${results.length})`],["ACCEPT",`✓ Accept (${stats.accept})`],["PENDING",`⏳ Pending (${stats.pending})`],["REJECT",`✕ Reject (${stats.reject})`],["NO_ACTION",`— No Action (${stats.noAction})`],["MISMATCH",`Mismatch (${stats.mismatch})`],["NOT_IN_PR",`Not in PR (${stats.notInPR})`],["NOT_IN_IMS",`Not in IMS (${stats.notInIMS})`]]
                      .map(([k,l])=><button key={k} style={mkBtn("tab",filter===k)} onClick={()=>setFilter(k)}>{l}</button>)}
                  </div>
                  <input placeholder="Search GSTIN / name / invoice..." value={search} onChange={e=>setSearch(e.target.value)}
                    style={{background:T.surface,border:`1px solid ${T.dim}`,borderRadius:7,padding:"7px 12px",color:T.text,fontSize:13,outline:"none",width:260,fontFamily:T.sans}}/>
                </div>

                {/* Table */}
                <div style={{background:T.surface,border:`1px solid ${T.border}`,borderRadius:12,overflow:"hidden"}}>
                  <div style={{overflowX:"auto"}}>
                    <table style={{width:"100%",borderCollapse:"collapse",tableLayout:"auto"}}>
                      <thead>
                        <tr>
                          <Th col="gstin">Supplier GSTIN</Th>
                          <Th col="name">Name</Th>
                          <Th col="invoiceNo">Invoice No</Th>
                          <Th col="invoiceDate">Date</Th>
                          <Th col="ims.taxable">IMS Taxable</Th>
                          <Th col="pr.taxable">PR Taxable</Th>
                          <Th col="diff.taxable">Taxable Δ</Th>
                          <Th col="imsTotal">IMS Tax</Th>
                          <Th col="prTotal">PR Tax</Th>
                          <Th col="taxDiff">Tax Δ</Th>
                          <Th col="matchType">Status</Th>
                          <th style={{padding:"10px 10px",textAlign:"left",fontSize:11,fontWeight:500,color:T.muted,borderBottom:`1px solid ${T.border}`,background:T.surfaceAlt,minWidth:260}}>Action</th>
                        </tr>
                      </thead>
                      <tbody>
                        {displayRows.length===0&&<tr><td colSpan={12} style={{textAlign:"center",padding:"40px",color:T.muted}}>No records found</td></tr>}
                        {displayRows.map((r,idx)=>{
                          const action=getAction(r);
                          const st=STATUS[r.matchType];
                          const imsTotal=r.ims.igst+r.ims.cgst+r.ims.sgst;
                          const prTotal=r.pr.igst+r.pr.cgst+r.pr.sgst;
                          return(
                            <tr key={r.id} style={{background:idx%2===0?T.surface:T.surfaceAlt}}>
                              <Td mono style={{color:T.amber,fontSize:11}}>{r.gstin||"—"}</Td>
                              <Td style={{maxWidth:130,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{r.name||"—"}</Td>
                              <Td mono style={{color:T.blue}}>{r.invoiceNo||"—"}</Td>
                              <Td style={{color:T.muted,fontSize:11}}>{r.invoiceDate?.slice(0,10)||"—"}</Td>
                              <Td mono>{r.inIMS?fmt(r.ims.taxable):<span style={{color:T.dim}}>—</span>}</Td>
                              <Td mono>{r.inPR?fmt(r.pr.taxable):<span style={{color:T.dim}}>—</span>}</Td>
                              <Td><Diff val={r.diff.taxable}/></Td>
                              <Td mono>{r.inIMS?fmt(imsTotal):<span style={{color:T.dim}}>—</span>}</Td>
                              <Td mono>{r.inPR?fmt(prTotal):<span style={{color:T.dim}}>—</span>}</Td>
                              <Td><Diff val={r.diff.igst+r.diff.cgst+r.diff.sgst}/></Td>
                              <Td><Badge cfg={st}/></Td>
                              <Td>
                                {r.inIMS?(
                                  <div style={{display:"flex",gap:4,flexWrap:"wrap"}}>
                                    {[
                                      {key:"ACCEPT",    label:"✓ Accept",    act:T.green, atxt:"#000", idle:T.greenBg,  itxt:T.green},
                                      {key:"PENDING",   label:"⏳ Pending",  act:T.amber, atxt:"#000", idle:T.amberBg,  itxt:T.amber},
                                      {key:"REJECT",    label:"✕ Reject",    act:T.red,   atxt:"#fff", idle:T.redBg,    itxt:T.red},
                                      {key:"NO_ACTION", label:"— No Action", act:T.muted, atxt:"#fff", idle:T.dim,      itxt:T.muted},
                                    ].map(a=>(
                                      <button key={a.key}
                                        style={{padding:"3px 9px",borderRadius:5,fontSize:11,fontWeight:500,cursor:"pointer",border:"none",fontFamily:T.sans,background:action===a.key?a.act:a.idle,color:action===a.key?a.atxt:a.itxt}}
                                        onClick={()=>setActions(p=>({...p,[r.id]:a.key}))}>
                                        {a.label}
                                      </button>
                                    ))}
                                  </div>
                                ):<Badge cfg={ACTION.FOLLOW_UP}/>}
                              </Td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  {/* Footer */}
                  <div style={{padding:"12px 16px",background:T.surfaceAlt,borderTop:`1px solid ${T.border}`,display:"flex",gap:20,alignItems:"center",fontSize:12,flexWrap:"wrap"}}>
                    <span style={{color:T.muted}}>Showing {displayRows.length} of {results.length}</span>
                    <span style={{color:T.green}}>✓ {displayRows.filter(r=>getAction(r)==="ACCEPT").length} Accept</span>
                    <span style={{color:T.amber}}>⏳ {displayRows.filter(r=>getAction(r)==="PENDING").length} Pending</span>
                    <span style={{color:T.red}}>✕ {displayRows.filter(r=>getAction(r)==="REJECT").length} Reject</span>
                    <span style={{color:T.muted}}>— {displayRows.filter(r=>getAction(r)==="NO_ACTION").length} No Action</span>
                    <span style={{color:T.muted,marginLeft:"auto"}}>
                      ITC on Accept (filtered): {fmt(displayRows.filter(r=>getAction(r)==="ACCEPT").reduce((s,r)=>s+r.ims.igst+r.ims.cgst+r.ims.sgst,0))}
                    </span>
                  </div>
                </div>

                {/* Disclaimer */}
                <div style={{marginTop:16,padding:"10px 16px",background:T.amberBg,border:`1px solid ${T.amber}30`,borderRadius:8,fontSize:12,color:T.muted}}>
                  ⚠️ <strong style={{color:T.amber}}>Note:</strong> This tool assists in IMS reconciliation. Always verify actions with your CA / GST consultant before submission on the GST Portal.
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
