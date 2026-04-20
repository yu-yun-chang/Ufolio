import { useState, useEffect, useMemo, useRef } from "react";
import * as XLSX from "xlsx";

// ── Feature detection ─────────────────────────────────────────────────────────
const HAS_FSA = typeof window !== "undefined" && "showSaveFilePicker" in window;

// ── IndexedDB (persist FileSystemFileHandle) ──────────────────────────────────
const IDB_NAME = "ufolio_db", IDB_STORE = "handles", IDB_KEY = "excel_handle";
function openDB() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(IDB_NAME, 1);
    r.onupgradeneeded = e => e.target.result.createObjectStore(IDB_STORE);
    r.onsuccess = e => res(e.target.result);
    r.onerror   = e => rej(e.target.error);
  });
}
async function idbGet(k) { const db = await openDB(); return new Promise((res,rej)=>{ const r=db.transaction(IDB_STORE,"readonly").objectStore(IDB_STORE).get(k); r.onsuccess=e=>res(e.target.result); r.onerror=e=>rej(e.target.error); }); }
async function idbSet(k,v){ const db = await openDB(); return new Promise((res,rej)=>{ const r=db.transaction(IDB_STORE,"readwrite").objectStore(IDB_STORE).put(v,k); r.onsuccess=()=>res(); r.onerror=e=>rej(e.target.error); }); }

// ── Excel helpers ─────────────────────────────────────────────────────────────
const SHEET  = "交易記錄";
const COL_ZH = ["日期","股票代號","買/賣","成交單價","股數","手續費","備註","市場","id"];

function txToRow(t) {
  return [t.date, t.symbol, t.type==="buy"?"買入":"賣出",
    +t.price, +t.quantity, +(t.fee||0), t.note||"", t.market||"tw", t.id];
}
function buildWorkbook(transactions) {
  const rows = [COL_ZH, ...transactions.slice().sort((a,b)=>new Date(b.date)-new Date(a.date)).map(txToRow)];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!cols"] = [{wch:12},{wch:10},{wch:6},{wch:10},{wch:8},{wch:8},{wch:18},{wch:6},{wch:18}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, SHEET);
  return wb;
}
function parseWorkbook(wb) {
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, {header:1, defval:""});
  if (rows.length < 2) return [];
  const h = rows[0].map(c=>String(c).trim());
  const col = f => h.findIndex(c=>c===f);
  const ci = { date:col("日期"), symbol:col("股票代號"), type:col("買/賣"),
    price:col("成交單價"), quantity:col("股數"), fee:col("手續費"),
    note:col("備註"), market:col("市場"), id:col("id") };
  return rows.slice(1).filter(r=>r[ci.date]&&r[ci.symbol]).map((r,i)=>{
    const t = String(r[ci.type]||"").trim();
    const mkt = ci.market>=0 ? String(r[ci.market]||"tw").trim() : "tw";
    return {
      id:       ci.id>=0&&r[ci.id] ? String(r[ci.id]) : `imp_${Date.now()}_${i}`,
      date:     String(r[ci.date]).trim(),
      symbol:   String(r[ci.symbol]).toUpperCase().trim(),
      type:     t==="買入"||t==="buy" ? "buy" : "sell",
      price:    +r[ci.price]||0, quantity:+r[ci.quantity]||0,
      fee:      ci.fee>=0 ? +r[ci.fee]||0 : 0,
      note:     ci.note>=0 ? String(r[ci.note]||"") : "",
      market:   mkt==="us" ? "us" : "tw",
    };
  });
}
async function writeHandle(handle, transactions) {
  const wb  = buildWorkbook(transactions);
  const buf = XLSX.write(wb, {type:"array", bookType:"xlsx"});
  const w   = await handle.createWritable();
  await w.write(new Blob([buf], {type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
  await w.close();
}
async function readHandle(handle) {
  const file = await handle.getFile();
  const buf  = await file.arrayBuffer();
  return parseWorkbook(XLSX.read(buf, {type:"array"}));
}
const LS_KEY = "ufolio_tx_v3";
function lsRead()     { try { return JSON.parse(localStorage.getItem(LS_KEY)||"[]"); } catch { return []; } }
function lsWrite(txs) { localStorage.setItem(LS_KEY, JSON.stringify(txs)); }

// ── Portfolio engine ───────────────────────────────────────────────────────────
function computePortfolio(transactions, prices={}) {
  const map = {};
  for (const tx of [...transactions].sort((a,b)=>new Date(a.date)-new Date(b.date))) {
    const sym = tx.symbol.toUpperCase();
    if (!map[sym]) map[sym]={symbol:sym,totalShares:0,totalCostBasis:0,avgCost:0,totalInvested:0,totalProceeds:0,realizedPnL:0,transactions:[]};
    const s=map[sym]; s.transactions.push(tx);
    const qty=+tx.quantity, price=+tx.price, fee=+(tx.fee||0);
    if (tx.type==="buy") {
      const c=qty*price+fee; s.totalCostBasis+=c; s.totalShares+=qty;
      s.avgCost=s.totalShares>0?s.totalCostBasis/s.totalShares:0; s.totalInvested+=c;
    } else {
      const sc=qty*s.avgCost, proc=qty*price-fee;
      s.realizedPnL+=proc-sc; s.totalProceeds+=proc; s.totalCostBasis-=sc; s.totalShares-=qty;
      if(s.totalShares<0.0001){s.totalShares=0;s.totalCostBasis=0;}
      s.avgCost=s.totalShares>0?s.totalCostBasis/s.totalShares:0;
    }
  }
  for (const sym in map) {
    const s=map[sym];
    s.currentPrice=prices[sym]||0; s.marketValue=s.totalShares*s.currentPrice;
    s.unrealizedPnL=s.currentPrice&&s.totalShares>0?s.marketValue-s.totalCostBasis:null;
    s.costRecoveryRate=s.totalInvested>0?(s.totalProceeds/s.totalInvested)*100:0;
    s.remainingCostToRecover=Math.max(0,s.totalInvested-s.totalProceeds);
    s.isFullyRecovered=s.totalProceeds>=s.totalInvested&&s.totalInvested>0;
    s.totalAssetsValue=s.totalProceeds+(s.currentPrice?s.marketValue:0);
    s.totalRecoveryRate=s.totalInvested>0?(s.totalAssetsValue/s.totalInvested)*100:0;
  }
  return map;
}
function buildRunning(txList) {
  let shares=0,cost=0,invested=0,proceeds=0;
  return [...txList].sort((a,b)=>new Date(a.date)-new Date(b.date)).map(tx=>{
    const qty=+tx.quantity,price=+tx.price,fee=+(tx.fee||0);
    if(tx.type==="buy"){const c=qty*price+fee;cost+=c;shares+=qty;invested+=c;return{...tx,runShares:shares,runAvg:shares>0?cost/shares:0,runInvested:invested,runProceeds:proceeds,pnl:null};}
    const avg=shares>0?cost/shares:0,sc=qty*avg,proc=qty*price-fee,pnl=proc-sc;
    cost-=sc;shares-=qty;proceeds+=proc;if(shares<0.0001){shares=0;cost=0;}
    return{...tx,runShares:shares,runAvg:shares>0?cost/shares:0,runInvested:invested,runProceeds:proceeds,pnl};
  });
}
const N=(n,d=2)=>n==null||isNaN(n)?"—":n.toLocaleString("en-US",{minimumFractionDigits:d,maximumFractionDigits:d});
const todate=()=>new Date().toISOString().slice(0,10);

// ── AddModal ──────────────────────────────────────────────────────────────────
function AddModal({ onAdd, onClose, defaultMarket }) {
  const [form, setForm] = useState({date:todate(),symbol:"",type:"buy",price:"",quantity:"",fee:"",note:"",market:defaultMarket||"tw"});
  const set = (k,v) => setForm(f=>({...f,[k]:k==="symbol"?v.toUpperCase():v}));
  function submit(){
    if(!form.symbol||!form.price||!form.quantity) return;
    onAdd({id:Date.now().toString(),date:form.date,symbol:form.symbol.trim(),type:form.type,price:+form.price,quantity:+form.quantity,fee:+(form.fee||0),note:form.note,market:form.market});
    onClose();
  }
  const total=+form.price*+form.quantity, fee=+(form.fee||0);
  return (
    <div className="mbg" onClick={onClose}>
      <div className="mbox" onClick={e=>e.stopPropagation()}>
        <div className="mhandle"/>
        <div className="mttl">新增交易記錄</div>

        {/* Market selector */}
        <div className="trow" style={{marginBottom:10}}>
          {[["tw","🇹🇼 台股"],["us","🇺🇸 美股"]].map(([m,label])=>(
            <button key={m} className="tbtn" onClick={()=>set("market",m)} style={{
              border:`2px solid ${form.market===m?"#1d4ed8":"#e2e8f0"}`,
              background:form.market===m?"#eff6ff":"#f8fafc",
              color:form.market===m?"#1d4ed8":"#94a3b8",fontSize:13,
            }}>{label}</button>
          ))}
        </div>

        {/* Buy/Sell */}
        <div className="trow">
          {["buy","sell"].map(t=>(
            <button key={t} className="tbtn" onClick={()=>set("type",t)} style={{
              border:`2px solid ${form.type===t?(t==="buy"?"#10b981":"#ef4444"):"#e2e8f0"}`,
              background:form.type===t?(t==="buy"?"#f0fdf4":"#fef2f2"):"#f8fafc",
              color:form.type===t?(t==="buy"?"#15803d":"#b91c1c"):"#94a3b8",
            }}>{t==="buy"?"▲ 買入":"▼ 賣出"}</button>
          ))}
        </div>

        <div className="fg">
          {[["交易日期","date","date",""],["股票代號","symbol","text",form.market==="tw"?"2330 / 00878":"AAPL / TSLA"],
            ["成交單價","price","number","0.00"],["股數","quantity","number","0"],
            ["手續費","fee","number","選填"],["備註","note","text","選填"]].map(([l,k,t,p])=>(
            <div className="fi" key={k}>
              <label>{l}</label>
              <input type={t} inputMode={t==="number"?"decimal":undefined} placeholder={p} value={form[k]} onChange={e=>set(k,e.target.value)}/>
            </div>
          ))}
        </div>
        {form.price&&form.quantity&&(
          <div className="prev">
            <span className="pl">總額：</span><span className="pv">{form.market==="us"?"$":"NT$"}{N(total)}</span>
            <span className="pl" style={{marginLeft:12}}>{form.type==="buy"?"支出：":"所得："}</span>
            <span className="pv">{form.market==="us"?"$":"NT$"}{N(form.type==="buy"?total+fee:total-fee)}</span>
          </div>
        )}
        <div className="mbtns">
          <button className="mc" onClick={submit}>確認新增</button>
          <button className="mx" onClick={onClose}>取消</button>
        </div>
      </div>
    </div>
  );
}

// ── ImportModal ───────────────────────────────────────────────────────────────
function ImportModal({ currentCount, onImport, onClose }) {
  const [preview, setPreview] = useState(null);
  const [mode, setMode]       = useState(null);
  const [err, setErr]         = useState("");
  const fileRef = useRef();
  function handleFile(e){
    const file=e.target.files?.[0]; if(!file) return; setErr("");
    const reader=new FileReader();
    reader.onload=ev=>{try{const wb=XLSX.read(ev.target.result,{type:"array"});const txs=parseWorkbook(wb);if(!txs.length){setErr("找不到有效記錄");return;}setPreview(txs);}catch(ex){setErr("讀取失敗："+ex.message);}};
    reader.readAsArrayBuffer(file);
  }
  function confirm(){
    if(!preview||!mode) return;
    if(mode==="replace") onImport(preview);
    else onImport(prev=>{const ids=new Set(prev.map(t=>t.id));return[...prev,...preview.filter(t=>!ids.has(t.id))];});
    onClose();
  }
  return (
    <div className="mbg" onClick={onClose}>
      <div className="mbox" style={{maxWidth:460}} onClick={e=>e.stopPropagation()}>
        <div className="mhandle"/>
        <div className="mttl">從 Excel 還原資料</div>
        {!preview?(
          <>
            <div className="ibox" style={{marginBottom:16}}>選擇之前從 Ufolio 匯出的 .xlsx 備份檔案。</div>
            {err&&<div className="ebox">⚠️ {err}</div>}
            <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{display:"none"}} onChange={handleFile}/>
            <div className="mbtns"><button className="mc" onClick={()=>fileRef.current.click()}>📂 選擇備份檔案</button><button className="mx" onClick={onClose}>取消</button></div>
          </>
        ):(
          <>
            <div style={{background:"#f0fdf4",border:"1px solid #bbf7d0",borderRadius:10,padding:"12px 14px",marginBottom:16,fontSize:13}}>✅ 讀取到 <strong>{preview.length} 筆</strong>記錄（台股 {preview.filter(t=>t.market!=="us").length} 筆 ／ 美股 {preview.filter(t=>t.market==="us").length} 筆）</div>
            <div style={{fontSize:13,fontWeight:700,color:"#1e293b",marginBottom:10}}>目前已有 {currentCount} 筆，請選擇方式：</div>
            {[["merge","🔀 合併（保留現有 + 加入新的）"],["replace","🔄 取代（用備份完全覆蓋現有）"]].map(([m,label])=>(
              <div key={m} onClick={()=>setMode(m)} style={{border:`2px solid ${mode===m?"#1d4ed8":"#e2e8f0"}`,background:mode===m?"#eff6ff":"#f8fafc",borderRadius:10,padding:"12px 14px",marginBottom:10,cursor:"pointer",fontSize:13,fontWeight:600,color:mode===m?"#1d4ed8":"#475569"}}>{label}</div>
            ))}
            <div className="mbtns" style={{marginTop:6}}><button className="mc" disabled={!mode} onClick={confirm} style={{opacity:mode?1:.4}}>確認匯入</button><button className="mx" onClick={onClose}>取消</button></div>
          </>
        )}
      </div>
    </div>
  );
}

// ── SetupScreen ───────────────────────────────────────────────────────────────
function SetupScreen({ onDone }) {
  const [loading, setLoading] = useState(false);
  const [err, setErr]         = useState("");
  async function createNew(){
    setLoading(true);setErr("");
    try{
      const handle=await window.showSaveFilePicker({suggestedName:"Ufolio交易記錄.xlsx",types:[{description:"Excel 活頁簿",accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"]}}]});
      await writeHandle(handle,[]);await idbSet(IDB_KEY,handle);onDone(handle,[]);
    }catch(e){if(e.name!=="AbortError")setErr("建立失敗："+e.message);}
    setLoading(false);
  }
  async function openExisting(){
    setLoading(true);setErr("");
    try{
      const [handle]=await window.showOpenFilePicker({types:[{description:"Excel 活頁簿",accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"]}}]});
      const txs=await readHandle(handle);await idbSet(IDB_KEY,handle);onDone(handle,txs);
    }catch(e){if(e.name!=="AbortError")setErr("開啟失敗："+e.message);}
    setLoading(false);
  }
  return (
    <div style={{minHeight:"100dvh",background:"linear-gradient(145deg,#eef2fb,#e8eefa)",display:"flex",alignItems:"center",justifyContent:"center",padding:24,fontFamily:"'Plus Jakarta Sans',sans-serif"}}>
      <div style={{background:"#fff",borderRadius:24,padding:32,maxWidth:400,width:"100%",boxShadow:"0 8px 40px rgba(30,64,175,.12)",border:"1px solid #e8eef8"}}>
        <div style={{textAlign:"center",marginBottom:28}}>
          <div style={{fontSize:48,marginBottom:12}}>◈</div>
          <div style={{fontFamily:"'Outfit',sans-serif",fontSize:26,fontWeight:900,background:"linear-gradient(135deg,#1d4ed8,#7c3aed)",WebkitBackgroundClip:"text",WebkitTextFillColor:"transparent",marginBottom:8}}>Ufolio</div>
          <div style={{fontSize:14,color:"#64748b",lineHeight:1.7}}>請先選擇要儲存交易記錄的 Excel 檔案位置。<br/>之後每次開啟 App 都會自動讀取這個檔案。</div>
        </div>
        {err&&<div style={{background:"#fef2f2",border:"1px solid #fecaca",borderRadius:10,padding:"10px 14px",fontSize:12,color:"#dc2626",marginBottom:16}}>⚠️ {err}</div>}
        <div style={{display:"flex",flexDirection:"column",gap:12}}>
          <button onClick={createNew} disabled={loading} style={{padding:16,borderRadius:14,border:"none",cursor:loading?"not-allowed":"pointer",background:"linear-gradient(135deg,#1d4ed8,#4f46e5)",color:"#fff",fontFamily:"'Plus Jakarta Sans',sans-serif",fontWeight:700,fontSize:15,boxShadow:"0 4px 14px rgba(29,78,216,.3)",opacity:loading?.6:1}}>{loading?"處理中…":"📄 建立新的記錄檔案"}</button>
          <button onClick={openExisting} disabled={loading} style={{padding:16,borderRadius:14,border:"2px solid #e2e8f0",cursor:loading?"not-allowed":"pointer",background:"#fff",color:"#475569",fontFamily:"'Plus Jakarta Sans',sans-serif",fontWeight:700,fontSize:15,opacity:loading?.6:1}}>{loading?"處理中…":"📂 開啟已有的記錄檔案"}</button>
        </div>
        <div style={{marginTop:20,fontSize:11,color:"#94a3b8",textAlign:"center",lineHeight:1.7}}>檔案可存在手機任意位置<br/>設定一次後，之後每次開 App 都會自動連結。</div>
      </div>
    </div>
  );
}

// ── Main App ──────────────────────────────────────────────────────────────────
export default function App() {
  const [handle, setHandle]         = useState(undefined);
  const [transactions, setTransactions] = useState([]);
  const [prices, setPrices]         = useState({});
  const [market, setMarket]         = useState("tw"); // "tw" | "us"
  const [view, setView]             = useState("dashboard");
  const [selectedSym, setSelectedSym]   = useState(null);
  const [modal, setModal]           = useState(false);
  const [showImport, setShowImport] = useState(false);
  const [showDataMenu, setShowDataMenu] = useState(false);
  const [filterSym, setFilterSym]   = useState("");
  const [toast, setToast]           = useState("");
  const [saving, setSaving]         = useState(false);
  const [installPrompt, setInstallPrompt] = useState(null);
  const [isInstalled, setIsInstalled]     = useState(false);
  const [hideInstall, setHideInstall]     = useState(false);
  const saveTimer = useRef(null);

  // PWA
  useEffect(()=>{
    const h=e=>{e.preventDefault();setInstallPrompt(e);};
    window.addEventListener("beforeinstallprompt",h);
    window.addEventListener("appinstalled",()=>{setIsInstalled(true);setInstallPrompt(null);});
    if(window.matchMedia("(display-mode: standalone)").matches) setIsInstalled(true);
    return()=>window.removeEventListener("beforeinstallprompt",h);
  },[]);

  // Load on mount
  useEffect(()=>{
    (async()=>{
      if(HAS_FSA){
        try{
          const saved=await idbGet(IDB_KEY);
          if(saved){const perm=await saved.requestPermission({mode:"readwrite"});if(perm==="granted"){const txs=await readHandle(saved);setHandle(saved);setTransactions(txs);return;}}
        }catch(_){}
        setHandle(null);
      } else {
        setHandle(null); setTransactions(lsRead());
      }
    })();
  },[]);

  // Auto-save
  useEffect(()=>{
    if(handle===undefined) return;
    if(saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current=setTimeout(async()=>{
      if(HAS_FSA&&handle){setSaving(true);try{await writeHandle(handle,transactions);}catch(_){}setSaving(false);}
      else lsWrite(transactions);
    },800);
  },[transactions,handle]);

  function showToast(msg){setToast(msg);setTimeout(()=>setToast(""),2500);}
  function addTx(tx){setTransactions(p=>[...p,tx]);}
  function del(id){if(confirm("確定要刪除此筆記錄？"))setTransactions(p=>p.filter(t=>t.id!==id));}

  async function changeFile(){
    try{
      const [h]=await window.showOpenFilePicker({types:[{description:"Excel",accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"]}}]});
      const txs=await readHandle(h);await idbSet(IDB_KEY,h);setHandle(h);setTransactions(txs);showToast(`✅ 已切換並讀取 ${txs.length} 筆記錄`);setShowDataMenu(false);
    }catch(e){if(e.name!=="AbortError")showToast("開啟失敗："+e.message);}
  }
  function exportNow(){
    if(!transactions.length){showToast("尚無資料可匯出");return;}
    const wb=buildWorkbook(transactions);XLSX.writeFile(wb,`Ufolio_${new Date().toISOString().slice(0,10)}.xlsx`);showToast("📥 已下載 Excel 備份");setShowDataMenu(false);
  }

  // Filtered by market
  const mktTx   = useMemo(()=>transactions.filter(t=>(t.market||"tw")===market),[transactions,market]);
  const portfolio = useMemo(()=>computePortfolio(mktTx,prices),[mktTx,prices]);
  const syms     = Object.keys(portfolio).sort();
  const totals   = useMemo(()=>({
    invested:   syms.reduce((s,k)=>s+portfolio[k].totalInvested,0),
    proceeds:   syms.reduce((s,k)=>s+portfolio[k].totalProceeds,0),
    realized:   syms.reduce((s,k)=>s+portfolio[k].realizedPnL,0),
    unrealized: syms.reduce((s,k)=>portfolio[k].unrealizedPnL!=null?s+portfolio[k].unrealizedPnL:s,0),
  }),[portfolio,syms]);

  const currency = market==="us" ? "$" : "NT$";

  // ── Shared UI ─────────────────────────────────────────────────────────────────
  const PnL=({v})=>{
    if(v==null||isNaN(v)) return <span style={{color:"#94a3b8"}}>—</span>;
    return <span style={{color:v>=0?"#059669":"#dc2626",fontWeight:700}}>{v>=0?"+":""}{currency}{N(v)}</span>;
  };
  const TypeTag=({type})=>(<span style={{padding:"2px 8px",borderRadius:20,fontSize:11,fontWeight:700,background:type==="buy"?"#dcfce7":"#fee2e2",color:type==="buy"?"#15803d":"#b91c1c"}}>{type==="buy"?"▲ 買入":"▼ 賣出"}</span>);
  const RecoveryBar=({s,showMarket:sm})=>{
    const rate=sm&&s.currentPrice?s.totalRecoveryRate:s.costRecoveryRate;
    const pct=Math.min(rate,100);
    const col=rate>=100?"#059669":rate>=60?"#d97706":"#dc2626";
    const bg=rate>=100?"linear-gradient(90deg,#34d399,#10b981)":rate>=60?"linear-gradient(90deg,#fcd34d,#f59e0b)":"linear-gradient(90deg,#fca5a5,#ef4444)";
    return(
      <div>
        <div style={{display:"flex",justifyContent:"space-between",fontSize:12,marginBottom:5}}>
          <span style={{color:"#64748b",fontWeight:600}}>{sm&&s.currentPrice?"含持倉回收率":"賣出已回收"}</span>
          <span style={{fontWeight:800,color:col,fontFamily:"'DM Mono',monospace"}}>{N(rate,1)}%</span>
        </div>
        <div style={{height:10,background:"#f1f5f9",borderRadius:5,overflow:"hidden"}}>
          <div style={{height:"100%",borderRadius:5,width:`${pct}%`,background:bg,transition:"width .5s ease"}}/>
        </div>
        <div style={{display:"flex",justifyContent:"space-between",marginTop:5,fontSize:11}}>
          {s.isFullyRecovered?<span style={{color:"#059669",fontWeight:700}}>✓ 投入成本已全數回收</span>:<span style={{color:"#64748b"}}>尚需：<span style={{color:"#d97706",fontWeight:700,fontFamily:"'DM Mono',monospace"}}>{currency}{N(s.remainingCostToRecover)}</span></span>}
          <span style={{color:"#cbd5e1",fontFamily:"'DM Mono',monospace"}}>投入 {currency}{N(s.totalInvested,0)}</span>
        </div>
      </div>
    );
  };

  const css = `
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@400;600;700;800;900&family=DM+Mono:wght@400;500;600&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');
    *{box-sizing:border-box;margin:0;padding:0;}
    html{height:100%;}
    body{height:100%;background:#eef2fb;-webkit-tap-highlight-color:transparent;overflow:hidden;}
    .app{height:100dvh;display:flex;flex-direction:column;background:linear-gradient(145deg,#eef2fb,#e8eefa);color:#1e293b;font-family:'Plus Jakarta Sans',sans-serif;}

    /* ── Header ── */
    .hdr{background:#fff;border-bottom:2px solid #e2e8f4;padding:0 16px;flex-shrink:0;
      height:calc(60px + env(safe-area-inset-top));padding-top:env(safe-area-inset-top);
      display:flex;align-items:center;gap:8px;z-index:100;
      box-shadow:0 2px 16px rgba(30,64,175,.06);}
    .logo{font-family:'Outfit',sans-serif;font-size:17px;font-weight:900;
      background:linear-gradient(135deg,#1d4ed8,#7c3aed);-webkit-background-clip:text;
      -webkit-text-fill-color:transparent;white-space:nowrap;}

    /* ── Market tab strip ── */
    .mkt-strip{flex-shrink:0;background:#fff;border-bottom:1px solid #e2e8f4;
      display:flex;padding:0 16px;gap:4px;}
    .mkt-tab{padding:10px 18px;border:none;background:transparent;font-size:13px;
      font-weight:700;cursor:pointer;font-family:'Plus Jakarta Sans',sans-serif;
      color:#94a3b8;border-bottom:3px solid transparent;transition:all .15s;white-space:nowrap;}
    .mkt-tab.on{color:#1d4ed8;border-bottom-color:#1d4ed8;}
    .mkt-tab:hover:not(.on){color:#475569;}

    /* ── Scrollable content area ── */
    .scroll-area{flex:1;overflow-y:auto;-webkit-overflow-scrolling:touch;
      padding-bottom:env(safe-area-inset-bottom);}
    .content{padding:16px;max-width:900px;margin:0 auto;}
    @media(min-width:640px){.content{padding:24px;}}

    /* ── Desktop nav ── */
    .desk-nav{display:flex;gap:2px;}
    .nb{padding:7px 12px;border-radius:8px;border:none;cursor:pointer;font-size:13px;
      font-weight:600;background:transparent;font-family:'Plus Jakarta Sans',sans-serif;
      transition:all .15s;color:#94a3b8;}
    .nb.on{background:#eff6ff;color:#1d4ed8;}
    .nb:not(.on):hover{color:#475569;background:#f8fafc;}

    /* ── Bottom tab nav ── */
    .tab-nav{display:none;flex-shrink:0;background:#fff;border-top:1px solid #e2e8f4;
      padding-bottom:env(safe-area-inset-bottom);box-shadow:0 -2px 12px rgba(30,64,175,.06);}
    .tab-nav button{flex:1;padding:10px 4px 8px;border:none;background:transparent;
      cursor:pointer;font-size:10px;font-weight:700;color:#94a3b8;
      font-family:'Plus Jakarta Sans',sans-serif;
      display:flex;flex-direction:column;align-items:center;gap:3px;transition:color .15s;}
    .tab-nav button.on{color:#1d4ed8;}
    .tab-nav button svg{width:22px;height:22px;}
    @media(max-width:640px){.desk-nav{display:none;}.tab-nav{display:flex;}}

    /* ── Header right ── */
    .hdr-right{display:flex;align-items:center;gap:8px;position:relative;}
    .addbtn{padding:8px 14px;border-radius:10px;border:none;
      background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;font-weight:700;font-size:13px;
      cursor:pointer;white-space:nowrap;font-family:'Plus Jakarta Sans',sans-serif;
      box-shadow:0 4px 12px rgba(29,78,216,.3);flex-shrink:0;}
    .addbtn:active{opacity:.85;}
    .data-btn{padding:7px 12px;border-radius:9px;border:1.5px solid #e2e8f0;background:#f8fafc;
      color:#475569;font-size:12px;cursor:pointer;font-weight:700;white-space:nowrap;
      font-family:'Plus Jakarta Sans',sans-serif;display:flex;align-items:center;gap:5px;flex-shrink:0;}
    .data-btn:hover{background:#f1f5f9;}
    .data-menu{position:absolute;top:calc(100% + 6px);right:0;background:#fff;
      border:1.5px solid #e2e8f0;border-radius:12px;padding:6px;
      box-shadow:0 8px 24px rgba(15,23,42,.12);z-index:200;min-width:190px;}
    .dmi{display:flex;align-items:center;gap:10px;padding:10px 12px;border-radius:8px;
      cursor:pointer;font-size:13px;font-weight:600;color:#475569;transition:background .12s;}
    .dmi:hover{background:#f8fafc;color:#1e293b;}
    .dmi.red{color:#dc2626;}.dmi.red:hover{background:#fef2f2;}
    .dmeta{padding:4px 12px 6px;font-size:11px;color:#94a3b8;}
    .dmsep{height:1px;background:#f1f5f9;margin:4px 0;}
    .saving-dot{width:7px;height:7px;border-radius:50%;background:#f59e0b;animation:pulse 1s infinite;}
    @keyframes pulse{0%,100%{opacity:1;}50%{opacity:.3;}}

    /* ── Stat cards ── */
    .sg{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;margin-bottom:16px;}
    @media(min-width:640px){.sg{grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:22px;}}
    .sc{background:#fff;border-radius:14px;padding:16px 18px;
      box-shadow:0 2px 12px rgba(30,64,175,.07);border:1px solid #e8eef8;position:relative;overflow:hidden;}
    .sc::before{content:'';position:absolute;top:0;left:0;right:0;height:3px;}
    .sc:nth-child(1)::before{background:linear-gradient(90deg,#3b82f6,#60a5fa);}
    .sc:nth-child(2)::before{background:linear-gradient(90deg,#8b5cf6,#a78bfa);}
    .sc:nth-child(3)::before{background:linear-gradient(90deg,#10b981,#34d399);}
    .sc:nth-child(4)::before{background:linear-gradient(90deg,#f59e0b,#fbbf24);}
    .sl{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#94a3b8;font-weight:700;margin-bottom:6px;}
    .sv{font-family:'DM Mono',monospace;font-size:18px;font-weight:700;color:#0f172a;}

    /* ── Card / Table ── */
    .card{background:#fff;border-radius:14px;overflow:hidden;margin-bottom:14px;
      box-shadow:0 2px 12px rgba(30,64,175,.07);border:1px solid #e8eef8;}
    .ch{padding:12px 16px;border-bottom:1px solid #f1f5f9;display:flex;align-items:center;justify-content:space-between;gap:10px;}
    .ct{font-size:11px;text-transform:uppercase;letter-spacing:.09em;color:#94a3b8;font-weight:700;}
    .tbl-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;}
    table{width:100%;border-collapse:collapse;font-size:12px;min-width:560px;}
    @media(min-width:640px){table{font-size:13px;}}
    th{padding:9px 14px;text-align:left;color:#94a3b8;font-weight:700;font-size:10px;
      text-transform:uppercase;letter-spacing:.07em;border-bottom:1px solid #f1f5f9;
      white-space:nowrap;background:#fafbff;}
    td{padding:11px 14px;border-bottom:1px solid #f8fafc;color:#475569;
      font-family:'DM Mono',monospace;vertical-align:middle;}
    tr:last-child td{border-bottom:none;}
    @media(hover:hover){tr:hover td{background:#fafbff;}}
    .sym{display:inline-block;padding:3px 9px;border-radius:6px;background:#eff6ff;color:#1d4ed8;
      font-weight:700;font-size:12px;border:1px solid #bfdbfe;cursor:pointer;
      font-family:'Plus Jakarta Sans',sans-serif;}
    .pin{background:#f8fafc;border:1.5px solid #e2e8f0;border-radius:7px;padding:5px 8px;
      color:#1e293b;font-size:12px;width:88px;font-family:'DM Mono',monospace;outline:none;}
    .pin:focus{border-color:#1d4ed8;}
    .empty{text-align:center;padding:60px 20px;color:#cbd5e1;}
    .ntag{font-size:11px;color:#94a3b8;background:#f8fafc;border-radius:6px;padding:5px 10px;border:1px solid #f1f5f9;}
    .bbtn{padding:8px 13px;border-radius:8px;border:1.5px solid #e2e8f0;background:#fff;
      color:#64748b;font-size:12px;cursor:pointer;margin-bottom:18px;font-weight:700;
      font-family:'Plus Jakarta Sans',sans-serif;}
    .ig{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;margin-bottom:16px;}
    @media(min-width:500px){.ig{grid-template-columns:repeat(3,1fr);}}
    .ib{background:#fff;border-radius:12px;padding:14px 16px;box-shadow:0 2px 10px rgba(30,64,175,.06);border:1px solid #e8eef8;}
    .il{font-size:10px;text-transform:uppercase;letter-spacing:.08em;color:#94a3b8;font-weight:700;margin-bottom:4px;}
    .iv{font-family:'DM Mono',monospace;font-size:16px;font-weight:700;color:#0f172a;}
    .rs{background:#fff;border-radius:14px;padding:18px;margin-bottom:14px;
      box-shadow:0 2px 12px rgba(30,64,175,.07);border:1px solid #e8eef8;}
    .bf{display:inline-flex;align-items:center;gap:4px;padding:4px 11px;border-radius:20px;background:#dcfce7;color:#15803d;font-size:12px;font-weight:700;border:1px solid #bbf7d0;}
    .bp{display:inline-flex;align-items:center;gap:4px;padding:4px 11px;border-radius:20px;background:#fef9c3;color:#854d0e;font-size:12px;font-weight:700;border:1px solid #fde68a;}
    .fin{background:#f8fafc;border:1.5px solid #e2e8f0;border-radius:8px;padding:7px 10px;
      color:#1e293b;font-size:12px;outline:none;width:120px;font-family:'DM Mono',monospace;}

    /* ── Modal ── */
    .mbg{position:fixed;inset:0;background:rgba(15,23,42,.55);display:flex;
      align-items:flex-end;justify-content:center;z-index:300;backdrop-filter:blur(6px);}
    @media(min-width:600px){.mbg{align-items:center;}}
    .mbox{background:#fff;border-radius:20px 20px 0 0;padding:24px 24px calc(24px + env(safe-area-inset-bottom));
      width:100%;max-height:90dvh;overflow-y:auto;box-shadow:0 -8px 40px rgba(15,23,42,.15);}
    @media(min-width:600px){.mbox{border-radius:20px;width:480px;max-width:96vw;padding:24px;}}
    .mhandle{width:36px;height:4px;background:#e2e8f0;border-radius:2px;margin:0 auto 18px;}
    @media(min-width:600px){.mhandle{display:none;}}
    .mttl{font-size:18px;font-weight:800;color:#0f172a;margin-bottom:16px;font-family:'Outfit',sans-serif;}
    .trow{display:flex;gap:8px;margin-bottom:14px;}
    .tbtn{flex:1;padding:10px;border-radius:10px;cursor:pointer;font-weight:700;font-size:13px;
      transition:all .15s;font-family:'Plus Jakarta Sans',sans-serif;border:2px solid transparent;}
    .fg{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:4px;}
    .fi label{display:block;font-size:10px;text-transform:uppercase;letter-spacing:.07em;color:#94a3b8;font-weight:700;margin-bottom:4px;}
    .fi input{width:100%;background:#f8fafc;border:1.5px solid #e2e8f0;border-radius:9px;padding:10px 12px;color:#1e293b;font-size:14px;outline:none;font-family:'DM Mono',monospace;}
    .fi input:focus{border-color:#1d4ed8;background:#fff;box-shadow:0 0 0 3px rgba(29,78,216,.1);}
    .prev{background:linear-gradient(135deg,#eff6ff,#f0fdf4);border-radius:10px;padding:12px 14px;margin:10px 0 14px;border:1px solid #e0f2fe;font-size:13px;}
    .pl{color:#64748b;}.pv{font-family:'DM Mono',monospace;font-weight:700;color:#0f172a;margin-left:5px;}
    .mbtns{display:flex;gap:10px;margin-top:10px;}
    .mc{flex:1;padding:13px;border-radius:10px;border:none;background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;font-weight:700;font-size:15px;cursor:pointer;font-family:'Plus Jakarta Sans',sans-serif;box-shadow:0 4px 12px rgba(29,78,216,.3);}
    .mc[disabled]{opacity:.4;cursor:not-allowed;}
    .mx{padding:13px 18px;border-radius:10px;border:1.5px solid #e2e8f0;background:#fff;color:#64748b;font-size:14px;cursor:pointer;font-family:'Plus Jakarta Sans',sans-serif;font-weight:600;}
    .db{background:transparent;border:none;cursor:pointer;color:#cbd5e1;padding:4px;border-radius:5px;font-size:15px;transition:color .15s;}
    .db:hover,.db:active{color:#ef4444;}
    .ibox{background:#eff6ff;border:1px solid #bfdbfe;border-radius:10px;padding:12px 14px;font-size:12px;color:#1e40af;line-height:1.7;}
    .ebox{background:#fef2f2;border:1px solid #fecaca;border-radius:8px;padding:10px 13px;font-size:12px;color:#dc2626;margin-bottom:12px;}

    /* ── Install & Toast ── */
    .install-bar{flex-shrink:0;background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;padding:10px 16px;display:flex;align-items:center;gap:10px;font-size:13px;}
    .inst-btn{padding:6px 14px;border-radius:7px;border:2px solid rgba(255,255,255,.4);background:rgba(255,255,255,.15);color:#fff;font-weight:700;font-size:12px;cursor:pointer;font-family:'Plus Jakarta Sans',sans-serif;}
    .inst-close{margin-left:auto;background:transparent;border:none;color:rgba(255,255,255,.6);font-size:20px;cursor:pointer;line-height:1;}
    .ios-bar{flex-shrink:0;background:#fffbeb;border-bottom:1px solid #fde68a;padding:10px 16px;display:flex;align-items:center;gap:10px;font-size:12px;font-family:'Plus Jakarta Sans',sans-serif;}
    .toast{position:fixed;bottom:calc(env(safe-area-inset-bottom) + 16px);left:50%;transform:translateX(-50%);background:#0f172a;color:#fff;padding:10px 20px;border-radius:20px;font-size:13px;font-weight:600;z-index:400;box-shadow:0 4px 20px rgba(0,0,0,.3);pointer-events:none;white-space:nowrap;}
    .loading-screen{flex:1;display:flex;align-items:center;justify-content:center;}
    .spin{width:36px;height:36px;border:3px solid #e2e8f0;border-top-color:#1d4ed8;border-radius:50%;animation:sp .8s linear infinite;}
    @keyframes sp{to{transform:rotate(360deg);}}
  `;

  if (handle === undefined) return (<><style>{css}</style><div className="app"><div className="loading-screen"><div className="spin"/></div></div></>);
  if (HAS_FSA && handle === null) return (<><style>{css}</style><SetupScreen onDone={(h,txs)=>{setHandle(h);setTransactions(txs);showToast("✅ 檔案設定完成！");}}/></>);

  // ── Views ─────────────────────────────────────────────────────────────────────
  const Dashboard = () => (
    <>
      <div className="sg">
        {[["歷史累計投入",`${currency}${N(totals.invested)}`],["賣出累計回收",`${currency}${N(totals.proceeds)}`],
          ["已實現損益",<PnL v={totals.realized}/>],
          ["未實現損益",totals.unrealized!==0?<PnL v={totals.unrealized}/>:<span style={{color:"#cbd5e1",fontSize:13}}>需輸入現價</span>]]
          .map(([l,v])=>(<div className="sc" key={l}><div className="sl">{l}</div><div className="sv">{v}</div></div>))}
      </div>
      <div className="card">
        <div className="ch"><span className="ct">持股與成本回收</span><span className="ntag">平均均價法</span></div>
        {syms.length===0?(
          <div className="empty"><div style={{fontSize:44,marginBottom:12,opacity:.4}}>{market==="us"?"🇺🇸":"🇹🇼"}</div><div style={{fontSize:15,fontWeight:600}}>尚無{market==="us"?"美股":"台股"}記錄</div><div style={{fontSize:13,marginTop:8}}>點擊右上角「＋ 新增」開始記錄</div></div>
        ):(
          <div className="tbl-wrap">
            <table><thead><tr>{["股票","歷史投入","賣出回收","已實現損益","持股數","均攤成本","現價","未實現損益","成本回收"].map(h=><th key={h}>{h}</th>)}</tr></thead>
              <tbody>{syms.map(sym=>{const s=portfolio[sym];return(
                <tr key={sym} style={{cursor:"pointer"}} onClick={()=>{setSelectedSym(sym);setView("detail");}}>
                  <td><span className="sym">{sym}</span></td>
                  <td>{currency}{N(s.totalInvested)}</td>
                  <td style={{color:s.totalProceeds>0?"#475569":"#cbd5e1"}}>{s.totalProceeds>0?`${currency}${N(s.totalProceeds)}`:"—"}</td>
                  <td><PnL v={s.realizedPnL}/></td>
                  <td>{s.totalShares>0?N(s.totalShares,s.totalShares%1===0?0:2):<span style={{color:"#94a3b8"}}>已清倉</span>}</td>
                  <td style={{color:"#1d4ed8",fontWeight:700}}>{s.avgCost>0?`${currency}${N(s.avgCost)}`:"—"}</td>
                  <td onClick={e=>e.stopPropagation()}><input className="pin" type="number" placeholder="現價" value={prices[sym]||""} onChange={e=>setPrices(p=>({...p,[sym]:+e.target.value||0}))}/></td>
                  <td><PnL v={s.unrealizedPnL}/></td>
                  <td>{s.totalProceeds===0?<span style={{color:"#cbd5e1",fontSize:11}}>未賣出</span>:s.isFullyRecovered?<span className="bf">✓ 已回本</span>:<span className="bp">{N(s.costRecoveryRate,0)}%</span>}</td>
                </tr>);})}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </>
  );

  const StockDetail = () => {
    const sym=selectedSym,s=portfolio[sym];
    if(!s) return <div className="empty"><div style={{fontSize:44,marginBottom:12,opacity:.4}}>📂</div><div>請從總覽點選股票</div></div>;
    const running=buildRunning(s.transactions);
    const runMap=Object.fromEntries(running.map(r=>[r.id,r]));
    const txSorted=[...s.transactions].sort((a,b)=>new Date(b.date)-new Date(a.date));
    return(
      <>
        <button className="bbtn" onClick={()=>{setView("dashboard");setSelectedSym(null);}}>← 返回</button>
        <div className="ig">{[["歷史累計投入",`${currency}${N(s.totalInvested)}`],["賣出累計回收",s.totalProceeds>0?`${currency}${N(s.totalProceeds)}`:"—"],["已實現損益",<PnL v={s.realizedPnL}/>],["持股數",s.totalShares>0?`${N(s.totalShares,s.totalShares%1===0?0:2)} 股`:"已清倉"],["均攤成本",s.avgCost>0?`${currency}${N(s.avgCost)}`:"—"],["未實現損益",<PnL v={s.unrealizedPnL}/>]].map(([l,v])=>(<div className="ib" key={l}><div className="il">{l}</div><div className="iv">{v}</div></div>))}</div>
        <div className="rs">
          <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:16,flexWrap:"wrap",gap:8}}>
            <div><div style={{fontSize:14,fontWeight:800,color:"#0f172a",marginBottom:2,fontFamily:"'Outfit',sans-serif"}}>{sym} 成本回收分析</div><div style={{fontSize:11,color:"#94a3b8"}}>投入 {currency}{N(s.totalInvested)} ／ 回收 {currency}{N(s.totalProceeds)}</div></div>
            {s.totalProceeds===0?<span style={{color:"#94a3b8",fontSize:12}}>尚未賣出</span>:s.isFullyRecovered?<span className="bf">✓ 成本全數回收</span>:<span className="bp">差 {currency}{N(s.remainingCostToRecover)}</span>}
          </div>
          {s.totalProceeds>0&&<RecoveryBar s={s} showMarket={false}/>}
          {s.totalShares>0&&(<div style={{marginTop:14}}><div style={{fontSize:11,color:"#94a3b8",marginBottom:8}}>↳ 含持倉市值計入：</div><div style={{display:"flex",alignItems:"center",gap:10,flexWrap:"wrap"}}><input className="pin" style={{width:100}} type="number" placeholder="輸入現價" value={prices[sym]||""} onChange={e=>setPrices(p=>({...p,[sym]:+e.target.value||0}))}/><div style={{flex:1,minWidth:180}}>{prices[sym]?<RecoveryBar s={s} showMarket={true}/>:<span style={{color:"#94a3b8",fontSize:12}}>輸入現價後顯示</span>}</div></div></div>)}
        </div>
        <div className="card"><div className="ch"><span className="ct">{sym} 逐筆明細</span></div>
          <div className="tbl-wrap">
            <table><thead><tr>{["日期","類型","成交價","股數","費用","均攤成本","持股數","本筆損益","累計投入","累計回收",""].map(h=><th key={h}>{h}</th>)}</tr></thead>
              <tbody>{txSorted.map(tx=>{const r=runMap[tx.id];return(
                <tr key={tx.id}>
                  <td>{tx.date}</td><td><TypeTag type={tx.type}/></td><td>{currency}{N(tx.price)}</td>
                  <td>{N(tx.quantity,tx.quantity%1===0?0:2)}</td>
                  <td>{tx.fee?`${currency}${N(tx.fee)}`:<span style={{color:"#cbd5e1"}}>—</span>}</td>
                  <td style={{color:"#1d4ed8",fontWeight:700}}>{r.runAvg>0?`${currency}${N(r.runAvg)}`:"—"}</td>
                  <td>{r.runShares>0?N(r.runShares,r.runShares%1===0?0:2):<span style={{color:"#94a3b8"}}>清倉</span>}</td>
                  <td>{tx.type==="sell"?<PnL v={r.pnl}/>:<span style={{color:"#cbd5e1"}}>—</span>}</td>
                  <td style={{color:"#94a3b8"}}>{currency}{N(r.runInvested)}</td>
                  <td style={{color:r.runProceeds>=r.runInvested?"#059669":"#94a3b8"}}>{r.runProceeds>0?`${currency}${N(r.runProceeds)}`:<span style={{color:"#cbd5e1"}}>—</span>}</td>
                  <td><button className="db" onClick={()=>del(tx.id)}>🗑</button></td>
                </tr>);})}
              </tbody>
            </table>
          </div>
        </div>
      </>
    );
  };

  const History = () => {
    const vis=[...(filterSym?mktTx.filter(t=>t.symbol.includes(filterSym.toUpperCase())):mktTx)].sort((a,b)=>new Date(b.date)-new Date(a.date));
    return(
      <>
        <div style={{display:"flex",alignItems:"center",gap:10,marginBottom:14}}>
          <input className="fin" placeholder="篩選代號" value={filterSym} onChange={e=>setFilterSym(e.target.value)}/>
        </div>
        <div className="card"><div className="ch"><span className="ct">所有記錄（{vis.length} 筆）</span></div>
          {vis.length===0?<div className="empty">尚無記錄</div>:(
            <div className="tbl-wrap">
              <table><thead><tr>{["日期","股票","類型","單價","股數","總額","手續費","備註",""].map(h=><th key={h}>{h}</th>)}</tr></thead>
                <tbody>{vis.map(tx=>(<tr key={tx.id}>
                  <td>{tx.date}</td>
                  <td><span className="sym" onClick={()=>{setSelectedSym(tx.symbol);setView("detail");}}>{tx.symbol}</span></td>
                  <td><TypeTag type={tx.type}/></td>
                  <td>{currency}{N(tx.price)}</td>
                  <td>{N(tx.quantity,tx.quantity%1===0?0:2)}</td>
                  <td>{currency}{N(tx.price*tx.quantity)}</td>
                  <td>{tx.fee?`${currency}${N(tx.fee)}`:<span style={{color:"#cbd5e1"}}>—</span>}</td>
                  <td style={{color:"#94a3b8",fontFamily:"inherit"}}>{tx.note||"—"}</td>
                  <td><button className="db" onClick={()=>del(tx.id)}>🗑</button></td>
                </tr>))}</tbody>
              </table>
            </div>
          )}
        </div>
      </>
    );
  };

  const icons={
    dashboard:<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/></svg>,
    detail:<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/></svg>,
    history:<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><line x1="8" y1="6" x2="21" y2="6"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="18" x2="21" y2="18"/><line x1="3" y1="6" x2="3.01" y2="6"/><line x1="3" y1="12" x2="3.01" y2="12"/><line x1="3" y1="18" x2="3.01" y2="18"/></svg>,
  };
  function navTo(v){
    if(v==="detail"&&!selectedSym&&syms.length>0)setSelectedSym(syms[0]);
    if(v!=="detail")setSelectedSym(null);
    setView(v);
  }

  return(
    <>
      <style>{css}</style>
      <div className="app" onClick={()=>showDataMenu&&setShowDataMenu(false)}>

        {/* PWA install banner */}
        {installPrompt&&!hideInstall&&!isInstalled&&(
          <div className="install-bar">
            <span>📲</span><span style={{fontWeight:600}}>安裝 Ufolio 到手機桌面</span>
            <button className="inst-btn" onClick={async()=>{installPrompt.prompt();const r=await installPrompt.userChoice;if(r.outcome==="accepted")setInstallPrompt(null);}}>安裝</button>
            <button className="inst-close" onClick={()=>setHideInstall(true)}>×</button>
          </div>
        )}

        {/* iOS banner */}
        {!HAS_FSA&&(
          <div className="ios-bar">
            <span>⚠️</span>
            <span style={{color:"#92400e",flex:1}}><strong>iPhone：</strong>iOS 不支援直接讀寫檔案，請定期手動備份。</span>
            <button onClick={exportNow} style={{padding:"5px 10px",borderRadius:7,border:"1px solid #fcd34d",background:"#fff",color:"#b45309",fontSize:11,fontWeight:700,cursor:"pointer"}}>📤 備份</button>
            <button onClick={()=>setShowImport(true)} style={{padding:"5px 10px",borderRadius:7,border:"1px solid #e2e8f0",background:"#fff",color:"#64748b",fontSize:11,fontWeight:700,cursor:"pointer"}}>📂 還原</button>
          </div>
        )}

        {/* Header */}
        <div className="hdr">
          <div className="logo">◈ Ufolio</div>
          <div className="desk-nav">
            {[["dashboard","總覽"],["detail","持股詳情"],["history","交易記錄"]].map(([v,l])=>(
              <button key={v} className={`nb${view===v?" on":""}`} onClick={()=>navTo(v)}>{l}</button>
            ))}
          </div>
          <div className="hdr-right" onClick={e=>e.stopPropagation()}>
            {saving&&<div className="saving-dot" title="儲存中…"/>}
            <div style={{position:"relative"}}>
              <button className="data-btn" onClick={()=>setShowDataMenu(m=>!m)}>
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5"><ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M21 12c0 1.66-4 3-9 3s-9-1.34-9-3"/><path d="M3 5v14c0 1.66 4 3 9 3s9-1.34 9-3V5"/></svg>
                資料
              </button>
              {showDataMenu&&(
                <div className="data-menu">
                  {HAS_FSA&&handle&&(<><div style={{padding:"6px 12px 4px",fontSize:11,color:"#94a3b8",fontWeight:600}}>📄 {handle.name}</div><div className="dmi" onClick={changeFile}><span>🔄</span><span>切換記錄檔案</span></div><div className="dmsep"/></>)}
                  <div className="dmi" onClick={exportNow}><span>📤</span><span>匯出 Excel 備份</span></div>
                  {!HAS_FSA&&<div className="dmi" onClick={()=>{setShowImport(true);setShowDataMenu(false);}}><span>📂</span><span>從 Excel 還原</span></div>}
                  <div className="dmsep"/>
                  <div className="dmeta">
                    台股 {transactions.filter(t=>(t.market||"tw")==="tw").length} 筆 ／
                    美股 {transactions.filter(t=>t.market==="us").length} 筆
                  </div>
                  <div className="dmi red" onClick={()=>{if(confirm("確定要清除所有記錄？")){setTransactions([]);showToast("已清除");setShowDataMenu(false);}}}>
                    <span>🗑</span><span>清除所有記錄</span>
                  </div>
                </div>
              )}
            </div>
            <button className="addbtn" onClick={()=>setModal(true)}>＋ 新增</button>
          </div>
        </div>

        {/* Market tab strip — always visible, switches between 台股 / 美股 */}
        <div className="mkt-strip">
          <button className={`mkt-tab${market==="tw"?" on":""}`} onClick={()=>{setMarket("tw");setSelectedSym(null);}}>
            🇹🇼 台股
          </button>
          <button className={`mkt-tab${market==="us"?" on":""}`} onClick={()=>{setMarket("us");setSelectedSym(null);}}>
            🇺🇸 美股
          </button>
        </div>

        {/* Scrollable main content */}
        <div className="scroll-area">
          <div className="content">
            {view==="dashboard"&&<Dashboard/>}
            {view==="detail"&&<StockDetail/>}
            {view==="history"&&<History/>}
          </div>
        </div>

        {/* Bottom tab nav */}
        <nav className="tab-nav">
          {[["dashboard","總覽"],["detail","詳情"],["history","記錄"]].map(([v,l])=>(
            <button key={v} className={view===v?"on":""} onClick={()=>navTo(v)}>{icons[v]}{l}</button>
          ))}
        </nav>
      </div>

      {toast&&<div className="toast">{toast}</div>}
      {modal&&<AddModal onAdd={addTx} onClose={()=>setModal(false)} defaultMarket={market}/>}
      {showImport&&<ImportModal currentCount={transactions.length} onImport={setTransactions} onClose={()=>setShowImport(false)}/>}
    </>
  );

  function exportNow(){
    if(!transactions.length){showToast("尚無資料可匯出");return;}
    const wb=buildWorkbook(transactions);XLSX.writeFile(wb,`Ufolio_${new Date().toISOString().slice(0,10)}.xlsx`);showToast("📥 已下載 Excel 備份");setShowDataMenu(false);
  }
}
