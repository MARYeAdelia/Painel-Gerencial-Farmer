import React, { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

const ORDEM_MES = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho",
                   "Agosto","Setembro","Outubro","Novembro","Dezembro"];

const STATUS_LIST = ["Concluído","Pendente Cliente","Pendente GPS","N/A"];
const TIPO_LIST   = ["Reajuste","DT","Renovação"];

const STATUS_COR = {
  "Concluído":        { dot:"#16A34A", text:"#15803D", bg:"#DCFCE7" },
  "Pendente Cliente": { dot:"#D97706", text:"#B45309", bg:"#FEF9C3" },
  "Pendente GPS":     { dot:"#2563EB", text:"#1D4ED8", bg:"#DBEAFE" },
  "N/A":              { dot:"#9CA3AF", text:"#6B7280", bg:"#F3F4F6" },
};

const DARK  = "#1a2332";
const DARK2 = "#243044";

// ─── PARSE EXCEL ─────────────────────────────────────────────────────────────
const parseExcel = file => new Promise((res, rej) => {
  const rd = new FileReader();
  rd.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: "array" });
      res(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" }));
    } catch(err) { rej(err); }
  };
  rd.onerror = rej;
  rd.readAsArrayBuffer(file);
});

const processRows = raw => {
  if (!raw?.length) return [];
  const keys = Object.keys(raw[0]);
  const find = (...kws) => keys.find(k => kws.some(kw => k.toUpperCase().includes(kw.toUpperCase()))) || null;
  const get  = (r, ...kws) => { const k = find(...kws); return k ? (r[k] ?? "") : ""; };
  return raw.map((r, i) => {
    const grupo  = (get(r,"Grupo Cliente")||"").toString().trim();
    const cr     = (get(r,"CR")||"").toString().trim();
    if (!grupo || !cr) return null;
    return {
      _id:    i,
      grupo,
      cr,
      descr:  (get(r,"DESCRI")||"").toString().trim(),
      tipo:   (get(r,"Tipo de Negócio","Tipo")||"").toString().trim() || "Reajuste",
      status: (get(r,"Status Real","Status")||"").toString().trim() || "N/A",
      mes:    (get(r,"Mês Vigência","MES")||"").toString().trim(),
      farmer: (get(r,"Responsável Farmer","FARMER")||"").toString().trim(),
      info:   (get(r,"Informações")||"").toString().trim(),
      _edited: false,
    };
  }).filter(Boolean);
};

// ─── EXPORTAR EXCEL ──────────────────────────────────────────────────────────
const exportExcel = (data) => {
  const rows = data.map(r => ({
    "Grupo Cliente":       r.grupo,
    "CR":                  r.cr,
    "Descrição CR":        r.descr,
    "Tipo de Negócio":     r.tipo,
    "Mês Vigência":        r.mes,
    "Responsável Farmer":  r.farmer,
    "Status Real":         r.status,
    "Informações":         r.info,
    "Editado":             r._edited ? "Sim" : "",
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Dados");
  XLSX.writeFile(wb, `Reajustes_Contratos_2026_Atualizado.xlsx`);
};

// ─── PILL BUTTON ─────────────────────────────────────────────────────────────
const Pill = ({ label, active, onClick }) => (
  <button onClick={onClick} style={{
    padding:"4px 12px", borderRadius:99, border:"none", cursor:"pointer",
    fontFamily:"inherit", fontSize:11, fontWeight:500, transition:"all .15s",
    background: active ? DARK : "#F1F4F8",
    color:      active ? "#fff" : "#64748B",
  }}>{label}</button>
);

// ─── DROPDOWN INLINE ─────────────────────────────────────────────────────────
const InlineSelect = ({ value, options, colorMap, onChange }) => {
  const [open, setOpen] = useState(false);
  const [pos,  setPos]  = useState({ top:0, left:0 });
  const triggerRef = React.useRef(null);
  const c = colorMap?.[value] || { dot:"#9CA3AF", text:"#6B7280", bg:"#F3F4F6" };

  const handleOpen = e => {
    e.stopPropagation();
    if (!open && triggerRef.current) {
      const r = triggerRef.current.getBoundingClientRect();
      setPos({ top: r.bottom + 4, left: r.left });
    }
    setOpen(o => !o);
  };

  return (
    <div style={{ position:"relative", display:"inline-block" }}>
      <div ref={triggerRef} onClick={handleOpen}
           style={{ display:"inline-flex", alignItems:"center", gap:6, cursor:"pointer",
                    padding:"3px 10px", borderRadius:99, background:c.bg,
                    border:`1.5px solid ${open ? c.dot : "transparent"}`,
                    transition:"border .15s", userSelect:"none" }}>
        {colorMap && <div style={{ width:7, height:7, borderRadius:99, background:c.dot, flexShrink:0 }}/>}
        <span style={{ fontSize:12, fontWeight:600, color:c.text, whiteSpace:"nowrap" }}>{value}</span>
        <span style={{ fontSize:9, color:c.text, opacity:.6 }}>▼</span>
      </div>
      {open && (
        <>
          <div onClick={()=>setOpen(false)}
               style={{ position:"fixed", inset:0, zIndex:500 }}/>
          <div style={{ position:"fixed", top:pos.top, left:pos.left, zIndex:501,
                        background:"#fff", borderRadius:10, boxShadow:"0 8px 24px rgba(0,0,0,.18)",
                        border:"1px solid #E2E8F0", minWidth:180, overflow:"hidden" }}>
            {options.map(opt => {
              const oc = colorMap?.[opt] || { dot:"#9CA3AF", text:"#374151", bg:"#F3F4F6" };
              return (
                <div key={opt}
                     onClick={e=>{ e.stopPropagation(); onChange(opt); setOpen(false); }}
                     style={{ display:"flex", alignItems:"center", gap:8, padding:"9px 14px",
                              cursor:"pointer", background: opt===value ? "#F8FAFC" : "#fff",
                              transition:"background .1s" }}
                     onMouseOver={e=>e.currentTarget.style.background="#F1F5F9"}
                     onMouseOut={e=>e.currentTarget.style.background=opt===value?"#F8FAFC":"#fff"}>
                  {colorMap && <div style={{ width:8, height:8, borderRadius:99, background:oc.dot }}/>}
                  <span style={{ fontSize:13, color:oc.text, fontWeight: opt===value?600:400 }}>{opt}</span>
                  {opt===value && <span style={{ marginLeft:"auto", fontSize:11, color:oc.dot }}>✓</span>}
                </div>
              );
            })}
          </div>
        </>
      )}
    </div>
  );
};

// ─── APP ─────────────────────────────────────────────────────────────────────
export default function PainelGPS() {
  const [data,    setData]    = useState([]);
  const [arquivo, setArquivo] = useState(null);
  const [loading, setLoading] = useState(false);
  const [drag,    setDrag]    = useState(false);
  const [tooltip, setTooltip] = useState({ visible:false, text:"", x:0, y:0 });

  // Filtros globais
  const [fMeses,  setFMeses]  = useState(new Set());
  const [fFarmer, setFFarmer] = useState("Todos");
  const [busca,   setBusca]   = useState("");

  // Filtros por grupo: { [grupo]: { status: Set, tipo: Set } }
  const [fGrupos, setFGrupos] = useState({});

  const carregar = useCallback(async file => {
    setLoading(true);
    try {
      const rows = processRows(await parseExcel(file));
      setData(rows);
      setArquivo(file.name);
      setFGrupos({});
    } catch(e) { console.error(e); }
    finally { setLoading(false); }
  }, []);

  // ── Edição inline ────────────────────────────────────────────────────────
  const editRow = (id, field, value) => {
    setData(prev => prev.map(r =>
      r._id === id ? { ...r, [field]: value, _edited: true } : r
    ));
  };

  // ── Helpers de filtro por grupo ──────────────────────────────────────────
  const getGrupoFilter = (grupo) => fGrupos[grupo] || { status: new Set(), tipo: new Set() };

  const toggleGrupoFilter = (grupo, field, value) => {
    setFGrupos(prev => {
      const cur = prev[grupo] || { status: new Set(), tipo: new Set() };
      const next = new Set(cur[field]);
      next.has(value) ? next.delete(value) : next.add(value);
      return { ...prev, [grupo]: { ...cur, [field]: next } };
    });
  };

  // ── Dados ────────────────────────────────────────────────────────────────
  const mesesDisp  = ORDEM_MES.filter(m => data.some(r => r.mes === m));
  const todosMeses = fMeses.size === 0;
  const toggleMes  = m => setFMeses(prev => { const n=new Set(prev); n.has(m)?n.delete(m):n.add(m); return n; });
  const farmersDisp = ["Todos", ...Array.from(new Set(data.map(r=>r.farmer).filter(Boolean))).sort()];

  // Filtro global (mês + farmer + busca)
  const filtradoGlobal = data.filter(r => {
    if (!todosMeses && !fMeses.has(r.mes)) return false;
    if (fFarmer !== "Todos" && r.farmer !== fFarmer) return false;
    if (busca && ![r.grupo,r.cr,r.descr].some(v=>v.toUpperCase().includes(busca.toUpperCase()))) return false;
    return true;
  });

  // Grupos
  const grupos = (() => {
    const by = {};
    filtradoGlobal.forEach(r => { if(!by[r.grupo]) by[r.grupo]=[]; by[r.grupo].push(r); });
    return Object.entries(by).map(([g,crs])=>({g,crs})).sort((a,b)=>a.g.localeCompare(b.g));
  })();

  // Cards — usa dados sem filtro de tipo/status
  const cardBase = filtradoGlobal;
  const buildCard = rows => ({
    total: rows.length,
    por: STATUS_LIST.map(s => ({ s, n: rows.filter(r=>r.status===s).length }))
  });
  const cardGeral  = buildCard(cardBase);
  const cardsTipo  = TIPO_LIST.map(t => ({ tipo:t, ...buildCard(cardBase.filter(r=>r.tipo===t)) })).filter(c=>c.total>0);

  const nEditados = data.filter(r=>r._edited).length;

  // Tooltip
  const showTip = (e,t) => { if(t) setTooltip({visible:true,text:t,x:e.clientX,y:e.clientY}); };
  const moveTip = e => { if(tooltip.visible) setTooltip(p=>({...p,x:e.clientX,y:e.clientY})); };
  const hideTip = () => setTooltip(p=>({...p,visible:false}));

  return (
    <div style={{minHeight:"100vh",background:"#F1F4F8",fontFamily:"system-ui,-apple-system,sans-serif",color:DARK}}>

      {/* TOOLTIP */}
      {tooltip.visible && tooltip.text && (
        <div style={{position:"fixed",zIndex:9999,pointerEvents:"none",
          left:tooltip.x+14,top:tooltip.y-10,background:DARK,color:"#F8FAFC",
          padding:"8px 12px",borderRadius:8,fontSize:12,maxWidth:320,lineHeight:1.5,
          boxShadow:"0 4px 16px rgba(0,0,0,.3)",whiteSpace:"pre-wrap",wordBreak:"break-word"}}>
          {tooltip.text}
        </div>
      )}

      {/* HEADER */}
      <div style={{background:DARK,padding:"0 28px",display:"flex",alignItems:"center",
                   justifyContent:"space-between",gap:16,minHeight:70}}>
        <div style={{display:"flex",alignItems:"center",gap:20}}>
          <div style={{display:"flex",flexDirection:"column",alignItems:"flex-start",lineHeight:1}}>
            <span style={{fontSize:11,fontWeight:400,color:"rgba(255,255,255,.5)",
                          letterSpacing:".12em",textTransform:"uppercase"}}>GRUPO</span>
            <span style={{fontSize:32,fontWeight:800,color:"#fff",letterSpacing:"-.01em",lineHeight:1}}>GPS</span>
          </div>
          <div style={{width:1,height:40,background:"rgba(255,255,255,.2)"}}/>
          <div>
            <div style={{fontSize:18,fontWeight:700,color:"#fff",letterSpacing:"-.01em"}}>
              Controle de Reajustes 2026
            </div>
            <div style={{fontSize:11,color:"rgba(255,255,255,.5)"}}>
              Visão gerencial consolidada — Grupo GPS
            </div>
          </div>
        </div>
        <div style={{display:"flex",alignItems:"center",gap:10}}>
          {nEditados > 0 && (
            <div style={{display:"flex",alignItems:"center",gap:8}}>
              <span style={{fontSize:11,color:"rgba(255,255,255,.5)"}}>
                {nEditados} alteraç{nEditados===1?"ão":"ões"}
              </span>
              <button onClick={()=>exportExcel(data)} style={{
                padding:"8px 18px",borderRadius:8,background:"#16A34A",border:"none",
                color:"#fff",fontSize:12,fontWeight:600,cursor:"pointer",
                boxShadow:"0 2px 8px rgba(22,163,74,.4)"}}>
                ⬇ Exportar Excel
              </button>
            </div>
          )}
          {arquivo && (
            <span style={{fontSize:11,color:"rgba(255,255,255,.5)",background:"rgba(255,255,255,.08)",
                          border:"1px solid rgba(255,255,255,.15)",padding:"4px 10px",borderRadius:8}}>
              📄 {arquivo}
            </span>
          )}
          <label style={{cursor:"pointer"}}>
            <input type="file" accept=".xlsx,.xls"
                   onChange={e=>{const f=e.target.files[0];if(f)carregar(f);}}
                   style={{display:"none"}}/>
            <div style={{padding:"8px 18px",borderRadius:8,background:"rgba(255,255,255,.12)",
                         border:"1px solid rgba(255,255,255,.2)",color:"#fff",
                         fontSize:12,fontWeight:600,cursor:"pointer"}}>
              {arquivo?"Trocar planilha":"Carregar planilha"}
            </div>
          </label>
        </div>
      </div>

      <div style={{padding:"20px 28px"}}>

        {/* DROP ZONE */}
        {!arquivo && !loading && (
          <div onDragOver={e=>{e.preventDefault();setDrag(true);}}
               onDragLeave={()=>setDrag(false)}
               onDrop={e=>{e.preventDefault();setDrag(false);const f=e.dataTransfer.files[0];if(f)carregar(f);}}>
            <label style={{cursor:"pointer",display:"block"}}>
              <input type="file" accept=".xlsx,.xls"
                     onChange={e=>{const f=e.target.files[0];if(f)carregar(f);}}
                     style={{display:"none"}}/>
              <div style={{background:"#fff",borderRadius:14,border:`2px dashed ${drag?"#2563EB":"#CBD5E1"}`,
                           padding:"70px 40px",textAlign:"center",transition:"all .2s"}}>
                <div style={{fontSize:40,marginBottom:14}}>📊</div>
                <div style={{fontSize:17,fontWeight:700,color:DARK,marginBottom:8}}>Arraste a planilha aqui</div>
                <div style={{fontSize:13,color:"#64748B",marginBottom:24}}>Ou clique para selecionar</div>
                <div style={{display:"inline-flex",flexDirection:"column",gap:10,textAlign:"left",
                             background:"#F8FAFC",border:"1px solid #E2E8F0",borderRadius:10,
                             padding:"16px 20px",maxWidth:400}}>
                  <div style={{fontSize:11,fontWeight:700,color:"#94A3B8",textTransform:"uppercase",
                               letterSpacing:".06em",marginBottom:2}}>Como acessar</div>
                  {[
                    {n:"1",t:"Acesse o SharePoint da empresa"},
                    {n:"2",t:<>Localize <strong>Reajustes_Contratos_2026_Gerencial.xlsx</strong></>},
                    {n:"3",t:"Baixe o arquivo para o computador"},
                    {n:"4",t:"Arraste aqui ou clique para selecionar"},
                  ].map(({n,t})=>(
                    <div key={n} style={{display:"flex",alignItems:"flex-start",gap:10}}>
                      <div style={{width:20,height:20,borderRadius:99,background:DARK,color:"#fff",
                                   fontSize:11,fontWeight:700,flexShrink:0,display:"flex",
                                   alignItems:"center",justifyContent:"center"}}>{n}</div>
                      <span style={{fontSize:12,color:"#64748B",lineHeight:1.5,paddingTop:2}}>{t}</span>
                    </div>
                  ))}
                </div>
              </div>
            </label>
          </div>
        )}

        {loading && (
          <div style={{background:"#fff",borderRadius:14,padding:"60px 0",textAlign:"center"}}>
            <div style={{fontSize:15,color:"#2563EB"}}>Lendo planilha...</div>
          </div>
        )}

        {arquivo && !loading && (<>

          {/* FILTROS GLOBAIS */}
          <div style={{background:"#fff",borderRadius:12,padding:"12px 18px",marginBottom:20,
                       display:"flex",gap:12,flexWrap:"wrap",alignItems:"center",
                       boxShadow:"0 1px 3px rgba(0,0,0,.06)"}}>
            <input value={busca} onChange={e=>setBusca(e.target.value)}
              placeholder="Buscar cliente, CR ou descrição..."
              style={{padding:"6px 12px",borderRadius:8,border:"1px solid #E2E8F0",
                      fontSize:12,color:DARK,outline:"none",width:220,fontFamily:"inherit"}}/>
            <div style={{width:1,height:22,background:"#E2E8F0"}}/>
            <div style={{display:"flex",gap:5,alignItems:"center",flexWrap:"wrap"}}>
              <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Mês</span>
              <Pill label="Todos" active={todosMeses} onClick={()=>setFMeses(new Set())}/>
              {mesesDisp.map(m=><Pill key={m} label={m} active={fMeses.has(m)} onClick={()=>toggleMes(m)}/>)}
            </div>
            <div style={{width:1,height:22,background:"#E2E8F0"}}/>
            <div style={{display:"flex",gap:5,alignItems:"center",flexWrap:"wrap"}}>
              <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Farmer</span>
              {farmersDisp.map(f=>(
                <Pill key={f} label={f} active={fFarmer===f} onClick={()=>setFFarmer(f)}/>
              ))}
            </div>
            <span style={{marginLeft:"auto",fontSize:12,color:"#94A3B8",whiteSpace:"nowrap"}}>
              {filtradoGlobal.length} CRs · {grupos.length} grupos
            </span>
          </div>

          {/* CARDS */}
          <div style={{display:"grid",gridTemplateColumns:`repeat(${1+cardsTipo.length},1fr)`,
                       gap:14,marginBottom:22}}>
            {/* Card Geral */}
            {(()=>{
              const conc=cardGeral.por.find(p=>p.s==="Concluído")?.n||0;
              const pctC=cardGeral.total>0?Math.round(conc/cardGeral.total*100):0;
              return (
                <div style={{background:DARK,borderRadius:14,padding:"20px 22px",
                             boxShadow:"0 4px 14px rgba(26,35,50,.25)"}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:14}}>
                    <div>
                      <div style={{fontSize:11,color:"rgba(255,255,255,.5)",marginBottom:4,fontWeight:500}}>Total Geral</div>
                      <div style={{fontSize:36,fontWeight:800,color:"#fff",lineHeight:1}}>{cardGeral.total}</div>
                      <div style={{fontSize:11,color:"rgba(255,255,255,.4)",marginTop:4}}>{pctC}% concluído</div>
                    </div>
                    <div style={{fontSize:28,opacity:.3}}>📋</div>
                  </div>
                  {cardGeral.por.map(({s,n})=>{
                    const c=STATUS_COR[s];
                    const p=cardGeral.total>0?Math.round(n/cardGeral.total*100):0;
                    return (
                      <div key={s} style={{display:"flex",alignItems:"center",gap:8,marginBottom:7}}>
                        <div style={{width:8,height:8,borderRadius:99,background:c.dot,flexShrink:0}}/>
                        <span style={{fontSize:12,color:"rgba(255,255,255,.6)",flex:1}}>{s}</span>
                        <span style={{fontSize:13,fontWeight:700,color:"#fff",minWidth:22,textAlign:"right"}}>{n}</span>
                        <span style={{fontSize:11,color:"rgba(255,255,255,.35)",minWidth:36,textAlign:"right"}}>({p}%)</span>
                      </div>
                    );
                  })}
                </div>
              );
            })()}
            {/* Cards por tipo */}
            {cardsTipo.map(({tipo,total,por})=>{
              const conc=por.find(p=>p.s==="Concluído")?.n||0;
              const pctC=total>0?Math.round(conc/total*100):0;
              return (
                <div key={tipo} style={{background:"#fff",borderRadius:14,padding:"20px 22px",
                                        borderLeft:`4px solid ${DARK}`,boxShadow:"0 1px 4px rgba(0,0,0,.07)"}}>
                  <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:14}}>
                    <div>
                      <div style={{fontSize:11,color:"#94A3B8",marginBottom:4,fontWeight:500}}>{tipo}</div>
                      <div style={{fontSize:36,fontWeight:800,color:DARK,lineHeight:1}}>{total}</div>
                      <div style={{fontSize:11,color:"#94A3B8",marginTop:4}}>{pctC}% concluído</div>
                    </div>
                    <div style={{background:"#F1F4F8",borderRadius:8,padding:"6px 10px",
                                 fontSize:12,fontWeight:700,color:DARK}}>{tipo}</div>
                  </div>
                  {por.map(({s,n})=>{
                    const c=STATUS_COR[s];
                    const p=total>0?Math.round(n/total*100):0;
                    return (
                      <div key={s} style={{display:"flex",alignItems:"center",gap:8,marginBottom:7}}>
                        <div style={{width:8,height:8,borderRadius:99,background:c.dot,flexShrink:0}}/>
                        <span style={{fontSize:12,color:"#64748B",flex:1}}>{s}</span>
                        <span style={{fontSize:13,fontWeight:700,color:DARK,minWidth:22,textAlign:"right"}}>{n}</span>
                        <span style={{fontSize:11,color:"#94A3B8",minWidth:36,textAlign:"right"}}>({p}%)</span>
                      </div>
                    );
                  })}
                </div>
              );
            })}
          </div>

          {/* GRUPOS */}
          <div style={{display:"flex",flexDirection:"column",gap:12}}>
            {grupos.length===0 && (
              <div style={{background:"#fff",borderRadius:14,padding:"48px 0",
                           textAlign:"center",color:"#94A3B8",fontSize:14}}>
                Nenhum CR encontrado.
              </div>
            )}
            {grupos.map(({g, crs})=>{
              const gf = getGrupoFilter(g);
              const todosSt = gf.status.size===0;
              const todosTp = gf.tipo.size===0;
              const crsFilt = crs.filter(r=>{
                if(!todosSt && !gf.status.has(r.status)) return false;
                if(!todosTp && !gf.tipo.has(r.tipo))    return false;
                return true;
              });
              const nEdit = crs.filter(r=>r._edited).length;

              return (
                <div key={g} style={{background:"#fff",borderRadius:14,overflow:"hidden",
                                     boxShadow:"0 1px 4px rgba(0,0,0,.07)"}}>

                  {/* CABEÇALHO DO GRUPO */}
                  <div style={{background:DARK2,padding:"12px 18px"}}>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",
                                 flexWrap:"wrap",gap:10,marginBottom:10}}>
                      <div style={{display:"flex",alignItems:"center",gap:10}}>
                        <span style={{fontSize:14,fontWeight:700,color:"#fff"}}>{g}</span>
                        <span style={{fontSize:11,color:"rgba(255,255,255,.4)"}}>
                          {crsFilt.length}/{crs.length} CR{crs.length!==1?"s":""}
                        </span>
                        {nEdit>0 && (
                          <span style={{fontSize:10,background:"#F59E0B",color:"#fff",
                                        padding:"1px 7px",borderRadius:99,fontWeight:600}}>
                            {nEdit} editado{nEdit!==1?"s":""}
                          </span>
                        )}
                      </div>
                      {/* Mini status badges */}
                      <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
                        {STATUS_LIST.map(s=>{
                          const n=crs.filter(c=>c.status===s).length;
                          if(!n) return null;
                          const sc=STATUS_COR[s];
                          return (
                            <span key={s} style={{fontSize:10,fontWeight:600,padding:"1px 8px",
                                                  borderRadius:99,background:sc.bg,color:sc.text}}>
                              {n} {s}
                            </span>
                          );
                        })}
                      </div>
                    </div>

                    {/* FILTROS DO GRUPO */}
                    <div style={{display:"flex",gap:12,flexWrap:"wrap",alignItems:"center"}}>
                      <div style={{display:"flex",gap:4,alignItems:"center",flexWrap:"wrap"}}>
                        <span style={{fontSize:10,fontWeight:600,color:"rgba(255,255,255,.4)",
                                      textTransform:"uppercase",letterSpacing:".06em"}}>Status</span>
                        <button onClick={()=>setFGrupos(p=>({...p,[g]:{...getGrupoFilter(g),status:new Set()}}))}
                          style={{padding:"2px 10px",borderRadius:99,border:"none",cursor:"pointer",
                                  fontFamily:"inherit",fontSize:11,fontWeight:500,
                                  background:todosSt?"rgba(255,255,255,.9)":"rgba(255,255,255,.12)",
                                  color:todosSt?DARK:"rgba(255,255,255,.7)"}}>Todos</button>
                        {STATUS_LIST.map(s=>(
                          <button key={s} onClick={()=>toggleGrupoFilter(g,"status",s)}
                            style={{padding:"2px 10px",borderRadius:99,border:"none",cursor:"pointer",
                                    fontFamily:"inherit",fontSize:11,fontWeight:500,transition:"all .15s",
                                    background:gf.status.has(s)?"rgba(255,255,255,.9)":"rgba(255,255,255,.12)",
                                    color:gf.status.has(s)?DARK:"rgba(255,255,255,.7)"}}>
                            {s}
                          </button>
                        ))}
                      </div>
                      <div style={{width:1,height:18,background:"rgba(255,255,255,.15)"}}/>
                      <div style={{display:"flex",gap:4,alignItems:"center",flexWrap:"wrap"}}>
                        <span style={{fontSize:10,fontWeight:600,color:"rgba(255,255,255,.4)",
                                      textTransform:"uppercase",letterSpacing:".06em"}}>Tipo</span>
                        <button onClick={()=>setFGrupos(p=>({...p,[g]:{...getGrupoFilter(g),tipo:new Set()}}))}
                          style={{padding:"2px 10px",borderRadius:99,border:"none",cursor:"pointer",
                                  fontFamily:"inherit",fontSize:11,fontWeight:500,
                                  background:todosTp?"rgba(255,255,255,.9)":"rgba(255,255,255,.12)",
                                  color:todosTp?DARK:"rgba(255,255,255,.7)"}}>Todos</button>
                        {TIPO_LIST.map(t=>(
                          <button key={t} onClick={()=>toggleGrupoFilter(g,"tipo",t)}
                            style={{padding:"2px 10px",borderRadius:99,border:"none",cursor:"pointer",
                                    fontFamily:"inherit",fontSize:11,fontWeight:500,transition:"all .15s",
                                    background:gf.tipo.has(t)?"rgba(255,255,255,.9)":"rgba(255,255,255,.12)",
                                    color:gf.tipo.has(t)?DARK:"rgba(255,255,255,.7)"}}>
                            {t}
                          </button>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* TABELA DO GRUPO */}
                  {crsFilt.length===0 ? (
                    <div style={{padding:"20px",textAlign:"center",color:"#94A3B8",fontSize:12}}>
                      Nenhum CR com os filtros selecionados.
                    </div>
                  ) : (
                    <table style={{width:"100%",borderCollapse:"collapse"}}>
                      <thead>
                        <tr style={{background:"#F8FAFC"}}>
                          {["CR","Descrição","Mês","Farmer","Tipo","Status"].map((h,i)=>(
                            <th key={h} style={{textAlign:i>2?"center":"left",padding:"8px 16px",
                                               fontSize:11,color:"#94A3B8",fontWeight:600,
                                               borderBottom:"1px solid #E2E8F0",whiteSpace:"nowrap"}}>
                              {h}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {crsFilt.map((cr,ci)=>(
                          <tr key={cr._id}
                              style={{background:cr._edited?"#FFFBEB":ci%2===0?"#fff":"#FAFBFC",
                                      borderTop:"1px solid #F1F4F8",transition:"background .1s"}}
                              onMouseOver={e=>{if(!cr._edited)e.currentTarget.style.background="#EFF6FF";}}
                              onMouseOut={e=>{e.currentTarget.style.background=cr._edited?"#FFFBEB":ci%2===0?"#fff":"#FAFBFC";}}>
                            <td style={{padding:"9px 16px",fontSize:12,color:"#64748B",
                                        fontFamily:"monospace",whiteSpace:"nowrap"}}>
                              {cr._edited && <span style={{color:"#F59E0B",marginRight:4}}>●</span>}
                              {cr.cr}
                            </td>
                            <td style={{padding:"9px 16px",fontSize:12,color:DARK,maxWidth:340,
                                        cursor:cr.info?"help":"default"}}
                                onMouseEnter={e=>showTip(e,cr.info)}
                                onMouseMove={moveTip}
                                onMouseLeave={hideTip}>
                              <span style={{display:"block",overflow:"hidden",
                                           textOverflow:"ellipsis",whiteSpace:"nowrap"}}>
                                {cr.descr}
                              </span>
                            </td>
                            <td style={{padding:"9px 16px",fontSize:12,color:"#64748B",
                                        textAlign:"center",whiteSpace:"nowrap"}}>{cr.mes}</td>
                            <td style={{padding:"9px 16px",fontSize:12,color:"#64748B",
                                        textAlign:"center",whiteSpace:"nowrap"}}>{cr.farmer||"—"}</td>
                            {/* TIPO — editável */}
                            <td style={{padding:"6px 16px",textAlign:"center"}}>
                              <InlineSelect
                                value={cr.tipo}
                                options={TIPO_LIST}
                                onChange={v=>editRow(cr._id,"tipo",v)}
                              />
                            </td>
                            {/* STATUS — editável */}
                            <td style={{padding:"6px 16px",textAlign:"center"}}>
                              <InlineSelect
                                value={cr.status}
                                options={STATUS_LIST}
                                colorMap={STATUS_COR}
                                onChange={v=>editRow(cr._id,"status",v)}
                              />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  )}
                </div>
              );
            })}
          </div>

          {/* BOTÃO EXPORTAR FLUTUANTE (quando há edições) */}
          {nEditados>0 && (
            <div style={{position:"fixed",bottom:24,right:28,zIndex:200}}>
              <button onClick={()=>exportExcel(data)} style={{
                padding:"12px 24px",borderRadius:12,background:"#16A34A",border:"none",
                color:"#fff",fontSize:13,fontWeight:700,cursor:"pointer",
                boxShadow:"0 4px 16px rgba(22,163,74,.45)",display:"flex",
                alignItems:"center",gap:8}}>
                ⬇ Exportar Excel
                <span style={{background:"rgba(255,255,255,.25)",borderRadius:99,
                              padding:"1px 8px",fontSize:11}}>{nEditados}</span>
              </button>
            </div>
          )}

        </>)}
      </div>
    </div>
  );
}
