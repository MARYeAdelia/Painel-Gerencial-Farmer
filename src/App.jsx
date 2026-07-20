import { useState, useCallback } from "react";
import * as XLSX from "xlsx";


const ORDEM_MES = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho",
                   "Agosto","Setembro","Outubro","Novembro","Dezembro"];

const STATUS_LIST = ["Concluído","Pendente Cliente","Pendente GPS","N/A"];
const STATUS_COR = {
  "Concluído":        { dot:"#16A34A", text:"#15803D", bg:"#DCFCE7" },
  "Pendente Cliente": { dot:"#D97706", text:"#B45309", bg:"#FEF9C3" },
  "Pendente GPS":     { dot:"#2563EB", text:"#1D4ED8", bg:"#DBEAFE" },
  "N/A":              { dot:"#9CA3AF", text:"#6B7280", bg:"#F3F4F6" },
};
const TIPO_LIST = ["Reajuste","DT","Renovação"];
const TIPO_ICON = { "Reajuste":"⟳", "DT":"DT", "Renovação":"⟳" };

const parseExcel = file => new Promise((res, rej) => {
  const rd = new FileReader();
  rd.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: "array" });
      res(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" }));
    } catch (err) { rej(err); }
  };
  rd.onerror = rej;
  rd.readAsArrayBuffer(file);
});

const processRows = raw => {
  if (!raw?.length) return [];
  const keys = Object.keys(raw[0]);
  const find = (...kws) => keys.find(k => kws.some(kw => k.toUpperCase().includes(kw.toUpperCase()))) || null;
  const get  = (r, ...kws) => { const k = find(...kws); return k ? (r[k] ?? "") : ""; };
  return raw.map(r => {
    const grupo  = (get(r,"Grupo Cliente")||"").toString().trim();
    const cr     = (get(r,"CR")||"").toString().trim();
    const descr  = (get(r,"DESCRI")||"").toString().trim();
    const tipo   = (get(r,"Tipo de Negócio","Tipo")||"").toString().trim() || "Reajuste";
    const status = (get(r,"Status Real","Status")||"").toString().trim() || "N/A";
    const mes    = (get(r,"Mês Vigência","MES")||"").toString().trim();
    const farmer  = (get(r,"Responsável Farmer","FARMER")||).toString().trim();
    const info   = (get(r,"Informações")||"").toString().trim();
    if (!grupo || !cr) return null;
    return { grupo, cr, descr, tipo, status, mes, info, farmer };
  }).filter(Boolean);
};

const DARK = "#1a2332";
const DARK2 = "#243044";

export default function PainelGPS() {
  const [data,    setData]    = useState([]);
  const [arquivo, setArquivo] = useState(null);
  const [loading, setLoading] = useState(false);
  const [drag,    setDrag]    = useState(false);
  const [fMeses,  setFMeses]  = useState(new Set());
  const [fStatus, setFStatus] = useState("Todos");
  const [fTipo,   setFTipo]   = useState("Todos");
  const [busca,   setBusca]   = useState("");
  const [tooltip, setTooltip] = useState({ visible:false, text:"", x:0, y:0 });
  const [aba,     setAba]     = useState("geral"); // "geral" | "grupos"
  const [fFarmer, setFFarmer] = useState("Todos");

  const carregar = useCallback(async file => {
    setLoading(true);
    try { setData(processRows(await parseExcel(file))); setArquivo(file.name); }
    catch(e) { console.error(e); }
    finally { setLoading(false); }
  }, []);

  const mesesDisp  = ORDEM_MES.filter(m => data.some(r => r.mes === m));
  const todosMeses = fMeses.size === 0;
  const farmersDisp = ["Todos", ...Array.from(new Set(data.map(r=>r.farmer).filter(Boolean))).sort()];
  const toggleMes  = m => setFMeses(prev => { const n=new Set(prev); n.has(m)?n.delete(m):n.add(m); return n; });

  const filtrado = data.filter(r => {
    if (!todosMeses && !fMeses.has(r.mes))           return false;
    if (fStatus !== "Todos" && r.status !== fStatus) return false;
    if (fTipo   !== "Todos" && r.tipo   !== fTipo)   return false;
    if (fFarmer !== "Todos" && r.farmer !== fFarmer)           return false;
    if (busca && ![r.grupo,r.cr,r.descr].some(v=>v.toUpperCase().includes(busca.toUpperCase()))) return false;
    return true;
  });

  const cardBase = todosMeses ? data : data.filter(r => fMeses.has(r.mes));

  const buildCard = rows => ({
    total: rows.length,
    por: STATUS_LIST.map(s => ({ s, n: rows.filter(r=>r.status===s).length }))
  });

  const cardGeral = buildCard(cardBase);
  const cardsTipo = TIPO_LIST.map(t => ({ tipo:t, ...buildCard(cardBase.filter(r=>r.tipo===t)) })).filter(c=>c.total>0);

  const grupos = (() => {
    const by = {};
    filtrado.forEach(r => { if (!by[r.grupo]) by[r.grupo]=[]; by[r.grupo].push(r); });
    return Object.entries(by).map(([g,crs])=>({g,crs})).sort((a,b)=>a.g.localeCompare(b.g));
  })();

  const nNAs = filtrado.filter(r=>r.status==="N/A").length;

  const Pill = ({ label, active, onClick, dark }) => (
    <button onClick={onClick} style={{
      padding:"4px 14px", borderRadius:99, border:"none", cursor:"pointer",
      fontFamily:"inherit", fontSize:12, fontWeight:500, transition:"all .15s",
      background: active ? (dark?"#fff":DARK) : (dark?"rgba(255,255,255,.12)":"#F1F5F9"),
      color: active ? (dark?DARK:"#fff") : (dark?"rgba(255,255,255,.7)":"#64748B"),
    }}>{label}</button>
  );

  const showTip=(e,t)=>{ if(t) setTooltip({visible:true,text:t,x:e.clientX,y:e.clientY}); };
  const moveTip=e=>{ if(tooltip.visible) setTooltip(p=>({...p,x:e.clientX,y:e.clientY})); };
  const hideTip=()=>setTooltip(p=>({...p,visible:false}));

  return (
    <div style={{minHeight:"100vh",background:"#F1F4F8",fontFamily:"system-ui,-apple-system,sans-serif",color:DARK}}>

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
            <span style={{fontSize:11,fontWeight:400,color:"rgba(255,255,255,.6)",
                          letterSpacing:".12em",textTransform:"uppercase"}}>GRUPO</span>
            <span style={{fontSize:32,fontWeight:800,color:"#fff",letterSpacing:"-.01em",
                          lineHeight:1}}>GPS</span>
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
          {arquivo && (
            <span style={{fontSize:11,color:"rgba(255,255,255,.6)",background:"rgba(255,255,255,.08)",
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
                         fontSize:12,fontWeight:600,cursor:"pointer",transition:"all .15s"}}>
              {arquivo?"Trocar planilha":"Carregar planilha"}
            </div>
          </label>
        </div>

        {/* ABAS */}
        {arquivo && (
          <div style={{display:"flex",gap:2,background:"rgba(255,255,255,.08)",borderRadius:10,padding:3}}>
            {[["geral","Visão Geral"],["grupos","Por Grupo Cliente"]].map(([v,l])=>(
              <button key={v} onClick={()=>setAba(v)} style={{
                padding:"6px 18px",borderRadius:8,border:"none",cursor:"pointer",
                fontFamily:"inherit",fontSize:12,fontWeight:600,transition:"all .15s",
                background: aba===v ? "#fff" : "transparent",
                color: aba===v ? DARK : "rgba(255,255,255,.6)",
                boxShadow: aba===v ? "0 1px 3px rgba(0,0,0,.15)" : "none"
              }}>{l}</button>
            ))}
          </div>
        )}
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
                           padding:"70px 40px",textAlign:"center",transition:"all .2s",
                           background:drag?"#EFF6FF":"#fff"}}>
                <div style={{fontSize:40,marginBottom:14}}>📊</div>
                <div style={{fontSize:17,fontWeight:700,color:DARK,marginBottom:8}}>
                  Arraste a planilha aqui
                </div>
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

          {/* FILTROS */}
          <div style={{background:"#fff",borderRadius:12,padding:"12px 18px",
                       marginBottom:20,display:"flex",gap:12,flexWrap:"wrap",alignItems:"center",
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
              <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Status</span>
              {["Todos",...STATUS_LIST].map(s=>(
                <Pill key={s} label={s} active={fStatus===s} onClick={()=>setFStatus(s)}/>
              ))}
            </div>
            <div style={{width:1,height:22,background:"#E2E8F0"}}/>
            <div style={{display:"flex",gap:5,alignItems:"center",flexWrap:"wrap"}}>
              <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Tipo</span>
              {["Todos",...TIPO_LIST].map(t=>(
                <Pill key={t} label={t} active={fTipo===t} onClick={()=>setFTipo(t)}/>
              ))}
            </div>
            <span style={{marginLeft:"auto",fontSize:12,color:"#94A3B8",whiteSpace:"nowrap"}}>
              {filtrado.length} CRs · {grupos.length} grupos
            </span>
          </div>

          {/* CARDS */}
          <div style={{display:"grid",gridTemplateColumns:`repeat(${1+cardsTipo.length},1fr)`,
                       gap:14,marginBottom:22}}>

            {/* Card Geral */}
            {(() => {
              const conc = cardGeral.por.find(p=>p.s==="Concluído")?.n||0;
              const pctC = cardGeral.total>0?Math.round(conc/cardGeral.total*100):0;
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
                                        borderLeft:`4px solid ${DARK}`,
                                        boxShadow:"0 1px 4px rgba(0,0,0,.07)"}}>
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

          {/* TABELA */}
          <div style={{background:"#fff",borderRadius:14,overflow:"hidden",
                       boxShadow:"0 1px 4px rgba(0,0,0,.07)"}}>
            {/* Cabeçalho da seção */}
            <div style={{background:DARK2,padding:"12px 20px",display:"flex",
                         justifyContent:"space-between",alignItems:"center"}}>
              <span style={{fontSize:12,fontWeight:700,color:"#fff",letterSpacing:".06em",
                            textTransform:"uppercase"}}>Detalhamento por Grupo Cliente</span>
              {nNAs > 0 && (
                <span style={{fontSize:11,background:"rgba(255,255,255,.1)",color:"rgba(255,255,255,.6)",
                              padding:"2px 10px",borderRadius:99}}>{nNAs} N/A</span>
              )}
            </div>

            {grupos.length === 0 ? (
              <div style={{textAlign:"center",padding:"48px 0",color:"#94A3B8",fontSize:14}}>
                Nenhum CR encontrado.
              </div>
            ) : grupos.map(({g,crs},gi)=>(
              <div key={g} style={{borderBottom:gi<grupos.length-1?"1px solid #F1F4F8":"none"}}>
                {/* Linha do grupo */}
                <div style={{padding:"8px 20px",background:"#F8FAFC",
                             display:"flex",alignItems:"center",justifyContent:"space-between",
                             borderBottom:"1px solid #E2E8F0"}}>
                  <div style={{display:"flex",alignItems:"center",gap:10}}>
                    <span style={{fontSize:13,fontWeight:700,color:DARK}}>{g}</span>
                    <span style={{fontSize:11,color:"#94A3B8"}}>{crs.length} CR{crs.length!==1?"s":""}</span>
                  </div>
                  <div style={{display:"flex",gap:6}}>
                    {STATUS_LIST.map(s=>{
                      const n=crs.filter(c=>c.status===s).length;
                      if(!n) return null;
                      const sc=STATUS_COR[s];
                      return (
                        <span key={s} style={{fontSize:11,fontWeight:600,padding:"1px 8px",
                                              borderRadius:99,background:sc.bg,color:sc.text}}>
                          {n} {s}
                        </span>
                      );
                    })}
                  </div>
                </div>
                {/* Linhas de CR */}
                <table style={{width:"100%",borderCollapse:"collapse"}}>
                  {gi===0&&(
                    <thead>
                      <tr style={{background:DARK}}>
                        {["CR","Descrição","Tipo","Mês","Status"].map((h,i)=>(
                          <th key={h} style={{textAlign:i>1?"center":"left",padding:"9px 16px",
                                             fontSize:11,color:"rgba(255,255,255,.6)",fontWeight:600,
                                             whiteSpace:"nowrap",letterSpacing:".04em"}}>
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                  )}
                  <tbody>
                    {crs.map((cr,ci)=>{
                      const sc=STATUS_COR[cr.status]||STATUS_COR["N/A"];
                      return (
                        <tr key={ci}
                            onMouseEnter={e=>showTip(e,cr.info)}
                            onMouseMove={moveTip}
                            onMouseLeave={hideTip}
                            style={{background:ci%2===0?"#fff":"#FAFBFC",
                                    borderTop:"1px solid #F1F4F8",
                                    transition:"background .1s",cursor:cr.info?"help":"default"}}
                            onMouseOver={e=>{e.currentTarget.style.background="#EFF6FF";}}
                            onMouseOut={e=>{e.currentTarget.style.background=ci%2===0?"#fff":"#FAFBFC";}}>
                          <td style={{padding:"9px 16px",fontSize:12,color:"#64748B",
                                      fontFamily:"monospace",whiteSpace:"nowrap"}}>{cr.cr}</td>
                          <td style={{padding:"9px 16px",fontSize:12,color:DARK,maxWidth:380}}>
                            <span style={{display:"block",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>
                              {cr.descr}
                            </span>
                          </td>
                          <td style={{padding:"9px 16px",textAlign:"center",whiteSpace:"nowrap"}}>
                            <span style={{fontSize:11,fontWeight:600,padding:"2px 10px",borderRadius:99,
                                          background:"#F1F4F8",color:DARK}}>{cr.tipo}</span>
                          </td>
                          <td style={{padding:"9px 16px",textAlign:"center",fontSize:12,color:"#64748B",
                                      whiteSpace:"nowrap"}}>{cr.mes}</td>
                          <td style={{padding:"9px 16px",textAlign:"center",whiteSpace:"nowrap"}}>
                            <div style={{display:"inline-flex",alignItems:"center",gap:6}}>
                              <div style={{width:8,height:8,borderRadius:99,background:sc.dot,flexShrink:0}}/>
                              <span style={{fontSize:12,fontWeight:500,color:sc.text}}>{cr.status}</span>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            ))}
          </div>
        </>)}
        {/* ── ABA: POR GRUPO CLIENTE ─────────────────────────────────────── */}
        {arquivo && !loading && aba === "grupos" && (
          <div>
            {/* Filtros da aba grupos */}
            <div style={{background:"#fff",borderRadius:12,padding:"12px 18px",
                         marginBottom:20,display:"flex",gap:12,flexWrap:"wrap",alignItems:"center",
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
                <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Status</span>
                {["Todos",...STATUS_LIST].map(s=>(
                  <Pill key={s} label={s} active={fStatus===s} onClick={()=>setFStatus(s)}/>
                ))}
              </div>
              <div style={{width:1,height:22,background:"#E2E8F0"}}/>
              <div style={{display:"flex",gap:5,alignItems:"center",flexWrap:"wrap"}}>
                <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Tipo</span>
                {["Todos",...TIPO_LIST].map(t=>(
                  <Pill key={t} label={t} active={fTipo===t} onClick={()=>setFTipo(t)}/>
                ))}
              </div>
              <div style={{width:1,height:22,background:"#E2E8F0"}}/>
              <div style={{display:"flex",gap:5,alignItems:"center",flexWrap:"wrap"}}>
                <span style={{fontSize:11,fontWeight:600,color:"#94A3B8"}}>Farmer</span>
                {farmersDisp.map(f=>(
                  <Pill key={f} label={f} active={fFarmer===f} onClick={()=>setFFarmer(f)}/>
                ))}
              </div>
              <span style={{marginLeft:"auto",fontSize:12,color:"#94A3B8",whiteSpace:"nowrap"}}>
                {filtrado.length} CRs · {grupos.length} grupos
              </span>
            </div>

            {/* Tabela por grupo */}
            <div style={{background:"#fff",borderRadius:14,overflow:"hidden",
                         boxShadow:"0 1px 4px rgba(0,0,0,.07)"}}>
              <div style={{background:DARK2,padding:"12px 20px",display:"flex",
                           justifyContent:"space-between",alignItems:"center"}}>
                <span style={{fontSize:12,fontWeight:700,color:"#fff",letterSpacing:".06em",
                              textTransform:"uppercase"}}>Por Grupo Cliente</span>
                <span style={{fontSize:11,color:"rgba(255,255,255,.5)"}}>
                  Passe o cursor na linha para ver informações
                </span>
              </div>

              {grupos.length === 0 ? (
                <div style={{textAlign:"center",padding:"48px 0",color:"#94A3B8",fontSize:14}}>
                  Nenhum CR encontrado.
                </div>
              ) : grupos.map(({g, crs}, gi) => (
                <div key={g} style={{borderBottom: gi < grupos.length-1 ? "1px solid #F1F4F8" : "none"}}>
                  {/* Cabeçalho do grupo */}
                  <div style={{padding:"8px 20px",background:"#F8FAFC",
                               display:"flex",alignItems:"center",justifyContent:"space-between",
                               borderBottom:"1px solid #E2E8F0"}}>
                    <div style={{display:"flex",alignItems:"center",gap:10}}>
                      <span style={{fontSize:13,fontWeight:700,color:DARK}}>{g}</span>
                      <span style={{fontSize:11,color:"#94A3B8"}}>{crs.length} CR{crs.length!==1?"s":""}</span>
                    </div>
                    <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
                      {STATUS_LIST.map(s=>{
                        const n=crs.filter(c=>c.status===s).length;
                        if(!n) return null;
                        const sc=STATUS_COR[s];
                        return (
                          <span key={s} style={{fontSize:11,fontWeight:600,padding:"1px 8px",
                                                borderRadius:99,background:sc.bg,color:sc.text}}>
                            {n} {s}
                          </span>
                        );
                      })}
                    </div>
                  </div>

                  {/* Linhas */}
                  <table style={{width:"100%",borderCollapse:"collapse"}}>
                    {gi === 0 && (
                      <thead>
                        <tr style={{background:DARK}}>
                          {["CR","Descrição","Tipo de Negócio","Mês","Responsável Farmer","Status"].map((h,i)=>(
                            <th key={h} style={{textAlign:i>1?"center":"left",padding:"9px 16px",
                                               fontSize:11,color:"rgba(255,255,255,.6)",fontWeight:600,
                                               whiteSpace:"nowrap",letterSpacing:".04em"}}>
                              {h}
                            </th>
                          ))}
                        </tr>
                      </thead>
                    )}
                    <tbody>
                      {crs.map((cr, ci) => {
                        const sc = STATUS_COR[cr.status] || STATUS_COR["N/A"];
                        return (
                          <tr key={ci}
                              onMouseEnter={e=>showTip(e, cr.info)}
                              onMouseMove={moveTip}
                              onMouseLeave={hideTip}
                              style={{background:ci%2===0?"#fff":"#FAFBFC",
                                      borderTop:"1px solid #F1F4F8",
                                      transition:"background .1s",
                                      cursor:cr.info?"help":"default"}}
                              onMouseOver={e=>{e.currentTarget.style.background="#EFF6FF";}}
                              onMouseOut={e=>{e.currentTarget.style.background=ci%2===0?"#fff":"#FAFBFC";}}>
                            <td style={{padding:"9px 16px",fontSize:12,color:"#64748B",
                                        fontFamily:"monospace",whiteSpace:"nowrap"}}>{cr.cr}</td>
                            <td style={{padding:"9px 16px",fontSize:12,color:DARK,maxWidth:340}}>
                              <span style={{display:"block",overflow:"hidden",
                                           textOverflow:"ellipsis",whiteSpace:"nowrap"}}>
                                {cr.descr}
                              </span>
                            </td>
                            <td style={{padding:"9px 16px",textAlign:"center",whiteSpace:"nowrap"}}>
                              <span style={{fontSize:11,fontWeight:600,padding:"2px 10px",
                                            borderRadius:99,background:"#F1F4F8",color:DARK}}>
                                {cr.tipo}
                              </span>
                            </td>
                            <td style={{padding:"9px 16px",textAlign:"center",fontSize:12,
                                        color:"#64748B",whiteSpace:"nowrap"}}>{cr.mes}</td>
                            <td style={{padding:"9px 16px",textAlign:"center",whiteSpace:"nowrap"}}>
                              <span style={{fontSize:12,fontWeight:500,color:DARK}}>{cr.farmer||"—"}</span>
                            </td>
                            <td style={{padding:"9px 16px",textAlign:"center",whiteSpace:"nowrap"}}>
                              <div style={{display:"inline-flex",alignItems:"center",gap:6}}>
                                <div style={{width:8,height:8,borderRadius:99,
                                             background:sc.dot,flexShrink:0}}/>
                                <span style={{fontSize:12,fontWeight:500,color:sc.text}}>{cr.status}</span>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              ))}
            </div>
          </div>
        )}

      </div>
    </div>
  );
}
