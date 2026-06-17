import { useState, useCallback } from "react";
import * as XLSX from "xlsx";

// ─── ORDEM DOS MESES ─────────────────────────────────────────────────────────
const ORDEM_MES = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho",
                   "Agosto","Setembro","Outubro","Novembro","Dezembro"];

// ─── CONFIG DE STATUS ─────────────────────────────────────────────────────────
const STATUS_LIST = ["Concluído","Pendente Cliente","Pendente GPS","N/A"];

const STATUS_COR = {
  "Concluído":        { text:"#16A34A", bg:"#DCFCE7", border:"#BBF7D0" },
  "Pendente Cliente": { text:"#D97706", bg:"#FEF9C3", border:"#FDE68A" },
  "Pendente GPS":     { text:"#2563EB", bg:"#DBEAFE", border:"#BFDBFE" },
  "N/A":              { text:"#6B7280", bg:"#F3F4F6", border:"#E5E7EB" },
};

// ─── CONFIG DE TIPO ───────────────────────────────────────────────────────────
const TIPO_LIST = ["Reajuste","DT","Renovação"];
const TIPO_COR = {
  "Reajuste":  { text:"#7C3AED", bg:"#F5F3FF", border:"#DDD6FE" },
  "DT":        { text:"#D97706", bg:"#FFFBEB", border:"#FDE68A" },
  "Renovação": { text:"#0891B2", bg:"#ECFEFF", border:"#A5F3FC" },
};

// ─── PARSE EXCEL ──────────────────────────────────────────────────────────────
const parseExcel = file => new Promise((res, rej) => {
  const rd = new FileReader();
  rd.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: "array" });
      const nm = wb.SheetNames[0];
      res(XLSX.utils.sheet_to_json(wb.Sheets[nm], { defval: "" }));
    } catch (err) { rej(err); }
  };
  rd.onerror = rej;
  rd.readAsArrayBuffer(file);
});

// ─── PROCESSA LINHAS ──────────────────────────────────────────────────────────
const processRows = raw => {
  if (!raw?.length) return [];
  const keys = Object.keys(raw[0]);
  const find = (...kws) => keys.find(k =>
    kws.some(kw => k.toUpperCase().replace(/\s+/g," ").trim().includes(kw.toUpperCase()))
  ) || null;
  const get = (r, ...kws) => { const k = find(...kws); return k ? (r[k] ?? "") : ""; };

  return raw.map(r => {
    const mes        = (get(r,"Mês Vigência","MES")||"").toString().trim();
    const grupo      = (get(r,"Grupo Cliente")||"").toString().trim();
    const cr         = (get(r,"CR")||"").toString().trim();
    const descr      = (get(r,"DESCRI CR","DESCRI")||"").toString().trim();
    const tipo       = (get(r,"Tipo de Negócio","Tipo")||"").toString().trim() || "Reajuste";
    const statusRaw  = (get(r,"Status Real","Status")||"").toString().trim();
    const status     = statusRaw || "N/A";
    const info       = (get(r,"Informações")||"").toString().trim();

    if (!grupo || !cr) return null;
    return { mes, grupo, cr, descr, tipo, status, info };
  }).filter(Boolean);
};

// ─── DESIGN TOKENS ───────────────────────────────────────────────────────────
const T = {
  bg:      "#F8FAFC",
  surface: "#FFFFFF",
  border:  "#E2E8F0",
  text:    "#0F172A",
  muted:   "#64748B",
  faint:   "#94A3B8",
  accent:  "#2563EB",
};

// ─── COMPONENTES BASE ─────────────────────────────────────────────────────────
const Card = ({ children, style = {} }) => (
  <div style={{ background: T.surface, borderRadius: 12,
                border: `1px solid ${T.border}`, ...style }}>
    {children}
  </div>
);

const StatusPill = ({ status, size = 12 }) => {
  const c = STATUS_COR[status] || STATUS_COR["N/A"];
  return (
    <span style={{ fontSize: size, fontWeight: 600, padding: "3px 10px",
                   borderRadius: 99, background: c.bg, color: c.text,
                   border: `1px solid ${c.border}`, whiteSpace: "nowrap" }}>
      {status}
    </span>
  );
};

const TipoPill = ({ tipo }) => {
  const c = TIPO_COR[tipo] || { text: T.muted, bg: "#F1F5F9", border: T.border };
  return (
    <span style={{ fontSize: 11, fontWeight: 600, padding: "2px 8px",
                   borderRadius: 99, background: c.bg, color: c.text,
                   border: `1px solid ${c.border}`, whiteSpace: "nowrap" }}>
      {tipo}
    </span>
  );
};

const FilterBtn = ({ label, active, color = T.accent, onClick }) => (
  <button onClick={onClick} style={{
    padding: "5px 14px", borderRadius: 99, cursor: "pointer",
    fontFamily: "inherit", fontSize: 12, fontWeight: 500,
    border: `1.5px solid ${active ? color : T.border}`,
    background: active ? color : T.surface,
    color: active ? "#fff" : T.muted,
    transition: "all .15s"
  }}>{label}</button>
);

const Th = ({ children, center }) => (
  <th style={{ textAlign: center ? "center" : "left", padding: "9px 14px",
               fontSize: 11, color: T.faint, fontWeight: 600,
               background: "#F8FAFC", borderBottom: `1px solid ${T.border}`,
               whiteSpace: "nowrap", userSelect: "none" }}>
    {children}
  </th>
);

// ─── APP ──────────────────────────────────────────────────────────────────────
export default function PainelReajustes() {
  const [data,    setData]    = useState([]);
  const [arquivo, setArquivo] = useState(null);
  const [loading, setLoading] = useState(false);
  const [drag,    setDrag]    = useState(false);
  const [erro,    setErro]    = useState(null);

  // Filtros
  const [fMeses,  setFMeses]  = useState(new Set()); // vazio = todos
  const [fStatus, setFStatus] = useState("Todos");
  const [fTipo,   setFTipo]   = useState("Todos");
  const [busca,   setBusca]   = useState("");

  // Tooltip hover
  const [tooltip, setTooltip] = useState({ visible: false, text: "", x: 0, y: 0 });

  const carregar = useCallback(async file => {
    setLoading(true); setErro(null);
    try {
      setData(processRows(await parseExcel(file)));
      setArquivo(file.name);
    } catch { setErro("Erro ao ler o arquivo. Verifique se é um .xlsx válido."); }
    finally { setLoading(false); }
  }, []);

  // ── Meses disponíveis ────────────────────────────────────────────────────
  const mesesDisp = ORDEM_MES.filter(m => data.some(r => r.mes === m));

  const toggleMes = m => {
    setFMeses(prev => {
      const next = new Set(prev);
      if (next.has(m)) next.delete(m); else next.add(m);
      return next;
    });
  };
  const todosMeses = fMeses.size === 0;

  // ── Dados filtrados ──────────────────────────────────────────────────────
  const filtrado = data.filter(r => {
    if (!todosMeses && !fMeses.has(r.mes))           return false;
    if (fStatus !== "Todos" && r.status !== fStatus) return false;
    if (fTipo   !== "Todos" && r.tipo   !== fTipo)   return false;
    if (busca && !r.grupo.toUpperCase().includes(busca.toUpperCase()) &&
                 !r.cr.includes(busca) &&
                 !r.descr.toUpperCase().includes(busca.toUpperCase())) return false;
    return true;
  });

  // ── Cards por tipo ───────────────────────────────────────────────────────
  const dadosParaCards = todosMeses
    ? data
    : data.filter(r => fMeses.has(r.mes));

  const buildCardTipo = tipo => {
    const rows = dadosParaCards.filter(r => r.tipo === tipo);
    const total = rows.length;
    const porStatus = STATUS_LIST.map(s => ({
      status: s,
      qtd: rows.filter(r => r.status === s).length
    }));
    return { tipo, total, porStatus };
  };

  // Card "Geral" (todos os tipos)
  const buildCardGeral = () => {
    const rows = dadosParaCards;
    const total = rows.length;
    const porStatus = STATUS_LIST.map(s => ({
      status: s,
      qtd: rows.filter(r => r.status === s).length
    }));
    return { total, porStatus };
  };

  const geral = buildCardGeral();
  const cardsTipo = TIPO_LIST.map(buildCardTipo).filter(c => c.total > 0);

  // ── Grupos para tabela ────────────────────────────────────────────────────
  const grupos = (() => {
    const by = {};
    filtrado.forEach(r => {
      if (!by[r.grupo]) by[r.grupo] = [];
      by[r.grupo].push(r);
    });
    return Object.entries(by)
      .map(([grupo, crs]) => ({ grupo, crs }))
      .sort((a, b) => a.grupo.localeCompare(b.grupo));
  })();

  // ── Tooltip handlers ──────────────────────────────────────────────────────
  const showTip = (e, text) => {
    if (!text) return;
    setTooltip({ visible: true, text, x: e.clientX, y: e.clientY });
  };
  const moveTip = e => {
    if (tooltip.visible)
      setTooltip(prev => ({ ...prev, x: e.clientX, y: e.clientY }));
  };
  const hideTip = () => setTooltip(prev => ({ ...prev, visible: false }));

  // ─────────────────────────────────────────────────────────────────────────
  return (
    <div style={{ minHeight: "100vh", background: T.bg, color: T.text,
                  fontFamily: "system-ui,-apple-system,sans-serif" }}>

      {/* Tooltip global */}
      {tooltip.visible && tooltip.text && (
        <div style={{
          position: "fixed", zIndex: 9999, pointerEvents: "none",
          left: tooltip.x + 14, top: tooltip.y - 10,
          background: "#1E293B", color: "#F8FAFC",
          padding: "8px 12px", borderRadius: 8,
          fontSize: 12, maxWidth: 320, lineHeight: 1.5,
          boxShadow: "0 4px 16px rgba(0,0,0,.25)",
          whiteSpace: "pre-wrap", wordBreak: "break-word"
        }}>
          {tooltip.text}
        </div>
      )}

      {/* ── HEADER ──────────────────────────────────────────────────────────── */}
      <div style={{ background: T.surface, borderBottom: `1px solid ${T.border}`,
                    padding: "14px 28px", display: "flex", alignItems: "center",
                    justifyContent: "space-between", flexWrap: "wrap", gap: 12 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 36, height: 36, borderRadius: 10, background: T.accent,
                        display: "flex", alignItems: "center", justifyContent: "center",
                        color: "#fff", fontSize: 17, fontWeight: 700 }}>R</div>
          <div>
            <div style={{ fontSize: 16, fontWeight: 700 }}>Controle de Reajustes 2026</div>
            <div style={{ fontSize: 11, color: T.faint }}>Visão gerencial consolidada</div>
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          {arquivo && (
            <span style={{ fontSize: 11, color: T.muted, background: "#F1F5F9",
                           border: `1px solid ${T.border}`, padding: "4px 10px", borderRadius: 8 }}>
              📄 {arquivo}
            </span>
          )}
          <label style={{ cursor: "pointer" }}>
            <input type="file" accept=".xlsx,.xls"
                   onChange={e => { const f = e.target.files[0]; if (f) carregar(f); }}
                   style={{ display: "none" }} />
            <div style={{ padding: "7px 16px", borderRadius: 8,
                          border: `1.5px solid ${T.accent}`,
                          color: T.accent, fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
              {arquivo ? "Trocar planilha" : "Carregar planilha"}
            </div>
          </label>
        </div>
      </div>

      <div style={{ padding: "24px 28px" }}>

        {/* ── DROP ZONE ─────────────────────────────────────────────────────── */}
        {!arquivo && !loading && (
          <div onDragOver={e => { e.preventDefault(); setDrag(true); }}
               onDragLeave={() => setDrag(false)}
               onDrop={e => { e.preventDefault(); setDrag(false);
                              const f = e.dataTransfer.files[0]; if (f) carregar(f); }}>
            <label style={{ cursor: "pointer", display: "block" }}>
              <input type="file" accept=".xlsx,.xls"
                     onChange={e => { const f = e.target.files[0]; if (f) carregar(f); }}
                     style={{ display: "none" }} />
              <Card style={{ border: `2px dashed ${drag ? T.accent : T.border}`,
                             background: drag ? "#EFF6FF" : T.surface,
                             padding: "60px 40px", textAlign: "center", transition: "all .2s" }}>
                <div style={{ fontSize: 42, marginBottom: 16 }}>📊</div>
                <div style={{ fontSize: 17, fontWeight: 600, marginBottom: 8 }}>
                  Arraste a planilha aqui
                </div>
                <div style={{ fontSize: 13, color: T.muted, marginBottom: 24 }}>
                  Ou clique para selecionar o arquivo
                </div>

                {/* Passo a passo */}
                <div style={{ display: "inline-flex", flexDirection: "column", gap: 10,
                              textAlign: "left", background: "#F8FAFC",
                              border: `1px solid ${T.border}`, borderRadius: 10,
                              padding: "16px 20px", maxWidth: 400 }}>
                  <div style={{ fontSize: 11, fontWeight: 700, color: T.faint,
                                textTransform: "uppercase", letterSpacing: ".06em",
                                marginBottom: 2 }}>
                    Como acessar a planilha
                  </div>
                  {[
                    { n: "1", texto: "Acesse o SharePoint da empresa" },
                    { n: "2", texto: <>Localize o arquivo <strong>Reajustes_Contratos_2026_Gerencial.xlsx</strong></> },
                    { n: "3", texto: "Baixe o arquivo para o seu computador" },
                    { n: "4", texto: "Arraste aqui ou clique para selecionar" },
                  ].map(({ n, texto }) => (
                    <div key={n} style={{ display: "flex", alignItems: "flex-start", gap: 10 }}>
                      <div style={{ width: 20, height: 20, borderRadius: 99, background: T.accent,
                                    color: "#fff", fontSize: 11, fontWeight: 700, flexShrink: 0,
                                    display: "flex", alignItems: "center", justifyContent: "center" }}>
                        {n}
                      </div>
                      <span style={{ fontSize: 12, color: T.muted, lineHeight: 1.5, paddingTop: 2 }}>
                        {texto}
                      </span>
                    </div>
                  ))}
                </div>
              </Card>
            </label>
          </div>
        )}

        {loading && (
          <Card style={{ padding: "60px 0", textAlign: "center" }}>
            <div style={{ fontSize: 15, color: T.accent }}>Lendo planilha...</div>
          </Card>
        )}
        {erro && (
          <Card style={{ padding: "14px 18px", border: "1px solid #FECACA", background: "#FEF2F2" }}>
            <span style={{ color: "#DC2626", fontSize: 13 }}>{erro}</span>
          </Card>
        )}

        {/* ── CONTEÚDO PRINCIPAL ────────────────────────────────────────────── */}
        {arquivo && !loading && (
          <>
            {/* ── FILTROS ───────────────────────────────────────────────────── */}
            <Card style={{ padding: "14px 18px", marginBottom: 24 }}>
              <div style={{ display: "flex", gap: 16, flexWrap: "wrap", alignItems: "center" }}>

                {/* Busca */}
                <input
                  value={busca} onChange={e => setBusca(e.target.value)}
                  placeholder="Buscar cliente, CR ou descrição..."
                  style={{ padding: "6px 12px", borderRadius: 8, border: `1px solid ${T.border}`,
                           fontSize: 12, color: T.text, background: T.surface, outline: "none",
                           width: 240, fontFamily: "inherit" }}
                />

                <div style={{ width: 1, height: 24, background: T.border }} />

                {/* Mês — seleção múltipla */}
                <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
                  <span style={{ fontSize: 11, fontWeight: 600, color: T.faint }}>Mês</span>
                  <FilterBtn label="Todos" active={todosMeses}
                             color={T.accent} onClick={() => setFMeses(new Set())} />
                  {mesesDisp.map(m => (
                    <FilterBtn key={m} label={m} active={fMeses.has(m)}
                               color={T.accent} onClick={() => toggleMes(m)} />
                  ))}
                </div>

                <div style={{ width: 1, height: 24, background: T.border }} />

                {/* Status */}
                <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
                  <span style={{ fontSize: 11, fontWeight: 600, color: T.faint }}>Status</span>
                  {["Todos", ...STATUS_LIST].map(s => (
                    <FilterBtn key={s} label={s} active={fStatus === s}
                               color={STATUS_COR[s]?.text || T.accent}
                               onClick={() => setFStatus(s)} />
                  ))}
                </div>

                <div style={{ width: 1, height: 24, background: T.border }} />

                {/* Tipo */}
                <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
                  <span style={{ fontSize: 11, fontWeight: 600, color: T.faint }}>Tipo</span>
                  {["Todos", ...TIPO_LIST].map(t => (
                    <FilterBtn key={t} label={t} active={fTipo === t}
                               color={TIPO_COR[t]?.text || T.accent}
                               onClick={() => setFTipo(t)} />
                  ))}
                </div>

                <span style={{ marginLeft: "auto", fontSize: 12, color: T.faint }}>
                  {filtrado.length} CRs · {grupos.length} grupos
                </span>
              </div>
            </Card>

            {/* ── CARDS DE VISÃO GERAL ──────────────────────────────────────── */}
            <div style={{ marginBottom: 8 }}>
              <div style={{ fontSize: 11, fontWeight: 600, letterSpacing: ".08em",
                            textTransform: "uppercase", color: T.faint, marginBottom: 14 }}>
                Visão geral {!todosMeses ? `— ${[...fMeses].join(", ")}` : "— Todos os meses"}
              </div>

              <div style={{ display: "grid",
                            gridTemplateColumns: `repeat(${1 + cardsTipo.length}, 1fr)`,
                            gap: 12, marginBottom: 28 }}>

                {/* Card Geral */}
                <Card style={{ padding: "18px 20px", borderTop: `3px solid ${T.accent}` }}>
                  <div style={{ display: "flex", justifyContent: "space-between",
                                alignItems: "flex-start", marginBottom: 16 }}>
                    <div>
                      <div style={{ fontSize: 11, color: T.faint, marginBottom: 4 }}>Total geral</div>
                      <div style={{ fontSize: 28, fontWeight: 700, color: T.accent }}>{geral.total}</div>
                      <div style={{ fontSize: 11, color: T.faint }}>CRs no período</div>
                    </div>
                    <div style={{ fontSize: 24 }}>📋</div>
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                    {geral.porStatus.map(({ status, qtd }) => {
                      const c = STATUS_COR[status];
                      const pct = geral.total > 0 ? Math.round(qtd / geral.total * 100) : 0;
                      return (
                        <div key={status} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                          <div style={{ width: 8, height: 8, borderRadius: 99,
                                        background: c.text, flexShrink: 0 }} />
                          <span style={{ fontSize: 12, color: T.muted, flex: 1 }}>{status}</span>
                          <span style={{ fontSize: 13, fontWeight: 700, color: c.text,
                                         minWidth: 24, textAlign: "right" }}>{qtd}</span>
                          <div style={{ width: 60, height: 5, background: "#F1F5F9",
                                        borderRadius: 99, overflow: "hidden" }}>
                            <div style={{ width: `${pct}%`, height: "100%",
                                          background: c.text, borderRadius: 99 }} />
                          </div>
                          <span style={{ fontSize: 10, color: T.faint, minWidth: 28,
                                          textAlign: "right" }}>{pct}%</span>
                        </div>
                      );
                    })}
                  </div>
                </Card>

                {/* Cards por Tipo */}
                {cardsTipo.map(({ tipo, total, porStatus }) => {
                  const c = TIPO_COR[tipo] || { text: T.muted, bg: "#F1F5F9" };
                  const conc = porStatus.find(s => s.status === "Concluído")?.qtd || 0;
                  const pctConc = total > 0 ? Math.round(conc / total * 100) : 0;
                  return (
                    <Card key={tipo} style={{ padding: "18px 20px",
                                              borderTop: `3px solid ${c.text}` }}>
                      <div style={{ display: "flex", justifyContent: "space-between",
                                    alignItems: "flex-start", marginBottom: 16 }}>
                        <div>
                          <div style={{ fontSize: 11, color: T.faint, marginBottom: 4 }}>{tipo}</div>
                          <div style={{ fontSize: 28, fontWeight: 700, color: c.text }}>{total}</div>
                          <div style={{ fontSize: 11, color: T.faint }}>
                            {pctConc}% concluído
                          </div>
                        </div>
                        <TipoPill tipo={tipo} />
                      </div>
                      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                        {porStatus.map(({ status, qtd }) => {
                          const sc = STATUS_COR[status];
                          const p = total > 0 ? Math.round(qtd / total * 100) : 0;
                          return (
                            <div key={status} style={{ display: "flex", alignItems: "center", gap: 8 }}>
                              <div style={{ width: 8, height: 8, borderRadius: 99,
                                            background: sc.text, flexShrink: 0 }} />
                              <span style={{ fontSize: 12, color: T.muted, flex: 1 }}>{status}</span>
                              <span style={{ fontSize: 13, fontWeight: 700, color: sc.text,
                                             minWidth: 24, textAlign: "right" }}>{qtd}</span>
                              <div style={{ width: 60, height: 5, background: "#F1F5F9",
                                            borderRadius: 99, overflow: "hidden" }}>
                                <div style={{ width: `${p}%`, height: "100%",
                                              background: sc.text, borderRadius: 99 }} />
                              </div>
                              <span style={{ fontSize: 10, color: T.faint, minWidth: 28,
                                              textAlign: "right" }}>{p}%</span>
                            </div>
                          );
                        })}
                      </div>
                    </Card>
                  );
                })}
              </div>
            </div>

            {/* ── TABELA DETALHAMENTO ───────────────────────────────────────── */}
            <div style={{ fontSize: 11, fontWeight: 600, letterSpacing: ".08em",
                          textTransform: "uppercase", color: T.faint, marginBottom: 14 }}>
              Detalhamento por grupo cliente
            </div>

            <Card style={{ overflow: "hidden" }}>
              {grupos.length === 0 ? (
                <div style={{ textAlign: "center", padding: "48px 0", color: T.faint, fontSize: 14 }}>
                  Nenhum CR encontrado com os filtros aplicados.
                </div>
              ) : (
                grupos.map(({ grupo, crs }, gi) => (
                  <div key={grupo}
                       style={{ borderBottom: gi < grupos.length - 1
                                  ? `1px solid ${T.border}` : "none" }}>

                    {/* Cabeçalho do grupo */}
                    <div style={{ padding: "10px 16px", background: "#F8FAFC",
                                  borderBottom: `1px solid ${T.border}`,
                                  display: "flex", alignItems: "center",
                                  justifyContent: "space-between" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                        <span style={{ fontSize: 13, fontWeight: 700 }}>{grupo}</span>
                        <span style={{ fontSize: 11, color: T.faint }}>
                          {crs.length} CR{crs.length !== 1 ? "s" : ""}
                        </span>
                      </div>
                      {/* Mini contagem de status */}
                      <div style={{ display: "flex", gap: 8 }}>
                        {STATUS_LIST.map(s => {
                          const n = crs.filter(c => c.status === s).length;
                          if (!n) return null;
                          const sc = STATUS_COR[s];
                          return (
                            <span key={s} style={{ fontSize: 11, fontWeight: 600,
                                                   padding: "1px 8px", borderRadius: 99,
                                                   background: sc.bg, color: sc.text,
                                                   border: `1px solid ${sc.border}` }}>
                              {n} {s}
                            </span>
                          );
                        })}
                      </div>
                    </div>

                    {/* Linhas de CR */}
                    <table style={{ width: "100%", borderCollapse: "collapse" }}>
                      {gi === 0 && (
                        <thead>
                          <tr>
                            <Th>CR</Th>
                            <Th>Descrição</Th>
                            <Th center>Tipo</Th>
                            <Th center>Mês</Th>
                            <Th center>Status</Th>
                          </tr>
                        </thead>
                      )}
                      <tbody>
                        {crs.map((cr, ci) => (
                          <tr key={ci}
                              onMouseEnter={e => showTip(e, cr.info)}
                              onMouseMove={moveTip}
                              onMouseLeave={hideTip}
                              style={{
                                background: ci % 2 === 0 ? T.surface : "#F8FAFC",
                                borderTop: `1px solid ${T.border}`,
                                cursor: cr.info ? "default" : "default",
                                transition: "background .1s"
                              }}
                              onMouseOver={e => {
                                e.currentTarget.style.background = "#EFF6FF";
                              }}
                              onMouseOut={e => {
                                e.currentTarget.style.background =
                                  ci % 2 === 0 ? T.surface : "#F8FAFC";
                              }}>
                            <td style={{ padding: "9px 14px", fontSize: 12,
                                         color: T.muted, fontFamily: "monospace",
                                         whiteSpace: "nowrap", minWidth: 70 }}>
                              {cr.cr}
                            </td>
                            <td style={{ padding: "9px 14px", fontSize: 12,
                                         color: T.text, maxWidth: 420 }}>
                              <span style={{ display: "block", overflow: "hidden",
                                             textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                                {cr.descr}
                              </span>
                            </td>
                            <td style={{ padding: "9px 14px", textAlign: "center",
                                         whiteSpace: "nowrap" }}>
                              <TipoPill tipo={cr.tipo} />
                            </td>
                            <td style={{ padding: "9px 14px", textAlign: "center",
                                         fontSize: 12, color: T.muted, whiteSpace: "nowrap" }}>
                              {cr.mes}
                            </td>
                            <td style={{ padding: "9px 14px", textAlign: "center",
                                         whiteSpace: "nowrap" }}>
                              <StatusPill status={cr.status} />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                ))
              )}
            </Card>
          </>
        )}
      </div>
    </div>
  );
}
