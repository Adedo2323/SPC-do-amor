import React, { useState, useEffect, useMemo } from "react";
import { Folder, Plus, Users, Home, Download, Upload, ChevronLeft, MapPin, FileText, UserPlus, Briefcase, Check, Radio, X, Ban, AlertTriangle, DollarSign, UserCheck, Database, Trash2, RotateCcw, Pencil, LogOut, Lock } from "lucide-react";
import * as XLSX from "xlsx";
import { supabase } from "./supabase";
import { fetchAll, persist, clearAll, replaceAll, subscribeAll } from "./db";

/* =====================================================================
   SPC do Amor — Controle de Operações
   ---------------------------------------------------------------------
   ROADMAP / próximas integrações (sugestões para versões futuras):
   - Gerar automaticamente a "Solicitação de Pagamento" (texto pronto
     pro cliente) a partir dos dados da operação + dados bancários.
   - Cadastro de equipamentos pela funcionária Bianca (controle de
     estoque / disponibilidade dos equipamentos).
   - Dados bancários da agência cadastráveis (Banco Inter, ag, conta,
     PIX CNPJ, favorecido) para reaproveitar na Solicitação.
   - Login / responsáveis com perfil, para auditoria mais forte.
   ===================================================================== */

/* ---------- paleta (dossiê) ---------- */
const C = {
  paper: "#EFEBE1", card: "#FBF9F4", ink: "#1E1C18", muted: "#7A7468",
  line: "#E0DACB", primary: "#15302B", amber: "#C2842A", amberSoft: "#F3E4C8",
  green: "#1E7A46", greenSoft: "#DCEEDF", rust: "#A8501F", rustSoft: "#F2E0D2", slate: "#3A4A47"
};
const mono = "ui-monospace, SFMono-Regular, Menlo, monospace";
const sans = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif";

/* ---------- storage: agora tudo no Supabase (ver supabase.js e db.js) ---------- */
const hasWindow = typeof window !== "undefined";

function baixarArquivo(nome, blob) {
  if (!hasWindow) return;
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nome;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.URL.revokeObjectURL(url);
}
function baixarJson(nome, data) {
  baixarArquivo(nome, new Blob([JSON.stringify(data, null, 2)], { type: "application/json;charset=utf-8" }));
}
function baixarXlsx(wb, nome) {
  try {
    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    baixarArquivo(nome, new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  } catch (e) {
    XLSX.writeFile(wb, nome);
  }
}

/* ---------- helpers ---------- */
const uid = () => Math.random().toString(36).slice(2, 9);
const brl = (n) => (Number(n) || 0).toLocaleString("pt-BR", { style: "currency", currency: "BRL" });
const firstName = (f) => (f || "").trim().split(/\s+/)[0] || "";
function horas(i, t) { if (!i || !t) return null; const [h1, m1] = i.split(":").map(Number), [h2, m2] = t.split(":").map(Number); let d = (h2 * 60 + m2) - (h1 * 60 + m1); if (d < 0) d += 1440; return d / 60; }
const fmtDate = (s) => { if (!s) return "—"; const [y, m, d] = s.split("-"); return `${d}/${m}/${y}`; };
const agora = () => { const d = new Date(); const p = (n) => String(n).padStart(2, "0"); return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`; };
const ativo = (x) => !x.anulado; // helper de filtro
// soma N dias a uma data ISO (yyyy-mm-dd) e devolve ISO
const addDias = (iso, n) => { if (!iso) return ""; const [y, m, d] = iso.split("-").map(Number); const dt = new Date(y, m - 1, d); dt.setDate(dt.getDate() + n); const p = (x) => String(x).padStart(2, "0"); return `${dt.getFullYear()}-${p(dt.getMonth() + 1)}-${p(dt.getDate())}`; };
// gera os slots de diária (dias vazios) para uma operação recém-criada
function gerarSlots(opId, inicio, n, cidade) {
  const slots = [];
  for (let i = 0; i < (Number(n) || 0); i++) {
    slots.push({ id: uid(), opId, data: addDias(inicio, i), dia: i + 1, adicional: false, participacoes: [], anulado: false });
  }
  return slots;
}
// cria uma participação de detetive (diária = padrão do detetive)
function novaPart(d) {
  return { id: uid(), detId: d.id, detetive: d.nome, diaria: Number(d.diariaPadrao) || 0, diariaPadrao: Number(d.diariaPadrao) || 0, repassePago: false, extras: [] };
}

/* ---------- seed (exemplos — remover na versão final de produção) ---------- */
const SEED_DET = [
  { id: "d1", nome: "Kleidiomar", funcao: "Campo / Goiânia", diariaPadrao: 350, anulado: false },
  { id: "d2", nome: "Gilberto", funcao: "Investigador de campo", diariaPadrao: 300, anulado: false },
  { id: "d3", nome: "Roberta", funcao: "Fotografia / campo", diariaPadrao: 280, anulado: false },
  { id: "d4", nome: "Carlos", funcao: "Campo / viagens", diariaPadrao: 1000, anulado: false },
];
const SEED_OP = [
  {
    id: "o1", nome: "Cristovia", cliente: "Cristovia Paes de Souza", celular: "", cidade: "Goiânia", alvo: "Wanilde",
    status: "Concluída", inicio: "2025-01-28", investigacao: 6000, diasContratados: 4,
    equipamentos: [{ id: "e1", descricao: "Rastreador tag (4 dias bateria) + app", valor: 950, data: "2025-01-21", anulado: false }],
    extrasCliente: [],
    detetives: ["d1"],
    entradaPct: 70, dataEntrada: "2025-01-21", entradaPaga: true, dataRestante: "2025-01-25", restantePago: false,
    anulado: false
  },
  {
    id: "o2", nome: "Operação Mesa", cliente: "Cliente A", celular: "", cidade: "Santo André – SP",
    alvo: "alvo X", status: "Ativa", inicio: "2026-06-10", investigacao: 2750, diasContratados: 3,
    equipamentos: [{ id: "e2", descricao: "Rastreador GPS", valor: 250, data: "2026-06-10", anulado: false }],
    extrasCliente: [],
    detetives: ["d2", "d3"],
    entradaPct: 50, dataEntrada: "2026-06-10", entradaPaga: true, dataRestante: "2026-06-20", restantePago: false,
    anulado: false
  },
];
const SEED_LAN = [
  { id: "l1", opId: "o1", data: "2025-01-28", dia: 1, adicional: false, anulado: false, participacoes: [{ id: "p1", detId: "d1", detetive: "Kleidiomar", diaria: 350, diariaPadrao: 350, repassePago: true, extras: [] }] },
  { id: "l2", opId: "o1", data: "2025-01-29", dia: 2, adicional: false, anulado: false, participacoes: [{ id: "p2", detId: "d1", detetive: "Kleidiomar", diaria: 350, diariaPadrao: 350, repassePago: true, extras: [] }] },
  { id: "l3", opId: "o1", data: "2025-01-30", dia: 3, adicional: false, anulado: false, participacoes: [{ id: "p3", detId: "d1", detetive: "Kleidiomar", diaria: 350, diariaPadrao: 350, repassePago: false, extras: [{ id: "x1", descricao: "Estacionamento", valor: 40, justificativa: "Shopping onde alvo estava" }] }] },
  { id: "l4", opId: "o1", data: "2025-01-31", dia: 4, adicional: false, anulado: false, participacoes: [{ id: "p4", detId: "d1", detetive: "Kleidiomar", diaria: 350, diariaPadrao: 350, repassePago: false, extras: [] }] },
  { id: "l5", opId: "o2", data: "2026-06-10", dia: 1, adicional: false, anulado: false, participacoes: [{ id: "p5", detId: "d2", detetive: "Gilberto", diaria: 300, diariaPadrao: 300, repassePago: false, extras: [] }] },
  { id: "l6", opId: "o2", data: "2026-06-11", dia: 2, adicional: false, anulado: false, participacoes: [{ id: "p6", detId: "d2", detetive: "Gilberto", diaria: 300, diariaPadrao: 300, repassePago: false, extras: [] }] },
  { id: "l7", opId: "o2", data: "2026-06-12", dia: 3, adicional: false, anulado: false, participacoes: [{ id: "p7", detId: "d3", detetive: "Roberta", diaria: 280, diariaPadrao: 280, repassePago: false, extras: [] }] },
];

/* ---------- derivações ----------
   Regra geral: itens anulados NÃO entram em nenhum cálculo financeiro,
   mas continuam guardados no registro (auditoria).
   ---------------------------------------------------------------- */
// Receita do cliente
const equipTotal = (o) => (o.equipamentos || []).filter(ativo).reduce((s, e) => s + (Number(e.valor) || 0), 0);
const extrasClienteTotal = (o) => (o.extrasCliente || []).filter(ativo).reduce((s, e) => s + (Number(e.valor) || 0), 0);
const opFaturamento = (o) => equipTotal(o) + (Number(o.investigacao) || 0) + extrasClienteTotal(o);
const opEntrada = (o) => opFaturamento(o) * ((Number(o.entradaPct) || 0) / 100);
const opRestante = (o) => opFaturamento(o) - opEntrada(o);
const opRecebido = (o) => (o.entradaPaga ? opEntrada(o) : 0) + (o.restantePago ? opRestante(o) : 0);

// Extras de uma participação (custo do detetive, adicionados depois)
const partExtrasTotal = (p) => (p.extras || []).reduce((s, e) => s + (Number(e.valor) || 0), 0);
// Custo de uma participação = diária + extras
const partCusto = (p) => (Number(p.diaria) || 0) + partExtrasTotal(p);
// Participações ativas de um dia
const partsAtivas = (l) => (l.participacoes || []).filter(ativo);
// Custo de um dia = soma das participações ativas
const lanCusto = (l) => partsAtivas(l).reduce((s, p) => s + partCusto(p), 0);
const lanExtrasTotal = (l) => partsAtivas(l).reduce((s, p) => s + partExtrasTotal(p), 0);
// um dia está "preenchido" se tem ao menos uma participação
const lanPreenchido = (l) => partsAtivas(l).length > 0;

// Custo total de uma operação (dias ativos)
const opCusto = (o, lans) => lans.filter(l => l.opId === o.id && ativo(l)).reduce((s, l) => s + lanCusto(l), 0);
// Quanto já foi repassado (participações marcadas como pagas)
const opRepassado = (o, lans) => lans.filter(l => l.opId === o.id && ativo(l)).reduce((s, l) => s + partsAtivas(l).filter(p => p.repassePago).reduce((ss, p) => ss + partCusto(p), 0), 0);
// Quanto falta repassar
const opAReceberDet = (o, lans) => opCusto(o, lans) - opRepassado(o, lans);

const opLucro = (o, lans) => opFaturamento(o) - opCusto(o, lans);

// todas as participações ativas de um detetive (em dias ativos), opcionalmente filtradas por operação
function partsDoDetetive(dId, lans, opId) {
  return lans.filter(l => ativo(l) && (!opId || l.opId === opId))
    .flatMap(l => partsAtivas(l).filter(p => p.detId === dId).map(p => ({ ...p, _opId: l.opId })));
}
const custoDetetive = (dId, lans, opId) => partsDoDetetive(dId, lans, opId).reduce((s, p) => s + partCusto(p), 0);
const repassadoDetetive = (dId, lans, opId) => partsDoDetetive(dId, lans, opId).filter(p => p.repassePago).reduce((s, p) => s + partCusto(p), 0);

/* ===================================================================== */
export default function App() {
  const [session, setSession] = useState(undefined); // undefined = verificando
  const [det, setDet] = useState([]); const [ops, setOps] = useState([]); const [lans, setLans] = useState([]);
  const [ready, setReady] = useState(false); const [screen, setScreen] = useState("painel"); const [selId, setSelId] = useState(null); const [selDetId, setSelDetId] = useState(null); const [detBack, setDetBack] = useState("detetives");

  // sessão de login
  useEffect(() => {
    supabase.auth.getSession().then(({ data }) => setSession(data.session));
    const { data: sub } = supabase.auth.onAuthStateChange((_e, s) => setSession(s));
    return () => sub.subscription.unsubscribe();
  }, []);

  // carrega do banco quando logado + escuta mudanças em tempo real
  useEffect(() => {
    if (!session) { setReady(false); return; }
    let unsub = null, vivo = true;
    const aplicar = (r) => { if (!vivo) return; setDet((r.det || []).map(x => ({ anulado: false, ...x }))); setOps((r.ops || []).map(migraOp)); setLans((r.lans || []).map(migraLan)); };
    (async () => {
      try { aplicar(await fetchAll()); } catch (e) { console.error("Erro ao carregar:", e); }
      finally { if (vivo) setReady(true); }
      try { unsub = subscribeAll(async () => { try { aplicar(await fetchAll()); } catch (e) { console.error(e); } }); } catch (e) { console.error(e); }
    })();
    return () => { vivo = false; if (unsub) unsub(); };
  }, [session]);

  const upd = {
    ops: (v) => { setOps(v); persist("spc_ops", v); },
    lans: (v) => { setLans(v); persist("spc_lan", v); },
    det: (v) => { setDet(v); persist("spc_det", v); },
    op: (id, patch) => { const v = ops.map(o => o.id === id ? { ...o, ...patch } : o); setOps(v); persist("spc_ops", v); },
  };
  const sel = ops.find(o => o.id === selId);
  const selDet = det.find(d => d.id === selDetId);

  // anular uma operação => anula em cascata equipamentos, extras do cliente e lançamentos
  function anularOperacao(opId, meta) {
    const vOps = ops.map(o => o.id === opId ? {
      ...o, anulado: true, anulacao: meta,
      equipamentos: (o.equipamentos || []).map(e => e.anulado ? e : { ...e, anulado: true, anulacao: { ...meta, cascata: true } }),
      extrasCliente: (o.extrasCliente || []).map(e => e.anulado ? e : { ...e, anulado: true, anulacao: { ...meta, cascata: true } }),
    } : o);
    const vLans = lans.map(l => (l.opId === opId && !l.anulado) ? { ...l, anulado: true, anulacao: { ...meta, cascata: true } } : l);
    setOps(vOps); persist("spc_ops", vOps); setLans(vLans); persist("spc_lan", vLans);
  }

  const totals = useMemo(() => {
    const opsAtivas = ops.filter(ativo);
    const fat = opsAtivas.reduce((s, o) => s + opFaturamento(o), 0);
    const rec = opsAtivas.reduce((s, o) => s + opRecebido(o), 0);
    const cus = opsAtivas.reduce((s, o) => s + opCusto(o, lans), 0);
    const repassado = opsAtivas.reduce((s, o) => s + opRepassado(o, lans), 0);
    return { fat, rec, areceber: fat - rec, lucro: fat - cus, custo: cus, aRepassar: cus - repassado, ativas: opsAtivas.filter(o => o.status === "Ativa").length };
  }, [ops, lans]);

  function carregarExemplos() {
    if (ops.length || det.length || lans.length) {
      const ok = window.confirm("Isso vai substituir os dados atuais pelos dados de exemplo. Continuar?");
      if (!ok) return;
    }
    const d = SEED_DET.map(x => ({ ...x }));
    const o = SEED_OP.map(x => ({ ...x, equipamentos: (x.equipamentos || []).map(e => ({ ...e })), extrasCliente: (x.extrasCliente || []).map(e => ({ ...e })) }));
    const l = SEED_LAN.map(x => ({ ...x, participacoes: (x.participacoes || []).map(p => ({ ...p, extras: (p.extras || []).map(e => ({ ...e })) })) }));
    setDet(d); setOps(o); setLans(l); replaceAll({ det: d, ops: o, lans: l }).catch((e) => { console.error(e); alert("Não consegui carregar os exemplos no banco."); }); setSelId(null); setSelDetId(null); setScreen("painel");
  }

  async function limparDados() {
    const ok = window.confirm("Tem certeza? Isso APAGA operações, detetives e lançamentos do banco — para TODOS os usuários. Baixe um backup antes.");
    if (!ok) return;
    try { await clearAll(); } catch (e) { console.error(e); alert("Não consegui limpar no banco."); return; }
    setDet([]); setOps([]); setLans([]); setSelId(null); setSelDetId(null); setScreen("painel");
  }

  function exportBackup() {
    baixarJson(`SPC_Backup_${new Date().toISOString().slice(0,10)}.json`, { versao: 2, exportadoEm: new Date().toISOString(), det, ops, lans });
  }

  async function importBackup(file) {
    if (!file) return;
    try {
      const txt = await file.text();
      const data = JSON.parse(txt);
      const nd = Array.isArray(data.det) ? data.det.map(x => ({ anulado: false, ...x })) : [];
      const no = Array.isArray(data.ops) ? data.ops.map(migraOp) : [];
      const nl = Array.isArray(data.lans) ? data.lans.map(migraLan) : [];
      const ok = window.confirm(`Importar backup com ${no.length} operação(ões), ${nd.length} detetive(s) e ${nl.length} dia(s)? Isso substitui os dados atuais do banco para todos os usuários.`);
      if (!ok) return;
      await replaceAll({ det: nd, ops: no, lans: nl }); setDet(nd); setOps(no); setLans(nl); setSelId(null); setSelDetId(null); setScreen("painel");
    } catch (e) {
      alert("Não consegui importar esse arquivo. Confirme se ele é um backup JSON exportado pelo app.");
    }
  }

  function exportXlsx() {
    const wb = XLSX.utils.book_new();
    const sit = (x) => x.anulado ? "ANULADA" : "Ativa";
    const just = (x) => x.anulado ? (x.anulacao?.justificativa || "") : "";
    const resp = (x) => x.anulado ? (x.anulacao?.responsavel || "") : "";
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ops.map(o => ({
      Operação: o.nome, Cliente: o.cliente, Cidade: o.cidade, Alvo: o.alvo, Status: o.status, Início: o.inicio,
      "Dias contratados": o.diasContratados || "", "Detetives designados": [...new Set(lans.filter(l => l.opId === o.id && ativo(l)).flatMap(l => partsAtivas(l).map(p => p.detId)).filter(Boolean))].map(id => det.find(d => d.id === id)?.nome).filter(Boolean).join(", "),
      "Equip (R$)": equipTotal(o), "Investigação (R$)": o.investigacao, "Extras cliente (R$)": extrasClienteTotal(o), "Faturamento (R$)": opFaturamento(o),
      "Entrada %": o.entradaPct, "Valor entrada": opEntrada(o), "Entrada paga": o.entradaPaga ? "Sim" : "Não",
      "Valor restante": opRestante(o), "Restante pago": o.restantePago ? "Sim" : "Não",
      Recebido: opRecebido(o), "A receber": opFaturamento(o) - opRecebido(o),
      "Custo detetives": opCusto(o, lans), "Repassado": opRepassado(o, lans), "A repassar": opAReceberDet(o, lans),
      Lucro: opLucro(o, lans), Situação: sit(o), Justificativa: just(o), "Anulada por": resp(o),
    }))), "Operações");
    const lanRows = [];
    lans.forEach(l => {
      const opNome = ops.find(o => o.id === l.opId)?.nome || "";
      const parts = l.participacoes || [];
      if (parts.length === 0) { lanRows.push({ Data: l.data, Operação: opNome, Detetive: "(vazio)", "Dia da op.": l.dia, "Dia adicional": l.adicional ? "Sim" : "Não", "Diária (R$)": "", "Extras (R$)": "", "Custo (R$)": "", "Repasse pago": "", Situação: sit(l), Justificativa: just(l) }); return; }
      parts.forEach(p => lanRows.push({
        Data: l.data, Operação: opNome, Detetive: p.detetive, "Dia da op.": l.dia, "Dia adicional": l.adicional ? "Sim" : "Não",
        "Diária (R$)": p.diaria, "Extras (R$)": partExtrasTotal(p), "Custo (R$)": partCusto(p),
        "Repasse pago": p.repassePago ? "Sim" : "Não",
        Situação: (l.anulado || p.anulado) ? "ANULADA" : "Ativa",
        Justificativa: l.anulado ? (l.anulacao?.justificativa || "") : (p.anulado ? (p.anulacao?.justificativa || "") : ""),
        "Diária alterada": p.alteracaoDiaria ? `${p.alteracaoDiaria.responsavel}: ${p.alteracaoDiaria.justificativa}` : "",
      }));
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(lanRows.length ? lanRows : [{ Data: "", Operação: "", Detetive: "" }]), "Dias / Detetives");
    const eqRows = []; ops.forEach(o => (o.equipamentos || []).forEach(e => eqRows.push({ Operação: o.nome, Equipamento: e.descricao, "Valor (R$)": e.valor, Data: e.data, Situação: sit(e), Justificativa: just(e) })));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(eqRows.length ? eqRows : [{ Operação: "", Equipamento: "", "Valor (R$)": "", Data: "", Situação: "", Justificativa: "" }]), "Equipamentos");
    const exRows = []; ops.forEach(o => (o.extrasCliente || []).forEach(e => exRows.push({ Operação: o.nome, Tipo: "Receita (cliente)", Descrição: e.descricao, "Valor (R$)": e.valor, Situação: sit(e), Justificativa: just(e) })));
    lans.forEach(l => (l.participacoes || []).forEach(p => (p.extras || []).forEach(e => exRows.push({
      Operação: ops.find(o => o.id === l.opId)?.nome || "", Tipo: `Custo (${p.detetive})`, Descrição: e.descricao, "Valor (R$)": e.valor,
      Situação: (l.anulado || p.anulado || e.anulado) ? "ANULADA" : "Ativa",
      Justificativa: l.anulado ? (l.anulacao?.justificativa || "") : (p.anulado ? (p.anulacao?.justificativa || "") : (e.justificativa || ""))
    }))));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(exRows.length ? exRows : [{ Operação: "", Tipo: "", Descrição: "", "Valor (R$)": "", Situação: "", Justificativa: "" }]), "Extras");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(det.map(d => ({
      Detetive: d.nome, Função: d.funcao, "Diária padrão": d.diariaPadrao,
      "Total custo": custoDetetive(d.id, lans),
      "Total repassado": repassadoDetetive(d.id, lans),
      "Falta repassar": custoDetetive(d.id, lans) - repassadoDetetive(d.id, lans),
      Situação: sit(d),
    }))), "Detetives");
    baixarXlsx(wb, `SPC_Operacoes_${new Date().toISOString().slice(0,10)}.xlsx`);
  }

  if (session === undefined) return <Splash texto="Carregando…" />;
  if (!session) return <Login />;
  if (!ready) return <Splash texto="Carregando dados…" />;

  return (
    <div style={{ fontFamily: sans, background: C.paper, minHeight: "100vh", color: C.ink, maxWidth: 480, margin: "0 auto", position: "relative" }}>
      <Header onExport={exportXlsx} onDados={() => setScreen("dados")} onLogout={() => supabase.auth.signOut()} />
      <div style={{ padding: "0 16px 110px" }}>
        {screen === "painel" && <Painel totals={totals} ops={ops} lans={lans} onOpen={(o) => { setSelId(o.id); setScreen("op"); }} />}
        {screen === "dados" && <DadosApp ops={ops} det={det} lans={lans} onBack={() => setScreen("painel")} onExportBackup={exportBackup} onImportBackup={importBackup} onDemo={carregarExemplos} onClear={limparDados} />}
        {screen === "op" && sel && <OpDetail op={sel} det={det} lans={lans} onBack={() => setScreen("painel")}
          onEdit={() => setScreen("editOp")}
          onUpdate={(p) => upd.op(sel.id, p)}
          onAddEquip={(e) => upd.op(sel.id, { equipamentos: [...(sel.equipamentos || []), e] })}
          onAddExtraCliente={(e) => upd.op(sel.id, { extrasCliente: [...(sel.extrasCliente || []), e] })}
          onAnularEquip={(eid, meta) => upd.op(sel.id, { equipamentos: (sel.equipamentos || []).map(x => x.id === eid ? { ...x, anulado: true, anulacao: meta } : x) })}
          onAnularExtraCliente={(eid, meta) => upd.op(sel.id, { extrasCliente: (sel.extrasCliente || []).map(x => x.id === eid ? { ...x, anulado: true, anulacao: meta } : x) })}
          onAddPart={(lid, part) => upd.lans(lans.map(l => l.id === lid ? { ...l, participacoes: [...(l.participacoes || []), part] } : l))}
          onUpdatePart={(lid, pid, patch) => upd.lans(lans.map(l => l.id === lid ? { ...l, participacoes: (l.participacoes || []).map(p => p.id === pid ? { ...p, ...patch } : p) } : l))}
          onAnularPart={(lid, pid, meta) => upd.lans(lans.map(l => l.id === lid ? { ...l, participacoes: (l.participacoes || []).map(p => p.id === pid ? { ...p, anulado: true, anulacao: meta } : p) } : l))}
          onAplicarTodos={(d) => { const v = lans.map(l => (l.opId === sel.id && ativo(l) && partsAtivas(l).length === 0) ? { ...l, participacoes: [novaPart(d)] } : l); upd.lans(v); }}
          onAddDia={(novo) => upd.lans([...lans, novo])}
          onAnularLan={(lid, meta) => upd.lans(lans.map(l => l.id === lid ? { ...l, anulado: true, anulacao: meta } : l))}
          onAnularOp={(meta) => { anularOperacao(sel.id, meta); setScreen("painel"); }}
          onOpenDet={(dId) => { setSelDetId(dId); setDetBack("op"); setScreen("detDetalhe"); }}
          onAddDet={(nd) => upd.det([...det, nd])} />}
        {screen === "novo" && <ChooseNew go={setScreen} />}
        {screen === "novaOp" && <NovaOperacao det={det}
          onSave={(o, nSlots) => { const slots = gerarSlots(o.id, o.inicio, nSlots, o.cidade); upd.ops([...ops, o]); upd.lans([...lans, ...slots]); setSelId(o.id); setScreen("op"); }}
          onCancel={() => setScreen("painel")} onAddDet={(nd) => upd.det([...det, nd])} />}
        {screen === "editOp" && sel && <EditOperacao op={sel}
          onSave={(patch) => { upd.op(sel.id, patch); setScreen("op"); }}
          onCancel={() => setScreen("op")} />}
        {screen === "detetives" && <Detetives det={det} lans={lans} ops={ops} onSave={(nd) => upd.det([...det, nd])} onOpen={(d) => { setSelDetId(d.id); setDetBack("detetives"); setScreen("detDetalhe"); }} />}
        {screen === "detDetalhe" && selDet && <DetetiveDetalhe det={selDet} ops={ops} lans={lans} onBack={() => setScreen(detBack)} onOpenOp={(oId) => { setSelId(oId); setScreen("op"); }} />}
      </div>
      <BottomNav screen={screen} go={setScreen} onNew={() => { setSelId(null); setScreen("novo"); }} />
    </div>
  );
}

/* ---------- migração de dados antigos para o novo schema ---------- */
function migraOp(x) {
  let o = { ...x };
  if (o.anulado === undefined) o.anulado = false;
  if (o.celular === undefined) o.celular = "";
  delete o.cpf; delete o.rg; delete o.endereco; delete o.cep;
  if (!o.equipamentos) o.equipamentos = (x.equip != null && x.equip !== "") ? [{ id: uid(), descricao: "Equipamento", valor: Number(x.equip) || 0, data: x.inicio, anulado: false }] : [];
  o.equipamentos = o.equipamentos.map(e => ({ anulado: false, ...e }));
  if (!o.extrasCliente) o.extrasCliente = [];
  o.extrasCliente = o.extrasCliente.map(e => ({ anulado: false, ...e }));
  if (!o.detetives) o.detetives = [];
  if (o.diasContratados === undefined) o.diasContratados = "";
  return o;
}
function migraLan(x) {
  let l = { anulado: false, adicional: false, ...x };
  // schema novo já tem participacoes
  if (Array.isArray(l.participacoes)) {
    l.participacoes = l.participacoes.map(p => ({ id: p.id || uid(), repassePago: false, diariaPadrao: p.diaria || 0, ...p, extras: (p.extras || []).map(e => ({ id: e.id || uid(), ...e })) }));
    delete l.detId; delete l.detetive; delete l.diaria; delete l.extras; delete l.repassePago; delete l.preenchido; delete l.local; delete l.inicio; delete l.termino;
    return l;
  }
  // schema antigo (um detetive por dia) -> vira uma participação
  const extras = (x.horasExtras && Number(x.horasExtras) > 0)
    ? [{ id: uid(), descricao: "Horas extras", valor: Number(x.horasExtras) || 0, justificativa: "Migrado de versão anterior" }]
    : (x.extras || []).map(e => ({ id: e.id || uid(), ...e }));
  const part = (x.detId || x.detetive) ? [{ id: uid(), detId: x.detId || "", detetive: x.detetive || "", diaria: Number(x.diaria) || 0, diariaPadrao: Number(x.diaria) || 0, repassePago: !!x.repassePago, extras }] : [];
  l.participacoes = part;
  delete l.detId; delete l.detetive; delete l.diaria; delete l.extras; delete l.repassePago; delete l.preenchido; delete l.local; delete l.inicio; delete l.termino; delete l.horasExtras;
  return l;
}

/* ---------- UI base ---------- */
function Header({ onExport, onDados, onLogout }) {
  return (
    <div style={{ position: "sticky", top: 0, zIndex: 20, background: C.primary, color: "#F3EFE6", padding: "14px 16px", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
        <Folder size={20} color={C.amber} />
        <div><div style={{ fontWeight: 700, fontSize: 15, letterSpacing: 0.3 }}>SPC do Amor</div>
          <div style={{ fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: "#A9B5B0" }}>Controle de Operações</div></div>
      </div>
      <div style={{ display: "flex", gap: 8 }}>
        <button onClick={onDados} style={{ ...btn, background: "transparent", border: `1px solid #A9B5B066`, color: "#F3EFE6", padding: "7px 9px", fontSize: 12, display: "flex", gap: 5, alignItems: "center" }}><Database size={14} /> Dados</button>
        <button onClick={onExport} style={{ ...btn, background: "transparent", border: `1px solid ${C.amber}`, color: C.amber, padding: "7px 9px", fontSize: 12, display: "flex", gap: 5, alignItems: "center" }}><Download size={14} /> Excel</button>
        {onLogout && <button onClick={onLogout} title="Sair" style={{ ...btn, background: "transparent", border: `1px solid #A9B5B066`, color: "#F3EFE6", padding: "7px 9px", fontSize: 12, display: "flex", alignItems: "center" }}><LogOut size={14} /></button>}
      </div>
    </div>
  );
}

/* ---------- tela de carregando ---------- */
function Splash({ texto }) {
  return <div style={{ fontFamily: sans, background: C.paper, minHeight: "100vh", color: C.muted, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14 }}>{texto}</div>;
}

/* ---------- login (e-mail + senha do Supabase) ---------- */
function Login() {
  const [email, setEmail] = useState(""); const [senha, setSenha] = useState("");
  const [erro, setErro] = useState(""); const [carregando, setCarregando] = useState(false);
  async function entrar() {
    if (!email.trim() || !senha) return;
    setCarregando(true); setErro("");
    const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password: senha });
    if (error) setErro("E-mail ou senha inválidos.");
    setCarregando(false);
  }
  return (
    <div style={{ fontFamily: sans, background: C.primary, minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div style={{ width: "100%", maxWidth: 360 }}>
        <div style={{ textAlign: "center", marginBottom: 22, color: "#F3EFE6" }}>
          <div style={{ display: "inline-flex", background: "#ffffff14", borderRadius: 16, padding: 14, marginBottom: 12 }}><Folder size={28} color={C.amber} /></div>
          <div style={{ fontWeight: 800, fontSize: 22 }}>SPC do Amor</div>
          <div style={{ fontSize: 11, letterSpacing: 2, textTransform: "uppercase", color: "#A9B5B0" }}>Controle de Operações</div>
        </div>
        <div style={{ background: C.card, borderRadius: 14, padding: 18 }}>
          <Field label="E-mail"><input style={inp} type="email" value={email} autoComplete="username" placeholder="voce@email.com" onChange={(e) => setEmail(e.target.value)} /></Field>
          <Field label="Senha"><input style={inp} type="password" value={senha} autoComplete="current-password" placeholder="••••••••" onChange={(e) => setSenha(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") entrar(); }} /></Field>
          {erro && <div style={{ color: C.rust, fontSize: 13, marginBottom: 10, display: "flex", gap: 6, alignItems: "center" }}><AlertTriangle size={14} /> {erro}</div>}
          <button onClick={entrar} disabled={carregando || !email.trim() || !senha} style={{ ...primaryBtn, display: "flex", alignItems: "center", justifyContent: "center", gap: 8, opacity: (carregando || !email.trim() || !senha) ? 0.6 : 1 }}>
            <Lock size={15} /> {carregando ? "Entrando…" : "Entrar"}
          </button>
          <div style={{ fontSize: 11, color: C.muted, marginTop: 12, textAlign: "center" }}>Acesso só para a equipe. Os usuários são criados pelo administrador no Supabase.</div>
        </div>
      </div>
    </div>
  );
}
function Eyebrow({ children }) { return <div style={{ fontSize: 10, letterSpacing: 2, textTransform: "uppercase", color: C.muted, fontWeight: 700, margin: "18px 0 8px" }}>{children}</div>; }
const card = { background: C.card, border: `1px solid ${C.line}`, borderRadius: 10, padding: 14 };
const btn = { borderRadius: 8, border: "none", cursor: "pointer", fontWeight: 600, fontFamily: sans };
const primaryBtn = { ...btn, background: C.primary, color: "#F3EFE6", padding: "13px 16px", width: "100%", fontSize: 15 };
function StatusChip({ status }) {
  const m = { Ativa: [C.greenSoft, C.green], Pausada: [C.amberSoft, C.amber], Concluída: ["#E6E2D8", C.slate] };
  const [bg, fg] = m[status] || m.Concluída;
  return <span style={{ background: bg, color: fg, fontSize: 10, fontWeight: 700, letterSpacing: 1, textTransform: "uppercase", padding: "3px 8px", borderRadius: 4, border: `1px solid ${fg}33` }}>{status}</span>;
}
function AnuladoChip() {
  return <span style={{ background: C.rustSoft, color: C.rust, fontSize: 10, fontWeight: 800, letterSpacing: 1, textTransform: "uppercase", padding: "3px 8px", borderRadius: 4, border: `1px solid ${C.rust}44`, display: "inline-flex", gap: 4, alignItems: "center" }}><Ban size={11} /> Anulado</span>;
}
function Empty({ texto }) { return <div style={{ ...card, textAlign: "center", color: C.muted, fontSize: 13, padding: 28 }}><FileText size={22} color={C.line} /><div style={{ marginTop: 8 }}>{texto}</div></div>; }
function Kpi({ label, value, accent }) {
  return <div style={{ ...card, padding: 12 }}>
    <div style={{ fontSize: 10, letterSpacing: 1, textTransform: "uppercase", color: C.muted, fontWeight: 700 }}>{label}</div>
    <div style={{ fontFamily: mono, fontSize: 17, fontWeight: 700, marginTop: 4, color: accent || C.ink }}>{value}</div></div>;
}
// caixa que mostra a justificativa de uma anulação
function AnulacaoNota({ a }) {
  if (!a) return null;
  return <div style={{ marginTop: 8, padding: "8px 10px", background: C.rustSoft, border: `1px solid ${C.rust}33`, borderRadius: 8, fontSize: 12, color: C.slate }}>
    <div style={{ fontWeight: 700, color: C.rust, display: "flex", gap: 5, alignItems: "center", marginBottom: 2 }}><AlertTriangle size={12} /> Anulado{a.cascata ? " (em cascata)" : ""}</div>
    <div><b>Motivo:</b> {a.justificativa || "—"}</div>
    <div style={{ color: C.muted, marginTop: 2 }}>{a.responsavel ? `por ${a.responsavel} · ` : ""}{a.dataHora || ""}</div>
  </div>;
}

/* ---------- Modal de anulação (justificativa + responsável obrigatórios) ---------- */
function AnularModal({ titulo, descricao, onConfirm, onCancel }) {
  const [just, setJust] = useState(""); const [resp, setResp] = useState("");
  const ok = just.trim() && resp.trim();
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(20,18,16,.55)", zIndex: 50, display: "flex", alignItems: "flex-end", justifyContent: "center" }} onClick={onCancel}>
      <div onClick={(e) => e.stopPropagation()} style={{ background: C.paper, width: "100%", maxWidth: 480, borderRadius: "16px 16px 0 0", padding: 20, maxHeight: "90vh", overflowY: "auto" }}>
        <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 4 }}><Ban size={18} color={C.rust} /><div style={{ fontWeight: 800, fontSize: 18 }}>{titulo}</div></div>
        <div style={{ fontSize: 13, color: C.muted, marginBottom: 14 }}>{descricao} Não é uma exclusão: o registro permanece para auditoria, apenas sai dos cálculos.</div>
        <TextF label="Responsável pela anulação" value={resp} onChange={setResp} ph="Seu nome" />
        <Field label="Justificativa (obrigatória)">
          <textarea style={{ ...inp, minHeight: 80, resize: "vertical" }} value={just} onChange={(e) => setJust(e.target.value)} placeholder="Ex: lançamento duplicado, valor digitado errado, operação cancelada pelo cliente…" />
        </Field>
        <div style={{ display: "flex", gap: 10, marginTop: 6 }}>
          <button onClick={onCancel} style={{ ...btn, flex: 1, background: "#E6E2D8", color: C.slate, padding: "13px 16px", fontSize: 15 }}>Cancelar</button>
          <button disabled={!ok} onClick={() => onConfirm({ justificativa: just.trim(), responsavel: resp.trim(), dataHora: agora() })}
            style={{ ...btn, flex: 1, background: C.rust, color: "#fff", padding: "13px 16px", fontSize: 15, opacity: ok ? 1 : 0.5 }}>Anular</button>
        </div>
      </div>
    </div>
  );
}

/* ---------- Dados / backup local ---------- */
function DadosApp({ ops, det, lans, onBack, onExportBackup, onImportBackup, onDemo, onClear }) {
  const [fileKey, setFileKey] = useState(0);
  return (
    <div>
      <button onClick={onBack} style={{ ...btn, background: "transparent", color: C.primary, display: "flex", gap: 4, alignItems: "center", padding: "14px 0", fontSize: 14 }}><ChevronLeft size={18} /> Painel</button>
      <div style={{ fontWeight: 800, fontSize: 24 }}>Dados do app</div>
      <div style={{ color: C.muted, fontSize: 13, marginTop: 4 }}>Nesta versão, os dados ficam salvos no Supabase. Todos os usuários logados veem a mesma base de dados em tempo real.</div>

      <Eyebrow>Resumo do banco</Eyebrow>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
        <Kpi label="Operações" value={ops.length} />
        <Kpi label="Detetives" value={det.length} />
        <Kpi label="Dias" value={lans.length} />
      </div>

      <Eyebrow>Backup</Eyebrow>
      <div style={card}>
        <button onClick={onExportBackup} style={{ ...primaryBtn, display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}><Download size={16} /> Baixar backup JSON</button>
        <label style={{ ...primaryBtn, marginTop: 10, background: C.amber, color: C.primary, display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}>
          <Upload size={16} /> Importar backup JSON
          <input key={fileKey} type="file" accept="application/json,.json" style={{ display: "none" }} onChange={(e) => { onImportBackup(e.target.files?.[0]); setFileKey(k => k + 1); }} />
        </label>
        <div style={{ fontSize: 12, color: C.muted, marginTop: 10 }}>Use o backup antes de limpar dados ou antes de grandes alterações.</div>
      </div>

      <Eyebrow>Manutenção</Eyebrow>
      <div style={card}>
        <button onClick={onDemo} style={{ ...btn, width: "100%", background: C.greenSoft, color: C.green, padding: "12px 16px", fontSize: 14, display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}><RotateCcw size={16} /> Carregar dados de exemplo</button>
        <button onClick={onClear} style={{ ...btn, width: "100%", marginTop: 10, background: "transparent", color: C.rust, border: `1px solid ${C.rust}66`, padding: "12px 16px", fontSize: 14, display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}><Trash2 size={16} /> Limpar dados do banco</button>
      </div>
    </div>
  );
}

/* ---------- Painel ---------- */
function Painel({ totals, ops, lans, onOpen }) {
  const visiveis = ops.slice().reverse();
  return (
    <div>
      <Eyebrow>Resumo da empresa</Eyebrow>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
        <Kpi label="Faturamento" value={brl(totals.fat)} />
        <Kpi label="Lucro" value={brl(totals.lucro)} accent={C.green} />
        <Kpi label="A receber (cliente)" value={brl(totals.areceber)} accent={C.rust} />
        <Kpi label="A repassar (detetives)" value={brl(totals.aRepassar)} accent={C.amber} />
      </div>
      <Eyebrow>Operações · {totals.ativas} ativas</Eyebrow>
      {ops.length === 0 && <Empty texto="Nenhuma operação ainda. Toque em + pra criar a primeira." />}
      {visiveis.map((o) => {
        const fat = opFaturamento(o), luc = opLucro(o, lans), rec = opRecebido(o), pago = fat ? Math.round((rec / fat) * 100) : 0;
        const an = o.anulado;
        return (
          <button key={o.id} onClick={() => onOpen(o)} style={{ ...card, width: "100%", textAlign: "left", marginBottom: 10, cursor: "pointer", opacity: an ? 0.6 : 1 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
              <div style={{ fontWeight: 700, fontSize: 16, textDecoration: an ? "line-through" : "none" }}>{o.nome}</div>
              {an ? <AnuladoChip /> : <StatusChip status={o.status} />}</div>
            <div style={{ fontSize: 12, color: C.muted, marginBottom: 10, display: "flex", gap: 6, alignItems: "center" }}><MapPin size={12} /> {o.cidade || "—"} · {o.cliente}</div>
            {!an && <>
              <div style={{ display: "flex", justifyContent: "space-between", fontFamily: mono, fontSize: 13 }}>
                <span style={{ color: C.muted }}>Fatura <b style={{ color: C.ink }}>{brl(fat)}</b></span>
                <span style={{ color: C.green, fontWeight: 700 }}>Lucro {brl(luc)}</span></div>
              <div style={{ marginTop: 10 }}>
                <div style={{ height: 6, background: "#E6E2D8", borderRadius: 3, overflow: "hidden" }}><div style={{ width: `${pago}%`, height: "100%", background: pago >= 100 ? C.green : C.amber }} /></div>
                <div style={{ fontSize: 11, color: C.muted, marginTop: 4, fontFamily: mono }}>{pago}% recebido · falta {brl(fat - rec)}</div></div>
            </>}
          </button>
        );
      })}
    </div>
  );
}

/* ---------- Detalhe da operação ---------- */
function Row({ k, v, m, accent }) { return <div style={{ display: "flex", justifyContent: "space-between", padding: "9px 0", borderBottom: `1px solid ${C.line}`, fontSize: 14 }}><span style={{ color: C.muted }}>{k}</span><span style={{ fontWeight: 600, fontFamily: m ? mono : sans, textAlign: "right", color: accent || C.ink }}>{v}</span></div>; }

function OpDetail({ op, det, lans, onBack, onEdit, onUpdate, onAddEquip, onAddExtraCliente, onAnularEquip, onAnularExtraCliente, onAddPart, onUpdatePart, onAnularPart, onAplicarTodos, onAddDia, onAnularLan, onAnularOp, onOpenDet, onAddDet }) {
  const [addEq, setAddEq] = useState(false);
  const [eq, setEq] = useState({ descricao: "", valor: "", data: "" });
  const [addEx, setAddEx] = useState(false);
  const [ex, setEx] = useState({ descricao: "", valor: "" });
  const [anular, setAnular] = useState(null);
  const [aplicar, setAplicar] = useState(false);

  const an = op.anulado;
  const myLans = lans.filter(l => l.opId === op.id).sort((a, b) => (Number(a.dia) || 0) - (Number(b.dia) || 0));
  const myLansAtivos = myLans.filter(ativo);
  const fat = opFaturamento(op), cus = opCusto(op, lans), luc = fat - cus, rec = opRecebido(op);
  const repassado = opRepassado(op, lans), aRepassar = cus - repassado;
  const diasPreenchidos = myLansAtivos.filter(l => !l.adicional && lanPreenchido(l)).length;
  const diasAdicionais = myLansAtivos.filter(l => l.adicional).length;
  const diasVazios = myLansAtivos.filter(l => !lanPreenchido(l)).length;
  const detsAtivos = det.filter(ativo);

  // detetives que atuaram (participações ativas em dias ativos)
  const todasParts = myLansAtivos.flatMap(l => partsAtivas(l).map(p => ({ ...p, _lid: l.id })));
  const idsComPart = [...new Set(todasParts.map(p => p.detId).filter(Boolean))];
  const detsDaOp = idsComPart.map(id => det.find(d => d.id === id)).filter(Boolean);

  function partsDoDet(dId) { return todasParts.filter(p => p.detId === dId); }
  function custoDet(dId) { return partsDoDet(dId).reduce((s, p) => s + partCusto(p), 0); }
  function repassadoDet(dId) { return partsDoDet(dId).filter(p => p.repassePago).reduce((s, p) => s + partCusto(p), 0); }

  function addDiaAdicional() {
    const maxDia = myLans.reduce((m, l) => Math.max(m, Number(l.dia) || 0), 0);
    onAddDia({ id: uid(), opId: op.id, data: addDias(op.inicio, maxDia), dia: maxDia + 1, adicional: true, participacoes: [], anulado: false });
  }

  return (
    <div>
      {anular && <AnularModal titulo={anular.titulo} descricao={anular.descricao}
        onConfirm={(meta) => { anular.fn(meta); setAnular(null); }} onCancel={() => setAnular(null)} />}

      <button onClick={onBack} style={{ ...btn, background: "transparent", color: C.primary, display: "flex", gap: 4, alignItems: "center", padding: "14px 0", fontSize: 14 }}><ChevronLeft size={18} /> Painel</button>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div style={{ fontWeight: 800, fontSize: 24, textDecoration: an ? "line-through" : "none" }}>{op.nome}</div>
        {an ? <AnuladoChip /> : (
          <select value={op.status} onChange={(e) => onUpdate({ status: e.target.value })}
            style={{ ...inp, width: "auto", padding: "6px 8px", fontSize: 12, fontWeight: 700 }}>
            <option>Ativa</option><option>Pausada</option><option>Concluída</option>
          </select>
        )}
      </div>
      <div style={{ color: C.muted, fontSize: 13, marginTop: 4 }}>{op.cliente || "Cliente a definir"}{op.celular ? ` · ${op.celular}` : ""} · {op.cidade}{op.alvo ? ` · alvo: ${op.alvo}` : ""}</div>
      {!an && <button onClick={onEdit} style={{ ...btn, background: "transparent", color: C.primary, fontSize: 12, fontWeight: 700, padding: "8px 0 0", display: "flex", gap: 5, alignItems: "center" }}><Pencil size={13} /> Editar dados da operação</button>}
      {an && <AnulacaoNota a={op.anulacao} />}

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginTop: 14 }}>
        <Kpi label="Faturamento" value={brl(fat)} /><Kpi label="Lucro" value={brl(luc)} accent={C.green} /></div>

      {/* ---- Detetives que atuaram ---- */}
      {detsDaOp.length > 0 && <>
        <Eyebrow>Detetives na operação</Eyebrow>
        {detsDaOp.map(d => {
          const c = custoDet(d.id), r = repassadoDet(d.id), nd = partsDoDet(d.id).length;
          return (
            <button key={d.id} onClick={() => onOpenDet(d.id)} style={{ ...card, width: "100%", textAlign: "left", marginBottom: 8, cursor: "pointer" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}><UserCheck size={16} color={C.primary} /><div style={{ fontWeight: 700 }}>{d.nome}</div></div>
                <div style={{ fontFamily: mono, fontWeight: 700 }}>{brl(c)}</div></div>
              <div style={{ fontSize: 11, color: C.muted, marginTop: 5, fontFamily: mono }}>{nd} dia(s) · repassado {brl(r)} · falta {brl(c - r)}</div>
            </button>
          );
        })}
      </>}

      {/* ---- Recebimento do cliente ---- */}
      <Eyebrow>Recebimento do cliente</Eyebrow>
      <div style={card}>
        <Row k={`Entrada (${op.entradaPct}%)`} v={brl(opEntrada(op))} m />
        <Row k="Restante" v={brl(opRestante(op))} m />
        <Row k="Recebido" v={brl(rec)} m accent={C.green} />
        <div style={{ display: "flex", justifyContent: "space-between", paddingTop: 9, fontSize: 14 }}>
          <span style={{ color: C.muted }}>A receber</span><span style={{ fontWeight: 700, fontFamily: mono, color: C.rust }}>{brl(fat - rec)}</span></div>
      </div>
      {!an && <>
        <Toggle label="Entrada recebida?" on={op.entradaPaga} onChange={(v) => onUpdate({ entradaPaga: v })} />
        <Toggle label="Restante recebido?" on={op.restantePago} onChange={(v) => onUpdate({ restantePago: v })} />
      </>}

      {/* ---- Repasse aos detetives ---- */}
      <Eyebrow>Repasse aos detetives</Eyebrow>
      <div style={card}>
        <Row k="Custo total (diárias + extras)" v={brl(cus)} m />
        <Row k="Já repassado" v={brl(repassado)} m accent={C.green} />
        <div style={{ display: "flex", justifyContent: "space-between", paddingTop: 9, fontSize: 14 }}>
          <span style={{ color: C.muted }}>Falta repassar</span><span style={{ fontWeight: 700, fontFamily: mono, color: C.amber }}>{brl(aRepassar)}</span></div>
      </div>

      {/* ---- Faturamento × custo ---- */}
      <Eyebrow>Faturamento × custo</Eyebrow>
      <div style={card}>
        <Row k={`Investigação (${op.diasContratados || "?"} dia(s) contratado(s))`} v={brl(op.investigacao)} m />
        <Row k="Equipamentos (cobrados)" v={brl(equipTotal(op))} m />
        <Row k="Extras do cliente" v={brl(extrasClienteTotal(op))} m />
        <Row k="Custo dos detetives" v={brl(cus)} m accent={C.rust} />
        <div style={{ display: "flex", justifyContent: "space-between", paddingTop: 9, fontSize: 14 }}>
          <span style={{ color: C.muted }}>Lucro</span><span style={{ fontWeight: 800, fontFamily: mono, color: C.green }}>{brl(luc)}</span></div>
      </div>

      {/* ---- Equipamentos ---- */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 18 }}>
        <Eyebrow>Equipamentos · {brl(equipTotal(op))}</Eyebrow>
        {!an && <button onClick={() => setAddEq(v => !v)} style={{ ...btn, background: C.amberSoft, color: C.amber, padding: "7px 11px", fontSize: 12, display: "flex", gap: 5, alignItems: "center" }}><Plus size={14} /> Equip.</button>}
      </div>
      {addEq && !an && (
        <div style={{ ...card, marginBottom: 8, background: "#FFF" }}>
          <TextF label="Equipamento" value={eq.descricao} onChange={(v) => setEq(s => ({ ...s, descricao: v }))} ph="Rastreador GPS" />
          <div style={{ display: "flex", gap: 10 }}>
            <div style={{ flex: 1 }}><TextF label="Valor (R$)" type="number" value={eq.valor} onChange={(v) => setEq(s => ({ ...s, valor: v }))} ph="250" /></div>
            <div style={{ flex: 1 }}><TextF label="Data" type="date" value={eq.data} onChange={(v) => setEq(s => ({ ...s, data: v }))} /></div>
          </div>
          <button disabled={!eq.descricao || !eq.valor} onClick={() => { onAddEquip({ id: uid(), descricao: eq.descricao, valor: Number(eq.valor) || 0, data: eq.data, anulado: false }); setEq({ descricao: "", valor: "", data: "" }); setAddEq(false); }}
            style={{ ...primaryBtn, opacity: (!eq.descricao || !eq.valor) ? 0.5 : 1 }}>Adicionar equipamento</button>
        </div>
      )}
      {(op.equipamentos || []).length === 0 && !addEq && <Empty texto="Nenhum equipamento. Equipamentos entram no faturamento do cliente." />}
      {(op.equipamentos || []).map((e) => (
        <div key={e.id} style={{ ...card, marginBottom: 8, padding: 12, opacity: e.anulado ? 0.6 : 1 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div style={{ display: "flex", gap: 10, alignItems: "center" }}><Radio size={16} color={C.amber} />
              <div><div style={{ fontWeight: 600, fontSize: 14, textDecoration: e.anulado ? "line-through" : "none" }}>{e.descricao}</div><div style={{ fontSize: 11, color: C.muted }}>{fmtDate(e.data)}</div></div></div>
            <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
              <span style={{ fontFamily: mono, fontWeight: 700, textDecoration: e.anulado ? "line-through" : "none" }}>{brl(e.valor)}</span>
              {!an && !e.anulado && <button onClick={() => setAnular({ titulo: "Anular equipamento", descricao: `"${e.descricao}" sairá do faturamento.`, fn: (m) => onAnularEquip(e.id, m) })} style={{ ...btn, background: "transparent", color: C.rust, padding: 2 }}><Ban size={16} /></button>}
            </div>
          </div>
          {e.anulado && <AnulacaoNota a={e.anulacao} />}
        </div>
      ))}

      {/* ---- Extras do cliente ---- */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 18 }}>
        <Eyebrow>Extras do cliente · {brl(extrasClienteTotal(op))}</Eyebrow>
        {!an && <button onClick={() => setAddEx(v => !v)} style={{ ...btn, background: C.amberSoft, color: C.amber, padding: "7px 11px", fontSize: 12, display: "flex", gap: 5, alignItems: "center" }}><Plus size={14} /> Extra</button>}
      </div>
      {addEx && !an && (
        <div style={{ ...card, marginBottom: 8, background: "#FFF", marginTop: 8 }}>
          <TextF label="Descrição" value={ex.descricao} onChange={(v) => setEx(s => ({ ...s, descricao: v }))} ph="Taxa de deslocamento extra" />
          <TextF label="Valor (R$)" type="number" value={ex.valor} onChange={(v) => setEx(s => ({ ...s, valor: v }))} ph="200" />
          <button disabled={!ex.descricao || !ex.valor} onClick={() => { onAddExtraCliente({ id: uid(), descricao: ex.descricao, valor: Number(ex.valor) || 0, anulado: false }); setEx({ descricao: "", valor: "" }); setAddEx(false); }}
            style={{ ...primaryBtn, opacity: (!ex.descricao || !ex.valor) ? 0.5 : 1 }}>Adicionar extra</button>
        </div>
      )}
      {(op.extrasCliente || []).map((e) => (
        <div key={e.id} style={{ ...card, marginBottom: 8, padding: 12, marginTop: 8, opacity: e.anulado ? 0.6 : 1 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div style={{ display: "flex", gap: 10, alignItems: "center" }}><DollarSign size={16} color={C.green} />
              <div style={{ fontWeight: 600, fontSize: 14, textDecoration: e.anulado ? "line-through" : "none" }}>{e.descricao}</div></div>
            <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
              <span style={{ fontFamily: mono, fontWeight: 700, textDecoration: e.anulado ? "line-through" : "none" }}>{brl(e.valor)}</span>
              {!an && !e.anulado && <button onClick={() => setAnular({ titulo: "Anular extra do cliente", descricao: `"${e.descricao}" sairá do faturamento.`, fn: (m) => onAnularExtraCliente(e.id, m) })} style={{ ...btn, background: "transparent", color: C.rust, padding: 2 }}><Ban size={16} /></button>}
            </div>
          </div>
          {e.anulado && <AnulacaoNota a={e.anulacao} />}
        </div>
      ))}

      {/* ---- Dias da operação ---- */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 18 }}>
        <Eyebrow>Dias da operação · {diasPreenchidos} de {op.diasContratados || "?"} preenchido(s){diasAdicionais ? ` (+${diasAdicionais} adic.)` : ""}</Eyebrow>
        {!an && <button onClick={addDiaAdicional} style={{ ...btn, background: C.amberSoft, color: C.amber, padding: "7px 11px", fontSize: 12, display: "flex", gap: 5, alignItems: "center" }}><Plus size={14} /> Dia adic.</button>}
      </div>

      {/* atalho: mesmo detetive em todos os dias vazios */}
      {!an && diasVazios > 0 && detsAtivos.length > 0 && <div style={{ ...card, marginBottom: 8, background: C.greenSoft, border: `1px solid ${C.green}33` }}>
        {!aplicar ? (
          <button onClick={() => setAplicar(true)} style={{ ...btn, background: "transparent", color: C.green, fontWeight: 700, fontSize: 13, padding: 0, display: "flex", gap: 6, alignItems: "center" }}><Users size={15} /> Preencher os {diasVazios} dia(s) vazio(s) com o mesmo detetive</button>
        ) : (
          <div>
            <div style={{ fontSize: 13, fontWeight: 700, color: C.slate, marginBottom: 8 }}>Aplicar a todos os {diasVazios} dia(s) vazio(s)</div>
            <select style={inp} defaultValue="" onChange={(e) => { const d = det.find(x => x.id === e.target.value); if (d) { onAplicarTodos(d); setAplicar(false); } }}>
              <option value="">Escolher detetive…</option>
              {detsAtivos.map(d => <option key={d.id} value={d.id}>{d.nome} · {brl(d.diariaPadrao)}/dia</option>)}
            </select>
            <button onClick={() => setAplicar(false)} style={{ ...btn, background: "transparent", color: C.muted, fontSize: 12, padding: "8px 0 0" }}>Cancelar</button>
          </div>
        )}
      </div>}

      {myLans.length === 0 && <Empty texto="Nenhum dia. A operação não tem dias contratados ou o início não foi definido." />}
      {myLans.map((l) => (
        <DiaSlot key={l.id} l={l} det={det} bloqueado={an}
          onAddPart={(part) => onAddPart(l.id, part)}
          onUpdatePart={(pid, patch) => onUpdatePart(l.id, pid, patch)}
          onAnularPart={(pid, meta) => onAnularPart(l.id, pid, meta)}
          onAnularDia={() => setAnular({ titulo: "Anular dia inteiro", descricao: "Todas as participações deste dia sairão do custo.", fn: (m) => onAnularLan(l.id, m) })}
          setAnular={setAnular}
          onAddDet={onAddDet} />
      ))}

      {/* ---- Anular operação ---- */}
      {!an && (
        <button onClick={() => setAnular({ titulo: "Anular operação inteira", descricao: "Todos os equipamentos, extras e dias desta operação serão anulados em cascata.", fn: (m) => onAnularOp(m) })}
          style={{ ...btn, width: "100%", marginTop: 24, background: "transparent", color: C.rust, border: `1px solid ${C.rust}66`, padding: "12px 16px", fontSize: 14, display: "flex", gap: 6, alignItems: "center", justifyContent: "center" }}><Ban size={16} /> Anular esta operação</button>
      )}
    </div>
  );
}

/* ---------- um dia da operação (com uma ou mais participações de detetives) ---------- */
function DiaSlot({ l, det, bloqueado, onAddPart, onUpdatePart, onAnularPart, onAnularDia, setAnular, onAddDet }) {
  const [addDet, setAddDet] = useState(false);
  const detsAtivos = det.filter(ativo);
  const parts = l.participacoes || [];
  const partsAtv = parts.filter(ativo);
  const custoDia = lanCusto(l);
  const vazio = partsAtv.length === 0;

  function escolherDet(id) {
    if (!id) return;
    if (id === "__new") { const nome = prompt("Nome do novo detetive:"); if (nome) { const nd = { id: uid(), nome, funcao: "", diariaPadrao: 0, anulado: false }; onAddDet(nd); onAddPart(novaPart(nd)); } setAddDet(false); return; }
    const d = det.find(x => x.id === id);
    if (d) onAddPart(novaPart(d));
    setAddDet(false);
  }

  return (
    <div style={{ ...card, marginBottom: 8, padding: 12, borderStyle: vazio ? "dashed" : "solid", opacity: l.anulado ? 0.6 : 1 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <span style={{ fontWeight: 700, textDecoration: l.anulado ? "line-through" : "none", color: vazio ? C.muted : C.ink }}>{l.adicional ? "Dia adicional" : `Dia ${l.dia}`} · {fmtDate(l.data)}</span>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          {!vazio && <span style={{ fontFamily: mono, fontWeight: 700, textDecoration: l.anulado ? "line-through" : "none" }}>{brl(custoDia)}</span>}
          {!bloqueado && !l.anulado && !vazio && <button onClick={onAnularDia} style={{ ...btn, background: "transparent", color: C.rust, padding: 2 }} title="Anular dia inteiro"><Ban size={16} /></button>}
        </div>
      </div>

      {vazio && !l.anulado && <div style={{ fontSize: 12, color: C.muted, marginTop: 4 }}>A preencher: escolha o detetive (a diária padrão entra automaticamente).</div>}

      {/* participações */}
      {partsAtv.map(p => (
        <PartCard key={p.id} p={p} bloqueado={bloqueado || l.anulado}
          onToggleRepasse={(v) => onUpdatePart(p.id, { repassePago: v })}
          onChangeDiaria={(novaDiaria, meta) => onUpdatePart(p.id, { diaria: novaDiaria, alteracaoDiaria: meta })}
          onAddExtra={(ex) => onUpdatePart(p.id, { extras: [...(p.extras || []), ex] })}
          onAnular={() => setAnular({ titulo: "Anular participação", descricao: `${p.detetive} sairá do custo deste dia.`, fn: (m) => onAnularPart(p.id, m) })} />
      ))}
      {parts.filter(x => x.anulado).map(p => (
        <div key={p.id} style={{ ...card, marginTop: 8, padding: 10, opacity: 0.6 }}>
          <div style={{ fontWeight: 600, fontSize: 13, textDecoration: "line-through" }}>{p.detetive} · {brl(partCusto(p))}</div>
          <AnulacaoNota a={p.anulacao} />
        </div>
      ))}

      {/* adicionar detetive ao dia */}
      {!bloqueado && !l.anulado && <>
        {!addDet ? (
          <button onClick={() => setAddDet(true)} style={{ ...btn, background: vazio ? C.primary : "transparent", color: vazio ? "#F3EFE6" : C.primary, fontSize: 13, fontWeight: 700, padding: vazio ? "9px 14px" : "8px 0", marginTop: vazio ? 8 : 4, display: "flex", gap: 5, alignItems: "center" }}><Plus size={15} /> {partsAtv.length ? "Outro detetive neste dia" : "Designar detetive"}</button>
        ) : (
          <div style={{ marginTop: 8 }}>
            <select style={inp} defaultValue="" onChange={(e) => escolherDet(e.target.value)}>
              <option value="">Escolher detetive…</option>
              {detsAtivos.filter(d => !partsAtv.some(p => p.detId === d.id)).map(d => <option key={d.id} value={d.id}>{d.nome} · {brl(d.diariaPadrao)}/dia</option>)}
              <option value="__new">+ novo detetive…</option>
            </select>
            <button onClick={() => setAddDet(false)} style={{ ...btn, background: "transparent", color: C.muted, fontSize: 12, padding: "8px 0 0" }}>Cancelar</button>
          </div>
        )}
      </>}

      {l.anulado && <AnulacaoNota a={l.anulacao} />}
    </div>
  );
}

/* ---------- cartão de uma participação (um detetive num dia) ---------- */
function PartCard({ p, bloqueado, onToggleRepasse, onChangeDiaria, onAddExtra, onAnular }) {
  const [editDiaria, setEditDiaria] = useState(false);
  const [novaDiaria, setNovaDiaria] = useState(p.diaria);
  const [resp, setResp] = useState(""); const [just, setJust] = useState("");
  const [addEx, setAddEx] = useState(false);
  const [nx, setNx] = useState({ descricao: "", valor: "", justificativa: "" });
  const alterada = Number(p.diaria) !== Number(p.diariaPadrao);
  const okDiaria = resp.trim() && just.trim() && Number(novaDiaria) > 0;

  return (
    <div style={{ ...card, marginTop: 8, padding: 12, background: "#FFF" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}><UserCheck size={15} color={C.primary} /><span style={{ fontWeight: 700, fontSize: 14 }}>{p.detetive}</span></div>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <span style={{ fontFamily: mono, fontWeight: 700 }}>{brl(partCusto(p))}</span>
          {!bloqueado && <button onClick={onAnular} style={{ ...btn, background: "transparent", color: C.rust, padding: 2 }} title="Anular participação"><Ban size={15} /></button>}
        </div>
      </div>

      {/* diária (bloqueada por padrão; alterar exige justificativa) */}
      <div style={{ fontSize: 12, color: C.muted, marginTop: 6, fontFamily: mono, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <span>Diária {brl(p.diaria)}{alterada ? ` (padrão ${brl(p.diariaPadrao)})` : ""}</span>
        {!bloqueado && !editDiaria && <button onClick={() => { setNovaDiaria(p.diaria); setEditDiaria(true); }} style={{ ...btn, background: "transparent", color: C.primary, fontSize: 11, padding: 0 }}>alterar</button>}
      </div>
      {alterada && p.alteracaoDiaria && <div style={{ fontSize: 11, color: C.muted, marginTop: 2 }}>Alterada por {p.alteracaoDiaria.responsavel}: {p.alteracaoDiaria.justificativa}</div>}
      {editDiaria && (
        <div style={{ ...card, marginTop: 8, padding: 10, background: C.amberSoft, border: `1px solid ${C.amber}44` }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: C.slate, marginBottom: 6 }}>Alterar diária (fica registrado)</div>
          <input style={{ ...inp, marginBottom: 6 }} type="number" value={novaDiaria} onChange={(e) => setNovaDiaria(e.target.value)} placeholder="Nova diária" />
          <input style={{ ...inp, marginBottom: 6 }} value={resp} onChange={(e) => setResp(e.target.value)} placeholder="Quem está alterando" />
          <input style={{ ...inp, marginBottom: 8 }} value={just} onChange={(e) => setJust(e.target.value)} placeholder="Por quê? (ex: operação mais longe)" />
          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={() => setEditDiaria(false)} style={{ ...btn, flex: 1, background: "#E6E2D8", color: C.slate, padding: "9px" }}>Cancelar</button>
            <button disabled={!okDiaria} onClick={() => { onChangeDiaria(Number(novaDiaria) || 0, { responsavel: resp.trim(), justificativa: just.trim(), dataHora: agora() }); setEditDiaria(false); setResp(""); setJust(""); }}
              style={{ ...btn, flex: 2, background: C.primary, color: "#F3EFE6", padding: "9px", opacity: okDiaria ? 1 : 0.5 }}>Salvar diária</button>
          </div>
        </div>
      )}

      {/* extras do detetive (adicionados depois) */}
      {(p.extras || []).length > 0 && <div style={{ marginTop: 8, paddingLeft: 10, borderLeft: `2px solid ${C.line}` }}>
        {p.extras.map(x => <div key={x.id} style={{ fontSize: 12, color: C.slate }}>• {x.descricao} — {brl(x.valor)}{x.justificativa ? ` (${x.justificativa})` : ""}</div>)}
      </div>}
      {!bloqueado && <>
        {!addEx ? (
          <button onClick={() => setAddEx(true)} style={{ ...btn, background: "transparent", color: C.amber, fontSize: 12, padding: "6px 0", display: "flex", gap: 4, alignItems: "center" }}><Plus size={13} /> Imprevisto / extra (hora, estacionamento…)</button>
        ) : (
          <div style={{ marginTop: 8 }}>
            <div style={{ display: "flex", gap: 8, marginBottom: 6 }}>
              <input style={{ ...inp, flex: 2 }} placeholder="Estacionamento…" value={nx.descricao} onChange={(e) => setNx(s => ({ ...s, descricao: e.target.value }))} />
              <input style={{ ...inp, flex: 1 }} type="number" placeholder="R$" value={nx.valor} onChange={(e) => setNx(s => ({ ...s, valor: e.target.value }))} />
            </div>
            <input style={{ ...inp, marginBottom: 6 }} placeholder="Justificativa (ex: alvo entrou no shopping)" value={nx.justificativa} onChange={(e) => setNx(s => ({ ...s, justificativa: e.target.value }))} />
            <div style={{ display: "flex", gap: 8 }}>
              <button onClick={() => setAddEx(false)} style={{ ...btn, flex: 1, background: "#E6E2D8", color: C.slate, padding: "9px" }}>Cancelar</button>
              <button disabled={!nx.descricao || !nx.valor} onClick={() => { onAddExtra({ id: uid(), descricao: nx.descricao, valor: Number(nx.valor) || 0, justificativa: nx.justificativa }); setNx({ descricao: "", valor: "", justificativa: "" }); setAddEx(false); }}
                style={{ ...btn, flex: 2, background: C.amber, color: C.primary, padding: "9px", opacity: (!nx.descricao || !nx.valor) ? 0.5 : 1 }}>Adicionar</button>
            </div>
          </div>
        )}
        <div style={{ marginTop: 6 }}><Toggle label="Repasse já pago a este detetive?" on={p.repassePago} onChange={onToggleRepasse} /></div>
      </>}
    </div>
  );
}


/* ---------- lista de detetives ---------- */
function Detetives({ det, lans, ops, onSave, onOpen }) {
  const [nome, setNome] = useState(""); const [funcao, setFuncao] = useState(""); const [dp, setDp] = useState("");
  const custoDet = (id) => custoDetetive(id, lans);
  const repassadoDet = (id) => repassadoDetetive(id, lans);
  const opsDoDet = (id) => [...new Set(partsDoDetetive(id, lans).map(p => p._opId))].length;
  return (
    <div><Eyebrow>Equipe</Eyebrow>
      {det.filter(ativo).map(d => {
        const c = custoDet(d.id), r = repassadoDet(d.id);
        return (
          <button key={d.id} onClick={() => onOpen(d)} style={{ ...card, marginBottom: 8, width: "100%", textAlign: "left", cursor: "pointer" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div><div style={{ fontWeight: 700 }}>{d.nome}</div><div style={{ fontSize: 12, color: C.muted }}>{d.funcao || "—"} · diária {brl(d.diariaPadrao)}</div></div>
              <div style={{ textAlign: "right" }}><div style={{ fontFamily: mono, fontWeight: 700 }}>{brl(c)}</div><div style={{ fontSize: 11, color: c - r > 0 ? C.amber : C.green, fontFamily: mono }}>falta {brl(c - r)}</div></div></div>
            <div style={{ fontSize: 11, color: C.muted, marginTop: 6, fontFamily: mono }}>{opsDoDet(d.id)} operação(ões) · toque para ver a ficha</div>
          </button>
        );
      })}
      <Eyebrow>Cadastrar detetive</Eyebrow>
      <div style={card}>
        <TextF label="Nome" value={nome} onChange={setNome} />
        <TextF label="Função / observação" value={funcao} onChange={setFuncao} />
        <TextF label="Diária padrão (R$)" type="number" value={dp} onChange={setDp} ph="350" />
        <button disabled={!nome} onClick={() => { onSave({ id: uid(), nome, funcao, diariaPadrao: Number(dp) || 0, anulado: false }); setNome(""); setFuncao(""); setDp(""); }} style={{ ...primaryBtn, opacity: nome ? 1 : 0.5 }}>Adicionar</button></div>
    </div>
  );
}

/* ---------- ficha do detetive (por operação) ---------- */
function DetetiveDetalhe({ det: d, ops, lans, onBack, onOpenOp }) {
  const meus = useMemo(() => partsDoDetetive(d.id, lans), [d.id, lans]);
  const porOp = useMemo(() => {
    const map = {};
    meus.forEach(p => { (map[p._opId] = map[p._opId] || []).push(p); });
    return Object.entries(map).map(([opId, ps]) => {
      const o = ops.find(x => x.id === opId);
      const custo = ps.reduce((s, p) => s + partCusto(p), 0);
      const repassado = ps.filter(p => p.repassePago).reduce((s, p) => s + partCusto(p), 0);
      return { opId, nome: o?.nome || "Operação removida", status: o?.status, anulada: o?.anulado, dias: ps.length, custo, repassado };
    }).sort((a, b) => (a.nome).localeCompare(b.nome));
  }, [meus, ops]);

  const custoTotal = meus.reduce((s, p) => s + partCusto(p), 0);
  const repassadoTotal = meus.filter(p => p.repassePago).reduce((s, p) => s + partCusto(p), 0);

  return (
    <div>
      <button onClick={onBack} style={{ ...btn, background: "transparent", color: C.primary, display: "flex", gap: 4, alignItems: "center", padding: "14px 0", fontSize: 14 }}><ChevronLeft size={18} /> Detetives</button>
      <div style={{ fontWeight: 800, fontSize: 24 }}>{d.nome}</div>
      <div style={{ color: C.muted, fontSize: 13, marginTop: 4 }}>{d.funcao || "—"} · diária padrão {brl(d.diariaPadrao)}</div>

      <Eyebrow>Resumo financeiro</Eyebrow>
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
        <Kpi label="Custou" value={brl(custoTotal)} />
        <Kpi label="Repassado" value={brl(repassadoTotal)} accent={C.green} />
        <Kpi label="Falta" value={brl(custoTotal - repassadoTotal)} accent={C.amber} />
      </div>

      <Eyebrow>Por operação</Eyebrow>
      {porOp.length === 0 && <Empty texto="Este detetive ainda não tem dias lançados." />}
      {porOp.map(p => (
        <button key={p.opId} onClick={() => onOpenOp(p.opId)} style={{ ...card, width: "100%", textAlign: "left", marginBottom: 8, cursor: "pointer", opacity: p.anulada ? 0.6 : 1 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div style={{ fontWeight: 700, textDecoration: p.anulada ? "line-through" : "none" }}>{p.nome}</div>
            {p.anulada ? <AnuladoChip /> : (p.status && <StatusChip status={p.status} />)}</div>
          <div style={{ fontSize: 12, color: C.muted, marginTop: 6, fontFamily: mono, display: "flex", justifyContent: "space-between" }}>
            <span>{p.dias} dia(s) · custo {brl(p.custo)}</span>
            <span style={{ color: p.custo - p.repassado > 0 ? C.amber : C.green }}>falta {brl(p.custo - p.repassado)}</span>
          </div>
        </button>
      ))}
    </div>
  );
}

/* ---------- escolher novo ---------- */
function ChooseNew({ go }) {
  const opt = (icon, t, sub, scr) => (
    <button onClick={() => go(scr)} style={{ ...card, width: "100%", textAlign: "left", display: "flex", gap: 14, alignItems: "center", marginBottom: 12, cursor: "pointer" }}>
      <div style={{ background: C.primary, borderRadius: 10, padding: 12, color: C.amber }}>{icon}</div>
      <div><div style={{ fontWeight: 700, fontSize: 16 }}>{t}</div><div style={{ fontSize: 12, color: C.muted, marginTop: 2 }}>{sub}</div></div></button>
  );
  return (
    <div><Eyebrow>O que você quer registrar?</Eyebrow>
      {opt(<Briefcase size={20} />, "Nova operação", "Cliente aprovou o orçamento: faturamento, dias contratados e pagamento. Os dias de campo são preenchidos dentro da operação.", "novaOp")}
      {opt(<UserPlus size={20} />, "Novo detetive", "Cadastrar um agente novo com a diária padrão", "detetives")}
    </div>
  );
}

/* ---------- form base ---------- */
const lbl = { fontSize: 12, fontWeight: 700, color: C.slate, marginBottom: 6, display: "block" };
const inp = { width: "100%", padding: "11px 12px", borderRadius: 8, border: `1px solid ${C.line}`, background: "#fff", fontSize: 15, fontFamily: sans, color: C.ink, boxSizing: "border-box" };
function Field({ label, children }) { return <div style={{ marginBottom: 14 }}><label style={lbl}>{label}</label>{children}</div>; }
function TextF({ label, value, onChange, type = "text", ph }) { return <Field label={label}><input style={inp} type={type} value={value} placeholder={ph} onChange={(e) => onChange(e.target.value)} /></Field>; }
function SelF({ label, value, onChange, options }) { return <Field label={label}><select style={inp} value={value} onChange={(e) => onChange(e.target.value)}>{options.map(o => <option key={o.v ?? o} value={o.v ?? o}>{o.t ?? o}</option>)}</select></Field>; }
function FormTop({ title, sub, onCancel }) {
  return <div style={{ paddingTop: 14 }}>
    <button onClick={onCancel} style={{ ...btn, background: "transparent", color: C.primary, display: "flex", gap: 4, alignItems: "center", padding: 0, fontSize: 14, marginBottom: 8 }}><ChevronLeft size={18} /> Voltar</button>
    <div style={{ fontWeight: 800, fontSize: 22 }}>{title}</div>{sub && <div style={{ color: C.muted, fontSize: 13, marginBottom: 4 }}>{sub}</div>}</div>;
}
function Toggle({ label, on, onChange }) {
  return <button onClick={() => onChange(!on)} style={{ ...card, width: "100%", display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10, cursor: "pointer" }}>
    <span style={{ fontWeight: 600, fontSize: 14 }}>{label}</span>
    <span style={{ width: 44, height: 26, borderRadius: 13, background: on ? C.green : "#D8D3C7", position: "relative", flexShrink: 0 }}>
      <span style={{ position: "absolute", top: 3, left: on ? 21 : 3, width: 20, height: 20, borderRadius: 10, background: "#fff", display: "flex", alignItems: "center", justifyContent: "center" }}>{on ? <Check size={12} color={C.green} /> : null}</span></span></button>;
}

/* ---------- editar operação (corrigir dados depois de criada) ---------- */
function EditOperacao({ op, onSave, onCancel }) {
  const [f, setF] = useState({
    cliente: op.cliente || "", celular: op.celular || "", nome: op.nome || "", cidade: op.cidade || "", alvo: op.alvo || "",
    status: op.status || "Ativa", inicio: op.inicio || "", investigacao: op.investigacao ?? "", diasContratados: op.diasContratados ?? "",
    entradaPct: op.entradaPct ?? 70, dataEntrada: op.dataEntrada || "", dataRestante: op.dataRestante || ""
  });
  const set = (k) => (v) => setF(s => ({ ...s, [k]: v }));
  const fat = equipTotal(op) + (Number(f.investigacao) || 0) + extrasClienteTotal(op);
  const ent = fat * ((Number(f.entradaPct) || 0) / 100);
  return (
    <div>
      <FormTop title="Editar operação" sub="Corrigir os dados (não mexe nos dias já lançados)" onCancel={onCancel} />
      <Eyebrow>Cliente</Eyebrow>
      <TextF label="Nome completo" value={f.cliente} onChange={set("cliente")} ph="Cristovia Paes de Souza" />
      <TextF label="Celular" value={f.celular} onChange={set("celular")} ph="(11) 90000-0000" />
      <TextF label="Nome da operação" value={f.nome} onChange={set("nome")} />
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><TextF label="Cidade / local" value={f.cidade} onChange={set("cidade")} /></div>
        <div style={{ flex: 1 }}><TextF label="Alvo / referência" value={f.alvo} onChange={set("alvo")} /></div></div>
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><SelF label="Status" value={f.status} onChange={set("status")} options={["Ativa", "Pausada", "Concluída"]} /></div>
        <div style={{ flex: 1 }}><TextF label="Início" type="date" value={f.inicio} onChange={set("inicio")} /></div></div>

      <Eyebrow>Faturamento</Eyebrow>
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 2 }}><TextF label="Investigação (R$)" type="number" value={f.investigacao} onChange={set("investigacao")} ph="6000" /></div>
        <div style={{ flex: 1 }}><TextF label="Dias contrat." type="number" value={f.diasContratados} onChange={set("diasContratados")} ph="4" /></div></div>
      <div style={{ fontSize: 12, color: C.muted, marginTop: -8, marginBottom: 12, fontFamily: mono }}>Equipamentos e extras são editados na tela da operação. Faturamento atual: {brl(fat)}</div>

      <Eyebrow>Pagamento do cliente</Eyebrow>
      <TextF label="Entrada (%)" type="number" value={f.entradaPct} onChange={set("entradaPct")} />
      <div style={{ fontSize: 12, color: C.muted, marginTop: -8, marginBottom: 12, fontFamily: mono }}>Entrada {brl(ent)} · Restante {brl(fat - ent)}</div>
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><TextF label="Data entrada" type="date" value={f.dataEntrada} onChange={set("dataEntrada")} /></div>
        <div style={{ flex: 1 }}><TextF label="Data restante" type="date" value={f.dataRestante} onChange={set("dataRestante")} /></div></div>

      <button onClick={() => onSave({
        cliente: f.cliente, celular: f.celular, nome: f.nome || firstName(f.cliente) || "Operação", cidade: f.cidade, alvo: f.alvo,
        status: f.status, inicio: f.inicio, investigacao: Number(f.investigacao) || 0,
        diasContratados: f.diasContratados === "" ? "" : (Number(f.diasContratados) || 0),
        entradaPct: Number(f.entradaPct) || 0, dataEntrada: f.dataEntrada, dataRestante: f.dataRestante
      })} style={{ ...primaryBtn, marginTop: 16 }}>Salvar alterações</button>
    </div>
  );
}

/* ---------- nova operação ---------- */
function NovaOperacao({ onSave, onCancel, det, onAddDet }) {
  const [f, setF] = useState({ cliente: "", celular: "", nome: "", cidade: "", alvo: "", status: "Ativa", inicio: "", investigacao: "", diasContratados: "", entradaPct: 70, dataEntrada: "", entradaPaga: false, dataRestante: "", restantePago: false });
  const [equips, setEquips] = useState([]);
  const [neq, setNeq] = useState({ descricao: "", valor: "" });
  const set = (k) => (v) => setF(s => ({ ...s, [k]: v }));
  const eqTot = equips.reduce((s, e) => s + (Number(e.valor) || 0), 0);
  const fat = eqTot + (Number(f.investigacao) || 0);
  const ent = fat * ((Number(f.entradaPct) || 0) / 100);
  const nome = f.nome || firstName(f.cliente) || "Operação";
  const nDias = Number(f.diasContratados) || 0;
  return (
    <div>
      <FormTop title="Nova operação" sub="Cliente aprovou o orçamento" onCancel={onCancel} />
      <Eyebrow>Cliente</Eyebrow>
      <TextF label="Nome completo (pode preencher depois)" value={f.cliente} onChange={set("cliente")} ph="Cristovia Paes de Souza" />
      <TextF label="Celular (pode preencher depois)" value={f.celular} onChange={set("celular")} ph="(11) 90000-0000" />
      <TextF label={`Nome da operação (sugestão: ${firstName(f.cliente) || "—"})`} value={f.nome} onChange={set("nome")} ph={firstName(f.cliente) || "primeiro nome do cliente"} />
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><TextF label="Cidade / local" value={f.cidade} onChange={set("cidade")} ph="Goiânia" /></div>
        <div style={{ flex: 1 }}><TextF label="Alvo / referência" value={f.alvo} onChange={set("alvo")} ph="Wanilde" /></div></div>
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><SelF label="Status" value={f.status} onChange={set("status")} options={["Ativa", "Pausada", "Concluída"]} /></div>
        <div style={{ flex: 1 }}><TextF label="Início" type="date" value={f.inicio} onChange={set("inicio")} /></div></div>

      <Eyebrow>Faturamento</Eyebrow>
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 2 }}><TextF label="Investigação (R$)" type="number" value={f.investigacao} onChange={set("investigacao")} ph="6000" /></div>
        <div style={{ flex: 1 }}><TextF label="Dias contrat." type="number" value={f.diasContratados} onChange={set("diasContratados")} ph="4" /></div></div>
      {nDias > 0 && f.inicio && <div style={{ fontSize: 12, color: C.muted, marginTop: -8, marginBottom: 12, fontFamily: mono }}>Serão criados {nDias} dia(s) a partir de {fmtDate(f.inicio)}, prontos pra preencher dentro da operação.</div>}
      {nDias > 0 && !f.inicio && <div style={{ fontSize: 12, color: C.rust, marginTop: -8, marginBottom: 12 }}>Defina a data de início para gerar os dias com as datas certas.</div>}

      <label style={lbl}>Equipamentos</label>
      {equips.map((e, i) => (
        <div key={i} style={{ ...card, padding: "8px 12px", marginBottom: 6, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <span style={{ fontSize: 14 }}>{e.descricao}</span>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}><span style={{ fontFamily: mono, fontWeight: 700 }}>{brl(e.valor)}</span>
            <button onClick={() => setEquips(equips.filter((_, j) => j !== i))} style={{ ...btn, background: "transparent", color: C.muted, padding: 2 }}><X size={15} /></button></div></div>
      ))}
      <div style={{ display: "flex", gap: 8, marginBottom: 10 }}>
        <input style={{ ...inp, flex: 2 }} placeholder="Rastreador tag…" value={neq.descricao} onChange={(e) => setNeq(s => ({ ...s, descricao: e.target.value }))} />
        <input style={{ ...inp, flex: 1 }} type="number" placeholder="R$" value={neq.valor} onChange={(e) => setNeq(s => ({ ...s, valor: e.target.value }))} />
        <button onClick={() => { if (neq.descricao && neq.valor) { setEquips([...equips, { descricao: neq.descricao, valor: Number(neq.valor) || 0, data: f.inicio }]); setNeq({ descricao: "", valor: "" }); } }}
          style={{ ...btn, background: C.amber, color: C.primary, padding: "0 14px" }}><Plus size={18} /></button>
      </div>
      <div style={{ ...card, background: C.amberSoft, border: `1px solid ${C.amber}44`, display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
        <span style={{ fontWeight: 700, color: C.slate }}>Faturamento total</span><span style={{ fontFamily: mono, fontWeight: 800 }}>{brl(fat)}</span></div>

      <Eyebrow>Pagamento do cliente</Eyebrow>
      <TextF label="Entrada (%)" type="number" value={f.entradaPct} onChange={set("entradaPct")} />
      <div style={{ fontSize: 12, color: C.muted, marginTop: -8, marginBottom: 12, fontFamily: mono }}>Entrada {brl(ent)} · Restante {brl(fat - ent)}</div>
      <div style={{ display: "flex", gap: 10 }}>
        <div style={{ flex: 1 }}><TextF label="Data entrada" type="date" value={f.dataEntrada} onChange={set("dataEntrada")} /></div>
        <div style={{ flex: 1 }}><TextF label="Data restante" type="date" value={f.dataRestante} onChange={set("dataRestante")} /></div></div>
      <Toggle label="Entrada já recebida?" on={f.entradaPaga} onChange={set("entradaPaga")} />
      <Toggle label="Restante já recebido?" on={f.restantePago} onChange={set("restantePago")} />
      <button onClick={() => onSave({ id: uid(), ...f, nome, diasContratados: nDias || "", equipamentos: equips.map(e => ({ id: uid(), anulado: false, ...e })), extrasCliente: [], detetives: [], anulado: false }, nDias)}
        style={{ ...primaryBtn, marginTop: 16 }}>Criar operação{nDias > 0 ? ` (${nDias} dias)` : ""}</button>
    </div>
  );
}
/* ---------- nav ---------- */
function BottomNav({ screen, go, onNew }) {
  const item = (icon, label, scr, active) => (
    <button onClick={() => go(scr)} style={{ ...btn, background: "transparent", flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: 3, padding: "8px 0", color: active ? C.primary : C.muted }}>{icon}<span style={{ fontSize: 10, fontWeight: 600 }}>{label}</span></button>
  );
  return (
    <div style={{ position: "fixed", bottom: 0, left: 0, right: 0, maxWidth: 480, margin: "0 auto", background: C.card, borderTop: `1px solid ${C.line}`, display: "flex", alignItems: "center", padding: "0 8px", height: 64 }}>
      {item(<Home size={20} />, "Painel", "painel", screen === "painel" || screen === "op")}
      {item(<Users size={20} />, "Detetives", "detetives", screen === "detetives" || screen === "detDetalhe")}
      <button onClick={onNew} style={{ ...btn, background: C.amber, color: C.primary, width: 54, height: 54, borderRadius: 27, display: "flex", alignItems: "center", justifyContent: "center", margin: "0 6px", boxShadow: "0 4px 12px rgba(0,0,0,.18)" }}><Plus size={26} /></button>
      {item(<Briefcase size={20} />, "Novo", "novo", screen === "novo" || screen === "novaOp" || screen === "novoLan")}
      <div style={{ flex: 1 }} />
    </div>
  );
}
