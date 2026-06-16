import { supabase } from "./supabase";

const TABLES = {
  spc_det: "spc_det",
  spc_ops: "spc_ops",
  spc_lan: "spc_lan"
};

function tableFor(key) {
  const table = TABLES[key];
  if (!table) throw new Error(`Coleção desconhecida: ${key}`);
  return table;
}

function ensureArray(value) {
  return Array.isArray(value) ? value : [];
}

function normalizeRows(items) {
  return ensureArray(items)
    .filter((item) => item && item.id)
    .map((item) => ({
      id: String(item.id),
      data: item,
      updated_at: new Date().toISOString()
    }));
}

async function readCollection(key) {
  const table = tableFor(key);
  const { data, error } = await supabase
    .from(table)
    .select("data, updated_at")
    .order("updated_at", { ascending: true });

  if (error) throw error;
  return (data || []).map((row) => row.data).filter(Boolean);
}

export async function fetchAll() {
  const [det, ops, lans] = await Promise.all([
    readCollection("spc_det"),
    readCollection("spc_ops"),
    readCollection("spc_lan")
  ]);
  return { det, ops, lans };
}

async function upsertCollection(key, items) {
  const table = tableFor(key);
  const rows = normalizeRows(items);
  if (rows.length === 0) return;

  const { error } = await supabase
    .from(table)
    .upsert(rows, { onConflict: "id" });
  if (error) throw error;
}

// Salva/atualiza os itens existentes sem apagar outros registros.
// Isso evita que um usuário com a tela desatualizada apague sem querer algo criado por outro usuário.
export function persist(key, value) {
  upsertCollection(key, value).catch((error) => {
    console.error("Erro ao salvar no Supabase:", error);
    if (typeof window !== "undefined") {
      window.alert("Não consegui salvar no banco. Confira a internet, o Supabase e as permissões da tabela.");
    }
  });
}

export async function clearAll() {
  // Lançamentos primeiro para manter a limpeza organizada.
  for (const key of ["spc_lan", "spc_ops", "spc_det"]) {
    const table = tableFor(key);
    const { error } = await supabase.from(table).delete().neq("id", "");
    if (error) throw error;
  }
}

// Use somente para importar backup ou carregar exemplos, pois substitui a base inteira.
export async function replaceAll({ det = [], ops = [], lans = [] }) {
  await clearAll();
  await upsertCollection("spc_det", det);
  await upsertCollection("spc_ops", ops);
  await upsertCollection("spc_lan", lans);
}

export function subscribeAll(onChange) {
  const channel = supabase
    .channel("spc-operacoes-realtime")
    .on("postgres_changes", { event: "*", schema: "public", table: "spc_det" }, onChange)
    .on("postgres_changes", { event: "*", schema: "public", table: "spc_ops" }, onChange)
    .on("postgres_changes", { event: "*", schema: "public", table: "spc_lan" }, onChange)
    .subscribe();

  return () => {
    supabase.removeChannel(channel);
  };
}
