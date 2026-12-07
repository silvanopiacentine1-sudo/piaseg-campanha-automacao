// Penalidades da Campanha (Postgres do Render "piaseg-leads-db", tabela própria).
// Lançadas pelo time interno em /interno; o painel público só lê unidade/mês/pontos.
const crypto = require("crypto");
const postgres = require("postgres");

const sql = globalThis.__sqlCamp || (globalThis.__sqlCamp = postgres(process.env.DATABASE_URL, { ssl: "require", max: 3, idle_timeout: 20 }));

let pronto = null;
function garantir() {
  pronto = pronto || (async () => {
    await sql`create table if not exists campanha_penalidades (
      id serial primary key,
      ano int not null,
      unidade text not null,
      mes text not null,
      pontos int not null check (pontos > 0),
      motivo text not null,
      lancado_por text,
      criado_em timestamptz not null default now(),
      excluido_em timestamptz,
      excluido_por text)`;
    await sql`alter table campanha_penalidades add column if not exists tipo text`;
  })().catch(e => { pronto = null; throw e; });
  return pronto;
}

function senhaOk(req) {
  const esperada = process.env.ADMIN_SENHA || "";
  const recebida = String(req.headers["x-senha"] || "");
  if (!esperada || recebida.length !== esperada.length) return false;
  return crypto.timingSafeEqual(Buffer.from(recebida), Buffer.from(esperada));
}

module.exports = { sql, garantir, senhaOk };
