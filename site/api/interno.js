// Acesso interno (time Piaseg), protegido por senha no cabeçalho x-senha.
// GET -> lista completa · POST {unidade, mes, tipo, pontos, motivo, lancado_por} · DELETE ?id=&por=
const { sql, garantir, senhaOk } = require("./_db");

const TIPOS = ["Propostas", "Endosso", "Sinistro"];
const MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];

module.exports = async (req, res) => {
  res.setHeader("Cache-Control", "no-store");
  if (!senhaOk(req)) { res.status(401).json({ erro: "senha inválida" }); return; }
  try {
    await garantir();
    if (req.method === "GET") {
      const ano = parseInt(req.query.ano || "2027", 10);
      const r = await sql`select * from campanha_penalidades where ano = ${ano} order by criado_em desc`;
      res.status(200).json(r); return;
    }
    if (req.method === "POST") {
      let b = req.body;
      if (typeof b === "string") { try { b = JSON.parse(b); } catch { b = {}; } }
      b = b || {};
      const unidade = String(b.unidade || "").trim();
      const mes = String(b.mes || "");
      const pontos = parseInt(b.pontos, 10);
      const motivo = String(b.motivo || "").trim();
      const por = String(b.lancado_por || "").trim();
      const ano = parseInt(b.ano || "2027", 10);
      const tipo = String(b.tipo || "");
      if (!TIPOS.includes(tipo)) { res.status(400).json({ erro: "escolha o tipo: Propostas, Endosso ou Sinistro" }); return; }
      if (!unidade || unidade.length > 120) { res.status(400).json({ erro: "informe a unidade" }); return; }
      if (!MESES.includes(mes)) { res.status(400).json({ erro: "mês inválido" }); return; }
      if (!(pontos > 0 && pontos <= 1000)) { res.status(400).json({ erro: "pontos devem ser um número positivo" }); return; }
      if (!motivo || motivo.length > 500) { res.status(400).json({ erro: "informe o motivo" }); return; }
      if (!por || por.length > 80) { res.status(400).json({ erro: "informe quem está lançando" }); return; }
      const r = await sql`insert into campanha_penalidades (ano, unidade, mes, tipo, pontos, motivo, lancado_por)
        values (${ano}, ${unidade}, ${mes}, ${tipo}, ${pontos}, ${motivo}, ${por}) returning *`;
      res.status(200).json(r[0]); return;
    }
    if (req.method === "DELETE") {
      const id = parseInt(req.query.id, 10);
      const por = String(req.query.por || "").trim().slice(0, 80);
      if (!id || !por) { res.status(400).json({ erro: "informe o id e quem está excluindo" }); return; }
      // exclusão lógica: o registro fica guardado (histórico), só deixa de contar
      const r = await sql`update campanha_penalidades set excluido_em = now(), excluido_por = ${por}
        where id = ${id} and excluido_em is null returning id`;
      res.status(r.length ? 200 : 404).json(r.length ? { ok: true } : { erro: "não encontrado" }); return;
    }
    res.status(405).json({ erro: "método não permitido" });
  } catch (e) {
    console.error(e); res.status(500).json({ erro: "falha no banco" });
  }
};
