// GET /api/penalidades?ano=2027 -> [{unidade, mes, pontos}]  (público: sem motivo)
const { sql, garantir } = require("./_db");

module.exports = async (req, res) => {
  const ano = parseInt(req.query.ano || "2027", 10);
  try {
    await garantir();
    const r = await sql`select unidade, mes, sum(pontos)::int as pontos from campanha_penalidades
      where ano = ${ano} and excluido_em is null group by unidade, mes order by unidade, mes`;
    res.setHeader("Cache-Control", "no-store");
    res.status(200).json(r);
  } catch (e) {
    console.error(e); res.status(500).json({ erro: "falha no banco" });
  }
};
