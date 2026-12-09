/**
 * Recebe as respostas da Pesquisa de Satisfação Prospera em uma Planilha Google
 * e, a cada nova resposta:
 *   1. grava a resposta na aba "Respostas";
 *   2. grava cada pessoa indicada na aba "Indicações";
 *   3. atualiza a aba "Relatório" (NPS, médias, distribuição, totais);
 *   4. envia um e-mail com o relatório individual da resposta (opcional).
 *
 * Como usar:
 * 1. Crie uma Planilha Google nova.
 * 2. Menu Extensões > Apps Script. Apague o conteúdo e cole este arquivo.
 * 3. Preencha EMAIL_RELATORIO abaixo com o e-mail que deve receber os relatórios.
 * 4. Clique em Implantar > Nova implantação > Tipo "App da Web".
 *      Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 *    (o Google vai pedir autorização para acessar a planilha e enviar e-mails)
 * 5. Copie a URL gerada (termina em /exec) e cole na constante ENDPOINT
 *    do arquivo pesquisa-prospera.html.
 */

// E-mail(s) que recebem o relatório de cada resposta. Separe vários por vírgula.
// Deixe "" para não enviar e-mail.
const EMAIL_RELATORIO = "";

const COLUNAS_RESPOSTAS = [
  "data_resposta", "cliente_nome", "cliente_telefone", "cliente_empresa", "nps", "nps_categoria",
  "satisfacao_geral", "tempo_cliente", "nota_atendimento", "nota_comunicacao",
  "nota_agilidade", "nota_conhecimento", "nota_custo_beneficio", "expectativa",
  "recontrataria", "pontos_fortes", "melhorias", "qtd_indicacoes"
];

const COLUNAS_INDICACOES = [
  "data_resposta", "indicado_por", "telefone_de_quem_indicou", "empresa_de_quem_indicou",
  "pode_citar_nome", "consentimento_indicacao",
  "nome", "telefone", "email", "empresa", "relacao", "status"
];

const NOTAS = [
  ["nota_atendimento", "Qualidade do atendimento"],
  ["nota_comunicacao", "Clareza na comunicação"],
  ["nota_agilidade", "Agilidade / tempo de resposta"],
  ["nota_conhecimento", "Conhecimento técnico da equipe"],
  ["nota_custo_beneficio", "Custo-benefício"]
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const indicacoes = data.indicacoes || [];
    data.qtd_indicacoes = indicacoes.length;

    aba_("Respostas", COLUNAS_RESPOSTAS).appendRow(COLUNAS_RESPOSTAS.map(c => data[c] ?? ""));

    if (indicacoes.length) {
      const abaInd = aba_("Indicações", COLUNAS_INDICACOES);
      indicacoes.forEach(ind => abaInd.appendRow([
        data.data_resposta, data.cliente_nome || "", data.cliente_telefone || "",
        data.cliente_empresa || "", data.pode_citar_nome, data.consentimento_indicacao,
        ind.nome, ind.telefone, ind.email, ind.empresa, ind.relacao, "Novo"
      ]));
    }

    atualizarRelatorio();
    if (EMAIL_RELATORIO) enviarRelatorioIndividual_(data, indicacoes);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/** Recalcula a aba "Relatório" com base em todas as respostas. Pode ser rodada manualmente. */
function atualizarRelatorio() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const resp = ss.getSheetByName("Respostas");
  if (!resp || resp.getLastRow() < 2) return;

  const valores = resp.getDataRange().getValues();
  const cab = valores.shift();
  const col = nome => cab.indexOf(nome);
  const linhas = valores.filter(r => r[col("nps")] !== "");
  const total = linhas.length;

  const nps = linhas.map(r => Number(r[col("nps")]));
  const promotores = nps.filter(n => n >= 9).length;
  const neutros = nps.filter(n => n >= 7 && n <= 8).length;
  const detratores = nps.filter(n => n <= 6).length;
  const scoreNps = Math.round(((promotores - detratores) / total) * 100);

  const media = c => {
    const v = linhas.map(r => Number(r[col(c)])).filter(n => n > 0);
    return v.length ? v.reduce((a, b) => a + b, 0) / v.length : "";
  };
  const contar = c => {
    const m = {};
    linhas.forEach(r => { const v = r[col(c)] || "(sem resposta)"; m[v] = (m[v] || 0) + 1; });
    return Object.entries(m).sort((a, b) => b[1] - a[1]);
  };
  const totalIndic = linhas.reduce((s, r) => s + Number(r[col("qtd_indicacoes")] || 0), 0);

  let rel = ss.getSheetByName("Relatório");
  if (!rel) rel = ss.insertSheet("Relatório", 0);
  rel.clear();

  const out = [];
  const titulo = t => out.push([t, "", ""], ["", "", ""]);
  out.push(["RELATÓRIO – PESQUISA DE SATISFAÇÃO PROSPERA", "", ""]);
  out.push(["Atualizado em", new Date().toLocaleString("pt-BR"), ""]);
  out.push(["", "", ""]);

  titulo("VISÃO GERAL");
  out.push(["Total de respostas", total, ""]);
  out.push(["NPS (−100 a 100)", scoreNps, classificarNps_(scoreNps)]);
  out.push(["Promotores (9–10)", promotores, pct_(promotores, total)]);
  out.push(["Neutros (7–8)", neutros, pct_(neutros, total)]);
  out.push(["Detratores (0–6)", detratores, pct_(detratores, total)]);
  out.push(["Indicações recebidas", totalIndic, ""]);
  out.push(["", "", ""]);

  titulo("MÉDIA DAS NOTAS (1 a 5)");
  NOTAS.forEach(([c, nome]) => {
    const m = media(c);
    out.push([nome, m === "" ? "" : Math.round(m * 100) / 100, ""]);
  });
  out.push(["", "", ""]);

  [["satisfacao_geral", "SATISFAÇÃO GERAL"], ["expectativa", "EXPECTATIVAS"],
   ["recontrataria", "VOLTARIA A CONTRATAR"], ["tempo_cliente", "TEMPO DE CLIENTE"]]
    .forEach(([c, t]) => {
      titulo(t);
      contar(c).forEach(([v, n]) => out.push([v, n, pct_(n, total)]));
      out.push(["", "", ""]);
    });

  titulo("ÚLTIMAS SUGESTÕES DE MELHORIA");
  linhas.filter(r => r[col("melhorias")]).slice(-10).reverse()
    .forEach(r => out.push([r[col("cliente_nome")], r[col("melhorias")], r[col("data_resposta")]]));

  rel.getRange(1, 1, out.length, 3).setValues(out);
  rel.getRange("A1").setFontSize(14).setFontWeight("bold").setFontColor("#0f7a5c");
  out.forEach((r, i) => {
    if (i > 2 && r[0] && r[0] === r[0].toUpperCase() && r[1] === "" && r[2] === "")
      rel.getRange(i + 1, 1, 1, 3).setFontWeight("bold").setBackground("#e6f4ef");
  });
  rel.setColumnWidth(1, 300).setColumnWidth(2, 380).setColumnWidth(3, 160);
  rel.getRange("B:B").setWrap(true).setHorizontalAlignment("left");
}

function enviarRelatorioIndividual_(d, indicacoes) {
  const cor = d.nps_categoria === "Promotor" ? "#0f7a5c" : d.nps_categoria === "Neutro" ? "#d4a017" : "#c0392b";
  const linha = (k, v) => `<tr><td style="padding:6px 12px;color:#5f6f6a">${k}</td><td style="padding:6px 12px"><b>${esc_(v || "—")}</b></td></tr>`;
  const estrelas = n => n ? "★".repeat(n) + "☆".repeat(5 - n) + ` (${n})` : "—";

  let html = `<div style="font-family:Arial,sans-serif;max-width:620px">
    <h2 style="color:#0f7a5c;margin-bottom:4px">Nova resposta – Pesquisa de Satisfação</h2>
    <p style="color:#5f6f6a;margin-top:0">${esc_(d.data_resposta)}</p>
    <p style="font-size:18px">NPS: <b style="color:${cor}">${d.nps} – ${d.nps_categoria}</b></p>
    <h3>Cliente</h3><table>${linha("Nome", d.cliente_nome)}${linha("Telefone", d.cliente_telefone)}${linha("Empresa", d.cliente_empresa)}${linha("Tempo de cliente", d.tempo_cliente)}</table>
    <h3>Avaliação</h3><table>${linha("Satisfação geral", d.satisfacao_geral)}
    ${NOTAS.map(([c, n]) => `<tr><td style="padding:6px 12px;color:#5f6f6a">${n}</td><td style="padding:6px 12px;color:#f2b01e">${estrelas(Number(d[c]))}</td></tr>`).join("")}
    ${linha("Expectativas", d.expectativa)}${linha("Voltaria a contratar", d.recontrataria)}</table>
    <h3>Comentários</h3><table>${linha("O que mais gosta", d.pontos_fortes)}${linha("O que melhorar", d.melhorias)}</table>`;

  if (indicacoes.length) {
    html += `<h3>Indicações (${indicacoes.length})</h3>
      <p style="color:#5f6f6a">Consentimento dos indicados: <b>${d.consentimento_indicacao}</b> · Pode citar quem indicou: <b>${d.pode_citar_nome}</b></p>
      <table border="1" cellspacing="0" cellpadding="6" style="border-collapse:collapse;border-color:#d9e2df">
      <tr style="background:#e6f4ef"><th>Nome</th><th>Telefone</th><th>E-mail</th><th>Empresa</th><th>Relação</th></tr>
      ${indicacoes.map(i => `<tr><td>${esc_(i.nome)}</td><td>${esc_(i.telefone)}</td><td>${esc_(i.email)}</td><td>${esc_(i.empresa)}</td><td>${esc_(i.relacao)}</td></tr>`).join("")}
      </table>`;
  }
  html += `<p style="margin-top:24px"><a href="${SpreadsheetApp.getActiveSpreadsheet().getUrl()}">Abrir planilha com o relatório geral</a></p></div>`;

  MailApp.sendEmail({
    to: EMAIL_RELATORIO,
    subject: `[Pesquisa Prospera] ${d.nps_categoria} (NPS ${d.nps}) – ${d.cliente_nome}` +
      (indicacoes.length ? ` · ${indicacoes.length} indicação(ões)` : ""),
    htmlBody: html
  });
}

function aba_(nome, colunas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(colunas);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, colunas.length).setFontWeight("bold").setBackground("#e6f4ef");
  }
  return sh;
}

function classificarNps_(n) {
  if (n >= 75) return "Zona de excelência";
  if (n >= 50) return "Zona de qualidade";
  if (n >= 0) return "Zona de aperfeiçoamento";
  return "Zona crítica";
}
function pct_(n, t) { return t ? Math.round((n / t) * 1000) / 10 + "%" : ""; }
function esc_(s) { return String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])); }
