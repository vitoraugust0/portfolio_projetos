/**
 * Recebe as respostas da Pesquisa de Satisfação Prospera em uma Planilha Google.
 *
 * Como usar:
 * 1. Crie uma Planilha Google nova.
 * 2. Menu Extensões > Apps Script. Apague o conteúdo e cole este arquivo.
 * 3. Clique em Implantar > Nova implantação > Tipo "App da Web".
 *      Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * 4. Copie a URL gerada (termina em /exec) e cole na constante ENDPOINT
 *    do arquivo pesquisa-prospera.html.
 *
 * As respostas vão para a aba "Respostas" e cada pessoa indicada vira uma
 * linha na aba "Indicações" (pronta para a equipe comercial).
 */

const COLUNAS_RESPOSTAS = [
  "data_resposta", "cliente_nome", "cliente_empresa", "nps", "nps_categoria",
  "satisfacao_geral", "tempo_cliente", "nota_atendimento", "nota_comunicacao",
  "nota_agilidade", "nota_conhecimento", "nota_custo_beneficio", "expectativa",
  "recontrataria", "pontos_fortes", "melhorias", "qtd_indicacoes"
];

const COLUNAS_INDICACOES = [
  "data_resposta", "indicado_por", "empresa_de_quem_indicou", "pode_citar_nome",
  "consentimento_indicacao", "nome", "telefone", "email", "empresa", "relacao", "status"
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const indicacoes = data.indicacoes || [];
    data.qtd_indicacoes = indicacoes.length;

    const respostas = aba_("Respostas", COLUNAS_RESPOSTAS);
    respostas.appendRow(COLUNAS_RESPOSTAS.map(c => data[c] ?? ""));

    if (indicacoes.length) {
      const abaInd = aba_("Indicações", COLUNAS_INDICACOES);
      indicacoes.forEach(ind => {
        abaInd.appendRow([
          data.data_resposta, data.cliente_nome || "", data.cliente_empresa || "",
          data.pode_citar_nome, data.consentimento_indicacao,
          ind.nome, ind.telefone, ind.email, ind.empresa, ind.relacao, "Novo"
        ]);
      });
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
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
