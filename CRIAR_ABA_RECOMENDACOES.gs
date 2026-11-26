/**
 * Cria uma aba RECOMENDAÇÕES no arquivo principal do Google Sheets.
 * Lê os nomes dos produtos de Planilha1 (Santa Helena) e Planilha2 (Biomatrix).
 * Não altera as abas originais e não inventa códigos de disco/anel.
 */
function criarAbaRecomendacoes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nomeAba = "RECOMENDAÇÕES";
  const existente = ss.getSheetByName(nomeAba);

  if (existente) {
    const gidExistente = existente.getSheetId();
    const urlExistente = montarUrlPublicada_(gidExistente);
    SpreadsheetApp.getUi().alert(
      "A aba RECOMENDAÇÕES já existe. Nenhum dado foi sobrescrito.\n\n" +
      "GID: " + gidExistente + "\n\n" +
      "Depois de publicar essa aba em TSV, use este endereço no aplicativo:\n" + urlExistente
    );
    return;
  }

  const origens = [
    { nome: "Planilha1", marca: "Santa Helena" },
    { nome: "Planilha2", marca: "Biomatrix" }
  ];
  const produtos = [];

  origens.forEach(origem => {
    const fonte = ss.getSheetByName(origem.nome);
    if (!fonte) throw new Error('Não encontrei a aba "' + origem.nome + '".');

    const ultimaLinha = fonte.getLastRow();
    if (ultimaLinha < 4) return;

    const nomes = fonte.getRange(4, 1, ultimaLinha - 3, 1).getDisplayValues();
    nomes.forEach(linha => {
      const produto = String(linha[0] || "").trim();
      if (produto) produtos.push([origem.marca, produto, "", "", "", "", "", ""]);
    });
  });

  const aba = ss.insertSheet(nomeAba);
  aba.getRange("A1:H1").merge();
  aba.getRange("A1").setValue("RECOMENDAÇÕES DE DISCO E ANEL");
  aba.getRange("A2:H2").merge();
  aba.getRange("A2").setValue(
    "Preencha os códigos conforme as informações da sacaria. Não foram inseridas recomendações técnicas automaticamente."
  );

  const cabecalhos = [[
    "MARCA", "PRODUTO",
    "SOCIDISCO - DISCO", "SOCIDISCO - ANEL",
    "APOLLO - DISCO", "APOLLO - ANEL",
    "SCHERER - DISCO", "SCHERER - ANEL"
  ]];
  aba.getRange(4, 1, 1, 8).setValues(cabecalhos);

  if (produtos.length) {
    aba.getRange(5, 1, produtos.length, 8).setValues(produtos);
    aba.getRange(4, 1, produtos.length + 1, 8).createFilter();
  }

  aba.setFrozenRows(4);
  aba.setColumnWidth(1, 130);
  aba.setColumnWidth(2, 310);
  for (let c = 3; c <= 8; c++) aba.setColumnWidth(c, 165);
  aba.setRowHeight(1, 32);
  aba.setRowHeight(2, 34);
  aba.setRowHeight(4, 38);

  aba.getRange("A1:H1")
    .setBackground("#1F4E3D").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(16)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  aba.getRange("A2:H2")
    .setBackground("#EAF2EC").setFontColor("#355E48")
    .setFontStyle("italic").setWrap(true).setVerticalAlignment("middle");
  aba.getRange("A4:H4")
    .setBackground("#2F6B4F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center")
    .setVerticalAlignment("middle").setWrap(true);
  if (produtos.length) {
    aba.getRange(5, 1, produtos.length, 8)
      .setVerticalAlignment("middle").setWrap(true);
    aba.getRange(5, 1, produtos.length, 8)
      .applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREEN);
  }

  const gid = aba.getSheetId();
  const url = montarUrlPublicada_(gid);
  SpreadsheetApp.getUi().alert(
    "A aba RECOMENDAÇÕES foi criada com " + produtos.length + " produtos.\n\n" +
    "GID da nova aba: " + gid + "\n\n" +
    "Agora publique a aba RECOMENDAÇÕES em Arquivo > Compartilhar > Publicar na Web, escolhendo TSV.\n\n" +
    "Endereço para conectar ao aplicativo:\n" + url
  );
}

function montarUrlPublicada_(gid) {
  return "https://docs.google.com/spreadsheets/d/e/2PACX-1vQz_gOb3ZTdN5SaQEauupmuHEqG685ZtR8lfWlRgxvDD2p9i1bdVdOExGEoTkCfyfUkKr4m1eqVwAG6/pub?gid=" +
    gid + "&single=true&output=tsv";
}
