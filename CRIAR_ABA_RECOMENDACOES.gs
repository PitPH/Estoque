/**
 * Cria/preenche a aba RECOMENDAÇÕES no Google Sheets atual.
 * Origem: Planilha1 (Santa Helena) e Planilha2 (Biomatrix).
 * Não modifica nem limpa os dados das abas originais.
 * Os códigos de disco e anel ficam vazios para preenchimento com base na sacaria.
 */
function criarAbaRecomendacoes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Abra o Apps Script por Extensões > Apps Script dentro da planilha de estoque.');

  const origens = [
    { nome: 'Planilha1', marca: 'Santa Helena' },
    { nome: 'Planilha2', marca: 'Biomatrix' }
  ];
  const produtos = [];

  origens.forEach(function (origem) {
    const fonte = ss.getSheetByName(origem.nome);
    if (!fonte) {
      const nomes = ss.getSheets().map(function (s) { return s.getName(); }).join(', ');
      throw new Error('Não encontrei a aba "' + origem.nome + '". Abas encontradas: ' + nomes);
    }

    const dados = fonte.getDataRange().getDisplayValues();
    const linhaCabecalho = dados.findIndex(function (linha) {
      return linha.some(function (celula) {
        return normalizarRecomendacao_(celula).indexOf('descricao') !== -1;
      });
    });
    if (linhaCabecalho < 0) {
      throw new Error('Não encontrei a coluna DESCRIÇÃO na aba ' + origem.nome + '.');
    }

    const colunaProduto = dados[linhaCabecalho].findIndex(function (celula) {
      return normalizarRecomendacao_(celula).indexOf('descricao') !== -1;
    });

    for (let i = linhaCabecalho + 1; i < dados.length; i++) {
      const produto = String(dados[i][colunaProduto] || '').replace(/\\s+/g, ' ').trim();
      if (produto) produtos.push([origem.marca, produto, '', '', '', '', '', '']);
    }
  });

  // Remove possíveis linhas duplicadas vindas da planilha de origem.
  const unicos = [];
  const chavesFonte = new Set();
  produtos.forEach(function (linha) {
    const chave = normalizarRecomendacao_(linha[0]) + '|' + normalizarRecomendacao_(linha[1]);
    if (!chavesFonte.has(chave)) {
      chavesFonte.add(chave);
      unicos.push(linha);
    }
  });

  const cabecalhos = [[
    'MARCA', 'PRODUTO',
    'SOCIDISCO - DISCO', 'SOCIDISCO - ANEL',
    'APOLLO - DISCO', 'APOLLO - ANEL',
    'SCHERER - DISCO', 'SCHERER - ANEL'
  ]];

  let destino = ss.getSheetByName('RECOMENDAÇÕES');
  const abaNova = !destino;
  if (abaNova) destino = ss.insertSheet('RECOMENDAÇÕES');

  if (abaNova || destino.getLastRow() === 0) {
    destino.getRange('A1:H1').merge();
    destino.getRange('A1').setValue('RECOMENDAÇÕES DE DISCO E ANEL');
    destino.getRange('A2:H2').merge();
    destino.getRange('A2').setValue('Preencha os códigos conforme as informações da sacaria. Não insira recomendações por suposição.');
    destino.getRange(4, 1, 1, 8).setValues(cabecalhos);
  } else {
    const cabecalhoAtual = destino.getRange(4, 1, 1, 8).getDisplayValues()[0];
    const confere = cabecalhos[0].every(function (valor, i) {
      return normalizarRecomendacao_(cabecalhoAtual[i]) === normalizarRecomendacao_(valor);
    });
    if (!confere) {
      throw new Error('A aba RECOMENDAÇÕES já existe, mas os títulos da linha 4 não correspondem ao modelo. Não alterei nenhum dado existente.');
    }
  }

  // Acrescenta somente produtos que ainda não estejam cadastrados.
  const ultimaLinha = destino.getLastRow();
  const existentes = new Set();
  if (ultimaLinha >= 5) {
    destino.getRange(5, 1, ultimaLinha - 4, 2).getDisplayValues().forEach(function (linha) {
      if (linha[0] && linha[1]) {
        existentes.add(normalizarRecomendacao_(linha[0]) + '|' + normalizarRecomendacao_(linha[1]));
      }
    });
  }
  const faltantes = unicos.filter(function (linha) {
    return !existentes.has(normalizarRecomendacao_(linha[0]) + '|' + normalizarRecomendacao_(linha[1]));
  });

  if (faltantes.length) {
    const primeiraLinha = Math.max(5, destino.getLastRow() + 1);
    destino.getRange(primeiraLinha, 1, faltantes.length, 8).setValues(faltantes);
  }

  // Formatação sem apagar ou substituir os valores já preenchidos.
  destino.setFrozenRows(4);
  destino.setColumnWidth(1, 130);
  destino.setColumnWidth(2, 310);
  for (let c = 3; c <= 8; c++) destino.setColumnWidth(c, 165);
  destino.setRowHeight(1, 32);
  destino.setRowHeight(2, 34);
  destino.setRowHeight(4, 38);
  destino.getRange('A1:H1').setBackground('#1F4E3D').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(15).setHorizontalAlignment('center').setVerticalAlignment('middle');
  destino.getRange('A2:H2').setBackground('#EAF2EC').setFontColor('#355E48').setFontStyle('italic').setWrap(true).setVerticalAlignment('middle');
  destino.getRange('A4:H4').setBackground('#2F6B4F').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  if (destino.getLastRow() >= 5) destino.getRange(5, 1, destino.getLastRow() - 4, 8).setVerticalAlignment('middle').setWrap(true);

  SpreadsheetApp.flush();
  const gid = destino.getSheetId();
  const urlTsv = 'https://docs.google.com/spreadsheets/d/e/2PACX-1vQz_gOb3ZTdN5SaQEauupmuHEqG685ZtR8lfWlRgxvDD2p9i1bdVdOExGEoTkCfyfUkKr4m1eqVwAG6/pub?gid=' + gid + '&single=true&output=tsv';
  ss.toast('Aba RECOMENDAÇÕES pronta. GID: ' + gid, 'Estoque CD Itumbiara/GO', 10);
  SpreadsheetApp.getUi().alert(
    'Aba RECOMENDAÇÕES criada/atualizada com sucesso!\\n\\n' +
    'Produtos encontrados: ' + unicos.length + '\\n' +
    'Novos produtos adicionados: ' + faltantes.length + '\\n' +
    'GID da aba: ' + gid + '\\n\\n' +
    'Próximo passo: publique a aba RECOMENDAÇÕES na Web em formato TSV.\\n\\n' +
    'Link TSV após a publicação:\\n' + urlTsv
  );
}

function normalizarRecomendacao_(valor) {
  return String(valor || '')
    .normalize('NFD')
    .replace(/[\\u0300-\\u036f]/g, '')
    .toLowerCase()
    .replace(/\\s+/g, ' ')
    .trim();
}
