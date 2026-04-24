function salvarDadosNaPlanilha(dados) {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  var aba = planilha.getSheetByName('Financeiro');

  //chamando a função de gerar id passando a aba e a coluna 
  var proximoId = gerarNovoID('Financeiro')


  // 3. Adiciona a linha com o ID gerado automaticamente
  aba.appendRow([
    proximoId,
    dados.descricao,
    dados.parcelas,
    dados.parcelasPagas,
    dados.valorParcela,
    dados.dataVencimento,
    `=(C${aba.getLastRow() + 1}-D${aba.getLastRow() + 1})*E${aba.getLastRow() + 1}`, //formula direto no codigo 
    dados.statusMes
  ]);
}

//Função para gerar id aleatoriamente 
/**
 * Gera um novo ID autoincrementável.
 * @param {string} nomeDaPlanilha - Nome da aba onde o contador está.
 * @param {string} celulaContador - Endereço da célula (ex: 'Z1').
 * @returns {number} O novo ID gerado.
 */
function gerarNovoID(nomeDaPlanilha) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(nomeDaPlanilha);

  const ultimaLinha = aba.getLastRow();

  if (ultimaLinha < 2) return 1; // só cabeçalho

  const valores = aba.getRange("A2:A" + ultimaLinha).getValues();

  let ultimoId = 0;

  for (let i = valores.length - 1; i >= 0; i--) {
    const valor = valores[i][0];

    if (valor !== "" && !isNaN(valor)) {
      ultimoId = Number(valor);
      break;
    }
  }

  return ultimoId + 1;
}
// Exemplo de como chamar a função:
function testarSalvamento() {
  var dadosExemplo = {

    descricao: "Compra de texte",
    parcelas: 10,
    parcelasPagas: 2,
    valorParcela: 150.00,
    dataVencimento: "2026-05-15",
    statusMes: "Pendente"
  };

  salvarDadosNaPlanilha(dadosExemplo);
}