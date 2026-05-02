/**
 * Salva as parcelas na planilha.
 * Colunas: A=ID | B=Nome | C=Valor | D=Parcela | E=1ºVenc | F=DataVenc | G=Pago?
 */
function salvarDadosNaPlanilha(dados) {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  var aba = planilha.getSheetByName('Financeiro');

  if (!aba) throw new Error('A aba Financeiro não foi encontrada');

  var qtdParcelas = Number(dados.qtd_parcelas) || 1;
  var dataBase = new Date(dados.data_primeiro_vencimento);

  if (isNaN(dataBase.getTime())) {
    throw new Error('Data de vencimento inválida: ' + dados.data_primeiro_vencimento);
  }

  // Grava "Pendente" para não pagas e "Sim" para pagas — nunca deixa vazio
  var foiPago = String(dados.statuspendencia || "").toLowerCase() === "sim";

  for (var i = 0; i < qtdParcelas; i++) {
    var dataParcela = new Date(dataBase);
    dataParcela.setMonth(dataParcela.getMonth() + i);

    var proximoId = gerarNovoID(aba);
    var novaLinha = aba.getLastRow() + 1;

    aba.appendRow([
      proximoId,                          // A - ID
      dados.nome_divida,                  // B - Nome da Dívida
      Number(dados.valor_parcela),        // C - Valor da Parcela
      "",                                 // D - Parcela (definida abaixo como texto puro)
      dataBase,                           // E - Data do 1º Vencimento
      dataParcela,                        // F - Data de Vencimento desta parcela
      foiPago ? "Sim" : "Pendente"        // G - Pago? (nunca vazio)
    ]);

    // Força célula D como texto para evitar que "1/1" seja interpretado como data
    var celulaParcela = aba.getRange(novaLinha, 4);
    celulaParcela.setNumberFormat("@");
    celulaParcela.setValue((i + 1) + "/" + qtdParcelas);
  }
}

/**
 * Gera o próximo ID lendo o estado atual da aba em tempo real.
 * Recebe o objeto aba diretamente para evitar releitura desnecessária.
 */
function gerarNovoID(aba) {
  var ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) return 1;

  var valores = aba.getRange("A2:A" + ultimaLinha).getValues();
  var ultimoId = 0;

  for (var i = valores.length - 1; i >= 0; i--) {
    var valor = valores[i][0];
    if (valor !== "" && !isNaN(Number(valor)) && Number(valor) > 0) {
      ultimoId = Number(valor);
      break;
    }
  }

  return ultimoId + 1;
}

/**
 * Busca despesas com filtros dinâmicos.
 * Status é calculado no backend com base na coluna G e na data — sem depender de fórmulas.
 *
 * filtroStatus:
 *   "Pendente" → traz "A Vencer" e "Vencida"
 *   "Sim"      → traz apenas "Pago"
 *   "Todos"    → traz tudo
 */
function buscarDespesas(mes, ano, filtroStatus) {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Financeiro');
  if (!aba) throw new Error('Aba Financeiro não encontrada');

  var dados = aba.getDataRange().getValues();

  var hoje = new Date();
  hoje.setHours(0, 0, 0, 0);

  var mesAlvo    = (mes  !== undefined && mes  !== null) ? Number(mes) - 1  : hoje.getMonth();
  var anoAlvo    = (ano  !== undefined && ano  !== null) ? Number(ano)       : hoje.getFullYear();
  var statusAlvo = filtroStatus || "Pendente";

  var resultado = [];

  for (var i = 1; i < dados.length; i++) {
    var linha = dados[i];
    if (!linha[0] && !linha[1]) continue;

    var vencimento = new Date(linha[5]);
    if (isNaN(vencimento.getTime())) continue;
    vencimento.setHours(0, 0, 0, 0);

    if (vencimento.getMonth() !== mesAlvo || vencimento.getFullYear() !== anoAlvo) continue;

    var colG    = String(linha[6] || "").trim().toLowerCase();
    var foiPago = (colG === "sim");

    var statusReal;
    if (foiPago) {
      statusReal = "Pago";
    } else if (vencimento < hoje) {
      statusReal = "Vencida";
    } else {
      statusReal = "A Vencer";
    }

    var statusBate =
      statusAlvo === "Todos" ||
      (statusAlvo === "Sim"      && statusReal === "Pago") ||
      (statusAlvo === "Pendente" && statusReal !== "Pago");

    if (!statusBate) continue;

    resultado.push({
      id:         linha[0],
      nome:       String(linha[1] || ""),
      valor:      Number(linha[2]) || 0,
      parcela:    String(linha[3] || ""),
      vencimento: Utilities.formatDate(vencimento, Session.getScriptTimeZone(), "dd/MM/yyyy"),
      status:     statusReal
    });
  }

  // --- NOVA LÓGICA DE ORDENAÇÃO AQUI ---
  resultado.sort(function(a, b) {
    // Converte as strings "dd/MM/yyyy" de volta para objetos Date para comparar
    var partesA = a.vencimento.split('/');
    var partesB = b.vencimento.split('/');
    
    var dataA = new Date(partesA[2], partesA[1] - 1, partesA[0]);
    var dataB = new Date(partesB[2], partesB[1] - 1, partesB[0]);
    
    return dataA.getTime() - dataB.getTime(); // Ordem crescente
  });
  // -------------------------------------

  console.log(resultado);
  return resultado;
}
/**
 * Marca uma parcela como paga (coluna G = "Sim").
 */
function marcarComoPago(id) {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Financeiro');
  var dados = aba.getDataRange().getValues();

  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === String(id).trim()) {
      aba.getRange(i + 1, 7).setValue("Sim"); // coluna G
      return "Sucesso: Item " + id + " marcado como pago.";
    }
  }
  return "Erro: ID " + id + " não encontrado.";
}

/**
 * Exclui uma parcela pelo ID.
 */
function excluirParcela(id) {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Financeiro');
  var dados = aba.getDataRange().getValues();

  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === String(id).trim()) {
      aba.deleteRow(i + 1);
      return "Sucesso: Parcela " + id + " excluída.";
    }
  }
  return "Erro: ID " + id + " não encontrado.";
}