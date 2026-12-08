// -- DESCOBRIR ÍNDICE DE COLUNA --

function teste() {
  var url = PropertiesService.getScriptProperties().getProperty("PLANILHA_URL"); //VARIÁVEL DE AMBIENTE 

if (!url) {
  throw new Error("PLANILHA_URL não configurada.");
}

var planilha = SpreadsheetApp.openByUrl(url);
var cabecalho = planilha.getSheetByName("CONTROLE").getRange("A:AK").getValues()[0];

  function colunaPorNome(colunaAlvo) {
    for (var i = 0; i < cabecalho.length; i++) {
      if (colunaAlvo == cabecalho[i]) {
        return i;
      }
    }
    return -1;
  }

  Logger.log(colunaPorNome('NOME DO ALUNO'));
  Logger.log(colunaPorNome('PROCESSO SEI'));
  Logger.log(colunaPorNome('VALOR TOTAL'));
  Logger.log(colunaPorNome('STATUS NO APP WEB'));
  Logger.log(colunaPorNome('OB'));
  Logger.log(colunaPorNome('DATA OB'));
  Logger.log(colunaPorNome('Diárias'));
  Logger.log(colunaPorNome('Passagens'));
  Logger.log(colunaPorNome('Taxa de inscrição'));
  Logger.log(colunaPorNome('DATA DA SOLICITAÇÃO'));
}

//https://www.youtube.com/watch?v=X-zK7rjoXsA
