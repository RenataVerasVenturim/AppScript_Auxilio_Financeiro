// -- DESCOBRIR ÍNDICE DE COLUNA --

var cabecalho= (SpreadsheetApp.openById("1KnZ60DMsFZm5II_th32miAnC8m6-glfSIxaBlDVdr8A").getSheetByName("CONTROLE").getRange('A:AK').getValues())[0];
//1r0RxeKmcMMMsSN0ofYv_NhRQ8Uz3VNwYJeUEAaO5Xa8

function colunaPorNome(colunaAlvo){
  for (i=0;i<cabecalho.length; i++){
    if (colunaAlvo==cabecalho[i]){
      return i;
    }
  }
  return -1
}

function teste(){
  Logger.log(colunaPorNome('NOME DO ALUNO'))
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

teste()

//https://www.youtube.com/watch?v=X-zK7rjoXsA
