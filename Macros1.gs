/*
Licença MIT

Copyright (c) 2023 RENATA VERAS VENTURIM

MIT License

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

**Atribution Clause:**
Users of this software are required to maintain the original credits and attributions of the project in any copies or derivatives of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
*/

function getUsuarioAtual() {
return Session.getEffectiveUser().getEmail();
}
// --- CONFIGURAÇÕES GERAIS ---
var nomeguia = "CONTROLE";

// Função para abrir a planilha de forma centralizada
function getSpreadsheet() {
var url = PropertiesService.getScriptProperties().getProperty("PLANILHA_URL");
if (!url) {
throw new Error("A URL da planilha não foi configurada. Verifique as propriedades do script.");
}
return SpreadsheetApp.openByUrl(url);
}


//checar usuário------------------------
function checkUsuarioUFF() {
const user = Session.getActiveUser().getEmail();
if (!user || !/^[^@\s]+@(?:[a-z0-9-]+\.)+uff\.br$/i.test(user.trim())) {
throw new Error("Acesso restrito");
}
return user.trim().toLowerCase();
}

//-----limit rating
function checkRateLimit(userEmail) {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(10000)) {
    throw new Error("Não foi possível validar o limite de consultas. Tente novamente.");
  }

  try {
    const cache = CacheService.getScriptCache();
    const key = 'req_' + userEmail;
    const count = parseInt(cache.get(key) || 0, 10);

    if (count >= 5) {
      throw new Error("Você excedeu o limite de requisições. Tente novamente mais tarde.");
    }

    cache.put(key, (count + 1).toString(), 600);

  } finally {
    lock.releaseLock();
  }
}
//---------------------------------
// Função principal de pesquisa
function PesquisarDados(criteriopesquisa) {

  // 1. Validar o usuário antes de acessar a planilha
  const user = checkUsuarioUFF();

  // 2. Aplicar limite de consultas
  checkRateLimit(user);

  // 3. Acessar a planilha somente após as verificações
  var planilha = getSpreadsheet();
  var guia = planilha.getSheetByName(nomeguia);

  if (!guia) {
    throw new Error("A guia '" + nomeguia + "' não foi encontrada.");
  }

  var cabecalho = guia.getRange(1, 1, 1, guia.getLastColumn()).getValues()[0];

  function colunaPorNome(nomeColuna) {
    for (var i = 0; i < cabecalho.length; i++) {
      if (nomeColuna === cabecalho[i]) return i;
    }
    return -1;
  }

  var guiadados = guia;
//var dados = guiadados.getRange(2, 1, guiadados.getLastRow() - 1, 36).getValues();
var dados = guiadados.getRange(  2,  1,  guiadados.getLastRow() - 1,  guiadados.getLastColumn()).getValues();
// Sanitização do input: remove símbolos indesejados, mantém letras, números e espaços
var termoPesquisa = criteriopesquisa
.toString()
.replace(/[^\wÀ-ú\s]/gi, "") // remove caracteres especiais
.trim()
.toUpperCase();

// Pré-calcula índices de coluna para performance
var idxNome = colunaPorNome('NOME DO ALUNO');
var idxSei = colunaPorNome('PROCESSO SEI');
var idxValor = colunaPorNome('VALOR TOTAL');
var idxStatus = colunaPorNome('STATUS NO APP WEB');
var idxOB = colunaPorNome('OB');
var idxDataOB = colunaPorNome('DATA OB');
var idxDiarias = colunaPorNome('Diárias');
var idxPassagens = colunaPorNome('Passagens');
var idxTaxa = colunaPorNome('Taxa de inscrição');
var idxDataSolic = colunaPorNome('DATA DA SOLICITAÇÃO');

// TESTE
//Logger.log("Última coluna: " + guiadados.getLastColumn());
//Logger.log("Índice DATA SOLIC: " + idxDataSolic);
//Logger.log("Número de colunas lidas: " + dados[0].length);

//Logger.log("Última coluna: " + guiadados.getLastColumn());
//Logger.log("Número de colunas lidas: " + dados[0].length);

//Logger.log("idxNome: " + idxNome);
//Logger.log("idxSei: " + idxSei);
//Logger.log("idxValor: " + idxValor);
//Logger.log("idxStatus: " + idxStatus);
//Logger.log("idxOB: " + idxOB);
//Logger.log("idxDataOB: " + idxDataOB);
//Logger.log("idxDiarias: " + idxDiarias);
//Logger.log("idxPassagens: " + idxPassagens);
//Logger.log("idxTaxa: " + idxTaxa);
//Logger.log("idxDataSolic: " + idxDataSolic);

//Logger.log("Cabeçalho completo: " + JSON.stringify(cabecalho));
  
var resultados = [];

for (var linha = 0; linha < dados.length; linha++) {
var nome = dados[linha][idxNome]?.toString().replace(/[^\wÀ-ú\s]/gi, "").trim().toUpperCase();
var sei = dados[linha][idxSei]?.toString().replace(/[^\wÀ-ú\s]/gi, "").trim().toUpperCase();

if (nome === termoPesquisa || sei === termoPesquisa) {
  
  var Carregar = {};
  Carregar.Campo1 = dados[linha][idxNome];
  Carregar.Campo2 = dados[linha][idxNome];
  Carregar.Campo3 = dados[linha][idxSei];
  Carregar.Campo4 = dados[linha][idxValor]?.toLocaleString("pt-BR");
  Carregar.Campo5 = dados[linha][idxStatus];
  Carregar.Campo6 = dados[linha][idxOB];
  Carregar.Campo7 = dados[linha][idxDataOB]
    ? Utilities.formatDate(new Date(dados[linha][idxDataOB]), Session.getScriptTimeZone(), "dd/MM/yyyy")
    : "";
  Carregar.Campo8 = dados[linha][idxDiarias];
  Carregar.Campo9 = dados[linha][idxPassagens];
  Carregar.Campo10 = dados[linha][idxTaxa];
  Carregar.Campo11 = dados[linha][idxDataSolic]
    ? Utilities.formatDate(new Date(dados[linha][idxDataSolic]), Session.getScriptTimeZone(), "dd/MM/yyyy")
    : "";

  resultados.push(Carregar);
}


}

return resultados.length > 0 ? resultados : ["Não encontrado!"];
}

