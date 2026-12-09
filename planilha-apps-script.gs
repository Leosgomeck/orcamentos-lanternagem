/**
 * Cole este código na planilha: Extensões > Apps Script.
 * Depois: Implantar > Nova implantação > Tipo "App da Web"
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * Copie o link que termina em /exec e cole no app (⚙︎ > Planilha).
 */
var COLUNAS = ['numero','data','nome','telefone','cpf','email','placa','marca','modelo','tipo',
  'descricao','itens','subtotal','desconto','total','prazo','pagamento','obs','fotos','enviado_por'];
var TITULOS = ['Nº','Data','Nome','Telefone','CPF','E-mail','Placa','Marca','Modelo','Tipo',
  'Descrição','Itens','Subtotal','Desconto','Total','Prazo','Pagamento','Observações','Fotos','Enviado por'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orçamentos')
          || SpreadsheetApp.getActiveSpreadsheet().insertSheet('Orçamentos');
    if (sh.getLastRow() === 0) { sh.appendRow(TITULOS); sh.setFrozenRows(1); }
    var d = JSON.parse(e.postData.contents);
    var row = COLUNAS.map(function (c) {
      var v = d[c] == null ? '' : d[c];
      if (c === 'telefone' || c === 'cpf') v = "'" + v; // mantém zeros e formatação
      if (c === 'enviado_por') v = v === 'wa' ? 'WhatsApp' : (v === 'email' ? 'E-mail' : v);
      return v;
    });
    sh.appendRow(row);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
