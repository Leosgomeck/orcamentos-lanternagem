/**
 * Funciona de dois jeitos: colado direto em script.google.com (projeto novo; a planilha
 * "Orçamentos Lanternagem" é criada sozinha no seu Drive) ou dentro de uma planilha
 * (Extensões > Apps Script). Apague o que estiver lá e cole tudo.
 *
 * PRIMEIRA VEZ: Implantar > Nova implantação > Tipo "App da Web"
 *   Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 *   Copie o link que termina em /exec e cole no app (Ajustes > Planilha).
 *
 * SE JÁ TINHA IMPLANTADO ANTES (para manter o mesmo link):
 *   Implantar > Gerenciar implantações > lápis (editar) > Versão: "Nova versão" > Implantar.
 *   O Google vai pedir autorização para Drive e Gmail: é para guardar o PDF e mandar o e-mail.
 *
 * O que este código faz:
 *   - grava cada orçamento numa linha da aba "Orçamentos";
 *   - guarda o PDF do orçamento na pasta "Orçamentos PDF" do seu Google Drive,
 *     com link de visualização para o cliente abrir pelo WhatsApp;
 *   - se o cliente tiver e-mail, manda o PDF anexado pelo seu Gmail.
 */
var COLUNAS = ['numero','data','nome','telefone','cpf','email','placa','marca','modelo','tipo',
  'descricao','itens','subtotal','desconto','total','prazo','pagamento','obs','fotos','enviado_por'];
var TITULOS = ['Nº','Data','Nome','Telefone','CPF','E-mail','Placa','Marca','Modelo','Tipo',
  'Descrição','Itens','Subtotal','Desconto','Total','Prazo','Pagamento','Observações','Fotos','Enviado por'];
var PASTA = 'Orçamentos PDF';

function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  if (d.acao === 'pdf') return json(enviarPdf(d));
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = planilha();
    var sh = ss.getSheetByName('Orçamentos') || ss.insertSheet('Orçamentos');
    if (sh.getLastRow() === 0) { sh.appendRow(TITULOS); sh.setFrozenRows(1); }
    var row = COLUNAS.map(function (c) {
      var v = d[c] == null ? '' : d[c];
      if (c === 'telefone' || c === 'cpf') v = "'" + v; // mantém zeros e formatação
      if (c === 'enviado_por') v = v === 'wa' ? 'WhatsApp' : (v === 'email' ? 'E-mail' : v);
      return v;
    });
    sh.appendRow(row);
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function enviarPdf(d) {
  var blob = Utilities.newBlob(Utilities.base64Decode(d.pdf), 'application/pdf', d.nome || 'Orcamento.pdf');
  var pastas = DriveApp.getFoldersByName(PASTA);
  var pasta = pastas.hasNext() ? pastas.next() : DriveApp.createFolder(PASTA);
  var arq = pasta.createFile(blob);
  arq.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var res = { ok: true, url: 'https://drive.google.com/file/d/' + arq.getId() + '/view', email: false };
  if (d.email) {
    try {
      MailApp.sendEmail({ to: d.email, subject: d.assunto || 'Orçamento', body: d.corpo || '',
        attachments: [blob], name: d.oficina || undefined });
      res.email = true;
    } catch (err) {
      res.erro = String(err && err.message || err);
    }
  }
  return res;
}

/** Usa a planilha onde o código está; se for projeto avulso, cria (uma vez) "Orçamentos Lanternagem". */
function planilha() {
  var ativa = null;
  try { ativa = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ativa) return ativa;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('PLANILHA_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var nova = SpreadsheetApp.create('Orçamentos Lanternagem');
  props.setProperty('PLANILHA_ID', nova.getId());
  return nova;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Rode uma vez pelo editor (botão Executar) se quiser autorizar Drive e Gmail antes de usar o app. */
function autorizar() {
  planilha();
  DriveApp.getRootFolder();
  MailApp.getRemainingDailyQuota();
}
