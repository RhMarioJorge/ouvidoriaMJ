/**
 * Ouvidoria Interna — backend (Google Apps Script)
 *
 * O que faz:
 *  - Recebe as respostas do formulário (index.html) via POST
 *  - Grava cada resposta como uma linha na aba "Respostas"
 *  - Gera um número de protocolo sequencial (OUV-2026-0001, 0002, ...)
 *  - Devolve esse protocolo pro formulário mostrar na tela de confirmação
 *
 * Onde colar: Extensões → Apps Script (dentro da planilha), substituindo
 * o conteúdo do arquivo Code.gs padrão.
 */

const SHEET_NAME = 'Respostas';

function doGet(e) {
  return jsonOrText_('Ouvidoria ativa - endpoint OK.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);

    if (!data.tipo || !data.mensagem) {
      return jsonResponse_({ ok: false, error: 'Campos obrigatórios ausentes (tipo, mensagem).' });
    }

    const sheet = getSheet_();
    const anonimo = !!data.anonimo;
    const protocolo = gerarProtocolo_(sheet);

    sheet.appendRow([
      new Date(),
      protocolo,
      sanitize_(data.tipo),
      anonimo ? 'Sim' : 'Não',
      anonimo ? '' : sanitize_(data.nome || ''),
      anonimo ? '' : sanitize_(data.contato || ''),
      sanitize_(data.setorOrigem || ''),
      sanitize_(data.setorRelacionado || ''),
      sanitize_(data.mensagem)
    ]);

    return jsonResponse_({ ok: true, protocolo: protocolo });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Impede que texto começando com = + - @ (ou tab/CR) seja interpretado
// como fórmula pelo Google Sheets quando a planilha é aberta.
function sanitize_(value) {
  const text = String(value);
  if (/^[=+\-@\t\r]/.test(text)) {
    return "'" + text;
  }
  return text;
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Data/Hora', 'Protocolo', 'Tipo', 'Anônimo', 'Nome',
      'Contato', 'Setor de origem', 'Setor relacionado', 'Mensagem'
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function gerarProtocolo_(sheet) {
  const year = new Date().getFullYear();
  const seq = sheet.getLastRow(); // linha do cabeçalho já conta como 1, então isso vira o nº sequencial da resposta
  return 'OUV-' + year + '-' + String(seq).padStart(4, '0');
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonOrText_(text) {
  return ContentService.createTextOutput(text)
    .setMimeType(ContentService.MimeType.TEXT);
}
