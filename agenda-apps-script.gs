/**
 * Agenda compartilhada da loja Br Serv PVE.
 * Cole este código em Extensões > Apps Script de uma planilha Google
 * e publique como "App da Web" (Executar como: você; Quem pode acessar: Qualquer pessoa).
 *
 * Aba "Pedidos": cada pedido feito na loja vira uma linha.
 *   Mude a coluna Status para "Confirmado" quando o Pix cair,
 *   ou para "Cancelado" para liberar o horário de novo.
 * Aba "Bloqueios": escreva data (AAAA-MM-DD) e hora (ex.: 14:00) para fechar um horário.
 *   Escreva só a data, sem hora, para fechar o dia inteiro.
 */

const ABA_PEDIDOS = 'Pedidos';
const ABA_BLOQUEIOS = 'Bloqueios';
const CAB_PEDIDOS = ['Recebido em', 'Pedido', 'Entrega (data)', 'Entrega (hora)', 'Nick', 'Servidor', 'WhatsApp', 'Itens', 'Total (R$)', 'Status'];

function aba_(nome, cab) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(cab);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cab.length).setFontWeight('bold');
  }
  return sh;
}

function txt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function hora_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
  const s = String(v == null ? '' : v).trim();
  return /^\d:\d\d$/.test(s) ? '0' + s : s;
}

// Horários ocupados: pedidos não cancelados + bloqueios do dono
function ocupados_() {
  const res = { ocupados: [], diasFechados: [] };
  const ped = aba_(ABA_PEDIDOS, CAB_PEDIDOS).getDataRange().getValues().slice(1);
  ped.forEach(r => {
    if (String(r[9]).toLowerCase().indexOf('cancel') === 0) return;
    if (r[2] && r[3]) res.ocupados.push(txt_(r[2]) + ' ' + hora_(r[3]));
  });
  const bl = aba_(ABA_BLOQUEIOS, ['Data (AAAA-MM-DD)', 'Hora (vazio = dia todo)', 'Motivo']).getDataRange().getValues().slice(1);
  bl.forEach(r => {
    if (!r[0]) return;
    if (r[1]) res.ocupados.push(txt_(r[0]) + ' ' + hora_(r[1]));
    else res.diasFechados.push(txt_(r[0]));
  });
  return res;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_(ocupados_());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    const data = String(p.data || ''), hora = String(p.hora || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !/^\d{2}:\d{2}$/.test(hora)) return json_({ ok: false, erro: 'horario_invalido' });
    const o = ocupados_();
    if (o.ocupados.indexOf(data + ' ' + hora) >= 0 || o.diasFechados.indexOf(data) >= 0) return json_({ ok: false, erro: 'ocupado', ...o });
    const corta = (s, n) => String(s || '').slice(0, n).replace(/^[=+\-@]/, "'$&");
    aba_(ABA_PEDIDOS, CAB_PEDIDOS).appendRow([
      new Date(), corta(p.pedido, 30), data, "'" + hora, corta(p.nick, 60), corta(p.servidor, 80),
      corta(p.whatsapp, 30), corta(p.itens, 2000), Number(p.total) || 0, 'Aguardando Pix'
    ]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
