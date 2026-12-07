/**
 * Hall da Fama + agenda (versão 2).
 * Cole este arquivo como um ARQUIVO NOVO no Apps Script (botão + ao lado de "Arquivos" > Script).
 * Ele substitui o doGet e o doPost do primeiro arquivo, então não precisa apagar nada lá.
 *
 * Ranking MENSAL: soma os pedidos com Status "Confirmado" feitos no mês atual, por nick.
 * Vira o mês, o ranking zera sozinho (os pedidos antigos continuam na planilha).
 * Na aba Pedidos, a coluna "Hall da Fama" fica "Sim" ou "Não" conforme o cliente escolheu.
 * O site mostra só o nick e a quantidade de compras, nunca valores.
 * Tickets da roleta: cada código (PED...-A/R/D ou EVT...) só pode ser usado 1 vez, em qualquer celular.
 */

const CAB_PEDIDOS_V2 = ['Recebido em', 'Pedido', 'Entrega (data)', 'Entrega (hora)', 'Nick', 'Servidor', 'WhatsApp', 'Itens', 'Total (R$)', 'Status', 'Hall da Fama'];

function abaPedidosV2_() {
  const sh = aba_(ABA_PEDIDOS, CAB_PEDIDOS_V2);
  if (sh.getRange(1, 11).getValue() === '') sh.getRange(1, 11).setValue('Hall da Fama').setFontWeight('bold');
  return sh;
}

function ranking_() {
  const linhas = abaPedidosV2_().getDataRange().getValues().slice(1);
  const tz = Session.getScriptTimeZone();
  const mesAtual = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const mapa = {};
  linhas.forEach(r => {
    if (!(r[0] instanceof Date) || Utilities.formatDate(r[0], tz, 'yyyy-MM') !== mesAtual) return;
    if (String(r[9]).toLowerCase().indexOf('confirm') !== 0) return;
    if (String(r[10]).toLowerCase().indexOf('n') === 0) return; // "Não" = não quer aparecer
    const nick = String(r[4] || '').trim();
    if (!nick) return;
    const k = nick.toLowerCase();
    if (!mapa[k]) mapa[k] = { nick: nick.slice(0, 30), total: 0, pedidos: 0 };
    mapa[k].total += Number(r[8]) || 0;
    mapa[k].pedidos += 1;
  });
  return Object.keys(mapa).map(k => mapa[k])
    .sort((a, b) => b.total - a.total || b.pedidos - a.pedidos)
    .slice(0, 10)
    .map(x => ({ nick: x.nick, pedidos: x.pedidos }));
}

function doGet() {
  const o = ocupados_();
  o.ranking = ranking_();
  return json_(o);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    const data = String(p.data || ''), hora = String(p.hora || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !/^\d{2}:\d{2}$/.test(hora)) return json_({ ok: false, erro: 'horario_invalido' });
    // Ticket da roleta: cada código só vale 1 vez (pedido Cancelado libera o ticket de novo)
    const tk = String(p.ticket || '').toUpperCase().replace(/[^A-Z0-9-]/g, '').slice(0, 30);
    if (tk) {
      const sh = abaPedidosV2_(), n = sh.getLastRow() - 1;
      if (n > 0) {
        const usado = sh.getRange(2, 8, n, 3).getValues().some(r =>
          String(r[0]).toUpperCase().indexOf('(TICKET ' + tk + ')') >= 0 && String(r[2]).toLowerCase().indexOf('cancel') !== 0);
        if (usado) return json_({ ok: false, erro: 'ticket_usado' });
      }
    }
    const o = ocupados_();
    if (o.ocupados.indexOf(data + ' ' + hora) >= 0 || o.diasFechados.indexOf(data) >= 0) return json_({ ok: false, erro: 'ocupado', ...o });
    const corta = (s, n) => String(s || '').slice(0, n).replace(/^[=+\-@]/, "'$&");
    abaPedidosV2_().appendRow([
      new Date(), corta(p.pedido, 30), data, "'" + hora, corta(p.nick, 60), corta(p.servidor, 80),
      corta(p.whatsapp, 30), corta(p.itens, 2000), Number(p.total) || 0, 'Aguardando Pix', p.hall === false ? 'Não' : 'Sim'
    ]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
