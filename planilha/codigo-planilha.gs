/**
 * LojARK: pedidos + agenda + Hall da Fama (versão 3).
 * COMO INSTALAR: no Apps Script, abra o arquivo "Novo script.gs", apague tudo e cole este no lugar.
 * O arquivo "Site ark.gs" continua como está (este usa funções dele: aba_, txt_, hora_, json_).
 * Depois: Implantar > Gerenciar implantações > lápis > Versão: Nova versão > Implantar.
 *
 * O que ele faz:
 * - "Aguardando Pix" segura o horário por 24 horas. Depois disso o horário volta a ficar livre no site
 *   (o pedido continua na planilha). "Confirmado" segura para sempre; "Cancelado" libera na hora.
 * - O total é calculado aqui, pela aba "Preços". Mudou preço no site? Mude também nessa aba.
 * - Se o cliente trocar os itens ou o horário antes de pagar, a mesma linha do pedido é atualizada.
 * - Coluna "Alerta": tudo que você precisa conferir antes de entregar.
 */

const HORAS_SEM_PAGAR = 24;     // por quantas horas um pedido sem Pix confirmado segura o horário
const PEDIDO_MINIMO = 1.99;     // igual ao PEDIDO_MIN do site
const MAX_SEM_PAGAR = 3;        // pedidos sem pagar ao mesmo tempo, por WhatsApp ou nick
const DIAS_A_FRENTE = 16;       // o site mostra 14 dias
const ABA_PRECOS = 'Preços';    // colunas: Código, Item, Preço, Roleta (A = Âmbar, R = Recursos, D = Dinos: dá 1 giro grátis; G5 = pacote de 5 giros)
const CAB_PEDIDOS_V3 = ['Recebido em', 'Pedido', 'Entrega (data)', 'Entrega (hora)', 'Nick', 'Servidor', 'WhatsApp', 'Itens', 'Total (R$)', 'Status', 'Hall da Fama', 'Roleta', 'Giros', 'Prêmios da roleta', 'Alerta'];

function abaPedidosV3_() {
  const sh = aba_(ABA_PEDIDOS, CAB_PEDIDOS_V3);
  for (let c = 11; c <= CAB_PEDIDOS_V3.length; c++) {
    if (sh.getRange(1, c).getValue() === '') sh.getRange(1, c).setValue(CAB_PEDIDOS_V3[c - 1]).setFontWeight('bold');
  }
  return sh;
}

// Pedidos da planilha, já lidos. n = número da linha
function pedidos_() {
  const agora = Date.now();
  return abaPedidosV3_().getDataRange().getValues().slice(1).map((r, i) => {
    const st = String(r[9]).trim().toLowerCase();
    const aguardando = st === '' || st.indexOf('aguard') === 0;
    const venceu = aguardando && r[0] instanceof Date && agora - r[0].getTime() > HORAS_SEM_PAGAR * 3600000;
    return {
      n: i + 2, pedido: String(r[1]).trim(), slot: r[2] && r[3] ? txt_(r[2]) + ' ' + hora_(r[3]) : '',
      nick: limpaNick_(r[4]), fone: soDigitos_(r[6]), aguardando: aguardando, venceu: venceu,
      segura: st.indexOf('cancel') !== 0 && !venceu
    };
  });
}

function limpaNick_(s) { return String(s || '').toLowerCase().replace(/[\s_]/g, ''); }
function soDigitos_(s) { return String(s || '').replace(/\D/g, ''); }
function corta_(s, n) { return String(s == null ? '' : s).slice(0, n).replace(/^[=+\-@]/, "'$&"); }

function bloqueios_() {
  const res = { horas: [], dias: [] };
  aba_(ABA_BLOQUEIOS, ['Data (AAAA-MM-DD)', 'Hora (vazio = dia todo)', 'Motivo']).getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0]) return;
    if (r[1]) res.horas.push(txt_(r[0]) + ' ' + hora_(r[1])); else res.dias.push(txt_(r[0]));
  });
  return res;
}

function agenda_(peds) {
  const b = bloqueios_();
  return { ocupados: peds.filter(x => x.segura && x.slot).map(x => x.slot).concat(b.horas), diasFechados: b.dias };
}

// Aba Preços: { p0: {nome, preco}, ... } ou null se a aba não existir
function precos_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_PRECOS);
  if (!sh) return null;
  const m = {};
  sh.getDataRange().getValues().slice(1).forEach(r => {
    const id = String(r[0]).trim();
    const preco = typeof r[2] === 'number' ? r[2] : Number(String(r[2]).replace(/[^\d,.]/g, '').replace(',', '.'));
    if (id && preco > 0) m[id] = { nome: String(r[1]), preco: preco, roleta: String(r[3] || '').trim().toUpperCase() };
  });
  return m;
}

// Calcula itens e total a partir do carrinho { código: quantidade }
function calcula_(p) {
  const falha = motivo => ({ itens: String(p.itens || ''), total: Number(p.total) || 0, alerta: '⚠️ PREÇO NÃO CONFERIDO (' + motivo + '): compare com a loja' });
  if (!p.carrinho || typeof p.carrinho !== 'object') return falha('pedido sem código dos itens');
  const tab = precos_();
  if (!tab) return falha('aba Preços não encontrada');
  const ids = Object.keys(p.carrinho);
  if (!ids.length || ids.length > 110) return { erro: 'carrinho_invalido' };
  let cent = 0, letras = '', giros = 0, soGiros = true; const nomes = [];
  for (let i = 0; i < ids.length; i++) {
    const q = Number(p.carrinho[ids[i]]);
    if (!(q >= 1 && q <= 99 && Math.floor(q) === q)) return { erro: 'carrinho_invalido' };
    if (!Object.prototype.hasOwnProperty.call(tab, ids[i])) return falha('item ' + String(ids[i]).slice(0, 10) + ' não está na aba Preços');
    cent += Math.round(tab[ids[i]].preco * 100) * q;
    if (/^[ARD]$/.test(tab[ids[i]].roleta) && letras.indexOf(tab[ids[i]].roleta) < 0) letras += tab[ids[i]].roleta;
    const pac = /^G(\d{1,2})$/.exec(tab[ids[i]].roleta);
    if (pac) giros += Number(pac[1]) * q; else soGiros = false;
    nomes.push(q + 'x ' + tab[ids[i]].nome);
  }
  const total = cent / 100;
  const brinde = tab[String(p.brinde || '')];
  if (total < PEDIDO_MINIMO) return { erro: 'minimo', minimo: PEDIDO_MINIMO };
  return { itens: nomes.join('; ') + (brinde ? ' + BRINDE: ' + brinde.nome : ''), total: total, letras: letras, giros: giros, soGiros: soGiros, alerta: '' };
}

function dataValida_(data, hora) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !/^([01]\d|2[0-3]):(00|30)$/.test(hora)) return false;
  const tz = Session.getScriptTimeZone(), dia = n => Utilities.formatDate(new Date(Date.now() + n * 86400000), tz, 'yyyy-MM-dd');
  return data >= dia(0) && data <= dia(DIAS_A_FRENTE);
}

function pedidoPost_(p) {
  const data = String(p.data || ''), hora = String(p.hora || ''), slot = data + ' ' + hora;
  const semHora = !data && !hora; // só vale para pedido que tem apenas giros
  if (!semHora && !dataValida_(data, hora)) return { ok: false, erro: 'horario_invalido' };
  const id = String(p.pedido || '').toUpperCase();
  if (!/^PED[A-Z0-9]{5,20}$/.test(id)) return { ok: false, erro: 'pedido_invalido' };
  const nick = limpaNick_(p.nick), fone = soDigitos_(p.whatsapp);
  if (nick.length < 3) return { ok: false, erro: 'nick' };
  if (p.carrinho && (fone.length < 10 || !String(p.servidor || '').trim())) return { ok: false, erro: 'dados' };

  const c = calcula_(p);
  if (c.erro) return Object.assign({ ok: false }, c);
  if (semHora && !c.soGiros) return { ok: false, erro: 'horario_invalido' };

  const peds = pedidos_(), meu = peds.filter(x => x.pedido === id)[0], outros = peds.filter(x => x !== meu);
  if (meu && !meu.aguardando) return { ok: false, erro: 'pedido_fechado' };
  const ag = agenda_(outros);
  if (!semHora && (ag.ocupados.indexOf(slot) >= 0 || ag.diasFechados.indexOf(data) >= 0)) return Object.assign({ ok: false, erro: 'ocupado' }, ag);
  if (!meu || meu.venceu) {
    const abertos = outros.filter(x => x.aguardando && !x.venceu && x.pedido.indexOf('PED') === 0 && ((fone && x.fone === fone) || x.nick === nick));
    if (abertos.length >= MAX_SEM_PAGAR) return { ok: false, erro: 'muitos_sem_pagar' };
  }

  const alertas = c.alerta ? [c.alerta] : [];
  const antigo = !semHora && outros.filter(x => x.venceu && x.slot === slot)[0];
  if (antigo) alertas.push('⚠️ Este horário era do pedido ' + antigo.pedido + ' (sem Pix confirmado em ' + HORAS_SEM_PAGAR + 'h). Confira se ele pagou');

  // Giros grátis: só os tipos que o carrinho dá direito E que o site pediu (com a roleta desligada ele não pede nenhum)
  const tickets = (c.letras || '').split('').filter(x => String(p.tickets || '').indexOf(x) >= 0).join('') + (c.giros ? 'G' : ''); // G = giros comprados, valem em qualquer roleta
  const sh = abaPedidosV3_();
  const dados = [id, data, semHora ? '' : "'" + hora, corta_(p.nick, 60), corta_(p.servidor, 80), corta_(p.whatsapp, 30), corta_(c.itens, 2000), c.total, 'Aguardando Pix', p.hall === false ? 'Não' : 'Sim', tickets, c.giros || ''];
  const alerta = alertas.join(' | ');
  if (meu) {
    if (meu.venceu) sh.getRange(meu.n, 1).setValue(new Date());
    sh.getRange(meu.n, 2, 1, dados.length).setValues([dados]);
    sh.getRange(meu.n, 15).setValue(alerta);
  } else sh.appendRow([new Date()].concat(dados, ['', alerta]));
  return { ok: true, total: c.total };
}

function ranking_() {
  const linhas = abaPedidosV3_().getDataRange().getValues().slice(1);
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

function doGet(e) {
  const acao = String((e && e.parameter && e.parameter.acao) || '');
  if (acao.indexOf('roleta') === 0) return json_(typeof roletaGet_ === 'function' ? roletaGet_(e) : { ok: false, erro: 'roleta_desativada' });
  const o = agenda_(pedidos_());
  o.ranking = ranking_();
  o.v = 3;
  return json_(o);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    if (String(p.acao || '').indexOf('roleta') === 0) return json_(typeof roletaPost_ === 'function' ? roletaPost_(p) : { ok: false, erro: 'roleta_desativada' });
    if (/^GIRO/i.test(String(p.pedido || '')) || p.ticket) return json_({ ok: false, erro: 'roleta_desativada' });
    return json_(pedidoPost_(p));
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}
