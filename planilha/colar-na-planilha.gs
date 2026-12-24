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

/**
 * ROLETA da LojARK (parte da planilha). O cliente só gira DEPOIS que você marca o pedido como "Confirmado".
 *  - Pacote de giros (PED...-G): comprado na loja como produto. Vale em qualquer roleta quando o pedido estiver Confirmado.
 *    Cada roleta gasta uma quantidade de giros (ROLETA_CUSTO). O cliente marca a entrega do prêmio depois de girar.
 *  - Ticket de compra (PED...-A/R/D): vale 1 giro quando o pedido da loja estiver Confirmado.
 *  - Ticket de evento (EVT...-A/R/D): criado na página gerar.html; vale quando você marcar Confirmado.
 *  - Giro comprado na página antiga (GIRO...): continua valendo se estiver Confirmado.
 * O sorteio é feito aqui na planilha: o celular do cliente não escolhe o prêmio.
 * Cada prêmio é escrito na coluna "Prêmios da roleta" do pedido. Entregue esses prêmios.
 * Coluna Roleta: A = Âmbar, R = Recursos, D = Dinos (1 giro cada), G = pacote de giros.
 * Coluna Giros: total do pacote G (numa linha GIRO ou EVT: quantos giros a letra vale).
 * Prêmio de pacote fica como "G-D2: ..." (roleta D, gastou 2 giros).
 * Usa funções do codigo-planilha.gs: abaPedidosV3_, pedidos_, agenda_, dataValida_, corta_.
 * O doGet/doPost de lá chamam roletaGet_(e) e roletaPost_(p) (já dentro do lock) e passam o resultado em json_.
 */

// Chances e itens da roleta (iguais aos do site). Para mudar chances, mude aqui e no site.
const ROLETAS_SRV = {"R": {"nome": "Recursos", "preco": 1.99, "tiers": [["Básico", 75], ["Normal", 20], ["Raro", 4], ["Lendário", 1]], "items": [["r1", "10K de Madeira", 0], ["r2", "10K de Pedra", 0], ["r3", "10K de Palha", 0], ["r4", "10K de Fibra", 0], ["r5", "10K de Metal", 1], ["r6", "10K de Biotoxina", 1], ["r7", "10K de Obsidiana", 1], ["r8", "10K de Sílex", 1], ["p77", "10K de Pérola Negra", 2], ["p79", "10K de Barra de Metal", 2], ["p78", "10K de Polímero", 2], ["p80", "10K de Pasta de Cimentação", 2], ["e50", "50K de Elemento Eire", 3]]}, "A": {"nome": "Âmbar", "preco": 2.99, "tiers": [["Básico", 90], ["Normal", 8.5], ["Raro", 1.2], ["Lendário", 0.3]], "items": [["a3", "3K de Âmbar", 0], ["a5", "5K de Âmbar", 0], ["a10", "10K de Âmbar", 1], ["a50", "50K de Âmbar", 1], ["a100", "100K de Âmbar", 2], ["a1m", "1 Milhão de Âmbar", 2], ["a1b", "1 Bilhão de Âmbar", 2], ["a20b", "20 Bilhões de Âmbar", 3]]}, "D": {"nome": "Dinos", "preco": 3.99, "tiers": [["Normal", 88], ["Raro", 10], ["Lendário", 1.8], ["Mítico", 0.2]], "items": [["p24", "Casal de Triceratops", 0], ["p17", "Casal de Raptor", 0], ["p44", "Casal de Pteranodon", 0], ["p38", "Casal de Stegosaurus", 0], ["p14", "Casal de Parasaur", 0], ["p28", "Casal de Spinosaurus", 1], ["p46", "Casal de Argentavis", 1], ["p41", "Casal de Therizinosaurus", 1], ["p22", "Casal de Baryonyx", 1], ["p30", "Casal de Allosaurus", 1], ["p34", "Casal de Giganotosaurus", 2], ["p48", "Casal de Quetzal", 2], ["p47", "Casal de Griffin Real", 2], ["p56", "Casal de Unicorn", 2], ["p29", "Casal de Rex", 2], ["p57", "Casal de Tusoteuthis", 3]]}};
const ROLETA_CUSTO = { R: 1, A: 2, D: 2 }; // quantos giros do pacote cada roleta gasta (R = Recursos, A = Âmbar, D = Dinos)
const ROLETA_PITY = 10; // a cada 10 giros sem nada da 2ª raridade pra cima, o 10º vem garantido

const roletaCod_ = s => String(s || '').toUpperCase().replace(/[^A-Z0-9-]/g, '').slice(0, 30);
const R_nome_ = L => ROLETAS_SRV[L].nome;

// Acha o crédito de giro de um código. Devolve null se não existir.
function roletaCredito_(sh, codigo) {
  const n = sh.getLastRow() - 1;
  if (n < 1 || !codigo) return null;
  const vals = sh.getRange(2, 1, n, 14).getValues();
  const achar = c => vals.findIndex(r => String(r[1]).toUpperCase() === c);
  let i = achar(codigo), letra = '';
  if (i < 0) {
    const m = codigo.match(/^(.+)-([ARDG])$/);
    if (!m) return null;
    i = achar(m[1]); letra = m[2];
    if (i < 0) return null;
  }
  const r = vals[i], id = String(r[1]).toUpperCase(), letras = String(r[11] || '').toUpperCase().replace(/[^ARDG]/g, '');
  if (!letra) letra = letras.replace('G', '').charAt(0);
  if (!letra || !(letra === 'G' || ROLETAS_SRV[letra])) return null;
  if (letras && letras.indexOf(letra) < 0) return null;
  // Pedido da loja sem letras: só os antigos (antes de 24/12/2026, quando a roleta foi refeita) e só 1 giro no pedido todo
  const antigo = !letras;
  if (antigo && (id.indexOf('PED') !== 0 || letra === 'G' || !(r[0] instanceof Date) || r[0].getTime() >= new Date('2026-12-24T03:00:00Z').getTime())) return null;
  const linhas = String(r[13] || '').split('\n').filter(x => /^(G-[ARD]\d+|[ARD]):/.test(x));
  let giros, usados, premios;
  if (letra === 'G') {
    const g = linhas.filter(x => x.indexOf('G-') === 0);
    giros = Number(r[12]) || 0;
    usados = g.reduce((s, x) => s + Number(x.slice(3, x.indexOf(':'))), 0);
    premios = g.map(x => x.slice(x.indexOf(':') + 1).trim());
  } else {
    const l = linhas.filter(x => x.indexOf('G-') !== 0 && (antigo || x.indexOf(letra + ':') === 0));
    // giros feitos no sistema antigo com esse ticket (linhas "(ticket CODIGO)")
    const velhos = vals.filter(x => String(x[7]).toUpperCase().indexOf('(TICKET ' + (antigo ? id : codigo)) >= 0 && String(x[9]).toLowerCase().indexOf('cancel') !== 0).length;
    giros = /^(GIRO|EVT)/.test(id) ? Number(r[12]) || 1 : 1;
    usados = l.length + velhos;
    premios = l.map(x => x.slice(2).trim());
  }
  const st = String(r[9]).toLowerCase(), tz = Session.getScriptTimeZone();
  return {
    linha: i + 2, letra, nick: String(r[4] || ''), giros, usados, premios,
    status: st.indexOf('confirm') === 0 ? 'confirmado' : st.indexOf('cancel') === 0 ? 'cancelado' : 'aguardando',
    data: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'yyyy-MM-dd') : String(r[2] || ''),
    hora: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'HH:mm') : String(r[3] || '').replace(/^'/, '')
  };
}

function roletaResumo_(c) {
  const pity = {};
  Object.keys(ROLETAS_SRV).forEach(L => { pity[L] = roletaEstado_(L, c.nick).pc; });
  return { ok: true, status: c.status, letra: c.letra, giros: c.giros, usados: c.usados, restam: Math.max(0, c.giros - c.usados),
    premios: c.premios, nick: c.nick, data: c.data, hora: c.hora, custo: ROLETA_CUSTO, pity };
}

// "Sorte garantida" e "não repete prêmio" ficam guardados por nick e roleta
const roletaChave_ = (L, nick) => 'roleta_' + L + '_' + String(nick || '').toLowerCase().trim().slice(0, 60);
function roletaEstado_(L, nick) {
  const v = PropertiesService.getScriptProperties().getProperty(roletaChave_(L, nick));
  try { return v ? JSON.parse(v) : { pc: 0, won: [] }; } catch (e) { return { pc: 0, won: [] }; }
}

function roletaSortear_(L, nick) {
  const R = ROLETAS_SRV[L], T = R.tiers, st = roletaEstado_(L, nick), rnd = () => Math.random();
  const roll = () => { let r = rnd() * 100, t = 0; for (; t < T.length - 1; t++) { if (r < T[t][1]) break; r -= T[t][1]; } return t; };
  // giro garantido: da 2ª raridade até a penúltima (o prêmio principal nunca vem pela garantia)
  const rollUp = () => { const top = Math.max(1, T.length - 2); let tot = 0; for (let t = 1; t <= top; t++) tot += T[t][1];
    let r = rnd() * tot, t = 1; for (; t < top; t++) { if (r < T[t][1]) break; r -= T[t][1]; } return t; };
  let won = st.won || [];
  if (R.items.every(x => won.indexOf(x[0]) >= 0)) won = []; // ganhou tudo: recomeça
  const t = st.pc >= ROLETA_PITY - 1 ? rollUp() : roll();
  const daRar = R.items.filter(x => x[2] === t), novos = daRar.filter(x => won.indexOf(x[0]) < 0);
  const lista = novos.length ? novos : daRar, it = lista[Math.floor(rnd() * lista.length)]; // nunca sobe de raridade
  won.push(it[0]);
  const pc = it[2] >= 1 ? 0 : st.pc + 1;
  PropertiesService.getScriptProperties().setProperty(roletaChave_(L, nick), JSON.stringify({ pc, won }));
  return { it, pc };
}

// GET ?acao=roleta_saldo&codigo=...
function roletaGet_(e) {
  const c = roletaCredito_(abaPedidosV3_(), roletaCod_(e.parameter.codigo));
  return c ? roletaResumo_(c) : { ok: false, erro: 'nao_achado' };
}

// POST (já dentro do lock): roleta_girar, roleta_agendar, roleta_evento
function roletaPost_(p) {
  const sh = abaPedidosV3_();
  if (p.acao === 'roleta_girar') {
    const cod = roletaCod_(p.codigo), c = roletaCredito_(sh, cod);
    if (!c) return { ok: false, erro: 'nao_achado' };
    if (c.status !== 'confirmado') return Object.assign(roletaResumo_(c), { ok: false, erro: c.status });
    const L = c.letra === 'G' ? String(p.roleta || '').toUpperCase() : c.letra;
    if (!ROLETAS_SRV[L]) return { ok: false, erro: 'roleta_invalida' };
    const custo = c.letra === 'G' ? ROLETA_CUSTO[L] : 1;
    if (c.giros - c.usados < custo) return Object.assign(roletaResumo_(c), { ok: false, erro: 'sem_giros' });
    const s = roletaSortear_(L, c.nick || cod), R = ROLETAS_SRV[L];
    const cel = sh.getRange(c.linha, 14), antes = String(cel.getValue() || '');
    cel.setValue((antes ? antes + '\n' : '') + (c.letra === 'G' ? 'G-' + L + custo : L) + ': ' + s.it[1] + ' [' + R.tiers[s.it[2]][0] + '] (' + R.nome + ')');
    return { ok: true, item: s.it[0], nome: s.it[1], rar: s.it[2], letra: c.letra, roleta: L, custo, giros: c.giros,
      restam: c.giros - c.usados - custo, pity: s.pc, nick: c.nick, data: c.data, hora: c.hora };
  }
  if (p.acao === 'roleta_agendar') { // pedido sem horário (pacote de giros, evento): o cliente marca a entrega 1 vez, depois de girar
    const cod = roletaCod_(p.codigo), c = roletaCredito_(sh, cod), data = String(p.data || ''), hora = String(p.hora || '');
    if (!c) return { ok: false, erro: 'nao_achado' };
    if (c.status !== 'confirmado') return { ok: false, erro: c.status };
    if (c.data) return { ok: false, erro: 'ja_agendado', data: c.data, hora: c.hora };
    if (!c.usados) return { ok: false, erro: 'sem_premio' };
    if (!dataValida_(data, hora)) return { ok: false, erro: 'horario_invalido' };
    const o = agenda_(pedidos_());
    if (o.ocupados.indexOf(data + ' ' + hora) >= 0 || o.diasFechados.indexOf(data) >= 0) return Object.assign({ ok: false, erro: 'ocupado' }, o);
    sh.getRange(c.linha, 3, 1, 2).setValues([[data, "'" + hora]]);
    return { ok: true, data, hora };
  }
  if (p.acao === 'roleta_evento') { // ticket de evento: só vale depois que o dono marcar Confirmado
    const L = String(p.letra || '').toUpperCase(), cod = roletaCod_(p.pedido);
    if (!ROLETAS_SRV[L] || !/^EVT[A-Z0-9]{6}-[ARD]$/.test(cod) || !cod.endsWith('-' + L)) return { ok: false, erro: 'invalido' };
    if (roletaCredito_(sh, cod)) return { ok: false, erro: 'repetido' };
    sh.appendRow([new Date(), cod, '', '', corta_(p.nick, 60), corta_(p.servidor, 80), '',
      corta_('EVENTO ' + (p.evento || '') + ': 1 giro na roleta de ' + R_nome_(L), 300), 0, 'Aguardando Pix', 'Não', L, 1, '',
      '⚠️ Ticket de evento: marque Confirmado só se foi você que criou']);
    return { ok: true };
  }
  return { ok: false, erro: 'acao_invalida' };
}
