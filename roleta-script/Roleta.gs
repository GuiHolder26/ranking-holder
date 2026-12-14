/**
 * ROLETA HOLDER
 * Distribui os leads da etapa ROLETA (WeSales) pela ordem do dia.
 * A chave do WeSales fica nas Propriedades do script, com o nome WESALES_TOKEN.
 * Nunca cole a chave neste código.
 */

const TZ = 'America/Sao_Paulo';
const API = 'https://services.leadconnectorhq.com';
const API_VERSION = '2021-07-28';
const LOCATION_ID = 'vXRQPFvE5HmPy2CENuED';
const PIPELINE_ID = 'FCrx24zP9F8Gv4l6lYeM';
const STAGE_ROLETA = '4f8c54e1-9b26-40f5-8049-4df3790f9a4e';

const ABA = {
  equipe: 'Equipe',
  config: 'Configuração',
  especial: 'Horário especial',
  ferias: 'Férias e afastamentos',
  checkins: 'Check-ins',
  ordem: 'Ordem do dia',
  distribuicao: 'Distribuição',
  faltas: 'Faltas e penalidades'
};

const DIAS_SEMANA = { domingo: 0, segunda: 1, 'terça': 2, terca: 2, quarta: 3, quinta: 4, sexta: 5, 'sábado': 6, sabado: 6 };

/* ---------------- Menu ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Roleta')
    .addItem('Testar conexão com o WeSales', 'testarConexao')
    .addItem('Rodar a roleta agora', 'rodarRoleta')
    .addSeparator()
    .addItem('Ligar o automático (a cada minuto)', 'ligarAutomatico')
    .addItem('Desligar o automático', 'desligarAutomatico')
    .addToUi();
}

function ligarAutomatico() {
  desligarAutomatico();
  ScriptApp.newTrigger('rodarRoleta').timeBased().everyMinutes(1).create();
  aviso('Automático ligado: a roleta roda a cada minuto.');
}

function desligarAutomatico() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'rodarRoleta')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function aviso(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

/* ---------------- Datas e horas ---------------- */

function chaveHoje() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function minutosAgora() { const h = Utilities.formatDate(new Date(), TZ, 'HH:mm'); return paraMinutos(h); }
function agoraTexto() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'); }

// "14/12/2026" -> "2026-12-14"
function chaveData(txt) {
  const s = String(txt || '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return iso ? iso[0] : '';
}

function textoData(chave) { const p = chave.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }

// "10:40" ou "10:40:00" -> 640
function paraMinutos(txt) {
  const m = String(txt || '').trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

function textoHora(min) { return ('0' + Math.floor(min / 60)).slice(-2) + ':' + ('0' + (min % 60)).slice(-2); }

function somarDias(chave, n) {
  const p = chave.split('-').map(Number);
  const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return d.toISOString().slice(0, 10);
}

function diaDaSemana(chave) {
  const p = chave.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay();
}

/* ---------------- Leitura da planilha ---------------- */

let CACHE = {};

function linhas(nomeAba) {
  if (CACHE[nomeAba]) return CACHE[nomeAba];
  const sh = SpreadsheetApp.getActive().getSheetByName(nomeAba);
  CACHE[nomeAba] = sh.getDataRange().getDisplayValues().slice(1).filter(r => r.some(c => String(c).trim() !== ''));
  return CACHE[nomeAba];
}

function lerConfig() {
  const mapa = {};
  linhas(ABA.config).forEach(r => { mapa[String(r[0]).trim()] = String(r[1]).trim(); });
  const semRoleta = (mapa['Dias sem roleta'] || '').toLowerCase().split(',')
    .map(s => DIAS_SEMANA[s.trim()]).filter(v => v !== undefined);
  return {
    limite: paraMinutos(mapa['Horário limite do check-in']) || 640,
    espera: Number(mapa['Minutos entre o check-in e a distribuição'] || 5),
    semRoleta: semRoleta,
    pen1: Number(mapa['Penalidade por 1 falta (dias)'] || 1),
    pen2: Number(mapa['Penalidade por 2 ou mais faltas seguidas (dias)'] || 2),
    modo: (mapa['Modo'] || 'TESTE').toUpperCase(),
    inicio: chaveData(mapa['Ordem base válida a partir de']) || chaveHoje(),
    fim: paraMinutos(mapa['Fim da distribuição']) || 1230,
    idEspera: mapa['ID do usuário que segura os leads da noite'] || ''
  };
}

// Pessoas na roleta em uma data, na ordem da coluna "Posição na ordem base"
function equipeNaData(chave) {
  return linhas(ABA.equipe)
    .filter(r => String(r[4]).trim() === 'Sim')
    .filter(r => !chaveData(r[5]) || chaveData(r[5]) <= chave)
    .map(r => ({ nome: String(r[0]).trim(), id: String(r[2]).trim(), pos: Number(r[3]) || 999 }))
    .sort((a, b) => a.pos - b.pos);
}

function nomePorId(id) {
  const r = linhas(ABA.equipe).find(x => String(x[2]).trim() === id);
  return r ? String(r[0]).trim() : (id ? 'outro usuário' : 'sem responsável');
}

function ehDiaDeRoleta(chave, cfg) { return cfg.semRoleta.indexOf(diaDaSemana(chave)) === -1; }

function limiteDoDia(chave, cfg) {
  const r = linhas(ABA.especial).find(x => chaveData(x[0]) === chave);
  const min = r ? paraMinutos(r[1]) : null;
  return { limite: min !== null ? min : cfg.limite, especial: min !== null };
}

function deFerias(nome, chave) {
  return linhas(ABA.ferias).some(r => {
    if (String(r[0]).trim() !== nome) return false;
    const ini = chaveData(r[2]);
    const volta = chaveData(r[3]);
    if (!ini || ini > chave) return false;
    return !volta || chave < volta; // "sem previsão" ou vazio = continua afastado
  });
}

// Check-ins agrupados por dia: { 'yyyy-MM-dd': { nome: {entrada, tipo, local, saida} } }
function checkinsPorDia() {
  const dias = {};
  linhas(ABA.checkins).forEach(r => {
    const chave = chaveData(r[0]);
    const min = paraMinutos(r[1]);
    const nome = String(r[2]).trim();
    const tipo = String(r[3]).trim();
    if (!chave || min === null || !nome) return;
    dias[chave] = dias[chave] || {};
    const p = dias[chave][nome] = dias[chave][nome] || { entrada: null, tipo: '', local: '', saida: null };
    if (tipo === 'Encerrar dia') {
      if (p.saida === null || min > p.saida) p.saida = min;
    } else if (p.entrada === null || min < p.entrada) {
      p.entrada = min; p.tipo = tipo; p.local = String(r[4] || '').trim();
    }
  });
  return dias;
}

/* ---------------- Regras ---------------- */

// Quantos dias de roleta existem de "de" (inclusive) até "ate" (exclusive)
function diasDeRoletaEntre(de, ate, cfg) {
  let n = 0;
  for (let d = de; d < ate; d = somarDias(d, 1)) if (ehDiaDeRoleta(d, cfg)) n++;
  return n;
}

function ordemBase(chave, cfg) {
  const eq = equipeNaData(chave);
  if (!eq.length) return [];
  const giro = chave >= cfg.inicio ? diasDeRoletaEntre(cfg.inicio, chave, cfg) % eq.length : 0;
  return eq.slice(giro).concat(eq.slice(0, giro));
}

// A pessoa está cumprindo penalidade hoje?
function estaEmPenalidade(nome, chave, cfg, dias) {
  let seguidas = 0, pendente = 0;
  const inicio = [cfg.inicio, somarDias(chave, -60)].sort().pop();
  for (let d = inicio; d < chave; d = somarDias(d, 1)) {
    if (!ehDiaDeRoleta(d, cfg)) continue;
    if (!equipeNaData(d).some(p => p.nome === nome)) continue;
    if (deFerias(nome, d)) { seguidas = 0; continue; }
    const doDia = dias[d] || {};
    if (!Object.keys(doDia).length) continue; // dia sem nenhum check-in: não conta
    if (doDia[nome] && doDia[nome].entrada !== null) {
      if (seguidas > 0) { pendente += seguidas === 1 ? cfg.pen1 : cfg.pen2; seguidas = 0; }
      if (pendente > 0) pendente--;
    } else {
      seguidas++;
    }
  }
  const hoje = (dias[chave] || {})[nome];
  if (hoje && hoje.entrada !== null && seguidas > 0) pendente += seguidas === 1 ? cfg.pen1 : cfg.pen2;
  return pendente > 0;
}

// Monta a fila do dia e a situação de cada pessoa
function montarDia(chave, agora, cfg) {
  const dias = checkinsPorDia();
  const doDia = dias[chave] || {};
  const lim = limiteDoDia(chave, cfg);
  const base = ordemBase(chave, cfg);
  const pontuais = [], atrasados = [], quadro = [];

  base.forEach(p => {
    const c = doDia[p.nome];
    let situacao;
    if (deFerias(p.nome, chave)) situacao = 'Férias ou afastamento';
    else if (!c || c.entrada === null) situacao = 'Sem check-in';
    else if (estaEmPenalidade(p.nome, chave, cfg, dias)) situacao = 'Penalidade';
    else if (c.saida !== null && c.saida >= c.entrada && c.saida <= agora) situacao = 'Encerrou o dia';
    else if (c.entrada <= lim.limite) situacao = c.tipo === 'Atendimento externo' ? 'Atendimento externo' : 'Presente';
    else situacao = 'Atrasado (fim da fila)';

    const ativo = ['Presente', 'Atendimento externo', 'Atrasado (fim da fila)'].indexOf(situacao) !== -1;
    const item = { nome: p.nome, id: p.id, situacao: situacao, entrada: c ? c.entrada : null, local: c ? c.local : '', ativo: ativo };
    quadro.push(item);
    if (!ativo) return;
    if (c.entrada <= lim.limite) pontuais.push(item); else atrasados.push(item);
  });

  atrasados.sort((a, b) => a.entrada - b.entrada);
  return { fila: pontuais.concat(atrasados), quadro: quadro, limite: lim, temPontual: pontuais.length > 0 };
}

function proximo(fila, chave) {
  if (!fila.length) return null;
  const ultimo = PropertiesService.getScriptProperties().getProperty('ultimo_' + chave);
  const i = fila.findIndex(p => p.nome === ultimo);
  return fila[(i + 1) % fila.length];
}

/* ---------------- WeSales ---------------- */

function token() {
  const t = PropertiesService.getScriptProperties().getProperty('WESALES_TOKEN');
  if (!t) throw new Error('Falta a chave WESALES_TOKEN nas Propriedades do script.');
  return t;
}

function chamarApi(metodo, caminho, corpo) {
  const opcoes = {
    method: metodo,
    headers: { Authorization: 'Bearer ' + token(), Version: API_VERSION, Accept: 'application/json' },
    muteHttpExceptions: true
  };
  if (corpo) { opcoes.contentType = 'application/json'; opcoes.payload = JSON.stringify(corpo); }
  const resp = UrlFetchApp.fetch(API + caminho, opcoes);
  const cod = resp.getResponseCode();
  if (cod >= 300) throw new Error('WeSales respondeu ' + cod + ': ' + resp.getContentText().slice(0, 300));
  return JSON.parse(resp.getContentText() || '{}');
}

function leadsNaRoleta() {
  const q = '/opportunities/search?location_id=' + LOCATION_ID + '&pipeline_id=' + PIPELINE_ID +
            '&pipeline_stage_id=' + STAGE_ROLETA + '&status=open&limit=100';
  return chamarApi('get', q).opportunities || [];
}

function atribuir(lead, userId) {
  chamarApi('put', '/opportunities/' + lead.id, { assignedTo: userId });
  const contatoId = lead.contactId || (lead.contact && lead.contact.id);
  if (contatoId) chamarApi('put', '/contacts/' + contatoId, { assignedTo: userId });
}

function testarConexao() {
  try {
    const n = leadsNaRoleta().length;
    aviso('Conexão OK. Leads na etapa ROLETA agora: ' + n + '.');
  } catch (e) {
    aviso('Não conectou: ' + e.message);
  }
}

/* ---------------- Rodada principal ---------------- */

function rodarRoleta() {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(20000)) return;
  CACHE = {};
  try {
    const cfg = lerConfig();
    const chave = chaveHoje();
    const agora = minutosAgora();
    if (!ehDiaDeRoleta(chave, cfg)) return;

    const dia = montarDia(chave, agora, cfg);
    const inicioDistribuicao = dia.limite.limite + cfg.espera;

    let distribuir = agora >= inicioDistribuicao && agora <= cfg.fim;
    if (distribuir && !dia.temPontual && !dia.limite.especial) {
      alertarSemCheckin(chave, dia.limite.limite);
      distribuir = false;
    }
    if (distribuir) registrarFaltasDoDia(chave, dia, cfg);

    if (distribuir && dia.fila.length) distribuirLeads(chave, agora, dia, cfg, inicioDistribuicao);
    escreverOrdemDoDia(chave, dia);
  } finally {
    trava.releaseLock();
  }
}

// Chamado pelo fluxo do WeSales (Webhook) no lugar do "Assign to user": entrega na hora o lead desse contato.
function distribuirContato(contatoId) {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(25000)) return { ok: false, msg: 'ocupado' };
  CACHE = {};
  try {
    const cfg = lerConfig();
    const chave = chaveHoje();
    const agora = minutosAgora();
    if (!ehDiaDeRoleta(chave, cfg)) return { ok: false, msg: 'hoje não tem roleta' };
    const dia = montarDia(chave, agora, cfg);
    const inicio = dia.limite.limite + cfg.espera;
    if (agora < inicio || agora > cfg.fim) return { ok: false, msg: 'fora do horário de distribuição' };
    if (!dia.temPontual && !dia.limite.especial) return { ok: false, msg: 'ninguém fez check-in no horário' };
    const lead = leadsNaRoleta().find(l => (l.contactId || (l.contact && l.contact.id)) === contatoId);
    if (!lead) return { ok: false, msg: 'lead não está na ROLETA' };
    const resp = lead.assignedTo || '';
    if (resp && resp !== cfg.idEspera) return { ok: true, msg: 'já está com ' + nomePorId(resp) };
    const pessoa = proximo(dia.fila, chave);
    if (!pessoa) return { ok: false, msg: 'ninguém na fila' };
    const nomeLead = (lead.contact && lead.contact.name) || lead.name || '';
    if (cfg.modo === 'REAL') atribuir(lead, pessoa.id);
    SpreadsheetApp.getActive().getSheetByName(ABA.distribuicao)
      .appendRow([agoraTexto(), nomeLead, lead.id, pessoa.nome, 'Fluxo do WeSales', cfg.modo === 'REAL' ? 'REAL' : 'TESTE']);
    PropertiesService.getScriptProperties().setProperty('ultimo_' + chave, pessoa.nome);
    escreverOrdemDoDia(chave, montarDia(chave, agora, cfg));
    return { ok: true, msg: 'entregue para ' + pessoa.nome };
  } finally {
    trava.releaseLock();
  }
}

function distribuirLeads(chave, agora, dia, cfg, inicioDistribuicao) {
  const props = PropertiesService.getScriptProperties();
  const vistosKey = 'vistos_' + chave;
  const vistos = JSON.parse(props.getProperty(vistosKey) || '[]');
  const log = SpreadsheetApp.getActive().getSheetByName(ABA.distribuicao);

  leadsNaRoleta().forEach(lead => {
    const resp = lead.assignedTo || '';
    if (cfg.modo === 'REAL') {
      if (resp && resp !== cfg.idEspera) return; // já tem corretor
    } else if (vistos.indexOf(lead.id) !== -1) {
      return; // no teste, cada lead é registrado uma vez por dia
    }

    const pessoa = proximo(dia.fila, chave);
    if (!pessoa) return;

    const criado = lead.createdAt ? new Date(lead.createdAt) : null;
    const criadoHoje = criado && Utilities.formatDate(criado, TZ, 'yyyy-MM-dd') === chave &&
                       paraMinutos(Utilities.formatDate(criado, TZ, 'HH:mm')) >= inicioDistribuicao;
    let motivo = criadoHoje ? 'Lead novo' : 'Parado da noite';
    if (cfg.modo === 'REAL' && !resp && criadoHoje) motivo = 'Lead novo ou repasse';

    let modo = 'TESTE';
    if (cfg.modo === 'REAL') {
      atribuir(lead, pessoa.id);
      modo = 'REAL';
    } else {
      modo = 'TESTE (no WeSales está com: ' + nomePorId(resp) + ')';
      vistos.push(lead.id);
    }

    const nomeLead = (lead.contact && lead.contact.name) || lead.name || '';
    log.appendRow([agoraTexto(), nomeLead, lead.id, pessoa.nome, motivo, modo]);
    props.setProperty('ultimo_' + chave, pessoa.nome);
  });

  if (cfg.modo !== 'REAL') props.setProperty(vistosKey, JSON.stringify(vistos.slice(-400)));
}

function escreverOrdemDoDia(chave, dia) {
  delete CACHE[ABA.distribuicao];
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.ordem);
  const recebidos = {};
  linhas(ABA.distribuicao).forEach(r => {
    if (chaveData(r[0]) === chave) recebidos[r[3]] = (recebidos[r[3]] || 0) + 1;
  });
  const prox = proximo(dia.fila, chave);
  const filaNomes = dia.fila.map(p => p.nome);
  const fora = dia.quadro.filter(p => filaNomes.indexOf(p.nome) === -1);
  const ordenado = dia.fila.concat(fora);

  const valores = ordenado.map((p, i) => [
    textoData(chave),
    p.ativo ? filaNomes.indexOf(p.nome) + 1 : '',
    p.nome,
    p.situacao + (p.situacao === 'Atendimento externo' && p.local ? ' (' + p.local + ')' : ''),
    p.entrada !== null ? textoHora(p.entrada) : '',
    recebidos[p.nome] || 0,
    prox && prox.nome === p.nome ? 'Próximo' : ''
  ]);

  const ultima = sh.getLastRow();
  if (ultima > 1) sh.getRange(2, 1, ultima - 1, 7).clearContent();
  if (valores.length) sh.getRange(2, 1, valores.length, 7).setValues(valores);
}

// Uma vez por dia: registra quem faltou e quem está em penalidade
function registrarFaltasDoDia(chave, dia, cfg) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('faltas_' + chave)) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.faltas);
  dia.quadro.forEach(p => {
    if (p.situacao === 'Sem check-in') sh.appendRow([textoData(chave), p.nome, 'Sem check-in no horário', '', '']);
    if (p.situacao === 'Penalidade') sh.appendRow([textoData(chave), p.nome, 'Cumprindo penalidade', '', '']);
  });
  props.setProperty('faltas_' + chave, '1');
}

function alertarSemCheckin(chave, limite) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('alerta_' + chave)) return;
  props.setProperty('alerta_' + chave, '1');
  const email = Session.getEffectiveUser().getEmail();
  if (email) {
    MailApp.sendEmail(email, 'Roleta parada: ninguém fez check-in até ' + textoHora(limite),
      'Hoje (' + textoData(chave) + ') ninguém fez check-in até ' + textoHora(limite) + '.\n' +
      'A distribuição está parada. Se for um dia com horário diferente, registre na aba "Horário especial" da planilha Roleta Holder.');
  }
}
