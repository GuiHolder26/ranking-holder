/**
 * ROLETA HOLDER - TELA DE CHECK-IN E QR CODE DA TV
 * Publicado como App da Web. Endereços:
 *   .../exec          -> tela de check-in (o QR da TV abre esta tela com ?k=código)
 *   .../exec?p=qr     -> tela do QR code para a TV
 *   .../exec?p=painel&callback=fn -> dados da roleta para o site da TV (JSONP)
 *   .../exec?p=nomes&callback=fn  -> nomes da equipe para a tela de check-in do GitHub (JSONP)
 *   POST .../exec                 -> registra o check-in enviado pela tela do GitHub
 *   .../exec?p=resultado&id=X&callback=fn -> resposta desse registro (JSONP)
 */

function jsonp(p, dados) {
  const cb = String(p.callback || 'cb').replace(/[^\w$.]/g, '');
  return ContentService.createTextOutput(cb + '(' + JSON.stringify(dados) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { d = {}; }
  // Chamada do fluxo do WeSales (Webhook): entrega o lead do contato para o próximo da fila
  const contato = d.contact_id || (d.customData && d.customData.contact_id) || (d.contact && d.contact.id);
  if (contato && !d.nome) {
    let res;
    try { res = distribuirContato(String(contato)); } catch (err) { res = { ok: false, msg: err.message }; }
    return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
  }
  let r;
  try { r = registrarPresenca(d); } catch (err) { r = { ok: false, msg: 'Erro: ' + err.message }; }
  const id = String(d.id || '').replace(/[^\w-]/g, '').slice(0, 60);
  if (id) CacheService.getScriptCache().put('res_' + id, JSON.stringify(r), 600);
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

const JANELA_QR_MIN = 5;          // o código da TV muda a cada 5 minutos
const SITE_CHECKIN = 'https://guiholder26.github.io/ranking-holder/checkin.html'; // tela de check-in (GitHub)
const PASTA_FOTOS = 'Roleta Holder - Fotos de check-in';

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.p === 'painel') return jsonp(p, dadosPainel());
  if (p.p === 'nomes') { CACHE = {}; return jsonp(p, nomesDaEquipe()); }
  if (p.p === 'resultado') {
    const id = String(p.id || '').replace(/[^\w-]/g, '').slice(0, 60);
    const r = id ? CacheService.getScriptCache().get('res_' + id) : null;
    return jsonp(p, r ? JSON.parse(r) : { pendente: true });
  }
  if (p.p === 'qr') {
    return HtmlService.createHtmlOutput(htmlQr())
      .setTitle('Check-in Holder')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  const html = htmlCheckin().replace('__CODIGO__', String(p.k || '').replace(/\D/g, '').slice(0, 6));
  return HtmlService.createHtmlOutput(html)
    .setTitle('Check-in Holder')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------- Código rotativo ---------------- */

function segredo() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('QR_SEGREDO');
  if (!s) { s = Utilities.getUuid(); props.setProperty('QR_SEGREDO', s); }
  return s;
}

function codigoDaJanela(janela) {
  const bytes = Utilities.computeHmacSha256Signature(String(janela), segredo());
  let n = 0;
  for (let i = 0; i < 4; i++) n = (n * 256 + (bytes[i] & 255)) % 1000000;
  return ('00000' + n).slice(-6);
}

function janelaAtual() { return Math.floor(Date.now() / (JANELA_QR_MIN * 60000)); }

function codigoValido(c) {
  const j = janelaAtual();
  return c && (c === codigoDaJanela(j) || c === codigoDaJanela(j - 1));
}

// Chamado pela tela da TV
function dadosQr() {
  const j = janelaAtual();
  const codigo = codigoDaJanela(j);
  const restante = (j + 1) * JANELA_QR_MIN * 60000 - Date.now();
  return { url: SITE_CHECKIN + '?k=' + codigo, codigo: codigo, restanteMs: restante };
}

/* ---------------- Painel da TV ---------------- */

function dadosPainel() {
  CACHE = {};
  const cfg = lerConfig();
  const chave = chaveHoje();
  const agora = minutosAgora();
  const base = { data: textoData(chave), agora: textoHora(agora), diaDeRoleta: ehDiaDeRoleta(chave, cfg), modo: cfg.modo, qr: dadosQr() };
  if (!base.diaDeRoleta) return base;

  const dia = montarDia(chave, agora, cfg);
  const recebidos = {};
  linhas(ABA.distribuicao).forEach(r => {
    if (chaveData(r[0]) === chave) recebidos[r[3]] = (recebidos[r[3]] || 0) + 1;
  });
  const prox = proximo(dia.fila, chave);
  const filaNomes = dia.fila.map(p => p.nome);
  const item = p => ({
    pos: filaNomes.indexOf(p.nome) + 1,
    nome: p.nome,
    situacao: p.situacao,
    entrada: p.entrada !== null ? textoHora(p.entrada) : '',
    local: p.local || '',
    leads: recebidos[p.nome] || 0
  });
  base.limite = textoHora(dia.limite.limite);
  base.distribuicao = textoHora(dia.limite.limite + cfg.espera);
  base.proximo = prox ? prox.nome : '';
  base.fila = dia.fila.map(item);
  base.fora = dia.quadro.filter(p => filaNomes.indexOf(p.nome) === -1).map(item);
  return base;
}

/* ---------------- Check-in ---------------- */

function nomesDaEquipe() {
  return linhas(ABA.equipe).filter(r => String(r[4]).trim() === 'Sim').map(r => String(r[0]).trim());
}

function conferirPin(nome, pin) {
  const r = linhas(ABA.equipe).find(x => String(x[0]).trim() === nome && String(x[4]).trim() === 'Sim');
  return r && String(r[7]).trim() !== '' && String(r[7]).trim() === String(pin).trim();
}

function salvarFoto(base64, nome) {
  if (!base64) return '';
  const pastas = DriveApp.getFoldersByName(PASTA_FOTOS);
  const pasta = pastas.hasNext() ? pastas.next() : DriveApp.createFolder(PASTA_FOTOS);
  const arquivo = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH-mm') + ' ' + nome + '.jpg';
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'image/jpeg', arquivo);
  return pasta.createFile(blob).getUrl();
}

// Chamado pela tela de check-in
function registrarPresenca(d) {
  CACHE = {};
  const nome = String(d.nome || '').trim();
  const tipo = String(d.tipo || '');
  if (!conferirPin(nome, d.pin)) return { ok: false, msg: 'Nome ou PIN não confere.' };
  if (['Check-in', 'Atendimento externo', 'Encerrar dia'].indexOf(tipo) === -1) return { ok: false, msg: 'Opção inválida.' };

  if (tipo === 'Check-in' && !codigoValido(String(d.codigo || '').trim())) {
    return { ok: false, msg: 'Código vencido ou errado. Escaneie o QR da TV de novo ou digite o código que aparece nela.' };
  }
  if (tipo === 'Atendimento externo') {
    if (!String(d.local || '').trim()) return { ok: false, msg: 'Informe o local do atendimento.' };
    if (!d.foto) return { ok: false, msg: 'Tire uma foto no local do atendimento.' };
  }

  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    const foto = tipo === 'Atendimento externo' ? salvarFoto(d.foto, nome) : '';
    const agora = new Date();
    SpreadsheetApp.getActive().getSheetByName(ABA.checkins).appendRow([
      Utilities.formatDate(agora, TZ, 'dd/MM/yyyy'),
      "'" + Utilities.formatDate(agora, TZ, 'HH:mm'),
      nome, tipo, String(d.local || '').trim(), foto, 'Tela de check-in'
    ]);
  } finally {
    trava.releaseLock();
  }

  CACHE = {};
  return { ok: true, msg: resumoDaPessoa(nome, tipo) };
}

function resumoDaPessoa(nome, tipo) {
  const hora = Utilities.formatDate(new Date(), TZ, 'HH:mm');
  if (tipo === 'Encerrar dia') return 'Dia encerrado às ' + hora + '. Você saiu da roleta até amanhã.';
  const cfg = lerConfig();
  const chave = chaveHoje();
  if (!ehDiaDeRoleta(chave, cfg)) return 'Registrado às ' + hora + '. Hoje não tem roleta.';
  const dia = montarDia(chave, minutosAgora(), cfg);
  const eu = dia.quadro.find(p => p.nome === nome);
  const pos = dia.fila.findIndex(p => p.nome === nome);
  let txt = 'Registrado às ' + hora + '.';
  if (eu) txt += ' Situação: ' + eu.situacao + '.';
  if (pos >= 0) txt += ' Sua posição na fila de hoje: ' + (pos + 1) + 'º.';
  return txt;
}

/* ---------------- HTML ---------------- */

function htmlCheckin() {
  return `<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">
<style>
  body{margin:0;font-family:Arial,Helvetica,sans-serif;background:#0f172a;color:#f8fafc}
  .box{max-width:440px;margin:0 auto;padding:24px 18px}
  h1{font-size:22px;margin:0 0 4px} .sub{color:#94a3b8;font-size:14px;margin-bottom:20px}
  label{display:block;font-size:13px;color:#cbd5e1;margin:14px 0 6px}
  select,input{width:100%;box-sizing:border-box;padding:12px;border-radius:10px;border:1px solid #334155;background:#1e293b;color:#f8fafc;font-size:16px}
  button{width:100%;padding:14px;border:0;border-radius:10px;font-size:16px;font-weight:bold;margin-top:12px;cursor:pointer}
  .principal{background:#22c55e;color:#052e16} .secundario{background:#334155;color:#f8fafc} .sair{background:transparent;color:#f87171;border:1px solid #7f1d1d}
  .ok{background:#14532d;border-radius:10px;padding:14px;margin-top:16px} .erro{background:#7f1d1d;border-radius:10px;padding:14px;margin-top:16px}
  .tag{display:inline-block;background:#14532d;color:#bbf7d0;border-radius:999px;padding:4px 10px;font-size:12px}
  .lembrar{display:flex;gap:8px;align-items:center;font-size:13px;color:#cbd5e1;margin-top:10px} .lembrar input{width:auto}
  #externo{display:none;border-top:1px solid #334155;margin-top:18px;padding-top:6px}
</style></head><body><div class="box">
  <h1>Check-in Holder</h1>
  <div class="sub" id="aviso"></div>

  <label>Seu nome</label>
  <select id="nome"><option value="">Carregando...</option></select>
  <label>PIN</label>
  <input id="pin" type="password" inputmode="numeric" maxlength="6" placeholder="4 dígitos">
  <div class="lembrar"><input type="checkbox" id="lembrar" checked> <span>Lembrar neste aparelho</span></div>

  <div id="campoCodigo"><label>Código que aparece na TV</label>
  <input id="codigo" inputmode="numeric" maxlength="6" placeholder="6 dígitos"></div>

  <button class="principal" onclick="enviar('Check-in')">Fazer check-in</button>
  <button class="secundario" onclick="mostrarExterno()">Estou em atendimento externo</button>

  <div id="externo">
    <label>Local do atendimento</label>
    <input id="local" placeholder="Ex.: decorado Mood Tatuapé, cliente em Itaquera">
    <label>Foto no local</label>
    <input id="foto" type="file" accept="image/*" capture="environment">
    <button class="principal" onclick="enviar('Atendimento externo')">Registrar presença externa</button>
  </div>

  <button class="sair" onclick="enviar('Encerrar dia')">Encerrar meu dia</button>
  <div id="resultado"></div>
</div>
<script>
  const CODIGO = '__CODIGO__';
  const $ = id => document.getElementById(id);
  function guardar(k, v){ try{ localStorage.setItem(k, v); }catch(e){} }
  function ler(k){ try{ return localStorage.getItem(k) || ''; }catch(e){ return ''; } }

  if (CODIGO) { $('codigo').value = CODIGO; $('campoCodigo').style.display = 'none';
    $('aviso').innerHTML = '<span class="tag">QR da TV lido</span>'; }
  else { $('aviso').textContent = 'No celular, escaneie o QR da TV. No notebook, digite o código que aparece nela.'; }

  google.script.run.withSuccessHandler(nomes => {
    $('nome').innerHTML = '<option value="">Escolha</option>' + nomes.map(n => '<option>' + n + '</option>').join('');
    $('nome').value = ler('roleta_nome'); $('pin').value = ler('roleta_pin');
  }).nomesDaEquipe();

  function mostrarExterno(){ $('externo').style.display = 'block'; $('local').focus(); }

  function reduzirFoto(arquivo){
    return new Promise((ok, falha) => {
      if (!arquivo) return ok('');
      const img = new Image(); const leitor = new FileReader();
      leitor.onload = () => { img.src = leitor.result; };
      img.onload = () => {
        const max = 1024, k = Math.min(1, max / Math.max(img.width, img.height));
        const c = document.createElement('canvas'); c.width = img.width * k; c.height = img.height * k;
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        ok(c.toDataURL('image/jpeg', 0.8).split(',')[1]);
      };
      img.onerror = falha; leitor.onerror = falha; leitor.readAsDataURL(arquivo);
    });
  }

  async function enviar(tipo){
    const d = { nome: $('nome').value, pin: $('pin').value, tipo: tipo, codigo: $('codigo').value, local: $('local').value };
    if (!d.nome || !d.pin) return mostrar(false, 'Escolha seu nome e digite seu PIN.');
    if (tipo === 'Encerrar dia' && !confirm('Encerrar o dia e sair da roleta até amanhã?')) return;
    if ($('lembrar').checked) { guardar('roleta_nome', d.nome); guardar('roleta_pin', d.pin); }
    mostrar(true, 'Enviando...');
    try { d.foto = tipo === 'Atendimento externo' ? await reduzirFoto($('foto').files[0]) : ''; }
    catch(e){ return mostrar(false, 'Não consegui ler a foto. Tente de novo.'); }
    google.script.run.withSuccessHandler(r => mostrar(r.ok, r.msg))
      .withFailureHandler(e => mostrar(false, 'Erro: ' + e.message)).registrarPresenca(d);
  }

  function mostrar(ok, msg){ $('resultado').className = ok ? 'ok' : 'erro'; $('resultado').textContent = msg; }
</script></body></html>`;
}

function htmlQr() {
  return `<!DOCTYPE html><html><head><base target="_top"><meta charset="utf-8">
<script src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>
<style>
  body{margin:0;font-family:Arial,Helvetica,sans-serif;background:#0f172a;color:#f8fafc;display:flex;align-items:center;justify-content:center;min-height:100vh}
  .card{text-align:center;padding:24px}
  h1{font-size:28px;margin:0 0 6px} .sub{color:#94a3b8;margin-bottom:18px}
  #qr{background:#fff;padding:16px;border-radius:16px;display:inline-block}
  .codigo{font-size:44px;letter-spacing:10px;font-weight:bold;margin-top:18px}
  .tempo{color:#94a3b8;margin-top:6px}
</style></head><body><div class="card">
  <h1>Check-in Holder</h1>
  <div class="sub">Escaneie com o celular · no notebook, digite o código</div>
  <div id="qr"></div>
  <div class="codigo" id="codigo">------</div>
  <div class="tempo" id="tempo"></div>
</div>
<script>
  let qr = null, fim = 0;
  function atualizar(){
    google.script.run.withSuccessHandler(d => {
      if (!qr) qr = new QRCode(document.getElementById('qr'), { width: 280, height: 280 });
      qr.clear(); qr.makeCode(d.url);
      document.getElementById('codigo').textContent = d.codigo;
      fim = Date.now() + d.restanteMs;
      setTimeout(atualizar, Math.max(5000, d.restanteMs + 1500));
    }).withFailureHandler(() => setTimeout(atualizar, 15000)).dadosQr();
  }
  setInterval(() => {
    const s = Math.max(0, Math.round((fim - Date.now()) / 1000));
    document.getElementById('tempo').textContent = 'Novo código em ' + Math.floor(s / 60) + ':' + ('0' + (s % 60)).slice(-2);
  }, 1000);
  atualizar();
</script></body></html>`;
}

// Rode uma vez pelo editor quando o Google pedir de novo a permissão do Drive (fotos do atendimento externo).
function autorizarDrive() {
  const pastas = DriveApp.getFoldersByName(PASTA_FOTOS);
  if (!pastas.hasNext()) DriveApp.createFolder(PASTA_FOTOS);
}
