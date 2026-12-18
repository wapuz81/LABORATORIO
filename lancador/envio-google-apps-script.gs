// Recebe os ensaios do app "Ensaios de Campo" e grava o arquivo na pasta ENTRADA do lançador (Google Drive).
// Como instalar: script.google.com > Novo projeto > cole este código > Implantar > Nova implantação >
// tipo "App da Web", executar como "Eu", acesso "Qualquer pessoa". Copie o endereço que termina em /exec.
// Ao trocar o código: Implantar > Gerenciar implantações > lápis > Versão: Nova versão > Implantar.
//
// SENHAS: cada pessoa do campo tem a sua, no arquivo "SENHAS ENVIO.txt" da pasta do lançador
// (a pasta acima da ENTRADA), uma linha por pessoa no formato   Nome;senha
// Para cortar o acesso de alguém, apague a linha dela. Não precisa reimplantar.
// A CHAVE abaixo é a do administrador e vale sempre.
// PROTEÇÃO (16/12): só quem criou o ensaio altera/apaga, e só até ele ir para o PC; o administrador (CHAVE ou nome
// da lista ADMINS) mexe em tudo. Alterações de ensaio concluído vão para a aba HISTÓRICO e apagar manda para a aba
// LIXEIRA da planilha ENSAIOS APP (restaura pelo app). Depois de colar, rode UMA VEZ ligarBackupDiario (cópia diária
// da planilha às 23h na pasta BACKUP ENSAIOS APP).
var PASTA_ENTRADA = 'COLE_AQUI_O_ID_DA_PASTA_ENTRADA';
var CHAVE = 'COLE_AQUI_A_CHAVE';
var ARQ_SENHAS = 'SENHAS ENVIO.txt';
// PARÂMETROS DE PROJETO: planilha Google com os parâmetros (pasta do lançador). O app lê por ?param=1 e o
// Resumo do Excel lê as cópias .csv que este código grava na pasta PARAMETROS (ao lado da ENTRADA).
// Depois de colar o código, rode UMA VEZ a função ligarCopiaAutomatica (menu Executar) e autorize.
var PLANILHA_PARAMETROS = 'COLE_AQUI_O_ID_DA_PLANILHA_PARAMETROS';
var PASTA_COPIA_PARAMETROS = 'PARAMETROS';

function quemEnviou(senha) {
  senha = String(senha || '').trim();
  if (!senha) return null;
  if (senha === CHAVE) return 'adm';
  var pais = DriveApp.getFolderById(PASTA_ENTRADA).getParents();
  if (!pais.hasNext()) return null;
  var arqs = pais.next().getFilesByName(ARQ_SENHAS);
  if (!arqs.hasNext()) return null;
  var linhas = arqs.next().getBlob().getDataAsString('UTF-8').split(/\r?\n/);
  for (var i = 0; i < linhas.length; i++) {
    var p = linhas[i].split(';');
    if (p.length >= 2 && p[0].trim() && p[1].trim() === senha) return p[0].trim();
  }
  return null;
}

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    var quem = quemEnviou(d.chave);
    if (!quem) return resposta({ ok: false, erro: 'senha errada' });
    if (d.acao === 'sync') return resposta(sincronizar(d, quem));
    if (d.acao === 'lixeira') return resposta(listarLixeira(quem));
    if (d.acao === 'restaurar') return resposta(restaurar(String(d.id || ''), quem));
    if (d.acao === 'pedir' || d.acao === 'liberar' || d.acao === 'recusar') return resposta(pedidoCorrecao(d, quem));
    var conteudo = String(d.conteudo || '');
    var pac = JSON.parse(conteudo);                       // precisa ser um JSON do app
    if (pac.app !== 'ensaios-campo-trincheira') return resposta({ ok: false, erro: 'arquivo não é do app' });
    var nome = String(d.nome || 'ensaios campo.json').replace(/[\\\/:*?"<>|]/g, ' ').replace(/\.json$/i, '');
    if (quem !== 'adm') nome += ' - ' + quem.replace(/[\\\/:*?"<>|;]/g, ' ');
    nome = nome.slice(0, 115) + '.json';
    DriveApp.getFolderById(PASTA_ENTRADA).createFile(nome, conteudo, 'application/json');
    return resposta({ ok: true, nome: nome, quem: quem });
  } catch (err) {
    return resposta({ ok: false, erro: String(err) });
  }
}
// GET ?lista=1&chave=SENHA devolve os ensaios já lançados no PC (arquivo lancados.csv da ENTRADA),
// para o app de todos os celulares saber o que já foi feito e qual é o próximo número de registro.
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.param) {
    if (!quemEnviou(p.chave)) return resposta({ ok: false, erro: 'senha errada' });
    try { return resposta(lerParametros()); } catch (err) { return resposta({ ok: false, erro: String(err) }); }
  }
  if (!p.lista) return resposta({ ok: true, app: 'envio-ensaios-campo' });
  try {
    if (!quemEnviou(p.chave)) return resposta({ ok: false, erro: 'senha errada' });
    var arqs = DriveApp.getFolderById(PASTA_ENTRADA).getFilesByName('lancados.csv');
    if (!arqs.hasNext()) return resposta({ ok: true, itens: [] });
    var txt = arqs.next().getBlob().getDataAsString('UTF-8').replace(/^﻿/, '');
    var linhas = Utilities.parseCsv(txt);
    var cab = linhas.shift() || [];
    var col = {}; for (var i = 0; i < cab.length; i++) col[String(cab[i]).trim()] = i;
    var itens = [];
    for (var k = 0; k < linhas.length; k++) {
      var l = linhas[k]; if (!l || !l[col.id]) continue;
      var arq = String(l[col.arquivo] || '');
      var m = arq.match(/ - ([^-]+?)\.json(\.txt)?$/i);
      itens.push({ id: l[col.id], tipo: l[col.tipo], registro: l[col.registro], rua: l[col.rua], data: l[col.data],
                   lancado: l[col.lancado], quem: m && !/ensaios campo/i.test(m[1]) ? m[1].trim() : '' });
    }
    return resposta({ ok: true, itens: itens });
  } catch (err) {
    return resposta({ ok: false, erro: String(err) });
  }
}
// ---------- Parâmetros de projeto ----------
// cada aba vira uma lista de linhas {título da coluna: valor}; o cabeçalho é a 1ª linha com 2 ou mais células
function tabelasParametros() {
  var ss = SpreadsheetApp.openById(PLANILHA_PARAMETROS), tz = ss.getSpreadsheetTimeZone(), abas = {};
  ss.getSheets().forEach(function (sh) {
    var nome = sh.getName(); if (/^LEIA/i.test(nome)) return;
    var v = sh.getDataRange().getValues(), h = -1;
    for (var i = 0; i < v.length && h < 0; i++) { if (v[i].filter(function (x) { return x !== ''; }).length >= 2) h = i; }
    if (h < 0) { abas[nome] = { cab: [], linhas: [] }; return; }
    var cab = v[h].map(function (x) { return String(x).replace(/\s+/g, ' ').trim(); });
    var linhas = [];
    for (var r = h + 1; r < v.length; r++) {
      if (v[r].every(function (x) { return x === ''; })) continue;
      linhas.push(v[r].map(function (x) { return x instanceof Date ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : x; }));
    }
    abas[nome] = { cab: cab, linhas: linhas };
  });
  return abas;
}
function lerParametros() {
  var t = tabelasParametros(), abas = {};
  Object.keys(t).forEach(function (n) {
    abas[n] = t[n].linhas.map(function (l) { var o = {}; t[n].cab.forEach(function (c, j) { if (c) o[c] = l[j]; }); return o; });
  });
  var f = DriveApp.getFileById(PLANILHA_PARAMETROS);
  return { ok: true, atualizado: f.getLastUpdated().toISOString(), abas: abas };
}
// grava uma cópia .csv de cada aba na pasta PARAMETROS (o Google Drive do PC sincroniza; o Excel lê dali)
function copiarParametros() {
  var t = tabelasParametros();
  var raiz = DriveApp.getFolderById(PASTA_ENTRADA).getParents().next();
  var it = raiz.getFoldersByName(PASTA_COPIA_PARAMETROS);
  var pasta = it.hasNext() ? it.next() : raiz.createFolder(PASTA_COPIA_PARAMETROS);
  var q = function (x) {
    if (typeof x === 'number') return String(x);
    x = String(x == null ? '' : x);
    return /[",\r\n]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x;
  };
  Object.keys(t).forEach(function (n) {
    var txt = '\ufeff' + [t[n].cab].concat(t[n].linhas).map(function (l) { return l.map(q).join(','); }).join('\r\n') + '\r\n';
    var nome = n + '.csv', fs = pasta.getFilesByName(nome);
    if (fs.hasNext()) fs.next().setContent(txt); else pasta.createFile(nome, txt, 'text/csv');
  });
}
function aoMudarParametros(e) { copiarParametros(); }
// rodar UMA VEZ pelo editor: liga a cópia automática a cada alteração da planilha e já faz a primeira cópia
function ligarCopiaAutomatica() {
  ScriptApp.getProjectTriggers().forEach(function (g) { if (g.getHandlerFunction() === 'aoMudarParametros') ScriptApp.deleteTrigger(g); });
  ScriptApp.newTrigger('aoMudarParametros').forSpreadsheet(PLANILHA_PARAMETROS).onChange().create();
  copiarParametros();
}
// ---------- Ensaios compartilhados entre os celulares ----------
// Todos os ensaios ficam na planilha Google "ENSAIOS APP" (criada sozinha na pasta do lançador, uma linha por ensaio).
// Cada celular manda o que mudou e recebe o que os outros mudaram (POST {acao:'sync'}). Vale a última alteração.
// Quando um ensaio é CONCLUÍDO no app, este código grava o arquivo dele na ENTRADA e o PC lança sozinho, sem exportar.
var NOME_PLANILHA_ENSAIOS = 'ENSAIOS APP';
var COLS = ['id', 'tipo', 'registro', 'data', 'rua / local', 'autor', 'última alteração por', 'alterado em', 'seq', 'situação', 'enviado ao PC', 'dados (não mexer)'];
function planilhaEnsaios() {
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty('PLANILHA_ENSAIOS'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(NOME_PLANILHA_ENSAIOS);
    var f = DriveApp.getFileById(ss.getId()), raiz = DriveApp.getFolderById(PASTA_ENTRADA).getParents().next();
    f.moveTo(raiz);
    var sh0 = ss.getSheets()[0]; sh0.setName('ENSAIOS');
    sh0.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#DDEBF7');
    sh0.setFrozenRows(1); sh0.setColumnWidth(COLS.length, 120);
    pr.setProperty('PLANILHA_ENSAIOS', ss.getId());
  }
  return ss.getSheetByName('ENSAIOS') || ss.getSheets()[0];
}
// rodar UMA VEZ pelo editor depois de colar o código: cria a planilha ENSAIOS APP e pede a autorização
function criarPlanilhaEnsaios() { var sh = planilhaEnsaios(); Logger.log('Planilha ENSAIOS APP: ' + sh.getParent().getUrl()); }
function chaveNum(o) { return o.tipo === 'taxa' ? 'taxa|' + (o.material === 'RR-1C' ? 'RR-1C' : 'EAI') : o.tipo; }
// ---------- Proteção dos ensaios (16/12) ----------
// Administrador (chave CHAVE ou um nome da lista ADMINS) altera, apaga e restaura qualquer ensaio.
// O pessoal do campo só altera/apaga o ensaio que ele mesmo criou e só enquanto não foi enviado ao PC.
// Toda alteração de ensaio concluído vai para a aba HISTÓRICO; apagar manda para a aba LIXEIRA (nada some).
var ADMINS = ['Takashi'];
var COLS_HIST = ['data e hora', 'quem', 'ação', 'id', 'tipo', 'registro', 'rua / local', 'campo', 'valor antigo', 'valor novo'];
var COLS_LIXO = ['apagado em', 'apagado por', 'id', 'tipo', 'registro', 'data', 'rua / local', 'autor', 'enviado ao PC', 'restaurado', 'dados (não mexer)'];
var PASTA_BACKUP = 'BACKUP ENSAIOS APP';
var HORAS_LIBERACAO = 24;   // liberação para correção vale até a pessoa concluir de novo ou passar este tempo
// campos que qualquer pessoa com senha pode preencher, mesmo em série de outro ou já enviada ao PC (rompimentos do concreto)
var CAMPOS_POS_ENVIO = { concreto: ['r7a', 'r7b', 'r28a', 'r28b'] };
function nomeAdm(q) { return q === 'adm' ? ADMINS[0] : q; }
function liberadoPara(o, quem) {
  var l = o && o.liberado;
  return !!(l && mesmoAutor(l.para, quem) && semAcento(l.para) && Number(l.ate || 0) > Date.now());
}
// só mudou campos que podem mudar depois do envio?
function soCamposPosEnvio(antigo, novo) {
  var ok = CAMPOS_POS_ENVIO[antigo.tipo] || [];
  if (!ok.length) return false;
  var a = JSON.parse(JSON.stringify(antigo)), b = JSON.parse(JSON.stringify(novo));
  ok.forEach(function (k) { delete a[k]; delete b[k]; });
  return diferencas(a, b).filter(function (d) { return !/^(concluidoEm|liberado|pedido)/.test(d[0]); }).length === 0;
}
function semAcento(x) { return String(x || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function ehAdm(quem) { return quem === 'adm' || ADMINS.some(function (a) { return semAcento(a) === semAcento(quem); }); }
// o autor gravado pode ser o nome curto ("Paulo") ou o da senha ("Paulo Henrique"); "adm" é o Takashi
function mesmoAutor(autor, quem) {
  var a = semAcento(autor === 'adm' ? ADMINS[0] : autor), q = semAcento(quem === 'adm' ? ADMINS[0] : quem);
  if (!a) return true;                                   // ensaio sem autor: quem mexer primeiro
  return a === q || q.indexOf(a + ' ') === 0 || a.indexOf(q + ' ') === 0;
}
function abaPlanilha(ss, nome, cols, cor) {
  var sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground(cor);
    sh.setFrozenRows(1);
  }
  return sh;
}
// lista "caminho = valor" de tudo que tem dentro do ensaio (furos, leituras, bandejas...)
var NAO_COMPARAR = { atualizado: 1, alteradoPor: 1, autor: 1, status: 1, enviadoPC: 1, regAuto: 1, apagado: 1, apagadoPor: 1, apagadoEm: 1, preenchido: 1 };
function achatar(o, pre, r) {
  r = r || {};
  if (o && typeof o === 'object') {
    Object.keys(o).forEach(function (k) {
      if (!pre && (NAO_COMPARAR[k] || k.charAt(0) === '_')) return;
      achatar(o[k], pre ? pre + (Array.isArray(o) ? '[' + (Number(k) + 1) + ']' : '.' + k) : k, r);
    });
  } else if (o !== '' && o != null) r[pre] = o;
  return r;
}
function diferencas(antes, depois) {
  var a = achatar(antes || {}), b = achatar(depois || {}), r = [];
  Object.keys(a).concat(Object.keys(b).filter(function (k) { return !(k in a); })).forEach(function (k) {
    if (String(a[k] == null ? '' : a[k]) !== String(b[k] == null ? '' : b[k])) r.push([k, a[k] == null ? '' : a[k], b[k] == null ? '' : b[k]]);
  });
  return r;
}
function sincronizar(d, quem) {
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var sh = planilhaEnsaios(), ss = sh.getParent(), pr = PropertiesService.getScriptProperties();
    var adm = ehAdm(quem), agora = new Date(), hist = [];
    var seq = Number(pr.getProperty('SEQ') || 0);
    var n = sh.getLastRow(), linhas = n > 1 ? sh.getRange(2, 1, n - 1, COLS.length).getValues() : [];
    var porId = {}; linhas.forEach(function (l, i) { if (l[0]) porId[l[0]] = i; });
    var recebidos = {}, renumerados = [], recusados = [];
    var anota = function (acao, o, campo, antes, depois) {
      hist.push([agora, quem === 'adm' ? ADMINS[0] + ' (adm)' : quem, acao, o.id, o.tipo || '', String(o.registro || ''), o.rua || o.local || '', campo || '', antes == null ? '' : String(antes), depois == null ? '' : String(depois)]);
    };
    (d.itens || []).forEach(function (it) {
      if (!it || !it.id) return;
      var i = porId[it.id], atual = i == null ? null : linhas[i];
      var antigo = atual ? JSON.parse(atual[11] || '{}') : null;
      if (it.apagado && (!antigo || atual[9] === 'apagado')) return;                        // nunca subiu ou já está na lixeira
      if (antigo && Number(antigo.atualizado || 0) > Number(it.atualizado || 0)) return;   // a planilha já tem uma alteração mais nova
      // ---- trava: quem pode mexer neste ensaio
      if (antigo) {
        var motivo = '';
        var lib = !it.apagado && liberadoPara(antigo, quem), dono = mesmoAutor(antigo.autor, quem) || lib;
        if (atual[9] === 'apagado') motivo = 'está na lixeira';
        else if (!it.apagado && soCamposPosEnvio(antigo, it.dados || {})) motivo = '';   // rompimentos: qualquer pessoa com senha
        else if (!adm && !dono) motivo = 'só ' + nomeAdm(antigo.autor) + ' (quem criou) ou o Takashi pode ' + (it.apagado ? 'apagar' : 'alterar') + '. Peça a correção pelo app';
        else if (!adm && !lib && String(atual[10] || '') && (it.apagado || !soCamposPosEnvio(antigo, it.dados || {})))
          motivo = 'já foi enviado ao PC; ' + (it.apagado ? 'só o Takashi pode apagar' : 'peça a correção pelo app para o Takashi liberar');
        if (motivo) { recusados.push({ id: it.id, motivo: (it.apagado ? 'Não apagou: ' : 'Alteração recusada: ') + motivo }); return; }
      }
      var o = it.apagado ? antigo : it.dados;
      if (!o) return;
      var antes = antigo ? JSON.parse(JSON.stringify(antigo)) : null;
      o.atualizado = Number(it.atualizado || Date.now());
      o.autor = antigo ? (antigo.autor || quem) : quem;   // o autor é sempre quem criou (pela senha), nunca o que o celular diz
      // liberação e pedido de correção só mudam pelas ações liberar/pedir/recusar, nunca pelo que o celular manda
      if (antigo && antigo.liberado) o.liberado = antigo.liberado; else delete o.liberado;
      if (antigo && antigo.pedido) o.pedido = antigo.pedido; else delete o.pedido;
      var fimCorrecao = false;
      if (o.liberado && !it.apagado && liberadoPara(o, quem) && Number(o.concluidoEm || 0) > Number(o.liberado.em || 0)) { delete o.liberado; fimCorrecao = true; }
      if (o.liberado && Number(o.liberado.ate || 0) <= Date.now()) delete o.liberado;
      o.alteradoPor = quem;
      // ensaio novo com número automático já usado por outro celular: pega o próximo livre
      if (!antigo && !it.apagado && o.regAuto) {
        var k = chaveNum(o), usados = {}, maior = 0;
        linhas.forEach(function (l) { if (!l[0] || l[9] === 'apagado') return; var x = JSON.parse(l[11] || '{}');
          if (chaveNum(x) !== k || /teste/i.test(String(x.registro))) return; usados[String(x.registro).trim()] = 1; maior = Math.max(maior, parseInt(x.registro, 10) || 0); });
        if (usados[String(o.registro).trim()]) { o.registro = String(maior + 1); renumerados.push({ id: o.id, registro: o.registro }); }
      }
      seq++;
      var sit = it.apagado ? 'apagado' : (o.concluido ? 'concluído' : 'rascunho');
      var enviado = atual ? atual[10] : '';
      if (sit === 'concluído' && it.pacote && o.tipo !== 'cimento' && String(enviado) !== String(o.atualizado)) {
        var nome = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyMMdd HHmm') + ' - ' + o.tipo + ' R' + (o.registro || '') + ' - ' + quem;
        nome = nome.replace(/[\\\/:*?"<>|;]/g, ' ').slice(0, 110) + '.json';
        var pac = { app: 'ensaios-campo-trincheira', versao: 1, exportado: new Date().toISOString(), ensaios: [it.pacote] };
        DriveApp.getFolderById(PASTA_ENTRADA).createFile(nome, JSON.stringify(pac, null, 1), 'application/json');
        enviado = String(o.atualizado);
      }
      // ---- histórico e lixeira
      if (sit === 'apagado') {
        o.apagado = true; o.apagadoPor = quem; o.apagadoEm = agora.toISOString();
        anota('apagou (foi para a LIXEIRA)', o);
        abaPlanilha(ss, 'LIXEIRA', COLS_LIXO, '#FCE4D6').appendRow([agora, quem === 'adm' ? ADMINS[0] : quem, o.id, o.tipo || '', String(o.registro || ''), o.data || '',
          o.rua || o.local || '', o.autor === 'adm' ? ADMINS[0] : (o.autor || ''), enviado ? 'sim' : 'não', '', JSON.stringify(o)]);
      } else if (!antigo) {
        if (o.concluido) anota('criou já concluído', o);
      } else if (antes.concluido || !mesmoAutor(antigo.autor, quem) || antes.liberado) {
        // rascunho do próprio autor não entra (seriam centenas de linhas enquanto ele digita)
        if (!antes.concluido && o.concluido) anota('concluiu', o);
        else diferencas(antes, o).forEach(function (df) { if (!/^(concluidoEm|liberado|pedido)/.test(df[0])) anota(antes.liberado ? 'corrigiu (liberado)' : 'alterou', o, df[0], df[1], df[2]); });
        if (fimCorrecao) anota('terminou a correção (travou de novo)', o);
      } else if (o.concluido) anota('concluiu', o);
      var linha = [o.id, o.tipo || '', String(o.registro || ''), o.data || '', o.rua || o.local || '', o.autor || '', quem,
                   new Date(o.atualizado), seq, sit, enviado, JSON.stringify(o)];
      if (i == null) { linhas.push(linha); porId[o.id] = linhas.length - 1; sh.appendRow(linha); }
      else { linhas[i] = linha; sh.getRange(i + 2, 1, 1, COLS.length).setValues([linha]); }
      sh.getRange(porId[o.id] + 2, 3).setNumberFormat('@').setValue(String(o.registro || ''));
      recebidos[o.id] = 1;
    });
    if (hist.length) { var hs = abaPlanilha(ss, 'HISTÓRICO', COLS_HIST, '#E2EFDA'); hs.getRange(hs.getLastRow() + 1, 1, hist.length, COLS_HIST.length).setValues(hist); }
    pr.setProperty('SEQ', String(seq));
    var desde = Number(d.desde || 0), mudados = [], volta = {};
    recusados.forEach(function (r) { volta[r.id] = r.motivo; });
    linhas.forEach(function (l) {
      if (!l[0] || (Number(l[8]) <= desde && !volta[l[0]])) return;
      var o = JSON.parse(l[11] || '{}'); o.enviadoPC = !!l[10] && String(l[10]) === String(o.atualizado);
      o.foiAoPC = !!String(l[10] || '');
      if (volta[l[0]]) o.recusado = volta[l[0]];
      mudados.push(o);
    });
    return { ok: true, quem: quem, adm: adm, seq: seq, itens: mudados, renumerados: renumerados, recusados: recusados };
  } finally { lock.releaseLock(); }
}
// ---------- Lixeira: listar e restaurar (POST {acao:'lixeira'} / {acao:'restaurar', id}) ----------
function listarLixeira(quem) {
  var sh = planilhaEnsaios(), adm = ehAdm(quem), n = sh.getLastRow(), r = [];
  if (n < 2) return { ok: true, adm: adm, itens: r };
  sh.getRange(2, 1, n - 1, COLS.length).getValues().forEach(function (l) {
    if (!l[0] || l[9] !== 'apagado') return;
    var o = JSON.parse(l[11] || '{}');
    if (!adm && !mesmoAutor(o.apagadoPor, quem)) return;
    r.push({ id: o.id, tipo: o.tipo, registro: o.registro, data: o.data, rua: o.rua || o.local || '', material: o.material, autor: o.autor === 'adm' ? ADMINS[0] : o.autor,
             apagadoPor: o.apagadoPor === 'adm' ? ADMINS[0] : o.apagadoPor, apagadoEm: o.apagadoEm, enviado: !!String(l[10] || '') });
  });
  return { ok: true, adm: adm, itens: r };
}
function restaurar(id, quem) {
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var sh = planilhaEnsaios(), ss = sh.getParent(), pr = PropertiesService.getScriptProperties(), n = sh.getLastRow();
    var linhas = n > 1 ? sh.getRange(2, 1, n - 1, COLS.length).getValues() : [];
    for (var i = 0; i < linhas.length; i++) {
      var l = linhas[i]; if (l[0] !== id) continue;
      if (l[9] !== 'apagado') return { ok: false, erro: 'esse ensaio não está na lixeira' };
      var o = JSON.parse(l[11] || '{}');
      if (!ehAdm(quem) && !mesmoAutor(o.apagadoPor, quem)) return { ok: false, erro: 'só quem apagou ou o administrador pode restaurar' };
      delete o.apagado; delete o.apagadoPor; delete o.apagadoEm;
      o.atualizado = Date.now(); o.alteradoPor = quem;
      var seq = Number(pr.getProperty('SEQ') || 0) + 1; pr.setProperty('SEQ', String(seq));
      // continua "enviado ao PC" se já tinha ido (o PC não lança de novo)
      var env = String(l[10] || ''); if (env) env = String(o.atualizado);
      sh.getRange(i + 2, 1, 1, COLS.length).setValues([[o.id, o.tipo || '', String(o.registro || ''), o.data || '', o.rua || o.local || '', o.autor || '', quem,
        new Date(o.atualizado), seq, o.concluido ? 'concluído' : 'rascunho', env, JSON.stringify(o)]]);
      sh.getRange(i + 2, 3).setNumberFormat('@').setValue(String(o.registro || ''));
      var agora = new Date(), q = quem === 'adm' ? ADMINS[0] : quem;
      abaPlanilha(ss, 'HISTÓRICO', COLS_HIST, '#E2EFDA').appendRow([agora, quem === 'adm' ? ADMINS[0] + ' (adm)' : quem, 'restaurou da LIXEIRA', o.id, o.tipo || '', String(o.registro || ''), o.rua || o.local || '', '', '', '']);
      var lx = ss.getSheetByName('LIXEIRA');
      if (lx && lx.getLastRow() > 1) {
        var ids = lx.getRange(2, 3, lx.getLastRow() - 1, 1).getValues(), feitos = lx.getRange(2, 10, lx.getLastRow() - 1, 1).getValues();
        for (var k = ids.length - 1; k >= 0; k--) if (ids[k][0] === id && !feitos[k][0]) { lx.getRange(k + 2, 10).setValue('restaurado em ' + Utilities.formatDate(agora, 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') + ' por ' + q); break; }
      }
      return { ok: true };
    }
    return { ok: false, erro: 'ensaio não encontrado' };
  } finally { lock.releaseLock(); }
}
// ---------- Pedido e liberação de correção ----------
// pedir {id, motivo}: quem não pode alterar pede; liberar {id, para}: só o Takashi, vale HORAS_LIBERACAO ou até concluir; recusar {id}
function pedidoCorrecao(d, quem) {
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    var sh = planilhaEnsaios(), ss = sh.getParent(), pr = PropertiesService.getScriptProperties(), n = sh.getLastRow();
    var linhas = n > 1 ? sh.getRange(2, 1, n - 1, COLS.length).getValues() : [], id = String(d.id || '');
    for (var i = 0; i < linhas.length; i++) {
      var l = linhas[i]; if (l[0] !== id) continue;
      if (l[9] === 'apagado') return { ok: false, erro: 'esse ensaio está na lixeira' };
      var o = JSON.parse(l[11] || '{}'), agora = new Date(), acao = '', obs = '';
      if (d.acao === 'pedir') {
        var motivo = String(d.motivo || '').trim().slice(0, 300);
        if (!motivo) return { ok: false, erro: 'escreva o que precisa corrigir' };
        o.pedido = { quem: quem, motivo: motivo, em: Date.now() }; acao = 'pediu correção'; obs = motivo;
      } else {
        if (!ehAdm(quem)) return { ok: false, erro: 'só o Takashi libera ou recusa correção' };
        if (d.acao === 'liberar') {
          var para = String(d.para || (o.pedido && o.pedido.quem) || o.autor || '').trim();
          if (!para) return { ok: false, erro: 'diga para quem liberar' };
          o.liberado = { para: para, por: nomeAdm(quem), em: Date.now(), ate: Date.now() + HORAS_LIBERACAO * 3600000 };
          acao = 'liberou correção para ' + nomeAdm(para) + ' (' + HORAS_LIBERACAO + ' h)'; obs = o.pedido ? o.pedido.motivo : '';
        } else { acao = 'recusou o pedido de ' + nomeAdm(o.pedido ? o.pedido.quem : '?'); obs = o.pedido ? o.pedido.motivo : ''; }
        delete o.pedido;
      }
      o.atualizado = Date.now();
      var seq = Number(pr.getProperty('SEQ') || 0) + 1; pr.setProperty('SEQ', String(seq));
      sh.getRange(i + 2, 8, 1, 2).setValues([[new Date(o.atualizado), seq]]);
      // mantém "enviado ao PC" valendo (o PC não lança de novo só por causa do pedido)
      if (String(l[10] || '') && String(l[10]) === String(JSON.parse(l[11] || '{}').atualizado)) sh.getRange(i + 2, 11).setValue(String(o.atualizado));
      sh.getRange(i + 2, 12).setValue(JSON.stringify(o));
      abaPlanilha(ss, 'HISTÓRICO', COLS_HIST, '#E2EFDA').appendRow([agora, quem === 'adm' ? ADMINS[0] + ' (adm)' : quem, acao, o.id, o.tipo || '', String(o.registro || ''), o.rua || o.local || '', 'motivo', '', obs]);
      return { ok: true };
    }
    return { ok: false, erro: 'ensaio não encontrado' };
  } finally { lock.releaseLock(); }
}
// ---------- Cópia diária da planilha ENSAIOS APP ----------
// rodar UMA VEZ pelo editor (menu Executar > ligarBackupDiario): liga a cópia de todo dia às 23h e já faz a primeira
function backupDiario() {
  var ss = planilhaEnsaios().getParent();
  var raiz = DriveApp.getFolderById(PASTA_ENTRADA).getParents().next();
  var it = raiz.getFoldersByName(PASTA_BACKUP), pasta = it.hasNext() ? it.next() : raiz.createFolder(PASTA_BACKUP);
  var nome = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyMMdd') + ' - ' + NOME_PLANILHA_ENSAIOS;
  var ja = pasta.getFilesByName(nome);
  if (ja.hasNext()) ja.next().setName(nome + ' (substituída ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'HHmm') + ')');
  DriveApp.getFileById(ss.getId()).makeCopy(nome, pasta);
}
function ligarBackupDiario() {
  ScriptApp.getProjectTriggers().forEach(function (g) { if (g.getHandlerFunction() === 'backupDiario') ScriptApp.deleteTrigger(g); });
  ScriptApp.newTrigger('backupDiario').timeBased().everyDays(1).atHour(23).inTimezone('America/Sao_Paulo').create();
  backupDiario();
  Logger.log('Cópia diária ligada (23h). Primeira cópia feita na pasta ' + PASTA_BACKUP);
}
// ---------- Rompimentos do Excel -> app (18/12) ----------
// O lançador grava ENTRADA\rompimentos-excel.csv (série;r7a;r7b;r28a;r28b, valores do Resumo aba Concreto).
// A cada 10 min este código lê o arquivo e leva para o app o que MUDOU no Excel desde a última leitura
// (o que foi digitado no app e não mudou no Excel fica como está). Rodar UMA VEZ ligarRompimentosExcel.
var ARQ_ROMP_EXCEL = 'rompimentos-excel.csv';
function aplicarRompimentosExcel() {
  var it = DriveApp.getFolderById(PASTA_ENTRADA).getFilesByName(ARQ_ROMP_EXCEL);
  if (!it.hasNext()) return 'sem arquivo';
  var linhas = it.next().getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, '').split(/\r?\n/);
  var pr = PropertiesService.getScriptProperties(), vistos = JSON.parse(pr.getProperty('ROMP_EXCEL') || '{}');
  var CAMPOS = ['r7a', 'r7b', 'r28a', 'r28b'], novos = {}, mudou = false;
  linhas.forEach(function (l) {
    var p = l.split(';'); if (p.length < 5 || !/^\d+$/.test(p[0].trim())) return;
    var reg = p[0].trim(), v = {};
    for (var i = 0; i < 4; i++) v[CAMPOS[i]] = String(p[i + 1] || '').trim();
    var ant = vistos[reg] || { r7a: '', r7b: '', r28a: '', r28b: '' }, dif = {};
    CAMPOS.forEach(function (k) { if (v[k] !== (ant[k] || '')) dif[k] = v[k]; });
    vistos[reg] = v;
    if (Object.keys(dif).length) { novos[reg] = dif; mudou = true; }
  });
  if (!mudou) return 'nada mudou';
  var lock = LockService.getScriptLock(); lock.waitLock(25000);
  var feitos = [];
  try {
    var sh = planilhaEnsaios(), ss = sh.getParent(), n = sh.getLastRow(), hist = [], agora = new Date();
    var seq = Number(pr.getProperty('SEQ') || 0);
    var dados = n > 1 ? sh.getRange(2, 1, n - 1, COLS.length).getValues() : [];
    var num = function (x) { var y = parseFloat(String(x == null ? '' : x).replace(',', '.')); return isNaN(y) ? null : Math.round(y * 100) / 100; };
    for (var i = 0; i < dados.length; i++) {
      var l = dados[i];
      if (l[1] !== 'concreto' || l[9] === 'apagado') continue;
      var reg = String(l[2]).trim(), dif = novos[reg]; if (!dif) continue;
      var o = JSON.parse(l[11] || '{}'), velho = o.atualizado, troca = [];
      Object.keys(dif).forEach(function (k) {
        if (num(o[k]) === num(dif[k])) return;                       // já igual (ex.: veio do próprio app)
        troca.push([agora, 'PC (Excel)', 'rompimento do Excel', o.id, 'concreto', reg, o.rua || o.local || '', k, String(o[k] == null ? '' : o[k]), dif[k]]);
        o[k] = dif[k];
      });
      if (!troca.length) continue;
      o.atualizado = Date.now(); o.alteradoPor = 'PC (Excel)'; seq++;
      var env = String(l[10] || ''); if (env && env === String(velho)) env = String(o.atualizado);   // continua "enviado ao PC"
      sh.getRange(i + 2, 7, 1, 6).setValues([['PC (Excel)', new Date(o.atualizado), seq, l[9], env, JSON.stringify(o)]]);
      hist = hist.concat(troca); feitos.push(reg);
    }
    pr.setProperty('SEQ', String(seq));
    if (hist.length) { var hs = abaPlanilha(ss, 'HISTÓRICO', COLS_HIST, '#E2EFDA'); hs.getRange(hs.getLastRow() + 1, 1, hist.length, COLS_HIST.length).setValues(hist); }
  } finally { lock.releaseLock(); }
  pr.setProperty('ROMP_EXCEL', JSON.stringify(vistos));
  return feitos.length ? 'atualizadas no app: ' + feitos.join(', ') : 'nada a trocar no app';
}
function ligarRompimentosExcel() {
  ScriptApp.getProjectTriggers().forEach(function (g) { if (g.getHandlerFunction() === 'aplicarRompimentosExcel') ScriptApp.deleteTrigger(g); });
  ScriptApp.newTrigger('aplicarRompimentosExcel').timeBased().everyMinutes(10).create();
  Logger.log('Rompimentos do Excel -> app ligado (a cada 10 min). Agora: ' + aplicarRompimentosExcel());
}
function resposta(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
