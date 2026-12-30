/**
 * @OnlyCurrentDoc
 * Central de Películas - servidor. Guarda tudo nesta planilha.
 * Aba "dados": chave | conteúdo | versão | quando | antes de apagar.  Aba "fotos": id | pedaços da foto.
 */
var CAB = { dados: ['chave', 'conteudo', 'versao', 'quando', 'antes'], fotos: ['id', 'partes'] };

function aba_(n) {
  var p = SpreadsheetApp.getActiveSpreadsheet(), a = p.getSheetByName(n);
  if (!a) { a = p.insertSheet(n); a.getRange(1, 1, 1, CAB[n].length).setValues([CAB[n]]); }
  return a;
}
function sai_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function linhas_(a) { var n = a.getLastRow() - 1; return n > 0 ? a.getRange(2, 1, n, 5).getValues() : []; }
function maior_(l) { return l.reduce(function (m, x) { return Math.max(m, Number(x[2]) || 0); }, 0); }
function mudou_(l, desde) {
  var d = [];
  l.forEach(function (x) {
    if (!x[0] || Number(x[2]) <= desde || (!desde && !x[1])) return;
    var k = String(x[0]), i = k.indexOf('/'), v = null;
    try { v = x[1] ? JSON.parse(x[1]) : null; } catch (e) { return; }
    d.push([k.slice(0, i), k.slice(i + 1), v]);
  });
  return d;
}
function trava_(f) { var t = LockService.getScriptLock(); t.waitLock(25000); try { return f(); } finally { t.releaseLock(); } }
function marca_(v) { CacheService.getScriptCache().put('v', String(v), 21600); }

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (!p.a) return HtmlService.createHtmlOutputFromFile('pagina').setTitle('Central de Películas').addMetaTag('viewport', 'width=device-width, initial-scale=1');
    if (p.a === 'foto') return sai_(foto_(String(p.id || '')));
    var desde = Number(p.desde) || 0, c = CacheService.getScriptCache().get('v');
    if (desde && c && Number(c) === desde) return sai_({ v: desde, docs: [] });
    return sai_(trava_(function () { var l = linhas_(aba_('dados')), v = maior_(l); marca_(v); return { v: v, docs: mudou_(l, desde) }; }));
  } catch (x) { return sai_({ erro: String(x && x.message || x) }); }
}

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.a === 'grava') return sai_(grava_(d));
    if (d.a === 'poeFoto') return sai_(poeFoto_(String(d.foto || '')));
    if (d.a === 'tiraFoto') return sai_(tiraFoto_(String(d.id || '')));
    throw new Error('pedido desconhecido');
  } catch (x) { return sai_({ erro: String(x && x.message || x) }); }
}

function grava_(d) {
  var ops = d.ops;
  if (!Array.isArray(ops) || ops.length > 2500) throw new Error('pedido grande demais');
  ops.forEach(function (o) {
    if (!/^(modelos|config|fichas|pedidos)$/.test(o.col) || !/^[\w-]{1,80}$/.test(o.id)) throw new Error('dado estranho');
  });
  return trava_(function () {
    var a = aba_('dados'), l = linhas_(a), n0 = l.length, onde = {}, v = maior_(l) + 1, agora = new Date(), tocou = {};
    l.forEach(function (x, i) { onde[x[0]] = i; });
    ops.forEach(function (o) {
      var k = o.col + '/' + o.id, i = onde[k], velho = i == null || !l[i][1] ? null : JSON.parse(l[i][1]), novo;
      if (o.x && !o.nv) { if (!velho) return; novo = null; }
      else {
        if (!velho && !o.nv) return;
        novo = {}; var q;
        if (velho && !o.x) for (q in velho) novo[q] = velho[q];
        for (q in (o.s || {})) novo[q] = o.s[q];
        (o.r || []).forEach(function (q) { delete novo[q]; });
      }
      var txt = novo ? JSON.stringify(novo) : '';
      if (txt.length > 40000) throw new Error('dado grande demais');
      if (i == null) { if (l.length > 6000) throw new Error('planilha cheia'); i = onde[k] = l.length; l.push([k, '', 0, '', '']); }
      l[i] = [k, txt, v, agora, novo ? l[i][4] : l[i][1]]; tocou[i] = 1;
    });
    var t = Object.keys(tocou).map(Number);
    if (!t.length) v--;
    else if (t.length > 6 || l.length > n0) a.getRange(2, 1, l.length, 5).setValues(l);
    else t.forEach(function (i) { a.getRange(i + 2, 1, 1, 5).setValues([l[i]]); });
    SpreadsheetApp.flush(); marca_(v);
    return { v: v, docs: mudou_(l, Number(d.desde) || 0) };
  });
}

/* fotos: texto base64 em pedaços, um ponto na frente para a planilha nunca ler como fórmula */
function poeFoto_(b) {
  if (!/^[A-Za-z0-9+\/=]{100,600000}$/.test(b)) throw new Error('foto inválida');
  return trava_(function () {
    var a = aba_('fotos'), id = Utilities.getUuid().replace(/-/g, '').slice(0, 20), l = [id];
    if (a.getLastRow() > 1500) throw new Error('muitas fotos');
    for (var i = 0; i < b.length; i += 45000) l.push('.' + b.slice(i, i + 45000));
    a.getRange(a.getLastRow() + 1, 1, 1, l.length).setValues([l]);
    return { id: id };
  });
}
function acha_(id) {
  if (!/^[\w-]{1,60}$/.test(id)) throw new Error('foto inválida');
  var a = aba_('fotos'); if (a.getLastRow() < 2) return null;
  return a.getRange(2, 1, a.getLastRow() - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
}
function foto_(id) {
  var c = acha_(id); if (!c) return { erro: 'sem foto' };
  return { foto: c.getSheet().getRange(c.getRow(), 2, 1, c.getSheet().getLastColumn() - 1).getValues()[0].map(function (x) { return String(x).slice(1); }).join('') };
}
function tiraFoto_(id) { return trava_(function () { var c = acha_(id); if (c) c.getSheet().deleteRow(c.getRow()); return { ok: 1 }; }); }
