/**
 * Negociaciones PDV — API de la app para promotores, supervisores y jefe de ventas.
 *
 * Va pegado en Extensiones > Apps Script de la planilla "Negociaciones_PDV_datos".
 * Lee las pestañas PDV, VENTA, CONTRATOS, PENDIENTES, USUARIOS y CONFIG,
 * revisa la contraseña (celular) del lado de Google y devuelve solo los clientes
 * de cada perfil. Los celulares nunca salen de la planilla.
 *
 * Implementar: Implementar > Nueva implementación > Aplicación web
 *   - Ejecutar como: Yo
 *   - Quién tiene acceso: Cualquier usuario
 */

var HOJAS = { PDV: 'PDV', VENTA: 'VENTA', CONTRATOS: 'CONTRATOS', PEND: 'PENDIENTES', USR: 'USUARIOS', CFG: 'CONFIG' };
var TOKEN_DIAS = 60;      // la sesión dura 60 días en el celular
var MAX_FALLOS = 5;       // intentos fallidos antes de bloquear 15 minutos
var MAX_MESES = 12;       // meses de venta que muestra la app

/* ================= entrada web ================= */

function doGet(e) {
  return responder_((e && e.parameter) || {});
}

function doPost(e) {
  var q = {};
  try { q = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { q = {}; }
  return responder_(q);
}

function responder_(q) {
  var out;
  try {
    if (q.a === 'perfiles') out = perfiles_();
    else if (q.a === 'login') out = login_(q.rol, q.id, q.clave);
    else if (q.a === 'datos') out = datos_(q.token);
    else out = { ok: false, error: 'Acción desconocida' };
  } catch (err) {
    out = { ok: false, error: 'Error en la planilla: ' + (err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= acciones ================= */

function perfiles_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('perfiles');
  if (hit) return JSON.parse(hit);
  var T = leerTablas_();
  var D = construirDatos_(T, fmtFecha_());
  var out = listarPerfiles_(T.USR, D);
  try { cache.put('perfiles', JSON.stringify(out), 300); } catch (e) {}
  return out;
}

function login_(rol, id, clave) {
  rol = String(rol || ''); id = String(id || '');
  var cache = CacheService.getScriptCache();
  var key = 'f_' + rol + '_' + id.replace(/[^\w]/g, '').slice(0, 60);
  var fallos = Number(cache.get(key) || 0);
  if (fallos >= MAX_FALLOS) return { ok: false, error: 'Demasiados intentos. Probá de nuevo en 15 minutos.' };

  var T = leerTablas_();
  var u = buscarUsuario_(T.USR, rol, id);
  if (!u || !u.cel || canon_(clave) !== canon_(u.cel)) {
    cache.put(key, String(fallos + 1), 900);
    return { ok: false, error: 'Contraseña incorrecta. Es tu número de celular con característica, sin 0 ni 15.' };
  }
  cache.remove(key);
  var D = construirDatos_(T, fmtFecha_());
  return respuestaDatos_(u, D, firmar_({ r: u.rol, i: u.id, e: Date.now() + TOKEN_DIAS * 864e5 }), T.USR);
}

function datos_(token) {
  var t = verificar_(token);
  if (!t) return { ok: false, sesion: false, error: 'La sesión venció. Entrá de nuevo con tu celular.' };
  var T = leerTablas_();
  var u = buscarUsuario_(T.USR, t.r, t.i);
  if (!u) return { ok: false, sesion: false, error: 'Tu usuario no está activo. Consultá con el analista.' };
  var D = construirDatos_(T, fmtFecha_());
  return respuestaDatos_(u, D, token, T.USR);
}

/* ================= lectura de la planilla ================= */

function leerTablas_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  function tabla(nombre, opcional) {
    var sh = ss.getSheetByName(nombre);
    if (!sh) { if (opcional) return []; throw new Error('falta la pestaña ' + nombre); }
    var v = sh.getDataRange().getValues();
    if (v.length < 2) return [];
    var h = v[0].map(function (x) { return norm_(x); });
    return v.slice(1).filter(function (r) { return r.some(function (c) { return c !== '' && c !== null; }); })
      .map(function (r) { var o = {}; h.forEach(function (k, i) { if (k) o[k] = r[i]; }); return o; });
  }
  return {
    tz: ss.getSpreadsheetTimeZone(),
    PDV: tabla(HOJAS.PDV), VENTA: tabla(HOJAS.VENTA), CONTRATOS: tabla(HOJAS.CONTRATOS, true),
    PEND: tabla(HOJAS.PEND, true), USR: tabla(HOJAS.USR), CFG: tabla(HOJAS.CFG, true)
  };
}

function fmtFecha_() {
  var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return function (d, f) { return Utilities.formatDate(d, tz, f); };
}

/* ================= lógica (pura, sin servicios de Google) ================= */

var TAGS_ = [
  ['Exclusividad', /EXCLUSIV/],
  ['Equipos de frío', /EQUIPO|FR[IÍ]O|HELADERA/],
  ['Espacio / góndola', /PUNTERA|G[OÓ]NDOLA|SHARE|ESPACIO|EXHIBICI|EJECUCI/],
  ['Imagen', /IMAGEN|CARTEL|INDUMENTARIA|CARTA\b|CARTA |MARQUESINA|TOLDO|SOMBRILL|IDENTIFICACI|PIZARR|PINTURA|PLOTEO|MEN[UÚ]|LOGO|AFICHE|VINILO|LUMINOSO/],
  ['Redes / eventos', /REDES|EVENTO|SPONSOR|MUNDIAL|ANIVERSARIO|ACCI[OÓ]N/]
];

function norm_(s) {
  return String(s == null ? '' : s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9%]+/g, ' ').trim();
}

/** Busca el valor de una columna por varios nombres posibles. */
function col_(o, nombres) {
  for (var i = 0; i < nombres.length; i++) {
    var k = norm_(nombres[i]);
    if (Object.prototype.hasOwnProperty.call(o, k)) {
      var v = o[k];
      if (v !== '' && v !== null && v !== undefined) return v;
    }
  }
  return null;
}

function txt_(v) {
  if (v === null || v === undefined) return null;
  var s = String(v).trim();
  return s && s !== '0' && s !== '-' ? s : null;
}

function num_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = String(v).trim().replace(/\$|\s/g, '');
  if (!s) return null;
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  var n = Number(s);
  return isFinite(n) ? n : null;
}

function fecha_(v, fd) {
  if (v === null || v === undefined || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? null : fd(v, 'yyyy-MM-dd');
  var s = String(v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return m[1] + '-' + m[2] + '-' + m[3];
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return null;
}

function mes_(v, fd) {
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? null : fd(v, 'yyyy-MM');
  var s = String(v || '').trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})/))) return m[1] + '-' + m[2];
  if ((m = s.match(/^(\d{1,2})\/(\d{4})$/))) return m[2] + '-' + ('0' + m[1]).slice(-2);
  if ((m = s.match(/^\d{1,2}\/(\d{1,2})\/(\d{4})$/))) return m[2] + '-' + ('0' + m[1]).slice(-2);
  return null;
}

/** "TOTAL CERVEZAS 25% | TOTAL AGUAS 32%" -> [["TOTAL CERVEZAS",25],["TOTAL AGUAS",32]] */
function pcts_(v) {
  var s = txt_(v);
  if (!s) return [];
  return s.split('|').map(function (x) { return x.trim(); }).filter(String).map(function (x) {
    var m = x.match(/^(.*?)\s+(\d+(?:[.,]\d+)?)\s*%$/);
    return m ? [m[1].trim(), Number(m[2].replace(',', '.'))] : [x, null];
  });
}

function canon_(x) {
  var d = String(x == null ? '' : x).replace(/\D/g, '');
  if (d.length >= 12 && d.indexOf('54') === 0) d = d.slice(2);
  if (d.length === 11 && d.charAt(0) === '9') d = d.slice(1);
  if (d.charAt(0) === '0') d = d.slice(1);
  if (d.length === 12) {
    if (d.slice(4, 6) === '15') d = d.slice(0, 4) + d.slice(6);
    else if (d.slice(3, 5) === '15') d = d.slice(0, 3) + d.slice(5);
    else if (d.slice(2, 4) === '15') d = d.slice(0, 2) + d.slice(4);
  }
  return d;
}

function rolDe_(perfil) {
  var p = norm_(perfil);
  if (p.indexOf('promotor') === 0) return 'prom';
  if (p.indexOf('supervisor') === 0) return 'sup';
  if (p.indexOf('jefe') === 0) return 'jefe';
  return null;
}

function usuarios_(USR) {
  return USR.map(function (o) {
    var rol = rolDe_(col_(o, ['Perfil']));
    var vdr = num_(col_(o, ['VDR']));
    var mesa = txt_(col_(o, ['Mesa']));
    var nombre = txt_(col_(o, ['Nombre'])) || '';
    var activo = norm_(col_(o, ['Activo']) || 'SI') !== 'no';
    var id = rol === 'prom' ? (vdr == null ? '' : String(vdr)) : rol === 'sup' ? (mesa || '') : nombre;
    return { rol: rol, id: id, nombre: nombre, vdr: vdr, mesa: mesa, cel: col_(o, ['Celular (contraseña)', 'Celular']), activo: activo };
  }).filter(function (u) { return u.rol && u.id && u.activo; });
}

function buscarUsuario_(USR, rol, id) {
  var l = usuarios_(USR);
  for (var i = 0; i < l.length; i++) if (l[i].rol === rol && l[i].id === String(id)) return l[i];
  return null;
}

function construirDatos_(T, fd) {
  // ---- venta por cliente y mes ----
  var meses = {}, vrows = [];
  T.VENTA.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente'])), mk = mes_(col_(o, ['Mes', 'Período', 'Periodo']), fd);
    if (c == null || !mk) return;
    meses[mk] = 1;
    vrows.push({ c: c, mk: mk, o: o });
  });
  var M = Object.keys(meses).sort().slice(-MAX_MESES), Mi = {};
  M.forEach(function (k, i) { Mi[k] = i; });
  var V = {};
  vrows.forEach(function (x) {
    if (!(x.mk in Mi)) return;
    var v = V[x.c] || (V[x.c] = { bu: 0, bc: 0, bun: 0, bag: 0, bot: 0, ib: 0, idc: 0, inet: 0, m: M.map(function () { return null; }) });
    var o = x.o, b = num_(col_(o, ['Bultos'])) || 0;
    v.bu += b; v.bc += num_(col_(o, ['Bultos cerveza'])) || 0; v.bun += num_(col_(o, ['Bultos UNG'])) || 0;
    v.bag += num_(col_(o, ['Bultos aguas'])) || 0; v.bot += num_(col_(o, ['Bultos otros'])) || 0;
    v.ib += num_(col_(o, ['Importe bruto', 'Importes brutos $'])) || 0;
    v.idc += num_(col_(o, ['Descuento', 'Descuentos concedidos $'])) || 0;
    v.inet += num_(col_(o, ['Importe neto', 'Importes netos $'])) || 0;
    var i = Mi[x.mk];
    v.m[i] = Math.round(((v.m[i] || 0) + b) * 10) / 10;
  });

  // ---- contratos ----
  var C = {};
  T.CONTRATOS.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente']));
    if (c == null) return;
    (C[c] = C[c] || []).push({
      principal: norm_(col_(o, ['Principal']) || '') === 'si',
      car: txt_(col_(o, ['Carpeta'])), tipo: txt_(col_(o, ['Tipo de documento'])),
      mot: txt_(col_(o, ['Lo que se le pide al PDV', 'MOTIVO (lo que se le pide al PDV)'])),
      cp: txt_(col_(o, ['Compromiso del cliente', 'CONTRAPRESTACION (compromiso del cliente)'])),
      vif: txt_(col_(o, ['Lo que da Vifood', 'Lo que da Vifood (referencia)'])),
      ung: txt_(col_(o, ['Compromiso UNG', 'Compromiso UNG (referencia)'])),
      fa: fecha_(col_(o, ['Fecha acuerdo']), fd), fap: txt_(col_(o, ['Precisión fecha'])),
      vc: fecha_(col_(o, ['Vence según contrato', 'Vence según el documento']), fd), vcp: txt_(col_(o, ['Precisión vencimiento'])),
      dur: txt_(col_(o, ['Duración'])), ftxt: txt_(col_(o, ['Fecha (texto del contrato)'])),
      vtxt: txt_(col_(o, ['Vigencia (texto del contrato)'])), url: txt_(col_(o, ['Link', 'Archivo']))
    });
  });

  // ---- pendientes ----
  var P = {};
  T.PEND.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente']));
    if (c == null) return;
    (P[c] = P[c] || []).push({ est: txt_(col_(o, ['Estado'])), com: txt_(col_(o, ['Comentario'])),
      mes: txt_(col_(o, ['Mes / año', 'Mes'])), url: txt_(col_(o, ['Link'])) });
  });

  // ---- PDV ----
  var pdv = [];
  T.PDV.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente']));
    if (c == null) return;
    var cts = C[c] || [], mi = 0;
    cts.forEach(function (x, i) { if (x.principal) mi = i; });
    var tagTxt = cts.map(function (x) { return (x.mot || '') + ' ' + (x.tipo || ''); }).join(' ').toUpperCase();
    var v = V[c] || { bu: 0, bc: 0, bun: 0, bag: 0, bot: 0, ib: 0, idc: 0, inet: 0, m: M.map(function () { return null; }) };
    var r = {
      c: c, n: txt_(col_(o, ['Nombre de fantasía'])), r: txt_(col_(o, ['Razón social'])),
      loc: txt_(col_(o, ['Localidad'])), mesa: txt_(col_(o, ['Mesa'])), sup: txt_(col_(o, ['Supervisor'])),
      vdr: num_(col_(o, ['VDR'])), can: txt_(col_(o, ['Canal'])), sub: txt_(col_(o, ['Subcanal'])),
      polo: norm_(col_(o, ['Polo gastronómico', 'Pertenece a un POLO GASTRONOMICO']) || '') === 'si',
      ini: fecha_(col_(o, ['Inicio negociación', 'Inicio negociación (Chess)']), fd),
      ven: fecha_(col_(o, ['Vence negociación', 'Vence (fin negociación Chess)']), fd),
      dsc: pcts_(col_(o, ['Descuentos (grupo o SKU)', 'SKU o grupo con descuento (negociación)'])),
      bf: num_(col_(o, ['Bultos fijos'])), ret: pcts_(col_(o, ['% retorno (grupo)'])),
      ctrl: txt_(col_(o, ['Control contrato vs Chess'])), asig: txt_(col_(o, ['Nota asignación'])),
      nct: cts.length, mi: cts.length ? mi : null,
      cts: cts.map(function (x) { var y = {}; for (var k in x) if (k !== 'principal' && x[k] != null) y[k] = x[k]; return y; }),
      pend: P[c] || [],
      tg: TAGS_.filter(function (t) { return t[1].test(tagTxt); }).map(function (t) { return t[0]; }),
      m: v.m
    };
    {
      r.bu = Math.round(v.bu * 100) / 100; r.bc = Math.round(v.bc * 10) / 10; r.bun = Math.round(v.bun * 10) / 10;
      r.bag = Math.round(v.bag * 10) / 10; r.bot = Math.round(v.bot * 10) / 10;
      r.ib = Math.round(v.ib); r.idc = Math.round(v.idc); r.inet = Math.round(v.inet);
      r.pd = v.ib ? Math.round(v.idc / v.ib * 10000) / 10000 : null;
    }
    for (var k in r) if (r[k] === null || (Array.isArray(r[k]) && !r[k].length && k !== 'm')) delete r[k];
    pdv.push(r);
  });

  var cfg = {};
  T.CFG.forEach(function (o) { var k = norm_(col_(o, ['Clave'])); if (k) cfg[k] = col_(o, ['Valor']); });
  var act = cfg['datos actualizados al'];
  return {
    meta: {
      meses: M, fuente: txt_(cfg['fuente']), nota: txt_(cfg['nota de cobertura']),
      actualizado: act ? (fecha_(act, fd) || txt_(act)) : null
    },
    pdv: pdv
  };
}

function etiquetas_(USR) {
  var e = {};
  usuarios_(USR).forEach(function (u) { if (u.vdr != null) e[String(u.vdr)] = u.nombre; });
  return e;
}

function listarPerfiles_(USR, D) {
  var us = usuarios_(USR), out = { ok: true, prom: [], sup: [], jefe: [], vdr: etiquetas_(USR), meta: D.meta };
  us.forEach(function (u) {
    if (u.rol === 'prom') {
      var mine = D.pdv.filter(function (p) { return String(p.vdr) === u.id; }), cnt = {};
      mine.forEach(function (p) { cnt[p.mesa] = (cnt[p.mesa] || 0) + 1; });
      var mesa = Object.keys(cnt).sort(function (a, b) { return cnt[b] - cnt[a]; })[0] || '';
      out.prom.push({ id: u.id, nombre: u.nombre, mesa: mesa, n: mine.length });
    } else if (u.rol === 'sup') {
      var a = D.pdv.filter(function (p) { return p.mesa === u.id; }), vs = {};
      a.forEach(function (p) { if (p.vdr != null) vs[p.vdr] = 1; });
      out.sup.push({ id: u.id, nombre: u.nombre, n: a.length, np: Object.keys(vs).length });
    } else if (u.rol === 'jefe') {
      out.jefe.push({ id: u.id, nombre: u.nombre, n: D.pdv.length });
    }
  });
  out.prom.sort(function (a, b) { return Number(a.id) - Number(b.id); });
  return out;
}

function filtrar_(u, pdv) {
  if (u.rol === 'prom') return pdv.filter(function (p) { return String(p.vdr) === u.id; });
  if (u.rol === 'sup') return pdv.filter(function (p) { return p.mesa === u.id; });
  return pdv;
}

function respuestaDatos_(u, D, token, USR) {
  return {
    ok: true, token: token,
    perfil: { rol: u.rol, id: u.id, nombre: u.nombre, mesa: u.mesa },
    vdr: etiquetas_(USR), meta: D.meta, pdv: filtrar_(u, D.pdv)
  };
}

/* ================= sesión firmada ================= */

function secreto_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('SECRETO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRETO', s); }
  return s;
}

function firmar_(obj) {
  var body = Utilities.base64EncodeWebSafe(JSON.stringify(obj));
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, secreto_()));
  return body + '.' + sig;
}

function verificar_(token) {
  if (!token || String(token).indexOf('.') < 0) return null;
  var parts = String(token).split('.');
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secreto_()));
  if (sig !== parts[1]) return null;
  try {
    var obj = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
    return obj && obj.e > Date.now() ? obj : null;
  } catch (e) { return null; }
}

/** Para probar desde el editor: muestra cuántos PDV ve cada perfil. */
function probar() {
  var T = leerTablas_();
  var D = construirDatos_(T, fmtFecha_());
  var P = listarPerfiles_(T.USR, D);
  Logger.log('PDV: ' + D.pdv.length + ' · meses: ' + D.meta.meses.join(', '));
  P.prom.forEach(function (p) { Logger.log('Promotor ' + p.nombre + ' (VDR ' + p.id + '): ' + p.n + ' PDV'); });
  P.sup.forEach(function (s) { Logger.log('Supervisor ' + s.nombre + ' (' + s.id + '): ' + s.n + ' PDV'); });
  P.jefe.forEach(function (j) { Logger.log('Jefe ' + j.nombre + ': ' + j.n + ' PDV'); });
}
