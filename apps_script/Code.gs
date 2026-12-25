/**
 * Negociaciones PDV — planilla de datos + API de la app.
 *
 * Va pegado en Extensiones > Apps Script de la planilla "Negociaciones PDV (datos de la app)".
 *
 * CADA VEZ QUE ACTUALIZÁS (vos):
 *   1. Menú "Negociaciones PDV" > "Vaciar las bases para pegar las nuevas".
 *   2. Pegá en A1 de cada pestaña, tal cual salen de Chess (no hace falta agregar columnas):
 *        NEGOCIACIONES  <- plantilla de negociaciones de Chess, hoja "Negociaciones" completa
 *        PADRON         <- padrón de clientes de Chess
 *        BULTOS         <- liquidación de bultos de Chess
 *        VENTA          <- la tabla dinámica de la venta (ver pestaña LEEME)
 *        SIN CARGO      <- la misma tabla dinámica, filtrada por Bonific = 1 (100%)
 *   3. Menú "Negociaciones PDV" > "Actualizar datos de la app".
 *   La app toma los datos nuevos la próxima vez que cada uno la abre o toca Actualizar.
 *
 * El vendedor sale de la ruta del cliente (padrón), el supervisor de VENDEDORES y el canal de CANALES.
 * HISTORIAL guarda cada negociación que pasó por Chess: lo que se vence y desaparece de la plantilla
 * sigue en la app como "ya no está en Chess" (12 meses, o lo que diga CONFIG "Meses de historial").
 *
 * A MANO (cuando cambie algo): CONTRATOS, PENDIENTES, POLO, MESAS, VENDEDORES, CANALES, REASIGNAR, USUARIOS, CONFIG.
 * Las pestañas APP e HISTORIAL las arma el script: no las edites.
 *
 * Implementar una vez: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 */

var HOJAS = {
  NEG: 'NEGOCIACIONES', BUL: 'BULTOS', PAD: 'PADRON', VEN: 'VENTA', SC: 'SIN CARGO',
  CON: 'CONTRATOS', PEN: 'PENDIENTES', POLO: 'POLO', MESAS: 'MESAS', REA: 'REASIGNAR',
  USR: 'USUARIOS', CFG: 'CONFIG', APP: 'APP', HIS: 'HISTORIAL', VEND: 'VENDEDORES', CAN: 'CANALES', DRV: 'DRIVE NUEVOS'
};
var VERSION_ = '25/12 (anulados con su último promotor; historial con fechas fijas; revisión del Drive por carpetas)';  // se muestra al actualizar, para saber qué código está pegado
var HIS_COLS = ['Cod cliente', 'Razón social', 'Fantasía', 'VDR', 'Mesa', 'Fecha inicio', 'Fecha fin', 'Descuentos', 'Bultos variables', 'Primera vez visto', 'Última vez visto'];
var TOKEN_DIAS = 60;   // la sesión dura 60 días en el celular
var MAX_FALLOS = 5;    // intentos fallidos antes de bloquear 15 minutos
var MAX_MESES = 12;    // meses de venta que muestra la app
var COINCIDE_DIAS = 60; // contrato y Chess "coinciden" si vencen con menos de 60 días de diferencia

/* ================= menú ================= */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Negociaciones PDV')
    .addItem('Vaciar las bases para pegar las nuevas', 'vaciarBases')
    .addItem('Actualizar datos de la app', 'actualizarApp')
    .addItem('Ver cuántos PDV ve cada perfil', 'probar')
    .addItem('Resetear la clave de alguien', 'resetearClave')
    .addItem('Poner una clave a alguien', 'ponerClave')
    .addSeparator()
    .addItem('Revisar contratos subidos al Drive', 'revisarDrive')
    .addItem('Activar la revisión diaria del Drive (7 h)', 'activarRevisionDiaria')
    .addToUi();
}

function actualizarApp() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r = procesar_();
  var msg = 'Listo: ' + r.pdv + ' PDV con negociación · venta ' + r.meses + (r.avisos.length ? '\n\nRevisar:\n- ' + r.avisos.join('\n- ') : '') + '\n\nVersión del script: ' + VERSION_;
  try { SpreadsheetApp.getUi().alert('Datos de la app actualizados', msg, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { ss.toast(msg, 'Negociaciones PDV', 10); }
}

/* ================= contratos subidos al Drive ================= */

var CARPETA_CONTRATOS_ = '1bbIFeeztK2flUMZFmquFLi6WPRAlu8E_';  // ACUERDOS VIFOOD (se puede cambiar en CONFIG: "Carpeta de contratos")
var DRV_COLS = ['Subido', 'Modificado', 'Mesa', 'Carpeta', 'Archivo', 'Cod cliente', 'Subido por', 'Estado', 'Link', 'Id', 'Carpeta Id'];
var DRV_FALTA_ = 'Falta leer', DRV_OK_ = 'Ya está en CONTRATOS';

/** Menú: busca los archivos nuevos en la carpeta de contratos y los anota en DRIVE NUEVOS. */
function revisarDrive() {
  var r = revisarDrive_(), ss = SpreadsheetApp.getActiveSpreadsheet();
  var msg = r.nuevos + ' archivos nuevos desde el ' + r.desde + '.\n' + (r.cortado ? 'No llegó a revisar todas las carpetas (tardó mucho): volvé a correrlo.\n' : '') + r.falta + ' archivos (' + r.pdv + ' PDV) esperan que se lean y se carguen en CONTRATOS.' +
    (r.sinCod ? '\n' + r.sinCod + ' sin código de cliente: completalo en la columna "Cod cliente" de DRIVE NUEVOS.' : '') +
    '\n\nLa app ya los muestra en "Contratos a cargar" como "Subido al Drive, falta leer".';
  try { SpreadsheetApp.getUi().alert('Contratos subidos al Drive', msg, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { ss.toast(msg, 'Negociaciones PDV', 10); }
}

/** La corre el disparador diario. */
function revisarDriveAuto() { revisarDrive_(); }

function activarRevisionDiaria() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'revisarDriveAuto') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('revisarDriveAuto').timeBased().everyDays(1).atHour(7).create();
  revisarDrive_();
  SpreadsheetApp.getUi().alert('Listo', 'Todos los días a las 7 se revisa la carpeta de contratos del Drive y se actualiza DRIVE NUEVOS y la app. No hace falta tocar nada.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function revisarDrive_() {
  var props = PropertiesService.getScriptProperties(), tz = Session.getScriptTimeZone(), ahora = new Date();
  var cfg = {}; leerTabla_(HOJAS.CFG, true).forEach(function (o) { var k = norm_(col_(o, ['Clave'])); if (k) cfg[k] = col_(o, ['Valor']); });
  var raiz = String(cfg['carpeta de contratos'] || CARPETA_CONTRATOS_).replace(/.*folders\//, '').replace(/[?#].*$/, '').trim();
  var desdeIso = props.getProperty('DRV_DESDE2') || '2026-12-01T03:00:00Z', desde = new Date(desdeIso);
  // se recorren las carpetas (los archivos que suben otros no aparecen en la búsqueda de Drive): completas las de los últimos
  // ~3 meses; de las más viejas (este año y el anterior) solo lo suelto y las subcarpetas nuevas
  var corte = new Date(desde.getTime() - 100 * 864e5);
  var ctx = { t0: Date.now(), desde: desde.getTime(), cutYM: corte.getFullYear() * 12 + corte.getMonth() + 1, cutY: corte.getFullYear(),
    minY: ahora.getFullYear() - 1, cargados: {}, archivos: [], carpetas: {}, cortado: false };
  leerTabla_(HOJAS.CON, true).forEach(function (o) { var m = String(col_(o, ['Link']) || '').match(/[-\w]{25,}/); if (m) ctx.cargados[m[0]] = 1; });
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(HOJAS.DRV) || ss.insertSheet(HOJAS.DRV);
  var prev = {}, orden = [];
  aObjetos_(sh.getDataRange().getValues()).forEach(function (o) {
    var id = txt_(col_(o, ['Id'])); if (!id) return;
    prev[id] = DRV_COLS.map(function (c) { var v = col_(o, [c]); return v == null ? '' : v; }); orden.push(id);
  });
  recorrer_(DriveApp.getFolderById(raiz), [], ctx, false);
  var nuevos = 0;
  ctx.archivos.forEach(function (a) {
    var fila = prev[a.id];
    if (!fila) {
      fila = new Array(DRV_COLS.length); prev[a.id] = fila; orden.push(a.id); nuevos++;
      fila[0] = Utilities.formatDate(a.cr, tz, 'dd/MM/yyyy HH:mm'); fila[5] = a.cod; fila[7] = '';
      var quien = ''; try { var ow = a.f.getOwner(); quien = ow ? (ow.getName() || ow.getEmail()) : ''; } catch (e) {}
      fila[6] = quien;
    }
    fila[1] = Utilities.formatDate(a.f.getLastUpdated(), tz, 'dd/MM/yyyy HH:mm');
    fila[2] = String(a.ruta[0] || '').replace(/^MESA\s+/i, '');
    fila[3] = a.ruta.join(' / '); fila[4] = a.f.getName(); if (!fila[5]) fila[5] = a.cod;
    fila[8] = a.f.getUrl(); fila[9] = a.id; fila[10] = a.carpeta;
  });
  // estado: ya está en CONTRATOS (el mismo archivo, u otra hoja del mismo contrato subida en la misma carpeta esos días);
  // un estado escrito a mano (ej. "No es contrato") se respeta
  var DRV = {}, falta = 0, sinCod = 0;
  orden.forEach(function (id) {
    var r = prev[id], est = String(r[7] || ''), cr = fechaHora_(r[0]) || 0;
    var hermano = (ctx.carpetas[r[10]] || []).some(function (h) { return h.ok && Math.abs(h.cr - cr) <= 3 * 864e5; });
    if (ctx.cargados[id] || hermano) r[7] = DRV_OK_;
    else if (!est || est === DRV_OK_) r[7] = DRV_FALTA_;
    if (r[7] !== DRV_FALTA_) return;
    falta++;
    var cods = String(r[5] || '').match(/\d+/g);
    if (!cods) { sinCod++; return; }
    var d = fechaTxt_(r[0]);
    cods.forEach(function (c) { var x = DRV[c] || (DRV[c] = { n: 0, f: d }); x.n++; if (d && (!x.f || d > x.f)) x.f = d; });
  });
  var filas = orden.map(function (id) { return prev[id]; }).sort(function (a, b) { return (fechaHora_(b[0]) || 0) - (fechaHora_(a[0]) || 0); });
  sh.clearContents();
  sh.getRange(1, 1, 1, DRV_COLS.length).setValues([DRV_COLS]);
  if (filas.length) {
    sh.getRange(2, 1, filas.length, 2).setNumberFormat('@');  // fecha y hora como texto, en hora de Argentina
    sh.getRange(2, 6, filas.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, filas.length, DRV_COLS.length).setValues(filas.map(function (r) {
      return r.map(function (v) { return esFecha_(v) ? Utilities.formatDate(v, tz, 'dd/MM/yyyy HH:mm') : (v == null ? '' : v); }); }));
  }
  sh.setFrozenRows(1);
  props.setProperty('DRV', JSON.stringify(DRV));
  // si no llegó a recorrer todo (tiempo), la próxima vez vuelve a mirar desde la misma fecha
  if (!ctx.cortado) props.setProperty('DRV_DESDE2', new Date(ahora.getTime() - 36e5).toISOString());
  return { nuevos: nuevos, falta: falta, pdv: Object.keys(DRV).length, sinCod: sinCod, cortado: ctx.cortado,
    desde: Utilities.formatDate(desde, tz, 'dd/MM') };
}

var MESES_TXT_ = { ENERO: 1, FEBRERO: 2, MARZO: 3, ABRIL: 4, MAYO: 5, JUNIO: 6, JULIO: 7, AGOSTO: 8, SEPTIEMBRE: 9, SETIEMBRE: 9, OCTUBRE: 10, NOVIEMBRE: 11, DICIEMBRE: 12,
  ENE: 1, FEB: 2, MAR: 3, ABR: 4, MAY: 5, JUN: 6, JUL: 7, AGO: 8, SEP: 9, SET: 9, OCT: 10, NOV: 11, DIC: 12 };

/** Mes de una carpeta tipo "DICIEMBRE", "02_FEBRERO" o "2026 Diciembre" (solo el mes, sin otro texto); 0 si no es. */
function mesCarpeta_(nombre) {
  var s = String(nombre || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[\d_\-\s.]+/g, ' ').replace(/\bDE\b/g, ' ').trim();
  return MESES_TXT_[s] || 0;
}

/** Códigos de cliente de una carpeta o archivo que empieza con el código ("19111-bios", "17287 (vazquez) y 19108 (diaz)"). */
function codigos_(nombre) {
  var s = String(nombre || ''), solo = s.match(/^\s*(\d{3,6})\s*$/);
  if (solo) return +solo[1] >= 2020 && +solo[1] <= 2035 ? '' : solo[1];  // carpeta que es solo el código ("13003")
  var m = s.match(/^\s*(\d{2,6})\s*(?:[-–_(]|\s[A-Za-zÁÉÍÓÚÑáéíóúñ(]|\s+\d{2,6}\b)/);
  if (!m || mesCarpeta_(s)) return '';
  var l = [m[1]];
  (s.slice(s.indexOf(m[1]) + m[1].length).match(/\b\d{3,6}\b/g) || []).forEach(function (x) { var n = +x; if (!(n >= 2020 && n <= 2035) && l.indexOf(x) < 0) l.push(x); });
  return l.join(' ');
}

/** Recorre la carpeta. En las carpetas de meses viejos ("livianas") solo mira los archivos sueltos y entra a las subcarpetas
 *  creadas después de la última revisión (un contrato nuevo subido tarde en la carpeta del mes en que se firmó). */
function recorrer_(carpeta, ruta, ctx, liviano) {
  if (Date.now() - ctx.t0 > 270000) { ctx.cortado = true; return; }
  var cid = carpeta.getId(), lista = [], fit = carpeta.getFiles(), codCarpeta = '';
  for (var i = ruta.length - 1; i >= 0 && !codCarpeta; i--) codCarpeta = codigos_(ruta[i]);
  while (fit.hasNext()) {
    var f = fit.next(), id = f.getId(), cr = f.getDateCreated();
    lista.push({ cr: cr.getTime(), ok: !!ctx.cargados[id] });
    if (cr.getTime() > ctx.desde && ruta.length) ctx.archivos.push({ f: f, id: id, cr: cr, ruta: ruta, carpeta: cid, cod: codCarpeta || codigos_(f.getName()) });
  }
  ctx.carpetas[cid] = lista;
  var sub = carpeta.getFolders(), anio = 0;
  ruta.forEach(function (n) { var y = String(n).match(/\b(20\d\d)\b/); if (y && !codigos_(n)) anio = +y[1]; });
  while (sub.hasNext()) {
    if (Date.now() - ctx.t0 > 270000) { ctx.cortado = true; return; }
    var c = sub.next(), n = c.getName();
    if (!ruta.length && !/^MESA\b/i.test(n)) continue;  // solo las carpetas de cada mesa
    var mes = mesCarpeta_(n), y = String(n).match(/\b(20\d\d)\b/), yy = y && !codigos_(n) ? +y[1] : 0, ya = yy || anio;
    if (yy && yy < ctx.minY) continue;                                         // años de antes del año pasado: no
    var viejo = (yy && yy < ctx.cutY) || (mes && ya && ya * 12 + mes < ctx.cutYM);
    if (liviano || viejo) {
      if (c.getDateCreated().getTime() > ctx.desde) recorrer_(c, ruta.concat([n]), ctx, false);  // carpeta nueva: completa
      else if (mes || yy) recorrer_(c, ruta.concat([n]), ctx, true);                        // mes o año viejo: liviano
    } else recorrer_(c, ruta.concat([n]), ctx, false);
  }
}

/** "24/12/2026 11:30" -> milisegundos (hora de Argentina) */
function fechaHora_(v) {
  if (esFecha_(v)) return v.getTime();
  var m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/);
  return m ? Date.UTC(+m[3], +m[2] - 1, +m[1], (+m[4] || 0) + 3, +m[5] || 0) : null;
}

/** "24/12/2026 11:30" o fecha -> "2026-12-24" */
function fechaTxt_(v) {
  if (esFecha_(v)) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var m = String(v || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : null;
}

/** Borra el contenido de las 5 bases (no toca contratos, usuarios ni historial) para pegar las nuevas en A1. */
function vaciarBases() {
  var ui = SpreadsheetApp.getUi(), ss = SpreadsheetApp.getActiveSpreadsheet();
  var l = [HOJAS.NEG, HOJAS.PAD, HOJAS.BUL, HOJAS.VEN, HOJAS.SC];
  var r = ui.alert('Vaciar las bases', 'Se borra el contenido de ' + l.join(', ') + ' para pegar las bases nuevas.\n' +
    'No se tocan CONTRATOS, USUARIOS, HISTORIAL ni la app (sigue mostrando los datos anteriores hasta que actualices).\n\n¿Seguimos?', ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;
  l.forEach(function (n) { var sh = ss.getSheetByName(n) || ss.insertSheet(n); sh.clearContents(); });
  ui.alert('Listo', 'Ahora pegá cada base en la celda A1 de su pestaña y después usá "Actualizar datos de la app".', ui.ButtonSet.OK);
}

function probar() {
  var A = leerApp_(), P = listarPerfiles_(leerTabla_(HOJAS.USR), A);
  var l = ['PDV: ' + A.pdv.length + ' · meses: ' + A.meta.meses.join(', ')];
  P.prom.forEach(function (p) { l.push('Promotor ' + p.nombre + ' (VDR ' + p.id + '): ' + p.n + ' PDV'); });
  P.sup.forEach(function (s) { l.push('Supervisor ' + s.nombre + ' (' + s.id + '): ' + s.n + ' PDV'); });
  P.jefe.forEach(function (j) { l.push('Jefe ' + j.nombre + ': ' + j.n + ' PDV'); });
  (P.ana || []).forEach(function (j) { l.push('Analista ' + j.nombre + ': ' + j.n + ' PDV'); });
  Logger.log(l.join('\n'));
  try { SpreadsheetApp.getUi().alert(l.join('\n')); } catch (e) {}
}

/* ================= entrada web ================= */

function doGet(e) { return responder_((e && e.parameter) || {}); }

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
    else if (q.a === 'clave') out = cambiarClave_(q.token, q.nueva);
    else out = { ok: false, error: 'Acción desconocida' };
  } catch (err) {
    out = { ok: false, error: 'Error en la planilla: ' + (err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function perfiles_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('perfiles');
  if (hit) return JSON.parse(hit);
  var out = listarPerfiles_(leerTabla_(HOJAS.USR), leerApp_());
  try { cache.put('perfiles', JSON.stringify(out), 300); } catch (e) {}
  return out;
}

function login_(rol, id, clave) {
  rol = String(rol || ''); id = String(id || '');
  var cache = CacheService.getScriptCache();
  var key = 'f_' + rol + '_' + id.replace(/[^\w]/g, '').slice(0, 60);
  var fallos = Number(cache.get(key) || 0);
  if (fallos >= MAX_FALLOS) return { ok: false, error: 'Demasiados intentos. Probá de nuevo en 15 minutos.' };
  var USR = leerTabla_(HOJAS.USR), u = buscarUsuario_(USR, rol, id);
  var g = u ? claveGuardada_(u) : null;
  var ok = !!u && (g ? hashClave_(clave, g.salt) === g.hash : (!!u.cel && canon_(clave).length >= 10 && canon_(clave) === canon_(u.cel)));
  if (!ok) {
    cache.put(key, String(fallos + 1), 900);
    return { ok: false, error: 'Clave incorrecta. Si es la primera vez que entrás, es tu número de celular con característica, sin 0 ni 15.' };
  }
  cache.remove(key);
  // primera vez (todavía con el celular): tiene que elegir una clave propia antes de ver los datos
  if (!g) return { ok: true, cambiar: true, tmp: firmar_({ r: u.rol, i: u.id, c: 1, e: Date.now() + 30 * 60000 }), nombre: u.nombre };
  return respuestaDatos_(u, leerApp_(), tokenDe_(u, g), USR);
}

function tokenDe_(u, g) { return firmar_({ r: u.rol, i: u.id, v: g.hash.slice(0, 10), e: Date.now() + TOKEN_DIAS * 864e5 }); }

function claveKey_(u) { return 'CLAVE_' + u.rol + '_' + u.id; }

function claveGuardada_(u) {
  var v = PropertiesService.getScriptProperties().getProperty(claveKey_(u));
  if (!v) return null;
  var p = v.split(':');
  return p.length === 2 ? { salt: p[0], hash: p[1] } : null;
}

function hashClave_(clave, salt) {
  var h = String(clave == null ? '' : clave);
  for (var i = 0; i < 500; i++) h = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(h + '|' + clave, salt));
  return h;
}

function cambiarClave_(token, nueva) {
  var t = verificar_(token);
  if (!t) return { ok: false, sesion: false, error: 'Pasó mucho tiempo. Entrá de nuevo con tu celular.' };
  var USR = leerTabla_(HOJAS.USR), u = buscarUsuario_(USR, t.r, t.i);
  if (!u) return { ok: false, sesion: false, error: 'Tu usuario no está activo. Consultá con el analista.' };
  var g = claveGuardada_(u);
  if (!(t.c === 1 && !g) && !(g && t.v === g.hash.slice(0, 10))) return { ok: false, sesion: false, error: 'Tu sesión cambió. Entrá de nuevo.' };
  nueva = String(nueva == null ? '' : nueva);
  var err = validarClave_(nueva, u);
  if (err) return { ok: false, error: err };
  var salt = Utilities.getUuid().replace(/-/g, '');
  var g2 = { salt: salt, hash: hashClave_(nueva, salt) };
  PropertiesService.getScriptProperties().setProperty(claveKey_(u), g2.salt + ':' + g2.hash);
  return respuestaDatos_(u, leerApp_(), tokenDe_(u, g2), USR);
}

function validarClave_(c, u) {
  if (c.length < 6) return 'La clave tiene que tener al menos 6 caracteres.';
  if (c.length > 40) return 'La clave es demasiado larga (máximo 40 caracteres).';
  if (/^(.)\1+$/.test(c)) return 'Elegí una clave que no sea el mismo carácter repetido.';
  if (/^(012345|123456|234567|345678|456789|987654|876543|765432|654321|543210|abcdef|qwerty|contrase|password|clave)/i.test(c)) return 'Elegí una clave menos fácil de adivinar.';
  var d = canon_(c);
  if (u.cel && d.length >= 6 && canon_(u.cel).indexOf(d) >= 0) return 'La clave no puede ser tu número de celular ni una parte de él.';
  return '';
}

function resetearClave() {
  var ui = SpreadsheetApp.getUi(), l = usuarios_(leerTabla_(HOJAS.USR));
  var txt = l.map(function (u, i) {
    return (i + 1) + '. ' + u.nombre + etiquetaRol_(u) +
      (claveGuardada_(u) ? ' · tiene clave propia' : ' · todavía entra con el celular');
  }).join('\n');
  var r = ui.prompt('Resetear la clave de alguien', 'Escribí el número de la persona. Va a volver a entrar con su celular y tendrá que elegir una clave nueva.\n\n' + txt, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var u = l[parseInt(r.getResponseText(), 10) - 1];
  if (!u) { ui.alert('No encontré ese número.'); return; }
  PropertiesService.getScriptProperties().deleteProperty(claveKey_(u));
  ui.alert('Listo', 'Se borró la clave de ' + u.nombre + '. La próxima vez entra con su celular y elige una nueva.', ui.ButtonSet.OK);
}

function etiquetaRol_(u) { return u.rol === 'prom' ? ' (VDR ' + u.id + ')' : u.rol === 'sup' ? ' (supervisor ' + u.id + ')' : u.rol === 'ana' ? ' (analista)' : ' (jefe)'; }

/** Pone la clave de una persona desde la planilla (sirve para quien no entra con celular, como el analista). */
function ponerClave() {
  var ui = SpreadsheetApp.getUi(), l = usuarios_(leerTabla_(HOJAS.USR));
  var txt = l.map(function (u, i) { return (i + 1) + '. ' + u.nombre + etiquetaRol_(u); }).join('\n');
  var r = ui.prompt('Poner una clave', 'Escribí el número de la persona:\n\n' + txt, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var u = l[parseInt(r.getResponseText(), 10) - 1];
  if (!u) { ui.alert('No encontré ese número.'); return; }
  var r2 = ui.prompt('Clave de ' + u.nombre, 'Escribí la clave (mínimo 6 caracteres). Se guarda cifrada: nadie la puede ver después.', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  var nueva = String(r2.getResponseText() || ''), err = validarClave_(nueva, u);
  if (err) { ui.alert(err); return; }
  var salt = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty(claveKey_(u), salt + ':' + hashClave_(nueva, salt));
  ui.alert('Listo', u.nombre + ' ya puede entrar a la app con esa clave.', ui.ButtonSet.OK);
}

function datos_(token) {
  var t = verificar_(token);
  if (!t) return { ok: false, sesion: false, error: 'La sesión venció. Entrá de nuevo con tu celular.' };
  var USR = leerTabla_(HOJAS.USR), u = buscarUsuario_(USR, t.r, t.i);
  if (!u) return { ok: false, sesion: false, error: 'Tu usuario no está activo. Consultá con el analista.' };
  var g = claveGuardada_(u);  // las sesiones viejas (sin clave propia) o de una clave anterior ya no sirven
  if (!g || t.c || t.v !== g.hash.slice(0, 10)) return { ok: false, sesion: false, error: 'Ahora cada uno tiene su clave. Entrá de nuevo: la primera vez es tu celular y después elegís tu clave.' };
  return respuestaDatos_(u, leerApp_(), token, USR);
}

/* ================= planilla ================= */

function hoja_(nombre) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre); }

function fmtFecha_() {
  var tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return function (d, f) { return Utilities.formatDate(d, tz, f); };
}

/** Lee una pestaña como lista de objetos {columna normalizada: valor}. */
function leerTabla_(nombre, opcional) {
  var sh = hoja_(nombre);
  if (!sh) { if (opcional) return []; throw new Error('falta la pestaña ' + nombre); }
  return aObjetos_(sh.getDataRange().getValues());
}

function procesar_() {
  var T = {
    NEG: leerTabla_(HOJAS.NEG), BUL: leerTabla_(HOJAS.BUL, true), PAD: leerTabla_(HOJAS.PAD, true),
    VEN: leerTabla_(HOJAS.VEN, true), SC: leerTabla_(HOJAS.SC, true), CON: leerTabla_(HOJAS.CON, true), PEN: leerTabla_(HOJAS.PEN, true),
    POLO: leerTabla_(HOJAS.POLO, true), MESAS: leerTabla_(HOJAS.MESAS, true), REA: leerTabla_(HOJAS.REA, true),
    USR: leerTabla_(HOJAS.USR), CFG: leerTabla_(HOJAS.CFG, true), HIS: leerTabla_(HOJAS.HIS, true),
    VEND: leerTabla_(HOJAS.VEND, true), CAN: leerTabla_(HOJAS.CAN, true)
  };
  var fd = fmtFecha_();
  var D = construir_(T, fd, Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'));  // hoy según la hora del script (Argentina)
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(HOJAS.APP) || ss.insertSheet(HOJAS.APP);
  sh.clearContents();
  var rows = [['Cod cliente', 'VDR', 'Mesa', 'Datos (lo arma el script, no editar)']].concat(D.pdv.map(function (p) {
    return [p.c, p.vdr == null ? '' : p.vdr, p.mesa || '', JSON.stringify(p)];
  }));
  sh.getRange(1, 1, rows.length, 4).setValues(rows);
  if (D.hist) {  // historial de negociaciones (una fila por cliente y período)
    var hs = ss.getSheetByName(HOJAS.HIS) || ss.insertSheet(HOJAS.HIS);
    hs.clearContents();
    var hv = [HIS_COLS].concat(D.hist.map(function (h) {
      return [h.c, h.r || '', h.n || '', h.vdr == null ? '' : h.vdr, h.mesa || '', aFecha_(h.ini), aFecha_(h.fin), h.dsc || '', h.bvar || '', aFecha_(h.pri), aFecha_(h.ult)];
    }));
    hs.getRange(1, 1, hv.length, HIS_COLS.length).setValues(hv);
    hs.getRange(2, 6, Math.max(hv.length - 1, 1), 2).setNumberFormat('dd/mm/yyyy');
    hs.getRange(2, 10, Math.max(hv.length - 1, 1), 2).setNumberFormat('dd/mm/yyyy');
    hs.setFrozenRows(1);
  }
  PropertiesService.getScriptProperties().setProperty('META', JSON.stringify(D.meta));
  CacheService.getScriptCache().remove('perfiles');
  return { pdv: D.pdv.length, meses: etiquetaMeses_(D.meta.meses), avisos: D.avisos };
}

// a las 12 del mediodía: así la fecha no se corre un día aunque el script y la planilla tengan distinta zona horaria
function aFecha_(s) { if (!s) return ''; var p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2], 12); }

function leerApp_() {
  var sh = hoja_(HOJAS.APP), meta = PropertiesService.getScriptProperties().getProperty('META');
  if (!sh || sh.getLastRow() < 2 || !meta) { procesar_(); sh = hoja_(HOJAS.APP); meta = PropertiesService.getScriptProperties().getProperty('META'); }
  var v = sh.getRange(2, 4, sh.getLastRow() - 1, 1).getValues();
  return { meta: JSON.parse(meta), pdv: v.filter(function (r) { return r[0]; }).map(function (r) { return JSON.parse(r[0]); }) };
}

/* ================= lógica pura (sin servicios de Google) ================= */

var MESES_ = { ENE: 1, FEB: 2, MAR: 3, ABR: 4, MAY: 5, JUN: 6, JUL: 7, AGO: 8, SEP: 9, OCT: 10, NOV: 11, DIC: 12 };
var MES_TXT_ = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
var MESAS_DEF_ = { 'AG': 'AG', 'GONZALEZ': 'Carlos Paz', 'BONO': 'Río 3', 'TEMPORADA': 'Temporada', 'BADESSO': 'Sup. Badesso (sin mesa)' };
// supervisor de cada vendedor según su superior en Chess (si no está en la pestaña VENDEDORES)
var SUP_CODIGO_ = { 100: 'GONZALEZ', 200: 'BONO', 300: 'AG', 500: 'BADESSO' };

/** Canal según el subcanal del padrón, si no está en la pestaña CANALES. */
function canalRegla_(sub) {
  var u = String(sub || '').toUpperCase();
  if (!u) return null;
  if (/CADENITA/.test(u)) return 'Cadenitas';
  if (/^AUTOSERV|^ALMACEN AUTOSERV/.test(u)) return 'AS';
  if (/^KIOSCO|^ALMACEN|^OTROS K\+T/.test(u)) return 'K+T';
  return 'REF';
}

/** "GRUPO A 25% · GRUPO B 20%" <-> [['GRUPO A',25],['GRUPO B',20]] */
function listaATexto_(l) { return (l || []).map(function (x) { return x[0] + ' ' + String(x[1]).replace('.', ',') + '%'; }).join(' · '); }
function textoALista_(s) {
  s = txt_(s);
  if (!s) return [];
  return s.split(/\s*[·|]\s*/).map(function (x) {
    var m = x.match(/^(.*?)\s+(-?\d+(?:[.,]\d+)?)\s*%$/);
    return m ? [m[1].trim(), Number(m[2].replace(',', '.'))] : null;
  }).filter(Boolean);
}
function sumarDias_(iso, n) { var d = aFechaPura_(iso); d.setDate(d.getDate() + n); return isoDe_(d); }
function aFechaPura_(iso) { var p = String(iso).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
function isoDe_(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }

var TAGS_ = [
  ['Exclusividad', /EXCLUSIV/],
  ['Equipos de frío', /EQUIPO|FR[IÍ]O|HELADERA/],
  ['Espacio / góndola', /PUNTERA|G[OÓ]NDOLA|SHARE|ESPACIO|EXHIBICI|EJECUCI/],
  ['Imagen', /IMAGEN|CARTEL|INDUMENTARIA|CARTA\b|CARTA |MARQUESINA|TOLDO|SOMBRILL|IDENTIFICACI|PIZARR|PINTURA|PLOTEO|MEN[UÚ]|LOGO|AFICHE|VINILO|LUMINOSO/],
  ['Redes / eventos', /REDES|EVENTO|SPONSOR|MUNDIAL|ANIVERSARIO|ACCI[OÓ]N/]
];

function norm_(s) {
  return String(s == null ? '' : s)
    .replace(/¢/g, 'o').replace(/¡/g, 'i').replace(/£/g, 'u').replace(/¤/g, 'n').replace(/‚/g, 'e') // acentos rotos de Chess
    .toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9%]+/g, ' ').trim();
}

function esFila_(r) { return r.some(function (c) { return c !== '' && c !== null; }); }

/** Convierte valores de una hoja en objetos. Soporta la fila extra de tipos de Chess (FECHA, ENTERO...). */
function aObjetos_(v) {
  if (!v || v.length < 2) return [];
  var h1 = v[0], ini = 1, h = h1.slice();
  var tipos = (v[1] || []).filter(function (x) { return /^(FECHA|ENTERO|CAR[AÁ]CTER|DECIMAL|NUM[EÉ]RICO)$/i.test(String(x).trim()); }).length;
  if (tipos >= 2) { h = h1.map(function (x, i) { return x !== '' && x !== null ? x : v[1][i]; }); ini = 2; }
  var keys = [], seen = {};
  h.forEach(function (x) { var k = norm_(x); keys.push(k && !seen[k] ? k : ''); if (k) seen[k] = 1; });
  return v.slice(ini).filter(esFila_).map(function (r) { var o = {}; keys.forEach(function (k, i) { if (k) o[k] = r[i]; }); return o; });
}

/** Valor de una columna por varios nombres posibles (también "Suma de ..."). */
function col_(o, nombres) {
  for (var i = 0; i < nombres.length; i++) {
    var k = norm_(nombres[i]);
    var cands = [k, 'suma de ' + k, 'sum of ' + k, 'total ' + k];
    for (var j = 0; j < cands.length; j++) {
      if (Object.prototype.hasOwnProperty.call(o, cands[j])) {
        var v = o[cands[j]];
        if (v !== '' && v !== null && v !== undefined) return v;
      }
    }
  }
  return null;
}

var CP1252_ = { '€': 0x80, '‚': 0x82, 'ƒ': 0x83, '„': 0x84, '…': 0x85, '†': 0x86, '‡': 0x87, 'ˆ': 0x88, '‰': 0x89, 'Š': 0x8a,
  '‹': 0x8b, 'Œ': 0x8c, 'Ž': 0x8e, '‘': 0x91, '’': 0x92, '“': 0x93, '”': 0x94, '•': 0x95, '–': 0x96, '—': 0x97, '˜': 0x98,
  '™': 0x99, 'š': 0x9a, '›': 0x9b, 'œ': 0x9c, 'ž': 0x9e, 'Ÿ': 0x9f };
var ROTOS_ = [[/CAF\?\?/g, 'CAFÉ'], [/PIZZER\?\?A/g, 'PIZZERÍA'], [/ESTACI\?\?N/g, 'ESTACIÓN'], [/VER\?NICA/g, 'VERÓNICA'],
  [/MAR\?A\b/g, 'MARÍA'], [/CI\?N\b/g, 'CIÓN'], [/GASTRONOM\?A/g, 'GASTRONOMÍA']];

/** Arregla acentos rotos que vienen de Chess (MUÃ‘OZ -> MUÑOZ, CAF?? -> CAFÉ). */
function arreglar_(s) {
  if (/[ÃÂ]/.test(s)) {
    try {
      var b = '';
      for (var i = 0; i < s.length; i++) {
        var ch = s.charAt(i), code = s.charCodeAt(i);
        if (CP1252_[ch] != null) b += String.fromCharCode(CP1252_[ch]);
        else if (code < 256) b += ch;
        else throw new Error('x');
      }
      s = decodeURIComponent(escape(b));
    } catch (e) {}
  }
  for (var j = 0; j < ROTOS_.length; j++) s = s.replace(ROTOS_[j][0], ROTOS_[j][1]);
  return s;
}

function txt_(v) {
  if (v === null || v === undefined) return null;
  var s = arreglar_(String(v).trim());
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

function esFecha_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v); }

function fecha_(v, fd) {
  if (v === null || v === undefined || v === '') return null;
  if (esFecha_(v)) return fd(v, 'yyyy-MM-dd');
  var s = String(v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return m[1] + '-' + m[2] + '-' + m[3];
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/))) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return null;
}

/** Período de Chess ("(001) ENE 2026", "(0012) 01 DIC 2026 - 17 DIC 2026") o fecha -> {mes:'2026-12', hasta:'17/12'|null} */
function periodo_(v, fd) {
  if (esFecha_(v)) return { mes: fd(v, 'yyyy-MM'), hasta: null };
  var s = String(v || '').toUpperCase(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})/))) return { mes: m[1] + '-' + m[2], hasta: null };
  if ((m = s.match(/^(\d{1,2})\/(\d{4})$/))) return { mes: m[2] + '-' + ('0' + m[1]).slice(-2), hasta: null };
  var all = s.match(/(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)\s+(\d{4})/g);
  if (!all) return null;
  m = all[0].match(/(\w{3})\s+(\d{4})/);
  var mes = m[2] + '-' + ('0' + MESES_[m[1]]).slice(-2), hasta = null;
  var r = s.match(/-\s*(\d{1,2})\s+(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)\s+(\d{4})/);
  if (r) hasta = ('0' + r[1]).slice(-2) + '/' + ('0' + MESES_[r[2]]).slice(-2);
  return { mes: mes, hasta: hasta };
}

function etiquetaMeses_(M) {
  if (!M.length) return 'sin venta';
  var a = M[0], b = M[M.length - 1];
  return MES_TXT_[+a.slice(5) - 1] + ' ' + a.slice(0, 4) + ' a ' + MES_TXT_[+b.slice(5) - 1] + ' ' + b.slice(0, 4);
}

/** Mes (yyyy-MM) de una fecha de la planilla: fecha real o texto d/m/aaaa. */
function mesDeFecha_(v, fd) {
  if (esFecha_(v)) return fd(v, 'yyyy-MM');
  var s = String(v == null ? '' : v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})/))) return m[1] + '-' + m[2];
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/))) return (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + ('0' + m[2]).slice(-2);
  return null;
}

/** Categoría por el texto del rubro (Calibre de la base de sin cargo): igual que la app. */
function categoriaTxt_(t) {
  var u = String(t == null ? '' : t).toUpperCase();
  if (/AGUA|\bECO\b/.test(u) && !/SABORIZ|H2O/.test(u)) return 'bag';
  if (/GASEOSA|PEPSI|7 ?UP|MIRINDA|GATORADE|ISOTON|SABORIZ|H2O/.test(u)) return 'bun';
  if (/CERVEZA|STELLA|CORONA|ANDES|QUILMES|BRAHMA|PATAGONIA|BUDWEISER|MICHELOB/.test(u)) return 'bc';
  return 'bot';
}

function categoria_(un) {
  var s = String(un == null ? '' : un).toUpperCase().trim(), n = parseInt(s, 10);
  if (/CERVEZA/.test(s) || n === 1) return 'bc';
  if (/\bUNG\b/.test(s) || n === 3) return 'bun';
  if (/AGUA/.test(s) || n === 4) return 'bag';
  return 'bot';
}

function pctLista_(rows, campoDesc, campoPct) {
  var out = [];
  rows.forEach(function (o) {
    var p = num_(col_(o, campoPct)), d = txt_(col_(o, campoDesc));
    if (p && p > 0 && d) out.push([d, Math.round(p * 100) / 100]);
  });
  return out;
}

function pctsTexto_(v) {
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
  if (p.indexOf('analista') === 0) return 'ana';
  return null;
}

function usuarios_(USR) {
  return USR.map(function (o) {
    var rol = rolDe_(col_(o, ['Perfil'])), vdr = num_(col_(o, ['VDR'])), mesa = txt_(col_(o, ['Mesa']));
    var nombre = txt_(col_(o, ['Nombre'])) || '', activo = norm_(col_(o, ['Activo']) || 'SI') !== 'no';
    var id = rol === 'prom' ? (vdr == null ? '' : String(vdr)) : rol === 'sup' ? (mesa || '') : nombre;
    return { rol: rol, id: id, nombre: nombre, vdr: vdr, mesa: mesa, cel: col_(o, ['Celular (contraseña)', 'Celular']), activo: activo };
  }).filter(function (u) { return u.rol && u.id && u.activo; });
}

function buscarUsuario_(USR, rol, id) {
  var l = usuarios_(USR);
  for (var i = 0; i < l.length; i++) if (l[i].rol === rol && l[i].id === String(id)) return l[i];
  return null;
}

function agrupar_(rows, campo) {
  var g = {};
  rows.forEach(function (o) { var c = num_(col_(o, campo)); if (c != null) (g[c] = g[c] || []).push(o); });
  return g;
}

function masFrecuente_(cnt) {
  var best = null, n = -1;
  for (var k in cnt) if (cnt[k] > n) { best = k; n = cnt[k]; }
  return best;
}

/**
 * Arma los datos de la app a partir de las bases.
 * T: tablas como objetos · fd: formateador de fechas · hoy: 'yyyy-MM-dd'
 */
function construir_(T, fd, hoy) {
  var avisos = [];
  // ---- mesas por supervisor ----
  var MESA = {};
  for (var k in MESAS_DEF_) MESA[k] = MESAS_DEF_[k];
  T.MESAS.forEach(function (o) {
    var s = txt_(col_(o, ['Supervisor'])), m = txt_(col_(o, ['Mesa']));
    if (s && m) MESA[String(s).toUpperCase()] = m;
  });
  var SUP_DE_MESA = {};
  for (var s in MESA) if (!SUP_DE_MESA[MESA[s]]) SUP_DE_MESA[MESA[s]] = s;

  // ---- negociaciones (Chess) ----
  var NEG = agrupar_(T.NEG.filter(function (o) { return norm_(col_(o, ['ANULADO', 'Anulado']) || 'NO') !== 'si'; }), ['Cliente']);
  // ---- bultos ----
  var BUL = agrupar_(T.BUL, ['Cliente']);
  // ---- padrón ----
  var PAD = {}, rutaCnt = {};
  T.PAD.forEach(function (o) {
    var c = num_(col_(o, ['Cliente'])); if (c != null && !PAD[c]) PAD[c] = o;
    var ru = num_(col_(o, ['Fuerza de venta 1 Ruta de venta'])), pc = num_(col_(o, ['Fuerza de venta 1 Personal comercial']));
    if (ru != null && pc != null) { rutaCnt[ru] = rutaCnt[ru] || {}; rutaCnt[ru][pc] = (rutaCnt[ru][pc] || 0) + 1; }
  });
  var RUTA = {};  // ruta de venta -> vendedor (el que más clientes tiene en esa ruta según el padrón)
  for (var ru in rutaCnt) RUTA[ru] = Number(masFrecuente_(rutaCnt[ru]));
  var VEND = {};  // vendedor -> supervisor (pestaña VENDEDORES)
  (T.VEND || []).forEach(function (o) {
    var v = num_(col_(o, ['VDR', 'Código', 'Codigo'])), sp = txt_(col_(o, ['Supervisor']));
    if (v == null) return;
    if (!sp) { var sc = num_(col_(o, ['Superior'])); sp = sc != null ? SUP_CODIGO_[sc] : null; }
    if (sp) VEND[v] = String(sp).toUpperCase();
  });
  var CANM = {};  // subcanal -> canal (pestaña CANALES)
  (T.CAN || []).forEach(function (o) { var sb = norm_(txt_(col_(o, ['Subcanal']))), cn = txt_(col_(o, ['Canal'])); if (sb && cn) CANM[sb] = cn; });
  var hayPad = T.PAD.length > 0, sinPad = 0, anuSinVdr = 0;
  // ---- polo ----
  var POLO = {};
  T.POLO.forEach(function (o) {
    var c = num_(col_(o, ['Cliente', 'Cod cliente']));
    if (c != null) POLO[c] = norm_(col_(o, ['Programa POLO GASTRONÓMICO', 'Polo gastronómico', 'Polo']) || '') === 'si';
  });

  // ---- venta (tabla dinámica o venta cruda) ----
  var meses = {}, parcial = null, vrows = [], lastCli = null, lastPer = null;
  T.VEN.forEach(function (o) {
    var cRaw = col_(o, ['Cod. Cliente', 'Cod cliente', 'Cliente']), pRaw = col_(o, ['Periodos', 'Período', 'Mes']);
    if (/total/i.test(String(cRaw || '')) || /total/i.test(String(pRaw || ''))) return;
    var c = cRaw == null ? lastCli : num_(cRaw);
    var per = pRaw == null ? lastPer : periodo_(pRaw, fd);
    lastCli = c; lastPer = per;
    if (c == null || !per) return;
    meses[per.mes] = 1;
    if (per.hasta) parcial = { mes: per.mes, hasta: per.hasta };
    vrows.push({ c: c, mes: per.mes, o: o });
  });
  var M = Object.keys(meses).sort().slice(-MAX_MESES), Mi = {};
  M.forEach(function (x, i) { Mi[x] = i; });
  if (parcial && parcial.mes !== M[M.length - 1]) parcial = null;
  var V = {};
  vrows.forEach(function (x) {
    if (!(x.mes in Mi)) return;
    var v = V[x.c] || (V[x.c] = { bu: 0, bc: 0, bun: 0, bag: 0, bot: 0, ib: 0, idc: 0, inet: 0, m: M.map(function () { return null; }) });
    var o = x.o, b = num_(col_(o, ['Cantidades Totales', 'Bultos'])) || 0;
    v.bu += b; v[categoria_(col_(o, ['Unidad de Negocio']))] += b;
    v.ib += num_(col_(o, ['IMP BRUTOS', 'Importe bruto'])) || 0;
    v.idc += num_(col_(o, ['DESC CONCEDIDOS', 'Descuento'])) || 0;
    v.inet += num_(col_(o, ['Importes Netos', 'Importe neto'])) || 0;
    var i = Mi[x.mes];
    v.m[i] = (v.m[i] || 0) + b;
  });
  if (!M.length) avisos.push('La pestaña VENTA está vacía o no tiene la columna Periodos.');

  // ---- sin cargo entregado: venta con 100% de bonificación (pestaña SIN CARGO, opcional) ----
  var SC = {}, SCC = {}, hayScTab = (T.SC || []).length > 0, lc = null, lp = null, scDet = 0, scFuera = {};
  (T.SC || []).forEach(function (o) {
    // base de sin cargo por comprobante (Fecha, Cod. Cliente, Calibre, Cantidad Sin Cargo): una fila por artículo entregado
    if (Object.prototype.hasOwnProperty.call(o, 'cantidad sin cargo')) {
      var cd = num_(col_(o, ['Cod. Cliente', 'Cod cliente', 'Cliente'])), bd = num_(col_(o, ['Cantidad Sin Cargo']));
      var md = mesDeFecha_(col_(o, ['Fecha']), fd);
      if (cd == null || !bd || !md) return;
      if (!(md in Mi)) { scFuera[md] = 1; return; }
      scDet++;
      var ad = SC[cd] || (SC[cd] = M.map(function () { return null; }));
      ad[Mi[md]] = (ad[Mi[md]] || 0) + bd;
      var kd = categoriaTxt_(col_(o, ['Calibre', 'Categoría', 'Categoria']) || col_(o, ['Marca']) || col_(o, ['Descripción', 'Descripcion']));
      var ccd = SCC[cd] || (SCC[cd] = {}), acd = ccd[kd] || (ccd[kd] = M.map(function () { return null; }));
      acd[Mi[md]] = (acd[Mi[md]] || 0) + bd;
      return;
    }
    var cRaw = col_(o, ['Cod. Cliente', 'Cod cliente', 'Cliente']), pRaw = col_(o, ['Periodos', 'Período', 'Mes']);
    if (/total/i.test(String(cRaw || '')) || /total/i.test(String(pRaw || ''))) return;
    var c = cRaw == null ? lc : num_(cRaw), per = pRaw == null ? lp : periodo_(pRaw, fd);
    lc = c; lp = per;
    if (c == null || !per || !(per.mes in Mi)) return;
    var b = num_(col_(o, ['Cantidades Totales', 'Bultos'])) || 0;
    if (!b) return;
    var a = SC[c] || (SC[c] = M.map(function () { return null; }));
    a[Mi[per.mes]] = (a[Mi[per.mes]] || 0) + b;
    var un = col_(o, ['Unidad de Negocio']);
    if (un != null && un !== '') {  // si la tabla trae la unidad de negocio, también por categoría
      var cc = SCC[c] || (SCC[c] = {}), k = categoria_(un);
      var ac = cc[k] || (cc[k] = M.map(function () { return null; }));
      ac[Mi[per.mes]] = (ac[Mi[per.mes]] || 0) + b;
    }
  });

  if (Object.keys(scFuera).length) avisos.push('SIN CARGO: hay entregas de meses que no están en VENTA (' + Object.keys(scFuera).sort().join(', ') + '); no se cuentan.');
  if (hayScTab && !Object.keys(SC).length) avisos.push('SIN CARGO tiene datos pero no se pudo leer ninguna entrega: revisá que tenga las columnas Fecha, Cod. Cliente y Cantidad Sin Cargo (o la tabla dinámica de antes).');

  // ---- contratos y pendientes ----
  var C = {};
  T.CON.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente']));
    if (c == null) return;
    (C[c] = C[c] || []).push({
      principal: norm_(col_(o, ['Principal']) || '') === 'si',
      car: txt_(col_(o, ['Carpeta'])), tipo: txt_(col_(o, ['Tipo de documento'])),
      mot: txt_(col_(o, ['Lo que se le pide al PDV'])), cp: txt_(col_(o, ['Compromiso del cliente'])),
      vif: txt_(col_(o, ['Lo que da Vifood'])), ung: txt_(col_(o, ['Compromiso UNG'])),
      fa: fecha_(col_(o, ['Fecha acuerdo']), fd), fap: txt_(col_(o, ['Precisión fecha'])),
      vc: fecha_(col_(o, ['Vence según contrato']), fd), vcp: txt_(col_(o, ['Precisión vencimiento'])),
      dur: txt_(col_(o, ['Duración'])), ftxt: txt_(col_(o, ['Fecha (texto del contrato)'])),
      vtxt: txt_(col_(o, ['Vigencia (texto del contrato)'])), url: txt_(col_(o, ['Link'])),
      nota: txt_(col_(o, ['Nota']))
    });
  });
  var P = {};
  T.PEN.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente']));
    if (c == null) return;
    (P[c] = P[c] || []).push({ est: txt_(col_(o, ['Estado'])), com: txt_(col_(o, ['Comentario'])),
      mes: txt_(col_(o, ['Mes / año'])), url: txt_(col_(o, ['Link'])) });
  });

  // ---- historial: cada negociación (cliente + período) que pasó por Chess ----
  var cfg0 = {};
  T.CFG.forEach(function (o) { var k = norm_(col_(o, ['Clave'])); if (k) cfg0[k] = col_(o, ['Valor']); });
  var mesesHist = num_(cfg0['meses de historial']); if (mesesHist == null) mesesHist = 12;
  var H = {}, hkey = function (h) { return h.c + '|' + h.ini + '|' + h.fin; };
  (T.HIS || []).forEach(function (o) {
    var h = { c: num_(col_(o, ['Cod cliente'])), r: txt_(col_(o, ['Razón social'])), n: txt_(col_(o, ['Fantasía'])),
      vdr: num_(col_(o, ['VDR'])), mesa: txt_(col_(o, ['Mesa'])), ini: fecha_(col_(o, ['Fecha inicio']), fd), fin: fecha_(col_(o, ['Fecha fin']), fd),
      dsc: textoALista_(col_(o, ['Descuentos'])), bvar: textoALista_(col_(o, ['Bultos variables'])),
      pri: fecha_(col_(o, ['Primera vez visto']), fd), ult: fecha_(col_(o, ['Última vez visto']), fd) };
    if (h.c != null && h.fin) H[hkey(h)] = h;
  });
  // último promotor conocido de cada cliente según el historial (para seguir mostrando a los anulados con su promotor)
  var HV = {};
  for (var hkv in H) { var hv = H[hkv]; if (hv.vdr == null || hv.vdr === 998) continue;
    if (!HV[hv.c] || String(hv.ult || '') >= String(HV[hv.c].ult || '')) HV[hv.c] = { vdr: hv.vdr, ult: hv.ult }; }
  var hAntes = {}; for (var hk in H) hAntes[H[hk].c] = 1;
  var nHAntes = Object.keys(hAntes).length, nNeg = Object.keys(NEG).length;
  // si la base nueva vino incompleta (menos de la mitad de los clientes), no se toca el historial
  var histOk = !nHAntes || nNeg >= nHAntes * 0.5;
  if (!histOk) avisos.push('NEGOCIACIONES tiene ' + nNeg + ' clientes y el historial ' + nHAntes + ': parece incompleta, el historial no se actualizó.');
  if (histOk) Object.keys(NEG).forEach(function (c) {
    var neg = NEG[c], ini = null, fin = null;
    neg.forEach(function (o) {
      var a = fecha_(col_(o, ['Fecha inicio']), fd), b = fecha_(col_(o, ['Fecha fin']), fd);
      if (a && (!ini || a < ini)) ini = a;
      if (b && (!fin || b > fin)) fin = b;
    });
    if (!fin) return;
    var n0 = neg[0], pad = PAD[c] || {}, k = c + '|' + ini + '|' + fin, h = H[k] || (H[k] = { c: Number(c), ini: ini, fin: fin, pri: hoy });
    h.r = txt_(col_(n0, ['Descripcion Cliente'])) || h.r;
    h.n = (Object.prototype.hasOwnProperty.call(n0, 'nombre contacto') ? null : sinAnul_(txt_(col_(n0, ['Contacto', 'FANTASIA'])))) || txt_(col_(pad, ['Nombre de fantasia'])) || sinAnul_(h.n);
    h.dsc = pctLista_(neg, ['Descripción'], ['Bonif. parc. cond. (%)']);
    h.bvar = pctLista_(neg, ['Descripción'], ['Bultos variables (%)']);
    h.ult = hoy;
    h.nuevo = 1;  // vdr y mesa se completan abajo con lo que se calcula para la app
  });
  var histDesde = null;
  for (var hk0 in H) if (H[hk0].pri && (!histDesde || H[hk0].pri < histDesde)) histDesde = H[hk0].pri;
  var HC = {}, HU = {}, limite = sumarDias_(hoy, -Math.round(mesesHist * 30.4));
  Object.keys(H).map(function (k) { return H[k]; }).sort(function (a, b) { return a.c - b.c || (a.ini < b.ini ? 1 : -1); })
    .forEach(function (h) { (HC[h.c] = HC[h.c] || []).push(h); });
  for (var hc in HC) {
    if (NEG[hc] || !histOk) continue;
    // la última negociación vista de un cliente que ya no está en la plantilla de Chess
    var u = HC[hc].slice().sort(function (a, b) { return (a.ult < b.ult ? 1 : a.ult > b.ult ? -1 : (a.fin < b.fin ? 1 : -1)); })[0];
    if (u.fin >= limite || u.ult >= limite) HU[hc] = u;
  }

  // ---- universo: clientes con negociación + clientes con contrato o contrato pendiente + vencidos del historial ----
  var ids = {};
  Object.keys(NEG).forEach(function (c) { ids[c] = 1; });
  Object.keys(HU).forEach(function (c) { ids[c] = 1; });
  Object.keys(C).forEach(function (c) { ids[c] = 1; });
  Object.keys(P).forEach(function (c) { ids[c] = 1; });

  // mesa y supervisor más frecuentes por VDR (para clientes sin fila en NEGOCIACIONES)
  var supPorVdr = {};
  T.NEG.forEach(function (o) {
    var v = num_(col_(o, ['VDR'])), s = txt_(col_(o, ['supervisor']));
    if (v != null && s) { supPorVdr[v] = supPorVdr[v] || {}; supPorVdr[v][s] = (supPorVdr[v][s] || 0) + 1; }
  });

  var pdv = Object.keys(ids).map(Number).sort(function (a, b) { return a - b; }).map(function (c) {
    var neg = NEG[c] || [], n0 = neg[0] || {}, pad = PAD[c] || {}, bul = BUL[c], hu = HU[c];
    // plantilla cruda de Chess: trae "Ruta de venta" y "Nombre Contacto"; su "Contacto" es un número, no el nombre de fantasía
    var cruda = Object.prototype.hasOwnProperty.call(n0, 'ruta de venta') || Object.prototype.hasOwnProperty.call(n0, 'nombre contacto');
    var vdr = num_(col_(n0, ['VDR']));
    if (vdr == null) { var ru = num_(col_(n0, ['Ruta de venta'])); if (ru != null && RUTA[ru] != null) vdr = RUTA[ru]; }
    if (vdr == null) vdr = num_(col_(pad, ['Fuerza de venta 1 Personal comercial']));
    if (vdr == null && hu) vdr = hu.vdr;
    var sup = txt_(col_(n0, ['supervisor']));
    if (!sup && vdr != null && VEND[vdr]) sup = VEND[vdr];
    if (!sup && vdr != null && supPorVdr[vdr]) sup = masFrecuente_(supPorVdr[vdr]);
    // anulado: marcado así en el padrón, o con el padrón cargado y el cliente no figura (el padrón de Chess no trae los anulados)
    // se siguen mostrando con su último promotor (ruta de la plantilla de Chess o historial), con la marca anu;
    // si no hay promotor conocido quedan en la mesa "anulado" (los ven solo el jefe y el analista)
    var anu = norm_(col_(pad, ['Anulado']) || '') === 'si' || (hayPad && !PAD[c]);
    if (anu) {
      if (!PAD[c] && neg.length) sinPad++;
      if (vdr == null && HV[c]) vdr = HV[c].vdr;
      sup = vdr != null && vdr !== 998 ? (VEND[vdr] || (supPorVdr[vdr] ? masFrecuente_(supPorVdr[vdr]) : null)) : null;
      if (!sup || /anulad/i.test(sup)) { sup = 'anulado'; vdr = null; if (neg.length) anuSinVdr++; }
    }
    var ini = null, ven = null;
    neg.forEach(function (o) {
      var a = fecha_(col_(o, ['Fecha inicio']), fd), b = fecha_(col_(o, ['Fecha fin']), fd);
      if (a && (!ini || a < ini)) ini = a;
      if (b && (!ven || b > ven)) ven = b;
    });
    var hb = null;  // ya no está en Chess: se muestra la última negociación del historial
    if (!neg.length && hu) { ini = hu.ini; ven = hu.fin; hb = { visto: hu.ult }; }
    var subc = txt_(col_(n0, ['SUBCANAL'])) || txt_(col_(pad, ['Descripcion subcanal']));
    var cts = C[c] || [], mi = 0;
    cts.forEach(function (x, i) { if (x.principal) mi = i; });
    var tagTxt = cts.map(function (x) { return (x.mot || '') + ' ' + (x.tipo || ''); }).join(' ').toUpperCase();
    var v = V[c] || { bu: 0, bc: 0, bun: 0, bag: 0, bot: 0, ib: 0, idc: 0, inet: 0, m: M.map(function () { return null; }) };
    var r = {
      c: c,
      n: (cruda ? null : sinAnul_(txt_(col_(n0, ['Contacto', 'FANTASIA'])))) || txt_(col_(pad, ['Nombre de fantasia'])) || (hu ? sinAnul_(hu.n) : null),
      r: txt_(col_(n0, ['Descripcion Cliente'])) || txt_(col_(pad, ['Razon social'])) || (hu ? hu.r : null),
      loc: txt_(col_(pad, ['Descripcion localidad'])),
      sup: sup, mesa: sup ? (MESA[String(sup).toUpperCase()] || sup) : (hb && hu.mesa ? hu.mesa : null), vdr: vdr,
      can: txt_(col_(n0, ['canal'])) || (subc ? CANM[norm_(subc)] : null) || canalRegla_(subc),
      sub: subc,
      polo: !!POLO[c], ini: ini, ven: ven, hb: hb,
      dsc: hb ? hu.dsc : pctLista_(neg, ['Descripción'], ['Bonif. parc. cond. (%)']),
      bvar: hb ? hu.bvar : pctLista_(neg, ['Descripción'], ['Bultos variables (%)']),
      hist: (HC[c] || []).filter(function (h) { return !(h.ini === ini && h.fin === ven) && !(hb && h === hu); }).slice(0, 6)
        .map(function (h) { return { ini: h.ini, ven: h.fin, dsc: h.dsc, visto: h.ult }; }),
      bf: bul ? bul.reduce(function (t, o) { return t + (num_(col_(o, ['Bultos Fijos'])) || 0); }, 0) : null,
      ret: bul ? pctLista_(bul, ['Descripción'], ['Variables(%)']) : [],
      bsc: bul ? bul.map(function (o) {
        return { g: txt_(col_(o, ['Descripción'])), f: num_(col_(o, ['Bultos Fijos'])) || 0, p: num_(col_(o, ['Variables(%)'])) || 0,
          v: num_(col_(o, ['Bultos Venta'])), bv: num_(col_(o, ['Bultos Variables'])), t: num_(col_(o, ['Total Bultos SC'])) };
      }).filter(function (x) { return x.g && (x.f || x.p || x.t); }) : [],
      sc: SC[c] ? SC[c].map(function (x) { return x == null ? null : Math.round(x * 10) / 10; }) : [],
      scc: SCC[c] ? (function (o) { var r = {}; for (var k in o) r[k] = o[k].map(function (x) { return x == null ? null : Math.round(x * 10) / 10; }); return r; })(SCC[c]) : null,
      nct: cts.length, mi: cts.length ? mi : null,
      cts: cts.map(function (x) { var y = {}; for (var k in x) if (k !== 'principal' && x[k] != null) y[k] = x[k]; return y; }),
      pend: P[c] || [],
      tg: TAGS_.filter(function (t) { return t[1].test(tagTxt); }).map(function (t) { return t[0]; }),
      m: v.m.map(function (x) { return x == null ? null : Math.round(x * 10) / 10; }),
      bu: Math.round(v.bu * 100) / 100, bc: Math.round(v.bc * 10) / 10, bun: Math.round(v.bun * 10) / 10,
      bag: Math.round(v.bag * 10) / 10, bot: Math.round(v.bot * 10) / 10,
      ib: Math.round(v.ib), idc: Math.round(v.idc), inet: Math.round(v.inet),
      pd: v.ib ? Math.round(v.idc / v.ib * 10000) / 10000 : null
    };
    if (anu) r.anu = 1;
    return r;
  });

  if (sinPad) avisos.push(sinPad + ' clientes con negociación no están en el padrón: quedan marcados como anulados y se muestran con su último promotor' + (anuSinVdr ? ' (' + anuSinVdr + ' sin promotor conocido los ven solo el jefe y el analista)' : '') + '. Si alguno es nuevo, pegá el padrón actualizado.');

  // ---- temporada: se asigna al promotor con más PDV en la misma localidad ----
  var proms = {};
  usuarios_(T.USR).forEach(function (u) { if (u.rol === 'prom') proms[u.vdr] = 1; });
  var porLoc = {}, mesaProm = {};
  pdv.forEach(function (p) {
    if (p.mesa === 'Temporada' || p.vdr === 998 || !proms[p.vdr] || !p.loc) return;
    porLoc[p.loc] = porLoc[p.loc] || {}; porLoc[p.loc][p.vdr] = (porLoc[p.loc][p.vdr] || 0) + 1;
    mesaProm[p.vdr] = mesaProm[p.vdr] || {}; mesaProm[p.vdr][p.mesa] = (mesaProm[p.vdr][p.mesa] || 0) + 1;
  });
  pdv.forEach(function (p) {
    if (!(p.mesa === 'Temporada' || p.vdr === 998)) return;
    var cand = p.loc ? porLoc[p.loc] : null;
    if (!cand) { avisos.push('Cliente ' + p.c + ' de temporada sin promotor en ' + (p.loc || 'su localidad') + ': cargalo en REASIGNAR.'); return; }
    var de = 'VDR ' + p.vdr + ' · ' + (p.mesa || 'sin mesa');
    p.vdr = Number(masFrecuente_(cand)); p.mesa = masFrecuente_(mesaProm[p.vdr]); p.sup = SUP_DE_MESA[p.mesa] || p.sup;
    p.asig = 'Cliente de temporada (antes ' + de + '), asignado por localidad';
  });
  // ---- reasignaciones a mano ----
  var byC = {};
  pdv.forEach(function (p) { byC[p.c] = p; });
  T.REA.forEach(function (o) {
    var c = num_(col_(o, ['Cod cliente'])), v = num_(col_(o, ['VDR'])), p = byC[c];
    if (!p || v == null) return;
    var de = 'VDR ' + p.vdr + ' · ' + (p.mesa || 'sin mesa');
    var m = txt_(col_(o, ['Mesa'])) || (mesaProm[v] ? masFrecuente_(mesaProm[v]) : p.mesa);
    p.vdr = v; p.mesa = m; p.sup = SUP_DE_MESA[m] || p.sup;
    p.asig = txt_(col_(o, ['Nota'])) || ('Reasignado a mano (antes ' + de + ')');
  });

  // ---- historial: vendedor y mesa de lo que se vio hoy ----
  var byC2 = {};
  pdv.forEach(function (p) { byC2[p.c] = p; });
  for (var hk2 in H) { var h2 = H[hk2]; if (h2.nuevo && byC2[h2.c]) { h2.vdr = byC2[h2.c].vdr; h2.mesa = byC2[h2.c].mesa; } }
  var hist = histOk ? Object.keys(H).map(function (k) { var h = H[k];
    return { c: h.c, r: h.r, n: h.n, vdr: h.vdr, mesa: h.mesa, ini: h.ini, fin: h.fin, dsc: listaATexto_(h.dsc), bvar: listaATexto_(h.bvar), pri: h.pri, ult: h.ult };
  }).sort(function (a, b) { return a.c - b.c || (a.ini < b.ini ? -1 : 1); }) : null;

  // ---- limpiar vacíos ----
  pdv.forEach(function (r) { for (var k in r) if (r[k] === null || r[k] === '' || (Array.isArray(r[k]) && !r[k].length && k !== 'm')) delete r[k]; });

  var cfg = {};
  T.CFG.forEach(function (o) { var k = norm_(col_(o, ['Clave'])); if (k) cfg[k] = col_(o, ['Valor']); });
  // BULTOS es la liquidación sobre la venta del último mes cerrado (se puede fijar en CONFIG con la clave "Mes bultos")
  var mb = cfg['mes bultos'] != null && cfg['mes bultos'] !== '' ? periodo_(cfg['mes bultos'], fd) : null;
  var mesBul = mb ? mb.mes : (M.length ? (parcial ? M[M.length - 2] : M[M.length - 1]) || null : null);
  return {
    meta: { meses: M, parcial: parcial, fuente: txt_(cfg['fuente']), nota: txt_(cfg['nota de cobertura']), actualizado: hoy,
      mesBul: mesBul, sc: hayScTab, histDesde: histDesde, avisos: avisos.slice(0, 40) },
    pdv: pdv, avisos: avisos, hist: hist
  };
}

function etiquetas_(USR) {
  var e = {};
  usuarios_(USR).forEach(function (u) { if (u.vdr != null) e[String(u.vdr)] = u.nombre; });
  return e;
}

function listarPerfiles_(USR, D) {
  var out = { ok: true, prom: [], sup: [], jefe: [], ana: [], vdr: etiquetas_(USR), meta: D.meta };
  usuarios_(USR).forEach(function (u) {
    if (u.rol === 'prom') {
      var mine = D.pdv.filter(function (p) { return String(p.vdr) === u.id; }), cnt = {};
      mine.forEach(function (p) { cnt[p.mesa] = (cnt[p.mesa] || 0) + 1; });
      out.prom.push({ id: u.id, nombre: u.nombre, mesa: masFrecuente_(cnt) || '', n: mine.length });
    } else if (u.rol === 'sup') {
      var a = D.pdv.filter(function (p) { return p.mesa === u.id; }), vs = {};
      a.forEach(function (p) { if (p.vdr != null) vs[p.vdr] = 1; });
      out.sup.push({ id: u.id, nombre: u.nombre, n: a.length, np: Object.keys(vs).length });
    } else if (u.rol === 'jefe') {
      out.jefe.push({ id: u.id, nombre: u.nombre, n: D.pdv.length });
    } else if (u.rol === 'ana') {
      out.ana.push({ id: u.id, nombre: u.nombre, n: D.pdv.length });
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

// en las bases armadas a mano, a los anulados la fantasía les queda "anulado" (la busca en el padrón): no es un nombre
function sinAnul_(t) { return t && /^anulad/i.test(String(t).trim()) ? null : t; }

function respuestaDatos_(u, D, token, USR) {
  var pdv = filtrar_(u, D.pdv), todo = {}, drv = {};
  try { todo = JSON.parse(PropertiesService.getScriptProperties().getProperty('DRV') || '{}'); } catch (e) {}
  pdv.forEach(function (p) { if (todo[p.c]) drv[p.c] = todo[p.c]; });  // archivos subidos al Drive que falta leer, solo de sus PDV
  return { ok: true, token: token, perfil: { rol: u.rol, id: u.id, nombre: u.nombre, mesa: u.mesa },
    vdr: etiquetas_(USR), meta: D.meta, pdv: pdv, drv: drv };
}

/* ================= sesión firmada ================= */

function secreto_() {
  var p = PropertiesService.getScriptProperties(), s = p.getProperty('SECRETO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRETO', s); }
  return s;
}

function firmar_(obj) {
  // solo ASCII en el token (\u00ed en vez de í): así "Río 3" vuelve igual, sin depender del juego de caracteres
  var json = JSON.stringify(obj).replace(/[\u0080-\uffff]/g, function (c) { return '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4); });
  var body = Utilities.base64EncodeWebSafe(json);
  return body + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, secreto_()));
}

function verificar_(token) {
  if (!token || String(token).indexOf('.') < 0) return null;
  var parts = String(token).split('.');
  if (Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secreto_())) !== parts[1]) return null;
  try {
    var obj = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
    return obj && obj.e > Date.now() ? obj : null;
  } catch (e) { return null; }
}
