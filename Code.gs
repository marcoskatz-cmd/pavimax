/**
 * Reenvío: lo que queda en el Apps Script de un sistema DESPUÉS de pasarlo a la plataforma.
 *
 * La dirección vieja (…/exec) sigue existiendo y reenvía cada pedido a la plataforma, que es la única que
 * guarda datos. Sirve para todo lo que todavía apunta a la dirección vieja: celulares con la app guardada,
 * rutinas en la nube, otros sistemas que no se migraron.
 *
 * Volver atrás: volver a desplegar la versión anterior del script en el mismo despliegue
 * (clasp deploy -i <id del despliegue> -V <versión anterior>) y restaurar la URL en el frontend.
 *
 * Al desplegar se reemplaza https://ingeco-plataforma.vercel.app/api/pavimax por la URL del sistema en la plataforma.
 */
var DESTINO = 'https://ingeco-plataforma.vercel.app/api/pavimax';

function doGet(e) { return reenviar_('get', e); }
function doPost(e) {
  // Los pedidos de la plataforma al ayudante de Google (archivos, mails) se atienden acá; el resto se reenvía.
  var a = typeof ayudante_ === 'function' ? ayudante_(e) : null;
  return a || reenviar_('post', e);
}

function reenviar_(metodo, e) {
  var url = DESTINO + (e && e.queryString ? '?' + e.queryString : '');
  var opciones = { method: metodo, muteHttpExceptions: true, followRedirects: true };
  if (metodo === 'post') {
    opciones.contentType = (e.postData && e.postData.type) || 'text/plain;charset=utf-8';
    opciones.payload = (e.postData && e.postData.contents) || '';
  }
  var r;
  try { r = UrlFetchApp.fetch(url, opciones); }
  catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'No se pudo llegar al servidor. Probá de nuevo en un momento.' })).setMimeType(ContentService.MimeType.JSON);
  }
  var tipo = String((r.getHeaders() || {})['Content-Type'] || '');
  if (tipo.indexOf('text/html') === 0) return HtmlService.createHtmlOutput(r.getContentText());
  return ContentService.createTextOutput(r.getContentText()).setMimeType(ContentService.MimeType.JSON);
}

// Un trigger viejo de este proyecto todavía llama a esta función. La tarea ahora corre en la plataforma.
function recordatorioProduccion() {}

// ───────────── Ayudante de Google ─────────────
// Va junto al reenvío, en el Apps Script de cada sistema que guarda archivos o manda mails. La plataforma no
// tiene permisos sobre el Drive ni el correo de INGECO: se los pide a este script, que ya los tenía. Así las
// fotos siguen cayendo en las mismas carpetas, con los mismos links, y los mails salen de la misma cuenta.
// Solo atiende a quien manda la clave (acá queda su huella, no la clave) y, en Drive, solo trabaja dentro de
// las carpetas listadas. Este archivo no usa DriveApp ni MailApp: eso está en ayudante-drive.js y
// ayudante-mail.js, que se agregan solo si el sistema ya tenía ese permiso (para no pedir autorizaciones nuevas).
var AYUDANTE_HUELLA = '66acef77b57c7fd6c60d65b7857af75c609c003bae328cd0404e63e5dd29e6da';
var AYUDANTE_CARPETAS = ['12mjpJkxDplBqp4XPnrgm9uz2gWWe2f-z'];   // ids de carpetas de Drive permitidas ('*' = cualquiera)

/** Si el pedido es para el ayudante lo atiende y devuelve la respuesta; si no, devuelve null (y se reenvía). */
function ayudante_(e) {
  var txt = (e && e.postData && e.postData.contents) || '';
  if (txt.indexOf('"__ayudante"') < 0) return null;
  var p;
  try { p = JSON.parse(txt).__ayudante; } catch (err) { return null; }
  if (!p || typeof p !== 'object') return null;
  var out;
  try {
    if (ayudanteHuella_(String(p.clave || '')) !== AYUDANTE_HUELLA) out = { ok: false, error: 'No autorizado.' };
    else out = { ok: true, r: (p.ops || []).map(ayudanteOp_) };
  } catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ayudanteHuella_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

function ayudanteOp_(o) {
  var op = String((o && o.op) || '');
  if (op === 'mail') { if (typeof ayudanteMail_ !== 'function') throw new Error('Este sistema no manda mails.'); return ayudanteMail_(o); }
  if (typeof ayudanteDrive_ !== 'function') throw new Error('Este sistema no guarda archivos.');
  return ayudanteDrive_(o);
}

// Ayudante de Google: operaciones de Drive (ver ayudante.js). Solo dentro de las carpetas permitidas.
function ayudanteDrive_(o) {
  var el, x, c;
  switch (o.op) {
    case 'info':
      el = ayudanteElemento_(o.id);
      return el ? ayudanteInfo_(ayudantePermitido_(el.x), el.esCarpeta) : null;
    case 'contenido':
      return Utilities.base64Encode(ayudanteArchivo_(o.id).getBlob().getBytes());
    case 'crearCarpeta':
      return ayudanteInfo_(ayudanteCarpeta_(o.padre).createFolder(String(o.nombre)), true);
    case 'crearArchivo':
      x = ayudanteCarpeta_(o.padre).createFile(Utilities.newBlob(Utilities.base64Decode(o.b64 || ''), o.mime || 'application/octet-stream', String(o.nombre)));
      if (o.acceso) x.setSharing(DriveApp.Access[o.acceso], DriveApp.Permission[o.permiso || 'VIEW']);
      return ayudanteInfo_(x, false);
    case 'buscar':
      c = ayudanteCarpeta_(o.padre);
      var it = o.carpetas ? (o.nombre === null || o.nombre === undefined ? c.getFolders() : c.getFoldersByName(String(o.nombre)))
        : (o.nombre === null || o.nombre === undefined ? c.getFiles() : c.getFilesByName(String(o.nombre)));
      var ids = [];
      while (it.hasNext() && ids.length < 500) ids.push(it.next().getId());
      return ids;
    case 'actualizar':
      el = ayudanteElemento_(o.id);
      if (!el) throw new Error('No se encontró el archivo o la carpeta con el ID ' + o.id);
      x = ayudantePermitido_(el.x); c = o.cambios || {};
      if (c.nombre !== undefined) x.setName(String(c.nombre));
      if (c.padre) x.moveTo(ayudanteCarpeta_(c.padre));
      if (c.papelera !== undefined) x.setTrashed(!!c.papelera);
      if (c.acceso) x.setSharing(DriveApp.Access[c.acceso], DriveApp.Permission[c.permiso || 'VIEW']);
      return ayudanteInfo_(x, el.esCarpeta);
    case 'copiar':
      return ayudanteInfo_(ayudanteArchivo_(o.id).makeCopy(String(o.nombre), ayudanteCarpeta_(o.padre)), false);
  }
  throw new Error('Operación desconocida: ' + o.op);
}

function ayudanteElemento_(id) {
  if (id === 'root') return { x: DriveApp.getRootFolder(), esCarpeta: true };
  // Ojo: en el Drive real getFolderById con el id de un archivo NO falla. Se pregunta primero como archivo.
  var f = null, esCarpeta = false;
  try { f = DriveApp.getFileById(String(id)); esCarpeta = f.getMimeType() === 'application/vnd.google-apps.folder'; } catch (e1) { f = null; }
  if (f && !esCarpeta) return { x: f, esCarpeta: false };
  try { return { x: DriveApp.getFolderById(String(id)), esCarpeta: true }; } catch (e2) { /* no existe o sin permiso */ }
  return null;
}
function ayudanteCarpeta_(id) {
  var el = ayudanteElemento_(id || 'root');
  if (!el || !el.esCarpeta) throw new Error('No se encontró la carpeta con el ID ' + id);
  return ayudantePermitido_(el.x);
}
function ayudanteArchivo_(id) {
  var el = ayudanteElemento_(id);
  if (!el || el.esCarpeta) throw new Error('No se encontró el archivo con el ID ' + id);
  return ayudantePermitido_(el.x);
}
/** El elemento tiene que ser una de las carpetas permitidas o estar dentro de una. */
function ayudantePermitido_(x) {
  if (AYUDANTE_CARPETAS.indexOf('*') >= 0) return x;
  var cola = [x], vistos = 0;
  while (cola.length && vistos < 40) {
    var y = cola.shift(); vistos++;
    if (AYUDANTE_CARPETAS.indexOf(y.getId()) >= 0) return x;
    var ps = y.getParents();
    while (ps.hasNext()) cola.push(ps.next());
  }
  throw new Error('Ese archivo o carpeta está fuera de las carpetas permitidas.');
}
function ayudanteInfo_(x, esCarpeta) {
  var padre = null, acceso = '', permiso = '';
  try { var ps = x.getParents(); if (ps.hasNext()) padre = ps.next().getId(); } catch (e) { /* sin padre visible */ }
  try { acceso = String(x.getSharingAccess()); permiso = String(x.getSharingPermission()); } catch (e) { /* unidad compartida */ }
  return {
    id: x.getId(), nombre: x.getName(), mime: esCarpeta ? 'application/vnd.google-apps.folder' : x.getMimeType(), esCarpeta: !!esCarpeta,
    padre: padre, url: x.getUrl(), papelera: x.isTrashed(), acceso: acceso, permiso: permiso, creado: x.getDateCreated().getTime()
  };
}
