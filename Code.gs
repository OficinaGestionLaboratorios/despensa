// Pegar en la hoja de Google: Extensiones > Apps Script
// Las claves y los movimientos se guardan en esta hoja (pestañas Usuarios, Items y Movimientos).
// Ejecuta una vez la función configurar() y escribe la clave del administrador en la pestaña Usuarios.
const CAMPOS = ['Cantidad','Presentación','Producto','Observación','uni x Present.'];

function configurar() {
  const h = hoja('Usuarios');
  if (h.getLastRow()) return;
  h.getRange(1, 1, 5, 3).setValues([
    ['Clave', 'Nombre', 'Rol'],
    ['888', 'Usuario 1', 'usuario'],
    ['999', 'Usuario 2', 'usuario'],
    ['777', 'Usuario 3', 'usuario'],
    ['', 'Administrador', 'admin']
  ]);
  hoja('Movimientos').appendRow(['Fecha', 'Usuario', 'Acción', 'Detalle']);
}

function doPost(e) {
  const p = JSON.parse(e.postData.contents);
  if (p.a === 'load') return out({items: leer().map(f => JSON.parse(f[1]))});
  const u = usuario(p.clave);
  if (!u) { Utilities.sleep(2000); return out({error: 'Clave incorrecta'}); }
  if (p.a === 'login') return out({rol: u.rol, nombre: u.nombre});
  if (p.a === 'log') {
    if (u.rol !== 'admin') return out({error: 'Solo el administrador puede ver los movimientos'});
    const h = hoja('Movimientos'), n = Math.min(h.getLastRow() - 1, 500);
    const filas = n > 0 ? h.getRange(h.getLastRow() - n + 1, 1, n, 4).getDisplayValues() : [];
    return out({log: filas.reverse()});
  }
  if (p.a !== 'move' && !(p.a === 'save' && u.rol === 'admin')) return out({error: 'Tu clave solo permite subir o bajar la cantidad'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = hoja('Items'), filas = leer();
    const i = filas.findIndex(f => String(f[0]) === String(p.id));
    const antes = i >= 0 ? JSON.parse(filas[i][1]) : p.base;
    let d = p.rec;
    if (p.a === 'move') {
      // Se suma o resta sobre el valor guardado, así dos personas no se pisan
      if (!antes || antes.del || (p.k !== 1 && p.k !== -1)) return out({error: 'Movimiento no válido'});
      const c = Number(antes.v[0]) + p.k;
      if (antes.v[0] === '' || !(c >= 0)) return out({error: 'No queda stock o la cantidad no es un número'});
      const v = antes.v.slice(); v[0] = String(Math.round(c * 100) / 100); v[4] = '';
      d = {n: antes.n, v: v, del: false};
    }
    let accion, detalle = '';
    if (!antes) accion = 'Agregó';
    else if (d.del) accion = 'Eliminó';
    else {
      accion = p.a === 'move' ? (p.k > 0 ? 'Ingresó 1' : 'Retiró 1') : 'Modificó';
      detalle = CAMPOS.map((c, k) => String(antes.v[k] || '') !== String(d.v[k] || '')
        ? c + ': "' + (antes.v[k] || '') + '" → "' + (d.v[k] || '') + '"' : '').filter(String).join('; ');
    }
    h.getRange(i >= 0 ? i + 1 : h.getLastRow() + 1, 1, 1, 2).setValues([[p.id, JSON.stringify(d)]]);
    if (accion !== 'Modificó' || detalle) {
      const fecha = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy HH:mm');
      hoja('Movimientos').appendRow([fecha, texto(u.nombre), accion + ': ' + texto(d.v[2]), texto(detalle)]);
    }
    return out({ok: true});
  } finally { lock.releaseLock(); }
}
function usuario(c) {
  if (!c) return null;
  const f = hoja('Usuarios').getDataRange().getDisplayValues().slice(1).find(f => f[0].trim() === String(c));
  return f ? {nombre: f[1] || 'Sin nombre', rol: f[2].trim().toLowerCase() === 'admin' ? 'admin' : 'usuario'} : null;
}
function hoja(n) { const s = SpreadsheetApp.getActive(); return s.getSheetByName(n) || s.insertSheet(n); }
function leer() { const h = hoja('Items'); return h.getLastRow() ? h.getRange(1, 1, h.getLastRow(), 2).getValues() : []; }
function texto(t) { t = String(t || ''); return /^[=+\-@]/.test(t) ? "'" + t : t; }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
