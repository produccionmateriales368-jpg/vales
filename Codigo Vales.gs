/**
 * VALES DE PEDIDO DE MATERIALES - TORRE BLANCA (Google Apps Script)
 * Paso 1: ejecuta "configurar" una sola vez (crea pestañas y el usuario administrador).
 * Paso 2: importa el catálogo en la pestaña "Catalogo".
 * Paso 3: Implementar > Nueva implementación > Aplicación web (Ejecutar como: Yo, Acceso: Cualquier usuario).
 * Numeración de vales: PM-000001, PM-000002...
 * Roles: SOLICITANTE, SUPERVISOR, ALMACEN, ADMIN
 * Flujo: POR APROBAR (espera V°B° del supervisor) -> APROBADO (espera despacho) -> DESPACHADO / PARCIAL / RECHAZADO
 * Áreas: edítalas en la pestaña "Areas" (una por fila). En la app también se pueden escribir a mano.
 */

const CLAVE_ADMIN_INICIAL = 'TorreBlanca2026';   // <-- clave inicial del usuario "admin" (cámbiala luego desde la app)
const ZONA = 'America/Lima';
const DIAS_SESION = 30;

const HOJAS = {
  CAT:  { nombre: 'Catalogo', cab: ['Código', 'Descripción', 'UM', 'Familia'] },
  VALE: { nombre: 'Vales', cab: ['N° vale', 'Fecha', 'Área', 'Cliente', 'Aplicación', 'C.C.', 'Orden', 'O/Fabricación', 'Solicitante', 'V°B° Supervisor', 'Ítems', 'Estado', 'Registrado', 'Despachado y aprobado por (Almacén)', 'Fecha despacho', 'Observación', 'Usuario', 'Supervisor asignado', 'Fecha V°B°'] },
  DET:  { nombre: 'Vales_Detalle', cab: ['N° vale', 'Fecha', 'Área', 'Solicitante', 'Código', 'Descripción', 'UM', 'Familia', 'Cantidad', 'Estado', 'Despachado'] },
  AREA: { nombre: 'Areas', cab: ['Área'] },
  USR:  { nombre: 'Usuarios', cab: ['Usuario', 'Nombre', 'Área', 'Rol', 'Clave', 'Activo', 'Creado'] }
};
const ROLES = ['SOLICITANTE', 'SUPERVISOR', 'ALMACEN', 'ADMIN'];
const AREAS_INICIALES = ['PRODUCCIÓN', 'CALIDAD', 'MANTENIMIENTO', 'RECEPCIÓN', 'MERCADO NACIONAL', 'ALMACÉN', 'SSOMA', 'LIMPIEZA', 'ADMINISTRACIÓN'];

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'Vales Torre Blanca' })).setMimeType(ContentService.MimeType.JSON);
}

/** API: recibe {fn, args} y responde JSON. */
function doPost(e) {
  const FN = { login: login, yo: yo, misHistorial: misHistorial, porAprobar: porAprobar, aprobarVale: aprobarVale, getCatalogo: getCatalogo, guardarVale: guardarVale, editarVale: editarVale, eliminarVale: eliminarVale,
    misVales: misVales, getVales: getVales, getVale: getVale, atenderVale: atenderVale,
    listUsuarios: listUsuarios, crearUsuario: crearUsuario, nuevaClave: nuevaClave, cambiarUsuario: cambiarUsuario, cambiarMiClave: cambiarMiClave };
  let out;
  try {
    const r = JSON.parse(e.postData.contents);
    if (!FN[r.fn]) throw new Error('Función no permitida');
    out = { ok: true, data: FN[r.fn].apply(null, r.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Ejecutar UNA vez desde el editor. */
function configurar() {
  const ss = SpreadsheetApp.getActive();
  Object.values(HOJAS).forEach(h => {
    let sh = ss.getSheetByName(h.nombre);
    if (!sh) sh = ss.insertSheet(h.nombre);
    sh.getRange(1, 1, 1, h.cab.length).setValues([h.cab]).setFontWeight('bold').setBackground('#1d5a26').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:Z').setNumberFormat('@');
  });
  const h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && ss.getSheets().length > 5) ss.deleteSheet(h1);
  if (!filas_('AREA').length) hoja_('AREA').getRange(2, 1, AREAS_INICIALES.length, 1).setValues(AREAS_INICIALES.map(a => [a]));
  if (!filas_('USR').some(r => txt_(r[0]) === 'admin')) {
    hoja_('USR').appendRow(['admin', 'ADMINISTRADOR', 'ADMINISTRACIÓN', 'ADMIN', CLAVE_ADMIN_INICIAL, 'SI', ahora_()]);
  }
  secreto_();
  Logger.log('Listo. Ingresa a la app con usuario: admin  clave: ' + CLAVE_ADMIN_INICIAL);
}

/* ---------- utilidades ---------- */
function hoja_(k) { return SpreadsheetApp.getActive().getSheetByName(HOJAS[k].nombre); }
function filas_(k) {
  const sh = hoja_(k); const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HOJAS[k].cab.length).getValues();
}
function txt_(v) { return v instanceof Date ? Utilities.formatDate(v, ZONA, 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function ahora_() { return Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd HH:mm'); }
function num_(n) { return 'PM-' + ('000000' + n).slice(-6); }
function conLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(30000); try { return fn(); } finally { l.releaseLock(); } }

/* ---------- sesiones ---------- */
function secreto_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SECRETO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRETO', s); }
  return s;
}
function firma_(txt) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(txt, secreto_())).replace(/=+$/, '');
}
function usuarioRow_(usuario) {
  const d = filas_('USR'); const i = d.findIndex(r => txt_(r[0]).toLowerCase() === String(usuario || '').trim().toLowerCase());
  return i < 0 ? null : { i: i, r: d[i] };
}
function publico_(r) { return { usuario: txt_(r[0]), nombre: txt_(r[1]), area: txt_(r[2]), rol: txt_(r[3]) }; }
function sesion_(token) {
  const p = String(token || '').split('|');
  if (p.length !== 3) throw new Error('SESION: inicia sesión');
  const u = usuarioRow_(p[0]);
  if (!u || txt_(u.r[5]) !== 'SI') throw new Error('SESION: usuario desactivado');
  if (Number(p[1]) < Date.now()) throw new Error('SESION: tu sesión venció, ingresa de nuevo');
  if (firma_(p[0] + '|' + p[1] + '|' + txt_(u.r[4])) !== p[2]) throw new Error('SESION: ingresa de nuevo');
  return publico_(u.r);
}
function rol_(u, roles) { if (roles.indexOf(u.rol) < 0) throw new Error('No tienes permiso para esta acción'); }
function areas_() { const h = hoja_('AREA'); return h ? filas_('AREA').map(r => txt_(r[0]).toUpperCase()).filter(Boolean) : AREAS_INICIALES; }
function supervisores_() { return filas_('USR').filter(r => txt_(r[5]) === 'SI' && txt_(r[3]) === 'SUPERVISOR').map(r => ({ usuario: txt_(r[0]), nombre: txt_(r[1]) })); }
function esSup_(u) { return u.rol === 'SUPERVISOR' || u.rol === 'ADMIN'; }

function login(usuario, clave) {
  const u = usuarioRow_(usuario);
  if (!u || txt_(u.r[4]) !== String(clave || '') || txt_(u.r[5]) !== 'SI') throw new Error('Usuario o clave incorrectos');
  const exp = Date.now() + DIAS_SESION * 864e5;
  const us = txt_(u.r[0]);
  return { token: us + '|' + exp + '|' + firma_(us + '|' + exp + '|' + txt_(u.r[4])), user: publico_(u.r), supervisores: supervisores_(), areas: areas_() };
}
function yo(token) { return { user: sesion_(token), supervisores: supervisores_(), areas: areas_() }; }

function cambiarMiClave(token, actual, nueva) {
  const u = sesion_(token);
  if (String(nueva || '').length < 4) throw new Error('La clave nueva debe tener al menos 4 caracteres');
  return conLock_(() => {
    const x = usuarioRow_(u.usuario);
    if (txt_(x.r[4]) !== String(actual)) throw new Error('La clave actual no es correcta');
    hoja_('USR').getRange(x.i + 2, 5).setValue(String(nueva));
    return login(u.usuario, nueva);
  });
}

/* ---------- catálogo ---------- */
function getCatalogo(token) {
  sesion_(token);
  return filas_('CAT').map(r => r.map(txt_)).filter(r => r[0] || r[1]);
}

/* ---------- vales ---------- */
function cab_(r) {
  return { numero: txt_(r[0]), fecha: txt_(r[1]), area: txt_(r[2]), cliente: txt_(r[3]), aplicacion: txt_(r[4]), cc: txt_(r[5]), orden: txt_(r[6]), ofab: txt_(r[7]), solicitante: txt_(r[8]), vobo: txt_(r[9]), nitems: Number(r[10]) || 0, estado: txt_(r[11]), registrado: txt_(r[12]), atendio: txt_(r[13]), fatencion: txt_(r[14]), obs: txt_(r[15]), usuario: txt_(r[16]), sup: txt_(r[17]), fvobo: txt_(r[18]) };
}
function validarVale_(v) {
  if (!v || !v.items || !v.items.length) throw new Error('El vale no tiene ítems');
  if (!v.area) throw new Error('Falta el área');
  v.items.forEach(it => { if (!(Number(it.cantidad) > 0)) throw new Error('Hay cantidades en 0'); });
}
/** Supervisor asignado y estado inicial: si quien pide es supervisor, su V°B° es automático. */
function flujo_(v, u) {
  if (esSup_(u)) return { estado: 'APROBADO', vobo: u.nombre, sup: u.usuario, fvobo: ahora_() };
  const s = supervisores_().find(x => x.usuario === v.supervisor);
  if (!s) throw new Error('Elige el supervisor que dará el V°B°');
  return { estado: 'POR APROBAR', vobo: '', sup: s.usuario, fvobo: '' };
}
function detalle_(numero, v, u) {
  return v.items.map(it => [numero, v.fecha, v.area, u.nombre, it.codigo || 'S/C', it.descripcion, it.um, it.familia || '', String(it.cantidad), 'PENDIENTE']);
}

function guardarVale(token, v) {
  const u = sesion_(token);
  validarVale_(v);
  return conLock_(() => {
    const props = PropertiesService.getScriptProperties();
    const prev = props.getProperty('ENV_' + v.id);
    if (prev) return { numero: prev, repetido: true };
    let max = 0;
    filas_('VALE').forEach(r => { const m = txt_(r[0]).match(/(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
    const numero = num_(max + 1), f = flujo_(v, u);
    hoja_('VALE').appendRow([numero, v.fecha, v.area, v.cliente, v.aplicacion, v.cc, v.orden, v.ofab, u.nombre, f.vobo, String(v.items.length), f.estado, ahora_(), '', '', '', u.usuario, f.sup, f.fvobo]);
    const det = detalle_(numero, v, u).map(r => { r[9] = f.estado; return r; });
    hoja_('DET').getRange(hoja_('DET').getLastRow() + 1, 1, det.length, det[0].length).setValues(det);
    if (v.id) props.setProperty('ENV_' + v.id, numero);
    return { numero: numero };
  });
}

function valePropio_(numero, u) {
  const d = filas_('VALE');
  const i = d.findIndex(r => txt_(r[0]) === numero);
  if (i < 0) throw new Error('No existe el vale ' + numero);
  if (txt_(d[i][16]) !== u.usuario) throw new Error('Solo quien hizo el vale puede modificarlo');
  if (['POR APROBAR', 'APROBADO'].indexOf(txt_(d[i][11])) < 0) throw new Error('El vale ya fue procesado por almacén y no se puede modificar');
  return i;
}
function borrarDetalle_(numero) {
  const sh = hoja_('DET'); const d = filas_('DET');
  for (let j = d.length - 1; j >= 0; j--) if (txt_(d[j][0]) === numero) sh.deleteRow(j + 2);
}

/** Edita un vale. Lo puede hacer quien lo pidió (hasta el despacho) o su supervisor
 *  asignado / el admin mientras espera V°B° (el solicitante se mantiene). */
function editarVale(token, numero, v) {
  const u = sesion_(token);
  validarVale_(v);
  return conLock_(() => {
    const sh = hoja_('VALE'), d = filas_('VALE');
    const i = d.findIndex(r => txt_(r[0]) === numero);
    if (i < 0) throw new Error('No existe el vale ' + numero);
    const r = d[i], est = txt_(r[11]);
    if (txt_(r[16]) === u.usuario) {
      if (['POR APROBAR', 'APROBADO'].indexOf(est) < 0) throw new Error('El vale ya fue procesado por almacén y no se puede modificar');
      const f = flujo_(v, u);
      sh.getRange(i + 2, 2, 1, 11).setValues([[v.fecha, v.area, v.cliente, v.aplicacion, v.cc, v.orden, v.ofab, u.nombre, f.vobo, String(v.items.length), f.estado]]);
      sh.getRange(i + 2, 18, 1, 2).setValues([[f.sup, f.fvobo]]);
      borrarDetalle_(numero);
      const det = detalle_(numero, v, u).map(x => { x[9] = f.estado; return x; });
      hoja_('DET').getRange(hoja_('DET').getLastRow() + 1, 1, det.length, det[0].length).setValues(det);
      return { numero: numero };
    }
    const esSuyo = u.rol === 'ADMIN' || (u.rol === 'SUPERVISOR' && txt_(r[17]) === u.usuario);
    if (!esSuyo) throw new Error('Solo quien hizo el vale o su supervisor asignado puede modificarlo');
    if (est !== 'POR APROBAR') throw new Error('El supervisor solo puede modificar vales que esperan su V°B°');
    const sol = txt_(r[8]);
    sh.getRange(i + 2, 2, 1, 11).setValues([[v.fecha, v.area, v.cliente, v.aplicacion, v.cc, v.orden, v.ofab, sol, '', String(v.items.length), 'POR APROBAR']]);
    const nota = 'Ítems modificados por ' + u.nombre, obs = txt_(r[15]);
    if (obs.indexOf(nota) < 0) sh.getRange(i + 2, 16).setValue(obs ? obs + ' · ' + nota : nota);
    borrarDetalle_(numero);
    const det = detalle_(numero, v, { nombre: sol }).map(x => { x[9] = 'POR APROBAR'; return x; });
    hoja_('DET').getRange(hoja_('DET').getLastRow() + 1, 1, det.length, det[0].length).setValues(det);
    return { numero: numero, ajeno: true };
  });
}

function eliminarVale(token, numero) {
  const u = sesion_(token);
  return conLock_(() => {
    const i = valePropio_(numero, u);
    hoja_('VALE').getRange(i + 2, 12).setValue('ELIMINADO');
    hoja_('VALE').getRange(i + 2, 15).setValue(ahora_());
    const shd = hoja_('DET'); filas_('DET').forEach((r, j) => { if (txt_(r[0]) === numero) shd.getRange(j + 2, 10).setValue('ELIMINADO'); });
    return true;
  });
}

const VISIBLES_SOL = ['POR APROBAR', 'APROBADO', 'RECHAZADO'];
/** Pedidos del usuario que aún no se despachan. */
function misVales(token) {
  const u = sesion_(token);
  return filas_('VALE').map(cab_).filter(v => v.usuario === u.usuario && VISIBLES_SOL.indexOf(v.estado) >= 0).reverse();
}

/** Historial del usuario: sus vales ya despachados (solo consulta y PDF). */
function misHistorial(token) {
  const u = sesion_(token);
  return filas_('VALE').map(cab_).filter(v => v.usuario === u.usuario && (v.estado === 'DESPACHADO' || v.estado === 'PARCIAL')).reverse().slice(0, 200);
}

/** Vales que esperan el V°B° de este supervisor (el ADMIN ve todos). */
function porAprobar(token) {
  const u = sesion_(token); rol_(u, ['SUPERVISOR', 'ADMIN']);
  return filas_('VALE').map(cab_).filter(v => v.estado === 'POR APROBAR' && (u.rol === 'ADMIN' || v.sup === u.usuario)).reverse();
}

/** El supervisor da su V°B° (ok=true) o rechaza el vale. Su nombre queda como firma. */
function aprobarVale(token, numero, ok, obs) {
  const u = sesion_(token); rol_(u, ['SUPERVISOR', 'ADMIN']);
  return conLock_(() => {
    const sh = hoja_('VALE'); const d = filas_('VALE');
    const i = d.findIndex(r => txt_(r[0]) === numero);
    if (i < 0) throw new Error('No existe el vale ' + numero);
    if (txt_(d[i][11]) !== 'POR APROBAR') throw new Error('Este vale ya no está esperando V°B°');
    if (u.rol !== 'ADMIN' && txt_(d[i][17]) !== u.usuario) throw new Error('Este vale está asignado a otro supervisor');
    const estado = ok ? 'APROBADO' : 'RECHAZADO';
    sh.getRange(i + 2, 10).setValue(u.nombre);
    sh.getRange(i + 2, 12).setValue(estado);
    sh.getRange(i + 2, 19).setValue(ahora_());
    if (!ok) sh.getRange(i + 2, 16).setValue('Rechazado por supervisor' + (obs ? ': ' + obs : ''));
    const shd = hoja_('DET'); filas_('DET').forEach((r, j) => { if (txt_(r[0]) === numero) shd.getRange(j + 2, 10).setValue(estado); });
    return true;
  });
}

/** Lista para almacén. */
function getVales(token, estado) {
  const u = sesion_(token); rol_(u, ['ALMACEN', 'ADMIN']);
  let l = filas_('VALE').map(cab_);
  if (estado) l = l.filter(v => v.estado === estado);
  return l.reverse().slice(0, 300);
}

function getVale(token, numero) {
  const u = sesion_(token);
  const c = filas_('VALE').find(r => txt_(r[0]) === numero);
  if (!c) return null;
  const v = cab_(c);
  const alm = u.rol === 'ALMACEN' || u.rol === 'ADMIN';
  const propio = v.usuario === u.usuario && v.estado !== 'ELIMINADO';
  const supv = u.rol === 'SUPERVISOR' && v.sup === u.usuario;
  if (!alm && !propio && !supv) throw new Error('No tienes acceso a este vale');
  v.items = filas_('DET').filter(r => txt_(r[0]) === numero).map(r => ({ codigo: txt_(r[4]), descripcion: txt_(r[5]), um: txt_(r[6]), familia: txt_(r[7]), cantidad: txt_(r[8]), despachado: txt_(r[10]) }));
  return v;
}

/** Almacén despacha y aprueba. entregas = cantidad entregada por ítem (en el orden del vale).
 *  Sin entregas se despacha todo. El estado final (DESPACHADO o PARCIAL) lo calcula el servidor. */
function atenderVale(token, numero, estado, obs, entregas) {
  const u = sesion_(token); rol_(u, ['ALMACEN', 'ADMIN']);
  if (['DESPACHADO', 'PARCIAL', 'RECHAZADO'].indexOf(estado) < 0) throw new Error('Estado no válido');
  return conLock_(() => {
    const sh = hoja_('VALE'); const d = filas_('VALE');
    const i = d.findIndex(r => txt_(r[0]) === numero);
    if (i < 0) throw new Error('No existe el vale ' + numero);
    if (txt_(d[i][11]) !== 'APROBADO') throw new Error('Solo se despachan vales con V°B° del supervisor');
    const shd = hoja_('DET'), dd = filas_('DET'), idx = [];
    dd.forEach((r, j) => { if (txt_(r[0]) === numero) idx.push(j); });
    if (txt_(shd.getRange(1, 11).getValue()) === '') shd.getRange(1, 11).setValue('Despachado');
    let fin = estado, falta = [];
    if (estado === 'RECHAZADO') {
      idx.forEach(j => shd.getRange(j + 2, 10, 1, 2).setValues([['RECHAZADO', '0']]));
    } else {
      const ent = idx.map((j, k) => {
        const ped = Number(dd[j][8]) || 0, x = entregas && entregas[k] !== undefined && entregas[k] !== null && entregas[k] !== '' ? Number(entregas[k]) : ped;
        if (!(x >= 0)) throw new Error('Cantidad despachada no válida');
        if (x > ped) throw new Error('No puedes despachar más de lo pedido (' + txt_(dd[j][5]) + ')');
        return [ped, x];
      });
      if (!(ent.reduce((a, e) => a + e[1], 0) > 0)) throw new Error('No se despacha nada: mejor usa Rechazar');
      fin = ent.every(e => e[1] >= e[0]) ? 'DESPACHADO' : 'PARCIAL';
      idx.forEach((j, k) => {
        const e = ent[k], est = e[1] >= e[0] ? 'DESPACHADO' : (e[1] > 0 ? 'PARCIAL' : 'NO ATENDIDO');
        if (est !== 'DESPACHADO') falta.push(txt_(dd[j][5]) + (e[1] > 0 ? ' (' + e[1] + ' de ' + e[0] + ')' : ' (no hay)'));
        shd.getRange(j + 2, 10, 1, 2).setValues([[est, String(e[1])]]);
      });
    }
    const prev = txt_(d[i][15]), partes = [];
    if (prev) partes.push(prev);
    if (falta.length) partes.push('Incompleto: ' + falta.join(', '));
    if (obs) partes.push(obs);
    sh.getRange(i + 2, 12).setValue(fin);
    sh.getRange(i + 2, 14, 1, 3).setValues([[u.nombre, ahora_(), partes.join(' · ')]]);
    return { estado: fin };
  });
}

/* ---------- usuarios (solo ADMIN) ---------- */
function sinTildes_(s) { return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z ]/g, ''); }
function claveAzar_() { return String(Math.floor(100000 + Math.random() * 900000)); }

function listUsuarios(token) {
  rol_(sesion_(token), ['ADMIN']);
  return filas_('USR').map(r => ({ usuario: txt_(r[0]), nombre: txt_(r[1]), area: txt_(r[2]), rol: txt_(r[3]), activo: txt_(r[5]) === 'SI', creado: txt_(r[6]) }));
}

/** Crea el usuario a partir del nombre (ej. Juan Carlos Ayala -> jayala) y le genera una clave. */
function crearUsuario(token, d) {
  rol_(sesion_(token), ['ADMIN']);
  const nombre = String(d.nombre || '').trim().toUpperCase();
  if (nombre.split(/\s+/).length < 2) throw new Error('Escribe nombre y apellido');
  if (ROLES.indexOf(d.rol) < 0) throw new Error('Rol no válido');
  if (!d.area) throw new Error('Falta el área');
  return conLock_(() => {
    const p = sinTildes_(nombre).split(/\s+/).filter(Boolean);
    const baseU = p[0][0] + (p.length >= 3 ? p[p.length - 2] : p[p.length - 1]);
    const existentes = filas_('USR').map(r => txt_(r[0]).toLowerCase());
    let usuario = baseU, k = 2;
    while (existentes.indexOf(usuario) >= 0) usuario = baseU + (k++);
    const clave = claveAzar_();
    hoja_('USR').appendRow([usuario, nombre, String(d.area).toUpperCase(), d.rol, clave, 'SI', ahora_()]);
    return { usuario: usuario, clave: clave, nombre: nombre };
  });
}

function nuevaClave(token, usuario) {
  rol_(sesion_(token), ['ADMIN']);
  return conLock_(() => {
    const x = usuarioRow_(usuario); if (!x) throw new Error('No existe el usuario');
    const clave = claveAzar_();
    hoja_('USR').getRange(x.i + 2, 5).setValue(clave);
    return { usuario: txt_(x.r[0]), clave: clave, nombre: txt_(x.r[1]) };
  });
}

/** Cambia rol, área o activo de un usuario. */
function cambiarUsuario(token, usuario, d) {
  const yo_ = sesion_(token); rol_(yo_, ['ADMIN']);
  return conLock_(() => {
    const x = usuarioRow_(usuario); if (!x) throw new Error('No existe el usuario');
    if (txt_(x.r[0]) === yo_.usuario && (d.activo === false || (d.rol && d.rol !== 'ADMIN'))) throw new Error('No puedes quitarte tu propio acceso de administrador');
    const sh = hoja_('USR');
    if (d.area) sh.getRange(x.i + 2, 3).setValue(String(d.area).toUpperCase());
    if (d.rol) { if (ROLES.indexOf(d.rol) < 0) throw new Error('Rol no válido'); sh.getRange(x.i + 2, 4).setValue(d.rol); }
    if (typeof d.activo === 'boolean') sh.getRange(x.i + 2, 6).setValue(d.activo ? 'SI' : 'NO');
    return true;
  });
}
