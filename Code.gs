/**
 * CHECKLIST DE MANTENCIÓN - Jardines de Vicuña Mackenna (v5.5: Administración, Volante y Encargado de mantención; importa reportes de la app de Limpieza)
 * Backend en Apps Script.
 *
 * INSTALACIÓN:
 * 1. Abre la Google Sheet importada desde Mantenciones_Checklist_BASE.xlsx.
 * 2. Extensiones > Apps Script.
 * 3. Borra el contenido de Code.gs y pega TODO este archivo.
 * 4. Guarda.
 * 5. Implementar > Nueva implementación > tipo "Aplicación web".
 *    - Ejecutar como: Yo (tu cuenta)
 *    - Quién tiene acceso: Cualquier usuario
 * 6. Implementar, autoriza permisos (incluye acceso a Drive, para las fotos).
 * 7. Copia la URL /exec y pégala en la app (pantalla de Configuración).
 *
 * Si editas este código después de implementado, usa
 * "Administrar implementaciones > editar > Nueva versión" para que se refleje.
 */

const SH_CHECKLIST = 'Checklist';
const SH_BITACORA = 'Bitacora';
const SH_CATEGORIAS = 'Categorias';
const SH_DERIVACIONES = 'Derivaciones';
const SH_MOTIVOS = 'Motivos';
const SH_CONFIG = 'Config';
const SH_UBICACIONES = 'Ubicaciones';
const SH_AUDITORIA = 'Auditoria';

const CATEGORIA_FUGA = 'FILTRACIONES';
const DEPTO_CATEGORIAS_DEFAULT = [
  'ELÉCTRICA', 'GASFITERÍA', 'CALEFACCIÓN/AGUA CALIENTE', 'ELECTRODOMÉSTICOS', 'CERRAJERÍA', 'VENTANAS/VIDRIOS',
  'FILTRACIÓN ESTACIONAMIENTO', 'FILTRACIÓN VERTICAL SUBTERRÁNEO', 'FILTRACIÓN HORIZONTAL SUBTERRÁNEO',
  'BODEGA: PINTURA', 'BODEGA: FILTRACIÓN', 'BODEGA: OTRO DAÑO',
  'CÁMARAS DE SEGURIDAD', 'MONITORES CONSERJERÍA', 'JARDINES', 'JUEGOS', 'QUINCHOS', 'PASTO', 'BASUREROS'
];
const UBICACIONES_DEFAULT = [
  'Piscina', 'Quincho', 'Sala Común', 'Conserjería', 'Gimnasio',
  'Acceso Principal Torre A', 'Acceso Principal Torre B', 'Acceso Principal Torre C', 'Acceso Principal Torre D',
  'Ascensor Torre A', 'Ascensor Torre B', 'Ascensor Torre C', 'Ascensor Torre D'
];
const UBICACIONES_ADICIONALES = ['Salón Adulto', 'Salón de Juegos', 'Salón de Niños', 'Baños', 'Lavandería', 'Estacionamiento', 'Jardines', 'Juegos infantiles', 'Basureros'];

/* ================= ENTRY POINTS ================= */

function doGet(e) {
  try {
    ensureUrgenteColumn();
    ensureSeguimientoColumn();
    ensureNivelesColumns();
    ensureDeptoCategorias();
    ensureMotivosAdicionales();
    ensureDerivacionSeguro();
    ensureDerivacionesDirectas();
    ensureUbicacionesAdicionales();
    const action = e.parameter.action || 'list';
    if (action === 'list') return jsonResponse({ success: true, data: listAll() });
    return jsonResponse({ success: false, error: 'Acción GET no reconocida: ' + action });
  } catch (err) {
    return jsonResponse({ success: false, error: String(err) });
  }
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse({ success: false, error: 'JSON inválido recibido' });
  }
  try {
    ensureUrgenteColumn();
    ensureSeguimientoColumn();
    ensureNivelesColumns();
    const action = body.action;
    if (action === 'login') return jsonResponse(loginUser(body));
    if (action && /^mant[A-Z]/.test(String(action))) return jsonResponse(handleMant(action, body));
    if (action === 'add') return jsonResponse(addReport(body));
    if (action === 'importReportes') return jsonResponse(importReportes(body));
    if (action === 'transition') return jsonResponse(transitionItem(body));
    if (action === 'updateFields') return jsonResponse(updateFields(body));
    if (action === 'addPhoto') return jsonResponse(addPhoto(body));
    if (action === 'delete') return jsonResponse(deleteItem(body));
    if (action === 'addConfig') return jsonResponse(addConfigValue(body));
    return jsonResponse({ success: false, error: 'Acción POST no reconocida: ' + action });
  } catch (err) {
    return jsonResponse({ success: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= HELPERS DE HOJAS ================= */

function sh(name) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw new Error('No se encontró la hoja "' + name + '"');
  return s;
}
function headerMap(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { if (h) map[h] = i + 1; });
  return map;
}
const TEXT_FIELDS = new Set(['Folio','Torre','Categoria','Origen','Grupo','Estado','Detalle',
  'Area_Derivacion','Codigo_Ubicacion','Actualizado_Por','Notas','Urgente','Seguimiento','Gravedad','Importancia','Urgencia']);

function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const tz = Session.getScriptTimeZone();
  return data.slice(1).filter(r => r[0] !== '' && r[0] !== null).map(r => {
    const obj = {};
    headers.forEach((h, i) => {
      let v = r[i];
      // Google Sheets a veces autoconvierte un texto tipo "2026-08-12 11:21" en una fecha real.
      // Si eso pasa, al leerlo Apps Script devuelve un objeto Date, que se vería como
      // "2026-08-12T11:21:00.000Z" en el JSON. Lo normalizamos siempre al mismo formato de texto.
      if (Object.prototype.toString.call(v) === '[object Date]') {
        v = Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm');
      } else if (TEXT_FIELDS.has(h) && typeof v === 'number') {
        // Si alguien escribió, por ejemplo, un número de depto sin el prefijo "Depto ",
        // Sheets lo guarda como número real. Lo forzamos de vuelta a texto para que el
        // frontend (que espera strings en estos campos) nunca falle.
        v = String(v);
      }
      obj[h] = v;
    });
    return obj;
  });
}
function setTextCell(sheet, row, col, value) {
  sheet.getRange(row, col).setNumberFormat('@').setValue(value);
}
function nowStr() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}
function findRowByFolio(sheet, folio) {
  const ids = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 0), 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(folio)) return i + 2;
  }
  return -1;
}

/* ================= LISTAR TODO (checklist + bitacora + config) ================= */

function listAll() {
  ensureUbicacionesSheet();
  ensureFugaCategoria();
  ensureDeptoCategorias();
  ensureAuditoriaSheet();
  ensurePasscodesConfig();
  const checklist = sheetToObjects(sh(SH_CHECKLIST));
  const bitacora = sheetToObjects(sh(SH_BITACORA));
  const categorias = sheetToObjects(sh(SH_CATEGORIAS)).map(r => r.Nombre);
  const derivaciones = sheetToObjects(sh(SH_DERIVACIONES)).map(r => r.Nombre);
  const motivos = sheetToObjects(sh(SH_MOTIVOS));
  const ubicaciones = sheetToObjects(sh(SH_UBICACIONES)).map(r => r.Nombre);
  return { checklist, bitacora, categorias, derivaciones, motivos, ubicaciones };
}

/* ================= AUTO-PROVISIONING (pestañas nuevas / categoría de fugas) ================= */

function ensureUbicacionesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SH_UBICACIONES);
  if (!sheet) {
    sheet = ss.insertSheet(SH_UBICACIONES);
    sheet.appendRow(['Nombre']);
    UBICACIONES_DEFAULT.forEach(u => sheet.appendRow([u]));
  }
  return sheet;
}

function ensureUbicacionesAdicionales() {
  const sheet = ensureUbicacionesSheet();
  const existing = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 0), 1).getValues().map(r => r[0]);
  UBICACIONES_ADICIONALES.forEach(u => {
    if (existing.indexOf(u) === -1) { sheet.appendRow([u]); existing.push(u); }
  });
}

function ensureFugaCategoria() {
  const cat = sh(SH_CATEGORIAS);
  const existing = cat.getRange(2, 1, Math.max(cat.getLastRow() - 1, 0), 1).getValues().map(r => r[0]);
  if (existing.indexOf(CATEGORIA_FUGA) === -1) {
    cat.appendRow([CATEGORIA_FUGA]);
  }
}

function ensureDeptoCategorias() {
  const cat = sh(SH_CATEGORIAS);
  const existing = cat.getRange(2, 1, Math.max(cat.getLastRow() - 1, 0), 1).getValues().map(r => r[0]);
  DEPTO_CATEGORIAS_DEFAULT.forEach(c => {
    if (existing.indexOf(c) === -1) { cat.appendRow([c]); existing.push(c); }
  });
}

function ensureUrgenteColumn() {
  const cl = sh(SH_CHECKLIST);
  const headers = cl.getRange(1, 1, 1, cl.getLastColumn()).getValues()[0];
  if (headers.indexOf('Urgente') === -1) {
    const nextCol = cl.getLastColumn() + 1;
    cl.getRange(1, nextCol).setValue('Urgente');
  }
}

function ensureNivelesColumns() {
  const cl = sh(SH_CHECKLIST);
  ['Gravedad', 'Importancia', 'Urgencia'].forEach(function (name) {
    const headers = cl.getRange(1, 1, 1, cl.getLastColumn()).getValues()[0];
    if (headers.indexOf(name) === -1) {
      cl.getRange(1, cl.getLastColumn() + 1).setValue(name);
    }
  });
}

function ensureSeguimientoColumn() {
  const cl = sh(SH_CHECKLIST);
  const headers = cl.getRange(1, 1, 1, cl.getLastColumn()).getValues()[0];
  if (headers.indexOf('Seguimiento') === -1) {
    const nextCol = cl.getLastColumn() + 1;
    cl.getRange(1, nextCol).setValue('Seguimiento');
  }
}

const MOTIVOS_ADICIONALES = [
  ['NUEVO_A_PENDIENTE', 'Envío de mail a residente'],
  ['DERIVADO_A_PROCESO', 'Pendiente residente'],
  ['DERIVADO_A_PENDIENTE', 'Residente no está disponible'],
  ['PROCESO_A_RESUELTO', 'Seguro residente'],
  ['PROCESO_A_RESUELTO', 'Envío de mail a residente']
];

function ensureMotivosAdicionales() {
  const m = sh(SH_MOTIVOS);
  const data = m.getDataRange().getValues();
  const existing = new Set(data.slice(1).map(r => r[0] + '|' + r[1]));
  MOTIVOS_ADICIONALES.forEach(pair => {
    const key = pair[0] + '|' + pair[1];
    if (!existing.has(key)) { m.appendRow(pair); existing.add(key); }
  });
}

const DERIVACION_SEGURO = 'Seguro del Residente';
function ensureDerivacionesDirectas() {
  const d = sh(SH_DERIVACIONES);
  const existing = d.getRange(2, 1, Math.max(d.getLastRow() - 1, 0), 1).getValues().map(r => cs(r[0]));
  DERIV_DIRECTAS.concat([DERIV_OPS]).forEach(n => { if (existing.indexOf(n) === -1) { d.appendRow([n]); existing.push(n); } });
  // v5.5: la derivación “Supervisora de limpieza” ya no existe (Limpieza tiene su propia app)
  for (let i = existing.length - 1; i >= 0; i--) { if (existing[i] === 'Supervisora de limpieza') d.deleteRow(i + 2); }
}

function ensureDerivacionSeguro() {
  const d = sh(SH_DERIVACIONES);
  const existing = d.getRange(2, 1, Math.max(d.getLastRow() - 1, 0), 1).getValues().map(r => r[0]);
  if (existing.indexOf(DERIVACION_SEGURO) === -1) d.appendRow([DERIVACION_SEGURO]);
}

/* ================= AUDITORÍA Y ACCESO POR ROL ================= */

function ensureAuditoriaSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SH_AUDITORIA);
  if (!sheet) {
    sheet = ss.insertSheet(SH_AUDITORIA);
    sheet.appendRow(['Fecha_Hora', 'Usuario', 'Email', 'Rol', 'Accion', 'Detalle', 'Folio', 'Dispositivo', 'Ubicacion']);
  }
  return sheet;
}

function ensurePasscodesConfig() {
  const cfg = sh(SH_CONFIG);
  const data = cfg.getDataRange().getValues();
  const keys = data.map(r => r[0]);
  if (keys.indexOf('Passcode_Admin') === -1) cfg.appendRow(['Passcode_Admin', 'CAMBIAR-ADMIN']);
  if (keys.indexOf('Passcode_Volante') === -1) cfg.appendRow(['Passcode_Volante', 'CAMBIAR-VOLANTE']);
}

function getConfigValue(key) {
  const data = sh(SH_CONFIG).getDataRange().getValues();
  for (let i = 0; i < data.length; i++) { if (data[i][0] === key) return data[i][1]; }
  return '';
}

function logAuditoria(usuario, email, rol, accion, detalle, folio, dispositivo, ubicacion) {
  ensureAuditoriaSheet().appendRow([nowStr(), usuario || '', email || '', rol || '', accion || '', detalle || '', folio || '', dispositivo || '', ubicacion || '']);
}

function loginUser(body) {
  ensurePasscodesConfig();
  const adminCode = getConfigValue('Passcode_Admin');
  const volanteCode = getConfigValue('Passcode_Volante');
  let rol = null;
  if (body.codigo && adminCode && body.codigo === adminCode) rol = 'Admin';
  else if (body.codigo && volanteCode && body.codigo === volanteCode) {
    logAuditoria(body.nombre, body.email, 'Volante', 'Login fallido', 'Código compartido de Volante retirado', '', body.userAgent, body.ubicacion);
    return { success: false, error: 'Los volantes ahora entran con su código personal de 4 dígitos (del 0010 al 0020). Toca “Cambiar perfil” y elige Volante.' };
  }

  if (!rol) {
    logAuditoria(body.nombre, body.email, 'Desconocido', 'Login fallido', 'Código de acceso incorrecto', '', body.userAgent, body.ubicacion);
    return { success: false, error: 'Código de acceso incorrecto' };
  }
  logAuditoria(body.nombre, body.email, rol, 'Login', 'Inicio de sesión', '', body.userAgent, body.ubicacion);
  return { success: true, rol: rol };
}

/* ================= FOLIO (contador con lock) ================= */

function nextFolio() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cfg = sh(SH_CONFIG);
    const map = headerMap(cfg);
    const data = cfg.getDataRange().getValues();
    let rowIdx = -1, counter = 0;
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] === 'Contador_Folio') { rowIdx = i + 1; counter = Number(data[i][1]) || 0; break; }
    }
    counter += 1;
    cfg.getRange(rowIdx, map['Valor']).setValue(counter);
    return 'JVM-' + ('0000' + counter).slice(-4);
  } finally {
    lock.releaseLock();
  }
}

/* ================= FOTOS EN DRIVE ================= */

function getPhotoFolder() {
  const cfg = sh(SH_CONFIG);
  const map = headerMap(cfg);
  const data = cfg.getDataRange().getValues();
  let rowIdx = -1, folderId = '', folderName = 'Fotos Mantencion JVM';
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === 'Drive_Folder_ID') { rowIdx = i + 1; folderId = data[i][1]; }
    if (data[i][0] === 'Drive_Folder_Name') { folderName = data[i][1] || folderName; }
  }
  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (err) { /* recrear abajo */ }
  }
  const folder = DriveApp.createFolder(folderName);
  cfg.getRange(rowIdx, map['Valor']).setValue(folder.getId());
  return folder;
}

function savePhoto(base64, mime, prefix) {
  if (!base64) return '';
  const folder = getPhotoFolder();
  const bytes = Utilities.base64Decode(base64);
  const blob = Utilities.newBlob(bytes, mime || 'image/jpeg', prefix + '_' + new Date().getTime() + '.jpg');
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}

/* ================= BITACORA ================= */

function nextLogId() {
  const b = sh(SH_BITACORA);
  const lastRow = b.getLastRow();
  return 'L-' + ('00000' + lastRow).slice(-5);
}

function addBitacoraEntry(folio, estadoAnterior, estadoNuevo, motivo, nota, areaDerivacion, fotoUrl, autor) {
  const b = sh(SH_BITACORA);
  b.appendRow([nextLogId(), folio, nowStr(), estadoAnterior || '', estadoNuevo || '', motivo || '',
               nota || '', areaDerivacion || '', fotoUrl || '', autor || '']);
}

/* ================= AGREGAR NUEVO REPORTE ================= */

function addReport(body) {
  const folio = nextFolio();
  const fotoUrl = body.foto_base64 ? savePhoto(body.foto_base64, body.foto_mime, folio + '_deteccion') : '';
  const ts = nowStr();
  const cl = sh(SH_CHECKLIST);
  cl.appendRow([
    folio, body.torre || '', body.piso !== undefined ? body.piso : '', body.categoria || 'OTROS',
    body.origen || '', body.grupo || '', 'Nuevo', body.detalle || '', '', '',
    ts, ts, '', fotoUrl, '', body.autor || '', body.notas || ''
  ]);
  const rowNum = cl.getLastRow();
  const col = headerMap(cl);
  setTextCell(cl, rowNum, col['Fecha_Deteccion'], ts);
  setTextCell(cl, rowNum, col['Fecha_Ultima_Actualizacion'], ts);
  const esInmediata = body.urgente || body.urgencia === 'Inmediata';
  if (esInmediata && col['Urgente']) cl.getRange(rowNum, col['Urgente']).setValue('Sí');
  if (body.gravedad && col['Gravedad']) cl.getRange(rowNum, col['Gravedad']).setValue(body.gravedad);
  if (body.importancia && col['Importancia']) cl.getRange(rowNum, col['Importancia']).setValue(body.importancia);
  if (body.urgencia && col['Urgencia']) cl.getRange(rowNum, col['Urgencia']).setValue(body.urgencia);
  // Reportes que vienen de otra app (importación): quién, cuándo y su id de origen (anti-duplicado)
  if (body.origen_id && col['Origen_Id']) setTextCell(cl, rowNum, col['Origen_Id'], body.origen_id);
  if (body.reportado_at && col['Reportado_At']) setTextCell(cl, rowNum, col['Reportado_At'], body.reportado_at);
  if (body.reportado_por && col['Reportado_Por']) cl.getRange(rowNum, col['Reportado_Por']).setValue(body.reportado_por);
  addBitacoraEntry(folio, '', 'Nuevo', body.origen_id ? 'Reporte importado' : 'Reporte inicial', body.detalle || '', '', fotoUrl, body.autor || '');
  try { alarmaCrear(folio, body); } catch (eAl) {}
  logAuditoria(body.usuario || body.autor, body.email, body.rol, 'Crear',
    (esInmediata ? '[URGENTE] ' : '') + (body.gravedad ? ('[' + body.gravedad + '/' + body.importancia + '/' + body.urgencia + '] ') : '') + (body.categoria || '') + (body.origen ? (' · ' + body.origen) : '') + ': ' + (body.detalle || ''),
    folio, body.userAgent, '');
  return { success: true, folio: folio, foto_url: fotoUrl };
}

/* ================= IMPORTAR REPORTES DE OTRAS APPS (formato "jdvm-reportes" v1) =================
 * Hoy llega desde la app de Limpieza: Administración carga el archivo, revisa y confirma.
 * - Anti-duplicado: columna "Origen_Id" = "<app>:<id_origen>". Importar dos veces no duplica.
 * - El reloj de Mantención parte al importar (Fecha_Deteccion = ahora); la hora original
 *   queda en "Reportado_At".
 * - Cada llamada procesa pocos reportes (el front los manda en tandas) y responde por reporte.
 */
const IMPORT_APPS = { limpieza: 'Limpieza' };
const IMPORT_MAX_POR_LLAMADA = 25;
const IMPORT_FOTO_MAX_B64 = 3500000;  // ~2.6 MB por foto
const IMPORT_CATEGORIAS_OK = ['LUCES', 'FILTRACIONES', 'PUERTAS', 'VENTANAS/VIDRIOS', 'ASCENSOR', 'BASUREROS', 'PISO ROTO',
  'ELÉCTRICA', 'PLAGAS/MAL OLOR', 'CARTEL S. EMERGENCIA', 'PINTURA', 'OTROS'];
const IMPORT_TORRES_OK = ['Torre A', 'Torre B', 'Torre C', 'Torre D', 'Común'];

function ensureImportColumns() {
  const cl = sh(SH_CHECKLIST);
  const headers = cl.getRange(1, 1, 1, cl.getLastColumn()).getValues()[0];
  ['Origen_Id', 'Reportado_At', 'Reportado_Por'].forEach(h => {
    if (headers.indexOf(h) === -1) { cl.getRange(1, cl.getLastColumn() + 1).setValue(h); headers.push(h); }
  });
}
function importFechaStr(iso) {
  const d = new Date(iso);
  if (!iso || isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}
function importValidar(r, catsOk) {
  if (!r || typeof r !== 'object') return { error: 'Reporte vacío o dañado' };
  const idO = cleanTxt(r.id_origen, 60);
  if (!idO || !/^[A-Za-z0-9._:\-]+$/.test(idO)) return { error: 'Falta el id del reporte (id_origen)' };
  const rep = importFechaStr(r.reportado_at);
  if (!rep) return { id: idO, error: 'La fecha del reporte no es válida (reportado_at)' };
  const por = r.reportado_por || {};
  const nombre = cleanTxt(por.nombre, 60), codigo = cleanTxt(por.codigo, 12);
  if (!nombre && !codigo) return { id: idO, error: 'Falta quién reportó (reportado_por)' };
  const u = r.ubicacion || {};
  let torre = cleanTxt(u.torre, 20);
  if (/^[ABCD]$/i.test(torre)) torre = 'Torre ' + torre.toUpperCase();
  if (IMPORT_TORRES_OK.indexOf(torre) === -1) return { id: idO, error: 'Lugar no válido: “' + torre + '” (se esperaba Torre A, B, C, D o Común)' };
  const pisoN = parseInt(u.piso, 10);
  const piso = isNaN(pisoN) || pisoN < -10 || pisoN > 60 ? 0 : pisoN;
  const origen = cleanTxt(u.zona || u.texto, 80);
  const catRaw = cleanTxt(r.categoria, 60);
  if (!catRaw) return { id: idO, error: 'Falta el tipo de falla (categoria)' };
  let categoria = catRaw, notaCat = '';
  if (catsOk.indexOf(catRaw) === -1) {
    categoria = 'OTROS';
    notaCat = 'Tipo original: ' + (cleanTxt(r.categoria_origen, 60) || catRaw);
  }
  let detalle = cleanTxt(r.detalle, 500);
  if (!detalle) detalle = 'Sin detalle (ver foto o ubicación)';
  // Fotos: hasta 2, solo imágenes, con tope de tamaño
  const fotos = [];
  const avisos = [];
  (Array.isArray(r.fotos) ? r.fotos : []).slice(0, 2).forEach((f, i) => {
    const mime = f && String(f.mime || '');
    const b64 = f && String(f.base64 || '');
    if (!/^image\/(jpeg|png|webp)$/.test(mime) || !b64) return;
    if (b64.length > IMPORT_FOTO_MAX_B64) { avisos.push('La foto ' + (i + 1) + ' era muy pesada y no se importó'); return; }
    fotos.push({ mime: mime, base64: b64 });
  });
  if (r.foto_no_disponible) avisos.push('La foto no estaba disponible en origen');
  // Contexto para la bitácora
  const partes = [];
  const ev = Array.isArray(r.eventos) ? r.eventos : [];
  const recibido = importFechaStr(r.recibido_at), derivado = importFechaStr(r.derivado_at);
  if (recibido) partes.push('Recibido en Limpieza ' + recibido);
  if (derivado) {
    const evD = ev.filter(e => e && e.tipo === 'derivado_mantencion')[0];
    partes.push('Derivado ' + derivado + (evD && evD.por ? ' por ' + cleanTxt(evD.por, 40) : ''));
  }
  const at = r.aviso_telefono;
  if (at && at.hecho) partes.push('Aviso telefónico' + (importFechaStr(at.hora) ? ' ' + importFechaStr(at.hora) : ': sí'));
  const nAdm = cleanTxt(r.nota_administracion, 300);
  if (nAdm) partes.push('Nota de Administración: ' + nAdm);
  if (notaCat) partes.push(notaCat);
  return {
    id: idO, error: '',
    data: {
      origenId: idO, reportadoAt: rep, torre: torre, piso: piso, origen: origen, categoria: categoria,
      detalle: detalle, urgente: !!r.urgente,
      autor: (cleanTxt(por.perfil, 20) || 'Limpieza') + (codigo ? ' ' + codigo : '') + (nombre ? ' · ' + nombre : ''),
      fotos: fotos, avisos: avisos, contexto: 'Reportado ' + rep + ' por ' + (nombre || codigo) + (partes.length ? ' · ' + partes.join(' · ') : '')
    }
  };
}
function importReportes(body) {
  if (!adminOk(body)) return { success: false, tipo: 'permiso', error: 'Sin permiso: entra con tu código de Administración (cierra sesión y vuelve a entrar).' };
  const lote = body.lote || {};
  if (lote.formato !== 'jdvm-reportes') return { success: false, error: 'Este archivo no es un lote de reportes (formato desconocido).' };
  if (Number(lote.version) !== 1) return { success: false, error: 'Este archivo es de la versión ' + lote.version + ' del formato y esta app solo conoce la 1. Actualiza la app de Mantención.' };
  const appKey = cleanTxt((lote.origen && lote.origen.app) || '', 30).toLowerCase();
  if (!IMPORT_APPS[appKey]) return { success: false, error: 'No se reconoce la app de origen: “' + appKey + '”.' };
  const reps = body.reportes;
  if (!Array.isArray(reps) || !reps.length) return { success: false, error: 'No hay reportes para importar.' };
  if (reps.length > IMPORT_MAX_POR_LLAMADA) return { success: false, error: 'Demasiados reportes en una sola llamada (máx. ' + IMPORT_MAX_POR_LLAMADA + ').' };
  // Derivación opcional al importar (debe ser un área válida de la lista de Derivaciones)
  let derivarA = cleanTxt(body.derivar_a, 60);
  if (derivarA) {
    const areas = sheetToObjects(sh(SH_DERIVACIONES)).map(x => cs(x.Nombre));
    if (derivarA !== DERIV_MANT && areas.indexOf(derivarA) === -1) return { success: false, error: 'El área de derivación “' + derivarA + '” no existe.' };
  }
  ensureImportColumns();
  // Las categorías que usa Limpieza (ASCENSOR, PLAGAS/MAL OLOR…) deben existir en esta planilla; si no, caerían en OTROS.
  const catSh = sh(SH_CATEGORIAS);
  const catEx = catSh.getRange(2, 1, Math.max(catSh.getLastRow() - 1, 0), 1).getValues().map(r => cs(r[0]));
  IMPORT_CATEGORIAS_OK.forEach(c => { if (catEx.indexOf(c) === -1) { catSh.appendRow([c]); catEx.push(c); } });
  const catsOk = sheetToObjects(sh(SH_CATEGORIAS)).map(x => cs(x.Nombre));
  const cl = sh(SH_CHECKLIST);
  const col = headerMap(cl);
  const cache = CacheService.getScriptCache();
  const existentes = {};
  const n = cl.getLastRow() - 1;
  if (n > 0) {
    const oi = cl.getRange(2, col['Origen_Id'], n, 1).getValues();
    const fo = cl.getRange(2, 1, n, 1).getValues();
    oi.forEach((v, i) => { if (cs(v[0])) existentes[cs(v[0])] = cs(fo[i][0]); });
  }
  const admin = body.usuario || 'Administración';
  const resultados = [];
  let nImp = 0, nDup = 0, nErr = 0;
  reps.forEach(raw => {
    const v = importValidar(raw, catsOk);
    if (v.error) { resultados.push({ id_origen: v.id || '', estado: 'error', error: v.error }); nErr++; return; }
    const d = v.data;
    const clave = appKey + ':' + d.origenId;
    if (existentes[clave]) { resultados.push({ id_origen: d.origenId, estado: 'duplicado', folio: existentes[clave] }); nDup++; return; }
    if (cache.get('imp_' + clave)) { resultados.push({ id_origen: d.origenId, estado: 'duplicado', folio: '' }); nDup++; return; }
    cache.put('imp_' + clave, '1', 600);   // evita doble envío simultáneo
    try {
      const foto0 = d.fotos[0];
      const res = addReport({
        torre: d.torre, piso: d.piso, categoria: d.categoria, origen: d.origen, grupo: '', detalle: d.detalle,
        autor: d.autor, usuario: admin, email: '', rol: 'Admin', userAgent: body.userAgent,
        urgente: d.urgente, urgencia: d.urgente ? 'Inmediata' : '',
        foto_base64: foto0 ? foto0.base64 : '', foto_mime: foto0 ? foto0.mime : '',
        origen_id: clave, reportado_at: d.reportadoAt, reportado_por: d.autor
      });
      existentes[clave] = res.folio;
      const avisos = d.avisos.slice();
      try {
        addBitacoraEntry(res.folio, '', 'Nuevo', 'Importado desde ' + IMPORT_APPS[appKey], d.contexto, '', '', admin);
        if (d.fotos[1]) {
          const u2 = savePhoto(d.fotos[1].base64, d.fotos[1].mime, res.folio + '_deteccion2');
          addBitacoraEntry(res.folio, 'Nuevo', 'Nuevo', 'Foto adicional', 'Segunda foto del reporte original', '', u2, admin);
        }
        if (derivarA) {
          transitionItem({ folio: res.folio, estado_nuevo: 'Derivado', area_derivacion: derivarA, motivo: 'Derivado al importar desde ' + IMPORT_APPS[appKey],
                           autor: admin, usuario: admin, rol: 'Admin', userAgent: body.userAgent });
        }
      } catch (e2) { avisos.push('Se creó la falla, pero un paso final falló: ' + String(e2).slice(0, 120)); }
      resultados.push({ id_origen: d.origenId, estado: 'importado', folio: res.folio, avisos: avisos });
      nImp++;
    } catch (e) {
      cache.remove('imp_' + clave);
      resultados.push({ id_origen: d.origenId, estado: 'error', error: 'No se pudo guardar: ' + String(e).slice(0, 140) });
      nErr++;
    }
  });
  logAuditoria(admin, body.email, 'Admin', 'Importar reportes',
    'Lote ' + cleanTxt(lote.lote_id, 40) + ' de ' + IMPORT_APPS[appKey] + ': ' + nImp + ' importados, ' + nDup + ' ya existían, ' + nErr + ' con error' + (derivarA ? ' · derivados a ' + derivarA : ''),
    '', body.userAgent, '');
  return { success: true, importados: nImp, duplicados: nDup, errores: nErr, resultados: resultados };
}

/* ================= TRANSICIÓN DE ESTADO ================= */

function transitionItem(body) {
  if (!body.folio) return { success: false, error: 'Falta folio' };
  const cl = sh(SH_CHECKLIST);
  const rowNum = findRowByFolio(cl, body.folio);
  if (rowNum === -1) return { success: false, error: 'Folio no encontrado: ' + body.folio };
  const col = headerMap(cl);
  const ts = nowStr();

  const estadoAnterior = cl.getRange(rowNum, col['Estado']).getValue();
  const estadoNuevo = body.estado_nuevo;

  let fotoUrl = '';
  if (body.foto_base64) {
    fotoUrl = savePhoto(body.foto_base64, body.foto_mime, body.folio + '_' + estKeySafe(estadoNuevo));
    if (estadoNuevo === 'Nuevo' && !cl.getRange(rowNum, col['Foto_Deteccion_URL']).getValue()) {
      cl.getRange(rowNum, col['Foto_Deteccion_URL']).setValue(fotoUrl);
    }
    if (estadoNuevo === 'Resuelto') {
      cl.getRange(rowNum, col['Foto_Resolucion_URL']).setValue(fotoUrl);
    }
  }

  cl.getRange(rowNum, col['Estado']).setValue(estadoNuevo);
  if (body.detalle !== undefined && body.detalle !== '') cl.getRange(rowNum, col['Detalle']).setValue(body.detalle);
  if (body.origen !== undefined) cl.getRange(rowNum, col['Origen']).setValue(body.origen);
  if (body.grupo !== undefined) cl.getRange(rowNum, col['Grupo']).setValue(body.grupo);
  if (body.area_derivacion !== undefined) cl.getRange(rowNum, col['Area_Derivacion']).setValue(body.area_derivacion);
  if (body.autor) cl.getRange(rowNum, col['Actualizado_Por']).setValue(body.autor);
  if (body.seguimiento && col['Seguimiento']) cl.getRange(rowNum, col['Seguimiento']).setValue('Sí');
  setTextCell(cl, rowNum, col['Fecha_Ultima_Actualizacion'], ts);

  if (estadoNuevo === 'Resuelto') {
    setTextCell(cl, rowNum, col['Fecha_Resolucion'], ts);
  } else if (estadoNuevo === 'Pendiente' || estadoNuevo === 'Nuevo' || estadoNuevo === 'Sin revisar') {
    cl.getRange(rowNum, col['Fecha_Resolucion']).setValue('');
  }

  addBitacoraEntry(body.folio, estadoAnterior, estadoNuevo, body.motivo || '', body.nota || '',
                    body.area_derivacion || '', fotoUrl, body.autor || '');
  try { if (cs(estadoAnterior) === 'Nuevo' && estadoNuevo !== 'Nuevo') alarmaAtender([body.folio], body.autor || body.usuario || 'Administración'); } catch (eAl) {}
  logAuditoria(body.usuario || body.autor, body.email, body.rol, 'Cambio de estado',
    estadoAnterior + ' → ' + estadoNuevo + (body.motivo ? (' (' + body.motivo + ')') : ''),
    body.folio, body.userAgent, '');

  return { success: true, folio: body.folio, foto_url: fotoUrl };
}

function estKeySafe(s) {
  return (s || '').toString().replace(/[^A-Za-z0-9]/g, '');
}

/* ================= EDICIÓN LIVIANA (sin cambio de estado) ================= */

function updateFields(body) {
  if (!body.folio) return { success: false, error: 'Falta folio' };
  const cl = sh(SH_CHECKLIST);
  const rowNum = findRowByFolio(cl, body.folio);
  if (rowNum === -1) return { success: false, error: 'Folio no encontrado: ' + body.folio };
  const col = headerMap(cl);
  const ts = nowStr();
  const estadoActual = cl.getRange(rowNum, col['Estado']).getValue();
  const categoriaAnterior = cl.getRange(rowNum, col['Categoria']).getValue();

  if (body.categoria !== undefined && body.categoria !== '') cl.getRange(rowNum, col['Categoria']).setValue(body.categoria);
  if (body.detalle !== undefined) cl.getRange(rowNum, col['Detalle']).setValue(body.detalle);
  if (body.origen !== undefined) cl.getRange(rowNum, col['Origen']).setValue(body.origen);
  if (body.grupo !== undefined) cl.getRange(rowNum, col['Grupo']).setValue(body.grupo);
  if (body.notas !== undefined) cl.getRange(rowNum, col['Notas']).setValue(body.notas);
  if (body.autor) cl.getRange(rowNum, col['Actualizado_Por']).setValue(body.autor);
  if (body.urgente !== undefined && col['Urgente']) {
    cl.getRange(rowNum, col['Urgente']).setValue(body.urgente ? 'Sí' : '');
    if (col['Urgencia']) {
      const urgActual = cl.getRange(rowNum, col['Urgencia']).getValue();
      if (body.urgente) cl.getRange(rowNum, col['Urgencia']).setValue('Inmediata');
      else if (urgActual === 'Inmediata') cl.getRange(rowNum, col['Urgencia']).setValue('');
    }
  }
  if (body.gravedad !== undefined && col['Gravedad']) cl.getRange(rowNum, col['Gravedad']).setValue(body.gravedad);
  if (body.importancia !== undefined && col['Importancia']) cl.getRange(rowNum, col['Importancia']).setValue(body.importancia);
  if (body.urgencia !== undefined && col['Urgencia']) {
    cl.getRange(rowNum, col['Urgencia']).setValue(body.urgencia);
    if (col['Urgente']) cl.getRange(rowNum, col['Urgente']).setValue(body.urgencia === 'Inmediata' ? 'Sí' : '');
  }
  if (body.seguimiento !== undefined && col['Seguimiento']) {
    cl.getRange(rowNum, col['Seguimiento']).setValue(body.seguimiento ? 'Sí' : '');
  }
  setTextCell(cl, rowNum, col['Fecha_Ultima_Actualizacion'], ts);

  if (body.soloUrgente) {
    const accion = body.urgente ? 'Marcar urgente' : 'Quitar urgente';
    addBitacoraEntry(body.folio, estadoActual, estadoActual, accion, '', '', '', body.autor || '');
    logAuditoria(body.usuario || body.autor, body.email, body.rol, accion, '', body.folio, body.userAgent, '');
  } else if (body.soloNiveles) {
    const det = 'Gravedad: ' + (body.gravedad || '—') + ' · Importancia: ' + (body.importancia || '—') + ' · Urgencia: ' + (body.urgencia || '—');
    addBitacoraEntry(body.folio, estadoActual, estadoActual, 'Cambio de niveles', det, '', '', body.autor || '');
    logAuditoria(body.usuario || body.autor, body.email, body.rol, 'Cambiar niveles', det, body.folio, body.userAgent, '');
  } else if (body.soloSeguimiento) {
    const accion = body.seguimiento ? 'Marcar seguimiento' : 'Quitar seguimiento';
    addBitacoraEntry(body.folio, estadoActual, estadoActual, accion, '', '', '', body.autor || '');
    logAuditoria(body.usuario || body.autor, body.email, body.rol, accion, '', body.folio, body.userAgent, '');
  } else {
    const cambioCategoria = body.categoriaCambio && body.categoria && body.categoria !== categoriaAnterior;
    const motivo = cambioCategoria ? ('Reasignado de "' + categoriaAnterior + '" a "' + body.categoria + '"') : 'Edición de datos';
    addBitacoraEntry(body.folio, estadoActual, estadoActual, motivo, body.notas || '', '', '', body.autor || '');
    logAuditoria(body.usuario || body.autor, body.email, body.rol, 'Editar',
      cambioCategoria ? motivo : 'Edición de datos del ítem', body.folio, body.userAgent, '');
  }

  return { success: true, folio: body.folio };
}

/* ================= AGREGAR FOTO POSTERIOR (sin cambiar estado) ================= */

function addPhoto(body) {
  if (!body.folio) return { success: false, error: 'Falta folio' };
  if (!body.foto_base64) return { success: false, error: 'Falta la foto' };
  const cl = sh(SH_CHECKLIST);
  const rowNum = findRowByFolio(cl, body.folio);
  if (rowNum === -1) return { success: false, error: 'Folio no encontrado: ' + body.folio };
  const col = headerMap(cl);
  const ts = nowStr();
  const estadoActual = cl.getRange(rowNum, col['Estado']).getValue();

  const fotoUrl = savePhoto(body.foto_base64, body.foto_mime, body.folio + '_extra');
  if (body.autor) cl.getRange(rowNum, col['Actualizado_Por']).setValue(body.autor);
  setTextCell(cl, rowNum, col['Fecha_Ultima_Actualizacion'], ts);

  addBitacoraEntry(body.folio, estadoActual, estadoActual, 'Foto agregada', body.nota || '', '', fotoUrl, body.autor || '');
  logAuditoria(body.usuario || body.autor, body.email, body.rol, 'Agregar foto', body.nota || '', body.folio, body.userAgent, '');

  return { success: true, folio: body.folio, foto_url: fotoUrl };
}

/* ================= ELIMINAR ================= */

function deleteItem(body) {
  if (!body.folio) return { success: false, error: 'Falta folio' };
  const cl = sh(SH_CHECKLIST);
  const rowNum = findRowByFolio(cl, body.folio);
  if (rowNum === -1) return { success: false, error: 'Folio no encontrado: ' + body.folio };

  const col = headerMap(cl);
  const rowVals = cl.getRange(rowNum, 1, 1, cl.getLastColumn()).getValues()[0];
  const snapshot = 'Torre:' + rowVals[col['Torre'] - 1] + ' Piso:' + rowVals[col['Piso'] - 1] +
    ' Categoria:' + rowVals[col['Categoria'] - 1] + ' Origen:' + rowVals[col['Origen'] - 1] +
    ' Estado:' + rowVals[col['Estado'] - 1] + ' Detalle:' + rowVals[col['Detalle'] - 1];

  cl.deleteRow(rowNum);

  const b = sh(SH_BITACORA);
  const data = b.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][1]) === String(body.folio)) b.deleteRow(i + 1);
  }

  logAuditoria(body.usuario || body.autor, body.email, body.rol, 'Eliminar', snapshot, body.folio, body.userAgent, '');

  return { success: true };
}

/* ================= AGREGAR VALOR A CONFIG (categoria / derivacion / motivo) ================= */

function addConfigValue(body) {
  const tipo = body.tipo;
  if (tipo === 'categoria') {
    sh(SH_CATEGORIAS).appendRow([body.valor]);
  } else if (tipo === 'derivacion') {
    sh(SH_DERIVACIONES).appendRow([body.valor]);
  } else if (tipo === 'motivo') {
    sh(SH_MOTIVOS).appendRow([body.transicion, body.valor]);
  } else if (tipo === 'ubicacion') {
    ensureUbicacionesSheet().appendRow([body.valor]);
  } else {
    return { success: false, error: 'Tipo de config no reconocido: ' + tipo };
  }
  logAuditoria(body.usuario, body.email, body.rol, 'Config', 'Agregó ' + tipo + ': ' + body.valor, '', body.userAgent, '');
  return { success: true };
}

/* ================= AUTO-ESCALAMIENTO POR INACTIVIDAD ================= */
/**
 * Revisa periódicamente el checklist:
 * - Ítems "Nuevo" sin ninguna gestión durante 2 horas → se marcan como Urgente (🚨),
 *   sin cambiar de estado, para que se note que están "sin atención".
 * - Ítems "Pendiente" sin ninguna gestión durante 3 horas → vuelven a "Sin revisar"
 *   y quedan marcados Urgente también, para que se re-confirmen.
 * Deja registro en Bitácora y Auditoría en ambos casos.
 *
 * ESTA FUNCIÓN NO SE EJECUTA SOLA: hay que instalarle un disparador una sola vez.
 * En el editor de Apps Script, en el menú de funciones (arriba) selecciona
 * "crearTriggerAutoRevertir" y presiona ▶ Ejecutar (autoriza permisos si te los pide).
 * Con eso queda revisando cada 30 minutos, para siempre — no hay que repetirlo,
 * incluso si ya lo habías ejecutado antes con la versión anterior de esta función.
 */
function checkAutoEscalarInactivos() {
  ensureUrgenteColumn();
  ensureSeguimientoColumn();
  const cl = sh(SH_CHECKLIST);
  const col = headerMap(cl);
  const data = cl.getDataRange().getValues();
  const ahora = new Date();
  const DOS_HORAS_MS = 2 * 60 * 60 * 1000;
  const TRES_HORAS_MS = 3 * 60 * 60 * 1000;

  for (let i = 1; i < data.length; i++) {
    const folio = data[i][col['Folio'] - 1];
    if (!folio) continue;
    const estado = data[i][col['Estado'] - 1];
    if (estado !== 'Nuevo' && estado !== 'Pendiente') continue;

    const fuaRaw = data[i][col['Fecha_Ultima_Actualizacion'] - 1];
    if (!fuaRaw) continue;
    const fua = (Object.prototype.toString.call(fuaRaw) === '[object Date]')
      ? fuaRaw : new Date(String(fuaRaw).replace(' ', 'T'));
    if (isNaN(fua.getTime())) continue;
    const transcurrido = ahora.getTime() - fua.getTime();
    const rowNum = i + 1;

    if (estado === 'Nuevo' && transcurrido >= DOS_HORAS_MS) {
      const yaUrgente = data[i][col['Urgente'] - 1] === 'Sí';
      if (!yaUrgente) {
        cl.getRange(rowNum, col['Urgente']).setValue('Sí');
        addBitacoraEntry(folio, 'Nuevo', 'Nuevo', 'Auto-marcado urgente', 'Sin gestión durante 2 horas', '', '', 'Sistema');
        logAuditoria('Sistema', '', 'Sistema', 'Auto-marcado urgente', 'Reporte nuevo sin atención en 2 horas', folio, '', '');
      }
    } else if (estado === 'Pendiente' && transcurrido >= TRES_HORAS_MS) {
      const ts = nowStr();
      cl.getRange(rowNum, col['Estado']).setValue('Sin revisar');
      cl.getRange(rowNum, col['Urgente']).setValue('Sí');
      setTextCell(cl, rowNum, col['Fecha_Ultima_Actualizacion'], ts);
      addBitacoraEntry(folio, 'Pendiente', 'Sin revisar', 'Reversión automática', 'Sin gestión durante 3 horas', '', '', 'Sistema');
      logAuditoria('Sistema', '', 'Sistema', 'Reversión automática', 'Pendiente sin gestión en 3 horas, vuelve a Sin revisar', folio, '', '');
    }
  }
}

function crearTriggerAutoRevertir() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'checkAutoRevertirResueltos' || fn === 'checkAutoEscalarInactivos') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkAutoEscalarInactivos').timeBased().everyMinutes(30).create();
}


/* =====================================================================
 * ENCARGADO DE MANTENCIÓN (v5.5)
 * En esta app quedan tres perfiles: Administración, Volante y Encargado de
 * mantención. El personal de Limpieza y su Supervisora usan su propia app.
 *
 * El Encargado de mantención entra con un código personal de 4 dígitos
 * (0001–0060) que Administración asigna en la hoja "Personal"
 * (Codigo | Nombre | Activo | Perfil = "Mantención") o desde la app.
 * Ve "Mi pauta de hoy": las fallas activas que le tocan, por prioridad, y
 * puede empezarlas (En proceso) y resolverlas con foto.
 * Qué fallas le tocan: hoja "Mant_Reglas" (áreas de derivación que le llegan)
 * + columna "Asignado_Mant" del Checklist (Sí = siempre, No = nunca; lo
 * manual manda sobre la regla) + la derivación directa "Encargado de mantención".
 * Las hojas de la versión anterior (Espacios, Asignaciones, Aseo_Tareas,
 * Cumplimiento) ya no se usan: puedes dejarlas o borrarlas.
 * ===================================================================== */

const SH_PERSONAL = 'Personal';
const STAFF_MAX_CODIGO = 60;
const SH_MANT_REGLAS = 'Mant_Reglas';
const PERFIL_MANT = 'Mantención';
const PERFIL_VOL = 'Volante';          // v5.11: volantes entran con su código personal 0010–0020
const VOL_MIN = 10, VOL_MAX = 20;
function esPerfilVol(v) { return cs(v).toLowerCase() === 'volante'; }
function esCodigoVol(n) { return n >= VOL_MIN && n <= VOL_MAX; }
const MANT_AREAS_DEFAULT = ['Eléctrico', 'Gasfitería', 'Cerrajería', 'Pintura', 'Jardinería'];
const MANT_ESTADOS_ACTIVOS = ['Nuevo', 'Pendiente', 'Derivado', 'En proceso'];
const DERIV_MANT = 'Encargado de mantención';   // siempre visible para el Encargado de mantención
const DERIV_DIRECTAS = [DERIV_MANT];
const DERIV_OPS = 'Operaciones (servicio técnico)';   // la usa el volante para “Derivada a Operaciones”

function esPerfilMant(v) { const t = cs(v).toLowerCase(); return t === 'mantención' || t === 'mantencion'; }
function pad4(v) {
  const s = String(v == null ? '' : v).replace(/\D/g, '');
  return s ? ('0000' + s).slice(-4) : '';
}
function cs(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}
function cleanTxt(v, max) { return String(v == null ? '' : v).replace(/[<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, max); }
function hoyStr() { return nowStr().slice(0, 10); }

function ensureStaffSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  function make(name, headers, textCols) {
    let s = ss.getSheetByName(name);
    if (s) return { sheet: s, created: false };
    s = ss.insertSheet(name);
    s.appendRow(headers);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    textCols.forEach(c => s.getRange(2, c, s.getMaxRows() - 1, 1).setNumberFormat('@'));
    return { sheet: s, created: true };
  }
  const p = make(SH_PERSONAL, ['Codigo', 'Nombre', 'Activo', 'Perfil'], [1, 2, 4]);
  if (p.created) {
    const rows = [];
    for (let i = 1; i <= STAFF_MAX_CODIGO; i++) rows.push([pad4(i), '', 'Sí', esCodigoVol(i) ? PERFIL_VOL : PERFIL_MANT]);
    p.sheet.getRange(2, 1, rows.length, 4).setValues(rows);
  } else {
    const ph = p.sheet.getRange(1, 1, 1, Math.max(p.sheet.getLastColumn(), 4)).getValues()[0];
    if (cs(ph[3]) !== 'Perfil') {
      p.sheet.getRange(1, 4).setValue('Perfil').setFontWeight('bold');
      p.sheet.getRange(2, 4, Math.max(p.sheet.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    }
  }
  try {
    const cache = CacheService.getScriptCache();
    if (!cache.get('vol_perfil_v1')) {
      const ps = p.sheet, nn = ps.getLastRow();
      if (nn >= 2) {
        const dat = ps.getRange(2, 1, nn - 1, 4).getValues();
        dat.forEach(function (r, i) {
          const num = parseInt(pad4(r[0]), 10);
          if (esCodigoVol(num) && !cs(r[1]) && !esPerfilVol(r[3])) ps.getRange(i + 2, 4).setNumberFormat('@').setValue(PERFIL_VOL);
        });
      }
      cache.put('vol_perfil_v1', '1', 21600);
    }
  } catch (e) {}
  const mr = make(SH_MANT_REGLAS, ['Area'], [1]);
  if (mr.created) {
    mr.sheet.getRange(2, 1, MANT_AREAS_DEFAULT.length, 1).setNumberFormat('@').setValues(MANT_AREAS_DEFAULT.map(a => [a]));
  }
  ensureDerivacionesDirectas();
  const cl = sh(SH_CHECKLIST);
  const headers = cl.getRange(1, 1, 1, cl.getLastColumn()).getValues()[0];
  if (headers.indexOf('Reportado_Por') === -1) cl.getRange(1, cl.getLastColumn() + 1).setValue('Reportado_Por');
  if (headers.indexOf('Asignado_Mant') === -1) {
    const lc = headers.indexOf('Reportado_Por') === -1 ? cl.getLastColumn() + 2 : cl.getLastColumn() + 1;
    cl.getRange(1, lc).setValue('Asignado_Mant');
  }
}

function staffRows(name) {
  const s = sh(name);
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, s.getLastColumn()).getValues();
}

// { '0001': { codigo, nombre, activo, mant } } — mant = true solo si el perfil de ese código es Mantención
function staffPersonas() {
  const out = {};
  staffRows(SH_PERSONAL).forEach(r => {
    const c = pad4(r[0]);
    if (c) out[c] = { codigo: c, nombre: cs(r[1]), activo: cs(r[2]) !== 'No', mant: esPerfilMant(r[3]), vol: esPerfilVol(r[3]) && esCodigoVol(parseInt(c, 10)) };
  });
  return out;
}

function staffAuth(codigo, perfiles) {
  perfiles = perfiles || [PERFIL_MANT];
  const raw = String(codigo == null ? '' : codigo).trim();
  const n = parseInt(raw, 10);
  if (!/^\d{4}$/.test(raw) || n < 1 || n > STAFF_MAX_CODIGO) {
    return { ok: false, tipo: 'no_existe', error: 'Ese código no existe. Revisa que sean 4 dígitos.' };
  }
  const p = staffPersonas()[raw];
  if (!p || !p.nombre) return { ok: false, tipo: 'sin_asignar', error: 'Ese código todavía no está asignado a nadie. Pídele el tuyo a Administración.' };
  const perf = p.vol ? PERFIL_VOL : (p.mant ? PERFIL_MANT : '');
  if (!perf || perfiles.indexOf(perf) === -1) {
    const msg = perf === PERFIL_VOL ? 'Ese código es de Volante, no de Mantención. Toca “Cambiar perfil” y entra por Volante.'
      : perf === PERFIL_MANT ? 'Ese código es de Mantención, no de Volante. Toca “Cambiar perfil” y entra por Encargado de mantención.'
      : 'Ese código no es de Mantención ni de Volante. El personal de Limpieza entra por la app de Limpieza.';
    return { ok: false, tipo: 'perfil', error: msg };
  }
  if (!p.activo) return { ok: false, tipo: 'apagado', error: 'Ese código está apagado. Habla con Administración.' };
  return { ok: true, codigo: raw, nombre: p.nombre, perfil: perf };
}

function adminOk(body) {
  ensurePasscodesConfig();
  const adm = getConfigValue('Passcode_Admin');
  return !!(adm && body.admin_codigo && String(body.admin_codigo) === String(adm));
}

function handleMant(action, body) {
  ensureStaffSheets();
  switch (action) {
    case 'mantLogin': return mantLogin(body);
    case 'mantHome': return mantHome(body);
    case 'mantEmpezar': return mantEmpezar(body);
    case 'mantResolver': return mantResolver(body);
    case 'mantReportar': return mantReportar(body);
    case 'mantDetalle': return mantDetalle(body);
    case 'mantComentar': return mantComentar(body);
    case 'mantSinFalla': return mantSinFalla(body);
    case 'mantNovedad': return mantNovedad(body);
    case 'mantVolHome': return mantVolHome(body);
    case 'mantVolDetalle': return mantVolDetalle(body);
    case 'mantVolReportar': return mantReportar(body, true);
    case 'mantVolNota': return mantVolNota(body);
    case 'mantVolEstado': return mantVolEstado(body);
    case 'mantAlarmaList': return mantAlarmaList(body);
    case 'mantAlarmaAck': return mantAlarmaAck(body);
    case 'mantAdminGet': return mantAdminGet(body);
    case 'mantAdminSave': return mantAdminSave(body);
    case 'mantAdminList': return mantAdminList(body);
    case 'mantPlanEnviar': return mantPlanEnviar(body);
    case 'mantBatchEstado': return mantBatchEstado(body);
    case 'mantBatchUrgente': return mantBatchUrgente(body);
    case 'mantPlanQuitar': return mantPlanQuitar(body);
    case 'mantPlanList': return mantPlanList(body);
    case 'mantAdminSavePersonal': return mantAdminSavePersonal(body);
  }
  return { success: false, error: 'Acción no reconocida: ' + action };
}

function mantLogin(body) {
  const a = staffAuth(body.codigo, [PERFIL_MANT, PERFIL_VOL]);
  if (!a.ok) {
    logAuditoria('Personal ' + (body.codigo || '?'), '', 'Personal', 'Login fallido', a.tipo, '', body.userAgent, '');
    return { success: false, error: a.error, tipo: a.tipo };
  }
  logAuditoria(a.nombre + ' (' + a.perfil + ' ' + a.codigo + ')', '', a.perfil, 'Login', 'Inicio de sesión de ' + a.perfil.toLowerCase(), '', body.userAgent, '');
  return { success: true, codigo: a.codigo, nombre: a.nombre, perfil: a.perfil };
}

/* ---------- Administración: encargados y códigos ---------- */

function mantAdminList(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const personas = staffPersonas();
  const personal = [];
  for (let i = 1; i <= STAFF_MAX_CODIGO; i++) {
    const c = pad4(i), p = personas[c];
    if (p && p.vol) personal.push({ codigo: c, nombre: p.nombre, activo: p.activo, perfil: PERFIL_VOL });
    else if (p && p.mant) personal.push({ codigo: c, nombre: p.nombre, activo: p.activo, perfil: PERFIL_MANT });
    else personal.push({ codigo: c, nombre: '', activo: true, perfil: esCodigoVol(i) ? PERFIL_VOL : PERFIL_MANT });
  }
  return { success: true, personal: personal };
}

function mantAdminSavePersonal(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const items = {};
  (body.items || []).forEach(it => { const c = pad4(it.codigo); if (c) items[c] = it; });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const s = sh(SH_PERSONAL);
    const n = s.getLastRow();
    if (n < 2) return { success: false, error: 'La hoja Personal está vacía' };
    const data = s.getRange(2, 1, n - 1, 4).getValues();
    const out = data.map(r => {
      const it = items[pad4(r[0])], prev = [cs(r[1]), cs(r[2]) || 'Sí', cs(r[3])];
      if (!it) return prev;
      const nombre = cleanTxt(it.nombre, 60);
      const num = parseInt(pad4(r[0]), 10), enRango = esCodigoVol(num);
      const eraMant = esPerfilMant(r[3]), eraVol = esPerfilVol(r[3]);
      // un código que era de otro perfil y queda sin nombre no se toca (la lista no lo muestra)
      if (!nombre && !eraMant && !eraVol) return prev;
      // 0010–0020 son de Volante; un encargado que ya tenía uno de esos códigos lo conserva mientras se le marque como Mantención
      const perfil = enRango ? ((eraMant && cs(r[1]) && it.perfil === PERFIL_MANT) ? PERFIL_MANT : PERFIL_VOL) : ((nombre || eraMant) ? PERFIL_MANT : '');
      return [nombre, it.activo === false ? 'No' : 'Sí', perfil];
    });
    s.getRange(2, 2, out.length, 3).setNumberFormat('@').setValues(out);
  } finally { lock.releaseLock(); }
  logAuditoria(body.usuario || 'Admin', body.email, 'Admin', 'Mantención: encargados y códigos', 'Se actualizaron los nombres y códigos del equipo de mantención', '', body.userAgent, '');
  return { success: true };
}

const MANT_SUG = [
  [/^gas$/, 2, 2, 2], [/incendio|extintor|alarma|detector/, 2, 2, 1], [/generador|bomba|caldera/, 2, 2, 1],
  [/desag[uü]e|alcantarill|canaleta|bajada/, 2, 1, 1], [/baranda|pasamano/, 2, 1, 1], [/barrera|control de acceso|tag/, 1, 2, 1],
  [/ventilaci|extracci|shaft|ducto/, 1, 1, 0], [/piscina|gimnasio|m[aá]quina|grieta|fisura|reja|cierre/, 1, 1, 0],
  [/riego|se[ñn]al[eé]tica|mobiliario|medidor/, 0, 0, 0],
  [/filtr|fuga|gotera/, 2, 2, 1], [/el[eé]ctric|cortocirc|tablero/, 2, 2, 1], [/ascens/, 2, 2, 1], [/emerg|cartel/, 1, 2, 1],
  [/c[aá]mar|seguridad|citof|port[oó]n/, 1, 2, 1], [/techo|cielo/, 1, 1, 1], [/monitor/, 1, 2, 1], [/juego/, 1, 1, 1], [/basurero/, 1, 1, 1],
  [/jard|pasto|quincho/, 0, 0, 0], [/bodega/, 0, 0, 0], [/luz|luces|ilumin/, 0, 1, 0], [/puert|manilla|cerradura|ventan|vidrio/, 1, 1, 0],
  [/pintur|sucied|limpi|aseo|piso|suelo|baldos/, 0, 0, 0]
];
const NIV_G = ['Leve', 'Moderada', 'Grave'], NIV_I = ['Baja', 'Media', 'Alta'], NIV_U = ['Programable', 'Pronto', 'Inmediata'];
// Misma regla que usa la app para Prioridad (Gravedad + Importancia + 2×Urgencia).
function mantPrioridad(it) {
  const c = cs(it.Categoria).toLowerCase(), o = cs(it.Origen).toLowerCase();
  let g = 1, imp = 1, u = 0;
  for (let i = 0; i < MANT_SUG.length; i++) { if (MANT_SUG[i][0].test(c)) { g = MANT_SUG[i][1]; imp = MANT_SUG[i][2]; u = MANT_SUG[i][3]; break; } }
  const zonaCritica = /pasillo|escalera|shaft/.test(o);
  const zonaComun = zonaCritica || /ascensor|acceso|piscina|gimnasio|sal[oó]n|quincho|conserj|lavander|ba[ñn]o/.test(o) || cs(it.Torre) === 'Común';
  if (zonaComun) imp = Math.min(2, imp + 1);
  if (zonaCritica && /luz|luces|ilumin|emerg|cartel/.test(c)) { g = Math.max(g, 1); u = Math.max(u, 1); }
  const urgente = cs(it.Urgente) === 'Sí';
  const gi = NIV_G.indexOf(cs(it.Gravedad)), ii = NIV_I.indexOf(cs(it.Importancia)), ui = NIV_U.indexOf(cs(it.Urgencia));
  if (gi > -1) g = gi; if (ii > -1) imp = ii;
  if (urgente) u = 2; else if (ui > -1 && ui !== 2) u = ui;
  if (/ascens/.test(c) && /fuera de servicio|detenid|no funciona|atrapad|no sube|no baja/i.test(cs(it.Detalle))) u = 2;
  const G = g + 1, I = imp + 1, U = u + 1, score = G + I + 2 * U;
  if (U === 3 && (G + I) >= 4) return 'critica';
  if (U === 3) return 'alta';
  if (score >= 11) return 'critica';
  if (score >= 9) return 'alta';
  if (score >= 6) return 'media';
  return 'baja';
}
const MANT_PRI_ORD = { critica: 0, alta: 1, media: 2, baja: 3 };

function mantReglas() { return staffRows(SH_MANT_REGLAS).map(r => cs(r[0])).filter(Boolean); }
// Urgente (marcada a mano o por el sistema) o de prioridad crítica: no le llega a nadie hasta que Administración la envíe.
function mantEsUrgente(it) { return cs(it.Urgente) === 'Sí' || mantPrioridad(it) === 'critica'; }
function mantVisible(it, reglas) {
  const m = cs(it.Asignado_Mant);
  if (m === 'No') return false;
  if (m === 'Sí') return true;
  if (mantEsUrgente(it) && cs(it.Estado) !== 'En proceso') return false;   // sin enviar → solo Administración
  const area = cs(it.Area_Derivacion);
  if (area === DERIV_MANT) return true;
  return !!area && reglas.indexOf(area) > -1;
}
function mantDias(it) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(cs(it.Fecha_Deteccion));
  if (!m) return 0;
  const h = /^(\d{4})-(\d{2})-(\d{2})/.exec(hoyStr());
  return Math.max(0, Math.round((new Date(+h[1], +h[2] - 1, +h[3]) - new Date(+m[1], +m[2] - 1, +m[3])) / 86400000));
}
function mantOut(it) {
  return {
    folio: cs(it.Folio), torre: cs(it.Torre), piso: cs(it.Piso), origen: cs(it.Origen), categoria: cs(it.Categoria), detalle: cs(it.Detalle),
    estado: cs(it.Estado), area: cs(it.Area_Derivacion), prioridad: mantPrioridad(it), urgente: cs(it.Urgente) === 'Sí',
    fecha: cs(it.Fecha_Deteccion), dias: mantDias(it), foto: cs(it.Foto_Deteccion_URL), fotoRes: cs(it.Foto_Resolucion_URL), manual: cs(it.Asignado_Mant),
    por: cs(it.Reportado_Por), plan_fecha: cs(it.Plan_Fecha), plan_nota: cs(it.Plan_Nota)
  };
}
function mantCmp(a, b) {
  return (MANT_PRI_ORD[a.prioridad] - MANT_PRI_ORD[b.prioridad]) || ((b.urgente ? 1 : 0) - (a.urgente ? 1 : 0)) || (b.dias - a.dias);
}

function mantCmpPlan(hoy) {
  return (a, b) => {
    const pa = (a.plan_fecha && a.plan_fecha <= hoy) ? 0 : 1, pb = (b.plan_fecha && b.plan_fecha <= hoy) ? 0 : 1;
    return (pa - pb) || mantCmp(a, b);
  };
}

/* ---------- Planes de trabajo (v5.14): Administración programa un grupo de fallas para el encargado ---------- */
const SH_MANT_PLANES = 'Mant_Planes';
const MANT_PLAN_HEADERS = ['Id', 'Fecha_Hora', 'Titulo', 'Tipo', 'Fecha_Objetivo', 'Cantidad', 'Folios', 'Nota', 'Creado_Por', 'Quitado', 'Destino'];
function ensurePlanesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH_MANT_PLANES);
  if (s) {
    const hd = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), 1)).getValues()[0];
    if (hd.indexOf('Destino') === -1) s.getRange(1, s.getLastColumn() + 1).setValue('Destino').setFontWeight('bold');
    return s;
  }
  s = ss.insertSheet(SH_MANT_PLANES);
  s.appendRow(MANT_PLAN_HEADERS);
  s.setFrozenRows(1);
  s.getRange(1, 1, 1, MANT_PLAN_HEADERS.length).setFontWeight('bold');
  [1, 5, 7].forEach(c => s.getRange(2, c, s.getMaxRows() - 1, 1).setNumberFormat('@'));
  return s;
}
function ensureChecklistCols(names) {
  const cl = sh(SH_CHECKLIST);
  let col = headerMap(cl);
  names.forEach(n => {
    if (!col[n]) {
      const c = cl.getLastColumn() + 1;
      cl.getRange(1, c).setValue(n);
      if (n !== 'Asignado_Mant') cl.getRange(2, c, Math.max(cl.getMaxRows() - 1, 1), 1).setNumberFormat('@');
      col = headerMap(cl);
    }
  });
  return col;
}
function mantPlanTxt(v, max) { return cs(v).replace(/[<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, max); }
// escribe una columna completa de una sola vez (más rápido que celda por celda)
function mantPlanSetCol(cl, c, n, fn) {
  if (n < 1) return;
  const rng = cl.getRange(2, c, n, 1);
  const vals = rng.getValues();
  let changed = false;
  for (let r = 0; r < n; r++) { const nv = fn(r, vals[r][0]); if (nv !== undefined && String(nv) !== String(vals[r][0])) { vals[r][0] = nv; changed = true; } }
  if (changed) rng.setNumberFormat('@').setValues(vals);
}
function mantPlanEnviar(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  let folios = (Array.isArray(body.folios) ? body.folios : []).map(cs).filter(Boolean);
  folios = folios.filter((f, i) => folios.indexOf(f) === i);
  if (!folios.length) return { success: false, error: 'Elige al menos una falla.' };
  if (folios.length > 150) return { success: false, error: 'Un plan puede tener hasta 150 fallas. Divídelo por torre o por tipo.' };
  const fecha = cs(body.fecha);
  if (fecha && !/^\d{4}-\d{2}-\d{2}$/.test(fecha)) return { success: false, error: 'La fecha no es válida.' };
  if (fecha && fecha < hoyStr()) return { success: false, error: 'La fecha no puede ser anterior a hoy.' };
  const destArr = (Array.isArray(body.destino) ? body.destino : (body.destino ? [body.destino] : ['mant'])).map(cs);
  const aMant = destArr.indexOf('mant') > -1, aVol = destArr.indexOf('vol') > -1;
  if (!aMant && !aVol) return { success: false, error: 'Elige a quién se envía: encargado de mantención, volantes o ambos.' };
  const destTxt = aMant && aVol ? 'Mantención y Volantes' : aMant ? 'Mantención' : 'Volantes';
  const titulo = mantPlanTxt(body.titulo, 80) || 'Plan de trabajo';
  const tipo = mantPlanTxt(body.tipo, 60), nota = mantPlanTxt(body.nota, 300);
  const cache = CacheService.getScriptCache(), cid = cs(body.cid).slice(0, 60), ckey = cid ? ('plan_' + cid) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (ckey && cache.get(ckey)) return { success: true, ya: true, plan_id: cache.get(ckey), enviadas: 0, omitidas: 0 };
    const cl = sh(SH_CHECKLIST), col = ensureChecklistCols(['Asignado_Mant', 'Plan_Fecha', 'Plan_Nota', 'Enviada_Vol']);
    const n = Math.max(cl.getLastRow() - 1, 0);
    const ids = n ? cl.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const ests = n ? cl.getRange(2, col['Estado'], n, 1).getValues().map(r => cs(r[0])) : [];
    const ok = {}, estOf = {};
    let enviadas = [], omitidas = 0;
    folios.forEach(f => {
      const i = ids.indexOf(f);
      if (i > -1 && MANT_ESTADOS_ACTIVOS.indexOf(ests[i]) > -1) { ok[f] = 1; estOf[f] = ests[i]; enviadas.push(f); } else omitidas++;
    });
    if (!enviadas.length) return { success: false, error: 'Esas fallas ya no están activas (se cerraron o no existen).' };
    if (aMant) mantPlanSetCol(cl, col['Asignado_Mant'], n, r => ok[ids[r]] ? 'Sí' : undefined);
    if (aVol) mantPlanSetCol(cl, col['Enviada_Vol'], n, r => ok[ids[r]] ? 'Sí' : undefined);
    mantPlanSetCol(cl, col['Plan_Fecha'], n, r => ok[ids[r]] ? fecha : undefined);
    mantPlanSetCol(cl, col['Plan_Nota'], n, r => ok[ids[r]] ? nota : undefined);
    const ps = ensurePlanesSheet();
    const pid = 'PL-' + String(Math.max(ps.getLastRow(), 1)).padStart(3, '0');
    const quien = cs(body.usuario) || 'Administración';
    ps.appendRow([pid, nowStr(), titulo, tipo, fecha, enviadas.length, enviadas.join(','), nota, quien, '', (aMant ? 'mant' : '') + (aMant && aVol ? ',' : '') + (aVol ? 'vol' : '')]);
    const txt = titulo + (fecha ? ' · para el ' + fecha.slice(8, 10) + '/' + fecha.slice(5, 7) : '') + (nota ? ' · ' + nota : '');
    enviadas.forEach(f => addBitacoraEntry(f, estOf[f], estOf[f], aMant ? 'Programado para Mantención' + (aVol ? ' y Volantes' : '') : 'Enviado a Volantes', txt, '', '', quien));
    logAuditoria(quien, cs(body.email), 'Admin', 'Mantención: plan', titulo + ' → ' + destTxt + ' · ' + enviadas.length + ' falla' + (enviadas.length === 1 ? '' : 's') + (fecha ? ' · para ' + fecha : ''), '', cs(body.userAgent), '');
    if (ckey) cache.put(ckey, pid, 21600);
    return { success: true, plan_id: pid, enviadas: enviadas.length, omitidas: omitidas, destino: destTxt };
  } finally { lock.releaseLock(); }
}
function mantPlanQuitar(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const pid = cs(body.plan_id);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ps = ensurePlanesSheet(), pcol = headerMap(ps);
    const pr = sheetToObjects(ps);
    const idx = pr.findIndex(x => cs(x.Id) === pid);
    if (idx < 0) return { success: false, error: 'No encontré ese plan.' };
    if (cs(pr[idx].Quitado) === 'Sí') return { success: true, quitadas: 0, ya: true };
    const fol = cs(pr[idx].Folios).split(',').map(cs).filter(Boolean);
    const dest = cs(pr[idx].Destino) || 'mant', qMant = dest.indexOf('mant') > -1, qVol = dest.indexOf('vol') > -1;
    const cl = sh(SH_CHECKLIST), col = ensureChecklistCols(['Asignado_Mant', 'Plan_Fecha', 'Plan_Nota', 'Enviada_Vol']);
    const n = Math.max(cl.getLastRow() - 1, 0);
    const ids = n ? cl.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const ests = n ? cl.getRange(2, col['Estado'], n, 1).getValues().map(r => cs(r[0])) : [];
    const mine = {}; let k = 0;
    fol.forEach(f => { const i = ids.indexOf(f); if (i > -1 && MANT_ESTADOS_ACTIVOS.indexOf(ests[i]) > -1) { mine[f] = ests[i]; k++; } });
    if (qMant) mantPlanSetCol(cl, col['Asignado_Mant'], n, r => mine[ids[r]] ? '' : undefined);
    if (qVol) mantPlanSetCol(cl, col['Enviada_Vol'], n, r => mine[ids[r]] ? '' : undefined);
    mantPlanSetCol(cl, col['Plan_Fecha'], n, r => mine[ids[r]] ? '' : undefined);
    mantPlanSetCol(cl, col['Plan_Nota'], n, r => mine[ids[r]] ? '' : undefined);
    ps.getRange(idx + 2, pcol['Quitado']).setNumberFormat('@').setValue('Sí');
    const quien = cs(body.usuario) || 'Administración';
    Object.keys(mine).forEach(f => addBitacoraEntry(f, mine[f], mine[f], 'Plan quitado de Mantención', cs(pr[idx].Titulo), '', '', quien));
    logAuditoria(quien, cs(body.email), 'Admin', 'Mantención: plan quitado', cs(pr[idx].Titulo) + ' · ' + k + ' falla' + (k === 1 ? '' : 's'), '', cs(body.userAgent), '');
    return { success: true, quitadas: k };
  } finally { lock.releaseLock(); }
}
function mantPlanesResumen(items) {
  const ps = ensurePlanesSheet();
  const estOf = {};
  items.forEach(it => { estOf[cs(it.Folio)] = cs(it.Estado); });
  return sheetToObjects(ps).filter(x => cs(x.Id)).reverse().slice(0, 15).map(x => {
    const fol = cs(x.Folios).split(',').map(cs).filter(Boolean);
    const abiertas = fol.filter(f => MANT_ESTADOS_ACTIVOS.indexOf(estOf[f] || '') > -1).length;
    return { id: cs(x.Id), cuando: cs(x.Fecha_Hora), titulo: cs(x.Titulo), tipo: cs(x.Tipo), fecha: cs(x.Fecha_Objetivo), total: fol.length,
      abiertas: abiertas, hechas: fol.length - abiertas, nota: cs(x.Nota), por: cs(x.Creado_Por), quitado: cs(x.Quitado) === 'Sí', destino: cs(x.Destino) || 'mant' };
  });
}
const MANT_BATCH_ESTADOS = ['Pendiente', 'Derivado', 'En proceso', 'Resuelto', 'Descartado'];
// Cambia el estado de varias fallas de una vez (hasta 100 por llamada; el front envía por tandas).
function mantBatchEstado(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  let folios = (Array.isArray(body.folios) ? body.folios : []).map(cs).filter(Boolean);
  folios = folios.filter((f, i) => folios.indexOf(f) === i);
  if (!folios.length) return { success: false, error: 'Elige al menos una falla.' };
  if (folios.length > 100) return { success: false, error: 'Máximo 100 fallas por tanda.' };
  const nuevo = cs(body.estado_nuevo);
  if (MANT_BATCH_ESTADOS.indexOf(nuevo) === -1) return { success: false, error: 'Estado no permitido para cambios por lote.' };
  const motivo = mantPlanTxt(body.motivo, 120), nota = mantPlanTxt(body.nota, 300);
  const area = cs(body.area_derivacion);
  if ((nuevo === 'Resuelto' || nuevo === 'Descartado') && !motivo) return { success: false, error: 'Indica un motivo para cerrar estas fallas.' };
  if (nuevo === 'Derivado') {
    const validas = sheetToObjects(sh(SH_DERIVACIONES)).map(r => cs(r.Nombre));
    if (!area || validas.indexOf(area) === -1) return { success: false, error: 'Elige un área de derivación válida.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const cl = sh(SH_CHECKLIST), col = headerMap(cl), ts = nowStr();
    const n = Math.max(cl.getLastRow() - 1, 0);
    const ids = n ? cl.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const ests = n ? cl.getRange(2, col['Estado'], n, 1).getValues().map(r => cs(r[0])) : [];
    const ars = (nuevo === 'Derivado' && col['Area_Derivacion'] && n) ? cl.getRange(2, col['Area_Derivacion'], n, 1).getValues().map(r => cs(r[0])) : [];
    const was = {}; let omitidas = 0;
    folios.forEach(f => { const i = ids.indexOf(f); if (i > -1 && (ests[i] !== nuevo || (nuevo === 'Derivado' && ars[i] !== area))) was[f] = ests[i]; else omitidas++; });
    const cambiadas = Object.keys(was);
    if (!cambiadas.length) return { success: true, cambiadas: 0, omitidas: omitidas };
    const quien = cs(body.usuario) || 'Administración';
    mantPlanSetCol(cl, col['Estado'], n, r => was[ids[r]] !== undefined ? nuevo : undefined);
    mantPlanSetCol(cl, col['Fecha_Ultima_Actualizacion'], n, r => was[ids[r]] !== undefined ? ts : undefined);
    mantPlanSetCol(cl, col['Actualizado_Por'], n, r => was[ids[r]] !== undefined ? quien : undefined);
    if (nuevo === 'Derivado') mantPlanSetCol(cl, col['Area_Derivacion'], n, r => was[ids[r]] !== undefined ? area : undefined);
    if (nuevo === 'Resuelto') mantPlanSetCol(cl, col['Fecha_Resolucion'], n, r => was[ids[r]] !== undefined ? ts : undefined);
    else if (nuevo === 'Pendiente') mantPlanSetCol(cl, col['Fecha_Resolucion'], n, r => was[ids[r]] !== undefined ? '' : undefined);
    cambiadas.forEach(f => addBitacoraEntry(f, was[f], nuevo, motivo || 'Cambio por lote', nota, nuevo === 'Derivado' ? area : '', '', quien));
    const salen = cambiadas.filter(f => was[f] === 'Nuevo');
    if (salen.length) { try { alarmaAtender(salen, quien); } catch (eAl) {} }
    logAuditoria(quien, cs(body.email), 'Admin', 'Cambio de estado por lote', cambiadas.length + ' falla' + (cambiadas.length === 1 ? '' : 's') + ' → ' + nuevo + (area && nuevo === 'Derivado' ? ' (' + area + ')' : '') + (motivo ? ' · ' + motivo : ''), '', cs(body.userAgent), '');
    return { success: true, cambiadas: cambiadas.length, omitidas: omitidas };
  } finally { lock.releaseLock(); }
}
// Marca o quita "Urgente" en varias fallas de una vez.
function mantBatchUrgente(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  let folios = (Array.isArray(body.folios) ? body.folios : []).map(cs).filter(Boolean);
  folios = folios.filter((f, i) => folios.indexOf(f) === i);
  if (!folios.length) return { success: false, error: 'Elige al menos una falla.' };
  if (folios.length > 100) return { success: false, error: 'Máximo 100 fallas por tanda.' };
  const urg = !!body.urgente;
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const cl = sh(SH_CHECKLIST), col = ensureChecklistCols(['Urgente', 'Urgencia']), ts = nowStr();
    const n = Math.max(cl.getLastRow() - 1, 0);
    const ids = n ? cl.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const ests = n ? cl.getRange(2, col['Estado'], n, 1).getValues().map(r => cs(r[0])) : [];
    const urgs = n ? cl.getRange(2, col['Urgente'], n, 1).getValues().map(r => cs(r[0])) : [];
    const mine = {}; let omitidas = 0;
    folios.forEach(f => { const i = ids.indexOf(f); if (i > -1 && (urgs[i] === 'Sí') !== urg) mine[f] = ests[i]; else omitidas++; });
    const lista = Object.keys(mine);
    if (!lista.length) return { success: true, cambiadas: 0, omitidas: omitidas };
    const quien = cs(body.usuario) || 'Administración';
    mantPlanSetCol(cl, col['Urgente'], n, r => mine[ids[r]] !== undefined ? (urg ? 'Sí' : '') : undefined);
    mantPlanSetCol(cl, col['Urgencia'], n, (r, cur) => mine[ids[r]] === undefined ? undefined : (urg ? 'Inmediata' : (cs(cur) === 'Inmediata' ? '' : undefined)));
    mantPlanSetCol(cl, col['Fecha_Ultima_Actualizacion'], n, r => mine[ids[r]] !== undefined ? ts : undefined);
    lista.forEach(f => addBitacoraEntry(f, mine[f], mine[f], urg ? 'Marcar urgente' : 'Quitar urgente', 'Cambio por lote', '', '', quien));
    logAuditoria(quien, cs(body.email), 'Admin', urg ? 'Marcar urgente por lote' : 'Quitar urgente por lote', lista.length + ' falla' + (lista.length === 1 ? '' : 's'), '', cs(body.userAgent), '');
    return { success: true, cambiadas: lista.length, omitidas: omitidas };
  } finally { lock.releaseLock(); }
}

function mantPlanList(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  return { success: true, planes: mantPlanesResumen(sheetToObjects(sh(SH_CHECKLIST))) };
}

function mantHome(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const reglas = mantReglas(), hoy = hoyStr();
  const items = sheetToObjects(sh(SH_CHECKLIST));
  const pendientes = items.filter(it => MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1 && mantVisible(it, reglas)).map(mantOut).sort(mantCmpPlan(hoy));
  const tag = 'Mantención ' + a.codigo;
  const hechas = items.filter(it => cs(it.Estado) === 'Resuelto' && cs(it.Fecha_Resolucion).slice(0, 10) === hoy && cs(it.Actualizado_Por).indexOf(tag) === 0)
    .map(it => Object.assign(mantOut(it), { hora: cs(it.Fecha_Resolucion).slice(11, 16) })).sort((x, y) => y.hora.localeCompare(x.hora));
  return { success: true, codigo: a.codigo, nombre: a.nombre, hoy: hoy, pendientes: pendientes, hechas: hechas,
    mis: mantMisReportes(items, a), catalogo: mantCatalogo(items), nov: mantNovedadesHoy(a) };
}

function mantFindVisible(a, folio) {
  const reglas = mantReglas();
  const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === String(folio))[0];
  if (!it) return { error: 'No encontré esa falla' };
  if (!mantVisible(it, reglas)) return { error: 'Esa falla ya no está en tu pauta' };
  return { item: it };
}

function mantEmpezar(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const f = mantFindVisible(a, body.folio);
    if (f.error) return { success: false, error: f.error };
    const est = cs(f.item.Estado);
    if (est === 'En proceso') return { success: true, folio: cs(body.folio), ya: true };
    if (MANT_ESTADOS_ACTIVOS.indexOf(est) === -1) return { success: false, error: 'Esa falla ya está cerrada (' + est + ')' };
    return transitionItem({ folio: body.folio, estado_nuevo: 'En proceso', motivo: 'Inicia trabajo', nota: '',
      autor: 'Mantención ' + a.codigo + ' · ' + a.nombre, usuario: a.nombre, email: '', rol: 'Mantención', userAgent: body.userAgent });
  } finally { lock.releaseLock(); }
}

function mantResolver(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const fe = mantFotoError(body.foto_base64, true);
  if (fe) return { success: false, error: fe };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const f = mantFindVisible(a, body.folio);
    if (f.error) return { success: false, error: f.error };
    const est = cs(f.item.Estado);
    if (est === 'Resuelto') return { success: true, folio: cs(body.folio), ya: true };
    if (MANT_ESTADOS_ACTIVOS.indexOf(est) === -1) return { success: false, error: 'Esa falla ya está cerrada (' + est + ')' };
    return transitionItem({ folio: body.folio, estado_nuevo: 'Resuelto', motivo: 'Trabajo terminado', nota: cleanTxt(body.nota, 300),
      foto_base64: body.foto_base64, foto_mime: body.foto_mime,
      autor: 'Mantención ' + a.codigo + ' · ' + a.nombre, usuario: a.nombre, email: '', rol: 'Mantención', userAgent: body.userAgent });
  } finally { lock.releaseLock(); }
}

/* ---------- v5.7: ficha de una falla (descripción completa y fotos) ---------- */
function mantFotoGrande(u) { return String(u || '').replace(/([?&]sz=)w\d+/, '$1w1600'); }

function mantDetalle(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const folio = cleanTxt(body.folio, 30);
  const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === folio)[0];
  if (!it) return { success: false, error: 'No encontré esa falla' };
  const tag = 'Mantención ' + a.codigo;
  const enPauta = mantVisible(it, mantReglas()) && MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1;
  const suya = cs(it.Reportado_Por).indexOf(tag) === 0;
  const cerroEl = cs(it.Estado) === 'Resuelto' && cs(it.Actualizado_Por).indexOf(tag) === 0;
  if (!enPauta && !suya && !cerroEl) return { success: false, error: 'Esa falla ya no está en tu pauta' };

  const fotos = [], vistas = {};
  const addFoto = function (url, etiqueta, fecha, autor) {
    url = cs(url);
    if (!url || vistas[url]) return;
    vistas[url] = 1;
    fotos.push({ url: url, grande: mantFotoGrande(url), etiqueta: etiqueta, fecha: cs(fecha), autor: cs(autor) });
  };
  addFoto(it.Foto_Deteccion_URL, 'Foto del reporte', it.Fecha_Deteccion, it.Reportado_Por);
  // La bitácora se escribe en orden: la última fila es lo más reciente (así no se pierde el orden dentro del mismo minuto).
  const hist = sheetToObjects(sh(SH_BITACORA)).filter(b => cs(b.Folio) === folio).reverse().slice(0, 40);
  hist.slice().reverse().forEach(b => {
    if (cs(b.Foto_URL)) addFoto(b.Foto_URL, cs(b.Estado_Nuevo) === 'Resuelto' ? 'Foto de resolución' : 'Foto del seguimiento', b.Fecha_Hora, b.Autor);
  });
  addFoto(it.Foto_Resolucion_URL, 'Foto de resolución', it.Fecha_Resolucion, it.Actualizado_Por);

  const o = mantOut(it);
  o.detalle = cs(it.Detalle).replace(/[<>]/g, '').trim().slice(0, 1500);   // descripción completa, respetando los saltos de línea
  o.fecha = cs(it.Fecha_Deteccion);
  o.fecha_res = cs(it.Fecha_Resolucion);
  o.por = cs(it.Reportado_Por);
  o.suya = suya;
  o.enPauta = enPauta;
  o.puedeComentar = (enPauta || suya) && MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1;
  delete o.foto; delete o.fotoRes;
  return { success: true, item: o, fotos: fotos };
}

/* ---------- v5.8: foto de respaldo, comentarios, “sin falla”, novedades y trabajo ya realizado ---------- */
const SH_MANT_NOV = 'Mant_Novedades';
const MANT_NOV_HEADERS = ['Fecha_Hora', 'Codigo', 'Encargado', 'Tipo', 'Folio', 'Lugar', 'Texto', 'Motivo', 'Foto_URL', 'Cid'];
const MANT_MOTIVOS = ['Falta repuesto o material', 'Necesita proveedor externo', 'No pude acceder', 'Necesito apoyo', 'Avance o recomendación'];

// Valida la foto que llega (formato real de imagen y tamaño). obligatoria=true: debe venir y no ser un archivo vacío.
function mantFotoError(b64, obligatoria) {
  const t = String(b64 || '');
  if (!t) return obligatoria ? 'La foto de respaldo es obligatoria' : '';
  if (t.length > IMPORT_FOTO_MAX_B64) return 'La foto es demasiado grande. Toma otra.';
  if (!/^(\/9j\/|iVBOR|UklGR)/.test(t)) return 'Ese archivo no parece una foto. Toma otra.';
  if (obligatoria && t.length < 1500) return 'La foto no es válida. Toma otra.';
  return '';
}
function mantMime(m) { return /^image\/(jpeg|png|webp)$/.test(String(m || '')) ? m : 'image/jpeg'; }

function ensureNovedadesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH_MANT_NOV);
  if (s) return s;
  s = ss.insertSheet(SH_MANT_NOV);
  s.appendRow(MANT_NOV_HEADERS);
  s.setFrozenRows(1);
  s.getRange(1, 1, 1, MANT_NOV_HEADERS.length).setFontWeight('bold');
  [2, 5, 10].forEach(c => s.getRange(2, c, s.getMaxRows() - 1, 1).setNumberFormat('@'));
  return s;
}
function mantNovedadAdd(a, tipo, folio, lugar, texto, motivo, fotoUrl, cid) {
  const s = ensureNovedadesSheet();
  s.appendRow([nowStr(), a.codigo, a.nombre, tipo, folio || '', lugar || '', texto || '', motivo || '', fotoUrl || '', cid || '']);
}
function mantNovedadObj(r) {
  return { fecha: cs(r.Fecha_Hora), codigo: cs(r.Codigo), encargado: cs(r.Encargado), tipo: cs(r.Tipo), folio: cs(r.Folio), lugar: cs(r.Lugar),
    texto: cs(r.Texto), motivo: cs(r.Motivo), foto: cs(r.Foto_URL) };
}
function mantNovedadesHoy(a) {
  try {
    const hoy = hoyStr();
    return sheetToObjects(ensureNovedadesSheet()).filter(r => cs(r.Codigo) === a.codigo && cs(r.Fecha_Hora).slice(0, 10) === hoy)
      .reverse().slice(0, 30).map(mantNovedadObj);
  } catch (e) { return []; }
}
function mantNovedadesAdmin() {
  try { return sheetToObjects(ensureNovedadesSheet()).reverse().slice(0, 60).map(mantNovedadObj); } catch (e) { return []; }
}
// ¿Esta falla la puede tocar este encargado? (en su pauta, o la reportó él y sigue abierta)
function mantAcceso(a, it) {
  const activa = MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1;
  const enPauta = activa && mantVisible(it, mantReglas());
  const suya = cs(it.Reportado_Por).indexOf('Mantención ' + a.codigo) === 0;
  return { activa: activa, enPauta: enPauta, suya: suya, ok: activa && (enPauta || suya) };
}

// Comentario o aviso sobre una falla (no cambia el estado; queda en el historial que ve Administración).
function mantComentar(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const folio = cleanTxt(body.folio, 30);
  const texto = cleanTxt(body.texto, 300);
  const motivo = MANT_MOTIVOS.indexOf(cleanTxt(body.motivo, 60)) > -1 ? cleanTxt(body.motivo, 60) : '';
  if (!motivo && texto.length < 3) return { success: false, error: 'Escribe el comentario o elige un motivo.' };
  const fe = mantFotoError(body.foto_base64, false);
  if (fe) return { success: false, error: fe };
  const cid = cleanTxt(body.cid, 60);
  const cache = CacheService.getScriptCache();
  const ckey = cid ? ('mcom_' + a.codigo + '_' + cid) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (ckey && cache.get(ckey)) return { success: true, folio: folio, ya: true };
    const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === folio)[0];
    if (!it) return { success: false, error: 'No encontré esa falla' };
    const ac = mantAcceso(a, it);
    if (!ac.ok) return { success: false, error: ac.activa ? 'Esa falla ya no está en tu pauta' : 'Esa falla ya está cerrada (' + cs(it.Estado) + ')' };
    const foto = body.foto_base64 ? savePhoto(body.foto_base64, mantMime(body.foto_mime), folio + '_comentario') : '';
    const est = cs(it.Estado), quien = 'Mantención ' + a.codigo + ' · ' + a.nombre;
    addBitacoraEntry(folio, est, est, motivo ? 'Aviso de Mantención: ' + motivo : 'Comentario de Mantención', texto, '', foto, quien);
    mantNovedadAdd(a, motivo ? 'Aviso' : 'Comentario', folio, [cs(it.Torre), cs(it.Origen)].filter(Boolean).join(' · '), texto, motivo, foto, cid);
    if (ckey) cache.put(ckey, '1', 21600);
    return { success: true, folio: folio };
  } finally { lock.releaseLock(); }
}

// El encargado fue al lugar y no encontró la falla: se cierra con foto del lugar y la explicación.
function mantSinFalla(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const texto = cleanTxt(body.texto, 300);
  if (texto.length < 3) return { success: false, error: 'Cuenta qué revisaste y por qué no hay falla.' };
  const fe = mantFotoError(body.foto_base64, true);
  if (fe) return { success: false, error: fe };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const f = mantFindVisible(a, body.folio);
    if (f.error) return { success: false, error: f.error };
    const est = cs(f.item.Estado);
    if (est === 'Resuelto') return { success: true, folio: cs(body.folio), ya: true };
    if (MANT_ESTADOS_ACTIVOS.indexOf(est) === -1) return { success: false, error: 'Esa falla ya está cerrada (' + est + ')' };
    const quien = 'Mantención ' + a.codigo + ' · ' + a.nombre;
    const res = transitionItem({ folio: body.folio, estado_nuevo: 'Resuelto', motivo: 'Sin falla encontrada', nota: texto,
      foto_base64: body.foto_base64, foto_mime: mantMime(body.foto_mime),
      autor: quien, usuario: a.nombre, email: '', rol: 'Mantención', userAgent: body.userAgent });
    if (res && res.success !== false) {
      let fotoUrl = '';
      try { const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === cs(body.folio))[0]; fotoUrl = cs(it && it.Foto_Resolucion_URL); } catch (e) {}
      mantNovedadAdd(a, 'Sin falla', cs(body.folio), [cs(f.item.Torre), cs(f.item.Origen)].filter(Boolean).join(' · '), texto, '', fotoUrl, '');
    }
    return res;
  } finally { lock.releaseLock(); }
}

// Aviso suelto para Administración: una ronda sin novedades o una novedad que no es una falla.
function mantNovedad(body) {
  const a = staffAuth(body.codigo);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const tipo = cleanTxt(body.tipo, 30);
  if (['Ronda sin novedades', 'Novedad'].indexOf(tipo) === -1) return { success: false, error: 'Tipo de aviso no válido.' };
  const torre = cleanTxt(body.torre, 20);
  if (torre && MANT_REP_TORRES.indexOf(torre) === -1) return { success: false, error: 'Torre no válida.' };
  const lugar = [torre, cleanTxt(body.lugar, 80)].filter(Boolean).join(' · ');
  const texto = cleanTxt(body.texto, 400);
  if (tipo === 'Ronda sin novedades' && !cleanTxt(body.lugar, 80)) return { success: false, error: 'Indica dónde hiciste la ronda.' };
  if (tipo === 'Novedad' && texto.length < 3) return { success: false, error: 'Escribe la novedad.' };
  const fe = mantFotoError(body.foto_base64, false);
  if (fe) return { success: false, error: fe };
  const cid = cleanTxt(body.cid, 60);
  const cache = CacheService.getScriptCache();
  const ckey = cid ? ('mnov_' + a.codigo + '_' + cid) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (ckey && cache.get(ckey)) return { success: true, ya: true };
    const foto = body.foto_base64 ? savePhoto(body.foto_base64, mantMime(body.foto_mime), 'novedad_' + a.codigo) : '';
    mantNovedadAdd(a, tipo, '', lugar, texto, '', foto, cid);
    if (ckey) cache.put(ckey, '1', 21600);
    return { success: true };
  } finally { lock.releaseLock(); }
}

/* ---------- v5.6: el encargado también reporta fallas ---------- */
const MANT_REP_TORRES = ['Torre A', 'Torre B', 'Torre C', 'Torre D', 'Común'];

// Tipos de falla y zonas para el formulario del encargado (los 6 tipos más usados primero).
// Tipos de falla que se suman a la lista (de Limpieza y los que el encargado necesita en terreno).
const MANT_CATS_EXTRA = ['ASCENSOR', 'PLAGAS/MAL OLOR', 'PORTÓN/BARRERA VEHICULAR', 'CITOFONÍA/INTERCOM', 'CONTROL DE ACCESO/TAG',
  'BOMBAS DE AGUA', 'CALDERAS', 'GAS', 'CORTE DE LUZ/TABLERO', 'GENERADOR', 'EXTINTORES/RED CONTRA INCENDIO', 'ALARMA/DETECTORES',
  'VENTILACIÓN/EXTRACCIÓN', 'CANALETAS/BAJADAS DE AGUA', 'TECHO/CIELO', 'GRIETAS/FISURAS', 'DESAGÜE/ALCANTARILLADO', 'PISCINA',
  'GIMNASIO/MÁQUINAS', 'RIEGO', 'SEÑALÉTICA', 'MOBILIARIO', 'REJAS/CIERRES', 'BARANDAS/PASAMANOS', 'MEDIDORES', 'SHAFT/DUCTO BASURA'];
function mantCatalogo(items) {
  const legacy = 'FUGAS/FILTRACIONES';
  try { ensureFugaCategoria(); ensureUbicacionesSheet(); } catch (e) {}
  let cats = sheetToObjects(sh(SH_CATEGORIAS)).map(r => cs(r.Nombre)).filter(c => c && c !== legacy);
  if (cats.indexOf(CATEGORIA_FUGA) === -1) cats.unshift(CATEGORIA_FUGA);
  // Tipos que ya usa Limpieza y que el encargado también necesita (se agregan a la lista si faltan).
  MANT_CATS_EXTRA.forEach(c => { if (cats.indexOf(c) === -1) { try { sh(SH_CATEGORIAS).appendRow([c]); } catch (e) {} cats.push(c); } });
  const cnt = {};
  items.forEach(it => {
    const c = cs(it.Categoria), e = cs(it.Estado);
    if (!c || c === legacy || e === 'OK' || e === 'Sin revisar') return;
    cnt[c] = (cnt[c] || 0) + 1;
  });
  const top = Object.keys(cnt).filter(c => cats.indexOf(c) > -1).sort((x, y) => cnt[y] - cnt[x]).slice(0, 6);
  if (top.indexOf(CATEGORIA_FUGA) === -1) { if (top.length >= 6) top[5] = CATEGORIA_FUGA; else top.push(CATEGORIA_FUGA); }
  for (let i = 0; i < cats.length && top.length < 6; i++) { if (top.indexOf(cats[i]) === -1 && cats[i] !== 'OTROS') top.push(cats[i]); }
  let zonas = [];
  try { zonas = sheetToObjects(sh(SH_UBICACIONES)).map(r => cs(r.Nombre)).filter(Boolean); } catch (e) { zonas = []; }
  return { categorias: cats, top: top, zonas: zonas };
}

// Fallas que reportó este encargado (últimos 45 días, las más recientes primero).
function mantMisReportes(items, a, prefijo) {
  const tag = (prefijo || 'Mantención') + ' ' + a.codigo;
  const hoy = hoyStr();
  return items.filter(it => cs(it.Reportado_Por).indexOf(tag) === 0)
    .map(it => ({ folio: cs(it.Folio), torre: cs(it.Torre), piso: cs(it.Piso), origen: cs(it.Origen), categoria: cs(it.Categoria),
      detalle: cs(it.Detalle), estado: cs(it.Estado), area: cs(it.Area_Derivacion), urgente: cs(it.Urgente) === 'Sí',
      fecha: cs(it.Fecha_Deteccion), dias: mantDias(it), foto: cs(it.Foto_Deteccion_URL), fotoRes: cs(it.Foto_Resolucion_URL) }))
    .filter(r => r.dias <= 45)
    .sort((x, y) => y.fecha.localeCompare(x.fecha) || y.folio.localeCompare(x.folio)).slice(0, 30);
}

function mantReportar(body, esVol) {
  const a = staffAuth(body.codigo, [esVol ? PERFIL_VOL : PERFIL_MANT]);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const pf = esVol ? PERFIL_VOL : 'Mantención';
  const torre = cleanTxt(body.torre, 20);
  if (MANT_REP_TORRES.indexOf(torre) === -1) return { success: false, error: 'Elige la torre o “Común”.' };
  let piso = parseInt(body.piso, 10); if (isNaN(piso)) piso = 0; piso = Math.max(-5, Math.min(40, piso));
  const origen = cleanTxt(body.origen, 80);
  if (!origen) return { success: false, error: 'Indica el lugar de la falla.' };
  let detalle = cleanTxt(body.detalle, 500);
  const hayFoto = !!body.foto_base64;
  const hecha = !esVol && (body.hecha === true || body.hecha === 'true');
  if (hecha && detalle.length < 3) return { success: false, error: 'Cuenta qué arreglaste.' };
  if (!detalle && !hayFoto) return { success: false, error: 'Agrega una foto o escribe un detalle.' };
  const fe = mantFotoError(body.foto_base64, hecha);
  if (fe) return { success: false, error: fe };
  const mime = /^image\/(jpeg|png|webp)$/.test(String(body.foto_mime || '')) ? body.foto_mime : 'image/jpeg';
  const pedida = cleanTxt(body.categoria, 60);
  if (!pedida) return { success: false, error: 'Elige el tipo de falla.' };
  try { ensureFugaCategoria(); } catch (e) {}
  const lista = sheetToObjects(sh(SH_CATEGORIAS)).map(r => cs(r.Nombre)).filter(Boolean);
  let categoria = lista.filter(c => c.toLowerCase() === pedida.toLowerCase())[0];
  if (!categoria) {
    const ex = MANT_CATS_EXTRA.filter(c => c.toLowerCase() === pedida.toLowerCase())[0];
    if (ex) { try { sh(SH_CATEGORIAS).appendRow([ex]); } catch (eC) {} categoria = ex; }
  }
  if (!categoria) { categoria = 'OTROS'; detalle = ('Tipo indicado: ' + pedida + (detalle ? '. ' + detalle : '')).slice(0, 500); }
  if (esVol) {
    // Volante: filtraciones y ascensores en cualquier lugar; el resto solo en espacios comunes (no dentro de un departamento).
    const libre = /filtr|ascens/i.test(categoria);
    if (!libre && /^depto/i.test(origen)) return { success: false, error: 'Dentro de un departamento los volantes solo reportan filtraciones.' };
  }
  const urgente = !hecha && (body.urgente === true || body.urgente === 'true');
  const cid = cleanTxt(body.cid, 60);
  const cache = CacheService.getScriptCache();
  const ckey = cid ? ('mrep_' + a.codigo + '_' + cid) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (ckey) { const prev = cache.get(ckey); if (prev) return { success: true, folio: prev, ya: true }; }
    ensureImportColumns();
    const quien = pf + ' ' + a.codigo + ' · ' + a.nombre;
    const res = addReport({
      torre: torre, piso: piso, categoria: categoria, origen: origen, grupo: '', detalle: detalle,
      urgente: urgente, urgencia: urgente ? 'Inmediata' : '',
      foto_base64: (hayFoto && !hecha) ? body.foto_base64 : '', foto_mime: mime,
      autor: quien, usuario: a.nombre, email: '', rol: pf, reportado_por: quien, userAgent: body.userAgent, sin_alarma: hecha
    });
    if (ckey && res && res.folio) cache.put(ckey, res.folio, 21600);
    if (hecha && res && res.folio) {
      // Trabajo ya hecho: queda registrado y cerrado en el acto, con la foto como respaldo.
      const cierre = transitionItem({ folio: res.folio, estado_nuevo: 'Resuelto', motivo: 'Trabajo realizado sin reporte previo', nota: detalle.slice(0, 300),
        foto_base64: body.foto_base64, foto_mime: mime, autor: quien, usuario: a.nombre, email: '', rol: 'Mantención', userAgent: body.userAgent });
      return { success: true, folio: res.folio, cerrada: !!(cierre && cierre.success !== false) };
    }
    return { success: true, folio: res.folio, foto_url: res.foto_url || '' };
  } finally { lock.releaseLock(); }
}


/* ================= v5.11 · FALLAS MACRO, ALARMA Y VISTA DEL VOLANTE ================= */
// Fallas "macro": las que afectan la operación o la seguridad (filtraciones, ascensores, bombas, piscina, máquinas, etc.).
const MANT_MACRO_RE = /filtr|fuga|gotera|ascens|bomba|caldera|generador|piscina|gimnasio|m[aá]quina|port[oó]n|barrera|tablero|corte de luz|cortocirc|^gas$|extintor|incendio|alarma|detector|ventilaci|extracci|desag[uü]e|alcantarill/i;
function mantMacro(it) {
  return MANT_MACRO_RE.test(cs(it.Categoria)) || mantPrioridad(it) === 'critica';
}
function mantTipoAlarma(it) {
  const c = cs(it.Categoria).toLowerCase();
  if (/filtr|fuga|gotera/.test(c)) return 'Filtración';
  if (/ascens/.test(c)) return mantPrioridad(it) === 'critica' ? 'Ascensor fuera de servicio' : 'Ascensor';
  if (/piscina/.test(c)) return 'Piscina';
  if (/gimnasio|m[aá]quina/.test(c)) return 'Máquinas / gimnasio';
  if (/bomba|caldera|generador/.test(c)) return 'Equipo crítico';
  return 'Falla mayor';
}

const SH_MANT_ALARMAS = 'Mant_Alarmas';
const MANT_ALARMA_HEADERS = ['Folio', 'Fecha_Hora', 'Tipo', 'Lugar', 'Resumen', 'Reportado_Por', 'Estado', 'Enterado_Por', 'Enterado_At'];
function ensureAlarmasSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH_MANT_ALARMAS);
  if (s) return s;
  s = ss.insertSheet(SH_MANT_ALARMAS);
  s.appendRow(MANT_ALARMA_HEADERS);
  s.setFrozenRows(1);
  s.getRange(1, 1, 1, MANT_ALARMA_HEADERS.length).setFontWeight('bold');
  [1, 2, 8, 9].forEach(c => s.getRange(2, c, s.getMaxRows() - 1, 1).setNumberFormat('@'));
  return s;
}
function alarmaLugar(torre, piso, origen) {
  const t = cs(torre), o = cs(origen), p = parseInt(piso, 10);
  const l = [];
  if (/^Torre /.test(t)) { l.push(t); if (!isNaN(p) && /^Depto/i.test(o)) l.push('piso ' + p); } else if (t) l.push(t);
  if (o) l.push(o);
  return l.join(' · ');
}
// Se llama desde addReport: si el reporte es una falla macro (y no lo creó Administración a mano), deja una alarma activa.
function alarmaCrear(folio, body) {
  if (body.sin_alarma) return;
  if (body.rol === 'Admin' && !body.origen_id) return;   // lo anotó Administración: ya lo sabe
  const urg = body.urgente || body.urgencia === 'Inmediata';
  const pseudo = { Categoria: body.categoria || '', Origen: body.origen || '', Torre: body.torre || '', Detalle: body.detalle || '',
    Urgente: urg ? 'Sí' : '', Gravedad: body.gravedad || '', Importancia: body.importancia || '', Urgencia: body.urgencia || '' };
  if (!mantMacro(pseudo)) return;
  const s = ensureAlarmasSheet();
  s.appendRow([folio, nowStr(), mantTipoAlarma(pseudo) + (urg && !/fuera de servicio/i.test(mantTipoAlarma(pseudo)) ? ' (urgente)' : ''),
    alarmaLugar(body.torre, body.piso, body.origen), cleanTxt(body.detalle, 160), cs(body.reportado_por || body.autor), 'Activa', '', '']);
}
function alarmaAtender(folios, quien) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_MANT_ALARMAS);
  if (!s) return 0;
  const n = s.getLastRow();
  if (n < 2) return 0;
  const set = {};
  folios.forEach(f => { set[cs(f)] = 1; });
  const data = s.getRange(2, 1, n - 1, 9).getValues();
  let k = 0;
  const ts = nowStr();
  data.forEach((r, i) => {
    if (set[cs(r[0])] && cs(r[6]) === 'Activa') {
      s.getRange(i + 2, 7, 1, 3).setNumberFormat('@').setValues([['Atendida', cleanTxt(quien, 60), ts]]);
      k++;
    }
  });
  return k;
}
// Administración consulta cada ~30 s: devuelve las alarmas activas (y apaga las que ya se atendieron por otro camino).
function mantAlarmaList(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const s = ensureAlarmasSheet();
  const n = s.getLastRow();
  const ahora = nowStr();
  if (n < 2) return { success: true, activas: [], ahora: ahora };
  const rows = s.getRange(2, 1, n - 1, 9).getValues().filter(r => cs(r[6]) === 'Activa');
  if (!rows.length) return { success: true, activas: [], ahora: ahora };
  const porFolio = {};
  sheetToObjects(sh(SH_CHECKLIST)).forEach(it => { porFolio[cs(it.Folio)] = it; });
  const vivas = [], muertas = [];
  rows.forEach(r => {
    const it = porFolio[cs(r[0])];
    if (!it || cs(it.Estado) !== 'Nuevo') { muertas.push(cs(r[0])); return; }
    const o = mantOut(it);
    vivas.push({ folio: cs(r[0]), fecha: cs(r[1]), tipo: cs(r[2]), lugar: cs(r[3]), resumen: cs(r[4]), por: cs(r[5]), prioridad: o.prioridad, urgente: o.urgente });
  });
  if (muertas.length) { try { alarmaAtender(muertas, 'Atendida en la app'); } catch (e) {} }
  vivas.sort((x, y) => y.fecha.localeCompare(x.fecha));
  return { success: true, activas: vivas.slice(0, 40), total: vivas.length, ahora: ahora };
}
function mantAlarmaAck(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    let folios = Array.isArray(body.folios) ? body.folios.map(cs).filter(Boolean) : [];
    if (body.todas === true) {
      const s = ensureAlarmasSheet(), n = s.getLastRow();
      folios = n < 2 ? [] : s.getRange(2, 1, n - 1, 7).getValues().filter(r => cs(r[6]) === 'Activa').map(r => cs(r[0]));
    }
    const k = folios.length ? alarmaAtender(folios, 'Enterado: ' + (body.usuario || 'Administración')) : 0;
    if (k) logAuditoria(body.usuario || 'Admin', body.email, 'Admin', 'Alarma', k + ' alarma' + (k === 1 ? '' : 's') + ' enterada' + (k === 1 ? '' : 's') + ': ' + folios.slice(0, 8).join(', '), '', body.userAgent, '');
    return { success: true, enteradas: k };
  } finally { lock.releaseLock(); }
}

/* ---------- Volante: ve filtraciones y fallas macro (más lo que reportan los volantes) ---------- */
// Grupo para los botones de filtro: filtr | asc | piscina | comun
function volGrupo(it) {
  const c = cs(it.Categoria).toLowerCase(), o = cs(it.Origen).toLowerCase();
  if (/filtr|fuga|gotera/.test(c)) return 'filtr';
  if (/ascens/.test(c)) return 'asc';
  if (/piscina/.test(c) || /piscina/.test(o)) return 'piscina';
  return 'comun';
}
// Lista del volante: filtraciones (donde sea), ascensores, piscina y cualquier falla en espacios comunes. Las fallas internas de un depto (luces, puertas, gas…) no se muestran, ni siquiera las críticas (v5.13).
function volEnLista(it) {
  if (mantEsUrgente(it) && cs(it.Enviada_Vol) !== 'Sí' && cs(it.Estado) !== 'En proceso') return false;   // urgente sin enviar → solo Administración
  const g = volGrupo(it);
  if (g !== 'comun') return true;
  return cs(it.Enviada_Vol) === 'Sí' || cs(it.Reportado_Por).indexOf('Volante ') === 0;   // v5.16: lo demás (pasillos, pisos, carga inicial…) solo si Administración lo envió o lo reportó un volante
}
// Para abrir la ficha o dejar una nota: lo que está en su lista + lo que reportó cualquier volante.
function volEnAlcance(it) { return volEnLista(it) || cs(it.Reportado_Por).indexOf('Volante ') === 0; }
function mantDiasDe(str) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(cs(str)), h = /^(\d{4})-(\d{2})-(\d{2})/.exec(hoyStr());
  if (!m || !h) return 999;
  return Math.max(0, Math.round((new Date(+h[1], +h[2] - 1, +h[3]) - new Date(+m[1], +m[2] - 1, +m[3])) / 86400000));
}
// Folios que el sistema marcó urgentes por sí solo (Bitácora: 'Auto-marcado urgente').
function volAutoSet() {
  const set = {};
  sheetToObjects(sh(SH_BITACORA)).forEach(b => { if (cs(b.Motivo) === 'Auto-marcado urgente') set[cs(b.Folio)] = 1; });
  return set;
}
function volOut(it, auto) {
  // Si el "Urgente" lo puso el sistema (y nadie marcó urgencia inmediata), no cuenta para la prioridad.
  const real = (auto && auto[cs(it.Folio)] && !/inmediata/i.test(cs(it.Urgencia))) ? Object.assign({}, it, { Urgente: '' }) : it;
  const o = mantOut(real);
  o.macro = mantMacro(real);
  o.grupo = volGrupo(it);
  o.tipo = o.macro ? mantTipoAlarma(real) : '';
  o.fecha_res = cs(it.Fecha_Resolucion);
  return o;
}
function volCmp(a, b) { return ((b.macro ? 1 : 0) - (a.macro ? 1 : 0)) || mantCmp(a, b); }
// Última nota o cambio de estado de cada falla (para mostrarlo en la tarjeta).
function volUltimos(folios) {
  const set = {}; folios.forEach(f => { set[f] = 1; });
  const out = {};
  const b = sheetToObjects(sh(SH_BITACORA));
  for (let i = b.length - 1; i >= 0; i--) {
    const f = cs(b[i].Folio);
    if (!set[f] || out[f]) continue;
    if (!cs(b[i].Motivo) && !cs(b[i].Nota) && cs(b[i].Estado_Anterior) === cs(b[i].Estado_Nuevo)) continue;
    if (cs(b[i].Autor) === 'Sistema') continue;   // avisos automáticos ("Sin gestión durante 2 horas") no son notas
    out[f] = { fecha: cs(b[i].Fecha_Hora), de: cs(b[i].Estado_Anterior), a: cs(b[i].Estado_Nuevo), motivo: cs(b[i].Motivo), nota: cs(b[i].Nota).slice(0, 160), autor: cs(b[i].Autor) };
  }
  return out;
}
function mantVolHome(body) {
  const a = staffAuth(body.codigo, [PERFIL_VOL]);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const items = sheetToObjects(sh(SH_CHECKLIST)), hoy = hoyStr();
  const auto = volAutoSet();
  const activas = items.filter(it => MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1 && volEnLista(it)).map(it => volOut(it, auto)).sort(volCmp);
  const resueltas = items.filter(it => cs(it.Estado) === 'Resuelto' && volEnLista(it) && mantDiasDe(it.Fecha_Resolucion) <= 7)
    .map(it => volOut(it, auto)).sort((x, y) => cs(y.fecha_res).localeCompare(cs(x.fecha_res))).slice(0, 40);
  const mis = mantMisReportes(items, a, 'Volante');
  const fol = activas.map(f => f.folio).concat(resueltas.map(f => f.folio), mis.map(f => f.folio));
  const ult = volUltimos(fol);
  activas.concat(resueltas).forEach(f => { f.ult = ult[f.folio] || null; });
  mis.forEach(f => { f.ult = ult[f.folio] || null; });
  return { success: true, perfil: PERFIL_VOL, codigo: a.codigo, nombre: a.nombre, hoy: hoy, pendientes: activas, hechas: resueltas, mis: mis, catalogo: mantCatalogo(items) };
}
function mantVolDetalle(body) {
  const a = staffAuth(body.codigo, [PERFIL_VOL]);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const folio = cleanTxt(body.folio, 30);
  const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === folio)[0];
  if (!it) return { success: false, error: 'No encontré esa falla' };
  if (!volEnAlcance(it)) return { success: false, error: 'Esa falla no está en tu vista' };
  const fotos = [], vistas = {};
  const addFoto = function (url, etiqueta, fecha, autor) {
    url = cs(url);
    if (!url || vistas[url]) return;
    vistas[url] = 1;
    fotos.push({ url: url, grande: mantFotoGrande(url), etiqueta: etiqueta, fecha: cs(fecha), autor: cs(autor) });
  };
  addFoto(it.Foto_Deteccion_URL, 'Foto del reporte', it.Fecha_Deteccion, it.Reportado_Por);
  const cron = sheetToObjects(sh(SH_BITACORA)).filter(b => cs(b.Folio) === folio);   // en orden: la última fila es lo más reciente
  cron.forEach(b => { if (cs(b.Foto_URL)) addFoto(b.Foto_URL, cs(b.Estado_Nuevo) === 'Resuelto' ? 'Foto de resolución' : 'Foto del seguimiento', b.Fecha_Hora, b.Autor); });
  addFoto(it.Foto_Resolucion_URL, 'Foto de resolución', it.Fecha_Resolucion, it.Actualizado_Por);
  const historial = cron.slice().reverse().slice(0, 40).map(b => ({
    fecha: cs(b.Fecha_Hora), de: cs(b.Estado_Anterior), a: cs(b.Estado_Nuevo), motivo: cs(b.Motivo), nota: cs(b.Nota).replace(/[<>]/g, '').slice(0, 400),
    autor: cs(b.Autor), foto: cs(b.Foto_URL), cambio: cs(b.Estado_Anterior) !== cs(b.Estado_Nuevo)
  }));
  const o = volOut(it, volAutoSet());
  o.detalle = cs(it.Detalle).replace(/[<>]/g, '').trim().slice(0, 1500);
  o.fecha = cs(it.Fecha_Deteccion);
  o.puedeComentar = MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1;
  delete o.foto; delete o.fotoRes;
  return { success: true, item: o, fotos: fotos, historial: historial };
}
// Nota de un volante en una falla: queda en el historial que ven los demás volantes y Administración.
const VOL_ESTADOS = {
  recibida:    { est: 'Pendiente',  motivo: 'Recibida' },
  operaciones: { est: 'Derivado',   motivo: 'Derivada a Operaciones para coordinar con servicio técnico', area: DERIV_OPS },
  proceso:     { est: 'En proceso', motivo: 'En reparación' },
  pendiente:   { est: 'Pendiente',  motivo: 'Pendiente', notaObl: true },
  reparada:    { est: 'Resuelto',   motivo: 'Reparada' }
};
// El volante cambia el estado de una falla de su vista: Recibida, Derivada a Operaciones, En reparación, Pendiente o Reparada.
function mantVolEstado(body) {
  const a = staffAuth(body.codigo, [PERFIL_VOL]);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const folio = cleanTxt(body.folio, 30), d = VOL_ESTADOS[cs(body.estado)];
  if (!d) return { success: false, error: 'Estado no válido' };
  const nota = cleanTxt(body.nota, 300);
  if (d.notaObl && nota.length < 3) return { success: false, error: 'Cuenta por qué queda pendiente.' };
  const fe = mantFotoError(body.foto_base64, false);
  if (fe) return { success: false, error: fe };
  const cid = cleanTxt(body.cid, 60), cache = CacheService.getScriptCache();
  const ckey = cid ? ('vest_' + a.codigo + '_' + cid) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (ckey && cache.get(ckey)) return { success: true, folio: folio, ya: true };
    const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === folio)[0];
    if (!it) return { success: false, error: 'No encontré esa falla' };
    if (!volEnAlcance(it)) return { success: false, error: 'Esa falla no está en tu vista' };
    const est = cs(it.Estado);
    if (MANT_ESTADOS_ACTIVOS.indexOf(est) === -1) return { success: false, error: 'Esa falla ya está cerrada (' + est + ')' };
    const mismo = est === d.est && (!d.area || cs(it.Area_Derivacion) === d.area);
    if (mismo && d.est !== 'Pendiente') return { success: true, folio: folio, ya: true };
    const r = transitionItem({ folio: folio, estado_nuevo: d.est, motivo: d.motivo, nota: nota, area_derivacion: d.area,
      foto_base64: body.foto_base64, foto_mime: mantMime(body.foto_mime),
      autor: 'Volante ' + a.codigo + ' · ' + a.nombre, usuario: a.nombre, email: '', rol: 'Volante', userAgent: body.userAgent });
    if (r && r.success && ckey) cache.put(ckey, '1', 21600);
    return r && r.success ? { success: true, folio: folio, estado: d.est } : r;
  } finally { lock.releaseLock(); }
}

function mantVolNota(body) {
  const a = staffAuth(body.codigo, [PERFIL_VOL]);
  if (!a.ok) return { success: false, error: a.error, tipo: a.tipo };
  const folio = cleanTxt(body.folio, 30), texto = cleanTxt(body.texto, 300);
  if (texto.length < 3) return { success: false, error: 'Escribe la nota.' };
  const fe = mantFotoError(body.foto_base64, false);
  if (fe) return { success: false, error: fe };
  const cid = cleanTxt(body.cid, 60), cache = CacheService.getScriptCache();
  const ckey = cid ? ('vnota_' + a.codigo + '_' + cid) : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (ckey && cache.get(ckey)) return { success: true, folio: folio, ya: true };
    const it = sheetToObjects(sh(SH_CHECKLIST)).filter(x => cs(x.Folio) === folio)[0];
    if (!it) return { success: false, error: 'No encontré esa falla' };
    if (!volEnAlcance(it)) return { success: false, error: 'Esa falla no está en tu vista' };
    const est = cs(it.Estado);
    if (MANT_ESTADOS_ACTIVOS.indexOf(est) === -1) return { success: false, error: 'Esa falla ya está cerrada (' + est + ')' };
    const foto = body.foto_base64 ? savePhoto(body.foto_base64, mantMime(body.foto_mime), folio + '_nota') : '';
    addBitacoraEntry(folio, est, est, 'Nota de Volante', texto, '', foto, 'Volante ' + a.codigo + ' · ' + a.nombre);
    mantNovedadAdd(a, 'Nota de Volante', folio, [cs(it.Torre), cs(it.Origen)].filter(Boolean).join(' · '), texto, '', foto, cid);
    if (ckey) cache.put(ckey, '1', 21600);
    return { success: true, folio: folio };
  } finally { lock.releaseLock(); }
}

/* ---------- Administración: reglas y excepciones de Mantención ---------- */

function mantAdminGet(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const reglas = mantReglas();
  const areas = sheetToObjects(sh(SH_DERIVACIONES)).map(r => cs(r.Nombre)).filter(a => a && DERIV_DIRECTAS.indexOf(a) === -1);
  const personas = staffPersonas();
  const encargados = Object.keys(personas).filter(c => personas[c].mant && personas[c].nombre && personas[c].activo).map(c => ({ codigo: c, nombre: personas[c].nombre }));
  const fallas = sheetToObjects(sh(SH_CHECKLIST)).filter(it => MANT_ESTADOS_ACTIVOS.indexOf(cs(it.Estado)) > -1).map(it => {
    const o = mantOut(it); o.visible = mantVisible(it, reglas); delete o.foto; return o;
  }).sort(mantCmp).slice(0, 300);
  return { success: true, areas: areas, reglas: reglas, directa: DERIV_MANT, encargados: encargados, fallas: fallas, novedades: mantNovedadesAdmin(), planes: mantPlanesResumen(sheetToObjects(sh(SH_CHECKLIST))) };
}

function mantAdminSave(body) {
  if (!adminOk(body)) return { success: false, error: 'Sin permiso' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const validas = sheetToObjects(sh(SH_DERIVACIONES)).map(r => cs(r.Nombre)).filter(a => a && DERIV_DIRECTAS.indexOf(a) === -1);
    let cambios = [];
    if (Array.isArray(body.reglas)) {
      const nuevas = body.reglas.map(cs).filter(x => x && validas.indexOf(x) > -1);
      const s = sh(SH_MANT_REGLAS);
      const n = s.getLastRow();
      if (n > 1) s.getRange(2, 1, n - 1, 1).clearContent();
      if (nuevas.length) s.getRange(2, 1, nuevas.length, 1).setNumberFormat('@').setValues(nuevas.map(x => [x]));
      cambios.push('áreas: ' + (nuevas.join(', ') || 'ninguna'));
    }
    const asig = body.asig || {};
    const cl = sh(SH_CHECKLIST), col = headerMap(cl);
    let k = 0;
    if (col['Asignado_Mant']) {
      Object.keys(asig).forEach(folio => {
        const v = asig[folio] === 'Sí' ? 'Sí' : asig[folio] === 'No' ? 'No' : '';
        const row = findRowByFolio(cl, folio);
        if (row > 0) { cl.getRange(row, col['Asignado_Mant']).setNumberFormat('@').setValue(v); k++; }
      });
    }
    if (k) cambios.push(k + ' falla' + (k === 1 ? '' : 's') + ' con asignación manual cambiada');
    logAuditoria(body.usuario || 'Admin', body.email, 'Admin', 'Mantención: reglas', cambios.join(' · ') || 'Sin cambios', '', body.userAgent, '');
    return { success: true };
  } finally { lock.releaseLock(); }
}
