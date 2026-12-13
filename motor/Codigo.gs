/**
 * NT Resultados — motor en Google Drive (NT Consultores & Asociados)
 * Lee los mayores de Galac de cada carpeta de cliente, arma el tablero y lo sirve con clave RIF + código.
 */
var CFG = {
  ROOT_ID: '11a7LeS8oytqPzHZ0szZ68CQFGpXR0k0X',     // carpeta NT Resultados
  TASAS_ID: '1peQeE8b0kmZnAa3X5Nuu6q57ukjBMpkv',    // carpeta _TASAS
  SHEET_ID: '1V-kFHv1aBVUvBcMp_Ggd6ciZ0ytRLVrEM1sX-tY2K9g', // hoja Clientes
  LINK_BASE: 'https://navisapp.github.io/resultados/',
  DATA_NAME: '_datos (no tocar).json',
  PKG_NAME: '_tablero (no tocar).json',
  MAX_MS: 270000           // 4,5 minutos por ejecución
};
var COL = { clave: 1, cliente: 2, rif: 3, carpeta: 4, tablero: 5, codigo: 6, inicio: 7, metodo: 8, activo: 9, ultimo: 10, estado: 11, actualizado: 12,
  inv: 13, invIni: 14, invFecha: 15, invPct: 16, invBase: 17, invReal: 18, invRealF: 19, prueba: 20 };
var NCOL = 19;
var INV_HEAD = ['¿Lleva inventario?', 'Inventario inicial (Bs)', 'Fecha inventario inicial', '% utilidad bruta', 'Utilidad sobre', 'Inventario real (opcional)', 'Fecha inventario real'];
var INV_NOTA = [
  'SI: el cliente vende mercancía con inventario periódico y ve la proyección. CONTINUO: cada mes se registran en Galac las entradas y salidas de mercancía; el costo sale de esos asientos, sin %, y las columnas R y S solo sirven de control. PRUEBA: se calcula pero el cliente NO la recibe; tú la ves con el link de la columna T (RIF del cliente + tu CLAVE_PRUEBA). NO o vacío: servicios / sin inventario.',
  'Monto del inventario al inicio del ejercicio, en bolívares (sale del balance de cierre anterior).',
  'Fecha de ese inventario inicial. Vacío = primer día del ejercicio.',
  'Porcentaje de utilidad bruta para proyectar el costo de ventas. Vacío = 45.',
  'costo = el % se aplica sobre el costo (ej. 45% sobre lo que cuesta). ventas = el % es el margen sobre las ventas.',
  'Monto del conteo físico, en bolívares y al costo. Si lo llenas (con su fecha en la columna S), el inventario final sale como REAL. Vacío = el inventario final es ESTIMADO.',
  'Fecha del conteo físico. Ej.: 30/11/2026. Vale para el cierre de ese mes.'];

/** Hojas anteriores: la fecha del conteo estaba escrita junto al monto ("11/2026 = 1.234,56"); ahora va en su propia columna */
function columnaFechaConteo_(sh, n) {
  if (/^Inventario real/i.test(String(sh.getRange(1, COL.invReal).getValue())) && /^Probar/i.test(String(sh.getRange(1, COL.invRealF).getValue()))) {
    sh.insertColumnAfter(COL.invReal);
    sh.getRange(1, COL.invReal, 1, 2).setValues([INV_HEAD.slice(5)]).setNotes([INV_NOTA.slice(5)]);
    sh.getRange(1, COL.inv).setNote(INV_NOTA[0]);
    sh.getRange(1, 1).copyFormatToRange(sh, COL.invRealF, COL.invRealF, 1, 1);
    sh.getRange(2, COL.invReal, n, 1).setNumberFormat('#,##0.00');
    sh.getRange(2, COL.invRealF, n, 1).setNumberFormat('dd/mm/yyyy');
    sh.setColumnWidths(COL.invReal, 2, 160);
    SpreadsheetApp.flush();
  }
  if (!/^Fecha inventario real/i.test(String(sh.getRange(1, COL.invRealF).getValue()))) return;
  sh.getRange(2, COL.invReal, n, 1).getValues().forEach(function (v, i) {
    var txt = String(v[0]); if (txt.indexOf('=') < 0 && txt.indexOf(':') < 0) return;
    var ult = null;  // si había varios conteos queda el último; el texto original se guarda en una nota
    txt.split(';').forEach(function (p) {
      var m = /^\s*(\d{1,2})\s*[\/\-]\s*(\d{4})\s*[=:]\s*(?:Bs\.?\s*)?(.+?)\s*$/i.exec(p), x = m && montoVE_(m[3]);
      if (m && x != null && +m[1] >= 1 && +m[1] <= 12 && (!ult || +m[2] * 100 + +m[1] > ult.k)) ult = { k: +m[2] * 100 + +m[1], x: x, f: new Date(+m[2], +m[1], 0, 12) };
    });
    if (ult) { sh.getRange(i + 2, COL.invReal, 1, 2).setValues([[ult.x, ult.f]]); if (txt.split(';').length > 1) sh.getRange(i + 2, COL.invReal).setNote('Antes decía: ' + txt); }
  });
  SpreadsheetApp.flush();
}
function asegurarColumnas_(sh) {
  var n = Math.max(sh.getMaxRows() - 1, 1), lock = LockService.getScriptLock();
  lock.waitLock(60000);  // dos ejecuciones a la vez insertarían la columna dos veces
  try { columnaFechaConteo_(sh, n); } finally { lock.releaseLock(); }
  protegerColumnas_(sh);
  if (!String(sh.getRange(1, COL.prueba).getValue()).trim()) {
    sh.getRange(1, COL.prueba).setValue('Probar % (solo NT)').setNote('Link para abrir el tablero con la casilla de prueba del %. Solo para uso interno: no se lo envíes al cliente. Aparece cuando la columna M dice SI o PRUEBA. Con PRUEBA se abre con el RIF del cliente y tu CLAVE_PRUEBA (no con el código del cliente).');
    sh.getRange(1, 1).copyFormatToRange(sh, COL.prueba, COL.prueba, 1, 1);
    sh.setColumnWidth(COL.prueba, 260);
  }
  if (sh.getRange(1, COL.inv).getNote().indexOf('CONTINUO') < 0) {
    sh.getRange(1, COL.inv).setNote(INV_NOTA[0]);
    sh.getRange(2, COL.inv, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SI', 'CONTINUO', 'PRUEBA', 'NO'], true).setAllowInvalid(true).build());
  }
  if (String(sh.getRange(1, COL.inv).getValue()).trim()) return;
  var h = sh.getRange(1, COL.inv, 1, INV_HEAD.length);
  h.setValues([INV_HEAD]).setNotes([INV_NOTA]);
  sh.getRange(1, 1).copyFormatToRange(sh, COL.inv, COL.invRealF, 1, 1);
  sh.getRange(2, COL.inv, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SI', 'CONTINUO', 'PRUEBA', 'NO'], true).setAllowInvalid(true).build());
  sh.getRange(2, COL.invBase, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['costo', 'ventas'], true).setAllowInvalid(true).build());
  sh.getRange(2, COL.invIni, n, 1).setNumberFormat('#,##0.00');
  sh.getRange(2, COL.invFecha, n, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(2, COL.invReal, n, 1).setNumberFormat('#,##0.00');
  sh.getRange(2, COL.invRealF, n, 1).setNumberFormat('dd/mm/yyyy');
  sh.setColumnWidths(COL.inv, INV_HEAD.length, 150);
}

/** Aviso (sin clave) al editar las columnas que llena el sistema. El programa sí puede escribirlas. */
function protegerColumnas_(sh) {
  var ya = sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).some(function (p) { return p.getDescription().indexOf('NT:') === 0; });
  if (ya) return;
  var cols = [['A', 'clave del link'], ['D', 'link de la carpeta'], ['E', 'link del tablero'], ['F', 'código de acceso'],
    ['J', 'último mes'], ['K', 'estado'], ['L', 'última actualización'], ['T', 'link de prueba']];
  cols.forEach(function (c) { sh.getRange(c[0] + ':' + c[0]).protect().setDescription('NT: ' + c[1] + ' (lo llena el sistema)').setWarningOnly(true); });
  sh.getRange('1:1').protect().setDescription('NT: títulos de columnas').setWarningOnly(true);
}

/** Número escrito a la venezolana: 1.234,56 */
function numVE_(v) { if (typeof v === 'number') return v; var s = String(v).replace(/[^\d,.\-]/g, ''); if (!s) return 0; return +(s.replace(/\./g, '').replace(',', '.')) || 0; }
/** Monto escrito a la venezolana o null si no se entiende (así 28116287.65 no se lee como 2.811.628.765) */
function montoVE_(s) { s = String(s).trim().replace(/^Bs\.?\s*/i, ''); return /^(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$/.test(s) ? numVE_(s) : null; }
/** Fecha de la celda (o texto dd/mm/aaaa) como aaaa-mm-dd; '' si no es una fecha válida */
function fechaCelda_(f) {
  if (f instanceof Date) return Utilities.formatDate(f, SpreadsheetApp.openById(CFG.SHEET_ID).getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  var m = /(?:^|\D)(\d{1,2})\/(\d{1,2})\/(\d{4})(?!\d)/.exec(String(f));
  return m && +m[2] >= 1 && +m[2] <= 12 && +m[1] >= 1 && +m[1] <= new Date(+m[3], +m[2], 0).getDate() ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '';
}
/** Lee la configuración de inventario de una fila de la hoja */
function invDeFila_(r) {
  var mod = String(r[COL.inv - 1]).toUpperCase().trim();
  var cont = mod.indexOf('C') === 0;  // CONTINUO
  if (mod.indexOf('S') !== 0 && mod.indexOf('P') !== 0 && !cont) return null;
  // conteo físico: monto en una columna y fecha en la de al lado. Solo con los dos el inventario final es real
  var txt = String(r[COL.invReal - 1] == null ? '' : r[COL.invReal - 1]).trim(), ft = String(r[COL.invRealF - 1] == null ? '' : r[COL.invRealF - 1]).trim();
  var monto = typeof r[COL.invReal - 1] === 'number' ? r[COL.invReal - 1] : montoVE_(txt);
  var fr = fechaCelda_(r[COL.invRealF - 1]), real = {}, aviso = '';
  if (txt && (monto == null || monto < 0)) aviso = 'el monto de la columna R no se entiende (escríbelo así: 1.234,56)';
  else if (txt && !fr) aviso = 'falta la fecha del conteo en la columna S (ej. 30/11/2026)';
  else if (!txt && ft) aviso = 'hay fecha en la columna S pero falta el monto en la columna R';
  else if (txt) real[fr.slice(0, 7)] = monto;
  var pct = String(r[COL.invPct - 1]).trim() === '' ? 45 : numVE_(r[COL.invPct - 1]);
  if (pct > 0 && pct < 1 && typeof r[COL.invPct - 1] === 'number') pct = pct * 100;  // celda con formato %
  var o = { lleva: true, ii: numVE_(r[COL.invIni - 1]), iiFecha: fechaCelda_(r[COL.invFecha - 1]), pct: pct,
    base: String(r[COL.invBase - 1]).toLowerCase().indexOf('vent') === 0 ? 'ventas' : 'costo', real: real, realF: fr, aviso: aviso, sim: false, oculto: mod.indexOf('P') === 0 };
  if (cont) o.cont = true;
  return o;
}

/* ===================== MENÚ ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('NT Resultados')
    .addItem('Actualizar todos los clientes', 'actualizarTodos')
    .addItem('Actualizar solo la fila seleccionada', 'actualizarSeleccionado')
    .addSeparator()
    .addItem('Reprocesar todo desde cero (fila seleccionada)', 'reprocesarSeleccionado')
    .addItem('Activar actualización automática cada noche', 'activarNocturno')
    .addSeparator()
    .addItem('Eliminar cliente (fila seleccionada)', 'eliminarSeleccionado')
    .addSeparator()
    .addItem('Renovar acceso de la fila seleccionada (código y link nuevos)', 'renovarSeleccionado')
    .addItem('Renovar accesos de todos (códigos y links nuevos)', 'renovarAccesos')
    .addToUi();
}
function actualizarTodos() { procesar_(null, false); }
function actualizarSeleccionado() { var r = SpreadsheetApp.getActiveSheet().getActiveRange().getRow(); if (r > 1) procesar_(r, false); }
function reprocesarSeleccionado() { var r = SpreadsheetApp.getActiveSheet().getActiveRange().getRow(); if (r > 1) procesar_(r, true); }
function activarNocturno() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'actualizarTodos') ScriptApp.deleteTrigger(t); });
  [1, 2, 3, 4].forEach(function (h) { ScriptApp.newTrigger('actualizarTodos').timeBased().everyDays(1).atHour(h).create(); });
  try { SpreadsheetApp.getUi().alert('Listo: se actualizará cada madrugada (1 a 4 a. m.). Los clientes sin cambios no se vuelven a publicar.'); } catch (e) {}
}

/** Elimina el cliente de la fila seleccionada: tablero publicado, carpeta (a la papelera) y fila. Pide confirmación. */
function eliminarSeleccionado() {
  var ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActiveSheet();
  if (sh.getSheetId() !== hoja_().getSheetId()) { ui.alert('Ve a la pestaña de clientes y selecciona la fila del cliente.'); return; }
  var fila = sh.getActiveRange().getRow();
  if (fila < 2) { ui.alert('Selecciona la fila del cliente que quieres eliminar.'); return; }
  var r = sh.getRange(fila, 1, 1, NCOL).getValues()[0];
  var nombre = String(r[COL.cliente - 1]).trim() || '(sin nombre)', clave = String(r[COL.clave - 1]).trim();
  if (clave && !/^[a-z0-9][a-z0-9-]*$/.test(clave) || clave === 'motor') { ui.alert('La clave "' + clave + '" no es válida; no elimino nada.'); return; }
  var resp = ui.alert('Eliminar cliente',
    'Vas a eliminar a ' + nombre + ':\n\n' +
    (clave ? '• Se borra su tablero (' + CFG.LINK_BASE + clave + '/) y el link deja de funcionar.\n' : '') +
    '• Su carpeta de Drive va a la papelera (se puede recuperar durante 30 días).\n' +
    '• Se borra la fila ' + fila + ' de esta hoja.\n\n¿Continuar?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  var errs = [];
  if (clave) {
    try { var c = {}; c[clave + '/index.html'] = null; c[clave + '/prueba/index.html'] = null; publicarCambios_(c, 'Elimina tablero ' + clave); }
    catch (e) { errs.push('tablero: ' + e.message); }
  }
  if (String(r[COL.carpeta - 1]).trim()) {
    try { var fid = folderId_(r[COL.carpeta - 1]); if (fid !== CFG.ROOT_ID && fid !== CFG.TASAS_ID) DriveApp.getFolderById(fid).setTrashed(true); }
    catch (e) { errs.push('carpeta: ' + e.message); }
  }
  if (errs.length) { ui.alert('No se completó (' + errs.join(' | ') + '). La fila NO se borró; avísame.'); return; }
  sh.deleteRow(fila);
  ui.alert(nombre + ' fue eliminado.');
}

/* ===================== PROCESO ===================== */
function hoja_() { return SpreadsheetApp.openById(CFG.SHEET_ID).getSheets()[0]; }

/** Si una actualización no alcanzó a terminar, sigue sola un minuto después desde donde quedó */
function continuarActualizacion() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'continuarActualizacion') ScriptApp.deleteTrigger(t); });
  var desde = +PropertiesService.getScriptProperties().getProperty('CONTINUAR_DESDE') || 2;
  procesar_(null, false, desde);
}
function programarContinuacion_(fila) {
  PropertiesService.getScriptProperties().setProperty('CONTINUAR_DESDE', String(fila));
  var ya = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'continuarActualizacion'; });
  if (!ya) ScriptApp.newTrigger('continuarActualizacion').timeBased().after(60 * 1000).create();
}

function procesar_(soloFila, desdeCero, desdeFila) {
  var t0 = Date.now(), sh = hoja_(), last = sh.getLastRow(), pendiente = 0;
  if (last < 2) return;
  var tasas = cargarTasas_();
  asegurarColumnas_(sh);
  var rows = sh.getRange(2, 1, last - 1, NCOL).getValues();
  for (var i = 0; i < rows.length; i++) {
    var fila = i + 2;
    if (soloFila && fila !== soloFila) continue;
    if (desdeFila && fila < desdeFila) continue;
    if (Date.now() - t0 > CFG.MAX_MS) { if (!pendiente) pendiente = fila; sh.getRange(fila, COL.estado).setValue('Pendiente: sigue sola en 1 minuto'); continue; }
    var r = rows[i];
    if (!String(r[COL.cliente - 1]).trim()) continue;
    if (String(r[COL.activo - 1]).toUpperCase().trim() === 'NO') continue;
    try {
      completarFila_(sh, fila, r);
      r = sh.getRange(fila, 1, 1, NCOL).getValues()[0];
      var res = procesarCliente_(r, tasas, desdeCero);
      sh.getRange(fila, COL.ultimo, 1, 3).setValues([[res.ultimo, res.estado, new Date()]]);
      sh.getRange(fila, COL.prueba).setValue(res.prueba || '');
    } catch (e) {
      sh.getRange(fila, COL.estado, 1, 2).setValues([['ERROR: ' + e.message, new Date()]]);
    }
  }
  escribirTasas_(tasas);
  if (pendiente && !soloFila) { try { programarContinuacion_(pendiente); } catch (e) {} }
}

/** Completa clave, código, carpeta y link para clientes nuevos */
function completarFila_(sh, fila, r) {
  var cambios = false;
  if (!String(r[COL.clave - 1]).trim()) { r[COL.clave - 1] = claveLink_(); cambios = true; }
  if (!String(r[COL.codigo - 1]).trim()) { r[COL.codigo - 1] = codigo_(); cambios = true; }
  if (!String(r[COL.carpeta - 1]).trim()) {
    var f = DriveApp.getFolderById(CFG.ROOT_ID).createFolder(String(r[COL.cliente - 1]).trim());
    r[COL.carpeta - 1] = f.getUrl(); cambios = true;
  }
  else {  // la carpeta lleva el mismo nombre que la columna Cliente
    try {
      var fid = folderId_(r[COL.carpeta - 1]), nb = String(r[COL.cliente - 1]).trim();
      if (nb && fid !== CFG.ROOT_ID && fid !== CFG.TASAS_ID) { var fo = DriveApp.getFolderById(fid); if (fo.getName() !== nb) fo.setName(nb); }
    } catch (e) {}
  }
  if (!String(r[COL.tablero - 1]).trim()) { r[COL.tablero - 1] = CFG.LINK_BASE + r[COL.clave - 1] + '/'; cambios = true; }
  if (!String(r[COL.inicio - 1]).trim()) { r[COL.inicio - 1] = '01'; cambios = true; }
  if (!String(r[COL.metodo - 1]).trim()) { r[COL.metodo - 1] = 'cierre'; cambios = true; }
  if (!String(r[COL.activo - 1]).trim()) { r[COL.activo - 1] = 'SI'; cambios = true; }
  if (cambios) sh.getRange(fila, 1, 1, 9).setValues([r.slice(0, 9)]);
}
/** Bytes aleatorios seguros. Math.random NO sirve: sus resultados se pueden predecir a partir de otros que ya salieron.
 *  Utilities.getUuid() usa el generador seguro de Google; se mezclan dos UUID con SHA-256. */
function bytesSeguros_(n) {
  var out = [];
  while (out.length < n) {
    var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + out.length);
    for (var i = 0; i < d.length; i++) out.push(d[i] & 0xff);
  }
  return out.slice(0, n);
}
/** n caracteres tomados de A, sin sesgo (descarta los bytes que pasan del último múltiplo de A.length) */
function textoSeguro_(A, n) {
  var lim = 256 - (256 % A.length), c = '';
  while (c.length < n) bytesSeguros_(32).forEach(function (b) { if (b < lim && c.length < n) c += A.charAt(b % A.length); });
  return c;
}
/** Dirección del tablero: aleatoria, para que la lista de carpetas del sitio no revele quiénes son los clientes */
function claveLink_() { return textoSeguro_('abcdefghijkmnpqrstuvwxyz23456789', 12); }
function codigo_() {
  var c = textoSeguro_('ABCDEFGHJKMNPQRSTUVWXYZ23456789', 10);
  return c.slice(0, 5) + '-' + c.slice(5);
}

/** Da a TODOS los clientes un código y un link nuevos, borra del sitio los tableros viejos y vuelve a publicar.
 *  Después hay que enviar a cada cliente su link y su código nuevos. */
function renovarAccesos() {
  var ui = SpreadsheetApp.getUi(), sh = hoja_(), last = sh.getLastRow();
  if (last < 2) return;
  var resp = ui.alert('Renovar accesos',
    'Cada cliente recibirá un código de acceso y un link NUEVOS.\n\n' +
    '• Los links y códigos actuales dejan de funcionar.\n' +
    '• Se borran del sitio todos los tableros viejos.\n' +
    '• Luego se vuelven a publicar todos (puede tardar varias tandas de 5 minutos).\n\n' +
    'Después tendrás que enviar a cada cliente su link y su código nuevos. ¿Continuar?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  var rows = sh.getRange(2, 1, last - 1, NCOL).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (!String(rows[i][COL.cliente - 1]).trim()) continue;
    var clave = claveLink_();
    rows[i][COL.clave - 1] = clave;
    rows[i][COL.codigo - 1] = codigo_();
    rows[i][COL.tablero - 1] = CFG.LINK_BASE + clave + '/';
    sh.getRange(i + 2, 1, 1, 6).setValues([rows[i].slice(0, 6)]);
    sh.getRange(i + 2, COL.estado).setValue('Accesos renovados: falta publicar');
    sh.getRange(i + 2, COL.prueba).setValue('');
  }
  SpreadsheetApp.flush();
  limpiarSitio_();
  procesar_(null, false);
  ui.alert('Listo. Si quedaron clientes "Pendiente", se publican solos en un minuto. Envía a cada cliente su link (columna E) y, por otro canal, su código (columna F).');
}

/** Da un código y un link nuevos SOLO al cliente de la fila seleccionada (por ejemplo, si se le filtró el código).
 *  Borra su tablero viejo del sitio y publica el nuevo. Los demás clientes no cambian. */
function renovarSeleccionado() {
  var ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActiveSheet();
  if (sh.getSheetId() !== hoja_().getSheetId()) { ui.alert('Ve a la pestaña de clientes y selecciona la fila del cliente.'); return; }
  var fila = sh.getActiveRange().getRow();
  if (fila < 2) { ui.alert('Selecciona la fila del cliente al que quieres renovar el acceso.'); return; }
  var r = sh.getRange(fila, 1, 1, NCOL).getValues()[0];
  var nombre = String(r[COL.cliente - 1]).trim(), vieja = String(r[COL.clave - 1]).trim();
  if (!nombre) { ui.alert('Esa fila no tiene cliente.'); return; }
  var resp = ui.alert('Renovar acceso',
    'Vas a darle a ' + nombre + ' un código de acceso y un link NUEVOS.\n\n' +
    '• Su link y su código actuales dejan de funcionar.\n' +
    '• Los demás clientes no cambian.\n\n' +
    'Después tendrás que enviarle su link y su código nuevos. ¿Continuar?', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  var clave = claveLink_();
  sh.getRange(fila, COL.clave).setValue(clave);
  sh.getRange(fila, COL.tablero).setValue(CFG.LINK_BASE + clave + '/');
  sh.getRange(fila, COL.codigo).setValue(codigo_());
  sh.getRange(fila, COL.estado).setValue('Acceso renovado: falta publicar');
  sh.getRange(fila, COL.prueba).setValue('');
  SpreadsheetApp.flush();
  if (vieja && /^[a-z0-9][a-z0-9-]*$/.test(vieja) && vieja !== 'motor') {
    var c = {}; c[vieja + '/index.html'] = null; c[vieja + '/prueba/index.html'] = null;
    try { publicarCambios_(c, 'Retira tablero renovado'); }
    catch (e) { ui.alert('El código y el link ya cambiaron, pero no pude borrar el tablero viejo: ' + e.message + '\nAvísame.'); return; }
  }
  procesar_(fila, false);
  SpreadsheetApp.flush();  // sin esto se lee el estado de antes de procesar
  var estado = String(hoja_().getRange(fila, COL.estado).getValue());
  ui.alert(nombre + ': ' + (estado.indexOf('publicado') >= 0 ? 'listo, ya tiene su tablero nuevo.' : estado) +
    '\n\nEnvíale su link (columna E) y, por otro canal, su código (columna F).');
}

/** Borra del sitio todo tablero cuya carpeta no corresponda a un cliente activo de la hoja */
function limpiarSitio_() {
  var sh = hoja_(), last = sh.getLastRow(), vivos = {};
  if (last >= 2) sh.getRange(2, 1, last - 1, NCOL).getValues().forEach(function (r) {
    if (String(r[COL.cliente - 1]).trim() && String(r[COL.activo - 1]).toUpperCase().trim() !== 'NO') vivos[String(r[COL.clave - 1]).trim()] = 1;
  });
  var cambios = {};
  listarSitio_().forEach(function (p) {
    var top = p.split('/')[0];
    if (/^[^\/]+\/(prueba\/)?index\.html$/.test(p) && top !== 'motor' && !vivos[top]) cambios[p] = null;
  });
  if (Object.keys(cambios).length) publicarCambios_(cambios, 'Retira tableros que ya no corresponden');
}
function folderId_(url) { var m = /folders\/([A-Za-z0-9_-]+)/.exec(String(url)) || /id=([A-Za-z0-9_-]+)/.exec(String(url)); return m ? m[1] : String(url).trim(); }

function procesarCliente_(r, tasas, desdeCero) {
  var folder = DriveApp.getFolderById(folderId_(r[COL.carpeta - 1]));
  var datos = desdeCero ? { files: {}, cat: null } : (leerJson_(folder, CFG.DATA_NAME) || { files: {}, cat: null });
  var vistos = {}, it = folder.getFiles(), hayCambios = desdeCero, vistoEq = false, vistoBal = false;
  while (it.hasNext()) {
    var f = it.next(), name = f.getName(), id = f.getId(), mod = f.getLastUpdated().getTime();
    if (name.charAt(0) === '_') continue;
    if (!/\.(xls|xlsx)$/i.test(name) && f.getMimeType() !== MimeType.GOOGLE_SHEETS) continue;
    if (/equivalenc/i.test(name)) {  // cuentas de un sistema o contador anterior -> cuenta del plan nuevo
      if (!datos.eq || datos.eq.id !== id || datos.eq.mod !== mod) { datos.eq = { id: id, mod: mod, map: leerEquivalencias_(leerCeldas_(f)) }; hayCambios = true; }
      vistoEq = true;
      continue;
    }
    if (/balance/i.test(name)) {  // balance de comprobación del sistema anterior: compras, saldo de inventario y costos que no están en los mayores
      if (!datos.bal || datos.bal.id !== id || datos.bal.mod !== mod) { datos.bal = leerBalance_(leerCeldas_(f), name); datos.bal.id = id; datos.bal.mod = mod; hayCambios = true; }
      vistoBal = true;
      continue;
    }
    var esCat = /cat[aá]logo|plan\s*de\s*cuentas?/i.test(name), celdas = null;
    if (!esCat) {  // por si el catálogo viene con otro nombre: se reconoce por su contenido
      var prevF = datos.files[id];
      if (!(prevF && prevF.mod === mod) && !(datos.cat && datos.cat.id === id && datos.cat.mod === mod)) {
        celdas = leerCeldas_(f);
        if (!NT.parseMayor(celdas).periodo && Object.keys(NT.parseCatalog(celdas).nombres).length >= 10) esCat = true;
      } else if (datos.cat && datos.cat.id === id) esCat = true;
    }
    if (esCat) {
      if (!datos.cat || datos.cat.id !== id || datos.cat.mod !== mod) {
        var c = NT.parseCatalog(celdas || leerCeldas_(f));
        datos.cat = { id: id, mod: mod, nombres: c.nombres, empresa: c.empresa, rif: c.rif }; hayCambios = true;
      }
      continue;
    }
    vistos[id] = true;
    var prev = datos.files[id];
    if (prev && prev.mod === mod && prev.iniciales) continue;  // los guardados antes de leer saldos iniciales se releen una vez
    var L = NT.parseMayor(celdas || leerCeldas_(f));
    if (!L.periodo) throw new Error('El archivo "' + name + '" no parece un Libro Mayor de Galac ni un Mayor Analítico de Profit (no encontré el período).');
    datos.files[id] = { name: name, mod: mod, periodo: L.periodo, descuadres: L.descuadres, empresa: L.empresa, rif: L.rif, sistema: L.sistema || 'Galac', nombres: L.nombres || null,
      iniciales: L.iniciales || {}, desdeIni: L.desdeIni || L.periodo.desde,
      movs: L.movs.map(function (m) { return [m.a, m.an, m.f, m.c, m.t, m.n, m.p, m.r, m.d, m.db, m.hb]; }) };
    hayCambios = true;
  }
  Object.keys(datos.files).forEach(function (id) { if (!vistos[id]) { delete datos.files[id]; hayCambios = true; } });
  if (datos.eq && !vistoEq) { delete datos.eq; hayCambios = true; }
  if (datos.bal && !vistoBal) { delete datos.bal; hayCambios = true; }
  var eq = (datos.eq && datos.eq.map) || {};
  var cv = {};  // costo de venta que el sistema anterior ya registró (no son compras), por mes
  var ids = Object.keys(datos.files);
  if (!ids.length) return { ultimo: '', estado: 'Sin mayor cargado: sube el Libro Mayor de Galac a la carpeta' };

  // cada mes y grupo de cuentas (4, 5, 6, 7) lo aporta el archivo más reciente que lo cubre
  // (así sirven un mayor completo o varios archivos por grupo, como los de Profit)
  ids.sort(function (a, b) { return datos.files[a].mod - datos.files[b].mod; });
  var dueño = {};
  ids.forEach(function (id) {
    var p = datos.files[id].periodo, gs = {};
    datos.files[id].movs.forEach(function (x) { gs[String(x[0]).charAt(0)] = 1; });
    mesesEntre_(p.desde, p.hasta).forEach(function (m) { Object.keys(gs).forEach(function (g) { dueño[m + '|' + g] = id; }); });
  });
  var movs = [];
  ids.forEach(function (id) {
    datos.files[id].movs.forEach(function (x) {
      if (dueño[x[2].slice(0, 7) + '|' + String(x[0]).charAt(0)] === id) {
        if (eq[x[0]] && /^5/.test(x[0]) && /COSTO DE (LA )?VENTA/i.test(x[1])) cv[x[2].slice(0, 7)] = (cv[x[2].slice(0, 7)] || 0) + x[9] - x[10];
        movs.push({ a: eq[x[0]] || x[0], an: eq[x[0]] ? '' : x[1], f: x[2], c: x[3], t: x[4], n: x[5], p: x[6], r: x[7], d: x[8], db: x[9], hb: x[10] });
      }
    });
  });
  var balAviso = datos.bal ? sumarBalance_(datos.bal, datos.files, ids, movs, eq, cv) : '';
  var desc = [];
  ids.forEach(function (id) { if (datos.files[id].descuadres.length) desc = desc.concat(datos.files[id].descuadres); });

  var saldos = revisarSaldosIniciales_(datos.files, ids, dueño, movs, +String(r[COL.inicio - 1]).replace(/\D/g, '') || 1, eq);

  var cat = datos.cat || { nombres: {}, empresa: '', rif: '' };
  var sistema = ids.some(function (id) { return datos.files[id].sistema === 'Profit'; }) ? 'Profit' : 'Galac';
  // nombres: los que traen los mayores (Profit) y encima el catálogo, así conviven un sistema anterior y uno nuevo
  var nb = {}; ids.forEach(function (id) { var n = datos.files[id].nombres || {}; Object.keys(n).forEach(function (k) { nb[k] = n[k]; }); });
  Object.keys(cat.nombres).forEach(function (k) { nb[k] = cat.nombres[k]; });
  cat = { nombres: nb, empresa: cat.empresa, rif: cat.rif };
  var meta = { empresa: String(r[COL.cliente - 1]).trim() || cat.empresa || datos.files[ids[0]].empresa, rif: String(r[COL.rif - 1]).replace(/[^A-Za-z0-9]/g, '').toUpperCase(),
    inicioMes: +String(r[COL.inicio - 1]).replace(/\D/g, '') || 1, hoy: Utilities.formatDate(new Date(), 'America/Caracas', 'yyyy-MM-dd'),
    inv: invDeFila_(r) };
  if (meta.inv && Object.keys(cv).length) { meta.inv.cv = cv; if (datos.bal && !balAviso && datos.bal.inv) meta.inv.bal = { mes: datos.bal.fecha.slice(0, 7), saldo: datos.bal.inv.saldo }; }
  var pkg = NT.buildPackage(movs, cat.nombres, tasas.tasas, meta);
  // aviso para el cliente si faltan tasas BCV del último mes (los montos en USD de ese mes son provisionales)
  var tasaAviso = avisoTasas_(tasas.tasas, pkg.months[pkg.lastMi]);
  if (tasaAviso) { var kt = Object.keys(tasas.tasas).sort(); pkg.faltaTasas = kt[kt.length - 1] || ''; }
  pkg.metodo = String(r[COL.metodo - 1] || 'cierre').toLowerCase().indexOf('prom') === 0 ? 'p' : (String(r[COL.metodo - 1]).toLowerCase().indexOf('dia') === 0 ? 'd' : 'c');
  guardarJson_(folder, CFG.PKG_NAME, pkg);

  // Publicar en GitHub solo si cambió algo (datos, tasas, código o método)
  var pub = '', clave = String(r[COL.clave - 1]).trim();
  var clavePrueba = PropertiesService.getScriptProperties().getProperty('CLAVE_PRUEBA') || '';
  var conPrueba = !!(pkg.inv && pkg.inv.oculto && clavePrueba);
  var huella = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify([pkg.cols, pkg.mr, pkg.alerts, pkg.metodo, pkg.names, pkg.inv, pkg.empresa, pkg.faltaTasas || '']) + '|' + clave + '|' + r[COL.codigo - 1] + '|' + r[COL.rif - 1] +
    '|' + (conPrueba ? clavePrueba : '') + '|plantilla-9'));
  if (datos.pubHash !== huella) {
    try { publicarTablero_(clave, r[COL.rif - 1], r[COL.codigo - 1], pkg, conPrueba ? clavePrueba : null); datos.pubHash = huella; pub = ' · publicado'; }
    catch (e) { pub = ' · NO PUBLICADO: ' + e.message; }
  } else pub = ' · sin cambios';
  if (pkg.inv && pkg.inv.oculto && !clavePrueba) pub += ' · sin copia de prueba (falta CLAVE_PRUEBA en la configuración)';
  var prueba = !pkg.inv ? '' : (pkg.inv.oculto ? (conPrueba ? CFG.LINK_BASE + clave + '/prueba/?simular' : '') : CFG.LINK_BASE + clave + '/?simular');
  guardarJson_(folder, CFG.DATA_NAME, datos);

  var faltan = pkg.alerts.filter(function (a) { return a.s === 1; }).length;
  var estado = (desc.length ? 'REVISAR: no cuadra con ' + sistema + ' en ' + desc.join(', ') : 'OK · cuadra con ' + sistema) +
    ' · ' + pkg.alerts.length + ' alertas (' + faltan + ' faltantes)' + (datos.cat || sistema === 'Profit' ? '' : ' · falta el Catálogo de Cuentas') + saldos +
    (Object.keys(eq).length ? ' · ' + Object.keys(eq).length + ' cuentas del sistema anterior asociadas al plan nuevo' : '') +
    (pkg.inv ? ' · inventario ' + (pkg.inv.oculto ? 'EN PRUEBA (el cliente no lo ve) ' : '') + (meta.inv.cont ? 'CONTINUO' : String(pkg.inv.pct).replace('.', ',') + '% s/' + pkg.inv.base) + (pkg.inv.ii ? '' : ' (FALTA inventario inicial)') + (pkg.inv.c.length ? '' : ' (no encontré cuentas de compras)') +
      estadoConteo_(meta.inv, pkg) : '') + balAviso + tasaAviso + pub;
  return { ultimo: pkg.months[pkg.lastMi], estado: estado, prueba: prueba };
}
/**
 * Compara el saldo inicial que trae cada mayor con lo acumulado de los meses anteriores del mismo ejercicio.
 * Ej.: si ventas acumula 900.000 de enero a septiembre y el mayor de octubre dice que arranca en 901.000, avisa.
 * Si el mayor arranca justo al inicio del ejercicio, el saldo inicial de las cuentas de resultado debe ser 0.
 * Devuelve '' si todo cuadra, o el aviso para la columna Estado.
 */
function revisarSaldosIniciales_(files, ids, dueño, movs, inicioMes, eq) {
  eq = eq || {};
  var acum = {};
  movs.forEach(function (m) { var k = m.a + '|' + m.f.slice(0, 7); acum[k] = (acum[k] || 0) + m.db - m.hb; });
  var malos = [];
  ids.forEach(function (id) {
    var F = files[id], ini = F.iniciales || {}, desde = String(F.desdeIni || F.periodo.desde).slice(0, 7);
    var y = +desde.slice(0, 4), mm = +desde.slice(5, 7), ej = (mm >= inicioMes ? y : y - 1) + '-' + (inicioMes < 10 ? '0' : '') + inicioMes;
    var antes = mesesEntre_(ej + '-01', desde + '-01'); antes.pop();  // meses del ejercicio antes de este archivo
    Object.keys(ini).forEach(function (a) {
      var g = a.charAt(0);
      if (dueño[String(F.periodo.desde).slice(0, 7) + '|' + g] !== id) return;  // otro archivo más nuevo manda en esos meses
      if (antes.some(function (m) { return !dueño[m + '|' + g]; })) return;     // no tengo los meses anteriores para comparar
      if (antes.some(function (m) { return (files[dueño[m + '|' + g]].sistema || 'Galac') !== (F.sistema || 'Galac'); })) return;  // cambio de sistema o de contador: el nuevo arranca sus saldos de nuevo
      var esp = antes.reduce(function (s, m) { return s + (acum[(eq[a] || a) + '|' + m] || 0); }, 0);
      if (Math.abs(ini[a] - esp) > 0.05) malos.push({ a: a, ini: ini[a], esp: esp, archivo: F.name, cero: !antes.length });
    });
  });
  if (!malos.length) return '';
  var txt = malos.slice(0, 3).map(function (x) {
    return x.a + (x.cero ? ' arranca el ejercicio en ' + bs_(x.ini) + ' y debería ser 0 (¿falta el cierre del año anterior?)'
      : ' trae saldo inicial ' + bs_(x.ini) + ' pero lo acumulado da ' + bs_(x.esp) + ' (dif. ' + bs_(x.ini - x.esp) + ')') + ' en "' + x.archivo + '"';
  }).join('; ');
  return ' · REVISAR SALDO INICIAL: ' + txt + (malos.length > 3 ? ' y ' + (malos.length - 3) + ' cuenta(s) más' : '') +
    (malos.some(function (x) { return !x.cero; }) ? '. Si cambiaron meses anteriores, sube el mayor desde el inicio del ejercicio' : '');
}
/** Para la columna Estado: dice si el inventario final es real (hay conteo del último mes) o estimado, y qué falta si el conteo no se pudo usar */
function estadoConteo_(inv, pkg) {
  var ult = pkg.months[pkg.lastMi], k = Object.keys(inv.real)[0], f = inv.realF ? inv.realF.split('-').reverse().join('/') : '';
  if (inv.cont) {  // continuo: manda lo registrado en Galac; la hoja es el control
    if (!pkg.inv.cont) return ' · REVISAR: falta el balance del sistema anterior para saber el saldo inicial';
    var sl = pkg.inv.real[pkg.lastMi], mk = k ? pkg.months.indexOf(k) : -1, sr = mk >= 0 ? pkg.inv.real[mk] : undefined;
    return ' · inventario final según Galac a ' + ult.slice(5) + '/' + ult.slice(0, 4) + ': ' + bs_(sl) +
      (pkg.inv.sinAs.length ? ' · REVISAR: hay ventas sin asiento de inventario en ' + pkg.inv.sinAs.map(function (m) { return pkg.months[m].slice(5) + '/' + pkg.months[m].slice(0, 4); }).join(', ') : '') +
      (inv.aviso ? ' · REVISAR CONTROL: ' + inv.aviso : k !== ult ? ' · falta el control de ese mes en las columnas R y S' :
        Math.abs(sr - inv.real[k]) > 1 ? ' · REVISAR CONTROL: la columna R dice ' + bs_(inv.real[k]) : ' · coincide con la columna R');
  }
  if (inv.aviso) return ' · inventario final ESTIMADO · REVISAR CONTEO: ' + inv.aviso;
  if (pkg.inv && pkg.inv.cv && !pkg.inv.sa) {  // el costo de los primeros meses lo registró el sistema anterior: sin conteo posterior no hay inventario final
    var kl = pkg.months[Math.max.apply(null, Object.keys(pkg.inv.cv).map(Number))];
    if (!k || k < kl || k > ult) return ' · FALTA EL CONTEO para el inventario final';
  }
  if (!k) return ' · inventario final ESTIMADO';
  if (k === ult) return ' · inventario final REAL al ' + f;
  if (pkg.months.indexOf(k) < 0) return ' · inventario final ESTIMADO · REVISAR CONTEO: la fecha ' + f + ' no es de este ejercicio';
  return k > ult ? ' · inventario final ESTIMADO (el conteo es del ' + f + ' y el mayor llega a ' + ult.slice(5) + '/' + ult.slice(0, 4) + ')' : ' · inventario REAL al ' + f + ', ESTIMADO después';
}
/** Hoja "Equivalencias de cuentas": en cada fila, la cuenta anterior y la cuenta nueva (las dos primeras celdas con código 4-7) */
/** Balance de comprobación (Profit): código, nombre, saldo inicial, debe, haber, saldo. La fecha se toma del nombre del archivo (… 30-09-2026.xls) */
function leerBalance_(rows, nombre) {
  var m = /(\d{1,2})[-_. ](\d{1,2})[-_. ](\d{4})/.exec(nombre), b = { fecha: m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '', inv: null, costos: [] };
  rows.forEach(function (v) {
    var c = v.filter(function (x) { return x !== '' && x != null; });
    if (c.length < 6 || !/^\d(\.\d+){2,}$/.test(String(c[0]).trim())) return;
    var a = String(c[0]).trim(), n = String(c[1]).trim(), x = c.slice(2, 6).map(function (y) { return Math.round((typeof y === 'number' ? y : +y || 0) * 100) / 100; });
    if (a.charAt(0) === '1' && /INVENTARIO/i.test(n)) {
      b.inv = b.inv || { ini: 0, compras: 0, salidas: 0, saldo: 0 };
      b.inv.ini += x[0]; b.inv.compras += x[1]; b.inv.salidas += x[2]; b.inv.saldo += x[3];
    } else if (a.charAt(0) === '5' && x[1] - x[2]) b.costos.push([a, n, Math.round((x[1] - x[2]) * 100) / 100]);
  });
  return b;
}
/** Agrega los costos del balance cuyo mayor no se cargó (con fecha del balance) y comprueba que el inventario cuadre con el costo registrado. Devuelve un aviso o '' */
function sumarBalance_(bal, files, ids, movs, eq, cv) {
  if (!bal.fecha) return ' · REVISAR BALANCE: falta la fecha en el nombre del archivo (ej. Balance 30-09-2026.xls)';
  var hay = {}; ids.forEach(function (id) { files[id].movs.forEach(function (x) { hay[x[0]] = 1; }); });
  var s = 0; Object.keys(cv).forEach(function (k) { if (k <= bal.fecha.slice(0, 7)) s += cv[k]; });
  if (bal.inv && Math.abs(bal.inv.salidas - s) > 1) return ' · REVISAR BALANCE: las salidas de inventario no cuadran con el costo de venta de los mayores';
  bal.costos.forEach(function (c) {
    if (!hay[c[0]]) movs.push({ a: eq[c[0]] || c[0], an: eq[c[0]] ? '' : c[1], f: bal.fecha, c: 'BALANCE', t: '', n: '', p: '', r: '', d: c[1] + ' - acumulado del ejercicio según balance de comprobación', db: c[2], hb: 0 });
  });
  return '';
}
function leerEquivalencias_(rows) {
  var map = {};
  rows.forEach(function (v) {
    var cs = v.map(function (x) { return String(x).trim(); }).filter(function (x) { return /^[4-7](\.\d+)+$/.test(x); });
    if (cs.length >= 2 && cs[0] !== cs[1]) map[cs[0]] = cs[1];
  });
  return map;
}
/** Avisa si las tasas BCV cargadas no llegan al último día hábil del último mes con datos (el USD de ese mes saldría incompleto) */
function avisoTasas_(tasas, mes) {
  if (!mes) return '';
  var ks = Object.keys(tasas).sort(), ult = ks[ks.length - 1] || '';
  var y = +mes.slice(0, 4), m = +mes.slice(5, 7), d = new Date(y, m, 0);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() - 1);
  var habil = mes + '-' + (d.getDate() < 10 ? '0' : '') + d.getDate();
  if (ult >= habil) return '';
  return ' · FALTAN TASAS BCV: la última cargada es del ' + (ult ? ult.split('-').reverse().join('/') : '—') + ' y hay datos hasta ' + mes.slice(5, 7) + '/' + mes.slice(0, 4) + ' (sube las tasas a la carpeta de Tasas)';
}
/** 1234567.8 -> "1.234.567,80" (signo según debe - haber) */
function bs_(n) {
  var p = Math.abs(n).toFixed(2).split('.');
  return (n < -0.004 ? '-' : '') + p[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + p[1];
}
function mesesEntre_(d, h) { var y = +d.slice(0, 4), m = +d.slice(5, 7), out = []; while ((y + '-' + (m < 10 ? '0' : '') + m) <= h.slice(0, 7)) { out.push(y + '-' + (m < 10 ? '0' : '') + m); m++; if (m === 13) { y++; m = 1; } } return out; }

/** Convierte .xls/.xlsx a Hoja de Google temporal y devuelve sus celdas */
function leerCeldas_(file) {
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) return SpreadsheetApp.openById(file.getId()).getSheets()[0].getDataRange().getValues();
  var tmp = Drive.Files.create({ name: '_tmp ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS, parents: [CFG.ROOT_ID] }, file.getBlob());
  try { return SpreadsheetApp.openById(tmp.id).getSheets()[0].getDataRange().getValues(); }
  finally { Drive.Files.remove(tmp.id); }
}
function leerJson_(folder, name) { var it = folder.getFilesByName(name); return it.hasNext() ? JSON.parse(it.next().getBlob().getDataAsString()) : null; }
function guardarJson_(folder, name, obj) {
  var txt = JSON.stringify(obj), it = folder.getFilesByName(name);
  if (it.hasNext()) it.next().setContent(txt); else folder.createFile(name, txt, 'application/json');
}

/* ===================== TASAS ===================== */
function cargarTasas_() {
  var folder = DriveApp.getFolderById(CFG.TASAS_ID), it = folder.getFiles(), base = [], corr = [];
  while (it.hasNext()) {
    var f = it.next(), name = f.getName(), t = {};
    if (/\.(xls|xlsx)$/i.test(name) || f.getMimeType() === MimeType.GOOGLE_SHEETS) t = NT.parseRates(leerCeldas_(f), 'dmy');
    else if (/\.(txt|csv)$/i.test(name) || /^text\//.test(f.getMimeType())) {
      var rows = f.getBlob().getDataAsString('UTF-8').split(/\r?\n/).map(function (l) { return l.split(/\t|;/); });
      t = NT.parseRates(rows, 'dmy');
    } else continue;
    (/correcc/i.test(name) ? corr : base).push({ mod: f.getLastUpdated().getTime(), t: t });
  }
  base.sort(function (a, b) { return a.mod - b.mod; });
  var tasas = {};
  base.concat(corr).forEach(function (x) { for (var k in x.t) tasas[k] = x.t[k]; });
  return { tasas: tasas, avisos: NT.rateChecks(tasas) };
}
function escribirTasas_(tasas) {
  var ss = SpreadsheetApp.openById(CFG.SHEET_ID), sh = ss.getSheetByName('Tasas') || ss.insertSheet('Tasas');
  var ks = Object.keys(tasas.tasas).sort(), ult = ks[ks.length - 1];
  sh.clear();
  sh.getRange(1, 1, 4, 2).setValues([
    ['Última tasa cargada', ult ? ult.split('-').reverse().join('/') + ' · Bs ' + String(tasas.tasas[ult]).replace('.', ',') : 'Sin tasas'],
    ['Días cargados', ks.length],
    ['Saltos mayores a 5% (revisar)', tasas.avisos.length ? tasas.avisos.map(function (k) { return k.split('-').reverse().join('/'); }).join(', ') : 'Ninguno'],
    ['Revisado', new Date()]]);
  sh.setColumnWidth(1, 220); sh.setColumnWidth(2, 520);
}

function include(n) { return HtmlService.createHtmlOutputFromFile(n).getContent(); }
