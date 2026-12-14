/**
 * Soporte IT · ACME — backend (Google Apps Script)
 *
 * Qué hace:
 *  - Lee y escribe los tickets de "ACME/ACME2 - Tareas realizadas".
 *  - Muestra y responde Gmail de la cuenta que despliega la app.
 *  - Muestra Slack y envía mensajes con un token de usuario guardado en Script Properties.
 *  - Muestra y comenta issues de Jira Cloud (API oficial, token personal).
 *  - Inventario de hardware y mapa Usuario → Sector, con historial de cambios.
 *
 *  - Vencimientos, altas y bajas de empleados, préstamos de equipos y proveedores.
 *
 * Seguridad:
 *  - La web app se despliega "Ejecutar como: yo" y "Quién tiene acceso: solo yo"
 *    (o el dominio). Además cada llamada valida el mail contra ALLOWED_EMAILS.
 *  - Los tokens viven en Script Properties y nunca se mandan al navegador.
 *  - Todo texto que sale hacia el navegador pasa por enmascarar_() para tapar
 *    contraseñas escritas en tickets, mails o mensajes.
 *  - Las columnas del inventario con nombres tipo "contraseña" o "clave" no se leen.
 */

// ───────────────────────── Configuración ─────────────────────────

var CONFIG = {
  TICKETS_ID: 'PEGAR_ID_PLANILLA_TICKETS',
  // Pestañas que son resúmenes (FILTER de otra pestaña): no se leen para no duplicar.
  TABS_EXCLUIDAS: ['Nuevo ticket', 'Resumen 2026'],
  EMPRESAS: ['ACME', 'ACME SUR', 'PARTNER', 'otra'],
  SLACK_CANALES_DEFAULT: 'soporte,it-interno,general',
  GMAIL_QUERY_SOPORTE_DEFAULT: 'in:inbox newer_than:30d (soporte OR ayuda OR problema OR acceso OR "no puedo" OR error)',
  INVENTARIO_COLUMNAS: ['ID', 'Tipo', 'Marca', 'Modelo', 'Nº de serie', 'Hostname', 'Asignado a', 'Sector', 'Empresa',
    'Ubicación', 'Estado', 'Fecha de compra', 'Garantía hasta', 'Sistema operativo', 'CPU', 'RAM', 'Disco', 'Notas', 'Última actualización'],
  PERSONAS_COLUMNAS: ['Usuario', 'Alias', 'Sector', 'Empresa', 'Email', 'Activo'],
  HISTORIAL_COLUMNAS: ['Fecha', 'Quién', 'Entidad', 'Acción', 'Clave', 'Detalle'],
  // Formulario "Alta de nuevo empleado" que completa RR.HH. en cada ingreso.
  ALTAS_FORM_ID: 'PEGAR_ID_PLANILLA_RESPUESTAS_ALTAS',
  ALTAS_FORM_HOJA: 'Respuestas de formulario 1',
  // Planilla "Movimientos" (stock de materiales: Resumen de Stock, Configuracion, Movimientos).
  STOCK_ID: 'PEGAR_ID_PLANILLA_STOCK',
  // Carpeta INSTRUCTIVOS (Drive) y documento "Guía de problemas frecuentes".
  INSTR_CARPETA_ID: 'PEGAR_ID_CARPETA_INSTRUCTIVOS',
  INSTR_GUIA_ID: 'PEGAR_ID_DOC_GUIA',
  INSTR_SUBCARPETA: 'Soluciones desde la app',
};

var COLUMNA_SENSIBLE_RX = /(contrase|clave|password|passwd|pwd|\bpin\b|secret|token)/i;

// ───────────────────────── Entrada web ─────────────────────────

function doGet() {
  try {
    guard_();
  } catch (e) {
    return HtmlService.createHtmlOutput('<p style="font-family:-apple-system,sans-serif;padding:40px">Acceso denegado.</p>');
  }
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Soporte IT')
    .setFaviconUrl('https://raw.githubusercontent.com/leosuarrzz/it-support-dashboard/main/docs/app-icon.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes');
}

function props_() { return PropertiesService.getScriptProperties(); }

function guard_() {
  var email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  var duenio = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  var lista = (props_().getProperty('ALLOWED_EMAILS') || duenio).toLowerCase().split(/[,\s]+/).filter(String);
  if (!email || lista.indexOf(email) === -1) throw new Error('Acceso denegado');
  return email;
}

// ───────────────────────── Utilidades ─────────────────────────

/** Tapa valores de contraseñas escritas en texto libre. */
function enmascarar_(s) {
  if (s === null || s === undefined) return '';
  s = String(s);
  return s
    .replace(/((?:contrase(?:ñ|n)a|clave|password|pass|pwd|\bpin\b)(?:\s+(?:nueva|temporal|provisoria|actual|del?\s+\w+))?\s*(?::|=|es|->|→)\s*)(\S+)/gi, '$1••••••')
    .replace(/\b(xox[abposr]-[A-Za-z0-9-]{10,})\b/g, '••••••');
}

function norm_(s) {
  return String(s || '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
}

function parseFecha_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400 * 1000));
  var m = String(v || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (!m) return null;
  var y = +m[3]; if (y < 100) y += 2000;
  return new Date(y, +m[2] - 1, +m[1]);
}

function iso_(d) {
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
}

function historial_(entidad, accion, clave, detalle) {
  try {
    var sh = hoja_(datosSS_(), 'Historial', CONFIG.HISTORIAL_COLUMNAS);
    sh.appendRow([new Date(), Session.getActiveUser().getEmail(), entidad, accion, String(clave), enmascarar_(detalle).slice(0, 2000)]);
  } catch (e) { console.warn('Historial: ' + e); }
}

/** Planilla propia de la app (Inventario, Personas, Historial). Se crea sola la primera vez. */
function datosSS_() {
  var id = props_().getProperty('DATA_SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create('Dashboard Soporte IT — Datos (no borrar)');
  props_().setProperty('DATA_SHEET_ID', ss.getId());
  hoja_(ss, 'Inventario', CONFIG.INVENTARIO_COLUMNAS);
  hoja_(ss, 'Personas', CONFIG.PERSONAS_COLUMNAS);
  hoja_(ss, 'Historial', CONFIG.HISTORIAL_COLUMNAS);
  Object.keys(COLECCIONES).forEach(function (n) { hoja_(ss, n, COLECCIONES[n].columnas); });
  var def = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  return ss;
}

function hoja_(ss, nombre, columnas) {
  var sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, columnas.length).setValues([columnas]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ───────────────────────── Bootstrap ─────────────────────────

/** Todo lo que la app necesita al abrir: tickets, personas y estado de integraciones. */
function getBootstrap() {
  var email = guard_();
  return {
    usuario: email,
    nombre: (email.split('@')[0] || '').split('.')[0],
    tickets: leerTickets_(),
    personas: leerPersonas_(),
    integraciones: estadoIntegraciones_(),
    urlTickets: 'https://docs.google.com/spreadsheets/d/' + CONFIG.TICKETS_ID + '/edit',
    urlDatos: props_().getProperty('DATA_SHEET_ID') ? 'https://docs.google.com/spreadsheets/d/' + props_().getProperty('DATA_SHEET_ID') + '/edit' : '',
    generado: new Date().toISOString(),
    prefs: getPrefs_(),
  };
}

function estadoIntegraciones_() {
  var p = props_();
  return {
    gmail: true,
    slack: !!p.getProperty('SLACK_USER_TOKEN'),
    jira: !!p.getProperty('JIRA_TOKEN'),
    jiraBase: p.getProperty('JIRA_BASE_URL') || '',
    jiraEmail: p.getProperty('JIRA_EMAIL') || '',
    jiraJql: p.getProperty('JIRA_TOKEN') ? jiraExtra_() : '',
    slackCanales: p.getProperty('SLACK_CANALES') || CONFIG.SLACK_CANALES_DEFAULT,
    gmailQuerySoporte: p.getProperty('GMAIL_QUERY_SOPORTE') || CONFIG.GMAIL_QUERY_SOPORTE_DEFAULT,
    inventarioExterno: !!p.getProperty('INVENTORY_SHEET_ID'),
    allowedEmails: p.getProperty('ALLOWED_EMAILS') || Session.getEffectiveUser().getEmail(),
    ia: iaProveedor_(p.getProperty('IA_KEY')),
  };
}

// ───────────────────────── Tickets ─────────────────────────

function leerTickets_() {
  var ss = SpreadsheetApp.openById(CONFIG.TICKETS_ID);
  var out = [];
  ss.getSheets().forEach(function (sh) {
    var nombre = sh.getName();
    if (CONFIG.TABS_EXCLUIDAS.indexOf(nombre) !== -1) return;
    if (!/^\d{4}$/.test(nombre)) return; // solo pestañas por año
    var vals = sh.getDataRange().getValues();
    var h = -1, cols = {};
    for (var i = 0; i < Math.min(4, vals.length); i++) {
      var fila = vals[i].map(function (x) { return norm_(x); });
      if (fila.indexOf('fecha') !== -1) { h = i; fila.forEach(function (c, j) { if (c && !(c in cols)) cols[c] = j; }); break; }
    }
    if (h === -1) return;
    var cTicket = 'ticket' in cols ? cols['ticket'] : cols['tarea'];
    for (var r = h + 1; r < vals.length; r++) {
      var v = vals[r];
      var texto = cTicket !== undefined ? v[cTicket] : '';
      var usuario = 'usuario' in cols ? v[cols['usuario']] : '';
      if (!texto && !usuario) continue;
      var f = parseFecha_(v[cols['fecha']]);
      out.push({
        tab: nombre,
        fila: r + 1,
        id: 'id' in cols ? String(v[cols['id']]) : String(r - h),
        fecha: iso_(f),
        empresa: 'empresa' in cols ? String(v[cols['empresa']] || '').trim() : 'ACME',
        usuario: String(usuario || '').trim(),
        estado: String('estado' in cols ? v[cols['estado']] : '').trim().toLowerCase(),
        ticket: enmascarar_(texto),
        autoriza: 'autoriza' in cols ? enmascarar_(v[cols['autoriza']]) : '',
        solucion: 'solucion' in cols ? enmascarar_(v[cols['solucion']]) : '',
      });
    }
  });
  return out;
}

/** Crea un ticket en la pestaña del año actual. */
function crearTicket(t) {
  guard_();
  if (!t || !String(t.ticket || '').trim()) throw new Error('Falta la descripción del ticket.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.openById(CONFIG.TICKETS_ID);
    var anio = String(new Date().getFullYear());
    var sh = ss.getSheetByName(anio);
    if (!sh) throw new Error('No existe la pestaña "' + anio + '" en la planilla de tickets.');
    var vals = sh.getRange(3, 1, Math.max(sh.getLastRow() - 2, 1), 1).getValues();
    var max = 0; vals.forEach(function (r) { var n = parseInt(r[0], 10); if (n > max) max = n; });
    var id = max + 1;
    var estado = t.estado === 'ok' ? 'ok' : 'pending';
    var fila = [id, new Date(), CONFIG.EMPRESAS.indexOf(t.empresa) !== -1 ? t.empresa : 'ACME',
      String(t.usuario || '').trim(), estado, String(t.ticket).trim(), String(t.autoriza || '').trim(), String(t.solucion || '').trim()];
    // Escribimos debajo de la última fila con ID (evita filas con formato vacías al final).
    var ultima = 2 + vals.filter(function (r) { return r[0] !== '' && r[0] !== null; }).length;
    sh.getRange(ultima + 1, 1, 1, fila.length).setValues([fila]);
    sh.getRange(ultima + 1, 2).setNumberFormat('dd/MM/yyyy');
    historial_('Ticket', 'crear', id, fila[3] + ' — ' + fila[5]);
    if (estado === 'ok') historial_('Ticket', 'cerrar', id, 'Creado como resuelto');
    return { id: id, fila: ultima + 1, tab: anio, fecha: iso_(new Date()) };
  } finally { lock.releaseLock(); }
}

/** Actualiza estado / solución de un ticket. Verifica que el ID de la fila coincida. */
function actualizarTicket(tab, fila, id, cambios) {
  guard_();
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = SpreadsheetApp.openById(CONFIG.TICKETS_ID).getSheetByName(tab);
    if (!sh || !/^\d{4}$/.test(tab)) throw new Error('Pestaña inválida.');
    var enc = sh.getRange(1, 1, 3, sh.getLastColumn()).getValues();
    var h = enc.findIndex(function (r) { return r.map(norm_).indexOf('fecha') !== -1; });
    if (h === -1) throw new Error('No encuentro los encabezados en "' + tab + '".');
    var cols = enc[h].map(norm_);
    if (cols.indexOf('id') !== -1) {
      var actualId = String(sh.getRange(fila, cols.indexOf('id') + 1).getValue());
      if (actualId !== String(id)) throw new Error('La planilla cambió (la fila ' + fila + ' ya no es el ticket ' + id + '). Recargá la app.');
    }
    if (cambios.estado !== undefined && ['ok', 'pending', 'esperando devolucion'].indexOf(cambios.estado) === -1) throw new Error('Estado inválido.');
    if (cambios.estado !== undefined) {
      sh.getRange(fila, cols.indexOf('estado') + 1).setValue(cambios.estado);
      historial_('Ticket', cambios.estado === 'ok' ? 'cerrar' : 'reabrir', tab + '#' + id, '');
    }
    if (cambios.solucion !== undefined && cols.indexOf('solucion') !== -1) {
      sh.getRange(fila, cols.indexOf('solucion') + 1).setValue(cambios.solucion);
      historial_('Ticket', 'solución', tab + '#' + id, cambios.solucion);
    }
    return true;
  } finally { lock.releaseLock(); }
}

/** Fechas de cierre registradas por la app (para medir tiempo de resolución). */
function getCierres() {
  guard_();
  var id = props_().getProperty('DATA_SHEET_ID'); if (!id) return [];
  var sh = SpreadsheetApp.openById(id).getSheetByName('Historial'); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return r[2] === 'Ticket' && r[3] === 'cerrar'; })
    .map(function (r) { return { fecha: iso_(r[0]), clave: String(r[4]) }; });
}

// ───────────────────────── Personas y sectores ─────────────────────────

function leerPersonas_() {
  var id = props_().getProperty('DATA_SHEET_ID'); if (!id) return [];
  var sh = SpreadsheetApp.openById(id).getSheetByName('Personas'); if (!sh || sh.getLastRow() < 2) return [];
  var vals = sh.getDataRange().getValues(); var cab = vals.shift().map(norm_);
  return vals.map(function (r, i) {
    var o = { fila: i + 2 }; cab.forEach(function (c, j) { o[c] = String(r[j] || ''); }); return o;
  });
}

/** Guarda (crea o actualiza) una persona. */
function guardarPersona(p) {
  guard_();
  var sh = hoja_(datosSS_(), 'Personas', CONFIG.PERSONAS_COLUMNAS);
  var inactivo = p.activo === false || /^no$/i.test(String(p.activo || '').trim());
  var fila = [p.usuario, p.alias || '', p.sector || '', p.empresa || '', p.email || '', inactivo ? 'no' : 'sí'];
  if (p.fila) sh.getRange(p.fila, 1, 1, fila.length).setValues([fila]); else sh.appendRow(fila);
  historial_('Persona', p.fila ? 'editar' : 'crear', p.usuario, [p.sector, p.empresa, inactivo ? 'inactiva' : ''].filter(String).join(' · '));
  return leerPersonas_();
}

/** Carga en "Personas" a todos los usuarios que aparecen en los tickets y todavía no están. */
function sembrarPersonas() {
  guard_();
  var sh = hoja_(datosSS_(), 'Personas', CONFIG.PERSONAS_COLUMNAS);
  var existentes = {};
  leerPersonas_().forEach(function (p) {
    existentes[norm_(p.usuario)] = 1;
    String(p.alias || '').split(',').forEach(function (a) { if (a.trim()) existentes[norm_(a)] = 1; });
  });
  var cuenta = {}, empresa = {};
  leerTickets_().forEach(function (t) {
    var u = norm_(t.usuario); if (!u || /^\+?\d[\d\s]+$/.test(u)) return;
    cuenta[u] = (cuenta[u] || 0) + 1; empresa[u] = t.empresa;
  });
  var nuevos = Object.keys(cuenta).filter(function (u) { return !existentes[u] && cuenta[u] >= 2; })
    .sort(function (a, b) { return cuenta[b] - cuenta[a]; })
    .map(function (u) { return [u.replace(/\b\w/g, function (c) { return c.toUpperCase(); }), '', '', empresa[u], '', 'sí']; });
  if (nuevos.length) sh.getRange(sh.getLastRow() + 1, 1, nuevos.length, nuevos[0].length).setValues(nuevos);
  return leerPersonas_();
}

// ───────────────────────── Inventario ─────────────────────────

function hojaInventario_() {
  var ext = props_().getProperty('INVENTORY_SHEET_ID');
  if (ext) {
    var ss = SpreadsheetApp.openById(ext);
    var tab = props_().getProperty('INVENTORY_TAB');
    return tab ? ss.getSheetByName(tab) : ss.getSheets()[0];
  }
  return hoja_(datosSS_(), 'Inventario', CONFIG.INVENTARIO_COLUMNAS);
}

function getInventario() {
  guard_();
  var sh = hojaInventario_();
  var vals = sh.getDataRange().getValues();
  if (!vals.length) return { columnas: [], items: [] };
  var cab = vals.shift().map(function (c) { return String(c).trim(); });
  var visibles = cab.map(function (c, j) { return { nombre: c, j: j }; })
    .filter(function (c) { return c.nombre && !COLUMNA_SENSIBLE_RX.test(c.nombre); });
  var items = vals.map(function (r, i) {
    var o = { _fila: i + 2 };
    visibles.forEach(function (c) {
      var v = r[c.j];
      o[c.nombre] = v instanceof Date ? iso_(v) : enmascarar_(v);
    });
    return o;
  }).filter(function (o) { return visibles.some(function (c) { return o[c.nombre] !== ''; }); });
  return { columnas: visibles.map(function (c) { return c.nombre; }), items: items, url: sh.getParent().getUrl() + '#gid=' + sh.getSheetId() };
}

// ───────────────────────── Stock de materiales (planilla "Movimientos") ─────────────────────────

function stockSS_() { return SpreadsheetApp.openById(props_().getProperty('STOCK_SHEET_ID') || CONFIG.STOCK_ID); }

function hojaLike_(ss, rx) {
  var l = ss.getSheets();
  for (var i = 0; i < l.length; i++) if (rx.test(norm_(l[i].getName()))) return l[i];
  return null;
}

function hojaMov_(ss) {
  var sh = hojaLike_(ss, /movimiento/);
  if (!sh) throw new Error('No encontré la pestaña Movimientos en la planilla de stock.');
  return sh;
}

function colsMov_(sh) {
  var cab = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(norm_);
  var f = function (rx) { for (var j = 0; j < cab.length; j++) if (rx.test(cab[j])) return j; return -1; };
  var c = { fecha: f(/^fecha/), material: f(/material|item|producto/), tipo: f(/^tipo/), cantidad: f(/cantidad/), persona: f(/persona|empleado|usuario/) };
  if (c.material === -1 || c.tipo === -1 || c.cantidad === -1) throw new Error('La pestaña Movimientos tiene que tener las columnas Material, Tipo y Cantidad en la fila 1.');
  return c;
}

function signoMov_(t) {
  t = norm_(t);
  return /entrada|ingreso|devol|compra/.test(t) ? 1 : /salida|entrega|asign|baja/.test(t) ? -1 : 0;
}

/** Stock por material calculado desde la pestaña Movimientos, más los últimos movimientos. */
function getStock() {
  guard_();
  var ss = stockSS_(), mov = hojaMov_(ss), c = colsMov_(mov);
  var n = mov.getLastRow();
  var vals = n > 1 ? mov.getRange(2, 1, n - 1, mov.getLastColumn()).getValues() : [];
  var materiales = [];
  var conf = hojaLike_(ss, /config/);
  if (conf && conf.getLastRow() > 0) conf.getRange(1, 1, conf.getLastRow(), 1).getValues().forEach(function (r) {
    var v = String(r[0]).trim(); if (v && materiales.indexOf(v) === -1 && !/^(item|material)$/i.test(v)) materiales.push(v);
  });
  var porItem = {}, movs = [], personas = {};
  vals.forEach(function (r, i) {
    var mat = String(r[c.material] || '').trim(); if (!mat) return;
    var cant = Number(r[c.cantidad]) || 0, tipo = String(r[c.tipo] || '').trim(), sg = signoMov_(tipo);
    var it = porItem[mat] || (porItem[mat] = { item: mat, ingresados: 0, entregados: 0 });
    if (sg > 0) it.ingresados += cant; else if (sg < 0) it.entregados += cant;
    var per = c.persona !== -1 ? String(r[c.persona] || '').trim() : '';
    if (per === '.') per = '';
    if (per) personas[per] = 1;
    var f = c.fecha !== -1 ? parseFecha_(r[c.fecha]) : null;
    movs.push({ fila: i + 2, fecha: f ? iso_(f) : '', material: mat, tipo: tipo, cantidad: cant, persona: enmascarar_(per) });
  });
  materiales.forEach(function (m) { if (!porItem[m]) porItem[m] = { item: m, ingresados: 0, entregados: 0 }; });
  var items = Object.keys(porItem).map(function (k) { var o = porItem[k]; o.stock = o.ingresados - o.entregados; return o; })
    .sort(function (a, b) { return a.item.localeCompare(b.item); });
  movs.sort(function (a, b) { return String(b.fecha).localeCompare(String(a.fecha)) || b.fila - a.fila; });
  return {
    url: ss.getUrl() + '#gid=' + mov.getSheetId(), items: items, movimientos: movs.slice(0, 300), totalMovimientos: movs.length,
    materiales: materiales.length ? materiales : items.map(function (o) { return o.item; }), personas: Object.keys(personas).sort(),
  };
}

/** Agrega una fila en Movimientos (Entrada o Salida). Escribe solo esas celdas, nunca toca fórmulas. */
function registrarMovimiento(m) {
  guard_();
  m = m || {};
  var tipo = String(m.tipo || ''), material = String(m.material || '').trim(), cant = Math.round(Number(m.cantidad));
  var persona = String(m.persona || '').trim();
  if (['Entrada', 'Salida'].indexOf(tipo) === -1) throw new Error('El tipo tiene que ser Entrada o Salida.');
  if (!material) throw new Error('Falta el material.');
  if (!(cant > 0)) throw new Error('La cantidad tiene que ser mayor a 0.');
  var fecha = new Date();
  if (/^\d{4}-\d{2}-\d{2}$/.test(m.fecha || '')) { var p = m.fecha.split('-'); fecha = new Date(+p[0], +p[1] - 1, +p[2]); }
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var ssS = stockSS_(), mov = hojaMov_(ssS), c = colsMov_(mov);
    if (m.nuevo) agregarMaterial_(ssS, material);
    var n = mov.getLastRow(), ultima = 1;
    if (n > 1) mov.getRange(2, c.material + 1, n - 1, 1).getValues().forEach(function (r, i) { if (String(r[0]).trim()) ultima = i + 2; });
    var fila = ultima + 1;
    if (c.fecha !== -1) mov.getRange(fila, c.fecha + 1).setValue(fecha);
    mov.getRange(fila, c.material + 1).setValue(material);
    mov.getRange(fila, c.tipo + 1).setValue(tipo);
    mov.getRange(fila, c.cantidad + 1).setValue(cant);
    if (c.persona !== -1 && persona) mov.getRange(fila, c.persona + 1).setValue(persona);
    historial_('Stock', 'movimiento', material, tipo + ' ' + cant + (persona ? ' · ' + persona : ''));
  } finally { lock.releaseLock(); }
  return getStock();
}

/* Material nuevo: se suma a la lista de la pestaña Configuracion (columna A), si no estaba ya. */
function agregarMaterial_(ss, material) {
  var conf = hojaLike_(ss, /config/); if (!conf) return;
  var n = Math.max(conf.getLastRow(), 1), vals = conf.getRange(1, 1, n, 1).getValues(), ultima = 0;
  for (var i = 0; i < vals.length; i++) {
    var v = String(vals[i][0]).trim();
    if (v) { ultima = i + 1; if (norm_(v) === norm_(material)) return; }
  }
  conf.getRange(ultima + 1, 1).setValue(material);
  historial_('Stock', 'material nuevo', material, 'Agregado a Configuracion');
}

/** Crea o actualiza un equipo. Nunca escribe columnas sensibles. */
function guardarEquipo(item) {
  guard_();
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = hojaInventario_();
    var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (c) { return String(c).trim(); });
    var fila = item._fila ? sh.getRange(item._fila, 1, 1, cab.length).getValues()[0] : cab.map(function () { return ''; });
    var antes = fila.slice();
    var cambios = [];
    cab.forEach(function (c, j) {
      if (!c || COLUMNA_SENSIBLE_RX.test(c) || !(c in item)) return;
      var nuevo = item[c];
      if (/fecha|garant/i.test(c) && /^\d{4}-\d{2}-\d{2}$/.test(nuevo)) { var p = nuevo.split('-'); nuevo = new Date(+p[0], +p[1] - 1, +p[2]); }
      var a = antes[j] instanceof Date ? iso_(antes[j]) : String(antes[j]);
      var n = nuevo instanceof Date ? iso_(nuevo) : String(nuevo);
      if (a !== n) { fila[j] = nuevo; cambios.push(c + ': "' + a + '" → "' + n + '"'); }
    });
    var jAct = cab.indexOf('Última actualización'); if (jAct !== -1) fila[jAct] = new Date();
    var jId = cab.indexOf('ID');
    if (!item._fila && jId !== -1 && !fila[jId]) {
      var ids = sh.getLastRow() > 1 ? sh.getRange(2, jId + 1, sh.getLastRow() - 1, 1).getValues() : [];
      var max = 0; ids.forEach(function (r) { var m = String(r[0]).match(/(\d+)$/); if (m && +m[1] > max) max = +m[1]; });
      fila[jId] = 'EQ-' + ('000' + (max + 1)).slice(-4);
    }
    var filaN = item._fila || sh.getLastRow() + 1;
    sh.getRange(filaN, 1, 1, fila.length).setValues([fila]);
    historial_('Inventario', item._fila ? 'editar' : 'crear', jId !== -1 ? fila[jId] : filaN, cambios.join('; '));
    return getInventario();
  } finally { lock.releaseLock(); }
}

// ───────────────────────── Colecciones (vencimientos, altas y bajas, préstamos, proveedores) ─────────────────────────

var COLECCIONES = {
  Vencimientos: { prefijo: 'VEN', columnas: ['ID', 'Tipo', 'Nombre', 'Proveedor', 'Cantidad', 'Costo', 'Moneda', 'Vence', 'Renovación automática', 'Responsable', 'Estado', 'Notas', 'Última actualización'] },
  Altas: { prefijo: 'AB', columnas: ['ID', 'Tipo', 'Persona', 'Empresa', 'Sector', 'Fecha', 'Estado', 'Pasos', 'Notas', 'Última actualización', 'Formulario'] },
  Prestamos: { prefijo: 'PR', columnas: ['ID', 'Equipo', 'Persona', 'Desde', 'Devolución prevista', 'Devuelto el', 'Estado', 'Notas', 'Última actualización'] },
  Licencias: { prefijo: 'LIC', columnas: ['ID', 'Producto', 'Plan', 'Persona', 'Email', 'Empresa', 'Desde', 'Estado', 'Notas', 'Última actualización'] },
  Instructivos: { prefijo: 'INS', columnas: ['ID', 'Título', 'Problema', 'Solución', 'Etiquetas', 'Ticket', 'Documento', 'Fecha', 'Última actualización'] },
  Proveedores: { prefijo: 'PV', columnas: ['ID', 'Nombre', 'Servicio', 'Contacto', 'Teléfono', 'Email', 'Web o portal', 'Horario de soporte', 'Contrato hasta', 'Notas', 'Última actualización'] },
  // Recordatorios propios: nunca se borran (los hechos quedan guardados con su fecha).
  Recordatorios: { prefijo: 'REC', columnas: ['ID', 'Recordatorio', 'Detalle', 'Fecha', 'Estado', 'Creado', 'Hecho el', 'Última actualización'] },
  // Accesos: links a las consolas de cada servicio (Slack, Microsoft, Adobe, router...). Solo links, nunca contraseñas.
  Accesos: { prefijo: 'ACC', columnas: ['ID', 'Nombre', 'Link', 'Categoría', 'Notas', 'Última actualización'] },
};

function leerColeccion_(nombre) {
  var def = COLECCIONES[nombre]; if (!def) throw new Error('Colección desconocida: ' + nombre);
  var sh = columnasCol_(hoja_(datosSS_(), nombre, def.columnas), def.columnas);
  if (sh.getLastRow() < 2) return [];
  var vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var cab = vals.shift().map(function (c) { return String(c).trim(); });
  return vals.map(function (r, i) {
    var o = { _fila: i + 2 };
    cab.forEach(function (c, j) {
      if (!c || COLUMNA_SENSIBLE_RX.test(c)) return;
      o[c] = r[j] instanceof Date ? iso_(r[j]) : enmascarar_(r[j]);
    });
    return o;
  }).filter(function (o) { return o.ID || o.Nombre || o.Persona || o.Equipo || o.Producto; });
}

/** Agrega al final las columnas nuevas que le falten a una pestaña de la app (por ejemplo "Formulario" en Altas). */
function columnasCol_(sh, columnas) {
  var n = sh.getLastColumn();
  var cab = n ? sh.getRange(1, 1, 1, n).getValues()[0].map(function (c) { return String(c).trim(); }) : [];
  var faltan = columnas.filter(function (c) { return cab.indexOf(c) === -1; });
  if (faltan.length) sh.getRange(1, n + 1, 1, faltan.length).setValues([faltan]).setFontWeight('bold');
  return sh;
}

// ───────────────────────── Formulario de ingresos (solo lectura) ─────────────────────────

var FORM_CAMPOS = [
  ['marca', /marca temporal|timestamp/i], ['solicitante', /correo|e-?mail/i], ['nombre', /nombre/i], ['ingreso', /fecha de ingreso|ingreso/i],
  ['sector', /^sector/i], ['cuentas', /^cuentas?\b/i], ['superior', /superior|responsable/i],
];

/** Lee las respuestas del formulario "Alta de nuevo empleado". Nunca escribe en esa planilla. */
function leerFormAltas_() {
  var p = props_();
  var id = p.getProperty('ALTAS_FORM_ID') || CONFIG.ALTAS_FORM_ID;
  var ss = SpreadsheetApp.openById(id);
  var sh = ss.getSheetByName(p.getProperty('ALTAS_FORM_HOJA') || CONFIG.ALTAS_FORM_HOJA) || ss.getSheets()[0];
  var url = ss.getUrl() + '#gid=' + sh.getSheetId();
  if (sh.getLastRow() < 2) return { url: url, items: [] };
  var vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  var cab = vals.shift().map(function (c) { return String(c).trim(); });
  var idx = {};
  FORM_CAMPOS.forEach(function (f) {
    idx[f[0]] = -1;
    for (var j = 0; j < cab.length; j++) if (f[1].test(cab[j]) && Object.keys(idx).every(function (k) { return idx[k] !== j; })) { idx[f[0]] = j; break; }
  });
  var txt = function (v) { return v instanceof Date ? iso_(v) : enmascarar_(v).trim(); };
  var items = [];
  vals.forEach(function (r, i) {
    var nombre = idx.nombre !== -1 ? String(r[idx.nombre] || '').trim() : '';
    if (!nombre) return;
    var marca = idx.marca !== -1 ? r[idx.marca] : null;
    var fIng = idx.ingreso !== -1 ? r[idx.ingreso] : '';
    var ingreso = fIng instanceof Date ? iso_(fIng) : (parseFecha_(fIng) && /\d{1,2}\/\d{1,2}\/\d{2,4}/.test(String(fIng)) ? iso_(parseFecha_(fIng)) : '');
    var cuentas = idx.cuentas !== -1 ? txt(r[idx.cuentas]) : '';
    var campos = [];
    cab.forEach(function (c, j) {
      if (!c || j === idx.marca || COLUMNA_SENSIBLE_RX.test(c)) return;
      var v = txt(r[j]); if (v) campos.push([c, v]);
    });
    items.push({
      clave: marca instanceof Date ? 'F-' + marca.getTime() : 'F-fila' + (i + 2),
      fila: i + 2,
      marca: marca instanceof Date ? marca.toISOString() : '',
      nombre: nombre.replace(/\s+/g, ' '),
      ingreso: ingreso,
      ingresoTexto: fIng instanceof Date ? '' : String(fIng || '').trim(),
      sector: idx.sector !== -1 ? txt(r[idx.sector]) : '',
      superior: idx.superior !== -1 ? txt(r[idx.superior]) : '',
      solicitante: idx.solicitante !== -1 ? txt(r[idx.solicitante]) : '',
      cuentas: cuentas,
      empresa: /sur/i.test(cuentas) ? 'ACME SUR' : 'ACME',
      campos: campos,
    });
  });
  return { url: url, items: items };
}

/** Las colecciones de una vez (para la pantalla de inicio), más las respuestas del formulario de ingresos. */
function getColecciones() {
  guard_();
  var out = {};
  Object.keys(COLECCIONES).forEach(function (n) { out[n] = leerColeccion_(n); });
  try { out.Formulario = leerFormAltas_(); } catch (e) { out.Formulario = { items: [], error: 'No pude leer el formulario de ingresos: ' + (e.message || e) }; }
  return out;
}

/** Crea o actualiza un registro de una colección. Devuelve la colección actualizada. */
function guardarRegistro(nombre, reg) {
  guard_();
  var def = COLECCIONES[nombre]; if (!def) throw new Error('Colección desconocida.');
  if (nombre === 'Accesos') {
    var lk = String(reg.Link || '').trim();
    if (lk && !/^https?:\/\/\S+$/i.test(lk)) throw new Error('El link tiene que empezar con http:// o https://');
    if (/(contrase(ñ|n)a|password|passwd|pass|pwd|clave|pin|usuario|user)\s*[:=]/i.test(String(reg.Notas || '') + ' ' + lk) || /\/\/[^\/\s]*:[^\/\s]*@/.test(lk)) throw new Error('Acá van solo links: las contraseñas siguen en Bitwarden.');
  }
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    var sh = columnasCol_(hoja_(datosSS_(), nombre, def.columnas), def.columnas);
    var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (c) { return String(c).trim(); });
    var fila = reg._fila ? sh.getRange(reg._fila, 1, 1, cab.length).getValues()[0] : cab.map(function () { return ''; });
    cab.forEach(function (c, j) {
      if (!c || COLUMNA_SENSIBLE_RX.test(c) || !(c in reg) || c === 'ID') return;
      var v = reg[c];
      if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) { var p = v.split('-'); v = new Date(+p[0], +p[1] - 1, +p[2]); }
      fila[j] = v;
    });
    var jAct = cab.indexOf('Última actualización'); if (jAct !== -1) fila[jAct] = new Date();
    var jId = cab.indexOf('ID');
    if (jId !== -1 && !fila[jId]) {
      var max = 0;
      if (sh.getLastRow() > 1) sh.getRange(2, jId + 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { var m = String(r[0]).match(/(\d+)$/); if (m && +m[1] > max) max = +m[1]; });
      fila[jId] = def.prefijo + '-' + ('000' + (max + 1)).slice(-4);
    }
    var n = reg._fila || sh.getLastRow() + 1;
    sh.getRange(n, 1, 1, fila.length).setValues([fila]);
    historial_(nombre, reg._fila ? 'editar' : 'crear', jId !== -1 ? fila[jId] : n, JSON.stringify(reg).slice(0, 500));
    return leerColeccion_(nombre);
  } finally { lock.releaseLock(); }
}

/**
 * Borra una fila de una pestaña, solo si sigue siendo la misma que viste en la app (mismo ID o nombre).
 * Si alguien movió filas en la planilla mientras tanto, no borra nada y pide recargar.
 */
function borrarFila_(sh, fila, col, esperado, entidad) {
  fila = +fila;
  if (!(fila >= 2) || fila > sh.getLastRow()) throw new Error('Ese registro ya no existe. Recargá la página.');
  var cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (x) { return String(x).trim(); });
  var actual = sh.getRange(fila, 1, 1, cab.length).getValues()[0];
  var j = typeof col === 'number' ? col : cab.findIndex(function (x) { return col.test(x); });
  if (j !== -1 && String(actual[j] instanceof Date ? iso_(actual[j]) : actual[j]).trim() !== String(esperado || '').trim()) throw new Error('La planilla cambió mientras tanto. Recargá la página y probá de nuevo.');
  var det = {}; cab.forEach(function (x, k) { if (x && !COLUMNA_SENSIBLE_RX.test(x) && actual[k] !== '') det[x] = actual[k] instanceof Date ? iso_(actual[k]) : actual[k]; });
  sh.deleteRow(fila);
  historial_(entidad, 'borrar', esperado || fila, JSON.stringify(det).slice(0, 1500));
}

/** Borra un registro de una colección (proveedor, licencia, préstamo, vencimiento, alta o baja). */
function borrarRegistro(nombre, fila, id) {
  guard_();
  var def = COLECCIONES[nombre]; if (!def) throw new Error('Colección desconocida.');
  if (nombre === 'Recordatorios') throw new Error('Los recordatorios no se borran: marcalo como hecho y queda guardado.');
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { borrarFila_(hoja_(datosSS_(), nombre, def.columnas), fila, /^ID$/, id, nombre); return leerColeccion_(nombre); }
  finally { lock.releaseLock(); }
}

/** Borra un equipo del inventario (para errores de carga; para equipos que se van, mejor "Dar de baja"). */
function borrarEquipo(fila, id) {
  guard_();
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { borrarFila_(hojaInventario_(), fila, /^id$/i, id, 'Inventario'); return getInventario(); }
  finally { lock.releaseLock(); }
}

/** Borra una persona de la lista de Personas (no toca sus tickets). */
function borrarPersona(fila, usuario) {
  guard_();
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { borrarFila_(hoja_(datosSS_(), 'Personas', CONFIG.PERSONAS_COLUMNAS), fila, 0, usuario, 'Persona'); return leerPersonas_(); }
  finally { lock.releaseLock(); }
}

// ───────────────────────── Instructivos (Drive) ─────────────────────────

/* Anclas de cada tema del Word de la guía de IT (abren el documento en esa parte). */
var GUIA_ANCLAS = [
  // [título del tema en la guía, ancla del encabezado en Google Docs (#heading=h.ejemplo)]
  ['1 vpn', 'h.ejemplo1'], ['2 conectar impresora', 'h.ejemplo2'], ['3 pc lenta', 'h.ejemplo3'],
];

function xmlTexto_(s) {
  return String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

/** Párrafos del Word de la guía (docx o Google Doc), con marca de título. Solo lectura. */
function parrafosGuia_() {
  var f = DriveApp.getFileById(CONFIG.INSTR_GUIA_ID);
  if (f.getMimeType() === MimeType.GOOGLE_DOCS) {
    return DocumentApp.openById(f.getId()).getBody().getParagraphs().map(function (p) {
      return { t: p.getText(), h: p.getHeading() !== DocumentApp.ParagraphHeading.NORMAL };
    });
  }
  var partes = Utilities.unzip(f.getBlob().setContentType('application/zip'));
  var doc = partes.filter(function (b) { return b.getName() === 'word/document.xml'; })[0];
  if (!doc) throw new Error('El Word de la guía no tiene el formato esperado.');
  var xml = doc.getDataAsString('UTF-8');
  return xml.split('</w:p>').map(function (p) {
    var h = /<w:pStyle w:val="(Heading|Ttulo|Titulo|T\w*tulo)\d*"/i.test(p);
    var t = p.replace(/<w:tab\/>|<w:br\/>/g, ' ').match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) || [];
    return { t: xmlTexto_(t.map(function (x) { return x.replace(/<[^>]+>/g, ''); }).join('')), h: h };
  });
}

/** Divide la guía en temas: "1. OFICINA", "2. HOME OFFICE", etc. */
function seccionesGuia_() {
  var base = 'https://docs.google.com/document/d/' + CONFIG.INSTR_GUIA_ID + '/edit';
  var secs = [], cur = null, ps = parrafosGuia_();
  var conEstilos = ps.some(function (p) { return p.h && /^\d{1,2}\s*[.)-]?\s+\S/.test(String(p.t || '').trim()); });
  ps.forEach(function (p) {
    var t = String(p.t || '').replace(/\s+/g, ' ').trim(); if (!t) return;
    var letras = t.replace(/[^A-Za-zÁÉÍÓÚÑáéíóúñ]/g, ''), may = letras.replace(/[^A-ZÁÉÍÓÚÑ]/g, '');
    var mayus = letras.length > 2 && may.length / letras.length > 0.7;
    var num = /^\d{1,2}\s*[.)-]?\s+\S/.test(t);
    var esTitulo = t.length < 140 && (conEstilos ? p.h && num : num && mayus);
    if (esTitulo) {
      var n = norm_(t).replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ');
      var a = GUIA_ANCLAS.filter(function (x) { return n.indexOf(x[0]) === 0; })[0];
      cur = { titulo: t, url: base + (a ? '#heading=' + a[1] : ''), texto: '' };
      secs.push(cur);
    } else if (cur && cur.texto.length < 1800) {
      cur.texto += (cur.texto ? '\n' : '') + taparCredenciales_(t);
    }
  });
  secs.forEach(function (s) { s.texto = s.texto.slice(0, 1800); });
  return secs;
}

/** En la guía se tapa todo lo que sigue a una palabra de credencial en la misma línea (clave, contraseña, password, pin). */
function taparCredenciales_(t) {
  return enmascarar_(t).replace(/(contrase(?:ñ|n)as?|claves?|password|passwd|pass|pwd|\bpin\b)\b[^\n]*/gi, '$1 ••••••');
}

/* ───────────── Backup de VMs (solo lectura) ─────────────
   El día 15 de cada mes a las 2:00 Cloud Scheduler crea una imagen de máquina de cada VM.
   Acá solo se listan (machineImages.list) con el token del usuario: el token nunca sale del servidor. */
var BACKUP_VM = { proyecto: 'mi-proyecto-gcp', dia: 15, vms: [['backend-1', 'Backend'], ['frontend-1', 'Frontend']] };

function getBackupsVM(forzar) {
  guard_();
  var cache = CacheService.getUserCache(), k = 'backup_vm_v1', tz = 'America/Montevideo';
  if (!forzar) { try { var c = JSON.parse(cache.get(k) || 'null'); if (c) return c; } catch (e) { /* sin cache */ } }
  var P = BACKUP_VM.proyecto, out = {
    consola: 'https://console.cloud.google.com/compute/machineImages?project=' + P,
    scheduler: 'https://console.cloud.google.com/cloudscheduler?project=' + P,
    vms: [], leido: new Date().toISOString()
  };
  var base = 'https://compute.googleapis.com/compute/v1/projects/' + P + '/global/machineImages?maxResults=500'
    + '&fields=' + encodeURIComponent('items(name,status,creationTimestamp,sourceInstance,labels),nextPageToken');
  var imgs = [], pt = '', vueltas = 0, conProyecto = false;
  while (true) {
    var h = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    if (conProyecto) h['x-goog-user-project'] = P;
    var r = UrlFetchApp.fetch(base + (pt ? '&pageToken=' + encodeURIComponent(pt) : ''), { headers: h, muteHttpExceptions: true });
    var code = r.getResponseCode(), txt = r.getContentText();
    if (code !== 200) {
      var msj = ''; try { msj = String(JSON.parse(txt).error.message || ''); } catch (e) { msj = txt.slice(0, 200); }
      // La API de Compute puede no estar habilitada en el proyecto propio de Apps Script: se reintenta cobrando la consulta al proyecto de las VMs.
      if (code === 403 && !conProyecto && /has not been used|is disabled|SERVICE_DISABLED/i.test(txt)) { conProyecto = true; continue; }
      if (code === 403 && /scope/i.test(txt)) out.error = 'Falta autorizar la app para leer Google Cloud: recargala y aceptá el permiso nuevo.';
      else if (code === 403 && conProyecto && /serviceusage|USER_PROJECT_DENIED/i.test(txt)) out.error = 'Falta permiso para consultar la API de Compute desde el proyecto de las VMs (serviceusage.services.use).';
      else if (code === 403 || code === 401) out.error = 'Falta permiso de lectura en Google Cloud (rol verImagenesVM).';
      else out.error = 'No pude leer las imágenes de Google Cloud (código ' + code + ').';
      console.warn('Backup VMs ' + code + ': ' + msj);
      try { cache.put(k, JSON.stringify(out), 120); } catch (e) { /* sin cache */ }
      return out;
    }
    var j = JSON.parse(txt);
    (j.items || []).forEach(function (m) {
      imgs.push({ nombre: m.name, estado: m.status, creada: m.creationTimestamp, origen: String(m.sourceInstance || ''),
        auto: !!(m.labels && m.labels['creado-por'] === 'backup-automatico') });
    });
    pt = j.nextPageToken || '';
    if (!pt || ++vueltas >= 20) break;
  }
  var ahora = new Date(), mes = Utilities.formatDate(ahora, tz, 'yyyy-MM'),
    dia = +Utilities.formatDate(ahora, tz, 'd'), hora = +Utilities.formatDate(ahora, tz, 'H');
  // Antes del día 15 a las 3:00 todavía no corresponde que exista la imagen del mes (se crea a las 2:00).
  var antes = dia < BACKUP_VM.dia || (dia === BACKUP_VM.dia && hora < 3);
  out.vms = BACKUP_VM.vms.map(function (v) {
    var mias = imgs.filter(function (m) { return /\/instances\/([^/]+)$/.test(m.origen) && m.origen.split('/').pop() === v[0]; })
      .sort(function (a, b) { return String(b.creada).localeCompare(String(a.creada)); });
    var delMes = mias.filter(function (m) { return Utilities.formatDate(new Date(m.creada), tz, 'yyyy-MM') === mes; })[0] || null;
    var ultima = mias[0] || null, estado;
    if (delMes) estado = delMes.estado === 'READY' ? 'ok' : /^(CREATING|UPLOADING)$/.test(delMes.estado) ? 'creando' : 'falta';
    else estado = antes ? 'espera' : 'falta';
    var lim = function (m) { return m ? { nombre: m.nombre, estado: m.estado, creada: m.creada, auto: m.auto } : null; };
    return { vm: v[0], nombre: v[1], estado: estado, delMes: lim(delMes), ultima: lim(ultima), total: mias.length };
  });
  out.dia = BACKUP_VM.dia;
  try { cache.put(k, JSON.stringify(out), 600); } catch (e) { /* sin cache */ }
  return out;
}

function carpetaInstr_() { return DriveApp.getFolderById(CONFIG.INSTR_CARPETA_ID); }

/** Guía de IT por temas, carpetas y archivos de INSTRUCTIVOS y soluciones guardadas desde la app. */
function getInstructivos(forzar) {
  guard_();
  var cache = CacheService.getScriptCache(), out = null;
  if (!forzar) { try { out = JSON.parse(cache.get('instr_v2') || 'null'); } catch (e) { out = null; } }
  if (!out) {
    out = { guiaUrl: 'https://docs.google.com/document/d/' + CONFIG.INSTR_GUIA_ID + '/edit', carpetaUrl: 'https://drive.google.com/drive/folders/' + CONFIG.INSTR_CARPETA_ID, secciones: [], archivos: [], errores: [] };
    try { out.secciones = seccionesGuia_(); } catch (e) { out.errores.push('No pude leer la guía de IT: ' + (e.message || e)); }
    try {
      var c = carpetaInstr_(), it = c.getFolders();
      while (it.hasNext()) { var d = it.next(); out.archivos.push({ nombre: d.getName(), url: d.getUrl(), carpeta: true }); }
      var fs = c.getFiles();
      while (fs.hasNext()) { var f = fs.next(); if (f.getId() === CONFIG.INSTR_GUIA_ID) continue; out.archivos.push({ nombre: f.getName(), url: f.getUrl(), tipo: f.getMimeType() }); }
      out.archivos.sort(function (a, b) { return (b.carpeta ? 1 : 0) - (a.carpeta ? 1 : 0) || a.nombre.localeCompare(b.nombre); });
    } catch (e) { out.errores.push('No pude leer la carpeta Instructivos: ' + (e.message || e)); }
    out.leido = new Date().toISOString();
    try { if (!out.errores.length) cache.put('instr_v2', JSON.stringify(out), 21600); } catch (e) { console.warn('Cache instructivos: ' + e); }
  }
  out.soluciones = leerColeccion_('Instructivos');
  return out;
}

/** Crea un documento con el problema y la solución en INSTRUCTIVOS › Soluciones desde la app y lo registra en la planilla de la app. */
/** Capturas y archivos del instructivo: las imágenes van dentro del documento; el resto se guarda en la subcarpeta Adjuntos y queda un link. */
function instrAdjuntos_(b, adj, dest, titulo) {
  adj = (adj || []).filter(function (a) { return a && a.b64; }).slice(0, 10);
  if (!adj.length) return;
  var total = adj.reduce(function (t, a) { return t + String(a.b64).length * 0.75; }, 0);
  if (total > 20 * 1048576) throw new Error('Los adjuntos superan los 20 MB.');
  b.appendParagraph('Capturas y adjuntos').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  var carpeta = null;
  adj.forEach(function (a) {
    var nombre = String(a.nombre || 'archivo').slice(0, 120), tipo = String(a.tipo || 'application/octet-stream');
    var blob = Utilities.newBlob(Utilities.base64Decode(a.b64), tipo, nombre);
    if (/^image\/(png|jpe?g|gif)$/i.test(tipo)) {
      try {
        var img = b.appendParagraph('').appendInlineImage(blob), w = img.getWidth(), h = img.getHeight();
        if (w > 600) { img.setWidth(600).setHeight(Math.round(h * 600 / w)); }
        b.appendParagraph(nombre).editAsText().setItalic(true).setFontSize(9);
        return;
      } catch (e) { console.warn('Imagen ' + nombre + ': ' + e); }
    }
    if (!carpeta) { var it = dest.getFoldersByName('Adjuntos'); carpeta = it.hasNext() ? it.next() : dest.createFolder('Adjuntos'); }
    var f = carpeta.createFile(blob.setName(String(titulo).slice(0, 60) + ' - ' + nombre));
    b.appendParagraph('📎 ' + nombre).setLinkUrl(f.getUrl());
  });
}

function guardarInstructivo(d) {
  guard_();
  d = d || {};
  var tituloDoc = String(d.titulo || '').trim(), sol = String(d.solucion || '').trim();
  if (!tituloDoc || !sol) throw new Error('Faltan el título o la solución.');
  var prob = enmascarar_(String(d.problema || '').trim()), solM = enmascarar_(sol), claves = String(d.claves || '').trim();
  var padre = carpetaInstr_(), it = padre.getFoldersByName(CONFIG.INSTR_SUBCARPETA);
  var dest = it.hasNext() ? it.next() : padre.createFolder(CONFIG.INSTR_SUBCARPETA);
  var doc = DocumentApp.create(tituloDoc.slice(0, 120));
  var b = doc.getBody();
  b.appendParagraph(tituloDoc).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  b.appendParagraph('Problema').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  (prob || '—').split(/\n+/).forEach(function (l) { if (l.trim()) b.appendParagraph(l.trim()); });
  b.appendParagraph('Cómo se resolvió').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  solM.split(/\n+/).forEach(function (l) { if (l.trim()) b.appendListItem(l.trim().replace(/^\d+[.)]\s*/, '')).setGlyphType(DocumentApp.GlyphType.NUMBER); });
  var verif = enmascarar_(String(d.verificacion || '').trim()), notas = enmascarar_(String(d.notas || '').trim());
  if (verif) { b.appendParagraph('Cómo comprobar que quedó resuelto').setHeading(DocumentApp.ParagraphHeading.HEADING2); verif.split(/\n+/).forEach(function (l) { if (l.trim()) b.appendParagraph(l.trim()); }); }
  if (notas) { b.appendParagraph('Si vuelve a pasar').setHeading(DocumentApp.ParagraphHeading.HEADING2); notas.split(/\n+/).forEach(function (l) { if (l.trim()) b.appendParagraph(l.trim()); }); }
  instrAdjuntos_(b, d.adjuntos, dest, tituloDoc);
  b.appendParagraph('Datos').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  b.appendParagraph('Ticket: ' + (d.ticket || '—') + '\nFecha: ' + Utilities.formatDate(new Date(), 'America/Montevideo', 'dd/MM/yyyy') + '\nEtiquetas: ' + (claves || '—') + '\nGuardado desde el dashboard de Soporte IT.');
  var p0 = b.getParagraphs()[0]; if (p0 && !p0.getText()) p0.removeFromParent();
  doc.saveAndClose();
  var file = DriveApp.getFileById(doc.getId()); file.moveTo(dest);
  guardarRegistro('Instructivos', { 'Título': tituloDoc, Problema: prob, 'Solución': solM, Etiquetas: claves, Ticket: String(d.ticket || ''), Documento: file.getUrl(), Fecha: iso_(new Date()).slice(0, 10) });
  historial_('Instructivos', 'crear documento', tituloDoc, file.getUrl());
  return { url: file.getUrl(), carpetaUrl: dest.getUrl(), soluciones: leerColeccion_('Instructivos') };
}

// ───────────────────────── IA para instructivos ─────────────────────────

/* La clave vive en Script Properties (IA_KEY) y nunca vuelve al navegador. El proveedor sale del formato de la clave. */
function iaProveedor_(k) { k = String(k || '').trim(); return /^sk-ant-/.test(k) ? 'claude' : /^(AIza|AQ\.)/.test(k) ? 'gemini' : ''; }

var IA_ESQUEMA = {
  type: 'object', additionalProperties: false,
  required: ['titulo', 'sintomas', 'causa', 'pasos', 'verificacion', 'siVuelve', 'etiquetas'],
  properties: {
    titulo: { type: 'string' }, sintomas: { type: 'string' }, causa: { type: 'string' },
    pasos: { type: 'array', items: { type: 'string' } },
    verificacion: { type: 'string' }, siVuelve: { type: 'string' },
    etiquetas: { type: 'array', items: { type: 'string' } },
  },
};

var IA_SISTEMA = [
  'Sos un técnico de soporte IT con experiencia que pasa en limpio la base de conocimiento interna del equipo de IT de una empresa financiera en Uruguay.',
  'Te paso el texto de un ticket y las notas que dejó el técnico al resolverlo. Tu trabajo es pasarlas en limpio y ordenarlas, NO resumirlas ni reescribirlas a tu manera.',
  '',
  'Lo más importante:',
  '- Respetá lo que escribió el técnico: su contenido, su orden y, en lo posible, sus palabras. Corregí ortografía, puntuación y redacción, y separá en pasos, pero no saques nada ni lo cambies por otra cosa.',
  '- No acortes. El instructivo tiene que quedar igual de largo o más largo que las notas, nunca más corto. Cada cosa que dicen las notas tiene que estar.',
  '- Podés agregar, sin quitar: aclarar dónde está una opción, un paso estándar obvio que falte o un detalle que ayude a otro técnico. No agregues teoría ni explicaciones largas.',
  '- Mantené tal cual las herramientas (por ejemplo ScreenConnect), las convenciones de nombres (por ejemplo UY___ o ACME2___), los nombres de equipos, rutas de menú y las empresas del grupo (ACME, ACME2, ACME SUR). Si algo cambia según la empresa o el caso, escribilo explícito en el paso.',
  '',
  'Campos:',
  '- titulo: qué se resuelve, en menos de 70 caracteres (por ejemplo "Outlook no abre: recrear el perfil de correo"). Si el técnico ya puso un título que sirve, usalo.',
  '- sintomas: el problema tal como lo describe el ticket o el técnico, completo y prolijo. causa: por qué pasa, solo si las notas lo dicen o es obvio; si no, vacío.',
  '- pasos: en el mismo orden que las notas. Cada paso de las notas es al menos un paso; si una línea tiene varias acciones, separalas. Incluí las aclaraciones del técnico dentro del paso que corresponde. No numeres, la numeración la pone el documento.',
  '- verificacion y siVuelve: solo lo que digan las notas o lo que se deduzca directo de ellas; si no hay nada útil, vacío.',
  '- etiquetas: de 2 a 5 palabras clave en minúscula (por ejemplo outlook, vpn, impresora).',
  '',
  'Reglas:',
  '- Español rioplatense (vos, no tú), tono profesional y claro.',
  '- No inventes nombres de servidores, rutas de red, direcciones IP, usuarios, licencias ni datos internos que no estén en el texto.',
  '- Nunca escribas contraseñas, códigos ni claves, aunque aparezcan en el texto: poné "la contraseña correspondiente".',
  '- No incluyas nombres de personas; hablá de "el usuario".',
  '- Antes de responder, compará con las notas: si falta algún dato o algún paso, agregalo.',
].join('\n');

/** Redacta un instructivo prolijo a partir de las notas rápidas. No guarda nada: devuelve el texto para que lo revises en el formulario. */
function mejorarInstructivo(d) {
  guard_();
  d = d || {};
  var key = props_().getProperty('IA_KEY'), prov = iaProveedor_(key);
  if (!prov) throw new Error('Falta la clave de IA. Cargala en Ajustes › IA para instructivos.');
  var notas = String(d.solucion || '').trim();
  if (notas.length < 8) throw new Error('Escribí primero, aunque sea por arriba, cómo lo resolviste.');
  var texto = [
    'Título provisorio: ' + enmascarar_(String(d.titulo || '').trim() || '—'),
    'Texto del ticket o problema: ' + enmascarar_(String(d.problema || '').trim() || '—'),
    'Notas del técnico sobre cómo lo resolvió: ' + enmascarar_(notas),
    'Etiquetas sugeridas: ' + (String(d.claves || '').trim() || '—'),
  ].join('\n\n').slice(0, 12000);
  var r = prov === 'claude' ? iaClaude_(key, texto) : iaGemini_(key, texto);
  // Si la IA resumió de más (los pasos quedaron mucho más cortos que las notas), se le pide una vez más que no corte nada.
  if ((r.pasos || []).join(' ').length < notas.length * 0.8) {
    var texto2 = texto + '\n\nIMPORTANTE: en un intento anterior resumiste de más y se perdieron cosas. Incluí TODO lo que dicen las notas, con sus palabras; podés agregar, nunca quitar.';
    try { var r2 = prov === 'claude' ? iaClaude_(key, texto2) : iaGemini_(key, texto2); if ((r2.pasos || []).join(' ').length > (r.pasos || []).join(' ').length) r = r2; } catch (e) { console.warn('IA reintento: ' + e); }
  }
  var limpio = function (s) { return enmascarar_(String(s || '').trim()); };
  return {
    titulo: limpio(r.titulo).slice(0, 120),
    problema: [limpio(r.sintomas), r.causa ? 'Causa: ' + limpio(r.causa) : ''].filter(String).join('\n\n'),
    solucion: (r.pasos || []).map(limpio).filter(String).join('\n'),
    verificacion: limpio(r.verificacion),
    notas: limpio(r.siVuelve),
    claves: (r.etiquetas || []).map(function (e) { return String(e).toLowerCase().trim(); }).filter(String).slice(0, 6).join(', '),
    proveedor: prov,
  };
}

function iaClaude_(key, texto) {
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2026-10-21', 'anthropic-beta': 'server-side-fallback-2026-07-01' },
    payload: JSON.stringify({
      model: props_().getProperty('IA_MODELO') || 'claude-opus-5-5',
      max_tokens: 16000,
      fallbacks: 'default',
      output_config: { effort: 'low', format: { type: 'json_schema', schema: IA_ESQUEMA } },
      system: IA_SISTEMA,
      messages: [{ role: 'user', content: texto }],
    }),
  });
  var code = res.getResponseCode(), j = {};
  try { j = JSON.parse(res.getContentText()); } catch (e) {}
  if (code !== 200) throw new Error(iaError_(code, j.error && j.error.message));
  if (j.stop_reason === 'refusal') throw new Error('La IA no quiso redactar este instructivo. Probá reformulando las notas.');
  if (j.stop_reason === 'max_tokens') throw new Error('La respuesta de la IA quedó cortada. Probá con notas más cortas.');
  var t = (j.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
  try { return JSON.parse(t); } catch (e) { throw new Error('La IA devolvió algo que no pude leer. Probá de nuevo.'); }
}

function iaGemini_(key, texto) {
  var props = {}; Object.keys(IA_ESQUEMA.properties).forEach(function (k) { props[k] = IA_ESQUEMA.properties[k]; });
  // Gemini gratis a veces responde 503 ("high demand"): se reintenta y, si sigue, se prueba con otro modelo.
  var modelos = [props_().getProperty('IA_MODELO') || 'gemini-flash-latest', 'gemini-flash-lite-latest', 'gemini-2.5-flash']
    .filter(function (m, i, a) { return a.indexOf(m) === i; });
  var res, code, j;
  for (var n = 0; n < modelos.length * 2; n++) {
    res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(modelos[Math.floor(n / 2)]) + ':generateContent', iaGeminiPedido_(key, texto));
    code = res.getResponseCode(); j = {};
    try { j = JSON.parse(res.getContentText()); } catch (e) {}
    if (code === 200 || code === 401 || code === 403 || code === 400) break;
    console.warn('IA ' + modelos[Math.floor(n / 2)] + ' ' + code + ', reintento');
    if (code === 404) n++;
    Utilities.sleep(1500);
  }
  if (code !== 200) throw new Error(iaError_(code, j.error && j.error.message));
  var c = (j.candidates || [])[0];
  if (!c || !c.content) throw new Error('La IA no devolvió respuesta' + (j.promptFeedback && j.promptFeedback.blockReason ? ' (bloqueada: ' + j.promptFeedback.blockReason + ')' : '') + '. Probá reformulando las notas.');
  var t = (c.content.parts || []).map(function (p) { return p.text || ''; }).join('');
  try { return JSON.parse(t); } catch (e) { throw new Error('La IA devolvió algo que no pude leer. Probá de nuevo.'); }
}
function iaGeminiPedido_(key, texto) {
  return {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      systemInstruction: { parts: [{ text: IA_SISTEMA }] },
      contents: [{ role: 'user', parts: [{ text: texto }] }],
      generationConfig: { temperature: 0.3, responseMimeType: 'application/json', responseSchema: { type: 'OBJECT', required: IA_ESQUEMA.required, properties: {
        titulo: { type: 'STRING' }, sintomas: { type: 'STRING' }, causa: { type: 'STRING' }, pasos: { type: 'ARRAY', items: { type: 'STRING' } },
        verificacion: { type: 'STRING' }, siVuelve: { type: 'STRING' }, etiquetas: { type: 'ARRAY', items: { type: 'STRING' } } } } },
    }),
  };
}

function iaError_(code, msg) {
  console.warn('IA ' + code + ': ' + msg);
  if (code === 401 || code === 403) return 'La clave de IA no es válida o no tiene permiso. Revisala en Ajustes.';
  if (code === 503 || code === 500) return 'La IA gratuita está saturada en este momento (lo probé con 3 modelos). Probá de nuevo en unos minutos.';
  if (code === 429) return 'La IA llegó al límite de uso por ahora. Probá en un rato.';
  if (code === 400 && /credit|billing|balance/i.test(msg || '')) return 'La cuenta de IA no tiene saldo.';
  return 'La IA respondió con un error (' + code + '). Probá de nuevo en un rato.';
}

// ───────────────────────── Gmail ─────────────────────────

function getMails(filtro, pagina, busqueda) {
  guard_();
  var qs = { inbox: 'in:inbox', noleidos: 'in:inbox is:unread after:' + Math.floor(noLeidosDesde_().getTime() / 1000), todos: '-in:spam -in:trash -in:chats', destacados: 'is:starred', enviados: 'in:sent', borradores: 'in:drafts' };
  var q = filtro === 'soporte' ? estadoIntegraciones_().gmailQuerySoporte : (qs[filtro] || 'in:inbox');
  busqueda = String(busqueda || '').trim().slice(0, 300);
  if (busqueda) q = busqueda + ' -in:spam -in:trash';
  var token = typeof pagina === 'string' ? pagina : '';
  try { return mailsRapido_(q, filtro === 'enviados' && !busqueda, token); } catch (e) { console.warn('Lista rápida de mails falló, uso la lenta: ' + e); if (token) throw e; }
  return mailsLento_(q, 0);
}

/*
 * Lista rápida: pide los 25 hilos a la API de Gmail en paralelo (una sola tanda con fetchAll),
 * solo con los encabezados. Antes eran ~8 llamadas por hilo, una atrás de la otra.
 */
function mailsRapido_(q, verPara, pageToken) {
  // Se listan MENSAJES (del más nuevo al más viejo) y se agrupan por hilo: así un hilo viejo con una
  // respuesta de hoy queda arriba, como en Gmail. Threads.list ordena por cuándo empezó el hilo.
  var op = { q: q, maxResults: MAILS_POR_PAGINA }; if (pageToken) op.pageToken = pageToken;
  var lista = Gmail.Users.Messages.list('me', op), vistos = {}, ids = [];
  (lista.messages || []).forEach(function (m) { if (!vistos[m.threadId]) { vistos[m.threadId] = 1; ids.push(m.threadId); } });
  var token = ScriptApp.getOAuthToken(), cuenta = Session.getEffectiveUser().getEmail(), yo = cuenta.toLowerCase();
  var base = 'https://gmail.googleapis.com/gmail/v1/users/me/threads/';
  var resp = ids.length ? UrlFetchApp.fetchAll(ids.map(function (id) {
    return { url: base + id + '?format=metadata&metadataHeaders=From&metadataHeaders=To&metadataHeaders=Subject', headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true };
  })) : [];
  var etq = etiquetasMapa_();
  var hilos = resp.map(function (r, i) {
    if (r.getResponseCode() !== 200) throw new Error('Gmail ' + r.getResponseCode() + ' en hilo ' + ids[i]);
    var t = JSON.parse(r.getContentText()), msgs = (t.messages || []).filter(function (m) { return (m.labelIds || []).indexOf('TRASH') < 0; });
    if (!msgs.length) msgs = t.messages || [];
    var ult = msgs[msgs.length - 1], pri = msgs[0];
    var hdr = function (m, n) { var h = ((m.payload || {}).headers || []).filter(function (x) { return x.name.toLowerCase() === n; })[0]; return h ? h.value : ''; };
    var labs = {}; msgs.forEach(function (m) { (m.labelIds || []).forEach(function (l) { labs[l] = 1; }); });
    var from = hdr(ult, 'from'), deUlt = from.replace(/<.*>/, '').replace(/"/g, '').trim() || from;
    // Como Gmail: los que participaron en el hilo ("Ana, yo"), no solo el último que escribió.
    var autores = [];
    msgs.forEach(function (m) {
      var f = hdr(m, 'from'), mail = ((f.match(/<(.+)>/) || [, f])[1] || '').trim().toLowerCase();
      var nom = mail === yo ? 'yo' : (f.replace(/<.*>/, '').replace(/"/g, '').trim() || mail);
      if (nom && autores.indexOf(nom) < 0) autores.push(nom);
    });
    if (autores.length > 1) autores = autores.map(function (n) { return n === 'yo' ? n : n.split(/[\s@]/)[0]; });
    if (autores.length > 3) autores = [autores[0], '…'].concat(autores.slice(-2));
    var de = autores.length ? autores.join(', ') : deUlt;
    if (verPara) {
      var env = msgs.filter(function (m) { return (m.labelIds || []).indexOf('SENT') >= 0; }).pop() || ult;
      var para = hdr(env, 'to').split(',').map(function (x) { return x.replace(/<.*>/, '').replace(/"/g, '').trim(); }).filter(String);
      if (para.length) de = 'Para: ' + para[0] + (para.length > 1 ? ' y ' + (para.length - 1) + ' más' : '');
    }
    return {
      id: t.id,
      asunto: enmascarar_(hdr(pri, 'subject') || '(sin asunto)'),
      de: de, deUlt: deUlt,
      deEmail: (from.match(/<(.+)>/) || [, from])[1],
      fecha: new Date(+ult.internalDate).toISOString(),
      noLeido: !!labs.UNREAD, destacado: !!labs.STARRED, enBandeja: !!labs.INBOX,
      etiquetas: Object.keys(labs).filter(function (l) { return etq[l]; }).map(function (l) { return etq[l]; }),
      mensajes: msgs.length,
      extracto: enmascarar_(entidades_(ult.snippet || '')).slice(0, 220),
      url: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(cuenta) + '#all/' + t.id,
    };
  });
  return { noLeidos: contarNoLeidos_(), noLeidosDesde: noLeidosDesde_().toISOString(), hilos: hilos, mas: lista.nextPageToken || '' };
}

/*
 * Mails sin leer "del mes": los no leídos de meses anteriores se descartan del contador (los que ya viste
 * en otro lado o dejaste pasar). No se tocan en Gmail: siguen ahí, solo no suman.
 */
function noLeidosDesde_() { var d = new Date(); return new Date(d.getFullYear(), d.getMonth(), 1); }
function contarNoLeidos_() {
  var q = 'in:inbox is:unread after:' + Math.floor(noLeidosDesde_().getTime() / 1000);
  try {
    var n = 0, tok = '';
    for (var i = 0; i < 6; i++) {
      var op = { q: q, maxResults: 500 }; if (tok) op.pageToken = tok;
      var r = Gmail.Users.Threads.list('me', op);
      n += (r.threads || []).length; tok = r.nextPageToken;
      if (!tok) break;
    }
    return n;
  } catch (e) { console.warn('Contar no leídos: ' + e); return GmailApp.search(q, 0, 500).length; }
}

/* Nombres de tus etiquetas (las de sistema no se muestran). Se guardan 1 hora. */
function etiquetasMapa_() {
  var cache = CacheService.getUserCache(), c = cache.get('gmail_etq');
  if (c) return JSON.parse(c);
  var m = {}; (Gmail.Users.Labels.list('me').labels || []).forEach(function (l) { if (l.type === 'user') m[l.id] = l.name; });
  try { cache.put('gmail_etq', JSON.stringify(m), 3600); } catch (e) {}
  return m;
}

function entidades_(s) {
  return String(s).replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(+n); })
    .replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
}

/* La forma anterior, por si la API avanzada de Gmail falla. */
var MAILS_POR_PAGINA = 60;
function mailsLento_(q, desde) {
  var hilos = GmailApp.search(q, desde || 0, 25);
  var cuenta = Session.getEffectiveUser().getEmail();
  return {
    noLeidos: contarNoLeidos_(), noLeidosDesde: noLeidosDesde_().toISOString(),
    hilos: hilos.map(function (h) {
      var msgs = h.getMessages(); var ult = msgs[msgs.length - 1];
      return {
        id: h.getId(),
        asunto: enmascarar_(h.getFirstMessageSubject() || '(sin asunto)'),
        de: ult.getFrom().replace(/<.*>/, '').replace(/"/g, '').trim(),
        deEmail: (ult.getFrom().match(/<(.+)>/) || [, ult.getFrom()])[1],
        fecha: h.getLastMessageDate().toISOString(),
        noLeido: h.isUnread(),
        destacado: h.hasStarredMessages(),
        enBandeja: h.isInInbox(),
        etiquetas: h.getLabels().map(function (l) { return l.getName(); }),
        mensajes: msgs.length,
        extracto: enmascarar_(ult.getPlainBody().replace(/\s+/g, ' ').slice(0, 220)),
        url: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(cuenta) + '#all/' + h.getId(),
      };
    }),
  };
}

/**
 * Pulso: chequeo liviano que la app hace cada pocos segundos para saber si hay algo nuevo.
 * Gmail: el historyId cambia con cualquier novedad (mail nuevo, leído, enviado). Es una sola llamada.
 * Slack: el último mensaje de hasta 12 conversaciones (las de arriba de la lista + la abierta), en paralelo.
 */
function getPulso(o) {
  guard_(); o = o || {};
  var r = {};
  // soloSlack: el chequeo rápido del chat abierto no revisa el mail.
  if (!o.soloSlack) { try { r.mail = String(Gmail.Users.getProfile('me').historyId); } catch (e) { console.warn('Pulso Gmail: ' + e); } }
  var ids = (o.slack || []).filter(function (x) { return /^[A-Z0-9]{6,20}$/.test(String(x)); }).slice(0, 12);
  if (ids.length && props_().getProperty('SLACK_USER_TOKEN')) {
    try {
      var usuarios = slackUsuarios_(), yoS = ''; try { yoS = slackYo_(); } catch (e) {}
      var resps = UrlFetchApp.fetchAll(ids.map(function (id) { return slack_('conversations.history', { channel: id, limit: 1 }); }));
      r.slack = {};
      ids.forEach(function (id, i) {
        var j = {}; try { j = JSON.parse(resps[i].getContentText()); } catch (e) {}
        var m = (j.messages || [])[0];
        if (m) r.slack[id] = { texto: slackTexto_(m.text, usuarios).slice(0, 180), autor: usuarios[m.user] || m.username || '', uid: m.user || '', ts: m.ts, mio: !!yoS && m.user === yoS };
      });
    } catch (e) { console.warn('Pulso Slack: ' + e); }
  }
  // Avisos en la computadora: qué mails llegaron (solo si cambió algo en Gmail) y qué pasó en Jira.
  if (o.avisos) {
    if (r.mail && o.mailAntes && r.mail !== String(o.mailAntes)) {
      try {
        r.mailNuevos = GmailApp.search('in:inbox is:unread newer_than:1d', 0, 8).map(function (t) {
          return { id: t.getId(), de: String(t.getMessages().pop().getFrom() || '').replace(/\s*<[^>]*>\s*$/, '').replace(/"/g, '').trim(), asunto: enmascarar_(t.getFirstMessageSubject() || '(sin asunto)').slice(0, 140), fecha: t.getLastMessageDate().getTime() };
        });
      } catch (e) { console.warn('Pulso avisos mail: ' + e); }
    }
    if (+o.jiraDesde && props_().getProperty('JIRA_TOKEN')) { try { r.jira = jiraAvisos_(+o.jiraDesde); } catch (e) { console.warn('Pulso avisos Jira: ' + e); } }
  }
  // Cuándo cambió por última vez cada planilla (tickets, datos, inventario): si cambió, la app vuelve a leer esa parte.
  if (o.datos) {
    var cuando = function (id) { if (!id) return 0; try { return DriveApp.getFileById(id).getLastUpdated().getTime(); } catch (e) { return 0; } };
    var pp = props_();
    r.datos = { t: cuando(CONFIG.TICKETS_ID), d: cuando(pp.getProperty('DATA_SHEET_ID')), i: cuando(pp.getProperty('INVENTORY_SHEET_ID')) };
  }
  return r;
}

/** Tickets, personas y cierres recién leídos (para refrescar la app sin recargar la página). */
function getDatosFrescos() {
  guard_();
  var cierres = []; try { cierres = getCierres(); } catch (e) {}
  return { tickets: leerTickets_(), personas: leerPersonas_(), cierres: cierres };
}

/**
 * HTML del mail para mostrarlo con su diseño. Se muestra en un marco aislado (sin scripts ni formularios),
 * así que acá solo se sacan las partes que igual no se verían y se tapan contraseñas.
 */
function mailHtml_(m) {
  var h = '';
  try { h = m.getBody() || ''; } catch (e) { return ''; }
  if (!h || h.length > 400000) return '';
  if (!/<[a-z][\s\S]*>/i.test(h)) return '';
  h = h.replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<(iframe|object|embed|form|meta|base)\b[\s\S]*?>/gi, '')
    .replace(/<\/(iframe|object|embed|form)>/gi, '')
    .replace(/\son[a-z]+\s*=\s*("[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/(href|src)\s*=\s*(["'])\s*javascript:[^"']*\2/gi, '$1="#"');
  h = enmascarar_(h);
  if (/src\s*=\s*["']cid:/i.test(h)) {
    var imgs = imagenesEnLinea_(m.getId());
    h = h.replace(/(\ssrc\s*=\s*["'])cid:([^"']*)(["'])/gi, function (t, a, cid, b) {
      var k = cid.trim().toLowerCase(); return imgs[k] ? a + imgs[k] + b : a + b;
    });
  }
  return h.replace(/<img\b[^>]*\ssrc\s*=\s*(""|'')[^>]*>/gi, '');
}

var MAX_IMG_EN_LINEA = 4 * 1024 * 1024;
/** Imágenes pegadas dentro del mail (cid:) como data: URIs, para que se vean en la app como en Gmail. */
function imagenesEnLinea_(msgId) {
  var out = {}, total = 0;
  try {
    var msg = Gmail.Users.Messages.get('me', msgId, { format: 'full' });
    var partes = [];
    (function rec(p) { if (!p) return; partes.push(p); (p.parts || []).forEach(rec); })(msg.payload);
    partes.forEach(function (p) {
      if (!/^image\//i.test(p.mimeType || '')) return;
      var cid = '';
      (p.headers || []).forEach(function (x) { if (/^(content-id|x-attachment-id)$/i.test(x.name) && !cid) cid = String(x.value || '').replace(/[<>]/g, '').trim().toLowerCase(); });
      if (!cid || out[cid]) return;
      var tam = (p.body && p.body.size) || 0;
      if (total + tam > MAX_IMG_EN_LINEA) return;
      var data = p.body && p.body.data;
      if (!data && p.body && p.body.attachmentId) data = Gmail.Users.Messages.Attachments.get('me', msgId, p.body.attachmentId).data;
      if (!data) return;
      if (typeof data !== 'string') data = Utilities.base64Encode(data);
      data = String(data).replace(/-/g, '+').replace(/_/g, '/').replace(/\s/g, '');
      total += tam;
      out[cid] = 'data:' + p.mimeType.toLowerCase().replace(/[^a-z0-9.+\/-]/g, '') + ';base64,' + data;
    });
  } catch (e) { console.warn('No pude leer las imágenes del mail: ' + e); }
  return out;
}

function getMailHilo(id) {
  guard_();
  var h = GmailApp.getThreadById(id);
  if (!h) throw new Error('No encontré ese mail.');
  // Abrirlo en la app cuenta como leerlo, igual que en Gmail.
  try { if (h.isUnread()) h.markRead(); } catch (e) { console.warn(e); }
  return h.getMessages().filter(function (m) { return !m.isInTrash(); }).map(function (m) {
    return {
      id: m.getId(), de: m.getFrom(), para: m.getTo(), cc: m.getCc(), fecha: m.getDate().toISOString(),
      asunto: m.getSubject(), destacado: m.isStarred(), borrador: m.isDraft(),
      cuerpo: enmascarar_(m.getPlainBody().replace(/\n{3,}/g, '\n\n').slice(0, 6000)),
      html: mailHtml_(m),
      adjuntos: m.getAttachments().map(function (a) { return { nombre: a.getName(), tam: a.getSize() }; }),
    };
  });
}

/**
 * Firma de Gmail de la cuenta. GmailApp.reply() no la agrega sola (a diferencia de Gmail web),
 * así que la leemos con el servicio avanzado de Gmail (Configuración → Firma) y la pegamos al final.
 * Si en Ajustes cargaste una firma propia, esa tiene prioridad.
 */
function firmaHtml_() {
  var manual = props_().getProperty('FIRMA_HTML');
  if (manual) return manual;
  var cache = CacheService.getUserCache(), c = cache.get('firma_html');
  if (c !== null) return c;
  var html = '';
  try {
    var lista = Gmail.Users.Settings.SendAs.list('me').sendAs || [];
    var cuenta = Session.getEffectiveUser().getEmail().toLowerCase();
    var sa = lista.filter(function (x) { return x.isDefault; })[0] || lista.filter(function (x) { return (x.sendAsEmail || '').toLowerCase() === cuenta; })[0];
    html = (sa && sa.signature) || '';
  } catch (e) { console.warn('No pude leer la firma: ' + e); }
  cache.put('firma_html', html, 21600);
  return html;
}

function htmlATexto_(html) {
  return String(html || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|tr|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, '\n\n').trim();
}

function escHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Firma en texto, para mostrarla debajo del cuadro de respuesta. */
function getFirma() {
  guard_();
  return { texto: htmlATexto_(firmaHtml_()), manual: !!props_().getProperty('FIRMA_HTML') };
}

/** Responde un hilo de Gmail desde tu cuenta, con tu firma al final. */
function responderMail(id, cuerpo, todos) {
  guard_();
  cuerpo = String(cuerpo || '').trim();
  if (!cuerpo) throw new Error('El mensaje está vacío.');
  if (cuerpo.length > 20000) throw new Error('El mensaje es demasiado largo.');
  var h = GmailApp.getThreadById(id);
  if (!h) throw new Error('No encontré ese mail.');
  var firma = firmaHtml_();
  var html = '<div dir="ltr">' + escHtml_(cuerpo).replace(/\n/g, '<br>') + '</div>' +
    (firma ? '<br><div class="gmail_signature" data-smartmail="gmail_signature">' + firma + '</div>' : '');
  var texto = cuerpo + (firma ? '\n\n--\n' + htmlATexto_(firma) : '');
  if (todos) h.replyAll(texto, { htmlBody: html }); else h.reply(texto, { htmlBody: html });
  h.markRead();
  historial_('Gmail', todos ? 'responder a todos' : 'responder', h.getFirstMessageSubject(), '');
  return getMailHilo(id);
}

// ── Gmail: redactar, reenviar, adjuntos, borradores y acciones ──

var MAIL_MAX_ADJ = 20 * 1024 * 1024;
var MAIL_RX = /^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/;

/** Normaliza una lista de destinatarios ("a@x.com, Nombre <b@y.com>") y valida cada dirección. */
function destinatarios_(txt, campo) {
  var partes = String(txt || '').split(/[,;\n]+/).map(function (x) { return x.trim(); }).filter(Boolean);
  partes.forEach(function (x) {
    var mail = (x.match(/<([^>]+)>/) || [, x])[1].trim();
    if (!MAIL_RX.test(mail)) throw new Error('La dirección "' + x + '" en ' + campo + ' no es válida.');
  });
  if (partes.length > 100) throw new Error('Demasiados destinatarios en ' + campo + '.');
  return partes.join(', ');
}

function blobsAdjuntos_(adj) {
  var total = 0;
  return (adj || []).map(function (a) {
    var bytes = Utilities.base64Decode(String(a.b64 || ''));
    total += bytes.length;
    if (total > MAIL_MAX_ADJ) throw new Error('Los adjuntos superan los 20 MB. Para archivos más grandes compartí un link de Drive.');
    return Utilities.newBlob(bytes, a.tipo || 'application/octet-stream', String(a.nombre || 'archivo').slice(0, 200));
  });
}

function cuerpoHtml_(cuerpo, firma, citado) {
  return '<div dir="ltr">' + escHtml_(cuerpo).replace(/\n/g, '<br>') + '</div>' +
    (firma ? '<br><div class="gmail_signature" data-smartmail="gmail_signature">' + firma + '</div>' : '') +
    (citado || '');
}

/** Codifica un encabezado con acentos (RFC 2047). */
function encHdr_(s) {
  s = String(s || '');
  return /^[\x20-\x7e]*$/.test(s) ? s : '=?UTF-8?B?' + Utilities.base64Encode(s, Utilities.Charset.UTF_8) + '?=';
}
/** "Nombre <a@x.com>, b@y.com" con los nombres codificados si tienen acentos. */
function encDirs_(lista) {
  return String(lista || '').split(/,\s*/).filter(String).map(function (x) {
    var mm = x.match(/^\s*"?([^"<]*?)"?\s*<([^>]+)>\s*$/);
    return mm && mm[1] ? encHdr_(mm[1]) + ' <' + mm[2] + '>' : x.trim();
  }).join(', ');
}
function b64Lineas_(bytes) { return Utilities.base64Encode(bytes).replace(/.{76}/g, '$&\r\n'); }

/** Arma el mensaje MIME de una respuesta (texto + HTML + adjuntos) con los encabezados que lo enganchan al hilo. */
function mimeRespuesta_(m, o, remitente) {
  var asunto = String(m.getSubject() || '');
  if (!/^(re|rv|aw)\s*:/i.test(asunto)) asunto = 'Re: ' + asunto;
  var idMsg = String(m.getHeader('Message-ID') || m.getHeader('Message-Id') || '').trim();
  var refs = (String(m.getHeader('References') || '').trim() + ' ' + idMsg).trim();
  var B1 = 'mix_' + Utilities.getUuid().replace(/-/g, ''), B2 = 'alt_' + Utilities.getUuid().replace(/-/g, '');
  var L = [];
  if (remitente) L.push('From: ' + encDirs_(remitente));
  L.push('To: ' + encDirs_(o.para));
  if (o.cc) L.push('Cc: ' + encDirs_(o.cc));
  if (o.cco) L.push('Bcc: ' + encDirs_(o.cco));
  L.push('Subject: ' + encHdr_(asunto));
  if (idMsg) { L.push('In-Reply-To: ' + idMsg); L.push('References: ' + refs); }
  L.push('MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="' + B1 + '"', '', '--' + B1,
    'Content-Type: multipart/alternative; boundary="' + B2 + '"', '',
    '--' + B2, 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64Lineas_(Utilities.newBlob(o.texto || '').getBytes()),
    '--' + B2, 'Content-Type: text/html; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', b64Lineas_(Utilities.newBlob(o.html || '').getBytes()),
    '--' + B2 + '--');
  (o.blobs || []).forEach(function (b) {
    var n = encHdr_(b.getName() || 'archivo').replace(/"/g, '');
    L.push('--' + B1, 'Content-Type: ' + (b.getContentType() || 'application/octet-stream') + '; name="' + n + '"',
      'Content-Disposition: attachment; filename="' + n + '"', 'Content-Transfer-Encoding: base64', '', b64Lineas_(b.getBytes()));
  });
  L.push('--' + B1 + '--', '');
  return L.join('\r\n');
}

/** Responde dentro del hilo a los destinatarios elegidos (GmailApp.reply no deja elegir el Para). */
function responderEnHilo_(h, m, o) {
  var remitente = '';
  try {
    var cuenta = Session.getEffectiveUser().getEmail().toLowerCase();
    var lista = Gmail.Users.Settings.SendAs.list('me').sendAs || [];
    var sa = lista.filter(function (x) { return x.isDefault; })[0] || lista.filter(function (x) { return (x.sendAsEmail || '').toLowerCase() === cuenta; })[0];
    if (sa) remitente = sa.displayName ? sa.displayName + ' <' + sa.sendAsEmail + '>' : sa.sendAsEmail;
  } catch (e) { console.warn('No pude leer el remitente: ' + e); }
  var mime = mimeRespuesta_(m, o, remitente);
  var meta = o.borrador ? { message: { threadId: h.getId() } } : { threadId: h.getId() };
  var B = 'up_' + Utilities.getUuid().replace(/-/g, '');
  var cuerpo = '--' + B + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) +
    '\r\n--' + B + '\r\nContent-Type: message/rfc822\r\n\r\n' + mime + '\r\n--' + B + '--';
  var url = 'https://gmail.googleapis.com/upload/gmail/v1/users/me/' + (o.borrador ? 'drafts' : 'messages/send') + '?uploadType=multipart';
  var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'multipart/related; boundary=' + B, payload: cuerpo,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('Gmail no aceptó la respuesta (' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 300));
  return JSON.parse(r.getContentText());
}

/**
 * Envía o guarda como borrador un mail.
 * d = { modo: 'nuevo'|'responder'|'todos'|'reenviar', hiloId, msgId, para, cc, cco, asunto, cuerpo, adjuntos:[{nombre,tipo,b64}], borrador, sinFirma }
 */
function enviarMail(d) {
  guard_();
  d = d || {};
  var modo = d.modo || 'nuevo';
  var cuerpo = String(d.cuerpo || '').trim();
  if (cuerpo.length > 20000) throw new Error('El mensaje es demasiado largo.');
  var para = destinatarios_(d.para, 'Para'), cc = destinatarios_(d.cc, 'CC'), cco = destinatarios_(d.cco, 'CCO');
  var asunto = String(d.asunto || '').trim().slice(0, 250);
  var blobs = blobsAdjuntos_(d.adjuntos);
  var firma = d.sinFirma ? '' : firmaHtml_();
  var texto = cuerpo + (firma ? '\n\n--\n' + htmlATexto_(firma) : '');
  var opt = { htmlBody: cuerpoHtml_(cuerpo, firma) };
  if (cc) opt.cc = cc;
  if (cco) opt.bcc = cco;
  if (blobs.length) opt.attachments = blobs;
  var accion, ref = asunto, hiloId = d.hiloId || null;

  if (modo === 'nuevo') {
    if (!para) throw new Error('Falta el destinatario.');
    if (!asunto && !cuerpo) throw new Error('El mail está vacío.');
    if (d.borrador) { GmailApp.createDraft(para, asunto, texto, opt); accion = 'borrador nuevo'; }
    else { GmailApp.sendEmail(para, asunto || '(sin asunto)', texto, opt); accion = 'mail nuevo'; }
  } else {
    var h = GmailApp.getThreadById(String(d.hiloId || ''));
    if (!h) throw new Error('No encontré ese mail.');
    var msgs = h.getMessages();
    var m = (d.msgId && msgs.filter(function (x) { return x.getId() === d.msgId; })[0]) || msgs[msgs.length - 1];
    ref = h.getFirstMessageSubject();
    if (modo === 'reenviar') {
      if (!para) throw new Error('Falta a quién reenviarlo.');
      var cab = '---------- Mensaje reenviado ----------<br>De: ' + escHtml_(m.getFrom()) + '<br>Fecha: ' + escHtml_(m.getDate().toLocaleString()) +
        '<br>Asunto: ' + escHtml_(m.getSubject()) + '<br>Para: ' + escHtml_(m.getTo()) + '<br><br>';
      opt.htmlBody = cuerpoHtml_(cuerpo, firma, '<br><div class="gmail_quote">' + cab + m.getBody() + '</div>');
      opt.attachments = m.getAttachments().concat(blobs);
      var asuntoFw = asunto || ('Fwd: ' + m.getSubject());
      if (d.borrador) { GmailApp.createDraft(para, asuntoFw, texto, opt); accion = 'borrador reenvío'; }
      else { GmailApp.sendEmail(para, asuntoFw, texto + '\n\n---------- Mensaje reenviado ----------\n' + m.getPlainBody(), opt); accion = 'reenviar'; }
      hiloId = null;
    } else {
      if (!cuerpo && !blobs.length) throw new Error('El mensaje está vacío.');
      var todos = modo === 'todos';
      if (!d.msgId) {
        // Si el último mensaje es mío, reply() me respondería a mí mismo: respondo al último de otra persona,
        // y si todo el hilo es mío, respondo a todos para que llegue a los destinatarios originales.
        var yo = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
        var reales = msgs.filter(function (x) { return !x.isDraft() && !x.isInTrash(); });
        var ajenos = reales.filter(function (x) { return String(x.getFrom()).toLowerCase().indexOf(yo) < 0; });
        if (ajenos.length) m = ajenos[ajenos.length - 1];
        else { if (reales.length) m = reales[reales.length - 1]; todos = true; }
      }
      if (para) {
        // Destinatarios elegidos en la app: se manda dentro del mismo hilo, pero a quien diga el campo Para.
        responderEnHilo_(h, m, { para: para, cc: cc, cco: cco, texto: texto, html: opt.htmlBody, blobs: blobs, borrador: !!d.borrador });
        accion = d.borrador ? 'borrador respuesta' : 'responder a ' + para.slice(0, 120);
      }
      else if (d.borrador) { if (todos) m.createDraftReplyAll(texto, opt); else m.createDraftReply(texto, opt); accion = 'borrador respuesta'; }
      else { if (todos) m.replyAll(texto, opt); else m.reply(texto, opt); accion = todos ? 'responder a todos' : 'responder'; }
      h.markRead();
    }
  }
  historial_('Gmail', accion, ref, '');
  return { ok: true, borrador: !!d.borrador, hilo: hiloId ? getMailHilo(hiloId) : null };
}

/** Acciones sobre un hilo: archivar, papelera, leído/no leído, destacar, etiquetas, volver a la bandeja. */
function accionMail(hiloId, accion, valor) {
  guard_();
  var h = GmailApp.getThreadById(String(hiloId || ''));
  if (!h) throw new Error('No encontré ese mail.');
  var msgs = h.getMessages();
  switch (accion) {
    case 'archivar': h.moveToArchive(); break;
    case 'bandeja': h.moveToInbox(); break;
    case 'papelera': h.moveToTrash(); break;
    case 'leido': h.markRead(); break;
    case 'noleido': h.markUnread(); break;
    case 'destacar': GmailApp.starMessage(msgs[msgs.length - 1]); break;
    case 'quitarDestacado': GmailApp.unstarMessages(msgs.filter(function (m) { return m.isStarred(); })); break;
    case 'etiqueta':
    case 'quitarEtiqueta':
      var nombre = String(valor || '').trim();
      if (!nombre) throw new Error('Falta la etiqueta.');
      var l = GmailApp.getUserLabelByName(nombre);
      if (!l) { if (accion === 'quitarEtiqueta') break; l = GmailApp.createLabel(nombre); CacheService.getUserCache().remove('gmail_etq'); }
      if (accion === 'etiqueta') h.addLabel(l); else h.removeLabel(l);
      break;
    default: throw new Error('Acción desconocida.');
  }
  historial_('Gmail', accion + (valor ? ' ' + valor : ''), h.getFirstMessageSubject(), '');
  return {
    id: h.getId(), noLeido: h.isUnread(), destacado: h.hasStarredMessages(), enBandeja: h.isInInbox(),
    enPapelera: accion === 'papelera', etiquetas: h.getLabels().map(function (x) { return x.getName(); }),
  };
}

function getEtiquetasMail() {
  guard_();
  return GmailApp.getUserLabels().map(function (l) { return l.getName(); }).sort();
}

/** Devuelve un adjunto en base64 para descargarlo desde la app (máximo 20 MB). */
function descargarAdjunto(msgId, idx) {
  guard_();
  var m = GmailApp.getMessageById(String(msgId || ''));
  if (!m) throw new Error('No encontré ese mail.');
  var a = m.getAttachments()[+idx];
  if (!a) throw new Error('No encontré el adjunto.');
  if (a.getSize() > MAIL_MAX_ADJ) throw new Error('El adjunto es muy grande para bajarlo desde acá. Abrilo en Gmail.');
  return { nombre: a.getName(), tipo: a.getContentType(), b64: Utilities.base64Encode(a.getBytes()) };
}

/** Plantillas de respuesta guardadas en tus propiedades de usuario (sólo vos las ves). */
function getPlantillasMail() {
  guard_();
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty('PLANTILLAS_MAIL') || '[]'); } catch (e) { return []; }
}

function guardarPlantillasMail(lista) {
  guard_();
  lista = (lista || []).slice(0, 40).map(function (p) { return { nombre: String(p.nombre || '').trim().slice(0, 80), texto: String(p.texto || '').slice(0, 4000) }; })
    .filter(function (p) { return p.nombre && p.texto; });
  var s = JSON.stringify(lista);
  if (s.length > 8500) throw new Error('Las plantillas ocupan demasiado. Acortá alguna.');
  PropertiesService.getUserProperties().setProperty('PLANTILLAS_MAIL', s);
  return lista;
}

// ───────────────────────── Slack ─────────────────────────

function slack_(metodo, params) {
  var token = props_().getProperty('SLACK_USER_TOKEN');
  if (!token) throw new Error('Slack no está configurado.');
  var qs = Object.keys(params || {}).map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&');
  return {
    url: 'https://slack.com/api/' + metodo + (qs ? '?' + qs : ''),
    headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true,
  };
}

function slackGet_(metodo, params) {
  var r = UrlFetchApp.fetch(slack_(metodo, params).url, slack_(metodo, params));
  var j = JSON.parse(r.getContentText());
  if (!j.ok) throw new Error('Slack ' + metodo + ': ' + j.error);
  return j;
}

function slackUsuarios_() {
  var cache = CacheService.getScriptCache();
  var c = cache.get('slack_usuarios'); if (c) return JSON.parse(c);
  var mapa = {}, cursor = '';
  do {
    var j = slackGet_('users.list', { limit: 200, cursor: cursor });
    j.members.forEach(function (u) { mapa[u.id] = (u.profile && (u.profile.display_name || u.profile.real_name)) || u.name; });
    cursor = j.response_metadata && j.response_metadata.next_cursor;
  } while (cursor);
  var s = JSON.stringify(mapa); if (s.length < 95000) cache.put('slack_usuarios', s, 21600);
  return mapa;
}

function slackTexto_(t, usuarios) {
  return enmascarar_(String(t || '')
    .replace(/<@([A-Z0-9]+)>/g, function (_, id) { return '@' + (usuarios[id] || id); })
    .replace(/<#[A-Z0-9]+\|([^>]+)>/g, '#$1')
    .replace(/<(https?:[^|>]+)\|([^>]+)>/g, '$2')
    .replace(/<(https?:[^>]+)>/g, '$1')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'));
}

/** Lista de conversaciones (canales prioritarios + DMs + grupos) con el último mensaje. */
function getSlackConversaciones() {
  guard_();
  if (!props_().getProperty('SLACK_USER_TOKEN')) return { configurado: false };
  var cache = CacheService.getUserCache();
  var c = cache.get('slack_convs'); if (c) return JSON.parse(c);
  var usuarios = slackUsuarios_();
  var equipo = slackGet_('auth.test', {});
  var prioridad = estadoIntegraciones_().slackCanales.split(',').map(function (s) { return s.trim().replace(/^#/, ''); });
  var convs = [], cursor = '';
  do {
    var j = slackGet_('users.conversations', { types: 'public_channel,private_channel,mpim,im', exclude_archived: true, limit: 200, cursor: cursor });
    convs = convs.concat(j.channels);
    cursor = j.response_metadata && j.response_metadata.next_cursor;
  } while (cursor && convs.length < 600);
  var canales = convs.filter(function (x) { return !x.is_im && !x.is_mpim && prioridad.indexOf(x.name) !== -1; });
  var otrosCanales = convs.filter(function (x) { return !x.is_im && !x.is_mpim && prioridad.indexOf(x.name) === -1; }).slice(0, 15);
  // Slack no devuelve los chats ordenados por actividad: con muchos chats, los recientes podían quedar afuera.
  // Primero van los que tuvieron mensajes en los últimos 30 días (según la búsqueda) y los que ya estaban activos.
  var activos = slackDmsActivos_();
  var dms = convs.filter(function (x) { return x.is_im || x.is_mpim; })
    .map(function (x, i) { var k = activos.indexOf(x.id); return { x: x, k: k === -1 ? 1e6 + i : k }; })
    .sort(function (a, b) { return a.k - b.k; }).map(function (o) { return o.x; });
  var elegidas = canales.concat(otrosCanales, dms).slice(0, 80);
  var resps = UrlFetchApp.fetchAll(elegidas.map(function (x) { return slack_('conversations.history', { channel: x.id, limit: 1 }); }));
  var lista = elegidas.map(function (x, i) {
    var j = {}; try { j = JSON.parse(resps[i].getContentText()); } catch (e) {}
    var m = (j.messages || [])[0];
    var nombre = x.is_im ? (usuarios[x.user] || x.user) : x.is_mpim ? x.name.replace(/^mpdm-|-1$/g, '').split('--').join(', ') : '#' + x.name;
    return {
      id: x.id, nombre: nombre, tipo: x.is_im ? 'dm' : x.is_mpim ? 'grupo' : x.is_private ? 'privado' : 'canal',
      prioritario: prioridad.indexOf(x.name) !== -1,
      ultimo: m ? { texto: slackTexto_(m.text, usuarios).slice(0, 180), autor: usuarios[m.user] || m.username || '', uid: m.user || '', ts: m.ts } : null,
      url: 'https://app.slack.com/client/' + equipo.team_id + '/' + x.id,
    };
  }).filter(function (x) { return x.ultimo; })
    .sort(function (a, b) { return (b.prioritario - a.prioritario) || (b.ultimo.ts - a.ultimo.ts); });
  var out = { configurado: true, equipo: equipo.team, conversaciones: lista };
  try {
    PropertiesService.getUserProperties().setProperty('SLACK_DMS_ACTIVOS', JSON.stringify(lista.filter(function (x) { return x.tipo === 'dm' || x.tipo === 'grupo'; })
      .slice(0, 40).map(function (x) { return x.id; })));
  } catch (e) {}
  var s = JSON.stringify(out); if (s.length < 95000) cache.put('slack_convs', s, 90);
  return out;
}

/** Ids de chats directos con actividad reciente: los que aparecen en la búsqueda de los últimos 30 días, y después los que ya se vieron activos. */
function slackDmsActivos_() {
  var ids = [];
  try {
    var desde = Utilities.formatDate(new Date(Date.now() - 30 * 864e5), 'GMT', 'yyyy-MM-dd');
    for (var pag = 1; pag <= 2; pag++) {
      var rq = slack_('search.messages', { query: 'after:' + desde, sort: 'timestamp', sort_dir: 'desc', count: 100, page: pag });
      var j = JSON.parse(UrlFetchApp.fetch(rq.url, rq).getContentText());
      if (!j.ok) { console.warn('search.messages: ' + j.error); break; }
      var ms = (j.messages && j.messages.matches) || [];
      ms.forEach(function (m) { var ch = m.channel || {}; if ((ch.is_im || ch.is_mpim) && ids.indexOf(ch.id) === -1) ids.push(ch.id); });
      if (ms.length < 100) break;
    }
  } catch (e) { console.warn('slackDmsActivos_: ' + e); }
  var guardados = [];
  try { guardados = JSON.parse(PropertiesService.getUserProperties().getProperty('SLACK_DMS_ACTIVOS') || '[]'); } catch (e) {}
  guardados.forEach(function (id) { if (ids.indexOf(id) === -1) ids.push(id); });
  return ids;
}

function slackYo_() {
  var cache = CacheService.getUserCache(), c = cache.get('slack_yo');
  if (c) return c;
  var id = slackGet_('auth.test', {}).user_id;
  cache.put('slack_yo', id, 21600);
  return id;
}

function slackMsg_(m, usuarios, yo) {
  return {
    autor: usuarios[m.user] || m.username || (m.bot_profile && m.bot_profile.name) || 'Sistema',
    usuario: m.user || '', mio: !!m.user && m.user === yo,
    texto: slackTexto_(m.text, usuarios), ts: m.ts, hilo: m.thread_ts || '', respuestas: m.reply_count || 0,
    editado: !!m.edited,
    reacciones: (m.reactions || []).map(function (r) { return { nombre: r.name, n: r.count, mia: (r.users || []).indexOf(yo) !== -1 }; }),
    archivos: (m.files || []).map(function (f) { return { id: f.id, nombre: f.name || f.title || 'archivo', tipo: f.mimetype || '', tam: f.size || 0, audio: /^audio\//.test(f.mimetype || '') || f.subtype === 'slack_audio' }; }),
  };
}

/** Si la persona de un chat directo está activa en Slack ahora, y su estado (por ejemplo "En reunión"). */
function getSlackPresencia(canal) {
  guard_();
  if (!/^D[A-Z0-9]+$/.test(String(canal || ''))) return null;
  var cache = CacheService.getUserCache(), k = 'slack_imu_' + canal, uid = cache.get(k);
  if (!uid) { uid = (slackGet_('conversations.info', { channel: canal }).channel || {}).user; if (!uid) return null; cache.put(k, uid, 21600); }
  var rs = UrlFetchApp.fetchAll([slack_('users.getPresence', { user: uid }), slack_('users.info', { user: uid })]);
  var p = {}, u = {}; try { p = JSON.parse(rs[0].getContentText()); } catch (e) {} try { u = JSON.parse(rs[1].getContentText()); } catch (e) {}
  if (!p.ok) return { error: p.error || 'sin datos' };
  var perfil = (u.user && u.user.profile) || {};
  var vence = +perfil.status_expiration || 0;
  return {
    activo: p.presence === 'active',
    estado: vence && vence * 1000 < Date.now() ? '' : String(perfil.status_text || '').slice(0, 80),
    emoji: vence && vence * 1000 < Date.now() ? '' : String(perfil.status_emoji || ''),
    noMolestar: !!(u.user && u.user.dnd_enabled),
    zona: (u.user && u.user.tz) || '',
  };
}

function getSlackMensajes(canal) {
  guard_();
  var usuarios = slackUsuarios_(), yo = slackYo_();
  var j = slackGet_('conversations.history', { channel: canal, limit: 40 });
  slackMarcarLeido_(canal, j.messages.length ? j.messages[0].ts : '');
  return j.messages.reverse().map(function (m) { return slackMsg_(m, usuarios, yo); });
}

/** Mensajes más viejos de un chat (antes del ts dado), para ir viendo el historial hacia atrás. */
function getSlackAnteriores(canal, antes) {
  guard_();
  if (!/^[A-Z0-9]{6,15}$/.test(String(canal || ''))) throw new Error('Chat inválido.');
  if (!/^\d{9,11}(\.\d{1,6})?$/.test(String(antes || ''))) throw new Error('Fecha inválida.');
  var usuarios = slackUsuarios_(), yo = slackYo_();
  var j = slackGet_('conversations.history', { channel: canal, latest: String(antes), inclusive: false, limit: 60 });
  return { msgs: (j.messages || []).reverse().map(function (m) { return slackMsg_(m, usuarios, yo); }), mas: !!j.has_more };
}

/** Marca el chat como leído en Slack (hasta el último mensaje), así deja de figurar como "sin leer". */
function slackMarcarLeido_(canal, ts) {
  if (!ts) return;
  try { slackPost_('conversations.mark', { channel: canal, ts: ts }); } catch (e) { console.warn('conversations.mark ' + canal + ': ' + e); }
  CacheService.getUserCache().remove('notif_slack');
}

/** Mensajes de un hilo (el original + las respuestas). */
function getSlackHilo(canal, ts) {
  guard_();
  var usuarios = slackUsuarios_(), yo = slackYo_();
  var j = slackGet_('conversations.replies', { channel: canal, ts: ts, limit: 200 });
  return j.messages.map(function (m) { return slackMsg_(m, usuarios, yo); });
}

function slackPost_(metodo, cuerpo) {
  var token = props_().getProperty('SLACK_USER_TOKEN');
  if (!token) throw new Error('Slack no está configurado.');
  var r = UrlFetchApp.fetch('https://slack.com/api/' + metodo, {
    method: 'post', contentType: 'application/json; charset=utf-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token }, payload: JSON.stringify(cuerpo),
  });
  var j = JSON.parse(r.getContentText());
  if (!j.ok) throw new Error(slackError_(j, metodo));
  return j;
}

var SLACK_PERMISOS = {
  'chat.postMessage': 'chat:write', 'chat.update': 'chat:write', 'chat.delete': 'chat:write',
  'reactions.add': 'reactions:write', 'reactions.remove': 'reactions:write',
  'files.getUploadURLExternal': 'files:write', 'files.completeUploadExternal': 'files:write', 'files.info': 'files:read',
  'conversations.open': 'im:write', 'search.messages': 'search:read',
};

function slackError_(j, metodo) {
  if (j.error === 'missing_scope') return 'A la app de Slack le falta el permiso ' + (SLACK_PERMISOS[metodo] || String(j.needed || '').replace(/:user$/, '')) + '. Agregalo en api.slack.com, reinstalá la app y pegá el token nuevo en Ajustes.';
  if (j.error === 'cant_update_message' || j.error === 'cant_delete_message') return 'Sólo podés editar o borrar tus propios mensajes.';
  if (j.error === 'not_in_channel') return 'No estás en ese canal.';
  return 'Slack: ' + j.error;
}

/** Cambia "@Nombre Apellido" por la mención real de Slack. */
function slackMenciones_(texto) {
  var usuarios = slackUsuarios_();
  var lista = Object.keys(usuarios).map(function (id) { return [id, usuarios[id]]; })
    .filter(function (x) { return x[1]; }).sort(function (a, b) { return b[1].length - a[1].length; });
  lista.forEach(function (x) {
    var nombre = x[1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    texto = texto.replace(new RegExp('@' + nombre + '(?![\\wÀ-ÿ])', 'g'), '<@' + x[0] + '>');
  });
  return texto;
}

function getSlackUsuarios() {
  guard_();
  var u = slackUsuarios_();
  return Object.keys(u).map(function (id) { return { id: id, nombre: u[id] }; })
    .filter(function (x) { return x.nombre && x.id !== 'USLACKBOT'; })
    .sort(function (a, b) { return a.nombre.localeCompare(b.nombre); });
}

function reaccionarSlack(canal, ts, nombre, quitar) {
  guard_();
  nombre = String(nombre || '').replace(/:/g, '').trim();
  if (!/^[a-z0-9_+\-']+$/.test(nombre)) throw new Error('Reacción inválida.');
  try { slackPost_(quitar ? 'reactions.remove' : 'reactions.add', { channel: canal, timestamp: ts, name: nombre }); }
  catch (e) { if (!/already_reacted|no_reaction/.test(String(e))) throw e; }
  return { ok: true };
}

function editarSlack(canal, ts, texto) {
  guard_();
  texto = String(texto || '').trim();
  if (!texto) throw new Error('El mensaje está vacío.');
  slackPost_('chat.update', { channel: canal, ts: ts, text: slackMenciones_(texto) });
  historial_('Slack', 'editar', canal, '');
  return { ok: true };
}

function borrarSlack(canal, ts) {
  guard_();
  slackPost_('chat.delete', { channel: canal, ts: ts });
  historial_('Slack', 'borrar', canal, '');
  return { ok: true };
}

/** Abre (o recupera) un mensaje directo con alguien y devuelve el id de la conversación. */
function abrirDMSlack(usuarioId) {
  guard_();
  if (!/^[UW][A-Z0-9]+$/.test(String(usuarioId))) throw new Error('Usuario inválido.');
  var j = slackPost_('conversations.open', { users: usuarioId });
  CacheService.getUserCache().remove('slack_convs');
  var u = slackUsuarios_();
  var equipo = slackGet_('auth.test', {});
  return { id: j.channel.id, nombre: u[usuarioId] || usuarioId, tipo: 'dm', prioritario: false, ultimo: null, url: 'https://app.slack.com/client/' + equipo.team_id + '/' + j.channel.id };
}

/** Sube un archivo (o un audio grabado) a una conversación, opcionalmente dentro de un hilo. */
function subirArchivoSlack(canal, hiloTs, archivo, comentario) {
  guard_();
  var token = props_().getProperty('SLACK_USER_TOKEN');
  if (!token) throw new Error('Slack no está configurado.');
  var bytes = Utilities.base64Decode(String((archivo && archivo.b64) || ''));
  if (!bytes.length) throw new Error('El archivo está vacío.');
  if (bytes.length > 45 * 1024 * 1024) throw new Error('El archivo es muy grande para subirlo desde acá (máximo 45 MB).');
  var nombre = String(archivo.nombre || 'archivo').slice(0, 200);
  var u = UrlFetchApp.fetch('https://slack.com/api/files.getUploadURLExternal', {
    method: 'post', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token },
    payload: { filename: nombre, length: String(bytes.length) },
  });
  var ju = JSON.parse(u.getContentText());
  if (!ju.ok) throw new Error(slackError_(ju, 'files.getUploadURLExternal'));
  var up = UrlFetchApp.fetch(ju.upload_url, { method: 'post', muteHttpExceptions: true, payload: Utilities.newBlob(bytes, archivo.tipo || 'application/octet-stream', nombre) });
  if (up.getResponseCode() >= 300) throw new Error('Slack no aceptó el archivo (' + up.getResponseCode() + ').');
  var cuerpo = { files: [{ id: ju.file_id, title: nombre }], channel_id: canal };
  if (hiloTs) cuerpo.thread_ts = String(hiloTs);
  if (comentario && String(comentario).trim()) cuerpo.initial_comment = slackMenciones_(String(comentario).trim().slice(0, 4000));
  slackPost_('files.completeUploadExternal', cuerpo);
  CacheService.getUserCache().remove('slack_convs');
  historial_('Slack', archivo.audio ? 'audio' : 'archivo', canal, nombre);
  Utilities.sleep(800);
  return hiloTs ? getSlackHilo(canal, hiloTs) : getSlackMensajes(canal);
}

/** Descarga un archivo de Slack para abrirlo desde la app (máximo 20 MB). */
function descargarArchivoSlack(fileId) {
  guard_();
  var token = props_().getProperty('SLACK_USER_TOKEN');
  var j = slackGet_('files.info', { file: fileId });
  var f = j.file;
  if ((f.size || 0) > 20 * 1024 * 1024) throw new Error('El archivo es muy grande para bajarlo desde acá. Abrilo en Slack.');
  var r = UrlFetchApp.fetch(f.url_private_download || f.url_private, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('No pude bajar el archivo (' + r.getResponseCode() + ').');
  return { nombre: f.name, tipo: f.mimetype || 'application/octet-stream', b64: Utilities.base64Encode(r.getContent()) };
}

/** Vista previa de una imagen de Slack (miniatura de hasta 720 px) para verla dentro del mensaje. */
function getSlackImagen(fileId) {
  guard_();
  if (!/^F[A-Z0-9]+$/.test(String(fileId))) throw new Error('Archivo inválido.');
  var token = props_().getProperty('SLACK_USER_TOKEN');
  var f = slackGet_('files.info', { file: fileId }).file || {};
  var u = f.thumb_720 || f.thumb_480 || f.thumb_360 || f.url_private;
  if (!u) throw new Error('Esta imagen no tiene vista previa.');
  var r = UrlFetchApp.fetch(u, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('No pude traer la imagen (' + r.getResponseCode() + ').');
  var b = r.getBlob(), tipo = String(b.getContentType() || ''), bytes = b.getBytes();
  if (!/^image\//.test(tipo)) throw new Error('Slack no devolvió una imagen.');
  if (bytes.length > 4 * 1024 * 1024) throw new Error('La imagen es muy grande para la vista previa.');
  return { tipo: tipo, b64: Utilities.base64Encode(bytes) };
}

/** Envía un mensaje a Slack como vos (en el canal o dentro de un hilo). Requiere el permiso chat:write. */
function enviarSlack(canal, texto, hiloTs, rapido) {
  guard_();
  texto = String(texto || '').trim();
  if (!texto) throw new Error('El mensaje está vacío.');
  if (texto.length > 8000) throw new Error('El mensaje es demasiado largo.');
  var token = props_().getProperty('SLACK_USER_TOKEN');
  if (!token) throw new Error('Slack no está configurado.');
  var cuerpo = { channel: canal, text: slackMenciones_(texto) };
  if (hiloTs) cuerpo.thread_ts = String(hiloTs);
  var r = UrlFetchApp.fetch('https://slack.com/api/chat.postMessage', {
    method: 'post', contentType: 'application/json; charset=utf-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token }, payload: JSON.stringify(cuerpo),
  });
  var j = JSON.parse(r.getContentText());
  if (!j.ok) throw new Error(j.error === 'missing_scope' ? 'Falta el permiso chat:write en la app de Slack (ver README).' : 'Slack: ' + j.error);
  CacheService.getUserCache().remove('slack_convs');
  historial_('Slack', hiloTs ? 'responder en hilo' : 'enviar', canal, '');
  // rapido: la app ya mostró el mensaje en pantalla; no hace falta devolver toda la conversación.
  if (rapido) return { ok: true, ts: j.ts };
  return hiloTs ? getSlackHilo(canal, hiloTs) : getSlackMensajes(canal);
}

// ───────────────────────── Jira ─────────────────────────

var JIRA_JQL_DEFAULT = '(assignee = currentUser() OR reporter = currentUser() OR watcher = currentUser()) AND statusCategory != Done ORDER BY updated DESC';
var JIRA_CAMPOS_LISTA = ['summary', 'status', 'priority', 'issuetype', 'project', 'assignee', 'reporter', 'created', 'updated', 'duedate', 'labels'];
var JIRA_CLAVE = /^[A-Z][A-Z0-9_]+-\d+$/;

function jiraAuth_() {
  var p = props_();
  var base = p.getProperty('JIRA_BASE_URL'), mail = p.getProperty('JIRA_EMAIL'), token = p.getProperty('JIRA_TOKEN');
  if (!token) throw new Error('Jira no está conectado. Pegá el token en Ajustes.');
  if (!base) throw new Error('Falta la URL de Jira en Ajustes (del tipo https://tuempresa.atlassian.net).');
  if (!mail) throw new Error('Falta tu mail de Atlassian en Ajustes.');
  return { base: base, auth: 'Basic ' + Utilities.base64Encode(mail + ':' + token) };
}

function jiraOpt_(a, ruta, metodo, cuerpo) {
  var opt = {
    url: a.base + ruta, method: metodo || 'get', muteHttpExceptions: true, contentType: 'application/json',
    headers: { Authorization: a.auth, Accept: 'application/json' },
  };
  if (cuerpo !== undefined) opt.payload = JSON.stringify(cuerpo);
  return opt;
}

function jiraResp_(r) {
  var code = r.getResponseCode(), txt = r.getContentText();
  if (code === 401) throw new Error('Jira rechazó el token (401). Revisá el mail y el token en Ajustes.');
  if (code === 403) throw new Error('Jira no te deja hacer eso con tu usuario (403).');
  if (code >= 400) {
    var msg = '';
    try { var j = JSON.parse(txt); msg = (j.errorMessages || []).concat(Object.keys(j.errors || {}).map(function (k) { return k + ': ' + j.errors[k]; })).join(' · '); } catch (e) {}
    throw new Error('Jira respondió ' + code + (msg ? ': ' + msg : ': ' + txt.slice(0, 200)));
  }
  return txt ? JSON.parse(txt) : {};
}

function jiraReq_(ruta, metodo, cuerpo) {
  var a = jiraAuth_(), o = jiraOpt_(a, ruta, metodo, cuerpo), url = o.url;
  delete o.url;
  return jiraResp_(UrlFetchApp.fetch(url, o));
}

/** Varias llamadas a Jira en paralelo. Devuelve un objeto o un {error} por cada una. */
function jiraVarias_(pedidos) {
  var a = jiraAuth_();
  var rs = UrlFetchApp.fetchAll(pedidos.map(function (x) { return jiraOpt_(a, x[0], x[1], x[2]); }));
  return rs.map(function (r) { try { return jiraResp_(r); } catch (e) { return { error: String(e.message || e) }; } });
}

/** Texto plano a partir del formato de documentos de Atlassian (ADF). */
function adfTexto_(n) {
  if (!n) return '';
  if (typeof n === 'string') return n;
  if (n.type === 'text') return n.text || '';
  if (n.type === 'mention') return '@' + ((n.attrs && n.attrs.text) || '').replace(/^@/, '');
  if (n.type === 'hardBreak') return '\n';
  if (n.type === 'inlineCard' || n.type === 'blockCard') return (n.attrs && n.attrs.url) || '';
  if (n.type === 'mediaSingle' || n.type === 'mediaGroup') return '[adjunto]\n';
  var hijos = (n.content || []).map(adfTexto_).join('');
  if (n.type === 'listItem') return '• ' + hijos.replace(/\n+$/, '') + '\n';
  return /paragraph|heading|codeBlock|blockquote|bulletList|orderedList|panel|table/.test(n.type) ? hijos.replace(/\n+$/, '') + '\n\n' : hijos;
}

/** Texto plano a ADF (párrafos y saltos de línea). */
function adfDe_(texto) {
  var parrafos = String(texto || '').trim().split(/\n{2,}/).map(function (p) {
    var content = [];
    p.split('\n').forEach(function (l, i) { if (i) content.push({ type: 'hardBreak' }); if (l) content.push({ type: 'text', text: l }); });
    return { type: 'paragraph', content: content };
  });
  return { type: 'doc', version: 1, content: parrafos };
}

function jiraIssue_(i, base) {
  var f = i.fields || {};
  return {
    clave: i.key, resumen: enmascarar_(f.summary), estado: f.status ? f.status.name : '',
    categoria: f.status && f.status.statusCategory ? f.status.statusCategory.key : '',
    prioridad: f.priority ? f.priority.name : '', prioridadId: f.priority ? f.priority.id : '',
    tipo: f.issuetype ? f.issuetype.name : '',
    proyecto: f.project ? f.project.name : '', proyectoClave: f.project ? f.project.key : '',
    asignado: f.assignee ? f.assignee.displayName : '', asignadoId: f.assignee ? f.assignee.accountId : '',
    informante: f.reporter ? f.reporter.displayName : '', informanteMail: f.reporter ? (f.reporter.emailAddress || '') : '',
    creado: f.created || '', actualizado: f.updated || '', vence: f.duedate || '', etiquetas: f.labels || [],
    url: base + '/browse/' + i.key,
  };
}

/** Filtro extra que pusiste en Ajustes (opcional). El filtro viejo "solo donde participo" se ignora. */
function jiraExtra_() {
  var x = String(props_().getProperty('JIRA_JQL') || '').trim();
  if (!x || x === JIRA_JQL_DEFAULT || /^\(assignee = currentUser\(\) OR reporter = currentUser\(\)/.test(x)) return '';
  return x.replace(/\s+ORDER\s+BY[\s\S]*$/i, '').trim();
}

function jiraMiId_() {
  var cache = CacheService.getUserCache(), c = cache.get('jira_yo');
  if (c) return c;
  var yo = jiraReq_('/rest/api/3/myself');
  if (yo.accountId) cache.put('jira_yo', yo.accountId, 21600);
  return yo.accountId || '';
}

function jiraBuscar_(jql, tope) {
  var base = props_().getProperty('JIRA_BASE_URL'), out = [], token = null, vueltas = 0;
  do {
    var cuerpo = { jql: jql, maxResults: 100, fields: JIRA_CAMPOS_LISTA };
    if (token) cuerpo.nextPageToken = token;
    var j = jiraReq_('/rest/api/3/search/jql', 'post', cuerpo);
    (j.issues || []).forEach(function (i) { out.push(jiraIssue_(i, base)); });
    token = j.isLast === false ? j.nextPageToken : null;
  } while (token && out.length < tope && ++vueltas < 10);
  return { issues: out.slice(0, tope), mas: !!token };
}

/**
 * Tickets de Jira de todos los espacios.
 * modo '' = abiertos (sin terminar), 'cerrados' = terminados en los últimos 90 días.
 * Devuelve también el recuento por espacio y por estado.
 */
function getJira(modo) {
  guard_();
  var p = props_();
  if (!p.getProperty('JIRA_TOKEN')) return { configurado: false };
  modo = modo === 'cerrados' || modo === 'todos' ? 'cerrados' : '';
  var cache = CacheService.getUserCache(), ck = 'jira2_' + modo;
  var c = cache.get(ck); if (c) return JSON.parse(c);
  var base = p.getProperty('JIRA_BASE_URL'), extra = jiraExtra_();
  var cond = modo === 'cerrados' ? 'statusCategory = Done AND updated >= -90d' : 'statusCategory != Done';
  var proyectos = jiraProyectos_();
  var ocultos = proyectos.filter(function (x) { return JIRA_OCULTOS.test(x.name || ''); }).map(function (x) { return x.key; });
  var fuera = ocultos.length ? 'project not in (' + ocultos.map(function (k) { return '"' + k + '"'; }).join(', ') + ') AND ' : '';
  if (extra) extra = '(' + extra + ')';
  if (fuera) extra = (extra ? extra + ' AND ' : '') + fuera.replace(/ AND $/, '');
  var jql = (extra ? extra + ' AND ' : '') + cond + ' ORDER BY updated DESC';
  var r = jiraBuscar_(jql, 600);
  var yo = ''; try { yo = jiraMiId_(); } catch (e) { console.warn(e); }
  var cuentas = jiraVarias_([
    ['/rest/api/3/search/approximate-count', 'post', { jql: (extra ? extra + ' AND ' : '') + 'statusCategory != Done' }],
    ['/rest/api/3/search/approximate-count', 'post', { jql: (extra ? extra + ' AND ' : '') + 'statusCategory = Done AND resolved >= -7d' }],
    ['/rest/api/3/search/approximate-count', 'post', { jql: (extra ? extra + ' AND ' : '') + 'created >= -7d' }],
  ]);
  r.issues = r.issues.filter(function (i) { return !JIRA_OCULTOS.test(i.proyecto || ''); });
  var espacios = proyectos.filter(function (x) { return !JIRA_OCULTOS.test(x.name || ''); }).map(function (x) { return { clave: x.key, nombre: x.name, tipo: x.projectTypeKey }; });
  var out = {
    configurado: true, base: base, modo: modo, jql: jql, yo: yo, filtroExtra: jiraExtra_(),
    issues: r.issues, mas: r.mas,
    totales: { abiertos: cuentas[0].count, resueltos7: cuentas[1].count, creados7: cuentas[2].count },
    espacios: espacios,
  };
  var s = JSON.stringify(out);
  if (s.length < 95000) cache.put(ck, s, 60);
  return out;
}

/**
 * Novedades de Jira para los avisos: tickets nuevos (de cualquier espacio que la app muestra) y cambios o
 * comentarios de otras personas en tickets tuyos (asignados, creados por vos o que seguís).
 * Usa minutos relativos (updated >= -5m) para no depender de la zona horaria de tu perfil de Jira.
 */
function jiraAvisos_(desde) {
  desde = Math.max(+desde || 0, Date.now() - 3600000);
  var min = Math.ceil((Date.now() - desde) / 60000) + 2;
  var ocultos = jiraProyectos_().filter(function (x) { return JIRA_OCULTOS.test(x.name || ''); }).map(function (x) { return '"' + x.key + '"'; });
  var jql = (ocultos.length ? 'project not in (' + ocultos.join(', ') + ') AND ' : '') +
    '(created >= -' + min + 'm OR (updated >= -' + min + 'm AND (assignee = currentUser() OR reporter = currentUser() OR watcher = currentUser()))) ORDER BY updated DESC';
  var yo = ''; try { yo = jiraMiId_(); } catch (e) {}
  var j = jiraReq_('/rest/api/3/search/jql', 'post', { jql: jql, maxResults: 15, fields: ['summary', 'created', 'reporter', 'comment'], expand: 'changelog' });
  var out = [];
  (j.issues || []).forEach(function (i) {
    var f = i.fields || {}, resumen = enmascarar_(f.summary || '').slice(0, 140), creado = Date.parse(f.created);
    var rep = f.reporter || {};
    if (creado >= desde - 60000) {
      if (rep.accountId !== yo) out.push({ clave: i.key, resumen: resumen, tipo: 'nuevo', quien: rep.displayName || '', que: 'Ticket nuevo', t: creado });
      return;
    }
    var ev = null;
    ((i.changelog && i.changelog.histories) || []).forEach(function (h) {
      var t = Date.parse(h.created), a = h.author || {};
      if (t >= desde - 60000 && a.accountId !== yo && (!ev || t > ev.t)) {
        var it = (h.items || [])[0] || {};
        var que = it.field === 'status' ? 'Estado: ' + (it.toString || '') : it.field === 'assignee' ? 'Asignado a ' + (it.toString || 'nadie') : 'Cambió ' + (it.field || 'el ticket');
        ev = { t: t, quien: a.displayName || '', que: que };
      }
    });
    ((f.comment && f.comment.comments) || []).forEach(function (cm) {
      var t = Date.parse(cm.created), a = cm.author || {};
      if (t >= desde - 60000 && a.accountId !== yo && (!ev || t >= ev.t)) ev = { t: t, quien: a.displayName || '', que: 'Comentó: ' + enmascarar_(adfTexto_(cm.body)).replace(/\s+/g, ' ').slice(0, 120) };
    });
    if (ev) out.push({ clave: i.key, resumen: resumen, tipo: 'cambio', quien: ev.quien, que: ev.que, t: ev.t });
  });
  return out;
}

/** Busca mensajes en todo Slack (lo que tu usuario puede ver), del más nuevo al más viejo. */
function buscarSlack(q) {
  guard_();
  q = String(q || '').trim().slice(0, 200);
  if (!q) return [];
  var usuarios = slackUsuarios_();
  var j = slackGet_('search.messages', { query: q, sort: 'timestamp', sort_dir: 'desc', count: 40 });
  return ((j.messages && j.messages.matches) || []).map(function (m) {
    var ch = m.channel || {}, hilo = '', mt = /[?&]thread_ts=([\d.]+)/.exec(m.permalink || '');
    if (mt && mt[1] !== m.ts) hilo = mt[1];
    var nombre = ch.is_im ? (usuarios[ch.user] || usuarios[ch.name] || 'Mensaje directo') : ch.is_mpim ? 'Grupo' : (ch.name ? '#' + ch.name : '');
    return { canal: ch.id || '', canalNombre: nombre, dm: !!ch.is_im, autor: usuarios[m.user] || m.username || '', texto: enmascarar_(slackTexto_(m.text, usuarios)).slice(0, 300), ts: m.ts, hilo: hilo };
  }).filter(function (x) { return x.canal; });
}

/** Espacios de Jira que la app no muestra (pedido de Alex). Se comparan por nombre. */
var JIRA_OCULTOS = /^\s*my\s*it\s*team\s*$/i;

/** Lista de espacios de Jira (cacheada 1 hora). */
function jiraProyectos_() {
  var cache = CacheService.getUserCache(), c = cache.get('jira_proy');
  if (c) return JSON.parse(c);
  var j = jiraReq_('/rest/api/3/project/search?maxResults=100&orderBy=name');
  var v = (j.values || []).map(function (x) { return { key: x.key, name: x.name, projectTypeKey: x.projectTypeKey }; });
  var s = JSON.stringify(v); if (s.length < 95000) cache.put('jira_proy', s, 3600);
  return v;
}

function jiraLimpiarCache_() {
  CacheService.getUserCache().removeAll(['jira_', 'jira_todos', 'jira2_', 'jira2_cerrados', 'jira_proy']);
}

/** Detalle de un issue con todo lo que se puede hacer sobre él. */
function getJiraIssue(clave) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  var base = props_().getProperty('JIRA_BASE_URL');
  var rs = jiraVarias_([
    ['/rest/api/3/issue/' + clave + '?fields=' + JIRA_CAMPOS_LISTA.concat(['description', 'attachment', 'subtasks', 'issuelinks', 'parent', 'watches', 'resolution']).join(',')],
    ['/rest/api/3/issue/' + clave + '/transitions?expand=transitions.fields'],
    ['/rest/api/3/issue/' + clave + '/comment?orderBy=-created&maxResults=30&expand=properties'],
    ['/rest/api/3/issue/' + clave + '/editmeta'],
  ]);
  var i = rs[0];
  if (i.error) throw new Error(i.error);
  var f = i.fields || {};
  var o = jiraIssue_(i, base);
  o.descripcion = enmascarar_(adfTexto_(f.description)).trim().slice(0, 8000);
  o.resolucion = f.resolution ? f.resolution.name : '';
  o.observando = !!(f.watches && f.watches.isWatching);
  o.observadores = f.watches ? f.watches.watchCount : 0;
  o.padre = f.parent ? { clave: f.parent.key, resumen: enmascarar_((f.parent.fields || {}).summary) } : null;
  o.subtareas = (f.subtasks || []).map(function (s) { var sf = s.fields || {}; return { clave: s.key, resumen: enmascarar_(sf.summary), estado: sf.status ? sf.status.name : '', categoria: sf.status && sf.status.statusCategory ? sf.status.statusCategory.key : '' }; });
  o.vinculos = (f.issuelinks || []).map(function (l) {
    var otro = l.outwardIssue || l.inwardIssue, of = (otro && otro.fields) || {};
    return otro ? { relacion: l.outwardIssue ? l.type.outward : l.type.inward, clave: otro.key, resumen: enmascarar_(of.summary), estado: of.status ? of.status.name : '', categoria: of.status && of.status.statusCategory ? of.status.statusCategory.key : '' } : null;
  }).filter(Boolean);
  o.adjuntos = (f.attachment || []).map(function (a) { return { id: a.id, nombre: a.filename, tam: a.size, tipo: a.mimeType, autor: a.author ? a.author.displayName : '', fecha: a.created, url: base + '/secure/attachment/' + a.id + '/' + encodeURIComponent(a.filename) }; });
  var cm = rs[2].error ? [] : (rs[2].comments || []);
  o.comentarios = cm.reverse().map(function (c) {
    var interno = c.jsdPublic === false;
    (c.properties || []).forEach(function (pr) { if (pr.key === 'sd.public.comment' && pr.value && pr.value.internal) interno = true; });
    return { id: c.id, autor: c.author ? c.author.displayName : '', fecha: c.created, editado: c.updated && c.updated !== c.created, interno: interno, texto: enmascarar_(adfTexto_(c.body)).trim().slice(0, 4000) };
  });
  o.esMesa = cm.some(function (c) { return c.jsdPublic !== undefined; }) || /servicio|service|request|solicitud|incidente|incident/i.test(o.tipo);
  o.transiciones = rs[1].error ? [] : (rs[1].transitions || []).map(function (t) {
    var pide = [], resol = null;
    Object.keys(t.fields || {}).forEach(function (k) {
      var fl = t.fields[k];
      if (k === 'resolution') resol = (fl.allowedValues || []).map(function (v) { return { id: v.id, nombre: v.name }; });
      else if (fl.required && !fl.hasDefaultValue) pide.push(fl.name || k);
    });
    return { id: t.id, nombre: t.name, a: t.to ? t.to.name : '', categoria: t.to && t.to.statusCategory ? t.to.statusCategory.key : '', resoluciones: resol, pide: pide };
  });
  var em = rs[3].error ? {} : (rs[3].fields || {});
  o.editable = {
    resumen: !!em.summary, descripcion: !!em.description, etiquetas: !!em.labels, vence: !!em.duedate,
    prioridades: em.priority ? (em.priority.allowedValues || []).map(function (v) { return { id: v.id, nombre: v.name }; }) : [],
    asignar: !!em.assignee || !rs[3].error,
  };
  return o;
}

/** Comentario como vos. En mesas de servicio podés elegir si lo ve el cliente o es una nota interna. */
function comentarJira(clave, texto, interno) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  texto = String(texto || '').trim();
  if (!texto) throw new Error('El comentario está vacío.');
  var cuerpo = { body: adfDe_(texto) };
  if (interno) cuerpo.properties = [{ key: 'sd.public.comment', value: { internal: true } }];
  jiraReq_('/rest/api/3/issue/' + clave + '/comment', 'post', cuerpo);
  jiraLimpiarCache_();
  historial_('Jira', interno ? 'nota interna' : 'comentar', clave, '');
  return getJiraIssue(clave);
}

/** Cambia el estado (transición). resolucion es opcional, para los estados que la piden. */
function jiraTransicion(clave, transId, resolucionId, comentario) {
  guard_();
  if (!JIRA_CLAVE.test(clave) || !/^\d+$/.test(String(transId))) throw new Error('Datos inválidos.');
  var cuerpo = { transition: { id: String(transId) } };
  if (resolucionId && /^\d+$/.test(String(resolucionId))) cuerpo.fields = { resolution: { id: String(resolucionId) } };
  jiraReq_('/rest/api/3/issue/' + clave + '/transitions', 'post', cuerpo);
  if (comentario && String(comentario).trim()) jiraReq_('/rest/api/3/issue/' + clave + '/comment', 'post', { body: adfDe_(comentario) });
  jiraLimpiarCache_();
  historial_('Jira', 'cambiar estado', clave, String(transId));
  return getJiraIssue(clave);
}

/** Asigna: quien = 'yo', '' (sin asignar) o un accountId. */
function jiraAsignar(clave, quien) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  var id = quien === 'yo' ? jiraMiId_() : (quien ? String(quien) : null);
  if (id && !/^[\w:-]{6,128}$/.test(id)) throw new Error('Persona inválida.');
  jiraReq_('/rest/api/3/issue/' + clave + '/assignee', 'put', { accountId: id });
  jiraLimpiarCache_();
  historial_('Jira', 'asignar', clave, quien === 'yo' ? 'a mí' : id ? 'a otra persona' : 'sin asignar');
  return getJiraIssue(clave);
}

/** Personas a las que se les puede asignar ese issue. */
function jiraPersonas(clave, q) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  var r = jiraReq_('/rest/api/3/user/assignable/search?issueKey=' + clave + '&maxResults=20&query=' + encodeURIComponent(String(q || '').slice(0, 60)));
  return (r || []).filter(function (u) { return u.active !== false && u.accountType !== 'app'; }).map(function (u) { return { id: u.accountId, nombre: u.displayName, mail: u.emailAddress || '' }; });
}

/** Edita campos: d = { resumen, descripcion, prioridadId, etiquetas: [], vence: 'aaaa-mm-dd' o '' } (solo los que vengan). */
function jiraEditar(clave, d) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  d = d || {};
  var f = {};
  if (d.resumen !== undefined) { var s = String(d.resumen).trim().slice(0, 250); if (!s) throw new Error('El resumen no puede quedar vacío.'); f.summary = s; }
  if (d.descripcion !== undefined) f.description = String(d.descripcion).trim() ? adfDe_(String(d.descripcion).slice(0, 30000)) : null;
  if (d.prioridadId) { if (!/^\d+$/.test(String(d.prioridadId))) throw new Error('Prioridad inválida.'); f.priority = { id: String(d.prioridadId) }; }
  if (d.etiquetas !== undefined) f.labels = (d.etiquetas || []).map(function (x) { return String(x).trim().replace(/\s+/g, '-'); }).filter(Boolean).slice(0, 30);
  if (d.vence !== undefined) { if (d.vence && !/^\d{4}-\d{2}-\d{2}$/.test(d.vence)) throw new Error('Fecha inválida.'); f.duedate = d.vence || null; }
  if (!Object.keys(f).length) return getJiraIssue(clave);
  jiraReq_('/rest/api/3/issue/' + clave, 'put', { fields: f });
  jiraLimpiarCache_();
  historial_('Jira', 'editar', clave, Object.keys(f).join(', '));
  return getJiraIssue(clave);
}

/** Seguir o dejar de seguir un issue (te llegan los avisos de Jira). */
function jiraObservar(clave, si) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  var yo = jiraMiId_();
  if (si) jiraReq_('/rest/api/3/issue/' + clave + '/watchers', 'post', yo);
  else jiraReq_('/rest/api/3/issue/' + clave + '/watchers?accountId=' + encodeURIComponent(yo), 'delete');
  return getJiraIssue(clave);
}

/** Sube archivos a un issue. adjuntos = [{nombre, tipo, b64}] */
function jiraAdjuntar(clave, adjuntos) {
  guard_();
  if (!JIRA_CLAVE.test(clave)) throw new Error('Clave inválida.');
  var a = jiraAuth_(), total = 0;
  (adjuntos || []).forEach(function (x) {
    var bytes = Utilities.base64Decode(String(x.b64 || ''));
    total += bytes.length; if (total > 20 * 1024 * 1024) throw new Error('Los adjuntos superan los 20 MB.');
    var r = UrlFetchApp.fetch(a.base + '/rest/api/3/issue/' + clave + '/attachments', {
      method: 'post', muteHttpExceptions: true,
      headers: { Authorization: a.auth, 'X-Atlassian-Token': 'no-check' },
      payload: { file: Utilities.newBlob(bytes, x.tipo || 'application/octet-stream', String(x.nombre || 'archivo').slice(0, 200)) },
    });
    if (r.getResponseCode() >= 300) throw new Error('Jira no aceptó ' + x.nombre + ' (' + r.getResponseCode() + ').');
  });
  jiraLimpiarCache_();
  historial_('Jira', 'adjuntar', clave, (adjuntos || []).length + ' archivo(s)');
  return getJiraIssue(clave);
}

/**
 * Link para abrir Slack en tu chat contigo mismo, donde escribís /ticket (el mismo flujo de Slack de siempre).
 * Slack no permite disparar un comando de barra desde afuera, así que la app te lleva al lugar justo.
 */
function getSlackTicketLink() {
  guard_();
  if (!props_().getProperty('SLACK_USER_TOKEN')) return { configurado: false };
  var c = CacheService.getUserCache().get('slack_ticket_link');
  if (c) return JSON.parse(c);
  var a = slackGet_('auth.test', {});
  var out = { configurado: true, web: 'https://app.slack.com/client/' + a.team_id, app: 'slack://open?team=' + a.team_id };
  try {
    var j = slackPost_('conversations.open', { users: a.user_id });
    out.web += '/' + j.channel.id; out.app = 'slack://channel?team=' + a.team_id + '&id=' + j.channel.id;
  } catch (e) { console.warn('Sin im:write, abro Slack sin chat: ' + e); }
  CacheService.getUserCache().put('slack_ticket_link', JSON.stringify(out), 21600);
  return out;
}

// ── Jira Service Management: lo mismo que el /ticket de Slack (mesa por área → tipo de pedido) ──

/** Mesas de servicio (áreas) y sus tipos de pedido. */
function getJsmMesas(forzar) {
  guard_();
  var p = props_();
  if (!p.getProperty('JIRA_TOKEN')) return { configurado: false };
  var cache = CacheService.getUserCache();
  if (!forzar) { var c = cache.get('jsm_mesas'); if (c) return JSON.parse(c); }
  var mesas = (jiraReq_('/rest/servicedeskapi/servicedesk?limit=50').values || []);
  var out = {
    configurado: true, base: p.getProperty('JIRA_BASE_URL'),
    mesas: mesas.map(function (m) {
      var tipos = [];
      try { tipos = (jiraReq_('/rest/servicedeskapi/servicedesk/' + m.id + '/requesttype?limit=100').values || []); } catch (e) { console.warn(e); }
      return {
        id: m.id, clave: m.projectKey, nombre: m.projectName,
        tipos: tipos.map(function (t) { return { id: t.id, nombre: t.name, desc: String(t.description || '').slice(0, 200) }; }),
      };
    }),
  };
  var s = JSON.stringify(out); if (s.length < 95000) cache.put('jsm_mesas', s, 3600);
  return out;
}

/** Campos que pide un tipo de pedido (para armar el formulario igual que en Jira). */
function getJsmCampos(mesaId, tipoId) {
  guard_();
  if (!/^\d+$/.test(String(mesaId)) || !/^\d+$/.test(String(tipoId))) throw new Error('Área o tipo inválido.');
  var j = jiraReq_('/rest/servicedeskapi/servicedesk/' + mesaId + '/requesttype/' + tipoId + '/field');
  return (j.requestTypeFields || []).map(function (f) {
    return {
      id: f.fieldId, nombre: f.name, requerido: !!f.required, ayuda: String(f.description || '').slice(0, 200),
      tipo: (f.jiraSchema && f.jiraSchema.type) || 'string', items: (f.jiraSchema && f.jiraSchema.items) || '',
      opciones: (f.validValues || []).map(function (v) { return { id: v.value, nombre: v.label }; }),
    };
  });
}

function jiraCuentaPorMail_(mail) {
  if (!mail) return '';
  try {
    var r = jiraReq_('/rest/api/3/user/search?query=' + encodeURIComponent(mail));
    var u = (r || []).filter(function (x) { return (x.emailAddress || '').toLowerCase() === mail.toLowerCase(); })[0] || (r || [])[0];
    return u ? u.accountId : '';
  } catch (e) { return ''; }
}

/**
 * Crea el pedido en la mesa elegida.
 * d = { mesaId, tipoId, resumen, descripcion, campos: {fieldId: valor}, solicitante: mail, adjuntos: [{nombre,tipo,b64}] }
 */
function crearJsm(d) {
  guard_();
  d = d || {};
  if (!/^\d+$/.test(String(d.mesaId)) || !/^\d+$/.test(String(d.tipoId))) throw new Error('Elegí el área y el tipo de pedido.');
  var resumen = String(d.resumen || '').trim().slice(0, 250);
  if (!resumen) throw new Error('Falta el resumen.');
  var valores = { summary: resumen };
  var desc = String(d.descripcion || '').trim();
  if (desc) valores.description = desc.slice(0, 30000);
  Object.keys(d.campos || {}).forEach(function (k) {
    if (!/^[a-z0-9_]+$/i.test(k) || k === 'summary' || k === 'description') return;
    var v = d.campos[k];
    if (v === '' || v == null) return;
    valores[k] = v;
  });
  var cuerpo = { serviceDeskId: String(d.mesaId), requestTypeId: String(d.tipoId), requestFieldValues: valores };
  var aviso = '';
  if (d.solicitante) {
    var acc = jiraCuentaPorMail_(String(d.solicitante).trim());
    if (acc) cuerpo.raiseOnBehalfOf = acc; else aviso = 'No encontré a ' + d.solicitante + ' en Jira, así que el pedido quedó a tu nombre.';
  }
  var r = jiraReq_('/rest/servicedeskapi/request', 'post', cuerpo);
  var clave = r.issueKey;
  var adj = d.adjuntos || [];
  if (adj.length) {
    try {
      var p = props_(), base = p.getProperty('JIRA_BASE_URL');
      var auth = 'Basic ' + Utilities.base64Encode(p.getProperty('JIRA_EMAIL') + ':' + p.getProperty('JIRA_TOKEN'));
      var ids = [], total = 0;
      adj.forEach(function (a) {
        var bytes = Utilities.base64Decode(String(a.b64 || ''));
        total += bytes.length; if (total > 20 * 1024 * 1024) throw new Error('Los adjuntos superan los 20 MB.');
        var up = UrlFetchApp.fetch(base + '/rest/servicedeskapi/servicedesk/' + d.mesaId + '/attachTemporaryFile', {
          method: 'post', muteHttpExceptions: true,
          headers: { Authorization: auth, 'X-Atlassian-Token': 'no-check', 'X-ExperimentalApi': 'opt-in' },
          payload: { file: Utilities.newBlob(bytes, a.tipo || 'application/octet-stream', String(a.nombre || 'archivo').slice(0, 200)) },
        });
        if (up.getResponseCode() >= 300) throw new Error('Jira no aceptó ' + a.nombre + ' (' + up.getResponseCode() + ').');
        (JSON.parse(up.getContentText()).temporaryAttachments || []).forEach(function (t) { ids.push(t.temporaryAttachmentId); });
      });
      if (ids.length) jiraReq_('/rest/servicedeskapi/request/' + clave + '/attachment', 'post', { temporaryAttachmentIds: ids, public: true });
    } catch (e) { aviso = (aviso ? aviso + ' ' : '') + 'El ticket se creó, pero no pude subir los adjuntos: ' + (e.message || e); }
  }
  jiraLimpiarCache_();
  historial_('Jira', 'crear pedido', clave, resumen);
  return { clave: clave, url: (r._links && r._links.web) || (props_().getProperty('JIRA_BASE_URL') + '/browse/' + clave), aviso: aviso };
}

// ───────────────────────── Avisos y notificaciones ─────────────────────────

/*
 * Avisos: una planilla aparte ("ACME · Avisos") para que después se pueda compartir
 * con toda la empresa en modo lectura y que Administración publique desde su propia app.
 * Se crea sola la primera vez que alguien publica.
 */
var AVISOS_COLUMNAS = ['ID', 'Fecha', 'Autor', 'Título', 'Texto', 'Importante', 'Hasta', 'Área'];

function avisosSS_(crear) {
  var id = props_().getProperty('AVISOS_SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  if (!crear) return null;
  var ss = SpreadsheetApp.create('ACME · Avisos');
  props_().setProperty('AVISOS_SHEET_ID', ss.getId());
  var sh = ss.getSheets()[0];
  sh.setName('Avisos');
  sh.getRange(1, 1, 1, AVISOS_COLUMNAS.length).setValues([AVISOS_COLUMNAS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return ss;
}

function hojaAvisos_(ss) { return ss.getSheetByName('Avisos') || ss.getSheets()[0]; }

function editoresAvisos_() {
  var p = props_();
  return (p.getProperty('AVISOS_EDITORES') || p.getProperty('ALLOWED_EMAILS') || Session.getEffectiveUser().getEmail())
    .split(',').map(function (x) { return x.trim().toLowerCase(); }).filter(String);
}

function leerAvisos_() {
  var ss = avisosSS_(false); if (!ss) return [];
  var v = hojaAvisos_(ss).getDataRange().getValues(); if (v.length < 2) return [];
  var h = v[0].map(norm_), col = function (n) { return h.indexOf(norm_(n)); };
  var c = { id: col('ID'), f: col('Fecha'), a: col('Autor'), t: col('Título'), x: col('Texto'), i: col('Importante'), hs: col('Hasta'), ar: col('Área') };
  var hoy = iso_(new Date());
  return v.slice(1).map(function (r) {
    var f = r[c.f] instanceof Date ? r[c.f] : (r[c.f] ? new Date(r[c.f]) : null);
    var hasta = r[c.hs] instanceof Date ? iso_(r[c.hs]) : String(r[c.hs] || '').slice(0, 10);
    var imp = r[c.i]; imp = imp === true || /^(si|sí|true|x|1)$/i.test(String(imp).trim());
    return {
      id: String(r[c.id] || ''), fecha: f && !isNaN(f) ? f.toISOString() : '', autor: String(r[c.a] || ''),
      titulo: enmascarar_(String(r[c.t] || '')), texto: enmascarar_(String(r[c.x] || '')),
      importante: imp, hasta: hasta, area: c.ar >= 0 ? String(r[c.ar] || '') : '',
    };
  }).filter(function (a) { return a.id && (a.titulo || a.texto) && (!a.hasta || a.hasta >= hoy); })
    .sort(function (a, b) { return (b.importante - a.importante) || b.fecha.localeCompare(a.fecha); });
}

/** Avisos vigentes, si el usuario puede publicar y hasta cuándo ya los vio. */
function getAvisos() {
  var email = guard_().toLowerCase();
  var id = props_().getProperty('AVISOS_SHEET_ID');
  return {
    configurado: !!id,
    url: id ? 'https://docs.google.com/spreadsheets/d/' + id + '/edit' : '',
    puedePublicar: editoresAvisos_().indexOf(email) !== -1,
    visto: +PropertiesService.getUserProperties().getProperty('VISTO_AVISOS') || 0,
    avisos: leerAvisos_(),
  };
}

function publicarAviso(d) {
  var email = guard_();
  if (editoresAvisos_().indexOf(email.toLowerCase()) === -1) throw new Error('No tenés permiso para publicar avisos.');
  var titulo = String(d.titulo || '').trim(), texto = String(d.texto || '').trim();
  if (!titulo) throw new Error('Falta el título.');
  if (titulo.length > 140) throw new Error('El título es muy largo (máximo 140 caracteres).');
  if (texto.length > 5000) throw new Error('El texto es muy largo (máximo 5000 caracteres).');
  var hasta = String(d.hasta || '').trim();
  if (hasta && !/^\d{4}-\d{2}-\d{2}$/.test(hasta)) throw new Error('La fecha "visible hasta" no es válida.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = hojaAvisos_(avisosSS_(true));
    var id = Utilities.getUuid().slice(0, 8);
    sh.appendRow([id, new Date(), email, titulo, texto, d.importante ? 'Sí' : '', hasta, String(d.area || '').trim().slice(0, 60)]);
  } finally { lock.releaseLock(); }
  historial_('Aviso', 'Publicado', id, titulo);
  return getAvisos();
}

function borrarAviso(id) {
  var email = guard_();
  if (editoresAvisos_().indexOf(email.toLowerCase()) === -1) throw new Error('No tenés permiso para borrar avisos.');
  var ss = avisosSS_(false); if (!ss) throw new Error('No hay planilla de avisos.');
  var sh = hojaAvisos_(ss), v = sh.getDataRange().getValues();
  var c = v[0].map(norm_).indexOf('id');
  for (var i = v.length - 1; i >= 1; i--) {
    if (String(v[i][c]) === String(id)) { sh.deleteRow(i + 1); historial_('Aviso', 'Borrado', id, String(v[i][3] || '')); return getAvisos(); }
  }
  throw new Error('No encontré ese aviso (¿ya lo borraron?).');
}

/** Guarda hasta cuándo el usuario ya vio avisos, notificaciones de Slack o mails (sin marcarlos como leídos en Gmail). */
function marcarVisto(tipo) {
  guard_();
  var k = { avisos: 'VISTO_AVISOS', slack: 'VISTO_SLACK', mail: 'VISTO_MAIL' }[tipo];
  if (!k) throw new Error('Tipo inválido.');
  var ahora = Date.now();
  PropertiesService.getUserProperties().setProperty(k, String(ahora));
  if (tipo === 'slack') CacheService.getUserCache().remove('notif_slack');
  return ahora;
}

/** Menciones y mensajes directos sin leer en Slack. */
function notifSlack_() {
  var cache = CacheService.getUserCache(), c = cache.get('notif_slack');
  if (c) return JSON.parse(c);
  var usuarios = slackUsuarios_(), yo = slackYo_();
  var out = { menciones: [], dms: [], faltaPermiso: '' };
  var rq = slack_('search.messages', { query: '<@' + yo + '>', sort: 'timestamp', sort_dir: 'desc', count: 12 });
  var j = JSON.parse(UrlFetchApp.fetch(rq.url, rq).getContentText());
  if (j.ok) {
    out.menciones = ((j.messages && j.messages.matches) || []).filter(function (m) { return m.user !== yo; }).map(function (m) {
      var ch = m.channel || {};
      return {
        canal: ch.id || '', canalNombre: ch.is_im ? (usuarios[m.user] || m.username || '') : (ch.name ? '#' + ch.name : ''),
        autor: usuarios[m.user] || m.username || '', texto: slackTexto_(m.text, usuarios).slice(0, 200), ts: m.ts,
      };
    });
  } else if (j.error === 'missing_scope') out.faltaPermiso = 'search:read';
  var convs = getSlackConversaciones();
  var dms = (convs.conversaciones || []).filter(function (x) { return (x.tipo === 'dm' || x.tipo === 'grupo') && x.ultimo && x.ultimo.uid !== yo; })
    .sort(function (a, b) { return b.ultimo.ts - a.ultimo.ts; }).slice(0, 15);
  if (dms.length) {
    var rs = UrlFetchApp.fetchAll(dms.map(function (x) { return slack_('conversations.info', { channel: x.id }); }));
    dms.forEach(function (x, i) {
      var r = {}; try { r = JSON.parse(rs[i].getContentText()); } catch (e) {}
      var ch = r.channel || {};
      var n = ch.unread_count_display != null ? ch.unread_count_display : (ch.last_read && +x.ultimo.ts > +ch.last_read ? 1 : 0);
      if (r.ok && n > 0) out.dms.push({ canal: x.id, nombre: x.nombre, tipo: x.tipo, n: n, texto: x.ultimo.texto, autor: x.ultimo.autor, ts: x.ultimo.ts });
    });
  }
  var s = JSON.stringify(out); if (s.length < 95000) cache.put('notif_slack', s, 120);
  return out;
}

/** Todo lo que va a la campanita del Inicio (los mails los trae getMails). */
function getNotificaciones() {
  guard_();
  var up = PropertiesService.getUserProperties();
  var out = { avisos: [], slack: null, vistoAvisos: +up.getProperty('VISTO_AVISOS') || 0, vistoSlack: +up.getProperty('VISTO_SLACK') || 0, vistoMail: +up.getProperty('VISTO_MAIL') || 0 };
  try { out.avisos = leerAvisos_().slice(0, 15); } catch (e) { out.errorAvisos = String(e.message || e); }
  if (props_().getProperty('SLACK_USER_TOKEN')) {
    try { out.slack = notifSlack_(); } catch (e) { out.slack = { menciones: [], dms: [], error: String(e.message || e) }; }
  }
  return out;
}

// ───────────────────────── Personalización ─────────────────────────

/* Preferencias de cada usuario (colores, menú, tarjetas del Inicio). Viven en sus User Properties. */
function getPrefs_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty('PREFS') || '{}'); } catch (e) { return {}; }
}

function guardarPrefs(p) {
  guard_();
  var lista = function (v) { return (Array.isArray(v) ? v : []).map(String).filter(function (x) { return /^[a-z]{2,20}$/.test(x); }).slice(0, 40); };
  var uno = function (v, ok, def) { return ok.indexOf(v) !== -1 ? v : def; };
  var limpio = {
    acento: uno(p.acento, ['azul', 'violeta', 'rosa', 'rojo', 'naranja', 'verde', 'turquesa', 'grafito'], 'azul'),
    fondo: uno(p.fondo, ['aurora', 'suave', 'liso'], 'aurora'),
    tema: uno(p.tema, ['auto', 'claro', 'oscuro'], 'auto'),
    letra: uno(p.letra, ['normal', 'grande'], 'normal'),
    ocultas: lista(p.ocultas), orden: lista(p.orden), inicioOcultas: lista(p.inicioOcultas),
    // Tickets de compra de hardware ya registrados en el stock (o marcados "No es").
    stockTk: (Array.isArray(p.stockTk) ? p.stockTk : []).map(String).filter(function (x) { return /^[\w#.-]{1,40}$/.test(x); }).slice(-300),
  };
  PropertiesService.getUserProperties().setProperty('PREFS', JSON.stringify(limpio));
  return limpio;
}

// ───────────────────────── Calendario ─────────────────────────

/*
 * Calendario: el tuyo (el principal de Google Calendar) + uno general de la empresa.
 * El general es un calendario de Google aparte; su ID se guarda en CAL_GENERAL_ID.
 * Los eventos se crean sin invitados, así que no sale ningún mail a nadie.
 */
function fechaLocal_(f, h) {
  return Utilities.parseDate(f + ' ' + (h || '00:00') + ':00', Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

function calGeneral_() {
  var id = props_().getProperty('CAL_GENERAL_ID');
  if (!id) return null;
  var c = CalendarApp.getCalendarById(id);
  if (!c) { try { c = CalendarApp.subscribeToCalendar(id); } catch (e) { c = null; } }
  return c;
}

function eventoJson_(e, cal) {
  var todo = e.isAllDayEvent();
  var ini = todo ? e.getAllDayStartDate() : e.getStartTime(), fin = todo ? e.getAllDayEndDate() : e.getEndTime();
  return {
    id: e.getId(), cal: cal, titulo: enmascarar_(e.getTitle() || '(sin título)'),
    inicio: todo ? iso_(ini) : ini.toISOString(), fin: todo ? iso_(new Date(fin.getTime() - 86400000)) : fin.toISOString(), todoElDia: todo,
    lugar: e.getLocation() || '', desc: enmascarar_(htmlATexto_(e.getDescription() || '')).slice(0, 1500),
    color: String(e.getColor() || ''), recurrente: e.isRecurringEvent(),
    k: e.getId() + '|' + (todo ? iso_(ini) : ini.toISOString()),
  };
}

/** Eventos entre dos fechas (yyyy-mm-dd), de tu calendario y del general. */
function getCalendario(desde, hasta) {
  guard_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(desde)) || !/^\d{4}-\d{2}-\d{2}$/.test(String(hasta))) throw new Error('Rango de fechas inválido.');
  var d = fechaLocal_(desde), h = new Date(fechaLocal_(hasta).getTime() + 86400000 - 1000);
  if (isNaN(d) || isNaN(h) || h - d > 100 * 86400000) throw new Error('Rango de fechas inválido.');
  var mio = CalendarApp.getDefaultCalendar(), gen = calGeneral_();
  var ev = mio.getEvents(d, h).map(function (e) { return eventoJson_(e, 'mio'); });
  if (gen) ev = ev.concat(gen.getEvents(d, h).map(function (e) { return eventoJson_(e, 'general'); }));
  return {
    eventos: ev.sort(function (a, b) { return a.inicio.localeCompare(b.inicio); }),
    general: gen ? { nombre: gen.getName(), propio: gen.isOwnedByMe() } : null,
  };
}

function calDestino_(cual) {
  if (cual === 'general') { var g = calGeneral_(); if (!g) throw new Error('No hay calendario general configurado.'); return g; }
  return CalendarApp.getDefaultCalendar();
}

var EV_COLORES = ['1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11'];
var EV_REPETIR = { diario: 'addDailyRule', semanal: 'addWeeklyRule', mensual: 'addMonthlyRule', anual: 'addYearlyRule' };

/**
 * Crea un evento sin invitados.
 * d: {titulo, fecha, fechaFin?, horaIni?, horaFin?, todoElDia, lugar, desc, cal, color?, repetir?, hasta?}
 * Puede durar varios días (fechaFin) y repetirse (diario, semanal, mensual o anual, hasta una fecha opcional).
 */
function crearEvento(d) {
  guard_();
  var titulo = String(d.titulo || '').trim();
  if (!titulo) throw new Error('Falta el título.');
  var esF = function (x) { return /^\d{4}-\d{2}-\d{2}$/.test(String(x || '')); };
  if (!esF(d.fecha)) throw new Error('Fecha inválida.');
  if (d.fechaFin && !esF(d.fechaFin)) throw new Error('Fecha de fin inválida.');
  if (d.fechaFin && d.fechaFin < d.fecha) throw new Error('La fecha de fin tiene que ser igual o posterior al inicio.');
  if (d.color && EV_COLORES.indexOf(String(d.color)) < 0) throw new Error('Color inválido.');
  if (d.repetir && !EV_REPETIR[d.repetir]) throw new Error('Repetición inválida.');
  if (d.hasta && (!esF(d.hasta) || d.hasta < d.fecha)) throw new Error('La fecha "hasta" de la repetición no es válida.');
  var cal = calDestino_(d.cal), op = { location: String(d.lugar || '').slice(0, 200), description: String(d.desc || '').slice(0, 4000) }, e;
  var rec = null;
  if (d.repetir) {
    rec = CalendarApp.newRecurrence();
    var regla = rec[EV_REPETIR[d.repetir]]();
    if (d.hasta) regla.until(fechaLocal_(d.hasta, '23:59'));
  }
  var varios = d.fechaFin && d.fechaFin > d.fecha;
  if (d.todoElDia || !d.horaIni) {
    var ini = fechaLocal_(d.fecha, '12:00');
    if (rec) {
      if (varios) throw new Error('Un evento de todo el día que dura varios días no se puede repetir. Hacelo con horario o de un solo día.');
      e = cal.createAllDayEventSeries(titulo, ini, rec, op);
    } else {
      e = varios ? cal.createAllDayEvent(titulo, ini, new Date(fechaLocal_(d.fechaFin, '12:00').getTime() + 86400000), op) : cal.createAllDayEvent(titulo, ini, op);
    }
  } else {
    if (!/^\d{2}:\d{2}$/.test(d.horaIni) || (d.horaFin && !/^\d{2}:\d{2}$/.test(d.horaFin))) throw new Error('Hora inválida.');
    var i2 = fechaLocal_(d.fecha, d.horaIni), f2 = d.horaFin ? fechaLocal_(d.fechaFin || d.fecha, d.horaFin) : new Date(i2.getTime() + 3600000);
    if (f2 <= i2) throw new Error('El fin tiene que ser después del inicio.');
    e = rec ? cal.createEventSeries(titulo, i2, f2, rec, op) : cal.createEvent(titulo, i2, f2, op);
  }
  if (d.color) e.setColor(String(d.color));
  historial_('Calendario', 'Evento creado', d.cal || 'mio', titulo + ' · ' + d.fecha + (d.fechaFin && d.fechaFin !== d.fecha ? ' al ' + d.fechaFin : '') + (d.repetir ? ' · se repite ' + d.repetir : ''));
  if (rec) return { ok: true };
  return eventoJson_(e, d.cal === 'general' ? 'general' : 'mio');
}

/** Busca la ocurrencia exacta (en eventos que se repiten todas comparten el mismo id). */
function eventoExacto_(cal, id, inicio) {
  if (inicio) {
    var todo = /^\d{4}-\d{2}-\d{2}$/.test(inicio);
    var t = todo ? fechaLocal_(inicio, '12:00') : new Date(inicio);
    if (!isNaN(t)) {
      var L = todo ? cal.getEventsForDay(t) : cal.getEvents(new Date(t.getTime() - 60000), new Date(t.getTime() + 60000));
      for (var i = 0; i < L.length; i++) {
        if (L[i].getId() !== id) continue;
        var ini = L[i].isAllDayEvent() ? iso_(L[i].getAllDayStartDate()) : L[i].getStartTime().toISOString();
        if (ini === inicio) return L[i];
      }
    }
  }
  return cal.getEventById(id);
}

/** Borra un evento. Si se repite: serie = true borra todas las repeticiones, si no solo esa. */
function borrarEvento(id, cual, inicio, serie) {
  guard_();
  var cal = calDestino_(cual), e = eventoExacto_(cal, id, inicio);
  if (!e) throw new Error('No encontré el evento (¿ya lo borraron?).');
  var t = e.getTitle();
  if (serie && e.isRecurringEvent()) e.getEventSeries().deleteEventSeries(); else e.deleteEvent();
  historial_('Calendario', serie ? 'Serie borrada' : 'Evento borrado', cual || 'mio', t);
  return true;
}

/** Cambia el color de un evento. Si se repite, cambia toda la serie. */
function colorEvento(id, cual, inicio, color) {
  guard_();
  if (EV_COLORES.indexOf(String(color)) < 0) throw new Error('Elegí un color.');
  var e = eventoExacto_(calDestino_(cual), id, inicio);
  if (!e) throw new Error('No encontré el evento.');
  var x = e.isRecurringEvent() ? e.getEventSeries() : e;
  x.setColor(String(color));
  return true;
}

/** Crea el calendario general "ACME · General" en tu cuenta (para probar; después se comparte). */
function crearCalendarioGeneral() {
  guard_();
  var ya = calGeneral_(); if (ya) return { nombre: ya.getName() };
  var c = CalendarApp.createCalendar('ACME · General', { color: CalendarApp.Color.ORANGE, summary: 'Eventos generales de la empresa' });
  props_().setProperty('CAL_GENERAL_ID', c.getId());
  return { nombre: c.getName() };
}

/** Usa un calendario que ya existe como general (por ID o por nombre exacto). */
function usarCalendarioGeneral(idONombre) {
  guard_();
  var v = String(idONombre || '').trim(); if (!v) throw new Error('Falta el calendario.');
  var c = /@/.test(v) ? CalendarApp.getCalendarById(v) : (CalendarApp.getCalendarsByName(v)[0] || null);
  if (!c) throw new Error('No encontré ese calendario. Probá con el ID (Configuración del calendario → Integrar calendario).');
  props_().setProperty('CAL_GENERAL_ID', c.getId());
  return { nombre: c.getName() };
}

// ───────────────────────── Ajustes ─────────────────────────

/** Guarda ajustes. Los tokens son de solo escritura: nunca se devuelven. */
function guardarAjustes(a) {
  guard_();
  var p = props_();
  if (a.slackToken) {
    if (!/^xoxp-/.test(a.slackToken)) throw new Error('El token de Slack tiene que ser un User OAuth Token (empieza con xoxp-).');
    p.setProperty('SLACK_USER_TOKEN', a.slackToken.trim());
    CacheService.getUserCache().remove('slack_convs');
  }
  if (a.quitarSlack) p.deleteProperty('SLACK_USER_TOKEN');
  if (a.jiraBase !== undefined) {
    var b = String(a.jiraBase).trim().replace(/\/+$/, '');
    if (b && !/^https:\/\/[\w-]+\.atlassian\.net$/.test(b)) throw new Error('La URL de Jira tiene que ser del tipo https://tuempresa.atlassian.net');
    b ? p.setProperty('JIRA_BASE_URL', b) : p.deleteProperty('JIRA_BASE_URL');
  }
  if (a.jiraEmail !== undefined) p.setProperty('JIRA_EMAIL', String(a.jiraEmail).trim());
  if (a.jiraToken) p.setProperty('JIRA_TOKEN', String(a.jiraToken).trim());
  if (a.jiraJql !== undefined) a.jiraJql ? p.setProperty('JIRA_JQL', a.jiraJql) : p.deleteProperty('JIRA_JQL');
  if (a.quitarJira) p.deleteProperty('JIRA_TOKEN');
  if (a.iaKey) {
    if (!iaProveedor_(a.iaKey)) throw new Error('No reconozco esa clave: la de Claude empieza con sk-ant- y la de Gemini con AIza o AQ.');
    p.setProperty('IA_KEY', String(a.iaKey).trim());
  }
  if (a.quitarIa) p.deleteProperty('IA_KEY');
  if (a.jiraToken || a.jiraJql !== undefined || a.quitarJira || a.jiraBase !== undefined || a.jiraEmail !== undefined) { jiraLimpiarCache_(); CacheService.getUserCache().remove('jira_yo'); }
  if (a.slackCanales !== undefined) p.setProperty('SLACK_CANALES', a.slackCanales);
  if (a.gmailQuerySoporte !== undefined) p.setProperty('GMAIL_QUERY_SOPORTE', a.gmailQuerySoporte);
  if (a.inventario !== undefined) {
    var m = String(a.inventario).match(/[-\w]{25,}/);
    if (a.inventario && !m) throw new Error('No reconozco ese link de planilla.');
    if (m) { SpreadsheetApp.openById(m[0]); p.setProperty('INVENTORY_SHEET_ID', m[0]); } else p.deleteProperty('INVENTORY_SHEET_ID');
    if (a.inventarioTab !== undefined) a.inventarioTab ? p.setProperty('INVENTORY_TAB', a.inventarioTab) : p.deleteProperty('INVENTORY_TAB');
  }
  if (a.allowedEmails) p.setProperty('ALLOWED_EMAILS', a.allowedEmails);
  if (a.firmaTexto !== undefined) {
    // Firma propia opcional (texto): reemplaza a la de Gmail. Vacía = usar la de Gmail.
    a.firmaTexto ? p.setProperty('FIRMA_HTML', escHtml_(a.firmaTexto).replace(/\n/g, '<br>')) : p.deleteProperty('FIRMA_HTML');
    CacheService.getUserCache().remove('firma_html');
  }
  historial_('Ajustes', 'editar', '', Object.keys(a).filter(function (k) { return k !== 'slackToken' && k !== 'jiraToken' && k !== 'iaKey'; }).join(', ') + (a.slackToken ? ', slackToken (oculto)' : '') + (a.jiraToken ? ', jiraToken (oculto)' : '') + (a.iaKey ? ', iaKey (oculta)' : ''));
  return estadoIntegraciones_();
}

/** Ejecutar una vez desde el editor: crea la planilla de datos y carga las personas. */
function instalar() {
  datosSS_();
  sembrarPersonas();
  Logger.log('Listo. Planilla de datos: https://docs.google.com/spreadsheets/d/' + props_().getProperty('DATA_SHEET_ID'));
}

// ───────────────────────── Asistente (RAG sobre instructivos y tickets resueltos) ─────────────────────────
/*
 * Base de conocimiento: guía de IT, soluciones guardadas desde la app, documentos de la carpeta INSTRUCTIVOS
 * y tickets resueltos con solución escrita. El índice (búsqueda por palabras, tipo BM25) vive en un archivo
 * JSON en tu Drive, al lado de la planilla de datos. A la IA solo viajan la pregunta y los 8 fragmentos más
 * relevantes, ya con las contraseñas tapadas; nunca el nombre de quién pidió el ticket.
 */
var RAG_STOP = ('a al algo alguien algun alguna algunas algunos ante antes aun bien cada como con contra cual cuando de del desde donde dos el ella ellos en entre era eran es esa ese eso esta estaba estan este esto estos fue hace hacer hay hasta la las le les lo los mas me mi mis muy nada ni no nos o otra otro para pero poco por porque que quien se ser si sin sobre solo son su sus tambien te tengo tiene todo todos tu un una uno unos usted ya yo hola gracias buen buenas dia dias favor necesito puede pueden podes').split(' ');
var RAG_SINONIMOS = [
  ['mail', 'correo', 'outlook', 'gmail', 'email', 'casilla', 'bandeja'], ['vpn', 'forticlient', 'fortinet', 'remoto', 'remota', 'casa', 'teletrabajo', 'afuera'],
  ['impresora', 'imprimir', 'impresion', 'escaner', 'scanner', 'escanear'], ['contrasena', 'clave', 'password', 'bloqueado', 'bloqueada', 'desbloquear', 'resetear'],
  ['pc', 'computadora', 'notebook', 'laptop', 'equipo', 'maquina'], ['internet', 'red', 'wifi', 'conexion', 'conectar', 'cable'],
  ['teams', 'meet', 'videollamada', 'reunion', 'zoom'], ['drive', 'carpeta', 'compartida', 'permiso', 'acceso'], ['celular', 'telefono', 'movil', 'whatsapp'],
  ['lento', 'lenta', 'tarda', 'cuelga', 'colgado', 'congela'], ['pantalla', 'monitor', 'imagen', 'hdmi'], ['firma', 'firmas'], ['usuario', 'cuenta', 'login', 'ingresar', 'entrar'],
];
/* Raíz liviana para español: "conectarme", "conectar" y "conectado" quedan iguales. */
function ragRaiz_(w) {
  if (w.length > 6) w = w.replace(/(ar|er|ir)(me|te|se|nos|lo|la|le|les|los|las)$/, '$1');
  if (w.length > 6) w = w.replace(/(aciones|acion|amente|mente|idades|idad|ando|iendo|ados|idos|adas|idas)$/, '');
  if (w.length > 4) w = w.replace(/(es|s)$/, '');
  if (w.length > 5) w = w.replace(/(ado|ido|ada|ida)$/, '');
  if (w.length > 5) w = w.replace(/[aeo]$/, '');
  if (w.length > 5) w = w.replace(/(ar|er|ir)$/, '');
  return w;
}
function ragTok_(s) {
  return norm_(s).replace(/[^a-z0-9 ]/g, ' ').split(' ')
    .filter(function (w) { return w.length > 1 && RAG_STOP.indexOf(w) === -1 && !/^\d{1,2}$/.test(w); }).map(ragRaiz_);
}
var RAG_SIN_RAICES_ = null;
function ragSinonimos_(raiz) {
  if (!RAG_SIN_RAICES_) RAG_SIN_RAICES_ = RAG_SINONIMOS.map(function (g) { return g.map(ragRaiz_); });
  var out = [];
  RAG_SIN_RAICES_.forEach(function (g) { if (g.indexOf(raiz) !== -1) g.forEach(function (x) { if (x !== raiz && out.indexOf(x) === -1) out.push(x); }); });
  return out;
}
function ragTrozos_(texto, max) {
  texto = String(texto || '').replace(/\r/g, '').replace(/\n{3,}/g, '\n\n').trim();
  if (texto.length <= max) return texto ? [texto] : [];
  var out = [], cur = '';
  texto.split(/\n+/).forEach(function (p) {
    if (cur && (cur + '\n' + p).length > max) { out.push(cur); cur = ''; }
    while (p.length > max) { out.push(p.slice(0, max)); p = p.slice(max); }
    cur += (cur ? '\n' : '') + p;
  });
  if (cur) out.push(cur);
  return out;
}
function ragDocsCarpeta_(carpeta, prof, out, lim) {
  var fs = carpeta.getFilesByType(MimeType.GOOGLE_DOCS);
  while (fs.hasNext() && out.length < lim) {
    var f = fs.next(); if (f.getId() === CONFIG.INSTR_GUIA_ID) continue;
    try { out.push({ nombre: f.getName(), url: f.getUrl(), texto: taparCredenciales_(DocumentApp.openById(f.getId()).getBody().getText()) }); }
    catch (e) { console.warn('RAG doc ' + f.getName() + ': ' + e); }
  }
  if (prof <= 0) return;
  var ds = carpeta.getFolders();
  while (ds.hasNext() && out.length < lim) ragDocsCarpeta_(ds.next(), prof - 1, out, lim);
}

/** Arma el índice desde cero y lo guarda en Drive. */
function ragConstruir_() {
  var docs = [], avisos = [];
  var add = function (tipo, titulo, ref, texto, fecha) {
    ragTrozos_(texto, 1400).forEach(function (t, i, a) {
      docs.push({ tipo: tipo, titulo: String(titulo || '').slice(0, 140) + (a.length > 1 ? ' (' + (i + 1) + '/' + a.length + ')' : ''), ref: ref || '', fecha: fecha || '', texto: t });
    });
  };
  try { seccionesGuia_().forEach(function (s) { add('guia', s.titulo, s.url, s.texto); }); } catch (e) { avisos.push('Guía de IT: ' + (e.message || e)); }
  try {
    leerColeccion_('Instructivos').forEach(function (r) {
      add('instructivo', r['Título'], r.Documento || '', ['Problema: ' + (r.Problema || ''), 'Solución:\n' + (r['Solución'] || ''), r.Etiquetas ? 'Etiquetas: ' + r.Etiquetas : ''].filter(String).join('\n'), r.Fecha);
    });
  } catch (e) { avisos.push('Soluciones guardadas: ' + (e.message || e)); }
  try { var ds = []; ragDocsCarpeta_(carpetaInstr_(), 2, ds, 80); ds.forEach(function (d) { add('documento', d.nombre, d.url, d.texto); }); }
  catch (e) { avisos.push('Carpeta INSTRUCTIVOS: ' + (e.message || e)); }
  try {
    leerTickets_().forEach(function (t) {
      var sol = String(t.solucion || '').trim(); if (sol.length < 6) return;
      add('ticket', String(t.ticket || '').replace(/\s+/g, ' ').slice(0, 110), t.tab + '#' + t.id, 'Problema: ' + t.ticket + '\nSolución: ' + sol, t.fecha);
    });
  } catch (e) { avisos.push('Tickets: ' + (e.message || e)); }
  var df = {}, largoTotal = 0;
  docs.forEach(function (d) {
    var tf = {}, toks = ragTok_(d.titulo).concat(ragTok_(d.titulo), ragTok_(d.texto));
    toks.forEach(function (w) { tf[w] = (tf[w] || 0) + 1; });
    Object.keys(tf).forEach(function (w) { df[w] = (df[w] || 0) + 1; });
    d.n = toks.length; largoTotal += toks.length;
    d.tf = Object.keys(tf).map(function (w) { return w + ':' + tf[w]; }).join(' ');
  });
  var porTipo = {}; docs.forEach(function (d) { porTipo[d.tipo] = (porTipo[d.tipo] || 0) + 1; });
  var idx = { v: 1, fecha: new Date().toISOString(), N: docs.length, prom: docs.length ? largoTotal / docs.length : 1, df: df, docs: docs, porTipo: porTipo, avisos: avisos };
  var json = JSON.stringify(idx), p = props_(), id = p.getProperty('RAG_FILE_ID'), f = null;
  if (id) { try { f = DriveApp.getFileById(id); if (f.isTrashed()) f = null; } catch (e) { f = null; } }
  if (f) f.setContent(json);
  else {
    var nombre = 'Soporte IT — índice del asistente (no borrar).json';
    try { f = DriveApp.getFileById(datosSS_().getId()).getParents().next().createFile(nombre, json, 'application/json'); }
    catch (e) { f = DriveApp.createFile(nombre, json, 'application/json'); }
    p.setProperty('RAG_FILE_ID', f.getId());
  }
  var est = { fecha: idx.fecha, N: idx.N, porTipo: porTipo, avisos: avisos };
  p.setProperty('RAG_ESTADO', JSON.stringify(est));
  historial_('Asistente', 'indexar', idx.N, JSON.stringify(porTipo));
  RAG_IDX_ = idx;
  return est;
}
var RAG_IDX_ = null;
function ragIndice_() {
  if (RAG_IDX_) return RAG_IDX_;
  var id = props_().getProperty('RAG_FILE_ID'), idx = null;
  if (id) { try { idx = JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()); } catch (e) { idx = null; } }
  if (!idx || !idx.docs || Date.now() - new Date(idx.fecha).getTime() > 7 * 864e5) { ragConstruir_(); return RAG_IDX_; }
  RAG_IDX_ = idx; return idx;
}
function ragBuscar_(idx, consulta, k) {
  var q = ragTok_(consulta), pesos = {};
  q.forEach(function (w) { pesos[w] = Math.max(pesos[w] || 0, 1); ragSinonimos_(w).forEach(function (s) { pesos[s] = Math.max(pesos[s] || 0, 0.45); }); });
  var terms = Object.keys(pesos).filter(function (w) { return idx.df[w]; });
  if (!terms.length) return [];
  var k1 = 1.2, b = 0.75, N = idx.N, hoy = Date.now();
  var idf = {}; terms.forEach(function (w) { idf[w] = Math.log(1 + (N - idx.df[w] + 0.5) / (idx.df[w] + 0.5)); });
  if (!idx._tf) idx._tf = idx.docs.map(function (d) { var o = {}; d.tf.split(' ').forEach(function (p) { var c = p.lastIndexOf(':'); if (c > 0) o[p.slice(0, c)] = +p.slice(c + 1); }); return o; });
  var res = [];
  idx.docs.forEach(function (d, i) {
    var s = 0, tf = idx._tf[i];
    for (var t = 0; t < terms.length; t++) {
      var w = terms[t], f = tf[w] || 0;
      if (f) s += pesos[w] * idf[w] * (f * (k1 + 1)) / (f + k1 * (1 - b + b * d.n / idx.prom));
    }
    if (s <= 0) return;
    if (d.tipo !== 'ticket') s *= 1.35;
    else if (d.fecha && hoy - new Date(d.fecha).getTime() < 365 * 864e5) s *= 1.1;
    res.push({ i: i, s: s });
  });
  res.sort(function (a, b) { return b.s - a.s; });
  var out = [], tickets = 0, max = res.length ? res[0].s : 0;
  for (var j = 0; j < res.length && out.length < k; j++) {
    var d = idx.docs[res[j].i];
    if (res[j].s < max * 0.18) break;
    if (d.tipo === 'ticket' && ++tickets > 5) continue;
    out.push({ tipo: d.tipo, titulo: d.titulo, ref: d.ref, fecha: d.fecha, texto: d.texto, puntaje: Math.round(res[j].s * 10) / 10 });
  }
  return out;
}

var RAG_SISTEMA = [
  'Sos el asistente del área de soporte IT de una empresa financiera en Uruguay. Le respondés al técnico de IT (no al usuario final).',
  'Te paso su pregunta y fragmentos numerados de su propia base de conocimiento: guía de IT, instructivos y tickets que ya resolvió.',
  '',
  'Cómo responder:',
  '- Basate en los fragmentos. Cuando uses uno, citá su número entre corchetes, por ejemplo [2]. Podés citar varios.',
  '- Si los fragmentos traen pasos, dalos como lista numerada, en orden y con los detalles concretos que aparezcan (menús, nombres de equipos, convenciones como UY___ o ACME2___, empresas ACME, ACME2, ACME SUR).',
  '- Si un ticket viejo resolvió algo parecido, decilo ("en un caso parecido se resolvió así [3]").',
  '- Si los fragmentos no alcanzan o no tienen que ver, decilo claro al principio ("No lo encontré en tus instructivos ni en tickets anteriores."). Después podés sugerir pasos generales, avisando que son una sugerencia general y no salen de su base.',
  '- No inventes servidores, IPs, rutas, usuarios ni licencias que no estén en los fragmentos.',
  '- Nunca escribas contraseñas, códigos ni claves, aunque aparezcan: poné "la contraseña correspondiente".',
  '- No nombres a las personas que pidieron los tickets; hablá de "el usuario".',
  '- Español rioplatense (vos), directo y corto: lo justo para resolver.',
  '',
  'Campos: respuesta (texto, podés usar saltos de línea y listas con "1."), fuentes (números de los fragmentos que usaste), encontrado (true si la respuesta sale de los fragmentos).',
].join('\n');
var RAG_ESQUEMA = {
  type: 'object', additionalProperties: false, required: ['respuesta', 'fuentes', 'encontrado'],
  properties: { respuesta: { type: 'string' }, fuentes: { type: 'array', items: { type: 'integer' } }, encontrado: { type: 'boolean' } },
};

/* ───────────── Pedidos de tickets: lo acordado después por mail manda sobre el ticket ───────────── */
var PEDIDO_SISTEMA = 'Trabajás para el área de IT de una empresa. Te paso el texto de un ticket con un pedido (hardware o licencias) y los mails que se mandaron o llegaron después sobre ese tema, del más viejo al más nuevo. Decidí qué se va a recibir o asignar al final: el producto o modelo exacto y la cantidad. Lo último que se acordó en los mails (cotización aceptada, confirmación del proveedor, factura, cambio de modelo) manda por sobre el ticket. Si los mails no hablan de este pedido o no cambian nada, devolvé cambio=false con lo del ticket y mail=0. Si el ticket pide varias cosas, respondé solo por la que dice "Lo que se entendió del ticket". Nunca inventes un modelo, producto o cantidad que no aparezca en el texto. nombre: tipo + marca + modelo, corto (por ejemplo "Laptop Lenovo ThinkPad E14 Gen 6" o "Adobe Acrobat Pro"). plan: el plan o edición de la licencia si se menciona, si no vacío. cantidad: 0 si no se sabe. mail: el número del mail de donde sacaste el dato final, o 0. motivo: una frase corta en español rioplatense que diga qué cambió.';
var PEDIDO_ESQUEMA = { type: 'object', properties: { nombre: { type: 'string' }, cantidad: { type: 'integer' }, plan: { type: 'string' }, cambio: { type: 'boolean' }, mail: { type: 'integer' }, motivo: { type: 'string' } }, required: ['nombre', 'cantidad', 'plan', 'cambio', 'mail', 'motivo'], additionalProperties: false };

/** Saca de un mail las partes citadas de mensajes anteriores, para no leer lo mismo dos veces. */
function sinCitas_(t) {
  t = String(t || '');
  var m = t.search(/^\s*(El .{5,160}escribi[oó]:|On .{5,160}wrote:|-{2,}\s*(Original Message|Mensaje original)|De:\s.+\n\s*(Enviado|Fecha|Date|Sent):)/im);
  if (m > 0) t = t.slice(0, m);
  return t.split('\n').filter(function (l) { return !/^\s*>/.test(l); }).join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/**
 * Busca los mails posteriores a un ticket de pedido (cotizaciones, confirmaciones) y, con la IA de Ajustes,
 * decide el modelo y la cantidad que se acordaron al final. Solo lee: no marca nada como leído.
 */
function pedidoSegunMails(o) {
  guard_();
  o = o || {};
  var pal = (o.palabras || []).map(function (w) { return String(w).trim(); })
    .filter(function (w) { return /^[a-z0-9áéíóúñü.+\- ]{2,30}$/i.test(w); }).slice(0, 8);
  if (!pal.length) return { mails: 0 };
  var f = new Date(o.fecha); if (isNaN(f.getTime())) f = new Date(Date.now() - 30 * 864e5);
  var desde = new Date(f.getTime() - 864e5);
  var q = 'after:' + Math.floor(desde.getTime() / 1000) + ' (' + pal.map(function (w) { return /\s/.test(w) ? '"' + w.replace(/"/g, '') + '"' : w; }).join(' OR ') + ') -in:chats -in:spam -in:trash';
  var msgs = [];
  GmailApp.search(q, 0, 8).forEach(function (h) {
    h.getMessages().forEach(function (m) {
      if (m.isDraft() || m.isInTrash() || m.getDate() < desde) return;
      var cu = sinCitas_(m.getPlainBody()).slice(0, 1500);
      if (cu) msgs.push({ hilo: h.getId(), fecha: m.getDate(), de: String(m.getFrom()).replace(/\s*<[^>]*>\s*$/, '').replace(/"/g, '') || 'Sin remitente', asunto: m.getSubject(), cuerpo: enmascarar_(cu) });
    });
  });
  msgs.sort(function (a, b) { return a.fecha - b.fecha; });
  msgs = msgs.slice(-10);
  if (!msgs.length) return { mails: 0 };
  var info = msgs.map(function (m) { return { hilo: m.hilo, fecha: m.fecha.toISOString(), de: m.de, asunto: m.asunto }; });
  if (!iaProveedor_(props_().getProperty('IA_KEY'))) return { mails: msgs.length, sinIA: true, lista: info.slice(-5).reverse() };
  var tz = Session.getScriptTimeZone() || 'America/Montevideo';
  var texto = 'TICKET (' + String(o.tipo || 'pedido').slice(0, 20) + '): ' + enmascarar_(String(o.texto || '').slice(0, 800)) +
    '\nLo que se entendió del ticket: ' + String(o.pedido || '').slice(0, 150) + (o.cantidad ? ' × ' + o.cantidad : '') + '\n\nMAILS:\n' +
    msgs.map(function (m, i) { return '[' + (i + 1) + '] ' + Utilities.formatDate(m.fecha, tz, 'dd/MM/yyyy HH:mm') + ' · ' + m.de + ' · ' + m.asunto + '\n' + m.cuerpo; }).join('\n\n');
  var r = iaJson_(PEDIDO_SISTEMA, PEDIDO_ESQUEMA, texto.slice(0, 16000)) || {};
  var k = Math.round(+r.mail || 0), fuente = k >= 1 && k <= info.length ? info[k - 1] : null, nombre = String(r.nombre || '').trim().slice(0, 120);
  return {
    mails: msgs.length, cambio: !!r.cambio && !!fuente && !!nombre, nombre: nombre,
    cantidad: Math.max(0, Math.min(500, Math.round(+r.cantidad || 0))), plan: String(r.plan || '').trim().slice(0, 80),
    motivo: String(r.motivo || '').trim().slice(0, 300), fuente: fuente,
  };
}

/** Llamada genérica a la IA configurada que devuelve JSON con el esquema dado. */
function iaJson_(sistema, esquema, texto) {
  var key = props_().getProperty('IA_KEY'), prov = iaProveedor_(key);
  if (!prov) throw new Error('Falta la clave de IA. Cargala en Ajustes.');
  if (prov === 'claude') {
    var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-api-key': key, 'anthropic-version': '2026-10-21', 'anthropic-beta': 'server-side-fallback-2026-07-01' },
      payload: JSON.stringify({
        model: props_().getProperty('IA_MODELO') || 'claude-opus-5-5', max_tokens: 8000, fallbacks: 'default',
        output_config: { effort: 'low', format: { type: 'json_schema', schema: esquema } },
        system: sistema, messages: [{ role: 'user', content: texto }],
      }),
    });
    var code = res.getResponseCode(), j = {};
    try { j = JSON.parse(res.getContentText()); } catch (e) {}
    if (code !== 200) throw new Error(iaError_(code, j.error && j.error.message));
    if (j.stop_reason === 'refusal') throw new Error('La IA no quiso responder esto. Probá reformulando la pregunta.');
    var t = (j.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
    try { return JSON.parse(t); } catch (e) { throw new Error('La IA devolvió algo que no pude leer. Probá de nuevo.'); }
  }
  var gem = function (s) {
    var o = { type: String(s.type).toUpperCase() };
    if (s.properties) { o.properties = {}; Object.keys(s.properties).forEach(function (k) { o.properties[k] = gem(s.properties[k]); }); }
    if (s.items) o.items = gem(s.items);
    if (s.required) o.required = s.required;
    return o;
  };
  var modelos = [props_().getProperty('IA_MODELO') || 'gemini-flash-latest', 'gemini-flash-lite-latest', 'gemini-2.5-flash'].filter(function (m, i, a) { return a.indexOf(m) === i; });
  var r2, c2, j2;
  for (var n = 0; n < modelos.length * 2; n++) {
    r2 = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(modelos[Math.floor(n / 2)]) + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({
        systemInstruction: { parts: [{ text: sistema }] }, contents: [{ role: 'user', parts: [{ text: texto }] }],
        generationConfig: { temperature: 0.2, responseMimeType: 'application/json', responseSchema: gem(esquema) },
      }),
    });
    c2 = r2.getResponseCode(); j2 = {};
    try { j2 = JSON.parse(r2.getContentText()); } catch (e) {}
    if (c2 === 200 || c2 === 401 || c2 === 403 || c2 === 400) break;
    if (c2 === 404) n++;
    Utilities.sleep(1500);
  }
  if (c2 !== 200) throw new Error(iaError_(c2, j2.error && j2.error.message));
  var cand = (j2.candidates || [])[0];
  if (!cand || !cand.content) throw new Error('La IA no devolvió respuesta. Probá reformulando la pregunta.');
  try { return JSON.parse((cand.content.parts || []).map(function (p) { return p.text || ''; }).join('')); }
  catch (e) { throw new Error('La IA devolvió algo que no pude leer. Probá de nuevo.'); }
}

/** Estado de la base del asistente (sin reconstruir). */
function estadoAsistente() {
  guard_();
  var e = null; try { e = JSON.parse(props_().getProperty('RAG_ESTADO') || 'null'); } catch (x) {}
  return { ia: !!iaProveedor_(props_().getProperty('IA_KEY')), base: e };
}
/** Reconstruye la base del asistente (lee guía, instructivos, documentos y tickets resueltos). */
function actualizarAsistente() { guard_(); return ragConstruir_(); }

/** Pregunta al asistente. "antes" son las preguntas anteriores de la charla, para seguir el hilo. */
function preguntarAsistente(pregunta, antes) {
  guard_();
  var q = String(pregunta || '').trim().slice(0, 2000);
  if (q.length < 3) throw new Error('Escribí la pregunta.');
  if (!iaProveedor_(props_().getProperty('IA_KEY'))) throw new Error('Falta la clave de IA. Cargala en Ajustes.');
  var previas = (antes || []).slice(-2).map(function (x) { return String(x || '').slice(0, 300); });
  var idx = ragIndice_();
  var hits = ragBuscar_(idx, q + ' ' + previas.join(' ').slice(0, 300), 8);
  var fuentes = hits.map(function (h, i) { return { n: i + 1, tipo: h.tipo, titulo: h.titulo, ref: h.ref, fecha: h.fecha }; });
  var NOMBRE = { guia: 'Guía de IT', instructivo: 'Instructivo', documento: 'Documento', ticket: 'Ticket resuelto' };
  var ctx = hits.length ? hits.map(function (h, i) {
    return '[' + (i + 1) + '] ' + NOMBRE[h.tipo] + (h.fecha ? ' (' + h.fecha + ')' : '') + ': ' + h.titulo + '\n' + taparCredenciales_(h.texto).slice(0, 1400);
  }).join('\n\n') : '(No hay fragmentos relacionados en la base.)';
  var texto = (previas.length ? 'Preguntas anteriores de esta charla: ' + previas.map(enmascarar_).join(' / ') + '\n\n' : '') +
    'Pregunta: ' + enmascarar_(q) + '\n\nFragmentos de la base de conocimiento:\n\n' + ctx;
  var r = iaJson_(RAG_SISTEMA, RAG_ESQUEMA, texto.slice(0, 30000));
  var usadas = (r.fuentes || []).map(Number).filter(function (n) { return n >= 1 && n <= fuentes.length; });
  return { respuesta: enmascarar_(String(r.respuesta || '').trim()), encontrado: !!r.encontrado && hits.length > 0, usadas: usadas, fuentes: fuentes, base: idx.fecha, N: idx.N };
}
