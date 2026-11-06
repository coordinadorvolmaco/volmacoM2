/**
 * Volmaco - Registro de Ingreso y Salida de Taller (OT)
 * Web app de Apps Script (runtime V8).
 *   /exec                  -> formulario (pestaña conductor + pestaña salida de taller)
 *   /exec?placa=ABC123     -> placa prellenada (QR en la cabina)
 *   /exec?exportar=CLAVE   -> JSON con todas las OT (&desde=YYYY-MM-DD opcional) para la app Fleet
 * Instalación: ejecutar setup() una vez (ver LEEME_TALLER.md).
 */

const SS_ID = '1XbpekS5B3fKBDuToJUw1jporPn5QJsIuMsicQMX6AzQ'; // hoja "Volmaco - Control de taller"
const HOJA = 'Registro_Taller';
const HOJA_PLACAS = 'PLACAS';
const HOJA_COND = 'CONDUCTORES';
const TZ = 'America/Bogota';
const FMT = 'yyyy-MM-dd HH:mm';

const COLS = [
  'Folio OT',
  'Fecha y Hora de Ingreso',
  'Placa / Centro de Costo',
  'Conductor / Operador',
  'Lectura actual (Km / Horómetro)',
  'Tipo de Ingreso',
  'Sistema Afectado',
  'Inmoviliza Equipo',
  'Síntoma / Novedad Reportada',
  'Estado OT',
  'Fecha y Hora de Salida',
  'Horas Totales en Taller (Downtime)',
  'Diagnóstico / Trabajo Realizado',
  'Foto Factura (Drive)'
];
const C = { FOLIO: 0, INGRESO: 1, PLACA: 2, CONDUCTOR: 3, LECTURA: 4, TIPO: 5, SISTEMA: 6, INMOVIL: 7, SINTOMA: 8, ESTADO: 9, SALIDA: 10, HORAS: 11, TRABAJO: 12, FOTO: 13 };

const TIPOS = ['Preventivo', 'Correctivo'];
const SISTEMAS = ['Motor', 'Frenos', 'Suspensión/Muelles', 'Transmisión', 'Eléctrico', 'Llantas', 'Carrocería', 'Otro'];

// ---------- instalación ----------
function setup() {
  const ss = ss_();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) sh = ss.insertSheet(HOJA);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#0b4f9c').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1);
  }
  // hojas creadas antes de la columna de fotos: añadirla
  if (!sh.getRange(1, C.FOTO + 1).getValue()) {
    sh.getRange(1, C.FOTO + 1).setValue(COLS[C.FOTO]).setFontWeight('bold').setBackground('#0b4f9c').setFontColor('#ffffff').setWrap(true);
  }
  carpetaFacturas_(); // crea la carpeta de Drive y pide el permiso de Drive
  sh.getRange(2, C.INGRESO + 1, sh.getMaxRows() - 1, 1).setNumberFormat(FMT);
  sh.getRange(2, C.SALIDA + 1, sh.getMaxRows() - 1, 1).setNumberFormat(FMT);
  sh.getRange(2, C.HORAS + 1, sh.getMaxRows() - 1, 1).setNumberFormat('0.00');
  sh.getRange(2, C.TIPO + 1, sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TIPOS, true).setAllowInvalid(true).build());
  sh.getRange(2, C.SISTEMA + 1, sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(SISTEMAS, true).setAllowInvalid(true).build());
  sh.getRange(2, C.ESTADO + 1, sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['ABIERTO', 'CERRADO'], true).setAllowInvalid(true).build());
  sh.setColumnWidths(1, COLS.length, 130);
  sh.setColumnWidth(C.SINTOMA + 1, 260);
  sh.setColumnWidth(C.TRABAJO + 1, 260);

  asegurarLista_(ss, HOJA_PLACAS, ['placa', 'tipo']);
  asegurarLista_(ss, HOJA_COND, ['conductor', 'celular']);
  ss.setSpreadsheetTimeZone(TZ);

  // La hoja de la primera versión, si quedó vacía, se elimina
  const vieja = ss.getSheetByName('TALLER_REGISTROS');
  if (vieja && vieja.getLastRow() <= 1) ss.deleteSheet(vieja);
  ['TALLERES'].forEach(n => { const s = ss.getSheetByName(n); if (s && s.getLastRow() <= 4) ss.deleteSheet(s); });

  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('CLAVE')) p.setProperty('CLAVE', Utilities.getUuid().replace(/-/g, '').substr(0, 16));
  if (!p.getProperty('HORAS_AVISO')) p.setProperty('HORAS_AVISO', '48');
  if (!p.getProperty('CORREO_AVISO')) p.setProperty('CORREO_AVISO', Session.getEffectiveUser().getEmail());
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'revisarEnTaller') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('revisarEnTaller').timeBased().everyHours(6).create();
  Logger.log('Listo. CLAVE = ' + p.getProperty('CLAVE') + '  (aviso a las ' + p.getProperty('HORAS_AVISO') + ' h)');
}

function verClave() { Logger.log(PropertiesService.getScriptProperties().getProperty('CLAVE')); }

function asegurarLista_(ss, nombre, cabeceras) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cabeceras.length).setValues([cabeceras]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
}

// ---------- web app ----------
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.exportar) {
    if (q.exportar !== clave_()) return json_({ error: 'clave' });
    return json_({ generado: ahoraTxt_(), registros: exportarRegistros_(q.desde) });
  }
  const t = HtmlService.createTemplateFromFile('index');
  t.placaInicial = limpiarPlaca_(q.placa);
  return t.evaluate()
    .setTitle('Volmaco - Taller')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Listas para los desplegables del formulario. */
function obtenerListas() {
  const ss = ss_();
  const col = nombre => {
    const sh = ss.getSheetByName(nombre);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()).filter(String);
  };
  return { placas: col(HOJA_PLACAS), conductores: col(HOJA_COND), tipos: TIPOS, sistemas: SISTEMAS };
}

// ---------- 1. ingreso (conductor, sin clave) ----------
function guardarIngreso(d) {
  d = d || {};
  const placa = limpiarPlaca_(d.placa);
  const conductor = limpiarTexto_(d.conductor, 80).toUpperCase();
  const lectura = Number(String(d.lectura).replace(/[^\d.]/g, ''));
  const tipo = TIPOS.indexOf(d.tipo) >= 0 ? d.tipo : '';
  const sistema = SISTEMAS.indexOf(d.sistema) >= 0 ? d.sistema : '';
  const inmoviliza = /^S[IÍ]$/i.test(String(d.inmoviliza || '').trim()) ? 'SÍ' : (/^NO$/i.test(String(d.inmoviliza || '').trim()) ? 'NO' : '');
  const sintoma = limpiarTexto_(d.sintoma, 500);

  const falta = [];
  if (placa.length < 5) falta.push('placa');
  if (conductor.length < 3) falta.push('conductor');
  if (!isFinite(lectura) || String(d.lectura).trim() === '') falta.push('km/horómetro');
  if (!tipo) falta.push('tipo de ingreso');
  if (!sistema) falta.push('sistema afectado');
  if (!inmoviliza) falta.push('si inmoviliza el equipo');
  if (sintoma.length < 3) falta.push('síntoma');
  if (falta.length) throw new Error('Falta: ' + falta.join(', ') + '.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_();
    const datos = leerFilas_(sh);
    const abierta = datos.filter(f => f[C.PLACA] === placa && f[C.ESTADO] === 'ABIERTO')[0];
    if (abierta) throw new Error('La placa ' + placa + ' ya tiene la OT ' + abierta[C.FOLIO] + ' abierta desde ' + fmt_(abierta[C.INGRESO]) + '.');

    const ahora = new Date();
    const folio = siguienteFolio_(datos, ahora);
    const fila = new Array(COLS.length).fill('');
    fila[C.FOLIO] = folio;
    fila[C.INGRESO] = ahora;
    fila[C.PLACA] = placa;
    fila[C.CONDUCTOR] = conductor;
    fila[C.LECTURA] = lectura;
    fila[C.TIPO] = tipo;
    fila[C.SISTEMA] = sistema;
    fila[C.INMOVIL] = inmoviliza;
    fila[C.SINTOMA] = seguro_(sintoma);
    fila[C.ESTADO] = 'ABIERTO';
    sh.appendRow(fila);
    const r = { ok: true, folio: folio, ingreso: fmt_(ahora) };
    if (d.foto) {
      try { sh.getRange(sh.getLastRow(), C.FOTO + 1).setValue(guardarFoto_(d.foto, folio, placa)); }
      catch (err) { r.fotoError = String(err.message || err); }
    }
    return r;
  } finally { lock.releaseLock(); }
}

/** foto = {tipo: 'image/jpeg', datos: base64 sin prefijo}. Devuelve el enlace de Drive (solo el dueño lo abre). */
function guardarFoto_(foto, folio, placa) {
  const tipos = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp' };
  if (!foto || !tipos[foto.tipo]) throw new Error('Formato de foto no válido.');
  const datos = String(foto.datos || '');
  if (datos.length < 100) throw new Error('La foto llegó vacía.');
  if (datos.length > 6000000) throw new Error('La foto es demasiado grande.');
  const nombre = folio + '_' + placa + '_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '.' + tipos[foto.tipo];
  const blob = Utilities.newBlob(Utilities.base64Decode(datos), foto.tipo, nombre);
  return carpetaFacturas_().createFile(blob).getUrl();
}

function carpetaFacturas_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('CARPETA_FACTURAS');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const c = DriveApp.createFolder('Facturas taller Volmaco');
  p.setProperty('CARPETA_FACTURAS', c.getId());
  return c;
}

// ---------- 2. salida (encargado de mantenimiento, sin clave) ----------
function obtenerOTsAbiertas() {
  const ahora = new Date();
  return leerFilas_(hoja_())
    .filter(f => f[C.ESTADO] === 'ABIERTO')
    .map(f => ({
      folio: f[C.FOLIO], placa: f[C.PLACA], conductor: f[C.CONDUCTOR], lectura: f[C.LECTURA],
      tipo: f[C.TIPO], sistema: f[C.SISTEMA], inmoviliza: f[C.INMOVIL], sintoma: f[C.SINTOMA],
      ingreso: fmt_(f[C.INGRESO]), horas: horas_(f[C.INGRESO], ahora)
    }));
}

/** d = {folio, trabajo, salidaReal (opcional 'YYYY-MM-DDTHH:mm', hora Colombia)} */
function registrarSalida(d) {
  d = d || {};
  const trabajo = limpiarTexto_(d.trabajo, 1000);
  if (trabajo.length < 3) throw new Error('Escriba el trabajo realizado / repuestos.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_();
    const folios = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    let fila = -1;
    for (let i = 0; i < folios.length; i++) if (String(folios[i][0]) === String(d.folio)) { fila = i + 2; break; }
    if (fila < 0) throw new Error('No se encontró la OT ' + d.folio + '.');
    const reg = sh.getRange(fila, 1, 1, COLS.length).getValues()[0];
    if (reg[C.ESTADO] !== 'ABIERTO') throw new Error('La OT ' + d.folio + ' ya está cerrada.');

    let salida = new Date();
    if (d.salidaReal) {
      const s = new Date(String(d.salidaReal).substr(0, 16) + ':00-05:00'); // hora de Colombia
      if (isNaN(s)) throw new Error('Fecha de salida no válida.');
      if (s > salida) throw new Error('La salida no puede ser futura.');
      if (s < reg[C.INGRESO]) throw new Error('La salida no puede ser anterior al ingreso.');
      salida = s;
    }
    const h = horas_(reg[C.INGRESO], salida);
    sh.getRange(fila, C.SALIDA + 1).setValue(salida);
    sh.getRange(fila, C.HORAS + 1).setValue(h);
    sh.getRange(fila, C.TRABAJO + 1).setValue(seguro_(trabajo));
    sh.getRange(fila, C.ESTADO + 1).setValue('CERRADO');
    const r = { ok: true, folio: d.folio, placa: reg[C.PLACA], salida: fmt_(salida), horas: h };
    if (d.foto) {
      try {
        const url = guardarFoto_(d.foto, d.folio, reg[C.PLACA]);
        sh.getRange(fila, C.FOTO + 1).setValue(reg[C.FOTO] ? reg[C.FOTO] + '\n' + url : url);
      } catch (err) { r.fotoError = String(err.message || err); }
    }
    return r;
  } finally { lock.releaseLock(); }
}

// ---------- aviso: vehículos que llevan demasiado en taller ----------
function revisarEnTaller() {
  const p = PropertiesService.getScriptProperties();
  const limite = Number(p.getProperty('HORAS_AVISO')) || 48;
  const ahora = new Date();
  const lineas = leerFilas_(hoja_())
    .filter(f => f[C.ESTADO] === 'ABIERTO' && horas_(f[C.INGRESO], ahora) >= limite)
    .map(f => f[C.FOLIO] + ' - ' + f[C.PLACA] + ' - ' + f[C.CONDUCTOR] + ' - ' + Math.round(horas_(f[C.INGRESO], ahora)) + ' h (' + f[C.SINTOMA] + ')');
  if (lineas.length && p.getProperty('CORREO_AVISO')) {
    MailApp.sendEmail(p.getProperty('CORREO_AVISO'),
      'Volmaco: ' + lineas.length + ' vehículo(s) en taller hace más de ' + limite + ' h',
      lineas.join('\n') + '\n\nSi ya salieron, ciérrelos en la pestaña "Salida de Taller".');
  }
}

// ---------- utilidades ----------
function ss_() { return SpreadsheetApp.openById(SS_ID); }
function hoja_() { return ss_().getSheetByName(HOJA); }
function clave_() { return PropertiesService.getScriptProperties().getProperty('CLAVE'); }
function verificarClave_(c) { if (!c || c !== clave_()) throw new Error('Clave incorrecta.'); }
function limpiarPlaca_(p) { return String(p || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function limpiarTexto_(t, max) { return String(t || '').replace(/\s+/g, ' ').trim().substr(0, max); }
/** Evita que Sheets interprete el texto del usuario como fórmula. */
function seguro_(t) { return /^[=+\-@]/.test(t) ? "'" + t : t; }
function fmt_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, FMT) : String(d || ''); }
function ahoraTxt_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }
function horas_(a, b) { return Math.round((b - a) / 36000) / 100; } // horas decimales, 2 cifras

function leerFilas_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues().filter(f => f[C.FOLIO]);
}

/** OT-YYYYMM-0001, consecutivo por mes. */
function siguienteFolio_(filas, ahora) {
  const pref = 'OT-' + Utilities.formatDate(ahora, TZ, 'yyyyMM') + '-';
  let max = 0;
  filas.forEach(f => {
    const fo = String(f[C.FOLIO]);
    if (fo.indexOf(pref) === 0) max = Math.max(max, Number(fo.substr(pref.length)) || 0);
  });
  return pref + ('000' + (max + 1)).slice(-4);
}

function exportarRegistros_(desde) {
  const iso = d => d instanceof Date ? Utilities.formatDate(d, TZ, "yyyy-MM-dd'T'HH:mm:ss") : '';
  return leerFilas_(hoja_())
    .map(f => ({
      folio: f[C.FOLIO], ingreso: iso(f[C.INGRESO]), placa: f[C.PLACA], conductor: f[C.CONDUCTOR],
      lectura: f[C.LECTURA], tipo: f[C.TIPO], sistema: f[C.SISTEMA], inmoviliza: f[C.INMOVIL],
      sintoma: f[C.SINTOMA], estado: f[C.ESTADO], salida: iso(f[C.SALIDA]),
      horas: f[C.HORAS] === '' ? null : f[C.HORAS], trabajo: f[C.TRABAJO], foto: f[C.FOTO]
    }))
    .filter(o => !desde || o.ingreso >= desde);
}
