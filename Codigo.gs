/**
 * CHEQUEO DIARIO DE AMBULANCIAS - Backend (Google Apps Script)
 * Vinculado a la hoja "Registro_chequeos_ambulancias".
 * Adaptado del proyecto de chequeo de carretillas.
 *
 * - doGet  ?accion=config -> la app recibe vehículos, técnicos (sin PIN) y checklist
 * - doGet  ?accion=ping   -> comprobar que la implementación responde
 * - doPost (JSON)         -> registra un chequeo, guarda la firma y envía el email
 * - enviarResumenDiario() -> resumen del día (con disparador diario)
 * - pruebaChequeo()       -> prueba desde el editor, sin la app
 */

const HOJAS = {
  general: 'Config_General',
  vehiculos: 'Config_Vehiculos',
  tecnicos: 'Config_Tecnicos',
  checklist: 'Config_Checklist',
  registros: 'Registros',
  incidencias: 'Incidencias'
};

const RESPUESTAS_VALIDAS = ['OK', 'DEFECTO', 'NA'];
const OPERATIVA = 'OPERATIVA';
const NO_OPERATIVA = 'NO OPERATIVA';

/* ====================== ENTRADAS WEB ====================== */

function doGet(e) {
  try {
    const accion = (e && e.parameter && e.parameter.accion) || 'config';
    if (accion === 'config') return json_(obtenerConfiguracion_());
    if (accion === 'ping') return json_({ ok: true, hora: new Date().toISOString() });
    return json_({ ok: false, error: 'Acción no reconocida' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000); // evita que dos chequeos simultáneos se pisen
    const datos = JSON.parse(e.postData.contents);
    const res = registrarChequeo_(datos);
    return json_(Object.assign({ ok: true }, res));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ====================== CONFIGURACIÓN ====================== */

function obtenerConfiguracion_() {
  const general = leerGeneral_();
  return {
    ok: true,
    base: general['Nombre de la base'] || 'Base',
    vehiculos: leerVehiculos_().map(v => ({ id: v.id, matricula: v.matricula, tipo: v.tipo, modelo: v.modelo })),
    tecnicos: leerTecnicos_().map(t => ({ id: t.id, nombre: t.nombre })), // sin PIN
    checklist: leerChecklist_()
  };
}

function leerGeneral_() {
  const sh = hoja_(HOJAS.general);
  const v = sh.getDataRange().getDisplayValues();
  const out = {};
  v.slice(1).forEach(f => { if (f[0]) out[String(f[0]).trim()] = String(f[1]).trim(); });
  return out;
}

function leerVehiculos_() {
  return leerTabla_(HOJAS.vehiculos)
    .filter(o => esSi_(o['Activa']))
    .map(o => ({
      id: String(o['ID']).trim(),
      matricula: String(o['Matrícula'] || '').trim(),
      tipo: String(o['Tipo'] || '').trim(),
      modelo: String(o['Marca / modelo'] || '').trim()
    }));
}

function leerTecnicos_() {
  return leerTabla_(HOJAS.tecnicos)
    .filter(o => esSi_(o['Activo']))
    .map(o => ({
      id: String(o['ID']).trim(),
      nombre: String(o['Nombre y apellidos'] || '').trim(),
      pin: String(o['PIN (4 cifras)'] || '').trim(),
      permisoHasta: o['Permiso de conducir válido hasta'] instanceof Date ? o['Permiso de conducir válido hasta'] : null
    }));
}

function leerChecklist_() {
  return leerTabla_(HOJAS.checklist)
    .filter(o => esSi_(o['Activo']))
    .map(o => ({
      id: String(o['Nº']).trim(),
      zona: String(o['Zona'] || 'General'),
      texto: String(o['Punto de revisión'] || ''),
      critico: esSi_(o['Crítico']),
      aplica: String(o['Aplica a'] || 'Todas')
    }));
}

/* ====================== REGISTRO DE UN CHEQUEO ====================== */

function registrarChequeo_(d) {
  if (!d) throw new Error('No han llegado datos');
  const ss = ss_();
  const tz = ss.getSpreadsheetTimeZone();
  const general = leerGeneral_();

  // 1. Vehículo y técnico
  const vehiculo = leerVehiculos_().find(v => v.id === String(d.vehiculo || '').trim());
  if (!vehiculo) throw new Error('Vehículo no válido o inactivo');

  const tecnico = leerTecnicos_().find(t => t.id === String(d.tecnico || '').trim());
  if (!tecnico) throw new Error('Técnico no válido o inactivo');
  if (!tecnico.pin) throw new Error('El técnico no tiene PIN asignado. Avise al responsable.');
  if (normalizarPin_(d.pin) !== normalizarPin_(tecnico.pin)) throw new Error('PIN incorrecto');

  // 2. Respuestas a los puntos que aplican a este tipo de ambulancia
  const items = leerChecklist_().filter(it => aplicaA_(it, vehiculo.tipo));
  const resp = d.respuestas || {};
  items.forEach(it => {
    const r = String(resp[it.id] || '').toUpperCase();
    if (RESPUESTAS_VALIDAS.indexOf(r) === -1) throw new Error('Falta responder el punto ' + it.id);
  });
  const defectos = items.filter(it => String(resp[it.id]).toUpperCase() === 'DEFECTO');
  const criticos = defectos.filter(it => it.critico);
  const resultado = criticos.length > 0 ? NO_OPERATIVA : OPERATIVA;

  const observaciones = String(d.observaciones || '').trim();
  if (defectos.length > 0 && !observaciones) throw new Error('Describa el defecto en Observaciones');

  // 3. Firma y declaración
  const firma = String(d.firma || '');
  if (firma.indexOf('data:image/png;base64,') !== 0) throw new Error('Falta la firma');
  if (d.declaracion !== true) throw new Error('Falta marcar la declaración');

  let km = '';
  if (d.km !== undefined && d.km !== null && String(d.km).trim() !== '') {
    km = Number(String(d.km).replace(/\./g, '').replace(',', '.'));
    if (isNaN(km) || km < 0) throw new Error('Kilómetros no válidos');
  }

  // 4. Fecha y hora del servidor (no se usa la del móvil)
  const ahora = new Date();
  const id = 'CHK-' + Utilities.formatDate(ahora, tz, 'yyyyMMdd-HHmmss') + '-' + vehiculo.id;
  const p = Utilities.formatDate(ahora, tz, 'yyyy-MM-dd-HH-mm').split('-').map(Number);
  const fecha = new Date(p[0], p[1] - 1, p[2]);
  const hora = (p[3] * 60 + p[4]) / 1440; // fracción de día, formato HH:mm
  const fechaTxt = Utilities.formatDate(ahora, tz, 'dd/MM/yyyy');
  const horaTxt = Utilities.formatDate(ahora, tz, 'HH:mm');

  // 5. Guardar la firma en Drive
  const blobFirma = Utilities.newBlob(
    Utilities.base64Decode(firma.split(',')[1]), 'image/png', id + '.png');
  const archivoFirma = carpetaFirmas_(general).createFile(blobFirma);
  const urlFirma = archivoFirma.getUrl();

  // 6. Fila en Registros
  const shR = hoja_(HOJAS.registros);
  asegurarColumnasPuntos_(shR, items.map(it => it.id));
  const cab = shR.getRange(1, 1, 1, shR.getLastColumn()).getValues()[0].map(String);
  const fila = new Array(cab.length).fill('');
  const poner = (nombre, valor) => { const i = cab.indexOf(nombre); if (i > -1) fila[i] = valor; };
  poner('ID chequeo', id);
  poner('Marca temporal servidor', ahora);
  poner('Fecha', fecha);
  poner('Hora', hora);
  poner('Vehículo', vehiculo.id);
  poner('Técnico', tecnico.nombre);
  poner('Kilómetros', km);
  items.forEach(it => poner(it.id, String(resp[it.id]).toUpperCase()));
  cab.forEach((c, i) => { if (/^P\d+$/.test(c) && fila[i] === '') fila[i] = 'NA'; }); // puntos que no aplican
  poner('Observaciones', observaciones);
  poner('Nº defectos', defectos.length);
  poner('Defectos críticos', criticos.length);
  poner('Resultado', resultado);
  poner('Firma (enlace)', urlFirma);
  poner('Declaración firmada', 'Sí');
  shR.appendRow(fila);
  const nR = shR.getLastRow();
  formatoCelda_(shR, nR, cab.indexOf('Marca temporal servidor'), 'dd/MM/yyyy HH:mm:ss');
  formatoCelda_(shR, nR, cab.indexOf('Fecha'), 'dd/MM/yyyy');
  formatoCelda_(shR, nR, cab.indexOf('Hora'), 'HH:mm');

  // 7. Fila en Incidencias si hay algún defecto
  const textoDefectos = defectos.map(it => it.id + ' ' + it.texto + (it.critico ? ' (CRÍTICO)' : '')).join('\n');
  if (defectos.length > 0) {
    const shI = hoja_(HOJAS.incidencias);
    shI.appendRow([id, fecha, hora, vehiculo.id, tecnico.nombre, resultado,
      textoDefectos, observaciones, '', '', 'Abierta', '']);
    const nI = shI.getLastRow();
    formatoCelda_(shI, nI, 1, 'dd/MM/yyyy');
    formatoCelda_(shI, nI, 2, 'HH:mm');
  }

  // 8. Aviso de permiso de conducir caducado (no bloquea, se avisa en el correo)
  let avisoPermiso = '';
  if (tecnico.permisoHasta && tecnico.permisoHasta < fecha) {
    avisoPermiso = 'El permiso de conducir de ' + tecnico.nombre + ' caducó el ' +
      Utilities.formatDate(tecnico.permisoHasta, tz, 'dd/MM/yyyy') + '.';
  }

  // 9. Email según el modo de envío
  const modo = (general['Modo de envío'] || 'Cada chequeo').toLowerCase();
  const enviar = modo === 'cada chequeo' || resultado === NO_OPERATIVA || avisoPermiso !== '';
  if (enviar && general['Email destino informes']) {
    enviarInforme_({
      general, id, vehiculo, tecnico, fechaTxt, horaTxt, km, items, resp,
      defectos, criticos, resultado, observaciones, blobFirma, urlFirma, avisoPermiso
    });
  }

  return { id: id, resultado: resultado, defectos: defectos.length, criticos: criticos.length };
}

/* ====================== EMAIL DEL CHEQUEO ====================== */

function enviarInforme_(x) {
  const base = x.general['Nombre de la base'] || 'Base';
  const ok = x.resultado === OPERATIVA;
  const color = ok ? '#274E13' : '#990000';
  const fondo = ok ? '#D9EAD3' : '#F4CCCC';
  const asunto = '[' + base + '] ' + (ok ? '✅ ' : '⛔ ') + x.vehiculo.id + ' ' + x.resultado +
    ' - ' + x.tecnico.nombre + ' - ' + x.fechaTxt + ' ' + x.horaTxt;

  let zonaActual = '';
  const filasPuntos = x.items.map(it => {
    const r = String(x.resp[it.id]).toUpperCase();
    const icono = r === 'OK' ? '✅ OK' : (r === 'DEFECTO' ? '❌ DEFECTO' : '— N/A');
    const estilo = r === 'DEFECTO' ? ' style="background:#F4CCCC;font-weight:bold"' : '';
    let cabeceraZona = '';
    if (it.zona !== zonaActual) {
      zonaActual = it.zona;
      cabeceraZona = '<tr style="background:#DCE8FA"><td colspan="3"><b>' + esc_(it.zona) + '</b></td></tr>';
    }
    return cabeceraZona + '<tr' + estilo + '><td>' + it.id + '</td><td>' + esc_(it.texto) +
      (it.critico ? ' <b>(crítico)</b>' : '') + '</td><td>' + icono + '</td></tr>';
  }).join('');

  const html =
    '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222">' +
    '<div style="background:' + fondo + ';color:' + color + ';padding:12px;font-size:20px;font-weight:bold">' +
    x.vehiculo.id + ': ' + x.resultado + '</div>' +
    (!ok ? '<p style="color:#990000"><b>La ambulancia no debe salir de servicio hasta que el responsable revise la incidencia.</b></p>' : '') +
    (x.avisoPermiso ? '<p style="color:#7F6000;background:#FFF2CC;padding:8px"><b>Aviso:</b> ' + esc_(x.avisoPermiso) + '</p>' : '') +
    '<table cellpadding="6" style="border-collapse:collapse">' +
    '<tr><td><b>ID chequeo</b></td><td>' + x.id + '</td></tr>' +
    '<tr><td><b>Fecha y hora</b></td><td>' + x.fechaTxt + ' ' + x.horaTxt + '</td></tr>' +
    '<tr><td><b>Vehículo</b></td><td>' + x.vehiculo.id + ' · ' + esc_(x.vehiculo.tipo) +
      (x.vehiculo.matricula ? ' · ' + esc_(x.vehiculo.matricula) : '') + '</td></tr>' +
    '<tr><td><b>Técnico</b></td><td>' + esc_(x.tecnico.nombre) + '</td></tr>' +
    '<tr><td><b>Kilómetros</b></td><td>' + (x.km === '' ? '-' : x.km + ' km') + '</td></tr>' +
    '<tr><td><b>Defectos</b></td><td>' + x.defectos.length + ' (críticos: ' + x.criticos.length + ')</td></tr>' +
    '</table>' +
    '<h3>Puntos revisados</h3>' +
    '<table border="1" cellpadding="5" style="border-collapse:collapse;border-color:#ccc">' +
    '<tr style="background:#1F3864;color:#fff"><th>Nº</th><th>Punto</th><th>Resultado</th></tr>' +
    filasPuntos + '</table>' +
    '<h3>Observaciones</h3><p>' + (x.observaciones ? esc_(x.observaciones).replace(/\n/g, '<br>') : 'Sin observaciones') + '</p>' +
    '<h3>Firma</h3><img src="cid:firma" style="max-width:320px;border:1px solid #ccc"><br>' +
    '<a href="' + x.urlFirma + '">Ver firma en Drive</a>' +
    '<p style="color:#888;font-size:12px">' + esc_(x.tecnico.nombre) +
    ' declara haber realizado el chequeo personalmente. Registro guardado en la hoja ' + esc_(ss_().getName()) + '.</p></div>';

  MailApp.sendEmail({
    to: x.general['Email destino informes'],
    subject: asunto,
    htmlBody: html,
    inlineImages: { firma: x.blobFirma },
    name: 'Chequeo ambulancias'
  });
}

/* ====================== RESUMEN DIARIO ====================== */

function enviarResumenDiario() {
  const ss = ss_();
  const tz = ss.getSpreadsheetTimeZone();
  const general = leerGeneral_();
  if (!general['Email destino informes']) return;
  const hoyTxt = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy');

  const regs = leerTabla_(HOJAS.registros).filter(r =>
    r['Fecha'] instanceof Date && Utilities.formatDate(r['Fecha'], tz, 'dd/MM/yyyy') === hoyTxt);
  const incAbiertas = leerTabla_(HOJAS.incidencias).filter(i => String(i['Estado']) !== 'Cerrada');

  const filas = leerVehiculos_().map(v => {
    const suyos = regs.filter(r => String(r['Vehículo']) === v.id);
    const ultimo = suyos[suyos.length - 1];
    const estado = !ultimo ? 'SIN CHEQUEO' : (suyos.some(r => r['Resultado'] === NO_OPERATIVA) ? NO_OPERATIVA : OPERATIVA);
    const fondo = estado === OPERATIVA ? '#D9EAD3' : (estado === NO_OPERATIVA ? '#F4CCCC' : '#FFF2CC');
    const abiertas = incAbiertas.filter(i => String(i['Vehículo']) === v.id).length;
    return '<tr><td>' + v.id + '</td><td>' + esc_(v.tipo) + '</td><td style="background:' + fondo + ';font-weight:bold">' + estado + '</td><td>' +
      (ultimo ? esc_(String(ultimo['Técnico'])) : '-') + '</td><td>' + suyos.length + '</td><td>' + abiertas + '</td></tr>';
  }).join('');

  const html = '<div style="font-family:Arial,sans-serif;font-size:14px">' +
    '<h2>Resumen de chequeos del ' + hoyTxt + '</h2>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse;border-color:#ccc">' +
    '<tr style="background:#1F3864;color:#fff"><th>Vehículo</th><th>Tipo</th><th>Estado</th><th>Último técnico</th><th>Chequeos</th><th>Incidencias abiertas</th></tr>' +
    filas + '</table>' +
    '<p>Detalle en la hoja <a href="' + ss.getUrl() + '">' + esc_(ss.getName()) + '</a>.</p></div>';

  MailApp.sendEmail({
    to: general['Email destino informes'],
    subject: '[' + (general['Nombre de la base'] || 'Base') + '] Resumen de chequeos ' + hoyTxt,
    htmlBody: html,
    name: 'Chequeo ambulancias'
  });
}

/** Ejecutar una vez desde el editor si el modo de envío incluye resumen diario. */
function crearDisparadorResumen() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'enviarResumenDiario')
    .forEach(t => ScriptApp.deleteTrigger(t));
  const partes = (leerGeneral_()['Hora resumen diario'] || '08:00').split(':').map(Number);
  ScriptApp.newTrigger('enviarResumenDiario').timeBased().everyDays(1)
    .atHour(partes[0] || 8).nearMinute(partes[1] || 0)
    .inTimezone(ss_().getSpreadsheetTimeZone()).create();
  Logger.log('Disparador creado para las ' + (partes[0] || 8) + ':' + ('0' + (partes[1] || 0)).slice(-2));
}

/* ====================== PRUEBA DESDE EL EDITOR ====================== */

/** Registra un chequeo de prueba (todo OK) y envía el email. Borre después la fila de Registros. */
function pruebaChequeo() {
  const v = leerVehiculos_()[0];
  const t = leerTecnicos_()[0];
  if (!v || !t) throw new Error('Rellene Config_Vehiculos y Config_Tecnicos');
  if (!t.pin) throw new Error('Ponga un PIN al primer técnico');
  const resp = {};
  leerChecklist_().forEach(it => resp[it.id] = 'OK');
  const res = registrarChequeo_({
    vehiculo: v.id, tecnico: t.id, pin: t.pin, km: '123456', respuestas: resp,
    observaciones: 'Chequeo de prueba', declaracion: true,
    firma: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII='
  });
  Logger.log(JSON.stringify(res));
}

/* ====================== UTILIDADES ====================== */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function hoja_(nombre) {
  const sh = ss_().getSheetByName(nombre);
  if (!sh) throw new Error('No existe la pestaña ' + nombre);
  return sh;
}

function leerTabla_(nombre) {
  const v = hoja_(nombre).getDataRange().getValues();
  const cab = v.shift().map(c => String(c).trim());
  return v.filter(f => String(f[0]).trim() !== '').map(f => {
    const o = {};
    cab.forEach((c, i) => o[c] = f[i]);
    return o;
  });
}

function esSi_(v) { return String(v).trim().toLowerCase().indexOf('s') === 0; }

function sinAcentos_(t) { return String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim(); }

/** "Aplica a": Todas, o uno o varios tipos separados por comas (SVB, SVA, Programado). */
function aplicaA_(item, tipoVehiculo) {
  const a = sinAcentos_(item.aplica);
  const t = sinAcentos_(tipoVehiculo);
  if (!a || a === 'todas' || !t) return true;
  return a.split(',').map(s => s.trim()).indexOf(t) > -1;
}

function normalizarPin_(p) { return String(p || '').trim().replace(/^0+(?=\d)/, ''); }

/** Si se añaden puntos nuevos a la checklist, crea su columna en Registros antes de "Observaciones". */
function asegurarColumnasPuntos_(sh, ids) {
  let cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  ids.forEach(id => {
    if (cab.indexOf(id) > -1) return;
    const posObs = cab.indexOf('Observaciones') + 1;
    sh.insertColumnBefore(posObs);
    sh.getRange(1, posObs).setValue(id);
    cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  });
}

function formatoCelda_(sh, fila, indiceCol, formato) {
  if (indiceCol > -1) sh.getRange(fila, indiceCol + 1).setNumberFormat(formato);
}

function carpetaFirmas_(general) {
  const nombre = general['Carpeta de firmas (Drive)'] || 'Firmas';
  const padres = DriveApp.getFileById(ss_().getId()).getParents();
  const padre = padres.hasNext() ? padres.next() : DriveApp.getRootFolder();
  const it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}

function esc_(t) {
  return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
