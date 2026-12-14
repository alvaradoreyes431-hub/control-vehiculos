/**
 * Control de Entregas de Vehículos - Conexión con Google Sheets
 * Pegar este código en: Hoja de cálculo > Extensiones > Apps Script
 * Guarda cada registro en la hoja "Registros" y las fotos/firmas en Google Drive.
 */
const CLAVE = 'cv-V0BYBX1ZZIipGJKrn_pjTMuF';   // debe ser igual a la de la aplicación
const HOJA = 'Registros';
const CARPETA_RAIZ = 'Control Vehículos - Evidencias';

const ITEMS = ['Tarjeta de Circulación','Póliza de Seguro','Manual del Usuario','Extintor Vigente','Triángulos de Emergencia','Botiquín',
  'Llanta de Repuesto','Gato y Palanca','Llave de Chuchos/Ruedas','Herramientas básicas','Cámaras','Radio / Pantalla','Juego de Alfombras',
  'Luces Delanteras (Altas/Bajas)','Luces Traseras y Freno','Direccionales e Intermitentes','Calibración de los neumáticos','Nivel de Aceite Motor',
  'Nivel Refrigerante/Agua','Freno de Mano / Pedales','Plumillas Limpiaparabrisas',
  'Limpieza Exterior (Carrocería)','Limpieza Interior (Cabina y Asientos)','Área de Carga / Paila','Vidrios y Espejos'];
const LIMPIEZA = ITEMS.slice(21);
const CAB = ['ID','Fecha','Tipo de Evento','Responsable','Conductor','Departamento','Licencia','Vehículo','Placa','Kilometraje','Combustible']
  .concat(ITEMS, ['Total Fallas','Daños Marcados','Observaciones','Fotos y Firmas','Recibido en la nube','Datos (no editar)']);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.clave !== CLAVE) return salida({ ok: false, error: 'Clave incorrecta' });
    if (p.accion === 'guardar') return salida(guardar(p.registro));
    return salida({ ok: false, error: 'Acción no válida' });
  } catch (err) {
    return salida({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.clave !== CLAVE) return salida({ ok: false, error: 'Clave incorrecta' });
  if (p.accion === 'listar') return salida({ ok: true, registros: listar() });
  return salida({ ok: true, mensaje: 'Servicio activo' });
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hoja() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) sh = ss.insertSheet(HOJA);
  if (sh.getLastRow() === 0) {
    sh.appendRow(CAB);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, CAB.length).setFontWeight('bold').setBackground('#0b4f8a').setFontColor('#ffffff');
  }
  return sh;
}

function carpetaRaiz() {
  const it = DriveApp.getFoldersByName(CARPETA_RAIZ);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_RAIZ);
}

function guardarImagen(dataUrl, nombre, carpeta) {
  const m = String(dataUrl || '').match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
  if (!m) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], nombre);
  const f = carpeta.createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getId();
}

// Evita que un texto escrito en la app se interprete como fórmula
function texto(v) {
  const s = v == null ? '' : String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function fmtFecha(s) {
  if (!s) return '';
  const partes = String(s).split('T'), f = partes[0].split('-');
  return f[2] + '/' + f[1] + '/' + f[0] + ' ' + (partes[1] || '');
}

function guardar(r) {
  if (!r || !r.id) return { ok: false, error: 'Registro vacío' };
  const sh = hoja();
  const ult = sh.getLastRow();
  if (ult > 1) {
    const ids = sh.getRange(2, 1, ult - 1, 1).getValues().map(function (x) { return String(x[0]); });
    if (ids.indexOf(String(r.id)) >= 0) return { ok: true, id: r.id, duplicado: true };
  }

  const carpeta = carpetaRaiz().createFolder(r.id + ' - ' + (r.placa || '') + ' - ' + (r.conductor || ''));
  carpeta.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fotos = (r.fotos || []).map(function (f, i) {
    return { drive: f.drive || guardarImagen(f.data, 'foto_' + (i + 1) + '.jpg', carpeta), nota: f.nota || '' };
  });
  const firmaE = r.firmaE ? (String(r.firmaE).indexOf('drive:') === 0 ? r.firmaE : 'drive:' + guardarImagen(r.firmaE, 'firma_entrega.jpg', carpeta)) : '';
  const firmaR = r.firmaR ? (String(r.firmaR).indexOf('drive:') === 0 ? r.firmaR : 'drive:' + guardarImagen(r.firmaR, 'firma_receptor.jpg', carpeta)) : '';

  const cl = r.checklist || {};
  const estado = function (it) {
    const v = cl[it];
    if (LIMPIEZA.indexOf(it) >= 0) return v === 'si' ? 'Limpio' : v === 'no' ? 'Sucio' : '';
    return v === 'si' ? 'Si/Bueno' : v === 'no' ? 'No/Malo' : '';
  };
  const fallas = ITEMS.filter(function (it) { return cl[it] === 'no'; }).length;
  const danos = (r.marcas || []).map(function (m, i) { return (i + 1) + '. ' + m.zona + (m.nota ? ' - ' + m.nota : ''); }).join('; ');

  const datos = JSON.parse(JSON.stringify(r));
  datos.fotos = fotos; datos.firmaE = firmaE; datos.firmaR = firmaR;

  const n = fotos.length;
  const fila = [texto(r.id), fmtFecha(r.fecha), texto(r.tipo), texto(r.responsable), texto(r.conductor), texto(r.departamento),
    texto(r.licencia), texto(r.vehiculo), texto(r.placa), Number(r.km) || 0, texto(r.combustible)]
    .concat(ITEMS.map(estado), [fallas, texto(danos), texto(r.obs),
      '=HYPERLINK("' + carpeta.getUrl() + '","' + n + ' foto(s) + firmas")',
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'),
      JSON.stringify(datos)]);
  sh.appendRow(fila);
  return { ok: true, id: r.id, fotos: fotos, firmaE: firmaE, firmaR: firmaR };
}

function listar() {
  const sh = hoja();
  const ult = sh.getLastRow();
  if (ult < 2) return [];
  const col = CAB.length;
  return sh.getRange(2, col, ult - 1, 1).getValues()
    .map(function (x) { try { return JSON.parse(x[0]); } catch (e) { return null; } })
    .filter(function (x) { return x && x.id; });
}

// Ejecuta esta función una vez desde el editor para dar los permisos.
function probar() {
  hoja();
  carpetaRaiz();
  Logger.log('Todo listo. Ahora implementa como Aplicación web.');
}
