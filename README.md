/**
 * BACKEND — Auditorías Operativas y de Servicio · Harmony Projects
 * --------------------------------------------------------------
 * Cómo usarlo:
 * 1. Abre tu Google Sheet actual (donde ya se guardan las auditorías).
 * 2. Extensiones > Apps Script.
 * 3. Borra el contenido de Code.gs y pega TODO este archivo.
 * 4. Guarda (icono de disquete).
 * 5. Implementar > Administrar implementaciones > ✏️ (editar) tu implementación existente
 *      - Versión: Nueva versión
 *      - Ejecutar como: Yo (tu cuenta)
 *      - Quién tiene acceso: Cualquier usuario
 *    (Si prefieres una URL nueva, puedes crear una implementación nueva, pero
 *     tendrías que actualizar WEB_API_URL en el HTML con la nueva URL /exec).
 * 6. Autoriza los permisos que te pida Google (Drive + Sheets) si te los vuelve a pedir.
 * 7. Abre la URL /exec en el navegador: debe mostrar el mensaje de "activo ✅".
 *
 * IMPORTANTE SOBRE TUS HOJAS EXISTENTES:
 * Este script NO borra ni reordena ninguna columna que ya tengas en "Auditorías"
 * ni en "Hallazgos". Lo que hace es revisar los encabezados de la fila 1 y,
 * si falta alguna columna nueva (ID, ID Área, Estado, Veces, Recurrente,
 * Actualizado el), la agrega al FINAL de la hoja, dejando intacto todo lo que
 * ya tenías (formato, fórmulas =IMAGE(), columnas, filas). Así conservas
 * exactamente el mismo formato que ya ves en Google Sheets.
 */

const FOLDER_NAME = 'Fotos Auditorías Harmony';

// ------------------------------------------------------------------
// Definición de columnas (encabezado -> clave interna). El orden de
// este arreglo es el que se usará SOLO al crear una hoja nueva desde
// cero. Si la hoja ya existe, se respeta el orden de columnas que
// tenga y únicamente se agregan al final las que falten.
// ------------------------------------------------------------------
const AUD_FIELDS = [
  { key: 'id',         header: 'ID' },
  { key: 'fecha',      header: 'Fecha' },
  { key: 'evaluador',  header: 'Evaluador' },
  { key: 'area',       header: 'Área' },
  { key: 'areaId',     header: 'ID Área' },
  { key: 'ref',        header: 'Referencia' },
  { key: 'pct',        header: '% Cumplimiento' },
  { key: 'ok',         header: 'OK' },
  { key: 'warn',       header: 'Por mejorar' },
  { key: 'bad',        header: 'No cumple' },
  { key: 'evaluados',  header: 'Ítems evaluados' },
  { key: 'totalItems', header: 'Total ítems' },
  { key: 'registradoEl', header: 'Registrado el' }
];

const HAL_FIELDS = [
  { key: 'id',                  header: 'ID' },
  { key: 'fecha',               header: 'Fecha' },
  { key: 'evaluador',           header: 'Evaluador' },
  { key: 'area',                header: 'Área' },
  { key: 'areaId',              header: 'ID Área' },
  { key: 'ref',                 header: 'Referencia' },
  { key: 'nivel',               header: 'Nivel' },
  { key: 'texto',               header: 'Descripción' },
  { key: 'nota',                header: 'Nota' },
  { key: 'linkAntes',           header: 'Link Foto Antes' },
  { key: 'fotoAntesFormula',    header: 'Foto Antes' },
  { key: 'linkDespues',         header: 'Link Foto Después' },
  { key: 'fotoDespuesFormula',  header: 'Foto Después' },
  { key: 'estado',              header: 'Estado' },
  { key: 'veces',               header: 'Veces' },
  { key: 'recurrente',          header: 'Recurrente' },
  { key: 'registradoEl',        header: 'Registrado el' },
  { key: 'actualizadoEl',       header: 'Actualizado el' }
];

// ------------------------------------------------------------------
// ENTRADA HTTP
// ------------------------------------------------------------------

function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : null;

  if (action === 'listado') {
    return jsonOut(obtenerListado(e.parameter));
  }

  return ContentService
    .createTextOutput('Backend de Auditorías Harmony Projects activo ✅')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (data.action === 'actualizarEstado') {
      return jsonOut(actualizarEstadoHallazgo(ss, data));
    }

    if (data.action === 'reporteRapido') {
      return jsonOut(crearReporteRapido(ss, data));
    }

    // Acción por defecto (compatibilidad hacia atrás): crear auditoría
    return jsonOut(crearAuditoria(ss, data));

  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

// Respuesta vacía para eventuales preflight OPTIONS (no debería activarse
// si el HTML envía Content-Type: text/plain, pero se deja como respaldo).
function doOptions(e) {
  return ContentService.createTextOutput('');
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ------------------------------------------------------------------
// LECTURA / LISTADO (para hidratar el HTML y permitir seguimiento y
// búsqueda por área desde cualquier dispositivo)
// ------------------------------------------------------------------

function obtenerListado(params) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const shAud = ss.getSheetByName('Auditorías');
    const shHal = ss.getSheetByName('Hallazgos');

    let historial = shAud ? leerFilas(shAud, AUD_FIELDS).map(function (r) {
      return {
        id: r.id || '',
        area: r.area || '',
        areaId: r.areaId || '',
        fecha: formatearFecha(r.fecha),
        evaluador: r.evaluador || '',
        ref: r.ref || '',
        pct: Number(r.pct) || 0,
        ok: Number(r.ok) || 0,
        warn: Number(r.warn) || 0,
        bad: Number(r.bad) || 0,
        evaluados: Number(r.evaluados) || 0,
        totalItems: Number(r.totalItems) || 0
      };
    }) : [];

    let hallazgos = shHal ? leerFilas(shHal, HAL_FIELDS).map(function (r) {
      const veces = Number(r.veces) || 1;
      return {
        id: r.id || '',
        area: r.area || '',
        areaId: r.areaId || '',
        fecha: formatearFecha(r.fecha),
        evaluador: r.evaluador || '',
        ref: r.ref || '',
        nivel: r.nivel === 'No cumple' ? 'bad' : 'warn',
        texto: r.texto || '',
        nota: r.nota || '',
        foto: {
          antes: r.linkAntes ? toDirectImageUrl(r.linkAntes) : '',
          despues: r.linkDespues ? toDirectImageUrl(r.linkDespues) : ''
        },
        estado: (r.estado || 'abierto').toString().toLowerCase(),
        veces: veces,
        recurrente: String(r.recurrente).toLowerCase() === 'true' || veces > 1,
        tk: (r.areaId || '') + '|' + r.texto
      };
    }) : [];

    // Filtrado opcional por área (útil si se quiere consultar solo un área
    // puntual, por ejemplo desde un enlace directo o una vista filtrada)
    if (params && params.area) {
      hallazgos = hallazgos.filter(function (h) { return h.areaId === params.area; });
      historial = historial.filter(function (a) { return a.areaId === params.area; });
    }

    // Más reciente primero
    hallazgos.reverse();
    historial.reverse();

    return { ok: true, historial: historial, hallazgos: hallazgos };
  } catch (err) {
    return { ok: false, error: err.message };
  }
}

function leerFilas(sh, fields) {
  const range = sh.getDataRange();
  const values = range.getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  const map = {};
  headers.forEach(function (h, i) { map[String(h).trim()] = i; });

  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const vacia = row.every(function (c) { return c === '' || c === null; });
    if (vacia) continue;
    const obj = {};
    fields.forEach(function (f) {
      const idx = map[f.header];
      obj[f.key] = idx === undefined ? '' : row[idx];
    });
    rows.push(obj);
  }
  return rows;
}

function formatearFecha(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v);
}

// ------------------------------------------------------------------
// CREACIÓN DE AUDITORÍA + HALLAZGOS
// ------------------------------------------------------------------

function crearAuditoria(ss, data) {
  const shAud = obtenerHoja(ss, 'Auditorías', AUD_FIELDS);
  const shHal = obtenerHoja(ss, 'Hallazgos', HAL_FIELDS);

  const idAud = 'a_' + Utilities.getUuid().slice(0, 8);
  const ahora = new Date();
  const evaluados = (data.ok || 0) + (data.warn || 0) + (data.bad || 0);
  const areaId = data.areaId || '';

  escribirFila(shAud, AUD_FIELDS, {
    id: idAud, fecha: data.fecha, evaluador: data.evaluador, area: data.area,
    areaId: areaId, ref: data.ref || '', pct: data.pct, ok: data.ok, warn: data.warn,
    bad: data.bad, evaluados: evaluados, totalItems: data.totalItems, registradoEl: ahora
  });

  const hallazgosCreados = [];

  (data.hallazgos || []).forEach(function (h) {
    const tk = areaId + '|' + h.texto;
    const veces = contarRecurrencias(shHal, tk) + 1;
    const idHal = 'h_' + Utilities.getUuid().slice(0, 8);

    const urlAntes = guardarFoto(h.foto && h.foto.antes, 'antes_' + idHal + '.jpg');
    const urlDespues = guardarFoto(h.foto && h.foto.despues, 'despues_' + idHal + '.jpg');
    const formulaAntes = urlAntes ? '=IMAGE("' + toDirectImageUrl(urlAntes) + '")' : '';
    const formulaDespues = urlDespues ? '=IMAGE("' + toDirectImageUrl(urlDespues) + '")' : '';

    escribirFila(shHal, HAL_FIELDS, {
      id: idHal, fecha: data.fecha, evaluador: data.evaluador, area: data.area, areaId: areaId,
      ref: data.ref || '', nivel: h.nivel === 'bad' ? 'No cumple' : 'Por mejorar',
      texto: h.texto, nota: h.nota || '',
      linkAntes: urlAntes, fotoAntesFormula: formulaAntes,
      linkDespues: urlDespues, fotoDespuesFormula: formulaDespues,
      estado: 'abierto', veces: veces, recurrente: veces > 1,
      registradoEl: ahora, actualizadoEl: ahora
    });

    hallazgosCreados.push({
      id: idHal, area: data.area, areaId: areaId, fecha: data.fecha, evaluador: data.evaluador,
      ref: data.ref || '', nivel: h.nivel, texto: h.texto, nota: h.nota || '',
      foto: {
        antes: urlAntes ? toDirectImageUrl(urlAntes) : '',
        despues: urlDespues ? toDirectImageUrl(urlDespues) : ''
      },
      estado: 'abierto', veces: veces, recurrente: veces > 1, tk: tk
    });
  });

  return {
    ok: true,
    auditoria: {
      id: idAud, area: data.area, areaId: areaId, fecha: data.fecha, evaluador: data.evaluador,
      ref: data.ref || '', pct: data.pct, ok: data.ok, warn: data.warn, bad: data.bad,
      evaluados: evaluados, totalItems: data.totalItems
    },
    hallazgos: hallazgosCreados
  };
}

/** Cuenta cuántos hallazgos NO cerrados existen ya para la misma área + descripción */
function contarRecurrencias(shHal, tk) {
  const filas = leerFilas(shHal, HAL_FIELDS);
  let count = 0;
  filas.forEach(function (r) {
    const rtk = (r.areaId || '') + '|' + r.texto;
    const estado = (r.estado || 'abierto').toString().toLowerCase();
    if (rtk === tk && estado !== 'cerrado') count++;
  });
  return count;
}

// ------------------------------------------------------------------
// REPORTE RÁPIDO: crea un hallazgo directo (área + foto + descripción),
// sin necesidad de pasar por una auditoría/checklist completa.
// ------------------------------------------------------------------

function crearReporteRapido(ss, data) {
  const shHal = obtenerHoja(ss, 'Hallazgos', HAL_FIELDS);

  const areaId = data.areaId || '';
  const idHal = 'h_' + Utilities.getUuid().slice(0, 8);
  const tk = areaId + '|' + data.texto;
  const veces = contarRecurrencias(shHal, tk) + 1;
  const ahora = new Date();

  const urlAntes = guardarFoto(data.foto && data.foto.antes, 'antes_' + idHal + '.jpg');
  const formulaAntes = urlAntes ? '=IMAGE("' + toDirectImageUrl(urlAntes) + '")' : '';

  escribirFila(shHal, HAL_FIELDS, {
    id: idHal, fecha: data.fecha, evaluador: data.evaluador, area: data.area, areaId: areaId,
    ref: data.ref || 'Reporte rápido', nivel: data.nivel === 'bad' ? 'No cumple' : 'Por mejorar',
    texto: data.texto, nota: data.nota || '',
    linkAntes: urlAntes, fotoAntesFormula: formulaAntes,
    linkDespues: '', fotoDespuesFormula: '',
    estado: 'abierto', veces: veces, recurrente: veces > 1,
    registradoEl: ahora, actualizadoEl: ahora
  });

  return {
    ok: true,
    hallazgo: {
      id: idHal, area: data.area, areaId: areaId, fecha: data.fecha, evaluador: data.evaluador,
      ref: data.ref || 'Reporte rápido', nivel: data.nivel, texto: data.texto, nota: data.nota || '',
      foto: { antes: urlAntes ? toDirectImageUrl(urlAntes) : '', despues: '' },
      estado: 'abierto', veces: veces, recurrente: veces > 1, tk: tk
    }
  };
}

// ------------------------------------------------------------------
// SEGUIMIENTO: actualizar estado de un hallazgo (abierto/proceso/cerrado)
// ------------------------------------------------------------------

function actualizarEstadoHallazgo(ss, data) {
  const shHal = ss.getSheetByName('Hallazgos');
  if (!shHal) return { ok: false, error: 'No existe la hoja de Hallazgos.' };

  const map = getHeaderMap(shHal);
  const colId = map['ID'];
  const colEstado = map['Estado'];
  const colAct = map['Actualizado el'];

  if (!colId || !colEstado) {
    return { ok: false, error: 'La hoja de Hallazgos no tiene las columnas "ID" y/o "Estado". Guarda una nueva auditoría primero para que el script las agregue automáticamente.' };
  }

  const lastRow = shHal.getLastRow();
  if (lastRow < 2) return { ok: false, error: 'La hoja de Hallazgos está vacía.' };

  const ids = shHal.getRange(2, colId, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(data.id)) {
      const fila = i + 2;
      shHal.getRange(fila, colEstado).setValue(data.estado);
      if (colAct) shHal.getRange(fila, colAct).setValue(new Date());
      return { ok: true, id: data.id, estado: data.estado };
    }
  }
  return { ok: false, error: 'No se encontró el hallazgo con ID ' + data.id };
}

// ------------------------------------------------------------------
// UTILIDADES DE HOJA (preservan cualquier formato/columnas existentes)
// ------------------------------------------------------------------

function getHeaderMap(sh) {
  const lastCol = sh.getLastColumn();
  if (lastCol === 0) return {};
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  headers.forEach(function (h, i) { if (h) map[String(h).trim()] = i + 1; });
  return map;
}

/**
 * Obtiene la hoja indicada. Si no existe, la crea con los encabezados dados.
 * Si ya existe, NO toca columnas existentes: solo agrega al final las que falten.
 * Esto es lo que garantiza que no se pierda el formato que ya tienes en Sheets.
 */
function obtenerHoja(ss, nombre, fields) {
  let sh = ss.getSheetByName(nombre);
  const headerNames = fields.map(function (f) { return f.header; });

  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.appendRow(headerNames);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headerNames.length).setFontWeight('bold');
    return sh;
  }

  const map = getHeaderMap(sh);
  const faltantes = headerNames.filter(function (h) { return !map[h]; });
  if (faltantes.length) {
    const lastCol = sh.getLastColumn();
    sh.getRange(1, lastCol + 1, 1, faltantes.length).setValues([faltantes]);
    sh.getRange(1, lastCol + 1, 1, faltantes.length).setFontWeight('bold');
  }
  return sh;
}

/** Escribe una fila nueva respetando el orden real de columnas de la hoja (por nombre de encabezado) */
function escribirFila(sh, fields, dataObj) {
  const map = getHeaderMap(sh);
  const lastCol = sh.getLastColumn();
  const fila = new Array(lastCol).fill('');

  fields.forEach(function (f) {
    const col = map[f.header];
    if (col && dataObj[f.key] !== undefined && f.key !== 'fotoAntesFormula' && f.key !== 'fotoDespuesFormula') {
      fila[col - 1] = dataObj[f.key];
    }
  });

  sh.appendRow(fila);
  const lastRow = sh.getLastRow();

  // Las fórmulas =IMAGE() se fijan aparte para que Sheets las interprete como fórmula y no como texto
  ['fotoAntesFormula', 'fotoDespuesFormula'].forEach(function (key) {
    if (dataObj[key]) {
      const f = fields.filter(function (x) { return x.key === key; })[0];
      const col = f && map[f.header];
      if (col) sh.getRange(lastRow, col).setFormula(dataObj[key]);
    }
  });
}

// ------------------------------------------------------------------
// FOTOS EN DRIVE
// ------------------------------------------------------------------

/** Decodifica una imagen base64 (data URL) y la guarda en Drive. Devuelve el link. */
function guardarFoto(dataUrl, nombreArchivo) {
  if (!dataUrl) return '';
  try {
    const match = dataUrl.match(/^data:(image\/\w+);base64,(.*)$/);
    if (!match) return '';
    const mime = match[1];
    const base64 = match[2];
    const bytes = Utilities.base64Decode(base64);
    const blob = Utilities.newBlob(bytes, mime, nombreArchivo);

    const folder = obtenerCarpeta();
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return '';
  }
}

/** Busca (o crea) la carpeta de Drive donde se guardan todas las fotos */
function obtenerCarpeta() {
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(FOLDER_NAME);
}

/** Convierte un link normal de Drive en un link de imagen directa, usable en =IMAGE() y en <img> */
function toDirectImageUrl(driveUrl) {
  const m = driveUrl.match(/[-\w]{25,}/);
  return m ? 'https://drive.google.com/uc?export=view&id=' + m[0] : driveUrl;
}
