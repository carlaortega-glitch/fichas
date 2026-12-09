// Base de datos de fichas clínicas en Google Drive
// Guarda todo en la carpeta "Fichas clínicas", dentro de la planilla "Base de datos fichas".

const CLAVE = 'CAMBIE-ESTA-CLAVE-POR-UNA-LARGA';   // <-- escriba aquí su clave
const CARPETA = 'Fichas clínicas';
const LIBRO = 'Base de datos fichas';
const FRAGMENTO = 40000;  // las celdas de Google Sheets admiten 50.000 caracteres

// Ejecute esta función UNA vez desde el editor para autorizar permisos y crear la carpeta y la planilla.
function autorizar() {
  libro_();
}

function carpeta_() {
  const it = DriveApp.getFoldersByName(CARPETA);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA);
}

function libro_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('LIBRO_ID');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) {}
  }
  const ss = SpreadsheetApp.create(LIBRO);
  DriveApp.getFileById(ss.getId()).moveTo(carpeta_());
  const datos = ss.getSheets()[0];
  datos.setName('datos');
  datos.appendRow(['id', 'tipo', 'actualizado', 'contenido (json)']);
  ss.insertSheet('Usuarias').appendRow(['id', 'nombre', 'rut', 'fecha_nacimiento', 'telefono', 'prevision', 'anticonceptivo', 'notas']);
  props.setProperty('LIBRO_ID', ss.getId());
  return ss;
}

function respuesta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function ids_(sh) {
  return sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(function (r) { return r[0]; });
}

// Lee todas las fichas
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== CLAVE) return respuesta_({ ok: false, error: 'clave' });
  const v = libro_().getSheetByName('datos').getDataRange().getValues();
  const datos = {};
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    try { datos[v[i][0]] = JSON.parse(v[i].slice(3).join('')); } catch (x) {}
  }
  return respuesta_({ ok: true, datos: datos });
}

// Guarda o elimina un registro, o guarda un informe en Word
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.key !== CLAVE) return respuesta_({ ok: false, error: 'clave' });
    const ss = libro_();
    const sh = ss.getSheetByName('datos');
    const idx = ids_(sh).indexOf(p.id);   // posición base 0; la fila 0 es el encabezado

    if (p.op === 'delete') {
      if (idx > 0) sh.deleteRow(idx + 1);
      quitarUsuaria_(ss, p.id);
    } else if (p.op === 'set') {
      const json = JSON.stringify(p.data);
      const partes = [];
      for (let i = 0; i < json.length; i += FRAGMENTO) partes.push(json.substr(i, FRAGMENTO));
      const fila = [p.id, (p.data && p.data.t) || '', new Date().toISOString()].concat(partes);
      const n = idx > 0 ? idx + 1 : sh.getLastRow() + 1;
      if (fila.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), fila.length - sh.getMaxColumns());
      if (idx > 0) sh.getRange(n, 4, 1, sh.getMaxColumns() - 3).clearContent();
      const rg = sh.getRange(n, 1, 1, fila.length);
      rg.setNumberFormat('@');
      rg.setValues([fila]);
      if (p.data && p.data.t === 'u') usuaria_(ss, p.id, p.data);
    } else if (p.op === 'informe') {
      // Guarda el informe en Word dentro de una subcarpeta por paciente
      const limpiar = function (t) { return String(t).replace(/[\\\/:*?"<>|]/g, ' ').trim(); };
      const raiz = carpeta_();
      const nombreCarpeta = limpiar(p.carpeta || 'Sin nombre').substring(0, 80);
      const it = raiz.getFoldersByName(nombreCarpeta);
      const sub = it.hasNext() ? it.next() : raiz.createFolder(nombreCarpeta);
      const archivo = limpiar(p.archivo || 'informe.docx');
      const antiguos = sub.getFilesByName(archivo);
      while (antiguos.hasNext()) antiguos.next().setTrashed(true);
      sub.createFile(Utilities.newBlob(Utilities.base64Decode(p.b64),
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document', archivo));
    } else {
      return respuesta_({ ok: false, error: 'operación desconocida' });
    }
    return respuesta_({ ok: true });
  } catch (err) {
    return respuesta_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Hoja "Usuarias": lista legible de pacientes
function usuaria_(ss, id, d) {
  const sh = ss.getSheetByName('Usuarias');
  const i = ids_(sh).indexOf(id);
  const fila = [id, d.nombre || '', d.rut || '', d.fnac || '', d.tel || '', d.prev || '', d.ac || '', d.notas || ''];
  const n = i > 0 ? i + 1 : sh.getLastRow() + 1;
  const rg = sh.getRange(n, 1, 1, fila.length);
  rg.setNumberFormat('@');
  rg.setValues([fila]);
}

function quitarUsuaria_(ss, id) {
  const sh = ss.getSheetByName('Usuarias');
  const i = ids_(sh).indexOf(id);
  if (i > 0) sh.deleteRow(i + 1);
}
