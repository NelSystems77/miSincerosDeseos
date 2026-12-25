/**
 * Buzón para NelSystems (Google Apps Script).
 * Va pegado en una hoja de cálculo: Extensiones → Apps Script.
 * Los mensajes quedan en la hoja (privada). La web solo puede leer qué
 * regalos han llegado, nunca los nombres ni los textos.
 */
const CORREO_AVISO = '';   // Opcional: tu correo, para recibir un aviso por regalo
const REGALOS = ['amor', 'salud', 'paz', 'prosperidad'];
const MAXIMO = 2000;       // tope de regalos guardados

function hoja_() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName('Regalos');
  if (!hoja) {
    hoja = libro.insertSheet('Regalos');
    hoja.appendRow(['Fecha', 'Regalo', 'De', 'Mensaje']);
  }
  return hoja;
}

function json_(datos) {
  return ContentService.createTextOutput(JSON.stringify(datos))
    .setMimeType(ContentService.MimeType.JSON);
}

// Recorta y evita que un texto se interprete como fórmula en la hoja
function limpiar_(valor, largo) {
  const texto = String(valor || '').trim().slice(0, largo);
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

// Público: solo la lista de tipos de regalo
function doGet() {
  const hoja = hoja_();
  const filas = hoja.getLastRow() - 1;
  const regalos = filas > 0 ? hoja.getRange(2, 2, filas, 1).getValues().map(f => f[0]) : [];
  return json_({ regalos });
}

function doPost(e) {
  const candado = LockService.getScriptLock();
  try {
    candado.waitLock(10000);
    const d = JSON.parse(e.postData.contents);
    const mensaje = limpiar_(d.mensaje, 400);
    if (d.web || !mensaje || REGALOS.indexOf(d.regalo) < 0) return json_({ ok: false });
    const hoja = hoja_();
    if (hoja.getLastRow() > MAXIMO) return json_({ ok: false });
    const de = limpiar_(d.de, 40) || 'Anónimo';
    hoja.appendRow([new Date(), d.regalo, de, mensaje]);
    if (CORREO_AVISO) {
      MailApp.sendEmail(CORREO_AVISO, '🎁 Nuevo regalo en tu buzón', de + ' (' + d.regalo + '):\n\n' + mensaje);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  } finally {
    candado.releaseLock();
  }
}
