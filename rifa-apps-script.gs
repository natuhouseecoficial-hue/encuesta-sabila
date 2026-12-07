/**
 * Apps Script de la Rifa Vitalidad 2026.
 * Esta copia es la misma que esta desplegada en la hoja
 * "Rifa Vitalidad 2026 - Participantes" (Extensiones > Apps Script).
 *
 * Recibe nombre, telefono y edad del formulario y los guarda como una fila nueva.
 * Columnas: Boleto | Fecha | Nombre | Telefono | Edad | ID de envio (no borrar)
 */
var HEADERS = ['Boleto', 'Fecha', 'Nombre', 'Teléfono', 'Edad', 'ID de envio (no borrar)'];

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().substring(0, max);
}

function pad_(n) {
  var s = String(n);
  return s.length < 3 ? ('000' + s).slice(-3) : s;
}

// Abrir la URL del script en el navegador sirve para comprobar que esta activo.
function doGet() {
  return json_({ ok: true, mensaje: 'Rifa Vitalidad 2026 activa' });
}

// Recibe nombre, telefono y edad del formulario y los guarda como una fila nueva.
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.website) return json_({ ok: true }); // trampa para robots
    var nombre = clean_(d.nombre, 60);
    var telefono = clean_(d.telefono, 22);
    var edadNum = parseInt(d.edad, 10);
    var edad = (edadNum >= 1 && edadNum <= 120) ? edadNum : '';
    var id = clean_(d.id, 40);
    if (nombre.length < 3 || telefono.replace(/[^0-9]/g, '').length < 7) {
      return json_({ ok: false, error: 'Datos incompletos' });
    }
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
    var last = sh.getLastRow();
    // Si el mismo envio llega dos veces (reintento), no se duplica la fila.
    if (id && last > 1) {
      var ids = sh.getRange(2, 6, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === id) return json_({ ok: true, duplicado: true });
      }
    }
    var numero = last; // la fila 1 es el encabezado, asi el primer boleto es el 001
    var row = last + 1;
    var fecha = Utilities.formatDate(new Date(), 'America/Guayaquil', 'yyyy-MM-dd HH:mm:ss');
    sh.getRange(row, 1, 1, 6).setNumberFormat('@');
    sh.getRange(row, 1, 1, 6).setValues([[pad_(numero), fecha, nombre, telefono, edad, id]]);
    return json_({ ok: true, numero: numero });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
