/**
 * Apps Script de la Rifa Vitalidad 2026.
 * Recibe los datos del formulario y los guarda como una fila nueva.
 * Columnas: Boleto | Fecha | Nombre | Telefono | Edad | Direccion | ID de envio (no borrar)
 * No acepta un telefono que ya este registrado.
 */
var HEADERS = ['Boleto', 'Fecha', 'Nombre', 'Teléfono', 'Edad', 'Dirección', 'ID de envio (no borrar)'];
var COLS = HEADERS.length;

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

function doGet() {
  return json_({ ok: true, mensaje: 'Rifa Vitalidad 2026 activa' });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.website) return json_({ ok: true });
    var nombre = clean_(d.nombre, 60);
    var telefono = clean_(d.telefono, 22);
    var direccion = clean_(d.direccion, 120);
    var edadNum = parseInt(d.edad, 10);
    var edad = (edadNum >= 1 && edadNum <= 120) ? edadNum : '';
    var id = clean_(d.id, 40);
    var soloDigitos = telefono.replace(/[^0-9]/g, '');
    if (nombre.length < 3 || soloDigitos.length < 7 || direccion.length < 5) {
      return json_({ ok: false, error: 'Datos incompletos' });
    }
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
    var last = sh.getLastRow();
    if (last > 1) {
      var datos = sh.getRange(2, 1, last - 1, COLS).getValues();
      for (var i = 0; i < datos.length; i++) {
        if (id && String(datos[i][6]) === id) return json_({ ok: true, duplicado: true });
        if (String(datos[i][3]).replace(/[^0-9]/g, '') === soloDigitos) {
          return json_({ ok: false, error: 'telefono_repetido' });
        }
      }
    }
    var numero = last;
    var row = last + 1;
    var fecha = Utilities.formatDate(new Date(), 'America/Guayaquil', 'yyyy-MM-dd HH:mm:ss');
    sh.getRange(row, 1, 1, COLS).setNumberFormat('@');
    sh.getRange(row, 1, 1, COLS).setValues([[pad_(numero), fecha, nombre, telefono, edad, direccion, id]]);
    return json_({ ok: true, numero: numero });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
