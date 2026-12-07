/**
 * Apps Script para numerar los boletos de la Rifa Vitalidad 2026.
 *
 * Como usarlo:
 * 1. Abre la hoja de calculo de Google donde quieres guardar los participantes.
 * 2. Extensiones > Apps Script, pega este codigo y guarda.
 * 3. Implementar > Nueva implementacion > Tipo: Aplicacion web.
 *    Ejecutar como: Yo. Quien tiene acceso: Cualquier persona.
 * 4. Copia la URL que termina en /exec y pegala en RIFA_SCRIPT_URL de rifa.html.
 *
 * Cada participante recibe el siguiente numero (1, 2, 3...). El bloqueo evita
 * que dos personas reciban el mismo numero si envian al mismo tiempo.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName('Rifa') || ss.insertSheet('Rifa');
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Boleto', 'Fecha', 'Nombre', 'Telefono', 'Edad']);
    }
    var numero = sh.getLastRow(); // la fila 1 es el encabezado, asi el primero es 1
    sh.appendRow([("000" + numero).slice(-3), new Date(), d.nombre, "'" + d.telefono, d.edad || '']);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, numero: numero }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
