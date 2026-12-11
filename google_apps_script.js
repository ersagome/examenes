/**
 * Script para recibir automáticamente los resultados de MÚLTIPLES exámenes
 * en un solo archivo de Google Sheets.
 *
 * Crea automáticamente una pestaña (hoja) por cada "idExamen" para que
 * puedas usar la MISMA URL (webhookUrl) en todos tus exámenes sin mezclar resultados.
 *
 * Formato de cada fila:
 * Nombre | Pregunta 1 | Pregunta 2 | ... | Calificación | Aciertos | Salidas | Estado | Detalle Salidas | Fecha/Hora
 *
 * INSTRUCCIONES:
 * 1. Crea una hoja de cálculo nueva en Google Sheets.
 * 2. Ve a Extensiones -> Apps Script.
 * 3. Borra el código existente y pega todo este archivo.
 * 4. Guarda y haz clic en "Implementar" -> "Nueva implementación".
 * 5. Tipo: "Aplicación web".
 *    - Ejecutar como: "Yo"
 *    - Quién tiene acceso: "Cualquier persona"
 * 6. Copia la URL generada y pégala en el campo "webhookUrl" de tus archivos .json de examen.
 */

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data = JSON.parse(e.postData.contents);

    // Usa el idExamen como nombre de la pestaña (limpiando caracteres no permitidos)
    var sheetName = (data.idExamen || "Resultados").toString().replace(/[\[\]\*\?\/\\:]/g, "_").substring(0, 90);
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }

    // Si la pestaña está vacía, inserta los encabezados con formato
    if (sheet.getLastRow() === 0 && data.encabezados && data.encabezados.length > 0) {
      sheet.appendRow(data.encabezados);
      var headerRange = sheet.getRange(1, 1, 1, data.encabezados.length);
      headerRange.setFontWeight("bold");
      headerRange.setBackground("#1e293b");
      headerRange.setFontColor("#ffffff");
      sheet.setFrozenRows(1);
    }

    // Agrega la fila del alumno
    if (data.fila && data.fila.length > 0) {
      sheet.appendRow(data.fila);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok", sheet: sheetName }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
