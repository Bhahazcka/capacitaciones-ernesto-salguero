/**
 * REGISTRO CAPACITACIÓN HGW — Google Apps Script
 * Guarda cada registro en una Google Sheet y te avisa por correo.
 * Tu correo vive SOLO aquí (nunca en la página web).
 *
 * PASOS:
 * 1. Crea una Google Sheet nueva (nómbrala "Registro Capacitación HGW").
 * 2. Menú: Extensiones > Apps Script. Borra todo y pega este código.
 * 3. Guarda. Clic en Implementar > Nueva implementación > tipo "Aplicación web".
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier usuario
 * 4. Autoriza los permisos (Sheets y Gmail) y copia la URL que termina en /exec.
 * 5. Pega esa URL en index.html, en la constante ENDPOINT.
 * Si luego editas este código: Implementar > Administrar implementaciones > editar > Nueva versión.
 */
const CORREO = "luis.m.alandia@gmail.com";

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const nombre   = String(d.nombre   || "").slice(0, 80);
    const pais     = String(d.pais     || "").slice(0, 40);
    const rango    = String(d.rango    || "").slice(0, 60);
    const whatsapp = String(d.whatsapp || "").slice(0, 24);
    if (!nombre || !pais || !rango || !whatsapp) throw new Error("Datos incompletos");

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sh.getLastRow() === 0) {
      sh.appendRow(["Fecha", "Nombre", "País", "Rango", "WhatsApp"]);
      sh.getRange(1, 1, 1, 5).setFontWeight("bold");
    }
    // Evita que Sheets interprete el "+" como fórmula
    sh.appendRow([new Date(), nombre, pais, rango, "'" + whatsapp]);

    MailApp.sendEmail({
      to: CORREO,
      subject: "Nuevo registro capacitación HGW: " + nombre,
      body: "Nuevo registro:\n\nNombre: " + nombre + "\nPaís: " + pais +
            "\nRango: " + rango + "\nWhatsApp: " + whatsapp +
            "\n\nTotal registrados: " + (sh.getLastRow() - 1)
    });
    return ContentService.createTextOutput("ok");
  } catch (err) {
    return ContentService.createTextOutput("error");
  }
}
