const SPREADSHEET_ID = "1vToFIGkEgD9Sf7coW7mAqBtSC1T9Ep37lFiTujTxKzE";
const SHEET_NAME = "Asistencias";
const NOTIFICATION_EMAIL = "";
const PANEL_ACCESS_CODE = "magali2026";
const HEADERS = ["Fecha y hora", "Nombre", "Apellido"];

function doGet(event) {
  const parameters = event && event.parameter ? event.parameter : {};
  if (parameters.action !== "rows") {
    return ContentService.createTextOutput("Servicio de respuestas activo.");
  }

  const callback = String(parameters.callback || "");
  if (callback !== "rsvpCallback") {
    throw new Error("Solicitud inválida.");
  }

  const result = String(parameters.accessCode || "") === PANEL_ACCESS_CODE
    ? { rows: getRsvpRows() }
    : { error: "Clave incorrecta." };

  return ContentService
    .createTextOutput(`${callback}(${JSON.stringify(result)});`)
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function setupRsvpSheet() {
  const sheet = getRsvpSheet();
  ensureHeaders(sheet);
}

function authorizeEmailNotifications() {
  return MailApp.getRemainingDailyQuota();
}

function doPost(event) {
  if (!event || !event.parameter) {
    throw new Error("No se recibieron datos del formulario.");
  }

  const parameters = event.parameter;
  if (parameters.website) {
    throw new Error("Solicitud rechazada.");
  }

  const firstName = normalizeName(parameters.nombre, "nombre");
  const lastName = normalizeName(parameters.apellido, "apellido");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getRsvpSheet();
    ensureHeaders(sheet);
    sheet.appendRow([new Date(), escapeFormula(firstName), escapeFormula(lastName)]);
  } finally {
    lock.releaseLock();
  }

  if (NOTIFICATION_EMAIL) {
    MailApp.sendEmail({
      to: NOTIFICATION_EMAIL,
      subject: "Nueva confirmación de asistencia - Mis quince de Magali",
      body: `Se registró una nueva confirmación.\n\nNombre: ${firstName}\nApellido: ${lastName}\n\nLa respuesta ya está guardada en la hoja.`
    });
  }

  return ContentService
    .createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getRsvpRows() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error(`No existe la pestaña "${SHEET_NAME}". Ejecutá setupRsvpSheet primero.`);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const timeZone = spreadsheet.getSpreadsheetTimeZone();
  return sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues().map((row) => ({
    date: row[0] instanceof Date
      ? Utilities.formatDate(row[0], timeZone, "dd/MM/yyyy HH:mm")
      : String(row[0] || ""),
    firstName: String(row[1] || ""),
    lastName: String(row[2] || "")
  }));
}

function getRsvpSheet() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  return spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.insertSheet(SHEET_NAME);
}

function ensureHeaders(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    return;
  }

  const actualHeaders = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (HEADERS.some((header, index) => actualHeaders[index] !== header)) {
    throw new Error(`La primera fila debe contener: ${HEADERS.join(", ")}.`);
  }
}

function normalizeName(value, fieldName) {
  const name = String(value || "").trim().replace(/\s+/g, " ");
  if (!name || name.length > 80) {
    throw new Error(`El campo ${fieldName} está vacío o supera los 80 caracteres.`);
  }
  return name;
}

function escapeFormula(value) {
  return /^[=+\-@]/.test(value) ? `'${value}` : value;
}
