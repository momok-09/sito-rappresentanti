const SHEET_NAME = "Eventi";
const REQUIRED_COLUMNS = 9; // A:I

/** Endpoint JSON per il calendario del Liceo Golgi. */
function doGet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss && ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return createJsonResponse({ status: "error", message: "Foglio 'Eventi' non trovato.", events: [] });
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return createJsonResponse({ status: "success", updatedAt: new Date().toISOString(), events: [] });
    }

    // Legge A:I; celle assenti dopo l'ultima colonna valorizzata sono trattate come vuote.
    const rows = sheet.getRange(1, 1, lastRow, REQUIRED_COLUMNS).getValues();
    const timeZone = Session.getScriptTimeZone() || "Europe/Rome";
    const events = [];

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i] || [];
      const id = cellText(row[0]);
      const data = normalizeSheetDate(row[1], timeZone);
      const orario = cellText(row[2]);
      const titolo = cellText(row[3]);
      const categoria = cellText(row[4]) || "Iniziativa";
      const luogo = cellText(row[5]);
      const descrizione = cellText(row[6]);
      const link = cellText(row[7]);
      const ricorrenza = cellText(row[8]);

      // Un evento senza titolo o data non è utilizzabile dall'agenda.
      if (!titolo || !data) continue;

      events.push({ id: id || `evento-${i + 1}`, data, orario, titolo, categoria, luogo, descrizione, link, ricorrenza });
    }

    return createJsonResponse({ status: "success", updatedAt: new Date().toISOString(), events });
  } catch (error) {
    return createJsonResponse({
      status: "error",
      message: error && error.message ? error.message : String(error),
      events: []
    });
  }
}

/** Converte in stringa in modo sicuro valori vuoti/nulli e valori di foglio. */
function cellText(value) {
  return value === null || value === undefined ? "" : String(value).trim();
}

/** Restituisce una data ISO valida senza interpretare una stringa ISO come UTC. */
function normalizeSheetDate(value, timeZone) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, timeZone, "yyyy-MM-dd");
  }

  const text = cellText(value);
  if (!text) return "";

  let match = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (match && isValidDateParts(Number(match[1]), Number(match[2]), Number(match[3]))) return text;

  // Supporto per date inserite come testo in formato italiano dd/MM/yyyy.
  match = text.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{4})$/);
  if (match) {
    const day = Number(match[1]);
    const month = Number(match[2]);
    const year = Number(match[3]);
    if (isValidDateParts(year, month, day)) {
      return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    }
  }
  return "";
}

function isValidDateParts(year, month, day) {
  const date = new Date(Date.UTC(year, month - 1, day));
  return date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day;
}

function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
