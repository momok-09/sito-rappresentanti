const SHEET_NAME = "Eventi";

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      return createJsonResponse({ status: "error", message: "Foglio 'Eventi' non trovato." });
    }

    const data = sheet.getDataRange().getValues();
    
    // Se c'è solo l'intestazione o il foglio è vuoto
    if (data.length <= 1) {
      return createJsonResponse({ status: "success", events: [] });
    }

    const events = [];
    const tz = Session.getScriptTimeZone();

    // Partiamo dalla riga 2 (indice 1) saltando le intestazioni
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const id = row[0] ? String(row[0]).trim() : "";
      const rawDate = row[1];
      const orario = row[2] ? String(row[2]).trim() : "";
      const titolo = row[3] ? String(row[3]).trim() : "";
      const categoria = row[4] ? String(row[4]).trim() : "Iniziativa";
      const luogo = row[5] ? String(row[5]).trim() : "";
      const descrizione = row[6] ? String(row[6]).trim() : "";

      // Saltiamo eventuali righe incomplete (senza titolo o senza data valida)
      if (!titolo || !rawDate) continue;

      // Formattiamo la data in standard ISO (YYYY-MM-DD) per evitare problemi di fuso orario sul browser
      let formattedDate = "";
      if (rawDate instanceof Date && !isNaN(rawDate)) {
        formattedDate = Utilities.formatDate(rawDate, tz, "yyyy-MM-dd");
      } else {
        formattedDate = String(rawDate).trim();
      }

      events.push({
        id: id,
        data: formattedDate,
        orario: orario,
        titolo: titolo,
        categoria: categoria,
        luogo: luogo,
        descrizione: descrizione
      });
    }

    return createJsonResponse({
      status: "success",
      updatedAt: new Date().toISOString(),
      events: events
    });

  } catch (err) {
    return createJsonResponse({
      status: "error",
      message: err.toString()
    });
  }
}

function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}