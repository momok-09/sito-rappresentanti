const SHEET_NAME = "Eventi";

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      return createJsonResponse({ status: "error", message: "Foglio 'Eventi' non trovato." });
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return createJsonResponse({ status: "success", events: [] });
    }

    const events = [];
    const tz = Session.getScriptTimeZone() || "Europe/Rome";

    for (let i = 1; i < data.length; i++) {
      const riga = data[i];
      const [rawId, rawDate, rawOrario, rawTitolo, rawCat, rawLuogo, rawDesc, rawLink, rawRic] = riga;

      const id = rawId ? String(rawId).trim() : String(i);
      const orario = rawOrario ? String(rawOrario).trim() : "";
      const titolo = rawTitolo ? String(rawTitolo).trim() : "";
      const categoria = rawCat ? String(rawCat).trim() : "Iniziativa";
      const luogo = rawLuogo ? String(rawLuogo).trim() : "";
      const descrizione = rawDesc ? String(rawDesc).trim() : "";
      const link = rawLink ? String(rawLink).trim() : "";
      const ricorrenza = rawRic ? String(rawRic).trim() : "";

      if (!titolo || !rawDate) continue;

      let formattedDate = "";

      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        formattedDate = Utilities.formatDate(rawDate, tz, "yyyy-MM-dd");
      } else {
        const dateText = String(rawDate).trim();
        let match = dateText.match(/^\d{4}-\d{2}-\d{2}$/);

        if (match) {
          formattedDate = dateText;
        } else {
          match = dateText.match(/^({1,2})[/.]({1,2})[/.]({4})$/);
          if (match) {
            const day = match[1].padStart(2, "0");
            const month = match[2].padStart(2, "0");
            const year = match[3];
            formattedDate = `${year}-${month}-${day}`;
          }
        }
      }

      if (!formattedDate) continue;

      events.push({
        id: id,
        data: formattedDate,
        orario: orario,
        titolo: titolo,
        categoria: categoria,
        luogo: luogo,
        descrizione: descrizione,
        link: link,
        ricorrenza: ricorrenza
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
