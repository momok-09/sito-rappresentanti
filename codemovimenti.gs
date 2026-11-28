/**
 * Backend "Trasparenza Economica" - Google Apps Script
 *
 * Foglio atteso: "Movimenti" (riga 1 = intestazioni)
 * Colonne (indice 0-based):
 *  A(0) ID | B(1) Data | C(2) Titolo | D(3) Tipo (Entrata/Uscita) | E(4) Descrizione
 *  F(5) Importo totale | G(6) Costo unitario studente | H(7) Costo vivo unitario
 *  I(8) Margine unitario | J(9) Quantità
 *  K,L,M (10-12) Rappresentante 1: nome, importo, destinazione
 *  N,O,P (13-15) Rappresentante 2: nome, importo, destinazione
 *  Q,R,S (16-18) Rappresentante 3: nome, importo, destinazione
 *  T(19) Link giustificativo
 */

// Lascia vuoto se lo script è collegato al foglio (Estensioni > Apps Script).
// Se lo script è "standalone", inserisci qui l'ID del foglio Google.
var SPREADSHEET_ID = "";

var SHEET_NAME = "Movimenti";
var DEFAULT_DESTINAZIONE = "Tesoreria Istituto";
var TOTAL_COLS = 20;
var LINK_COL = 20; // colonna T (1-based)
var QUOTE_COLS = [10, 13, 16]; // indici di partenza (nome, importo, destinazione)

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "";

  if (action === "getData") {
    return jsonOutput_(getMovimentiData());
  }

  return jsonOutput_({ status: "active", message: "Backend Trasparenza Economica attivo." });
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getMovimentiData() {
  try {
    var ss = SPREADSHEET_ID
      ? SpreadsheetApp.openById(SPREADSHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();

    if (!ss) {
      return { success: false, error: "Nessun foglio collegato: imposta SPREADSHEET_ID nello script." };
    }

    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return { success: false, error: "Foglio '" + SHEET_NAME + "' non trovato nel documento." };
    }

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: true, data: [] };
    }

    var numRows = lastRow - 1;
    var rows = sheet.getRange(2, 1, numRows, TOTAL_COLS).getValues();
    var linkRange = sheet.getRange(2, LINK_COL, numRows, 1);
    var linkRich = linkRange.getRichTextValues();
    var linkFormulas = linkRange.getFormulas();
    var tz = Session.getScriptTimeZone();

    var movimenti = [];

    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];

      // Salta righe senza ID
      if (r[0] === "" || r[0] === null || r[0] === undefined) continue;

      var quoteRappresentanti = [];
      for (var q = 0; q < QUOTE_COLS.length; q++) {
        var c = QUOTE_COLS[q];
        var nome = cleanString_(r[c]);
        if (nome) {
          quoteRappresentanti.push({
            nome: nome,
            importo: toNumber_(r[c + 1]),
            destinazione: cleanString_(r[c + 2]) || DEFAULT_DESTINAZIONE
          });
        }
      }

      movimenti.push({
        id: r[0],
        data: normalizeDate_(r[1], tz),
        titolo: cleanString_(r[2]),
        tipo: cleanString_(r[3]),
        descrizione: cleanString_(r[4]),
        importoTotale: toNumber_(r[5]),
        costoUnitarioStudente: toNumber_(r[6]),
        costoVivoUnitario: toNumber_(r[7]),
        margineUnitario: toNumber_(r[8]),
        quantita: Math.round(toNumber_(r[9])),
        quoteRappresentanti: quoteRappresentanti,
        linkGiustificativo: extractLink_(r[19], linkRich[i][0], linkFormulas[i][0]),
        _row: i
      });
    }

    // Ordine cronologico inverso (a parità di data: riga più recente per prima)
    var sortKey = function (m) {
      return /^\d{4}-\d{2}-\d{2}$/.test(m.data) ? m.data : ""; // date non valide in fondo
    };
    movimenti.sort(function (a, b) {
      var ka = sortKey(a), kb = sortKey(b);
      if (ka < kb) return 1;
      if (ka > kb) return -1;
      return b._row - a._row;
    });

    movimenti.forEach(function (m) { delete m._row; });

    return { success: true, data: movimenti };

  } catch (err) {
    return { success: false, error: String(err) };
  }
}

/* ---------- Funzioni di supporto ---------- */

function cleanString_(v) {
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

// Accetta numeri, "12,50", "1.234,50", "€ 12,50"
function toNumber_(v) {
  if (typeof v === "number") return isFinite(v) ? v : 0;
  var s = cleanString_(v).replace(/[€\s]/g, "");
  if (!s) return 0;
  if (s.indexOf(",") !== -1) {
    s = s.replace(/\./g, "").replace(",", ".");
  }
  var n = parseFloat(s);
  return isFinite(n) ? n : 0;
}

function pad2_(n) {
  n = String(n);
  return n.length < 2 ? "0" + n : n;
}

// Restituisce sempre "yyyy-MM-dd" quando possibile (anche da testo "gg/mm/aaaa")
function normalizeDate_(v, tz) {
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, tz, "yyyy-MM-dd");
  }
  var s = cleanString_(v);
  var m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/);
  if (m) return m[3] + "-" + pad2_(m[2]) + "-" + pad2_(m[1]);
  return s;
}

// Link da: testo con collegamento, formula =HYPERLINK(...), oppure URL scritto nella cella.
// Solo http/https (evita schemi pericolosi come javascript:).
function extractLink_(value, richText, formula) {
  var url = "";

  if (richText) {
    try {
      url = richText.getLinkUrl() || "";
      if (!url) {
        var runs = richText.getRuns();
        for (var k = 0; k < runs.length && !url; k++) {
          url = runs[k].getLinkUrl() || "";
        }
      }
    } catch (e) { url = ""; }
  }

  if (!url && formula) {
    var m = String(formula).match(/HYPERLINK\(\s*"([^"]+)"/i);
    if (m) url = m[1];
  }

  if (!url) url = cleanString_(value);

  return /^https?:\/\//i.test(url) ? url : "";
}