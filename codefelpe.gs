// ====== CONFIGURAZIONE ======
const DOMINIO_SCUOLA = "@istitutofaravelli.edu.it";
const MAX_ORDINI_PER_STUDENTE = 30;   // nessun limite "ufficiale": solo un tetto anti-errore
const MAX_PER_RIGA = 10;
const DATA_CHIUSURA = new Date("2026-12-10T23:59:59+01:00"); // ordini chiusi dopo questa data
const NOME_FOGLIO = "Ordini";
const ORE_VALIDITA_LINK = 48;     // dopo questo tempo un ordine non confermato scade
const EMAIL_ADMIN = "";           // opzionale: email a cui avvisare ogni ordine confermato

// Prezzi ufficiali [senza manica, con manica]. Il server li usa al posto di quelli inviati dal sito.
// Tienili uguali a quelli nel catalogo di index.html.
const PREZZI = {
  "Felpa Cappuccio (JH001)": [30, 30],
  "Felpa Girocollo (JH030)": [25, 25],
  "Felpa Cappuccio Stanley/Stella": [45, 45],
  "Maglietta Normale": [15, 15],
  "Felpa Bambini Stanley/Stella": [35, 35]
};

const INTESTAZIONI = ["Data", "Email", "Nome", "Classe", "Prodotto", "Colore", "Taglia", "Quantità", "Prezzo", "Stato", "Token", "Pagato"];
const COL_EMAIL = 1, COL_QTA = 7, COL_STATO = 9, COL_TOKEN = 10, COL_DATA = 0; // indici (0 = colonna A)

const STATO_ATTESA = "ATTESA CONFERMA MAIL";
const STATO_OK = "CONFERMATO - DA PAGARE";
const STATO_SCADUTO = "SCADUTO";

// Trova il foglio "Ordini"; se non esiste lo crea con le intestazioni.
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NOME_FOGLIO);
  if (!sheet) sheet = ss.insertSheet(NOME_FOGLIO);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(INTESTAZIONI);
    sheet.getRange(1, 1, 1, INTESTAZIONI.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else if (!sheet.getRange(1, INTESTAZIONI.length).getValue()) {
    sheet.getRange(1, INTESTAZIONI.length).setValue("Pagato").setFontWeight("bold"); // colonna da compilare a mano
  }
  return sheet;
}

// Esegui questa funzione UNA VOLTA a mano dall'editor: crea il foglio e autorizza i permessi (mail, fogli).
function setup() {
  getSheet();
  MailApp.getRemainingDailyQuota();
}

// Testo "sicuro": evita formule (=, +, -, @) e limita la lunghezza
function pulisci(v, max) {
  let t = String(v == null ? "" : v).replace(/[\r\n\t]+/g, " ").trim().slice(0, max || 100);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

function formatEuro(n) { return n.toFixed(2).replace(".", ",") + " €"; }

// Prezzo unitario deciso dal server in base al nome del prodotto e alla manica
function prezzoServer(prodotto) {
  const nome = Object.keys(PREZZI).find(n => prodotto.indexOf(n) === 0);
  if (!nome) return null;
  return PREZZI[nome][/\+ Manica\)/.test(prodotto) ? 1 : 0];
}

function scaduto(riga) {
  return riga[COL_STATO] === STATO_ATTESA &&
    (Date.now() - new Date(riga[COL_DATA]).getTime()) > ORE_VALIDITA_LINK * 3600 * 1000;
}

// ====== CLICK SUL LINK DI CONFERMA ======
function doGet(e) {
  const token = e && e.parameter ? e.parameter.conferma : "";
  if (!token) return pagina("Link non valido", "Il link che hai aperto non è corretto.", "#dc2626", "⚠️");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getSheet();
    const rows = sheet.getDataRange().getValues();
    let confermati = 0, giaConfermati = 0, scaduti = 0, trovati = 0;
    let nome = "", email = "";

    for (let i = 1; i < rows.length; i++) {
      if (rows[i][COL_TOKEN] !== token) continue;
      trovati++;
      nome = rows[i][2]; email = rows[i][COL_EMAIL];
      const stato = rows[i][COL_STATO];
      if (stato === STATO_OK) { giaConfermati++; continue; }
      if (stato === STATO_SCADUTO || scaduto(rows[i])) {
        sheet.getRange(i + 1, COL_STATO + 1).setValue(STATO_SCADUTO);
        scaduti++; continue;
      }
      sheet.getRange(i + 1, COL_STATO + 1).setValue(STATO_OK);
      confermati++;
    }

    if (confermati > 0) {
      if (EMAIL_ADMIN) {
        try { MailApp.sendEmail(EMAIL_ADMIN, "Ordine confermato: " + nome, nome + " (" + email + ") ha confermato " + confermati + " articolo/i."); } catch (x) {}
      }
      return pagina("Ordine confermato!", "Abbiamo registrato " + confermati + " articolo/i. Potrai pagare in contanti alla raccolta in classe.", "#16a34a", "✅");
    }
    if (giaConfermati > 0) return pagina("Ordine già confermato", "Questo ordine risulta già confermato, non devi fare altro.", "#2563eb", "👍");
    if (scaduti > 0) return pagina("Link scaduto", "Il link era valido " + ORE_VALIDITA_LINK + " ore. Rifai il preordine dal sito.", "#dc2626", "⏰");
    return pagina("Codice non trovato", "Non ho trovato nessun ordine con questo codice.", "#dc2626", "⚠️");
  } catch (err) {
    return pagina("Errore", "Qualcosa è andato storto. Riprova tra poco.", "#dc2626", "⚠️");
  } finally {
    lock.releaseLock();
  }
}

function pagina(titolo, testo, colore, emoji) {
  return HtmlService.createHtmlOutput(
    "<div style='font-family:sans-serif;text-align:center;padding:40px;max-width:480px;margin:auto;'>" +
    "<div style='font-size:3rem;'>" + emoji + "</div>" +
    "<h2 style='color:" + colore + ";'>" + titolo + "</h2><p>" + testo + "</p></div>"
  ).setTitle(titolo);
}

// ====== INVIO DEL PREORDINE ======
function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return jsonResponse("error", "Server occupato, riprova tra qualche secondo.");

  try {
    if (new Date() > DATA_CHIUSURA) return jsonResponse("error", "Gli ordini sono chiusi.");
    const sheet = getSheet();
    const data = JSON.parse(e.postData.contents);

    const email = pulisci(data.email, 100).toLowerCase();
    const nome = pulisci(data.nome, 80);
    const classe = pulisci(data.classe, 20);

    if (!email.endsWith(DOMINIO_SCUOLA)) {
      return jsonResponse("error", "Devi usare la tua email istituzionale (" + DOMINIO_SCUOLA + ")");
    }
    if (!nome || !classe) return jsonResponse("error", "Nome e classe sono obbligatori.");
    if (!Array.isArray(data.carrello) || data.carrello.length === 0) {
      return jsonResponse("error", "Il carrello è vuoto.");
    }

    // Controllo e pulizia degli articoli
    const articoli = [];
    for (const item of data.carrello) {
      const q = parseInt(item.quantita, 10);
      if (!q || q < 1 || q > MAX_PER_RIGA) return jsonResponse("error", "Quantità non valida.");
      const prodotto = pulisci(item.prodotto, 140), colore = pulisci(item.colore, 60), taglia = pulisci(item.taglia, 40);
      if (!prodotto || !colore || !taglia) return jsonResponse("error", "Articolo incompleto.");
      const unit = prezzoServer(prodotto);
      if (unit === null) return jsonResponse("error", "Prodotto non valido: ricarica la pagina e riprova.");
      articoli.push({ prodotto, colore, taglia, quantita: q, unit, prezzo: formatEuro(unit) });
    }

    // Capi già ordinati (non contano gli ordini scaduti)
    const rows = sheet.getDataRange().getValues();
    let capiGiaOrdinati = 0;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][COL_EMAIL]).toLowerCase() === email && rows[i][COL_STATO] !== STATO_SCADUTO && !scaduto(rows[i])) {
        capiGiaOrdinati += Number(rows[i][COL_QTA]) || 0;
      }
    }
    const nuovaQuantita = articoli.reduce((acc, a) => acc + a.quantita, 0);
    if (capiGiaOrdinati + nuovaQuantita > MAX_ORDINI_PER_STUDENTE) {
      return jsonResponse("error", "Troppi capi (massimo " + MAX_ORDINI_PER_STUDENTE + " a persona, ne hai già ordinati " + capiGiaOrdinati + "). Se è giusto, scrivi ai rappresentanti.");
    }

    if (MailApp.getRemainingDailyQuota() < 1) {
      return jsonResponse("error", "Limite giornaliero di email raggiunto. Riprova domani.");
    }

    const timestamp = new Date();
    const token = Utilities.getUuid();
    let riepilogoTesto = "";
    let totale = 0;
    const righe = articoli.map(a => {
      totale += a.quantita * a.unit;
      riepilogoTesto += "- " + a.quantita + "x " + a.prodotto + " (" + a.colore + ", Taglia " + a.taglia + ") — " + formatEuro(a.unit) + " cad.\n";
      return [timestamp, email, nome, classe, a.prodotto, a.colore, a.taglia, a.quantita, a.prezzo, STATO_ATTESA, token, ""];
    });

    // Scrittura unica di tutte le righe
    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, righe.length, INTESTAZIONI.length).setValues(righe);
    SpreadsheetApp.flush();

    const urlConferma = ScriptApp.getService().getUrl() + "?conferma=" + token;
    MailApp.sendEmail({
      to: email,
      name: "Rappresentanti del Golgi",
      subject: "Conferma il tuo preordine Merch — IIS Faravelli",
      body: "Ciao " + nome + " (" + classe + "),\n\nAbbiamo ricevuto la tua richiesta di preordine:\n" + riepilogoTesto +
        "\nTotale da pagare in contanti: " + formatEuro(totale) + " (solo banconote, importo preciso).\n\nPer rendere valido l'ordine clicca su questo link (valido " + ORE_VALIDITA_LINK + " ore):\n" + urlConferma +
        "\n\nSe non hai richiesto tu questo ordine, ignora questa email."
    });

    return jsonResponse("success", "Preordine inviato! Controlla la tua casella " + email + " (anche nello spam) e clicca sul link di conferma.");

  } catch (err) {
    console.error(err);
    return jsonResponse("error", "Errore server: " + err.toString());
  } finally {
    lock.releaseLock();
  }
}

function jsonResponse(status, message) {
  return ContentService.createTextOutput(JSON.stringify({ status: status, message: message }))
    .setMimeType(ContentService.MimeType.JSON);
}