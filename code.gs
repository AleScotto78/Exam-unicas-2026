// code.gs — Google Apps Script
// Merge Firebase + Form responses con punteggio penalizzato
// Incolla questo codice in: Google Sheet del Form → Estensioni → Apps Script

// ─── CONFIGURAZIONE ───────────────────────────────────────────────────
const CONFIG = {
  // Firebase
  FIREBASE_URL:    "https://quizunicas-default-rtdb.firebaseio.com",
  FIREBASE_SECRET: "IL_TUO_DATABASE_SECRET", // Firebase Console → Impostazioni → Database secrets

  // Colonne nel Google Sheet (0 = prima colonna, Timestamp)
  COL_TIMESTAMP:  0,
  COL_EMAIL:      1,  // rimuovi se non hai raccolta email
  COL_TOKEN:      2,  // colonna del campo token precompilato
  FIRST_Q_COL:    3,  // prima colonna con le risposte alle domande
  NUM_QUESTIONS: 20,

  // Punteggio
  PUNTI_CORRETTA:  1,
  PUNTI_SBAGLIATA: -0.25,  // modifica qui per cambiare la penalità
  PUNTI_VUOTA:     0,

  // Nomi colonne di output aggiunte dallo script
  OUT_COL_SCORE_PENALIZ:  "Punteggio Penalizzato",
  OUT_COL_CORRETTE:       "Risposte Corrette",
  OUT_COL_SBAGLIATE:      "Risposte Sbagliate",
  OUT_COL_VUOTE:          "Non Risposto",
  OUT_COL_FRODI:          "Tab Switch (frodi)",
  OUT_COL_AUTO_SUBMIT:    "Auto-Submit",

  // Chiave risposte: array con la risposta corretta per ogni domanda
  // DEVE corrispondere all'ordine delle colonne nel foglio (da FIRST_Q_COL)
  // Sostituisci con le tue risposte corrette (testo esatto come nel Form)
  ANSWER_KEY: [
    "A", "C", "B", "A", "D",  // domande  1-5
    "B", "A", "C", "B", "A",  // domande  6-10
    "D", "B", "A", "C", "B",  // domande 11-15
    "A", "C", "B", "D", "A"   // domande 16-20
  ]
};
// ──────────────────────────────────────────────────────────────────────


/**
 * Trigger automatico: aggiungilo in Apps Script → Trigger
 * come "Su invio modulo" (onFormSubmit).
 * Viene chiamato ogni volta che uno studente invia il form.
 */
function onFormSubmit(e) {
  mergeData();
}


/**
 * Funzione principale: eseguibile manualmente o via trigger.
 * Legge tutte le risposte, calcola i punteggi, unisce con Firebase.
 */
function mergeData() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];  // primo foglio
  const allData = sheet.getDataRange().getValues();

  if (allData.length <= 1) return;  // solo intestazione, nessuna risposta

  // Aggiunge colonne di output se non esistono
  const header = allData[0];
  ensureColumns(sheet, header);

  // Mappa token → dati antifrode da Firebase
  const fbData = fetchFirebaseData();

  // Indici colonne output (ricercate per nome nell'intestazione)
  const idx = getColIndices(sheet);

  // Scorri le righe dati (salta riga 0 = intestazione)
  for (let r = 1; r < allData.length; r++) {
    const row   = allData[r];
    const token = String(row[CONFIG.COL_TOKEN]).trim();

    // Calcola punteggio con penalità
    const { corrette, sbagliate, vuote, punteggioFinale } = calcolaPunteggio(row);

    // Dati antifrode da Firebase
    const fb          = (fbData && token && fbData[token]) || {};
    const fraudEvents = fb.fraudEvents || 0;
    const autoSubmit  = fb.autoSubmit  || false;

    // Scrivi sulla riga (riga r+1 perché Sheets è 1-indexed)
    const rowNum = r + 1;
    sheet.getRange(rowNum, idx.scorePenaliz + 1).setValue(punteggioFinale);
    sheet.getRange(rowNum, idx.corrette     + 1).setValue(corrette);
    sheet.getRange(rowNum, idx.sbagliate    + 1).setValue(sbagliate);
    sheet.getRange(rowNum, idx.vuote        + 1).setValue(vuote);
    sheet.getRange(rowNum, idx.frodi        + 1).setValue(fraudEvents);
    sheet.getRange(rowNum, idx.autoSubmit   + 1).setValue(autoSubmit ? 'SÌ' : 'NO');
  }

  SpreadsheetApp.getUi().alert('✅ Merge completato!');
}


/**
 * Calcola il punteggio con penalità per risposta sbagliata.
 *
 * Logica:
 *   +PUNTI_CORRETTA  per ogni risposta corretta
 *   +PUNTI_SBAGLIATA per ogni risposta errata  (valore negativo, es. -0.25)
 *   +PUNTI_VUOTA     per ogni domanda senza risposta (0)
 *
 * Il punteggio finale è clampato a 0 minimo.
 *
 * @param {Array} row - riga del foglio Google
 * @returns {{ corrette, sbagliate, vuote, punteggioFinale }}
 */
function calcolaPunteggio(row) {
  let corrette = 0, sbagliate = 0, vuote = 0;

  for (let q = 0; q < CONFIG.NUM_QUESTIONS; q++) {
    const colIndex = CONFIG.FIRST_Q_COL + q;
    const risposta = String(row[colIndex] || '').trim();
    const corretta = String(CONFIG.ANSWER_KEY[q] || '').trim();

    if (risposta === '') {
      vuote++;
    } else if (risposta === corretta) {
      corrette++;
    } else {
      sbagliate++;
    }
  }

  const punteggioGrezzo =
    corrette  * CONFIG.PUNTI_CORRETTA  +
    sbagliate * CONFIG.PUNTI_SBAGLIATA +
    vuote     * CONFIG.PUNTI_VUOTA;

  // Clamp a 0: il punteggio non può scendere sotto zero
  const punteggioFinale = Math.max(0, punteggioGrezzo);

  return { corrette, sbagliate, vuote, punteggioFinale };
}


/**
 * Scarica tutti i dati sessioni da Firebase via REST API.
 * Non serve Firebase SDK: usa UrlFetchApp con il Database Secret.
 * @returns {Object|null} mappa token → sessione
 */
function fetchFirebaseData() {
  try {
    const url = `${CONFIG.FIREBASE_URL}/sessions.json?auth=${CONFIG.FIREBASE_SECRET}`;
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) {
      Logger.log('Firebase error: ' + response.getContentText());
      return null;
    }
    return JSON.parse(response.getContentText());
  } catch (err) {
    Logger.log('fetchFirebaseData error: ' + err.message);
    return null;
  }
}


// ─── Helper: aggiunge colonne di output se non esistono ───────────────
function ensureColumns(sheet, header) {
  const needed = [
    CONFIG.OUT_COL_SCORE_PENALIZ, CONFIG.OUT_COL_CORRETTE,
    CONFIG.OUT_COL_SBAGLIATE,     CONFIG.OUT_COL_VUOTE,
    CONFIG.OUT_COL_FRODI,         CONFIG.OUT_COL_AUTO_SUBMIT
  ];
  needed.forEach(name => {
    if (!header.includes(name)) {
      const lastCol = sheet.getLastColumn();
      sheet.getRange(1, lastCol + 1).setValue(name);
      header.push(name);
    }
  });
}


// ─── Helper: ottieni indici colonne output ────────────────────────────
function getColIndices(sheet) {
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return {
    scorePenaliz: header.indexOf(CONFIG.OUT_COL_SCORE_PENALIZ),
    corrette:     header.indexOf(CONFIG.OUT_COL_CORRETTE),
    sbagliate:    header.indexOf(CONFIG.OUT_COL_SBAGLIATE),
    vuote:        header.indexOf(CONFIG.OUT_COL_VUOTE),
    frodi:        header.indexOf(CONFIG.OUT_COL_FRODI),
    autoSubmit:   header.indexOf(CONFIG.OUT_COL_AUTO_SUBMIT)
  };
}
