/**
 * M.P.S. – Raccolta moduli del sito in un Foglio Google
 *
 * Come si usa (una volta sola):
 * 1. Crea un nuovo Foglio Google (es. "Moduli sito M.P.S.").
 * 2. Menu Estensioni › Apps Script. Cancella il codice presente e incolla tutto questo file.
 * 3. Compila le IMPOSTAZIONI qui sotto e premi Salva.
 * 4. Scegli la funzione "prepara" in alto e premi Esegui (la prima volta Google chiede i permessi).
 * 5. Premi Esegui il deployment › Nuovo deployment › tipo "App web".
 *    Esegui come: Me. Chi ha accesso: Chiunque. Premi Esegui il deployment.
 * 6. Copia l'indirizzo dell'app web (finisce con /exec) e incollalo nel pannello del sito,
 *    alla voce "Raccolta moduli".
 *
 * Se in futuro cambi questo codice: Esegui il deployment › Gestisci deployment › modifica (matita)
 * › Versione: Nuova versione. Così l'indirizzo resta lo stesso.
 */

const IMPOSTAZIONI = {
  // Chi riceve un avviso per ogni nuovo modulo (più indirizzi separati da virgola). Vuoto = nessun avviso.
  EMAIL_AVVISI: "associazionelasiciliaperisiciliani@gmail.com",
  // Invia a chi aderisce un'email di conferma di ricezione.
  CONFERMA_A_CHI_ADERISCE: true,
  // Cartella di Google Drive in cui salvare le foto delle adesioni.
  CARTELLA_FOTO: "Foto adesioni M.P.S.",
  // Stati che NON vengono contati come aderenti nel contatore del sito.
  STATI_ESCLUSI_DAL_CONTEGGIO: ["Respinta", "Duplicato"]
};

const STATI = ["Nuova", "In verifica", "Tesserato", "Respinta", "Duplicato"];
const BASE = {
  Adesioni: ["Ricevuta il", "Stato", "Foto", "Impegni accettati", "Consenso privacy", "Note della segreteria"],
  Contatti: ["Ricevuto il", "Stato", "Motivo", "Nome e cognome", "Email", "Telefono", "Provincia", "Messaggio"]
};
const MAX_TESTO = 3000;

/* ---------- da eseguire una volta ---------- */
function prepara() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(BASE).forEach(nome => foglio_(ss, nome));
  cartellaFoto_();
  Logger.log("Fogli pronti. Ora pubblica lo script come App web.");
}

/* ---------- ricezione dei moduli ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (d.sito_web) return risposta_({ ok: true }); // campo trappola compilato: è un robot, si ignora in silenzio
    if (d.tipo === "contatto") return risposta_(contatto_(d));
    if (d.tipo === "adesione") return risposta_(adesione_(d));
    return risposta_({ ok: false, errore: "Tipo di modulo sconosciuto." });
  } catch (err) {
    return risposta_({ ok: false, errore: "Errore del server: " + err.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- conteggio per il contatore del sito ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.azione === "conteggio") return risposta_({ ok: true, aderenti: conta_() });
  return risposta_({ ok: true, servizio: "Raccolta moduli M.P.S.", versione: 1 });
}

function contatto_(d) {
  const email = pulisci_(d.email), nome = pulisci_(d.nome), msg = pulisci_(d.messaggio);
  if (!nome || !emailValida_(email) || msg.length < 2) return { ok: false, errore: "Dati mancanti o non validi." };
  if (troppiInvii_(email)) return { ok: false, errore: "Hai appena inviato un messaggio. Riprova tra un minuto." };
  const sh = foglio_(SpreadsheetApp.getActive(), "Contatti");
  sh.appendRow([new Date(), "Nuova", pulisci_(d.motivo), nome, email, pulisci_(d.telefono), pulisci_(d.provincia), msg].map(sicuro_));
  avvisa_("Nuovo messaggio dal sito: " + (pulisci_(d.motivo) || "Contatto"),
    "Da: " + nome + " <" + email + ">\nTelefono: " + (pulisci_(d.telefono) || "-") + "\nProvincia: " + (pulisci_(d.provincia) || "-") + "\n\n" + msg + "\n\nFoglio: " + SpreadsheetApp.getActive().getUrl(), email);
  return { ok: true };
}

function adesione_(d) {
  const campi = Array.isArray(d.campi) ? d.campi.slice(0, 40) : [];
  const valori = {};
  campi.forEach(c => { const k = pulisci_(c.etichetta).slice(0, 80); if (k) valori[k] = pulisci_(c.valore); });
  const email = Object.keys(valori).map(k => valori[k]).find(emailValida_) || "";
  if (!email) return { ok: false, errore: "Serve un indirizzo email valido." };
  if (d.consenso !== true) return { ok: false, errore: "Manca il consenso alla privacy." };
  if (troppiInvii_(email)) return { ok: false, errore: "Hai appena inviato una richiesta. Riprova tra un minuto." };

  const sh = foglio_(SpreadsheetApp.getActive(), "Adesioni");
  // aggiunge una colonna per ogni campo nuovo del modulo (i campi si cambiano dal pannello del sito)
  let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  Object.keys(valori).forEach(k => { if (head.indexOf(k) < 0) { sh.getRange(1, head.length + 1).setValue(k).setFontWeight("bold"); head.push(k); } });

  let foto = "";
  if (d.foto && /^data:image\/(jpeg|png|webp);base64,/.test(d.foto) && d.foto.length < 3000000) {
    const tipo = d.foto.slice(5, d.foto.indexOf(";")), dati = Utilities.base64Decode(d.foto.split(",")[1]);
    const nomeFile = Utilities.formatDate(new Date(), "Europe/Rome", "yyyy-MM-dd HH.mm") + " " + (valori["Cognome"] || "") + " " + (valori["Nome"] || email);
    foto = cartellaFoto_().createFile(Utilities.newBlob(dati, tipo, nomeFile.trim() + ".jpg")).getUrl();
  }
  const impegni = Array.isArray(d.impegni) ? d.impegni.map(pulisci_).filter(String) : [];
  const riga = head.map(h => {
    if (h === "Ricevuta il") return new Date();
    if (h === "Stato") return "Nuova";
    if (h === "Foto") return foto || "Da inviare via email";
    if (h === "Impegni accettati") return impegni.length ? impegni.length + " su " + impegni.length + " ✓" : "";
    if (h === "Consenso privacy") return pulisci_(d.testo_consenso) || "Sì";
    return valori[h] || "";
  }).map(sicuro_);
  sh.appendRow(riga);

  const nome = [valori["Nome"], valori["Cognome"]].filter(Boolean).join(" ") || email;
  avvisa_("Nuova richiesta di adesione: " + nome,
    Object.keys(valori).map(k => k + ": " + valori[k]).join("\n") + "\nFoto: " + (foto || "non allegata") + "\n\nFoglio: " + SpreadsheetApp.getActive().getUrl(), email);
  if (IMPOSTAZIONI.CONFERMA_A_CHI_ADERISCE) {
    try {
      MailApp.sendEmail({ to: email, subject: "Abbiamo ricevuto la tua richiesta di adesione",
        body: "Ciao " + (valori["Nome"] || "") + ",\n\ngrazie per aver chiesto di aderire al Movimento del Popolo Siciliano per l'Indipendenza.\nLa segreteria esaminerà la tua richiesta e ti contatterà per il tesseramento.\n\nQuesta è un'email automatica." });
    } catch (x) {}
  }
  return { ok: true, aderenti: conta_() };
}

/* ---------- utilità ---------- */
function foglio_(ss, nome) {
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, BASE[nome].length).setValues([BASE[nome]]).setFontWeight("bold").setBackground("#c8161e").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.getRange(2, 2, 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATI, true).build());
    sh.getRange(2, 1, 1000, 1).setNumberFormat("dd/MM/yyyy HH:mm");
  }
  return sh;
}
function cartellaFoto_() {
  const it = DriveApp.getFoldersByName(IMPOSTAZIONI.CARTELLA_FOTO);
  return it.hasNext() ? it.next() : DriveApp.createFolder(IMPOSTAZIONI.CARTELLA_FOTO);
}
function conta_() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Adesioni");
  if (!sh || sh.getLastRow() < 2) return 0;
  return sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues()
    .filter(r => IMPOSTAZIONI.STATI_ESCLUSI_DAL_CONTEGGIO.indexOf(String(r[0])) < 0).length;
}
function avvisa_(oggetto, testo, rispondiA) {
  if (!IMPOSTAZIONI.EMAIL_AVVISI) return;
  try { MailApp.sendEmail({ to: IMPOSTAZIONI.EMAIL_AVVISI, subject: oggetto, body: testo, replyTo: rispondiA }); } catch (x) {}
}
function troppiInvii_(email) {
  const c = CacheService.getScriptCache(), k = "invio_" + Utilities.base64EncodeWebSafe(email.toLowerCase()).slice(0, 200);
  if (c.get(k)) return true;
  c.put(k, "1", 60);
  return false;
}
function pulisci_(v) { return String(v == null ? "" : v).trim().slice(0, MAX_TESTO); }
function emailValida_(v) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(v || "")); }
// impedisce che un testo inviato dal sito venga eseguito come formula nel Foglio
function sicuro_(v) { return typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v; }
function risposta_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
