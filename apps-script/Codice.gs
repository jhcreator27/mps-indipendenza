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
 * › Versione: Nuova versione. Così l'indirizzo resta lo stesso. Poi esegui di nuovo "prepara".
 *
 * TESSERE DIGITALI: nella scheda "Adesioni" imposta lo Stato di una riga su "Tesserato".
 * Lo script assegna il numero di tessera, crea un codice segreto e invia all'aderente il link
 * alla sua tessera digitale. Puoi anche usare il menu M.P.S. › Rilascia le tessere.
 */

const IMPOSTAZIONI = {
  // Chi riceve un avviso per ogni nuovo modulo (più indirizzi separati da virgola). Vuoto = nessun avviso.
  EMAIL_AVVISI: "associazionelasiciliaperisiciliani@gmail.com",
  // Invia a chi aderisce un'email di conferma di ricezione.
  CONFERMA_A_CHI_ADERISCE: true,
  // Cartella di Google Drive in cui salvare le foto delle adesioni.
  CARTELLA_FOTO: "Foto adesioni M.P.S.",
  // Stati che NON vengono contati come aderenti nel contatore del sito.
  STATI_ESCLUSI_DAL_CONTEGGIO: ["Respinta", "Duplicato"],
  // Indirizzo del sito: serve per il link alla tessera digitale inviato via email.
  SITO_WEB: "https://jhcreator27.github.io/mps-indipendenza/",
  // Prefisso del numero di tessera, es. MPS-2026-0001
  PREFISSO_TESSERA: "MPS"
};
const COL_TESSERA = ["Numero tessera", "Codice tessera", "Tessera rilasciata il"];

const STATI = ["Nuova", "In verifica", "Tesserato", "Respinta", "Duplicato"];
const STATI_FIRME = ["Valida", "Duplicata", "Respinta"];
const BASE = {
  Adesioni: ["Ricevuta il", "Stato", "Foto", "Impegni accettati", "Consenso privacy", "Note della segreteria"],
  Contatti: ["Ricevuto il", "Stato", "Motivo", "Nome e cognome", "Email", "Telefono", "Provincia", "Messaggio"],
  Firme: ["Ricevuta il", "Stato", "Raccolta", "Nome", "Cognome", "Email", "Comune", "Provincia", "Nome pubblico"]
};
const MAX_TESTO = 3000;

/* ---------- da eseguire una volta ---------- */
function prepara() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(BASE).forEach(nome => foglio_(ss, nome)); // crea anche la scheda Firme se manca
  const sh = ss.getSheetByName("Adesioni");
  COL_TESSERA.forEach(c => colonna_(sh, c));
  cartellaFoto_();
  // rilascio automatico delle tessere quando lo Stato diventa "Tesserato"
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "suModifica"))
    ScriptApp.newTrigger("suModifica").forSpreadsheet(ss).onEdit().create();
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
    if (d.tipo === "firma") return risposta_(firma_(d));
    return risposta_({ ok: false, errore: "Tipo di modulo sconosciuto." });
  } catch (err) {
    return risposta_({ ok: false, errore: "Errore del server: " + err.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- menu nel Foglio ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("M.P.S.")
    .addItem("Rilascia le tessere", "rilasciaTessere")
    .addItem("Invia di nuovo il link della tessera (riga selezionata)", "reinviaTessera")
    .addToUi();
}
function suModifica(e) {
  try {
    if (e && e.range && e.range.getSheet().getName() === "Adesioni" && e.range.getColumn() === 2 && String(e.value) === "Tesserato") rilasciaTessere();
  } catch (x) {}
}

/* ---------- tessere digitali ---------- */
function rilasciaTessere() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName("Adesioni");
    if (!sh || sh.getLastRow() < 2) return 0;
    const cN = colonna_(sh, "Numero tessera"), cC = colonna_(sh, "Codice tessera"), cD = colonna_(sh, "Tessera rilasciata il");
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const dati = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues();
    const anno = new Date().getFullYear(), pre = IMPOSTAZIONI.PREFISSO_TESSERA + "-" + anno + "-";
    let n = dati.filter(r => String(r[cN - 1]).indexOf(pre) === 0).length, fatte = 0;
    dati.forEach((r, i) => {
      if (String(r[1]) !== "Tesserato" || r[cN - 1]) return;
      n++;
      const numero = pre + ("000" + n).slice(-4), codice = Utilities.getUuid().replace(/-/g, "");
      sh.getRange(i + 2, cN).setValue(numero);
      sh.getRange(i + 2, cC).setValue(codice);
      sh.getRange(i + 2, cD).setValue(new Date());
      inviaTessera_(head, r, numero, codice);
      fatte++;
    });
    try { SpreadsheetApp.getActive().toast(fatte ? fatte + " tessere rilasciate e inviate." : "Nessuna nuova tessera da rilasciare."); } catch (x) {}
    return fatte;
  } finally { lock.releaseLock(); }
}
function reinviaTessera() {
  const sh = SpreadsheetApp.getActive().getActiveSheet(), riga = sh.getActiveRange().getRow();
  if (sh.getName() !== "Adesioni" || riga < 2) return SpreadsheetApp.getUi().alert("Seleziona una riga della scheda Adesioni.");
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], r = sh.getRange(riga, 1, 1, head.length).getValues()[0];
  const numero = r[head.indexOf("Numero tessera")], codice = r[head.indexOf("Codice tessera")];
  if (!codice) return SpreadsheetApp.getUi().alert("Questa riga non ha ancora una tessera: imposta lo Stato su Tesserato.");
  inviaTessera_(head, r, numero, codice);
  SpreadsheetApp.getActive().toast("Link della tessera inviato di nuovo.");
}
function inviaTessera_(head, r, numero, codice) {
  const val = k => { const i = head.indexOf(k); return i < 0 ? "" : String(r[i]); };
  const email = head.map((h, i) => String(r[i])).find(emailValida_);
  if (!email) return;
  try {
    MailApp.sendEmail({ to: email, subject: "La tua tessera digitale del Movimento del Popolo Siciliano",
      body: "Ciao " + val("Nome") + ",\n\nbenvenuto nel Movimento del Popolo Siciliano per l'Indipendenza.\nLa tua tessera n. " + numero + " è pronta.\n\nAprila dal telefono con questo link e salvala:\n" + IMPOSTAZIONI.SITO_WEB + "#tessera-" + codice + "\n\nNon condividere il link: è personale." });
  } catch (x) {}
}
function tessera_(codice) {
  const sh = SpreadsheetApp.getActive().getSheetByName("Adesioni");
  if (!sh || !/^[a-f0-9]{32}$/.test(codice) || sh.getLastRow() < 2) return { ok: false };
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], cC = head.indexOf("Codice tessera");
  if (cC < 0) return { ok: false };
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues().find(x => String(x[cC]) === codice);
  if (!r) return { ok: false };
  const val = k => { const i = head.indexOf(k); return i < 0 ? "" : r[i]; };
  const ril = val("Tessera rilasciata il");
  const out = { ok: true, valida: String(r[1]) === "Tesserato", nome: String(val("Nome")), cognome: String(val("Cognome")), numero: String(val("Numero tessera")),
    anno: ril instanceof Date ? ril.getFullYear() : new Date().getFullYear(), rilasciata: ril instanceof Date ? Utilities.formatDate(ril, "Europe/Rome", "dd/MM/yyyy") : "" };
  const f = String(val("Foto")), id = (f.match(/[-\w]{25,}/) || [])[0];
  if (id) { try { const b = DriveApp.getFileById(id).getBlob(); if (b.getBytes().length < 400000) out.foto = "data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes()); } catch (x) {} }
  return out;
}

/* ---------- conteggio per il contatore del sito e tessere ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.azione === "conteggio") return risposta_({ ok: true, aderenti: conta_() });
  if (e && e.parameter && e.parameter.azione === "firme") return risposta_(firme_());
  if (e && e.parameter && e.parameter.azione === "tessera") return risposta_(tessera_(String(e.parameter.codice || "")));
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

/* ---------- raccolta firme ---------- */
function firma_(d) {
  const codice = pulisci_(d.raccolta).toLowerCase(), nome = pulisci_(d.nome).slice(0, 80), cognome = pulisci_(d.cognome).slice(0, 80), email = pulisci_(d.email).toLowerCase();
  if (!/^[a-z0-9-]{3,60}$/.test(codice) || !nome || !cognome || !emailValida_(email)) return { ok: false, errore: "Dati mancanti o non validi." };
  if (d.consenso !== true) return { ok: false, errore: "Manca il consenso alla privacy." };
  const sh = foglio_(SpreadsheetApp.getActive(), "Firme");
  const righe = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues() : [];
  const valide = righe.filter(r => String(r[2]) === codice && String(r[1]) !== "Respinta");
  if (valide.some(r => String(r[5]).toLowerCase() === email)) return { ok: true, gia: true, firme: valide.filter(r => String(r[1]) === "Valida").length };
  if (troppiInvii_(email + "|" + codice)) return { ok: false, errore: "Riprova tra un minuto." };
  sh.appendRow([new Date(), "Valida", codice, nome, cognome, email, pulisci_(d.comune).slice(0, 80), pulisci_(d.provincia).slice(0, 40), d.pubblico === true ? "Sì" : "No"].map(sicuro_));
  CacheService.getScriptCache().remove("firme");
  return { ok: true, firme: valide.filter(r => String(r[1]) === "Valida").length + 1 };
}
function firme_() {
  const c = CacheService.getScriptCache(), salvato = c.get("firme");
  if (salvato) return JSON.parse(salvato);
  const sh = SpreadsheetApp.getActive().getSheetByName("Firme"), out = { ok: true, conteggi: {}, ultimi: {} };
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(r => {
      if (String(r[1]) !== "Valida") return;
      const k = String(r[2]);
      out.conteggi[k] = (out.conteggi[k] || 0) + 1;
      if (r[8] === "Sì") (out.ultimi[k] = out.ultimi[k] || []).push({ nome: String(r[3]) + " " + String(r[4]).charAt(0) + ".", comune: String(r[6]) });
    });
    Object.keys(out.ultimi).forEach(k => out.ultimi[k] = out.ultimi[k].slice(-5).reverse());
  }
  c.put("firme", JSON.stringify(out), 60);
  return out;
}

/* ---------- utilità ---------- */
function foglio_(ss, nome) {
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, BASE[nome].length).setValues([BASE[nome]]).setFontWeight("bold").setBackground("#c8161e").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.getRange(2, 2, 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(nome === "Firme" ? STATI_FIRME : STATI, true).build());
    sh.getRange(2, 1, 1000, 1).setNumberFormat("dd/MM/yyyy HH:mm");
  }
  return sh;
}
function colonna_(sh, nome) {
  const head = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0], i = head.indexOf(nome);
  if (i >= 0) return i + 1;
  sh.getRange(1, head.length + 1).setValue(nome).setFontWeight("bold");
  return head.length + 1;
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
