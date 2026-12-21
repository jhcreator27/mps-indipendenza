# Movimento del Popolo Siciliano per l'Indipendenza

Sito ufficiale del **M.P.S. – Movimento del Popolo Siciliano per l'Indipendenza**.

Sito statico in una sola pagina (HTML, CSS e JavaScript, senza dipendenze), responsive per computer, tablet e smartphone, con tre sezioni navigabili (più la pagina Notizie):

- **Home** – presentazione, priorità, iniziative sul territorio, notizie e comunicati, documenti
- **Chi siamo** – storia, organizzazione, principi e valori, Piano di Rinascita, obiettivi
- **Notizie** – archivio di notizie e comunicati con ricerca, filtri per categoria, notizia in evidenza e una pagina per ogni articolo
- **Contatti** – recapiti, social, modulo di contatto, sedi, adesione e privacy

## Aggiornare i contenuti

Tutti i testi, gli elenchi, i colori e il logo stanno nel file `content.json`.
Il modo più semplice per modificarli è il **pannello di gestione**:

**https://jhcreator27.github.io/mps-indipendenza/admin.html**

Dal pannello si può:

- modificare ogni sezione delle pagine Home, Chi siamo e Contatti;
- mostrare o nascondere qualsiasi sezione;
- aggiungere, riordinare, duplicare ed eliminare notizie, documenti, iniziative, recapiti, sedi, persone e impegni;
- gestire l'agenda eventi (con conto alla rovescia e «Aggiungi al calendario»), i numeri in evidenza e l'obiettivo adesioni;
- cambiare l'ordine delle sezioni di Home, Chi siamo e Contatti;
- gestire sedi con orari e mappa, e la conferma degli impegni prima dell'adesione;
- gestire domande frequenti, stato degli obiettivi, foto delle persone e immagine dell'organigramma;
- creare nuove sezioni (campagne, raccolte firme…) su qualsiasi pagina;
- cambiare logo e colori;
- vedere l'anteprima dal vivo prima di pubblicare, già posizionata sulla sezione che stai modificando;
- cercare qualsiasi testo del sito e saltare direttamente al campo;
- controllare dal cruscotto cosa resta da completare;
- rivedere l'elenco delle modifiche prima di pubblicare;
- annullare le modifiche, ripristinare una versione precedente, fare backup.

### Accesso al pannello

Serve un token GitHub personale:

1. GitHub → Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token.
2. Repository access: solo `mps-indipendenza`.
3. Permissions → Contents: **Read and write**.
4. Copia il token e incollalo nella schermata di accesso del pannello.

Il token resta solo nel browser del dispositivo usato. Non condividerlo.

### Modifiche sicure

Prima di pubblicare, il pannello scarica sempre la versione online e ci unisce le modifiche: i contenuti aggiunti da un altro dispositivo o da un'altra persona non vengono mai cancellati. Se le stesse parti sono state cambiate in due posti, il pannello chiede quale versione tenere (o di unirle).

## Pubblicazione

Il sito è pubblicato con GitHub Pages dal ramo `main`.

Fonte dei contenuti: il blog originale https://mpsindipendente.blogspot.com

## Raccolta moduli nel Foglio Google

Contatti e adesioni possono arrivare direttamente in un Foglio Google tramite lo script `apps-script/Codice.gs`.
La guida passo passo è nel pannello, alla voce **Raccolta moduli (Foglio Google)**. Finché il collegamento non è attivo,
o se non risponde, il sito propone l'invio dalla posta del visitatore.

## App sul telefono

Il sito si può installare sul telefono («Aggiungi alla schermata Home») e funziona anche senza rete per le pagine già viste
(`manifest.webmanifest`, `sw.js`, icone in `assets/`). L'invito a installare si gestisce dal pannello, alla voce **App sul telefono**.
Quando cambi `sw.js`, aumenta `VERSIONE` per far aggiornare le copie salvate sui telefoni.

## Tessera digitale

Quando nella scheda «Adesioni» del Foglio lo Stato diventa **Tesserato**, lo script assegna il numero di tessera e invia
all'aderente il link alla sua tessera (`…/#tessera-<codice>`). Il codice QR della tessera apre la pagina di verifica
(`…/#verifica-<codice>`). La libreria per i QR è in `assets/qrcode.js` (MIT, Kazuhiko Arase).

## Raccolta firme

Petizioni e proposte di legge popolare si creano dal pannello (**Firme › Raccolte firme**). Le firme arrivano nella scheda
«Firme» del Foglio Google; ogni email può firmare una volta per raccolta. Le firme del sito sono di sostegno e non hanno
valore legale: per quelle valide si collega la piattaforma pubblica con SPID/CIE nel campo apposito.
