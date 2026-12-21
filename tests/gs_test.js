// Simulazione minima dei servizi Google per verificare Codice.gs
const fs=require('fs'),assert=require('assert');
function Sheet(){this.rows=[];}
Sheet.prototype={getRange(r,c,nr=1,nc=1){const s=this;return{setValues(v){v.forEach((row,i)=>row.forEach((x,j)=>{(s.rows[r-1+i]=s.rows[r-1+i]||[])[c-1+j]=x}));return this},setValue(x){(s.rows[r-1]=s.rows[r-1]||[])[c-1]=x;return this},getValues(){const out=[];for(let i=0;i<nr;i++){const row=[];for(let j=0;j<nc;j++)row.push((s.rows[r-1+i]||[])[c-1+j]??"");out.push(row)}return out},setFontWeight(){return this},setBackground(){return this},setFontColor(){return this},setDataValidation(){return this},setNumberFormat(){return this}}},
 getLastColumn(){return Math.max(0,...this.rows.map(r=>r.length))},getLastRow(){return this.rows.length},appendRow(r){this.rows.push(r)},setFrozenRows(){}};
const sheets={},mails=[],files=[],cache={};
global.SpreadsheetApp={getActive:()=>({getSheetByName:n=>sheets[n]||null,insertSheet:n=>(sheets[n]=new Sheet()),getUrl:()=>"https://docs/x",toast(){}}),newDataValidation:()=>({requireValueInList(){return this},build(){return{}}})};
global.LockService={getScriptLock:()=>({waitLock(){},releaseLock(){}})};
global.CacheService={getScriptCache:()=>({get:k=>cache[k],put:(k,v)=>{cache[k]=v},remove:k=>{delete cache[k]}})};
global.ContentService={MimeType:{JSON:"json"},createTextOutput:t=>({t,setMimeType(){return JSON.parse(t)}})};
global.MailApp={sendEmail:o=>mails.push(o)};
global.DriveApp={getFoldersByName:()=>({hasNext:()=>false}),createFolder:()=>({createFile:b=>{files.push(b);return{getUrl:()=>"https://drive.google.com/file/d/1AbCdEfGhIjKlMnOpQrStUvWxYz012/view"}}})};
global.Utilities={base64Decode:s=>Buffer.from(s,"base64"),newBlob:(d,t,n)=>({d,t,n}),formatDate:()=>"2026-12-17 11.00",base64EncodeWebSafe:s=>Buffer.from(s).toString("base64")};
global.Logger={log(){}};
global.ScriptApp={getProjectTriggers:()=>[],newTrigger:()=>({forSpreadsheet(){return this},onEdit(){return this},create(){}})};
let uu=0;global.Utilities.getUuid=()=>"01234567-89ab-cdef-0123-"+String(++uu).padStart(12,"0");
global.Utilities.formatDate=(d,tz,f)=>f==="dd/MM/yyyy"?"17/12/2026":"2026-12-17 11.00";
global.Utilities.base64Encode=b=>Buffer.from(b).toString("base64");
global.DriveApp.getFileById=id=>({getBlob:()=>({getBytes:()=>Buffer.from("img"),getContentType:()=>"image/jpeg"})});
eval(fs.readFileSync(process.argv[2],'utf8')+";global.doPost=doPost;global.doGet=doGet;global.prepara=prepara;global.rilasciaTessere=rilasciaTessere;");
const post=o=>doPost({postData:{contents:JSON.stringify(o)}});
prepara();
assert.deepStrictEqual(doGet({parameter:{azione:"conteggio"}}),{ok:true,aderenti:0});
// contatto valido + formula injection
let r=post({tipo:"contatto",nome:"=HYPERLINK(1)",email:"a@b.it",messaggio:"Ciao",motivo:"Info"});assert.ok(r.ok,JSON.stringify(r));
assert.strictEqual(sheets.Contatti.rows[1][3],"'=HYPERLINK(1)");
// stesso mittente entro un minuto → bloccato
r=post({tipo:"contatto",nome:"X",email:"a@b.it",messaggio:"Ciao"});assert.strictEqual(r.ok,false);
// robot
r=post({tipo:"contatto",sito_web:"spam",nome:"X",email:"z@b.it",messaggio:"x"});assert.ok(r.ok);assert.strictEqual(sheets.Contatti.rows.length,2);
// adesione senza consenso
r=post({tipo:"adesione",campi:[{etichetta:"Email",valore:"m@e.it"}],consenso:false});assert.strictEqual(r.ok,false);
// adesione valida con foto e campo nuovo
r=post({tipo:"adesione",consenso:true,testo_consenso:"Ho letto, accetto la privacy e aderisco",impegni:["a","b"],foto:"data:image/jpeg;base64,"+Buffer.from("img").toString("base64"),
  campi:[{etichetta:"Nome",valore:"Mario"},{etichetta:"Cognome",valore:"Rossi"},{etichetta:"Email",valore:"m@e.it"},{etichetta:"Codice fiscale",valore:"RSSMRA"}]});
assert.ok(r.ok,JSON.stringify(r));assert.strictEqual(r.aderenti,1);
const A=sheets.Adesioni,h=A.rows[0],row=A.rows[1];
assert.strictEqual(row[h.indexOf("Codice fiscale")],"RSSMRA");assert.strictEqual(row[h.indexOf("Stato")],"Nuova");assert.ok(/drive.google.com/.test(row[h.indexOf("Foto")]));
// stato escluso dal conteggio
A.rows[1][1]="Respinta";assert.strictEqual(doGet({parameter:{azione:"conteggio"}}).aderenti,0);
assert.ok(mails.some(m=>m.to==="m@e.it"));assert.ok(mails.some(m=>/adesione/.test(m.subject)&&m.replyTo==="m@e.it"));
// tessere
A.rows[1][1]="Tesserato";assert.strictEqual(rilasciaTessere(),1);
const H=A.rows[0],R=A.rows[1],num=R[H.indexOf("Numero tessera")],cod=R[H.indexOf("Codice tessera")];
assert.ok(/^MPS-\d{4}-0001$/.test(num),num);assert.ok(/^[a-f0-9]{32}$/.test(cod),cod);
assert.ok(mails.some(m=>m.to==="m@e.it"&&m.body.includes("#tessera-"+cod)));
assert.strictEqual(rilasciaTessere(),0); // non rilascia due volte
let t=doGet({parameter:{azione:"tessera",codice:cod}});
assert.ok(t.ok&&t.valida&&t.nome==="Mario"&&t.numero===num&&/^data:image\/jpeg;base64,/.test(t.foto),JSON.stringify(t));
assert.strictEqual(doGet({parameter:{azione:"tessera",codice:"x"}}).ok,false);
assert.strictEqual(doGet({parameter:{azione:"tessera",codice:"f".repeat(32)}}).ok,false);
A.rows[1][1]="Respinta";assert.strictEqual(doGet({parameter:{azione:"tessera",codice:cod}}).valida,false);
// firme
const F=o=>post(Object.assign({tipo:"firma",raccolta:"statuto-2027",nome:"Anna",cognome:"Bianchi",email:"a@x.it",comune:"Catania",consenso:true,pubblico:true},o));
assert.strictEqual(F({consenso:false}).ok,false);
assert.strictEqual(F({raccolta:"NO SPAZI!"}).ok,false);
r=F();assert.ok(r.ok&&r.firme===1,JSON.stringify(r));
r=F({email:"A@X.IT"});assert.ok(r.ok&&r.gia&&r.firme===1,JSON.stringify(r)); // stessa persona non firma due volte
r=F({email:"b@x.it",nome:"=1+1",pubblico:false});assert.ok(r.ok&&r.firme===2);
assert.strictEqual(sheets.Firme.rows[2][3],"'=1+1");
let g=doGet({parameter:{azione:"firme"}});assert.strictEqual(g.conteggi["statuto-2027"],2);assert.deepStrictEqual(g.ultimi["statuto-2027"],[{nome:"Anna B.",comune:"Catania"}]);
sheets.Firme.rows[1][1]="Respinta";delete cache.firme;assert.strictEqual(doGet({parameter:{azione:"firme"}}).conteggi["statuto-2027"],1);
console.log("Codice.gs: tutti i controlli superati");
