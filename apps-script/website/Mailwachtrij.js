/**
 * MAILWACHTRIJ – Tennisweek Horst
 * ------------------------------------------------------------
 * Een Gmail-account mag via Apps Script ongeveer 100 ontvangers per dag mailen.
 * De teller begint 24 uur na de eerste mail opnieuw, niet om middernacht.
 * Daarboven geeft MailApp een fout en verdwijnt de mail.
 *
 * Dit bestand zet elke mail eerst in het tabblad "Mailwachtrij" en verstuurt
 * hem alleen als er nog ruimte is. Wat vandaag niet past, gaat later vanzelf weg.
 *
 * Code.gs gebruikt stuurMail() voor de bevestiging, de wachtlijstmail en "er is een plek vrij".
 * doPost kent de acties "mailstatus" en "mailopnieuw" voor Beheer.
 *
 * EENMALIG: kies bovenaan de functie installeerWachtrij en klik op Uitvoeren.
 * Dat maakt het tabblad en een trigger die elke 15 minuten de wachtrij verwerkt.
 * Daarna: Implementeren > Implementaties beheren > bewerken > Nieuwe versie.
 *
 * TESTEN (liefst op een kopie van de sheet)
 * - Zet TEST_LIMIET op 3 en voer testVijfMails uit: 3 komen aan, 2 blijven "wachtend".
 * - Zet TEST_LIMIET terug op 0 en voer verwerkWachtrij uit: de 2 komen alsnog aan.
 */

const MW = {
  TAB: "Mailwachtrij",
  RESERVE: 10,          // ontvangers die vrij blijven voor "plek vrij"-mails en het alarm
  TEST_LIMIET: 0,       // > 0: doe alsof er maar zoveel ontvangers per 24 uur mogen (alleen voor testen)
  MAX_POGINGEN: 3,      // daarna status "mislukt"
  ALARM_UREN: 6,        // alarm als een mail langer dan dit in de wachtrij staat
  ALARM_AAN: "tennisweekhorst@gmail.com",
  BEWAAR_DAGEN: 30,     // verstuurde regels (met e-mailadres) daarna weggooien
  TEST_ADRES: "tomhesen663@gmail.com",
  KOP: ["Id", "Aangemaakt", "Soort", "Aan", "Onderwerp", "Inhoud", "Status",
        "Verstuurd op", "Pogingen", "Foutmelding", "Prioriteit"]
};
// Kolomnummers (1 = A)
const MWK = {ID: 1, AANGEMAAKT: 2, SOORT: 3, AAN: 4, ONDERWERP: 5, INHOUD: 6,
             STATUS: 7, VERSTUURD: 8, POGINGEN: 9, FOUT: 10, PRIO: 11};

/**
 * Zet een mail in de wachtrij en probeert hem meteen te versturen.
 * Neemt dezelfde velden als MailApp.sendEmail({...}):
 *   to, subject, htmlBody, body, name, replyTo, cc, bcc
 * plus: soort (vrije tekst, bv. "bevestiging") en prioriteit ("hoog" of leeg).
 * Geeft het id van de mail terug.
 */
function stuurMail(opties) {
  if (!opties || !opties.to || !opties.subject) throw new Error("stuurMail: 'to' en 'subject' zijn verplicht.");
  const inhoud = {};
  ["htmlBody", "body", "name", "replyTo", "cc", "bcc", "noReply"].forEach(k => {
    if (opties[k] !== undefined && opties[k] !== "") inhoud[k] = opties[k];
  });
  if (!inhoud.body) inhoud.body = inhoud.htmlBody ? mwPlatteTekst_(inhoud.htmlBody) : "";
  const id = Utilities.getUuid().slice(0, 8);
  mwTab_().appendRow([id, new Date(), opties.soort || "", String(opties.to), String(opties.subject),
                      JSON.stringify(inhoud), "wachtend", "", 0, "", opties.prioriteit === "hoog" ? "hoog" : ""]);
  SpreadsheetApp.flush();
  try { verwerkWachtrij(5000); } catch (e) { console.warn("Wachtrij later verwerken: " + e); }
  return id;
}

/**
 * Verstuurt wachtende mails zolang er ruimte is. Draait ook via de trigger.
 * Gebruikt het documentslot, niet het scriptslot: doPost in Code.gs houdt het scriptslot al vast.
 */
function verwerkWachtrij(wachttijd) {
  const lock = LockService.getDocumentLock();
  const ms = typeof wachttijd === "number" ? wachttijd : 20000;   // een trigger geeft een object mee
  if (!lock.tryLock(ms)) return {verstuurd: 0, bezig: true};       // een andere run is al bezig
  try {
    const sh = mwTab_();
    mwRuimOp_(sh);
    const data = sh.getDataRange().getValues();
    let ruimte = mwResterend_(data);

    const rijen = [];
    for (let r = 1; r < data.length; r++) if (data[r][MWK.STATUS - 1] === "wachtend") rijen.push(r);
    // "hoog" eerst, daarna de oudste
    rijen.sort((a, b) =>
      (data[a][MWK.PRIO - 1] === "hoog" ? 0 : 1) - (data[b][MWK.PRIO - 1] === "hoog" ? 0 : 1) ||
      new Date(data[a][MWK.AANGEMAAKT - 1]) - new Date(data[b][MWK.AANGEMAAKT - 1]));

    let verstuurd = 0;
    for (const r of rijen) {
      const rij = data[r];
      const inhoud = JSON.parse(rij[MWK.INHOUD - 1] || "{}");
      const n = mwAantalOntvangers_(rij[MWK.AAN - 1], inhoud);
      const hoog = rij[MWK.PRIO - 1] === "hoog";
      if (ruimte - n < (hoog ? 0 : MW.RESERVE)) continue;     // past niet: blijft wachtend
      const pogingen = Number(rij[MWK.POGINGEN - 1] || 0) + 1;
      try {
        MailApp.sendEmail(Object.assign({to: rij[MWK.AAN - 1], subject: rij[MWK.ONDERWERP - 1]}, inhoud));
        // Inhoud wissen na versturen: zo staan persoonsgegevens niet dubbel in de sheet
        sh.getRange(r + 1, MWK.INHOUD, 1, 5).setValues([["", "verstuurd", new Date(), pogingen, ""]]);
        ruimte -= n; verstuurd++;
      } catch (e) {
        const msg = String(e && e.message || e);
        sh.getRange(r + 1, MWK.STATUS, 1, 4)
          .setValues([[pogingen >= MW.MAX_POGINGEN ? "mislukt" : "wachtend", "", pogingen, msg.slice(0, 300)]]);
        if (/too many times|quota|limit/i.test(msg)) break;       // quotum op: stoppen tot de volgende run
      }
    }
    SpreadsheetApp.flush();
    mwAlarm_(sh);
    return {verstuurd: verstuurd};
  } finally {
    lock.releaseLock();
  }
}

/** Voor Beheer: getallen over de wachtrij, zonder namen of adressen. */
function mailStatus() {
  const data = mwTab_().getDataRange().getValues().slice(1);
  const grens = Date.now() - 864e5;
  const wachtend = data.filter(r => r[MWK.STATUS - 1] === "wachtend");
  const oudste = wachtend.reduce((m, r) => Math.min(m, new Date(r[MWK.AANGEMAAKT - 1]).getTime()), Infinity);
  return {
    resterend: mwResterend_([[]].concat(data)),
    wachtend: wachtend.length,
    mislukt: data.filter(r => r[MWK.STATUS - 1] === "mislukt").length,
    verstuurd24u: data.filter(r => r[MWK.STATUS - 1] === "verstuurd" &&
                               new Date(r[MWK.VERSTUURD - 1]).getTime() > grens).length,
    oudsteWachtendSinds: isFinite(oudste) ? new Date(oudste).toISOString() : ""
  };
}

/** Voor Beheer: mislukte mails opnieuw in de wachtrij zetten en direct proberen. */
function opnieuwProberen() {
  const sh = mwTab_();
  const data = sh.getDataRange().getValues();
  let n = 0;
  for (let r = 1; r < data.length; r++) {
    if (data[r][MWK.STATUS - 1] === "mislukt") {
      sh.getRange(r + 1, MWK.STATUS, 1, 4).setValues([["wachtend", "", 0, ""]]);
      n++;
    }
  }
  SpreadsheetApp.flush();
  const res = verwerkWachtrij();
  return {opnieuw: n, verstuurd: res.verstuurd || 0};
}

/** Eén keer uitvoeren: maakt het tabblad en de trigger van elke 15 minuten. */
function installeerWachtrij() {
  mwTab_();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "verwerkWachtrij")
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("verwerkWachtrij").timeBased().everyMinutes(15).create();
  console.log("Wachtrij klaar. Resterend quotum nu: " + MailApp.getRemainingDailyQuota());
}

/** Test: zet 5 mails naar het testadres in de wachtrij. Gebruik met TEST_LIMIET = 3. */
function testVijfMails() {
  for (let i = 1; i <= 5; i++) {
    stuurMail({to: MW.TEST_ADRES, subject: "Test wachtrij " + i + " van 5",
               htmlBody: "<p>Testmail " + i + " uit de mailwachtrij van de Tennisweek.</p>",
               soort: "test"});
  }
  console.log(JSON.stringify(mailStatus()));
}

/* ---------------- hulpfuncties ---------------- */

function mwTab_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(MW.TAB);
  if (!sh) {
    sh = ss.insertSheet(MW.TAB);
    sh.getRange(1, 1, 1, MW.KOP.length).setValues([MW.KOP]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.setColumnWidth(MWK.INHOUD, 120);
  }
  return sh;
}

/** Hoeveel ontvangers er nu nog mogen. */
function mwResterend_(data) {
  let rest = MailApp.getRemainingDailyQuota();
  if (MW.TEST_LIMIET > 0) {
    const grens = Date.now() - 864e5;
    const gebruikt = data.slice(1)
      .filter(r => r[MWK.STATUS - 1] === "verstuurd" && new Date(r[MWK.VERSTUURD - 1]).getTime() > grens)
      .reduce((s, r) => s + mwAantalOntvangers_(r[MWK.AAN - 1], {}), 0);
    rest = Math.min(rest, MW.TEST_LIMIET + MW.RESERVE - gebruikt);
  }
  return rest;
}

function mwAantalOntvangers_(aan, inhoud) {
  const tel = s => String(s || "").split(",").map(x => x.trim()).filter(Boolean).length;
  return tel(aan) + tel(inhoud.cc) + tel(inhoud.bcc);
}

/** Verstuurde regels ouder dan BEWAAR_DAGEN verwijderen (ze bevatten nog een e-mailadres). */
function mwRuimOp_(sh) {
  const data = sh.getDataRange().getValues();
  const grens = Date.now() - MW.BEWAAR_DAGEN * 864e5;
  for (let r = data.length - 1; r >= 1; r--) {
    if (data[r][MWK.STATUS - 1] === "verstuurd" && new Date(data[r][MWK.VERSTUURD - 1]).getTime() < grens) {
      sh.deleteRow(r + 1);
    }
  }
}

/** Eén alarmmail (maximaal eens per 12 uur) als er iets mislukt of te lang blijft hangen. */
function mwAlarm_(sh) {
  const data = sh.getDataRange().getValues().slice(1);
  const grens = Date.now() - MW.ALARM_UREN * 36e5;
  const mislukt = data.filter(r => r[MWK.STATUS - 1] === "mislukt").length;
  const hangt = data.filter(r => r[MWK.STATUS - 1] === "wachtend" &&
                            new Date(r[MWK.AANGEMAAKT - 1]).getTime() < grens).length;
  if (!mislukt && !hangt) return;

  const props = PropertiesService.getScriptProperties();
  const vorige = Number(props.getProperty("mwAlarmOp") || 0);
  if (Date.now() - vorige < 12 * 36e5) return;
  if (MailApp.getRemainingDailyQuota() < 1) return;

  MailApp.sendEmail({
    to: MW.ALARM_AAN,
    subject: "Tennisweek: mailwachtrij heeft aandacht nodig",
    body: "Mailwachtrij Tennisweek Horst\n\n" +
          "Mislukt: " + mislukt + "\n" +
          "Langer dan " + MW.ALARM_UREN + " uur wachtend: " + hangt + "\n" +
          "Resterend quotum: " + MailApp.getRemainingDailyQuota() + "\n\n" +
          "Kijk in het tabblad \"" + MW.TAB + "\" van de sheet, of klik in Beheer op \"Opnieuw proberen\"."
  });
  props.setProperty("mwAlarmOp", String(Date.now()));
}

function mwPlatteTekst_(html) {
  return String(html)
    .replace(/<br\s*\/?>/gi, "\n").replace(/<\/p>/gi, "\n\n")
    .replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ").replace(/&amp;/g, "&")
    .replace(/\n{3,}/g, "\n\n").trim();
}


