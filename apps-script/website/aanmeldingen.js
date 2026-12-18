/**
 * Tennisweek Horst: backend voor de echte website (Google Apps Script).
 * Hoort bij de sheet "Aanmeldingen Tennisweek 2027". Bewaart inschrijvingen,
 * vult het tabblad "Aanmeldingen" met één rij per kind, stuurt een bevestigingsmail
 * en geeft de leiding met een beheersleutel toegang tot het beheerdeel.
 * Installatie: zie LEESMIJ.md.
 */

const TABBLAD_INSCHRIJVINGEN = "Data (niet aanpassen)";
const TABBLAD_OVERZICHT = "Aanmeldingen";
const START = new Date(2027, 6, 26);
const TABBLAD_INSTELLINGEN = "Instellingen";
const STANDAARD = { modus: "dicht", prijs: 90, max: 55, album: "" };

function blad_(naam, kop) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(naam);
  if (!sh) { sh = ss.insertSheet(naam); sh.appendRow(kop); sh.setFrozenRows(1); }
  return sh;
}
const inschrijvingenBlad_ = () => blad_(TABBLAD_INSCHRIJVINGEN, ["id", "ingeschreven op", "status", "betaald", "ouder", "e-mail", "telefoon", "telefoon 2", "kinderen", "gegevens (niet aanpassen)"]);
const instellingenBlad_ = () => blad_(TABBLAD_INSTELLINGEN, ["sleutel", "waarde (JSON)"]);

// Tekst die in de sheet komt: nooit als formule laten uitvoeren, en niet eindeloos lang.
function veilig_(v) {
  if (typeof v !== "string") return v;
  v = v.slice(0, 2000);
  return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
}
const tekst_ = (v, max) => String(v == null ? "" : v).trim().slice(0, max || 200);
const KIND_VELDEN = { voornaam: 60, achternaam: 80, geboortedatum: 10, shirt: 40, niveau: 40, lid: 10, slapen: 20, zwem: 40, bijzonder: 1000 };
function schoonKind_(k) {
  const uit = {};
  Object.keys(KIND_VELDEN).forEach(v => uit[v] = tekst_(k && k[v], KIND_VELDEN[v]));
  uit.afwezig = (Array.isArray(k && k.afwezig) ? k.afwezig : []).map(x => tekst_(x, 5)).slice(0, 5);
  uit.bewaarMedisch = !!(k && k.bewaarMedisch); // toestemming om allergieën e.d. te bewaren na de week
  return uit;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function leesInstelling_(naam, standaard) {
  const rijen = instellingenBlad_().getDataRange().getValues();
  for (let i = 1; i < rijen.length; i++) if (rijen[i][0] === naam) { try { return JSON.parse(rijen[i][1]); } catch (e) { return standaard; } }
  return standaard;
}
function schrijfInstelling_(naam, waarde) {
  const sh = instellingenBlad_(), rijen = sh.getDataRange().getValues();
  for (let i = 1; i < rijen.length; i++) if (rijen[i][0] === naam) { sh.getRange(i + 1, 2).setValue(JSON.stringify(waarde)); return; }
  sh.appendRow([naam, JSON.stringify(waarde)]);
}

// Archief: één rij per jaar ("archief_2026"), zodat geen enkele cel te vol raakt.
function leesArchief_() {
  const rijen = instellingenBlad_().getDataRange().getValues(), uit = [];
  for (let i = 1; i < rijen.length; i++) if (/^archief_\d{4}$/.test(rijen[i][0])) { try { uit.push(JSON.parse(rijen[i][1])); } catch (e) {} }
  return uit.sort((x, y) => Number(y.jaar) - Number(x.jaar));
}

function alleInschrijvingen_() {
  const rijen = inschrijvingenBlad_().getDataRange().getValues();
  const uit = [];
  for (let i = 1; i < rijen.length; i++) { try { uit.push({ id: String(rijen[i][0]), data: JSON.parse(rijen[i][9]), rij: i + 1 }); } catch (e) {} }
  return uit;
}
function rijVoor_(d) {
  const o = d.ouder || {};
  return [d.ingeschrevenOp || new Date().toISOString(), d.status || "ingeschreven", d.betaald ? "ja" : "nee", o.naam || "", o.email || "", o.tel1 || "", o.tel2 || "",
    (d.kinderen || []).map(k => k.voornaam + " " + k.achternaam).join(", "), JSON.stringify(d)].map(veilig_);
}
/* Tabblad "Aanmeldingen": één rij per kind, opnieuw opgebouwd na elke wijziging.
   Kolommen A–V vult dit script; kolom W (Status) is een formule in de sheet zelf. */
function leeftijd_(iso) {
  const b = new Date(iso + "T00:00:00"); if (isNaN(b)) return "";
  let a = START.getFullYear() - b.getFullYear(); const m = START.getMonth() - b.getMonth();
  if (m < 0 || (m === 0 && START.getDate() < b.getDate())) a--; return a;
}
function jarig_(iso) {
  const b = new Date(iso + "T00:00:00"); if (isNaN(b)) return "";
  for (let i = 0; i < 5; i++) { const d = new Date(2027, 6, 26 + i); if (d.getMonth() === b.getMonth() && d.getDate() === b.getDate()) return "Ja"; }
  return "";
}
const LABEL = { nooit: "Nog nooit getennist", beginner: "Beginner", "paar-jaar": "Speelt al een paar jaar", competitie: "Speelt competitie", ja: "Ja", nee: "Nee", "weet-niet": "Weet nog niet" };
const DAGEN = { ma: "ma", di: "di", wo: "wo", do: "do", vr: "vr" };
function syncOverzicht_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABBLAD_OVERZICHT); if (!sh) return;
  const rijen = [];
  alleInschrijvingen_().sort((a, b) => String(a.data.ingeschrevenOp).localeCompare(String(b.data.ingeschrevenOp))).forEach(f => {
    const d = f.data, o = d.ouder || {};
    (d.kinderen || []).forEach(k => rijen.push([
      new Date(d.ingeschrevenOp), rijen.length + 1, k.voornaam, k.achternaam, leeftijd_(k.geboortedatum), jarig_(k.geboortedatum),
      k.lid === "ja" ? "Ja" : "Nee (vriend)", LABEL[k.niveau] || k.niveau, k.shirt, LABEL[k.slapen] || k.slapen, k.zwem,
      (k.afwezig || []).map(x => DAGEN[x] || x).join(", "), k.bijzonder ? k.bijzonder + (k.bewaarMedisch ? "" : " [na de week wissen]") : "", o.naam || "", o.email || "", o.tel1 || "", o.tel2 || "",
      d.fotoToestemming ? "Ja" : "Nee", d.akkoordRisico && d.akkoordPrivacy ? "Ja, " + Utilities.formatDate(new Date(d.ingeschrevenOp), "Europe/Amsterdam", "d-M-yyyy") : "Nee",
      d.mailVerzonden ? (d.appVerstuurd ? "Ja, met groepsapp" : "Ja") : "Nee", !!d.betaald, d.status === "wachtlijst" ? "Wachtlijst" : "Ingeschreven"].map(veilig_)));
  });
  const laatste = Math.max(sh.getLastRow(), 2);
  sh.getRange(2, 1, laatste - 1, 22).clearContent();
  if (rijen.length) sh.getRange(2, 1, rijen.length, 22).setValues(rijen);
}

function bewaar_(id, d) {
  const sh = inschrijvingenBlad_(), f = alleInschrijvingen_().find(x => x.id === id);
  if (f) sh.getRange(f.rij, 2, 1, 9).setValues([rijVoor_(d)]);
  else sh.appendRow([id].concat(rijVoor_(d)));
}

function isLeiding_(sleutel) {
  const echt = PropertiesService.getScriptProperties().getProperty("BEHEERSLEUTEL");
  return !!echt && typeof sleutel === "string" && sleutel === echt;
}

/* Openbaar: instellingen en programma voor de site */
function doGet(e) {
  let reviews = [];
  try { reviews = publiekeReviews_(); } catch (err) {}
  return json_({ ok: true, instellingen: leesInstelling_("site", STANDAARD), programma: leesInstelling_("programma", null), team: leesInstelling_("team", null), reviews: reviews });
}

/* ===== Reviews van ouders (uit het Terugblik-formulier) =====
 * Alleen reviews waarbij de ouder "Ja" koos bij "Mag je review op de website?".
 * "Ja, anoniem" of geen naam wordt "Een ouder". De leiding kan er een uitzetten in Beheer. */
const REVIEWS_MAX = 6;
function alleReviews_() {
  const uit = [];
  Object.keys(DASH_BRONNEN.terugblik).forEach(jaar => {
    const rijen = SpreadsheetApp.openById(DASH_BRONNEN.terugblik[jaar]).getSheets()[0].getDataRange().getValues();
    const kop = rijen.shift().map(k => String(k).toLowerCase());
    const kol = t => kop.findIndex(k => k.indexOf(t) >= 0);
    const kTijd = 0, kTekst = kol("jouw review"), kMag = kol("mag je review"), kNaam = kol("welke naam"), kCijfer = kol("cijfer");
    if (kTekst < 0 || kMag < 0) return;
    rijen.forEach(r => {
      const tekst = String(r[kTekst] || "").trim(), mag = String(r[kMag] || "").trim();
      if (!tekst) return;
      const t = r[kTijd] instanceof Date ? r[kTijd] : new Date(r[kTijd]);
      const naam = /anoniem/i.test(mag) ? "" : String(kNaam >= 0 ? r[kNaam] || "" : "").trim();
      uit.push({
        id: jaar + "-" + (isNaN(t) ? String(r[kTijd]) : t.getTime()),
        jaar: Number(jaar), datum: isNaN(t) ? "" : Utilities.formatDate(t, "Europe/Amsterdam", "yyyy-MM-dd"),
        tekst: tekst.slice(0, 600), naam: (naam || "Een ouder").slice(0, 60),
        cijfer: kCijfer >= 0 ? Number(r[kCijfer]) || null : null,
        toestemming: /^ja/i.test(mag), anoniem: /anoniem/i.test(mag),
      });
    });
  });
  return uit.sort((a, b) => b.datum.localeCompare(a.datum));
}
function publiekeReviews_() {
  const cache = CacheService.getScriptCache(), c = cache.get("reviews");
  if (c) return JSON.parse(c);
  const uit = verborgenFilter_(alleReviews_()).filter(r => r.toestemming && !r.verborgen).slice(0, REVIEWS_MAX)
    .map(r => ({ id: r.id, jaar: r.jaar, tekst: r.tekst, naam: r.naam }));
  cache.put("reviews", JSON.stringify(uit), 600);
  return uit;
}
function verborgenFilter_(lijst) {
  const weg = leesInstelling_("reviews_verborgen", []) || [];
  return lijst.map(r => Object.assign(r, { verborgen: weg.indexOf(r.id) >= 0 }));
}

/* ===== Gedetailleerde dagplanning (alleen voor de leiding) ===== */
const PLANNING_MAX = 45000; // past ruim in één cel (max 50.000 tekens)
function planningOpslaan_(planning) {
  const tekst = JSON.stringify(planning || null);
  if (tekst.length > PLANNING_MAX) return { ok: false, fout: "De planning is te groot om op te slaan. Maak teksten wat korter." };
  schrijfInstelling_("planning", planning);
  return { ok: true };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents || "{}");
    if (b.actie === "inschrijven") return json_(inschrijven_(b));
    if (!isLeiding_(b.sleutel)) return json_({ ok: false, fout: "Geen toegang." });
    switch (b.actie) {
      case "lijst": return json_({ ok: true, inschrijvingen: alleInschrijvingen_().map(x => ({ id: x.id, data: x.data })) });
      case "opslaan": {
        const oud = alleInschrijvingen_().find(x => x.id === String(b.id));
        const d = b.data;
        // van wachtlijst naar een plek: mail met de groepsapp sturen
        if (oud && (oud.data.status || "ingeschreven") === "wachtlijst" && d.status === "ingeschreven" && !d.appVerstuurd) {
          try { plaatsMail_(d); d.appVerstuurd = !!leesInstelling_("whatsapp", ""); } catch (e) {}
        }
        bewaar_(String(b.id), d); syncOverzicht_(); return json_({ ok: true });
      }
      case "whatsapp": return json_({ ok: true, link: leesInstelling_("whatsapp", "") });
      case "whatsapp_opslaan": schrijfInstelling_("whatsapp", String(b.link || "")); return json_({ ok: true });
      case "verwijderen": { const f = alleInschrijvingen_().find(x => x.id === String(b.id)); if (f) inschrijvingenBlad_().deleteRow(f.rij); syncOverzicht_(); return json_({ ok: true }); }
      case "instellingen": schrijfInstelling_("site", b.instellingen); return json_({ ok: true });
      case "programma": schrijfInstelling_("programma", b.programma); return json_({ ok: true });
      case "team": schrijfInstelling_("team", b.team); return json_({ ok: true });
      case "archief": return json_({ ok: true, archief: leesArchief_() });
      case "archief_opslaan": schrijfInstelling_("archief_" + Number(b.jaar), b.data); return json_({ ok: true });
      case "mailstatus": return json_(Object.assign({ ok: true }, mailStatus()));
      case "mailopnieuw": return json_(Object.assign({ ok: true }, opnieuwProberen()));
      case "dashboard": return json_(Object.assign({ ok: true }, dashboard_()));
      case "punten": return json_({ ok: true, punten: leesPunten_() });
      case "punt_opslaan": return json_({ ok: true, punten: puntOpslaan_(b.punt) });
      case "punt_verwijderen": return json_({ ok: true, punten: puntVerwijderen_(b.id) });
      case "planning": return json_({ ok: true, planning: leesInstelling_("planning", null) });
      case "planning_opslaan": return json_(planningOpslaan_(b.planning));
      case "reviews": return json_({ ok: true, reviews: verborgenFilter_(alleReviews_()) });
      case "reviews_verbergen": {
        schrijfInstelling_("reviews_verborgen", (Array.isArray(b.ids) ? b.ids : []).map(String).slice(0, 200));
        CacheService.getScriptCache().remove("reviews");
        return json_({ ok: true, reviews: verborgenFilter_(alleReviews_()) });
      }
    }
    return json_({ ok: false, fout: "Onbekende actie." });
  } catch (err) {
    return json_({ ok: false, fout: "Er ging iets mis. Probeer het opnieuw of mail ons." });
  } finally { lock.releaseLock(); }
}

function inschrijven_(b) {
  if (b.website) return { ok: true, status: "ingeschreven" }; // spam-val
  const s = leesInstelling_("site", STANDAARD);
  if (s.modus === "dicht") return { ok: false, fout: "De inschrijving is gesloten." };
  const kinderen = (Array.isArray(b.kinderen) ? b.kinderen : []).slice(0, 8).map(schoonKind_).filter(k => k.voornaam), r = b.ouder || {};
  const o = { naam: tekst_(r.naam, 120), email: tekst_(r.email, 160), tel1: tekst_(r.tel1, 30), tel2: tekst_(r.tel2, 30) };
  if (!kinderen.length || !o.naam || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(o.email || "") || !b.akkoordRisico || !b.akkoordPrivacy) return { ok: false, fout: "Niet alles is ingevuld." };
  const aantal = alleInschrijvingen_().filter(x => (x.data.status || "ingeschreven") !== "wachtlijst").reduce((n, x) => n + (x.data.kinderen || []).length, 0);
  const vol = s.modus === "wachtlijst" || (s.max > 0 && aantal + kinderen.length > s.max);
  const nu = new Date().toISOString();
  const d = { kinderen, ouder: { naam: o.naam, email: o.email, tel1: o.tel1 || "", tel2: o.tel2 || "" }, fotoToestemming: !!b.fotoToestemming, akkoordRisico: true, akkoordPrivacy: true,
    ingeschrevenOp: nu, bijgewerktOp: nu, status: vol ? "wachtlijst" : "ingeschreven", betaald: false };
  const id = Utilities.getUuid();
  try { bevestig_(d, s); d.mailVerzonden = true; d.appVerstuurd = d.status === "ingeschreven" && !!leesInstelling_("whatsapp", ""); } catch (e) { d.mailVerzonden = false; }
  bewaar_(id, d);
  syncOverzicht_();
  return { ok: true, status: d.status };
}

function bevestig_(d, s) {
  const wl = d.status === "wachtlijst";
  const m = bevestigingsmail_(d, s, wl ? "" : leesInstelling_("whatsapp", ""), false);
  // Via de mailwachtrij (Mailwachtrij.gs): gaat direct weg, of later als het dagquotum op is
  stuurMail({ to: d.ouder.email, subject: wl ? "Tennisweek Horst: je staat op de wachtlijst" : "Tennisweek Horst: inschrijving ontvangen",
    htmlBody: m.html, body: m.tekst, name: "Tennisweek Horst", soort: wl ? "wachtlijst" : "bevestiging" });
}
function plaatsMail_(d) {
  const m = bevestigingsmail_(d, leesInstelling_("site", STANDAARD), leesInstelling_("whatsapp", ""), true);
  // "hoog" mag de reserve van de wachtrij gebruiken
  stuurMail({ to: d.ouder.email, subject: "Tennisweek Horst: er is een plek vrij!", htmlBody: m.html, body: m.tekst,
    name: "Tennisweek Horst", soort: "plek-vrij", prioriteit: "hoog" });
}

/* ===== Bevestigingsmail (HTML) – Tennisweek Horst ===== */
const MAIL_KLEUR = { groen: "#005B56", oranje: "#F26F00", goud: "#8A6100", goudZacht: "#FBF1D6", inkt: "#10302E", grijs: "#4F5F5E", lijn: "#DDDDDD", vlak: "#F4F6F6" };
const SITE_URL = "https://tennisweekhorst.nl";
const INSTA_URL = "https://www.instagram.com/tennisweek_horst/";

function esc_(v) {
  return String(v == null ? "" : v).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function namenLijst_(kinderen) {
  const n = kinderen.map(k => k.voornaam);
  return n.length > 1 ? n.slice(0, -1).join(", ") + " en " + n[n.length - 1] : n[0];
}
function kindRegels_(k) {
  const lft = leeftijd_(k.geboortedatum);
  const rijen = [
    ["Leeftijd tijdens de week", lft === "" ? "" : lft + " jaar" + (jarig_(k.geboortedatum) ? " (jarig in de Tennisweek!)" : "")],
    ["T-shirtmaat", k.shirt],
    ["Tennisniveau", LABEL[k.niveau] || k.niveau],
    ["Blijft woensdag slapen", LABEL[k.slapen] || k.slapen],
    ["Dagen afwezig", (k.afwezig || []).length ? (k.afwezig || []).map(x => DAGEN[x] || x).join(", ") : "Geen, de hele week erbij"]
  ].filter(r => r[1]);
  return rijen.map(r => `<tr><td style="padding:3px 12px 3px 0;color:${MAIL_KLEUR.grijs};font-size:14px;white-space:nowrap;vertical-align:top">${esc_(r[0])}</td><td style="padding:3px 0;font-size:14px;color:${MAIL_KLEUR.inkt}">${esc_(r[1])}</td></tr>`).join("");
}
function blok_(titel, inhoud, achtergrond) {
  return `<tr><td style="padding:0 28px 20px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:${achtergrond || MAIL_KLEUR.vlak};border-radius:10px"><tr><td style="padding:16px 18px">
<div style="font-size:16px;font-weight:bold;color:${MAIL_KLEUR.groen};margin:0 0 8px">${titel}</div>${inhoud}</td></tr></table></td></tr>`;
}
function knop_(tekst, url, kleur, tekstKleur) {
  return `<a href="${url}" style="display:inline-block;background:${kleur};color:${tekstKleur || "#ffffff"};text-decoration:none;font-weight:bold;font-size:15px;padding:11px 20px;border-radius:999px;margin:4px 8px 4px 0">${tekst}</a>`;
}

/** Geeft {html, tekst} voor de bevestiging, de wachtlijstmail of (plekVrij) de mail dat er een plek vrij is. */
function bevestigingsmail_(d, s, appLink, plekVrij) {
  const wl = d.status === "wachtlijst" && !plekVrij;
  const namen = esc_(namenLijst_(d.kinderen));
  const meer = d.kinderen.length > 1;
  const p = t => `<p style="margin:0 0 12px;font-size:15px;line-height:1.55;color:${MAIL_KLEUR.inkt}">${t}</p>`;

  let kop, intro, blokken = "";
  if (wl) {
    kop = "Je staat op de wachtlijst";
    intro = p(`Beste ${esc_(d.ouder.naam)},`) +
      p(`Bedankt voor je aanmelding! De Tennisweek zit op dit moment helaas vol, dus ${namen} ${meer ? "staan" : "staat"} op de <b>wachtlijst</b>.`) +
      p(`Komt er een plek vrij, dan krijg je meteen een mail van ons. Je hoeft zelf niets te doen.`);
  } else {
    kop = plekVrij ? "Er is een plek vrij!" : `${namen} ${meer ? "zijn" : "is"} erbij!`;
    intro = p(`Beste ${esc_(d.ouder.naam)},`) + (plekVrij
      ? p(`Goed nieuws: er is een plek vrijgekomen. ${namen} ${meer ? "staan" : "staat"} niet meer op de wachtlijst en ${meer ? "doen" : "doet"} mee aan de Tennisweek Horst 2027! Wij hebben er nu al zin in.`)
      : p(`Wat leuk dat ${namen} ${meer ? "meedoen" : "meedoet"} aan de Tennisweek Horst 2027! Een week vol tennis, padel, spellen en uitjes. Wij hebben er nu al zin in.`));
    blokken += blok_("Wanneer en waar",
      `<table role="presentation" cellpadding="0" cellspacing="0">
<tr><td style="padding:3px 12px 3px 0;color:${MAIL_KLEUR.grijs};font-size:14px">Wanneer</td><td style="font-size:14px;color:${MAIL_KLEUR.inkt}"><b>maandag 26 t/m vrijdag 30 juli 2027</b></td></tr>
<tr><td style="padding:3px 12px 3px 0;color:${MAIL_KLEUR.grijs};font-size:14px">Waar</td><td style="font-size:14px;color:${MAIL_KLEUR.inkt}">Tennispark HTC Horst, Kasteellaan 4, Horst<br>Parkeren kan bij Wittebrugweg 3.</td></tr>
<tr><td style="padding:3px 12px 3px 0;color:${MAIL_KLEUR.grijs};font-size:14px">Tijden</td><td style="font-size:14px;color:${MAIL_KLEUR.inkt}">Meestal 09:00 tot 17:30. Het precieze programma volgt.</td></tr>
</table>`);
  }

  blokken += blok_(meer ? "Wat we van jullie hebben ontvangen" : "Wat we hebben ontvangen",
    d.kinderen.map(k => `<div style="font-size:15px;font-weight:bold;color:${MAIL_KLEUR.inkt};margin:6px 0 4px">${esc_(k.voornaam)} ${esc_(k.achternaam)}</div><table role="presentation" cellpadding="0" cellspacing="0">${kindRegels_(k)}</table>`).join("") +
    `<div style="font-size:13px;color:${MAIL_KLEUR.grijs};margin-top:10px">Allergieën, medicijnen en bijzonderheden zetten we om privacyredenen niet in deze mail. Klopt er iets niet? Antwoord dan op deze mail.</div>`);

  if (!wl) {
    blokken += blok_("Betalen",
      p(`Het totaal is <b>€${d.kinderen.length * s.prijs}</b> (${d.kinderen.length} × €${s.prijs}). Het rekeningnummer en hoe je betaalt, sturen we je later in een aparte mail.`).replace("margin:0 0 12px", "margin:0"),
      MAIL_KLEUR.goudZacht);
    if (appLink) {
      blokken += blok_("Doe mee in de groepsapp",
        p(`Tijdens de voorbereiding en de week sturen we alle berichten via onze WhatsApp-groep voor ouders. Alleen de leiding stuurt berichten in deze groep.`) +
        knop_("Naar de groepsapp", esc_(appLink), "#1E8E4E"));
    }
    blokken += blok_("Wat kun je verwachten?",
      p(`Het programma van 2027 en wat je kind mee moet nemen, zetten we later op de website. En het thema van dit jaar? Dat blijft geheim tot maandagochtend!`).replace("margin:0 0 12px", "margin:0"));
  }

  const html = `<!DOCTYPE html><html><body style="margin:0;padding:0;background:#EEF2F1">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#EEF2F1"><tr><td align="center" style="padding:24px 12px">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;background:#ffffff;border-radius:14px;overflow:hidden;font-family:'Open Sans',Arial,Helvetica,sans-serif">
<tr><td style="background:${MAIL_KLEUR.groen};padding:26px 28px 22px">
<div style="font-size:13px;letter-spacing:1px;color:#FFD48A;font-weight:bold">TENNISWEEK HORST 2027</div>
<div style="font-size:26px;line-height:1.25;color:#ffffff;font-weight:bold;margin-top:6px">${kop}</div>
</td></tr>
<tr><td style="height:6px;background:${MAIL_KLEUR.oranje};font-size:0;line-height:0">&nbsp;</td></tr>
<tr><td style="padding:24px 28px 8px">${intro}</td></tr>
${blokken}
<tr><td style="padding:4px 28px 24px">
${p(`Iets wijzigen of een vraag? Antwoord gewoon op deze mail of bel ons op 06 15 09 59 41.`)}
${knop_("Naar de website", SITE_URL, MAIL_KLEUR.oranje, MAIL_KLEUR.inkt)}${knop_("Volg ons op Instagram", INSTA_URL, MAIL_KLEUR.groen)}
${p(`<br>Sportieve groet,<br><b>De Tennisweekleiding</b>`)}
</td></tr>
<tr><td style="background:${MAIL_KLEUR.vlak};padding:16px 28px;font-size:12px;line-height:1.5;color:${MAIL_KLEUR.grijs}">
Tennisweek Horst · tennis- en padelvereniging HTC Horst · Kasteellaan 4, 5961 BW Horst · tennisweekhorst@gmail.com<br>
Liever geen berichten meer van de Tennisweekleiding? Antwoord op deze mail met 'afmelden', dan halen we je gegevens weg.
</td></tr>
</table></td></tr></table></body></html>`;

  return { html: html, tekst: mailTekst_(html) };
}

function mailTekst_(html) {
  return String(html)
    .replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div|tr|h\d)>/gi, "\n").replace(/<\/td>/gi, "  ")
    .replace(/<a [^>]*href="([^"]+)"[^>]*>([^<]*)<\/a>/gi, "$2: $1")
    .replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
    .replace(/[ \t]+\n/g, "\n").replace(/\n[ \t]+/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
}


/* ===== Aandachtspunten van de leiding (actie "punten", "punt_opslaan", "punt_verwijderen") =====
 * Staan in de tab "Aandachtspunten" van deze sheet, zodat je ze daar ook kunt lezen. */
const PUNT_GEBIEDEN = ["Geld", "Inschrijvingen", "Week", "Ouders", "Evaluatie", "Algemeen"];
// Evaluatie 2026: uit het evaluatiedocument, de terugblik van ouders en het geld (eenmalig toegevoegd)
const PUNT_EVALUATIE = ["Max 50 kinderen: eerst 4 weken alleen leden", "Stickers", "Eigen rekening voor de Tennisweek", "Megafoon of microfoon", "Fruit houden", "Geen Sanka meer", "Donderdagavond ook banen bezetten", "Geen film meer", "Soraja meenemen", "Ophalen overzichtelijker voor ouders", "Vervoer naar uitjes beter regelen", "Kleinere groepen met vaste leiding", "Bonnen meteen scannen", "Beginsaldo noteren bij de start"];
const PUNT_START = [
  ["Huidig saldo invullen", "Geld"], ["Datum HTC-bijdrage checken", "Geld"], ["5 nabetalers checken", "Geld"],
  ["Bon Gossimijne (€ 221,50): wel of niet?", "Geld"], ["Clubrekening: wanneer betaald?", "Geld"],
  ["Leiding terugbetalen", "Geld"], ["Bonnen op Controleren nalopen", "Geld"]];
function puntenBlad_() {
  const nieuw = !SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Aandachtspunten");
  const sh = blad_("Aandachtspunten", ["id", "punt", "gebied", "klaar", "gemaakt op", "klaar op"]);
  if (nieuw) PUNT_START.forEach(([t, g], i) => sh.appendRow(["p" + (Date.now() + i), t, g, false, new Date(), ""]));
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("PUNT_EVAL_2026")) {
    const t0 = Date.now(), nu = new Date();
    sh.getRange(sh.getLastRow() + 1, 1, PUNT_EVALUATIE.length, 6).setValues(PUNT_EVALUATIE.map((t, i) => ["e" + (t0 + i), t, "Evaluatie", false, nu, ""]));
    props.setProperty("PUNT_EVAL_2026", "ja");
  }
  return sh;
}
function leesPunten_() {
  const r = puntenBlad_().getDataRange().getValues(); r.shift();
  return r.filter(x => x[0]).map(x => ({ id: String(x[0]), tekst: String(x[1]), gebied: String(x[2] || "Algemeen"), klaar: x[3] === true || /^(true|ja)$/i.test(String(x[3])),
    gemaakt: x[4] instanceof Date ? x[4].toISOString() : "", klaarOp: x[5] instanceof Date ? x[5].toISOString() : "" }));
}
function puntOpslaan_(p) {
  p = p || {};
  const tekst = tekst_(p.tekst, 140), gebied = PUNT_GEBIEDEN.indexOf(p.gebied) >= 0 ? p.gebied : "Algemeen", klaar = !!p.klaar;
  const sh = puntenBlad_(), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(x => String(x[0]));
  const i = p.id ? ids.indexOf(String(p.id)) : -1;
  if (i > 0) {
    const oud = sh.getRange(i + 1, 4).getValue() === true;
    sh.getRange(i + 1, 2, 1, 3).setValues([[veilig_(tekst || sh.getRange(i + 1, 2).getValue()), gebied, klaar]]);
    if (klaar !== oud) sh.getRange(i + 1, 6).setValue(klaar ? new Date() : "");
  } else if (tekst) sh.appendRow(["p" + Date.now(), veilig_(tekst), gebied, klaar, new Date(), ""]);
  return leesPunten_();
}
function puntVerwijderen_(id) {
  const sh = puntenBlad_(), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(x => String(x[0]));
  const i = ids.indexOf(String(id));
  if (i > 0) sh.deleteRow(i + 1);
  return leesPunten_();
}

/* ===== Dashboard voor de leiding (actie "dashboard") =====
 * Leest live uit de Drive-bestanden van de Tennisweek. Geeft alleen totalen terug:
 * geen namen van kinderen, geen telefoonnummers, geen rekeningnummers. */
const DASH_BRONNEN = {
  fin: { 2026: "1g2z8xZNfSnGZrwGG6aQR5o_hgG2fRe8DqxACxQY0q1o", 2027: "1vQBEvLW8zkSIW9P8SWCytXodiAsVP8piFPQ2ukTsDLI" },
  terugblik: { 2026: "1GiBTOjR7ivfhtWqA4UZH3S8eeyGF9YoyVV12QdRv3SQ" },
  aanmelddata: {
    2025: { id: "1qS56nUE1ewID1CUtAKnSDKt13zIdLbdyFH5NPVVsv-I", blad: "2025", kolom: 2, nummerKolom: 1 },
    2026: { id: "1OVR8FFxqGocSC6mN0FZVwYeL0sdpOxnt8fFhnrGbXjc", blad: "Aanmeldingen 2026", kolom: 1 },
  },
};

function dashboard_() {
  const uit = { bijgewerkt: new Date().toISOString(), financien: {}, terugblik: {}, curve: {}, fouten: [] };
  Object.keys(DASH_BRONNEN.fin).forEach(j => {
    try { uit.financien[j] = dashFinancien_(SpreadsheetApp.openById(DASH_BRONNEN.fin[j])); }
    catch (e) { uit.fouten.push("Financieel overzicht " + j); }
  });
  Object.keys(DASH_BRONNEN.terugblik).forEach(j => {
    try { uit.terugblik[j] = dashTerugblik_(SpreadsheetApp.openById(DASH_BRONNEN.terugblik[j]).getSheets()[0]); }
    catch (e) { uit.fouten.push("Terugblik " + j); }
  });
  Object.keys(DASH_BRONNEN.aanmelddata).forEach(j => {
    const b = DASH_BRONNEN.aanmelddata[j];
    try { uit.curve[j] = dashCurve_(SpreadsheetApp.openById(b.id).getSheetByName(b.blad), b, Number(j)); }
    catch (e) { uit.fouten.push("Aanmeldingen " + j); }
  });
  uit.bestanden = DASH_BESTANDEN;
  uit.scanUrl = PropertiesService.getScriptProperties().getProperty("SCAN_URL") || "";
  try { uit.punten = leesPunten_(); } catch (e) { uit.fouten.push("Aandachtspunten"); }
  return uit;
}

// Snelkoppelingen naar de verspreide Drive-bestanden (alleen zichtbaar na inloggen)
const DASH_SHEET = id => "https://docs.google.com/spreadsheets/d/" + id + "/edit";
const DASH_MAP = id => "https://drive.google.com/drive/folders/" + id;
const DASH_DOC = id => "https://docs.google.com/document/d/" + id + "/edit";
const DASH_FILE = id => "https://drive.google.com/file/d/" + id + "/view";
const DASH_FORM = id => "https://docs.google.com/forms/d/" + id + "/edit";
const DASH_BESTANDEN = [
  { groep: "Inschrijvingen", items: [
    ["Aanmeldingen 2027", DASH_SHEET("1N_yCQChscyFEGmsAycZAInXqNB752QCckxUCZR48b8c")],
    ["Deelnemers 2026", DASH_SHEET("1OVR8FFxqGocSC6mN0FZVwYeL0sdpOxnt8fFhnrGbXjc")],
    ["Tennisweek 2025", DASH_SHEET("1qS56nUE1ewID1CUtAKnSDKt13zIdLbdyFH5NPVVsv-I")],
    ["Rijden naar uitjes", DASH_SHEET("1OCtlxh9uwJDtqrnrXftaJyQX6MOp5hyop6YyV-mVL4w")] ] },
  { groep: "Geld", items: [
    ["Financieel overzicht 2027", DASH_SHEET("1vQBEvLW8zkSIW9P8SWCytXodiAsVP8piFPQ2ukTsDLI")],
    ["Bonnetjes 2027 (map)", DASH_MAP("1IBznc9ZH0UgAMjyflOD-A-fPmvSUc4PJ")],
    ["Financieel overzicht 2026 (compleet)", DASH_SHEET("1g2z8xZNfSnGZrwGG6aQR5o_hgG2fRe8DqxACxQY0q1o")],
    ["Financieel overzicht 2026 (oud)", DASH_SHEET("1uSYR9YmsKg3CR1TcPaf5UnId2x61AEXfkWxuq-efnvs")],
    ["Bonnen en afschriften 2026 (map)", DASH_MAP("1sxGSP8vXxlAxLTvcJhEBkUkLksw6aZgw")],
    ["Begroting 2026 (Excel)", DASH_FILE("1YGqFmtleSDd5lTmouMDs2LD8a06Qah6W")] ] },
  { groep: "Terugblik", items: [
    ["Terugblik 2026: antwoorden", DASH_SHEET("1GiBTOjR7ivfhtWqA4UZH3S8eeyGF9YoyVV12QdRv3SQ")],
    ["Terugblik 2026: formulier", DASH_FORM("1abHeOq3YITsKTXXgEXl-n0PvAVJXukyR2gOsWokHzCU")],
    ["Evaluatie 2026", DASH_DOC("1gpPPh_Vih7AyGGdP1u4e2AbONY-36lf8J6X-_290ZXQ")] ] },
  { groep: "Week zelf", items: [
    ["Programma 2026", DASH_FILE("1TEomZL-zi_nDNaj5HGT7UhVaXjfn4r45")],
    ["Boodschappenlijstje", DASH_FILE("1C_eaoD6uoA_IqleLDiX1IecygiO9bmyK")],
    ["Eigen risico verklaring", DASH_DOC("1-FXgTdSiE1IQL8sHCnYohg6oZO6F2NTpW2vuRcM9ohw")] ] },
  { groep: "Foto's", items: [
    ["Foto's 2026", DASH_MAP("1_IV8bFYhTZ9uhrLBH0VO3H1mjtej5v6W")],
    ["Foto's 2025", DASH_MAP("1SAJhJn_i_OtYdtKAtxqFWeCvCdm2aDLl")],
    ["Foto's 2024", DASH_MAP("1CWPepG-tnCTM9sgs6W3MkmQwTzIfQUdy")],
    ["Map Tennisweek", DASH_MAP("1xryD_r6zaVg4jJxnbQHU5PD4LGu39jru")] ] },
];

const dashGetal_ = v => typeof v === "number" ? v : (Number(String(v).replace(/[^\d,-]/g, "").replace(",", ".")) || 0);
const dashRond_ = n => Math.round(n * 100) / 100;

function dashFinancien_(ss) {
  const ov = ss.getSheetByName("Overzicht").getRange("A1:D90").getValues();
  const zoek = naam => ov.find(r => String(r[0]).trim().toLowerCase() === naam.toLowerCase());
  const paar = naam => { const r = zoek(naam); return r ? { begroot: dashRond_(dashGetal_(r[1])), echt: dashRond_(dashGetal_(r[2])) } : null; };
  const onderdelen = ["algemeen", "maandag", "dinsdag", "woensdag", "donderdag", "vrijdag"]
    .map(d => Object.assign({ naam: d.charAt(0).toUpperCase() + d.slice(1) }, paar("Subtotaal " + d) || { begroot: 0, echt: 0 }));
  // Blok "Nog overmaken aan leiding": alleen naam en bedrag, nooit het rekeningnummer
  const leiding = [];
  const start = ov.findIndex(r => /^(nog overmaken|wie krijgt)/i.test(String(r[0]).trim()));
  if (start >= 0) {
    for (let i = start + 1; i < ov.length; i++) {
      const naam = String(ov[i][0]).trim();
      if (/^totaal$/i.test(naam) || /^aantal regels/i.test(naam)) break;
      if (!naam || /^naam$/i.test(naam)) continue;
      const v = ov[i][1];
      if (typeof v === "number" || /\d/.test(String(v)) || String(v).trim() === "-") leiding.push({ naam, bedrag: dashRond_(dashGetal_(v)) });
    }
  }
  // Tab Bonnen: aantallen en wie wat heeft voorgeschoten
  const bon = ss.getSheetByName("Bonnen").getDataRange().getValues(), kop = bon.shift().map(k => String(k).trim());
  const k = n => kop.indexOf(n);
  const regels = bon.filter(r => String(r[k("Bedrag")]).trim() !== "" && !/niet meetellen/i.test(String(r[k("Status")])));
  const inkomst = /^(inschrijfgeld|bijdrage htc|over vorig jaar)$/i;
  const uitgaven = regels.filter(r => !inkomst.test(String(r[k("Post")]).trim()));
  const perPersoon = {};
  uitgaven.forEach(r => {
    const p = String(r[k("Betaald door")]).trim() || "Onbekend";
    const o = perPersoon[p] || (perPersoon[p] = { naam: p, bonnen: 0, totaal: 0 });
    o.bonnen++; o.totaal = dashRond_(o.totaal + dashGetal_(r[k("Bedrag")]));
  });
  // Losse posten (geen kopjes of subtotalen) met begroot en echt
  const posten = [];
  let groep = "";
  ov.slice(ov.findIndex(r => String(r[0]).trim() === "Post") + 1).forEach(r => {
    const naam = String(r[0]), t = naam.trim();
    if (!t) return;
    if (/^(subtotaal|totaal|resultaat)/i.test(t)) return;
    if (/^(nog overmaken|wie krijgt|controle|aantal regels)/i.test(t)) { groep = "stop"; return; }
    if (groep === "stop") return;
    if (!/^\s/.test(naam) && String(r[1]).trim() === "" && String(r[2]).trim() === "") { groep = t; return; }
    posten.push({ groep, naam: t, begroot: dashRond_(dashGetal_(r[1])), echt: dashRond_(dashGetal_(r[2])) });
  });
  return {
    posten,
    inkomsten: paar("Subtotaal inkomsten"), uitgaven: paar("Totaal uitgaven"), resultaat: paar("RESULTAAT (inkomsten - uitgaven)"),
    onderdelen, leiding,
    bonnen: uitgaven.length,
    teControleren: regels.filter(r => /controleren/i.test(String(r[k("Status")]))).length,
    perPersoon: Object.keys(perPersoon).map(p => perPersoon[p]).sort((a, b) => b.totaal - a.totaal),
    pot: dashPot_(ss),
  };
}

// Tab "Stand van de pot": bank, nog te betalen, verwachte pot en winst van de week
function dashPot_(ss) {
  const sh = ss.getSheetByName("Stand van de pot");
  if (!sh) return null;
  const r = sh.getRange("A1:D80").getValues();
  const rij = naam => r.find(x => String(x[0]).trim().toLowerCase() === naam.toLowerCase());
  const g = naam => { const x = rij(naam); return x && String(x[1]).trim() !== "" ? dashRond_(dashGetal_(x[1])) : null; };
  const t = naam => { const x = rij(naam); return x ? String(x[1]).trim() : ""; };
  const i0 = r.findIndex(x => String(x[0]).trim() === "Uitgaven per betaler");
  const betalers = [];
  for (let i = i0 + 1; i0 >= 0 && i < r.length; i++) {
    const n = String(r[i][0]).trim();
    if (!n || /^totaal/i.test(n)) break;
    betalers.push({ naam: n, bedrag: dashRond_(dashGetal_(r[i][1])), af: /^ja$/i.test(String(r[i][2]).trim()) });
  }
  const p0 = r.findIndex(x => String(x[0]).trim() === "Open punten");
  const open = p0 < 0 ? [] : r.slice(p0 + 1).map(x => String(x[0]).trim()).filter(Boolean);
  return {
    beginsaldo: g("Beginsaldo 02-07"), bij: g("Bijgeschreven"), af: g("Afgeschreven"),
    eindsaldo: g("Eindsaldo volgens afschrift"), controle: g("Controle (moet 0 zijn)"),
    betalers, uitgaven: g("Totaal uitgaven"), nogAf: g("Nog van de rekening af na 25-07"),
    htcInBegin: t("Stond de HTC-bijdrage al in het beginsaldo?"), htc: g("HTC-bijdrage"),
    nagekomenKinderen: g("Kinderen die later nog betaald hebben"), nagekomen: g("Nagekomen inschrijfgeld"),
    nogBij: g("Inkomsten na 25-07 totaal"), verwacht: g("Verwachte stand als alles betaald is"),
    huidig: g("Huidig saldo op de rekening"), verschil: g("Verschil (huidig min verwacht)"),
    inschrijfgeld: g("Inschrijfgeld"), winst: g("Winst van de week 2026"),
    oudResultaat: g("Resultaat in tab Overzicht"), overVorigJaar: g("Over vorig jaar volgens tab Overzicht"),
    open,
  };
}

function dashTerugblik_(sh) {
  const rijen = sh.getDataRange().getValues(), kop = rijen.shift().map(k => String(k));
  const kol = t => kop.findIndex(k => k.indexOf(t) >= 0);
  const cijfers = rijen.map(r => Number(r[kol("cijfer")])).filter(n => n > 0);
  const leukste = {};
  rijen.forEach(r => String(r[kol("leukste")]).split(",").map(s => s.trim()).filter(Boolean).forEach(s => leukste[s] = (leukste[s] || 0) + 1));
  const communicatie = kop.map((k, i) => ({ k, i })).filter(o => /\[.+\]/.test(o.k)).map(o => {
    const t = { onderwerp: o.k.match(/\[(.+)\]/)[1], Top: 0, Prima: 0, "Kan beter": 0 };
    rijen.forEach(r => { const v = String(r[o.i]).trim(); if (v in t) t[v]++; });
    return t;
  });
  return {
    reacties: rijen.length,
    gemiddeld: cijfers.length ? Math.round(cijfers.reduce((a, b) => a + b, 0) / cijfers.length * 10) / 10 : null,
    terug: rijen.filter(r => /^ja/i.test(String(r[kol("weer bij")]))).length,
    leukste: Object.keys(leukste).map(n => ({ naam: n, aantal: leukste[n] })).sort((a, b) => b.aantal - a.aantal),
    communicatie,
  };
}

// Alleen de datums van aanmelden (dag van het jaar), geen namen
function dashCurve_(sh, b, jaar) {
  const w = sh.getDataRange().getValues().slice(1);
  return w.filter(r => r[b.kolom - 1] instanceof Date && r[b.kolom - 1].getFullYear() === jaar && (!b.nummerKolom || String(r[b.nummerKolom - 1]).trim() !== ""))
    .map(r => Math.floor((r[b.kolom - 1] - new Date(jaar, 0, 1)) / 864e5) + 1).sort((a, b) => a - b);
}
