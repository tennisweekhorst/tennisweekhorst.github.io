/**
 * Bonnetje scannen – Tennisweek 2027
 * ----------------------------------
 * Web-app voor de leiding: foto van de bon + keuzes → regel in tab Bonnen
 * van "Financieel overzicht tennisweek 2027", foto in map "Bonnetjes 2027".
 * De pagina zelf staat in Index.html.
 */

const SHEET_ID   = '1vQBEvLW8zkSIW9P8SWCytXodiAsVP8piFPQ2ukTsDLI'; // Financieel overzicht tennisweek 2027
const MAP_BONNEN = '1IBznc9ZH0UgAMjyflOD-A-fPmvSUc4PJ';            // Bonnetjes 2027
const PAS = ['Clubpas', 'Clubrekening', 'PLUS-pas'];                 // hoeft niemand iets terug
const DAGEN = ['Algemeen', 'Maandag', 'Dinsdag', 'Woensdag', 'Donderdag', 'Vrijdag', 'Zaterdag', 'Zondag'];


function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Bonnetje scannen – Tennisweek 2027')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Namen uit tab Lijsten, posten per dag uit tab Overzicht (zelfde volgorde als het overzicht). */
function getConfig() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const lijsten = ss.getSheetByName('Lijsten');
  const n = Math.max(lijsten.getLastRow() - 1, 1);
  const alle = lijsten.getRange(2, 3, n).getValues().map(r => String(r[0]).trim()).filter(x => x && x !== 'Onbekend');
  const namen = alle.filter(x => !PAS.includes(x)).concat(alle.filter(x => PAS.includes(x)));
  // officiele postnamen (die gebruiken de formules in Overzicht)
  const lijstPosten = lijsten.getRange(2, 1, n).getValues().map(r => String(r[0]).trim()).filter(String);
  const officieel = t => lijstPosten.find(p => p === t) || lijstPosten.find(p => p.startsWith(t)) || t;

  const kolomA = ss.getSheetByName('Overzicht').getRange('A1:A200').getValues().map(r => String(r[0]));
  const groepen = [];
  let huidig = null;
  for (const cel of kolomA) {
    const t = cel.trim();
    if (!t) continue;
    if (/^totaal uitgaven/i.test(t)) break;
    if (DAGEN.includes(t)) { huidig = { dag: t, posten: [] }; groepen.push(huidig); continue; }
    if (/^(inkomsten|subtotaal)/i.test(t)) { if (/^inkomsten/i.test(t)) huidig = null; continue; }
    if (huidig && /^\s/.test(cel)) huidig.posten.push(officieel(t));
  }
  return { namen, groepen: groepen.filter(g => g.posten.length) };
}

/** Slaat één bon op. b = {wie, datum, winkel, wat, bedrag, post, opm, fotos:[dataURL]} */
function saveBon(b) {
  const bedrag = Number(b.bedrag);
  if (!b.wie || !b.post || !(bedrag > 0)) throw new Error('wie, post of bedrag ontbreekt');
  const datum = b.datum ? new Date(b.datum + 'T12:00:00') : new Date();
  const naam = Utilities.formatDate(datum, 'Europe/Amsterdam', 'yyyy-MM-dd') + ' ' + (b.winkel || 'bon') +
               ' €' + bedrag.toFixed(2).replace('.', ',') + ' ' + b.wie;

  const map = DriveApp.getFolderById(MAP_BONNEN);
  const links = (b.fotos || []).slice(0, 5).map((url, i, all) => {
    const m = String(url).match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
    if (!m) return null;
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], naam + (all.length > 1 ? ' (' + (i + 1) + ')' : '') + '.jpg');
    return map.createFile(blob).getUrl();
  }).filter(Boolean);

  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Bonnen');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rij = sh.getLastRow() + 1;
    const nr = rij - 1;
    sh.getRange(rij, 1, 1, 9).setValues([[
      nr, datum, b.wat || '', b.winkel || '', bedrag, b.post, b.wie,
      PAS.includes(b.wie) ? '' : 'nee',
      links.length ? 'Controleren' : 'Geen bon'
    ]]);
    sh.getRange(rij, 2).setNumberFormat('dd-mm-yyyy');
    sh.getRange(rij, 5).setNumberFormat('€ #,##0.00');
    if (links.length) sh.getRange(rij, 10).setFormula('=HYPERLINK("' + links[0] + '","Bon bekijken")');
    const opm = [b.opm, links.length > 1 ? (links.length - 1) + ' extra foto(s) in map' : ''].filter(String).join(' · ');
    if (opm) sh.getRange(rij, 11).setValue(opm);
    return { nr };
  } finally {
    lock.releaseLock();
  }
}

/** De bonnen van één persoon, nieuwste eerst. */
function mijnBonnen(wie) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Bonnen');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues()
    .filter(r => r[6] === wie && r[0] !== '')
    .map(r => ({
      nr: r[0],
      datum: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Europe/Amsterdam', 'yyyy-MM-dd') : String(r[1]),
      wat: r[2], winkel: r[3], bedrag: Number(r[4]) || 0, post: r[5], wie: r[6],
      overgemaakt: r[7], status: r[8]
    }))
    .reverse();
}

/** Eenmalig: haalt de trigger van het oude Google Formulier weg. */
function verwijderOudeTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
}

/** Test: toont namen en posten in het logboek. */
function testConfig() {
  Logger.log(JSON.stringify(getConfig()));
}
