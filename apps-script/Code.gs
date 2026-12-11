// Lotte's oefenbundel: aanmelden en voortgang bewaren in deze spreadsheet.
// Implementeren als web-app: Uitvoeren als "Ik", Toegang "Iedereen".
// Gebruikers beheer je via het menu "Oefenbundel" bovenaan de spreadsheet.
// Wachtwoorden worden nooit leesbaar bewaard: alleen een gezouten hash (SHA-256, 3000 rondes).

const STUK = 40000;                 // max. tekens per cel (een cel kan 50 000 aan)
const RONDES = 3000;                // aantal hash-rondes
const SESSIE_DAGEN = 180;           // zo lang blijft iemand aangemeld op een toestel
const MAX_FOUT = 5;                 // na 5 foute pogingen ...
const WACHT_MIN = 15;               // ... 15 minuten wachten

/* ---------------- web-app ---------------- */

function doGet(e) {
  const s = sessie(e);
  if (!s) return json({ ok: false, fout: 'sessie' });
  return json({ ok: true, naam: s.naam, rol: s.rol, data: lees(s.leerling) });
}

function doPost(e) {
  let invoer;
  try { invoer = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, fout: 'ongeldig' }); }
  if (!invoer || typeof invoer !== 'object') return json({ ok: false, fout: 'ongeldig' });
  if (invoer.actie === 'aanmelden') return aanmelden(invoer.naam, invoer.wachtwoord);
  const s = sessie(e);
  if (!s) return json({ ok: false, fout: 'sessie' });
  if (invoer.actie === 'afmelden') { props().deleteProperty('sessie_' + e.parameter.t); return json({ ok: true }); }
  if (!s.leerling) return json({ ok: false, fout: 'geen leerling' });
  // een meekijker mag alleen de instellingen veranderen (niveau, geschrapte leerstof, alles wissen), nooit toetsen toevoegen
  if (s.rol !== 'leerling') {
    const st = invoer.stamp || {};
    invoer = { att: [], off: invoer.off, lvl: invoer.lvl, stamp: { off: +st.off || 0, lvl: +st.lvl || 0, wipe: +st.wipe || 0 } };
  }
  const slot = LockService.getScriptLock();
  slot.waitLock(20000);
  try {
    const nieuw = samenvoegen(lees(s.leerling) || leeg(), invoer);
    schrijf(s.leerling, nieuw);
    overzicht(s.leerling, nieuw);
    return json({ ok: true, naam: s.naam, rol: s.rol, data: nieuw });
  } finally {
    slot.releaseLock();
  }
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function props() { return PropertiesService.getScriptProperties(); }
function schoon(naam) { return String(naam || '').trim().toLowerCase(); }

/* ---------------- aanmelden ---------------- */

function hash(zout, wachtwoord) {
  const D = Utilities.DigestAlgorithm.SHA_256, C = Utilities.Charset.UTF_8;
  const z = Utilities.newBlob(zout).getBytes();
  let h = Utilities.computeDigest(D, zout + '|' + wachtwoord, C);
  for (let i = 0; i < RONDES; i++) h = Utilities.computeDigest(D, h.concat(z));
  return Utilities.base64Encode(h);
}

function gebruiker(naam) {
  const v = props().getProperty('gebruiker_' + schoon(naam));
  return v ? JSON.parse(v) : null;
}

function aanmelden(naam, wachtwoord) {
  naam = schoon(naam);
  if (!naam || typeof wachtwoord !== 'string' || !wachtwoord) return json({ ok: false, fout: 'leeg' });
  const cache = CacheService.getScriptCache(), sleutel = 'fout_' + naam;
  const fouten = +(cache.get(sleutel) || 0);
  if (fouten >= MAX_FOUT) return json({ ok: false, fout: 'wacht', minuten: WACHT_MIN });
  const g = gebruiker(naam);
  if (!g || hash(g.zout, wachtwoord) !== g.hash) {
    cache.put(sleutel, String(fouten + 1), WACHT_MIN * 60);
    return json({ ok: false, fout: 'fout' });
  }
  cache.remove(sleutel);
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props().setProperty('sessie_' + token, JSON.stringify({ naam: naam, verloopt: Date.now() + SESSIE_DAGEN * 86400000 }));
  return json({ ok: true, token: token, naam: naam, rol: g.rol });
}

function sessie(e) {
  const t = e && e.parameter && e.parameter.t;
  if (!t || !/^[a-f0-9]{64}$/.test(t)) return null;
  const v = props().getProperty('sessie_' + t);
  if (!v) return null;
  const s = JSON.parse(v);
  if (s.verloopt < Date.now()) { props().deleteProperty('sessie_' + t); return null; }
  const g = gebruiker(s.naam);
  if (!g) return null;
  return { naam: s.naam, rol: g.rol, leerling: g.rol === 'leerling' ? s.naam : g.volgt };
}

/* ---------------- menu in de spreadsheet ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Oefenbundel')
    .addItem('Gebruiker toevoegen of wachtwoord wijzigen', 'menuGebruiker')
    .addItem('Gebruiker verwijderen', 'menuVerwijder')
    .addItem('Overal afmelden', 'menuAfmelden')
    .addItem('Gebruikers bekijken', 'menuLijst')
    .addToUi();
}

function vraag(ui, tekst) {
  const r = ui.prompt('Oefenbundel', tekst, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? r.getResponseText().trim() : null;
}

function menuGebruiker() {
  const ui = SpreadsheetApp.getUi();
  const naam = schoon(vraag(ui, 'Gebruikersnaam (bv. lotte of philippe):'));
  if (!naam) return;
  if (!/^[a-z0-9._-]{2,30}$/.test(naam)) { ui.alert('Gebruik alleen kleine letters, cijfers, punt, - of _ (2 tot 30 tekens).'); return; }
  const ww = vraag(ui, 'Wachtwoord voor ' + naam + ' (minstens 6 tekens):');
  if (ww === null) return;
  if (ww.length < 6) { ui.alert('Het wachtwoord moet minstens 6 tekens hebben.'); return; }
  const soort = vraag(ui, 'Typ 1 als ' + naam + ' zelf oefent (leerling), of 2 als ' + naam + ' alleen meekijkt:');
  if (soort !== '1' && soort !== '2') return;
  let volgt = '';
  if (soort === '2') {
    volgt = schoon(vraag(ui, 'Bij welke leerling kijkt ' + naam + ' mee? (gebruikersnaam, bv. lotte)'));
    if (!volgt) return;
  }
  const zout = Utilities.getUuid();
  props().setProperty('gebruiker_' + naam, JSON.stringify({ zout: zout, hash: hash(zout, ww), rol: soort === '1' ? 'leerling' : 'kijker', volgt: volgt }));
  ui.alert('Klaar: ' + naam + (soort === '1' ? ' (leerling)' : ' (kijkt mee bij ' + volgt + ')') + '. Het wachtwoord is alleen als hash bewaard.');
}

function menuVerwijder() {
  const ui = SpreadsheetApp.getUi();
  const naam = schoon(vraag(ui, 'Welke gebruiker verwijderen?'));
  if (!naam || !gebruiker(naam)) return;
  props().deleteProperty('gebruiker_' + naam);
  ui.alert(naam + ' is verwijderd. De bewaarde toetsen blijven in de spreadsheet staan.');
}

function menuAfmelden() {
  const p = props(), alles = p.getProperties();
  Object.keys(alles).forEach(k => { if (k.indexOf('sessie_') === 0) p.deleteProperty(k); });
  SpreadsheetApp.getUi().alert('Iedereen is afgemeld. Op elk toestel moet men opnieuw aanmelden.');
}

function menuLijst() {
  const alles = props().getProperties(), lijst = [];
  Object.keys(alles).forEach(k => {
    if (k.indexOf('gebruiker_') !== 0) return;
    const g = JSON.parse(alles[k]);
    lijst.push(k.slice(10) + (g.rol === 'leerling' ? ' (leerling)' : ' (kijkt mee bij ' + g.volgt + ')'));
  });
  SpreadsheetApp.getUi().alert(lijst.length ? lijst.join('\n') : 'Nog geen gebruikers.');
}

/* ---------------- opslag ---------------- */

function leeg() { return { att: [], off: [], lvl: 3, stamp: { off: 0, lvl: 0, wipe: 0 } }; }

function blad(naam) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(naam) || ss.insertSheet(naam);
}

function lees(leerling) {
  if (!leerling) return null;
  const sh = blad('opslag ' + leerling);
  const n = sh.getLastRow();
  if (!n) return null;
  const tekst = sh.getRange(1, 1, n, 1).getValues().map(r => String(r[0]).replace(/^~/, '')).join('');
  try { return JSON.parse(tekst); } catch (err) { return null; }
}

function schrijf(leerling, data) {
  const sh = blad('opslag ' + leerling);
  const t = JSON.stringify(data);
  const rijen = [];
  // elk stuk begint met ~ zodat Sheets het nooit als formule of getal leest
  for (let i = 0; i < t.length; i += STUK) rijen.push(['~' + t.slice(i, i + STUK)]);
  sh.clearContents();
  const r = sh.getRange(1, 1, rijen.length, 1);
  r.setNumberFormat('@');
  r.setValues(rijen);
}

function samenvoegen(cur, inv) {
  const out = leeg();
  const cs = cur.stamp || {}, is = inv.stamp || {};
  ['off', 'lvl', 'wipe'].forEach(f => { out.stamp[f] = Math.max(+cs[f] || 0, +is[f] || 0); });
  // geschrapte leerstof en niveau: de jongste wijziging wint
  const bronOff = (+is.off || 0) > (+cs.off || 0) ? inv : cur;
  out.off = (Array.isArray(bronOff.off) ? bronOff.off : []).filter(x => typeof x === 'string' && x.length <= 20).slice(0, 200);
  const bronLvl = (+is.lvl || 0) > (+cs.lvl || 0) ? inv : cur;
  const lvl = parseInt(bronLvl.lvl, 10);
  out.lvl = lvl >= 1 && lvl <= 5 ? lvl : 3;
  // gemaakte toetsen: alles samen, zonder dubbels, behalve wat vóór "alles wissen" gemaakt is
  const wis = out.stamp.wipe ? new Date(out.stamp.wipe).toISOString() : '';
  const per = {};
  [cur, inv].forEach(b => (Array.isArray(b.att) ? b.att : []).forEach(a => {
    if (!a || typeof a.id !== 'string' || !Array.isArray(a.items)) return;
    const t = typeof a.tijd === 'string' ? a.tijd : '';
    if (wis && t <= wis) return;
    if (!per[a.id]) per[a.id] = a;
  }));
  out.att = Object.keys(per).map(k => per[k]).sort((a, b) => (a.tijd < b.tijd ? -1 : 1)).slice(-400);
  return out;
}

// leesbaar overzicht voor Philippe
function overzicht(leerling, data) {
  const sh = blad('Toetsen ' + leerling);
  const rijen = [['Datum', 'Toets', 'Score', 'Max', '%']];
  data.att.slice().reverse().forEach(a => {
    const max = +a.max || 0, sc = +a.score || 0;
    rijen.push([a.datum || a.tijd, a.titel || a.toets, sc, max, max ? Math.round(sc / max * 1000) / 10 : '']);
  });
  sh.clearContents();
  sh.getRange(1, 1, rijen.length, 5).setValues(rijen);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold');
  sh.setFrozenRows(1);
}
