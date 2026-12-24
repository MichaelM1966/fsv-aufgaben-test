// Anmeldung mit dem Vereinskonto, danach liest und schreibt die Seite direkt in der Liste.
// Die Kennungen hier sind nicht geheim: Ohne Anmeldung und Rechte an der Liste geben sie nichts frei.
const EINTRAG = {
  clientId: '571ba8e4-a5b2-4370-84dd-b7231ebbc30e',
  mandant: '2c0a42be-d94b-4253-9743-d5a6f4443e68',
  liste: 'https://graph.microsoft.com/v1.0/sites/fsvzoebingen.sharepoint.com,54b6090b-0efe-402e-9fbd-597e4fbb75d5,5102a63d-0c83-4ad2-84fc-7726cc812787/lists/4baf60f5-dbda-4fcc-9688-c7c13c7f0e4d',
};
EINTRAG.sitzungen = EINTRAG.liste.replace(/[^/]+$/, '71dac0ce-e499-48f6-85d1-be71a8595e71');
const RECHTE = ['https://graph.microsoft.com/Lists.SelectedOperations.Selected'];
const $ = id => document.getElementById(id);
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const knopf = (text, cls, tun) => { const b = el('button', cls, text); b.type = 'button'; b.onclick = tun; return b; };
const inBerlin = d => new Intl.DateTimeFormat('sv-SE', { timeZone: 'Europe/Berlin' }).format(d); // JJJJ-MM-TT
const tag = v => !v ? '' : /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : inBerlin(new Date(v));
const datum = s => s.slice(8, 10) + '.' + s.slice(5, 7) + '.' + s.slice(0, 4);
const speicher = { lies: k => { try { return localStorage.getItem(k); } catch { return null; } }, setze: (k, v) => { try { localStorage.setItem(k, v); } catch {} } };

const STATUS = { 'Erledigt': 'erledigt', 'Bin dran': 'in Arbeit' }; // „Brauche Hilfe“ lässt den Status, wie er ist
let msalApp, konto, punkte = [], geladen = null, tab = 'meine';
EINTRAG.geraete = EINTRAG.liste.replace(/[^/]+$/, 'a125cec4-92b3-462f-b63e-fe8d2c27dd89');
EINTRAG.pushSchluessel = 'BJjcCyU-2fDzktCRZoq64ZlvwB4u9NRTVk6RkZ4X9OuNpbOLUoAfH7qFcyulQ3ntzFZyNmZvueDIsW2VI_JnEEM';
let sitzungen = null, termin = {}; // sitzungen bleibt null, solange die Seite die Sitzungsliste nicht lesen darf
const meldungen = new Map(); // je Aufgabe: was die Seite gerade dazu anzeigt

class Fehler extends Error { constructor(status) { super('Status ' + status); this.status = status; } }

async function token() {
  try {
    // Ohne verstecktes Fenster, denn das sperren viele Handy-Browser.
    const r = await msalApp.acquireTokenSilent({ scopes: RECHTE, account: konto, cacheLookupPolicy: msal.CacheLookupPolicy.AccessTokenAndRefreshToken });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || e.errorCode === 'no_tokens_found') {
      await msalApp.acquireTokenRedirect({ scopes: RECHTE, account: konto });
      return new Promise(() => {}); // die Seite wechselt gerade zur Anmeldung
    }
    throw e;
  }
}

async function graph(url, optionen = {}) {
  const r = await fetch(url, { ...optionen, cache: 'no-store', headers: { ...optionen.headers, Authorization: 'Bearer ' + await token() } });
  if (!r.ok) throw new Fehler(r.status);
  return r.status === 204 ? null : r.json();
}

const punkt = i => { const f = i.fields; return { nr: i.id, etag: i.eTag, id: f.field_2, typ: f.field_1, was: f.Title ?? '', wer: f.field_3 ?? '', status: f.field_4 || 'offen', bis: tag(f.field_6), seit: tag(f.field_7), kommentar: f.field_9 ?? '', archiv: f.Archiviert === true }; };
const FELDER = '$expand=fields($select=Title,field_1,field_2,field_3,field_4,field_6,field_7,field_9,Archiviert)';

async function holeAlle(url) {
  const alle = [];
  while (url) { const r = await graph(url); alle.push(...r.value); url = r['@odata.nextLink']; }
  return alle;
}

const holeSitzungen = async () => (await holeAlle(`${EINTRAG.sitzungen}/items?$expand=fields($select=Title,field_1,field_2,field_3,Uhrzeit,Ort)&$top=500`))
  .map(i => ({ nr: i.id, etag: i.eTag, titel: i.fields.Title ?? '', id: i.fields.field_1 ?? '', am: tag(i.fields.field_2), gremium: i.fields.field_3, zeit: i.fields.Uhrzeit ?? '', ort: i.fields.Ort ?? '' }));

async function laden() {
  const [auf, sitz] = await Promise.all([holeAlle(`${EINTRAG.liste}/items?${FELDER}&$top=500`), holeSitzungen().catch(() => sitzungen)]);
  punkte = auf.map(punkt); sitzungen = sitz; geladen = new Date(); zeichne();
}

const schreibe = (p, felder) => graph(`${EINTRAG.liste}/items/${p.nr}/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json', 'If-Match': p.etag }, body: JSON.stringify(felder) });

async function melde(nr, was, notiz = '') {
  meldungen.set(nr, { art: 'laeuft' }); zeichne();
  try {
    const p = punkt(await graph(`${EINTRAG.liste}/items/${nr}?${FELDER}`)); // erst den neuesten Stand holen
    if (p.wer !== konto.name || ['erledigt', 'storniert'].includes(p.status)) { meldungen.set(nr, { art: 'fehler', text: 'Diese Aufgabe wurde inzwischen geändert. Deine Meldung wurde nicht eingetragen.' }); await laden(); return; }
    const zeileNeu = `${datum(inBerlin(new Date()))} ${konto.name}: ${was}${notiz ? '. ' + notiz : ''}`;
    const vorher = { field_4: p.status, field_9: p.kommentar };
    await schreibe(p, { field_4: STATUS[was] ?? p.status, field_9: p.kommentar ? p.kommentar + '\n' + zeileNeu : zeileNeu });
    const neu = punkt(await graph(`${EINTRAG.liste}/items/${nr}?${FELDER}`));
    meldungen.set(nr, { art: 'da', was, vorher, etag: neu.etag, p: neu });
    punkte = punkte.map(x => x.nr === nr ? neu : x); zeichne();
  } catch (e) { meldungen.set(nr, { art: 'fehler', text: fehlertext(e), noch: () => melde(nr, was, notiz) }); zeichne(); }
}

async function zurueck(nr) {
  const m = meldungen.get(nr);
  meldungen.set(nr, { art: 'laeuft' }); zeichne();
  try { await schreibe({ nr, etag: m.etag }, m.vorher); meldungen.delete(nr); await laden(); }
  catch (e) { meldungen.set(nr, { art: 'fehler', text: e.status === 412 ? 'Die Aufgabe wurde inzwischen geändert und lässt sich hier nicht mehr zurücksetzen.' : fehlertext(e) }); zeichne(); }
}

const naechste = () => sitzungen.filter(s => s.gremium === 'Ausschuss' && s.am >= inBerlin(new Date())).sort((a, b) => a.am.localeCompare(b.am))[0];
// Der Ort der letzten Sitzung steht bei einer neuen schon da.
const letzte = () => sitzungen.filter(s => s.gremium === 'Ausschuss' && s.ort).sort((a, b) => b.am.localeCompare(a.am))[0];
// Mitternacht in Berlin, so speichert die Liste ein Datum ohne Uhrzeit.
const mitternacht = t => ['+01:00', '+02:00'].map(z => new Date(`${t}T00:00:00${z}`)).find(d => new Intl.DateTimeFormat('sv-SE', { timeZone: 'Europe/Berlin', dateStyle: 'short', timeStyle: 'short' }).format(d) === t + ' 00:00').toISOString();

async function speichereTermin() {
  const { am, zeit, vorher } = termin, ort = termin.ort.trim();
  if (!am || am < inBerlin(new Date())) { termin.fehler = 'Bitte wähle ein Datum ab heute.'; zeichne(); return; }
  termin = { art: 'laeuft' }; zeichne();
  try {
    sitzungen = await holeSitzungen();
    const s = naechste();
    if (s?.etag !== vorher?.etag) { termin = { fehler: 'Die Sitzung wurde gerade von jemand anderem geändert. Bitte schau noch einmal.' }; zeichne(); return; }
    const jahr = am.slice(0, 4), nummer = Math.max(0, ...sitzungen.map(x => +/^S-(\d{1,4})$/.exec(x.id)?.[1] || 0)) + 1;
    const titel = `${sitzungen.filter(x => x !== s && x.gremium === 'Ausschuss' && x.am.startsWith(jahr)).length + 1}. Ausschusssitzung ${jahr}`;
    const felder = { field_2: mitternacht(am), Uhrzeit: zeit || null, Ort: ort || null }, senden = (url, method, body, mehr) => graph(url, { method, headers: { 'Content-Type': 'application/json', ...mehr }, body: JSON.stringify(body) });
    if (s) await senden(`${EINTRAG.sitzungen}/items/${s.nr}/fields`, 'PATCH', s.am.startsWith(jahr) ? felder : { ...felder, Title: titel }, { 'If-Match': s.etag });
    else await senden(`${EINTRAG.sitzungen}/items`, 'POST', { fields: { ...felder, Title: titel, field_1: 'S-' + nummer, field_3: 'Ausschuss' } });
    sitzungen = await holeSitzungen(); termin = { gut: true };
  } catch (e) {
    termin = { art: 'eingabe', am, zeit, ort, vorher, fehler: e.status === 403 || e.status === 404 ? 'Dein Konto darf hier nichts eintragen. Bitte melde dich bei der Betreuung.' : 'Das hat nicht geklappt. Die Sitzung ist nicht eingetragen. Bitte versuche es noch einmal.' };
  }
  zeichne();
}

function terminkarte() {
  const s = naechste(), k = el('section', 'termin');
  k.append(el('h2', '', 'Nächste Sitzung'));
  if (termin.art === 'laeuft') { k.append(el('p', '', 'Wird eingetragen …')); return k; }
  if (termin.fehler) { const f = el('p', 'warnung', termin.fehler); f.setAttribute('role', 'alert'); k.append(f); }
  if (termin.art === 'eingabe') {
    const feld = (name, typ, k) => { const l = el('label', '', name), i = el('input'); i.type = typ; i.value = termin[k]; i.oninput = () => { termin[k] = i.value; }; l.append(i); return [l, i]; };
    const [d, tagfeld] = feld('Datum', 'date', 'am'), [z] = feld('Uhrzeit', 'time', 'zeit'), [o, ortfeld] = feld('Ort', 'text', 'ort');
    tagfeld.min = inBerlin(new Date()); ortfeld.maxLength = 255;
    const r = el('div', 'row'); r.append(knopf('Speichern', 'p', speichereTermin), knopf('Abbrechen', '', () => { termin = {}; zeichne(); }));
    k.append(d, z, o, r); return k;
  }
  if (s) {
    const tage = Math.round((Date.parse(s.am) - Date.parse(inBerlin(new Date()))) / 864e5);
    k.append(el('p', 'wann', new Date(s.am + 'T12:00Z').toLocaleDateString('de-DE', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' })));
    const wo = [s.zeit && s.zeit + ' Uhr', s.ort].filter(Boolean).join(' · ');
    if (wo) k.append(el('p', 'wo', wo));
    k.append(el('p', '', tage === 0 ? 'Heute!' : tage === 1 ? 'Morgen!' : `Noch ${tage} Tage`));
  } else k.append(el('p', '', 'Es ist noch keine Sitzung eingetragen.'));
  if (termin.gut) { const g = el('p', '', 'Die Sitzung ist eingetragen. Danke!'); g.setAttribute('role', 'status'); k.append(g); }
  k.append(knopf(s ? 'Sitzung ändern' : 'Sitzung eintragen', 'text', () => { termin = { art: 'eingabe', am: s?.am ?? '', zeit: s?.zeit ?? '', ort: (s ?? letzte())?.ort ?? '', vorher: s }; zeichne(); document.querySelector('.termin input').focus(); }));
  return k;
}

// Archiv: Der Eintrag bleibt in der Liste und bekommt nur ein Häkchen in der Spalte „Archiviert“.
const eben = new Map(); // was in dieser Ansicht gerade abgelegt oder zurückgeholt wurde, bleibt bis zum Wechsel sichtbar
let sammel = {}, erledigteAuf = false;

async function setzeArchiv(nr, wert) {
  const p = punkt(await graph(`${EINTRAG.liste}/items/${nr}?${FELDER}`));
  if (p.archiv !== wert) await schreibe(p, { Archiviert: wert });
}

async function archiviere(nr, wert) {
  eben.set(nr, { art: 'laeuft' }); zeichne();
  try { await setzeArchiv(nr, wert); eben.set(nr, { art: 'da', wert }); await laden(); }
  catch (e) { eben.set(nr, { art: 'fehler', text: archivfehler(e) }); zeichne(); }
}

const archivfehler = e => e.status === 403 || e.status === 404 ? 'Dein Konto darf hier nichts ändern. Bitte melde dich bei der Betreuung.' : 'Das hat nicht geklappt. Bitte versuche es noch einmal.';

async function archiviereViele(nummern, wert) {
  const rest = [...nummern], gut = []; let fehler = 0;
  sammel = { art: 'laeuft', text: `0 von ${nummern.length} …` }; zeichne();
  await Promise.all([1, 2, 3, 4].map(async () => {
    for (let nr; (nr = rest.shift());) {
      try { await setzeArchiv(nr, wert); gut.push(nr); } catch { fehler++; }
      sammel.text = `${gut.length + fehler} von ${nummern.length} …`; zeichne();
    }
  }));
  sammel = { art: 'da', wert, gut, fehler }; await laden().catch(zeichne);
}

function archivknopf(p) {
  const e = eben.get(p.nr);
  if (e?.art === 'laeuft') return el('div', 'box', 'Einen Moment …');
  if (e?.art === 'da' && e.wert === p.archiv) { const b = el('div', 'box', p.archiv ? 'Liegt jetzt im Archiv.' : 'Ist wieder da.'); b.setAttribute('role', 'status'); b.append(knopf('Rückgängig', 'text', () => archiviere(p.nr, !p.archiv))); return b; }
  const d = el('div');
  if (e?.art === 'fehler') { const b = el('div', 'box', e.text); b.setAttribute('role', 'alert'); d.append(b); }
  d.append(knopf(p.archiv ? 'Zurückholen' : 'Archivieren', 'text', () => archiviere(p.nr, !p.archiv)));
  return d;
}

function erledigte(liste) {
  const d = el('details'), offenBar = liste.filter(p => !p.archiv);
  d.open = erledigteAuf; d.ontoggle = () => { erledigteAuf = d.open; };
  d.append(el('summary', '', `Erledigt (${offenBar.length})`));
  const b = el('div', 'box');
  if (sammel.art === 'laeuft') b.append('Wird archiviert: ' + sammel.text);
  else if (sammel.art === 'frage') {
    b.append(`${offenBar.length} erledigte Aufgaben ins Archiv legen?`);
    const r = el('div', 'row'); r.append(knopf('Ja, archivieren', 'p', () => archiviereViele(offenBar.map(p => p.nr), true)), knopf('Abbrechen', '', () => { sammel = {}; zeichne(); })); b.append(r);
  } else if (sammel.art === 'da') {
    b.setAttribute('role', 'status');
    b.append(sammel.wert ? `${sammel.gut.length} Aufgaben liegen jetzt im Archiv.` : `${sammel.gut.length} Aufgaben sind wieder da.`, sammel.fehler ? ` ${sammel.fehler} haben nicht geklappt.` : '');
    if (sammel.wert && sammel.gut.length) b.append(knopf('Rückgängig', 'text', () => archiviereViele(sammel.gut, false)));
  } else if (offenBar.length > 1) b.append(knopf('Alle erledigten archivieren', 'text', () => { sammel = { art: 'frage' }; zeichne(); }));
  if (b.childNodes.length) d.append(b);
  const ul = el('ul'); ul.append(...liste.map(p => zeile(p, false))); d.append(ul);
  return d;
}

const beschluss = b => { const li = el('li'); li.append(el('div', 'w', b.was), el('div', 'm', b.seit ? 'vom ' + datum(b.seit) : ''), archivknopf(b)); return li; };

function fehlertext(e) {
  if (e.status === 412 || e.status === 409) return 'Die Aufgabe wurde gerade von jemand anderem geändert. Deine Meldung ist nicht angekommen. Bitte versuche es noch einmal.';
  if (e.status === 403 || e.status === 404) return 'Dein Konto darf hier nichts eintragen. Deine Meldung ist nicht angekommen. Bitte melde dich bei der Betreuung.';
  return 'Das hat nicht geklappt. Deine Meldung ist nicht angekommen. Bitte prüfe dein Internet.';
}

function meldebereich(p) {
  const m = meldungen.get(p.nr);
  if (m?.art === 'laeuft') return el('div', 'box', 'Wird eingetragen …');
  if (m?.art === 'da') { const tor = m.was === 'Erledigt', b = el('div', tor ? 'box tor' : 'box'); if (tor) b.append(el('strong', '', 'Tor!')); b.append(`„${m.was}“ ist eingetragen. Danke!`, knopf('Rückgängig', 'text', () => zurueck(p.nr))); return b; }
  const d = el('div');
  if (m?.art === 'fehler') { const b = el('div', 'box', m.text); b.setAttribute('role', 'alert'); if (m.noch) b.append(knopf('Noch einmal versuchen', 'text', m.noch)); d.append(b); }
  if (m?.art === 'hilfe') {
    const f = el('div', 'box'), l = el('label', '', 'Wobei brauchst du Hilfe? (freiwillig)'), t = el('textarea');
    t.rows = 3; t.maxLength = 500; l.append(t); f.append(l);
    const r = el('div', 'row'); r.append(knopf('Absenden', 'p', () => melde(p.nr, 'Brauche Hilfe', t.value.trim())), knopf('Abbrechen', '', () => { meldungen.delete(p.nr); zeichne(); }));
    f.append(r); d.append(f); return d;
  }
  const r = el('div', 'row');
  r.append(knopf('Erledigt', 'p', () => melde(p.nr, 'Erledigt')));
  if (p.status !== 'in Arbeit') r.append(knopf('Bin dran', '', () => melde(p.nr, 'Bin dran')));
  r.append(knopf('Brauche Hilfe', '', () => { meldungen.set(p.nr, { art: 'hilfe' }); zeichne(); document.querySelector('textarea')?.focus(); }));
  d.append(r); return d;
}

function zeile(p, meine) {
  const li = el('li'); li.append(el('div', 'w', p.was));
  const m = el('div', 'm');
  if (!meine) m.append((p.wer || 'noch niemand') + ' · ');
  if (['erledigt', 'storniert'].includes(p.status)) m.append(p.status);
  else if (!p.bis) m.append(el('span', 'bis', 'ohne Datum'));
  else if (p.bis < inBerlin(new Date())) m.append(el('span', 'late', 'Überfällig seit ' + datum(p.bis)));
  else m.append(el('span', 'bis', 'Bis ' + datum(p.bis)));
  if (!['offen', 'erledigt', 'storniert'].includes(p.status)) m.append(' · ' + p.status);
  li.append(m);
  if (p.kommentar) li.append(el('div', 'm notiz', p.kommentar));
  li.append(meine ? meldebereich(p) : archivknopf(p));
  return li;
}

function zeichne() {
  const offen = p => p.typ === 'Aufgabe' && !['erledigt', 'storniert'].includes(p.status);
  const nachDatum = (a, b) => (a.bis || '9').localeCompare(b.bis || '9');
  const nachSeit = (a, b) => b.seit.localeCompare(a.seit), da = p => !p.archiv || eben.has(p.nr);
  const alle = punkte.filter(p => offen(p) && da(p)).sort(nachDatum), meine = alle.filter(p => p.wer === konto.name && !p.archiv);
  // Eben Erledigtes bleibt sichtbar, bis die Seite neu geöffnet wird, damit man es zurücknehmen kann.
  const gezeigt = punkte.filter(p => p.wer === konto.name && p.typ === 'Aufgabe' && !p.archiv && (offen(p) || meldungen.has(p.nr))).sort(nachDatum);
  $('hi').textContent = 'Hallo ' + konto.name.split(' ')[0];
  $('sub').replaceChildren(...(meine.length ? [el('b', '', meine.length), meine.length === 1 ? ' offene Aufgabe' : ' offene Aufgaben'] : ['Bei dir ist nichts offen. Danke!']));
  $('nav').replaceChildren(...[['meine', 'Meine'], ['alle', 'Alle'], ['beschluesse', 'Beschlüsse'], ['archiv', 'Archiv']].map(([k, n]) => { const b = knopf(n, '', () => { tab = k; eben.clear(); if (sammel.art !== 'laeuft') sammel = {}; zeichne(); }); b.setAttribute('aria-pressed', k === tab); return b; }));
  const ul = el('ul'), mehr = [];
  if (tab === 'beschluesse') ul.append(...punkte.filter(p => p.typ === 'Beschluss' && da(p)).sort(nachSeit).map(beschluss));
  else if (tab === 'archiv') {
    const drin = punkte.filter(p => ['Aufgabe', 'Beschluss'].includes(p.typ) && (p.archiv || eben.has(p.nr))).sort(nachSeit);
    for (const [t, n] of [['Aufgabe', 'Aufgaben'], ['Beschluss', 'Beschlüsse']]) {
      const teil = drin.filter(p => p.typ === t); if (!teil.length) continue;
      const u = el('ul'); u.append(...teil.map(p => t === 'Beschluss' ? beschluss(p) : zeile(p, false))); mehr.push(el('h2', '', n), u);
    }
    if (!drin.length) mehr.push(el('p', '', 'Das Archiv ist leer.'));
  } else ul.append(...(tab === 'meine' ? gezeigt : alle).map(p => zeile(p, tab === 'meine')));
  if (tab === 'alle') { const fertig = punkte.filter(p => p.typ === 'Aufgabe' && !offen(p) && da(p)).sort(nachSeit); if (fertig.length || sammel.art) mehr.push(erledigte(fertig)); }
  $('app').replaceChildren(...(sitzungen ? [terminkarte()] : []), ...(ul.children.length ? [ul] : []), ...mehr, el('p', 'm', 'Stand: ' + geladen.toLocaleString('de-DE', { dateStyle: 'short', timeStyle: 'short' }) + ' Uhr'));
}

function hinweis(text, knopfText, tun) {
  $('sub').textContent = text; $('nav').replaceChildren();
  const r = el('div', 'row'); if (knopfText) r.append(knopf(knopfText, 'p', tun)); $('app').replaceChildren(r);
}

const ladeOderSage = () => laden().catch(e => {
  if (geladen) return; // der alte Stand bleibt mit Uhrzeit stehen
  hinweis(e.status === 403 || e.status === 404 ? 'Dein Konto hat noch keinen Zugriff auf die Aufgaben. Bitte melde dich bei der Betreuung.' : 'Die Aufgaben konnten nicht geladen werden. Bitte prüfe dein Internet.', 'Noch einmal versuchen', ladeOderSage);
});

// Erinnerungen: Das Gerät meldet sich beim Browser an, die Anmeldung steht in der Liste „FSV Push“.
const pushGeht = 'serviceWorker' in navigator && 'PushManager' in window && 'Notification' in window;
let geraete = null, push = {};

const holeGeraete = async () => (await holeAlle(`${EINTRAG.geraete}/items?$expand=fields($select=Title,Endpunkt)&$top=500`)).map(i => ({ nr: i.id, wer: i.fields.Title, ziel: i.fields.Endpunkt }));
const abo = async () => (await navigator.serviceWorker.getRegistration())?.pushManager.getSubscription();

async function trageEin(a) {
  const j = a.toJSON(), felder = { Title: konto.name, Endpunkt: a.endpoint, P256dh: j.keys.p256dh, Auth: j.keys.auth }, da = geraete.find(g => g.ziel === a.endpoint);
  const senden = (url, method, body) => graph(url, { method, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  if (!da) await senden(`${EINTRAG.geraete}/items`, 'POST', { fields: felder });
  else if (da.wer !== konto.name) await senden(`${EINTRAG.geraete}/items/${da.nr}/fields`, 'PATCH', felder);
}

async function pushAn() {
  push = { art: 'laeuft' }; zeichnePush();
  try {
    // Die Erlaubnis muss direkt nach dem Tippen erfragt werden, sonst zeigt das iPhone die Frage nicht.
    if (await Notification.requestPermission() !== 'granted') { push = {}; zeichnePush(); return; }
    await navigator.serviceWorker.register('sw.js');
    const reg = await navigator.serviceWorker.ready;
    await trageEin(await reg.pushManager.getSubscription() ?? await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: EINTRAG.pushSchluessel }));
    geraete = await holeGeraete(); push = { an: true };
  } catch { push = { fehler: 'Das hat nicht geklappt. Bitte versuche es noch einmal.' }; }
  zeichnePush();
}

async function pushAus() {
  push = { an: true, art: 'laeuft' }; zeichnePush();
  try {
    geraete = await holeGeraete();
    const a = await abo(), da = geraete.find(g => g.ziel === a?.endpoint);
    if (da) await graph(`${EINTRAG.geraete}/items/${da.nr}`, { method: 'DELETE' });
    await a?.unsubscribe(); geraete = await holeGeraete(); push = {};
  } catch { push = { an: true, fehler: 'Das hat nicht geklappt. Bitte versuche es noch einmal.' }; }
  zeichnePush();
}

function zeichnePush() {
  const d = $('push'); d.replaceChildren();
  if (!geraete) return;
  if (push.art === 'laeuft') { d.append(el('p', '', 'Einen Moment …')); return; }
  if (push.fehler) { const f = el('p', '', push.fehler); f.setAttribute('role', 'alert'); d.append(f); }
  if (push.an) d.append(el('p', '', 'Erinnerungen sind auf diesem Gerät eingeschaltet.'), knopf('Erinnerungen ausschalten', '', pushAus));
  else if (Notification.permission === 'denied') d.append(el('p', '', 'Mitteilungen sind auf diesem Gerät gesperrt. Du kannst sie in den Einstellungen für diese App erlauben.'));
  else d.append(el('p', '', 'Lass dich sieben Tage vor einer Sitzung oder Fälligkeit erinnern.'), knopf('Erinnerungen einschalten', '', pushAn));
}

async function pushStart() {
  if (!pushGeht) return;
  try {
    geraete = await holeGeraete();
    const a = Notification.permission === 'granted' ? await abo() : null;
    if (a) { await trageEin(a); push = { an: true }; }
  } catch { if (!geraete) return; }
  zeichnePush();
}

// Als App auf das Gerät holen: Chrome und Edge melden sich selbst, auf dem iPhone geht es nur von Hand.
addEventListener('beforeinstallprompt', e => {
  e.preventDefault();
  $('holen').replaceChildren(knopf('Als App installieren', '', () => { $('holen').replaceChildren(); e.prompt(); }));
});
if (/iPhone|iPad/.test(navigator.userAgent) && !navigator.standalone) $('holen').textContent = 'Als App aufs iPhone: Tippe auf „Teilen“ und dann auf „Zum Home-Bildschirm“.';

async function start() {
  // Persönlicher Link: …/konto/#mail=vorname@verein.de trägt nur die Adresse schon ein.
  const m = /^#mail=([^&]+)$/.exec(location.hash);
  if (m) { speicher.setze('fsv-mail', decodeURIComponent(m[1])); history.replaceState(null, '', location.pathname); }
  msalApp = new msal.PublicClientApplication({
    auth: { clientId: EINTRAG.clientId, authority: 'https://login.microsoftonline.com/' + EINTRAG.mandant, redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: 'localStorage' },
  });
  await msalApp.initialize();
  const antwort = await msalApp.handleRedirectPromise();
  const mail = speicher.lies('fsv-mail'), konten = msalApp.getAllAccounts();
  konto = antwort?.account ?? (mail ? konten.find(k => k.username.toLowerCase() === mail.toLowerCase()) : konten[0]);
  if (!konto) { hinweis('Bitte melde dich einmal mit deinem Vereinskonto an.', 'Anmelden', () => msalApp.loginRedirect({ scopes: RECHTE, ...(mail ? { loginHint: mail } : {}) })); return; }
  speicher.setze('fsv-mail', konto.username);
  await ladeOderSage();
  pushStart();
  document.addEventListener('visibilitychange', () => { if (!document.hidden && !termin.art && !sammel.art && ![...eben.values(), ...meldungen.values()].some(x => ['laeuft', 'hilfe'].includes(x.art))) ladeOderSage(); });
}
start().catch(() => hinweis('Die Anmeldung hat nicht geklappt. Bitte versuche es noch einmal.', 'Noch einmal versuchen', () => location.reload()));
