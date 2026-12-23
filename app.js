// Der persönliche Link enthält hinter # die Kennung und den Schlüssel.
// Der Teil hinter # wird vom Browser nie an einen Server geschickt.
const $ = id => document.getElementById(id);
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const bytes = s => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0));
const datum = s => s.slice(8, 10) + '.' + s.slice(5, 7) + '.' + s.slice(0, 4);
const heute = () => { const d = new Date(); return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')].join('-'); };
let daten = null, tab = 'meine';

const merkzettel = () => { try { return JSON.parse(localStorage.getItem('fsv-gemeldet')) || {}; } catch { return {}; } };
const merken = (id, was) => { const m = merkzettel(); m[id] = { was, stand: daten.stand }; try { localStorage.setItem('fsv-gemeldet', JSON.stringify(m)); } catch { /* ohne Speicher geht es auch */ } };

function meldeLink(t, meldung) {
  const f = daten.formular, u = new URL(f.url);
  u.searchParams.set(f.feldAufgabe, t.id);
  u.searchParams.set(f.feldMeldung, f.auswahlInAnfuehrung ? `"${meldung}"` : meldung);
  u.searchParams.set(f.feldKennung, daten.kennung);
  return u.href.replace(/\+/g, '%20'); // Forms versteht kein + als Leerzeichen
}

function zeile(t, meine) {
  const li = el('li'); li.append(el('div', 'w', t.was));
  const m = el('div', 'm');
  if (!meine) m.append(t.wer + ' · ');
  if (!t.bis) m.append('ohne Datum');
  else if (t.bis < heute()) m.append(el('span', 'late', 'Überfällig seit ' + datum(t.bis)));
  else m.append('Bis ' + datum(t.bis));
  if (t.status !== 'offen') m.append(' · ' + t.status);
  li.append(m);
  if (t.kommentar) li.append(el('div', 'm', t.kommentar));
  if (!meine) return li;
  const g = merkzettel()[t.id];
  if (g && g.stand === daten.stand) li.append(el('div', 'box', `Du hast „${g.was}“ gewählt. Nach dem Absenden dauert es ein paar Minuten, bis es hier steht.`));
  if (daten.formular) {
    const row = el('div', 'row');
    for (const x of ['Erledigt', 'Bin dran', 'Brauche Hilfe']) {
      if (x === 'Bin dran' && t.status === 'in Arbeit') continue;
      const a = el('a', x === 'Erledigt' ? 'p' : '', x);
      a.href = meldeLink(t, x); a.rel = 'noreferrer';
      a.addEventListener('click', () => merken(t.id, x));
      row.append(a);
    }
    li.append(row);
  }
  return li;
}

function zeichne() {
  const meine = daten.aufgaben.filter(t => t.wer === daten.name);
  $('hi').textContent = 'Hallo ' + daten.name.split(' ')[0];
  $('sub').textContent = meine.length ? `Du hast ${meine.length} offene ${meine.length === 1 ? 'Aufgabe' : 'Aufgaben'}.` : 'Bei dir ist nichts offen. Danke!';
  $('nav').replaceChildren(...[['meine', 'Meine'], ['alle', 'Alle'], ['beschluesse', 'Beschlüsse']].map(([k, n]) => {
    const b = el('button', '', n); b.setAttribute('aria-pressed', k === tab); b.onclick = () => { tab = k; zeichne(); }; return b;
  }));
  const ul = el('ul');
  if (tab === 'beschluesse') for (const b of daten.beschluesse) { const li = el('li'); li.append(el('div', 'w', b.was), el('div', 'm', b.seit ? 'vom ' + datum(b.seit) : '')); ul.append(li); }
  else ul.append(...(tab === 'meine' ? meine : daten.aufgaben).map(t => zeile(t, tab === 'meine')));
  $('app').replaceChildren(ul, el('p', 'm', 'Stand: ' + new Date(daten.stand).toLocaleString('de-DE', { dateStyle: 'short', timeStyle: 'short' }) + ' Uhr'));
}

async function laden() {
  const m = /^#([a-f0-9]{16})\.([\w-]{43})$/.exec(location.hash);
  if (!m) { $('sub').textContent = 'Bitte öffne die Seite über deinen persönlichen Link.'; return; }
  try {
    const r = await fetch(`data/${m[1]}.json?t=${Date.now()}`, { cache: 'no-store' });
    if (r.status === 404) { $('sub').textContent = 'Dieser Link gilt nicht mehr. Bitte melde dich bei der Betreuung.'; return; }
    if (!r.ok) throw Error(r.status);
    const p = await r.json();
    const key = await crypto.subtle.importKey('raw', bytes(m[2]), 'AES-GCM', false, ['decrypt']);
    let klar;
    try { klar = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: bytes(p.iv) }, key, bytes(p.ct)); }
    catch { $('sub').textContent = 'Dieser Link gilt nicht mehr. Bitte melde dich bei der Betreuung.'; return; }
    daten = JSON.parse(new TextDecoder().decode(klar)); zeichne();
  } catch { if (!daten) $('sub').textContent = 'Die Aufgaben konnten nicht geladen werden. Bitte prüfe dein Internet und öffne den Link noch einmal.'; }
}
addEventListener('hashchange', () => { daten = null; $('app').replaceChildren(); $('nav').replaceChildren(); laden(); });
document.addEventListener('visibilitychange', () => { if (!document.hidden) laden(); });
laden();