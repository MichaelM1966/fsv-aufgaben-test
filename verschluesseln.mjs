// Macht aus den offenen Punkten je Mitglied eine verschlüsselte Datei.
// Eingabe: die Nachricht vom Flow (Datei in GITHUB_EVENT_PATH). Sie wird nie ausgegeben, denn die Protokolle sind öffentlich.
import { randomBytes, webcrypto } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

const ziel = process.argv[2];
const nachricht = JSON.parse(await readFile(process.env.GITHUB_EVENT_PATH, 'utf8')).client_payload ?? {};
const liste = v => typeof v === 'string' ? JSON.parse(v) : v;
// Der Flow schickt die Spalten so, wie sie in der Liste intern heißen.
const punkt = p => 'field_2' in p ? { id: p.field_2, typ: p.field_1, was: p.Title, wer: p.field_3, status: p.field_4, bis: p.field_6, seit: p.field_7, kommentar: p.field_9 } : p;
const mitglied = m => 'Kennung' in m ? { name: m.Title, id: m.Kennung, schluessel: m.Schluessel, meldecode: m.Meldecode } : m;
let punkte, mitglieder, formular;
try { punkte = liste(nachricht.punkte)?.map(punkt); mitglieder = liste(nachricht.mitglieder)?.map(mitglied); formular = liste(nachricht.formular) ?? null; }
catch { throw Error('Die Nachricht vom Flow ist nicht lesbar.'); }
if (!ziel || !Array.isArray(punkte) || !punkte.length || !Array.isArray(mitglieder) || !mitglieder.length) throw Error('Eingaben fehlen, die Seite bleibt unverändert.');

const b64 = b => Buffer.from(b).toString('base64url');
const tag = d => { // Datum so, wie es in Berlin gilt
  if (!d) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(d)) return d;
  return new Intl.DateTimeFormat('sv-SE', { timeZone: 'Europe/Berlin' }).format(new Date(d));
};
const text = v => String(v ?? '');
const sauber = punkte.map(p => ({ id: text(p.id), typ: text(p.typ), was: text(p.was), wer: text(p.wer), status: text(p.status) || 'offen', bis: tag(p.bis), seit: tag(p.seit), kommentar: text(p.kommentar) }));
const aufgaben = sauber.filter(p => p.typ === 'Aufgabe' && !['erledigt', 'storniert'].includes(p.status)).sort((a, b) => (a.bis || '9') < (b.bis || '9') ? -1 : 1);
const beschluesse = sauber.filter(p => p.typ === 'Beschluss').sort((a, b) => a.seit < b.seit ? 1 : -1).map(({ was, seit }) => ({ was, seit }));
const stand = new Date().toISOString();

const dateien = [];
for (const m of mitglieder) {
  if (!/^[a-f0-9]{16}$/.test(m.id) || !/^[\w-]{43}$/.test(m.schluessel)) throw Error('Ungültige Kennung in der Mitgliederliste.');
  let klar = JSON.stringify({ stand, name: m.name, kennung: m.meldecode, formular, aufgaben, beschluesse });
  // Mit Leerzeichen auf volle 8 KB auffüllen, damit die Dateigröße nichts verrät.
  klar += ' '.repeat((8192 - Buffer.byteLength(klar) % 8192) % 8192);
  const iv = randomBytes(12);
  const key = await webcrypto.subtle.importKey('raw', Buffer.from(m.schluessel, 'base64url'), 'AES-GCM', false, ['encrypt']);
  const ct = await webcrypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, Buffer.from(klar));
  dateien.push([m.id + '.json', JSON.stringify({ iv: b64(iv), ct: b64(ct) })]);
}
const ordner = join(ziel, 'data');
await mkdir(ordner, { recursive: true });
for (const [f, inhalt] of dateien) await writeFile(join(ordner, f), inhalt);
console.log(`${dateien.length} Dateien geschrieben.`);
