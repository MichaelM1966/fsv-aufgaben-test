// Erstellt die Einladung als Word-Datei und als PDF, Aufbau wie die bisherigen Einladungen. Alles entsteht auf dem Gerät.
// d = { titel, termin, briefdatum, top: ['1. …', 'a. …'], unterschrift, verteiler: ['Vorname Name', …] }
const Einladung = (() => {
  const VEREIN = 'FSV 1966 ZÖBINGEN e.V.', bytes = s => new TextEncoder().encode(s);
  const EXTRA = "\u20ac\u0000\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u0000\u017d\u0000\u0000\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u0000\u017e\u0178"; // Zeichen 128 bis 159 der PDF-Schrift
  const BREITEN = ['278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 278 278 584 584 584 556 1015 667 667 722 722 667 611 778 722 278 500 667 556 833 722 778 667 778 722 667 611 722 667 944 667 667 611 278 278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 556 556 333 500 278 556 500 722 500 500 500 334 260 334 584 0 556 0 222 556 333 1000 556 556 333 1000 667 333 1000 0 611 0 0 222 222 333 333 350 556 1000 333 1000 500 333 944 0 500 667 278 333 556 556 556 556 260 556 333 737 370 556 584 333 737 552 400 549 333 333 333 576 537 333 333 333 365 556 834 834 834 611 667 667 667 667 667 667 1000 722 667 667 667 667 278 278 278 278 722 722 778 778 778 778 778 584 778 722 722 722 722 667 667 611 556 556 556 556 556 556 889 500 556 556 556 556 278 278 278 278 556 556 556 556 556 556 556 549 611 556 556 556 556 500 556 500', '278 333 474 556 556 889 722 238 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 333 333 584 584 584 611 975 722 722 722 722 667 611 778 722 278 556 722 611 833 722 778 667 778 722 667 611 722 667 944 667 667 611 333 278 333 584 556 333 556 611 556 611 556 333 611 611 278 278 556 278 889 611 611 611 611 389 556 333 611 556 778 556 556 500 389 280 389 584 0 556 0 278 556 500 1000 556 556 333 1000 667 333 1000 0 611 0 0 278 278 500 500 350 556 1000 333 1000 556 333 944 0 500 667 278 333 556 556 556 556 280 556 333 737 370 556 584 333 737 552 400 549 333 333 333 576 556 333 333 333 365 556 834 834 834 611 722 722 722 722 722 722 1000 722 667 667 667 667 278 278 278 278 722 722 778 778 778 778 778 584 778 722 722 722 722 667 667 611 556 556 556 556 556 556 889 556 556 556 556 556 278 278 278 278 611 611 611 611 611 611 611 549 611 611 611 611 611 556 611 556'].map(z => z.split(' ').map(Number)); // Arial normal und fett, Zeichen 32 bis 255
  const teile = z => { const m = /^(\d+|[a-z]+)\. (.*)$/.exec(z); return m ? { nr: m[1] + '.', text: m[2], unter: /^[a-z]/.test(m[1]) } : { nr: '', text: z, unter: false }; };

  async function wappen() {
    const b = new Image(); b.src = 'wappen.png'; await b.decode();
    const c = document.createElement('canvas'); c.width = b.naturalWidth; c.height = b.naturalHeight;
    const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(b, 0, 0);
    const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', .92));
    return { b: c.width, h: c.height, daten: new Uint8Array(await blob.arrayBuffer()) };
  }

  // Word: eine ZIP-Datei ohne Kompression
  const CRC = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n; });
  const crc = d => { let c = -1; for (const b of d) c = CRC[(c ^ b) & 255] ^ (c >>> 8); return (c ^ -1) >>> 0; };
  const kopf = (sig, felder) => {
    const v = new DataView(new ArrayBuffer(4 + felder.reduce((s, f) => s + f[0], 0))); v.setUint32(0, sig, true); let i = 4;
    for (const [n, w] of felder) { if (n === 2) v.setUint16(i, w, true); else v.setUint32(i, w, true); i += n; }
    return new Uint8Array(v.buffer);
  };
  function zip(dateien) {
    const vorn = [], hinten = []; let ort = 0, groesse = 0;
    for (const [name, inhalt] of dateien) {
      const n = bytes(name), d = typeof inhalt === 'string' ? bytes(inhalt) : inhalt, g = [[2, 20], [2, 0x800], [2, 0], [2, 0], [2, 0x5c21], [4, crc(d)], [4, d.length], [4, d.length], [2, n.length], [2, 0]];
      const a = kopf(0x04034b50, g), z = kopf(0x02014b50, [[2, 20], ...g, [2, 0], [2, 0], [2, 0], [4, 0], [4, ort]]);
      vorn.push(a, n, d); hinten.push(z, n); ort += a.length + n.length + d.length; groesse += z.length + n.length;
    }
    return [...vorn, ...hinten, kopf(0x06054b50, [[2, 0], [2, 0], [2, dateien.length], [2, dateien.length], [4, groesse], [4, ort], [2, 0]])];
  }

  const xml = s => s.replace(/[\x00-\x1f]/g, ' ').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const lauf = (t, art = '') => `<w:r>${art ? `<w:rPr>${art}</w:rPr>` : ''}<w:t xml:space="preserve">${xml(t)}</w:t></w:r>`, FETT = '<w:b/>', TAB = '<w:r><w:tab/></w:r>';
  const absatz = (inhalt = '', form = '') => `<w:p>${form ? `<w:pPr>${form}</w:pPr>` : ''}${inhalt}</w:p>`;
  const KOPF = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${R}"`, CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.', A = 'http://schemas.openxmlformats.org/drawingml/2006/';
  const beziehungen = liste => `${KOPF}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${liste.map(([t, z], i) => `<Relationship Id="rId${i + 1}" Type="${R}/${t}" Target="${z}"/>`).join('')}</Relationships>`;

  async function word(d) {
    const bild = await wappen(), hoch = 952500, breit = Math.round(hoch * bild.b / bild.h), leer = absatz();
    const ebene = (n, art, links) => `<w:lvl w:ilvl="${n}"><w:start w:val="1"/><w:numFmt w:val="${art}"/><w:lvlText w:val="%${n + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${links}" w:hanging="360"/></w:pPr></w:lvl>`;
    const punkt = z => { const t = teile(z); return absatz(lauf(t.text), `<w:numPr><w:ilvl w:val="${t.unter ? 1 : 0}"/><w:numId w:val="1"/></w:numPr><w:spacing w:line="360" w:lineRule="auto"/>`); };
    const klein = '<w:sz w:val="18"/>', fuss = [];
    for (let i = 0; i < d.verteiler.length; i += 3) fuss.push(absatz(d.verteiler.slice(i, i + 3).map(n => lauf(n, klein)).join(TAB), '<w:tabs><w:tab w:val="left" w:pos="3402"/><w:tab w:val="left" w:pos="6804"/></w:tabs>'));
    const dokument = [leer, leer, leer, absatz(lauf('An alle Ausschussmitglieder')), leer, absatz(lauf('Zöbingen, den ' + d.briefdatum), '<w:jc w:val="right"/>'), leer, leer,
      absatz(lauf(`Einladung zu unserer ${d.titel}:`, FETT)), leer, absatz(lauf(d.termin, FETT)), leer, leer, leer,
      absatz(lauf('TOP: ', FETT) + lauf('(') + lauf('T', FETT) + lauf('ages') + lauf('O', FETT) + lauf('rdnungs') + lauf('P', FETT) + lauf('unkte)')), leer, ...d.top.map(punkt), leer, leer, leer,
      absatz(lauf('Bitte vollzählig und pünktlich erscheinen! ', FETT) + lauf('Wer nicht kommen kann - bitte absagen!')), leer, leer, absatz(lauf('Mit sportlichem Gruß')), leer, absatz(lauf(d.unterschrift))].join('');
    const mass = `cx="${breit}" cy="${hoch}"`;
    const grafik = `<w:r><w:drawing><wp:anchor xmlns:wp="${A}wordprocessingDrawing" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${5760720 - breit}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>381000</wp:posOffset></wp:positionV><wp:extent ${mass}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Wappen" descr="Vereinswappen"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="${A}main"><a:graphicData uri="${A}picture"><pic:pic xmlns:pic="${A}picture"><pic:nvPicPr><pic:cNvPr id="1" name="Wappen"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${mass}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const typen = [['document', 'document.main'], ['styles', 'styles'], ['numbering', 'numbering'], ['header1', 'header'], ['footer1', 'footer']], P = 'application/vnd.openxmlformats-package.relationships+xml';
    return new Blob(zip([
      ['[Content_Types].xml', `${KOPF}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="${P}"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/>${typen.map(([n, t]) => `<Override PartName="/word/${n}.xml" ContentType="${CT}${t}+xml"/>`).join('')}</Types>`],
      ['_rels/.rels', beziehungen([['officeDocument', 'word/document.xml']])],
      ['word/_rels/document.xml.rels', beziehungen([['styles', 'styles.xml'], ['numbering', 'numbering.xml'], ['header', 'header1.xml'], ['footer', 'footer1.xml']])],
      ['word/_rels/header1.xml.rels', beziehungen([['image', 'media/image1.jpeg']])],
      ['word/document.xml', `${KOPF}<w:document ${W}><w:body>${dokument}<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="851" w:right="1417" w:bottom="1134" w:left="1417" w:header="720" w:footer="560" w:gutter="0"/></w:sectPr></w:body></w:document>`],
      ['word/styles.xml', `${KOPF}<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Century Gothic" w:hAnsi="Century Gothic" w:eastAsia="Century Gothic" w:cs="Century Gothic"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="de-DE"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/></w:style></w:styles>`],
      ['word/numbering.xml', `${KOPF}<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>${ebene(0, 'decimal', 720)}${ebene(1, 'lowerLetter', 1440)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`],
      ['word/header1.xml', `${KOPF}<w:hdr ${W}>${absatz(grafik + lauf(VEREIN, '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="48"/>'))}</w:hdr>`],
      ['word/footer1.xml', `${KOPF}<w:ftr ${W}>${d.verteiler.length ? absatz(lauf('Verteiler:', klein + '<w:u w:val="single"/>')) + absatz() + fuss.join('') : absatz()}</w:ftr>`],
      ['word/media/image1.jpeg', bild.daten],
    ]), { type: CT.slice(0, -1) + '.document' });
  }

  // PDF: A4 mit den eingebauten Schriften, Maße in Punkt, von oben gemessen
  const code = z => { const n = z.codePointAt(0); if ((n >= 32 && n < 127) || (n >= 160 && n < 256)) return n; const i = n ? EXTRA.indexOf(z) : -1; return i < 0 ? 63 : 128 + i; };
  const weite = (t, g, f) => [...t].reduce((s, z) => s + BREITEN[f][code(z) - 32], 0) * g / 1000;
  const hex = t => '<' + [...t].map(z => code(z).toString(16).padStart(2, '0')).join('') + '>';
  function umbruch(t, breite, g, f) {
    const zeilen = [''];
    for (let wort of t.split(/\s+/).filter(Boolean)) {
      const bisher = zeilen[zeilen.length - 1], mit = bisher ? bisher + ' ' + wort : wort;
      if (weite(mit, g, f) <= breite) { zeilen[zeilen.length - 1] = mit; continue; }
      if (bisher) zeilen.push('');
      while (weite(wort, g, f) > breite) { let n = wort.length; while (n > 1 && weite(wort.slice(0, n), g, f) > breite) n--; zeilen[zeilen.length - 1] = wort.slice(0, n); wort = wort.slice(n); zeilen.push(''); } // sehr langes Wort trennen
      zeilen[zeilen.length - 1] = wort;
    }
    return zeilen;
  }

  async function pdf(d) {
    const bild = await wappen(), L = 71, B = 453, H = 842, seiten = [], bh = 75, bb = bh * bild.b / bild.h; let s, y;
    const zeile = (t, x, oben, g = 11, f = 0) => s.push(`BT /F${f + 1} ${g} Tf ${x.toFixed(2)} ${(H - oben).toFixed(2)} Td ${hex(t)} Tj ET`);
    const reihen = Math.ceil(d.verteiler.length / 3), unten = reihen ? H - 62 - reihen * 11.5 : H - 50; // ab hier steht der Verteiler
    const seite = () => {
      s = []; seiten.push(s); y = 130;
      zeile(VEREIN, L, 63, 24); s.push(`q ${bb.toFixed(2)} 0 0 ${bh} ${(L + B - bb).toFixed(2)} ${H - 30 - bh} cm /B Do Q`);
      if (reihen) { zeile('Verteiler:', L, unten, 9); s.push(`${L} ${H - unten - 1.5} ${weite('Verteiler:', 9, 0).toFixed(2)} .5 re f`); d.verteiler.forEach((n, i) => zeile(n, L + i % 3 * 170, unten + 20 + Math.floor(i / 3) * 11.5, 9)); }
    };
    const platz = hoehe => { if (y + hoehe > unten - 18) seite(); };
    const text = (t, f, ein = 0, nr = '') => { const z = umbruch(t, B - ein, 11, f); platz(z.length * 15); if (nr) zeile(nr, L + ein - 18, y, 11, f); for (const x of z) { zeile(x, L + ein, y, 11, f); y += 15; } };
    seite(); y = 150; text('An alle Ausschussmitglieder', 0); y += 12;
    const am = 'Zöbingen, den ' + d.briefdatum; zeile(am, L + B - weite(am, 11, 0), y); y += 45;
    text(`Einladung zu unserer ${d.titel}:`, 1); y += 13; text(d.termin, 1); y += 40;
    let x = L; for (const [t, f] of [['TOP: ', 1], ['(', 0], ['T', 1], ['ages', 0], ['O', 1], ['rdnungs', 0], ['P', 1], ['unkte)', 0]]) { zeile(t, x, y, 11, f); x += weite(t, 11, f); } y += 30;
    for (const z of d.top) { const t = teile(z); text(t.text, 0, t.unter ? 72 : 36, t.nr); y += 6; }
    y += 30; platz(110);
    const b = 'Bitte vollzählig und pünktlich erscheinen! '; zeile(b, L, y, 11, 1); zeile('Wer nicht kommen kann - bitte absagen!', L + weite(b, 11, 1), y); y += 42;
    text('Mit sportlichem Gruß', 0); y += 13; text(d.unterschrift, 0);

    const aus = [], orte = []; let lang = 0;
    const schreib = z => { const t = typeof z === 'string' ? Uint8Array.from(z, c => c.charCodeAt(0)) : z; aus.push(t); lang += t.length; };
    const objekt = (k, strom) => { orte.push(lang); schreib(`${orte.length} 0 obj\n${strom ? k.replace('>>', `/Length ${strom.length} >>`) : k}\n`); if (strom) { schreib('stream\n'); schreib(strom); schreib('\nendstream\n'); } schreib('endobj\n'); };
    const schrift = n => `<< /Type /Font /Subtype /Type1 /BaseFont /${n} /Encoding /WinAnsiEncoding >>`;
    schreib('%PDF-1.4\n%\xe2\xe3\xcf\xd3\n');
    objekt('<< /Type /Catalog /Pages 2 0 R /Lang (de-DE) >>');
    objekt(`<< /Type /Pages /Count ${seiten.length} /Kids [${seiten.map((_, i) => `${6 + i * 2} 0 R`).join(' ')}] /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> /XObject << /B 5 0 R >> >> >>`);
    objekt(schrift('Helvetica')); objekt(schrift('Helvetica-Bold'));
    objekt(`<< /Type /XObject /Subtype /Image /Width ${bild.b} /Height ${bild.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode >>`, bild.daten);
    seiten.forEach((z, i) => { objekt(`<< /Type /Page /Parent 2 0 R /Contents ${7 + i * 2} 0 R >>`); objekt('<< >>', z.join('\n')); });
    const tafel = lang; schreib(`xref\n0 ${orte.length + 1}\n0000000000 65535 f \n${orte.map(o => String(o).padStart(10, '0') + ' 00000 n \n').join('')}trailer\n<< /Size ${orte.length + 1} /Root 1 0 R >>\nstartxref\n${tafel}\n%%EOF\n`);
    return new Blob(aus, { type: 'application/pdf' });
  }
  return { word, pdf };
})();
