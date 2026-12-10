/* IO list import (SheetJS) with a click-to-map column mapper.
 * Buckets points into AI / DI / AO / DO and leaves out spares. */
(function (R) {
  'use strict';

  R.IO_FIELDS = [
    { key: 'tag', label: 'Tag', required: true, guess: /^(tag|tag ?no\.?|tag ?name|instrument( tag)?|loop( tag)?|signal ?name)$/i },
    { key: 'desc', label: 'Description', guess: /desc|service|function|comment/i },
    { key: 'type', label: 'Signal type (AI/DI/AO/DO)', required: true, guess: /^(type|io ?type|signal ?type|i\/?o|sig|signal)$/i },
    { key: 'panel', label: 'Panel / RIO', guess: /panel|rio|cabinet|cab\b|station|node|rack/i },
    { key: 'slot', label: 'Slot', guess: /^slot|module|card/i },
    { key: 'ch', label: 'Channel', guess: /^ch|channel|point ?no/i },
    { key: 'rangeLo', label: 'Range low', guess: /(range|eng|scale).*(lo|min|0 ?%)|^(lo|min|low)( range)?$/i },
    { key: 'rangeHi', label: 'Range high', guess: /(range|eng|scale).*(hi|max|100 ?%)|^(hi|max|high)( range)?$/i },
    { key: 'units', label: 'Units', guess: /unit|eng ?u|uom/i }
  ];

  R.guessType = function (s) {
    s = String(s || '').toUpperCase().replace(/[_\-.]/g, ' ').trim();
    if (!s) return '';
    if (/^AI\b|\bAI$|\bAI\b|ANALOG(UE)? ?IN|^A ?I$|\bANA ?IN/.test(s)) return 'AI';
    if (/^AO\b|\bAO$|\bAO\b|ANALOG(UE)? ?OUT|\bANA ?OUT/.test(s)) return 'AO';
    if (/^DI\b|\bDI$|\bDI\b|DIGITAL ?IN|\bBI\b|BINARY ?IN|DISCRETE ?IN/.test(s)) return 'DI';
    if (/^DO\b|\bDO$|\bDO\b|DIGITAL ?OUT|\bBO\b|BINARY ?OUT|DISCRETE ?OUT/.test(s)) return 'DO';
    return '';
  };
  const isSpare = (tag, desc) => !String(tag || '').trim() || /\bspare\b/i.test(tag) || /\bspare\b/i.test(desc);

  R.readIoFile = async function (file) {
    if (file.size > 25 * 1024 * 1024) throw new Error('File is larger than 25 MB - is this really the IO list?');
    const buf = await file.arrayBuffer();
    // Guard for the known SheetJS 0.18.5 prototype-pollution issue (GHSA-4r6h-8v6p-xvw6):
    // if reading the file adds anything to the built-in Object prototype, undo it and reject the file.
    const protoBefore = new Set(Object.getOwnPropertyNames(Object.prototype));
    let wb;
    try { wb = XLSX.read(buf, { type: 'array', cellFormula: false, cellHTML: false, bookVBA: false }); }
    finally {
      const added = Object.getOwnPropertyNames(Object.prototype).filter(k => !protoBefore.has(k));
      added.forEach(k => { try { delete Object.prototype[k]; } catch (e) { } });
      if (added.length) throw new Error('This file was rejected because it contains unsafe content.');
    }
    const sheets = wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '', blankrows: false }) }));
    return { fileName: file.name, sheets };
  };

  // Pick the most likely header row: the first row in the top 20 that matches the most field guesses.
  R.guessHeaderRow = function (rows) {
    let best = 0, bestScore = -1;
    for (let i = 0; i < Math.min(rows.length, 20); i++) {
      const score = (rows[i] || []).filter(c => R.IO_FIELDS.some(f => f.guess.test(String(c).trim()))).length;
      if (score > bestScore) { best = i; bestScore = score; }
    }
    return best;
  };
  R.guessMapping = function (header) {
    const map = {}, used = new Set();
    for (const f of R.IO_FIELDS) {
      const i = header.findIndex((h, ci) => !used.has(ci) && f.guess.test(String(h).trim()));
      if (i >= 0) { map[f.key] = i; used.add(i); }
    }
    return map;
  };

  // rows + headerRow + map -> { loops: [...], spares, unknown: [{row, tag, type}] }
  R.bucketIo = function (rows, headerRow, map) {
    const out = { loops: [], spares: 0, unknown: [], counts: { AI: 0, DI: 0, AO: 0, DO: 0 } };
    const get = (r, k) => map[k] == null ? '' : r[map[k]];
    const txt = v => v == null ? '' : String(v).trim();
    for (let i = headerRow + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const tag = txt(get(r, 'tag')), desc = txt(get(r, 'desc'));
      if (!r.some(c => txt(c))) continue;
      if (isSpare(tag, desc)) { out.spares++; continue; }
      const type = R.guessType(get(r, 'type'));
      if (!type) { out.unknown.push({ row: i + 1, tag, type: txt(get(r, 'type')) }); continue; }
      const slot = txt(get(r, 'slot')), ch = txt(get(r, 'ch'));
      const isA = type === 'AI' || type === 'AO';
      out.loops.push({
        tag, desc, type, panel: txt(get(r, 'panel')),
        slot: slot && ch ? `${slot}/${ch}` : (slot || ch),
        rangeLo: isA ? txt(get(r, 'rangeLo')) : '', rangeHi: isA ? txt(get(r, 'rangeHi')) : '',
        units: isA ? txt(get(r, 'units')) : ''
      });
      out.counts[type]++;
    }
    return out;
  };
})(window.RBE);
