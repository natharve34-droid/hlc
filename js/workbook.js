/* The project Excel file: build it (ExcelJS) and read it back.
 *
 * Sheets: Summary, Loops, Plan, People, Log (all generated, formatted) and
 * "_rbe" (veryHidden) which holds the sync data: meta, people, days and, for
 * every loop, its ids, timestamps and a hash of the row as the app wrote it.
 *
 * The Loops sheet is the source of truth for loop CONTENT and is read back by
 * header name. If a row's hash no longer matches, somebody edited it by hand
 * in Excel: that row is treated as a new change made at the file's
 * lastModifiedDateTime by the file's lastModifiedBy user. */
(function (R) {
  'use strict';

  const LOOP_COLS = [
    // header,          key / getter,   width
    ['Loop ID', 'id', 13], ['Tag', 'tag', 18], ['Description', 'desc', 36], ['Type', 'type', 7],
    ['Panel/RIO', 'panel', 12], ['Slot/Ch', 'slot', 10], ['Range Low', 'rangeLo', 10], ['Range High', 'rangeHi', 10],
    ['Units', 'units', 9], ['Band 4 mA', 'band4', 17], ['Band 12 mA', 'band12', 17], ['Band 20 mA', 'band20', 17],
    ['Test Day', 'dayText', 16], ['Assigned To', 'assigneeText', 16],
    ['4 mA Reading', 'r4', 12], ['12 mA Reading', 'r12', 12], ['20 mA Reading', 'r20', 12],
    ['Wire Break', 'wireBreak', 11], ['OFF State', 'offState', 10], ['ON State', 'onState', 10],
    ['Comment', 'comment', 32], ['Issue', 'issue', 28], ['Status', 'status', 13],
    ['Entered By', 'enteredBy', 16], ['Entered At', 'enteredAtText', 17], ['Updated By', 'updatedBy', 16],
    ['Updated At', 'updatedAtText', 17], ['In Progress By', 'ipBy', 16], ['In Progress At', 'ipAtText', 17]
  ];
  // Columns whose content is hashed to detect manual edits in Excel.
  const HASHED = ['tag', 'desc', 'type', 'panel', 'slot', 'rangeLo', 'rangeHi', 'units', 'dayText', 'assigneeText',
    'r4', 'r12', 'r20', 'wireBreak', 'offState', 'onState', 'comment', 'issue', 'status'];

  const FILL = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + c } });
  const STATUS_FILL = { 'Passed': 'C6EFCE', 'Failed': 'FFC7CE', 'In Progress': 'FFEB9C', 'Issue': 'F8CBAD', 'N/A': 'D9D9D9', 'Not Started': 'FFFFFF' };
  const STATUS_FONT = { 'Passed': '006100', 'Failed': '9C0006', 'In Progress': '7F6000', 'Issue': '843C0C', 'N/A': '404040', 'Not Started': '404040' };
  const NAVY = '0F2A44', TEAL = '1F7A8C', LIGHT = 'EAF1F7', BORDER = { style: 'thin', color: { argb: 'FFBFCAD6' } };
  const ALLB = { top: BORDER, left: BORDER, bottom: BORDER, right: BORDER };

  // How a model value goes into a cell: numeric text -> number, otherwise text.
  function cellValue(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return v;
    const s = R.cleanText(v, 32000);   // strings are always written as text, never as formulas
    if (/^[-+]?(\d+\.?\d*|\.\d+)$/.test(s.trim()) && s.trim().length < 15) return Number(s.trim());
    return s;
  }
  // Normalised text of a cell value (used for both writing and reading so hashes match).
  function norm(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') return String(v);
    if (v instanceof Date) return v.toISOString();
    if (typeof v === 'object') {
      if (v.richText) return v.richText.map(t => t.text).join('').trim();
      if ('result' in v) return norm(v.result);
      if (v.text !== undefined) return norm(v.text);
      if (v.error) return '';
    }
    return String(v).trim();
  }
  function rowHash(vals) { return R.hash(HASHED.map(k => vals[k]).join('\u0001')); }

  function loopRowValues(l, p) {
    const b = R.bands(l, p);
    const day = p.days[l.dayId], person = p.people[l.assigneeId];
    return {
      id: l.id, tag: l.tag, desc: l.desc, type: l.type, panel: l.panel, slot: l.slot,
      rangeLo: l.rangeLo, rangeHi: l.rangeHi, units: l.units,
      band4: b ? R.bandText(b.b4, b.dp) : '', band12: b ? R.bandText(b.b12, b.dp) : '', band20: b ? R.bandText(b.b20, b.dp) : '',
      dayText: day && !day.deleted ? R.dayCellText(day) : '', assigneeText: person && !person.deleted ? person.name : '',
      r4: l.r4, r12: l.r12, r20: l.r20, wireBreak: l.wireBreak, offState: l.offState, onState: l.onState,
      comment: l.comment, issue: l.issue, status: l.status,
      enteredBy: l.enteredBy, enteredAtText: R.fmtTime(l.enteredAt), updatedBy: l.updatedBy,
      updatedAtText: R.fmtTime(l.updatedAt), ipBy: R.claimActive(l) ? l.ipBy : '', ipAtText: R.claimActive(l) ? R.fmtTime(l.ipAt) : ''
    };
  }

  function headerRow(ws, headers, color) {
    const row = ws.getRow(1);
    headers.forEach((h, i) => {
      const c = row.getCell(i + 1);
      c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = FILL(color || NAVY);
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; c.border = ALLB;
    });
    row.height = 30;
  }
  const bar = pct => '█'.repeat(Math.round(pct * 10)) + '░'.repeat(10 - Math.round(pct * 10));

  /* ------------------------------------------------------------------ build */
  R.buildWorkbook = async function (p) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'RBE Loop Check Tracker';
    wb.created = new Date(p.meta.createdAt || Date.now());
    wb.modified = new Date();
    const loops = R.sortLoops(R.liveLoops(p));
    const people = R.livePeople(p), days = R.liveDays(p);

    /* ---- Summary ---- */
    const sm = wb.addWorksheet('Summary', { properties: { tabColor: { argb: 'FF' + NAVY } }, views: [{ showGridLines: false }] });
    sm.columns = [{ width: 34 }, { width: 16 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 11 }, { width: 13 }, { width: 13 }, { width: 24 }];
    const PRINT = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 } };
    sm.pageSetup = PRINT;
    sm.mergeCells('A1:J1');
    sm.getCell('A1').value = 'Loop Verification Progress — ' + p.meta.name;
    sm.getCell('A1').font = { size: 16, bold: true, color: { argb: 'FFFFFFFF' } };
    sm.getCell('A1').fill = FILL(NAVY);
    sm.getCell('A1').alignment = { vertical: 'middle', indent: 1 };
    sm.getRow(1).height = 32;
    const all = R.stats(loops);
    const info = [['Client', p.meta.client], ['Site', p.meta.site], ['Job No.', p.meta.jobNo],
      ['Analog tolerance', '± ' + p.meta.tolPct + ' % of range'], ['File generated', R.fmtTime(R.nowIso()) + ' by ' + (p.meta._savedBy || '')],
      ['Loops in scope (spares excluded)', all.total], ['Complete (Passed or N/A)', all.done], ['Outstanding', all.outstanding],
      ['Overall complete', all.pct]];
    let r = 3;
    for (const [k, v] of info) {
      sm.getCell(r, 1).value = k; sm.getCell(r, 1).font = { bold: true, color: { argb: 'FF' + NAVY } };
      sm.getCell(r, 2).value = v === '' || v == null ? '—' : v;
      sm.mergeCells(r, 2, r, 5);
      r++;
    }
    const pc = sm.getCell(r - 1, 2); pc.numFmt = '0.0%'; pc.font = { bold: true, size: 14, color: { argb: 'FF006100' } };
    sm.getCell(r - 1, 6).value = bar(all.pct); sm.getCell(r - 1, 6).font = { color: { argb: 'FF2E8B57' } };
    sm.mergeCells(r - 1, 6, r - 1, 10);
    r++;

    const table = (title, headers, rows, widthsPct) => {
      sm.mergeCells(r, 1, r, headers.length);
      const t = sm.getCell(r, 1); t.value = title; t.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }; t.fill = FILL(TEAL);
      r++;
      headers.forEach((h, i) => {
        const c = sm.getCell(r, i + 1); c.value = h; c.font = { bold: true }; c.fill = FILL(LIGHT); c.border = ALLB;
        c.alignment = { horizontal: i ? 'center' : 'left', wrapText: true };
      });
      r++;
      for (const row of rows) {
        row.forEach((v, i) => {
          const c = sm.getCell(r, i + 1); c.value = v; c.border = ALLB;
          if (i === widthsPct) { c.numFmt = '0%'; c.alignment = { horizontal: 'center' }; }
          else if (i === widthsPct + 1) { c.font = { color: { argb: 'FF2E8B57' } }; }
          else if (i > 0) c.alignment = { horizontal: 'center' };
        });
        r++;
      }
      r++;
    };
    const statRow = (name, arr) => { const s = R.stats(arr); return [name, s.total, s.done, s.passed, s.failed, s.issue, s.outstanding, s.pct, bar(s.pct)]; };
    const H = ['', 'Total', 'Done', 'Passed', 'Failed', 'Issue', 'Outstanding', '% Complete', 'Progress'];
    table('Progress by type', ['Type'].concat(H.slice(1)), R.TYPES.map(t => statRow(t, loops.filter(l => l.type === t))), 7);
    const byPanel = R.groupBy(loops, l => l.panel || '(no panel)');
    table('Progress by Panel / RIO', ['Panel / RIO'].concat(H.slice(1)),
      [...byPanel.keys()].sort((a, b) => a.localeCompare(b, undefined, { numeric: true })).map(k => statRow(k, byPanel.get(k))), 7);
    const dayRows = days.map(d => {
      const arr = loops.filter(l => l.dayId === d.id);
      const s = R.stats(arr);
      const names = (d.peopleIds || []).map(id => p.people[id] && p.people[id].name).filter(Boolean).join(', ');
      return [R.dayCellText(d) || 'Day', names, s.total, s.done, s.failed + s.issue, s.outstanding, s.pct, bar(s.pct)];
    });
    const un = loops.filter(l => !l.dayId || !p.days[l.dayId] || p.days[l.dayId].deleted);
    if (un.length) { const s = R.stats(un); dayRows.push(['Not scheduled', '', s.total, s.done, s.failed + s.issue, s.outstanding, s.pct, bar(s.pct)]); }
    table('Per day', ['Day', 'People', 'Planned', 'Done', 'Fail/Issue', 'Outstanding', '% Complete', 'Progress'], dayRows, 6);
    // Tests done per person per day (by "Entered At" date)
    const doneBy = R.groupBy(loops.filter(l => l.enteredBy), l => (l.enteredAt || '').slice(0, 10) + '\u0001' + l.enteredBy);
    table('Loops tested per person per day', ['Date', 'Person', 'Tested', 'Passed', 'Failed'],
      [...doneBy.keys()].sort().map(k => {
        const [d, who] = k.split('\u0001'); const arr = doneBy.get(k);
        return [d, who, arr.length, arr.filter(l => l.status === 'Passed').length, arr.filter(l => l.status === 'Failed').length];
      }), 99);

    /* ---- Loops ---- */
    const ws = wb.addWorksheet('Loops', { properties: { tabColor: { argb: 'FF' + TEAL } }, views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }] });
    ws.columns = LOOP_COLS.map(([h, k, w]) => ({ key: k, width: w }));
    headerRow(ws, LOOP_COLS.map(c => c[0]));
    const loopsMeta = {};
    loops.forEach((l, i) => {
      const vals = loopRowValues(l, p);
      const row = ws.getRow(i + 2);
      const normVals = {};
      LOOP_COLS.forEach(([h, k], ci) => {
        const v = cellValue(vals[k]);
        row.getCell(ci + 1).value = v;
        normVals[k] = norm(v);
      });
      const b = R.bands(l, p);
      ['r4', 'r12', 'r20'].forEach(k => {
        const chk = R.checkReading(l[k], b && b['b' + k.slice(1)]);
        if (chk) row.getCell(ws.getColumn(k).number).fill = FILL(chk === 'pass' ? 'C6EFCE' : 'FFC7CE');
      });
      ['wireBreak', 'offState', 'onState'].forEach(k => {
        if (l[k] === 'Pass') row.getCell(ws.getColumn(k).number).fill = FILL('C6EFCE');
        if (l[k] === 'Fail') row.getCell(ws.getColumn(k).number).fill = FILL('FFC7CE');
      });
      const sc = row.getCell(ws.getColumn('status').number);
      sc.fill = FILL(STATUS_FILL[l.status] || 'FFFFFF'); sc.font = { bold: true, color: { argb: 'FF' + (STATUS_FONT[l.status] || '000000') } };
      row.getCell(1).font = { color: { argb: 'FF808080' }, size: 9 };
      row.getCell(2).font = { bold: true };
      loopsMeta[l.id] = {
        u: l.updatedAt, ub: l.updatedBy, h: rowHash(normVals), d: l.dayId || '', a: l.assigneeId || '',
        tol: l.tolPct, sm: !!l.statusManual, eb: l.enteredBy, ea: l.enteredAt, ipBy: l.ipBy, ipAt: l.ipAt
      };
    });
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: LOOP_COLS.length } };
    ws.pageSetup = Object.assign({}, PRINT, { printTitlesRow: '1:1' });
    for (let ci = 10; ci <= 12; ci++) ws.getColumn(ci).font = { color: { argb: 'FF555555' } };

    /* ---- Plan ---- */
    const pl = wb.addWorksheet('Plan', { views: [{ state: 'frozen', ySplit: 1 }] });
    const planH = ['Day', 'Date', 'Assigned People', 'AI', 'DI', 'AO', 'DO', 'Total', 'Done', 'Outstanding', '% Complete', 'Notes'];
    pl.columns = [18, 12, 30, 7, 7, 7, 7, 8, 8, 12, 12, 40].map(w => ({ width: w }));
    headerRow(pl, planH);
    const planRows = days.map(d => ({ d, arr: loops.filter(l => l.dayId === d.id) }));
    if (un.length) planRows.push({ d: { label: 'Not scheduled', date: '', peopleIds: [] }, arr: un });
    planRows.forEach(({ d, arr }, i) => {
      const s = R.stats(arr);
      const names = (d.peopleIds || []).map(id => p.people[id] && !p.people[id].deleted ? p.people[id].name : null).filter(Boolean).join(', ');
      const row = pl.getRow(i + 2);
      row.values = [d.label || '', d.date || '', names, ...R.TYPES.map(t => arr.filter(l => l.type === t).length), s.total, s.done, s.outstanding, s.pct, d.notes || ''];
      row.getCell(11).numFmt = '0%';
      row.getCell(11).fill = FILL(s.total && s.pct >= 1 ? 'C6EFCE' : s.pct > 0 ? 'FFEB9C' : 'FFFFFF');
      row.eachCell(c => { c.border = ALLB; });
    });
    pl.pageSetup = PRINT;
    pl.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: planH.length } };

    /* ---- People ---- */
    const pp = wb.addWorksheet('People', { views: [{ state: 'frozen', ySplit: 1 }] });
    pp.columns = [{ width: 26 }, { width: 34 }, { width: 18 }, { width: 18 }];
    headerRow(pp, ['Name', 'Email', 'Role', 'Added']);
    people.forEach((x, i) => { pp.getRow(i + 2).values = [x.name, x.email, x.role || '', R.fmtTime(x.createdAt || x.updatedAt)]; });

    /* ---- Log (append-only history) ---- */
    const lg = wb.addWorksheet('Log', { views: [{ state: 'frozen', ySplit: 1 }] });
    lg.columns = [{ width: 18 }, { width: 18 }, { width: 18 }, { width: 80 }, { width: 14 }, { width: 22 }];
    headerRow(lg, ['Time', 'Person', 'Tag', 'Change', 'Log ID', 'Time (UTC)']);
    Object.values(p.log).sort((a, b) => a.t.localeCompare(b.t)).forEach((e, i) => {
      const row = lg.getRow(i + 2);
      row.values = [R.fmtTime(e.t), e.by, e.tag, e.change, e.id, e.t];
      row.getCell(5).font = row.getCell(6).font = { color: { argb: 'FF999999' }, size: 8 };
    });
    lg.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 4 } };

    /* ---- hidden sync data ---- */
    const hd = wb.addWorksheet('_rbe');
    hd.state = 'veryHidden';
    const data = JSON.stringify({ schema: 1, meta: p.meta, people: p.people, days: p.days, loopsMeta,
      deletedLoops: Object.fromEntries(Object.values(p.loops).filter(l => l.deleted).map(l => [l.id, { u: l.updatedAt, ub: l.updatedBy, tag: l.tag }])) });
    hd.getCell('A1').value = 'RBE Loop Check Tracker sync data. Do not edit.';
    const CH = 30000;
    for (let i = 0, row = 2; i < data.length; i += CH, row++) hd.getCell(row, 1).value = data.slice(i, i + CH);

    wb.views = [{ activeTab: 0 }];
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: R.graph ? R.graph.XLSX_MIME : 'application/octet-stream' });
  };

  /* ------------------------------------------------------------------ read */
  // fileMeta: {lastModifiedDateTime, lastModifiedBy} of the file version being read.
  R.parseWorkbook = async function (buf, fileMeta) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const hd = wb.getWorksheet('_rbe');
    let hidden = null;
    if (hd) {
      let s = '';
      for (let row = 2; row <= hd.rowCount; row++) s += norm(hd.getCell(row, 1).value);
      try { hidden = JSON.parse(s); } catch (e) { hidden = null; }
    }
    if (!hidden) throw new Error('This Excel file is not an RBE Loop Check project (hidden data sheet missing).');
    const fileTime = (fileMeta && fileMeta.lastModifiedDateTime) || R.nowIso();
    const fileBy = ((fileMeta && fileMeta.lastModifiedBy && fileMeta.lastModifiedBy.user && fileMeta.lastModifiedBy.user.displayName) || 'Someone') + ' (Excel)';

    const p = { meta: hidden.meta, people: hidden.people || {}, days: hidden.days || {}, loops: {}, log: {} };
    const lm = hidden.loopsMeta || {};

    const ws = wb.getWorksheet('Loops');
    if (!ws) throw new Error('The "Loops" sheet is missing from this file.');
    // find columns by header name
    const colOf = {};
    ws.getRow(1).eachCell((c, ci) => {
      const h = norm(c.value).toLowerCase().replace(/\s+/g, ' ');
      const def = LOOP_COLS.find(([hh]) => hh.toLowerCase() === h);
      if (def) colOf[def[1]] = ci;
    });
    if (!colOf.tag) throw new Error('The "Loops" sheet has no "Tag" column.');

    const dayByText = new Map(), personByName = new Map();
    for (const d of Object.values(p.days)) if (!d.deleted) { dayByText.set(R.dayCellText(d).toLowerCase(), d.id); if (d.date) dayByText.set(d.date, d.id); if (d.label) dayByText.set(d.label.toLowerCase(), d.id); }
    for (const x of Object.values(p.people)) if (!x.deleted) { personByName.set(x.name.toLowerCase(), x.id); if (x.email) personByName.set(x.email.toLowerCase(), x.id); }

    const seen = new Set();
    for (let rn = 2; rn <= ws.rowCount; rn++) {
      const row = ws.getRow(rn);
      const vals = {};
      for (const [, k] of LOOP_COLS) vals[k] = colOf[k] ? norm(row.getCell(colOf[k]).value) : '';
      if (!vals.tag && !vals.id && !vals.desc) continue;   // empty row
      let id = vals.id;
      const m = R.validId(id) && Object.prototype.hasOwnProperty.call(lm, id) ? lm[id] : null;
      if (!R.validId(id) || seen.has(id)) id = R.uid('L');
      seen.add(id);
      const h = rowHash(vals);
      const loop = {
        id, tag: vals.tag, desc: vals.desc, type: (vals.type || '').toUpperCase(), panel: vals.panel, slot: vals.slot,
        rangeLo: vals.rangeLo, rangeHi: vals.rangeHi, units: vals.units,
        r4: vals.r4, r12: vals.r12, r20: vals.r20, wireBreak: vals.wireBreak, offState: vals.offState, onState: vals.onState,
        comment: vals.comment, issue: vals.issue, status: R.STATUSES.includes(vals.status) ? vals.status : 'Not Started',
        deleted: false
      };
      if (m && m.h === h) {
        Object.assign(loop, { dayId: m.d || '', assigneeId: m.a || '', tolPct: m.tol == null ? null : m.tol, statusManual: !!m.sm,
          enteredBy: m.eb || '', enteredAt: m.ea || '', updatedAt: m.u, updatedBy: m.ub, ipBy: m.ipBy || '', ipAt: m.ipAt || '' });
      } else {
        // Row added or edited by hand in Excel.
        const t = m && m.u && m.u >= fileTime ? new Date(Date.parse(m.u) + 1).toISOString() : fileTime;
        const dayId = dayByText.get(vals.dayText.toLowerCase()) || (m && vals.dayText && m.d) || '';
        const assigneeId = personByName.get(vals.assigneeText.toLowerCase()) || '';
        Object.assign(loop, { dayId, assigneeId, tolPct: m && m.tol != null ? m.tol : null,
          enteredBy: (m && m.eb) || vals.enteredBy || '', enteredAt: (m && m.ea) || '',
          updatedAt: t, updatedBy: fileBy, ipBy: '', ipAt: '' });
        if (!R.TYPES.includes(loop.type)) loop.type = R.guessType(loop.type) || 'AI';
        const auto = R.autoStatus(loop, p);
        loop.statusManual = vals.status !== '' && vals.status !== auto && R.STATUSES.includes(vals.status);
        if (!loop.statusManual) loop.status = auto;
      }
      p.loops[id] = loop;
    }
    // Loops the app wrote that are no longer in the sheet: deleted by hand -> tombstone.
    for (const [id, m] of Object.entries(lm)) {
      if (!R.validId(id) || !m) continue;
      if (!p.loops[id]) p.loops[id] = Object.assign(R.newLoop({ id }, { name: fileBy }), { deleted: true, updatedAt: fileTime > m.u ? fileTime : new Date(Date.parse(m.u) + 1).toISOString(), updatedBy: fileBy });
    }
    for (const [id, m] of Object.entries(hidden.deletedLoops || {})) {
      if (!R.validId(id) || !m) continue;
      if (!p.loops[id]) p.loops[id] = Object.assign(R.newLoop({ id, tag: m.tag || '' }, { name: m.ub }), { deleted: true, updatedAt: m.u, updatedBy: m.ub });
    }

    // Log sheet (append-only, read back by header)
    const lg = wb.getWorksheet('Log');
    if (lg) {
      const lc = {};
      lg.getRow(1).eachCell((c, ci) => { lc[norm(c.value).toLowerCase()] = ci; });
      for (let rn = 2; rn <= lg.rowCount; rn++) {
        const row = lg.getRow(rn);
        const g = k => lc[k] ? norm(row.getCell(lc[k]).value) : '';
        const change = g('change'); if (!change) continue;
        const lid = g('log id'); const id = R.validId(lid) ? lid : ('gx' + R.hash(g('time') + g('person') + g('tag') + change));
        const t = g('time (utc)') || fileTime;
        p.log[id] = { id, t, by: g('person'), tag: g('tag'), loopId: '', change, updatedAt: t };
      }
    }
    return R.sanitizeProject(p);
  };

  R.LOOP_COLS = LOOP_COLS;
})(window.RBE);
