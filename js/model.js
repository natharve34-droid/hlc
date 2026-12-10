/* Project data model: loops, people, days, log, meta.
 * Every record has a stable id + updatedAt + updatedBy. Merging is item by
 * item, newest updatedAt wins. */
(function (R) {
  'use strict';
  const C = () => window.RBE_CONFIG;

  R.TYPES = ['AI', 'DI', 'AO', 'DO'];
  R.STATUSES = ['Not Started', 'In Progress', 'Passed', 'Failed', 'Issue', 'N/A'];
  R.DONE_STATUSES = ['Passed', 'N/A'];
  R.COLLECTIONS = ['loops', 'people', 'days', 'log'];

  // Fields of a loop that hold content (copied on merge, hashed for Excel-edit detection)
  R.LOOP_CONTENT = ['tag', 'desc', 'type', 'panel', 'slot', 'rangeLo', 'rangeHi', 'units',
    'r4', 'r12', 'r20', 'wireBreak', 'offState', 'onState', 'comment', 'issue', 'status'];

  R.newProject = function (fields, me) {
    const t = R.nowIso();
    return {
      meta: {
        id: 'meta', schema: 1, projectId: R.uid('p'),
        name: fields.name || 'New project', client: fields.client || '', site: fields.site || '',
        jobNo: fields.jobNo || '', tolPct: fields.tolPct != null ? fields.tolPct : C().defaultTolerancePct,
        createdAt: t, createdBy: me.name, updatedAt: t, updatedBy: me.name
      },
      loops: {}, people: {}, days: {}, log: {}
    };
  };

  R.newLoop = function (f, me) {
    const t = R.nowIso();
    return Object.assign({
      id: R.uid('L'), tag: '', desc: '', type: 'AI', panel: '', slot: '',
      rangeLo: '', rangeHi: '', units: '', tolPct: null,
      dayId: '', assigneeId: '',
      r4: '', r12: '', r20: '', wireBreak: '', offState: '', onState: '',
      comment: '', issue: '', status: 'Not Started', statusManual: false,
      enteredBy: '', enteredAt: '', updatedBy: me.name, updatedAt: t,
      ipBy: '', ipAt: '', deleted: false
    }, f);
  };

  /* ---------- acceptance bands (same rule as the TIA AWL generator) ---------- */
  // Band at 4/12/20 mA = 0/50/100 % of range  +/- tol% of span.
  R.bands = function (loop, project) {
    if (loop.type !== 'AI' && loop.type !== 'AO') return null;
    const lo = R.parseNum(loop.rangeLo), hi = R.parseNum(loop.rangeHi);
    if (!isFinite(lo) || !isFinite(hi) || hi === lo) return null;
    const tolPct = loop.tolPct != null && loop.tolPct !== '' ? Number(loop.tolPct) : Number(project.meta.tolPct);
    const span = hi - lo, tol = Math.abs(span) * tolPct / 100;
    const dp = Math.max(0, Math.min(4, Math.ceil(-Math.log10(tol || 1)) + 1));
    const mk = pct => { const v = lo + span * pct; return { nominal: v, min: v - tol, max: v + tol }; };
    return { dp, tol, tolPct, b4: mk(0), b12: mk(0.5), b20: mk(1) };
  };
  R.fmtN = (v, dp) => (Math.round(v * Math.pow(10, dp)) / Math.pow(10, dp)).toFixed(dp);
  R.bandText = (b, dp) => b ? `${R.fmtN(b.min, dp)} – ${R.fmtN(b.max, dp)}` : '';

  // 'pass' | 'fail' | '' (blank) | 'bad' (not a number)
  R.checkReading = function (value, band) {
    if (value === '' || value == null) return '';
    const n = R.parseNum(value);
    if (!isFinite(n)) return 'bad';
    if (!band) return 'pass';
    const eps = 1e-9 * Math.max(1, Math.abs(band.nominal));
    return n >= band.min - eps && n <= band.max + eps ? 'pass' : 'fail';
  };

  R.requiredFields = t => (t === 'AI' ? ['r4', 'r12', 'r20', 'wireBreak'] : t === 'AO' ? ['r4', 'r12', 'r20'] : ['offState', 'onState']);

  R.autoStatus = function (loop, project) {
    const req = R.requiredFields(loop.type);
    let filled = 0, fail = false;
    const b = R.bands(loop, project);
    for (const f of req) {
      const v = loop[f];
      if (v === '' || v == null) continue;
      filled++;
      if (f === 'r4' || f === 'r12' || f === 'r20') {
        const c = R.checkReading(v, b && b['b' + f.slice(1)]);
        if (c === 'fail' || c === 'bad') fail = true;
      } else if (v === 'Fail') fail = true;
    }
    if (!loop.type || req.length === 0) return 'Not Started';
    if (fail) return 'Failed';
    if (filled === req.length) return 'Passed';
    if (filled > 0 || (loop.comment || '').trim()) return 'In Progress';
    return 'Not Started';
  };

  /* ---------- edits (all go through here so pending + log stay right) ---------- */
  const LABEL = {
    tag: 'Tag', desc: 'Description', type: 'Type', panel: 'Panel/RIO', slot: 'Slot/Ch', rangeLo: 'Range Low',
    rangeHi: 'Range High', units: 'Units', r4: '4 mA', r12: '12 mA', r20: '20 mA', wireBreak: 'Wire Break',
    offState: 'OFF State', onState: 'ON State', comment: 'Comment', issue: 'Issue', status: 'Status',
    dayId: 'Test Day', assigneeId: 'Assigned To', tolPct: 'Tolerance %', ipBy: 'In Progress By'
  };
  R.FIELD_LABEL = LABEL;

  // Apply field changes to one loop. Returns true if anything changed.
  R.editLoop = function (S, loopId, changes, opts) {
    opts = opts || {};
    const p = S.project, me = S.me, loop = p.loops[loopId];
    if (!loop) return false;
    const t = R.nowIso();
    const parts = [];
    for (const k of Object.keys(changes)) {
      const nv = changes[k] == null ? '' : changes[k];
      if (String(loop[k] == null ? '' : loop[k]) === String(nv)) continue;
      if (!opts.silent && k !== 'ipBy' && k !== 'ipAt') parts.push(`${LABEL[k] || k}: ${R.showVal(S, k, loop[k])} → ${R.showVal(S, k, nv)}`);
      loop[k] = nv;
    }
    if (!parts.length && !opts.force && !Object.keys(changes).some(k => k === 'ipBy' || k === 'ipAt')) return false;
    const testing = ['r4', 'r12', 'r20', 'wireBreak', 'offState', 'onState'].some(k => k in changes);
    if (testing && !loop.enteredBy) { loop.enteredBy = me.name; loop.enteredAt = t; }
    if (!('status' in changes) && !loop.statusManual) loop.status = R.autoStatus(loop, p);
    if (testing && (loop.status === 'Passed' || loop.status === 'Failed') && loop.ipBy) { loop.ipBy = ''; loop.ipAt = ''; }
    loop.updatedAt = t; loop.updatedBy = me.name;
    R.markPending(S, 'loops', loopId);
    if (parts.length) R.addLog(S, loop.tag, loopId, parts.join('; '));
    return true;
  };

  R.showVal = function (S, k, v) {
    if (v === '' || v == null) return '(blank)';
    if (k === 'dayId') { const d = S.project.days[v]; return d ? R.dayName(d) : v; }
    if (k === 'assigneeId') { const pp = S.project.people[v]; return pp ? pp.name : v; }
    return String(v);
  };

  R.addLog = function (S, tag, loopId, change) {
    const e = { id: R.uid('g'), t: R.nowIso(), by: S.me.name, tag: tag || '', loopId: loopId || '', change, updatedAt: '' };
    e.updatedAt = e.t;
    S.project.log[e.id] = e;
    R.markPending(S, 'log', e.id);
  };

  R.upsert = function (S, coll, rec, logText) {
    rec.updatedAt = R.nowIso(); rec.updatedBy = S.me.name;
    S.project[coll][rec.id] = rec;
    R.markPending(S, coll, rec.id);
    if (logText) R.addLog(S, '', '', logText);
  };
  R.editMeta = function (S, changes) {
    Object.assign(S.project.meta, changes);
    S.project.meta.updatedAt = R.nowIso(); S.project.meta.updatedBy = S.me.name;
    R.markPending(S, 'meta', 'meta');
  };

  // pending: { "loops:L123": "<updatedAt of the version that must reach the file>" }
  R.markPending = function (S, coll, id) {
    const rec = coll === 'meta' ? S.project.meta : S.project[coll][id];
    S.pending[coll + ':' + id] = rec.updatedAt;
  };
  R.getRec = (proj, key) => {
    const i = key.indexOf(':'), coll = key.slice(0, i), id = key.slice(i + 1);
    return coll === 'meta' ? proj.meta : (proj[coll] || {})[id];
  };

  /* ---------- merge ---------- */
  // Merge remote (just downloaded) into local. Newest updatedAt wins per item.
  // Returns { project, pending, lost: [ {tag, by} ], changed: n }.
  R.merge = function (local, remote, pending) {
    const out = R.clone(remote);
    const newPending = Object.assign({}, pending);
    const lost = [];
    let changed = 0;
    const cmp = (a, b) => (a.updatedAt || '') < (b.updatedAt || '') ? -1 : (a.updatedAt || '') > (b.updatedAt || '') ? 1 : 0;

    const one = (coll, id, L, Rm, put) => {
      const key = coll + ':' + id;
      if (!Rm) { put(L); newPending[key] = L.updatedAt; return; }      // only we have it -> must push
      if (!L) { changed++; return; }                                   // only remote has it -> take remote
      const c = cmp(L, Rm);
      if (c > 0) { put(L); newPending[key] = L.updatedAt; return; }    // ours is newer -> keep & (re)push
      if (c < 0) {                                                     // theirs is newer -> take theirs
        changed++;
        if (pending[key] && coll === 'loops' && !sameContent(L, Rm)) lost.push({ tag: Rm.tag || L.tag, by: Rm.updatedBy, id });
        delete newPending[key];
        return;
      }
      delete newPending[key];                                          // identical version already in file
    };
    one('meta', 'meta', local.meta, remote.meta, v => { out.meta = R.clone(v); });
    for (const coll of R.COLLECTIONS) {
      const L = local[coll] || {}, Rm = remote[coll] || {};
      out[coll] = out[coll] || {};
      const ids = new Set([...Object.keys(L), ...Object.keys(Rm)]);
      for (const id of ids) one(coll, id, L[id], Rm[id], v => { out[coll][id] = R.clone(v); });
    }
    return { project: out, pending: newPending, lost, changed };
  };
  function sameContent(a, b) {
    return R.LOOP_CONTENT.every(k => String(a[k] == null ? '' : a[k]) === String(b[k] == null ? '' : b[k]))
      && a.dayId === b.dayId && a.assigneeId === b.assigneeId;
  }

  // After a successful upload of `snapshot`, clear pending entries whose exact version was uploaded.
  R.clearUploaded = function (pending, snapshot) {
    for (const key of Object.keys(pending)) {
      const rec = R.getRec(snapshot, key);
      if (rec && rec.updatedAt === pending[key]) delete pending[key];
    }
  };

  /* ---------- input hardening ----------
   * Everything read from the Excel file (or the device cache) passes through
   * here before the app uses it: ids must be plain [A-Za-z0-9_-], enums must be
   * known values, numbers must be numbers, text has control characters removed
   * and is length-capped. This blocks script injection via a crafted file and
   * prototype-pollution keys such as "__proto__". */
  const ID_RE = /^[A-Za-z0-9_-]{1,64}$/;
  const BAD_KEYS = new Set(['__proto__', 'constructor', 'prototype', 'hasOwnProperty', 'toString', 'valueOf']);
  R.validId = v => typeof v === 'string' && ID_RE.test(v) && !BAD_KEYS.has(v);
  R.cleanText = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').slice(0, max || 2000);
  const ISO_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,3})?Z$/;
  const iso = v => (typeof v === 'string' && ISO_RE.test(v)) ? v : '';
  const oneOf = (v, list, dflt) => list.includes(v) ? v : dflt;
  const num = (v, dflt) => { const n = Number(v); return v !== '' && v != null && isFinite(n) ? n : dflt; };
  R.sanitizeProject = function (p) {
    const T = R.cleanText, out = { meta: {}, loops: {}, people: {}, days: {}, log: {} };
    const m = p && p.meta || {};
    out.meta = {
      id: 'meta', schema: 1, projectId: R.validId(m.projectId) ? m.projectId : R.uid('p'),
      name: T(m.name, 200) || 'Project', client: T(m.client, 200), site: T(m.site, 200), jobNo: T(m.jobNo, 100),
      tolPct: Math.min(50, Math.max(0.001, num(m.tolPct, window.RBE_CONFIG.defaultTolerancePct))),
      createdAt: iso(m.createdAt), createdBy: T(m.createdBy, 200), updatedAt: iso(m.updatedAt) || '1970-01-01T00:00:00.000Z', updatedBy: T(m.updatedBy, 200)
    };
    for (const [k, x] of Object.entries(p && p.people || {})) {
      if (!R.validId(k) || !x || x.id !== k) continue;
      out.people[k] = { id: k, name: T(x.name, 200) || '(no name)', email: T(x.email, 254).toLowerCase(), role: T(x.role, 100),
        createdAt: iso(x.createdAt), updatedAt: iso(x.updatedAt) || '1970-01-01T00:00:00.000Z', updatedBy: T(x.updatedBy, 200), deleted: !!x.deleted };
    }
    for (const [k, d] of Object.entries(p && p.days || {})) {
      if (!R.validId(k) || !d || d.id !== k) continue;
      out.days[k] = { id: k, date: /^\d{4}-\d{2}-\d{2}$/.test(d.date || '') ? d.date : '', label: T(d.label, 200), notes: T(d.notes, 500),
        peopleIds: Array.isArray(d.peopleIds) ? d.peopleIds.filter(R.validId).slice(0, 50) : [],
        createdAt: iso(d.createdAt), updatedAt: iso(d.updatedAt) || '1970-01-01T00:00:00.000Z', updatedBy: T(d.updatedBy, 200), deleted: !!d.deleted };
    }
    for (const [k, l] of Object.entries(p && p.loops || {})) {
      if (!l) continue;
      const id = R.validId(k) && l.id === k ? k : R.uid('L');
      out.loops[id] = {
        id, tag: T(l.tag, 100), desc: T(l.desc, 500), type: oneOf(l.type, R.TYPES, 'AI'), panel: T(l.panel, 100), slot: T(l.slot, 50),
        rangeLo: T(l.rangeLo, 30), rangeHi: T(l.rangeHi, 30), units: T(l.units, 30),
        tolPct: l.tolPct === null || l.tolPct === undefined || l.tolPct === '' ? null : num(l.tolPct, null),
        dayId: R.validId(l.dayId) ? l.dayId : '', assigneeId: R.validId(l.assigneeId) ? l.assigneeId : '',
        r4: T(l.r4, 30), r12: T(l.r12, 30), r20: T(l.r20, 30),
        wireBreak: oneOf(l.wireBreak, ['', 'Pass', 'Fail', 'N/A'], ''), offState: oneOf(l.offState, ['', 'Pass', 'Fail'], ''), onState: oneOf(l.onState, ['', 'Pass', 'Fail'], ''),
        comment: T(l.comment, 2000), issue: T(l.issue, 2000), status: oneOf(l.status, R.STATUSES, 'Not Started'), statusManual: !!l.statusManual,
        enteredBy: T(l.enteredBy, 200), enteredAt: iso(l.enteredAt), updatedBy: T(l.updatedBy, 200), updatedAt: iso(l.updatedAt) || '1970-01-01T00:00:00.000Z',
        ipBy: T(l.ipBy, 200), ipAt: iso(l.ipAt), deleted: !!l.deleted
      };
    }
    for (const [k, e] of Object.entries(p && p.log || {})) {
      if (!R.validId(k) || !e) continue;
      const t = iso(e.t); if (!t) continue;
      out.log[k] = { id: k, t, by: T(e.by, 200), tag: T(e.tag, 100), loopId: R.validId(e.loopId) ? e.loopId : '', change: T(e.change, 4000), updatedAt: t };
    }
    return out;
  };

  /* ---------- helpers for views / reports ---------- */
  R.liveLoops = p => Object.values(p.loops).filter(l => !l.deleted);
  R.livePeople = p => Object.values(p.people).filter(x => !x.deleted).sort((a, b) => a.name.localeCompare(b.name));
  R.liveDays = p => Object.values(p.days).filter(x => !x.deleted).sort((a, b) => (a.date || '').localeCompare(b.date || '') || (a.label || '').localeCompare(b.label || ''));
  R.dayName = d => d ? [d.date ? R.fmtDate(d.date) : '', d.label].filter(Boolean).join(' · ') || 'Day' : '';
  R.dayCellText = d => d ? [d.date, d.label].filter(Boolean).join(' ') : '';
  R.isDone = l => R.DONE_STATUSES.includes(l.status);
  R.claimActive = l => l.ipBy && l.ipAt && (R.nowMs() - Date.parse(l.ipAt)) < window.RBE_CONFIG.claimMinutes * 60000;

  R.sortLoops = function (arr) {
    const ord = { AI: 0, DI: 1, AO: 2, DO: 3 };
    return arr.sort((a, b) => (ord[a.type] - ord[b.type]) || String(a.panel).localeCompare(String(b.panel), undefined, { numeric: true })
      || String(a.slot).localeCompare(String(b.slot), undefined, { numeric: true }) || String(a.tag).localeCompare(String(b.tag), undefined, { numeric: true }));
  };

  R.stats = function (loops) {
    const s = { total: loops.length, done: 0, passed: 0, failed: 0, issue: 0, na: 0, inProgress: 0, notStarted: 0 };
    for (const l of loops) {
      if (R.isDone(l)) s.done++;
      if (l.status === 'Passed') s.passed++; else if (l.status === 'Failed') s.failed++;
      else if (l.status === 'Issue') s.issue++; else if (l.status === 'N/A') s.na++;
      else if (l.status === 'In Progress') s.inProgress++; else s.notStarted++;
    }
    s.outstanding = s.total - s.done;
    s.pct = s.total ? s.done / s.total : 0;
    return s;
  };
  R.groupBy = function (arr, fn) {
    const m = new Map();
    for (const x of arr) { const k = fn(x); if (!m.has(k)) m.set(k, []); m.get(k).push(x); }
    return m;
  };
})(window.RBE);
