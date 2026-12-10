/* Sync engine: keeps the on-device project and the Excel file in OneDrive in step.
 *
 *   poll (every ~9 s while visible, and at once when the app comes to the front)
 *     -> GET item eTag/cTag  (cheap)
 *     -> only if the content tag changed: download via downloadUrl, parse, merge
 *   push (1.5 s after the last edit, and after every pull while changes are pending)
 *     -> build the whole workbook, PUT with If-Match: <eTag>
 *        412 -> someone saved first: pull + merge + try again
 *        423 -> file is open in desktop Excel: keep changes queued, warn, retry
 *   offline -> everything stays in IndexedDB, "Not synced (n)", pushed when back
 */
(function (R) {
  'use strict';
  const S = R.S = {
    me: null, ref: null, project: null, pending: {}, eTag: null, cTag: null,
    lastSync: null, notices: [], status: 'idle', lockedUntil: 0, error: ''
  };
  let busy = false, again = false, pollTimer = null;
  const listeners = [];
  R.sync = {};
  R.sync.on = fn => listeners.push(fn);
  const emit = (what, extra) => listeners.forEach(fn => { try { fn(what, extra); } catch (e) { console.error(e); } });

  R.sync.pendingCount = () => Object.keys(S.pending).length;

  function setStatus(st, err) {
    S.status = st; S.error = err || '';
    emit('status');
  }
  function isOffline(e) {
    if (!navigator.onLine) return true;
    if (e instanceof TypeError) return true;   // fetch() network failure
    const code = (e && (e.errorCode || e.code)) || '';
    return /network|no_network|timed_out|offline/i.test(code) || /Failed to fetch|NetworkError|Load failed/i.test(e && e.message || '');
  }

  async function persist() {
    if (!S.ref || !S.project) return;
    await R.store.save({
      driveId: S.ref.driveId, itemId: S.ref.itemId, name: S.ref.name, webUrl: S.ref.webUrl || '',
      project: S.project, pending: S.pending, eTag: S.eTag, cTag: S.cTag, lastSync: S.lastSync, notices: S.notices.slice(0, 50)
    });
  }
  R.sync.persist = persist;

  function notice(text, kind) {
    S.notices.unshift({ t: R.nowIso(), text, kind: kind || 'info' });
    S.notices = S.notices.slice(0, 50);
    R.toast(text, kind === 'warn' ? 'warn' : '', 8000);
  }

  // ------------------------------------------------------------------ open / close
  R.sync.open = async function (ref, opts) {
    opts = opts || {};
    R.sync.close();
    while (busy) await new Promise(r => setTimeout(r, 100));   // let an old project's sync finish
    S.ref = { driveId: ref.driveId, itemId: ref.itemId, name: ref.name || '', webUrl: ref.webUrl || '' };
    const saved = await R.store.load(ref.driveId, ref.itemId);
    if (saved && saved.project) {
      Object.assign(S, { project: R.sanitizeProject(saved.project), pending: saved.pending || {}, eTag: saved.eTag, cTag: saved.cTag, lastSync: saved.lastSync, notices: saved.notices || [] });
      S.ref.name = S.ref.name || saved.name; S.ref.webUrl = S.ref.webUrl || saved.webUrl;
      emit('project');
    } else {
      Object.assign(S, { project: null, pending: {}, eTag: null, cTag: null, lastSync: null, notices: [] });
    }
    if (opts.initial) {   // just created: we already hold the file's content
      S.project = opts.initial.project; S.eTag = opts.initial.eTag; S.cTag = opts.initial.cTag; S.lastSync = R.nowIso();
      await persist(); emit('project');
    }
    if (!S.project) {
      // First open on this device: must download.
      setStatus('loading');
      await cycle(true);
      if (!S.project) throw new Error(S.error || 'Could not open the project file.');
    } else {
      R.sync.kick();
    }
    ensureMe();
    R.store.addRecent({ driveId: S.ref.driveId, itemId: S.ref.itemId, name: S.ref.name || S.project.meta.name });
    startPolling();
    return S.project;
  };

  R.sync.close = function () {
    stopPolling();
    S.ref = null; S.project = null; S.pending = {}; S.eTag = S.cTag = null;
  };

  // Make sure the signed-in person is in the People list.
  function ensureMe() {
    if (!S.project || !S.me) return;
    const mine = Object.values(S.project.people).find(x => !x.deleted && x.email && x.email.toLowerCase() === S.me.email);
    if (!mine) {
      R.upsert(S, 'people', { id: R.uid('u'), name: S.me.name, email: S.me.email, role: '', createdAt: R.nowIso() }, `Added person ${S.me.name}`);
      R.sync.changed();
    }
  }
  R.sync.myPersonId = () => {
    if (!S.project || !S.me) return '';
    const x = Object.values(S.project.people).find(p => !p.deleted && p.email && p.email.toLowerCase() === S.me.email);
    return x ? x.id : '';
  };

  // ------------------------------------------------------------------ local edits
  const pushSoon = R.debounce(() => cycle(), window.RBE_CONFIG.saveDebounceMs);
  // Call after every local edit (model functions already updated S.pending).
  R.sync.changed = function () {
    persist();
    emit('local');
    setStatus(navigator.onLine ? 'pending' : 'offline');
    pushSoon();
  };
  R.sync.kick = () => { setTimeout(() => cycle(), 0); };

  // ------------------------------------------------------------------ the cycle
  async function pull() {
    const item = await R.graph.item(S.ref.driveId, S.ref.itemId);
    const url = item['@microsoft.graph.downloadUrl'];
    if (!url) throw new Error('No download URL returned for the file.');
    const buf = await R.graph.download(url);
    const remote = await R.parseWorkbook(buf, item);
    if (!S.ref || S.ref.itemId !== item.id) throw new Error('Project was closed');
    S.ref.name = item.name; S.ref.webUrl = item.webUrl;
    if (!S.project) {
      S.project = remote;
    } else {
      const m = R.merge(S.project, remote, S.pending);
      S.project = m.project;
      S.pending = m.pending;
      for (const l of m.lost) notice(`Your change to loop ${l.tag} was replaced by a newer change from ${l.by}.`, 'warn');
      if (m.changed) emit('remote', m.changed);
    }
    S.eTag = item.eTag; S.cTag = item.cTag;
    await persist();
    emit('project');
  }

  async function push() {
    if (Date.now() < S.lockedUntil) return 'locked';
    const snap = R.clone(S.project);
    snap.meta._savedBy = S.me ? S.me.name : '';
    setStatus('saving');
    const blob = await R.buildWorkbook(snap);
    const t0 = Date.now();
    let it;
    try {
      it = await R.graph.upload(S.ref.driveId, S.ref.itemId, blob, S.eTag);
    } catch (e) {
      const code = e.body && e.body.error && e.body.error.code || '';
      if (e.status === 412 || /resourceModified/i.test(code)) { S.cTag = null; return 'conflict'; }
      if (e.status === 423 || /locked/i.test(code)) {
        S.lockedUntil = Date.now() + window.RBE_CONFIG.lockedRetrySeconds * 1000;
        S.locked = true;
        setStatus('locked');
        setTimeout(() => R.sync.kick(), window.RBE_CONFIG.lockedRetrySeconds * 1000 + 200);
        return 'locked';
      }
      throw e;
    }
    R.setServerTime(it.lastModifiedDateTime, (t0 + Date.now()) / 2);
    S.eTag = it.eTag; S.cTag = it.cTag; S.locked = false; S.lockedUntil = 0;
    R.clearUploaded(S.pending, snap);
    S.lastSync = R.nowIso();
    await persist();
    return 'ok';
  }

  async function cycle(force) {
    if (!S.ref) return;
    if (busy) { again = true; return; }
    busy = true;
    try {
      for (let attempt = 0; attempt < 6; attempt++) {
        const tags = await R.graph.itemTags(S.ref.driveId, S.ref.itemId);
        if (force || !S.project || tags.cTag !== S.cTag) { force = false; await pull(); }
        else if (tags.eTag !== S.eTag) { S.eTag = tags.eTag; }
        if (!R.sync.pendingCount()) { S.lastSync = R.nowIso(); S.locked = false; break; }
        const r = await push();
        if (r === 'ok' && !R.sync.pendingCount()) break;
        if (r === 'locked') break;
        if (r === 'conflict' && attempt >= 2) await new Promise(res => setTimeout(res, 400 + Math.random() * 1200));
      }
      const n = R.sync.pendingCount();
      setStatus(S.locked ? 'locked' : n ? 'pending' : 'synced');
    } catch (e) {
      console.warn('sync', e);
      if (isOffline(e)) setStatus('offline');
      else if (e.status === 404) setStatus('error', 'The project file was not found. It may have been moved, renamed or deleted, or it is no longer shared with you.');
      else if (e.status === 403 || e.status === 401) setStatus('error', 'You do not have access to this file. Ask the owner to share it with you (edit permission).');
      else setStatus('error', e.message || String(e));
    } finally {
      busy = false;
      persist();
      if (again) { again = false; setTimeout(() => cycle(), 300); }
    }
  }
  R.sync.cycle = cycle;

  // ------------------------------------------------------------------ polling
  function startPolling() {
    stopPolling();
    pollTimer = setInterval(() => {
      if (document.visibilityState === 'visible' && navigator.onLine) cycle();
    }, window.RBE_CONFIG.pollSeconds * 1000);
  }
  function stopPolling() { if (pollTimer) clearInterval(pollTimer); pollTimer = null; }
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible' && S.ref) cycle();
    if (document.visibilityState === 'hidden' && S.ref) persist();
  });
  window.addEventListener('online', () => { if (S.ref) cycle(); });
  window.addEventListener('offline', () => { if (S.ref) setStatus('offline'); });
  window.addEventListener('focus', () => { if (S.ref) cycle(); });
})(window.RBE);
