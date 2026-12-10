/* All screens. Rendering is plain HTML strings + one delegated click handler (data-act="..."). */
(function (R) {
  'use strict';
  const S = R.S, esc = R.esc;
  const U = R.U = {
    view: 'home', tab: 'loops', detailId: null, listIds: [],
    f: { q: '', type: '', status: '', panel: '', day: '', mine: false, open: false },
    select: false, sel: new Set(), shown: 150
  };
  const $ = s => document.querySelector(s);
  const view = () => $('#view');
  const stCls = s => String(s || '').replace(/[^A-Za-z]/g, '');
  const statusBadge = s => `<span class="badge s-${stCls(s)}">${esc(s)}</span>`;
  const typeBadge = t => `<span class="badge t-${esc(t)}">${esc(t)}</span>`;
  const A = {};   // click actions
  R.ui = { A };

  /* ================================================================ chrome */
  R.ui.renderChrome = function () {
    const inProj = !!(S.project && S.ref) && U.view === 'project';
    $('#tabs').classList.toggle('hidden', !inProj);
    $('#syncPill').classList.toggle('hidden', !inProj);
    $('#projTitle').textContent = inProj ? S.project.meta.name : 'Site Loop Check';
    document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === U.tab && !U.detailId));
    R.ui.renderStatus();
  };
  R.ui.renderStatus = function () {
    const pill = $('#syncPill'), ban = $('#banner');
    const n = R.sync.pendingCount();
    const map = {
      synced: 'Synced ✓', saving: 'Saving…', loading: 'Loading…', pending: `Not synced (${n})`,
      offline: `Offline · not synced (${n})`, locked: `Not synced (${n})`, error: `Sync error (${n})`, idle: n ? `Not synced (${n})` : 'Synced ✓'
    };
    let st = S.status;
    if (st === 'synced' && n) st = 'pending';
    if (st === 'offline' && !n) map.offline = 'Offline';
    pill.textContent = map[st] || st;
    pill.className = 'pill ' + (st === 'idle' ? (n ? 'pending' : 'synced') : st) + (U.view === 'project' && S.project ? '' : ' hidden');
    let msg = '', cls = '';
    if (U.view === 'project' && S.project) {
      if (st === 'locked') { msg = '⚠ File is open in Excel — close it to sync. Your readings are kept on this device and will upload automatically.'; cls = 'locked'; }
      else if (st === 'offline') { msg = `📴 Offline — ${n} change(s) kept on this device. They upload automatically when the connection is back.`; cls = 'offline'; }
      else if (st === 'error') { msg = '⚠ ' + (S.error || 'Sync problem') + (n ? ` — ${n} change(s) kept on this device.` : ''); cls = 'error'; }
    }
    ban.className = 'banner ' + cls + (msg ? '' : ' hidden');
    ban.textContent = msg;
  };

  /* ================================================================ screens */
  R.ui.showMessage = function (html) { U.view = 'msg'; R.ui.renderChrome(); view().innerHTML = `<div class="center-screen">${html}</div>`; };

  R.ui.showSignIn = function () {
    U.view = 'signin'; R.ui.renderChrome();
    view().innerHTML = `<div class="center-screen">
      <div class="logo-big">RBE</div>
      <h1 class="page" style="margin-top:18px">Site Loop Check</h1>
      <p class="muted">Sign in with your Microsoft account to open a project.</p>
      <button class="btn primary block" data-act="signin">Sign in with Microsoft</button>
      <p class="small muted" style="margin-top:20px">Project data is stored only in the project's Excel file in OneDrive/SharePoint and on this device.</p></div>`;
  };

  /* ---------------- home / project picker ---------------- */
  R.ui.showHome = function (opts) {
    U.view = 'home'; U.detailId = null; R.ui.renderChrome();
    const recent = R.store.recent();
    view().innerHTML = `
      <h1 class="page">Projects</h1>
      <div class="card"><div class="row wrap"><div class="grow"><b>${esc(S.me.name)}</b><div class="small muted">${esc(S.me.email)}</div></div>
        <button class="btn small" data-act="signout">Sign out</button></div></div>
      <div class="card"><h2>Start</h2>
        <button class="btn primary block" data-act="newProject">＋ New project from an IO list</button></div>
      <div class="card"><h2>Recent on this device</h2>
        <div class="list projlist">${recent.length ? recent.map(r => `
          <div class="li" data-act="openRef" data-drive="${esc(r.driveId)}" data-item="${esc(r.itemId)}" data-name="${esc(r.name)}">
            <div class="grow"><div class="tag">${esc(r.name)}</div><div class="meta">Opened ${esc(R.ago(r.openedAt))}</div></div>
            <button class="btn small" data-act="forgetRecent" data-drive="${esc(r.driveId)}" data-item="${esc(r.itemId)}" title="Remove from this list">✕</button></div>`).join('')
          : '<div class="empty">No projects opened on this device yet.</div>'}</div></div>
      <div class="card"><h2>My projects <span class="small muted">(OneDrive › ${esc(window.RBE_CONFIG.projectFolder)})</span></h2>
        <div id="myList" class="list projlist"><div class="empty">Loading…</div></div></div>
      <div class="card"><h2>Shared with me</h2>
        <div id="sharedList" class="list projlist"><div class="empty"><button class="btn" data-act="loadShared">Find projects shared with me</button></div></div></div>
      <div class="card"><h2>Open from a link</h2>
        <p class="small muted">Paste a OneDrive/SharePoint share link to the project Excel file, or an app link.</p>
        <div class="row"><input type="url" id="shareUrl" placeholder="https://1drv.ms/x/…  or  https://onedrive.live.com/…" class="grow"><button class="btn teal" data-act="openLink">Open</button></div></div>`;
    R.graph.listMyProjects().then(items => {
      const el = $('#myList'); if (!el) return;
      el.innerHTML = items.length ? items.map(projRow).join('') : '<div class="empty">No projects in your project folder yet.</div>';
    }).catch(e => { const el = $('#myList'); if (el) el.innerHTML = `<div class="empty">Could not list your OneDrive: ${esc(e.message)}</div>`; });
    if (opts && opts.error) R.toast(opts.error, 'warn', 9000);
  };
  const projRow = r => `<div class="li" data-act="openRef" data-drive="${esc(r.driveId)}" data-item="${esc(r.itemId)}" data-name="${esc(r.name)}">
      <div class="grow"><div class="tag">${esc(r.name.replace(/\.xlsx$/i, ''))}</div><div class="meta">${esc(r.owner ? r.owner + ' · ' : '')}${esc(r.modified ? 'modified ' + R.fmtTime(r.modified) : '')}</div></div><span class="muted">›</span></div>`;

  A.loadShared = async () => {
    const el = $('#sharedList'); el.innerHTML = '<div class="empty">Searching…</div>';
    try {
      const items = await R.graph.listShared();
      el.innerHTML = items.length ? items.map(projRow).join('')
        : '<div class="empty">Nothing found. Ask the owner to send you the app link (Project › Copy app link), or paste the share link below. New shares can take a few minutes to appear here.</div>';
    } catch (e) { el.innerHTML = `<div class="empty">${esc(e.message)}</div>`; }
  };
  A.forgetRecent = (el, ev) => { ev.stopPropagation(); R.store.forgetRecent(el.dataset.drive, el.dataset.item); R.ui.showHome(); };
  A.openRef = el => R.app.openProject({ driveId: el.dataset.drive, itemId: el.dataset.item, name: el.dataset.name });
  A.openLink = async () => {
    const url = $('#shareUrl').value.trim();
    if (!url) return;
    try {
      const u = new URL(url);
      if (u.searchParams.get('drive') && u.searchParams.get('item') && R.graphIdsValid(u.searchParams.get('drive'), u.searchParams.get('item'))) return R.app.openProject({ driveId: u.searchParams.get('drive'), itemId: u.searchParams.get('item') });
    } catch (e) { return R.toast('That is not a valid link.', 'warn'); }
    try {
      const ref = await R.graph.resolveShareLink(url);
      R.app.openProject(ref);
    } catch (e) { R.toast('Could not open that link: ' + e.message, 'warn', 9000); }
  };
  A.signin = () => R.auth.signIn();
  A.signout = async () => {
    if (!confirm('Sign out on this device?')) return;
    if (confirm('Also delete all project data stored on this device?\n\nOK = delete (recommended on a shared or borrowed device). Any changes that have not synced yet will be lost.\nCancel = keep it; unsynced changes upload next time you sign in.')) await R.store.wipe();
    R.auth.signOut();
  };

  /* ---------------- project shell ---------------- */
  R.ui.showProject = function () {
    U.view = 'project';
    R.ui.render();
  };
  R.ui.render = function () {
    if (U.view !== 'project' || !S.project) return;
    R.ui.renderChrome();
    if (U.detailId) return renderDetail();
    ({ loops: renderLoops, plan: renderPlan, summary: renderSummary, project: renderProjectTab })[U.tab]();
  };
  A.tab = el => { U.tab = el.dataset.tab; U.detailId = null; U.select = false; R.ui.render(); window.scrollTo(0, 0); };
  A.home = () => {
    if (R.sync.pendingCount() && !confirm(`${R.sync.pendingCount()} change(s) are not synced yet. They stay on this device and upload next time you open this project. Close the project?`)) return;
    R.sync.close(); history.replaceState(null, '', location.pathname); R.ui.showHome();
  };
  A.syncNow = () => { R.sync.cycle(); R.toast('Syncing…'); };

  /* ================================================================ LOOPS */
  function filtered() {
    const f = U.f, p = S.project, q = f.q.trim().toLowerCase(), me = R.sync.myPersonId();
    return R.sortLoops(R.liveLoops(p).filter(l =>
      (!f.type || l.type === f.type) &&
      (!f.status || (f.status === 'open' ? !R.isDone(l) : l.status === f.status)) &&
      (!f.panel || l.panel === f.panel) &&
      (!f.day || (f.day === '_none' ? !l.dayId || !p.days[l.dayId] || p.days[l.dayId].deleted : l.dayId === f.day)) &&
      (!f.mine || l.assigneeId === me || (l.dayId && p.days[l.dayId] && (p.days[l.dayId].peopleIds || []).includes(me) && !l.assigneeId)) &&
      (!q || [l.tag, l.desc, l.panel, l.slot, l.comment, l.issue].some(v => String(v || '').toLowerCase().includes(q)))));
  }
  function renderLoops() {
    const p = S.project, f = U.f;
    const loops = filtered();
    U.listIds = loops.map(l => l.id);
    const panels = [...new Set(R.liveLoops(p).map(l => l.panel).filter(Boolean))].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    const days = R.liveDays(p);
    const today = days.find(d => d.date === R.todayStr());
    const chip = (key, val, label) => `<button class="chip ${f[key] === val ? 'on' : ''}" data-act="filt" data-k="${key}" data-v="${esc(val)}">${label}</button>`;
    const st = R.stats(loops);
    view().innerHTML = `
      <div class="toolbar">
        <div class="row" style="margin-bottom:6px"><input type="search" id="q" placeholder="Search tag, description, panel…" value="${esc(f.q)}" class="grow">
          <button class="btn small ${U.select ? 'primary' : ''}" data-act="toggleSelect">${U.select ? 'Done' : 'Select'}</button></div>
        <div class="chips" style="margin-bottom:6px">
          ${f.type || f.status || f.panel || f.day || f.mine || f.q ? '<button class="chip" data-act="clearFilt" style="border-color:var(--fail);color:var(--fail)">✕ Clear</button>' : ''}
          <button class="chip ${f.mine ? 'on' : ''}" data-act="filtMine">👤 Mine</button>
          ${today ? `<button class="chip ${f.day === today.id ? 'on' : ''}" data-act="filt" data-k="day" data-v="${esc(today.id)}">Today</button>` : ''}
          ${chip('type', '', 'All types')}${R.TYPES.map(t => chip('type', t, t)).join('')}
        </div>
        <div class="chips">
          ${chip('status', '', 'Any status')}${chip('status', 'open', 'Not done')}${['In Progress', 'Failed', 'Issue', 'Passed'].map(s => chip('status', s, s)).join('')}
          <select id="fPanel" style="width:auto;min-height:32px;padding:2px 8px;border-radius:999px;font-size:13px">
            <option value="">All panels</option>${panels.map(x => `<option ${f.panel === x ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>
          <select id="fDay" style="width:auto;min-height:32px;padding:2px 8px;border-radius:999px;font-size:13px">
            <option value="">Any day</option><option value="_none" ${f.day === '_none' ? 'selected' : ''}>Not scheduled</option>
            ${days.map(d => `<option value="${esc(d.id)}" ${f.day === d.id ? 'selected' : ''}>${esc(R.dayName(d))}</option>`).join('')}</select>
        </div>
        <div class="small muted" style="margin-top:6px">${loops.length} loop(s) · ${st.done} done · ${st.outstanding} to do${U.select ? ` · <b>${U.sel.size} selected</b>` : ''}</div>
      </div>
      <div class="list">${loops.length ? loops.slice(0, U.shown).map(loopRow).join('') : '<div class="empty">No loops match these filters.</div>'}</div>
      ${loops.length > U.shown ? `<button class="btn block" style="margin-top:10px" data-act="more">Show more (${loops.length - U.shown})</button>` : ''}
      ${U.select ? selBar(days) : ''}`;
    const q = $('#q');
    q.addEventListener('input', R.debounce(() => { U.f.q = q.value; U.shown = 150; renderLoopsKeepFocus(); }, 250));
    $('#fPanel').onchange = e => { U.f.panel = e.target.value; renderLoops(); };
    $('#fDay').onchange = e => { U.f.day = e.target.value; renderLoops(); };
  }
  function renderLoopsKeepFocus() {
    const pos = $('#q').selectionStart; renderLoops(); const q = $('#q'); q.focus(); try { q.setSelectionRange(pos, pos); } catch (e) { }
  }
  function loopRow(l) {
    const p = S.project, day = p.days[l.dayId], who = p.people[l.assigneeId];
    const claim = R.claimActive(l) ? `<span class="badge claim">🔧 ${esc(l.ipBy)}</span>` : '';
    const b = R.bands(l, p);
    let rd = '';
    if (l.type === 'AI' || l.type === 'AO') rd = ['r4', 'r12', 'r20'].map(k => l[k] === '' ? '–' : esc(l[k])).join(' / ') + (l.units ? ' ' + esc(l.units) : '');
    else rd = `OFF ${esc(l.offState || '–')} · ON ${esc(l.onState || '–')}`;
    return `<div class="li st-${stCls(l.status)} ${U.sel.has(l.id) ? 'sel' : ''}" data-act="${U.select ? 'pick' : 'openLoop'}" data-id="${esc(l.id)}">
      ${U.select ? `<input type="checkbox" ${U.sel.has(l.id) ? 'checked' : ''} tabindex="-1">` : '<span class="bar"></span>'}
      <div class="grow"><div class="row"><span class="tag">${esc(l.tag)}</span>${typeBadge(l.type)}${claim}</div>
        <div class="desc">${esc(l.desc)}</div>
        <div class="meta">${esc([l.panel, l.slot].filter(Boolean).join(' · '))}${day && !day.deleted ? ' · 📅 ' + esc(R.dayName(day)) : ''}${who && !who.deleted ? ' · 👤 ' + esc(who.name) : ''}${b || l.status !== 'Not Started' ? ' · ' + rd : ''}</div></div>
      ${statusBadge(l.status)}</div>`;
  }
  function selBar(days) {
    const people = R.livePeople(S.project);
    return `<div class="selbar"><b>${U.sel.size}</b>
      <button class="btn small" data-act="selAll">All shown</button><button class="btn small" data-act="selNone">None</button>
      <select id="selDay"><option value="">Set test day…</option><option value="_clear">(clear day)</option>${days.map(d => `<option value="${esc(d.id)}">${esc(R.dayName(d))}</option>`).join('')}</select>
      <select id="selPerson"><option value="">Assign to…</option><option value="_clear">(nobody)</option>${people.map(x => `<option value="${esc(x.id)}">${esc(x.name)}</option>`).join('')}</select></div>`;
  }
  A.filt = el => { const k = el.dataset.k, v = el.dataset.v; U.f[k] = U.f[k] === v && v !== '' ? '' : v; U.shown = 150; renderLoops(); };
  A.clearFilt = () => { U.f = { q: '', type: '', status: '', panel: '', day: '', mine: false }; U.shown = 150; renderLoops(); };
  A.filtMine = () => { U.f.mine = !U.f.mine; renderLoops(); };
  A.more = () => { U.shown += 300; renderLoops(); };
  A.toggleSelect = () => { U.select = !U.select; U.sel.clear(); renderLoops(); };
  A.pick = el => { const id = el.dataset.id; U.sel.has(id) ? U.sel.delete(id) : U.sel.add(id); renderLoops(); };
  A.selAll = () => { U.listIds.forEach(id => U.sel.add(id)); renderLoops(); };
  A.selNone = () => { U.sel.clear(); renderLoops(); };
  document.addEventListener('change', e => {
    if (e.target.id !== 'selDay' && e.target.id !== 'selPerson') return;
    const v = e.target.value; if (!v || !U.sel.size) return;
    const field = e.target.id === 'selDay' ? 'dayId' : 'assigneeId';
    const val = v === '_clear' ? '' : v;
    let n = 0;
    for (const id of U.sel) if (R.editLoop(S, id, { [field]: val })) n++;
    R.sync.changed();
    R.toast(`${n} loop(s) updated`, 'ok');
    U.sel.clear(); renderLoops();
  });

  /* ================================================================ LOOP DETAIL */
  A.openLoop = el => { U.detailId = el.dataset.id; U.scrollBack = window.scrollY; R.ui.render(); window.scrollTo(0, 0); };
  A.back = () => { U.detailId = null; R.ui.render(); window.scrollTo(0, U.scrollBack || 0); };
  A.nav = el => {
    const i = U.listIds.indexOf(U.detailId) + Number(el.dataset.d);
    if (i < 0 || i >= U.listIds.length) return R.toast(i < 0 ? 'First loop in the list' : 'Last loop in the list');
    U.detailId = U.listIds[i]; R.ui.render(); window.scrollTo(0, 0);
  };

  function renderDetail() {
    const p = S.project, l = p.loops[U.detailId];
    if (!l || l.deleted) { U.detailId = null; return R.ui.render(); }
    if (!U.listIds.includes(l.id)) U.listIds = filtered().map(x => x.id);
    const idx = U.listIds.indexOf(l.id);
    const b = R.bands(l, p), analog = l.type === 'AI' || l.type === 'AO';
    const me = S.me.name;
    const claimOther = R.claimActive(l) && l.ipBy !== me;
    const claimMine = R.claimActive(l) && l.ipBy === me;
    const auto = R.autoStatus(l, p);
    const seg = (field, opts) => `<div class="seg" data-field="${field}">${opts.map(o => `<button class="v-${o} ${l[field] === o ? 'on' : ''}" data-act="setSeg" data-field="${field}" data-v="${o}">${o}</button>`).join('')}</div>`;
    const reading = (k, label) => {
      const band = b && b['b' + k.slice(1)];
      const c = R.checkReading(l[k], band);
      return `<div class="reading ${c}" id="row-${k}"><div class="pt">${label}</div>
        <div class="band">${band ? `Band <b>${R.bandText(band, b.dp)}</b>${l.units ? ' ' + esc(l.units) : ''}<br>nominal ${R.fmtN(band.nominal, b.dp)}` : '<span class="muted">No range — enter range under “Loop details”</span>'}</div>
        <input type="text" inputmode="decimal" enterkeyhint="next" autocomplete="off" data-field="${k}" value="${esc(l[k])}" aria-label="${label} reading">
        <div class="res ${c}">${c === 'pass' ? '✓' : c === 'fail' ? '✗' : c === 'bad' ? '?' : ''}</div></div>`;
    };
    const days = R.liveDays(p), people = R.livePeople(p);
    const hist = Object.values(p.log).filter(e => e.loopId === l.id || (!e.loopId && e.tag && e.tag === l.tag)).sort((a, b) => b.t.localeCompare(a.t)).slice(0, 12);
    view().innerHTML = `
      <div class="detail-head">
        <button class="btn small" data-act="back">‹ List</button>
        <div class="tag">${esc(l.tag)}</div>
        <button class="btn small" data-act="nav" data-d="-1" ${idx <= 0 ? 'disabled' : ''}>◀</button>
        <span class="small muted">${idx + 1}/${U.listIds.length}</span>
        <button class="btn small" data-act="nav" data-d="1" ${idx >= U.listIds.length - 1 ? 'disabled' : ''}>▶</button>
      </div>
      <div class="card">
        <div class="row wrap" style="margin-bottom:6px">${typeBadge(l.type)} ${statusBadge(l.status)}<span class="muted small">${esc([l.panel, l.slot].filter(Boolean).join(' · '))}</span></div>
        <div style="font-weight:600;margin-bottom:6px">${esc(l.desc) || '<span class="muted">No description</span>'}</div>
        ${analog ? `<div class="small muted">Range <b>${esc(l.rangeLo)} – ${esc(l.rangeHi)} ${esc(l.units)}</b> · tolerance ±${esc(b ? b.tolPct : p.meta.tolPct)}% of range${b ? ` (±${R.fmtN(b.tol, b.dp)})` : ''}</div>` : ''}
        <div style="margin-top:10px">
        ${claimOther ? `<div class="badge claim" style="font-size:13px;padding:6px 10px">🔧 ${esc(l.ipBy)} is testing this loop (${esc(R.ago(l.ipAt))})</div> <button class="btn small" data-act="claim">Take over</button>`
        : claimMine ? `<span class="badge claim" style="font-size:13px;padding:6px 10px">🔧 You are testing this loop</span> <button class="btn small" data-act="unclaim">Stop</button>`
          : `<button class="btn small" data-act="claim">🔧 I'm testing this now</button>`}</div>
      </div>
      <div class="card">
        <h2>${l.type === 'AI' ? 'Test 002 · Analog input' : l.type === 'AO' ? 'Test 004 · Analog output' : l.type === 'DI' ? 'Test 003 · Digital input' : 'Test 005 · Digital output'}</h2>
        ${analog ? `<div class="small muted" style="margin-bottom:4px">${l.type === 'AI' ? 'Inject at the field end, enter the value shown in PLC/SCADA.' : 'Drive the output to 0/50/100 %, enter the value at the field device (engineering units).'}</div>
          ${reading('r4', '4 mA')}${reading('r12', '12 mA')}${reading('r20', '20 mA')}
          <div class="statebox"><span class="lbl">Wire break${l.type === 'AO' ? ' <span class="small muted">(optional)</span>' : ''}</span>${seg('wireBreak', ['Pass', 'Fail', 'N/A'])}</div>`
        : `<div class="statebox"><span class="lbl">OFF state</span>${seg('offState', ['Pass', 'Fail'])}</div>
           <div class="statebox"><span class="lbl">ON state</span>${seg('onState', ['Pass', 'Fail'])}</div>`}
        <label class="f" style="margin-top:12px"><span>Comment</span><textarea data-field="comment" rows="2">${esc(l.comment)}</textarea></label>
        <label class="f"><span>Issue (punch item)</span><textarea data-field="issue" rows="2" placeholder="Leave blank if none">${esc(l.issue)}</textarea></label>
        <div class="statebox"><span class="lbl">Result</span>
          <div class="seg">
            <button class="${!l.statusManual ? 'on' : ''}" data-act="setStatus" data-v="">Auto: ${esc(auto)}</button>
            <button class="${l.statusManual && l.status === 'Issue' ? 'on' : ''}" data-act="setStatus" data-v="Issue">Issue</button>
            <button class="${l.statusManual && l.status === 'N/A' ? 'on' : ''}" data-act="setStatus" data-v="N/A">N/A</button>
          </div></div>
      </div>
      <div class="card">
        <div class="grid2">
          <label class="f"><span>Test day</span><select data-field="dayId"><option value="">(not scheduled)</option>${days.map(d => `<option value="${esc(d.id)}" ${l.dayId === d.id ? 'selected' : ''}>${esc(R.dayName(d))}</option>`).join('')}</select></label>
          <label class="f"><span>Assigned to</span><select data-field="assigneeId"><option value="">(nobody)</option>${people.map(x => `<option value="${esc(x.id)}" ${l.assigneeId === x.id ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}</select></label>
        </div>
        <dl class="kv small">
          <dt>Entered</dt><dd>${l.enteredBy ? esc(l.enteredBy) + ' · ' + esc(R.fmtTime(l.enteredAt)) : '—'}</dd>
          <dt>Last change</dt><dd>${esc(l.updatedBy)} · ${esc(R.fmtTime(l.updatedAt))}</dd></dl>
        <details style="margin-top:10px"><summary class="small" style="cursor:pointer">Loop details (tag, range, units, tolerance)</summary>
          <div class="grid2" style="margin-top:10px">
            <label class="f"><span>Tag</span><input type="text" data-field="tag" value="${esc(l.tag)}"></label>
            <label class="f"><span>Type</span><select data-field="type">${R.TYPES.map(t => `<option ${l.type === t ? 'selected' : ''}>${t}</option>`).join('')}</select></label>
            <label class="f" style="grid-column:1/-1"><span>Description</span><input type="text" data-field="desc" value="${esc(l.desc)}"></label>
            <label class="f"><span>Panel / RIO</span><input type="text" data-field="panel" value="${esc(l.panel)}"></label>
            <label class="f"><span>Slot / Ch</span><input type="text" data-field="slot" value="${esc(l.slot)}"></label>
            ${analog ? `<label class="f"><span>Range low</span><input type="text" inputmode="decimal" data-field="rangeLo" value="${esc(l.rangeLo)}"></label>
            <label class="f"><span>Range high</span><input type="text" inputmode="decimal" data-field="rangeHi" value="${esc(l.rangeHi)}"></label>
            <label class="f"><span>Units</span><input type="text" data-field="units" value="${esc(l.units)}"></label>
            <label class="f"><span>Tolerance % (blank = project ${esc(p.meta.tolPct)}%)</span><input type="text" inputmode="decimal" data-field="tolPct" value="${l.tolPct == null ? '' : esc(l.tolPct)}"></label>` : ''}
          </div>
          <button class="btn small danger" data-act="deleteLoop">Remove loop from project</button>
        </details>
      </div>
      ${hist.length ? `<div class="card"><h2>History</h2>${hist.map(e => `<div class="histo"><b>${esc(e.by)}</b> <span class="muted">${esc(R.fmtTime(e.t))}</span><br>${esc(e.change)}</div>`).join('')}</div>` : ''}
      <div class="stickynav">
        <button class="btn grow" data-act="nav" data-d="-1" ${idx <= 0 ? 'disabled' : ''}>◀ Prev</button>
        <button class="btn primary grow" data-act="nav" data-d="1" ${idx >= U.listIds.length - 1 ? 'disabled' : ''}>Next loop ▶</button>
      </div>`;
    bindDetailInputs(l.id);
  }

  function bindDetailInputs(id) {
    view().querySelectorAll('[data-field]').forEach(el => {
      if (el.classList.contains('seg')) return;
      const k = el.dataset.field;
      const commit = () => {
        let v = R.cleanText(el.value, el.tagName === 'TEXTAREA' ? 2000 : 500);
        if (k === 'tolPct') v = v.trim() === '' ? null : String(R.parseNum(v));
        if (['r4', 'r12', 'r20', 'rangeLo', 'rangeHi'].includes(k)) v = v.trim().replace(',', '.');
        const p = S.project, l = p.loops[id];
        if (!l) return;
        if (k === 'tolPct') { if (String(l.tolPct == null ? '' : l.tolPct) === String(v == null ? '' : v)) return; }
        else if (String(l[k]) === String(v)) return;
        const changes = { [k]: v };
        if (['r4', 'r12', 'r20'].includes(k) && !R.claimActive(l)) Object.assign(changes, { ipBy: S.me.name, ipAt: R.nowIso() });
        if (R.editLoop(S, id, changes)) { R.sync.changed(); refreshDetailLive(id, el); }
      };
      if (el.tagName === 'SELECT') el.addEventListener('change', () => { commit(); R.ui.render(); });
      else {
        el.addEventListener('change', commit);
        el.addEventListener('input', R.debounce(commit, 900));
        if (['r4', 'r12'].includes(k)) el.addEventListener('keydown', e => {
          if (e.key === 'Enter') { e.preventDefault(); const nx = view().querySelector(`[data-field="${k === 'r4' ? 'r12' : 'r20'}"]`); if (nx) nx.focus(); }
        });
        if (k === 'r20') el.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); el.blur(); } });
      }
    });
  }
  // Update pass/fail marks and the status without re-rendering (so typing isn't disturbed).
  function refreshDetailLive(id, focusedEl) {
    const p = S.project, l = p.loops[id]; if (!l) return;
    const b = R.bands(l, p);
    for (const k of ['r4', 'r12', 'r20']) {
      const row = document.getElementById('row-' + k); if (!row) continue;
      const c = R.checkReading(l[k], b && b['b' + k.slice(1)]);
      row.className = 'reading ' + c;
      row.querySelector('.res').className = 'res ' + c;
      row.querySelector('.res').textContent = c === 'pass' ? '✓' : c === 'fail' ? '✗' : c === 'bad' ? '?' : '';
    }
    const sb = view().querySelector('.card .badge[class*="s-"]');
    if (sb) sb.outerHTML = statusBadge(l.status);
    const autoBtn = view().querySelector('[data-act="setStatus"][data-v=""]');
    if (autoBtn) autoBtn.textContent = 'Auto: ' + R.autoStatus(l, p);
    if (focusedEl && ['rangeLo', 'rangeHi', 'tolPct', 'type'].includes(focusedEl.dataset.field)) {
      // bands changed: refresh when the field loses focus
      focusedEl.addEventListener('blur', () => R.ui.render(), { once: true });
    }
  }
  // Called when a sync brought in remote changes.
  R.ui.onRemote = function () {
    if (U.view !== 'project') return;
    if (U.detailId) {
      const a = document.activeElement;
      if (a && a.dataset && a.dataset.field && (a.tagName === 'INPUT' || a.tagName === 'TEXTAREA')) return;   // don't disturb typing
    }
    const y = window.scrollY;
    R.ui.render();
    window.scrollTo(0, y);
  };
  A.setSeg = el => {
    const id = U.detailId, k = el.dataset.field, l = S.project.loops[id];
    const v = l[k] === el.dataset.v ? '' : el.dataset.v;   // tap again to clear
    const ch = { [k]: v };
    if (!R.claimActive(l) && v) Object.assign(ch, { ipBy: S.me.name, ipAt: R.nowIso() });
    if (R.editLoop(S, id, ch)) { R.sync.changed(); R.ui.render(); }
  };
  A.setStatus = el => {
    const id = U.detailId, v = el.dataset.v, l = S.project.loops[id];
    if (!v) { l.statusManual = false; R.editLoop(S, id, { status: R.autoStatus(l, S.project) }, { force: true }); }
    else { l.statusManual = true; R.editLoop(S, id, { status: v }, { force: true }); }
    R.sync.changed(); R.ui.render();
  };
  A.claim = () => { if (R.editLoop(S, U.detailId, { ipBy: S.me.name, ipAt: R.nowIso() })) { R.sync.changed(); R.ui.render(); } };
  A.unclaim = () => { if (R.editLoop(S, U.detailId, { ipBy: '', ipAt: '' })) { R.sync.changed(); R.ui.render(); } };
  A.deleteLoop = () => {
    const l = S.project.loops[U.detailId];
    if (!confirm(`Remove ${l.tag} from this project? (It is kept in the file's history.)`)) return;
    l.deleted = true; R.editLoop(S, l.id, {}, { force: true }); R.addLog(S, l.tag, l.id, 'Loop removed from project');
    R.sync.changed(); U.detailId = null; R.ui.render();
  };

  /* ================================================================ PLAN */
  function dayStats(d) {
    const arr = R.liveLoops(S.project).filter(l => d ? l.dayId === d.id : (!l.dayId || !S.project.days[l.dayId] || S.project.days[l.dayId].deleted));
    return { arr, s: R.stats(arr), by: Object.fromEntries(R.TYPES.map(t => [t, arr.filter(l => l.type === t).length])) };
  }
  const progBar = s => s.total ? `<div class="prog"><i class="p" style="width:${s.passed / s.total * 100}%"></i><i class="n" style="width:${s.na / s.total * 100}%"></i><i class="f" style="width:${s.failed / s.total * 100}%"></i><i class="is" style="width:${s.issue / s.total * 100}%"></i><i class="ip" style="width:${s.inProgress / s.total * 100}%"></i></div>` : '<div class="prog"></div>';
  function renderPlan() {
    const p = S.project, days = R.liveDays(p), today = R.todayStr();
    const card = d => {
      const { s, by } = dayStats(d);
      const names = d ? (d.peopleIds || []).map(id => p.people[id] && !p.people[id].deleted ? p.people[id].name : null).filter(Boolean) : [];
      return `<div class="card day ${d && d.date === today ? 'today' : ''}">
        <div class="row"><div class="grow"><h2 style="margin:0">${d ? esc(R.dayName(d)) : 'Not scheduled'}${d && d.date === today ? ' <span class="badge claim">Today</span>' : ''}</h2>
          ${d ? `<div class="small muted">${names.length ? '👤 ' + esc(names.join(', ')) : 'Nobody assigned'}${d.notes ? ' · ' + esc(d.notes) : ''}</div>` : ''}</div>
          ${d ? `<button class="btn small" data-act="editDay" data-id="${esc(d.id)}">Edit</button>` : ''}</div>
        <div class="counts">${R.TYPES.map(t => `<span class="badge t-${t}">${t} ${by[t]}</span>`).join('')}
          <span class="badge s-Passed">Done ${s.done}</span><span class="badge s-NotStarted">Outstanding ${s.outstanding}</span>${s.failed + s.issue ? `<span class="badge s-Failed">Fail/Issue ${s.failed + s.issue}</span>` : ''}</div>
        ${progBar(s)}
        <div class="row" style="margin-top:10px">
          <button class="btn small" data-act="dayLoops" data-id="${esc(d ? d.id : '_none')}">Open loops (${s.total})</button>
          <button class="btn small" data-act="assignToDay" data-id="${esc(d ? d.id : '')}">${d ? 'Add loops to this day' : 'Schedule these'}</button></div></div>`;
    };
    view().innerHTML = `<div class="row" style="margin-bottom:10px"><h1 class="page grow" style="margin:0">Test plan</h1><button class="btn primary" data-act="editDay">＋ Add test day</button></div>
      ${days.length ? '' : '<div class="card muted">No test days yet. Add a day, pick who is on site, then add loops to it (filter the list by panel or type, tap “Select”, then “All shown”).</div>'}
      ${days.map(card).join('')}${card(null)}`;
  }
  A.dayLoops = el => { U.f = { q: '', type: '', status: '', panel: '', day: el.dataset.id, mine: false }; U.tab = 'loops'; R.ui.render(); };
  A.assignToDay = el => {
    U.f = { q: '', type: '', status: 'open', panel: '', day: '_none', mine: false };
    U.tab = 'loops'; U.select = true; U.sel.clear(); U.pendingDay = el.dataset.id; R.ui.render();
    R.toast('Filter the list, tick loops (or “All shown”), then pick the day in the blue bar.', '', 7000);
  };
  A.editDay = el => {
    const p = S.project, d = el && el.dataset.id ? p.days[el.dataset.id] : null;
    const people = R.livePeople(p);
    sheet(`<h2>${d ? 'Edit test day' : 'Add test day'}</h2>
      <div class="grid2"><label class="f"><span>Date</span><input type="date" id="dDate" value="${esc(d ? d.date : R.todayStr())}"></label>
      <label class="f"><span>Label (optional)</span><input type="text" id="dLabel" value="${esc(d ? d.label : '')}" placeholder="e.g. Day 1 – RIO-01"></label></div>
      <div class="f"><span class="small muted" style="font-weight:600">People on site</span>
        ${people.map(x => `<label class="row" style="min-height:40px"><input type="checkbox" class="dPerson" value="${esc(x.id)}" ${d && (d.peopleIds || []).includes(x.id) ? 'checked' : ''} style="width:22px;height:22px"> ${esc(x.name)}</label>`).join('') || '<div class="muted small">Add people under Project › People first.</div>'}</div>
      <label class="f"><span>Notes</span><input type="text" id="dNotes" value="${esc(d ? d.notes || '' : '')}"></label>
      <div class="row"><button class="btn primary" data-act="saveDay" data-id="${esc(d ? d.id : '')}">Save</button><button class="btn" data-act="closeSheet">Cancel</button>
      ${d ? '<button class="btn danger right" data-act="deleteDay" data-id="' + esc(d.id) + '">Delete day</button>' : ''}</div>`);
  };
  A.saveDay = el => {
    const p = S.project, old = el.dataset.id ? p.days[el.dataset.id] : null;
    const rec = Object.assign({}, old || { id: R.uid('d'), createdAt: R.nowIso() }, {
      date: $('#dDate').value, label: $('#dLabel').value.trim(), notes: $('#dNotes').value.trim(),
      peopleIds: [...document.querySelectorAll('.dPerson:checked')].map(c => c.value), deleted: false
    });
    R.upsert(S, 'days', rec, `${old ? 'Updated' : 'Added'} test day ${R.dayCellText(rec)}`);
    R.sync.changed(); closeSheet(); R.ui.render();
  };
  A.deleteDay = el => {
    const d = S.project.days[el.dataset.id];
    if (!confirm('Delete this day? Its loops become “Not scheduled”.')) return;
    for (const l of R.liveLoops(S.project)) if (l.dayId === d.id) R.editLoop(S, l.id, { dayId: '' });
    R.upsert(S, 'days', Object.assign({}, d, { deleted: true }), `Deleted test day ${R.dayCellText(d)}`);
    R.sync.changed(); closeSheet(); R.ui.render();
  };

  /* ================================================================ SUMMARY */
  function renderSummary() {
    const p = S.project, loops = R.liveLoops(p), all = R.stats(loops);
    const row = (name, arr) => { const s = R.stats(arr); return `<tr><td><b>${esc(name)}</b></td><td class="num">${s.total}</td><td class="num">${s.done}</td><td class="num">${s.failed}</td><td class="num">${s.issue}</td><td class="num">${s.outstanding}</td><td style="min-width:110px">${progBar(s)}<span class="small muted">${Math.round(s.pct * 100)}%</span></td></tr>`; };
    const head = first => `<tr><th>${first}</th><th class="num">Total</th><th class="num">Done</th><th class="num">Fail</th><th class="num">Issue</th><th class="num">To do</th><th>Progress</th></tr>`;
    const byPanel = R.groupBy(loops, l => l.panel || '(no panel)');
    const days = R.liveDays(p);
    const testedBy = R.groupBy(loops.filter(l => l.enteredBy), l => (l.enteredAt || '').slice(0, 10) + '|' + l.enteredBy);
    const issues = loops.filter(l => l.status === 'Failed' || l.status === 'Issue' || (l.issue || '').trim());
    view().innerHTML = `<h1 class="page">Summary</h1>
      <div class="card"><div class="row wrap"><div class="big">${Math.round(all.pct * 100)}%</div>
        <div class="grow small"><b>${all.done}</b> of <b>${all.total}</b> loops complete (Passed or N/A).<br>${all.failed} failed · ${all.issue} issue · ${all.inProgress} in progress · ${all.notStarted} not started</div></div>
        <div style="margin-top:10px">${progBar(all)}</div>
        <div class="small muted" style="margin-top:6px">Legend: <span style="color:var(--pass)">■</span> passed <span style="color:#9aa0a6">■</span> N/A <span style="color:var(--fail)">■</span> failed <span style="color:var(--issue)">■</span> issue <span style="color:#f9ab00">■</span> in progress</div></div>
      <div class="card scrollx"><h2>By type</h2><table class="t">${head('Type')}${R.TYPES.map(t => row(t, loops.filter(l => l.type === t))).join('')}</table></div>
      <div class="card scrollx"><h2>By panel / RIO</h2><table class="t">${head('Panel / RIO')}${[...byPanel.keys()].sort((a, b) => a.localeCompare(b, undefined, { numeric: true })).map(k => row(k, byPanel.get(k))).join('')}</table></div>
      <div class="card scrollx"><h2>By test day</h2><table class="t">${head('Day')}${days.map(d => row(R.dayName(d), loops.filter(l => l.dayId === d.id))).join('')}${row('Not scheduled', dayStats(null).arr)}</table></div>
      <div class="card scrollx"><h2>Tested per person per day</h2><table class="t"><tr><th>Date</th><th>Person</th><th class="num">Tested</th><th class="num">Passed</th><th class="num">Failed</th></tr>
        ${[...testedBy.keys()].sort().reverse().map(k => { const [d, who] = k.split('|'), a = testedBy.get(k); return `<tr><td>${esc(R.fmtDate(d))}</td><td>${esc(who)}</td><td class="num">${a.length}</td><td class="num">${a.filter(l => l.status === 'Passed').length}</td><td class="num">${a.filter(l => l.status === 'Failed').length}</td></tr>`; }).join('') || '<tr><td colspan="5" class="muted">Nothing tested yet.</td></tr>'}</table></div>
      <div class="card"><h2>Failures & issues (${issues.length})</h2><div class="list">${issues.length ? R.sortLoops(issues).map(loopRow).join('') : '<div class="empty">None 🎉</div>'}</div></div>`;
    U.listIds = R.sortLoops(issues).map(l => l.id);
  }

  /* ================================================================ PROJECT TAB */
  function renderProjectTab() {
    const p = S.project, m = p.meta, people = R.livePeople(p);
    const link = R.app.deepLink();
    view().innerHTML = `<h1 class="page">Project</h1>
      <div class="card"><h2>Share with tester</h2>
        <p class="small muted">Gives a colleague edit access to this project's Excel file and emails them a link. Nothing is sent until you press the button.</p>
        <div class="row"><input type="email" id="shareEmail" placeholder="colleague@outlook.com" class="grow"><button class="btn teal" data-act="share">Share</button></div>
        <h3>App link to this project</h3>
        <div class="row"><input type="text" readonly value="${esc(link)}" class="grow mono small" id="deepLink"><button class="btn" data-act="copyLink">Copy</button></div>
        <p class="small muted">Send this link to your colleague after sharing. It opens this project straight away.</p></div>
      <div class="card"><h2>People</h2>
        <div class="list">${people.map(x => `<div class="li" data-act="editPerson" data-id="${esc(x.id)}"><div class="grow"><div class="tag">${esc(x.name)}</div><div class="meta">${esc(x.email)}${x.role ? ' · ' + esc(x.role) : ''}</div></div><span class="muted">›</span></div>`).join('')}</div>
        <button class="btn small" style="margin-top:10px" data-act="editPerson">＋ Add person</button></div>
      <div class="card"><h2>Project details</h2>
        <div class="grid2">
          <label class="f"><span>Project name</span><input type="text" id="mName" value="${esc(m.name)}"></label>
          <label class="f"><span>Client</span><input type="text" id="mClient" value="${esc(m.client)}"></label>
          <label class="f"><span>Site</span><input type="text" id="mSite" value="${esc(m.site)}"></label>
          <label class="f"><span>Job No.</span><input type="text" id="mJob" value="${esc(m.jobNo)}"></label>
          <label class="f"><span>Analog tolerance (± % of range)</span><input type="text" inputmode="decimal" id="mTol" value="${esc(m.tolPct)}"></label>
        </div><button class="btn primary" data-act="saveMeta">Save details</button></div>
      <div class="card"><h2>Documents</h2>
        <label class="row small" style="margin-bottom:8px"><input type="checkbox" id="incIgn" style="width:20px;height:20px"> Include Test 006 Ignition (blank sheet)</label>
        <div class="row wrap">
          <button class="btn teal" data-act="exportDocx">⬇ Loop Check document (.docx)</button>
          <button class="btn" data-act="downloadXlsx">⬇ Copy of Excel file</button>
          ${R.safeWebUrl(S.ref.webUrl) ? `<a class="btn" href="${esc(R.safeWebUrl(S.ref.webUrl))}" target="_blank" rel="noopener noreferrer">Open in Excel for the web</a>` : ''}
          <button class="btn" data-act="addLoops">＋ Add loops from IO list</button></div>
        <p class="small muted">Please keep the Excel file closed while testing. Opening it in Excel locks it and nobody can sync until it is closed.</p></div>
      <div class="card"><h2>Sync</h2>
        <dl class="kv small"><dt>File</dt><dd>${esc(S.ref.name || '')}</dd><dt>Status</dt><dd>${esc(S.status)}${S.error ? ' – ' + esc(S.error) : ''}</dd>
          <dt>Last synced</dt><dd>${S.lastSync ? esc(R.fmtTime(S.lastSync)) : '—'}</dd><dt>Not synced</dt><dd>${R.sync.pendingCount()} change(s)</dd>
          <dt>Signed in as</dt><dd>${esc(S.me.name)} (${esc(S.me.email)})</dd></dl>
        <div class="row" style="margin-top:8px"><button class="btn small" data-act="syncNow">Sync now</button><button class="btn small" data-act="home">Close project</button></div>
        ${S.notices.length ? `<h3>Sync notices</h3>${S.notices.slice(0, 15).map(n => `<div class="histo"><span class="muted">${esc(R.fmtTime(n.t))}</span> ${esc(n.text)}</div>`).join('')}` : ''}</div>`;
  }
  A.copyLink = () => { const el = $('#deepLink'); el.select(); (navigator.clipboard ? navigator.clipboard.writeText(el.value) : Promise.reject()).then(() => R.toast('Link copied', 'ok')).catch(() => { document.execCommand('copy'); R.toast('Link copied', 'ok'); }); };
  A.share = async () => {
    const email = $('#shareEmail').value.trim();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return R.toast('Enter a valid email address', 'warn');
    if (!confirm(`Give ${email} edit access to "${S.ref.name}" and email them an invitation?`)) return;
    try {
      await R.graph.invite(S.ref.driveId, S.ref.itemId, email, `Loop check project "${S.project.meta.name}". Open it in the RBE Loop Check app: ${R.app.deepLink()}`);
      if (!Object.values(S.project.people).some(x => !x.deleted && x.email.toLowerCase() === email.toLowerCase())) {
        R.upsert(S, 'people', { id: R.uid('u'), name: email.split('@')[0].replace(/[._]/g, ' ').replace(/\b\w/g, c => c.toUpperCase()), email: email.toLowerCase(), role: 'Tester', createdAt: R.nowIso() }, `Shared project with ${email}`);
        R.sync.changed();
      }
      R.toast(`Shared with ${email}. They have edit access and an email with the link.`, 'ok', 7000);
      R.ui.render();
    } catch (e) { R.toast('Sharing failed: ' + e.message, 'warn', 10000); }
  };
  A.saveMeta = () => {
    const tol = R.parseNum($('#mTol').value);
    if (!isFinite(tol) || tol <= 0 || tol > 50) return R.toast('Tolerance must be a number like 1 or 0.5', 'warn');
    const ch = { name: $('#mName').value.trim() || S.project.meta.name, client: $('#mClient').value.trim(), site: $('#mSite').value.trim(), jobNo: $('#mJob').value.trim(), tolPct: tol };
    const tolChanged = tol !== Number(S.project.meta.tolPct);
    R.editMeta(S, ch);
    R.addLog(S, '', '', 'Project details updated' + (tolChanged ? ` (tolerance ±${tol}%)` : ''));
    if (tolChanged) for (const l of R.liveLoops(S.project)) if (!l.statusManual && (l.type === 'AI' || l.type === 'AO')) {
      const st = R.autoStatus(l, S.project); if (st !== l.status) R.editLoop(S, l.id, { status: st });
    }
    R.sync.changed(); R.toast('Saved', 'ok'); R.ui.render();
  };
  A.editPerson = el => {
    const x = el && el.dataset.id ? S.project.people[el.dataset.id] : null;
    sheet(`<h2>${x ? 'Edit person' : 'Add person'}</h2>
      <label class="f"><span>Name</span><input type="text" id="pName" value="${esc(x ? x.name : '')}"></label>
      <label class="f"><span>Email (their Microsoft account sign-in)</span><input type="email" id="pEmail" value="${esc(x ? x.email : '')}"></label>
      <label class="f"><span>Role</span><input type="text" id="pRole" value="${esc(x ? x.role || '' : '')}" placeholder="e.g. Tester, Lead"></label>
      <p class="small muted">Adding someone here only puts them on the plan. Use “Share with tester” to give them access to the file.</p>
      <div class="row"><button class="btn primary" data-act="savePerson" data-id="${esc(x ? x.id : '')}">Save</button><button class="btn" data-act="closeSheet">Cancel</button>
      ${x ? `<button class="btn danger right" data-act="deletePerson" data-id="${esc(x.id)}">Remove</button>` : ''}</div>`);
  };
  A.savePerson = el => {
    const old = el.dataset.id ? S.project.people[el.dataset.id] : null;
    const name = $('#pName').value.trim(); if (!name) return R.toast('Enter a name', 'warn');
    const rec = Object.assign({}, old || { id: R.uid('u'), createdAt: R.nowIso() }, { name, email: $('#pEmail').value.trim().toLowerCase(), role: $('#pRole').value.trim(), deleted: false });
    R.upsert(S, 'people', rec, `${old ? 'Updated' : 'Added'} person ${name}`);
    R.sync.changed(); closeSheet(); R.ui.render();
  };
  A.deletePerson = el => {
    const x = S.project.people[el.dataset.id];
    if (!confirm(`Remove ${x.name} from this project's people list? (This does not remove their file access.)`)) return;
    for (const l of R.liveLoops(S.project)) if (l.assigneeId === x.id) R.editLoop(S, l.id, { assigneeId: '' });
    R.upsert(S, 'people', Object.assign({}, x, { deleted: true }), `Removed person ${x.name}`);
    R.sync.changed(); closeSheet(); R.ui.render();
  };
  A.exportDocx = async () => {
    R.toast('Building document…');
    const blob = await R.buildLoopCheckDocx(S.project, { ignition: $('#incIgn').checked });
    R.downloadBlob(blob, `${S.project.meta.name} - Loop Verification Test.docx`);
  };
  A.downloadXlsx = async () => {
    const snap = R.clone(S.project); snap.meta._savedBy = S.me.name;
    R.downloadBlob(await R.buildWorkbook(snap), `${S.project.meta.name} - Loop Check (copy).xlsx`);
  };

  /* ================================================================ IMPORT WIZARD */
  // mode: 'new' (create project) or 'add' (add loops to the open project)
  A.newProject = () => importWizard('new');
  A.addLoops = () => importWizard('add');
  let W = null;
  function importWizard(mode) {
    W = { mode, io: null, sheet: 0, headerRow: 0, map: {}, active: 'tag' };
    sheet(`<h2>${mode === 'new' ? 'New project from IO list' : 'Add loops from IO list'}</h2>
      <p class="small muted">Choose the IO list (.xlsx, .xls or .csv). Spares are left out; points are sorted into AI / DI / AO / DO.</p>
      <input type="file" id="ioFile" accept=".xlsx,.xlsm,.xls,.csv">
      <div id="wiz"></div>`, true);
    $('#ioFile').onchange = async e => {
      const f = e.target.files[0]; if (!f) return;
      try {
        W.io = await R.readIoFile(f);
        // choose the sheet with the most rows
        W.sheet = W.io.sheets.reduce((bi, s, i, a) => s.rows.length > a[bi].rows.length ? i : bi, 0);
        guess(); drawWiz();
      } catch (err) { R.toast('Could not read that file: ' + err.message, 'warn', 9000); }
    };
  }
  function guess() {
    const rows = W.io.sheets[W.sheet].rows;
    W.headerRow = R.guessHeaderRow(rows);
    W.map = R.guessMapping(rows[W.headerRow] || []);
    W.active = R.IO_FIELDS.find(f => W.map[f.key] == null) ? R.IO_FIELDS.find(f => W.map[f.key] == null).key : 'tag';
  }
  function drawWiz() {
    const rows = W.io.sheets[W.sheet].rows;
    const ncol = Math.min(40, rows.slice(0, 60).reduce((m, r) => Math.max(m, r.length), 0));
    const colField = {};
    for (const [k, ci] of Object.entries(W.map)) colField[ci] = (colField[ci] ? colField[ci] + ', ' : '') + R.IO_FIELDS.find(f => f.key === k).label.split(' (')[0];
    const letters = i => { let s = ''; i++; while (i) { s = String.fromCharCode(65 + (i - 1) % 26) + s; i = Math.floor((i - 1) / 26); } return s; };
    const res = R.bucketIo(rows, W.headerRow, W.map);
    const existingTags = W.mode === 'add' ? new Set(R.liveLoops(S.project).map(l => l.tag.toLowerCase())) : new Set();
    const fresh = res.loops.filter(l => !existingTags.has(l.tag.toLowerCase()));
    const ok = W.map.tag != null && W.map.type != null;
    $('#wiz').innerHTML = `
      ${W.io.sheets.length > 1 ? `<label class="f" style="margin-top:10px"><span>Sheet</span><select id="wSheet">${W.io.sheets.map((s, i) => `<option value="${i}" ${i === W.sheet ? 'selected' : ''}>${esc(s.name)} (${s.rows.length} rows)</option>`).join('')}</select></label>` : ''}
      <h3>1 · Tap the header row number &nbsp; 2 · Pick a field, then tap its column</h3>
      <div class="chips fieldchips" style="flex-wrap:wrap;margin-bottom:8px">${R.IO_FIELDS.map(f => `<button class="chip ${W.active === f.key ? 'on' : ''} ${f.required ? 'req' : ''} ${W.map[f.key] != null ? 'done' : ''}" data-act="wField" data-k="${f.key}">${esc(f.label)} ${W.map[f.key] != null ? `<small>(${letters(W.map[f.key])})</small>` : ''}</button>`).join('')}</div>
      <div class="mapgrid"><table><tr><th></th>${Array.from({ length: ncol }, (_, i) => `<th data-act="wCol" data-c="${i}" class="${colField[i] ? 'mapped' : ''}">${letters(i)}${colField[i] ? `<span class="fld">${esc(colField[i])}</span>` : ''}</th>`).join('')}</tr>
        ${rows.slice(0, Math.max(W.headerRow + 25, 30)).map((r, ri) => `<tr class="${ri === W.headerRow ? 'hdr' : ''}"><td class="rn" data-act="wHdr" data-r="${ri}" title="Use as header row">${ri + 1}</td>${Array.from({ length: ncol }, (_, ci) => `<td data-act="wCol" data-c="${ci}" class="${colField[ci] && ri >= W.headerRow ? 'mapped' : ''}">${esc(r[ci])}</td>`).join('')}</tr>`).join('')}</table></div>
      <div class="card" style="margin-top:10px">
        <b>Result:</b> ${R.TYPES.map(t => `<span class="badge t-${t}">${t} ${res.counts[t]}</span>`).join(' ')} · ${res.spares} spare(s) left out
        ${res.unknown.length ? `<div class="small" style="color:var(--fail);margin-top:6px">${res.unknown.length} row(s) skipped because the signal type isn't AI/DI/AO/DO: ${esc(res.unknown.slice(0, 8).map(u => `row ${u.row} ${u.tag} "${u.type}"`).join(', '))}${res.unknown.length > 8 ? '…' : ''}</div>` : ''}
        ${W.mode === 'add' ? `<div class="small">${fresh.length} new loop(s); ${res.loops.length - fresh.length} already in the project (by tag) will be ignored.</div>` : ''}
      </div>
      ${W.mode === 'new' ? `<div class="grid2">
        <label class="f"><span>Project name *</span><input type="text" id="nName" value="${esc(W.io.fileName.replace(/\.[^.]+$/, '').replace(/io ?list/i, '').replace(/[_-]+/g, ' ').trim())}"></label>
        <label class="f"><span>Client</span><input type="text" id="nClient"></label>
        <label class="f"><span>Site</span><input type="text" id="nSite"></label>
        <label class="f"><span>Job No.</span><input type="text" id="nJob"></label>
        <label class="f"><span>Analog tolerance (± % of range)</span><input type="text" inputmode="decimal" id="nTol" value="${window.RBE_CONFIG.defaultTolerancePct}"></label></div>` : ''}
      <div class="row"><button class="btn primary" data-act="wGo" ${ok && (W.mode === 'new' ? res.loops.length : fresh.length) ? '' : 'disabled'}>${W.mode === 'new' ? `Create project (${res.loops.length} loops)` : `Add ${fresh.length} loop(s)`}</button>
        <button class="btn" data-act="closeSheet">Cancel</button></div>
      ${ok ? '' : '<p class="small" style="color:var(--fail)">Map at least Tag and Signal type.</p>'}`;
    const ws = $('#wSheet'); if (ws) ws.onchange = e => { W.sheet = Number(e.target.value); guess(); drawWiz(); };
  }
  A.wField = el => { W.active = el.dataset.k; drawWiz(); };
  A.wHdr = el => { W.headerRow = Number(el.dataset.r); W.map = R.guessMapping(W.io.sheets[W.sheet].rows[W.headerRow] || []); drawWiz(); };
  A.wCol = el => {
    const c = Number(el.dataset.c);
    if (W.map[W.active] === c) delete W.map[W.active]; else W.map[W.active] = c;
    const next = R.IO_FIELDS.find(f => W.map[f.key] == null);
    if (W.map[W.active] === c && next) W.active = next.key;
    drawWiz();
  };
  A.wGo = async el => {
    const rows = W.io.sheets[W.sheet].rows;
    const res = R.bucketIo(rows, W.headerRow, W.map);
    el.disabled = true;
    if (W.mode === 'add') {
      const existing = new Set(R.liveLoops(S.project).map(l => l.tag.toLowerCase()));
      let n = 0;
      for (const f of res.loops) if (!existing.has(f.tag.toLowerCase())) {
        existing.add(f.tag.toLowerCase());
        const l = R.newLoop(f, S.me); S.project.loops[l.id] = l; R.markPending(S, 'loops', l.id); n++;
      }
      R.addLog(S, '', '', `Added ${n} loop(s) from ${W.io.fileName}`);
      R.sync.changed(); closeSheet(); R.toast(`${n} loop(s) added`, 'ok'); R.ui.render();
      return;
    }
    const tol = R.parseNum($('#nTol').value);
    const name = $('#nName').value.trim();
    if (!name) { el.disabled = false; return R.toast('Enter a project name', 'warn'); }
    if (!isFinite(tol) || tol <= 0) { el.disabled = false; return R.toast('Tolerance must be a number like 1', 'warn'); }
    try {
      el.textContent = 'Creating…';
      await R.app.createProject({ name, client: $('#nClient').value.trim(), site: $('#nSite').value.trim(), jobNo: $('#nJob').value.trim(), tolPct: tol }, res.loops, W.io.fileName);
      closeSheet();
    } catch (e) {
      el.disabled = false; el.textContent = 'Create project';
      R.toast(e.status === 409 ? 'A project file with that name already exists. Choose another name.' : 'Could not create the project: ' + e.message, 'warn', 10000);
    }
  };

  /* ================================================================ sheet (modal) */
  function sheet(html, wide) {
    $('#sheetHost').innerHTML = `<div class="sheet-bg" data-act="bgClose"><div class="sheet ${wide ? 'wide' : ''}">${html}</div></div>`;
  }
  function closeSheet() { $('#sheetHost').innerHTML = ''; }
  A.closeSheet = closeSheet;
  A.bgClose = (el, ev) => { if (ev.target === el) closeSheet(); };

  /* ================================================================ click delegation */
  document.addEventListener('click', ev => {
    const el = ev.target.closest('[data-act]');
    if (!el) return;
    const fn = A[el.dataset.act];
    if (!fn) return;
    if (el.tagName === 'A') return;
    if (el.dataset.act !== 'bgClose') ev.preventDefault();
    Promise.resolve(fn(el, ev)).catch(e => { console.error(e); R.toast(e.message || String(e), 'warn', 8000); });
  });
})(window.RBE);
