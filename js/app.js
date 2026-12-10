/* Start-up, deep links, create/open project. */
(function (R) {
  'use strict';
  const S = R.S, U = R.U;
  R.app = {};

  R.app.deepLink = () => S.ref ? `${location.origin}${location.pathname.replace(/index\.html$/, '')}?drive=${encodeURIComponent(S.ref.driveId)}&item=${encodeURIComponent(S.ref.itemId)}` : '';

  R.app.openProject = async function (ref) {
    R.ui.showMessage('<div class="empty">Opening project…</div>');
    try {
      await R.sync.open(ref);
      history.replaceState(null, '', `?drive=${encodeURIComponent(ref.driveId)}&item=${encodeURIComponent(ref.itemId)}`);
      U.tab = 'loops'; U.detailId = null;
      U.f = { q: '', type: '', status: '', panel: '', day: '', mine: false };
      const today = R.liveDays(S.project).find(d => d.date === R.todayStr());
      if (today && (today.peopleIds || []).includes(R.sync.myPersonId())) { U.f.day = today.id; }
      R.ui.showProject();
    } catch (e) {
      console.error(e);
      R.sync.close();
      history.replaceState(null, '', location.pathname);
      R.ui.showHome({ error: 'Could not open the project: ' + (e.message || e) });
    }
  };

  R.app.createProject = async function (fields, loopFields, sourceName) {
    const project = R.newProject(fields, S.me);
    const fakeS = { project, me: S.me, pending: {} };
    for (const f of loopFields) { const l = R.newLoop(f, S.me); project.loops[l.id] = l; }
    R.upsert(fakeS, 'people', { id: R.uid('u'), name: S.me.name, email: S.me.email, role: 'Lead', createdAt: R.nowIso() });
    R.addLog(fakeS, '', '', `Project created from ${sourceName} with ${loopFields.length} loops (spares excluded)`);
    const snap = R.clone(project); snap.meta._savedBy = S.me.name;
    const blob = await R.buildWorkbook(snap);
    const safe = fields.name.replace(/[\\/:*?"<>|#%]+/g, '-').trim();
    const it = await R.graph.createProjectFile(safe + window.RBE_CONFIG.fileSuffix, blob);
    const ref = { driveId: it.parentReference.driveId, itemId: it.id, name: it.name, webUrl: it.webUrl };
    await R.sync.open(ref, { initial: { project, eTag: it.eTag, cTag: it.cTag } });
    history.replaceState(null, '', `?drive=${encodeURIComponent(ref.driveId)}&item=${encodeURIComponent(ref.itemId)}`);
    U.tab = 'plan'; U.detailId = null;
    R.ui.showProject();
    R.toast('Project created in OneDrive › ' + window.RBE_CONFIG.projectFolder, 'ok', 6000);
  };

  // sync events -> UI
  R.sync.on(what => {
    if (what === 'status') R.ui.renderStatus();
    else if (what === 'remote') R.ui.onRemote();
    else if (what === 'local') R.ui.renderStatus();
  });

  document.getElementById('btnHome').addEventListener('click', () => {
    if (U.view === 'project') R.ui.A.home(); else if (S.me) R.ui.showHome();
  });
  document.getElementById('syncPill').addEventListener('click', () => R.ui.A.syncNow());
  document.querySelectorAll('#tabs button').forEach(b => b.addEventListener('click', () => R.ui.A.tab(b)));

  // Warn before closing the tab with unsynced changes (they are still kept on the device).
  window.addEventListener('beforeunload', e => { if (R.sync.pendingCount() && navigator.onLine && S.status !== 'locked') { R.sync.persist(); } });

  R.ui.A.reload = () => location.replace(location.pathname);

  async function boot() {
    if (!R.auth.configured()) {
      R.ui.showMessage(`<div class="logo-big">RBE</div><h1 class="page" style="margin-top:18px">Almost there</h1>
        <p>This copy of the app has not been connected to Microsoft yet.</p>
        <p class="small muted">Open <b>js/config.js</b> on GitHub and paste in the Application (client) ID and Directory (tenant) ID from the Azure app registration. See SETUP.md, part C.</p>`);
      return;
    }
    let account = null;
    const params = new URLSearchParams(location.search.length > 1 ? location.search : (sessionStorage.getItem('rbe.returnSearch') || ''));
    sessionStorage.removeItem('rbe.returnSearch');
    try {
      account = await R.auth.init();
    } catch (e) {
      console.error(e);
      // Offline at start-up: MSAL may still have a cached account.
      if (!navigator.onLine) R.toast('Offline – showing data saved on this device.', '', 6000);
      else return R.ui.showMessage(`<h1 class="page">Sign-in problem</h1><p>${R.esc(e.message || e)}</p><button class="btn primary" data-act="reload">Try again</button>`);
    }
    if (!account) return R.ui.showSignIn();
    S.me = R.auth.me();
    const drive = params.get('drive'), item = params.get('item');
    if (drive && item) {
      if (R.graphIdsValid(drive, item)) return R.app.openProject({ driveId: drive, itemId: item });
      history.replaceState(null, '', location.pathname);
      return R.ui.showHome({ error: 'That project link is not valid.' });
    }
    R.ui.showHome();
  }

  // Never run inside a frame on another page (clickjacking protection - GitHub Pages
  // cannot send X-Frame-Options). MSAL's own hidden sign-in frame is same-site and is
  // handled by the parent window, so the app does not need to start inside it.
  let framed = true;
  try { framed = window.top !== window.self; } catch (e) { framed = true; }
  if (framed) {
    document.documentElement.innerHTML = '';
  } else {
    if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });
    boot();
  }
})(window.RBE);
