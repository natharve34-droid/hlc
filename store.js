/* On-device storage (IndexedDB). Holds, per project file:
 *   project  - the full merged project (so the app works offline / after reload)
 *   pending  - changes not yet confirmed in the Excel file
 *   eTag/cTag of the file version the project was last merged with
 * plus a small "recent projects" list in localStorage. */
(function (R) {
  'use strict';
  const DB = 'rbe-loopcheck', STORE = 'projects';
  let dbp;
  function db() {
    if (!dbp) dbp = new Promise((res, rej) => {
      const r = indexedDB.open(DB, 1);
      r.onupgradeneeded = () => r.result.createObjectStore(STORE);
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
    return dbp;
  }
  function tx(mode, fn) {
    return db().then(d => new Promise((res, rej) => {
      const t = d.transaction(STORE, mode), s = t.objectStore(STORE);
      const out = fn(s);
      t.oncomplete = () => res(out && out.result !== undefined ? out.result : undefined);
      t.onerror = () => rej(t.error);
    }));
  }
  const key = (driveId, itemId) => driveId + '|' + itemId;

  R.store = {
    save(rec) { return tx('readwrite', s => s.put(rec, key(rec.driveId, rec.itemId))); },
    load(driveId, itemId) { return tx('readonly', s => s.get(key(driveId, itemId))); },
    remove(driveId, itemId) { return tx('readwrite', s => s.delete(key(driveId, itemId))); },

    async wipe() {
      await tx('readwrite', s => s.clear());
      ['rbe.recent', 'rbe.clockOffset'].forEach(k => localStorage.removeItem(k));
    },
    recent() { try { return JSON.parse(localStorage.getItem('rbe.recent') || '[]'); } catch (e) { return []; } },
    addRecent(r) {
      const list = R.store.recent().filter(x => !(x.driveId === r.driveId && x.itemId === r.itemId));
      list.unshift({ driveId: r.driveId, itemId: r.itemId, name: r.name, owner: r.owner || '', openedAt: new Date().toISOString() });
      localStorage.setItem('rbe.recent', JSON.stringify(list.slice(0, 12)));
    },
    forgetRecent(driveId, itemId) {
      localStorage.setItem('rbe.recent', JSON.stringify(R.store.recent().filter(x => !(x.driveId === driveId && x.itemId === itemId))));
    }
  };
})(window.RBE);
