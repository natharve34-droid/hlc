/* Small shared helpers. Everything hangs off window.RBE. */
window.RBE = window.RBE || {};
(function (R) {
  'use strict';

  // Device-clock correction. Each successful upload tells us the server's
  // lastModifiedDateTime; we keep the difference so "newest wins" compares
  // like with like even if one phone's clock is a few minutes out.
  let clockOffsetMs = Number(localStorage.getItem('rbe.clockOffset') || 0);
  R.setServerTime = function (serverIso, localMsAtResponse) {
    const s = Date.parse(serverIso);
    if (!isFinite(s)) return;
    // lastModifiedDateTime has 1 s resolution; ignore tiny differences.
    const off = s - localMsAtResponse;
    if (Math.abs(off - clockOffsetMs) > 2000) {
      clockOffsetMs = Math.abs(off) < 2000 ? 0 : off;
      localStorage.setItem('rbe.clockOffset', String(clockOffsetMs));
    }
  };
  R.nowMs = () => Date.now() + clockOffsetMs;
  R.nowIso = () => new Date(R.nowMs()).toISOString();

  R.uid = function (prefix) {
    const a = new Uint8Array(8);
    crypto.getRandomValues(a);
    return (prefix || '') + Array.from(a, b => b.toString(36).padStart(2, '0')).join('').slice(0, 12);
  };

  R.esc = function (s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  };

  R.debounce = function (fn, ms) {
    let t;
    const d = function (...a) { clearTimeout(t); t = setTimeout(() => fn.apply(this, a), ms); };
    d.cancel = () => clearTimeout(t);
    return d;
  };

  R.clone = o => JSON.parse(JSON.stringify(o));

  R.fmtTime = function (iso) {
    if (!iso) return '';
    const d = new Date(iso);
    if (isNaN(d)) return String(iso);
    const p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
  };
  R.fmtDate = function (iso) {
    if (!iso) return '';
    const d = new Date(iso.length === 10 ? iso + 'T00:00:00' : iso);
    if (isNaN(d)) return String(iso);
    return d.toLocaleDateString(undefined, { weekday: 'short', day: 'numeric', month: 'short' });
  };
  R.todayStr = function () {
    const d = new Date(), p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
  };
  R.ago = function (iso) {
    const s = Math.round((R.nowMs() - Date.parse(iso)) / 1000);
    if (!isFinite(s)) return '';
    if (s < 60) return 'just now';
    if (s < 3600) return Math.round(s / 60) + ' min ago';
    if (s < 86400) return Math.round(s / 3600) + ' h ago';
    return R.fmtTime(iso);
  };

  // Numbers typed on site: accept "12,5" as 12.5, ignore spaces.
  R.parseNum = function (v) {
    if (v === null || v === undefined) return NaN;
    if (typeof v === 'number') return v;
    const s = String(v).trim().replace(/\s+/g, '').replace(',', '.');
    if (s === '' || !/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(s)) return NaN;
    return Number(s);
  };

  R.toast = function (msg, kind, ms) {
    const host = document.getElementById('toasts');
    if (!host) return;
    const el = document.createElement('div');
    el.className = 'toast ' + (kind || '');
    el.textContent = msg;
    host.appendChild(el);
    setTimeout(() => el.classList.add('out'), ms || 4500);
    setTimeout(() => el.remove(), (ms || 4500) + 400);
  };

  R.downloadBlob = function (blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  };

  // Simple stable string hash (FNV-1a), used to spot rows edited by hand in Excel.
  R.hash = function (s) {
    let h = 0x811c9dc5;
    for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193); }
    return (h >>> 0).toString(36);
  };
})(window.RBE);
