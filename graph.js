/* Microsoft Graph calls. Only these endpoints are used:
 *   GET  /me
 *   GET  /me/drive/root:/<folder>:/children           list my project folder
 *   PUT  /me/drive/root:/<folder>/<name>:/content       create a new project file
 *   GET  /me/drive/sharedWithMe  (+ /search/query fallback)   files shared with me
 *   GET  /shares/{u!base64url}/driveItem                 open a pasted share link
 *   GET  /drives/{d}/items/{i}                           eTag + @microsoft.graph.downloadUrl
 *   PUT  /drives/{d}/items/{i}/content  (If-Match)       save
 *   POST /drives/{d}/items/{i}/invite                    "Share with tester"
 */
(function (R) {
  'use strict';
  const BASE = 'https://graph.microsoft.com/v1.0';
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  class GraphError extends Error {
    constructor(status, body, msg) { super(msg || ('Graph ' + status)); this.status = status; this.body = body; }
  }
  R.GraphError = GraphError;

  // Only these Graph requests can ever be made (method + path pattern). Anything else is refused.
  const ALLOWED = [
    ['GET', /^\/me\/drive\/root:\/[^?]+:\/children\?/],
    ['PUT', /^\/me\/drive\/root:\/[^?]+:\/content\?@microsoft\.graph\.conflictBehavior=fail$/],
    ['GET', /^\/me\/drive\/sharedWithMe\?\$top=\d+$/],
    ['POST', /^\/search\/query$/],
    ['GET', /^\/shares\/u![A-Za-z0-9_-]+\/driveItem$/],
    ['GET', /^\/drives\/[A-Za-z0-9!_-]+\/items\/[A-Za-z0-9!_-]+(\?\$select=[A-Za-z,]+)?$/],
    ['PUT', /^\/drives\/[A-Za-z0-9!_-]+\/items\/[A-Za-z0-9!_-]+\/content$/],
    ['POST', /^\/drives\/[A-Za-z0-9!_-]+\/items\/[A-Za-z0-9!_-]+\/invite$/]
  ];
  const DRIVE_ID_RE = /^[A-Za-z0-9!_-]{1,200}$/;
  function checkIds(driveId, itemId) {
    if (!DRIVE_ID_RE.test(String(driveId)) || !DRIVE_ID_RE.test(String(itemId))) throw new GraphError(400, null, 'Invalid project link.');
  }
  R.graphIdsValid = (d, i) => DRIVE_ID_RE.test(String(d)) && DRIVE_ID_RE.test(String(i));

  // Hosts Microsoft serves OneDrive files from. Personal OneDrive: *.files.1drv.com and
  // *.microsoftpersonalcontent.com. Work OneDrive/SharePoint: *.sharepoint.com.
  // (Must match connect-src in index.html.)
  R.isFileHost = h => /(^|\.)(files\.1drv\.com|microsoftpersonalcontent\.com|sharepoint\.com)$/i.test(h);

  // The pre-authenticated download URL Graph returns must be https on a SharePoint/OneDrive-for-Business host.
  function checkDownloadUrl(u) {
    let url;
    try { url = new URL(u); } catch (e) { throw new GraphError(400, null, 'Invalid download URL.'); }
    const hosts = (window.RBE_CONFIG.sharePointHosts || []).map(h => h.toLowerCase());
    const okHost = hosts.length ? hosts.includes(url.hostname.toLowerCase()) : R.isFileHost(url.hostname);
    if (url.protocol !== 'https:' || !okHost) throw new GraphError(400, null, 'Refused to download from ' + url.hostname);
    return url.href;
  }

  async function call(method, path, opts) {
    opts = opts || {};
    if (!ALLOWED.some(([m, re]) => m === method && re.test(path))) throw new GraphError(400, null, 'Blocked request: ' + method + ' ' + path.split('?')[0]);
    for (let attempt = 0; ; attempt++) {
      const token = await R.auth.token();
      const headers = Object.assign({ Authorization: 'Bearer ' + token }, opts.headers || {});
      let body = opts.body;
      if (body && !(body instanceof Blob) && !(body instanceof ArrayBuffer) && typeof body !== 'string') {
        body = JSON.stringify(body); headers['Content-Type'] = 'application/json';
      }
      const res = await fetch(BASE + path, { method, headers, body, cache: 'no-store', credentials: 'omit', referrerPolicy: 'no-referrer' });
      if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 4) {
        const ra = Number(res.headers.get('Retry-After')) || (2 ** attempt * 2);
        await new Promise(r => setTimeout(r, Math.min(ra, 60) * 1000));
        continue;
      }
      const text = await res.text();
      let json = null;
      try { json = text ? JSON.parse(text) : null; } catch (e) { /* not JSON */ }
      if (!res.ok) {
        const msg = (json && json.error && json.error.message) || text || res.statusText;
        throw new GraphError(res.status, json, `${res.status}: ${msg}`);
      }
      return json;
    }
  }
  const enc = s => s.split('/').map(encodeURIComponent).join('/');

  function encodeShareUrl(url) {
    const b64 = btoa(unescape(encodeURIComponent(url.trim())));
    return 'u!' + b64.replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  }

  // Normalise any driveItem / remoteItem / search hit into {driveId, itemId, name, webUrl, owner, modified}
  function ref(it) {
    const r = it.remoteItem || it;
    const out = {
      driveId: (r.parentReference && r.parentReference.driveId) || (it.parentReference && it.parentReference.driveId),
      itemId: r.id, name: r.name || it.name, webUrl: r.webUrl || it.webUrl,
      owner: (r.shared && r.shared.owner && r.shared.owner.user && r.shared.owner.user.displayName) ||
        (r.createdBy && r.createdBy.user && r.createdBy.user.displayName) || '',
      modified: r.lastModifiedDateTime || it.lastModifiedDateTime || ''
    };
    out.webUrl = R.safeWebUrl(out.webUrl);
    return out;
  }
  // Only https SharePoint links are ever shown as "Open in Excel for the web".
  R.safeWebUrl = u => { try { const x = new URL(u); return x.protocol === 'https:' && /(^|\.)(onedrive\.live\.com|1drv\.ms|sharepoint\.com)$/i.test(x.hostname) ? x.href : ''; } catch (e) { return ''; } };

  R.graph = {
    XLSX_MIME,

    async listMyProjects() {
      const folder = window.RBE_CONFIG.projectFolder;
      try {
        const j = await call('GET', `/me/drive/root:/${enc(folder)}:/children?$top=200&$select=id,name,file,parentReference,webUrl,lastModifiedDateTime,createdBy`);
        return j.value.filter(x => x.file && /\.xlsx$/i.test(x.name)).map(ref);
      } catch (e) {
        if (e.status === 404) return [];   // folder not created yet
        throw e;
      }
    },

    // "Shared with me". The classic /sharedWithMe endpoint is deprecated by
    // Microsoft (degraded, then retired), so if it fails or returns nothing we
    // fall back to the Microsoft Search API, which also finds shared files.
    async listShared() {
      const suffix = window.RBE_CONFIG.fileSuffix;
      const out = new Map();
      try {
        const j = await call('GET', '/me/drive/sharedWithMe?$top=200');
        for (const it of j.value || []) {
          const r = ref(it);
          if (r.itemId && /\.xlsx$/i.test(r.name || '')) out.set(r.driveId + '|' + r.itemId, r);
        }
      } catch (e) { /* deprecated / not available - use search below */ }
      try {
        const q = '"' + suffix.replace(/\.xlsx$/i, '').replace(/^\s*-\s*/, '').trim() + '" filetype:xlsx';
        const j = await call('POST', '/search/query', {
          body: { requests: [{ entityTypes: ['driveItem'], query: { queryString: q }, from: 0, size: 50 }] }
        });
        for (const c of (j.value || [])) for (const hc of (c.hitsContainers || [])) for (const h of (hc.hits || [])) {
          const r = ref(h.resource || {});
          if (r.itemId && r.driveId && /\.xlsx$/i.test(r.name || '')) out.set(r.driveId + '|' + r.itemId, r);
        }
      } catch (e) { /* search not available (e.g. personal account) */ }
      return [...out.values()];
    },

    async resolveShareLink(url) {
      let u; try { u = new URL(url); } catch (e) { throw new GraphError(400, null, 'Not a valid link'); }
      if (u.protocol !== 'https:' || !/(^|\.)(sharepoint\.com|1drv\.ms|onedrive\.live\.com)$/i.test(u.hostname)) throw new GraphError(400, null, 'Only OneDrive/SharePoint links are accepted.');
      const it = await call('GET', `/shares/${encodeShareUrl(url)}/driveItem`);
      return ref(it);
    },

    // Metadata incl. eTag, cTag and the pre-authenticated download URL.
    item: (driveId, itemId) => { checkIds(driveId, itemId); return call('GET', `/drives/${driveId}/items/${itemId}`); },
    // Light-weight version for polling.
    itemTags: (driveId, itemId) => { checkIds(driveId, itemId); return call('GET', `/drives/${driveId}/items/${itemId}?$select=id,name,eTag,cTag,lastModifiedDateTime,lastModifiedBy,size,webUrl`); },

    async download(downloadUrl) {
      // downloadUrl is pre-authenticated and CORS-enabled - no Authorization header.
      const res = await fetch(checkDownloadUrl(downloadUrl), { cache: 'no-store', credentials: 'omit', referrerPolicy: 'no-referrer' });
      if (!res.ok) throw new GraphError(res.status, null, 'Download failed: ' + res.status);
      return res.arrayBuffer();
    },

    // Save with optimistic concurrency. Throws GraphError 412 (someone saved
    // first) or 423 (file locked, e.g. open in desktop Excel).
    upload: (driveId, itemId, blob, eTag) => checkIds(driveId, itemId) ||
      call('PUT', `/drives/${driveId}/items/${itemId}/content`, { headers: { 'If-Match': eTag, 'Content-Type': XLSX_MIME }, body: blob }),

    async createProjectFile(fileName, blob) {
      const folder = window.RBE_CONFIG.projectFolder;
      const it = await call('PUT', `/me/drive/root:/${enc(folder)}/${enc(fileName)}:/content?@microsoft.graph.conflictBehavior=fail`,
        { headers: { 'Content-Type': XLSX_MIME }, body: blob });
      return it;
    },

    invite: (driveId, itemId, email, message) => checkIds(driveId, itemId) ||
      call('POST', `/drives/${driveId}/items/${itemId}/invite`, {
        body: { recipients: [{ email }], roles: ['write'], requireSignIn: true, sendInvitation: true, message: message || '' }
      })
  };
})(window.RBE);
