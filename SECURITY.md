# Security audit: RBE Site Loop Check Tracker

Audit date: 2026-12-10. Scope: every file in this repository, including the four bundled libraries.
Method: static review of all code (app and libraries), plus an automated two-user browser test that logs every
network request, attacks the app with crafted files and links, and checks that the browser blocks everything else.
Result: **43 of 43 checks passed.**

## 1. Where the app connects: complete list

| Host | Why | When |
|---|---|---|
| Your GitHub Pages site (`YOURNAME.github.io`) | Loads the app's own files (HTML/JS/CSS/icons) | Opening the app |
| `login.microsoftonline.com/consumers` (personal accounts) | Microsoft sign-in and tokens (MSAL, Authorization Code + PKCE, no secret). The Microsoft sign-in page may pass through `login.live.com`. | Sign-in / token refresh |
| `graph.microsoft.com` | Reads and saves the project Excel file, lists your project folder, "shared with me", share invite | While a project is open, and on the Projects page |
| OneDrive file hosts: `*.files.1drv.com` / `*.microsoftpersonalcontent.com` (personal OneDrive), `*.sharepoint.com` (only used with work accounts) | Downloads the Excel file from the pre-authenticated link Graph returns | When the file has changed |

Nothing else. There is no analytics, telemetry, fonts, CDN, error reporting, update check, or any connection to
Anthropic/Claude or any third party. Measured in the test: across a full two-user session, the only hosts contacted were the
app's own site, `graph.microsoft.com` and the OneDrive file host. Sign-in adds `login.microsoftonline.com`.

The Microsoft sign-in page itself, on Microsoft's domain, loads Microsoft's own resources. That's Microsoft's page, not this app.

## 2. Enforced by the browser, not just by the code

`index.html` sets a strict **Content-Security-Policy**. Even if some code tried to reach another host, the browser refuses:

```
default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:;
manifest-src 'self'; worker-src 'self';
connect-src 'self' https://login.microsoftonline.com https://graph.microsoft.com
            https://*.files.1drv.com https://*.microsoftpersonalcontent.com https://*.sharepoint.com;
frame-src 'self' https://login.microsoftonline.com https://login.live.com; base-uri 'none'; form-action 'none'; object-src 'none'
```

Verified in the test:
- A `fetch()` to an outside host is blocked.
- An image "beacon" to an outside host is blocked.
- An injected inline `<script>` doesn't run (so `eval` is unreachable).
- A network trap counted **zero** requests leaving the browser for the outside host.

`'unsafe-inline'` applies to **styles only**. CSS can't load anything from outside because images and fonts are limited to this site.

Also in place:
- `referrer` = `no-referrer`, so file and drive IDs in the page address are never sent to other sites.

## 3. Defence in depth inside the code

| Control | Where |
|---|---|
| **Graph allow-list:** only 8 exact request shapes (method + path pattern) can be sent. Anything else is refused before it leaves. | `js/graph.js` `ALLOWED` |
| **Drive/item ID check:** link parameters must be plain IDs. A crafted link such as `?drive=../../me` is rejected, and no request is made (tested). | `js/graph.js`, `js/app.js` |
| **Download host check:** the file is only downloaded over `https` from Microsoft's OneDrive file hosts listed above. | `js/graph.js` |
| **Pasted links:** only `https` OneDrive links (`1drv.ms`, `onedrive.live.com`, SharePoint) are accepted. | `js/graph.js` |
| **Untrusted-file sanitiser:** everything read from the Excel file or the device cache is cleaned before use. IDs must be `[A-Za-z0-9_-]` and not `__proto__`/`constructor`. Enums are whitelisted, numbers forced to numbers, control characters stripped, lengths capped. | `js/model.js` `sanitizeProject` |
| **HTML escaping:** all file-derived text shown on screen is escaped. A crafted file with `<script>`, `onerror=`, `onload=` and `"` break-outs produced **no** executable element (tested). | `js/ui.js` |
| **No Excel formulas:** everything typed is written as text. `=HYPERLINK(...)` stays text (tested). | `js/workbook.js` |
| **Prototype-pollution guard** around the IO-list reader (see 6). | `js/ioimport.js` |
| **Clickjacking:** the app shows nothing if another site puts it in a frame (tested). | `js/app.js` |
| **No inline script or event handlers** anywhere, which the CSP requires. | all |
| **No test back-doors:** the automated tests live outside this repository and swap the sign-in file from outside. The production code has no mock or bypass. | — |
| **Sharing** only happens when you press **Share** and confirm. The invite gives **edit on that one file only**. | `js/ui.js` |
| **Sign out** can also wipe all project data from the device (recommended on shared devices). | `js/ui.js` |

## 4. Who can get at the data

- The project data lives **only** in the project Excel file in your OneDrive, plus a working copy on each device that opened it.
- Reading it needs a sign-in to a Microsoft account that has OneDrive permission on **that file**. Only you grant that, by sharing it with your coworker's account. The app is set to personal Microsoft accounts only, so work/school accounts can't sign in.
- The app's web page is public (GitHub Pages), but it's just code. Without an RBE sign-in and file access it can show nothing.
- Tokens can only be issued to the exact redirect address you register in Azure. Another website can't use this app registration to get tokens.
- Neither Claude nor Anthropic has, or ever had, any access: there's no credential, endpoint or connection to Anthropic in the code, and the app has never been connected to your tenant.

## 5. Residual risks: be aware

| Risk | Detail | Mitigation |
|---|---|---|
| Broad Graph permission | `Files.ReadWrite.All` is the only Microsoft permission that lets your coworker open a file **shared from your** OneDrive. Technically it lets the app touch any file the signed-in user can access. The code limits what's actually done (allow-list above). | Keep the repository under your control. Review any change before committing. |
| Personal accounts | No administrator, audit log or sign-in policy: each Outlook account's password is the only lock. Anyone with a Microsoft account can sign in to the app, but sees only their own OneDrive. | Both users: turn on two-step verification on the Microsoft account. Share the project file only with your coworker. |
| Client data location | The project data is in a personal OneDrive. | Check this is acceptable under your client or employer agreements. |
| Device copy | The working copy of the project sits unencrypted in the browser's storage (IndexedDB) on each phone/laptop, like any offline web app. | Use a screen lock on phones. Use "Sign out" › "delete data" on shared devices. |
| Tokens in browser storage | MSAL keeps sign-in tokens in `localStorage` so you stay signed in. A script-injection bug could steal them. | The CSP and escaping above block script injection, and that was tested. |
| Public code | The repository is public, so anyone can read the code (not the data). The client ID and tenant ID aren't secrets. | Private GitHub Pages needs GitHub Enterprise Cloud. |
| GitHub | GitHub serves the app files and sees visitor IP addresses, not project data. Anyone who can push to your repository can change the app. | Turn on two-factor authentication on your GitHub account. |
| SheetJS 0.18.5 | Two published advisories for **crafted** spreadsheets: prototype pollution (GHSA-4r6h-8v6p-xvw6) and slow-regex DoS (GHSA-5pgg-2g8v-p4x9). They only matter when you import an IO list that someone built to attack it. | Pollution guard added. Recommended: replace with SheetJS 0.20.3, or remove SheetJS and read IO lists with ExcelJS. See README. |
| Other library advisories | `npm audit` lists `glob`, `unzipper` and `uuid` inside ExcelJS's **Node.js** dependencies. | They aren't in the browser bundle, or not in any code path the app uses. Not exploitable here. |

## 6. Library inventory

See `vendor/CHECKSUMS.txt` (versions and SHA-256). Static scan of the libraries:
- **ExcelJS, SheetJS, JSZip:** zero network calls (`fetch`/`XMLHttpRequest`/`WebSocket`/`sendBeacon` don't occur). The URLs inside them are XML namespace names and licence comments, never requested.
- **MSAL:** network calls only to the Microsoft login authority you configure. It contains an Azure-VM region lookup (`169.254.169.254`) that runs only for server apps configured with an Azure region. This app never sets that, and the CSP would block it anyway.
- No library uses `eval`/`new Function` in a path that runs in a browser. The app runs with `eval` disabled by the CSP, and the full test passed with zero violations.
