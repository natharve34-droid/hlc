# RBE Site Loop Check Tracker

A static web app (GitHub Pages) for running loop checks on site from phones and laptops. Two or more testers enter
readings as they go, see each other's progress live, and plan which loops are tested on which day and by whom.

- **Sign-in:** personal Microsoft (Outlook) accounts by default, or work accounts (`accountType` in `js/config.js`). MSAL.js, redirect flow.
- **Data:** one formatted `.xlsx` per project in the owner's OneDrive, read and written via Microsoft Graph.
  There's no backend, no database, and no other cloud service.
- **Access control:** normal OneDrive file sharing (the in-app "Share with tester" button sends a Graph invite with edit rights).
- **Offline:** the project and every unsynced change are kept in IndexedDB on the device and pushed when the connection returns.

**Setup: see [SETUP.md](SETUP.md). Security audit: see [SECURITY.md](SECURITY.md).** The only file to edit is [`js/config.js`](js/config.js).

## How sync works
| Step | What happens |
|---|---|
| Poll | Every 9 s while visible, and at once when the app comes to the front: `GET item?$select=eTag,cTag`. It downloads only if the content changed. |
| Download | `GET item` → `@microsoft.graph.downloadUrl` → `fetch` (pre-authenticated, avoids `/content` redirect CORS issues). |
| Merge | Every loop, person, day and log entry has a stable id and `updatedAt`. Merge is item by item and the newest wins. If your change loses on the same loop, you're told which loop. |
| Save | The whole workbook is rebuilt and saved with `PUT …/content` and `If-Match: <eTag>`. On **412**: re-download, merge, retry. On **423** (open in desktop Excel): keep the change queued, show a warning, retry every 20 s. |
| Pending | A change is cleared only after the exact version uploaded. If a newer local version exists after a merge, it's pushed again. |
| Clock | Each upload response's `lastModifiedDateTime` is used to correct the device clock offset, so "newest" compares server-aligned times. |
| Hand edits | A hidden sheet stores a hash of each Loops row as the app wrote it. A row changed in Excel counts as a new change by "*name* (Excel)" at the file's modified time. |

## Files
```
index.html            page shell
js/config.js          ← CONFIG (client ID, account type, folder name, timings)
js/auth.js            MSAL sign-in
js/graph.js           Microsoft Graph calls
js/sync.js            poll / pull / merge / push / offline queue
js/model.js           data model, acceptance bands, status rules, merge
js/workbook.js        build + read the project Excel (ExcelJS)
js/ioimport.js        IO list reader + click-to-map mapper rules (SheetJS)
js/docx.js            Loop Verification Test .docx export (JSZip)
js/ui.js, js/app.js   screens and start-up
vendor/               bundled MSAL 4.30, ExcelJS 4.4, SheetJS 0.18.5, JSZip 3.10 (+ licences, CHECKSUMS.txt)
sw.js                 offline app shell (same-site files only)
```

## Rules carried over from the TIA AWL generator
- Spares (tag or description containing "spare", or no tag) are left out.
- Points are bucketed AI / DI / AO / DO from the signal-type column.
- Acceptance bands at 4 / 12 / 20 mA = 0 / 50 / 100 % of range ± tolerance × span (default ±1 % of range). Tolerance can be set per project and per loop.
- Document sections: Test 002 AI, 003 DI, 004 AO, 005 DO, and optionally 006 Ignition.

## Upgrading SheetJS (recommended, see SECURITY.md §5)
SheetJS no longer publishes to npm, so the bundled 0.18.5 is the last npm version. To upgrade:
download `xlsx.full.min.js` from the official SheetJS site (https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js),
then on GitHub open `vendor/` › Add file › Upload files, upload it with the same name to replace the old one, and commit.
