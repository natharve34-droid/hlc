# RBE Site Loop Check: setup guide

Follow these steps in order. Each step says exactly what to click. Allow about 45 minutes.
The only file you ever edit is `js/config.js`.

**What you need**
- Your **RBE work** Microsoft 365 account. Personal accounts (outlook.com/hotmail) are not supported. See the end of this guide.
- A GitHub account (free is fine).
- Possibly an RBE Microsoft 365 administrator for one click in Part C, step 9 ("Grant admin consent"). If that isn't you, IT has to do it.

---

## Part A: Get the files ready

1. Unzip `rbe-loopcheck.zip` on your laptop. You get a folder called `rbe-loopcheck` that contains:
   `index.html`, `manifest.webmanifest`, `sw.js`, `.nojekyll`, `README.md`, `SETUP.md`, `SECURITY.md`, and the folders
   `css`, `js`, `vendor`, `icons`.
2. Don't rename or move anything inside the folder.

## Part B: Put the app on GitHub Pages

1. Go to <https://github.com> and sign in.
2. Top right, click **+** › **New repository**.
3. **Repository name:** `rbe-loopcheck` (lower case, exactly like that, so the address in this guide matches).
4. Choose **Public**. GitHub Pages is free only for public repositories, unless you pay for GitHub Pro or Team.
   This is safe: the code holds no passwords or keys, and the client ID and tenant ID are not secrets.
   **No project data is ever in the repository.** It lives only in your OneDrive and on the devices.
5. Leave "Add a README", ".gitignore" and "license" **unticked**. Click **Create repository**.
6. On the next page, click the link **"uploading an existing file"**.
7. Open the unzipped `rbe-loopcheck` folder on your laptop, select **everything inside it** (Ctrl+A / Cmd+A), and drag
   it into the browser window. The folders must upload too, so use Chrome or Edge, which keep the folder structure.
   - `.nojekyll` is hidden on Mac and Windows, and it's fine if it doesn't upload.
8. Wait until every file is listed. You should see paths like `js/config.js` and `vendor/msal-browser.min.js`.
   Scroll down and click **Commit changes**.
9. In the repository, click **Settings** (top menu) › **Pages** (left menu).
10. Under **Build and deployment** › **Source**, choose **Deploy from a branch**. Under **Branch**, choose **main** and **/ (root)**, then click **Save**.
11. Wait 1–2 minutes and refresh the page. At the top it says **"Your site is live at https://YOURNAME.github.io/rbe-loopcheck/"**.
12. On the same Pages screen, make sure **Enforce HTTPS** is ticked.
13. Turn on two-factor authentication for your GitHub account if it isn't already on (your avatar › Settings › Password and authentication). Anyone who can change this repository can change the app.
14. **Copy that address exactly, including the `/` at the end.** This is your **APP URL**. Paste it into a notepad.
15. Open the APP URL. You should see **"Almost there … has not been connected to Microsoft yet."** That's correct for now.

## Part C: Register the app with Microsoft (Entra ID)

1. Go to <https://entra.microsoft.com> and sign in with your **RBE work account**.
   - If you get "access denied", or "App registrations" is missing or you can't create one, RBE has turned off
     app registration for normal users. Send IT the text in the box at the end of Part C and ask them to do steps 2–9 for you.
2. In the left menu, go to **Identity** (or **Entra ID**) › **Applications** › **App registrations**.
3. Click **+ New registration**.
4. **Name:** `RBE Site Loop Check`
5. **Supported account types:** choose **"Accounts in this organizational directory only (RBE only - Single tenant)"**.
6. **Redirect URI:** in the first drop-down choose **Single-page application (SPA)**. In the box, paste your **APP URL** from Part B step 14,
   for example `https://YOURNAME.github.io/rbe-loopcheck/`, with the `/` at the end. Click **Register**.
7. You're now on the app's **Overview** page. Copy these two values into your notepad:
   - **Application (client) ID**
   - **Directory (tenant) ID**
8. Left menu **API permissions**:
   1. `Microsoft Graph › User.Read` is already listed. Leave it.
   2. Click **+ Add a permission** › **Microsoft Graph** › **Delegated permissions**.
   3. In the search box, type `Files`. Open the **Files** group and tick **Files.ReadWrite.All**.
   4. Click **Add permissions**.
9. **Grant admin consent.** On the same page, click **"Grant admin consent for RBE"** › **Yes**.
   - When it's done, both rows show a green tick and **"Granted for RBE"**.
   - If the button is **greyed out**, you aren't an admin. Send IT this message:

   > Please grant tenant-wide admin consent for the app registration **"RBE Site Loop Check"**
   > (Application ID: *paste client ID*). It needs the delegated Microsoft Graph permissions **User.Read** and **Files.ReadWrite.All**.
   > It's an in-house single-page web app. Signed-in users read and write the loop-check Excel files they own or
   > that are shared with them in OneDrive/SharePoint, and share those files with colleagues. No application
   > (background) permissions and no client secret are used.

   Why: `User.Read` never needs an admin. `Files.ReadWrite.All` is listed by Microsoft as "admin consent not required",
   **but** since mid-2025 Microsoft's default ("Microsoft managed") user-consent policy blocks ordinary users from approving
   `Files.*.All` and `Sites.*.All`. In a typical tenant, users therefore see **"Need admin approval"** until an admin grants
   consent once for everybody. After that, neither you nor your colleague sees any consent prompt.
10. **Limit who can use the app (recommended):** go to **Enterprise applications** (left menu, under Applications), open **RBE Site Loop Check** › **Properties**, set **Assignment required?** to **Yes**, and click **Save**. Then go to **Users and groups** › **+ Add user/group** and add yourself and your colleague. Nobody else in RBE can sign in to the app.
11. Left menu **Authentication**: check that your APP URL is listed under **Single-page application**. Leave
    **"Access tokens"** and **"ID tokens"** (implicit grant) **unticked**. If you changed anything, click **Save**.

## Part D: Connect the app to your registration (config.js)

1. On GitHub, open your `rbe-loopcheck` repository, then click the `js` folder › `config.js`.
2. Click the **pencil icon** (Edit this file), top right of the file.
3. Replace `PASTE-APPLICATION-CLIENT-ID-HERE` with your **Application (client) ID**. Keep the quotes.
4. Replace `PASTE-DIRECTORY-TENANT-ID-HERE` with your **Directory (tenant) ID**. Keep the quotes.
   It should look like this:
   ```js
   clientId: "1b2c3d4e-....-............",
   tenantId: "9f8e7d6c-....-............",
   ```
5. Optional extra lock: find RBE's SharePoint host names. Open OneDrive in a browser and look at the address bar,
   e.g. `rbe-my.sharepoint.com`. Then set `sharePointHosts: ["rbe-my.sharepoint.com", "rbe.sharepoint.com"]`.
   File downloads are then accepted only from those two hosts.
6. Click **Commit changes…** › **Commit changes**.
7. Wait 1–2 minutes (GitHub Pages rebuilds), then open your APP URL and press **Ctrl+F5** (Mac: **Cmd+Shift+R**).
   You should now see **"Sign in with Microsoft"**.

## Part E: First sign-in and create a project (on your laptop)

1. Open the APP URL and click **Sign in with Microsoft**. Pick your RBE work account. You come back to the app's **Projects** page.
2. Click **＋ New project from an IO list** and choose the IO list `.xlsx`.
3. Check the mapping:
   - The **yellow row** is the header row. If it's wrong, tap the correct **row number** on the left.
   - Each field button shows the column it uses, e.g. *Tag (A)*. To change one, tap the field button, then tap a cell in the right column.
     Tapping the same column again un-assigns it. **Tag** and **Signal type** are required.
   - Below the grid, check the counts: AI / DI / AO / DO, spares left out, and any rows **skipped because the
     signal type isn't AI/DI/AO/DO**. Fix the type column in the IO list if you need those rows.
4. Fill in **Project name**, Client, Site, Job No. and **tolerance** (default ±1 % of range), then click **Create project**.
5. The app creates **OneDrive › RBE Loop Checks › "<Project name> - Loop Check.xlsx"** and opens the project on the **Plan** tab.

## Part F: Give your colleague access

1. Go to the **Project** tab › **Share with tester**. Type your colleague's RBE email and click **Share** › **OK**.
   Nothing is sent until you press the button. He gets a OneDrive email and **edit** access to that one file only.
2. Under **App link to this project**, click **Copy**. Send the link to him in Teams or email.
3. On his phone, he opens the link, taps **Sign in with Microsoft**, signs in with **his own RBE account**, and the project opens.
4. Both of you, install it as a phone app (optional, recommended):
   - **iPhone (Safari):** Share button › **Add to Home Screen**.
   - **Android (Chrome):** ⋮ menu › **Add to Home screen** / **Install app**.
5. Next time, the **Projects** page on each device shows the project under **Recent on this device**.
   There are also **My projects** and **Shared with me** lists, and a box to paste a OneDrive/SharePoint share link.

## Part G: Plan the days

1. **Plan** tab › **＋ Add test day**. Set the date, an optional label (e.g. "Day 1 – RIO-01"), and tick who is on site. Click **Save**.
2. On the day card, click **Add loops to this day**. The Loops list opens in selection mode, showing loops that aren't scheduled yet.
3. Narrow the list (e.g. pick a panel in **All panels** and tap **AI**), tap **All shown** (or tick loops one by one),
   then pick the day in **Set test day…** in the blue bar. **Assign to…** does the same for a person.
4. On site, **👤 Mine** shows the loops assigned to you, or on a day you're on. **Today** shows today's loops.

## Part H: On site, during testing

1. Open a loop from the list. Tap **🔧 I'm testing this now** so your colleague sees it's taken.
   Entering the first reading does this automatically. Claims expire after 30 minutes.
2. **AI / AO:** type the 4, 12 and 20 mA readings. **Enter** jumps to the next box. Each box turns **green ✓** inside the band and **red ✗** outside it.
   Set **Wire break** to Pass / Fail / N/A. **DI / DO:** tap Pass/Fail for the **OFF** and **ON** states.
3. The result is worked out for you (Passed / Failed / In progress). Choose **Issue** or **N/A** to override it. Add a comment or a punch-list issue if needed.
4. Tap **Next loop ▶** to move through your filtered list.
5. Watch the pill in the top right:
   - **Synced ✓**: saved in the Excel file.
   - **Not synced (n)**: n changes are waiting. They upload by themselves within a couple of seconds.
   - **Offline · not synced (n)**: no signal. Keep working. Everything is kept on the phone and uploads when signal is back, even if you close the app.
   - Red banner **"File is open in Excel — close it to sync"**: someone has the file open in desktop Excel. Close it. The app retries every 20 seconds.
6. **Keep the Excel file closed while testing.** Open it afterwards, or download a copy from **Project › Copy of Excel file**.

## Part I: After testing

- **Project › Loop Check document (.docx)** downloads the filled-in Loop Verification Test (Test 002 AI, 003 DI, 004 AO and 005 DO).
  Tick **Include Test 006 Ignition** if you need it.
- Open the Excel file from OneDrive. It has the sheets **Summary**, **Loops**, **Plan**, **People** and **Log**.
  - Don't delete, rename or reorder the header row of **Loops**. The app reads it by header name.
  - Changing values in rows is fine. The next time the app opens the file, it takes your changes as a new change
    made by "*your name* (Excel)".
  - Deleting a row in Loops removes that loop from the project.
  - The hidden sheet holds the app's sync data. Leave it alone.

## Part J: Updating the app later

Replace or edit files in the GitHub repository (Add file › Upload files, or the pencil icon) and commit.
Phones pick up the new version the next time the app is opened online. Projects and unsynced changes aren't affected.

---

## Troubleshooting

| You see | Cause and fix |
|---|---|
| `AADSTS50011` redirect URI mismatch | The address in the browser doesn't exactly match the SPA redirect URI. Check Part C step 6. Mind the trailing `/` and `https`. |
| "Need admin approval" / `AADSTS65001` / `AADSTS90094` | Admin consent hasn't been granted. See Part C step 9. |
| `AADSTS50020` user account doesn't exist in tenant | Someone outside RBE signed in. They must be invited as a guest into the RBE tenant (IT) and then sign in with that account. |
| "Shared with me" finds nothing | Microsoft has deprecated the classic "shared with me" API, so the app falls back to search, which can take minutes to index new shares. Use the **app link** or paste the OneDrive share link instead. These always work. |
| Colleague gets "You do not have access to this file" | Share it again from **Project › Share with tester**, or share it from OneDrive with **Can edit**. |
| "Not synced (n)" never goes away | Tap the pill to sync now. If a red banner shows an error, read it. Changes are never thrown away. |
| Sharing fails | RBE may block sharing outside the company, or with that address. Share from OneDrive instead. |
| Blank page after an update | Hard refresh (Ctrl+F5), or close and reopen the home-screen app. |

## Personal Microsoft accounts: what won't work

The app is registered **single-tenant (RBE only)**, so **personal accounts can't sign in at all**. That's deliberate, to keep
client data in RBE's tenant. If you ever changed the registration to allow personal accounts:
- "Shared with me" wouldn't work, because the classic API is deprecated and the Search API fallback is work/school only.
- Opening files someone else shared with you would rely on behaviour Microsoft doesn't support well for personal OneDrive.
- `If-Match`, lock and sharing behaviour differs on consumer OneDrive.

Don't use personal accounts for project data.

## Admin consent: summary

| Permission | Type | Admin consent in a typical tenant? |
|---|---|---|
| User.Read | Delegated | No |
| Files.ReadWrite.All | Delegated | Officially "No", but with Microsoft's default consent policy since mid-2025, **yes in practice**. An admin grants it once for the whole tenant. |
