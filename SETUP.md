# RBE Site Loop Check: setup guide (personal Microsoft / Outlook accounts)

Follow the parts in order. Allow about 40 minutes. The only file you ever edit is `js/config.js`.

## How the pieces fit together

| Piece | What it does |
|---|---|
| **GitHub Pages** | Hosts the app (just code, no data). |
| **Azure** (your account) | Holds the *app registration*: the "key" that lets the app ask Microsoft for permission. No paid Azure service is used, and nothing is stored in Azure. |
| **Microsoft Graph API** | The doorway the app uses to read and save the Excel file. |
| **Your Outlook account's OneDrive** | Where the project Excel file is stored (every Outlook account comes with free OneDrive storage). You share the file with your coworker's Outlook account. |

**What you need**
- Your Outlook (personal Microsoft) account, the same one you use for Azure.
- Your coworker's Outlook (personal Microsoft) account email.
- A GitHub account (free).

---

## Part A: Get the files ready

1. Download `rbe-loopcheck.zip` from the chat and unzip it. You get a folder called `rbe-loopcheck`.
2. Inside are `index.html`, `manifest.webmanifest`, `sw.js`, `README.md`, `SETUP.md`, `SECURITY.md` and the folders `css`, `js`, `vendor` and `icons`.
   Don't rename or move anything.

## Part B: Put the app on GitHub Pages

1. Go to <https://github.com> and sign in.
2. Top right, click **+** › **New repository**.
3. **Repository name:** `rbe-loopcheck`
4. Choose **Public**. GitHub Pages is free only for public repositories. That's safe: the code has no passwords or keys, and no project data ever goes into GitHub.
5. Leave all the "Add …" boxes unticked. Click **Create repository**.
6. Click the link **"uploading an existing file"**.
7. Open the unzipped `rbe-loopcheck` folder, select **everything inside it** (Ctrl+A / Cmd+A), and drag it into the browser window. Use Chrome or Edge so the folders upload too.
8. Wait until every file is listed (you should see e.g. `js/config.js`, `vendor/msal-browser.min.js`). Click **Commit changes**.
9. Click **Settings** (top menu) › **Pages** (left menu).
10. Under **Source**, choose **Deploy from a branch**. Under **Branch**, choose **main** and **/ (root)**, then click **Save**.
11. Wait 1–2 minutes and refresh. At the top it says **"Your site is live at https://YOURNAME.github.io/rbe-loopcheck/"**.
12. Make sure **Enforce HTTPS** is ticked on the same page.
13. **Copy the site address exactly, including the final `/`.** This is your **APP URL**. Paste it into a notepad.
14. Turn on two-factor authentication for your GitHub account (your picture › **Settings** › **Password and authentication**). Anyone who can change this repository can change the app.
15. Open the APP URL. You should see **"Almost there"**. That's correct for now.

## Part C: Register the app in Azure

1. Go to <https://portal.azure.com> and sign in with **your Outlook account**, the one that has your Azure.
2. In the search box at the top, type **App registrations** and open it.
3. Click **+ New registration**.
4. **Name:** `RBE Site Loop Check`
5. **Supported account types:** choose **"Personal Microsoft accounts only"**.
   - Choose this now. It's hard to change later.
6. **Redirect URI:** in the first drop-down choose **Single-page application (SPA)**. In the box, paste your **APP URL**, e.g. `https://YOURNAME.github.io/rbe-loopcheck/`, with the `/` at the end.
7. Click **Register**.
8. You're on the app's **Overview** page. Copy the **Application (client) ID** into your notepad.
   You don't need the tenant ID for personal accounts.
9. Left menu **API permissions**:
   1. `Microsoft Graph › User.Read` is already there. Leave it.
   2. Click **+ Add a permission** › **Microsoft Graph** › **Delegated permissions**.
   3. Type `Files` in the search box. Open **Files** and tick **Files.ReadWrite.All**.
   4. Click **Add permissions**.
   5. You **don't** need "Grant admin consent" for personal accounts. You and your coworker each click **Accept** once, the first time you sign in.
10. Left menu **Authentication**: check that your APP URL is listed under **Single-page application**. Leave **Access tokens** and **ID tokens** (implicit grant) **unticked**.

## Part D: Connect the app to your registration (config.js)

1. On GitHub, open your `rbe-loopcheck` repository › `js` folder › `config.js`.
2. Click the **pencil icon** (Edit this file).
3. Replace `PASTE-APPLICATION-CLIENT-ID-HERE` with your **Application (client) ID**. Keep the quotes.
4. Check that `accountType` says `"personal"`. Leave `tenantId: ""` and `sharePointHosts: []` as they are.
   It should look like this:
   ```js
   clientId: "1b2c3d4e-....-....-....-............",
   accountType: "personal",
   tenantId: "",
   sharePointHosts: [],
   ```
5. Click **Commit changes…** › **Commit changes**.
6. Wait 1–2 minutes, open your APP URL, and press **Ctrl+F5** (Mac: **Cmd+Shift+R**).
   You should now see **"Sign in with Microsoft"**.

## Part E: First sign-in and create a project (your laptop)

1. Open the APP URL and click **Sign in with Microsoft**. Sign in with **your Outlook account**.
2. Microsoft asks **"Let this app access your info?"** and lists your profile, your files and "maintain access". Click **Accept**.
   It may say the publisher is **unverified**. That's normal for an app you registered yourself.
3. Click **＋ New project from an IO list** and choose the IO list `.xlsx`.
4. Check the mapping:
   - The **yellow row** is the header row. Tap a different **row number** on the left if it's wrong.
   - Each field button shows its column, e.g. *Tag (A)*. To change one, tap the field button, then tap a cell in the correct column.
   - Check the counts below the grid: AI / DI / AO / DO, spares left out, and any **skipped** rows.
5. Fill in the project name, client, site, job no. and tolerance (default ±1 % of range). Click **Create project**.
6. The file is created in **your OneDrive › RBE Loop Checks › "<name> - Loop Check.xlsx"**.

## Part F: Give your coworker access

1. Go to the **Project** tab › **Share with tester**. Type **your coworker's Outlook email** and click **Share** › **OK**.
   He gets an email from OneDrive and **edit access to that one file only**. Nothing else in your OneDrive is shared.
2. Under **App link to this project**, click **Copy** and text or email the link to him.
3. On his phone, he opens the link, taps **Sign in with Microsoft**, signs in with **his Outlook account** (the same email you shared with), and taps **Accept**.
   The project opens.
4. Both of you, add the app to your home screen (optional, recommended):
   - **iPhone (Safari):** Share button › **Add to Home Screen**
   - **Android (Chrome):** ⋮ › **Add to Home screen** / **Install app**
5. From then on, the project is under **Recent on this device** on the app's Projects page.

## Part G: Plan the days

1. **Plan** tab › **＋ Add test day**. Set the date and a label, tick who's on site, and click **Save**.
2. On the day card, click **Add loops to this day**. Filter the list (e.g. pick a panel and tap **AI**), tap **All shown**, then pick the day in **Set test day…**.
   **Assign to…** assigns a person the same way.
3. On site, **👤 Mine** shows the loops assigned to you and **Today** shows today's.

## Part H: On site

1. Open a loop. Tap **🔧 I'm testing this now**. Entering the first reading does this automatically, so your coworker sees the loop is taken.
2. **AI/AO:** type the 4 / 12 / 20 mA readings. **Enter** jumps to the next box. Green ✓ means inside the band and red ✗ means outside. Then set Wire break.
   **DI/DO:** tap Pass/Fail for the OFF and ON states. Then tap **Next loop ▶**.
3. Watch the pill in the top right:
   - **Synced ✓**: the reading is in the Excel file.
   - **Not synced (n)**: uploading. This normally takes a couple of seconds.
   - **Offline · not synced (n)**: no signal. Keep working. Readings are kept on the phone and upload by themselves when signal returns.
4. **Keep the Excel file closed while testing** (see "Things that work differently" below).

## Part I: After testing

- **Project › Loop Check document (.docx)** downloads the filled-in Loop Verification Test.
- Open the Excel file in OneDrive whenever you're not testing. Don't change the header row of the **Loops** sheet.

## Updating the app later

Change or upload files in the GitHub repository and commit. Phones get the new version the next time they open the app online.

---

## Things that work differently with personal accounts

| Item | What to expect |
|---|---|
| **"Shared with me" list** | Probably empty. Microsoft is retiring that API, and its replacement (Microsoft Search) is for work accounts only. **Use the app link** (Project › Copy) or paste the OneDrive share link into **Open from a link**. Both always work. |
| **Excel open on a computer** | Personal OneDrive often doesn't "lock" a file that's open in desktop Excel. The app's saves and Excel's saves could then overwrite each other. The app re-uploads any reading it still holds, but **keep the file closed while testing**. |
| **Admin consent / "only these two people"** | Personal accounts have no administrator. Anyone with a Microsoft account could open the app page and sign in, but they'd only see **their own** OneDrive. Nobody can see your project file unless you share it with them. |
| **Account security** | Each Outlook account is the only lock on the data. **Both of you, turn on two-step verification:** go to <https://account.microsoft.com/security> › Advanced security options › **Two-step verification › Turn on**. |
| **Client data** | The data sits in your personal OneDrive. Check this is acceptable under your client or employer agreements. |

## Troubleshooting

| You see | Fix |
|---|---|
| `AADSTS50011` redirect URI mismatch | The address in the browser must exactly match the SPA redirect URI (Part C step 6): `https`, same spelling, final `/`. |
| `AADSTS50020` or "account doesn't exist" / "can't sign in with a work account" | Only personal Microsoft accounts can sign in. Use the Outlook account. |
| "unauthorized_client" or a similar sign-in error | In Azure › the app › **Authentication**, check that the supported account types say **Personal Microsoft accounts**, and that `accountType` is `"personal"` in `config.js`. |
| Coworker gets "You do not have access to this file" | He signed in with a different Microsoft account from the one you shared with. Share again to the exact email he signs in with. |
| "Not synced (n)" won't clear | Tap the pill to sync now. Read any red banner. Changes are never deleted. |
| Blank page after an update | Hard refresh (Ctrl+F5), or close and reopen the home-screen app. |
