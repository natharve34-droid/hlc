/* =====================================================================
 *  RBE SITE LOOP CHECK TRACKER  -  CONFIG
 *  ---------------------------------------------------------------------
 *  This is the ONLY file you need to edit after you register the app in
 *  Microsoft Entra ID (Azure AD). Edit it on GitHub, commit, wait ~1 min
 *  for GitHub Pages to rebuild, done. Your colleague never edits anything.
 * ===================================================================== */
window.RBE_CONFIG = {

  // 1) "Application (client) ID" from the app registration's Overview page.
  clientId: "cb7cdb35-d0cb-4ac7-a8ea-ed7961ee5b9e",

  // 2) Which Microsoft accounts sign in:
  //    "personal" = personal Microsoft accounts (outlook.com, hotmail.com, live.com,
  //                 or any email you made into a Microsoft account) - this setup.
  //    "work"     = an organisation's Microsoft 365 work accounts (then also fill tenantId).
  accountType: "personal",

  // 3) Only for accountType "work": the "Directory (tenant) ID". Leave as is for personal.
  tenantId: "",

  // 4) OPTIONAL (work accounts only): lock file downloads to your SharePoint host names,
  //    e.g. ["rbe-my.sharepoint.com", "rbe.sharepoint.com"]. Leave [] for personal accounts.
  sharePointHosts: [],

  // ---- You normally don't need to change anything below this line ----

  // OneDrive folder (in YOUR OneDrive) where new projects are created.
  projectFolder: "RBE Loop Checks",

  // New project files are named "<project name> - Loop Check.xlsx".
  // The "Shared with me" search looks for this suffix, so keep it.
  fileSuffix: " - Loop Check.xlsx",

  // Default acceptance tolerance for analog bands, in % of range.
  defaultTolerancePct: 1,

  // How often (seconds) to check the file for other people's changes while
  // the app is on screen.
  pollSeconds: 9,

  // Wait this long (ms) after the last keystroke before uploading.
  saveDebounceMs: 1500,

  // While the file is locked (open in desktop Excel), retry every N seconds.
  lockedRetrySeconds: 20,

  // An "In progress by <name>" claim is ignored after this many minutes.
  claimMinutes: 30
};
