/* =====================================================================
 *  RBE SITE LOOP CHECK TRACKER  -  CONFIG
 *  ---------------------------------------------------------------------
 *  This is the ONLY file you need to edit after you register the app in
 *  Microsoft Entra ID (Azure AD). Edit it on GitHub, commit, wait ~1 min
 *  for GitHub Pages to rebuild, done. Your colleague never edits anything.
 * ===================================================================== */
window.RBE_CONFIG = {

  // 1) "Application (client) ID" from the app registration's Overview page.
  clientId: "PASTE-APPLICATION-CLIENT-ID-HERE",

  // 2) "Directory (tenant) ID" from the same Overview page.
  //    Keeping your tenant ID here means only RBE work accounts (and guests
  //    you have invited into the RBE tenant) can sign in.
  tenantId: "PASTE-DIRECTORY-TENANT-ID-HERE",

  // 3) OPTIONAL extra lock: RBE's SharePoint host names. File downloads are then
  //    allowed ONLY from these hosts (otherwise any *.sharepoint.com host).
  //    Find them in the address bar when you open OneDrive/SharePoint in a browser,
  //    e.g. ["rbe-my.sharepoint.com", "rbe.sharepoint.com"]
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
