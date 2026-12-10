/* Microsoft sign-in with MSAL.js (redirect flow - popups are unreliable on phones). */
(function (R) {
  'use strict';
  const SCOPES = ['User.Read', 'Files.ReadWrite.All'];
  let pca = null, account = null;

  R.auth = {
    SCOPES,
    configured() {
      const c = window.RBE_CONFIG;
      const guid = v => /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(v || '').trim());
      return guid(c.clientId) && (c.accountType !== 'work' || guid(c.tenantId));
    },

    // Call once on page load. Finishes a sign-in redirect if we are coming back from one.
    async init() {
      const c = window.RBE_CONFIG;
      const redirectUri = location.origin + location.pathname.replace(/index\.html$/, '');
      pca = new msal.PublicClientApplication({
        auth: {
          clientId: c.clientId.trim(),
          // personal accounts -> the "consumers" endpoint (no work/school accounts can sign in);
          // work accounts -> your own tenant only.
          authority: 'https://login.microsoftonline.com/' + (c.accountType === 'work' ? c.tenantId.trim() : 'consumers'),
          redirectUri,
          postLogoutRedirectUri: redirectUri,
          navigateToLoginRequestUrl: true
        },
        // localStorage: stay signed in when the phone closes the browser tab.
        cache: { cacheLocation: 'localStorage' }
      });
      await pca.initialize();
      const res = await pca.handleRedirectPromise();
      if (res && res.account) account = res.account;
      if (!account) {
        const all = pca.getAllAccounts();
        account = pca.getActiveAccount() || all[0] || null;
      }
      if (account) pca.setActiveAccount(account);
      return account;
    },

    account() { return account; },
    me() {
      if (!account) return null;
      return { name: account.name || account.username, email: (account.username || '').toLowerCase() };
    },

    signIn() {
      // Remember a deep link (?drive=..&item=..) in case the redirect drops it.
      sessionStorage.setItem('rbe.returnSearch', location.search);
      return pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
    },
    signOut() {
      return pca.logoutRedirect({ account });
    },

    async token() {
      if (!account) throw new Error('Not signed in');
      try {
        const r = await pca.acquireTokenSilent({ scopes: SCOPES, account });
        return r.accessToken;
      } catch (e) {
        if (e instanceof msal.InteractionRequiredAuthError) {
          // Everything is already saved on the device, so a redirect is safe.
          sessionStorage.setItem('rbe.returnSearch', location.search);
          await pca.acquireTokenRedirect({ scopes: SCOPES, account });
          return new Promise(() => { });   // page is navigating away
        }
        throw e;   // usually: offline
      }
    }
  };
})(window.RBE);
