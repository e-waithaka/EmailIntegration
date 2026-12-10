/* Task-pane side of auth: opens the Office dialog that runs MSAL and returns an access token.
   Two resources: 'dv' (Dynamics, always) and 'graph' (Microsoft Graph Mail.Read, only for optional backfill). */
(function () {
  'use strict';
  const cache = { dv: null, graph: null };   // { token, expiresOn, account, claims }
  const pending = {};
  let forceSwitch = false;                   // next Dynamics dialog ignores cached accounts and shows the account picker

  // Decode (not verify) the access token payload so we can show which identity/tenant was used.
  function decodeClaims(t) {
    try {
      const b = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      return JSON.parse(decodeURIComponent(escape(atob(b))));
    } catch (e) { return {}; }
  }

  function dialogUrl(res) {
    const u = new URL('auth-dialog.html', window.location.href);
    u.searchParams.set('res', res);
    try { u.searchParams.set('hint', Office.context.mailbox.userProfile.emailAddress); } catch (e) { /* ignore */ }
    if (res === 'dv' && forceSwitch) { u.searchParams.set('switch', '1'); forceSwitch = false; }
    return u.href;
  }

  function openDialog(res) {
    return new Promise((resolve, reject) => {
      Office.context.ui.displayDialogAsync(dialogUrl(res), { height: 60, width: 30, displayInIframe: false }, (r) => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) {
          return reject(new Error('Could not open sign-in window: ' + r.error.message));
        }
        const dlg = r.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
          dlg.close();
          let m;
          try { m = JSON.parse(arg.message); } catch (e) { return reject(new Error('Bad sign-in response')); }
          if (!m.ok) return reject(new Error(m.error || 'Sign-in failed'));
          resolve({ token: m.token, expiresOn: m.expiresOn, account: m.account, claims: decodeClaims(m.token) });
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, (e) => {
          // 12006 = user closed the dialog
          reject(new Error(e.error === 12006 ? 'Sign-in was cancelled.' : 'Sign-in window error ' + e.error));
        });
      });
    });
  }

  // ---- Nested App Auth (single sign-on through Outlook itself; no dialog, no extra sign-in) ----------
  // Needs: Outlook with NestedAppAuth 1.1, and the SPA redirect URI  brk-multihub://<your-pages-host>  on the app
  // registration. When anything is missing we silently fall back to the dialog below.
  const NAA_FAIL = 'crm_naa_failed';
  let naaApp = null;
  let preferDialog = false;
  let via = '';
  const naaBlocked = () => { try { return Date.now() - Number(localStorage.getItem(NAA_FAIL) || 0) < 864e5; } catch (e) { return false; } };
  const naaMark = () => { try { localStorage.setItem(NAA_FAIL, String(Date.now())); } catch (e) { /* ignore */ } };

  const prefDialog = () => { try { return localStorage.getItem('crm_prefer_dialog') === '1'; } catch (e) { return false; } };

  async function naaToken(interactive) {
    const cfg = window.CRM_CONFIG;
    if (cfg.nestedAppAuth === false || preferDialog || prefDialog() || naaBlocked()) return null;
    if (!window.msal || !window.msal.createNestablePublicClientApplication) return null;
    try { if (!Office.context.requirements.isSetSupported('NestedAppAuth', '1.1')) return null; } catch (e) { return null; }
    try {
      if (!naaApp) naaApp = await window.msal.createNestablePublicClientApplication({ auth: { clientId: cfg.clientId, authority: 'https://login.microsoftonline.com/' + cfg.tenantId } });
      const req = { scopes: [cfg.orgUrl.replace(/\/+$/, '') + '/user_impersonation'] };
      let r;
      try { r = await naaApp.acquireTokenSilent(req); }
      catch (e) { if (!interactive) throw e; r = await naaApp.acquireTokenPopup(req); }
      return { token: r.accessToken, expiresOn: r.expiresOn.getTime(), account: r.account.username, claims: decodeClaims(r.accessToken) };
    } catch (e) {
      if (interactive) naaMark();            // a real failure while the user was present: don't keep retrying for a day
      return null;
    }
  }

  async function getToken(forceRefresh, res, opts) {
    res = res || 'dv';
    opts = opts || {};
    const c = cache[res];
    if (!forceRefresh && c && c.expiresOn - Date.now() > 120000) return c.token;
    if (!pending[res]) {
      pending[res] = (async () => {
        if (res === 'dv') {
          const n = await naaToken(opts.interactive !== false);
          if (n) { via = 'Outlook single sign-on'; cache.dv = n; return n; }
        }
        if (opts.silentOnly) throw new Error('INTERACTIVE_REQUIRED');
        via = 'sign-in window';
        const t = await openDialog(res);
        cache[res] = t; return t;
      })().finally(() => { pending[res] = null; });
    }
    return (await pending[res]).token;
  }

  function describe() {
    const c0 = cache.dv;
    if (!c0) return 'not signed in';
    const c = c0.claims || {};
    return `via ${via || '?'}; signed in as ${c.upn || c.unique_name || c.email || c0.account}, token tenant ${c.tid || '?'}, audience ${c.aud || '?'}, oid ${c.oid || '?'}, idp ${c.idp || '(none)'}, name ${c.name || '?'}`;
  }

  function switchAccount() { cache.dv = null; forceSwitch = true; preferDialog = true; try { localStorage.setItem('crm_prefer_dialog', '1'); } catch (e) { /* ignore */ } }

  window.Auth = { getToken, switchAccount, account: () => (cache.dv ? cache.dv.account : null), describe };
})();
