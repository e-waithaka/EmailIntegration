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

  async function getToken(forceRefresh, res) {
    res = res || 'dv';
    const c = cache[res];
    if (!forceRefresh && c && c.expiresOn - Date.now() > 120000) return c.token;
    if (!pending[res]) pending[res] = openDialog(res).then((t) => { cache[res] = t; return t; }).finally(() => { pending[res] = null; });
    return (await pending[res]).token;
  }

  function describe() {
    const c0 = cache.dv;
    if (!c0) return 'not signed in';
    const c = c0.claims || {};
    return `signed in as ${c.upn || c.unique_name || c.email || c0.account}, token tenant ${c.tid || '?'}, audience ${c.aud || '?'}, oid ${c.oid || '?'}, idp ${c.idp || '(none)'}, name ${c.name || '?'}`;
  }

  function switchAccount() { cache.dv = null; forceSwitch = true; }

  window.Auth = { getToken, switchAccount, account: () => (cache.dv ? cache.dv.account : null), describe };
})();
