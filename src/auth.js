/* Task-pane side of auth: opens the Office dialog that runs MSAL and returns an access token. */
(function () {
  'use strict';
  let cached = null;      // { token, expiresOn, account }
  let pending = null;
  let forceSwitch = false;   // next dialog ignores cached accounts and shows the account picker

  // Decode (not verify) the access token payload so we can show which identity/tenant was used.
  function decodeClaims(t) {
    try {
      const b = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      return JSON.parse(decodeURIComponent(escape(atob(b))));
    } catch (e) { return {}; }
  }

  function dialogUrl() {
    const u = new URL('auth-dialog.html', window.location.href);
    try { u.searchParams.set('hint', Office.context.mailbox.userProfile.emailAddress); } catch (e) { /* ignore */ }
    if (forceSwitch) { u.searchParams.set('switch', '1'); forceSwitch = false; }
    return u.href;
  }

  function openDialog() {
    return new Promise((resolve, reject) => {
      Office.context.ui.displayDialogAsync(dialogUrl(), { height: 60, width: 30, displayInIframe: false }, (r) => {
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

  async function getToken(forceRefresh) {
    if (!forceRefresh && cached && cached.expiresOn - Date.now() > 120000) return cached.token;
    if (!pending) pending = openDialog().then((t) => { cached = t; return t; }).finally(() => { pending = null; });
    return (await pending).token;
  }

  function describe() {
    if (!cached) return 'not signed in';
    const c = cached.claims || {};
    return `signed in as ${c.upn || c.unique_name || c.email || cached.account}, token tenant ${c.tid || '?'}, audience ${c.aud || '?'}, oid ${c.oid || '?'}, idp ${c.idp || '(none)'}, name ${c.name || '?'}`;
  }

  function switchAccount() { cached = null; forceSwitch = true; }

  window.Auth = { getToken, switchAccount, account: () => (cached ? cached.account : null), describe };
})();