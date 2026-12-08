/* Runs inside the Office dialog. Acquires a delegated token via MSAL and posts it to the task pane.
   ?res=dv    -> Dynamics 365 / Dataverse (default)
   ?res=graph -> Microsoft Graph Mail.Read (optional conversation backfill), signed in as the mailbox owner */
Office.onReady(async function () {
  const cfg = window.CRM_CONFIG;
  const send = (o) => { try { sessionStorage.removeItem('crm_res'); } catch (e) { /* ignore */ } Office.context.ui.messageParent(JSON.stringify(o)); };
  try {
    const params = new URLSearchParams(location.search);
    // The login redirect drops the query string, so remember which resource we were asked for.
    try { if (params.get('res')) sessionStorage.setItem('crm_res', params.get('res')); } catch (e) { /* ignore */ }
    let res = 'dv';
    try { res = sessionStorage.getItem('crm_res') || 'dv'; } catch (e) { /* ignore */ }
    const mailbox = params.get('hint') || undefined;

    let scopes, tenant, hint;
    if (res === 'graph') {
      scopes = ['https://graph.microsoft.com/Mail.Read'];
      tenant = cfg.graphTenantId || cfg.tenantId;
      hint = mailbox;                         // Graph reads the *mailbox*, so use the mailbox owner's identity
    } else {
      // Which account to sign in with for Dynamics:
      //   cfg.loginHint === 'mailbox' -> the Outlook mailbox address
      //   cfg.loginHint === ''        -> let the user choose (default)
      //   any other string            -> that exact account
      const mode = (cfg.loginHint === undefined ? '' : cfg.loginHint);
      hint = mode === 'mailbox' ? mailbox : (mode || undefined);
      scopes = [cfg.orgUrl.replace(/\/+$/, '') + '/user_impersonation'];
      tenant = cfg.tenantId;
    }

    const app = new msal.PublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: 'https://login.microsoftonline.com/' + tenant,
        redirectUri: location.origin + location.pathname,
        navigateToLoginRequestUrl: false
      },
      cache: { cacheLocation: 'localStorage' }
    });
    await app.initialize();

    let result = await app.handleRedirectPromise();          // returning from the login redirect
    if (!result && res === 'dv' && params.get('switch') === '1') {
      // User asked for a different account: drop cached accounts and show the picker.
      for (const a of app.getAllAccounts()) { try { await app.clearCache({ account: a }); } catch (e) { /* ignore */ } }
      await app.loginRedirect({ scopes, prompt: 'select_account' });
      return;
    }
    if (!result) {
      // Prefer a cached account that belongs to the configured hint / tenant
      const accts = app.getAllAccounts();
      const account = accts.find((a) => hint && a.username.toLowerCase() === hint.toLowerCase())
        || (res === 'dv' ? accts.find((a) => !hint && /^[0-9a-f-]{36}$/i.test(cfg.tenantId) && a.tenantId === cfg.tenantId) : undefined);
      if (account) { try { result = await app.acquireTokenSilent({ scopes, account }); } catch (e) { /* fall through */ } }
      if (!result && hint) { try { result = await app.ssoSilent({ scopes, loginHint: hint }); } catch (e) { /* fall through */ } }
      if (!result) { await app.loginRedirect({ scopes, loginHint: hint, prompt: hint ? undefined : 'select_account' }); return; }
    }
    send({ ok: true, token: result.accessToken, expiresOn: result.expiresOn.getTime(), account: result.account.username });
  } catch (e) {
    send({ ok: false, error: (e && (e.errorMessage || e.message)) || String(e) });
  }
});
