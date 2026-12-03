/* Runs inside the Office dialog. Acquires a Dataverse delegated token via MSAL and posts it to the task pane. */
Office.onReady(async function () {
  const cfg = window.CRM_CONFIG;
  const send = (o) => Office.context.ui.messageParent(JSON.stringify(o));
  try {
    const hint = new URLSearchParams(location.search).get('hint') || undefined;
    const scopes = [cfg.orgUrl.replace(/\/+$/, '') + '/user_impersonation'];
    const app = new msal.PublicClientApplication({
      auth: {
        clientId: cfg.clientId,
        authority: 'https://login.microsoftonline.com/' + cfg.tenantId,
        redirectUri: location.origin + location.pathname,
        navigateToLoginRequestUrl: false
      },
      cache: { cacheLocation: 'localStorage' }
    });
    await app.initialize();

    let result = await app.handleRedirectPromise();          // returning from the login redirect
    if (!result) {
      const account = app.getAllAccounts()[0];
      if (account) { try { result = await app.acquireTokenSilent({ scopes, account }); } catch (e) { /* fall through */ } }
      if (!result && hint) { try { result = await app.ssoSilent({ scopes, loginHint: hint }); } catch (e) { /* fall through */ } }
      if (!result) { await app.loginRedirect({ scopes, loginHint: hint, prompt: hint ? undefined : 'select_account' }); return; }
    }
    send({ ok: true, token: result.accessToken, expiresOn: result.expiresOn.getTime(), account: result.account.username });
  } catch (e) {
    send({ ok: false, error: (e && (e.errorMessage || e.message)) || String(e) });
  }
});
