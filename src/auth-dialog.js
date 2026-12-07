/* Runs inside the Office dialog. Acquires a Dataverse delegated token via MSAL and posts it to the task pane. */
Office.onReady(async function () {
  const cfg = window.CRM_CONFIG;
  const send = (o) => Office.context.ui.messageParent(JSON.stringify(o));
  try {
    // Which account to sign in with:
    //   cfg.loginHint === 'mailbox' -> the Outlook mailbox address (works when mailbox account == CRM account)
    //   cfg.loginHint === ''        -> let the user choose (default; best when the CRM account differs from the mailbox)
    //   any other string            -> that exact account (e.g. 'you@villagereach.org')
    const mailbox = new URLSearchParams(location.search).get('hint') || undefined;
    const mode = (cfg.loginHint === undefined ? '' : cfg.loginHint);
    const hint = mode === 'mailbox' ? mailbox : (mode || undefined);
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
    if (!result && new URLSearchParams(location.search).get('switch') === '1') {
      // User asked for a different account: drop cached accounts and show the picker.
      for (const a of app.getAllAccounts()) { try { await app.clearCache({ account: a }); } catch (e) { /* ignore */ } }
      await app.loginRedirect({ scopes, prompt: 'select_account' });
      return;
    }
    if (!result) {
      // Prefer a cached account that belongs to the configured tenant / hint
      const accts = app.getAllAccounts();
      const account = accts.find((a) => hint && a.username.toLowerCase() === hint.toLowerCase())
        || accts.find((a) => !hint && /^[0-9a-f-]{36}$/i.test(cfg.tenantId) && a.tenantId === cfg.tenantId);
      if (account) { try { result = await app.acquireTokenSilent({ scopes, account }); } catch (e) { /* fall through */ } }
      if (!result && hint) { try { result = await app.ssoSilent({ scopes, loginHint: hint }); } catch (e) { /* fall through */ } }
      if (!result) { await app.loginRedirect({ scopes, loginHint: hint, prompt: 'select_account' }); return; }
    }
    send({ ok: true, token: result.accessToken, expiresOn: result.expiresOn.getTime(), account: result.account.username });
  } catch (e) {
    send({ ok: false, error: (e && (e.errorMessage || e.message)) || String(e) });
  }
});