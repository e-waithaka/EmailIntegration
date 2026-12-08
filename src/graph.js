/* OPTIONAL: Microsoft Graph helper used only for "backfill" of earlier messages in a conversation. Needs Mail.Read. */
(function (root) {
  'use strict';
  const BASE = 'https://graph.microsoft.com/v1.0';
  const state = { getToken: null, fetchImpl: null };
  const SELECT = 'id,internetMessageId,subject,from,toRecipients,ccRecipients,body,sentDateTime,receivedDateTime,isDraft,hasAttachments';
  const lc = (s) => String(s || '').trim().toLowerCase();

  function init(o) {
    state.getToken = o.getToken;
    state.fetchImpl = o.fetchImpl || (typeof fetch !== 'undefined' ? fetch.bind(root) : null);
  }

  async function req(url, prefer) {
    let refreshed = false;
    for (;;) {
      const token = await state.getToken(refreshed);
      const headers = { Authorization: 'Bearer ' + token, Accept: 'application/json' };
      if (prefer) headers.Prefer = prefer;
      const res = await state.fetchImpl(url.startsWith('http') ? url : BASE + url, { headers });
      if (res.status === 401 && !refreshed) { refreshed = true; continue; }
      if (!res.ok) {
        let m = `${res.status}`;
        try { const j = await res.json(); if (j.error && j.error.message) m = j.error.message; } catch (e) { /* ignore */ }
        const err = new Error(`Microsoft Graph: ${m}`); err.status = res.status; throw err;
      }
      return res.json();
    }
  }

  const addr = (p) => (p && p.emailAddress ? { address: p.emailAddress.address, name: p.emailAddress.name } : null);

  /** All non-draft messages in the same conversation as the given Outlook REST message id. */
  async function conversationMessages(restId, mailboxAddress, max) {
    max = max || 100;
    const head = await req(`/me/messages/${encodeURIComponent(restId)}?$select=conversationId`);
    if (!head.conversationId) return [];
    let url = `/me/messages?$filter=conversationId eq '${head.conversationId.replace(/'/g, "''")}'&$select=${SELECT}&$top=50`;
    const out = [];
    while (url && out.length < max) {
      const page = await req(url, 'outlook.body-content-type="html"');
      out.push(...(page.value || []));
      url = page['@odata.nextLink'];
    }
    const me = lc(mailboxAddress);
    return out.filter((m) => !m.isDraft && m.internetMessageId).slice(0, max).map((m) => {
      const from = addr(m.from);
      return {
        subject: m.subject, bodyHtml: m.body && m.body.content, messageId: m.internetMessageId,
        isOutgoing: !!from && lc(from.address) === me,
        date: m.sentDateTime || m.receivedDateTime,
        from, to: (m.toRecipients || []).map(addr).filter(Boolean), cc: (m.ccRecipients || []).map(addr).filter(Boolean)
      };
    }).sort((a, b) => new Date(a.date) - new Date(b.date));
  }

  const api = { init, conversationMessages };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Graph = api;
})(typeof window !== 'undefined' ? window : globalThis);
