/* Pure helpers to work out which e-mails belong to the same thread, from RFC 5322 headers. */
(function (root) {
  'use strict';
  const unfold = (raw) => String(raw || '').replace(/\r?\n[ \t]+/g, ' ');
  function header(raw, name) {
    const m = unfold(raw).match(new RegExp('^' + name + ':[ \\t]*(.*)$', 'im'));
    return m ? m[1].trim() : '';
  }
  const ids = (s) => String(s || '').match(/<[^<>\s]+>/g) || [];
  const uniq = (a) => [...new Set(a)];
  // Outlook may hand us an ID with or without <angle brackets>; headers always have them. Compare in one form.
  const bracket = (x) => { const b = String(x || '').trim().replace(/^<+/, '').replace(/>+$/, ''); return b ? '<' + b + '>' : ''; };

  /** raw: all internet headers as one string. ownId: this message's Message-ID (optional; read from headers if omitted). */
  function info(raw, ownId) {
    const own = bracket(ownId) || ids(header(raw, 'Message-ID'))[0] || '';
    const chain = uniq([...ids(header(raw, 'References')), ...ids(header(raw, 'In-Reply-To'))]).filter((x) => x !== own);
    return { own, chain, root: chain[0] || own };
  }

  /** IDs to look up in CRM: this message, the thread root and the most recent ancestors (capped). */
  function queryIds(t, max) {
    max = max || 25;
    const c = t.chain;
    const picked = c.length + 1 <= max ? c : [c[0], ...c.slice(-(max - 2))];
    return uniq([t.own, ...picked].filter(Boolean));
  }

  const api = { header, ids, bracket, info, queryIds };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Thread = api;
})(typeof window !== 'undefined' ? window : globalThis);
