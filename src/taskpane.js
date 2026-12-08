/* Task pane controller. Read-mode Outlook item -> Dataverse. */
(function () {
  'use strict';
  const cfg = window.CRM_CONFIG;
  const $ = (id) => document.getElementById(id);
  const S = {
    item: null, matches: {}, people: [], regarding: null,
    tracked: null,      // CRM row for THIS message, if tracked
    following: null,    // CRM row (this or an ancestor message) carrying the "follow" marker
    thread: null, rows: [], bodyHtml: '', bodyText: '', busy: false
  };

  // ---- helpers -----------------------------------------------------------------------------
  function el(tag, attrs, ...kids) {
    const n = document.createElement(tag);
    Object.entries(attrs || {}).forEach(([k, v]) => {
      if (k === 'class') n.className = v; else if (k.startsWith('on')) n.addEventListener(k.slice(2), v); else n.setAttribute(k, v);
    });
    kids.flat().forEach((c) => n.append(c && c.nodeType ? c : document.createTextNode(c == null ? '' : c)));
    return n;
  }
  function toast(msg, kind, link) {
    const t = $('toast');
    t.className = kind || '';
    t.replaceChildren(msg, ...(link ? [' ', el('a', { href: '#', onclick: (e) => { e.preventDefault(); openUrl(link); } }, 'Open in CRM')] : []));
    t.hidden = false;
    if (kind === 'ok') setTimeout(() => { t.hidden = true; }, 10000);
  }
  function openUrl(url) {
    try { if (Office.context.ui.openBrowserWindow) return Office.context.ui.openBrowserWindow(url); } catch (e) { /* fall through */ }
    window.open(url, '_blank', 'noopener');
  }
  async function guarded(btn, fn) {
    if (S.busy) return;
    S.busy = true; btn.disabled = true;
    try { await fn(); } catch (e) { toast((e && e.message) || String(e), 'err'); console.error(e); }
    finally { S.busy = false; btn.disabled = false; syncButtons(); }
  }
  // Buttons whose state derives from data, not from "is something running"
  function syncButtons() {
    if (!S.item) return;
    $('btnTrack').disabled = !!S.tracked;
    $('btnFollow').disabled = !!S.following;
    $('btnUnfollow').hidden = !S.following;
    $('btnCase').disabled = !pickCustomer();
  }
  const getAsync = (fn) => new Promise((res, rej) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error.message)))));
  const norm = (p) => ({ address: p.emailAddress, name: p.displayName });
  const mailbox = () => (Office.context.mailbox.userProfile.emailAddress || '').toLowerCase();

  // ---- load current item -------------------------------------------------------------------
  async function loadItem() {
    const item = Office.context.mailbox.item;
    S.item = item; S.matches = {}; S.regarding = null; S.tracked = null; S.following = null; S.thread = null; S.rows = [];
    $('toast').hidden = true;
    if (!item) { $('app').hidden = true; return; }
    $('app').hidden = false;

    const from = item.from ? norm(item.from) : null;
    const to = (item.to || []).map(norm);
    const cc = (item.cc || []).map(norm);
    const me = mailbox();
    S.from = from; S.to = to; S.cc = cc;
    S.isOutgoing = !!from && from.address.toLowerCase() === me;
    // People list shows everyone except the signed-in user
    const seen = new Set();
    S.people = [from, ...to, ...cc].filter(Boolean).filter((p) => {
      const k = p.address.toLowerCase();
      if (k === me || seen.has(k)) return false;
      seen.add(k); return true;
    });

    $('taskSubject').value = 'Follow up: ' + (item.subject || '');
    const d = new Date(); d.setDate(d.getDate() + (cfg.defaultTaskDays || 3));
    $('taskDue').value = d.toISOString().slice(0, 10);
    const atts = (item.attachments || []).filter((a) => a.attachmentType === 'file' && !a.isInline);
    $('attCount').textContent = atts.length; $('chkAtt').disabled = !atts.length; $('chkAtt').checked = false;

    const [html, text] = await Promise.all([
      getAsync((cb) => item.body.getAsync(Office.CoercionType.Html, cb)),
      getAsync((cb) => item.body.getAsync(Office.CoercionType.Text, cb))
    ]);
    S.bodyHtml = html; S.bodyText = text;

    // Thread identity from the message headers (Message-ID / In-Reply-To / References)
    let rawHeaders = '';
    try { rawHeaders = await getAsync((cb) => item.getAllInternetHeadersAsync(cb)); } catch (e) { /* older client: no thread detection */ }
    S.thread = Thread.info(rawHeaders, item.internetMessageId || '');

    try {
      S.matches = await Dv.findParticipants(S.people.map((p) => p.address).concat(from ? [from.address] : []).concat(me ? [me] : []));
      const ids = Thread.queryIds(S.thread, 25).map(Dv.msgId);
      S.rows = await Dv.findTrackedByMessageIds(ids);
      const own = Dv.msgId(S.thread.own);
      S.tracked = S.rows.find((r) => r.messageId === own) || null;
      S.following = S.rows.find((r) => r.followed) || null;
    } catch (e) { toast('CRM lookup failed: ' + e.message, 'err'); }

    // Default "regarding": the followed thread's record, else first matched contact, else account
    const fr = S.following && S.following.regarding;
    if (fr) S.regarding = { type: fr.type, id: fr.id, name: fr.name };
    else {
      const order = ['contact', 'account'];
      const first = S.people.map((p) => S.matches[p.address.toLowerCase()]).filter((m) => m && order.includes(m.type))
        .sort((a, b) => order.indexOf(a.type) - order.indexOf(b.type))[0];
      if (first) S.regarding = { type: first.type, id: first.id, name: first.name };
    }
    render();

    // Conversation is followed and this message isn't tracked yet: track it automatically.
    if (S.following && !S.tracked && cfg.autoTrackFollowed !== false) {
      try {
        const id = await trackCurrent({ follow: true, attachments: false });
        render();
        toast('You are following this conversation, so this message was tracked automatically.', 'ok', Dv.recordUrl('email', id));
      } catch (e) { toast('Auto-track failed: ' + e.message, 'err'); }
    }
  }

  // ---- render ------------------------------------------------------------------------------
  function render() {
    const ul = $('people'); ul.replaceChildren();
    S.people.forEach((p) => {
      const m = S.matches[p.address.toLowerCase()];
      const li = el('li', {},
        el('div', { class: 'n' },
          el('b', {}, (m ? m.name : p.name || p.address), m ? el('span', { class: 'tag' }, Dv.ENT[m.type].label) : ''),
          el('span', { class: 'muted' }, m && m.extra ? `${m.extra} · ${p.address}` : p.address)));
      if (m) li.append(el('button', { class: 'mini', onclick: () => openUrl(Dv.recordUrl(m.type, m.id)) }, 'Open'));
      else li.append(el('button', { class: 'mini', onclick: (e) => guarded(e.target, () => addPerson(p)) }, '+ Contact'));
      ul.append(li);
    });
    if (!S.people.length) ul.append(el('li', {}, el('span', { class: 'muted' }, 'No other participants.')));

    const tb = $('trackedBanner');
    const openLink = S.tracked ? el('a', { href: '#', onclick: (e) => { e.preventDefault(); openUrl(Dv.recordUrl('email', S.tracked.id)); } }, 'Open') : '';
    if (S.tracked && S.following) { tb.hidden = false; tb.replaceChildren('✓ Tracked · following this conversation. ', openLink); }
    else if (S.tracked) { tb.hidden = false; tb.replaceChildren('✓ Already tracked in CRM. ', openLink); }
    else if (S.following) { tb.hidden = false; tb.replaceChildren('Following this conversation. This message is not tracked yet.'); }
    else tb.hidden = true;
    $('followHint').textContent = cfg.enableBackfill
      ? 'Tracks this email, earlier messages in the thread, and every later message you open.'
      : 'Tracks this email and every later message in the thread you open. Earlier messages are not included.';

    const rs = $('regardingSel'); rs.replaceChildren();
    if (S.regarding) rs.append(el('span', { class: 'chip' }, `${Dv.ENT[S.regarding.type].label}: ${S.regarding.name}`,
      el('button', { 'aria-label': 'Clear regarding', onclick: () => { S.regarding = null; render(); } }, '×')));
    else rs.append(el('span', { class: 'muted' }, 'None (tracked without a regarding record)'));

    const cust = pickCustomer();
    $('caseHint').textContent = cust ? `Customer: ${cust.name} (${Dv.ENT[cust.type].label})` : 'Select a Contact or Account as "Regarding" (or match a sender) first.';
    syncButtons();
  }

  function pickCustomer() {
    if (S.regarding && ['contact', 'account'].includes(S.regarding.type)) return S.regarding;
    const m = S.people.map((p) => S.matches[p.address.toLowerCase()]).find((x) => x && ['contact', 'account'].includes(x.type));
    return m ? { type: m.type, id: m.id, name: m.name } : null;
  }

  // ---- actions -----------------------------------------------------------------------------
  async function addPerson(p) {
    const id = await Dv.createContact(p.name, p.address);
    S.matches[p.address.toLowerCase()] = { type: 'contact', id, name: p.name || p.address, extra: '' };
    if (!S.regarding) S.regarding = { type: 'contact', id, name: p.name || p.address };
    render();
    toast('Contact created.', 'ok', Dv.recordUrl('contact', id));
  }

  async function doSearch() {
    const type = $('searchType').value; const text = $('searchText').value;
    const res = await Dv.searchRecords(type, text);
    const ul = $('searchResults'); ul.replaceChildren();
    if (!res.length) ul.append(el('li', {}, el('span', { class: 'muted' }, 'No matches.')));
    res.forEach((r) => ul.append(el('li', {}, el('span', { class: 'n' }, el('b', {}, r.name)),
      el('button', { class: 'mini', onclick: () => { S.regarding = r; ul.replaceChildren(); render(); } }, 'Select'))));
  }

  /** Create the Email activity for the open message. opts: { follow, attachments } */
  async function trackCurrent(opts) {
    const item = S.item;
    const msg = {
      subject: item.subject, bodyHtml: S.bodyHtml, isOutgoing: S.isOutgoing,
      messageId: item.internetMessageId, date: item.dateTimeCreated || new Date(),
      from: S.from, to: S.to, cc: S.cc
    };
    const id = await Dv.trackEmail(msg, S.matches, S.regarding, { follow: !!opts.follow });
    S.tracked = { id, messageId: Dv.msgId(item.internetMessageId), followed: !!opts.follow, regarding: S.regarding };
    if (opts.follow) S.following = S.tracked;
    if (opts.attachments) S.lastAttachmentNote = await uploadAttachments(id);
    return id;
  }

  async function uploadAttachments(id) {
    const item = S.item;
    const atts = (item.attachments || []).filter((a) => a.attachmentType === 'file' && !a.isInline);
    let ok = 0; const skipped = [];
    for (const a of atts) {
      if (a.size > cfg.maxAttachmentBytes) { skipped.push(a.name); continue; }
      try {
        const c = await getAsync((cb) => item.getAttachmentContentAsync(a.id, cb));
        if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) { skipped.push(a.name); continue; }
        await Dv.addAttachment(id, { name: a.name, mimeType: a.contentType, base64: c.content }); ok++;
      } catch (e) { skipped.push(a.name); }
    }
    return ` ${ok} attachment(s) added.` + (skipped.length ? ` Skipped: ${skipped.join(', ')}.` : '');
  }

  async function doTrack() {
    S.lastAttachmentNote = '';
    const id = await trackCurrent({ follow: false, attachments: $('chkAtt').checked });
    render();
    toast('Email tracked.' + (S.lastAttachmentNote || ''), 'ok', Dv.recordUrl('email', id));
  }

  async function doFollow() {
    S.lastAttachmentNote = '';
    let id;
    if (S.tracked) {
      await Dv.setFollow(S.tracked.id, true);
      S.tracked.followed = true; S.following = S.tracked; id = S.tracked.id;
    } else {
      id = await trackCurrent({ follow: true, attachments: $('chkAtt').checked });
    }
    let note = ' Later messages in this thread will be tracked when you open them.';
    if (cfg.enableBackfill) {
      try { note = ' ' + (await backfill()) + note; }
      catch (e) { note = ` Earlier messages could not be added (${e.message}).` + note; }
    }
    render();
    toast('Following this conversation.' + (S.lastAttachmentNote || '') + note, 'ok', Dv.recordUrl('email', id));
  }

  /** Track earlier messages of this conversation via Microsoft Graph (optional; needs Mail.Read). */
  async function backfill() {
    const item = S.item;
    const restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
    const msgs = await Graph.conversationMessages(restId, mailbox(), cfg.maxBackfill || 100);
    const own = Dv.msgId(item.internetMessageId);
    const todo = msgs.filter((m) => Dv.msgId(m.messageId) !== own);
    if (!todo.length) return 'No earlier messages found.';
    const existing = new Set((await Dv.findTrackedByMessageIds(todo.map((m) => m.messageId))).map((r) => r.messageId));
    const fresh = todo.filter((m) => !existing.has(Dv.msgId(m.messageId)));
    if (!fresh.length) return 'Earlier messages were already tracked.';
    const addrs = fresh.flatMap((m) => [m.from, ...m.to, ...m.cc]).filter(Boolean).map((p) => p.address);
    const matches = Object.assign({}, S.matches, await Dv.findParticipants(addrs));
    let ok = 0, failed = 0;
    for (const m of fresh) {
      try { await Dv.trackEmail(m, matches, S.regarding, { follow: true }); ok++; } catch (e) { failed++; console.error(e); }
    }
    return `${ok} earlier message(s) tracked` + (failed ? `, ${failed} failed` : '') + '.';
  }

  async function doUnfollow() {
    const rows = S.rows.filter((r) => r.followed);
    if (S.following && !rows.includes(S.following)) rows.push(S.following);
    for (const r of rows) await Dv.setFollow(r.id, false);
    S.rows.forEach((r) => { r.followed = false; });
    if (S.tracked) S.tracked.followed = false;
    S.following = null;
    render();
    toast('No longer following this conversation. Already tracked messages stay in CRM.', 'ok');
  }

  async function doTask() {
    const subj = $('taskSubject').value.trim(); const due = $('taskDue').value;
    if (!subj || !due) throw new Error('Task needs a subject and due date.');
    const id = await Dv.createTask(subj, due + 'T17:00:00', 'Created from Outlook: ' + (S.item.subject || ''), S.regarding);
    toast('Task created.', 'ok', Dv.recordUrl('task', id));
  }

  async function doCase() {
    const cust = pickCustomer();
    const id = await Dv.createCase(S.item.subject || '(no subject)', S.bodyText, cust);
    toast('Case created.', 'ok', Dv.recordUrl('incident', id));
  }

  // ---- boot --------------------------------------------------------------------------------
  async function connect(fresh) {
    if (fresh) Auth.switchAccount();
    Dv.init({ orgUrl: cfg.orgUrl, apiVersion: cfg.apiVersion, follow: cfg.follow, getToken: (force) => Auth.getToken(force, 'dv') });
    Graph.init({ getToken: (force) => Auth.getToken(force, 'graph') });
    try { await Dv.whoAmI(); }                              // forces sign-in + proves access
    catch (e) { e.message = `${e.message} [${Auth.describe()}; expected tenant ${cfg.tenantId}; orgUrl ${cfg.orgUrl}]`; throw e; }
    $('signin').hidden = true;
    $('who').textContent = Auth.account() || '';
    await loadItem();
  }

  Office.onReady((info) => {
    if (info.host !== Office.HostType.Outlook) return;
    // Show the sign-in section first so a wiring problem below can never leave the pane blank.
    $('signin').hidden = false;      // first run needs a user gesture to open the dialog (popup blockers)
    try {
      if (/YOURORG/.test(cfg.orgUrl) || /^0+-/.test(cfg.clientId)) { toast('Not configured: edit src/config.js (orgUrl, clientId) and rebuild.', 'err'); return; }
      const on = (id, fn) => { const n = $(id); if (n) n.onclick = fn; };
      on('btnSignin', (e) => guarded(e.target, () => connect(false)));
      on('btnSwitch', (e) => guarded(e.target, () => connect(true)));
      on('btnTrack', (e) => guarded(e.target, doTrack));
      on('btnFollow', (e) => guarded(e.target, doFollow));
      on('btnUnfollow', (e) => guarded(e.target, doUnfollow));
      on('btnTask', (e) => guarded(e.target, doTask));
      on('btnCase', (e) => guarded(e.target, doCase));
      on('btnSearch', (e) => guarded(e.target, doSearch));
      $('searchText').addEventListener('keydown', (e) => { if (e.key === 'Enter') guarded($('btnSearch'), doSearch); });
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => { if (Auth.account()) guarded($('btnSignin'), loadItem); });
    } catch (e) { toast('Startup error: ' + ((e && e.message) || e), 'err'); console.error(e); }
  });
})();
