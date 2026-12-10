/* Task pane controller. Works for received/sent messages (read mode) and for messages being written (compose mode). */
(function () {
  'use strict';
  const cfg = window.CRM_CONFIG;
  const $ = (id) => document.getElementById(id);
  const S = {
    item: null, compose: false, matches: {}, people: [], regardings: [],   // regardings[0] = primary; the rest get linked copies
    tracked: null,      // CRM row for THIS message, if tracked
    following: null,    // CRM row (this or an ancestor message) carrying the "follow" marker
    draftIds: [],       // compose: CRM draft e-mails created for this message (primary first)
    thread: null, rows: [], bodyHtml: '', bodyText: '', subject: '', atts: [], busy: false, loadSeq: 0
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
  const lbl = (type) => (Dv.ENT[type] && Dv.ENT[type].label) || type;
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
    S.busy = true; if (btn) btn.disabled = true;
    try { await fn(); } catch (e) { toast((e && e.message) || String(e), 'err'); console.error(e); }
    finally { S.busy = false; if (btn) btn.disabled = false; syncButtons(); }
  }
  const store = {
    get(k, d) { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* ignore */ } }
  };
  function syncButtons() {
    if (!S.item) return;
    if (S.compose) {
      const has = S.draftIds.length > 0;
      $('btnTrackNow').hidden = has; $('btnUpdateDraft').hidden = !has; $('btnUntrack').hidden = !has;
      $('chkFollowCompose').disabled = has;
    } else {
      $('btnTrack').disabled = !!S.tracked;
      $('btnFollow').disabled = !!S.following;
      $('btnUnfollow').hidden = !S.following;
    }
  }
  const getAsync = (fn) => new Promise((res, rej) => { try { fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error.message)))); } catch (e) { rej(e); } });
  const norm = (p) => ({ address: p.emailAddress, name: p.displayName });
  const mailbox = () => (Office.context.mailbox.userProfile.emailAddress || '').toLowerCase();

  // ---- custom properties (remember which CRM drafts belong to a message) --------------------
  async function props() { return getAsync((cb) => S.item.loadCustomPropertiesAsync(cb)); }
  async function readDraftIds() { try { return JSON.parse((await props()).get('crmDraft') || '[]'); } catch (e) { return []; } }
  async function writeDraftIds(ids) {
    try { const p = await props(); if (ids.length) p.set('crmDraft', JSON.stringify(ids)); else p.remove('crmDraft'); await getAsync((cb) => p.saveAsync(cb)); } catch (e) { /* best effort */ }
  }

  // ---- load current item -------------------------------------------------------------------
  async function loadItem() {
    const seq = ++S.loadSeq;
    const item = Office.context.mailbox.item;
    S.item = item; S.matches = {}; S.regardings = []; S.tracked = null; S.following = null; S.thread = null; S.rows = []; S.draftIds = [];
    $('toast').hidden = true; $('searchResults').replaceChildren(); $('suggestBox').hidden = true;
    if (!item) { $('app').hidden = true; return; }
    $('app').hidden = false;
    S.compose = typeof item.subject === 'object' && item.subject !== null;
    $('readButtons').hidden = S.compose; $('composeButtons').hidden = !S.compose;
    $('peopleTitle').textContent = S.compose ? 'Recipients' : 'People on this email';
    const me = mailbox();

    if (S.compose) {
      const [subject, to, cc, html, text, atts] = await Promise.all([
        getAsync((cb) => item.subject.getAsync(cb)),
        getAsync((cb) => item.to.getAsync(cb)).catch(() => []),
        getAsync((cb) => item.cc.getAsync(cb)).catch(() => []),
        getAsync((cb) => item.body.getAsync(Office.CoercionType.Html, cb)).catch(() => ''),
        getAsync((cb) => item.body.getAsync(Office.CoercionType.Text, cb)).catch(() => ''),
        getAsync((cb) => item.getAttachmentsAsync(cb)).catch(() => [])
      ]);
      S.subject = subject || ''; S.to = to.map(norm); S.cc = cc.map(norm); S.bodyHtml = html; S.bodyText = text; S.atts = atts;
      S.from = { address: Office.context.mailbox.userProfile.emailAddress, name: Office.context.mailbox.userProfile.displayName };
      S.isOutgoing = true;
    } else {
      S.subject = item.subject || '';
      S.from = item.from ? norm(item.from) : null;
      S.to = (item.to || []).map(norm); S.cc = (item.cc || []).map(norm);
      S.isOutgoing = !!S.from && S.from.address.toLowerCase() === me;
      S.atts = item.attachments || [];
      const [html, text] = await Promise.all([
        getAsync((cb) => item.body.getAsync(Office.CoercionType.Html, cb)),
        getAsync((cb) => item.body.getAsync(Office.CoercionType.Text, cb))
      ]);
      S.bodyHtml = html; S.bodyText = text;
    }
    if (seq !== S.loadSeq) return;                       // user already moved to another item

    const seen = new Set();
    S.people = [S.compose ? null : S.from, ...S.to, ...S.cc].filter(Boolean).filter((p) => {
      const k = (p.address || '').toLowerCase();
      if (!k || k === me || seen.has(k)) return false;
      seen.add(k); return true;
    });

    $('taskSubject').value = 'Follow up: ' + S.subject;
    const d = new Date(); d.setDate(d.getDate() + (cfg.defaultTaskDays || 3));
    $('taskDue').value = d.toISOString().slice(0, 10);
    const files = S.atts.filter((a) => a.attachmentType === 'file' && !a.isInline);
    $('attCount').textContent = files.length; $('chkAtt').disabled = !files.length;
    $('chkAtt').checked = files.length ? store.get('crm_att', false) : false;

    let rawHeaders = '';
    if (!S.compose) { try { rawHeaders = await getAsync((cb) => item.getAllInternetHeadersAsync(cb)); } catch (e) { /* older client: no thread detection */ } }
    S.thread = S.compose ? null : Thread.info(rawHeaders, item.internetMessageId || '');

    try {
      const addrs = S.people.map((p) => p.address).concat(S.from ? [S.from.address] : []).concat(me ? [me] : []);
      S.matches = await Dv.findParticipants(addrs);
      if (!S.compose) {
        const ids = Thread.queryIds(S.thread, 25).map(Dv.msgId);
        S.rows = await Dv.findTrackedByMessageIds(ids);
        const own = Dv.msgId(S.thread.own);
        S.tracked = S.rows.find((r) => r.messageId === own) || null;
        S.following = S.rows.find((r) => r.followed) || null;
      }
    } catch (e) { toast('CRM lookup failed: ' + e.message, 'err'); }
    if (seq !== S.loadSeq) return;

    // Default "regarding": the records the followed thread already uses, else first matched contact, else account
    const seenR = new Set();
    S.rows.filter((r) => r.followed && r.regarding).forEach((r) => {
      const k = r.regarding.type + ':' + r.regarding.id;
      if (!seenR.has(k)) { seenR.add(k); S.regardings.push({ type: r.regarding.type, id: r.regarding.id, name: r.regarding.name }); }
    });
    if (!S.regardings.length) {
      const order = ['contact', 'account'];
      const first = S.people.map((p) => S.matches[p.address.toLowerCase()]).filter((m) => m && order.includes(m.type))
        .sort((a, b) => order.indexOf(a.type) - order.indexOf(b.type))[0];
      if (first) S.regardings.push({ type: first.type, id: first.id, name: first.name });
    }
    render();
    suggest(seq);
    if (S.compose) await composeStart(seq); else await readStart();
  }

  async function readStart() {
    // Conversation is followed and this message isn't tracked yet: track it automatically.
    if (S.following && !S.tracked && cfg.autoTrackFollowed !== false) {
      try {
        const id = await trackCurrent({ follow: true, attachments: cfg.autoTrackAttachments !== false });
        render();
        toast('You are following this conversation, so this message was tracked automatically.' + (S.lastNote || ''), 'ok', Dv.recordUrl('email', id));
      } catch (e) { toast('Auto-track failed: ' + e.message, 'err'); }
      return;
    }
    // A message you tracked while writing it: close the CRM draft as Sent now that the real message exists.
    if (S.isOutgoing && !S.tracked) {
      try {
        const n = await reconcileSent();
        if (n) { render(); toast(`This sent message matched ${n} draft(s) you tracked while writing it; they are now recorded as sent in CRM.`, 'ok'); }
      } catch (e) { console.error('reconcile', e); }
    }
  }

  async function reconcileSent() {
    let ids = await readDraftIds();
    if (ids.length) {                                     // drop ids that were deleted or already closed
      const live = [];
      for (const id of ids) { const e = await Dv.getEmail(id); if (e && e.statecode === 0) live.push(id); }
      ids = live;
    }
    if (!ids.length) {
      const since = new Date(Date.now() - 14 * 864e5).toISOString();
      const found = await Dv.findOpenDrafts(S.subject, since);
      if (found.length) {
        const newest = new Date(found[0].createdon).getTime();
        ids = found.filter((f) => newest - new Date(f.createdon).getTime() < 120000).map((f) => f.id);   // copies are created together
      }
    }
    if (!ids.length) return 0;
    const msg = { subject: S.subject, bodyHtml: S.bodyHtml, messageId: S.item.internetMessageId };
    for (const id of ids) await Dv.finalizeSent(id, msg);
    S.tracked = { id: ids[0], messageId: Dv.msgId(S.item.internetMessageId), followed: false, regarding: S.regardings[0] || null };
    try { await writeDraftIds([]); } catch (e) { /* ignore */ }
    return ids.length;
  }

  // ---- compose mode ------------------------------------------------------------------------
  async function composeStart(seq) {
    const ids = await readDraftIds();
    const live = [];
    for (const id of ids) { try { const e = await Dv.getEmail(id); if (e && e.statecode === 0) live.push(id); } catch (e) { /* ignore */ } }
    if (seq !== S.loadSeq) return;
    S.draftIds = live;
    if (live.length) $('trackedBanner').hidden = false, $('trackedBanner').replaceChildren('✓ Tracked in CRM as a draft. Use "Update the CRM copy" after you change the message.');
    // A reply in a conversation someone is following?
    if (!live.length && S.subject) {
      try {
        const f = await Dv.findFollowedBySubject(S.subject);
        if (f.length && seq === S.loadSeq) {
          const isReply = /^\s*(re|fw|fwd|aw|wg|sv|vs|antw):/i.test(S.subject);
          f.forEach((r) => { if (isReply && !S.regardings.some((x) => x.type === r.type && x.id === r.id)) S.regardings.push(r); });
          if (isReply) { $('chkFollowCompose').checked = true; $('trackedBanner').hidden = false; $('trackedBanner').replaceChildren('This looks like a reply in a conversation that is being followed in CRM. Regarding was filled in and following is on; click "Track this email now".'); }
          render();
        }
      } catch (e) { /* ignore */ }
    }
    syncButtons();
  }

  function composeMsg() {
    return { subject: S.subject, bodyHtml: S.bodyHtml, isOutgoing: true, date: new Date(), from: S.from, to: S.to, cc: S.cc };
  }

  async function refreshCompose() {
    const item = S.item;
    if (!item || !S.compose) return;
    const [subject, to, cc, html, text, atts] = await Promise.all([
      getAsync((cb) => item.subject.getAsync(cb)), getAsync((cb) => item.to.getAsync(cb)).catch(() => []), getAsync((cb) => item.cc.getAsync(cb)).catch(() => []),
      getAsync((cb) => item.body.getAsync(Office.CoercionType.Html, cb)).catch(() => S.bodyHtml),
      getAsync((cb) => item.body.getAsync(Office.CoercionType.Text, cb)).catch(() => S.bodyText),
      getAsync((cb) => item.getAttachmentsAsync(cb)).catch(() => S.atts)
    ]);
    S.subject = subject || ''; S.to = to.map(norm); S.cc = cc.map(norm); S.bodyHtml = html; S.bodyText = text; S.atts = atts;
    const me = mailbox(); const seen = new Set();
    S.people = [...S.to, ...S.cc].filter((p) => { const k = (p.address || '').toLowerCase(); if (!k || k === me || seen.has(k)) return false; seen.add(k); return true; });
    const missing = S.people.map((p) => p.address.toLowerCase()).filter((a) => !S.matches[a]);
    if (missing.length) Object.assign(S.matches, await Dv.findParticipants(missing));
    const files = S.atts.filter((a) => a.attachmentType === 'file' && !a.isInline);
    $('attCount').textContent = files.length; $('chkAtt').disabled = !files.length;
    render();
  }

  async function doTrackNow() {
    await refreshCompose();
    if (!S.to.length && !S.cc.length) throw new Error('Add at least one recipient first.');
    const att = $('chkAtt').checked ? await collectAttachments() : { files: [], skipped: [] };
    const targets = S.regardings.length ? S.regardings : [null];
    const ids = []; const errs = []; const failed = [];
    for (let i = 0; i < targets.length; i++) {
      try {
        const r = await Dv.trackEmailFull(composeMsg(), S.matches, targets[i], { keepOpen: true, follow: $('chkFollowCompose').checked, attachments: att.files });
        ids.push(r.id); failed.push(...r.failed);
      } catch (e) { if (i === 0) throw e; errs.push(`${targets[i].name}: ${e.message}`); }
    }
    S.draftIds = ids;
    await writeDraftIds(ids);
    $('trackedBanner').hidden = false; $('trackedBanner').replaceChildren('✓ Tracked in CRM as a draft.');
    syncButtons();
    const notes = [];
    if (att.files.length) notes.push(`${att.files.length} attachment(s) saved.`);
    if (failed.length) notes.push('Attachment failed: ' + failed.slice(0, 2).map((f) => `${f.name} (${f.error})`).join('; '));
    if (att.skipped.length) notes.push('Skipped: ' + att.skipped.join(', ') + '.');
    if (errs.length) notes.push('Could not copy to: ' + errs.join('; '));
    toast('Tracked. It will be recorded as sent once you send it and open it from Sent Items.' + (notes.length ? ' ' + notes.join(' ') : ''), 'ok', Dv.recordUrl('email', ids[0]));
  }

  async function removeDrafts() {
    for (const id of S.draftIds) { try { await Dv.deleteEmail(id); } catch (e) { if (e.status !== 404) throw e; } }
    S.draftIds = []; await writeDraftIds([]);
    $('trackedBanner').hidden = true;
  }
  async function doUpdateDraft() { await removeDrafts(); await doTrackNow(); }
  async function doUntrack() { await removeDrafts(); syncButtons(); toast('Removed from CRM.', 'ok'); }

  // ---- render ------------------------------------------------------------------------------
  function render() {
    const ul = $('people'); ul.replaceChildren();
    S.people.forEach((p) => {
      const m = S.matches[p.address.toLowerCase()];
      const li = el('li', {},
        el('div', { class: 'n' },
          el('b', {}, (m ? m.name : p.name || p.address), m ? el('span', { class: 'tag' }, lbl(m.type)) : ''),
          el('span', { class: 'muted' }, m && m.extra ? `${m.extra} · ${p.address}` : p.address)));
      if (m) {
        const btns = el('span', {});
        if (['contact', 'account'].includes(m.type)) btns.append(el('button', { class: 'mini', title: 'Also track this email under this record', onclick: () => addRegarding({ type: m.type, id: m.id, name: m.name }) }, '+ Regarding'), ' ');
        btns.append(el('button', { class: 'mini', onclick: () => openUrl(Dv.recordUrl(m.type, m.id)) }, 'Open'));
        li.append(btns);
      } else li.append(el('button', { class: 'mini', onclick: (e) => guarded(e.target, () => addPerson(p)) }, '+ Contact'));
      ul.append(li);
    });
    if (!S.people.length) ul.append(el('li', {}, el('span', { class: 'muted' }, S.compose ? 'Add recipients to see who is in CRM.' : 'No other participants.')));

    if (!S.compose) {
      const tb = $('trackedBanner');
      const openLink = S.tracked ? el('a', { href: '#', onclick: (e) => { e.preventDefault(); openUrl(Dv.recordUrl('email', S.tracked.id)); } }, 'Open') : '';
      if (S.tracked && S.following) { tb.hidden = false; tb.replaceChildren('✓ Tracked · following this conversation. ', openLink); }
      else if (S.tracked) { tb.hidden = false; tb.replaceChildren('✓ Already tracked in CRM. ', openLink); }
      else if (S.following) { tb.hidden = false; tb.replaceChildren('Following this conversation. This message is not tracked yet.'); }
      else tb.hidden = true;
      $('followHint').textContent = cfg.enableBackfill
        ? 'Tracks this email, earlier messages in the thread, and every later message you open.'
        : 'Tracks this email and every later message in the thread you open. Earlier messages are not included.';
    }

    const rs = $('regardingSel'); rs.replaceChildren();
    S.regardings.forEach((r, i) => rs.append(el('span', { class: 'chip' }, `${i === 0 ? '★ ' : ''}${lbl(r.type)}: ${r.name}`,
      el('button', { 'aria-label': 'Remove', title: 'Remove', onclick: () => { S.regardings.splice(i, 1); render(); } }, '×'))));
    if (!S.regardings.length) rs.append(el('span', { class: 'muted' }, 'None (tracked without a regarding record)'));
    $('regHint').textContent = S.regardings.length > 1
      ? `★ is the primary record. Each of the other ${S.regardings.length - 1} gets its own linked copy of the email, so it shows on that record's timeline.`
      : 'Pick the record this email is about. Add more to show it on several timelines.';

    renderRecent();
    const links = awardLinks();
    $('awardTitle').textContent = awardLabel();
    $('btnAward').textContent = `Create ${awardLabel().toLowerCase()} from email`;
    $('awardHint').textContent = links.length ? `Will link to: ${links.map((l) => `${lbl(l.type)} ${l.name || ''}`.trim()).join(', ')} (where the ${awardLabel().toLowerCase()} table has a matching lookup).` : `Creates a new ${awardLabel().toLowerCase()} named after the subject.`;
    syncButtons();
  }

  const awardLabel = () => (Dv.ENT[cfg.awardTable || 'vr_award'] && Dv.ENT[cfg.awardTable || 'vr_award'].label) || 'Award';

  /** account / opportunity / contact the new award can be linked to */
  function awardLinks() {
    const out = [];
    const add = (l) => { if (l && !out.some((o) => o.type === l.type && o.id === l.id)) out.push(l); };
    S.regardings.forEach((r) => { if (['account', 'opportunity', 'contact'].includes(r.type)) add(r); });
    S.people.map((p) => S.matches[p.address.toLowerCase()]).filter(Boolean).forEach((m) => {
      if (['account', 'contact'].includes(m.type)) add({ type: m.type, id: m.id, name: m.name });
      if (m.accountId) add({ type: 'account', id: m.accountId, name: '' });
    });
    return out;
  }

  // ---- suggestions, recent, search ---------------------------------------------------------
  async function suggest(seq) {
    try {
      const sug = await Dv.suggestRelated(S.matches);
      if (seq !== S.loadSeq) return;
      const fresh = sug.filter((x) => !S.regardings.some((r) => r.type === x.type && r.id === x.id));
      const box = $('suggestBox'); const c = $('suggestions'); c.replaceChildren();
      fresh.slice(0, 8).forEach((x) => c.append(el('span', { class: 'chip sug', title: x.why, onclick: () => { addRegarding(x); box.hidden = true; suggestAgain(seq); } }, `+ ${lbl(x.type)}: ${x.name}`)));
      box.hidden = !fresh.length;
    } catch (e) { /* suggestions are optional */ }
  }
  const suggestAgain = (seq) => suggest(seq);

  const recent = () => store.get('crm_recent', []);
  function pushRecent(r) {
    const list = [{ type: r.type, id: r.id, name: r.name }, ...recent().filter((x) => !(x.type === r.type && x.id === r.id))].slice(0, 8);
    store.set('crm_recent', list);
  }
  function renderRecent() {
    const list = recent().filter((x) => Dv.ENT[x.type] ? Dv.ENT[x.type].hasActivities !== false : true).filter((x) => !S.regardings.some((r) => r.type === x.type && r.id === x.id));
    const c = $('recent'); c.replaceChildren();
    list.slice(0, 6).forEach((x) => c.append(el('span', { class: 'chip sug', onclick: () => addRegarding(x) }, `${lbl(x.type)}: ${x.name}`)));
    $('recentBox').hidden = !list.length;
  }

  async function addPerson(p) {
    const acc = S.regardings.find((r) => r.type === 'account');
    const id = await Dv.createContact(p.name, p.address, acc ? acc.id : null);
    S.matches[p.address.toLowerCase()] = { type: 'contact', id, name: p.name || p.address, extra: '' };
    if (!S.regardings.length) S.regardings.push({ type: 'contact', id, name: p.name || p.address });
    render();
    toast('Contact created.', 'ok', Dv.recordUrl('contact', id));
  }

  function addRegarding(r) {
    if (!S.regardings.some((x) => x.type === r.type && x.id === r.id)) S.regardings.push({ type: r.type, id: r.id, name: r.name });
    pushRecent(r);
    render();
  }

  let searchSeq = 0;
  async function doSearch() {
    const text = $('searchText').value.trim();
    const box = $('searchResults');
    if (!text) { box.replaceChildren(); return; }
    const my = ++searchSeq;
    box.replaceChildren(el('p', { class: 'muted' }, 'Searching…'));
    store.set('crm_inactive', $('chkInactive').checked); store.set('crm_all', $('chkAll').checked);
    const res = await Dv.searchRecords(text, { includeInactive: $('chkInactive').checked, all: $('chkAll').checked });
    if (my !== searchSeq) return;
    box.replaceChildren();
    if (!res.results.length) box.append(el('p', { class: 'muted' }, 'No matches. Try fewer words' + ($('chkInactive').checked ? '' : ', or tick "Include inactive"') + ($('chkAll').checked ? '' : ' or "Search every table"') + '.'));
    const ul = el('ul', { class: 'list grp' });
    let last = '';
    res.results.forEach((r) => {
      if (r.label !== last) { last = r.label; ul.append(el('li', { class: 'gh' }, r.label)); }
      const can = !Dv.ENT[r.type] || Dv.ENT[r.type].hasActivities !== false;
      ul.append(el('li', {}, el('span', { class: 'n' }, el('b', {}, r.name, r.inactive ? el('span', { class: 'tag off' }, 'inactive') : ''), r.extra ? el('span', { class: 'muted' }, r.extra) : ''),
        can ? el('button', { class: 'mini', onclick: () => { addRegarding(r); } }, 'Add') : el('span', { class: 'muted' }, 'n/a')));
    });
    box.append(ul);
    if (res.errors.length) box.append(el('p', { class: 'muted' }, 'Could not search: ' + res.errors.join('; ')));
  }

  /** Read the file attachments of the open message (skipping oversize / unreadable ones). */
  async function collectAttachments() {
    const item = S.item;
    const atts = S.atts.filter((a) => a.attachmentType === 'file' && !a.isInline);
    const files = []; const skipped = [];
    for (const a of atts) {
      if (a.size > cfg.maxAttachmentBytes) { skipped.push(`${a.name} (over ${Math.round(cfg.maxAttachmentBytes / 1048576)} MB)`); continue; }
      try {
        const c = await getAsync((cb) => item.getAttachmentContentAsync(a.id, cb));
        if (c.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) { skipped.push(`${a.name} (not a file)`); continue; }
        files.push({ name: a.name, mimeType: a.contentType, base64: c.content });
      } catch (e) { skipped.push(`${a.name} (${e.message})`); }
    }
    return { files, skipped };
  }

  /** Create the Email activity for the open message: one for the primary regarding record plus a linked copy per extra record.
   *  opts: { follow, attachments } */
  async function trackCurrent(opts) {
    const item = S.item;
    const msg = {
      subject: item.subject, bodyHtml: S.bodyHtml, isOutgoing: S.isOutgoing,
      messageId: item.internetMessageId, date: item.dateTimeCreated || new Date(),
      from: S.from, to: S.to, cc: S.cc
    };
    const att = opts.attachments ? await collectAttachments() : { files: [], skipped: [] };
    const targets = S.regardings.length ? S.regardings : [null];
    const notes = []; const failed = []; const copyErrors = [];
    let primaryId = null;
    for (let i = 0; i < targets.length; i++) {
      try {
        const r = await Dv.trackEmailFull(msg, S.matches, targets[i], { follow: !!opts.follow, attachments: att.files });
        if (i === 0) primaryId = r.id;
        failed.push(...r.failed);
      } catch (e) {
        if (i === 0) throw e;                    // primary failed: nothing was tracked
        copyErrors.push(`${targets[i].name}: ${e.message}`);
      }
    }
    S.tracked = { id: primaryId, messageId: Dv.msgId(item.internetMessageId), followed: !!opts.follow, regarding: targets[0] };
    if (opts.follow) S.following = S.tracked;
    if (opts.attachments) {
      if (att.files.length) notes.push(`${att.files.length} attachment(s) uploaded${targets.length > 1 ? ' to each copy' : ''}.`);
      if (failed.length) notes.push('Attachment failed: ' + failed.slice(0, 2).map((f) => `${f.name} (${f.error})`).join('; '));
      if (att.skipped.length) notes.push('Skipped: ' + att.skipped.join(', ') + '.');
    }
    if (targets.length > 1) notes.push(`${targets.length} records linked.`);
    if (copyErrors.length) notes.push('Could not copy to: ' + copyErrors.join('; '));
    S.lastNote = notes.length ? ' ' + notes.join(' ') : '';
    return primaryId;
  }

  async function doTrack() {
    S.lastNote = '';
    store.set('crm_att', $('chkAtt').checked);
    const id = await trackCurrent({ follow: false, attachments: $('chkAtt').checked });
    render();
    toast('Email tracked.' + (S.lastNote || ''), 'ok', Dv.recordUrl('email', id));
  }

  async function doFollow() {
    S.lastNote = '';
    store.set('crm_att', $('chkAtt').checked);
    let id;
    if (S.tracked) {
      await Dv.setFollow(S.tracked.id, true);
      S.tracked.followed = true; S.following = S.tracked; id = S.tracked.id;
    } else {
      id = await trackCurrent({ follow: true, attachments: $('chkAtt').checked });
    }
    let note = ' Replies and later messages in this thread are tracked automatically whenever you open them (keep the CRM pane pinned).';
    if (cfg.enableBackfill) {
      try { note = ' ' + (await backfill()) + note; }
      catch (e) { note = ` Earlier messages could not be added (${e.message}).` + note; }
    }
    render();
    toast('Following this conversation.' + (S.lastNote || '') + note, 'ok', Dv.recordUrl('email', id));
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
      try { for (const r of (S.regardings.length ? S.regardings : [null])) await Dv.trackEmail(m, matches, r, { follow: true }); ok++; } catch (e) { failed++; console.error(e); }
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
    const id = await Dv.createTask(subj, due + 'T17:00:00', 'Created from Outlook: ' + S.subject, S.regardings[0] || null);
    toast('Task created.', 'ok', Dv.recordUrl('task', id));
  }

  async function doAward() {
    const r = await Dv.createAward(S.subject || '(no subject)', S.bodyText, awardLinks());
    if (Dv.ENT[r.type] && Dv.ENT[r.type].hasActivities) S.regardings.push({ type: r.type, id: r.id, name: S.subject || r.label });
    render();
    toast(`${r.label} created` + (r.linked.length ? ` and linked to ${r.linked.join(', ')}` : '') + '. It was added to "Regarding", so tracking this email will show it on the ' + r.label.toLowerCase() + '.', 'ok', Dv.recordUrl(r.type, r.id));
  }

  // ---- boot --------------------------------------------------------------------------------
  // The pane remembers that you signed in (browser storage + Outlook roaming settings) and reconnects by itself.
  const REMEMBER = 'crm_connected';
  const remembered = () => {
    try { if (localStorage.getItem(REMEMBER) === '1') return true; } catch (e) { /* ignore */ }
    try { return Office.context.roamingSettings.get(REMEMBER) === '1'; } catch (e) { return false; }
  };
  function remember() {
    try { localStorage.setItem(REMEMBER, '1'); } catch (e) { /* ignore */ }
    try { Office.context.roamingSettings.set(REMEMBER, '1'); Office.context.roamingSettings.saveAsync(() => {}); } catch (e) { /* ignore */ }
  }
  const naaAvailable = () => { try { return cfg.nestedAppAuth !== false && Office.context.requirements.isSetSupported('NestedAppAuth', '1.1'); } catch (e) { return false; } };

  let autoMode = false;
  async function connect(fresh, auto) {
    if (fresh) Auth.switchAccount();
    autoMode = !!auto;
    Dv.init({
      orgUrl: cfg.orgUrl, apiVersion: cfg.apiVersion, follow: cfg.follow,
      searchTables: cfg.searchTables, searchPrefixes: cfg.searchPrefixes, searchFields: cfg.searchFields,
      awardTable: cfg.awardTable, awardExtraFields: cfg.awardExtraFields, awardDescriptionField: cfg.awardDescriptionField,
      getToken: (force) => Auth.getToken(force, 'dv', { silentOnly: autoMode })
    });
    Graph.init({ getToken: (force) => Auth.getToken(force, 'graph') });
    try { await Dv.whoAmI(); }                              // forces sign-in + proves access
    catch (e) {
      if (/INTERACTIVE_REQUIRED/.test(e.message)) throw e;
      e.message = `${e.message} [${Auth.describe()}; expected tenant ${cfg.tenantId}; orgUrl ${cfg.orgUrl}]`; throw e;
    }
    autoMode = false;
    $('signin').hidden = true;
    remember();
    $('who').textContent = Auth.account() || '';
    $('btnAward').textContent = 'Create award from email';
    await loadItem();
  }

  Office.onReady((info) => {
    if (info.host !== Office.HostType.Outlook) return;
    // Show the sign-in section first so a wiring problem below can never leave the pane blank.
    $('signin').hidden = false;
    try {
      if (/YOURORG/.test(cfg.orgUrl) || /^0+-/.test(cfg.clientId)) { toast('Not configured: edit src/config.js (orgUrl, clientId) and rebuild.', 'err'); return; }
      const on = (id, fn) => { const n = $(id); if (n) n.onclick = fn; };
      on('btnSignin', (e) => guarded(e.target, () => connect(false, false)));
      on('btnSwitch', (e) => guarded(e.target, () => connect(true, false)));
      on('btnTrack', (e) => guarded(e.target, doTrack));
      on('btnFollow', (e) => guarded(e.target, doFollow));
      on('btnUnfollow', (e) => guarded(e.target, doUnfollow));
      on('btnTrackNow', (e) => guarded(e.target, doTrackNow));
      on('btnUpdateDraft', (e) => guarded(e.target, doUpdateDraft));
      on('btnUntrack', (e) => guarded(e.target, doUntrack));
      on('btnTask', (e) => guarded(e.target, doTask));
      on('btnAward', (e) => guarded(e.target, doAward));
      on('btnSearch', (e) => guarded(e.target, doSearch));
      $('chkInactive').checked = store.get('crm_inactive', false); $('chkAll').checked = store.get('crm_all', false);
      let t = null;
      $('searchText').addEventListener('input', () => { clearTimeout(t); if ($('searchText').value.trim().length >= 2) t = setTimeout(() => { if (Auth.account()) doSearch().catch((e) => toast(e.message, 'err')); }, 450); });
      $('searchText').addEventListener('keydown', (e) => { if (e.key === 'Enter') { clearTimeout(t); guarded($('btnSearch'), doSearch); } });
      ['chkInactive', 'chkAll'].forEach((id) => $(id).addEventListener('change', () => { if ($('searchText').value.trim()) doSearch().catch((e) => toast(e.message, 'err')); }));
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => { if (Auth.account()) guarded($('btnSignin'), loadItem); });
      // Compose: keep recipients / subject in step with what the user is typing
      let rt = null;
      const bump = () => { clearTimeout(rt); rt = setTimeout(() => { if (S.compose && Auth.account()) refreshCompose().catch(() => {}); }, 900); };
      try { if (Office.EventType.RecipientsChanged) Office.context.mailbox.item && Office.context.mailbox.item.addHandlerAsync && Office.context.mailbox.item.addHandlerAsync(Office.EventType.RecipientsChanged, bump); } catch (e) { /* not available */ }
      // Reconnect without a click: remembered sign-in, or Outlook single sign-on
      if (remembered() || naaAvailable()) {
        $('signinMsg').textContent = 'Signing you in…';
        const silentOnly = !remembered();
        guarded($('btnSignin'), () => connect(false, silentOnly)).then(() => {
          if (!Auth.account()) $('signinMsg').textContent = 'Click Sign in to connect this mailbox to Dynamics 365.';
        });
      }
    } catch (e) { toast('Startup error: ' + ((e && e.message) || e), 'err'); console.error(e); }
  });
})();
